// Copyright 2026-2027 肖其顿 (XIAO QI DUN)
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
// http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.

package font

import (
	"bytes"
	"compress/gzip"
	"context"
	"encoding/binary"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"strconv"
	"strings"

	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// 彩色字形解析安全上限与COLR画刷类型常量
const (
	colorMaxSVGGzipBytes = 8 << 20
	svgMaxXMLDepth       = 256
	sbixMaxDupeDepth     = 4
	colrV1MaxDepth       = 64
	colrV1MaxLayers      = 2048
	colrV1MaxVisited     = 8192
	svgNamespaceURI      = "http://www.w3.org/2000/svg"
	svgXLinkNSURI        = "http://www.w3.org/1999/xlink"
	svgXMLNSURI          = "http://www.w3.org/XML/1998/namespace"
)

// ColorPaintSolid 等常量表示COLR v1彩色图层画刷种类枚举
const (
	// ColorPaintSolid 表示纯色填充画刷
	ColorPaintSolid ColorPaintKind = iota
	// ColorPaintLinearGradient 表示线性渐变填充画刷
	ColorPaintLinearGradient
	// ColorPaintRadialGradient 表示径向渐变填充画刷
	ColorPaintRadialGradient
	// ColorPaintSweepGradient 表示锥形扫描渐变填充画刷
	ColorPaintSweepGradient
)

// ColorLayerDraw 等常量表示COLR彩色图层离屏合成组与裁切栈操作类型枚举
const (
	// ColorLayerDraw 表示绘制单个彩色矢量图层
	ColorLayerDraw uint8 = 0
	// ColorLayerPushGroup 表示压入离屏复合组开始标记
	ColorLayerPushGroup uint8 = 1
	// ColorLayerPopGroup 表示弹出离屏复合组结束标记
	ColorLayerPopGroup uint8 = 2
	// ColorLayerPushClip 表示压入彩色字形轮廓裁剪栈开始标记
	ColorLayerPushClip uint8 = 3
	// ColorLayerPopClip 表示弹出彩色字形轮廓裁剪栈结束标记
	ColorLayerPopClip uint8 = 4
)

// ColorPaintKind 定义COLR彩色图层画刷类型
type ColorPaintKind uint8

// ColorGradientStop 描述COLR v1渐变单个归一化色标
type ColorGradientStop struct {
	Offset        float64
	Color         [4]uint8
	UseForeground bool
	Alpha         float64
}

// ColorGlyphLayer 描述COLR v0/v1彩色字形的单个矢量图层及其颜色、渐变、1-EM变换、裁切与离屏复合组指令
type ColorGlyphLayer struct {
	GID           uint16
	Color         [4]uint8
	UseForeground bool
	PaintKind     ColorPaintKind
	Alpha         float64
	Transform     [6]float64
	HasTransform  bool
	Stops         []ColorGradientStop
	Extend        uint8
	X0, Y0        float64
	X1, Y1        float64
	R0, R1        float64
	StartAngle    float64
	EndAngle      float64
	HasClipBox    bool
	ClipBox       [4]float64
	CompositeMode uint8
	HasComposite  bool
	LayerOp       uint8
	ClipGID       uint16
	ClipTransform [6]float64
	HasClipGID    bool
}

// ColorGlyphMetrics 描述CBDT/sbix/SVG彩色位图字形的真实绘制度量
type ColorGlyphMetrics struct {
	PPEM         int
	Width        float64
	Height       float64
	BearingX     float64
	BearingY     float64
	Advance      float64
	OriginX      float64
	OriginY      float64
	HasMetrics   bool
	IsOriginOnly bool
	DrawOutlines bool
}

// colrBaseRecord 保存COLR v0有序基准字形图层索引记录
type colrBaseRecord struct {
	gid        uint16
	firstLayer uint16
	numLayers  uint16
}

// colrLayerRecord 保存COLR v0单个图层字形编号与调色板索引
type colrLayerRecord struct {
	gid          uint16
	paletteIndex uint16
}

// colrV1BaseRecord 保存COLR v1 BaseGlyphList中的有序字形与Paint偏移记录
type colrV1BaseRecord struct {
	gid      uint16
	paintOff uint32
}

// colrV1ClipRecord 保存COLR v1 ClipList中的字形闭区间与裁剪框偏移记录
type colrV1ClipRecord struct {
	startGID uint16
	endGID   uint16
	boxOff   uint32
}

// colrV1ClipBox 保存COLR v1字形裁剪框的设计单位坐标
type colrV1ClipBox struct {
	xMin, yMin, xMax, yMax float64
}

// colrData 保存解析后的COLR v0/v1、CPAL多调色板与变体增量存储表
type colrData struct {
	unitsPerEm  float64
	raw         []byte
	baseRecords []colrBaseRecord
	layers      []colrLayerRecord
	palettes    [][][4]uint8
	hasV1       bool
	v1BaseOff   uint64
	v1BaseList  []byte
	v1Bases     []colrV1BaseRecord
	v1LayerOff  uint64
	v1LayerList []byte
	v1Layers    []uint32
	v1ClipList  []byte
	v1Clips     []colrV1ClipRecord
	v1VarIdxMap *deltaSetIndexMap
	v1VarStore  *itemVariationStore
}

// colrV1EvalState 保存COLR v1 Paint树递归求值时的预算、环路检测、调色板、轴坐标与裁剪框上下文
type colrV1EvalState struct {
	colr         *colrData
	palette      [][4]uint8
	varCoords    []float64
	out          []ColorGlyphLayer
	visited      map[uint16]bool
	activePaints map[uint64]bool
	steps        int
	maxLayers    int
	maxVisited   int
	hasClipBox   bool
	clipBox      [4]float64
}

// cbdtStrike 保存CBLC/CBDT单个字号档位的索引子表元信息
type cbdtStrike struct {
	ppem      int
	cblc      []byte
	cbdt      []byte
	arrOff    int
	numSubTbl int
}

// sbixStrike 保存sbix单个字号档位的原始切片、字形偏移起始位置与轮廓叠加绘制标志
type sbixStrike struct {
	ppem         int
	raw          []byte
	numGlyphs    int
	drawOutlines bool
}

// svgDocRecord 保存SVG表单个文档覆盖的字形编号闭区间及数据位置
type svgDocRecord struct {
	startGID uint16
	endGID   uint16
	data     []byte
}

// svgNSScope 保存XML元素解析或序列化时的命名空间前缀作用域链
type svgNSScope struct {
	parent      *svgNSScope
	hasDefault  bool
	defaultNS   string
	prefixToURI map[string]string
	uriToPrefix map[string]string
}

// svgXMLNode 表示用于OpenType SVG字形隔离与坐标系归一化的轻量XML树节点
type svgXMLNode struct {
	isText   bool
	text     string
	name     xml.Name
	attrs    []xml.Attr
	children []*svgXMLNode
	scope    *svgNSScope
}

// sfntColor 聚合COLR/CPAL、CBDT/CBLC、sbix与SVG彩色字形表数据
type sfntColor struct {
	unitsPerEm  float64
	ascent1000  float64
	descent1000 float64
	colr        *colrData
	cbdtStrikes []cbdtStrike
	sbixStrikes []sbixStrike
	svgDocs     []svgDocRecord
}

// parseSFNTColor 解析SFNT字体中的COLR/CPAL、CBDT/CBLC、sbix与SVG彩色字形表
// 入参: tables 字体表映射, numGlyphs 字形总数, unitsPerEm 每EM设计单位数, ascent1000 1000-EM上升高度, descent1000 1000-EM下降深度
// 返回: *sfntColor 彩色字形表聚合结构，无彩色表返回nil
func parseSFNTColor(tables map[string][]byte, numGlyphs int, unitsPerEm uint16, ascent1000, descent1000 float64) *sfntColor {
	upm := float64(unitsPerEm)
	if upm <= 0 {
		upm = 1000
	}
	sc := &sfntColor{
		unitsPerEm:  upm,
		ascent1000:  ascent1000,
		descent1000: descent1000,
	}
	hasAny := false
	if colr, cpal := tables["COLR"], tables["CPAL"]; len(colr) >= 14 && len(cpal) >= 12 {
		if cd := parseCOLRAndCPAL(colr, cpal, upm); cd != nil {
			sc.colr = cd
			hasAny = true
		}
	}
	if cblc, cbdt := tables["CBLC"], tables["CBDT"]; len(cblc) >= 8 && len(cbdt) >= 4 {
		if strikes := parseCBLCAndCBDT(cblc, cbdt); len(strikes) > 0 {
			sc.cbdtStrikes = strikes
			hasAny = true
		}
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		if strikes := parseSBIXTable(sbix, numGlyphs); len(strikes) > 0 {
			sc.sbixStrikes = strikes
			hasAny = true
		}
	}
	if svgTbl := tables["SVG "]; len(svgTbl) >= 10 {
		if docs := parseSVGTable(svgTbl); len(docs) > 0 {
			sc.svgDocs = docs
			hasAny = true
		}
	}
	if !hasAny {
		return nil
	}
	return sc
}

// readUint24BE 读取3字节大端无符号整数
// 入参: b 至少3字节的大端字节切片
// 返回: uint32 解析后的24位无符号整数
func readUint24BE(b []byte) uint32 {
	return uint32(b[0])<<16 | uint32(b[1])<<8 | uint32(b[2])
}

// readF2Dot14 读取2字节大端OpenType F2DOT14定点数
// 入参: b 至少2字节的大端字节切片
// 返回: float64 解码后的浮点数值
func readF2Dot14(b []byte) float64 {
	return float64(int16(binary.BigEndian.Uint16(b[0:2]))) / 16384.0
}

// readFixed1616 读取4字节大端OpenType Fixed(16.16)定点数
// 入参: b 至少4字节的大端字节切片
// 返回: float64 解码后的浮点数值
func readFixed1616(b []byte) float64 {
	return float64(int32(binary.BigEndian.Uint32(b[0:4]))) / 65536.0
}

// parseCOLRAndCPAL 解析COLR v0/v1表（含变体增量表）与CPAL全部调色板颜色表
// 入参: colr COLR表原始字节切片, cpal CPAL表原始字节切片, unitsPerEm 每EM设计单位数
// 返回: *colrData 解析后的COLR与多调色板结构，解析失败返回nil
func parseCOLRAndCPAL(colr, cpal []byte, unitsPerEm float64) *colrData {
	if len(colr) < 14 || len(cpal) < 14 {
		return nil
	}
	colrVer := binary.BigEndian.Uint16(colr[0:2])
	if colrVer != 0 && colrVer != 1 {
		return nil
	}
	numEntries := int(binary.BigEndian.Uint16(cpal[2:4]))
	numPalettes := int(binary.BigEndian.Uint16(cpal[4:6]))
	numRecords := int(binary.BigEndian.Uint16(cpal[6:8]))
	recOff := uint64(binary.BigEndian.Uint32(cpal[8:12]))
	if numEntries <= 0 || numPalettes <= 0 || numRecords <= 0 || 12+numPalettes*2 > len(cpal) {
		return nil
	}
	recBytes := uint64(numRecords) * 4
	if recBytes > uint64(len(cpal)) || recOff > uint64(len(cpal))-recBytes {
		return nil
	}
	records := make([][4]uint8, numRecords)
	for i := 0; i < numRecords; i++ {
		pos := int(recOff) + i*4
		records[i] = [4]uint8{cpal[pos+2], cpal[pos+1], cpal[pos], cpal[pos+3]}
	}
	palettes := make([][][4]uint8, numPalettes)
	for p := 0; p < numPalettes; p++ {
		firstIdx := int(binary.BigEndian.Uint16(cpal[12+p*2 : 14+p*2]))
		if firstIdx+numEntries > numRecords {
			if p == 0 {
				return nil
			}
			continue
		}
		palettes[p] = records[firstIdx : firstIdx+numEntries : firstIdx+numEntries]
	}
	if len(palettes) == 0 || len(palettes[0]) == 0 {
		return nil
	}
	cd := &colrData{unitsPerEm: unitsPerEm, raw: colr, palettes: palettes}
	numBase := int(binary.BigEndian.Uint16(colr[2:4]))
	baseOff := uint64(binary.BigEndian.Uint32(colr[4:8]))
	layerOff := uint64(binary.BigEndian.Uint32(colr[8:12]))
	numLayers := int(binary.BigEndian.Uint16(colr[12:14]))
	if numBase > 0 && numLayers > 0 && baseOff+uint64(numBase)*6 <= uint64(len(colr)) && layerOff+uint64(numLayers)*4 <= uint64(len(colr)) {
		bases := make([]colrBaseRecord, numBase)
		for i := 0; i < numBase; i++ {
			pos := int(baseOff) + i*6
			bases[i] = colrBaseRecord{
				gid:        binary.BigEndian.Uint16(colr[pos:]),
				firstLayer: binary.BigEndian.Uint16(colr[pos+2:]),
				numLayers:  binary.BigEndian.Uint16(colr[pos+4:]),
			}
		}
		layers := make([]colrLayerRecord, numLayers)
		for i := 0; i < numLayers; i++ {
			pos := int(layerOff) + i*4
			layers[i] = colrLayerRecord{
				gid:          binary.BigEndian.Uint16(colr[pos:]),
				paletteIndex: binary.BigEndian.Uint16(colr[pos+2:]),
			}
		}
		cd.baseRecords = bases
		cd.layers = layers
	}
	if colrVer == 1 && len(colr) >= 26 {
		bglOff := uint64(binary.BigEndian.Uint32(colr[14:18]))
		llOff := uint64(binary.BigEndian.Uint32(colr[18:22]))
		clOff := uint64(binary.BigEndian.Uint32(colr[22:26]))
		if bglOff > 0 && bglOff+4 <= uint64(len(colr)) {
			bgl := colr[bglOff:]
			cnt := uint64(binary.BigEndian.Uint32(bgl[0:4]))
			if cnt > 0 && 4+cnt*6 <= uint64(len(bgl)) {
				recs := make([]colrV1BaseRecord, int(cnt))
				for i := 0; i < int(cnt); i++ {
					p := 4 + i*6
					recs[i] = colrV1BaseRecord{
						gid:      binary.BigEndian.Uint16(bgl[p:]),
						paintOff: binary.BigEndian.Uint32(bgl[p+2:]),
					}
				}
				cd.hasV1 = true
				cd.v1BaseOff = bglOff
				cd.v1BaseList = bgl
				cd.v1Bases = recs
			}
		}
		if llOff > 0 && llOff+4 <= uint64(len(colr)) {
			ll := colr[llOff:]
			cnt := uint64(binary.BigEndian.Uint32(ll[0:4]))
			if cnt > 0 && 4+cnt*4 <= uint64(len(ll)) {
				offs := make([]uint32, int(cnt))
				for i := 0; i < int(cnt); i++ {
					offs[i] = binary.BigEndian.Uint32(ll[4+i*4:])
				}
				cd.v1LayerOff = llOff
				cd.v1LayerList = ll
				cd.v1Layers = offs
			}
		}
		if clOff > 0 && clOff+5 <= uint64(len(colr)) {
			cl := colr[clOff:]
			if cl[0] == 1 {
				cnt := uint64(binary.BigEndian.Uint32(cl[1:5]))
				if cnt > 0 && 5+cnt*7 <= uint64(len(cl)) {
					clips := make([]colrV1ClipRecord, int(cnt))
					for i := 0; i < int(cnt); i++ {
						p := 5 + i*7
						clips[i] = colrV1ClipRecord{
							startGID: binary.BigEndian.Uint16(cl[p:]),
							endGID:   binary.BigEndian.Uint16(cl[p+2:]),
							boxOff:   readUint24BE(cl[p+4 : p+7]),
						}
					}
					cd.v1ClipList = cl
					cd.v1Clips = clips
				}
			}
		}
		if len(colr) >= 34 {
			vimOff := uint64(binary.BigEndian.Uint32(colr[26:30]))
			ivsOff := uint64(binary.BigEndian.Uint32(colr[30:34]))
			if vimOff > 0 && vimOff < uint64(len(colr)) {
				cd.v1VarIdxMap = parseDeltaSetIndexMap(colr[vimOff:])
			}
			if ivsOff > 0 && ivsOff < uint64(len(colr)) {
				cd.v1VarStore = parseItemVariationStore(colr[ivsOff:])
			}
		}
	}
	if len(cd.baseRecords) == 0 && !cd.hasV1 {
		return nil
	}
	return cd
}

// colrTransformPt 将2x3仿射矩阵作用于二维点
// 入参: m 2x3仿射矩阵, x 原始X坐标, y 原始Y坐标
// 返回: float64 变换后X坐标, float64 变换后Y坐标
func colrTransformPt(m [6]float64, x, y float64) (float64, float64) {
	return m[0]*x + m[2]*y + m[4], m[1]*x + m[3]*y + m[5]
}

// colrTranslateMat 构造平移2x3仿射矩阵
// 入参: dx X方向平移量, dy Y方向平移量
// 返回: [6]float64 平移2x3仿射矩阵
func colrTranslateMat(dx, dy float64) [6]float64 {
	return [6]float64{1, 0, 0, 1, dx, dy}
}

// colrAroundCenterMat 构造绕指定中心点执行线性矩阵的复合仿射矩阵
// 入参: cx 中心点X坐标, cy 中心点Y坐标, lin 线性变换2x3矩阵
// 返回: [6]float64 绕中心点复合后的2x3仿射矩阵
func colrAroundCenterMat(cx, cy float64, lin [6]float64) [6]float64 {
	return mulAffine(mulAffine(colrTranslateMat(cx, cy), lin), colrTranslateMat(-cx, -cy))
}

// colrNormalizeMatrix 将设计单位2x3仿射矩阵的平移分量归一化到1-EM空间
// 入参: m 设计单位2x3仿射矩阵, invUPM 1/unitsPerEm缩放因子
// 返回: [6]float64 归一化后的2x3仿射矩阵, bool 是否为非单位变换矩阵
func colrNormalizeMatrix(m [6]float64, invUPM float64) ([6]float64, bool) {
	out := [6]float64{m[0], m[1], m[2], m[3], m[4] * invUPM, m[5] * invUPM}
	isIdent := math.Abs(out[0]-1) < 1e-9 && math.Abs(out[1]) < 1e-9 && math.Abs(out[2]) < 1e-9 && math.Abs(out[3]-1) < 1e-9 && math.Abs(out[4]) < 1e-9 && math.Abs(out[5]) < 1e-9
	return out, !isIdent
}

// colrScaleAlpha 将RGBA8颜色的透明度乘以缩放因子并钳制到[0,255]
// 入参: c RGBA8原始颜色, a 透明度缩放因子[0,1]
// 返回: [4]uint8 缩放透明度后的RGBA8颜色
func colrScaleAlpha(c [4]uint8, a float64) [4]uint8 {
	if a < 0 {
		a = 0
	}
	if a > 1 {
		a = 1
	}
	c[3] = uint8(math.Round(float64(c[3]) * a))
	return c
}

// colrUnwrapPaintTransform 逐层解包包裹纯色或渐变画刷的COLR v1变换节点并合并矩阵（含可变增量与活动路径防环）
// 入参: raw COLR原始字节切片, absOff 当前Paint在COLR表中的绝对偏移, curMat 累积仿射矩阵, colr COLR表结构, coords 归一化可变轴坐标, active 活动路径偏移集合, steps 节点访问步数指针, depth 当前递归深度
// 返回: []byte 解包后的叶节点Paint切片, [6]float64 合并后的仿射矩阵, bool 解包是否有效
func colrUnwrapPaintTransform(raw []byte, absOff uint64, curMat [6]float64, colr *colrData, coords []float64, active map[uint64]bool, steps *int, depth int) ([]byte, [6]float64, bool) {
	for depth < colrV1MaxDepth && absOff < uint64(len(raw)) {
		if active[absOff] || (steps != nil && *steps >= colrV1MaxVisited) {
			return nil, curMat, false
		}
		if steps != nil {
			*steps++
		}
		paint := raw[absOff:]
		fmtID := paint[0]
		subOff, localMat, isXform := decodeCOLRV1Transform(paint, fmtID, colr, coords)
		if !isXform {
			return paint, curMat, true
		}
		if subOff == 0 || uint64(subOff) >= uint64(len(paint)) {
			return nil, curMat, false
		}
		curMat = mulAffine(curMat, localMat)
		absOff += uint64(subOff)
		depth++
	}
	if absOff >= uint64(len(raw)) || active[absOff] {
		return nil, curMat, false
	}
	return raw[absOff:], curMat, true
}

// decodeCOLRV1Transform 解析COLR v1 Format 12..31变换节点的子Paint偏移与局部仿射矩阵（自动应用PaintVar*变体增量）
// 入参: paint Paint节点字节切片, fmtID Paint格式编号, colr COLR表结构（用于查询ItemVariationStore）, coords 归一化可变轴坐标
// 返回: uint32 子Paint相对偏移, [6]float64 局部2x3仿射矩阵, bool 是否为变换节点
func decodeCOLRV1Transform(paint []byte, fmtID uint8, colr *colrData, coords []float64) (uint32, [6]float64, bool) {
	switch fmtID {
	case 12, 13:
		if len(paint) < 7 {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		trOff := readUint24BE(paint[4:7])
		need := uint64(24)
		if fmtID == 13 {
			need = 28
		}
		if uint64(trOff)+need > uint64(len(paint)) {
			return 0, [6]float64{}, false
		}
		t := paint[trOff:]
		m := [6]float64{
			readFixed1616(t[0:4]),
			readFixed1616(t[4:8]),
			readFixed1616(t[8:12]),
			readFixed1616(t[12:16]),
			readFixed1616(t[16:20]),
			readFixed1616(t[20:24]),
		}
		if fmtID == 13 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(t[24:28])
			if vb != 0xFFFFFFFF {
				for i := uint32(0); i < 6; i++ {
					m[i] += colr.varFixedDelta(vb+i, coords)
				}
			}
		}
		return subOff, m, true
	case 14, 15:
		need := 8
		if fmtID == 15 {
			need = 12
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		dx := float64(int16(binary.BigEndian.Uint16(paint[4:6])))
		dy := float64(int16(binary.BigEndian.Uint16(paint[6:8])))
		if fmtID == 15 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[8:12])
			if vb != 0xFFFFFFFF {
				dx += colr.varDelta(vb, coords)
				dy += colr.varDelta(vb+1, coords)
			}
		}
		return subOff, colrTranslateMat(dx, dy), true
	case 16, 17:
		need := 8
		if fmtID == 17 {
			need = 12
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		sx := readF2Dot14(paint[4:6])
		sy := readF2Dot14(paint[6:8])
		if fmtID == 17 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[8:12])
			if vb != 0xFFFFFFFF {
				sx += colr.varF2Dot14Delta(vb, coords)
				sy += colr.varF2Dot14Delta(vb+1, coords)
			}
		}
		return subOff, [6]float64{sx, 0, 0, sy, 0, 0}, true
	case 18, 19:
		need := 12
		if fmtID == 19 {
			need = 16
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		sx := readF2Dot14(paint[4:6])
		sy := readF2Dot14(paint[6:8])
		cx := float64(int16(binary.BigEndian.Uint16(paint[8:10])))
		cy := float64(int16(binary.BigEndian.Uint16(paint[10:12])))
		if fmtID == 19 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[12:16])
			if vb != 0xFFFFFFFF {
				sx += colr.varF2Dot14Delta(vb, coords)
				sy += colr.varF2Dot14Delta(vb+1, coords)
				cx += colr.varDelta(vb+2, coords)
				cy += colr.varDelta(vb+3, coords)
			}
		}
		return subOff, colrAroundCenterMat(cx, cy, [6]float64{sx, 0, 0, sy, 0, 0}), true
	case 20, 21:
		need := 6
		if fmtID == 21 {
			need = 10
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		sc := readF2Dot14(paint[4:6])
		if fmtID == 21 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[6:10])
			if vb != 0xFFFFFFFF {
				sc += colr.varF2Dot14Delta(vb, coords)
			}
		}
		return subOff, [6]float64{sc, 0, 0, sc, 0, 0}, true
	case 22, 23:
		need := 10
		if fmtID == 23 {
			need = 14
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		sc := readF2Dot14(paint[4:6])
		cx := float64(int16(binary.BigEndian.Uint16(paint[6:8])))
		cy := float64(int16(binary.BigEndian.Uint16(paint[8:10])))
		if fmtID == 23 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[10:14])
			if vb != 0xFFFFFFFF {
				sc += colr.varF2Dot14Delta(vb, coords)
				cx += colr.varDelta(vb+1, coords)
				cy += colr.varDelta(vb+2, coords)
			}
		}
		return subOff, colrAroundCenterMat(cx, cy, [6]float64{sc, 0, 0, sc, 0, 0}), true
	case 24, 25:
		need := 6
		if fmtID == 25 {
			need = 10
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		ang := readF2Dot14(paint[4:6])
		if fmtID == 25 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[6:10])
			if vb != 0xFFFFFFFF {
				ang += colr.varF2Dot14Delta(vb, coords)
			}
		}
		rad := ang * math.Pi
		cs, sn := math.Cos(rad), math.Sin(rad)
		return subOff, [6]float64{cs, sn, -sn, cs, 0, 0}, true
	case 26, 27:
		need := 10
		if fmtID == 27 {
			need = 14
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		ang := readF2Dot14(paint[4:6])
		cx := float64(int16(binary.BigEndian.Uint16(paint[6:8])))
		cy := float64(int16(binary.BigEndian.Uint16(paint[8:10])))
		if fmtID == 27 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[10:14])
			if vb != 0xFFFFFFFF {
				ang += colr.varF2Dot14Delta(vb, coords)
				cx += colr.varDelta(vb+1, coords)
				cy += colr.varDelta(vb+2, coords)
			}
		}
		rad := ang * math.Pi
		cs, sn := math.Cos(rad), math.Sin(rad)
		return subOff, colrAroundCenterMat(cx, cy, [6]float64{cs, sn, -sn, cs, 0, 0}), true
	case 28, 29:
		need := 8
		if fmtID == 29 {
			need = 12
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		xAng := readF2Dot14(paint[4:6])
		yAng := readF2Dot14(paint[6:8])
		if fmtID == 29 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[8:12])
			if vb != 0xFFFFFFFF {
				xAng += colr.varF2Dot14Delta(vb, coords)
				yAng += colr.varF2Dot14Delta(vb+1, coords)
			}
		}
		tx := math.Tan(xAng * math.Pi)
		ty := math.Tan(yAng * math.Pi)
		return subOff, [6]float64{1, ty, -tx, 1, 0, 0}, true
	case 30, 31:
		need := 12
		if fmtID == 31 {
			need = 16
		}
		if len(paint) < need {
			return 0, [6]float64{}, false
		}
		subOff := readUint24BE(paint[1:4])
		xAng := readF2Dot14(paint[4:6])
		yAng := readF2Dot14(paint[6:8])
		cx := float64(int16(binary.BigEndian.Uint16(paint[8:10])))
		cy := float64(int16(binary.BigEndian.Uint16(paint[10:12])))
		if fmtID == 31 && len(coords) > 0 && colr != nil {
			vb := binary.BigEndian.Uint32(paint[12:16])
			if vb != 0xFFFFFFFF {
				xAng += colr.varF2Dot14Delta(vb, coords)
				yAng += colr.varF2Dot14Delta(vb+1, coords)
				cx += colr.varDelta(vb+2, coords)
				cy += colr.varDelta(vb+3, coords)
			}
		}
		tx := math.Tan(xAng * math.Pi)
		ty := math.Tan(yAng * math.Pi)
		return subOff, colrAroundCenterMat(cx, cy, [6]float64{1, ty, -tx, 1, 0, 0}), true
	}
	return 0, [6]float64{}, false
}

// parseCBLCAndCBDT 解析CBLC位图尺寸索引表并与CBDT配对
// 入参: cblc CBLC表原始字节切片, cbdt CBDT表原始字节切片
// 返回: []cbdtStrike 解析后的字号档位列表
func parseCBLCAndCBDT(cblc, cbdt []byte) []cbdtStrike {
	if len(cblc) < 8 || len(cbdt) < 4 {
		return nil
	}
	numSizesU := binary.BigEndian.Uint32(cblc[4:8])
	if numSizesU == 0 || numSizesU > 64 || uint64(8)+uint64(numSizesU)*48 > uint64(len(cblc)) {
		return nil
	}
	numSizes := int(numSizesU)
	strikes := make([]cbdtStrike, 0, numSizes)
	for i := 0; i < numSizes; i++ {
		off := 8 + i*48
		arrOffU := uint64(binary.BigEndian.Uint32(cblc[off : off+4]))
		numSubU := uint64(binary.BigEndian.Uint32(cblc[off+8 : off+12]))
		ppem := int(cblc[off+45])
		if ppem == 0 {
			ppem = int(cblc[off+44])
		}
		if numSubU == 0 || arrOffU > uint64(len(cblc)) || numSubU*8 > uint64(len(cblc))-arrOffU {
			continue
		}
		strikes = append(strikes, cbdtStrike{
			ppem:      ppem,
			cblc:      cblc,
			cbdt:      cbdt,
			arrOff:    int(arrOffU),
			numSubTbl: int(numSubU),
		})
	}
	return strikes
}

// parseSBIXTable 解析Apple sbix彩色位图字体表的flags与所有有效字号档位并过滤ppem为0的异常档位
// 入参: sbix sbix表原始字节切片, numGlyphs 字形总数
// 返回: []sbixStrike 解析后的字号档位列表
func parseSBIXTable(sbix []byte, numGlyphs int) []sbixStrike {
	if len(sbix) < 8 {
		return nil
	}
	flags := binary.BigEndian.Uint16(sbix[2:4])
	drawOutlines := flags&0x0002 != 0
	numStrikesU := binary.BigEndian.Uint32(sbix[4:8])
	if numStrikesU == 0 || numStrikesU > 64 || uint64(8)+uint64(numStrikesU)*4 > uint64(len(sbix)) {
		return nil
	}
	numStrikes := int(numStrikesU)
	strikes := make([]sbixStrike, 0, numStrikes)
	for i := 0; i < numStrikes; i++ {
		sOff := uint64(binary.BigEndian.Uint32(sbix[8+i*4:]))
		if sOff > uint64(len(sbix)) || uint64(len(sbix))-sOff < 4 {
			continue
		}
		raw := sbix[sOff:]
		ppem := int(binary.BigEndian.Uint16(raw[0:2]))
		if ppem <= 0 {
			continue
		}
		ng := numGlyphs
		if ng <= 0 {
			ng = (len(raw)-4)/4 - 1
		}
		if ng <= 0 || uint64(4)+uint64(ng+1)*4 > uint64(len(raw)) {
			continue
		}
		strikes = append(strikes, sbixStrike{ppem: ppem, raw: raw, numGlyphs: ng, drawOutlines: drawOutlines})
	}
	return strikes
}

// parseSVGTable 解析OpenType SVG彩色字形文档列表表
// 入参: svgTbl SVG表原始字节切片
// 返回: []svgDocRecord 解析后的SVG文档范围记录列表
func parseSVGTable(svgTbl []byte) []svgDocRecord {
	if len(svgTbl) < 10 {
		return nil
	}
	listOff := uint64(binary.BigEndian.Uint32(svgTbl[2:6]))
	if listOff+2 > uint64(len(svgTbl)) {
		return nil
	}
	list := svgTbl[listOff:]
	numEntries := int(binary.BigEndian.Uint16(list[0:2]))
	if numEntries <= 0 || 2+numEntries*12 > len(list) {
		return nil
	}
	docs := make([]svgDocRecord, 0, numEntries)
	for i := 0; i < numEntries; i++ {
		pos := 2 + i*12
		stGID := binary.BigEndian.Uint16(list[pos:])
		edGID := binary.BigEndian.Uint16(list[pos+2:])
		docOff := uint64(binary.BigEndian.Uint32(list[pos+4:]))
		docLen := uint64(binary.BigEndian.Uint32(list[pos+8:]))
		if docLen == 0 || docOff > uint64(len(list)) || docLen > uint64(len(list))-docOff {
			continue
		}
		docs = append(docs, svgDocRecord{
			startGID: stGID,
			endGID:   edGID,
			data:     list[docOff : docOff+docLen],
		})
	}
	return docs
}

// decodeMaybeGzipSVG 解压可选gzip压缩的OpenType SVG文档切片并在超限时明确返回错误
// 入参: raw 原始或gzip压缩的SVG字节切片
// 返回: []byte 解压后的SVG字节切片, error 解压失败、空文档或超出安全上限错误
func decodeMaybeGzipSVG(raw []byte) ([]byte, error) {
	return decodeMaybeGzipSVGWithLimit(raw, 0)
}

// decodeMaybeGzipSVGWithLimit 按指定字节上限解压可选gzip压缩的OpenType SVG文档切片（maxBytes为0默认8MiB，负值不限）
// 入参: raw 原始或gzip压缩的SVG字节切片, maxBytes 解压字节上限
// 返回: []byte 解压后的SVG字节切片, error 解压失败、空文档或超出安全上限错误
func decodeMaybeGzipSVGWithLimit(raw []byte, maxBytes int64) ([]byte, error) {
	if len(raw) >= 2 && raw[0] == 0x1F && raw[1] == 0x8B {
		gr, err := gzip.NewReader(bytes.NewReader(raw))
		if err != nil {
			return nil, err
		}
		defer gr.Close()
		var out []byte
		if maxBytes < 0 {
			out, err = io.ReadAll(gr)
		} else {
			limit := maxBytes
			if limit == 0 {
				limit = colorMaxSVGGzipBytes
			}
			out, err = io.ReadAll(io.LimitReader(gr, limit+1))
			if err == nil && int64(len(out)) > limit {
				return nil, fmt.Errorf("gzip SVG exceeds size limit")
			}
		}
		if err != nil {
			return nil, err
		}
		if len(out) == 0 {
			return nil, fmt.Errorf("empty gzip SVG")
		}
		return out, nil
	}
	if len(raw) == 0 {
		return nil, fmt.Errorf("empty SVG")
	}
	return raw, nil
}

// parsePNGDimensions 从PNG IHDR头快速提取位图宽高（像素）
// 入参: data PNG字节切片
// 返回: int 位图像素宽度, int 位图像素高度, bool 是否解析成功
func parsePNGDimensions(data []byte) (int, int, bool) {
	if len(data) >= 24 && string(data[0:8]) == "\x89PNG\r\n\x1a\n" && string(data[12:16]) == "IHDR" {
		w := binary.BigEndian.Uint32(data[16:20])
		h := binary.BigEndian.Uint32(data[20:24])
		if w > 0 && h > 0 && w <= 0x7FFFFFFF && h <= 0x7FFFFFFF {
			return int(w), int(h), true
		}
	}
	return 0, 0, false
}

// svgScopeWithAttrs 基于父级命名空间作用域与当前元素属性构建生效作用域
// 入参: parent 父级命名空间作用域, attrs 当前元素属性切片
// 返回: *svgNSScope 当前元素生效的命名空间作用域
func svgScopeWithAttrs(parent *svgNSScope, attrs []xml.Attr) *svgNSScope {
	var sc *svgNSScope
	for _, a := range attrs {
		if a.Name.Space == "" && a.Name.Local == "xmlns" {
			if sc == nil {
				sc = &svgNSScope{parent: parent}
			}
			sc.hasDefault = true
			sc.defaultNS = a.Value
		} else if a.Name.Space == "xmlns" && a.Name.Local != "" {
			if sc == nil {
				sc = &svgNSScope{parent: parent}
			}
			if sc.prefixToURI == nil {
				sc.prefixToURI = make(map[string]string)
				sc.uriToPrefix = make(map[string]string)
			}
			sc.prefixToURI[a.Name.Local] = a.Value
			if a.Value != "" {
				if _, exists := sc.uriToPrefix[a.Value]; !exists {
					sc.uriToPrefix[a.Value] = a.Name.Local
				}
			}
		}
	}
	if sc == nil {
		return parent
	}
	return sc
}

// svgScopeDefaultNS 查找命名空间作用域链中当前生效的默认命名空间URI
// 入参: sc 命名空间作用域指针
// 返回: string 默认命名空间URI，无默认命名空间返回空串
func svgScopeDefaultNS(sc *svgNSScope) string {
	for cur := sc; cur != nil; cur = cur.parent {
		if cur.hasDefault {
			return cur.defaultNS
		}
	}
	return ""
}

// svgScopeURIForPrefix 查找命名空间作用域链中指定前缀当前绑定的URI
// 入参: sc 命名空间作用域指针, prefix 命名空间前缀
// 返回: string 绑定URI, bool 是否存在绑定
func svgScopeURIForPrefix(sc *svgNSScope, prefix string) (string, bool) {
	for cur := sc; cur != nil; cur = cur.parent {
		if cur.prefixToURI != nil {
			if uri, ok := cur.prefixToURI[prefix]; ok {
				return uri, true
			}
		}
	}
	return "", false
}

// svgScopePrefixForURI 查找命名空间作用域链中指向目标URI且未被内层遮蔽的有效前缀
// 入参: sc 命名空间作用域指针, uri 目标命名空间URI
// 返回: string 有效前缀名, bool 是否找到有效绑定
func svgScopePrefixForURI(sc *svgNSScope, uri string) (string, bool) {
	for cur := sc; cur != nil; cur = cur.parent {
		if cur.uriToPrefix != nil {
			if p, ok := cur.uriToPrefix[uri]; ok {
				if bound, bok := svgScopeURIForPrefix(sc, p); bok && bound == uri {
					return p, true
				}
			}
		}
		if cur.prefixToURI != nil {
			best := ""
			for p, v := range cur.prefixToURI {
				if v != uri {
					continue
				}
				if bound, bok := svgScopeURIForPrefix(sc, p); bok && bound == uri {
					if best == "" || p < best {
						best = p
					}
				}
			}
			if best != "" {
				return best, true
			}
		}
	}
	return "", false
}

// svgIsBarePrefixName 判断命名空间字符串是否为未声明的无URI前缀名（不含冒号、斜杠与空白）
// 入参: s 待检测字符串
// 返回: bool 是否为无URI前缀名
func svgIsBarePrefixName(s string) bool {
	if s == "" {
		return false
	}
	for i := 0; i < len(s); i++ {
		b := s[i]
		if b == ':' || b == '/' || b == ' ' || b == '\t' || b == '\r' || b == '\n' {
			return false
		}
	}
	return true
}

// svgResolveNSPrefix 为指定命名空间URI解析或按需补齐当前元素作用域内的前缀绑定
// 入参: uri 命名空间URI, preferScope 节点解析时的原始命名空间作用域, curScope 当前输出作用域指针的指针, ownScope 当前节点是否已独占新作用域标记指针, extraDecls 需补写的xmlns属性列表指针
// 返回: string 用于序列化的前缀名
func svgResolveNSPrefix(uri string, preferScope *svgNSScope, curScope **svgNSScope, ownScope *bool, extraDecls *[]xml.Attr) string {
	if uri == "xml" || uri == svgXMLNSURI {
		return "xml"
	}
	if p, ok := svgScopePrefixForURI(*curScope, uri); ok {
		return p
	}
	origP, hasOrig := svgScopePrefixForURI(preferScope, uri)
	if !hasOrig && uri != svgNamespaceURI && uri != svgXLinkNSURI && svgIsBarePrefixName(uri) {
		return uri
	}
	prefix := ""
	if hasOrig && origP != "" && origP != "xml" && origP != "xmlns" {
		if _, used := svgScopeURIForPrefix(*curScope, origP); !used {
			prefix = origP
		}
	}
	if prefix == "" && uri == svgXLinkNSURI {
		if _, used := svgScopeURIForPrefix(*curScope, "xlink"); !used {
			prefix = "xlink"
		}
	}
	if prefix == "" && uri == svgNamespaceURI {
		if _, used := svgScopeURIForPrefix(*curScope, "svg"); !used {
			prefix = "svg"
		}
	}
	if prefix == "" {
		for idx := 1; ; idx++ {
			cand := "ns" + strconv.Itoa(idx)
			if _, used := svgScopeURIForPrefix(*curScope, cand); !used {
				prefix = cand
				break
			}
		}
	}
	if !*ownScope {
		*curScope = &svgNSScope{parent: *curScope}
		*ownScope = true
	}
	if (*curScope).prefixToURI == nil {
		(*curScope).prefixToURI = make(map[string]string)
		(*curScope).uriToPrefix = make(map[string]string)
	}
	(*curScope).prefixToURI[prefix] = uri
	(*curScope).uriToPrefix[uri] = prefix
	*extraDecls = append(*extraDecls, xml.Attr{Name: xml.Name{Space: "xmlns", Local: prefix}, Value: uri})
	return prefix
}

// isSVGResourceTag 判断SVG元素本地标签名是否属于非直接渲染的资源、样式或元数据定义元素
// 入参: local 元素本地标签名
// 返回: bool 是否为资源、样式或元数据元素
func isSVGResourceTag(local string) bool {
	switch local {
	case "defs", "style", "linearGradient", "radialGradient", "meshGradient", "meshgradient", "solidColor", "solidcolor", "clipPath", "mask", "pattern", "symbol", "filter", "marker", "hatch", "title", "desc", "metadata":
		return true
	}
	return false
}

// parseSVGXMLTree 将SVG字节流解析为轻量XML节点树并检测嵌套深度上限与XML语法错误
// 入参: raw SVG文档原始字节切片
// 返回: *svgXMLNode 解析后的XML根节点, bool 是否超出安全嵌套深度上限, error XML语法错误
func parseSVGXMLTree(raw []byte) (*svgXMLNode, bool, error) {
	dec := xml.NewDecoder(bytes.NewReader(raw))
	var stack []*svgXMLNode
	var root *svgXMLNode
	for {
		tok, err := dec.Token()
		if err != nil {
			if err == io.EOF {
				break
			}
			return nil, false, err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			if len(stack) >= svgMaxXMLDepth {
				return nil, true, nil
			}
			var parentScope *svgNSScope
			if len(stack) > 0 {
				parentScope = stack[len(stack)-1].scope
			}
			attrs := append([]xml.Attr(nil), t.Attr...)
			node := &svgXMLNode{
				name:  t.Name,
				attrs: attrs,
				scope: svgScopeWithAttrs(parentScope, attrs),
			}
			if len(stack) == 0 {
				root = node
			} else {
				p := stack[len(stack)-1]
				p.children = append(p.children, node)
			}
			stack = append(stack, node)
		case xml.EndElement:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		case xml.CharData:
			if len(stack) > 0 && len(t) > 0 {
				p := stack[len(stack)-1]
				p.children = append(p.children, &svgXMLNode{isText: true, text: string(t)})
			}
		}
	}
	if len(stack) != 0 {
		return nil, false, io.ErrUnexpectedEOF
	}
	return root, false, nil
}

// svgNodeAttr 查找XML节点指定无命名空间本地属性名的值
// 入参: n XML节点指针, local 属性本地名称
// 返回: string 属性值, bool 是否存在该属性
func svgNodeAttr(n *svgXMLNode, local string) (string, bool) {
	for _, a := range n.attrs {
		if a.Name.Space == "" && a.Name.Local == local {
			return a.Value, true
		}
	}
	return "", false
}

// parseSVGViewBox 解析SVG viewBox属性四元组
// 入参: val viewBox属性字符串
// 返回: float64 原点X, float64 原点Y, float64 视口宽度, float64 视口高度, bool 是否解析有效
func parseSVGViewBox(val string) (vx, vy, vw, vh float64, ok bool) {
	clean := strings.ReplaceAll(val, ",", " ")
	fields := strings.Fields(clean)
	if len(fields) != 4 {
		return 0, 0, 0, 0, false
	}
	var vals [4]float64
	for i := 0; i < 4; i++ {
		v, err := strconv.ParseFloat(fields[i], 64)
		if err != nil || !isFinite(v) {
			return 0, 0, 0, 0, false
		}
		vals[i] = v
	}
	if vals[2] <= 0 || vals[3] <= 0 {
		return 0, 0, 0, 0, false
	}
	return vals[0], vals[1], vals[2], vals[3], true
}

// svgSubtreeHasNegativeY 检测SVG节点子树中是否存在OpenType基线负Y坐标
// 入参: n XML节点指针
// 返回: bool 是否检测到负Y坐标
func svgSubtreeHasNegativeY(n *svgXMLNode) bool {
	return svgSubtreeHasNegativeYDepth(n, 0)
}

// svgSubtreeHasNegativeYDepth 按嵌套深度上限检测SVG节点子树中是否存在OpenType基线负Y坐标
// 入参: n XML节点指针, depth 当前递归深度
// 返回: bool 是否检测到负Y坐标
func svgSubtreeHasNegativeYDepth(n *svgXMLNode, depth int) bool {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return false
	}
	if isSVGResourceTag(n.name.Local) {
		return false
	}
	for _, a := range n.attrs {
		if a.Name.Space != "" {
			continue
		}
		switch a.Name.Local {
		case "y", "cy", "y1", "y2":
			v, err := strconv.ParseFloat(strings.TrimSpace(strings.TrimSuffix(a.Value, "px")), 64)
			if err == nil && v < 0 {
				return true
			}
		case "d":
			if strings.Contains(a.Value, " -") || strings.Contains(a.Value, ",-") {
				return true
			}
		}
	}
	for _, ch := range n.children {
		if svgSubtreeHasNegativeYDepth(ch, depth+1) {
			return true
		}
	}
	return false
}

// svgSubtreeContainsID 判断XML子树中是否包含指定id属性节点
// 入参: n XML节点指针, targetID 目标元素ID
// 返回: bool 是否包含目标ID节点
func svgSubtreeContainsID(n *svgXMLNode, targetID string) bool {
	return svgSubtreeContainsIDDepth(n, targetID, 0)
}

// svgSubtreeContainsIDDepth 按嵌套深度上限判断XML子树中是否包含指定id属性节点
// 入参: n XML节点指针, targetID 目标元素ID, depth 当前递归深度
// 返回: bool 是否包含目标ID节点
func svgSubtreeContainsIDDepth(n *svgXMLNode, targetID string, depth int) bool {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return false
	}
	if id, ok := svgNodeAttr(n, "id"); ok && id == targetID {
		return true
	}
	for _, ch := range n.children {
		if svgSubtreeContainsIDDepth(ch, targetID, depth+1) {
			return true
		}
	}
	return false
}

// svgFilterTargetSubtree 剪枝XML子树仅保留到达指定id目标节点（或直接引用该id的use节点）所需的祖先链、同级资源定义与目标完整子树
// 入参: n XML节点指针, targetID 目标元素ID
// 返回: *svgXMLNode 剪枝后的节点子树，未命中返回nil
func svgFilterTargetSubtree(n *svgXMLNode, targetID string) *svgXMLNode {
	return svgFilterTargetSubtreeDepth(n, targetID, 0)
}

// svgFilterTargetSubtreeDepth 按嵌套深度上限剪枝XML子树仅保留目标ID相关路径
// 入参: n XML节点指针, targetID 目标元素ID, depth 当前递归深度
// 返回: *svgXMLNode 剪枝后的节点子树，未命中或超深返回nil
func svgFilterTargetSubtreeDepth(n *svgXMLNode, targetID string, depth int) *svgXMLNode {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return nil
	}
	if id, ok := svgNodeAttr(n, "id"); ok && id == targetID {
		return n
	}
	if ref := svgUseTargetID(n); ref != "" && ref == targetID {
		return n
	}
	var kept []*svgXMLNode
	hasTargetHit := false
	for _, ch := range n.children {
		if ch.isText {
			continue
		}
		if isSVGResourceTag(ch.name.Local) {
			kept = append(kept, ch)
			continue
		}
		if sub := svgFilterTargetSubtreeDepth(ch, targetID, depth+1); sub != nil {
			kept = append(kept, sub)
			hasTargetHit = true
		}
	}
	if !hasTargetHit {
		return nil
	}
	return &svgXMLNode{name: n.name, attrs: n.attrs, children: kept, scope: n.scope}
}

// svgNodeEqualsFiltered 判断XML节点剪枝结果是否保留了原节点全部非文本分支
// 入参: orig 原XML节点指针, filtered 剪枝后的XML节点指针
// 返回: bool 是否完全等价（无多余兄弟分支）
func svgNodeEqualsFiltered(orig, filtered *svgXMLNode) bool {
	return svgNodeEqualsFilteredDepth(orig, filtered, 0)
}

// svgNodeEqualsFilteredDepth 按嵌套深度上限判断XML节点剪枝结果是否与原节点等价
// 入参: orig 原XML节点指针, filtered 剪枝后的XML节点指针, depth 当前递归深度
// 返回: bool 是否完全等价
func svgNodeEqualsFilteredDepth(orig, filtered *svgXMLNode, depth int) bool {
	if orig == nil || filtered == nil {
		return orig == filtered
	}
	if orig == filtered {
		return true
	}
	if depth >= svgMaxXMLDepth {
		return false
	}
	oi := 0
	for _, ch := range orig.children {
		if ch.isText {
			continue
		}
		if oi >= len(filtered.children) || !svgNodeEqualsFilteredDepth(ch, filtered.children[oi], depth+1) {
			return false
		}
		oi++
	}
	return oi == len(filtered.children)
}

// svgNeedsTargetIsolation 判断SVG文档渲染指定字形ID时是否存在无关兄弟子树或仅定义于资源容器中而需执行隔离提取
// 入参: root SVG根节点指针, targetID 目标字形ID
// 返回: bool 是否需要执行目标子树隔离
func svgNeedsTargetIsolation(root *svgXMLNode, targetID string) bool {
	if root == nil {
		return false
	}
	foundInBody := false
	for _, ch := range root.children {
		if ch.isText || isSVGResourceTag(ch.name.Local) {
			continue
		}
		kept := svgFilterTargetSubtree(ch, targetID)
		if kept == nil || !svgNodeEqualsFiltered(ch, kept) {
			return true
		}
		foundInBody = true
	}
	return !foundInBody
}

// svgMarkSubtreeNodes 递归记录XML子树中已保留的节点指针集合
// 入参: n XML节点指针, seen 已保留节点指针集合
func svgMarkSubtreeNodes(n *svgXMLNode, seen map[*svgXMLNode]bool) {
	svgMarkSubtreeNodesDepth(n, seen, 0)
}

// svgMarkSubtreeNodesDepth 按嵌套深度上限递归记录XML子树中已保留的节点指针集合
// 入参: n XML节点指针, seen 已保留节点指针集合, depth 当前递归深度
func svgMarkSubtreeNodesDepth(n *svgXMLNode, seen map[*svgXMLNode]bool, depth int) {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return
	}
	seen[n] = true
	for _, ch := range n.children {
		svgMarkSubtreeNodesDepth(ch, seen, depth+1)
	}
}

// svgCollectDetachedStyles 递归提取原XML子树中未被保留集合包含的嵌套style元素节点
// 入参: n XML节点指针, kept 已保留节点指针集合, out 提取出的style节点切片指针
func svgCollectDetachedStyles(n *svgXMLNode, kept map[*svgXMLNode]bool, out *[]*svgXMLNode) {
	svgCollectDetachedStylesDepth(n, kept, out, 0)
}

// svgCollectDetachedStylesDepth 按嵌套深度上限提取未被保留集合包含的嵌套style元素节点
// 入参: n XML节点指针, kept 已保留节点指针集合, out 提取出的style节点切片指针, depth 当前递归深度
func svgCollectDetachedStylesDepth(n *svgXMLNode, kept map[*svgXMLNode]bool, out *[]*svgXMLNode, depth int) {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return
	}
	if n.name.Local == "style" {
		if !kept[n] {
			*out = append(*out, n)
			kept[n] = true
		}
		return
	}
	for _, ch := range n.children {
		svgCollectDetachedStylesDepth(ch, kept, out, depth+1)
	}
}

// writeSVGXMLNodeWithScope 按当前命名空间作用域链与深度上限将轻量XML节点树序列化为语法合法的SVG XML字节
// 入参: buf 目标字节缓冲, n XML节点指针, parentScope 父级命名空间作用域, depth 当前递归深度
func writeSVGXMLNodeWithScope(buf *bytes.Buffer, n *svgXMLNode, parentScope *svgNSScope, depth int) {
	if n == nil || depth >= svgMaxXMLDepth {
		return
	}
	if n.isText {
		_ = xml.EscapeText(buf, []byte(n.text))
		return
	}
	curScope := svgScopeWithAttrs(parentScope, n.attrs)
	ownScope := curScope != parentScope
	var extraDecls []xml.Attr
	tagName := n.name.Local
	if n.name.Space != "" && n.name.Space != svgScopeDefaultNS(curScope) {
		p := svgResolveNSPrefix(n.name.Space, n.scope, &curScope, &ownScope, &extraDecls)
		tagName = p + ":" + n.name.Local
	}
	attrNames := make([]string, len(n.attrs))
	for i, a := range n.attrs {
		switch {
		case a.Name.Space == "" && a.Name.Local == "xmlns":
			attrNames[i] = "xmlns"
		case a.Name.Space == "xmlns":
			attrNames[i] = "xmlns:" + a.Name.Local
		case a.Name.Space == "":
			attrNames[i] = a.Name.Local
		case a.Name.Space == "xml" || a.Name.Space == svgXMLNSURI:
			attrNames[i] = "xml:" + a.Name.Local
		default:
			p := svgResolveNSPrefix(a.Name.Space, n.scope, &curScope, &ownScope, &extraDecls)
			attrNames[i] = p + ":" + a.Name.Local
		}
	}
	buf.WriteByte('<')
	buf.WriteString(tagName)
	for i, a := range n.attrs {
		buf.WriteByte(' ')
		buf.WriteString(attrNames[i])
		buf.WriteString(`="`)
		_ = xml.EscapeText(buf, []byte(a.Value))
		buf.WriteByte('"')
	}
	for _, a := range extraDecls {
		buf.WriteByte(' ')
		if a.Name.Space == "xmlns" {
			buf.WriteString("xmlns:")
			buf.WriteString(a.Name.Local)
		} else {
			buf.WriteString(a.Name.Local)
		}
		buf.WriteString(`="`)
		_ = xml.EscapeText(buf, []byte(a.Value))
		buf.WriteByte('"')
	}
	if len(n.children) == 0 {
		buf.WriteString("/>")
		return
	}
	buf.WriteByte('>')
	for _, ch := range n.children {
		writeSVGXMLNodeWithScope(buf, ch, curScope, depth+1)
	}
	buf.WriteString("</")
	buf.WriteString(tagName)
	buf.WriteByte('>')
}

// writeSVGXMLNode 将轻量XML节点树序列化为保留原命名空间前缀绑定语义的语法合法SVG XML字节
// 入参: buf 目标字节缓冲, n XML节点指针
func writeSVGXMLNode(buf *bytes.Buffer, n *svgXMLNode) {
	writeSVGXMLNodeWithScope(buf, n, nil, 0)
}

// isolateAndNormalizeGlyphSVG 对OpenType SVG表字形执行多字形ID隔离与基线负Y坐标系映射
// 入参: raw 原始SVG字节切片, gid 目标字形编号, multiGlyph 文档是否覆盖多个字形, upm 每EM设计单位数, asc1000 1000-EM上升高度, desc1000 1000-EM下降深度
// 返回: []byte 隔离并归一化后的独立SVG字节切片
func isolateAndNormalizeGlyphSVG(raw []byte, gid uint16, multiGlyph bool, upm, asc1000, desc1000 float64) []byte {
	root, tooDeep, err := parseSVGXMLTree(raw)
	if tooDeep || err != nil {
		return nil
	}
	if root == nil || root.name.Local != "svg" {
		return raw
	}
	targetID := "glyph" + strconv.Itoa(int(gid))
	vbVal, hasVB := svgNodeAttr(root, "viewBox")
	vx, vy, vw, vh, validVB := parseSVGViewBox(vbVal)
	hasNegVB := validVB && (vx < 0 || vy < 0)
	hasTargetID := svgSubtreeContainsID(root, targetID)
	hasNegBody := svgSubtreeHasNegativeY(root)
	needIsolate := hasTargetID && (multiGlyph || svgNeedsTargetIsolation(root, targetID))
	needCoordFix := !hasVB || !validVB || hasNegVB || hasNegBody
	if !needIsolate && !needCoordFix {
		return raw
	}
	var defsNodes []*svgXMLNode
	var bodyNodes []*svgXMLNode
	var origBodyNodes []*svgXMLNode
	targetInDefs := false
	for _, ch := range root.children {
		if ch.isText {
			continue
		}
		if isSVGResourceTag(ch.name.Local) {
			defsNodes = append(defsNodes, ch)
			if needIsolate && svgSubtreeContainsID(ch, targetID) {
				targetInDefs = true
			}
			continue
		}
		origBodyNodes = append(origBodyNodes, ch)
		if needIsolate {
			if kept := svgFilterTargetSubtree(ch, targetID); kept != nil {
				bodyNodes = append(bodyNodes, kept)
			}
		} else {
			bodyNodes = append(bodyNodes, ch)
		}
	}
	outSpace := root.name.Space
	if outSpace == "" {
		outSpace = svgNamespaceURI
	}
	if needIsolate && len(bodyNodes) == 0 && targetInDefs {
		bodyNodes = append(bodyNodes, &svgXMLNode{
			name:  xml.Name{Space: outSpace, Local: "use"},
			attrs: []xml.Attr{{Name: xml.Name{Local: "href"}, Value: "#" + targetID}},
		})
	}
	if len(bodyNodes) == 0 {
		for _, ch := range root.children {
			if !ch.isText && !isSVGResourceTag(ch.name.Local) {
				bodyNodes = append(bodyNodes, ch)
			}
		}
	}
	var extraDefs []*svgXMLNode
	if needIsolate {
		keptNodes := make(map[*svgXMLNode]bool)
		for _, dn := range defsNodes {
			svgMarkSubtreeNodes(dn, keptNodes)
		}
		for _, bn := range bodyNodes {
			svgMarkSubtreeNodes(bn, keptNodes)
		}
		for _, ob := range origBodyNodes {
			svgCollectDetachedStyles(ob, keptNodes, &defsNodes)
		}
		definedIDs := make(map[string]bool)
		for _, dn := range defsNodes {
			svgCollectAllIDs(dn, definedIDs)
		}
		for _, bn := range bodyNodes {
			svgCollectAllIDs(bn, definedIDs)
		}
		refs := make(map[string]bool)
		for _, dn := range defsNodes {
			svgCollectFragmentRefs(dn, refs)
		}
		for _, bn := range bodyNodes {
			svgCollectFragmentRefs(bn, refs)
		}
		for len(refs) > 0 {
			missing := make(map[string]bool)
			for refID := range refs {
				if !definedIDs[refID] {
					missing[refID] = true
				}
			}
			if len(missing) == 0 {
				break
			}
			var found []*svgXMLNode
			for _, ob := range origBodyNodes {
				svgFindNodesByIDs(ob, missing, &found)
			}
			if len(found) == 0 {
				break
			}
			nextRefs := make(map[string]bool)
			for _, fn := range found {
				extraDefs = append(extraDefs, fn)
				svgCollectAllIDs(fn, definedIDs)
				svgCollectFragmentRefs(fn, nextRefs)
			}
			refs = nextRefs
		}
		hasNegBody = false
		for _, bn := range bodyNodes {
			if svgSubtreeHasNegativeY(bn) {
				hasNegBody = true
				break
			}
		}
	}
	if upm <= 0 {
		upm = 1000
	}
	asc := upm * asc1000 / 1000.0
	if asc <= 0 {
		asc = upm * 0.8
	}
	desc := upm * (-desc1000) / 1000.0
	if desc < 0 {
		desc = 0
	}
	outW, outH := upm, asc+desc
	if outH <= 0 {
		outH = upm
	}
	tx, ty := 0.0, 0.0
	if hasNegVB {
		outW, outH = vw, vh
		tx, ty = -vx, -vy
	} else if !hasVB || !validVB {
		ty = asc
	} else if hasNegBody {
		outW, outH = vw, vh
		if vy == 0 {
			ty = asc
			if outH < asc+desc {
				outH = asc + desc
			}
		}
	} else {
		outW, outH = vw, vh
	}
	outAttrs := make([]xml.Attr, 0, len(root.attrs)+5)
	hasSVGNS := false
	hasXLinkNS := false
	for _, a := range root.attrs {
		if a.Name.Space == "" && (a.Name.Local == "width" || a.Name.Local == "height" || a.Name.Local == "viewBox") {
			continue
		}
		if (a.Name.Space == "" && a.Name.Local == "xmlns" && a.Value == svgNamespaceURI) || (a.Name.Space == "xmlns" && a.Value == svgNamespaceURI) {
			hasSVGNS = true
		}
		if a.Name.Space == "xmlns" && a.Value == svgXLinkNSURI {
			hasXLinkNS = true
		}
		outAttrs = append(outAttrs, a)
	}
	if !hasSVGNS {
		outAttrs = append(outAttrs, xml.Attr{Name: xml.Name{Local: "xmlns"}, Value: svgNamespaceURI})
	}
	if !hasXLinkNS {
		outAttrs = append(outAttrs, xml.Attr{Name: xml.Name{Space: "xmlns", Local: "xlink"}, Value: svgXLinkNSURI})
	}
	outWStr := strconv.FormatFloat(outW, 'f', -1, 64)
	outHStr := strconv.FormatFloat(outH, 'f', -1, 64)
	outAttrs = append(outAttrs,
		xml.Attr{Name: xml.Name{Local: "width"}, Value: outWStr},
		xml.Attr{Name: xml.Name{Local: "height"}, Value: outHStr},
		xml.Attr{Name: xml.Name{Local: "viewBox"}, Value: "0 0 " + outWStr + " " + outHStr},
	)
	children := make([]*svgXMLNode, 0, len(defsNodes)+len(bodyNodes)+2)
	children = append(children, defsNodes...)
	if len(extraDefs) > 0 {
		children = append(children, &svgXMLNode{
			name:     xml.Name{Space: outSpace, Local: "defs"},
			children: extraDefs,
		})
	}
	if tx != 0 || ty != 0 {
		children = append(children, &svgXMLNode{
			name: xml.Name{Space: outSpace, Local: "g"},
			attrs: []xml.Attr{{
				Name:  xml.Name{Local: "transform"},
				Value: "translate(" + strconv.FormatFloat(tx, 'f', -1, 64) + " " + strconv.FormatFloat(ty, 'f', -1, 64) + ")",
			}},
			children: bodyNodes,
		})
	} else {
		children = append(children, bodyNodes...)
	}
	outRoot := &svgXMLNode{
		name:     xml.Name{Space: outSpace, Local: "svg"},
		attrs:    outAttrs,
		children: children,
		scope:    root.scope,
	}
	var buf bytes.Buffer
	writeSVGXMLNode(&buf, outRoot)
	return buf.Bytes()
}

// pickBestStrikeIndex 按目标ppem在可用档位中选择大于等于目标的最小档位，否则选最大档位
// 入参: count 可用档位总数, ppemAt 查询指定索引档位ppem的回调, target 目标像素字号
// 返回: int 选中的最佳档位索引，无可用档位返回-1
func pickBestStrikeIndex(count int, ppemAt func(int) int, target int) int {
	if count <= 0 {
		return -1
	}
	if target <= 0 {
		target = 64
	}
	bestGeIdx, bestGeVal := -1, 1<<30
	bestMaxIdx, bestMaxVal := 0, -1
	for i := 0; i < count; i++ {
		p := ppemAt(i)
		if p >= target && p < bestGeVal {
			bestGeVal = p
			bestGeIdx = i
		}
		if p > bestMaxVal {
			bestMaxVal = p
			bestMaxIdx = i
		}
	}
	if bestGeIdx >= 0 {
		return bestGeIdx
	}
	return bestMaxIdx
}

// paletteAt 返回指定索引的CPAL调色板颜色表（越界时回退调色板0）
// 入参: index 目标调色板索引
// 返回: [][4]uint8 调色板RGBA8颜色列表
func (c *colrData) paletteAt(index int) [][4]uint8 {
	if c == nil || len(c.palettes) == 0 {
		return nil
	}
	if index < 0 || index >= len(c.palettes) || len(c.palettes[index]) == 0 {
		return c.palettes[0]
	}
	return c.palettes[index]
}

// varDelta 根据COLR v1的VarIndexMap与ItemVariationStore求值原始变体增量
// 入参: varIndex 变体增量索引, coords 归一化可变轴坐标切片
// 返回: float64 原始设计单位变体增量
func (c *colrData) varDelta(varIndex uint32, coords []float64) float64 {
	if c == nil || c.v1VarStore == nil || len(coords) == 0 || varIndex == 0xFFFFFFFF {
		return 0
	}
	outer, inner := int(varIndex>>16), int(varIndex&0xFFFF)
	if c.v1VarIdxMap != nil {
		var ok bool
		outer, inner, ok = c.v1VarIdxMap.lookup(int(varIndex))
		if !ok {
			return 0
		}
	}
	d, ok := c.v1VarStore.delta(outer, inner, coords)
	if !ok {
		return 0
	}
	return d
}

// varF2Dot14Delta 求值COLR v1 F2DOT14字段的变体增量
// 入参: varIndex 变体增量索引, coords 归一化可变轴坐标切片
// 返回: float64 F2DOT14比例增量
func (c *colrData) varF2Dot14Delta(varIndex uint32, coords []float64) float64 {
	return c.varDelta(varIndex, coords) / 16384.0
}

// varFixedDelta 求值COLR v1 Fixed(16.16)字段的变体增量
// 入参: varIndex 变体增量索引, coords 归一化可变轴坐标切片
// 返回: float64 Fixed(16.16)比例增量
func (c *colrData) varFixedDelta(varIndex uint32, coords []float64) float64 {
	return c.varDelta(varIndex, coords) / 65536.0
}

// parseColorLine 解析COLR v1 ColorLine或VarColorLine并应用变体增量返回扩展模式及有序色标列表
// 入参: data ColorLine原始字节切片, isVar 是否为VarColorLine变体格式, palette 选中的调色板, coords 归一化可变轴坐标
// 返回: uint8 扩展模式, []ColorGradientStop 归一化色标列表, float64 原始最小色标偏移, float64 原始最大色标偏移, bool 是否解析成功
func (c *colrData) parseColorLine(data []byte, isVar bool, palette [][4]uint8, coords []float64) (uint8, []ColorGradientStop, float64, float64, bool) {
	if len(data) < 3 {
		return 0, nil, 0, 1, false
	}
	extend := data[0]
	numStops := int(binary.BigEndian.Uint16(data[1:3]))
	stopSize := 6
	if isVar {
		stopSize = 10
	}
	if numStops <= 0 || 3+numStops*stopSize > len(data) {
		return 0, nil, 0, 1, false
	}
	rawOffsets := make([]float64, numStops)
	stops := make([]ColorGradientStop, numStops)
	minT, maxT := math.Inf(1), math.Inf(-1)
	for i := 0; i < numStops; i++ {
		off := 3 + i*stopSize
		t := readF2Dot14(data[off : off+2])
		palIdx := binary.BigEndian.Uint16(data[off+2 : off+4])
		alpha := readF2Dot14(data[off+4 : off+6])
		if isVar && len(coords) > 0 {
			vb := binary.BigEndian.Uint32(data[off+6 : off+10])
			if vb != 0xFFFFFFFF {
				t += c.varF2Dot14Delta(vb, coords)
				alpha += c.varF2Dot14Delta(vb+1, coords)
			}
		}
		if alpha < 0 {
			alpha = 0
		}
		if alpha > 1 {
			alpha = 1
		}
		rawOffsets[i] = t
		if t < minT {
			minT = t
		}
		if t > maxT {
			maxT = t
		}
		st := ColorGradientStop{Offset: t, Alpha: alpha}
		if palIdx == 0xFFFF || int(palIdx) >= len(palette) {
			st.UseForeground = true
		} else {
			st.Color = colrScaleAlpha(palette[palIdx], alpha)
		}
		stops[i] = st
	}
	span := maxT - minT
	if span > 1e-9 {
		for i := range stops {
			stops[i].Offset = (rawOffsets[i] - minT) / span
		}
	} else {
		for i := range stops {
			stops[i].Offset = 0
		}
		minT, maxT = 0, 1
	}
	return extend, stops, minT, maxT, true
}

// lookupV1BasePaint 在COLR v1 BaseGlyphList中二分查找指定字形的Paint绝对偏移
// 入参: gid 字形编号
// 返回: uint64 对应Paint子树在COLR表中的绝对偏移, bool 是否命中
func (c *colrData) lookupV1BasePaint(gid uint16) (uint64, bool) {
	lo, hi := 0, len(c.v1Bases)-1
	for lo <= hi {
		mid := (lo + hi) >> 1
		r := c.v1Bases[mid]
		if gid < r.gid {
			hi = mid - 1
		} else if gid > r.gid {
			lo = mid + 1
		} else {
			if uint64(r.paintOff) >= uint64(len(c.v1BaseList)) {
				return 0, false
			}
			absOff := c.v1BaseOff + uint64(r.paintOff)
			if absOff >= uint64(len(c.raw)) {
				return 0, false
			}
			return absOff, true
		}
	}
	return 0, false
}

// lookupV1ClipBox 在COLR v1 ClipList中二分查找覆盖指定字形的裁剪框并应用ClipBoxFormat2变体增量
// 入参: gid 字形编号, coords 归一化可变轴坐标切片
// 返回: colrV1ClipBox 设计单位裁剪框, bool 是否存在裁剪框
func (c *colrData) lookupV1ClipBox(gid uint16, coords []float64) (colrV1ClipBox, bool) {
	if len(c.v1Clips) == 0 {
		return colrV1ClipBox{}, false
	}
	lo, hi := 0, len(c.v1Clips)-1
	for lo <= hi {
		mid := (lo + hi) >> 1
		r := c.v1Clips[mid]
		if gid < r.startGID {
			hi = mid - 1
		} else if gid > r.endGID {
			lo = mid + 1
		} else {
			off := uint64(r.boxOff)
			if off+9 > uint64(len(c.v1ClipList)) {
				return colrV1ClipBox{}, false
			}
			b := c.v1ClipList[off:]
			if b[0] != 1 && b[0] != 2 {
				return colrV1ClipBox{}, false
			}
			cb := colrV1ClipBox{
				xMin: float64(int16(binary.BigEndian.Uint16(b[1:3]))),
				yMin: float64(int16(binary.BigEndian.Uint16(b[3:5]))),
				xMax: float64(int16(binary.BigEndian.Uint16(b[5:7]))),
				yMax: float64(int16(binary.BigEndian.Uint16(b[7:9]))),
			}
			if b[0] == 2 && len(b) >= 13 && len(coords) > 0 {
				vb := binary.BigEndian.Uint32(b[9:13])
				if vb != 0xFFFFFFFF {
					cb.xMin += c.varDelta(vb, coords)
					cb.yMin += c.varDelta(vb+1, coords)
					cb.xMax += c.varDelta(vb+2, coords)
					cb.yMax += c.varDelta(vb+3, coords)
				}
			}
			return cb, true
		}
	}
	return colrV1ClipBox{}, false
}

// buildBrushLayer 为指定轮廓字形与纯色/渐变Paint（含PaintVar*变体增量）构造归一化到1-EM空间的ColorGlyphLayer
// 入参: glyphID 轮廓字形编号, glyphMat 轮廓累积仿射矩阵, paint 画刷叶节点Paint切片, paintMat 画刷累积仿射矩阵
// 返回: ColorGlyphLayer 构造后的彩色矢量图层, bool 是否构造成功
func (st *colrV1EvalState) buildBrushLayer(glyphID uint16, glyphMat [6]float64, paint []byte, paintMat [6]float64) (ColorGlyphLayer, bool) {
	if len(paint) == 0 {
		return ColorGlyphLayer{}, false
	}
	invUPM := 1.0 / st.colr.unitsPerEm
	normGlyphMat, hasGlyphMat := colrNormalizeMatrix(glyphMat, invUPM)
	layer := ColorGlyphLayer{
		GID:          glyphID,
		Alpha:        1,
		Transform:    normGlyphMat,
		HasTransform: hasGlyphMat,
		HasClipBox:   st.hasClipBox,
		ClipBox:      st.clipBox,
		LayerOp:      ColorLayerDraw,
	}
	switch paint[0] {
	case 2, 3:
		need := 5
		if paint[0] == 3 {
			need = 9
		}
		if len(paint) < need {
			return ColorGlyphLayer{}, false
		}
		palIdx := binary.BigEndian.Uint16(paint[1:3])
		alpha := readF2Dot14(paint[3:5])
		if paint[0] == 3 && len(st.varCoords) > 0 {
			vb := binary.BigEndian.Uint32(paint[5:9])
			if vb != 0xFFFFFFFF {
				alpha += st.colr.varF2Dot14Delta(vb, st.varCoords)
			}
		}
		if alpha < 0 {
			alpha = 0
		}
		if alpha > 1 {
			alpha = 1
		}
		layer.PaintKind = ColorPaintSolid
		layer.Alpha = alpha
		if palIdx == 0xFFFF || int(palIdx) >= len(st.palette) {
			layer.UseForeground = true
		} else {
			layer.Color = colrScaleAlpha(st.palette[palIdx], alpha)
		}
		return layer, true
	case 4, 5:
		need := 16
		if paint[0] == 5 {
			need = 20
		}
		if len(paint) < need {
			return ColorGlyphLayer{}, false
		}
		clOff := readUint24BE(paint[1:4])
		if uint64(clOff) >= uint64(len(paint)) {
			return ColorGlyphLayer{}, false
		}
		ext, stops, minT, maxT, ok := st.colr.parseColorLine(paint[clOff:], paint[0] == 5, st.palette, st.varCoords)
		if !ok {
			return ColorGlyphLayer{}, false
		}
		rx0 := float64(int16(binary.BigEndian.Uint16(paint[4:6])))
		ry0 := float64(int16(binary.BigEndian.Uint16(paint[6:8])))
		rx1 := float64(int16(binary.BigEndian.Uint16(paint[8:10])))
		ry1 := float64(int16(binary.BigEndian.Uint16(paint[10:12])))
		rx2 := float64(int16(binary.BigEndian.Uint16(paint[12:14])))
		ry2 := float64(int16(binary.BigEndian.Uint16(paint[14:16])))
		if paint[0] == 5 && len(st.varCoords) > 0 {
			vb := binary.BigEndian.Uint32(paint[16:20])
			if vb != 0xFFFFFFFF {
				rx0 += st.colr.varDelta(vb, st.varCoords)
				ry0 += st.colr.varDelta(vb+1, st.varCoords)
				rx1 += st.colr.varDelta(vb+2, st.varCoords)
				ry1 += st.colr.varDelta(vb+3, st.varCoords)
				rx2 += st.colr.varDelta(vb+4, st.varCoords)
				ry2 += st.colr.varDelta(vb+5, st.varCoords)
			}
		}
		x0, y0 := colrTransformPt(paintMat, rx0, ry0)
		x1, y1 := colrTransformPt(paintMat, rx1, ry1)
		x2, y2 := colrTransformPt(paintMat, rx2, ry2)
		vx, vy := x2-x0, y2-y0
		vLenSq := vx*vx + vy*vy
		if vLenSq > 1e-9 {
			proj := ((x1-x0)*vx + (y1-y0)*vy) / vLenSq
			x1 -= proj * vx
			y1 -= proj * vy
		}
		dx, dy := x1-x0, y1-y0
		sx := x0 + dx*minT
		sy := y0 + dy*minT
		ex := x0 + dx*maxT
		ey := y0 + dy*maxT
		layer.PaintKind = ColorPaintLinearGradient
		layer.Extend = ext
		layer.Stops = stops
		layer.X0, layer.Y0 = sx*invUPM, sy*invUPM
		layer.X1, layer.Y1 = ex*invUPM, ey*invUPM
		return layer, true
	case 6, 7:
		need := 16
		if paint[0] == 7 {
			need = 20
		}
		if len(paint) < need {
			return ColorGlyphLayer{}, false
		}
		clOff := readUint24BE(paint[1:4])
		if uint64(clOff) >= uint64(len(paint)) {
			return ColorGlyphLayer{}, false
		}
		ext, stops, minT, maxT, ok := st.colr.parseColorLine(paint[clOff:], paint[0] == 7, st.palette, st.varCoords)
		if !ok {
			return ColorGlyphLayer{}, false
		}
		x0 := float64(int16(binary.BigEndian.Uint16(paint[4:6])))
		y0 := float64(int16(binary.BigEndian.Uint16(paint[6:8])))
		r0 := float64(binary.BigEndian.Uint16(paint[8:10]))
		x1 := float64(int16(binary.BigEndian.Uint16(paint[10:12])))
		y1 := float64(int16(binary.BigEndian.Uint16(paint[12:14])))
		r1 := float64(binary.BigEndian.Uint16(paint[14:16]))
		if paint[0] == 7 && len(st.varCoords) > 0 {
			vb := binary.BigEndian.Uint32(paint[16:20])
			if vb != 0xFFFFFFFF {
				x0 += st.colr.varDelta(vb, st.varCoords)
				y0 += st.colr.varDelta(vb+1, st.varCoords)
				r0 += st.colr.varDelta(vb+2, st.varCoords)
				x1 += st.colr.varDelta(vb+3, st.varCoords)
				y1 += st.colr.varDelta(vb+4, st.varCoords)
				r1 += st.colr.varDelta(vb+5, st.varCoords)
			}
		}
		sx0 := x0 + (x1-x0)*minT
		sy0 := y0 + (y1-y0)*minT
		sr0 := math.Max(0, r0+(r1-r0)*minT)
		sx1 := x0 + (x1-x0)*maxT
		sy1 := y0 + (y1-y0)*maxT
		sr1 := math.Max(0, r0+(r1-r0)*maxT)
		tx0, ty0 := colrTransformPt(paintMat, sx0, sy0)
		tx1, ty1 := colrTransformPt(paintMat, sx1, sy1)
		matScale := 0.5 * (math.Hypot(paintMat[0], paintMat[1]) + math.Hypot(paintMat[2], paintMat[3]))
		if matScale <= 1e-9 {
			matScale = 1
		}
		layer.PaintKind = ColorPaintRadialGradient
		layer.Extend = ext
		layer.Stops = stops
		layer.X0, layer.Y0 = tx0*invUPM, ty0*invUPM
		layer.X1, layer.Y1 = tx1*invUPM, ty1*invUPM
		layer.R0, layer.R1 = sr0*matScale*invUPM, sr1*matScale*invUPM
		return layer, true
	case 8, 9:
		need := 12
		if paint[0] == 9 {
			need = 16
		}
		if len(paint) < need {
			return ColorGlyphLayer{}, false
		}
		clOff := readUint24BE(paint[1:4])
		if uint64(clOff) >= uint64(len(paint)) {
			return ColorGlyphLayer{}, false
		}
		ext, stops, minT, maxT, ok := st.colr.parseColorLine(paint[clOff:], paint[0] == 9, st.palette, st.varCoords)
		if !ok {
			return ColorGlyphLayer{}, false
		}
		rcx := float64(int16(binary.BigEndian.Uint16(paint[4:6])))
		rcy := float64(int16(binary.BigEndian.Uint16(paint[6:8])))
		sa := readF2Dot14(paint[8:10]) * math.Pi
		ea := readF2Dot14(paint[10:12]) * math.Pi
		if paint[0] == 9 && len(st.varCoords) > 0 {
			vb := binary.BigEndian.Uint32(paint[12:16])
			if vb != 0xFFFFFFFF {
				rcx += st.colr.varDelta(vb, st.varCoords)
				rcy += st.colr.varDelta(vb+1, st.varCoords)
				sa += st.colr.varF2Dot14Delta(vb+2, st.varCoords) * math.Pi
				ea += st.colr.varF2Dot14Delta(vb+3, st.varCoords) * math.Pi
			}
		}
		cx, cy := colrTransformPt(paintMat, rcx, rcy)
		span := ea - sa
		a0 := sa + span*minT
		a1 := sa + span*maxT
		det := paintMat[0]*paintMat[3] - paintMat[1]*paintMat[2]
		rot := 0.0
		if paintMat[0] != 0 || paintMat[1] != 0 {
			rot = math.Atan2(paintMat[1], paintMat[0])
		}
		if det < 0 {
			a0 = rot - a0
			a1 = rot - a1
		} else {
			a0 += rot
			a1 += rot
		}
		if a0 > a1 || (a0 == a1 && det < 0) {
			a0, a1 = a1, a0
			for i, j := 0, len(stops)-1; i <= j; i, j = i+1, j-1 {
				if i == j {
					stops[i].Offset = 1 - stops[i].Offset
				} else {
					stops[i], stops[j] = stops[j], stops[i]
					stops[i].Offset = 1 - stops[i].Offset
					stops[j].Offset = 1 - stops[j].Offset
				}
			}
		}
		layer.PaintKind = ColorPaintSweepGradient
		layer.Extend = ext
		layer.Stops = stops
		layer.X0, layer.Y0 = cx*invUPM, cy*invUPM
		layer.StartAngle = a0
		layer.EndAngle = a1
		return layer, true
	}
	return ColorGlyphLayer{}, false
}

// evalPaint 递归展开COLR v1 Paint节点树为带嵌套离屏复合组指令的有序ColorGlyphLayer列表
// 入参: absOff 当前Paint节点在COLR表中的绝对偏移, curMat 当前累积仿射矩阵, depth 当前递归深度
func (st *colrV1EvalState) evalPaint(absOff uint64, curMat [6]float64, depth int) {
	if absOff >= uint64(len(st.colr.raw)) || depth > colrV1MaxDepth || (st.maxLayers > 0 && len(st.out) >= st.maxLayers) || (st.maxVisited > 0 && st.steps >= st.maxVisited) {
		return
	}
	if st.activePaints[absOff] {
		return
	}
	st.steps++
	st.activePaints[absOff] = true
	defer delete(st.activePaints, absOff)
	paint := st.colr.raw[absOff:]
	fmtID := paint[0]
	if subOff, localMat, isXform := decodeCOLRV1Transform(paint, fmtID, st.colr, st.varCoords); isXform {
		if subOff > 0 && uint64(subOff) < uint64(len(paint)) {
			st.evalPaint(absOff+uint64(subOff), mulAffine(curMat, localMat), depth+1)
		}
		return
	}
	switch fmtID {
	case 1:
		if len(paint) < 6 {
			return
		}
		num := int(paint[1])
		first := binary.BigEndian.Uint32(paint[2:6])
		for i := 0; i < num && (st.maxLayers <= 0 || len(st.out) < st.maxLayers) && (st.maxVisited <= 0 || st.steps < st.maxVisited); i++ {
			idx := uint64(first) + uint64(i)
			if idx >= uint64(len(st.colr.v1Layers)) {
				break
			}
			lOff := uint64(st.colr.v1Layers[idx])
			if lOff >= uint64(len(st.colr.v1LayerList)) {
				continue
			}
			st.evalPaint(st.colr.v1LayerOff+lOff, curMat, depth+1)
		}
	case 10:
		if len(paint) < 6 {
			return
		}
		subOff := readUint24BE(paint[1:4])
		gid := binary.BigEndian.Uint16(paint[4:6])
		if subOff == 0 || uint64(subOff) >= uint64(len(paint)) {
			return
		}
		subAbs := absOff + uint64(subOff)
		leaf, paintMat, ok := colrUnwrapPaintTransform(st.colr.raw, subAbs, curMat, st.colr, st.varCoords, st.activePaints, &st.steps, depth+1)
		if ok && len(leaf) > 0 && leaf[0] >= 2 && leaf[0] <= 9 {
			if layer, bok := st.buildBrushLayer(gid, curMat, leaf, paintMat); bok {
				st.out = append(st.out, layer)
			}
			return
		}
		invUPM := 1.0 / st.colr.unitsPerEm
		normClipMat, _ := colrNormalizeMatrix(curMat, invUPM)
		pushIdx := len(st.out)
		st.out = append(st.out, ColorGlyphLayer{
			LayerOp:       ColorLayerPushClip,
			Alpha:         1,
			ClipGID:       gid,
			ClipTransform: normClipMat,
			HasClipGID:    true,
		})
		contentStart := len(st.out)
		st.evalPaint(subAbs, curMat, depth+1)
		if len(st.out) == contentStart {
			st.out = st.out[:pushIdx]
			return
		}
		st.out = append(st.out, ColorGlyphLayer{
			LayerOp: ColorLayerPopClip,
			Alpha:   1,
		})
	case 11:
		if len(paint) < 3 {
			return
		}
		refGID := binary.BigEndian.Uint16(paint[1:3])
		if st.visited[refGID] {
			return
		}
		if refOff, ok := st.colr.lookupV1BasePaint(refGID); ok {
			st.visited[refGID] = true
			st.evalPaint(refOff, curMat, depth+1)
			delete(st.visited, refGID)
		}
	case 32:
		if len(paint) < 8 {
			return
		}
		srcOff := readUint24BE(paint[1:4])
		mode := paint[4]
		dstOff := readUint24BE(paint[5:8])
		if mode == 0 {
			return
		}
		if mode == 1 {
			if srcOff > 0 && uint64(srcOff) < uint64(len(paint)) {
				st.evalPaint(absOff+uint64(srcOff), curMat, depth+1)
			}
			return
		}
		if mode == 2 {
			if dstOff > 0 && uint64(dstOff) < uint64(len(paint)) {
				st.evalPaint(absOff+uint64(dstOff), curMat, depth+1)
			}
			return
		}
		if mode == 3 {
			if dstOff > 0 && uint64(dstOff) < uint64(len(paint)) {
				st.evalPaint(absOff+uint64(dstOff), curMat, depth+1)
			}
			if srcOff > 0 && uint64(srcOff) < uint64(len(paint)) {
				st.evalPaint(absOff+uint64(srcOff), curMat, depth+1)
			}
			return
		}
		outerStart := len(st.out)
		st.out = append(st.out, ColorGlyphLayer{
			LayerOp:       ColorLayerPushGroup,
			CompositeMode: 3,
			Alpha:         1,
			HasClipBox:    st.hasClipBox,
			ClipBox:       st.clipBox,
		})
		dstStart := len(st.out)
		if dstOff > 0 && uint64(dstOff) < uint64(len(paint)) {
			st.evalPaint(absOff+uint64(dstOff), curMat, depth+1)
		}
		dstEnd := len(st.out)
		st.out = append(st.out, ColorGlyphLayer{
			LayerOp:       ColorLayerPushGroup,
			CompositeMode: mode,
			HasComposite:  true,
			Alpha:         1,
			HasClipBox:    st.hasClipBox,
			ClipBox:       st.clipBox,
		})
		srcStart := len(st.out)
		if srcOff > 0 && uint64(srcOff) < uint64(len(paint)) {
			st.evalPaint(absOff+uint64(srcOff), curMat, depth+1)
		}
		srcEnd := len(st.out)
		if dstEnd == dstStart && srcEnd == srcStart {
			st.out = st.out[:outerStart]
			return
		}
		st.out = append(st.out, ColorGlyphLayer{
			LayerOp:       ColorLayerPopGroup,
			CompositeMode: mode,
			HasComposite:  true,
			Alpha:         1,
		})
		st.out = append(st.out, ColorGlyphLayer{
			LayerOp:       ColorLayerPopGroup,
			CompositeMode: 3,
			Alpha:         1,
		})
	}
}

// hasGlyphPayload 判断彩色字形表是否包含可独立渲染的位图或SVG字形载荷
// 返回: bool 是否包含位图或SVG彩色字形表
func (c *sfntColor) hasGlyphPayload() bool {
	if c == nil {
		return false
	}
	return len(c.cbdtStrikes) > 0 || len(c.sbixStrikes) > 0 || len(c.svgDocs) > 0
}

// paletteCount 返回CPAL表包含的可用调色板总数
// 返回: int 调色板数量
func (c *sfntColor) paletteCount() int {
	if c == nil || c.colr == nil {
		return 0
	}
	return len(c.colr.palettes)
}

// layersWithOptions 按指定调色板索引与归一化可变轴坐标查询COLR v1优先或v0回退矢量彩色图层列表
// 入参: gid 字形编号, paletteIndex CPAL调色板索引（越界自动回退0）, coords 归一化可变轴坐标切片
// 返回: []ColorGlyphLayer 彩色矢量图层列表, bool 是否命中
func (c *sfntColor) layersWithOptions(gid uint16, paletteIndex int, coords []float64) ([]ColorGlyphLayer, bool) {
	return c.layersWithOptionsAndLimit(gid, paletteIndex, coords, 0)
}

// layersWithOptionsAndLimit 按调色板索引、可变轴坐标与可选图层上限查询COLR矢量彩色图层列表（maxLayers为0默认2048，负值不限）
// 入参: gid 字形编号, paletteIndex CPAL调色板索引, coords 归一化可变轴坐标切片, maxLayers 最大展开图层数
// 返回: []ColorGlyphLayer 彩色矢量图层列表, bool 是否命中
func (c *sfntColor) layersWithOptionsAndLimit(gid uint16, paletteIndex int, coords []float64, maxLayers int) ([]ColorGlyphLayer, bool) {
	if c == nil || c.colr == nil {
		return nil, false
	}
	pal := c.colr.paletteAt(paletteIndex)
	if c.colr.hasV1 {
		if paintOff, ok := c.colr.lookupV1BasePaint(gid); ok {
			limLayers := colrV1MaxLayers
			limVisited := colrV1MaxVisited
			if maxLayers < 0 {
				limLayers = 0
				limVisited = 0
			} else if maxLayers > 0 {
				limLayers = maxLayers
				if v := maxLayers * 4; v > limVisited {
					limVisited = v
				}
			}
			st := &colrV1EvalState{
				colr:         c.colr,
				palette:      pal,
				varCoords:    coords,
				visited:      map[uint16]bool{gid: true},
				activePaints: make(map[uint64]bool, 16),
				maxLayers:    limLayers,
				maxVisited:   limVisited,
			}
			if cb, cok := c.colr.lookupV1ClipBox(gid, coords); cok {
				invUPM := 1.0 / c.colr.unitsPerEm
				st.hasClipBox = true
				st.clipBox = [4]float64{cb.xMin * invUPM, cb.yMin * invUPM, cb.xMax * invUPM, cb.yMax * invUPM}
			}
			st.evalPaint(paintOff, [6]float64{1, 0, 0, 1, 0, 0}, 0)
			if len(st.out) > 0 {
				return st.out, true
			}
		}
	}
	recs := c.colr.baseRecords
	lo, hi := 0, len(recs)-1
	for lo <= hi {
		mid := (lo + hi) >> 1
		r := recs[mid]
		if gid < r.gid {
			hi = mid - 1
		} else if gid > r.gid {
			lo = mid + 1
		} else {
			first := int(r.firstLayer)
			cnt := int(r.numLayers)
			if cnt <= 0 || first+cnt > len(c.colr.layers) {
				return nil, false
			}
			out := make([]ColorGlyphLayer, cnt)
			for i := 0; i < cnt; i++ {
				lr := c.colr.layers[first+i]
				if lr.paletteIndex == 0xFFFF {
					out[i] = ColorGlyphLayer{GID: lr.gid, UseForeground: true, Alpha: 1, LayerOp: ColorLayerDraw}
				} else if int(lr.paletteIndex) < len(pal) {
					out[i] = ColorGlyphLayer{GID: lr.gid, Color: pal[lr.paletteIndex], Alpha: 1, LayerOp: ColorLayerDraw}
				} else {
					out[i] = ColorGlyphLayer{GID: lr.gid, UseForeground: true, Alpha: 1, LayerOp: ColorLayerDraw}
				}
			}
			return out, true
		}
	}
	return nil, false
}

// bitmap 按目标ppem依次查询SVG、CBDT/CBLC与sbix彩色字形载荷
// 入参: gid 字形编号, ppem 目标像素字号
// 返回: []byte 位图或SVG载荷字节, string 格式名称, bool 是否命中
func (c *sfntColor) bitmap(gid uint16, ppem int) ([]byte, string, bool) {
	data, format, _, ok := c.bitmapWithMetrics(gid, ppem)
	return data, format, ok
}

// bitmapWithMetrics 按目标ppem查询SVG、CBDT/CBLC或sbix彩色字形载荷及真实绘制度量
// 入参: gid 字形编号, ppem 目标像素字号
// 返回: []byte 位图或SVG载荷字节, string 格式名称, ColorGlyphMetrics 真实绘制度量, bool 是否命中
func (c *sfntColor) bitmapWithMetrics(gid uint16, ppem int) ([]byte, string, ColorGlyphMetrics, bool) {
	return c.bitmapWithMetricsContext(context.Background(), gid, ppem, 0, 0)
}

// bitmapWithMetricsContext 携带取消上下文与图像探测限额按目标ppem查询SVG、CBDT/CBLC或sbix彩色字形载荷及真实绘制度量
// 入参: ctx 取消上下文, gid 字形编号, ppem 目标像素字号, maxPixels 图像探测像素上限, maxMemoryBytes 图像探测内存上限
// 返回: []byte 位图或SVG载荷字节, string 格式名称, ColorGlyphMetrics 真实绘制度量, bool 是否命中
func (c *sfntColor) bitmapWithMetricsContext(ctx context.Context, gid uint16, ppem int, maxPixels, maxMemoryBytes int64) ([]byte, string, ColorGlyphMetrics, bool) {
	if c == nil {
		return nil, "", ColorGlyphMetrics{}, false
	}
	if ctx != nil && ctx.Err() != nil {
		return nil, "", ColorGlyphMetrics{}, false
	}
	if len(c.svgDocs) > 0 {
		if data, ok := c.lookupSVGWithLimit(gid, maxMemoryBytes); ok {
			return data, "svg", ColorGlyphMetrics{}, true
		}
	}
	if len(c.cbdtStrikes) > 0 {
		best := pickBestStrikeIndex(len(c.cbdtStrikes), func(i int) int { return c.cbdtStrikes[i].ppem }, ppem)
		if best >= 0 {
			if data, m, ok := c.cbdtStrikes[best].lookup(gid); ok {
				return data, "png", m, true
			}
		}
		for i := range c.cbdtStrikes {
			if i == best {
				continue
			}
			if data, m, ok := c.cbdtStrikes[i].lookup(gid); ok {
				return data, "png", m, true
			}
		}
	}
	if len(c.sbixStrikes) > 0 {
		best := pickBestStrikeIndex(len(c.sbixStrikes), func(i int) int { return c.sbixStrikes[i].ppem }, ppem)
		if best >= 0 {
			if data, format, m, ok := c.sbixStrikes[best].lookupWithLimits(ctx, gid, 0, maxPixels, maxMemoryBytes); ok {
				return data, format, m, true
			}
			if ctx != nil && ctx.Err() != nil {
				return nil, "", ColorGlyphMetrics{}, false
			}
		}
		for i := range c.sbixStrikes {
			if i == best {
				continue
			}
			if ctx != nil && ctx.Err() != nil {
				return nil, "", ColorGlyphMetrics{}, false
			}
			if data, format, m, ok := c.sbixStrikes[i].lookupWithLimits(ctx, gid, 0, maxPixels, maxMemoryBytes); ok {
				return data, format, m, true
			}
		}
	}
	return nil, "", ColorGlyphMetrics{}, false
}

// lookupSVGWithLimit 按可选gzip解压内存上限查找指定字形SVG文档并执行ID隔离与归一化（maxBytes为0默认8MiB，负值不限）
// 入参: gid 字形编号, maxBytes gzip解压字节上限
// 返回: []byte 归一化后的SVG字节切片, bool 是否命中
func (c *sfntColor) lookupSVGWithLimit(gid uint16, maxBytes int64) ([]byte, bool) {
	lo, hi := 0, len(c.svgDocs)-1
	for lo <= hi {
		mid := (lo + hi) >> 1
		rec := c.svgDocs[mid]
		if gid < rec.startGID {
			hi = mid - 1
		} else if gid > rec.endGID {
			lo = mid + 1
		} else {
			raw, err := decodeMaybeGzipSVGWithLimit(rec.data, maxBytes)
			if err != nil {
				return nil, false
			}
			norm := isolateAndNormalizeGlyphSVG(raw, gid, rec.startGID != rec.endGID, c.unitsPerEm, c.ascent1000, c.descent1000)
			if len(norm) == 0 {
				return nil, false
			}
			return norm, true
		}
	}
	return nil, false
}

// lookup 在单个CBLC/CBDT档位中查找并提取Format 17/18/19内嵌PNG位图及其真实像素度量
// 入参: gid 字形编号
// 返回: []byte 内嵌PNG位图字节切片, ColorGlyphMetrics 像素绘制度量, bool 是否命中
func (s *cbdtStrike) lookup(gid uint16) ([]byte, ColorGlyphMetrics, bool) {
	for i := 0; i < s.numSubTbl; i++ {
		rec := s.arrOff + i*8
		firstGID := binary.BigEndian.Uint16(s.cblc[rec:])
		lastGID := binary.BigEndian.Uint16(s.cblc[rec+2:])
		if gid < firstGID || gid > lastGID {
			continue
		}
		addOff := uint64(binary.BigEndian.Uint32(s.cblc[rec+4:]))
		subOff := uint64(s.arrOff) + addOff
		if subOff+8 > uint64(len(s.cblc)) {
			continue
		}
		sub := s.cblc[subOff:]
		idxFmt := binary.BigEndian.Uint16(sub[0:2])
		imgFmt := binary.BigEndian.Uint16(sub[2:4])
		imgDataOff := uint64(binary.BigEndian.Uint32(sub[4:8]))
		if imgFmt != 17 && imgFmt != 18 && imgFmt != 19 {
			continue
		}
		var startOff, endOff uint64
		var found bool
		var cblcMetrics []byte
		switch idxFmt {
		case 1:
			rel := int(gid - firstGID)
			if 8+(rel+2)*4 <= len(sub) {
				startOff = imgDataOff + uint64(binary.BigEndian.Uint32(sub[8+rel*4:]))
				endOff = imgDataOff + uint64(binary.BigEndian.Uint32(sub[8+(rel+1)*4:]))
				found = true
			}
		case 2:
			if len(sub) >= 20 {
				imgSize := uint64(binary.BigEndian.Uint32(sub[8:12]))
				cblcMetrics = sub[12:20]
				startOff = imgDataOff + uint64(gid-firstGID)*imgSize
				endOff = startOff + imgSize
				found = true
			}
		case 3:
			rel := int(gid - firstGID)
			if 8+(rel+2)*2 <= len(sub) {
				startOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[8+rel*2:]))
				endOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[8+(rel+1)*2:]))
				found = true
			}
		case 4:
			if len(sub) >= 12 {
				numGU := uint64(binary.BigEndian.Uint32(sub[8:12]))
				if numGU > 0 && uint64(12)+(numGU+1)*4 <= uint64(len(sub)) {
					lo, hi := 0, int(numGU)-1
					for lo <= hi {
						mid := (lo + hi) >> 1
						g := binary.BigEndian.Uint16(sub[12+mid*4:])
						if gid < g {
							hi = mid - 1
						} else if gid > g {
							lo = mid + 1
						} else {
							startOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[14+mid*4:]))
							endOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[14+(mid+1)*4:]))
							found = true
							break
						}
					}
				}
			}
		case 5:
			if len(sub) >= 24 {
				imgSize := uint64(binary.BigEndian.Uint32(sub[8:12]))
				cblcMetrics = sub[12:20]
				numGU := uint64(binary.BigEndian.Uint32(sub[20:24]))
				if numGU > 0 && uint64(24)+numGU*2 <= uint64(len(sub)) {
					lo, hi := 0, int(numGU)-1
					for lo <= hi {
						mid := (lo + hi) >> 1
						g := binary.BigEndian.Uint16(sub[24+mid*2:])
						if gid < g {
							hi = mid - 1
						} else if gid > g {
							lo = mid + 1
						} else {
							startOff = imgDataOff + uint64(mid)*imgSize
							endOff = startOff + imgSize
							found = true
							break
						}
					}
				}
			}
		}
		if !found || endOff <= startOff || endOff > uint64(len(s.cbdt)) {
			continue
		}
		raw := s.cbdt[startOff:endOff]
		hdrLen := 0
		var mBytes []byte
		switch imgFmt {
		case 17:
			hdrLen = 5
			if len(raw) >= 5 {
				mBytes = raw[0:5]
			}
		case 18:
			hdrLen = 8
			if len(raw) >= 8 {
				mBytes = raw[0:8]
			}
		case 19:
			hdrLen = 0
			mBytes = cblcMetrics
		}
		if hdrLen+4 > len(raw) {
			continue
		}
		dataLen := uint64(binary.BigEndian.Uint32(raw[hdrLen : hdrLen+4]))
		if dataLen == 0 || uint64(hdrLen+4)+dataLen > uint64(len(raw)) {
			continue
		}
		m := ColorGlyphMetrics{PPEM: s.ppem}
		if len(mBytes) >= 5 {
			h := float64(mBytes[0])
			w := float64(mBytes[1])
			bx := float64(int8(mBytes[2]))
			by := float64(int8(mBytes[3]))
			adv := float64(mBytes[4])
			if w > 0 && h > 0 && s.ppem > 0 {
				m.Width = w
				m.Height = h
				m.BearingX = bx
				m.BearingY = by
				m.Advance = adv
				m.HasMetrics = true
			}
		}
		return raw[hdrLen+4 : uint64(hdrLen+4)+dataLen], m, true
	}
	return nil, ColorGlyphMetrics{}, false
}

// lookup 在单个sbix档位中查找并提取内嵌位图数据、格式名及originOffset度量
// 入参: gid 字形编号, depth dupe引用递归深度
// 返回: []byte 位图载荷字节切片, string 图像格式名, ColorGlyphMetrics 原点与尺寸度量, bool 是否命中
func (s *sbixStrike) lookup(gid uint16, depth int) ([]byte, string, ColorGlyphMetrics, bool) {
	return s.lookupWithLimits(context.Background(), gid, depth, 0, 0)
}

// lookupWithLimits 携带取消上下文与限额在单个sbix档位中查找并提取内嵌位图数据、格式名及originOffset度量
// 入参: ctx 取消上下文, gid 字形编号, depth dupe引用递归深度, maxPixels 图像探测像素上限, maxMemoryBytes 图像探测内存上限
// 返回: []byte 位图载荷字节切片, string 图像格式名, ColorGlyphMetrics 原点与尺寸度量, bool 是否命中
func (s *sbixStrike) lookupWithLimits(ctx context.Context, gid uint16, depth int, maxPixels, maxMemoryBytes int64) ([]byte, string, ColorGlyphMetrics, bool) {
	if (ctx != nil && ctx.Err() != nil) || depth > sbixMaxDupeDepth || int(gid) >= s.numGlyphs {
		return nil, "", ColorGlyphMetrics{}, false
	}
	off := uint64(binary.BigEndian.Uint32(s.raw[4+int(gid)*4:]))
	next := uint64(binary.BigEndian.Uint32(s.raw[4+(int(gid)+1)*4:]))
	if next <= off || next-off <= 8 || next > uint64(len(s.raw)) {
		return nil, "", ColorGlyphMetrics{}, false
	}
	rec := s.raw[off:next]
	origX := float64(int16(binary.BigEndian.Uint16(rec[0:2])))
	origY := float64(int16(binary.BigEndian.Uint16(rec[2:4])))
	gtype := strings.ToLower(strings.TrimSpace(string(rec[4:8])))
	payload := rec[8:]
	if gtype == "dupe" {
		if len(payload) < 2 {
			return nil, "", ColorGlyphMetrics{}, false
		}
		refGID := binary.BigEndian.Uint16(payload[0:2])
		if refGID == gid {
			return nil, "", ColorGlyphMetrics{}, false
		}
		return s.lookupWithLimits(ctx, refGID, depth+1, maxPixels, maxMemoryBytes)
	}
	if len(payload) == 0 {
		return nil, "", ColorGlyphMetrics{}, false
	}
	switch gtype {
	case "png", "jpg", "jpeg", "tiff":
		m := ColorGlyphMetrics{
			PPEM:         s.ppem,
			OriginX:      origX,
			OriginY:      origY,
			IsOriginOnly: true,
			DrawOutlines: s.drawOutlines,
		}
		if s.ppem > 0 {
			if w, h, ok := parsePNGDimensions(payload); ok {
				m.Width = float64(w)
				m.Height = float64(h)
				m.HasMetrics = true
			} else if info, err := baseimg.ProbeWithLimits(ctx, payload, maxPixels, maxMemoryBytes); err == nil && info.Width > 0 && info.Height > 0 {
				m.Width = float64(info.Width)
				m.Height = float64(info.Height)
				m.HasMetrics = true
			} else if ctx != nil && ctx.Err() != nil {
				return nil, "", ColorGlyphMetrics{}, false
			}
		}
		return payload, gtype, m, true
	}
	return nil, "", ColorGlyphMetrics{}, false
}
