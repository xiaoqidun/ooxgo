// Copyright 2026 肖其顿 (XIAO QI DUN)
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
	"encoding/hex"
	"fmt"
	"math"
	"strings"
	"sync/atomic"

	"github.com/xiaoqidun/gfxgo"
)

// KindTrueType 等常量表示字体程序底层格式类型枚举
const (
	// KindTrueType 表示TrueType轮廓字体格式
	KindTrueType FaceKind = iota
	// KindOpenTypeCFF 表示OpenType内嵌CFF轮廓字体格式
	KindOpenTypeCFF
	// KindCFF 表示裸CFF 1.0字体程序格式
	KindCFF
	// KindColorBitmap 表示无矢量轮廓的纯彩色位图或SVG字体格式
	KindColorBitmap
)

// FaceKind 表示字体程序底层格式类型
type FaceKind uint8

// FaceInfo 描述字体或字体集合中的单个字体面元信息
type FaceInfo struct {
	Index             int
	FullName          string
	Family            string
	Style             string
	TypographicFamily string
	TypographicStyle  string
	PostScriptName    string
	Names             []string
	Weight            int
	Bold              bool
	Italic            bool
}

// Face 表示并发只读安全的矢量字体面，支持轮廓提取、字符映射与度量查询
type Face struct {
	Kind           FaceKind
	Data           []byte
	Info           FaceInfo
	faceIndex      int
	unitsPerEm     float64
	ascent         float64
	descent        float64
	hheaAscent     float64
	hheaDescent    float64
	hheaLineGap    float64
	winAscent      float64
	winDescent     float64
	typoAscent     float64
	typoDescent    float64
	typoLineGap    float64
	useTypoMetrics bool
	fontMatrix     [6]float64
	sfnt           *sfntFace
	cff            *cffProgram
	shaping        *sfntShaping
	color          *sfntColor
	outlinePages   [256]atomic.Pointer[outlinePage]
}

// outlinePage 保存256个字形编号对应的无锁轮廓缓存槽位
type outlinePage struct {
	slots [256]atomic.Pointer[cachedOutline]
}

// cachedOutline 缓存单字形归一化轮廓结果
type cachedOutline struct {
	path gfxgo.Path
	ok   bool
}

// Parse 解析TrueType、OpenType、TTC或裸CFF字体数据
// 入参: data 字体原始字节切片, faceIndex TTC集合中的零基字体面索引
// 返回: *Face 解析后的只读字体面, error 格式或解析错误
func Parse(data []byte, faceIndex int) (*Face, error) {
	if len(data) < 4 {
		return nil, fmt.Errorf("empty font program")
	}
	if isSFNT(data) {
		return parseSFNTFace(data, faceIndex)
	}
	if isBareCFF(data) {
		return parseBareCFFFace(data)
	}
	return nil, fmt.Errorf("unsupported font program format")
}

// DeobfuscateODTTF 按ECMA-376 Part 2 §14.2.1将ODTTF字体前32字节与16字节GUID逆序异或去混淆
// 入参: data 混淆后的ODTTF原始字节切片, guid 混淆密钥GUID字符串
// 返回: []byte 去混淆后的字体字节切片, error 长度或GUID格式错误
func DeobfuscateODTTF(data []byte, guid string) ([]byte, error) {
	if len(data) < 32 {
		return nil, fmt.Errorf("odttf data shorter than 32 bytes")
	}
	clean := strings.TrimSpace(guid)
	if len(clean) >= 2 && clean[0] == '{' && clean[len(clean)-1] == '}' {
		clean = clean[1 : len(clean)-1]
	}
	clean = strings.ReplaceAll(clean, "-", "")
	if len(clean) != 32 {
		return nil, fmt.Errorf("invalid odttf guid length")
	}
	var key [16]byte
	if _, err := hex.Decode(key[:], []byte(clean)); err != nil {
		return nil, fmt.Errorf("invalid odttf guid hex: %w", err)
	}
	out := bytes.Clone(data)
	for i := 0; i < 32; i++ {
		out[i] ^= key[15-(i&15)]
	}
	return out, nil
}

// isSFNT 判断数据是否为SFNT或TTC容器
// 入参: data 待检测字体字节切片
// 返回: bool 是否为SFNT或TTC格式
func isSFNT(data []byte) bool {
	if len(data) < 12 {
		return false
	}
	switch string(data[:4]) {
	case "\x00\x01\x00\x00", "OTTO", "true", "ttcf":
		return true
	}
	return false
}

// isBareCFF 判断数据是否为裸CFF 1.0流
// 入参: data 待检测字体字节切片
// 返回: bool 是否为裸CFF 1.0格式
func isBareCFF(data []byte) bool {
	return len(data) >= 4 && data[0] == 1 && data[1] == 0 && data[2] >= 4 && data[3] >= 1 && data[3] <= 4
}

// applyFontMatrix 将字形设计坐标按字体矩阵变换到1-EM空间
// 入参: m 2x3仿射字体矩阵, x 设计空间X坐标, y 设计空间Y坐标
// 返回: gfxgo.Point 变换后的1-EM空间坐标点
func applyFontMatrix(m [6]float64, x, y float64) gfxgo.Point {
	return gfxgo.Point{
		X: m[0]*x + m[2]*y + m[4],
		Y: m[1]*x + m[3]*y + m[5],
	}
}

// isFinite 判断浮点数是否为有限值
// 入参: v 待检测浮点数值
// 返回: bool 是否为非NaN且非无穷大的有限值
func isFinite(v float64) bool {
	return !math.IsNaN(v) && !math.IsInf(v, 0)
}

// UnitsPerEm 返回字体每EM设计单位数
// 返回: float64 每EM设计单位数
func (f *Face) UnitsPerEm() float64 {
	if f.unitsPerEm <= 0 {
		return 1000
	}
	return f.unitsPerEm
}

// Ascent 返回归一化到1000单位的上升高度
// 返回: float64 1000-EM上升高度
func (f *Face) Ascent() float64 {
	return f.ascent
}

// Descent 返回归一化到1000单位的下降深度（通常为负值）
// 返回: float64 1000-EM下降深度
func (f *Face) Descent() float64 {
	return f.descent
}

// HheaAscent 返回归一化到1000单位的hhea表上升高度
// 返回: float64 1000-EM hhea上升高度
func (f *Face) HheaAscent() float64 {
	return f.hheaAscent
}

// HheaDescent 返回归一化到1000单位的hhea表下降深度（通常为负值）
// 返回: float64 1000-EM hhea下降深度
func (f *Face) HheaDescent() float64 {
	return f.hheaDescent
}

// HheaLineGap 返回归一化到1000单位的hhea表行间距
// 返回: float64 1000-EM hhea行间距
func (f *Face) HheaLineGap() float64 {
	return f.hheaLineGap
}

// WinAscent 返回归一化到1000单位的Windows上升高度（来自OS/2 usWinAscent，缺表时回退hhea Ascent）
// 返回: float64 1000-EM Windows上升高度
func (f *Face) WinAscent() float64 {
	return f.winAscent
}

// WinDescent 返回归一化到1000单位的Windows下降深度（正值，来自OS/2 usWinDescent，缺表时回退hhea Descent）
// 返回: float64 1000-EM Windows下降深度
func (f *Face) WinDescent() float64 {
	return f.winDescent
}

// TypoAscent 返回归一化到1000单位的排版上升高度（来自OS/2 sTypoAscender，缺表时回退hhea Ascent）
// 返回: float64 1000-EM排版上升高度
func (f *Face) TypoAscent() float64 {
	return f.typoAscent
}

// TypoDescent 返回归一化到1000单位的排版下降深度（通常为负值，来自OS/2 sTypoDescender，缺表时回退hhea Descent）
// 返回: float64 1000-EM排版下降深度
func (f *Face) TypoDescent() float64 {
	return f.typoDescent
}

// TypoLineGap 返回归一化到1000单位的排版行间距（来自OS/2 sTypoLineGap，缺表时回退hhea LineGap）
// 返回: float64 1000-EM排版行间距
func (f *Face) TypoLineGap() float64 {
	return f.typoLineGap
}

// UseTypoMetrics 返回OS/2表fsSelection第7位USE_TYPO_METRICS(0x0080)标志
// 返回: bool 是否启用排版度量标志
func (f *Face) UseTypoMetrics() bool {
	return f.useTypoMetrics
}

// Kerning 返回指定字偶在1000-EM空间中的水平字偶距调整值（优先GPOS PairPos，缺表时回退kern）
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: float64 1000-EM水平字偶距调整值
func (f *Face) Kerning(leftGID, rightGID uint16) float64 {
	return f.KerningForScript("", leftGID, rightGID)
}

// KerningForScript 按脚本返回指定字偶在1000-EM空间中的水平字偶距调整值
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: float64 1000-EM水平字偶距调整值
func (f *Face) KerningForScript(script string, leftGID, rightGID uint16) float64 {
	if f == nil || f.shaping == nil {
		return 0
	}
	v := f.shaping.kerningForScript(script, leftGID, rightGID)
	if v == 0 {
		return 0
	}
	return v * 1000.0 / f.UnitsPerEm()
}

// PairAdjustment 返回默认脚本下指定字偶在1000-EM空间中的全部4分量定位调整值
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: PairAdjustment 双字形定位调整值, bool 是否存在匹配调整
func (f *Face) PairAdjustment(leftGID, rightGID uint16) (PairAdjustment, bool) {
	return f.PairAdjustmentForScript("", leftGID, rightGID)
}

// PairAdjustmentForScript 按脚本返回指定字偶在1000-EM空间中的全部4分量定位调整值
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: PairAdjustment 双字形定位调整值, bool 是否存在匹配调整
func (f *Face) PairAdjustmentForScript(script string, leftGID, rightGID uint16) (PairAdjustment, bool) {
	if f == nil || f.shaping == nil {
		return PairAdjustment{}, false
	}
	d, ok := f.shaping.pairDelta(script, leftGID, rightGID)
	if !ok {
		return PairAdjustment{}, false
	}
	scale := 1000.0 / f.UnitsPerEm()
	return PairAdjustment{
		XPlacement1: float64(d.xPlacement1) * scale,
		YPlacement1: float64(d.yPlacement1) * scale,
		XAdvance1:   float64(d.xAdvance1) * scale,
		YAdvance1:   float64(d.yAdvance1) * scale,
		XPlacement2: float64(d.xPlacement2) * scale,
		YPlacement2: float64(d.yPlacement2) * scale,
		XAdvance2:   float64(d.xAdvance2) * scale,
		YAdvance2:   float64(d.yAdvance2) * scale,
	}, true
}

// MarkOffset 返回GPOS组合附标对齐基准字形锚点所需的1000-EM位移（Y轴向上）
// 入参: baseGID 基准字形编号, markGID 组合附标字形编号
// 返回: float64 1000-EM水平位移, float64 1000-EM垂直位移, bool 是否存在锚点对齐
func (f *Face) MarkOffset(baseGID, markGID uint16) (dx, dy float64, ok bool) {
	return f.MarkOffsetForScript("", baseGID, markGID, -1)
}

// MarkOffsetForScript 按脚本与连字分量索引返回GPOS附标对齐位移（1000-EM，Y轴向上）
// 入参: script OpenType脚本标签, baseGID 基准字形编号, markGID 组合附标字形编号, compIdx 连字分量索引（负值表示自动匹配）
// 返回: float64 1000-EM水平位移, float64 1000-EM垂直位移, bool 是否存在锚点对齐
func (f *Face) MarkOffsetForScript(script string, baseGID, markGID uint16, compIdx int) (dx, dy float64, ok bool) {
	if f == nil || f.shaping == nil {
		return 0, 0, false
	}
	rx, ry, found := f.shaping.markOffsetForScript(script, baseGID, markGID, compIdx)
	if !found {
		return 0, 0, false
	}
	scale := 1000.0 / f.UnitsPerEm()
	return rx * scale, ry * scale, true
}

// IsMarkGlyph 按GDEF GlyphClassDef判断字形是否属于组合附标类
// 入参: gid 字形编号
// 返回: bool 是否属于组合附标类
func (f *Face) IsMarkGlyph(gid uint16) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.isMarkGlyph(gid)
}

// VerticalGlyph 查询GSUB vrt2/vert竖排替换字形编号
// 入参: gid 原始字形编号
// 返回: uint16 竖排替换字形编号, bool 是否存在替换
func (f *Face) VerticalGlyph(gid uint16) (uint16, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	return f.shaping.verticalGlyph(gid)
}

// VerticalGlyphForLang 按语言系统标签(ZHS/ZHT/JAN/KOR等)查询GSUB vrt2/vert竖排替换字形编号
// 入参: gid 原始字形编号, lang 语言标签或BCP47语言码
// 返回: uint16 竖排替换字形编号, bool 是否存在替换
func (f *Face) VerticalGlyphForLang(gid uint16, lang string) (uint16, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	return f.shaping.verticalGlyphForLang(gid, lang)
}

// MatchLigature 匹配字形序列前缀对应的GSUB liga连字字形与消耗字形数
// 入参: gids 待匹配字形编号序列
// 返回: uint16 连字目标字形编号, int 消耗的输入字形数, bool 是否匹配连字
func (f *Face) MatchLigature(gids []uint16) (ligGID uint16, consumed int, ok bool) {
	return f.MatchLigatureForScript("", gids)
}

// MatchLigatureForScript 按脚本匹配字形序列前缀对应的GSUB连字字形与消耗字形数
// 入参: script OpenType脚本标签, gids 待匹配字形编号序列
// 返回: uint16 连字目标字形编号, int 消耗的输入字形数, bool 是否匹配连字
func (f *Face) MatchLigatureForScript(script string, gids []uint16) (ligGID uint16, consumed int, ok bool) {
	if f == nil || f.shaping == nil {
		return 0, 0, false
	}
	return f.shaping.matchLigatureForScript(script, gids)
}

// ArabicFormGlyph 查询阿拉伯语isol/init/medi/fina单替换字形编号
// 入参: gid 原始字形编号, form 呈现形式特征名（isol/init/medi/fina）
// 返回: uint16 替换字形编号, bool 是否存在替换
func (f *Face) ArabicFormGlyph(gid uint16, form string) (uint16, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	return f.shaping.arabicFormGlyph(gid, form)
}

// HasColorTable 判断字体是否包含COLR/CPAL、CBDT/sbix或SVG彩色字形表
// 返回: bool 是否包含彩色字形表
func (f *Face) HasColorTable() bool {
	return f != nil && f.color != nil
}

// HasActiveGSUB 判断字体在指定脚本与特性集合下是否存在有效GSUB查找表
// 入参: script OpenType脚本标签, featureTags 特性标签列表
// 返回: bool 是否存在可触发的GSUB查找表
func (f *Face) HasActiveGSUB(script string, featureTags ...string) bool {
	if f == nil || f.shaping == nil || len(f.shaping.gsubLookups) == 0 {
		return false
	}
	sd := f.shaping.gsubForScript(script)
	if sd == nil || len(sd.features) == 0 {
		return false
	}
	for _, tag := range featureTags {
		if len(sd.features[tag]) > 0 {
			return true
		}
	}
	return false
}

// HasActiveGPOS 判断字体在指定脚本与字偶距开关下是否存在有效GPOS或传统kern定位表
// 入参: script OpenType脚本标签, enableKern 是否启用字偶距定位
// 返回: bool 是否存在可触发的GPOS或kern定位表
func (f *Face) HasActiveGPOS(script string, enableKern bool) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	sd := f.shaping.gposForScript(script)
	if sd != nil && len(sd.baseLookups) > 0 {
		return true
	}
	if enableKern && sd != nil && len(sd.kernLookups) > 0 {
		return true
	}
	if enableKern && len(f.shaping.kernTables) > 0 {
		return true
	}
	return false
}

// HasArabicGSUB 判断字体是否包含阿拉伯语脚本GSUB连写或必需连字特征
// 返回: bool 是否具备阿拉伯语GSUB特征
func (f *Face) HasArabicGSUB() bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.hasArabicGSUB()
}

// ApplyGSUBFeatures 按脚本顺序执行指定GSUB特征集合并返回替换后的字形序列
// 入参: script OpenType脚本标签, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []uint16 替换后的字形编号序列
func (f *Face) ApplyGSUBFeatures(script string, gids []uint16, featureTags ...string) []uint16 {
	if f == nil || f.shaping == nil {
		return gids
	}
	return f.shaping.applyScriptFeatures(script, gids, featureTags...)
}

// ApplyGSUBFeaturesWithInfo 按脚本顺序执行指定GSUB特征集合并返回带来源索引与连字分量的字形序列
// 入参: script OpenType脚本标签, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []ShapedGlyph 替换后的带元数据字形序列
func (f *Face) ApplyGSUBFeaturesWithInfo(script string, gids []uint16, featureTags ...string) []ShapedGlyph {
	if f == nil || f.shaping == nil {
		out := make([]ShapedGlyph, len(gids))
		for i, g := range gids {
			out[i] = ShapedGlyph{GID: g, SourceIndex: i, SourceEnd: i + 1, CompIndex: -1}
		}
		return out
	}
	return f.shaping.applyScriptFeaturesWithInfo(script, gids, featureTags...)
}

// ApplyGPOS 按脚本对整段同字体字形序列执行完整GPOS必需定位与可选kern字偶距定位并返回1000-EM调整结果
// 入参: script OpenType脚本标签, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引（可为nil）, enableKern 是否启用GPOS kern与传统kern表字偶距
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOS(script string, gids []uint16, advances []float64, compIdxs []int, enableKern bool) []GlyphPos {
	if f == nil || f.shaping == nil || len(gids) == 0 {
		return make([]GlyphPos, len(gids))
	}
	return f.shaping.applyGPOS(script, gids, advances, compIdxs, f.UnitsPerEm(), enableKern)
}

// VerticalAdvance 返回字形在1000-EM空间中的竖排步进高度（来自vhea/vmtx表）
// 入参: gid 字形编号
// 返回: float64 1000-EM竖排步进高度, bool 是否存在竖排度量
func (f *Face) VerticalAdvance(gid uint16) (float64, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	v, ok := f.shaping.verticalAdvance(gid)
	if !ok {
		return 0, false
	}
	return v * 1000.0 / f.UnitsPerEm(), true
}

// VerticalTopSideBearing 返回字形在1000-EM空间中的上侧边距topSideBearing（来自vmtx表）
// 入参: gid 字形编号
// 返回: float64 1000-EM上侧边距, bool 是否存在该度量
func (f *Face) VerticalTopSideBearing(gid uint16) (float64, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	v, ok := f.shaping.verticalTopSideBearing(gid)
	if !ok {
		return 0, false
	}
	return v * 1000.0 / f.UnitsPerEm(), true
}

// VerticalOriginY 返回字形在1000-EM空间中的竖排原点Y坐标（来自VORG表）
// 入参: gid 字形编号
// 返回: float64 1000-EM竖排原点Y坐标, bool 是否存在VORG表
func (f *Face) VerticalOriginY(gid uint16) (float64, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	v, ok := f.shaping.verticalOriginY(gid)
	if !ok {
		return 0, false
	}
	return v * 1000.0 / f.UnitsPerEm(), true
}

// ColorGlyphLayers 返回COLR/CPAL彩色字形的全部矢量图层及颜色
// 入参: gid 字形编号
// 返回: []ColorGlyphLayer 彩色矢量图层列表, bool 是否为COLR彩色字形
func (f *Face) ColorGlyphLayers(gid uint16) ([]ColorGlyphLayer, bool) {
	if f == nil || f.color == nil {
		return nil, false
	}
	return f.color.layers(gid)
}

// ColorGlyphBitmap 按目标像素字号ppem返回CBDT/CBLC、sbix或SVG彩色字形载荷与格式名
// 入参: gid 字形编号, ppem 目标像素字号
// 返回: []byte 位图或SVG载荷字节, string 载荷格式名, bool 是否命中彩色字形
func (f *Face) ColorGlyphBitmap(gid uint16, ppem int) (data []byte, format string, ok bool) {
	if f == nil || f.color == nil {
		return nil, "", false
	}
	return f.color.bitmap(gid, ppem)
}

// ColorGlyphBitmapWithMetrics 按目标像素字号ppem返回CBDT/CBLC、sbix或SVG彩色字形载荷及真实绘制度量
// 入参: gid 字形编号, ppem 目标像素字号
// 返回: []byte 位图或SVG载荷字节, string 载荷格式名, ColorGlyphMetrics 彩色字形绘制度量, bool 是否命中彩色字形
func (f *Face) ColorGlyphBitmapWithMetrics(gid uint16, ppem int) (data []byte, format string, metrics ColorGlyphMetrics, ok bool) {
	if f == nil || f.color == nil {
		return nil, "", ColorGlyphMetrics{}, false
	}
	return f.color.bitmapWithMetrics(gid, ppem)
}

// RawData 返回字体原始字节切片
// 返回: []byte 字体原始字节切片
func (f *Face) RawData() []byte {
	return f.Data
}

// FaceIndex 返回字体集合中的0基索引
// 返回: int 零基字体面索引
func (f *Face) FaceIndex() int {
	return f.faceIndex
}

// GlyphID 查找Unicode码点对应的字形编号
// 入参: r Unicode码点
// 返回: uint16 字形编号, bool 是否命中
func (f *Face) GlyphID(r rune) (uint16, bool) {
	if f.sfnt != nil {
		if gid, ok := f.sfnt.lookupRune(r); ok {
			return gid, true
		}
	}
	if name := runeToGlyphName(r); name != "" {
		return f.GlyphByName(name)
	}
	return 0, false
}

// GlyphByName 按字形名称查找字形编号
// 入参: name PostScript字形名称
// 返回: uint16 字形编号, bool 是否命中
func (f *Face) GlyphByName(name string) (uint16, bool) {
	if name == "" {
		return 0, false
	}
	if f.cff != nil {
		if gid, ok := f.cff.nameToGID[name]; ok {
			return gid, true
		}
	}
	if f.sfnt != nil {
		if gid, ok := f.sfnt.lookupName(name); ok {
			return gid, true
		}
	}
	return 0, false
}

// Advance 返回字形在1000单位文字空间中的水平前进宽度
// 入参: gid 字形编号
// 返回: float64 1000-EM水平前进宽度
func (f *Face) Advance(gid uint16) float64 {
	if f.sfnt != nil {
		if adv, ok := f.sfnt.advance(gid); ok {
			return adv * 1000.0 / f.UnitsPerEm()
		}
	}
	if f.cff != nil {
		if adv, ok := f.cff.advance(gid); ok {
			return adv * f.fontMatrix[0] * 1000.0
		}
	}
	return 500
}

// Outline 返回字形在1-EM空间（Y轴向上）的矢量轮廓路径
// 入参: gid 字形编号
// 返回: gfxgo.Path 归一化矢量轮廓路径, bool 轮廓是否非空, error 解码错误
func (f *Face) Outline(gid uint16) (gfxgo.Path, bool, error) {
	hi := gid >> 8
	lo := gid & 0xFF
	if page := f.outlinePages[hi].Load(); page != nil {
		if cached := page.slots[lo].Load(); cached != nil {
			return cached.path, cached.ok, nil
		}
	}
	var path gfxgo.Path
	var err error
	switch f.Kind {
	case KindTrueType:
		path, err = f.sfnt.outline(gid, f.fontMatrix)
	case KindOpenTypeCFF, KindCFF:
		path, err = f.cff.outline(gid, f.fontMatrix)
	case KindColorBitmap:
		return gfxgo.Path{}, false, nil
	default:
		return gfxgo.Path{}, false, fmt.Errorf("unsupported font kind")
	}
	if err != nil {
		return gfxgo.Path{}, false, err
	}
	ok := !path.Empty()
	entry := &cachedOutline{path: path, ok: ok}
	page := f.outlinePages[hi].Load()
	if page == nil {
		np := &outlinePage{}
		if f.outlinePages[hi].CompareAndSwap(nil, np) {
			page = np
		} else {
			page = f.outlinePages[hi].Load()
		}
	}
	if !page.slots[lo].CompareAndSwap(nil, entry) {
		if existing := page.slots[lo].Load(); existing != nil {
			return existing.path, existing.ok, nil
		}
	}
	return path, ok, nil
}
