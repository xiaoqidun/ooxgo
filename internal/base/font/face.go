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
	"context"
	"fmt"
	"math"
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

// nextFaceID 为每个新建字体面分配进程内唯一非零递增标识
var nextFaceID atomic.Uint64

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
	id             uint64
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
	underlinePos   float64
	underlineThick float64
	strikeoutPos   float64
	strikeoutThick float64
	fontMatrix     [6]float64
	sfnt           *sfntFace
	cff            *cffProgram
	shaping        *sfntShaping
	color          *sfntColor
	variation      *sfntVariation
	math           *sfntMath
	varCoords      []float64
	baseInfo       *FaceInfo
	baseMetrics    *faceBaseMetrics
	fileAnchor     *cachedFontFile
	outlineFn      gfxgo.GlyphOutlineFunc
	outlinePages   [256]atomic.Pointer[outlinePage]
	varAdvCache    atomic.Pointer[varAdvanceCache]
}

// faceBaseMetrics 保存可变字体默认轴位置下的1000-EM基准全局度量，供MVAR派生实例复用
type faceBaseMetrics struct {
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
	underlinePos   float64
	underlineThick float64
	strikeoutPos   float64
	strikeoutThick float64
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

// varAdvanceCache 为缺失HVAR表的可变字体实例缓存1000-EM字形前进宽度
type varAdvanceCache struct {
	pages [256]atomic.Pointer[varAdvancePage]
}

// varAdvancePage 保存256个字形编号对应的无锁前进宽度位缓存槽位
type varAdvancePage struct {
	vals [256]atomic.Uint64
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

// DeobfuscateODTTF 按ECMA-376 Part 2第14.2.1节将ODTTF字体前32字节与16字节GUID逆序异或去混淆
// 入参: data 混淆后的ODTTF原始字节切片, guid 混淆密钥GUID字符串
// 返回: []byte 去混淆后的字体字节切片, error 长度或GUID格式错误
func DeobfuscateODTTF(data []byte, guid string) ([]byte, error) {
	return xorODTTF(data, guid)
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

// initFaceRuntime 为新建字体面分配唯一ID并预绑定零分配字形轮廓回调
// 入参: f 新建字体面指针
// 返回: *Face 初始化完成的字体面指针
func initFaceRuntime(f *Face) *Face {
	f.id = nextFaceID.Add(1)
	f.outlineFn = func(gid uint32) (gfxgo.Path, bool) {
		if gid > math.MaxUint16 {
			return gfxgo.Path{}, false
		}
		p, ok, err := f.Outline(uint16(gid))
		if err != nil || !ok {
			return gfxgo.Path{}, false
		}
		return p, true
	}
	return f
}

// ID 返回字体面在当前进程内的全局唯一标识，用于gfxgo字形缓存键隔离
// 返回: uint64 字体面唯一标识
func (f *Face) ID() uint64 {
	if f == nil {
		return 0
	}
	return f.id
}

// GlyphOutlineFunc 返回预绑定的gfxgo字形轮廓回调函数，复用调用无额外闭包分配
// 返回: gfxgo.GlyphOutlineFunc 字形轮廓回调函数
func (f *Face) GlyphOutlineFunc() gfxgo.GlyphOutlineFunc {
	if f == nil {
		return nil
	}
	return f.outlineFn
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

// KerningForScript 按脚本返回指定字偶在1000-EM空间中的水平字偶距调整值（自动叠加可变轴增量）
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: float64 1000-EM水平字偶距调整值
func (f *Face) KerningForScript(script string, leftGID, rightGID uint16) float64 {
	if f == nil || f.shaping == nil {
		return 0
	}
	d, ok := f.shaping.pairDeltaWithCoords(script, leftGID, rightGID, f.varCoords)
	if !ok {
		return 0
	}
	v := d.XAdvance1 + d.XPlacement2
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

// PairAdjustmentForScript 按脚本返回指定字偶在1000-EM空间中的全部4分量定位调整值（自动叠加可变轴增量）
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: PairAdjustment 双字形定位调整值, bool 是否存在匹配调整
func (f *Face) PairAdjustmentForScript(script string, leftGID, rightGID uint16) (PairAdjustment, bool) {
	if f == nil || f.shaping == nil {
		return PairAdjustment{}, false
	}
	d, ok := f.shaping.pairDeltaWithCoords(script, leftGID, rightGID, f.varCoords)
	if !ok {
		return PairAdjustment{}, false
	}
	scale := 1000.0 / f.UnitsPerEm()
	return PairAdjustment{
		XPlacement1: d.XPlacement1 * scale,
		YPlacement1: d.YPlacement1 * scale,
		XAdvance1:   d.XAdvance1 * scale,
		YAdvance1:   d.YAdvance1 * scale,
		XPlacement2: d.XPlacement2 * scale,
		YPlacement2: d.YPlacement2 * scale,
		XAdvance2:   d.XAdvance2 * scale,
		YAdvance2:   d.YAdvance2 * scale,
	}, true
}

// MarkOffset 返回GPOS组合附标对齐基准字形锚点所需的1000-EM位移（Y轴向上）
// 入参: baseGID 基准字形编号, markGID 组合附标字形编号
// 返回: float64 1000-EM水平位移, float64 1000-EM垂直位移, bool 是否存在锚点对齐
func (f *Face) MarkOffset(baseGID, markGID uint16) (dx, dy float64, ok bool) {
	return f.MarkOffsetForScript("", baseGID, markGID, -1)
}

// MarkOffsetForScript 按脚本与连字分量索引返回GPOS附标对齐位移（1000-EM，Y轴向上，自动叠加Anchor Format 3可变增量）
// 入参: script OpenType脚本标签, baseGID 基准字形编号, markGID 组合附标字形编号, compIdx 连字分量索引（负值表示自动匹配）
// 返回: float64 1000-EM水平位移, float64 1000-EM垂直位移, bool 是否存在锚点对齐
func (f *Face) MarkOffsetForScript(script string, baseGID, markGID uint16, compIdx int) (dx, dy float64, ok bool) {
	if f == nil || f.shaping == nil {
		return 0, 0, false
	}
	rx, ry, found := f.shaping.markOffsetForScriptWithCoords(script, baseGID, markGID, compIdx, f.varCoords)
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
	return f.ArabicFormGlyphForLang(gid, form, "")
}

// ArabicFormGlyphForLang 按语言系统标签查询阿拉伯语isol/init/medi/fina单替换字形编号
// 入参: gid 原始字形编号, form 呈现形式特征名（isol/init/medi/fina）, lang 语言标签或BCP47语言码
// 返回: uint16 替换字形编号, bool 是否存在替换
func (f *Face) ArabicFormGlyphForLang(gid uint16, form, lang string) (uint16, bool) {
	if f == nil || f.shaping == nil {
		return 0, false
	}
	return f.shaping.arabicFormGlyphForLang(gid, form, lang)
}

// HasColorTable 判断字体是否包含COLR/CPAL、CBDT/sbix或SVG彩色字形表
// 返回: bool 是否包含彩色字形表
func (f *Face) HasColorTable() bool {
	return f != nil && f.color != nil
}

// HasActiveGSUBForLang 判断字体在指定脚本、语言系统标签与特性集合下是否存在有效GSUB查找表（轻量头扫描不触发子表全量解析，自动感知FeatureVariations与rvrn）
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, featureTags 特性标签列表
// 返回: bool 是否存在可触发的GSUB查找表
func (f *Face) HasActiveGSUBForLang(script, lang string, featureTags ...string) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.hasActiveGSUBForLang(script, lang, f.varCoords, featureTags...)
}

// IsGIDAffectedByGSUBForLang 精确判断单个字形是否在指定脚本、语言与特征集合的活跃GSUB首字形覆盖集中
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, gid 字形编号, featureTags 特征标签列表
// 返回: bool 该字形是否可能触发GSUB替换
func (f *Face) IsGIDAffectedByGSUBForLang(script, lang string, gid uint16, featureTags ...string) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.isGIDAffectedByGSUBForLang(script, lang, f.varCoords, gid, featureTags...)
}

// IsAnyGIDAffectedByGSUBForLang 精确判断字形序列中是否有任意字形可能触发指定脚本、语言与特征集合的活跃GSUB查找表
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号切片, featureTags 特征标签列表
// 返回: bool 序列是否可能发生GSUB替换
func (f *Face) IsAnyGIDAffectedByGSUBForLang(script, lang string, gids []uint16, featureTags ...string) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.isAnyGIDAffectedByGSUBForLang(script, lang, f.varCoords, gids, featureTags...)
}

// HasActiveGPOSForLang 判断字体在指定脚本、语言系统标签与字偶距开关下是否存在有效GPOS或传统kern定位表（轻量头扫描不触发子表全量解析，自动感知FeatureVariations）
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, enableKern 是否启用字偶距定位
// 返回: bool 是否存在可触发的GPOS或kern定位表
func (f *Face) HasActiveGPOSForLang(script, lang string, enableKern bool) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.hasActiveGPOSForLang(script, lang, f.varCoords, enableKern)
}

// HasActiveGPOSForPlainLang 在已知文本段是否含组合附标与CJK标点的前提下轻量判断是否存在可能生效的GPOS或传统kern定位表
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, enableKern 是否启用字偶距, hasMarks 是否含组合附标, hasCJKPunct 是否含可挤压CJK标点
// 返回: bool 是否存在可能生效的GPOS或kern定位表
func (f *Face) HasActiveGPOSForPlainLang(script, lang string, enableKern, hasMarks, hasCJKPunct bool) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.hasActiveGPOSForPlainLang(script, lang, f.varCoords, enableKern, hasMarks, hasCJKPunct)
}

// HasGPOSFeature 判断字体在指定脚本下是否包含指定GPOS定位特性（如chws/vchw/halt/vhal/vkrn/vpal）
// 入参: script OpenType脚本标签, featureTag GPOS特性标签
// 返回: bool 是否存在该特性查找表
func (f *Face) HasGPOSFeature(script, featureTag string) bool {
	return f.HasGPOSFeatureForLang(script, "", featureTag)
}

// HasGPOSFeatureForLang 判断字体在指定脚本与语言系统标签下是否包含指定GPOS定位特性
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, featureTag GPOS特性标签
// 返回: bool 是否存在该特性查找表
func (f *Face) HasGPOSFeatureForLang(script, lang, featureTag string) bool {
	if f == nil || f.shaping == nil {
		return false
	}
	return f.shaping.hasGPOSFeatureForLang(script, lang, f.varCoords, featureTag)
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
	return f.ApplyGSUBFeaturesForLang(script, "", gids, featureTags...)
}

// ApplyGSUBFeaturesForLang 按脚本与语言系统标签顺序执行指定GSUB特征集合并返回替换后的字形序列
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []uint16 替换后的字形编号序列
func (f *Face) ApplyGSUBFeaturesForLang(script, lang string, gids []uint16, featureTags ...string) []uint16 {
	if f == nil || f.shaping == nil {
		return gids
	}
	shaped := f.shaping.applyScriptFeaturesForLangWithInfoCoordsInto(nil, script, lang, gids, f.varCoords, featureTags...)
	out := make([]uint16, len(shaped))
	for i, it := range shaped {
		out[i] = it.GID
	}
	return out
}

// ApplyGSUBFeaturesWithInfo 按脚本顺序执行指定GSUB特征集合并返回带来源索引与连字分量的字形序列
// 入参: script OpenType脚本标签, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []ShapedGlyph 替换后的带元数据字形序列
func (f *Face) ApplyGSUBFeaturesWithInfo(script string, gids []uint16, featureTags ...string) []ShapedGlyph {
	return f.ApplyGSUBFeaturesForLangInto(nil, script, "", gids, featureTags...)
}

// ApplyGSUBFeaturesForLangInto 按脚本与语言系统标签顺序执行指定GSUB特征集合并优先复用调用方缓冲返回带元数据字形序列
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []ShapedGlyph 替换后的带元数据字形序列
func (f *Face) ApplyGSUBFeaturesForLangInto(dst []ShapedGlyph, script, lang string, gids []uint16, featureTags ...string) []ShapedGlyph {
	if f == nil || f.shaping == nil {
		if cap(dst) >= len(gids) {
			dst = dst[:len(gids)]
		} else {
			dst = make([]ShapedGlyph, len(gids))
		}
		for i, g := range gids {
			dst[i] = ShapedGlyph{GID: g, SourceIndex: i, SourceEnd: i + 1, CompIndex: -1}
		}
		return dst
	}
	return f.shaping.applyScriptFeaturesForLangWithInfoCoordsInto(dst, script, lang, gids, f.varCoords, featureTags...)
}

// ApplyGSUBMaskedForLang 按逐字形Feature Mask与音节边界在带元数据字形序列上执行单阶段GSUB特征集合（自动支持FeatureVariations）
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, items 带逐字形Mask与Syllable的字形序列, specs 本阶段启用的特征掩码规格列表
// 返回: []ShapedGlyph 执行替换后的字形序列
func (f *Face) ApplyGSUBMaskedForLang(script, lang string, items []ShapedGlyph, specs ...MaskedFeatureSpec) []ShapedGlyph {
	if f == nil || f.shaping == nil || len(items) == 0 {
		return items
	}
	return f.shaping.applyMaskedFeaturesForLangCoords(items, script, lang, specs, f.varCoords)
}

// ApplyGPOS 按脚本对整段同字体字形序列执行完整GPOS必需定位、chws上下文标点挤压与可选kern字偶距定位并返回1000-EM调整结果
// 入参: script OpenType脚本标签, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引（可为nil）, enableKern 是否启用GPOS kern与传统kern表字偶距
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOS(script string, gids []uint16, advances []float64, compIdxs []int, enableKern bool) []GlyphPos {
	return f.ApplyGPOSForLangInto(nil, script, "", gids, advances, compIdxs, enableKern)
}

// ApplyGPOSForLangInto 按脚本与语言系统标签执行完整GPOS定位（含chws）并优先复用调用方缓冲
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引（可为nil）, enableKern 是否启用字偶距
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOSForLangInto(dst []GlyphPos, script, lang string, gids []uint16, advances []float64, compIdxs []int, enableKern bool) []GlyphPos {
	return f.ApplyGPOSWithFeaturesForLangInto(dst, script, lang, gids, advances, compIdxs, enableKern, "chws")
}

// ApplyGPOSWithFeatures 按脚本对字形序列执行必需GPOS定位、可选kern与指定额外GPOS特性（如chws/vchw/halt/vhal/vkrn/vpal）
// 入参: script OpenType脚本标签, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引, enableKern 是否启用字偶距, extraFeatures 额外启用的GPOS特性标签列表
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOSWithFeatures(script string, gids []uint16, advances []float64, compIdxs []int, enableKern bool, extraFeatures ...string) []GlyphPos {
	return f.ApplyGPOSWithFeaturesForLangInto(nil, script, "", gids, advances, compIdxs, enableKern, extraFeatures...)
}

// ApplyGPOSWithFeaturesForLang 按脚本与语言系统标签执行必需GPOS定位、可选kern与指定额外GPOS特性
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引, enableKern 是否启用字偶距, extraFeatures 额外启用的GPOS特性标签列表
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOSWithFeaturesForLang(script, lang string, gids []uint16, advances []float64, compIdxs []int, enableKern bool, extraFeatures ...string) []GlyphPos {
	return f.ApplyGPOSWithFeaturesForLangInto(nil, script, lang, gids, advances, compIdxs, enableKern, extraFeatures...)
}

// ApplyGPOSWithFeaturesForLangInto 按脚本与语言系统标签执行必需GPOS定位、可选kern与指定额外GPOS特性并优先复用调用方缓冲
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引, enableKern 是否启用字偶距, extraFeatures 额外启用的GPOS特性标签列表
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOSWithFeaturesForLangInto(dst []GlyphPos, script, lang string, gids []uint16, advances []float64, compIdxs []int, enableKern bool, extraFeatures ...string) []GlyphPos {
	return f.ApplyGPOSWithDirForLangInto(dst, script, lang, gids, advances, compIdxs, enableKern, false, extraFeatures...)
}

// ApplyGPOSWithDirForLangInto 按脚本、语言系统标签与文本方向执行必需GPOS定位、可选kern与指定额外GPOS特性并优先复用调用方缓冲
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引, enableKern 是否启用字偶距, rtl 是否为从右到左段落, extraFeatures 额外启用的GPOS特性标签列表
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (f *Face) ApplyGPOSWithDirForLangInto(dst []GlyphPos, script, lang string, gids []uint16, advances []float64, compIdxs []int, enableKern, rtl bool, extraFeatures ...string) []GlyphPos {
	if f == nil || f.shaping == nil || len(gids) == 0 {
		if cap(dst) >= len(gids) {
			dst = dst[:len(gids)]
			clear(dst)
			return dst
		}
		return make([]GlyphPos, len(gids))
	}
	return f.shaping.applyGPOSWithFeaturesForLangCoordsDirInto(dst, script, lang, gids, advances, compIdxs, f.UnitsPerEm(), enableKern, rtl, f.varCoords, extraFeatures...)
}

// HalfWidthAdjustment 查询指定字形在GPOS halt(横排)或vhal(竖排)特性中的半角挤压位置偏移与前进增量（1000-EM）
// 入参: script OpenType脚本标签, gid 字形编号, vertical 是否为竖排模式
// 返回: float64 1000-EM位置偏移, float64 1000-EM前进宽度增量, bool 是否命中halt/vhal调整
func (f *Face) HalfWidthAdjustment(script string, gid uint16, vertical bool) (float64, float64, bool) {
	if f == nil || f.shaping == nil {
		return 0, 0, false
	}
	return f.shaping.halfWidthAdjustWithCoords(script, gid, vertical, f.UnitsPerEm(), f.varCoords)
}

// VerticalAdvance 返回字形在1000-EM空间中的竖排步进高度（来自vhea/vmtx表，可变字体自动叠加VVAR增量）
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
	if f.variation != nil && len(f.varCoords) > 0 {
		if d, hit := f.variation.verticalAdvanceDelta(gid, f.varCoords); hit {
			v += d
			if v < 0 {
				v = 0
			}
		}
	}
	return v * 1000.0 / f.UnitsPerEm(), true
}

// VerticalTopSideBearing 返回字形在1000-EM空间中的上侧边距topSideBearing（来自vmtx表，可变字体自动叠加VVAR增量）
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
	if f.variation != nil && len(f.varCoords) > 0 {
		if d, hit := f.variation.verticalTSBDelta(gid, f.varCoords); hit {
			v += d
		}
	}
	return v * 1000.0 / f.UnitsPerEm(), true
}

// VerticalOriginY 返回字形在1000-EM空间中的竖排原点Y坐标（来自VORG表，可变字体自动叠加VVAR增量）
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
	if f.variation != nil && len(f.varCoords) > 0 {
		if d, hit := f.variation.verticalOriginDelta(gid, f.varCoords); hit {
			v += d
		}
	}
	return v * 1000.0 / f.UnitsPerEm(), true
}

// MathConstants 返回OpenType MATH表解析出的全部数学排版常量（不含MATH表返回nil）
// 返回: *MathConstants 数学排版常量只读指针
func (f *Face) MathConstants() *MathConstants {
	if f == nil || f.math == nil {
		return nil
	}
	return f.math.constants
}

// MathVariants 返回OpenType MATH表解析出的可拉伸数学符号变体与组装表（不含时返回nil）
// 返回: *MathVariants 数学可拉伸变体表只读指针
func (f *Face) MathVariants() *MathVariants {
	if f == nil || f.math == nil {
		return nil
	}
	return f.math.variants
}

// MathItalicsCorrection 查询OpenType MATH表中指定字形的斜体校正值（设计单位）
// 入参: gid 字形编号
// 返回: int16 斜体校正值, bool 是否存在记录
func (f *Face) MathItalicsCorrection(gid uint16) (int16, bool) {
	if f == nil || f.math == nil {
		return 0, false
	}
	return f.math.italicsCorrection(gid)
}

// MathTopAccentAttachment 查询OpenType MATH表中指定字形的顶部数学重音附着点X坐标（设计单位）
// 入参: gid 字形编号
// 返回: int16 顶部重音附着点X坐标, bool 是否存在记录
func (f *Face) MathTopAccentAttachment(gid uint16) (int16, bool) {
	if f == nil || f.math == nil {
		return 0, false
	}
	return f.math.topAccentAttachment(gid)
}

// UnderlineMetrics 返回归一化到1000-EM空间的下划线位置与粗细（可变字体已叠加MVAR增量）
// 返回: float64 1000-EM下划线位置, float64 1000-EM下划线粗细
func (f *Face) UnderlineMetrics() (pos, thick float64) {
	if f == nil {
		return -100, 50
	}
	return f.underlinePos, f.underlineThick
}

// StrikeoutMetrics 返回归一化到1000-EM空间的删除线位置与粗细（可变字体已叠加MVAR增量）
// 返回: float64 1000-EM删除线位置, float64 1000-EM删除线粗细
func (f *Face) StrikeoutMetrics() (pos, thick float64) {
	if f == nil {
		return 260, 50
	}
	return f.strikeoutPos, f.strikeoutThick
}

// PaletteCount 返回CPAL表包含的可用调色板数量
// 返回: int 调色板总数
func (f *Face) PaletteCount() int {
	if f == nil || f.color == nil {
		return 0
	}
	return f.color.paletteCount()
}

// ColorGlyphLayers 返回COLR/CPAL彩色字形在默认调色板0与当前可变轴坐标下的全部矢量图层及离屏复合指令
// 入参: gid 字形编号
// 返回: []ColorGlyphLayer 彩色矢量图层列表, bool 是否为COLR彩色字形
func (f *Face) ColorGlyphLayers(gid uint16) ([]ColorGlyphLayer, bool) {
	if f == nil || f.color == nil {
		return nil, false
	}
	return f.color.layersWithOptions(gid, 0, f.varCoords)
}

// ColorGlyphWithPalette 按指定CPAL调色板索引与当前可变轴坐标返回COLR彩色字形的全部矢量图层及离屏复合指令
// 入参: gid 字形编号, paletteIndex CPAL调色板索引（越界时回退0）
// 返回: []ColorGlyphLayer 彩色矢量图层列表, bool 是否为COLR彩色字形
func (f *Face) ColorGlyphWithPalette(gid uint16, paletteIndex int) ([]ColorGlyphLayer, bool) {
	if f == nil || f.color == nil {
		return nil, false
	}
	return f.color.layersWithOptions(gid, paletteIndex, f.varCoords)
}

// ColorGlyphWithOptions 按调色板索引与最大图层限额返回COLR彩色字形矢量图层列表（maxLayers为0默认2048，负值不限）
// 入参: gid 字形编号, paletteIndex CPAL调色板索引, maxLayers COLR v1最大展开图层数
// 返回: []ColorGlyphLayer 彩色矢量图层列表, bool 是否为COLR彩色字形
func (f *Face) ColorGlyphWithOptions(gid uint16, paletteIndex, maxLayers int) ([]ColorGlyphLayer, bool) {
	if f == nil || f.color == nil {
		return nil, false
	}
	return f.color.layersWithOptionsAndLimit(gid, paletteIndex, f.varCoords, maxLayers)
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
	return f.ColorGlyphBitmapWithMetricsContext(context.Background(), gid, ppem, 0, 0)
}

// ColorGlyphBitmapWithMetricsContext 携带取消上下文与图像探测限额返回CBDT/CBLC、sbix或SVG彩色字形载荷及真实绘制度量（sbix自动叠加hmtx.lsb/glyf.(xMin,yMin)锚点）
// 入参: ctx 取消上下文, gid 字形编号, ppem 目标像素字号, maxPixels 图像探测像素上限（0采用默认，负值不限）, maxMemoryBytes 图像探测内存上限（0采用默认，负值不限）
// 返回: []byte 位图或SVG载荷字节, string 载荷格式名, ColorGlyphMetrics 彩色字形绘制度量, bool 是否命中彩色字形
func (f *Face) ColorGlyphBitmapWithMetricsContext(ctx context.Context, gid uint16, ppem int, maxPixels, maxMemoryBytes int64) (data []byte, format string, metrics ColorGlyphMetrics, ok bool) {
	if f == nil || f.color == nil {
		return nil, "", ColorGlyphMetrics{}, false
	}
	data, format, metrics, ok = f.color.bitmapWithMetricsContext(ctx, gid, ppem, maxPixels, maxMemoryBytes)
	if !ok {
		return nil, "", ColorGlyphMetrics{}, false
	}
	if metrics.IsOriginOnly && metrics.PPEM > 0 && f.sfnt != nil && f.UnitsPerEm() > 0 {
		anchorX, anchorY := 0.0, 0.0
		if xMin, yMin, _, _, hasGlyf := f.sfnt.glyphBBox(gid); hasGlyf {
			anchorX = float64(xMin)
			anchorY = float64(yMin)
			if anchorX == 0 {
				if lsb, hasLSB := f.sfnt.lsb(gid); hasLSB && lsb != 0 {
					anchorX = lsb
				}
			}
		} else if lsb, hasLSB := f.sfnt.lsb(gid); hasLSB {
			anchorX = lsb
		}
		scale := float64(metrics.PPEM) / f.UnitsPerEm()
		metrics.OriginX += anchorX * scale
		metrics.OriginY += anchorY * scale
	}
	return data, format, metrics, true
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

// GlyphVariantID 通过OpenType cmap Format 14查询基础码点与变体选择符对应的字形编号（含默认与非默认UVS/IVS）
// 入参: r 基础Unicode码点, vs 变体选择符码点（如U+FE00..U+FE0F或U+E0100..U+E01EF）
// 返回: uint16 字形编号, bool 是否命中Format 14变体映射
func (f *Face) GlyphVariantID(r, vs rune) (uint16, bool) {
	if f == nil || f.sfnt == nil {
		return 0, false
	}
	gid, _, ok := f.sfnt.lookupRuneVariant(r, vs)
	return gid, ok
}

// HasUVS 判断字体是否包含OpenType cmap Format 14变体选择符映射子表
// 返回: bool 是否包含Format 14变体选择符表
func (f *Face) HasUVS() bool {
	return f != nil && f.sfnt != nil && f.sfnt.hasUVS()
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

// Advance 返回字形在1000单位文字空间中的水平前进宽度（可变字体自动叠加HVAR/gvar轴增量）
// 入参: gid 字形编号
// 返回: float64 1000-EM水平前进宽度
func (f *Face) Advance(gid uint16) float64 {
	if f.sfnt != nil {
		if adv, ok := f.sfnt.advance(gid); ok {
			if f.variation != nil && len(f.varCoords) > 0 {
				if f.variation.hvar == nil {
					if cached, hit := f.loadVarAdvance(gid); hit {
						return cached
					}
					adv += f.variation.advanceDelta(f.sfnt, gid, f.varCoords)
					if adv < 0 {
						adv = 0
					}
					res := adv * 1000.0 / f.UnitsPerEm()
					f.storeVarAdvance(gid, res)
					return res
				}
				adv += f.variation.advanceDelta(f.sfnt, gid, f.varCoords)
				if adv < 0 {
					adv = 0
				}
			}
			return adv * 1000.0 / f.UnitsPerEm()
		}
	}
	if f.cff != nil {
		if adv, scale, ok := f.cff.advance(gid, f.fontMatrix); ok {
			return adv * scale * 1000.0
		}
	}
	return 500
}

// Outline 返回字形在1-EM空间（Y轴向上）的矢量轮廓路径（可变字体自动应用gvar插值）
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
		path, err = f.sfnt.outlineWithVariation(gid, f.fontMatrix, f.variation, f.varCoords)
	case KindOpenTypeCFF, KindCFF:
		path, err = f.cff.outlineWithVariation(gid, f.fontMatrix, f.varCoords)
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

// IsVariable 判断当前字体面是否包含OpenType fvar可变字体设计轴
// 返回: bool 是否为可变字体
func (f *Face) IsVariable() bool {
	return f != nil && f.variation != nil && len(f.variation.axes) > 0
}

// VariationAxes 返回可变字体在fvar表中定义的全部设计轴副本
// 返回: []VariationAxis 设计轴定义切片
func (f *Face) VariationAxes() []VariationAxis {
	if !f.IsVariable() {
		return nil
	}
	out := make([]VariationAxis, len(f.variation.axes))
	copy(out, f.variation.axes)
	return out
}

// NamedInstances 返回可变字体在fvar表中定义的全部命名实例副本
// 返回: []NamedInstance 命名实例切片
func (f *Face) NamedInstances() []NamedInstance {
	if !f.IsVariable() || len(f.variation.instances) == 0 {
		return nil
	}
	out := make([]NamedInstance, len(f.variation.instances))
	for i, inst := range f.variation.instances {
		coords := make([]float64, len(inst.Coordinates))
		copy(coords, inst.Coordinates)
		inst.Coordinates = coords
		out[i] = inst
	}
	return out
}

// NormalizedCoords 返回当前字体实例的[-1,1]归一化设计轴坐标切片副本
// 返回: []float64 归一化轴坐标切片
func (f *Face) NormalizedCoords() []float64 {
	if f == nil || len(f.varCoords) == 0 {
		return nil
	}
	out := make([]float64, len(f.varCoords))
	copy(out, f.varCoords)
	return out
}

// WithVariation 按指定用户空间设计轴坐标派生共享底层表数据的并发安全可变字体实例
// 入参: axes 设计轴标签到用户空间坐标值的映射（如wght->700、wdth->75）
// 返回: *Face 派生后的可变字体实例（非可变字体或无变更时返回原实例）
func (f *Face) WithVariation(axes map[string]float64) *Face {
	if !f.IsVariable() {
		return f
	}
	if len(axes) == 0 && len(f.varCoords) == 0 {
		return f
	}
	coords, _ := f.variation.normalizeCoords(axes)
	basePtr := f.baseInfo
	if basePtr == nil {
		cp := f.Info
		basePtr = &cp
	}
	newInfo := *basePtr
	if w, ok := axes["wght"]; ok {
		if ax, has := f.variation.hasAxis("wght"); has {
			if w < ax.MinValue {
				w = ax.MinValue
			}
			if w > ax.MaxValue {
				w = ax.MaxValue
			}
			newInfo.Weight = int(math.Round(w))
			newInfo.Bold = newInfo.Weight >= 600
		}
	}
	_, hasItalAxis := f.variation.hasAxis("ital")
	_, hasSlntAxis := f.variation.hasAxis("slnt")
	if hasItalAxis || hasSlntAxis {
		it, hasIt := axes["ital"]
		sl, hasSl := axes["slnt"]
		switch {
		case hasItalAxis && hasIt && hasSlntAxis && hasSl:
			newInfo.Italic = it >= 0.5 || math.Abs(sl) >= 1.0
		case hasItalAxis && hasIt:
			newInfo.Italic = it >= 0.5
		case hasSlntAxis && hasSl:
			newInfo.Italic = math.Abs(sl) >= 1.0
		default:
			newInfo.Italic = basePtr.Italic
		}
	}
	if len(coords) == len(f.varCoords) && newInfo.Weight == f.Info.Weight && newInfo.Bold == f.Info.Bold && newInfo.Italic == f.Info.Italic {
		same := true
		for i := range coords {
			if math.Abs(coords[i]-f.varCoords[i]) > 1e-6 {
				same = false
				break
			}
		}
		if same {
			return f
		}
	}
	bm := f.baseMetrics
	if bm == nil {
		bm = &faceBaseMetrics{
			ascent:         f.ascent,
			descent:        f.descent,
			hheaAscent:     f.hheaAscent,
			hheaDescent:    f.hheaDescent,
			hheaLineGap:    f.hheaLineGap,
			winAscent:      f.winAscent,
			winDescent:     f.winDescent,
			typoAscent:     f.typoAscent,
			typoDescent:    f.typoDescent,
			typoLineGap:    f.typoLineGap,
			underlinePos:   f.underlinePos,
			underlineThick: f.underlineThick,
			strikeoutPos:   f.strikeoutPos,
			strikeoutThick: f.strikeoutThick,
		}
	}
	asc, desc := bm.ascent, bm.descent
	hAsc, hDesc, hGap := bm.hheaAscent, bm.hheaDescent, bm.hheaLineGap
	wAsc, wDesc := bm.winAscent, bm.winDescent
	tAsc, tDesc, tGap := bm.typoAscent, bm.typoDescent, bm.typoLineGap
	uPos, uThick := bm.underlinePos, bm.underlineThick
	sPos, sThick := bm.strikeoutPos, bm.strikeoutThick
	if f.variation.mvar != nil && len(coords) > 0 {
		scale := 1000.0 / f.UnitsPerEm()
		if d, ok := f.variation.metricDelta("hasc", coords); ok {
			delta := d * scale
			asc += delta
			hAsc += delta
			tAsc += delta
		}
		if d, ok := f.variation.metricDelta("hdsc", coords); ok {
			delta := d * scale
			desc += delta
			hDesc += delta
			tDesc += delta
		}
		if d, ok := f.variation.metricDelta("hlgp", coords); ok {
			delta := d * scale
			hGap += delta
			tGap += delta
		}
		if d, ok := f.variation.metricDelta("hcla", coords); ok {
			wAsc += d * scale
			if wAsc < 0 {
				wAsc = 0
			}
		}
		if d, ok := f.variation.metricDelta("hcld", coords); ok {
			wDesc += d * scale
			if wDesc < 0 {
				wDesc = 0
			}
		}
		if d, ok := f.variation.metricDelta("undo", coords); ok {
			uPos += d * scale
		}
		if d, ok := f.variation.metricDelta("unds", coords); ok {
			uThick += d * scale
		}
		if d, ok := f.variation.metricDelta("stro", coords); ok {
			sPos += d * scale
		}
		if d, ok := f.variation.metricDelta("strs", coords); ok {
			sThick += d * scale
		}
	}
	return initFaceRuntime(&Face{
		Kind:           f.Kind,
		Data:           f.Data,
		Info:           newInfo,
		faceIndex:      f.faceIndex,
		unitsPerEm:     f.unitsPerEm,
		ascent:         asc,
		descent:        desc,
		hheaAscent:     hAsc,
		hheaDescent:    hDesc,
		hheaLineGap:    hGap,
		winAscent:      wAsc,
		winDescent:     wDesc,
		typoAscent:     tAsc,
		typoDescent:    tDesc,
		typoLineGap:    tGap,
		useTypoMetrics: f.useTypoMetrics,
		underlinePos:   uPos,
		underlineThick: uThick,
		strikeoutPos:   sPos,
		strikeoutThick: sThick,
		fontMatrix:     f.fontMatrix,
		sfnt:           f.sfnt,
		cff:            f.cff,
		shaping:        f.shaping,
		color:          f.color,
		variation:      f.variation,
		math:           f.math,
		varCoords:      coords,
		baseInfo:       basePtr,
		baseMetrics:    bm,
		fileAnchor:     f.fileAnchor,
	})
}

// WithWeight 按请求的100..900字重与斜体标志自动映射wght/ital/slnt轴派生可变字体实例
// 入参: weight 目标字重(100..900，0表示回退默认字重), italic 是否请求斜体
// 返回: *Face 实例化后的可变字体面（非可变字体直接返回原实例）
func (f *Face) WithWeight(weight int, italic bool) *Face {
	if !f.IsVariable() {
		return f
	}
	axes := make(map[string]float64, 3)
	if ax, ok := f.variation.hasAxis("wght"); ok {
		if weight > 0 {
			axes["wght"] = float64(weight)
		} else {
			axes["wght"] = ax.DefaultValue
		}
	}
	if italic {
		if ax, ok := f.variation.hasAxis("ital"); ok {
			axes["ital"] = ax.MaxValue
		} else if ax, ok := f.variation.hasAxis("slnt"); ok {
			if ax.MinValue < 0 {
				if ax.MinValue < -12 {
					axes["slnt"] = -12
				} else {
					axes["slnt"] = ax.MinValue
				}
			} else if ax.MaxValue > 0 {
				axes["slnt"] = ax.MaxValue
			}
		}
	} else {
		if _, ok := f.variation.hasAxis("ital"); ok {
			axes["ital"] = 0
		}
		if _, ok := f.variation.hasAxis("slnt"); ok {
			axes["slnt"] = 0
		}
	}
	if len(axes) == 0 && len(f.varCoords) == 0 {
		return f
	}
	return f.WithVariation(axes)
}

// loadVarAdvance 从无锁分页缓存读取缺失HVAR可变字体字形的1000-EM前进宽度
// 入参: gid 字形编号
// 返回: float64 缓存的1000-EM前进宽度, bool 是否命中缓存
func (f *Face) loadVarAdvance(gid uint16) (float64, bool) {
	cache := f.varAdvCache.Load()
	if cache == nil {
		return 0, false
	}
	page := cache.pages[gid>>8].Load()
	if page == nil {
		return 0, false
	}
	bits := page.vals[gid&0xFF].Load()
	if bits == 0 {
		return 0, false
	}
	return math.Float64frombits(bits &^ (1 << 63)), true
}

// storeVarAdvance 向无锁分页缓存写入缺失HVAR可变字体字形的1000-EM前进宽度
// 入参: gid 字形编号, adv 非负1000-EM前进宽度
func (f *Face) storeVarAdvance(gid uint16, adv float64) {
	cache := f.varAdvCache.Load()
	if cache == nil {
		nc := &varAdvanceCache{}
		if f.varAdvCache.CompareAndSwap(nil, nc) {
			cache = nc
		} else {
			cache = f.varAdvCache.Load()
		}
	}
	hi := gid >> 8
	page := cache.pages[hi].Load()
	if page == nil {
		np := &varAdvancePage{}
		if cache.pages[hi].CompareAndSwap(nil, np) {
			page = np
		} else {
			page = cache.pages[hi].Load()
		}
	}
	page.vals[gid&0xFF].Store(math.Float64bits(adv) | (1 << 63))
}
