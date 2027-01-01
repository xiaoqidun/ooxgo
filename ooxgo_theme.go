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

package ooxgo

import (
	"bytes"
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"
	"sync"

	"github.com/xiaoqidun/gfxgo"
)

// DrawingML颜色来源类型枚举
const (
	dmlColorNone dmlColorKind = iota
	dmlColorSRGB
	dmlColorScRGB
	dmlColorHSL
	dmlColorScheme
	dmlColorPreset
	dmlColorSystem
)

// DrawingML颜色修饰算子类型枚举
const (
	dmlModAlpha dmlColorModKind = iota
	dmlModAlphaMod
	dmlModAlphaOff
	dmlModTint
	dmlModShade
	dmlModLum
	dmlModLumMod
	dmlModLumOff
	dmlModSat
	dmlModSatMod
	dmlModSatOff
	dmlModHue
	dmlModHueMod
	dmlModHueOff
	dmlModComp
	dmlModInv
	dmlModGray
	dmlModRed
	dmlModRedMod
	dmlModRedOff
	dmlModGreen
	dmlModGreenMod
	dmlModGreenOff
	dmlModBlue
	dmlModBlueMod
	dmlModBlueOff
	dmlModGamma
	dmlModInvGamma
)

// DrawingML标准命名色与系统默认色映射表
var (
	dmlPresetColors = map[string][3]uint8{
		"aliceblue":            {240, 248, 255},
		"antiquewhite":         {250, 235, 215},
		"aqua":                 {0, 255, 255},
		"aquamarine":           {127, 255, 212},
		"azure":                {240, 255, 255},
		"beige":                {245, 245, 220},
		"bisque":               {255, 228, 196},
		"black":                {0, 0, 0},
		"blanchedalmond":       {255, 235, 205},
		"blue":                 {0, 0, 255},
		"blueviolet":           {138, 43, 226},
		"brown":                {165, 42, 42},
		"burlywood":            {222, 184, 135},
		"cadetblue":            {95, 158, 160},
		"chartreuse":           {127, 255, 0},
		"chocolate":            {210, 105, 30},
		"coral":                {255, 127, 80},
		"cornflowerblue":       {100, 149, 237},
		"cornsilk":             {255, 248, 220},
		"crimson":              {220, 20, 60},
		"cyan":                 {0, 255, 255},
		"darkblue":             {0, 0, 139},
		"darkcyan":             {0, 139, 139},
		"darkgoldenrod":        {184, 134, 11},
		"darkgray":             {169, 169, 169},
		"darkgreen":            {0, 100, 0},
		"darkgrey":             {169, 169, 169},
		"darkkhaki":            {189, 183, 107},
		"darkmagenta":          {139, 0, 139},
		"darkolivegreen":       {85, 107, 47},
		"darkorange":           {255, 140, 0},
		"darkorchid":           {153, 50, 204},
		"darkred":              {139, 0, 0},
		"darksalmon":           {233, 150, 122},
		"darkseagreen":         {143, 188, 143},
		"darkslateblue":        {72, 61, 139},
		"darkslategray":        {47, 79, 79},
		"darkslategrey":        {47, 79, 79},
		"darkturquoise":        {0, 206, 209},
		"darkviolet":           {148, 0, 211},
		"deeppink":             {255, 20, 147},
		"deepskyblue":          {0, 191, 255},
		"dimgray":              {105, 105, 105},
		"dimgrey":              {105, 105, 105},
		"dkblue":               {0, 0, 139},
		"dkcyan":               {0, 139, 139},
		"dkgoldenrod":          {184, 134, 11},
		"dkgray":               {169, 169, 169},
		"dkgreen":              {0, 100, 0},
		"dkgrey":               {169, 169, 169},
		"dkkhaki":              {189, 183, 107},
		"dkmagenta":            {139, 0, 139},
		"dkolivegreen":         {85, 107, 47},
		"dkorange":             {255, 140, 0},
		"dkorchid":             {153, 50, 204},
		"dkred":                {139, 0, 0},
		"dksalmon":             {233, 150, 122},
		"dkseagreen":           {143, 188, 143},
		"dkslateblue":          {72, 61, 139},
		"dkslategray":          {47, 79, 79},
		"dkslategrey":          {47, 79, 79},
		"dkturquoise":          {0, 206, 209},
		"dkviolet":             {148, 0, 211},
		"dodgerblue":           {30, 144, 255},
		"firebrick":            {178, 34, 34},
		"floralwhite":          {255, 250, 240},
		"forestgreen":          {34, 139, 34},
		"fuchsia":              {255, 0, 255},
		"gainsboro":            {220, 220, 220},
		"ghostwhite":           {248, 248, 255},
		"gold":                 {255, 215, 0},
		"goldenrod":            {218, 165, 32},
		"gray":                 {128, 128, 128},
		"green":                {0, 128, 0},
		"greenyellow":          {173, 255, 47},
		"grey":                 {128, 128, 128},
		"honeydew":             {240, 255, 240},
		"hotpink":              {255, 105, 180},
		"indianred":            {205, 92, 92},
		"indigo":               {75, 0, 130},
		"ivory":                {255, 255, 240},
		"khaki":                {240, 230, 140},
		"lavender":             {230, 230, 250},
		"lavenderblush":        {255, 240, 245},
		"lawngreen":            {124, 252, 0},
		"lemonchiffon":         {255, 250, 205},
		"lightblue":            {173, 216, 230},
		"lightcoral":           {240, 128, 128},
		"lightcyan":            {224, 255, 255},
		"lightgoldenrodyellow": {250, 250, 210},
		"lightgray":            {211, 211, 211},
		"lightgreen":           {144, 238, 144},
		"lightgrey":            {211, 211, 211},
		"lightpink":            {255, 182, 193},
		"lightsalmon":          {255, 160, 122},
		"lightseagreen":        {32, 178, 170},
		"lightskyblue":         {135, 206, 250},
		"lightslategray":       {119, 136, 153},
		"lightslategrey":       {119, 136, 153},
		"lightsteelblue":       {176, 196, 222},
		"lightyellow":          {255, 255, 224},
		"lime":                 {0, 255, 0},
		"limegreen":            {50, 205, 50},
		"linen":                {250, 240, 230},
		"ltblue":               {173, 216, 230},
		"ltcoral":              {240, 128, 128},
		"ltcyan":               {224, 255, 255},
		"ltgoldenrodyellow":    {250, 250, 210},
		"ltgray":               {211, 211, 211},
		"ltgreen":              {144, 238, 144},
		"ltgrey":               {211, 211, 211},
		"ltpink":               {255, 182, 193},
		"ltsalmon":             {255, 160, 122},
		"ltseagreen":           {32, 178, 170},
		"ltskyblue":            {135, 206, 250},
		"ltslategray":          {119, 136, 153},
		"ltslategrey":          {119, 136, 153},
		"ltsteelblue":          {176, 196, 222},
		"ltyellow":             {255, 255, 224},
		"magenta":              {255, 0, 255},
		"maroon":               {128, 0, 0},
		"medaquamarine":        {102, 205, 170},
		"medblue":              {0, 0, 205},
		"mediumaquamarine":     {102, 205, 170},
		"mediumblue":           {0, 0, 205},
		"mediumorchid":         {186, 85, 211},
		"mediumpurple":         {147, 112, 219},
		"mediumseagreen":       {60, 179, 113},
		"mediumslateblue":      {123, 104, 238},
		"mediumspringgreen":    {0, 250, 154},
		"mediumturquoise":      {72, 209, 204},
		"mediumvioletred":      {199, 21, 133},
		"medorchid":            {186, 85, 211},
		"medpurple":            {147, 112, 219},
		"medseagreen":          {60, 179, 113},
		"medslateblue":         {123, 104, 238},
		"medspringgreen":       {0, 250, 154},
		"medturquoise":         {72, 209, 204},
		"medvioletred":         {199, 21, 133},
		"midnightblue":         {25, 25, 112},
		"mintcream":            {245, 255, 250},
		"mistyrose":            {255, 228, 225},
		"moccasin":             {255, 228, 181},
		"navajowhite":          {255, 222, 173},
		"navy":                 {0, 0, 128},
		"oldlace":              {253, 245, 230},
		"olive":                {128, 128, 0},
		"olivedrab":            {107, 142, 35},
		"orange":               {255, 165, 0},
		"orangered":            {255, 69, 0},
		"orchid":               {218, 112, 214},
		"palegoldenrod":        {238, 232, 170},
		"palegreen":            {152, 251, 152},
		"paleturquoise":        {175, 238, 238},
		"palevioletred":        {219, 112, 147},
		"papayawhip":           {255, 239, 213},
		"peachpuff":            {255, 218, 185},
		"peru":                 {205, 133, 63},
		"pink":                 {255, 192, 203},
		"plum":                 {221, 160, 221},
		"powderblue":           {176, 224, 230},
		"purple":               {128, 0, 128},
		"rebeccapurple":        {102, 51, 153},
		"red":                  {255, 0, 0},
		"rosybrown":            {188, 143, 143},
		"royalblue":            {65, 105, 225},
		"saddlebrown":          {139, 69, 19},
		"salmon":               {250, 128, 114},
		"sandybrown":           {244, 164, 96},
		"seagreen":             {46, 139, 87},
		"seashell":             {255, 245, 238},
		"sienna":               {160, 82, 45},
		"silver":               {192, 192, 192},
		"skyblue":              {135, 206, 235},
		"slateblue":            {106, 90, 205},
		"slategray":            {112, 128, 144},
		"slategrey":            {112, 128, 144},
		"snow":                 {255, 250, 250},
		"springgreen":          {0, 255, 127},
		"steelblue":            {70, 130, 180},
		"tan":                  {210, 180, 140},
		"teal":                 {0, 128, 128},
		"thistle":              {216, 191, 216},
		"tomato":               {255, 99, 71},
		"turquoise":            {64, 224, 208},
		"violet":               {238, 130, 238},
		"wheat":                {245, 222, 179},
		"white":                {255, 255, 255},
		"whitesmoke":           {245, 245, 245},
		"yellow":               {255, 255, 0},
		"yellowgreen":          {154, 205, 50},
	}
	dmlSystemColors = map[string][3]uint8{
		"scrollbar":               {200, 200, 200},
		"background":              {0, 0, 0},
		"activecaption":           {153, 180, 209},
		"inactivecaption":         {191, 205, 219},
		"menu":                    {240, 240, 240},
		"window":                  {255, 255, 255},
		"windowframe":             {100, 100, 100},
		"menutext":                {0, 0, 0},
		"windowtext":              {0, 0, 0},
		"captiontext":             {0, 0, 0},
		"activeborder":            {180, 180, 180},
		"inactiveborder":          {244, 247, 252},
		"appworkspace":            {171, 171, 171},
		"highlight":               {0, 120, 215},
		"highlighttext":           {255, 255, 255},
		"btnface":                 {240, 240, 240},
		"btnshadow":               {160, 160, 160},
		"graytext":                {109, 109, 109},
		"btntext":                 {0, 0, 0},
		"inactivecaptiontext":     {0, 0, 0},
		"btnhighlight":            {255, 255, 255},
		"3ddkshadow":              {105, 105, 105},
		"3dlight":                 {227, 227, 227},
		"infotext":                {0, 0, 0},
		"infobk":                  {255, 255, 225},
		"hotlight":                {0, 102, 204},
		"gradientactivecaption":   {185, 209, 234},
		"gradientinactivecaption": {215, 228, 242},
		"menuhighlight":           {51, 153, 255},
		"menubar":                 {240, 240, 240},
	}
	dmlDefaultSchemeAlias = map[string]string{
		"bg1": "lt1",
		"tx1": "dk1",
		"bg2": "lt2",
		"tx2": "dk2",
	}
	builtinDefaultTheme = defaultTheme()
)

// dmlColorKind 表示DrawingML颜色来源类型
type dmlColorKind uint8

// dmlColorModKind 表示DrawingML颜色修饰子元素类型
type dmlColorModKind uint8

// dmlColorMod 表示单个有序DrawingML颜色修饰操作
type dmlColorMod struct {
	Kind  dmlColorModKind
	Value float64
}

// dmlColorSpec 表示DrawingML完整颜色规格及修饰链
type dmlColorSpec struct {
	Kind      dmlColorKind
	RGB       gfxgo.Color
	LinearRGB [3]float64
	HSL       [3]float64
	Scheme    string
	Preset    string
	SysName   string
	LastClr   string
	HasLast   bool
	Mods      []dmlColorMod
}

// dmlFontCollection 表示主题字体的主要或次要字族集合
type dmlFontCollection struct {
	Latin         string
	EastAsia      string
	ComplexScript string
	Hans          string
	Hant          string
	Jpan          string
	Hang          string
	Scripts       map[string]string
}

// themeObjectDefault 表示主题objectDefaults中的单个对象默认样式原始XML与分解子元素
type themeObjectDefault struct {
	ShapePropsXML []byte
	BodyPropsXML  []byte
	ListStyleXML  []byte
	StyleRefXML   []byte
	RawXML        []byte
}

// themeObjectDefaults 表示主题中形状、线条与文本框的默认样式定义集合
type themeObjectDefaults struct {
	SpDef themeObjectDefault
	LnDef themeObjectDefault
	TxDef themeObjectDefault
}

// themeExtraColorScheme 表示主题extraClrSchemeLst中的扩展配色方案及颜色槽位映射
type themeExtraColorScheme struct {
	Name   string
	Colors map[string]gfxgo.Color
	ClrMap map[string]string
}

// themeEffectStyleEntry 表示主题effectStyleLst中的单个效果样式（含效果列表与三维配置）
type themeEffectStyleEntry struct {
	Effects dmlEffects
	Scene3D dmlScene3D
	Shape3D dmlShape3D
	RawXML  []byte
}

// themeFmtScheme 表示theme.xml中<a:fmtScheme>的名称、填充、线条、效果与背景填充样式列表
type themeFmtScheme struct {
	Name          string
	FillStyles    []dmlFill
	FillRawXML    [][]byte
	LineStyles    []dmlStroke
	LineRawXML    [][]byte
	EffectStyles  []dmlEffects
	EffectEntries []themeEffectStyleEntry
	BgFillStyles  []dmlFill
	BgFillRawXML  [][]byte
}

// ThemeColorTransform 表示主题颜色规格中的单个有序DrawingML颜色修饰算子
type ThemeColorTransform struct {
	Name  string
	Value float64
}

// ThemeGradientStop 表示主题格式方案渐变填充中的单个色标配置
type ThemeGradientStop struct {
	Offset          float64
	Color           gfxgo.Color
	SchemeColor     string
	HasColor        bool
	ColorTransforms []ThemeColorTransform
}

// ThemeFillStyle 表示主题格式方案fillStyleLst或bgFillStyleLst中的单个填充样式定义
type ThemeFillStyle struct {
	Kind                      string
	Color                     *gfxgo.Color
	BackgroundColor           *gfxgo.Color
	SchemeColor               string
	ColorTransforms           []ThemeColorTransform
	BackgroundSchemeColor     string
	BackgroundColorTransforms []ThemeColorTransform
	GradientAngle             float64
	GradientScaled            *bool
	PathType                  string
	GradientStops             []ThemeGradientStop
	Pattern                   string
	RotateWithShape           *bool
	RawXML                    []byte
}

// ThemeLineStyle 表示主题格式方案lnStyleLst中的单个线条描边样式定义
type ThemeLineStyle struct {
	Width      float64
	NoFill     bool
	Fill       *ThemeFillStyle
	Cap        string
	Compound   string
	Align      string
	PresetDash string
	Join       string
	MiterLimit float64
	RawXML     []byte
}

// ThemeEffectStyle 表示主题格式方案effectStyleLst中的单个视觉效果与三维样式定义
type ThemeEffectStyle struct {
	Effects *SceneEffects
	Scene3D *Drawing3DScene
	Shape3D *Drawing3DShape
	RawXML  []byte
}

// ThemeFormatScheme 表示DrawingML主题<a:fmtScheme>的公开结构化格式方案
type ThemeFormatScheme struct {
	Name                 string
	FillStyles           []ThemeFillStyle
	LineStyles           []ThemeLineStyle
	EffectStyles         []ThemeEffectStyle
	BackgroundFillStyles []ThemeFillStyle
}

// ThemeObjectDefault 表示DrawingML主题<a:objectDefaults>中的单个默认对象（形状、线条或文本框）样式定义
type ThemeObjectDefault struct {
	ShapePropsXML []byte
	BodyPropsXML  []byte
	ListStyleXML  []byte
	StyleRefXML   []byte
	RawXML        []byte
}

// ThemeObjectDefaults 表示DrawingML主题<a:objectDefaults>的公开结构化对象默认样式集合
type ThemeObjectDefaults struct {
	Shape *ThemeObjectDefault
	Line  *ThemeObjectDefault
	Text  *ThemeObjectDefault
}

// ThemeColorScheme 表示DrawingML文档主题的12槽位核心配色方案
type ThemeColorScheme struct {
	Name              string
	Dark1             gfxgo.Color
	Light1            gfxgo.Color
	Dark2             gfxgo.Color
	Light2            gfxgo.Color
	Accent1           gfxgo.Color
	Accent2           gfxgo.Color
	Accent3           gfxgo.Color
	Accent4           gfxgo.Color
	Accent5           gfxgo.Color
	Accent6           gfxgo.Color
	Hyperlink         gfxgo.Color
	FollowedHyperlink gfxgo.Color
}

// ThemeFontSpec 表示主题标题或正文的拉丁、东亚、复杂脚本及分脚本字族配置
type ThemeFontSpec struct {
	Latin         string
	EastAsia      string
	ComplexScript string
	Scripts       map[string]string
}

// ThemeFontScheme 表示DrawingML文档主题的标题与正文字体方案
type ThemeFontScheme struct {
	Name  string
	Major ThemeFontSpec
	Minor ThemeFontSpec
}

// ThemeExtraColorScheme 表示DrawingML主题<a:extraClrSchemeLst>中的单个扩展配色方案与槽位映射
type ThemeExtraColorScheme struct {
	Name     string
	Colors   ThemeColorScheme
	ColorMap map[string]string
}

// ThemeVariant 表示PPTX主题变体清单中的单个主题变体定义与关联主题模型
type ThemeVariant struct {
	Name   string
	ID     string
	Width  float64
	Height float64
	Theme  *Theme
	RawXML []byte
}

// Theme 表示供DOCX/XLSX/PPTX共享复用的DrawingML文档主题模型
type Theme struct {
	Name              string
	Colors            ThemeColorScheme
	Fonts             ThemeFontScheme
	FormatScheme      *ThemeFormatScheme
	ObjectDefaults    *ThemeObjectDefaults
	ExtraColorSchemes []ThemeExtraColorScheme
	RawXML            []byte
}

// themeClrMapCache 保存单个themeData实例的并发安全颜色映射重映射缓存
type themeClrMapCache struct {
	owner   *themeData
	mu      sync.RWMutex
	entries map[[12]string]*themeData
}

// themeData 表示ECMA-376 DrawingML文档主题配色、字体方案、格式方案、对象默认样式与扩展配色集合
type themeData struct {
	Name              string
	ColorSchemeName   string
	FontSchemeName    string
	Colors            map[string]gfxgo.Color
	MajorFont         dmlFontCollection
	MinorFont         dmlFontCollection
	FmtScheme         themeFmtScheme
	ObjectDefaults    themeObjectDefaults
	ExtraColorSchemes []themeExtraColorScheme
	RawXML            []byte
	clrMapCache       *themeClrMapCache
}

// DefaultTheme 返回内置默认Office文档主题模型副本
// 返回: *Theme 默认主题模型
func DefaultTheme() *Theme {
	return publicThemeFromData(defaultTheme())
}

// ParseThemeXML 解析DrawingML theme*.xml字节为统一公开Theme模型并保留RawXML以支持保真回写
// 入参: data theme*.xml原始字节切片
// 返回: *Theme 解析后的主题模型, error 解析或格式错误
func ParseThemeXML(data []byte) (*Theme, error) {
	return parseThemeXMLWithOpts(data)
}

// parseThemeXMLWithOpts 按可选MCE配置解析DrawingML theme*.xml字节为统一公开Theme模型
// 入参: data theme*.xml原始字节切片, opts 可选MCE配置项
// 返回: *Theme 解析后的主题模型, error 解析或格式错误
func parseThemeXMLWithOpts(data []byte, opts ...mceOption) (*Theme, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty theme xml", ErrUnsupportedFormat)
	}
	cfg := newMCEConfig(opts...)
	scanDepth := 0
	if cfg.maxDepth == 0 {
		scanDepth = -1
	} else if cfg.maxDepth != mceDefaultMaxDepth {
		scanDepth = cfg.maxDepth
	}
	processed, merr := preprocessMCEXML(data, opts...)
	if merr != nil {
		return nil, merr
	}
	sc := newXMLScannerWithDepth(processed, scanDepth)
	hasTheme := false
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("theme") {
			hasTheme = true
			break
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	if !hasTheme {
		return nil, fmt.Errorf("%w: missing theme root element", ErrUnsupportedFormat)
	}
	td, err := parseThemeStrictPreprocessedWithDepth(processed, data, scanDepth)
	if err != nil {
		return nil, err
	}
	return publicThemeFromData(td), nil
}

// isZeroThemeColor 判断颜色是否为未初始化的零值透明黑
// 入参: c 待判定颜色
// 返回: bool 是否为零值颜色
func isZeroThemeColor(c gfxgo.Color) bool {
	return c.R == 0 && c.G == 0 && c.B == 0 && c.A == 0
}

// themeFontCollectionFromSpec 将公开ThemeFontSpec转换为内部dmlFontCollection
// 入参: spec 公开字体规格
// 返回: dmlFontCollection 内部字体集合
func themeFontCollectionFromSpec(spec ThemeFontSpec) dmlFontCollection {
	fc := dmlFontCollection{
		Latin:         spec.Latin,
		EastAsia:      spec.EastAsia,
		ComplexScript: spec.ComplexScript,
		Scripts:       make(map[string]string, len(spec.Scripts)),
	}
	for k, v := range spec.Scripts {
		if k == "" || v == "" {
			continue
		}
		fc.Scripts[k] = v
		switch k {
		case "Hans":
			fc.Hans = v
		case "Hant":
			fc.Hant = v
		case "Jpan":
			fc.Jpan = v
		case "Hang":
			fc.Hang = v
		}
	}
	return fc
}

// themeFontSpecFromCollection 将内部dmlFontCollection深拷贝转换为公开ThemeFontSpec
// 入参: fc 内部字体集合
// 返回: ThemeFontSpec 公开字体规格
func themeFontSpecFromCollection(fc dmlFontCollection) ThemeFontSpec {
	spec := ThemeFontSpec{
		Latin:         fc.Latin,
		EastAsia:      fc.EastAsia,
		ComplexScript: fc.ComplexScript,
	}
	if len(fc.Scripts) > 0 || fc.Hans != "" || fc.Hant != "" || fc.Jpan != "" || fc.Hang != "" {
		scripts := make(map[string]string, len(fc.Scripts)+4)
		for k, v := range fc.Scripts {
			if k != "" && v != "" {
				scripts[k] = v
			}
		}
		if fc.Hans != "" && scripts["Hans"] == "" {
			scripts["Hans"] = fc.Hans
		}
		if fc.Hant != "" && scripts["Hant"] == "" {
			scripts["Hant"] = fc.Hant
		}
		if fc.Jpan != "" && scripts["Jpan"] == "" {
			scripts["Jpan"] = fc.Jpan
		}
		if fc.Hang != "" && scripts["Hang"] == "" {
			scripts["Hang"] = fc.Hang
		}
		if len(scripts) > 0 {
			spec.Scripts = scripts
		}
	}
	return spec
}

// themeDataCloneShallowColors 复制主题颜色与格式方案快照供差异比较使用
// 入参: src 源主题数据指针
// 返回: *themeData 颜色与格式方案独立快照
func themeDataCloneShallowColors(src *themeData) *themeData {
	if src == nil {
		return nil
	}
	cp := *src
	cp.clrMapCache = nil
	cp.Colors = make(map[string]gfxgo.Color, len(src.Colors))
	for k, v := range src.Colors {
		cp.Colors[k] = v
	}
	cp.FmtScheme.FillStyles = append([]dmlFill(nil), src.FmtScheme.FillStyles...)
	cp.FmtScheme.LineStyles = append([]dmlStroke(nil), src.FmtScheme.LineStyles...)
	cp.FmtScheme.BgFillStyles = append([]dmlFill(nil), src.FmtScheme.BgFillStyles...)
	return &cp
}

// themeDataFromPublicChecked 将公开Theme模型转换为包内*themeData并向上传播RawXML的MCE校验或深度超限错误
// 入参: t 公开Theme模型指针（nil时返回默认Office主题）
// 返回: *themeData 包内主题数据, error MCE校验或超限错误
func themeDataFromPublicChecked(t *Theme) (*themeData, error) {
	if t == nil {
		return defaultTheme(), nil
	}
	var origTD *themeData
	var td *themeData
	if len(t.RawXML) > 0 {
		parsed, err := parseThemeStrict(t.RawXML)
		if err != nil {
			return nil, err
		}
		origTD = themeDataCloneShallowColors(parsed)
		td = parsed
	} else {
		td = defaultTheme()
	}
	if t.Name != "" {
		td.Name = t.Name
	}
	if t.Colors.Name != "" {
		td.ColorSchemeName = t.Colors.Name
	}
	if t.Fonts.Name != "" {
		td.FontSchemeName = t.Fonts.Name
	}
	if td.Colors == nil {
		td.Colors = make(map[string]gfxgo.Color, 12)
	}
	setSlot := func(slot string, c gfxgo.Color) {
		if !isZeroThemeColor(c) {
			td.Colors[slot] = c
		}
	}
	setSlot("dk1", t.Colors.Dark1)
	setSlot("lt1", t.Colors.Light1)
	setSlot("dk2", t.Colors.Dark2)
	setSlot("lt2", t.Colors.Light2)
	setSlot("accent1", t.Colors.Accent1)
	setSlot("accent2", t.Colors.Accent2)
	setSlot("accent3", t.Colors.Accent3)
	setSlot("accent4", t.Colors.Accent4)
	setSlot("accent5", t.Colors.Accent5)
	setSlot("accent6", t.Colors.Accent6)
	setSlot("hlink", t.Colors.Hyperlink)
	setSlot("folHlink", t.Colors.FollowedHyperlink)
	if t.Fonts.Major.Latin != "" || t.Fonts.Major.EastAsia != "" || t.Fonts.Major.ComplexScript != "" || len(t.Fonts.Major.Scripts) > 0 {
		td.MajorFont = themeFontCollectionFromSpec(t.Fonts.Major)
	}
	if t.Fonts.Minor.Latin != "" || t.Fonts.Minor.EastAsia != "" || t.Fonts.Minor.ComplexScript != "" || len(t.Fonts.Minor.Scripts) > 0 {
		td.MinorFont = themeFontCollectionFromSpec(t.Fonts.Minor)
	}
	if t.FormatScheme != nil {
		if len(t.RawXML) == 0 || !themeFormatSchemeEqual(t.FormatScheme, publicThemeFormatSchemeFromInternal(td.FmtScheme, td)) {
			td.FmtScheme = themeFmtSchemeFromPublicWithThemes(t.FormatScheme, td, origTD)
		}
	}
	if t.ObjectDefaults != nil {
		td.ObjectDefaults = themeObjectDefaultsFromPublic(t.ObjectDefaults)
	}
	if len(t.ExtraColorSchemes) > 0 {
		td.ExtraColorSchemes = themeExtraColorSchemesFromPublic(t.ExtraColorSchemes)
	} else if t.ExtraColorSchemes != nil {
		td.ExtraColorSchemes = nil
	}
	return td, nil
}

// themeDataFromPublic 将公开Theme模型转换为包内渲染引擎使用的*themeData结构（RawXML MCE校验失败时丢弃非法RawXML并回退公开字段）
// 入参: t 公开Theme模型指针（nil时返回默认Office主题）
// 返回: *themeData 包内主题数据
func themeDataFromPublic(t *Theme) *themeData {
	td, err := themeDataFromPublicChecked(t)
	if err == nil {
		return td
	}
	cp := *t
	cp.RawXML = nil
	fallback, _ := themeDataFromPublicChecked(&cp)
	return fallback
}

// publicThemeFromData 将包内*themeData结构深拷贝转换为公开Theme模型
// 入参: td 包内主题数据指针（nil时返回默认Office主题）
// 返回: *Theme 公开主题模型
func publicThemeFromData(td *themeData) *Theme {
	src := td
	if src == nil {
		src = defaultTheme()
	}
	def := builtinDefaultTheme
	pickColor := func(slot string) gfxgo.Color {
		if c, ok := src.Colors[slot]; ok {
			return c
		}
		return def.Colors[slot]
	}
	name := src.Name
	if name == "" {
		name = "Office"
	}
	clrName := src.ColorSchemeName
	if clrName == "" {
		clrName = name
	}
	fontName := src.FontSchemeName
	if fontName == "" {
		fontName = name
	}
	return &Theme{
		Name: name,
		Colors: ThemeColorScheme{
			Name:              clrName,
			Dark1:             pickColor("dk1"),
			Light1:            pickColor("lt1"),
			Dark2:             pickColor("dk2"),
			Light2:            pickColor("lt2"),
			Accent1:           pickColor("accent1"),
			Accent2:           pickColor("accent2"),
			Accent3:           pickColor("accent3"),
			Accent4:           pickColor("accent4"),
			Accent5:           pickColor("accent5"),
			Accent6:           pickColor("accent6"),
			Hyperlink:         pickColor("hlink"),
			FollowedHyperlink: pickColor("folHlink"),
		},
		Fonts: ThemeFontScheme{
			Name:  fontName,
			Major: themeFontSpecFromCollection(src.MajorFont),
			Minor: themeFontSpecFromCollection(src.MinorFont),
		},
		FormatScheme:      publicThemeFormatSchemeFromInternal(src.FmtScheme, src),
		ObjectDefaults:    publicThemeObjectDefaultsFromInternal(src.ObjectDefaults),
		ExtraColorSchemes: publicThemeExtraColorSchemesFromInternal(src.ExtraColorSchemes),
		RawXML:            bytes.Clone(src.RawXML),
	}
}

// publicThemeExtraColorSchemesFromInternal 将内部扩展配色方案切片转换为公开切片
// 入参: list 内部扩展配色方案切片
// 返回: []ThemeExtraColorScheme 公开扩展配色方案切片
func publicThemeExtraColorSchemesFromInternal(list []themeExtraColorScheme) []ThemeExtraColorScheme {
	if len(list) == 0 {
		return nil
	}
	def := builtinDefaultTheme
	out := make([]ThemeExtraColorScheme, len(list))
	for i, es := range list {
		pick := func(slot string) gfxgo.Color {
			if c, ok := es.Colors[slot]; ok {
				return c
			}
			return def.Colors[slot]
		}
		var cm map[string]string
		if len(es.ClrMap) > 0 {
			cm = make(map[string]string, len(es.ClrMap))
			for k, v := range es.ClrMap {
				cm[k] = v
			}
		}
		out[i] = ThemeExtraColorScheme{
			Name: es.Name,
			Colors: ThemeColorScheme{
				Name:              es.Name,
				Dark1:             pick("dk1"),
				Light1:            pick("lt1"),
				Dark2:             pick("dk2"),
				Light2:            pick("lt2"),
				Accent1:           pick("accent1"),
				Accent2:           pick("accent2"),
				Accent3:           pick("accent3"),
				Accent4:           pick("accent4"),
				Accent5:           pick("accent5"),
				Accent6:           pick("accent6"),
				Hyperlink:         pick("hlink"),
				FollowedHyperlink: pick("folHlink"),
			},
			ColorMap: cm,
		}
	}
	return out
}

// themeExtraColorSchemesFromPublic 将公开扩展配色方案切片转换为内部表示
// 入参: list 公开扩展配色方案切片
// 返回: []themeExtraColorScheme 内部扩展配色方案切片
func themeExtraColorSchemesFromPublic(list []ThemeExtraColorScheme) []themeExtraColorScheme {
	if len(list) == 0 {
		return nil
	}
	out := make([]themeExtraColorScheme, len(list))
	for i, es := range list {
		name := es.Name
		if name == "" {
			name = es.Colors.Name
		}
		colors := make(map[string]gfxgo.Color, 12)
		setSlot := func(slot string, c gfxgo.Color) {
			if !isZeroThemeColor(c) {
				colors[slot] = c
			}
		}
		setSlot("dk1", es.Colors.Dark1)
		setSlot("lt1", es.Colors.Light1)
		setSlot("dk2", es.Colors.Dark2)
		setSlot("lt2", es.Colors.Light2)
		setSlot("accent1", es.Colors.Accent1)
		setSlot("accent2", es.Colors.Accent2)
		setSlot("accent3", es.Colors.Accent3)
		setSlot("accent4", es.Colors.Accent4)
		setSlot("accent5", es.Colors.Accent5)
		setSlot("accent6", es.Colors.Accent6)
		setSlot("hlink", es.Colors.Hyperlink)
		setSlot("folHlink", es.Colors.FollowedHyperlink)
		var cm map[string]string
		if len(es.ColorMap) > 0 {
			cm = make(map[string]string, len(es.ColorMap))
			for k, v := range es.ColorMap {
				cm[k] = v
			}
		}
		out[i] = themeExtraColorScheme{
			Name:   name,
			Colors: colors,
			ClrMap: cm,
		}
	}
	return out
}

// themeExtraColorSchemesEqual 判断两组公开扩展配色方案是否语义相等
// 入参: a/b 待比较的扩展配色方案切片
// 返回: bool 是否完全等价
func themeExtraColorSchemesEqual(a, b []ThemeExtraColorScheme) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i].Name != b[i].Name || a[i].Colors != b[i].Colors || len(a[i].ColorMap) != len(b[i].ColorMap) {
			return false
		}
		for k, v := range a[i].ColorMap {
			if b[i].ColorMap[k] != v {
				return false
			}
		}
	}
	return true
}

// themeColorTransformsFromDML 将内部DrawingML颜色修饰链转换为公开ThemeColorTransform切片
// 入参: mods 内部颜色修饰切片
// 返回: []ThemeColorTransform 公开颜色修饰切片
func themeColorTransformsFromDML(mods []dmlColorMod) []ThemeColorTransform {
	if len(mods) == 0 {
		return nil
	}
	out := make([]ThemeColorTransform, 0, len(mods))
	for _, m := range mods {
		var name string
		switch m.Kind {
		case dmlModAlpha:
			name = "alpha"
		case dmlModAlphaMod:
			name = "alphaMod"
		case dmlModAlphaOff:
			name = "alphaOff"
		case dmlModTint:
			name = "tint"
		case dmlModShade:
			name = "shade"
		case dmlModLum:
			name = "lum"
		case dmlModLumMod:
			name = "lumMod"
		case dmlModLumOff:
			name = "lumOff"
		case dmlModSat:
			name = "sat"
		case dmlModSatMod:
			name = "satMod"
		case dmlModSatOff:
			name = "satOff"
		case dmlModHue:
			name = "hue"
		case dmlModHueMod:
			name = "hueMod"
		case dmlModHueOff:
			name = "hueOff"
		case dmlModComp:
			name = "comp"
		case dmlModInv:
			name = "inv"
		case dmlModGray:
			name = "gray"
		case dmlModRed:
			name = "red"
		case dmlModRedMod:
			name = "redMod"
		case dmlModRedOff:
			name = "redOff"
		case dmlModGreen:
			name = "green"
		case dmlModGreenMod:
			name = "greenMod"
		case dmlModGreenOff:
			name = "greenOff"
		case dmlModBlue:
			name = "blue"
		case dmlModBlueMod:
			name = "blueMod"
		case dmlModBlueOff:
			name = "blueOff"
		case dmlModGamma:
			name = "gamma"
		case dmlModInvGamma:
			name = "invGamma"
		}
		if name != "" {
			out = append(out, ThemeColorTransform{Name: name, Value: m.Value})
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// dmlColorModsFromTheme 将公开ThemeColorTransform切片转换为内部dmlColorMod切片
// 入参: mods 公开颜色修饰切片
// 返回: []dmlColorMod 内部颜色修饰切片
func dmlColorModsFromTheme(mods []ThemeColorTransform) []dmlColorMod {
	if len(mods) == 0 {
		return nil
	}
	out := make([]dmlColorMod, 0, len(mods))
	for _, m := range mods {
		switch m.Name {
		case "alpha":
			out = append(out, dmlColorMod{Kind: dmlModAlpha, Value: m.Value})
		case "alphaMod":
			out = append(out, dmlColorMod{Kind: dmlModAlphaMod, Value: m.Value})
		case "alphaOff":
			out = append(out, dmlColorMod{Kind: dmlModAlphaOff, Value: m.Value})
		case "tint":
			out = append(out, dmlColorMod{Kind: dmlModTint, Value: m.Value})
		case "shade":
			out = append(out, dmlColorMod{Kind: dmlModShade, Value: m.Value})
		case "lum":
			out = append(out, dmlColorMod{Kind: dmlModLum, Value: m.Value})
		case "lumMod":
			out = append(out, dmlColorMod{Kind: dmlModLumMod, Value: m.Value})
		case "lumOff":
			out = append(out, dmlColorMod{Kind: dmlModLumOff, Value: m.Value})
		case "sat":
			out = append(out, dmlColorMod{Kind: dmlModSat, Value: m.Value})
		case "satMod":
			out = append(out, dmlColorMod{Kind: dmlModSatMod, Value: m.Value})
		case "satOff":
			out = append(out, dmlColorMod{Kind: dmlModSatOff, Value: m.Value})
		case "hue":
			out = append(out, dmlColorMod{Kind: dmlModHue, Value: m.Value})
		case "hueMod":
			out = append(out, dmlColorMod{Kind: dmlModHueMod, Value: m.Value})
		case "hueOff":
			out = append(out, dmlColorMod{Kind: dmlModHueOff, Value: m.Value})
		case "comp":
			out = append(out, dmlColorMod{Kind: dmlModComp})
		case "inv":
			out = append(out, dmlColorMod{Kind: dmlModInv})
		case "gray":
			out = append(out, dmlColorMod{Kind: dmlModGray})
		case "red":
			out = append(out, dmlColorMod{Kind: dmlModRed, Value: m.Value})
		case "redMod":
			out = append(out, dmlColorMod{Kind: dmlModRedMod, Value: m.Value})
		case "redOff":
			out = append(out, dmlColorMod{Kind: dmlModRedOff, Value: m.Value})
		case "green":
			out = append(out, dmlColorMod{Kind: dmlModGreen, Value: m.Value})
		case "greenMod":
			out = append(out, dmlColorMod{Kind: dmlModGreenMod, Value: m.Value})
		case "greenOff":
			out = append(out, dmlColorMod{Kind: dmlModGreenOff, Value: m.Value})
		case "blue":
			out = append(out, dmlColorMod{Kind: dmlModBlue, Value: m.Value})
		case "blueMod":
			out = append(out, dmlColorMod{Kind: dmlModBlueMod, Value: m.Value})
		case "blueOff":
			out = append(out, dmlColorMod{Kind: dmlModBlueOff, Value: m.Value})
		case "gamma":
			out = append(out, dmlColorMod{Kind: dmlModGamma})
		case "invGamma":
			out = append(out, dmlColorMod{Kind: dmlModInvGamma})
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// themeSafeScaledInt64 将有限浮点数按倍率缩放并四舍五入为安全int64，非有限值返回false
// 入参: v 原始浮点数值, scale 缩放倍率
// 返回: int64 缩放后的安全整数, bool 是否为有效有限数值
func themeSafeScaledInt64(v, scale float64) (int64, bool) {
	if !isFiniteFloat(v) || !isFiniteFloat(scale) {
		return 0, false
	}
	scaled := math.Round(v * scale)
	if !isFiniteFloat(scaled) {
		return 0, false
	}
	const maxSafeInt64F = 9223372036854774784.0
	if scaled >= maxSafeInt64F {
		return math.MaxInt64, true
	}
	if scaled <= -maxSafeInt64F {
		return math.MinInt64 + 1, true
	}
	return int64(scaled), true
}

// themeHasAlphaTransform 判断公开颜色修饰切片是否已包含显式透明度修饰算子
// 入参: mods 公开颜色修饰切片
// 返回: bool 是否已包含alpha/alphaMod/alphaOff修饰
func themeHasAlphaTransform(mods []ThemeColorTransform) bool {
	for _, m := range mods {
		if m.Name == "alpha" || m.Name == "alphaMod" || m.Name == "alphaOff" {
			return true
		}
	}
	return false
}

// dmlHasAlphaMod 判断内部DrawingML颜色修饰切片是否已包含显式透明度修饰算子
// 入参: mods 内部颜色修饰切片
// 返回: bool 是否已包含alpha类修饰
func dmlHasAlphaMod(mods []dmlColorMod) bool {
	for _, m := range mods {
		if m.Kind == dmlModAlpha || m.Kind == dmlModAlphaMod || m.Kind == dmlModAlphaOff {
			return true
		}
	}
	return false
}

// themeColorPtrEqual 比较两个可选gfxgo.Color指针是否值等价
// 入参: a 首个颜色指针, b 第二个颜色指针
// 返回: bool 两者是否等价
func themeColorPtrEqual(a, b *gfxgo.Color) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return *a == *b
}

// themeBoolPtrEqual 比较两个可选布尔指针是否值等价
// 入参: a 首个布尔指针, b 第二个布尔指针
// 返回: bool 两者是否等价
func themeBoolPtrEqual(a, b *bool) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return *a == *b
}

// themeColorTransformsEqual 比较两个公开颜色修饰链切片是否等价
// 入参: a 首个颜色修饰切片, b 第二个颜色修饰切片
// 返回: bool 两者是否等价
func themeColorTransformsEqual(a, b []ThemeColorTransform) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}

// themeFillStyleEqual 比较两个公开ThemeFillStyle的结构化字段是否等价（忽略RawXML本身与schemeClr派生预览色）
// 入参: a 首个主题填充样式, b 第二个主题填充样式
// 返回: bool 两者结构化配置是否等价
func themeFillStyleEqual(a, b ThemeFillStyle) bool {
	if a.Kind != b.Kind || a.SchemeColor != b.SchemeColor || a.BackgroundSchemeColor != b.BackgroundSchemeColor || a.GradientAngle != b.GradientAngle || a.PathType != b.PathType || a.Pattern != b.Pattern {
		return false
	}
	if !themeBoolPtrEqual(a.GradientScaled, b.GradientScaled) || !themeBoolPtrEqual(a.RotateWithShape, b.RotateWithShape) {
		return false
	}
	if !themeColorTransformsEqual(a.ColorTransforms, b.ColorTransforms) || !themeColorTransformsEqual(a.BackgroundColorTransforms, b.BackgroundColorTransforms) {
		return false
	}
	if a.SchemeColor == "" && !themeColorPtrEqual(a.Color, b.Color) {
		return false
	}
	if a.BackgroundSchemeColor == "" && !themeColorPtrEqual(a.BackgroundColor, b.BackgroundColor) {
		return false
	}
	if len(a.GradientStops) != len(b.GradientStops) {
		return false
	}
	for i := range a.GradientStops {
		sa, sb := a.GradientStops[i], b.GradientStops[i]
		if sa.Offset != sb.Offset || sa.SchemeColor != sb.SchemeColor || !themeColorTransformsEqual(sa.ColorTransforms, sb.ColorTransforms) {
			return false
		}
		if sa.SchemeColor == "" && (sa.HasColor != sb.HasColor || sa.Color != sb.Color) {
			return false
		}
	}
	return true
}

// themeLineStyleEqual 比较两个公开ThemeLineStyle的结构化字段是否等价
// 入参: a 首个主题线条样式, b 第二个主题线条样式
// 返回: bool 两者结构化配置是否等价
func themeLineStyleEqual(a, b ThemeLineStyle) bool {
	if a.Width != b.Width || a.NoFill != b.NoFill || a.Cap != b.Cap || a.Compound != b.Compound || a.Align != b.Align || a.PresetDash != b.PresetDash || a.Join != b.Join || a.MiterLimit != b.MiterLimit {
		return false
	}
	if (a.Fill == nil) != (b.Fill == nil) {
		return false
	}
	if a.Fill != nil && !themeFillStyleEqual(*a.Fill, *b.Fill) {
		return false
	}
	return true
}

// themeSceneEffectPtrEqual 比较两个可选SceneEffect指针是否值等价
// 入参: a 首个视觉效果指针, b 第二个视觉效果指针
// 返回: bool 两者是否等价
func themeSceneEffectPtrEqual(a, b *SceneEffect) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.Blur == b.Blur && a.Distance == b.Distance && a.Direction == b.Direction && a.Radius == b.Radius && a.Color == b.Color && a.ScaleX == b.ScaleX && a.ScaleY == b.ScaleY && a.SkewX == b.SkewX && a.SkewY == b.SkewY && a.Align == b.Align && a.Preset == b.Preset && a.StartAlpha == b.StartAlpha && a.EndAlpha == b.EndAlpha && a.StartPosition == b.StartPosition && a.EndPosition == b.EndPosition && a.HasEndPosition == b.HasEndPosition && a.FadeDirection == b.FadeDirection && themeBoolPtrEqual(a.RotateWithShape, b.RotateWithShape) && themeBoolPtrEqual(a.Grow, b.Grow)
}

// themeSceneEffectsEqual 比较两个可选SceneEffects指针是否值等价
// 入参: a 首个效果集合指针, b 第二个效果集合指针
// 返回: bool 两者是否等价
func themeSceneEffectsEqual(a, b *SceneEffects) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return themeSceneEffectPtrEqual(a.OuterShadow, b.OuterShadow) && themeSceneEffectPtrEqual(a.InnerShadow, b.InnerShadow) && themeSceneEffectPtrEqual(a.Glow, b.Glow) && themeSceneEffectPtrEqual(a.SoftEdge, b.SoftEdge) && themeSceneEffectPtrEqual(a.Reflection, b.Reflection) && themeSceneEffectPtrEqual(a.Blur, b.Blur)
}

// themeDrawing3DSceneEqual 比较两个可选Drawing3DScene指针是否值等价
// 入参: a 首个三维场景指针, b 第二个三维场景指针
// 返回: bool 两者是否等价
func themeDrawing3DSceneEqual(a, b *Drawing3DScene) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if (a.Backdrop == nil) != (b.Backdrop == nil) {
		return false
	}
	if a.Backdrop != nil && *a.Backdrop != *b.Backdrop {
		return false
	}
	return a.Camera == b.Camera && a.LightRig == b.LightRig && a.LightDirection == b.LightDirection && a.LightLon == b.LightLon && a.LightLat == b.LightLat && a.LightRev == b.LightRev && a.Lon == b.Lon && a.Lat == b.Lat && a.Rev == b.Rev && a.FOV == b.FOV && a.Zoom == b.Zoom
}

// themeDrawing3DShapeEqual 比较两个可选Drawing3DShape指针是否值等价
// 入参: a 首个三维形状指针, b 第二个三维形状指针
// 返回: bool 两者是否等价
func themeDrawing3DShapeEqual(a, b *Drawing3DShape) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.Z == b.Z && a.Material == b.Material && a.ExtrusionHeight == b.ExtrusionHeight && themeColorPtrEqual(a.ExtrusionColor, b.ExtrusionColor) && a.ContourWidth == b.ContourWidth && themeColorPtrEqual(a.ContourColor, b.ContourColor) && a.BevelTopPreset == b.BevelTopPreset && a.BevelTopWidth == b.BevelTopWidth && a.BevelTopHeight == b.BevelTopHeight && a.BevelBottomPreset == b.BevelBottomPreset && a.BevelBottomWidth == b.BevelBottomWidth && a.BevelBottomHeight == b.BevelBottomHeight
}

// themeEffectStyleEqual 比较两个公开ThemeEffectStyle的结构化字段是否等价
// 入参: a 首个效果样式, b 第二个效果样式
// 返回: bool 两者结构化配置是否等价
func themeEffectStyleEqual(a, b ThemeEffectStyle) bool {
	return themeSceneEffectsEqual(a.Effects, b.Effects) && themeDrawing3DSceneEqual(a.Scene3D, b.Scene3D) && themeDrawing3DShapeEqual(a.Shape3D, b.Shape3D)
}

// themeFormatSchemeEqual 比较两个公开ThemeFormatScheme的全部结构化样式是否等价
// 入参: a 首个主题格式方案指针, b 第二个主题格式方案指针
// 返回: bool 两者是否等价
func themeFormatSchemeEqual(a, b *ThemeFormatScheme) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if a.Name != b.Name || len(a.FillStyles) != len(b.FillStyles) || len(a.LineStyles) != len(b.LineStyles) || len(a.EffectStyles) != len(b.EffectStyles) || len(a.BackgroundFillStyles) != len(b.BackgroundFillStyles) {
		return false
	}
	for i := range a.FillStyles {
		if !themeFillStyleEqual(a.FillStyles[i], b.FillStyles[i]) {
			return false
		}
	}
	for i := range a.LineStyles {
		if !themeLineStyleEqual(a.LineStyles[i], b.LineStyles[i]) {
			return false
		}
	}
	for i := range a.EffectStyles {
		if !themeEffectStyleEqual(a.EffectStyles[i], b.EffectStyles[i]) {
			return false
		}
	}
	for i := range a.BackgroundFillStyles {
		if !themeFillStyleEqual(a.BackgroundFillStyles[i], b.BackgroundFillStyles[i]) {
			return false
		}
	}
	return true
}

// parseThemeFillStyleRaw 从单个DrawingML填充XML片段扫描内部dmlFill并转公开ThemeFillStyle
// 入参: raw 原始DrawingML填充XML片段
// 返回: dmlFill 内部填充样式, ThemeFillStyle 公开填充样式, bool 是否成功扫描
func parseThemeFillStyleRaw(raw []byte) (dmlFill, ThemeFillStyle, bool) {
	if len(raw) == 0 {
		return dmlFill{}, ThemeFillStyle{}, false
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && isDMLFillTag(sc.local) {
			f := scanDMLFill(sc)
			return f, publicThemeFillFromDML(f, raw, nil), true
		}
	}
	return dmlFill{}, ThemeFillStyle{}, false
}

// parseThemeLineStyleRaw 从单个DrawingML <ln> XML片段扫描内部dmlStroke并转公开ThemeLineStyle
// 入参: raw 原始DrawingML线条XML片段
// 返回: dmlStroke 内部描边样式, ThemeLineStyle 公开线条样式, bool 是否成功扫描
func parseThemeLineStyleRaw(raw []byte) (dmlStroke, ThemeLineStyle, bool) {
	if len(raw) == 0 {
		return dmlStroke{}, ThemeLineStyle{}, false
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("ln") {
			st := scanDMLStroke(sc)
			return st, publicThemeLineFromDML(st, raw, nil), true
		}
	}
	return dmlStroke{}, ThemeLineStyle{}, false
}

// scanThemeEffectStyleEntryRaw 从单个DrawingML <effectStyle> XML片段扫描内部效果样式条目
// 入参: raw 原始DrawingML效果样式XML片段
// 返回: themeEffectStyleEntry 内部效果样式条目, bool 是否成功扫描
func scanThemeEffectStyleEntryRaw(raw []byte) (themeEffectStyleEntry, bool) {
	if len(raw) == 0 {
		return themeEffectStyleEntry{}, false
	}
	entry := themeEffectStyleEntry{RawXML: bytes.Clone(raw)}
	sc := newXMLScanner(raw)
	found := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.depth == 1 && sc.isLocal("effectStyle") {
			found = true
			continue
		}
		if sc.depth != 2 {
			continue
		}
		switch string(sc.local) {
		case "effectLst", "effectDag":
			entry.Effects = dmlScanEffects(sc)
		case "scene3d":
			entry.Scene3D = scanDMLScene3D(sc)
		case "sp3d":
			entry.Shape3D = scanDMLShape3D(sc)
		}
	}
	if !found {
		return themeEffectStyleEntry{}, false
	}
	return entry, true
}

// publicThemeEffectStyleFromEntry 使用指定主题将内部效果样式条目投影为公开ThemeEffectStyle
// 入参: entry 内部效果样式条目, td 求值主题数据(可为nil)
// 返回: ThemeEffectStyle 公开效果样式
func publicThemeEffectStyleFromEntry(entry themeEffectStyleEntry, td *themeData) ThemeEffectStyle {
	return ThemeEffectStyle{
		Effects: dmlEffectsToSceneEffects(entry.Effects, td, nil, nil),
		Scene3D: dmlScene3DToPublic(entry.Scene3D),
		Shape3D: dmlShape3DToPublic(entry.Shape3D, td, nil),
		RawXML:  bytes.Clone(entry.RawXML),
	}
}

// matchThemeEffectStyleRaw 在给定候选主题下检测ThemeEffectStyle相对RawXML是否未被修改以保真phClr与schemeClr动态绑定
// 入参: es 公开效果样式, themes 候选求值主题列表
// 返回: themeEffectStyleEntry 原始解析条目, bool 是否与RawXML等价未修改
func matchThemeEffectStyleRaw(es ThemeEffectStyle, themes ...*themeData) (themeEffectStyleEntry, bool) {
	entry, ok := scanThemeEffectStyleEntryRaw(es.RawXML)
	if !ok {
		return themeEffectStyleEntry{}, false
	}
	if es.Effects == nil && es.Scene3D == nil && es.Shape3D == nil {
		return entry, true
	}
	cands := make([]*themeData, 0, len(themes)+2)
	for _, td := range themes {
		if td != nil {
			cands = append(cands, td)
		}
	}
	cands = append(cands, builtinDefaultTheme, nil)
	for _, td := range cands {
		if themeEffectStyleEqual(es, publicThemeEffectStyleFromEntry(entry, td)) {
			return entry, true
		}
	}
	return themeEffectStyleEntry{}, false
}

// appendThemeColorTransformsXML 将公开ThemeColorTransform切片按指定前缀序列化为DrawingML颜色修饰子元素
// 入参: dst 目标字节缓冲, pfx 命名空间前缀, mods 公开颜色修饰切片
// 返回: []byte 追加后的字节缓冲
func appendThemeColorTransformsXML(dst []byte, pfx string, mods []ThemeColorTransform) []byte {
	for _, m := range mods {
		switch m.Name {
		case "comp", "inv", "gray", "gamma", "invGamma":
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, m.Name)
			dst = append(dst, `/>`...)
		case "hue", "hueOff":
			iv, ok := themeSafeScaledInt64(m.Value, 60000.0)
			if !ok {
				continue
			}
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, m.Name)
			dst = append(dst, ` val="`...)
			dst = strconv.AppendInt(dst, iv, 10)
			dst = append(dst, `"/>`...)
		case "alpha", "alphaMod", "alphaOff", "tint", "shade", "lum", "lumMod", "lumOff", "sat", "satMod", "satOff", "hueMod", "red", "redMod", "redOff", "green", "greenMod", "greenOff", "blue", "blueMod", "blueOff":
			iv, ok := themeSafeScaledInt64(m.Value, 100000.0)
			if !ok {
				continue
			}
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, m.Name)
			dst = append(dst, ` val="`...)
			dst = strconv.AppendInt(dst, iv, 10)
			dst = append(dst, `"/>`...)
		}
	}
	return dst
}

// rewriteDrawingMLPrefix 识别源DrawingML片段真实命名空间前缀(含默认无前缀或任意非a前缀)并安全改写为目标前缀
// 入参: raw 原始DrawingML XML片段, targetPfx 目标命名空间前缀(空串表示默认无前缀)
// 返回: []byte 前缀适配后的XML片段
func rewriteDrawingMLPrefix(raw []byte, targetPfx string) []byte {
	if len(raw) == 0 {
		return raw
	}
	raw = stripUTF8BOM(raw)
	const dmlNS = "http://schemas.openxmlformats.org/drawingml/2006/main"
	probe := newXMLScanner(raw)
	srcPfx := ""
	hasRoot := false
	for probe.next() {
		if probe.kind == xmlStart || probe.kind == xmlSelfClose {
			srcPfx = string(xmlPrefixBytes(probe.rawName))
			hasRoot = true
			break
		}
	}
	if !hasRoot || srcPfx == targetPfx {
		return raw
	}
	xmlnsAttr := "xmlns"
	if srcPfx != "" {
		xmlnsAttr = "xmlns:" + srcPfx
	}
	sc := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	var activeStack []bool
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			curActive := true
			if len(activeStack) > 0 {
				curActive = activeStack[len(activeStack)-1]
			}
			if nsVal, ok := sc.attrString(xmlnsAttr); ok {
				curActive = nsVal == dmlNS
			}
			if curActive && string(xmlPrefixBytes(sc.rawName)) == srcPfx {
				nameStart := sc.tagStart + 1
				nameEnd := nameStart + len(sc.rawName)
				if nameStart >= lastPos && nameEnd <= len(raw) && bytes.Equal(raw[nameStart:nameEnd], sc.rawName) {
					if out == nil {
						out = make([]byte, 0, len(raw)+32)
					}
					out = append(out, raw[lastPos:nameStart]...)
					out = appendThemeTagPrefix(out, targetPfx, string(sc.local))
					lastPos = nameEnd
				}
			}
			if sc.kind == xmlStart {
				activeStack = append(activeStack, curActive)
			}
		case xmlEnd:
			curActive := true
			if len(activeStack) > 0 {
				curActive = activeStack[len(activeStack)-1]
				activeStack = activeStack[:len(activeStack)-1]
			}
			if curActive && string(xmlPrefixBytes(sc.rawName)) == srcPfx {
				nameStart := sc.tagStart + 2
				nameEnd := nameStart + len(sc.rawName)
				if nameStart >= lastPos && nameEnd <= len(raw) && bytes.Equal(raw[nameStart:nameEnd], sc.rawName) {
					if out == nil {
						out = make([]byte, 0, len(raw)+32)
					}
					out = append(out, raw[lastPos:nameStart]...)
					out = appendThemeTagPrefix(out, targetPfx, string(sc.local))
					lastPos = nameEnd
				}
			}
		}
	}
	if out == nil {
		return raw
	}
	return append(out, raw[lastPos:]...)
}

// publicThemeFillFromDML 将内部dmlFill转换为公开ThemeFillStyle结构并避免非schemeClr颜色重复叠加修饰链
// 入参: f 内部填充样式, raw 可选原始XML片段, td 主题数据
// 返回: ThemeFillStyle 公开主题填充样式
func publicThemeFillFromDML(f dmlFill, raw []byte, td *themeData) ThemeFillStyle {
	out := ThemeFillStyle{RawXML: bytes.Clone(raw)}
	if f.HasRotateWithShape {
		rw := f.RotateWithShape
		out.RotateWithShape = &rw
	}
	resolveSpec := func(spec dmlColorSpec) (*gfxgo.Color, string, []ThemeColorTransform) {
		if spec.Kind == dmlColorScheme {
			var cp *gfxgo.Color
			if c, ok := td.resolveColor(spec, nil, nil); ok {
				cp = cloneColorPtr(&c)
			}
			return cp, spec.Scheme, themeColorTransformsFromDML(spec.Mods)
		}
		if c, ok := td.resolveColor(spec, nil, nil); ok {
			return cloneColorPtr(&c), "", nil
		}
		return nil, "", nil
	}
	switch f.Kind {
	case dmlFillNone:
		out.Kind = "none"
	case dmlFillSolid:
		out.Kind = "solid"
		out.Color, out.SchemeColor, out.ColorTransforms = resolveSpec(f.Color)
	case dmlFillLinearGrad, dmlFillPathGrad:
		out.Kind = "gradient"
		out.GradientAngle = f.GradientAngle
		if f.HasGradientScaled {
			sc := f.GradientScaled
			out.GradientScaled = &sc
		}
		if f.Kind == dmlFillPathGrad {
			out.PathType = f.PathType
		}
		if len(f.GradientStops) > 0 {
			out.GradientStops = make([]ThemeGradientStop, len(f.GradientStops))
			for i, gs := range f.GradientStops {
				cp, scheme, mods := resolveSpec(gs.Color)
				st := ThemeGradientStop{
					Offset:          gs.Pos,
					SchemeColor:     scheme,
					ColorTransforms: mods,
				}
				if cp != nil {
					st.Color = *cp
					st.HasColor = true
				}
				out.GradientStops[i] = st
			}
		}
	case dmlFillPattern:
		out.Kind = "pattern"
		out.Pattern = f.Pattern
		out.Color, out.SchemeColor, out.ColorTransforms = resolveSpec(f.Color)
		out.BackgroundColor, out.BackgroundSchemeColor, out.BackgroundColorTransforms = resolveSpec(f.BackgroundColor)
	}
	return out
}

// dmlFillFromPublicTheme 将公开ThemeFillStyle转换为内部dmlFill结构并还原颜色修饰链
// 入参: f 公开主题填充样式
// 返回: dmlFill 内部DrawingML填充样式
func dmlFillFromPublicTheme(f ThemeFillStyle) dmlFill {
	if len(f.RawXML) > 0 {
		if origFill, origPub, ok := parseThemeFillStyleRaw(f.RawXML); ok {
			if f.Kind == "" || themeFillStyleEqual(f, origPub) {
				return origFill
			}
		}
	}
	var out dmlFill
	if f.RotateWithShape != nil {
		out.HasRotateWithShape = true
		out.RotateWithShape = *f.RotateWithShape
	}
	makeColor := func(scheme string, c *gfxgo.Color, mods []ThemeColorTransform) dmlColorSpec {
		dMods := dmlColorModsFromTheme(mods)
		if scheme != "" {
			return dmlColorSpec{Kind: dmlColorScheme, Scheme: scheme, Mods: dMods}
		}
		if c != nil {
			a := clamp01(float64(c.A))
			rgb := gfxgo.Color{
				R: float32(clamp01(float64(c.R))),
				G: float32(clamp01(float64(c.G))),
				B: float32(clamp01(float64(c.B))),
				A: float32(a),
			}
			spec := dmlColorSpec{Kind: dmlColorSRGB, RGB: rgb, Mods: dMods}
			if a < 1-1e-4 && !dmlHasAlphaMod(spec.Mods) {
				spec.Mods = append(spec.Mods, dmlColorMod{Kind: dmlModAlpha, Value: a})
			}
			return spec
		}
		return dmlColorSpec{Kind: dmlColorScheme, Scheme: "phClr", Mods: dMods}
	}
	switch strings.ToLower(strings.TrimSpace(f.Kind)) {
	case "none":
		out.Kind = dmlFillNone
	case "solid":
		out.Kind = dmlFillSolid
		out.Color = makeColor(f.SchemeColor, f.Color, f.ColorTransforms)
	case "gradient", "lineargradient", "pathgradient":
		if f.PathType != "" {
			out.Kind = dmlFillPathGrad
			out.PathType = f.PathType
		} else {
			out.Kind = dmlFillLinearGrad
			out.GradientAngle = mod360(f.GradientAngle)
			if f.GradientScaled != nil {
				out.HasGradientScaled = true
				out.GradientScaled = *f.GradientScaled
			}
		}
		if len(f.GradientStops) > 0 {
			out.GradientStops = make([]dmlGradStop, len(f.GradientStops))
			for i, gs := range f.GradientStops {
				var cPtr *gfxgo.Color
				if gs.HasColor || !isZeroThemeColor(gs.Color) {
					cp := gs.Color
					cPtr = &cp
				}
				out.GradientStops[i] = dmlGradStop{Pos: clamp01(gs.Offset), Color: makeColor(gs.SchemeColor, cPtr, gs.ColorTransforms)}
			}
		}
	case "pattern":
		out.Kind = dmlFillPattern
		out.Pattern = f.Pattern
		if out.Pattern == "" {
			out.Pattern = "pct50"
		}
		out.Color = makeColor(f.SchemeColor, f.Color, f.ColorTransforms)
		if f.BackgroundSchemeColor != "" || f.BackgroundColor != nil || len(f.BackgroundColorTransforms) > 0 {
			out.BackgroundColor = makeColor(f.BackgroundSchemeColor, f.BackgroundColor, f.BackgroundColorTransforms)
		}
	}
	return out
}

// publicThemeLineFromDML 将内部dmlStroke转换为公开ThemeLineStyle结构
// 入参: st 内部描边样式, raw 可选原始XML片段, td 主题数据
// 返回: ThemeLineStyle 公开主题线条样式
func publicThemeLineFromDML(st dmlStroke, raw []byte, td *themeData) ThemeLineStyle {
	capName := "flat"
	switch st.Cap {
	case gfxgo.CapRound:
		capName = "rnd"
	case gfxgo.CapSquare:
		capName = "sq"
	}
	joinName := "miter"
	switch st.Join {
	case gfxgo.JoinRound:
		joinName = "round"
	case gfxgo.JoinBevel:
		joinName = "bevel"
	}
	out := ThemeLineStyle{
		Width:      st.Width,
		NoFill:     st.NoFill,
		Cap:        capName,
		Compound:   st.Compound,
		Align:      st.Align,
		PresetDash: st.PrstDash,
		Join:       joinName,
		MiterLimit: st.MiterLim,
		RawXML:     bytes.Clone(raw),
	}
	if !st.NoFill && st.Fill.Kind != dmlFillInherit && st.Fill.Kind != dmlFillNone {
		fp := publicThemeFillFromDML(st.Fill, nil, td)
		out.Fill = &fp
	}
	return out
}

// dmlStrokeFromPublicTheme 将公开ThemeLineStyle转换为内部dmlStroke结构
// 入参: ls 公开主题线条样式
// 返回: dmlStroke 内部DrawingML描边样式
func dmlStrokeFromPublicTheme(ls ThemeLineStyle) dmlStroke {
	if len(ls.RawXML) > 0 {
		if origLn, origPub, ok := parseThemeLineStyleRaw(ls.RawXML); ok {
			if (ls.Width <= 0 && !ls.NoFill && ls.Fill == nil) || themeLineStyleEqual(ls, origPub) {
				return origLn
			}
		}
	}
	capVal := gfxgo.CapButt
	switch strings.ToLower(strings.TrimSpace(ls.Cap)) {
	case "rnd", "round":
		capVal = gfxgo.CapRound
	case "sq", "square":
		capVal = gfxgo.CapSquare
	}
	joinVal := gfxgo.JoinMiter
	switch strings.ToLower(strings.TrimSpace(ls.Join)) {
	case "round", "rnd":
		joinVal = gfxgo.JoinRound
	case "bevel":
		joinVal = gfxgo.JoinBevel
	}
	miter := ls.MiterLimit
	if !isFiniteFloat(miter) || miter <= 0 {
		miter = 8.0
	}
	w := ls.Width
	if !isFiniteFloat(w) || w < 0 {
		w = 0
	}
	st := dmlStroke{
		HasLine:  true,
		Width:    w,
		NoFill:   ls.NoFill,
		Cap:      capVal,
		Join:     joinVal,
		MiterLim: miter,
		PrstDash: ls.PresetDash,
		Compound: ls.Compound,
		Align:    ls.Align,
	}
	if !ls.NoFill {
		if ls.Fill != nil {
			st.Fill = dmlFillFromPublicTheme(*ls.Fill)
		} else {
			st.Fill = dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorScheme, Scheme: "phClr"}}
		}
	}
	return st
}

// publicThemeFormatSchemeFromInternal 将内部themeFmtScheme转换为公开*ThemeFormatScheme结构
// 入参: fs 内部格式方案, td 主题数据
// 返回: *ThemeFormatScheme 公开格式方案指针
func publicThemeFormatSchemeFromInternal(fs themeFmtScheme, td *themeData) *ThemeFormatScheme {
	if len(fs.FillStyles) == 0 && len(fs.LineStyles) == 0 && len(fs.EffectStyles) == 0 && len(fs.EffectEntries) == 0 && len(fs.BgFillStyles) == 0 {
		return nil
	}
	name := fs.Name
	if name == "" {
		name = "Office"
	}
	out := &ThemeFormatScheme{Name: name}
	if len(fs.FillStyles) > 0 {
		out.FillStyles = make([]ThemeFillStyle, len(fs.FillStyles))
		for i, f := range fs.FillStyles {
			var raw []byte
			if i < len(fs.FillRawXML) {
				raw = fs.FillRawXML[i]
			}
			out.FillStyles[i] = publicThemeFillFromDML(f, raw, td)
		}
	}
	if len(fs.LineStyles) > 0 {
		out.LineStyles = make([]ThemeLineStyle, len(fs.LineStyles))
		for i, ln := range fs.LineStyles {
			var raw []byte
			if i < len(fs.LineRawXML) {
				raw = fs.LineRawXML[i]
			}
			out.LineStyles[i] = publicThemeLineFromDML(ln, raw, td)
		}
	}
	if len(fs.EffectEntries) > 0 {
		out.EffectStyles = make([]ThemeEffectStyle, len(fs.EffectEntries))
		for i, ee := range fs.EffectEntries {
			out.EffectStyles[i] = ThemeEffectStyle{
				Effects: dmlEffectsToSceneEffects(ee.Effects, td, nil, nil),
				Scene3D: dmlScene3DToPublic(ee.Scene3D),
				Shape3D: dmlShape3DToPublic(ee.Shape3D, td, nil),
				RawXML:  bytes.Clone(ee.RawXML),
			}
		}
	} else if len(fs.EffectStyles) > 0 {
		out.EffectStyles = make([]ThemeEffectStyle, len(fs.EffectStyles))
		for i, ef := range fs.EffectStyles {
			out.EffectStyles[i] = ThemeEffectStyle{
				Effects: dmlEffectsToSceneEffects(ef, td, nil, nil),
			}
		}
	}
	if len(fs.BgFillStyles) > 0 {
		out.BackgroundFillStyles = make([]ThemeFillStyle, len(fs.BgFillStyles))
		for i, f := range fs.BgFillStyles {
			var raw []byte
			if i < len(fs.BgFillRawXML) {
				raw = fs.BgFillRawXML[i]
			}
			out.BackgroundFillStyles[i] = publicThemeFillFromDML(f, raw, td)
		}
	}
	return out
}

// themeFmtSchemeFromPublicWithThemes 在给定候选主题上下文下将公开*ThemeFormatScheme转换为内部themeFmtScheme结构
// 入参: fs 公开格式方案指针, themes 用于检测EffectStyle未修改状态的候选主题列表
// 返回: themeFmtScheme 内部格式方案
func themeFmtSchemeFromPublicWithThemes(fs *ThemeFormatScheme, themes ...*themeData) themeFmtScheme {
	if fs == nil {
		return builtinDefaultTheme.FmtScheme
	}
	out := themeFmtScheme{Name: fs.Name}
	if out.Name == "" {
		out.Name = "Office"
	}
	if len(fs.FillStyles) > 0 {
		out.FillStyles = make([]dmlFill, len(fs.FillStyles))
		out.FillRawXML = make([][]byte, len(fs.FillStyles))
		for i, f := range fs.FillStyles {
			out.FillStyles[i] = dmlFillFromPublicTheme(f)
			out.FillRawXML[i] = bytes.Clone(f.RawXML)
		}
	}
	if len(fs.LineStyles) > 0 {
		out.LineStyles = make([]dmlStroke, len(fs.LineStyles))
		out.LineRawXML = make([][]byte, len(fs.LineStyles))
		for i, ln := range fs.LineStyles {
			out.LineStyles[i] = dmlStrokeFromPublicTheme(ln)
			out.LineRawXML[i] = bytes.Clone(ln.RawXML)
		}
	}
	if len(fs.EffectStyles) > 0 {
		out.EffectStyles = make([]dmlEffects, len(fs.EffectStyles))
		out.EffectEntries = make([]themeEffectStyleEntry, len(fs.EffectStyles))
		for i, es := range fs.EffectStyles {
			entry := themeEffectStyleEntry{RawXML: bytes.Clone(es.RawXML)}
			if len(es.RawXML) > 0 {
				if origEntry, ok := matchThemeEffectStyleRaw(es, themes...); ok {
					entry = origEntry
					out.EffectStyles[i] = entry.Effects
					out.EffectEntries[i] = entry
					continue
				}
			}
			if es.Effects != nil {
				entry.Effects = dmlEffectsFromPublic(es.Effects)
			}
			if es.Scene3D != nil {
				entry.Scene3D = dmlScene3DFromPublic(es.Scene3D)
			}
			if es.Shape3D != nil {
				entry.Shape3D = dmlShape3DFromPublic(es.Shape3D)
			}
			out.EffectStyles[i] = entry.Effects
			out.EffectEntries[i] = entry
		}
	}
	if len(fs.BackgroundFillStyles) > 0 {
		out.BgFillStyles = make([]dmlFill, len(fs.BackgroundFillStyles))
		out.BgFillRawXML = make([][]byte, len(fs.BackgroundFillStyles))
		for i, f := range fs.BackgroundFillStyles {
			out.BgFillStyles[i] = dmlFillFromPublicTheme(f)
			out.BgFillRawXML[i] = bytes.Clone(f.RawXML)
		}
	}
	return out
}

// dmlEffectsFromPublic 将公开*SceneEffects转换为内部dmlEffects结构
// 入参: eff 公开视觉效果指针
// 返回: dmlEffects 内部DrawingML视觉效果集合
func dmlEffectsFromPublic(eff *SceneEffects) dmlEffects {
	var out dmlEffects
	if eff == nil {
		return out
	}
	mkColor := func(c gfxgo.Color) dmlColorSpec {
		a := clamp01(float64(c.A))
		rgb := gfxgo.Color{
			R: float32(clamp01(float64(c.R))),
			G: float32(clamp01(float64(c.G))),
			B: float32(clamp01(float64(c.B))),
			A: float32(a),
		}
		spec := dmlColorSpec{Kind: dmlColorSRGB, RGB: rgb}
		if a < 1-1e-4 {
			spec.Mods = []dmlColorMod{{Kind: dmlModAlpha, Value: a}}
		}
		return spec
	}
	if eff.OuterShadow != nil {
		sh := eff.OuterShadow
		if sh.Preset != "" {
			out.PrstShadow = dmlEffectSpec{Has: true, Prst: sh.Preset, BlurRad: sh.Blur, Distance: sh.Distance, Direction: sh.Direction, Color: mkColor(sh.Color)}
		} else {
			spec := dmlEffectSpec{Has: true, BlurRad: sh.Blur, Distance: sh.Distance, Direction: sh.Direction, Color: mkColor(sh.Color), SX: sh.ScaleX, SY: sh.ScaleY, KX: sh.SkewX, KY: sh.SkewY, Align: sh.Align}
			if sh.RotateWithShape != nil {
				spec.HasRotateWithShape = true
				spec.RotateWithShape = *sh.RotateWithShape
			}
			out.OuterShadow = spec
		}
	}
	if eff.InnerShadow != nil {
		out.InnerShadow = dmlEffectSpec{Has: true, BlurRad: eff.InnerShadow.Blur, Distance: eff.InnerShadow.Distance, Direction: eff.InnerShadow.Direction, Color: mkColor(eff.InnerShadow.Color)}
	}
	if eff.Glow != nil {
		out.Glow = dmlEffectSpec{Has: true, Rad: eff.Glow.Radius, Color: mkColor(eff.Glow.Color)}
	}
	if eff.SoftEdge != nil {
		out.SoftEdge = dmlEffectSpec{Has: true, Rad: eff.SoftEdge.Radius}
	}
	if eff.Reflection != nil {
		rf := eff.Reflection
		spec := dmlEffectSpec{Has: true, BlurRad: rf.Blur, Distance: rf.Distance, Direction: rf.Direction, StA: rf.StartAlpha, EndA: rf.EndAlpha, StartPosition: rf.StartPosition, EndPosition: rf.EndPosition, HasEndPosition: rf.HasEndPosition, FadeDirection: rf.FadeDirection, SX: rf.ScaleX, SY: rf.ScaleY, KX: rf.SkewX, KY: rf.SkewY, Align: rf.Align}
		if rf.RotateWithShape != nil {
			spec.HasRotateWithShape = true
			spec.RotateWithShape = *rf.RotateWithShape
		}
		out.Reflection = spec
	}
	if eff.Blur != nil {
		spec := dmlEffectSpec{Has: true, Rad: eff.Blur.Radius}
		if eff.Blur.Grow != nil {
			spec.HasGrow = true
			spec.Grow = *eff.Blur.Grow
		}
		out.Blur = spec
	}
	return out
}

// publicThemeObjectDefaultFromInternal 将内部themeObjectDefault转换为公开*ThemeObjectDefault结构
// 入参: od 内部对象默认样式
// 返回: *ThemeObjectDefault 公开对象默认样式指针，空时返回nil
func publicThemeObjectDefaultFromInternal(od themeObjectDefault) *ThemeObjectDefault {
	if len(od.RawXML) == 0 && len(od.ShapePropsXML) == 0 && len(od.BodyPropsXML) == 0 && len(od.ListStyleXML) == 0 && len(od.StyleRefXML) == 0 {
		return nil
	}
	return &ThemeObjectDefault{
		ShapePropsXML: bytes.Clone(od.ShapePropsXML),
		BodyPropsXML:  bytes.Clone(od.BodyPropsXML),
		ListStyleXML:  bytes.Clone(od.ListStyleXML),
		StyleRefXML:   bytes.Clone(od.StyleRefXML),
		RawXML:        bytes.Clone(od.RawXML),
	}
}

// publicThemeObjectDefaultsFromInternal 将内部themeObjectDefaults转换为公开*ThemeObjectDefaults结构
// 入参: ods 内部对象默认样式集合
// 返回: *ThemeObjectDefaults 公开对象默认样式集合指针，全部为空时返回nil
func publicThemeObjectDefaultsFromInternal(ods themeObjectDefaults) *ThemeObjectDefaults {
	sp := publicThemeObjectDefaultFromInternal(ods.SpDef)
	ln := publicThemeObjectDefaultFromInternal(ods.LnDef)
	tx := publicThemeObjectDefaultFromInternal(ods.TxDef)
	if sp == nil && ln == nil && tx == nil {
		return nil
	}
	return &ThemeObjectDefaults{Shape: sp, Line: ln, Text: tx}
}

// themeObjectDefaultFromPublicWithTag 将公开*ThemeObjectDefault按目标标签转换为同步RawXML后的内部themeObjectDefault结构
// 入参: tag 目标默认对象元素名(spDef/lnDef/txDef), od 公开对象默认样式指针
// 返回: themeObjectDefault 内部对象默认样式
func themeObjectDefaultFromPublicWithTag(tag string, od *ThemeObjectDefault) themeObjectDefault {
	if od == nil {
		return themeObjectDefault{}
	}
	raw := buildThemeObjectDefaultItemXML("a", tag, od)
	if len(raw) == 0 {
		raw = bytes.Clone(od.RawXML)
	}
	return themeObjectDefault{
		ShapePropsXML: bytes.Clone(od.ShapePropsXML),
		BodyPropsXML:  bytes.Clone(od.BodyPropsXML),
		ListStyleXML:  bytes.Clone(od.ListStyleXML),
		StyleRefXML:   bytes.Clone(od.StyleRefXML),
		RawXML:        raw,
	}
}

// themeObjectDefaultsFromPublic 将公开*ThemeObjectDefaults转换为内部themeObjectDefaults结构
// 入参: ods 公开对象默认样式集合指针
// 返回: themeObjectDefaults 内部对象默认样式集合
func themeObjectDefaultsFromPublic(ods *ThemeObjectDefaults) themeObjectDefaults {
	if ods == nil {
		return themeObjectDefaults{}
	}
	return themeObjectDefaults{
		SpDef: themeObjectDefaultFromPublicWithTag("spDef", ods.Shape),
		LnDef: themeObjectDefaultFromPublicWithTag("lnDef", ods.Line),
		TxDef: themeObjectDefaultFromPublicWithTag("txDef", ods.Text),
	}
}

// appendThemeTagPrefix 将可选命名空间前缀与本地标签名追加至字节缓冲
// 入参: dst 目标字节缓冲, pfx 命名空间前缀（空串无前缀）, local 本地标签名
// 返回: []byte 追加后的字节缓冲
func appendThemeTagPrefix(dst []byte, pfx, local string) []byte {
	if pfx != "" {
		dst = append(dst, pfx...)
		dst = append(dst, ':')
	}
	return append(dst, local...)
}

// appendThemeColorSlotXML 按指定命名空间前缀序列化单个主题色槽位元素
// 入参: dst 目标字节缓冲, pfx 命名空间前缀, slot 槽位名称, c 槽位颜色值
// 返回: []byte 追加后的字节缓冲
func appendThemeColorSlotXML(dst []byte, pfx, slot string, c gfxgo.Color) []byte {
	dst = append(dst, '<')
	dst = appendThemeTagPrefix(dst, pfx, slot)
	dst = append(dst, '>')
	dst = append(dst, '<')
	dst = appendThemeTagPrefix(dst, pfx, "srgbClr")
	dst = append(dst, ` val="`...)
	dst = append(dst, formatHexRGB(c)...)
	a := clamp01(float64(c.A))
	if a < 1-1e-4 {
		dst = append(dst, `"><`...)
		dst = appendThemeTagPrefix(dst, pfx, "alpha")
		dst = append(dst, ` val="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(a*100000.0)), 10)
		dst = append(dst, `"/></`...)
		dst = appendThemeTagPrefix(dst, pfx, "srgbClr")
		dst = append(dst, `></`...)
	} else {
		dst = append(dst, `"/></`...)
	}
	dst = appendThemeTagPrefix(dst, pfx, slot)
	dst = append(dst, '>')
	return dst
}

// buildThemeColorSchemeXMLWithFallback 按指定基准色表序列化DrawingML <clrScheme>完整12槽位配色XML片段
// 入参: pfx 命名空间前缀, cs 主题配色方案, fallback 零值槽位回退色表
// 返回: []byte 序列化后的clrScheme片段
func buildThemeColorSchemeXMLWithFallback(pfx string, cs ThemeColorScheme, fallback map[string]gfxgo.Color) []byte {
	def := builtinDefaultTheme.Colors
	resolve := func(c gfxgo.Color, slot string) gfxgo.Color {
		if isZeroThemeColor(c) {
			if fallback != nil {
				if fc, ok := fallback[slot]; ok {
					return fc
				}
			}
			return def[slot]
		}
		return c
	}
	name := cs.Name
	if name == "" {
		name = "Office"
	}
	buf := make([]byte, 0, 768)
	buf = append(buf, '<')
	buf = appendThemeTagPrefix(buf, pfx, "clrScheme")
	buf = append(buf, ` name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `">`...)
	buf = appendThemeColorSlotXML(buf, pfx, "dk1", resolve(cs.Dark1, "dk1"))
	buf = appendThemeColorSlotXML(buf, pfx, "lt1", resolve(cs.Light1, "lt1"))
	buf = appendThemeColorSlotXML(buf, pfx, "dk2", resolve(cs.Dark2, "dk2"))
	buf = appendThemeColorSlotXML(buf, pfx, "lt2", resolve(cs.Light2, "lt2"))
	buf = appendThemeColorSlotXML(buf, pfx, "accent1", resolve(cs.Accent1, "accent1"))
	buf = appendThemeColorSlotXML(buf, pfx, "accent2", resolve(cs.Accent2, "accent2"))
	buf = appendThemeColorSlotXML(buf, pfx, "accent3", resolve(cs.Accent3, "accent3"))
	buf = appendThemeColorSlotXML(buf, pfx, "accent4", resolve(cs.Accent4, "accent4"))
	buf = appendThemeColorSlotXML(buf, pfx, "accent5", resolve(cs.Accent5, "accent5"))
	buf = appendThemeColorSlotXML(buf, pfx, "accent6", resolve(cs.Accent6, "accent6"))
	buf = appendThemeColorSlotXML(buf, pfx, "hlink", resolve(cs.Hyperlink, "hlink"))
	buf = appendThemeColorSlotXML(buf, pfx, "folHlink", resolve(cs.FollowedHyperlink, "folHlink"))
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "clrScheme")
	buf = append(buf, '>')
	return buf
}

// buildThemeColorSchemeXML 序列化DrawingML <clrScheme>完整12槽位配色XML片段
// 入参: pfx 命名空间前缀, cs 主题配色方案
// 返回: []byte 序列化后的clrScheme片段
func buildThemeColorSchemeXML(pfx string, cs ThemeColorScheme) []byte {
	return buildThemeColorSchemeXMLWithFallback(pfx, cs, nil)
}

// appendThemeFontCollectionXML 序列化DrawingML <majorFont>或<minorFont>字族集合XML片段
// 入参: dst 目标字节缓冲, pfx 命名空间前缀, tag 标签本地名, spec 主题字体规格
// 返回: []byte 追加后的字节缓冲
func appendThemeFontCollectionXML(dst []byte, pfx, tag string, spec ThemeFontSpec) []byte {
	dst = append(dst, '<')
	dst = appendThemeTagPrefix(dst, pfx, tag)
	dst = append(dst, `><`...)
	dst = appendThemeTagPrefix(dst, pfx, "latin")
	dst = append(dst, ` typeface="`...)
	dst = appendXMLEscaped(dst, spec.Latin)
	dst = append(dst, `"/><`...)
	dst = appendThemeTagPrefix(dst, pfx, "ea")
	dst = append(dst, ` typeface="`...)
	dst = appendXMLEscaped(dst, spec.EastAsia)
	dst = append(dst, `"/><`...)
	dst = appendThemeTagPrefix(dst, pfx, "cs")
	dst = append(dst, ` typeface="`...)
	dst = appendXMLEscaped(dst, spec.ComplexScript)
	dst = append(dst, `"/>`...)
	if len(spec.Scripts) > 0 {
		keys := make([]string, 0, len(spec.Scripts))
		for k, v := range spec.Scripts {
			if k != "" && v != "" {
				keys = append(keys, k)
			}
		}
		sort.Strings(keys)
		for _, k := range keys {
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, "font")
			dst = append(dst, ` script="`...)
			dst = appendXMLEscaped(dst, k)
			dst = append(dst, `" typeface="`...)
			dst = appendXMLEscaped(dst, spec.Scripts[k])
			dst = append(dst, `"/>`...)
		}
	}
	dst = append(dst, "</"...)
	dst = appendThemeTagPrefix(dst, pfx, tag)
	dst = append(dst, '>')
	return dst
}

// themeFontSchemeEmpty 判断主题字体方案是否全部字段为零值空配置
// 入参: fs 主题字体方案
// 返回: bool 是否为空字体方案
func themeFontSchemeEmpty(fs ThemeFontScheme) bool {
	return fs.Name == "" &&
		fs.Major.Latin == "" && fs.Major.EastAsia == "" && fs.Major.ComplexScript == "" && len(fs.Major.Scripts) == 0 &&
		fs.Minor.Latin == "" && fs.Minor.EastAsia == "" && fs.Minor.ComplexScript == "" && len(fs.Minor.Scripts) == 0
}

// buildThemeFontSchemeXML 序列化DrawingML <fontScheme>标题与正文字体方案XML片段
// 入参: pfx 命名空间前缀, fs 主题字体方案
// 返回: []byte 序列化后的fontScheme片段
func buildThemeFontSchemeXML(pfx string, fs ThemeFontScheme) []byte {
	name := fs.Name
	if name == "" {
		name = "Office"
	}
	buf := make([]byte, 0, 512)
	buf = append(buf, '<')
	buf = appendThemeTagPrefix(buf, pfx, "fontScheme")
	buf = append(buf, ` name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `">`...)
	buf = appendThemeFontCollectionXML(buf, pfx, "majorFont", fs.Major)
	buf = appendThemeFontCollectionXML(buf, pfx, "minorFont", fs.Minor)
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "fontScheme")
	buf = append(buf, '>')
	return buf
}

// replaceThemeElementsChild 在原始theme.xml的<themeElements>内原地替换首个指定子元素并保持原有前缀
// 入参: raw 原始theme.xml字节, local 目标子元素本地名(clrScheme或fontScheme), buildFn 按原前缀生成新片段的回调
// 返回: []byte 替换后的字节切片, bool 是否定位并完成替换
func replaceThemeElementsChild(raw []byte, local string, buildFn func(pfx string) []byte) ([]byte, bool) {
	raw = stripUTF8BOM(raw)
	sc := newXMLScanner(raw)
	inThemeElems := false
	themeElemsDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if !inThemeElems && sc.isLocal("themeElements") && sc.kind == xmlStart {
				inThemeElems = true
				themeElemsDepth = sc.depth
				continue
			}
			if inThemeElems && sc.depth == themeElemsDepth+1 && sc.isLocal(local) {
				start := sc.tagStart
				pfx := string(xmlPrefixBytes(sc.rawName))
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				end := sc.pos
				repl := buildFn(pfx)
				out := make([]byte, 0, len(raw)-(end-start)+len(repl))
				out = append(out, raw[:start]...)
				out = append(out, repl...)
				out = append(out, raw[end:]...)
				return out, true
			}
		case xmlEnd:
			if inThemeElems && sc.depth == themeElemsDepth {
				inThemeElems = false
			}
		}
	}
	return raw, false
}

// updateThemeRootNameAttr 在原始theme.xml根元素上更新name属性值（保留全部命名空间与其他属性）
// 入参: raw 原始theme.xml字节, newName 新的主题名称
// 返回: []byte 更新后的XML字节切片
func updateThemeRootNameAttr(raw []byte, newName string) []byte {
	if newName == "" {
		return raw
	}
	raw = stripUTF8BOM(raw)
	sc := newXMLScanner(raw)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("theme") {
			openTag := raw[sc.tagStart:sc.pos]
			var rebuilt bytes.Buffer
			rebuilt.Grow(len(openTag) + len(newName) + 16)
			rebuilt.WriteByte('<')
			rebuilt.Write(sc.rawName)
			replaced := false
			for i := range sc.attrs {
				rebuilt.WriteByte(' ')
				rebuilt.Write(sc.attrs[i].name)
				rebuilt.WriteString(`="`)
				if string(sc.attrs[i].name) == "name" {
					rebuilt.Write(appendXMLEscaped(nil, newName))
					replaced = true
				} else {
					rebuilt.Write(appendXMLEscaped(nil, decodeXMLText(sc.attrs[i].value)))
				}
				rebuilt.WriteByte('"')
			}
			if !replaced {
				rebuilt.WriteString(` name="`)
				rebuilt.Write(appendXMLEscaped(nil, newName))
				rebuilt.WriteByte('"')
			}
			if sc.kind == xmlSelfClose {
				rebuilt.WriteString("/>")
			} else {
				rebuilt.WriteByte('>')
			}
			out := make([]byte, 0, len(raw)-(sc.pos-sc.tagStart)+rebuilt.Len())
			out = append(out, raw[:sc.tagStart]...)
			out = append(out, rebuilt.Bytes()...)
			out = append(out, raw[sc.pos:]...)
			return out
		}
	}
	return raw
}

// buildDefaultThemeFmtSchemeXML 生成标准Office <a:fmtScheme>默认填充、线条、效果与背景填充样式列表XML
// 返回: []byte fmtScheme XML字节片段
func buildDefaultThemeFmtSchemeXML() []byte {
	return []byte(`<a:fmtScheme name="Office">` +
		`<a:fillStyleLst>` +
		`<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>` +
		`<a:gradFill rotWithShape="1"><a:gsLst>` +
		`<a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs>` +
		`<a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/></a:schemeClr></a:gs>` +
		`<a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs>` +
		`</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>` +
		`<a:gradFill rotWithShape="1"><a:gsLst>` +
		`<a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs>` +
		`<a:gs pos="50000"><a:schemeClr val="phClr"><a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/></a:schemeClr></a:gs>` +
		`<a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs>` +
		`</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>` +
		`</a:fillStyleLst>` +
		`<a:lnStyleLst>` +
		`<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>` +
		`<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>` +
		`<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>` +
		`</a:lnStyleLst>` +
		`<a:effectStyleLst>` +
		`<a:effectStyle><a:effectLst/></a:effectStyle>` +
		`<a:effectStyle><a:effectLst/></a:effectStyle>` +
		`<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>` +
		`</a:effectStyleLst>` +
		`<a:bgFillStyleLst>` +
		`<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>` +
		`<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>` +
		`<a:gradFill rotWithShape="1"><a:gsLst>` +
		`<a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs>` +
		`<a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/></a:schemeClr></a:gs>` +
		`<a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs>` +
		`</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>` +
		`</a:bgFillStyleLst>` +
		`</a:fmtScheme>`)
}

// cloneColorPtr 深拷贝可选颜色指针
// 入参: c 源颜色指针
// 返回: *gfxgo.Color 深拷贝后的颜色指针，源为空返回nil
func cloneColorPtr(c *gfxgo.Color) *gfxgo.Color {
	if c == nil {
		return nil
	}
	cp := *c
	return &cp
}

// colorLuminance 计算sRGB颜色感知相对亮度用于自适应前景/背景对比度判定
// 入参: c 待计算亮度的颜色
// 返回: float64 归一化感知亮度值
func colorLuminance(c gfxgo.Color) float64 {
	return 0.2126*float64(c.R) + 0.7152*float64(c.G) + 0.0722*float64(c.B)
}

// defaultTheme 返回内置默认Office主题配色、字体与格式方案
// 返回: *themeData 默认主题数据
func defaultTheme() *themeData {
	phClr := dmlColorSpec{Kind: dmlColorScheme, Scheme: "phClr"}
	phMod := func(mods ...dmlColorMod) dmlColorSpec {
		return dmlColorSpec{Kind: dmlColorScheme, Scheme: "phClr", Mods: mods}
	}
	solidPH := dmlFill{Kind: dmlFillSolid, Color: phClr}
	mkLn := func(w float64) dmlStroke {
		return dmlStroke{
			HasLine:  true,
			Width:    w,
			Fill:     solidPH,
			Cap:      gfxgo.CapButt,
			Join:     gfxgo.JoinMiter,
			MiterLim: 8.0,
		}
	}
	th := &themeData{
		Name:            "Office",
		ColorSchemeName: "Office",
		FontSchemeName:  "Office",
		Colors: map[string]gfxgo.Color{
			"dk1":      rgb8Color(0x00, 0x00, 0x00),
			"lt1":      rgb8Color(0xFF, 0xFF, 0xFF),
			"dk2":      rgb8Color(0x44, 0x54, 0x6A),
			"lt2":      rgb8Color(0xE7, 0xE6, 0xE6),
			"accent1":  rgb8Color(0x44, 0x72, 0xC4),
			"accent2":  rgb8Color(0xED, 0x7D, 0x31),
			"accent3":  rgb8Color(0xA5, 0xA5, 0xA5),
			"accent4":  rgb8Color(0xFF, 0xC0, 0x00),
			"accent5":  rgb8Color(0x5B, 0x9B, 0xD5),
			"accent6":  rgb8Color(0x70, 0xAD, 0x47),
			"hlink":    rgb8Color(0x05, 0x63, 0xC1),
			"folHlink": rgb8Color(0x95, 0x4F, 0x72),
		},
		MajorFont: dmlFontCollection{
			Latin: "Calibri Light",
			Hans:  "等线 Light",
			Hant:  "新細明體",
			Jpan:  "游ゴシック Light",
			Hang:  "맑은 고딕",
			Scripts: map[string]string{
				"Hans": "等线 Light",
				"Hant": "新細明體",
				"Jpan": "游ゴシック Light",
				"Hang": "맑은 고딕",
			},
		},
		MinorFont: dmlFontCollection{
			Latin: "Calibri",
			Hans:  "等线",
			Hant:  "新細明體",
			Jpan:  "游明朝",
			Hang:  "맑은 고딕",
			Scripts: map[string]string{
				"Hans": "等线",
				"Hant": "新細明體",
				"Jpan": "游明朝",
				"Hang": "맑은 고딕",
			},
		},
		FmtScheme: themeFmtScheme{
			FillStyles: []dmlFill{
				solidPH,
				{
					Kind:               dmlFillLinearGrad,
					GradientAngle:      90,
					HasRotateWithShape: true,
					RotateWithShape:    true,
					GradientStops: []dmlGradStop{
						{Pos: 0, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 1.1}, dmlColorMod{Kind: dmlModSatMod, Value: 1.05}, dmlColorMod{Kind: dmlModTint, Value: 0.67})},
						{Pos: 0.5, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 1.05}, dmlColorMod{Kind: dmlModSatMod, Value: 1.03}, dmlColorMod{Kind: dmlModTint, Value: 0.73})},
						{Pos: 1, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 1.05}, dmlColorMod{Kind: dmlModSatMod, Value: 1.09}, dmlColorMod{Kind: dmlModTint, Value: 0.81})},
					},
				},
				{
					Kind:               dmlFillLinearGrad,
					GradientAngle:      90,
					HasRotateWithShape: true,
					RotateWithShape:    true,
					GradientStops: []dmlGradStop{
						{Pos: 0, Color: phMod(dmlColorMod{Kind: dmlModSatMod, Value: 1.03}, dmlColorMod{Kind: dmlModLumMod, Value: 1.02}, dmlColorMod{Kind: dmlModTint, Value: 0.94})},
						{Pos: 0.5, Color: phMod(dmlColorMod{Kind: dmlModSatMod, Value: 1.1}, dmlColorMod{Kind: dmlModLumMod, Value: 1.0}, dmlColorMod{Kind: dmlModShade, Value: 1.0})},
						{Pos: 1, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 0.99}, dmlColorMod{Kind: dmlModSatMod, Value: 1.2}, dmlColorMod{Kind: dmlModShade, Value: 0.78})},
					},
				},
			},
			LineStyles:    []dmlStroke{mkLn(0.5), mkLn(1.0), mkLn(1.5)},
			EffectStyles:  []dmlEffects{{}, {}, {}},
			EffectEntries: []themeEffectStyleEntry{{}, {}, {}},
			BgFillStyles: []dmlFill{
				solidPH,
				{Kind: dmlFillSolid, Color: phMod(dmlColorMod{Kind: dmlModTint, Value: 0.95}, dmlColorMod{Kind: dmlModSatMod, Value: 1.7})},
				{
					Kind:               dmlFillLinearGrad,
					GradientAngle:      90,
					HasRotateWithShape: true,
					RotateWithShape:    true,
					GradientStops: []dmlGradStop{
						{Pos: 0, Color: phMod(dmlColorMod{Kind: dmlModTint, Value: 0.93}, dmlColorMod{Kind: dmlModSatMod, Value: 1.5}, dmlColorMod{Kind: dmlModShade, Value: 0.98}, dmlColorMod{Kind: dmlModLumMod, Value: 1.02})},
						{Pos: 0.5, Color: phMod(dmlColorMod{Kind: dmlModTint, Value: 0.98}, dmlColorMod{Kind: dmlModSatMod, Value: 1.3}, dmlColorMod{Kind: dmlModShade, Value: 0.9}, dmlColorMod{Kind: dmlModLumMod, Value: 1.03})},
						{Pos: 1, Color: phMod(dmlColorMod{Kind: dmlModShade, Value: 0.63}, dmlColorMod{Kind: dmlModSatMod, Value: 1.2})},
					},
				},
			},
		},
	}
	th.clrMapCache = &themeClrMapCache{owner: th}
	return th
}

// parseThemeStrict 按ECMA-376规范严格解析主题XML并在MCE校验或深度超限时返回错误（不静默回退原始XML）
// 入参: data 主题XML原始字节
// 返回: *themeData 解析后的主题数据, error MCE校验或超限错误
func parseThemeStrict(data []byte) (*themeData, error) {
	return parseThemeStrictWithDepth(data, 0)
}

// parseThemeStrictWithDepth 按指定深度上限严格预处理并解析主题XML（透传mceWithMaxDepth并同步扫描器深度）
// 入参: data 主题XML原始字节, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: *themeData 解析后的主题数据, error MCE校验或超限错误
func parseThemeStrictWithDepth(data []byte, maxDepth int) (*themeData, error) {
	if len(data) == 0 {
		return defaultTheme(), nil
	}
	var mceOpts []mceOption
	if maxDepth != 0 {
		mceOpts = append(mceOpts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(data, mceOpts...)
	if err != nil {
		return nil, err
	}
	return parseThemeStrictPreprocessedWithDepth(processed, data, maxDepth)
}

// parseThemeStrictPreprocessed 解析已完成MCE预处理的主题XML并保留原始RawXML
// 入参: processed 已预处理的主题XML字节, origRaw 原始未预处理主题XML字节
// 返回: *themeData 解析后的主题数据, error 解析错误
func parseThemeStrictPreprocessed(processed, origRaw []byte) (*themeData, error) {
	return parseThemeStrictPreprocessedWithDepth(processed, origRaw, 0)
}

// parseThemeStrictPreprocessedWithDepth 按指定深度上限解析已完成MCE预处理的主题XML并保留原始RawXML
// 入参: processed 已预处理的主题XML字节, origRaw 原始未预处理主题XML字节, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: *themeData 解析后的主题数据, error 解析错误
func parseThemeStrictPreprocessedWithDepth(processed, origRaw []byte, maxDepth int) (*themeData, error) {
	th := defaultTheme()
	if len(origRaw) > 0 {
		th.RawXML = bytes.Clone(origRaw)
	}
	if len(processed) == 0 {
		return th, nil
	}
	sc := newXMLScannerWithDepth(processed, maxDepth)
	inTheme := false
	themeDepth := 0
	inThemeElems := false
	themeElemsDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if !inTheme {
				if sc.isLocal("theme") {
					if name, ok := sc.attrString("name"); ok && name != "" {
						th.Name = name
					}
					if sc.kind == xmlStart {
						inTheme = true
						themeDepth = sc.depth
					}
				}
				continue
			}
			if inThemeElems {
				if sc.depth == themeElemsDepth+1 {
					switch string(sc.local) {
					case "clrScheme":
						if name, ok := sc.attrString("name"); ok && name != "" {
							th.ColorSchemeName = name
						}
						if sc.kind == xmlStart {
							parseThemeColorSchemeInto(sc, th, th.Colors)
						}
					case "fontScheme":
						if name, ok := sc.attrString("name"); ok && name != "" {
							th.FontSchemeName = name
						}
						if sc.kind == xmlStart {
							parseThemeFontScheme(sc, th)
						}
					case "fmtScheme":
						if sc.kind == xmlStart {
							parseThemeFmtScheme(sc, &th.FmtScheme)
						}
					default:
						if sc.kind == xmlStart {
							sc.skipElement()
						}
					}
				}
				continue
			}
			if sc.depth == themeDepth+1 {
				switch string(sc.local) {
				case "themeElements":
					if sc.kind == xmlStart {
						inThemeElems = true
						themeElemsDepth = sc.depth
					}
				case "objectDefaults":
					if sc.kind == xmlStart {
						parseThemeObjectDefaults(sc, &th.ObjectDefaults)
					}
				case "extraClrSchemeLst":
					if sc.kind == xmlStart {
						th.ExtraColorSchemes = parseThemeExtraColorSchemes(sc, th)
					}
				default:
					if sc.kind == xmlStart {
						sc.skipElement()
					}
				}
			}
		case xmlEnd:
			if inThemeElems && sc.depth == themeElemsDepth {
				inThemeElems = false
			} else if inTheme && sc.depth == themeDepth {
				inTheme = false
			}
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	return th, nil
}

// parseTheme 按ECMA-376规范严格在theme与themeElements作用域内解析主题配色、字体、格式方案、对象默认样式与扩展配色方案
// 入参: data 主题XML原始字节
// 返回: *themeData 解析后的主题数据
func parseTheme(data []byte) *themeData {
	th, err := parseThemeStrict(data)
	if err != nil {
		return defaultTheme()
	}
	return th
}

// parseThemeColorSchemeInto 解析<a:clrScheme>全部12个主题槽位颜色并写入目标映射表
// 入参: sc 处于clrScheme起始标签的XML扫描器, th 主题数据, dst 目标颜色槽位映射表
func parseThemeColorSchemeInto(sc *xmlScanner, th *themeData, dst map[string]gfxgo.Color) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart:
			depth++
			if depth == 2 {
				slot := string(sc.local)
				if isThemeColorSlot(slot) {
					if c, ok := parseThemeSlotColor(sc, th); ok {
						dst[slot] = c
					}
					depth--
				}
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseThemeObjectDefaults 解析<a:objectDefaults>内的spDef、lnDef与txDef原始XML及其子元素
// 入参: sc 处于objectDefaults起始标签的XML扫描器, dst 目标对象默认样式结构
func parseThemeObjectDefaults(sc *xmlScanner, dst *themeObjectDefaults) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "spDef":
					dst.SpDef = parseThemeObjectDefaultItem(sc.captureElementXML())
					continue
				case "lnDef":
					dst.LnDef = parseThemeObjectDefaultItem(sc.captureElementXML())
					continue
				case "txDef":
					dst.TxDef = parseThemeObjectDefaultItem(sc.captureElementXML())
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseThemeObjectDefaultItem 将单个spDef/lnDef/txDef元素拆解为子属性片段并保留完整RawXML
// 入参: raw 单个默认对象定义元素原始XML
// 返回: themeObjectDefault 解析后的对象默认样式结构
func parseThemeObjectDefaultItem(raw []byte) themeObjectDefault {
	raw = stripUTF8BOM(raw)
	od := themeObjectDefault{RawXML: bytes.Clone(raw)}
	if len(raw) == 0 {
		return od
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.depth != 2 {
			continue
		}
		switch string(sc.local) {
		case "spPr":
			od.ShapePropsXML = bytes.Clone(sc.captureElementXML())
		case "bodyPr":
			od.BodyPropsXML = bytes.Clone(sc.captureElementXML())
		case "lstStyle":
			od.ListStyleXML = bytes.Clone(sc.captureElementXML())
		case "style":
			od.StyleRefXML = bytes.Clone(sc.captureElementXML())
		}
	}
	return od
}

// parseThemeExtraColorSchemes 解析<a:extraClrSchemeLst>中的全部扩展配色方案
// 入参: sc 处于extraClrSchemeLst起始标签的XML扫描器, th 主题数据
// 返回: []themeExtraColorScheme 扩展配色方案切片
func parseThemeExtraColorSchemes(sc *xmlScanner, th *themeData) []themeExtraColorScheme {
	var out []themeExtraColorScheme
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart:
			depth++
			if depth == 2 && sc.isLocal("extraClrScheme") {
				out = append(out, parseThemeExtraColorScheme(sc, th))
				depth--
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// parseThemeExtraColorScheme 解析单个<a:extraClrScheme>内的clrScheme与clrMap
// 入参: sc 处于extraClrScheme起始标签的XML扫描器, th 主题数据
// 返回: themeExtraColorScheme 单个扩展配色方案
func parseThemeExtraColorScheme(sc *xmlScanner, th *themeData) themeExtraColorScheme {
	es := themeExtraColorScheme{
		Colors: make(map[string]gfxgo.Color),
		ClrMap: make(map[string]string),
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("clrScheme") {
					if name, ok := sc.attrString("name"); ok && name != "" {
						es.Name = name
					}
					if sc.kind == xmlStart {
						parseThemeColorSchemeInto(sc, th, es.Colors)
					}
					continue
				}
				if sc.isLocal("clrMap") {
					for i := range sc.attrs {
						pfx := xmlPrefixBytes(sc.attrs[i].name)
						if len(pfx) == 5 && string(pfx) == "xmlns" {
							continue
						}
						loc := string(xmlLocalNameBytes(sc.attrs[i].name))
						if loc != "" && loc != "xmlns" {
							es.ClrMap[loc] = decodeXMLText(sc.attrs[i].value)
						}
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return es
}

// isThemeColorSlot 判断名称是否为标准12个DrawingML主题色槽位
// 入参: slot 槽位名称
// 返回: bool 是否为标准主题色槽位
func isThemeColorSlot(slot string) bool {
	switch slot {
	case "dk1", "lt1", "dk2", "lt2",
		"accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
		"hlink", "folHlink":
		return true
	}
	return false
}

// parseThemeSlotColor 解析单个主题槽位内部的颜色定义并消耗至槽位结束
// 入参: sc 处于槽位起始标签的XML扫描器, th 主题数据
// 返回: gfxgo.Color 解析后的颜色值, bool 是否成功解析
func parseThemeSlotColor(sc *xmlScanner, th *themeData) (gfxgo.Color, bool) {
	var found gfxgo.Color
	ok := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && isDMLColorTag(sc.local) {
				spec := scanDMLColorElement(sc)
				if c, rok := th.resolveColor(spec, nil, nil); rok {
					found = c
					ok = true
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return found, ok
}

// parseThemeFontScheme 解析<a:fontScheme>的主次字体集合
// 入参: sc 处于fontScheme起始标签的XML扫描器, th 目标主题数据
func parseThemeFontScheme(sc *xmlScanner, th *themeData) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart:
			depth++
			if depth == 2 {
				if sc.isLocal("majorFont") {
					th.MajorFont = parseThemeFontCollection(sc)
					depth--
				} else if sc.isLocal("minorFont") {
					th.MinorFont = parseThemeFontCollection(sc)
					depth--
				}
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseThemeFontCollection 解析majorFont或minorFont内的拉丁/东亚/复杂脚本与分脚本字族
// 入参: sc 处于字体集合起始标签的XML扫描器
// 返回: dmlFontCollection 主题字体集合
func parseThemeFontCollection(sc *xmlScanner) dmlFontCollection {
	fc := dmlFontCollection{Scripts: make(map[string]string)}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "latin":
					fc.Latin = sc.attrValue("typeface")
				case "ea":
					fc.EastAsia = sc.attrValue("typeface")
				case "cs":
					fc.ComplexScript = sc.attrValue("typeface")
				case "font":
					script := sc.attrValue("script")
					tf := sc.attrValue("typeface")
					if script != "" && tf != "" {
						fc.Scripts[script] = tf
						switch script {
						case "Hans":
							fc.Hans = tf
						case "Hant":
							fc.Hant = tf
						case "Jpan":
							fc.Jpan = tf
						case "Hang":
							fc.Hang = tf
						}
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return fc
}

// parseThemeFmtScheme 解析<a:fmtScheme>中的fillStyleLst、lnStyleLst、effectStyleLst与bgFillStyleLst
// 入参: sc 处于fmtScheme起始标签的XML扫描器, dst 目标格式方案结构指针
func parseThemeFmtScheme(sc *xmlScanner, dst *themeFmtScheme) {
	if nm := sc.attrValue("name"); nm != "" {
		dst.Name = nm
	}
	var fills []dmlFill
	var fillRaws [][]byte
	var lines []dmlStroke
	var lineRaws [][]byte
	var effects []dmlEffects
	var effectEntries []themeEffectStyleEntry
	var bgFills []dmlFill
	var bgFillRaws [][]byte
	depth := 1
	section := ""
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst":
					section = string(sc.local)
				default:
					section = ""
				}
			} else if depth == 2 {
				if section == "fillStyleLst" && isDMLFillTag(sc.local) {
					raw := bytes.Clone(sc.captureElementXML())
					subSc := newXMLScanner(raw)
					var f dmlFill
					if subSc.next() {
						f = scanDMLFill(subSc)
					}
					fills = append(fills, f)
					fillRaws = append(fillRaws, raw)
					continue
				}
				if section == "bgFillStyleLst" && isDMLFillTag(sc.local) {
					raw := bytes.Clone(sc.captureElementXML())
					subSc := newXMLScanner(raw)
					var f dmlFill
					if subSc.next() {
						f = scanDMLFill(subSc)
					}
					bgFills = append(bgFills, f)
					bgFillRaws = append(bgFillRaws, raw)
					continue
				}
				if section == "lnStyleLst" && sc.isLocal("ln") {
					raw := bytes.Clone(sc.captureElementXML())
					subSc := newXMLScanner(raw)
					var ln dmlStroke
					if subSc.next() {
						ln = scanDMLStroke(subSc)
					}
					lines = append(lines, ln)
					lineRaws = append(lineRaws, raw)
					continue
				}
				if section == "effectStyleLst" && sc.isLocal("effectStyle") {
					raw := bytes.Clone(sc.captureElementXML())
					entry := themeEffectStyleEntry{RawXML: raw}
					subSc := newXMLScanner(raw)
					for subSc.next() {
						if subSc.kind != xmlStart && subSc.kind != xmlSelfClose {
							continue
						}
						if subSc.depth != 2 {
							continue
						}
						switch string(subSc.local) {
						case "effectLst", "effectDag":
							entry.Effects = dmlScanEffects(subSc)
						case "scene3d":
							entry.Scene3D = scanDMLScene3D(subSc)
						case "sp3d":
							entry.Shape3D = scanDMLShape3D(subSc)
						}
					}
					effects = append(effects, entry.Effects)
					effectEntries = append(effectEntries, entry)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				section = ""
			}
		}
	}
	if len(fills) > 0 {
		dst.FillStyles = fills
		dst.FillRawXML = fillRaws
	}
	if len(lines) > 0 {
		dst.LineStyles = lines
		dst.LineRawXML = lineRaws
	}
	if len(effects) > 0 {
		dst.EffectStyles = effects
		dst.EffectEntries = effectEntries
	}
	if len(bgFills) > 0 {
		dst.BgFillStyles = bgFills
		dst.BgFillRawXML = bgFillRaws
	}
}

// normalizeThemeScriptTag 将已知ISO15924四字母脚本子标签规范化为a:fontScheme标准键名
// 入参: sub 小写子标签字符串
// 返回: string 规范化脚本键名，非已知脚本返回空串
func normalizeThemeScriptTag(sub string) string {
	switch sub {
	case "hans", "chs":
		return "Hans"
	case "hant", "cht":
		return "Hant"
	case "jpan", "kana", "hira":
		return "Jpan"
	case "hang", "kore":
		return "Hang"
	case "arab":
		return "Arab"
	case "hebr":
		return "Hebr"
	case "thai":
		return "Thai"
	case "deva":
		return "Deva"
	case "beng":
		return "Beng"
	case "gujr":
		return "Gujr"
	case "guru":
		return "Guru"
	case "taml":
		return "Taml"
	case "telu":
		return "Telu"
	case "knda":
		return "Knda"
	case "mlym":
		return "Mlym"
	case "orya":
		return "Orya"
	case "sinh":
		return "Sinh"
	case "khmr":
		return "Khmr"
	case "laoo":
		return "Laoo"
	case "mymr":
		return "Mymr"
	case "tibt":
		return "Tibt"
	case "ethi":
		return "Ethi"
	case "mong":
		return "Mong"
	case "geor":
		return "Geor"
	case "armn":
		return "Armn"
	case "viet":
		return "Viet"
	case "uigh":
		return "Uigh"
	case "yiii":
		return "Yiii"
	case "cher":
		return "Cher"
	case "cans":
		return "Cans"
	case "syrc":
		return "Syrc"
	case "thaa":
		return "Thaa"
	case "grek":
		return "Grek"
	case "cyrl":
		return "Cyrl"
	}
	return ""
}

// langToThemeScript 将BCP-47语言标签或脚本标识映射为a:fontScheme中的<a:font script="...">键名
// 入参: lang BCP-47语言标签或脚本标识（如zh-CN、zh-TW、ja-JP、ko-KR、ar-SA、he-IL）
// 返回: string 对应的主题字体脚本键名，拉丁语系或无法识别时返回空串
func langToThemeScript(lang string) string {
	s := strings.TrimSpace(lang)
	if s == "" {
		return ""
	}
	low := strings.ToLower(strings.ReplaceAll(s, "_", "-"))
	if low == "latin" || low == "ea" || low == "cs" {
		return ""
	}
	if sc := normalizeThemeScriptTag(low); sc != "" {
		return sc
	}
	parts := strings.Split(low, "-")
	for i := 1; i < len(parts); i++ {
		if sc := normalizeThemeScriptTag(parts[i]); sc != "" {
			return sc
		}
	}
	switch parts[0] {
	case "zh", "zho", "cmn", "wuu", "nan", "hak":
		for i := 1; i < len(parts); i++ {
			switch parts[i] {
			case "tw", "hk", "mo", "hant", "cht":
				return "Hant"
			case "cn", "sg", "my", "hans", "chs":
				return "Hans"
			}
		}
		return "Hans"
	case "yue":
		for i := 1; i < len(parts); i++ {
			if parts[i] == "cn" || parts[i] == "hans" {
				return "Hans"
			}
		}
		return "Hant"
	case "ja", "jpn":
		return "Jpan"
	case "ko", "kor":
		return "Hang"
	case "ar", "ara", "fa", "fas", "per", "ur", "urd", "ps", "pus", "sd", "snd", "ks", "ku":
		return "Arab"
	case "ug", "uig":
		return "Uigh"
	case "he", "heb", "iw", "yi", "yid":
		return "Hebr"
	case "th", "tha":
		return "Thai"
	case "hi", "hin", "mr", "mar", "ne", "nep", "sa", "san":
		return "Deva"
	case "bn", "ben", "as":
		return "Beng"
	case "gu", "guj":
		return "Gujr"
	case "pa", "pan":
		return "Guru"
	case "ta", "tam":
		return "Taml"
	case "te", "tel":
		return "Telu"
	case "kn", "kan":
		return "Knda"
	case "ml", "mal":
		return "Mlym"
	case "or", "ori":
		return "Orya"
	case "si", "sin":
		return "Sinh"
	case "km", "khm":
		return "Khmr"
	case "lo", "lao":
		return "Laoo"
	case "my", "mya":
		return "Mymr"
	case "bo", "bod", "tib", "dz":
		return "Tibt"
	case "am", "amh", "ti", "tir":
		return "Ethi"
	case "mn", "mon":
		return "Mong"
	case "ka", "kat", "geo":
		return "Geor"
	case "hy", "hye", "arm":
		return "Armn"
	case "vi", "vie":
		return "Viet"
	case "ii", "iii":
		return "Yiii"
	case "chr":
		return "Cher"
	case "syr", "syc":
		return "Syrc"
	case "dv", "div":
		return "Thaa"
	}
	return ""
}

// lookupThemeCollectionScript 在主题字族集合的Scripts映射与常用东亚字段中查找指定脚本字族名
// 入参: fc 主题字族集合, script 目标脚本键名
// 返回: string 命中的字族名，未命中返回空串
func lookupThemeCollectionScript(fc dmlFontCollection, script string) string {
	if script == "" {
		return ""
	}
	if tf := fc.Scripts[script]; tf != "" {
		return tf
	}
	for k, tf := range fc.Scripts {
		if strings.EqualFold(k, script) && tf != "" {
			return tf
		}
	}
	switch strings.ToLower(script) {
	case "hans":
		return fc.Hans
	case "hant":
		return fc.Hant
	case "jpan":
		return fc.Jpan
	case "hang":
		return fc.Hang
	}
	return ""
}

// isDMLColorTag 判断XML标签本地名是否为DrawingML颜色元素
// 入参: local XML元素本地名原始字节
// 返回: bool 是否为DrawingML颜色标签
func isDMLColorTag(local []byte) bool {
	switch string(local) {
	case "srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr":
		return true
	}
	return false
}

// scanDMLColorElement 从当前颜色起始或自闭合事件扫描完整颜色规格及修饰链
// 入参: sc 处于颜色元素事件的XML扫描器
// 返回: dmlColorSpec DrawingML颜色规格
func scanDMLColorElement(sc *xmlScanner) dmlColorSpec {
	var spec dmlColorSpec
	switch string(sc.local) {
	case "srgbClr":
		if c, ok := parseHexRGB(sc.attrValue("val")); ok {
			spec.Kind = dmlColorSRGB
			spec.RGB = c
		}
	case "scrgbClr":
		r, _ := parseDMLPercentBytes(attrOrEmpty(sc, "r"))
		g, _ := parseDMLPercentBytes(attrOrEmpty(sc, "g"))
		b, _ := parseDMLPercentBytes(attrOrEmpty(sc, "b"))
		spec.Kind = dmlColorScRGB
		spec.LinearRGB = [3]float64{r, g, b}
		spec.RGB = gfxgo.Color{
			R: float32(linearToSRGBChannel(clamp01(r))),
			G: float32(linearToSRGBChannel(clamp01(g))),
			B: float32(linearToSRGBChannel(clamp01(b))),
			A: 1,
		}
	case "hslClr":
		h, _ := parseDMLAngleDegBytes(attrOrEmpty(sc, "hue"))
		s, _ := parseDMLPercentBytes(attrOrEmpty(sc, "sat"))
		l, _ := parseDMLPercentBytes(attrOrEmpty(sc, "lum"))
		r, g, b := hslToSRGB(h, s, l)
		spec.Kind = dmlColorHSL
		spec.HSL = [3]float64{mod360(h), clamp01(s), clamp01(l)}
		spec.RGB = gfxgo.Color{R: float32(r), G: float32(g), B: float32(b), A: 1}
	case "schemeClr":
		spec.Kind = dmlColorScheme
		spec.Scheme = sc.attrValue("val")
	case "prstClr":
		spec.Kind = dmlColorPreset
		spec.Preset = sc.attrValue("val")
	case "sysClr":
		spec.Kind = dmlColorSystem
		spec.SysName = sc.attrValue("val")
		if last, ok := sc.attrString("lastClr"); ok && last != "" {
			spec.LastClr = last
			spec.HasLast = true
		}
	}
	if sc.kind != xmlStart {
		return spec
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if mod, ok := parseDMLColorMod(sc); ok {
					spec.Mods = append(spec.Mods, mod)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return spec
}

// attrOrEmpty 返回属性原始字节切片或nil
// 入参: sc XML扫描器, name 属性名
// 返回: []byte 属性值字节切片，不存在时返回nil
func attrOrEmpty(sc *xmlScanner, name string) []byte {
	v, _ := sc.attr(name)
	return v
}

// parseDMLColorMod 解析单个颜色修饰子元素
// 入参: sc 处于颜色修饰元素事件的XML扫描器
// 返回: dmlColorMod 颜色修饰操作, bool 是否成功解析
func parseDMLColorMod(sc *xmlScanner) (dmlColorMod, bool) {
	valBytes, _ := sc.attr("val")
	switch string(sc.local) {
	case "alpha":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModAlpha, Value: v}, ok
	case "alphaMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModAlphaMod, Value: v}, ok
	case "alphaOff":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModAlphaOff, Value: v}, ok
	case "tint":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModTint, Value: v}, ok
	case "shade":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModShade, Value: v}, ok
	case "lum":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModLum, Value: v}, ok
	case "lumMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModLumMod, Value: v}, ok
	case "lumOff":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModLumOff, Value: v}, ok
	case "sat":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModSat, Value: v}, ok
	case "satMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModSatMod, Value: v}, ok
	case "satOff":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModSatOff, Value: v}, ok
	case "hue":
		v, ok := parseDMLAngleDegBytes(valBytes)
		return dmlColorMod{Kind: dmlModHue, Value: v}, ok
	case "hueMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModHueMod, Value: v}, ok
	case "hueOff":
		v, ok := parseDMLAngleDegBytes(valBytes)
		return dmlColorMod{Kind: dmlModHueOff, Value: v}, ok
	case "comp":
		return dmlColorMod{Kind: dmlModComp}, true
	case "inv":
		return dmlColorMod{Kind: dmlModInv}, true
	case "gray":
		return dmlColorMod{Kind: dmlModGray}, true
	case "red":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModRed, Value: v}, ok
	case "redMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModRedMod, Value: v}, ok
	case "redOff":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModRedOff, Value: v}, ok
	case "green":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModGreen, Value: v}, ok
	case "greenMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModGreenMod, Value: v}, ok
	case "greenOff":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModGreenOff, Value: v}, ok
	case "blue":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModBlue, Value: v}, ok
	case "blueMod":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModBlueMod, Value: v}, ok
	case "blueOff":
		v, ok := parseDMLPercentBytes(valBytes)
		return dmlColorMod{Kind: dmlModBlueOff, Value: v}, ok
	case "gamma":
		return dmlColorMod{Kind: dmlModGamma}, true
	case "invGamma":
		return dmlColorMod{Kind: dmlModInvGamma}, true
	}
	return dmlColorMod{}, false
}

// rgb8Color 将8位RGB分量构造为不透明gfxgo.Color
// 入参: r 红色分量(0..255), g 绿色分量(0..255), b 蓝色分量(0..255)
// 返回: gfxgo.Color 不透明颜色值
func rgb8Color(r, g, b uint8) gfxgo.Color {
	return gfxgo.Color{
		R: float32(r) / 255.0,
		G: float32(g) / 255.0,
		B: float32(b) / 255.0,
		A: 1,
	}
}

// parseHexRGB 解析6位RRGGBB或8位AARRGGBB十六进制颜色字符串
// 入参: s 十六进制颜色字符串（可带#前缀）
// 返回: gfxgo.Color 解析后的颜色值, bool 是否格式有效
func parseHexRGB(s string) (gfxgo.Color, bool) {
	s = strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(s), "#"))
	if len(s) == 6 {
		v, err := strconv.ParseUint(s, 16, 32)
		if err != nil {
			return gfxgo.Color{}, false
		}
		return rgb8Color(uint8(v>>16), uint8(v>>8), uint8(v)), true
	}
	if len(s) == 8 {
		v, err := strconv.ParseUint(s, 16, 32)
		if err != nil {
			return gfxgo.Color{}, false
		}
		return gfxgo.Color{
			R: float32(uint8(v>>16)) / 255.0,
			G: float32(uint8(v>>8)) / 255.0,
			B: float32(uint8(v)) / 255.0,
			A: float32(uint8(v>>24)) / 255.0,
		}, true
	}
	return gfxgo.Color{}, false
}

// parseDMLPercentBytes 将ECMA-376千分之百分数整数或带%字面量解析为[0,1]比例并拒绝非有限浮点
// 入参: b 百分比属性值字节切片
// 返回: float64 归一化比例值, bool 是否解析成功
func parseDMLPercentBytes(b []byte) (float64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	if b[len(b)-1] == '%' {
		v, err := strconv.ParseFloat(string(b[:len(b)-1]), 64)
		if err != nil || !isFiniteFloat(v) {
			return 0, false
		}
		res := v / 100.0
		if !isFiniteFloat(res) {
			return 0, false
		}
		return res, true
	}
	v, err := strconv.ParseFloat(string(b), 64)
	if err != nil || !isFiniteFloat(v) {
		return 0, false
	}
	res := v / 100000.0
	if !isFiniteFloat(res) {
		return 0, false
	}
	return res, true
}

// parseDMLAngleDegBytes 将ECMA-376中1/60000度角度值解析为度数并拒绝非有限浮点
// 入参: b 角度属性值字节切片
// 返回: float64 角度度数, bool 是否解析成功
func parseDMLAngleDegBytes(b []byte) (float64, bool) {
	v, ok := parseFloatBytes(b)
	if !ok || !isFiniteFloat(v) {
		return 0, false
	}
	res := v / 60000.0
	if !isFiniteFloat(res) {
		return 0, false
	}
	return res, true
}

// clamp01 将浮点数值夹紧至[0,1]闭区间并将NaN归零
// 入参: v 待夹紧浮点数值
// 返回: float64 夹紧后的[0,1]数值
func clamp01(v float64) float64 {
	if math.IsNaN(v) || v <= 0 {
		return 0
	}
	if v >= 1 {
		return 1
	}
	return v
}

// mod360 将角度规范化至[0,360)区间并将非有限值归零
// 入参: deg 任意角度度数
// 返回: float64 规范化后的[0,360)角度值
func mod360(deg float64) float64 {
	if !isFiniteFloat(deg) {
		return 0
	}
	m := math.Mod(deg, 360.0)
	if m < 0 {
		m += 360.0
	}
	if m >= 360.0 || m == 0 {
		return 0
	}
	return m
}

// srgbToLinearChannel 将单个sRGB色彩分量转换为线性光强分量
// 入参: c sRGB色彩分量值
// 返回: float64 线性光强分量值
func srgbToLinearChannel(c float64) float64 {
	if c <= 0.04045 {
		return c / 12.92
	}
	return math.Pow((c+0.055)/1.055, 2.4)
}

// linearToSRGBChannel 将单个线性光强分量转换为sRGB色彩分量
// 入参: c 线性光强分量值
// 返回: float64 sRGB色彩分量值
func linearToSRGBChannel(c float64) float64 {
	if c <= 0.0031308 {
		return c * 12.92
	}
	return 1.055*math.Pow(c, 1.0/2.4) - 0.055
}

// srgbToHSL 将sRGB色彩转换为HSL色相[0,360)、饱和度[0,1]与亮度[0,1]
// 入参: r 红色分量, g 绿色分量, b 蓝色分量
// 返回: float64 色相角度, float64 饱和度, float64 亮度
func srgbToHSL(r, g, b float64) (float64, float64, float64) {
	mx := math.Max(r, math.Max(g, b))
	mn := math.Min(r, math.Min(g, b))
	l := 0.5 * (mx + mn)
	d := mx - mn
	if d <= 1e-12 {
		return 0, 0, l
	}
	var s float64
	if l <= 0.5 {
		s = d / (mx + mn)
	} else {
		s = d / (2.0 - mx - mn)
	}
	var h float64
	switch mx {
	case r:
		h = (g - b) / d
		if g < b {
			h += 6.0
		}
	case g:
		h = (b-r)/d + 2.0
	default:
		h = (r-g)/d + 4.0
	}
	return mod360(h * 60.0), clamp01(s), clamp01(l)
}

// hslToSRGB 将HSL色彩转换为sRGB三基色分量
// 入参: h 色相角度, s 饱和度, l 亮度
// 返回: float64 红色分量, float64 绿色分量, float64 蓝色分量
func hslToSRGB(h, s, l float64) (float64, float64, float64) {
	h = mod360(h)
	s = clamp01(s)
	l = clamp01(l)
	if s <= 1e-12 {
		return l, l, l
	}
	var q float64
	if l < 0.5 {
		q = l * (1.0 + s)
	} else {
		q = l + s - l*s
	}
	p := 2.0*l - q
	hk := h / 360.0
	hue2rgb := func(t float64) float64 {
		if t < 0 {
			t += 1.0
		}
		if t > 1 {
			t -= 1.0
		}
		switch {
		case t < 1.0/6.0:
			return p + (q-p)*6.0*t
		case t < 0.5:
			return q
		case t < 2.0/3.0:
			return p + (q-p)*(2.0/3.0-t)*6.0
		default:
			return p
		}
	}
	return clamp01(hue2rgb(hk + 1.0/3.0)), clamp01(hue2rgb(hk)), clamp01(hue2rgb(hk - 1.0/3.0))
}

// applyDMLColorMods 按声明顺序依次对颜色执行ECMA-376修饰链计算（连续HSL链保持未夹紧色相与饱和度亮度，inv/gray/tint/shade与scRGB在线性空间计算）
// 入参: c 基础颜色值, mods 有序颜色修饰算子切片
// 返回: gfxgo.Color 修饰后的颜色值
func applyDMLColorMods(c gfxgo.Color, mods []dmlColorMod) gfxgo.Color {
	r, g, b, a := clamp01(float64(c.R)), clamp01(float64(c.G)), clamp01(float64(c.B)), clamp01(float64(c.A))
	if len(mods) == 0 {
		return gfxgo.Color{R: float32(r), G: float32(g), B: float32(b), A: float32(a)}
	}
	return applyDMLColorModsState(r, g, b, a, false, false, 0, 0, 0, mods)
}

// applyDMLColorModsState 从给定sRGB、线性scRGB或HSL初始态按ECMA-376修饰链顺序求值并拦截非有限参数
// 入参: r/g/b 初始RGB或线性scRGB分量, a 初始透明度, startHSL 是否直接以HSL初始态进入修饰链, startLinear 是否直接以线性scRGB初始态进入修饰链, h/s/l 初始HSL值, mods 有序颜色修饰算子切片
// 返回: gfxgo.Color 修饰后的最终sRGB颜色值
func applyDMLColorModsState(r, g, b, a float64, startHSL, startLinear bool, h, s, l float64, mods []dmlColorMod) gfxgo.Color {
	inHSL := startHSL
	inLinear := startLinear && !startHSL
	var lr, lg, lb float64
	if inLinear {
		lr, lg, lb = r, g, b
	}
	if startHSL {
		h = mod360(h)
		if !isFiniteFloat(s) {
			s = 0
		}
		if !isFiniteFloat(l) {
			l = 0
		}
	}
	ensureSRGB := func() {
		if inHSL {
			r, g, b = hslToSRGB(h, clamp01(s), clamp01(l))
			inHSL = false
		} else if inLinear {
			r = clamp01(linearToSRGBChannel(clamp01(lr)))
			g = clamp01(linearToSRGBChannel(clamp01(lg)))
			b = clamp01(linearToSRGBChannel(clamp01(lb)))
			inLinear = false
		}
	}
	ensureHSL := func() {
		if !inHSL {
			ensureSRGB()
			h, s, l = srgbToHSL(clamp01(r), clamp01(g), clamp01(b))
			inHSL = true
		}
	}
	ensureLinear := func() {
		if !inLinear {
			ensureSRGB()
			lr = srgbToLinearChannel(clamp01(r))
			lg = srgbToLinearChannel(clamp01(g))
			lb = srgbToLinearChannel(clamp01(b))
			inLinear = true
		}
	}
	safeVal := func(v, fallback float64) float64 {
		if !isFiniteFloat(v) {
			return fallback
		}
		return v
	}
	for _, m := range mods {
		switch m.Kind {
		case dmlModComp:
			ensureHSL()
			h = mod360(h + 180.0)
			continue
		case dmlModInv:
			ensureLinear()
			lr, lg, lb = 1.0-lr, 1.0-lg, 1.0-lb
			continue
		case dmlModGray:
			ensureLinear()
			y := 0.2126*lr + 0.7152*lg + 0.0722*lb
			lr, lg, lb = y, y, y
			continue
		case dmlModGamma:
			ensureSRGB()
			r = clamp01(linearToSRGBChannel(clamp01(r)))
			g = clamp01(linearToSRGBChannel(clamp01(g)))
			b = clamp01(linearToSRGBChannel(clamp01(b)))
			continue
		case dmlModInvGamma:
			ensureSRGB()
			r = clamp01(srgbToLinearChannel(clamp01(r)))
			g = clamp01(srgbToLinearChannel(clamp01(g)))
			b = clamp01(srgbToLinearChannel(clamp01(b)))
			continue
		}
		if !isFiniteFloat(m.Value) {
			continue
		}
		switch m.Kind {
		case dmlModAlpha:
			a = m.Value
		case dmlModAlphaMod:
			a = safeVal(a*m.Value, a)
		case dmlModAlphaOff:
			a = safeVal(a+m.Value, a)
		case dmlModTint:
			ensureLinear()
			t := clamp01(m.Value)
			lr = lr*t + (1.0 - t)
			lg = lg*t + (1.0 - t)
			lb = lb*t + (1.0 - t)
		case dmlModShade:
			ensureLinear()
			sh := clamp01(m.Value)
			lr *= sh
			lg *= sh
			lb *= sh
		case dmlModLum:
			ensureHSL()
			l = m.Value
		case dmlModLumMod:
			ensureHSL()
			l = safeVal(l*m.Value, l)
		case dmlModLumOff:
			ensureHSL()
			l = safeVal(l+m.Value, l)
		case dmlModSat:
			ensureHSL()
			s = m.Value
		case dmlModSatMod:
			ensureHSL()
			s = safeVal(s*m.Value, s)
		case dmlModSatOff:
			ensureHSL()
			s = safeVal(s+m.Value, s)
		case dmlModHue:
			ensureHSL()
			h = mod360(m.Value)
		case dmlModHueMod:
			ensureHSL()
			h = mod360(safeVal(h*m.Value, h))
		case dmlModHueOff:
			ensureHSL()
			h = mod360(safeVal(h+m.Value, h))
		case dmlModRed:
			if inLinear {
				lr = m.Value
			} else {
				if inHSL {
					ensureSRGB()
				}
				r = m.Value
			}
		case dmlModRedMod:
			if inLinear {
				lr = safeVal(lr*m.Value, lr)
			} else {
				if inHSL {
					ensureSRGB()
				}
				r = safeVal(r*m.Value, r)
			}
		case dmlModRedOff:
			if inLinear {
				lr = safeVal(lr+m.Value, lr)
			} else {
				if inHSL {
					ensureSRGB()
				}
				r = safeVal(r+m.Value, r)
			}
		case dmlModGreen:
			if inLinear {
				lg = m.Value
			} else {
				if inHSL {
					ensureSRGB()
				}
				g = m.Value
			}
		case dmlModGreenMod:
			if inLinear {
				lg = safeVal(lg*m.Value, lg)
			} else {
				if inHSL {
					ensureSRGB()
				}
				g = safeVal(g*m.Value, g)
			}
		case dmlModGreenOff:
			if inLinear {
				lg = safeVal(lg+m.Value, lg)
			} else {
				if inHSL {
					ensureSRGB()
				}
				g = safeVal(g+m.Value, g)
			}
		case dmlModBlue:
			if inLinear {
				lb = m.Value
			} else {
				if inHSL {
					ensureSRGB()
				}
				b = m.Value
			}
		case dmlModBlueMod:
			if inLinear {
				lb = safeVal(lb*m.Value, lb)
			} else {
				if inHSL {
					ensureSRGB()
				}
				b = safeVal(b*m.Value, b)
			}
		case dmlModBlueOff:
			if inLinear {
				lb = safeVal(lb+m.Value, lb)
			} else {
				if inHSL {
					ensureSRGB()
				}
				b = safeVal(b+m.Value, b)
			}
		}
	}
	ensureSRGB()
	return gfxgo.Color{R: float32(clamp01(r)), G: float32(clamp01(g)), B: float32(clamp01(b)), A: float32(clamp01(a))}
}

// appendThemeFillStyleXML 序列化单个公开ThemeFillStyle为DrawingML填充XML片段并保留未改动RawXML与颜色修饰链
// 入参: dst 目标字节缓冲, pfx 命名空间前缀, f 主题填充样式
// 返回: []byte 追加后的字节缓冲
func appendThemeFillStyleXML(dst []byte, pfx string, f ThemeFillStyle) []byte {
	if len(f.RawXML) > 0 {
		if f.Kind == "" {
			return append(dst, rewriteDrawingMLPrefix(f.RawXML, pfx)...)
		}
		if _, origPub, ok := parseThemeFillStyleRaw(f.RawXML); ok && themeFillStyleEqual(f, origPub) {
			return append(dst, rewriteDrawingMLPrefix(f.RawXML, pfx)...)
		}
	}
	appendClr := func(b []byte, scheme string, c *gfxgo.Color, mods []ThemeColorTransform) []byte {
		if scheme != "" {
			b = append(b, '<')
			b = appendThemeTagPrefix(b, pfx, "schemeClr")
			b = append(b, ` val="`...)
			b = appendXMLEscaped(b, scheme)
			if len(mods) > 0 {
				var modBuf []byte
				modBuf = appendThemeColorTransformsXML(modBuf, pfx, mods)
				if len(modBuf) > 0 {
					b = append(b, `">`...)
					b = append(b, modBuf...)
					b = append(b, "</"...)
					b = appendThemeTagPrefix(b, pfx, "schemeClr")
					return append(b, '>')
				}
			}
			return append(b, `"/>`...)
		}
		clr := gfxgo.Black
		hasExplicitColor := c != nil
		if hasExplicitColor {
			clr = *c
		}
		b = append(b, '<')
		b = appendThemeTagPrefix(b, pfx, "srgbClr")
		b = append(b, ` val="`...)
		b = append(b, formatHexRGB(clr)...)
		var modBuf []byte
		if len(mods) > 0 {
			modBuf = appendThemeColorTransformsXML(modBuf, pfx, mods)
		}
		a := clamp01(float64(clr.A))
		if hasExplicitColor && a < 1-1e-4 && !themeHasAlphaTransform(mods) {
			modBuf = append(modBuf, '<')
			modBuf = appendThemeTagPrefix(modBuf, pfx, "alpha")
			modBuf = append(modBuf, ` val="`...)
			modBuf = strconv.AppendInt(modBuf, int64(math.Round(a*100000.0)), 10)
			modBuf = append(modBuf, `"/>`...)
		}
		if len(modBuf) > 0 {
			b = append(b, `">`...)
			b = append(b, modBuf...)
			b = append(b, "</"...)
			b = appendThemeTagPrefix(b, pfx, "srgbClr")
			return append(b, '>')
		}
		return append(b, `"/>`...)
	}
	switch strings.ToLower(strings.TrimSpace(f.Kind)) {
	case "none":
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "noFill")
		return append(dst, `/>`...)
	case "gradient", "lineargradient", "pathgradient":
		if len(f.GradientStops) == 0 && len(f.RawXML) > 0 {
			return append(dst, rewriteDrawingMLPrefix(f.RawXML, pfx)...)
		}
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "gradFill")
		if f.RotateWithShape != nil {
			if *f.RotateWithShape {
				dst = append(dst, ` rotWithShape="1"`...)
			} else {
				dst = append(dst, ` rotWithShape="0"`...)
			}
		}
		dst = append(dst, `><`...)
		dst = appendThemeTagPrefix(dst, pfx, "gsLst")
		dst = append(dst, '>')
		for _, gs := range f.GradientStops {
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, "gs")
			dst = append(dst, ` pos="`...)
			dst = strconv.AppendInt(dst, int64(math.Round(clamp01(gs.Offset)*100000.0)), 10)
			dst = append(dst, `">`...)
			var cp *gfxgo.Color
			if gs.HasColor || !isZeroThemeColor(gs.Color) {
				c := gs.Color
				cp = &c
			}
			dst = appendClr(dst, gs.SchemeColor, cp, gs.ColorTransforms)
			dst = append(dst, "</"...)
			dst = appendThemeTagPrefix(dst, pfx, "gs")
			dst = append(dst, '>')
		}
		dst = append(dst, "</"...)
		dst = appendThemeTagPrefix(dst, pfx, "gsLst")
		dst = append(dst, '>')
		if f.PathType != "" {
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, "path")
			dst = append(dst, ` path="`...)
			dst = appendXMLEscaped(dst, f.PathType)
			dst = append(dst, `"/>`...)
		} else {
			dst = append(dst, '<')
			dst = appendThemeTagPrefix(dst, pfx, "lin")
			dst = append(dst, ` ang="`...)
			dst = strconv.AppendInt(dst, int64(math.Round(mod360(f.GradientAngle)*60000.0)), 10)
			if f.GradientScaled != nil {
				if *f.GradientScaled {
					dst = append(dst, `" scaled="1"/>`...)
				} else {
					dst = append(dst, `" scaled="0"/>`...)
				}
			} else {
				dst = append(dst, `" scaled="0"/>`...)
			}
		}
		dst = append(dst, "</"...)
		dst = appendThemeTagPrefix(dst, pfx, "gradFill")
		return append(dst, '>')
	case "pattern":
		pat := f.Pattern
		if pat == "" {
			pat = "pct50"
		}
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "pattFill")
		dst = append(dst, ` prst="`...)
		dst = appendXMLEscaped(dst, pat)
		dst = append(dst, `"><`...)
		dst = appendThemeTagPrefix(dst, pfx, "fgClr")
		dst = append(dst, '>')
		dst = appendClr(dst, f.SchemeColor, f.Color, f.ColorTransforms)
		dst = append(dst, "</"...)
		dst = appendThemeTagPrefix(dst, pfx, "fgClr")
		dst = append(dst, `><`...)
		dst = appendThemeTagPrefix(dst, pfx, "bgClr")
		dst = append(dst, '>')
		var bgPtr *gfxgo.Color
		if f.BackgroundColor != nil {
			bgPtr = f.BackgroundColor
		} else if f.BackgroundSchemeColor == "" {
			bg := gfxgo.White
			bgPtr = &bg
		}
		dst = appendClr(dst, f.BackgroundSchemeColor, bgPtr, f.BackgroundColorTransforms)
		dst = append(dst, "</"...)
		dst = appendThemeTagPrefix(dst, pfx, "bgClr")
		dst = append(dst, `></`...)
		dst = appendThemeTagPrefix(dst, pfx, "pattFill")
		return append(dst, '>')
	default:
		if len(f.RawXML) > 0 && f.Color == nil && f.SchemeColor == "" {
			return append(dst, rewriteDrawingMLPrefix(f.RawXML, pfx)...)
		}
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "solidFill")
		dst = append(dst, '>')
		scheme := f.SchemeColor
		if scheme == "" && f.Color == nil {
			scheme = "phClr"
		}
		dst = appendClr(dst, scheme, f.Color, f.ColorTransforms)
		dst = append(dst, "</"...)
		dst = appendThemeTagPrefix(dst, pfx, "solidFill")
		return append(dst, '>')
	}
}

// appendThemeLineStyleXML 序列化单个公开ThemeLineStyle为DrawingML <ln>XML片段并保留未改动RawXML
// 入参: dst 目标字节缓冲, pfx 命名空间前缀, ls 主题线条样式
// 返回: []byte 追加后的字节缓冲
func appendThemeLineStyleXML(dst []byte, pfx string, ls ThemeLineStyle) []byte {
	if len(ls.RawXML) > 0 {
		if ls.Width <= 0 && !ls.NoFill && ls.Fill == nil {
			return append(dst, rewriteDrawingMLPrefix(ls.RawXML, pfx)...)
		}
		if _, origPub, ok := parseThemeLineStyleRaw(ls.RawXML); ok && themeLineStyleEqual(ls, origPub) {
			return append(dst, rewriteDrawingMLPrefix(ls.RawXML, pfx)...)
		}
	}
	dst = append(dst, '<')
	dst = appendThemeTagPrefix(dst, pfx, "ln")
	if isFiniteFloat(ls.Width) && ls.Width > 0 {
		if wEMU, ok := themeSafeScaledInt64(ls.Width, emuPerPt); ok && wEMU > 0 {
			dst = append(dst, ` w="`...)
			dst = strconv.AppendInt(dst, wEMU, 10)
			dst = append(dst, '"')
		}
	}
	if ls.Cap != "" {
		dst = append(dst, ` cap="`...)
		dst = appendXMLEscaped(dst, ls.Cap)
		dst = append(dst, '"')
	}
	if ls.Compound != "" {
		dst = append(dst, ` cmpd="`...)
		dst = appendXMLEscaped(dst, ls.Compound)
		dst = append(dst, '"')
	}
	if ls.Align != "" {
		dst = append(dst, ` algn="`...)
		dst = appendXMLEscaped(dst, ls.Align)
		dst = append(dst, '"')
	}
	dst = append(dst, '>')
	if ls.NoFill {
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "noFill")
		dst = append(dst, `/>`...)
	} else if ls.Fill != nil {
		dst = appendThemeFillStyleXML(dst, pfx, *ls.Fill)
	} else {
		dst = appendThemeFillStyleXML(dst, pfx, ThemeFillStyle{Kind: "solid", SchemeColor: "phClr"})
	}
	if ls.PresetDash != "" {
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "prstDash")
		dst = append(dst, ` val="`...)
		dst = appendXMLEscaped(dst, ls.PresetDash)
		dst = append(dst, `"/>`...)
	}
	switch strings.ToLower(strings.TrimSpace(ls.Join)) {
	case "round", "rnd":
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "round")
		dst = append(dst, `/>`...)
	case "bevel":
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "bevel")
		dst = append(dst, `/>`...)
	default:
		lim := ls.MiterLimit
		if !isFiniteFloat(lim) || lim <= 0 {
			lim = 8.0
		}
		limVal, ok := themeSafeScaledInt64(lim, 100000.0)
		if !ok || limVal <= 0 {
			limVal = 800000
		}
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "miter")
		dst = append(dst, ` lim="`...)
		dst = strconv.AppendInt(dst, limVal, 10)
		dst = append(dst, `"/>`...)
	}
	dst = append(dst, "</"...)
	dst = appendThemeTagPrefix(dst, pfx, "ln")
	return append(dst, '>')
}

// buildThemeFmtSchemeXML 序列化DrawingML <fmtScheme>完整格式方案XML片段并适配目标命名空间前缀
// 入参: pfx 命名空间前缀, fs 公开主题格式方案指针
// 返回: []byte 序列化后的fmtScheme片段
func buildThemeFmtSchemeXML(pfx string, fs *ThemeFormatScheme) []byte {
	return buildThemeFmtSchemeXMLWithThemes(pfx, fs, builtinDefaultTheme)
}

// buildThemeFmtSchemeXMLWithThemes 在指定候选主题上下文下序列化DrawingML <fmtScheme>并保真未修改EffectStyle动态配色
// 入参: pfx 命名空间前缀, fs 公开主题格式方案指针, themes 用于检测EffectStyle未修改状态的候选主题列表
// 返回: []byte 序列化后的fmtScheme片段
func buildThemeFmtSchemeXMLWithThemes(pfx string, fs *ThemeFormatScheme, themes ...*themeData) []byte {
	if fs == nil {
		return rewriteDrawingMLPrefix(buildDefaultThemeFmtSchemeXML(), pfx)
	}
	name := fs.Name
	if name == "" {
		name = "Office"
	}
	buf := make([]byte, 0, 2048)
	buf = append(buf, '<')
	buf = appendThemeTagPrefix(buf, pfx, "fmtScheme")
	buf = append(buf, ` name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `"><`...)
	buf = appendThemeTagPrefix(buf, pfx, "fillStyleLst")
	buf = append(buf, '>')
	defFill := ThemeFillStyle{Kind: "solid", SchemeColor: "phClr"}
	if len(fs.FillStyles) > 0 {
		for _, f := range fs.FillStyles {
			buf = appendThemeFillStyleXML(buf, pfx, f)
		}
		for i := len(fs.FillStyles); i < 3; i++ {
			buf = appendThemeFillStyleXML(buf, pfx, fs.FillStyles[len(fs.FillStyles)-1])
		}
	} else {
		for i := 0; i < 3; i++ {
			buf = appendThemeFillStyleXML(buf, pfx, defFill)
		}
	}
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "fillStyleLst")
	buf = append(buf, `><`...)
	buf = appendThemeTagPrefix(buf, pfx, "lnStyleLst")
	buf = append(buf, '>')
	defLn := ThemeLineStyle{Width: 0.75, Cap: "flat", Compound: "sng", Align: "ctr", PresetDash: "solid", Join: "miter", MiterLimit: 8.0}
	if len(fs.LineStyles) > 0 {
		for _, ln := range fs.LineStyles {
			buf = appendThemeLineStyleXML(buf, pfx, ln)
		}
		for i := len(fs.LineStyles); i < 3; i++ {
			buf = appendThemeLineStyleXML(buf, pfx, fs.LineStyles[len(fs.LineStyles)-1])
		}
	} else {
		for i := 0; i < 3; i++ {
			buf = appendThemeLineStyleXML(buf, pfx, defLn)
		}
	}
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "lnStyleLst")
	buf = append(buf, `><`...)
	buf = appendThemeTagPrefix(buf, pfx, "effectStyleLst")
	buf = append(buf, '>')
	appendEmptyEffect := func() {
		buf = append(buf, '<')
		buf = appendThemeTagPrefix(buf, pfx, "effectStyle")
		buf = append(buf, `><`...)
		buf = appendThemeTagPrefix(buf, pfx, "effectLst")
		buf = append(buf, `/></`...)
		buf = appendThemeTagPrefix(buf, pfx, "effectStyle")
		buf = append(buf, '>')
	}
	if len(fs.EffectStyles) > 0 {
		for _, es := range fs.EffectStyles {
			if len(es.RawXML) > 0 {
				if es.Effects == nil && es.Scene3D == nil && es.Shape3D == nil {
					buf = append(buf, rewriteDrawingMLPrefix(es.RawXML, pfx)...)
					continue
				}
				if _, ok := matchThemeEffectStyleRaw(es, themes...); ok {
					buf = append(buf, rewriteDrawingMLPrefix(es.RawXML, pfx)...)
					continue
				}
			}
			buf = append(buf, '<')
			buf = appendThemeTagPrefix(buf, pfx, "effectStyle")
			buf = append(buf, '>')
			if es.Effects != nil {
				effXML := pptxAppendEffectsXML(nil, es.Effects)
				if len(effXML) > 0 {
					buf = append(buf, rewriteDrawingMLPrefix(effXML, pfx)...)
				} else {
					buf = append(buf, '<')
					buf = appendThemeTagPrefix(buf, pfx, "effectLst")
					buf = append(buf, `/>`...)
				}
			} else {
				buf = append(buf, '<')
				buf = appendThemeTagPrefix(buf, pfx, "effectLst")
				buf = append(buf, `/>`...)
			}
			if es.Scene3D != nil || es.Shape3D != nil {
				xml3D := appendDML3DXML(nil, es.Scene3D, es.Shape3D)
				buf = append(buf, rewriteDrawingMLPrefix(xml3D, pfx)...)
			}
			buf = append(buf, "</"...)
			buf = appendThemeTagPrefix(buf, pfx, "effectStyle")
			buf = append(buf, '>')
		}
		for i := len(fs.EffectStyles); i < 3; i++ {
			appendEmptyEffect()
		}
	} else {
		for i := 0; i < 3; i++ {
			appendEmptyEffect()
		}
	}
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "effectStyleLst")
	buf = append(buf, `><`...)
	buf = appendThemeTagPrefix(buf, pfx, "bgFillStyleLst")
	buf = append(buf, '>')
	if len(fs.BackgroundFillStyles) > 0 {
		for _, f := range fs.BackgroundFillStyles {
			buf = appendThemeFillStyleXML(buf, pfx, f)
		}
		for i := len(fs.BackgroundFillStyles); i < 3; i++ {
			buf = appendThemeFillStyleXML(buf, pfx, fs.BackgroundFillStyles[len(fs.BackgroundFillStyles)-1])
		}
	} else {
		for i := 0; i < 3; i++ {
			buf = appendThemeFillStyleXML(buf, pfx, defFill)
		}
	}
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "bgFillStyleLst")
	buf = append(buf, `></`...)
	buf = appendThemeTagPrefix(buf, pfx, "fmtScheme")
	return append(buf, '>')
}

// buildThemeObjectDefaultItemXML 序列化单个DrawingML默认对象(spDef/lnDef/txDef)XML片段并适配命名空间前缀
// 入参: pfx 命名空间前缀, tag 默认对象标签本地名, od 公开单个对象默认样式指针
// 返回: []byte 序列化后的单个对象默认样式片段
func buildThemeObjectDefaultItemXML(pfx, tag string, od *ThemeObjectDefault) []byte {
	if od == nil {
		return nil
	}
	if len(od.ShapePropsXML) == 0 && len(od.BodyPropsXML) == 0 && len(od.ListStyleXML) == 0 && len(od.StyleRefXML) == 0 {
		if len(od.RawXML) > 0 {
			return rewriteDrawingMLPrefix(od.RawXML, pfx)
		}
		return nil
	}
	if len(od.RawXML) > 0 {
		orig := parseThemeObjectDefaultItem(od.RawXML)
		if bytes.Equal(od.ShapePropsXML, orig.ShapePropsXML) &&
			bytes.Equal(od.BodyPropsXML, orig.BodyPropsXML) &&
			bytes.Equal(od.ListStyleXML, orig.ListStyleXML) &&
			bytes.Equal(od.StyleRefXML, orig.StyleRefXML) {
			return rewriteDrawingMLPrefix(od.RawXML, pfx)
		}
	}
	dst := make([]byte, 0, 128+len(od.ShapePropsXML)+len(od.BodyPropsXML)+len(od.ListStyleXML)+len(od.StyleRefXML))
	dst = append(dst, '<')
	dst = appendThemeTagPrefix(dst, pfx, tag)
	dst = append(dst, '>')
	if len(od.ShapePropsXML) > 0 {
		dst = append(dst, rewriteDrawingMLPrefix(od.ShapePropsXML, pfx)...)
	} else {
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "spPr")
		dst = append(dst, `/>`...)
	}
	if len(od.BodyPropsXML) > 0 {
		dst = append(dst, rewriteDrawingMLPrefix(od.BodyPropsXML, pfx)...)
	} else {
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "bodyPr")
		dst = append(dst, `/>`...)
	}
	if len(od.ListStyleXML) > 0 {
		dst = append(dst, rewriteDrawingMLPrefix(od.ListStyleXML, pfx)...)
	} else {
		dst = append(dst, '<')
		dst = appendThemeTagPrefix(dst, pfx, "lstStyle")
		dst = append(dst, `/>`...)
	}
	if len(od.StyleRefXML) > 0 {
		dst = append(dst, rewriteDrawingMLPrefix(od.StyleRefXML, pfx)...)
	}
	dst = append(dst, "</"...)
	dst = appendThemeTagPrefix(dst, pfx, tag)
	return append(dst, '>')
}

// buildThemeObjectDefaultsXML 序列化DrawingML <objectDefaults>对象默认样式XML片段并统一适配命名空间前缀
// 入参: pfx 命名空间前缀, ods 公开主题对象默认样式指针
// 返回: []byte 序列化后的objectDefaults片段
func buildThemeObjectDefaultsXML(pfx string, ods *ThemeObjectDefaults) []byte {
	if ods == nil || (ods.Shape == nil && ods.Line == nil && ods.Text == nil) {
		buf := make([]byte, 0, 32)
		buf = append(buf, '<')
		buf = appendThemeTagPrefix(buf, pfx, "objectDefaults")
		return append(buf, `/>`...)
	}
	buf := make([]byte, 0, 512)
	buf = append(buf, '<')
	buf = appendThemeTagPrefix(buf, pfx, "objectDefaults")
	buf = append(buf, '>')
	buf = append(buf, buildThemeObjectDefaultItemXML(pfx, "spDef", ods.Shape)...)
	buf = append(buf, buildThemeObjectDefaultItemXML(pfx, "lnDef", ods.Line)...)
	buf = append(buf, buildThemeObjectDefaultItemXML(pfx, "txDef", ods.Text)...)
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "objectDefaults")
	return append(buf, '>')
}

// themeRootChildRank 返回CT_OfficeStyleSheet直接子元素在ECMA-376序列中的标准槽位序号
// 入参: local 直接子元素本地名
// 返回: int 标准顺序序号
func themeRootChildRank(local string) int {
	switch local {
	case "themeElements":
		return 1
	case "objectDefaults":
		return 2
	case "extraClrSchemeLst":
		return 3
	case "custClrLst":
		return 4
	case "extLst":
		return 5
	default:
		return 6
	}
}

// themeColorDataFromScheme 根据公开配色方案与可选回退主题构建用于颜色求值的临时*themeData
// 入参: cs 公开主题配色方案, fallback 回退主题数据(可为nil)
// 返回: *themeData 包含生效配色槽位的主题数据
func themeColorDataFromScheme(cs ThemeColorScheme, fallback *themeData) *themeData {
	td := defaultTheme()
	if fallback != nil && len(fallback.Colors) > 0 {
		for k, v := range fallback.Colors {
			td.Colors[k] = v
		}
	}
	setSlot := func(slot string, c gfxgo.Color) {
		if !isZeroThemeColor(c) {
			td.Colors[slot] = c
		}
	}
	setSlot("dk1", cs.Dark1)
	setSlot("lt1", cs.Light1)
	setSlot("dk2", cs.Dark2)
	setSlot("lt2", cs.Light2)
	setSlot("accent1", cs.Accent1)
	setSlot("accent2", cs.Accent2)
	setSlot("accent3", cs.Accent3)
	setSlot("accent4", cs.Accent4)
	setSlot("accent5", cs.Accent5)
	setSlot("accent6", cs.Accent6)
	setSlot("hlink", cs.Hyperlink)
	setSlot("folHlink", cs.FollowedHyperlink)
	return td
}

// replaceThemeRootChild 在原始theme.xml根元素<theme>内按CT_OfficeStyleSheet规范顺序原地替换或插入指定直接子元素
// 入参: raw 原始theme.xml字节, local 目标子元素本地名(objectDefaults等), buildFn 按原前缀生成新片段的回调
// 返回: []byte 替换或插入后的字节切片, bool 是否完成替换或插入
func replaceThemeRootChild(raw []byte, local string, buildFn func(pfx string) []byte) ([]byte, bool) {
	raw = stripUTF8BOM(raw)
	sc := newXMLScanner(raw)
	rootPfx := "a"
	rootEndPos := -1
	insertPos := -1
	targetRank := themeRootChildRank(local)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.depth == 1 && sc.isLocal("theme") {
				rootPfx = string(xmlPrefixBytes(sc.rawName))
				continue
			}
			if sc.depth == 2 {
				if sc.isLocal(local) {
					start := sc.tagStart
					pfx := string(xmlPrefixBytes(sc.rawName))
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					end := sc.pos
					repl := buildFn(pfx)
					out := make([]byte, 0, len(raw)-(end-start)+len(repl))
					out = append(out, raw[:start]...)
					out = append(out, repl...)
					out = append(out, raw[end:]...)
					return out, true
				}
				if insertPos < 0 && themeRootChildRank(string(sc.local)) > targetRank {
					insertPos = sc.tagStart
				}
			}
		case xmlEnd:
			if sc.depth == 1 && sc.isLocal("theme") {
				rootEndPos = sc.tagStart
			}
		}
	}
	pos := insertPos
	if pos < 0 {
		pos = rootEndPos
	}
	if pos > 0 {
		repl := buildFn(rootPfx)
		out := make([]byte, 0, len(raw)+len(repl))
		out = append(out, raw[:pos]...)
		out = append(out, repl...)
		out = append(out, raw[pos:]...)
		return out, true
	}
	return raw, false
}

// buildThemeExtraClrSchemeLstXML 将公开扩展配色方案切片序列化为DrawingML<a:extraClrSchemeLst>片段
// 入参: pfx 命名空间前缀, schemes 扩展配色方案切片
// 返回: []byte 序列化后的extraClrSchemeLst片段
func buildThemeExtraClrSchemeLstXML(pfx string, schemes []ThemeExtraColorScheme) []byte {
	if len(schemes) == 0 {
		buf := make([]byte, 0, 32)
		buf = append(buf, '<')
		buf = appendThemeTagPrefix(buf, pfx, "extraClrSchemeLst")
		return append(buf, `/>`...)
	}
	defaultMapOrder := []struct {
		key string
		def string
	}{
		{"bg1", "lt1"},
		{"tx1", "dk1"},
		{"bg2", "lt2"},
		{"tx2", "dk2"},
		{"accent1", "accent1"},
		{"accent2", "accent2"},
		{"accent3", "accent3"},
		{"accent4", "accent4"},
		{"accent5", "accent5"},
		{"accent6", "accent6"},
		{"hlink", "hlink"},
		{"folHlink", "folHlink"},
	}
	buf := make([]byte, 0, 128+len(schemes)*512)
	buf = append(buf, '<')
	buf = appendThemeTagPrefix(buf, pfx, "extraClrSchemeLst")
	buf = append(buf, '>')
	for _, es := range schemes {
		cs := es.Colors
		if cs.Name == "" {
			cs.Name = es.Name
		}
		buf = append(buf, '<')
		buf = appendThemeTagPrefix(buf, pfx, "extraClrScheme")
		buf = append(buf, '>')
		buf = append(buf, buildThemeColorSchemeXML(pfx, cs)...)
		buf = append(buf, '<')
		buf = appendThemeTagPrefix(buf, pfx, "clrMap")
		for _, item := range defaultMapOrder {
			val := item.def
			if v := strings.TrimSpace(es.ColorMap[item.key]); v != "" {
				val = v
			}
			buf = append(buf, ' ')
			buf = append(buf, item.key...)
			buf = append(buf, `="`...)
			buf = appendXMLEscaped(buf, val)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></`...)
		buf = appendThemeTagPrefix(buf, pfx, "extraClrScheme")
		buf = append(buf, '>')
	}
	buf = append(buf, "</"...)
	buf = appendThemeTagPrefix(buf, pfx, "extraClrSchemeLst")
	return append(buf, '>')
}

// themeLookupLowerRGB 在内置小写键RGB表执行零分配ASCII大小写无关查表
// 入参: table 小写键颜色表, name 原始颜色名称
// 返回: [3]uint8 RGB通道值, bool 是否命中
func themeLookupLowerRGB(table map[string][3]uint8, name string) ([3]uint8, bool) {
	hasUpper := false
	for i := 0; i < len(name); i++ {
		if name[i] >= 'A' && name[i] <= 'Z' {
			hasUpper = true
			break
		}
	}
	if !hasUpper {
		v, ok := table[name]
		return v, ok
	}
	if len(name) <= 64 {
		var buf [64]byte
		for i := 0; i < len(name); i++ {
			c := name[i]
			if c >= 'A' && c <= 'Z' {
				c += 'a' - 'A'
			}
			buf[i] = c
		}
		v, ok := table[string(buf[:len(name)])]
		return v, ok
	}
	v, ok := table[strings.ToLower(name)]
	return v, ok
}

// MarshalXMLBytes 将Theme序列化为标准DrawingML theme.xml字节切片（含RawXML时保真更新clrScheme、fontScheme、fmtScheme、objectDefaults与extraClrSchemeLst）
// 返回: []byte 序列化后的theme.xml字节切片, error 参数或序列化错误
func (t *Theme) MarshalXMLBytes() ([]byte, error) {
	if t == nil {
		return nil, fmt.Errorf("%w: nil theme", ErrNilArgument)
	}
	name := t.Name
	if name == "" {
		name = "Office"
	}
	if len(t.RawXML) > 0 {
		origTD, perr := parseThemeStrict(t.RawXML)
		if perr != nil {
			return nil, perr
		}
		curTD := themeColorDataFromScheme(t.Colors, origTD)
		origFmt := publicThemeFormatSchemeFromInternal(origTD.FmtScheme, origTD)
		origExtra := publicThemeExtraColorSchemesFromInternal(origTD.ExtraColorSchemes)
		out := bytes.Clone(t.RawXML)
		if t.Name != "" {
			out = updateThemeRootNameAttr(out, t.Name)
		}
		replacedClr := false
		out, replacedClr = replaceThemeElementsChild(out, "clrScheme", func(pfx string) []byte {
			return buildThemeColorSchemeXMLWithFallback(pfx, t.Colors, origTD.Colors)
		})
		replacedFont := false
		if !themeFontSchemeEmpty(t.Fonts) {
			out, replacedFont = replaceThemeElementsChild(out, "fontScheme", func(pfx string) []byte {
				return buildThemeFontSchemeXML(pfx, t.Fonts)
			})
		}
		replacedFmt := false
		if t.FormatScheme != nil && !themeFormatSchemeEqual(t.FormatScheme, origFmt) {
			out, replacedFmt = replaceThemeElementsChild(out, "fmtScheme", func(pfx string) []byte {
				return buildThemeFmtSchemeXMLWithThemes(pfx, t.FormatScheme, curTD, origTD)
			})
		}
		replacedObj := false
		if t.ObjectDefaults != nil {
			out, replacedObj = replaceThemeRootChild(out, "objectDefaults", func(pfx string) []byte {
				return buildThemeObjectDefaultsXML(pfx, t.ObjectDefaults)
			})
		}
		replacedExtra := false
		if !themeExtraColorSchemesEqual(t.ExtraColorSchemes, origExtra) {
			out, replacedExtra = replaceThemeRootChild(out, "extraClrSchemeLst", func(pfx string) []byte {
				return buildThemeExtraClrSchemeLstXML(pfx, t.ExtraColorSchemes)
			})
		}
		if replacedClr || replacedFont || replacedFmt || replacedObj || replacedExtra {
			return out, nil
		}
	}
	curTD := themeColorDataFromScheme(t.Colors, nil)
	buf := make([]byte, 0, 4096)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `"><a:themeElements>`...)
	buf = append(buf, buildThemeColorSchemeXML("a", t.Colors)...)
	buf = append(buf, buildThemeFontSchemeXML("a", t.Fonts)...)
	buf = append(buf, buildThemeFmtSchemeXMLWithThemes("a", t.FormatScheme, curTD)...)
	buf = append(buf, `</a:themeElements>`...)
	buf = append(buf, buildThemeObjectDefaultsXML("a", t.ObjectDefaults)...)
	buf = append(buf, buildThemeExtraClrSchemeLstXML("a", t.ExtraColorSchemes)...)
	buf = append(buf, `</a:theme>`...)
	return buf, nil
}

// AddExtraColorScheme 向主题追加扩展配色方案（深拷贝ColorMap）
// 入参: scheme 扩展配色方案配置
// 返回: error 接收者为空错误
func (t *Theme) AddExtraColorScheme(scheme ThemeExtraColorScheme) error {
	if t == nil {
		return ErrNilArgument
	}
	cp := scheme
	if cp.Name == "" {
		cp.Name = cp.Colors.Name
	}
	if cp.Colors.Name == "" {
		cp.Colors.Name = cp.Name
	}
	if len(scheme.ColorMap) > 0 {
		cp.ColorMap = make(map[string]string, len(scheme.ColorMap))
		for k, v := range scheme.ColorMap {
			cp.ColorMap[k] = v
		}
	}
	t.ExtraColorSchemes = append(t.ExtraColorSchemes, cp)
	return nil
}

// ApplyExtraColorScheme 将指定0基索引处的扩展配色方案应用为主题当前主配色方案
// 入参: index 0基扩展配色方案索引
// 返回: error 接收者为空或越界错误
func (t *Theme) ApplyExtraColorScheme(index int) error {
	if t == nil {
		return ErrNilArgument
	}
	if index < 0 || index >= len(t.ExtraColorSchemes) {
		return fmt.Errorf("%w: extra color scheme index %d out of [0,%d)", ErrOutOfRange, index, len(t.ExtraColorSchemes))
	}
	es := t.ExtraColorSchemes[index]
	cs := es.Colors
	if cs.Name == "" {
		cs.Name = es.Name
	}
	t.Colors = cs
	return nil
}

// resolveColor 按主题色表、颜色映射表与占位符基准色求值DrawingML颜色规格
// 入参: spec 颜色规格, clrMap 幻灯片或母版颜色槽位映射表, phColor 占位符基准颜色（可为nil）
// 返回: gfxgo.Color 求值后的颜色, bool 是否求值成功
func (t *themeData) resolveColor(spec dmlColorSpec, clrMap map[string]string, phColor *gfxgo.Color) (gfxgo.Color, bool) {
	var base gfxgo.Color
	switch spec.Kind {
	case dmlColorNone:
		return gfxgo.Color{}, false
	case dmlColorSRGB:
		base = spec.RGB
	case dmlColorScRGB:
		if len(spec.Mods) == 0 {
			return gfxgo.Color{
				R: float32(linearToSRGBChannel(clamp01(spec.LinearRGB[0]))),
				G: float32(linearToSRGBChannel(clamp01(spec.LinearRGB[1]))),
				B: float32(linearToSRGBChannel(clamp01(spec.LinearRGB[2]))),
				A: 1,
			}, true
		}
		return applyDMLColorModsState(spec.LinearRGB[0], spec.LinearRGB[1], spec.LinearRGB[2], 1, false, true, 0, 0, 0, spec.Mods), true
	case dmlColorHSL:
		if len(spec.Mods) == 0 {
			r, g, b := hslToSRGB(spec.HSL[0], spec.HSL[1], spec.HSL[2])
			return gfxgo.Color{R: float32(r), G: float32(g), B: float32(b), A: 1}, true
		}
		return applyDMLColorModsState(0, 0, 0, 1, true, false, spec.HSL[0], spec.HSL[1], spec.HSL[2], spec.Mods), true
	case dmlColorPreset:
		rgb, ok := themeLookupLowerRGB(dmlPresetColors, spec.Preset)
		if !ok {
			return gfxgo.Color{}, false
		}
		base = rgb8Color(rgb[0], rgb[1], rgb[2])
	case dmlColorSystem:
		if spec.HasLast {
			if c, ok := parseHexRGB(spec.LastClr); ok {
				base = c
			} else if rgb, ok := themeLookupLowerRGB(dmlSystemColors, spec.SysName); ok {
				base = rgb8Color(rgb[0], rgb[1], rgb[2])
			} else {
				base = gfxgo.Black
			}
		} else if rgb, ok := themeLookupLowerRGB(dmlSystemColors, spec.SysName); ok {
			base = rgb8Color(rgb[0], rgb[1], rgb[2])
		} else {
			base = gfxgo.Black
		}
	case dmlColorScheme:
		if spec.Scheme == "phClr" {
			if phColor != nil {
				base = *phColor
			} else if t != nil {
				if c, ok := t.Colors["accent1"]; ok {
					base = c
				} else {
					base = gfxgo.Black
				}
			} else {
				base = gfxgo.Black
			}
		} else {
			slot := spec.Scheme
			if mapped := clrMap[slot]; mapped != "" {
				slot = mapped
			} else if mapped, ok := dmlDefaultSchemeAlias[slot]; ok {
				slot = mapped
			}
			src := t
			if src == nil || len(src.Colors) == 0 {
				src = builtinDefaultTheme
			}
			c, ok := src.Colors[slot]
			if !ok {
				if mapped, ok2 := dmlDefaultSchemeAlias[slot]; ok2 {
					c, ok = src.Colors[mapped]
				}
			}
			if !ok {
				return gfxgo.Color{}, false
			}
			base = c
		}
	default:
		return gfxgo.Color{}, false
	}
	return applyDMLColorMods(base, spec.Mods), true
}

// lookupFmtFill 按ECMA-376 fillRef索引（1..999查fillStyleLst，>=1001查bgFillStyleLst）查找主题填充样式
// 入参: idx fillRef索引值
// 返回: dmlFill 命中的填充样式模板, bool 是否命中有效索引
func (t *themeData) lookupFmtFill(idx int) (dmlFill, bool) {
	src := t
	if src == nil {
		src = builtinDefaultTheme
	}
	if idx >= 1001 {
		i := idx - 1001
		if i < len(src.FmtScheme.BgFillStyles) {
			return src.FmtScheme.BgFillStyles[i], true
		}
		return dmlFill{}, false
	}
	if idx >= 1 && idx-1 < len(src.FmtScheme.FillStyles) {
		return src.FmtScheme.FillStyles[idx-1], true
	}
	return dmlFill{}, false
}

// lookupFmtLine 按ECMA-376 lnRef索引（1基）查找主题描边线条样式
// 入参: idx lnRef索引值
// 返回: dmlStroke 命中的描边样式模板, bool 是否命中有效索引
func (t *themeData) lookupFmtLine(idx int) (dmlStroke, bool) {
	src := t
	if src == nil {
		src = builtinDefaultTheme
	}
	if idx >= 1 && idx-1 < len(src.FmtScheme.LineStyles) {
		return src.FmtScheme.LineStyles[idx-1], true
	}
	return dmlStroke{}, false
}

// resolveThemeFontForLang 按主题字体槽位与BCP-47语言或脚本标识精准解析目标字族名
// 入参: slot 主题字体槽位占位符或字族名, lang BCP-47语言标签或脚本标识
// 返回: string 解析后的字体族名
func (t *themeData) resolveThemeFontForLang(slot, lang string) string {
	src := t
	if src == nil {
		src = builtinDefaultTheme
	}
	var fc dmlFontCollection
	defaultKind := ""
	explicitLatin := false
	trimmedSlot := strings.TrimSpace(slot)
	switch {
	case trimmedSlot == "+mj-lt" || equalFoldASCII(trimmedSlot, "+mj-lt") || equalFoldASCII(trimmedSlot, "majorhansi") || equalFoldASCII(trimmedSlot, "majorascii"):
		fc, defaultKind, explicitLatin = src.MajorFont, "latin", true
	case trimmedSlot == "+mn-lt" || equalFoldASCII(trimmedSlot, "+mn-lt") || equalFoldASCII(trimmedSlot, "minorhansi") || equalFoldASCII(trimmedSlot, "minorascii"):
		fc, defaultKind, explicitLatin = src.MinorFont, "latin", true
	case trimmedSlot == "+mj-ea" || equalFoldASCII(trimmedSlot, "+mj-ea") || equalFoldASCII(trimmedSlot, "majoreastasia"):
		fc, defaultKind = src.MajorFont, "ea"
	case trimmedSlot == "+mn-ea" || equalFoldASCII(trimmedSlot, "+mn-ea") || equalFoldASCII(trimmedSlot, "minoreastasia"):
		fc, defaultKind = src.MinorFont, "ea"
	case trimmedSlot == "+mj-cs" || equalFoldASCII(trimmedSlot, "+mj-cs") || equalFoldASCII(trimmedSlot, "majorbidi"):
		fc, defaultKind = src.MajorFont, "cs"
	case trimmedSlot == "+mn-cs" || equalFoldASCII(trimmedSlot, "+mn-cs") || equalFoldASCII(trimmedSlot, "minorbidi"):
		fc, defaultKind = src.MinorFont, "cs"
	case equalFoldASCII(trimmedSlot, "major"):
		fc, defaultKind = src.MajorFont, "latin"
	case equalFoldASCII(trimmedSlot, "minor"):
		fc, defaultKind = src.MinorFont, "latin"
	default:
		return slot
	}
	rawLang := strings.TrimSpace(lang)
	if !explicitLatin {
		isLatin := equalFoldASCII(rawLang, "latin")
		isEA := !isLatin && equalFoldASCII(rawLang, "ea")
		isCS := !isLatin && !isEA && equalFoldASCII(rawLang, "cs")
		script := langToThemeScript(rawLang)
		if script != "" {
			if tf := lookupThemeCollectionScript(fc, script); tf != "" {
				return tf
			}
			if script == "Uigh" {
				if tf := lookupThemeCollectionScript(fc, "Arab"); tf != "" {
					return tf
				}
			}
			if defaultKind == "latin" {
				if script == "Hans" || script == "Hant" || script == "Jpan" || script == "Hang" {
					defaultKind = "ea"
				} else {
					defaultKind = "cs"
				}
			}
		} else if rawLang != "" && !isLatin && !isEA && !isCS {
			if tf := lookupThemeCollectionScript(fc, rawLang); tf != "" {
				return tf
			}
		}
		if isEA {
			defaultKind = "ea"
		} else if isCS {
			defaultKind = "cs"
		} else if isLatin {
			defaultKind = "latin"
		}
	}
	switch defaultKind {
	case "ea":
		if fc.EastAsia != "" {
			return fc.EastAsia
		}
		if fc.Hans != "" {
			return fc.Hans
		}
		if fc.Hant != "" {
			return fc.Hant
		}
		if fc.Jpan != "" {
			return fc.Jpan
		}
		if fc.Hang != "" {
			return fc.Hang
		}
		return fc.Latin
	case "cs":
		if fc.ComplexScript != "" {
			return fc.ComplexScript
		}
		return fc.Latin
	default:
		if fc.Latin != "" {
			return fc.Latin
		}
		if fc.EastAsia != "" {
			return fc.EastAsia
		}
		return fc.ComplexScript
	}
}
