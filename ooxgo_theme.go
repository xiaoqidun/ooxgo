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

package ooxgo

import (
	"bytes"
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
)

// DrawingML颜色来源类型枚举
const (
	dmlColorNone dmlColorKind = iota
	dmlColorSRGB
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
	Kind    dmlColorKind
	RGB     gfxgo.Color
	HSL     [3]float64
	Scheme  string
	Preset  string
	SysName string
	LastClr string
	HasLast bool
	Mods    []dmlColorMod
}

// dmlFontCollection 表示主题字体的主要或次要字族集合
type dmlFontCollection struct {
	Latin   string
	EA      string
	CS      string
	Hans    string
	Hant    string
	Jpan    string
	Hang    string
	Scripts map[string]string
}

// themeObjectDefault 表示主题objectDefaults中的单个对象默认样式原始XML片段
type themeObjectDefault struct {
	RawXML []byte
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

// themeFmtScheme 表示theme.xml中<a:fmtScheme>的填充、线条、效果与背景填充样式列表
type themeFmtScheme struct {
	FillStyles   []dmlFill
	LineStyles   []dmlStroke
	EffectStyles []dmlEffects
	BgFillStyles []dmlFill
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

// Theme 表示供DOCX/XLSX/PPTX共享复用的DrawingML文档主题模型
type Theme struct {
	Name   string
	Colors ThemeColorScheme
	Fonts  ThemeFontScheme
	RawXML []byte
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
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty theme xml", ErrUnsupportedFormat)
	}
	sc := newXMLScanner(data)
	hasTheme := false
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("theme") {
			hasTheme = true
			break
		}
	}
	if !hasTheme {
		return nil, fmt.Errorf("%w: missing theme root element", ErrUnsupportedFormat)
	}
	td := parseTheme(data)
	td.RawXML = bytes.Clone(data)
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
		Latin:   spec.Latin,
		EA:      spec.EastAsia,
		CS:      spec.ComplexScript,
		Scripts: make(map[string]string, len(spec.Scripts)),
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
		EastAsia:      fc.EA,
		ComplexScript: fc.CS,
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

// themeDataFromPublic 将公开Theme模型转换为包内渲染引擎使用的*themeData结构
// 入参: t 公开Theme模型指针（nil时返回默认Office主题）
// 返回: *themeData 包内主题数据
func themeDataFromPublic(t *Theme) *themeData {
	if t == nil {
		return defaultTheme()
	}
	var td *themeData
	if len(t.RawXML) > 0 {
		td = parseTheme(t.RawXML)
		td.RawXML = bytes.Clone(t.RawXML)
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
	return td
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
		RawXML: bytes.Clone(src.RawXML),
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
	if c.A > 0 && c.A < 1-1e-4 {
		dst = append(dst, `"><`...)
		dst = appendThemeTagPrefix(dst, pfx, "alpha")
		dst = append(dst, ` val="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(clamp01(float64(c.A))*100000.0)), 10)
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

// buildThemeColorSchemeXML 序列化DrawingML <clrScheme>完整12槽位配色XML片段
// 入参: pfx 命名空间前缀, cs 主题配色方案
// 返回: []byte 序列化后的clrScheme片段
func buildThemeColorSchemeXML(pfx string, cs ThemeColorScheme) []byte {
	def := builtinDefaultTheme.Colors
	resolve := func(c gfxgo.Color, slot string) gfxgo.Color {
		if isZeroThemeColor(c) {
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
					rebuilt.Write(sc.attrs[i].value)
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
	return &themeData{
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
					Kind:            dmlFillLinearGrad,
					GradAngle:       90,
					HasRotWithShape: true,
					RotWithShape:    true,
					GradStops: []dmlGradStop{
						{Pos: 0, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 1.1}, dmlColorMod{Kind: dmlModSatMod, Value: 1.05}, dmlColorMod{Kind: dmlModTint, Value: 0.67})},
						{Pos: 0.5, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 1.05}, dmlColorMod{Kind: dmlModSatMod, Value: 1.03}, dmlColorMod{Kind: dmlModTint, Value: 0.73})},
						{Pos: 1, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 1.05}, dmlColorMod{Kind: dmlModSatMod, Value: 1.09}, dmlColorMod{Kind: dmlModTint, Value: 0.81})},
					},
				},
				{
					Kind:            dmlFillLinearGrad,
					GradAngle:       90,
					HasRotWithShape: true,
					RotWithShape:    true,
					GradStops: []dmlGradStop{
						{Pos: 0, Color: phMod(dmlColorMod{Kind: dmlModSatMod, Value: 1.03}, dmlColorMod{Kind: dmlModLumMod, Value: 1.02}, dmlColorMod{Kind: dmlModTint, Value: 0.94})},
						{Pos: 0.5, Color: phMod(dmlColorMod{Kind: dmlModSatMod, Value: 1.1}, dmlColorMod{Kind: dmlModLumMod, Value: 1.0}, dmlColorMod{Kind: dmlModShade, Value: 1.0})},
						{Pos: 1, Color: phMod(dmlColorMod{Kind: dmlModLumMod, Value: 0.99}, dmlColorMod{Kind: dmlModSatMod, Value: 1.2}, dmlColorMod{Kind: dmlModShade, Value: 0.78})},
					},
				},
			},
			LineStyles: []dmlStroke{mkLn(0.5), mkLn(1.0), mkLn(1.5)},
			BgFillStyles: []dmlFill{
				solidPH,
				{Kind: dmlFillSolid, Color: phMod(dmlColorMod{Kind: dmlModTint, Value: 0.95}, dmlColorMod{Kind: dmlModSatMod, Value: 1.7})},
				{
					Kind:            dmlFillLinearGrad,
					GradAngle:       90,
					HasRotWithShape: true,
					RotWithShape:    true,
					GradStops: []dmlGradStop{
						{Pos: 0, Color: phMod(dmlColorMod{Kind: dmlModTint, Value: 0.93}, dmlColorMod{Kind: dmlModSatMod, Value: 1.5}, dmlColorMod{Kind: dmlModShade, Value: 0.98}, dmlColorMod{Kind: dmlModLumMod, Value: 1.02})},
						{Pos: 0.5, Color: phMod(dmlColorMod{Kind: dmlModTint, Value: 0.98}, dmlColorMod{Kind: dmlModSatMod, Value: 1.3}, dmlColorMod{Kind: dmlModShade, Value: 0.9}, dmlColorMod{Kind: dmlModLumMod, Value: 1.03})},
						{Pos: 1, Color: phMod(dmlColorMod{Kind: dmlModShade, Value: 0.63}, dmlColorMod{Kind: dmlModSatMod, Value: 1.2})},
					},
				},
			},
		},
	}
}

// parseTheme 按ECMA-376规范解析theme*.xml主题配色、字体、对象默认样式与扩展配色方案
// 入参: data 主题XML原始字节
// 返回: *themeData 解析后的主题数据
func parseTheme(data []byte) *themeData {
	th := defaultTheme()
	if len(data) == 0 {
		return th
	}
	th.RawXML = bytes.Clone(data)
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "theme":
			if name, ok := sc.attrString("name"); ok && name != "" {
				th.Name = name
			}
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
		case "objectDefaults":
			if sc.kind == xmlStart {
				parseThemeObjectDefaults(sc, &th.ObjectDefaults)
			}
		case "extraClrSchemeLst":
			if sc.kind == xmlStart {
				th.ExtraColorSchemes = parseThemeExtraColorSchemes(sc, th)
			}
		}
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

// parseThemeObjectDefaults 解析<a:objectDefaults>内的spDef、lnDef与txDef原始XML片段
// 入参: sc 处于objectDefaults起始标签的XML扫描器, dst 目标对象默认样式结构
func parseThemeObjectDefaults(sc *xmlScanner, dst *themeObjectDefaults) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "spDef":
					dst.SpDef.RawXML = sc.captureElementXML()
					continue
				case "lnDef":
					dst.LnDef.RawXML = sc.captureElementXML()
					continue
				case "txDef":
					dst.TxDef.RawXML = sc.captureElementXML()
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
					fc.EA = sc.attrValue("typeface")
				case "cs":
					fc.CS = sc.attrValue("typeface")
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
	var fills []dmlFill
	var lines []dmlStroke
	var effects []dmlEffects
	var bgFills []dmlFill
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
					fills = append(fills, scanDMLFill(sc))
					continue
				}
				if section == "bgFillStyleLst" && isDMLFillTag(sc.local) {
					bgFills = append(bgFills, scanDMLFill(sc))
					continue
				}
				if section == "lnStyleLst" && sc.isLocal("ln") {
					lines = append(lines, scanDMLStroke(sc))
					continue
				}
				if section == "effectStyleLst" && sc.isLocal("effectStyle") {
					var eff dmlEffects
					if sc.kind == xmlStart {
						esDepth := 1
						for esDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if esDepth == 1 && sc.isLocal("effectLst") {
									eff = dmlScanEffects(sc)
									continue
								}
								if sc.kind == xmlStart {
									esDepth++
								}
							case xmlEnd:
								esDepth--
							}
						}
					}
					effects = append(effects, eff)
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
	}
	if len(lines) > 0 {
		dst.LineStyles = lines
	}
	if len(effects) > 0 {
		dst.EffectStyles = effects
	}
	if len(bgFills) > 0 {
		dst.BgFillStyles = bgFills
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
		spec.Kind = dmlColorSRGB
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
	s = strings.TrimSpace(strings.TrimPrefix(s, "#"))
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

// parseDMLPercentBytes 将ECMA-376千分之百分数整数或带%字面量解析为[0,1]比例
// 入参: b 百分比属性值字节切片
// 返回: float64 归一化比例值, bool 是否解析成功
func parseDMLPercentBytes(b []byte) (float64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	if b[len(b)-1] == '%' {
		v, err := strconv.ParseFloat(string(b[:len(b)-1]), 64)
		if err != nil {
			return 0, false
		}
		return v / 100.0, true
	}
	v, err := strconv.ParseFloat(string(b), 64)
	if err != nil {
		return 0, false
	}
	return v / 100000.0, true
}

// parseDMLAngleDegBytes 将ECMA-376中1/60000度角度值解析为度数
// 入参: b 角度属性值字节切片
// 返回: float64 角度度数, bool 是否解析成功
func parseDMLAngleDegBytes(b []byte) (float64, bool) {
	v, ok := parseFloatBytes(b)
	if !ok {
		return 0, false
	}
	return v / 60000.0, true
}

// clamp01 将浮点数值夹紧至[0,1]闭区间
// 入参: v 待夹紧浮点数值
// 返回: float64 夹紧后的[0,1]数值
func clamp01(v float64) float64 {
	if v <= 0 {
		return 0
	}
	if v >= 1 {
		return 1
	}
	return v
}

// mod360 将角度规范化至[0,360)区间
// 入参: deg 任意角度度数
// 返回: float64 规范化后的[0,360)角度值
func mod360(deg float64) float64 {
	m := math.Mod(deg, 360.0)
	if m < 0 {
		m += 360.0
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

// applyDMLColorMods 按声明顺序依次对颜色执行ECMA-376修饰链计算
// 入参: c 基础颜色值, mods 有序颜色修饰算子切片
// 返回: gfxgo.Color 修饰后的颜色值
func applyDMLColorMods(c gfxgo.Color, mods []dmlColorMod) gfxgo.Color {
	if len(mods) == 0 {
		return c
	}
	r, g, b, a := float64(c.R), float64(c.G), float64(c.B), float64(c.A)
	for _, m := range mods {
		switch m.Kind {
		case dmlModAlpha:
			a = clamp01(m.Value)
		case dmlModAlphaMod:
			a = clamp01(a * m.Value)
		case dmlModAlphaOff:
			a = clamp01(a + m.Value)
		case dmlModTint:
			t := clamp01(m.Value)
			r = clamp01(linearToSRGBChannel(srgbToLinearChannel(r)*t + (1.0 - t)))
			g = clamp01(linearToSRGBChannel(srgbToLinearChannel(g)*t + (1.0 - t)))
			b = clamp01(linearToSRGBChannel(srgbToLinearChannel(b)*t + (1.0 - t)))
		case dmlModShade:
			sh := clamp01(m.Value)
			r = clamp01(linearToSRGBChannel(srgbToLinearChannel(r) * sh))
			g = clamp01(linearToSRGBChannel(srgbToLinearChannel(g) * sh))
			b = clamp01(linearToSRGBChannel(srgbToLinearChannel(b) * sh))
		case dmlModLum:
			h, s, _ := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(h, s, clamp01(m.Value))
		case dmlModLumMod:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(h, s, clamp01(l*m.Value))
		case dmlModLumOff:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(h, s, clamp01(l+m.Value))
		case dmlModSat:
			h, _, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(h, clamp01(m.Value), l)
		case dmlModSatMod:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(h, clamp01(s*m.Value), l)
		case dmlModSatOff:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(h, clamp01(s+m.Value), l)
		case dmlModHue:
			_, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(mod360(m.Value), s, l)
		case dmlModHueMod:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(mod360(h*m.Value), s, l)
		case dmlModHueOff:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(mod360(h+m.Value), s, l)
		case dmlModComp:
			h, s, l := srgbToHSL(r, g, b)
			r, g, b = hslToSRGB(mod360(h+180.0), s, l)
		case dmlModInv:
			r, g, b = clamp01(1.0-r), clamp01(1.0-g), clamp01(1.0-b)
		case dmlModGray:
			y := clamp01(0.2126*r + 0.7152*g + 0.0722*b)
			r, g, b = y, y, y
		case dmlModRed:
			r = clamp01(m.Value)
		case dmlModRedMod:
			r = clamp01(r * m.Value)
		case dmlModRedOff:
			r = clamp01(r + m.Value)
		case dmlModGreen:
			g = clamp01(m.Value)
		case dmlModGreenMod:
			g = clamp01(g * m.Value)
		case dmlModGreenOff:
			g = clamp01(g + m.Value)
		case dmlModBlue:
			b = clamp01(m.Value)
		case dmlModBlueMod:
			b = clamp01(b * m.Value)
		case dmlModBlueOff:
			b = clamp01(b + m.Value)
		case dmlModGamma:
			r = clamp01(linearToSRGBChannel(r))
			g = clamp01(linearToSRGBChannel(g))
			b = clamp01(linearToSRGBChannel(b))
		case dmlModInvGamma:
			r = clamp01(srgbToLinearChannel(r))
			g = clamp01(srgbToLinearChannel(g))
			b = clamp01(srgbToLinearChannel(b))
		}
	}
	return gfxgo.Color{R: float32(r), G: float32(g), B: float32(b), A: float32(a)}
}

// MarshalXMLBytes 将Theme序列化为标准DrawingML theme.xml字节切片（含RawXML时保真更新clrScheme与fontScheme）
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
		out := bytes.Clone(t.RawXML)
		if t.Name != "" {
			out = updateThemeRootNameAttr(out, t.Name)
		}
		replacedClr := false
		out, replacedClr = replaceThemeElementsChild(out, "clrScheme", func(pfx string) []byte {
			return buildThemeColorSchemeXML(pfx, t.Colors)
		})
		replacedFont := false
		out, replacedFont = replaceThemeElementsChild(out, "fontScheme", func(pfx string) []byte {
			return buildThemeFontSchemeXML(pfx, t.Fonts)
		})
		if replacedClr || replacedFont {
			return out, nil
		}
	}
	buf := make([]byte, 0, 4096)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `"><a:themeElements>`...)
	buf = append(buf, buildThemeColorSchemeXML("a", t.Colors)...)
	buf = append(buf, buildThemeFontSchemeXML("a", t.Fonts)...)
	buf = append(buf, buildDefaultThemeFmtSchemeXML()...)
	buf = append(buf, `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`...)
	return buf, nil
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
	case dmlColorHSL:
		r, g, b := hslToSRGB(spec.HSL[0], spec.HSL[1], spec.HSL[2])
		base = gfxgo.Color{R: float32(r), G: float32(g), B: float32(b), A: 1}
	case dmlColorPreset:
		rgb, ok := dmlPresetColors[strings.ToLower(spec.Preset)]
		if !ok {
			return gfxgo.Color{}, false
		}
		base = rgb8Color(rgb[0], rgb[1], rgb[2])
	case dmlColorSystem:
		if spec.HasLast {
			if c, ok := parseHexRGB(spec.LastClr); ok {
				base = c
			} else if rgb, ok := dmlSystemColors[strings.ToLower(spec.SysName)]; ok {
				base = rgb8Color(rgb[0], rgb[1], rgb[2])
			} else {
				base = gfxgo.Black
			}
		} else if rgb, ok := dmlSystemColors[strings.ToLower(spec.SysName)]; ok {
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
	switch strings.ToLower(strings.TrimSpace(slot)) {
	case "+mj-lt", "majorhansi", "majorascii":
		fc, defaultKind, explicitLatin = src.MajorFont, "latin", true
	case "+mn-lt", "minorhansi", "minorascii":
		fc, defaultKind, explicitLatin = src.MinorFont, "latin", true
	case "+mj-ea", "majoreastasia":
		fc, defaultKind = src.MajorFont, "ea"
	case "+mn-ea", "minoreastasia":
		fc, defaultKind = src.MinorFont, "ea"
	case "+mj-cs", "majorbidi":
		fc, defaultKind = src.MajorFont, "cs"
	case "+mn-cs", "minorbidi":
		fc, defaultKind = src.MinorFont, "cs"
	case "major":
		fc, defaultKind = src.MajorFont, "latin"
	case "minor":
		fc, defaultKind = src.MinorFont, "latin"
	default:
		return slot
	}
	rawLang := strings.TrimSpace(lang)
	lowLang := strings.ToLower(rawLang)
	if !explicitLatin {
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
		} else if rawLang != "" && lowLang != "latin" && lowLang != "ea" && lowLang != "cs" {
			if tf := lookupThemeCollectionScript(fc, rawLang); tf != "" {
				return tf
			}
		}
		if lowLang == "ea" || lowLang == "cs" || lowLang == "latin" {
			defaultKind = lowLang
		}
	}
	switch defaultKind {
	case "ea":
		if fc.EA != "" {
			return fc.EA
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
		if fc.CS != "" {
			return fc.CS
		}
		return fc.Latin
	default:
		if fc.Latin != "" {
			return fc.Latin
		}
		if fc.EA != "" {
			return fc.EA
		}
		return fc.CS
	}
}
