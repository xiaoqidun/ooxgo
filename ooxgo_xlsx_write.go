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
	"context"
	"encoding/base64"
	"fmt"
	"io"
	"math"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// XLSX写出使用的ECMA-376命名空间、自定义格式起始编号与内置主题XML常量
const (
	xlsxNSMain            = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
	xlsxNSRels            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	xlsxNSXdr             = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
	xlsxNSA               = "http://schemas.openxmlformats.org/drawingml/2006/main"
	xlsxExtURICF          = "{78C0D931-6437-407d-A8EE-F3AAD75D9E14}"
	xlsxExtURICFRuleID    = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
	xlsxCustomNumFmtStart = 164
	xlsxDefaultTheme1XML  = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">` +
		`<a:themeElements>` +
		`<a:clrScheme name="Office">` +
		`<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>` +
		`<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>` +
		`<a:dk2><a:srgbClr val="44546A"/></a:dk2>` +
		`<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>` +
		`<a:accent1><a:srgbClr val="4472C4"/></a:accent1>` +
		`<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>` +
		`<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>` +
		`<a:accent4><a:srgbClr val="FFC000"/></a:accent4>` +
		`<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>` +
		`<a:accent6><a:srgbClr val="70AD47"/></a:accent6>` +
		`<a:hlink><a:srgbClr val="0563C1"/></a:hlink>` +
		`<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>` +
		`</a:clrScheme>` +
		`<a:fontScheme name="Office">` +
		`<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="等线 Light"/></a:majorFont>` +
		`<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="等线"/></a:minorFont>` +
		`</a:fontScheme>` +
		`<a:fmtScheme name="Office">` +
		`<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
		`<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
		`<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
		`<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>` +
		`</a:fmtScheme>` +
		`</a:themeElements>` +
		`</a:theme>`
)

// XLSX写出内置格式码与未来函数_xlfn前缀反查表
var (
	xlsxBuiltinNumFmtByCode = map[string]int{
		"General":  0,
		"0":        1,
		"0.00":     2,
		"#,##0":    3,
		"#,##0.00": 4,
		"0%":       9,
		"0.00%":    10,
		"0.00E+00": 11,
		"@":        49,
	}
	xlsxXlfnFunctions = map[string]bool{
		"AGGREGATE":       true,
		"ANCHORARRAY":     true,
		"ARABIC":          true,
		"ARRAYTOTEXT":     true,
		"BASE":            true,
		"BINOM.DIST":      true,
		"BYCOL":           true,
		"BYROW":           true,
		"CEILING.MATH":    true,
		"CHISQ.DIST":      true,
		"CHISQ.DIST.RT":   true,
		"CHISQ.INV":       true,
		"CHISQ.INV.RT":    true,
		"CHOOSECOLS":      true,
		"CHOOSEROWS":      true,
		"COMBINA":         true,
		"CONCAT":          true,
		"COVARIANCE.P":    true,
		"COVARIANCE.S":    true,
		"DAYS":            true,
		"DECIMAL":         true,
		"DROP":            true,
		"EXPAND":          true,
		"FILTER":          true,
		"FLOOR.MATH":      true,
		"FORECAST.LINEAR": true,
		"FORMULATEXT":     true,
		"GROUPBY":         true,
		"HSTACK":          true,
		"IFNA":            true,
		"IFS":             true,
		"ISFORMULA":       true,
		"ISOMITTED":       true,
		"ISOWEEKNUM":      true,
		"LAMBDA":          true,
		"LET":             true,
		"MAKEARRAY":       true,
		"MAP":             true,
		"MAXIFS":          true,
		"MINIFS":          true,
		"MODE.SNGL":       true,
		"NORM.DIST":       true,
		"NORM.INV":        true,
		"NORM.S.DIST":     true,
		"NORM.S.INV":      true,
		"NUMBERVALUE":     true,
		"PERCENTILE.EXC":  true,
		"PERCENTILE.INC":  true,
		"PERCENTOF":       true,
		"PERCENTRANK.EXC": true,
		"PERCENTRANK.INC": true,
		"PIVOTBY":         true,
		"POISSON.DIST":    true,
		"QUARTILE.EXC":    true,
		"QUARTILE.INC":    true,
		"RANDARRAY":       true,
		"RANK.AVG":        true,
		"RANK.EQ":         true,
		"REDUCE":          true,
		"REGEXEXTRACT":    true,
		"REGEXREPLACE":    true,
		"REGEXTEST":       true,
		"SCAN":            true,
		"SEQUENCE":        true,
		"SHEET":           true,
		"SHEETS":          true,
		"SINGLE":          true,
		"SORT":            true,
		"SORTBY":          true,
		"STDEV.P":         true,
		"STDEV.S":         true,
		"SWITCH":          true,
		"T.DIST":          true,
		"T.DIST.2T":       true,
		"T.DIST.RT":       true,
		"T.INV":           true,
		"T.INV.2T":        true,
		"TAKE":            true,
		"TEXTAFTER":       true,
		"TEXTBEFORE":      true,
		"TEXTJOIN":        true,
		"TEXTSPLIT":       true,
		"TOCOL":           true,
		"TOROW":           true,
		"TRIMRANGE":       true,
		"UNICHAR":         true,
		"UNICODE":         true,
		"UNIQUE":          true,
		"VALUETOTEXT":     true,
		"VAR.P":           true,
		"VAR.S":           true,
		"VSTACK":          true,
		"WRAPCOLS":        true,
		"WRAPROWS":        true,
		"XLOOKUP":         true,
		"XMATCH":          true,
		"XOR":             true,
	}
	xlsxDefaultMeasureOnce  sync.Once
	xlsxDefaultMeasureFonts *fontCatalog
	xlsxFallbackPNG         = []byte{
		0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d,
		0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
		0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4, 0x89, 0x00, 0x00, 0x00,
		0x12, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x00, 0x05, 0x00, 0xfa, 0xff,
		0x02, 0x00, 0x00, 0x00, 0x00, 0x03, 0x00, 0x00, 0x0f, 0x00, 0x03, 0x42,
		0xa7, 0xf5, 0x0e, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
		0x42, 0x60, 0x82,
	}
	xlsxSheetNameReplacer  = strings.NewReplacer("\\", "_", "/", "_", "?", "_", "*", "_", "[", "(", "]", ")", ":", "_")
	xlsxSkipChartSheetRels = map[string]bool{
		xlsxRelDrawing:    true,
		relTypeVMLDrawing: true,
	}
	xlsxSkipWorksheetRels = map[string]bool{
		xlsxRelDrawing:          true,
		relTypeVMLDrawing:       true,
		relTypeComments:         true,
		xlsxRelThreadedComments: true,
		relTypeTable:            true,
		relTypeHyperlink:        true,
		relTypeImage:            true,
	}
)

// xlsxSSItem 保存共享字符串待写出条目（纯文本或富文本片段序列）
type xlsxSSItem struct {
	plain string
	runs  []CellRichRun
}

// xlsxSSBuilder 维护xl/sharedStrings.xml的去重共享字符串表构建状态（支持富文本去重）
type xlsxSSBuilder struct {
	items []xlsxSSItem
	index map[string]int
	total int
}

// xlsxFontKey 表示styles.xml字体表的可比较去重键
type xlsxFontKey struct {
	family         string
	scheme         string
	sizeTent       int
	bold           bool
	italic         bool
	underline      bool
	underlineStyle string
	strikeout      bool
	vertAlign      string
	colorHex       string
}

// xlsxFillEntry 保存styles.xml中的纯色、图案或渐变填充写出条目
type xlsxFillEntry struct {
	pattern string
	fgHex   string
	bgHex   string
	grad    *CellGradientFill
}

// xlsxBorderSideKey 表示单个边框方向的线型与颜色去重键
type xlsxBorderSideKey struct {
	style    string
	colorHex string
}

// xlsxBorderKey 表示styles.xml四边与对角线边框表的可比较去重键
type xlsxBorderKey struct {
	sides    [4]xlsxBorderSideKey
	diagonal xlsxBorderSideKey
	diagUp   bool
	diagDown bool
}

// xlsxXfKey 表示styles.xml cellXfs样式组合的可比较去重键
type xlsxXfKey struct {
	numFmtID     int
	fontID       int
	fillID       int
	borderID     int
	hAlign       string
	vAlign       string
	wrapText     bool
	textRot      int
	indent       int
	shrinkToFit  bool
	readingOrder int
	hasLocked    bool
	locked       bool
	hasHidden    bool
	hidden       bool
	isCheckbox   bool
}

// xlsxCustomNumFmt 表示待写入styles.xml的自定义数字格式条目
type xlsxCustomNumFmt struct {
	id   int
	code string
}

// xlsxStyleBuilder 动态去重收集字体、填充、边框、格式、dxfs与cellXfs并生成xl/styles.xml
type xlsxStyleBuilder struct {
	nextNumFmtID int
	customFmts   []xlsxCustomNumFmt
	numFmtIndex  map[string]int
	fonts        []xlsxFontKey
	fontIndex    map[xlsxFontKey]int
	fills        []xlsxFillEntry
	fillIndex    map[string]int
	borders      []xlsxBorderKey
	borderIndex  map[xlsxBorderKey]int
	xfs          []xlsxXfKey
	xfIndex      map[xlsxXfKey]int
	dxfs         []ConditionalFormatStyle
	dxfIndex     map[string]int
	hasCheckbox  bool
}

// xlsxColWriteEntry 表示按列号升序排列并可合并区间的列宽、隐藏状态与样式写出条目
type xlsxColWriteEntry struct {
	minCol   int
	maxCol   int
	width    float64
	hasWidth bool
	hidden   bool
	styleID  int
	outline  int
}

// xlsxX14DataBarItem 记录待写入工作表x14扩展列表的增强数据条规则与唯一标识
type xlsxX14DataBarItem struct {
	sqRef string
	rule  ConditionalFormatRule
	id    string
}

// xlsxSheetRelBuild 保存单个工作表写出过程中分配的关系ID、内嵌图片vm与动态数组cm索引集合
type xlsxSheetRelBuild struct {
	drawingRID         string
	legacyDrawingRID   string
	legacyDrawingHFRID string
	bgPicRID           string
	tableRIDs          []string
	linkRIDs           map[xlsxMergeKey]string
	cellVMs            map[xlsxMergeKey]int
	cellCMs            map[xlsxMergeKey]int
}

// xlsxRichImageWriteItem 记录待写入xl/richData/的单元格内嵌图片条目与媒体路径
type xlsxRichImageWriteItem struct {
	mediaTarget string
	alt         string
}

// xlsxDrawImageRIDs 记录单张绘图图片的主位图关系ID与可选SVG矢量关系ID
type xlsxDrawImageRIDs struct {
	mainRID string
	svgRID  string
}

// SheetAutoFitOptions 配置工作表自动列宽计算的最小宽度、最大宽度、留白边距与跨列合并参与开关
// MinWidthPt、MaxWidthPt与PaddingPt单位均为pt，MaxWidthPt<=0表示不限制最大列宽
type SheetAutoFitOptions struct {
	MinWidthPt    float64
	MaxWidthPt    float64
	PaddingPt     float64
	IncludeMerged bool
}

// xlsxAutoFitCtx 缓存自动列宽单次计算共享的字体目录、基准字体、历法与边界配置
type xlsxAutoFitCtx struct {
	fonts    *fontCatalog
	defLatin string
	defEA    string
	defCS    string
	defFS    float64
	date1904 bool
	minW     float64
	maxWLim  float64
	pad      float64
}

// NewWorkbook 创建包含默认应用属性的新空白XLSX工作簿
// 返回: *Workbook 空白工作簿实例
func NewWorkbook() *Workbook {
	return &Workbook{
		Properties: DocProperties{
			Application: "ooxgo",
		},
	}
}

// xlsxNewSSBuilder 创建空的共享字符串去重构建器
// 返回: *xlsxSSBuilder 共享字符串构建器
func xlsxNewSSBuilder() *xlsxSSBuilder {
	return &xlsxSSBuilder{
		index: make(map[string]int),
	}
}

// xlsxNewStyleBuilder 创建符合Excel 16内置索引约定并保留工作簿Normal基准字体的样式表构建器
// 入参: normalFamily 基准字体名称, normalScheme 基准字体主题槽位, normalSizePt 基准字号磅值
// 返回: *xlsxStyleBuilder 样式表构建器
func xlsxNewStyleBuilder(normalFamily, normalScheme string, normalSizePt float64) *xlsxStyleBuilder {
	b := &xlsxStyleBuilder{
		nextNumFmtID: xlsxCustomNumFmtStart,
		numFmtIndex:  make(map[string]int),
		fontIndex:    make(map[xlsxFontKey]int),
		fillIndex:    make(map[string]int),
		borderIndex:  make(map[xlsxBorderKey]int),
		xfIndex:      make(map[xlsxXfKey]int),
		dxfIndex:     make(map[string]int),
	}
	fam := strings.TrimSpace(normalFamily)
	if fam == "" {
		fam = "Calibri"
	}
	sz := normalSizePt
	if sz <= 0 {
		sz = xlsxDefaultFontSizePt
	}
	defFont := xlsxFontKey{
		family:   fam,
		scheme:   strings.ToLower(strings.TrimSpace(normalScheme)),
		sizeTent: int(math.Round(sz * 10.0)),
	}
	b.fonts = append(b.fonts, defFont)
	b.fontIndex[defFont] = 0
	b.fills = append(b.fills, xlsxFillEntry{pattern: "none"}, xlsxFillEntry{pattern: "gray125"})
	b.fillIndex["p:none::"] = 0
	b.fillIndex["p:gray125::"] = 1
	var emptyBorder xlsxBorderKey
	b.borders = append(b.borders, emptyBorder)
	b.borderIndex[emptyBorder] = 0
	var defXf xlsxXfKey
	b.xfs = append(b.xfs, defXf)
	b.xfIndex[defXf] = 0
	return b
}

// xlsxColorToARGBHex 将非预乘gfxgo.Color格式化为8位大写AARRGGBB字符串
// 入参: c 待转换颜色值
// 返回: string 8位大写AARRGGBB十六进制字符串
func xlsxColorToARGBHex(c gfxgo.Color) string {
	a := uint8(math.Round(clamp01(float64(c.A)) * 255.0))
	if a == 0 && (c.R > 0 || c.G > 0 || c.B > 0) {
		a = 255
	}
	r := uint8(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255.0))
	const hex = "0123456789ABCDEF"
	var out [8]byte
	out[0] = hex[a>>4]
	out[1] = hex[a&0x0F]
	out[2] = hex[r>>4]
	out[3] = hex[r&0x0F]
	out[4] = hex[g>>4]
	out[5] = hex[g&0x0F]
	out[6] = hex[b>>4]
	out[7] = hex[b&0x0F]
	return string(out[:])
}

// xlsxFormatFloatTrim 按指定小数位格式化浮点数并去除尾部多余零
// 入参: v 浮点数值, prec 保留小数位数
// 返回: string 去除尾部零后的数字字符串
func xlsxFormatFloatTrim(v float64, prec int) string {
	s := strconv.FormatFloat(v, 'f', prec, 64)
	if strings.ContainsRune(s, '.') {
		s = strings.TrimRight(s, "0")
		s = strings.TrimRight(s, ".")
	}
	if s == "-0" {
		return "0"
	}
	return s
}

// xlsxAppendXStringXML 将字符串按ST_Xstring编码后进行XML转义并追加至缓冲区
// 入参: buf 目标字节缓冲, s 原始字符串
// 返回: []byte 追加编码并转义后的字节切片
func xlsxAppendXStringXML(buf []byte, s string) []byte {
	return appendXMLEscaped(buf, encodeXString(s))
}

// xlsxSanitizeSheetName 规范化工作表名称以符合Excel 31字符与非法符号约束
// 入参: name 原始工作表名称, idx 工作表零基序号
// 返回: string 规范化后的合法工作表名称
func xlsxSanitizeSheetName(name string, idx int) string {
	cleaned := strings.TrimSpace(name)
	cleaned = xlsxSheetNameReplacer.Replace(cleaned)
	cleaned = strings.Trim(cleaned, "'")
	if cleaned == "" {
		return "Sheet" + strconv.Itoa(idx+1)
	}
	runes := []rune(cleaned)
	if len(runes) > 31 {
		cleaned = string(runes[:31])
	}
	return cleaned
}

// xlsxDeduplicateSheetNames 为工作表指针列表生成唯一且无二次冲突的规范名称切片
// 入参: sheets 工作表指针切片
// 返回: []string 唯一规范工作表名称切片
func xlsxDeduplicateSheetNames(sheets []*Sheet) []string {
	used := make(map[string]bool, len(sheets))
	names := make([]string, len(sheets))
	for i, sh := range sheets {
		raw := ""
		if sh != nil {
			raw = sh.Name
		}
		base := xlsxSanitizeSheetName(raw, i)
		cand := base
		for seq := 2; used[strings.ToLower(cand)]; seq++ {
			suffix := strconv.Itoa(seq)
			runes := []rune(base)
			if len(runes)+len(suffix) > 31 {
				runes = runes[:31-len(suffix)]
			}
			cand = string(runes) + suffix
		}
		used[strings.ToLower(cand)] = true
		names[i] = cand
	}
	return names
}

// xlsxMatchPaperSize 按纸张宽高磅值匹配标准ECMA-376 paperSize编号与是否精确命中
// 入参: w 纸张宽度（单位pt）, h 纸张高度（单位pt）
// 返回: int 匹配的标准paperSize编号, bool 是否精确命中标准尺寸
func xlsxMatchPaperSize(w, h float64) (int, bool) {
	if w <= 0 || h <= 0 {
		return 9, true
	}
	pw, ph := w, h
	if pw > ph {
		pw, ph = ph, pw
	}
	bestID := 9
	bestDiff := 1e9
	for id, dims := range xlsxPaperSizes {
		if id == 10 {
			continue
		}
		dw, dh := dims[0], dims[1]
		if dw > dh {
			dw, dh = dh, dw
		}
		diff := math.Abs(dw-pw) + math.Abs(dh-ph)
		if diff < bestDiff {
			bestDiff = diff
			bestID = id
		}
	}
	if bestDiff <= 4.0 {
		return bestID, true
	}
	return 9, false
}

// xlsxWriteRichRunsXML 序列化富文本片段列表为<r><rPr>...</rPr><t>...</t></r>序列
// 入参: buf 目标字节缓冲, runs 富文本片段切片
// 返回: []byte 追加富文本XML后的字节切片
func xlsxWriteRichRunsXML(buf []byte, runs []CellRichRun) []byte {
	for _, r := range runs {
		buf = append(buf, `<r>`...)
		hasPr := r.FontFamily != "" || r.FontSize > 0 || r.Bold || r.Italic || r.Underline || r.Strikeout || r.VertAlign != "" || r.Color != nil
		if hasPr {
			buf = append(buf, `<rPr>`...)
			if r.Bold {
				buf = append(buf, `<b/>`...)
			}
			if r.Italic {
				buf = append(buf, `<i/>`...)
			}
			if r.Strikeout {
				buf = append(buf, `<strike/>`...)
			}
			if r.Underline {
				if r.UnderlineStyle != "" && r.UnderlineStyle != "single" {
					buf = append(buf, `<u val="`...)
					buf = appendXMLEscaped(buf, r.UnderlineStyle)
					buf = append(buf, `"/>`...)
				} else {
					buf = append(buf, `<u/>`...)
				}
			}
			if r.VertAlign != "" && r.VertAlign != "baseline" {
				buf = append(buf, `<vertAlign val="`...)
				buf = appendXMLEscaped(buf, r.VertAlign)
				buf = append(buf, `"/>`...)
			}
			if r.FontSize > 0 {
				buf = append(buf, `<sz val="`...)
				buf = append(buf, xlsxFormatFloatTrim(r.FontSize, 1)...)
				buf = append(buf, `"/>`...)
			}
			if r.Color != nil {
				buf = append(buf, `<color rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(*r.Color)...)
				buf = append(buf, `"/>`...)
			}
			if r.FontFamily != "" {
				buf = append(buf, `<rFont val="`...)
				buf = appendXMLEscaped(buf, r.FontFamily)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</rPr>`...)
		}
		enc := encodeXString(r.Text)
		buf = append(buf, `<t`...)
		if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
			buf = append(buf, ` xml:space="preserve"`...)
		}
		buf = append(buf, '>')
		buf = appendXMLEscaped(buf, enc)
		buf = append(buf, `</t></r>`...)
	}
	return buf
}

// xlsxResolveProtectionHash 当明文口令非空且未预置哈希时自动派生Agile SHA-512保护哈希与经典XOR摘要
// 入参: password 明文保护口令字节切片, ph 已有保护哈希配置
// 返回: ProtectionHash 解析或派生后的保护哈希
func xlsxResolveProtectionHash(password []byte, ph ProtectionHash) ProtectionHash {
	if len(ph.Hash) > 0 || ph.LegacyXOR != 0 || len(password) == 0 {
		return ph
	}
	gen, err := hashProtectionPassword(password, "SHA-512", offCryptoDefaultSpinCount)
	if err != nil {
		return ProtectionHash{LegacyXOR: legacyXORPasswordHash(password)}
	}
	return gen
}

// xlsxAppendProtectionHashAttrs 向XML元素缓冲追加Agile迭代口令哈希或经典16位XOR口令属性
// 入参: buf 目标字节缓冲, ph 保护哈希配置, algAttr 算法名属性名, hashAttr 哈希值属性名, saltAttr 盐值属性名, spinAttr 迭代次数属性名, legacyAttr 经典XOR口令属性名
// 返回: []byte 追加口令属性后的字节切片
func xlsxAppendProtectionHashAttrs(buf []byte, ph ProtectionHash, algAttr, hashAttr, saltAttr, spinAttr, legacyAttr string) []byte {
	if len(ph.Hash) > 0 {
		alg := ph.Algorithm
		if alg == "" {
			alg = "SHA-512"
		}
		buf = append(buf, ' ')
		buf = append(buf, algAttr...)
		buf = append(buf, `="`...)
		buf = appendXMLEscaped(buf, alg)
		buf = append(buf, `" `...)
		buf = append(buf, hashAttr...)
		buf = append(buf, `="`...)
		buf = append(buf, base64.StdEncoding.EncodeToString(ph.Hash)...)
		buf = append(buf, `" `...)
		buf = append(buf, saltAttr...)
		buf = append(buf, `="`...)
		buf = append(buf, base64.StdEncoding.EncodeToString(ph.Salt)...)
		buf = append(buf, `" `...)
		buf = append(buf, spinAttr...)
		buf = append(buf, `="`...)
		buf = strconv.AppendInt(buf, int64(ph.SpinCount), 10)
		buf = append(buf, '"')
	} else if ph.LegacyXOR != 0 {
		buf = append(buf, ' ')
		buf = append(buf, legacyAttr...)
		buf = append(buf, `="`...)
		buf = append(buf, fmt.Sprintf("%04X", ph.LegacyXOR)...)
		buf = append(buf, '"')
	}
	return buf
}

// xlsxAppendSheetProtectionXML 按ECMA-376§18.3.1.85规范将SheetProtection序列化为标准<sheetProtection/>标签
// 入参: buf 目标字节缓冲, prot 工作表保护配置指针
// 返回: []byte 追加保护标签后的字节切片
func xlsxAppendSheetProtectionXML(buf []byte, prot *SheetProtection) []byte {
	if prot == nil {
		return buf
	}
	ph := xlsxResolveProtectionHash(prot.Password, prot.Hash)
	buf = append(buf, `<sheetProtection`...)
	buf = xlsxAppendProtectionHashAttrs(buf, ph, "algorithmName", "hashValue", "saltValue", "spinCount", "password")
	appendOneWhenTrue := func(attr string, val bool) {
		if val {
			buf = append(buf, ' ')
			buf = append(buf, attr...)
			buf = append(buf, `="1"`...)
		}
	}
	appendZeroWhenAllow := func(attr string, allow bool) {
		if allow {
			buf = append(buf, ' ')
			buf = append(buf, attr...)
			buf = append(buf, `="0"`...)
		}
	}
	appendOneWhenDeny := func(attr string, allow bool) {
		if !allow {
			buf = append(buf, ' ')
			buf = append(buf, attr...)
			buf = append(buf, `="1"`...)
		}
	}
	appendOneWhenTrue("sheet", prot.Sheet)
	appendOneWhenTrue("objects", prot.Objects)
	appendOneWhenTrue("scenarios", prot.Scenarios)
	appendZeroWhenAllow("formatCells", prot.FormatCells)
	appendZeroWhenAllow("formatColumns", prot.FormatColumns)
	appendZeroWhenAllow("formatRows", prot.FormatRows)
	appendZeroWhenAllow("insertColumns", prot.InsertColumns)
	appendZeroWhenAllow("insertRows", prot.InsertRows)
	appendZeroWhenAllow("insertHyperlinks", prot.InsertHyperlinks)
	appendZeroWhenAllow("deleteColumns", prot.DeleteColumns)
	appendZeroWhenAllow("deleteRows", prot.DeleteRows)
	appendOneWhenDeny("selectLockedCells", prot.SelectLockedCells)
	appendZeroWhenAllow("sort", prot.Sort)
	appendZeroWhenAllow("autoFilter", prot.AutoFilter)
	appendZeroWhenAllow("pivotTables", prot.PivotTables)
	appendOneWhenDeny("selectUnlockedCells", prot.SelectUnlockedCells)
	return append(buf, `/>`...)
}

// xlsxDataValidationIsCrossSheet 判断数据验证规则的公式是否包含跨工作表引用
// 入参: dv 数据验证规则
// 返回: bool 是否包含跨表引用
func xlsxDataValidationIsCrossSheet(dv DataValidation) bool {
	return strings.ContainsRune(dv.Formula1, '!') || strings.ContainsRune(dv.Formula2, '!')
}

// xlsxNormalizeDataValidations 规范化数据验证规则的SqRef并返回有效规则切片
// 入参: dvs 原始数据验证规则切片
// 返回: []DataValidation 规范化后的有效验证规则切片
func xlsxNormalizeDataValidations(dvs []DataValidation) []DataValidation {
	var valid []DataValidation
	for _, dv := range dvs {
		sq := strings.TrimSpace(dv.SqRef)
		if sq == "" && len(dv.Ranges) > 0 {
			parts := make([]string, len(dv.Ranges))
			for i, r := range dv.Ranges {
				parts[i] = xlsxFormatRangeRef(r)
			}
			sq = strings.Join(parts, " ")
		}
		if sq == "" {
			continue
		}
		dv.SqRef = sq
		valid = append(valid, dv)
	}
	return valid
}

// xlsxAppendDataValidationsXML 将工作表数据验证规则切片序列化为标准<dataValidations>节点
// 入参: buf 目标字节缓冲, dvs 数据验证规则切片
// 返回: []byte 追加数据验证XML后的字节切片
func xlsxAppendDataValidationsXML(buf []byte, dvs []DataValidation) []byte {
	valid := xlsxNormalizeDataValidations(dvs)
	if len(valid) == 0 {
		return buf
	}
	buf = append(buf, `<dataValidations count="`...)
	buf = strconv.AppendInt(buf, int64(len(valid)), 10)
	buf = append(buf, `">`...)
	for _, dv := range valid {
		buf = append(buf, `<dataValidation`...)
		if dv.Type != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, dv.Type)
			buf = append(buf, '"')
		}
		if dv.Operator != "" {
			buf = append(buf, ` operator="`...)
			buf = appendXMLEscaped(buf, dv.Operator)
			buf = append(buf, '"')
		}
		if dv.ErrorStyle != "" && !strings.EqualFold(dv.ErrorStyle, "stop") {
			buf = append(buf, ` errorStyle="`...)
			buf = appendXMLEscaped(buf, dv.ErrorStyle)
			buf = append(buf, '"')
		}
		if dv.AllowBlank {
			buf = append(buf, ` allowBlank="1"`...)
		}
		if strings.EqualFold(dv.Type, "list") && !dv.ShowDropDown {
			buf = append(buf, ` showDropDown="1"`...)
		}
		if dv.ShowInputMessage {
			buf = append(buf, ` showInputMessage="1"`...)
		}
		if dv.ShowErrorMessage {
			buf = append(buf, ` showErrorMessage="1"`...)
		}
		if dv.ErrorTitle != "" {
			buf = append(buf, ` errorTitle="`...)
			buf = xlsxAppendXStringXML(buf, dv.ErrorTitle)
			buf = append(buf, '"')
		}
		if dv.Error != "" {
			buf = append(buf, ` error="`...)
			buf = xlsxAppendXStringXML(buf, dv.Error)
			buf = append(buf, '"')
		}
		if dv.PromptTitle != "" {
			buf = append(buf, ` promptTitle="`...)
			buf = xlsxAppendXStringXML(buf, dv.PromptTitle)
			buf = append(buf, '"')
		}
		if dv.Prompt != "" {
			buf = append(buf, ` prompt="`...)
			buf = xlsxAppendXStringXML(buf, dv.Prompt)
			buf = append(buf, '"')
		}
		buf = append(buf, ` sqref="`...)
		buf = appendXMLEscaped(buf, dv.SqRef)
		buf = append(buf, '"')
		if dv.Formula1 == "" && dv.Formula2 == "" {
			buf = append(buf, `/>`...)
			continue
		}
		buf = append(buf, '>')
		if dv.Formula1 != "" {
			buf = append(buf, `<formula1>`...)
			buf = xlsxAppendXStringXML(buf, dv.Formula1)
			buf = append(buf, `</formula1>`...)
		}
		if dv.Formula2 != "" {
			buf = append(buf, `<formula2>`...)
			buf = xlsxAppendXStringXML(buf, dv.Formula2)
			buf = append(buf, `</formula2>`...)
		}
		buf = append(buf, `</dataValidation>`...)
	}
	return append(buf, `</dataValidations>`...)
}

// xlsxAppendSheetExtLstXML 统一合并写出工作表<extLst>（包含x14增强数据条、x14迷你图与跨表x14数据验证扩展）
// 入参: buf 目标字节缓冲, groups 迷你图分组切片, dvs 数据验证规则切片, x14Bars 增强数据条扩展条目切片
// 返回: []byte 追加扩展列表XML后的字节切片
func xlsxAppendSheetExtLstXML(buf []byte, groups []SparklineGroup, dvs []DataValidation, x14Bars []xlsxX14DataBarItem) []byte {
	hasSparklines := false
	for _, g := range groups {
		if len(g.Sparklines) > 0 {
			hasSparklines = true
			break
		}
	}
	var crossDVs []DataValidation
	for _, dv := range xlsxNormalizeDataValidations(dvs) {
		if xlsxDataValidationIsCrossSheet(dv) {
			crossDVs = append(crossDVs, dv)
		}
	}
	if !hasSparklines && len(crossDVs) == 0 && len(x14Bars) == 0 {
		return buf
	}
	buf = append(buf, `<extLst>`...)
	if len(x14Bars) > 0 {
		buf = append(buf, `<ext uri="`+xlsxExtURICF+`" xmlns:x14="`+xlsxNSX14+`"><x14:conditionalFormattings>`...)
		for _, item := range x14Bars {
			rl := item.rule
			buf = append(buf, `<x14:conditionalFormatting xmlns:xm="`+xlsxNSXM+`"><x14:cfRule type="dataBar" id="`...)
			buf = appendXMLEscaped(buf, item.id)
			buf = append(buf, `"><x14:dataBar`...)
			if rl.DataBarMinLen > 0 {
				buf = append(buf, ` minLength="`...)
				buf = strconv.AppendInt(buf, int64(rl.DataBarMinLen), 10)
				buf = append(buf, '"')
			}
			if rl.DataBarMaxLen > 0 {
				buf = append(buf, ` maxLength="`...)
				buf = strconv.AppendInt(buf, int64(rl.DataBarMaxLen), 10)
				buf = append(buf, '"')
			}
			if !rl.DataBarGradient {
				buf = append(buf, ` gradient="0"`...)
			}
			if rl.DataBarBorderColor != nil {
				buf = append(buf, ` border="1"`...)
			}
			if rl.DataBarNegColor != nil {
				buf = append(buf, ` negativeBarColorSameAsPositive="0"`...)
			}
			if rl.DataBarShowValue != nil && !*rl.DataBarShowValue {
				buf = append(buf, ` showValue="0"`...)
			}
			if rl.DataBarAxisPos != "" {
				buf = append(buf, ` axisPosition="`...)
				buf = appendXMLEscaped(buf, rl.DataBarAxisPos)
				buf = append(buf, '"')
			}
			if rl.DataBarDirection != "" {
				buf = append(buf, ` direction="`...)
				buf = appendXMLEscaped(buf, rl.DataBarDirection)
				buf = append(buf, '"')
			}
			buf = append(buf, '>')
			for _, vo := range rl.Values {
				voType := vo.Type
				if strings.EqualFold(voType, "auto_min") {
					voType = "autoMin"
				} else if strings.EqualFold(voType, "auto_max") {
					voType = "autoMax"
				}
				buf = append(buf, `<x14:cfvo type="`...)
				buf = appendXMLEscaped(buf, voType)
				buf = append(buf, '"')
				if vo.Value != "" {
					buf = append(buf, `><xm:f>`...)
					buf = xlsxAppendXStringXML(buf, vo.Value)
					buf = append(buf, `</xm:f></x14:cfvo>`...)
				} else {
					buf = append(buf, `/>`...)
				}
			}
			if len(rl.Colors) > 0 {
				buf = append(buf, `<x14:fillColor rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(rl.Colors[0])...)
				buf = append(buf, `"/>`...)
			}
			if rl.DataBarBorderColor != nil {
				buf = append(buf, `<x14:borderColor rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(*rl.DataBarBorderColor)...)
				buf = append(buf, `"/>`...)
			}
			if rl.DataBarNegColor != nil {
				buf = append(buf, `<x14:negativeFillColor rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(*rl.DataBarNegColor)...)
				buf = append(buf, `"/>`...)
			}
			if rl.DataBarAxisColor != nil {
				buf = append(buf, `<x14:axisColor rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(*rl.DataBarAxisColor)...)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</x14:dataBar></x14:cfRule><xm:sqref>`...)
			buf = appendXMLEscaped(buf, item.sqRef)
			buf = append(buf, `</xm:sqref></x14:conditionalFormatting>`...)
		}
		buf = append(buf, `</x14:conditionalFormattings></ext>`...)
	}
	if hasSparklines {
		buf = append(buf, `<ext uri="`+xlsxExtURISparklines+`" xmlns:x14="`+xlsxNSX14+`"><x14:sparklineGroups xmlns:xm="`+xlsxNSXM+`">`...)
		appendColor := func(tag string, c *gfxgo.Color) {
			if c == nil {
				return
			}
			buf = append(buf, `<x14:`...)
			buf = append(buf, tag...)
			buf = append(buf, ` rgb="`...)
			buf = append(buf, xlsxColorToARGBHex(*c)...)
			buf = append(buf, `"/>`...)
		}
		for _, g := range groups {
			if len(g.Sparklines) == 0 {
				continue
			}
			buf = append(buf, `<x14:sparklineGroup`...)
			if g.Type != "" && !strings.EqualFold(g.Type, "line") {
				buf = append(buf, ` type="`...)
				buf = appendXMLEscaped(buf, g.Type)
				buf = append(buf, '"')
			}
			if g.LineWeight > 0 {
				buf = append(buf, ` lineWeight="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.LineWeight, 2)...)
				buf = append(buf, '"')
			}
			if g.DisplayEmptyAs != "" {
				buf = append(buf, ` displayEmptyCellsAs="`...)
				buf = appendXMLEscaped(buf, g.DisplayEmptyAs)
				buf = append(buf, '"')
			}
			if g.Markers {
				buf = append(buf, ` markers="1"`...)
			}
			if g.High {
				buf = append(buf, ` high="1"`...)
			}
			if g.Low {
				buf = append(buf, ` low="1"`...)
			}
			if g.First {
				buf = append(buf, ` first="1"`...)
			}
			if g.Last {
				buf = append(buf, ` last="1"`...)
			}
			if g.Negative {
				buf = append(buf, ` negative="1"`...)
			}
			if g.DisplayXAxis {
				buf = append(buf, ` displayXAxis="1"`...)
			}
			if g.RTL {
				buf = append(buf, ` rightToLeft="1"`...)
			}
			buf = append(buf, '>')
			appendColor("colorSeries", g.SeriesColor)
			appendColor("colorNegative", g.NegativeColor)
			appendColor("colorAxis", g.AxisColor)
			appendColor("colorMarkers", g.MarkersColor)
			appendColor("colorFirst", g.FirstColor)
			appendColor("colorLast", g.LastColor)
			appendColor("colorHigh", g.HighColor)
			appendColor("colorLow", g.LowColor)
			buf = append(buf, `<x14:sparklines>`...)
			for _, sp := range g.Sparklines {
				buf = append(buf, `<x14:sparkline>`...)
				if sp.Formula != "" {
					buf = append(buf, `<xm:f>`...)
					buf = xlsxAppendXStringXML(buf, sp.Formula)
					buf = append(buf, `</xm:f>`...)
				}
				if sp.Location != "" {
					buf = append(buf, `<xm:sqref>`...)
					buf = appendXMLEscaped(buf, sp.Location)
					buf = append(buf, `</xm:sqref>`...)
				}
				buf = append(buf, `</x14:sparkline>`...)
			}
			buf = append(buf, `</x14:sparklines></x14:sparklineGroup>`...)
		}
		buf = append(buf, `</x14:sparklineGroups></ext>`...)
	}
	if len(crossDVs) > 0 {
		buf = append(buf, `<ext uri="`+xlsxExtURIDataValidations+`" xmlns:x14="`+xlsxNSX14+`"><x14:dataValidations count="`...)
		buf = strconv.AppendInt(buf, int64(len(crossDVs)), 10)
		buf = append(buf, `" xmlns:xm="`+xlsxNSXM+`">`...)
		for _, dv := range crossDVs {
			buf = append(buf, `<x14:dataValidation`...)
			if dv.Type != "" {
				buf = append(buf, ` type="`...)
				buf = appendXMLEscaped(buf, dv.Type)
				buf = append(buf, '"')
			}
			if dv.Operator != "" {
				buf = append(buf, ` operator="`...)
				buf = appendXMLEscaped(buf, dv.Operator)
				buf = append(buf, '"')
			}
			if dv.ErrorStyle != "" && !strings.EqualFold(dv.ErrorStyle, "stop") {
				buf = append(buf, ` errorStyle="`...)
				buf = appendXMLEscaped(buf, dv.ErrorStyle)
				buf = append(buf, '"')
			}
			if dv.AllowBlank {
				buf = append(buf, ` allowBlank="1"`...)
			}
			if strings.EqualFold(dv.Type, "list") && !dv.ShowDropDown {
				buf = append(buf, ` showDropDown="1"`...)
			}
			if dv.ShowInputMessage {
				buf = append(buf, ` showInputMessage="1"`...)
			}
			if dv.ShowErrorMessage {
				buf = append(buf, ` showErrorMessage="1"`...)
			}
			if dv.ErrorTitle != "" {
				buf = append(buf, ` errorTitle="`...)
				buf = xlsxAppendXStringXML(buf, dv.ErrorTitle)
				buf = append(buf, '"')
			}
			if dv.Error != "" {
				buf = append(buf, ` error="`...)
				buf = xlsxAppendXStringXML(buf, dv.Error)
				buf = append(buf, '"')
			}
			if dv.PromptTitle != "" {
				buf = append(buf, ` promptTitle="`...)
				buf = xlsxAppendXStringXML(buf, dv.PromptTitle)
				buf = append(buf, '"')
			}
			if dv.Prompt != "" {
				buf = append(buf, ` prompt="`...)
				buf = xlsxAppendXStringXML(buf, dv.Prompt)
				buf = append(buf, '"')
			}
			buf = append(buf, '>')
			if dv.Formula1 != "" {
				buf = append(buf, `<x14:formula1><xm:f>`...)
				buf = xlsxAppendXStringXML(buf, strings.TrimPrefix(strings.TrimSpace(dv.Formula1), "="))
				buf = append(buf, `</xm:f></x14:formula1>`...)
			}
			if dv.Formula2 != "" {
				buf = append(buf, `<x14:formula2><xm:f>`...)
				buf = xlsxAppendXStringXML(buf, strings.TrimPrefix(strings.TrimSpace(dv.Formula2), "="))
				buf = append(buf, `</xm:f></x14:formula2>`...)
			}
			buf = append(buf, `<xm:sqref>`...)
			buf = appendXMLEscaped(buf, dv.SqRef)
			buf = append(buf, `</xm:sqref></x14:dataValidation>`...)
		}
		buf = append(buf, `</x14:dataValidations></ext>`...)
	}
	return append(buf, `</extLst>`...)
}

// xlsxBuildWorkbookXML 生成包含文件共享、工作簿保护、活动页签、工作表清单、历法与全部定义名称的xl/workbook.xml
// 入参: sheets 工作表指针切片, names 规范化工作表名称切片, definedNames 定义名称切片, date1904 是否启用1904历法, activeSheet 默认激活的零基工作表索引, prot 工作簿保护配置, sharing 工作簿文件共享配置
// 返回: []byte 完整workbook.xml字节切片
func xlsxBuildWorkbookXML(sheets []*Sheet, names []string, definedNames []DefinedName, date1904 bool, activeSheet int, prot *WorkbookProtection, sharing *WorkbookFileSharing) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<workbook xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`">`...)
	if sharing != nil {
		ph := xlsxResolveProtectionHash(sharing.Password, sharing.Hash)
		buf = append(buf, `<fileSharing`...)
		if sharing.ReadOnlyRecommended {
			buf = append(buf, ` readOnlyRecommended="1"`...)
		}
		if sharing.UserName != "" {
			buf = append(buf, ` userName="`...)
			buf = xlsxAppendXStringXML(buf, sharing.UserName)
			buf = append(buf, '"')
		}
		buf = xlsxAppendProtectionHashAttrs(buf, ph, "algorithmName", "hashValue", "saltValue", "spinCount", "reservationPassword")
		buf = append(buf, `/>`...)
	}
	if date1904 {
		buf = append(buf, `<workbookPr date1904="1"/>`...)
	}
	if prot != nil {
		ph := xlsxResolveProtectionHash(prot.Password, prot.Hash)
		buf = append(buf, `<workbookProtection`...)
		buf = xlsxAppendProtectionHashAttrs(buf, ph, "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount", "workbookPassword")
		if prot.LockStructure {
			buf = append(buf, ` lockStructure="1"`...)
		}
		if prot.LockWindows {
			buf = append(buf, ` lockWindows="1"`...)
		}
		buf = append(buf, `/>`...)
	}
	if activeSheet < 0 || activeSheet >= len(sheets) {
		activeSheet = 0
	}
	buf = append(buf, `<bookViews><workbookView`...)
	if activeSheet > 0 {
		buf = append(buf, ` activeTab="`...)
		buf = strconv.AppendInt(buf, int64(activeSheet), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, `/></bookViews><sheets>`...)
	for i, sh := range sheets {
		buf = append(buf, `<sheet name="`...)
		buf = xlsxAppendXStringXML(buf, names[i])
		buf = append(buf, `" sheetId="`...)
		buf = strconv.AppendInt(buf, int64(i+1), 10)
		if sh != nil && sh.VeryHidden {
			buf = append(buf, `" state="veryHidden`...)
		} else if sh != nil && sh.Hidden {
			buf = append(buf, `" state="hidden`...)
		}
		buf = append(buf, `" r:id="rId`...)
		buf = strconv.AppendInt(buf, int64(i+1), 10)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</sheets>`...)
	var dnBuf []byte
	for _, dn := range definedNames {
		low := strings.ToLower(dn.Name)
		if low == "_xlnm.print_area" || low == "_xlnm.print_titles" || dn.Name == "" || dn.Formula == "" {
			continue
		}
		dnBuf = append(dnBuf, `<definedName name="`...)
		dnBuf = xlsxAppendXStringXML(dnBuf, dn.Name)
		dnBuf = append(dnBuf, '"')
		if dn.HasLocalID && dn.LocalSheetID >= 0 && dn.LocalSheetID < len(sheets) {
			dnBuf = append(dnBuf, ` localSheetId="`...)
			dnBuf = strconv.AppendInt(dnBuf, int64(dn.LocalSheetID), 10)
			dnBuf = append(dnBuf, '"')
		}
		if dn.Hidden {
			dnBuf = append(dnBuf, ` hidden="1"`...)
		}
		dnBuf = append(dnBuf, '>')
		dnBuf = xlsxAppendXStringXML(dnBuf, dn.Formula)
		dnBuf = append(dnBuf, `</definedName>`...)
	}
	for i, sh := range sheets {
		if sh == nil {
			continue
		}
		ps := xlsxNormalizePageSetup(sh.PageSetup)
		qName := xlsxQuoteSheetName(names[i])
		if len(ps.PrintAreas) > 0 {
			var areaStrs []string
			for _, pa := range ps.PrintAreas {
				sr, sc := max(0, pa.StartRow), max(0, pa.StartCol)
				er, ec := max(sr, pa.EndRow), max(sc, pa.EndCol)
				areaStrs = append(areaStrs, fmt.Sprintf("%s!$%s$%d:$%s$%d", qName, xlsxColIndexToName(sc), sr+1, xlsxColIndexToName(ec), er+1))
			}
			dnBuf = append(dnBuf, `<definedName name="_xlnm.Print_Area" localSheetId="`...)
			dnBuf = strconv.AppendInt(dnBuf, int64(i), 10)
			dnBuf = append(dnBuf, `">`...)
			dnBuf = xlsxAppendXStringXML(dnBuf, strings.Join(areaStrs, ","))
			dnBuf = append(dnBuf, `</definedName>`...)
		}
		rr0, rr1, hasRepR := xlsxParseRepeatRows(ps.RepeatRows)
		rc0, rc1, hasRepC := xlsxParseRepeatCols(ps.RepeatCols)
		if hasRepR || hasRepC {
			var parts []string
			if hasRepC {
				parts = append(parts, fmt.Sprintf("%s!$%s:$%s", qName, xlsxColIndexToName(rc0), xlsxColIndexToName(rc1)))
			}
			if hasRepR {
				parts = append(parts, fmt.Sprintf("%s!$%d:$%d", qName, rr0+1, rr1+1))
			}
			dnBuf = append(dnBuf, `<definedName name="_xlnm.Print_Titles" localSheetId="`...)
			dnBuf = strconv.AppendInt(dnBuf, int64(i), 10)
			dnBuf = append(dnBuf, `">`...)
			dnBuf = xlsxAppendXStringXML(dnBuf, strings.Join(parts, ","))
			dnBuf = append(dnBuf, `</definedName>`...)
		}
	}
	if len(dnBuf) > 0 {
		buf = append(buf, `<definedNames>`...)
		buf = append(buf, dnBuf...)
		buf = append(buf, `</definedNames>`...)
	}
	buf = append(buf, `</workbook>`...)
	return buf
}

// xlsxBuildTableXML 生成符合ECMA-376§18.5.1.2规范的xl/tables/tableN.xml超级表定义
// 入参: tbl 超级表定义, id 超级表1基编号
// 返回: []byte 超级表XML字节切片
func xlsxBuildTableXML(tbl SheetTable, id int) []byte {
	name := tbl.Name
	if name == "" {
		name = "Table" + strconv.Itoa(id)
	}
	disp := tbl.DisplayName
	if disp == "" {
		disp = name
	}
	ref := xlsxFormatRangeRef(tbl.Ref)
	nCols := max(1, tbl.Ref.EndCol-tbl.Ref.StartCol+1)
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<table xmlns="`+xlsxNSMain+`" id="`...)
	buf = strconv.AppendInt(buf, int64(id), 10)
	buf = append(buf, `" name="`...)
	buf = xlsxAppendXStringXML(buf, name)
	buf = append(buf, `" displayName="`...)
	buf = xlsxAppendXStringXML(buf, disp)
	buf = append(buf, `" ref="`...)
	buf = append(buf, ref...)
	buf = append(buf, '"')
	if tbl.HeaderRowCount != 1 {
		buf = append(buf, ` headerRowCount="`...)
		buf = strconv.AppendInt(buf, int64(tbl.HeaderRowCount), 10)
		buf = append(buf, '"')
	}
	if tbl.TotalsRowCount > 0 {
		buf = append(buf, ` totalsRowCount="`...)
		buf = strconv.AppendInt(buf, int64(tbl.TotalsRowCount), 10)
		buf = append(buf, '"')
	}
	if !tbl.TotalsRowShown {
		buf = append(buf, ` totalsRowShown="0"`...)
	}
	buf = append(buf, `><tableColumns count="`...)
	buf = strconv.AppendInt(buf, int64(nCols), 10)
	buf = append(buf, `">`...)
	for ci := 0; ci < nCols; ci++ {
		cname := "Column" + strconv.Itoa(ci+1)
		if ci < len(tbl.Columns) && tbl.Columns[ci] != "" {
			cname = tbl.Columns[ci]
		}
		buf = append(buf, `<tableColumn id="`...)
		buf = strconv.AppendInt(buf, int64(ci+1), 10)
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, cname)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</tableColumns>`...)
	if tbl.StyleName != "" {
		buf = append(buf, `<tableStyleInfo name="`...)
		buf = appendXMLEscaped(buf, tbl.StyleName)
		buf = append(buf, `" showFirstColumn="`...)
		if tbl.ShowFirstColumn {
			buf = append(buf, '1')
		} else {
			buf = append(buf, '0')
		}
		buf = append(buf, `" showLastColumn="`...)
		if tbl.ShowLastColumn {
			buf = append(buf, '1')
		} else {
			buf = append(buf, '0')
		}
		buf = append(buf, `" showRowStripes="`...)
		if tbl.ShowRowStripes {
			buf = append(buf, '1')
		} else {
			buf = append(buf, '0')
		}
		buf = append(buf, `" showColumnStripes="`...)
		if tbl.ShowColumnStripes {
			buf = append(buf, '1')
		} else {
			buf = append(buf, '0')
		}
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</table>`...)
	return buf
}

// xlsxBuildCommentsXML 生成符合ECMA-376§18.7规范的xl/commentsN.xml批注部件
// 入参: comments 工作表传统批注切片
// 返回: []byte 批注部件XML字节切片
func xlsxBuildCommentsXML(comments []SheetComment) []byte {
	var authors []string
	authorIdx := make(map[string]int)
	getAuthor := func(a string) int {
		if idx, ok := authorIdx[a]; ok {
			return idx
		}
		idx := len(authors)
		authors = append(authors, a)
		authorIdx[a] = idx
		return idx
	}
	for _, cm := range comments {
		getAuthor(cm.Author)
	}
	if len(authors) == 0 {
		authors = append(authors, "")
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<comments xmlns="`+xlsxNSMain+`"><authors>`...)
	for _, a := range authors {
		buf = append(buf, `<author>`...)
		buf = xlsxAppendXStringXML(buf, a)
		buf = append(buf, `</author>`...)
	}
	buf = append(buf, `</authors><commentList>`...)
	for _, cm := range comments {
		aid := getAuthor(cm.Author)
		buf = append(buf, `<comment ref="`...)
		buf = append(buf, xlsxFormatCellRef(max(0, cm.Row), max(0, cm.Col))...)
		buf = append(buf, `" authorId="`...)
		buf = strconv.AppendInt(buf, int64(aid), 10)
		buf = append(buf, `"><text>`...)
		if len(cm.RichText) > 0 {
			buf = xlsxWriteRichRunsXML(buf, cm.RichText)
		} else {
			buf = append(buf, `<t`...)
			enc := encodeXString(cm.Text)
			if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
				buf = append(buf, ` xml:space="preserve"`...)
			}
			buf = append(buf, '>')
			buf = appendXMLEscaped(buf, enc)
			buf = append(buf, `</t>`...)
		}
		buf = append(buf, `</text></comment>`...)
	}
	buf = append(buf, `</commentList></comments>`...)
	return buf
}

// xlsxNormalizeExcelFormulaForWrite 为Excel未来与动态数组函数自动补齐_xlfn前缀避免Excel16打开报错或#NAME
// 入参: formula 原始公式表达式
// 返回: string 补齐_xlfn前缀后的公式表达式
func xlsxNormalizeExcelFormulaForWrite(formula string) string {
	if formula == "" {
		return ""
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	inStr := false
	changed := false
	for i := 0; i < len(formula); {
		ch := formula[i]
		if ch == '"' {
			inStr = !inStr
			out.WriteByte(ch)
			i++
			continue
		}
		if !inStr && ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z')) {
			prevOK := i == 0
			if !prevOK {
				p := formula[i-1]
				prevOK = p != '.' && p != '_' && !((p >= 'A' && p <= 'Z') || (p >= 'a' && p <= 'z') || (p >= '0' && p <= '9'))
			}
			j := i + 1
			for j < len(formula) {
				c := formula[j]
				if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' {
					j++
					continue
				}
				break
			}
			if prevOK && j < len(formula) && formula[j] == '(' && xlsxXlfnFunctions[strings.ToUpper(formula[i:j])] {
				out.WriteString("_xlfn.")
				changed = true
			}
			out.WriteString(formula[i:j])
			i = j
			continue
		}
		out.WriteByte(ch)
		i++
	}
	if !changed {
		return formula
	}
	return out.String()
}

// xlsxBuildSheetXML 严格按ECMA-376§18.3.1.99子元素顺序生成单个xl/worksheets/sheetN.xml
// 入参: s 工作表对象, sheetIdx 工作表零基索引, activeSheet 默认激活工作表零基索引, ss 共享字符串构建器, sb 样式表构建器, rels 工作表关系与元数据索引集合, date1904 是否启用1904历法, mdw Normal字体最大数字宽度
// 返回: []byte 工作表XML字节切片
func xlsxBuildSheetXML(s *Sheet, sheetIdx, activeSheet int, ss *xlsxSSBuilder, sb *xlsxStyleBuilder, rels xlsxSheetRelBuild, date1904 bool, mdw float64) []byte {
	ps := xlsxNormalizePageSetup(s.PageSetup)
	useFit := ps.FitToPage
	maxR, maxC := s.MaxRow, s.MaxCol
	for r, cols := range s.Rows {
		if r > maxR {
			maxR = r
		}
		for c := range cols {
			if c > maxC {
				maxC = c
			}
		}
	}
	for _, m := range s.Merges {
		if m.EndRow > maxR {
			maxR = m.EndRow
		}
		if m.EndCol > maxC {
			maxC = m.EndCol
		}
	}
	for _, tbl := range s.Tables {
		if tbl.Ref.EndRow > maxR {
			maxR = tbl.Ref.EndRow
		}
		if tbl.Ref.EndCol > maxC {
			maxC = tbl.Ref.EndCol
		}
	}
	dimRef := "A1"
	if maxR >= 0 && maxC >= 0 {
		if maxR == 0 && maxC == 0 {
			dimRef = "A1"
		} else {
			dimRef = "A1:" + xlsxFormatCellRef(maxR, maxC)
		}
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<worksheet xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`">`...)
	if useFit {
		buf = append(buf, `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>`...)
	}
	buf = append(buf, `<dimension ref="`...)
	buf = append(buf, dimRef...)
	buf = append(buf, `"/>`...)
	buf = append(buf, `<sheetViews><sheetView workbookViewId="0"`...)
	if sheetIdx == activeSheet {
		buf = append(buf, ` tabSelected="1"`...)
	}
	if !ps.ShowGridLines {
		buf = append(buf, ` showGridLines="0"`...)
	}
	if s.View.ShowRowColHeaders != nil && !*s.View.ShowRowColHeaders {
		buf = append(buf, ` showRowColHeaders="0"`...)
	}
	if s.View.RTL {
		buf = append(buf, ` rightToLeft="1"`...)
	}
	if s.View.ZoomScale > 0 && s.View.ZoomScale != 100 {
		buf = append(buf, ` zoomScale="`...)
		buf = strconv.AppendInt(buf, int64(s.View.ZoomScale), 10)
		buf = append(buf, '"')
	}
	if s.View.ViewMode != "" && !strings.EqualFold(s.View.ViewMode, "normal") {
		buf = append(buf, ` view="`...)
		buf = appendXMLEscaped(buf, s.View.ViewMode)
		buf = append(buf, '"')
	}
	if s.Pane != nil && (s.Pane.XSplit > 0 || s.Pane.YSplit > 0 || s.Pane.State != "") {
		buf = append(buf, `><pane`...)
		if s.Pane.XSplit > 0 {
			buf = append(buf, ` xSplit="`...)
			buf = append(buf, xlsxFormatFloatTrim(s.Pane.XSplit, 2)...)
			buf = append(buf, '"')
		}
		if s.Pane.YSplit > 0 {
			buf = append(buf, ` ySplit="`...)
			buf = append(buf, xlsxFormatFloatTrim(s.Pane.YSplit, 2)...)
			buf = append(buf, '"')
		}
		if s.Pane.TopLeftCell != "" {
			buf = append(buf, ` topLeftCell="`...)
			buf = appendXMLEscaped(buf, s.Pane.TopLeftCell)
			buf = append(buf, '"')
		}
		if s.Pane.ActivePane != "" {
			buf = append(buf, ` activePane="`...)
			buf = appendXMLEscaped(buf, s.Pane.ActivePane)
			buf = append(buf, '"')
		}
		if s.Pane.State != "" {
			buf = append(buf, ` state="`...)
			buf = appendXMLEscaped(buf, s.Pane.State)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></sheetView></sheetViews>`...)
	} else {
		buf = append(buf, `/></sheetViews>`...)
	}
	defColW := s.DefaultColWidth
	if defColW <= 0 {
		defColW = xlsxDefaultColWidthPt
	}
	defRowH := s.DefaultRowHeight
	if defRowH <= 0 {
		defRowH = xlsxDefaultRowHeightPt
	}
	buf = append(buf, `<sheetFormatPr`...)
	if s.BaseColWidthChars > 0 {
		buf = append(buf, ` baseColWidth="`...)
		buf = append(buf, xlsxFormatFloatTrim(s.BaseColWidthChars, 2)...)
		buf = append(buf, '"')
	}
	buf = append(buf, ` defaultColWidth="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxColWidthPtToChars(defColW, mdw), 2)...)
	buf = append(buf, `" defaultRowHeight="`...)
	buf = append(buf, xlsxFormatFloatTrim(defRowH, 2)...)
	buf = append(buf, '"')
	if s.DefaultRowHeightCustom {
		buf = append(buf, ` customHeight="1"`...)
	}
	if s.ZeroHeight {
		buf = append(buf, ` zeroHeight="1"`...)
	}
	buf = append(buf, `/>`...)
	colPts := make([]int, 0, (len(s.ColWidths)+len(s.HiddenCols)+len(s.ColStyles)+len(s.ColOutlineLevels)+len(s.colStyleRanges))*2)
	addColSegPts := func(lo, hi int) {
		if lo < 0 {
			lo = 0
		}
		if hi > xlsxMaxColIdx {
			hi = xlsxMaxColIdx
		}
		if lo <= hi {
			colPts = append(colPts, lo, hi+1)
		}
	}
	for c := range s.ColWidths {
		addColSegPts(c, c)
	}
	for c, h := range s.HiddenCols {
		if h {
			addColSegPts(c, c)
		}
	}
	for c, st := range s.ColStyles {
		if st != nil {
			addColSegPts(c, c)
		}
	}
	for c, ol := range s.ColOutlineLevels {
		if ol > 0 {
			addColSegPts(c, c)
		}
	}
	for _, sr := range s.colStyleRanges {
		if sr.style != nil {
			addColSegPts(sr.minCol, sr.maxCol)
		}
	}
	if len(colPts) > 0 {
		sort.Ints(colPts)
		uniqPts := colPts[:0]
		for _, p := range colPts {
			if len(uniqPts) == 0 || uniqPts[len(uniqPts)-1] != p {
				uniqPts = append(uniqPts, p)
			}
		}
		var entries []xlsxColWriteEntry
		for i := 0; i+1 < len(uniqPts); i++ {
			lo, hi := uniqPts[i], uniqPts[i+1]-1
			if lo > hi {
				continue
			}
			var w float64
			hasW := false
			hid := false
			ol := 0
			var colSt *CellStyle
			if lo == hi {
				if v, ok := s.ColWidths[lo]; ok {
					w = v
					hasW = true
				}
				if s.HiddenCols[lo] {
					hid = true
				}
				ol = s.ColOutlineLevels[lo]
				colSt = s.ColStyles[lo]
			}
			if colSt == nil {
				for _, sr := range s.colStyleRanges {
					if lo >= sr.minCol && hi <= sr.maxCol && sr.style != nil {
						colSt = sr.style
					}
				}
			}
			if !hasW && !hid && colSt == nil && ol == 0 {
				continue
			}
			if hasW && w <= 0 {
				hid = true
				hasW = false
			}
			sid := 0
			if colSt != nil {
				sid = sb.addStyle(colSt)
			}
			ce := xlsxColWriteEntry{minCol: lo, maxCol: hi, width: w, hasWidth: hasW, hidden: hid, styleID: sid, outline: ol}
			if len(entries) > 0 {
				prev := &entries[len(entries)-1]
				if prev.maxCol+1 == ce.minCol && prev.hasWidth == ce.hasWidth && math.Abs(prev.width-ce.width) < 1e-6 && prev.hidden == ce.hidden && prev.styleID == ce.styleID && prev.outline == ce.outline {
					prev.maxCol = ce.maxCol
					continue
				}
			}
			entries = append(entries, ce)
		}
		if len(entries) > 0 {
			buf = append(buf, `<cols>`...)
			for _, ce := range entries {
				buf = append(buf, `<col min="`...)
				buf = strconv.AppendInt(buf, int64(ce.minCol+1), 10)
				buf = append(buf, `" max="`...)
				buf = strconv.AppendInt(buf, int64(ce.maxCol+1), 10)
				buf = append(buf, '"')
				if ce.hasWidth && ce.width > 0 {
					buf = append(buf, ` width="`...)
					buf = append(buf, xlsxFormatFloatTrim(xlsxColWidthPtToChars(ce.width, mdw), 2)...)
					buf = append(buf, `" customWidth="1"`...)
				} else if ce.hidden {
					buf = append(buf, ` width="0"`...)
				} else {
					buf = append(buf, ` width="`...)
					buf = append(buf, xlsxFormatFloatTrim(xlsxColWidthPtToChars(defColW, mdw), 2)...)
					buf = append(buf, '"')
				}
				if ce.hidden {
					buf = append(buf, ` hidden="1"`...)
				}
				if ce.styleID > 0 {
					buf = append(buf, ` style="`...)
					buf = strconv.AppendInt(buf, int64(ce.styleID), 10)
					buf = append(buf, '"')
				}
				if ce.outline > 0 {
					buf = append(buf, ` outlineLevel="`...)
					buf = strconv.AppendInt(buf, int64(ce.outline), 10)
					buf = append(buf, '"')
				}
				buf = append(buf, `/>`...)
			}
			buf = append(buf, `</cols>`...)
		}
	}
	rowSet := make(map[int]bool, len(s.Rows)+len(s.RowHeights)+len(s.HiddenRows)+len(s.RowStyles))
	for r := range s.Rows {
		if r >= 0 {
			rowSet[r] = true
		}
	}
	for r := range s.RowHeights {
		if r >= 0 {
			rowSet[r] = true
		}
	}
	for r, h := range s.HiddenRows {
		if r >= 0 && h {
			rowSet[r] = true
		}
	}
	for r, st := range s.RowStyles {
		if r >= 0 && st != nil {
			rowSet[r] = true
		}
	}
	for r, ol := range s.RowOutlineLevels {
		if r >= 0 && ol > 0 {
			rowSet[r] = true
		}
	}
	rowKeys := make([]int, 0, len(rowSet))
	for r := range rowSet {
		rowKeys = append(rowKeys, r)
	}
	sort.Ints(rowKeys)
	var hyperEntries []struct {
		r, c     int
		rid      string
		location string
		tooltip  string
	}
	sharedMasters := make(map[int]xlsxSharedFormulaMaster)
	for _, r := range rowKeys {
		cols := s.Rows[r]
		if len(cols) == 0 {
			continue
		}
		colKeys := make([]int, 0, len(cols))
		for c := range cols {
			if c >= 0 {
				colKeys = append(colKeys, c)
			}
		}
		sort.Ints(colKeys)
		for _, c := range colKeys {
			cell := cols[c]
			if strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0 && cell.FormulaRef != "" && cell.Formula != "" {
				if _, exists := sharedMasters[cell.FormulaSharedIdx]; !exists {
					sharedMasters[cell.FormulaSharedIdx] = xlsxSharedFormulaMaster{row: r, col: c, formula: cell.Formula}
				}
			}
		}
	}
	buf = append(buf, `<sheetData>`...)
	for _, r := range rowKeys {
		cols := s.Rows[r]
		ht, hasHt := s.RowHeights[r]
		hid := s.HiddenRows[r]
		if hasHt && ht <= 0 {
			hid = true
			hasHt = false
		}
		rStyleID := 0
		if rs := s.RowStyles[r]; rs != nil {
			rStyleID = sb.addStyle(rs)
		}
		ol := s.RowOutlineLevels[r]
		if len(cols) == 0 && !hasHt && !hid && rStyleID == 0 && ol == 0 {
			continue
		}
		buf = append(buf, `<row r="`...)
		buf = strconv.AppendInt(buf, int64(r+1), 10)
		buf = append(buf, '"')
		if rStyleID > 0 {
			buf = append(buf, ` s="`...)
			buf = strconv.AppendInt(buf, int64(rStyleID), 10)
			buf = append(buf, `" customFormat="1"`...)
		}
		if hasHt && ht > 0 {
			buf = append(buf, ` ht="`...)
			buf = append(buf, xlsxFormatFloatTrim(ht, 2)...)
			buf = append(buf, '"')
			isAuto := s.autoRowHeights[r]
			if !isAuto && (s.CustomRowHeights == nil || s.CustomRowHeights[r]) {
				buf = append(buf, ` customHeight="1"`...)
			}
		}
		if hid {
			buf = append(buf, ` hidden="1"`...)
		}
		if ol > 0 {
			buf = append(buf, ` outlineLevel="`...)
			buf = strconv.AppendInt(buf, int64(ol), 10)
			buf = append(buf, '"')
		}
		if len(cols) == 0 {
			buf = append(buf, `/>`...)
			continue
		}
		buf = append(buf, '>')
		colKeys := make([]int, 0, len(cols))
		for c := range cols {
			if c >= 0 {
				colKeys = append(colKeys, c)
			}
		}
		sort.Ints(colKeys)
		for _, c := range colKeys {
			cell := cols[c]
			if cell.LinkURI != "" || cell.LinkLocation != "" {
				rid := rels.linkRIDs[xlsxMergeKey{row: r, col: c}]
				hyperEntries = append(hyperEntries, struct {
					r, c     int
					rid      string
					location string
					tooltip  string
				}{r: r, c: c, rid: rid, location: cell.LinkLocation, tooltip: cell.LinkTooltip})
			}
			styleID := sb.addStyleWithCheckbox(cell.Style, cell.IsCheckbox)
			vmIdx := rels.cellVMs[xlsxMergeKey{row: r, col: c}]
			cmIdx := rels.cellCMs[xlsxMergeKey{row: r, col: c}]
			if cell.Type == CellEmpty && cell.Formula == "" && len(cell.RichText) == 0 && styleID == 0 && vmIdx == 0 && cmIdx == 0 && !cell.IsCheckbox && cell.LinkURI == "" && cell.LinkLocation == "" {
				continue
			}
			buf = append(buf, `<c r="`...)
			buf = append(buf, xlsxFormatCellRef(r, c)...)
			buf = append(buf, '"')
			if styleID > 0 {
				buf = append(buf, ` s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
				buf = append(buf, '"')
			}
			if cmIdx > 0 {
				buf = append(buf, ` cm="`...)
				buf = strconv.AppendInt(buf, int64(cmIdx), 10)
				buf = append(buf, '"')
			}
			if vmIdx > 0 {
				buf = append(buf, ` vm="`...)
				buf = strconv.AppendInt(buf, int64(vmIdx), 10)
				buf = append(buf, '"')
			}
			writeFormula := func() {
				if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
					return
				}
				fType := cell.FormulaType
				fRef := cell.FormulaRef
				if cell.DynamicArray {
					fType = "array"
					if fRef == "" {
						fRef = cell.SpillRef
					}
					if fRef == "" {
						fRef = xlsxFormatCellRef(r, c)
					}
				}
				if strings.EqualFold(fType, "shared") && cell.FormulaSharedIdx >= 0 {
					master, hasMaster := sharedMasters[cell.FormulaSharedIdx]
					if hasMaster && master.row == r && master.col == c {
						buf = append(buf, `<f t="shared" ref="`...)
						buf = appendXMLEscaped(buf, fRef)
						buf = append(buf, `" si="`...)
						buf = strconv.AppendInt(buf, int64(cell.FormulaSharedIdx), 10)
						buf = append(buf, `">`...)
						buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.Formula))
						buf = append(buf, `</f>`...)
						return
					}
					if hasMaster && fRef == "" && (cell.Formula == "" || xlsxShiftFormula(master.formula, r-master.row, c-master.col) == cell.Formula) {
						buf = append(buf, `<f t="shared" si="`...)
						buf = strconv.AppendInt(buf, int64(cell.FormulaSharedIdx), 10)
						buf = append(buf, `"/>`...)
						return
					}
					if cell.Formula == "" {
						return
					}
					buf = append(buf, `<f>`...)
					buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.Formula))
					buf = append(buf, `</f>`...)
					return
				}
				buf = append(buf, `<f`...)
				if fType != "" && fType != "normal" {
					buf = append(buf, ` t="`...)
					buf = appendXMLEscaped(buf, fType)
					buf = append(buf, '"')
					if fRef != "" {
						buf = append(buf, ` ref="`...)
						buf = appendXMLEscaped(buf, fRef)
						buf = append(buf, '"')
					}
				}
				buf = append(buf, '>')
				buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.Formula))
				buf = append(buf, `</f>`...)
			}
			if vmIdx > 0 && cell.Formula == "" && cell.Type == CellEmpty {
				buf = append(buf, ` t="e"><v>#VALUE!</v></c>`...)
				continue
			}
			switch cell.Type {
			case CellString:
				if len(cell.RichText) > 0 && cell.Formula == "" {
					ssIdx := ss.addRich(cell.RichText)
					buf = append(buf, ` t="s"><v>`...)
					buf = strconv.AppendInt(buf, int64(ssIdx), 10)
					buf = append(buf, `</v></c>`...)
				} else {
					strVal := cell.Raw
					if strVal == "" && cell.Text != "" {
						strVal = cell.Text
					}
					if cell.Formula != "" {
						buf = append(buf, ` t="str">`...)
						writeFormula()
						buf = append(buf, `<v>`...)
						buf = xlsxAppendXStringXML(buf, strVal)
						buf = append(buf, `</v></c>`...)
					} else {
						ssIdx := ss.add(strVal)
						buf = append(buf, ` t="s"><v>`...)
						buf = strconv.AppendInt(buf, int64(ssIdx), 10)
						buf = append(buf, `</v></c>`...)
					}
				}
			case CellNumber, CellDate:
				raw := strings.TrimSpace(cell.Raw)
				if cell.Type == CellDate && raw != "" {
					if _, err := strconv.ParseFloat(raw, 64); err != nil {
						if ser, ok := xlsxParseISODate(raw, date1904); ok {
							raw = strconv.FormatFloat(ser, 'g', 15, 64)
						}
					}
				}
				if raw == "" && cell.Text != "" {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Text), 64); err == nil {
						raw = strconv.FormatFloat(fv, 'g', 15, 64)
					}
				}
				isBadNum := false
				if raw != "" {
					if fv, err := strconv.ParseFloat(raw, 64); err != nil || math.IsNaN(fv) || math.IsInf(fv, 0) {
						isBadNum = true
					}
				}
				if isBadNum {
					buf = append(buf, ` t="e">`...)
					writeFormula()
					buf = append(buf, `<v>#NUM!</v></c>`...)
				} else {
					buf = append(buf, '>')
					writeFormula()
					if raw != "" {
						buf = append(buf, `<v>`...)
						buf = appendXMLEscaped(buf, raw)
						buf = append(buf, `</v>`...)
					}
					buf = append(buf, `</c>`...)
				}
			case CellBool:
				bVal := "0"
				if parseXMLBoolAttr(strings.TrimSpace(cell.Raw)) || strings.EqualFold(strings.TrimSpace(cell.Text), "true") {
					bVal = "1"
				}
				buf = append(buf, ` t="b">`...)
				writeFormula()
				buf = append(buf, `<v>`...)
				buf = append(buf, bVal...)
				buf = append(buf, `</v></c>`...)
			case CellError:
				errVal := cell.Raw
				if errVal == "" {
					errVal = cell.Text
				}
				buf = append(buf, ` t="e">`...)
				writeFormula()
				buf = append(buf, `<v>`...)
				buf = appendXMLEscaped(buf, errVal)
				buf = append(buf, `</v></c>`...)
			default:
				if cell.Formula != "" {
					buf = append(buf, '>')
					writeFormula()
					buf = append(buf, `</c>`...)
				} else {
					buf = append(buf, `/>`...)
				}
			}
		}
		buf = append(buf, `</row>`...)
	}
	buf = append(buf, `</sheetData>`...)
	buf = xlsxAppendSheetProtectionXML(buf, s.Protection)
	if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
		buf = append(buf, `<autoFilter ref="`...)
		buf = appendXMLEscaped(buf, s.AutoFilter.Ref)
		buf = append(buf, `"/>`...)
	}
	if len(s.Merges) > 0 {
		buf = append(buf, `<mergeCells count="`...)
		buf = strconv.AppendInt(buf, int64(len(s.Merges)), 10)
		buf = append(buf, `">`...)
		for _, m := range s.Merges {
			sr, sc := max(0, m.StartRow), max(0, m.StartCol)
			er, ec := max(sr, m.EndRow), max(sc, m.EndCol)
			buf = append(buf, `<mergeCell ref="`...)
			buf = append(buf, xlsxFormatCellRef(sr, sc)...)
			buf = append(buf, ':')
			buf = append(buf, xlsxFormatCellRef(er, ec)...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</mergeCells>`...)
	}
	var x14Bars []xlsxX14DataBarItem
	buf, x14Bars = xlsxAppendConditionalFormattingsXML(buf, s.ConditionalFormats, sb)
	buf = xlsxAppendDataValidationsXML(buf, s.DataValidations)
	if len(hyperEntries) > 0 {
		buf = append(buf, `<hyperlinks>`...)
		for _, hl := range hyperEntries {
			buf = append(buf, `<hyperlink ref="`...)
			buf = append(buf, xlsxFormatCellRef(hl.r, hl.c)...)
			buf = append(buf, '"')
			if hl.rid != "" {
				buf = append(buf, ` r:id="`...)
				buf = append(buf, hl.rid...)
				buf = append(buf, '"')
			}
			if hl.location != "" {
				buf = append(buf, ` location="`...)
				buf = xlsxAppendXStringXML(buf, hl.location)
				buf = append(buf, '"')
			}
			if hl.tooltip != "" {
				buf = append(buf, ` tooltip="`...)
				buf = xlsxAppendXStringXML(buf, hl.tooltip)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</hyperlinks>`...)
	}
	if ps.PrintGridLines || ps.PrintHeadings || ps.HorizontalCentered || ps.VerticalCentered {
		buf = append(buf, `<printOptions`...)
		if ps.PrintGridLines {
			buf = append(buf, ` gridLines="1"`...)
		}
		if ps.PrintHeadings {
			buf = append(buf, ` headings="1"`...)
		}
		if ps.HorizontalCentered {
			buf = append(buf, ` horizontalCentered="1"`...)
		}
		if ps.VerticalCentered {
			buf = append(buf, ` verticalCentered="1"`...)
		}
		buf = append(buf, `/>`...)
	}
	buf = append(buf, `<pageMargins left="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginLeft/72.0, 4)...)
	buf = append(buf, `" right="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginRight/72.0, 4)...)
	buf = append(buf, `" top="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginTop/72.0, 4)...)
	buf = append(buf, `" bottom="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginBottom/72.0, 4)...)
	buf = append(buf, `" header="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginHeader/72.0, 4)...)
	buf = append(buf, `" footer="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginFooter/72.0, 4)...)
	buf = append(buf, `"/>`...)
	paperID, exactPaper := xlsxMatchPaperSize(ps.PaperWidth, ps.PaperHeight)
	if ps.PaperSize > 0 && !ps.HasCustomPaperSize && exactPaper {
		paperID = ps.PaperSize
	}
	ori := "portrait"
	if ps.Landscape {
		ori = "landscape"
	}
	buf = append(buf, `<pageSetup`...)
	if ps.HasCustomPaperSize || !exactPaper {
		buf = append(buf, ` paperWidth="`...)
		buf = append(buf, xlsxFormatFloatTrim(ps.PaperWidth*25.4/72.0, 2)...)
		buf = append(buf, `mm" paperHeight="`...)
		buf = append(buf, xlsxFormatFloatTrim(ps.PaperHeight*25.4/72.0, 2)...)
		buf = append(buf, `mm"`...)
	} else {
		buf = append(buf, ` paperSize="`...)
		buf = strconv.AppendInt(buf, int64(paperID), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, ` orientation="`...)
	buf = append(buf, ori...)
	buf = append(buf, '"')
	if useFit {
		buf = append(buf, ` fitToWidth="`...)
		buf = strconv.AppendInt(buf, int64(ps.FitToWidth), 10)
		buf = append(buf, `" fitToHeight="`...)
		buf = strconv.AppendInt(buf, int64(ps.FitToHeight), 10)
		buf = append(buf, '"')
	} else if ps.Scale > 0 && ps.Scale != 100 {
		buf = append(buf, ` scale="`...)
		buf = strconv.AppendInt(buf, int64(ps.Scale), 10)
		buf = append(buf, '"')
	}
	if ps.PageOrder != "" && !strings.EqualFold(ps.PageOrder, "downThenOver") {
		buf = append(buf, ` pageOrder="`...)
		buf = appendXMLEscaped(buf, ps.PageOrder)
		buf = append(buf, '"')
	}
	if ps.UseFirstPageNumber && ps.FirstPageNumber > 0 {
		buf = append(buf, ` firstPageNumber="`...)
		buf = strconv.AppendInt(buf, int64(ps.FirstPageNumber), 10)
		buf = append(buf, `" useFirstPageNumber="1"`...)
	}
	if ps.BlackAndWhite {
		buf = append(buf, ` blackAndWhite="1"`...)
	}
	if ps.CellComments != "" && !strings.EqualFold(ps.CellComments, "none") {
		buf = append(buf, ` cellComments="`...)
		buf = appendXMLEscaped(buf, ps.CellComments)
		buf = append(buf, '"')
	}
	buf = append(buf, `/>`...)
	hf := ps.HeaderFooter
	if hf.OddHeader != "" || hf.OddFooter != "" || hf.EvenHeader != "" || hf.EvenFooter != "" || hf.FirstHeader != "" || hf.FirstFooter != "" || !hf.ScaleWithDoc || !hf.AlignWithMargins {
		buf = append(buf, `<headerFooter`...)
		if hf.DifferentOddEven {
			buf = append(buf, ` differentOddEven="1"`...)
		}
		if hf.DifferentFirst {
			buf = append(buf, ` differentFirst="1"`...)
		}
		if !hf.ScaleWithDoc {
			buf = append(buf, ` scaleWithDoc="0"`...)
		}
		if !hf.AlignWithMargins {
			buf = append(buf, ` alignWithMargins="0"`...)
		}
		buf = append(buf, '>')
		if hf.OddHeader != "" {
			buf = append(buf, `<oddHeader>`...)
			buf = xlsxAppendXStringXML(buf, hf.OddHeader)
			buf = append(buf, `</oddHeader>`...)
		}
		if hf.OddFooter != "" {
			buf = append(buf, `<oddFooter>`...)
			buf = xlsxAppendXStringXML(buf, hf.OddFooter)
			buf = append(buf, `</oddFooter>`...)
		}
		if hf.EvenHeader != "" {
			buf = append(buf, `<evenHeader>`...)
			buf = xlsxAppendXStringXML(buf, hf.EvenHeader)
			buf = append(buf, `</evenHeader>`...)
		}
		if hf.EvenFooter != "" {
			buf = append(buf, `<evenFooter>`...)
			buf = xlsxAppendXStringXML(buf, hf.EvenFooter)
			buf = append(buf, `</evenFooter>`...)
		}
		if hf.FirstHeader != "" {
			buf = append(buf, `<firstHeader>`...)
			buf = xlsxAppendXStringXML(buf, hf.FirstHeader)
			buf = append(buf, `</firstHeader>`...)
		}
		if hf.FirstFooter != "" {
			buf = append(buf, `<firstFooter>`...)
			buf = xlsxAppendXStringXML(buf, hf.FirstFooter)
			buf = append(buf, `</firstFooter>`...)
		}
		buf = append(buf, `</headerFooter>`...)
	}
	buf = xlsxAppendPageBreaksXML(buf, s.RowBreaks, s.ColBreaks)
	if rels.drawingRID != "" {
		buf = append(buf, `<drawing r:id="`...)
		buf = append(buf, rels.drawingRID...)
		buf = append(buf, `"/>`...)
	}
	if rels.legacyDrawingRID != "" {
		buf = append(buf, `<legacyDrawing r:id="`...)
		buf = append(buf, rels.legacyDrawingRID...)
		buf = append(buf, `"/>`...)
	}
	if rels.legacyDrawingHFRID != "" {
		buf = append(buf, `<legacyDrawingHF r:id="`...)
		buf = append(buf, rels.legacyDrawingHFRID...)
		buf = append(buf, `"/>`...)
	}
	if rels.bgPicRID != "" {
		buf = append(buf, `<picture r:id="`...)
		buf = append(buf, rels.bgPicRID...)
		buf = append(buf, `"/>`...)
	}
	if len(rels.tableRIDs) > 0 {
		buf = append(buf, `<tableParts count="`...)
		buf = strconv.AppendInt(buf, int64(len(rels.tableRIDs)), 10)
		buf = append(buf, `">`...)
		for _, rid := range rels.tableRIDs {
			buf = append(buf, `<tablePart r:id="`...)
			buf = append(buf, rid...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</tableParts>`...)
	}
	buf = xlsxAppendSheetExtLstXML(buf, s.SparklineGroups, s.DataValidations, x14Bars)
	buf = append(buf, `</worksheet>`...)
	return buf
}

// xlsxBuildChartSheetXML 生成符合ECMA-376§18.3.1.12规范的独立图表工作表xl/chartsheets/sheetN.xml
// 入参: s 图表工作表对象, sheetIdx 工作表零基索引, activeSheet 默认激活工作表零基索引, drawingRID 关联绘图部件关系ID, legacyHFRID 页眉页脚VML关系ID
// 返回: []byte 图表工作表XML字节切片
func xlsxBuildChartSheetXML(s *Sheet, sheetIdx, activeSheet int, drawingRID, legacyHFRID string) []byte {
	ps := xlsxNormalizePageSetup(s.PageSetup)
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<chartsheet xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`"><sheetPr/><sheetViews><sheetView workbookViewId="0"`...)
	if sheetIdx == activeSheet {
		buf = append(buf, ` tabSelected="1"`...)
	}
	if s.View.ZoomScale > 0 && s.View.ZoomScale != 100 {
		buf = append(buf, ` zoomScale="`...)
		buf = strconv.AppendInt(buf, int64(s.View.ZoomScale), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, `/></sheetViews>`...)
	if s.Protection != nil {
		buf = xlsxAppendSheetProtectionXML(buf, s.Protection)
	}
	buf = append(buf, `<pageMargins left="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginLeft/72.0, 4)...)
	buf = append(buf, `" right="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginRight/72.0, 4)...)
	buf = append(buf, `" top="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginTop/72.0, 4)...)
	buf = append(buf, `" bottom="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginBottom/72.0, 4)...)
	buf = append(buf, `" header="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginHeader/72.0, 4)...)
	buf = append(buf, `" footer="`...)
	buf = append(buf, xlsxFormatFloatTrim(ps.MarginFooter/72.0, 4)...)
	buf = append(buf, `"/>`...)
	paperID, exactPaper := xlsxMatchPaperSize(ps.PaperWidth, ps.PaperHeight)
	if ps.PaperSize > 0 && !ps.HasCustomPaperSize && exactPaper {
		paperID = ps.PaperSize
	}
	ori := "landscape"
	if !ps.Landscape {
		ori = "portrait"
	}
	buf = append(buf, `<pageSetup`...)
	if ps.HasCustomPaperSize || !exactPaper {
		buf = append(buf, ` paperWidth="`...)
		buf = append(buf, xlsxFormatFloatTrim(ps.PaperWidth*25.4/72.0, 2)...)
		buf = append(buf, `mm" paperHeight="`...)
		buf = append(buf, xlsxFormatFloatTrim(ps.PaperHeight*25.4/72.0, 2)...)
		buf = append(buf, `mm"`...)
	} else {
		buf = append(buf, ` paperSize="`...)
		buf = strconv.AppendInt(buf, int64(paperID), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, ` orientation="`+ori+`"`...)
	if ps.BlackAndWhite {
		buf = append(buf, ` blackAndWhite="1"`...)
	}
	buf = append(buf, `/>`...)
	hf := ps.HeaderFooter
	if hf.OddHeader != "" || hf.OddFooter != "" || hf.EvenHeader != "" || hf.EvenFooter != "" || hf.FirstHeader != "" || hf.FirstFooter != "" || !hf.ScaleWithDoc || !hf.AlignWithMargins {
		buf = append(buf, `<headerFooter`...)
		if hf.DifferentOddEven {
			buf = append(buf, ` differentOddEven="1"`...)
		}
		if hf.DifferentFirst {
			buf = append(buf, ` differentFirst="1"`...)
		}
		if !hf.ScaleWithDoc {
			buf = append(buf, ` scaleWithDoc="0"`...)
		}
		if !hf.AlignWithMargins {
			buf = append(buf, ` alignWithMargins="0"`...)
		}
		buf = append(buf, '>')
		if hf.OddHeader != "" {
			buf = append(buf, `<oddHeader>`...)
			buf = xlsxAppendXStringXML(buf, hf.OddHeader)
			buf = append(buf, `</oddHeader>`...)
		}
		if hf.OddFooter != "" {
			buf = append(buf, `<oddFooter>`...)
			buf = xlsxAppendXStringXML(buf, hf.OddFooter)
			buf = append(buf, `</oddFooter>`...)
		}
		if hf.EvenHeader != "" {
			buf = append(buf, `<evenHeader>`...)
			buf = xlsxAppendXStringXML(buf, hf.EvenHeader)
			buf = append(buf, `</evenHeader>`...)
		}
		if hf.EvenFooter != "" {
			buf = append(buf, `<evenFooter>`...)
			buf = xlsxAppendXStringXML(buf, hf.EvenFooter)
			buf = append(buf, `</evenFooter>`...)
		}
		if hf.FirstHeader != "" {
			buf = append(buf, `<firstHeader>`...)
			buf = xlsxAppendXStringXML(buf, hf.FirstHeader)
			buf = append(buf, `</firstHeader>`...)
		}
		if hf.FirstFooter != "" {
			buf = append(buf, `<firstFooter>`...)
			buf = xlsxAppendXStringXML(buf, hf.FirstFooter)
			buf = append(buf, `</firstFooter>`...)
		}
		buf = append(buf, `</headerFooter>`...)
	}
	if drawingRID != "" {
		buf = append(buf, `<drawing r:id="`...)
		buf = append(buf, drawingRID...)
		buf = append(buf, `"/>`...)
	}
	if legacyHFRID != "" {
		buf = append(buf, `<legacyDrawingHF r:id="`...)
		buf = append(buf, legacyHFRID...)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</chartsheet>`...)
}

// xlsxAppendDrawingChartGraphicXML 输出经典Chart或带外层mc:AlternateContent的ChartEx图形框XML
// 入参: buf 目标字节缓冲, objID 绘图对象编号, name 图表名称, rid 图表部件关系ID, isEx 是否为ChartEx扩展图表, cx 图形宽度EMU, cy 图形高度EMU
// 返回: []byte 追加图表图形框XML后的字节切片
func xlsxAppendDrawingChartGraphicXML(buf []byte, objID int, name, rid string, isEx bool, cx, cy int64) []byte {
	if isEx {
		fbCX, fbCY := cx, cy
		if fbCX <= 0 {
			fbCX = 4572000
		}
		if fbCY <= 0 {
			fbCY = 2794000
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">`...)
		buf = append(buf, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		buf = append(buf, `"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="`+chartExNS+`"><cx:chart xmlns:cx="`+chartExNS+`" xmlns:r="`+xlsxNSRels+`" r:id="`+rid+`"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>`...)
		buf = append(buf, `<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, fbCX, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, fbCY, 10)
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="1100"/><a:t>ChartEx</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`...)
		return buf
	}
	buf = append(buf, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
	buf = strconv.AppendInt(buf, int64(objID), 10)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
	buf = strconv.AppendInt(buf, cx, 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, cy, 10)
	buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="`+chartNSChart+`"><c:chart xmlns:c="`+chartNSChart+`" xmlns:r="`+xlsxNSRels+`" r:id="`+rid+`"/></a:graphicData></a:graphic></xdr:graphicFrame>`...)
	return buf
}

// xlsxBuildChartSheetDrawingXML 为独立图表工作表生成含absoluteAnchor的绘图XML
// 入参: charts 锚定图表切片, chartRIDs 图表关系ID切片, chartIsEx 对应是否为ChartEx标志切片
// 返回: []byte 图表工作表绘图XML字节切片
func xlsxBuildChartSheetDrawingXML(charts []SheetChart, chartRIDs []string, chartIsEx []bool) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<xdr:wsDr xmlns:xdr="`+xlsxNSXdr+`" xmlns:a="`+xlsxNSA+`" xmlns:r="`+xlsxNSRels+`">`...)
	for i, ch := range charts {
		rid := chartRIDs[i]
		name := ch.Name
		if name == "" {
			name = "Chart " + strconv.Itoa(i+1)
		}
		isEx := i < len(chartIsEx) && chartIsEx[i]
		buf = append(buf, `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9271000" cy="6096000"/>`...)
		buf = xlsxAppendDrawingChartGraphicXML(buf, i+2, name, rid, isEx, 0, 0)
		buf = append(buf, `<xdr:clientData/></xdr:absoluteAnchor>`...)
	}
	return append(buf, `</xdr:wsDr>`...)
}

// xlsxBuildHeaderFooterVML 为工作表页眉页脚&G图片生成标准legacyDrawingHF配套VML部件XML
// 入参: hfImages 按槽位索引的页眉页脚图片映射, rids 按槽位索引的图片关系ID映射
// 返回: []byte 页眉页脚VML部件XML字节切片
func xlsxBuildHeaderFooterVML(hfImages map[string]SheetHeaderFooterImage, rids map[string]string) []byte {
	keys := make([]string, 0, len(hfImages))
	for k := range hfImages {
		if rids[k] != "" {
			keys = append(keys, k)
		}
	}
	sort.Strings(keys)
	var buf []byte
	buf = append(buf, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">`...)
	buf = append(buf, `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>`...)
	buf = append(buf, `<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>`...)
	for idx, k := range keys {
		img := hfImages[k]
		w := img.Width
		if w <= 0 {
			w = 48
		}
		h := img.Height
		if h <= 0 {
			h = 24
		}
		buf = append(buf, `<v:shape id="`...)
		buf = appendXMLEscaped(buf, k)
		buf = append(buf, `" o:spid="_x0000_s`...)
		buf = strconv.AppendInt(buf, int64(1025+idx), 10)
		buf = append(buf, `" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:`...)
		buf = append(buf, xlsxFormatFloatTrim(w, 2)...)
		buf = append(buf, `pt;height:`...)
		buf = append(buf, xlsxFormatFloatTrim(h, 2)...)
		buf = append(buf, `pt;z-index:`...)
		buf = strconv.AppendInt(buf, int64(idx+1), 10)
		buf = append(buf, `"><v:imagedata o:relid="`...)
		buf = append(buf, rids[k]...)
		buf = append(buf, `" o:title="`...)
		buf = appendXMLEscaped(buf, k)
		buf = append(buf, '"')
		if img.Crop.Width() > 0 && img.Crop.Height() > 0 && (img.Crop.Min.X > 0 || img.Crop.Min.Y > 0 || img.Crop.Max.X < 1 || img.Crop.Max.Y < 1) {
			if img.Crop.Min.X > 0 {
				buf = append(buf, ` cropleft="`+xlsxFormatFloatTrim(img.Crop.Min.X*65536.0, 0)+`f"`...)
			}
			if img.Crop.Min.Y > 0 {
				buf = append(buf, ` croptop="`+xlsxFormatFloatTrim(img.Crop.Min.Y*65536.0, 0)+`f"`...)
			}
			if img.Crop.Max.X < 1 {
				buf = append(buf, ` cropright="`+xlsxFormatFloatTrim((1.0-img.Crop.Max.X)*65536.0, 0)+`f"`...)
			}
			if img.Crop.Max.Y < 1 {
				buf = append(buf, ` cropbottom="`+xlsxFormatFloatTrim((1.0-img.Crop.Max.Y)*65536.0, 0)+`f"`...)
			}
		}
		if img.Grayscale {
			buf = append(buf, ` grayscale="t"`...)
		}
		if img.HasGain {
			buf = append(buf, ` gain="`+xlsxFormatFloatTrim(img.Gain*65536.0, 0)+`f"`...)
		}
		if img.HasBlack {
			buf = append(buf, ` blacklevel="`+xlsxFormatFloatTrim(img.BlackLevel*65536.0, 0)+`f"`...)
		}
		buf = append(buf, `/></v:shape>`...)
	}
	return append(buf, `</xml>`...)
}

// xlsxBuildPersonsXML 生成Office 365现代线程批注作者目录xl/persons/person.xml
// 入参: persons 批注作者档案切片
// 返回: []byte 作者目录XML字节切片
func xlsxBuildPersonsXML(persons []WorkbookCommentPerson) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<personList xmlns="`+xlsxNSThreaded+`">`...)
	for _, p := range persons {
		buf = append(buf, `<person displayName="`...)
		buf = xlsxAppendXStringXML(buf, p.DisplayName)
		buf = append(buf, `" id="`...)
		buf = appendXMLEscaped(buf, p.ID)
		buf = append(buf, '"')
		if p.UserID != "" {
			buf = append(buf, ` userId="`...)
			buf = xlsxAppendXStringXML(buf, p.UserID)
			buf = append(buf, '"')
		}
		if p.ProviderID != "" {
			buf = append(buf, ` providerId="`...)
			buf = appendXMLEscaped(buf, p.ProviderID)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	}
	return append(buf, `</personList>`...)
}

// xlsxBuildThreadedCommentsXML 生成Office 365现代线程批注xl/threadedComments/threadedCommentN.xml
// 入参: comments 线程批注切片, personIDByAuthor 作者名至PersonID的映射
// 返回: []byte 线程批注XML字节切片
func xlsxBuildThreadedCommentsXML(comments []SheetComment, personIDByAuthor map[string]string) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<ThreadedComments xmlns="`+xlsxNSThreaded+`">`...)
	for idx, cm := range comments {
		if !cm.Threaded {
			continue
		}
		cid := cm.ID
		if cid == "" {
			cid = fmt.Sprintf("{00000000-0000-0000-0000-%012d}", idx+1)
		}
		pid := cm.PersonID
		if pid == "" {
			pid = personIDByAuthor[cm.Author]
		}
		dt := cm.Date
		if dt == "" {
			dt = time.Now().UTC().Format("2006-01-02T15:04:05.00")
		}
		buf = append(buf, `<threadedComment ref="`...)
		buf = append(buf, xlsxFormatCellRef(max(0, cm.Row), max(0, cm.Col))...)
		buf = append(buf, `" dT="`...)
		buf = appendXMLEscaped(buf, dt)
		buf = append(buf, `" personId="`...)
		buf = appendXMLEscaped(buf, pid)
		buf = append(buf, `" id="`...)
		buf = appendXMLEscaped(buf, cid)
		buf = append(buf, '"')
		if cm.ParentID != "" {
			buf = append(buf, ` parentId="`...)
			buf = appendXMLEscaped(buf, cm.ParentID)
			buf = append(buf, '"')
		}
		if cm.Done {
			buf = append(buf, ` done="1"`...)
		}
		buf = append(buf, `><text>`...)
		buf = xlsxAppendXStringXML(buf, cm.Text)
		buf = append(buf, `</text></threadedComment>`...)
	}
	return append(buf, `</ThreadedComments>`...)
}

// xlsxBuildMetadataXML 统一生成xl/metadata.xml（合并XLDAPR动态数组溢出标记与XLRICHVALUE单元格内嵌图片映射）
// 入参: hasDynamicArray 是否包含动态数组公式, richCount 单元格内嵌图片总数
// 返回: []byte 工作簿metadata.xml字节切片
func xlsxBuildMetadataXML(hasDynamicArray bool, richCount int) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<metadata xmlns="`+xlsxNSMain+`" xmlns:xda="`+xlsxNSXDA+`">`...)
	typeCount := 0
	daTypeIdx := 0
	rvTypeIdx := 0
	if hasDynamicArray {
		typeCount++
		daTypeIdx = typeCount
	}
	if richCount > 0 {
		typeCount++
		rvTypeIdx = typeCount
	}
	buf = append(buf, `<metadataTypes count="`...)
	buf = strconv.AppendInt(buf, int64(typeCount), 10)
	buf = append(buf, `">`...)
	if hasDynamicArray {
		buf = append(buf, `<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`...)
	}
	if richCount > 0 {
		buf = append(buf, `<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`...)
	}
	buf = append(buf, `</metadataTypes>`...)
	if hasDynamicArray {
		buf = append(buf, `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="`+xlsxExtURIDynamicArray+`"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>`...)
	}
	if richCount > 0 {
		buf = append(buf, `<futureMetadata name="XLRICHVALUE" count="`...)
		buf = strconv.AppendInt(buf, int64(richCount), 10)
		buf = append(buf, `">`...)
		for i := 0; i < richCount; i++ {
			buf = append(buf, `<bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><xlrd:rvb xmlns:xlrd="`+xlsxNSRichData+`" i="`...)
			buf = strconv.AppendInt(buf, int64(i), 10)
			buf = append(buf, `"/></ext></extLst></bk>`...)
		}
		buf = append(buf, `</futureMetadata>`...)
	}
	if hasDynamicArray {
		buf = append(buf, `<cellMetadata count="1"><bk><rc t="`...)
		buf = strconv.AppendInt(buf, int64(daTypeIdx), 10)
		buf = append(buf, `" v="0"/></bk></cellMetadata>`...)
	}
	if richCount > 0 {
		buf = append(buf, `<valueMetadata count="`...)
		buf = strconv.AppendInt(buf, int64(richCount), 10)
		buf = append(buf, `">`...)
		for i := 0; i < richCount; i++ {
			buf = append(buf, `<bk><rc t="`...)
			buf = strconv.AppendInt(buf, int64(rvTypeIdx), 10)
			buf = append(buf, `" v="`...)
			buf = strconv.AppendInt(buf, int64(i), 10)
			buf = append(buf, `"/></bk>`...)
		}
		buf = append(buf, `</valueMetadata>`...)
	}
	return append(buf, `</metadata>`...)
}

// xlsxBuildRichDataParts 生成Place in Cell内嵌图片所需的rdrichvaluestructure、rdrichvalue与richValueRel三个XML部件
// 入参: items 待写入的单元格内嵌图片条目切片
// 返回: []byte 富值结构定义XML, []byte 富值数据XML, []byte 富值媒体关系XML
func xlsxBuildRichDataParts(items []xlsxRichImageWriteItem) (structXML, rvXML, relXML []byte) {
	structXML = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<rvStructures xmlns="` + xlsxNSRichData + `" count="1">` +
		`<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="AltText" t="s"/></s>` +
		`</rvStructures>`)
	var rvBuf []byte
	rvBuf = append(rvBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	rvBuf = append(rvBuf, `<rvData xmlns="`+xlsxNSRichData+`" count="`...)
	rvBuf = strconv.AppendInt(rvBuf, int64(len(items)), 10)
	rvBuf = append(rvBuf, `">`...)
	var relBuf []byte
	relBuf = append(relBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	relBuf = append(relBuf, `<richValueRels xmlns="`+xlsxNSRichData2+`" xmlns:r="`+xlsxNSRels+`">`...)
	for i, it := range items {
		rvBuf = append(rvBuf, `<rv s="0"><v>`...)
		rvBuf = strconv.AppendInt(rvBuf, int64(i), 10)
		rvBuf = append(rvBuf, `</v><v>5</v><v>`...)
		rvBuf = xlsxAppendXStringXML(rvBuf, it.alt)
		rvBuf = append(rvBuf, `</v></rv>`...)
		relBuf = append(relBuf, `<rel r:id="rId`...)
		relBuf = strconv.AppendInt(relBuf, int64(i+1), 10)
		relBuf = append(relBuf, `"/>`...)
	}
	rvBuf = append(rvBuf, `</rvData>`...)
	relBuf = append(relBuf, `</richValueRels>`...)
	return structXML, rvBuf, relBuf
}

// xlsxBuildFeaturePropertyBagXML 生成Office 365原生复选框属性袋部件xl/featurePropertyBag/featurePropertyBag.xml
// 返回: []byte 复选框属性袋XML字节切片
func xlsxBuildFeaturePropertyBagXML() []byte {
	return []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<FeaturePropertyBags xmlns="` + xlsxNSFeatureBag + `">` +
		`<bag type="Checkbox"/>` +
		`<bag type="XFControls"><bagId k="CellControl">0</bagId></bag>` +
		`</FeaturePropertyBags>`)
}

// xlsxWriteCFVOXML 序列化单个条件格式阈值对象<cfvo>
// 入参: buf 目标字节缓冲, vo 条件格式阈值对象
// 返回: []byte 追加cfvo节点后的字节切片
func xlsxWriteCFVOXML(buf []byte, vo ConditionalFormatValue) []byte {
	buf = append(buf, `<cfvo type="`...)
	buf = appendXMLEscaped(buf, vo.Type)
	buf = append(buf, '"')
	if vo.Value != "" {
		buf = append(buf, ` val="`...)
		buf = appendXMLEscaped(buf, vo.Value)
		buf = append(buf, '"')
	}
	if vo.GTE != nil && !*vo.GTE {
		buf = append(buf, ` gte="0"`...)
	}
	return append(buf, `/>`...)
}

// xlsxBuildDrawingXML 生成符合SpreadsheetDrawing规范的工作表图片（支持SVG+PNG双存）、矢量形状与原生/ChartEx图表XML
// 入参: images 锚定图片切片, imgRIDs 图片关系ID切片, shapes 锚定形状切片, charts 锚定图表切片, chartRIDs 图表关系ID切片, chartIsEx 对应ChartEx标志切片
// 返回: []byte 工作表绘图XML字节切片
func xlsxBuildDrawingXML(images []SheetImage, imgRIDs []xlsxDrawImageRIDs, shapes []SheetShape, charts []SheetChart, chartRIDs []string, chartIsEx []bool) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<xdr:wsDr xmlns:xdr="`+xlsxNSXdr+`" xmlns:a="`+xlsxNSA+`" xmlns:r="`+xlsxNSRels+`" xmlns:mc="`+nsMarkupCompat+`">`...)
	writeAnchorStart := func(abs, oneCell bool, fCol, fRow int, fColOff, fRowOff float64, tCol, tRow int, tColOff, tRowOff, w, h, absX, absY float64) (string, int64, int64) {
		cx := int64(math.Round(max(w, 1) * emuPerPt))
		cy := int64(math.Round(max(h, 1) * emuPerPt))
		if abs {
			buf = append(buf, `<xdr:absoluteAnchor><xdr:pos x="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(absX*emuPerPt)), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(absY*emuPerPt)), 10)
			buf = append(buf, `"/><xdr:ext cx="`...)
			buf = strconv.AppendInt(buf, cx, 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, cy, 10)
			buf = append(buf, `"/>`...)
			return `</xdr:absoluteAnchor>`, cx, cy
		}
		useOne := oneCell || (w > 0 && h > 0 && tCol <= 0 && tRow <= 0 && tColOff == 0 && tRowOff == 0)
		if useOne {
			buf = append(buf, `<xdr:oneCellAnchor>`...)
		} else {
			buf = append(buf, `<xdr:twoCellAnchor>`...)
		}
		buf = append(buf, `<xdr:from><xdr:col>`...)
		buf = strconv.AppendInt(buf, int64(max(0, fCol)), 10)
		buf = append(buf, `</xdr:col><xdr:colOff>`...)
		buf = strconv.AppendInt(buf, int64(math.Round(fColOff*emuPerPt)), 10)
		buf = append(buf, `</xdr:colOff><xdr:row>`...)
		buf = strconv.AppendInt(buf, int64(max(0, fRow)), 10)
		buf = append(buf, `</xdr:row><xdr:rowOff>`...)
		buf = strconv.AppendInt(buf, int64(math.Round(fRowOff*emuPerPt)), 10)
		buf = append(buf, `</xdr:rowOff></xdr:from>`...)
		if useOne {
			buf = append(buf, `<xdr:ext cx="`...)
			buf = strconv.AppendInt(buf, cx, 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, cy, 10)
			buf = append(buf, `"/>`...)
			return `</xdr:oneCellAnchor>`, cx, cy
		}
		if tCol < fCol {
			tCol = fCol + 2
		}
		if tRow < fRow {
			tRow = fRow + 4
		}
		buf = append(buf, `<xdr:to><xdr:col>`...)
		buf = strconv.AppendInt(buf, int64(tCol), 10)
		buf = append(buf, `</xdr:col><xdr:colOff>`...)
		buf = strconv.AppendInt(buf, int64(math.Round(tColOff*emuPerPt)), 10)
		buf = append(buf, `</xdr:colOff><xdr:row>`...)
		buf = strconv.AppendInt(buf, int64(tRow), 10)
		buf = append(buf, `</xdr:row><xdr:rowOff>`...)
		buf = strconv.AppendInt(buf, int64(math.Round(tRowOff*emuPerPt)), 10)
		buf = append(buf, `</xdr:rowOff></xdr:to>`...)
		return `</xdr:twoCellAnchor>`, cx, cy
	}
	objID := 2
	for i, img := range images {
		pair := imgRIDs[i]
		closeTag, cx, cy := writeAnchorStart(img.Absolute, img.OneCell, img.FromCol, img.FromRow, img.FromColOff, img.FromRowOff, img.ToCol, img.ToRow, img.ToColOff, img.ToRowOff, img.Width, img.Height, img.AbsX, img.AbsY)
		name := img.Name
		if name == "" {
			name = "Picture " + strconv.Itoa(i+1)
		}
		buf = append(buf, `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		objID++
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		if img.Alt != "" {
			buf = append(buf, `" descr="`...)
			buf = appendXMLEscaped(buf, img.Alt)
		}
		buf = append(buf, `"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`...)
		buf = append(buf, `<xdr:blipFill><a:blip r:embed="`...)
		buf = append(buf, pair.mainRID...)
		if pair.svgRID != "" {
			buf = append(buf, `"><a:extLst><a:ext uri="`+xlsxExtURISVGBlip+`"><asvg:svgBlip xmlns:asvg="`+xlsxNSSVGBlip+`" r:embed="`+pair.svgRID+`"/></a:ext></a:extLst></a:blip>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		if img.Crop.Width() > 0 && img.Crop.Height() > 0 && (img.Crop.Min.X > 0 || img.Crop.Min.Y > 0 || img.Crop.Max.X < 1 || img.Crop.Max.Y < 1) {
			l := int64(math.Round(clamp01(img.Crop.Min.X) * 100000.0))
			t := int64(math.Round(clamp01(img.Crop.Min.Y) * 100000.0))
			r := int64(math.Round(clamp01(1.0-img.Crop.Max.X) * 100000.0))
			b := int64(math.Round(clamp01(1.0-img.Crop.Max.Y) * 100000.0))
			buf = append(buf, `<a:srcRect l="`...)
			buf = strconv.AppendInt(buf, l, 10)
			buf = append(buf, `" t="`...)
			buf = strconv.AppendInt(buf, t, 10)
			buf = append(buf, `" r="`...)
			buf = strconv.AppendInt(buf, r, 10)
			buf = append(buf, `" b="`...)
			buf = strconv.AppendInt(buf, b, 10)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm`...)
		if img.Rotation != 0 {
			buf = append(buf, ` rot="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(img.Rotation*60000.0)), 10)
			buf = append(buf, '"')
		}
		if img.FlipH {
			buf = append(buf, ` flipH="1"`...)
		}
		if img.FlipV {
			buf = append(buf, ` flipV="1"`...)
		}
		buf = append(buf, `><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="`...)
		prst := img.PresetGeom
		if prst == "" {
			prst = "rect"
		}
		buf = appendXMLEscaped(buf, prst)
		buf = append(buf, `"><a:avLst/></a:prstGeom>`...)
		if img.Stroke != nil && img.Stroke.Style != "" {
			hex := "000000"
			if img.Stroke.Color != nil {
				hex = xlsxColorToARGBHex(*img.Stroke.Color)[2:]
			}
			wPt, _, _ := xlsxBorderStrokeSpec(img.Stroke.Style, 1.0)
			buf = append(buf, `<a:ln w="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(wPt*emuPerPt)), 10)
			buf = append(buf, `"><a:solidFill><a:srgbClr val="`...)
			buf = append(buf, hex...)
			buf = append(buf, `"/></a:solidFill></a:ln>`...)
		}
		buf = append(buf, `</xdr:spPr></xdr:pic><xdr:clientData/>`...)
		buf = append(buf, closeTag...)
	}
	for i, sh := range shapes {
		closeTag, cx, cy := writeAnchorStart(sh.Absolute, sh.OneCell, sh.FromCol, sh.FromRow, sh.FromColOff, sh.FromRowOff, sh.ToCol, sh.ToRow, sh.ToColOff, sh.ToRowOff, sh.Width, sh.Height, sh.AbsX, sh.AbsY)
		name := sh.Name
		if name == "" {
			name = "Shape " + strconv.Itoa(i+1)
		}
		prst := sh.PresetGeom
		if prst == "" {
			prst = "rect"
		}
		buf = append(buf, `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		objID++
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		buf = append(buf, `"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm`...)
		if sh.Rotation != 0 {
			buf = append(buf, ` rot="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(sh.Rotation*60000.0)), 10)
			buf = append(buf, '"')
		}
		if sh.FlipH {
			buf = append(buf, ` flipH="1"`...)
		}
		if sh.FlipV {
			buf = append(buf, ` flipV="1"`...)
		}
		buf = append(buf, `><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="`...)
		buf = appendXMLEscaped(buf, prst)
		buf = append(buf, `"><a:avLst/></a:prstGeom>`...)
		if sh.FillColor != nil {
			buf = append(buf, `<a:solidFill><a:srgbClr val="`...)
			buf = append(buf, xlsxColorToARGBHex(*sh.FillColor)[2:]...)
			buf = append(buf, `"/></a:solidFill>`...)
		}
		if sh.Stroke != nil && sh.Stroke.Style != "" {
			hex := "000000"
			if sh.Stroke.Color != nil {
				hex = xlsxColorToARGBHex(*sh.Stroke.Color)[2:]
			}
			wPt, _, _ := xlsxBorderStrokeSpec(sh.Stroke.Style, 1.0)
			buf = append(buf, `<a:ln w="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(wPt*emuPerPt)), 10)
			buf = append(buf, `"><a:solidFill><a:srgbClr val="`...)
			buf = append(buf, hex...)
			buf = append(buf, `"/></a:solidFill></a:ln>`...)
		}
		buf = append(buf, `</xdr:spPr>`...)
		if sh.Text != "" {
			buf = append(buf, `<xdr:txBody><a:bodyPr wrap="square"`...)
			if sh.VAlign != "" {
				anc := "t"
				if strings.EqualFold(sh.VAlign, "center") {
					anc = "ctr"
				} else if strings.EqualFold(sh.VAlign, "bottom") {
					anc = "b"
				}
				buf = append(buf, ` anchor="`+anc+`"`...)
			}
			buf = append(buf, `/><a:lstStyle/>`...)
			normTxt := strings.ReplaceAll(strings.ReplaceAll(sh.Text, "\r\n", "\n"), "\r", "\n")
			paras := strings.Split(normTxt, "\n")
			algn := ""
			if sh.HAlign != "" {
				algn = "l"
				if strings.EqualFold(sh.HAlign, "center") {
					algn = "ctr"
				} else if strings.EqualFold(sh.HAlign, "right") {
					algn = "r"
				}
			}
			appendRPrAttrs := func(tag string) {
				buf = append(buf, '<')
				buf = append(buf, tag...)
				buf = append(buf, ` lang="zh-CN"`...)
				if sh.FontSize > 0 {
					buf = append(buf, ` sz="`...)
					buf = strconv.AppendInt(buf, int64(math.Round(sh.FontSize*100.0)), 10)
					buf = append(buf, '"')
				}
				if sh.Bold {
					buf = append(buf, ` b="1"`...)
				}
				buf = append(buf, '>')
				if sh.TextColor != nil {
					buf = append(buf, `<a:solidFill><a:srgbClr val="`...)
					buf = append(buf, xlsxColorToARGBHex(*sh.TextColor)[2:]...)
					buf = append(buf, `"/></a:solidFill>`...)
				}
				if sh.FontFamily != "" {
					buf = append(buf, `<a:latin typeface="`...)
					buf = appendXMLEscaped(buf, sh.FontFamily)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</`...)
				buf = append(buf, tag...)
				buf = append(buf, '>')
			}
			for _, para := range paras {
				buf = append(buf, `<a:p>`...)
				if algn != "" {
					buf = append(buf, `<a:pPr algn="`+algn+`"/>`...)
				}
				if para != "" {
					buf = append(buf, `<a:r>`...)
					appendRPrAttrs("a:rPr")
					buf = append(buf, `<a:t>`...)
					buf = appendXMLEscaped(buf, para)
					buf = append(buf, `</a:t></a:r>`...)
				} else {
					appendRPrAttrs("a:endParaRPr")
				}
				buf = append(buf, `</a:p>`...)
			}
			buf = append(buf, `</xdr:txBody>`...)
		}
		buf = append(buf, `</xdr:sp><xdr:clientData/>`...)
		buf = append(buf, closeTag...)
	}
	for i, ch := range charts {
		rid := chartRIDs[i]
		w, h := ch.Width, ch.Height
		if w <= 0 && ch.ToCol <= ch.FromCol {
			w = 360
		}
		if h <= 0 && ch.ToRow <= ch.FromRow {
			h = 220
		}
		closeTag, cx, cy := writeAnchorStart(ch.Absolute, ch.OneCell, ch.FromCol, ch.FromRow, ch.FromColOff, ch.FromRowOff, ch.ToCol, ch.ToRow, ch.ToColOff, ch.ToRowOff, w, h, ch.AbsX, ch.AbsY)
		name := ch.Name
		if name == "" {
			name = "Chart " + strconv.Itoa(i+1)
		}
		isEx := i < len(chartIsEx) && chartIsEx[i]
		buf = xlsxAppendDrawingChartGraphicXML(buf, objID, name, rid, isEx, cx, cy)
		objID++
		buf = append(buf, `<xdr:clientData/>`...)
		buf = append(buf, closeTag...)
	}
	buf = append(buf, `</xdr:wsDr>`...)
	return buf
}

// xlsxBuildCommentVML 生成与Excel批注配套的经典VML批注框宿主部件XML
// 入参: comments 工作表传统批注切片
// 返回: []byte 批注框VML部件XML字节切片
func xlsxBuildCommentVML(comments []SheetComment) []byte {
	sorted := make([]SheetComment, len(comments))
	copy(sorted, comments)
	sort.Slice(sorted, func(a, b int) bool {
		if sorted[a].Row != sorted[b].Row {
			return sorted[a].Row < sorted[b].Row
		}
		return sorted[a].Col < sorted[b].Col
	})
	var buf []byte
	buf = append(buf, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">`...)
	buf = append(buf, `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>`...)
	buf = append(buf, `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`...)
	for idx, cm := range sorted {
		r := max(cm.Row, 0)
		c := max(cm.Col, 0)
		c1, c1Off := c+1, 15
		r1, r1Off := max(r-1, 0), 2
		c2, c2Off := c+3, 31
		r2, r2Off := r+3, 1
		if cm.HasAnchor {
			c1 = max(cm.FromCol, 0)
			c1Off = int(math.Round(cm.FromColOff * 96.0 / 72.0))
			r1 = max(cm.FromRow, 0)
			r1Off = int(math.Round(cm.FromRowOff * 96.0 / 72.0))
			c2 = max(cm.ToCol, c1)
			c2Off = int(math.Round(cm.ToColOff * 96.0 / 72.0))
			r2 = max(cm.ToRow, r1)
			r2Off = int(math.Round(cm.ToRowOff * 96.0 / 72.0))
		}
		vis := "hidden"
		if cm.Visible != nil && *cm.Visible {
			vis = "visible"
		}
		buf = append(buf, `<v:shape id="_x0000_s`...)
		buf = strconv.AppendInt(buf, int64(1025+idx), 10)
		buf = append(buf, `" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:`...)
		buf = strconv.AppendInt(buf, int64(idx+1), 10)
		buf = append(buf, `;visibility:`+vis+`" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>`...)
		buf = strconv.AppendInt(buf, int64(c1), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(c1Off), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(r1), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(r1Off), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(c2), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(c2Off), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(r2), 10)
		buf = append(buf, `, `...)
		buf = strconv.AppendInt(buf, int64(r2Off), 10)
		buf = append(buf, `</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>`...)
		buf = strconv.AppendInt(buf, int64(r), 10)
		buf = append(buf, `</x:Row><x:Column>`...)
		buf = strconv.AppendInt(buf, int64(c), 10)
		buf = append(buf, `</x:Column>`...)
		if vis == "visible" {
			buf = append(buf, `<x:Visible/>`...)
		}
		buf = append(buf, `</x:ClientData></v:shape>`...)
	}
	return append(buf, `</xml>`...)
}

// xlsxBuildOPC 将完整工作簿序列化并装配为标准OPC写出器（含OPC增量保真、独立图表表、主题、超级表、传统与线程批注、动态数组、内嵌图片、复选框、页眉页脚VML、超链接、背景与绘图）
// 入参: wb 待写出工作簿实例, cfg 写出配置
// 返回: *opcWriter 装配完成的OPC写出器, error 参数或部件构建错误
func xlsxBuildOPC(wb *Workbook, cfg writeConfig) (*opcWriter, error) {
	opc := newOPCWriter()
	if cfg.hasCompressionLevel {
		opc.setCompressionLevel(cfg.compressionLevel)
	}
	props := wb.Properties
	if cfg.hasProps {
		props = cfg.props
	}
	if props.Application == "" {
		props.Application = "ooxgo"
	}
	opc.setProperties(props)
	opc.addRootRel("rId1", relTypeOfficeDocument, "xl/workbook.xml")
	preserve := wb.srcPkg != nil && cfg.shouldPreserveOriginal()
	srcWBPath := "xl/workbook.xml"
	wbContentType := ctExcelMain
	managedParts := map[string]bool{
		"xl/workbook.xml":      true,
		"xl/styles.xml":        true,
		"xl/sharedstrings.xml": true,
		"xl/calcchain.xml":     true,
		"docprops/core.xml":    true,
		"docprops/app.xml":     true,
		"docprops/custom.xml":  true,
	}
	if preserve {
		srcWBPath = xlsxFindWorkbookPath(wb.srcPkg)
		managedParts[normalizeOPCPartName(srcWBPath)] = true
		if origCT := wb.srcPkg.contentType(srcWBPath); origCT == ctExcelMacro || origCT == ctExcelTemplate || origCT == ctExcelMacroTemplate || origCT == ctExcelMain {
			wbContentType = origCT
		}
		for _, part := range wb.srcPkg.listParts() {
			low := normalizeOPCPartName(part)
			if strings.HasPrefix(low, "xl/worksheets/") || strings.HasPrefix(low, "xl/chartsheets/") || strings.HasPrefix(low, "xl/drawings/") || strings.HasPrefix(low, "xl/charts/") || strings.HasPrefix(low, "xl/tables/") || strings.HasPrefix(low, "xl/comments") || strings.HasPrefix(low, "xl/threadedcomments/") {
				managedParts[low] = true
			}
		}
	}
	date1904 := wb.Date1904
	sheets := wb.Sheets
	if len(sheets) == 0 {
		sheets = []*Sheet{{
			Name:             "Sheet1",
			DefaultColWidth:  xlsxDefaultColWidthPt,
			DefaultRowHeight: xlsxDefaultRowHeightPt,
			PageSetup:        DefaultSheetPageSetup(),
			MaxRow:           -1,
			MaxCol:           -1,
		}}
	}
	names := xlsxDeduplicateSheetNames(sheets)
	ss := xlsxNewSSBuilder()
	sb := xlsxNewStyleBuilder(wb.NormalFontFamily, wb.normalFontScheme, wb.NormalFontSize)
	wbMDW := xlsxMeasureMDW(nil, wb.NormalFontFamily, wb.NormalFontSize)
	mediaSeq := 0
	drawingSeq := 0
	chartSeq := 0
	chartExSeq := 0
	chartStyleSeq := 0
	tableSeq := 0
	commentSeq := 0
	vmlSeq := 0
	wsSeq := 0
	csSeq := 0
	tcSeq := 0
	hasDynamicArray := false
	var richItems []xlsxRichImageWriteItem
	var allPersons []WorkbookCommentPerson
	personIDByAuthor := make(map[string]string)
	personSeenID := make(map[string]bool)
	for _, p := range wb.Persons {
		if p.ID != "" && !personSeenID[p.ID] {
			personSeenID[p.ID] = true
			allPersons = append(allPersons, p)
			if p.DisplayName != "" {
				personIDByAuthor[p.DisplayName] = p.ID
			}
		}
	}
	ensurePerson := func(author, pid string) string {
		if pid != "" {
			if !personSeenID[pid] {
				personSeenID[pid] = true
				dn := author
				if dn == "" {
					dn = "User"
				}
				allPersons = append(allPersons, WorkbookCommentPerson{ID: pid, DisplayName: dn, ProviderID: "None"})
				if _, exists := personIDByAuthor[dn]; !exists {
					personIDByAuthor[dn] = pid
				}
			}
			return pid
		}
		if author == "" {
			author = "User"
		}
		if existing, ok := personIDByAuthor[author]; ok {
			return existing
		}
		newID := fmt.Sprintf("{10000000-0000-0000-0000-%012d}", len(allPersons)+1)
		personSeenID[newID] = true
		personIDByAuthor[author] = newID
		allPersons = append(allPersons, WorkbookCommentPerson{ID: newID, DisplayName: author, ProviderID: "None"})
		return newID
	}
	activeSheet := wb.ActiveSheet
	if activeSheet < 0 || activeSheet >= len(sheets) {
		activeSheet = 0
	}
	for i, sh := range sheets {
		if sh == nil {
			sh = &Sheet{Name: names[i], PageSetup: DefaultSheetPageSetup(), MaxRow: -1, MaxCol: -1}
		}
		var sheetPart, sheetRelTarget, sheetRelType, sheetCT string
		if sh.IsChartSheet {
			csSeq++
			sheetPart = fmt.Sprintf("xl/chartsheets/sheet%d.xml", csSeq)
			sheetRelTarget = fmt.Sprintf("chartsheets/sheet%d.xml", csSeq)
			sheetRelType = xlsxRelChartsheet
			sheetCT = xlsxCTChartsheet
		} else {
			wsSeq++
			sheetPart = fmt.Sprintf("xl/worksheets/sheet%d.xml", wsSeq)
			sheetRelTarget = fmt.Sprintf("worksheets/sheet%d.xml", wsSeq)
			sheetRelType = xlsxRelWorksheet
			sheetCT = xlsxCTWorksheet
		}
		opc.addPartRel("xl/workbook.xml", fmt.Sprintf("rId%d", i+1), sheetRelType, sheetRelTarget)
		nextSheetRID := 1
		allocSheetRID := func() string {
			id := "rId" + strconv.Itoa(nextSheetRID)
			nextSheetRID++
			return id
		}
		sRels := xlsxSheetRelBuild{
			linkRIDs: make(map[xlsxMergeKey]string),
			cellVMs:  make(map[xlsxMergeKey]int),
			cellCMs:  make(map[xlsxMergeKey]int),
		}
		if len(sh.HeaderFooterImages) > 0 {
			vmlSeq++
			hfVMLPart := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlSeq)
			opc.setDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
			hfKeys := make([]string, 0, len(sh.HeaderFooterImages))
			for k, img := range sh.HeaderFooterImages {
				if len(img.Data) > 0 {
					hfKeys = append(hfKeys, k)
				}
			}
			sort.Strings(hfKeys)
			if len(hfKeys) > 0 {
				hfRIDs := make(map[string]string, len(hfKeys))
				for idxK, k := range hfKeys {
					img := sh.HeaderFooterImages[k]
					mediaSeq++
					ext, mime := normalizeImageExtAndCT(img.Data, img.Format)
					opc.setDefaultContentType(ext, mime)
					mediaPart := fmt.Sprintf("xl/media/image%d.%s", mediaSeq, ext)
					opc.addPart(mediaPart, "", img.Data)
					rid := "rId" + strconv.Itoa(idxK+1)
					hfRIDs[k] = rid
					opc.addPartRel(hfVMLPart, rid, relTypeImage, fmt.Sprintf("../media/image%d.%s", mediaSeq, ext))
				}
				opc.addPart(hfVMLPart, "", xlsxBuildHeaderFooterVML(sh.HeaderFooterImages, hfRIDs))
				sRels.legacyDrawingHFRID = allocSheetRID()
				opc.addPartRel(sheetPart, sRels.legacyDrawingHFRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlSeq))
			}
		}
		var validCharts []SheetChart
		for _, sc := range sh.Charts {
			if sc.Chart != nil {
				validCharts = append(validCharts, sc)
			}
		}
		if sh.IsChartSheet {
			if len(validCharts) > 0 {
				drawingSeq++
				drawPart := fmt.Sprintf("xl/drawings/drawing%d.xml", drawingSeq)
				sRels.drawingRID = allocSheetRID()
				opc.addPartRel(sheetPart, sRels.drawingRID, xlsxRelDrawing, fmt.Sprintf("../drawings/drawing%d.xml", drawingSeq))
				chartRIDs := make([]string, len(validCharts))
				chartIsEx := make([]bool, len(validCharts))
				for j, sc := range validCharts {
					ct, relType, prefix, isEx := chartPartMeta(sc.Chart)
					chartIsEx[j] = isEx
					seq := 0
					if isEx {
						chartExSeq++
						seq = chartExSeq
					} else {
						chartSeq++
						seq = chartSeq
					}
					chartPart := fmt.Sprintf("xl/charts/%s%d.xml", prefix, seq)
					opc.addPart(chartPart, ct, buildChartSpaceXML(sc.Chart))
					if stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
						chartStyleSeq++
						nextCRel := 1
						if len(stXML) > 0 {
							sf := fmt.Sprintf("style%d.xml", chartStyleSeq)
							opc.addPart("xl/charts/"+sf, chartStyleContentType, stXML)
							opc.addPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeStyle, sf)
							nextCRel++
						}
						if len(csXML) > 0 {
							cf := fmt.Sprintf("colors%d.xml", chartStyleSeq)
							opc.addPart("xl/charts/"+cf, chartColorStyleContentType, csXML)
							opc.addPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeColorStyle, cf)
						}
					}
					rid := "rId" + strconv.Itoa(j+1)
					chartRIDs[j] = rid
					opc.addPartRel(drawPart, rid, relType, fmt.Sprintf("../charts/%s%d.xml", prefix, seq))
				}
				opc.addPart(drawPart, xlsxCTDrawing, xlsxBuildChartSheetDrawingXML(validCharts, chartRIDs, chartIsEx))
			}
			opc.addPart(sheetPart, sheetCT, xlsxBuildChartSheetXML(sh, i, activeSheet, sRels.drawingRID, sRels.legacyDrawingHFRID))
			if preserve && sh.srcPartPath != "" {
				if err := opc.mergePreservedPartRels(wb.srcPkg, sh.srcPartPath, xlsxSkipChartSheetRels); err != nil {
					return nil, err
				}
			}
			continue
		}
		var validImgs []SheetImage
		for _, img := range sh.Images {
			if len(img.Data) > 0 {
				validImgs = append(validImgs, img)
			}
		}
		if len(validImgs) > 0 || len(sh.Shapes) > 0 || len(validCharts) > 0 {
			drawingSeq++
			drawPart := fmt.Sprintf("xl/drawings/drawing%d.xml", drawingSeq)
			drawRelFromSheet := fmt.Sprintf("../drawings/drawing%d.xml", drawingSeq)
			sRels.drawingRID = allocSheetRID()
			opc.addPartRel(sheetPart, sRels.drawingRID, xlsxRelDrawing, drawRelFromSheet)
			nextDrawRID := 1
			allocDrawRID := func() string {
				id := "rId" + strconv.Itoa(nextDrawRID)
				nextDrawRID++
				return id
			}
			imgRIDs := make([]xlsxDrawImageRIDs, len(validImgs))
			for j, img := range validImgs {
				ext, mime := normalizeImageExtAndCT(img.Data, img.Format)
				if ext == "svg" {
					mediaSeq++
					pngPart := fmt.Sprintf("xl/media/image%d.png", mediaSeq)
					opc.setDefaultContentType("png", "image/png")
					opc.addPart(pngPart, "", xlsxFallbackPNG)
					mainRID := allocDrawRID()
					opc.addPartRel(drawPart, mainRID, relTypeImage, fmt.Sprintf("../media/image%d.png", mediaSeq))
					mediaSeq++
					svgPart := fmt.Sprintf("xl/media/image%d.svg", mediaSeq)
					opc.setDefaultContentType("svg", "image/svg+xml")
					opc.addPart(svgPart, "", img.Data)
					svgRID := allocDrawRID()
					opc.addPartRel(drawPart, svgRID, relTypeImage, fmt.Sprintf("../media/image%d.svg", mediaSeq))
					imgRIDs[j] = xlsxDrawImageRIDs{mainRID: mainRID, svgRID: svgRID}
					continue
				}
				mediaSeq++
				opc.setDefaultContentType(ext, mime)
				mediaPart := fmt.Sprintf("xl/media/image%d.%s", mediaSeq, ext)
				opc.addPart(mediaPart, "", img.Data)
				rid := allocDrawRID()
				imgRIDs[j] = xlsxDrawImageRIDs{mainRID: rid}
				opc.addPartRel(drawPart, rid, relTypeImage, fmt.Sprintf("../media/image%d.%s", mediaSeq, ext))
			}
			chartRIDs := make([]string, len(validCharts))
			chartIsEx := make([]bool, len(validCharts))
			for j, sc := range validCharts {
				ct, relType, prefix, isEx := chartPartMeta(sc.Chart)
				chartIsEx[j] = isEx
				seq := 0
				if isEx {
					chartExSeq++
					seq = chartExSeq
				} else {
					chartSeq++
					seq = chartSeq
				}
				chartPart := fmt.Sprintf("xl/charts/%s%d.xml", prefix, seq)
				opc.addPart(chartPart, ct, buildChartSpaceXML(sc.Chart))
				if stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
					chartStyleSeq++
					nextCRel := 1
					if len(stXML) > 0 {
						sf := fmt.Sprintf("style%d.xml", chartStyleSeq)
						opc.addPart("xl/charts/"+sf, chartStyleContentType, stXML)
						opc.addPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeStyle, sf)
						nextCRel++
					}
					if len(csXML) > 0 {
						cf := fmt.Sprintf("colors%d.xml", chartStyleSeq)
						opc.addPart("xl/charts/"+cf, chartColorStyleContentType, csXML)
						opc.addPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeColorStyle, cf)
					}
				}
				rid := allocDrawRID()
				chartRIDs[j] = rid
				opc.addPartRel(drawPart, rid, relType, fmt.Sprintf("../charts/%s%d.xml", prefix, seq))
			}
			opc.addPart(drawPart, xlsxCTDrawing, xlsxBuildDrawingXML(validImgs, imgRIDs, sh.Shapes, validCharts, chartRIDs, chartIsEx))
		}
		if len(sh.BackgroundImage) > 0 {
			mediaSeq++
			ext, mime := normalizeImageExtAndCT(sh.BackgroundImage, sh.BackgroundFormat)
			opc.setDefaultContentType(ext, mime)
			mediaPart := fmt.Sprintf("xl/media/image%d.%s", mediaSeq, ext)
			opc.addPart(mediaPart, "", sh.BackgroundImage)
			sRels.bgPicRID = allocSheetRID()
			opc.addPartRel(sheetPart, sRels.bgPicRID, relTypeImage, fmt.Sprintf("../media/image%d.%s", mediaSeq, ext))
		}
		for _, tbl := range sh.Tables {
			tableSeq++
			tblPart := fmt.Sprintf("xl/tables/table%d.xml", tableSeq)
			rid := allocSheetRID()
			sRels.tableRIDs = append(sRels.tableRIDs, rid)
			opc.addPartRel(sheetPart, rid, relTypeTable, fmt.Sprintf("../tables/table%d.xml", tableSeq))
			opc.addPart(tblPart, xlsxCTTable, xlsxBuildTableXML(tbl, tableSeq))
		}
		if len(sh.Comments) > 0 {
			var threadedList []SheetComment
			var legacyList []SheetComment
			seenThreadedCell := make(map[xlsxMergeKey]bool)
			for _, cm := range sh.Comments {
				if cm.Threaded || cm.ID != "" || cm.ParentID != "" || cm.PersonID != "" || cm.Done || cm.Date != "" {
					cm.Threaded = true
					cm.PersonID = ensurePerson(cm.Author, cm.PersonID)
					threadedList = append(threadedList, cm)
					k := xlsxMergeKey{row: cm.Row, col: cm.Col}
					if !seenThreadedCell[k] {
						seenThreadedCell[k] = true
						legacyList = append(legacyList, SheetComment{
							Row:    cm.Row,
							Col:    cm.Col,
							Author: cm.Author,
							Text:   "[Threaded comment]\n" + cm.Text,
						})
					}
				} else {
					legacyList = append(legacyList, cm)
				}
			}
			if len(threadedList) > 0 {
				tcSeq++
				tcPart := fmt.Sprintf("xl/threadedComments/threadedComment%d.xml", tcSeq)
				rid := allocSheetRID()
				opc.addPartRel(sheetPart, rid, xlsxRelThreadedComments, fmt.Sprintf("../threadedComments/threadedComment%d.xml", tcSeq))
				opc.addPart(tcPart, xlsxCTThreadedComments, xlsxBuildThreadedCommentsXML(threadedList, personIDByAuthor))
			}
			if len(legacyList) > 0 {
				commentSeq++
				cmPart := fmt.Sprintf("xl/comments%d.xml", commentSeq)
				rid := allocSheetRID()
				opc.addPartRel(sheetPart, rid, relTypeComments, fmt.Sprintf("../comments%d.xml", commentSeq))
				opc.addPart(cmPart, xlsxCTComments, xlsxBuildCommentsXML(legacyList))
				vmlSeq++
				vmlPart := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlSeq)
				opc.setDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
				sRels.legacyDrawingRID = allocSheetRID()
				opc.addPartRel(sheetPart, sRels.legacyDrawingRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlSeq))
				opc.addPart(vmlPart, "", xlsxBuildCommentVML(legacyList))
			}
		}
		var hlCoords []xlsxMergeKey
		var richCoords []xlsxMergeKey
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				k := xlsxMergeKey{row: r, col: c}
				if cell.LinkURI != "" {
					hlCoords = append(hlCoords, k)
				}
				if cell.DynamicArray {
					hasDynamicArray = true
					sRels.cellCMs[k] = 1
				}
				if cell.Image != nil && len(cell.Image.Data) > 0 {
					richCoords = append(richCoords, k)
				}
			}
		}
		sort.Slice(richCoords, func(a, b int) bool {
			if richCoords[a].row != richCoords[b].row {
				return richCoords[a].row < richCoords[b].row
			}
			return richCoords[a].col < richCoords[b].col
		})
		for _, k := range richCoords {
			ci := sh.Rows[k.row][k.col].Image
			mediaSeq++
			ext, mime := normalizeImageExtAndCT(ci.Data, ci.Format)
			opc.setDefaultContentType(ext, mime)
			mediaPart := fmt.Sprintf("xl/media/image%d.%s", mediaSeq, ext)
			opc.addPart(mediaPart, "", ci.Data)
			richItems = append(richItems, xlsxRichImageWriteItem{
				mediaTarget: fmt.Sprintf("../media/image%d.%s", mediaSeq, ext),
				alt:         ci.Alt,
			})
			sRels.cellVMs[k] = len(richItems)
		}
		sort.Slice(hlCoords, func(a, b int) bool {
			if hlCoords[a].row != hlCoords[b].row {
				return hlCoords[a].row < hlCoords[b].row
			}
			return hlCoords[a].col < hlCoords[b].col
		})
		for _, k := range hlCoords {
			uri := sh.Rows[k.row][k.col].LinkURI
			rid := allocSheetRID()
			sRels.linkRIDs[k] = rid
			opc.addPartRelWithMode(sheetPart, rid, relTypeHyperlink, uri, "External")
		}
		shMDW := wbMDW
		if sh.normalFontFamily != "" || sh.normalFontSize > 0 {
			shMDW = xlsxMeasureMDW(nil, sh.normalFontFamily, sh.normalFontSize)
		}
		sheetXML := xlsxBuildSheetXML(sh, i, activeSheet, ss, sb, sRels, date1904, shMDW)
		opc.addPart(sheetPart, sheetCT, sheetXML)
		if preserve && sh.srcPartPath != "" {
			if err := opc.mergePreservedPartRels(wb.srcPkg, sh.srcPartPath, xlsxSkipWorksheetRels); err != nil {
				return nil, err
			}
		}
	}
	nextWBRID := len(sheets) + 1
	allocWBRID := func() string {
		id := "rId" + strconv.Itoa(nextWBRID)
		nextWBRID++
		return id
	}
	opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelStyles, "styles.xml")
	opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelSharedStrings, "sharedStrings.xml")
	hasOrigTheme := preserve && wb.srcPkg.hasPart("xl/theme/theme1.xml")
	if !hasOrigTheme {
		opc.addPartRel("xl/workbook.xml", allocWBRID(), relTypeTheme, "theme/theme1.xml")
		opc.addPart("xl/theme/theme1.xml", xlsxCTTheme, []byte(xlsxDefaultTheme1XML))
		managedParts["xl/theme/theme1.xml"] = true
	}
	skipWBRels := map[string]bool{
		xlsxRelWorksheet:     true,
		xlsxRelChartsheet:    true,
		xlsxRelStyles:        true,
		xlsxRelSharedStrings: true,
	}
	if !hasOrigTheme {
		skipWBRels[relTypeTheme] = true
	}
	if len(allPersons) > 0 {
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelPersons, "persons/person.xml")
		opc.addPart("xl/persons/person.xml", xlsxCTPersons, xlsxBuildPersonsXML(allPersons))
		managedParts["xl/persons/person.xml"] = true
		skipWBRels[xlsxRelPersons] = true
	}
	if hasDynamicArray || len(richItems) > 0 {
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelMetadata, "metadata.xml")
		opc.addPart("xl/metadata.xml", xlsxCTMetadata, xlsxBuildMetadataXML(hasDynamicArray, len(richItems)))
		managedParts["xl/metadata.xml"] = true
		skipWBRels[xlsxRelMetadata] = true
	}
	if len(richItems) > 0 {
		structXML, rvXML, relXML := xlsxBuildRichDataParts(richItems)
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValueStruct, "richData/rdrichvaluestructure.xml")
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValue, "richData/rdrichvalue.xml")
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValueRel, "richData/richValueRel.xml")
		opc.addPart("xl/richData/rdrichvaluestructure.xml", xlsxCTRichValueStruct, structXML)
		opc.addPart("xl/richData/rdrichvalue.xml", xlsxCTRichValue, rvXML)
		opc.addPart("xl/richData/richValueRel.xml", xlsxCTRichValueRel, relXML)
		for i, it := range richItems {
			opc.addPartRel("xl/richData/richValueRel.xml", "rId"+strconv.Itoa(i+1), relTypeImage, it.mediaTarget)
		}
		managedParts["xl/richdata/rdrichvaluestructure.xml"] = true
		managedParts["xl/richdata/rdrichvalue.xml"] = true
		managedParts["xl/richdata/richvaluerel.xml"] = true
		skipWBRels[xlsxRelRichValueStruct] = true
		skipWBRels[xlsxRelRichValue] = true
		skipWBRels[xlsxRelRichValueRel] = true
	}
	if sb.hasCheckbox {
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelFeaturePropertyBag, "featurePropertyBag/featurePropertyBag.xml")
		opc.addPart("xl/featurePropertyBag/featurePropertyBag.xml", xlsxCTFeaturePropertyBag, xlsxBuildFeaturePropertyBagXML())
		managedParts["xl/featurepropertybag/featurepropertybag.xml"] = true
		skipWBRels[xlsxRelFeaturePropertyBag] = true
	}
	opc.addPart("xl/workbook.xml", wbContentType, xlsxBuildWorkbookXML(sheets, names, wb.DefinedNames, date1904, activeSheet, wb.Protection, wb.FileSharing))
	opc.addPart("xl/styles.xml", xlsxCTStyles, sb.buildXML())
	opc.addPart("xl/sharedStrings.xml", xlsxCTSharedStrings, ss.buildXML())
	if preserve {
		if err := opc.mergePreservedPartRels(wb.srcPkg, srcWBPath, skipWBRels); err != nil {
			return nil, err
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if err := opc.copyPreservedParts(wb.srcPkg, managedParts, managedRootRels); err != nil {
			return nil, err
		}
	}
	opc.applyExtra(cfg)
	return opc, nil
}

// xlsxAdjustCellRange 按行列插入或删除规则调整单个零基矩形区域并返回是否保留
// 入参: m 待调整矩形区域, isRow 是否按行轴调整, at 插入或删除的零基起始位置, delta 偏移行数或列数（正增负删）
// 返回: CellRange 调整后的矩形区域, bool 区域是否仍有效保留
func xlsxAdjustCellRange(m CellRange, isRow bool, at, delta int) (CellRange, bool) {
	var valid bool
	if isRow {
		m.StartRow, m.EndRow, valid = xlsxAdjustAxisRangeForInsertDelete(m.StartRow, m.EndRow, at, delta, xlsxMaxRowIdx)
	} else {
		m.StartCol, m.EndCol, valid = xlsxAdjustAxisRangeForInsertDelete(m.StartCol, m.EndCol, at, delta, xlsxMaxColIdx)
	}
	return m, valid
}

// xlsxAdjustSqRef 按行列增删规则调整一组零基区域并同步生成规范sqref文本
// 入参: sqref 原始sqref文本, ranges 原始零基区域切片, isRow 是否按行轴调整, at 插入或删除的零基起始位置, delta 偏移行数或列数（正增负删）
// 返回: string 调整后的sqref文本, []CellRange 调整后的区域切片, bool 是否仍有有效区域保留
func xlsxAdjustSqRef(sqref string, ranges []CellRange, isRow bool, at, delta int) (string, []CellRange, bool) {
	src := ranges
	if len(src) == 0 && sqref != "" {
		src = xlsxParseSqRef(sqref)
	}
	if len(src) == 0 {
		return sqref, ranges, sqref != ""
	}
	var out []CellRange
	var parts []string
	for _, r := range src {
		if adj, ok := xlsxAdjustCellRange(r, isRow, at, delta); ok {
			out = append(out, adj)
			parts = append(parts, xlsxFormatRangeRef(adj))
		}
	}
	if len(out) == 0 {
		return "", nil, false
	}
	return strings.Join(parts, " "), out, true
}

// xlsxAdjustAnchorForInsertDelete 按行列增删同步平移绘图对象的单元格锚点坐标
// 入参: isRow 是否按行轴调整, at 插入或删除的零基起始位置, delta 偏移量（正增负删）, fCol 起始列指针, fRow 起始行指针, tCol 结束列指针, tRow 结束行指针, oneCell 是否为单格锚点, absolute 是否为绝对坐标锚点
func xlsxAdjustAnchorForInsertDelete(isRow bool, at, delta int, fCol, fRow, tCol, tRow *int, oneCell, absolute bool) {
	if absolute {
		return
	}
	shiftIdx := func(v *int, maxIdx int) {
		if *v < 0 {
			return
		}
		if delta > 0 {
			if *v >= at {
				*v = min(*v+delta, maxIdx)
			}
		} else {
			delEnd := at - delta - 1
			if *v > delEnd {
				*v += delta
			} else if *v >= at {
				*v = max(0, at)
			}
		}
	}
	if isRow {
		shiftIdx(fRow, xlsxMaxRowIdx)
		if !oneCell && *tRow >= 0 {
			shiftIdx(tRow, xlsxMaxRowIdx)
		}
	} else {
		shiftIdx(fCol, xlsxMaxColIdx)
		if !oneCell && *tCol >= 0 {
			shiftIdx(tCol, xlsxMaxColIdx)
		}
	}
}

// xlsxRecomputeSheetMaxBounds 根据单元格、合并区域与超级表重新计算工作表最大行列边界
// 入参: s 目标工作表对象
func xlsxRecomputeSheetMaxBounds(s *Sheet) {
	maxR, maxC := -1, -1
	for r, cols := range s.Rows {
		if len(cols) == 0 {
			continue
		}
		if r > maxR {
			maxR = r
		}
		for c := range cols {
			if c > maxC {
				maxC = c
			}
		}
	}
	for _, m := range s.Merges {
		if m.EndRow > maxR {
			maxR = m.EndRow
		}
		if m.EndCol > maxC {
			maxC = m.EndCol
		}
	}
	for _, tbl := range s.Tables {
		if tbl.Ref.EndRow > maxR {
			maxR = tbl.Ref.EndRow
		}
		if tbl.Ref.EndCol > maxC {
			maxC = tbl.Ref.EndCol
		}
	}
	s.MaxRow = maxR
	s.MaxCol = maxC
}

// xlsxRebindWorkbookSheets 刷新工作簿内所有工作表回指父Workbook的内部指针
// 入参: wb 目标工作簿实例
func xlsxRebindWorkbookSheets(wb *Workbook) {
	if wb == nil {
		return
	}
	for i := range wb.Sheets {
		if wb.Sheets[i] != nil {
			wb.Sheets[i].wb = wb
		}
	}
}

// xlsxRenameSheetInFormula 将公式或区域引用中的旧工作表名精准替换为新名称（跳过字符串字面量与外部链接）
// 入参: formula 原始公式或区域引用, oldName 旧工作表名称, newName 新工作表名称
// 返回: string 替换工作表名称后的公式文本
func xlsxRenameSheetInFormula(formula, oldName, newName string) string {
	if formula == "" || oldName == "" || newName == "" || strings.EqualFold(oldName, newName) {
		return formula
	}
	isIdentByte := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' || c >= 0x80
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	i := 0
	n := len(formula)
	for i < n {
		c := formula[i]
		if c == '"' {
			start := i
			i++
			for i < n {
				if formula[i] == '"' {
					if i+1 < n && formula[i+1] == '"' {
						i += 2
						continue
					}
					i++
					break
				}
				i++
			}
			out.WriteString(formula[start:i])
			continue
		}
		if c == '\'' {
			start := i
			i++
			var raw strings.Builder
			for i < n {
				if formula[i] == '\'' {
					if i+1 < n && formula[i+1] == '\'' {
						raw.WriteByte('\'')
						i += 2
						continue
					}
					i++
					break
				}
				raw.WriteByte(formula[i])
				i++
			}
			if i < n && formula[i] == '!' {
				token := raw.String()
				if !strings.HasPrefix(token, "[") {
					if strings.EqualFold(token, oldName) {
						out.WriteString(xlsxQuoteSheetName(newName))
						out.WriteByte('!')
						i++
						continue
					}
					if colon := strings.IndexByte(token, ':'); colon > 0 && colon < len(token)-1 {
						left := token[:colon]
						right := token[colon+1:]
						changed := false
						if strings.EqualFold(left, oldName) {
							left = newName
							changed = true
						}
						if strings.EqualFold(right, oldName) {
							right = newName
							changed = true
						}
						if changed {
							combined := left + ":" + right
							out.WriteByte('\'')
							out.WriteString(strings.ReplaceAll(combined, "'", "''"))
							out.WriteString("'!")
							i++
							continue
						}
					}
				}
			}
			out.WriteString(formula[start:i])
			continue
		}
		if isIdentByte(c) && (i == 0 || (!isIdentByte(formula[i-1]) && formula[i-1] != ']' && formula[i-1] != '\'')) {
			start := i
			for i < n && isIdentByte(formula[i]) {
				i++
			}
			if i < n && formula[i] == '!' {
				name := formula[start:i]
				if strings.EqualFold(name, oldName) {
					out.WriteString(xlsxQuoteSheetName(newName))
					out.WriteByte('!')
					i++
					continue
				}
			}
			if i < n && formula[i] == ':' {
				j := i + 1
				for j < n && isIdentByte(formula[j]) {
					j++
				}
				if j < n && formula[j] == '!' {
					left := formula[start:i]
					right := formula[i+1 : j]
					changed := false
					if strings.EqualFold(left, oldName) {
						left = newName
						changed = true
					}
					if strings.EqualFold(right, oldName) {
						right = newName
						changed = true
					}
					if changed {
						needsQ := strings.ContainsAny(left, " '+-*/=!&(),:;") || strings.ContainsAny(right, " '+-*/=!&(),:;")
						if needsQ {
							out.WriteByte('\'')
							out.WriteString(strings.ReplaceAll(left, "'", "''"))
							out.WriteByte(':')
							out.WriteString(strings.ReplaceAll(right, "'", "''"))
							out.WriteString("'!")
						} else {
							out.WriteString(left)
							out.WriteByte(':')
							out.WriteString(right)
							out.WriteByte('!')
						}
						i = j + 1
						continue
					}
				}
			}
			out.WriteString(formula[start:i])
			continue
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxEstimateTextLineWidthPt 基于字符宽窄、字号与粗体估算单行文本的渲染宽度（单位pt）
// 入参: line 单行文本内容, fontSize 字号磅值, bold 是否加粗
// 返回: float64 估算文本宽度（单位pt）
func xlsxEstimateTextLineWidthPt(line string, fontSize float64, bold bool) float64 {
	if fontSize <= 0 {
		fontSize = xlsxDefaultFontSizePt
	}
	w := 0.0
	for _, r := range line {
		switch {
		case r == '\t':
			w += fontSize * 2.2
		case r >= 0x1100 && (r <= 0x115F || r == 0x2329 || r == 0x232A || (r >= 0x2E80 && r <= 0xA4CF) || (r >= 0xAC00 && r <= 0xD7A3) || (r >= 0xF900 && r <= 0xFAFF) || (r >= 0xFE10 && r <= 0xFE6F) || (r >= 0xFF00 && r <= 0xFF60) || (r >= 0xFFE0 && r <= 0xFFE6) || r >= 0x20000):
			w += fontSize * 1.02
		case r == ' ' || r == 'i' || r == 'l' || r == 'I' || r == '.' || r == ',' || r == ':' || r == ';' || r == '!':
			w += fontSize * 0.32
		case r == 'W' || r == 'M' || r == '@' || r == '%':
			w += fontSize * 0.84
		case r >= 'A' && r <= 'Z':
			w += fontSize * 0.66
		default:
			w += fontSize * 0.56
		}
	}
	if bold {
		w *= 1.08
	}
	return w
}

// xlsxCountWrappedLinesEst 按CJK单字与拉丁词元精确估算单行文本在可用宽度内的折行行数
// 入参: line 单行文本内容, fontSize 字号磅值, bold 是否加粗, availW 可用宽度（单位pt）
// 返回: int 估算的折行行数
func xlsxCountWrappedLinesEst(line string, fontSize float64, bold bool, availW float64) int {
	if line == "" {
		return 1
	}
	if availW <= 0 || xlsxEstimateTextLineWidthPt(line, fontSize, bold) <= availW {
		return 1
	}
	lines := 1
	curW := 0.0
	runes := []rune(line)
	for i := 0; i < len(runes); {
		j := i + 1
		if !isCJKRune(runes[i]) && runes[i] != ' ' && runes[i] != '\t' {
			for j < len(runes) && !isCJKRune(runes[j]) && runes[j] != ' ' && runes[j] != '\t' {
				j++
			}
		}
		tokW := xlsxEstimateTextLineWidthPt(string(runes[i:j]), fontSize, bold)
		if curW > 0 && curW+tokW > availW {
			lines++
			curW = 0
		}
		if tokW > availW {
			for k := i; k < j; k++ {
				cw := xlsxEstimateTextLineWidthPt(string(runes[k:k+1]), fontSize, bold)
				if curW > 0 && curW+cw > availW {
					lines++
					curW = cw
				} else {
					curW += cw
				}
			}
		} else {
			curW += tokW
		}
		i = j
	}
	return lines
}

// xlsxIsValidSheetName 校验工作表名称是否符合Excel长度与禁用字符约束
// 入参: name 待校验工作表名称
// 返回: bool 名称是否合法
func xlsxIsValidSheetName(name string) bool {
	if name == "" || len([]rune(name)) > 31 {
		return false
	}
	return !strings.ContainsAny(name, `\:/*?[]`)
}

// xlsxCellSearchText 提取单元格用于文本查找与替换的当前可见字符串内容
// 入参: c 单元格值
// 返回: string 单元格可见文本内容
func xlsxCellSearchText(c Cell) string {
	if c.Text != "" {
		return c.Text
	}
	if len(c.RichText) > 0 {
		var sb strings.Builder
		for _, r := range c.RichText {
			sb.WriteString(r.Text)
		}
		return sb.String()
	}
	if c.Type == CellString {
		return c.Raw
	}
	return ""
}

// xlsxSortedRowKeys 返回工作表行映射的升序行号切片以确保确定性遍历
// 入参: rows 按行号索引的单元格嵌套映射
// 返回: []int 升序排列的零基行号切片
func xlsxSortedRowKeys(rows map[int]map[int]Cell) []int {
	if len(rows) == 0 {
		return nil
	}
	keys := make([]int, 0, len(rows))
	for r := range rows {
		keys = append(keys, r)
	}
	sort.Ints(keys)
	return keys
}

// xlsxSortedColKeys 返回单行单元格映射的升序列号切片以确保确定性遍历
// 入参: cols 按列号索引的单行单元格映射
// 返回: []int 升序排列的零基列号切片
func xlsxSortedColKeys(cols map[int]Cell) []int {
	if len(cols) == 0 {
		return nil
	}
	keys := make([]int, 0, len(cols))
	for c := range cols {
		keys = append(keys, c)
	}
	sort.Ints(keys)
	return keys
}

// xlsxResolveSheetIndex 解析工作表在所属工作簿中的零基索引（独立工作表返回0）
// 入参: s 工作表对象
// 返回: int 工作表零基索引
func xlsxResolveSheetIndex(s *Sheet) int {
	if s == nil || s.wb == nil {
		return 0
	}
	for i, sh := range s.wb.Sheets {
		if sh == s {
			return i
		}
	}
	return 0
}

// xlsxFindSheetText 按行列升序在单个工作表中查找包含目标子串的全部单元格
// 入参: s 目标工作表对象, sheetIdx 工作表零基索引, query 搜索子串, out 命中结果追加切片指针
func xlsxFindSheetText(s *Sheet, sheetIdx int, query string, out *[]CellTextMatch) {
	if s == nil || query == "" || len(s.Rows) == 0 {
		return
	}
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			txt := xlsxCellSearchText(cols[c])
			if txt != "" && strings.Contains(txt, query) {
				*out = append(*out, CellTextMatch{
					SheetIndex: sheetIdx,
					SheetName:  s.Name,
					Row:        r,
					Col:        c,
					Ref:        xlsxFormatCellRef(r, c),
					Text:       txt,
				})
			}
		}
	}
}

// xlsxReplacePlainRegexp 在普通字符串中执行非重叠正则替换并支持捕获组展开
// 入参: text 原始字符串, re 编译后的正则表达式, repl 替换模板字符串
// 返回: string 替换后的字符串, int 实际替换次数
func xlsxReplacePlainRegexp(text string, re *regexp.Regexp, repl string) (string, int) {
	if text == "" || re == nil {
		return text, 0
	}
	var sb strings.Builder
	count := 0
	lastCopy := 0
	searchFrom := 0
	for searchFrom <= len(text) {
		sub := re.FindStringSubmatchIndex(text[searchFrom:])
		if len(sub) < 2 {
			break
		}
		shifted := make([]int, len(sub))
		for i, v := range sub {
			if v >= 0 {
				shifted[i] = v + searchFrom
			} else {
				shifted[i] = -1
			}
		}
		matchStart := shifted[0]
		matchEnd := shifted[1]
		if matchEnd == matchStart {
			if searchFrom >= len(text) {
				break
			}
			_, sz := utf8.DecodeRuneInString(text[searchFrom:])
			searchFrom += max(sz, 1)
			continue
		}
		if count == 0 {
			sb.Grow(len(text))
		}
		sb.WriteString(text[lastCopy:matchStart])
		sb.Write(re.ExpandString(nil, repl, text, shifted))
		count++
		lastCopy = matchEnd
		searchFrom = matchEnd
	}
	if count == 0 {
		return text, 0
	}
	sb.WriteString(text[lastCopy:])
	return sb.String(), count
}

// xlsxReplaceRichRunsLiteral 在富文本Run切片上执行跨Run字面量替换并保留首命中Run字符样式
// 入参: runs 原始富文本片段切片, oldStr 待替换字面量子串, newStr 替换目标字符串
// 返回: []CellRichRun 替换并合并后的富文本片段切片, string 拼接纯文本, int 实际替换次数
func xlsxReplaceRichRunsLiteral(runs []CellRichRun, oldStr, newStr string) ([]CellRichRun, string, int) {
	if len(runs) == 0 || oldStr == "" {
		return runs, "", 0
	}
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	var fullBuf strings.Builder
	spans := make([]runSpan, 0, len(runs))
	for i, r := range runs {
		st := fullBuf.Len()
		fullBuf.WriteString(r.Text)
		spans = append(spans, runSpan{idx: i, start: st, end: fullBuf.Len()})
	}
	full := fullBuf.String()
	if full == "" || !strings.Contains(full, oldStr) {
		return runs, full, 0
	}
	findRunIdx := func(bytePos int) int {
		lo, hi := 0, len(spans)-1
		for lo <= hi {
			mid := (lo + hi) / 2
			if bytePos < spans[mid].start {
				hi = mid - 1
			} else if bytePos >= spans[mid].end {
				lo = mid + 1
			} else {
				return spans[mid].idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx int
		text   string
	}
	var pieces []piece
	appendRange := func(a, b int) {
		for a < b {
			ri := findRunIdx(a)
			end := spans[ri].end
			if end > b {
				end = b
			}
			if end > a {
				pieces = append(pieces, piece{runIdx: ri, text: full[a:end]})
				a = end
			} else {
				a++
			}
		}
	}
	count := 0
	lastCopy := 0
	searchFrom := 0
	for searchFrom <= len(full) {
		rel := strings.Index(full[searchFrom:], oldStr)
		if rel < 0 {
			break
		}
		matchStart := searchFrom + rel
		matchEnd := matchStart + len(oldStr)
		if matchStart > lastCopy {
			appendRange(lastCopy, matchStart)
		}
		ri := findRunIdx(matchStart)
		if newStr != "" {
			pieces = append(pieces, piece{runIdx: ri, text: newStr})
		}
		count++
		lastCopy = matchEnd
		searchFrom = matchEnd
	}
	if count == 0 {
		return runs, full, 0
	}
	if lastCopy < len(full) {
		appendRange(lastCopy, len(full))
	}
	merged := make([]CellRichRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	var plainBuf strings.Builder
	for _, pc := range pieces {
		plainBuf.WriteString(pc.text)
		if len(merged) > 0 && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			continue
		}
		r := runs[pc.runIdx]
		if r.Color != nil {
			cp := *r.Color
			r.Color = &cp
		}
		r.Text = pc.text
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
	}
	plain := plainBuf.String()
	if plain == "" {
		merged = nil
	}
	return merged, plain, count
}

// xlsxReplaceRichRunsRegexp 在富文本Run切片上执行跨Run正则替换并保留首命中Run字符样式
// 入参: runs 原始富文本片段切片, re 编译后的正则表达式, repl 替换模板字符串
// 返回: []CellRichRun 替换并合并后的富文本片段切片, string 拼接纯文本, int 实际替换次数
func xlsxReplaceRichRunsRegexp(runs []CellRichRun, re *regexp.Regexp, repl string) ([]CellRichRun, string, int) {
	if len(runs) == 0 || re == nil {
		return runs, "", 0
	}
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	var fullBuf strings.Builder
	spans := make([]runSpan, 0, len(runs))
	for i, r := range runs {
		st := fullBuf.Len()
		fullBuf.WriteString(r.Text)
		spans = append(spans, runSpan{idx: i, start: st, end: fullBuf.Len()})
	}
	full := fullBuf.String()
	if full == "" {
		return runs, "", 0
	}
	findRunIdx := func(bytePos int) int {
		lo, hi := 0, len(spans)-1
		for lo <= hi {
			mid := (lo + hi) / 2
			if bytePos < spans[mid].start {
				hi = mid - 1
			} else if bytePos >= spans[mid].end {
				lo = mid + 1
			} else {
				return spans[mid].idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx int
		text   string
	}
	var pieces []piece
	appendRange := func(a, b int) {
		for a < b {
			ri := findRunIdx(a)
			end := spans[ri].end
			if end > b {
				end = b
			}
			if end > a {
				pieces = append(pieces, piece{runIdx: ri, text: full[a:end]})
				a = end
			} else {
				a++
			}
		}
	}
	count := 0
	lastCopy := 0
	searchFrom := 0
	for searchFrom <= len(full) {
		sub := re.FindStringSubmatchIndex(full[searchFrom:])
		if len(sub) < 2 {
			break
		}
		shifted := make([]int, len(sub))
		for i, v := range sub {
			if v >= 0 {
				shifted[i] = v + searchFrom
			} else {
				shifted[i] = -1
			}
		}
		matchStart := shifted[0]
		matchEnd := shifted[1]
		if matchEnd == matchStart {
			if searchFrom >= len(full) {
				break
			}
			_, sz := utf8.DecodeRuneInString(full[searchFrom:])
			searchFrom += max(sz, 1)
			continue
		}
		if matchStart > lastCopy {
			appendRange(lastCopy, matchStart)
		}
		ri := findRunIdx(matchStart)
		if val := string(re.ExpandString(nil, repl, full, shifted)); val != "" {
			pieces = append(pieces, piece{runIdx: ri, text: val})
		}
		count++
		lastCopy = matchEnd
		searchFrom = matchEnd
	}
	if count == 0 {
		return runs, full, 0
	}
	if lastCopy < len(full) {
		appendRange(lastCopy, len(full))
	}
	merged := make([]CellRichRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	var plainBuf strings.Builder
	for _, pc := range pieces {
		plainBuf.WriteString(pc.text)
		if len(merged) > 0 && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			continue
		}
		r := runs[pc.runIdx]
		if r.Color != nil {
			cp := *r.Color
			r.Color = &cp
		}
		r.Text = pc.text
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
	}
	plain := plainBuf.String()
	if plain == "" {
		merged = nil
	}
	return merged, plain, count
}

// xlsxApplyReplacedCell 将替换后的文本与可选富文本写回单元格并清空旧公式、数组与溢出标记
// 入参: cell 原单元格值, plain 替换后纯文本, rich 替换后富文本片段切片
// 返回: Cell 更新后的单元格值
func xlsxApplyReplacedCell(cell Cell, plain string, rich []CellRichRun) Cell {
	cell.Type = CellString
	cell.Raw = plain
	cell.RichText = rich
	cell.Formula = ""
	cell.FormulaType = ""
	cell.FormulaRef = ""
	cell.FormulaSharedIdx = -1
	cell.DynamicArray = false
	cell.SpillRef = ""
	cell.IsSpill = false
	cell.IsCheckbox = false
	cell.NumColor = nil
	if len(rich) == 0 && cell.Style != nil && cell.Style.NumFmt != "" {
		fv := xlsxFormatTextValue(plain, cell.Style.NumFmt, nil)
		cell.Text = fv.text
		cell.NumColor = fv.color
	} else {
		cell.Text = plain
	}
	return cell
}

// xlsxDefaultFontCatalog 返回延迟初始化的并发安全默认字体目录供列宽实测复用
// 返回: *fontCatalog 默认并发安全字体目录指针
func xlsxDefaultFontCatalog() *fontCatalog {
	xlsxDefaultMeasureOnce.Do(func() {
		xlsxDefaultMeasureFonts = newFontCatalogWithOptions(FontOptions{}, nil)
	})
	return xlsxDefaultMeasureFonts
}

// xlsxRangesOverlap 判断两个零基闭区间矩形区域是否任意相交重叠
// 入参: a 第一个矩形区域, b 第二个矩形区域
// 返回: bool 两矩形是否存在重叠单元格
func xlsxRangesOverlap(a, b CellRange) bool {
	return a.StartRow <= b.EndRow && a.EndRow >= b.StartRow && a.StartCol <= b.EndCol && a.EndCol >= b.StartCol
}

// xlsxCloneBorder 深拷贝单个CellBorder及其颜色指针
// 入参: b 源单元格边框指针
// 返回: *CellBorder 深拷贝后的边框指针
func xlsxCloneBorder(b *CellBorder) *CellBorder {
	if b == nil {
		return nil
	}
	cp := *b
	if b.Color != nil {
		c := *b.Color
		cp.Color = &c
	}
	return &cp
}

// xlsxAppendConditionalFormattingsXML 将条件格式规则切片序列化为标准<conditionalFormatting>节点并收集x14扩展数据条
// 入参: buf 目标字节缓冲, cfs 条件格式规则切片, sb 样式构建器
// 返回: []byte 追加条件格式XML后的字节切片, []xlsxX14DataBarItem 收集到的x14增强数据条切片
func xlsxAppendConditionalFormattingsXML(buf []byte, cfs []ConditionalFormatting, sb *xlsxStyleBuilder) ([]byte, []xlsxX14DataBarItem) {
	nextPrio := 1
	var x14Bars []xlsxX14DataBarItem
	for _, cf := range cfs {
		sq := strings.TrimSpace(cf.SqRef)
		if sq == "" && len(cf.Ranges) > 0 {
			parts := make([]string, len(cf.Ranges))
			for i, m := range cf.Ranges {
				parts[i] = xlsxFormatRangeRef(m)
			}
			sq = strings.Join(parts, " ")
		}
		if sq == "" || len(cf.Rules) == 0 {
			continue
		}
		buf = append(buf, `<conditionalFormatting sqref="`...)
		buf = appendXMLEscaped(buf, sq)
		buf = append(buf, `">`...)
		for _, rl := range cf.Rules {
			prio := rl.Priority
			if prio <= 0 {
				prio = nextPrio
			}
			nextPrio = max(nextPrio+1, prio+1)
			buf = append(buf, `<cfRule type="`...)
			buf = appendXMLEscaped(buf, rl.Type)
			buf = append(buf, `" priority="`...)
			buf = strconv.AppendInt(buf, int64(prio), 10)
			buf = append(buf, '"')
			if rl.Style != nil && sb != nil {
				dxfID := sb.addDxf(*rl.Style)
				buf = append(buf, ` dxfId="`...)
				buf = strconv.AppendInt(buf, int64(dxfID), 10)
				buf = append(buf, '"')
			}
			if rl.Operator != "" {
				buf = append(buf, ` operator="`...)
				buf = appendXMLEscaped(buf, rl.Operator)
				buf = append(buf, '"')
			}
			if rl.Text != "" {
				buf = append(buf, ` text="`...)
				buf = xlsxAppendXStringXML(buf, rl.Text)
				buf = append(buf, '"')
			}
			if rl.TimePeriod != "" {
				buf = append(buf, ` timePeriod="`...)
				buf = appendXMLEscaped(buf, rl.TimePeriod)
				buf = append(buf, '"')
			}
			if rl.Rank > 0 {
				buf = append(buf, ` rank="`...)
				buf = strconv.AppendInt(buf, int64(rl.Rank), 10)
				buf = append(buf, '"')
			}
			if rl.Percent {
				buf = append(buf, ` percent="1"`...)
			}
			if rl.Bottom {
				buf = append(buf, ` bottom="1"`...)
			}
			if rl.AboveAverage != nil && !*rl.AboveAverage {
				buf = append(buf, ` aboveAverage="0"`...)
			}
			if rl.EqualAverage {
				buf = append(buf, ` equalAverage="1"`...)
			}
			if rl.StdDev > 0 {
				buf = append(buf, ` stdDev="`...)
				buf = strconv.AppendInt(buf, int64(rl.StdDev), 10)
				buf = append(buf, '"')
			}
			if rl.StopIfTrue {
				buf = append(buf, ` stopIfTrue="1"`...)
			}
			hasBody := len(rl.Formulas) > 0 || rl.Type == "colorScale" || rl.Type == "dataBar" || rl.Type == "iconSet"
			if !hasBody {
				buf = append(buf, `/>`...)
				continue
			}
			buf = append(buf, '>')
			for _, f := range rl.Formulas {
				buf = append(buf, `<formula>`...)
				buf = xlsxAppendXStringXML(buf, f)
				buf = append(buf, `</formula>`...)
			}
			switch rl.Type {
			case "colorScale":
				buf = append(buf, `<colorScale>`...)
				for _, vo := range rl.Values {
					buf = xlsxWriteCFVOXML(buf, vo)
				}
				for _, c := range rl.Colors {
					buf = append(buf, `<color rgb="`...)
					buf = append(buf, xlsxColorToARGBHex(c)...)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</colorScale>`...)
			case "dataBar":
				buf = append(buf, `<dataBar`...)
				if rl.DataBarMinLen > 0 && rl.DataBarMinLen != 10 {
					buf = append(buf, ` minLength="`...)
					buf = strconv.AppendInt(buf, int64(rl.DataBarMinLen), 10)
					buf = append(buf, '"')
				}
				if rl.DataBarMaxLen > 0 && rl.DataBarMaxLen != 90 {
					buf = append(buf, ` maxLength="`...)
					buf = strconv.AppendInt(buf, int64(rl.DataBarMaxLen), 10)
					buf = append(buf, '"')
				}
				if rl.DataBarShowValue != nil && !*rl.DataBarShowValue {
					buf = append(buf, ` showValue="0"`...)
				}
				buf = append(buf, '>')
				hasAutoVO := false
				for _, vo := range rl.Values {
					baseVO := vo
					if strings.EqualFold(vo.Type, "autoMin") || strings.EqualFold(vo.Type, "auto_min") {
						baseVO.Type = "min"
						hasAutoVO = true
					} else if strings.EqualFold(vo.Type, "autoMax") || strings.EqualFold(vo.Type, "auto_max") {
						baseVO.Type = "max"
						hasAutoVO = true
					}
					buf = xlsxWriteCFVOXML(buf, baseVO)
				}
				if len(rl.Colors) > 0 {
					buf = append(buf, `<color rgb="`...)
					buf = append(buf, xlsxColorToARGBHex(rl.Colors[0])...)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</dataBar>`...)
				needX14 := rl.DataBarGradient || rl.DataBarBorderColor != nil || rl.DataBarNegColor != nil || rl.DataBarAxisColor != nil || rl.DataBarAxisPos != "" || rl.DataBarDirection != "" || hasAutoVO
				if needX14 {
					x14ID := strings.TrimSpace(rl.x14ID)
					if x14ID == "" {
						x14ID = fmt.Sprintf("{A7E1B2C3-4D5E-4F60-8123-%012X}", len(x14Bars)+1)
					}
					buf = append(buf, `<extLst><ext uri="`+xlsxExtURICFRuleID+`" xmlns:x14="`+xlsxNSX14+`"><x14:id>`...)
					buf = appendXMLEscaped(buf, x14ID)
					buf = append(buf, `</x14:id></ext></extLst>`...)
					x14Bars = append(x14Bars, xlsxX14DataBarItem{sqRef: sq, rule: rl, id: x14ID})
				}
			case "iconSet":
				buf = append(buf, `<iconSet`...)
				if rl.IconSetName != "" {
					buf = append(buf, ` iconSet="`...)
					buf = appendXMLEscaped(buf, rl.IconSetName)
					buf = append(buf, '"')
				}
				if rl.IconSetShowValue != nil && !*rl.IconSetShowValue {
					buf = append(buf, ` showValue="0"`...)
				}
				if rl.IconSetReverse {
					buf = append(buf, ` reverse="1"`...)
				}
				buf = append(buf, '>')
				for _, vo := range rl.Values {
					buf = xlsxWriteCFVOXML(buf, vo)
				}
				buf = append(buf, `</iconSet>`...)
			}
			buf = append(buf, `</cfRule>`...)
		}
		buf = append(buf, `</conditionalFormatting>`...)
	}
	return buf, x14Bars
}

// xlsxAppendPageBreaksXML 将行与列手动或自动分页符切片按升序序列化为标准<rowBreaks>与<colBreaks>节点
// 入参: buf 目标字节缓冲, rowBrks 行分页符切片, colBrks 列分页符切片
// 返回: []byte 追加分页符XML后的字节切片
func xlsxAppendPageBreaksXML(buf []byte, rowBrks, colBrks []SheetPageBreak) []byte {
	if len(rowBrks) > 0 {
		cp := append([]SheetPageBreak(nil), rowBrks...)
		sort.Slice(cp, func(i, j int) bool {
			return cp[i].ID < cp[j].ID
		})
		manCnt := 0
		for _, b := range cp {
			if b.Manual {
				manCnt++
			}
		}
		buf = append(buf, `<rowBreaks count="`...)
		buf = strconv.AppendInt(buf, int64(len(cp)), 10)
		buf = append(buf, `" manualBreakCount="`...)
		buf = strconv.AppendInt(buf, int64(manCnt), 10)
		buf = append(buf, `">`...)
		for _, b := range cp {
			mx := b.Max
			if mx <= 0 {
				mx = 16383
			}
			buf = append(buf, `<brk id="`...)
			buf = strconv.AppendInt(buf, int64(b.ID), 10)
			if b.Min > 0 {
				buf = append(buf, `" min="`...)
				buf = strconv.AppendInt(buf, int64(b.Min), 10)
			}
			buf = append(buf, `" max="`...)
			buf = strconv.AppendInt(buf, int64(mx), 10)
			if b.Manual {
				buf = append(buf, `" man="1"`...)
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</rowBreaks>`...)
	}
	if len(colBrks) > 0 {
		cp := append([]SheetPageBreak(nil), colBrks...)
		sort.Slice(cp, func(i, j int) bool {
			return cp[i].ID < cp[j].ID
		})
		manCnt := 0
		for _, b := range cp {
			if b.Manual {
				manCnt++
			}
		}
		buf = append(buf, `<colBreaks count="`...)
		buf = strconv.AppendInt(buf, int64(len(cp)), 10)
		buf = append(buf, `" manualBreakCount="`...)
		buf = strconv.AppendInt(buf, int64(manCnt), 10)
		buf = append(buf, `">`...)
		for _, b := range cp {
			mx := b.Max
			if mx <= 0 {
				mx = 1048575
			}
			buf = append(buf, `<brk id="`...)
			buf = strconv.AppendInt(buf, int64(b.ID), 10)
			if b.Min > 0 {
				buf = append(buf, `" min="`...)
				buf = strconv.AppendInt(buf, int64(b.Min), 10)
			}
			buf = append(buf, `" max="`...)
			buf = strconv.AppendInt(buf, int64(mx), 10)
			if b.Manual {
				buf = append(buf, `" man="1"`...)
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</colBreaks>`...)
	}
	return buf
}

// xlsxNewAutoFitCtx 初始化自动列宽测量上下文并归一化最小宽度、最大宽度上限与边距留白
// 入参: s 目标工作表, opts 自动列宽配置选项
// 返回: xlsxAutoFitCtx 复用测量上下文
func xlsxNewAutoFitCtx(s *Sheet, opts SheetAutoFitOptions) xlsxAutoFitCtx {
	minW := opts.MinWidthPt
	if minW <= 0 {
		minW = 18.0
	}
	maxWLim := opts.MaxWidthPt
	if maxWLim > 0 && maxWLim < minW {
		maxWLim = minW
	}
	pad := opts.PaddingPt
	if pad <= 0 {
		pad = 10.0
	}
	defLatin, defEA, defCS := xlsxResolveCellFont(s.normalFontFamily, "minor", nil)
	defFS := xlsxDefaultFontSizePt
	if s.normalFontSize > 0 {
		defFS = s.normalFontSize
	}
	return xlsxAutoFitCtx{
		fonts:    xlsxDefaultFontCatalog(),
		defLatin: defLatin,
		defEA:    defEA,
		defCS:    defCS,
		defFS:    defFS,
		date1904: s.isDate1904(),
		minW:     minW,
		maxWLim:  maxWLim,
		pad:      pad,
	}
}

// xlsxAutoFitMeasureLine 使用字体目录真实度量单行文本宽度并在缺失字形度量时回退估算
// 入参: ctx 自动列宽上下文, lat 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fs 字号磅值, txt 单行文本
// 返回: float64 文本宽度磅值
func xlsxAutoFitMeasureLine(ctx *xlsxAutoFitCtx, lat, ea, cs string, bold, italic bool, fs float64, txt string) float64 {
	if txt == "" {
		return 0
	}
	w := xlsxMeasureScriptText(ctx.fonts, lat, ea, cs, bold, italic, fs, txt)
	if w <= 0 {
		w = xlsxEstimateTextLineWidthPt(txt, fs, bold)
	}
	return w
}

// xlsxAutoFitMeasureCell 基于真实字体度量、富文本、数字格式显示文本、旋转角度与缩进计算单个单元格所需列宽
// 入参: s 目标工作表, ctx 自动列宽上下文, r 零基行号, c 零基列号, cell 单元格数据
// 返回: float64 含缩进与留白的单元格所需列宽磅值
func xlsxAutoFitMeasureCell(s *Sheet, ctx *xlsxAutoFitCtx, r, c int, cell Cell) float64 {
	st := s.effectiveCellStyle(r, c)
	lat, ea, cs := ctx.defLatin, ctx.defEA, ctx.defCS
	fs := ctx.defFS
	bold, italic := false, false
	indent, rot := 0, 0
	hAlign := ""
	numFmt := ""
	numFmtID := 0
	if st != nil {
		lat, ea, cs = xlsxResolveCellFont(st.FontFamily, st.FontScheme, nil)
		if st.FontSize > 0 {
			fs = st.FontSize
		}
		bold = st.Bold
		italic = st.Italic
		indent = st.Indent
		rot = st.TextRotation
		hAlign = strings.ToLower(strings.TrimSpace(st.HAlign))
		numFmt = st.NumFmt
		numFmtID = st.NumFmtID
		if numFmt == "" && numFmtID > 0 {
			numFmt = xlsxBuiltinNumFmts[numFmtID]
		}
	}
	cellW := 0.0
	lineCnt := 0
	if len(cell.RichText) > 0 {
		curLineW := 0.0
		for _, run := range cell.RichText {
			rLat, rEA, rCS := lat, ea, cs
			if run.FontFamily != "" {
				rLat, rEA, rCS = xlsxResolveCellFont(run.FontFamily, "", nil)
			}
			rFS := fs
			if run.FontSize > 0 {
				rFS = run.FontSize
			}
			va := strings.ToLower(strings.TrimSpace(run.VertAlign))
			if va == "" && st != nil {
				va = strings.ToLower(strings.TrimSpace(st.VertAlign))
			}
			if va == "superscript" || va == "subscript" {
				rFS *= 0.65
			}
			if !strings.ContainsAny(run.Text, "\r\n") {
				if run.Text != "" {
					curLineW += xlsxAutoFitMeasureLine(ctx, rLat, rEA, rCS, run.Bold, run.Italic, rFS, run.Text)
				}
			} else {
				segs := strings.Split(strings.ReplaceAll(strings.ReplaceAll(run.Text, "\r\n", "\n"), "\r", "\n"), "\n")
				for si, seg := range segs {
					if si > 0 {
						if curLineW > cellW {
							cellW = curLineW
						}
						curLineW = 0
						lineCnt++
					}
					if seg != "" {
						curLineW += xlsxAutoFitMeasureLine(ctx, rLat, rEA, rCS, run.Bold, run.Italic, rFS, seg)
					}
				}
			}
		}
		if curLineW > cellW {
			cellW = curLineW
		}
		lineCnt++
	} else {
		txt := cell.Text
		var fv xlsxFormattedValue
		hasFmtVal := false
		if (cell.Type == CellNumber || cell.Type == CellDate) && cell.Raw != "" {
			if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
				fv = xlsxFormatNumberFull(rawF, numFmtID, numFmt, ctx.date1904, nil)
				hasFmtVal = true
				if fv.text != "" {
					txt = fv.text
				}
			}
		} else if cell.Type == CellString {
			if txt == "" {
				txt = cell.Raw
			}
			if numFmt != "" && cell.Raw != "" {
				fv = xlsxFormatTextValue(cell.Raw, numFmt, nil)
				hasFmtVal = true
				if fv.text != "" {
					txt = fv.text
				}
			}
		}
		if txt == "" {
			if cell.IsCheckbox {
				return 24.0
			}
			return 0
		}
		if !strings.ContainsAny(txt, "\r\n") {
			lineCnt = 1
			cellW = xlsxAutoFitMeasureLine(ctx, lat, ea, cs, bold, italic, fs, txt)
		} else {
			lines := strings.Split(strings.ReplaceAll(strings.ReplaceAll(txt, "\r\n", "\n"), "\r", "\n"), "\n")
			lineCnt = len(lines)
			for _, ln := range lines {
				lw := xlsxAutoFitMeasureLine(ctx, lat, ea, cs, bold, italic, fs, ln)
				if lw > cellW {
					cellW = lw
				}
			}
		}
		if hasFmtVal && lineCnt == 1 && (len(fv.pads) > 0 || (fv.fillPos >= 0 && fv.fillChar != 0)) {
			_, accW := xlsxApplyAccountingChunks(fv, ctx.fonts, lat, ea, cs, bold, italic, fs, 0)
			if accW > cellW {
				cellW = accW
			}
			if fv.fillPos >= 0 && fv.fillChar != 0 {
				cellW += fs * 0.6
			}
		}
	}
	if cellW <= 0 {
		return 0
	}
	if rot == 90 || rot == 180 || rot == 255 {
		_, _, lh := xlsxCellLineMetrics(ctx.fonts, lat, ea, bold, italic, fs)
		cellW = math.Max(lh, fs*1.3) * float64(max(1, lineCnt))
	} else if rot > 0 && rot < 90 {
		rad := float64(rot) * math.Pi / 180.0
		cellW = cellW*math.Cos(rad) + fs*1.3*math.Sin(rad)
	} else if rot > 90 && rot < 180 {
		rad := float64(rot-90) * math.Pi / 180.0
		cellW = cellW*math.Cos(rad) + fs*1.3*math.Sin(rad)
	}
	indentPt := 0.0
	if indent > 0 && hAlign != "center" && hAlign != "centercontinuous" {
		indentUnit := math.Max(fs*0.85, ctx.fonts.measureText(lat, bold, italic, fs, "   "))
		indentPt = float64(indent) * indentUnit
		if hAlign == "distributed" {
			indentPt *= 2.0
		}
	}
	return cellW + indentPt + ctx.pad
}

// xlsxAutoFitFinalizeColWidth 按默认宽、最小宽与可选最大宽上限夹紧测量宽度并写回工作表列宽
// 入参: s 目标工作表, ctx 自动列宽上下文, col 零基列号, maxW 测量得到的最大列宽磅值
// 返回: float64 实际写入的列宽磅值
func xlsxAutoFitFinalizeColWidth(s *Sheet, ctx *xlsxAutoFitCtx, col int, maxW float64) float64 {
	if maxW <= 0 {
		maxW = s.DefaultColWidth
		if maxW <= 0 {
			maxW = xlsxDefaultColWidthPt
		}
	}
	if maxW < ctx.minW {
		maxW = ctx.minW
	}
	if ctx.maxWLim > 0 && maxW > ctx.maxWLim {
		maxW = ctx.maxWLim
	}
	finalW := math.Round(maxW*10) / 10
	_ = s.SetColWidthPt(col, finalW)
	return finalW
}

// add 将纯文本字符串去重加入共享字符串表并返回其零基索引
// 入参: s 纯文本字符串
// 返回: int 共享字符串零基索引
func (b *xlsxSSBuilder) add(s string) int {
	b.total++
	key := "p:" + s
	if idx, ok := b.index[key]; ok {
		return idx
	}
	idx := len(b.items)
	b.items = append(b.items, xlsxSSItem{plain: s})
	b.index[key] = idx
	return idx
}

// addRich 将多段富文本片段切片去重加入共享字符串表并返回其零基索引
// 入参: runs 富文本片段切片
// 返回: int 共享字符串零基索引
func (b *xlsxSSBuilder) addRich(runs []CellRichRun) int {
	b.total++
	var kb strings.Builder
	kb.WriteString("r:")
	for _, r := range runs {
		kb.WriteString(r.Text)
		kb.WriteByte('\x00')
		kb.WriteString(r.FontFamily)
		kb.WriteByte('\x01')
		kb.WriteString(xlsxFormatFloatTrim(r.FontSize, 1))
		kb.WriteByte('\x01')
		if r.Bold {
			kb.WriteByte('B')
		}
		if r.Italic {
			kb.WriteByte('I')
		}
		if r.Underline {
			kb.WriteByte('U')
			kb.WriteString(r.UnderlineStyle)
		}
		if r.Strikeout {
			kb.WriteByte('S')
		}
		kb.WriteString(r.VertAlign)
		if r.Color != nil {
			kb.WriteString(xlsxColorToARGBHex(*r.Color))
		}
		kb.WriteByte('\x02')
	}
	key := kb.String()
	if idx, ok := b.index[key]; ok {
		return idx
	}
	idx := len(b.items)
	b.items = append(b.items, xlsxSSItem{runs: xlsxCloneRichRuns(runs)})
	b.index[key] = idx
	return idx
}

// buildXML 序列化去重共享字符串表（含富文本<r>与ST_Xstring编码）为xl/sharedStrings.xml字节切片
// 返回: []byte sharedStrings.xml字节切片
func (b *xlsxSSBuilder) buildXML() []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<sst xmlns="`+xlsxNSMain+`" count="`...)
	buf = strconv.AppendInt(buf, int64(b.total), 10)
	buf = append(buf, `" uniqueCount="`...)
	buf = strconv.AppendInt(buf, int64(len(b.items)), 10)
	buf = append(buf, `">`...)
	for _, it := range b.items {
		if len(it.runs) > 0 {
			buf = append(buf, `<si>`...)
			buf = xlsxWriteRichRunsXML(buf, it.runs)
			buf = append(buf, `</si>`...)
			continue
		}
		enc := encodeXString(it.plain)
		buf = append(buf, `<si><t`...)
		if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
			buf = append(buf, ` xml:space="preserve"`...)
		}
		buf = append(buf, '>')
		buf = appendXMLEscaped(buf, enc)
		buf = append(buf, `</t></si>`...)
	}
	buf = append(buf, `</sst>`...)
	return buf
}

// addNumFmt 将数字格式码映射至内置或去重分配的自定义numFmtId
// 入参: code 数字格式代码字符串
// 返回: int 内置或自定义数字格式编号
func (b *xlsxStyleBuilder) addNumFmt(code string) int {
	c := strings.TrimSpace(code)
	if c == "" || strings.EqualFold(c, "General") {
		return 0
	}
	if id, ok := xlsxBuiltinNumFmtByCode[c]; ok {
		return id
	}
	if id, ok := b.numFmtIndex[c]; ok {
		return id
	}
	id := b.nextNumFmtID
	b.nextNumFmtID++
	b.customFmts = append(b.customFmts, xlsxCustomNumFmt{id: id, code: c})
	b.numFmtIndex[c] = id
	return id
}

// addFont 将字体去重加入fonts表并返回其零基索引
// 入参: k 字体去重键
// 返回: int 字体表零基索引
func (b *xlsxStyleBuilder) addFont(k xlsxFontKey) int {
	if idx, ok := b.fontIndex[k]; ok {
		return idx
	}
	idx := len(b.fonts)
	b.fonts = append(b.fonts, k)
	b.fontIndex[k] = idx
	return idx
}

// addFill 将纯色、图案或渐变填充去重加入fills表并返回其零基索引
// 入参: e 填充写出条目
// 返回: int 填充表零基索引
func (b *xlsxStyleBuilder) addFill(e xlsxFillEntry) int {
	var kb strings.Builder
	if e.grad != nil && len(e.grad.Stops) > 0 {
		kb.WriteString("g:")
		kb.WriteString(e.grad.Type)
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(e.grad.Degree, 2))
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(e.grad.Left, 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(e.grad.Right, 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(e.grad.Top, 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(e.grad.Bottom, 4))
		for _, st := range e.grad.Stops {
			kb.WriteByte('|')
			kb.WriteString(xlsxFormatFloatTrim(st.Position, 4))
			kb.WriteByte('=')
			kb.WriteString(xlsxColorToARGBHex(st.Color))
		}
	} else {
		kb.WriteString("p:")
		kb.WriteString(e.pattern)
		kb.WriteByte(':')
		kb.WriteString(e.fgHex)
		kb.WriteByte(':')
		kb.WriteString(e.bgHex)
	}
	key := kb.String()
	if idx, ok := b.fillIndex[key]; ok {
		return idx
	}
	idx := len(b.fills)
	cp := e
	if e.grad != nil {
		g := *e.grad
		g.Stops = append([]CellGradientStop(nil), e.grad.Stops...)
		cp.grad = &g
	}
	b.fills = append(b.fills, cp)
	b.fillIndex[key] = idx
	return idx
}

// addBorder 将四边与对角线边框去重加入borders表并返回其零基索引
// 入参: k 边框去重键
// 返回: int 边框表零基索引
func (b *xlsxStyleBuilder) addBorder(k xlsxBorderKey) int {
	if idx, ok := b.borderIndex[k]; ok {
		return idx
	}
	idx := len(b.borders)
	b.borders = append(b.borders, k)
	b.borderIndex[k] = idx
	return idx
}

// addDxf 将条件格式差分样式去重加入dxfs表并返回其零基索引
// 入参: dxf 条件格式差分样式
// 返回: int 差分样式表零基索引
func (b *xlsxStyleBuilder) addDxf(dxf ConditionalFormatStyle) int {
	var kb strings.Builder
	kb.WriteString(dxf.FontFamily)
	kb.WriteByte('|')
	kb.WriteString(xlsxFormatFloatTrim(dxf.FontSize, 1))
	kb.WriteByte('|')
	if dxf.Bold != nil {
		kb.WriteString("B:")
		kb.WriteString(strconv.FormatBool(*dxf.Bold))
	}
	if dxf.Italic != nil {
		kb.WriteString("I:")
		kb.WriteString(strconv.FormatBool(*dxf.Italic))
	}
	if dxf.Underline != nil {
		kb.WriteString("U:")
		kb.WriteString(strconv.FormatBool(*dxf.Underline))
		kb.WriteString(dxf.UnderlineStyle)
	}
	if dxf.Strikeout != nil {
		kb.WriteString("S:")
		kb.WriteString(strconv.FormatBool(*dxf.Strikeout))
	}
	if dxf.FontColor != nil {
		kb.WriteString("FC:")
		kb.WriteString(xlsxColorToARGBHex(*dxf.FontColor))
	}
	if dxf.FillColor != nil {
		kb.WriteString("FL:")
		kb.WriteString(xlsxColorToARGBHex(*dxf.FillColor))
	}
	if dxf.FillBgColor != nil {
		kb.WriteString("FB:")
		kb.WriteString(xlsxColorToARGBHex(*dxf.FillBgColor))
	}
	kb.WriteString("FP:")
	kb.WriteString(dxf.FillPattern)
	if dxf.GradientFill != nil && len(dxf.GradientFill.Stops) > 0 {
		g := dxf.GradientFill
		kb.WriteString("GF:")
		kb.WriteString(g.Type)
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(g.Degree, 2))
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(g.Left, 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(g.Right, 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(g.Top, 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(g.Bottom, 4))
		for _, st := range g.Stops {
			kb.WriteByte('|')
			kb.WriteString(xlsxFormatFloatTrim(st.Position, 4))
			kb.WriteByte('=')
			kb.WriteString(xlsxColorToARGBHex(st.Color))
		}
	}
	kb.WriteString("NF:")
	kb.WriteString(dxf.NumFmt)
	for i := 0; i < 4; i++ {
		if dxf.Borders[i] != nil {
			kb.WriteString("BD")
			kb.WriteByte(byte('0' + i))
			kb.WriteByte(':')
			kb.WriteString(dxf.Borders[i].Style)
			if dxf.Borders[i].Color != nil {
				kb.WriteString(xlsxColorToARGBHex(*dxf.Borders[i].Color))
			}
		}
	}
	key := kb.String()
	if idx, ok := b.dxfIndex[key]; ok {
		return idx
	}
	idx := len(b.dxfs)
	b.dxfs = append(b.dxfs, dxf)
	b.dxfIndex[key] = idx
	return idx
}

// addStyle 将CellStyle各子组件（含渐变/图案/斜线边框/上下标/旋转/缩进）去重注册并返回其cellXfs索引
// 入参: st 单元格样式指针
// 返回: int cellXfs零基样式索引
func (b *xlsxStyleBuilder) addStyle(st *CellStyle) int {
	return b.addStyleWithCheckbox(st, false)
}

// addStyleWithCheckbox 注册单元格样式并可选附加原生复选框xfControls扩展标记
// 入参: st 单元格样式指针, isCheckbox 是否为复选框单元格
// 返回: int cellXfs零基样式索引
func (b *xlsxStyleBuilder) addStyleWithCheckbox(st *CellStyle, isCheckbox bool) int {
	if st == nil && !isCheckbox {
		return 0
	}
	var base CellStyle
	if st != nil {
		base = *st
	}
	numID := b.addNumFmt(base.NumFmt)
	if numID == 0 && base.NumFmt == "" && base.NumFmtID > 0 {
		numID = base.NumFmtID
	}
	fam := strings.TrimSpace(base.FontFamily)
	scheme := strings.ToLower(strings.TrimSpace(base.FontScheme))
	if fam == "" {
		fam = b.fonts[0].family
		if scheme == "" {
			scheme = b.fonts[0].scheme
		}
	}
	sz := base.FontSize
	if sz <= 0 {
		sz = float64(b.fonts[0].sizeTent) / 10.0
	}
	fontColorHex := ""
	if base.FontColor != nil {
		fontColorHex = xlsxColorToARGBHex(*base.FontColor)
	}
	fk := xlsxFontKey{
		family:         fam,
		scheme:         scheme,
		sizeTent:       int(math.Round(sz * 10.0)),
		bold:           base.Bold,
		italic:         base.Italic,
		underline:      base.Underline,
		underlineStyle: base.UnderlineStyle,
		strikeout:      base.Strikeout,
		vertAlign:      strings.ToLower(strings.TrimSpace(base.VertAlign)),
		colorHex:       fontColorHex,
	}
	fontID := b.addFont(fk)
	fillID := 0
	if base.GradientFill != nil && len(base.GradientFill.Stops) > 0 {
		fillID = b.addFill(xlsxFillEntry{grad: base.GradientFill})
	} else if base.FillPattern != "" && !strings.EqualFold(base.FillPattern, "none") && !strings.EqualFold(base.FillPattern, "solid") {
		fgHex, bgHex := "", ""
		if base.FillColor != nil {
			fgHex = xlsxColorToARGBHex(*base.FillColor)
		}
		if base.FillBgColor != nil {
			bgHex = xlsxColorToARGBHex(*base.FillBgColor)
		}
		fillID = b.addFill(xlsxFillEntry{pattern: base.FillPattern, fgHex: fgHex, bgHex: bgHex})
	} else if base.FillColor != nil && base.FillColor.A > 0 {
		fillID = b.addFill(xlsxFillEntry{pattern: "solid", fgHex: xlsxColorToARGBHex(*base.FillColor)})
	}
	var bk xlsxBorderKey
	for i := 0; i < 4; i++ {
		if base.Borders[i] != nil && base.Borders[i].Style != "" && !strings.EqualFold(base.Borders[i].Style, "none") {
			cHex := "FF000000"
			if base.Borders[i].Color != nil {
				cHex = xlsxColorToARGBHex(*base.Borders[i].Color)
			}
			bk.sides[i] = xlsxBorderSideKey{style: base.Borders[i].Style, colorHex: cHex}
		}
	}
	if base.Diagonal != nil && base.Diagonal.Style != "" && !strings.EqualFold(base.Diagonal.Style, "none") && (base.DiagonalUp || base.DiagonalDown) {
		cHex := "FF000000"
		if base.Diagonal.Color != nil {
			cHex = xlsxColorToARGBHex(*base.Diagonal.Color)
		}
		bk.diagonal = xlsxBorderSideKey{style: base.Diagonal.Style, colorHex: cHex}
		bk.diagUp = base.DiagonalUp
		bk.diagDown = base.DiagonalDown
	}
	borderID := b.addBorder(bk)
	xk := xlsxXfKey{
		numFmtID:     numID,
		fontID:       fontID,
		fillID:       fillID,
		borderID:     borderID,
		hAlign:       strings.TrimSpace(base.HAlign),
		vAlign:       strings.TrimSpace(base.VAlign),
		wrapText:     base.WrapText,
		textRot:      base.TextRotation,
		indent:       base.Indent,
		shrinkToFit:  base.ShrinkToFit,
		readingOrder: base.ReadingOrder,
		isCheckbox:   isCheckbox,
	}
	if base.Locked != nil {
		xk.hasLocked = true
		xk.locked = *base.Locked
	}
	if base.Hidden != nil {
		xk.hasHidden = true
		xk.hidden = *base.Hidden
	}
	if isCheckbox {
		b.hasCheckbox = true
	}
	if idx, ok := b.xfIndex[xk]; ok {
		return idx
	}
	idx := len(b.xfs)
	b.xfs = append(b.xfs, xk)
	b.xfIndex[xk] = idx
	return idx
}

// buildXML 严格按ECMA-376§18.8元素顺序生成包含渐变、图案、对角边框与dxfs的xl/styles.xml
// 返回: []byte styles.xml字节切片
func (b *xlsxStyleBuilder) buildXML() []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<styleSheet xmlns="`+xlsxNSMain+`">`...)
	if len(b.customFmts) > 0 {
		buf = append(buf, `<numFmts count="`...)
		buf = strconv.AppendInt(buf, int64(len(b.customFmts)), 10)
		buf = append(buf, `">`...)
		for _, nf := range b.customFmts {
			buf = append(buf, `<numFmt numFmtId="`...)
			buf = strconv.AppendInt(buf, int64(nf.id), 10)
			buf = append(buf, `" formatCode="`...)
			buf = xlsxAppendXStringXML(buf, nf.code)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</numFmts>`...)
	}
	buf = append(buf, `<fonts count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.fonts)), 10)
	buf = append(buf, `">`...)
	for _, f := range b.fonts {
		buf = append(buf, `<font>`...)
		if f.bold {
			buf = append(buf, `<b/>`...)
		}
		if f.italic {
			buf = append(buf, `<i/>`...)
		}
		if f.strikeout {
			buf = append(buf, `<strike/>`...)
		}
		if f.underline {
			if f.underlineStyle != "" && f.underlineStyle != "single" {
				buf = append(buf, `<u val="`...)
				buf = appendXMLEscaped(buf, f.underlineStyle)
				buf = append(buf, `"/>`...)
			} else {
				buf = append(buf, `<u/>`...)
			}
		}
		if f.vertAlign != "" && f.vertAlign != "baseline" {
			buf = append(buf, `<vertAlign val="`...)
			buf = appendXMLEscaped(buf, f.vertAlign)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `<sz val="`...)
		buf = append(buf, xlsxFormatFloatTrim(float64(f.sizeTent)/10.0, 1)...)
		buf = append(buf, `"/>`...)
		if f.colorHex != "" {
			buf = append(buf, `<color rgb="`...)
			buf = append(buf, f.colorHex...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `<name val="`...)
		buf = appendXMLEscaped(buf, f.family)
		buf = append(buf, `"/>`...)
		if f.scheme == "major" || f.scheme == "minor" {
			buf = append(buf, `<scheme val="`+f.scheme+`"/>`...)
		}
		buf = append(buf, `</font>`...)
	}
	buf = append(buf, `</fonts>`...)
	buf = append(buf, `<fills count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.fills)), 10)
	buf = append(buf, `">`...)
	for _, fl := range b.fills {
		if fl.grad != nil && len(fl.grad.Stops) > 0 {
			g := fl.grad
			buf = append(buf, `<fill><gradientFill`...)
			if strings.EqualFold(g.Type, "path") {
				buf = append(buf, ` type="path" left="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Left, 4)...)
				buf = append(buf, `" right="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Right, 4)...)
				buf = append(buf, `" top="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Top, 4)...)
				buf = append(buf, `" bottom="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Bottom, 4)...)
				buf = append(buf, '"')
			} else if g.Degree != 0 {
				buf = append(buf, ` degree="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Degree, 2)...)
				buf = append(buf, '"')
			}
			buf = append(buf, '>')
			for _, st := range g.Stops {
				buf = append(buf, `<stop position="`...)
				buf = append(buf, xlsxFormatFloatTrim(clamp01(st.Position), 4)...)
				buf = append(buf, `"><color rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(st.Color)...)
				buf = append(buf, `"/></stop>`...)
			}
			buf = append(buf, `</gradientFill></fill>`...)
		} else if fl.pattern == "solid" && fl.fgHex != "" {
			buf = append(buf, `<fill><patternFill patternType="solid"><fgColor rgb="`...)
			buf = append(buf, fl.fgHex...)
			buf = append(buf, `"/><bgColor indexed="64"/></patternFill></fill>`...)
		} else if fl.pattern != "none" && (fl.fgHex != "" || fl.bgHex != "") {
			buf = append(buf, `<fill><patternFill patternType="`...)
			buf = appendXMLEscaped(buf, fl.pattern)
			buf = append(buf, `">`...)
			if fl.fgHex != "" {
				buf = append(buf, `<fgColor rgb="`...)
				buf = append(buf, fl.fgHex...)
				buf = append(buf, `"/>`...)
			}
			if fl.bgHex != "" {
				buf = append(buf, `<bgColor rgb="`...)
				buf = append(buf, fl.bgHex...)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</patternFill></fill>`...)
		} else {
			buf = append(buf, `<fill><patternFill patternType="`...)
			buf = appendXMLEscaped(buf, fl.pattern)
			buf = append(buf, `"/></fill>`...)
		}
	}
	buf = append(buf, `</fills>`...)
	buf = append(buf, `<borders count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.borders)), 10)
	buf = append(buf, `">`...)
	sideOrder := [4]int{3, 1, 0, 2}
	sideTags := [4]string{"left", "right", "top", "bottom"}
	for _, bd := range b.borders {
		buf = append(buf, `<border`...)
		if bd.diagUp {
			buf = append(buf, ` diagonalUp="1"`...)
		}
		if bd.diagDown {
			buf = append(buf, ` diagonalDown="1"`...)
		}
		buf = append(buf, '>')
		for i, si := range sideOrder {
			sd := bd.sides[si]
			tag := sideTags[i]
			if sd.style == "" {
				buf = append(buf, '<')
				buf = append(buf, tag...)
				buf = append(buf, `/>`...)
			} else {
				buf = append(buf, '<')
				buf = append(buf, tag...)
				buf = append(buf, ` style="`...)
				buf = appendXMLEscaped(buf, sd.style)
				buf = append(buf, `"><color rgb="`...)
				buf = append(buf, sd.colorHex...)
				buf = append(buf, `"/></`...)
				buf = append(buf, tag...)
				buf = append(buf, '>')
			}
		}
		if bd.diagonal.style != "" {
			buf = append(buf, `<diagonal style="`...)
			buf = appendXMLEscaped(buf, bd.diagonal.style)
			buf = append(buf, `"><color rgb="`...)
			buf = append(buf, bd.diagonal.colorHex...)
			buf = append(buf, `"/></diagonal></border>`...)
		} else {
			buf = append(buf, `<diagonal/></border>`...)
		}
	}
	buf = append(buf, `</borders>`...)
	buf = append(buf, `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`...)
	buf = append(buf, `<cellXfs count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.xfs)), 10)
	buf = append(buf, `">`...)
	for _, xf := range b.xfs {
		buf = append(buf, `<xf numFmtId="`...)
		buf = strconv.AppendInt(buf, int64(xf.numFmtID), 10)
		buf = append(buf, `" fontId="`...)
		buf = strconv.AppendInt(buf, int64(xf.fontID), 10)
		buf = append(buf, `" fillId="`...)
		buf = strconv.AppendInt(buf, int64(xf.fillID), 10)
		buf = append(buf, `" borderId="`...)
		buf = strconv.AppendInt(buf, int64(xf.borderID), 10)
		buf = append(buf, `" xfId="0"`...)
		if xf.numFmtID > 0 {
			buf = append(buf, ` applyNumberFormat="1"`...)
		}
		if xf.fontID > 0 {
			buf = append(buf, ` applyFont="1"`...)
		}
		if xf.fillID > 0 {
			buf = append(buf, ` applyFill="1"`...)
		}
		if xf.borderID > 0 {
			buf = append(buf, ` applyBorder="1"`...)
		}
		hasAln := xf.hAlign != "" || xf.vAlign != "" || xf.wrapText || xf.textRot != 0 || xf.indent > 0 || xf.shrinkToFit || xf.readingOrder > 0
		hasProt := xf.hasLocked || xf.hasHidden
		hasExt := xf.isCheckbox
		if hasAln {
			buf = append(buf, ` applyAlignment="1"`...)
		}
		if hasProt {
			buf = append(buf, ` applyProtection="1"`...)
		}
		if hasAln || hasProt || hasExt {
			buf = append(buf, '>')
			if hasAln {
				buf = append(buf, `<alignment`...)
				if xf.hAlign != "" {
					buf = append(buf, ` horizontal="`...)
					buf = appendXMLEscaped(buf, xf.hAlign)
					buf = append(buf, '"')
				}
				if xf.vAlign != "" {
					buf = append(buf, ` vertical="`...)
					buf = appendXMLEscaped(buf, xf.vAlign)
					buf = append(buf, '"')
				}
				if xf.textRot != 0 {
					buf = append(buf, ` textRotation="`...)
					buf = strconv.AppendInt(buf, int64(xf.textRot), 10)
					buf = append(buf, '"')
				}
				if xf.wrapText {
					buf = append(buf, ` wrapText="1"`...)
				}
				if xf.indent > 0 {
					buf = append(buf, ` indent="`...)
					buf = strconv.AppendInt(buf, int64(xf.indent), 10)
					buf = append(buf, '"')
				}
				if xf.shrinkToFit {
					buf = append(buf, ` shrinkToFit="1"`...)
				}
				if xf.readingOrder > 0 {
					buf = append(buf, ` readingOrder="`...)
					buf = strconv.AppendInt(buf, int64(xf.readingOrder), 10)
					buf = append(buf, '"')
				}
				buf = append(buf, `/>`...)
			}
			if hasProt {
				buf = append(buf, `<protection`...)
				if xf.hasLocked {
					if xf.locked {
						buf = append(buf, ` locked="1"`...)
					} else {
						buf = append(buf, ` locked="0"`...)
					}
				}
				if xf.hasHidden {
					if xf.hidden {
						buf = append(buf, ` hidden="1"`...)
					} else {
						buf = append(buf, ` hidden="0"`...)
					}
				}
				buf = append(buf, `/>`...)
			}
			if hasExt {
				buf = append(buf, `<extLst><ext uri="`+xlsxExtURIXFControls+`" xmlns:xfc="`+xlsxNSXFCtrl+`"><xfc:xfControls id="0"/></ext></extLst>`...)
			}
			buf = append(buf, `</xf>`...)
		} else {
			buf = append(buf, `/>`...)
		}
	}
	buf = append(buf, `</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`...)
	buf = append(buf, `<dxfs count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.dxfs)), 10)
	buf = append(buf, `">`...)
	for _, d := range b.dxfs {
		buf = append(buf, `<dxf>`...)
		hasFont := d.FontFamily != "" || d.FontSize > 0 || d.Bold != nil || d.Italic != nil || d.Underline != nil || d.Strikeout != nil || d.FontColor != nil
		if hasFont {
			buf = append(buf, `<font>`...)
			if d.Bold != nil {
				if *d.Bold {
					buf = append(buf, `<b/>`...)
				} else {
					buf = append(buf, `<b val="0"/>`...)
				}
			}
			if d.Italic != nil {
				if *d.Italic {
					buf = append(buf, `<i/>`...)
				} else {
					buf = append(buf, `<i val="0"/>`...)
				}
			}
			if d.Strikeout != nil {
				if *d.Strikeout {
					buf = append(buf, `<strike/>`...)
				} else {
					buf = append(buf, `<strike val="0"/>`...)
				}
			}
			if d.Underline != nil {
				if *d.Underline {
					if d.UnderlineStyle != "" && d.UnderlineStyle != "single" {
						buf = append(buf, `<u val="`...)
						buf = appendXMLEscaped(buf, d.UnderlineStyle)
						buf = append(buf, `"/>`...)
					} else {
						buf = append(buf, `<u/>`...)
					}
				} else {
					buf = append(buf, `<u val="none"/>`...)
				}
			}
			if d.FontSize > 0 {
				buf = append(buf, `<sz val="`...)
				buf = append(buf, xlsxFormatFloatTrim(d.FontSize, 1)...)
				buf = append(buf, `"/>`...)
			}
			if d.FontColor != nil {
				buf = append(buf, `<color rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(*d.FontColor)...)
				buf = append(buf, `"/>`...)
			}
			if d.FontFamily != "" {
				buf = append(buf, `<name val="`...)
				buf = appendXMLEscaped(buf, d.FontFamily)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</font>`...)
		}
		if d.NumFmt != "" {
			buf = append(buf, `<numFmt numFmtId="0" formatCode="`...)
			buf = xlsxAppendXStringXML(buf, d.NumFmt)
			buf = append(buf, `"/>`...)
		}
		if d.GradientFill != nil && len(d.GradientFill.Stops) > 0 {
			g := d.GradientFill
			buf = append(buf, `<fill><gradientFill`...)
			if strings.EqualFold(g.Type, "path") {
				buf = append(buf, ` type="path" left="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Left, 4)...)
				buf = append(buf, `" right="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Right, 4)...)
				buf = append(buf, `" top="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Top, 4)...)
				buf = append(buf, `" bottom="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Bottom, 4)...)
				buf = append(buf, '"')
			} else if g.Degree != 0 {
				buf = append(buf, ` degree="`...)
				buf = append(buf, xlsxFormatFloatTrim(g.Degree, 2)...)
				buf = append(buf, '"')
			}
			buf = append(buf, '>')
			for _, st := range g.Stops {
				buf = append(buf, `<stop position="`...)
				buf = append(buf, xlsxFormatFloatTrim(clamp01(st.Position), 4)...)
				buf = append(buf, `"><color rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(st.Color)...)
				buf = append(buf, `"/></stop>`...)
			}
			buf = append(buf, `</gradientFill></fill>`...)
		} else if d.FillColor != nil || d.FillBgColor != nil || d.FillPattern != "" {
			pat := d.FillPattern
			if pat == "" {
				pat = "solid"
			}
			buf = append(buf, `<fill><patternFill patternType="`...)
			buf = appendXMLEscaped(buf, pat)
			buf = append(buf, `">`...)
			if strings.EqualFold(pat, "solid") {
				solidClr := d.FillColor
				if solidClr == nil {
					solidClr = d.FillBgColor
				}
				if solidClr != nil {
					buf = append(buf, `<bgColor rgb="`...)
					buf = append(buf, xlsxColorToARGBHex(*solidClr)...)
					buf = append(buf, `"/>`...)
				}
			} else {
				if d.FillColor != nil {
					buf = append(buf, `<fgColor rgb="`...)
					buf = append(buf, xlsxColorToARGBHex(*d.FillColor)...)
					buf = append(buf, `"/>`...)
				}
				if d.FillBgColor != nil {
					buf = append(buf, `<bgColor rgb="`...)
					buf = append(buf, xlsxColorToARGBHex(*d.FillBgColor)...)
					buf = append(buf, `"/>`...)
				}
			}
			buf = append(buf, `</patternFill></fill>`...)
		}
		hasBdr := d.Borders[0] != nil || d.Borders[1] != nil || d.Borders[2] != nil || d.Borders[3] != nil
		if hasBdr {
			buf = append(buf, `<border>`...)
			for i, si := range sideOrder {
				bd := d.Borders[si]
				tag := sideTags[i]
				if bd == nil || bd.Style == "" {
					continue
				}
				cHex := "FF000000"
				if bd.Color != nil {
					cHex = xlsxColorToARGBHex(*bd.Color)
				}
				buf = append(buf, '<')
				buf = append(buf, tag...)
				buf = append(buf, ` style="`...)
				buf = appendXMLEscaped(buf, bd.Style)
				buf = append(buf, `"><color rgb="`...)
				buf = append(buf, cHex...)
				buf = append(buf, `"/></`...)
				buf = append(buf, tag...)
				buf = append(buf, '>')
			}
			buf = append(buf, `</border>`...)
		}
		buf = append(buf, `</dxf>`...)
	}
	buf = append(buf, `</dxfs></styleSheet>`...)
	return buf
}

// AddSheet 向工作簿追加新的工作表并返回其指针视图
// 入参: name 新工作表名称
// 返回: *Sheet 新建工作表指针
func (wb *Workbook) AddSheet(name string) *Sheet {
	if wb == nil {
		return nil
	}
	if strings.TrimSpace(name) == "" {
		name = "Sheet" + strconv.Itoa(len(wb.Sheets)+1)
	}
	sh := &Sheet{
		Name:             name,
		ColWidths:        make(map[int]float64),
		RowHeights:       make(map[int]float64),
		HiddenCols:       make(map[int]bool),
		HiddenRows:       make(map[int]bool),
		CustomRowHeights: make(map[int]bool),
		DefaultColWidth:  xlsxDefaultColWidthPt,
		DefaultRowHeight: xlsxDefaultRowHeightPt,
		PageSetup:        DefaultSheetPageSetup(),
		Rows:             make(map[int]map[int]Cell),
		MaxRow:           -1,
		MaxCol:           -1,
		date1904:         wb.Date1904,
		wb:               wb,
	}
	wb.Sheets = append(wb.Sheets, sh)
	return sh
}

// SheetIndex 按名称查找工作表在工作簿中的零基索引（精确匹配优先，不区分大小写回退，未命中返回-1）
// 入参: name 工作表名称
// 返回: int 工作表零基索引，未命中返回-1
func (wb *Workbook) SheetIndex(name string) int {
	if wb == nil || name == "" {
		return -1
	}
	for i := range wb.Sheets {
		if wb.Sheets[i] != nil && wb.Sheets[i].Name == name {
			return i
		}
	}
	for i := range wb.Sheets {
		if wb.Sheets[i] != nil && strings.EqualFold(wb.Sheets[i].Name, name) {
			return i
		}
	}
	return -1
}

// SheetByName 按名称查找工作表并返回其指针视图，未命中返回nil
// 入参: name 工作表名称
// 返回: *Sheet 命中的工作表指针
func (wb *Workbook) SheetByName(name string) *Sheet {
	idx := wb.SheetIndex(name)
	if idx < 0 {
		return nil
	}
	return wb.Sheets[idx]
}

// DeleteSheet 按名称删除工作表并同步修正活动工作表索引与局部定义名称绑定
// 入参: name 待删除工作表名称
// 返回: error 空工作簿或未找到错误
func (wb *Workbook) DeleteSheet(name string) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	idx := wb.SheetIndex(name)
	if idx < 0 {
		return fmt.Errorf("%w: sheet %q", ErrNotFound, name)
	}
	wb.Sheets = append(wb.Sheets[:idx], wb.Sheets[idx+1:]...)
	if len(wb.Sheets) == 0 {
		wb.ActiveSheet = 0
	} else if wb.ActiveSheet > idx {
		wb.ActiveSheet--
	} else if wb.ActiveSheet >= len(wb.Sheets) {
		wb.ActiveSheet = len(wb.Sheets) - 1
	}
	if len(wb.DefinedNames) > 0 {
		kept := wb.DefinedNames[:0]
		for _, dn := range wb.DefinedNames {
			if dn.HasLocalID {
				if dn.LocalSheetID == idx {
					continue
				}
				if dn.LocalSheetID > idx {
					dn.LocalSheetID--
				}
			}
			kept = append(kept, dn)
		}
		wb.DefinedNames = kept
	}
	xlsxRebindWorkbookSheets(wb)
	return nil
}

// RenameSheet 重命名指定工作表并自动联动更新全工作簿公式、命名区域、图表、数据验证、条件格式、迷你图与内部超链接引用
// 入参: oldName 原工作表名称, newName 新工作表名称
// 返回: error 参数非法、未找到或重名冲突错误
func (wb *Workbook) RenameSheet(oldName, newName string) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	idx := wb.SheetIndex(oldName)
	if idx < 0 {
		return fmt.Errorf("%w: sheet %q", ErrNotFound, oldName)
	}
	target := strings.TrimSpace(newName)
	if !xlsxIsValidSheetName(target) {
		return fmt.Errorf("%w: invalid sheet name %q", ErrInvalidReference, newName)
	}
	if exist := wb.SheetIndex(target); exist >= 0 && exist != idx {
		return fmt.Errorf("ooxgo: sheet %q already exists", target)
	}
	actualOld := wb.Sheets[idx].Name
	wb.Sheets[idx].Name = target
	if actualOld == target {
		return nil
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				changed := false
				if cell.Formula != "" {
					nf := xlsxRenameSheetInFormula(cell.Formula, actualOld, target)
					if nf != cell.Formula {
						cell.Formula = nf
						changed = true
					}
				}
				if cell.LinkLocation != "" {
					nl := xlsxRenameSheetInFormula(cell.LinkLocation, actualOld, target)
					if nl != cell.LinkLocation {
						cell.LinkLocation = nl
						changed = true
					}
				}
				if changed {
					cols[c] = cell
				}
			}
			sh.Rows[r] = cols
		}
		for i := range sh.ConditionalFormats {
			for j := range sh.ConditionalFormats[i].Rules {
				for k := range sh.ConditionalFormats[i].Rules[j].Formulas {
					sh.ConditionalFormats[i].Rules[j].Formulas[k] = xlsxRenameSheetInFormula(sh.ConditionalFormats[i].Rules[j].Formulas[k], actualOld, target)
				}
			}
		}
		for i := range sh.DataValidations {
			if sh.DataValidations[i].Formula1 != "" {
				sh.DataValidations[i].Formula1 = xlsxRenameSheetInFormula(sh.DataValidations[i].Formula1, actualOld, target)
			}
			if sh.DataValidations[i].Formula2 != "" {
				sh.DataValidations[i].Formula2 = xlsxRenameSheetInFormula(sh.DataValidations[i].Formula2, actualOld, target)
			}
		}
		for i := range sh.SparklineGroups {
			for j := range sh.SparklineGroups[i].Sparklines {
				if sh.SparklineGroups[i].Sparklines[j].Formula != "" {
					sh.SparklineGroups[i].Sparklines[j].Formula = xlsxRenameSheetInFormula(sh.SparklineGroups[i].Sparklines[j].Formula, actualOld, target)
				}
			}
		}
		for i := range sh.Charts {
			if sh.Charts[i].Chart == nil {
				continue
			}
			for j := range sh.Charts[i].Chart.Series {
				ser := &sh.Charts[i].Chart.Series[j]
				if ser.CategoryFormula != "" {
					ser.CategoryFormula = xlsxRenameSheetInFormula(ser.CategoryFormula, actualOld, target)
				}
				if ser.ValueFormula != "" {
					ser.ValueFormula = xlsxRenameSheetInFormula(ser.ValueFormula, actualOld, target)
				}
				if ser.XFormula != "" {
					ser.XFormula = xlsxRenameSheetInFormula(ser.XFormula, actualOld, target)
				}
				if ser.BubbleFormula != "" {
					ser.BubbleFormula = xlsxRenameSheetInFormula(ser.BubbleFormula, actualOld, target)
				}
			}
		}
		for i := range sh.PivotTables {
			if strings.EqualFold(sh.PivotTables[i].SourceSheet, actualOld) {
				sh.PivotTables[i].SourceSheet = target
			}
		}
	}
	for i := range wb.DefinedNames {
		if wb.DefinedNames[i].Formula != "" {
			wb.DefinedNames[i].Formula = xlsxRenameSheetInFormula(wb.DefinedNames[i].Formula, actualOld, target)
		}
	}
	return nil
}

// CopySheet 深拷贝指定源工作表全部数据、样式、绘图、批注、验证与保护配置并追加为新表
// 入参: srcName 源工作表名称, dstName 新目标工作表名称
// 返回: *Sheet 拷贝生成的新工作表指针, error 参数非法、未找到或重名错误
func (wb *Workbook) CopySheet(srcName, dstName string) (*Sheet, error) {
	if wb == nil {
		return nil, fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	idx := wb.SheetIndex(srcName)
	if idx < 0 {
		return nil, fmt.Errorf("%w: sheet %q", ErrNotFound, srcName)
	}
	target := strings.TrimSpace(dstName)
	if !xlsxIsValidSheetName(target) {
		return nil, fmt.Errorf("%w: invalid destination sheet name %q", ErrInvalidReference, dstName)
	}
	if wb.SheetIndex(target) >= 0 {
		return nil, fmt.Errorf("ooxgo: sheet %q already exists", target)
	}
	cp := xlsxCloneSheet(wb.Sheets[idx])
	cp.Name = target
	cp.wb = wb
	cp.srcPartPath = ""
	wb.Sheets = append(wb.Sheets, cp)
	return cp, nil
}

// MoveSheet 将工作表从fromIdx移动到toIdx并同步修正活动页签与局部定义名称索引
// 入参: fromIdx 原零基工作表索引, toIdx 目标零基工作表索引
// 返回: error 空工作簿或索引越界错误
func (wb *Workbook) MoveSheet(fromIdx, toIdx int) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	n := len(wb.Sheets)
	if fromIdx < 0 || fromIdx >= n || toIdx < 0 || toIdx >= n {
		return fmt.Errorf("%w: sheet index (%d -> %d)", ErrOutOfRange, fromIdx, toIdx)
	}
	if fromIdx == toIdx {
		return nil
	}
	sh := wb.Sheets[fromIdx]
	if fromIdx < toIdx {
		copy(wb.Sheets[fromIdx:toIdx], wb.Sheets[fromIdx+1:toIdx+1])
	} else {
		copy(wb.Sheets[toIdx+1:fromIdx+1], wb.Sheets[toIdx:fromIdx])
	}
	wb.Sheets[toIdx] = sh
	remapIdx := func(i int) int {
		if i == fromIdx {
			return toIdx
		}
		if fromIdx < toIdx && i > fromIdx && i <= toIdx {
			return i - 1
		}
		if fromIdx > toIdx && i >= toIdx && i < fromIdx {
			return i + 1
		}
		return i
	}
	wb.ActiveSheet = remapIdx(wb.ActiveSheet)
	for i := range wb.DefinedNames {
		if wb.DefinedNames[i].HasLocalID {
			wb.DefinedNames[i].LocalSheetID = remapIdx(wb.DefinedNames[i].LocalSheetID)
		}
	}
	xlsxRebindWorkbookSheets(wb)
	return nil
}

// SetActiveSheet 设置工作簿打开时默认激活的零基工作表索引
// 入参: idx 默认激活的零基工作表索引
func (wb *Workbook) SetActiveSheet(idx int) {
	if wb == nil {
		return
	}
	if idx < 0 {
		idx = 0
	}
	if len(wb.Sheets) > 0 && idx >= len(wb.Sheets) {
		idx = len(wb.Sheets) - 1
	}
	wb.ActiveSheet = idx
}

// SetProtection 设置工作簿结构与窗口保护配置（提供明文Password时写出自动派生SHA-512哈希）
// 入参: prot 工作簿保护配置
func (wb *Workbook) SetProtection(prot WorkbookProtection) {
	if wb == nil {
		return
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	wb.Protection = &cp
}

// SetFileSharing 设置工作簿只读推荐与修改保护口令配置
// 入参: fs 工作簿文件共享配置
func (wb *Workbook) SetFileSharing(fs WorkbookFileSharing) {
	if wb == nil {
		return
	}
	cp := fs
	cp.Password = bytes.Clone(fs.Password)
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(fs.Hash))
	wb.FileSharing = &cp
}

// SetDate1904 切换工作簿及全部工作表的1904日期历法标记
// 入参: enable 是否启用1904日期历法
func (wb *Workbook) SetDate1904(enable bool) {
	if wb == nil {
		return
	}
	wb.Date1904 = enable
	for i := range wb.Sheets {
		if wb.Sheets[i] != nil {
			wb.Sheets[i].date1904 = enable
		}
	}
}

// AddDefinedName 向工作簿追加命名常量或命名区域定义
// 入参: dn 命名常量或命名区域定义
func (wb *Workbook) AddDefinedName(dn DefinedName) {
	if wb == nil || strings.TrimSpace(dn.Name) == "" {
		return
	}
	wb.DefinedNames = append(wb.DefinedNames, dn)
}

// WriteToContext 在支持Context取消的前提下将工作簿序列化为标准ECMA-376明文或流式加密XLSX流写出（若工作簿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消Context，nil不检查取消, w 目标输出流, opts 写出配置选项
// 返回: int64 写入的字节数, error 参数、取消、编码或写入错误
func (wb *Workbook) WriteToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	if wb == nil || w == nil {
		return 0, fmt.Errorf("%w: workbook or writer", ErrNilArgument)
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return 0, err
		}
	}
	cfg := applyWriteOptions(opts)
	opc, err := xlsxBuildOPC(wb, cfg)
	if err != nil {
		return 0, err
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return 0, err
		}
	}
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return 0, err
	}
	if err := opc.writeTo(sink); err != nil {
		sink.Abort()
		return 0, err
	}
	return sink.FinishContext(ctx)
}

// WriteTo 将工作簿序列化为标准ECMA-376明文XLSX流写出并满足io.WriterTo Interface
// 入参: w 目标输出流
// 返回: int64 写入的字节数, error 参数、编码或写入错误
func (wb *Workbook) WriteTo(w io.Writer) (int64, error) {
	return wb.WriteToContext(context.Background(), w)
}

// WriteToWithOptions 携带写出选项将工作簿序列化为标准ECMA-376明文或流式加密XLSX流写出
// 入参: w 目标输出流, opts 写出配置选项
// 返回: int64 写入的字节数, error 参数、编码或写入错误
func (wb *Workbook) WriteToWithOptions(w io.Writer, opts ...WriteOption) (int64, error) {
	return wb.WriteToContext(context.Background(), w, opts...)
}

// SaveFileContext 在支持Context取消的前提下将工作簿保存为指定路径的标准XLSX文件（原地覆写先写临时文件再原子替换；若工作簿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消Context，nil不检查取消, path 目标文件路径, opts 写出配置选项
// 返回: error 参数、取消、写入或原子替换错误
func (wb *Workbook) SaveFileContext(ctx context.Context, path string, opts ...WriteOption) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	return saveOOXMLFileAtomic(ctx, path, func(w io.Writer) (int64, error) {
		return wb.WriteToContext(ctx, w, opts...)
	})
}

// SaveFile 将工作簿保存为指定路径的标准XLSX文件（支持可选加密选项）
// 入参: path 目标文件路径, opts 写出配置选项
// 返回: error 参数、写入或保存错误
func (wb *Workbook) SaveFile(path string, opts ...WriteOption) error {
	return wb.SaveFileContext(context.Background(), path, opts...)
}

// FindText 在整份工作簿全部工作表中查找包含指定子串的单元格位置与文本内容
// 入参: query 待搜索子串
// 返回: []CellTextMatch 命中单元格结果切片
func (wb *Workbook) FindText(query string) []CellTextMatch {
	if wb == nil || query == "" {
		return nil
	}
	var matches []CellTextMatch
	for si, sh := range wb.Sheets {
		if sh != nil {
			xlsxFindSheetText(sh, si, query, &matches)
		}
	}
	return matches
}

// ReplaceText 在整份工作簿全部工作表中按映射表批量替换单元格文本并同步清空旧公式与数组标记，返回替换总次数
// 入参: replacements 待替换原文本到目标文本的映射表
// 返回: int 实际替换总次数
func (wb *Workbook) ReplaceText(replacements map[string]string) int {
	if wb == nil || len(replacements) == 0 {
		return 0
	}
	total := 0
	for _, sh := range wb.Sheets {
		if sh != nil {
			total += sh.ReplaceText(replacements)
		}
	}
	return total
}

// ReplaceTextRegexp 使用正则表达式在整份工作簿全部工作表中替换单元格文本并同步清空旧公式与数组标记，返回替换总次数
// 入参: re 编译后的正则表达式, repl 替换模板字符串
// 返回: int 实际替换总次数
func (wb *Workbook) ReplaceTextRegexp(re *regexp.Regexp, repl string) int {
	if wb == nil || re == nil {
		return 0
	}
	total := 0
	for _, sh := range wb.Sheets {
		if sh != nil {
			total += sh.ReplaceTextRegexp(re, repl)
		}
	}
	return total
}

// isDate1904 判断当前工作表是否处于1904日期历法模式
// 返回: bool 是否启用1904日期历法
func (s *Sheet) isDate1904() bool {
	if s == nil {
		return false
	}
	if s.wb != nil && s.wb.Date1904 {
		return true
	}
	return s.date1904
}

// SetCell 在指定零基行列写入完整Cell结构并同步更新最大行列边界
// 入参: row 零基行号, col 零基列号, cell 完整单元格值
func (s *Sheet) SetCell(row, col int, cell Cell) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	if s.Rows == nil {
		s.Rows = make(map[int]map[int]Cell)
	}
	rowMap := s.Rows[row]
	if rowMap == nil {
		rowMap = make(map[int]Cell)
		s.Rows[row] = rowMap
	}
	rowMap[col] = cell
	if row > s.MaxRow {
		s.MaxRow = row
	}
	if col > s.MaxCol {
		s.MaxCol = col
	}
}

// SetCellValue 在指定零基行列设置Go原生值并自动清空旧公式、共享/数组/溢出、富文本、内嵌图片与复选框残留，仅保留样式与超链接
// 入参: row 零基行号, col 零基列号, val Go原生单元格值
func (s *Sheet) SetCellValue(row, col int, val any) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	existing := s.Cell(row, col)
	cell := Cell{
		FormulaSharedIdx: -1,
		LinkURI:          existing.LinkURI,
		LinkLocation:     existing.LinkLocation,
		LinkTooltip:      existing.LinkTooltip,
		Style:            existing.Style,
	}
	date1904 := s.isDate1904()
	numFmt := ""
	numFmtID := 0
	if cell.Style != nil {
		numFmt = cell.Style.NumFmt
		numFmtID = cell.Style.NumFmtID
	}
	applyNum := func(f float64, raw string) {
		cell.Type = CellNumber
		cell.Raw = raw
		fv := xlsxFormatNumberFull(f, numFmtID, numFmt, date1904, nil)
		cell.Text = fv.text
		cell.NumColor = fv.color
	}
	applyStr := func(str string) {
		cell.Type = CellString
		cell.Raw = str
		if numFmt != "" {
			fv := xlsxFormatTextValue(str, numFmt, nil)
			cell.Text = fv.text
			cell.NumColor = fv.color
		} else {
			cell.Text = str
		}
	}
	switch v := val.(type) {
	case nil:
		cell.Type = CellEmpty
	case string:
		applyStr(v)
	case []byte:
		applyStr(string(v))
	case bool:
		cell.Type = CellBool
		if v {
			cell.Raw = "1"
			cell.Text = "TRUE"
		} else {
			cell.Raw = "0"
			cell.Text = "FALSE"
		}
	case int:
		applyNum(float64(v), strconv.Itoa(v))
	case int8:
		applyNum(float64(v), strconv.FormatInt(int64(v), 10))
	case int16:
		applyNum(float64(v), strconv.FormatInt(int64(v), 10))
	case int32:
		applyNum(float64(v), strconv.FormatInt(int64(v), 10))
	case int64:
		applyNum(float64(v), strconv.FormatInt(v, 10))
	case uint:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint8:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint16:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint32:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint64:
		applyNum(float64(v), strconv.FormatUint(v, 10))
	case float32:
		f := float64(v)
		if math.IsNaN(f) || math.IsInf(f, 0) {
			cell.Type = CellError
			cell.Raw = xlsxErrNum
			cell.Text = xlsxErrNum
		} else {
			raw := strconv.FormatFloat(f, 'g', -1, 32)
			if cleanF, err := strconv.ParseFloat(raw, 64); err == nil {
				applyNum(cleanF, raw)
			} else {
				applyNum(f, raw)
			}
		}
	case float64:
		if math.IsNaN(v) || math.IsInf(v, 0) {
			cell.Type = CellError
			cell.Raw = xlsxErrNum
			cell.Text = xlsxErrNum
		} else {
			applyNum(v, strconv.FormatFloat(v, 'g', 15, 64))
		}
	case time.Time:
		if v.IsZero() {
			cell.Type = CellEmpty
		} else {
			withTime := v.Hour() != 0 || v.Minute() != 0 || v.Second() != 0 || v.Nanosecond() != 0
			if xlsxTimeBeforeEpoch(v, date1904) {
				if withTime {
					applyStr(v.Format("2006-01-02 15:04:05"))
				} else {
					applyStr(v.Format("2006-01-02"))
				}
			} else {
				serial := xlsxTimeToSerial(v, date1904)
				cell.Type = CellDate
				cell.Raw = strconv.FormatFloat(serial, 'f', 10, 64)
				cell.Raw = strings.TrimRight(strings.TrimRight(cell.Raw, "0"), ".")
				if numFmt == "" && numFmtID == 0 {
					if withTime {
						numFmt = "yyyy-mm-dd hh:mm:ss"
					} else {
						numFmt = "yyyy-mm-dd"
					}
					stCopy := &CellStyle{NumFmt: numFmt}
					if cell.Style != nil {
						stCopy = cell.Style.Clone()
						stCopy.NumFmt = numFmt
					}
					cell.Style = stCopy
				}
				fv := xlsxFormatNumberFull(serial, numFmtID, numFmt, date1904, nil)
				cell.Text = fv.text
				cell.NumColor = fv.color
			}
		}
	case fmt.Stringer:
		applyStr(v.String())
	default:
		applyStr(fmt.Sprint(v))
	}
	if cell.Type == CellNumber && (numFmt != "" || numFmtID > 0) && xlsxIsDateFormat(numFmtID, numFmt) {
		cell.Type = CellDate
	}
	s.SetCell(row, col, cell)
}

// SetCellFormula 为指定零基行列单元格设置公式表达式并自动清空旧缓存值、错误与旧共享/数组/溢出标记，保留样式与超链接
// 入参: row 零基行号, col 零基列号, formula 公式表达式
func (s *Sheet) SetCellFormula(row, col int, formula string) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	existing := s.Cell(row, col)
	f := strings.TrimSpace(formula)
	f = strings.TrimPrefix(f, "=")
	cell := Cell{
		Type:             CellEmpty,
		Formula:          f,
		FormulaSharedIdx: -1,
		LinkURI:          existing.LinkURI,
		LinkLocation:     existing.LinkLocation,
		LinkTooltip:      existing.LinkTooltip,
		Style:            existing.Style,
	}
	s.SetCell(row, col, cell)
}

// SetCellImage 在指定零基行列设置单元格内嵌图片（Office 365 Place in Cell）
// 入参: row 零基行号, col 零基列号, img 单元格内嵌图片定义
func (s *Sheet) SetCellImage(row, col int, img CellImage) {
	if s == nil || row < 0 || col < 0 || len(img.Data) == 0 {
		return
	}
	existing := s.Cell(row, col)
	cp := img
	cp.Data = append([]byte(nil), img.Data...)
	if cp.Format == "" {
		cp.Format, _ = detectMediaExtAndMIME(cp.Data, "png")
	}
	cell := Cell{
		Type:             CellEmpty,
		FormulaSharedIdx: -1,
		Image:            &cp,
		LinkURI:          existing.LinkURI,
		LinkLocation:     existing.LinkLocation,
		LinkTooltip:      existing.LinkTooltip,
		Style:            existing.Style,
	}
	s.SetCell(row, col, cell)
}

// SetCellCheckbox 在指定零基行列设置Excel 365原生布尔复选框
// 入参: row 零基行号, col 零基列号, checked 复选框勾选状态
func (s *Sheet) SetCellCheckbox(row, col int, checked bool) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	existing := s.Cell(row, col)
	raw, txt := "0", "FALSE"
	if checked {
		raw, txt = "1", "TRUE"
	}
	cell := Cell{
		Type:             CellBool,
		Raw:              raw,
		Text:             txt,
		IsCheckbox:       true,
		FormulaSharedIdx: -1,
		LinkURI:          existing.LinkURI,
		LinkLocation:     existing.LinkLocation,
		LinkTooltip:      existing.LinkTooltip,
		Style:            existing.Style,
	}
	s.SetCell(row, col, cell)
}

// SetCellRichText 为指定零基行列单元格设置多段富文本片段并同步生成拼接纯文本
// 入参: row 零基行号, col 零基列号, runs 富文本片段切片
func (s *Sheet) SetCellRichText(row, col int, runs []CellRichRun) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	existing := s.Cell(row, col)
	var sb strings.Builder
	for _, r := range runs {
		sb.WriteString(r.Text)
	}
	plain := sb.String()
	cell := Cell{
		Type:         CellString,
		Raw:          plain,
		Text:         plain,
		RichText:     xlsxCloneRichRuns(runs),
		LinkURI:      existing.LinkURI,
		LinkLocation: existing.LinkLocation,
		LinkTooltip:  existing.LinkTooltip,
		Style:        existing.Style,
	}
	s.SetCell(row, col, cell)
}

// SetCellStyle 为指定零基行列单元格设置样式并按新数字格式与Date1904历法刷新显示文本与条件色
// 入参: row 零基行号, col 零基列号, style 单元格样式指针
func (s *Sheet) SetCellStyle(row, col int, style *CellStyle) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	cell := s.Cell(row, col)
	cell.Style = style.Clone()
	date1904 := s.isDate1904()
	if (cell.Type == CellNumber || cell.Type == CellDate) && cell.Raw != "" && cell.Style != nil {
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
			if xlsxIsDateFormat(cell.Style.NumFmtID, cell.Style.NumFmt) {
				cell.Type = CellDate
			} else {
				cell.Type = CellNumber
			}
			res := xlsxFormatNumberFull(fv, cell.Style.NumFmtID, cell.Style.NumFmt, date1904, nil)
			cell.Text = res.text
			cell.NumColor = res.color
		}
	} else if cell.Type == CellString && len(cell.RichText) == 0 && cell.Style != nil && cell.Style.NumFmt != "" {
		res := xlsxFormatTextValue(cell.Raw, cell.Style.NumFmt, nil)
		cell.Text = res.text
		cell.NumColor = res.color
	}
	s.SetCell(row, col, cell)
}

// SetRowStyle 为指定零基行设置或清除行级默认样式（nil清除行样式）
// 入参: row 零基行号, style 行默认单元格样式指针
// 返回: error 空工作表或行号越界错误
func (s *Sheet) SetRowStyle(row int, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx {
		return fmt.Errorf("%w: row %d", ErrOutOfRange, row)
	}
	if style == nil {
		delete(s.RowStyles, row)
		return nil
	}
	if s.RowStyles == nil {
		s.RowStyles = make(map[int]*CellStyle)
	}
	s.RowStyles[row] = style.Clone()
	if row > s.MaxRow {
		s.MaxRow = row
	}
	return nil
}

// SetColStyle 为指定零基列设置或清除列级默认样式（nil清除列样式）
// 入参: col 零基列号, style 列默认单元格样式指针
// 返回: error 空工作表或列号越界错误
func (s *Sheet) SetColStyle(col int, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	if style == nil {
		delete(s.ColStyles, col)
		return nil
	}
	if s.ColStyles == nil {
		s.ColStyles = make(map[int]*CellStyle)
	}
	s.ColStyles[col] = style.Clone()
	if col > s.MaxCol {
		s.MaxCol = col
	}
	return nil
}

// SetRangeStyle 为指定零基起止行列闭区间内的所有单元格批量设置样式并自动规范化坐标序
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, style 单元格样式指针
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) SetRangeStyle(startRow, startCol, endRow, endCol int, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 || startRow > xlsxMaxRowIdx || endRow > xlsxMaxRowIdx || startCol > xlsxMaxColIdx || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: style range (%d,%d)-(%d,%d)", ErrOutOfRange, startRow, startCol, endRow, endCol)
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	for r := startRow; r <= endRow; r++ {
		for c := startCol; c <= endCol; c++ {
			s.SetCellStyle(r, c, style)
		}
	}
	return nil
}

// SetRangeBorder 为指定零基起止行列闭区间按外框与内网格设置区域边框，完整保留各单元格原有非边框样式
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, outer 外边框线型颜色（nil不改外框）, inner 内网格线型颜色（nil不改内框）
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) SetRangeBorder(startRow, startCol, endRow, endCol int, outer, inner *CellBorder) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 || startRow > xlsxMaxRowIdx || endRow > xlsxMaxRowIdx || startCol > xlsxMaxColIdx || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: border range (%d,%d)-(%d,%d)", ErrOutOfRange, startRow, startCol, endRow, endCol)
	}
	if outer == nil && inner == nil {
		return nil
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	for r := startRow; r <= endRow; r++ {
		for c := startCol; c <= endCol; c++ {
			cell := s.Cell(r, c)
			var st *CellStyle
			if cell.Style != nil {
				st = cell.Style.Clone()
			} else if eff := s.effectiveCellStyle(r, c); eff != nil {
				st = eff.Clone()
			} else {
				st = &CellStyle{}
			}
			if r == startRow {
				if outer != nil {
					st.Borders[0] = xlsxCloneBorder(outer)
				}
			} else if inner != nil {
				st.Borders[0] = xlsxCloneBorder(inner)
			}
			if c == endCol {
				if outer != nil {
					st.Borders[1] = xlsxCloneBorder(outer)
				}
			} else if inner != nil {
				st.Borders[1] = xlsxCloneBorder(inner)
			}
			if r == endRow {
				if outer != nil {
					st.Borders[2] = xlsxCloneBorder(outer)
				}
			} else if inner != nil {
				st.Borders[2] = xlsxCloneBorder(inner)
			}
			if c == startCol {
				if outer != nil {
					st.Borders[3] = xlsxCloneBorder(outer)
				}
			} else if inner != nil {
				st.Borders[3] = xlsxCloneBorder(inner)
			}
			cell.Style = st
			s.SetCell(r, c, cell)
		}
	}
	return nil
}

// MergeCells 合并指定零基起止行列矩形区域并更新工作表最大边界（越界或与已有合并区域重叠返回错误）
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号
// 返回: error 空工作表、坐标越界或区域重叠冲突错误
func (s *Sheet) MergeCells(startRow, startCol, endRow, endCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 || startRow > xlsxMaxRowIdx || endRow > xlsxMaxRowIdx || startCol > xlsxMaxColIdx || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: merge range (%d,%d)-(%d,%d)", ErrOutOfRange, startRow, startCol, endRow, endCol)
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	m := CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol}
	for _, ex := range s.Merges {
		if ex == m {
			return nil
		}
		if xlsxRangesOverlap(ex, m) {
			return fmt.Errorf("ooxgo: merge range %s overlaps existing merge range %s", xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex))
		}
	}
	s.Merges = append(s.Merges, m)
	if endRow > s.MaxRow {
		s.MaxRow = endRow
	}
	if endCol > s.MaxCol {
		s.MaxCol = endCol
	}
	return nil
}

// SetColWidthPt 设置指定零基列的宽度（单位pt）
// 入参: col 零基列号, widthPt 列宽磅值
// 返回: error 空工作表、列号越界或宽度非法错误
func (s *Sheet) SetColWidthPt(col int, widthPt float64) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	if widthPt < 0 || math.IsNaN(widthPt) || math.IsInf(widthPt, 0) {
		return fmt.Errorf("ooxgo: invalid column width %v", widthPt)
	}
	if s.ColWidths == nil {
		s.ColWidths = make(map[int]float64)
	}
	s.ColWidths[col] = widthPt
	return nil
}

// SetRowHeight 设置指定零基行的高度（单位pt）并标记为显式行高
// 入参: row 零基行号, heightPt 行高磅值
func (s *Sheet) SetRowHeight(row int, heightPt float64) {
	if s == nil || row < 0 {
		return
	}
	if s.RowHeights == nil {
		s.RowHeights = make(map[int]float64)
	}
	s.RowHeights[row] = heightPt
	if s.CustomRowHeights == nil {
		s.CustomRowHeights = make(map[int]bool)
	}
	s.CustomRowHeights[row] = true
	delete(s.autoRowHeights, row)
}

// SetColHidden 独立设置指定零基列的隐藏状态而不覆写其原始列宽
// 入参: col 零基列号, hidden 是否隐藏该列
func (s *Sheet) SetColHidden(col int, hidden bool) {
	if s == nil || col < 0 {
		return
	}
	if s.HiddenCols == nil {
		s.HiddenCols = make(map[int]bool)
	}
	if hidden {
		s.HiddenCols[col] = true
	} else {
		delete(s.HiddenCols, col)
	}
}

// SetRowHidden 独立设置指定零基行的隐藏状态而不覆写其原始行高
// 入参: row 零基行号, hidden 是否隐藏该行
func (s *Sheet) SetRowHidden(row int, hidden bool) {
	if s == nil || row < 0 {
		return
	}
	if s.HiddenRows == nil {
		s.HiddenRows = make(map[int]bool)
	}
	if hidden {
		s.HiddenRows[row] = true
	} else {
		delete(s.HiddenRows, row)
	}
}

// AddImage 向工作表追加锚定嵌入式图片
// 入参: img 锚定嵌入式图片定义
func (s *Sheet) AddImage(img SheetImage) {
	if s == nil || len(img.Data) == 0 {
		return
	}
	cp := img
	cp.Data = append([]byte(nil), img.Data...)
	s.Images = append(s.Images, cp)
}

// AddShape 向工作表追加DrawingML锚定矢量形状
// 入参: shape 锚定矢量形状定义
func (s *Sheet) AddShape(shape SheetShape) {
	if s == nil {
		return
	}
	s.Shapes = append(s.Shapes, shape)
}

// AddTable 向工作表追加Excel超级表ListObject并更新最大边界
// 入参: tbl 超级表定义
func (s *Sheet) AddTable(tbl SheetTable) {
	if s == nil {
		return
	}
	if tbl.HeaderRowCount == 0 && len(tbl.Columns) > 0 {
		tbl.HeaderRowCount = 1
	}
	tbl.Columns = append([]string(nil), tbl.Columns...)
	s.Tables = append(s.Tables, tbl)
	if tbl.Ref.EndRow > s.MaxRow {
		s.MaxRow = tbl.Ref.EndRow
	}
	if tbl.Ref.EndCol > s.MaxCol {
		s.MaxCol = tbl.Ref.EndCol
	}
}

// AddConditionalFormatting 向工作表追加一组条件格式规则
// 入参: cf 条件格式规则集合
func (s *Sheet) AddConditionalFormatting(cf ConditionalFormatting) {
	if s == nil || len(cf.Rules) == 0 {
		return
	}
	if len(cf.Ranges) == 0 && cf.SqRef != "" {
		cf.Ranges = xlsxParseSqRef(cf.SqRef)
	}
	s.ConditionalFormats = append(s.ConditionalFormats, cf)
}

// SetHyperlink 为指定单元格设置外部URI超链接与可选悬停提示
// 入参: row 零基行号, col 零基列号, uri 外部链接目标URI, tooltip 悬停提示文本
func (s *Sheet) SetHyperlink(row, col int, uri, tooltip string) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	cell := s.Cell(row, col)
	cell.LinkURI = uri
	cell.LinkTooltip = tooltip
	s.SetCell(row, col, cell)
}

// SetInternalLink 为指定单元格设置工作簿内部工作表位置跳转超链接
// 入参: row 零基行号, col 零基列号, location 内部位置引用, tooltip 悬停提示文本
func (s *Sheet) SetInternalLink(row, col int, location, tooltip string) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	cell := s.Cell(row, col)
	cell.LinkLocation = location
	cell.LinkTooltip = tooltip
	s.SetCell(row, col, cell)
}

// SetFreezePane 在工作表顶部冻结rows行与左侧冻结cols列
// 入参: rows 顶部冻结行数, cols 左侧冻结列数
func (s *Sheet) SetFreezePane(rows, cols int) {
	if s == nil || (rows <= 0 && cols <= 0) {
		return
	}
	active := "bottomRight"
	if rows > 0 && cols <= 0 {
		active = "bottomLeft"
	} else if rows <= 0 && cols > 0 {
		active = "topRight"
	}
	s.Pane = &SheetPane{
		XSplit:      float64(max(0, cols)),
		YSplit:      float64(max(0, rows)),
		TopLeftCell: xlsxFormatCellRef(max(0, rows), max(0, cols)),
		ActivePane:  active,
		State:       "frozen",
	}
}

// CellByRef 按Excel单元格坐标引用(如"A1")读取完整Cell结构
// 入参: ref A1格式单元格坐标引用
// 返回: Cell 读取到的单元格值, error 空工作表或引用格式非法错误
func (s *Sheet) CellByRef(ref string) (Cell, error) {
	if s == nil {
		return Cell{}, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return Cell{}, err
	}
	return s.Cell(r, c), nil
}

// CellValueByRef 按Excel单元格坐标引用(如"A1")返回单元格格式化显示文本
// 入参: ref A1格式单元格坐标引用
// 返回: string 单元格显示文本, error 空工作表或引用格式非法错误
func (s *Sheet) CellValueByRef(ref string) (string, error) {
	cell, err := s.CellByRef(ref)
	if err != nil {
		return "", err
	}
	return cell.Text, nil
}

// SetCellValueByRef 按Excel单元格坐标引用(如"A1")设置单元格Go原生值
// 入参: ref A1格式单元格坐标引用, val Go原生单元格值
// 返回: error 空工作表或引用格式非法错误
func (s *Sheet) SetCellValueByRef(ref string, val any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return err
	}
	s.SetCellValue(r, c, val)
	return nil
}

// SetCellFormulaByRef 按Excel单元格坐标引用(如"B2")设置单元格公式表达式
// 入参: ref A1格式单元格坐标引用, formula 公式表达式
// 返回: error 空工作表或引用格式非法错误
func (s *Sheet) SetCellFormulaByRef(ref, formula string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return err
	}
	s.SetCellFormula(r, c, formula)
	return nil
}

// SetCellStyleByRef 按Excel单元格坐标引用(如"A1")设置单元格样式
// 入参: ref A1格式单元格坐标引用, style 单元格样式指针
// 返回: error 空工作表或引用格式非法错误
func (s *Sheet) SetCellStyleByRef(ref string, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return err
	}
	s.SetCellStyle(r, c, style)
	return nil
}

// SetColWidthChars 按Excel字符数宽度单位设置指定零基列的宽度
// 入参: col 零基列号, chars Excel字符单位宽度
// 返回: error 空工作表、列号越界或宽度非法错误
func (s *Sheet) SetColWidthChars(col int, chars float64) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	if chars < 0 || math.IsNaN(chars) || math.IsInf(chars, 0) {
		return fmt.Errorf("ooxgo: invalid column width %v", chars)
	}
	fam, sz := s.normalFontFamily, s.normalFontSize
	if fam == "" && s.wb != nil {
		fam = s.wb.NormalFontFamily
	}
	if sz <= 0 && s.wb != nil {
		sz = s.wb.NormalFontSize
	}
	mdw := xlsxMeasureMDW(nil, fam, sz)
	return s.SetColWidthPt(col, xlsxColWidthCharsToPt(chars, mdw))
}

// Range 按0基起止行列坐标批量读取矩形区域内的Go原生值二维切片
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号
// 返回: [][]any 二维Go原生值切片, error 空工作表或坐标越界错误
func (s *Sheet) Range(startRow, startCol, endRow, endCol int) ([][]any, error) {
	if s == nil {
		return nil, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startRow > xlsxMaxRowIdx || endRow < 0 || endRow > xlsxMaxRowIdx || startCol < 0 || startCol > xlsxMaxColIdx || endCol < 0 || endCol > xlsxMaxColIdx {
		return nil, fmt.Errorf("%w: range (%d,%d)-(%d,%d)", ErrOutOfRange, startRow, startCol, endRow, endCol)
	}
	r0, c0, r1, c1 := startRow, startCol, endRow, endCol
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	date1904 := s.isDate1904()
	nRows := r1 - r0 + 1
	nCols := c1 - c0 + 1
	out := make([][]any, nRows)
	for dr := 0; dr < nRows; dr++ {
		rowVals := make([]any, nCols)
		for dc := 0; dc < nCols; dc++ {
			cell := s.Cell(r0+dr, c0+dc)
			switch cell.Type {
			case CellEmpty:
				rowVals[dc] = nil
			case CellBool:
				rowVals[dc] = cell.Raw == "1" || strings.EqualFold(cell.Raw, "true") || strings.EqualFold(cell.Text, "TRUE")
			case CellNumber:
				if f, perr := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); perr == nil {
					rowVals[dc] = f
				} else {
					rowVals[dc] = cell.Text
				}
			case CellDate:
				if f, perr := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); perr == nil {
					rowVals[dc] = xlsxSerialToTime(f, date1904)
				} else {
					rowVals[dc] = cell.Text
				}
			case CellString:
				if cell.Raw != "" {
					rowVals[dc] = cell.Raw
				} else {
					rowVals[dc] = cell.Text
				}
			case CellError:
				if cell.Text != "" {
					rowVals[dc] = cell.Text
				} else {
					rowVals[dc] = cell.Raw
				}
			default:
				rowVals[dc] = cell.Text
			}
		}
		out[dr] = rowVals
	}
	return out, nil
}

// RangeByRef 批量读取指定起止单元格引用矩形内的Go原生值二维切片
// 入参: startRef 起始单元格A1引用, endRef 结束单元格A1引用
// 返回: [][]any 二维Go原生值切片, error 空工作表或引用非法错误
func (s *Sheet) RangeByRef(startRef, endRef string) ([][]any, error) {
	if s == nil {
		return nil, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r0, c0, err := CellNameToCoordinates(startRef)
	if err != nil {
		return nil, err
	}
	r1, c1, err := CellNameToCoordinates(endRef)
	if err != nil {
		return nil, err
	}
	return s.Range(r0, c0, r1, c1)
}

// SetRange 从指定0基起始行列坐标开始批量写入二维Go原生值数据
// 入参: startRow 起始零基行号, startCol 起始零基列号, rows 待写入的二维Go原生值切片
// 返回: error 空工作表或写入越界错误
func (s *Sheet) SetRange(startRow, startCol int, rows [][]any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startRow > xlsxMaxRowIdx || startCol < 0 || startCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: start coords (%d,%d)", ErrOutOfRange, startRow, startCol)
	}
	if len(rows) == 0 {
		return nil
	}
	if startRow+len(rows)-1 > xlsxMaxRowIdx {
		return fmt.Errorf("%w: target row %d", ErrOutOfRange, startRow+len(rows)-1)
	}
	for dr, rowVals := range rows {
		if len(rowVals) > 0 && startCol+len(rowVals)-1 > xlsxMaxColIdx {
			return fmt.Errorf("%w: target col %d", ErrOutOfRange, startCol+len(rowVals)-1)
		}
		for dc, v := range rowVals {
			s.SetCellValue(startRow+dr, startCol+dc, v)
		}
	}
	return nil
}

// SetRangeByRef 从指定起始单元格引用开始批量写入二维Go原生值数据
// 入参: startRef 左上角起始单元格A1引用, rows 待写入的二维Go原生值切片
// 返回: error 空工作表、引用非法或写入越界错误
func (s *Sheet) SetRangeByRef(startRef string, rows [][]any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r0, c0, err := CellNameToCoordinates(startRef)
	if err != nil {
		return err
	}
	return s.SetRange(r0, c0, rows)
}

// ClearCellValue 清空指定零基行列单元格的值、公式、富文本、内嵌图片与复选框，保留样式与超链接
// 入参: row 零基行号, col 零基列号
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) ClearCellValue(row, col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx || col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if s.Rows == nil {
		return nil
	}
	cols, ok := s.Rows[row]
	if !ok {
		return nil
	}
	existing, ok := cols[col]
	if !ok {
		return nil
	}
	if existing.Style == nil && existing.LinkURI == "" && existing.LinkLocation == "" && existing.LinkTooltip == "" {
		delete(cols, col)
		if len(cols) == 0 {
			delete(s.Rows, row)
		}
		return nil
	}
	cols[col] = Cell{
		Type:             CellEmpty,
		FormulaSharedIdx: -1,
		Style:            existing.Style,
		LinkURI:          existing.LinkURI,
		LinkLocation:     existing.LinkLocation,
		LinkTooltip:      existing.LinkTooltip,
	}
	return nil
}

// ClearCellValueByRef 清空指定引用单元格的值、公式、富文本、内嵌图片与复选框，保留样式与超链接
// 入参: ref A1格式单元格坐标引用
// 返回: error 空工作表或引用格式非法错误
func (s *Sheet) ClearCellValueByRef(ref string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return err
	}
	return s.ClearCellValue(r, c)
}

// ClearCellStyle 清空指定零基行列单元格的样式与条件色并刷新显示文本，保留单元格值、公式与超链接
// 入参: row 零基行号, col 零基列号
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) ClearCellStyle(row, col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx || col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if s.Rows == nil {
		return nil
	}
	cols, ok := s.Rows[row]
	if !ok {
		return nil
	}
	cell, ok := cols[col]
	if !ok {
		return nil
	}
	cell.Style = nil
	cell.NumColor = nil
	if (cell.Type == CellNumber || cell.Type == CellDate) && cell.Raw != "" {
		if fv, perr := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); perr == nil {
			cell.Type = CellNumber
			res := xlsxFormatNumberFull(fv, 0, "", s.isDate1904(), nil)
			cell.Text = res.text
		}
	} else if cell.Type == CellString && len(cell.RichText) == 0 && cell.Raw != "" {
		cell.Text = cell.Raw
	}
	cols[col] = cell
	return nil
}

// ClearCellStyleByRef 清空指定引用单元格的样式与条件色并刷新显示文本，保留单元格值、公式与超链接
// 入参: ref A1格式单元格坐标引用
// 返回: error 空工作表或引用格式非法错误
func (s *Sheet) ClearCellStyleByRef(ref string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return err
	}
	return s.ClearCellStyle(r, c)
}

// GroupRows 将指定零基行区间设为大纲分组（层级递增封顶7级），collapsed为true时折叠隐藏
// 入参: startRow 起始零基行号, endRow 结束零基行号, collapsed 是否折叠隐藏该组
// 返回: error 空工作表或行号越界错误
func (s *Sheet) GroupRows(startRow, endRow int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || endRow < 0 || startRow > xlsxMaxRowIdx || endRow > xlsxMaxRowIdx {
		return fmt.Errorf("%w: row range [%d, %d]", ErrOutOfRange, startRow, endRow)
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if s.RowOutlineLevels == nil {
		s.RowOutlineLevels = make(map[int]int)
	}
	if collapsed && s.HiddenRows == nil {
		s.HiddenRows = make(map[int]bool)
	}
	for r := startRow; r <= endRow; r++ {
		lvl := s.RowOutlineLevels[r] + 1
		if lvl > 7 {
			lvl = 7
		}
		s.RowOutlineLevels[r] = lvl
		if collapsed {
			s.HiddenRows[r] = true
		}
	}
	if endRow > s.MaxRow {
		s.MaxRow = endRow
	}
	return nil
}

// GroupCols 将指定零基列区间设为大纲分组（层级递增封顶7级），collapsed为true时折叠隐藏
// 入参: startCol 起始零基列号, endCol 结束零基列号, collapsed 是否折叠隐藏该组
// 返回: error 空工作表或列号越界错误
func (s *Sheet) GroupCols(startCol, endCol int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startCol < 0 || endCol < 0 || startCol > xlsxMaxColIdx || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: col range [%d, %d]", ErrOutOfRange, startCol, endCol)
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	if s.ColOutlineLevels == nil {
		s.ColOutlineLevels = make(map[int]int)
	}
	if collapsed && s.HiddenCols == nil {
		s.HiddenCols = make(map[int]bool)
	}
	for c := startCol; c <= endCol; c++ {
		lvl := s.ColOutlineLevels[c] + 1
		if lvl > 7 {
			lvl = 7
		}
		s.ColOutlineLevels[c] = lvl
		if collapsed {
			s.HiddenCols[c] = true
		}
	}
	if endCol > s.MaxCol {
		s.MaxCol = endCol
	}
	return nil
}

// AutoFitColWidth 基于真实字体度量、富文本与数字格式显示文本自动计算并设置指定零基列的最佳列宽
// 入参: col 零基列号
// 返回: error 空工作表或列号越界错误
func (s *Sheet) AutoFitColWidth(col int) error {
	_, err := s.AutoFitColWidthWithOptions(col, SheetAutoFitOptions{})
	return err
}

// AutoFitColWidthWithOptions 按指定宽度上下限、留白与合并单元格参与开关使用真实字体度量计算并设置列宽
// 入参: col 零基列号, opts 自动列宽配置选项
// 返回: float64 实际设置后的列宽磅值, error 空工作表或列号越界错误
func (s *Sheet) AutoFitColWidthWithOptions(col int, opts SheetAutoFitOptions) (float64, error) {
	if s == nil {
		return 0, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || col > xlsxMaxColIdx {
		return 0, fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	ctx := xlsxNewAutoFitCtx(s, opts)
	var colMerges []CellRange
	for _, m := range s.Merges {
		if m.EndCol > m.StartCol && col >= m.StartCol && col <= m.EndCol {
			colMerges = append(colMerges, m)
		}
	}
	maxW := 0.0
	for r, cols := range s.Rows {
		cell, ok := cols[col]
		if !ok {
			continue
		}
		inMultiMerge := false
		for _, m := range colMerges {
			if r >= m.StartRow && r <= m.EndRow {
				inMultiMerge = true
				break
			}
		}
		if inMultiMerge {
			continue
		}
		if w := xlsxAutoFitMeasureCell(s, &ctx, r, col, cell); w > maxW {
			maxW = w
		}
	}
	if opts.IncludeMerged {
		for _, m := range colMerges {
			master := s.Cell(m.StartRow, m.StartCol)
			if w := xlsxAutoFitMeasureCell(s, &ctx, m.StartRow, m.StartCol, master); w > 0 {
				share := w / float64(m.EndCol-m.StartCol+1)
				if share > maxW {
					maxW = share
				}
			}
		}
	}
	return xlsxAutoFitFinalizeColWidth(s, &ctx, col, maxW), nil
}

// AutoFitAllCols 单遍遍历工作表全部有效数据与合并列批量执行自动列宽计算与设置
// 入参: opts 可选自动列宽配置选项
// 返回: error 空工作表错误
func (s *Sheet) AutoFitAllCols(opts ...SheetAutoFitOptions) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	var opt SheetAutoFitOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	ctx := xlsxNewAutoFitCtx(s, opt)
	colMaxW := make(map[int]float64)
	var multiMerges []CellRange
	var rowMulti map[int][]CellRange
	for _, m := range s.Merges {
		if opt.IncludeMerged {
			for c := max(0, m.StartCol); c <= m.EndCol && c <= xlsxMaxColIdx; c++ {
				if _, exists := colMaxW[c]; !exists {
					colMaxW[c] = 0
				}
			}
		}
		if m.EndCol <= m.StartCol {
			continue
		}
		multiMerges = append(multiMerges, m)
		if rowMulti == nil {
			rowMulti = make(map[int][]CellRange)
		}
		if m.EndRow-m.StartRow+1 <= len(s.Rows) {
			for r := m.StartRow; r <= m.EndRow; r++ {
				if _, ok := s.Rows[r]; ok {
					rowMulti[r] = append(rowMulti[r], m)
				}
			}
		} else {
			for r := range s.Rows {
				if r >= m.StartRow && r <= m.EndRow {
					rowMulti[r] = append(rowMulti[r], m)
				}
			}
		}
	}
	for r, cols := range s.Rows {
		rm := rowMulti[r]
		for c, cell := range cols {
			if c < 0 || c > xlsxMaxColIdx {
				continue
			}
			curMax, exists := colMaxW[c]
			if !exists {
				colMaxW[c] = 0
			}
			inMultiMerge := false
			for _, m := range rm {
				if c >= m.StartCol && c <= m.EndCol {
					inMultiMerge = true
					break
				}
			}
			if inMultiMerge {
				continue
			}
			if w := xlsxAutoFitMeasureCell(s, &ctx, r, c, cell); w > curMax {
				colMaxW[c] = w
			}
		}
	}
	if opt.IncludeMerged {
		for _, m := range multiMerges {
			master := s.Cell(m.StartRow, m.StartCol)
			if w := xlsxAutoFitMeasureCell(s, &ctx, m.StartRow, m.StartCol, master); w > 0 {
				share := w / float64(m.EndCol-m.StartCol+1)
				for c := max(0, m.StartCol); c <= m.EndCol && c <= xlsxMaxColIdx; c++ {
					if share > colMaxW[c] {
						colMaxW[c] = share
					}
				}
			}
		}
	}
	for c, maxW := range colMaxW {
		xlsxAutoFitFinalizeColWidth(s, &ctx, c, maxW)
	}
	return nil
}

// AutoFitRowHeight 基于字号、富文本、合并跨度、跨列居中、缩进、自动折行与文本旋转自动估算并设置指定零基行的最佳行高
// 入参: row 零基行号
// 返回: error 空工作表或行号越界错误
func (s *Sheet) AutoFitRowHeight(row int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx {
		return fmt.Errorf("%w: row %d", ErrOutOfRange, row)
	}
	defH := s.DefaultRowHeight
	if defH <= 0 {
		defH = xlsxDefaultRowHeightPt
	}
	defW := s.DefaultColWidth
	if defW <= 0 {
		defW = xlsxDefaultColWidthPt
	}
	colWidthAt := func(c int) float64 {
		if s.HiddenCols[c] {
			return 0
		}
		if w, hasW := s.ColWidths[c]; hasW && w > 0 {
			return w
		}
		return defW
	}
	colStyleAt := func(c int) *CellStyle {
		if cs := s.ColStyles[c]; cs != nil {
			return cs
		}
		for _, sr := range s.colStyleRanges {
			if c >= sr.minCol && c <= sr.maxCol && sr.style != nil {
				return sr.style
			}
		}
		return nil
	}
	bestH := defH
	if cols, ok := s.Rows[row]; ok {
		for c, cell := range cols {
			skip := false
			spanEndCol := c
			for _, m := range s.Merges {
				if row >= m.StartRow && row <= m.EndRow && c >= m.StartCol && c <= m.EndCol {
					if m.EndRow > m.StartRow || c != m.StartCol {
						skip = true
					} else {
						spanEndCol = m.EndCol
					}
					break
				}
			}
			if skip {
				continue
			}
			txt := cell.Text
			if txt == "" && cell.Type == CellString {
				txt = cell.Raw
			}
			if txt == "" && len(cell.RichText) == 0 {
				continue
			}
			st := cell.Style
			if st == nil {
				st = s.RowStyles[row]
			}
			if st == nil {
				st = colStyleAt(c)
			}
			fs := xlsxDefaultFontSizePt
			if s.normalFontSize > 0 {
				fs = s.normalFontSize
			}
			bold := false
			wrap := false
			rot := 0
			indent := 0
			hAlign := ""
			if st != nil {
				if st.FontSize > 0 {
					fs = st.FontSize
				}
				bold = st.Bold
				wrap = st.WrapText
				rot = st.TextRotation
				indent = st.Indent
				hAlign = strings.ToLower(strings.TrimSpace(st.HAlign))
				if hAlign == "justify" || hAlign == "distributed" {
					wrap = true
				}
			}
			if spanEndCol == c && hAlign == "centercontinuous" {
				for nc := c + 1; nc <= s.MaxCol; nc++ {
					ncell := cols[nc]
					if ncell.Type != CellEmpty || ncell.Formula != "" || len(ncell.RichText) > 0 {
						break
					}
					nst := ncell.Style
					if nst == nil {
						nst = s.RowStyles[row]
					}
					if nst == nil {
						nst = colStyleAt(nc)
					}
					if nst == nil || !strings.EqualFold(strings.TrimSpace(nst.HAlign), "centerContinuous") {
						break
					}
					spanEndCol = nc
				}
			}
			colW := 0.0
			for sc := c; sc <= spanEndCol; sc++ {
				colW += colWidthAt(sc)
			}
			if colW <= 0 {
				colW = defW
			}
			indentPt := 0.0
			if indent > 0 && hAlign != "center" && hAlign != "centercontinuous" {
				indentPt = float64(indent) * fs * 0.9
				if hAlign == "distributed" {
					indentPt *= 2.0
				}
			}
			availW := math.Max(12.0, colW-6.0-indentPt)
			maxFS := fs
			totalLines := 0
			maxLineW := 0.0
			if len(cell.RichText) > 0 {
				var curLine strings.Builder
				curLineW := 0.0
				lineMaxFS := fs
				flushRichLine := func() {
					if curLineW > maxLineW {
						maxLineW = curLineW
					}
					if lineMaxFS > maxFS {
						maxFS = lineMaxFS
					}
					if wrap && curLineW > availW {
						totalLines += xlsxCountWrappedLinesEst(curLine.String(), lineMaxFS, bold, availW)
					} else {
						totalLines++
					}
					curLine.Reset()
					curLineW = 0
					lineMaxFS = fs
				}
				for _, run := range cell.RichText {
					rFS := fs
					if run.FontSize > 0 {
						rFS = run.FontSize
					}
					rBold := bold || run.Bold
					segs := strings.Split(strings.ReplaceAll(run.Text, "\r\n", "\n"), "\n")
					for si, seg := range segs {
						if si > 0 {
							flushRichLine()
						}
						if seg != "" {
							curLine.WriteString(seg)
							curLineW += xlsxEstimateTextLineWidthPt(seg, rFS, rBold)
							if rFS > lineMaxFS {
								lineMaxFS = rFS
							}
						}
					}
				}
				flushRichLine()
			} else {
				lines := strings.Split(strings.ReplaceAll(txt, "\r\n", "\n"), "\n")
				for _, ln := range lines {
					lw := xlsxEstimateTextLineWidthPt(ln, fs, bold)
					if lw > maxLineW {
						maxLineW = lw
					}
					if wrap && lw > availW {
						totalLines += xlsxCountWrappedLinesEst(ln, fs, bold, availW)
					} else {
						totalLines++
					}
				}
			}
			if totalLines < 1 {
				totalLines = 1
			}
			lineH := maxFS * 1.35
			cellH := float64(totalLines)*lineH + 4.0
			if rot == 90 || rot == 180 {
				cellH = maxLineW + 8.0
			} else if rot == 255 {
				maxColRunes := 1
				for _, seg := range strings.Split(strings.ReplaceAll(txt, "\r\n", "\n"), "\n") {
					if n := len([]rune(seg)); n > maxColRunes {
						maxColRunes = n
					}
				}
				cellH = float64(maxColRunes)*lineH + 4.0
			} else if rot > 0 && rot < 90 {
				rad := float64(rot) * math.Pi / 180.0
				cellH = maxLineW*math.Sin(rad) + lineH*math.Cos(rad) + 4.0
			} else if rot > 90 && rot < 180 {
				rad := float64(rot-90) * math.Pi / 180.0
				cellH = maxLineW*math.Sin(rad) + lineH*math.Cos(rad) + 4.0
			}
			if cellH > bestH {
				bestH = cellH
			}
		}
	}
	if bestH > 409 {
		bestH = 409
	}
	s.SetRowHeight(row, math.Round(bestH*10)/10)
	return nil
}

// ClearCell 清除指定零基行列单元格的内容与样式并在行变空时回收行映射
// 入参: row 零基行号, col 零基列号
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) ClearCell(row, col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx || col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if s.Rows == nil {
		return nil
	}
	cols, ok := s.Rows[row]
	if !ok {
		return nil
	}
	delete(cols, col)
	if len(cols) == 0 {
		delete(s.Rows, row)
	}
	return nil
}

// ClearCellByRef 清除指定引用单元格的内容与样式并在行变空时回收行映射
// 入参: ref A1格式单元格坐标引用
// 返回: error 空工作表或引用格式非法错误
func (s *Sheet) ClearCellByRef(ref string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return err
	}
	return s.ClearCell(r, c)
}

// UnmergeCells 取消与指定零基起止行列矩形完全匹配或相交的合并单元格（越界返回ErrOutOfRange）
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) UnmergeCells(startRow, startCol, endRow, endCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 || startRow > xlsxMaxRowIdx || endRow > xlsxMaxRowIdx || startCol > xlsxMaxColIdx || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: unmerge range (%d,%d)-(%d,%d)", ErrOutOfRange, startRow, startCol, endRow, endCol)
	}
	if len(s.Merges) == 0 {
		return nil
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	kept := s.Merges[:0]
	for _, m := range s.Merges {
		overlaps := m.StartRow <= endRow && m.EndRow >= startRow && m.StartCol <= endCol && m.EndCol >= startCol
		if !overlaps {
			kept = append(kept, m)
		}
	}
	s.Merges = kept
	return nil
}

// Comment 查找指定零基行列单元格的批注并返回深拷贝指针
// 入参: row 零基行号, col 零基列号
// 返回: *SheetComment 批注深拷贝指针, bool 是否存在批注
func (s *Sheet) Comment(row, col int) (*SheetComment, bool) {
	if s == nil {
		return nil, false
	}
	for i := range s.Comments {
		if s.Comments[i].Row == row && s.Comments[i].Col == col {
			cp := s.Comments[i]
			cp.RichText = xlsxCloneRichRuns(cp.RichText)
			return &cp, true
		}
	}
	return nil, false
}

// SetComment 设置单元格批注：传统批注同格已存在时原地覆写，现代线程批注同格同非空ID原地更新否则追加
// 入参: c 单元格批注定义
func (s *Sheet) SetComment(c SheetComment) {
	if s == nil || c.Row < 0 || c.Col < 0 {
		return
	}
	c.RichText = xlsxCloneRichRuns(c.RichText)
	for i := range s.Comments {
		if s.Comments[i].Row != c.Row || s.Comments[i].Col != c.Col {
			continue
		}
		if c.Threaded {
			if s.Comments[i].Threaded && c.ID != "" && s.Comments[i].ID == c.ID {
				s.Comments[i] = c
				return
			}
		} else if !s.Comments[i].Threaded {
			s.Comments[i] = c
			return
		}
	}
	s.Comments = append(s.Comments, c)
}

// DeleteComment 删除指定零基行列单元格的批注并返回是否命中删除
// 入参: row 零基行号, col 零基列号
// 返回: bool 是否命中并删除批注
func (s *Sheet) DeleteComment(row, col int) bool {
	if s == nil {
		return false
	}
	removed := false
	kept := s.Comments[:0]
	for _, cm := range s.Comments {
		if cm.Row == row && cm.Col == col {
			removed = true
			continue
		}
		kept = append(kept, cm)
	}
	s.Comments = kept
	return removed
}

// DeleteHyperlink 清除指定零基行列单元格的外部URI与内部跳转超链接
// 入参: row 零基行号, col 零基列号
func (s *Sheet) DeleteHyperlink(row, col int) {
	if s == nil || s.Rows == nil {
		return
	}
	cols, ok := s.Rows[row]
	if !ok {
		return
	}
	cell, ok := cols[col]
	if !ok {
		return
	}
	cell.LinkURI = ""
	cell.LinkLocation = ""
	cell.LinkTooltip = ""
	cols[col] = cell
}

// SetAutoFilter 设置工作表自动筛选区域，Ref为空时移除自动筛选
// 入参: af 自动筛选区域配置
func (s *Sheet) SetAutoFilter(af SheetAutoFilter) {
	if s == nil {
		return
	}
	if strings.TrimSpace(af.Ref) == "" {
		s.AutoFilter = nil
		return
	}
	cp := af
	s.AutoFilter = &cp
}

// SetSplitPane 设置工作表拆分窗格配置
// 入参: pane 拆分窗格配置
func (s *Sheet) SetSplitPane(pane SheetPane) {
	if s == nil {
		return
	}
	cp := pane
	if cp.State == "" {
		cp.State = "split"
	}
	s.Pane = &cp
}

// ClearPane 清除工作表的冻结或拆分窗格配置
func (s *Sheet) ClearPane() {
	if s == nil {
		return
	}
	s.Pane = nil
}

// AddDataValidation 向工作表追加单元格数据验证规则并同步补全SqRef与Ranges
// 入参: dv 数据验证规则
func (s *Sheet) AddDataValidation(dv DataValidation) {
	if s == nil {
		return
	}
	cp := xlsxCloneDataValidation(dv)
	if len(cp.Ranges) == 0 && cp.SqRef != "" {
		cp.Ranges = xlsxParseSqRef(cp.SqRef)
	} else if cp.SqRef == "" && len(cp.Ranges) > 0 {
		parts := make([]string, len(cp.Ranges))
		for i, r := range cp.Ranges {
			parts[i] = xlsxFormatRangeRef(r)
		}
		cp.SqRef = strings.Join(parts, " ")
	}
	s.DataValidations = append(s.DataValidations, cp)
}

// SetProtection 设置工作表保护配置（提供明文Password时自动派生SHA-512保护哈希）
// 入参: prot 工作表保护配置
func (s *Sheet) SetProtection(prot SheetProtection) {
	if s == nil {
		return
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	s.Protection = &cp
}

// AddChart 向工作表追加锚定原生DrawingML图表并同步更新工作表最大边界
// 入参: sc 锚定图表定义
func (s *Sheet) AddChart(sc SheetChart) {
	if s == nil || sc.Chart == nil {
		return
	}
	cp := xlsxCloneSheetChart(sc)
	s.Charts = append(s.Charts, cp)
	if !cp.Absolute {
		if cp.FromRow > s.MaxRow {
			s.MaxRow = cp.FromRow
		}
		if cp.FromCol > s.MaxCol {
			s.MaxCol = cp.FromCol
		}
		if !cp.OneCell {
			if cp.ToRow > s.MaxRow {
				s.MaxRow = cp.ToRow
			}
			if cp.ToCol > s.MaxCol {
				s.MaxCol = cp.ToCol
			}
		}
	}
}

// AddSparklineGroup 向工作表追加一组折线、柱形或盈亏迷你图配置
// 入参: sg 迷你图分组配置
func (s *Sheet) AddSparklineGroup(sg SparklineGroup) {
	if s == nil || len(sg.Sparklines) == 0 {
		return
	}
	s.SparklineGroups = append(s.SparklineGroups, xlsxCloneSparklineGroup(sg))
}

// DeleteImage 按零基索引删除工作表中的锚定图片并同步清理已加载绘图缓存
// 入参: index 锚定图片零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteImage(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.Images) {
		return fmt.Errorf("%w: image index %d", ErrOutOfRange, index)
	}
	s.Images = append(s.Images[:index], s.Images[index+1:]...)
	if index < s.loadedImgCount {
		seen := 0
		for i := range s.drawings {
			if s.drawings[i].kind == xlsxDrawPic {
				if seen == index {
					s.drawings = append(s.drawings[:i], s.drawings[i+1:]...)
					break
				}
				seen++
			}
		}
		s.loadedImgCount--
	}
	return nil
}

// DeleteChart 按零基索引删除工作表中的锚定图表并同步清理已加载绘图缓存
// 入参: index 锚定图表零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteChart(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.Charts) {
		return fmt.Errorf("%w: chart index %d", ErrOutOfRange, index)
	}
	s.Charts = append(s.Charts[:index], s.Charts[index+1:]...)
	if index < s.loadedChartCount {
		seen := 0
		for i := range s.drawings {
			if s.drawings[i].kind == xlsxDrawChart {
				if seen == index {
					s.drawings = append(s.drawings[:i], s.drawings[i+1:]...)
					break
				}
				seen++
			}
		}
		s.loadedChartCount--
	}
	return nil
}

// DeleteTable 按超级表名称删除工作表中的ListObject定义
// 入参: name 超级表名称
// 返回: error 空工作表或未找到错误
func (s *Sheet) DeleteTable(name string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	idx := -1
	for i := range s.Tables {
		if s.Tables[i].Name == name {
			idx = i
			break
		}
	}
	if idx < 0 {
		for i := range s.Tables {
			if strings.EqualFold(s.Tables[i].Name, name) {
				idx = i
				break
			}
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, name)
	}
	s.Tables = append(s.Tables[:idx], s.Tables[idx+1:]...)
	return nil
}

// DeleteDataValidation 按零基索引删除工作表中的数据验证规则
// 入参: index 数据验证规则零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteDataValidation(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.DataValidations) {
		return fmt.Errorf("%w: data validation index %d", ErrOutOfRange, index)
	}
	s.DataValidations = append(s.DataValidations[:index], s.DataValidations[index+1:]...)
	return nil
}

// DeleteConditionalFormat 按零基索引删除工作表中的条件格式规则组
// 入参: index 条件格式规则组零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteConditionalFormat(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.ConditionalFormats) {
		return fmt.Errorf("%w: conditional format index %d", ErrOutOfRange, index)
	}
	s.ConditionalFormats = append(s.ConditionalFormats[:index], s.ConditionalFormats[index+1:]...)
	return nil
}

// shiftAxisMetadata 统一执行行或列插入与删除的单元格、尺寸、样式、合并、批注、公式、验证、表格、迷你图与绘图锚点联动平移
// 入参: isRow 是否沿行轴平移, at 变更起始零基位置, delta 偏移行数或列数（正增负删）
func (s *Sheet) shiftAxisMetadata(isRow bool, at, delta int) {
	if s == nil || at < 0 || delta == 0 {
		return
	}
	delEnd := at - delta - 1
	shiftKey := func(k int) (int, bool) {
		if delta > 0 {
			if k >= at {
				return k + delta, true
			}
			return k, true
		}
		if k >= at && k <= delEnd {
			return 0, false
		}
		if k > delEnd {
			return k + delta, true
		}
		return k, true
	}
	shiftCellFormulaMeta := func(cell *Cell) {
		if cell.Formula != "" {
			cell.Formula = xlsxAdjustFormulaForInsertDelete(cell.Formula, isRow, at, delta)
			if strings.EqualFold(cell.FormulaType, "shared") {
				cell.FormulaType = ""
				cell.FormulaRef = ""
				cell.FormulaSharedIdx = -1
			}
		}
		if cell.FormulaRef != "" {
			if m, ok := xlsxParseRangeRef(cell.FormulaRef); ok {
				if adj, valid := xlsxAdjustCellRange(m, isRow, at, delta); valid {
					cell.FormulaRef = xlsxFormatRangeRef(adj)
				} else {
					cell.FormulaRef = ""
				}
			}
		}
		if cell.SpillRef != "" {
			if m, ok := xlsxParseRangeRef(cell.SpillRef); ok {
				if adj, valid := xlsxAdjustCellRange(m, isRow, at, delta); valid {
					cell.SpillRef = xlsxFormatRangeRef(adj)
				} else {
					cell.SpillRef = ""
				}
			}
		}
	}
	if isRow {
		if len(s.Rows) > 0 {
			nextRows := make(map[int]map[int]Cell, len(s.Rows))
			for r, cols := range s.Rows {
				nr, ok := shiftKey(r)
				if !ok {
					continue
				}
				newCols := make(map[int]Cell, len(cols))
				for c, cell := range cols {
					shiftCellFormulaMeta(&cell)
					newCols[c] = cell
				}
				nextRows[nr] = newCols
			}
			s.Rows = nextRows
		}
		if len(s.RowHeights) > 0 {
			nm := make(map[int]float64, len(s.RowHeights))
			for r, v := range s.RowHeights {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.RowHeights = nm
		}
		if len(s.HiddenRows) > 0 {
			nm := make(map[int]bool, len(s.HiddenRows))
			for r, v := range s.HiddenRows {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.HiddenRows = nm
		}
		if len(s.CustomRowHeights) > 0 {
			nm := make(map[int]bool, len(s.CustomRowHeights))
			for r, v := range s.CustomRowHeights {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.CustomRowHeights = nm
		}
		if len(s.RowStyles) > 0 {
			nm := make(map[int]*CellStyle, len(s.RowStyles))
			for r, v := range s.RowStyles {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.RowStyles = nm
		}
		if len(s.RowOutlineLevels) > 0 {
			nm := make(map[int]int, len(s.RowOutlineLevels))
			for r, v := range s.RowOutlineLevels {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.RowOutlineLevels = nm
		}
		if len(s.explicitRowHidden) > 0 {
			nm := make(map[int]bool, len(s.explicitRowHidden))
			for r, v := range s.explicitRowHidden {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.explicitRowHidden = nm
		}
		if len(s.RowBreaks) > 0 {
			kept := s.RowBreaks[:0]
			for _, b := range s.RowBreaks {
				if b.ID <= 0 {
					continue
				}
				if nid0, ok := shiftKey(b.ID - 1); ok && nid0 >= 0 {
					b.ID = nid0 + 1
					kept = append(kept, b)
				}
			}
			s.RowBreaks = kept
		}
		if rStart, rEnd, ok := xlsxParseRepeatRows(s.PageSetup.RepeatRows); ok {
			if r0, r1, valid := xlsxAdjustAxisRangeForInsertDelete(rStart, rEnd, at, delta, xlsxMaxRowIdx); valid {
				s.PageSetup.RepeatRows = xlsxFormatRepeatRows(r0, r1)
			} else {
				s.PageSetup.RepeatRows = ""
			}
		}
	} else {
		for r, cols := range s.Rows {
			newCols := make(map[int]Cell, len(cols))
			for c, cell := range cols {
				nc, ok := shiftKey(c)
				if !ok {
					continue
				}
				shiftCellFormulaMeta(&cell)
				newCols[nc] = cell
			}
			if len(newCols) == 0 {
				delete(s.Rows, r)
			} else {
				s.Rows[r] = newCols
			}
		}
		if len(s.ColWidths) > 0 {
			nm := make(map[int]float64, len(s.ColWidths))
			for c, v := range s.ColWidths {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.ColWidths = nm
		}
		if len(s.HiddenCols) > 0 {
			nm := make(map[int]bool, len(s.HiddenCols))
			for c, v := range s.HiddenCols {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.HiddenCols = nm
		}
		if len(s.ColStyles) > 0 {
			nm := make(map[int]*CellStyle, len(s.ColStyles))
			for c, v := range s.ColStyles {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.ColStyles = nm
		}
		if len(s.ColOutlineLevels) > 0 {
			nm := make(map[int]int, len(s.ColOutlineLevels))
			for c, v := range s.ColOutlineLevels {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.ColOutlineLevels = nm
		}
		if len(s.ColBreaks) > 0 {
			kept := s.ColBreaks[:0]
			for _, b := range s.ColBreaks {
				if b.ID <= 0 {
					continue
				}
				if nid0, ok := shiftKey(b.ID - 1); ok && nid0 >= 0 {
					b.ID = nid0 + 1
					kept = append(kept, b)
				}
			}
			s.ColBreaks = kept
		}
		if cStart, cEnd, ok := xlsxParseRepeatCols(s.PageSetup.RepeatCols); ok {
			if c0, c1, valid := xlsxAdjustAxisRangeForInsertDelete(cStart, cEnd, at, delta, xlsxMaxColIdx); valid {
				s.PageSetup.RepeatCols = xlsxFormatRepeatCols(c0, c1)
			} else {
				s.PageSetup.RepeatCols = ""
			}
		}
	}
	if len(s.Merges) > 0 {
		kept := s.Merges[:0]
		for _, m := range s.Merges {
			if adj, ok := xlsxAdjustCellRange(m, isRow, at, delta); ok && (adj.EndRow > adj.StartRow || adj.EndCol > adj.StartCol) {
				kept = append(kept, adj)
			}
		}
		s.Merges = kept
	}
	if len(s.Comments) > 0 {
		kept := s.Comments[:0]
		for _, cm := range s.Comments {
			if isRow {
				if nr, ok := shiftKey(cm.Row); ok {
					cm.Row = nr
					kept = append(kept, cm)
				}
			} else {
				if nc, ok := shiftKey(cm.Col); ok {
					cm.Col = nc
					kept = append(kept, cm)
				}
			}
		}
		s.Comments = kept
	}
	if len(s.ConditionalFormats) > 0 {
		kept := s.ConditionalFormats[:0]
		for _, cf := range s.ConditionalFormats {
			sq, rngs, ok := xlsxAdjustSqRef(cf.SqRef, cf.Ranges, isRow, at, delta)
			if !ok {
				continue
			}
			cf.SqRef = sq
			cf.Ranges = rngs
			for ri := range cf.Rules {
				for fi := range cf.Rules[ri].Formulas {
					cf.Rules[ri].Formulas[fi] = xlsxAdjustFormulaForInsertDelete(cf.Rules[ri].Formulas[fi], isRow, at, delta)
				}
			}
			kept = append(kept, cf)
		}
		s.ConditionalFormats = kept
	}
	if len(s.DataValidations) > 0 {
		kept := s.DataValidations[:0]
		for _, dv := range s.DataValidations {
			sq, rngs, ok := xlsxAdjustSqRef(dv.SqRef, dv.Ranges, isRow, at, delta)
			if !ok {
				continue
			}
			dv.SqRef = sq
			dv.Ranges = rngs
			if dv.Formula1 != "" {
				dv.Formula1 = xlsxAdjustFormulaForInsertDelete(dv.Formula1, isRow, at, delta)
			}
			if dv.Formula2 != "" {
				dv.Formula2 = xlsxAdjustFormulaForInsertDelete(dv.Formula2, isRow, at, delta)
			}
			kept = append(kept, dv)
		}
		s.DataValidations = kept
	}
	if len(s.Tables) > 0 {
		kept := s.Tables[:0]
		for _, tbl := range s.Tables {
			if adj, ok := xlsxAdjustCellRange(tbl.Ref, isRow, at, delta); ok {
				tbl.Ref = adj
				kept = append(kept, tbl)
			}
		}
		s.Tables = kept
	}
	if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
		if m, ok := xlsxParseRangeRef(s.AutoFilter.Ref); ok {
			if adj, valid := xlsxAdjustCellRange(m, isRow, at, delta); valid {
				s.AutoFilter.Ref = xlsxFormatRangeRef(adj)
			} else {
				s.AutoFilter = nil
			}
		}
	}
	if len(s.PageSetup.PrintAreas) > 0 {
		kept := s.PageSetup.PrintAreas[:0]
		for _, pa := range s.PageSetup.PrintAreas {
			if adj, ok := xlsxAdjustCellRange(pa, isRow, at, delta); ok {
				kept = append(kept, adj)
			}
		}
		s.PageSetup.PrintAreas = kept
	}
	for i := range s.Images {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.Images[i].FromCol, &s.Images[i].FromRow, &s.Images[i].ToCol, &s.Images[i].ToRow, s.Images[i].OneCell, s.Images[i].Absolute)
	}
	for i := range s.Shapes {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.Shapes[i].FromCol, &s.Shapes[i].FromRow, &s.Shapes[i].ToCol, &s.Shapes[i].ToRow, s.Shapes[i].OneCell, s.Shapes[i].Absolute)
	}
	for i := range s.Charts {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.Charts[i].FromCol, &s.Charts[i].FromRow, &s.Charts[i].ToCol, &s.Charts[i].ToRow, s.Charts[i].OneCell, s.Charts[i].Absolute)
	}
	for i := range s.drawings {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.drawings[i].fromCol, &s.drawings[i].fromRow, &s.drawings[i].toCol, &s.drawings[i].toRow, s.drawings[i].anchorMode == 1, s.drawings[i].anchorMode == 2)
	}
	for gi := range s.SparklineGroups {
		keptSP := s.SparklineGroups[gi].Sparklines[:0]
		for _, sp := range s.SparklineGroups[gi].Sparklines {
			if r, c, ok := xlsxParseCellRef(sp.Location); ok {
				if isRow {
					if nr, ok2 := shiftKey(r); ok2 {
						sp.Location = xlsxFormatCellRef(nr, c)
					} else {
						continue
					}
				} else {
					if nc, ok2 := shiftKey(c); ok2 {
						sp.Location = xlsxFormatCellRef(r, nc)
					} else {
						continue
					}
				}
			}
			if sp.Formula != "" {
				sp.Formula = xlsxAdjustFormulaForInsertDelete(sp.Formula, isRow, at, delta)
			}
			keptSP = append(keptSP, sp)
		}
		s.SparklineGroups[gi].Sparklines = keptSP
	}
	xlsxRecomputeSheetMaxBounds(s)
}

// InsertRows 在零基行row之前插入count行并自动平移单元格、行高、隐藏、合并、批注、公式、验证、表格与绘图锚点（越界返回ErrOutOfRange）
// 入参: row 插入位置零基行号, count 插入行数
// 返回: error 空工作表或行号越界错误
func (s *Sheet) InsertRows(row, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx || count < 0 {
		return fmt.Errorf("%w: row %d count %d", ErrOutOfRange, row, count)
	}
	if count == 0 {
		return nil
	}
	s.shiftAxisMetadata(true, row, count)
	return nil
}

// DeleteRows 从零基行startRow起连续删除count行并同步平移关联数据与元数据
// 入参: startRow 删除起始零基行号, count 删除行数
// 返回: error 空工作表或行号越界错误
func (s *Sheet) DeleteRows(startRow, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startRow > xlsxMaxRowIdx || count < 0 {
		return fmt.Errorf("%w: row %d count %d", ErrOutOfRange, startRow, count)
	}
	if count == 0 {
		return nil
	}
	s.shiftAxisMetadata(true, startRow, -count)
	return nil
}

// InsertCols 在零基列col之前插入count列并自动平移单元格、列宽、隐藏、合并、批注、公式、验证、表格与绘图锚点（越界返回ErrOutOfRange）
// 入参: col 插入位置零基列号, count 插入列数
// 返回: error 空工作表或列号越界错误
func (s *Sheet) InsertCols(col, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || col > xlsxMaxColIdx || count < 0 {
		return fmt.Errorf("%w: col %d count %d", ErrOutOfRange, col, count)
	}
	if count == 0 {
		return nil
	}
	s.shiftAxisMetadata(false, col, count)
	return nil
}

// DeleteCols 从零基列startCol起连续删除count列并同步平移关联数据与元数据
// 入参: startCol 删除起始零基列号, count 删除列数
// 返回: error 空工作表或列号越界错误
func (s *Sheet) DeleteCols(startCol, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startCol < 0 || startCol > xlsxMaxColIdx || count < 0 {
		return fmt.Errorf("%w: col %d count %d", ErrOutOfRange, startCol, count)
	}
	if count == 0 {
		return nil
	}
	s.shiftAxisMetadata(false, startCol, -count)
	return nil
}

// FindText 在当前工作表中按行列升序查找包含指定子串的单元格位置与文本内容
// 入参: query 待搜索子串
// 返回: []CellTextMatch 命中单元格结果切片
func (s *Sheet) FindText(query string) []CellTextMatch {
	if s == nil || query == "" {
		return nil
	}
	var matches []CellTextMatch
	xlsxFindSheetText(s, xlsxResolveSheetIndex(s), query, &matches)
	return matches
}

// ReplaceText 在当前工作表中按映射表批量替换单元格文本（支持富文本跨Run保留样式）并同步清空旧公式与数组标记，返回替换总次数
// 入参: replacements 待替换原文本到目标文本的映射表
// 返回: int 实际替换总次数
func (s *Sheet) ReplaceText(replacements map[string]string) int {
	if s == nil || len(replacements) == 0 || len(s.Rows) == 0 {
		return 0
	}
	keys := make([]string, 0, len(replacements))
	for k := range replacements {
		if k != "" {
			keys = append(keys, k)
		}
	}
	if len(keys) == 0 {
		return 0
	}
	sort.Slice(keys, func(i, j int) bool {
		if len(keys[i]) != len(keys[j]) {
			return len(keys[i]) > len(keys[j])
		}
		return keys[i] < keys[j]
	})
	total := 0
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			cell := cols[c]
			if len(cell.RichText) > 0 {
				runs := cell.RichText
				plain := ""
				cellHits := 0
				for _, oldStr := range keys {
					newRuns, newPlain, n := xlsxReplaceRichRunsLiteral(runs, oldStr, replacements[oldStr])
					if n > 0 {
						runs = newRuns
						plain = newPlain
						cellHits += n
					}
				}
				if cellHits > 0 {
					cols[c] = xlsxApplyReplacedCell(cell, plain, runs)
					total += cellHits
				}
				continue
			}
			txt := xlsxCellSearchText(cell)
			if txt == "" {
				continue
			}
			cellHits := 0
			for _, oldStr := range keys {
				n := strings.Count(txt, oldStr)
				if n > 0 {
					txt = strings.ReplaceAll(txt, oldStr, replacements[oldStr])
					cellHits += n
				}
			}
			if cellHits > 0 {
				cols[c] = xlsxApplyReplacedCell(cell, txt, nil)
				total += cellHits
			}
		}
	}
	return total
}

// ReplaceTextRegexp 使用正则表达式在当前工作表中替换单元格文本（支持富文本跨Run保留样式）并同步清空旧公式与数组标记，返回替换总次数
// 入参: re 编译后的正则表达式, repl 替换模板字符串
// 返回: int 实际替换总次数
func (s *Sheet) ReplaceTextRegexp(re *regexp.Regexp, repl string) int {
	if s == nil || re == nil || len(s.Rows) == 0 {
		return 0
	}
	total := 0
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			cell := cols[c]
			if len(cell.RichText) > 0 {
				newRuns, plain, n := xlsxReplaceRichRunsRegexp(cell.RichText, re, repl)
				if n > 0 {
					cols[c] = xlsxApplyReplacedCell(cell, plain, newRuns)
					total += n
				}
				continue
			}
			txt := xlsxCellSearchText(cell)
			if txt == "" {
				continue
			}
			replaced, n := xlsxReplacePlainRegexp(txt, re, repl)
			if n > 0 {
				cols[c] = xlsxApplyReplacedCell(cell, replaced, nil)
				total += n
			}
		}
	}
	return total
}
