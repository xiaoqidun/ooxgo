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
	"crypto/sha256"
	"encoding/base64"
	"fmt"
	"io"
	"math"
	"path"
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
	xlsxXlwsFunctions = map[string]bool{
		"FILTER": true,
		"PY":     true,
		"SORT":   true,
	}
	xlsxXlfnFunctions = map[string]bool{
		"ACOT":                     true,
		"ACOTH":                    true,
		"AGGREGATE":                true,
		"ANCHORARRAY":              true,
		"ARABIC":                   true,
		"ARRAYTOTEXT":              true,
		"BASE":                     true,
		"BETA.DIST":                true,
		"BETA.INV":                 true,
		"BINOM.DIST":               true,
		"BINOM.DIST.RANGE":         true,
		"BINOM.INV":                true,
		"BITAND":                   true,
		"BITLSHIFT":                true,
		"BITOR":                    true,
		"BITRSHIFT":                true,
		"BITXOR":                   true,
		"BYCOL":                    true,
		"BYROW":                    true,
		"CEILING.MATH":             true,
		"CEILING.PRECISE":          true,
		"CHISQ.DIST":               true,
		"CHISQ.DIST.RT":            true,
		"CHISQ.INV":                true,
		"CHISQ.INV.RT":             true,
		"CHISQ.TEST":               true,
		"CHOOSECOLS":               true,
		"CHOOSEROWS":               true,
		"COMBINA":                  true,
		"CONCAT":                   true,
		"CONFIDENCE.NORM":          true,
		"CONFIDENCE.T":             true,
		"COT":                      true,
		"COTH":                     true,
		"COVARIANCE.P":             true,
		"COVARIANCE.S":             true,
		"CSC":                      true,
		"CSCH":                     true,
		"DAYS":                     true,
		"DECIMAL":                  true,
		"DROP":                     true,
		"ENCODEURL":                true,
		"ERF.PRECISE":              true,
		"ERFC.PRECISE":             true,
		"EXPAND":                   true,
		"EXPON.DIST":               true,
		"F.DIST":                   true,
		"F.DIST.RT":                true,
		"F.INV":                    true,
		"F.INV.RT":                 true,
		"F.TEST":                   true,
		"FILTER":                   true,
		"FILTERXML":                true,
		"FLOOR.MATH":               true,
		"FLOOR.PRECISE":            true,
		"FORECAST.ETS":             true,
		"FORECAST.ETS.CONFINT":     true,
		"FORECAST.ETS.SEASONALITY": true,
		"FORECAST.ETS.STAT":        true,
		"FORECAST.LINEAR":          true,
		"FORMULATEXT":              true,
		"GAMMA":                    true,
		"GAMMA.DIST":               true,
		"GAMMA.INV":                true,
		"GAMMALN.PRECISE":          true,
		"GAUSS":                    true,
		"GROUPBY":                  true,
		"HSTACK":                   true,
		"HYPGEOM.DIST":             true,
		"IFNA":                     true,
		"IFS":                      true,
		"IMAGE":                    true,
		"IMCOSH":                   true,
		"IMCOT":                    true,
		"IMCSC":                    true,
		"IMSEC":                    true,
		"IMSINH":                   true,
		"IMTAN":                    true,
		"ISFORMULA":                true,
		"ISO.CEILING":              true,
		"ISOMITTED":                true,
		"ISOWEEKNUM":               true,
		"LAMBDA":                   true,
		"LET":                      true,
		"LOGNORM.DIST":             true,
		"LOGNORM.INV":              true,
		"MAKEARRAY":                true,
		"MAP":                      true,
		"MAXIFS":                   true,
		"MINIFS":                   true,
		"MODE.MULT":                true,
		"MODE.SNGL":                true,
		"MUNIT":                    true,
		"NEGBINOM.DIST":            true,
		"NORM.DIST":                true,
		"NORM.INV":                 true,
		"NORM.S.DIST":              true,
		"NORM.S.INV":               true,
		"NUMBERVALUE":              true,
		"PDURATION":                true,
		"PERCENTILE.EXC":           true,
		"PERCENTILE.INC":           true,
		"PERCENTOF":                true,
		"PERCENTRANK.EXC":          true,
		"PERCENTRANK.INC":          true,
		"PHI":                      true,
		"PIVOTBY":                  true,
		"POISSON.DIST":             true,
		"QUARTILE.EXC":             true,
		"QUARTILE.INC":             true,
		"RANDARRAY":                true,
		"RANK.AVG":                 true,
		"RANK.EQ":                  true,
		"REDUCE":                   true,
		"REGEXEXTRACT":             true,
		"REGEXREPLACE":             true,
		"REGEXTEST":                true,
		"RRI":                      true,
		"SCAN":                     true,
		"SEC":                      true,
		"SECH":                     true,
		"SEQUENCE":                 true,
		"SHEET":                    true,
		"SHEETS":                   true,
		"SINGLE":                   true,
		"SKEW.P":                   true,
		"SORT":                     true,
		"SORTBY":                   true,
		"STDEV.P":                  true,
		"STDEV.S":                  true,
		"SWITCH":                   true,
		"T.DIST":                   true,
		"T.DIST.2T":                true,
		"T.DIST.RT":                true,
		"T.INV":                    true,
		"T.INV.2T":                 true,
		"T.TEST":                   true,
		"TAKE":                     true,
		"TEXTAFTER":                true,
		"TEXTBEFORE":               true,
		"TEXTJOIN":                 true,
		"TEXTSPLIT":                true,
		"TOCOL":                    true,
		"TOROW":                    true,
		"TRIMRANGE":                true,
		"UNICHAR":                  true,
		"UNICODE":                  true,
		"UNIQUE":                   true,
		"VALUETOTEXT":              true,
		"VAR.P":                    true,
		"VAR.S":                    true,
		"VSTACK":                   true,
		"WEIBULL.DIST":             true,
		"WRAPCOLS":                 true,
		"WRAPROWS":                 true,
		"XLOOKUP":                  true,
		"XMATCH":                   true,
		"XOR":                      true,
		"Z.TEST":                   true,
	}
	xlsxX14OnlyIconSets = map[string]bool{
		"3triangles": true,
		"3stars":     true,
		"5boxes":     true,
		"noicons":    true,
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
		xlsxRelSlicer:           true,
		xlsxRelTimeline:         true,
		xlsxRelCtrlProp:         true,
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
	hasThemeClr    bool
	themeIdx       int
	themeTintMill  int
}

// xlsxFillEntry 保存styles.xml中的纯色、图案或渐变填充写出条目
type xlsxFillEntry struct {
	pattern string
	fgHex   string
	fgTheme *CellThemeColor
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

// xlsxStyleBuilder 动态去重收集字体、填充、边框、格式、dxfs、命名样式、自定义表样式与调色板并生成xl/styles.xml
type xlsxStyleBuilder struct {
	nextNumFmtID      int
	customFmts        []xlsxCustomNumFmt
	numFmtIndex       map[string]int
	fonts             []xlsxFontKey
	fontIndex         map[xlsxFontKey]int
	fills             []xlsxFillEntry
	fillIndex         map[string]int
	borders           []xlsxBorderKey
	borderIndex       map[xlsxBorderKey]int
	xfs               []xlsxXfKey
	xfIndex           map[xlsxXfKey]int
	dxfs              []ConditionalFormatStyle
	dxfIndex          map[string]int
	hasCheckbox       bool
	namedStyles       []WorkbookNamedStyle
	customTableStyles []WorkbookTableStyle
	indexedColors     *[64][3]uint8
}

// xlsxColWriteEntry 表示按列号升序排列并可合并区间的列宽、隐藏、折叠状态与样式写出条目
type xlsxColWriteEntry struct {
	minCol    int
	maxCol    int
	width     float64
	hasWidth  bool
	hidden    bool
	collapsed bool
	styleID   int
	outline   int
}

// xlsxX14DataBarItem 记录待写入工作表x14扩展列表的增强数据条、扩展图标集与跨表公式条件格式条目
type xlsxX14DataBarItem struct {
	sqRef     string
	rule      ConditionalFormatRule
	id        string
	isX14Only bool
}

// xlsxWPSCellImageWriteItem 记录待写入xl/cellimages.xml的WPS单元格内嵌图片标识与媒体目标路径
type xlsxWPSCellImageWriteItem struct {
	id          string
	mediaTarget string
	alt         string
}

// xlsxPivotCacheWriteRef 记录待写入workbook.xml<pivotCaches>的缓存编号与关系ID
type xlsxPivotCacheWriteRef struct {
	cacheID int
	rid     string
}

// xlsxWorkbookWriteMeta 封装workbook.xml写出所需的计算属性、代码名、视图、透视缓存、外部链接与切片器时间线缓存元数据
type xlsxWorkbookWriteMeta struct {
	calcProps         *WorkbookCalcProperties
	codeName          string
	view              *WorkbookView
	pivotCaches       []xlsxPivotCacheWriteRef
	externalLinkRIDs  []string
	slicerCacheRIDs   []string
	timelineCacheRIDs []string
	dirtyData         bool
}

// xlsxSheetRelBuild 保存单个工作表写出过程中分配的关系ID、内嵌图片vm/WPS标识与动态数组cm索引集合
type xlsxSheetRelBuild struct {
	drawingRID         string
	legacyDrawingRID   string
	legacyDrawingHFRID string
	bgPicRID           string
	tableRIDs          []string
	slicerRIDs         []string
	timelineRIDs       []string
	ctrlPropRIDs       []string
	ctrlShapeIDStart   int
	customPropRIDs     []string
	linkRIDs           map[xlsxMergeKey]string
	cellVMs            map[xlsxMergeKey]int
	cellCMs            map[xlsxMergeKey]int
	wpsCellImageIDs    map[xlsxMergeKey]string
}

// CellValidationError 描述工作表数据验证运行时校验命中的单条不合规单元格记录
type CellValidationError struct {
	Row      int
	Col      int
	Ref      string
	RuleType string
	Message  string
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

// xlsxMediaPool 维护工作簿级媒体去重池与源包编号预热状态
type xlsxMediaPool struct {
	pool *opcMediaPool
}

// xlsxPivotRecord 保存透视表刷新期间单条源记录的各列文本、数值与日期信息
type xlsxPivotRecord struct {
	texts  []string
	nums   []float64
	isNum  []bool
	dates  []time.Time
	isDate []bool
	sortKs []float64
	hasSK  []bool
}

// xlsxPivotAxisNode 表示透视表多级行轴或列轴树中的单个分组节点
type xlsxPivotAxisNode struct {
	fieldIdx int
	depth    int
	label    string
	sortNum  float64
	hasNum   bool
	sortDate time.Time
	hasDate  bool
	records  []*xlsxPivotRecord
	children []*xlsxPivotAxisNode
	parent   *xlsxPivotAxisNode
	sibIdx   int
}

// xlsxPivotRowLine 表示透视表展开渲染后的单条逻辑行（明细行或各级小计行）
type xlsxPivotRowLine struct {
	labels     []string
	indent     int
	node       *xlsxPivotAxisNode
	isSubtotal bool
	records    []*xlsxPivotRecord
}

// xlsxPivotColLeaf 表示透视表展开渲染后的单个列轴叶子或小计列
type xlsxPivotColLeaf struct {
	labels     []string
	node       *xlsxPivotAxisNode
	isSubtotal bool
	records    []*xlsxPivotRecord
}

// xlsxPivotCalcParser 实现透视表计算字段公式的递归下降算术表达式求值器
type xlsxPivotCalcParser struct {
	src    string
	pos    int
	depth  int
	fields map[string]float64
	err    bool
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

// xlsxNewMediaPool 创建工作簿级媒体去重池并在存在源OPC包时预热最大xl/media/imageN编号与内容哈希
// 入参: srcPkg 源只读OPC包（可选）
// 返回: *xlsxMediaPool 初始化完成的媒体去重池
func xlsxNewMediaPool(srcPkg *opcPackage) *xlsxMediaPool {
	pool := newOPCMediaPool("xl/media/")
	if srcPkg != nil {
		pool.warmFromPackage(srcPkg)
	}
	return &xlsxMediaPool{pool: pool}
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

// xlsxAppendSheetProtectionXML 按ECMA-376第18.3.1.85节规范将SheetProtection序列化为标准<sheetProtection/>标签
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

// xlsxAppendSortStateXML 将自动筛选或超级表的排序状态序列化为标准<sortState>节点
// 入参: buf 目标字节缓冲, ss 排序状态指针
// 返回: []byte 追加排序状态XML后的字节切片
func xlsxAppendSortStateXML(buf []byte, ss *SheetSortState) []byte {
	if ss == nil || strings.TrimSpace(ss.Ref) == "" {
		return buf
	}
	buf = append(buf, `<sortState`...)
	if ss.ColumnSort {
		buf = append(buf, ` columnSort="1"`...)
	}
	if ss.CaseSensitive {
		buf = append(buf, ` caseSensitive="1"`...)
	}
	if ss.SortMethod != "" && !strings.EqualFold(ss.SortMethod, "none") {
		buf = append(buf, ` sortMethod="`...)
		buf = appendXMLEscaped(buf, ss.SortMethod)
		buf = append(buf, '"')
	}
	buf = append(buf, ` ref="`...)
	buf = appendXMLEscaped(buf, strings.TrimSpace(ss.Ref))
	buf = append(buf, '"')
	var validConds []SheetSortCondition
	for _, sc := range ss.Conditions {
		if strings.TrimSpace(sc.Ref) != "" {
			validConds = append(validConds, sc)
		}
	}
	if len(validConds) == 0 {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	for _, sc := range validConds {
		buf = append(buf, `<sortCondition`...)
		if sc.Descending {
			buf = append(buf, ` descending="1"`...)
		}
		if sc.SortBy != "" && !strings.EqualFold(sc.SortBy, "value") {
			buf = append(buf, ` sortBy="`...)
			buf = appendXMLEscaped(buf, sc.SortBy)
			buf = append(buf, '"')
		}
		buf = append(buf, ` ref="`...)
		buf = appendXMLEscaped(buf, strings.TrimSpace(sc.Ref))
		buf = append(buf, '"')
		if sc.CustomList != "" {
			buf = append(buf, ` customList="`...)
			buf = xlsxAppendXStringXML(buf, sc.CustomList)
			buf = append(buf, '"')
		}
		if sc.HasDxfID {
			buf = append(buf, ` dxfId="`...)
			buf = strconv.AppendInt(buf, int64(sc.DxfID), 10)
			buf = append(buf, '"')
		}
		if sc.IconSet != "" {
			buf = append(buf, ` iconSet="`...)
			buf = appendXMLEscaped(buf, sc.IconSet)
			buf = append(buf, '"')
			buf = append(buf, ` iconId="`...)
			buf = strconv.AppendInt(buf, int64(sc.IconID), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	}
	return append(buf, `</sortState>`...)
}

// xlsxAppendAutoFilterXML 将完整自动筛选模型（含列筛选条件、日期分组、自定义条件、Top10、动态/颜色/图标筛选与排序状态）序列化为<autoFilter>节点
// 入参: buf 目标字节缓冲, af 自动筛选定义指针
// 返回: []byte 追加自动筛选XML后的字节切片
func xlsxAppendAutoFilterXML(buf []byte, af *SheetAutoFilter) []byte {
	if af == nil || af.Ref == "" {
		return buf
	}
	hasBody := len(af.FilterColumns) > 0 || (af.SortState != nil && (af.SortState.Ref != "" || len(af.SortState.Conditions) > 0))
	buf = append(buf, `<autoFilter ref="`...)
	buf = appendXMLEscaped(buf, af.Ref)
	buf = append(buf, '"')
	if !hasBody {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	for _, fc := range af.FilterColumns {
		buf = append(buf, `<filterColumn colId="`...)
		buf = strconv.AppendInt(buf, int64(max(0, fc.ColID)), 10)
		buf = append(buf, '"')
		if fc.HiddenButton {
			buf = append(buf, ` hiddenButton="1"`...)
		}
		if fc.ShowButton != nil && !*fc.ShowButton {
			buf = append(buf, ` showButton="0"`...)
		}
		hasFilters := fc.Blank || len(fc.Values) > 0 || len(fc.DateGroups) > 0
		hasChild := hasFilters || len(fc.CustomFilters) > 0 || fc.Top10 != nil || fc.DynamicFilter != nil || fc.ColorFilter != nil || fc.IconFilter != nil
		if !hasChild {
			buf = append(buf, `/>`...)
			continue
		}
		buf = append(buf, '>')
		if hasFilters {
			buf = append(buf, `<filters`...)
			if fc.Blank {
				buf = append(buf, ` blank="1"`...)
			}
			if len(fc.Values) == 0 && len(fc.DateGroups) == 0 {
				buf = append(buf, `/>`...)
			} else {
				buf = append(buf, '>')
				for _, v := range fc.Values {
					buf = append(buf, `<filter val="`...)
					buf = xlsxAppendXStringXML(buf, v)
					buf = append(buf, `"/>`...)
				}
				for _, dg := range fc.DateGroups {
					buf = append(buf, `<dateGroupItem`...)
					if dg.Year > 0 {
						buf = append(buf, ` year="`...)
						buf = strconv.AppendInt(buf, int64(dg.Year), 10)
						buf = append(buf, '"')
					}
					if dg.Month > 0 {
						buf = append(buf, ` month="`...)
						buf = strconv.AppendInt(buf, int64(dg.Month), 10)
						buf = append(buf, '"')
					}
					if dg.Day > 0 {
						buf = append(buf, ` day="`...)
						buf = strconv.AppendInt(buf, int64(dg.Day), 10)
						buf = append(buf, '"')
					}
					if dg.Hour > 0 {
						buf = append(buf, ` hour="`...)
						buf = strconv.AppendInt(buf, int64(dg.Hour), 10)
						buf = append(buf, '"')
					}
					if dg.Minute > 0 {
						buf = append(buf, ` minute="`...)
						buf = strconv.AppendInt(buf, int64(dg.Minute), 10)
						buf = append(buf, '"')
					}
					if dg.Second > 0 {
						buf = append(buf, ` second="`...)
						buf = strconv.AppendInt(buf, int64(dg.Second), 10)
						buf = append(buf, '"')
					}
					grp := dg.DateTimeGrouping
					if grp == "" {
						grp = "day"
					}
					buf = append(buf, ` dateTimeGrouping="`...)
					buf = appendXMLEscaped(buf, grp)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</filters>`...)
			}
		} else if len(fc.CustomFilters) > 0 {
			buf = append(buf, `<customFilters`...)
			if fc.CustomAnd {
				buf = append(buf, ` and="1"`...)
			}
			buf = append(buf, '>')
			for _, cf := range fc.CustomFilters {
				buf = append(buf, `<customFilter`...)
				if cf.Operator != "" && !strings.EqualFold(cf.Operator, "equal") {
					buf = append(buf, ` operator="`...)
					buf = appendXMLEscaped(buf, cf.Operator)
					buf = append(buf, '"')
				}
				buf = append(buf, ` val="`...)
				buf = xlsxAppendXStringXML(buf, cf.Val)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</customFilters>`...)
		} else if fc.Top10 != nil {
			t := fc.Top10
			buf = append(buf, `<top10`...)
			if !t.Top {
				buf = append(buf, ` top="0"`...)
			}
			if t.Percent {
				buf = append(buf, ` percent="1"`...)
			}
			buf = append(buf, ` val="`...)
			buf = append(buf, xlsxFormatFloatTrim(t.Val, 4)...)
			buf = append(buf, '"')
			if t.FilterVal != 0 {
				buf = append(buf, ` filterVal="`...)
				buf = append(buf, xlsxFormatFloatTrim(t.FilterVal, 6)...)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		} else if fc.DynamicFilter != nil {
			df := fc.DynamicFilter
			buf = append(buf, `<dynamicFilter type="`...)
			buf = appendXMLEscaped(buf, df.Type)
			buf = append(buf, '"')
			if df.HasVal {
				buf = append(buf, ` val="`...)
				buf = append(buf, xlsxFormatFloatTrim(df.Val, 6)...)
				buf = append(buf, '"')
			}
			if df.HasMax {
				buf = append(buf, ` maxVal="`...)
				buf = append(buf, xlsxFormatFloatTrim(df.MaxVal, 6)...)
				buf = append(buf, '"')
			}
			if df.ValISO != "" {
				buf = append(buf, ` valIso="`...)
				buf = appendXMLEscaped(buf, df.ValISO)
				buf = append(buf, '"')
			}
			if df.MaxISO != "" {
				buf = append(buf, ` maxValIso="`...)
				buf = appendXMLEscaped(buf, df.MaxISO)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		} else if fc.ColorFilter != nil {
			cf := fc.ColorFilter
			buf = append(buf, `<colorFilter dxfId="`...)
			buf = strconv.AppendInt(buf, int64(cf.DxfID), 10)
			buf = append(buf, '"')
			if !cf.CellColor {
				buf = append(buf, ` cellColor="0"`...)
			}
			buf = append(buf, `/>`...)
		} else if fc.IconFilter != nil {
			ic := fc.IconFilter
			buf = append(buf, `<iconFilter iconSet="`...)
			buf = appendXMLEscaped(buf, ic.IconSet)
			buf = append(buf, `" iconId="`...)
			buf = strconv.AppendInt(buf, int64(ic.IconID), 10)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</filterColumn>`...)
	}
	buf = xlsxAppendSortStateXML(buf, af.SortState)
	return append(buf, `</autoFilter>`...)
}

// xlsxAppendSheetExtLstXML 统一合并写出工作表<extLst>（包含x14增强条件格式、x14迷你图与跨表x14数据验证扩展）
// 入参: buf 目标字节缓冲, groups 迷你图分组切片, dvs 数据验证规则切片, x14Bars 增强与扩展条件格式条目切片
// 返回: []byte 追加扩展列表XML后的字节切片
func xlsxAppendSheetExtLstXML(buf []byte, groups []SparklineGroup, dvs []DataValidation, x14Bars []xlsxX14DataBarItem) []byte {
	return xlsxAppendSheetExtLstXMLFull(buf, groups, dvs, x14Bars, nil, nil)
}

// xlsxAppendSheetExtLstXMLFull 统一合并写出工作表完整<extLst>（含x14增强条件格式、迷你图、跨表数据验证、切片器列表与时间线引用）
// 入参: buf 目标字节缓冲, groups 迷你图分组切片, dvs 数据验证规则切片, x14Bars 增强与扩展条件格式条目切片, slicerRIDs 切片器关系ID切片, timelineRIDs 时间线关系ID切片
// 返回: []byte 追加扩展列表XML后的字节切片
func xlsxAppendSheetExtLstXMLFull(buf []byte, groups []SparklineGroup, dvs []DataValidation, x14Bars []xlsxX14DataBarItem, slicerRIDs, timelineRIDs []string) []byte {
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
	if !hasSparklines && len(crossDVs) == 0 && len(x14Bars) == 0 && len(slicerRIDs) == 0 && len(timelineRIDs) == 0 {
		return buf
	}
	buf = append(buf, `<extLst>`...)
	if len(x14Bars) > 0 {
		buf = append(buf, `<ext uri="`+xlsxExtURICF+`" xmlns:x14="`+xlsxNSX14+`"><x14:conditionalFormattings>`...)
		for idx, item := range x14Bars {
			rl := item.rule
			ruleID := item.id
			if ruleID == "" {
				ruleID = fmt.Sprintf("{A7E1B2C3-4D5E-4F60-8123-%012X}", idx+1)
			}
			buf = append(buf, `<x14:conditionalFormatting xmlns:xm="`+xlsxNSXM+`"><x14:cfRule type="`...)
			buf = appendXMLEscaped(buf, rl.Type)
			buf = append(buf, `" id="`...)
			buf = appendXMLEscaped(buf, ruleID)
			buf = append(buf, '"')
			if item.isX14Only {
				prio := rl.Priority
				if prio <= 0 {
					prio = idx + 1
				}
				buf = append(buf, ` priority="`...)
				buf = strconv.AppendInt(buf, int64(prio), 10)
				buf = append(buf, '"')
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
			}
			buf = append(buf, '>')
			for _, f := range rl.Formulas {
				buf = append(buf, `<xm:f>`...)
				buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(f))
				buf = append(buf, `</xm:f>`...)
			}
			switch rl.Type {
			case "dataBar":
				buf = append(buf, `<x14:dataBar`...)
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
						valStr := vo.Value
						if strings.EqualFold(voType, "formula") {
							valStr = xlsxNormalizeExcelFormulaForWrite(valStr)
						}
						buf = append(buf, `><xm:f>`...)
						buf = xlsxAppendXStringXML(buf, valStr)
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
				buf = append(buf, `</x14:dataBar>`...)
			case "colorScale":
				buf = append(buf, `<x14:colorScale>`...)
				for _, vo := range rl.Values {
					buf = append(buf, `<x14:cfvo type="`...)
					buf = appendXMLEscaped(buf, vo.Type)
					buf = append(buf, '"')
					if vo.Value != "" {
						valStr := vo.Value
						if strings.EqualFold(vo.Type, "formula") {
							valStr = xlsxNormalizeExcelFormulaForWrite(valStr)
						}
						buf = append(buf, `><xm:f>`...)
						buf = xlsxAppendXStringXML(buf, valStr)
						buf = append(buf, `</xm:f></x14:cfvo>`...)
					} else {
						buf = append(buf, `/>`...)
					}
				}
				for _, c := range rl.Colors {
					buf = append(buf, `<color rgb="`...)
					buf = append(buf, xlsxColorToARGBHex(c)...)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</x14:colorScale>`...)
			case "iconSet":
				buf = append(buf, `<x14:iconSet`...)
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
				if len(rl.CustomIcons) > 0 {
					buf = append(buf, ` custom="1"`...)
				}
				buf = append(buf, '>')
				for _, vo := range rl.Values {
					buf = append(buf, `<x14:cfvo type="`...)
					buf = appendXMLEscaped(buf, vo.Type)
					buf = append(buf, '"')
					if vo.GTE != nil && !*vo.GTE {
						buf = append(buf, ` gte="0"`...)
					}
					if vo.Value != "" {
						valStr := vo.Value
						if strings.EqualFold(vo.Type, "formula") {
							valStr = xlsxNormalizeExcelFormulaForWrite(valStr)
						}
						buf = append(buf, `><xm:f>`...)
						buf = xlsxAppendXStringXML(buf, valStr)
						buf = append(buf, `</xm:f></x14:cfvo>`...)
					} else {
						buf = append(buf, `/>`...)
					}
				}
				for _, ci := range rl.CustomIcons {
					buf = append(buf, `<x14:cfIcon iconSet="`...)
					buf = appendXMLEscaped(buf, ci.IconSet)
					buf = append(buf, `" iconId="`...)
					buf = strconv.AppendInt(buf, int64(ci.IconID), 10)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</x14:iconSet>`...)
			}
			if item.isX14Only && rl.Style != nil {
				buf = xlsxAppendDxfBodyXML(buf, "x14:dxf", *rl.Style)
			}
			buf = append(buf, `</x14:cfRule><xm:sqref>`...)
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
			if g.DateAxis {
				buf = append(buf, ` dateAxis="1"`...)
			}
			if g.DisplayHidden {
				buf = append(buf, ` displayHidden="1"`...)
			}
			if g.MinAxisType != "" {
				buf = append(buf, ` minAxisType="`...)
				buf = appendXMLEscaped(buf, g.MinAxisType)
				buf = append(buf, '"')
			}
			if g.MaxAxisType != "" {
				buf = append(buf, ` maxAxisType="`...)
				buf = appendXMLEscaped(buf, g.MaxAxisType)
				buf = append(buf, '"')
			}
			if g.ManualMin != nil {
				buf = append(buf, ` manualMin="`...)
				buf = append(buf, xlsxFormatFloatTrim(*g.ManualMin, 6)...)
				buf = append(buf, '"')
			}
			if g.ManualMax != nil {
				buf = append(buf, ` manualMax="`...)
				buf = append(buf, xlsxFormatFloatTrim(*g.ManualMax, 6)...)
				buf = append(buf, '"')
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
			if g.DateAxis && g.DateAxisFormula != "" {
				buf = append(buf, `<xm:f>`...)
				buf = xlsxAppendXStringXML(buf, g.DateAxisFormula)
				buf = append(buf, `</xm:f>`...)
			}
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
	if len(slicerRIDs) > 0 {
		buf = append(buf, `<ext uri="`+xlsxExtURISlicerList+`" xmlns:x14="`+xlsxNSX14+`"><x14:slicerList>`...)
		for _, rid := range slicerRIDs {
			buf = append(buf, `<x14:slicer r:id="`...)
			buf = append(buf, rid...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</x14:slicerList></ext>`...)
	}
	if len(timelineRIDs) > 0 {
		buf = append(buf, `<ext uri="`+xlsxExtURITimelineList+`" xmlns:x15="`+xlsxNSX15+`"><x15:timelineRefs>`...)
		for _, rid := range timelineRIDs {
			buf = append(buf, `<x15:timelineRef r:id="`...)
			buf = append(buf, rid...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</x15:timelineRefs></ext>`...)
	}
	return append(buf, `</extLst>`...)
}

// xlsxBuildWorkbookXML 生成包含文件共享、工作簿属性、保护、视图、工作表清单、外部引用、定义名称、计算属性、透视缓存与扩展缓存的xl/workbook.xml
// 入参: sheets 工作表指针切片, names 规范化工作表名称切片, definedNames 定义名称切片, date1904 是否启用1904历法, activeSheet 默认激活的零基工作表索引, prot 工作簿保护配置, sharing 工作簿文件共享配置, metas 可选工作簿扩展写出元数据
// 返回: []byte 完整workbook.xml字节切片
func xlsxBuildWorkbookXML(sheets []*Sheet, names []string, definedNames []DefinedName, date1904 bool, activeSheet int, prot *WorkbookProtection, sharing *WorkbookFileSharing, metas ...xlsxWorkbookWriteMeta) []byte {
	var meta xlsxWorkbookWriteMeta
	if len(metas) > 0 {
		meta = metas[0]
	}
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
	if date1904 || meta.codeName != "" {
		buf = append(buf, `<workbookPr`...)
		if date1904 {
			buf = append(buf, ` date1904="1"`...)
		}
		if meta.codeName != "" {
			buf = append(buf, ` codeName="`...)
			buf = appendXMLEscaped(buf, meta.codeName)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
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
	if meta.view != nil {
		v := meta.view
		if v.XWindow != 0 {
			buf = append(buf, ` xWindow="`...)
			buf = strconv.AppendInt(buf, int64(v.XWindow), 10)
			buf = append(buf, '"')
		}
		if v.YWindow != 0 {
			buf = append(buf, ` yWindow="`...)
			buf = strconv.AppendInt(buf, int64(v.YWindow), 10)
			buf = append(buf, '"')
		}
		if v.WindowWidth > 0 {
			buf = append(buf, ` windowWidth="`...)
			buf = strconv.AppendInt(buf, int64(v.WindowWidth), 10)
			buf = append(buf, '"')
		}
		if v.WindowHeight > 0 {
			buf = append(buf, ` windowHeight="`...)
			buf = strconv.AppendInt(buf, int64(v.WindowHeight), 10)
			buf = append(buf, '"')
		}
		if v.FirstSheet > 0 {
			buf = append(buf, ` firstSheet="`...)
			buf = strconv.AppendInt(buf, int64(v.FirstSheet), 10)
			buf = append(buf, '"')
		}
		if v.ShowHorizontalScroll != nil && !*v.ShowHorizontalScroll {
			buf = append(buf, ` showHorizontalScroll="0"`...)
		}
		if v.ShowVerticalScroll != nil && !*v.ShowVerticalScroll {
			buf = append(buf, ` showVerticalScroll="0"`...)
		}
		if v.ShowSheetTabs != nil && !*v.ShowSheetTabs {
			buf = append(buf, ` showSheetTabs="0"`...)
		}
		if v.TabRatio > 0 && v.TabRatio != 600 {
			buf = append(buf, ` tabRatio="`...)
			buf = strconv.AppendInt(buf, int64(v.TabRatio), 10)
			buf = append(buf, '"')
		}
		if v.Visibility != "" && !strings.EqualFold(v.Visibility, "visible") {
			buf = append(buf, ` visibility="`...)
			buf = appendXMLEscaped(buf, v.Visibility)
			buf = append(buf, '"')
		}
	}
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
	if len(meta.externalLinkRIDs) > 0 {
		buf = append(buf, `<externalReferences>`...)
		for _, rid := range meta.externalLinkRIDs {
			buf = append(buf, `<externalReference r:id="`...)
			buf = append(buf, rid...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</externalReferences>`...)
	}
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
	if meta.calcProps != nil || meta.dirtyData {
		var cp WorkbookCalcProperties
		if meta.calcProps != nil {
			cp = *meta.calcProps
			if meta.dirtyData && !strings.EqualFold(strings.TrimSpace(cp.CalcMode), "manual") {
				cp.FullCalcOnLoad = true
			}
		} else {
			cp.FullCalcOnLoad = meta.dirtyData
		}
		if meta.calcProps == nil && cp.CalcID == 0 {
			cp.CalcID = 191029
		}
		buf = append(buf, `<calcPr`...)
		if cp.CalcID > 0 {
			buf = append(buf, ` calcId="`...)
			buf = strconv.AppendInt(buf, int64(cp.CalcID), 10)
			buf = append(buf, '"')
		}
		if cp.CalcMode != "" && !strings.EqualFold(cp.CalcMode, "auto") {
			buf = append(buf, ` calcMode="`...)
			buf = appendXMLEscaped(buf, cp.CalcMode)
			buf = append(buf, '"')
		}
		if cp.FullCalcOnLoad {
			buf = append(buf, ` fullCalcOnLoad="1"`...)
		}
		if cp.RefMode != "" && !strings.EqualFold(cp.RefMode, "A1") {
			buf = append(buf, ` refMode="`...)
			buf = appendXMLEscaped(buf, cp.RefMode)
			buf = append(buf, '"')
		}
		if cp.Iterate {
			buf = append(buf, ` iterate="1"`...)
		}
		if cp.IterateCount > 0 {
			buf = append(buf, ` iterateCount="`...)
			buf = strconv.AppendInt(buf, int64(cp.IterateCount), 10)
			buf = append(buf, '"')
		}
		if cp.IterateDelta > 0 {
			buf = append(buf, ` iterateDelta="`...)
			buf = append(buf, strconv.FormatFloat(cp.IterateDelta, 'g', 10, 64)...)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	}
	if len(meta.pivotCaches) > 0 {
		buf = append(buf, `<pivotCaches>`...)
		for _, pc := range meta.pivotCaches {
			buf = append(buf, `<pivotCache cacheId="`...)
			buf = strconv.AppendInt(buf, int64(pc.cacheID), 10)
			buf = append(buf, `" r:id="`...)
			buf = append(buf, pc.rid...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</pivotCaches>`...)
	}
	if len(meta.slicerCacheRIDs) > 0 || len(meta.timelineCacheRIDs) > 0 {
		buf = append(buf, `<extLst>`...)
		if len(meta.slicerCacheRIDs) > 0 {
			buf = append(buf, `<ext uri="`+xlsxExtURISlicerCacheList+`" xmlns:x14="`+xlsxNSX14+`"><x14:slicerCaches>`...)
			for _, rid := range meta.slicerCacheRIDs {
				buf = append(buf, `<x14:slicerCache r:id="`...)
				buf = append(buf, rid...)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</x14:slicerCaches></ext>`...)
		}
		if len(meta.timelineCacheRIDs) > 0 {
			buf = append(buf, `<ext uri="`+xlsxExtURITimelineCaches+`" xmlns:x15="`+xlsxNSX15+`"><x15:timelineCacheRefs>`...)
			for _, rid := range meta.timelineCacheRIDs {
				buf = append(buf, `<x15:timelineCacheRef r:id="`...)
				buf = append(buf, rid...)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</x15:timelineCacheRefs></ext>`...)
		}
		buf = append(buf, `</extLst>`...)
	}
	buf = append(buf, `</workbook>`...)
	return buf
}

// xlsxBuildTableXML 生成符合ECMA-376第18.5.1.2节规范的xl/tables/tableN.xml超级表定义（含表内AutoFilter、完整列定义与SortState）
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
	buf = append(buf, '>')
	if tbl.AutoFilter != nil && tbl.AutoFilter.Ref != "" {
		buf = xlsxAppendAutoFilterXML(buf, tbl.AutoFilter)
	}
	if tbl.SortState != nil {
		buf = xlsxAppendSortStateXML(buf, tbl.SortState)
	}
	buf = append(buf, `<tableColumns count="`...)
	buf = strconv.AppendInt(buf, int64(nCols), 10)
	buf = append(buf, `">`...)
	for ci := 0; ci < nCols; ci++ {
		var colDef SheetTableColumn
		if ci < len(tbl.ColumnDefs) {
			colDef = tbl.ColumnDefs[ci]
		}
		colID := colDef.ID
		if colID <= 0 {
			colID = ci + 1
		}
		cname := colDef.Name
		if cname == "" && ci < len(tbl.Columns) {
			cname = tbl.Columns[ci]
		}
		if cname == "" {
			cname = "Column" + strconv.Itoa(ci+1)
		}
		buf = append(buf, `<tableColumn id="`...)
		buf = strconv.AppendInt(buf, int64(colID), 10)
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, cname)
		buf = append(buf, '"')
		if colDef.TotalsRowLabel != "" {
			buf = append(buf, ` totalsRowLabel="`...)
			buf = xlsxAppendXStringXML(buf, colDef.TotalsRowLabel)
			buf = append(buf, '"')
		}
		if colDef.TotalsRowFunction != "" {
			buf = append(buf, ` totalsRowFunction="`...)
			buf = appendXMLEscaped(buf, colDef.TotalsRowFunction)
			buf = append(buf, '"')
		}
		if colDef.HasHeaderRowDxfID {
			buf = append(buf, ` headerRowDxfId="`...)
			buf = strconv.AppendInt(buf, int64(colDef.HeaderRowDxfID), 10)
			buf = append(buf, '"')
		}
		if colDef.HasDataDxfID {
			buf = append(buf, ` dataDxfId="`...)
			buf = strconv.AppendInt(buf, int64(colDef.DataDxfID), 10)
			buf = append(buf, '"')
		}
		if colDef.HasTotalsRowDxfID {
			buf = append(buf, ` totalsRowDxfId="`...)
			buf = strconv.AppendInt(buf, int64(colDef.TotalsRowDxfID), 10)
			buf = append(buf, '"')
		}
		if colDef.CalculatedColumnFormula == "" && colDef.TotalsRowFormula == "" {
			buf = append(buf, `/>`...)
			continue
		}
		buf = append(buf, '>')
		if colDef.CalculatedColumnFormula != "" {
			buf = append(buf, `<calculatedColumnFormula>`...)
			buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(colDef.CalculatedColumnFormula))
			buf = append(buf, `</calculatedColumnFormula>`...)
		}
		if colDef.TotalsRowFormula != "" {
			buf = append(buf, `<totalsRowFormula>`...)
			buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(colDef.TotalsRowFormula))
			buf = append(buf, `</totalsRowFormula>`...)
		}
		buf = append(buf, `</tableColumn>`...)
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

// xlsxBuildCommentsXML 生成符合ECMA-376第18.7节规范的xl/commentsN.xml批注部件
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

// xlsxIsFormulaIdentStart 判断字节是否可作为Excel公式标识符起始字符
// 入参: ch 待检测字节
// 返回: bool 是否为标识符起始字符
func xlsxIsFormulaIdentStart(ch byte) bool {
	return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch == '_' || ch == '\\' || ch >= 0x80
}

// xlsxIsFormulaIdentPart 判断字节是否可作为Excel公式标识符续接字符
// 入参: ch 待检测字节
// 返回: bool 是否为标识符续接字符
func xlsxIsFormulaIdentPart(ch byte) bool {
	return xlsxIsFormulaIdentStart(ch) || (ch >= '0' && ch <= '9') || ch == '.' || ch == '?'
}

// xlsxFormulaHasLetOrLambda 快速检测公式中是否可能包含LET或LAMBDA函数调用
// 入参: formula 原始公式表达式
// 返回: bool 是否包含LET或LAMBDA关键词
func xlsxFormulaHasLetOrLambda(formula string) bool {
	n := len(formula)
	for i := 0; i < n; i++ {
		c := formula[i]
		if c == 'L' || c == 'l' {
			if i+4 <= n && strings.EqualFold(formula[i:i+3], "let") && formula[i+3] == '(' {
				return true
			}
			if i+7 <= n && strings.EqualFold(formula[i:i+6], "lambda") && formula[i+6] == '(' {
				return true
			}
		}
	}
	return false
}

// xlsxFindMatchingParen 查找与openPos处左括号配对的右括号索引，自动跳过字符串、单引号工作表名与方括号结构化引用
// 入参: s 表达式文本, openPos 左括号字节下标
// 返回: int 匹配右括号下标，未找到返回-1
func xlsxFindMatchingParen(s string, openPos int) int {
	depth := 0
	for i := openPos; i < len(s); i++ {
		ch := s[i]
		switch ch {
		case '"':
			for i++; i < len(s); i++ {
				if s[i] == '"' {
					if i+1 < len(s) && s[i+1] == '"' {
						i++
						continue
					}
					break
				}
			}
		case '\'':
			for i++; i < len(s); i++ {
				if s[i] == '\'' {
					if i+1 < len(s) && s[i+1] == '\'' {
						i++
						continue
					}
					break
				}
			}
		case '[':
			bDepth := 1
			for i++; i < len(s) && bDepth > 0; i++ {
				if s[i] == '\'' && i+1 < len(s) {
					i++
					continue
				}
				if s[i] == '[' {
					bDepth++
				} else if s[i] == ']' {
					bDepth--
					if bDepth == 0 {
						break
					}
				}
			}
		case '(':
			depth++
		case ')':
			depth--
			if depth == 0 {
				return i
			}
		}
	}
	return -1
}

// xlsxSplitFormulaArgs 按顶层逗号分割函数参数列表，正确跳过嵌套括号、花括号、方括号与引号字面量及结构化引用转义
// 入参: s 括号内部参数区字符串
// 返回: []string 分割后的参数片段切片
func xlsxSplitFormulaArgs(s string) []string {
	var args []string
	paren, brace, bracket := 0, 0, 0
	start := 0
	for i := 0; i < len(s); i++ {
		if bracket > 0 {
			switch s[i] {
			case '\'':
				if i+1 < len(s) {
					i++
				}
			case '[':
				bracket++
			case ']':
				bracket--
			}
			continue
		}
		switch s[i] {
		case '"':
			for i++; i < len(s); i++ {
				if s[i] == '"' {
					if i+1 < len(s) && s[i+1] == '"' {
						i++
						continue
					}
					break
				}
			}
		case '\'':
			for i++; i < len(s); i++ {
				if s[i] == '\'' {
					if i+1 < len(s) && s[i+1] == '\'' {
						i++
						continue
					}
					break
				}
			}
		case '[':
			bracket++
		case '(':
			paren++
		case ')':
			if paren > 0 {
				paren--
			}
		case '{':
			brace++
		case '}':
			if brace > 0 {
				brace--
			}
		case ',':
			if paren == 0 && brace == 0 {
				args = append(args, s[start:i])
				start = i + 1
			}
		}
	}
	args = append(args, s[start:])
	return args
}

// xlsxIsSimpleFormulaIdent 判断去空白后的形参名是否为合法简单标识符
// 入参: s 候选标识符
// 返回: bool 是否为合法简单标识符
func xlsxIsSimpleFormulaIdent(s string) bool {
	if s == "" || !xlsxIsFormulaIdentStart(s[0]) {
		return false
	}
	for i := 1; i < len(s); i++ {
		if !xlsxIsFormulaIdentPart(s[i]) {
			return false
		}
	}
	return true
}

// xlsxCloneFormulaScope 浅拷贝当前LET/LAMBDA作用域绑定形参表
// 入参: src 外层作用域表
// 返回: map[string]bool 独立子作用域表
func xlsxCloneFormulaScope(src map[string]bool) map[string]bool {
	dst := make(map[string]bool, len(src)+4)
	for k, v := range src {
		dst[k] = v
	}
	return dst
}

// xlsxFormatLetLambdaParamDecl 为LET/LAMBDA形参声明补齐_xlpm.前缀并提取大写绑定名称
// 入参: arg 原始参数文本
// 返回: string 改写后的参数文本, string 大写形参名（非法时为空）
func xlsxFormatLetLambdaParamDecl(arg string) (string, string) {
	leadEnd := 0
	for leadEnd < len(arg) && (arg[leadEnd] == ' ' || arg[leadEnd] == '\t' || arg[leadEnd] == '\r' || arg[leadEnd] == '\n') {
		leadEnd++
	}
	trailStart := len(arg)
	for trailStart > leadEnd && (arg[trailStart-1] == ' ' || arg[trailStart-1] == '\t' || arg[trailStart-1] == '\r' || arg[trailStart-1] == '\n') {
		trailStart--
	}
	core := arg[leadEnd:trailStart]
	if !xlsxIsSimpleFormulaIdent(core) {
		return arg, ""
	}
	up := strings.ToUpper(core)
	if strings.HasPrefix(up, "_XLPM.") {
		return arg, up[len("_XLPM."):]
	}
	return arg[:leadEnd] + "_xlpm." + core + arg[trailStart:], up
}

// xlsxRewriteLetLambdaScope 在给定形参作用域栈下递归改写LET/LAMBDA形参声明与体内引用
// 入参: expr 待改写公式表达式, scope 当前可见形参大写名称集合
// 返回: string 注入_xlpm.前缀后的公式表达式
func xlsxRewriteLetLambdaScope(expr string, scope map[string]bool) string {
	var out strings.Builder
	out.Grow(len(expr) + 16)
	for i := 0; i < len(expr); {
		ch := expr[i]
		if ch == '"' {
			start := i
			for i++; i < len(expr); i++ {
				if expr[i] == '"' {
					if i+1 < len(expr) && expr[i+1] == '"' {
						i++
						continue
					}
					i++
					break
				}
			}
			out.WriteString(expr[start:i])
			continue
		}
		if ch == '\'' {
			start := i
			for i++; i < len(expr); i++ {
				if expr[i] == '\'' {
					if i+1 < len(expr) && expr[i+1] == '\'' {
						i++
						continue
					}
					i++
					break
				}
			}
			out.WriteString(expr[start:i])
			continue
		}
		if ch == '[' {
			start := i
			bDepth := 1
			for i++; i < len(expr) && bDepth > 0; i++ {
				if expr[i] == '\'' && i+1 < len(expr) {
					i++
					continue
				}
				if expr[i] == '[' {
					bDepth++
				} else if expr[i] == ']' {
					bDepth--
				}
			}
			out.WriteString(expr[start:i])
			continue
		}
		if xlsxIsFormulaIdentStart(ch) {
			j := i + 1
			for j < len(expr) && xlsxIsFormulaIdentPart(expr[j]) {
				j++
			}
			ident := expr[i:j]
			up := strings.ToUpper(ident)
			prevBlocked := i > 0 && (expr[i-1] == '!' || expr[i-1] == '$' || expr[i-1] == '.')
			if !prevBlocked && j < len(expr) && expr[j] == '(' && (up == "LET" || up == "_XLFN.LET" || up == "LAMBDA" || up == "_XLFN.LAMBDA") {
				closeIdx := xlsxFindMatchingParen(expr, j)
				if closeIdx > j {
					args := xlsxSplitFormulaArgs(expr[j+1 : closeIdx])
					childScope := xlsxCloneFormulaScope(scope)
					out.WriteString(ident)
					out.WriteByte('(')
					if up == "LET" || up == "_XLFN.LET" {
						pendingName := ""
						for idx, arg := range args {
							if idx > 0 {
								out.WriteByte(',')
							}
							if idx%2 == 0 && idx+2 < len(args) {
								rewritten, nameUp := xlsxFormatLetLambdaParamDecl(arg)
								out.WriteString(rewritten)
								pendingName = nameUp
							} else if idx%2 == 1 && idx+1 < len(args) {
								out.WriteString(xlsxRewriteLetLambdaScope(arg, childScope))
								if pendingName != "" {
									childScope[pendingName] = true
									pendingName = ""
								}
							} else {
								out.WriteString(xlsxRewriteLetLambdaScope(arg, childScope))
							}
						}
					} else {
						for idx, arg := range args {
							if idx > 0 {
								out.WriteByte(',')
							}
							if idx < len(args)-1 {
								rewritten, nameUp := xlsxFormatLetLambdaParamDecl(arg)
								out.WriteString(rewritten)
								if nameUp != "" {
									childScope[nameUp] = true
								}
							} else {
								out.WriteString(xlsxRewriteLetLambdaScope(arg, childScope))
							}
						}
					}
					out.WriteByte(')')
					i = closeIdx + 1
					continue
				}
			}
			nextSheetOrTable := j < len(expr) && (expr[j] == '!' || expr[j] == '[')
			if !prevBlocked && !nextSheetOrTable && len(scope) > 0 && scope[up] && !strings.HasPrefix(up, "_XLPM.") {
				out.WriteString("_xlpm.")
			}
			out.WriteString(ident)
			i = j
			continue
		}
		out.WriteByte(ch)
		i++
	}
	return out.String()
}

// xlsxPrefixLetLambdaParams 使用词法作用域扫描器为Excel 365 LET/LAMBDA绑定形参与体内引用注入_xlpm.前缀
// 入参: formula 原始公式表达式
// 返回: string 注入_xlpm.前缀后的公式表达式
func xlsxPrefixLetLambdaParams(formula string) string {
	if formula == "" || !xlsxFormulaHasLetOrLambda(formula) {
		return formula
	}
	return xlsxRewriteLetLambdaScope(formula, nil)
}

// xlsxPrefixFutureFunctions 为Excel未来与动态数组函数规范补齐_xlfn.与_xlfn._xlws.前缀
// 入参: formula 原始公式表达式
// 返回: string 补齐规范前缀后的公式表达式
func xlsxPrefixFutureFunctions(formula string) string {
	if formula == "" || strings.IndexByte(formula, '(') < 0 {
		return formula
	}
	var out strings.Builder
	changed := false
	lastPos := 0
	for i := 0; i < len(formula); {
		ch := formula[i]
		if ch == '"' {
			for i++; i < len(formula); i++ {
				if formula[i] == '"' {
					if i+1 < len(formula) && formula[i+1] == '"' {
						i++
						continue
					}
					i++
					break
				}
			}
			continue
		}
		if ch == '\'' {
			for i++; i < len(formula); i++ {
				if formula[i] == '\'' {
					if i+1 < len(formula) && formula[i+1] == '\'' {
						i++
						continue
					}
					i++
					break
				}
			}
			continue
		}
		if ch == '[' {
			bDepth := 1
			for i++; i < len(formula) && bDepth > 0; i++ {
				if formula[i] == '\'' && i+1 < len(formula) {
					i++
					continue
				}
				if formula[i] == '[' {
					bDepth++
				} else if formula[i] == ']' {
					bDepth--
				}
			}
			continue
		}
		if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') {
			prevOK := i == 0
			if !prevOK {
				p := formula[i-1]
				prevOK = p != '.' && p != '_' && p != '!' && !((p >= 'A' && p <= 'Z') || (p >= 'a' && p <= 'z') || (p >= '0' && p <= '9'))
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
			if prevOK && j < len(formula) && formula[j] == '(' {
				up := strings.ToUpper(formula[i:j])
				prefix := ""
				if xlsxXlwsFunctions[up] {
					prefix = "_xlfn._xlws."
				} else if xlsxXlfnFunctions[up] {
					prefix = "_xlfn."
				}
				if prefix != "" {
					if !changed {
						out.Grow(len(formula) + 24)
						changed = true
					}
					out.WriteString(formula[lastPos:i])
					out.WriteString(prefix)
					out.WriteString(formula[i:j])
					lastPos = j
				}
			}
			i = j
			continue
		}
		i++
	}
	if !changed {
		return formula
	}
	out.WriteString(formula[lastPos:])
	return out.String()
}

// xlsxNormalizeExcelFormulaForWrite 为Excel未来与动态数组函数及LET/LAMBDA形参自动补齐规范前缀避免打开报错或#NAME
// 入参: formula 原始公式表达式
// 返回: string 规范化后的公式表达式
func xlsxNormalizeExcelFormulaForWrite(formula string) string {
	if formula == "" || strings.IndexByte(formula, '(') < 0 {
		return formula
	}
	return xlsxPrefixFutureFunctions(xlsxPrefixLetLambdaParams(formula))
}

// xlsxBuildSheetXML 严格按ECMA-376第18.3.1.99节子元素顺序生成单个xl/worksheets/sheetN.xml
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
	hasOutlinePr := (s.OutlineSummaryBelow != nil && !*s.OutlineSummaryBelow) || (s.OutlineSummaryRight != nil && !*s.OutlineSummaryRight)
	if useFit || s.CodeName != "" || s.TabColor != nil || hasOutlinePr {
		buf = append(buf, `<sheetPr`...)
		if s.CodeName != "" {
			buf = append(buf, ` codeName="`...)
			buf = appendXMLEscaped(buf, s.CodeName)
			buf = append(buf, '"')
		}
		if s.TabColor == nil && !hasOutlinePr && !useFit {
			buf = append(buf, `/>`...)
		} else {
			buf = append(buf, '>')
			if s.TabColor != nil {
				buf = append(buf, `<tabColor rgb="`...)
				buf = append(buf, xlsxColorToARGBHex(*s.TabColor)...)
				buf = append(buf, `"/>`...)
			}
			if hasOutlinePr {
				buf = append(buf, `<outlinePr`...)
				if s.OutlineSummaryBelow != nil && !*s.OutlineSummaryBelow {
					buf = append(buf, ` summaryBelow="0"`...)
				}
				if s.OutlineSummaryRight != nil && !*s.OutlineSummaryRight {
					buf = append(buf, ` summaryRight="0"`...)
				}
				buf = append(buf, `/>`...)
			}
			if useFit {
				buf = append(buf, `<pageSetUpPr fitToPage="1"/>`...)
			}
			buf = append(buf, `</sheetPr>`...)
		}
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
	if s.View.ShowZeros != nil && !*s.View.ShowZeros {
		buf = append(buf, ` showZeros="0"`...)
	}
	if s.View.ShowFormulas {
		buf = append(buf, ` showFormulas="1"`...)
	}
	if s.View.ShowOutlineSymbols != nil && !*s.View.ShowOutlineSymbols {
		buf = append(buf, ` showOutlineSymbols="0"`...)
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
	hasPane := s.Pane != nil && (s.Pane.XSplit > 0 || s.Pane.YSplit > 0 || s.Pane.State != "")
	hasSel := s.View.ActiveCell != "" || s.View.Selection != ""
	if hasPane || hasSel {
		buf = append(buf, '>')
		if hasPane {
			buf = append(buf, `<pane`...)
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
			buf = append(buf, `/>`...)
		}
		if hasSel {
			buf = append(buf, `<selection`...)
			if s.View.ActiveCell != "" {
				buf = append(buf, ` activeCell="`...)
				buf = appendXMLEscaped(buf, s.View.ActiveCell)
				buf = append(buf, '"')
			}
			sq := s.View.Selection
			if sq == "" {
				sq = s.View.ActiveCell
			}
			if sq != "" {
				buf = append(buf, ` sqref="`...)
				buf = appendXMLEscaped(buf, sq)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</sheetView></sheetViews>`...)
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
	for c, colap := range s.CollapsedCols {
		if colap {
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
			colap := false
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
				if s.CollapsedCols[lo] {
					colap = true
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
			if !hasW && !hid && !colap && colSt == nil && ol == 0 {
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
			ce := xlsxColWriteEntry{minCol: lo, maxCol: hi, width: w, hasWidth: hasW, hidden: hid, collapsed: colap, styleID: sid, outline: ol}
			if len(entries) > 0 {
				prev := &entries[len(entries)-1]
				if prev.maxCol+1 == ce.minCol && prev.hasWidth == ce.hasWidth && math.Abs(prev.width-ce.width) < 1e-6 && prev.hidden == ce.hidden && prev.collapsed == ce.collapsed && prev.styleID == ce.styleID && prev.outline == ce.outline {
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
				if ce.collapsed {
					buf = append(buf, ` collapsed="1"`...)
				}
				buf = append(buf, `/>`...)
			}
			buf = append(buf, `</cols>`...)
		}
	}
	rowSet := make(map[int]bool, len(s.Rows)+len(s.RowHeights)+len(s.HiddenRows)+len(s.RowStyles)+len(s.CollapsedRows))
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
	for r, colap := range s.CollapsedRows {
		if r >= 0 && colap {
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
		rColap := s.CollapsedRows[r]
		if len(cols) == 0 && !hasHt && !hid && !rColap && rStyleID == 0 && ol == 0 {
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
		if rColap {
			buf = append(buf, ` collapsed="1"`...)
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
			wpsImgID := rels.wpsCellImageIDs[xlsxMergeKey{row: r, col: c}]
			if cell.Type == CellEmpty && cell.Formula == "" && len(cell.RichText) == 0 && styleID == 0 && vmIdx == 0 && cmIdx == 0 && wpsImgID == "" && !cell.IsCheckbox && cell.LinkURI == "" && cell.LinkLocation == "" {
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
			if wpsImgID != "" {
				dispFormula := cell.Formula
				if curID, okDisp := xlsxExtractDispImgID(dispFormula); !okDisp || curID != wpsImgID {
					dispFormula = fmt.Sprintf(`DISPIMG("%s",1)`, wpsImgID)
				}
				buf = append(buf, ` t="str"><f>`...)
				buf = xlsxAppendXStringXML(buf, dispFormula)
				buf = append(buf, `</f><v></v></c>`...)
				continue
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
		buf = xlsxAppendAutoFilterXML(buf, s.AutoFilter)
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
	if ps.Draft {
		buf = append(buf, ` draft="1"`...)
	}
	if ps.CellComments != "" && !strings.EqualFold(ps.CellComments, "none") {
		buf = append(buf, ` cellComments="`...)
		buf = appendXMLEscaped(buf, ps.CellComments)
		buf = append(buf, '"')
	}
	if ps.Errors != "" && !strings.EqualFold(ps.Errors, "displayed") {
		buf = append(buf, ` errors="`...)
		buf = appendXMLEscaped(buf, ps.Errors)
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
	if len(s.CustomProperties) > 0 && len(rels.customPropRIDs) == len(s.CustomProperties) {
		buf = append(buf, `<customProperties>`...)
		for ci, cp := range s.CustomProperties {
			buf = append(buf, `<customPr name="`...)
			buf = xlsxAppendXStringXML(buf, cp.Name)
			buf = append(buf, `" r:id="`...)
			buf = append(buf, rels.customPropRIDs[ci]...)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</customProperties>`...)
	}
	if len(s.IgnoredErrors) > 0 {
		buf = append(buf, `<ignoredErrors>`...)
		for _, ie := range s.IgnoredErrors {
			if ie.SqRef == "" {
				continue
			}
			buf = append(buf, `<ignoredError sqref="`...)
			buf = appendXMLEscaped(buf, ie.SqRef)
			buf = append(buf, '"')
			if ie.EvalError {
				buf = append(buf, ` evalError="1"`...)
			}
			if ie.TwoDigitTextYear {
				buf = append(buf, ` twoDigitTextYear="1"`...)
			}
			if ie.NumberStoredAsText {
				buf = append(buf, ` numberStoredAsText="1"`...)
			}
			if ie.Formula {
				buf = append(buf, ` formula="1"`...)
			}
			if ie.UnlockedFormula {
				buf = append(buf, ` unlockedFormula="1"`...)
			}
			if ie.EmptyCellReference {
				buf = append(buf, ` emptyCellReference="1"`...)
			}
			if ie.ListDataValidation {
				buf = append(buf, ` listDataValidation="1"`...)
			}
			if ie.CalculatedColumn {
				buf = append(buf, ` calculatedColumn="1"`...)
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</ignoredErrors>`...)
	}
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
	if len(s.FormControls) > 0 && len(rels.ctrlPropRIDs) == len(s.FormControls) {
		ctrlBaseID := rels.ctrlShapeIDStart
		if ctrlBaseID <= 0 {
			ctrlBaseID = 2049
		}
		buf = append(buf, `<controls>`...)
		for ci, fc := range s.FormControls {
			name := fc.Name
			if name == "" {
				name = fmt.Sprintf("Control %d", ci+1)
			}
			shapeID := int64(ctrlBaseID + ci)
			buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`" xmlns:x14="`+xlsxNSX14+`"><mc:Choice Requires="x14"><control shapeId="`...)
			buf = strconv.AppendInt(buf, shapeID, 10)
			buf = append(buf, `" r:id="`...)
			buf = append(buf, rels.ctrlPropRIDs[ci]...)
			buf = append(buf, `" name="`...)
			buf = xlsxAppendXStringXML(buf, name)
			buf = append(buf, `"><controlPr`...)
			if fc.Disabled {
				buf = append(buf, ` disabled="1"`...)
			}
			if fc.Locked {
				buf = append(buf, ` locked="1"`...)
			}
			if fc.PrintObject != nil && !*fc.PrintObject {
				buf = append(buf, ` print="0"`...)
			}
			buf = append(buf, `><anchor moveWithCells="1"><from><xdr:col xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(0, fc.FromCol)), 10)
			buf = append(buf, `</xdr:col><xdr:colOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(fc.FromColOff*emuPerPt)), 10)
			buf = append(buf, `</xdr:colOff><xdr:row xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(0, fc.FromRow)), 10)
			buf = append(buf, `</xdr:row><xdr:rowOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(fc.FromRowOff*emuPerPt)), 10)
			buf = append(buf, `</xdr:rowOff></from><to><xdr:col xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(fc.FromCol+1, fc.ToCol)), 10)
			buf = append(buf, `</xdr:col><xdr:colOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(fc.ToColOff*emuPerPt)), 10)
			buf = append(buf, `</xdr:colOff><xdr:row xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(fc.FromRow+1, fc.ToRow)), 10)
			buf = append(buf, `</xdr:row><xdr:rowOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(fc.ToRowOff*emuPerPt)), 10)
			buf = append(buf, `</xdr:rowOff></to></anchor></controlPr></control></mc:Choice><mc:Fallback><control shapeId="`...)
			buf = strconv.AppendInt(buf, shapeID, 10)
			buf = append(buf, `" r:id="`...)
			buf = append(buf, rels.ctrlPropRIDs[ci]...)
			buf = append(buf, `" name="`...)
			buf = xlsxAppendXStringXML(buf, name)
			buf = append(buf, `"/></mc:Fallback></mc:AlternateContent>`...)
		}
		buf = append(buf, `</controls>`...)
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
	buf = xlsxAppendSheetExtLstXMLFull(buf, s.SparklineGroups, s.DataValidations, x14Bars, rels.slicerRIDs, rels.timelineRIDs)
	buf = append(buf, `</worksheet>`...)
	return buf
}

// xlsxBuildChartSheetXML 生成符合ECMA-376第18.3.1.12节规范的独立图表工作表xl/chartsheets/sheetN.xml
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

// xlsxAppendDrawingChartGraphicXML 输出经典Chart或带等价经典图回退的ChartEx图形框XML
// 入参: buf 目标字节缓冲, objID 绘图对象编号, name 图表名称, rid 图表部件关系ID, isEx 是否为ChartEx扩展图表, fallbackRID ChartEx等价经典回退图表关系ID, cx 图形宽度EMU, cy 图形高度EMU
// 返回: []byte 追加图表图形框XML后的字节切片
func xlsxAppendDrawingChartGraphicXML(buf []byte, objID int, name, rid string, isEx bool, fallbackRID string, cx, cy int64) []byte {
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
		buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="`+chartExNS+`"><cx:chart xmlns:cx="`+chartExNS+`" xmlns:r="`+xlsxNSRels+`" r:id="`+rid+`"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback>`...)
		if fallbackRID != "" {
			buf = append(buf, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
			buf = strconv.AppendInt(buf, int64(objID), 10)
			buf = append(buf, `" name="`...)
			buf = appendXMLEscaped(buf, name)
			buf = append(buf, `"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
			buf = strconv.AppendInt(buf, fbCX, 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, fbCY, 10)
			buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="`+chartNSChart+`"><c:chart xmlns:c="`+chartNSChart+`" xmlns:r="`+xlsxNSRels+`" r:id="`+fallbackRID+`"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Fallback></mc:AlternateContent>`...)
			return buf
		}
		buf = append(buf, `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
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
// 入参: charts 锚定图表切片, chartRIDs 图表关系ID切片, chartIsEx 对应是否为ChartEx标志切片, chartFallbackRIDs ChartEx等价经典回退图表关系ID切片
// 返回: []byte 图表工作表绘图XML字节切片
func xlsxBuildChartSheetDrawingXML(charts []SheetChart, chartRIDs []string, chartIsEx []bool, chartFallbackRIDs []string) []byte {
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
		fbRID := ""
		if i < len(chartFallbackRIDs) {
			fbRID = chartFallbackRIDs[i]
		}
		buf = append(buf, `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9271000" cy="6096000"/>`...)
		buf = xlsxAppendDrawingChartGraphicXML(buf, i+2, name, rid, isEx, fbRID, 0, 0)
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
		buf = append(buf, `</text>`...)
		if len(cm.Mentions) > 0 {
			buf = append(buf, `<mentions>`...)
			for mi, mt := range cm.Mentions {
				mid := mt.MentionID
				if mid == "" {
					mid = fmt.Sprintf("{20000000-0000-0000-0000-%012d}", idx*100+mi+1)
				}
				buf = append(buf, `<mention mentionpersonId="`...)
				buf = appendXMLEscaped(buf, mt.PersonID)
				buf = append(buf, `" mentionId="`...)
				buf = appendXMLEscaped(buf, mid)
				buf = append(buf, `" startIndex="`...)
				buf = strconv.AppendInt(buf, int64(max(0, mt.StartIndex)), 10)
				buf = append(buf, `" length="`...)
				buf = strconv.AppendInt(buf, int64(max(0, mt.Length)), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</mentions>`...)
		}
		buf = append(buf, `</threadedComment>`...)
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

// xlsxWriteCFVOXML 序列化单个条件格式阈值对象<cfvo>并自动归一化formula类型中的未来函数前缀
// 入参: buf 目标字节缓冲, vo 条件格式阈值对象
// 返回: []byte 追加cfvo节点后的字节切片
func xlsxWriteCFVOXML(buf []byte, vo ConditionalFormatValue) []byte {
	buf = append(buf, `<cfvo type="`...)
	buf = appendXMLEscaped(buf, vo.Type)
	buf = append(buf, '"')
	if vo.Value != "" {
		val := vo.Value
		if strings.EqualFold(vo.Type, "formula") {
			val = xlsxNormalizeExcelFormulaForWrite(val)
		}
		buf = append(buf, ` val="`...)
		buf = appendXMLEscaped(buf, val)
		buf = append(buf, '"')
	}
	if vo.GTE != nil && !*vo.GTE {
		buf = append(buf, ` gte="0"`...)
	}
	return append(buf, `/>`...)
}

// xlsxRuleNeedsX14Only 判断条件格式规则是否必须独占写入x14扩展段（如扩展图标集、自定义混搭图标或跨表公式）
// 入参: rl 条件格式单条规则
// 返回: bool 是否必须写入x14扩展条件格式
func xlsxRuleNeedsX14Only(rl ConditionalFormatRule) bool {
	if strings.EqualFold(rl.Type, "iconSet") {
		if xlsxX14OnlyIconSets[strings.ToLower(strings.TrimSpace(rl.IconSetName))] || len(rl.CustomIcons) > 0 {
			return true
		}
	}
	for _, f := range rl.Formulas {
		if strings.ContainsRune(f, '!') {
			return true
		}
	}
	for _, vo := range rl.Values {
		if strings.EqualFold(vo.Type, "formula") && strings.ContainsRune(vo.Value, '!') {
			return true
		}
	}
	return false
}

// xlsxAppendDxfBodyXML 将ConditionalFormatStyle序列化为指定标签名（如dxf或x14:dxf）的差分样式XML节点
// 入参: buf 目标字节缓冲, tag 外层XML元素名, d 差分样式定义
// 返回: []byte 追加差分样式XML后的字节切片
func xlsxAppendDxfBodyXML(buf []byte, tag string, d ConditionalFormatStyle) []byte {
	sideOrder := [4]int{3, 1, 0, 2}
	sideTags := [4]string{"left", "right", "top", "bottom"}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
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
			sTag := sideTags[i]
			if bd == nil || bd.Style == "" {
				continue
			}
			cHex := "FF000000"
			if bd.Color != nil {
				cHex = xlsxColorToARGBHex(*bd.Color)
			}
			buf = append(buf, '<')
			buf = append(buf, sTag...)
			buf = append(buf, ` style="`...)
			buf = appendXMLEscaped(buf, bd.Style)
			buf = append(buf, `"><color rgb="`...)
			buf = append(buf, cHex...)
			buf = append(buf, `"/></`...)
			buf = append(buf, sTag...)
			buf = append(buf, '>')
		}
		buf = append(buf, `</border>`...)
	}
	buf = append(buf, `</`...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// xlsxBuildWPSCellImagesXML 生成WPS表格单元格内嵌图片部件xl/cellimages.xml
// 入参: items WPS单元格内嵌图片条目切片
// 返回: []byte cellimages.xml字节切片
func xlsxBuildWPSCellImagesXML(items []xlsxWPSCellImageWriteItem) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<etc:cellImages xmlns:xdr="`+xlsxNSXdr+`" xmlns:r="`+xlsxNSRels+`" xmlns:a="`+xlsxNSA+`" xmlns:etc="`+xlsxNSWPSCellImg+`">`...)
	for i, it := range items {
		buf = append(buf, `<etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(i+2), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, it.id)
		if it.alt != "" {
			buf = append(buf, `" descr="`...)
			buf = appendXMLEscaped(buf, it.alt)
		}
		buf = append(buf, `"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId`...)
		buf = strconv.AppendInt(buf, int64(i+1), 10)
		buf = append(buf, `"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></etc:cellImage>`...)
	}
	return append(buf, `</etc:cellImages>`...)
}

// xlsxBuildExternalLinkXML 根据外部链接缓存模型生成标准xl/externalLinks/externalLinkN.xml部件
// 入参: el 外部工作簿链接模型
// 返回: []byte externalLinkN.xml字节切片
func xlsxBuildExternalLinkXML(el WorkbookExternalLink) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<externalLink xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`"><externalBook r:id="rId1">`...)
	if len(el.Sheets) > 0 {
		buf = append(buf, `<sheetNames>`...)
		for _, sh := range el.Sheets {
			buf = append(buf, `<sheetName val="`...)
			buf = xlsxAppendXStringXML(buf, sh.Name)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</sheetNames><sheetDataSet>`...)
		for si, sh := range el.Sheets {
			buf = append(buf, `<sheetData sheetId="`...)
			buf = strconv.AppendInt(buf, int64(si), 10)
			buf = append(buf, `">`...)
			rowKeys := xlsxSortedRowKeys(sh.Cells)
			for _, r := range rowKeys {
				cols := sh.Cells[r]
				colKeys := xlsxSortedColKeys(cols)
				if len(colKeys) == 0 {
					continue
				}
				buf = append(buf, `<row r="`...)
				buf = strconv.AppendInt(buf, int64(r+1), 10)
				buf = append(buf, `">`...)
				for _, c := range colKeys {
					cell := cols[c]
					buf = append(buf, `<cell r="`...)
					buf = append(buf, xlsxFormatCellRef(r, c)...)
					buf = append(buf, '"')
					switch cell.Type {
					case CellString:
						buf = append(buf, ` t="str"><v>`...)
						v := cell.Raw
						if v == "" {
							v = cell.Text
						}
						buf = xlsxAppendXStringXML(buf, v)
						buf = append(buf, `</v></cell>`...)
					case CellBool:
						b := "0"
						if parseXMLBoolAttr(strings.TrimSpace(cell.Raw)) || strings.EqualFold(strings.TrimSpace(cell.Text), "true") {
							b = "1"
						}
						buf = append(buf, ` t="b"><v>`+b+`</v></cell>`...)
					case CellError:
						ev := cell.Raw
						if ev == "" {
							ev = cell.Text
						}
						buf = append(buf, ` t="e"><v>`...)
						buf = appendXMLEscaped(buf, ev)
						buf = append(buf, `</v></cell>`...)
					default:
						buf = append(buf, `><v>`...)
						buf = appendXMLEscaped(buf, cell.Raw)
						buf = append(buf, `</v></cell>`...)
					}
				}
				buf = append(buf, `</row>`...)
			}
			buf = append(buf, `</sheetData>`...)
		}
		buf = append(buf, `</sheetDataSet>`...)
	}
	return append(buf, `</externalBook></externalLink>`...)
}

// xlsxBuildPivotParts 根据透视表定义与工作簿源数据生成标准pivotCacheDefinition、pivotCacheRecords与pivotTable三个XML部件并返回各字段共享项显示标签表
// 入参: wb 所属工作簿, pt 数据透视表定义, cacheID 透视缓存编号, recRelID 缓存记录关系ID, sb 工作簿样式构建器（可选）
// 返回: []byte 缓存定义XML, []byte 缓存记录XML, []byte 透视表定义XML, map[string][]string 按小写字段名索引的共享项标签序列
func xlsxBuildPivotParts(wb *Workbook, pt PivotTable, cacheID int, recRelID string, sb *xlsxStyleBuilder) ([]byte, []byte, []byte, map[string][]string) {
	srcSheet, srcRng, hasSrc := xlsxResolvePivotSource(wb, &pt)
	srcName := pt.SourceSheet
	if srcName == "" && srcSheet != nil {
		srcName = srcSheet.Name
	}
	srcRef := pt.SourceRef
	if hasSrc {
		srcRef = xlsxFormatRangeRef(srcRng)
	}
	if !hasSrc && srcSheet != nil && srcSheet.MaxRow >= 0 && srcSheet.MaxCol >= 0 {
		srcRng = CellRange{StartRow: 0, StartCol: 0, EndRow: srcSheet.MaxRow, EndCol: srcSheet.MaxCol}
		srcRef = xlsxFormatRangeRef(srcRng)
		hasSrc = true
	}
	nBaseFields := len(pt.Fields)
	if hasSrc {
		srcCols := srcRng.EndCol - srcRng.StartCol + 1
		if srcCols > nBaseFields {
			nBaseFields = srcCols
		}
	}
	if nBaseFields <= 0 {
		nBaseFields = 1
	}
	calcOffset := nBaseFields
	if hasSrc {
		srcCols := srcRng.EndCol - srcRng.StartCol + 1
		if srcCols > 0 && len(pt.CalculatedFields) > 0 && nBaseFields >= srcCols+len(pt.CalculatedFields) {
			calcOffset = srcCols
		}
	}
	nFields := calcOffset + len(pt.CalculatedFields)
	if nBaseFields > nFields {
		nFields = nBaseFields
	}
	type sharedVal struct {
		isNum bool
		num   float64
		str   string
		empty bool
	}
	makeSharedVal := func(text, raw string, isEmpty, tryNum bool) (sharedVal, string) {
		if isEmpty {
			return sharedVal{empty: true}, "m:"
		}
		if tryNum {
			cand := strings.TrimSpace(raw)
			if cand == "" {
				cand = strings.TrimSpace(text)
			}
			if fv, err := strconv.ParseFloat(cand, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				norm := strconv.FormatFloat(fv, 'g', 15, 64)
				disp := text
				if disp == "" {
					disp = norm
				}
				return sharedVal{isNum: true, num: fv, str: disp}, "n:" + norm
			}
		}
		txt := text
		if txt == "" {
			txt = raw
		}
		return sharedVal{str: txt}, "s:" + txt
	}
	fieldNames := make([]string, nFields)
	fieldItems := make([][]sharedVal, nFields)
	fieldItemIdx := make([]map[string]int, nFields)
	for fi := 0; fi < nFields; fi++ {
		fieldItemIdx[fi] = make(map[string]int)
		if fi < len(pt.Fields) && pt.Fields[fi].Name != "" {
			fieldNames[fi] = pt.Fields[fi].Name
		} else if fi >= calcOffset && fi-calcOffset < len(pt.CalculatedFields) && pt.CalculatedFields[fi-calcOffset].Name != "" {
			fieldNames[fi] = pt.CalculatedFields[fi-calcOffset].Name
		} else if hasSrc && srcSheet != nil && fi <= srcRng.EndCol-srcRng.StartCol {
			hc := srcSheet.Cell(srcRng.StartRow, srcRng.StartCol+fi)
			hdr := strings.TrimSpace(hc.Text)
			if hdr == "" {
				hdr = strings.TrimSpace(hc.Raw)
			}
			if hdr != "" {
				fieldNames[fi] = hdr
			}
		}
		if fieldNames[fi] == "" {
			fieldNames[fi] = "Field" + strconv.Itoa(fi+1)
		}
		if fi < len(pt.Fields) {
			for _, it := range pt.Fields[fi].Items {
				sv, key := makeSharedVal(it, it, it == "", true)
				if _, exists := fieldItemIdx[fi][key]; !exists {
					fieldItemIdx[fi][key] = len(fieldItems[fi])
					fieldItems[fi] = append(fieldItems[fi], sv)
				}
			}
		}
	}
	var records [][]int
	if hasSrc && srcSheet != nil && srcRng.EndRow > srcRng.StartRow {
		srcCols := srcRng.EndCol - srcRng.StartCol + 1
		for r := srcRng.StartRow + 1; r <= srcRng.EndRow; r++ {
			rec := make([]int, min(nFields, srcCols))
			for fi := 0; fi < len(rec); fi++ {
				col := srcRng.StartCol + fi
				cell := srcSheet.Cell(r, col)
				isEmpty := cell.Type == CellEmpty && cell.Text == "" && cell.Raw == ""
				tryNum := cell.Type == CellNumber || cell.Type == CellDate
				sv, key := makeSharedVal(cell.Text, cell.Raw, isEmpty, tryNum)
				idx, ok := fieldItemIdx[fi][key]
				if !ok {
					idx = len(fieldItems[fi])
					fieldItemIdx[fi][key] = idx
					fieldItems[fi] = append(fieldItems[fi], sv)
				}
				rec[fi] = idx
			}
			records = append(records, rec)
		}
	}
	fieldLabels := make(map[string][]string, nFields)
	for fi := 0; fi < nFields; fi++ {
		lbls := make([]string, len(fieldItems[fi]))
		for ii, sv := range fieldItems[fi] {
			if sv.empty {
				lbls[ii] = ""
			} else if sv.isNum {
				lbls[ii] = strconv.FormatFloat(sv.num, 'g', 15, 64)
			} else {
				lbls[ii] = sv.str
			}
		}
		fieldLabels[strings.ToLower(fieldNames[fi])] = lbls
	}
	var defBuf []byte
	defBuf = append(defBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	defBuf = append(defBuf, `<pivotCacheDefinition xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`" r:id="`+recRelID+`" refreshedVersion="6" createdVersion="6" recordCount="`...)
	defBuf = strconv.AppendInt(defBuf, int64(len(records)), 10)
	defBuf = append(defBuf, `"><cacheSource type="worksheet"><worksheetSource`...)
	if pt.SourceTable != "" {
		defBuf = append(defBuf, ` name="`...)
		defBuf = xlsxAppendXStringXML(defBuf, pt.SourceTable)
		defBuf = append(defBuf, `"`...)
	} else {
		defBuf = append(defBuf, ` ref="`...)
		defBuf = appendXMLEscaped(defBuf, srcRef)
		defBuf = append(defBuf, `" sheet="`...)
		defBuf = xlsxAppendXStringXML(defBuf, srcName)
		defBuf = append(defBuf, `"`...)
	}
	defBuf = append(defBuf, `/></cacheSource><cacheFields count="`...)
	defBuf = strconv.AppendInt(defBuf, int64(nFields), 10)
	defBuf = append(defBuf, `">`...)
	for fi := 0; fi < nFields; fi++ {
		defBuf = append(defBuf, `<cacheField name="`...)
		defBuf = xlsxAppendXStringXML(defBuf, fieldNames[fi])
		if fi >= calcOffset && fi-calcOffset < len(pt.CalculatedFields) {
			cf := pt.CalculatedFields[fi-calcOffset]
			nfID := 0
			if cf.NumFmt != "" && sb != nil {
				nfID = sb.addNumFmt(cf.NumFmt)
			}
			defBuf = append(defBuf, `" numFmtId="`...)
			defBuf = strconv.AppendInt(defBuf, int64(nfID), 10)
			defBuf = append(defBuf, `" formula="`...)
			defBuf = xlsxAppendXStringXML(defBuf, cf.Formula)
			defBuf = append(defBuf, `" databaseField="0"/>`...)
			continue
		}
		defBuf = append(defBuf, `" numFmtId="0"><sharedItems count="`...)
		defBuf = strconv.AppendInt(defBuf, int64(len(fieldItems[fi])), 10)
		defBuf = append(defBuf, `">`...)
		for _, sv := range fieldItems[fi] {
			if sv.empty {
				defBuf = append(defBuf, `<m/>`...)
			} else if sv.isNum {
				defBuf = append(defBuf, `<n v="`...)
				defBuf = append(defBuf, strconv.FormatFloat(sv.num, 'g', 15, 64)...)
				defBuf = append(defBuf, `"/>`...)
			} else {
				defBuf = append(defBuf, `<s v="`...)
				defBuf = xlsxAppendXStringXML(defBuf, sv.str)
				defBuf = append(defBuf, `"/>`...)
			}
		}
		defBuf = append(defBuf, `</sharedItems>`...)
		if fi < len(pt.Fields) && pt.Fields[fi].Grouping != nil {
			g := pt.Fields[fi].Grouping
			defBuf = append(defBuf, `<fieldGroup><rangePr`...)
			if g.GroupBy != "" {
				defBuf = append(defBuf, ` groupBy="`...)
				defBuf = appendXMLEscaped(defBuf, g.GroupBy)
				defBuf = append(defBuf, '"')
			}
			if g.HasStart {
				defBuf = append(defBuf, ` autoStart="0" startNum="`...)
				defBuf = append(defBuf, strconv.FormatFloat(g.StartNum, 'g', 15, 64)...)
				defBuf = append(defBuf, '"')
			}
			if g.HasEnd {
				defBuf = append(defBuf, ` autoEnd="0" endNum="`...)
				defBuf = append(defBuf, strconv.FormatFloat(g.EndNum, 'g', 15, 64)...)
				defBuf = append(defBuf, '"')
			}
			if g.Interval > 0 {
				defBuf = append(defBuf, ` groupInterval="`...)
				defBuf = append(defBuf, strconv.FormatFloat(g.Interval, 'g', 15, 64)...)
				defBuf = append(defBuf, '"')
			}
			defBuf = append(defBuf, `/></fieldGroup>`...)
		}
		defBuf = append(defBuf, `</cacheField>`...)
	}
	defBuf = append(defBuf, `</cacheFields></pivotCacheDefinition>`...)
	var recBuf []byte
	recBuf = append(recBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	recBuf = append(recBuf, `<pivotCacheRecords xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`" count="`...)
	recBuf = strconv.AppendInt(recBuf, int64(len(records)), 10)
	recBuf = append(recBuf, `">`...)
	for _, rec := range records {
		recBuf = append(recBuf, `<r>`...)
		for _, idx := range rec {
			recBuf = append(recBuf, `<x v="`...)
			recBuf = strconv.AppendInt(recBuf, int64(idx), 10)
			recBuf = append(recBuf, `"/>`...)
		}
		recBuf = append(recBuf, `</r>`...)
	}
	recBuf = append(recBuf, `</pivotCacheRecords>`...)
	rowFieldSet := make(map[int]bool, len(pt.RowFields))
	hasValuesAxis := false
	for _, fi := range pt.RowFields {
		rowFieldSet[fi] = true
		if fi == -2 {
			hasValuesAxis = true
		}
	}
	colFieldSet := make(map[int]bool, len(pt.ColFields))
	for _, fi := range pt.ColFields {
		colFieldSet[fi] = true
		if fi == -2 {
			hasValuesAxis = true
		}
	}
	pageFieldSet := make(map[int]bool, len(pt.PageFields))
	for _, fi := range pt.PageFields {
		pageFieldSet[fi] = true
	}
	dataFieldSet := make(map[int]bool, len(pt.DataFields))
	for _, df := range pt.DataFields {
		dataFieldSet[df.FieldIdx] = true
	}
	ptName := pt.Name
	if ptName == "" {
		ptName = fmt.Sprintf("PivotTable%d", cacheID)
	}
	loc := pt.Location
	if loc.EndRow < loc.StartRow {
		loc.EndRow = loc.StartRow
	}
	if loc.EndCol < loc.StartCol {
		loc.EndCol = loc.StartCol
	}
	colFieldsOut := append([]int(nil), pt.ColFields...)
	if len(pt.DataFields) >= 2 && !hasValuesAxis {
		colFieldsOut = append(colFieldsOut, -2)
	}
	firstDataRow := 1
	if len(colFieldsOut) > 0 {
		firstDataRow = 2
	}
	var ptBuf []byte
	ptBuf = append(ptBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	ptBuf = append(ptBuf, `<pivotTableDefinition xmlns="`+xlsxNSMain+`" name="`...)
	ptBuf = xlsxAppendXStringXML(ptBuf, ptName)
	ptBuf = append(ptBuf, `" cacheId="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(cacheID), 10)
	ptBuf = append(ptBuf, `" dataCaption="Values" updatedVersion="6" createdVersion="6"`...)
	if pt.RowGrandTotals != nil && !*pt.RowGrandTotals {
		ptBuf = append(ptBuf, ` rowGrandTotals="0"`...)
	}
	if pt.ColGrandTotals != nil && !*pt.ColGrandTotals {
		ptBuf = append(ptBuf, ` colGrandTotals="0"`...)
	}
	if pt.Compact {
		ptBuf = append(ptBuf, ` compact="1" compactData="1"`...)
	}
	if pt.Outline {
		ptBuf = append(ptBuf, ` outline="1" outlineData="1"`...)
	}
	ptBuf = append(ptBuf, `><location ref="`...)
	ptBuf = append(ptBuf, xlsxFormatRangeRef(loc)...)
	ptBuf = append(ptBuf, `" firstHeaderRow="1" firstDataRow="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(firstDataRow), 10)
	ptBuf = append(ptBuf, `" firstDataCol="1"/><pivotFields count="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(nFields), 10)
	ptBuf = append(ptBuf, `">`...)
	for fi := 0; fi < nFields; fi++ {
		var pf PivotField
		if fi < len(pt.Fields) {
			pf = pt.Fields[fi]
		}
		axis := ""
		switch strings.ToLower(strings.TrimSpace(pf.Axis)) {
		case "row", "axisrow":
			axis = "axisRow"
		case "col", "column", "axiscol":
			axis = "axisCol"
		case "page", "axispage":
			axis = "axisPage"
		case "data", "values", "axisvalues":
			axis = "axisValues"
		case "":
			if rowFieldSet[fi] {
				axis = "axisRow"
			} else if colFieldSet[fi] {
				axis = "axisCol"
			} else if pageFieldSet[fi] {
				axis = "axisPage"
			}
		}
		ptBuf = append(ptBuf, `<pivotField`...)
		if axis != "" && axis != "axisValues" {
			ptBuf = append(ptBuf, ` axis="`...)
			ptBuf = append(ptBuf, axis...)
			ptBuf = append(ptBuf, '"')
		} else if axis == "axisValues" && !dataFieldSet[fi] {
			ptBuf = append(ptBuf, ` axis="axisValues"`...)
		}
		if dataFieldSet[fi] || axis == "axisValues" {
			ptBuf = append(ptBuf, ` dataField="1"`...)
		}
		if pf.SortType != "" && !strings.EqualFold(pf.SortType, "manual") {
			ptBuf = append(ptBuf, ` sortType="`...)
			ptBuf = appendXMLEscaped(ptBuf, pf.SortType)
			ptBuf = append(ptBuf, '"')
		}
		if pf.SortByDataField != nil && *pf.SortByDataField >= 0 {
			ptBuf = append(ptBuf, ` rankBy="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(*pf.SortByDataField), 10)
			ptBuf = append(ptBuf, '"')
		}
		if pf.SubtotalTop != nil && !*pf.SubtotalTop {
			ptBuf = append(ptBuf, ` subtotalTop="0"`...)
		}
		if pf.ShowSubtotals != nil && !*pf.ShowSubtotals {
			ptBuf = append(ptBuf, ` defaultSubtotal="0"`...)
		}
		if pf.AutoShow {
			ptBuf = append(ptBuf, ` autoShow="1"`...)
		}
		ptBuf = append(ptBuf, ` showAll="0"`...)
		hasItems := axis != "" && axis != "axisValues"
		hasAutoSort := pf.SortByDataField != nil && *pf.SortByDataField >= 0 && (strings.EqualFold(pf.SortType, "ascending") || strings.EqualFold(pf.SortType, "descending"))
		if hasItems || hasAutoSort {
			ptBuf = append(ptBuf, '>')
			if hasItems {
				hiddenSet := make(map[string]bool, len(pf.HiddenItems))
				for _, hi := range pf.HiddenItems {
					hiddenSet[strings.ToLower(hi)] = true
				}
				itemCnt := len(fieldItems[fi]) + 1
				ptBuf = append(ptBuf, `<items count="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(itemCnt), 10)
				ptBuf = append(ptBuf, `">`...)
				for ii, sv := range fieldItems[fi] {
					ptBuf = append(ptBuf, `<item x="`...)
					ptBuf = strconv.AppendInt(ptBuf, int64(ii), 10)
					ptBuf = append(ptBuf, '"')
					label := sv.str
					if sv.isNum && label == "" {
						label = strconv.FormatFloat(sv.num, 'g', 15, 64)
					}
					if hiddenSet[strings.ToLower(label)] {
						ptBuf = append(ptBuf, ` h="1"`...)
					}
					ptBuf = append(ptBuf, `/>`...)
				}
				ptBuf = append(ptBuf, `<item t="default"/></items>`...)
			}
			if hasAutoSort {
				ptBuf = append(ptBuf, `<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(*pf.SortByDataField), 10)
				ptBuf = append(ptBuf, `"/></reference></references></pivotArea></autoSortScope>`...)
			}
			ptBuf = append(ptBuf, `</pivotField>`...)
		} else {
			ptBuf = append(ptBuf, `/>`...)
		}
	}
	ptBuf = append(ptBuf, `</pivotFields>`...)
	if len(pt.RowFields) > 0 {
		ptBuf = append(ptBuf, `<rowFields count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(pt.RowFields)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, rf := range pt.RowFields {
			ptBuf = append(ptBuf, `<field x="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(rf), 10)
			ptBuf = append(ptBuf, `"/>`...)
		}
		ptBuf = append(ptBuf, `</rowFields>`...)
	}
	if len(colFieldsOut) > 0 {
		ptBuf = append(ptBuf, `<colFields count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(colFieldsOut)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, cf := range colFieldsOut {
			ptBuf = append(ptBuf, `<field x="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(cf), 10)
			ptBuf = append(ptBuf, `"/>`...)
		}
		ptBuf = append(ptBuf, `</colFields>`...)
	}
	if len(pt.PageFields) > 0 {
		ptBuf = append(ptBuf, `<pageFields count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(pt.PageFields)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, pfIdx := range pt.PageFields {
			ptBuf = append(ptBuf, `<pageField fld="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(pfIdx), 10)
			ptBuf = append(ptBuf, `" hier="-1"`...)
			if wantVal, ok := pt.PageFilterValues[pfIdx]; ok && pfIdx >= 0 && pfIdx < nFields {
				for ii, sv := range fieldItems[pfIdx] {
					lbl := sv.str
					if sv.isNum && lbl == "" {
						lbl = strconv.FormatFloat(sv.num, 'g', 15, 64)
					}
					if strings.EqualFold(lbl, wantVal) {
						ptBuf = append(ptBuf, ` item="`...)
						ptBuf = strconv.AppendInt(ptBuf, int64(ii), 10)
						ptBuf = append(ptBuf, '"')
						break
					}
				}
			}
			ptBuf = append(ptBuf, `/>`...)
		}
		ptBuf = append(ptBuf, `</pageFields>`...)
	}
	if len(pt.DataFields) > 0 {
		ptBuf = append(ptBuf, `<dataFields count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(pt.DataFields)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, df := range pt.DataFields {
			ptBuf = append(ptBuf, `<dataField`...)
			if df.Name != "" {
				ptBuf = append(ptBuf, ` name="`...)
				ptBuf = xlsxAppendXStringXML(ptBuf, df.Name)
				ptBuf = append(ptBuf, '"')
			}
			ptBuf = append(ptBuf, ` fld="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(df.FieldIdx), 10)
			ptBuf = append(ptBuf, '"')
			if df.Subtotal != "" && !strings.EqualFold(df.Subtotal, "sum") {
				ptBuf = append(ptBuf, ` subtotal="`...)
				ptBuf = appendXMLEscaped(ptBuf, df.Subtotal)
				ptBuf = append(ptBuf, '"')
			}
			if df.ShowDataAs != "" && !strings.EqualFold(df.ShowDataAs, "normal") {
				ptBuf = append(ptBuf, ` showDataAs="`...)
				ptBuf = appendXMLEscaped(ptBuf, df.ShowDataAs)
				ptBuf = append(ptBuf, '"')
			}
			if df.BaseField != 0 {
				ptBuf = append(ptBuf, ` baseField="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(df.BaseField), 10)
				ptBuf = append(ptBuf, '"')
			}
			if df.BaseItem != 0 {
				ptBuf = append(ptBuf, ` baseItem="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(df.BaseItem), 10)
				ptBuf = append(ptBuf, '"')
			}
			if df.NumFmt != "" && sb != nil {
				nfID := sb.addNumFmt(df.NumFmt)
				ptBuf = append(ptBuf, ` numFmtId="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(nfID), 10)
				ptBuf = append(ptBuf, '"')
			}
			ptBuf = append(ptBuf, `/>`...)
		}
		ptBuf = append(ptBuf, `</dataFields>`...)
	}
	styleName := pt.StyleName
	if styleName == "" {
		styleName = "PivotStyleLight16"
	}
	ptBuf = append(ptBuf, `<pivotTableStyleInfo name="`...)
	ptBuf = appendXMLEscaped(ptBuf, styleName)
	ptBuf = append(ptBuf, `" showRowHeaders="`...)
	if pt.ShowRowHeaders {
		ptBuf = append(ptBuf, '1')
	} else {
		ptBuf = append(ptBuf, '0')
	}
	ptBuf = append(ptBuf, `" showColHeaders="`...)
	if pt.ShowColHeaders {
		ptBuf = append(ptBuf, '1')
	} else {
		ptBuf = append(ptBuf, '0')
	}
	ptBuf = append(ptBuf, `" showRowStripes="`...)
	if pt.ShowRowStripes {
		ptBuf = append(ptBuf, '1')
	} else {
		ptBuf = append(ptBuf, '0')
	}
	ptBuf = append(ptBuf, `" showColStripes="`...)
	if pt.ShowColStripes {
		ptBuf = append(ptBuf, '1')
	} else {
		ptBuf = append(ptBuf, '0')
	}
	ptBuf = append(ptBuf, `"/>`...)
	type pivotFilterOut struct {
		fld int
		flt PivotFilter
	}
	var allFilters []pivotFilterOut
	for fi := 0; fi < len(pt.Fields); fi++ {
		for _, flt := range pt.Fields[fi].Filters {
			if strings.TrimSpace(flt.Type) == "" {
				continue
			}
			allFilters = append(allFilters, pivotFilterOut{fld: fi, flt: flt})
		}
	}
	if len(allFilters) > 0 {
		ptBuf = append(ptBuf, `<filters count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(allFilters)), 10)
		ptBuf = append(ptBuf, `">`...)
		for idx, item := range allFilters {
			flt := item.flt
			ftLow := strings.ToLower(strings.TrimSpace(flt.Type))
			ptBuf = append(ptBuf, `<filter fld="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(item.fld), 10)
			ptBuf = append(ptBuf, `" type="`...)
			ptBuf = appendXMLEscaped(ptBuf, flt.Type)
			ptBuf = append(ptBuf, `" id="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(idx+1), 10)
			ptBuf = append(ptBuf, '"')
			if ftLow == "count" || ftLow == "percent" || ftLow == "sum" || strings.HasPrefix(ftLow, "value") {
				ptBuf = append(ptBuf, ` iMeasureFld="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(max(0, flt.DataFieldIdx)), 10)
				ptBuf = append(ptBuf, '"')
			}
			if flt.StringValue1 != "" {
				ptBuf = append(ptBuf, ` stringValue1="`...)
				ptBuf = xlsxAppendXStringXML(ptBuf, flt.StringValue1)
				ptBuf = append(ptBuf, '"')
			}
			if flt.StringValue2 != "" {
				ptBuf = append(ptBuf, ` stringValue2="`...)
				ptBuf = xlsxAppendXStringXML(ptBuf, flt.StringValue2)
				ptBuf = append(ptBuf, '"')
			}
			ptBuf = append(ptBuf, `><autoFilter ref="A1"><filterColumn colId="0">`...)
			switch ftLow {
			case "count", "percent", "sum":
				ptBuf = append(ptBuf, `<top10`...)
				if !flt.Top {
					ptBuf = append(ptBuf, ` top="0"`...)
				}
				if ftLow == "percent" {
					ptBuf = append(ptBuf, ` percent="1"`...)
				}
				ptBuf = append(ptBuf, ` val="`...)
				ptBuf = strconv.AppendFloat(ptBuf, flt.Value1, 'g', 15, 64)
				ptBuf = append(ptBuf, `"/>`...)
			case "valuebetween", "valuenotbetween":
				op1, op2 := "greaterThanOrEqual", "lessThanOrEqual"
				andAttr := ` and="1"`
				if ftLow == "valuenotbetween" {
					op1, op2 = "lessThan", "greaterThan"
					andAttr = ""
				}
				ptBuf = append(ptBuf, `<customFilters`...)
				ptBuf = append(ptBuf, andAttr...)
				ptBuf = append(ptBuf, `><customFilter operator="`...)
				ptBuf = append(ptBuf, op1...)
				ptBuf = append(ptBuf, `" val="`...)
				ptBuf = strconv.AppendFloat(ptBuf, flt.Value1, 'g', 15, 64)
				ptBuf = append(ptBuf, `"/><customFilter operator="`...)
				ptBuf = append(ptBuf, op2...)
				ptBuf = append(ptBuf, `" val="`...)
				ptBuf = strconv.AppendFloat(ptBuf, flt.Value2, 'g', 15, 64)
				ptBuf = append(ptBuf, `"/></customFilters>`...)
			default:
				if strings.HasPrefix(ftLow, "value") {
					op := "equal"
					switch ftLow {
					case "valuenotequal":
						op = "notEqual"
					case "valuegreaterthan":
						op = "greaterThan"
					case "valuegreaterthanorequal":
						op = "greaterThanOrEqual"
					case "valuelessthan":
						op = "lessThan"
					case "valuelessthanorequal":
						op = "lessThanOrEqual"
					}
					ptBuf = append(ptBuf, `<customFilters><customFilter operator="`...)
					ptBuf = append(ptBuf, op...)
					ptBuf = append(ptBuf, `" val="`...)
					ptBuf = strconv.AppendFloat(ptBuf, flt.Value1, 'g', 15, 64)
					ptBuf = append(ptBuf, `"/></customFilters>`...)
				} else {
					ptBuf = append(ptBuf, `<customFilters><customFilter val="`...)
					ptBuf = xlsxAppendXStringXML(ptBuf, flt.StringValue1)
					ptBuf = append(ptBuf, `"/>`...)
					if flt.StringValue2 != "" {
						ptBuf = append(ptBuf, `<customFilter val="`...)
						ptBuf = xlsxAppendXStringXML(ptBuf, flt.StringValue2)
						ptBuf = append(ptBuf, `"/>`...)
					}
					ptBuf = append(ptBuf, `</customFilters>`...)
				}
			}
			ptBuf = append(ptBuf, `</filterColumn></autoFilter></filter>`...)
		}
		ptBuf = append(ptBuf, `</filters>`...)
	}
	ptBuf = append(ptBuf, `</pivotTableDefinition>`...)
	return defBuf, recBuf, ptBuf, fieldLabels
}

// xlsxBuildSlicerXML 生成标准切片器定义部件xl/slicers/slicerN.xml
// 入参: sl 切片器定义, id 切片器1基编号
// 返回: []byte 切片器定义XML
func xlsxBuildSlicerXML(sl SheetSlicer, id int) []byte {
	name := sl.Name
	if name == "" {
		name = fmt.Sprintf("Slicer_%d", id)
	}
	cacheName := sl.CacheName
	if cacheName == "" {
		cacheName = fmt.Sprintf("SlicerCache_%d", id)
	}
	caption := sl.Caption
	if caption == "" {
		caption = name
	}
	var sBuf []byte
	sBuf = append(sBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	sBuf = append(sBuf, `<slicers xmlns="`+xlsxNSX14+`"><slicer name="`...)
	sBuf = xlsxAppendXStringXML(sBuf, name)
	sBuf = append(sBuf, `" cache="`...)
	sBuf = xlsxAppendXStringXML(sBuf, cacheName)
	sBuf = append(sBuf, `" caption="`...)
	sBuf = xlsxAppendXStringXML(sBuf, caption)
	sBuf = append(sBuf, '"')
	if sl.StartItem > 0 {
		sBuf = append(sBuf, ` startItem="`...)
		sBuf = strconv.AppendInt(sBuf, int64(sl.StartItem), 10)
		sBuf = append(sBuf, '"')
	}
	if sl.ColumnCount > 0 {
		sBuf = append(sBuf, ` columnCount="`...)
		sBuf = strconv.AppendInt(sBuf, int64(sl.ColumnCount), 10)
		sBuf = append(sBuf, '"')
	}
	if sl.ShowCaption != nil && !*sl.ShowCaption {
		sBuf = append(sBuf, ` showCaption="0"`...)
	}
	if sl.StyleName != "" {
		sBuf = append(sBuf, ` style="`...)
		sBuf = appendXMLEscaped(sBuf, sl.StyleName)
		sBuf = append(sBuf, '"')
	}
	rowH := sl.RowHeight
	if rowH <= 0 {
		rowH = 19.2
	}
	sBuf = append(sBuf, ` rowHeight="`...)
	sBuf = strconv.AppendInt(sBuf, int64(math.Round(rowH*emuPerPt)), 10)
	return append(sBuf, `"/></slicers>`...)
}

// xlsxBuildSlicerPivotCacheParts 为无现成透视缓存的表格或独立切片器生成配套pivotCacheDefinition与pivotCacheRecords部件
// 入参: srcSheet 源工作表名称, srcRef 源区域引用, fieldName 切片器字段名, items 共享项字符串列表, recRelID 记录关系ID
// 返回: []byte 缓存定义XML, []byte 缓存记录XML
func xlsxBuildSlicerPivotCacheParts(srcSheet, srcRef, fieldName string, items []string, recRelID string) ([]byte, []byte) {
	if srcSheet == "" {
		srcSheet = "Sheet1"
	}
	if srcRef == "" {
		srcRef = "A1:A1"
	}
	if fieldName == "" {
		fieldName = "Field1"
	}
	var defBuf []byte
	defBuf = append(defBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	defBuf = append(defBuf, `<pivotCacheDefinition xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`" r:id="`+recRelID+`" refreshedVersion="6" createdVersion="6" recordCount="`...)
	defBuf = strconv.AppendInt(defBuf, int64(len(items)), 10)
	defBuf = append(defBuf, `"><cacheSource type="worksheet"><worksheetSource ref="`...)
	defBuf = appendXMLEscaped(defBuf, srcRef)
	defBuf = append(defBuf, `" sheet="`...)
	defBuf = xlsxAppendXStringXML(defBuf, srcSheet)
	defBuf = append(defBuf, `"/></cacheSource><cacheFields count="1"><cacheField name="`...)
	defBuf = xlsxAppendXStringXML(defBuf, fieldName)
	defBuf = append(defBuf, `" numFmtId="0"><sharedItems count="`...)
	defBuf = strconv.AppendInt(defBuf, int64(len(items)), 10)
	defBuf = append(defBuf, `">`...)
	for _, it := range items {
		if it == "" {
			defBuf = append(defBuf, `<m/>`...)
		} else {
			defBuf = append(defBuf, `<s v="`...)
			defBuf = xlsxAppendXStringXML(defBuf, it)
			defBuf = append(defBuf, `"/>`...)
		}
	}
	defBuf = append(defBuf, `</sharedItems></cacheField></cacheFields></pivotCacheDefinition>`...)
	var recBuf []byte
	recBuf = append(recBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	recBuf = append(recBuf, `<pivotCacheRecords xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`" count="`...)
	recBuf = strconv.AppendInt(recBuf, int64(len(items)), 10)
	recBuf = append(recBuf, `">`...)
	for i := range items {
		recBuf = append(recBuf, `<r><x v="`...)
		recBuf = strconv.AppendInt(recBuf, int64(i), 10)
		recBuf = append(recBuf, `"/></r>`...)
	}
	recBuf = append(recBuf, `</pivotCacheRecords>`...)
	return defBuf, recBuf
}

// xlsxBuildSlicerCacheXML 生成符合MS-XLSX规范的切片器缓存部件xl/slicerCaches/slicerCacheN.xml
// 入参: sl 切片器定义, id 切片器1基编号, pivotCacheID 关联非零透视缓存ID, sharedItems 对应透视缓存共享项顺序表, pivotTabIDs 透视表名至1基sheetId映射, tableID 关联超级表ID(表格切片器时>0), tableColID 超级表1基列号
// 返回: []byte 切片器缓存XML
func xlsxBuildSlicerCacheXML(sl SheetSlicer, id, pivotCacheID int, sharedItems []string, pivotTabIDs map[string]int, tableID, tableColID int) []byte {
	name := sl.Name
	if name == "" {
		name = fmt.Sprintf("Slicer_%d", id)
	}
	cacheName := sl.CacheName
	if cacheName == "" {
		cacheName = fmt.Sprintf("SlicerCache_%d", id)
	}
	caption := sl.Caption
	if caption == "" {
		caption = name
	}
	srcField := sl.SourceField
	if srcField == "" {
		srcField = caption
	}
	if pivotCacheID <= 0 {
		pivotCacheID = 1
	}
	sharedIndex := make(map[string]int, len(sharedItems))
	for idx, sv := range sharedItems {
		low := strings.ToLower(sv)
		if _, exists := sharedIndex[low]; !exists {
			sharedIndex[low] = idx
		}
	}
	var cBuf []byte
	cBuf = append(cBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	cBuf = append(cBuf, `<slicerCacheDefinition xmlns="`+xlsxNSX14+`" name="`...)
	cBuf = xlsxAppendXStringXML(cBuf, cacheName)
	cBuf = append(cBuf, `" sourceName="`...)
	cBuf = xlsxAppendXStringXML(cBuf, srcField)
	cBuf = append(cBuf, `">`...)
	if len(sl.PivotNames) > 0 {
		cBuf = append(cBuf, `<pivotTables>`...)
		for _, pn := range sl.PivotNames {
			tabID := pivotTabIDs[strings.ToLower(pn)]
			if tabID <= 0 {
				tabID = 1
			}
			cBuf = append(cBuf, `<pivotTable tabId="`...)
			cBuf = strconv.AppendInt(cBuf, int64(tabID), 10)
			cBuf = append(cBuf, `" name="`...)
			cBuf = xlsxAppendXStringXML(cBuf, pn)
			cBuf = append(cBuf, `"/>`...)
		}
		cBuf = append(cBuf, `</pivotTables>`...)
	}
	cBuf = append(cBuf, `<data><tabular pivotCacheId="`...)
	cBuf = strconv.AppendInt(cBuf, int64(pivotCacheID), 10)
	cBuf = append(cBuf, `"><items count="`...)
	cBuf = strconv.AppendInt(cBuf, int64(len(sl.Items)), 10)
	cBuf = append(cBuf, `">`...)
	for i, it := range sl.Items {
		xIdx := i
		if mapped, ok := sharedIndex[strings.ToLower(it.Value)]; ok {
			xIdx = mapped
		}
		cBuf = append(cBuf, `<i x="`...)
		cBuf = strconv.AppendInt(cBuf, int64(xIdx), 10)
		cBuf = append(cBuf, `" s="`...)
		if it.Selected {
			cBuf = append(cBuf, '1')
		} else {
			cBuf = append(cBuf, '0')
		}
		cBuf = append(cBuf, `"/>`...)
	}
	cBuf = append(cBuf, `</items></tabular></data>`...)
	if sl.TableName != "" {
		tid := tableID
		if tid <= 0 {
			tid = 1
		}
		cid := tableColID
		if cid <= 0 {
			cid = 1
		}
		cBuf = append(cBuf, `<extLst><ext uri="`+xlsxExtURITableSlicer+`" xmlns:x15="`+xlsxNSX15+`"><x15:tableSlicerCache tableId="`...)
		cBuf = strconv.AppendInt(cBuf, int64(tid), 10)
		cBuf = append(cBuf, `" column="`...)
		cBuf = strconv.AppendInt(cBuf, int64(cid), 10)
		cBuf = append(cBuf, `"/></ext></extLst>`...)
	}
	return append(cBuf, `</slicerCacheDefinition>`...)
}

// xlsxBuildTimelineParts 生成标准时间线部件xl/timelines/timelineN.xml与缓存部件xl/timelineCaches/timelineCacheN.xml
// 入参: tl 时间线定义, id 时间线1基编号
// 返回: []byte 时间线定义XML, []byte 时间线缓存XML
func xlsxBuildTimelineParts(tl SheetTimeline, id int) ([]byte, []byte) {
	name := tl.Name
	if name == "" {
		name = fmt.Sprintf("Timeline_%d", id)
	}
	cacheName := tl.CacheName
	if cacheName == "" {
		cacheName = fmt.Sprintf("TimelineCache_%d", id)
	}
	var tBuf []byte
	tBuf = append(tBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	tBuf = append(tBuf, `<timelines xmlns="`+xlsxNSX15+`"><timeline name="`...)
	tBuf = xlsxAppendXStringXML(tBuf, name)
	tBuf = append(tBuf, `" cache="`...)
	tBuf = xlsxAppendXStringXML(tBuf, cacheName)
	tBuf = append(tBuf, '"')
	if tl.Caption != "" {
		tBuf = append(tBuf, ` caption="`...)
		tBuf = xlsxAppendXStringXML(tBuf, tl.Caption)
		tBuf = append(tBuf, '"')
	}
	if tl.StyleName != "" {
		tBuf = append(tBuf, ` style="`...)
		tBuf = appendXMLEscaped(tBuf, tl.StyleName)
		tBuf = append(tBuf, '"')
	}
	tBuf = append(tBuf, ` level="`...)
	tBuf = strconv.AppendInt(tBuf, int64(tl.Level), 10)
	tBuf = append(tBuf, '"')
	if tl.ShowHeader != nil && !*tl.ShowHeader {
		tBuf = append(tBuf, ` showHeader="0"`...)
	}
	if tl.ShowSelectionLabel != nil && !*tl.ShowSelectionLabel {
		tBuf = append(tBuf, ` showSelectionLabel="0"`...)
	}
	if tl.ShowTimeLevel != nil && !*tl.ShowTimeLevel {
		tBuf = append(tBuf, ` showTimeLevel="0"`...)
	}
	if tl.ShowHorizontalScrollbar != nil && !*tl.ShowHorizontalScrollbar {
		tBuf = append(tBuf, ` showHorizontalScrollbar="0"`...)
	}
	tBuf = append(tBuf, `/></timelines>`...)
	var cBuf []byte
	cBuf = append(cBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	cBuf = append(cBuf, `<timelineCacheDefinition xmlns="`+xlsxNSX15+`" name="`...)
	cBuf = xlsxAppendXStringXML(cBuf, cacheName)
	cBuf = append(cBuf, `" sourceName="`...)
	srcName := tl.SourceName
	if srcName == "" {
		srcName = tl.Caption
	}
	cBuf = xlsxAppendXStringXML(cBuf, srcName)
	cBuf = append(cBuf, `"><state>`...)
	if tl.SelectionStart != "" || tl.SelectionEnd != "" {
		cBuf = append(cBuf, `<selection startDate="`...)
		cBuf = appendXMLEscaped(cBuf, tl.SelectionStart)
		cBuf = append(cBuf, `" endDate="`...)
		cBuf = appendXMLEscaped(cBuf, tl.SelectionEnd)
		cBuf = append(cBuf, `"/>`...)
	}
	cBuf = append(cBuf, `</state></timelineCacheDefinition>`...)
	return tBuf, cBuf
}

// xlsxBuildCtrlPropXML 生成传统表单控件属性部件xl/ctrlProps/ctrlPropN.xml
// 入参: fc 表单控件定义
// 返回: []byte ctrlPropN.xml字节切片
func xlsxBuildCtrlPropXML(fc SheetFormControl) []byte {
	objType := fc.ObjectType
	if objType == "" {
		objType = "CheckBox"
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<formControlPr xmlns="`+xlsxNSX14+`" objectType="`...)
	buf = appendXMLEscaped(buf, objType)
	buf = append(buf, '"')
	if fc.Checked {
		buf = append(buf, ` checked="Checked"`...)
	} else if fc.Mixed {
		buf = append(buf, ` checked="Mixed"`...)
	}
	if fc.LinkedCell != "" {
		buf = append(buf, ` fmlaLink="`...)
		buf = xlsxAppendXStringXML(buf, fc.LinkedCell)
		buf = append(buf, '"')
	}
	if fc.InputRange != "" {
		buf = append(buf, ` fmlaRange="`...)
		buf = xlsxAppendXStringXML(buf, fc.InputRange)
		buf = append(buf, '"')
	}
	if fc.Min != 0 {
		buf = append(buf, ` min="`...)
		buf = strconv.AppendInt(buf, int64(fc.Min), 10)
		buf = append(buf, '"')
	}
	if fc.Max != 0 {
		buf = append(buf, ` max="`...)
		buf = strconv.AppendInt(buf, int64(fc.Max), 10)
		buf = append(buf, '"')
	}
	if fc.Inc != 0 {
		buf = append(buf, ` inc="`...)
		buf = strconv.AppendInt(buf, int64(fc.Inc), 10)
		buf = append(buf, '"')
	}
	if fc.Page != 0 {
		buf = append(buf, ` page="`...)
		buf = strconv.AppendInt(buf, int64(fc.Page), 10)
		buf = append(buf, '"')
	}
	if fc.Val != 0 {
		buf = append(buf, ` val="`...)
		buf = strconv.AppendInt(buf, int64(fc.Val), 10)
		buf = append(buf, '"')
	}
	if fc.DropLines > 0 {
		buf = append(buf, ` dropLines="`...)
		buf = strconv.AppendInt(buf, int64(fc.DropLines), 10)
		buf = append(buf, '"')
	}
	if fc.SelectedIndex > 0 {
		buf = append(buf, ` sel="`...)
		buf = strconv.AppendInt(buf, int64(fc.SelectedIndex), 10)
		buf = append(buf, '"')
	}
	if fc.Disabled {
		buf = append(buf, ` disabled="1"`...)
	}
	if fc.Locked {
		buf = append(buf, ` lockText="1"`...)
	}
	return append(buf, `/>`...)
}

// xlsxExtractOrigWorkbookRefs 从原始OPC工作簿XML与关系中提取保留的透视缓存与外部链接映射以便增量回存保真
// 入参: pkg 原始OPC包, wbPath 原工作簿部件路径
// 返回: []xlsxPivotCacheWriteRef 原透视缓存列表(rid中临时存放相对目标), []string 原外部链接相对目标切片
func xlsxExtractOrigWorkbookRefs(pkg *opcPackage, wbPath string) ([]xlsxPivotCacheWriteRef, []string) {
	if pkg == nil || wbPath == "" {
		return nil, nil
	}
	data, err := pkg.readPart(wbPath)
	if err != nil {
		return nil, nil
	}
	rels, _ := pkg.relsFor(wbPath)
	var pcs []xlsxPivotCacheWriteRef
	var extTargets []string
	sc := newXMLStreamScanner(bytes.NewReader(data))
	for sc.next() {
		ev := sc.event()
		if ev != xmlStart && ev != xmlSelfClose {
			continue
		}
		if sc.isLocal("pivotCache") {
			cid, _ := strconv.Atoi(sc.attrValue("cacheId"))
			rid := sc.attrValue("id")
			if rel, ok := rels[rid]; ok && rel.Target != "" {
				pcs = append(pcs, xlsxPivotCacheWriteRef{cacheID: cid, rid: rel.Target})
			}
		} else if sc.isLocal("externalReference") {
			rid := sc.attrValue("id")
			if rel, ok := rels[rid]; ok && rel.Target != "" {
				extTargets = append(extTargets, rel.Target)
			}
		}
	}
	return pcs, extTargets
}

// xlsxBuildDrawingXML 生成符合SpreadsheetDrawing规范的工作表图片（支持SVG+PNG双存）、矢量形状、原生/ChartEx图表、切片器与时间线锚点XML
// 入参: images 锚定图片切片, imgRIDs 图片关系ID切片, shapes 锚定形状切片, charts 锚定图表切片, chartRIDs 图表关系ID切片, chartIsEx 对应ChartEx标志切片, chartFallbackRIDs ChartEx等价经典回退图表关系ID切片, slicers 锚定切片器切片, timelines 锚定时间线切片
// 返回: []byte 工作表绘图XML字节切片
func xlsxBuildDrawingXML(images []SheetImage, imgRIDs []xlsxDrawImageRIDs, shapes []SheetShape, charts []SheetChart, chartRIDs []string, chartIsEx []bool, chartFallbackRIDs []string, slicers []SheetSlicer, timelines []SheetTimeline) []byte {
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
		buf = appendDML3DXML(buf, sh.Scene3D, sh.Shape3D)
		buf = append(buf, `</xdr:spPr>`...)
		if sh.Text != "" || sh.MathFormula != nil || sh.WordArtPreset != "" {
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
			if sh.WordArtPreset != "" {
				buf = append(buf, `><a:prstTxWarp prst="`...)
				buf = appendXMLEscaped(buf, sh.WordArtPreset)
				buf = append(buf, `">`...)
				if len(sh.WordArtAdjusts) > 0 {
					buf = append(buf, `<a:avLst>`...)
					adjKeys := make([]string, 0, len(sh.WordArtAdjusts))
					for ak := range sh.WordArtAdjusts {
						adjKeys = append(adjKeys, ak)
					}
					sort.Strings(adjKeys)
					for _, ak := range adjKeys {
						buf = append(buf, `<a:gd name="`...)
						buf = appendXMLEscaped(buf, ak)
						buf = append(buf, `" fmla="val `...)
						buf = strconv.AppendInt(buf, int64(math.Round(sh.WordArtAdjusts[ak])), 10)
						buf = append(buf, `"/>`...)
					}
					buf = append(buf, `</a:avLst>`...)
				} else {
					buf = append(buf, `<a:avLst/>`...)
				}
				buf = append(buf, `</a:prstTxWarp></a:bodyPr><a:lstStyle/>`...)
			} else {
				buf = append(buf, `/><a:lstStyle/>`...)
			}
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
			if sh.MathFormula != nil {
				if mBytes, merr := sh.MathFormula.MarshalXMLBytes(); merr == nil && len(mBytes) > 0 {
					mStr := strings.TrimSpace(string(mBytes))
					if strings.HasPrefix(mStr, "<?xml") {
						if endDecl := strings.Index(mStr, "?>"); endDecl >= 0 {
							mStr = strings.TrimSpace(mStr[endDecl+2:])
						}
					}
					buf = append(buf, `<a:p>`...)
					if algn != "" {
						buf = append(buf, `<a:pPr algn="`+algn+`"/>`...)
					}
					buf = append(buf, `<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">`...)
					buf = append(buf, mStr...)
					buf = append(buf, `</a14:m></a:p>`...)
				}
			}
			if sh.Text != "" || sh.MathFormula == nil {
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
		fbRID := ""
		if i < len(chartFallbackRIDs) {
			fbRID = chartFallbackRIDs[i]
		}
		buf = xlsxAppendDrawingChartGraphicXML(buf, objID, name, rid, isEx, fbRID, cx, cy)
		objID++
		buf = append(buf, `<xdr:clientData/>`...)
		buf = append(buf, closeTag...)
	}
	for i, sl := range slicers {
		w, h := sl.Width, sl.Height
		if w <= 0 && sl.ToCol <= sl.FromCol {
			w = 144
		}
		if h <= 0 && sl.ToRow <= sl.FromRow {
			h = 190
		}
		closeTag, cx, cy := writeAnchorStart(sl.Absolute, sl.OneCell, sl.FromCol, sl.FromRow, sl.FromColOff, sl.FromRowOff, sl.ToCol, sl.ToRow, sl.ToColOff, sl.ToRowOff, w, h, sl.AbsX, sl.AbsY)
		name := sl.Name
		if name == "" {
			name = fmt.Sprintf("Slicer_%d", i+1)
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`"><mc:Choice xmlns:sle14="`+xlsxNSSlicerDraw+`" Requires="sle14"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		objID++
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, `"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="`+xlsxNSSlicerDraw+`"><sle:slicer xmlns:sle="`+xlsxNSSlicerDraw+`" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, `"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/>`...)
		buf = append(buf, closeTag...)
	}
	for i, tl := range timelines {
		w, h := tl.Width, tl.Height
		if w <= 0 && tl.ToCol <= tl.FromCol {
			w = 240
		}
		if h <= 0 && tl.ToRow <= tl.FromRow {
			h = 96
		}
		closeTag, cx, cy := writeAnchorStart(tl.Absolute, tl.OneCell, tl.FromCol, tl.FromRow, tl.FromColOff, tl.FromRowOff, tl.ToCol, tl.ToRow, tl.ToColOff, tl.ToRowOff, w, h, tl.AbsX, tl.AbsY)
		name := tl.Name
		if name == "" {
			name = fmt.Sprintf("Timeline_%d", i+1)
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`"><mc:Choice xmlns:tle15="`+xlsxNSTimelineDraw+`" Requires="tle15"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		objID++
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, `"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="`+xlsxNSTimelineDraw+`"><tle:timeline xmlns:tle="`+xlsxNSTimelineDraw+`" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, `"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/>`...)
		buf = append(buf, closeTag...)
	}
	buf = append(buf, `</xdr:wsDr>`...)
	return buf
}

// xlsxBuildCommentVML 生成与Excel批注配套的经典VML批注框宿主部件XML
// 入参: comments 工作表传统批注切片
// 返回: []byte 批注框VML部件XML字节切片
func xlsxBuildCommentVML(comments []SheetComment) []byte {
	return xlsxBuildVMLWithControls(comments, nil, 0)
}

// xlsxBuildVMLWithControls 在同一VML部件中协同生成传统批注框与传统表单控件形状而不互斥
// 入参: comments 工作表传统批注切片, controls 工作表传统表单控件切片, ctrlShapeIDStart 表单控件VML形状ID起始编号（<=0时自动顺延）
// 返回: []byte 合并VML部件XML字节切片
func xlsxBuildVMLWithControls(comments []SheetComment, controls []SheetFormControl, ctrlShapeIDStart int) []byte {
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
	if len(controls) > 0 {
		buf = append(buf, `<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>`...)
	}
	vmlShapeID := 1025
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
		buf = strconv.AppendInt(buf, int64(vmlShapeID), 10)
		vmlShapeID++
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
	if ctrlShapeIDStart > vmlShapeID {
		vmlShapeID = ctrlShapeIDStart
	}
	for idx, fc := range controls {
		c1 := max(fc.FromCol, 0)
		c1Off := int(math.Round(fc.FromColOff * 96.0 / 72.0))
		r1 := max(fc.FromRow, 0)
		r1Off := int(math.Round(fc.FromRowOff * 96.0 / 72.0))
		c2 := max(fc.ToCol, c1+1)
		c2Off := int(math.Round(fc.ToColOff * 96.0 / 72.0))
		r2 := max(fc.ToRow, r1+1)
		r2Off := int(math.Round(fc.ToRowOff * 96.0 / 72.0))
		objType := fc.ObjectType
		if objType == "" {
			objType = "Checkbox"
		}
		buf = append(buf, `<v:shape id="_x0000_s`...)
		buf = strconv.AppendInt(buf, int64(vmlShapeID), 10)
		vmlShapeID++
		buf = append(buf, `" type="#_x0000_t201" style="position:absolute;margin-left:0;margin-top:0;width:72pt;height:18pt;z-index:`...)
		buf = strconv.AppendInt(buf, int64(len(sorted)+idx+1), 10)
		buf = append(buf, `" filled="f" stroked="f"><v:textbox style="mso-direction-alt:auto"><div style="text-align:left">`...)
		buf = appendXMLEscaped(buf, fc.Text)
		buf = append(buf, `</div></v:textbox><x:ClientData ObjectType="`...)
		buf = appendXMLEscaped(buf, objType)
		buf = append(buf, `"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>`...)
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
		buf = append(buf, `</x:Anchor>`...)
		if fc.PrintObject != nil && !*fc.PrintObject {
			buf = append(buf, `<x:PrintObject>False</x:PrintObject>`...)
		}
		if fc.Checked {
			buf = append(buf, `<x:Checked>1</x:Checked>`...)
		} else if fc.Mixed {
			buf = append(buf, `<x:Checked>2</x:Checked>`...)
		}
		if fc.LinkedCell != "" {
			buf = append(buf, `<x:FmlaLink>`...)
			buf = xlsxAppendXStringXML(buf, fc.LinkedCell)
			buf = append(buf, `</x:FmlaLink>`...)
		}
		if fc.InputRange != "" {
			buf = append(buf, `<x:FmlaRange>`...)
			buf = xlsxAppendXStringXML(buf, fc.InputRange)
			buf = append(buf, `</x:FmlaRange>`...)
		}
		if fc.Macro != "" {
			buf = append(buf, `<x:FmlaMacro>`...)
			buf = xlsxAppendXStringXML(buf, fc.Macro)
			buf = append(buf, `</x:FmlaMacro>`...)
		}
		if fc.Min != 0 {
			buf = append(buf, `<x:Min>`...)
			buf = strconv.AppendInt(buf, int64(fc.Min), 10)
			buf = append(buf, `</x:Min>`...)
		}
		if fc.Max != 0 {
			buf = append(buf, `<x:Max>`...)
			buf = strconv.AppendInt(buf, int64(fc.Max), 10)
			buf = append(buf, `</x:Max>`...)
		}
		if fc.Inc != 0 {
			buf = append(buf, `<x:Inc>`...)
			buf = strconv.AppendInt(buf, int64(fc.Inc), 10)
			buf = append(buf, `</x:Inc>`...)
		}
		if fc.Page != 0 {
			buf = append(buf, `<x:Page>`...)
			buf = strconv.AppendInt(buf, int64(fc.Page), 10)
			buf = append(buf, `</x:Page>`...)
		}
		if fc.Val != 0 {
			buf = append(buf, `<x:Val>`...)
			buf = strconv.AppendInt(buf, int64(fc.Val), 10)
			buf = append(buf, `</x:Val>`...)
		}
		if fc.DropLines > 0 {
			buf = append(buf, `<x:DropLines>`...)
			buf = strconv.AppendInt(buf, int64(fc.DropLines), 10)
			buf = append(buf, `</x:DropLines>`...)
		}
		if fc.SelectedIndex > 0 {
			buf = append(buf, `<x:Sel>`...)
			buf = strconv.AppendInt(buf, int64(fc.SelectedIndex), 10)
			buf = append(buf, `</x:Sel>`...)
		}
		buf = append(buf, `</x:ClientData></v:shape>`...)
	}
	return append(buf, `</xml>`...)
}

// xlsxMergePreservedPartRelsTo 从源OPC包指定源部件路径读取非受管保留关系并合并写入目标部件的.rels（支持删移工作表后重排路径）
// 入参: opc 目标OPC写出器, srcPkg 源OPC容器包, srcPartName 原工作表部件路径, dstPartName 目标工作表部件路径, skipRelTypes 需过滤的受管关系类型集合
// 返回: error 读取源关系错误
func xlsxMergePreservedPartRelsTo(opc *opcWriter, srcPkg *opcPackage, srcPartName, dstPartName string, skipRelTypes map[string]bool) error {
	if opc == nil || srcPkg == nil || srcPartName == "" || dstPartName == "" {
		return nil
	}
	srcClean := cleanOPCPartPath(srcPartName)
	dstClean := cleanOPCPartPath(dstPartName)
	srcRels, err := srcPkg.partRelsList(srcClean)
	if err != nil || len(srcRels) == 0 {
		return err
	}
	dst := opc.partRels[dstClean]
	usedIDs := make(map[string]bool, len(dst)+len(srcRels))
	seenKeys := make(map[string]bool, len(dst)+len(srcRels))
	for _, r := range dst {
		if r.ID != "" {
			usedIDs[r.ID] = true
		}
		seenKeys[opcRelDedupKey(srcPkg, dstClean, r)] = true
	}
	nextRID := func() string {
		for i := 1; ; i++ {
			id := "rId" + strconv.Itoa(i)
			if !usedIDs[id] {
				usedIDs[id] = true
				return id
			}
		}
	}
	srcDir := path.Dir(srcClean)
	dstDir := path.Dir(dstClean)
	for _, r := range srcRels {
		if isOPCSignatureRel(srcPkg, srcClean, r) {
			continue
		}
		if opcRelMatchesSet(r.Type, skipRelTypes) {
			continue
		}
		rel := r
		if !strings.EqualFold(rel.TargetMode, "External") && rel.Target != "" && !strings.HasPrefix(rel.Target, "/") && srcDir != dstDir {
			absTarget := srcPkg.resolveTarget(srcClean, rel.Target)
			if absTarget != "" {
				rel.Target = xlsxRelPathBetween(dstDir, absTarget)
			}
		}
		key := opcRelDedupKey(srcPkg, dstClean, rel)
		if seenKeys[key] {
			continue
		}
		id := rel.ID
		if id == "" || usedIDs[id] {
			id = nextRID()
		} else {
			usedIDs[id] = true
		}
		seenKeys[key] = true
		dst = append(dst, opcRel{
			ID:         id,
			Type:       rel.Type,
			Target:     rel.Target,
			TargetMode: rel.TargetMode,
		})
	}
	opc.partRels[dstClean] = dst
	return nil
}

// xlsxRelPathBetween 计算从源部件目录到目标部件路径的OPC正斜杠相对路径
// 入参: fromDir 源部件所在目录, targetPath 目标部件规范路径
// 返回: string 相对路径字符串
func xlsxRelPathBetween(fromDir, targetPath string) string {
	fromParts := strings.Split(strings.Trim(fromDir, "/"), "/")
	if fromDir == "" || fromDir == "." {
		fromParts = nil
	}
	toParts := strings.Split(strings.Trim(targetPath, "/"), "/")
	common := 0
	for common < len(fromParts) && common < len(toParts) && fromParts[common] == toParts[common] {
		common++
	}
	var segs []string
	for i := common; i < len(fromParts); i++ {
		segs = append(segs, "..")
	}
	segs = append(segs, toParts[common:]...)
	return strings.Join(segs, "/")
}

// xlsxExternalLinksEqual 深度比较两组工作簿外部链接清单与缓存单元格是否完全一致
// 入参: a 外部链接切片A, b 外部链接切片B
// 返回: bool 两者是否等价
func xlsxExternalLinksEqual(a, b []WorkbookExternalLink) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i].Target != b[i].Target || len(a[i].Sheets) != len(b[i].Sheets) {
			return false
		}
		for si := range a[i].Sheets {
			sa, sb := a[i].Sheets[si], b[i].Sheets[si]
			if sa.Name != sb.Name || len(sa.Cells) != len(sb.Cells) {
				return false
			}
			for r, colsA := range sa.Cells {
				colsB, ok := sb.Cells[r]
				if !ok || len(colsA) != len(colsB) {
					return false
				}
				for c, ca := range colsA {
					cb, cok := colsB[c]
					if !cok || ca.Type != cb.Type || ca.Raw != cb.Raw || ca.Text != cb.Text {
						return false
					}
				}
			}
		}
	}
	return true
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
			if strings.HasPrefix(low, "xl/worksheets/") || strings.HasPrefix(low, "xl/chartsheets/") || strings.HasPrefix(low, "xl/drawings/") || strings.HasPrefix(low, "xl/charts/") || strings.HasPrefix(low, "xl/tables/") || strings.HasPrefix(low, "xl/comments") || strings.HasPrefix(low, "xl/threadedcomments/") || strings.HasPrefix(low, "xl/slicers/") || strings.HasPrefix(low, "xl/slicercaches/") || strings.HasPrefix(low, "xl/timelines/") || strings.HasPrefix(low, "xl/timelinecaches/") || strings.HasPrefix(low, "xl/ctrlprops/") {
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
	sb.namedStyles = wb.NamedStyles
	sb.customTableStyles = wb.CustomTableStyles
	sb.indexedColors = wb.IndexedColors
	wbMDW := xlsxMeasureMDW(nil, wb.NormalFontFamily, wb.NormalFontSize)
	var mediaSrcPkg *opcPackage
	if preserve {
		mediaSrcPkg = wb.srcPkg
	}
	mediaPool := xlsxNewMediaPool(mediaSrcPkg)
	richItemIdx := make(map[string]int)
	drawingSeq := 0
	chartSeq := 0
	chartExSeq := 0
	chartStyleSeq := 0
	tableSeq := 0
	pivotSeq := 0
	slicerSeq := 0
	timelineSeq := 0
	ctrlPropSeq := 0
	customPropSeq := 0
	commentSeq := 0
	vmlSeq := 0
	wsSeq := 0
	csSeq := 0
	tcSeq := 0
	hasDynamicArray := false
	hasManagedPivots := false
	for _, sh := range sheets {
		if sh != nil && len(sh.PivotTables) > 0 {
			hasManagedPivots = true
			break
		}
	}
	if preserve && hasManagedPivots {
		for _, part := range wb.srcPkg.listParts() {
			low := normalizeOPCPartName(part)
			if strings.HasPrefix(low, "xl/pivottables/") || strings.HasPrefix(low, "xl/pivotcache/") {
				managedParts[low] = true
			}
		}
	}
	var origPivotCaches []xlsxPivotCacheWriteRef
	var origExtLinkTargets []string
	if preserve {
		origPivotCaches, origExtLinkTargets = xlsxExtractOrigWorkbookRefs(wb.srcPkg, srcWBPath)
	}
	usedCacheIDs := make(map[int]bool)
	if preserve && !hasManagedPivots {
		for _, opcRef := range origPivotCaches {
			if opcRef.cacheID > 0 {
				usedCacheIDs[opcRef.cacheID] = true
			}
		}
	}
	allocCacheID := func(preferred int) int {
		if preferred > 0 && !usedCacheIDs[preferred] {
			usedCacheIDs[preferred] = true
			return preferred
		}
		cid := 1
		for usedCacheIDs[cid] {
			cid++
		}
		usedCacheIDs[cid] = true
		return cid
	}
	type xlsxPivotBuiltMeta struct {
		cacheID     int
		tabID       int
		fieldLabels map[string][]string
	}
	type xlsxTableBuiltMeta struct {
		id    int
		sheet *Sheet
		tbl   SheetTable
	}
	type xlsxPendingSlicer struct {
		id    int
		sl    SheetSlicer
		sheet *Sheet
	}
	pivotByName := make(map[string]xlsxPivotBuiltMeta)
	tableByName := make(map[string]xlsxTableBuiltMeta)
	var pendingSlicers []xlsxPendingSlicer
	var richItems []xlsxRichImageWriteItem
	var wpsItems []xlsxWPSCellImageWriteItem
	wpsHashByID := make(map[string][32]byte)
	wpsAnonByHash := make(map[[32]byte]string)
	wpsPairID := make(map[string]string)
	var generatedPivotCaches []xlsxPivotCacheWriteRef
	var slicerCacheTargets []string
	var timelineCacheTargets []string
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
			linkRIDs:        make(map[xlsxMergeKey]string),
			cellVMs:         make(map[xlsxMergeKey]int),
			cellCMs:         make(map[xlsxMergeKey]int),
			wpsCellImageIDs: make(map[xlsxMergeKey]string),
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
					mediaPart, _, relSub, ext, mime, isNew := mediaPool.alloc(img.Data, img.Format)
					if isNew {
						opc.setDefaultContentType(ext, mime)
						opc.addPart(mediaPart, "", img.Data)
					}
					rid := "rId" + strconv.Itoa(idxK+1)
					hfRIDs[k] = rid
					opc.addPartRel(hfVMLPart, rid, relTypeImage, relSub)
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
				chartFallbackRIDs := make([]string, len(validCharts))
				nextCSDrawRID := 1
				allocCSDrawRID := func() string {
					id := "rId" + strconv.Itoa(nextCSDrawRID)
					nextCSDrawRID++
					return id
				}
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
					rid := allocCSDrawRID()
					chartRIDs[j] = rid
					opc.addPartRel(drawPart, rid, relType, fmt.Sprintf("../charts/%s%d.xml", prefix, seq))
					if isEx {
						if fbChart := chartBuildExFallbackChart(sc.Chart); fbChart != nil {
							chartSeq++
							fbPart := fmt.Sprintf("xl/charts/chart%d.xml", chartSeq)
							opc.addPart(fbPart, chartContentType, buildChartSpaceXML(fbChart))
							fbRID := allocCSDrawRID()
							chartFallbackRIDs[j] = fbRID
							opc.addPartRel(drawPart, fbRID, relTypeChart, fmt.Sprintf("../charts/chart%d.xml", chartSeq))
						}
					}
				}
				opc.addPart(drawPart, xlsxCTDrawing, xlsxBuildChartSheetDrawingXML(validCharts, chartRIDs, chartIsEx, chartFallbackRIDs))
			}
			opc.addPart(sheetPart, sheetCT, xlsxBuildChartSheetXML(sh, i, activeSheet, sRels.drawingRID, sRels.legacyDrawingHFRID))
			if preserve && sh.srcPartPath != "" {
				if err := xlsxMergePreservedPartRelsTo(opc, wb.srcPkg, sh.srcPartPath, sheetPart, xlsxSkipChartSheetRels); err != nil {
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
		if len(validImgs) > 0 || len(sh.Shapes) > 0 || len(validCharts) > 0 || len(sh.Slicers) > 0 || len(sh.Timelines) > 0 {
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
				ext, _ := normalizeImageExtAndCT(img.Data, img.Format)
				if ext == "svg" {
					pngPart, _, pngRel, pngExt, pngMime, pngNew := mediaPool.alloc(xlsxFallbackPNG, "png")
					if pngNew {
						opc.setDefaultContentType(pngExt, pngMime)
						opc.addPart(pngPart, "", xlsxFallbackPNG)
					}
					mainRID := allocDrawRID()
					opc.addPartRel(drawPart, mainRID, relTypeImage, pngRel)
					svgPart, _, svgRel, svgExt, svgMime, svgNew := mediaPool.alloc(img.Data, "svg")
					if svgNew {
						opc.setDefaultContentType(svgExt, svgMime)
						opc.addPart(svgPart, "", img.Data)
					}
					svgRID := allocDrawRID()
					opc.addPartRel(drawPart, svgRID, relTypeImage, svgRel)
					imgRIDs[j] = xlsxDrawImageRIDs{mainRID: mainRID, svgRID: svgRID}
					continue
				}
				mediaPart, _, relSub, mExt, mMime, isNew := mediaPool.alloc(img.Data, img.Format)
				if isNew {
					opc.setDefaultContentType(mExt, mMime)
					opc.addPart(mediaPart, "", img.Data)
				}
				rid := allocDrawRID()
				imgRIDs[j] = xlsxDrawImageRIDs{mainRID: rid}
				opc.addPartRel(drawPart, rid, relTypeImage, relSub)
			}
			chartRIDs := make([]string, len(validCharts))
			chartIsEx := make([]bool, len(validCharts))
			chartFallbackRIDs := make([]string, len(validCharts))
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
				if isEx {
					if fbChart := chartBuildExFallbackChart(sc.Chart); fbChart != nil {
						chartSeq++
						fbPart := fmt.Sprintf("xl/charts/chart%d.xml", chartSeq)
						opc.addPart(fbPart, chartContentType, buildChartSpaceXML(fbChart))
						fbRID := allocDrawRID()
						chartFallbackRIDs[j] = fbRID
						opc.addPartRel(drawPart, fbRID, relTypeChart, fmt.Sprintf("../charts/chart%d.xml", chartSeq))
					}
				}
			}
			opc.addPart(drawPart, xlsxCTDrawing, xlsxBuildDrawingXML(validImgs, imgRIDs, sh.Shapes, validCharts, chartRIDs, chartIsEx, chartFallbackRIDs, sh.Slicers, sh.Timelines))
		}
		if len(sh.BackgroundImage) > 0 {
			mediaPart, _, relSub, ext, mime, isNew := mediaPool.alloc(sh.BackgroundImage, sh.BackgroundFormat)
			if isNew {
				opc.setDefaultContentType(ext, mime)
				opc.addPart(mediaPart, "", sh.BackgroundImage)
			}
			sRels.bgPicRID = allocSheetRID()
			opc.addPartRel(sheetPart, sRels.bgPicRID, relTypeImage, relSub)
		}
		for _, tbl := range sh.Tables {
			tableSeq++
			tblPart := fmt.Sprintf("xl/tables/table%d.xml", tableSeq)
			rid := allocSheetRID()
			sRels.tableRIDs = append(sRels.tableRIDs, rid)
			opc.addPartRel(sheetPart, rid, relTypeTable, fmt.Sprintf("../tables/table%d.xml", tableSeq))
			opc.addPart(tblPart, xlsxCTTable, xlsxBuildTableXML(tbl, tableSeq))
			tName := tbl.Name
			if tName == "" {
				tName = "Table" + strconv.Itoa(tableSeq)
			}
			tableByName[strings.ToLower(tName)] = xlsxTableBuiltMeta{id: tableSeq, sheet: sh, tbl: tbl}
			if tbl.DisplayName != "" {
				tableByName[strings.ToLower(tbl.DisplayName)] = xlsxTableBuiltMeta{id: tableSeq, sheet: sh, tbl: tbl}
			}
		}
		for _, pt := range sh.PivotTables {
			pivotSeq++
			cacheID := allocCacheID(pt.CacheID)
			cacheDefPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", pivotSeq)
			cacheRecPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", pivotSeq)
			ptPart := fmt.Sprintf("xl/pivotTables/pivotTable%d.xml", pivotSeq)
			defXML, recXML, ptXML, fieldLabels := xlsxBuildPivotParts(wb, pt, cacheID, "rId1", sb)
			opc.addPart(cacheDefPart, xlsxCTPivotCacheDef, defXML)
			opc.addPart(cacheRecPart, xlsxCTPivotCacheRecords, recXML)
			opc.addPartRel(cacheDefPart, "rId1", xlsxRelPivotCacheRecords, fmt.Sprintf("pivotCacheRecords%d.xml", pivotSeq))
			opc.addPart(ptPart, xlsxCTPivotTable, ptXML)
			opc.addPartRel(ptPart, "rId1", xlsxRelPivotCacheDef, fmt.Sprintf("../pivotCache/pivotCacheDefinition%d.xml", pivotSeq))
			rid := allocSheetRID()
			opc.addPartRel(sheetPart, rid, xlsxRelPivotTable, fmt.Sprintf("../pivotTables/pivotTable%d.xml", pivotSeq))
			generatedPivotCaches = append(generatedPivotCaches, xlsxPivotCacheWriteRef{
				cacheID: cacheID,
				rid:     fmt.Sprintf("pivotCache/pivotCacheDefinition%d.xml", pivotSeq),
			})
			ptName := pt.Name
			if ptName == "" {
				ptName = fmt.Sprintf("PivotTable%d", cacheID)
			}
			pivotByName[strings.ToLower(ptName)] = xlsxPivotBuiltMeta{
				cacheID:     cacheID,
				tabID:       i + 1,
				fieldLabels: fieldLabels,
			}
		}
		for _, sl := range sh.Slicers {
			slicerSeq++
			slPart := fmt.Sprintf("xl/slicers/slicer%d.xml", slicerSeq)
			opc.addPart(slPart, xlsxCTSlicer, xlsxBuildSlicerXML(sl, slicerSeq))
			rid := allocSheetRID()
			sRels.slicerRIDs = append(sRels.slicerRIDs, rid)
			opc.addPartRel(sheetPart, rid, xlsxRelSlicer, fmt.Sprintf("../slicers/slicer%d.xml", slicerSeq))
			pendingSlicers = append(pendingSlicers, xlsxPendingSlicer{id: slicerSeq, sl: sl, sheet: sh})
		}
		for _, tl := range sh.Timelines {
			timelineSeq++
			tlPart := fmt.Sprintf("xl/timelines/timeline%d.xml", timelineSeq)
			tcPart := fmt.Sprintf("xl/timelineCaches/timelineCache%d.xml", timelineSeq)
			tXML, tcXML := xlsxBuildTimelineParts(tl, timelineSeq)
			opc.addPart(tlPart, xlsxCTTimeline, tXML)
			opc.addPart(tcPart, xlsxCTTimelineCache, tcXML)
			rid := allocSheetRID()
			sRels.timelineRIDs = append(sRels.timelineRIDs, rid)
			opc.addPartRel(sheetPart, rid, xlsxRelTimeline, fmt.Sprintf("../timelines/timeline%d.xml", timelineSeq))
			timelineCacheTargets = append(timelineCacheTargets, fmt.Sprintf("timelineCaches/timelineCache%d.xml", timelineSeq))
		}
		for _, fc := range sh.FormControls {
			ctrlPropSeq++
			cpPart := fmt.Sprintf("xl/ctrlProps/ctrlProp%d.xml", ctrlPropSeq)
			opc.addPart(cpPart, xlsxCTCtrlProp, xlsxBuildCtrlPropXML(fc))
			rid := allocSheetRID()
			sRels.ctrlPropRIDs = append(sRels.ctrlPropRIDs, rid)
			opc.addPartRel(sheetPart, rid, xlsxRelCtrlProp, fmt.Sprintf("../ctrlProps/ctrlProp%d.xml", ctrlPropSeq))
		}
		for _, cp := range sh.CustomProperties {
			customPropSeq++
			cpPart := fmt.Sprintf("xl/customProperty%d.bin", customPropSeq)
			payload := cp.Data
			if len(payload) == 0 {
				payload = []byte(cp.Value)
			}
			opc.addPart(cpPart, "application/octet-stream", payload)
			rid := allocSheetRID()
			sRels.customPropRIDs = append(sRels.customPropRIDs, rid)
			opc.addPartRel(sheetPart, rid, xlsxRelCustomProperty, fmt.Sprintf("../customProperty%d.bin", customPropSeq))
		}
		var legacyList []SheetComment
		if len(sh.Comments) > 0 {
			var threadedList []SheetComment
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
			}
		}
		if len(legacyList) > 0 || len(sh.FormControls) > 0 {
			vmlSeq++
			vmlPart := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlSeq)
			opc.setDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
			sRels.legacyDrawingRID = allocSheetRID()
			opc.addPartRel(sheetPart, sRels.legacyDrawingRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlSeq))
			ctrlBase := max(2049, 1025+len(legacyList))
			sRels.ctrlShapeIDStart = ctrlBase
			opc.addPart(vmlPart, "", xlsxBuildVMLWithControls(legacyList, sh.FormControls, ctrlBase))
		}
		var hlCoords []xlsxMergeKey
		var richCoords []xlsxMergeKey
		var wpsCoords []xlsxMergeKey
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
					if cell.Image.WPSMode {
						wpsCoords = append(wpsCoords, k)
					} else {
						richCoords = append(richCoords, k)
					}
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
			mediaPart, _, relSub, ext, mime, isNew := mediaPool.alloc(ci.Data, ci.Format)
			if isNew {
				opc.setDefaultContentType(ext, mime)
				opc.addPart(mediaPart, "", ci.Data)
			}
			richKey := relSub + "\x00" + ci.Alt
			if vm, ok := richItemIdx[richKey]; ok {
				sRels.cellVMs[k] = vm
				continue
			}
			richItems = append(richItems, xlsxRichImageWriteItem{
				mediaTarget: relSub,
				alt:         ci.Alt,
			})
			vm := len(richItems)
			richItemIdx[richKey] = vm
			sRels.cellVMs[k] = vm
		}
		sort.Slice(wpsCoords, func(a, b int) bool {
			if wpsCoords[a].row != wpsCoords[b].row {
				return wpsCoords[a].row < wpsCoords[b].row
			}
			return wpsCoords[a].col < wpsCoords[b].col
		})
		for _, k := range wpsCoords {
			ci := sh.Rows[k.row][k.col].Image
			sum := sha256.Sum256(ci.Data)
			wantID := strings.TrimSpace(ci.ID)
			var imgID string
			needWrite := false
			if wantID != "" {
				pairKey := wantID + "\x00" + string(sum[:])
				if mapped, ok := wpsPairID[pairKey]; ok {
					imgID = mapped
				} else if prevHash, exists := wpsHashByID[wantID]; !exists {
					imgID = wantID
					wpsHashByID[imgID] = sum
					wpsPairID[pairKey] = imgID
					needWrite = true
				} else if prevHash == sum {
					imgID = wantID
					wpsPairID[pairKey] = imgID
				} else {
					for seq := 1; ; seq++ {
						cand := fmt.Sprintf("%s_%d", wantID, seq)
						if _, used := wpsHashByID[cand]; !used {
							imgID = cand
							break
						}
					}
					wpsHashByID[imgID] = sum
					wpsPairID[pairKey] = imgID
					needWrite = true
				}
			} else if existing, ok := wpsAnonByHash[sum]; ok {
				imgID = existing
			} else {
				for seq := len(wpsItems) + 1; ; seq++ {
					cand := fmt.Sprintf("ID_%012d", seq)
					if _, used := wpsHashByID[cand]; !used {
						imgID = cand
						break
					}
				}
				wpsHashByID[imgID] = sum
				wpsAnonByHash[sum] = imgID
				needWrite = true
			}
			if needWrite {
				mediaPart, relXL, _, ext, mime, isNew := mediaPool.alloc(ci.Data, ci.Format)
				if isNew {
					opc.setDefaultContentType(ext, mime)
					opc.addPart(mediaPart, "", ci.Data)
				}
				wpsItems = append(wpsItems, xlsxWPSCellImageWriteItem{
					id:          imgID,
					mediaTarget: relXL,
					alt:         ci.Alt,
				})
			}
			sRels.wpsCellImageIDs[k] = imgID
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
			skipSheetRels := make(map[string]bool, len(xlsxSkipWorksheetRels)+5)
			for k, v := range xlsxSkipWorksheetRels {
				skipSheetRels[k] = v
			}
			if len(sh.PivotTables) > 0 {
				skipSheetRels[xlsxRelPivotTable] = true
			}
			if len(sh.Slicers) > 0 {
				skipSheetRels[xlsxRelSlicer] = true
			}
			if len(sh.Timelines) > 0 {
				skipSheetRels[xlsxRelTimeline] = true
			}
			if len(sh.FormControls) > 0 {
				skipSheetRels[xlsxRelCtrlProp] = true
			}
			if len(sh.CustomProperties) > 0 {
				skipSheetRels[xlsxRelCustomProperty] = true
			}
			if err := xlsxMergePreservedPartRelsTo(opc, wb.srcPkg, sh.srcPartPath, sheetPart, skipSheetRels); err != nil {
				return nil, err
			}
		}
	}
	if len(pendingSlicers) > 0 {
		pivotTabIDs := make(map[string]int, len(pivotByName))
		for pn, pm := range pivotByName {
			pivotTabIDs[pn] = pm.tabID
		}
		for _, ps := range pendingSlicers {
			sl := ps.sl
			srcField := sl.SourceField
			if srcField == "" {
				srcField = sl.Caption
			}
			if srcField == "" {
				srcField = sl.Name
			}
			cacheID := 0
			var sharedItems []string
			for _, pn := range sl.PivotNames {
				if pm, ok := pivotByName[strings.ToLower(pn)]; ok {
					cacheID = pm.cacheID
					sharedItems = pm.fieldLabels[strings.ToLower(srcField)]
					break
				}
			}
			tableID := 0
			tableColID := 1
			tableSrcSheet := ""
			tableSrcRef := ""
			if sl.TableName != "" {
				if tm, ok := tableByName[strings.ToLower(sl.TableName)]; ok {
					tableID = tm.id
					if tm.sheet != nil {
						tableSrcSheet = tm.sheet.Name
					}
					tableSrcRef = xlsxFormatRangeRef(tm.tbl.Ref)
					for ci, cn := range tm.tbl.Columns {
						if strings.EqualFold(cn, srcField) {
							tableColID = ci + 1
							break
						}
					}
					for ci, cd := range tm.tbl.ColumnDefs {
						if strings.EqualFold(cd.Name, srcField) {
							if cd.ID > 0 {
								tableColID = cd.ID
							} else {
								tableColID = ci + 1
							}
							break
						}
					}
				}
			}
			if cacheID == 0 {
				cacheID = allocCacheID(0)
				pivotSeq++
				synthItems := make([]string, len(sl.Items))
				for ii, it := range sl.Items {
					synthItems[ii] = it.Value
				}
				sharedItems = synthItems
				sSheetName := tableSrcSheet
				if sSheetName == "" && ps.sheet != nil {
					sSheetName = ps.sheet.Name
				}
				defXML, recXML := xlsxBuildSlicerPivotCacheParts(sSheetName, tableSrcRef, srcField, synthItems, "rId1")
				cacheDefPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", pivotSeq)
				cacheRecPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", pivotSeq)
				opc.addPart(cacheDefPart, xlsxCTPivotCacheDef, defXML)
				opc.addPart(cacheRecPart, xlsxCTPivotCacheRecords, recXML)
				opc.addPartRel(cacheDefPart, "rId1", xlsxRelPivotCacheRecords, fmt.Sprintf("pivotCacheRecords%d.xml", pivotSeq))
				generatedPivotCaches = append(generatedPivotCaches, xlsxPivotCacheWriteRef{
					cacheID: cacheID,
					rid:     fmt.Sprintf("pivotCache/pivotCacheDefinition%d.xml", pivotSeq),
				})
			}
			scPart := fmt.Sprintf("xl/slicerCaches/slicerCache%d.xml", ps.id)
			opc.addPart(scPart, xlsxCTSlicerCache, xlsxBuildSlicerCacheXML(sl, ps.id, cacheID, sharedItems, pivotTabIDs, tableID, tableColID))
			slicerCacheTargets = append(slicerCacheTargets, fmt.Sprintf("slicerCaches/slicerCache%d.xml", ps.id))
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
	var customThemeXML []byte
	if wb.Theme != nil {
		if tBytes, terr := wb.Theme.MarshalXMLBytes(); terr == nil && len(tBytes) > 0 {
			customThemeXML = tBytes
		}
	}
	hasOrigTheme := preserve && wb.srcPkg.hasPart("xl/theme/theme1.xml") && len(customThemeXML) == 0
	if !hasOrigTheme {
		themePayload := customThemeXML
		if len(themePayload) == 0 {
			themePayload = []byte(xlsxDefaultTheme1XML)
		}
		opc.addPartRel("xl/workbook.xml", allocWBRID(), relTypeTheme, "theme/theme1.xml")
		opc.addPart("xl/theme/theme1.xml", xlsxCTTheme, themePayload)
		managedParts["xl/theme/theme1.xml"] = true
	}
	skipWBRels := map[string]bool{
		xlsxRelWorksheet:     true,
		xlsxRelChartsheet:    true,
		xlsxRelStyles:        true,
		xlsxRelSharedStrings: true,
		xlsxRelSlicerCache:   true,
		xlsxRelTimelineCache: true,
	}
	if !hasOrigTheme {
		skipWBRels[relTypeTheme] = true
	}
	var wbMeta xlsxWorkbookWriteMeta
	wbMeta.calcProps = wb.CalcProps
	wbMeta.codeName = wb.CodeName
	wbMeta.view = wb.View
	wbMeta.dirtyData = wb.dirtyData
	if len(generatedPivotCaches) > 0 && hasManagedPivots {
		skipWBRels[xlsxRelPivotCacheDef] = true
		for _, gpc := range generatedPivotCaches {
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelPivotCacheDef, gpc.rid)
			wbMeta.pivotCaches = append(wbMeta.pivotCaches, xlsxPivotCacheWriteRef{cacheID: gpc.cacheID, rid: rid})
		}
	} else {
		if len(origPivotCaches) > 0 || len(generatedPivotCaches) > 0 {
			skipWBRels[xlsxRelPivotCacheDef] = true
			for _, opcRef := range origPivotCaches {
				rid := allocWBRID()
				opc.addPartRel("xl/workbook.xml", rid, xlsxRelPivotCacheDef, opcRef.rid)
				wbMeta.pivotCaches = append(wbMeta.pivotCaches, xlsxPivotCacheWriteRef{cacheID: opcRef.cacheID, rid: rid})
			}
			for _, gpc := range generatedPivotCaches {
				rid := allocWBRID()
				opc.addPartRel("xl/workbook.xml", rid, xlsxRelPivotCacheDef, gpc.rid)
				wbMeta.pivotCaches = append(wbMeta.pivotCaches, xlsxPivotCacheWriteRef{cacheID: gpc.cacheID, rid: rid})
			}
		}
	}
	extLinksUnchanged := preserve && len(origExtLinkTargets) > 0 && xlsxExternalLinksEqual(wb.ExternalLinks, wb.origExternalLinks)
	if extLinksUnchanged {
		skipWBRels[xlsxRelExternalLink] = true
		for _, tgt := range origExtLinkTargets {
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelExternalLink, tgt)
			wbMeta.externalLinkRIDs = append(wbMeta.externalLinkRIDs, rid)
		}
	} else {
		if preserve && len(origExtLinkTargets) > 0 {
			skipWBRels[xlsxRelExternalLink] = true
			for _, part := range wb.srcPkg.listParts() {
				low := normalizeOPCPartName(part)
				if strings.HasPrefix(low, "xl/externallinks/") {
					managedParts[low] = true
				}
			}
		}
		if len(wb.ExternalLinks) > 0 {
			skipWBRels[xlsxRelExternalLink] = true
			for ei, el := range wb.ExternalLinks {
				elPart := fmt.Sprintf("xl/externalLinks/externalLink%d.xml", ei+1)
				opc.addPart(elPart, xlsxCTExternalLink, xlsxBuildExternalLinkXML(el))
				target := el.Target
				if target == "" {
					target = fmt.Sprintf("Book%d.xlsx", ei+1)
				}
				opc.addPartRelWithMode(elPart, "rId1", xlsxRelExternalLinkPath, target, "External")
				rid := allocWBRID()
				opc.addPartRel("xl/workbook.xml", rid, xlsxRelExternalLink, fmt.Sprintf("externalLinks/externalLink%d.xml", ei+1))
				wbMeta.externalLinkRIDs = append(wbMeta.externalLinkRIDs, rid)
				managedParts[normalizeOPCPartName(elPart)] = true
			}
		}
	}
	if len(slicerCacheTargets) > 0 {
		skipWBRels[xlsxRelSlicerCache] = true
		for _, tgt := range slicerCacheTargets {
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelSlicerCache, tgt)
			wbMeta.slicerCacheRIDs = append(wbMeta.slicerCacheRIDs, rid)
		}
	}
	if len(timelineCacheTargets) > 0 {
		skipWBRels[xlsxRelTimelineCache] = true
		for _, tgt := range timelineCacheTargets {
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelTimelineCache, tgt)
			wbMeta.timelineCacheRIDs = append(wbMeta.timelineCacheRIDs, rid)
		}
	}
	if len(wpsItems) > 0 {
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelWPSCellImages, "cellimages.xml")
		opc.addPart("xl/cellimages.xml", xlsxCTWPSCellImages, xlsxBuildWPSCellImagesXML(wpsItems))
		for wi, it := range wpsItems {
			opc.addPartRel("xl/cellimages.xml", "rId"+strconv.Itoa(wi+1), relTypeImage, it.mediaTarget)
		}
		managedParts["xl/cellimages.xml"] = true
		skipWBRels[xlsxRelWPSCellImages] = true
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
	opc.addPart("xl/workbook.xml", wbContentType, xlsxBuildWorkbookXML(sheets, names, wb.DefinedNames, date1904, activeSheet, wb.Protection, wb.FileSharing, wbMeta))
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
	return xlsxAppendConditionalFormattingsXMLWithDxfOffset(buf, cfs, sb, 0)
}

// xlsxAppendConditionalFormattingsXMLWithDxfOffset 按指定dxf索引偏移将条件格式规则切片序列化为<conditionalFormatting>节点并收集x14扩展数据条
// 入参: buf 目标字节缓冲, cfs 条件格式规则切片, sb 样式构建器, dxfOffset 模板模式下的原dxf数量偏移
// 返回: []byte 追加条件格式XML后的字节切片, []xlsxX14DataBarItem 收集到的x14增强数据条切片
func xlsxAppendConditionalFormattingsXMLWithDxfOffset(buf []byte, cfs []ConditionalFormatting, sb *xlsxStyleBuilder, dxfOffset int) ([]byte, []xlsxX14DataBarItem) {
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
		var baseRules []ConditionalFormatRule
		for _, rl := range cf.Rules {
			if xlsxRuleNeedsX14Only(rl) {
				prio := rl.Priority
				if prio <= 0 {
					prio = nextPrio
				}
				nextPrio = max(nextPrio+1, prio+1)
				rl.Priority = prio
				x14ID := strings.TrimSpace(rl.x14ID)
				if x14ID == "" {
					x14ID = fmt.Sprintf("{A7E1B2C3-4D5E-4F60-8123-%012X}", len(x14Bars)+1)
				}
				x14Bars = append(x14Bars, xlsxX14DataBarItem{sqRef: sq, rule: rl, id: x14ID, isX14Only: true})
				continue
			}
			baseRules = append(baseRules, rl)
		}
		if len(baseRules) == 0 {
			continue
		}
		buf = append(buf, `<conditionalFormatting sqref="`...)
		buf = appendXMLEscaped(buf, sq)
		buf = append(buf, `">`...)
		for _, rl := range baseRules {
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
				dxfID := dxfOffset + sb.addDxf(*rl.Style)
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
				buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(f))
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

// xlsxPivotAggregate 对一组数值与总样本数按透视表汇总函数名执行聚合计算
// 入参: fn 汇总函数名(sum/count/countNums/average/max/min/product/stdDev/stdDevp/var/varp), nums 有效数值切片, allCount 含文本的记录总数
// 返回: float64 聚合结果数值, bool 是否产出有效结果
func xlsxPivotAggregate(fn string, nums []float64, allCount int) (float64, bool) {
	switch strings.ToLower(strings.TrimSpace(fn)) {
	case "", "sum":
		s := 0.0
		for _, v := range nums {
			s += v
		}
		return s, true
	case "count":
		return float64(allCount), true
	case "countnums":
		return float64(len(nums)), true
	case "average":
		if len(nums) == 0 {
			return 0, false
		}
		s := 0.0
		for _, v := range nums {
			s += v
		}
		return s / float64(len(nums)), true
	case "max":
		if len(nums) == 0 {
			return 0, false
		}
		m := nums[0]
		for _, v := range nums[1:] {
			if v > m {
				m = v
			}
		}
		return m, true
	case "min":
		if len(nums) == 0 {
			return 0, false
		}
		m := nums[0]
		for _, v := range nums[1:] {
			if v < m {
				m = v
			}
		}
		return m, true
	case "product":
		if len(nums) == 0 {
			return 0, true
		}
		p := 1.0
		for _, v := range nums {
			p *= v
		}
		return p, true
	case "stddev", "var":
		if len(nums) < 2 {
			return 0, false
		}
		mean := 0.0
		for _, v := range nums {
			mean += v
		}
		mean /= float64(len(nums))
		ss := 0.0
		for _, v := range nums {
			d := v - mean
			ss += d * d
		}
		vr := ss / float64(len(nums)-1)
		if strings.EqualFold(fn, "stddev") {
			return math.Sqrt(vr), true
		}
		return vr, true
	case "stddevp", "varp":
		if len(nums) == 0 {
			return 0, false
		}
		mean := 0.0
		for _, v := range nums {
			mean += v
		}
		mean /= float64(len(nums))
		ss := 0.0
		for _, v := range nums {
			d := v - mean
			ss += d * d
		}
		vr := ss / float64(len(nums))
		if strings.EqualFold(fn, "stddevp") {
			return math.Sqrt(vr), true
		}
		return vr, true
	default:
		s := 0.0
		for _, v := range nums {
			s += v
		}
		return s, true
	}
}

// xlsxMatchFilterWildcard 执行Excel自动筛选大小写不敏感通配符匹配（支持*、?与~转义）
// 入参: pattern 筛选模式串, text 目标文本
// 返回: bool 是否匹配
func xlsxMatchFilterWildcard(pattern, text string) bool {
	p := []rune(strings.ToLower(pattern))
	t := []rune(strings.ToLower(text))
	pi, ti := 0, 0
	starIdx, matchIdx := -1, 0
	for ti < len(t) {
		if pi < len(p) && p[pi] == '~' && pi+1 < len(p) {
			if p[pi+1] == t[ti] {
				pi += 2
				ti++
				continue
			}
		} else if pi < len(p) && (p[pi] == '?' || p[pi] == t[ti]) {
			pi++
			ti++
			continue
		} else if pi < len(p) && p[pi] == '*' {
			starIdx = pi
			matchIdx = ti
			pi++
			continue
		}
		if starIdx != -1 {
			pi = starIdx + 1
			matchIdx++
			ti = matchIdx
			continue
		}
		return false
	}
	for pi < len(p) && p[pi] == '*' {
		pi++
	}
	return pi == len(p)
}

// xlsxCellSortNumeric 尝试提取单元格用于排序与筛选比较的数值表示
// 入参: c 目标单元格
// 返回: float64 数值结果, bool 是否为数值或日期类型
func xlsxCellSortNumeric(c Cell) (float64, bool) {
	if c.Type == CellNumber || c.Type == CellDate {
		if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return fv, true
		}
		if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Text), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return fv, true
		}
	}
	return 0, false
}

// xlsxCompareSortCells 按Excel排序规则比较两个单元格（空白始终置后，数值<文本<布尔<错误）
// 入参: a 左单元格, b 右单元格, caseSensitive 文本是否区分大小写, desc 是否降序
// 返回: int 负值表示a在前，正值表示b在前，0表示相等
func xlsxCompareSortCells(a, b Cell, caseSensitive, desc bool) int {
	emptyA := a.Type == CellEmpty && a.Text == "" && a.Raw == "" && a.Formula == ""
	emptyB := b.Type == CellEmpty && b.Text == "" && b.Raw == "" && b.Formula == ""
	if emptyA && emptyB {
		return 0
	}
	if emptyA {
		return 1
	}
	if emptyB {
		return -1
	}
	rank := func(c Cell) int {
		switch c.Type {
		case CellNumber, CellDate:
			return 0
		case CellString:
			return 1
		case CellBool:
			return 2
		case CellError:
			return 3
		default:
			return 4
		}
	}
	ra, rb := rank(a), rank(b)
	cmp := 0
	if ra != rb {
		if ra < rb {
			cmp = -1
		} else {
			cmp = 1
		}
	} else {
		switch ra {
		case 0:
			fa, oka := xlsxCellSortNumeric(a)
			fb, okb := xlsxCellSortNumeric(b)
			if oka && okb {
				if fa < fb {
					cmp = -1
				} else if fa > fb {
					cmp = 1
				}
			}
		case 1:
			sa, sb := a.Text, b.Text
			if sa == "" {
				sa = a.Raw
			}
			if sb == "" {
				sb = b.Raw
			}
			if !caseSensitive {
				sa = strings.ToLower(sa)
				sb = strings.ToLower(sb)
			}
			cmp = strings.Compare(sa, sb)
		case 2:
			ba := parseXMLBoolAttr(a.Raw) || strings.EqualFold(a.Text, "true")
			bb := parseXMLBoolAttr(b.Raw) || strings.EqualFold(b.Text, "true")
			if ba != bb {
				if !ba {
					cmp = -1
				} else {
					cmp = 1
				}
			}
		default:
			cmp = strings.Compare(a.Text, b.Text)
		}
	}
	if desc {
		return -cmp
	}
	return cmp
}

// xlsxCloneCell 深拷贝单个单元格及其样式、富文本、内嵌图片与颜色指针
// 入参: c 源单元格
// 返回: Cell 深拷贝后的单元格副本
func xlsxCloneCell(c Cell) Cell {
	cp := c
	if c.Style != nil {
		cp.Style = c.Style.Clone()
	}
	if len(c.RichText) > 0 {
		cp.RichText = xlsxCloneRichRuns(c.RichText)
	}
	if c.Image != nil {
		im := *c.Image
		im.Data = append([]byte(nil), c.Image.Data...)
		cp.Image = &im
	}
	if c.NumColor != nil {
		nc := *c.NumColor
		cp.NumColor = &nc
	}
	return cp
}

// xlsxMergeStyleOverride 将非零或显式设置的override样式字段增量合并到base样式副本上
// 入参: base 原始单元格样式指针（可为nil）, ov 增量覆盖样式指针
// 返回: *CellStyle 合并后的新样式指针
func xlsxMergeStyleOverride(base, ov *CellStyle) *CellStyle {
	var out CellStyle
	if base != nil {
		out = *base.Clone()
	}
	if ov == nil {
		return &out
	}
	if ov.FontFamily != "" {
		out.FontFamily = ov.FontFamily
	}
	if ov.FontScheme != "" {
		out.FontScheme = ov.FontScheme
	}
	if ov.FontSize > 0 {
		out.FontSize = ov.FontSize
	}
	if ov.Bold {
		out.Bold = true
	}
	if ov.Italic {
		out.Italic = true
	}
	if ov.Underline {
		out.Underline = true
		if ov.UnderlineStyle != "" {
			out.UnderlineStyle = ov.UnderlineStyle
		}
	}
	if ov.Strikeout {
		out.Strikeout = true
	}
	if ov.VertAlign != "" {
		out.VertAlign = ov.VertAlign
	}
	if ov.FontColor != nil {
		c := *ov.FontColor
		out.FontColor = &c
	}
	if ov.FontThemeColor != nil {
		tc := *ov.FontThemeColor
		out.FontThemeColor = &tc
	}
	if ov.FillColor != nil {
		c := *ov.FillColor
		out.FillColor = &c
	}
	if ov.FillThemeColor != nil {
		tc := *ov.FillThemeColor
		out.FillThemeColor = &tc
	}
	if ov.FillBgColor != nil {
		c := *ov.FillBgColor
		out.FillBgColor = &c
	}
	if ov.FillPattern != "" {
		out.FillPattern = ov.FillPattern
	}
	if ov.GradientFill != nil {
		g := *ov.GradientFill
		g.Stops = append([]CellGradientStop(nil), ov.GradientFill.Stops...)
		out.GradientFill = &g
	}
	for i := 0; i < 4; i++ {
		if ov.Borders[i] != nil {
			out.Borders[i] = xlsxCloneBorder(ov.Borders[i])
		}
	}
	if ov.Diagonal != nil {
		out.Diagonal = xlsxCloneBorder(ov.Diagonal)
		out.DiagonalUp = ov.DiagonalUp
		out.DiagonalDown = ov.DiagonalDown
	}
	if ov.HAlign != "" {
		out.HAlign = ov.HAlign
	}
	if ov.VAlign != "" {
		out.VAlign = ov.VAlign
	}
	if ov.WrapText {
		out.WrapText = true
	}
	if ov.TextRotation != 0 {
		out.TextRotation = ov.TextRotation
	}
	if ov.Indent != 0 {
		out.Indent = ov.Indent
	}
	if ov.ShrinkToFit {
		out.ShrinkToFit = true
	}
	if ov.ReadingOrder != 0 {
		out.ReadingOrder = ov.ReadingOrder
	}
	if ov.NumFmt != "" {
		out.NumFmt = ov.NumFmt
		out.NumFmtID = ov.NumFmtID
	} else if ov.NumFmtID > 0 {
		out.NumFmtID = ov.NumFmtID
	}
	if ov.Locked != nil {
		v := *ov.Locked
		out.Locked = &v
	}
	if ov.Hidden != nil {
		v := *ov.Hidden
		out.Hidden = &v
	}
	return &out
}

// xlsxAdjustRangeRefText 按行列增删规则平移单个A1或A1:B2引用文本
// 入参: ref 原始区域引用字符串, isRow 是否按行轴平移, at 变更起始0基位置, delta 偏移量
// 返回: string 调整后的引用字符串, bool 是否仍然有效
func xlsxAdjustRangeRefText(ref string, isRow bool, at, delta int) (string, bool) {
	if ref == "" {
		return "", false
	}
	m, ok := xlsxParseRangeRef(ref)
	if !ok {
		return ref, true
	}
	adj, valid := xlsxAdjustCellRange(m, isRow, at, delta)
	if !valid {
		return "", false
	}
	return xlsxFormatRangeRef(adj), true
}

// xlsxCollectSharedFormulaMasters 收集工作表中所有共享公式组的主格位置与公式文本
// 入参: s 目标工作表指针
// 返回: map[int]xlsxSharedFormulaMaster 按共享组索引si映射的主格记录
func xlsxCollectSharedFormulaMasters(s *Sheet) map[int]xlsxSharedFormulaMaster {
	if s == nil || len(s.Rows) == 0 {
		return nil
	}
	var masters map[int]xlsxSharedFormulaMaster
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if !strings.EqualFold(cell.FormulaType, "shared") || cell.FormulaSharedIdx < 0 || cell.Formula == "" {
				continue
			}
			if masters == nil {
				masters = make(map[int]xlsxSharedFormulaMaster)
			}
			si := cell.FormulaSharedIdx
			isMaster := cell.FormulaRef != ""
			if isMaster {
				if rng, ok := xlsxParseRangeRef(cell.FormulaRef); ok && (rng.StartRow != r || rng.StartCol != c) {
					isMaster = false
				}
			}
			cur, exists := masters[si]
			if isMaster || (!exists && cell.sharedShiftedFormula == "") {
				masters[si] = xlsxSharedFormulaMaster{row: r, col: c, formula: cell.Formula}
			} else if exists && cell.sharedShiftedFormula == "" && (r < cur.row || (r == cur.row && c < cur.col)) {
				if curCell := s.Cell(cur.row, cur.col); curCell.FormulaRef == "" {
					masters[si] = xlsxSharedFormulaMaster{row: r, col: c, formula: cell.Formula}
				}
			}
		}
	}
	return masters
}

// xlsxResolveSharedCellFormula 展开单个单元格的完整公式文本（若为共享公式从格则依据主格自动偏移展开）
// 入参: masters 工作表共享主格映射, row 零基行号, col 零基列号, cell 目标单元格结构
// 返回: string 展开后的公式文本, bool 是否原本属于共享公式
func xlsxResolveSharedCellFormula(masters map[int]xlsxSharedFormulaMaster, row, col int, cell Cell) (string, bool) {
	isShared := strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0
	if cell.Formula != "" {
		return cell.Formula, isShared
	}
	if isShared && masters != nil {
		if m, ok := masters[cell.FormulaSharedIdx]; ok && m.formula != "" {
			return xlsxShiftFormula(m.formula, row-m.row, col-m.col), true
		}
	}
	return "", isShared
}

// xlsxAppendStyleFontXML 将单条styles.xml字体定义序列化为完整<font>XML节点
// 入参: buf 目标字节缓冲, f 字体去重键
// 返回: []byte 追加字体XML后的字节切片
func xlsxAppendStyleFontXML(buf []byte, f xlsxFontKey) []byte {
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
	if f.hasThemeClr {
		buf = append(buf, `<color theme="`...)
		buf = strconv.AppendInt(buf, int64(f.themeIdx), 10)
		if f.themeTintMill != 0 {
			buf = append(buf, `" tint="`...)
			buf = append(buf, xlsxFormatFloatTrim(float64(f.themeTintMill)/1000.0, 4)...)
		}
		buf = append(buf, `"/>`...)
	} else if f.colorHex != "" {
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
	return append(buf, `</font>`...)
}

// xlsxAppendStyleFillXML 将单条styles.xml填充定义（纯色、图案与渐变）序列化为完整<fill>XML节点
// 入参: buf 目标字节缓冲, fl 填充条目
// 返回: []byte 追加填充XML后的字节切片
func xlsxAppendStyleFillXML(buf []byte, fl xlsxFillEntry) []byte {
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
		return append(buf, `</gradientFill></fill>`...)
	}
	if fl.pattern == "solid" && (fl.fgTheme != nil || fl.fgHex != "") {
		buf = append(buf, `<fill><patternFill patternType="solid"><fgColor`...)
		if fl.fgTheme != nil {
			buf = append(buf, ` theme="`...)
			buf = strconv.AppendInt(buf, int64(fl.fgTheme.Theme), 10)
			if fl.fgTheme.Tint != 0 {
				buf = append(buf, `" tint="`...)
				buf = append(buf, xlsxFormatFloatTrim(fl.fgTheme.Tint, 4)...)
			}
		} else {
			buf = append(buf, ` rgb="`...)
			buf = append(buf, fl.fgHex...)
		}
		return append(buf, `"/><bgColor indexed="64"/></patternFill></fill>`...)
	}
	if fl.pattern != "none" && (fl.fgTheme != nil || fl.fgHex != "" || fl.bgHex != "") {
		buf = append(buf, `<fill><patternFill patternType="`...)
		buf = appendXMLEscaped(buf, fl.pattern)
		buf = append(buf, `">`...)
		if fl.fgTheme != nil {
			buf = append(buf, `<fgColor theme="`...)
			buf = strconv.AppendInt(buf, int64(fl.fgTheme.Theme), 10)
			if fl.fgTheme.Tint != 0 {
				buf = append(buf, `" tint="`...)
				buf = append(buf, xlsxFormatFloatTrim(fl.fgTheme.Tint, 4)...)
			}
			buf = append(buf, `"/>`...)
		} else if fl.fgHex != "" {
			buf = append(buf, `<fgColor rgb="`...)
			buf = append(buf, fl.fgHex...)
			buf = append(buf, `"/>`...)
		}
		if fl.bgHex != "" {
			buf = append(buf, `<bgColor rgb="`...)
			buf = append(buf, fl.bgHex...)
			buf = append(buf, `"/>`...)
		}
		return append(buf, `</patternFill></fill>`...)
	}
	buf = append(buf, `<fill><patternFill patternType="`...)
	buf = appendXMLEscaped(buf, fl.pattern)
	return append(buf, `"/></fill>`...)
}

// xlsxAppendStyleBorderXML 将单条styles.xml边框定义（含上下左右与斜线）序列化为完整<border>XML节点
// 入参: buf 目标字节缓冲, bd 边框去重键
// 返回: []byte 追加边框XML后的字节切片
func xlsxAppendStyleBorderXML(buf []byte, bd xlsxBorderKey) []byte {
	sideOrder := [4]int{3, 1, 0, 2}
	sideTags := [4]string{"left", "right", "top", "bottom"}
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
		return append(buf, `"/></diagonal></border>`...)
	}
	return append(buf, `<diagonal/></border>`...)
}

// xlsxAppendStyleXfXML 将单条styles.xml单元格样式组合（含对齐、旋转缩进、保护与复选框扩展标记）序列化为完整<xf>XML节点
// 入参: buf 目标字节缓冲, xf 样式组合键, numID 最终数字格式ID, fontID 最终字体索引, fillID 最终填充索引, borderID 最终边框索引
// 返回: []byte 追加<xf>XML后的字节切片
func xlsxAppendStyleXfXML(buf []byte, xf xlsxXfKey, numID, fontID, fillID, borderID int) []byte {
	buf = append(buf, `<xf numFmtId="`...)
	buf = strconv.AppendInt(buf, int64(numID), 10)
	buf = append(buf, `" fontId="`...)
	buf = strconv.AppendInt(buf, int64(fontID), 10)
	buf = append(buf, `" fillId="`...)
	buf = strconv.AppendInt(buf, int64(fillID), 10)
	buf = append(buf, `" borderId="`...)
	buf = strconv.AppendInt(buf, int64(borderID), 10)
	buf = append(buf, `" xfId="0"`...)
	if numID > 0 {
		buf = append(buf, ` applyNumberFormat="1"`...)
	}
	if fontID > 0 {
		buf = append(buf, ` applyFont="1"`...)
	}
	if fillID > 0 {
		buf = append(buf, ` applyFill="1"`...)
	}
	if borderID > 0 {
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
		return append(buf, `</xf>`...)
	}
	return append(buf, `/>`...)
}

// xlsxResolvePivotSource 解析透视表数据源工作表与有效区域，优先动态关联ListObject超级表
// 入参: wb 目标工作簿, pt 数据透视表指针
// 返回: *Sheet 源工作表指针, CellRange 有效数据区域（含表头、剔除超级表汇总行）, bool 是否解析成功
func xlsxResolvePivotSource(wb *Workbook, pt *PivotTable) (*Sheet, CellRange, bool) {
	if wb == nil || pt == nil {
		return nil, CellRange{}, false
	}
	if pt.SourceTable != "" {
		want := strings.ToLower(strings.TrimSpace(pt.SourceTable))
		for _, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			for _, tbl := range sh.Tables {
				if strings.ToLower(strings.TrimSpace(tbl.Name)) == want || (tbl.DisplayName != "" && strings.ToLower(strings.TrimSpace(tbl.DisplayName)) == want) {
					rng := tbl.Ref
					if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 && rng.EndRow-tbl.TotalsRowCount >= rng.StartRow {
						rng.EndRow -= tbl.TotalsRowCount
					}
					pt.SourceSheet = sh.Name
					pt.SourceRef = xlsxFormatRangeRef(rng)
					return sh, rng, rng.EndRow >= rng.StartRow && rng.EndCol >= rng.StartCol
				}
			}
		}
	}
	srcSheet := wb.SheetByName(pt.SourceSheet)
	if srcSheet == nil {
		return nil, CellRange{}, false
	}
	srcRng, ok := xlsxParseRangeRef(pt.SourceRef)
	if !ok {
		return srcSheet, CellRange{}, false
	}
	return srcSheet, srcRng, true
}

// xlsxPivotExtractCellDate 尝试将工作表单元格解析为UTC日期时间以供时间线筛选与透视日期分组使用
// 入参: cell 源单元格, date1904 是否启用1904历法
// 返回: time.Time 解析后的日期时间, bool 是否为有效日期
func xlsxPivotExtractCellDate(cell Cell, date1904 bool) (time.Time, bool) {
	if cell.Type == CellDate {
		if fv, ok := xlsxCellSortNumeric(cell); ok {
			return xlsxSerialToTime(fv, date1904), true
		}
	}
	if cell.Type == CellNumber && cell.Style != nil && xlsxIsDateFormat(cell.Style.NumFmtID, cell.Style.NumFmt) {
		if fv, ok := xlsxCellSortNumeric(cell); ok {
			return xlsxSerialToTime(fv, date1904), true
		}
	}
	txt := strings.TrimSpace(cell.Text)
	if txt == "" {
		txt = strings.TrimSpace(cell.Raw)
	}
	if t, ok := xlsxParseTimelineDateStr(txt); ok {
		return t, true
	}
	return time.Time{}, false
}

// xlsxPivotApplyFieldGrouping 对指定字段的全部记录应用日期粒度或数值区间分组
// 入参: records 记录切片, fi 字段零基索引, g 分组配置指针
func xlsxPivotApplyFieldGrouping(records []*xlsxPivotRecord, fi int, g *PivotFieldGrouping) {
	if g == nil || len(records) == 0 {
		return
	}
	mode := strings.ToLower(strings.TrimSpace(g.GroupBy))
	switch mode {
	case "years", "year", "quarters", "quarter", "months", "month", "days", "day":
		for _, rec := range records {
			if fi >= len(rec.isDate) || !rec.isDate[fi] {
				continue
			}
			t := rec.dates[fi]
			switch mode {
			case "years", "year":
				rec.texts[fi] = fmt.Sprintf("%04d", t.Year())
				rec.sortKs[fi] = float64(t.Year())
				rec.hasSK[fi] = true
			case "quarters", "quarter":
				q := (int(t.Month())-1)/3 + 1
				rec.texts[fi] = fmt.Sprintf("%04d-Q%d", t.Year(), q)
				rec.sortKs[fi] = float64(t.Year()*4 + q)
				rec.hasSK[fi] = true
			case "months", "month":
				rec.texts[fi] = fmt.Sprintf("%04d-%02d", t.Year(), int(t.Month()))
				rec.sortKs[fi] = float64(t.Year()*12 + int(t.Month()))
				rec.hasSK[fi] = true
			case "days", "day":
				rec.texts[fi] = t.Format("2006-01-02")
				rec.sortKs[fi] = float64(time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC).Unix())
				rec.hasSK[fi] = true
			}
		}
	default:
		step := g.Interval
		if step <= 0 {
			step = 10
		}
		startNum, endNum := g.StartNum, g.EndNum
		minVal, maxVal := 0.0, 0.0
		hasAny := false
		for _, rec := range records {
			if fi < len(rec.isNum) && rec.isNum[fi] {
				v := rec.nums[fi]
				if !hasAny {
					minVal, maxVal, hasAny = v, v, true
				} else {
					if v < minVal {
						minVal = v
					}
					if v > maxVal {
						maxVal = v
					}
				}
			}
		}
		if !hasAny {
			return
		}
		if !g.HasStart {
			startNum = minVal
		}
		if !g.HasEnd {
			endNum = maxVal
		}
		for _, rec := range records {
			if fi >= len(rec.isNum) || !rec.isNum[fi] {
				continue
			}
			v := rec.nums[fi]
			if g.HasStart && v < startNum {
				rec.texts[fi] = "<" + xlsxFormatFloatTrim(startNum, 6)
				rec.sortKs[fi] = startNum - step
				rec.hasSK[fi] = true
				continue
			}
			if g.HasEnd && v > endNum {
				rec.texts[fi] = ">" + xlsxFormatFloatTrim(endNum, 6)
				rec.sortKs[fi] = endNum + step
				rec.hasSK[fi] = true
				continue
			}
			k := math.Floor((v - startNum) / step)
			lo := startNum + k*step
			hi := lo + step
			rec.texts[fi] = xlsxFormatFloatTrim(lo, 6) + "-" + xlsxFormatFloatTrim(hi, 6)
			rec.sortKs[fi] = lo
			rec.hasSK[fi] = true
		}
	}
}

// xlsxEvalPivotCalcFormula 在聚合字段和映射表上求值透视表计算字段算术公式
// 入参: formula 计算字段公式表达式, fieldSums 小写字段名到当前桶汇总和的映射
// 返回: float64 计算结果数值, bool 是否求值成功
func xlsxEvalPivotCalcFormula(formula string, fieldSums map[string]float64) (float64, bool) {
	s := strings.TrimSpace(formula)
	s = strings.TrimPrefix(s, "=")
	s = strings.TrimSpace(s)
	if s == "" {
		return 0, false
	}
	p := &xlsxPivotCalcParser{src: s, fields: fieldSums}
	v := p.parseCompare()
	if p.err || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

// xlsxPivotEvalDataField 在记录切片上计算单个值字段（含基础字段聚合与计算字段求值）的汇总值
// 入参: recs 记录切片, df 值字段定义, baseFieldNames 基础字段名切片, calcFields 计算字段切片, nBase 基础字段总数
// 返回: float64 聚合结果数值, bool 是否产出有效数值
func xlsxPivotEvalDataField(recs []*xlsxPivotRecord, df PivotDataField, baseFieldNames []string, calcFields []PivotCalculatedField, nBase int) (float64, bool) {
	calcIdx := -1
	if df.FieldIdx >= nBase && df.FieldIdx-nBase < len(calcFields) {
		calcIdx = df.FieldIdx - nBase
	} else if df.FieldIdx < 0 && df.Name != "" {
		for ci, cf := range calcFields {
			if strings.EqualFold(cf.Name, df.Name) {
				calcIdx = ci
				break
			}
		}
	}
	if calcIdx >= 0 {
		if len(recs) == 0 {
			return 0, false
		}
		sums := make(map[string]float64, nBase+len(calcFields))
		for fi := 0; fi < nBase; fi++ {
			sum := 0.0
			for _, rec := range recs {
				if fi < len(rec.isNum) && rec.isNum[fi] {
					sum += rec.nums[fi]
				}
			}
			if fi < len(baseFieldNames) {
				sums[strings.ToLower(baseFieldNames[fi])] = sum
			}
		}
		for ci := 0; ci < calcIdx; ci++ {
			if v, ok := xlsxEvalPivotCalcFormula(calcFields[ci].Formula, sums); ok {
				sums[strings.ToLower(calcFields[ci].Name)] = v
			}
		}
		return xlsxEvalPivotCalcFormula(calcFields[calcIdx].Formula, sums)
	}
	nums := make([]float64, 0, len(recs))
	cnt := 0
	for _, rec := range recs {
		if df.FieldIdx >= 0 && df.FieldIdx < len(rec.nums) {
			if rec.isNum[df.FieldIdx] {
				nums = append(nums, rec.nums[df.FieldIdx])
				cnt++
			} else if rec.texts[df.FieldIdx] != "" {
				cnt++
			}
		}
	}
	if len(recs) == 0 && strings.EqualFold(df.Subtotal, "count") {
		return 0, false
	}
	if len(recs) == 0 && (df.Subtotal == "" || strings.EqualFold(df.Subtotal, "sum") || strings.EqualFold(df.Subtotal, "countnums")) {
		return 0, false
	}
	return xlsxPivotAggregate(df.Subtotal, nums, cnt)
}

// xlsxPivotCompareNodes 对透视轴同级节点执行数值、日期与大小写不敏感文本感知排序比较
// 入参: a 左节点, b 右节点
// 返回: int 负值表示a在前，正值表示b在前，0表示相等
func xlsxPivotCompareNodes(a, b *xlsxPivotAxisNode) int {
	if a.hasNum && b.hasNum {
		if a.sortNum < b.sortNum {
			return -1
		}
		if a.sortNum > b.sortNum {
			return 1
		}
	} else if a.hasDate && b.hasDate {
		if a.sortDate.Before(b.sortDate) {
			return -1
		}
		if a.sortDate.After(b.sortDate) {
			return 1
		}
	}
	la := strings.ToLower(a.label)
	lb := strings.ToLower(b.label)
	if la < lb {
		return -1
	}
	if la > lb {
		return 1
	}
	if a.label < b.label {
		return -1
	}
	if a.label > b.label {
		return 1
	}
	return 0
}

// xlsxPivotApplyNodeFilters 对透视轴单层子节点列表应用标签筛选、值筛选与TopN/BottomN筛选
// 入参: nodes 候选子节点切片, filters 筛选规则切片, dataFields 值字段列表, baseFieldNames 基础字段名, calcFields 计算字段列表, nBase 基础字段数
// 返回: []*xlsxPivotAxisNode 过滤后的子节点切片
func xlsxPivotApplyNodeFilters(nodes []*xlsxPivotAxisNode, filters []PivotFilter, dataFields []PivotDataField, baseFieldNames []string, calcFields []PivotCalculatedField, nBase int) []*xlsxPivotAxisNode {
	cur := nodes
	for _, flt := range filters {
		if len(cur) == 0 {
			break
		}
		ft := strings.ToLower(strings.TrimSpace(flt.Type))
		dfIdx := flt.DataFieldIdx
		if dfIdx < 0 || dfIdx >= len(dataFields) {
			dfIdx = 0
		}
		evalNodeVal := func(n *xlsxPivotAxisNode) (float64, bool) {
			if len(dataFields) == 0 {
				return 0, false
			}
			return xlsxPivotEvalDataField(n.records, dataFields[dfIdx], baseFieldNames, calcFields, nBase)
		}
		switch ft {
		case "count", "percent", "sum":
			type scored struct {
				node *xlsxPivotAxisNode
				val  float64
				idx  int
			}
			arr := make([]scored, 0, len(cur))
			totalPos := 0.0
			for idx, n := range cur {
				v, _ := evalNodeVal(n)
				arr = append(arr, scored{node: n, val: v, idx: idx})
				totalPos += v
			}
			isTop := flt.Top
			sort.SliceStable(arr, func(i, j int) bool {
				if isTop {
					return arr[i].val > arr[j].val
				}
				return arr[i].val < arr[j].val
			})
			keep := make(map[*xlsxPivotAxisNode]bool)
			switch ft {
			case "count":
				lim := int(math.Round(flt.Value1))
				if lim < 0 {
					lim = 0
				}
				if lim > len(arr) {
					lim = len(arr)
				}
				for i := 0; i < lim; i++ {
					keep[arr[i].node] = true
				}
			case "percent":
				if flt.Value1 <= 0 {
					break
				}
				target := totalPos * flt.Value1 / 100.0
				if target <= 0 {
					break
				}
				acc := 0.0
				for i := 0; i < len(arr); i++ {
					keep[arr[i].node] = true
					acc += arr[i].val
					if acc >= target {
						break
					}
				}
			case "sum":
				if flt.Value1 <= 0 {
					break
				}
				acc := 0.0
				for i := 0; i < len(arr); i++ {
					keep[arr[i].node] = true
					acc += arr[i].val
					if acc >= flt.Value1 {
						break
					}
				}
			}
			var next []*xlsxPivotAxisNode
			for _, n := range cur {
				if keep[n] {
					next = append(next, n)
				}
			}
			cur = next
		case "valueequal", "valuenotequal", "valuegreaterthan", "valuegreaterthanorequal", "valuelessthan", "valuelessthanorequal", "valuebetween", "valuenotbetween":
			var next []*xlsxPivotAxisNode
			for _, n := range cur {
				v, ok := evalNodeVal(n)
				if !ok {
					continue
				}
				pass := false
				switch ft {
				case "valueequal":
					pass = math.Abs(v-flt.Value1) <= 1e-9
				case "valuenotequal":
					pass = math.Abs(v-flt.Value1) > 1e-9
				case "valuegreaterthan":
					pass = v > flt.Value1
				case "valuegreaterthanorequal":
					pass = v >= flt.Value1
				case "valuelessthan":
					pass = v < flt.Value1
				case "valuelessthanorequal":
					pass = v <= flt.Value1
				case "valuebetween":
					pass = v >= flt.Value1 && v <= flt.Value2
				case "valuenotbetween":
					pass = v < flt.Value1 || v > flt.Value2
				}
				if pass {
					next = append(next, n)
				}
			}
			cur = next
		case "captionequal", "captionnotequal", "captionbeginswith", "captionnotbeginswith", "captionendswith", "captionnotendswith", "captioncontains", "captionnotcontains", "captionbetween", "captionnotbetween":
			s1 := strings.ToLower(flt.StringValue1)
			s2 := strings.ToLower(flt.StringValue2)
			var next []*xlsxPivotAxisNode
			for _, n := range cur {
				lbl := strings.ToLower(n.label)
				pass := false
				switch ft {
				case "captionequal":
					pass = lbl == s1
				case "captionnotequal":
					pass = lbl != s1
				case "captionbeginswith":
					pass = strings.HasPrefix(lbl, s1)
				case "captionnotbeginswith":
					pass = !strings.HasPrefix(lbl, s1)
				case "captionendswith":
					pass = strings.HasSuffix(lbl, s1)
				case "captionnotendswith":
					pass = !strings.HasSuffix(lbl, s1)
				case "captioncontains":
					pass = strings.Contains(lbl, s1)
				case "captionnotcontains":
					pass = !strings.Contains(lbl, s1)
				case "captionbetween":
					pass = lbl >= s1 && lbl <= s2
				case "captionnotbetween":
					pass = lbl < s1 || lbl > s2
				}
				if pass {
					next = append(next, n)
				}
			}
			cur = next
		}
	}
	return cur
}

// xlsxPivotBuildAxisTree 递归构建多级透视行轴或列轴树并完成各层筛选与类型感知/按值排序
// 入参: parent 父节点指针, recs 当前作用域记录切片, axisFields 轴字段索引切片, depth 当前层级, pt 透视表定义, dataFields 值字段列表, baseFieldNames 基础字段名, nBase 基础字段数
// 返回: []*xlsxPivotAxisNode 当前层有序子节点切片
func xlsxPivotBuildAxisTree(parent *xlsxPivotAxisNode, recs []*xlsxPivotRecord, axisFields []int, depth int, pt *PivotTable, dataFields []PivotDataField, baseFieldNames []string, nBase int) []*xlsxPivotAxisNode {
	if depth >= len(axisFields) || len(recs) == 0 {
		return nil
	}
	fi := axisFields[depth]
	var nodes []*xlsxPivotAxisNode
	byLabel := make(map[string]*xlsxPivotAxisNode)
	for _, rec := range recs {
		lbl := ""
		if fi >= 0 && fi < len(rec.texts) {
			lbl = rec.texts[fi]
		}
		node := byLabel[lbl]
		if node == nil {
			node = &xlsxPivotAxisNode{
				fieldIdx: fi,
				depth:    depth,
				label:    lbl,
				parent:   parent,
			}
			if fi >= 0 && fi < len(rec.hasSK) && rec.hasSK[fi] {
				node.hasNum = true
				node.sortNum = rec.sortKs[fi]
			} else if fi >= 0 && fi < len(rec.isNum) && rec.isNum[fi] {
				node.hasNum = true
				node.sortNum = rec.nums[fi]
			} else if fi >= 0 && fi < len(rec.isDate) && rec.isDate[fi] {
				node.hasDate = true
				node.sortDate = rec.dates[fi]
			}
			byLabel[lbl] = node
			nodes = append(nodes, node)
		}
		node.records = append(node.records, rec)
	}
	var pf PivotField
	if fi >= 0 && fi < len(pt.Fields) {
		pf = pt.Fields[fi]
	}
	if len(pf.Filters) > 0 {
		nodes = xlsxPivotApplyNodeFilters(nodes, pf.Filters, dataFields, baseFieldNames, pt.CalculatedFields, nBase)
	}
	st := strings.ToLower(strings.TrimSpace(pf.SortType))
	if pf.SortByDataField != nil && *pf.SortByDataField >= 0 && *pf.SortByDataField < len(dataFields) {
		df := dataFields[*pf.SortByDataField]
		valMap := make(map[*xlsxPivotAxisNode]float64, len(nodes))
		for _, n := range nodes {
			v, _ := xlsxPivotEvalDataField(n.records, df, baseFieldNames, pt.CalculatedFields, nBase)
			valMap[n] = v
		}
		desc := st == "descending"
		sort.SliceStable(nodes, func(i, j int) bool {
			vi, vj := valMap[nodes[i]], valMap[nodes[j]]
			if vi != vj {
				if desc {
					return vi > vj
				}
				return vi < vj
			}
			return xlsxPivotCompareNodes(nodes[i], nodes[j]) < 0
		})
	} else if st != "manual" {
		desc := st == "descending"
		sort.SliceStable(nodes, func(i, j int) bool {
			cmp := xlsxPivotCompareNodes(nodes[i], nodes[j])
			if desc {
				return cmp > 0
			}
			return cmp < 0
		})
	}
	for idx, n := range nodes {
		n.sibIdx = idx
		if depth+1 < len(axisFields) {
			n.children = xlsxPivotBuildAxisTree(n, n.records, axisFields, depth+1, pt, dataFields, baseFieldNames, nBase)
			if len(n.children) > 0 {
				var kept []*xlsxPivotRecord
				for _, ch := range n.children {
					kept = append(kept, ch.records...)
				}
				n.records = kept
			} else {
				n.records = nil
			}
		}
	}
	if depth+1 < len(axisFields) {
		var nonEmpty []*xlsxPivotAxisNode
		for _, n := range nodes {
			if len(n.children) > 0 {
				n.sibIdx = len(nonEmpty)
				nonEmpty = append(nonEmpty, n)
			}
		}
		nodes = nonEmpty
	}
	return nodes
}

// xlsxPivotFieldShowSubtotal 判断透视字段非末级节点是否输出小计行或列
// 入参: pt 透视表定义, fieldIdx 字段索引
// 返回: bool 是否输出小计
func xlsxPivotFieldShowSubtotal(pt *PivotTable, fieldIdx int) bool {
	if fieldIdx < 0 || fieldIdx >= len(pt.Fields) {
		return true
	}
	pf := pt.Fields[fieldIdx]
	if pf.ShowSubtotals != nil {
		return *pf.ShowSubtotals
	}
	return true
}

// xlsxPivotFieldSubtotalTop 判断透视字段在Outline/Compact布局下小计是否置于节点顶部
// 入参: pt 透视表定义, fieldIdx 字段索引
// 返回: bool 是否顶部显示小计
func xlsxPivotFieldSubtotalTop(pt *PivotTable, fieldIdx int) bool {
	if fieldIdx < 0 || fieldIdx >= len(pt.Fields) {
		return true
	}
	pf := pt.Fields[fieldIdx]
	if pf.SubtotalTop != nil {
		return *pf.SubtotalTop
	}
	return true
}

// xlsxPivotExpandRowTree 按Compact、Outline或Tabular报表布局将行轴树展开为有序输出行切片（含各级小计行）
// 入参: nodes 当前层节点切片, depth 当前深度, nLevels 行字段总级数, layout 布局模式(compact/outline/tabular), pt 透视表定义, prefixLabels Tabular首行携带的父列标签, out 输出行切片指针
func xlsxPivotExpandRowTree(nodes []*xlsxPivotAxisNode, depth, nLevels int, layout string, pt *PivotTable, prefixLabels []string, out *[]xlsxPivotRowLine) {
	for _, n := range nodes {
		isLeaf := depth == nLevels-1 || len(n.children) == 0
		switch layout {
		case "compact":
			if isLeaf {
				*out = append(*out, xlsxPivotRowLine{
					labels:  []string{n.label},
					indent:  depth,
					node:    n,
					records: n.records,
				})
			} else {
				showSub := xlsxPivotFieldShowSubtotal(pt, n.fieldIdx)
				subTop := xlsxPivotFieldSubtotalTop(pt, n.fieldIdx)
				var topRecs []*xlsxPivotRecord
				if showSub && subTop {
					topRecs = n.records
				}
				*out = append(*out, xlsxPivotRowLine{
					labels:     []string{n.label},
					indent:     depth,
					node:       n,
					isSubtotal: showSub && subTop,
					records:    topRecs,
				})
				xlsxPivotExpandRowTree(n.children, depth+1, nLevels, layout, pt, nil, out)
				if showSub && !subTop {
					*out = append(*out, xlsxPivotRowLine{
						labels:     []string{n.label + " Total"},
						indent:     depth,
						node:       n,
						isSubtotal: true,
						records:    n.records,
					})
				}
			}
		case "outline":
			lbls := make([]string, nLevels)
			lbls[depth] = n.label
			if isLeaf {
				*out = append(*out, xlsxPivotRowLine{
					labels:  lbls,
					node:    n,
					records: n.records,
				})
			} else {
				showSub := xlsxPivotFieldShowSubtotal(pt, n.fieldIdx)
				subTop := xlsxPivotFieldSubtotalTop(pt, n.fieldIdx)
				var topRecs []*xlsxPivotRecord
				if showSub && subTop {
					topRecs = n.records
				}
				*out = append(*out, xlsxPivotRowLine{
					labels:     lbls,
					node:       n,
					isSubtotal: showSub && subTop,
					records:    topRecs,
				})
				xlsxPivotExpandRowTree(n.children, depth+1, nLevels, layout, pt, nil, out)
				if showSub && !subTop {
					subLbls := make([]string, nLevels)
					subLbls[depth] = n.label + " Total"
					*out = append(*out, xlsxPivotRowLine{
						labels:     subLbls,
						node:       n,
						isSubtotal: true,
						records:    n.records,
					})
				}
			}
		default:
			if isLeaf {
				lbls := make([]string, nLevels)
				for i := 0; i < depth && i < len(prefixLabels); i++ {
					lbls[i] = prefixLabels[i]
				}
				lbls[depth] = n.label
				*out = append(*out, xlsxPivotRowLine{
					labels:  lbls,
					node:    n,
					records: n.records,
				})
			} else {
				firstPrefix := make([]string, depth+1)
				for i := 0; i < depth && i < len(prefixLabels); i++ {
					firstPrefix[i] = prefixLabels[i]
				}
				firstPrefix[depth] = n.label
				for ci, ch := range n.children {
					var pfx []string
					if ci == 0 {
						pfx = firstPrefix
					}
					xlsxPivotExpandRowTree([]*xlsxPivotAxisNode{ch}, depth+1, nLevels, layout, pt, pfx, out)
				}
				if xlsxPivotFieldShowSubtotal(pt, n.fieldIdx) {
					subLbls := make([]string, nLevels)
					subLbls[depth] = n.label + " Total"
					*out = append(*out, xlsxPivotRowLine{
						labels:     subLbls,
						node:       n,
						isSubtotal: true,
						records:    n.records,
					})
				}
			}
		}
	}
}

// xlsxPivotExpandColTree 递归展开多级列轴树为有序叶子列与各级小计列切片
// 入参: nodes 当前层节点切片, depth 当前深度, nLevels 列字段总级数, pt 透视表定义, pathLabels 当前层级标签路径, out 输出列切片指针
func xlsxPivotExpandColTree(nodes []*xlsxPivotAxisNode, depth, nLevels int, pt *PivotTable, pathLabels []string, out *[]xlsxPivotColLeaf) {
	for _, n := range nodes {
		nextPath := make([]string, len(pathLabels)+1)
		copy(nextPath, pathLabels)
		nextPath[len(pathLabels)] = n.label
		if depth == nLevels-1 || len(n.children) == 0 {
			*out = append(*out, xlsxPivotColLeaf{
				labels:  nextPath,
				node:    n,
				records: n.records,
			})
			continue
		}
		xlsxPivotExpandColTree(n.children, depth+1, nLevels, pt, nextPath, out)
		if xlsxPivotFieldShowSubtotal(pt, n.fieldIdx) {
			subPath := make([]string, nLevels)
			copy(subPath, pathLabels)
			subPath[depth] = n.label + " Total"
			*out = append(*out, xlsxPivotColLeaf{
				labels:     subPath,
				node:       n,
				isSubtotal: true,
				records:    n.records,
			})
		}
	}
}

// xlsxPivotIntersectRecords 计算行节点记录集与列节点记录集的交集切片
// 入参: a 行记录切片, b 列记录切片
// 返回: []*xlsxPivotRecord 交集记录切片
func xlsxPivotIntersectRecords(a, b []*xlsxPivotRecord) []*xlsxPivotRecord {
	if len(a) == 0 || len(b) == 0 {
		return nil
	}
	if len(a) > len(b) {
		a, b = b, a
	}
	set := make(map[*xlsxPivotRecord]bool, len(a))
	for _, r := range a {
		set[r] = true
	}
	var out []*xlsxPivotRecord
	for _, r := range b {
		if set[r] {
			out = append(out, r)
		}
	}
	return out
}

// xlsxParseChartFormulaRef 解析工作表单元格区域公式（如Sheet1!$A$2:$A$5或'Sales Data'!B2:C5）为目标工作表与零基区域
// 入参: wb 工作簿对象, defaultSheet 缺省工作表指针, formula 图表引用公式
// 返回: *Sheet 目标工作表指针, CellRange 零基单元格区域, bool 是否解析成功
func xlsxParseChartFormulaRef(wb *Workbook, defaultSheet *Sheet, formula string) (*Sheet, CellRange, bool) {
	s := strings.TrimSpace(formula)
	s = strings.TrimPrefix(s, "=")
	s = strings.TrimSpace(s)
	if len(s) >= 2 && s[0] == '(' && s[len(s)-1] == ')' {
		s = strings.TrimSpace(s[1 : len(s)-1])
	}
	if s == "" {
		return nil, CellRange{}, false
	}
	targetSheet := defaultSheet
	refPart := s
	if bang := strings.LastIndexByte(s, '!'); bang > 0 {
		shName := strings.TrimSpace(s[:bang])
		refPart = strings.TrimSpace(s[bang+1:])
		if len(shName) >= 2 && shName[0] == '\'' && shName[len(shName)-1] == '\'' {
			shName = strings.ReplaceAll(shName[1:len(shName)-1], "''", "'")
		}
		if wb != nil && shName != "" {
			if found := wb.SheetByName(shName); found != nil {
				targetSheet = found
			} else {
				return nil, CellRange{}, false
			}
		}
	}
	if targetSheet == nil {
		return nil, CellRange{}, false
	}
	rng, ok := xlsxParseRangeRef(refPart)
	if !ok {
		return nil, CellRange{}, false
	}
	return targetSheet, rng, true
}

// xlsxEvalChartRefStrings 从工作簿按图表分类引用公式提取最新分类字符串及多级分类数组
// 入参: wb 工作簿对象, defaultSheet 缺省工作表指针, formula 分类区域公式
// 返回: []string 扁平分类文本切片, [][]string 多级分类文本切片（单维时为nil）, bool 是否求值成功
func xlsxEvalChartRefStrings(wb *Workbook, defaultSheet *Sheet, formula string) ([]string, [][]string, bool) {
	sh, rng, ok := xlsxParseChartFormulaRef(wb, defaultSheet, formula)
	if !ok {
		return nil, nil, false
	}
	nRows := rng.EndRow - rng.StartRow + 1
	nCols := rng.EndCol - rng.StartCol + 1
	cellStr := func(r, c int) string {
		cell := sh.Cell(r, c)
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	}
	if nRows > 1 && nCols > 1 {
		levels := make([][]string, nCols)
		flat := make([]string, nRows)
		for ci := 0; ci < nCols; ci++ {
			levels[ci] = make([]string, nRows)
			for ri := 0; ri < nRows; ri++ {
				levels[ci][ri] = cellStr(rng.StartRow+ri, rng.StartCol+ci)
			}
		}
		for ri := 0; ri < nRows; ri++ {
			var parts []string
			for ci := 0; ci < nCols; ci++ {
				if levels[ci][ri] != "" {
					parts = append(parts, levels[ci][ri])
				}
			}
			flat[ri] = strings.Join(parts, " ")
		}
		return flat, levels, true
	}
	out := make([]string, 0, nRows*nCols)
	for r := rng.StartRow; r <= rng.EndRow; r++ {
		for c := rng.StartCol; c <= rng.EndCol; c++ {
			out = append(out, cellStr(r, c))
		}
	}
	return out, nil, true
}

// xlsxEvalChartRefFloats 从工作簿按图表数值引用公式提取最新浮点数值切片
// 入参: wb 工作簿对象, defaultSheet 缺省工作表指针, formula 数值区域公式
// 返回: []float64 数值切片, bool 是否求值成功
func xlsxEvalChartRefFloats(wb *Workbook, defaultSheet *Sheet, formula string) ([]float64, bool) {
	sh, rng, ok := xlsxParseChartFormulaRef(wb, defaultSheet, formula)
	if !ok {
		return nil, false
	}
	nRows := rng.EndRow - rng.StartRow + 1
	nCols := rng.EndCol - rng.StartCol + 1
	out := make([]float64, 0, nRows*nCols)
	for r := rng.StartRow; r <= rng.EndRow; r++ {
		for c := rng.StartCol; c <= rng.EndCol; c++ {
			cell := sh.Cell(r, c)
			if fv, okNum := xlsxCellSortNumeric(cell); okNum {
				out = append(out, fv)
				continue
			}
			cand := strings.TrimSpace(cell.Raw)
			if cand == "" {
				cand = strings.TrimSpace(cell.Text)
			}
			if cand == "" {
				out = append(out, math.NaN())
				continue
			}
			if fv, err := strconv.ParseFloat(cand, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				out = append(out, fv)
			} else {
				out = append(out, math.NaN())
			}
		}
	}
	return out, true
}

// alloc 按规范化扩展名与SHA-256摘要在工作簿媒体去重池中分配或复用xl/media/imageN.*路径
// 入参: data 媒体原始字节切片, format 媒体扩展名提示
// 返回: partPath 完整OPC部件路径, relFromXL 相对xl/路径, relFromSub 相对xl/子目录路径, ext 规范扩展名, mime MIME内容类型, isNew 是否为首次分配需写出字节
func (p *xlsxMediaPool) alloc(data []byte, format string) (partPath, relFromXL, relFromSub, ext, mime string, isNew bool) {
	ext, mime = normalizeImageExtAndCT(data, format)
	partPath, isNew = p.pool.add(ext, data)
	relXL := strings.TrimPrefix(partPath, "xl/")
	return partPath, relXL, "../" + relXL, ext, mime, isNew
}

// skipSpaces 跳过透视表计算字段公式中的空白字符
func (p *xlsxPivotCalcParser) skipSpaces() {
	for p.pos < len(p.src) && (p.src[p.pos] == ' ' || p.src[p.pos] == '\t' || p.src[p.pos] == '\r' || p.src[p.pos] == '\n') {
		p.pos++
	}
}

// parseCompare 解析透视表计算字段公式中的比较表达式
// 返回: float64 比较结果或算术值
func (p *xlsxPivotCalcParser) parseCompare() float64 {
	if p.depth >= 128 {
		p.err = true
		return 0
	}
	p.depth++
	defer func() { p.depth-- }()
	left := p.parseAddSub()
	for !p.err {
		p.skipSpaces()
		if p.pos >= len(p.src) {
			break
		}
		op := ""
		if p.pos+1 < len(p.src) {
			two := p.src[p.pos : p.pos+2]
			if two == "<=" || two == ">=" || two == "<>" || two == "!=" {
				op = two
				p.pos += 2
			}
		}
		if op == "" && (p.src[p.pos] == '=' || p.src[p.pos] == '<' || p.src[p.pos] == '>') {
			op = p.src[p.pos : p.pos+1]
			p.pos++
		}
		if op == "" {
			break
		}
		right := p.parseAddSub()
		ok := false
		switch op {
		case "=":
			ok = math.Abs(left-right) <= 1e-12
		case "<>", "!=":
			ok = math.Abs(left-right) > 1e-12
		case "<":
			ok = left < right
		case "<=":
			ok = left <= right
		case ">":
			ok = left > right
		case ">=":
			ok = left >= right
		}
		if ok {
			left = 1
		} else {
			left = 0
		}
	}
	return left
}

// parseAddSub 解析透视表计算字段公式中的加减运算
// 返回: float64 运算结果
func (p *xlsxPivotCalcParser) parseAddSub() float64 {
	v := p.parseMulDiv()
	for !p.err {
		p.skipSpaces()
		if p.pos >= len(p.src) {
			break
		}
		ch := p.src[p.pos]
		if ch != '+' && ch != '-' {
			break
		}
		p.pos++
		rhs := p.parseMulDiv()
		if ch == '+' {
			v += rhs
		} else {
			v -= rhs
		}
	}
	return v
}

// parseMulDiv 解析透视表计算字段公式中的乘除运算
// 返回: float64 运算结果
func (p *xlsxPivotCalcParser) parseMulDiv() float64 {
	v := p.parsePow()
	for !p.err {
		p.skipSpaces()
		if p.pos >= len(p.src) {
			break
		}
		ch := p.src[p.pos]
		if ch != '*' && ch != '/' {
			break
		}
		p.pos++
		rhs := p.parsePow()
		if ch == '*' {
			v *= rhs
		} else {
			if rhs == 0 {
				p.err = true
				return 0
			}
			v /= rhs
		}
	}
	return v
}

// parsePow 解析透视表计算字段公式中的乘方运算
// 返回: float64 运算结果
func (p *xlsxPivotCalcParser) parsePow() float64 {
	if p.depth >= 128 {
		p.err = true
		return 0
	}
	p.depth++
	defer func() { p.depth-- }()
	v := p.parseUnary()
	p.skipSpaces()
	if !p.err && p.pos < len(p.src) && p.src[p.pos] == '^' {
		p.pos++
		exp := p.parsePow()
		return math.Pow(v, exp)
	}
	return v
}

// parseUnary 解析透视表计算字段公式中的一元正负号
// 返回: float64 运算结果
func (p *xlsxPivotCalcParser) parseUnary() float64 {
	if p.depth >= 128 {
		p.err = true
		return 0
	}
	p.depth++
	defer func() { p.depth-- }()
	p.skipSpaces()
	if p.pos < len(p.src) {
		if p.src[p.pos] == '+' {
			p.pos++
			return p.parseUnary()
		}
		if p.src[p.pos] == '-' {
			p.pos++
			return -p.parseUnary()
		}
	}
	return p.parsePrimary()
}

// parsePrimary 解析透视表计算字段公式中的数字字面量、括号分组、字段引用与函数调用
// 返回: float64 原子项求值结果
func (p *xlsxPivotCalcParser) parsePrimary() float64 {
	p.skipSpaces()
	if p.pos >= len(p.src) {
		p.err = true
		return 0
	}
	ch := p.src[p.pos]
	if ch == '(' {
		p.pos++
		v := p.parseCompare()
		p.skipSpaces()
		if p.pos < len(p.src) && p.src[p.pos] == ')' {
			p.pos++
		} else {
			p.err = true
		}
		return v
	}
	if (ch >= '0' && ch <= '9') || ch == '.' {
		start := p.pos
		for p.pos < len(p.src) && ((p.src[p.pos] >= '0' && p.src[p.pos] <= '9') || p.src[p.pos] == '.') {
			p.pos++
		}
		if p.pos < len(p.src) && (p.src[p.pos] == 'e' || p.src[p.pos] == 'E') {
			p.pos++
			if p.pos < len(p.src) && (p.src[p.pos] == '+' || p.src[p.pos] == '-') {
				p.pos++
			}
			for p.pos < len(p.src) && p.src[p.pos] >= '0' && p.src[p.pos] <= '9' {
				p.pos++
			}
		}
		fv, err := strconv.ParseFloat(p.src[start:p.pos], 64)
		if err != nil {
			p.err = true
			return 0
		}
		if p.pos < len(p.src) && p.src[p.pos] == '%' {
			p.pos++
			fv /= 100.0
		}
		return fv
	}
	if ch == '\'' || ch == '[' {
		endCh := byte('\'')
		if ch == '[' {
			endCh = ']'
		}
		p.pos++
		start := p.pos
		for p.pos < len(p.src) && p.src[p.pos] != endCh {
			p.pos++
		}
		name := p.src[start:p.pos]
		if p.pos < len(p.src) && p.src[p.pos] == endCh {
			p.pos++
		}
		return p.fields[strings.ToLower(strings.TrimSpace(name))]
	}
	if xlsxIsFormulaIdentStart(ch) {
		start := p.pos
		for p.pos < len(p.src) && xlsxIsFormulaIdentPart(p.src[p.pos]) {
			p.pos++
		}
		ident := p.src[start:p.pos]
		p.skipSpaces()
		if p.pos < len(p.src) && p.src[p.pos] == '(' {
			return p.parseFuncCall(strings.ToUpper(ident))
		}
		if v, ok := p.fields[strings.ToLower(ident)]; ok {
			return v
		}
		if strings.EqualFold(ident, "TRUE") {
			return 1
		}
		if strings.EqualFold(ident, "FALSE") {
			return 0
		}
		return 0
	}
	p.err = true
	return 0
}

// parseFuncCall 解析并求值透视表计算字段中的常用Excel函数调用
// 入参: fn 大写函数名
// 返回: float64 函数求值结果
func (p *xlsxPivotCalcParser) parseFuncCall(fn string) float64 {
	p.pos++
	var args []float64
	var argErrs []bool
	p.skipSpaces()
	if p.pos < len(p.src) && p.src[p.pos] == ')' {
		p.pos++
	} else {
		for p.pos < len(p.src) {
			prevErr := p.err
			p.err = false
			v := p.parseCompare()
			args = append(args, v)
			argErrs = append(argErrs, p.err)
			p.err = prevErr
			p.skipSpaces()
			if p.pos < len(p.src) && p.src[p.pos] == ',' {
				p.pos++
				continue
			}
			if p.pos < len(p.src) && p.src[p.pos] == ')' {
				p.pos++
			} else {
				p.err = true
			}
			break
		}
	}
	switch fn {
	case "IFERROR":
		if len(args) >= 2 {
			if argErrs[0] {
				if argErrs[1] {
					p.err = true
					return 0
				}
				return args[1]
			}
			return args[0]
		}
	case "IF":
		if len(args) >= 2 {
			if argErrs[0] {
				p.err = true
				return 0
			}
			if args[0] != 0 {
				if argErrs[1] {
					p.err = true
					return 0
				}
				return args[1]
			}
			if len(args) >= 3 {
				if argErrs[2] {
					p.err = true
					return 0
				}
				return args[2]
			}
			return 0
		}
	}
	for _, ae := range argErrs {
		if ae {
			p.err = true
			return 0
		}
	}
	switch fn {
	case "ABS":
		if len(args) >= 1 {
			return math.Abs(args[0])
		}
	case "ROUND":
		if len(args) >= 1 {
			d := 0.0
			if len(args) >= 2 {
				d = args[1]
			}
			pow := math.Pow(10, d)
			return math.Round(args[0]*pow) / pow
		}
	case "SUM":
		s := 0.0
		for _, a := range args {
			s += a
		}
		return s
	case "MAX":
		if len(args) > 0 {
			m := args[0]
			for _, a := range args[1:] {
				if a > m {
					m = a
				}
			}
			return m
		}
	case "MIN":
		if len(args) > 0 {
			m := args[0]
			for _, a := range args[1:] {
				if a < m {
					m = a
				}
			}
			return m
		}
	}
	p.err = true
	return 0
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
		if e.fgTheme != nil {
			kb.WriteString(":t")
			kb.WriteString(strconv.Itoa(e.fgTheme.Theme))
			kb.WriteByte(',')
			kb.WriteString(strconv.Itoa(int(math.Round(e.fgTheme.Tint * 1000.0))))
		}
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
	if e.fgTheme != nil {
		tc := *e.fgTheme
		cp.fgTheme = &tc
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
	if base.FontThemeColor != nil {
		fk.hasThemeClr = true
		fk.themeIdx = base.FontThemeColor.Theme
		fk.themeTintMill = int(math.Round(base.FontThemeColor.Tint * 1000.0))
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
		fillID = b.addFill(xlsxFillEntry{pattern: base.FillPattern, fgHex: fgHex, fgTheme: base.FillThemeColor, bgHex: bgHex})
	} else if base.FillThemeColor != nil {
		fgHex := ""
		if base.FillColor != nil {
			fgHex = xlsxColorToARGBHex(*base.FillColor)
		}
		fillID = b.addFill(xlsxFillEntry{pattern: "solid", fgHex: fgHex, fgTheme: base.FillThemeColor})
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

// buildXML 严格按ECMA-376第18.8节元素顺序生成包含主题色、渐变、图案、对角边框、命名样式、自定义表样式、dxfs与调色板的xl/styles.xml
// 返回: []byte styles.xml字节切片
func (b *xlsxStyleBuilder) buildXML() []byte {
	type tableStyleElemRef struct {
		elemType string
		dxfID    int
	}
	type tableStyleBuild struct {
		name  string
		pivot bool
		table bool
		elems []tableStyleElemRef
	}
	var builtTableStyles []tableStyleBuild
	for _, ts := range b.customTableStyles {
		if ts.Name == "" || len(ts.Elements) == 0 {
			continue
		}
		elKeys := make([]string, 0, len(ts.Elements))
		for k := range ts.Elements {
			elKeys = append(elKeys, k)
		}
		sort.Strings(elKeys)
		tb := tableStyleBuild{name: ts.Name, pivot: ts.Pivot, table: ts.Table}
		for _, k := range elKeys {
			tb.elems = append(tb.elems, tableStyleElemRef{elemType: k, dxfID: b.addDxf(ts.Elements[k])})
		}
		builtTableStyles = append(builtTableStyles, tb)
	}
	type namedStyleRec struct {
		ns      WorkbookNamedStyle
		styleXf xlsxXfKey
	}
	var namedRecs []namedStyleRec
	hasNormal := false
	for _, ns := range b.namedStyles {
		if ns.Name == "" {
			continue
		}
		var xf xlsxXfKey
		if ns.Style != nil {
			idx := b.addStyle(ns.Style)
			xf = b.xfs[idx]
		}
		if strings.EqualFold(ns.Name, "Normal") && (!ns.HasBuiltinID || ns.BuiltinID == 0) {
			hasNormal = true
		}
		namedRecs = append(namedRecs, namedStyleRec{ns: ns, styleXf: xf})
	}
	if !hasNormal {
		namedRecs = append([]namedStyleRec{{
			ns: WorkbookNamedStyle{Name: "Normal", BuiltinID: 0, HasBuiltinID: true},
		}}, namedRecs...)
	}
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
		buf = xlsxAppendStyleFontXML(buf, f)
	}
	buf = append(buf, `</fonts>`...)
	buf = append(buf, `<fills count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.fills)), 10)
	buf = append(buf, `">`...)
	for _, fl := range b.fills {
		buf = xlsxAppendStyleFillXML(buf, fl)
	}
	buf = append(buf, `</fills>`...)
	buf = append(buf, `<borders count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.borders)), 10)
	buf = append(buf, `">`...)
	for _, bd := range b.borders {
		buf = xlsxAppendStyleBorderXML(buf, bd)
	}
	buf = append(buf, `</borders>`...)
	buf = append(buf, `<cellStyleXfs count="`...)
	buf = strconv.AppendInt(buf, int64(len(namedRecs)), 10)
	buf = append(buf, `">`...)
	for _, nr := range namedRecs {
		xf := nr.styleXf
		buf = append(buf, `<xf numFmtId="`...)
		buf = strconv.AppendInt(buf, int64(xf.numFmtID), 10)
		buf = append(buf, `" fontId="`...)
		buf = strconv.AppendInt(buf, int64(xf.fontID), 10)
		buf = append(buf, `" fillId="`...)
		buf = strconv.AppendInt(buf, int64(xf.fillID), 10)
		buf = append(buf, `" borderId="`...)
		buf = strconv.AppendInt(buf, int64(xf.borderID), 10)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</cellStyleXfs>`...)
	buf = append(buf, `<cellXfs count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.xfs)), 10)
	buf = append(buf, `">`...)
	for _, xf := range b.xfs {
		buf = xlsxAppendStyleXfXML(buf, xf, xf.numFmtID, xf.fontID, xf.fillID, xf.borderID)
	}
	buf = append(buf, `</cellXfs><cellStyles count="`...)
	buf = strconv.AppendInt(buf, int64(len(namedRecs)), 10)
	buf = append(buf, `">`...)
	for idx, nr := range namedRecs {
		buf = append(buf, `<cellStyle name="`...)
		buf = xlsxAppendXStringXML(buf, nr.ns.Name)
		buf = append(buf, `" xfId="`...)
		buf = strconv.AppendInt(buf, int64(idx), 10)
		buf = append(buf, '"')
		if nr.ns.HasBuiltinID {
			buf = append(buf, ` builtinId="`...)
			buf = strconv.AppendInt(buf, int64(nr.ns.BuiltinID), 10)
			buf = append(buf, '"')
		}
		if nr.ns.OutlineLevel > 0 {
			buf = append(buf, ` iLevel="`...)
			buf = strconv.AppendInt(buf, int64(nr.ns.OutlineLevel), 10)
			buf = append(buf, '"')
		}
		if nr.ns.Hidden {
			buf = append(buf, ` hidden="1"`...)
		}
		buf = append(buf, `/>`...)
	}
	buf = append(buf, `</cellStyles><dxfs count="`...)
	buf = strconv.AppendInt(buf, int64(len(b.dxfs)), 10)
	buf = append(buf, `">`...)
	for _, d := range b.dxfs {
		buf = xlsxAppendDxfBodyXML(buf, "dxf", d)
	}
	buf = append(buf, `</dxfs>`...)
	if len(builtTableStyles) > 0 {
		buf = append(buf, `<tableStyles count="`...)
		buf = strconv.AppendInt(buf, int64(len(builtTableStyles)), 10)
		buf = append(buf, `" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16">`...)
		for _, tb := range builtTableStyles {
			buf = append(buf, `<tableStyle name="`...)
			buf = appendXMLEscaped(buf, tb.name)
			buf = append(buf, `" pivot="`...)
			if tb.pivot {
				buf = append(buf, '1')
			} else {
				buf = append(buf, '0')
			}
			buf = append(buf, `" table="`...)
			if tb.table {
				buf = append(buf, '1')
			} else {
				buf = append(buf, '0')
			}
			buf = append(buf, `" count="`...)
			buf = strconv.AppendInt(buf, int64(len(tb.elems)), 10)
			buf = append(buf, `">`...)
			for _, el := range tb.elems {
				buf = append(buf, `<tableStyleElement type="`...)
				buf = appendXMLEscaped(buf, el.elemType)
				buf = append(buf, `" dxfId="`...)
				buf = strconv.AppendInt(buf, int64(el.dxfID), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</tableStyle>`...)
		}
		buf = append(buf, `</tableStyles>`...)
	}
	if b.indexedColors != nil {
		buf = append(buf, `<colors><indexedColors>`...)
		for i := 0; i < 64; i++ {
			rgb := b.indexedColors[i]
			buf = append(buf, fmt.Sprintf(`<rgbColor rgb="00%02X%02X%02X"/>`, rgb[0], rgb[1], rgb[2])...)
		}
		buf = append(buf, `</indexedColors></colors>`...)
	}
	buf = append(buf, `</styleSheet>`...)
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
		return fmt.Errorf("%w: sheet %q already exists", ErrInvalidReference, target)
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
		return nil, fmt.Errorf("%w: sheet %q already exists", ErrInvalidReference, target)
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

// DeleteDefinedName 按名称删除工作簿中的定义名称（大小写不敏感）
// 入参: name 待删除定义名称
// 返回: error 空工作簿、无效名称或未找到错误
func (wb *Workbook) DeleteDefinedName(name string) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("%w: defined name", ErrInvalidReference)
	}
	removed := false
	kept := wb.DefinedNames[:0]
	for _, dn := range wb.DefinedNames {
		if strings.EqualFold(dn.Name, name) {
			removed = true
			continue
		}
		kept = append(kept, dn)
	}
	wb.DefinedNames = kept
	if !removed {
		return fmt.Errorf("%w: defined name %q", ErrNotFound, name)
	}
	return nil
}

// DefinedNameByName 按名称查找工作簿中的定义名称（大小写不敏感）
// 入参: name 定义名称
// 返回: *DefinedName 命中的定义名称指针, bool 是否命中
func (wb *Workbook) DefinedNameByName(name string) (*DefinedName, bool) {
	if wb == nil || strings.TrimSpace(name) == "" {
		return nil, false
	}
	for i := range wb.DefinedNames {
		if strings.EqualFold(wb.DefinedNames[i].Name, name) {
			return &wb.DefinedNames[i], true
		}
	}
	return nil, false
}

// RefreshPivotTables 根据源工作表或关联ListObject最新数据执行分级树聚合计算（支持Compact/Outline/Tabular布局、小计、类型感知与按值排序、TopN/值/标签筛选、日期与数值分组、计算字段、扩展ShowDataAs及Slicer/Timeline联动过滤）并同步刷新透视表区域与缓存字段项
// 返回: error 空工作簿错误
func (wb *Workbook) RefreshPivotTables() error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	for _, dstSheet := range wb.Sheets {
		if dstSheet == nil || len(dstSheet.PivotTables) == 0 {
			continue
		}
		for pi := range dstSheet.PivotTables {
			pt := &dstSheet.PivotTables[pi]
			srcSheet, srcRng, ok := xlsxResolvePivotSource(wb, pt)
			if !ok || srcSheet == nil || srcRng.EndRow <= srcRng.StartRow {
				continue
			}
			nBaseCols := srcRng.EndCol - srcRng.StartCol + 1
			if nBaseCols <= 0 {
				continue
			}
			headers := make([]string, nBaseCols)
			for ci := 0; ci < nBaseCols; ci++ {
				hc := srcSheet.Cell(srcRng.StartRow, srcRng.StartCol+ci)
				h := strings.TrimSpace(hc.Text)
				if h == "" {
					h = strings.TrimSpace(hc.Raw)
				}
				if h == "" {
					h = "Field" + strconv.Itoa(ci+1)
				}
				headers[ci] = h
			}
			totalFields := nBaseCols + len(pt.CalculatedFields)
			if len(pt.Fields) < totalFields {
				old := pt.Fields
				pt.Fields = make([]PivotField, totalFields)
				copy(pt.Fields, old)
			}
			for ci := 0; ci < nBaseCols; ci++ {
				if pt.Fields[ci].Name == "" {
					pt.Fields[ci].Name = headers[ci]
				}
			}
			for ci, cf := range pt.CalculatedFields {
				if pt.Fields[nBaseCols+ci].Name == "" {
					pt.Fields[nBaseCols+ci].Name = cf.Name
				}
			}
			hiddenByField := make(map[int]map[string]bool)
			for fi, f := range pt.Fields {
				if len(f.HiddenItems) > 0 {
					hm := make(map[string]bool, len(f.HiddenItems))
					for _, h := range f.HiddenItems {
						hm[strings.ToLower(h)] = true
					}
					hiddenByField[fi] = hm
				}
			}
			slicerAllowByField := make(map[int]map[string]bool)
			type tlRangeFilter struct {
				start    time.Time
				hasStart bool
				end      time.Time
				hasEnd   bool
			}
			timelineByField := make(map[int][]tlRangeFilter)
			findFieldByName := func(name string) int {
				want := strings.ToLower(strings.TrimSpace(name))
				if want == "" {
					return -1
				}
				for fi := 0; fi < nBaseCols; fi++ {
					if strings.ToLower(strings.TrimSpace(pt.Fields[fi].Name)) == want {
						return fi
					}
				}
				return -1
			}
			for _, sh := range wb.Sheets {
				if sh == nil {
					continue
				}
				for _, sl := range sh.Slicers {
					if len(sl.Items) == 0 {
						continue
					}
					matched := false
					for _, pn := range sl.PivotNames {
						if pt.Name != "" && strings.EqualFold(pn, pt.Name) {
							matched = true
							break
						}
					}
					if !matched && sl.TableName != "" && pt.SourceTable != "" && strings.EqualFold(sl.TableName, pt.SourceTable) {
						matched = true
					}
					if !matched {
						continue
					}
					fi := findFieldByName(sl.SourceField)
					if fi < 0 {
						fi = findFieldByName(sl.Caption)
					}
					if fi < 0 {
						fi = findFieldByName(sl.Name)
					}
					if fi < 0 {
						continue
					}
					allow := make(map[string]bool)
					for _, it := range sl.Items {
						if it.Selected {
							allow[strings.ToLower(strings.TrimSpace(it.Value))] = true
						}
					}
					if prev, exists := slicerAllowByField[fi]; exists {
						inter := make(map[string]bool)
						for k := range prev {
							if allow[k] {
								inter[k] = true
							}
						}
						slicerAllowByField[fi] = inter
					} else {
						slicerAllowByField[fi] = allow
					}
				}
				for _, tl := range sh.Timelines {
					if strings.TrimSpace(tl.SelectionStart) == "" && strings.TrimSpace(tl.SelectionEnd) == "" {
						continue
					}
					matched := false
					if len(tl.PivotNames) > 0 {
						for _, pn := range tl.PivotNames {
							if pt.Name != "" && strings.EqualFold(pn, pt.Name) {
								matched = true
								break
							}
						}
					} else if sh == dstSheet {
						matched = true
					} else if tl.CacheName != "" && pt.CacheID > 0 {
						if strings.Contains(strings.ToLower(tl.CacheName), strconv.Itoa(pt.CacheID)) {
							matched = true
						}
					}
					if !matched {
						continue
					}
					fi := findFieldByName(tl.SourceName)
					if fi < 0 {
						fi = findFieldByName(tl.Caption)
					}
					if fi < 0 {
						continue
					}
					tStart, okS := xlsxParseTimelineDateStr(tl.SelectionStart)
					tEnd, okE := xlsxParseTimelineDateStr(tl.SelectionEnd)
					if okE {
						rawEnd := strings.TrimSpace(tl.SelectionEnd)
						if !strings.Contains(rawEnd, ":") && tEnd.Hour() == 0 && tEnd.Minute() == 0 && tEnd.Second() == 0 && tEnd.Nanosecond() == 0 {
							if len(rawEnd) == 4 {
								tEnd = time.Date(tEnd.Year(), time.December, 31, 23, 59, 59, 999999999, tEnd.Location())
							} else if len(rawEnd) == 7 {
								nextM := tEnd.AddDate(0, 1, 0)
								tEnd = nextM.Add(-time.Nanosecond)
							} else {
								tEnd = time.Date(tEnd.Year(), tEnd.Month(), tEnd.Day(), 23, 59, 59, 999999999, tEnd.Location())
							}
						}
					}
					if okS || okE {
						if okS && okE && tEnd.Before(tStart) {
							tStart, tEnd = tEnd, tStart
						}
						timelineByField[fi] = append(timelineByField[fi], tlRangeFilter{
							start:    tStart,
							hasStart: okS,
							end:      tEnd,
							hasEnd:   okE,
						})
					}
				}
			}
			date1904 := srcSheet.isDate1904()
			var allRecs []*xlsxPivotRecord
			for r := srcRng.StartRow + 1; r <= srcRng.EndRow; r++ {
				rec := &xlsxPivotRecord{
					texts:  make([]string, nBaseCols),
					nums:   make([]float64, nBaseCols),
					isNum:  make([]bool, nBaseCols),
					dates:  make([]time.Time, nBaseCols),
					isDate: make([]bool, nBaseCols),
					sortKs: make([]float64, nBaseCols),
					hasSK:  make([]bool, nBaseCols),
				}
				for ci := 0; ci < nBaseCols; ci++ {
					cell := srcSheet.Cell(r, srcRng.StartCol+ci)
					txt := strings.TrimSpace(cell.Text)
					if txt == "" {
						txt = strings.TrimSpace(cell.Raw)
					}
					rec.texts[ci] = txt
					if fv, okNum := xlsxCellSortNumeric(cell); okNum {
						rec.nums[ci] = fv
						rec.isNum[ci] = true
					}
					if dt, okDt := xlsxPivotExtractCellDate(cell, date1904); okDt {
						rec.dates[ci] = dt
						rec.isDate[ci] = true
					}
				}
				allRecs = append(allRecs, rec)
			}
			for ci := 0; ci < nBaseCols; ci++ {
				if pt.Fields[ci].Grouping != nil {
					xlsxPivotApplyFieldGrouping(allRecs, ci, pt.Fields[ci].Grouping)
				}
			}
			allFieldItems := make([]map[string]bool, nBaseCols)
			allFieldOrder := make([][]string, nBaseCols)
			for ci := 0; ci < nBaseCols; ci++ {
				allFieldItems[ci] = make(map[string]bool)
			}
			var rows []*xlsxPivotRecord
			for _, rec := range allRecs {
				skip := false
				for ci := 0; ci < nBaseCols; ci++ {
					txt := rec.texts[ci]
					if !allFieldItems[ci][txt] {
						allFieldItems[ci][txt] = true
						allFieldOrder[ci] = append(allFieldOrder[ci], txt)
					}
					if want, hasPage := pt.PageFilterValues[ci]; hasPage && want != "" && !strings.EqualFold(txt, want) {
						skip = true
					}
					if hm := hiddenByField[ci]; hm != nil && hm[strings.ToLower(txt)] {
						skip = true
					}
					if allow, hasSl := slicerAllowByField[ci]; hasSl && !allow[strings.ToLower(txt)] {
						skip = true
					}
					if tls := timelineByField[ci]; len(tls) > 0 {
						if !rec.isDate[ci] {
							skip = true
						} else {
							dt := rec.dates[ci]
							for _, tr := range tls {
								if tr.hasStart && dt.Before(tr.start) {
									skip = true
									break
								}
								if tr.hasEnd && dt.After(tr.end) {
									skip = true
									break
								}
							}
						}
					}
				}
				if !skip {
					rows = append(rows, rec)
				}
			}
			for ci := 0; ci < nBaseCols; ci++ {
				pt.Fields[ci].Items = allFieldOrder[ci]
			}
			dataFields := pt.DataFields
			if len(dataFields) == 0 {
				dataFields = []PivotDataField{{Name: "Count", FieldIdx: 0, Subtotal: "count"}}
			}
			var rowFields []int
			for _, fi := range pt.RowFields {
				if fi >= 0 && fi < nBaseCols {
					rowFields = append(rowFields, fi)
				}
			}
			var colFields []int
			for _, fi := range pt.ColFields {
				if fi >= 0 && fi < nBaseCols {
					colFields = append(colFields, fi)
				}
			}
			layoutMode := strings.ToLower(strings.TrimSpace(pt.Layout))
			if layoutMode != "compact" && layoutMode != "outline" && layoutMode != "tabular" {
				if pt.Compact {
					layoutMode = "compact"
				} else if pt.Outline {
					layoutMode = "outline"
				} else {
					layoutMode = "tabular"
				}
			}
			var rowLines []xlsxPivotRowLine
			var activeRows []*xlsxPivotRecord
			if len(rowFields) > 0 {
				rowRoot := &xlsxPivotAxisNode{records: rows}
				rowRoot.children = xlsxPivotBuildAxisTree(rowRoot, rows, rowFields, 0, pt, dataFields, headers, nBaseCols)
				for _, ch := range rowRoot.children {
					activeRows = append(activeRows, ch.records...)
				}
				xlsxPivotExpandRowTree(rowRoot.children, 0, len(rowFields), layoutMode, pt, nil, &rowLines)
			} else {
				activeRows = rows
				rowLines = []xlsxPivotRowLine{{records: rows}}
			}
			var colLeaves []xlsxPivotColLeaf
			if len(colFields) > 0 {
				colRoot := &xlsxPivotAxisNode{records: activeRows}
				colRoot.children = xlsxPivotBuildAxisTree(colRoot, activeRows, colFields, 0, pt, dataFields, headers, nBaseCols)
				xlsxPivotExpandColTree(colRoot.children, 0, len(colFields), pt, nil, &colLeaves)
				var colKept []*xlsxPivotRecord
				for _, ch := range colRoot.children {
					colKept = append(colKept, ch.records...)
				}
				activeRows = colKept
			} else {
				colLeaves = []xlsxPivotColLeaf{{records: activeRows}}
			}
			if len(colLeaves) == 0 && len(colFields) == 0 {
				colLeaves = []xlsxPivotColLeaf{{records: activeRows}}
			}
			nRowLines := len(rowLines)
			nColLeaves := len(colLeaves)
			nDF := len(dataFields)
			rawGrid := make([][][]float64, nRowLines)
			okGrid := make([][][]bool, nRowLines)
			for ri := 0; ri < nRowLines; ri++ {
				rawGrid[ri] = make([][]float64, nColLeaves)
				okGrid[ri] = make([][]bool, nColLeaves)
				for ci := 0; ci < nColLeaves; ci++ {
					rawGrid[ri][ci] = make([]float64, nDF)
					okGrid[ri][ci] = make([]bool, nDF)
					if len(rowLines[ri].records) == 0 {
						continue
					}
					var inter []*xlsxPivotRecord
					if len(colFields) == 0 {
						inter = rowLines[ri].records
					} else if len(rowFields) == 0 {
						inter = colLeaves[ci].records
					} else {
						inter = xlsxPivotIntersectRecords(rowLines[ri].records, colLeaves[ci].records)
					}
					for di, df := range dataFields {
						if v, okAgg := xlsxPivotEvalDataField(inter, df, headers, pt.CalculatedFields, nBaseCols); okAgg {
							rawGrid[ri][ci][di] = v
							okGrid[ri][ci][di] = true
						}
					}
				}
			}
			rowTotals := make([][]float64, nRowLines)
			rowTotalOK := make([][]bool, nRowLines)
			for ri := 0; ri < nRowLines; ri++ {
				rowTotals[ri] = make([]float64, nDF)
				rowTotalOK[ri] = make([]bool, nDF)
				if len(rowLines[ri].records) == 0 {
					continue
				}
				recs := rowLines[ri].records
				if len(colFields) > 0 {
					recs = xlsxPivotIntersectRecords(recs, activeRows)
				}
				for di, df := range dataFields {
					if v, okAgg := xlsxPivotEvalDataField(recs, df, headers, pt.CalculatedFields, nBaseCols); okAgg {
						rowTotals[ri][di] = v
						rowTotalOK[ri][di] = true
					}
				}
			}
			colTotals := make([][]float64, nColLeaves)
			colTotalOK := make([][]bool, nColLeaves)
			for ci := 0; ci < nColLeaves; ci++ {
				colTotals[ci] = make([]float64, nDF)
				colTotalOK[ci] = make([]bool, nDF)
				for di, df := range dataFields {
					if v, okAgg := xlsxPivotEvalDataField(colLeaves[ci].records, df, headers, pt.CalculatedFields, nBaseCols); okAgg {
						colTotals[ci][di] = v
						colTotalOK[ci][di] = true
					}
				}
			}
			grandVals := make([]float64, nDF)
			grandOK := make([]bool, nDF)
			for di, df := range dataFields {
				grandVals[di], grandOK[di] = xlsxPivotEvalDataField(activeRows, df, headers, pt.CalculatedFields, nBaseCols)
			}
			leafRowIndices := make([]int, 0, nRowLines)
			for ri, rl := range rowLines {
				if !rl.isSubtotal && len(rl.records) > 0 {
					leafRowIndices = append(leafRowIndices, ri)
				}
			}
			leafColIndices := make([]int, 0, nColLeaves)
			for ci, cl := range colLeaves {
				if !cl.isSubtotal {
					leafColIndices = append(leafColIndices, ci)
				}
			}
			isColBaseField := func(df PivotDataField) bool {
				if len(colFields) == 0 {
					return false
				}
				for _, cf := range colFields {
					if cf == df.BaseField {
						return true
					}
				}
				return false
			}
			resolveSiblingBaseVal := func(ri, ci, di int, df PivotDataField) (float64, bool) {
				if isColBaseField(df) {
					curPos := -1
					for k, idx := range leafColIndices {
						if idx == ci {
							curPos = k
							break
						}
					}
					if curPos < 0 {
						return 0, false
					}
					targetPos := 0
					if df.BaseItem == -1 || df.BaseItem == 1048828 {
						targetPos = curPos - 1
					} else if df.BaseItem == -2 || df.BaseItem == 1048829 {
						targetPos = curPos + 1
					} else if df.BaseItem >= 0 && df.BaseItem < len(leafColIndices) {
						targetPos = df.BaseItem
					} else {
						targetPos = 0
					}
					if targetPos < 0 || targetPos >= len(leafColIndices) {
						return 0, false
					}
					tci := leafColIndices[targetPos]
					return rawGrid[ri][tci][di], okGrid[ri][tci][di]
				}
				curPos := -1
				for k, idx := range leafRowIndices {
					if idx == ri {
						curPos = k
						break
					}
				}
				if curPos < 0 {
					return 0, false
				}
				targetPos := 0
				if df.BaseItem == -1 || df.BaseItem == 1048828 {
					targetPos = curPos - 1
				} else if df.BaseItem == -2 || df.BaseItem == 1048829 {
					targetPos = curPos + 1
				} else if df.BaseItem >= 0 && df.BaseItem < len(leafRowIndices) {
					targetPos = df.BaseItem
				} else {
					targetPos = 0
				}
				if targetPos < 0 || targetPos >= len(leafRowIndices) {
					return 0, false
				}
				tri := leafRowIndices[targetPos]
				return rawGrid[tri][ci][di], okGrid[tri][ci][di]
			}
			applyShowAs := func(ri, ci, di int, df PivotDataField) (float64, bool) {
				if !okGrid[ri][ci][di] {
					return 0, false
				}
				raw := rawGrid[ri][ci][di]
				mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
				switch mode {
				case "", "normal":
					return raw, true
				case "percentoftotal":
					if grandOK[di] && grandVals[di] != 0 {
						return raw / grandVals[di], true
					}
					return 0, true
				case "percentofrow":
					if rowTotalOK[ri][di] && rowTotals[ri][di] != 0 {
						return raw / rowTotals[ri][di], true
					}
					return 0, true
				case "percentofcol":
					if colTotalOK[ci][di] && colTotals[ci][di] != 0 {
						return raw / colTotals[ci][di], true
					}
					return 0, true
				case "difference":
					bv, okB := resolveSiblingBaseVal(ri, ci, di, df)
					if !okB {
						return 0, false
					}
					return raw - bv, true
				case "percentdiff":
					bv, okB := resolveSiblingBaseVal(ri, ci, di, df)
					if !okB || bv == 0 {
						return 0, false
					}
					return (raw - bv) / bv, true
				case "percent":
					bv, okB := resolveSiblingBaseVal(ri, ci, di, df)
					if !okB || bv == 0 {
						return 0, false
					}
					return raw / bv, true
				case "runtotal", "percentofrunningtotal", "percentofruntotal":
					acc := 0.0
					total := 0.0
					isDescNode := func(leaf, anc *xlsxPivotAxisNode) bool {
						for cur := leaf; cur != nil; cur = cur.parent {
							if cur == anc {
								return true
							}
						}
						return false
					}
					if isColBaseField(df) {
						limitCol := ci
						if colLeaves[ci].isSubtotal && colLeaves[ci].node != nil {
							lastDesc := -1
							for _, lci := range leafColIndices {
								if isDescNode(colLeaves[lci].node, colLeaves[ci].node) {
									lastDesc = lci
								}
							}
							if lastDesc >= 0 {
								limitCol = lastDesc
							}
						}
						for _, lci := range leafColIndices {
							if okGrid[ri][lci][di] {
								total += rawGrid[ri][lci][di]
								if lci <= limitCol {
									acc += rawGrid[ri][lci][di]
								}
							}
						}
					} else {
						limitRow := ri
						if rowLines[ri].isSubtotal && rowLines[ri].node != nil {
							lastDesc := -1
							for _, lri := range leafRowIndices {
								if isDescNode(rowLines[lri].node, rowLines[ri].node) {
									lastDesc = lri
								}
							}
							if lastDesc >= 0 {
								limitRow = lastDesc
							}
						}
						for _, lri := range leafRowIndices {
							if okGrid[lri][ci][di] {
								total += rawGrid[lri][ci][di]
								if lri <= limitRow {
									acc += rawGrid[lri][ci][di]
								}
							}
						}
					}
					if mode == "runtotal" {
						return acc, true
					}
					if total == 0 {
						return 0, true
					}
					return acc / total, true
				case "rankascending", "ranksmallesttolargest":
					rank := 1
					if isColBaseField(df) {
						for _, lci := range leafColIndices {
							if okGrid[ri][lci][di] && rawGrid[ri][lci][di] < raw {
								rank++
							}
						}
					} else {
						for _, lri := range leafRowIndices {
							if okGrid[lri][ci][di] && rawGrid[lri][ci][di] < raw {
								rank++
							}
						}
					}
					return float64(rank), true
				case "rankdescending", "ranklargesttosmallest":
					rank := 1
					if isColBaseField(df) {
						for _, lci := range leafColIndices {
							if okGrid[ri][lci][di] && rawGrid[ri][lci][di] > raw {
								rank++
							}
						}
					} else {
						for _, lri := range leafRowIndices {
							if okGrid[lri][ci][di] && rawGrid[lri][ci][di] > raw {
								rank++
							}
						}
					}
					return float64(rank), true
				case "index":
					if !grandOK[di] || !rowTotalOK[ri][di] || !colTotalOK[ci][di] {
						return 0, true
					}
					denom := rowTotals[ri][di] * colTotals[ci][di]
					if denom == 0 {
						return 0, true
					}
					return (raw * grandVals[di]) / denom, true
				default:
					return raw, true
				}
			}
			oldLoc := pt.Location
			if oldLoc.EndRow >= oldLoc.StartRow && oldLoc.EndCol >= oldLoc.StartCol {
				for r := oldLoc.StartRow; r <= oldLoc.EndRow; r++ {
					for c := oldLoc.StartCol; c <= oldLoc.EndCol; c++ {
						_ = dstSheet.ClearCell(r, c)
					}
				}
			}
			startR := max(0, pt.Location.StartRow)
			startC := max(0, pt.Location.StartCol)
			showRowGrand := pt.RowGrandTotals == nil || *pt.RowGrandTotals
			showColGrand := pt.ColGrandTotals == nil || *pt.ColGrandTotals
			hasRowAxis := len(rowFields) > 0
			hasColAxis := len(colFields) > 0
			rowLabelCols := 0
			if hasRowAxis {
				if layoutMode == "compact" {
					rowLabelCols = 1
				} else {
					rowLabelCols = len(rowFields)
				}
			}
			colHeaderRows := 1
			if hasColAxis && len(colFields) > 1 {
				colHeaderRows = len(colFields)
				if nDF > 1 {
					colHeaderRows++
				}
			}
			hdrBottomR := startR + colHeaderRows - 1
			if hasRowAxis {
				if layoutMode == "compact" {
					rowHdrTitle := "Row Labels"
					if len(rowFields) == 1 && pt.Layout == "" {
						rowHdrTitle = pt.Fields[rowFields[0]].Name
					}
					dstSheet.SetCellValue(hdrBottomR, startC, rowHdrTitle)
				} else {
					for li, rf := range rowFields {
						dstSheet.SetCellValue(hdrBottomR, startC+li, pt.Fields[rf].Name)
					}
				}
			}
			dfLabel := func(df PivotDataField) string {
				if df.Name != "" {
					return df.Name
				}
				fname := ""
				if df.FieldIdx >= 0 && df.FieldIdx < len(pt.Fields) {
					fname = pt.Fields[df.FieldIdx].Name
				}
				sub := df.Subtotal
				if sub == "" {
					sub = "Sum"
				}
				return sub + " of " + fname
			}
			colCursor := startC + rowLabelCols
			for _, cl := range colLeaves {
				for _, df := range dataFields {
					if colHeaderRows == 1 {
						lbl := dfLabel(df)
						if hasColAxis && len(cl.labels) > 0 && cl.labels[0] != "" {
							if nDF == 1 {
								lbl = cl.labels[0]
							} else {
								lbl = cl.labels[0] + " - " + lbl
							}
						}
						dstSheet.SetCellValue(startR, colCursor, lbl)
					} else {
						for d := 0; d < len(colFields); d++ {
							if d < len(cl.labels) && cl.labels[d] != "" {
								dstSheet.SetCellValue(startR+d, colCursor, cl.labels[d])
							}
						}
						if nDF > 1 {
							dstSheet.SetCellValue(hdrBottomR, colCursor, dfLabel(df))
						}
					}
					colCursor++
				}
			}
			if showRowGrand && hasColAxis {
				for _, df := range dataFields {
					lbl := "Grand Total"
					if nDF > 1 && df.Name != "" {
						lbl = "Total " + df.Name
					}
					dstSheet.SetCellValue(hdrBottomR, colCursor, lbl)
					colCursor++
				}
			}
			endC := max(startC, colCursor-1)
			curR := startR + colHeaderRows
			for ri, rl := range rowLines {
				if hasRowAxis {
					if layoutMode == "compact" {
						if len(rl.labels) > 0 && rl.labels[0] != "" {
							dstSheet.SetCellValue(curR, startC, rl.labels[0])
							if rl.indent > 0 {
								_ = dstSheet.UpdateCellStyle(curR, startC, &CellStyle{Indent: rl.indent})
							}
						}
					} else {
						for li := 0; li < rowLabelCols && li < len(rl.labels); li++ {
							if rl.labels[li] != "" {
								dstSheet.SetCellValue(curR, startC+li, rl.labels[li])
							}
						}
					}
				}
				cc := startC + rowLabelCols
				for ci := 0; ci < nColLeaves; ci++ {
					for di, df := range dataFields {
						if val, okShow := applyShowAs(ri, ci, di, df); okShow {
							dstSheet.SetCellValue(curR, cc, val)
							if df.NumFmt != "" {
								_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumFmt: df.NumFmt})
							}
						}
						cc++
					}
				}
				if showRowGrand && hasColAxis {
					for di, df := range dataFields {
						if rowTotalOK[ri][di] {
							val := rowTotals[ri][di]
							mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
							if mode == "percentoftotal" || mode == "percentofcol" {
								if grandOK[di] && grandVals[di] != 0 {
									val /= grandVals[di]
								}
							} else if mode == "percentofrow" {
								val = 1.0
							}
							dstSheet.SetCellValue(curR, cc, val)
							if df.NumFmt != "" {
								_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumFmt: df.NumFmt})
							}
						}
						cc++
					}
				}
				curR++
			}
			if showColGrand && hasRowAxis {
				dstSheet.SetCellValue(curR, startC, "Grand Total")
				cc := startC + rowLabelCols
				for ci := 0; ci < nColLeaves; ci++ {
					for di, df := range dataFields {
						if colTotalOK[ci][di] {
							val := colTotals[ci][di]
							mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
							if mode == "percentoftotal" || mode == "percentofrow" {
								if grandOK[di] && grandVals[di] != 0 {
									val /= grandVals[di]
								}
							} else if mode == "percentofcol" {
								val = 1.0
							}
							dstSheet.SetCellValue(curR, cc, val)
							if df.NumFmt != "" {
								_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumFmt: df.NumFmt})
							}
						}
						cc++
					}
				}
				if showRowGrand && hasColAxis {
					for di, df := range dataFields {
						if grandOK[di] {
							val := grandVals[di]
							if strings.HasPrefix(strings.ToLower(df.ShowDataAs), "percentof") {
								val = 1.0
							}
							dstSheet.SetCellValue(curR, cc, val)
							if df.NumFmt != "" {
								_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumFmt: df.NumFmt})
							}
						}
						cc++
					}
				}
				curR++
			}
			pt.Location = CellRange{
				StartRow: startR,
				StartCol: startC,
				EndRow:   max(startR, curR-1),
				EndCol:   endC,
			}
		}
	}
	wb.dirtyData = true
	return nil
}

// RefreshChartCaches 按工作簿各图表系列的分类、数值、X值、气泡大小及误差线引用公式从工作表最新单元格刷新图表数据缓存
// 返回: error 空工作簿错误
func (wb *Workbook) RefreshChartCaches() error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	for _, sh := range wb.Sheets {
		if sh == nil || len(sh.Charts) == 0 {
			continue
		}
		for ci := range sh.Charts {
			ch := sh.Charts[ci].Chart
			if ch == nil {
				continue
			}
			updated := false
			for si := range ch.Series {
				ser := &ch.Series[si]
				if ser.NameFormula != "" {
					if names, _, ok := xlsxEvalChartRefStrings(wb, sh, ser.NameFormula); ok && len(names) > 0 {
						ser.Name = names[0]
						updated = true
					}
				}
				if ser.CategoryFormula != "" {
					if cats, lvls, ok := xlsxEvalChartRefStrings(wb, sh, ser.CategoryFormula); ok {
						ser.Categories = cats
						ser.CategoryLevels = lvls
						updated = true
					}
				}
				if ser.ValueFormula != "" {
					if vals, ok := xlsxEvalChartRefFloats(wb, sh, ser.ValueFormula); ok {
						ser.Values = vals
						updated = true
					}
				}
				if ser.XFormula != "" {
					if xs, ok := xlsxEvalChartRefFloats(wb, sh, ser.XFormula); ok {
						ser.XValues = xs
						updated = true
					}
				}
				if ser.BubbleFormula != "" {
					if bs, ok := xlsxEvalChartRefFloats(wb, sh, ser.BubbleFormula); ok {
						ser.BubbleSizes = bs
						updated = true
					}
				}
				if ser.ErrorBars != nil {
					if ser.ErrorBars.PlusFormula != "" {
						if pv, ok := xlsxEvalChartRefFloats(wb, sh, ser.ErrorBars.PlusFormula); ok {
							ser.ErrorBars.Plus = pv
							updated = true
						}
					}
					if ser.ErrorBars.MinusFormula != "" {
						if mv, ok := xlsxEvalChartRefFloats(wb, sh, ser.ErrorBars.MinusFormula); ok {
							ser.ErrorBars.Minus = mv
							updated = true
						}
					}
				}
				for ei := range ser.ErrorBarsList {
					if ser.ErrorBarsList[ei].PlusFormula != "" {
						if pv, ok := xlsxEvalChartRefFloats(wb, sh, ser.ErrorBarsList[ei].PlusFormula); ok {
							ser.ErrorBarsList[ei].Plus = pv
							updated = true
						}
					}
					if ser.ErrorBarsList[ei].MinusFormula != "" {
						if mv, ok := xlsxEvalChartRefFloats(wb, sh, ser.ErrorBarsList[ei].MinusFormula); ok {
							ser.ErrorBarsList[ei].Minus = mv
							updated = true
						}
					}
				}
			}
			if updated {
				ch.RawXML = nil
			}
		}
	}
	return nil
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
	if s.wb != nil {
		s.wb.dirtyData = true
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
			return fmt.Errorf("%w: merge range %s overlaps existing merge range %s", ErrInvalidReference, xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex))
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
		return fmt.Errorf("%w: invalid column width %v", ErrOutOfRange, widthPt)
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
		return fmt.Errorf("%w: invalid column width %v", ErrOutOfRange, chars)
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

// DeleteConditionalFormatting 按零基索引删除工作表中的条件格式规则组
// 入参: index 条件格式规则组零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteConditionalFormatting(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.ConditionalFormats) {
		return fmt.Errorf("%w: conditional format index %d", ErrOutOfRange, index)
	}
	s.ConditionalFormats = append(s.ConditionalFormats[:index], s.ConditionalFormats[index+1:]...)
	return nil
}

// shiftAxisMetadata 统一执行行或列插入与删除的单元格、尺寸、样式、合并、批注、公式（含跨表联动）、定义名称、图表、透视表、切片器、时间线、表单控件、忽略错误、窗格、验证、表格、迷你图与绘图锚点全联动平移
// 入参: isRow 是否沿行轴平移, at 变更起始零基位置, delta 偏移行数或列数（正增负删）
func (s *Sheet) shiftAxisMetadata(isRow bool, at, delta int) {
	if s == nil || at < 0 || delta == 0 {
		return
	}
	targetName := s.Name
	delEnd := at - delta - 1
	maxIdx := xlsxMaxColIdx
	if isRow {
		maxIdx = xlsxMaxRowIdx
	}
	shiftKey := func(k int) (int, bool) {
		if delta > 0 {
			if k >= at {
				if k+delta > maxIdx {
					return 0, false
				}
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
	shiftLinkLoc := func(loc, curSheet string) string {
		if loc == "" {
			return ""
		}
		return xlsxAdjustFormulaForInsertDeleteSheet(loc, curSheet, targetName, isRow, at, delta)
	}
	selfMasters := xlsxCollectSharedFormulaMasters(s)
	shiftCellFormulaMeta := func(origR, origC int, cell *Cell) {
		resolved, wasShared := xlsxResolveSharedCellFormula(selfMasters, origR, origC, *cell)
		if resolved != "" {
			cell.Formula = xlsxAdjustFormulaForInsertDeleteSheet(resolved, targetName, targetName, isRow, at, delta)
			if wasShared {
				cell.FormulaType = ""
				cell.FormulaRef = ""
				cell.FormulaSharedIdx = -1
				cell.sharedShiftedFormula = ""
			}
		}
		if cell.LinkLocation != "" {
			cell.LinkLocation = shiftLinkLoc(cell.LinkLocation, targetName)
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
					if cell.IsSpill {
						continue
					}
					shiftCellFormulaMeta(r, c, &cell)
					newCols[c] = cell
				}
				if len(newCols) > 0 {
					nextRows[nr] = newCols
				}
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
		if len(s.CollapsedRows) > 0 {
			nm := make(map[int]bool, len(s.CollapsedRows))
			for r, v := range s.CollapsedRows {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.CollapsedRows = nm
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
		if len(s.autoRowHeights) > 0 {
			nm := make(map[int]bool, len(s.autoRowHeights))
			for r, v := range s.autoRowHeights {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.autoRowHeights = nm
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
				if cell.IsSpill {
					continue
				}
				nc, ok := shiftKey(c)
				if !ok {
					continue
				}
				shiftCellFormulaMeta(r, c, &cell)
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
		if len(s.colWidthChars) > 0 {
			nm := make(map[int]float64, len(s.colWidthChars))
			for c, v := range s.colWidthChars {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.colWidthChars = nm
		}
		if len(s.loadedColWidthPt) > 0 {
			nm := make(map[int]float64, len(s.loadedColWidthPt))
			for c, v := range s.loadedColWidthPt {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.loadedColWidthPt = nm
		}
		if len(s.colStyleRanges) > 0 {
			kept := s.colStyleRanges[:0]
			for _, sr := range s.colStyleRanges {
				c0, c1, valid := xlsxAdjustAxisRangeForInsertDelete(sr.minCol, sr.maxCol, at, delta, xlsxMaxColIdx)
				if valid {
					sr.minCol, sr.maxCol = c0, c1
					kept = append(kept, sr)
				}
			}
			s.colStyleRanges = kept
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
		if len(s.CollapsedCols) > 0 {
			nm := make(map[int]bool, len(s.CollapsedCols))
			for c, v := range s.CollapsedCols {
				if nc, ok := shiftKey(c); ok {
					nm[nc] = v
				}
			}
			s.CollapsedCols = nm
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
	if s.Pane != nil {
		isFrozen := strings.EqualFold(s.Pane.State, "frozen") || strings.EqualFold(s.Pane.State, "frozenSplit")
		if isFrozen {
			if isRow && s.Pane.YSplit > 0 {
				ys := int(math.Round(s.Pane.YSplit))
				if delta > 0 && at < ys {
					ys += delta
				} else if delta < 0 {
					delCnt := -delta
					if at+delCnt <= ys {
						ys -= delCnt
					} else if at < ys {
						ys = at
					}
				}
				if ys < 0 {
					ys = 0
				}
				s.Pane.YSplit = float64(ys)
			} else if !isRow && s.Pane.XSplit > 0 {
				xs := int(math.Round(s.Pane.XSplit))
				if delta > 0 && at < xs {
					xs += delta
				} else if delta < 0 {
					delCnt := -delta
					if at+delCnt <= xs {
						xs -= delCnt
					} else if at < xs {
						xs = at
					}
				}
				if xs < 0 {
					xs = 0
				}
				s.Pane.XSplit = float64(xs)
			}
			if s.Pane.XSplit == 0 && s.Pane.YSplit == 0 {
				s.Pane = nil
			} else {
				s.Pane.TopLeftCell = xlsxFormatCellRef(int(math.Round(s.Pane.YSplit)), int(math.Round(s.Pane.XSplit)))
			}
		} else if s.Pane.TopLeftCell != "" {
			if tr, tc, ok := xlsxParseCellRef(s.Pane.TopLeftCell); ok {
				if isRow {
					if nr, ok2 := shiftKey(tr); ok2 {
						s.Pane.TopLeftCell = xlsxFormatCellRef(nr, tc)
					}
				} else {
					if nc, ok2 := shiftKey(tc); ok2 {
						s.Pane.TopLeftCell = xlsxFormatCellRef(tr, nc)
					}
				}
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
					if cm.HasAnchor {
						xlsxAdjustAnchorForInsertDelete(true, at, delta, &cm.FromCol, &cm.FromRow, &cm.ToCol, &cm.ToRow, false, false)
					}
					kept = append(kept, cm)
				}
			} else {
				if nc, ok := shiftKey(cm.Col); ok {
					cm.Col = nc
					if cm.HasAnchor {
						xlsxAdjustAnchorForInsertDelete(false, at, delta, &cm.FromCol, &cm.FromRow, &cm.ToCol, &cm.ToRow, false, false)
					}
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
					cf.Rules[ri].Formulas[fi] = xlsxAdjustFormulaForInsertDeleteSheet(cf.Rules[ri].Formulas[fi], targetName, targetName, isRow, at, delta)
				}
				for vi := range cf.Rules[ri].Values {
					if strings.EqualFold(cf.Rules[ri].Values[vi].Type, "formula") && cf.Rules[ri].Values[vi].Value != "" {
						cf.Rules[ri].Values[vi].Value = xlsxAdjustFormulaForInsertDeleteSheet(cf.Rules[ri].Values[vi].Value, targetName, targetName, isRow, at, delta)
					}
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
				dv.Formula1 = xlsxAdjustFormulaForInsertDeleteSheet(dv.Formula1, targetName, targetName, isRow, at, delta)
			}
			if dv.Formula2 != "" {
				dv.Formula2 = xlsxAdjustFormulaForInsertDeleteSheet(dv.Formula2, targetName, targetName, isRow, at, delta)
			}
			kept = append(kept, dv)
		}
		s.DataValidations = kept
	}
	if len(s.Tables) > 0 {
		kept := s.Tables[:0]
		for _, tbl := range s.Tables {
			oldRef := tbl.Ref
			adj, ok := xlsxAdjustCellRange(tbl.Ref, isRow, at, delta)
			if !ok {
				continue
			}
			if !isRow {
				oldStart, oldEnd := oldRef.StartCol, oldRef.EndCol
				if delta > 0 && at > oldStart && at <= oldEnd {
					rel := at - oldStart
					if rel <= len(tbl.Columns) {
						ins := make([]string, delta)
						for ii := 0; ii < delta; ii++ {
							ins[ii] = "Column" + strconv.Itoa(len(tbl.Columns)+ii+1)
						}
						tbl.Columns = append(tbl.Columns[:rel], append(ins, tbl.Columns[rel:]...)...)
					}
					if rel <= len(tbl.ColumnDefs) {
						insDef := make([]SheetTableColumn, delta)
						for ii := 0; ii < delta; ii++ {
							insDef[ii] = SheetTableColumn{Name: "Column" + strconv.Itoa(len(tbl.ColumnDefs)+ii+1)}
						}
						tbl.ColumnDefs = append(tbl.ColumnDefs[:rel], append(insDef, tbl.ColumnDefs[rel:]...)...)
					}
				} else if delta < 0 {
					var newCols []string
					var newDefs []SheetTableColumn
					for c := oldStart; c <= oldEnd; c++ {
						if c >= at && c <= delEnd {
							continue
						}
						rel := c - oldStart
						if rel < len(tbl.Columns) {
							newCols = append(newCols, tbl.Columns[rel])
						}
						if rel < len(tbl.ColumnDefs) {
							newDefs = append(newDefs, tbl.ColumnDefs[rel])
						}
					}
					if len(tbl.Columns) > 0 {
						tbl.Columns = newCols
					}
					if len(tbl.ColumnDefs) > 0 {
						tbl.ColumnDefs = newDefs
					}
				}
			}
			tbl.Ref = adj
			adjustSortState := func(ss *SheetSortState) *SheetSortState {
				if ss == nil {
					return nil
				}
				if ss.Ref != "" {
					nr, ok2 := xlsxAdjustRangeRefText(ss.Ref, isRow, at, delta)
					if !ok2 {
						return nil
					}
					ss.Ref = nr
				}
				if len(ss.Conditions) > 0 {
					keptConds := ss.Conditions[:0]
					for _, cond := range ss.Conditions {
						if cond.Ref != "" {
							nr, ok2 := xlsxAdjustRangeRefText(cond.Ref, isRow, at, delta)
							if !ok2 {
								continue
							}
							cond.Ref = nr
						}
						keptConds = append(keptConds, cond)
					}
					ss.Conditions = keptConds
				}
				return ss
			}
			adjustAutoFilter := func(af *SheetAutoFilter) *SheetAutoFilter {
				if af == nil || af.Ref == "" {
					return af
				}
				oldM, okM := xlsxParseRangeRef(af.Ref)
				if !okM {
					return af
				}
				newM, valid := xlsxAdjustCellRange(oldM, isRow, at, delta)
				if !valid {
					return nil
				}
				af.Ref = xlsxFormatRangeRef(newM)
				if !isRow && len(af.FilterColumns) > 0 {
					keptFC := af.FilterColumns[:0]
					for _, fc := range af.FilterColumns {
						absCol := oldM.StartCol + fc.ColID
						if newAbs, okC := shiftKey(absCol); okC && newAbs >= newM.StartCol && newAbs <= newM.EndCol {
							fc.ColID = newAbs - newM.StartCol
							keptFC = append(keptFC, fc)
						}
					}
					af.FilterColumns = keptFC
				}
				af.SortState = adjustSortState(af.SortState)
				return af
			}
			tbl.AutoFilter = adjustAutoFilter(tbl.AutoFilter)
			tbl.SortState = adjustSortState(tbl.SortState)
			kept = append(kept, tbl)
		}
		s.Tables = kept
	}
	if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
		if m, ok := xlsxParseRangeRef(s.AutoFilter.Ref); ok {
			if adj, valid := xlsxAdjustCellRange(m, isRow, at, delta); valid {
				s.AutoFilter.Ref = xlsxFormatRangeRef(adj)
				if !isRow && len(s.AutoFilter.FilterColumns) > 0 {
					keptFC := s.AutoFilter.FilterColumns[:0]
					for _, fc := range s.AutoFilter.FilterColumns {
						absCol := m.StartCol + fc.ColID
						if newAbs, okC := shiftKey(absCol); okC && newAbs >= adj.StartCol && newAbs <= adj.EndCol {
							fc.ColID = newAbs - adj.StartCol
							keptFC = append(keptFC, fc)
						}
					}
					s.AutoFilter.FilterColumns = keptFC
				}
				if s.AutoFilter.SortState != nil {
					if s.AutoFilter.SortState.Ref != "" {
						if nr, ok2 := xlsxAdjustRangeRefText(s.AutoFilter.SortState.Ref, isRow, at, delta); ok2 {
							s.AutoFilter.SortState.Ref = nr
						} else {
							s.AutoFilter.SortState = nil
						}
					}
					if s.AutoFilter.SortState != nil && len(s.AutoFilter.SortState.Conditions) > 0 {
						keptConds := s.AutoFilter.SortState.Conditions[:0]
						for _, cond := range s.AutoFilter.SortState.Conditions {
							if cond.Ref != "" {
								nr, ok2 := xlsxAdjustRangeRefText(cond.Ref, isRow, at, delta)
								if !ok2 {
									continue
								}
								cond.Ref = nr
							}
							keptConds = append(keptConds, cond)
						}
						s.AutoFilter.SortState.Conditions = keptConds
					}
				}
			} else {
				s.AutoFilter = nil
			}
		}
	}
	for i := range s.Slicers {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.Slicers[i].FromCol, &s.Slicers[i].FromRow, &s.Slicers[i].ToCol, &s.Slicers[i].ToRow, s.Slicers[i].OneCell, s.Slicers[i].Absolute)
	}
	for i := range s.Timelines {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.Timelines[i].FromCol, &s.Timelines[i].FromRow, &s.Timelines[i].ToCol, &s.Timelines[i].ToRow, s.Timelines[i].OneCell, s.Timelines[i].Absolute)
	}
	for i := range s.FormControls {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.FormControls[i].FromCol, &s.FormControls[i].FromRow, &s.FormControls[i].ToCol, &s.FormControls[i].ToRow, false, false)
		if s.FormControls[i].LinkedCell != "" {
			s.FormControls[i].LinkedCell = xlsxAdjustFormulaForInsertDeleteSheet(s.FormControls[i].LinkedCell, targetName, targetName, isRow, at, delta)
		}
		if s.FormControls[i].InputRange != "" {
			s.FormControls[i].InputRange = xlsxAdjustFormulaForInsertDeleteSheet(s.FormControls[i].InputRange, targetName, targetName, isRow, at, delta)
		}
	}
	if len(s.IgnoredErrors) > 0 {
		keptIE := s.IgnoredErrors[:0]
		for _, ie := range s.IgnoredErrors {
			if sq, _, ok := xlsxAdjustSqRef(ie.SqRef, nil, isRow, at, delta); ok {
				ie.SqRef = sq
				keptIE = append(keptIE, ie)
			}
		}
		s.IgnoredErrors = keptIE
	}
	if len(s.PivotTables) > 0 {
		keptPT := s.PivotTables[:0]
		for _, pt := range s.PivotTables {
			if adj, ok := xlsxAdjustCellRange(pt.Location, isRow, at, delta); ok {
				pt.Location = adj
			} else {
				continue
			}
			if (pt.SourceSheet == "" || strings.EqualFold(pt.SourceSheet, targetName)) && pt.SourceRef != "" {
				if nr, ok2 := xlsxAdjustRangeRefText(pt.SourceRef, isRow, at, delta); ok2 {
					pt.SourceRef = nr
				}
			}
			keptPT = append(keptPT, pt)
		}
		s.PivotTables = keptPT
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
		if s.Charts[i].Chart != nil {
			for j := range s.Charts[i].Chart.Series {
				ser := &s.Charts[i].Chart.Series[j]
				if ser.CategoryFormula != "" {
					ser.CategoryFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.CategoryFormula, targetName, targetName, isRow, at, delta)
				}
				if ser.ValueFormula != "" {
					ser.ValueFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.ValueFormula, targetName, targetName, isRow, at, delta)
				}
				if ser.XFormula != "" {
					ser.XFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.XFormula, targetName, targetName, isRow, at, delta)
				}
				if ser.BubbleFormula != "" {
					ser.BubbleFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.BubbleFormula, targetName, targetName, isRow, at, delta)
				}
			}
		}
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
				sp.Formula = xlsxAdjustFormulaForInsertDeleteSheet(sp.Formula, targetName, targetName, isRow, at, delta)
			}
			keptSP = append(keptSP, sp)
		}
		s.SparklineGroups[gi].Sparklines = keptSP
		if s.SparklineGroups[gi].DateAxisFormula != "" {
			s.SparklineGroups[gi].DateAxisFormula = xlsxAdjustFormulaForInsertDeleteSheet(s.SparklineGroups[gi].DateAxisFormula, targetName, targetName, isRow, at, delta)
		}
	}
	if s.wb != nil && targetName != "" {
		s.wb.dirtyData = true
		for i := range s.wb.DefinedNames {
			if s.wb.DefinedNames[i].Formula != "" {
				curCtx := ""
				if s.wb.DefinedNames[i].HasLocalID && s.wb.DefinedNames[i].LocalSheetID >= 0 && s.wb.DefinedNames[i].LocalSheetID < len(s.wb.Sheets) && s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID] != nil {
					curCtx = s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID].Name
				}
				s.wb.DefinedNames[i].Formula = xlsxAdjustFormulaForInsertDeleteSheet(s.wb.DefinedNames[i].Formula, curCtx, targetName, isRow, at, delta)
			}
		}
		for _, other := range s.wb.Sheets {
			if other == nil || other == s {
				continue
			}
			oName := other.Name
			otherMasters := xlsxCollectSharedFormulaMasters(other)
			for r, cols := range other.Rows {
				for c, cell := range cols {
					changed := false
					resolved, wasShared := xlsxResolveSharedCellFormula(otherMasters, r, c, cell)
					if resolved != "" {
						nf := xlsxAdjustFormulaForInsertDeleteSheet(resolved, oName, targetName, isRow, at, delta)
						if nf != resolved {
							cell.Formula = nf
							if wasShared {
								cell.FormulaType = ""
								cell.FormulaRef = ""
								cell.FormulaSharedIdx = -1
								cell.sharedShiftedFormula = ""
							}
							changed = true
						}
					}
					if cell.LinkLocation != "" {
						nl := shiftLinkLoc(cell.LinkLocation, oName)
						if nl != cell.LinkLocation {
							cell.LinkLocation = nl
							changed = true
						}
					}
					if changed {
						cols[c] = cell
					}
				}
			}
			for fci := range other.FormControls {
				if other.FormControls[fci].LinkedCell != "" {
					other.FormControls[fci].LinkedCell = xlsxAdjustFormulaForInsertDeleteSheet(other.FormControls[fci].LinkedCell, oName, targetName, isRow, at, delta)
				}
				if other.FormControls[fci].InputRange != "" {
					other.FormControls[fci].InputRange = xlsxAdjustFormulaForInsertDeleteSheet(other.FormControls[fci].InputRange, oName, targetName, isRow, at, delta)
				}
			}
			for ci := range other.ConditionalFormats {
				for ri := range other.ConditionalFormats[ci].Rules {
					for fi := range other.ConditionalFormats[ci].Rules[ri].Formulas {
						other.ConditionalFormats[ci].Rules[ri].Formulas[fi] = xlsxAdjustFormulaForInsertDeleteSheet(other.ConditionalFormats[ci].Rules[ri].Formulas[fi], oName, targetName, isRow, at, delta)
					}
					for vi := range other.ConditionalFormats[ci].Rules[ri].Values {
						if strings.EqualFold(other.ConditionalFormats[ci].Rules[ri].Values[vi].Type, "formula") && other.ConditionalFormats[ci].Rules[ri].Values[vi].Value != "" {
							other.ConditionalFormats[ci].Rules[ri].Values[vi].Value = xlsxAdjustFormulaForInsertDeleteSheet(other.ConditionalFormats[ci].Rules[ri].Values[vi].Value, oName, targetName, isRow, at, delta)
						}
					}
				}
			}
			for di := range other.DataValidations {
				if other.DataValidations[di].Formula1 != "" {
					other.DataValidations[di].Formula1 = xlsxAdjustFormulaForInsertDeleteSheet(other.DataValidations[di].Formula1, oName, targetName, isRow, at, delta)
				}
				if other.DataValidations[di].Formula2 != "" {
					other.DataValidations[di].Formula2 = xlsxAdjustFormulaForInsertDeleteSheet(other.DataValidations[di].Formula2, oName, targetName, isRow, at, delta)
				}
			}
			for gi := range other.SparklineGroups {
				for si := range other.SparklineGroups[gi].Sparklines {
					if other.SparklineGroups[gi].Sparklines[si].Formula != "" {
						other.SparklineGroups[gi].Sparklines[si].Formula = xlsxAdjustFormulaForInsertDeleteSheet(other.SparklineGroups[gi].Sparklines[si].Formula, oName, targetName, isRow, at, delta)
					}
				}
				if other.SparklineGroups[gi].DateAxisFormula != "" {
					other.SparklineGroups[gi].DateAxisFormula = xlsxAdjustFormulaForInsertDeleteSheet(other.SparklineGroups[gi].DateAxisFormula, oName, targetName, isRow, at, delta)
				}
			}
			for chi := range other.Charts {
				if other.Charts[chi].Chart == nil {
					continue
				}
				for sj := range other.Charts[chi].Chart.Series {
					ser := &other.Charts[chi].Chart.Series[sj]
					if ser.CategoryFormula != "" {
						ser.CategoryFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.CategoryFormula, oName, targetName, isRow, at, delta)
					}
					if ser.ValueFormula != "" {
						ser.ValueFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.ValueFormula, oName, targetName, isRow, at, delta)
					}
					if ser.XFormula != "" {
						ser.XFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.XFormula, oName, targetName, isRow, at, delta)
					}
					if ser.BubbleFormula != "" {
						ser.BubbleFormula = xlsxAdjustFormulaForInsertDeleteSheet(ser.BubbleFormula, oName, targetName, isRow, at, delta)
					}
				}
			}
			for pi := range other.PivotTables {
				if strings.EqualFold(other.PivotTables[pi].SourceSheet, targetName) && other.PivotTables[pi].SourceRef != "" {
					if nr, ok2 := xlsxAdjustRangeRefText(other.PivotTables[pi].SourceRef, isRow, at, delta); ok2 {
						other.PivotTables[pi].SourceRef = nr
					}
				}
			}
		}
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

// AddPivotTable 向工作表添加数据透视表配置并校验名称与源引用
// 入参: pt 数据透视表定义
// 返回: error 参数空或配置错误
func (s *Sheet) AddPivotTable(pt PivotTable) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if strings.TrimSpace(pt.SourceRef) == "" && strings.TrimSpace(pt.SourceTable) == "" {
		return fmt.Errorf("%w: pivot table SourceRef", ErrInvalidReference)
	}
	if strings.TrimSpace(pt.Name) == "" {
		pt.Name = fmt.Sprintf("PivotTable%d", len(s.PivotTables)+1)
	}
	if pt.SourceSheet == "" && strings.TrimSpace(pt.SourceTable) == "" {
		pt.SourceSheet = s.Name
	}
	if pt.StyleName == "" {
		pt.StyleName = "PivotStyleLight16"
	}
	s.PivotTables = append(s.PivotTables, pt)
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// DeletePivotTable 按名称删除工作表中的数据透视表（大小写不敏感）
// 入参: name 透视表名称
// 返回: error 空工作表或未找到错误
func (s *Sheet) DeletePivotTable(name string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	for i, pt := range s.PivotTables {
		if strings.EqualFold(pt.Name, name) {
			s.PivotTables = append(s.PivotTables[:i], s.PivotTables[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: pivot table %q", ErrNotFound, name)
}

// CopyRange 将源矩形区域的单元格值、样式、富文本与内嵌图片复制到目标起始位置并自动平移相对公式引用
// 入参: srcStartRow 源起始零基行号, srcStartCol 源起始零基列号, srcEndRow 源结束零基行号, srcEndCol 源结束零基列号, dstRow 目标起始零基行号, dstCol 目标起始零基列号
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) CopyRange(srcStartRow, srcStartCol, srcEndRow, srcEndCol, dstRow, dstCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if srcStartRow < 0 || srcStartCol < 0 || srcEndRow < srcStartRow || srcEndCol < srcStartCol || srcEndRow > xlsxMaxRowIdx || srcEndCol > xlsxMaxColIdx || dstRow < 0 || dstCol < 0 || dstRow > xlsxMaxRowIdx || dstCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: copy range", ErrOutOfRange)
	}
	h := srcEndRow - srcStartRow + 1
	w := srcEndCol - srcStartCol + 1
	if dstRow > xlsxMaxRowIdx-(h-1) || dstCol > xlsxMaxColIdx-(w-1) {
		return fmt.Errorf("%w: copy range", ErrOutOfRange)
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	snap := make([][]Cell, h)
	hasCell := make([][]bool, h)
	for dr := 0; dr < h; dr++ {
		snap[dr] = make([]Cell, w)
		hasCell[dr] = make([]bool, w)
		rowMap := s.Rows[srcStartRow+dr]
		if rowMap == nil {
			continue
		}
		for dc := 0; dc < w; dc++ {
			if c, ok := rowMap[srcStartCol+dc]; ok {
				cp := xlsxCloneCell(c)
				if resolved, wasShared := xlsxResolveSharedCellFormula(masters, srcStartRow+dr, srcStartCol+dc, cp); resolved != "" {
					cp.Formula = resolved
					if wasShared {
						cp.FormulaType = ""
						cp.FormulaRef = ""
						cp.FormulaSharedIdx = -1
						cp.sharedShiftedFormula = ""
					}
				}
				snap[dr][dc] = cp
				hasCell[dr][dc] = true
			}
		}
	}
	dRow := dstRow - srcStartRow
	dCol := dstCol - srcStartCol
	for dr := 0; dr < h; dr++ {
		for dc := 0; dc < w; dc++ {
			tr, tc := dstRow+dr, dstCol+dc
			if !hasCell[dr][dc] {
				_ = s.ClearCell(tr, tc)
				continue
			}
			cp := snap[dr][dc]
			if cp.Formula != "" {
				cp.Formula = xlsxShiftFormula(cp.Formula, dRow, dCol)
				cp.FormulaType = ""
				cp.FormulaRef = ""
				cp.FormulaSharedIdx = -1
				cp.sharedShiftedFormula = ""
			}
			cp.IsSpill = false
			cp.SpillRef = ""
			s.SetCell(tr, tc, cp)
		}
	}
	return nil
}

// MoveRange 将源矩形区域移动至目标起始位置（保留样式与公式相对平移并清空原非重叠区域）
// 入参: srcStartRow 源起始零基行号, srcStartCol 源起始零基列号, srcEndRow 源结束零基行号, srcEndCol 源结束零基列号, dstRow 目标起始零基行号, dstCol 目标起始零基列号
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) MoveRange(srcStartRow, srcStartCol, srcEndRow, srcEndCol, dstRow, dstCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if srcStartRow < 0 || srcStartCol < 0 || srcEndRow < srcStartRow || srcEndCol < srcStartCol || srcEndRow > xlsxMaxRowIdx || srcEndCol > xlsxMaxColIdx || dstRow < 0 || dstCol < 0 || dstRow > xlsxMaxRowIdx || dstCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: move range", ErrOutOfRange)
	}
	h := srcEndRow - srcStartRow + 1
	w := srcEndCol - srcStartCol + 1
	if dstRow > xlsxMaxRowIdx-(h-1) || dstCol > xlsxMaxColIdx-(w-1) {
		return fmt.Errorf("%w: move range", ErrOutOfRange)
	}
	if dstRow == srcStartRow && dstCol == srcStartCol {
		return nil
	}
	if err := s.CopyRange(srcStartRow, srcStartCol, srcEndRow, srcEndCol, dstRow, dstCol); err != nil {
		return err
	}
	dstEndRow := dstRow + h - 1
	dstEndCol := dstCol + w - 1
	for r := srcStartRow; r <= srcEndRow; r++ {
		for c := srcStartCol; c <= srcEndCol; c++ {
			if r >= dstRow && r <= dstEndRow && c >= dstCol && c <= dstEndCol {
				continue
			}
			_ = s.ClearCell(r, c)
		}
	}
	return nil
}

// SortRange 按多列升降序排序键对指定矩形区域内的行执行稳定排序
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, keys 排序键列表（Ref指定列如"A"或"A1:A10"）
// 返回: error 空工作表或坐标越界错误
func (s *Sheet) SortRange(startRow, startCol, endRow, endCol int, keys ...SheetSortCondition) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < startRow || endCol < startCol || endRow > xlsxMaxRowIdx || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: sort range", ErrOutOfRange)
	}
	nRows := endRow - startRow + 1
	if nRows <= 1 {
		return nil
	}
	type sortKey struct {
		col  int
		desc bool
	}
	var resolvedKeys []sortKey
	for _, k := range keys {
		col := startCol
		ref := strings.TrimSpace(k.Ref)
		if ref != "" {
			if rng, ok := xlsxParseRangeRef(ref); ok {
				col = rng.StartCol
			} else if _, c0, ok2 := xlsxParseCellRef(ref); ok2 {
				col = c0
			} else if cIdx, ok3 := xlsxColNameToIndex(strings.ReplaceAll(ref, "$", "")); ok3 {
				col = cIdx
			}
		}
		if col < startCol || col > endCol {
			col = startCol
		}
		resolvedKeys = append(resolvedKeys, sortKey{col: col, desc: k.Descending})
	}
	if len(resolvedKeys) == 0 {
		resolvedKeys = []sortKey{{col: startCol, desc: false}}
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	type rowSnap struct {
		origRow int
		cells   map[int]Cell
	}
	snaps := make([]rowSnap, nRows)
	for i := 0; i < nRows; i++ {
		r := startRow + i
		m := make(map[int]Cell)
		if rowMap := s.Rows[r]; rowMap != nil {
			for c := startCol; c <= endCol; c++ {
				if cell, ok := rowMap[c]; ok {
					cp := xlsxCloneCell(cell)
					if resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, c, cp); resolved != "" {
						cp.Formula = resolved
						if wasShared {
							cp.FormulaType = ""
							cp.FormulaRef = ""
							cp.FormulaSharedIdx = -1
							cp.sharedShiftedFormula = ""
						}
					}
					m[c] = cp
				}
			}
		}
		snaps[i] = rowSnap{origRow: r, cells: m}
	}
	sort.SliceStable(snaps, func(i, j int) bool {
		for _, k := range resolvedKeys {
			cmp := xlsxCompareSortCells(snaps[i].cells[k.col], snaps[j].cells[k.col], false, k.desc)
			if cmp != 0 {
				return cmp < 0
			}
		}
		return false
	})
	for i, sn := range snaps {
		r := startRow + i
		dRow := r - sn.origRow
		for c := startCol; c <= endCol; c++ {
			cell, ok := sn.cells[c]
			if !ok {
				_ = s.ClearCell(r, c)
				continue
			}
			if cell.Formula != "" && dRow != 0 {
				cell.Formula = xlsxShiftFormula(cell.Formula, dRow, 0)
				cell.FormulaType = ""
				cell.FormulaRef = ""
				cell.FormulaSharedIdx = -1
				cell.sharedShiftedFormula = ""
			}
			s.SetCell(r, c, cell)
		}
	}
	return nil
}

// ApplyAutoFilter 根据工作表AutoFilter的FilterColumns条件实时计算匹配行并同步更新HiddenRows
// 返回: error 空工作表错误
func (s *Sheet) ApplyAutoFilter() error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if s.AutoFilter == nil || s.AutoFilter.Ref == "" {
		return nil
	}
	rng, ok := xlsxParseRangeRef(s.AutoFilter.Ref)
	if !ok || rng.EndRow <= rng.StartRow {
		return nil
	}
	if s.HiddenRows == nil {
		s.HiddenRows = make(map[int]bool)
	}
	date1904 := s.isDate1904()
	evalCustom := func(cell Cell, crit SheetFilterCustomCriterion) bool {
		op := strings.ToLower(strings.TrimSpace(crit.Operator))
		if op == "" {
			op = "equal"
		}
		txt := cell.Text
		if txt == "" {
			txt = cell.Raw
		}
		cNum, cIsNum := xlsxCellSortNumeric(cell)
		vNum, vErr := strconv.ParseFloat(strings.TrimSpace(crit.Val), 64)
		vIsNum := vErr == nil && !math.IsNaN(vNum) && !math.IsInf(vNum, 0)
		switch op {
		case "equal":
			if cIsNum && vIsNum {
				return math.Abs(cNum-vNum) <= 1e-12
			}
			return xlsxMatchFilterWildcard(crit.Val, txt)
		case "notequal":
			if cIsNum && vIsNum {
				return math.Abs(cNum-vNum) > 1e-12
			}
			return !xlsxMatchFilterWildcard(crit.Val, txt)
		case "greaterthan":
			if vIsNum {
				return cIsNum && cNum > vNum
			}
			return strings.ToLower(txt) > strings.ToLower(crit.Val)
		case "greaterthanorequal":
			if vIsNum {
				return cIsNum && cNum >= vNum
			}
			return strings.ToLower(txt) >= strings.ToLower(crit.Val)
		case "lessthan":
			if vIsNum {
				return cIsNum && cNum < vNum
			}
			return strings.ToLower(txt) < strings.ToLower(crit.Val)
		case "lessthanorequal":
			if vIsNum {
				return cIsNum && cNum <= vNum
			}
			return strings.ToLower(txt) <= strings.ToLower(crit.Val)
		default:
			return true
		}
	}
	top10Cut := make(map[int]float64)
	dynAvg := make(map[int]float64)
	for fi, fc := range s.AutoFilter.FilterColumns {
		col := rng.StartCol + fc.ColID
		if fc.Top10 != nil {
			var nums []float64
			for r := rng.StartRow + 1; r <= rng.EndRow; r++ {
				if v, okNum := xlsxCellSortNumeric(s.Cell(r, col)); okNum {
					nums = append(nums, v)
				}
			}
			if len(nums) > 0 {
				sort.Float64s(nums)
				k := int(math.Round(fc.Top10.Val))
				if fc.Top10.Percent {
					k = max(1, int(math.Floor(float64(len(nums))*fc.Top10.Val/100.0)))
				}
				if k < 1 {
					k = 1
				}
				if k > len(nums) {
					k = len(nums)
				}
				if fc.Top10.Top {
					top10Cut[fi] = nums[len(nums)-k]
				} else {
					top10Cut[fi] = nums[k-1]
				}
			}
		}
		if fc.DynamicFilter != nil {
			sum := 0.0
			cnt := 0
			for r := rng.StartRow + 1; r <= rng.EndRow; r++ {
				if v, okNum := xlsxCellSortNumeric(s.Cell(r, col)); okNum {
					sum += v
					cnt++
				}
			}
			if cnt > 0 {
				dynAvg[fi] = sum / float64(cnt)
			}
		}
	}
	for r := rng.StartRow + 1; r <= rng.EndRow; r++ {
		visible := true
		for fi, fc := range s.AutoFilter.FilterColumns {
			col := rng.StartCol + fc.ColID
			cell := s.Cell(r, col)
			txt := cell.Text
			if txt == "" {
				txt = cell.Raw
			}
			isBlank := cell.Type == CellEmpty && txt == ""
			if fc.Blank || len(fc.Values) > 0 || len(fc.DateGroups) > 0 {
				matched := false
				if fc.Blank && isBlank {
					matched = true
				}
				if !matched {
					for _, v := range fc.Values {
						if strings.EqualFold(txt, v) || strings.EqualFold(cell.Raw, v) {
							matched = true
							break
						}
					}
				}
				if !matched && len(fc.DateGroups) > 0 {
					if fv, okNum := xlsxCellSortNumeric(cell); okNum {
						tm := xlsxSerialToTime(fv, date1904)
						for _, dg := range fc.DateGroups {
							okD := true
							if dg.Year > 0 && tm.Year() != dg.Year {
								okD = false
							}
							if dg.Month > 0 && int(tm.Month()) != dg.Month {
								okD = false
							}
							if dg.Day > 0 && tm.Day() != dg.Day {
								okD = false
							}
							if okD {
								matched = true
								break
							}
						}
					}
				}
				if !matched {
					visible = false
					break
				}
			}
			if len(fc.CustomFilters) > 0 {
				if fc.CustomAnd {
					for _, cf := range fc.CustomFilters {
						if !evalCustom(cell, cf) {
							visible = false
							break
						}
					}
				} else {
					anyOK := false
					for _, cf := range fc.CustomFilters {
						if evalCustom(cell, cf) {
							anyOK = true
							break
						}
					}
					if !anyOK {
						visible = false
					}
				}
				if !visible {
					break
				}
			}
			if fc.Top10 != nil {
				v, okNum := xlsxCellSortNumeric(cell)
				cut, hasCut := top10Cut[fi]
				if !okNum || !hasCut || (fc.Top10.Top && v < cut) || (!fc.Top10.Top && v > cut) {
					visible = false
					break
				}
			}
			if fc.DynamicFilter != nil {
				dt := strings.ToLower(strings.TrimSpace(fc.DynamicFilter.Type))
				v, okNum := xlsxCellSortNumeric(cell)
				avg := dynAvg[fi]
				if dt == "aboveaverage" && (!okNum || v <= avg) {
					visible = false
					break
				}
				if dt == "belowaverage" && (!okNum || v >= avg) {
					visible = false
					break
				}
			}
		}
		if visible {
			delete(s.HiddenRows, r)
		} else {
			s.HiddenRows[r] = true
		}
	}
	return nil
}

// UngroupRows 降低指定闭区间零基行的分组大纲层级（降为0时移除分组并解除隐藏）
// 入参: startRow 起始零基行号, endRow 结束零基行号
// 返回: error 空工作表或行号越界错误
func (s *Sheet) UngroupRows(startRow, endRow int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startRow < 0 || endRow > xlsxMaxRowIdx {
		return fmt.Errorf("%w: rows %d..%d", ErrOutOfRange, startRow, endRow)
	}
	for r := startRow; r <= endRow; r++ {
		if lv := s.RowOutlineLevels[r]; lv > 1 {
			s.RowOutlineLevels[r] = lv - 1
		} else {
			delete(s.RowOutlineLevels, r)
			delete(s.HiddenRows, r)
		}
	}
	return nil
}

// UngroupCols 降低指定闭区间零基列的分组大纲层级（降为0时移除分组并解除隐藏）
// 入参: startCol 起始零基列号, endCol 结束零基列号
// 返回: error 空工作表或列号越界错误
func (s *Sheet) UngroupCols(startCol, endCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	if startCol < 0 || endCol > xlsxMaxColIdx {
		return fmt.Errorf("%w: cols %d..%d", ErrOutOfRange, startCol, endCol)
	}
	for c := startCol; c <= endCol; c++ {
		if lv := s.ColOutlineLevels[c]; lv > 1 {
			s.ColOutlineLevels[c] = lv - 1
		} else {
			delete(s.ColOutlineLevels, c)
			delete(s.HiddenCols, c)
		}
	}
	return nil
}

// SetRowCollapsed 设置指定零基行的大纲折叠按钮状态
// 入参: row 零基行号, collapsed 是否标记为折叠
// 返回: error 空工作表或行号越界错误
func (s *Sheet) SetRowCollapsed(row int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx {
		return fmt.Errorf("%w: row %d", ErrOutOfRange, row)
	}
	if !collapsed {
		delete(s.CollapsedRows, row)
		return nil
	}
	if s.CollapsedRows == nil {
		s.CollapsedRows = make(map[int]bool)
	}
	s.CollapsedRows[row] = true
	return nil
}

// SetColCollapsed 设置指定零基列的大纲折叠按钮状态
// 入参: col 零基列号, collapsed 是否标记为折叠
// 返回: error 空工作表或列号越界错误
func (s *Sheet) SetColCollapsed(col int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	if !collapsed {
		delete(s.CollapsedCols, col)
		return nil
	}
	if s.CollapsedCols == nil {
		s.CollapsedCols = make(map[int]bool)
	}
	s.CollapsedCols[col] = true
	return nil
}

// DeleteShape 按零基索引删除工作表中的矢量形状
// 入参: index 矢量形状零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteShape(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.Shapes) {
		return fmt.Errorf("%w: shape index %d", ErrOutOfRange, index)
	}
	s.Shapes = append(s.Shapes[:index], s.Shapes[index+1:]...)
	return nil
}

// DeleteSparklineGroup 按零基索引删除工作表中的迷你图分组
// 入参: index 迷你图分组零基索引
// 返回: error 空工作表或索引越界错误
func (s *Sheet) DeleteSparklineGroup(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.SparklineGroups) {
		return fmt.Errorf("%w: sparkline group index %d", ErrOutOfRange, index)
	}
	s.SparklineGroups = append(s.SparklineGroups[:index], s.SparklineGroups[index+1:]...)
	return nil
}

// SetTabColor 设置工作表标签页颜色（传nil清除标签颜色）
// 入参: c 标签颜色指针
func (s *Sheet) SetTabColor(c *gfxgo.Color) {
	if s == nil {
		return
	}
	if c == nil {
		s.TabColor = nil
		return
	}
	cp := *c
	s.TabColor = &cp
}

// AddRowBreak 在指定零基行上方插入手动水平分页符（row为新页起始0基行号）
// 入参: row 新页起始零基行号（须大于0）
// 返回: error 空工作表或行号越界错误
func (s *Sheet) AddRowBreak(row int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row <= 0 || row > xlsxMaxRowIdx {
		return fmt.Errorf("%w: row break %d", ErrOutOfRange, row)
	}
	for _, b := range s.RowBreaks {
		if b.ID == row {
			return nil
		}
	}
	s.RowBreaks = append(s.RowBreaks, SheetPageBreak{ID: row, Max: xlsxMaxColIdx, Manual: true})
	return nil
}

// AddColBreak 在指定零基列左侧插入手动垂直分页符（col为新页起始0基列号）
// 入参: col 新页起始零基列号（须大于0）
// 返回: error 空工作表或列号越界错误
func (s *Sheet) AddColBreak(col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col <= 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: col break %d", ErrOutOfRange, col)
	}
	for _, b := range s.ColBreaks {
		if b.ID == col {
			return nil
		}
	}
	s.ColBreaks = append(s.ColBreaks, SheetPageBreak{ID: col, Max: xlsxMaxRowIdx, Manual: true})
	return nil
}

// SetPrintArea 设置工作表的一个或多个打印区域（为空则清除打印区域）
// 入参: ranges 零基矩形打印区域列表
func (s *Sheet) SetPrintArea(ranges ...CellRange) {
	if s == nil {
		return
	}
	if len(ranges) == 0 {
		s.PageSetup.PrintAreas = nil
		return
	}
	s.PageSetup.PrintAreas = append([]CellRange(nil), ranges...)
}

// SetPrintTitles 设置工作表每页重复打印的标题行与标题列（如"1:2"、"A:B"）
// 入参: repeatRows 1基重复标题行区间字符串, repeatCols 列名重复标题列区间字符串
func (s *Sheet) SetPrintTitles(repeatRows, repeatCols string) {
	if s == nil {
		return
	}
	s.PageSetup.RepeatRows = strings.TrimSpace(repeatRows)
	s.PageSetup.RepeatCols = strings.TrimSpace(repeatCols)
}

// SetHeaderFooter 设置工作表的页眉页脚定义
// 入参: hf 页眉页脚配置
func (s *Sheet) SetHeaderFooter(hf SheetHeaderFooter) {
	if s == nil {
		return
	}
	s.PageSetup.HeaderFooter = hf
}

// SetFitToPage 启用适应页面缩放并设置横向与纵向页数上限（0表示该方向自动）
// 入参: fitWidth 横向适应页数, fitHeight 纵向适应页数
func (s *Sheet) SetFitToPage(fitWidth, fitHeight int) {
	if s == nil {
		return
	}
	s.PageSetup.FitToPage = true
	s.PageSetup.FitToWidth = max(0, fitWidth)
	s.PageSetup.FitToHeight = max(0, fitHeight)
	s.PageSetup.hasFitToWidth = true
	s.PageSetup.hasFitToHeight = true
}

// CellFloat 以类型安全方式读取指定零基行列单元格的浮点数值
// 入参: row 零基行号, col 零基列号
// 返回: float64 浮点数值, bool 是否成功解析为数值
func (s *Sheet) CellFloat(row, col int) (float64, bool) {
	if s == nil {
		return 0, false
	}
	c := s.Cell(row, col)
	if v, ok := xlsxCellSortNumeric(c); ok {
		return v, true
	}
	if c.Type == CellString {
		txt := strings.TrimSpace(c.Raw)
		if txt == "" {
			txt = strings.TrimSpace(c.Text)
		}
		if fv, err := strconv.ParseFloat(txt, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return fv, true
		}
	}
	return 0, false
}

// CellInt 以类型安全方式读取指定零基行列单元格的64位整数值
// 入参: row 零基行号, col 零基列号
// 返回: int64 整数值, bool 是否成功解析为整数
func (s *Sheet) CellInt(row, col int) (int64, bool) {
	fv, ok := s.CellFloat(row, col)
	if !ok {
		return 0, false
	}
	return int64(math.Round(fv)), true
}

// CellBool 以类型安全方式读取指定零基行列单元格的布尔值
// 入参: row 零基行号, col 零基列号
// 返回: bool 布尔值, bool 是否成功解析为布尔值
func (s *Sheet) CellBool(row, col int) (bool, bool) {
	if s == nil {
		return false, false
	}
	c := s.Cell(row, col)
	if c.Type == CellBool {
		return parseXMLBoolAttr(strings.TrimSpace(c.Raw)) || strings.EqualFold(strings.TrimSpace(c.Text), "true"), true
	}
	if c.Type == CellNumber {
		if fv, ok := xlsxCellSortNumeric(c); ok {
			return fv != 0, true
		}
	}
	if c.Type == CellString {
		sVal := strings.TrimSpace(c.Raw)
		if sVal == "" {
			sVal = strings.TrimSpace(c.Text)
		}
		if strings.EqualFold(sVal, "true") || sVal == "1" {
			return true, true
		}
		if strings.EqualFold(sVal, "false") || sVal == "0" {
			return false, true
		}
	}
	return false, false
}

// CellTime 以类型安全方式读取指定零基行列单元格的时间值（自动适配Date1904历法与常见ISO文本日期）
// 入参: row 零基行号, col 零基列号
// 返回: time.Time 时间值, bool 是否成功解析为时间
func (s *Sheet) CellTime(row, col int) (time.Time, bool) {
	if s == nil {
		return time.Time{}, false
	}
	c := s.Cell(row, col)
	date1904 := s.isDate1904()
	if c.Type == CellDate || c.Type == CellNumber {
		if fv, ok := xlsxCellSortNumeric(c); ok {
			return xlsxSerialToTime(fv, date1904), true
		}
	}
	txt := strings.TrimSpace(c.Raw)
	if txt == "" {
		txt = strings.TrimSpace(c.Text)
	}
	if txt != "" {
		if ser, ok := xlsxParseISODate(txt, date1904); ok {
			return xlsxSerialToTime(ser, date1904), true
		}
	}
	return time.Time{}, false
}

// UpdateCellStyle 对指定零基行列单元格的现有样式执行非零字段增量覆盖并刷新数字格式显示文本
// 入参: row 零基行号, col 零基列号, override 增量覆盖样式指针
// 返回: error 空参数或坐标越界错误
func (s *Sheet) UpdateCellStyle(row, col int, override *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || row > xlsxMaxRowIdx || col < 0 || col > xlsxMaxColIdx {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if override == nil {
		return fmt.Errorf("%w: style override", ErrNilArgument)
	}
	merged := xlsxMergeStyleOverride(s.Cell(row, col).Style, override)
	s.SetCellStyle(row, col, merged)
	return nil
}

// ValidateData 对指定零基矩形范围内的单元格执行工作表数据验证规则运行时校验并返回全部违规清单
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号
// 返回: []CellValidationError 校验不通过的单元格错误切片
func (s *Sheet) ValidateData(startRow, startCol, endRow, endCol int) []CellValidationError {
	if s == nil || len(s.DataValidations) == 0 {
		return nil
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	if startRow < 0 {
		startRow = 0
	}
	if startCol < 0 {
		startCol = 0
	}
	var sheets []*Sheet
	sheetIdx := 0
	var defNames []DefinedName
	var extLinks []WorkbookExternalLink
	if s.wb != nil {
		sheets = s.wb.Sheets
		defNames = s.wb.DefinedNames
		extLinks = s.wb.ExternalLinks
		sheetIdx = xlsxResolveSheetIndex(s)
		if sheetIdx < 0 {
			sheetIdx = 0
		}
	} else {
		sheets = []*Sheet{s}
	}
	date1904 := s.isDate1904()
	ev := &xlsxFormulaEval{
		sheets:          sheets,
		definedNames:    defNames,
		externalLinks:   extLinks,
		date1904:        date1904,
		cache:           make(map[xlsxCellCoord]xlsxFormulaValue),
		rawCache:        make(map[xlsxCellCoord]xlsxFormulaValue),
		visiting:        make(map[xlsxCellCoord]bool),
		astCache:        make(map[string]*xlsxExpr),
		sharedTemplates: make(map[xlsxSharedKey]*xlsxSharedTemplate),
		sharedScanned:   make(map[int]bool),
		vecIndices:      make(map[xlsxVecKey]*xlsxVecIndex),
		preferCached:    true,
	}
	evalFormulaScalar := func(expr string, r, c int) xlsxFormulaValue {
		f := strings.TrimSpace(expr)
		f = strings.TrimPrefix(f, "=")
		if f == "" {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		ast := ev.parseCached(f)
		if ast == nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return ev.derefScalar(ev.evalExpr(ast, sheetIdx, r, c))
	}
	evalBoundNum := func(expr string, r, c int) (float64, bool) {
		f := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(expr), "="))
		if f == "" {
			return 0, false
		}
		if fv, err := strconv.ParseFloat(f, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return fv, true
		}
		if ser, ok := xlsxParseISODate(strings.Trim(f, `"`), date1904); ok {
			return ser, true
		}
		v := evalFormulaScalar(f, r, c)
		if v.kind == xlsxValNum {
			return v.num, true
		}
		if nv, ec := xlsxValToNumber(v); ec == "" {
			return nv, true
		}
		return 0, false
	}
	checkOp := func(op string, val, b1, b2 float64, hasB2 bool) bool {
		switch strings.ToLower(strings.TrimSpace(op)) {
		case "", "between":
			if !hasB2 {
				return val >= b1
			}
			lo, hi := b1, b2
			if lo > hi {
				lo, hi = hi, lo
			}
			return val >= lo && val <= hi
		case "notbetween":
			if !hasB2 {
				return val < b1
			}
			lo, hi := b1, b2
			if lo > hi {
				lo, hi = hi, lo
			}
			return val < lo || val > hi
		case "equal":
			return math.Abs(val-b1) <= 1e-12
		case "notequal":
			return math.Abs(val-b1) > 1e-12
		case "greaterthan":
			return val > b1
		case "lessthan":
			return val < b1
		case "greaterthanorequal":
			return val >= b1
		case "lessthanorequal":
			return val <= b1
		default:
			return true
		}
	}
	resolveList := func(formula string, r, c int) []string {
		f := strings.TrimSpace(formula)
		if len(f) >= 2 && f[0] == '"' && f[len(f)-1] == '"' {
			inner := f[1 : len(f)-1]
			parts := strings.Split(inner, ",")
			out := make([]string, 0, len(parts))
			for _, p := range parts {
				out = append(out, strings.TrimSpace(p))
			}
			return out
		}
		f = strings.TrimPrefix(f, "=")
		ast := ev.parseCached(f)
		if ast != nil {
			v := ev.evalExpr(ast, sheetIdx, r, c)
			mat, ec := ev.expandToMatrix(v)
			if ec == "" && len(mat) > 0 {
				var out []string
				for _, row := range mat {
					for _, it := range row {
						if it.kind != xlsxValEmpty {
							out = append(out, strings.TrimSpace(xlsxValToString(it)))
						}
					}
				}
				return out
			}
		}
		parts := strings.Split(f, ",")
		out := make([]string, 0, len(parts))
		for _, p := range parts {
			out = append(out, strings.TrimSpace(p))
		}
		return out
	}
	var errs []CellValidationError
	for _, dv := range xlsxNormalizeDataValidations(s.DataValidations) {
		rngs := dv.Ranges
		if len(rngs) == 0 && dv.SqRef != "" {
			rngs = xlsxParseSqRef(dv.SqRef)
		}
		if len(rngs) == 0 {
			continue
		}
		dvType := strings.ToLower(strings.TrimSpace(dv.Type))
		if dvType == "" || dvType == "none" {
			continue
		}
		for r := startRow; r <= endRow; r++ {
			for c := startCol; c <= endCol; c++ {
				inRange := false
				for _, rg := range rngs {
					if r >= rg.StartRow && r <= rg.EndRow && c >= rg.StartCol && c <= rg.EndCol {
						inRange = true
						break
					}
				}
				if !inRange {
					continue
				}
				cell := s.Cell(r, c)
				txt := cell.Text
				if txt == "" {
					txt = cell.Raw
				}
				isBlank := cell.Type == CellEmpty && txt == "" && cell.Formula == ""
				if isBlank {
					if dv.AllowBlank {
						continue
					}
					msg := dv.Error
					if msg == "" {
						msg = "cell value cannot be blank"
					}
					errs = append(errs, CellValidationError{Row: r, Col: c, Ref: xlsxFormatCellRef(r, c), RuleType: dv.Type, Message: msg})
					continue
				}
				valid := true
				switch dvType {
				case "whole", "decimal", "date", "time":
					numVal, okNum := s.CellFloat(r, c)
					if !okNum && (dvType == "date" || dvType == "time") {
						if ser, okD := xlsxParseISODate(strings.TrimSpace(txt), date1904); okD {
							numVal = ser
							okNum = true
						}
					}
					if !okNum {
						valid = false
					} else if dvType == "whole" && math.Abs(numVal-math.Round(numVal)) > 1e-9 {
						valid = false
					} else {
						b1, ok1 := evalBoundNum(dv.Formula1, r, c)
						b2, ok2 := evalBoundNum(dv.Formula2, r, c)
						if ok1 {
							valid = checkOp(dv.Operator, numVal, b1, b2, ok2)
						}
					}
				case "textlength":
					tLen := float64(utf8.RuneCountInString(txt))
					b1, ok1 := evalBoundNum(dv.Formula1, r, c)
					b2, ok2 := evalBoundNum(dv.Formula2, r, c)
					if ok1 {
						valid = checkOp(dv.Operator, tLen, b1, b2, ok2)
					}
				case "list":
					allowed := resolveList(dv.Formula1, r, c)
					matched := false
					for _, item := range allowed {
						if strings.EqualFold(strings.TrimSpace(txt), item) || strings.EqualFold(strings.TrimSpace(cell.Raw), item) {
							matched = true
							break
						}
					}
					valid = matched
				case "custom":
					anchorR, anchorC := rngs[0].StartRow, rngs[0].StartCol
					fExpr := dv.Formula1
					if r != anchorR || c != anchorC {
						fExpr = xlsxShiftFormula(strings.TrimPrefix(strings.TrimSpace(fExpr), "="), r-anchorR, c-anchorC)
					}
					v := evalFormulaScalar(fExpr, r, c)
					b, ec := xlsxValToBool(v)
					valid = ec == "" && b
				}
				if !valid {
					msg := dv.Error
					if msg == "" {
						msg = fmt.Sprintf("validation failed for %s rule", dv.Type)
					}
					errs = append(errs, CellValidationError{Row: r, Col: c, Ref: xlsxFormatCellRef(r, c), RuleType: dv.Type, Message: msg})
				}
			}
		}
	}
	return errs
}
