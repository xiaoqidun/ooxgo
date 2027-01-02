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
	"context"
	"crypto/sha256"
	"crypto/subtle"
	"encoding/base64"
	"fmt"
	"image"
	"image/png"
	"io"
	"math"
	"path"
	"regexp"
	"runtime"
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
		"DETECTLANGUAGE":           true,
		"DROP":                     true,
		"ECMA.CEILING":             true,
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
		"FIELDVALUE":               true,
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
		"REGEXMATCH":               true,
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
		"STOCKHISTORY":             true,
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
		"TRANSLATE":                true,
		"TRIMRANGE":                true,
		"UNICHAR":                  true,
		"UNICODE":                  true,
		"UNIQUE":                   true,
		"VALUETOTEXT":              true,
		"VAR.P":                    true,
		"VAR.S":                    true,
		"VSTACK":                   true,
		"WEBSERVICE":               true,
		"WEIBULL.DIST":             true,
		"WRAPCOLS":                 true,
		"WRAPROWS":                 true,
		"XLOOKUP":                  true,
		"XMATCH":                   true,
		"XOR":                      true,
		"Z.TEST":                   true,
	}
	xlsxDynamicArrayFunctions = map[string]bool{
		"FILTER":       true,
		"UNIQUE":       true,
		"SORT":         true,
		"SORTBY":       true,
		"SEQUENCE":     true,
		"RANDARRAY":    true,
		"XLOOKUP":      true,
		"TEXTSPLIT":    true,
		"VSTACK":       true,
		"HSTACK":       true,
		"TOCOL":        true,
		"TOROW":        true,
		"WRAPROWS":     true,
		"WRAPCOLS":     true,
		"TAKE":         true,
		"DROP":         true,
		"CHOOSEROWS":   true,
		"CHOOSECOLS":   true,
		"EXPAND":       true,
		"MAKEARRAY":    true,
		"SCAN":         true,
		"REDUCE":       true,
		"BYROW":        true,
		"BYCOL":        true,
		"MAP":          true,
		"GROUPBY":      true,
		"PIVOTBY":      true,
		"MUNIT":        true,
		"STOCKHISTORY": true,
		"TRIMRANGE":    true,
	}
	xlsxX14OnlyIconSets = map[string]bool{
		"3triangles": true,
		"3stars":     true,
		"5boxes":     true,
		"noicons":    true,
	}
	xlsxDefaultMeasureOnce  sync.Once
	xlsxDefaultMeasureFonts *fontCatalog
	xlsxSheetNameReplacer   = strings.NewReplacer("\\", "_", "/", "_", "?", "_", "*", "_", "[", "(", "]", ")", ":", "_")
	xlsxSkipChartSheetRels  = map[string]bool{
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
		xlsxRelPivotTable:       true,
		xlsxRelSlicer:           true,
		xlsxRelTimeline:         true,
		xlsxRelCtrlProp:         true,
		xlsxRelCustomProperty:   true,
		xlsxRelOLEObject:        true,
		xlsxRelControl:          true,
		xlsxRelQueryTable:       true,
		xlsxRelSheetView:        true,
	}
)

// xlsxSSItem 保存共享字符串待写出条目（纯文本、富文本片段序列与可选<rPh>/<phoneticPr>注音信息）
type xlsxSSItem struct {
	plain         string
	runs          []CellRichRun
	phonetic      string
	phoneticRuns  []CellPhoneticRun
	phoneticProps *CellPhoneticProperties
}

// xlsxSSBuilder 维护xl/sharedStrings.xml的去重共享字符串表构建状态（支持富文本去重）
type xlsxSSBuilder struct {
	items      []xlsxSSItem
	index      map[string]int
	plainIndex map[string]int
	total      int
	estBytes   int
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

// xlsxBorderSideKey 表示单个边框方向的线型、颜色与可选主题色去重键
type xlsxBorderSideKey struct {
	style         string
	colorHex      string
	hasThemeClr   bool
	themeIdx      int
	themeTintMill int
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
	numFmtID        int
	fontID          int
	fillID          int
	borderID        int
	styleXfID       int
	hAlign          string
	vAlign          string
	wrapText        bool
	textRot         int
	indent          int
	shrinkToFit     bool
	justifyLastLine bool
	readingOrder    int
	hasLocked       bool
	locked          bool
	hasHidden       bool
	hidden          bool
	isCheckbox      bool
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
	ptrCache          map[*CellStyle]int
	ptrCbCache        map[*CellStyle]int
	localStyleSrcs    []xlsxLocalStyleSrc
	trackLocalSrc     bool
	usePtrCache       bool
	hasCheckbox       bool
	checkboxBagID     int
	namedStyles       []WorkbookNamedStyle
	namedStyleXfIdx   map[string]int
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

// xlsxWorkbookWriteMeta 封装workbook.xml写出所需的计算属性、代码名、视图、自定义视图、透视缓存、外部链接、工作表ID与切片器日程表缓存元数据
type xlsxWorkbookWriteMeta struct {
	calcProps         *WorkbookCalcProperties
	codeName          string
	view              *WorkbookView
	customViews       []WorkbookCustomView
	pivotCaches       []xlsxPivotCacheWriteRef
	externalLinkRIDs  []string
	slicerCacheRIDs   []string
	timelineCacheRIDs []string
	sheetIDs          []int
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
	oleRIDs            []string
	oleExtraRIDs       []map[string]string
	activeXRIDs        []string
	activeXExtraRIDs   []map[string]string
	customPropRIDs     []string
	linkRIDs           map[xlsxMergeKey]string
	rangeLinkRIDs      []string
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
	calcOrigin  int
}

// xlsxRichFieldWriteItem 记录待写入xl/richData/的非图片富数据字段条目（支持自定义类型标签、字段类型、嵌套与数组引用）
type xlsxRichFieldWriteItem struct {
	typeName string
	keys     []string
	keyTypes []string
	vals     []string
}

// xlsxRichValueWriteItem 统一记录待写入xl/richData/的单个富值条目（图片或富数据字段）
type xlsxRichValueWriteItem struct {
	isField bool
	img     xlsxRichImageWriteItem
	field   xlsxRichFieldWriteItem
}

// xlsxDrawImageRIDs 记录单张绘图图片的主位图关系ID、可选SVG矢量关系ID与超链接关系ID
type xlsxDrawImageRIDs struct {
	mainRID string
	svgRID  string
	linkRID string
}

// xlsxDrawingRelHooks 封装工作表绘图序列化期间按需分配图片媒体、SmartArt图示部件与外部超链接关系的回调集合
type xlsxDrawingRelHooks struct {
	addImage    func(data []byte, format string) string
	addLink     func(uri string) string
	addSmartArt func(parts *SmartArtParts) (dmRID, loRID, qsRID, csRID string)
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
	texts       []string
	nums        []float64
	isNum       []bool
	dates       []time.Time
	isDate      []bool
	sortKs      []float64
	hasSK       []bool
	sharedKeys  []string
	sharedKinds []string
}

// xlsxPivotSharedVal 表示数据透视表缓存共享项的规范化类型与值
type xlsxPivotSharedVal struct {
	kind  string
	num   float64
	str   string
	boolV bool
	empty bool
}

// xlsxPivotAxisNode 表示透视表多级行轴或列轴树中的单个分组节点
type xlsxPivotAxisNode struct {
	fieldIdx    int
	depth       int
	label       string
	sortNum     float64
	hasNum      bool
	sortDate    time.Time
	hasDate     bool
	records     []*xlsxPivotRecord
	children    []*xlsxPivotAxisNode
	parent      *xlsxPivotAxisNode
	sibIdx      int
	isCalc      bool
	calcFormula string
}

// xlsxPivotRowLine 表示透视表展开渲染后的单条逻辑行（明细行、各级小计行或计算项行）
type xlsxPivotRowLine struct {
	labels       []string
	indent       int
	node         *xlsxPivotAxisNode
	isSubtotal   bool
	isCalcItem   bool
	calcFieldIdx int
	calcFormula  string
	records      []*xlsxPivotRecord
}

// xlsxPivotColLeaf 表示透视表展开渲染后的单个列轴叶子、小计列或计算项列
type xlsxPivotColLeaf struct {
	labels       []string
	level        int
	node         *xlsxPivotAxisNode
	isSubtotal   bool
	isCalcItem   bool
	calcFieldIdx int
	calcFormula  string
	records      []*xlsxPivotRecord
}

// xlsxPivotCalcParser 实现透视表计算字段与计算项公式的递归下降算术表达式求值器
type xlsxPivotCalcParser struct {
	src     string
	pos     int
	depth   int
	fields  map[string]float64
	resolve func(name string) (float64, bool, bool)
	err     bool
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

// xlsxOrigMetaRichInfo 保存源XLSX包内既有metadata.xml与richData三部件的探测统计结果供增量合并使用
type xlsxOrigMetaRichInfo struct {
	metaPath        string
	metaXML         []byte
	daCMIdx         int
	pyCMIdx         int
	cmCount         int
	vmCount         int
	richStructPath  string
	richStructXML   []byte
	richStructCount int
	richImgStruct   int
	richImgKeys     []string
	richValPath     string
	richValXML      []byte
	richValCount    int
	richRelPath     string
	richRelXML      []byte
	richRelCount    int
	richNextRID     int
}

// xlsxLocalStyleSrc 记录并发分表局部样式构建器每个xf槽对应的原始样式指针与复选框标记
type xlsxLocalStyleSrc struct {
	st   *CellStyle
	isCb bool
}

// xlsxDateStyleCacheKey 表示无日期格式单元格按源样式指针、默认日期格式与复选框标记复用的样式缓存键
type xlsxDateStyleCacheKey struct {
	src   *CellStyle
	fmt   string
	isChk bool
}

// xlsxSheetHyperEntry 表示工作表写出阶段收集的单元格级超链接条目
type xlsxSheetHyperEntry struct {
	r, c     int
	rid      string
	location string
	tooltip  string
}

// xlsxXMLIdxPatch 记录并发分表XML中待回填为全局样式或共享字符串索引的字节区间
type xlsxXMLIdxPatch struct {
	kind     uint8
	start    int
	end      int
	localIdx int
}

// xlsxPendingSheetBuild 保存多工作表并发序列化时的输入上下文与中间输出状态
type xlsxPendingSheetBuild struct {
	sh           *Sheet
	sheetIdx     int
	sheetPart    string
	sheetCT      string
	rels         xlsxSheetRelBuild
	mdw          float64
	ps           SheetPageSetup
	useFit       bool
	localSS      *xlsxSSBuilder
	localSB      *xlsxStyleBuilder
	body         []byte
	patches      []xlsxXMLIdxPatch
	hyperEntries []xlsxSheetHyperEntry
	ssMap        []int
	sbMap        []int
}

// xlsxRangeHyperlinkIndex 为工作表区域超链接构建按起始行排序的前缀最大结束行索引
type xlsxRangeHyperlinkIndex struct {
	items           []xlsxSheetHyperlink
	prefixMaxEndRow []int
}

// NewWorkbook 创建包含默认应用属性的新空白XLSX工作簿
// 返回: *Workbook 空白工作簿实例
func NewWorkbook() *Workbook {
	return &Workbook{
		Properties: DocumentProperties{
			Application: "xiaoqidun/ooxgo",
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
		index:      make(map[string]int),
		plainIndex: make(map[string]int),
	}
}

// xlsxNewStyleBuilder 创建符合Excel 16内置索引约定并保留工作簿Normal基准字体的样式表构建器
// 入参: normalFamily 基准字体名称, normalScheme 基准字体主题槽位, normalSizePt 基准字号磅值
// 返回: *xlsxStyleBuilder 样式表构建器
func xlsxNewStyleBuilder(normalFamily, normalScheme string, normalSizePt float64) *xlsxStyleBuilder {
	b := &xlsxStyleBuilder{
		nextNumFmtID:  xlsxCustomNumFmtStart,
		numFmtIndex:   make(map[string]int),
		fontIndex:     make(map[xlsxFontKey]int),
		fillIndex:     make(map[string]int),
		borderIndex:   make(map[xlsxBorderKey]int),
		xfIndex:       make(map[xlsxXfKey]int),
		dxfIndex:      make(map[string]int),
		ptrCache:      make(map[*CellStyle]int),
		ptrCbCache:    make(map[*CellStyle]int),
		checkboxBagID: 1,
	}
	fam := strings.TrimSpace(normalFamily)
	if fam == "" {
		fam = "Calibri"
	}
	sz := xlsxClampFontSize(normalSizePt, xlsxDefaultFontSizePt)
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

// xlsxWriteColorARGBHex 将非预乘gfxgo.Color零分配写入8字节大写AARRGGBB数组
// 入参: dst 8字节目标数组指针, c 待转换颜色值
func xlsxWriteColorARGBHex(dst *[8]byte, c gfxgo.Color) {
	a := uint8(math.Round(clamp01(float64(c.A)) * 255.0))
	if a == 0 && (c.R > 0 || c.G > 0 || c.B > 0) {
		a = 255
	}
	r := uint8(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255.0))
	const hex = "0123456789ABCDEF"
	dst[0] = hex[a>>4]
	dst[1] = hex[a&0x0F]
	dst[2] = hex[r>>4]
	dst[3] = hex[r&0x0F]
	dst[4] = hex[g>>4]
	dst[5] = hex[g&0x0F]
	dst[6] = hex[b>>4]
	dst[7] = hex[b&0x0F]
}

// xlsxAppendColorARGBHex 将非预乘gfxgo.Color零分配以8位大写AARRGGBB追加至字节缓冲
// 入参: buf 目标字节缓冲, c 待转换颜色值
// 返回: []byte 追加颜色后的字节切片
func xlsxAppendColorARGBHex(buf []byte, c gfxgo.Color) []byte {
	var out [8]byte
	xlsxWriteColorARGBHex(&out, c)
	return append(buf, out[:]...)
}

// xlsxAppendColorRGBHex 将非预乘gfxgo.Color零分配以6位大写RRGGBB追加至字节缓冲
// 入参: buf 目标字节缓冲, c 待转换颜色值
// 返回: []byte 追加颜色后的字节切片
func xlsxAppendColorRGBHex(buf []byte, c gfxgo.Color) []byte {
	var out [8]byte
	xlsxWriteColorARGBHex(&out, c)
	return append(buf, out[2:]...)
}

// xlsxColorToARGBHex 将非预乘gfxgo.Color格式化为8位大写AARRGGBB字符串
// 入参: c 待转换颜色值
// 返回: string 8位大写AARRGGBB十六进制字符串
func xlsxColorToARGBHex(c gfxgo.Color) string {
	var out [8]byte
	xlsxWriteColorARGBHex(&out, c)
	return string(out[:])
}

// xlsxFiniteOr 若v为有限浮点数则返回v否则回退def
// 入参: v 待检浮点数, def 回退默认值
// 返回: float64 有限浮点结果
func xlsxFiniteOr(v, def float64) float64 {
	if !isFiniteFloat(v) {
		return def
	}
	return v
}

// xlsxFinitePosOr 若v为有限正数则返回v否则回退def
// 入参: v 待检浮点数, def 回退默认值
// 返回: float64 有限正数结果
func xlsxFinitePosOr(v, def float64) float64 {
	if !isFiniteFloat(v) || v <= 0 {
		return def
	}
	return v
}

// xlsxFiniteNonNegOr 若v为有限非负数则返回v否则回退def
// 入参: v 待检浮点数, def 回退默认值
// 返回: float64 有限非负数结果
func xlsxFiniteNonNegOr(v, def float64) float64 {
	if !isFiniteFloat(v) || v < 0 {
		return def
	}
	return v
}

// xlsxClampFontSize 校验字号为有限正数并夹紧至防整数溢出安全区间
// 入参: sz 原始字号, def 非法时的回退字号
// 返回: float64 安全有限字号
func xlsxClampFontSize(sz, def float64) float64 {
	if !isFiniteFloat(sz) || sz <= 0 {
		return def
	}
	if sz > 4096 {
		return 4096
	}
	return sz
}

// xlsxClampTint 校验主题色调修饰系数tint为有限数并夹紧至[-1,1]
// 入参: t 原始tint值
// 返回: float64 安全有限tint值
func xlsxClampTint(t float64) float64 {
	if !isFiniteFloat(t) {
		return 0
	}
	if t < -1 {
		return -1
	}
	if t > 1 {
		return 1
	}
	return t
}

// xlsxAppendFloatTrim 按指定小数位将浮点数零分配追加至缓冲区并去除尾部多余零（非有限值回退"0"）
// 入参: buf 目标字节缓冲, v 浮点数值, prec 保留小数位数
// 返回: []byte 追加结果后的字节切片
func xlsxAppendFloatTrim(buf []byte, v float64, prec int) []byte {
	if !isFiniteFloat(v) {
		return append(buf, '0')
	}
	var scratch [64]byte
	b := strconv.AppendFloat(scratch[:0], v, 'f', prec, 64)
	hasDot := false
	for _, ch := range b {
		if ch == '.' {
			hasDot = true
			break
		}
	}
	if hasDot {
		for len(b) > 0 && b[len(b)-1] == '0' {
			b = b[:len(b)-1]
		}
		if len(b) > 0 && b[len(b)-1] == '.' {
			b = b[:len(b)-1]
		}
	}
	if len(b) == 2 && b[0] == '-' && b[1] == '0' {
		return append(buf, '0')
	}
	return append(buf, b...)
}

// xlsxNewRangeHyperlinkIndex 为区域超链接列表建立行区间二分索引
// 入参: links 原始区域超链接切片
// 返回: *xlsxRangeHyperlinkIndex 索引对象（为空时返回nil）
func xlsxNewRangeHyperlinkIndex(links []xlsxSheetHyperlink) *xlsxRangeHyperlinkIndex {
	if len(links) == 0 {
		return nil
	}
	items := make([]xlsxSheetHyperlink, len(links))
	copy(items, links)
	sort.Slice(items, func(i, j int) bool {
		if items[i].rng.StartRow != items[j].rng.StartRow {
			return items[i].rng.StartRow < items[j].rng.StartRow
		}
		return items[i].rng.StartCol < items[j].rng.StartCol
	})
	pref := make([]int, len(items))
	maxEnd := -1
	for i, it := range items {
		if it.rng.EndRow > maxEnd {
			maxEnd = it.rng.EndRow
		}
		pref[i] = maxEnd
	}
	return &xlsxRangeHyperlinkIndex{items: items, prefixMaxEndRow: pref}
}

// xlsxFormatFloatTrim 按指定小数位格式化浮点数并去除尾部多余零（非有限值安全回退"0"）
// 入参: v 浮点数值, prec 保留小数位数
// 返回: string 去除尾部零后的数字字符串
func xlsxFormatFloatTrim(v float64, prec int) string {
	var scratch [64]byte
	return string(xlsxAppendFloatTrim(scratch[:0], v, prec))
}

// xlsxAppendXStringXML 将字符串按ST_Xstring编码后进行XML转义并追加至缓冲区
// 入参: buf 目标字节缓冲, s 原始字符串
// 返回: []byte 追加编码并转义后的字节切片
func xlsxAppendXStringXML(buf []byte, s string) []byte {
	return appendXMLEscaped(buf, encodeXString(s))
}

// xlsxSanitizeSheetName 规范化工作表名称并过滤XML与公式非法符号（不施加31字符截断限制）
// 入参: name 原始工作表名称, idx 工作表零基序号
// 返回: string 规范化后的合法工作表名称
func xlsxSanitizeSheetName(name string, idx int) string {
	cleaned := strings.TrimSpace(name)
	cleaned = xlsxSheetNameReplacer.Replace(cleaned)
	cleaned = strings.Trim(cleaned, "'")
	if cleaned == "" {
		return "Sheet" + strconv.Itoa(idx+1)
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
			cand = base + strconv.Itoa(seq)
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
		if diff < bestDiff || (diff == bestDiff && id < bestID) {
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
		hasValidSz := isFiniteFloat(r.FontSize) && r.FontSize > 0
		hasExplicitOff := (!r.Bold && r.explicitBold) || (!r.Italic && r.explicitItalic) || (!r.Strikeout && r.explicitStrikeout) || (!r.Underline && r.explicitUnderline)
		hasPr := r.hasRPr || hasExplicitOff || r.FontFamily != "" || r.FontScheme != "" || hasValidSz || r.Bold || r.Italic || r.Underline || r.Strikeout || r.FontBaseline != "" || r.Color != nil || r.ThemeColor != nil
		if hasPr {
			buf = append(buf, `<rPr>`...)
			if r.Bold {
				buf = append(buf, `<b/>`...)
			} else if r.explicitBold {
				buf = append(buf, `<b val="0"/>`...)
			}
			if r.Italic {
				buf = append(buf, `<i/>`...)
			} else if r.explicitItalic {
				buf = append(buf, `<i val="0"/>`...)
			}
			if r.Strikeout {
				buf = append(buf, `<strike/>`...)
			} else if r.explicitStrikeout {
				buf = append(buf, `<strike val="0"/>`...)
			}
			if r.Underline {
				if r.UnderlineStyle != "" && r.UnderlineStyle != "single" {
					buf = append(buf, `<u val="`...)
					buf = appendXMLEscaped(buf, r.UnderlineStyle)
					buf = append(buf, `"/>`...)
				} else {
					buf = append(buf, `<u/>`...)
				}
			} else if r.explicitUnderline {
				buf = append(buf, `<u val="none"/>`...)
			}
			if r.FontBaseline != "" && r.FontBaseline != "baseline" {
				buf = append(buf, `<vertAlign val="`...)
				buf = appendXMLEscaped(buf, r.FontBaseline)
				buf = append(buf, `"/>`...)
			}
			if hasValidSz {
				buf = append(buf, `<sz val="`...)
				buf = append(buf, xlsxFormatFloatTrim(xlsxClampFontSize(r.FontSize, xlsxDefaultFontSizePt), 1)...)
				buf = append(buf, `"/>`...)
			}
			if r.ThemeColor != nil {
				buf = append(buf, `<color theme="`...)
				buf = strconv.AppendInt(buf, int64(r.ThemeColor.Theme), 10)
				if t := xlsxClampTint(r.ThemeColor.Tint); t != 0 {
					buf = append(buf, `" tint="`...)
					buf = append(buf, xlsxFormatFloatTrim(t, 4)...)
				}
				buf = append(buf, `"/>`...)
			} else if r.Color != nil {
				buf = append(buf, `<color rgb="`...)
				buf = xlsxAppendColorARGBHex(buf, *r.Color)
				buf = append(buf, `"/>`...)
			}
			if r.FontFamily != "" {
				buf = append(buf, `<rFont val="`...)
				buf = appendXMLEscaped(buf, r.FontFamily)
				buf = append(buf, `"/>`...)
			}
			if r.FontScheme != "" {
				buf = append(buf, `<scheme val="`...)
				buf = appendXMLEscaped(buf, r.FontScheme)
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

// xlsxResolveProtectionHash 当明文口令非空时按指定或默认SHA-512算法与合法迭代轮数派生Agile保护哈希（失败直接返回错误，禁止降级弱保护）
// 入参: password 明文保护口令字节切片, ph 已有保护哈希配置
// 返回: ProtectionHash 解析或派生后的保护哈希, error 算法非法、迭代数越界或随机数错误
func xlsxResolveProtectionHash(password []byte, ph ProtectionHash) (ProtectionHash, error) {
	if len(password) == 0 {
		return ph, nil
	}
	alg := strings.TrimSpace(ph.Algorithm)
	if alg == "" {
		alg = "SHA-512"
	}
	spin := ph.SpinCount
	if spin == 0 {
		spin = offCryptoDefaultSpinCount
	}
	return hashProtectionPassword(password, alg, spin)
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
		buf = append(buf, xlsxFormatHex4(ph.LegacyXOR)...)
		buf = append(buf, '"')
	}
	return buf
}

// xlsxFormatHex4 将16位无符号整数格式化为4位大写十六进制字符串
// 入参: v 16位无符号整数
// 返回: string 4位大写十六进制字符串
func xlsxFormatHex4(v uint16) string {
	const hex = "0123456789ABCDEF"
	var b [4]byte
	b[0] = hex[(v>>12)&0xF]
	b[1] = hex[(v>>8)&0xF]
	b[2] = hex[(v>>4)&0xF]
	b[3] = hex[v&0xF]
	return string(b[:])
}

// xlsxFormatPad2 将非负整数格式化为至少2位前导零字符串
// 入参: v 待格式化整数
// 返回: string 两位数字字符串
func xlsxFormatPad2(v int) string {
	if v >= 0 && v < 10 {
		return string([]byte{'0', byte('0' + v)})
	}
	return strconv.Itoa(v)
}

// xlsxFormatPad4 将年份等整数格式化为至少4位前导零字符串
// 入参: v 待格式化整数
// 返回: string 四位数字字符串
func xlsxFormatPad4(v int) string {
	if v >= 0 && v < 10000 {
		var b [4]byte
		b[0] = byte('0' + (v/1000)%10)
		b[1] = byte('0' + (v/100)%10)
		b[2] = byte('0' + (v/10)%10)
		b[3] = byte('0' + v%10)
		return string(b[:])
	}
	return strconv.Itoa(v)
}

// xlsxFormatPad12 将非负整数格式化为12位十进制前导零字符串
// 入参: v 待格式化整数
// 返回: string 12位十进制数字字符串
func xlsxFormatPad12(v int) string {
	s := strconv.Itoa(v)
	if len(s) >= 12 {
		return s
	}
	return "000000000000"[:12-len(s)] + s
}

// xlsxFormatHex12 将非负整数格式化为12位大写十六进制前导零字符串
// 入参: v 待格式化整数
// 返回: string 12位大写十六进制字符串
func xlsxFormatHex12(v int) string {
	const hex = "0123456789ABCDEF"
	u := uint64(v)
	var b [12]byte
	for i := 11; i >= 0; i-- {
		b[i] = hex[u&0xF]
		u >>= 4
	}
	return string(b[:])
}

// xlsxRasterizeSVGFallbackPNG 调用内置SVG光栅化引擎生成兼容回退PNG，仅在SVG非法损坏时退化为1x1透明PNG
// 入参: svgData SVG原始字节, widthPt 目标宽度pt, heightPt 目标高度pt
// 返回: []byte PNG字节切片
func xlsxRasterizeSVGFallbackPNG(svgData []byte, widthPt, heightPt float64) []byte {
	w, h := widthPt, heightPt
	if w <= 0 {
		w = 144
	}
	if h <= 0 {
		h = 108
	}
	if pngBytes, _, _, err := buildSVGBlipFallbackPNG(svgData, w, h); err == nil && len(pngBytes) > 0 {
		return pngBytes
	}
	if pngBytes, ok := rasterizeSVGToFallbackPNG(svgData, w, h, xlsxDefaultFontCatalog()); ok && len(pngBytes) > 0 {
		return pngBytes
	}
	var out bytes.Buffer
	_ = png.Encode(&out, image.NewNRGBA(image.Rect(0, 0, 1, 1)))
	return out.Bytes()
}

// xlsxRawXMLHasRootLocal 用XML扫描器检查原始片段首个元素节点的本地名是否匹配目标标签（支持任意命名空间前缀）
// 入参: raw 原始XML片段字节切片, local 目标元素本地名
// 返回: bool 首元素节点本地名是否匹配
func xlsxRawXMLHasRootLocal(raw []byte, local string) bool {
	if len(raw) == 0 || local == "" {
		return false
	}
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			return sc.isLocal(local)
		}
	}
	return false
}

// xlsxEnsureNamedSheetViewRawNS 为带自定义前缀却缺少xmlns声明的协作命名视图原始XML补齐标准namedSheetViews命名空间绑定
// 入参: raw 原始协作命名视图XML片段
// 返回: []byte 命名空间绑定完备的XML片段
func xlsxEnsureNamedSheetViewRawNS(raw []byte) []byte {
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			pfx := string(sc.prefix())
			if pfx == "" || sc.namespaceURI() != "" {
				return raw
			}
			inQ := byte(0)
			gt := -1
			for i := sc.tagStart + 1; i < len(raw); i++ {
				ch := raw[i]
				if inQ != 0 {
					if ch == inQ {
						inQ = 0
					}
					continue
				}
				if ch == '"' || ch == '\'' {
					inQ = ch
					continue
				}
				if ch == '>' {
					gt = i
					break
				}
			}
			if gt <= sc.tagStart {
				return raw
			}
			ins := gt
			if raw[gt-1] == '/' {
				ins = gt - 1
			}
			var out []byte
			out = append(out, raw[:ins]...)
			out = append(out, ` xmlns:`...)
			out = append(out, pfx...)
			out = append(out, `="`+xlsxNSSheetViews+`"`...)
			out = append(out, raw[ins:]...)
			return out
		}
	}
	return raw
}

// xlsxAppendFilterColumnBodyXML 将单列筛选条件子元素按可选命名空间前缀序列化为XML字节切片
// 入参: buf 目标字节缓冲, fc 单列筛选条件, pfx 子元素命名空间前缀（空或"x:"）, sb 样式构建器, srcDxfs 源工作簿原始dxf切片
// 返回: []byte 追加列筛选条件体后的字节切片
func xlsxAppendFilterColumnBodyXML(buf []byte, fc SheetFilterColumn, pfx string, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle) []byte {
	hasFilters := fc.Blank || len(fc.Values) > 0 || len(fc.DateGroups) > 0
	if hasFilters {
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, "filters"...)
		if fc.Blank {
			buf = append(buf, ` blank="1"`...)
		}
		if len(fc.Values) == 0 && len(fc.DateGroups) == 0 {
			buf = append(buf, `/>`...)
			return buf
		}
		buf = append(buf, '>')
		for _, v := range fc.Values {
			buf = append(buf, '<')
			buf = append(buf, pfx...)
			buf = append(buf, `filter val="`...)
			buf = xlsxAppendXStringXML(buf, v)
			buf = append(buf, `"/>`...)
		}
		for _, dg := range fc.DateGroups {
			buf = append(buf, '<')
			buf = append(buf, pfx...)
			buf = append(buf, "dateGroupItem"...)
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
		buf = append(buf, "</"...)
		buf = append(buf, pfx...)
		return append(buf, "filters>"...)
	}
	if len(fc.CustomFilters) > 0 {
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, "customFilters"...)
		if fc.CustomAnd {
			buf = append(buf, ` and="1"`...)
		}
		buf = append(buf, '>')
		for _, cf := range fc.CustomFilters {
			buf = append(buf, '<')
			buf = append(buf, pfx...)
			buf = append(buf, "customFilter"...)
			if cf.Operator != "" && !strings.EqualFold(cf.Operator, "equal") {
				buf = append(buf, ` operator="`...)
				buf = appendXMLEscaped(buf, cf.Operator)
				buf = append(buf, '"')
			}
			buf = append(buf, ` val="`...)
			buf = xlsxAppendXStringXML(buf, cf.Value)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, "</"...)
		buf = append(buf, pfx...)
		return append(buf, "customFilters>"...)
	}
	if fc.Top10 != nil {
		t := fc.Top10
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, "top10"...)
		if !t.Top {
			buf = append(buf, ` top="0"`...)
		}
		if t.Percent {
			buf = append(buf, ` percent="1"`...)
		}
		tVal := t.Value
		if math.IsNaN(tVal) || math.IsInf(tVal, 0) {
			tVal = 10
		}
		buf = append(buf, ` val="`...)
		buf = append(buf, xlsxFormatFloatTrim(tVal, 4)...)
		buf = append(buf, '"')
		if t.FilterValue != 0 && !math.IsNaN(t.FilterValue) && !math.IsInf(t.FilterValue, 0) {
			buf = append(buf, ` filterVal="`...)
			buf = append(buf, xlsxFormatFloatTrim(t.FilterValue, 6)...)
			buf = append(buf, '"')
		}
		return append(buf, `/>`...)
	}
	if fc.DynamicFilter != nil {
		df := fc.DynamicFilter
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, `dynamicFilter type="`...)
		buf = appendXMLEscaped(buf, df.Type)
		buf = append(buf, '"')
		if df.HasValue && !math.IsNaN(df.Value) && !math.IsInf(df.Value, 0) {
			buf = append(buf, ` val="`...)
			buf = append(buf, xlsxFormatFloatTrim(df.Value, 6)...)
			buf = append(buf, '"')
		}
		if df.HasMax && !math.IsNaN(df.MaxValue) && !math.IsInf(df.MaxValue, 0) {
			buf = append(buf, ` maxVal="`...)
			buf = append(buf, xlsxFormatFloatTrim(df.MaxValue, 6)...)
			buf = append(buf, '"')
		}
		if df.ValueISO != "" {
			buf = append(buf, ` valIso="`...)
			buf = appendXMLEscaped(buf, df.ValueISO)
			buf = append(buf, '"')
		}
		if df.MaxISO != "" {
			buf = append(buf, ` maxValIso="`...)
			buf = appendXMLEscaped(buf, df.MaxISO)
			buf = append(buf, '"')
		}
		return append(buf, `/>`...)
	}
	if fc.ColorFilter != nil {
		cf := fc.ColorFilter
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, "colorFilter"...)
		if mapped, ok := xlsxRemapDXFID(sb, srcDxfs, cf.HasDXFID || cf.DXFID > 0, cf.DXFID); ok {
			buf = append(buf, ` dxfId="`...)
			buf = strconv.AppendInt(buf, int64(mapped), 10)
			buf = append(buf, '"')
		} else if cf.Color != nil && sb != nil {
			var dxf ConditionalFormatStyle
			cCopy := *cf.Color
			if cf.CellColor {
				dxf.FillColor = &cCopy
			} else {
				dxf.FontColor = &cCopy
			}
			dxfID := sb.addDXF(dxf)
			buf = append(buf, ` dxfId="`...)
			buf = strconv.AppendInt(buf, int64(dxfID), 10)
			buf = append(buf, '"')
		}
		if !cf.CellColor {
			buf = append(buf, ` cellColor="0"`...)
		}
		return append(buf, `/>`...)
	}
	if fc.IconFilter != nil {
		ic := fc.IconFilter
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, `iconFilter iconSet="`...)
		buf = appendXMLEscaped(buf, ic.IconSet)
		buf = append(buf, `" iconId="`...)
		buf = strconv.AppendInt(buf, int64(ic.IconID), 10)
		return append(buf, `"/>`...)
	}
	return buf
}

// xlsxBuildNamedSheetViewsXML 将Office 365协作命名视图切片按[MS-XLSX] namedSheetViews规范序列化为xl/namedSheetViews/namedSheetView*.xml字节
// 入参: views 协作命名视图切片, sb 样式构建器, srcDxfs 源工作簿原始dxf切片
// 返回: []byte 标准协作命名视图XML字节切片
func xlsxBuildNamedSheetViewsXML(views []SheetCollabView, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<namedSheetViews xmlns="`+xlsxNSSheetViews+`" xmlns:x="`+xlsxNSMain+`">`...)
	for i, cv := range views {
		if xlsxRawXMLHasRootLocal(cv.RawXML, "namedSheetView") {
			buf = append(buf, xlsxEnsureNamedSheetViewRawNS(cv.RawXML)...)
			continue
		}
		id := cv.ID
		if id == "" {
			id = "{30000000-0000-0000-0000-" + xlsxFormatPad12(i+1) + "}"
		}
		name := cv.Name
		if name == "" {
			name = "View " + strconv.Itoa(i+1)
		}
		af := cv.AutoFilter
		ss := cv.SortState
		if ss == nil && af != nil {
			ss = af.SortState
		}
		filterRef := ""
		if af != nil && strings.TrimSpace(af.Ref) != "" {
			filterRef = strings.TrimSpace(af.Ref)
		} else if ss != nil && strings.TrimSpace(ss.Ref) != "" {
			filterRef = strings.TrimSpace(ss.Ref)
		}
		var validSort []SheetSortCondition
		if ss != nil {
			for _, sc := range ss.Conditions {
				if strings.TrimSpace(sc.Ref) != "" {
					validSort = append(validSort, sc)
				}
			}
		}
		hasFilterCols := af != nil && len(af.FilterColumns) > 0
		hasSort := len(validSort) > 0
		hasNsvFilter := filterRef != "" || hasFilterCols || hasSort
		buf = append(buf, `<namedSheetView name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, `" id="`...)
		buf = appendXMLEscaped(buf, id)
		if !hasNsvFilter {
			buf = append(buf, `"/>`...)
			continue
		}
		buf = append(buf, `"><nsvFilter filterId="{31000000-0000-0000-0000-`...)
		buf = append(buf, xlsxFormatPad12(i+1)...)
		buf = append(buf, `}"`...)
		if filterRef != "" {
			buf = append(buf, ` ref="`...)
			buf = appendXMLEscaped(buf, filterRef)
			buf = append(buf, '"')
		}
		buf = append(buf, ` tableId="0"`...)
		if !hasFilterCols && !hasSort {
			buf = append(buf, `/></namedSheetView>`...)
			continue
		}
		buf = append(buf, '>')
		if hasFilterCols {
			for _, fc := range af.FilterColumns {
				cid := max(0, fc.ColID)
				buf = append(buf, `<columnFilter colId="`...)
				buf = strconv.AppendInt(buf, int64(cid), 10)
				buf = append(buf, `"><filter colId="`...)
				buf = strconv.AppendInt(buf, int64(cid), 10)
				buf = append(buf, '"')
				if fc.HiddenButton {
					buf = append(buf, ` hiddenButton="1"`...)
				}
				if fc.ShowButton != nil && !*fc.ShowButton {
					buf = append(buf, ` showButton="0"`...)
				}
				hasChild := fc.Blank || len(fc.Values) > 0 || len(fc.DateGroups) > 0 || len(fc.CustomFilters) > 0 || fc.Top10 != nil || fc.DynamicFilter != nil || fc.ColorFilter != nil || fc.IconFilter != nil
				if !hasChild {
					buf = append(buf, `/></columnFilter>`...)
					continue
				}
				buf = append(buf, '>')
				buf = xlsxAppendFilterColumnBodyXML(buf, fc, "x:", sb, srcDxfs)
				buf = append(buf, `</filter></columnFilter>`...)
			}
		}
		if hasSort {
			buf = append(buf, `<sortRules`...)
			if ss.SortMethod != "" && !strings.EqualFold(ss.SortMethod, "none") {
				buf = append(buf, ` sortMethod="`...)
				buf = appendXMLEscaped(buf, ss.SortMethod)
				buf = append(buf, '"')
			}
			if ss.CaseSensitive {
				buf = append(buf, ` caseSensitive="1"`...)
			}
			buf = append(buf, '>')
			baseCol := 0
			if filterRef != "" {
				if br, ok := xlsxParseRangeRef(filterRef); ok {
					baseCol = br.StartCol
				}
			}
			for si, sc := range validSort {
				colID := si
				if sr, ok := xlsxParseRangeRef(strings.TrimSpace(sc.Ref)); ok && sr.StartCol >= baseCol {
					colID = sr.StartCol - baseCol
				}
				buf = append(buf, `<sortRule colId="`...)
				buf = strconv.AppendInt(buf, int64(colID), 10)
				buf = append(buf, `"><sortCondition`...)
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
				if mapped, ok := xlsxRemapDXFID(sb, srcDxfs, sc.HasDXFID, sc.DXFID); ok {
					buf = append(buf, ` dxfId="`...)
					buf = strconv.AppendInt(buf, int64(mapped), 10)
					buf = append(buf, '"')
				} else if sc.Color != nil && sb != nil {
					var dxf ConditionalFormatStyle
					cCopy := *sc.Color
					if strings.EqualFold(sc.SortBy, "fontColor") {
						dxf.FontColor = &cCopy
					} else {
						dxf.FillColor = &cCopy
					}
					dxfID := sb.addDXF(dxf)
					buf = append(buf, ` dxfId="`...)
					buf = strconv.AppendInt(buf, int64(dxfID), 10)
					buf = append(buf, '"')
				}
				if sc.IconSet != "" {
					buf = append(buf, ` iconSet="`...)
					buf = appendXMLEscaped(buf, sc.IconSet)
					buf = append(buf, `" iconId="`...)
					buf = strconv.AppendInt(buf, int64(sc.IconID), 10)
					buf = append(buf, '"')
				}
				buf = append(buf, `/></sortRule>`...)
			}
			buf = append(buf, `</sortRules>`...)
		}
		buf = append(buf, `</nsvFilter></namedSheetView>`...)
	}
	buf = append(buf, `</namedSheetViews>`...)
	return buf
}

// xlsxEnsureRawXMLNamespaces 为透传XML片段的首标签补齐其内部使用但尚未声明的命名空间前缀
// 入参: raw 原始XML片段
// 返回: []byte 补齐根命名空间声明后的XML字节切片
func xlsxEnsureRawXMLNamespaces(raw []byte) []byte {
	if len(raw) == 0 {
		return raw
	}
	s := string(raw)
	lt := strings.IndexByte(s, '<')
	if lt < 0 {
		return raw
	}
	gt := -1
	inQuote := byte(0)
	for i := lt + 1; i < len(s); i++ {
		ch := s[i]
		if inQuote != 0 {
			if ch == inQuote {
				inQuote = 0
			}
			continue
		}
		if ch == '"' || ch == '\'' {
			inQuote = ch
		} else if ch == '>' {
			gt = i
			break
		}
	}
	if gt <= lt {
		return raw
	}
	openTag := s[lt : gt+1]
	nsDefs := []struct {
		prefix string
		uri    string
	}{
		{"mc", nsMarkupCompat},
		{"x14", xlsxNSX14},
		{"xdr", xlsxNSXdr},
		{"r", xlsxNSRels},
		{"v", "urn:schemas-microsoft-com:vml"},
		{"o", "urn:schemas-microsoft-com:office:office"},
		{"a", "http://schemas.openxmlformats.org/drawingml/2006/main"},
	}
	var add strings.Builder
	for _, nd := range nsDefs {
		if !strings.Contains(s, "<"+nd.prefix+":") && !strings.Contains(s, " "+nd.prefix+":") && !strings.Contains(s, "\t"+nd.prefix+":") && !strings.Contains(s, "\n"+nd.prefix+":") {
			continue
		}
		if strings.Contains(openTag, "xmlns:"+nd.prefix+"=") {
			continue
		}
		add.WriteString(` xmlns:`)
		add.WriteString(nd.prefix)
		add.WriteString(`="`)
		add.WriteString(nd.uri)
		add.WriteByte('"')
	}
	if add.Len() == 0 {
		return raw
	}
	insertAt := gt
	if insertAt > lt && s[insertAt-1] == '/' {
		insertAt--
	}
	out := make([]byte, 0, len(raw)+add.Len())
	out = append(out, raw[:insertAt]...)
	out = append(out, add.String()...)
	out = append(out, raw[insertAt:]...)
	return out
}

// xlsxReplaceRelIDsInRawXML 将透传XML节点中的旧关系ID映射替换为新关系ID并补齐根命名空间
// 入参: raw 原始XML片段, oldRID 原主关系ID, newRID 新主关系ID, extraRIDs 附加预览图或子关系ID映射表
// 返回: []byte 替换关系ID并补齐命名空间后的XML字节切片
func xlsxReplaceRelIDsInRawXML(raw []byte, oldRID, newRID string, extraRIDs map[string]string) []byte {
	if len(raw) == 0 {
		return raw
	}
	repl := make(map[string]string, len(extraRIDs)+1)
	if oldRID != "" && newRID != "" && oldRID != newRID {
		repl[oldRID] = newRID
	}
	for k, v := range extraRIDs {
		if k != "" && v != "" && k != v {
			repl[k] = v
		}
	}
	out := raw
	if len(repl) > 0 {
		keys := make([]string, 0, len(repl))
		for k := range repl {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		tokens := make([]string, len(keys))
		cur := bytes.Clone(raw)
		for i, k := range keys {
			tok := "__OOXGO_RID_PH_" + strconv.Itoa(i) + "__"
			tokens[i] = tok
			for _, attr := range []string{"r:id", "r:embed", "r:link", "r:pict", "o:relid"} {
				cur = bytes.ReplaceAll(cur, []byte(attr+`="`+k+`"`), []byte(attr+`="`+tok+`"`))
				cur = bytes.ReplaceAll(cur, []byte(attr+`='`+k+`'`), []byte(attr+`="`+tok+`"`))
			}
		}
		for i, k := range keys {
			cur = bytes.ReplaceAll(cur, []byte(tokens[i]), []byte(repl[k]))
		}
		out = cur
	}
	return xlsxEnsureRawXMLNamespaces(out)
}

// xlsxAppendProtectedRangesXML 将工作表允许编辑区域<protectedRanges>序列化为标准XML
// 入参: buf 目标字节缓冲, ranges 允许编辑区域切片
// 返回: []byte 追加保护区域后的字节切片, error 保护口令哈希派生错误
func xlsxAppendProtectedRangesXML(buf []byte, ranges []SheetProtectedRange) ([]byte, error) {
	if len(ranges) == 0 {
		return buf, nil
	}
	type validPR struct {
		pr    SheetProtectedRange
		sqref string
		idx   int
	}
	var valid []validPR
	for i, pr := range ranges {
		sqref := strings.TrimSpace(pr.RangeRef)
		if sqref == "" && len(pr.Ranges) > 0 {
			parts := make([]string, len(pr.Ranges))
			for ri, rg := range pr.Ranges {
				parts[ri] = xlsxFormatRangeRef(rg)
			}
			sqref = strings.Join(parts, " ")
		}
		if sqref == "" {
			continue
		}
		valid = append(valid, validPR{pr: pr, sqref: sqref, idx: i})
	}
	if len(valid) == 0 {
		return buf, nil
	}
	buf = append(buf, `<protectedRanges>`...)
	for _, it := range valid {
		pr := it.pr
		name := pr.Name
		if name == "" {
			name = "Range" + strconv.Itoa(it.idx+1)
		}
		ph, err := xlsxResolveProtectionHash(pr.Password, pr.Hash)
		if err != nil {
			return nil, err
		}
		buf = append(buf, `<protectedRange sqref="`...)
		buf = appendXMLEscaped(buf, it.sqref)
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, '"')
		if pr.SecurityDescriptor != "" {
			buf = append(buf, ` securityDescriptor="`...)
			buf = appendXMLEscaped(buf, pr.SecurityDescriptor)
			buf = append(buf, '"')
		}
		buf = xlsxAppendProtectionHashAttrs(buf, ph, "algorithmName", "hashValue", "saltValue", "spinCount", "password")
		buf = append(buf, `/>`...)
	}
	return append(buf, `</protectedRanges>`...), nil
}

// xlsxAppendScenariosXML 将工作表假设分析方案<scenarios>序列化为标准XML
// 入参: buf 目标字节缓冲, scenarios 方案切片, curIdx 当前方案索引, showIdx 显示方案索引, sqref 作用区域sqref
// 返回: []byte 追加方案XML后的字节切片
func xlsxAppendScenariosXML(buf []byte, scenarios []SheetScenario, curIdx, showIdx int, sqref string) []byte {
	if len(scenarios) == 0 {
		return buf
	}
	buf = append(buf, `<scenarios`...)
	if curIdx > 0 {
		buf = append(buf, ` current="`...)
		buf = strconv.AppendInt(buf, int64(curIdx), 10)
		buf = append(buf, '"')
	}
	if showIdx > 0 {
		buf = append(buf, ` show="`...)
		buf = strconv.AppendInt(buf, int64(showIdx), 10)
		buf = append(buf, '"')
	}
	if strings.TrimSpace(sqref) != "" {
		buf = append(buf, ` sqref="`...)
		buf = appendXMLEscaped(buf, strings.TrimSpace(sqref))
		buf = append(buf, '"')
	}
	buf = append(buf, '>')
	for _, scItem := range scenarios {
		buf = append(buf, `<scenario name="`...)
		buf = xlsxAppendXStringXML(buf, scItem.Name)
		buf = append(buf, `" count="`...)
		buf = strconv.AppendInt(buf, int64(len(scItem.InputCells)), 10)
		buf = append(buf, '"')
		if scItem.Locked {
			buf = append(buf, ` locked="1"`...)
		}
		if scItem.Hidden {
			buf = append(buf, ` hidden="1"`...)
		}
		if scItem.User != "" {
			buf = append(buf, ` user="`...)
			buf = xlsxAppendXStringXML(buf, scItem.User)
			buf = append(buf, '"')
		}
		if scItem.Comment != "" {
			buf = append(buf, ` comment="`...)
			buf = xlsxAppendXStringXML(buf, scItem.Comment)
			buf = append(buf, '"')
		}
		if len(scItem.InputCells) == 0 {
			buf = append(buf, `/>`...)
			continue
		}
		buf = append(buf, '>')
		for _, ic := range scItem.InputCells {
			buf = append(buf, `<inputCells r="`...)
			buf = appendXMLEscaped(buf, ic.Ref)
			buf = append(buf, '"')
			if ic.Deleted {
				buf = append(buf, ` deleted="1"`...)
			}
			if ic.Undone {
				buf = append(buf, ` undone="1"`...)
			}
			if ic.Value != "" {
				buf = append(buf, ` val="`...)
				buf = xlsxAppendXStringXML(buf, ic.Value)
				buf = append(buf, '"')
			}
			if ic.NumberFormat != "" {
				buf = append(buf, ` numFmtId="`...)
				buf = appendXMLEscaped(buf, ic.NumberFormat)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</scenario>`...)
	}
	return append(buf, `</scenarios>`...)
}

// xlsxConnMatchesSnap 判断外部数据连接的全部公开字段是否与解析快照完全一致
// 入参: cn 外部数据连接对象
// 返回: bool 是否完全未修改
func xlsxConnMatchesSnap(cn WorkbookConnection) bool {
	if cn.origSnap == nil {
		return false
	}
	s := cn.origSnap
	return cn.ID == s.id &&
		cn.Name == s.name &&
		cn.Description == s.description &&
		cn.Type == s.connType &&
		cn.ConnectionString == s.connectionString &&
		cn.Command == s.command &&
		cn.CommandType == s.commandType &&
		cn.Background == s.background &&
		cn.RefreshOnLoad == s.refreshOnLoad &&
		cn.SaveData == s.saveData
}

// xlsxPatchConnectionRawXML 在保留非<dbPr>（PowerQuery/OLAP/Web/Text）及<extLst>扩展节点的前提下修补被修改的连接属性
// 入参: cn 修改后的外部连接对象, fallbackID 缺失ID时的1基默认编号
// 返回: []byte 修补后的<connection>XML字节片段
func xlsxPatchConnectionRawXML(cn WorkbookConnection, fallbackID int) []byte {
	raw := string(cn.origRawXML)
	os, oe, cs, ce, _, selfClose, ok := xlsxStreamFindXMLElement(raw, "connection")
	if !ok {
		return nil
	}
	id := cn.ID
	if id <= 0 {
		id = fallbackID
	}
	name := cn.Name
	if name == "" {
		name = "Connection" + strconv.Itoa(id)
	}
	cType := cn.Type
	if cType <= 0 {
		cType = 1
	}
	openTag := raw[os:oe]
	openTag = xlsxStreamSetTagAttr(openTag, "id", strconv.Itoa(id))
	openTag = xlsxStreamSetTagAttr(openTag, "name", encodeXString(name))
	if cn.Description != "" {
		openTag = xlsxStreamSetTagAttr(openTag, "description", encodeXString(cn.Description))
	} else {
		openTag = xlsxStreamRemoveTagAttr(openTag, "description")
	}
	openTag = xlsxStreamSetTagAttr(openTag, "type", strconv.Itoa(cType))
	if cn.Background {
		openTag = xlsxStreamSetTagAttr(openTag, "background", "1")
	} else if cn.origSnap != nil && cn.origSnap.background {
		openTag = xlsxStreamRemoveTagAttr(openTag, "background")
	}
	if cn.RefreshOnLoad {
		openTag = xlsxStreamSetTagAttr(openTag, "refreshOnLoad", "1")
	} else if cn.origSnap != nil && cn.origSnap.refreshOnLoad {
		openTag = xlsxStreamRemoveTagAttr(openTag, "refreshOnLoad")
	}
	if cn.SaveData {
		openTag = xlsxStreamSetTagAttr(openTag, "saveData", "1")
	} else if cn.origSnap != nil && cn.origSnap.saveData {
		openTag = xlsxStreamRemoveTagAttr(openTag, "saveData")
	}
	inner := ""
	closeTag := "</connection>"
	if !selfClose {
		inner = raw[oe:cs]
		closeTag = raw[cs:ce]
	}
	childChanged := cn.origSnap == nil || cn.ConnectionString != cn.origSnap.connectionString || cn.Command != cn.origSnap.command || cn.CommandType != cn.origSnap.commandType
	if childChanged {
		targetChild := cn.origChild
		if targetChild != "" && inner != "" {
			if cos, coe, _, _, _, _, cok := xlsxStreamFindXMLElement(inner, targetChild); cok {
				ctag := inner[cos:coe]
				if cn.origSnap == nil || cn.ConnectionString != cn.origSnap.connectionString {
					attrKey := "connection"
					if targetChild == "webPr" {
						attrKey = "url"
					} else if targetChild == "textPr" {
						attrKey = "sourceFile"
					}
					if cn.ConnectionString != "" {
						ctag = xlsxStreamSetTagAttr(ctag, attrKey, encodeXString(cn.ConnectionString))
					} else {
						ctag = xlsxStreamRemoveTagAttr(ctag, attrKey)
					}
				}
				if targetChild == "dbPr" || targetChild == "olapPr" {
					if cn.origSnap == nil || cn.Command != cn.origSnap.command {
						if cn.Command != "" {
							ctag = xlsxStreamSetTagAttr(ctag, "command", encodeXString(cn.Command))
						} else {
							ctag = xlsxStreamRemoveTagAttr(ctag, "command")
						}
					}
					if cn.origSnap == nil || cn.CommandType != cn.origSnap.commandType {
						if cn.CommandType > 0 {
							ctag = xlsxStreamSetTagAttr(ctag, "commandType", strconv.Itoa(cn.CommandType))
						} else {
							ctag = xlsxStreamRemoveTagAttr(ctag, "commandType")
						}
					}
				}
				inner = inner[:cos] + ctag + inner[coe:]
			}
		} else if targetChild == "" && (cn.ConnectionString != "" || cn.Command != "") {
			var dbBuf []byte
			dbBuf = append(dbBuf, `<dbPr connection="`...)
			dbBuf = xlsxAppendXStringXML(dbBuf, cn.ConnectionString)
			dbBuf = append(dbBuf, '"')
			if cn.Command != "" {
				dbBuf = append(dbBuf, ` command="`...)
				dbBuf = xlsxAppendXStringXML(dbBuf, cn.Command)
				dbBuf = append(dbBuf, '"')
			}
			if cn.CommandType > 0 {
				dbBuf = append(dbBuf, ` commandType="`...)
				dbBuf = strconv.AppendInt(dbBuf, int64(cn.CommandType), 10)
				dbBuf = append(dbBuf, '"')
			}
			dbBuf = append(dbBuf, `/>`...)
			inner = string(dbBuf) + inner
		}
	}
	if selfClose && inner == "" {
		return []byte(openTag)
	}
	if selfClose {
		openTag = strings.TrimSuffix(openTag, "/>") + ">"
	}
	return []byte(openTag + inner + closeTag)
}

// xlsxBuildConnectionsXMLWithRoot 生成xl/connections.xml并保真原根命名空间及非<dbPr>（PowerQuery/OLAP/Web/Text）扩展节点
// 入参: conns 外部数据连接切片, origRootOpenTag 原始<connections ...>开始标签（可为空）
// 返回: []byte connections.xml字节切片
func xlsxBuildConnectionsXMLWithRoot(conns []WorkbookConnection, origRootOpenTag string) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	hasOrigRaw := false
	for _, cn := range conns {
		if len(cn.origRawXML) > 0 {
			hasOrigRaw = true
			break
		}
	}
	if hasOrigRaw && strings.HasPrefix(strings.TrimSpace(origRootOpenTag), "<") {
		buf = append(buf, origRootOpenTag...)
	} else {
		buf = append(buf, `<connections xmlns="`+xlsxNSMain+`">`...)
	}
	for i, cn := range conns {
		id := cn.ID
		if id <= 0 {
			id = i + 1
		}
		if len(cn.origRawXML) > 0 {
			if xlsxConnMatchesSnap(cn) {
				buf = append(buf, cn.origRawXML...)
				continue
			}
			if patched := xlsxPatchConnectionRawXML(cn, id); len(patched) > 0 {
				buf = append(buf, patched...)
				continue
			}
		}
		name := cn.Name
		if name == "" {
			name = "Connection" + strconv.Itoa(id)
		}
		cType := cn.Type
		if cType <= 0 {
			cType = 1
		}
		buf = append(buf, `<connection id="`...)
		buf = strconv.AppendInt(buf, int64(id), 10)
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		buf = append(buf, '"')
		if cn.Description != "" {
			buf = append(buf, ` description="`...)
			buf = xlsxAppendXStringXML(buf, cn.Description)
			buf = append(buf, '"')
		}
		buf = append(buf, ` type="`...)
		buf = strconv.AppendInt(buf, int64(cType), 10)
		buf = append(buf, '"')
		if cn.Background {
			buf = append(buf, ` background="1"`...)
		}
		if cn.RefreshOnLoad {
			buf = append(buf, ` refreshOnLoad="1"`...)
		}
		if cn.SaveData {
			buf = append(buf, ` saveData="1"`...)
		}
		if cn.ConnectionString != "" || cn.Command != "" {
			buf = append(buf, `><dbPr connection="`...)
			buf = xlsxAppendXStringXML(buf, cn.ConnectionString)
			buf = append(buf, '"')
			if cn.Command != "" {
				buf = append(buf, ` command="`...)
				buf = xlsxAppendXStringXML(buf, cn.Command)
				buf = append(buf, '"')
			}
			if cn.CommandType > 0 {
				buf = append(buf, ` commandType="`...)
				buf = strconv.AppendInt(buf, int64(cn.CommandType), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, `/></connection>`...)
		} else {
			buf = append(buf, `/>`...)
		}
	}
	return append(buf, `</connections>`...)
}

// xlsxBuildQueryTableXML 生成xl/queryTables/queryTableN.xml工作表外部查询表部件
// 入参: qt 查询表定义, id 1基序号
// 返回: []byte queryTableN.xml字节切片
func xlsxBuildQueryTableXML(qt SheetQueryTable, id int) []byte {
	name := qt.Name
	if name == "" {
		name = "QueryTable" + strconv.Itoa(id)
	}
	connID := qt.ConnectionID
	if connID <= 0 {
		connID = 1
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<queryTable xmlns="`+xlsxNSMain+`" name="`...)
	buf = xlsxAppendXStringXML(buf, name)
	buf = append(buf, `" connectionId="`...)
	buf = strconv.AppendInt(buf, int64(connID), 10)
	buf = append(buf, '"')
	if qt.AutoFormatID > 0 {
		buf = append(buf, ` autoFormatId="`...)
		buf = strconv.AppendInt(buf, int64(qt.AutoFormatID), 10)
		buf = append(buf, '"')
	}
	if qt.ApplyNumberFormats {
		buf = append(buf, ` applyNumberFormats="1"`...)
	}
	if qt.ApplyBorderFormats {
		buf = append(buf, ` applyBorderFormats="1"`...)
	}
	if qt.ApplyFontFormats {
		buf = append(buf, ` applyFontFormats="1"`...)
	}
	if qt.ApplyPatternFormats {
		buf = append(buf, ` applyPatternFormats="1"`...)
	}
	if qt.ApplyAlignmentFormats {
		buf = append(buf, ` applyAlignmentFormats="1"`...)
	}
	if qt.ApplyWidthHeightFormats {
		buf = append(buf, ` applyWidthHeightFormats="1"`...)
	}
	if !qt.Headers {
		buf = append(buf, ` headers="0"`...)
	}
	return append(buf, `/>`...)
}

// xlsxBuildCalcChainXML 生成xl/calcChain.xml公式计算链部件
// 入参: entries 计算链条目切片
// 返回: []byte calcChain.xml字节切片
func xlsxBuildCalcChainXML(entries []WorkbookCalcChainEntry) []byte {
	if len(entries) == 0 {
		return nil
	}
	buf := make([]byte, 0, len(entries)*28+128)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<calcChain xmlns="`+xlsxNSMain+`">`...)
	written := 0
	lastSheetID := 0
	for _, e := range entries {
		ref := strings.TrimSpace(e.Ref)
		if ref == "" {
			continue
		}
		written++
		buf = append(buf, `<c r="`...)
		buf = appendXMLEscaped(buf, ref)
		buf = append(buf, '"')
		if e.SheetID > 0 && e.SheetID != lastSheetID {
			buf = append(buf, ` i="`...)
			buf = strconv.AppendInt(buf, int64(e.SheetID), 10)
			buf = append(buf, '"')
			lastSheetID = e.SheetID
		}
		if e.NewLevel {
			buf = append(buf, ` l="1"`...)
		}
		if e.Array {
			buf = append(buf, ` a="1"`...)
		}
		if e.ChildChain {
			buf = append(buf, ` s="1"`...)
		}
		if e.NewDep {
			buf = append(buf, ` t="1"`...)
		}
		buf = append(buf, `/>`...)
	}
	if written == 0 {
		return nil
	}
	return append(buf, `</calcChain>`...)
}

// xlsxAppendSheetProtectionXML 按ECMA-376第18.3.1.85节规范将SheetProtection序列化为标准<sheetProtection/>标签
// 入参: buf 目标字节缓冲, prot 工作表保护配置指针
// 返回: []byte 追加保护标签后的字节切片, error 保护口令哈希派生错误
func xlsxAppendSheetProtectionXML(buf []byte, prot *SheetProtection) ([]byte, error) {
	if prot == nil {
		return buf, nil
	}
	ph, err := xlsxResolveProtectionHash(prot.Password, prot.Hash)
	if err != nil {
		return nil, err
	}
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
	appendOneWhenOptDeny := func(attr string, allow *bool) {
		if allow != nil && !*allow {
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
	appendOneWhenOptDeny("selectLockedCells", prot.SelectLockedCells)
	appendZeroWhenAllow("sort", prot.Sort)
	appendZeroWhenAllow("autoFilter", prot.AutoFilter)
	appendZeroWhenAllow("pivotTables", prot.PivotTables)
	appendOneWhenOptDeny("selectUnlockedCells", prot.SelectUnlockedCells)
	return append(buf, `/>`...), nil
}

// xlsxAppendChartSheetProtectionXML 按ECMA-376第18.3.1.86节规范将SheetProtection序列化为图表工作表合法<sheetProtection/>标签
// 入参: buf 目标字节缓冲, prot 图表工作表保护配置指针
// 返回: []byte 追加图表保护标签后的字节切片, error 保护口令哈希派生错误
func xlsxAppendChartSheetProtectionXML(buf []byte, prot *SheetProtection) ([]byte, error) {
	if prot == nil {
		return buf, nil
	}
	ph, err := xlsxResolveProtectionHash(prot.Password, prot.Hash)
	if err != nil {
		return nil, err
	}
	buf = append(buf, `<sheetProtection`...)
	buf = xlsxAppendProtectionHashAttrs(buf, ph, "algorithmName", "hashValue", "saltValue", "spinCount", "password")
	if prot.Sheet {
		buf = append(buf, ` content="1"`...)
	}
	if prot.Objects {
		buf = append(buf, ` objects="1"`...)
	}
	return append(buf, `/>`...), nil
}

// xlsxRemapDXFID 将源styles.xml的dxfId重映射到当前重建样式构建器的有效dxf索引
// 入参: sb 目标样式构建器, srcDxfs 源工作簿原始dxf切片, has 是否声明了dxfId, origID 原dxfId
// 返回: int 重映射后的dxf索引, bool 是否有效可写出
func xlsxRemapDXFID(sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle, has bool, origID int) (int, bool) {
	if !has || origID < 0 {
		return 0, false
	}
	if sb != nil && len(srcDxfs) > 0 {
		if origID >= len(srcDxfs) {
			return 0, false
		}
		return sb.addDXF(srcDxfs[origID]), true
	}
	if sb != nil && origID < len(sb.dxfs) {
		return origID, true
	}
	if sb == nil {
		return origID, true
	}
	return 0, false
}

// xlsxFormulaHasCrossSheetRef 判断公式表达式是否在双引号字符串字面量之外包含跨工作表引用
// 入参: formula 公式或验证表达式文本
// 返回: bool 是否包含跨表引用
func xlsxFormulaHasCrossSheetRef(formula string) bool {
	s := strings.TrimSpace(formula)
	if s == "" || !strings.ContainsRune(s, '!') {
		return false
	}
	n := len(s)
	i := 0
	for i < n {
		c := s[i]
		if c == '"' {
			i++
			for i < n {
				if s[i] == '"' {
					i++
					if i < n && s[i] == '"' {
						i++
						continue
					}
					break
				}
				i++
			}
			continue
		}
		if c == '\'' {
			i++
			for i < n {
				if s[i] == '\'' {
					i++
					if i < n && s[i] == '\'' {
						i++
						continue
					}
					break
				}
				i++
			}
			if i < n && s[i] == '!' {
				return true
			}
			continue
		}
		if c == '[' {
			if endB, okB := xlsxScanBracketSpan(s, i); okB {
				if _, _, okP := xlsxScanUnquotedSheetPrefixAt(s, endB, true); okP {
					return true
				}
				i = endB
				continue
			}
		}
		if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c >= 0x80 {
			prevOK := i == 0
			if !prevOK {
				pc := s[i-1]
				prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.' || pc == '!' || pc == ']')
			}
			if prevOK {
				if _, _, okP := xlsxScanUnquotedSheetPrefixAt(s, i, false); okP {
					return true
				}
			}
		}
		i++
	}
	return false
}

// xlsxDataValidationIsCrossSheet 判断数据验证规则的公式是否包含跨工作表引用
// 入参: dv 数据验证规则
// 返回: bool 是否包含跨表引用
func xlsxDataValidationIsCrossSheet(dv DataValidation) bool {
	return xlsxFormulaHasCrossSheetRef(dv.Formula1) || xlsxFormulaHasCrossSheetRef(dv.Formula2)
}

// xlsxNormalizeDataValidations 规范化数据验证规则的RangeRef并返回有效规则切片
// 入参: dvs 原始数据验证规则切片
// 返回: []DataValidation 规范化后的有效验证规则切片
func xlsxNormalizeDataValidations(dvs []DataValidation) []DataValidation {
	var valid []DataValidation
	for _, dv := range dvs {
		sq := strings.TrimSpace(dv.RangeRef)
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
		dv.RangeRef = sq
		valid = append(valid, dv)
	}
	return valid
}

// xlsxAppendDataValidationsXML 将工作表非跨表数据验证规则切片序列化为标准<dataValidations>节点
// 入参: buf 目标字节缓冲, dvs 数据验证规则切片
// 返回: []byte 追加数据验证XML后的字节切片
func xlsxAppendDataValidationsXML(buf []byte, dvs []DataValidation) []byte {
	allValid := xlsxNormalizeDataValidations(dvs)
	var valid []DataValidation
	for _, dv := range allValid {
		if !xlsxDataValidationIsCrossSheet(dv) {
			valid = append(valid, dv)
		}
	}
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
		if strings.EqualFold(dv.Type, "list") && dv.HideDropdown {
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
		buf = appendXMLEscaped(buf, dv.RangeRef)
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

// xlsxAppendSortStateXML 将自动筛选或结构化表格的排序状态序列化为标准<sortState>节点并重映射dxfId
// 入参: buf 目标字节缓冲, ss 排序状态指针, sb 样式构建器, srcDxfs 源工作簿原始dxf切片
// 返回: []byte 追加排序状态XML后的字节切片
func xlsxAppendSortStateXML(buf []byte, ss *SheetSortState, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle) []byte {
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
		if mapped, ok := xlsxRemapDXFID(sb, srcDxfs, sc.HasDXFID, sc.DXFID); ok {
			buf = append(buf, ` dxfId="`...)
			buf = strconv.AppendInt(buf, int64(mapped), 10)
			buf = append(buf, '"')
		} else if sc.Color != nil && sb != nil {
			var dxf ConditionalFormatStyle
			cCopy := *sc.Color
			if strings.EqualFold(sc.SortBy, "fontColor") {
				dxf.FontColor = &cCopy
			} else {
				dxf.FillColor = &cCopy
			}
			dxfID := sb.addDXF(dxf)
			buf = append(buf, ` dxfId="`...)
			buf = strconv.AppendInt(buf, int64(dxfID), 10)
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

// xlsxAppendAutoFilterXML 将完整自动筛选模型（含列筛选条件、日期分组、自定义条件、Top10、动态/颜色/图标筛选与排序状态）序列化为<autoFilter>节点并重映射dxfId
// 入参: buf 目标字节缓冲, af 自动筛选定义指针, sb 样式构建器, srcDxfs 源工作簿原始dxf切片
// 返回: []byte 追加自动筛选XML后的字节切片
func xlsxAppendAutoFilterXML(buf []byte, af *SheetAutoFilter, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle) []byte {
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
				buf = xlsxAppendXStringXML(buf, cf.Value)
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
			tVal := t.Value
			if math.IsNaN(tVal) || math.IsInf(tVal, 0) {
				tVal = 10
			}
			buf = append(buf, ` val="`...)
			buf = append(buf, xlsxFormatFloatTrim(tVal, 4)...)
			buf = append(buf, '"')
			if t.FilterValue != 0 && !math.IsNaN(t.FilterValue) && !math.IsInf(t.FilterValue, 0) {
				buf = append(buf, ` filterVal="`...)
				buf = append(buf, xlsxFormatFloatTrim(t.FilterValue, 6)...)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		} else if fc.DynamicFilter != nil {
			df := fc.DynamicFilter
			buf = append(buf, `<dynamicFilter type="`...)
			buf = appendXMLEscaped(buf, df.Type)
			buf = append(buf, '"')
			if df.HasValue && !math.IsNaN(df.Value) && !math.IsInf(df.Value, 0) {
				buf = append(buf, ` val="`...)
				buf = append(buf, xlsxFormatFloatTrim(df.Value, 6)...)
				buf = append(buf, '"')
			}
			if df.HasMax && !math.IsNaN(df.MaxValue) && !math.IsInf(df.MaxValue, 0) {
				buf = append(buf, ` maxVal="`...)
				buf = append(buf, xlsxFormatFloatTrim(df.MaxValue, 6)...)
				buf = append(buf, '"')
			}
			if df.ValueISO != "" {
				buf = append(buf, ` valIso="`...)
				buf = appendXMLEscaped(buf, df.ValueISO)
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
			buf = append(buf, `<colorFilter`...)
			if mapped, ok := xlsxRemapDXFID(sb, srcDxfs, cf.HasDXFID || cf.DXFID > 0, cf.DXFID); ok {
				buf = append(buf, ` dxfId="`...)
				buf = strconv.AppendInt(buf, int64(mapped), 10)
				buf = append(buf, '"')
			} else if cf.Color != nil && sb != nil {
				var dxf ConditionalFormatStyle
				cCopy := *cf.Color
				if cf.CellColor {
					dxf.FillColor = &cCopy
				} else {
					dxf.FontColor = &cCopy
				}
				dxfID := sb.addDXF(dxf)
				buf = append(buf, ` dxfId="`...)
				buf = strconv.AppendInt(buf, int64(dxfID), 10)
				buf = append(buf, '"')
			}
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
	buf = xlsxAppendSortStateXML(buf, af.SortState, sb, srcDxfs)
	return append(buf, `</autoFilter>`...)
}

// xlsxAppendSheetExtLstXMLFull 统一合并写出工作表完整<extLst>（含x14增强条件格式、迷你图、跨表数据验证、切片器列表与日程表引用）
// 入参: buf 目标字节缓冲, groups 迷你图分组切片, dvs 数据验证规则切片, x14Bars 增强与扩展条件格式条目切片, slicerRIDs 切片器关系ID切片, timelineRIDs 日程表关系ID切片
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
				ruleID = "{A7E1B2C3-4D5E-4F60-8123-" + xlsxFormatHex12(idx+1) + "}"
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
				if rl.DataBarBorder != nil {
					if *rl.DataBarBorder {
						buf = append(buf, ` border="1"`...)
					} else {
						buf = append(buf, ` border="0"`...)
					}
				} else if rl.DataBarBorderColor != nil {
					buf = append(buf, ` border="1"`...)
				}
				if rl.DataBarNegativeColorSameAsPositive != nil {
					if *rl.DataBarNegativeColorSameAsPositive {
						buf = append(buf, ` negativeBarColorSameAsPositive="1"`...)
					} else {
						buf = append(buf, ` negativeBarColorSameAsPositive="0"`...)
					}
				} else if rl.DataBarNegativeColor != nil {
					buf = append(buf, ` negativeBarColorSameAsPositive="0"`...)
				}
				if rl.DataBarNegativeBorderSameAsPositive != nil {
					if *rl.DataBarNegativeBorderSameAsPositive {
						buf = append(buf, ` negativeBarBorderColorSameAsPositive="1"`...)
					} else {
						buf = append(buf, ` negativeBarBorderColorSameAsPositive="0"`...)
					}
				} else if rl.DataBarNegativeBorderColor != nil {
					buf = append(buf, ` negativeBarBorderColorSameAsPositive="0"`...)
				}
				if rl.DataBarShowValue != nil && !*rl.DataBarShowValue {
					buf = append(buf, ` showValue="0"`...)
				}
				if rl.DataBarAxisPosition != "" {
					buf = append(buf, ` axisPosition="`...)
					buf = appendXMLEscaped(buf, rl.DataBarAxisPosition)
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
					buf = xlsxAppendColorARGBHex(buf, rl.Colors[0])
					buf = append(buf, `"/>`...)
				}
				if rl.DataBarBorderColor != nil {
					buf = append(buf, `<x14:borderColor rgb="`...)
					buf = xlsxAppendColorARGBHex(buf, *rl.DataBarBorderColor)
					buf = append(buf, `"/>`...)
				}
				if rl.DataBarNegativeColor != nil {
					buf = append(buf, `<x14:negativeFillColor rgb="`...)
					buf = xlsxAppendColorARGBHex(buf, *rl.DataBarNegativeColor)
					buf = append(buf, `"/>`...)
				}
				if rl.DataBarNegativeBorderColor != nil {
					buf = append(buf, `<x14:negativeBorderColor rgb="`...)
					buf = xlsxAppendColorARGBHex(buf, *rl.DataBarNegativeBorderColor)
					buf = append(buf, `"/>`...)
				}
				if rl.DataBarAxisColor != nil {
					buf = append(buf, `<x14:axisColor rgb="`...)
					buf = xlsxAppendColorARGBHex(buf, *rl.DataBarAxisColor)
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
					buf = xlsxAppendColorARGBHex(buf, c)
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
				buf = xlsxAppendDXFBodyXML(buf, "x14:dxf", *rl.Style)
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
			buf = xlsxAppendColorARGBHex(buf, *c)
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
			if isFiniteFloat(g.LineWeight) && g.LineWeight > 0 {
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
			if g.ManualMin != nil && isFiniteFloat(*g.ManualMin) {
				buf = append(buf, ` manualMin="`...)
				buf = append(buf, xlsxFormatFloatTrim(*g.ManualMin, 6)...)
				buf = append(buf, '"')
			}
			if g.ManualMax != nil && isFiniteFloat(*g.ManualMax) {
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
			if strings.EqualFold(dv.Type, "list") && dv.HideDropdown {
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
			buf = appendXMLEscaped(buf, dv.RangeRef)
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
// 返回: []byte 完整workbook.xml字节切片, error 保护口令哈希派生错误
func xlsxBuildWorkbookXML(sheets []*Sheet, names []string, definedNames []DefinedName, date1904 bool, activeSheet int, prot *WorkbookProtection, sharing *WorkbookFileSharing, metas ...xlsxWorkbookWriteMeta) ([]byte, error) {
	var meta xlsxWorkbookWriteMeta
	if len(metas) > 0 {
		meta = metas[0]
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<workbook xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`">`...)
	if sharing != nil {
		ph, err := xlsxResolveProtectionHash(sharing.Password, sharing.Hash)
		if err != nil {
			return nil, err
		}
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
		ph, err := xlsxResolveProtectionHash(prot.Password, prot.Hash)
		if err != nil {
			return nil, err
		}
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
		sid := i + 1
		if i < len(meta.sheetIDs) && meta.sheetIDs[i] > 0 {
			sid = meta.sheetIDs[i]
		}
		buf = append(buf, `<sheet name="`...)
		buf = xlsxAppendXStringXML(buf, names[i])
		buf = append(buf, `" sheetId="`...)
		buf = strconv.AppendInt(buf, int64(sid), 10)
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
		if dn.HasLocalSheetID && dn.LocalSheetID >= 0 && dn.LocalSheetID < len(sheets) {
			dnBuf = append(dnBuf, ` localSheetId="`...)
			dnBuf = strconv.AppendInt(dnBuf, int64(dn.LocalSheetID), 10)
			dnBuf = append(dnBuf, '"')
		}
		if dn.Comment != "" {
			dnBuf = append(dnBuf, ` comment="`...)
			dnBuf = xlsxAppendXStringXML(dnBuf, dn.Comment)
			dnBuf = append(dnBuf, '"')
		}
		if dn.Function {
			dnBuf = append(dnBuf, ` function="1"`...)
		}
		if dn.FunctionGroupID > 0 {
			dnBuf = append(dnBuf, ` functionGroupId="`...)
			dnBuf = strconv.AppendInt(dnBuf, int64(dn.FunctionGroupID), 10)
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
		if cp.IterateDelta > 0 && isFiniteFloat(cp.IterateDelta) {
			buf = append(buf, ` iterateDelta="`...)
			buf = append(buf, strconv.FormatFloat(cp.IterateDelta, 'g', 10, 64)...)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	}
	if len(meta.customViews) > 0 {
		buf = append(buf, `<customWorkbookViews>`...)
		for i, cv := range meta.customViews {
			name := cv.Name
			if name == "" {
				name = "View" + strconv.Itoa(i+1)
			}
			guid := cv.GUID
			if guid == "" {
				guid = "{20000000-0000-0000-0000-" + xlsxFormatPad12(i+1) + "}"
			}
			buf = append(buf, `<customWorkbookView name="`...)
			buf = xlsxAppendXStringXML(buf, name)
			buf = append(buf, `" guid="`...)
			buf = appendXMLEscaped(buf, guid)
			buf = append(buf, '"')
			if cv.AutoUpdate {
				buf = append(buf, ` autoUpdate="1"`...)
			}
			if cv.MergeInterval > 0 {
				buf = append(buf, ` mergeInterval="`...)
				buf = strconv.AppendInt(buf, int64(cv.MergeInterval), 10)
				buf = append(buf, '"')
			}
			if cv.ChangesSavedWin {
				buf = append(buf, ` changesSavedWin="1"`...)
			}
			if cv.OnlySync {
				buf = append(buf, ` onlySync="1"`...)
			}
			if cv.PersonalView {
				buf = append(buf, ` personalView="1"`...)
			}
			if cv.IncludePrintSettings != nil && !*cv.IncludePrintSettings {
				buf = append(buf, ` includePrintSettings="0"`...)
			}
			if cv.IncludeHiddenRowCol != nil && !*cv.IncludeHiddenRowCol {
				buf = append(buf, ` includeHiddenRowCol="0"`...)
			}
			if cv.Maximized {
				buf = append(buf, ` maximized="1"`...)
			}
			if cv.Minimized {
				buf = append(buf, ` minimized="1"`...)
			}
			if cv.ShowHorizontalScroll != nil && !*cv.ShowHorizontalScroll {
				buf = append(buf, ` showHorizontalScroll="0"`...)
			}
			if cv.ShowVerticalScroll != nil && !*cv.ShowVerticalScroll {
				buf = append(buf, ` showVerticalScroll="0"`...)
			}
			if cv.ShowSheetTabs != nil && !*cv.ShowSheetTabs {
				buf = append(buf, ` showSheetTabs="0"`...)
			}
			if cv.XWindow != 0 {
				buf = append(buf, ` xWindow="`...)
				buf = strconv.AppendInt(buf, int64(cv.XWindow), 10)
				buf = append(buf, '"')
			}
			if cv.YWindow != 0 {
				buf = append(buf, ` yWindow="`...)
				buf = strconv.AppendInt(buf, int64(cv.YWindow), 10)
				buf = append(buf, '"')
			}
			if cv.WindowWidth > 0 {
				buf = append(buf, ` windowWidth="`...)
				buf = strconv.AppendInt(buf, int64(cv.WindowWidth), 10)
				buf = append(buf, '"')
			}
			if cv.WindowHeight > 0 {
				buf = append(buf, ` windowHeight="`...)
				buf = strconv.AppendInt(buf, int64(cv.WindowHeight), 10)
				buf = append(buf, '"')
			}
			if cv.TabRatio > 0 && cv.TabRatio != 600 {
				buf = append(buf, ` tabRatio="`...)
				buf = strconv.AppendInt(buf, int64(cv.TabRatio), 10)
				buf = append(buf, '"')
			}
			if cv.ActiveSheetID > 0 {
				buf = append(buf, ` activeSheetId="`...)
				buf = strconv.AppendInt(buf, int64(cv.ActiveSheetID), 10)
				buf = append(buf, '"')
			}
			if cv.ShowFormulaBar != nil && !*cv.ShowFormulaBar {
				buf = append(buf, ` showFormulaBar="0"`...)
			}
			if cv.ShowStatusBar != nil && !*cv.ShowStatusBar {
				buf = append(buf, ` showStatusbar="0"`...)
			}
			if cv.ShowComments != "" && !strings.EqualFold(cv.ShowComments, "commIndicator") {
				buf = append(buf, ` showComments="`...)
				buf = appendXMLEscaped(buf, cv.ShowComments)
				buf = append(buf, '"')
			}
			if cv.ShowObjects != "" && !strings.EqualFold(cv.ShowObjects, "all") {
				buf = append(buf, ` showObjects="`...)
				buf = appendXMLEscaped(buf, cv.ShowObjects)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</customWorkbookViews>`...)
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
	return buf, nil
}

// xlsxBuildTableXML 生成符合ECMA-376第18.5.1.2节规范的xl/tables/tableN.xml结构化表格定义（含表内AutoFilter、完整列定义、DXFID重映射与SortState）
// 入参: tbl 结构化表格定义, id 结构化表格1基编号, sb 样式构建器(用于将列DXFID重映射到新styles.xml), srcDxfs 源工作簿原始dxf切片
// 返回: []byte 结构化表格XML字节切片
func xlsxBuildTableXML(tbl SheetTable, id int, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle) []byte {
	remapDxf := func(has bool, origID int) (int, bool) {
		if !has || origID < 0 {
			return 0, false
		}
		if sb != nil && len(srcDxfs) > 0 {
			if origID >= len(srcDxfs) {
				return 0, false
			}
			return sb.addDXF(srcDxfs[origID]), true
		}
		if sb != nil && origID < len(sb.dxfs) {
			return origID, true
		}
		return 0, false
	}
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
	if tbl.tableType != "" && !strings.EqualFold(tbl.tableType, "worksheet") {
		buf = append(buf, ` tableType="`...)
		buf = appendXMLEscaped(buf, tbl.tableType)
		buf = append(buf, '"')
	}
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
		buf = xlsxAppendAutoFilterXML(buf, tbl.AutoFilter, sb, srcDxfs)
	}
	if tbl.SortState != nil {
		buf = xlsxAppendSortStateXML(buf, tbl.SortState, sb, srcDxfs)
	}
	buf = append(buf, `<tableColumns count="`...)
	buf = strconv.AppendInt(buf, int64(nCols), 10)
	buf = append(buf, `">`...)
	for ci := 0; ci < nCols; ci++ {
		var colDef SheetTableColumn
		if ci < len(tbl.Columns) {
			colDef = tbl.Columns[ci]
		}
		colID := colDef.ID
		if colID <= 0 {
			colID = ci + 1
		}
		cname := colDef.Name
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
		if mapped, ok := remapDxf(colDef.HasHeaderRowDXFID, colDef.HeaderRowDXFID); ok {
			buf = append(buf, ` headerRowDxfId="`...)
			buf = strconv.AppendInt(buf, int64(mapped), 10)
			buf = append(buf, '"')
		}
		if mapped, ok := remapDxf(colDef.HasDataDXFID, colDef.DataDXFID); ok {
			buf = append(buf, ` dataDxfId="`...)
			buf = strconv.AppendInt(buf, int64(mapped), 10)
			buf = append(buf, '"')
		}
		if mapped, ok := remapDxf(colDef.HasTotalsRowDXFID, colDef.TotalsRowDXFID); ok {
			buf = append(buf, ` totalsRowDxfId="`...)
			buf = strconv.AppendInt(buf, int64(mapped), 10)
			buf = append(buf, '"')
		}
		if colDef.queryTableFieldID > 0 {
			buf = append(buf, ` queryTableFieldId="`...)
			buf = strconv.AppendInt(buf, int64(colDef.queryTableFieldID), 10)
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

// xlsxDedupLegacyComments 按零基行列坐标对传统批注去重，同格重复批注保留最后一条
// 入参: comments 传统批注切片
// 返回: []SheetComment 同格去重后的批注切片
func xlsxDedupLegacyComments(comments []SheetComment) []SheetComment {
	if len(comments) <= 1 {
		return comments
	}
	posByCell := make(map[xlsxMergeKey]int, len(comments))
	out := make([]SheetComment, 0, len(comments))
	for _, cm := range comments {
		k := xlsxMergeKey{row: max(0, cm.Row), col: max(0, cm.Col)}
		if idx, exists := posByCell[k]; exists {
			out[idx] = cm
		} else {
			posByCell[k] = len(out)
			out = append(out, cm)
		}
	}
	return out
}

// xlsxBuildCommentsXML 生成符合ECMA-376第18.7节规范的xl/commentsN.xml批注部件
// 入参: comments 工作表传统批注切片
// 返回: []byte 批注部件XML字节切片
func xlsxBuildCommentsXML(comments []SheetComment) []byte {
	comments = xlsxDedupLegacyComments(comments)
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
	if len(formula) < 4 || (strings.IndexByte(formula, 'L') < 0 && strings.IndexByte(formula, 'l') < 0) || !xlsxFormulaHasLetOrLambda(formula) {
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
				fnLen := j - i
				prefix := ""
				if fnLen <= 48 {
					var upBuf [48]byte
					for k := 0; k < fnLen; k++ {
						c := formula[i+k]
						if c >= 'a' && c <= 'z' {
							c -= 'a' - 'A'
						}
						upBuf[k] = c
					}
					if xlsxXlwsFunctions[string(upBuf[:fnLen])] {
						prefix = "_xlfn._xlws."
					} else if xlsxXlfnFunctions[string(upBuf[:fnLen])] {
						prefix = "_xlfn."
					}
				} else {
					up := strings.ToUpper(formula[i:j])
					if xlsxXlwsFunctions[up] {
						prefix = "_xlfn._xlws."
					} else if xlsxXlfnFunctions[up] {
						prefix = "_xlfn."
					}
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

// xlsxRewriteSpillOperatorForWrite 将Excel365溢出引用运算符(A1#/Sheet1!A1#/'S 1'!$A$1#/INDIRECT("A1")#)规范转写为_xlfn.ANCHORARRAY(...)
// 入参: formula 原始公式表达式
// 返回: string 转写后的公式表达式
func xlsxRewriteSpillOperatorForWrite(formula string) string {
	if formula == "" || strings.IndexByte(formula, '#') < 0 {
		return formula
	}
	isIdentByte := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '$' || c == '_' || c == '.' || c == '\\' || c >= 0x80
	}
	isSheetNameByte := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' || c == '\\' || c >= 0x80
	}
	findOperandStart := func(buf []byte) int {
		end := len(buf)
		if end == 0 {
			return -1
		}
		scanBracketBack := func(pos int) int {
			depth := 0
			for pos >= 0 {
				c := buf[pos]
				if c == ']' || c == '[' {
					bs := 0
					for k := pos - 1; k >= 0 && buf[k] == '\''; k-- {
						bs++
					}
					if bs%2 == 1 {
						pos--
						continue
					}
					if c == ']' {
						depth++
					} else {
						depth--
						if depth == 0 {
							return pos
						}
					}
				}
				pos--
			}
			return -1
		}
		scanSheetPrefixBack := func(pos int) int {
			if pos <= 0 || buf[pos-1] != '!' {
				return pos
			}
			pos--
			if pos > 0 && buf[pos-1] == '\'' {
				pos--
				for pos > 0 {
					pos--
					if buf[pos] == '\'' {
						if pos > 0 && buf[pos-1] == '\'' {
							pos--
							continue
						}
						break
					}
				}
			} else {
				for pos > 0 && isSheetNameByte(buf[pos-1]) {
					pos--
				}
				if pos > 0 && buf[pos-1] == ']' {
					if openPos := scanBracketBack(pos - 1); openPos >= 0 {
						pos = openPos
					}
				}
			}
			return pos
		}
		prev := buf[end-1]
		if prev == ')' {
			pos := end
			for pos > 0 && buf[pos-1] == ')' {
				depth := 0
				inStr := false
				p := pos - 1
				for p >= 0 {
					c := buf[p]
					if c == '"' {
						inStr = !inStr
						p--
						continue
					}
					if !inStr {
						if c == ']' {
							if openPos := scanBracketBack(p); openPos >= 0 {
								p = openPos - 1
								continue
							}
						} else if c == '\'' {
							p--
							for p >= 0 {
								if buf[p] == '\'' {
									if p > 0 && buf[p-1] == '\'' {
										p -= 2
										continue
									}
									break
								}
								p--
							}
							p--
							continue
						} else if c == ')' {
							depth++
						} else if c == '(' {
							depth--
							if depth == 0 {
								break
							}
						}
					}
					p--
				}
				if p < 0 || depth != 0 {
					return -1
				}
				pos = p
				for pos > 0 && isIdentByte(buf[pos-1]) {
					pos--
				}
				pos = scanSheetPrefixBack(pos)
			}
			return pos
		}
		if !isIdentByte(prev) && prev != ']' {
			return -1
		}
		pos := end
		for pos > 0 {
			if isIdentByte(buf[pos-1]) {
				pos--
				continue
			}
			if buf[pos-1] == ']' {
				openPos := scanBracketBack(pos - 1)
				if openPos < 0 {
					return -1
				}
				pos = openPos
				continue
			}
			break
		}
		pos = scanSheetPrefixBack(pos)
		if pos >= end {
			return -1
		}
		return pos
	}
	res := make([]byte, 0, len(formula)+32)
	changed := false
	for i := 0; i < len(formula); {
		ch := formula[i]
		if ch == '"' {
			start := i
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
			res = append(res, formula[start:i]...)
			continue
		}
		if ch == '\'' {
			start := i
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
			res = append(res, formula[start:i]...)
			continue
		}
		if ch == '[' {
			start := i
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
			res = append(res, formula[start:i]...)
			continue
		}
		if ch == '#' {
			if opStart := findOperandStart(res); opStart >= 0 {
				operand := string(res[opStart:])
				res = res[:opStart]
				res = append(res, "_xlfn.ANCHORARRAY("...)
				res = append(res, operand...)
				res = append(res, ')')
				changed = true
				i++
				continue
			}
		}
		res = append(res, ch)
		i++
	}
	if !changed {
		return formula
	}
	return string(res)
}

// xlsxRewriteImplicitIntersectionForWrite 将公式中显式隐式交集运算符@按OOXML规范转写为_xlfn.SINGLE(...)（保留字符串、表名与结构化引用[@Col]中的@）
// 入参: formula 原始公式表达式
// 返回: string 转写后的公式表达式
func xlsxRewriteImplicitIntersectionForWrite(formula string) string {
	if formula == "" || strings.IndexByte(formula, '@') < 0 {
		return formula
	}
	isIdent := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '$' || c == '_' || c == '.' || c == '\\' || c >= 0x80
	}
	isOpBefore := func(b byte) bool {
		switch b {
		case '+', '-', '*', '/', '^', '&', '=', '<', '>', '(', ',', ':', ';', '{', ' ':
			return true
		}
		return false
	}
	scanOperandEnd := func(s string, start int) int {
		i := start
		for i < len(s) && s[i] == ' ' {
			i++
		}
		if i >= len(s) {
			return -1
		}
		if s[i] == '(' {
			depth := 1
			for i++; i < len(s) && depth > 0; i++ {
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
				case '(':
					depth++
				case ')':
					depth--
				}
			}
			if depth != 0 {
				return -1
			}
			return i
		}
		if s[i] == '\'' {
			for i++; i < len(s); i++ {
				if s[i] == '\'' {
					if i+1 < len(s) && s[i+1] == '\'' {
						i++
						continue
					}
					i++
					break
				}
			}
			if i < len(s) && s[i] == '!' {
				i++
			}
		}
		for i < len(s) {
			c := s[i]
			if isIdent(c) || c == '!' {
				i++
				continue
			}
			if c == '[' {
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
					}
				}
				continue
			}
			if c == '(' {
				depth := 1
				for i++; i < len(s) && depth > 0; i++ {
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
					case '(':
						depth++
					case ')':
						depth--
					}
				}
				if depth != 0 {
					return -1
				}
				continue
			}
			if c == ':' && i+1 < len(s) && (isIdent(s[i+1]) || s[i+1] == '\'') {
				i++
				if s[i] == '\'' {
					for i++; i < len(s); i++ {
						if s[i] == '\'' {
							if i+1 < len(s) && s[i+1] == '\'' {
								i++
								continue
							}
							i++
							break
						}
					}
					if i < len(s) && s[i] == '!' {
						i++
					}
				}
				continue
			}
			if c == '#' {
				i++
				continue
			}
			break
		}
		if i <= start {
			return -1
		}
		return i
	}
	var out strings.Builder
	changed := false
	for i := 0; i < len(formula); {
		ch := formula[i]
		if ch == '"' {
			start := i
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
			out.WriteString(formula[start:i])
			continue
		}
		if ch == '\'' {
			start := i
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
			out.WriteString(formula[start:i])
			continue
		}
		if ch == '[' {
			start := i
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
			out.WriteString(formula[start:i])
			continue
		}
		if ch == '@' {
			prevOK := i == 0 || isOpBefore(formula[i-1])
			if prevOK {
				if endPos := scanOperandEnd(formula, i+1); endPos > i+1 {
					operand := strings.TrimSpace(formula[i+1 : endPos])
					if operand != "" {
						inner := xlsxRewriteImplicitIntersectionForWrite(operand)
						out.WriteString("_xlfn.SINGLE(")
						out.WriteString(inner)
						out.WriteByte(')')
						changed = true
						i = endPos
						continue
					}
				}
			}
		}
		out.WriteByte(ch)
		i++
	}
	if !changed {
		return formula
	}
	return out.String()
}

// xlsxFormulaHasDynamicArrayFunc 静态扫描公式表达式是否调用现代动态数组函数或使用溢出运算符#
// 入参: formula 公式表达式（允许带前导等号）
// 返回: bool 是否为动态数组公式
func xlsxFormulaHasDynamicArrayFunc(formula string) bool {
	s := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(formula), "="))
	if s == "" {
		return false
	}
	for i := 0; i < len(s); {
		ch := s[i]
		if ch == '"' {
			for i++; i < len(s); i++ {
				if s[i] == '"' {
					if i+1 < len(s) && s[i+1] == '"' {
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
			for i++; i < len(s); i++ {
				if s[i] == '\'' {
					if i+1 < len(s) && s[i+1] == '\'' {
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
			for i++; i < len(s) && bDepth > 0; i++ {
				if s[i] == '\'' && i+1 < len(s) {
					i++
					continue
				}
				if s[i] == '[' {
					bDepth++
				} else if s[i] == ']' {
					bDepth--
				}
			}
			continue
		}
		if ch == '#' && i > 0 {
			prev := s[i-1]
			if (prev >= '0' && prev <= '9') || prev == ')' {
				return true
			}
		}
		if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch == '_' {
			j := i + 1
			for j < len(s) {
				c := s[j]
				if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' {
					j++
					continue
				}
				break
			}
			if j < len(s) && s[j] == '(' {
				up := strings.ToUpper(s[i:j])
				up = strings.TrimPrefix(up, "_XLFN._XLWS.")
				up = strings.TrimPrefix(up, "_XLFN.")
				if xlsxDynamicArrayFunctions[up] {
					return true
				}
			}
			i = j
			continue
		}
		i++
	}
	return false
}

// xlsxFormulaHasPythonCall 静态检测公式表达式是否调用Excel 365 Python函数PY(...)
// 入参: formula 公式表达式
// 返回: bool 是否调用PY函数
func xlsxFormulaHasPythonCall(formula string) bool {
	if len(formula) < 3 || strings.IndexByte(formula, '(') < 0 || (strings.IndexByte(formula, 'P') < 0 && strings.IndexByte(formula, 'p') < 0) {
		return false
	}
	s := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(formula), "="))
	if s == "" || strings.IndexByte(s, '(') < 0 {
		return false
	}
	for i := 0; i < len(s); {
		ch := s[i]
		if ch == '"' {
			for i++; i < len(s); i++ {
				if s[i] == '"' {
					if i+1 < len(s) && s[i+1] == '"' {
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
			for i++; i < len(s); i++ {
				if s[i] == '\'' {
					if i+1 < len(s) && s[i+1] == '\'' {
						i++
						continue
					}
					i++
					break
				}
			}
			continue
		}
		if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch == '_' {
			j := i + 1
			for j < len(s) {
				c := s[j]
				if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' {
					j++
					continue
				}
				break
			}
			if j < len(s) && s[j] == '(' {
				up := strings.ToUpper(s[i:j])
				up = strings.TrimPrefix(up, "_XLFN._XLWS.")
				up = strings.TrimPrefix(up, "_XLFN.")
				if up == "PY" {
					return true
				}
			}
			i = j
			continue
		}
		i++
	}
	return false
}

// xlsxSanitizeTextRotation 校验单元格文本旋转角度是否在ECMA-376合法范围(0..180或255竖排)内，非法值归零
// 入参: rot 原始旋转角度值
// 返回: int 校验后的合法旋转角度
func xlsxSanitizeTextRotation(rot int) int {
	if (rot >= 0 && rot <= 180) || rot == 255 {
		return rot
	}
	return 0
}

// xlsxNormalizeExcelFormulaForWrite 为Excel未来与动态数组函数、隐式交集@、溢出运算符#及LET/LAMBDA形参自动补齐规范前缀避免打开报错或#NAME
// 入参: formula 原始公式表达式
// 返回: string 规范化后的公式表达式
func xlsxNormalizeExcelFormulaForWrite(formula string) string {
	if formula == "" {
		return formula
	}
	if strings.IndexByte(formula, '@') >= 0 {
		formula = xlsxRewriteImplicitIntersectionForWrite(formula)
	}
	if strings.IndexByte(formula, '#') >= 0 {
		formula = xlsxRewriteSpillOperatorForWrite(formula)
	}
	if strings.IndexByte(formula, '(') < 0 {
		return formula
	}
	return xlsxPrefixFutureFunctions(xlsxPrefixLetLambdaParams(formula))
}

// xlsxEnsureSharedFormulaMasters 按需扫描工作表所有共享公式主格并填充索引映射
// 入参: s 工作表对象, rowKeys 已排序行号切片, sharedMasters 共享公式主格映射指针, sharedScanned 已扫描标志指针
func xlsxEnsureSharedFormulaMasters(s *Sheet, rowKeys []int, sharedMasters *map[int]xlsxSharedFormulaMaster, sharedScanned *bool) {
	if *sharedScanned {
		return
	}
	*sharedScanned = true
	var sColKeys []int
	for _, r := range rowKeys {
		cols := s.Rows[r]
		if len(cols) == 0 {
			continue
		}
		hasSharedInRow := false
		for _, cell := range cols {
			if cell.formulaSharedIndex() >= 0 && cell.formulaRef() != "" && cell.formula() != "" && strings.EqualFold(cell.formulaType(), "shared") {
				hasSharedInRow = true
				break
			}
		}
		if !hasSharedInRow {
			continue
		}
		sColKeys = sColKeys[:0]
		for c := range cols {
			if c >= 0 {
				sColKeys = append(sColKeys, c)
			}
		}
		sort.Ints(sColKeys)
		for _, c := range sColKeys {
			cell := cols[c]
			if strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 && cell.formulaRef() != "" && cell.formula() != "" {
				if *sharedMasters == nil {
					*sharedMasters = make(map[int]xlsxSharedFormulaMaster)
				}
				if _, exists := (*sharedMasters)[cell.formulaSharedIndex()]; !exists {
					(*sharedMasters)[cell.formulaSharedIndex()] = xlsxSharedFormulaMaster{row: r, col: c, formula: cell.formula()}
				}
			}
		}
	}
}

// xlsxAppendCellFormulaXML 将单个单元格的公式元素序列化并追加至工作表XML缓冲
// 入参: buf 目标字节缓冲, cell 单元格数据, r 行号, c 列号, sharedMasters 共享公式主格映射指针, sharedScanned 已扫描标志指针, s 工作表对象, rowKeys 已排序行号切片
// 返回: []byte 追加公式XML后的字节切片
func xlsxAppendCellFormulaXML(buf []byte, cell Cell, r, c int, sharedMasters *map[int]xlsxSharedFormulaMaster, sharedScanned *bool, s *Sheet, rowKeys []int) []byte {
	fType := cell.formulaType()
	fRef := cell.formulaRef()
	if cell.DynamicArray {
		fType = "array"
		if fRef == "" {
			fRef = cell.spillRef()
		}
		if fRef == "" {
			fRef = xlsxFormatCellRef(r, c)
		}
	}
	if strings.EqualFold(fType, "shared") && cell.formulaSharedIndex() >= 0 {
		xlsxEnsureSharedFormulaMasters(s, rowKeys, sharedMasters, sharedScanned)
		master, hasMaster := (*sharedMasters)[cell.formulaSharedIndex()]
		if hasMaster && master.row == r && master.col == c {
			buf = append(buf, `<f t="shared" ref="`...)
			buf = appendXMLEscaped(buf, fRef)
			buf = append(buf, `" si="`...)
			buf = strconv.AppendInt(buf, int64(cell.formulaSharedIndex()), 10)
			buf = append(buf, `">`...)
			buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.formula()))
			return append(buf, `</f>`...)
		}
		if hasMaster && fRef == "" && (cell.formula() == "" || xlsxShiftFormula(master.formula, r-master.row, c-master.col) == cell.formula()) {
			buf = append(buf, `<f t="shared" si="`...)
			buf = strconv.AppendInt(buf, int64(cell.formulaSharedIndex()), 10)
			return append(buf, `"/>`...)
		}
		if cell.formula() == "" {
			return buf
		}
		buf = append(buf, `<f>`...)
		buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.formula()))
		return append(buf, `</f>`...)
	}
	if strings.EqualFold(fType, "dataTable") {
		buf = append(buf, `<f t="dataTable"`...)
		if cell.dataTable2D() {
			buf = append(buf, ` dt2D="1"`...)
		}
		if cell.dataTableRow() {
			buf = append(buf, ` dtr="1"`...)
		}
		if cell.dataTableDel1() {
			buf = append(buf, ` del1="1"`...)
		}
		if cell.dataTableDel2() {
			buf = append(buf, ` del2="1"`...)
		}
		if cell.dataTableR1() != "" {
			buf = append(buf, ` r1="`...)
			buf = appendXMLEscaped(buf, cell.dataTableR1())
			buf = append(buf, '"')
		}
		if cell.dataTableR2() != "" {
			buf = append(buf, ` r2="`...)
			buf = appendXMLEscaped(buf, cell.dataTableR2())
			buf = append(buf, '"')
		}
		if fRef != "" {
			buf = append(buf, ` ref="`...)
			buf = appendXMLEscaped(buf, fRef)
			buf = append(buf, '"')
		}
		if cell.formula() != "" {
			buf = append(buf, '>')
			buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.formula()))
			return append(buf, `</f>`...)
		}
		return append(buf, `/>`...)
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
	buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(cell.formula()))
	return append(buf, `</f>`...)
}

// xlsxApplySheetXMLPatches 将并发分表主体XML中的局部样式与共享字符串索引一次性回填为工作簿全局索引
// 入参: src 原始分表主体XML字节, patches 索引回填记录切片, sbMap 样式索引映射表, ssMap 共享字符串索引映射表
// 返回: []byte 回填全局索引后的主体XML字节切片
func xlsxApplySheetXMLPatches(src []byte, patches []xlsxXMLIdxPatch, sbMap, ssMap []int) []byte {
	if len(patches) == 0 {
		return src
	}
	same := true
	for _, p := range patches {
		gIdx := p.localIdx
		if p.kind == 1 && p.localIdx < len(sbMap) {
			gIdx = sbMap[p.localIdx]
		} else if p.kind == 2 && p.localIdx < len(ssMap) {
			gIdx = ssMap[p.localIdx]
		}
		if gIdx != p.localIdx {
			same = false
			break
		}
	}
	if same {
		return src
	}
	out := make([]byte, 0, len(src)+len(patches)*2)
	prev := 0
	for _, p := range patches {
		out = append(out, src[prev:p.start]...)
		gIdx := p.localIdx
		if p.kind == 1 && p.localIdx < len(sbMap) {
			gIdx = sbMap[p.localIdx]
		} else if p.kind == 2 && p.localIdx < len(ssMap) {
			gIdx = ssMap[p.localIdx]
		}
		out = strconv.AppendInt(out, int64(gIdx), 10)
		prev = p.end
	}
	return append(out, src[prev:]...)
}

// xlsxBuildSheetXML 严格按ECMA-376第18.3.1.99节子元素顺序生成单个xl/worksheets/sheetN.xml
// 入参: s 工作表对象, sheetIdx 工作表零基索引, activeSheet 默认激活工作表零基索引, ss 共享字符串构建器, sb 样式表构建器, srcDxfs 源工作簿原始dxf切片, rels 工作表关系与元数据索引集合, date1904 是否启用1904历法, mdw Normal字体最大数字宽度
// 返回: []byte 工作表XML字节切片, error 保护口令哈希派生错误
func xlsxBuildSheetXML(s *Sheet, sheetIdx, activeSheet int, ss *xlsxSSBuilder, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle, rels xlsxSheetRelBuild, date1904 bool, mdw float64) ([]byte, error) {
	buf, _, hyperEntries, ps, useFit := xlsxBuildSheetBodyXML(s, sheetIdx, activeSheet, ss, sb, rels, date1904, mdw, false)
	return xlsxAppendSheetTailXML(buf, s, ps, useFit, rels, sb, srcDxfs, hyperEntries)
}

// xlsxBuildSheetBodyXML 生成单个工作表从根节点至</sheetData>的主体XML并可选记录局部索引补丁区间
// 入参: s 工作表对象, sheetIdx 工作表零基索引, activeSheet 默认激活工作表零基索引, ss 共享字符串构建器, sb 样式表构建器, rels 工作表关系与元数据索引集合, date1904 是否启用1904历法, mdw Normal字体最大数字宽度, recordPatches 是否记录索引补丁
// 返回: []byte 主体XML字节切片, []xlsxXMLIdxPatch 补丁切片, []xlsxSheetHyperEntry 单元格超链接列表, SheetPageSetup 规范化页面设置, bool 是否启用缩放适配
func xlsxBuildSheetBodyXML(s *Sheet, sheetIdx, activeSheet int, ss *xlsxSSBuilder, sb *xlsxStyleBuilder, rels xlsxSheetRelBuild, date1904 bool, mdw float64, recordPatches bool) ([]byte, []xlsxXMLIdxPatch, []xlsxSheetHyperEntry, SheetPageSetup, bool) {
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
	estCap := len(s.Rows)*640 + 4096
	if estCap < 4096 {
		estCap = 4096
	}
	if estCap > 32*1024*1024 {
		estCap = 32 * 1024 * 1024
	}
	buf := make([]byte, 0, estCap)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<worksheet xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`">`...)
	hasOutlinePr := (s.OutlineSummaryBelow != nil && !*s.OutlineSummaryBelow) || (s.OutlineSummaryRight != nil && !*s.OutlineSummaryRight)
	hasAutoBrkFalse := ps.AutoPageBreaks != nil && !*ps.AutoPageBreaks
	hasPageSetupPr := useFit || hasAutoBrkFalse
	if hasPageSetupPr || s.CodeName != "" || s.TabColor != nil || hasOutlinePr {
		buf = append(buf, `<sheetPr`...)
		if s.CodeName != "" {
			buf = append(buf, ` codeName="`...)
			buf = appendXMLEscaped(buf, s.CodeName)
			buf = append(buf, '"')
		}
		if s.TabColor == nil && !hasOutlinePr && !hasPageSetupPr {
			buf = append(buf, `/>`...)
		} else {
			buf = append(buf, '>')
			if s.TabColor != nil {
				buf = append(buf, `<tabColor rgb="`...)
				buf = xlsxAppendColorARGBHex(buf, *s.TabColor)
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
			if hasPageSetupPr {
				buf = append(buf, `<pageSetUpPr`...)
				if hasAutoBrkFalse {
					buf = append(buf, ` autoPageBreaks="0"`...)
				}
				if useFit {
					buf = append(buf, ` fitToPage="1"`...)
				}
				buf = append(buf, `/>`...)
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
			if s.Pane.XSplit > 0 && !math.IsNaN(s.Pane.XSplit) && !math.IsInf(s.Pane.XSplit, 0) {
				buf = append(buf, ` xSplit="`...)
				buf = xlsxAppendFloatTrim(buf, s.Pane.XSplit, 2)
				buf = append(buf, '"')
			}
			if s.Pane.YSplit > 0 && !math.IsNaN(s.Pane.YSplit) && !math.IsInf(s.Pane.YSplit, 0) {
				buf = append(buf, ` ySplit="`...)
				buf = xlsxAppendFloatTrim(buf, s.Pane.YSplit, 2)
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
	if defColW <= 0 || math.IsNaN(defColW) || math.IsInf(defColW, 0) {
		defColW = xlsxDefaultColWidthPt
	}
	defRowH := s.DefaultRowHeight
	if defRowH <= 0 || math.IsNaN(defRowH) || math.IsInf(defRowH, 0) {
		defRowH = xlsxDefaultRowHeightPt
	}
	buf = append(buf, `<sheetFormatPr`...)
	if s.BaseColWidthChars > 0 && !math.IsNaN(s.BaseColWidthChars) && !math.IsInf(s.BaseColWidthChars, 0) {
		buf = append(buf, ` baseColWidth="`...)
		buf = xlsxAppendFloatTrim(buf, s.BaseColWidthChars, 2)
		buf = append(buf, '"')
	}
	buf = append(buf, ` defaultColWidth="`...)
	buf = xlsxAppendFloatTrim(buf, xlsxColWidthPtToChars(defColW, mdw), 2)
	buf = append(buf, `" defaultRowHeight="`...)
	buf = xlsxAppendFloatTrim(buf, defRowH, 2)
	buf = append(buf, '"')
	if s.DefaultRowHeightCustom {
		buf = append(buf, ` customHeight="1"`...)
	}
	if s.ZeroHeight {
		buf = append(buf, ` zeroHeight="1"`...)
	}
	if s.ThickTop {
		buf = append(buf, ` thickTop="1"`...)
	}
	if s.ThickBottom {
		buf = append(buf, ` thickBottom="1"`...)
	}
	buf = append(buf, `/>`...)
	var patches []xlsxXMLIdxPatch
	if recordPatches {
		patches = make([]xlsxXMLIdxPatch, 0, len(s.Rows)*4+16)
	}
	colPts := make([]int, 0, (len(s.ColWidths)+len(s.HiddenCols)+len(s.ColStyles)+len(s.ColOutlineLevels)+len(s.colStyleRanges)+len(s.colRangeMetas))*2)
	addColSegPts := func(lo, hi int) {
		if lo < 0 {
			lo = 0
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
	for _, rm := range s.colRangeMetas {
		if rm.hasWidth || rm.hidden || rm.collapsed || rm.outline > 0 {
			addColSegPts(rm.minCol, rm.maxCol)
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
			for _, rm := range s.colRangeMetas {
				if lo >= rm.minCol && hi <= rm.maxCol {
					if rm.hasWidth && !math.IsNaN(rm.widthPt) && !math.IsInf(rm.widthPt, 0) {
						w = rm.widthPt
						hasW = true
					}
					if rm.hidden {
						hid = true
					}
					if rm.collapsed {
						colap = true
					}
					if rm.outline > 0 {
						ol = rm.outline
					}
				}
			}
			if lo == hi {
				if v, ok := s.ColWidths[lo]; ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
					w = v
					hasW = true
				}
				if h, ok := s.HiddenCols[lo]; ok {
					hid = h
				}
				if c, ok := s.CollapsedCols[lo]; ok {
					colap = c
				}
				if lv, ok := s.ColOutlineLevels[lo]; ok {
					ol = lv
				}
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
					buf = xlsxAppendFloatTrim(buf, xlsxColWidthPtToChars(ce.width, mdw), 2)
					buf = append(buf, `" customWidth="1"`...)
				} else if ce.hidden {
					buf = append(buf, ` width="0"`...)
				} else {
					buf = append(buf, ` width="`...)
					buf = xlsxAppendFloatTrim(buf, xlsxColWidthPtToChars(defColW, mdw), 2)
					buf = append(buf, '"')
				}
				if ce.hidden {
					buf = append(buf, ` hidden="1"`...)
				}
				if ce.styleID > 0 {
					buf = append(buf, ` style="`...)
					pStart := len(buf)
					buf = strconv.AppendInt(buf, int64(ce.styleID), 10)
					if recordPatches {
						patches = append(patches, xlsxXMLIdxPatch{kind: 1, start: pStart, end: len(buf), localIdx: ce.styleID})
					}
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
	var rowKeys []int
	if len(s.RowHeights) == 0 && len(s.HiddenRows) == 0 && len(s.RowStyles) == 0 && len(s.RowOutlineLevels) == 0 && len(s.CollapsedRows) == 0 && (!s.ZeroHeight || len(s.explicitRowHidden) == 0) {
		rowKeys = make([]int, 0, len(s.Rows))
		for r := range s.Rows {
			if r >= 0 {
				rowKeys = append(rowKeys, r)
			}
		}
	} else {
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
		if s.ZeroHeight {
			for r, vis := range s.explicitRowHidden {
				if r >= 0 && vis && !s.HiddenRows[r] {
					rowSet[r] = true
				}
			}
		}
		rowKeys = make([]int, 0, len(rowSet))
		for r := range rowSet {
			rowKeys = append(rowKeys, r)
		}
	}
	sort.Ints(rowKeys)
	var hyperEntries []xlsxSheetHyperEntry
	rangeLinkIdx := xlsxNewRangeHyperlinkIndex(s.rangeHyperlinks)
	var sharedMasters map[int]xlsxSharedFormulaMaster
	sharedScanned := false
	var colKeys []int
	var dateStyleCache map[xlsxDateStyleCacheKey]int
	buf = append(buf, `<sheetData>`...)
	for _, r := range rowKeys {
		cols := s.Rows[r]
		ht, hasHt := s.RowHeights[r]
		if hasHt && (math.IsNaN(ht) || math.IsInf(ht, 0)) {
			hasHt = false
		}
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
		explicitVis := s.ZeroHeight && !hid && s.explicitRowHidden[r]
		if len(cols) == 0 && !hasHt && !hid && !explicitVis && !rColap && rStyleID == 0 && ol == 0 {
			continue
		}
		buf = append(buf, `<row r="`...)
		buf = strconv.AppendInt(buf, int64(r+1), 10)
		buf = append(buf, '"')
		if rStyleID > 0 {
			buf = append(buf, ` s="`...)
			pStart := len(buf)
			buf = strconv.AppendInt(buf, int64(rStyleID), 10)
			if recordPatches {
				patches = append(patches, xlsxXMLIdxPatch{kind: 1, start: pStart, end: len(buf), localIdx: rStyleID})
			}
			buf = append(buf, `" customFormat="1"`...)
		}
		if hasHt && ht > 0 {
			buf = append(buf, ` ht="`...)
			buf = xlsxAppendFloatTrim(buf, ht, 2)
			buf = append(buf, '"')
			isAuto := s.autoRowHeights[r]
			if !isAuto && (s.CustomRowHeights == nil || s.CustomRowHeights[r]) {
				buf = append(buf, ` customHeight="1"`...)
			}
		}
		if hid {
			buf = append(buf, ` hidden="1"`...)
		} else if explicitVis {
			buf = append(buf, ` hidden="0"`...)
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
		colKeys = colKeys[:0]
		for c := range cols {
			if c >= 0 {
				colKeys = append(colKeys, c)
			}
		}
		sort.Ints(colKeys)
		for _, c := range colKeys {
			cell := cols[c]
			if !cell.hasFlag(cellFlagFormulaLink) && (cell.linkURI() != "" || cell.linkLocation() != "") {
				if !rangeLinkIdx.covers(r, c, cell.linkURI(), cell.linkLocation(), cell.linkTooltip()) {
					rid := rels.linkRIDs[xlsxMergeKey{row: r, col: c}]
					hlLoc := cell.linkLocation()
					if cell.linkURI() != "" && strings.Contains(cell.linkURI(), "#") {
						hlLoc = ""
					}
					hyperEntries = append(hyperEntries, xlsxSheetHyperEntry{r: r, c: c, rid: rid, location: hlLoc, tooltip: cell.linkTooltip()})
				}
			}
			cellStyle := cell.Style
			styleID := 0
			dateStyleHandled := false
			if cell.Type == CellDate {
				nfID := 0
				nfCode := ""
				if cellStyle != nil {
					nfID = cellStyle.NumberFormatID
					nfCode = cellStyle.NumberFormat
				}
				if !xlsxIsDateFormat(nfID, nfCode) {
					dateFmt := "yyyy-mm-dd"
					rawTrim := strings.TrimSpace(cell.Raw)
					if strings.ContainsAny(rawTrim, "T:") {
						dateFmt = "yyyy-mm-dd hh:mm:ss"
					} else if fv, err := strconv.ParseFloat(rawTrim, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) && math.Abs(fv-math.Floor(fv)) > 1e-9 {
						dateFmt = "yyyy-mm-dd hh:mm:ss"
					}
					dk := xlsxDateStyleCacheKey{src: cellStyle, fmt: dateFmt, isChk: cell.IsCheckbox}
					if cachedID, ok := dateStyleCache[dk]; ok {
						styleID = cachedID
						dateStyleHandled = true
					} else {
						if cellStyle != nil {
							stCopy := cellStyle.Clone()
							stCopy.NumberFormat = dateFmt
							stCopy.NumberFormatID = 0
							cellStyle = stCopy
						} else {
							cellStyle = &CellStyle{NumberFormat: dateFmt}
						}
						styleID = sb.addStyleWithCheckbox(cellStyle, cell.IsCheckbox)
						if dateStyleCache == nil {
							dateStyleCache = make(map[xlsxDateStyleCacheKey]int, 8)
						}
						dateStyleCache[dk] = styleID
						dateStyleHandled = true
					}
				}
			}
			if !dateStyleHandled {
				styleID = sb.addStyleWithCheckbox(cellStyle, cell.IsCheckbox)
			}
			var vmIdx, cmIdx int
			if len(rels.cellVMs) > 0 {
				vmIdx = rels.cellVMs[xlsxMergeKey{row: r, col: c}]
			}
			if len(rels.cellCMs) > 0 {
				cmIdx = rels.cellCMs[xlsxMergeKey{row: r, col: c}]
			}
			wpsImgID := ""
			if len(rels.wpsCellImageIDs) > 0 {
				wpsImgID = rels.wpsCellImageIDs[xlsxMergeKey{row: r, col: c}]
			}
			hasFormula := xlsxCellHasFormula(cell)
			if cell.Type == CellEmpty && !hasFormula && len(cell.richText()) == 0 && styleID == 0 && vmIdx == 0 && cmIdx == 0 && wpsImgID == "" && !cell.IsCheckbox && cell.linkURI() == "" && cell.linkLocation() == "" {
				continue
			}
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, r, c)
			buf = append(buf, '"')
			if styleID > 0 {
				buf = append(buf, ` s="`...)
				pStart := len(buf)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
				if recordPatches {
					patches = append(patches, xlsxXMLIdxPatch{kind: 1, start: pStart, end: len(buf), localIdx: styleID})
				}
				buf = append(buf, '"')
			}
			if wpsImgID != "" {
				dispFormula := cell.formula()
				if curID, okDisp := xlsxExtractDispImgID(dispFormula); !okDisp || curID != wpsImgID {
					dispFormula = `DISPIMG("` + strings.ReplaceAll(wpsImgID, `"`, `""`) + `",1)`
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
			if vmIdx > 0 && !hasFormula && cell.Type == CellEmpty {
				buf = append(buf, ` t="e"><v>#VALUE!</v></c>`...)
				continue
			}
			switch cell.Type {
			case CellString:
				if len(cell.richText()) > 0 && !hasFormula {
					ssIdx := ss.addRichWithPhoneticFull(cell.richText(), cell.phonetic(), cell.phoneticRuns(), cell.phoneticProperties())
					buf = append(buf, ` t="s"><v>`...)
					pStart := len(buf)
					buf = strconv.AppendInt(buf, int64(ssIdx), 10)
					if recordPatches {
						patches = append(patches, xlsxXMLIdxPatch{kind: 2, start: pStart, end: len(buf), localIdx: ssIdx})
					}
					buf = append(buf, `</v></c>`...)
				} else {
					strVal := cell.Raw
					if strVal == "" && cell.Text != "" {
						strVal = cell.Text
					}
					if hasFormula {
						buf = append(buf, ` t="str">`...)
						buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
						buf = append(buf, `<v>`...)
						buf = xlsxAppendXStringXML(buf, strVal)
						buf = append(buf, `</v></c>`...)
					} else {
						ssIdx := ss.addWithPhoneticFull(strVal, cell.phonetic(), cell.phoneticRuns(), cell.phoneticProperties())
						buf = append(buf, ` t="s"><v>`...)
						pStart := len(buf)
						buf = strconv.AppendInt(buf, int64(ssIdx), 10)
						if recordPatches {
							patches = append(patches, xlsxXMLIdxPatch{kind: 2, start: pStart, end: len(buf), localIdx: ssIdx})
						}
						buf = append(buf, `</v></c>`...)
					}
				}
			case CellNumber, CellDate:
				if cell.Type == CellNumber && xlsxIsCanonicalGeneralNumStr(cell.Raw) {
					buf = append(buf, '>')
					if hasFormula {
						buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
					}
					buf = append(buf, `<v>`...)
					buf = append(buf, cell.Raw...)
					buf = append(buf, `</v></c>`...)
					continue
				}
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
					if hasFormula {
						buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
					}
					buf = append(buf, `<v>#NUM!</v></c>`...)
				} else {
					buf = append(buf, '>')
					if hasFormula {
						buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
					}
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
				if hasFormula {
					buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
				}
				buf = append(buf, `<v>`...)
				buf = append(buf, bVal...)
				buf = append(buf, `</v></c>`...)
			case CellError:
				errVal := cell.Raw
				if errVal == "" {
					errVal = cell.Text
				}
				buf = append(buf, ` t="e">`...)
				if hasFormula {
					buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
				}
				buf = append(buf, `<v>`...)
				buf = appendXMLEscaped(buf, errVal)
				buf = append(buf, `</v></c>`...)
			default:
				if hasFormula {
					buf = append(buf, '>')
					buf = xlsxAppendCellFormulaXML(buf, cell, r, c, &sharedMasters, &sharedScanned, s, rowKeys)
					buf = append(buf, `</c>`...)
				} else {
					buf = append(buf, `/>`...)
				}
			}
		}
		buf = append(buf, `</row>`...)
	}
	buf = append(buf, `</sheetData>`...)
	return buf, patches, hyperEntries, ps, useFit
}

// xlsxAppendSheetTailXML 向工作表主体XML缓冲追加保护、筛选、合并、条件格式、超链接、页面设置、控件与扩展列表直至</worksheet>
// 入参: buf 主体XML缓冲, s 工作表对象, ps 规范化页面设置, useFit 是否启用缩放适配, rels 工作表关系集合, sb 样式表构建器, srcDxfs 源工作簿原始dxf切片, hyperEntries 单元格超链接列表
// 返回: []byte 完整工作表XML字节切片, error 保护口令哈希派生错误
func xlsxAppendSheetTailXML(buf []byte, s *Sheet, ps SheetPageSetup, useFit bool, rels xlsxSheetRelBuild, sb *xlsxStyleBuilder, srcDxfs []ConditionalFormatStyle, hyperEntries []xlsxSheetHyperEntry) ([]byte, error) {
	var err error
	buf, err = xlsxAppendSheetProtectionXML(buf, s.Protection)
	if err != nil {
		return nil, err
	}
	buf, err = xlsxAppendProtectedRangesXML(buf, s.ProtectedRanges)
	if err != nil {
		return nil, err
	}
	buf = xlsxAppendScenariosXML(buf, s.Scenarios, s.ScenariosCurrent, s.ScenariosShow, s.ScenariosRangeRef)
	if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
		buf = xlsxAppendAutoFilterXML(buf, s.AutoFilter, sb, srcDxfs)
	}
	if s.SortState != nil && (s.SortState.Ref != "" || len(s.SortState.Conditions) > 0) {
		buf = xlsxAppendSortStateXML(buf, s.SortState, sb, srcDxfs)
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
	if len(hyperEntries) > 0 || len(s.rangeHyperlinks) > 0 {
		buf = append(buf, `<hyperlinks>`...)
		for i, rhl := range s.rangeHyperlinks {
			buf = append(buf, `<hyperlink ref="`...)
			buf = append(buf, xlsxFormatRangeRef(rhl.rng)...)
			buf = append(buf, '"')
			if i < len(rels.rangeLinkRIDs) && rels.rangeLinkRIDs[i] != "" {
				buf = append(buf, ` r:id="`...)
				buf = append(buf, rels.rangeLinkRIDs[i]...)
				buf = append(buf, '"')
			}
			if rhl.location != "" {
				buf = append(buf, ` location="`...)
				buf = xlsxAppendXStringXML(buf, rhl.location)
				buf = append(buf, '"')
			}
			if rhl.tooltip != "" {
				buf = append(buf, ` tooltip="`...)
				buf = xlsxAppendXStringXML(buf, rhl.tooltip)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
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
	gridLinesSetFalse := ps.GridLinesSet != nil && !*ps.GridLinesSet
	if ps.PrintGridLines || ps.PrintHeadings || ps.HorizontalCentered || ps.VerticalCentered || gridLinesSetFalse {
		buf = append(buf, `<printOptions`...)
		if ps.PrintGridLines {
			buf = append(buf, ` gridLines="1"`...)
		}
		if gridLinesSetFalse {
			buf = append(buf, ` gridLinesSet="0"`...)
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
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginLeft, 50.4)/72.0, 4)...)
	buf = append(buf, `" right="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginRight, 50.4)/72.0, 4)...)
	buf = append(buf, `" top="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginTop, 54.0)/72.0, 4)...)
	buf = append(buf, `" bottom="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginBottom, 54.0)/72.0, 4)...)
	buf = append(buf, `" header="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginHeader, 21.6)/72.0, 4)...)
	buf = append(buf, `" footer="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginFooter, 21.6)/72.0, 4)...)
	buf = append(buf, `"/>`...)
	pwOK := isFiniteFloat(ps.PaperWidth) && ps.PaperWidth > 0
	phOK := isFiniteFloat(ps.PaperHeight) && ps.PaperHeight > 0
	paperID, exactPaper := 9, true
	if pwOK && phOK {
		paperID, exactPaper = xlsxMatchPaperSize(ps.PaperWidth, ps.PaperHeight)
	}
	if ps.PaperSize > 0 && (!ps.HasCustomPaperSize || !pwOK || !phOK) && exactPaper {
		paperID = ps.PaperSize
	}
	ori := "default"
	if ps.Landscape {
		ori = "landscape"
	} else if s.hasExplicitOrientation {
		ori = "portrait"
	}
	buf = append(buf, `<pageSetup`...)
	if (ps.HasCustomPaperSize || !exactPaper) && pwOK && phOK {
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
	if ps.UseFirstPageNumber && (ps.FirstPageNumber > 0 || ps.hasFirstPageNumber) {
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
	if ps.HorizontalDPI > 0 {
		buf = append(buf, ` horizontalDpi="`...)
		buf = strconv.AppendInt(buf, int64(ps.HorizontalDPI), 10)
		buf = append(buf, '"')
	}
	if ps.VerticalDPI > 0 {
		buf = append(buf, ` verticalDpi="`...)
		buf = strconv.AppendInt(buf, int64(ps.VerticalDPI), 10)
		buf = append(buf, '"')
	}
	if ps.Copies > 1 {
		buf = append(buf, ` copies="`...)
		buf = strconv.AppendInt(buf, int64(ps.Copies), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, `/>`...)
	hf := ps.HeaderFooter
	hfScaleFalse := hf.ScaleWithDoc != nil && !*hf.ScaleWithDoc
	hfAlignFalse := hf.AlignWithMargins != nil && !*hf.AlignWithMargins
	if hf.OddHeader != "" || hf.OddFooter != "" || hf.EvenHeader != "" || hf.EvenFooter != "" || hf.FirstHeader != "" || hf.FirstFooter != "" || hfScaleFalse || hfAlignFalse {
		buf = append(buf, `<headerFooter`...)
		if hf.DifferentOddEven {
			buf = append(buf, ` differentOddEven="1"`...)
		}
		if hf.DifferentFirst {
			buf = append(buf, ` differentFirst="1"`...)
		}
		if hfScaleFalse {
			buf = append(buf, ` scaleWithDoc="0"`...)
		}
		if hfAlignFalse {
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
			if ie.RangeRef == "" {
				continue
			}
			buf = append(buf, `<ignoredError sqref="`...)
			buf = appendXMLEscaped(buf, ie.RangeRef)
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
	if len(s.OLEObjects) > 0 && len(rels.oleRIDs) == len(s.OLEObjects) {
		buf = append(buf, `<oleObjects>`...)
		for oi, ole := range s.OLEObjects {
			rid := rels.oleRIDs[oi]
			if len(ole.RawXML) > 0 {
				var ex map[string]string
				if oi < len(rels.oleExtraRIDs) {
					ex = rels.oleExtraRIDs[oi]
				}
				buf = append(buf, xlsxReplaceRelIDsInRawXML(ole.RawXML, ole.RelID, rid, ex)...)
				continue
			}
			buf = append(buf, `<oleObject`...)
			if ole.ProgID != "" {
				buf = append(buf, ` progId="`...)
				buf = xlsxAppendXStringXML(buf, ole.ProgID)
				buf = append(buf, '"')
			}
			if ole.DVAspect != "" {
				buf = append(buf, ` dvAspect="`...)
				buf = appendXMLEscaped(buf, ole.DVAspect)
				buf = append(buf, '"')
			}
			if ole.Link != "" {
				buf = append(buf, ` link="`...)
				buf = xlsxAppendXStringXML(buf, ole.Link)
				buf = append(buf, '"')
			}
			if ole.OLEUpdate != "" {
				buf = append(buf, ` oleUpdate="`...)
				buf = appendXMLEscaped(buf, ole.OLEUpdate)
				buf = append(buf, '"')
			}
			if ole.AutoLoad {
				buf = append(buf, ` autoLoad="1"`...)
			}
			sid := ole.ShapeID
			if sid <= 0 {
				sid = 3073 + oi
			}
			buf = append(buf, ` shapeId="`...)
			buf = strconv.AppendInt(buf, int64(sid), 10)
			buf = append(buf, '"')
			if rid != "" {
				buf = append(buf, ` r:id="`...)
				buf = append(buf, rid...)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</oleObjects>`...)
	}
	hasFormCtrls := len(s.FormControls) > 0 && len(rels.ctrlPropRIDs) == len(s.FormControls)
	hasActiveXCtrls := len(s.ActiveXControls) > 0 && len(rels.activeXRIDs) == len(s.ActiveXControls)
	if hasFormCtrls || hasActiveXCtrls {
		ctrlBaseID := rels.ctrlShapeIDStart
		if ctrlBaseID <= 0 {
			ctrlBaseID = 2049
		}
		buf = append(buf, `<controls>`...)
		if hasFormCtrls {
			for ci, fc := range s.FormControls {
				name := fc.Name
				if name == "" {
					name = "Control " + strconv.Itoa(ci+1)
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
				fromCol := max(0, fc.FromCol)
				fromRow := max(0, fc.FromRow)
				toCol := xlsxResolveControlToCoord(fromCol, fc.ToCol, fc.FromColOff, fc.ToColOff)
				toRow := xlsxResolveControlToCoord(fromRow, fc.ToRow, fc.FromRowOff, fc.ToRowOff)
				buf = strconv.AppendInt(buf, int64(fromCol), 10)
				buf = append(buf, `</xdr:col><xdr:colOff xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.FromColOff, 0)*emuPerPt)), 10)
				buf = append(buf, `</xdr:colOff><xdr:row xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(fromRow), 10)
				buf = append(buf, `</xdr:row><xdr:rowOff xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.FromRowOff, 0)*emuPerPt)), 10)
				buf = append(buf, `</xdr:rowOff></from><to><xdr:col xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(toCol), 10)
				buf = append(buf, `</xdr:col><xdr:colOff xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.ToColOff, 0)*emuPerPt)), 10)
				buf = append(buf, `</xdr:colOff><xdr:row xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(toRow), 10)
				buf = append(buf, `</xdr:row><xdr:rowOff xmlns:xdr="`+xlsxNSXdr+`">`...)
				buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.ToRowOff, 0)*emuPerPt)), 10)
				buf = append(buf, `</xdr:rowOff></to></anchor></controlPr></control></mc:Choice><mc:Fallback><control shapeId="`...)
				buf = strconv.AppendInt(buf, shapeID, 10)
				buf = append(buf, `" r:id="`...)
				buf = append(buf, rels.ctrlPropRIDs[ci]...)
				buf = append(buf, `" name="`...)
				buf = xlsxAppendXStringXML(buf, name)
				buf = append(buf, `"/></mc:Fallback></mc:AlternateContent>`...)
			}
		}
		if hasActiveXCtrls {
			for ai, ax := range s.ActiveXControls {
				rid := rels.activeXRIDs[ai]
				if len(ax.RawXML) > 0 {
					var ex map[string]string
					if ai < len(rels.activeXExtraRIDs) {
						ex = rels.activeXExtraRIDs[ai]
					}
					buf = append(buf, xlsxReplaceRelIDsInRawXML(ax.RawXML, ax.RelID, rid, ex)...)
					continue
				}
				sid := ax.ShapeID
				if sid <= 0 {
					sid = ctrlBaseID + len(s.FormControls) + ai
				}
				name := ax.Name
				if name == "" {
					name = "ActiveX" + strconv.Itoa(ai+1)
				}
				buf = append(buf, `<control shapeId="`...)
				buf = strconv.AppendInt(buf, int64(sid), 10)
				buf = append(buf, `" r:id="`...)
				buf = append(buf, rid...)
				buf = append(buf, `" name="`...)
				buf = xlsxAppendXStringXML(buf, name)
				buf = append(buf, `"/>`...)
			}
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
	return buf, nil
}

// xlsxBuildChartSheetXML 生成符合ECMA-376第18.3.1.12节规范的独立图表工作表xl/chartsheets/sheetN.xml
// 入参: s 图表工作表对象, sheetIdx 工作表零基索引, activeSheet 默认激活工作表零基索引, drawingRID 关联绘图部件关系ID, legacyHFRID 页眉页脚VML关系ID
// 返回: []byte 图表工作表XML字节切片, error 保护口令哈希派生错误
func xlsxBuildChartSheetXML(s *Sheet, sheetIdx, activeSheet int, drawingRID, legacyHFRID string) ([]byte, error) {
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
		var err error
		buf, err = xlsxAppendChartSheetProtectionXML(buf, s.Protection)
		if err != nil {
			return nil, err
		}
	}
	buf = append(buf, `<pageMargins left="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginLeft, 50.4)/72.0, 4)...)
	buf = append(buf, `" right="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginRight, 50.4)/72.0, 4)...)
	buf = append(buf, `" top="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginTop, 54.0)/72.0, 4)...)
	buf = append(buf, `" bottom="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginBottom, 54.0)/72.0, 4)...)
	buf = append(buf, `" header="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginHeader, 21.6)/72.0, 4)...)
	buf = append(buf, `" footer="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteNonNegOr(ps.MarginFooter, 21.6)/72.0, 4)...)
	buf = append(buf, `"/>`...)
	pwOK := isFiniteFloat(ps.PaperWidth) && ps.PaperWidth > 0
	phOK := isFiniteFloat(ps.PaperHeight) && ps.PaperHeight > 0
	paperID, exactPaper := 9, true
	if pwOK && phOK {
		paperID, exactPaper = xlsxMatchPaperSize(ps.PaperWidth, ps.PaperHeight)
	}
	if ps.PaperSize > 0 && (!ps.HasCustomPaperSize || !pwOK || !phOK) && exactPaper {
		paperID = ps.PaperSize
	}
	ori := "landscape"
	if !ps.Landscape {
		ori = "portrait"
	}
	buf = append(buf, `<pageSetup`...)
	if (ps.HasCustomPaperSize || !exactPaper) && pwOK && phOK {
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
	if ps.Scale > 0 && ps.Scale != 100 {
		buf = append(buf, ` scale="`...)
		buf = strconv.AppendInt(buf, int64(ps.Scale), 10)
		buf = append(buf, '"')
	}
	if ps.UseFirstPageNumber && (ps.FirstPageNumber > 0 || ps.hasFirstPageNumber) {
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
	if ps.HorizontalDPI > 0 {
		buf = append(buf, ` horizontalDpi="`...)
		buf = strconv.AppendInt(buf, int64(ps.HorizontalDPI), 10)
		buf = append(buf, '"')
	}
	if ps.VerticalDPI > 0 {
		buf = append(buf, ` verticalDpi="`...)
		buf = strconv.AppendInt(buf, int64(ps.VerticalDPI), 10)
		buf = append(buf, '"')
	}
	if ps.Copies > 1 {
		buf = append(buf, ` copies="`...)
		buf = strconv.AppendInt(buf, int64(ps.Copies), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, `/>`...)
	hf := ps.HeaderFooter
	hfScaleFalse := hf.ScaleWithDoc != nil && !*hf.ScaleWithDoc
	hfAlignFalse := hf.AlignWithMargins != nil && !*hf.AlignWithMargins
	if hf.OddHeader != "" || hf.OddFooter != "" || hf.EvenHeader != "" || hf.EvenFooter != "" || hf.FirstHeader != "" || hf.FirstFooter != "" || hfScaleFalse || hfAlignFalse {
		buf = append(buf, `<headerFooter`...)
		if hf.DifferentOddEven {
			buf = append(buf, ` differentOddEven="1"`...)
		}
		if hf.DifferentFirst {
			buf = append(buf, ` differentFirst="1"`...)
		}
		if hfScaleFalse {
			buf = append(buf, ` scaleWithDoc="0"`...)
		}
		if hfAlignFalse {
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
	return append(buf, `</chartsheet>`...), nil
}

// xlsxAppendDrawingChartGraphicXML 输出经典Chart或带等价经典图回退的ChartEx图形框XML
// 入参: buf 目标字节缓冲, objID 绘图对象编号, name 图表名称, rid 图表部件关系ID, isEx 是否为ChartEx扩展图表, fallbackRID ChartEx等价经典回退图表关系ID, cx 图形宽度EMU, cy 图形高度EMU, hidden 是否隐藏对象
// 返回: []byte 追加图表图形框XML后的字节切片
func xlsxAppendDrawingChartGraphicXML(buf []byte, objID int, name, rid string, isEx bool, fallbackRID string, cx, cy int64, hidden bool) []byte {
	hidAttr := ""
	if hidden {
		hidAttr = `" hidden="1`
	}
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
		buf = append(buf, hidAttr...)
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
			buf = append(buf, hidAttr...)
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
	buf = append(buf, hidAttr...)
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
		buf = xlsxAppendDrawingChartGraphicXML(buf, i+2, name, rid, isEx, fbRID, 0, 0, ch.Hidden)
		if ch.PrintObject != nil && !*ch.PrintObject {
			buf = append(buf, `<xdr:clientData fPrintsWithSheet="0"/></xdr:absoluteAnchor>`...)
		} else {
			buf = append(buf, `<xdr:clientData/></xdr:absoluteAnchor>`...)
		}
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
		w := xlsxFinitePosOr(img.Width, 48)
		h := xlsxFinitePosOr(img.Height, 24)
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
		cropOK := isFiniteFloat(img.Crop.Min.X) && isFiniteFloat(img.Crop.Min.Y) && isFiniteFloat(img.Crop.Max.X) && isFiniteFloat(img.Crop.Max.Y)
		if cropOK && img.Crop.Width() > 0 && img.Crop.Height() > 0 && (img.Crop.Min.X > 0 || img.Crop.Min.Y > 0 || img.Crop.Max.X < 1 || img.Crop.Max.Y < 1) {
			if img.Crop.Min.X > 0 {
				buf = append(buf, ` cropleft="`+xlsxFormatFloatTrim(clamp01(img.Crop.Min.X)*65536.0, 0)+`f"`...)
			}
			if img.Crop.Min.Y > 0 {
				buf = append(buf, ` croptop="`+xlsxFormatFloatTrim(clamp01(img.Crop.Min.Y)*65536.0, 0)+`f"`...)
			}
			if img.Crop.Max.X < 1 {
				buf = append(buf, ` cropright="`+xlsxFormatFloatTrim(clamp01(1.0-img.Crop.Max.X)*65536.0, 0)+`f"`...)
			}
			if img.Crop.Max.Y < 1 {
				buf = append(buf, ` cropbottom="`+xlsxFormatFloatTrim(clamp01(1.0-img.Crop.Max.Y)*65536.0, 0)+`f"`...)
			}
		}
		if img.Grayscale {
			buf = append(buf, ` grayscale="t"`...)
		}
		if img.HasGain && isFiniteFloat(img.Gain) {
			buf = append(buf, ` gain="`+xlsxFormatFloatTrim(img.Gain*65536.0, 0)+`f"`...)
		}
		if img.HasBlackLevel && isFiniteFloat(img.BlackLevel) {
			buf = append(buf, ` blacklevel="`+xlsxFormatFloatTrim(img.BlackLevel*65536.0, 0)+`f"`...)
		}
		buf = append(buf, `/></v:shape>`...)
	}
	return append(buf, `</xml>`...)
}

// xlsxBuildPersonsXML 生成Office 365现代对话式批注作者目录xl/persons/person.xml
// 入参: persons 批注作者档案切片
// 返回: []byte 作者目录XML字节切片
func xlsxBuildPersonsXML(persons []WorkbookPerson) []byte {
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

// xlsxBuildThreadedCommentsXMLWithUsed 在跨工作簿级已写出GUID集合与预留GUID集合约束下生成对话式批注XML并同步重映射冲突回复链
// 入参: comments 对话式批注切片, personIDByAuthor 作者名至PersonID的映射, defaultDT 缺省时间戳, emittedGUIDs 跨工作簿已写出GUID集合(可为nil), reservedGUIDs 跨工作簿预留GUID集合(可为nil), nextCIDSeq 跨工作簿批注序号指针(可为nil), nextMIDSeq 跨工作簿提及序号指针(可为nil)
// 返回: []byte 对话式批注XML字节切片
func xlsxBuildThreadedCommentsXMLWithUsed(comments []SheetComment, personIDByAuthor map[string]string, defaultDT string, emittedGUIDs, reservedGUIDs map[string]bool, nextCIDSeq, nextMIDSeq *int) []byte {
	if emittedGUIDs == nil {
		emittedGUIDs = make(map[string]bool, len(comments)*2)
	}
	if reservedGUIDs == nil {
		reservedGUIDs = make(map[string]bool, len(comments)*2)
	}
	for _, cm := range comments {
		if !cm.Threaded {
			continue
		}
		if cm.ID != "" {
			reservedGUIDs[strings.ToUpper(strings.TrimSpace(cm.ID))] = true
		}
		if cm.ParentID != "" {
			reservedGUIDs[strings.ToUpper(strings.TrimSpace(cm.ParentID))] = true
		}
		for _, mt := range cm.Mentions {
			if mt.MentionID != "" {
				reservedGUIDs[strings.ToUpper(strings.TrimSpace(mt.MentionID))] = true
			}
		}
	}
	localCIDSeq := 0
	localMIDSeq := 0
	cidPtr := nextCIDSeq
	if cidPtr == nil {
		cidPtr = &localCIDSeq
	}
	midPtr := nextMIDSeq
	if midPtr == nil {
		midPtr = &localMIDSeq
	}
	allocCID := func() string {
		for {
			*cidPtr++
			cand := "{00000000-0000-0000-0000-" + xlsxFormatPad12(*cidPtr) + "}"
			u := strings.ToUpper(cand)
			if !emittedGUIDs[u] && !reservedGUIDs[u] {
				emittedGUIDs[u] = true
				reservedGUIDs[u] = true
				return cand
			}
		}
	}
	allocMID := func() string {
		for {
			*midPtr++
			cand := "{20000000-0000-0000-0000-" + xlsxFormatPad12(*midPtr) + "}"
			u := strings.ToUpper(cand)
			if !emittedGUIDs[u] && !reservedGUIDs[u] {
				emittedGUIDs[u] = true
				reservedGUIDs[u] = true
				return cand
			}
		}
	}
	finalIDs := make([]string, len(comments))
	sheetRemap := make(map[string]string)
	emittedInSheet := make(map[string]bool, len(comments))
	for i, cm := range comments {
		if !cm.Threaded {
			continue
		}
		rawID := strings.TrimSpace(cm.ID)
		if rawID == "" {
			finalIDs[i] = allocCID()
			continue
		}
		u := strings.ToUpper(rawID)
		if !emittedGUIDs[u] {
			emittedGUIDs[u] = true
			reservedGUIDs[u] = true
			emittedInSheet[u] = true
			finalIDs[i] = rawID
			continue
		}
		nid := allocCID()
		if !emittedInSheet[u] {
			sheetRemap[u] = nid
			emittedInSheet[u] = true
		}
		finalIDs[i] = nid
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<ThreadedComments xmlns="`+xlsxNSThreaded+`">`...)
	for i, cm := range comments {
		if !cm.Threaded {
			continue
		}
		cid := finalIDs[i]
		pid := cm.PersonID
		if pid == "" {
			pid = personIDByAuthor[cm.Author]
		}
		dt := cm.Date
		if dt == "" {
			if defaultDT != "" {
				dt = defaultDT
			} else {
				dt = time.Now().UTC().Format("2006-01-02T15:04:05.00")
			}
		}
		parentID := strings.TrimSpace(cm.ParentID)
		if parentID != "" {
			if mapped, ok := sheetRemap[strings.ToUpper(parentID)]; ok {
				parentID = mapped
			}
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
		if parentID != "" {
			buf = append(buf, ` parentId="`...)
			buf = appendXMLEscaped(buf, parentID)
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
			for _, mt := range cm.Mentions {
				mid := strings.TrimSpace(mt.MentionID)
				if mid == "" || emittedGUIDs[strings.ToUpper(mid)] {
					mid = allocMID()
				} else {
					u := strings.ToUpper(mid)
					emittedGUIDs[u] = true
					reservedGUIDs[u] = true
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

// xlsxBuildMetadataXMLFull 生成支持多组XLDAPR属性、XLRICHVALUE与XLPYTHON的xl/metadata.xml
// 入参: daProps 动态数组属性切片(顺序对应1基cm索引), hasPythonCM 是否包含XLPYTHON单元格元数据, richCount XLRICHVALUE富值条目总数
// 返回: []byte 工作簿metadata.xml字节切片
func xlsxBuildMetadataXMLFull(daProps []xlsxDynamicArrayProp, hasPythonCM bool, richCount int) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<metadata xmlns="`+xlsxNSMain+`" xmlns:xda="`+xlsxNSXDA+`">`...)
	typeCount := 0
	daTypeIdx := 0
	pyTypeIdx := 0
	rvTypeIdx := 0
	if len(daProps) > 0 {
		typeCount++
		daTypeIdx = typeCount
	}
	if hasPythonCM {
		typeCount++
		pyTypeIdx = typeCount
	}
	if richCount > 0 {
		typeCount++
		rvTypeIdx = typeCount
	}
	buf = append(buf, `<metadataTypes count="`...)
	buf = strconv.AppendInt(buf, int64(typeCount), 10)
	buf = append(buf, `">`...)
	if len(daProps) > 0 {
		buf = append(buf, `<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`...)
	}
	if hasPythonCM {
		buf = append(buf, `<metadataType name="XLPYTHON" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`...)
	}
	if richCount > 0 {
		buf = append(buf, `<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`...)
	}
	buf = append(buf, `</metadataTypes>`...)
	if len(daProps) > 0 {
		buf = append(buf, `<futureMetadata name="XLDAPR" count="`...)
		buf = strconv.AppendInt(buf, int64(len(daProps)), 10)
		buf = append(buf, `">`...)
		for _, dp := range daProps {
			fd := "0"
			if dp.fDynamic {
				fd = "1"
			}
			fc := "0"
			if dp.fCollapsed {
				fc = "1"
			}
			buf = append(buf, `<bk><extLst><ext uri="`+xlsxExtURIDynamicArray+`"><xda:dynamicArrayProperties fDynamic="`...)
			buf = append(buf, fd...)
			buf = append(buf, `" fCollapsed="`...)
			buf = append(buf, fc...)
			buf = append(buf, `"/></ext></extLst></bk>`...)
		}
		buf = append(buf, `</futureMetadata>`...)
	}
	if hasPythonCM {
		buf = append(buf, `<futureMetadata name="XLPYTHON" count="1"><bk/></futureMetadata>`...)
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
	cmTotal := len(daProps)
	if hasPythonCM {
		cmTotal++
	}
	if cmTotal > 0 {
		buf = append(buf, `<cellMetadata count="`...)
		buf = strconv.AppendInt(buf, int64(cmTotal), 10)
		buf = append(buf, `">`...)
		for i := range daProps {
			buf = append(buf, `<bk><rc t="`...)
			buf = strconv.AppendInt(buf, int64(daTypeIdx), 10)
			buf = append(buf, `" v="`...)
			buf = strconv.AppendInt(buf, int64(i), 10)
			buf = append(buf, `"/></bk>`...)
		}
		if hasPythonCM {
			buf = append(buf, `<bk><rc t="`...)
			buf = strconv.AppendInt(buf, int64(pyTypeIdx), 10)
			buf = append(buf, `" v="0"/></bk>`...)
		}
		buf = append(buf, `</cellMetadata>`...)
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

// xlsxBuildMetadataXML 统一生成xl/metadata.xml（合并XLDAPR动态数组溢出标记与XLRICHVALUE单元格内嵌图片映射）
// 入参: hasDynamicArray 是否包含动态数组公式, richCount 单元格内嵌图片总数
// 返回: []byte 工作簿metadata.xml字节切片
func xlsxBuildMetadataXML(hasDynamicArray bool, richCount int) []byte {
	var daProps []xlsxDynamicArrayProp
	if hasDynamicArray {
		daProps = []xlsxDynamicArrayProp{{fDynamic: true, fCollapsed: false}}
	}
	return xlsxBuildMetadataXMLFull(daProps, false, richCount)
}

// xlsxBuildRichDataPartsFull 生成同时支持单元格内嵌图片(_localImage)与非图片富数据字段(_richValue)的richData部件
// 入参: items 待写入的富值条目切片
// 返回: []byte 富值结构定义XML, []byte 富值数据XML, []byte 富值媒体关系XML(无图片时为nil), []string 图片媒体目标路径切片
func xlsxBuildRichDataPartsFull(items []xlsxRichValueWriteItem) (structXML, rvXML, relXML []byte, imgTargets []string) {
	type structDef struct {
		typeName string
		keys     []string
		keyTypes []string
	}
	var structs []structDef
	structBySig := make(map[string]int)
	addStruct := func(sig, typeName string, keys, keyTypes []string) int {
		if idx, ok := structBySig[sig]; ok {
			return idx
		}
		idx := len(structs)
		structBySig[sig] = idx
		structs = append(structs, structDef{typeName: typeName, keys: keys, keyTypes: keyTypes})
		return idx
	}
	type rvEntry struct {
		sIdx int
		vals []string
	}
	entries := make([]rvEntry, 0, len(items))
	for _, it := range items {
		if !it.isField {
			sIdx := addStruct("\x00img", "_localImage", []string{"_rvRel:LocalImageIdentifier", "CalcOrigin", "AltText"}, []string{"i", "i", "s"})
			relIdx := len(imgTargets)
			imgTargets = append(imgTargets, it.img.mediaTarget)
			co := it.img.calcOrigin
			if co == 0 {
				co = 5
			}
			entries = append(entries, rvEntry{
				sIdx: sIdx,
				vals: []string{strconv.Itoa(relIdx), strconv.Itoa(co), it.img.alt},
			})
			continue
		}
		typeName := strings.TrimSpace(it.field.typeName)
		if typeName == "" {
			typeName = "_richValue"
		}
		kt := make([]string, len(it.field.keys))
		for i := range kt {
			if i < len(it.field.keyTypes) && it.field.keyTypes[i] != "" {
				kt[i] = it.field.keyTypes[i]
			} else {
				kt[i] = "s"
			}
		}
		sig := "F\x00" + typeName + "\x00" + strings.Join(it.field.keys, "\x00") + "\x01" + strings.Join(kt, "\x00")
		sIdx := addStruct(sig, typeName, it.field.keys, kt)
		entries = append(entries, rvEntry{sIdx: sIdx, vals: it.field.vals})
	}
	var sBuf []byte
	sBuf = append(sBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	sBuf = append(sBuf, `<rvStructures xmlns="`+xlsxNSRichData+`" count="`...)
	sBuf = strconv.AppendInt(sBuf, int64(len(structs)), 10)
	sBuf = append(sBuf, `">`...)
	for _, st := range structs {
		sBuf = append(sBuf, `<s t="`...)
		sBuf = appendXMLEscaped(sBuf, st.typeName)
		sBuf = append(sBuf, `">`...)
		for ki, kn := range st.keys {
			sBuf = append(sBuf, `<k n="`...)
			sBuf = appendXMLEscaped(sBuf, kn)
			sBuf = append(sBuf, `" t="`...)
			sBuf = appendXMLEscaped(sBuf, st.keyTypes[ki])
			sBuf = append(sBuf, `"/>`...)
		}
		sBuf = append(sBuf, `</s>`...)
	}
	sBuf = append(sBuf, `</rvStructures>`...)
	var rvBuf []byte
	rvBuf = append(rvBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	rvBuf = append(rvBuf, `<rvData xmlns="`+xlsxNSRichData+`" count="`...)
	rvBuf = strconv.AppendInt(rvBuf, int64(len(entries)), 10)
	rvBuf = append(rvBuf, `">`...)
	for _, ent := range entries {
		rvBuf = append(rvBuf, `<rv s="`...)
		rvBuf = strconv.AppendInt(rvBuf, int64(ent.sIdx), 10)
		rvBuf = append(rvBuf, `">`...)
		for _, v := range ent.vals {
			rvBuf = append(rvBuf, `<v>`...)
			rvBuf = xlsxAppendXStringXML(rvBuf, v)
			rvBuf = append(rvBuf, `</v>`...)
		}
		rvBuf = append(rvBuf, `</rv>`...)
	}
	rvBuf = append(rvBuf, `</rvData>`...)
	if len(imgTargets) > 0 {
		var relBuf []byte
		relBuf = append(relBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
		relBuf = append(relBuf, `<richValueRels xmlns="`+xlsxNSRichData2+`" xmlns:r="`+xlsxNSRels+`">`...)
		for i := range imgTargets {
			relBuf = append(relBuf, `<rel r:id="rId`...)
			relBuf = strconv.AppendInt(relBuf, int64(i+1), 10)
			relBuf = append(relBuf, `"/>`...)
		}
		relBuf = append(relBuf, `</richValueRels>`...)
		relXML = relBuf
	}
	return sBuf, rvBuf, relXML, imgTargets
}

// xlsxMergeTemplateRichDataMixed 将新增图片与非图片富数据字段条目增量并入源包既有richData部件
// 入参: orig 源包元数据与富数据探测信息, items 新增统一富值条目切片
// 返回: []byte 结构XML, []byte 富值XML, []byte 关系XML(无图片且源无关系时为nil), []string 新增图片rId切片, []string 新增图片媒体目标路径切片
func xlsxMergeTemplateRichDataMixed(orig xlsxOrigMetaRichInfo, items []xlsxRichValueWriteItem) ([]byte, []byte, []byte, []string, []string) {
	if len(orig.richStructXML) == 0 && len(orig.richValXML) == 0 && len(orig.richRelXML) == 0 {
		sXML, rvXML, relXML, targets := xlsxBuildRichDataPartsFull(items)
		rids := make([]string, len(targets))
		for i := range targets {
			rids[i] = "rId" + strconv.Itoa(i+1)
		}
		return sXML, rvXML, relXML, rids, targets
	}
	finalStruct := string(orig.richStructXML)
	structCnt := orig.richStructCount
	imgStructIdx := orig.richImgStruct
	imgKeys := orig.richImgKeys
	hasValidImgStruct := false
	if imgStructIdx >= 0 && len(imgKeys) > 0 {
		for _, k := range imgKeys {
			if strings.EqualFold(k, "_rvRel:LocalImageIdentifier") {
				hasValidImgStruct = true
				break
			}
		}
	}
	if len(finalStruct) == 0 {
		finalStruct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><rvStructures xmlns="` + xlsxNSRichData + `" count="0"></rvStructures>`
		structCnt = 0
	}
	addedFieldStructs := make(map[string]int)
	ensureImgStruct := func() int {
		if hasValidImgStruct {
			return imgStructIdx
		}
		imgStructIdx = structCnt
		structCnt++
		imgKeys = []string{"_rvRel:LocalImageIdentifier", "CalcOrigin", "AltText"}
		hasValidImgStruct = true
		newS := []byte(`<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="AltText" t="s"/></s>`)
		finalStruct = xlsxStreamMergeXMLSection(finalStruct, "rvStructures", newS, structCnt, nil, "rvStructures")
		return imgStructIdx
	}
	ensureFieldStruct := func(typeName string, keys, keyTypes []string) int {
		if strings.TrimSpace(typeName) == "" {
			typeName = "_richValue"
		}
		kt := make([]string, len(keys))
		for i := range kt {
			if i < len(keyTypes) && keyTypes[i] != "" {
				kt[i] = keyTypes[i]
			} else {
				kt[i] = "s"
			}
		}
		sig := typeName + "\x00" + strings.Join(keys, "\x00") + "\x01" + strings.Join(kt, "\x00")
		if idx, ok := addedFieldStructs[sig]; ok {
			return idx
		}
		idx := structCnt
		structCnt++
		addedFieldStructs[sig] = idx
		var sb []byte
		sb = append(sb, `<s t="`...)
		sb = appendXMLEscaped(sb, typeName)
		sb = append(sb, `">`...)
		for ki, kn := range keys {
			sb = append(sb, `<k n="`...)
			sb = appendXMLEscaped(sb, kn)
			sb = append(sb, `" t="`...)
			sb = appendXMLEscaped(sb, kt[ki])
			sb = append(sb, `"/>`...)
		}
		sb = append(sb, `</s>`...)
		finalStruct = xlsxStreamMergeXMLSection(finalStruct, "rvStructures", sb, structCnt, nil, "rvStructures")
		return idx
	}
	relBase := orig.richRelCount
	nextRID := orig.richNextRID
	if len(orig.richRelXML) == 0 {
		relBase = 0
		nextRID = 1
	} else if nextRID < 1 {
		nextRID = 1
	}
	var addRV, addRel []byte
	var newRIDs []string
	var newImgTargets []string
	for _, it := range items {
		if !it.isField {
			sIdx := ensureImgStruct()
			relIdx := relBase + len(newImgTargets)
			rid := "rId" + strconv.Itoa(nextRID)
			nextRID++
			newRIDs = append(newRIDs, rid)
			newImgTargets = append(newImgTargets, it.img.mediaTarget)
			co := it.img.calcOrigin
			if co == 0 {
				co = 5
			}
			addRV = append(addRV, `<rv s="`...)
			addRV = strconv.AppendInt(addRV, int64(sIdx), 10)
			addRV = append(addRV, `">`...)
			for _, k := range imgKeys {
				addRV = append(addRV, `<v>`...)
				switch {
				case strings.EqualFold(k, "_rvRel:LocalImageIdentifier"):
					addRV = strconv.AppendInt(addRV, int64(relIdx), 10)
				case strings.EqualFold(k, "CalcOrigin"):
					addRV = strconv.AppendInt(addRV, int64(co), 10)
				case strings.EqualFold(k, "AltText"):
					addRV = xlsxAppendXStringXML(addRV, it.img.alt)
				}
				addRV = append(addRV, `</v>`...)
			}
			addRV = append(addRV, `</rv>`...)
			addRel = append(addRel, `<rel r:id="`...)
			addRel = append(addRel, rid...)
			addRel = append(addRel, `"/>`...)
			continue
		}
		sIdx := ensureFieldStruct(it.field.typeName, it.field.keys, it.field.keyTypes)
		addRV = append(addRV, `<rv s="`...)
		addRV = strconv.AppendInt(addRV, int64(sIdx), 10)
		addRV = append(addRV, `">`...)
		for _, v := range it.field.vals {
			addRV = append(addRV, `<v>`...)
			addRV = xlsxAppendXStringXML(addRV, v)
			addRV = append(addRV, `</v>`...)
		}
		addRV = append(addRV, `</rv>`...)
	}
	var finalRV []byte
	if len(orig.richValXML) == 0 {
		var rvBuf []byte
		rvBuf = append(rvBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><rvData xmlns="`+xlsxNSRichData+`" count="`...)
		rvBuf = strconv.AppendInt(rvBuf, int64(len(items)), 10)
		rvBuf = append(rvBuf, `">`...)
		rvBuf = append(rvBuf, addRV...)
		rvBuf = append(rvBuf, `</rvData>`...)
		finalRV = rvBuf
	} else {
		finalRV = []byte(xlsxStreamMergeXMLSection(string(orig.richValXML), "rvData", addRV, orig.richValCount+len(items), nil, "rvData"))
	}
	var finalRel []byte
	if len(addRel) > 0 {
		if len(orig.richRelXML) == 0 {
			var relBuf []byte
			relBuf = append(relBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><richValueRels xmlns="`+xlsxNSRichData2+`" xmlns:r="`+xlsxNSRels+`">`...)
			relBuf = append(relBuf, addRel...)
			relBuf = append(relBuf, `</richValueRels>`...)
			finalRel = relBuf
		} else {
			finalRel = []byte(xlsxStreamMergeXMLSection(string(orig.richRelXML), "richValueRels", addRel, -1, nil, "richValueRels"))
		}
	} else if len(orig.richRelXML) > 0 {
		finalRel = orig.richRelXML
	}
	return []byte(finalStruct), finalRV, finalRel, newRIDs, newImgTargets
}

// xlsxBuildRichDataParts 生成Place in Cell内嵌图片所需的rdrichvaluestructure、rdrichvalue与richValueRel三个XML部件
// 入参: items 待写入的单元格内嵌图片条目切片
// 返回: []byte 富值结构定义XML, []byte 富值数据XML, []byte 富值媒体关系XML
func xlsxBuildRichDataParts(items []xlsxRichImageWriteItem) (structXML, rvXML, relXML []byte) {
	mixed := make([]xlsxRichValueWriteItem, len(items))
	for i, it := range items {
		mixed[i] = xlsxRichValueWriteItem{img: it}
	}
	structXML, rvXML, relXML, _ = xlsxBuildRichDataPartsFull(mixed)
	return structXML, rvXML, relXML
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

// xlsxMergeFeaturePropertyBagXML 将复选框属性袋增量合并至源模板featurePropertyBag.xml中并返回复选框对应的XFControls袋索引
// 入参: origXML 源模板featurePropertyBag.xml原始字节
// 返回: []byte 合并后的featurePropertyBag.xml字节, int 供styles.xml xfControls引用的0基袋索引
func xlsxMergeFeaturePropertyBagXML(origXML []byte) ([]byte, int) {
	if len(origXML) == 0 {
		return xlsxBuildFeaturePropertyBagXML(), 1
	}
	type xfCtrlBagRef struct {
		bagIdx   int
		targetID int
	}
	sc := newXMLScanner(origXML)
	bagCount := 0
	checkboxBagIdx := -1
	var xfCtrlRefs []xfCtrlBagRef
	inBag := false
	curIdx := -1
	curType := ""
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("bag") {
				curIdx = bagCount
				bagCount++
				curType = strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
				if curType == "checkbox" && checkboxBagIdx < 0 {
					checkboxBagIdx = curIdx
				}
				if sc.kind == xmlStart {
					inBag = true
				}
			} else if inBag && curType == "xfcontrols" && sc.isLocal("bagId") {
				if strings.EqualFold(strings.TrimSpace(sc.attrValue("k")), "CellControl") {
					txt := ""
					if sc.kind == xmlStart {
						txt = strings.TrimSpace(sc.readElementText())
					}
					if v, err := strconv.Atoi(txt); err == nil && v >= 0 {
						xfCtrlRefs = append(xfCtrlRefs, xfCtrlBagRef{bagIdx: curIdx, targetID: v})
					}
				}
			}
		case xmlEnd:
			if inBag && sc.isLocal("bag") {
				inBag = false
				curType = ""
			}
		}
	}
	if checkboxBagIdx >= 0 {
		for _, ref := range xfCtrlRefs {
			if ref.targetID == checkboxBagIdx {
				return origXML, ref.bagIdx
			}
		}
	}
	xmlStr := string(origXML)
	os, oe, cs, ce, fullName, selfClose, found := xlsxStreamFindXMLElement(xmlStr, "FeaturePropertyBags")
	if !found {
		return xlsxBuildFeaturePropertyBagXML(), 1
	}
	pfx := ""
	if colon := strings.IndexByte(fullName, ':'); colon > 0 {
		pfx = fullName[:colon+1]
	}
	var addBuf strings.Builder
	cbIdx := checkboxBagIdx
	if cbIdx < 0 {
		cbIdx = bagCount
		bagCount++
		addBuf.WriteByte('<')
		addBuf.WriteString(pfx)
		addBuf.WriteString(`bag type="Checkbox"/>`)
	}
	xfIdx := bagCount
	addBuf.WriteByte('<')
	addBuf.WriteString(pfx)
	addBuf.WriteString(`bag type="XFControls"><`)
	addBuf.WriteString(pfx)
	addBuf.WriteString(`bagId k="CellControl">`)
	addBuf.WriteString(strconv.Itoa(cbIdx))
	addBuf.WriteString(`</`)
	addBuf.WriteString(pfx)
	addBuf.WriteString(`bagId></`)
	addBuf.WriteString(pfx)
	addBuf.WriteString(`bag>`)
	if selfClose {
		openTag := strings.TrimSuffix(strings.TrimSpace(xmlStr[os:oe]), "/>") + ">"
		merged := xmlStr[:os] + openTag + addBuf.String() + "</" + fullName + ">" + xmlStr[ce:]
		return []byte(merged), xfIdx
	}
	merged := xmlStr[:cs] + addBuf.String() + xmlStr[cs:]
	return []byte(merged), xfIdx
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

// xlsxAppendDXFBodyXML 将ConditionalFormatStyle序列化为指定标签名（如dxf或x14:dxf）的差分样式XML节点
// 入参: buf 目标字节缓冲, tag 外层XML元素名, d 差分样式定义
// 返回: []byte 追加差分样式XML后的字节切片
func xlsxAppendDXFBodyXML(buf []byte, tag string, d ConditionalFormatStyle) []byte {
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
		if isFiniteFloat(d.FontSize) && d.FontSize > 0 {
			buf = append(buf, `<sz val="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxClampFontSize(d.FontSize, xlsxDefaultFontSizePt), 1)...)
			buf = append(buf, `"/>`...)
		}
		if d.FontColor != nil {
			buf = append(buf, `<color rgb="`...)
			buf = xlsxAppendColorARGBHex(buf, *d.FontColor)
			buf = append(buf, `"/>`...)
		}
		if d.FontFamily != "" {
			buf = append(buf, `<name val="`...)
			buf = appendXMLEscaped(buf, d.FontFamily)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</font>`...)
	}
	if d.NumberFormat != "" {
		buf = append(buf, `<numFmt numFmtId="0" formatCode="`...)
		buf = xlsxAppendXStringXML(buf, d.NumberFormat)
		buf = append(buf, `"/>`...)
	}
	if d.GradientFill != nil && len(d.GradientFill.Stops) > 0 {
		g := d.GradientFill
		buf = append(buf, `<fill><gradientFill`...)
		if strings.EqualFold(g.Type, "path") {
			buf = append(buf, ` type="path" left="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Left, 0), 4)...)
			buf = append(buf, `" right="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Right, 0), 4)...)
			buf = append(buf, `" top="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Top, 0), 4)...)
			buf = append(buf, `" bottom="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Bottom, 0), 4)...)
			buf = append(buf, '"')
		} else if isFiniteFloat(g.Degree) && g.Degree != 0 {
			buf = append(buf, ` degree="`...)
			buf = append(buf, xlsxFormatFloatTrim(g.Degree, 2)...)
			buf = append(buf, '"')
		}
		buf = append(buf, '>')
		for _, st := range g.Stops {
			buf = append(buf, `<stop position="`...)
			buf = append(buf, xlsxFormatFloatTrim(clamp01(st.Offset), 4)...)
			buf = append(buf, `"><color rgb="`...)
			buf = xlsxAppendColorARGBHex(buf, st.Color)
			buf = append(buf, `"/></stop>`...)
		}
		buf = append(buf, `</gradientFill></fill>`...)
	} else if d.FillColor != nil || d.FillBackgroundColor != nil || d.FillPattern != "" {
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
				solidClr = d.FillBackgroundColor
			}
			if solidClr != nil {
				buf = append(buf, `<bgColor rgb="`...)
				buf = xlsxAppendColorARGBHex(buf, *solidClr)
				buf = append(buf, `"/>`...)
			}
		} else {
			if d.FillColor != nil {
				buf = append(buf, `<fgColor rgb="`...)
				buf = xlsxAppendColorARGBHex(buf, *d.FillColor)
				buf = append(buf, `"/>`...)
			}
			if d.FillBackgroundColor != nil {
				buf = append(buf, `<bgColor rgb="`...)
				buf = xlsxAppendColorARGBHex(buf, *d.FillBackgroundColor)
				buf = append(buf, `"/>`...)
			}
		}
		buf = append(buf, `</patternFill></fill>`...)
	}
	hasBdr := d.Borders[0] != nil || d.Borders[1] != nil || d.Borders[2] != nil || d.Borders[3] != nil || d.InsideH != nil || d.InsideV != nil
	if hasBdr {
		buf = append(buf, `<border>`...)
		appendDxfBorderSide := func(sTag string, bd *CellBorder) {
			if bd == nil || bd.Style == "" {
				return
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
		for i, si := range sideOrder {
			appendDxfBorderSide(sideTags[i], d.Borders[si])
		}
		appendDxfBorderSide("vertical", d.InsideV)
		appendDxfBorderSide("horizontal", d.InsideH)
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
		buf = append(buf, `</sheetNames>`...)
	}
	if len(el.DefinedNames) > 0 {
		buf = append(buf, `<definedNames>`...)
		for _, dn := range el.DefinedNames {
			if dn.Name == "" {
				continue
			}
			buf = append(buf, `<definedName name="`...)
			buf = xlsxAppendXStringXML(buf, dn.Name)
			buf = append(buf, '"')
			if dn.RefersTo != "" {
				buf = append(buf, ` refersTo="`...)
				buf = xlsxAppendXStringXML(buf, dn.RefersTo)
				buf = append(buf, '"')
			}
			if dn.HasSheetID && dn.SheetID >= 0 {
				buf = append(buf, ` sheetId="`...)
				buf = strconv.AppendInt(buf, int64(dn.SheetID), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</definedNames>`...)
	}
	if len(el.Sheets) > 0 {
		buf = append(buf, `<sheetDataSet>`...)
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
						rawNum := strings.TrimSpace(cell.Raw)
						if fv, perr := strconv.ParseFloat(rawNum, 64); perr == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
							buf = append(buf, `><v>`...)
							buf = appendXMLEscaped(buf, rawNum)
							buf = append(buf, `</v></cell>`...)
						} else if rawNum != "" {
							buf = append(buf, ` t="e"><v>#NUM!</v></cell>`...)
						} else {
							buf = append(buf, `/>`...)
						}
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

// xlsxPivotMakeSharedVal 按统一规则将单元格或文本项规范化为透视表共享项结构与大小写/数值格式一致的去重键
// 入参: text 显示文本, raw 原始值文本, cellType 单元格值类型, explicitKind 显式共享项类型码, isEmpty 是否为空值, date1904 是否启用1904日期历法
// 返回: xlsxPivotSharedVal 规范化共享项值, string 唯一规范化去重键
func xlsxPivotMakeSharedVal(text, raw string, cellType CellValueType, explicitKind string, isEmpty bool, date1904 bool) (xlsxPivotSharedVal, string) {
	trimTxt := strings.TrimSpace(text)
	trimRaw := strings.TrimSpace(raw)
	ek := strings.ToLower(strings.TrimSpace(explicitKind))
	if ek == "m" || (ek == "" && (isEmpty || (trimTxt == "" && trimRaw == ""))) {
		return xlsxPivotSharedVal{kind: "m", empty: true}, "m:"
	}
	if ek == "b" || (ek == "" && cellType == CellBool) {
		bv := parseXMLBoolAttr(trimRaw) || strings.EqualFold(trimTxt, "true")
		if bv {
			return xlsxPivotSharedVal{kind: "b", boolV: true, str: "TRUE"}, "b:1"
		}
		return xlsxPivotSharedVal{kind: "b", boolV: false, str: "FALSE"}, "b:0"
	}
	if ek == "e" || (ek == "" && cellType == CellError) {
		ev := trimRaw
		if ev == "" {
			ev = trimTxt
		}
		if ev == "" {
			ev = "#VALUE!"
		}
		return xlsxPivotSharedVal{kind: "e", str: ev}, "e:" + strings.ToUpper(ev)
	}
	if ek == "d" || (ek == "" && cellType == CellDate) {
		isoStr := trimRaw
		if fv, err := strconv.ParseFloat(isoStr, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			tm := xlsxSerialToTime(fv, date1904)
			isoStr = tm.Format("2006-01-02T15:04:05")
		} else if tm, ok := xlsxParseTimelineDateStr(isoStr); ok {
			isoStr = tm.Format("2006-01-02T15:04:05")
		} else if tm, ok := xlsxParseTimelineDateStr(trimTxt); ok {
			isoStr = tm.Format("2006-01-02T15:04:05")
		}
		if isoStr != "" {
			return xlsxPivotSharedVal{kind: "d", str: isoStr}, "d:" + isoStr
		}
	}
	if ek == "n" || (ek == "" && cellType == CellNumber) {
		cand := trimRaw
		if cand == "" {
			cand = trimTxt
		}
		if fv, err := strconv.ParseFloat(cand, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			norm := strconv.FormatFloat(fv, 'g', 15, 64)
			disp := trimTxt
			if disp == "" {
				disp = norm
			}
			return xlsxPivotSharedVal{kind: "n", num: fv, str: disp}, "n:" + norm
		}
	}
	txt := trimTxt
	if txt == "" {
		txt = trimRaw
	}
	if txt == "" {
		return xlsxPivotSharedVal{kind: "m", empty: true}, "m:"
	}
	return xlsxPivotSharedVal{kind: "s", str: txt}, "s:" + strings.ToLower(txt)
}

// xlsxPivotItemSharedVal 将透视字段Items中的单条文本项结合源单元格样本规范化为共享项值与去重键
// 入参: item 字段项文本, explicitKind 显式类型码, sample 源字段小写样本映射, date1904 是否启用1904日期历法
// 返回: xlsxPivotSharedVal 规范化共享项值, string 唯一规范化去重键
func xlsxPivotItemSharedVal(item, explicitKind string, sample map[string]Cell, date1904 bool) (xlsxPivotSharedVal, string) {
	trimmed := strings.TrimSpace(item)
	ek := strings.ToLower(strings.TrimSpace(explicitKind))
	if sample != nil {
		if scCell, okS := sample[strings.ToLower(trimmed)]; okS {
			isEmp := scCell.Type == CellEmpty && strings.TrimSpace(scCell.Text) == "" && strings.TrimSpace(scCell.Raw) == ""
			sv, key := xlsxPivotMakeSharedVal(scCell.Text, scCell.Raw, scCell.Type, "", isEmp, date1904)
			if ek == "" || sv.kind == ek {
				return sv, key
			}
		}
	}
	ct := CellString
	if ek == "" {
		if trimmed == "" {
			ct = CellEmpty
		} else if strings.EqualFold(trimmed, "true") || strings.EqualFold(trimmed, "false") {
			ct = CellBool
		} else if strings.HasPrefix(trimmed, "#") {
			ct = CellError
		} else if _, err := strconv.ParseFloat(trimmed, 64); err == nil {
			ct = CellNumber
		} else if _, okDt := xlsxParseTimelineDateStr(trimmed); okDt && strings.Contains(trimmed, "-") {
			ct = CellDate
		}
	}
	return xlsxPivotMakeSharedVal(item, item, ct, ek, trimmed == "", date1904)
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
	date1904 := wb != nil && wb.Date1904
	srcSample := make([]map[string]Cell, calcOffset)
	if hasSrc && srcSheet != nil && srcRng.EndRow > srcRng.StartRow {
		srcCols := srcRng.EndCol - srcRng.StartCol + 1
		lim := min(calcOffset, srcCols)
		for fi := 0; fi < lim; fi++ {
			sm := make(map[string]Cell)
			for r := srcRng.StartRow + 1; r <= srcRng.EndRow; r++ {
				cell := srcSheet.Cell(r, srcRng.StartCol+fi)
				txt := strings.TrimSpace(cell.Text)
				raw := strings.TrimSpace(cell.Raw)
				if txt == "" {
					txt = raw
				}
				low := strings.ToLower(txt)
				if _, ok := sm[low]; !ok {
					sm[low] = cell
				}
				if raw != "" {
					lowRaw := strings.ToLower(raw)
					if _, ok := sm[lowRaw]; !ok {
						sm[lowRaw] = cell
					}
				}
			}
			srcSample[fi] = sm
		}
	}
	fieldNames := make([]string, nFields)
	fieldItems := make([][]xlsxPivotSharedVal, nFields)
	fieldItemIdx := make([]map[string]int, nFields)
	origToNewIdx := make([][]int, nFields)
	hasItemRemap := false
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
		if fi < len(pt.Fields) && fi < calcOffset {
			origToNewIdx[fi] = make([]int, len(pt.Fields[fi].Items))
			for ii, it := range pt.Fields[fi].Items {
				ek := ""
				if ii < len(pt.Fields[fi].ItemTypes) {
					ek = pt.Fields[fi].ItemTypes[ii]
				}
				sv, key := xlsxPivotItemSharedVal(it, ek, srcSample[fi], date1904)
				if mapped, exists := fieldItemIdx[fi][key]; exists {
					origToNewIdx[fi][ii] = mapped
					hasItemRemap = true
				} else {
					newIdx := len(fieldItems[fi])
					fieldItemIdx[fi][key] = newIdx
					fieldItems[fi] = append(fieldItems[fi], sv)
					origToNewIdx[fi][ii] = newIdx
					if newIdx != ii {
						hasItemRemap = true
					}
				}
			}
		}
	}
	var records [][]int
	if hasSrc && srcSheet != nil && srcRng.EndRow > srcRng.StartRow {
		srcCols := srcRng.EndCol - srcRng.StartCol + 1
		for r := srcRng.StartRow + 1; r <= srcRng.EndRow; r++ {
			rec := make([]int, calcOffset)
			for fi := 0; fi < calcOffset; fi++ {
				var sv xlsxPivotSharedVal
				var key string
				if fi < srcCols {
					cell := srcSheet.Cell(r, srcRng.StartCol+fi)
					isEmpty := cell.Type == CellEmpty && strings.TrimSpace(cell.Text) == "" && strings.TrimSpace(cell.Raw) == ""
					sv, key = xlsxPivotMakeSharedVal(cell.Text, cell.Raw, cell.Type, "", isEmpty, date1904)
				} else {
					sv, key = xlsxPivotMakeSharedVal("", "", CellEmpty, "", true, date1904)
				}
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
	calcItemShareIdx := make([]int, len(pt.CalculatedItems))
	for ciIdx, ci := range pt.CalculatedItems {
		calcItemShareIdx[ciIdx] = -1
		fldIdx := ci.FieldIndex
		if fldIdx < 0 && ci.Field != "" {
			for fi, fn := range fieldNames {
				if strings.EqualFold(fn, ci.Field) {
					fldIdx = fi
					break
				}
			}
		}
		if fldIdx < 0 || fldIdx >= calcOffset {
			continue
		}
		itemName, _ := xlsxSplitCalcItemFormula(ci.Name, ci.Formula)
		if itemName == "" {
			continue
		}
		sv, key := xlsxPivotItemSharedVal(itemName, "s", nil, date1904)
		if idx, exists := fieldItemIdx[fldIdx][key]; exists {
			calcItemShareIdx[ciIdx] = idx
		} else {
			newIdx := len(fieldItems[fldIdx])
			fieldItemIdx[fldIdx][key] = newIdx
			fieldItems[fldIdx] = append(fieldItems[fldIdx], sv)
			calcItemShareIdx[ciIdx] = newIdx
		}
	}
	fieldLabels := make(map[string][]string, nFields)
	for fi := 0; fi < nFields; fi++ {
		lbls := make([]string, len(fieldItems[fi]))
		for ii, sv := range fieldItems[fi] {
			if sv.empty {
				lbls[ii] = ""
			} else if sv.kind == "n" {
				lbls[ii] = strconv.FormatFloat(sv.num, 'g', 15, 64)
			} else {
				lbls[ii] = sv.str
			}
		}
		fieldLabels[strings.ToLower(fieldNames[fi])] = lbls
	}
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
		dataFieldSet[df.FieldIndex] = true
	}
	calcItemFieldSet := make(map[int]bool, len(pt.CalculatedItems))
	for _, ci := range pt.CalculatedItems {
		fldIdx := ci.FieldIndex
		if fldIdx < 0 && ci.Field != "" {
			for fi, fn := range fieldNames {
				if strings.EqualFold(fn, ci.Field) {
					fldIdx = fi
					break
				}
			}
		}
		if fldIdx >= 0 && fldIdx < nFields {
			calcItemFieldSet[fldIdx] = true
		}
	}
	inlineNumField := make([]bool, nFields)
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
			if cf.NumberFormat != "" && sb != nil {
				nfID = sb.addNumFmt(cf.NumberFormat)
			}
			defBuf = append(defBuf, `" numFmtId="`...)
			defBuf = strconv.AppendInt(defBuf, int64(nfID), 10)
			defBuf = append(defBuf, `" formula="`...)
			defBuf = xlsxAppendXStringXML(defBuf, cf.Formula)
			defBuf = append(defBuf, `" databaseField="0"/>`...)
			continue
		}
		hasStr, hasNum, hasDate, hasBool, hasErr, hasBlank := false, false, false, false, false, false
		allInt := true
		minVal, maxVal := 0.0, 0.0
		hasFinite := false
		for _, sv := range fieldItems[fi] {
			switch sv.kind {
			case "m":
				hasBlank = true
			case "n":
				hasNum = true
				if isFiniteFloat(sv.num) {
					if !hasFinite {
						minVal, maxVal, hasFinite = sv.num, sv.num, true
					} else {
						if sv.num < minVal {
							minVal = sv.num
						}
						if sv.num > maxVal {
							maxVal = sv.num
						}
					}
					if math.Trunc(sv.num) != sv.num {
						allInt = false
					}
				} else {
					allInt = false
				}
			case "d":
				hasDate = true
			case "b":
				hasBool = true
			case "e":
				hasErr = true
			default:
				hasStr = true
			}
		}
		isAxisField := rowFieldSet[fi] || colFieldSet[fi] || pageFieldSet[fi]
		if fi < len(pt.Fields) {
			switch strings.ToLower(strings.TrimSpace(pt.Fields[fi].Axis)) {
			case "row", "axisrow", "col", "column", "axiscol", "page", "axispage":
				isAxisField = true
			}
		}
		hasGrouping := fi < len(pt.Fields) && pt.Fields[fi].Grouping != nil
		useInlineNum := !isAxisField && !hasGrouping && !calcItemFieldSet[fi] && hasNum && hasFinite && !hasStr && !hasDate && !hasBool && !hasErr && len(records) > 0
		inlineNumField[fi] = useInlineNum
		defBuf = append(defBuf, `" numFmtId="0"><sharedItems`...)
		if useInlineNum {
			defBuf = append(defBuf, ` containsSemiMixedTypes="0"`...)
			if hasBlank {
				defBuf = append(defBuf, ` containsBlank="1"`...)
			}
			defBuf = append(defBuf, ` containsString="0" containsNumber="1"`...)
			if allInt {
				defBuf = append(defBuf, ` containsInteger="1"`...)
			}
			defBuf = append(defBuf, ` minValue="`...)
			defBuf = append(defBuf, strconv.FormatFloat(minVal, 'g', 15, 64)...)
			defBuf = append(defBuf, `" maxValue="`...)
			defBuf = append(defBuf, strconv.FormatFloat(maxVal, 'g', 15, 64)...)
			defBuf = append(defBuf, `"/>`...)
		} else {
			if hasBlank {
				defBuf = append(defBuf, ` containsBlank="1"`...)
			}
			if hasDate {
				defBuf = append(defBuf, ` containsDate="1"`...)
			}
			if hasNum {
				defBuf = append(defBuf, ` containsNumber="1"`...)
			}
			if !hasStr && (hasNum || hasDate || hasBool || hasErr) {
				defBuf = append(defBuf, ` containsString="0"`...)
			}
			if hasStr && (hasNum || hasDate || hasBool || hasErr) {
				defBuf = append(defBuf, ` containsMixedTypes="1"`...)
			}
			defBuf = append(defBuf, ` count="`...)
			defBuf = strconv.AppendInt(defBuf, int64(len(fieldItems[fi])), 10)
			defBuf = append(defBuf, `">`...)
			for _, sv := range fieldItems[fi] {
				switch sv.kind {
				case "m":
					defBuf = append(defBuf, `<m/>`...)
				case "n":
					if !isFiniteFloat(sv.num) {
						defBuf = append(defBuf, `<m/>`...)
					} else {
						defBuf = append(defBuf, `<n v="`...)
						defBuf = append(defBuf, strconv.FormatFloat(sv.num, 'g', 15, 64)...)
						defBuf = append(defBuf, `"/>`...)
					}
				case "d":
					defBuf = append(defBuf, `<d v="`...)
					defBuf = appendXMLEscaped(defBuf, sv.str)
					defBuf = append(defBuf, `"/>`...)
				case "b":
					if sv.boolV {
						defBuf = append(defBuf, `<b v="1"/>`...)
					} else {
						defBuf = append(defBuf, `<b v="0"/>`...)
					}
				case "e":
					defBuf = append(defBuf, `<e v="`...)
					defBuf = appendXMLEscaped(defBuf, sv.str)
					defBuf = append(defBuf, `"/>`...)
				default:
					defBuf = append(defBuf, `<s v="`...)
					defBuf = xlsxAppendXStringXML(defBuf, sv.str)
					defBuf = append(defBuf, `"/>`...)
				}
			}
			defBuf = append(defBuf, `</sharedItems>`...)
		}
		if fi < len(pt.Fields) && pt.Fields[fi].Grouping != nil {
			g := pt.Fields[fi].Grouping
			defBuf = append(defBuf, `<fieldGroup><rangePr`...)
			if g.GroupBy != "" {
				defBuf = append(defBuf, ` groupBy="`...)
				defBuf = appendXMLEscaped(defBuf, g.GroupBy)
				defBuf = append(defBuf, '"')
			}
			if g.StartDate != "" {
				defBuf = append(defBuf, ` autoStart="0" startDate="`...)
				defBuf = appendXMLEscaped(defBuf, g.StartDate)
				defBuf = append(defBuf, '"')
			} else if g.HasStart && isFiniteFloat(g.StartNum) {
				defBuf = append(defBuf, ` autoStart="0" startNum="`...)
				defBuf = append(defBuf, strconv.FormatFloat(g.StartNum, 'g', 15, 64)...)
				defBuf = append(defBuf, '"')
			}
			if g.EndDate != "" {
				defBuf = append(defBuf, ` autoEnd="0" endDate="`...)
				defBuf = appendXMLEscaped(defBuf, g.EndDate)
				defBuf = append(defBuf, '"')
			} else if g.HasEnd && isFiniteFloat(g.EndNum) {
				defBuf = append(defBuf, ` autoEnd="0" endNum="`...)
				defBuf = append(defBuf, strconv.FormatFloat(g.EndNum, 'g', 15, 64)...)
				defBuf = append(defBuf, '"')
			}
			if g.Interval > 0 && isFiniteFloat(g.Interval) {
				defBuf = append(defBuf, ` groupInterval="`...)
				defBuf = append(defBuf, strconv.FormatFloat(g.Interval, 'g', 15, 64)...)
				defBuf = append(defBuf, '"')
			}
			defBuf = append(defBuf, `/></fieldGroup>`...)
		}
		defBuf = append(defBuf, `</cacheField>`...)
	}
	defBuf = append(defBuf, `</cacheFields>`...)
	if len(pt.CalculatedItems) > 0 {
		defBuf = append(defBuf, `<calculatedItems count="`...)
		defBuf = strconv.AppendInt(defBuf, int64(len(pt.CalculatedItems)), 10)
		defBuf = append(defBuf, `">`...)
		for ciIdx, ci := range pt.CalculatedItems {
			fldIdx := ci.FieldIndex
			if fldIdx < 0 && ci.Field != "" {
				for fi, fn := range fieldNames {
					if strings.EqualFold(fn, ci.Field) {
						fldIdx = fi
						break
					}
				}
			}
			if fldIdx < 0 {
				fldIdx = 0
			}
			defBuf = append(defBuf, `<calculatedItem field="`...)
			defBuf = strconv.AppendInt(defBuf, int64(fldIdx), 10)
			defBuf = append(defBuf, `" formula="`...)
			defBuf = xlsxAppendXStringXML(defBuf, ci.Formula)
			defBuf = append(defBuf, `"><pivotArea><references count="1"><reference field="`...)
			defBuf = strconv.AppendInt(defBuf, int64(fldIdx), 10)
			if ciIdx < len(calcItemShareIdx) && calcItemShareIdx[ciIdx] >= 0 {
				defBuf = append(defBuf, `" count="1"><x v="`...)
				defBuf = strconv.AppendInt(defBuf, int64(calcItemShareIdx[ciIdx]), 10)
				defBuf = append(defBuf, `"/></reference>`...)
			} else {
				defBuf = append(defBuf, `"/>`...)
			}
			defBuf = append(defBuf, `</references></pivotArea></calculatedItem>`...)
		}
		defBuf = append(defBuf, `</calculatedItems>`...)
	}
	defBuf = append(defBuf, `</pivotCacheDefinition>`...)
	var recBuf []byte
	recBuf = append(recBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	recBuf = append(recBuf, `<pivotCacheRecords xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`" count="`...)
	recBuf = strconv.AppendInt(recBuf, int64(len(records)), 10)
	recBuf = append(recBuf, `">`...)
	for _, rec := range records {
		recBuf = append(recBuf, `<r>`...)
		for fi, idx := range rec {
			if fi < len(inlineNumField) && inlineNumField[fi] {
				if idx >= 0 && idx < len(fieldItems[fi]) && fieldItems[fi][idx].kind == "n" && isFiniteFloat(fieldItems[fi][idx].num) {
					recBuf = append(recBuf, `<n v="`...)
					recBuf = append(recBuf, strconv.FormatFloat(fieldItems[fi][idx].num, 'g', 15, 64)...)
					recBuf = append(recBuf, `"/>`...)
				} else {
					recBuf = append(recBuf, `<m/>`...)
				}
				continue
			}
			recBuf = append(recBuf, `<x v="`...)
			recBuf = strconv.AppendInt(recBuf, int64(idx), 10)
			recBuf = append(recBuf, `"/>`...)
		}
		recBuf = append(recBuf, `</r>`...)
	}
	recBuf = append(recBuf, `</pivotCacheRecords>`...)
	ptName := pt.Name
	if ptName == "" {
		ptName = "PivotTable" + strconv.Itoa(cacheID)
	}
	loc := pt.Location
	if loc.EndRow < loc.StartRow {
		loc.EndRow = loc.StartRow
	}
	if loc.EndCol < loc.StartCol {
		loc.EndCol = loc.StartCol
	}
	rowFieldsOut := append([]int(nil), pt.RowFields...)
	colFieldsOut := append([]int(nil), pt.ColFields...)
	if len(pt.DataFields) >= 2 && !hasValuesAxis {
		if pt.DataOnRows {
			rowFieldsOut = append(rowFieldsOut, -2)
		} else {
			colFieldsOut = append(colFieldsOut, -2)
		}
	}
	firstHeaderRow := pt.FirstHeaderRow
	if firstHeaderRow <= 0 {
		firstHeaderRow = 1
	}
	firstDataRow := pt.FirstDataRow
	if firstDataRow <= 0 {
		firstDataRow = 1
		if len(colFieldsOut) > 0 {
			firstDataRow = 2
		}
	}
	firstDataCol := pt.FirstDataCol
	if firstDataCol <= 0 {
		firstDataCol = 1
	}
	var ptBuf []byte
	ptBuf = append(ptBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	ptBuf = append(ptBuf, `<pivotTableDefinition xmlns="`+xlsxNSMain+`" name="`...)
	ptBuf = xlsxAppendXStringXML(ptBuf, ptName)
	ptBuf = append(ptBuf, `" cacheId="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(cacheID), 10)
	ptBuf = append(ptBuf, `" dataCaption="Values" updatedVersion="6" createdVersion="6"`...)
	if pt.DataOnRows {
		ptBuf = append(ptBuf, ` dataOnRows="1"`...)
	}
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
	ptBuf = append(ptBuf, `" firstHeaderRow="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(firstHeaderRow), 10)
	ptBuf = append(ptBuf, `" firstDataRow="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(firstDataRow), 10)
	ptBuf = append(ptBuf, `" firstDataCol="`...)
	ptBuf = strconv.AppendInt(ptBuf, int64(firstDataCol), 10)
	ptBuf = append(ptBuf, `"/><pivotFields count="`...)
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
		for _, subFn := range pf.Subtotals {
			switch strings.ToLower(strings.TrimSpace(subFn)) {
			case "sum":
				ptBuf = append(ptBuf, ` sumSubtotal="1"`...)
			case "counta":
				ptBuf = append(ptBuf, ` countASubtotal="1"`...)
			case "avg", "average":
				ptBuf = append(ptBuf, ` avgSubtotal="1"`...)
			case "max":
				ptBuf = append(ptBuf, ` maxSubtotal="1"`...)
			case "min":
				ptBuf = append(ptBuf, ` minSubtotal="1"`...)
			case "product":
				ptBuf = append(ptBuf, ` productSubtotal="1"`...)
			case "count":
				ptBuf = append(ptBuf, ` countSubtotal="1"`...)
			case "stddev":
				ptBuf = append(ptBuf, ` stdDevSubtotal="1"`...)
			case "stddevp":
				ptBuf = append(ptBuf, ` stdDevPSubtotal="1"`...)
			case "var":
				ptBuf = append(ptBuf, ` varSubtotal="1"`...)
			case "varp":
				ptBuf = append(ptBuf, ` varPSubtotal="1"`...)
			}
		}
		multiPageSel := pt.PageFilterMultiValues[fi]
		if len(multiPageSel) > 0 {
			ptBuf = append(ptBuf, ` multipleItemSelectionAllowed="1"`...)
		}
		if pf.AutoShow {
			ptBuf = append(ptBuf, ` autoShow="1"`...)
		}
		ptBuf = append(ptBuf, ` showAll="0"`...)
		hasItems := axis != "" && axis != "axisValues"
		hasAutoSort := pf.SortByDataField != nil && *pf.SortByDataField >= 0 && (strings.EqualFold(pf.SortType, "ascending") || strings.EqualFold(pf.SortType, "descending"))
		hasExt := pf.RepeatItemLabels
		if hasItems || hasAutoSort || hasExt {
			ptBuf = append(ptBuf, '>')
			if hasItems {
				hiddenSet := make(map[string]bool, len(pf.HiddenItems))
				for _, hi := range pf.HiddenItems {
					hiddenSet[strings.ToLower(hi)] = true
				}
				collapsedSet := make(map[string]bool, len(pf.CollapsedItems))
				for _, ci := range pf.CollapsedItems {
					collapsedSet[strings.ToLower(ci)] = true
				}
				var multiAllow map[string]bool
				if len(multiPageSel) > 0 {
					multiAllow = make(map[string]bool, len(multiPageSel))
					for _, mv := range multiPageSel {
						multiAllow[strings.ToLower(mv)] = true
					}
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
					if sv.kind == "n" && label == "" {
						label = strconv.FormatFloat(sv.num, 'g', 15, 64)
					}
					isHid := hiddenSet[strings.ToLower(label)]
					if multiAllow != nil && !multiAllow[strings.ToLower(label)] {
						isHid = true
					}
					if isHid {
						ptBuf = append(ptBuf, ` h="1"`...)
					}
					if collapsedSet[strings.ToLower(label)] {
						ptBuf = append(ptBuf, ` sd="0"`...)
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
			if hasExt {
				ptBuf = append(ptBuf, `<extLst><ext uri="`+xlsxExtURIPivotField+`" xmlns:x14="`+xlsxNSX14+`"><x14:pivotField fillDownLabels="1"/></ext></extLst>`...)
			}
			ptBuf = append(ptBuf, `</pivotField>`...)
		} else {
			ptBuf = append(ptBuf, `/>`...)
		}
	}
	ptBuf = append(ptBuf, `</pivotFields>`...)
	appendAxisItems := func(tag string, items []PivotAxisItemMeta, axisFields []int) {
		if len(items) == 0 {
			return
		}
		hasPreCompressed := false
		for _, it := range items {
			if it.Repeat > 0 {
				hasPreCompressed = true
				break
			}
		}
		ptBuf = append(ptBuf, '<')
		ptBuf = append(ptBuf, tag...)
		ptBuf = append(ptBuf, ` count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(items)), 10)
		ptBuf = append(ptBuf, `">`...)
		var prevFull []int
		for _, it := range items {
			isGrand := strings.EqualFold(it.Type, "grand")
			isPlainData := it.Type == "" || strings.EqualFold(it.Type, "data")
			mapped := make([]int, 0, len(it.ItemIDs))
			for pos, xVal := range it.ItemIDs {
				mv := xVal
				if hasItemRemap && !isGrand {
					afPos := it.Repeat + pos
					if afPos >= 0 && afPos < len(axisFields) {
						fi := axisFields[afPos]
						if fi >= 0 && fi < len(origToNewIdx) {
							origLen := len(origToNewIdx[fi])
							if mv >= 0 && mv < origLen {
								mv = origToNewIdx[fi][mv]
							} else if mv == origLen {
								mv = len(fieldItems[fi])
							}
						}
					}
				}
				mapped = append(mapped, mv)
			}
			if isGrand && len(mapped) == 0 {
				mapped = []int{max(0, it.DataIndex)}
			}
			rep := it.Repeat
			emitIDs := mapped
			if !hasPreCompressed && isPlainData && len(axisFields) >= 2 && len(mapped) == len(axisFields) {
				if len(prevFull) == len(mapped) {
					common := 0
					for common < len(mapped)-1 && prevFull[common] == mapped[common] {
						common++
					}
					if common > 0 {
						rep = common
						emitIDs = mapped[common:]
					}
				}
				prevFull = mapped
			} else {
				prevFull = nil
			}
			ptBuf = append(ptBuf, `<i`...)
			if !isPlainData {
				ptBuf = append(ptBuf, ` t="`...)
				ptBuf = appendXMLEscaped(ptBuf, it.Type)
				ptBuf = append(ptBuf, '"')
			}
			if rep > 0 {
				ptBuf = append(ptBuf, ` r="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(rep), 10)
				ptBuf = append(ptBuf, '"')
			}
			if it.DataIndex > 0 {
				ptBuf = append(ptBuf, ` i="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(it.DataIndex), 10)
				ptBuf = append(ptBuf, '"')
			}
			if len(emitIDs) == 0 {
				ptBuf = append(ptBuf, `/>`...)
				continue
			}
			ptBuf = append(ptBuf, '>')
			for _, mv := range emitIDs {
				if mv == 0 {
					ptBuf = append(ptBuf, `<x/>`...)
				} else {
					ptBuf = append(ptBuf, `<x v="`...)
					ptBuf = strconv.AppendInt(ptBuf, int64(mv), 10)
					ptBuf = append(ptBuf, `"/>`...)
				}
			}
			ptBuf = append(ptBuf, `</i>`...)
		}
		ptBuf = append(ptBuf, `</`...)
		ptBuf = append(ptBuf, tag...)
		ptBuf = append(ptBuf, '>')
	}
	if len(rowFieldsOut) > 0 {
		ptBuf = append(ptBuf, `<rowFields count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(rowFieldsOut)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, rf := range rowFieldsOut {
			ptBuf = append(ptBuf, `<field x="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(rf), 10)
			ptBuf = append(ptBuf, `"/>`...)
		}
		ptBuf = append(ptBuf, `</rowFields>`...)
	}
	appendAxisItems("rowItems", pt.RowItems, rowFieldsOut)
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
	appendAxisItems("colItems", pt.ColItems, colFieldsOut)
	if len(pt.PageFields) > 0 {
		ptBuf = append(ptBuf, `<pageFields count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(pt.PageFields)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, pfIdx := range pt.PageFields {
			ptBuf = append(ptBuf, `<pageField fld="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(pfIdx), 10)
			ptBuf = append(ptBuf, `" hier="-1"`...)
			if len(pt.PageFilterMultiValues[pfIdx]) == 0 {
				if wantVal, ok := pt.PageFilterValues[pfIdx]; ok && pfIdx >= 0 && pfIdx < nFields {
					for ii, sv := range fieldItems[pfIdx] {
						lbl := sv.str
						if sv.kind == "n" && lbl == "" {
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
			ptBuf = strconv.AppendInt(ptBuf, int64(df.FieldIndex), 10)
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
			modeLow := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
			needsBaseField := df.hasBaseField || df.BaseField > 0 || modeLow == "difference" || modeLow == "percent" || modeLow == "percentdiff" || modeLow == "runtotal" || modeLow == "percentofparent" || modeLow == "percentofrunningtotal" || modeLow == "rankascending" || modeLow == "rankdescending"
			if needsBaseField && df.BaseField >= 0 {
				ptBuf = append(ptBuf, ` baseField="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(df.BaseField), 10)
				ptBuf = append(ptBuf, '"')
			}
			needsBaseItem := df.hasBaseItem || df.BaseItem != 0 || modeLow == "difference" || modeLow == "percent" || modeLow == "percentdiff"
			if needsBaseItem {
				encItem := df.BaseItem
				if encItem == -1 {
					encItem = 1048832
				} else if encItem == -2 {
					encItem = 1048833
				}
				if encItem >= 0 {
					ptBuf = append(ptBuf, ` baseItem="`...)
					ptBuf = strconv.AppendInt(ptBuf, int64(encItem), 10)
					ptBuf = append(ptBuf, '"')
				}
			}
			if df.NumberFormat != "" && sb != nil {
				nfID := sb.addNumFmt(df.NumberFormat)
				ptBuf = append(ptBuf, ` numFmtId="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(nfID), 10)
				ptBuf = append(ptBuf, '"')
			}
			ptBuf = append(ptBuf, `/>`...)
		}
		ptBuf = append(ptBuf, `</dataFields>`...)
	}
	appendPivotArea := func(ar PivotFormatRule) {
		ptBuf = append(ptBuf, `<pivotArea`...)
		if ar.Type != "" && !strings.EqualFold(ar.Type, "normal") {
			ptBuf = append(ptBuf, ` type="`...)
			ptBuf = appendXMLEscaped(ptBuf, ar.Type)
			ptBuf = append(ptBuf, '"')
		}
		if ar.DataOnly {
			ptBuf = append(ptBuf, ` dataOnly="1"`...)
		} else {
			ptBuf = append(ptBuf, ` dataOnly="0"`...)
		}
		if ar.LabelOnly {
			ptBuf = append(ptBuf, ` labelOnly="1"`...)
		}
		if ar.GrandRow {
			ptBuf = append(ptBuf, ` grandRow="1"`...)
		}
		if ar.GrandCol {
			ptBuf = append(ptBuf, ` grandCol="1"`...)
		}
		hasValidField := ar.HasField && (ar.Field >= 0 || ar.Field == -2 || int64(ar.Field) == 4294967294)
		var validItems []int
		for _, iv := range ar.ItemValues {
			if iv >= 0 {
				validItems = append(validItems, iv)
			}
		}
		if !hasValidField && len(validItems) == 0 {
			ptBuf = append(ptBuf, `/>`...)
			return
		}
		ptBuf = append(ptBuf, `><references count="1"><reference`...)
		if hasValidField {
			ptBuf = append(ptBuf, ` field="`...)
			if ar.Field == -2 || int64(ar.Field) == 4294967294 {
				ptBuf = append(ptBuf, `4294967294`...)
			} else {
				ptBuf = strconv.AppendInt(ptBuf, int64(ar.Field), 10)
			}
			ptBuf = append(ptBuf, '"')
		}
		if len(validItems) > 0 {
			ptBuf = append(ptBuf, ` count="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(len(validItems)), 10)
			ptBuf = append(ptBuf, `">`...)
			for _, iv := range validItems {
				ptBuf = append(ptBuf, `<x v="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(iv), 10)
				ptBuf = append(ptBuf, `"/>`...)
			}
			ptBuf = append(ptBuf, `</reference>`...)
		} else {
			ptBuf = append(ptBuf, `/>`...)
		}
		ptBuf = append(ptBuf, `</references></pivotArea>`...)
	}
	if len(pt.Formats) > 0 {
		ptBuf = append(ptBuf, `<formats count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(pt.Formats)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, fm := range pt.Formats {
			ptBuf = append(ptBuf, `<format`...)
			if fm.Action != "" && !strings.EqualFold(fm.Action, "formatting") {
				ptBuf = append(ptBuf, ` action="`...)
				ptBuf = appendXMLEscaped(ptBuf, fm.Action)
				ptBuf = append(ptBuf, '"')
			}
			dxfID := -1
			if fm.DXFID >= 0 && sb != nil {
				if wb != nil && len(wb.srcDxfs) > 0 {
					if fm.DXFID < len(wb.srcDxfs) {
						dxfID = sb.addDXF(wb.srcDxfs[fm.DXFID])
					}
				} else if fm.DXFID < len(sb.dxfs) {
					dxfID = fm.DXFID
				}
			}
			if dxfID >= 0 {
				ptBuf = append(ptBuf, ` dxfId="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(dxfID), 10)
				ptBuf = append(ptBuf, '"')
			}
			ptBuf = append(ptBuf, '>')
			appendPivotArea(fm)
			ptBuf = append(ptBuf, `</format>`...)
		}
		ptBuf = append(ptBuf, `</formats>`...)
	}
	if len(pt.ConditionalFormats) > 0 {
		ptBuf = append(ptBuf, `<conditionalFormats count="`...)
		ptBuf = strconv.AppendInt(ptBuf, int64(len(pt.ConditionalFormats)), 10)
		ptBuf = append(ptBuf, `">`...)
		for _, cf := range pt.ConditionalFormats {
			ptBuf = append(ptBuf, `<conditionalFormat`...)
			if cf.Scope != "" {
				ptBuf = append(ptBuf, ` scope="`...)
				ptBuf = appendXMLEscaped(ptBuf, cf.Scope)
				ptBuf = append(ptBuf, '"')
			}
			if cf.Type != "" {
				ptBuf = append(ptBuf, ` type="`...)
				ptBuf = appendXMLEscaped(ptBuf, cf.Type)
				ptBuf = append(ptBuf, '"')
			}
			if cf.Priority > 0 {
				ptBuf = append(ptBuf, ` priority="`...)
				ptBuf = strconv.AppendInt(ptBuf, int64(cf.Priority), 10)
				ptBuf = append(ptBuf, '"')
			}
			ptBuf = append(ptBuf, `><pivotAreas count="`...)
			ptBuf = strconv.AppendInt(ptBuf, int64(len(cf.Areas)), 10)
			ptBuf = append(ptBuf, `">`...)
			for _, ar := range cf.Areas {
				appendPivotArea(ar)
			}
			ptBuf = append(ptBuf, `</pivotAreas></conditionalFormat>`...)
		}
		ptBuf = append(ptBuf, `</conditionalFormats>`...)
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
	ptBuf = append(ptBuf, `" showLastColumn="`...)
	if pt.ShowLastColumn {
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
				ptBuf = strconv.AppendInt(ptBuf, int64(max(0, flt.DataFieldIndex)), 10)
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
				ptBuf = strconv.AppendFloat(ptBuf, xlsxFiniteOr(flt.Value1, 0), 'g', 15, 64)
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
				ptBuf = strconv.AppendFloat(ptBuf, xlsxFiniteOr(flt.Value1, 0), 'g', 15, 64)
				ptBuf = append(ptBuf, `"/><customFilter operator="`...)
				ptBuf = append(ptBuf, op2...)
				ptBuf = append(ptBuf, `" val="`...)
				ptBuf = strconv.AppendFloat(ptBuf, xlsxFiniteOr(flt.Value2, 0), 'g', 15, 64)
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
					ptBuf = strconv.AppendFloat(ptBuf, xlsxFiniteOr(flt.Value1, 0), 'g', 15, 64)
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
	if pt.RepeatAllItemLabels {
		ptBuf = append(ptBuf, `<extLst><ext uri="`+xlsxExtURIPivotTableDef+`" xmlns:x14="`+xlsxNSX14+`"><x14:pivotTableDefinition fillDownLabelsDefault="1"/></ext></extLst>`...)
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
		name = "Slicer_" + strconv.Itoa(id)
	}
	cacheName := sl.CacheName
	if cacheName == "" {
		cacheName = "SlicerCache_" + strconv.Itoa(id)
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
	if sl.LockedPosition != nil {
		if *sl.LockedPosition {
			sBuf = append(sBuf, ` lockedPosition="1"`...)
		} else {
			sBuf = append(sBuf, ` lockedPosition="0"`...)
		}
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
// 入参: sl 切片器定义, id 切片器1基编号, pivotCacheID 关联非零透视缓存ID, sharedItems 对应透视缓存共享项顺序表, pivotTabIDs 透视表名至1基sheetId映射, tableID 关联结构化表格ID(表格切片器时>0), tableColID 结构化表格1基列号
// 返回: []byte 切片器缓存XML
func xlsxBuildSlicerCacheXML(sl SheetSlicer, id, pivotCacheID int, sharedItems []string, pivotTabIDs map[string]int, tableID, tableColID int) []byte {
	name := sl.Name
	if name == "" {
		name = "Slicer_" + strconv.Itoa(id)
	}
	cacheName := sl.CacheName
	if cacheName == "" {
		cacheName = "SlicerCache_" + strconv.Itoa(id)
	}
	caption := sl.Caption
	if caption == "" {
		caption = name
	}
	srcField := sl.SourceField
	if srcField == "" {
		srcField = caption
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
	if pivotCacheID > 0 {
		cBuf = append(cBuf, `<data><tabular pivotCacheId="`...)
		cBuf = strconv.AppendInt(cBuf, int64(pivotCacheID), 10)
		cBuf = append(cBuf, '"')
		if sl.SortOrder != "" {
			cBuf = append(cBuf, ` sortOrder="`...)
			cBuf = appendXMLEscaped(cBuf, sl.SortOrder)
			cBuf = append(cBuf, '"')
		}
		if sl.CrossFilter != "" {
			cBuf = append(cBuf, ` crossFilter="`...)
			cBuf = appendXMLEscaped(cBuf, sl.CrossFilter)
			cBuf = append(cBuf, '"')
		}
		cBuf = append(cBuf, `><items count="`...)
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
			if it.NoData {
				cBuf = append(cBuf, `" nd="1`...)
			}
			cBuf = append(cBuf, `"/>`...)
		}
		cBuf = append(cBuf, `</items></tabular></data>`...)
	}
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

// xlsxBuildTimelineParts 生成标准日程表部件xl/timelines/timelineN.xml与缓存部件xl/timelineCaches/timelineCacheN.xml
// 入参: tl 日程表定义, id 日程表1基编号, pivotTabIDs 透视表小写名称至1基sheetId映射
// 返回: []byte 日程表定义XML, []byte 日程表缓存XML
func xlsxBuildTimelineParts(tl SheetTimeline, id int, pivotTabIDs map[string]int) ([]byte, []byte) {
	name := tl.Name
	if name == "" {
		name = "Timeline_" + strconv.Itoa(id)
	}
	cacheName := tl.CacheName
	if cacheName == "" {
		cacheName = "TimelineCache_" + strconv.Itoa(id)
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
	if tl.ScrollPosition != "" {
		tBuf = append(tBuf, ` scrollPosition="`...)
		tBuf = appendXMLEscaped(tBuf, tl.ScrollPosition)
		tBuf = append(tBuf, '"')
	}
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
	cBuf = append(cBuf, `">`...)
	if len(tl.PivotNames) > 0 {
		cBuf = append(cBuf, `<pivotTables>`...)
		for _, pn := range tl.PivotNames {
			tabID := 1
			if pivotTabIDs != nil {
				if tid := pivotTabIDs[strings.ToLower(pn)]; tid > 0 {
					tabID = tid
				}
			}
			cBuf = append(cBuf, `<pivotTable tabId="`...)
			cBuf = strconv.AppendInt(cBuf, int64(tabID), 10)
			cBuf = append(cBuf, `" name="`...)
			cBuf = xlsxAppendXStringXML(cBuf, pn)
			cBuf = append(cBuf, `"/>`...)
		}
		cBuf = append(cBuf, `</pivotTables>`...)
	}
	cBuf = append(cBuf, `<state>`...)
	if tl.SelectionStart != "" || tl.SelectionEnd != "" {
		cBuf = append(cBuf, `<selection startDate="`...)
		cBuf = appendXMLEscaped(cBuf, tl.SelectionStart)
		cBuf = append(cBuf, `" endDate="`...)
		cBuf = appendXMLEscaped(cBuf, tl.SelectionEnd)
		cBuf = append(cBuf, `"/>`...)
	}
	if tl.BoundsStart != "" || tl.BoundsEnd != "" {
		cBuf = append(cBuf, `<bounds startDate="`...)
		cBuf = appendXMLEscaped(cBuf, tl.BoundsStart)
		cBuf = append(cBuf, `" endDate="`...)
		cBuf = appendXMLEscaped(cBuf, tl.BoundsEnd)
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
	if fc.Value != 0 {
		buf = append(buf, ` val="`...)
		buf = strconv.AppendInt(buf, int64(fc.Value), 10)
		buf = append(buf, '"')
	}
	if fc.DropLines > 0 {
		buf = append(buf, ` dropLines="`...)
		buf = strconv.AppendInt(buf, int64(fc.DropLines), 10)
		buf = append(buf, '"')
	}
	if fc.SelectedIndex >= 0 && (strings.EqualFold(fc.ObjectType, "Drop") || strings.EqualFold(fc.ObjectType, "List") || fc.SelectedIndex > 0) {
		buf = append(buf, ` sel="`...)
		buf = strconv.AppendInt(buf, int64(fc.SelectedIndex+1), 10)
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
// 返回: []xlsxPivotCacheWriteRef 原透视缓存列表(rid中临时存放相对目标), []string 原外部链接相对目标切片, error 扫描错误
func xlsxExtractOrigWorkbookRefs(pkg *opcPackage, wbPath string) ([]xlsxPivotCacheWriteRef, []string, error) {
	if pkg == nil || wbPath == "" {
		return nil, nil, nil
	}
	data, err := pkg.readPart(wbPath)
	if err != nil {
		return nil, nil, err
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
	if serr := sc.err(); serr != nil {
		return nil, nil, serr
	}
	return pcs, extTargets, nil
}

// xlsxBuildDrawingXML 生成符合SpreadsheetDrawing规范的工作表图片（支持SVG与PNG回退图并存）、矢量形状、连接线、组合容器、SmartArt、原生/ChartEx图表、切片器与日程表锚点XML
// 入参: images 锚定图片切片, imgRIDs 图片关系ID切片, shapes 锚定形状切片, charts 锚定图表切片, chartRIDs 图表关系ID切片, chartIsEx 对应ChartEx标志切片, chartFallbackRIDs ChartEx等价经典回退图表关系ID切片, slicers 锚定切片器切片, timelines 锚定日程表切片
// 返回: []byte 工作表绘图XML字节切片
func xlsxBuildDrawingXML(images []SheetImage, imgRIDs []xlsxDrawImageRIDs, shapes []SheetShape, charts []SheetChart, chartRIDs []string, chartIsEx []bool, chartFallbackRIDs []string, slicers []SheetSlicer, timelines []SheetTimeline) []byte {
	return xlsxBuildDrawingXMLWithHooks(images, imgRIDs, shapes, charts, chartRIDs, chartIsEx, chartFallbackRIDs, slicers, timelines, xlsxDrawingRelHooks{})
}

// xlsxBuildDrawingXMLWithHooks 生成工作表完整DrawingML XML并通过hooks动态分配形状图片画刷、SmartArt部件与超链接关系
// 入参: images 锚定图片切片, imgRIDs 图片关系ID切片, shapes 锚定形状切片, charts 锚定图表切片, chartRIDs 图表关系ID切片, chartIsEx 对应ChartEx标志切片, chartFallbackRIDs 回退图表关系ID切片, slicers 切片器切片, timelines 日程表切片, hooks 绘图关系回调集合
// 返回: []byte 工作表绘图XML字节切片
func xlsxBuildDrawingXMLWithHooks(images []SheetImage, imgRIDs []xlsxDrawImageRIDs, shapes []SheetShape, charts []SheetChart, chartRIDs []string, chartIsEx []bool, chartFallbackRIDs []string, slicers []SheetSlicer, timelines []SheetTimeline, hooks xlsxDrawingRelHooks) []byte {
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<xdr:wsDr xmlns:xdr="`+xlsxNSXdr+`" xmlns:a="`+xlsxNSA+`" xmlns:r="`+xlsxNSRels+`" xmlns:mc="`+nsMarkupCompat+`">`...)
	writeAnchorStart := func(abs, oneCell bool, editAs string, fCol, fRow int, fColOff, fRowOff float64, tCol, tRow int, tColOff, tRowOff, w, h, absX, absY float64) (string, int64, int64) {
		w = xlsxFinitePosOr(w, 1)
		h = xlsxFinitePosOr(h, 1)
		fColOff = xlsxFiniteOr(fColOff, 0)
		fRowOff = xlsxFiniteOr(fRowOff, 0)
		tColOff = xlsxFiniteOr(tColOff, 0)
		tRowOff = xlsxFiniteOr(tRowOff, 0)
		absX = xlsxFiniteOr(absX, 0)
		absY = xlsxFiniteOr(absY, 0)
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
		} else if editAs != "" && !strings.EqualFold(editAs, "twoCell") {
			buf = append(buf, `<xdr:twoCellAnchor editAs="`...)
			buf = appendXMLEscaped(buf, editAs)
			buf = append(buf, `">`...)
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
	appendClientData := func(p *bool) {
		if p != nil && !*p {
			buf = append(buf, `<xdr:clientData fPrintsWithSheet="0"/>`...)
		} else {
			buf = append(buf, `<xdr:clientData/>`...)
		}
	}
	objID := 2
	for i, img := range images {
		pair := imgRIDs[i]
		closeTag, cx, cy := writeAnchorStart(img.Absolute, img.OneCell, img.EditAs, img.FromCol, img.FromRow, img.FromColOff, img.FromRowOff, img.ToCol, img.ToRow, img.ToColOff, img.ToRowOff, img.Width, img.Height, img.AbsX, img.AbsY)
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
		if img.Hidden {
			buf = append(buf, `" hidden="1`...)
		}
		linkRID := pair.linkRID
		if linkRID == "" && img.LinkURI != "" && hooks.addLink != nil {
			linkRID = hooks.addLink(img.LinkURI)
		}
		if linkRID != "" {
			buf = append(buf, `"><a:hlinkClick r:id="`...)
			buf = append(buf, linkRID...)
			buf = append(buf, `"/></xdr:cNvPr>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`...)
		buf = append(buf, `<xdr:blipFill><a:blip r:embed="`...)
		buf = append(buf, pair.mainRID...)
		if pair.svgRID != "" {
			buf = append(buf, `">`...)
			buf = appendSVGBlipExtXML(buf, pair.svgRID)
			buf = append(buf, `</a:blip>`...)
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
		if isFiniteFloat(img.Rotation) && img.Rotation != 0 {
			buf = append(buf, ` rot="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(mod360(img.Rotation)*60000.0)), 10)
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
		prst := img.PresetGeometry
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
		buf = append(buf, `</xdr:spPr></xdr:pic>`...)
		appendClientData(img.PrintObject)
		buf = append(buf, closeTag...)
	}
	for i, sh := range shapes {
		closeTag, cx, cy := writeAnchorStart(sh.Absolute, sh.OneCell, sh.EditAs, sh.FromCol, sh.FromRow, sh.FromColOff, sh.FromRowOff, sh.ToCol, sh.ToRow, sh.ToColOff, sh.ToRowOff, sh.Width, sh.Height, sh.AbsX, sh.AbsY)
		buf = xlsxAppendSheetShapeNodeXML(buf, sh, i+1, &objID, 0, 0, cx, cy, hooks)
		appendClientData(sh.PrintObject)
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
		closeTag, cx, cy := writeAnchorStart(ch.Absolute, ch.OneCell, ch.EditAs, ch.FromCol, ch.FromRow, ch.FromColOff, ch.FromRowOff, ch.ToCol, ch.ToRow, ch.ToColOff, ch.ToRowOff, w, h, ch.AbsX, ch.AbsY)
		name := ch.Name
		if name == "" {
			name = "Chart " + strconv.Itoa(i+1)
		}
		isEx := i < len(chartIsEx) && chartIsEx[i]
		fbRID := ""
		if i < len(chartFallbackRIDs) {
			fbRID = chartFallbackRIDs[i]
		}
		buf = xlsxAppendDrawingChartGraphicXML(buf, objID, name, rid, isEx, fbRID, cx, cy, ch.Hidden)
		objID++
		appendClientData(ch.PrintObject)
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
		closeTag, cx, cy := writeAnchorStart(sl.Absolute, sl.OneCell, sl.EditAs, sl.FromCol, sl.FromRow, sl.FromColOff, sl.FromRowOff, sl.ToCol, sl.ToRow, sl.ToColOff, sl.ToRowOff, w, h, sl.AbsX, sl.AbsY)
		name := sl.Name
		if name == "" {
			name = "Slicer_" + strconv.Itoa(i+1)
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`"><mc:Choice xmlns:sle14="`+xlsxNSSlicerDraw+`" Requires="sle14"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		objID++
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		if sl.Hidden {
			buf = append(buf, `" hidden="1`...)
		}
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
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent>`...)
		appendClientData(sl.PrintObject)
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
		closeTag, cx, cy := writeAnchorStart(tl.Absolute, tl.OneCell, tl.EditAs, tl.FromCol, tl.FromRow, tl.FromColOff, tl.FromRowOff, tl.ToCol, tl.ToRow, tl.ToColOff, tl.ToRowOff, w, h, tl.AbsX, tl.AbsY)
		name := tl.Name
		if name == "" {
			name = "Timeline_" + strconv.Itoa(i+1)
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`"><mc:Choice xmlns:tle15="`+xlsxNSTimelineDraw+`" Requires="tle15"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="`...)
		buf = strconv.AppendInt(buf, int64(objID), 10)
		objID++
		buf = append(buf, `" name="`...)
		buf = xlsxAppendXStringXML(buf, name)
		if tl.Hidden {
			buf = append(buf, `" hidden="1`...)
		}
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
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent>`...)
		appendClientData(tl.PrintObject)
		buf = append(buf, closeTag...)
	}
	buf = append(buf, `</xdr:wsDr>`...)
	return buf
}

// xlsxAppendSheetShapeNodeXML 递归将SheetShape序列化为<xdr:sp>、<xdr:cxnSp>、<xdr:grpSp>、<xdr:pic>或SmartArt<xdr:graphicFrame>节点
// 入参: buf 目标字节缓冲, sh 形状模型, seqIdx 缺省名称序号, objID 全局cNvPr对象ID指针, offX X偏移EMU, offY Y偏移EMU, cx 宽度EMU, cy 高度EMU, hooks 绘图关系回调
// 返回: []byte 追加节点XML后的字节切片
func xlsxAppendSheetShapeNodeXML(buf []byte, sh SheetShape, seqIdx int, objID *int, offX, offY, cx, cy int64, hooks xlsxDrawingRelHooks) []byte {
	id := sh.ID
	if id <= 0 {
		id = *objID
		*objID++
	} else if id >= *objID {
		*objID = id + 1
	}
	name := sh.Name
	if name == "" {
		switch sh.Kind {
		case SheetShapeGroup:
			name = "Group " + strconv.Itoa(seqIdx)
		case SheetShapeSmartArt:
			name = "Diagram " + strconv.Itoa(seqIdx)
		case SheetShapeConnector:
			name = "Connector " + strconv.Itoa(seqIdx)
		case SheetShapePicture:
			name = "Picture " + strconv.Itoa(seqIdx)
		default:
			name = "Shape " + strconv.Itoa(seqIdx)
		}
	}
	appendCNvPr := func(b []byte) []byte {
		b = append(b, `<xdr:cNvPr id="`...)
		b = strconv.AppendInt(b, int64(id), 10)
		b = append(b, `" name="`...)
		b = appendXMLEscaped(b, name)
		if sh.Hidden {
			b = append(b, `" hidden="1`...)
		}
		if sh.LinkURI != "" && hooks.addLink != nil {
			rid := hooks.addLink(sh.LinkURI)
			b = append(b, `"><a:hlinkClick r:id="`...)
			b = append(b, rid...)
			return append(b, `"/></xdr:cNvPr>`...)
		}
		return append(b, `"/>`...)
	}
	switch sh.Kind {
	case SheetShapeSmartArt:
		var dmRID, loRID, qsRID, csRID string
		if sh.SmartArt != nil && hooks.addSmartArt != nil {
			dmRID, loRID, qsRID, csRID = hooks.addSmartArt(sh.SmartArt)
		}
		buf = append(buf, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>`...)
		buf = appendCNvPr(buf)
		buf = append(buf, `<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="`...)
		buf = strconv.AppendInt(buf, offX, 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, offY, 10)
		buf = append(buf, `"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		buf = append(buf, `"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"`...)
		if dmRID != "" {
			buf = append(buf, ` r:dm="`+dmRID+`"`...)
		}
		if loRID != "" {
			buf = append(buf, ` r:lo="`+loRID+`"`...)
		}
		if qsRID != "" {
			buf = append(buf, ` r:qs="`+qsRID+`"`...)
		}
		if csRID != "" {
			buf = append(buf, ` r:cs="`+csRID+`"`...)
		}
		return append(buf, `/></a:graphicData></a:graphic></xdr:graphicFrame>`...)
	case SheetShapeGroup:
		buf = append(buf, `<xdr:grpSp><xdr:nvGrpSpPr>`...)
		buf = appendCNvPr(buf)
		buf = append(buf, `<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm`...)
		if isFiniteFloat(sh.Rotation) && sh.Rotation != 0 {
			buf = append(buf, ` rot="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(mod360(sh.Rotation)*60000.0)), 10)
			buf = append(buf, '"')
		}
		if sh.FlipH {
			buf = append(buf, ` flipH="1"`...)
		}
		if sh.FlipV {
			buf = append(buf, ` flipV="1"`...)
		}
		buf = append(buf, `><a:off x="`...)
		buf = strconv.AppendInt(buf, offX, 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, offY, 10)
		buf = append(buf, `"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		chOffX := int64(math.Round(xlsxFiniteOr(sh.ChildOffsetX, 0) * emuPerPt))
		chOffY := int64(math.Round(xlsxFiniteOr(sh.ChildOffsetY, 0) * emuPerPt))
		chExtW := cx
		chExtH := cy
		if sh.ChildExtentWidth > 0 {
			chExtW = int64(math.Round(sh.ChildExtentWidth * emuPerPt))
		}
		if sh.ChildExtentHeight > 0 {
			chExtH = int64(math.Round(sh.ChildExtentHeight * emuPerPt))
		}
		buf = append(buf, `"/><a:chOff x="`...)
		buf = strconv.AppendInt(buf, chOffX, 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, chOffY, 10)
		buf = append(buf, `"/><a:chExt cx="`...)
		buf = strconv.AppendInt(buf, chExtW, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, chExtH, 10)
		buf = append(buf, `"/></a:xfrm></xdr:grpSpPr>`...)
		for ci, ch := range sh.Children {
			cOffX := int64(math.Round(xlsxFiniteOr(ch.ChildX, 0) * emuPerPt))
			cOffY := int64(math.Round(xlsxFiniteOr(ch.ChildY, 0) * emuPerPt))
			cw := ch.ChildWidth
			if cw <= 0 {
				cw = xlsxFinitePosOr(ch.Width, 1)
			}
			chH := ch.ChildHeight
			if chH <= 0 {
				chH = xlsxFinitePosOr(ch.Height, 1)
			}
			buf = xlsxAppendSheetShapeNodeXML(buf, ch, ci+1, objID, cOffX, cOffY, int64(math.Round(cw*emuPerPt)), int64(math.Round(chH*emuPerPt)), hooks)
		}
		return append(buf, `</xdr:grpSp>`...)
	case SheetShapePicture:
		var picRID string
		if len(sh.ImageData) > 0 && hooks.addImage != nil {
			picRID = hooks.addImage(sh.ImageData, sh.ImageFormat)
		}
		buf = append(buf, `<xdr:pic><xdr:nvPicPr>`...)
		buf = appendCNvPr(buf)
		buf = append(buf, `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill>`...)
		if picRID != "" {
			buf = append(buf, `<a:blip r:embed="`+picRID+`"/>`...)
		}
		buf = append(buf, `<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm`...)
		if isFiniteFloat(sh.Rotation) && sh.Rotation != 0 {
			buf = append(buf, ` rot="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(mod360(sh.Rotation)*60000.0)), 10)
			buf = append(buf, '"')
		}
		if sh.FlipH {
			buf = append(buf, ` flipH="1"`...)
		}
		if sh.FlipV {
			buf = append(buf, ` flipV="1"`...)
		}
		buf = append(buf, `><a:off x="`...)
		buf = strconv.AppendInt(buf, offX, 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, offY, 10)
		buf = append(buf, `"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cx, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cy, 10)
		return append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`...)
	}
	isCxn := sh.Kind == SheetShapeConnector
	if isCxn {
		buf = append(buf, `<xdr:cxnSp><xdr:nvCxnSpPr>`...)
		buf = appendCNvPr(buf)
		if sh.StartConnection != nil || sh.EndConnection != nil {
			buf = append(buf, `<xdr:cNvCxnSpPr>`...)
			if sh.StartConnection != nil {
				buf = append(buf, `<a:stCxn id="`...)
				buf = strconv.AppendInt(buf, int64(sh.StartConnection.ShapeID), 10)
				buf = append(buf, `" idx="`...)
				buf = strconv.AppendInt(buf, int64(sh.StartConnection.SiteIndex), 10)
				buf = append(buf, `"/>`...)
			}
			if sh.EndConnection != nil {
				buf = append(buf, `<a:endCxn id="`...)
				buf = strconv.AppendInt(buf, int64(sh.EndConnection.ShapeID), 10)
				buf = append(buf, `" idx="`...)
				buf = strconv.AppendInt(buf, int64(sh.EndConnection.SiteIndex), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</xdr:cNvCxnSpPr>`...)
		} else {
			buf = append(buf, `<xdr:cNvCxnSpPr/>`...)
		}
		buf = append(buf, `</xdr:nvCxnSpPr><xdr:spPr>`...)
	} else {
		buf = append(buf, `<xdr:sp><xdr:nvSpPr>`...)
		buf = appendCNvPr(buf)
		buf = append(buf, `<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>`...)
	}
	buf = append(buf, `<a:xfrm`...)
	if isFiniteFloat(sh.Rotation) && sh.Rotation != 0 {
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(mod360(sh.Rotation)*60000.0)), 10)
		buf = append(buf, '"')
	}
	if sh.FlipH {
		buf = append(buf, ` flipH="1"`...)
	}
	if sh.FlipV {
		buf = append(buf, ` flipV="1"`...)
	}
	buf = append(buf, `><a:off x="`...)
	buf = strconv.AppendInt(buf, offX, 10)
	buf = append(buf, `" y="`...)
	buf = strconv.AppendInt(buf, offY, 10)
	buf = append(buf, `"/><a:ext cx="`...)
	buf = strconv.AppendInt(buf, cx, 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, cy, 10)
	buf = append(buf, `"/></a:xfrm>`...)
	if len(sh.CustomGeometryXML) > 0 {
		buf = append(buf, sh.CustomGeometryXML...)
	} else {
		prst := sh.PresetGeometry
		if prst == "" {
			if isCxn {
				prst = "straightConnector1"
			} else {
				prst = "rect"
			}
		}
		buf = append(buf, `<a:prstGeom prst="`...)
		buf = appendXMLEscaped(buf, prst)
		if len(sh.AdjustValues) > 0 {
			buf = append(buf, `"><a:avLst>`...)
			avKeys := make([]string, 0, len(sh.AdjustValues))
			for k := range sh.AdjustValues {
				avKeys = append(avKeys, k)
			}
			sort.Strings(avKeys)
			for _, k := range avKeys {
				buf = append(buf, `<a:gd name="`...)
				buf = appendXMLEscaped(buf, k)
				buf = append(buf, `" fmla="val `...)
				buf = strconv.AppendInt(buf, sh.AdjustValues[k], 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</a:avLst></a:prstGeom>`...)
		} else {
			buf = append(buf, `"><a:avLst/></a:prstGeom>`...)
		}
	}
	if sh.FillPaint != nil {
		if sh.FillPaint.Kind == ScenePaintImage && len(sh.FillPaint.imageData()) > 0 && hooks.addImage != nil {
			rid := hooks.addImage(sh.FillPaint.imageData(), sh.FillPaint.imageFormat())
			if rid != "" {
				buf = append(buf, `<a:blipFill><a:blip r:embed="`+rid+`"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`...)
			}
		} else {
			buf = pptxAppendPaintXML(buf, sh.FillPaint, gfxgo.RectXYWH(0, 0, float64(cx)/emuPerPt, float64(cy)/emuPerPt))
		}
	} else if sh.FillColor != nil {
		buf = append(buf, `<a:solidFill><a:srgbClr val="`...)
		buf = xlsxAppendColorRGBHex(buf, *sh.FillColor)
		buf = append(buf, `"/></a:solidFill>`...)
	}
	if sh.LineWidthPt > 0 || sh.LineDash != "" || sh.HeadEnd != nil || sh.TailEnd != nil || (sh.Stroke != nil && sh.Stroke.Style != "") {
		hex := "000000"
		if sh.Stroke != nil && sh.Stroke.Color != nil {
			hex = xlsxColorToARGBHex(*sh.Stroke.Color)[2:]
		}
		wPt := sh.LineWidthPt
		if wPt <= 0 && sh.Stroke != nil && sh.Stroke.Style != "" {
			wPt, _, _ = xlsxBorderStrokeSpec(sh.Stroke.Style, 1.0)
		}
		if wPt <= 0 {
			wPt = 0.75
		}
		buf = append(buf, `<a:ln w="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(wPt*emuPerPt)), 10)
		buf = append(buf, `"><a:solidFill><a:srgbClr val="`...)
		buf = append(buf, hex...)
		buf = append(buf, `"/></a:solidFill>`...)
		if sh.LineDash != "" && !strings.EqualFold(sh.LineDash, "solid") {
			buf = append(buf, `<a:prstDash val="`...)
			buf = appendXMLEscaped(buf, sh.LineDash)
			buf = append(buf, `"/>`...)
		}
		if sh.HeadEnd != nil && sh.HeadEnd.Type != "" && !strings.EqualFold(sh.HeadEnd.Type, "none") {
			buf = append(buf, `<a:headEnd type="`...)
			buf = appendXMLEscaped(buf, sh.HeadEnd.Type)
			if sh.HeadEnd.Width != "" {
				buf = append(buf, `" w="`...)
				buf = appendXMLEscaped(buf, sh.HeadEnd.Width)
			}
			if sh.HeadEnd.Length != "" {
				buf = append(buf, `" len="`...)
				buf = appendXMLEscaped(buf, sh.HeadEnd.Length)
			}
			buf = append(buf, `"/>`...)
		}
		if sh.TailEnd != nil && sh.TailEnd.Type != "" && !strings.EqualFold(sh.TailEnd.Type, "none") {
			buf = append(buf, `<a:tailEnd type="`...)
			buf = appendXMLEscaped(buf, sh.TailEnd.Type)
			if sh.TailEnd.Width != "" {
				buf = append(buf, `" w="`...)
				buf = appendXMLEscaped(buf, sh.TailEnd.Width)
			}
			if sh.TailEnd.Length != "" {
				buf = append(buf, `" len="`...)
				buf = appendXMLEscaped(buf, sh.TailEnd.Length)
			}
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</a:ln>`...)
	}
	if sh.Effects != nil {
		buf = pptxAppendEffectsXML(buf, sh.Effects)
	}
	buf = appendDML3DXML(buf, sh.Scene3D, sh.Shape3D)
	buf = append(buf, `</xdr:spPr>`...)
	if !isCxn && (len(sh.Paragraphs) > 0 || sh.Text != "" || sh.MathFormula != nil || sh.TextWarp != "") {
		buf = append(buf, `<xdr:txBody><a:bodyPr wrap="square"`...)
		if sh.VerticalAlign != "" {
			anc := "t"
			if strings.EqualFold(sh.VerticalAlign, "center") {
				anc = "ctr"
			} else if strings.EqualFold(sh.VerticalAlign, "bottom") {
				anc = "b"
			}
			buf = append(buf, ` anchor="`+anc+`"`...)
		}
		if sh.TextWarp != "" {
			buf = append(buf, `><a:prstTxWarp prst="`...)
			buf = appendXMLEscaped(buf, sh.TextWarp)
			buf = append(buf, `">`...)
			if len(sh.TextWarpAdjusts) > 0 {
				buf = append(buf, `<a:avLst>`...)
				adjKeys := make([]string, 0, len(sh.TextWarpAdjusts))
				for ak := range sh.TextWarpAdjusts {
					adjKeys = append(adjKeys, ak)
				}
				sort.Strings(adjKeys)
				for _, ak := range adjKeys {
					buf = append(buf, `<a:gd name="`...)
					buf = appendXMLEscaped(buf, ak)
					buf = append(buf, `" fmla="val `...)
					buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(sh.TextWarpAdjusts[ak], 0))), 10)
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
		if sh.MathFormula != nil {
			if mBytes, merr := sh.MathFormula.MarshalXMLBytes(); merr == nil && len(mBytes) > 0 {
				mStr := strings.TrimSpace(string(mBytes))
				if strings.HasPrefix(mStr, "<?xml") {
					if endDecl := strings.Index(mStr, "?>"); endDecl >= 0 {
						mStr = strings.TrimSpace(mStr[endDecl+2:])
					}
				}
				buf = append(buf, `<a:p><a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">`...)
				buf = append(buf, mStr...)
				buf = append(buf, `</a14:m></a:p>`...)
			}
		}
		if len(sh.Paragraphs) > 0 {
			for _, para := range sh.Paragraphs {
				buf = append(buf, `<a:p>`...)
				if para.Align != "" {
					al := para.Align
					if strings.EqualFold(al, "center") {
						al = "ctr"
					} else if strings.EqualFold(al, "right") {
						al = "r"
					} else if strings.EqualFold(al, "left") {
						al = "l"
					}
					buf = append(buf, `<a:pPr algn="`...)
					buf = appendXMLEscaped(buf, al)
					buf = append(buf, `"/>`...)
				}
				if len(para.Runs) == 0 {
					buf = append(buf, `<a:endParaRPr lang="zh-CN"/>`...)
				} else {
					for _, r := range para.Runs {
						buf = append(buf, `<a:r><a:rPr lang="zh-CN"`...)
						sz := r.FontSize
						if sz <= 0 {
							sz = sh.FontSize
						}
						if isFiniteFloat(sz) && sz > 0 {
							buf = append(buf, ` sz="`...)
							buf = strconv.AppendInt(buf, int64(math.Round(xlsxClampFontSize(sz, xlsxDefaultFontSizePt)*100.0)), 10)
							buf = append(buf, '"')
						}
						if r.Bold {
							buf = append(buf, ` b="1"`...)
						}
						if r.Italic {
							buf = append(buf, ` i="1"`...)
						}
						if r.Underline {
							buf = append(buf, ` u="sng"`...)
						}
						if r.Strikeout {
							buf = append(buf, ` strike="sngStrike"`...)
						}
						buf = append(buf, '>')
						var clr *gfxgo.Color
						if r.Color.A > 0 {
							cc := r.Color
							clr = &cc
						} else if sh.TextColor != nil {
							clr = sh.TextColor
						}
						if clr != nil {
							buf = append(buf, `<a:solidFill><a:srgbClr val="`...)
							buf = xlsxAppendColorRGBHex(buf, *clr)
							buf = append(buf, `"/></a:solidFill>`...)
						}
						fam := r.FontFamily
						if fam == "" {
							fam = sh.FontFamily
						}
						if fam != "" {
							buf = append(buf, `<a:latin typeface="`...)
							buf = appendXMLEscaped(buf, fam)
							buf = append(buf, `"/>`...)
						}
						buf = append(buf, `</a:rPr><a:t>`...)
						buf = appendXMLEscaped(buf, r.Text)
						buf = append(buf, `</a:t></a:r>`...)
					}
				}
				buf = append(buf, `</a:p>`...)
			}
		} else if sh.Text != "" || sh.MathFormula == nil {
			normTxt := strings.ReplaceAll(strings.ReplaceAll(sh.Text, "\r\n", "\n"), "\r", "\n")
			paras := strings.Split(normTxt, "\n")
			algn := ""
			if sh.Align != "" {
				algn = "l"
				if strings.EqualFold(sh.Align, "center") {
					algn = "ctr"
				} else if strings.EqualFold(sh.Align, "right") {
					algn = "r"
				}
			}
			appendRPrAttrs := func(tag string) {
				buf = append(buf, '<')
				buf = append(buf, tag...)
				buf = append(buf, ` lang="zh-CN"`...)
				if isFiniteFloat(sh.FontSize) && sh.FontSize > 0 {
					buf = append(buf, ` sz="`...)
					buf = strconv.AppendInt(buf, int64(math.Round(xlsxClampFontSize(sh.FontSize, xlsxDefaultFontSizePt)*100.0)), 10)
					buf = append(buf, '"')
				}
				if sh.Bold {
					buf = append(buf, ` b="1"`...)
				}
				buf = append(buf, '>')
				if sh.TextColor != nil {
					buf = append(buf, `<a:solidFill><a:srgbClr val="`...)
					buf = xlsxAppendColorRGBHex(buf, *sh.TextColor)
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
		}
		buf = append(buf, `</xdr:txBody>`...)
	}
	if isCxn {
		return append(buf, `</xdr:cxnSp>`...)
	}
	return append(buf, `</xdr:sp>`...)
}

// xlsxExtractVMLInnerBody 提取保留VML文档中除根<xml>与<o:shapelayout>外的内部定义和形状节点
// 入参: raw 原始VML字节切片
// 返回: []byte 可直接拼入合并VML的内部XML片段
func xlsxExtractVMLInnerBody(raw []byte) []byte {
	s := string(raw)
	xmlStart := strings.Index(s, "<xml")
	if xmlStart >= 0 {
		if gt := strings.IndexByte(s[xmlStart:], '>'); gt >= 0 {
			s = s[xmlStart+gt+1:]
		}
	}
	if xmlEnd := strings.LastIndex(s, "</xml>"); xmlEnd >= 0 {
		s = s[:xmlEnd]
	}
	for {
		ls := strings.Index(s, "<o:shapelayout")
		if ls < 0 {
			break
		}
		le := strings.Index(s[ls:], "</o:shapelayout>")
		if le >= 0 {
			s = s[:ls] + s[ls+le+len("</o:shapelayout>"):]
			continue
		}
		gt := strings.Index(s[ls:], "/>")
		if gt >= 0 {
			s = s[:ls] + s[ls+gt+2:]
			continue
		}
		break
	}
	return []byte(strings.TrimSpace(s))
}

// xlsxBuildVMLWithControls 在同一VML部件中协同生成传统批注框、表单控件以及OLE/ActiveX宿主形状而不互斥
// 入参: comments 工作表传统批注切片, controls 工作表传统表单控件切片, ctrlShapeIDStart 表单控件VML形状ID起始编号（<=0时自动顺延）, extraRaw 可选原表保留VML宿主片段, oleObjs OLE对象切片, activeXs ActiveX控件切片
// 返回: []byte 合并VML部件XML字节切片
func xlsxBuildVMLWithControls(comments []SheetComment, controls []SheetFormControl, ctrlShapeIDStart int, extraRaw []byte, oleObjs []SheetOLEObject, activeXs []SheetActiveXControl) []byte {
	comments = xlsxDedupLegacyComments(comments)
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
	if len(sorted) > 0 {
		buf = append(buf, `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`...)
	}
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
			c1Off = int(math.Round(xlsxFiniteOr(cm.FromColOff, 0) * 96.0 / 72.0))
			r1 = max(cm.FromRow, 0)
			r1Off = int(math.Round(xlsxFiniteOr(cm.FromRowOff, 0) * 96.0 / 72.0))
			c2 = max(cm.ToCol, c1)
			c2Off = int(math.Round(xlsxFiniteOr(cm.ToColOff, 0) * 96.0 / 72.0))
			r2 = max(cm.ToRow, r1)
			r2Off = int(math.Round(xlsxFiniteOr(cm.ToRowOff, 0) * 96.0 / 72.0))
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
		c1Off := int(math.Round(xlsxFiniteOr(fc.FromColOff, 0) * 96.0 / 72.0))
		r1 := max(fc.FromRow, 0)
		r1Off := int(math.Round(xlsxFiniteOr(fc.FromRowOff, 0) * 96.0 / 72.0))
		c2 := xlsxResolveControlToCoord(c1, fc.ToCol, fc.FromColOff, fc.ToColOff)
		c2Off := int(math.Round(xlsxFiniteOr(fc.ToColOff, 0) * 96.0 / 72.0))
		r2 := xlsxResolveControlToCoord(r1, fc.ToRow, fc.FromRowOff, fc.ToRowOff)
		r2Off := int(math.Round(xlsxFiniteOr(fc.ToRowOff, 0) * 96.0 / 72.0))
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
		if fc.Value != 0 {
			buf = append(buf, `<x:Val>`...)
			buf = strconv.AppendInt(buf, int64(fc.Value), 10)
			buf = append(buf, `</x:Val>`...)
		}
		if fc.DropLines > 0 {
			buf = append(buf, `<x:DropLines>`...)
			buf = strconv.AppendInt(buf, int64(fc.DropLines), 10)
			buf = append(buf, `</x:DropLines>`...)
		}
		if fc.SelectedIndex >= 0 && (strings.EqualFold(fc.ObjectType, "Drop") || strings.EqualFold(fc.ObjectType, "List") || fc.SelectedIndex > 0) {
			buf = append(buf, `<x:Sel>`...)
			buf = strconv.AppendInt(buf, int64(fc.SelectedIndex+1), 10)
			buf = append(buf, `</x:Sel>`...)
		}
		buf = append(buf, `</x:ClientData></v:shape>`...)
	}
	innerExtra := xlsxExtractVMLInnerBody(extraRaw)
	if len(innerExtra) > 0 {
		buf = append(buf, innerExtra...)
	}
	extraStr := string(innerExtra)
	needPictType := false
	var missingShapes []byte
	for oi, ole := range oleObjs {
		sid := ole.ShapeID
		if sid <= 0 {
			sid = 3073 + oi
		}
		idStr := "_x0000_s" + strconv.Itoa(sid)
		if strings.Contains(extraStr, idStr) {
			continue
		}
		needPictType = true
		missingShapes = append(missingShapes, `<v:shape id="`+idStr+`" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:72pt;height:54pt"><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>0, 0, 0, 0, 2, 0, 3, 0</x:Anchor></x:ClientData></v:shape>`...)
	}
	ctrlBase := max(ctrlShapeIDStart, 2049)
	for ai, ax := range activeXs {
		sid := ax.ShapeID
		if sid <= 0 {
			sid = ctrlBase + len(controls) + ai
		}
		idStr := "_x0000_s" + strconv.Itoa(sid)
		if strings.Contains(extraStr, idStr) {
			continue
		}
		needPictType = true
		missingShapes = append(missingShapes, `<v:shape id="`+idStr+`" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:72pt;height:24pt"><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>0, 0, 0, 0, 2, 0, 2, 0</x:Anchor></x:ClientData></v:shape>`...)
	}
	if needPictType && !strings.Contains(extraStr, `id="_x0000_t75"`) {
		buf = append(buf, `<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`...)
	}
	buf = append(buf, missingShapes...)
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
		if a[i].Target != b[i].Target || len(a[i].Sheets) != len(b[i].Sheets) || len(a[i].DefinedNames) != len(b[i].DefinedNames) {
			return false
		}
		for di := range a[i].DefinedNames {
			if a[i].DefinedNames[di] != b[i].DefinedNames[di] {
				return false
			}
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

// xlsxConnectionsEqual 比较两组外部数据连接列表的全部公开字段是否完全一致以决定connections.xml是否原样透传
// 入参: a 当前连接列表, b 源包连接快照
// 返回: bool 是否完全一致
func xlsxConnectionsEqual(a, b []WorkbookConnection) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i].ID != b[i].ID ||
			a[i].Name != b[i].Name ||
			a[i].Description != b[i].Description ||
			a[i].Type != b[i].Type ||
			a[i].ConnectionString != b[i].ConnectionString ||
			a[i].Command != b[i].Command ||
			a[i].CommandType != b[i].CommandType ||
			a[i].Background != b[i].Background ||
			a[i].RefreshOnLoad != b[i].RefreshOnLoad ||
			a[i].SaveData != b[i].SaveData {
			return false
		}
	}
	return true
}

// xlsxSheetTableEqual 比较两个结构化表格定义的全部公开字段是否完全一致以决定table XML是否原样透传
// 入参: a 当前结构化表格定义, b 源包结构化表格快照
// 返回: bool 是否完全一致
func xlsxSheetTableEqual(a, b SheetTable) bool {
	if a.ID != b.ID || a.Name != b.Name || a.DisplayName != b.DisplayName || a.Ref != b.Ref ||
		a.HeaderRowCount != b.HeaderRowCount || a.TotalsRowCount != b.TotalsRowCount || a.TotalsRowShown != b.TotalsRowShown ||
		a.StyleName != b.StyleName || a.ShowFirstColumn != b.ShowFirstColumn || a.ShowLastColumn != b.ShowLastColumn ||
		a.ShowRowStripes != b.ShowRowStripes || a.ShowColumnStripes != b.ShowColumnStripes {
		return false
	}
	if len(a.Columns) != len(b.Columns) {
		return false
	}
	for i := range a.Columns {
		if a.Columns[i] != b.Columns[i] {
			return false
		}
	}
	if (a.AutoFilter == nil) != (b.AutoFilter == nil) {
		return false
	}
	if a.AutoFilter != nil && !bytes.Equal(xlsxAppendAutoFilterXML(nil, a.AutoFilter, nil, nil), xlsxAppendAutoFilterXML(nil, b.AutoFilter, nil, nil)) {
		return false
	}
	if (a.SortState == nil) != (b.SortState == nil) {
		return false
	}
	if a.SortState != nil && !bytes.Equal(xlsxAppendSortStateXML(nil, a.SortState, nil, nil), xlsxAppendSortStateXML(nil, b.SortState, nil, nil)) {
		return false
	}
	return true
}

// xlsxQueryTablesEqual 比较两组工作表查询表列表是否完全一致以决定queryTable XML是否原样透传
// 入参: a 当前查询表列表, b 源包查询表快照
// 返回: bool 是否完全一致
func xlsxQueryTablesEqual(a, b []SheetQueryTable) bool {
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

// xlsxBoolPtrEqual 显式比较两个*bool指针指向的值是否一致
// 入参: a 指针A, b 指针B
// 返回: bool 是否相等
func xlsxBoolPtrEqual(a, b *bool) bool {
	if a == nil || b == nil {
		return a == b
	}
	return *a == *b
}

// xlsxColorPtrEqual 显式比较两个*gfxgo.Color指针指向的颜色是否一致
// 入参: a 颜色指针A, b 颜色指针B
// 返回: bool 是否相等
func xlsxColorPtrEqual(a, b *gfxgo.Color) bool {
	if a == nil || b == nil {
		return a == b
	}
	return *a == *b
}

// xlsxBorderPtrEqual 显式比较两个*CellBorder指针是否完全一致
// 入参: a 边框指针A, b 边框指针B
// 返回: bool 是否相等
func xlsxBorderPtrEqual(a, b *CellBorder) bool {
	if a == nil || b == nil {
		return a == b
	}
	return a.Style == b.Style && xlsxColorPtrEqual(a.Color, b.Color)
}

// xlsxStringSliceEqual 显式比较两个字符串切片是否完全一致
// 入参: a 切片A, b 切片B
// 返回: bool 是否相等
func xlsxStringSliceEqual(a, b []string) bool {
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

// xlsxSheetImagesEqual 显式逐字段比较两组SheetImage切片是否零修改
// 入参: a 当前图片切片, b 快照图片切片
// 返回: bool 是否完全相等
func xlsxSheetImagesEqual(a, b []SheetImage) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		x, y := a[i], b[i]
		if x.Format != y.Format || x.Name != y.Name || x.Alt != y.Alt || x.LinkURI != y.LinkURI || x.FromCol != y.FromCol || x.FromRow != y.FromRow || x.FromColOff != y.FromColOff || x.FromRowOff != y.FromRowOff || x.ToCol != y.ToCol || x.ToRow != y.ToRow || x.ToColOff != y.ToColOff || x.ToRowOff != y.ToRowOff || x.Width != y.Width || x.Height != y.Height || x.OneCell != y.OneCell || x.Absolute != y.Absolute || x.AbsX != y.AbsX || x.AbsY != y.AbsY || x.Rotation != y.Rotation || x.FlipH != y.FlipH || x.FlipV != y.FlipV || x.Crop != y.Crop || x.PresetGeometry != y.PresetGeometry || !bytes.Equal(x.Data, y.Data) || !xlsxBorderPtrEqual(x.Stroke, y.Stroke) {
			return false
		}
	}
	return true
}

// xlsxSheetShapesEqual 显式逐字段比较两组SheetShape切片是否零修改
// 入参: a 当前形状切片, b 快照形状切片
// 返回: bool 是否完全相等
func xlsxSheetShapesEqual(a, b []SheetShape) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		x, y := a[i], b[i]
		if x.ID != y.ID || x.Kind != y.Kind || x.Name != y.Name || x.PresetGeometry != y.PresetGeometry || x.FromCol != y.FromCol || x.FromRow != y.FromRow || x.FromColOff != y.FromColOff || x.FromRowOff != y.FromRowOff || x.ToCol != y.ToCol || x.ToRow != y.ToRow || x.ToColOff != y.ToColOff || x.ToRowOff != y.ToRowOff || x.Width != y.Width || x.Height != y.Height || x.OneCell != y.OneCell || x.Absolute != y.Absolute || x.AbsX != y.AbsX || x.AbsY != y.AbsY || x.ChildX != y.ChildX || x.ChildY != y.ChildY || x.ChildWidth != y.ChildWidth || x.ChildHeight != y.ChildHeight || x.ChildOffsetX != y.ChildOffsetX || x.ChildOffsetY != y.ChildOffsetY || x.ChildExtentWidth != y.ChildExtentWidth || x.ChildExtentHeight != y.ChildExtentHeight || x.Rotation != y.Rotation || x.FlipH != y.FlipH || x.FlipV != y.FlipV || x.LineWidthPt != y.LineWidthPt || x.LineDash != y.LineDash || x.Text != y.Text || x.FontFamily != y.FontFamily || x.FontSize != y.FontSize || x.Bold != y.Bold || x.Align != y.Align || x.VerticalAlign != y.VerticalAlign || x.TextWarp != y.TextWarp || x.LinkURI != y.LinkURI || x.ImageFormat != y.ImageFormat || !bytes.Equal(x.ImageData, y.ImageData) || !bytes.Equal(x.CustomGeometryXML, y.CustomGeometryXML) || !xlsxColorPtrEqual(x.FillColor, y.FillColor) || !chartPaintEqual(x.FillPaint, y.FillPaint) || !xlsxBorderPtrEqual(x.Stroke, y.Stroke) || !xlsxColorPtrEqual(x.TextColor, y.TextColor) || !chartLineEndEqual(x.HeadEnd, y.HeadEnd) || !chartLineEndEqual(x.TailEnd, y.TailEnd) {
			return false
		}
		if (x.Effects == nil) != (y.Effects == nil) {
			return false
		}
		if x.Effects != nil {
			if (x.Effects.OuterShadow == nil) != (y.Effects.OuterShadow == nil) || (x.Effects.InnerShadow == nil) != (y.Effects.InnerShadow == nil) || (x.Effects.Glow == nil) != (y.Effects.Glow == nil) || (x.Effects.SoftEdge == nil) != (y.Effects.SoftEdge == nil) || (x.Effects.Reflection == nil) != (y.Effects.Reflection == nil) || (x.Effects.Blur == nil) != (y.Effects.Blur == nil) {
				return false
			}
			if (x.Effects.OuterShadow != nil && *x.Effects.OuterShadow != *y.Effects.OuterShadow) || (x.Effects.InnerShadow != nil && *x.Effects.InnerShadow != *y.Effects.InnerShadow) || (x.Effects.Glow != nil && *x.Effects.Glow != *y.Effects.Glow) || (x.Effects.SoftEdge != nil && *x.Effects.SoftEdge != *y.Effects.SoftEdge) || (x.Effects.Reflection != nil && *x.Effects.Reflection != *y.Effects.Reflection) || (x.Effects.Blur != nil && *x.Effects.Blur != *y.Effects.Blur) {
				return false
			}
		}
		if len(x.AdjustValues) != len(y.AdjustValues) {
			return false
		}
		for k, xv := range x.AdjustValues {
			if yv, ok := y.AdjustValues[k]; !ok || xv != yv {
				return false
			}
		}
		if (x.StartConnection == nil) != (y.StartConnection == nil) || (x.StartConnection != nil && *x.StartConnection != *y.StartConnection) {
			return false
		}
		if (x.EndConnection == nil) != (y.EndConnection == nil) || (x.EndConnection != nil && *x.EndConnection != *y.EndConnection) {
			return false
		}
		if len(x.Paragraphs) != len(y.Paragraphs) {
			return false
		}
		for pi := range x.Paragraphs {
			if x.Paragraphs[pi].Align != y.Paragraphs[pi].Align || len(x.Paragraphs[pi].Runs) != len(y.Paragraphs[pi].Runs) {
				return false
			}
			for ri := range x.Paragraphs[pi].Runs {
				rx, ry := x.Paragraphs[pi].Runs[ri], y.Paragraphs[pi].Runs[ri]
				if rx.Text != ry.Text || rx.FontFamily != ry.FontFamily || rx.FontSize != ry.FontSize || rx.Bold != ry.Bold || rx.Italic != ry.Italic || rx.Underline != ry.Underline || rx.Strikeout != ry.Strikeout || rx.Color != ry.Color {
					return false
				}
			}
		}
		if !xlsxSheetShapesEqual(x.Children, y.Children) {
			return false
		}
		if (x.SmartArt == nil) != (y.SmartArt == nil) {
			return false
		}
		if x.SmartArt != nil {
			if !bytes.Equal(x.SmartArt.DataXML, y.SmartArt.DataXML) || !bytes.Equal(x.SmartArt.LayoutXML, y.SmartArt.LayoutXML) || !bytes.Equal(x.SmartArt.QuickStyleXML, y.SmartArt.QuickStyleXML) || !bytes.Equal(x.SmartArt.ColorXML, y.SmartArt.ColorXML) || !bytes.Equal(x.SmartArt.DrawingXML, y.SmartArt.DrawingXML) {
				return false
			}
		}
		if len(x.TextWarpAdjusts) != len(y.TextWarpAdjusts) {
			return false
		}
		for k, xv := range x.TextWarpAdjusts {
			if yv, ok := y.TextWarpAdjusts[k]; !ok || xv != yv {
				return false
			}
		}
		if (x.MathFormula == nil) != (y.MathFormula == nil) {
			return false
		}
		if x.MathFormula != nil && !bytes.Equal(x.MathFormula.RawXML, y.MathFormula.RawXML) {
			return false
		}
		if (x.Scene3D == nil) != (y.Scene3D == nil) || (x.Shape3D == nil) != (y.Shape3D == nil) {
			return false
		}
		if x.Scene3D != nil && *x.Scene3D != *y.Scene3D {
			return false
		}
		if x.Shape3D != nil && *x.Shape3D != *y.Shape3D {
			return false
		}
	}
	return true
}

// xlsxSheetChartsEqual 显式逐字段比较两组SheetChart切片是否零修改
// 入参: a 当前图表切片, b 快照图表切片
// 返回: bool 是否完全相等
func xlsxSheetChartsEqual(a, b []SheetChart) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		x, y := a[i], b[i]
		if x.Name != y.Name || x.FromCol != y.FromCol || x.FromRow != y.FromRow || x.FromColOff != y.FromColOff || x.FromRowOff != y.FromRowOff || x.ToCol != y.ToCol || x.ToRow != y.ToRow || x.ToColOff != y.ToColOff || x.ToRowOff != y.ToRowOff || x.Width != y.Width || x.Height != y.Height || x.OneCell != y.OneCell || x.Absolute != y.Absolute || x.AbsX != y.AbsX || x.AbsY != y.AbsY {
			return false
		}
		if (x.Chart == nil) != (y.Chart == nil) {
			return false
		}
		if x.Chart != nil && !bytes.Equal(buildChartSpaceXML(x.Chart), buildChartSpaceXML(y.Chart)) {
			return false
		}
	}
	return true
}

// xlsxSheetSlicersEqual 显式逐字段比较两组SheetSlicer切片是否零修改
// 入参: a 当前切片器切片, b 快照切片器切片
// 返回: bool 是否完全相等
func xlsxSheetSlicersEqual(a, b []SheetSlicer) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		x, y := a[i], b[i]
		if x.Name != y.Name || x.CacheName != y.CacheName || x.Caption != y.Caption || x.ColumnCount != y.ColumnCount || x.StartItem != y.StartItem || !xlsxBoolPtrEqual(x.ShowCaption, y.ShowCaption) || x.StyleName != y.StyleName || x.RowHeight != y.RowHeight || x.SortOrder != y.SortOrder || x.CrossFilter != y.CrossFilter || !xlsxBoolPtrEqual(x.LockedPosition, y.LockedPosition) || x.SourceField != y.SourceField || x.TableName != y.TableName || !xlsxStringSliceEqual(x.PivotNames, y.PivotNames) || len(x.Items) != len(y.Items) || x.FromCol != y.FromCol || x.FromRow != y.FromRow || x.FromColOff != y.FromColOff || x.FromRowOff != y.FromRowOff || x.ToCol != y.ToCol || x.ToRow != y.ToRow || x.ToColOff != y.ToColOff || x.ToRowOff != y.ToRowOff || x.Width != y.Width || x.Height != y.Height || x.OneCell != y.OneCell || x.Absolute != y.Absolute || x.AbsX != y.AbsX || x.AbsY != y.AbsY {
			return false
		}
		for j := range x.Items {
			if x.Items[j] != y.Items[j] {
				return false
			}
		}
	}
	return true
}

// xlsxSheetTimelinesEqual 显式逐字段比较两组SheetTimeline切片是否零修改
// 入参: a 当前日程表切片, b 快照日程表切片
// 返回: bool 是否完全相等
func xlsxSheetTimelinesEqual(a, b []SheetTimeline) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		x, y := a[i], b[i]
		if x.Name != y.Name || x.CacheName != y.CacheName || x.Caption != y.Caption || x.StyleName != y.StyleName || x.SourceName != y.SourceName || !xlsxStringSliceEqual(x.PivotNames, y.PivotNames) || x.Level != y.Level || x.SelectionStart != y.SelectionStart || x.SelectionEnd != y.SelectionEnd || x.BoundsStart != y.BoundsStart || x.BoundsEnd != y.BoundsEnd || x.ScrollPosition != y.ScrollPosition || !xlsxBoolPtrEqual(x.ShowHeader, y.ShowHeader) || !xlsxBoolPtrEqual(x.ShowSelectionLabel, y.ShowSelectionLabel) || !xlsxBoolPtrEqual(x.ShowTimeLevel, y.ShowTimeLevel) || !xlsxBoolPtrEqual(x.ShowHorizontalScrollbar, y.ShowHorizontalScrollbar) || x.FromCol != y.FromCol || x.FromRow != y.FromRow || x.FromColOff != y.FromColOff || x.FromRowOff != y.FromRowOff || x.ToCol != y.ToCol || x.ToRow != y.ToRow || x.ToColOff != y.ToColOff || x.ToRowOff != y.ToRowOff || x.Width != y.Width || x.Height != y.Height || x.OneCell != y.OneCell || x.Absolute != y.Absolute || x.AbsX != y.AbsX || x.AbsY != y.AbsY {
			return false
		}
	}
	return true
}

// xlsxThemesEqual 显式比较两个Theme对象是否零修改以决定是否原样透传源theme1.xml
// 入参: a 当前主题指针, b 加载时主题快照指针
// 返回: bool 是否完全相等
func xlsxThemesEqual(a, b *Theme) bool {
	if a == nil || b == nil {
		return a == b
	}
	if a.Name != b.Name || a.Colors != b.Colors || !bytes.Equal(a.RawXML, b.RawXML) {
		return false
	}
	aBytes, aErr := a.MarshalXMLBytes()
	bBytes, bErr := b.MarshalXMLBytes()
	return aErr == nil && bErr == nil && bytes.Equal(aBytes, bBytes)
}

// xlsxSheetDrawingUnchanged 检测工作表绘图层(图片、形状、图表、切片器、日程表)是否相对源包快照零修改
// 入参: sh 目标工作表
// 返回: bool 绘图层是否可安全原样透传
func xlsxSheetDrawingUnchanged(sh *Sheet) bool {
	if sh == nil || sh.origDrawingPath == "" {
		return false
	}
	return xlsxSheetImagesEqual(sh.Images, sh.origImages) &&
		xlsxSheetShapesEqual(sh.Shapes, sh.origShapes) &&
		xlsxSheetChartsEqual(sh.Charts, sh.origCharts) &&
		xlsxSheetSlicersEqual(sh.Slicers, sh.origSlicers) &&
		xlsxSheetTimelinesEqual(sh.Timelines, sh.origTimelines)
}

// xlsxCollectPreservedDrawingParts 从指定drawing部件出发BFS递归收集其依赖的图表、SmartArt与媒体路径集合
// 入参: pkg 源只读OPC包, startPart 起始drawing部件路径, keep 保留路径输出集合(小写规范化)
func xlsxCollectPreservedDrawingParts(pkg *opcPackage, startPart string, keep map[string]bool) {
	if pkg == nil || startPart == "" {
		return
	}
	queue := []string{cleanOPCPartPath(startPart)}
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		low := normalizeOPCPartName(cur)
		if low == "" || keep[low] {
			continue
		}
		if !pkg.hasPart(cur) {
			continue
		}
		keep[low] = true
		rels, err := pkg.partRelsList(cur)
		if err != nil {
			continue
		}
		for _, r := range rels {
			if strings.EqualFold(r.TargetMode, "External") || r.Target == "" {
				continue
			}
			tgt := cleanOPCPartPath(pkg.resolveTarget(cur, r.Target))
			tLow := normalizeOPCPartName(tgt)
			if tLow != "" && !keep[tLow] {
				queue = append(queue, tgt)
			}
		}
	}
}

// xlsxInspectOrigMetadataAndRichData 探测源包既有xl/metadata.xml与xl/richData/*结构信息供增量合并复用
// 入参: pkg 源只读OPC包, wbPath 源工作簿路径
// 返回: xlsxOrigMetaRichInfo 探测得到的元数据与富数据统计信息
func xlsxInspectOrigMetadataAndRichData(pkg *opcPackage, wbPath string) xlsxOrigMetaRichInfo {
	info := xlsxOrigMetaRichInfo{richImgStruct: -1, richNextRID: 1}
	if pkg == nil {
		return info
	}
	if metaPath := xlsxStreamFindTemplatePart(pkg, wbPath, xlsxRelMetadata, "xl/metadata.xml"); metaPath != "" {
		if mRaw, err := pkg.readPart(metaPath); err == nil && len(mRaw) > 0 {
			info.metaPath = metaPath
			info.metaXML = mRaw
			mInfo := xlsxParseMetadataXML(mRaw)
			for cm := range mInfo.dynamicArrayCM {
				if info.daCMIdx == 0 || cm < info.daCMIdx {
					info.daCMIdx = cm
				}
			}
			for cm := range mInfo.pythonCM {
				if info.pyCMIdx == 0 || cm < info.pyCMIdx {
					info.pyCMIdx = cm
				}
			}
			msc := newXMLScanner(mRaw)
			sec := ""
			for msc.next() {
				switch msc.kind {
				case xmlStart, xmlSelfClose:
					loc := string(msc.local)
					if loc == "cellMetadata" || loc == "valueMetadata" {
						if msc.kind == xmlStart {
							sec = loc
						}
					} else if loc == "bk" {
						if sec == "cellMetadata" {
							info.cmCount++
						} else if sec == "valueMetadata" {
							info.vmCount++
						}
					}
				case xmlEnd:
					if string(msc.local) == sec {
						sec = ""
					}
				}
			}
		}
	}
	if rsPath := xlsxStreamFindTemplatePart(pkg, wbPath, xlsxRelRichValueStruct, "xl/richData/rdrichvaluestructure.xml"); rsPath != "" {
		if rsRaw, err := pkg.readPart(rsPath); err == nil && len(rsRaw) > 0 {
			info.richStructPath = rsPath
			info.richStructXML = rsRaw
			rsc := newXMLScanner(rsRaw)
			inImgS := false
			for rsc.next() {
				switch rsc.kind {
				case xmlStart, xmlSelfClose:
					if rsc.isLocal("s") {
						isLocalImg := strings.EqualFold(rsc.attrValue("t"), "_localImage") && info.richImgStruct < 0
						if isLocalImg {
							info.richImgStruct = info.richStructCount
							inImgS = rsc.kind == xmlStart
						}
						info.richStructCount++
					} else if inImgS && rsc.isLocal("k") {
						info.richImgKeys = append(info.richImgKeys, rsc.attrValue("n"))
					}
				case xmlEnd:
					if inImgS && rsc.isLocal("s") {
						inImgS = false
					}
				}
			}
		}
	}
	if rvPath := xlsxStreamFindTemplatePart(pkg, wbPath, xlsxRelRichValue, "xl/richData/rdrichvalue.xml"); rvPath != "" {
		if rvRaw, err := pkg.readPart(rvPath); err == nil && len(rvRaw) > 0 {
			info.richValPath = rvPath
			info.richValXML = rvRaw
			rvsc := newXMLScanner(rvRaw)
			for rvsc.next() {
				if (rvsc.kind == xmlStart || rvsc.kind == xmlSelfClose) && rvsc.isLocal("rv") {
					info.richValCount++
				}
			}
		}
	}
	if rrPath := xlsxStreamFindTemplatePart(pkg, wbPath, xlsxRelRichValueRel, "xl/richData/richValueRel.xml"); rrPath != "" {
		if rrRaw, err := pkg.readPart(rrPath); err == nil && len(rrRaw) > 0 {
			info.richRelPath = rrPath
			info.richRelXML = rrRaw
			if rRels, err := pkg.relsFor(rrPath); err == nil {
				for rid := range rRels {
					if strings.HasPrefix(rid, "rId") {
						if n, nerr := strconv.Atoi(rid[3:]); nerr == nil && n >= info.richNextRID {
							info.richNextRID = n + 1
						}
					}
				}
			}
			rrsc := newXMLScanner(rrRaw)
			for rrsc.next() {
				if (rrsc.kind == xmlStart || rrsc.kind == xmlSelfClose) && rrsc.isLocal("rel") {
					info.richRelCount++
				}
			}
		}
	}
	return info
}

// xlsxIsMacroOrDialogSheetPart 判断指定OPC部件路径是否属于Excel4宏表或对话框表及其关系文件
// 入参: partPath OPC部件路径
// 返回: bool 是否为宏表或对话框表部件
func xlsxIsMacroOrDialogSheetPart(partPath string) bool {
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return false
	}
	if src, ok := opcSourcePartFromRelsPath(norm); ok && src != "" {
		return xlsxIsMacroOrDialogSheetPart(src)
	}
	return strings.HasPrefix(norm, "xl/macrosheets/") || strings.HasPrefix(norm, "xl/dialogsheets/")
}

// xlsxIsMacroOrDialogSheetRel 判断OPC关系条目是否指向Excel4宏表或对话框表
// 入参: srcPkg 可选源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: bool 是否为宏表或对话框表关系
func xlsxIsMacroOrDialogSheetRel(srcPkg *opcPackage, sourcePart string, r opcRel) bool {
	lowType := strings.ToLower(r.Type)
	if strings.HasSuffix(lowType, "/xlmacrosheet") || strings.HasSuffix(lowType, "/xlintlmacrosheet") || strings.HasSuffix(lowType, "/dialogsheet") {
		return true
	}
	if !strings.EqualFold(r.TargetMode, "External") && r.Target != "" {
		if srcPkg != nil {
			if xlsxIsMacroOrDialogSheetPart(srcPkg.resolveTarget(sourcePart, r.Target)) {
				return true
			}
		} else {
			cleaned := strings.ToLower(cleanOPCPartPath(r.Target))
			if strings.HasPrefix(cleaned, "macrosheets/") || strings.HasPrefix(cleaned, "dialogsheets/") || strings.Contains(cleaned, "/macrosheets/") || strings.Contains(cleaned, "/dialogsheets/") {
				return true
			}
		}
	}
	return false
}

// xlsxIsCustomXMLPart 判断指定OPC部件路径是否属于customXml部件或其关系部件
// 入参: partPath OPC部件路径
// 返回: bool 是否为customXml部件
func xlsxIsCustomXMLPart(partPath string) bool {
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return false
	}
	if src, ok := opcSourcePartFromRelsPath(norm); ok && src != "" {
		return xlsxIsCustomXMLPart(src)
	}
	return strings.HasPrefix(norm, "customxml/")
}

// xlsxIsCustomXMLRel 判断OPC关系条目是否指向customXml部件
// 入参: srcPkg 可选源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: bool 是否为customXml关系
func xlsxIsCustomXMLRel(srcPkg *opcPackage, sourcePart string, r opcRel) bool {
	if matchRelType(r.Type, relTypeCustomXML) || matchRelType(r.Type, relTypeCustomXMLProps) {
		return true
	}
	if !strings.EqualFold(r.TargetMode, "External") && r.Target != "" {
		if srcPkg != nil {
			if xlsxIsCustomXMLPart(srcPkg.resolveTarget(sourcePart, r.Target)) {
				return true
			}
		} else if xlsxIsCustomXMLPart(resolveOPCRelTargetPath(sourcePart, r.Target)) {
			return true
		}
	}
	return false
}

// xlsxBuildOPC 将完整工作簿序列化并装配为标准OPC写出器（含OPC增量保真、独立图表表、主题、结构化表格、传统与对话式批注、动态数组、内嵌图片、复选框、页眉页脚VML、超链接、背景与绘图）
// 入参: wb 待写出工作簿实例, cfg 写出配置
// 返回: *opcWriter 装配完成的OPC写出器, error 参数或部件构建错误
func xlsxBuildOPC(wb *Workbook, cfg writeConfig) (*opcWriter, error) {
	stripPrinter := cfg.stripPrinterSettings || wb.stripPrinterSettings
	if stripPrinter {
		cfg.stripPrinterSettings = true
	}
	stripCustomXML := wb.stripCustomXML
	opc := newOPCWriter()
	if cfg.hasCompressionLevel {
		opc.setCompressionLevel(cfg.compressionLevel)
	}
	props := wb.Properties
	if cfg.hasProps {
		var perr error
		props, perr = opcMergeCustomPropsFromPkgStrict(wb.srcPkg, cfg.hasProps, cfg.props)
		if perr != nil {
			return nil, perr
		}
	}
	opc.setProperties(props)
	opc.addRootRel("rId1", relTypeOfficeDocument, "xl/workbook.xml")
	preserve := wb.srcPkg != nil && cfg.shouldPreserveOriginal()
	srcWBPath := "xl/workbook.xml"
	origWBCT := ""
	managedParts := map[string]bool{
		"xl/workbook.xml":      true,
		"xl/styles.xml":        true,
		"xl/sharedstrings.xml": true,
		"xl/calcchain.xml":     true,
		"docprops/core.xml":    true,
		"docprops/app.xml":     true,
		"docprops/custom.xml":  true,
	}
	if preserve && cfg.hasThumbnail {
		for _, tp := range opcCollectThumbnailParts(wb.srcPkg) {
			managedParts[tp] = true
		}
	}
	date1904 := wb.Date1904
	sheets := wb.Sheets
	definedNames := wb.DefinedNames
	activeSheet := wb.ActiveSheet
	if activeSheet == 0 && wb.View != nil && wb.View.ActiveTab > 0 && wb.View.ActiveTab < len(sheets) {
		activeSheet = wb.View.ActiveTab
	}
	if cfg.stripMacros && len(sheets) > 0 {
		filteredSheets := make([]*Sheet, 0, len(sheets))
		sheetRemap := make(map[int]int, len(sheets))
		for idx, sh := range sheets {
			if sh != nil && xlsxIsMacroOrDialogSheetPart(sh.srcPartPath) {
				continue
			}
			sheetRemap[idx] = len(filteredSheets)
			filteredSheets = append(filteredSheets, sh)
		}
		if len(filteredSheets) != len(sheets) {
			sheets = filteredSheets
			if mapped, ok := sheetRemap[activeSheet]; ok {
				activeSheet = mapped
			} else {
				activeSheet = 0
			}
			if len(definedNames) > 0 {
				filteredDNs := make([]DefinedName, 0, len(definedNames))
				for _, dn := range definedNames {
					if dn.HasLocalSheetID {
						if mapped, ok := sheetRemap[dn.LocalSheetID]; ok {
							dn.LocalSheetID = mapped
							filteredDNs = append(filteredDNs, dn)
						}
						continue
					}
					filteredDNs = append(filteredDNs, dn)
				}
				definedNames = filteredDNs
			}
		}
	}
	if len(sheets) == 0 {
		sheets = []*Sheet{{
			Name:             "Sheet1",
			DefaultColWidth:  xlsxDefaultColWidthPt,
			DefaultRowHeight: xlsxDefaultRowHeightPt,
			PageSetup:        DefaultSheetPageSetup(),
			MaxRow:           -1,
			MaxCol:           -1,
		}}
		activeSheet = 0
	}
	keptOrigDrawingParts := make(map[string]bool)
	keptDrawingSheets := make(map[int]bool)
	claimedOrigDrawings := make(map[string]bool)
	keptOrigQTParts := make(map[string]bool)
	keptQTSheets := make(map[int]bool)
	claimedOrigQTs := make(map[string]bool)
	keptOrigSlicerParts := make(map[string]bool)
	keptSlicerSheets := make(map[int]bool)
	claimedOrigSlicers := make(map[string]bool)
	keptOrigTimelineParts := make(map[string]bool)
	keptTimelineSheets := make(map[int]bool)
	claimedOrigTimelines := make(map[string]bool)
	keptOrigTableParts := make(map[string]bool)
	preservedTables := make(map[[2]int]bool)
	claimedOrigTables := make(map[string]bool)
	usedTableIDs := make(map[int]bool)
	var origMeta xlsxOrigMetaRichInfo
	drawingSeq := 0
	diagramSeq := 0
	chartSeq := 0
	chartExSeq := 0
	chartStyleSeq := 0
	queryTableSeq := 0
	tableSeq := 0
	slicerSeq := 0
	timelineSeq := 0
	if preserve {
		srcWBPath = xlsxFindWorkbookPath(wb.srcPkg)
		managedParts[normalizeOPCPartName(srcWBPath)] = true
		origWBCT = wb.srcPkg.contentType(srcWBPath)
		origMeta = xlsxInspectOrigMetadataAndRichData(wb.srcPkg, srcWBPath)
		for i, sh := range sheets {
			if sh == nil || sh.IsChartSheet {
				continue
			}
			if sh.origDrawingPath != "" && wb.srcPkg.hasPart(sh.origDrawingPath) && xlsxSheetDrawingUnchanged(sh) {
				normDraw := normalizeOPCPartName(sh.origDrawingPath)
				if !claimedOrigDrawings[normDraw] {
					claimedOrigDrawings[normDraw] = true
					keptDrawingSheets[i] = true
					xlsxCollectPreservedDrawingParts(wb.srcPkg, sh.origDrawingPath, keptOrigDrawingParts)
				}
			}
			if len(sh.origQueryTablePaths) > 0 && xlsxQueryTablesEqual(sh.QueryTables, sh.origQueryTables) {
				allExist := true
				for _, qp := range sh.origQueryTablePaths {
					normQP := normalizeOPCPartName(qp)
					if !wb.srcPkg.hasPart(qp) || claimedOrigQTs[normQP] {
						allExist = false
						break
					}
				}
				if allExist {
					keptQTSheets[i] = true
					for _, qp := range sh.origQueryTablePaths {
						normQP := normalizeOPCPartName(qp)
						claimedOrigQTs[normQP] = true
						keptOrigQTParts[normQP] = true
					}
				}
			}
			for ti, tbl := range sh.Tables {
				if tbl.origPartPath == "" || !wb.srcPkg.hasPart(tbl.origPartPath) {
					continue
				}
				if tRels, rerr := wb.srcPkg.partRelsList(tbl.origPartPath); rerr == nil {
					for _, tr := range tRels {
						if !strings.EqualFold(tr.TargetMode, "External") && tr.Target != "" {
							tgt := wb.srcPkg.resolveTarget(tbl.origPartPath, tr.Target)
							lowTgt := normalizeOPCPartName(tgt)
							if strings.HasPrefix(lowTgt, "xl/querytables/") && wb.srcPkg.hasPart(tgt) {
								keptOrigQTParts[lowTgt] = true
							}
						}
					}
				}
				normTP := normalizeOPCPartName(tbl.origPartPath)
				if !claimedOrigTables[normTP] && tbl.origSnapshot != nil && xlsxSheetTableEqual(tbl, *tbl.origSnapshot) {
					claimedOrigTables[normTP] = true
					preservedTables[[2]int{i, ti}] = true
					keptOrigTableParts[normTP] = true
					if tbl.ID > 0 {
						usedTableIDs[tbl.ID] = true
						if tbl.ID > tableSeq {
							tableSeq = tbl.ID
						}
					}
				}
			}
			if len(sh.origSlicerPaths) > 0 && xlsxSheetSlicersEqual(sh.Slicers, sh.origSlicers) {
				allExist := true
				for _, sp := range sh.origSlicerPaths {
					normSP := normalizeOPCPartName(sp)
					if !wb.srcPkg.hasPart(sp) || claimedOrigSlicers[normSP] {
						allExist = false
						break
					}
				}
				if allExist {
					keptSlicerSheets[i] = true
					for _, sp := range sh.origSlicerPaths {
						normSP := normalizeOPCPartName(sp)
						claimedOrigSlicers[normSP] = true
						keptOrigSlicerParts[normSP] = true
					}
				}
			}
			if len(sh.origTimelinePaths) > 0 && xlsxSheetTimelinesEqual(sh.Timelines, sh.origTimelines) {
				allExist := true
				for _, tp := range sh.origTimelinePaths {
					normTP := normalizeOPCPartName(tp)
					if !wb.srcPkg.hasPart(tp) || claimedOrigTimelines[normTP] {
						allExist = false
						break
					}
				}
				if allExist {
					keptTimelineSheets[i] = true
					for _, tp := range sh.origTimelinePaths {
						normTP := normalizeOPCPartName(tp)
						claimedOrigTimelines[normTP] = true
						keptOrigTimelineParts[normTP] = true
					}
				}
			}
		}
		if len(keptSlicerSheets) > 0 {
			for _, part := range wb.srcPkg.listParts() {
				low := normalizeOPCPartName(part)
				if strings.HasPrefix(low, "xl/slicercaches/") {
					keptOrigSlicerParts[low] = true
				}
			}
		}
		if len(keptTimelineSheets) > 0 {
			for _, part := range wb.srcPkg.listParts() {
				low := normalizeOPCPartName(part)
				if strings.HasPrefix(low, "xl/timelinecaches/") {
					keptOrigTimelineParts[low] = true
				}
			}
		}
		for _, part := range wb.srcPkg.listParts() {
			low := normalizeOPCPartName(part)
			if strings.HasPrefix(low, "xl/drawings/drawing") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/drawings/drawing") : len(low)-4]); err == nil && n > drawingSeq && keptOrigDrawingParts[low] {
					drawingSeq = n
				}
			} else if strings.HasPrefix(low, "xl/charts/chartex") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/charts/chartex") : len(low)-4]); err == nil && n > chartExSeq && keptOrigDrawingParts[low] {
					chartExSeq = n
				}
			} else if strings.HasPrefix(low, "xl/charts/chart") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/charts/chart") : len(low)-4]); err == nil && n > chartSeq && keptOrigDrawingParts[low] {
					chartSeq = n
				}
			} else if strings.HasPrefix(low, "xl/charts/style") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/charts/style") : len(low)-4]); err == nil && n > chartStyleSeq && keptOrigDrawingParts[low] {
					chartStyleSeq = n
				}
			} else if strings.HasPrefix(low, "xl/charts/colors") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/charts/colors") : len(low)-4]); err == nil && n > chartStyleSeq && keptOrigDrawingParts[low] {
					chartStyleSeq = n
				}
			} else if strings.HasPrefix(low, "xl/querytables/querytable") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/querytables/querytable") : len(low)-4]); err == nil && n > queryTableSeq && keptOrigQTParts[low] {
					queryTableSeq = n
				}
			} else if strings.HasPrefix(low, "xl/tables/table") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/tables/table") : len(low)-4]); err == nil && n > tableSeq && keptOrigTableParts[low] {
					tableSeq = n
				}
			} else if strings.HasPrefix(low, "xl/slicers/slicer") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/slicers/slicer") : len(low)-4]); err == nil && n > slicerSeq && keptOrigSlicerParts[low] {
					slicerSeq = n
				}
			} else if strings.HasPrefix(low, "xl/slicercaches/slicercache") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/slicercaches/slicercache") : len(low)-4]); err == nil && n > slicerSeq && keptOrigSlicerParts[low] {
					slicerSeq = n
				}
			} else if strings.HasPrefix(low, "xl/timelines/timeline") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/timelines/timeline") : len(low)-4]); err == nil && n > timelineSeq && keptOrigTimelineParts[low] {
					timelineSeq = n
				}
			} else if strings.HasPrefix(low, "xl/timelinecaches/timelinecache") && strings.HasSuffix(low, ".xml") {
				if n, err := strconv.Atoi(low[len("xl/timelinecaches/timelinecache") : len(low)-4]); err == nil && n > timelineSeq && keptOrigTimelineParts[low] {
					timelineSeq = n
				}
			}
			if strings.HasPrefix(low, "xl/worksheets/") || strings.HasPrefix(low, "xl/chartsheets/") || strings.HasPrefix(low, "xl/comments") || strings.HasPrefix(low, "xl/threadedcomments/") || strings.HasPrefix(low, "xl/ctrlprops/") || strings.HasPrefix(low, "xl/customproperty") || strings.HasPrefix(low, "xl/sheetviews/") {
				managedParts[low] = true
			} else if strings.HasPrefix(low, "xl/tables/") && !keptOrigTableParts[low] {
				managedParts[low] = true
			} else if (strings.HasPrefix(low, "xl/slicers/") || strings.HasPrefix(low, "xl/slicercaches/")) && !keptOrigSlicerParts[low] {
				managedParts[low] = true
			} else if (strings.HasPrefix(low, "xl/timelines/") || strings.HasPrefix(low, "xl/timelinecaches/")) && !keptOrigTimelineParts[low] {
				managedParts[low] = true
			} else if (strings.HasPrefix(low, "xl/drawings/") || strings.HasPrefix(low, "xl/charts/")) && !keptOrigDrawingParts[low] {
				managedParts[low] = true
			} else if strings.HasPrefix(low, "xl/querytables/") && !keptOrigQTParts[low] {
				managedParts[low] = true
			}
			if cfg.stripMacros && (isOPCMacroPart(low) || xlsxIsMacroOrDialogSheetPart(low)) {
				managedParts[low] = true
			}
			if stripPrinter && isOPCPrinterSettingsPart(low) {
				managedParts[low] = true
			}
			if stripCustomXML && xlsxIsCustomXMLPart(low) {
				managedParts[low] = true
			}
		}
	}
	wbContentType := resolveMainContentType(FormatXLSX, cfg, origWBCT)
	names := xlsxDeduplicateSheetNames(sheets)
	ss := xlsxNewSSBuilder()
	sb := xlsxNewStyleBuilder(wb.NormalFontFamily, wb.normalFontScheme, wb.NormalFontSize)
	sb.usePtrCache = true
	sb.namedStyles = wb.NamedStyles
	sb.initNamedStyleMap()
	sb.customTableStyles = wb.CustomTableStyles
	sb.indexedColors = wb.IndexedColors
	wbMDW := xlsxMeasureMDW(nil, wb.NormalFontFamily, wb.NormalFontSize)
	var mediaSrcPkg *opcPackage
	if preserve {
		mediaSrcPkg = wb.srcPkg
	}
	mediaPool := xlsxNewMediaPool(mediaSrcPkg)
	richItemIdx := make(map[string]int)
	pivotSeq := 0
	ctrlPropSeq := 0
	customPropSeq := 0
	oleSeq := 0
	activeXSeq := 0
	commentSeq := 0
	vmlSeq := 0
	wsSeq := 0
	csSeq := 0
	tcSeq := 0
	shouldPreservePivot := func(pt PivotTable) bool {
		if !preserve || pt.origPartPath == "" || wb.srcPkg == nil || !wb.srcPkg.hasPart(pt.origPartPath) {
			return false
		}
		if pt.IsOLAP || (pt.CacheSourceType != "" && !strings.EqualFold(pt.CacheSourceType, "worksheet")) {
			return true
		}
		return !pt.origModified && !wb.dirtyData
	}
	var origPivotCaches []xlsxPivotCacheWriteRef
	var origExtLinkTargets []string
	if preserve {
		var refErr error
		origPivotCaches, origExtLinkTargets, refErr = xlsxExtractOrigWorkbookRefs(wb.srcPkg, srcWBPath)
		if refErr != nil {
			return nil, refErr
		}
	}
	keptOrigPivotParts := make(map[string]bool)
	keptOrigCachePaths := make(map[string]bool)
	usedCacheIDs := make(map[int]bool)
	preservedPivots := make(map[[2]int]bool)
	claimedOrigPivots := make(map[string]bool)
	if preserve {
		for si, sh := range sheets {
			if sh == nil {
				continue
			}
			for pi, pt := range sh.PivotTables {
				if shouldPreservePivot(pt) {
					normPT := normalizeOPCPartName(pt.origPartPath)
					if claimedOrigPivots[normPT] {
						continue
					}
					claimedOrigPivots[normPT] = true
					preservedPivots[[2]int{si, pi}] = true
					keptOrigPivotParts[normPT] = true
					if pt.origCachePath != "" {
						keptOrigCachePaths[normalizeOPCPartName(pt.origCachePath)] = true
					}
					if pt.origCacheRecPath != "" {
						keptOrigPivotParts[normalizeOPCPartName(pt.origCacheRecPath)] = true
					}
					if pt.CacheID > 0 {
						usedCacheIDs[pt.CacheID] = true
					}
				}
			}
		}
		for _, opcRef := range origPivotCaches {
			fullPath := normalizeOPCPartName(wb.srcPkg.resolveTarget(srcWBPath, opcRef.rid))
			if keptOrigCachePaths[fullPath] {
				keptOrigPivotParts[fullPath] = true
				if opcRef.cacheID > 0 {
					usedCacheIDs[opcRef.cacheID] = true
				}
				if cRels, cerr := wb.srcPkg.partRelsList(fullPath); cerr == nil {
					for _, cr := range cRels {
						if !strings.EqualFold(cr.TargetMode, "External") && cr.Target != "" {
							keptOrigPivotParts[normalizeOPCPartName(wb.srcPkg.resolveTarget(fullPath, cr.Target))] = true
						}
					}
				}
			}
		}
		for _, part := range wb.srcPkg.listParts() {
			low := normalizeOPCPartName(part)
			if strings.HasPrefix(low, "xl/pivottables/") || strings.HasPrefix(low, "xl/pivotcache/") {
				if !keptOrigPivotParts[low] {
					managedParts[low] = true
				}
			}
			if strings.HasPrefix(low, "xl/pivottables/pivottable") && strings.HasSuffix(low, ".xml") {
				mid := low[len("xl/pivottables/pivottable") : len(low)-4]
				if n, err := strconv.Atoi(mid); err == nil && n >= pivotSeq {
					pivotSeq = n
				}
			}
			if strings.HasPrefix(low, "xl/pivotcache/pivotcachedefinition") && strings.HasSuffix(low, ".xml") {
				mid := low[len("xl/pivotcache/pivotcachedefinition") : len(low)-4]
				if n, err := strconv.Atoi(mid); err == nil && n >= pivotSeq {
					pivotSeq = n
				}
			}
		}
	}
	if preserve && len(preservedPivots) > 0 && len(wb.srcDxfs) > 0 {
		sb.seedPreservedDxfs(wb.srcDxfs)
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
	type xlsxPendingTimeline struct {
		id int
		tl SheetTimeline
	}
	type xlsxPendingTable struct {
		part string
		id   int
		tbl  SheetTable
	}
	pivotByName := make(map[string]xlsxPivotBuiltMeta)
	tableByName := make(map[string]xlsxTableBuiltMeta)
	var pendingTables []xlsxPendingTable
	var pendingSlicers []xlsxPendingSlicer
	var pendingTimelines []xlsxPendingTimeline
	var richItems []xlsxRichValueWriteItem
	var daPropList []xlsxDynamicArrayProp
	daPropIdx := make(map[xlsxDynamicArrayProp]int)
	hasPythonCM := false
	hasNewDAForMeta := false
	hasNewPyForMeta := false
	hasAnyDAOrPy := false
	for _, sh := range sheets {
		if sh == nil || sh.IsChartSheet {
			continue
		}
		for _, cols := range sh.Rows {
			for _, cell := range cols {
				if cell.DynamicArray || cell.hasFlag(cellFlagIsPython) || (cell.formula() != "" && xlsxFormulaHasPythonCall(cell.formula())) {
					hasAnyDAOrPy = true
					break
				}
			}
			if hasAnyDAOrPy {
				break
			}
		}
		if hasAnyDAOrPy {
			break
		}
	}
	if hasAnyDAOrPy {
		for _, sh := range sheets {
			if sh == nil || sh.IsChartSheet {
				continue
			}
			rowKeys := make([]int, 0, len(sh.Rows))
			for r := range sh.Rows {
				rowKeys = append(rowKeys, r)
			}
			sort.Ints(rowKeys)
			for _, r := range rowKeys {
				cols := sh.Rows[r]
				colKeys := make([]int, 0, len(cols))
				for c := range cols {
					colKeys = append(colKeys, c)
				}
				sort.Ints(colKeys)
				for _, c := range colKeys {
					cell := cols[c]
					isPy := cell.hasFlag(cellFlagIsPython) || xlsxFormulaHasPythonCall(cell.formula())
					if cell.DynamicArray {
						if preserve && len(origMeta.metaXML) > 0 {
							if cell.origCM() <= 0 {
								hasNewDAForMeta = true
							}
						} else {
							dp := xlsxDynamicArrayProp{fDynamic: true, fCollapsed: false}
							if cell.hasFlag(cellFlagDAHasProps) {
								dp = xlsxDynamicArrayProp{fDynamic: cell.hasFlag(cellFlagDADynamic), fCollapsed: cell.hasFlag(cellFlagDACollapsed)}
							}
							if _, exists := daPropIdx[dp]; !exists {
								daPropIdx[dp] = len(daPropList) + 1
								daPropList = append(daPropList, dp)
							}
						}
					} else if isPy {
						if preserve && len(origMeta.metaXML) > 0 {
							if cell.origCM() <= 0 {
								hasPythonCM = true
								hasNewPyForMeta = true
							}
						} else {
							hasPythonCM = true
						}
					}
				}
			}
		}
	}
	globalDACMIndex := 1
	globalPyCMIndex := len(daPropList) + 1
	if preserve && len(origMeta.metaXML) > 0 {
		nextCM := origMeta.cmCount
		if origMeta.daCMIdx > 0 {
			globalDACMIndex = origMeta.daCMIdx
		} else if hasNewDAForMeta {
			nextCM++
			globalDACMIndex = nextCM
		}
		if origMeta.pyCMIdx > 0 {
			globalPyCMIndex = origMeta.pyCMIdx
		} else if hasNewPyForMeta {
			nextCM++
			globalPyCMIndex = nextCM
		}
	}
	var wpsItems []xlsxWPSCellImageWriteItem
	wpsHashByID := make(map[string][32]byte)
	wpsAnonByHash := make(map[[32]byte]string)
	wpsPairID := make(map[string]string)
	var generatedPivotCaches []xlsxPivotCacheWriteRef
	var slicerCacheTargets []string
	var timelineCacheTargets []string
	var allPersons []WorkbookPerson
	personIDByAuthor := make(map[string]string)
	personSeenID := make(map[string]bool)
	usedPersonUpper := make(map[string]bool)
	knownPersonByID := make(map[string]WorkbookPerson, len(wb.People))
	knownPersonByAuthor := make(map[string]WorkbookPerson, len(wb.People))
	for _, p := range wb.People {
		if p.ID != "" {
			usedPersonUpper[strings.ToUpper(p.ID)] = true
			if _, ok := knownPersonByID[p.ID]; !ok {
				knownPersonByID[p.ID] = p
			}
			if p.DisplayName != "" {
				if _, ok := knownPersonByAuthor[p.DisplayName]; !ok {
					knownPersonByAuthor[p.DisplayName] = p
				}
			}
		}
	}
	usedCommentGUIDs := make(map[string]bool)
	for _, sh := range sheets {
		if sh == nil {
			continue
		}
		for _, cm := range sh.Comments {
			if cm.PersonID != "" {
				usedPersonUpper[strings.ToUpper(cm.PersonID)] = true
			}
			if cm.ID != "" {
				usedCommentGUIDs[strings.ToUpper(cm.ID)] = true
			}
			if cm.ParentID != "" {
				usedCommentGUIDs[strings.ToUpper(cm.ParentID)] = true
			}
			for _, mt := range cm.Mentions {
				if mt.PersonID != "" {
					usedPersonUpper[strings.ToUpper(mt.PersonID)] = true
				}
				if mt.MentionID != "" {
					usedCommentGUIDs[strings.ToUpper(mt.MentionID)] = true
				}
			}
		}
	}
	nextPersonSeq := 0
	nextCommentSeq := 0
	nextMentionSeq := 0
	emittedCommentGUIDs := make(map[string]bool)
	ensurePerson := func(author, pid string) string {
		if pid != "" {
			u := strings.ToUpper(pid)
			if !personSeenID[u] {
				personSeenID[u] = true
				usedPersonUpper[u] = true
				p, ok := knownPersonByID[pid]
				if !ok {
					dn := author
					if dn == "" {
						dn = "User"
					}
					p = WorkbookPerson{ID: pid, DisplayName: dn, ProviderID: "None"}
				}
				allPersons = append(allPersons, p)
				if p.DisplayName != "" {
					if _, exists := personIDByAuthor[p.DisplayName]; !exists {
						personIDByAuthor[p.DisplayName] = pid
					}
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
		if known, ok := knownPersonByAuthor[author]; ok && known.ID != "" {
			u := strings.ToUpper(known.ID)
			if !personSeenID[u] {
				personSeenID[u] = true
				usedPersonUpper[u] = true
				allPersons = append(allPersons, known)
			}
			personIDByAuthor[author] = known.ID
			return known.ID
		}
		var newID string
		for {
			nextPersonSeq++
			cand := "{10000000-0000-0000-0000-" + xlsxFormatPad12(nextPersonSeq) + "}"
			u := strings.ToUpper(cand)
			if !usedPersonUpper[u] {
				usedPersonUpper[u] = true
				personSeenID[u] = true
				newID = cand
				break
			}
		}
		personIDByAuthor[author] = newID
		allPersons = append(allPersons, WorkbookPerson{ID: newID, DisplayName: author, ProviderID: "None"})
		return newID
	}
	if activeSheet < 0 || activeSheet >= len(sheets) {
		activeSheet = 0
	}
	sheetIDs := make([]int, len(sheets))
	usedSheetIDs := make(map[int]bool, len(sheets))
	maxSheetID := 0
	for si, sh := range sheets {
		if sh != nil && sh.origSheetID > 0 && !usedSheetIDs[sh.origSheetID] {
			sheetIDs[si] = sh.origSheetID
			usedSheetIDs[sh.origSheetID] = true
			if sh.origSheetID > maxSheetID {
				maxSheetID = sh.origSheetID
			}
		}
	}
	nextSheetID := maxSheetID + 1
	for si := range sheets {
		if sheetIDs[si] == 0 {
			for usedSheetIDs[nextSheetID] {
				nextSheetID++
			}
			sheetIDs[si] = nextSheetID
			usedSheetIDs[nextSheetID] = true
			nextSheetID++
		}
	}
	var asyncCCXML []byte
	var asyncCCDone chan struct{}
	if wb.dirtyData || len(wb.CalcChain) == 0 {
		totalRowsForCC := 0
		hasAnyFormulaForCC := false
		for _, sh := range sheets {
			if sh != nil {
				totalRowsForCC += len(sh.Rows)
				if sh.hasFormula {
					hasAnyFormulaForCC = true
				}
			}
		}
		if hasAnyFormulaForCC && totalRowsForCC >= 256 {
			var cachedGraph *xlsxFormulaDepGraph
			if !wb.dirtyFull && wb.depGraph != nil && wb.depGraph.valid {
				cachedGraph = wb.depGraph
			}
			asyncCCDone = make(chan struct{})
			go func() {
				asyncCCXML = xlsxBuildTopoCalcChainXML(sheets, sheetIDs, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties, cachedGraph)
				close(asyncCCDone)
			}()
			defer func() {
				if asyncCCDone != nil {
					<-asyncCCDone
				}
			}()
		}
	}
	sheetViewSeq := 0
	normalSheetCount := 0
	totalNormalRows := 0
	for _, sh := range sheets {
		if sh == nil || !sh.IsChartSheet {
			normalSheetCount++
			if sh != nil {
				totalNormalRows += len(sh.Rows)
			}
		}
	}
	useParallelSheets := normalSheetCount > 1 && totalNormalRows >= 256 && runtime.GOMAXPROCS(0) > 1
	var pendingWS []xlsxPendingSheetBuild
	if useParallelSheets {
		pendingWS = make([]xlsxPendingSheetBuild, 0, normalSheetCount)
		if len(sb.namedStyles) > 0 && len(sb.namedStyleXfIdx) == 0 {
			sb.initNamedStyleMap()
		}
	}
	for i, sh := range sheets {
		if sh == nil {
			sh = &Sheet{Name: names[i], PageSetup: DefaultSheetPageSetup(), MaxRow: -1, MaxCol: -1}
		}
		var sheetPart, sheetRelTarget, sheetRelType, sheetCT string
		if sh.IsChartSheet {
			csSeq++
			csStr := strconv.Itoa(csSeq)
			sheetPart = "xl/chartsheets/sheet" + csStr + ".xml"
			sheetRelTarget = "chartsheets/sheet" + csStr + ".xml"
			sheetRelType = xlsxRelChartsheet
			sheetCT = xlsxCTChartsheet
		} else {
			wsSeq++
			wsStr := strconv.Itoa(wsSeq)
			sheetPart = "xl/worksheets/sheet" + wsStr + ".xml"
			sheetRelTarget = "worksheets/sheet" + wsStr + ".xml"
			sheetRelType = xlsxRelWorksheet
			sheetCT = xlsxCTWorksheet
		}
		opc.addPartRel("xl/workbook.xml", "rId"+strconv.Itoa(i+1), sheetRelType, sheetRelTarget)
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
					nextCRel := 1
					usRID := ""
					if len(sc.Chart.UserShapesXML) > 0 && !isEx {
						drawingSeq++
						usPart := fmt.Sprintf("xl/drawings/drawing%d.xml", drawingSeq)
						opc.addPart(usPart, xlsxCTDrawing, bytes.Clone(sc.Chart.UserShapesXML))
						usRID = "rId" + strconv.Itoa(nextCRel)
						nextCRel++
						opc.addPartRel(chartPart, usRID, chartRelTypeUserShapes, fmt.Sprintf("../drawings/drawing%d.xml", drawingSeq))
					}
					opc.addPart(chartPart, ct, buildChartSpaceXMLWithRels(sc.Chart, "", usRID))
					if stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
						chartStyleSeq++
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
			csXML, err := xlsxBuildChartSheetXML(sh, i, activeSheet, sRels.drawingRID, sRels.legacyDrawingHFRID)
			if err != nil {
				return nil, err
			}
			opc.addPart(sheetPart, sheetCT, csXML)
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
		if keptDrawingSheets[i] {
			sRels.drawingRID = allocSheetRID()
			opc.addPartRel(sheetPart, sRels.drawingRID, xlsxRelDrawing, xlsxRelPathBetween(path.Dir(sheetPart), sh.origDrawingPath))
		} else if len(validImgs) > 0 || len(sh.Shapes) > 0 || len(validCharts) > 0 || len(sh.Slicers) > 0 || len(sh.Timelines) > 0 {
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
					fbPNG := xlsxRasterizeSVGFallbackPNG(img.Data, img.Width, img.Height)
					pngPart, _, pngRel, pngExt, pngMime, pngNew := mediaPool.alloc(fbPNG, "png")
					if pngNew {
						opc.setDefaultContentType(pngExt, pngMime)
						opc.addPart(pngPart, "", fbPNG)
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
				nextCRel := 1
				usRID := ""
				if len(sc.Chart.UserShapesXML) > 0 && !isEx {
					drawingSeq++
					usPart := fmt.Sprintf("xl/drawings/drawing%d.xml", drawingSeq)
					opc.addPart(usPart, xlsxCTDrawing, bytes.Clone(sc.Chart.UserShapesXML))
					usRID = "rId" + strconv.Itoa(nextCRel)
					nextCRel++
					opc.addPartRel(chartPart, usRID, chartRelTypeUserShapes, fmt.Sprintf("../drawings/drawing%d.xml", drawingSeq))
				}
				opc.addPart(chartPart, ct, buildChartSpaceXMLWithRels(sc.Chart, "", usRID))
				if stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
					chartStyleSeq++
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
			drawHooks := xlsxDrawingRelHooks{
				addImage: func(data []byte, format string) string {
					if len(data) == 0 {
						return ""
					}
					mediaPart, _, relSub, mExt, mMime, isNew := mediaPool.alloc(data, format)
					if isNew {
						opc.setDefaultContentType(mExt, mMime)
						opc.addPart(mediaPart, "", data)
					}
					rid := allocDrawRID()
					opc.addPartRel(drawPart, rid, relTypeImage, relSub)
					return rid
				},
				addLink: func(uri string) string {
					if strings.TrimSpace(uri) == "" {
						return ""
					}
					rid := allocDrawRID()
					opc.addPartRelWithMode(drawPart, rid, relTypeHyperlink, uri, "External")
					return rid
				},
				addSmartArt: func(parts *SmartArtParts) (string, string, string, string) {
					if parts == nil {
						return "", "", "", ""
					}
					for {
						diagramSeq++
						numStr := strconv.Itoa(diagramSeq)
						if !opc.hasPart("xl/diagrams/data"+numStr+".xml") &&
							!opc.hasPart("xl/diagrams/layout"+numStr+".xml") &&
							!opc.hasPart("xl/diagrams/quickStyle"+numStr+".xml") &&
							!opc.hasPart("xl/diagrams/colors"+numStr+".xml") &&
							!opc.hasPart("xl/diagrams/drawing"+numStr+".xml") {
							break
						}
					}
					partsCopy := *parts
					var drRID string
					if len(partsCopy.DrawingXML) > 0 {
						drRID = allocDrawRID()
						if len(partsCopy.DataXML) > 0 {
							partsCopy.DataXML = pptxRewriteDataModelDrawingRelID(partsCopy.DataXML, drRID)
						}
					}
					dataTgt, loTgt, qsTgt, csTgt, drTgt := writeSmartArtParts(opc, "xl", diagramSeq, &partsCopy)
					var dmRID, loRID, qsRID, csRID string
					if dataTgt != "" {
						dmRID = allocDrawRID()
						opc.addPartRel(drawPart, dmRID, relTypeDiagramData, xlsxRelPathBetween(path.Dir(drawPart), dataTgt))
					}
					if loTgt != "" {
						loRID = allocDrawRID()
						opc.addPartRel(drawPart, loRID, relTypeDiagramLayout, xlsxRelPathBetween(path.Dir(drawPart), loTgt))
					}
					if qsTgt != "" {
						qsRID = allocDrawRID()
						opc.addPartRel(drawPart, qsRID, relTypeDiagramQuickStyle, xlsxRelPathBetween(path.Dir(drawPart), qsTgt))
					}
					if csTgt != "" {
						csRID = allocDrawRID()
						opc.addPartRel(drawPart, csRID, relTypeDiagramColors, xlsxRelPathBetween(path.Dir(drawPart), csTgt))
					}
					if drTgt != "" {
						if drRID == "" {
							drRID = allocDrawRID()
						}
						opc.addPartRel(drawPart, drRID, relTypeDiagramDrawing, xlsxRelPathBetween(path.Dir(drawPart), drTgt))
					}
					return dmRID, loRID, qsRID, csRID
				},
			}
			opc.addPart(drawPart, xlsxCTDrawing, xlsxBuildDrawingXMLWithHooks(validImgs, imgRIDs, sh.Shapes, validCharts, chartRIDs, chartIsEx, chartFallbackRIDs, sh.Slicers, sh.Timelines, drawHooks))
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
		for ti, tbl := range sh.Tables {
			if preservedTables[[2]int{i, ti}] {
				rid := allocSheetRID()
				sRels.tableRIDs = append(sRels.tableRIDs, rid)
				opc.addPartRel(sheetPart, rid, relTypeTable, xlsxRelPathBetween(path.Dir(sheetPart), tbl.origPartPath))
				tid := tbl.ID
				if tid <= 0 {
					tid = ti + 1
				}
				tName := tbl.Name
				if tName == "" {
					tName = "Table" + strconv.Itoa(tid)
				}
				tableByName[strings.ToLower(tName)] = xlsxTableBuiltMeta{id: tid, sheet: sh, tbl: tbl}
				if tbl.DisplayName != "" {
					tableByName[strings.ToLower(tbl.DisplayName)] = xlsxTableBuiltMeta{id: tid, sheet: sh, tbl: tbl}
				}
				continue
			}
			tableSeq++
			for usedTableIDs[tableSeq] {
				tableSeq++
			}
			usedTableIDs[tableSeq] = true
			tblPart := fmt.Sprintf("xl/tables/table%d.xml", tableSeq)
			managedParts[normalizeOPCPartName(tblPart)] = true
			rid := allocSheetRID()
			sRels.tableRIDs = append(sRels.tableRIDs, rid)
			opc.addPartRel(sheetPart, rid, relTypeTable, fmt.Sprintf("../tables/table%d.xml", tableSeq))
			pendingTables = append(pendingTables, xlsxPendingTable{part: tblPart, id: tableSeq, tbl: tbl})
			if preserve && tbl.origPartPath != "" && wb.srcPkg != nil {
				if tRels, rerr := wb.srcPkg.partRelsList(tbl.origPartPath); rerr == nil {
					for _, tr := range tRels {
						if strings.EqualFold(tr.TargetMode, "External") {
							opc.addPartRelWithMode(tblPart, tr.ID, tr.Type, tr.Target, tr.TargetMode)
						} else if tr.Target != "" {
							absTgt := wb.srcPkg.resolveTarget(tbl.origPartPath, tr.Target)
							if wb.srcPkg.hasPart(absTgt) {
								opc.addPartRel(tblPart, tr.ID, tr.Type, xlsxRelPathBetween(path.Dir(tblPart), absTgt))
							}
						}
					}
				}
			}
			tName := tbl.Name
			if tName == "" {
				tName = "Table" + strconv.Itoa(tableSeq)
			}
			tableByName[strings.ToLower(tName)] = xlsxTableBuiltMeta{id: tableSeq, sheet: sh, tbl: tbl}
			if tbl.DisplayName != "" {
				tableByName[strings.ToLower(tbl.DisplayName)] = xlsxTableBuiltMeta{id: tableSeq, sheet: sh, tbl: tbl}
			}
		}
		for pi, pt := range sh.PivotTables {
			if preservedPivots[[2]int{i, pi}] {
				relTarget := strings.TrimPrefix(pt.origPartPath, "xl/")
				if !strings.HasPrefix(relTarget, "../") {
					relTarget = "../" + relTarget
				}
				rid := allocSheetRID()
				opc.addPartRel(sheetPart, rid, xlsxRelPivotTable, relTarget)
				ptName := pt.Name
				if ptName == "" {
					ptName = fmt.Sprintf("PivotTable%d", pt.CacheID)
				}
				fieldLabels := make(map[string][]string, len(pt.Fields))
				for _, f := range pt.Fields {
					if f.Name != "" {
						fieldLabels[strings.ToLower(f.Name)] = append([]string(nil), f.Items...)
					}
				}
				pivotByName[strings.ToLower(ptName)] = xlsxPivotBuiltMeta{
					cacheID:     pt.CacheID,
					tabID:       i + 1,
					fieldLabels: fieldLabels,
				}
				continue
			}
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
				ptName = "PivotTable" + strconv.Itoa(cacheID)
			}
			pivotByName[strings.ToLower(ptName)] = xlsxPivotBuiltMeta{
				cacheID:     cacheID,
				tabID:       i + 1,
				fieldLabels: fieldLabels,
			}
		}
		if keptSlicerSheets[i] {
			for _, sp := range sh.origSlicerPaths {
				rid := allocSheetRID()
				sRels.slicerRIDs = append(sRels.slicerRIDs, rid)
				opc.addPartRel(sheetPart, rid, xlsxRelSlicer, xlsxRelPathBetween(path.Dir(sheetPart), sp))
			}
		} else {
			for _, sl := range sh.Slicers {
				slicerSeq++
				slPart := fmt.Sprintf("xl/slicers/slicer%d.xml", slicerSeq)
				managedParts[normalizeOPCPartName(slPart)] = true
				opc.addPart(slPart, xlsxCTSlicer, xlsxBuildSlicerXML(sl, slicerSeq))
				rid := allocSheetRID()
				sRels.slicerRIDs = append(sRels.slicerRIDs, rid)
				opc.addPartRel(sheetPart, rid, xlsxRelSlicer, fmt.Sprintf("../slicers/slicer%d.xml", slicerSeq))
				pendingSlicers = append(pendingSlicers, xlsxPendingSlicer{id: slicerSeq, sl: sl, sheet: sh})
			}
		}
		if keptTimelineSheets[i] {
			for _, tp := range sh.origTimelinePaths {
				rid := allocSheetRID()
				sRels.timelineRIDs = append(sRels.timelineRIDs, rid)
				opc.addPartRel(sheetPart, rid, xlsxRelTimeline, xlsxRelPathBetween(path.Dir(sheetPart), tp))
			}
		} else {
			for _, tl := range sh.Timelines {
				timelineSeq++
				rid := allocSheetRID()
				sRels.timelineRIDs = append(sRels.timelineRIDs, rid)
				opc.addPartRel(sheetPart, rid, xlsxRelTimeline, fmt.Sprintf("../timelines/timeline%d.xml", timelineSeq))
				pendingTimelines = append(pendingTimelines, xlsxPendingTimeline{id: timelineSeq, tl: tl})
			}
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
			cpStr := strconv.Itoa(customPropSeq)
			cpPart := "xl/customProperty" + cpStr + ".bin"
			payload := cp.Data
			if len(payload) == 0 {
				payload = []byte(cp.Value)
			}
			opc.addPart(cpPart, "application/octet-stream", payload)
			rid := allocSheetRID()
			sRels.customPropRIDs = append(sRels.customPropRIDs, rid)
			opc.addPartRel(sheetPart, rid, xlsxRelCustomProperty, "../customProperty"+cpStr+".bin")
		}
		if len(sh.CollabViews) > 0 {
			sheetViewSeq++
			svStr := strconv.Itoa(sheetViewSeq)
			svPart := "xl/namedSheetViews/namedSheetView" + svStr + ".xml"
			opc.addPart(svPart, xlsxCTSheetViews, xlsxBuildNamedSheetViewsXML(sh.CollabViews, sb, wb.srcDxfs))
			rid := allocSheetRID()
			opc.addPartRel(sheetPart, rid, xlsxRelSheetView, "../namedSheetViews/namedSheetView"+svStr+".xml")
			managedParts[normalizeOPCPartName(svPart)] = true
		}
		emitExtraRels := func(extras []xlsxPreservedInlineRel) map[string]string {
			if len(extras) == 0 {
				return nil
			}
			ridMap := make(map[string]string, len(extras))
			for _, er := range extras {
				if er.relID == "" {
					continue
				}
				if strings.EqualFold(er.targetMode, "External") && er.target != "" {
					nrid := allocSheetRID()
					opc.addPartRelWithMode(sheetPart, nrid, er.relType, er.target, "External")
					ridMap[er.relID] = nrid
					continue
				}
				payload := er.data
				if len(payload) == 0 && preserve && wb.srcPkg != nil && er.target != "" {
					if raw, rerr := wb.srcPkg.readPart(er.target); rerr == nil {
						payload = raw
					}
				}
				if len(payload) == 0 {
					continue
				}
				if matchRelType(er.relType, relTypeImage) {
					mediaPart, _, relSub, ext, mime, isNew := mediaPool.alloc(payload, strings.TrimPrefix(path.Ext(er.target), "."))
					if isNew {
						opc.setDefaultContentType(ext, mime)
						opc.addPart(mediaPart, "", payload)
					}
					nrid := allocSheetRID()
					opc.addPartRel(sheetPart, nrid, relTypeImage, relSub)
					ridMap[er.relID] = nrid
				} else if er.target != "" {
					partClean := cleanOPCPartPath(er.target)
					ct := er.contentType
					if ct == "" {
						ct = "application/octet-stream"
					}
					opc.addPart(partClean, ct, payload)
					managedParts[normalizeOPCPartName(partClean)] = true
					nrid := allocSheetRID()
					opc.addPartRel(sheetPart, nrid, er.relType, xlsxRelPathBetween(path.Dir(sheetPart), partClean))
					ridMap[er.relID] = nrid
				}
			}
			return ridMap
		}
		for _, ole := range sh.OLEObjects {
			sRels.oleExtraRIDs = append(sRels.oleExtraRIDs, emitExtraRels(ole.extraRels))
			relType := ole.RelType
			if relType == "" {
				relType = xlsxRelOLEObject
			}
			if strings.EqualFold(ole.TargetMode, "External") && ole.Target != "" {
				rid := allocSheetRID()
				sRels.oleRIDs = append(sRels.oleRIDs, rid)
				opc.addPartRelWithMode(sheetPart, rid, relType, ole.Target, "External")
				continue
			}
			if len(ole.Data) > 0 || ole.Target != "" {
				oleSeq++
				ext := path.Ext(ole.Target)
				if ext == "" {
					ext = ".bin"
				}
				olePart := fmt.Sprintf("xl/embeddings/oleObject%d%s", oleSeq, ext)
				ct := ole.ContentType
				if ct == "" {
					ct = xlsxCTOLEObject
				}
				payload := ole.Data
				if len(payload) == 0 && preserve && wb.srcPkg != nil && ole.Target != "" {
					if raw, rerr := wb.srcPkg.readPart(ole.Target); rerr == nil {
						payload = raw
					}
				}
				opc.addPart(olePart, ct, payload)
				managedParts[normalizeOPCPartName(olePart)] = true
				if ole.Target != "" {
					managedParts[normalizeOPCPartName(ole.Target)] = true
				}
				rid := allocSheetRID()
				sRels.oleRIDs = append(sRels.oleRIDs, rid)
				opc.addPartRel(sheetPart, rid, relType, fmt.Sprintf("../embeddings/oleObject%d%s", oleSeq, ext))
			} else {
				sRels.oleRIDs = append(sRels.oleRIDs, "")
			}
		}
		for _, ax := range sh.ActiveXControls {
			sRels.activeXExtraRIDs = append(sRels.activeXExtraRIDs, emitExtraRels(ax.extraRels))
			activeXSeq++
			relType := ax.RelType
			if relType == "" {
				relType = xlsxRelControl
			}
			axPart := fmt.Sprintf("xl/activeX/activeX%d.xml", activeXSeq)
			ct := ax.ContentType
			if ct == "" {
				ct = xlsxCTActiveX
			}
			payload := ax.Data
			if len(payload) == 0 && preserve && wb.srcPkg != nil && ax.Target != "" {
				if raw, rerr := wb.srcPkg.readPart(ax.Target); rerr == nil {
					payload = raw
				}
			}
			opc.addPart(axPart, ct, payload)
			managedParts[normalizeOPCPartName(axPart)] = true
			if ax.Target != "" {
				managedParts[normalizeOPCPartName(ax.Target)] = true
				if preserve && wb.srcPkg != nil {
					if axRels, rerr := wb.srcPkg.partRelsList(ax.Target); rerr == nil {
						for _, subRel := range axRels {
							subTarget := wb.srcPkg.resolveTarget(ax.Target, subRel.Target)
							if subData, serr := wb.srcPkg.readPart(subTarget); serr == nil {
								subName := path.Base(subTarget)
								newSubPart := "xl/activeX/" + subName
								subCT := wb.srcPkg.contentType(subTarget)
								if subCT == "" {
									subCT = xlsxCTActiveXBin
								}
								opc.addPart(newSubPart, subCT, subData)
								managedParts[normalizeOPCPartName(newSubPart)] = true
								managedParts[normalizeOPCPartName(subTarget)] = true
								opc.addPartRel(axPart, subRel.ID, subRel.Type, subName)
							}
						}
					}
				}
			}
			rid := allocSheetRID()
			sRels.activeXRIDs = append(sRels.activeXRIDs, rid)
			opc.addPartRel(sheetPart, rid, relType, fmt.Sprintf("../activeX/activeX%d.xml", activeXSeq))
		}
		if keptQTSheets[i] {
			for _, qp := range sh.origQueryTablePaths {
				rid := allocSheetRID()
				opc.addPartRel(sheetPart, rid, xlsxRelQueryTable, xlsxRelPathBetween(path.Dir(sheetPart), qp))
			}
		} else {
			for _, qt := range sh.QueryTables {
				queryTableSeq++
				qtPart := fmt.Sprintf("xl/queryTables/queryTable%d.xml", queryTableSeq)
				opc.addPart(qtPart, xlsxCTQueryTable, xlsxBuildQueryTableXML(qt, queryTableSeq))
				managedParts[normalizeOPCPartName(qtPart)] = true
				rid := allocSheetRID()
				opc.addPartRel(sheetPart, rid, xlsxRelQueryTable, fmt.Sprintf("../queryTables/queryTable%d.xml", queryTableSeq))
			}
		}
		var legacyList []SheetComment
		if len(sh.Comments) > 0 {
			var threadedList []SheetComment
			seenThreadedCell := make(map[xlsxMergeKey]bool)
			for _, cm := range sh.Comments {
				if cm.Threaded || cm.ID != "" || cm.ParentID != "" || cm.PersonID != "" || cm.Done || cm.Date != "" {
					cm.Threaded = true
					cm.PersonID = ensurePerson(cm.Author, cm.PersonID)
					if len(cm.Mentions) > 0 {
						mentions := make([]SheetCommentMention, len(cm.Mentions))
						for mi, mt := range cm.Mentions {
							if mt.PersonID != "" {
								_ = ensurePerson("", mt.PersonID)
							}
							mentions[mi] = mt
						}
						cm.Mentions = mentions
					}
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
				detDT := ""
				if cfg.deterministic {
					detDT = cfg.effectiveDeterministicModTime().UTC().Format("2006-01-02T15:04:05.00")
				}
				opc.addPart(tcPart, xlsxCTThreadedComments, xlsxBuildThreadedCommentsXMLWithUsed(threadedList, personIDByAuthor, detDT, emittedCommentGUIDs, usedCommentGUIDs, &nextCommentSeq, &nextMentionSeq))
			}
			if len(legacyList) > 0 {
				legacyList = xlsxDedupLegacyComments(legacyList)
				commentSeq++
				cmPart := fmt.Sprintf("xl/comments%d.xml", commentSeq)
				rid := allocSheetRID()
				opc.addPartRel(sheetPart, rid, relTypeComments, fmt.Sprintf("../comments%d.xml", commentSeq))
				opc.addPart(cmPart, xlsxCTComments, xlsxBuildCommentsXML(legacyList))
			}
		}
		if len(legacyList) > 0 || len(sh.FormControls) > 0 || len(sh.OLEObjects) > 0 || len(sh.ActiveXControls) > 0 || len(sh.vmlRaw) > 0 {
			vmlSeq++
			vmlPart := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlSeq)
			opc.setDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
			sRels.legacyDrawingRID = allocSheetRID()
			opc.addPartRel(sheetPart, sRels.legacyDrawingRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlSeq))
			ctrlBase := max(2049, 1025+len(legacyList))
			sRels.ctrlShapeIDStart = ctrlBase
			vmlExtra := sh.vmlRaw
			if len(sh.vmlRels) > 0 && len(vmlExtra) > 0 {
				vmlRIDMap := make(map[string]string, len(sh.vmlRels))
				nextVMLRID := 1
				for _, vr := range sh.vmlRels {
					if vr.relID == "" {
						continue
					}
					nrid := "rId" + strconv.Itoa(nextVMLRID)
					nextVMLRID++
					if strings.EqualFold(vr.targetMode, "External") && vr.target != "" {
						opc.addPartRelWithMode(vmlPart, nrid, vr.relType, vr.target, "External")
						vmlRIDMap[vr.relID] = nrid
						continue
					}
					payload := vr.data
					if len(payload) == 0 && preserve && wb.srcPkg != nil && vr.target != "" {
						if raw, rerr := wb.srcPkg.readPart(vr.target); rerr == nil {
							payload = raw
						}
					}
					if len(payload) == 0 {
						continue
					}
					if matchRelType(vr.relType, relTypeImage) {
						mediaPart, _, relSub, ext, mime, isNew := mediaPool.alloc(payload, strings.TrimPrefix(path.Ext(vr.target), "."))
						if isNew {
							opc.setDefaultContentType(ext, mime)
							opc.addPart(mediaPart, "", payload)
						}
						opc.addPartRel(vmlPart, nrid, relTypeImage, relSub)
						vmlRIDMap[vr.relID] = nrid
					} else if vr.target != "" {
						partClean := cleanOPCPartPath(vr.target)
						ct := vr.contentType
						if ct == "" {
							ct = "application/octet-stream"
						}
						opc.addPart(partClean, ct, payload)
						managedParts[normalizeOPCPartName(partClean)] = true
						opc.addPartRel(vmlPart, nrid, vr.relType, xlsxRelPathBetween(path.Dir(vmlPart), partClean))
						vmlRIDMap[vr.relID] = nrid
					}
				}
				vmlExtra = xlsxReplaceRelIDsInRawXML(vmlExtra, "", "", vmlRIDMap)
			}
			opc.addPart(vmlPart, "", xlsxBuildVMLWithControls(legacyList, sh.FormControls, ctrlBase, vmlExtra, sh.OLEObjects, sh.ActiveXControls))
		}
		var hlCoords []xlsxMergeKey
		var richImgCoords []xlsxMergeKey
		var richFieldCoords []xlsxMergeKey
		var wpsCoords []xlsxMergeKey
		var metaCoords []xlsxMergeKey
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				if cell.linkURI() == "" && !cell.hasFlag(cellFlagIsPython) && !cell.DynamicArray && cell.image() == nil && cell.richValue() == nil && cell.origCM() == 0 && cell.origVM() == 0 && (cell.formula() == "" || !xlsxFormulaHasPythonCall(cell.formula())) {
					continue
				}
				metaCoords = append(metaCoords, xlsxMergeKey{row: r, col: c})
			}
		}
		if len(metaCoords) > 1 {
			sort.Slice(metaCoords, func(a, b int) bool {
				if metaCoords[a].row != metaCoords[b].row {
					return metaCoords[a].row < metaCoords[b].row
				}
				return metaCoords[a].col < metaCoords[b].col
			})
		}
		for _, k := range metaCoords {
			r, c := k.row, k.col
			cell := sh.Rows[r][c]
			if !cell.hasFlag(cellFlagFormulaLink) && cell.linkURI() != "" {
				coveredByRange := false
				for _, rhl := range sh.rangeHyperlinks {
					if r >= rhl.rng.StartRow && r <= rhl.rng.EndRow && c >= rhl.rng.StartCol && c <= rhl.rng.EndCol && cell.linkURI() == rhl.uri && cell.linkLocation() == rhl.location && cell.linkTooltip() == rhl.tooltip {
						coveredByRange = true
						break
					}
				}
				if !coveredByRange {
					hlCoords = append(hlCoords, k)
				}
			}
			isPy := cell.hasFlag(cellFlagIsPython) || xlsxFormulaHasPythonCall(cell.formula())
			if cell.DynamicArray {
				if preserve && len(origMeta.metaXML) > 0 {
					if cell.origCM() > 0 {
						sRels.cellCMs[k] = cell.origCM()
					} else {
						sRels.cellCMs[k] = globalDACMIndex
					}
				} else {
					dp := xlsxDynamicArrayProp{fDynamic: true, fCollapsed: false}
					if cell.hasFlag(cellFlagDAHasProps) {
						dp = xlsxDynamicArrayProp{fDynamic: cell.hasFlag(cellFlagDADynamic), fCollapsed: cell.hasFlag(cellFlagDACollapsed)}
					}
					idx, exists := daPropIdx[dp]
					if !exists {
						idx = len(daPropList) + 1
						daPropIdx[dp] = idx
						daPropList = append(daPropList, dp)
					}
					sRels.cellCMs[k] = idx
				}
			} else if isPy {
				if preserve && len(origMeta.metaXML) > 0 && cell.origCM() > 0 {
					sRels.cellCMs[k] = cell.origCM()
				} else {
					hasPythonCM = true
					sRels.cellCMs[k] = globalPyCMIndex
				}
			} else if preserve && len(origMeta.metaXML) > 0 && cell.origCM() > 0 {
				sRels.cellCMs[k] = cell.origCM()
			}
			if cell.image() != nil && len(cell.image().Data) > 0 {
				if cell.image().WPSMode {
					wpsCoords = append(wpsCoords, k)
				} else if preserve && len(origMeta.metaXML) > 0 && cell.origVM() > 0 && cell.origRich() != nil && cell.origRich().hasImg && cell.image().Alt == cell.origRich().imgAlt && sha256.Sum256(cell.image().Data) == cell.origRich().imgHash {
					sRels.cellVMs[k] = cell.origVM()
				} else {
					richImgCoords = append(richImgCoords, k)
				}
			} else if cell.richValue() != nil {
				if preserve && len(origMeta.metaXML) > 0 && cell.origVM() > 0 && cell.origRich() != nil && cell.origRich().richValue != nil && xlsxCellRichValueEqual(cell.richValue(), cell.origRich().richValue) {
					sRels.cellVMs[k] = cell.origVM()
				} else {
					richFieldCoords = append(richFieldCoords, k)
				}
			} else if preserve && len(origMeta.metaXML) > 0 && cell.origVM() > 0 && (cell.origRich() == nil || (!cell.origRich().hasImg && cell.origRich().richValue == nil)) {
				sRels.cellVMs[k] = cell.origVM()
			}
		}
		sort.Slice(richImgCoords, func(a, b int) bool {
			if richImgCoords[a].row != richImgCoords[b].row {
				return richImgCoords[a].row < richImgCoords[b].row
			}
			return richImgCoords[a].col < richImgCoords[b].col
		})
		sort.Slice(richFieldCoords, func(a, b int) bool {
			if richFieldCoords[a].row != richFieldCoords[b].row {
				return richFieldCoords[a].row < richFieldCoords[b].row
			}
			return richFieldCoords[a].col < richFieldCoords[b].col
		})
		vmBaseOffset := 0
		if preserve && len(origMeta.metaXML) > 0 {
			vmBaseOffset = origMeta.vmCount
		}
		for _, k := range richImgCoords {
			ci := sh.Rows[k.row][k.col].image()
			mediaPart, _, relSub, ext, mime, isNew := mediaPool.alloc(ci.Data, ci.Format)
			if isNew {
				opc.setDefaultContentType(ext, mime)
				opc.addPart(mediaPart, "", ci.Data)
			}
			richKey := "I\x00" + relSub + "\x00" + ci.Alt + "\x00" + strconv.Itoa(ci.CalcOrigin)
			if vm, ok := richItemIdx[richKey]; ok {
				sRels.cellVMs[k] = vm
				continue
			}
			richItems = append(richItems, xlsxRichValueWriteItem{
				img: xlsxRichImageWriteItem{
					mediaTarget: relSub,
					alt:         ci.Alt,
					calcOrigin:  ci.CalcOrigin,
				},
			})
			vm := vmBaseOffset + len(richItems)
			richItemIdx[richKey] = vm
			sRels.cellVMs[k] = vm
		}
		for _, k := range richFieldCoords {
			curCell := sh.Rows[k.row][k.col]
			if curCell.richValue() != nil {
				rvIdx := xlsxAppendRichValueItems(&richItems, vmBaseOffset, curCell.richValue(), nil)
				sRels.cellVMs[k] = rvIdx + 1
			}
		}
		sort.Slice(wpsCoords, func(a, b int) bool {
			if wpsCoords[a].row != wpsCoords[b].row {
				return wpsCoords[a].row < wpsCoords[b].row
			}
			return wpsCoords[a].col < wpsCoords[b].col
		})
		for _, k := range wpsCoords {
			ci := sh.Rows[k.row][k.col].image()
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
		for _, rhl := range sh.rangeHyperlinks {
			if rhl.uri != "" {
				rid := allocSheetRID()
				sRels.rangeLinkRIDs = append(sRels.rangeLinkRIDs, rid)
				opc.addPartRelWithMode(sheetPart, rid, relTypeHyperlink, rhl.uri, "External")
			} else {
				sRels.rangeLinkRIDs = append(sRels.rangeLinkRIDs, "")
			}
		}
		sort.Slice(hlCoords, func(a, b int) bool {
			if hlCoords[a].row != hlCoords[b].row {
				return hlCoords[a].row < hlCoords[b].row
			}
			return hlCoords[a].col < hlCoords[b].col
		})
		for _, k := range hlCoords {
			uri := sh.Rows[k.row][k.col].linkURI()
			rid := allocSheetRID()
			sRels.linkRIDs[k] = rid
			opc.addPartRelWithMode(sheetPart, rid, relTypeHyperlink, uri, "External")
		}
		shMDW := wbMDW
		if sh.normalFontFamily != "" || sh.normalFontSize > 0 {
			shMDW = xlsxMeasureMDW(nil, sh.normalFontFamily, sh.normalFontSize)
		}
		if useParallelSheets {
			opc.addPart(sheetPart, sheetCT, nil)
			pendingWS = append(pendingWS, xlsxPendingSheetBuild{
				sh:        sh,
				sheetIdx:  i,
				sheetPart: sheetPart,
				sheetCT:   sheetCT,
				rels:      sRels,
				mdw:       shMDW,
			})
		} else {
			sheetXML, err := xlsxBuildSheetXML(sh, i, activeSheet, ss, sb, wb.srcDxfs, sRels, date1904, shMDW)
			if err != nil {
				return nil, err
			}
			opc.addPart(sheetPart, sheetCT, sheetXML)
		}
		if preserve && sh.srcPartPath != "" {
			if err := xlsxMergePreservedPartRelsTo(opc, wb.srcPkg, sh.srcPartPath, sheetPart, xlsxSkipWorksheetRels); err != nil {
				return nil, err
			}
		}
	}
	if len(pendingWS) > 0 {
		workers := runtime.GOMAXPROCS(0)
		if workers < 1 {
			workers = 1
		}
		if workers > len(pendingWS) {
			workers = len(pendingWS)
		}
		jobs := make(chan int, len(pendingWS))
		for k := range pendingWS {
			jobs <- k
		}
		close(jobs)
		var wg sync.WaitGroup
		wg.Add(workers)
		for w := 0; w < workers; w++ {
			go func() {
				defer wg.Done()
				for k := range jobs {
					p := &pendingWS[k]
					lss := xlsxNewSSBuilder()
					lsb := xlsxNewStyleBuilder(wb.NormalFontFamily, wb.normalFontScheme, wb.NormalFontSize)
					lsb.usePtrCache = true
					lsb.namedStyles = sb.namedStyles
					lsb.namedStyleXfIdx = sb.namedStyleXfIdx
					lsb.trackLocalSrc = true
					lsb.localStyleSrcs = []xlsxLocalStyleSrc{{}}
					body, patches, hypers, ps, useFit := xlsxBuildSheetBodyXML(p.sh, p.sheetIdx, activeSheet, lss, lsb, p.rels, date1904, p.mdw, true)
					p.localSS = lss
					p.localSB = lsb
					p.body = body
					p.patches = patches
					p.hyperEntries = hypers
					p.ps = ps
					p.useFit = useFit
				}
			}()
		}
		wg.Wait()
		for k := range pendingWS {
			p := &pendingWS[k]
			p.ssMap = ss.mergeFrom(p.localSS)
			p.sbMap = sb.mergeFrom(p.localSB)
		}
		patchJobs := make(chan int, len(pendingWS))
		for k := range pendingWS {
			patchJobs <- k
		}
		close(patchJobs)
		wg.Add(workers)
		for w := 0; w < workers; w++ {
			go func() {
				defer wg.Done()
				for k := range patchJobs {
					p := &pendingWS[k]
					p.body = xlsxApplySheetXMLPatches(p.body, p.patches, p.sbMap, p.ssMap)
					p.patches = nil
					p.localSS = nil
					p.localSB = nil
				}
			}()
		}
		wg.Wait()
		for k := range pendingWS {
			p := &pendingWS[k]
			finalXML, err := xlsxAppendSheetTailXML(p.body, p.sh, p.ps, p.useFit, p.rels, sb, wb.srcDxfs, p.hyperEntries)
			if err != nil {
				return nil, err
			}
			opc.addPart(p.sheetPart, p.sheetCT, finalXML)
		}
	}
	for _, ptbl := range pendingTables {
		opc.addPart(ptbl.part, xlsxCTTable, xlsxBuildTableXML(ptbl.tbl, ptbl.id, sb, wb.srcDxfs))
	}
	if len(pendingSlicers) > 0 || len(pendingTimelines) > 0 {
		pivotTabIDs := make(map[string]int, len(pivotByName))
		for pn, pm := range pivotByName {
			pivotTabIDs[pn] = pm.tabID
		}
		for _, ptl := range pendingTimelines {
			tlPart := fmt.Sprintf("xl/timelines/timeline%d.xml", ptl.id)
			tcPart := fmt.Sprintf("xl/timelineCaches/timelineCache%d.xml", ptl.id)
			managedParts[normalizeOPCPartName(tlPart)] = true
			managedParts[normalizeOPCPartName(tcPart)] = true
			tXML, tcXML := xlsxBuildTimelineParts(ptl.tl, ptl.id, pivotTabIDs)
			opc.addPart(tlPart, xlsxCTTimeline, tXML)
			opc.addPart(tcPart, xlsxCTTimelineCache, tcXML)
			timelineCacheTargets = append(timelineCacheTargets, fmt.Sprintf("timelineCaches/timelineCache%d.xml", ptl.id))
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
					for ci, cd := range tm.tbl.Columns {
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
			managedParts[normalizeOPCPartName(scPart)] = true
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
	themeUnchanged := preserve && wb.origThemePath != "" && wb.srcPkg.hasPart(wb.origThemePath) && xlsxThemesEqual(wb.Theme, wb.origThemeSnapshot)
	if !themeUnchanged && wb.Theme != nil {
		if tBytes, terr := wb.Theme.MarshalXMLBytes(); terr == nil && len(tBytes) > 0 {
			customThemeXML = tBytes
		}
	}
	origThemePart := wb.origThemePath
	if origThemePart == "" {
		origThemePart = "xl/theme/theme1.xml"
	}
	hasOrigTheme := preserve && wb.srcPkg.hasPart(origThemePart) && (themeUnchanged || len(customThemeXML) == 0)
	if !hasOrigTheme {
		themePayload := customThemeXML
		if len(themePayload) == 0 {
			themePayload = []byte(xlsxDefaultTheme1XML)
		}
		opc.addPartRel("xl/workbook.xml", allocWBRID(), relTypeTheme, "theme/theme1.xml")
		opc.addPart("xl/theme/theme1.xml", xlsxCTTheme, themePayload)
		managedParts["xl/theme/theme1.xml"] = true
		managedParts[normalizeOPCPartName(origThemePart)] = true
	}
	origConnPath := "xl/connections.xml"
	if preserve {
		if cp := xlsxStreamFindTemplatePart(wb.srcPkg, srcWBPath, xlsxRelConnections, "xl/connections.xml"); cp != "" {
			origConnPath = cp
		}
	}
	connUnchanged := preserve && wb.srcPkg.hasPart(origConnPath) && xlsxConnectionsEqual(wb.Connections, wb.origConnections)
	skipWBRels := map[string]bool{
		xlsxRelWorksheet:     true,
		xlsxRelChartsheet:    true,
		xlsxRelStyles:        true,
		xlsxRelSharedStrings: true,
		xlsxRelPivotCacheDef: true,
		xlsxRelCalcChain:     true,
	}
	if len(keptSlicerSheets) == 0 {
		skipWBRels[xlsxRelSlicerCache] = true
	}
	if len(keptTimelineSheets) == 0 {
		skipWBRels[xlsxRelTimelineCache] = true
	}
	if !connUnchanged {
		skipWBRels[xlsxRelConnections] = true
	}
	if cfg.stripMacros {
		skipWBRels[relTypeVBAProject] = true
		skipWBRels[relTypeVBAData] = true
		skipWBRels[relTypeVBASig] = true
		if preserve && wb.srcPkg != nil {
			if wbRels, rerr := wb.srcPkg.partRelsList(srcWBPath); rerr == nil {
				for _, r := range wbRels {
					if isOPCMacroRel(wb.srcPkg, srcWBPath, r) || xlsxIsMacroOrDialogSheetRel(wb.srcPkg, srcWBPath, r) {
						skipWBRels[r.Type] = true
					}
				}
			}
		}
	}
	if stripPrinter {
		skipWBRels[relTypePrinterSettings] = true
	}
	if stripCustomXML {
		skipWBRels[relTypeCustomXML] = true
		skipWBRels[relTypeCustomXMLProps] = true
	}
	if !hasOrigTheme {
		skipWBRels[relTypeTheme] = true
	}
	sheetIDMap := make(map[int]int, len(sheets))
	for si, sh := range sheets {
		if sh != nil && sh.origSheetID > 0 {
			if _, exists := sheetIDMap[sh.origSheetID]; !exists {
				sheetIDMap[sh.origSheetID] = sheetIDs[si]
			}
		}
	}
	var wbMeta xlsxWorkbookWriteMeta
	wbMeta.calcProps = wb.CalcProperties
	wbMeta.codeName = wb.CodeName
	wbMeta.view = wb.View
	wbMeta.sheetIDs = sheetIDs
	if len(wb.CustomViews) > 0 {
		mappedViews := make([]WorkbookCustomView, len(wb.CustomViews))
		for vi, cv := range wb.CustomViews {
			if cv.ActiveSheetID > 0 {
				if len(sheetIDMap) > 0 {
					if nid, ok := sheetIDMap[cv.ActiveSheetID]; ok {
						cv.ActiveSheetID = nid
					} else {
						cv.ActiveSheetID = 0
					}
				} else if cv.ActiveSheetID > len(sheets) {
					cv.ActiveSheetID = 0
				}
			}
			mappedViews[vi] = cv
		}
		wbMeta.customViews = mappedViews
	}
	wbMeta.dirtyData = wb.dirtyData
	if len(origPivotCaches) > 0 || len(generatedPivotCaches) > 0 {
		emittedCacheIDs := make(map[int]bool, len(origPivotCaches)+len(generatedPivotCaches))
		for _, opcRef := range origPivotCaches {
			fullPath := normalizeOPCPartName(wb.srcPkg.resolveTarget(srcWBPath, opcRef.rid))
			if !keptOrigCachePaths[fullPath] || emittedCacheIDs[opcRef.cacheID] {
				continue
			}
			emittedCacheIDs[opcRef.cacheID] = true
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelPivotCacheDef, opcRef.rid)
			wbMeta.pivotCaches = append(wbMeta.pivotCaches, xlsxPivotCacheWriteRef{cacheID: opcRef.cacheID, rid: rid})
		}
		for _, gpc := range generatedPivotCaches {
			if emittedCacheIDs[gpc.cacheID] {
				continue
			}
			emittedCacheIDs[gpc.cacheID] = true
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelPivotCacheDef, gpc.rid)
			wbMeta.pivotCaches = append(wbMeta.pivotCaches, xlsxPivotCacheWriteRef{cacheID: gpc.cacheID, rid: rid})
		}
	}
	if !connUnchanged {
		managedParts["xl/connections.xml"] = true
		if len(wb.Connections) > 0 {
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelConnections, "connections.xml")
			opc.addPart("xl/connections.xml", xlsxCTConnections, xlsxBuildConnectionsXMLWithRoot(wb.Connections, wb.origConnectionsOpenTag))
		}
	}
	var ccXML []byte
	if wb.dirtyData || len(wb.CalcChain) == 0 {
		if asyncCCDone != nil {
			<-asyncCCDone
			asyncCCDone = nil
			ccXML = asyncCCXML
		} else {
			var cachedGraph *xlsxFormulaDepGraph
			if !wb.dirtyFull && wb.depGraph != nil && wb.depGraph.valid {
				cachedGraph = wb.depGraph
			}
			ccXML = xlsxBuildTopoCalcChainXML(sheets, sheetIDs, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties, cachedGraph)
		}
	} else {
		mappedCC := make([]WorkbookCalcChainEntry, 0, len(wb.CalcChain))
		for _, ce := range wb.CalcChain {
			if ce.SheetID > 0 {
				if len(sheetIDMap) > 0 {
					nid, ok := sheetIDMap[ce.SheetID]
					if !ok {
						continue
					}
					ce.SheetID = nid
				} else if ce.SheetID > len(sheets) {
					continue
				}
			}
			mappedCC = append(mappedCC, ce)
		}
		ccXML = xlsxBuildCalcChainXML(mappedCC)
	}
	if len(ccXML) > 0 {
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelCalcChain, "calcChain.xml")
		opc.addPart("xl/calcChain.xml", xlsxCTCalcChain, ccXML)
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
	var allSlicerCacheTargets []string
	seenSlicerCacheTarget := make(map[string]bool)
	if preserve && len(keptSlicerSheets) > 0 {
		if scRels, rerr := wb.srcPkg.relsByType(srcWBPath, xlsxRelSlicerCache); rerr == nil {
			for _, r := range scRels {
				absTgt := wb.srcPkg.resolveTarget(srcWBPath, r.Target)
				normTgt := normalizeOPCPartName(absTgt)
				if !keptOrigSlicerParts[normTgt] || seenSlicerCacheTarget[normTgt] {
					continue
				}
				seenSlicerCacheTarget[normTgt] = true
				allSlicerCacheTargets = append(allSlicerCacheTargets, xlsxRelPathBetween("xl", absTgt))
			}
		}
	}
	for _, tgt := range slicerCacheTargets {
		normTgt := normalizeOPCPartName("xl/" + tgt)
		if !seenSlicerCacheTarget[normTgt] {
			seenSlicerCacheTarget[normTgt] = true
			allSlicerCacheTargets = append(allSlicerCacheTargets, tgt)
		}
	}
	if len(allSlicerCacheTargets) > 0 {
		skipWBRels[xlsxRelSlicerCache] = true
		for _, tgt := range allSlicerCacheTargets {
			rid := allocWBRID()
			opc.addPartRel("xl/workbook.xml", rid, xlsxRelSlicerCache, tgt)
			wbMeta.slicerCacheRIDs = append(wbMeta.slicerCacheRIDs, rid)
		}
	}
	var allTimelineCacheTargets []string
	seenTimelineCacheTarget := make(map[string]bool)
	if preserve && len(keptTimelineSheets) > 0 {
		if tcRels, rerr := wb.srcPkg.relsByType(srcWBPath, xlsxRelTimelineCache); rerr == nil {
			for _, r := range tcRels {
				absTgt := wb.srcPkg.resolveTarget(srcWBPath, r.Target)
				normTgt := normalizeOPCPartName(absTgt)
				if !keptOrigTimelineParts[normTgt] || seenTimelineCacheTarget[normTgt] {
					continue
				}
				seenTimelineCacheTarget[normTgt] = true
				allTimelineCacheTargets = append(allTimelineCacheTargets, xlsxRelPathBetween("xl", absTgt))
			}
		}
	}
	for _, tgt := range timelineCacheTargets {
		normTgt := normalizeOPCPartName("xl/" + tgt)
		if !seenTimelineCacheTarget[normTgt] {
			seenTimelineCacheTarget[normTgt] = true
			allTimelineCacheTargets = append(allTimelineCacheTargets, tgt)
		}
	}
	if len(allTimelineCacheTargets) > 0 {
		skipWBRels[xlsxRelTimelineCache] = true
		for _, tgt := range allTimelineCacheTargets {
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
	} else {
		managedParts["xl/persons/person.xml"] = true
		skipWBRels[xlsxRelPersons] = true
		if preserve {
			if pp := xlsxStreamFindTemplatePart(wb.srcPkg, srcWBPath, xlsxRelPersons, "xl/persons/person.xml"); pp != "" {
				managedParts[normalizeOPCPartName(pp)] = true
			}
		}
	}
	if preserve && len(origMeta.metaXML) > 0 {
		needDAAppend := hasNewDAForMeta && origMeta.daCMIdx == 0
		needPyAppend := hasNewPyForMeta && origMeta.pyCMIdx == 0
		needMetaMerge := needDAAppend || needPyAppend || len(richItems) > 0
		if needMetaMerge {
			metaPart := origMeta.metaPath
			if metaPart == "" {
				metaPart = "xl/metadata.xml"
			}
			rvBaseCnt := origMeta.richValCount
			if len(origMeta.richValXML) == 0 {
				rvBaseCnt = 0
			}
			mergedMeta := xlsxStreamMergeTemplateMetadataXML(origMeta.metaXML, needDAAppend, origMeta.daCMIdx, needPyAppend, origMeta.pyCMIdx, origMeta.cmCount, origMeta.vmCount, rvBaseCnt, len(richItems))
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelMetadata, xlsxRelPathBetween("xl", metaPart))
			opc.addPart(metaPart, xlsxCTMetadata, mergedMeta)
			managedParts[normalizeOPCPartName(metaPart)] = true
			skipWBRels[xlsxRelMetadata] = true
		}
		if len(richItems) > 0 {
			structXML, rvXML, relXML, newRIDs, newImgTargets := xlsxMergeTemplateRichDataMixed(origMeta, richItems)
			rsPart := origMeta.richStructPath
			if rsPart == "" {
				rsPart = "xl/richData/rdrichvaluestructure.xml"
			}
			rvPart := origMeta.richValPath
			if rvPart == "" {
				rvPart = "xl/richData/rdrichvalue.xml"
			}
			rrPart := origMeta.richRelPath
			if rrPart == "" {
				rrPart = "xl/richData/richValueRel.xml"
			}
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValueStruct, xlsxRelPathBetween("xl", rsPart))
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValue, xlsxRelPathBetween("xl", rvPart))
			opc.addPart(rsPart, xlsxCTRichValueStruct, structXML)
			opc.addPart(rvPart, xlsxCTRichValue, rvXML)
			managedParts[normalizeOPCPartName(rsPart)] = true
			managedParts[normalizeOPCPartName(rvPart)] = true
			skipWBRels[xlsxRelRichValueStruct] = true
			skipWBRels[xlsxRelRichValue] = true
			if len(relXML) > 0 {
				opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValueRel, xlsxRelPathBetween("xl", rrPart))
				opc.addPart(rrPart, xlsxCTRichValueRel, relXML)
				if origMeta.richRelPath != "" {
					if origRels, rerr := wb.srcPkg.partRelsList(origMeta.richRelPath); rerr == nil {
						for _, or := range origRels {
							opc.addPartRelWithMode(rrPart, or.ID, or.Type, or.Target, or.TargetMode)
						}
					}
				}
				for i, tgt := range newImgTargets {
					opc.addPartRel(rrPart, newRIDs[i], relTypeImage, tgt)
				}
				managedParts[normalizeOPCPartName(rrPart)] = true
				skipWBRels[xlsxRelRichValueRel] = true
			}
		}
	} else {
		if len(daPropList) > 0 || hasPythonCM || len(richItems) > 0 {
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelMetadata, "metadata.xml")
			opc.addPart("xl/metadata.xml", xlsxCTMetadata, xlsxBuildMetadataXMLFull(daPropList, hasPythonCM, len(richItems)))
			managedParts["xl/metadata.xml"] = true
			skipWBRels[xlsxRelMetadata] = true
		}
		if len(richItems) > 0 {
			structXML, rvXML, relXML, imgTargets := xlsxBuildRichDataPartsFull(richItems)
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValueStruct, "richData/rdrichvaluestructure.xml")
			opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValue, "richData/rdrichvalue.xml")
			opc.addPart("xl/richData/rdrichvaluestructure.xml", xlsxCTRichValueStruct, structXML)
			opc.addPart("xl/richData/rdrichvalue.xml", xlsxCTRichValue, rvXML)
			managedParts["xl/richdata/rdrichvaluestructure.xml"] = true
			managedParts["xl/richdata/rdrichvalue.xml"] = true
			skipWBRels[xlsxRelRichValueStruct] = true
			skipWBRels[xlsxRelRichValue] = true
			if len(relXML) > 0 {
				opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelRichValueRel, "richData/richValueRel.xml")
				opc.addPart("xl/richData/richValueRel.xml", xlsxCTRichValueRel, relXML)
				for i, tgt := range imgTargets {
					opc.addPartRel("xl/richData/richValueRel.xml", "rId"+strconv.Itoa(i+1), relTypeImage, tgt)
				}
				managedParts["xl/richdata/richvaluerel.xml"] = true
				skipWBRels[xlsxRelRichValueRel] = true
			}
		}
	}
	if sb.hasCheckbox {
		bagPath := "xl/featurePropertyBag/featurePropertyBag.xml"
		var bagXML []byte
		if preserve {
			if origPath := xlsxStreamFindTemplatePart(wb.srcPkg, srcWBPath, xlsxRelFeaturePropertyBag, bagPath); origPath != "" {
				if origRaw, berr := wb.srcPkg.readPart(origPath); berr == nil && len(origRaw) > 0 {
					bagPath = origPath
					merged, bagIdx := xlsxMergeFeaturePropertyBagXML(origRaw)
					bagXML = merged
					sb.checkboxBagID = bagIdx
				}
			}
		}
		if len(bagXML) == 0 {
			bagXML = xlsxBuildFeaturePropertyBagXML()
			sb.checkboxBagID = 1
		}
		opc.addPartRel("xl/workbook.xml", allocWBRID(), xlsxRelFeaturePropertyBag, xlsxRelPathBetween("xl", bagPath))
		opc.addPart(bagPath, xlsxCTFeaturePropertyBag, bagXML)
		managedParts[normalizeOPCPartName(bagPath)] = true
		skipWBRels[xlsxRelFeaturePropertyBag] = true
	}
	wbXML, err := xlsxBuildWorkbookXML(sheets, names, definedNames, date1904, activeSheet, wb.Protection, wb.FileSharing, wbMeta)
	if err != nil {
		return nil, err
	}
	opc.addPart("xl/workbook.xml", wbContentType, wbXML)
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
		if cfg.hasThumbnail {
			managedRootRels[relTypeThumbnail] = true
		}
		if err := opc.copyPreservedParts(wb.srcPkg, managedParts, managedRootRels); err != nil {
			return nil, err
		}
		if stripPrinter || stripCustomXML {
			keptRoot := opc.rootRels[:0]
			for _, r := range opc.rootRels {
				if stripPrinter && isOPCPrinterSettingsRel(wb.srcPkg, "", r) {
					continue
				}
				if stripCustomXML && xlsxIsCustomXMLRel(wb.srcPkg, "", r) {
					continue
				}
				keptRoot = append(keptRoot, r)
			}
			opc.rootRels = keptRoot
		}
		if cfg.stripMacros || stripPrinter || stripCustomXML {
			for sp, rels := range opc.partRels {
				if (cfg.stripMacros && (isOPCMacroPart(sp) || xlsxIsMacroOrDialogSheetPart(sp))) || (stripPrinter && isOPCPrinterSettingsPart(sp)) || (stripCustomXML && xlsxIsCustomXMLPart(sp)) {
					delete(opc.partRels, sp)
					continue
				}
				kept := rels[:0]
				for _, r := range rels {
					if cfg.stripMacros && (isOPCMacroRel(wb.srcPkg, sp, r) || xlsxIsMacroOrDialogSheetRel(wb.srcPkg, sp, r)) {
						continue
					}
					if stripPrinter && isOPCPrinterSettingsRel(wb.srcPkg, sp, r) {
						continue
					}
					if stripCustomXML && xlsxIsCustomXMLRel(wb.srcPkg, sp, r) {
						continue
					}
					kept = append(kept, r)
				}
				if len(kept) == 0 {
					delete(opc.partRels, sp)
				} else {
					opc.partRels[sp] = kept
				}
			}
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
		m.StartRow, m.EndRow, valid = xlsxAdjustAxisRangeForInsertDelete(m.StartRow, m.EndRow, at, delta, math.MaxInt)
	} else {
		m.StartCol, m.EndCol, valid = xlsxAdjustAxisRangeForInsertDelete(m.StartCol, m.EndCol, at, delta, math.MaxInt)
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
	shiftIdx := func(v *int) {
		if *v < 0 {
			return
		}
		if delta > 0 {
			if *v >= at {
				if *v > math.MaxInt-delta {
					*v = math.MaxInt
				} else {
					*v += delta
				}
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
		shiftIdx(fRow)
		if !oneCell && *tRow >= 0 {
			shiftIdx(tRow)
		}
	} else {
		shiftIdx(fCol)
		if !oneCell && *tCol >= 0 {
			shiftIdx(tCol)
		}
	}
}

// xlsxRecomputeSheetMaxBounds 根据单元格、合并区域与结构化表格重新计算工作表最大行列边界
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
				if !strings.ContainsAny(token, "[]\\/") {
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
						needsQ := xlsxSheetNameNeedsQuotes(left) || xlsxSheetNameNeedsQuotes(right)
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

// xlsxSheetNameNeedsQuotes 判断工作表名在Excel公式引用或3D工作表引用中是否必须使用单引号包裹
// 入参: name 原始工作表名称
// 返回: bool 是否需要单引号包裹
func xlsxSheetNameNeedsQuotes(name string) bool {
	if name == "" {
		return true
	}
	if strings.EqualFold(name, "TRUE") || strings.EqualFold(name, "FALSE") {
		return true
	}
	c0 := name[0]
	if (c0 >= '0' && c0 <= '9') || c0 == '.' {
		return true
	}
	for i := 0; i < len(name); i++ {
		c := name[i]
		isIdent := (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' || c >= 0x80
		if !isIdent {
			return true
		}
	}
	if _, _, err := CellNameToCoordinates(name); err == nil {
		return true
	}
	up := strings.ToUpper(name)
	if up == "R" || up == "C" {
		return true
	}
	if up[0] == 'R' || up[0] == 'C' {
		pos := 1
		if up[0] == 'R' {
			for pos < len(up) && up[pos] >= '0' && up[pos] <= '9' {
				pos++
			}
			if pos == len(up) {
				return true
			}
			if up[pos] == 'C' {
				pos++
				for pos < len(up) && up[pos] >= '0' && up[pos] <= '9' {
					pos++
				}
				if pos == len(up) {
					return true
				}
			}
		} else {
			for pos < len(up) && up[pos] >= '0' && up[pos] <= '9' {
				pos++
			}
			if pos == len(up) {
				return true
			}
		}
	}
	return false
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

// xlsxIsValidSheetName 校验工作表名称是否非空且不含XML与公式禁用字符（不施加31字符长度限制）
// 入参: name 待校验工作表名称
// 返回: bool 名称是否合法
func xlsxIsValidSheetName(name string) bool {
	if name == "" {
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
	if len(c.richText()) > 0 {
		var sb strings.Builder
		for _, r := range c.richText() {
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

// xlsxFindSheetTextRegexp 按行列升序在单个工作表中查找匹配正则表达式的全部单元格
// 入参: s 目标工作表对象, sheetIdx 工作表零基索引, re 已编译正则表达式, out 命中结果追加切片指针
func xlsxFindSheetTextRegexp(s *Sheet, sheetIdx int, re *regexp.Regexp, out *[]CellTextMatch) {
	if s == nil || re == nil || len(s.Rows) == 0 {
		return
	}
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			txt := xlsxCellSearchText(cols[c])
			if txt != "" && re.MatchString(txt) {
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
	cell.ensureExtra().RichText = rich
	if cell.Extra != nil {
		cell.Extra.Formula = ""
	}
	if cell.Extra != nil {
		cell.Extra.FormulaType = ""
	}
	if cell.Extra != nil {
		cell.Extra.FormulaRef = ""
	}
	if cell.Extra != nil {
		cell.Extra.FormulaSharedIndex = -1
	}
	cell.DynamicArray = false
	if cell.Extra != nil {
		cell.Extra.SpillRef = ""
	}
	cell.IsSpill = false
	cell.IsCheckbox = false
	if cell.Extra != nil {
		cell.Extra.NumColor = nil
	}
	if len(rich) == 0 && cell.Style != nil && cell.Style.NumberFormat != "" {
		fv := xlsxFormatTextValue(plain, cell.Style.NumberFormat, nil)
		cell.Text = fv.text
		cell.ensureExtra().NumColor = fv.color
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

// xlsxAppendRichValueItems 递归将结构化CellRichValue及其嵌套对象与数组展开为richData写出条目，返回顶层0基富值索引
// 入参: items 富值写出切片指针, baseOffset 源包已有富值条数偏移, rv 待序列化结构化富值, visiting 环检测集合
// 返回: int 顶层条目在全局rvData中的0基索引
func xlsxAppendRichValueItems(items *[]xlsxRichValueWriteItem, baseOffset int, rv *CellRichValue, visiting map[*CellRichValue]struct{}) int {
	if rv == nil {
		return 0
	}
	if _, cyc := visiting[rv]; cyc {
		return 0
	}
	if visiting == nil {
		visiting = make(map[*CellRichValue]struct{}, 4)
	}
	visiting[rv] = struct{}{}
	defer delete(visiting, rv)
	var encodeVal func(v any) (string, string)
	encodeVal = func(v any) (string, string) {
		switch x := v.(type) {
		case *CellRichValue:
			childIdx := xlsxAppendRichValueItems(items, baseOffset, x, visiting)
			return "r", strconv.Itoa(childIdx)
		case []any:
			arrRV := &CellRichValue{TypeName: "_array", Array: x}
			childIdx := xlsxAppendRichValueItems(items, baseOffset, arrRV, visiting)
			return "r", strconv.Itoa(childIdx)
		case []*CellRichValue:
			arr := make([]any, len(x))
			for i, el := range x {
				arr[i] = el
			}
			arrRV := &CellRichValue{TypeName: "_array", Array: arr}
			childIdx := xlsxAppendRichValueItems(items, baseOffset, arrRV, visiting)
			return "r", strconv.Itoa(childIdx)
		case []string:
			arr := make([]any, len(x))
			for i, el := range x {
				arr[i] = el
			}
			arrRV := &CellRichValue{TypeName: "_array", Array: arr}
			childIdx := xlsxAppendRichValueItems(items, baseOffset, arrRV, visiting)
			return "r", strconv.Itoa(childIdx)
		case []float64:
			arr := make([]any, len(x))
			for i, el := range x {
				arr[i] = el
			}
			arrRV := &CellRichValue{TypeName: "_array", Array: arr}
			childIdx := xlsxAppendRichValueItems(items, baseOffset, arrRV, visiting)
			return "r", strconv.Itoa(childIdx)
		case []int:
			arr := make([]any, len(x))
			for i, el := range x {
				arr[i] = el
			}
			arrRV := &CellRichValue{TypeName: "_array", Array: arr}
			childIdx := xlsxAppendRichValueItems(items, baseOffset, arrRV, visiting)
			return "r", strconv.Itoa(childIdx)
		case int:
			return "i", strconv.Itoa(x)
		case int64:
			return "i", strconv.FormatInt(x, 10)
		case float64:
			return "d", strconv.FormatFloat(x, 'g', 15, 64)
		case bool:
			if x {
				return "b", "1"
			}
			return "b", "0"
		case string:
			return "s", x
		default:
			return "s", fmt.Sprint(x)
		}
	}
	if strings.EqualFold(rv.TypeName, "_array") || (len(rv.Array) > 0 && len(rv.Fields) == 0 && !rv.IsError) {
		keys := make([]string, len(rv.Array))
		keyTypes := make([]string, len(rv.Array))
		vals := make([]string, len(rv.Array))
		for i, el := range rv.Array {
			keys[i] = "_" + strconv.Itoa(i)
			kt, vs := encodeVal(el)
			keyTypes[i] = kt
			vals[i] = vs
		}
		*items = append(*items, xlsxRichValueWriteItem{
			isField: true,
			field: xlsxRichFieldWriteItem{
				typeName: "_array",
				keys:     keys,
				keyTypes: keyTypes,
				vals:     vals,
			},
		})
		return baseOffset + len(*items) - 1
	}
	typeName := strings.TrimSpace(rv.TypeName)
	if rv.IsError && typeName == "" {
		typeName = "_error"
	}
	if typeName == "" {
		typeName = "_richValue"
	}
	fieldMap := make(map[string]any, len(rv.Fields)+4)
	for k, v := range rv.Fields {
		fieldMap[k] = v
	}
	if rv.DisplayText != "" {
		if _, exists := fieldMap["_DisplayString"]; !exists {
			fieldMap["_DisplayString"] = rv.DisplayText
		}
	}
	if rv.IsError {
		if rv.ErrorCode != "" {
			fieldMap["_ErrorCode"] = rv.ErrorCode
		}
		if rv.ErrorMessage != "" {
			fieldMap["_ErrorMessage"] = rv.ErrorMessage
		}
		if rv.ErrorSubType != "" {
			fieldMap["_ErrorSubType"] = rv.ErrorSubType
		}
	}
	fKeys := make([]string, 0, len(fieldMap))
	for k := range fieldMap {
		fKeys = append(fKeys, k)
	}
	sort.Strings(fKeys)
	keyTypes := make([]string, len(fKeys))
	vals := make([]string, len(fKeys))
	for i, k := range fKeys {
		kt, vs := encodeVal(fieldMap[k])
		keyTypes[i] = kt
		vals[i] = vs
	}
	*items = append(*items, xlsxRichValueWriteItem{
		isField: true,
		field: xlsxRichFieldWriteItem{
			typeName: typeName,
			keys:     fKeys,
			keyTypes: keyTypes,
			vals:     vals,
		},
	})
	return baseOffset + len(*items) - 1
}

// xlsxCloneBorder 深拷贝单个CellBorder及其颜色与主题色指针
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
	if b.ThemeColor != nil {
		tc := *b.ThemeColor
		cp.ThemeColor = &tc
	}
	return &cp
}

// xlsxAppendConditionalFormattingsXML 将条件格式规则切片序列化为标准<conditionalFormatting>节点并收集x14扩展数据条
// 入参: buf 目标字节缓冲, cfs 条件格式规则切片, sb 样式构建器
// 返回: []byte 追加条件格式XML后的字节切片, []xlsxX14DataBarItem 收集到的x14增强数据条切片
func xlsxAppendConditionalFormattingsXML(buf []byte, cfs []ConditionalFormatting, sb *xlsxStyleBuilder) ([]byte, []xlsxX14DataBarItem) {
	return xlsxAppendConditionalFormattingsXMLWithDXFOffset(buf, cfs, sb, 0)
}

// xlsxAppendConditionalFormattingsXMLWithDXFOffset 按指定dxf索引偏移将条件格式规则切片序列化为<conditionalFormatting>节点并收集x14扩展数据条
// 入参: buf 目标字节缓冲, cfs 条件格式规则切片, sb 样式构建器, dxfOffset 模板模式下的原dxf数量偏移
// 返回: []byte 追加条件格式XML后的字节切片, []xlsxX14DataBarItem 收集到的x14增强数据条切片
func xlsxAppendConditionalFormattingsXMLWithDXFOffset(buf []byte, cfs []ConditionalFormatting, sb *xlsxStyleBuilder, dxfOffset int) ([]byte, []xlsxX14DataBarItem) {
	nextPrio := 1
	var x14Bars []xlsxX14DataBarItem
	for _, cf := range cfs {
		sq := strings.TrimSpace(cf.RangeRef)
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
					x14ID = "{A7E1B2C3-4D5E-4F60-8123-" + xlsxFormatHex12(len(x14Bars)+1) + "}"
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
				dxfID := dxfOffset + sb.addDXF(*rl.Style)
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
					buf = xlsxAppendColorARGBHex(buf, c)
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
					buf = xlsxAppendColorARGBHex(buf, rl.Colors[0])
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</dataBar>`...)
				needX14 := rl.DataBarGradient || rl.DataBarBorder != nil || rl.DataBarBorderColor != nil || rl.DataBarNegativeColor != nil || rl.DataBarNegativeBorderColor != nil || rl.DataBarNegativeColorSameAsPositive != nil || rl.DataBarNegativeBorderSameAsPositive != nil || rl.DataBarAxisColor != nil || rl.DataBarAxisPosition != "" || rl.DataBarDirection != "" || hasAutoVO
				if needX14 {
					x14ID := strings.TrimSpace(rl.x14ID)
					if x14ID == "" {
						x14ID = "{A7E1B2C3-4D5E-4F60-8123-" + xlsxFormatHex12(len(x14Bars)+1) + "}"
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
			if !b.hasMax && mx <= 0 {
				mx = 16383
			}
			buf = append(buf, `<brk id="`...)
			buf = strconv.AppendInt(buf, int64(b.ID), 10)
			if b.Min > 0 || b.hasMin {
				buf = append(buf, `" min="`...)
				buf = strconv.AppendInt(buf, int64(b.Min), 10)
			}
			buf = append(buf, `" max="`...)
			buf = strconv.AppendInt(buf, int64(mx), 10)
			buf = append(buf, '"')
			if b.Manual {
				buf = append(buf, ` man="1"`...)
			}
			if b.Pivot {
				buf = append(buf, ` pt="1"`...)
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
			if !b.hasMax && mx <= 0 {
				mx = 1048575
			}
			buf = append(buf, `<brk id="`...)
			buf = strconv.AppendInt(buf, int64(b.ID), 10)
			if b.Min > 0 || b.hasMin {
				buf = append(buf, `" min="`...)
				buf = strconv.AppendInt(buf, int64(b.Min), 10)
			}
			buf = append(buf, `" max="`...)
			buf = strconv.AppendInt(buf, int64(mx), 10)
			buf = append(buf, '"')
			if b.Manual {
				buf = append(buf, ` man="1"`...)
			}
			if b.Pivot {
				buf = append(buf, ` pt="1"`...)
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
		mdw := xlsxMeasureMDW(xlsxDefaultFontCatalog(), s.normalFontFamily, s.normalFontSize)
		padPx := 2.0*math.Ceil(mdw/4.0) + 1.0
		pad = math.Max((padPx+mdw)*72.0/96.0, 9.0)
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
		rot = xlsxSanitizeTextRotation(st.TextRotation)
		hAlign = strings.ToLower(strings.TrimSpace(st.Align))
		numFmt = st.NumberFormat
		numFmtID = st.NumberFormatID
		if numFmt == "" && numFmtID > 0 {
			numFmt = xlsxBuiltinNumFmts[numFmtID]
		}
	}
	cellW := 0.0
	lineCnt := 0
	if len(cell.richText()) > 0 {
		curLineW := 0.0
		for _, run := range cell.richText() {
			rLat, rEA, rCS := lat, ea, cs
			if run.FontFamily != "" {
				rLat, rEA, rCS = xlsxResolveCellFont(run.FontFamily, "", nil)
			}
			rFS := fs
			if run.FontSize > 0 {
				rFS = run.FontSize
			}
			va := strings.ToLower(strings.TrimSpace(run.FontBaseline))
			if va == "" && st != nil {
				va = strings.ToLower(strings.TrimSpace(st.FontBaseline))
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

// xlsxResolveControlToCoord 计算表单控件终点行列坐标，单格内存在有效正向偏移时保留同格坐标而不强行拉大跨度
// 入参: fromIdx 起点零基行列, toIdx 原始终点零基行列, fromOff 起点磅偏移, toOff 终点磅偏移
// 返回: int 合法终点零基行列坐标
func xlsxResolveControlToCoord(fromIdx, toIdx int, fromOff, toOff float64) int {
	if toIdx > fromIdx {
		return toIdx
	}
	if toIdx == fromIdx && xlsxFiniteOr(toOff, 0) > xlsxFiniteOr(fromOff, 0) {
		return toIdx
	}
	return fromIdx + 1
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
	emptyA := a.Type == CellEmpty && a.Text == "" && a.Raw == "" && a.formula() == ""
	emptyB := b.Type == CellEmpty && b.Text == "" && b.Raw == "" && b.formula() == ""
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

// xlsxCloneCell 深拷贝单个单元格及其样式、富文本、内嵌图片、颜色指针与结构化富值属性
// 入参: c 源单元格
// 返回: Cell 深拷贝后的单元格副本
func xlsxCloneCell(c Cell) Cell {
	cp := c
	if c.Style != nil {
		cp.Style = c.Style.Clone()
	}
	if c.Extra != nil {
		cp.Extra = xlsxCloneCellExtra(c.Extra)
	}
	return cp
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
			if !strings.EqualFold(cell.formulaType(), "shared") || cell.formulaSharedIndex() < 0 || cell.formula() == "" {
				continue
			}
			if masters == nil {
				masters = make(map[int]xlsxSharedFormulaMaster)
			}
			si := cell.formulaSharedIndex()
			isMaster := cell.formulaRef() != ""
			if isMaster {
				if rng, ok := xlsxParseRangeRef(cell.formulaRef()); ok && (rng.StartRow != r || rng.StartCol != c) {
					isMaster = false
				}
			}
			cur, exists := masters[si]
			if isMaster || (!exists && cell.sharedShiftedFormula() == "") {
				masters[si] = xlsxSharedFormulaMaster{row: r, col: c, formula: cell.formula()}
			} else if exists && cell.sharedShiftedFormula() == "" && (r < cur.row || (r == cur.row && c < cur.col)) {
				if curCell := s.Cell(cur.row, cur.col); curCell.formulaRef() == "" {
					masters[si] = xlsxSharedFormulaMaster{row: r, col: c, formula: cell.formula()}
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
	isShared := strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0
	if cell.formula() != "" {
		return cell.formula(), isShared
	}
	if isShared && masters != nil {
		if m, ok := masters[cell.formulaSharedIndex()]; ok && m.formula != "" {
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
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Left, 0), 4)...)
			buf = append(buf, `" right="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Right, 0), 4)...)
			buf = append(buf, `" top="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Top, 0), 4)...)
			buf = append(buf, `" bottom="`...)
			buf = append(buf, xlsxFormatFloatTrim(xlsxFiniteOr(g.Bottom, 0), 4)...)
			buf = append(buf, '"')
		} else if isFiniteFloat(g.Degree) && g.Degree != 0 {
			buf = append(buf, ` degree="`...)
			buf = append(buf, xlsxFormatFloatTrim(g.Degree, 2)...)
			buf = append(buf, '"')
		}
		buf = append(buf, '>')
		for _, st := range g.Stops {
			buf = append(buf, `<stop position="`...)
			buf = append(buf, xlsxFormatFloatTrim(clamp01(st.Offset), 4)...)
			buf = append(buf, `"><color rgb="`...)
			buf = xlsxAppendColorARGBHex(buf, st.Color)
			buf = append(buf, `"/></stop>`...)
		}
		return append(buf, `</gradientFill></fill>`...)
	}
	if fl.pattern == "solid" && (fl.fgTheme != nil || fl.fgHex != "") {
		buf = append(buf, `<fill><patternFill patternType="solid"><fgColor`...)
		if fl.fgTheme != nil {
			buf = append(buf, ` theme="`...)
			buf = strconv.AppendInt(buf, int64(fl.fgTheme.Theme), 10)
			if t := xlsxClampTint(fl.fgTheme.Tint); t != 0 {
				buf = append(buf, `" tint="`...)
				buf = append(buf, xlsxFormatFloatTrim(t, 4)...)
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
			if t := xlsxClampTint(fl.fgTheme.Tint); t != 0 {
				buf = append(buf, `" tint="`...)
				buf = append(buf, xlsxFormatFloatTrim(t, 4)...)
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

// xlsxAppendStyleBorderXML 将单条styles.xml边框定义（含上下左右、主题色与斜线）序列化为完整<border>XML节点
// 入参: buf 目标字节缓冲, bd 边框去重键
// 返回: []byte 追加边框XML后的字节切片
func xlsxAppendStyleBorderXML(buf []byte, bd xlsxBorderKey) []byte {
	sideOrder := [4]int{3, 1, 0, 2}
	sideTags := [4]string{"left", "right", "top", "bottom"}
	appendSideColor := func(b []byte, sd xlsxBorderSideKey) []byte {
		if sd.hasThemeClr {
			b = append(b, `<color theme="`...)
			b = strconv.AppendInt(b, int64(sd.themeIdx), 10)
			if sd.themeTintMill != 0 {
				b = append(b, `" tint="`...)
				b = append(b, xlsxFormatFloatTrim(float64(sd.themeTintMill)/1000.0, 4)...)
			}
			return append(b, `"/>`...)
		}
		b = append(b, `<color rgb="`...)
		b = append(b, sd.colorHex...)
		return append(b, `"/>`...)
	}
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
			buf = append(buf, `">`...)
			buf = appendSideColor(buf, sd)
			buf = append(buf, `</`...)
			buf = append(buf, tag...)
			buf = append(buf, '>')
		}
	}
	if bd.diagonal.style != "" {
		buf = append(buf, `<diagonal style="`...)
		buf = appendXMLEscaped(buf, bd.diagonal.style)
		buf = append(buf, `">`...)
		buf = appendSideColor(buf, bd.diagonal)
		return append(buf, `</diagonal></border>`...)
	}
	return append(buf, `<diagonal/></border>`...)
}

// xlsxAppendStyleXfXMLWithBagID 将单条styles.xml单元格样式组合按指定复选框属性袋索引序列化为完整<xf>XML节点
// 入参: buf 目标字节缓冲, xf 样式组合键, numID 最终数字格式ID, fontID 最终字体索引, fillID 最终填充索引, borderID 最终边框索引, checkboxBagID 复选框属性袋索引
// 返回: []byte 追加<xf>XML后的字节切片
func xlsxAppendStyleXfXMLWithBagID(buf []byte, xf xlsxXfKey, numID, fontID, fillID, borderID, checkboxBagID int) []byte {
	buf = append(buf, `<xf numFmtId="`...)
	buf = strconv.AppendInt(buf, int64(numID), 10)
	buf = append(buf, `" fontId="`...)
	buf = strconv.AppendInt(buf, int64(fontID), 10)
	buf = append(buf, `" fillId="`...)
	buf = strconv.AppendInt(buf, int64(fillID), 10)
	buf = append(buf, `" borderId="`...)
	buf = strconv.AppendInt(buf, int64(borderID), 10)
	buf = append(buf, `" xfId="`...)
	buf = strconv.AppendInt(buf, int64(max(0, xf.styleXfID)), 10)
	buf = append(buf, '"')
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
	rot := xlsxSanitizeTextRotation(xf.textRot)
	hasAln := xf.hAlign != "" || xf.vAlign != "" || xf.wrapText || rot != 0 || xf.indent > 0 || xf.shrinkToFit || xf.justifyLastLine || xf.readingOrder > 0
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
			if rot != 0 {
				buf = append(buf, ` textRotation="`...)
				buf = strconv.AppendInt(buf, int64(rot), 10)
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
			if xf.justifyLastLine {
				buf = append(buf, ` justifyLastLine="1"`...)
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
			buf = append(buf, `<extLst><ext uri="`+xlsxExtURIXFControls+`" xmlns:xfc="`+xlsxNSXFCtrl+`"><xfc:xfControls id="`...)
			buf = strconv.AppendInt(buf, int64(max(0, checkboxBagID)), 10)
			buf = append(buf, `"/></ext></extLst>`...)
		}
		return append(buf, `</xf>`...)
	}
	return append(buf, `/>`...)
}

// xlsxSheetEffectiveDataBounds 计算工作表中包含实际内容单元格的最大零基行列边界
// 入参: s 目标工作表指针
// 返回: int 最大有效零基行号（无内容为-1）, int 最大有效零基列号（无内容为-1）
func xlsxSheetEffectiveDataBounds(s *Sheet) (int, int) {
	if s == nil || len(s.Rows) == 0 {
		return -1, -1
	}
	maxR, maxC := -1, -1
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if cell.Type == CellEmpty && cell.Text == "" && cell.Raw == "" && cell.formula() == "" && len(cell.richText()) == 0 && cell.image() == nil && cell.richValue() == nil {
				continue
			}
			if r > maxR {
				maxR = r
			}
			if c > maxC {
				maxC = c
			}
		}
	}
	return maxR, maxC
}

// xlsxParseClippedPivotRange 解析透视表源区域（支持标准区域、整列$A:$D与整行$1:$10）并按源表实际有效内容边界裁剪防OOM
// 入参: srcSheet 源工作表指针, ref 数据源区域引用
// 返回: CellRange 裁剪后的零基矩形区域, bool 是否解析成功
func xlsxParseClippedPivotRange(srcSheet *Sheet, ref string) (CellRange, bool) {
	if srcSheet == nil {
		return CellRange{}, false
	}
	effMaxR, effMaxC := xlsxSheetEffectiveDataBounds(srcSheet)
	if effMaxR < 0 || effMaxC < 0 {
		return CellRange{}, false
	}
	s := strings.TrimSpace(ref)
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		s = strings.TrimSpace(s[bang+1:])
	}
	rng, ok := xlsxParseRangeRef(s)
	if !ok {
		parts := strings.Split(s, ":")
		if len(parts) != 2 {
			return CellRange{}, false
		}
		p0 := strings.TrimSpace(strings.ReplaceAll(parts[0], "$", ""))
		p1 := strings.TrimSpace(strings.ReplaceAll(parts[1], "$", ""))
		if p0 == "" || p1 == "" {
			return CellRange{}, false
		}
		isLetters := func(str string) bool {
			for i := 0; i < len(str); i++ {
				ch := str[i]
				if !((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z')) {
					return false
				}
			}
			return true
		}
		isDigits := func(str string) bool {
			for i := 0; i < len(str); i++ {
				if str[i] < '0' || str[i] > '9' {
					return false
				}
			}
			return true
		}
		if isLetters(p0) && isLetters(p1) {
			c0, ok0 := xlsxColNameToIndex(p0)
			c1, ok1 := xlsxColNameToIndex(p1)
			if !ok0 || !ok1 {
				return CellRange{}, false
			}
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			rng = CellRange{StartRow: 0, StartCol: c0, EndRow: effMaxR, EndCol: c1}
		} else if isDigits(p0) && isDigits(p1) {
			r0, e0 := strconv.Atoi(p0)
			r1, e1 := strconv.Atoi(p1)
			if e0 != nil || e1 != nil || r0 <= 0 || r1 <= 0 {
				return CellRange{}, false
			}
			r0--
			r1--
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			rng = CellRange{StartRow: r0, StartCol: 0, EndRow: r1, EndCol: effMaxC}
		} else {
			return CellRange{}, false
		}
	}
	if rng.EndRow > effMaxR {
		rng.EndRow = effMaxR
	}
	if rng.EndCol > effMaxC {
		rng.EndCol = effMaxC
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.StartRow > rng.EndRow || rng.StartCol > rng.EndCol {
		return CellRange{}, false
	}
	return rng, true
}

// xlsxResolvePivotSource 解析透视表数据源工作表与有效区域，优先动态关联ListObject结构化表格并裁剪至源表实际有效内容边界
// 入参: wb 目标工作簿, pt 数据透视表指针
// 返回: *Sheet 源工作表指针, CellRange 有效数据区域（含表头、剔除结构化表格汇总行且已防整列OOM裁剪）, bool 是否解析成功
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
					if effMaxR, effMaxC := xlsxSheetEffectiveDataBounds(sh); effMaxR >= 0 && effMaxC >= 0 {
						if rng.EndRow > effMaxR {
							rng.EndRow = effMaxR
						}
						if rng.EndCol > effMaxC {
							rng.EndCol = effMaxC
						}
					}
					pt.SourceSheet = sh.Name
					pt.SourceRef = xlsxFormatRangeRef(rng)
					return sh, rng, rng.EndRow >= rng.StartRow && rng.EndCol >= rng.StartCol
				}
			}
		}
	}
	srcSheet := wb.FindSheet(pt.SourceSheet)
	if srcSheet == nil {
		return nil, CellRange{}, false
	}
	srcRng, ok := xlsxParseClippedPivotRange(srcSheet, pt.SourceRef)
	if !ok {
		return srcSheet, CellRange{}, false
	}
	return srcSheet, srcRng, true
}

// xlsxPivotExtractCellDate 尝试将工作表单元格解析为UTC日期时间以供日程表筛选与透视日期分组使用
// 入参: cell 源单元格, date1904 是否启用1904历法
// 返回: time.Time 解析后的日期时间, bool 是否为有效日期
func xlsxPivotExtractCellDate(cell Cell, date1904 bool) (time.Time, bool) {
	if cell.Type == CellDate {
		if fv, ok := xlsxCellSortNumeric(cell); ok {
			return xlsxSerialToTime(fv, date1904), true
		}
	}
	if cell.Type == CellNumber && cell.Style != nil && xlsxIsDateFormat(cell.Style.NumberFormatID, cell.Style.NumberFormat) {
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
				rec.texts[fi] = xlsxFormatPad4(t.Year())
				rec.sortKs[fi] = float64(t.Year())
				rec.hasSK[fi] = true
			case "quarters", "quarter":
				q := (int(t.Month())-1)/3 + 1
				rec.texts[fi] = xlsxFormatPad4(t.Year()) + "-Q" + strconv.Itoa(q)
				rec.sortKs[fi] = float64(t.Year()*4 + q)
				rec.hasSK[fi] = true
			case "months", "month":
				rec.texts[fi] = xlsxFormatPad4(t.Year()) + "-" + xlsxFormatPad2(int(t.Month()))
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

// xlsxEvalPivotCalcFormulaWithLookup 通过按需名称解析回调求值透视表计算项公式(支持前向引用与循环检测)
// 入参: formula 计算项公式表达式, resolve 按小写名称按需解析兄弟值的回调(返回值, 是否命中非空项, 是否循环报错)
// 返回: float64 计算结果数值, bool 是否求值成功
func xlsxEvalPivotCalcFormulaWithLookup(formula string, resolve func(name string) (float64, bool, bool)) (float64, bool) {
	s := strings.TrimSpace(formula)
	s = strings.TrimPrefix(s, "=")
	s = strings.TrimSpace(s)
	if s == "" {
		return 0, false
	}
	p := &xlsxPivotCalcParser{src: s, resolve: resolve}
	v := p.parseCompare()
	p.skipSpaces()
	if p.err || p.pos < len(p.src) || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

// xlsxPivotEvalDataField 在记录切片上计算单个值字段（含基础字段聚合与计算字段求值）的汇总值
// 入参: recs 记录切片, df 值字段定义, baseFieldNames 基础字段名切片, calcFields 计算字段切片, nBase 基础字段总数
// 返回: float64 聚合结果数值, bool 是否产出有效数值
func xlsxPivotEvalDataField(recs []*xlsxPivotRecord, df PivotDataField, baseFieldNames []string, calcFields []PivotCalculatedField, nBase int) (float64, bool) {
	calcIdx := -1
	if df.FieldIndex >= nBase && df.FieldIndex-nBase < len(calcFields) {
		calcIdx = df.FieldIndex - nBase
	} else if df.FieldIndex < 0 && df.Name != "" {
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
		baseSums := make(map[string]float64, nBase)
		for fi := 0; fi < nBase; fi++ {
			sum := 0.0
			for _, rec := range recs {
				if fi < len(rec.isNum) && rec.isNum[fi] {
					sum += rec.nums[fi]
				}
			}
			if fi < len(baseFieldNames) {
				baseSums[strings.ToLower(strings.TrimSpace(baseFieldNames[fi]))] = sum
			}
		}
		calcByName := make(map[string]int, len(calcFields))
		for ci, cf := range calcFields {
			low := strings.ToLower(strings.TrimSpace(cf.Name))
			if low != "" {
				calcByName[low] = ci
			}
		}
		type calcMemo struct {
			v  float64
			ok bool
		}
		memo := make(map[int]calcMemo, len(calcFields))
		visiting := make(map[int]bool, len(calcFields))
		var evalCalc func(ci int) (float64, bool, bool)
		evalCalc = func(ci int) (float64, bool, bool) {
			if hit, exists := memo[ci]; exists {
				return hit.v, hit.ok, false
			}
			if visiting[ci] {
				return 0, false, true
			}
			visiting[ci] = true
			cycled := false
			v, ok := xlsxEvalPivotCalcFormulaWithLookup(calcFields[ci].Formula, func(name string) (float64, bool, bool) {
				if bv, hitBase := baseSums[name]; hitBase {
					return bv, true, false
				}
				if depIdx, hitCalc := calcByName[name]; hitCalc {
					dv, dok, dcyc := evalCalc(depIdx)
					if dcyc {
						cycled = true
						return 0, false, true
					}
					if !dok {
						return 0, false, true
					}
					return dv, true, false
				}
				return 0, false, false
			})
			delete(visiting, ci)
			if cycled {
				return 0, false, true
			}
			memo[ci] = calcMemo{v: v, ok: ok}
			return v, ok, false
		}
		v, ok, cycled := evalCalc(calcIdx)
		if cycled {
			return 0, false
		}
		return v, ok
	}
	if strings.EqualFold(strings.TrimSpace(df.Subtotal), "distinctCount") || strings.EqualFold(strings.TrimSpace(df.Subtotal), "countDistinct") {
		if len(recs) == 0 {
			return 0, false
		}
		uniq := make(map[string]struct{}, len(recs))
		for _, rec := range recs {
			if df.FieldIndex >= 0 && df.FieldIndex < len(rec.sharedKeys) {
				if rec.sharedKinds[df.FieldIndex] == "m" || (rec.texts[df.FieldIndex] == "" && !rec.isNum[df.FieldIndex]) {
					continue
				}
				uniq[rec.sharedKeys[df.FieldIndex]] = struct{}{}
			}
		}
		return float64(len(uniq)), true
	}
	nums := make([]float64, 0, len(recs))
	cnt := 0
	for _, rec := range recs {
		if df.FieldIndex >= 0 && df.FieldIndex < len(rec.nums) {
			if rec.isNum[df.FieldIndex] {
				nums = append(nums, rec.nums[df.FieldIndex])
				cnt++
			} else if rec.texts[df.FieldIndex] != "" {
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
		dfIdx := flt.DataFieldIndex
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

// xlsxPivotFilterCaptionRecords 在行列轴交叉筛选前先应用所有不依赖聚合值的标签类筛选以收敛源记录集
// 入参: recs 源记录切片, axisFields 轴字段索引切片, pt 透视表定义
// 返回: []*xlsxPivotRecord 经标签筛选后的记录切片
func xlsxPivotFilterCaptionRecords(recs []*xlsxPivotRecord, axisFields []int, pt *PivotTable) []*xlsxPivotRecord {
	if len(recs) == 0 || len(axisFields) == 0 || pt == nil {
		return recs
	}
	cur := recs
	for _, fi := range axisFields {
		if fi < 0 || fi >= len(pt.Fields) || len(pt.Fields[fi].Filters) == 0 {
			continue
		}
		for _, flt := range pt.Fields[fi].Filters {
			ft := strings.ToLower(strings.TrimSpace(flt.Type))
			if !strings.HasPrefix(ft, "caption") {
				continue
			}
			s1 := strings.ToLower(flt.StringValue1)
			s2 := strings.ToLower(flt.StringValue2)
			var next []*xlsxPivotRecord
			for _, rec := range cur {
				lbl := ""
				if fi < len(rec.texts) {
					lbl = strings.ToLower(rec.texts[fi])
				}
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
				default:
					pass = true
				}
				if pass {
					next = append(next, rec)
				}
			}
			cur = next
		}
	}
	return cur
}

// xlsxPivotMergeCalcTotal 将透视表原始记录聚合值与计算项结果按指定聚合方式合并为完整小计或总计
// 入参: subtotal 聚合函数名, baseVal 原始聚合值, baseOK 原始聚合是否有效, baseCount 原始参与样本数, extras 计算项数值切片
// 返回: float64 合并后的总计值, bool 合并结果是否有效
func xlsxPivotMergeCalcTotal(subtotal string, baseVal float64, baseOK bool, baseCount int, extras []float64) (float64, bool) {
	if len(extras) == 0 {
		return baseVal, baseOK
	}
	fn := strings.ToLower(strings.TrimSpace(subtotal))
	switch fn {
	case "", "sum":
		sum := 0.0
		if baseOK {
			sum = baseVal
		}
		for _, v := range extras {
			sum += v
		}
		return sum, true
	case "max":
		best := extras[0]
		if baseOK && baseVal > best {
			best = baseVal
		}
		for _, v := range extras[1:] {
			if v > best {
				best = v
			}
		}
		return best, true
	case "min":
		best := extras[0]
		if baseOK && baseVal < best {
			best = baseVal
		}
		for _, v := range extras[1:] {
			if v < best {
				best = v
			}
		}
		return best, true
	case "count", "countnums":
		cnt := 0.0
		if baseOK {
			cnt = baseVal
		}
		return cnt + float64(len(extras)), true
	case "average":
		totalSum := 0.0
		totalCnt := 0
		if baseOK && baseCount > 0 {
			totalSum = baseVal * float64(baseCount)
			totalCnt = baseCount
		}
		for _, v := range extras {
			totalSum += v
			totalCnt++
		}
		if totalCnt == 0 {
			return 0, false
		}
		return totalSum / float64(totalCnt), true
	default:
		sum := 0.0
		if baseOK {
			sum = baseVal
		}
		for _, v := range extras {
			sum += v
		}
		return sum, true
	}
}

// xlsxParseTimeLiteral 解析HH:MM、HH:MM:SS(.fff)及可选AM/PM后缀的纯时间字面量为Excel小数天数
// 入参: s 待解析时间字面量字符串
// 返回: float64 Excel小数天数, bool 是否解析成功
func xlsxParseTimeLiteral(s string) (float64, bool) {
	t := strings.TrimSpace(strings.Trim(strings.TrimSpace(s), `"`))
	if t == "" || strings.IndexByte(t, ':') < 0 {
		return 0, false
	}
	ampm := ""
	up := strings.ToUpper(t)
	if strings.HasSuffix(up, "AM") {
		ampm = "AM"
		t = strings.TrimSpace(t[:len(t)-2])
	} else if strings.HasSuffix(up, "PM") {
		ampm = "PM"
		t = strings.TrimSpace(t[:len(t)-2])
	}
	parts := strings.Split(t, ":")
	if len(parts) < 2 || len(parts) > 3 {
		return 0, false
	}
	h, errH := strconv.Atoi(strings.TrimSpace(parts[0]))
	m, errM := strconv.Atoi(strings.TrimSpace(parts[1]))
	if errH != nil || errM != nil || h < 0 || m < 0 || m >= 60 {
		return 0, false
	}
	sec := 0.0
	if len(parts) == 3 {
		sv, errS := strconv.ParseFloat(strings.TrimSpace(parts[2]), 64)
		if errS != nil || math.IsNaN(sv) || math.IsInf(sv, 0) || sv < 0 || sv >= 60 {
			return 0, false
		}
		sec = sv
	}
	if ampm != "" {
		if h < 1 || h > 12 {
			return 0, false
		}
		if ampm == "AM" {
			if h == 12 {
				h = 0
			}
		} else if h < 12 {
			h += 12
		}
	}
	return (float64(h)*3600.0 + float64(m)*60.0 + sec) / 86400.0, true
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

// xlsxPivotItemIsCollapsed 判断透视表指定字段与项标签是否处于折叠收起态
// 入参: pt 透视表定义, fieldIdx 字段索引, label 项文本标签
// 返回: bool 是否折叠收起
func xlsxPivotItemIsCollapsed(pt *PivotTable, fieldIdx int, label string) bool {
	if pt == nil || fieldIdx < 0 || fieldIdx >= len(pt.Fields) {
		return false
	}
	want := strings.ToLower(strings.TrimSpace(label))
	for _, ci := range pt.Fields[fieldIdx].CollapsedItems {
		if strings.ToLower(strings.TrimSpace(ci)) == want {
			return true
		}
	}
	return false
}

// xlsxPivotExpandRowTree 按Compact、Outline或Tabular报表布局将行轴树展开为有序输出行切片（含各级小计行与折叠态控制）
// 入参: nodes 当前层节点切片, depth 当前深度, nLevels 行字段总级数, layout 布局模式(compact/outline/tabular), pt 透视表定义, prefixLabels Tabular首行携带的父列标签, out 输出行切片指针
func xlsxPivotExpandRowTree(nodes []*xlsxPivotAxisNode, depth, nLevels int, layout string, pt *PivotTable, prefixLabels []string, out *[]xlsxPivotRowLine) {
	for _, n := range nodes {
		collapsed := depth < nLevels-1 && len(n.children) > 0 && xlsxPivotItemIsCollapsed(pt, n.fieldIdx, n.label)
		isLeaf := depth == nLevels-1 || len(n.children) == 0 || collapsed
		switch layout {
		case "compact":
			if isLeaf {
				*out = append(*out, xlsxPivotRowLine{
					labels:       []string{n.label},
					indent:       depth,
					node:         n,
					isCalcItem:   n.isCalc,
					calcFieldIdx: n.fieldIdx,
					calcFormula:  n.calcFormula,
					records:      n.records,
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
			for i := 0; i < depth && i < len(prefixLabels); i++ {
				lbls[i] = prefixLabels[i]
			}
			lbls[depth] = n.label
			if isLeaf {
				*out = append(*out, xlsxPivotRowLine{
					labels:       lbls,
					indent:       depth,
					node:         n,
					isCalcItem:   n.isCalc,
					calcFieldIdx: n.fieldIdx,
					calcFormula:  n.calcFormula,
					records:      n.records,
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
				var childPrefix []string
				repeatThis := pt != nil && (pt.RepeatAllItemLabels || (n.fieldIdx >= 0 && n.fieldIdx < len(pt.Fields) && pt.Fields[n.fieldIdx].RepeatItemLabels))
				if repeatThis || len(prefixLabels) > 0 {
					childPrefix = make([]string, depth+1)
					for i := 0; i < depth && i < len(prefixLabels); i++ {
						childPrefix[i] = prefixLabels[i]
					}
					if repeatThis {
						childPrefix[depth] = n.label
					}
				}
				xlsxPivotExpandRowTree(n.children, depth+1, nLevels, layout, pt, childPrefix, out)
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
					labels:       lbls,
					indent:       depth,
					node:         n,
					isCalcItem:   n.isCalc,
					calcFieldIdx: n.fieldIdx,
					calcFormula:  n.calcFormula,
					records:      n.records,
				})
			} else {
				firstPrefix := make([]string, depth+1)
				for i := 0; i < depth && i < len(prefixLabels); i++ {
					firstPrefix[i] = prefixLabels[i]
				}
				firstPrefix[depth] = n.label
				repeatThis := pt != nil && (pt.RepeatAllItemLabels || (n.fieldIdx >= 0 && n.fieldIdx < len(pt.Fields) && pt.Fields[n.fieldIdx].RepeatItemLabels))
				for ci, ch := range n.children {
					var pfx []string
					if ci == 0 || repeatThis {
						pfx = firstPrefix
					} else if len(prefixLabels) > 0 {
						pfx = make([]string, depth+1)
						for i := 0; i < depth && i < len(prefixLabels); i++ {
							pfx[i] = prefixLabels[i]
						}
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
		collapsed := depth < nLevels-1 && len(n.children) > 0 && xlsxPivotItemIsCollapsed(pt, n.fieldIdx, n.label)
		if depth == nLevels-1 || len(n.children) == 0 || collapsed {
			*out = append(*out, xlsxPivotColLeaf{
				labels:       nextPath,
				level:        depth,
				node:         n,
				isCalcItem:   n.isCalc,
				calcFieldIdx: n.fieldIdx,
				calcFormula:  n.calcFormula,
				records:      n.records,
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
			if found := wb.FindSheet(shName); found != nil {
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

// xlsxUTF16Len 计算UTF-8字符串对应的UTF-16代码单元数以匹配Excel注音偏移
// 入参: s 待计算字符串
// 返回: int UTF-16代码单元长度
func xlsxUTF16Len(s string) int {
	n := 0
	for _, r := range s {
		if r > 0xFFFF {
			n += 2
		} else {
			n++
		}
	}
	return n
}

// xlsxAppendPhoneticXML 将非空拼音读音文本序列化为标准<rPh sb="0" eb="..."><t>...</t></rPh>节点
// 入参: buf 目标字节缓冲, phonetic 拼音读音文本, baseTextLen 基础文本UTF-16代码单元数
// 返回: []byte 追加注音XML后的字节切片
func xlsxAppendPhoneticXML(buf []byte, phonetic string, baseTextLen int) []byte {
	return xlsxAppendPhoneticFullXML(buf, phonetic, nil, nil, baseTextLen)
}

// xlsxAppendPhoneticFullXML 序列化完整<rPh>注音分段（保留真实sb/eb索引）与<phoneticPr>注音属性节点
// 入参: buf 目标字节缓冲, phonetic 兼容回退拼音读音文本, runs 完整注音分段切片, props 可选注音属性指针, baseTextLen 基础文本UTF-16代码单元数
// 返回: []byte 追加注音XML后的字节切片
func xlsxAppendPhoneticFullXML(buf []byte, phonetic string, runs []CellPhoneticRun, props *CellPhoneticProperties, baseTextLen int) []byte {
	if len(runs) > 0 {
		for _, rph := range runs {
			sb := max(0, rph.StartBase)
			eb := max(sb, rph.EndBase)
			buf = append(buf, `<rPh sb="`...)
			buf = strconv.AppendInt(buf, int64(sb), 10)
			buf = append(buf, `" eb="`...)
			buf = strconv.AppendInt(buf, int64(eb), 10)
			buf = append(buf, `"><t`...)
			enc := encodeXString(rph.Text)
			if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
				buf = append(buf, ` xml:space="preserve"`...)
			}
			buf = append(buf, '>')
			buf = appendXMLEscaped(buf, enc)
			buf = append(buf, `</t></rPh>`...)
		}
	} else if phonetic != "" && baseTextLen > 0 {
		buf = append(buf, `<rPh sb="0" eb="`...)
		buf = strconv.AppendInt(buf, int64(baseTextLen), 10)
		buf = append(buf, `"><t`...)
		enc := encodeXString(phonetic)
		if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
			buf = append(buf, ` xml:space="preserve"`...)
		}
		buf = append(buf, '>')
		buf = appendXMLEscaped(buf, enc)
		buf = append(buf, `</t></rPh>`...)
	}
	if props != nil {
		buf = append(buf, `<phoneticPr`...)
		if props.HasFontID || props.FontID > 0 {
			buf = append(buf, ` fontId="`...)
			buf = strconv.AppendInt(buf, int64(max(0, props.FontID)), 10)
			buf = append(buf, '"')
		} else {
			buf = append(buf, ` fontId="0"`...)
		}
		if props.Type != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, props.Type)
			buf = append(buf, '"')
		}
		if props.Align != "" {
			buf = append(buf, ` alignment="`...)
			buf = appendXMLEscaped(buf, props.Align)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	}
	return buf
}

// xlsxExpandSharedFormulasOutsideRange 将与指定矩形相交的共享公式组在矩形外的成员（含主格与从格）展开为独立公式，避免主从拆散丢公式或留错位FormulaRef
// 入参: s 目标工作表指针, r0 矩形起始行, c0 矩形起始列, r1 矩形结束行, c1 矩形结束列
func xlsxExpandSharedFormulasOutsideRange(s *Sheet, r0, c0, r1, c1 int) {
	if s == nil || len(s.Rows) == 0 {
		return
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	if len(masters) == 0 {
		return
	}
	rect := CellRange{StartRow: r0, StartCol: c0, EndRow: r1, EndCol: c1}
	affected := make(map[int]bool)
	for si, m := range masters {
		if m.row >= r0 && m.row <= r1 && m.col >= c0 && m.col <= c1 {
			affected[si] = true
			continue
		}
		if mc := s.Cell(m.row, m.col); mc.formulaRef() != "" {
			if mr, ok := xlsxParseRangeRef(mc.formulaRef()); ok && xlsxRangesOverlap(mr, rect) {
				affected[si] = true
			}
		}
	}
	for r := r0; r <= r1; r++ {
		rowMap := s.Rows[r]
		if rowMap == nil {
			continue
		}
		for c := c0; c <= c1; c++ {
			if cell, ok := rowMap[c]; ok && strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 {
				affected[cell.formulaSharedIndex()] = true
			}
		}
	}
	if len(affected) == 0 {
		return
	}
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if r >= r0 && r <= r1 && c >= c0 && c <= c1 {
				continue
			}
			if !strings.EqualFold(cell.formulaType(), "shared") || !affected[cell.formulaSharedIndex()] {
				continue
			}
			if resolved, _ := xlsxResolveSharedCellFormula(masters, r, c, cell); resolved != "" {
				cell.ensureExtra().Formula = resolved
			}
			if cell.Extra != nil {
				cell.Extra.FormulaType = ""
			}
			if cell.Extra != nil {
				cell.Extra.FormulaRef = ""
			}
			if cell.Extra != nil {
				cell.Extra.FormulaSharedIndex = -1
			}
			if cell.Extra != nil {
				cell.Extra.sharedShiftedFormula = ""
			}
			cols[c] = cell
		}
	}
	s.invalidateSharedIndex()
}

// xlsxTryRedirectMovedRefWithCtx 在保护局部变量、定义名称与受控超界坐标的前提下重定向指向src矩形内的引用
// 入参: formula 公式文本, pos 当前扫描偏移, src 被移动源矩形, dRow 行偏移量, dCol 列偏移量, hasSheetPrefix 是否带有工作表前缀!, ctx 引用改写上下文
// 返回: string 重写后的引用文本或#REF!, int 扫描结束偏移, bool 是否成功识别并处理引用
func xlsxTryRedirectMovedRefWithCtx(formula string, pos int, src CellRange, dRow, dCol int, hasSheetPrefix bool, ctx *xlsxRefRewriteCtx) (string, int, bool) {
	n := len(formula)
	isBadTail := func(idx int) bool {
		if idx >= n {
			return false
		}
		ch := formula[idx]
		if ch == '.' {
			return !xlsxIsFieldChainNotFunc(formula, idx)
		}
		return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '(' || ch == '!'
	}
	parseOne := func(p int) ([4]int, int, bool) {
		ref, end, ok := xlsxParseSingleA1At(formula, p)
		if !ok {
			return [4]int{}, p, false
		}
		if end < n && ((formula[end] >= 'A' && formula[end] <= 'Z') || (formula[end] >= 'a' && formula[end] <= 'z') || (formula[end] >= '0' && formula[end] <= '9') || formula[end] == '_' || formula[end] == '(' || formula[end] == '!' || formula[end] == '[') {
			return [4]int{}, p, false
		}
		return ref, end, true
	}
	shiftPoint := func(r, c int) (int, int, bool) {
		if (dRow > 0 && r > math.MaxInt-dRow) || (dCol > 0 && c > math.MaxInt-dCol) {
			return 0, 0, false
		}
		nr, nc := r+dRow, c+dCol
		if nr < 0 || nc < 0 {
			return 0, 0, false
		}
		return nr, nc, true
	}
	inSrc := func(r, c int) bool {
		return r >= src.StartRow && r <= src.EndRow && c >= src.StartCol && c <= src.EndCol
	}
	isProtected := func(raw string, ref [4]int, hasPrefix bool) bool {
		if ref[2] != 0 || ref[3] != 0 || ctx == nil {
			return false
		}
		up := strings.ToUpper(raw)
		if !hasPrefix && ctx.localNames[up] {
			return true
		}
		return ctx.definedNames[up]
	}
	ref1, e1, ok1 := parseOne(pos)
	if !ok1 {
		return "", pos, false
	}
	op, opLen := xlsxScanTrimOpAt(formula, e1)
	if e1 < n && formula[e1] == '.' && opLen == 0 && !xlsxIsFieldChainNotFunc(formula, e1) {
		return "", pos, false
	}
	if opLen > 0 {
		if ref2, e2, ok2 := parseOne(e1 + opLen); ok2 {
			if e2 < n && formula[e2] == '!' && op == ":" {
				return "", pos, false
			}
			if !isBadTail(e2) {
				if isProtected(formula[pos:e1], ref1, hasSheetPrefix) || isProtected(formula[e1+opLen:e2], ref2, false) {
					return formula[pos:e2], e2, true
				}
				r1, c1, r2, c2 := ref1[0], ref1[1], ref2[0], ref2[1]
				minR, maxR := min(r1, r2), max(r1, r2)
				minC, maxC := min(c1, c2), max(c1, c2)
				if minR >= src.StartRow && maxR <= src.EndRow && minC >= src.StartCol && maxC <= src.EndCol {
					nr1, nc1, okS1 := shiftPoint(r1, c1)
					nr2, nc2, okS2 := shiftPoint(r2, c2)
					if !okS1 || !okS2 {
						return xlsxErrRef, e2, true
					}
					return xlsxFormatA1Coord(nr1, nc1, ref1[2], ref1[3]) + op + xlsxFormatA1Coord(nr2, nc2, ref2[2], ref2[3]), e2, true
				}
				return formula[pos:e2], e2, true
			}
		}
	}
	if isProtected(formula[pos:e1], ref1, hasSheetPrefix) {
		return formula[pos:e1], e1, true
	}
	r1, c1 := ref1[0], ref1[1]
	if inSrc(r1, c1) {
		nr1, nc1, okS1 := shiftPoint(r1, c1)
		if !okS1 {
			return xlsxErrRef, e1, true
		}
		return xlsxFormatA1Coord(nr1, nc1, ref1[2], ref1[3]), e1, true
	}
	return formula[pos:e1], e1, true
}

// xlsxRedirectMovedFormulaRefs 扫描公式表达式并将指向被移动目标工作表src矩形的单元格与区域引用重指向移动后的新位置
// 入参: formula 原始公式表达式, curSheetName 公式所在工作表名, targetSheetName 发生移动的工作表名, src 原矩形区域, dRow 行偏移, dCol 列偏移
// 返回: string 重指向引用后的公式表达式
func xlsxRedirectMovedFormulaRefs(formula, curSheetName, targetSheetName string, src CellRange, dRow, dCol int) string {
	return xlsxRedirectMovedFormulaRefsWithCtx(formula, curSheetName, targetSheetName, src, dRow, dCol, nil)
}

// xlsxRedirectMovedFormulaRefsWithCtx 在保护局部变量、定义名称与受控超界坐标的前提下重定向指向移动区域的公式引用
// 入参: formula 原始公式表达式, curSheetName 公式所在工作表名, targetSheetName 发生移动的工作表名, src 原矩形区域, dRow 行偏移, dCol 列偏移, ctx 引用改写上下文
// 返回: string 重指向引用后的公式表达式
func xlsxRedirectMovedFormulaRefsWithCtx(formula, curSheetName, targetSheetName string, src CellRange, dRow, dCol int, ctx *xlsxRefRewriteCtx) string {
	if formula == "" || (dRow == 0 && dCol == 0) {
		return formula
	}
	rctx := xlsxMergeRewriteCtxWithLocals(ctx, formula)
	sameSheet := (curSheetName == "" && targetSheetName == "") || strings.EqualFold(curSheetName, targetSheetName)
	var out strings.Builder
	out.Grow(len(formula) + 16)
	n := len(formula)
	i := 0
	for i < n {
		c := formula[i]
		if c == '"' {
			start := i
			i++
			for i < n {
				if formula[i] == '"' {
					i++
					if i < n && formula[i] == '"' {
						i++
						continue
					}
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
			for i < n {
				if formula[i] == '\'' {
					i++
					if i < n && formula[i] == '\'' {
						i++
						continue
					}
					break
				}
				i++
			}
			if i < n && formula[i] == '!' {
				rawSheet := formula[start:i]
				i++
				unquoted := xlsxUnquoteSheetName(rawSheet)
				if targetSheetName != "" && strings.EqualFold(unquoted, targetSheetName) {
					if shifted, nextPos, ok := xlsxTryRedirectMovedRefWithCtx(formula, i, src, dRow, dCol, true, rctx); ok {
						if shifted == xlsxErrRef {
							out.WriteString(xlsxErrRef)
						} else {
							out.WriteString(rawSheet)
							out.WriteByte('!')
							out.WriteString(shifted)
						}
						i = nextPos
						continue
					}
				} else if _, nextPos, ok := xlsxTryRedirectMovedRefWithCtx(formula, i, src, dRow, dCol, true, rctx); ok {
					out.WriteString(rawSheet)
					out.WriteByte('!')
					out.WriteString(formula[i:nextPos])
					i = nextPos
					continue
				}
				out.WriteString(rawSheet)
				out.WriteByte('!')
				continue
			}
			out.WriteString(formula[start:i])
			continue
		}
		if c == '[' {
			if endB, okB := xlsxScanBracketSpan(formula, i); okB {
				if prefEnd, _, okP := xlsxScanUnquotedSheetPrefixAt(formula, endB, true); okP {
					out.WriteString(formula[i:prefEnd])
					i = prefEnd
					if _, nextPos, ok := xlsxTryRedirectMovedRefWithCtx(formula, i, src, dRow, dCol, true, rctx); ok {
						out.WriteString(formula[i:nextPos])
						i = nextPos
					}
					continue
				}
				out.WriteString(formula[i:endB])
				i = endB
				continue
			}
		}
		prevOK := i == 0
		if !prevOK {
			pc := formula[i-1]
			prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.' || pc == '!' || pc == ']')
		}
		if prevOK && ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c >= 0x80) {
			if prefEnd, is3D, okP := xlsxScanUnquotedSheetPrefixAt(formula, i, false); okP {
				sName := formula[i : prefEnd-1]
				i = prefEnd
				if !is3D && targetSheetName != "" && strings.EqualFold(sName, targetSheetName) {
					if shifted, nextPos, ok := xlsxTryRedirectMovedRefWithCtx(formula, i, src, dRow, dCol, true, rctx); ok {
						if shifted == xlsxErrRef {
							out.WriteString(xlsxErrRef)
						} else {
							out.WriteString(sName)
							out.WriteByte('!')
							out.WriteString(shifted)
						}
						i = nextPos
						continue
					}
				} else if _, nextPos, ok := xlsxTryRedirectMovedRefWithCtx(formula, i, src, dRow, dCol, true, rctx); ok {
					out.WriteString(sName)
					out.WriteByte('!')
					out.WriteString(formula[i:nextPos])
					i = nextPos
					continue
				}
				out.WriteString(sName)
				out.WriteByte('!')
				continue
			}
		}
		if prevOK && sameSheet && (c == '$' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) {
			if shifted, nextPos, ok := xlsxTryRedirectMovedRefWithCtx(formula, i, src, dRow, dCol, false, rctx); ok {
				out.WriteString(shifted)
				i = nextPos
				continue
			}
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxCloneSheetComment 深拷贝单条批注及其富文本与提及切片
// 入参: cm 源批注结构
// 返回: SheetComment 深拷贝副本
func xlsxCloneSheetComment(cm SheetComment) SheetComment {
	cp := cm
	if len(cm.RichText) > 0 {
		cp.RichText = xlsxCloneRichRuns(cm.RichText)
	}
	if len(cm.Mentions) > 0 {
		cp.Mentions = append([]SheetCommentMention(nil), cm.Mentions...)
	}
	if cm.Visible != nil {
		v := *cm.Visible
		cp.Visible = &v
	}
	return cp
}

// xlsxIntersectCellRange 计算两个零基闭区间矩形的交集
// 入参: a 矩形A, b 矩形B
// 返回: CellRange 交集矩形, bool 是否相交
func xlsxIntersectCellRange(a, b CellRange) (CellRange, bool) {
	sr := max(a.StartRow, b.StartRow)
	er := min(a.EndRow, b.EndRow)
	sc := max(a.StartCol, b.StartCol)
	ec := min(a.EndCol, b.EndCol)
	if sr > er || sc > ec {
		return CellRange{}, false
	}
	return CellRange{StartRow: sr, StartCol: sc, EndRow: er, EndCol: ec}, true
}

// xlsxSubtractCellRange 从矩形r中剔除矩形cut并返回剩余不重叠子矩形列表
// 入参: r 原始矩形, cut 需剔除的矩形
// 返回: []CellRange 剔除后剩余的矩形切片
func xlsxSubtractCellRange(r, cut CellRange) []CellRange {
	inter, ok := xlsxIntersectCellRange(r, cut)
	if !ok {
		return []CellRange{r}
	}
	var out []CellRange
	if r.StartRow < inter.StartRow {
		out = append(out, CellRange{StartRow: r.StartRow, StartCol: r.StartCol, EndRow: inter.StartRow - 1, EndCol: r.EndCol})
	}
	if inter.EndRow < r.EndRow {
		out = append(out, CellRange{StartRow: inter.EndRow + 1, StartCol: r.StartCol, EndRow: r.EndRow, EndCol: r.EndCol})
	}
	if r.StartCol < inter.StartCol {
		out = append(out, CellRange{StartRow: inter.StartRow, StartCol: r.StartCol, EndRow: inter.EndRow, EndCol: inter.StartCol - 1})
	}
	if inter.EndCol < r.EndCol {
		out = append(out, CellRange{StartRow: inter.StartRow, StartCol: inter.EndCol + 1, EndRow: inter.EndRow, EndCol: r.EndCol})
	}
	return out
}

// xlsxFormatSqRef 将矩形列表格式化为空格分隔的sqref字符串
// 入参: rngs 零基矩形切片
// 返回: string 格式化后的sqref文本
func xlsxFormatSqRef(rngs []CellRange) string {
	if len(rngs) == 0 {
		return ""
	}
	parts := make([]string, 0, len(rngs))
	for _, m := range rngs {
		parts = append(parts, xlsxFormatRangeRef(m))
	}
	return strings.Join(parts, " ")
}

// xlsxCloneConditionalFormat 深拷贝单组条件格式规则及其样式、公式与阈值
// 入参: cf 源条件格式组
// 返回: ConditionalFormatting 深拷贝副本
func xlsxCloneConditionalFormat(cf ConditionalFormatting) ConditionalFormatting {
	cp := cf
	cp.Ranges = append([]CellRange(nil), cf.Ranges...)
	cp.Rules = make([]ConditionalFormatRule, len(cf.Rules))
	for i, r := range cf.Rules {
		rc := r
		rc.Formulas = append([]string(nil), r.Formulas...)
		rc.Values = append([]ConditionalFormatValue(nil), r.Values...)
		rc.Colors = append([]gfxgo.Color(nil), r.Colors...)
		if r.Style != nil {
			rc.Style = xlsxCloneConditionalFormatStyle(r.Style)
		}
		if r.DataBarBorder != nil {
			v := *r.DataBarBorder
			rc.DataBarBorder = &v
		}
		if r.DataBarBorderColor != nil {
			c := *r.DataBarBorderColor
			rc.DataBarBorderColor = &c
		}
		if r.DataBarNegativeColor != nil {
			c := *r.DataBarNegativeColor
			rc.DataBarNegativeColor = &c
		}
		if r.DataBarNegativeBorderColor != nil {
			c := *r.DataBarNegativeBorderColor
			rc.DataBarNegativeBorderColor = &c
		}
		if r.DataBarNegativeColorSameAsPositive != nil {
			v := *r.DataBarNegativeColorSameAsPositive
			rc.DataBarNegativeColorSameAsPositive = &v
		}
		if r.DataBarNegativeBorderSameAsPositive != nil {
			v := *r.DataBarNegativeBorderSameAsPositive
			rc.DataBarNegativeBorderSameAsPositive = &v
		}
		if r.DataBarAxisColor != nil {
			c := *r.DataBarAxisColor
			rc.DataBarAxisColor = &c
		}
		if r.AboveAverage != nil {
			v := *r.AboveAverage
			rc.AboveAverage = &v
		}
		if r.DataBarShowValue != nil {
			v := *r.DataBarShowValue
			rc.DataBarShowValue = &v
		}
		if r.IconSetShowValue != nil {
			v := *r.IconSetShowValue
			rc.IconSetShowValue = &v
		}
		if len(r.CustomIcons) > 0 {
			rc.CustomIcons = append([]ConditionalFormatIcon(nil), r.CustomIcons...)
		}
		cp.Rules[i] = rc
	}
	return cp
}

// xlsxResolveColorFromDXFOrDirect 解析排序或筛选条件中的目标颜色（优先直接Color，其次查工作簿srcDxfs的填充色或字体色）
// 入参: s 目标工作表, direct 直接指定颜色指针, dxfID 差分样式索引, hasDxf 是否显式指定dxfId, fillColor true查填充色false查字体色
// 返回: *gfxgo.Color 解析得到的目标颜色指针（nil表示无填充或自动色）
func xlsxResolveColorFromDXFOrDirect(s *Sheet, direct *gfxgo.Color, dxfID int, hasDxf, fillColor bool) *gfxgo.Color {
	if direct != nil {
		cp := *direct
		return &cp
	}
	if hasDxf && s != nil && s.wb != nil && dxfID >= 0 && dxfID < len(s.wb.srcDxfs) {
		dxf := s.wb.srcDxfs[dxfID]
		if fillColor && dxf.FillColor != nil {
			cp := *dxf.FillColor
			return &cp
		}
		if !fillColor && dxf.FontColor != nil {
			cp := *dxf.FontColor
			return &cp
		}
	}
	return nil
}

// xlsxCellEffectiveColor 获取单元格实际填充色或字体色（综合条件格式色阶、条件格式DXF与单元格样式）
// 入参: cell 单元格对象, cfEff 条件格式求值效果（可为nil）, fillColor true取填充色false取字体色
// 返回: *gfxgo.Color 颜色指针（无色返回nil）
func xlsxCellEffectiveColor(cell Cell, cfEff *xlsxCFCellEffect, fillColor bool) *gfxgo.Color {
	if cfEff != nil {
		if fillColor {
			if cfEff.colorScaleBg != nil {
				cp := *cfEff.colorScaleBg
				return &cp
			}
			if cfEff.style != nil && cfEff.style.FillColor != nil {
				cp := *cfEff.style.FillColor
				return &cp
			}
		} else if cfEff.style != nil && cfEff.style.FontColor != nil {
			cp := *cfEff.style.FontColor
			return &cp
		}
	}
	if cell.Style == nil {
		return nil
	}
	if fillColor {
		if cell.Style.FillColor != nil {
			cp := *cell.Style.FillColor
			return &cp
		}
		if cell.Style.GradientFill != nil && len(cell.Style.GradientFill.Stops) > 0 {
			cp := cell.Style.GradientFill.Stops[0].Color
			return &cp
		}
		return nil
	}
	if cell.Style.FontColor != nil {
		cp := *cell.Style.FontColor
		return &cp
	}
	return nil
}

// xlsxColorEqual 判断两个可选颜色指针是否具有相同RGB值（忽略Alpha差异）
// 入参: a 颜色A指针, b 颜色B指针
// 返回: bool 是否相等
func xlsxColorEqual(a, b *gfxgo.Color) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return math.Abs(float64(a.R-b.R)) <= 1e-4 && math.Abs(float64(a.G-b.G)) <= 1e-4 && math.Abs(float64(a.B-b.B)) <= 1e-4
}

// xlsxEvalSheetCFEffects 为排序与筛选求值当前工作表的条件格式渲染效果映射
// 入参: s 目标工作表指针
// 返回: map[xlsxMergeKey]*xlsxCFCellEffect 按零基坐标映射的条件格式效果表
func xlsxEvalSheetCFEffects(s *Sheet) map[xlsxMergeKey]*xlsxCFCellEffect {
	if s == nil || len(s.ConditionalFormats) == 0 {
		return nil
	}
	var allSheets []*Sheet
	sheetIdx := 0
	var defNames []DefinedName
	var extLinks []WorkbookExternalLink
	if s.wb != nil {
		allSheets = s.wb.Sheets
		defNames = s.wb.DefinedNames
		extLinks = s.wb.ExternalLinks
		sheetIdx = xlsxResolveSheetIndex(s)
		if sheetIdx < 0 {
			sheetIdx = 0
		}
	} else {
		allSheets = []*Sheet{s}
	}
	return xlsxEvaluateConditionalFormats(s, sheetIdx, allSheets, defNames, extLinks, s.isDate1904(), nil)
}

// xlsxMatchDynamicDateFilter 按Excel动态筛选语义判断日期是否命中动态日期类型（支持20+相对周期与季度月份筛选）
// 入参: tm 单元格日期, now 当前本地基准时间, dt 动态筛选类型（小写）
// 返回: bool 是否命中, bool 是否属于已识别的动态日期类型
func xlsxMatchDynamicDateFilter(tm, now time.Time, dt string) (bool, bool) {
	y, m, d := now.Year(), now.Month(), now.Day()
	dayStart := time.Date(y, m, d, 0, 0, 0, 0, now.Location())
	tDay := time.Date(tm.Year(), tm.Month(), tm.Day(), 0, 0, 0, 0, now.Location())
	weekStart := dayStart.AddDate(0, 0, -int(dayStart.Weekday()))
	curQ := (int(m) - 1) / 3
	qStart := time.Date(y, time.Month(curQ*3+1), 1, 0, 0, 0, 0, now.Location())
	switch dt {
	case "today":
		return tDay.Equal(dayStart), true
	case "yesterday":
		return tDay.Equal(dayStart.AddDate(0, 0, -1)), true
	case "tomorrow":
		return tDay.Equal(dayStart.AddDate(0, 0, 1)), true
	case "thisweek":
		return !tDay.Before(weekStart) && tDay.Before(weekStart.AddDate(0, 0, 7)), true
	case "lastweek":
		prev := weekStart.AddDate(0, 0, -7)
		return !tDay.Before(prev) && tDay.Before(weekStart), true
	case "nextweek":
		nxt := weekStart.AddDate(0, 0, 7)
		return !tDay.Before(nxt) && tDay.Before(nxt.AddDate(0, 0, 7)), true
	case "thismonth":
		return tm.Year() == y && tm.Month() == m, true
	case "lastmonth":
		lm := time.Date(y, m, 1, 0, 0, 0, 0, now.Location()).AddDate(0, -1, 0)
		return tm.Year() == lm.Year() && tm.Month() == lm.Month(), true
	case "nextmonth":
		nm := time.Date(y, m, 1, 0, 0, 0, 0, now.Location()).AddDate(0, 1, 0)
		return tm.Year() == nm.Year() && tm.Month() == nm.Month(), true
	case "thisquarter":
		return !tDay.Before(qStart) && tDay.Before(qStart.AddDate(0, 3, 0)), true
	case "lastquarter":
		pq := qStart.AddDate(0, -3, 0)
		return !tDay.Before(pq) && tDay.Before(qStart), true
	case "nextquarter":
		nq := qStart.AddDate(0, 3, 0)
		return !tDay.Before(nq) && tDay.Before(nq.AddDate(0, 3, 0)), true
	case "thisyear":
		return tm.Year() == y, true
	case "lastyear":
		return tm.Year() == y-1, true
	case "nextyear":
		return tm.Year() == y+1, true
	case "yeartodate":
		ys := time.Date(y, time.January, 1, 0, 0, 0, 0, now.Location())
		return !tDay.Before(ys) && !tDay.After(dayStart), true
	case "q1":
		return tm.Month() >= time.January && tm.Month() <= time.March, true
	case "q2":
		return tm.Month() >= time.April && tm.Month() <= time.June, true
	case "q3":
		return tm.Month() >= time.July && tm.Month() <= time.September, true
	case "q4":
		return tm.Month() >= time.October && tm.Month() <= time.December, true
	case "m1", "m2", "m3", "m4", "m5", "m6", "m7", "m8", "m9", "m10", "m11", "m12":
		wantM, _ := strconv.Atoi(dt[1:])
		return int(tm.Month()) == wantM, true
	default:
		return false, false
	}
}

// xlsxTableTotalsSubtotalCode 将结构化表格列汇总函数名称映射为Excel SUBTOTAL(101..110)编号
// 入参: fnName 结构化表格汇总函数名称(sum/average/count/countNums/max/min/stdDev/var)
// 返回: int SUBTOTAL编号, bool 是否受支持
func xlsxTableTotalsSubtotalCode(fnName string) (int, bool) {
	switch strings.ToLower(strings.TrimSpace(fnName)) {
	case "average":
		return 101, true
	case "countnums":
		return 102, true
	case "count":
		return 103, true
	case "max":
		return 104, true
	case "min":
		return 105, true
	case "stddev":
		return 107, true
	case "sum":
		return 109, true
	case "var":
		return 110, true
	default:
		return 0, false
	}
}

// xlsxApplyTableFormulasAndHeaders 按结构化表格列定义自动补全表头、计算列公式与汇总行SUBTOTAL或标签
// 入参: s 目标工作表, tbl 结构化表格定义指针
func xlsxApplyTableFormulasAndHeaders(s *Sheet, tbl *SheetTable) {
	if s == nil || tbl == nil {
		return
	}
	if tbl.Ref.EndCol < tbl.Ref.StartCol || tbl.Ref.EndRow < tbl.Ref.StartRow {
		return
	}
	nCols := tbl.Ref.EndCol - tbl.Ref.StartCol + 1
	limitCols := min(nCols, len(tbl.Columns))
	if limitCols <= 0 {
		return
	}
	tblName := strings.TrimSpace(tbl.Name)
	if tblName == "" {
		tblName = strings.TrimSpace(tbl.DisplayName)
	}
	hdrRows := max(0, tbl.HeaderRowCount)
	totRows := 0
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		totRows = tbl.TotalsRowCount
	}
	dataStart := tbl.Ref.StartRow + hdrRows
	dataEnd := tbl.Ref.EndRow - totRows
	for ci := 0; ci < limitCols; ci++ {
		colIdx := tbl.Ref.StartCol + ci
		colDef := tbl.Columns[ci]
		colName := colDef.Name
		if hdrRows > 0 && colName != "" {
			hc := s.Cell(tbl.Ref.StartRow, colIdx)
			if hc.Type == CellEmpty && hc.Text == "" && hc.Raw == "" && hc.formula() == "" {
				s.SetCellValue(tbl.Ref.StartRow, colIdx, colName)
			}
		}
		if colDef.CalculatedColumnFormula != "" && dataStart <= dataEnd {
			fStr := strings.TrimPrefix(strings.TrimSpace(colDef.CalculatedColumnFormula), "=")
			for r := dataStart; r <= dataEnd; r++ {
				cell := s.Cell(r, colIdx)
				if cell.formula() == "" && cell.Type == CellEmpty && cell.Text == "" && cell.Raw == "" {
					s.SetCellFormula(r, colIdx, fStr)
				}
			}
		}
		if totRows > 0 && tbl.Ref.EndRow >= tbl.Ref.StartRow+hdrRows {
			totRow := tbl.Ref.EndRow
			if colDef.TotalsRowFormula != "" {
				fStr := strings.TrimPrefix(strings.TrimSpace(colDef.TotalsRowFormula), "=")
				s.SetCellFormula(totRow, colIdx, fStr)
			} else if code, okSub := xlsxTableTotalsSubtotalCode(colDef.TotalsRowFunction); okSub {
				var formula string
				if tblName != "" && colName != "" {
					formula = "SUBTOTAL(" + strconv.Itoa(code) + "," + tblName + "[" + colName + "])"
				} else if dataStart <= dataEnd {
					formula = "SUBTOTAL(" + strconv.Itoa(code) + "," + xlsxFormatCellRef(dataStart, colIdx) + ":" + xlsxFormatCellRef(dataEnd, colIdx) + ")"
				}
				if formula != "" {
					s.SetCellFormula(totRow, colIdx, formula)
				}
			} else if colDef.TotalsRowLabel != "" {
				s.SetCellValue(totRow, colIdx, colDef.TotalsRowLabel)
			}
		}
	}
}

// xlsxApplyOneAutoFilter 对工作表或结构化表格内的单个AutoFilter对象执行筛选并将结果归并至行可见状态映射以实现多表隔离
// 入参: s 目标工作表指针, af 自动筛选定义指针, cfMap 预计算的条件格式效果表（按需懒加载）, rowTouched 覆盖到的行集合, rowHiddenByAny 被任意筛选器隐藏的行集合
func xlsxApplyOneAutoFilter(s *Sheet, af *SheetAutoFilter, cfMap *map[xlsxMergeKey]*xlsxCFCellEffect, rowTouched, rowHiddenByAny map[int]bool) {
	if s == nil || af == nil || af.Ref == "" {
		return
	}
	rng, ok := xlsxParseRangeRef(af.Ref)
	if !ok || rng.EndRow <= rng.StartRow {
		return
	}
	date1904 := s.isDate1904()
	now := time.Now()
	needCF := false
	for _, fc := range af.FilterColumns {
		if fc.ColorFilter != nil || fc.IconFilter != nil {
			needCF = true
			break
		}
	}
	if needCF && *cfMap == nil {
		*cfMap = xlsxEvalSheetCFEffects(s)
	}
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
		vNum, vErr := strconv.ParseFloat(strings.TrimSpace(crit.Value), 64)
		vIsNum := vErr == nil && !math.IsNaN(vNum) && !math.IsInf(vNum, 0)
		switch op {
		case "equal":
			if cIsNum && vIsNum {
				return math.Abs(cNum-vNum) <= 1e-12
			}
			return xlsxWildcardMatch(crit.Value, txt)
		case "notequal":
			if cIsNum && vIsNum {
				return math.Abs(cNum-vNum) > 1e-12
			}
			return !xlsxWildcardMatch(crit.Value, txt)
		case "greaterthan":
			if vIsNum {
				return cIsNum && cNum > vNum
			}
			return strings.ToLower(txt) > strings.ToLower(crit.Value)
		case "greaterthanorequal":
			if vIsNum {
				return cIsNum && cNum >= vNum
			}
			return strings.ToLower(txt) >= strings.ToLower(crit.Value)
		case "lessthan":
			if vIsNum {
				return cIsNum && cNum < vNum
			}
			return strings.ToLower(txt) < strings.ToLower(crit.Value)
		case "lessthanorequal":
			if vIsNum {
				return cIsNum && cNum <= vNum
			}
			return strings.ToLower(txt) <= strings.ToLower(crit.Value)
		default:
			return true
		}
	}
	top10Cut := make(map[int]float64)
	dynAvg := make(map[int]float64)
	for fi, fc := range af.FilterColumns {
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
				k := int(math.Round(fc.Top10.Value))
				if fc.Top10.Percent {
					k = max(1, int(math.Floor(float64(len(nums))*fc.Top10.Value/100.0)))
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
		rowTouched[r] = true
		visible := true
		for fi, fc := range af.FilterColumns {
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
					if tm, okDt := xlsxPivotExtractCellDate(cell, date1904); okDt {
						for _, dg := range fc.DateGroups {
							grp := strings.ToLower(strings.TrimSpace(dg.DateTimeGrouping))
							okD := true
							if dg.Year > 0 && tm.Year() != dg.Year {
								okD = false
							}
							if okD && (grp == "month" || grp == "day" || grp == "hour" || grp == "minute" || grp == "second" || (grp == "" && dg.Month > 0)) {
								if dg.Month > 0 && int(tm.Month()) != dg.Month {
									okD = false
								}
							}
							if okD && (grp == "day" || grp == "hour" || grp == "minute" || grp == "second" || (grp == "" && dg.Day > 0)) {
								if dg.Day > 0 && tm.Day() != dg.Day {
									okD = false
								}
							}
							if okD && (grp == "hour" || grp == "minute" || grp == "second" || (grp == "" && dg.Hour > 0)) {
								if tm.Hour() != dg.Hour {
									okD = false
								}
							}
							if okD && (grp == "minute" || grp == "second" || (grp == "" && dg.Minute > 0)) {
								if tm.Minute() != dg.Minute {
									okD = false
								}
							}
							if okD && (grp == "second" || (grp == "" && dg.Second > 0)) {
								if tm.Second() != dg.Second {
									okD = false
								}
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
				if dt == "aboveaverage" || dt == "belowaverage" {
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
				} else {
					tm, okDt := xlsxPivotExtractCellDate(cell, date1904)
					if okMatch, known := xlsxMatchDynamicDateFilter(tm, now, dt); known {
						if !okDt || !okMatch {
							visible = false
							break
						}
					}
				}
			}
			if fc.ColorFilter != nil {
				hasDxf := fc.ColorFilter.HasDXFID || fc.ColorFilter.DXFID > 0
				wantClr := xlsxResolveColorFromDXFOrDirect(s, fc.ColorFilter.Color, fc.ColorFilter.DXFID, hasDxf, fc.ColorFilter.CellColor)
				var eff *xlsxCFCellEffect
				if *cfMap != nil {
					eff = (*cfMap)[xlsxMergeKey{r, col}]
				}
				gotClr := xlsxCellEffectiveColor(cell, eff, fc.ColorFilter.CellColor)
				if !xlsxColorEqual(gotClr, wantClr) {
					visible = false
					break
				}
			}
			if fc.IconFilter != nil {
				var eff *xlsxCFCellEffect
				if *cfMap != nil {
					eff = (*cfMap)[xlsxMergeKey{r, col}]
				}
				if fc.IconFilter.IconID < 0 {
					if eff != nil && eff.iconSet != nil {
						visible = false
						break
					}
				} else {
					if eff == nil || eff.iconSet == nil || (fc.IconFilter.IconSet != "" && !strings.EqualFold(eff.iconSet.setName, fc.IconFilter.IconSet)) || eff.iconSet.index != fc.IconFilter.IconID {
						visible = false
						break
					}
				}
			}
		}
		if !visible {
			rowHiddenByAny[r] = true
		}
	}
}

// xlsxRemoveCalcChainCell 从工作簿CalcChain中移除指定工作表坐标的计算链条目并置脏
// 入参: s 所属工作表指针, row 零基行号, col 零基列号
func xlsxRemoveCalcChainCell(s *Sheet, row, col int) {
	if s == nil || s.wb == nil {
		return
	}
	s.wb.dirtyData = true
	if len(s.wb.CalcChain) == 0 {
		return
	}
	sheetID := s.origSheetID
	if sheetID <= 0 {
		sheetID = xlsxResolveSheetIndex(s) + 1
	}
	ref := xlsxFormatCellRef(row, col)
	kept := s.wb.CalcChain[:0]
	for _, e := range s.wb.CalcChain {
		if strings.EqualFold(strings.TrimSpace(e.Ref), ref) && (sheetID <= 0 || e.SheetID == 0 || e.SheetID == sheetID) {
			continue
		}
		kept = append(kept, e)
	}
	s.wb.CalcChain = kept
}

// xlsxRewriteChartSeriesFormulas 统一重写图表系列全量公式字段中的工作表名或区域引用
// 入参: ser 目标图表系列指针, rewrite 公式改写函数
func xlsxRewriteChartSeriesFormulas(ser *ChartSeries, rewrite func(string) string) {
	if ser == nil {
		return
	}
	if ser.NameFormula != "" {
		ser.NameFormula = rewrite(ser.NameFormula)
	}
	if ser.CategoryFormula != "" {
		ser.CategoryFormula = rewrite(ser.CategoryFormula)
	}
	if ser.ValueFormula != "" {
		ser.ValueFormula = rewrite(ser.ValueFormula)
	}
	if ser.XFormula != "" {
		ser.XFormula = rewrite(ser.XFormula)
	}
	if ser.BubbleFormula != "" {
		ser.BubbleFormula = rewrite(ser.BubbleFormula)
	}
	if ser.DataLabelsRange != "" {
		ser.DataLabelsRange = rewrite(ser.DataLabelsRange)
	}
	for ei := range ser.ErrorBars {
		if ser.ErrorBars[ei].PlusFormula != "" {
			ser.ErrorBars[ei].PlusFormula = rewrite(ser.ErrorBars[ei].PlusFormula)
		}
		if ser.ErrorBars[ei].MinusFormula != "" {
			ser.ErrorBars[ei].MinusFormula = rewrite(ser.ErrorBars[ei].MinusFormula)
		}
	}
}

// xlsxCollectUsedCommentIDs 收集工作表（及所属工作簿）已有全部对话式批注ID并计算最大序号尾数以防删后碰撞
// 入参: s 目标工作表指针
// 返回: map[string]bool 已占用ID集合, int64 已有最大序号尾数
func xlsxCollectUsedCommentIDs(s *Sheet) (map[string]bool, int64) {
	used := make(map[string]bool)
	var maxSeq int64
	scan := func(sh *Sheet) {
		if sh == nil {
			return
		}
		for _, cm := range sh.Comments {
			if cm.ID == "" {
				continue
			}
			low := strings.ToLower(cm.ID)
			used[low] = true
			trimmed := strings.Trim(cm.ID, "{}")
			if dash := strings.LastIndexByte(trimmed, '-'); dash >= 0 && dash+1 < len(trimmed) {
				if v, err := strconv.ParseInt(trimmed[dash+1:], 10, 64); err == nil && v > maxSeq {
					maxSeq = v
				} else if vh, herr := strconv.ParseInt(trimmed[dash+1:], 16, 64); herr == nil && vh > maxSeq {
					maxSeq = vh
				}
			}
		}
	}
	if s != nil && s.wb != nil {
		for _, sh := range s.wb.Sheets {
			scan(sh)
		}
	} else {
		scan(s)
	}
	return used, maxSeq
}

// xlsxAllocUniqueCommentID 基于已占用ID集合与递增最大序号生成唯一对话式批注GUID
// 入参: prefix GUID前缀（如"{30000000-0000-0000-0001-"）, used 已占用ID集合, seq 递增序号指针
// 返回: string 唯一GUID字符串
func xlsxAllocUniqueCommentID(prefix string, used map[string]bool, seq *int64) string {
	for {
		*seq++
		cand := prefix + xlsxFormatPad12(int(*seq)) + "}"
		low := strings.ToLower(cand)
		if !used[low] {
			used[low] = true
			return cand
		}
	}
}

// xlsxRangesAnchor 计算矩形区域列表的最小左上角零基坐标作为CF/DV相对公式求值锚点
// 入参: rngs 零基矩形切片
// 返回: int 锚点行号, int 锚点列号
func xlsxRangesAnchor(rngs []CellRange) (int, int) {
	if len(rngs) == 0 {
		return 0, 0
	}
	ar, ac := rngs[0].StartRow, rngs[0].StartCol
	for _, rg := range rngs[1:] {
		if rg.StartRow < ar || (rg.StartRow == ar && rg.StartCol < ac) {
			ar, ac = rg.StartRow, rg.StartCol
		}
	}
	return ar, ac
}

// xlsxDedupCellRanges 去除矩形切片中的重复区间并保持稳定顺序
// 入参: rngs 零基矩形切片
// 返回: []CellRange 去重后的矩形切片
func xlsxDedupCellRanges(rngs []CellRange) []CellRange {
	if len(rngs) <= 1 {
		return rngs
	}
	seen := make(map[CellRange]bool, len(rngs))
	out := make([]CellRange, 0, len(rngs))
	for _, rg := range rngs {
		if !seen[rg] {
			seen[rg] = true
			out = append(out, rg)
		}
	}
	return out
}

// xlsxCFHasRelativeFormula 检测条件格式规则组是否包含公式表达式
// 入参: cf 条件格式规则组
// 返回: bool 是否包含公式
func xlsxCFHasRelativeFormula(cf ConditionalFormatting) bool {
	for _, rl := range cf.Rules {
		for _, f := range rl.Formulas {
			if strings.TrimSpace(f) != "" {
				return true
			}
		}
		for _, vo := range rl.Values {
			if strings.EqualFold(vo.Type, "formula") && strings.TrimSpace(vo.Value) != "" {
				return true
			}
		}
	}
	return false
}

// xlsxShiftCFFormulas 按相对锚点偏移增量同步平移条件格式规则中的所有公式与公式阈值
// 入参: cf 条件格式指针, dR 行偏移增量, dC 列偏移增量
func xlsxShiftCFFormulas(cf *ConditionalFormatting, dR, dC int) {
	if cf == nil || (dR == 0 && dC == 0) {
		return
	}
	for ri := range cf.Rules {
		for fi := range cf.Rules[ri].Formulas {
			if cf.Rules[ri].Formulas[fi] != "" {
				cf.Rules[ri].Formulas[fi] = xlsxShiftFormula(cf.Rules[ri].Formulas[fi], dR, dC)
			}
		}
		for vi := range cf.Rules[ri].Values {
			if strings.EqualFold(cf.Rules[ri].Values[vi].Type, "formula") && cf.Rules[ri].Values[vi].Value != "" {
				cf.Rules[ri].Values[vi].Value = xlsxShiftFormula(cf.Rules[ri].Values[vi].Value, dR, dC)
			}
		}
	}
}

// xlsxIsQuotedLiteralList 判断数据验证列表文本是否为单一双引号包裹的字面量列表(排除"A"&"B"等拼接公式)
// 入参: s 已去首尾空白的公式文本
// 返回: bool 是否为单一双引号字面量列表
func xlsxIsQuotedLiteralList(s string) bool {
	if len(s) < 2 || s[0] != '"' || s[len(s)-1] != '"' {
		return false
	}
	for i := 1; i < len(s)-1; i++ {
		if s[i] == '"' {
			if i+1 < len(s)-1 && s[i+1] == '"' {
				i++
				continue
			}
			return false
		}
	}
	return true
}

// xlsxHasTopLevelComma 判断公式文本在括号、花括号、方括号与引号之外是否包含顶层逗号
// 入参: s 公式文本
// 返回: bool 是否存在顶层逗号
func xlsxHasTopLevelComma(s string) bool {
	paren, brace, bracket := 0, 0, 0
	inStr, inQuote := false, false
	for i := 0; i < len(s); i++ {
		c := s[i]
		if inStr {
			if c == '"' {
				if i+1 < len(s) && s[i+1] == '"' {
					i++
					continue
				}
				inStr = false
			}
			continue
		}
		if inQuote {
			if c == '\'' {
				if i+1 < len(s) && s[i+1] == '\'' {
					i++
					continue
				}
				inQuote = false
			}
			continue
		}
		switch c {
		case '"':
			inStr = true
		case '\'':
			inQuote = true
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
		case '[':
			bracket++
		case ']':
			if bracket > 0 {
				bracket--
			}
		case ',':
			if paren == 0 && brace == 0 && bracket == 0 {
				return true
			}
		}
	}
	return false
}

// xlsxIsUnprefixedListFormula 判断无前导'='的列表验证文本是否为原生公式表达式(引用、跨表引用、溢出或函数调用)
// 入参: s 已去首尾空白的无前导'='列表公式文本
// 返回: bool 是否为原生公式表达式
func xlsxIsUnprefixedListFormula(s string) bool {
	if s == "" || xlsxIsQuotedLiteralList(s) || xlsxHasTopLevelComma(s) {
		return false
	}
	if _, ok := xlsxParseRangeRef(s); ok {
		return true
	}
	if _, _, ok := xlsxParseCellRef(s); ok {
		return true
	}
	if xlsxFormulaHasCrossSheetRef(s) || strings.HasSuffix(s, "#") {
		return true
	}
	trimmed := strings.TrimSuffix(s, "#")
	if len(trimmed) >= 3 && trimmed[len(trimmed)-1] == ')' {
		if lp := strings.IndexByte(trimmed, '('); lp == 0 {
			return true
		} else if lp > 0 {
			fn := strings.TrimSpace(trimmed[:lp])
			if fn != "" && xlsxIsFormulaIdentStart(fn[0]) {
				okFn := true
				for i := 1; i < len(fn); i++ {
					if !xlsxIsFormulaIdentPart(fn[i]) {
						okFn = false
						break
					}
				}
				if okFn {
					return true
				}
			}
		}
	}
	return false
}

// xlsxDVFormulaNeedsShift 判断数据验证公式字符串是否应按相对锚点平移（跳过字符串字面量、纯数字与无引号字面量列表）
// 入参: dvType 数据验证类型, expr 公式表达式
// 返回: bool 是否应执行公式平移
func xlsxDVFormulaNeedsShift(dvType, expr string) bool {
	tr := strings.TrimSpace(expr)
	if tr == "" {
		return false
	}
	if xlsxIsQuotedLiteralList(tr) {
		return false
	}
	if _, err := strconv.ParseFloat(tr, 64); err == nil {
		return false
	}
	if strings.EqualFold(strings.TrimSpace(dvType), "list") && !strings.HasPrefix(tr, "=") {
		if xlsxHasTopLevelComma(tr) {
			return false
		}
		return xlsxIsUnprefixedListFormula(tr)
	}
	return true
}

// xlsxShiftDVFormulas 按相对锚点偏移增量同步平移数据验证规则中的公式表达式
// 入参: dv 数据验证指针, dR 行偏移增量, dC 列偏移增量
func xlsxShiftDVFormulas(dv *DataValidation, dR, dC int) {
	if dv == nil || (dR == 0 && dC == 0) {
		return
	}
	shiftOne := func(expr string) string {
		if !xlsxDVFormulaNeedsShift(dv.Type, expr) {
			return expr
		}
		tr := strings.TrimSpace(expr)
		hasEq := strings.HasPrefix(tr, "=")
		body := strings.TrimPrefix(tr, "=")
		shifted := xlsxShiftFormula(body, dR, dC)
		if hasEq {
			return "=" + shifted
		}
		return shifted
	}
	if dv.Formula1 != "" {
		dv.Formula1 = shiftOne(dv.Formula1)
	}
	if dv.Formula2 != "" {
		dv.Formula2 = shiftOne(dv.Formula2)
	}
}

// xlsxWritePhoneticKey 将完整注音分段与注音属性写入去重键构造器
// 入参: kb 字符串构造器指针, phonetic 兼容拼音文本, runs 注音分段列表, props 注音属性指针
func xlsxWritePhoneticKey(kb *strings.Builder, phonetic string, runs []CellPhoneticRun, props *CellPhoneticProperties) {
	kb.WriteString("|ph:")
	kb.WriteString(strconv.Itoa(len(phonetic)))
	kb.WriteByte(':')
	kb.WriteString(phonetic)
	if len(runs) > 0 {
		kb.WriteString("|rph:")
		kb.WriteString(strconv.Itoa(len(runs)))
		for _, rp := range runs {
			kb.WriteByte(',')
			kb.WriteString(strconv.Itoa(rp.StartBase))
			kb.WriteByte('-')
			kb.WriteString(strconv.Itoa(rp.EndBase))
			kb.WriteByte(':')
			kb.WriteString(strconv.Itoa(len(rp.Text)))
			kb.WriteByte(':')
			kb.WriteString(rp.Text)
		}
	}
	if props != nil {
		kb.WriteString("|pp:")
		if props.HasFontID {
			kb.WriteByte('1')
		} else {
			kb.WriteByte('0')
		}
		kb.WriteByte(':')
		kb.WriteString(strconv.Itoa(props.FontID))
		kb.WriteByte(':')
		kb.WriteString(props.Type)
		kb.WriteByte(':')
		kb.WriteString(props.Align)
	}
}

// xlsxTimelineCacheMatchesID 按整段数值或精确等值判断日程表缓存名是否匹配目标透视表CacheID
// 入参: cacheName 日程表缓存名称, cacheID 透视表缓存编号
// 返回: bool 是否精确匹配
func xlsxTimelineCacheMatchesID(cacheName string, cacheID int) bool {
	s := strings.TrimSpace(cacheName)
	if s == "" || cacheID <= 0 {
		return false
	}
	end := len(s)
	start := end
	for start > 0 && s[start-1] >= '0' && s[start-1] <= '9' {
		start--
	}
	if start < end {
		n, err := strconv.Atoi(s[start:end])
		return err == nil && n == cacheID
	}
	for i := 0; i < len(s); {
		if s[i] < '0' || s[i] > '9' {
			i++
			continue
		}
		j := i
		for j < len(s) && s[j] >= '0' && s[j] <= '9' {
			j++
		}
		if n, err := strconv.Atoi(s[i:j]); err == nil && n == cacheID {
			return true
		}
		i = j
	}
	return false
}

// covers 判断指定单元格超链接是否已被某个区域超链接完全覆盖
// 入参: r 零基行号, c 零基列号, uri 外部链接URI, loc 内部跳转位置, tip 提示文本
// 返回: bool 是否命中相同属性区域超链接
func (idx *xlsxRangeHyperlinkIndex) covers(r, c int, uri, loc, tip string) bool {
	if idx == nil || len(idx.items) == 0 {
		return false
	}
	hi := sort.Search(len(idx.items), func(i int) bool {
		return idx.items[i].rng.StartRow > r
	})
	for i := hi - 1; i >= 0 && idx.prefixMaxEndRow[i] >= r; i-- {
		rhl := idx.items[i]
		if r <= rhl.rng.EndRow && c >= rhl.rng.StartCol && c <= rhl.rng.EndCol && uri == rhl.uri && loc == rhl.location && tip == rhl.tooltip {
			return true
		}
	}
	return false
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
		if math.IsNaN(v) || math.IsInf(v, 0) {
			p.err = true
			return 0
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
		if math.IsNaN(v) || math.IsInf(v, 0) {
			p.err = true
			return 0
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
		res := math.Pow(v, exp)
		if math.IsNaN(res) || math.IsInf(res, 0) {
			p.err = true
			return 0
		}
		return res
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
		var nameBuf strings.Builder
		closed := false
		for p.pos < len(p.src) {
			if p.src[p.pos] == endCh {
				if endCh == '\'' && p.pos+1 < len(p.src) && p.src[p.pos+1] == '\'' {
					nameBuf.WriteByte('\'')
					p.pos += 2
					continue
				}
				p.pos++
				closed = true
				break
			}
			nameBuf.WriteByte(p.src[p.pos])
			p.pos++
		}
		if !closed {
			p.err = true
			return 0
		}
		lowName := strings.ToLower(strings.TrimSpace(nameBuf.String()))
		if p.resolve != nil {
			v, _, isErr := p.resolve(lowName)
			if isErr {
				p.err = true
				return 0
			}
			return v
		}
		return p.fields[lowName]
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
		lowName := strings.ToLower(ident)
		if p.resolve != nil {
			v, found, isErr := p.resolve(lowName)
			if isErr {
				p.err = true
				return 0
			}
			if found {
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
		if v, ok := p.fields[lowName]; ok {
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
	var rawArgs []string
	p.skipSpaces()
	closed := false
	if p.pos < len(p.src) && p.src[p.pos] == ')' {
		p.pos++
		closed = true
	} else {
		argStart := p.pos
		depth := 0
		var quote byte
		for p.pos < len(p.src) {
			ch := p.src[p.pos]
			if quote != 0 {
				if ch == quote {
					if quote == '\'' && p.pos+1 < len(p.src) && p.src[p.pos+1] == '\'' {
						p.pos += 2
						continue
					}
					quote = 0
				}
				p.pos++
				continue
			}
			if ch == '\'' || ch == '"' {
				quote = ch
				p.pos++
				continue
			}
			if ch == '[' {
				quote = ']'
				p.pos++
				continue
			}
			if ch == '(' {
				depth++
				p.pos++
				continue
			}
			if ch == ')' {
				if depth == 0 {
					rawArgs = append(rawArgs, strings.TrimSpace(p.src[argStart:p.pos]))
					p.pos++
					closed = true
					break
				}
				depth--
				p.pos++
				continue
			}
			if ch == ',' && depth == 0 {
				rawArgs = append(rawArgs, strings.TrimSpace(p.src[argStart:p.pos]))
				p.pos++
				argStart = p.pos
				continue
			}
			p.pos++
		}
	}
	if !closed {
		p.err = true
		return 0
	}
	evalBranch := func(expr string) (float64, bool) {
		if expr == "" {
			return 0, true
		}
		sub := &xlsxPivotCalcParser{
			src:     expr,
			depth:   p.depth + 1,
			fields:  p.fields,
			resolve: p.resolve,
		}
		v := sub.parseCompare()
		sub.skipSpaces()
		if sub.err || sub.pos < len(sub.src) || math.IsNaN(v) || math.IsInf(v, 0) {
			return 0, true
		}
		return v, false
	}
	switch fn {
	case "IFERROR":
		if len(rawArgs) >= 2 {
			v0, err0 := evalBranch(rawArgs[0])
			if !err0 {
				return v0
			}
			v1, err1 := evalBranch(rawArgs[1])
			if err1 {
				p.err = true
				return 0
			}
			return v1
		}
	case "IF":
		if len(rawArgs) >= 2 {
			cond, errC := evalBranch(rawArgs[0])
			if errC {
				p.err = true
				return 0
			}
			if cond != 0 {
				v1, err1 := evalBranch(rawArgs[1])
				if err1 {
					p.err = true
					return 0
				}
				return v1
			}
			if len(rawArgs) >= 3 {
				v2, err2 := evalBranch(rawArgs[2])
				if err2 {
					p.err = true
					return 0
				}
				return v2
			}
			return 0
		}
	}
	args := make([]float64, len(rawArgs))
	for i, ra := range rawArgs {
		v, isErr := evalBranch(ra)
		if isErr {
			p.err = true
			return 0
		}
		args[i] = v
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
				d = math.Trunc(args[1])
			}
			var res float64
			if d >= 0 {
				pow := math.Pow(10, d)
				if math.IsInf(pow, 0) {
					return args[0]
				}
				res = math.Round(args[0]*pow) / pow
			} else {
				pow := math.Pow(10, -d)
				if math.IsInf(pow, 0) {
					return 0
				}
				res = math.Round(args[0]/pow) * pow
			}
			if math.IsNaN(res) || math.IsInf(res, 0) {
				p.err = true
				return 0
			}
			return res
		}
	case "SUM":
		s := 0.0
		for _, a := range args {
			s += a
		}
		if math.IsNaN(s) || math.IsInf(s, 0) {
			p.err = true
			return 0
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

// addWithPhoneticFull 将纯文本与完整<rPh>/<phoneticPr>注音元数据去重加入共享字符串表并返回零基索引
// 入参: s 纯文本字符串, phonetic 拼音读音文本, runs 注音分段切片, props 注音属性指针
// 返回: int 共享字符串零基索引
func (b *xlsxSSBuilder) addWithPhoneticFull(s, phonetic string, runs []CellPhoneticRun, props *CellPhoneticProperties) int {
	b.total++
	if phonetic == "" && len(runs) == 0 && props == nil {
		if b.plainIndex == nil {
			b.plainIndex = make(map[string]int, 64)
		}
		if idx, ok := b.plainIndex[s]; ok {
			return idx
		}
		idx := len(b.items)
		b.items = append(b.items, xlsxSSItem{plain: s})
		b.plainIndex[s] = idx
		b.estBytes += len(s) + 16
		return idx
	}
	var kb strings.Builder
	kb.WriteString("p:")
	kb.WriteString(strconv.Itoa(len(s)))
	kb.WriteByte(':')
	kb.WriteString(s)
	xlsxWritePhoneticKey(&kb, phonetic, runs, props)
	key := kb.String()
	if idx, ok := b.index[key]; ok {
		return idx
	}
	idx := len(b.items)
	item := xlsxSSItem{plain: s, phonetic: phonetic}
	if len(runs) > 0 {
		item.phoneticRuns = append([]CellPhoneticRun(nil), runs...)
	}
	if props != nil {
		pp := *props
		item.phoneticProps = &pp
	}
	b.items = append(b.items, item)
	b.index[key] = idx
	b.estBytes += len(s) + len(phonetic) + len(runs)*32 + 48
	return idx
}

// addRichWithPhoneticFull 将多段富文本片段切片与完整<rPh>/<phoneticPr>注音元数据去重加入共享字符串表
// 入参: runs 富文本片段切片, phonetic 拼音读音文本, phRuns 注音分段切片, phProps 注音属性指针
// 返回: int 共享字符串零基索引
func (b *xlsxSSBuilder) addRichWithPhoneticFull(runs []CellRichRun, phonetic string, phRuns []CellPhoneticRun, phProps *CellPhoneticProperties) int {
	b.total++
	var kb strings.Builder
	kb.WriteString("r:")
	kb.WriteString(strconv.Itoa(len(runs)))
	kb.WriteByte(':')
	for _, r := range runs {
		kb.WriteString(strconv.Itoa(len(r.Text)))
		kb.WriteByte(':')
		kb.WriteString(r.Text)
		kb.WriteByte(':')
		kb.WriteString(strconv.Itoa(len(r.FontFamily)))
		kb.WriteByte(':')
		kb.WriteString(r.FontFamily)
		kb.WriteByte(':')
		kb.WriteString(strconv.Itoa(len(r.FontScheme)))
		kb.WriteByte(':')
		kb.WriteString(r.FontScheme)
		kb.WriteByte(':')
		if isFiniteFloat(r.FontSize) && r.FontSize > 0 {
			kb.WriteString(xlsxFormatFloatTrim(xlsxClampFontSize(r.FontSize, xlsxDefaultFontSizePt), 1))
		} else {
			kb.WriteByte('0')
		}
		kb.WriteByte(':')
		if r.hasRPr {
			kb.WriteByte('P')
		}
		if r.inheritBase {
			kb.WriteByte('H')
		}
		if r.Bold {
			kb.WriteByte('B')
		} else if r.explicitBold {
			kb.WriteByte('b')
		}
		if r.Italic {
			kb.WriteByte('I')
		} else if r.explicitItalic {
			kb.WriteByte('i')
		}
		if r.Underline {
			kb.WriteByte('U')
			kb.WriteString(strconv.Itoa(len(r.UnderlineStyle)))
			kb.WriteByte(':')
			kb.WriteString(r.UnderlineStyle)
		} else if r.explicitUnderline {
			kb.WriteByte('u')
		}
		if r.Strikeout {
			kb.WriteByte('S')
		} else if r.explicitStrikeout {
			kb.WriteByte('s')
		}
		kb.WriteString(strconv.Itoa(len(r.FontBaseline)))
		kb.WriteByte(':')
		kb.WriteString(r.FontBaseline)
		if r.ThemeColor != nil {
			kb.WriteString("TC:")
			kb.WriteString(strconv.Itoa(r.ThemeColor.Theme))
			kb.WriteByte(',')
			kb.WriteString(strconv.Itoa(int(math.Round(xlsxClampTint(r.ThemeColor.Tint) * 1000.0))))
		} else if r.Color != nil {
			var ch [8]byte
			xlsxWriteColorARGBHex(&ch, *r.Color)
			kb.WriteString("RC:")
			kb.Write(ch[:])
		}
		kb.WriteByte(';')
	}
	xlsxWritePhoneticKey(&kb, phonetic, phRuns, phProps)
	key := kb.String()
	if idx, ok := b.index[key]; ok {
		return idx
	}
	idx := len(b.items)
	item := xlsxSSItem{runs: xlsxCloneRichRuns(runs), phonetic: phonetic}
	if len(phRuns) > 0 {
		item.phoneticRuns = append([]CellPhoneticRun(nil), phRuns...)
	}
	if phProps != nil {
		pp := *phProps
		item.phoneticProps = &pp
	}
	b.items = append(b.items, item)
	b.index[key] = idx
	est := 16 + len(phonetic) + len(phRuns)*32
	for _, r := range runs {
		est += len(r.Text) + 48
	}
	b.estBytes += est
	return idx
}

// mergeFrom 将分表局部共享字符串构建器按原始注册顺序确定性归并至全局构建器并返回局部到全局索引映射
// 入参: src 局部共享字符串构建器
// 返回: []int 局部索引到全局索引映射切片
func (b *xlsxSSBuilder) mergeFrom(src *xlsxSSBuilder) []int {
	if src == nil || len(src.items) == 0 {
		return nil
	}
	idxMap := make([]int, len(src.items))
	for i := range src.items {
		it := &src.items[i]
		if len(it.runs) > 0 {
			idxMap[i] = b.addRichWithPhoneticFull(it.runs, it.phonetic, it.phoneticRuns, it.phoneticProps)
		} else {
			idxMap[i] = b.addWithPhoneticFull(it.plain, it.phonetic, it.phoneticRuns, it.phoneticProps)
		}
	}
	b.total += src.total - len(src.items)
	return idxMap
}

// buildXML 序列化去重共享字符串表（含富文本<r>、<rPh>/<phoneticPr>注音与ST_Xstring编码）为xl/sharedStrings.xml字节切片
// 返回: []byte sharedStrings.xml字节切片
func (b *xlsxSSBuilder) buildXML() []byte {
	capEst := b.estBytes + 256
	if capEst < 256 {
		capEst = 256
	}
	buf := make([]byte, 0, capEst)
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
			if it.phonetic != "" || len(it.phoneticRuns) > 0 || it.phoneticProps != nil {
				rLen := 0
				for _, rr := range it.runs {
					rLen += xlsxUTF16Len(rr.Text)
				}
				buf = xlsxAppendPhoneticFullXML(buf, it.phonetic, it.phoneticRuns, it.phoneticProps, rLen)
			}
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
		buf = append(buf, `</t>`...)
		if it.phonetic != "" || len(it.phoneticRuns) > 0 || it.phoneticProps != nil {
			buf = xlsxAppendPhoneticFullXML(buf, it.phonetic, it.phoneticRuns, it.phoneticProps, xlsxUTF16Len(it.plain))
		}
		buf = append(buf, `</si>`...)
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
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(e.grad.Degree, 0), 2))
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(e.grad.Left, 0), 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(e.grad.Right, 0), 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(e.grad.Top, 0), 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(e.grad.Bottom, 0), 4))
		for _, st := range e.grad.Stops {
			var ch [8]byte
			xlsxWriteColorARGBHex(&ch, st.Color)
			kb.WriteByte('|')
			kb.WriteString(xlsxFormatFloatTrim(clamp01(st.Offset), 4))
			kb.WriteByte('=')
			kb.Write(ch[:])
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
			kb.WriteString(strconv.Itoa(int(math.Round(xlsxClampTint(e.fgTheme.Tint) * 1000.0))))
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
		g.Degree = xlsxFiniteOr(g.Degree, 0)
		g.Left = xlsxFiniteOr(g.Left, 0)
		g.Right = xlsxFiniteOr(g.Right, 0)
		g.Top = xlsxFiniteOr(g.Top, 0)
		g.Bottom = xlsxFiniteOr(g.Bottom, 0)
		g.Stops = append([]CellGradientStop(nil), e.grad.Stops...)
		cp.grad = &g
	}
	if e.fgTheme != nil {
		tc := *e.fgTheme
		tc.Tint = xlsxClampTint(tc.Tint)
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

// seedPreservedDxfs 按原始零基下标逐槽位预置源styles.xml的dxfs列表以维持透传透视表dxfId绝对索引不变
// 入参: srcDxfs 源styles.xml原始差分样式切片
func (b *xlsxStyleBuilder) seedPreservedDxfs(srcDxfs []ConditionalFormatStyle) {
	if b == nil || len(srcDxfs) == 0 || len(b.dxfs) > 0 {
		return
	}
	for _, dxf := range srcDxfs {
		idx := len(b.dxfs)
		b.dxfs = append(b.dxfs, dxf)
		key := b.dxfKey(dxf)
		if _, exists := b.dxfIndex[key]; !exists {
			b.dxfIndex[key] = idx
		}
	}
}

// dxfKey 计算单条条件格式差分样式用于去重索引的规范化签名键
// 入参: dxf 条件格式差分样式
// 返回: string 规范化去重键
func (b *xlsxStyleBuilder) dxfKey(dxf ConditionalFormatStyle) string {
	var kb strings.Builder
	kb.WriteString(dxf.FontFamily)
	kb.WriteByte('|')
	if isFiniteFloat(dxf.FontSize) && dxf.FontSize > 0 {
		kb.WriteString(xlsxFormatFloatTrim(xlsxClampFontSize(dxf.FontSize, xlsxDefaultFontSizePt), 1))
	} else {
		kb.WriteByte('0')
	}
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
		var ch [8]byte
		xlsxWriteColorARGBHex(&ch, *dxf.FontColor)
		kb.WriteString("FC:")
		kb.Write(ch[:])
	}
	if dxf.FillColor != nil {
		var ch [8]byte
		xlsxWriteColorARGBHex(&ch, *dxf.FillColor)
		kb.WriteString("FL:")
		kb.Write(ch[:])
	}
	if dxf.FillBackgroundColor != nil {
		var ch [8]byte
		xlsxWriteColorARGBHex(&ch, *dxf.FillBackgroundColor)
		kb.WriteString("FB:")
		kb.Write(ch[:])
	}
	kb.WriteString("FP:")
	kb.WriteString(dxf.FillPattern)
	if dxf.GradientFill != nil && len(dxf.GradientFill.Stops) > 0 {
		g := dxf.GradientFill
		kb.WriteString("GF:")
		kb.WriteString(g.Type)
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(g.Degree, 0), 2))
		kb.WriteByte(':')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(g.Left, 0), 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(g.Right, 0), 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(g.Top, 0), 4))
		kb.WriteByte(',')
		kb.WriteString(xlsxFormatFloatTrim(xlsxFiniteOr(g.Bottom, 0), 4))
		for _, st := range g.Stops {
			var ch [8]byte
			xlsxWriteColorARGBHex(&ch, st.Color)
			kb.WriteByte('|')
			kb.WriteString(xlsxFormatFloatTrim(clamp01(st.Offset), 4))
			kb.WriteByte('=')
			kb.Write(ch[:])
		}
	}
	kb.WriteString("NF:")
	kb.WriteString(dxf.NumberFormat)
	writeBorderKey := func(tag string, bd *CellBorder) {
		if bd == nil {
			return
		}
		kb.WriteString(tag)
		kb.WriteByte(':')
		kb.WriteString(bd.Style)
		if bd.ThemeColor != nil {
			kb.WriteString(":T")
			kb.WriteString(strconv.Itoa(bd.ThemeColor.Theme))
			kb.WriteByte(',')
			kb.WriteString(strconv.Itoa(int(math.Round(xlsxClampTint(bd.ThemeColor.Tint) * 1000.0))))
		} else if bd.Color != nil {
			var ch [8]byte
			xlsxWriteColorARGBHex(&ch, *bd.Color)
			kb.WriteString(":R")
			kb.Write(ch[:])
		}
		kb.WriteByte('|')
	}
	for i := 0; i < 4; i++ {
		writeBorderKey("BD"+string(byte('0'+i)), dxf.Borders[i])
	}
	writeBorderKey("IH", dxf.InsideH)
	writeBorderKey("IV", dxf.InsideV)
	writeBorderKey("DG", dxf.Diagonal)
	if dxf.DiagonalUp {
		kb.WriteString("DU:1|")
	}
	if dxf.DiagonalDown {
		kb.WriteString("DD:1|")
	}
	return kb.String()
}

// addDXF 将条件格式差分样式去重加入dxfs表并返回其零基索引
// 入参: dxf 条件格式差分样式
// 返回: int 差分样式表零基索引
func (b *xlsxStyleBuilder) addDXF(dxf ConditionalFormatStyle) int {
	key := b.dxfKey(dxf)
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

// addStyleWithCheckbox 按样式值签名去重注册单元格样式并可选附加原生复选框xfControls扩展标记
// 入参: st 单元格样式指针, isCheckbox 是否为复选框单元格
// 返回: int cellXfs零基样式索引
func (b *xlsxStyleBuilder) addStyleWithCheckbox(st *CellStyle, isCheckbox bool) int {
	return b.addStyleWithCheckboxCore(st, isCheckbox, b.usePtrCache)
}

// addStyleWithCheckboxCore 执行单元格样式去重注册并按需启用指针级快速缓存
// 入参: st 单元格样式指针, isCheckbox 是否为复选框单元格, usePtrCache 是否允许按指针快查
// 返回: int cellXfs零基样式索引
func (b *xlsxStyleBuilder) addStyleWithCheckboxCore(st *CellStyle, isCheckbox, usePtrCache bool) int {
	if st == nil && !isCheckbox {
		return 0
	}
	if usePtrCache && st != nil {
		if !isCheckbox {
			if idx, ok := b.ptrCache[st]; ok {
				return idx
			}
		} else if idx, ok := b.ptrCbCache[st]; ok {
			return idx
		}
	}
	var base CellStyle
	if st != nil {
		base = *st
	}
	numID := b.addNumFmt(base.NumberFormat)
	if numID == 0 && base.NumberFormat == "" && base.NumberFormatID > 0 {
		numID = base.NumberFormatID
	}
	fam := strings.TrimSpace(base.FontFamily)
	scheme := strings.ToLower(strings.TrimSpace(base.FontScheme))
	if fam == "" {
		fam = b.fonts[0].family
		if scheme == "" {
			scheme = b.fonts[0].scheme
		}
	}
	sz := xlsxClampFontSize(base.FontSize, float64(b.fonts[0].sizeTent)/10.0)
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
		vertAlign:      strings.ToLower(strings.TrimSpace(base.FontBaseline)),
		colorHex:       fontColorHex,
	}
	if base.FontThemeColor != nil {
		fk.hasThemeClr = true
		fk.themeIdx = base.FontThemeColor.Theme
		fk.themeTintMill = int(math.Round(xlsxClampTint(base.FontThemeColor.Tint) * 1000.0))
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
		if base.FillBackgroundColor != nil {
			bgHex = xlsxColorToARGBHex(*base.FillBackgroundColor)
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
			sd := xlsxBorderSideKey{style: base.Borders[i].Style, colorHex: cHex}
			if base.Borders[i].ThemeColor != nil {
				sd.hasThemeClr = true
				sd.themeIdx = base.Borders[i].ThemeColor.Theme
				sd.themeTintMill = int(math.Round(xlsxClampTint(base.Borders[i].ThemeColor.Tint) * 1000.0))
			}
			bk.sides[i] = sd
		}
	}
	if base.Diagonal != nil && base.Diagonal.Style != "" && !strings.EqualFold(base.Diagonal.Style, "none") && (base.DiagonalUp || base.DiagonalDown) {
		cHex := "FF000000"
		if base.Diagonal.Color != nil {
			cHex = xlsxColorToARGBHex(*base.Diagonal.Color)
		}
		sd := xlsxBorderSideKey{style: base.Diagonal.Style, colorHex: cHex}
		if base.Diagonal.ThemeColor != nil {
			sd.hasThemeClr = true
			sd.themeIdx = base.Diagonal.ThemeColor.Theme
			sd.themeTintMill = int(math.Round(xlsxClampTint(base.Diagonal.ThemeColor.Tint) * 1000.0))
		}
		bk.diagonal = sd
		bk.diagUp = base.DiagonalUp
		bk.diagDown = base.DiagonalDown
	}
	borderID := b.addBorder(bk)
	styleXfID := 0
	if name := strings.TrimSpace(base.StyleName); name != "" {
		if len(b.namedStyleXfIdx) == 0 && len(b.namedStyles) > 0 {
			b.initNamedStyleMap()
		}
		if sid, ok := b.namedStyleXfIdx[strings.ToLower(name)]; ok {
			styleXfID = sid
		}
	}
	xk := xlsxXfKey{
		numFmtID:        numID,
		fontID:          fontID,
		fillID:          fillID,
		borderID:        borderID,
		styleXfID:       styleXfID,
		hAlign:          strings.TrimSpace(base.Align),
		vAlign:          strings.TrimSpace(base.VerticalAlign),
		wrapText:        base.WrapText,
		textRot:         xlsxSanitizeTextRotation(base.TextRotation),
		indent:          base.Indent,
		shrinkToFit:     base.ShrinkToFit,
		justifyLastLine: base.JustifyLastLine,
		readingOrder:    base.ReadingOrder,
		isCheckbox:      isCheckbox,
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
	idx, ok := b.xfIndex[xk]
	if !ok {
		idx = len(b.xfs)
		b.xfs = append(b.xfs, xk)
		b.xfIndex[xk] = idx
		if b.trackLocalSrc {
			b.localStyleSrcs = append(b.localStyleSrcs, xlsxLocalStyleSrc{st: st, isCb: isCheckbox})
		}
	}
	if usePtrCache && st != nil {
		if !isCheckbox {
			b.ptrCache[st] = idx
		} else {
			b.ptrCbCache[st] = idx
		}
	}
	return idx
}

// mergeFrom 将分表局部样式构建器按原始注册顺序确定性归并至全局构建器并返回局部到全局索引映射
// 入参: src 局部样式构建器
// 返回: []int 局部xf索引到全局xf索引映射切片
func (b *xlsxStyleBuilder) mergeFrom(src *xlsxStyleBuilder) []int {
	if src == nil || len(src.xfs) == 0 {
		return nil
	}
	idxMap := make([]int, len(src.xfs))
	for i := 1; i < len(src.localStyleSrcs); i++ {
		item := src.localStyleSrcs[i]
		idxMap[i] = b.addStyleWithCheckbox(item.st, item.isCb)
	}
	if src.hasCheckbox {
		b.hasCheckbox = true
	}
	return idxMap
}

// initNamedStyleMap 按与buildXML完全一致的命名样式排布预建立小写名称到cellStyleXfs索引的映射
func (b *xlsxStyleBuilder) initNamedStyleMap() {
	b.namedStyleXfIdx = make(map[string]int, len(b.namedStyles)+1)
	var names []string
	normalIdx := -1
	for _, ns := range b.namedStyles {
		if ns.Name == "" {
			continue
		}
		if normalIdx < 0 && strings.EqualFold(ns.Name, "Normal") && (!ns.HasBuiltinID || ns.BuiltinID == 0) {
			normalIdx = len(names)
		}
		names = append(names, ns.Name)
	}
	if normalIdx < 0 {
		names = append([]string{"Normal"}, names...)
	} else if normalIdx > 0 {
		norm := names[normalIdx]
		copy(names[1:normalIdx+1], names[0:normalIdx])
		names[0] = norm
	}
	for i, n := range names {
		low := strings.ToLower(strings.TrimSpace(n))
		if _, exists := b.namedStyleXfIdx[low]; !exists {
			b.namedStyleXfIdx[low] = i
		}
	}
}

// buildXML 严格按ECMA-376第18.8节元素顺序生成包含主题色、渐变、图案、对角边框、命名样式、自定义表样式、dxfs与调色板的xl/styles.xml
// 返回: []byte styles.xml字节切片
func (b *xlsxStyleBuilder) buildXML() []byte {
	type tableStyleElemRef struct {
		elemType string
		dxfID    int
		size     int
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
			canonK := xlsxCanonicalTableStyleType(k)
			sz := 0
			if ts.ElementSizes != nil {
				if v, ok := ts.ElementSizes[k]; ok {
					sz = v
				} else if v, ok := ts.ElementSizes[canonK]; ok {
					sz = v
				} else {
					for sk, sv := range ts.ElementSizes {
						if strings.EqualFold(sk, k) {
							sz = sv
							break
						}
					}
				}
			}
			tb.elems = append(tb.elems, tableStyleElemRef{elemType: canonK, dxfID: b.addDXF(ts.Elements[k]), size: sz})
		}
		builtTableStyles = append(builtTableStyles, tb)
	}
	type namedStyleRec struct {
		ns      WorkbookNamedStyle
		styleXf xlsxXfKey
	}
	var namedRecs []namedStyleRec
	normalIdx := -1
	for _, ns := range b.namedStyles {
		if ns.Name == "" {
			continue
		}
		var xf xlsxXfKey
		if ns.Style != nil {
			cpSt := *ns.Style
			cpSt.StyleName = ""
			idx := b.addStyleWithCheckboxCore(&cpSt, false, false)
			xf = b.xfs[idx]
		}
		if normalIdx < 0 && strings.EqualFold(ns.Name, "Normal") && (!ns.HasBuiltinID || ns.BuiltinID == 0) {
			normalIdx = len(namedRecs)
		}
		namedRecs = append(namedRecs, namedStyleRec{ns: ns, styleXf: xf})
	}
	if normalIdx < 0 {
		namedRecs = append([]namedStyleRec{{
			ns: WorkbookNamedStyle{Name: "Normal", BuiltinID: 0, HasBuiltinID: true},
		}}, namedRecs...)
	} else if normalIdx > 0 {
		norm := namedRecs[normalIdx]
		copy(namedRecs[1:normalIdx+1], namedRecs[0:normalIdx])
		namedRecs[0] = norm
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
		buf = xlsxAppendStyleXfXMLWithBagID(buf, xf, xf.numFmtID, xf.fontID, xf.fillID, xf.borderID, b.checkboxBagID)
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
		buf = xlsxAppendDXFBodyXML(buf, "dxf", d)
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
				if el.size > 1 {
					buf = append(buf, `" size="`...)
					buf = strconv.AppendInt(buf, int64(el.size), 10)
				}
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
			const hex = "0123456789ABCDEF"
			buf = append(buf, `<rgbColor rgb="00`...)
			buf = append(buf, hex[rgb[0]>>4], hex[rgb[0]&0x0F], hex[rgb[1]>>4], hex[rgb[1]&0x0F], hex[rgb[2]>>4], hex[rgb[2]&0x0F])
			buf = append(buf, `"/>`...)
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
	wb.markFullDirty()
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

// FindSheet 按名称查找工作表并返回其指针视图，未命中返回nil
// 入参: name 工作表名称
// 返回: *Sheet 命中的工作表指针
func (wb *Workbook) FindSheet(name string) *Sheet {
	idx := wb.SheetIndex(name)
	if idx < 0 {
		return nil
	}
	return wb.Sheets[idx]
}

// DeleteSheet 按名称删除工作表并同步修正活动工作表索引、局部定义名称绑定与计算链索引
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
	delOrigID := 0
	if wb.Sheets[idx] != nil {
		delOrigID = wb.Sheets[idx].origSheetID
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
			if dn.HasLocalSheetID {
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
	if len(wb.CalcChain) > 0 {
		keptCC := wb.CalcChain[:0]
		if delOrigID > 0 {
			for _, e := range wb.CalcChain {
				if e.SheetID == delOrigID {
					continue
				}
				keptCC = append(keptCC, e)
			}
		} else {
			delSheetID := idx + 1
			for _, e := range wb.CalcChain {
				if e.SheetID == delSheetID {
					continue
				}
				if e.SheetID > delSheetID {
					e.SheetID--
				}
				keptCC = append(keptCC, e)
			}
		}
		wb.CalcChain = keptCC
	}
	if len(wb.CustomViews) > 0 {
		for vi := range wb.CustomViews {
			if delOrigID > 0 {
				if wb.CustomViews[vi].ActiveSheetID == delOrigID {
					wb.CustomViews[vi].ActiveSheetID = 0
				}
			} else if wb.CustomViews[vi].ActiveSheetID > 0 {
				delSheetID := idx + 1
				if wb.CustomViews[vi].ActiveSheetID == delSheetID {
					wb.CustomViews[vi].ActiveSheetID = 0
				} else if wb.CustomViews[vi].ActiveSheetID > delSheetID {
					wb.CustomViews[vi].ActiveSheetID--
				}
			}
		}
	}
	wb.markFullDirty()
	xlsxRebindWorkbookSheets(wb)
	return nil
}

// RenameSheet 重命名指定工作表并自动联动更新全工作簿公式、命名区域、图表、数据验证、条件格式、迷你图、表单控件、结构化表格、透视表与内部超链接引用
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
	renameFn := func(expr string) string {
		return xlsxRenameSheetInFormula(expr, actualOld, target)
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				changed := false
				if cell.formula() != "" {
					nf := renameFn(cell.formula())
					if nf != cell.formula() {
						cell.ensureExtra().Formula = nf
						changed = true
					}
				}
				if cell.sharedShiftedFormula() != "" {
					if cell.Extra != nil {
						cell.Extra.sharedShiftedFormula = ""
					}
					changed = true
				}
				if cell.linkLocation() != "" {
					nl := renameFn(cell.linkLocation())
					if nl != cell.linkLocation() {
						cell.ensureExtra().LinkLocation = nl
						changed = true
					}
				}
				if cell.dataTableR1() != "" {
					nr1 := renameFn(cell.dataTableR1())
					if nr1 != cell.dataTableR1() {
						cell.ensureExtra().DataTableR1 = nr1
						changed = true
					}
				}
				if cell.dataTableR2() != "" {
					nr2 := renameFn(cell.dataTableR2())
					if nr2 != cell.dataTableR2() {
						cell.ensureExtra().DataTableR2 = nr2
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
					sh.ConditionalFormats[i].Rules[j].Formulas[k] = renameFn(sh.ConditionalFormats[i].Rules[j].Formulas[k])
				}
				for v := range sh.ConditionalFormats[i].Rules[j].Values {
					if strings.EqualFold(sh.ConditionalFormats[i].Rules[j].Values[v].Type, "formula") && sh.ConditionalFormats[i].Rules[j].Values[v].Value != "" {
						sh.ConditionalFormats[i].Rules[j].Values[v].Value = renameFn(sh.ConditionalFormats[i].Rules[j].Values[v].Value)
					}
				}
			}
		}
		for i := range sh.DataValidations {
			if sh.DataValidations[i].Formula1 != "" {
				sh.DataValidations[i].Formula1 = renameFn(sh.DataValidations[i].Formula1)
			}
			if sh.DataValidations[i].Formula2 != "" {
				sh.DataValidations[i].Formula2 = renameFn(sh.DataValidations[i].Formula2)
			}
		}
		for i := range sh.SparklineGroups {
			for j := range sh.SparklineGroups[i].Sparklines {
				if sh.SparklineGroups[i].Sparklines[j].Formula != "" {
					sh.SparklineGroups[i].Sparklines[j].Formula = renameFn(sh.SparklineGroups[i].Sparklines[j].Formula)
				}
			}
			if sh.SparklineGroups[i].DateAxisFormula != "" {
				sh.SparklineGroups[i].DateAxisFormula = renameFn(sh.SparklineGroups[i].DateAxisFormula)
			}
		}
		for i := range sh.rangeHyperlinks {
			if sh.rangeHyperlinks[i].location != "" {
				sh.rangeHyperlinks[i].location = renameFn(sh.rangeHyperlinks[i].location)
			}
		}
		for i := range sh.Charts {
			ch := sh.Charts[i].Chart
			if ch == nil {
				continue
			}
			chartChanged := false
			renameChart := func(expr string) string {
				upd := renameFn(expr)
				if upd != expr {
					chartChanged = true
				}
				return upd
			}
			if ch.TitleFormula != "" {
				ch.TitleFormula = renameChart(ch.TitleFormula)
			}
			for j := range ch.Series {
				xlsxRewriteChartSeriesFormulas(&ch.Series[j], renameChart)
			}
			if chartChanged {
				if len(ch.Series) > 0 {
					ch.RawXML = nil
					ch.hasOrigFingerprint = false
					ch.hasOrigSeriesFingerprint = false
				} else if len(ch.RawXML) > 0 {
					ch.RawXML, _ = xlsxRewriteRawChartFormulaXML(ch.RawXML, renameFn)
				}
			} else if len(ch.RawXML) > 0 {
				if upd, ok := xlsxRewriteRawChartFormulaXML(ch.RawXML, renameFn); ok {
					if len(ch.Series) > 0 {
						ch.RawXML = nil
						ch.hasOrigFingerprint = false
						ch.hasOrigSeriesFingerprint = false
					} else {
						ch.RawXML = upd
					}
				}
			}
		}
		for i := range sh.FormControls {
			if sh.FormControls[i].LinkedCell != "" {
				sh.FormControls[i].LinkedCell = renameFn(sh.FormControls[i].LinkedCell)
			}
			if sh.FormControls[i].InputRange != "" {
				sh.FormControls[i].InputRange = renameFn(sh.FormControls[i].InputRange)
			}
		}
		for i := range sh.Tables {
			for j := range sh.Tables[i].Columns {
				if sh.Tables[i].Columns[j].CalculatedColumnFormula != "" {
					sh.Tables[i].Columns[j].CalculatedColumnFormula = renameFn(sh.Tables[i].Columns[j].CalculatedColumnFormula)
				}
				if sh.Tables[i].Columns[j].TotalsRowFormula != "" {
					sh.Tables[i].Columns[j].TotalsRowFormula = renameFn(sh.Tables[i].Columns[j].TotalsRowFormula)
				}
			}
		}
		for i := range sh.PivotTables {
			if strings.EqualFold(sh.PivotTables[i].SourceSheet, actualOld) {
				sh.PivotTables[i].SourceSheet = target
				sh.PivotTables[i].origModified = true
			}
		}
	}
	for i := range wb.DefinedNames {
		if wb.DefinedNames[i].Formula != "" {
			wb.DefinedNames[i].Formula = renameFn(wb.DefinedNames[i].Formula)
		}
	}
	wb.markFullDirty()
	return nil
}

// DuplicateSheet 深拷贝指定源工作表全部数据、样式、绘图、批注、验证与保护配置，独立克隆透视表部件并全局唯一重命名结构化表格、透视表、切片器与日程表
// 入参: srcName 源工作表名称, dstName 新目标工作表名称
// 返回: *Sheet 拷贝生成的新工作表指针, error 参数非法、未找到或重名错误
func (wb *Workbook) DuplicateSheet(srcName, dstName string) (*Sheet, error) {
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
	usedTables := make(map[string]bool)
	usedPivots := make(map[string]bool)
	usedSlicers := make(map[string]bool)
	usedSlicerCaches := make(map[string]bool)
	usedTimelines := make(map[string]bool)
	usedTimelineCaches := make(map[string]bool)
	usedQueryTables := make(map[string]bool)
	usedCodeNames := make(map[string]bool)
	usedCommentGUIDs := make(map[string]bool)
	if wb.CodeName != "" {
		usedCodeNames[strings.ToLower(wb.CodeName)] = true
	}
	maxCacheID := 0
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		if sh.CodeName != "" {
			usedCodeNames[strings.ToLower(sh.CodeName)] = true
		}
		for _, t := range sh.Tables {
			if t.Name != "" {
				usedTables[strings.ToLower(t.Name)] = true
			}
			if t.DisplayName != "" {
				usedTables[strings.ToLower(t.DisplayName)] = true
			}
		}
		for _, pt := range sh.PivotTables {
			if pt.Name != "" {
				usedPivots[strings.ToLower(pt.Name)] = true
			}
			if pt.CacheID > maxCacheID {
				maxCacheID = pt.CacheID
			}
		}
		for _, sl := range sh.Slicers {
			if sl.Name != "" {
				usedSlicers[strings.ToLower(sl.Name)] = true
			}
			if sl.CacheName != "" {
				usedSlicerCaches[strings.ToLower(sl.CacheName)] = true
			}
		}
		for _, tl := range sh.Timelines {
			if tl.Name != "" {
				usedTimelines[strings.ToLower(tl.Name)] = true
			}
			if tl.CacheName != "" {
				usedTimelineCaches[strings.ToLower(tl.CacheName)] = true
			}
		}
		for _, qt := range sh.QueryTables {
			if qt.Name != "" {
				usedQueryTables[strings.ToLower(qt.Name)] = true
			}
		}
		for _, cm := range sh.Comments {
			if cm.ID != "" {
				usedCommentGUIDs[strings.ToUpper(strings.TrimSpace(cm.ID))] = true
			}
			if cm.ParentID != "" {
				usedCommentGUIDs[strings.ToUpper(strings.TrimSpace(cm.ParentID))] = true
			}
			for _, mt := range cm.Mentions {
				if mt.MentionID != "" {
					usedCommentGUIDs[strings.ToUpper(strings.TrimSpace(mt.MentionID))] = true
				}
			}
		}
	}
	allocUnique := func(base, defPrefix string, used map[string]bool) string {
		b := strings.TrimSpace(base)
		if b == "" {
			b = defPrefix
		}
		if !used[strings.ToLower(b)] {
			used[strings.ToLower(b)] = true
			return b
		}
		for seq := 2; ; seq++ {
			cand := b + "_" + strconv.Itoa(seq)
			if !used[strings.ToLower(cand)] {
				used[strings.ToLower(cand)] = true
				return cand
			}
		}
	}
	cp := xlsxCloneSheet(wb.Sheets[idx])
	cp.Name = target
	cp.wb = wb
	cp.srcPartPath = ""
	cp.origQueryTablePaths = nil
	cp.origQueryTables = nil
	if cp.CodeName != "" {
		cp.CodeName = allocUnique(cp.CodeName, "Sheet", usedCodeNames)
	}
	for i := range cp.QueryTables {
		cp.QueryTables[i].Name = allocUnique(cp.QueryTables[i].Name, "QueryTable", usedQueryTables)
	}
	if len(cp.Comments) > 0 {
		nextCIDSeq := 0
		nextMIDSeq := 0
		allocCID := func() string {
			for {
				nextCIDSeq++
				cand := "{00000000-0000-0000-0000-" + xlsxFormatPad12(nextCIDSeq) + "}"
				u := strings.ToUpper(cand)
				if !usedCommentGUIDs[u] {
					usedCommentGUIDs[u] = true
					return cand
				}
			}
		}
		allocMID := func() string {
			for {
				nextMIDSeq++
				cand := "{20000000-0000-0000-0000-" + xlsxFormatPad12(nextMIDSeq) + "}"
				u := strings.ToUpper(cand)
				if !usedCommentGUIDs[u] {
					usedCommentGUIDs[u] = true
					return cand
				}
			}
		}
		guidMap := make(map[string]string)
		remapCommentGUID := func(old string) string {
			k := strings.ToUpper(strings.TrimSpace(old))
			if k == "" {
				return ""
			}
			if mapped, ok := guidMap[k]; ok {
				return mapped
			}
			nv := allocCID()
			guidMap[k] = nv
			return nv
		}
		for i := range cp.Comments {
			cm := &cp.Comments[i]
			if !(cm.Threaded || cm.ID != "" || cm.ParentID != "" || len(cm.Mentions) > 0) {
				continue
			}
			if strings.TrimSpace(cm.ID) != "" {
				cm.ID = remapCommentGUID(cm.ID)
			} else if cm.Threaded {
				cm.ID = allocCID()
			}
			if strings.TrimSpace(cm.ParentID) != "" {
				cm.ParentID = remapCommentGUID(cm.ParentID)
			}
			for mi := range cm.Mentions {
				if strings.TrimSpace(cm.Mentions[mi].MentionID) != "" || cm.Threaded {
					cm.Mentions[mi].MentionID = allocMID()
				}
			}
		}
	}
	tableRename := make(map[string]string, len(cp.Tables))
	for i := range cp.Tables {
		oldName := cp.Tables[i].Name
		oldDisp := cp.Tables[i].DisplayName
		newName := allocUnique(oldName, "Table", usedTables)
		cp.Tables[i].Name = newName
		cp.Tables[i].DisplayName = newName
		if oldName != "" {
			tableRename[strings.ToLower(oldName)] = newName
		}
		if oldDisp != "" {
			tableRename[strings.ToLower(oldDisp)] = newName
		}
	}
	pivotRename := make(map[string]string, len(cp.PivotTables))
	for i := range cp.PivotTables {
		oldName := cp.PivotTables[i].Name
		newName := allocUnique(oldName, "PivotTable", usedPivots)
		cp.PivotTables[i].Name = newName
		if oldName != "" {
			pivotRename[strings.ToLower(oldName)] = newName
		}
		maxCacheID++
		cp.PivotTables[i].CacheID = maxCacheID
		cp.PivotTables[i].origPartPath = ""
		cp.PivotTables[i].origCachePath = ""
		cp.PivotTables[i].origCacheRecPath = ""
		cp.PivotTables[i].origModified = true
		if cp.PivotTables[i].SourceTable != "" {
			if nt, ok := tableRename[strings.ToLower(cp.PivotTables[i].SourceTable)]; ok {
				cp.PivotTables[i].SourceTable = nt
			}
		}
	}
	for i := range cp.Slicers {
		cp.Slicers[i].Name = allocUnique(cp.Slicers[i].Name, "Slicer", usedSlicers)
		if cp.Slicers[i].CacheName != "" {
			cp.Slicers[i].CacheName = allocUnique(cp.Slicers[i].CacheName, "SlicerCache", usedSlicerCaches)
		}
		if cp.Slicers[i].TableName != "" {
			if nt, ok := tableRename[strings.ToLower(cp.Slicers[i].TableName)]; ok {
				cp.Slicers[i].TableName = nt
			}
		}
		for pi, pn := range cp.Slicers[i].PivotNames {
			if np, ok := pivotRename[strings.ToLower(pn)]; ok {
				cp.Slicers[i].PivotNames[pi] = np
			}
		}
	}
	for i := range cp.Timelines {
		cp.Timelines[i].Name = allocUnique(cp.Timelines[i].Name, "Timeline", usedTimelines)
		if cp.Timelines[i].CacheName != "" {
			cp.Timelines[i].CacheName = allocUnique(cp.Timelines[i].CacheName, "TimelineCache", usedTimelineCaches)
		}
		for pi, pn := range cp.Timelines[i].PivotNames {
			if np, ok := pivotRename[strings.ToLower(pn)]; ok {
				cp.Timelines[i].PivotNames[pi] = np
			}
		}
	}
	wb.Sheets = append(wb.Sheets, cp)
	wb.markFullDirty()
	return cp, nil
}

// MoveSheet 将工作表从fromIdx移动到toIdx并同步修正活动页签、局部定义名称与计算链索引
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
		if wb.DefinedNames[i].HasLocalSheetID {
			wb.DefinedNames[i].LocalSheetID = remapIdx(wb.DefinedNames[i].LocalSheetID)
		}
	}
	hasOrigSheetIDs := false
	for _, s := range wb.Sheets {
		if s != nil && s.origSheetID > 0 {
			hasOrigSheetIDs = true
			break
		}
	}
	if !hasOrigSheetIDs {
		for i := range wb.CalcChain {
			if wb.CalcChain[i].SheetID > 0 && wb.CalcChain[i].SheetID <= n {
				wb.CalcChain[i].SheetID = remapIdx(wb.CalcChain[i].SheetID-1) + 1
			}
		}
		for i := range wb.CustomViews {
			if wb.CustomViews[i].ActiveSheetID > 0 && wb.CustomViews[i].ActiveSheetID <= n {
				wb.CustomViews[i].ActiveSheetID = remapIdx(wb.CustomViews[i].ActiveSheetID-1) + 1
			}
		}
	}
	wb.markFullDirty()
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
	if wb.View != nil {
		wb.View.ActiveTab = idx
	}
}

// SetProtection 设置工作簿结构与窗口保护配置（提供明文Password时自动派生SHA-512保护哈希）
// 入参: prot 工作簿保护配置
// 返回: error 空工作簿或保护口令哈希派生错误
func (wb *Workbook) SetProtection(prot WorkbookProtection) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	if err != nil {
		return err
	}
	cp.Hash = ph
	wb.Protection = &cp
	return nil
}

// VerifyProtectionPassword 校验给定明文口令是否匹配工作簿结构保护哈希
// 入参: pw 待校验明文口令字节切片
// 返回: bool 口令是否匹配
func (wb *Workbook) VerifyProtectionPassword(pw []byte) bool {
	ok, err := wb.VerifyProtectionPasswordContext(context.Background(), pw)
	return err == nil && ok
}

// VerifyProtectionPasswordContext 携带上下文校验给定明文口令是否匹配工作簿结构保护哈希
// 入参: ctx 取消上下文，nil采用Background, pw 待校验明文口令字节切片
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (wb *Workbook) VerifyProtectionPasswordContext(ctx context.Context, pw []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if wb == nil || wb.Protection == nil {
		return false, nil
	}
	ok, err := wb.Protection.VerifyPasswordContext(ctx, pw)
	if err != nil || ok {
		return ok, err
	}
	return len(wb.Protection.Hash.Hash) == 0 && wb.Protection.Hash.LegacyXOR == 0 && len(wb.Protection.Password) > 0 && subtle.ConstantTimeCompare(wb.Protection.Password, pw) == 1, nil
}

// AddExternalLink 向工作簿追加外部工作簿链接并自动补全1基序号
// 入参: el 外部工作簿链接定义
// 返回: error 空工作簿错误
func (wb *Workbook) AddExternalLink(el WorkbookExternalLink) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	cp := WorkbookExternalLink{
		Index:        el.Index,
		Target:       el.Target,
		Sheets:       make([]WorkbookExternalLinkSheet, len(el.Sheets)),
		DefinedNames: append([]WorkbookExternalDefinedName(nil), el.DefinedNames...),
	}
	if cp.Index <= 0 {
		maxIdx := 0
		for _, ex := range wb.ExternalLinks {
			if ex.Index > maxIdx {
				maxIdx = ex.Index
			}
		}
		cp.Index = maxIdx + 1
	}
	for si, es := range el.Sheets {
		esCopy := WorkbookExternalLinkSheet{Name: es.Name, Cells: make(map[int]map[int]Cell, len(es.Cells))}
		for r, cols := range es.Cells {
			rc := make(map[int]Cell, len(cols))
			for c, cell := range cols {
				if cell.Type == CellNumber || cell.Type == CellDate {
					rawNum := strings.TrimSpace(cell.Raw)
					if rawNum != "" {
						if fv, perr := strconv.ParseFloat(rawNum, 64); perr != nil || math.IsNaN(fv) || math.IsInf(fv, 0) {
							return fmt.Errorf("%w: invalid external link numeric value %q", ErrInvalidArgument, cell.Raw)
						}
					}
				}
				rc[c] = xlsxCloneCell(cell)
			}
			esCopy.Cells[r] = rc
		}
		cp.Sheets[si] = esCopy
	}
	wb.ExternalLinks = append(wb.ExternalLinks, cp)
	wb.markFullDirty()
	return nil
}

// DeleteExternalLink 按零基索引删除工作簿中的外部工作簿链接
// 入参: index 外部链接零基索引
// 返回: error 空工作簿或索引越界错误
func (wb *Workbook) DeleteExternalLink(index int) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if index < 0 || index >= len(wb.ExternalLinks) {
		return fmt.Errorf("%w: external link index %d", ErrOutOfRange, index)
	}
	wb.ExternalLinks = append(wb.ExternalLinks[:index], wb.ExternalLinks[index+1:]...)
	wb.markFullDirty()
	return nil
}

// AddNamedStyle 向工作簿追加或按名称覆写命名单元格样式定义
// 入参: ns 命名单元格样式定义
// 返回: error 空工作簿或非法参数错误
func (wb *Workbook) AddNamedStyle(ns WorkbookNamedStyle) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if strings.TrimSpace(ns.Name) == "" {
		return fmt.Errorf("%w: named style name", ErrInvalidArgument)
	}
	cp := ns
	cp.Style = ns.Style.Clone()
	for i := range wb.NamedStyles {
		if strings.EqualFold(wb.NamedStyles[i].Name, cp.Name) {
			wb.NamedStyles[i] = cp
			return nil
		}
	}
	wb.NamedStyles = append(wb.NamedStyles, cp)
	return nil
}

// DeleteNamedStyle 按名称删除工作簿中的命名单元格样式（大小写不敏感）
// 入参: name 命名样式名称
// 返回: error 空工作簿、非法名称或未找到错误
func (wb *Workbook) DeleteNamedStyle(name string) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("%w: named style name", ErrInvalidArgument)
	}
	for i := range wb.NamedStyles {
		if strings.EqualFold(wb.NamedStyles[i].Name, name) {
			wb.NamedStyles = append(wb.NamedStyles[:i], wb.NamedStyles[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: named style %q", ErrNotFound, name)
}

// AddCustomTableStyle 向工作簿追加或按名称覆写自定义结构化表格/透视表样式定义
// 入参: ts 自定义表样式定义
// 返回: error 空工作簿或非法参数错误
func (wb *Workbook) AddCustomTableStyle(ts WorkbookTableStyle) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if strings.TrimSpace(ts.Name) == "" {
		return fmt.Errorf("%w: custom table style name", ErrInvalidArgument)
	}
	cp := WorkbookTableStyle{
		Name:     ts.Name,
		Pivot:    ts.Pivot,
		Table:    ts.Table,
		Elements: make(map[string]ConditionalFormatStyle, len(ts.Elements)),
	}
	if !cp.Pivot && !cp.Table {
		cp.Table = true
	}
	for k, v := range ts.Elements {
		vCopy := v
		if cloned := xlsxCloneConditionalFormatStyle(&vCopy); cloned != nil {
			cp.Elements[k] = *cloned
		}
	}
	for i := range wb.CustomTableStyles {
		if strings.EqualFold(wb.CustomTableStyles[i].Name, cp.Name) {
			wb.CustomTableStyles[i] = cp
			return nil
		}
	}
	wb.CustomTableStyles = append(wb.CustomTableStyles, cp)
	return nil
}

// DeleteCustomTableStyle 按名称删除工作簿中的自定义表样式（大小写不敏感）
// 入参: name 自定义表样式名称
// 返回: error 空工作簿、非法名称或未找到错误
func (wb *Workbook) DeleteCustomTableStyle(name string) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("%w: custom table style name", ErrInvalidArgument)
	}
	for i := range wb.CustomTableStyles {
		if strings.EqualFold(wb.CustomTableStyles[i].Name, name) {
			wb.CustomTableStyles = append(wb.CustomTableStyles[:i], wb.CustomTableStyles[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: custom table style %q", ErrNotFound, name)
}

// SetFileSharing 设置工作簿只读推荐与修改保护口令配置
// 入参: fs 工作簿文件共享配置
// 返回: error 空工作簿或保护口令哈希派生错误
func (wb *Workbook) SetFileSharing(fs WorkbookFileSharing) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	cp := fs
	cp.Password = bytes.Clone(fs.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(fs.Hash))
	if err != nil {
		return err
	}
	cp.Hash = ph
	wb.FileSharing = &cp
	return nil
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
	wb.markFullDirty()
}

// AddDefinedName 向工作簿追加命名常量或命名区域定义
// 入参: dn 命名常量或命名区域定义
func (wb *Workbook) AddDefinedName(dn DefinedName) {
	if wb == nil || strings.TrimSpace(dn.Name) == "" {
		return
	}
	wb.DefinedNames = append(wb.DefinedNames, dn)
	wb.markFullDirty()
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
	wb.markFullDirty()
	return nil
}

// FindDefinedName 按名称查找工作簿中的定义名称（大小写不敏感）
// 入参: name 定义名称
// 返回: *DefinedName 命中的定义名称指针, bool 是否命中
func (wb *Workbook) FindDefinedName(name string) (*DefinedName, bool) {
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

// RefreshPivotTables 根据源工作表或关联ListObject最新数据刷新全部透视表区域与缓存字段项
// 返回: error 空工作簿错误
func (wb *Workbook) RefreshPivotTables() error {
	return wb.RefreshPivotTablesContext(context.Background())
}

// RefreshPivotTablesContext 携带上下文根据源工作表或关联ListObject最新数据执行分级树聚合计算并同步刷新透视表区域、条件格式区域、透视图与切片器状态
// 入参: ctx 取消上下文，nil采用Background
// 返回: error 空工作簿或上下文取消错误
func (wb *Workbook) RefreshPivotTablesContext(ctx context.Context) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	for _, dstSheet := range wb.Sheets {
		if err := ctx.Err(); err != nil {
			return err
		}
		if dstSheet == nil || len(dstSheet.PivotTables) == 0 {
			continue
		}
		for pi := range dstSheet.PivotTables {
			if err := ctx.Err(); err != nil {
				return err
			}
			pt := &dstSheet.PivotTables[pi]
			if pt.IsOLAP || (pt.CacheSourceType != "" && !strings.EqualFold(pt.CacheSourceType, "worksheet")) {
				continue
			}
			srcSheet, srcRng, ok := xlsxResolvePivotSource(wb, pt)
			if srcSheet == nil {
				continue
			}
			if !ok {
				pt.origModified = true
				oldLoc := pt.Location
				if oldLoc.EndRow >= oldLoc.StartRow && oldLoc.EndCol >= oldLoc.StartCol {
					for r := oldLoc.StartRow; r <= oldLoc.EndRow; r++ {
						for c := oldLoc.StartCol; c <= oldLoc.EndCol; c++ {
							_ = dstSheet.ClearCell(r, c)
						}
					}
				}
				for fi := range pt.Fields {
					pt.Fields[fi].Items = nil
					pt.Fields[fi].ItemTypes = nil
				}
				pt.RowItems = nil
				pt.ColItems = nil
				startR := max(0, pt.Location.StartRow)
				startC := max(0, pt.Location.StartCol)
				pt.Location = CellRange{StartRow: startR, StartCol: startC, EndRow: startR, EndCol: startC}
				continue
			}
			pt.origModified = true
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
						if xlsxTimelineCacheMatchesID(tl.CacheName, pt.CacheID) {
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
					rawEnd := strings.TrimSpace(tl.SelectionEnd)
					if okS && okE && tEnd.Before(tStart) {
						tStart, tEnd = tEnd, tStart
						rawEnd = strings.TrimSpace(tl.SelectionStart)
					}
					if okE && tEnd.Hour() == 0 && tEnd.Minute() == 0 && tEnd.Second() == 0 && tEnd.Nanosecond() == 0 {
						if len(rawEnd) == 4 {
							tEnd = time.Date(tEnd.Year(), time.December, 31, 23, 59, 59, 999999999, tEnd.Location())
						} else if len(rawEnd) == 7 {
							nextM := tEnd.AddDate(0, 1, 0)
							tEnd = nextM.Add(-time.Nanosecond)
						} else {
							tEnd = time.Date(tEnd.Year(), tEnd.Month(), tEnd.Day(), 23, 59, 59, 999999999, tEnd.Location())
						}
					}
					if okS || okE {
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
				if (r-srcRng.StartRow)&255 == 0 {
					if err := ctx.Err(); err != nil {
						return err
					}
				}
				rec := &xlsxPivotRecord{
					texts:       make([]string, nBaseCols),
					nums:        make([]float64, nBaseCols),
					isNum:       make([]bool, nBaseCols),
					dates:       make([]time.Time, nBaseCols),
					isDate:      make([]bool, nBaseCols),
					sortKs:      make([]float64, nBaseCols),
					hasSK:       make([]bool, nBaseCols),
					sharedKeys:  make([]string, nBaseCols),
					sharedKinds: make([]string, nBaseCols),
				}
				for ci := 0; ci < nBaseCols; ci++ {
					cell := srcSheet.Cell(r, srcRng.StartCol+ci)
					txt := strings.TrimSpace(cell.Text)
					if txt == "" {
						txt = strings.TrimSpace(cell.Raw)
					}
					isEmpty := cell.Type == CellEmpty && strings.TrimSpace(cell.Text) == "" && strings.TrimSpace(cell.Raw) == ""
					sv, sk := xlsxPivotMakeSharedVal(cell.Text, cell.Raw, cell.Type, "", isEmpty, date1904)
					if txt == "" && !sv.empty {
						txt = sv.str
					}
					rec.texts[ci] = txt
					rec.sharedKeys[ci] = sk
					rec.sharedKinds[ci] = sv.kind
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
					for _, rec := range allRecs {
						sv, sk := xlsxPivotMakeSharedVal(rec.texts[ci], rec.texts[ci], CellString, "s", strings.TrimSpace(rec.texts[ci]) == "", date1904)
						rec.sharedKeys[ci] = sk
						rec.sharedKinds[ci] = sv.kind
					}
				}
			}
			allFieldCanon := make([]map[string]string, nBaseCols)
			allFieldOrder := make([][]string, nBaseCols)
			allFieldKinds := make([][]string, nBaseCols)
			allFieldKeyIdx := make([]map[string]int, nBaseCols)
			for ci := 0; ci < nBaseCols; ci++ {
				allFieldCanon[ci] = make(map[string]string)
				allFieldKeyIdx[ci] = make(map[string]int)
			}
			var rows []*xlsxPivotRecord
			for _, rec := range allRecs {
				skip := false
				for ci := 0; ci < nBaseCols; ci++ {
					sk := rec.sharedKeys[ci]
					txt := rec.texts[ci]
					if canon, exists := allFieldCanon[ci][sk]; !exists {
						allFieldCanon[ci][sk] = txt
						allFieldKeyIdx[ci][sk] = len(allFieldOrder[ci])
						allFieldOrder[ci] = append(allFieldOrder[ci], txt)
						allFieldKinds[ci] = append(allFieldKinds[ci], rec.sharedKinds[ci])
					} else {
						txt = canon
						rec.texts[ci] = canon
					}
					if want, hasPage := pt.PageFilterValues[ci]; hasPage && want != "" && !strings.EqualFold(txt, want) {
						skip = true
					}
					if wants := pt.PageFilterMultiValues[ci]; len(wants) > 0 {
						matchedMulti := false
						for _, wv := range wants {
							if strings.EqualFold(txt, wv) {
								matchedMulti = true
								break
							}
						}
						if !matchedMulti {
							skip = true
						}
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
				needTypes := pt.Fields[ci].Grouping != nil
				if !needTypes && len(allFieldOrder[ci]) > 1 {
					seenLow := make(map[string]bool, len(allFieldOrder[ci]))
					for _, it := range allFieldOrder[ci] {
						low := strings.ToLower(strings.TrimSpace(it))
						if seenLow[low] {
							needTypes = true
							break
						}
						seenLow[low] = true
					}
				}
				if needTypes {
					pt.Fields[ci].ItemTypes = allFieldKinds[ci]
				} else {
					pt.Fields[ci].ItemTypes = nil
				}
			}
			dataFields := pt.DataFields
			if len(dataFields) == 0 {
				dataFields = []PivotDataField{{Name: "Count", FieldIndex: 0, Subtotal: "count"}}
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
			type calcItemSpec struct {
				fieldIdx int
				name     string
				formula  string
			}
			var calcSpecs []calcItemSpec
			calcSpecIdx := make(map[string]int)
			for ciIdx, calcIt := range pt.CalculatedItems {
				fldIdx := calcIt.FieldIndex
				if fldIdx < 0 && calcIt.Field != "" {
					fldIdx = findFieldByName(calcIt.Field)
				}
				itemName, rhs := xlsxSplitCalcItemFormula(calcIt.Name, calcIt.Formula)
				if itemName == "" {
					itemName = "CalcItem" + strconv.Itoa(ciIdx+1)
				}
				if fldIdx < 0 || fldIdx >= nBaseCols || rhs == "" {
					continue
				}
				wantLow := strings.ToLower(strings.TrimSpace(itemName))
				dedupKey := strconv.Itoa(fldIdx) + ":" + wantLow
				if prevIdx, dup := calcSpecIdx[dedupKey]; dup {
					calcSpecs[prevIdx].formula = rhs
				} else {
					calcSpecIdx[dedupKey] = len(calcSpecs)
					calcSpecs = append(calcSpecs, calcItemSpec{fieldIdx: fldIdx, name: itemName, formula: rhs})
				}
				_, csk := xlsxPivotItemSharedVal(itemName, "", nil, date1904)
				if _, existsKey := allFieldKeyIdx[fldIdx][csk]; !existsKey {
					existsItem := false
					for _, it := range pt.Fields[fldIdx].Items {
						if strings.ToLower(strings.TrimSpace(it)) == wantLow {
							existsItem = true
							break
						}
					}
					if !existsItem {
						allFieldKeyIdx[fldIdx][csk] = len(pt.Fields[fldIdx].Items)
						pt.Fields[fldIdx].Items = append(pt.Fields[fldIdx].Items, itemName)
						if pt.Fields[fldIdx].ItemTypes != nil {
							pt.Fields[fldIdx].ItemTypes = append(pt.Fields[fldIdx].ItemTypes, "s")
						}
					}
				}
			}
			attachCalcItemsToAxis := func(root *xlsxPivotAxisNode, axisFields []int) {
				if root == nil || len(root.children) == 0 || len(calcSpecs) == 0 {
					return
				}
				var attachAtDepth func(parent *xlsxPivotAxisNode, curDepth, targetDepth int, spec calcItemSpec)
				attachAtDepth = func(parent *xlsxPivotAxisNode, curDepth, targetDepth int, spec calcItemSpec) {
					if curDepth == targetDepth {
						if len(parent.children) == 0 {
							return
						}
						wantLow := strings.ToLower(strings.TrimSpace(spec.name))
						for _, ch := range parent.children {
							if strings.ToLower(strings.TrimSpace(ch.label)) == wantLow {
								return
							}
						}
						parent.children = append(parent.children, &xlsxPivotAxisNode{
							fieldIdx:    spec.fieldIdx,
							depth:       targetDepth,
							label:       spec.name,
							parent:      parent,
							sibIdx:      len(parent.children),
							isCalc:      true,
							calcFormula: spec.formula,
						})
						return
					}
					for _, ch := range parent.children {
						if ch.isCalc {
							continue
						}
						attachAtDepth(ch, curDepth+1, targetDepth, spec)
					}
				}
				for _, spec := range calcSpecs {
					targetDepth := -1
					for pos, af := range axisFields {
						if af == spec.fieldIdx {
							targetDepth = pos
							break
						}
					}
					if targetDepth >= 0 {
						attachAtDepth(root, 0, targetDepth, spec)
					}
				}
			}
			var rowLines []xlsxPivotRowLine
			var colLeaves []xlsxPivotColLeaf
			var activeRows []*xlsxPivotRecord
			var rowRoot *xlsxPivotAxisNode
			var colRoot *xlsxPivotAxisNode
			workRows := rows
			if len(rowFields) > 0 {
				workRows = xlsxPivotFilterCaptionRecords(workRows, rowFields, pt)
			}
			if len(colFields) > 0 {
				workRows = xlsxPivotFilterCaptionRecords(workRows, colFields, pt)
			}
			if len(rowFields) > 0 && len(colFields) > 0 {
				curRecs := workRows
				for pass := 0; pass < 3; pass++ {
					colRoot = &xlsxPivotAxisNode{fieldIdx: -1, depth: -1, records: curRecs}
					colRoot.children = xlsxPivotBuildAxisTree(colRoot, curRecs, colFields, 0, pt, dataFields, headers, nBaseCols)
					var colKept []*xlsxPivotRecord
					for _, ch := range colRoot.children {
						colKept = append(colKept, ch.records...)
					}
					rowRoot = &xlsxPivotAxisNode{fieldIdx: -1, depth: -1, records: colKept}
					rowRoot.children = xlsxPivotBuildAxisTree(rowRoot, colKept, rowFields, 0, pt, dataFields, headers, nBaseCols)
					var rowKept []*xlsxPivotRecord
					for _, ch := range rowRoot.children {
						rowKept = append(rowKept, ch.records...)
					}
					if len(rowKept) == len(colKept) && len(colKept) == len(curRecs) {
						curRecs = rowKept
						break
					}
					curRecs = rowKept
					if pass == 2 {
						colRoot = &xlsxPivotAxisNode{fieldIdx: -1, depth: -1, records: curRecs}
						colRoot.children = xlsxPivotBuildAxisTree(colRoot, curRecs, colFields, 0, pt, dataFields, headers, nBaseCols)
						colKept = nil
						for _, ch := range colRoot.children {
							colKept = append(colKept, ch.records...)
						}
						curRecs = colKept
					}
				}
				activeRows = curRecs
				attachCalcItemsToAxis(rowRoot, rowFields)
				xlsxPivotExpandRowTree(rowRoot.children, 0, len(rowFields), layoutMode, pt, nil, &rowLines)
				attachCalcItemsToAxis(colRoot, colFields)
				xlsxPivotExpandColTree(colRoot.children, 0, len(colFields), pt, nil, &colLeaves)
			} else if len(rowFields) > 0 {
				rowRoot = &xlsxPivotAxisNode{fieldIdx: -1, depth: -1, records: workRows}
				rowRoot.children = xlsxPivotBuildAxisTree(rowRoot, workRows, rowFields, 0, pt, dataFields, headers, nBaseCols)
				for _, ch := range rowRoot.children {
					activeRows = append(activeRows, ch.records...)
				}
				attachCalcItemsToAxis(rowRoot, rowFields)
				xlsxPivotExpandRowTree(rowRoot.children, 0, len(rowFields), layoutMode, pt, nil, &rowLines)
				colLeaves = []xlsxPivotColLeaf{{records: activeRows}}
			} else if len(colFields) > 0 {
				colRoot = &xlsxPivotAxisNode{fieldIdx: -1, depth: -1, records: workRows}
				colRoot.children = xlsxPivotBuildAxisTree(colRoot, workRows, colFields, 0, pt, dataFields, headers, nBaseCols)
				for _, ch := range colRoot.children {
					activeRows = append(activeRows, ch.records...)
				}
				rowLines = []xlsxPivotRowLine{{records: activeRows}}
				attachCalcItemsToAxis(colRoot, colFields)
				xlsxPivotExpandColTree(colRoot.children, 0, len(colFields), pt, nil, &colLeaves)
			} else {
				activeRows = workRows
				rowLines = []xlsxPivotRowLine{{records: workRows}}
				colLeaves = []xlsxPivotColLeaf{{records: workRows}}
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
					if rowLines[ri].isCalcItem || colLeaves[ci].isCalcItem || len(rowLines[ri].records) == 0 {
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
				if rowLines[ri].isCalcItem || len(rowLines[ri].records) == 0 {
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
				if colLeaves[ci].isCalcItem {
					continue
				}
				for di, df := range dataFields {
					if v, okAgg := xlsxPivotEvalDataField(colLeaves[ci].records, df, headers, pt.CalculatedFields, nBaseCols); okAgg {
						colTotals[ci][di] = v
						colTotalOK[ci][di] = true
					}
				}
			}
			type calcMemoKey struct {
				r  *xlsxPivotAxisNode
				c  *xlsxPivotAxisNode
				di int
			}
			type calcMemoVal struct {
				v  float64
				ok bool
			}
			calcMemo := make(map[calcMemoKey]calcMemoVal)
			calcVisiting := make(map[calcMemoKey]bool)
			var evalNodePair func(rNode, cNode *xlsxPivotAxisNode, di int) (float64, bool)
			evalNodePair = func(rNode, cNode *xlsxPivotAxisNode, di int) (float64, bool) {
				mk := calcMemoKey{r: rNode, c: cNode, di: di}
				if hit, ok := calcMemo[mk]; ok {
					return hit.v, hit.ok
				}
				if calcVisiting[mk] {
					return 0, false
				}
				var resVal float64
				var resOK bool
				if rNode != nil && rNode.isCalc {
					if rNode.parent != nil {
						calcVisiting[mk] = true
						hasRef := false
						hasNonEmptyRef := false
						cycleErr := false
						resVal, resOK = xlsxEvalPivotCalcFormulaWithLookup(rNode.calcFormula, func(name string) (float64, bool, bool) {
							hasRef = true
							for _, sib := range rNode.parent.children {
								if sib == rNode {
									continue
								}
								if strings.ToLower(strings.TrimSpace(sib.label)) == name {
									sibKey := calcMemoKey{r: sib, c: cNode, di: di}
									if calcVisiting[sibKey] {
										cycleErr = true
										return 0, false, true
									}
									if sv, okS := evalNodePair(sib, cNode, di); okS {
										hasNonEmptyRef = true
										return sv, true, false
									}
									return 0, false, false
								}
							}
							return 0, false, false
						})
						delete(calcVisiting, mk)
						if cycleErr {
							return 0, false
						}
						if resOK && hasRef && !hasNonEmptyRef && resVal == 0 {
							resOK = false
						}
					}
				} else if cNode != nil && cNode.isCalc {
					if cNode.parent != nil {
						calcVisiting[mk] = true
						hasRef := false
						hasNonEmptyRef := false
						cycleErr := false
						resVal, resOK = xlsxEvalPivotCalcFormulaWithLookup(cNode.calcFormula, func(name string) (float64, bool, bool) {
							hasRef = true
							for _, sib := range cNode.parent.children {
								if sib == cNode {
									continue
								}
								if strings.ToLower(strings.TrimSpace(sib.label)) == name {
									sibKey := calcMemoKey{r: rNode, c: sib, di: di}
									if calcVisiting[sibKey] {
										cycleErr = true
										return 0, false, true
									}
									if sv, okS := evalNodePair(rNode, sib, di); okS {
										hasNonEmptyRef = true
										return sv, true, false
									}
									return 0, false, false
								}
							}
							return 0, false, false
						})
						delete(calcVisiting, mk)
						if cycleErr {
							return 0, false
						}
						if resOK && hasRef && !hasNonEmptyRef && resVal == 0 {
							resOK = false
						}
					}
				} else {
					var recs []*xlsxPivotRecord
					if rNode == nil && cNode == nil {
						recs = activeRows
					} else if rNode == nil {
						recs = cNode.records
					} else if cNode == nil {
						recs = rNode.records
						if len(colFields) > 0 {
							recs = xlsxPivotIntersectRecords(recs, activeRows)
						}
					} else {
						recs = xlsxPivotIntersectRecords(rNode.records, cNode.records)
					}
					if len(recs) > 0 {
						resVal, resOK = xlsxPivotEvalDataField(recs, dataFields[di], headers, pt.CalculatedFields, nBaseCols)
					}
				}
				calcMemo[mk] = calcMemoVal{v: resVal, ok: resOK}
				return resVal, resOK
			}
			if len(calcSpecs) > 0 {
				for ri := 0; ri < nRowLines; ri++ {
					if !rowLines[ri].isCalcItem || rowLines[ri].node == nil {
						continue
					}
					for ci := 0; ci < nColLeaves; ci++ {
						var cNode *xlsxPivotAxisNode
						if len(colFields) > 0 {
							cNode = colLeaves[ci].node
						}
						for di := 0; di < nDF; di++ {
							if v, okC := evalNodePair(rowLines[ri].node, cNode, di); okC {
								rawGrid[ri][ci][di] = v
								okGrid[ri][ci][di] = true
							}
						}
					}
					for di := 0; di < nDF; di++ {
						if v, okC := evalNodePair(rowLines[ri].node, nil, di); okC {
							rowTotals[ri][di] = v
							rowTotalOK[ri][di] = true
						}
					}
				}
				for ci := 0; ci < nColLeaves; ci++ {
					if !colLeaves[ci].isCalcItem || colLeaves[ci].node == nil {
						continue
					}
					for ri := 0; ri < nRowLines; ri++ {
						if rowLines[ri].isCalcItem || len(rowLines[ri].records) == 0 {
							continue
						}
						var rNode *xlsxPivotAxisNode
						if len(rowFields) > 0 {
							rNode = rowLines[ri].node
						}
						for di := 0; di < nDF; di++ {
							if v, okC := evalNodePair(rNode, colLeaves[ci].node, di); okC {
								rawGrid[ri][ci][di] = v
								okGrid[ri][ci][di] = true
							}
						}
					}
					for di := 0; di < nDF; di++ {
						if v, okC := evalNodePair(nil, colLeaves[ci].node, di); okC {
							colTotals[ci][di] = v
							colTotalOK[ci][di] = true
						}
					}
				}
			}
			grandVals := make([]float64, nDF)
			grandOK := make([]bool, nDF)
			for di, df := range dataFields {
				grandVals[di], grandOK[di] = xlsxPivotEvalDataField(activeRows, df, headers, pt.CalculatedFields, nBaseCols)
			}
			leafRowIndices := make([]int, 0, nRowLines)
			hasRowCalc := false
			for ri, rl := range rowLines {
				if !rl.isSubtotal && (len(rl.records) > 0 || rl.isCalcItem) {
					leafRowIndices = append(leafRowIndices, ri)
					if rl.isCalcItem {
						hasRowCalc = true
					}
				}
			}
			leafColIndices := make([]int, 0, nColLeaves)
			hasColCalc := false
			for ci, cl := range colLeaves {
				if !cl.isSubtotal {
					leafColIndices = append(leafColIndices, ci)
					if cl.isCalcItem {
						hasColCalc = true
					}
				}
			}
			if hasRowCalc || hasColCalc {
				isPivotDesc := func(leaf, anc *xlsxPivotAxisNode) bool {
					for cur := leaf; cur != nil; cur = cur.parent {
						if cur == anc {
							return true
						}
					}
					return false
				}
				if hasRowCalc {
					for ri := 0; ri < nRowLines; ri++ {
						if !rowLines[ri].isSubtotal || rowLines[ri].node == nil {
							continue
						}
						for ci := 0; ci < nColLeaves; ci++ {
							if colLeaves[ci].isSubtotal {
								continue
							}
							var baseCnt int
							if !colLeaves[ci].isCalcItem {
								if len(colFields) == 0 {
									baseCnt = len(rowLines[ri].records)
								} else {
									baseCnt = len(xlsxPivotIntersectRecords(rowLines[ri].records, colLeaves[ci].records))
								}
							}
							for di, df := range dataFields {
								var extras []float64
								for _, lri := range leafRowIndices {
									if rowLines[lri].isCalcItem && isPivotDesc(rowLines[lri].node, rowLines[ri].node) && okGrid[lri][ci][di] {
										extras = append(extras, rawGrid[lri][ci][di])
									}
								}
								if len(extras) > 0 {
									rawGrid[ri][ci][di], okGrid[ri][ci][di] = xlsxPivotMergeCalcTotal(df.Subtotal, rawGrid[ri][ci][di], okGrid[ri][ci][di], baseCnt, extras)
								}
							}
						}
					}
				}
				if hasColCalc {
					for ci := 0; ci < nColLeaves; ci++ {
						if !colLeaves[ci].isSubtotal || colLeaves[ci].node == nil {
							continue
						}
						for ri := 0; ri < nRowLines; ri++ {
							var baseCnt int
							if !rowLines[ri].isCalcItem {
								if len(rowFields) == 0 {
									baseCnt = len(colLeaves[ci].records)
								} else {
									baseCnt = len(xlsxPivotIntersectRecords(rowLines[ri].records, colLeaves[ci].records))
								}
							}
							for di, df := range dataFields {
								var extras []float64
								for _, lci := range leafColIndices {
									if colLeaves[lci].isCalcItem && isPivotDesc(colLeaves[lci].node, colLeaves[ci].node) && okGrid[ri][lci][di] {
										extras = append(extras, rawGrid[ri][lci][di])
									}
								}
								if len(extras) > 0 {
									rawGrid[ri][ci][di], okGrid[ri][ci][di] = xlsxPivotMergeCalcTotal(df.Subtotal, rawGrid[ri][ci][di], okGrid[ri][ci][di], baseCnt, extras)
								}
							}
						}
					}
				}
				for ri := 0; ri < nRowLines; ri++ {
					recs := rowLines[ri].records
					if !rowLines[ri].isCalcItem && len(colFields) > 0 {
						recs = xlsxPivotIntersectRecords(recs, activeRows)
					}
					for di, df := range dataFields {
						var extras []float64
						if hasColCalc {
							for _, lci := range leafColIndices {
								if colLeaves[lci].isCalcItem && okGrid[ri][lci][di] {
									extras = append(extras, rawGrid[ri][lci][di])
								}
							}
						}
						if hasRowCalc && rowLines[ri].isSubtotal && rowLines[ri].node != nil {
							for _, lri := range leafRowIndices {
								if !rowLines[lri].isCalcItem || !isPivotDesc(rowLines[lri].node, rowLines[ri].node) {
									continue
								}
								for _, lci := range leafColIndices {
									if !colLeaves[lci].isCalcItem && okGrid[lri][lci][di] {
										extras = append(extras, rawGrid[lri][lci][di])
									}
								}
							}
						}
						if len(extras) > 0 {
							rowTotals[ri][di], rowTotalOK[ri][di] = xlsxPivotMergeCalcTotal(df.Subtotal, rowTotals[ri][di], rowTotalOK[ri][di], len(recs), extras)
						}
					}
				}
				for ci := 0; ci < nColLeaves; ci++ {
					baseCnt := len(colLeaves[ci].records)
					for di, df := range dataFields {
						var extras []float64
						if hasRowCalc {
							for _, lri := range leafRowIndices {
								if rowLines[lri].isCalcItem && okGrid[lri][ci][di] {
									extras = append(extras, rawGrid[lri][ci][di])
								}
							}
						}
						if hasColCalc && colLeaves[ci].isSubtotal && colLeaves[ci].node != nil {
							for _, lci := range leafColIndices {
								if !colLeaves[lci].isCalcItem || !isPivotDesc(colLeaves[lci].node, colLeaves[ci].node) {
									continue
								}
								for _, lri := range leafRowIndices {
									if !rowLines[lri].isCalcItem && okGrid[lri][lci][di] {
										extras = append(extras, rawGrid[lri][lci][di])
									}
								}
							}
						}
						if len(extras) > 0 {
							colTotals[ci][di], colTotalOK[ci][di] = xlsxPivotMergeCalcTotal(df.Subtotal, colTotals[ci][di], colTotalOK[ci][di], baseCnt, extras)
						}
					}
				}
				for di, df := range dataFields {
					var extras []float64
					for _, lri := range leafRowIndices {
						for _, lci := range leafColIndices {
							if (rowLines[lri].isCalcItem || colLeaves[lci].isCalcItem) && okGrid[lri][lci][di] {
								extras = append(extras, rawGrid[lri][lci][di])
							}
						}
					}
					if len(extras) > 0 {
						grandVals[di], grandOK[di] = xlsxPivotMergeCalcTotal(df.Subtotal, grandVals[di], grandOK[di], len(activeRows), extras)
					}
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
					var sibs []int
					if ci >= 0 && ci < len(colLeaves) && colLeaves[ci].node != nil {
						curParent := colLeaves[ci].node.parent
						for _, idx := range leafColIndices {
							if colLeaves[idx].node != nil && colLeaves[idx].node.parent == curParent {
								sibs = append(sibs, idx)
							}
						}
					} else {
						sibs = leafColIndices
					}
					curPos := -1
					for k, idx := range sibs {
						if idx == ci {
							curPos = k
							break
						}
					}
					if curPos < 0 {
						return 0, false
					}
					targetPos := -1
					if df.BaseItem == -1 || df.BaseItem == 1048832 || df.BaseItem == 1048828 {
						targetPos = curPos - 1
					} else if df.BaseItem == -2 || df.BaseItem == 1048833 || df.BaseItem == 1048829 {
						targetPos = curPos + 1
					} else if df.BaseItem >= 0 {
						if df.BaseField >= 0 && df.BaseField < len(pt.Fields) && df.BaseItem < len(pt.Fields[df.BaseField].Items) {
							wantLbl := pt.Fields[df.BaseField].Items[df.BaseItem]
							for k, idx := range sibs {
								if colLeaves[idx].node != nil && strings.EqualFold(colLeaves[idx].node.label, wantLbl) {
									targetPos = k
									break
								}
							}
						}
						if targetPos < 0 && df.BaseItem < len(sibs) {
							targetPos = df.BaseItem
						}
					} else {
						targetPos = 0
					}
					if targetPos < 0 || targetPos >= len(sibs) {
						return 0, false
					}
					tci := sibs[targetPos]
					return rawGrid[ri][tci][di], okGrid[ri][tci][di]
				}
				var sibs []int
				if ri >= 0 && ri < len(rowLines) && rowLines[ri].node != nil {
					curParent := rowLines[ri].node.parent
					for _, idx := range leafRowIndices {
						if rowLines[idx].node != nil && rowLines[idx].node.parent == curParent {
							sibs = append(sibs, idx)
						}
					}
				} else {
					sibs = leafRowIndices
				}
				curPos := -1
				for k, idx := range sibs {
					if idx == ri {
						curPos = k
						break
					}
				}
				if curPos < 0 {
					return 0, false
				}
				targetPos := -1
				if df.BaseItem == -1 || df.BaseItem == 1048832 || df.BaseItem == 1048828 {
					targetPos = curPos - 1
				} else if df.BaseItem == -2 || df.BaseItem == 1048833 || df.BaseItem == 1048829 {
					targetPos = curPos + 1
				} else if df.BaseItem >= 0 {
					if df.BaseField >= 0 && df.BaseField < len(pt.Fields) && df.BaseItem < len(pt.Fields[df.BaseField].Items) {
						wantLbl := pt.Fields[df.BaseField].Items[df.BaseItem]
						for k, idx := range sibs {
							if rowLines[idx].node != nil && strings.EqualFold(rowLines[idx].node.label, wantLbl) {
								targetPos = k
								break
							}
						}
					}
					if targetPos < 0 && df.BaseItem < len(sibs) {
						targetPos = df.BaseItem
					}
				} else {
					targetPos = 0
				}
				if targetPos < 0 || targetPos >= len(sibs) {
					return 0, false
				}
				tri := sibs[targetPos]
				return rawGrid[tri][ci][di], okGrid[tri][ci][di]
			}
			applyShowAs := func(ri, ci, di int, df PivotDataField) (float64, string, bool) {
				if !okGrid[ri][ci][di] {
					return 0, "", false
				}
				raw := rawGrid[ri][ci][di]
				mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
				switch mode {
				case "", "normal":
					return raw, "", true
				case "percentoftotal":
					if !grandOK[di] || grandVals[di] == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / grandVals[di], "", true
				case "percentofrow":
					if !rowTotalOK[ri][di] || rowTotals[ri][di] == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / rowTotals[ri][di], "", true
				case "percentofcol":
					if !colTotalOK[ci][di] || colTotals[ci][di] == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / colTotals[ci][di], "", true
				case "percentofparentrowtotal", "percentofparentrow":
					var denom float64
					var okDen bool
					var cNode *xlsxPivotAxisNode
					if len(colFields) > 0 && ci >= 0 && ci < len(colLeaves) {
						cNode = colLeaves[ci].node
					}
					if ri >= 0 && ri < len(rowLines) && rowLines[ri].node != nil && rowLines[ri].node.parent != nil && rowLines[ri].node.parent != rowRoot {
						denom, okDen = evalNodePair(rowLines[ri].node.parent, cNode, di)
					} else if ci >= 0 && ci < len(colTotals) {
						denom, okDen = colTotals[ci][di], colTotalOK[ci][di]
					}
					if !okDen || denom == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / denom, "", true
				case "percentofparentcoltotal", "percentofparentcol":
					var denom float64
					var okDen bool
					var rNode *xlsxPivotAxisNode
					if len(rowFields) > 0 && ri >= 0 && ri < len(rowLines) {
						rNode = rowLines[ri].node
					}
					if ci >= 0 && ci < len(colLeaves) && colLeaves[ci].node != nil && colLeaves[ci].node.parent != nil && colLeaves[ci].node.parent != colRoot {
						denom, okDen = evalNodePair(rNode, colLeaves[ci].node.parent, di)
					} else if ri >= 0 && ri < len(rowTotals) {
						denom, okDen = rowTotals[ri][di], rowTotalOK[ri][di]
					}
					if !okDen || denom == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / denom, "", true
				case "percentofparenttotal", "percentofparent":
					var denom float64
					var okDen bool
					var rNode, cNode *xlsxPivotAxisNode
					if len(rowFields) > 0 && ri >= 0 && ri < len(rowLines) {
						rNode = rowLines[ri].node
					}
					if len(colFields) > 0 && ci >= 0 && ci < len(colLeaves) {
						cNode = colLeaves[ci].node
					}
					foundBase := false
					if df.BaseField >= 0 {
						if rNode != nil {
							for anc := rNode; anc != nil && anc != rowRoot; anc = anc.parent {
								if anc.fieldIdx == df.BaseField {
									denom, okDen = evalNodePair(anc, cNode, di)
									foundBase = true
									break
								}
							}
						}
						if !foundBase && cNode != nil {
							for anc := cNode; anc != nil && anc != colRoot; anc = anc.parent {
								if anc.fieldIdx == df.BaseField {
									denom, okDen = evalNodePair(rNode, anc, di)
									foundBase = true
									break
								}
							}
						}
					}
					if !foundBase {
						if rNode != nil && rNode.parent != nil && rNode.parent != rowRoot {
							denom, okDen = evalNodePair(rNode.parent, cNode, di)
						} else if cNode != nil && cNode.parent != nil && cNode.parent != colRoot {
							denom, okDen = evalNodePair(rNode, cNode.parent, di)
						} else {
							denom, okDen = grandVals[di], grandOK[di]
						}
					}
					if !okDen || denom == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / denom, "", true
				case "difference":
					bv, okB := resolveSiblingBaseVal(ri, ci, di, df)
					if !okB {
						return 0, "", false
					}
					return raw - bv, "", true
				case "percentdiff":
					bv, okB := resolveSiblingBaseVal(ri, ci, di, df)
					if !okB {
						return 0, "", false
					}
					if bv == 0 {
						return 0, xlsxErrDiv0, true
					}
					return (raw - bv) / bv, "", true
				case "percent":
					bv, okB := resolveSiblingBaseVal(ri, ci, di, df)
					if !okB {
						return 0, "", false
					}
					if bv == 0 {
						return 0, xlsxErrDiv0, true
					}
					return raw / bv, "", true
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
						return acc, "", true
					}
					if total == 0 {
						return 0, xlsxErrDiv0, true
					}
					return acc / total, "", true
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
					return float64(rank), "", true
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
					return float64(rank), "", true
				case "index":
					if !grandOK[di] || !rowTotalOK[ri][di] || !colTotalOK[ci][di] {
						return 0, xlsxErrDiv0, true
					}
					denom := rowTotals[ri][di] * colTotals[ci][di]
					if denom == 0 {
						return 0, xlsxErrDiv0, true
					}
					return (raw * grandVals[di]) / denom, "", true
				default:
					return raw, "", true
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
			if len(pt.PageFields) > 0 {
				pageTop := startR - len(pt.PageFields) - 1
				if pageTop < 0 {
					pageTop = startR
					startR = startR + len(pt.PageFields) + 1
				}
				for idxPF, pfIdx := range pt.PageFields {
					pr := pageTop + idxPF
					fName := "Field" + strconv.Itoa(pfIdx+1)
					if pfIdx >= 0 && pfIdx < len(pt.Fields) && pt.Fields[pfIdx].Name != "" {
						fName = pt.Fields[pfIdx].Name
					}
					disp := "(All)"
					if multi := pt.PageFilterMultiValues[pfIdx]; len(multi) > 1 {
						disp = "(Multiple Items)"
					} else if len(multi) == 1 {
						disp = multi[0]
					} else if single, okS := pt.PageFilterValues[pfIdx]; okS && single != "" {
						disp = single
					}
					dstSheet.SetCellValue(pr, startC, fName)
					dstSheet.SetCellValue(pr, startC+1, disp)
				}
			}
			dataOnRows := pt.DataOnRows
			if !dataOnRows {
				for _, rf := range pt.RowFields {
					if rf == -2 {
						dataOnRows = true
						break
					}
				}
			}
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
			if dataOnRows {
				if layoutMode != "compact" || !hasRowAxis {
					rowLabelCols++
				} else if nDF > 1 {
					rowLabelCols++
				}
			}
			colHeaderRows := 1
			if hasColAxis && len(colFields) > 1 {
				colHeaderRows = len(colFields)
				if !dataOnRows && nDF > 1 {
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
					if dataOnRows && rowLabelCols > 1 {
						dstSheet.SetCellValue(hdrBottomR, startC+rowLabelCols-1, "Values")
					}
				} else {
					for li, rf := range rowFields {
						dstSheet.SetCellValue(hdrBottomR, startC+li, pt.Fields[rf].Name)
					}
					if dataOnRows {
						dstSheet.SetCellValue(hdrBottomR, startC+rowLabelCols-1, "Values")
					}
				}
			} else if dataOnRows {
				dstSheet.SetCellValue(hdrBottomR, startC, "Values")
			}
			dfLabel := func(df PivotDataField) string {
				if df.Name != "" {
					return df.Name
				}
				fname := ""
				if df.FieldIndex >= 0 && df.FieldIndex < len(pt.Fields) {
					fname = pt.Fields[df.FieldIndex].Name
				}
				sub := df.Subtotal
				if sub == "" {
					sub = "Sum"
				}
				return sub + " of " + fname
			}
			itemIdxByField := make([]map[string]int, nBaseCols)
			for fi := 0; fi < nBaseCols; fi++ {
				m := make(map[string]int, len(pt.Fields[fi].Items))
				for ii, it := range pt.Fields[fi].Items {
					low := strings.ToLower(strings.TrimSpace(it))
					if _, exists := m[low]; !exists {
						m[low] = ii
					}
				}
				itemIdxByField[fi] = m
			}
			rowAxisOut := make([]int, 0, len(pt.RowFields)+1)
			colAxisOut := make([]int, 0, len(pt.ColFields)+1)
			hasValuesInAxes := false
			for _, fi := range pt.RowFields {
				if fi == -2 {
					hasValuesInAxes = true
					rowAxisOut = append(rowAxisOut, fi)
				} else if fi >= 0 && fi < nBaseCols {
					rowAxisOut = append(rowAxisOut, fi)
				}
			}
			for _, fi := range pt.ColFields {
				if fi == -2 {
					hasValuesInAxes = true
					colAxisOut = append(colAxisOut, fi)
				} else if fi >= 0 && fi < nBaseCols {
					colAxisOut = append(colAxisOut, fi)
				}
			}
			if len(pt.DataFields) >= 2 && !hasValuesInAxes {
				if dataOnRows {
					rowAxisOut = append(rowAxisOut, -2)
				} else {
					colAxisOut = append(colAxisOut, -2)
				}
			}
			buildAxisItemIDs := func(nd *xlsxPivotAxisNode, axisOut []int, dataIdx int, isSubtotal, isGrand bool) []int {
				if len(axisOut) == 0 {
					return nil
				}
				hasValuesSlot := false
				for _, af := range axisOut {
					if af == -2 {
						hasValuesSlot = true
						break
					}
				}
				if isGrand {
					if hasValuesSlot && nDF >= 2 {
						return []int{dataIdx}
					}
					return []int{0}
				}
				nodeIdxByField := make(map[int]int)
				targetField := -1
				if nd != nil {
					targetField = nd.fieldIdx
					for cur := nd; cur != nil && cur.fieldIdx >= 0 && cur.parent != nil; cur = cur.parent {
						xIdx := 0
						if cur.fieldIdx >= 0 && cur.fieldIdx < len(itemIdxByField) {
							if mapped, ok := itemIdxByField[cur.fieldIdx][strings.ToLower(strings.TrimSpace(cur.label))]; ok {
								xIdx = mapped
							}
						}
						nodeIdxByField[cur.fieldIdx] = xIdx
					}
				}
				if isSubtotal {
					ids := make([]int, 0, len(axisOut))
					for _, af := range axisOut {
						if af == -2 {
							ids = append(ids, dataIdx)
							continue
						}
						ids = append(ids, nodeIdxByField[af])
						if af == targetField {
							break
						}
					}
					return ids
				}
				ids := make([]int, 0, len(axisOut))
				for _, af := range axisOut {
					if af == -2 {
						ids = append(ids, dataIdx)
						continue
					}
					if xIdx, ok := nodeIdxByField[af]; ok {
						ids = append(ids, xIdx)
					} else if af >= 0 && af < len(pt.Fields) {
						ids = append(ids, len(pt.Fields[af].Items))
					} else {
						ids = append(ids, 0)
					}
				}
				return ids
			}
			var outRowItems []PivotAxisItemMeta
			var outColItems []PivotAxisItemMeta
			colCursor := startC + rowLabelCols
			if dataOnRows {
				for _, cl := range colLeaves {
					if colHeaderRows == 1 {
						lbl := "Total"
						if hasColAxis && len(cl.labels) > 0 && cl.labels[0] != "" {
							lbl = cl.labels[0]
						}
						dstSheet.SetCellValue(startR, colCursor, lbl)
					} else {
						for d := 0; d < len(colFields); d++ {
							if d < len(cl.labels) && cl.labels[d] != "" {
								dstSheet.SetCellValue(startR+d, colCursor, cl.labels[d])
							}
						}
					}
					colIt := PivotAxisItemMeta{ItemIDs: buildAxisItemIDs(cl.node, colAxisOut, 0, cl.isSubtotal, false)}
					if cl.isSubtotal {
						colIt.Type = "default"
					}
					outColItems = append(outColItems, colIt)
					colCursor++
				}
				if showRowGrand && hasColAxis {
					dstSheet.SetCellValue(hdrBottomR, colCursor, "Grand Total")
					outColItems = append(outColItems, PivotAxisItemMeta{Type: "grand", ItemIDs: buildAxisItemIDs(nil, colAxisOut, 0, false, true)})
					colCursor++
				}
			} else {
				for _, cl := range colLeaves {
					for di, df := range dataFields {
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
						colIt := PivotAxisItemMeta{DataIndex: di, ItemIDs: buildAxisItemIDs(cl.node, colAxisOut, di, cl.isSubtotal, false)}
						if cl.isSubtotal {
							colIt.Type = "default"
						}
						outColItems = append(outColItems, colIt)
						colCursor++
					}
				}
				if showRowGrand && hasColAxis {
					for di, df := range dataFields {
						lbl := "Grand Total"
						if nDF > 1 && df.Name != "" {
							lbl = "Total " + df.Name
						}
						dstSheet.SetCellValue(hdrBottomR, colCursor, lbl)
						outColItems = append(outColItems, PivotAxisItemMeta{Type: "grand", DataIndex: di, ItemIDs: buildAxisItemIDs(nil, colAxisOut, di, false, true)})
						colCursor++
					}
				}
			}
			endC := max(startC, colCursor-1)
			curR := startR + colHeaderRows
			if dataOnRows {
				for ri, rl := range rowLines {
					for di, df := range dataFields {
						if hasRowAxis {
							if layoutMode == "compact" {
								if di == 0 && len(rl.labels) > 0 && rl.labels[0] != "" {
									dstSheet.SetCellValue(curR, startC, rl.labels[0])
									if rl.indent > 0 {
										_ = dstSheet.UpdateCellStyle(curR, startC, &CellStyle{Indent: rl.indent})
									}
								}
								if rowLabelCols > 1 {
									dstSheet.SetCellValue(curR, startC+rowLabelCols-1, dfLabel(df))
								}
							} else {
								if di == 0 {
									for li := 0; li < len(rowFields) && li < len(rl.labels); li++ {
										if rl.labels[li] != "" {
											dstSheet.SetCellValue(curR, startC+li, rl.labels[li])
										}
									}
								}
								dstSheet.SetCellValue(curR, startC+rowLabelCols-1, dfLabel(df))
							}
						} else {
							dstSheet.SetCellValue(curR, startC, dfLabel(df))
						}
						cc := startC + rowLabelCols
						for ci := 0; ci < nColLeaves; ci++ {
							if val, errCode, okShow := applyShowAs(ri, ci, di, df); okShow {
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
						if showRowGrand && hasColAxis {
							if rowTotalOK[ri][di] {
								val := rowTotals[ri][di]
								errCode := ""
								mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
								if mode == "percentoftotal" || mode == "percentofcol" {
									if !grandOK[di] || grandVals[di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val /= grandVals[di]
									}
								} else if mode == "percentofrow" {
									if rowTotals[ri][di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val = 1.0
									}
								}
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
						rowIt := PivotAxisItemMeta{DataIndex: di, ItemIDs: buildAxisItemIDs(rl.node, rowAxisOut, di, rl.isSubtotal, false)}
						if rl.isSubtotal {
							rowIt.Type = "default"
						}
						outRowItems = append(outRowItems, rowIt)
						curR++
					}
				}
				if showColGrand && hasRowAxis {
					for di, df := range dataFields {
						if di == 0 {
							dstSheet.SetCellValue(curR, startC, "Grand Total")
						}
						if rowLabelCols > 1 {
							dstSheet.SetCellValue(curR, startC+rowLabelCols-1, dfLabel(df))
						}
						cc := startC + rowLabelCols
						for ci := 0; ci < nColLeaves; ci++ {
							if colTotalOK[ci][di] {
								val := colTotals[ci][di]
								errCode := ""
								mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
								if mode == "percentoftotal" || mode == "percentofrow" {
									if !grandOK[di] || grandVals[di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val /= grandVals[di]
									}
								} else if mode == "percentofcol" {
									if colTotals[ci][di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val = 1.0
									}
								}
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
						if showRowGrand && hasColAxis {
							if grandOK[di] {
								val := grandVals[di]
								errCode := ""
								if strings.HasPrefix(strings.ToLower(strings.TrimSpace(df.ShowDataAs)), "percentof") {
									if grandVals[di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val = 1.0
									}
								}
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
						outRowItems = append(outRowItems, PivotAxisItemMeta{Type: "grand", DataIndex: di, ItemIDs: buildAxisItemIDs(nil, rowAxisOut, di, false, true)})
						curR++
					}
				}
			} else {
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
							if val, errCode, okShow := applyShowAs(ri, ci, di, df); okShow {
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
					}
					if showRowGrand && hasColAxis {
						for di, df := range dataFields {
							if rowTotalOK[ri][di] {
								val := rowTotals[ri][di]
								errCode := ""
								mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
								if mode == "percentoftotal" || mode == "percentofcol" {
									if !grandOK[di] || grandVals[di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val /= grandVals[di]
									}
								} else if mode == "percentofrow" {
									if rowTotals[ri][di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val = 1.0
									}
								}
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
					}
					rowIt := PivotAxisItemMeta{ItemIDs: buildAxisItemIDs(rl.node, rowAxisOut, 0, rl.isSubtotal, false)}
					if rl.isSubtotal {
						rowIt.Type = "default"
					}
					outRowItems = append(outRowItems, rowIt)
					curR++
				}
				if showColGrand && hasRowAxis {
					dstSheet.SetCellValue(curR, startC, "Grand Total")
					cc := startC + rowLabelCols
					for ci := 0; ci < nColLeaves; ci++ {
						for di, df := range dataFields {
							if colTotalOK[ci][di] {
								val := colTotals[ci][di]
								errCode := ""
								mode := strings.ToLower(strings.TrimSpace(df.ShowDataAs))
								if mode == "percentoftotal" || mode == "percentofrow" {
									if !grandOK[di] || grandVals[di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val /= grandVals[di]
									}
								} else if mode == "percentofcol" {
									if colTotals[ci][di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val = 1.0
									}
								}
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
					}
					if showRowGrand && hasColAxis {
						for di, df := range dataFields {
							if grandOK[di] {
								val := grandVals[di]
								errCode := ""
								if strings.HasPrefix(strings.ToLower(strings.TrimSpace(df.ShowDataAs)), "percentof") {
									if grandVals[di] == 0 {
										errCode = xlsxErrDiv0
									} else {
										val = 1.0
									}
								}
								if errCode != "" {
									dstSheet.SetCell(curR, cc, Cell{Type: CellError, Raw: errCode, Text: errCode})
								} else {
									dstSheet.SetCellValue(curR, cc, val)
									if df.NumberFormat != "" {
										_ = dstSheet.UpdateCellStyle(curR, cc, &CellStyle{NumberFormat: df.NumberFormat})
									}
								}
							}
							cc++
						}
					}
					outRowItems = append(outRowItems, PivotAxisItemMeta{Type: "grand", ItemIDs: buildAxisItemIDs(nil, rowAxisOut, 0, false, true)})
					curR++
				}
			}
			newLoc := CellRange{
				StartRow: startR,
				StartCol: startC,
				EndRow:   max(startR, curR-1),
				EndCol:   endC,
			}
			pt.Location = newLoc
			pt.FirstHeaderRow = 1
			pt.FirstDataRow = colHeaderRows
			pt.FirstDataCol = max(1, rowLabelCols)
			pt.RowItems = outRowItems
			pt.ColItems = outColItems
			if len(dstSheet.ConditionalFormats) > 0 {
				dataRng := CellRange{
					StartRow: min(newLoc.EndRow, newLoc.StartRow+colHeaderRows),
					StartCol: min(newLoc.EndCol, newLoc.StartCol+rowLabelCols),
					EndRow:   newLoc.EndRow,
					EndCol:   newLoc.EndCol,
				}
				for cfi := range dstSheet.ConditionalFormats {
					cf := &dstSheet.ConditionalFormats[cfi]
					if !cf.Pivot {
						continue
					}
					matchedOld := len(cf.Ranges) == 0
					for _, r0 := range cf.Ranges {
						if xlsxRangesOverlap(r0, oldLoc) || xlsxRangesOverlap(r0, newLoc) {
							matchedOld = true
							break
						}
					}
					if matchedOld {
						cf.Ranges = []CellRange{dataRng}
						cf.RangeRef = xlsxFormatRangeRef(dataRng)
					}
				}
			}
		}
	}
	wb.syncPivotCharts()
	for _, sh := range wb.Sheets {
		if sh != nil && len(sh.Slicers) > 0 {
			sh.updateSlicerCrossFilter()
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
				for ei := range ser.ErrorBars {
					if ser.ErrorBars[ei].PlusFormula != "" {
						if pv, ok := xlsxEvalChartRefFloats(wb, sh, ser.ErrorBars[ei].PlusFormula); ok {
							ser.ErrorBars[ei].Plus = pv
							updated = true
						}
					}
					if ser.ErrorBars[ei].MinusFormula != "" {
						if mv, ok := xlsxEvalChartRefFloats(wb, sh, ser.ErrorBars[ei].MinusFormula); ok {
							ser.ErrorBars[ei].Minus = mv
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

// WriteToContext 在支持上下文取消的前提下将工作簿序列化为标准ECMA-376明文或流式加密XLSX流写出（若工作簿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消上下文，nil不检查取消, w 目标输出流, opts 写出配置选项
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
	defer func() {
		clear(cfg.encryption.Password)
		cfg.encryption.Password = nil
	}()
	opc, err := xlsxBuildOPC(wb, cfg)
	if err != nil {
		return 0, err
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return 0, err
		}
	}
	sinkCfg := cfg
	if len(cfg.encryption.Password) > 0 {
		sinkCfg.encryption.Password = bytes.Clone(cfg.encryption.Password)
	}
	sinkCfg.stripMacros = false
	sinkCfg.stripPrinterSettings = false
	sinkCfg.stripExternalLinks = false
	sinkCfg.documentVariant = ""
	sinkCfg.vbaProject = nil
	sinkCfg.hasThumbnail = false
	sinkCfg.sensitivityLabels = nil
	sinkCfg.strictConformance = false
	if len(cfg.signatures) == 0 {
		sinkCfg.deterministic = false
	}
	sinkCfg.hasProps = false
	sinkCfg.extraParts = nil
	sinkCfg.extraRels = nil
	sinkCfg.extraContentTypes = nil
	sinkCfg.customXMLParts = nil
	sink, err := newOOXMLStreamSink(w, sinkCfg)
	if err != nil {
		return 0, err
	}
	if err := opc.writeTo(sink); err != nil {
		var written int64
		if sink.outCW != nil {
			written = sink.outCW.n
		}
		sink.Abort()
		return written, err
	}
	return sink.FinishContext(ctx)
}

// WriteTo 将工作簿序列化为标准ECMA-376明文XLSX流写出并满足io.WriterTo接口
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

// SaveFileContext 在支持上下文取消的前提下将工作簿保存为指定路径的标准XLSX文件（原地覆写先写临时文件再原子替换；若工作簿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消上下文，nil不检查取消, path 目标文件路径, opts 写出配置选项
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

// FindTextRegexp 使用已编译正则表达式在整份工作簿全部工作表中查找匹配单元格位置与文本内容
// 入参: re 编译后的正则表达式
// 返回: []CellTextMatch 命中单元格结果切片
func (wb *Workbook) FindTextRegexp(re *regexp.Regexp) []CellTextMatch {
	if wb == nil || re == nil {
		return nil
	}
	var matches []CellTextMatch
	for si, sh := range wb.Sheets {
		if sh != nil {
			xlsxFindSheetTextRegexp(sh, si, re, &matches)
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

// invalidateSharedIndex 使工作表共享公式最大si与组范围索引缓存失效
func (s *Sheet) invalidateSharedIndex() {
	if s == nil {
		return
	}
	s.sharedIndexBuilt = false
	s.sharedGroupSpans = nil
}

// recordSharedCellSpan 将单个共享公式单元格坐标及其声明范围合并写入共享组范围索引
// 入参: si 共享公式组编号, row 单元格0基行号, col 单元格0基列号, ref 可选共享公式范围A1文本
func (s *Sheet) recordSharedCellSpan(si, row, col int, ref string) {
	if s == nil || si < 0 {
		return
	}
	if si > s.maxSharedSI {
		s.maxSharedSI = si
	}
	if s.sharedGroupSpans == nil {
		s.sharedGroupSpans = make(map[int]CellRange)
	}
	box := CellRange{StartRow: row, StartCol: col, EndRow: row, EndCol: col}
	if ref != "" {
		if rng, ok := xlsxParseRangeRef(ref); ok {
			if rng.StartRow < box.StartRow {
				box.StartRow = rng.StartRow
			}
			if rng.StartCol < box.StartCol {
				box.StartCol = rng.StartCol
			}
			if rng.EndRow > box.EndRow {
				box.EndRow = rng.EndRow
			}
			if rng.EndCol > box.EndCol {
				box.EndCol = rng.EndCol
			}
		}
	}
	if prev, ok := s.sharedGroupSpans[si]; ok {
		if prev.StartRow < box.StartRow {
			box.StartRow = prev.StartRow
		}
		if prev.StartCol < box.StartCol {
			box.StartCol = prev.StartCol
		}
		if prev.EndRow > box.EndRow {
			box.EndRow = prev.EndRow
		}
		if prev.EndCol > box.EndCol {
			box.EndCol = prev.EndCol
		}
	}
	s.sharedGroupSpans[si] = box
}

// ensureSharedIndex 懒初始化工作表共享公式最大组号与各共享组包围矩形索引
func (s *Sheet) ensureSharedIndex() {
	if s == nil || s.sharedIndexBuilt {
		return
	}
	s.maxSharedSI = -1
	s.sharedGroupSpans = nil
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if cell.formulaSharedIndex() > s.maxSharedSI {
				s.maxSharedSI = cell.formulaSharedIndex()
			}
			if strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 {
				s.recordSharedCellSpan(cell.formulaSharedIndex(), r, c, cell.formulaRef())
			}
		}
	}
	s.sharedIndexBuilt = true
}

// clearSpillRefOutside 清理指定溢出引用覆盖范围内且不在skipRect中的动态溢出子格
// 入参: row 溢出主格0基行号, col 溢出主格0基列号, spillRef 溢出范围A1文本, skipRect 可选跳过清理的即将覆写矩形
func (s *Sheet) clearSpillRefOutside(row, col int, spillRef string, skipRect *CellRange) {
	if s == nil || s.Rows == nil || spillRef == "" {
		return
	}
	rng, ok := xlsxParseRangeRef(spillRef)
	if !ok {
		return
	}
	clearOne := func(rr int, cols map[int]Cell, cc int) {
		if rr == row && cc == col {
			return
		}
		if skipRect != nil && rr >= skipRect.StartRow && rr <= skipRect.EndRow && cc >= skipRect.StartCol && cc <= skipRect.EndCol {
			return
		}
		ex, exists := cols[cc]
		if !exists || !ex.IsSpill {
			return
		}
		if ex.Style == nil && ex.linkURI() == "" && ex.linkLocation() == "" && ex.linkTooltip() == "" {
			delete(cols, cc)
		} else {
			cols[cc] = xlsxCellWithLinks(Cell{Type: CellEmpty, Style: ex.Style}, ex)
		}
	}
	spanR := int64(rng.EndRow - rng.StartRow + 1)
	spanC := int64(rng.EndCol - rng.StartCol + 1)
	if spanR > 0 && spanC > 0 && spanR <= int64(len(s.Rows)) && spanC <= 256 {
		for rr := rng.StartRow; rr <= rng.EndRow; rr++ {
			cols := s.Rows[rr]
			if cols == nil {
				continue
			}
			if spanC <= int64(len(cols)) {
				for cc := rng.StartCol; cc <= rng.EndCol; cc++ {
					clearOne(rr, cols, cc)
				}
			} else {
				for cc := range cols {
					if cc >= rng.StartCol && cc <= rng.EndCol {
						clearOne(rr, cols, cc)
					}
				}
			}
			if len(cols) == 0 {
				delete(s.Rows, rr)
			}
		}
	} else if spanR > 0 && spanC > 0 {
		for rr, cols := range s.Rows {
			if rr < rng.StartRow || rr > rng.EndRow || len(cols) == 0 {
				continue
			}
			for cc := range cols {
				if cc >= rng.StartCol && cc <= rng.EndCol {
					clearOne(rr, cols, cc)
				}
			}
			if len(cols) == 0 {
				delete(s.Rows, rr)
			}
		}
	}
}

// detachSharedGroup 按范围索引将指定共享公式组中落在skipRect之外的全部存活格独立展开为普通公式并移除组索引
// 入参: si 共享公式组编号, skipRect 跳过展开的即将覆写矩形, hintRow 触发单元格0基行号, hintCol 触发单元格0基列号, hintFormula 触发单元格公式文本, hintRef 触发单元格共享范围文本
func (s *Sheet) detachSharedGroup(si int, skipRect *CellRange, hintRow, hintCol int, hintFormula, hintRef string) {
	if s == nil || s.Rows == nil || si < 0 {
		return
	}
	var span CellRange
	hasSpan := false
	if hintRef != "" {
		if rng, ok := xlsxParseRangeRef(hintRef); ok {
			span = rng
			hasSpan = true
		}
	}
	s.ensureSharedIndex()
	if idxSpan, ok := s.sharedGroupSpans[si]; ok {
		if !hasSpan {
			span = idxSpan
			hasSpan = true
		} else {
			if idxSpan.StartRow < span.StartRow {
				span.StartRow = idxSpan.StartRow
			}
			if idxSpan.StartCol < span.StartCol {
				span.StartCol = idxSpan.StartCol
			}
			if idxSpan.EndRow > span.EndRow {
				span.EndRow = idxSpan.EndRow
			}
			if idxSpan.EndCol > span.EndCol {
				span.EndCol = idxSpan.EndCol
			}
		}
	}
	if hasSpan {
		if hintRow < span.StartRow {
			span.StartRow = hintRow
		}
		if hintCol < span.StartCol {
			span.StartCol = hintCol
		}
		if hintRow > span.EndRow {
			span.EndRow = hintRow
		}
		if hintCol > span.EndCol {
			span.EndCol = hintCol
		}
	}
	if hasSpan && skipRect != nil && span.StartRow >= skipRect.StartRow && span.EndRow <= skipRect.EndRow && span.StartCol >= skipRect.StartCol && span.EndCol <= skipRect.EndCol {
		delete(s.sharedGroupSpans, si)
		return
	}
	visitRange := func(fn func(rr int, cols map[int]Cell, cc int, c Cell) bool) {
		if !hasSpan {
			for rr, cols := range s.Rows {
				for cc, c := range cols {
					if !fn(rr, cols, cc, c) {
						return
					}
				}
			}
			return
		}
		spanR := int64(span.EndRow - span.StartRow + 1)
		spanC := int64(span.EndCol - span.StartCol + 1)
		if spanR > 0 && spanC > 0 && spanR <= int64(len(s.Rows)) && spanC <= 256 {
			for rr := span.StartRow; rr <= span.EndRow; rr++ {
				cols := s.Rows[rr]
				if cols == nil {
					continue
				}
				if spanC <= int64(len(cols)) {
					for cc := span.StartCol; cc <= span.EndCol; cc++ {
						if c, ok := cols[cc]; ok {
							if !fn(rr, cols, cc, c) {
								return
							}
						}
					}
				} else {
					for cc, c := range cols {
						if cc >= span.StartCol && cc <= span.EndCol {
							if !fn(rr, cols, cc, c) {
								return
							}
						}
					}
				}
			}
			return
		}
		for rr, cols := range s.Rows {
			if rr < span.StartRow || rr > span.EndRow || len(cols) == 0 {
				continue
			}
			for cc, c := range cols {
				if cc >= span.StartCol && cc <= span.EndCol {
					if !fn(rr, cols, cc, c) {
						return
					}
				}
			}
		}
	}
	masterRow, masterCol, masterFormula := hintRow, hintCol, hintFormula
	if hintRef == "" {
		visitRange(func(rr int, _ map[int]Cell, cc int, c Cell) bool {
			if strings.EqualFold(c.formulaType(), "shared") && c.formulaSharedIndex() == si && c.formulaRef() != "" && c.formula() != "" {
				masterRow, masterCol, masterFormula = rr, cc, c.formula()
				return false
			}
			return true
		})
	}
	visitRange(func(rr int, cols map[int]Cell, cc int, c Cell) bool {
		if skipRect != nil && rr >= skipRect.StartRow && rr <= skipRect.EndRow && cc >= skipRect.StartCol && cc <= skipRect.EndCol {
			return true
		}
		if !strings.EqualFold(c.formulaType(), "shared") || c.formulaSharedIndex() != si {
			return true
		}
		if c.formula() == "" && masterFormula != "" {
			c.ensureExtra().Formula = xlsxShiftFormula(masterFormula, rr-masterRow, cc-masterCol)
		}
		if c.Extra != nil {
			c.Extra.FormulaType = ""
		}
		if c.Extra != nil {
			c.Extra.FormulaRef = ""
		}
		if c.Extra != nil {
			c.Extra.FormulaSharedIndex = -1
		}
		if c.Extra != nil {
			c.Extra.sharedShiftedFormula = ""
		}
		cols[cc] = c
		return true
	})
	delete(s.sharedGroupSpans, si)
}

// detachCellFormulaDeps 在覆写或清空单元格前同步清理其旧动态数组溢出区域并将共享公式从格独立展开
// 入参: row 目标0基行号, col 目标0基列号, existing 被替换的原单元格快照, keepSpillRef 是否保留原溢出引用, keepSharedIdx 若仍保留为同组共享主格则为该索引否则为-1
func (s *Sheet) detachCellFormulaDeps(row, col int, existing Cell, keepSpillRef bool, keepSharedIdx int) {
	if s == nil || s.Rows == nil {
		return
	}
	if !keepSpillRef && existing.spillRef() != "" {
		s.clearSpillRefOutside(row, col, existing.spillRef(), nil)
	}
	if strings.EqualFold(existing.formulaType(), "shared") && existing.formulaSharedIndex() >= 0 && existing.formulaSharedIndex() != keepSharedIdx {
		skip := CellRange{StartRow: row, StartCol: col, EndRow: row, EndCol: col}
		s.detachSharedGroup(existing.formulaSharedIndex(), &skip, row, col, existing.formula(), existing.formulaRef())
	}
}

// SetCell 在指定零基行列写入完整Cell结构并同步更新最大行列边界、清理旧溢出区域与解绑共享公式
// 入参: row 零基行号, col 零基列号, cell 完整单元格值
func (s *Sheet) SetCell(row, col int, cell Cell) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	if s.Rows == nil {
		s.Rows = make(map[int]map[int]Cell)
	}
	var prevCell Cell
	var hadPrev bool
	if prevCols := s.Rows[row]; prevCols != nil {
		if prev, existed := prevCols[col]; existed {
			prevCell = prev
			hadPrev = true
			keepSpill := cell.spillRef() != "" && cell.spillRef() == prev.spillRef()
			keepSI := -1
			if strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 && cell.formula() != "" && cell.formulaSharedIndex() == prev.formulaSharedIndex() && cell.formula() == prev.formula() {
				keepSI = cell.formulaSharedIndex()
			}
			s.detachCellFormulaDeps(row, col, prev, keepSpill, keepSI)
		}
	}
	rowMap := s.Rows[row]
	if rowMap == nil {
		rowMap = make(map[int]Cell)
		s.Rows[row] = rowMap
	}
	rowMap[col] = cell
	if xlsxCellHasFormula(cell) {
		s.hasFormula = true
	}
	if s.sharedIndexBuilt && strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 {
		s.recordSharedCellSpan(cell.formulaSharedIndex(), row, col, cell.formulaRef())
	}
	if row > s.MaxRow {
		s.MaxRow = row
	}
	if col > s.MaxCol {
		s.MaxCol = col
	}
	if s.wb != nil {
		fChanged := xlsxCellHasFormula(cell) || (hadPrev && xlsxCellHasFormula(prevCell))
		if fChanged && hadPrev && prevCell.formula() == cell.formula() && prevCell.formulaType() == cell.formulaType() && prevCell.formulaRef() == cell.formulaRef() && prevCell.formulaSharedIndex() == cell.formulaSharedIndex() && prevCell.dataTable2D() == cell.dataTable2D() && prevCell.dataTableRow() == cell.dataTableRow() && prevCell.dataTableR1() == cell.dataTableR1() && prevCell.dataTableR2() == cell.dataTableR2() {
			fChanged = false
		}
		s.wb.markCellDirty(s, row, col, fChanged)
	}
}

// SetCellValue 在指定零基行列设置Go原生值并自动清空旧公式、共享/数组/溢出、富文本、内嵌图片与复选框残留，仅保留样式与超链接
// 入参: row 零基行号, col 零基列号, val Go原生单元格值
func (s *Sheet) SetCellValue(row, col int, val any) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	existing := s.Cell(row, col)
	cell := xlsxCellWithLinks(Cell{Style: existing.Style}, existing)
	date1904 := s.isDate1904()
	numFmt := ""
	numFmtID := 0
	if cell.Style != nil {
		numFmt = cell.Style.NumberFormat
		numFmtID = cell.Style.NumberFormatID
	}
	applyNum := func(f float64, raw string) {
		cell.Type = CellNumber
		cell.Raw = raw
		fv := xlsxFormatNumberFull(f, numFmtID, numFmt, date1904, nil)
		cell.Text = fv.text
		if fv.color != nil {
			cell.ensureExtra().NumColor = fv.color
		}
	}
	applyStr := func(str string) {
		cell.Type = CellString
		cell.Raw = str
		if numFmt != "" {
			fv := xlsxFormatTextValue(str, numFmt, nil)
			cell.Text = fv.text
			if fv.color != nil {
				cell.ensureExtra().NumColor = fv.color
			}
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
					stCopy := &CellStyle{NumberFormat: numFmt}
					if cell.Style != nil {
						stCopy = cell.Style.Clone()
						stCopy.NumberFormat = numFmt
					}
					cell.Style = stCopy
				}
				fv := xlsxFormatNumberFull(serial, numFmtID, numFmt, date1904, nil)
				cell.Text = fv.text
				if fv.color != nil {
					cell.ensureExtra().NumColor = fv.color
				}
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
		Type:         CellEmpty,
		DynamicArray: xlsxFormulaHasDynamicArrayFunc(f),
		Style:        existing.Style,
	}
	if f != "" || existing.linkURI() != "" || existing.linkLocation() != "" || existing.linkTooltip() != "" {
		cell.Extra = &CellExtra{
			Formula:            f,
			FormulaSharedIndex: -1,
			LinkURI:            existing.linkURI(),
			LinkLocation:       existing.linkLocation(),
			LinkTooltip:        existing.linkTooltip(),
		}
	}
	cell.setFlag(cellFlagIsPython, xlsxFormulaHasPythonCall(f))
	s.SetCell(row, col, cell)
	if f != "" {
		s.hasFormula = true
	}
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
	cell := Cell{Type: CellEmpty, Style: existing.Style, Extra: &CellExtra{FormulaSharedIndex: -1, Image: &cp, LinkURI: existing.linkURI(), LinkLocation: existing.linkLocation(), LinkTooltip: existing.linkTooltip()}}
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
	cell := xlsxCellWithLinks(Cell{Type: CellBool, Raw: raw, Text: txt, IsCheckbox: true, Style: existing.Style}, existing)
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
	cell := Cell{Type: CellString, Raw: plain, Text: plain, Style: existing.Style, Extra: &CellExtra{FormulaSharedIndex: -1, RichText: xlsxCloneRichRuns(runs), LinkURI: existing.linkURI(), LinkLocation: existing.linkLocation(), LinkTooltip: existing.linkTooltip()}}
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
	if cell.Style != nil {
		cell.Style.TextRotation = xlsxSanitizeTextRotation(cell.Style.TextRotation)
	}
	date1904 := s.isDate1904()
	if (cell.Type == CellNumber || cell.Type == CellDate) && cell.Raw != "" && cell.Style != nil {
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
			if xlsxIsDateFormat(cell.Style.NumberFormatID, cell.Style.NumberFormat) {
				cell.Type = CellDate
			} else {
				cell.Type = CellNumber
			}
			res := xlsxFormatNumberFull(fv, cell.Style.NumberFormatID, cell.Style.NumberFormat, date1904, nil)
			cell.Text = res.text
			cell.ensureExtra().NumColor = res.color
		}
	} else if cell.Type == CellString && len(cell.richText()) == 0 && cell.Style != nil && cell.Style.NumberFormat != "" {
		res := xlsxFormatTextValue(cell.Raw, cell.Style.NumberFormat, nil)
		cell.Text = res.text
		cell.ensureExtra().NumColor = res.color
	}
	s.SetCell(row, col, cell)
}

// SetRowStyle 为指定零基行设置或清除行级默认样式（nil清除行样式）
// 入参: row 零基行号, style 行默认单元格样式指针
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) SetRowStyle(row int, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 {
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
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) SetColStyle(col int, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	if style == nil {
		delete(s.ColStyles, col)
		if len(s.colStyleRanges) > 0 {
			next := make([]xlsxColStyleRange, 0, len(s.colStyleRanges))
			for _, sr := range s.colStyleRanges {
				if col < sr.minCol || col > sr.maxCol {
					next = append(next, sr)
					continue
				}
				if sr.minCol < col {
					next = append(next, xlsxColStyleRange{minCol: sr.minCol, maxCol: col - 1, style: sr.style})
				}
				if col < sr.maxCol {
					next = append(next, xlsxColStyleRange{minCol: col + 1, maxCol: sr.maxCol, style: sr.style})
				}
			}
			s.colStyleRanges = next
		}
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
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) SetRangeStyle(startRow, startCol, endRow, endCol int, style *CellStyle) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 {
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
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) SetRangeBorder(startRow, startCol, endRow, endCol int, outer, inner *CellBorder) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 {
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
// 返回: error 接收者为nil、坐标越界或区域重叠冲突错误
func (s *Sheet) MergeCells(startRow, startCol, endRow, endCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 {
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
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// SetColWidthPt 设置指定零基列的宽度（单位pt）
// 入参: col 零基列号, widthPt 列宽磅值
// 返回: error 接收者为nil、列号越界或宽度非法错误
func (s *Sheet) SetColWidthPt(col int, widthPt float64) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	if widthPt < 0 || math.IsNaN(widthPt) || math.IsInf(widthPt, 0) {
		return fmt.Errorf("%w: invalid column width %v", ErrOutOfRange, widthPt)
	}
	s.materializeColRangeMetaAt(col)
	if s.ColWidths == nil {
		s.ColWidths = make(map[int]float64)
	}
	s.ColWidths[col] = widthPt
	delete(s.colWidthChars, col)
	delete(s.loadedColWidthPt, col)
	return nil
}

// SetRowHeight 设置指定零基行的高度（单位pt）并标记为显式行高
// 入参: row 零基行号, heightPt 行高磅值（非负有限实数）
// 返回: error 接收者为nil、行号越界或行高非法错误
func (s *Sheet) SetRowHeight(row int, heightPt float64) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 {
		return fmt.Errorf("%w: row %d", ErrOutOfRange, row)
	}
	if math.IsNaN(heightPt) || math.IsInf(heightPt, 0) || heightPt < 0 {
		return fmt.Errorf("%w: row height %v", ErrInvalidArgument, heightPt)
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
	return nil
}

// SetColHidden 独立设置指定零基列的隐藏状态而不覆写其原始列宽
// 入参: col 零基列号, hidden 是否隐藏该列
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) SetColHidden(col int, hidden bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	s.materializeColRangeMetaAt(col)
	if s.HiddenCols == nil {
		s.HiddenCols = make(map[int]bool)
	}
	if hidden {
		s.HiddenCols[col] = true
	} else {
		delete(s.HiddenCols, col)
	}
	return nil
}

// SetRowHidden 独立设置指定零基行的隐藏状态而不覆写其原始行高
// 入参: row 零基行号, hidden 是否隐藏该行
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) SetRowHidden(row int, hidden bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 {
		return fmt.Errorf("%w: row %d", ErrOutOfRange, row)
	}
	if s.HiddenRows == nil {
		s.HiddenRows = make(map[int]bool)
	}
	if hidden {
		s.HiddenRows[row] = true
		delete(s.explicitRowHidden, row)
	} else {
		delete(s.HiddenRows, row)
		if s.explicitRowHidden == nil {
			s.explicitRowHidden = make(map[int]bool)
		}
		s.explicitRowHidden[row] = true
	}
	delete(s.filterHiddenRows, row)
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// AddImage 向工作表追加锚定嵌入式图片
// 入参: img 锚定嵌入式图片定义
func (s *Sheet) AddImage(img SheetImage) {
	if s == nil || len(img.Data) == 0 {
		return
	}
	s.Images = append(s.Images, xlsxCloneSheetImage(img))
}

// AddShape 向工作表追加DrawingML锚定矢量形状
// 入参: shape 锚定矢量形状定义
func (s *Sheet) AddShape(shape SheetShape) {
	if s == nil {
		return
	}
	s.Shapes = append(s.Shapes, xlsxCloneSheetShape(shape))
}

// AddTable 向工作表追加Excel结构化表格ListObject、自动生成计算列与汇总行公式并更新最大边界
// 入参: tbl 结构化表格定义
func (s *Sheet) AddTable(tbl SheetTable) {
	if s == nil {
		return
	}
	if tbl.HeaderRowCount == 0 && len(tbl.Columns) > 0 {
		tbl.HeaderRowCount = 1
	}
	if tbl.TotalsRowCount > 0 && !tbl.TotalsRowShown {
		tbl.TotalsRowShown = true
	}
	tbl.Columns = append([]SheetTableColumn(nil), tbl.Columns...)
	s.Tables = append(s.Tables, tbl)
	xlsxApplyTableFormulasAndHeaders(s, &s.Tables[len(s.Tables)-1])
	if tbl.Ref.EndRow > s.MaxRow {
		s.MaxRow = tbl.Ref.EndRow
	}
	if tbl.Ref.EndCol > s.MaxCol {
		s.MaxCol = tbl.Ref.EndCol
	}
	if s.wb != nil {
		s.wb.markFullDirty()
	}
}

// UpdateTable 按表名查找并更新工作表中的结构化表格定义，同步刷新计算列公式、汇总行公式与边界
// 入参: name 目标结构化表格名称(或显示名), tbl 更新后的结构化表格定义
// 返回: error 接收者为nil、无效坐标区域或未找到目标结构化表格错误
func (s *Sheet) UpdateTable(name string, tbl SheetTable) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if tbl.Ref.StartRow < 0 || tbl.Ref.StartCol < 0 || tbl.Ref.EndRow < tbl.Ref.StartRow || tbl.Ref.EndCol < tbl.Ref.StartCol {
		return fmt.Errorf("%w: invalid table range", ErrOutOfRange)
	}
	want := strings.TrimSpace(name)
	idx := -1
	for i := range s.Tables {
		if strings.EqualFold(s.Tables[i].Name, want) || strings.EqualFold(s.Tables[i].DisplayName, want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, name)
	}
	oldTbl := s.Tables[idx]
	if tbl.Name == "" {
		tbl.Name = oldTbl.Name
	}
	if tbl.HeaderRowCount == 0 && len(tbl.Columns) > 0 {
		tbl.HeaderRowCount = 1
	}
	if tbl.TotalsRowCount <= 0 {
		tbl.TotalsRowShown = false
	} else if oldTbl.TotalsRowCount == 0 && !tbl.TotalsRowShown {
		tbl.TotalsRowShown = true
	}
	if oldTbl.TotalsRowShown && oldTbl.TotalsRowCount > 0 {
		hideTotals := !tbl.TotalsRowShown || tbl.TotalsRowCount == 0
		rowChanged := oldTbl.Ref.EndRow != tbl.Ref.EndRow
		for c := oldTbl.Ref.StartCol; c <= oldTbl.Ref.EndCol; c++ {
			if hideTotals || rowChanged || c < tbl.Ref.StartCol || c > tbl.Ref.EndCol {
				_ = s.ClearCell(oldTbl.Ref.EndRow, c)
			}
		}
	}
	tbl.Columns = append([]SheetTableColumn(nil), tbl.Columns...)
	tbl.AutoFilter = xlsxCloneAutoFilter(tbl.AutoFilter)
	tbl.SortState = xlsxCloneSortState(tbl.SortState)
	s.Tables[idx] = tbl
	xlsxApplyTableFormulasAndHeaders(s, &s.Tables[idx])
	xlsxRecomputeSheetMaxBounds(s)
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// ResizeTable 按表名调整结构化表格矩形范围，同步更新列定义、AutoFilter/SortState区域并重算计算列与汇总行公式
// 入参: name 目标结构化表格名称(或显示名), newRef 新零基矩形区域
// 返回: error 接收者为nil、无效区域或未找到目标结构化表格错误
func (s *Sheet) ResizeTable(name string, newRef CellRange) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if newRef.StartRow < 0 || newRef.StartCol < 0 || newRef.EndRow < newRef.StartRow || newRef.EndCol < newRef.StartCol {
		return fmt.Errorf("%w: invalid table range", ErrOutOfRange)
	}
	want := strings.TrimSpace(name)
	idx := -1
	for i := range s.Tables {
		if strings.EqualFold(s.Tables[i].Name, want) || strings.EqualFold(s.Tables[i].DisplayName, want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, name)
	}
	tbl := &s.Tables[idx]
	oldRef := tbl.Ref
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		rowChanged := oldRef.EndRow != newRef.EndRow
		for c := oldRef.StartCol; c <= oldRef.EndCol; c++ {
			if rowChanged || c < newRef.StartCol || c > newRef.EndCol {
				_ = s.ClearCell(oldRef.EndRow, c)
			}
		}
	}
	newCols := newRef.EndCol - newRef.StartCol + 1
	oldCols := max(0, oldRef.EndCol-oldRef.StartCol+1)
	maxColID := 0
	for _, cd := range tbl.Columns {
		if cd.ID > maxColID {
			maxColID = cd.ID
		}
	}
	if maxColID < oldCols {
		maxColID = oldCols
	}
	usedNames := make(map[string]bool, newCols)
	for ci := 0; ci < newCols; ci++ {
		colIdx := newRef.StartCol + ci
		if colIdx >= oldRef.StartCol && colIdx <= oldRef.EndCol {
			oldRel := colIdx - oldRef.StartCol
			cname := ""
			if oldRel < len(tbl.Columns) {
				cname = tbl.Columns[oldRel].Name
			}
			if cname != "" {
				usedNames[strings.ToLower(cname)] = true
			}
		}
	}
	allocColName := func(preferred string, seq int) string {
		base := strings.TrimSpace(preferred)
		if base == "" {
			base = "Column" + strconv.Itoa(seq)
		}
		cand := base
		for n := 2; usedNames[strings.ToLower(cand)]; n++ {
			cand = base + strconv.Itoa(n)
		}
		usedNames[strings.ToLower(cand)] = true
		return cand
	}
	nextCols := make([]SheetTableColumn, newCols)
	for ci := 0; ci < newCols; ci++ {
		colIdx := newRef.StartCol + ci
		if colIdx >= oldRef.StartCol && colIdx <= oldRef.EndCol {
			oldRel := colIdx - oldRef.StartCol
			var cd SheetTableColumn
			if oldRel < len(tbl.Columns) {
				cd = tbl.Columns[oldRel]
			}
			cname := cd.Name
			if cname == "" {
				cname = allocColName("", ci+1)
			}
			if cd.ID <= 0 {
				maxColID++
				cd.ID = maxColID
			}
			cd.Name = cname
			nextCols[ci] = cd
			continue
		}
		hdrText := ""
		if tbl.HeaderRowCount > 0 {
			hc := s.Cell(newRef.StartRow, colIdx)
			hdrText = strings.TrimSpace(hc.Text)
			if hdrText == "" {
				hdrText = strings.TrimSpace(hc.Raw)
			}
		}
		cname := allocColName(hdrText, ci+1)
		maxColID++
		nextCols[ci] = SheetTableColumn{ID: maxColID, Name: cname}
	}
	tbl.Columns = nextCols
	tbl.Ref = newRef
	afEndRow := newRef.EndRow
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 && afEndRow-tbl.TotalsRowCount >= newRef.StartRow {
		afEndRow -= tbl.TotalsRowCount
	}
	hdrRows := max(0, tbl.HeaderRowCount)
	newDataStartRow := min(newRef.StartRow+hdrRows, afEndRow)
	afRef := xlsxFormatRangeRef(CellRange{StartRow: newRef.StartRow, StartCol: newRef.StartCol, EndRow: afEndRow, EndCol: newRef.EndCol})
	sortDataRef := xlsxFormatRangeRef(CellRange{StartRow: newDataStartRow, StartCol: newRef.StartCol, EndRow: afEndRow, EndCol: newRef.EndCol})
	resizeSortState := func(ss *SheetSortState) {
		if ss == nil {
			return
		}
		if len(ss.Conditions) == 0 {
			ss.Ref = sortDataRef
			return
		}
		keptConds := make([]SheetSortCondition, 0, len(ss.Conditions))
		colSortIncludesHeader := false
		for _, cond := range ss.Conditions {
			ref := strings.TrimSpace(cond.Ref)
			if ref == "" {
				keptConds = append(keptConds, cond)
				continue
			}
			if ss.ColumnSort {
				r0, r1 := -1, -1
				if cr, ok := xlsxParseRangeRef(ref); ok {
					r0, r1 = cr.StartRow, cr.EndRow
				} else if rr, _, ok2 := xlsxParseCellRef(ref); ok2 {
					r0, r1 = rr, rr
				} else if colon := strings.IndexByte(ref, ':'); colon > 0 && strings.IndexByte(ref[colon+1:], ':') < 0 {
					if a, okA := xlsxParseRowNumSkipDollar(ref[:colon]); okA {
						if b, okB := xlsxParseRowNumSkipDollar(ref[colon+1:]); okB {
							r0, r1 = a-1, b-1
							if r0 > r1 {
								r0, r1 = r1, r0
							}
						}
					}
				} else if rv, ok3 := xlsxParseRowNumSkipDollar(ref); ok3 {
					r0, r1 = rv-1, rv-1
				}
				if r0 < 0 || r1 < newRef.StartRow || r0 > afEndRow {
					continue
				}
				r0 = max(r0, newRef.StartRow)
				r1 = min(r1, afEndRow)
				if r0 < newDataStartRow {
					colSortIncludesHeader = true
				}
				cond.Ref = xlsxFormatRangeRef(CellRange{StartRow: r0, StartCol: newRef.StartCol, EndRow: r1, EndCol: newRef.EndCol})
				keptConds = append(keptConds, cond)
				continue
			}
			c0, c1 := -1, -1
			if cr, ok := xlsxParseRangeRef(ref); ok {
				c0, c1 = cr.StartCol, cr.EndCol
			} else if _, cc, ok2 := xlsxParseCellRef(ref); ok2 {
				c0, c1 = cc, cc
			} else if colon := strings.IndexByte(ref, ':'); colon > 0 && strings.IndexByte(ref[colon+1:], ':') < 0 {
				if a, okA := xlsxColNameToIndexSkipDollar(ref[:colon]); okA {
					if b, okB := xlsxColNameToIndexSkipDollar(ref[colon+1:]); okB {
						c0, c1 = a, b
						if c0 > c1 {
							c0, c1 = c1, c0
						}
					}
				}
			} else if cc, ok3 := xlsxColNameToIndexSkipDollar(ref); ok3 {
				c0, c1 = cc, cc
			}
			if c0 < 0 || c1 < newRef.StartCol || c0 > newRef.EndCol {
				continue
			}
			c0 = max(c0, newRef.StartCol)
			c1 = min(c1, newRef.EndCol)
			cond.Ref = xlsxFormatRangeRef(CellRange{StartRow: newDataStartRow, StartCol: c0, EndRow: afEndRow, EndCol: c1})
			keptConds = append(keptConds, cond)
		}
		if ss.ColumnSort && colSortIncludesHeader {
			ss.Ref = afRef
		} else {
			ss.Ref = sortDataRef
		}
		ss.Conditions = keptConds
	}
	if tbl.AutoFilter != nil {
		tbl.AutoFilter.Ref = afRef
		if len(tbl.AutoFilter.FilterColumns) > 0 {
			keptFC := make([]SheetFilterColumn, 0, len(tbl.AutoFilter.FilterColumns))
			for _, fc := range tbl.AutoFilter.FilterColumns {
				newCID := oldRef.StartCol + fc.ColID - newRef.StartCol
				if newCID >= 0 && newCID < newCols {
					fc.ColID = newCID
					keptFC = append(keptFC, fc)
				}
			}
			tbl.AutoFilter.FilterColumns = keptFC
		}
		resizeSortState(tbl.AutoFilter.SortState)
	}
	resizeSortState(tbl.SortState)
	xlsxApplyTableFormulasAndHeaders(s, tbl)
	xlsxRecomputeSheetMaxBounds(s)
	return nil
}

// AddConditionalFormatting 向工作表追加一组条件格式规则
// 入参: cf 条件格式规则集合
func (s *Sheet) AddConditionalFormatting(cf ConditionalFormatting) {
	if s == nil || len(cf.Rules) == 0 {
		return
	}
	if len(cf.Ranges) == 0 && cf.RangeRef != "" {
		cf.Ranges = xlsxParseSqRef(cf.RangeRef)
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
	cell.ensureExtra().LinkURI = uri
	cell.ensureExtra().LinkTooltip = tooltip
	s.SetCell(row, col, cell)
}

// SetInternalLink 为指定单元格设置工作簿内部工作表位置跳转超链接
// 入参: row 零基行号, col 零基列号, location 内部位置引用, tooltip 悬停提示文本
func (s *Sheet) SetInternalLink(row, col int, location, tooltip string) {
	if s == nil || row < 0 || col < 0 {
		return
	}
	cell := s.Cell(row, col)
	cell.ensureExtra().LinkLocation = location
	cell.ensureExtra().LinkTooltip = tooltip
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
// 返回: Cell 读取到的单元格值, error 接收者为nil或引用格式非法错误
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

// CellValueByRef 按Excel单元格坐标引用(如"A1")读取单元格的格式化显示文本、原始值或公式文本
// 入参: ref A1格式单元格坐标引用, opts 可选读取配置（优先级Formula>Raw>显示文本）
// 返回: string 单元格文本值, error 接收者为nil或引用格式非法错误
func (s *Sheet) CellValueByRef(ref string, opts ...SheetReadOptions) (string, error) {
	cell, err := s.CellByRef(ref)
	if err != nil {
		return "", err
	}
	var cfg SheetReadOptions
	if len(opts) > 0 {
		cfg = opts[len(opts)-1]
	}
	return xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula), nil
}

// SetCellValueByRef 按Excel单元格坐标引用(如"A1")设置单元格Go原生值
// 入参: ref A1格式单元格坐标引用, val Go原生单元格值
// 返回: error 接收者为nil或引用格式非法错误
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
// 返回: error 接收者为nil或引用格式非法错误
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
// 返回: error 接收者为nil或引用格式非法错误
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
// 返回: error 接收者为nil、列号越界或宽度非法错误
func (s *Sheet) SetColWidthChars(col int, chars float64) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 {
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

// ClearCellValue 清空指定零基行列单元格的值、公式、富文本、内嵌图片与复选框，保留样式与超链接
// 入参: row 零基行号, col 零基列号
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) ClearCellValue(row, col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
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
	if existing.Style == nil && existing.linkURI() == "" && existing.linkLocation() == "" && existing.linkTooltip() == "" {
		delete(cols, col)
		if len(cols) == 0 {
			delete(s.Rows, row)
		}
		s.detachCellFormulaDeps(row, col, existing, false, -1)
		xlsxRemoveCalcChainCell(s, row, col)
		if s.wb != nil {
			s.wb.markCellDirty(s, row, col, xlsxCellHasFormula(existing))
		}
		return nil
	}
	cols[col] = xlsxCellWithLinks(Cell{Type: CellEmpty, Style: existing.Style}, existing)
	s.detachCellFormulaDeps(row, col, existing, false, -1)
	xlsxRemoveCalcChainCell(s, row, col)
	if s.wb != nil {
		s.wb.markCellDirty(s, row, col, xlsxCellHasFormula(existing))
	}
	return nil
}

// ClearCellValueByRef 清空指定引用单元格的值、公式、富文本、内嵌图片与复选框，保留样式与超链接
// 入参: ref A1格式单元格坐标引用
// 返回: error 接收者为nil或引用格式非法错误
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
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) ClearCellStyle(row, col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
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
	if cell.Extra != nil {
		cell.Extra.NumColor = nil
	}
	if (cell.Type == CellNumber || cell.Type == CellDate) && cell.Raw != "" {
		if fv, perr := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); perr == nil {
			cell.Type = CellNumber
			res := xlsxFormatNumberFull(fv, 0, "", s.isDate1904(), nil)
			cell.Text = res.text
		}
	} else if cell.Type == CellString && len(cell.richText()) == 0 && cell.Raw != "" {
		cell.Text = cell.Raw
	}
	cols[col] = cell
	return nil
}

// ClearCellStyleByRef 清空指定引用单元格的样式与条件色并刷新显示文本，保留单元格值、公式与超链接
// 入参: ref A1格式单元格坐标引用
// 返回: error 接收者为nil或引用格式非法错误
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

// GroupRows 将指定零基行区间设为大纲分组（层级递增封顶7级），collapsed为true时联动设置摘要行折叠态并隐藏组内行
// 入参: startRow 起始零基行号, endRow 结束零基行号, collapsed 是否折叠隐藏该组
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) GroupRows(startRow, endRow int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || endRow < 0 {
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
		s.RowOutlineLevels[r] = s.RowOutlineLevels[r] + 1
		if collapsed {
			s.HiddenRows[r] = true
		}
	}
	summaryBelow := s.OutlineSummaryBelow == nil || *s.OutlineSummaryBelow
	sumRow := -1
	if summaryBelow {
		if endRow < math.MaxInt {
			sumRow = endRow + 1
		}
	} else {
		sumRow = startRow - 1
	}
	if sumRow >= 0 {
		if collapsed {
			if s.CollapsedRows == nil {
				s.CollapsedRows = make(map[int]bool)
			}
			s.CollapsedRows[sumRow] = true
		} else {
			delete(s.CollapsedRows, sumRow)
		}
	}
	if endRow > s.MaxRow {
		s.MaxRow = endRow
	}
	return nil
}

// GroupCols 将指定零基列区间设为大纲分组（层级递增封顶7级），collapsed为true时联动设置摘要列折叠态并隐藏组内列
// 入参: startCol 起始零基列号, endCol 结束零基列号, collapsed 是否折叠隐藏该组
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) GroupCols(startCol, endCol int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startCol < 0 || endCol < 0 {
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
		s.materializeColRangeMetaAt(c)
		s.ColOutlineLevels[c] = s.ColOutlineLevels[c] + 1
		if collapsed {
			s.HiddenCols[c] = true
		}
	}
	summaryRight := s.OutlineSummaryRight == nil || *s.OutlineSummaryRight
	sumCol := -1
	if summaryRight {
		if endCol < math.MaxInt {
			sumCol = endCol + 1
		}
	} else {
		sumCol = startCol - 1
	}
	if sumCol >= 0 {
		s.materializeColRangeMetaAt(sumCol)
		if collapsed {
			if s.CollapsedCols == nil {
				s.CollapsedCols = make(map[int]bool)
			}
			s.CollapsedCols[sumCol] = true
		} else {
			delete(s.CollapsedCols, sumCol)
		}
	}
	if endCol > s.MaxCol {
		s.MaxCol = endCol
	}
	return nil
}

// AutoFitColWidth 基于真实字体度量、富文本与数字格式显示文本按可选配置自动计算并设置指定零基列的最佳列宽
// 入参: col 零基列号, opts 可选自动列宽配置选项（多次传入取末项）
// 返回: float64 实际设置后的列宽磅值, error 接收者为nil或列号越界错误
func (s *Sheet) AutoFitColWidth(col int, opts ...SheetAutoFitOptions) (float64, error) {
	if s == nil {
		return 0, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 {
		return 0, fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	var opt SheetAutoFitOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	ctx := xlsxNewAutoFitCtx(s, opt)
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
	if opt.IncludeMerged {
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
// 入参: opts 可选自动列宽配置选项（多次传入取末项）
// 返回: error 接收者为nil错误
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
			for c := max(0, m.StartCol); c <= m.EndCol; c++ {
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
			if c < 0 {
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
				for c := max(0, m.StartCol); c <= m.EndCol; c++ {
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
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) AutoFitRowHeight(row int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 {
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
		if s.colHiddenAt(c) {
			return 0
		}
		if w, _, _, hasW := s.colWidthAt(c); hasW && w > 0 {
			return w
		}
		return defW
	}
	colStyleAt := func(c int) *CellStyle {
		if cs := s.ColStyles[c]; cs != nil {
			return cs
		}
		for i := len(s.colStyleRanges) - 1; i >= 0; i-- {
			sr := s.colStyleRanges[i]
			if c >= sr.minCol && c <= sr.maxCol && sr.style != nil {
				return sr.style
			}
		}
		return nil
	}
	rowHeightAt := func(r int) float64 {
		if s.HiddenRows[r] || s.filterHiddenRows[r] {
			return 0
		}
		if h, ok := s.RowHeights[r]; ok && h > 0 {
			return h
		}
		return defH
	}
	estimateCellHeight := func(cr, cc, spanEndCol int, cell Cell) float64 {
		txt := cell.Text
		if txt == "" && cell.Type == CellString {
			txt = cell.Raw
		}
		if txt == "" && len(cell.richText()) == 0 {
			return 0
		}
		st := cell.Style
		if st == nil {
			st = s.RowStyles[cr]
		}
		if st == nil {
			st = colStyleAt(cc)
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
			rot = xlsxSanitizeTextRotation(st.TextRotation)
			indent = st.Indent
			hAlign = strings.ToLower(strings.TrimSpace(st.Align))
			if hAlign == "justify" || hAlign == "distributed" {
				wrap = true
			}
		}
		if spanEndCol == cc && hAlign == "centercontinuous" {
			rowCols := s.Rows[cr]
			for nc := cc + 1; nc <= s.MaxCol; nc++ {
				ncell := rowCols[nc]
				if ncell.Type != CellEmpty || ncell.formula() != "" || len(ncell.richText()) > 0 {
					break
				}
				nst := ncell.Style
				if nst == nil {
					nst = s.RowStyles[cr]
				}
				if nst == nil {
					nst = colStyleAt(nc)
				}
				if nst == nil || !strings.EqualFold(strings.TrimSpace(nst.Align), "centerContinuous") {
					break
				}
				spanEndCol = nc
			}
		}
		colW := 0.0
		for sc := cc; sc <= spanEndCol; sc++ {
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
		if len(cell.richText()) > 0 {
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
			for _, run := range cell.richText() {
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
		return cellH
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
			if cellH := estimateCellHeight(row, c, spanEndCol, cell); cellH > bestH {
				bestH = cellH
			}
		}
	}
	for _, m := range s.Merges {
		if m.EndRow <= m.StartRow || row < m.StartRow || row > m.EndRow {
			continue
		}
		master := s.Cell(m.StartRow, m.StartCol)
		needTotal := estimateCellHeight(m.StartRow, m.StartCol, m.EndCol, master)
		if needTotal <= 0 {
			continue
		}
		otherH := 0.0
		for mr := m.StartRow; mr <= m.EndRow; mr++ {
			if mr != row {
				otherH += rowHeightAt(mr)
			}
		}
		if rem := needTotal - otherH; rem > bestH {
			bestH = rem
		}
	}
	return s.SetRowHeight(row, math.Round(bestH*10)/10)
}

// AutoFitAllRows 遍历工作表已存在内容及合并单元格涉及的全部零基行并依次自动估算最佳行高
// 返回: error 接收者为nil或行高更新错误
func (s *Sheet) AutoFitAllRows() error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	rowSet := make(map[int]struct{}, len(s.Rows))
	for r, cols := range s.Rows {
		if r >= 0 && len(cols) > 0 {
			rowSet[r] = struct{}{}
		}
	}
	for _, m := range s.Merges {
		if m.StartRow >= 0 && m.EndRow >= m.StartRow {
			rowSet[m.EndRow] = struct{}{}
		}
	}
	if len(rowSet) == 0 {
		return nil
	}
	rows := make([]int, 0, len(rowSet))
	for r := range rowSet {
		rows = append(rows, r)
	}
	sort.Ints(rows)
	for _, r := range rows {
		if err := s.AutoFitRowHeight(r); err != nil {
			return err
		}
	}
	return nil
}

// ClearCell 清除指定零基行列单元格的内容与样式并在行变空时回收行映射
// 入参: row 零基行号, col 零基列号
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) ClearCell(row, col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if s.Rows == nil {
		return nil
	}
	cols, ok := s.Rows[row]
	if !ok {
		return nil
	}
	if existing, existed := cols[col]; existed {
		delete(cols, col)
		if len(cols) == 0 {
			delete(s.Rows, row)
		}
		s.detachCellFormulaDeps(row, col, existing, false, -1)
		xlsxRemoveCalcChainCell(s, row, col)
		if s.wb != nil {
			s.wb.markCellDirty(s, row, col, xlsxCellHasFormula(existing))
		}
	}
	return nil
}

// ClearCellByRef 清除指定引用单元格的内容与样式并在行变空时回收行映射
// 入参: ref A1格式单元格坐标引用
// 返回: error 接收者为nil或引用格式非法错误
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
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) UnmergeCells(startRow, startCol, endRow, endCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 {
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
	if len(kept) != len(s.Merges) && s.wb != nil {
		s.wb.markFullDirty()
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

// AddComment 设置单元格批注：传统批注同格已存在时原地覆写，现代对话式批注同格同非空ID原地更新否则追加
// 入参: c 单元格批注定义
func (s *Sheet) AddComment(c SheetComment) {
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
	if cell.Extra != nil {
		cell.Extra.LinkURI = ""
	}
	if cell.Extra != nil {
		cell.Extra.LinkLocation = ""
	}
	if cell.Extra != nil {
		cell.Extra.LinkTooltip = ""
	}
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

// AddDataValidation 向工作表追加单元格数据验证规则并同步补全RangeRef与Ranges
// 入参: dv 数据验证规则
func (s *Sheet) AddDataValidation(dv DataValidation) {
	if s == nil {
		return
	}
	cp := xlsxCloneDataValidation(dv)
	if len(cp.Ranges) == 0 && cp.RangeRef != "" {
		cp.Ranges = xlsxParseSqRef(cp.RangeRef)
	} else if cp.RangeRef == "" && len(cp.Ranges) > 0 {
		parts := make([]string, len(cp.Ranges))
		for i, r := range cp.Ranges {
			parts[i] = xlsxFormatRangeRef(r)
		}
		cp.RangeRef = strings.Join(parts, " ")
	}
	s.DataValidations = append(s.DataValidations, cp)
}

// SetProtection 设置工作表保护配置（提供明文Password时自动派生SHA-512保护哈希）
// 入参: prot 工作表保护配置
// 返回: error 接收者为nil或保护口令哈希派生错误
func (s *Sheet) SetProtection(prot SheetProtection) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	if err != nil {
		return err
	}
	cp.Hash = ph
	if prot.SelectLockedCells != nil {
		v := *prot.SelectLockedCells
		cp.SelectLockedCells = &v
	}
	if prot.SelectUnlockedCells != nil {
		v := *prot.SelectUnlockedCells
		cp.SelectUnlockedCells = &v
	}
	s.Protection = &cp
	return nil
}

// VerifyProtectionPassword 校验给定明文口令是否匹配工作表保护哈希
// 入参: pw 待校验明文口令字节切片
// 返回: bool 口令是否匹配
func (s *Sheet) VerifyProtectionPassword(pw []byte) bool {
	ok, err := s.VerifyProtectionPasswordContext(context.Background(), pw)
	return err == nil && ok
}

// VerifyProtectionPasswordContext 携带上下文校验给定明文口令是否匹配工作表保护哈希
// 入参: ctx 取消上下文，nil采用Background, pw 待校验明文口令字节切片
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (s *Sheet) VerifyProtectionPasswordContext(ctx context.Context, pw []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if s == nil || s.Protection == nil {
		return false, nil
	}
	ok, err := s.Protection.VerifyPasswordContext(ctx, pw)
	if err != nil || ok {
		return ok, err
	}
	return len(s.Protection.Hash.Hash) == 0 && s.Protection.Hash.LegacyXOR == 0 && len(s.Protection.Password) > 0 && subtle.ConstantTimeCompare(s.Protection.Password, pw) == 1, nil
}

// ReplyComment 向指定零基行列单元格的对话式批注追加一条回复条目
// 入参: row 零基行号, col 零基列号, parentID 父批注ID（为空时自动挂载该格首条对话式批注）, author 回复作者名称, text 回复正文
// 返回: SheetComment 新创建的回复批注条目, error 接收者为nil、坐标越界、未找到父批注或内容为空错误
func (s *Sheet) ReplyComment(row, col int, parentID, author, text string) (SheetComment, error) {
	if s == nil {
		return SheetComment{}, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return SheetComment{}, fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if strings.TrimSpace(text) == "" {
		return SheetComment{}, fmt.Errorf("%w: comment reply text", ErrInvalidArgument)
	}
	usedIDs, maxSeq := xlsxCollectUsedCommentIDs(s)
	rootID := strings.TrimSpace(parentID)
	foundRoot := false
	for i := range s.Comments {
		cm := &s.Comments[i]
		if cm.Row != row || cm.Col != col {
			continue
		}
		if rootID != "" {
			if cm.ID == rootID {
				cm.Threaded = true
				foundRoot = true
				break
			}
		} else if cm.ParentID == "" {
			if cm.ID == "" {
				cm.ID = xlsxAllocUniqueCommentID("{30000000-0000-0000-0000-", usedIDs, &maxSeq)
			}
			cm.Threaded = true
			rootID = cm.ID
			foundRoot = true
			break
		}
	}
	if !foundRoot {
		return SheetComment{}, fmt.Errorf("%w: parent comment at (%d,%d)", ErrNotFound, row, col)
	}
	replyID := xlsxAllocUniqueCommentID("{30000000-0000-0000-0001-", usedIDs, &maxSeq)
	if author == "" {
		author = "User"
	}
	reply := SheetComment{
		Row:      row,
		Col:      col,
		Author:   author,
		Text:     text,
		Threaded: true,
		ID:       replyID,
		ParentID: rootID,
		Date:     time.Now().UTC().Format("2006-01-02T15:04:05.00"),
	}
	s.Comments = append(s.Comments, reply)
	return reply, nil
}

// ResolveComment 设置指定零基行列单元格对话式批注的已解决状态（commentID为空时作用于该格根对话式批注）
// 入参: row 零基行号, col 零基列号, commentID 目标批注ID（可为空）, resolved 是否标记为已解决
// 返回: error 接收者为nil、坐标越界或未找到批注错误
func (s *Sheet) ResolveComment(row, col int, commentID string, resolved bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	targetID := strings.TrimSpace(commentID)
	matched := false
	for i := range s.Comments {
		cm := &s.Comments[i]
		if cm.Row != row || cm.Col != col {
			continue
		}
		if targetID != "" {
			if cm.ID == targetID {
				cm.Threaded = true
				cm.Done = resolved
				matched = true
				break
			}
		} else if cm.ParentID == "" {
			cm.Threaded = true
			cm.Done = resolved
			matched = true
			break
		}
	}
	if !matched {
		return fmt.Errorf("%w: comment at (%d,%d)", ErrNotFound, row, col)
	}
	return nil
}

// AddSlicer 向工作表追加切片器控件定义
// 入参: sl 切片器定义
// 返回: error 接收者为nil错误
func (s *Sheet) AddSlicer(sl SheetSlicer) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	cp := sl
	if sl.ShowCaption != nil {
		v := *sl.ShowCaption
		cp.ShowCaption = &v
	}
	cp.PivotNames = append([]string(nil), sl.PivotNames...)
	cp.Items = append([]SheetSlicerItem(nil), sl.Items...)
	if cp.Name == "" {
		cp.Name = "Slicer_" + strconv.Itoa(len(s.Slicers)+1)
	}
	s.Slicers = append(s.Slicers, cp)
	return nil
}

// DeleteSlicer 按名称删除工作表中的切片器（大小写不敏感）
// 入参: name 切片器名称
// 返回: error 接收者为nil、非法名称或未找到错误
func (s *Sheet) DeleteSlicer(name string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("%w: slicer name", ErrInvalidArgument)
	}
	for i := range s.Slicers {
		if strings.EqualFold(s.Slicers[i].Name, name) {
			s.Slicers = append(s.Slicers[:i], s.Slicers[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: slicer %q", ErrNotFound, name)
}

// AddTimeline 向工作表追加日程表控件定义
// 入参: tl 日程表定义
// 返回: error 接收者为nil错误
func (s *Sheet) AddTimeline(tl SheetTimeline) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	cp := tl
	if tl.ShowHeader != nil {
		v := *tl.ShowHeader
		cp.ShowHeader = &v
	}
	if tl.ShowSelectionLabel != nil {
		v := *tl.ShowSelectionLabel
		cp.ShowSelectionLabel = &v
	}
	if tl.ShowTimeLevel != nil {
		v := *tl.ShowTimeLevel
		cp.ShowTimeLevel = &v
	}
	if tl.ShowHorizontalScrollbar != nil {
		v := *tl.ShowHorizontalScrollbar
		cp.ShowHorizontalScrollbar = &v
	}
	cp.PivotNames = append([]string(nil), tl.PivotNames...)
	if cp.Name == "" {
		cp.Name = "Timeline_" + strconv.Itoa(len(s.Timelines)+1)
	}
	s.Timelines = append(s.Timelines, cp)
	return nil
}

// DeleteTimeline 按名称删除工作表中的日程表控件（大小写不敏感）
// 入参: name 日程表名称
// 返回: error 接收者为nil、非法名称或未找到错误
func (s *Sheet) DeleteTimeline(name string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("%w: timeline name", ErrInvalidArgument)
	}
	for i := range s.Timelines {
		if strings.EqualFold(s.Timelines[i].Name, name) {
			s.Timelines = append(s.Timelines[:i], s.Timelines[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: timeline %q", ErrNotFound, name)
}

// AddFormControl 向工作表追加传统表单控件定义
// 入参: fc 表单控件定义
// 返回: error 接收者为nil错误
func (s *Sheet) AddFormControl(fc SheetFormControl) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	cp := fc
	if fc.PrintObject != nil {
		v := *fc.PrintObject
		cp.PrintObject = &v
	}
	if cp.Name == "" {
		cp.Name = "Control " + strconv.Itoa(len(s.FormControls)+1)
	}
	s.FormControls = append(s.FormControls, cp)
	return nil
}

// DeleteFormControl 按零基索引删除工作表中的表单控件
// 入参: index 表单控件零基索引
// 返回: error 接收者为nil或索引越界错误
func (s *Sheet) DeleteFormControl(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.FormControls) {
		return fmt.Errorf("%w: form control index %d", ErrOutOfRange, index)
	}
	s.FormControls = append(s.FormControls[:index], s.FormControls[index+1:]...)
	return nil
}

// AddProtectedRange 向工作表追加允许编辑区域配置（提供明文Password时自动派生SHA-512口令哈希）
// 入参: pr 允许编辑区域配置
// 返回: error 接收者为nil或非法区域错误
func (s *Sheet) AddProtectedRange(pr SheetProtectedRange) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	cp := pr
	cp.Ranges = append([]CellRange(nil), pr.Ranges...)
	if len(cp.Ranges) == 0 && cp.RangeRef != "" {
		cp.Ranges = xlsxParseSqRef(cp.RangeRef)
	} else if cp.RangeRef == "" && len(cp.Ranges) > 0 {
		parts := make([]string, len(cp.Ranges))
		for i, rg := range cp.Ranges {
			parts[i] = xlsxFormatRangeRef(rg)
		}
		cp.RangeRef = strings.Join(parts, " ")
	}
	if strings.TrimSpace(cp.RangeRef) == "" {
		return fmt.Errorf("%w: protected range rangeRef", ErrInvalidArgument)
	}
	if cp.Name == "" {
		cp.Name = "Range" + strconv.Itoa(len(s.ProtectedRanges)+1)
	}
	cp.Password = bytes.Clone(pr.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(pr.Hash))
	if err != nil {
		return err
	}
	cp.Hash = ph
	s.ProtectedRanges = append(s.ProtectedRanges, cp)
	return nil
}

// DeleteProtectedRange 按名称删除工作表中的允许编辑区域（大小写不敏感）
// 入参: name 允许编辑区域名称
// 返回: error 接收者为nil、非法名称或未找到错误
func (s *Sheet) DeleteProtectedRange(name string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("%w: protected range name", ErrInvalidArgument)
	}
	for i := range s.ProtectedRanges {
		if strings.EqualFold(s.ProtectedRanges[i].Name, name) {
			s.ProtectedRanges = append(s.ProtectedRanges[:i], s.ProtectedRanges[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: protected range %q", ErrNotFound, name)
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
// 返回: error 接收者为nil或索引越界错误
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
// 返回: error 接收者为nil或索引越界错误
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

// DeleteTable 按结构化表格名称删除工作表中的ListObject定义
// 入参: name 结构化表格名称
// 返回: error 接收者为nil或未找到错误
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
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// DeleteDataValidation 按零基索引删除工作表中的数据验证规则
// 入参: index 数据验证规则零基索引
// 返回: error 接收者为nil或索引越界错误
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
// 返回: error 接收者为nil或索引越界错误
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

// shiftAxisMetadata 统一执行行或列插入与删除的单元格、尺寸、样式、合并、批注、公式（含跨表联动）、定义名称、图表、透视表、切片器、日程表、表单控件、忽略错误、窗格、验证、表格、迷你图与绘图锚点全联动平移
// 入参: isRow 是否沿行轴平移, at 变更起始零基位置, delta 偏移行数或列数（正增负删）
func (s *Sheet) shiftAxisMetadata(isRow bool, at, delta int) {
	if s == nil || at < 0 || delta == 0 {
		return
	}
	s.invalidateSharedIndex()
	origMaxR, origMaxC := xlsxSheetDataBounds(s)
	rewriteCtx := xlsxBuildRefRewriteCtx(s.wb, s, origMaxR, origMaxC, true)
	targetName := s.Name
	delEnd := at - delta - 1
	shiftKey := func(k int) (int, bool) {
		if delta > 0 {
			if k >= at {
				if k > math.MaxInt-delta {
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
		return xlsxAdjustFormulaForInsertDeleteSheetWithCtx(loc, curSheet, targetName, isRow, at, delta, rewriteCtx)
	}
	shiftDataTableInput := func(ref, curSheet string, delFlag *bool) (string, bool) {
		if ref == "" {
			return "", false
		}
		adj := xlsxAdjustFormulaForInsertDeleteSheetWithCtx(ref, curSheet, targetName, isRow, at, delta, rewriteCtx)
		if strings.Contains(adj, "#REF!") {
			*delFlag = true
			return "", true
		}
		if adj != ref {
			return adj, true
		}
		return ref, false
	}
	selfMasters := xlsxCollectSharedFormulaMasters(s)
	shiftCellFormulaMeta := func(origR, origC int, cell *Cell) {
		resolved, wasShared := xlsxResolveSharedCellFormula(selfMasters, origR, origC, *cell)
		if resolved != "" {
			cell.ensureExtra().Formula = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(resolved, targetName, targetName, isRow, at, delta, rewriteCtx)
			if wasShared {
				if cell.Extra != nil {
					cell.Extra.FormulaType = ""
				}
				if cell.Extra != nil {
					cell.Extra.FormulaRef = ""
				}
				if cell.Extra != nil {
					cell.Extra.FormulaSharedIndex = -1
				}
				if cell.Extra != nil {
					cell.Extra.sharedShiftedFormula = ""
				}
			}
		}
		if cell.linkLocation() != "" {
			cell.ensureExtra().LinkLocation = shiftLinkLoc(cell.linkLocation(), targetName)
		}
		if cell.dataTableR1() != "" {
			if nr1, ok1 := shiftDataTableInput(cell.dataTableR1(), targetName, &cell.ensureExtra().DataTableDel1); ok1 {
				cell.ensureExtra().DataTableR1 = nr1
			}
		}
		if cell.dataTableR2() != "" {
			if nr2, ok2 := shiftDataTableInput(cell.dataTableR2(), targetName, &cell.ensureExtra().DataTableDel2); ok2 {
				cell.ensureExtra().DataTableR2 = nr2
			}
		}
		if cell.spillRef() != "" {
			if cell.Extra != nil {
				cell.Extra.SpillRef = ""
			}
			if cell.DynamicArray {
				if cell.Extra != nil {
					cell.Extra.FormulaRef = ""
				}
			}
		} else if cell.formulaRef() != "" {
			if m, ok := xlsxParseRangeRef(cell.formulaRef()); ok {
				if adj, valid := xlsxAdjustCellRange(m, isRow, at, delta); valid {
					cell.ensureExtra().FormulaRef = xlsxFormatRangeRef(adj)
				} else {
					if cell.Extra != nil {
						cell.Extra.FormulaRef = ""
					}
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
		if len(s.filterHiddenRows) > 0 {
			nm := make(map[int]bool, len(s.filterHiddenRows))
			for r, v := range s.filterHiddenRows {
				if nr, ok := shiftKey(r); ok {
					nm[nr] = v
				}
			}
			s.filterHiddenRows = nm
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
				if nid, ok := shiftKey(b.ID); ok && nid > 0 {
					b.ID = nid
					kept = append(kept, b)
				}
			}
			s.RowBreaks = kept
		}
		if len(s.ColBreaks) > 0 {
			kept := s.ColBreaks[:0]
			for _, b := range s.ColBreaks {
				if b.Min > 0 || (b.hasMax && b.Max < xlsxMaxRowIdx) {
					hi := b.Max
					if !b.hasMax && hi <= 0 {
						hi = max(s.MaxRow, xlsxMaxRowIdx)
					}
					if n0, n1, valid := xlsxAdjustAxisRangeForInsertDelete(b.Min, hi, at, delta, math.MaxInt); valid {
						b.Min = n0
						b.Max = n1
						kept = append(kept, b)
					}
				} else {
					kept = append(kept, b)
				}
			}
			s.ColBreaks = kept
		}
		if rStart, rEnd, ok := xlsxParseRepeatRows(s.PageSetup.RepeatRows); ok {
			if r0, r1, valid := xlsxAdjustAxisRangeForInsertDelete(rStart, rEnd, at, delta, math.MaxInt); valid {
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
				c0, c1, valid := xlsxAdjustAxisRangeForInsertDelete(sr.minCol, sr.maxCol, at, delta, math.MaxInt)
				if valid {
					sr.minCol, sr.maxCol = c0, c1
					kept = append(kept, sr)
				}
			}
			s.colStyleRanges = kept
		}
		if len(s.colRangeMetas) > 0 {
			kept := s.colRangeMetas[:0]
			for _, rm := range s.colRangeMetas {
				c0, c1, valid := xlsxAdjustAxisRangeForInsertDelete(rm.minCol, rm.maxCol, at, delta, math.MaxInt)
				if valid {
					rm.minCol, rm.maxCol = c0, c1
					kept = append(kept, rm)
				}
			}
			s.colRangeMetas = kept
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
				if nid, ok := shiftKey(b.ID); ok && nid > 0 {
					b.ID = nid
					kept = append(kept, b)
				}
			}
			s.ColBreaks = kept
		}
		if len(s.RowBreaks) > 0 {
			kept := s.RowBreaks[:0]
			for _, b := range s.RowBreaks {
				if b.Min > 0 || (b.hasMax && b.Max < xlsxMaxColIdx) {
					hi := b.Max
					if !b.hasMax && hi <= 0 {
						hi = max(s.MaxCol, xlsxMaxColIdx)
					}
					if n0, n1, valid := xlsxAdjustAxisRangeForInsertDelete(b.Min, hi, at, delta, math.MaxInt); valid {
						b.Min = n0
						b.Max = n1
						kept = append(kept, b)
					}
				} else {
					kept = append(kept, b)
				}
			}
			s.RowBreaks = kept
		}
		if cStart, cEnd, ok := xlsxParseRepeatCols(s.PageSetup.RepeatCols); ok {
			if c0, c1, valid := xlsxAdjustAxisRangeForInsertDelete(cStart, cEnd, at, delta, math.MaxInt); valid {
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
			sq, rngs, ok := xlsxAdjustSqRef(cf.RangeRef, cf.Ranges, isRow, at, delta)
			if !ok {
				continue
			}
			cf.RangeRef = sq
			cf.Ranges = rngs
			for ri := range cf.Rules {
				for fi := range cf.Rules[ri].Formulas {
					cf.Rules[ri].Formulas[fi] = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(cf.Rules[ri].Formulas[fi], targetName, targetName, isRow, at, delta, rewriteCtx)
				}
				for vi := range cf.Rules[ri].Values {
					if strings.EqualFold(cf.Rules[ri].Values[vi].Type, "formula") && cf.Rules[ri].Values[vi].Value != "" {
						cf.Rules[ri].Values[vi].Value = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(cf.Rules[ri].Values[vi].Value, targetName, targetName, isRow, at, delta, rewriteCtx)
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
			sq, rngs, ok := xlsxAdjustSqRef(dv.RangeRef, dv.Ranges, isRow, at, delta)
			if !ok {
				continue
			}
			dv.RangeRef = sq
			dv.Ranges = rngs
			if dv.Formula1 != "" {
				dv.Formula1 = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(dv.Formula1, targetName, targetName, isRow, at, delta, rewriteCtx)
			}
			if dv.Formula2 != "" {
				dv.Formula2 = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(dv.Formula2, targetName, targetName, isRow, at, delta, rewriteCtx)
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
						insDef := make([]SheetTableColumn, delta)
						for ii := 0; ii < delta; ii++ {
							insDef[ii] = SheetTableColumn{Name: "Column" + strconv.Itoa(len(tbl.Columns)+ii+1)}
						}
						tbl.Columns = append(tbl.Columns[:rel], append(insDef, tbl.Columns[rel:]...)...)
					}
				} else if delta < 0 {
					var newCols []SheetTableColumn
					for c := oldStart; c <= oldEnd; c++ {
						if c >= at && c <= delEnd {
							continue
						}
						rel := c - oldStart
						if rel < len(tbl.Columns) {
							newCols = append(newCols, tbl.Columns[rel])
						}
					}
					if len(tbl.Columns) > 0 {
						tbl.Columns = newCols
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
	if s.SortState != nil {
		if s.SortState.Ref != "" {
			if nr, ok2 := xlsxAdjustRangeRefText(s.SortState.Ref, isRow, at, delta); ok2 {
				s.SortState.Ref = nr
			} else {
				s.SortState = nil
			}
		}
		if s.SortState != nil && len(s.SortState.Conditions) > 0 {
			keptConds := s.SortState.Conditions[:0]
			for _, cond := range s.SortState.Conditions {
				if cond.Ref != "" {
					nr, ok2 := xlsxAdjustRangeRefText(cond.Ref, isRow, at, delta)
					if !ok2 {
						continue
					}
					cond.Ref = nr
				}
				keptConds = append(keptConds, cond)
			}
			s.SortState.Conditions = keptConds
		}
	}
	if len(s.rangeHyperlinks) > 0 {
		keptHL := s.rangeHyperlinks[:0]
		for _, rhl := range s.rangeHyperlinks {
			adj, valid := xlsxAdjustCellRange(rhl.rng, isRow, at, delta)
			if !valid {
				continue
			}
			rhl.rng = adj
			if rhl.location != "" {
				rhl.location = shiftLinkLoc(rhl.location, targetName)
			}
			keptHL = append(keptHL, rhl)
		}
		s.rangeHyperlinks = keptHL
	}
	if len(s.CollabViews) > 0 {
		adjustViewSort := func(ss *SheetSortState) (*SheetSortState, bool) {
			if ss == nil {
				return nil, false
			}
			changed := false
			if ss.Ref != "" {
				nr, ok2 := xlsxAdjustRangeRefText(ss.Ref, isRow, at, delta)
				if !ok2 {
					return nil, true
				}
				if nr != ss.Ref {
					ss.Ref = nr
					changed = true
				}
			}
			if len(ss.Conditions) > 0 {
				keptConds := ss.Conditions[:0]
				for _, cond := range ss.Conditions {
					if cond.Ref != "" {
						nr, ok2 := xlsxAdjustRangeRefText(cond.Ref, isRow, at, delta)
						if !ok2 {
							changed = true
							continue
						}
						if nr != cond.Ref {
							cond.Ref = nr
							changed = true
						}
					}
					keptConds = append(keptConds, cond)
				}
				ss.Conditions = keptConds
			}
			return ss, changed
		}
		adjustViewFilter := func(af *SheetAutoFilter) (*SheetAutoFilter, bool) {
			if af == nil || af.Ref == "" {
				return af, false
			}
			oldM, okM := xlsxParseRangeRef(af.Ref)
			if !okM {
				return af, false
			}
			newM, valid := xlsxAdjustCellRange(oldM, isRow, at, delta)
			if !valid {
				return nil, true
			}
			changed := false
			newRef := xlsxFormatRangeRef(newM)
			if newRef != af.Ref {
				af.Ref = newRef
				changed = true
			}
			if !isRow && len(af.FilterColumns) > 0 {
				keptFC := af.FilterColumns[:0]
				for _, fc := range af.FilterColumns {
					absCol := oldM.StartCol + fc.ColID
					if newAbs, okC := shiftKey(absCol); okC && newAbs >= newM.StartCol && newAbs <= newM.EndCol {
						newColID := newAbs - newM.StartCol
						if newColID != fc.ColID {
							fc.ColID = newColID
							changed = true
						}
						keptFC = append(keptFC, fc)
					} else {
						changed = true
					}
				}
				af.FilterColumns = keptFC
			}
			var ssChanged bool
			af.SortState, ssChanged = adjustViewSort(af.SortState)
			if ssChanged {
				changed = true
			}
			return af, changed
		}
		for i := range s.CollabViews {
			var afChanged, ssChanged bool
			s.CollabViews[i].AutoFilter, afChanged = adjustViewFilter(s.CollabViews[i].AutoFilter)
			s.CollabViews[i].SortState, ssChanged = adjustViewSort(s.CollabViews[i].SortState)
			if afChanged || ssChanged {
				s.CollabViews[i].RawXML = nil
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
			s.FormControls[i].LinkedCell = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(s.FormControls[i].LinkedCell, targetName, targetName, isRow, at, delta, rewriteCtx)
		}
		if s.FormControls[i].InputRange != "" {
			s.FormControls[i].InputRange = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(s.FormControls[i].InputRange, targetName, targetName, isRow, at, delta, rewriteCtx)
		}
	}
	if len(s.ProtectedRanges) > 0 {
		keptPR := s.ProtectedRanges[:0]
		for _, pr := range s.ProtectedRanges {
			if sq, rngs, ok := xlsxAdjustSqRef(pr.RangeRef, pr.Ranges, isRow, at, delta); ok {
				pr.RangeRef = sq
				pr.Ranges = rngs
				keptPR = append(keptPR, pr)
			}
		}
		s.ProtectedRanges = keptPR
	}
	if len(s.Scenarios) > 0 || s.ScenariosRangeRef != "" {
		if s.ScenariosRangeRef != "" {
			if sq, _, ok := xlsxAdjustSqRef(s.ScenariosRangeRef, nil, isRow, at, delta); ok {
				s.ScenariosRangeRef = sq
			} else {
				s.ScenariosRangeRef = ""
			}
		}
		for si := range s.Scenarios {
			keptIC := s.Scenarios[si].InputCells[:0]
			for _, ic := range s.Scenarios[si].InputCells {
				if r, c, ok := xlsxParseCellRef(ic.Ref); ok {
					if isRow {
						if nr, ok2 := shiftKey(r); ok2 {
							ic.Ref = xlsxFormatCellRef(nr, c)
							keptIC = append(keptIC, ic)
						}
					} else {
						if nc, ok2 := shiftKey(c); ok2 {
							ic.Ref = xlsxFormatCellRef(r, nc)
							keptIC = append(keptIC, ic)
						}
					}
				} else {
					keptIC = append(keptIC, ic)
				}
			}
			s.Scenarios[si].InputCells = keptIC
		}
	}
	if len(s.IgnoredErrors) > 0 {
		keptIE := s.IgnoredErrors[:0]
		for _, ie := range s.IgnoredErrors {
			if sq, _, ok := xlsxAdjustSqRef(ie.RangeRef, nil, isRow, at, delta); ok {
				ie.RangeRef = sq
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
		ch := s.Charts[i].Chart
		if ch == nil {
			continue
		}
		chartChanged := false
		adjFn := func(expr string) string {
			upd := xlsxAdjustFormulaForInsertDeleteSheetWithCtx(expr, targetName, targetName, isRow, at, delta, rewriteCtx)
			if upd != expr {
				chartChanged = true
			}
			return upd
		}
		if ch.TitleFormula != "" {
			ch.TitleFormula = adjFn(ch.TitleFormula)
		}
		for j := range ch.Series {
			xlsxRewriteChartSeriesFormulas(&ch.Series[j], adjFn)
		}
		if chartChanged {
			if len(ch.Series) > 0 {
				ch.RawXML = nil
				ch.hasOrigFingerprint = false
				ch.hasOrigSeriesFingerprint = false
			} else if len(ch.RawXML) > 0 {
				ch.RawXML, _ = xlsxRewriteRawChartFormulaXML(ch.RawXML, adjFn)
			}
		} else if len(ch.RawXML) > 0 {
			if upd, ok := xlsxRewriteRawChartFormulaXML(ch.RawXML, adjFn); ok {
				if len(ch.Series) > 0 {
					ch.RawXML = nil
					ch.hasOrigFingerprint = false
					ch.hasOrigSeriesFingerprint = false
				} else {
					ch.RawXML = upd
				}
			}
		}
	}
	for i := range s.drawings {
		xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.drawings[i].fromCol, &s.drawings[i].fromRow, &s.drawings[i].toCol, &s.drawings[i].toRow, s.drawings[i].anchorMode == 1, s.drawings[i].anchorMode == 2)
	}
	for i := range s.OLEObjects {
		if s.OLEObjects[i].HasAnchor {
			xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.OLEObjects[i].FromCol, &s.OLEObjects[i].FromRow, &s.OLEObjects[i].ToCol, &s.OLEObjects[i].ToRow, false, false)
		}
	}
	for i := range s.ActiveXControls {
		if s.ActiveXControls[i].HasAnchor {
			xlsxAdjustAnchorForInsertDelete(isRow, at, delta, &s.ActiveXControls[i].FromCol, &s.ActiveXControls[i].FromRow, &s.ActiveXControls[i].ToCol, &s.ActiveXControls[i].ToRow, false, false)
		}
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
				sp.Formula = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(sp.Formula, targetName, targetName, isRow, at, delta, rewriteCtx)
			}
			keptSP = append(keptSP, sp)
		}
		s.SparklineGroups[gi].Sparklines = keptSP
		if s.SparklineGroups[gi].DateAxisFormula != "" {
			s.SparklineGroups[gi].DateAxisFormula = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(s.SparklineGroups[gi].DateAxisFormula, targetName, targetName, isRow, at, delta, rewriteCtx)
		}
	}
	if s.wb != nil && targetName != "" {
		s.wb.markFullDirty()
		for i := range s.wb.DefinedNames {
			if s.wb.DefinedNames[i].Formula != "" {
				curCtx := ""
				if s.wb.DefinedNames[i].HasLocalSheetID && s.wb.DefinedNames[i].LocalSheetID >= 0 && s.wb.DefinedNames[i].LocalSheetID < len(s.wb.Sheets) && s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID] != nil {
					curCtx = s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID].Name
				}
				s.wb.DefinedNames[i].Formula = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(s.wb.DefinedNames[i].Formula, curCtx, targetName, isRow, at, delta, rewriteCtx)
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
						nf := xlsxAdjustFormulaForInsertDeleteSheetWithCtx(resolved, oName, targetName, isRow, at, delta, rewriteCtx)
						if nf != resolved {
							cell.ensureExtra().Formula = nf
							if wasShared {
								if cell.Extra != nil {
									cell.Extra.FormulaType = ""
								}
								if cell.Extra != nil {
									cell.Extra.FormulaRef = ""
								}
								if cell.Extra != nil {
									cell.Extra.FormulaSharedIndex = -1
								}
								if cell.Extra != nil {
									cell.Extra.sharedShiftedFormula = ""
								}
							}
							changed = true
						}
					}
					if cell.linkLocation() != "" {
						nl := shiftLinkLoc(cell.linkLocation(), oName)
						if nl != cell.linkLocation() {
							cell.ensureExtra().LinkLocation = nl
							changed = true
						}
					}
					if cell.dataTableR1() != "" {
						if nr1, ok1 := shiftDataTableInput(cell.dataTableR1(), oName, &cell.ensureExtra().DataTableDel1); ok1 {
							cell.ensureExtra().DataTableR1 = nr1
							changed = true
						}
					}
					if cell.dataTableR2() != "" {
						if nr2, ok2 := shiftDataTableInput(cell.dataTableR2(), oName, &cell.ensureExtra().DataTableDel2); ok2 {
							cell.ensureExtra().DataTableR2 = nr2
							changed = true
						}
					}
					if changed {
						cols[c] = cell
					}
				}
			}
			for hi := range other.rangeHyperlinks {
				if other.rangeHyperlinks[hi].location != "" {
					other.rangeHyperlinks[hi].location = shiftLinkLoc(other.rangeHyperlinks[hi].location, oName)
				}
			}
			for fci := range other.FormControls {
				if other.FormControls[fci].LinkedCell != "" {
					other.FormControls[fci].LinkedCell = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.FormControls[fci].LinkedCell, oName, targetName, isRow, at, delta, rewriteCtx)
				}
				if other.FormControls[fci].InputRange != "" {
					other.FormControls[fci].InputRange = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.FormControls[fci].InputRange, oName, targetName, isRow, at, delta, rewriteCtx)
				}
			}
			for ci := range other.ConditionalFormats {
				for ri := range other.ConditionalFormats[ci].Rules {
					for fi := range other.ConditionalFormats[ci].Rules[ri].Formulas {
						other.ConditionalFormats[ci].Rules[ri].Formulas[fi] = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.ConditionalFormats[ci].Rules[ri].Formulas[fi], oName, targetName, isRow, at, delta, rewriteCtx)
					}
					for vi := range other.ConditionalFormats[ci].Rules[ri].Values {
						if strings.EqualFold(other.ConditionalFormats[ci].Rules[ri].Values[vi].Type, "formula") && other.ConditionalFormats[ci].Rules[ri].Values[vi].Value != "" {
							other.ConditionalFormats[ci].Rules[ri].Values[vi].Value = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.ConditionalFormats[ci].Rules[ri].Values[vi].Value, oName, targetName, isRow, at, delta, rewriteCtx)
						}
					}
				}
			}
			for di := range other.DataValidations {
				if other.DataValidations[di].Formula1 != "" {
					other.DataValidations[di].Formula1 = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.DataValidations[di].Formula1, oName, targetName, isRow, at, delta, rewriteCtx)
				}
				if other.DataValidations[di].Formula2 != "" {
					other.DataValidations[di].Formula2 = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.DataValidations[di].Formula2, oName, targetName, isRow, at, delta, rewriteCtx)
				}
			}
			for gi := range other.SparklineGroups {
				for si := range other.SparklineGroups[gi].Sparklines {
					if other.SparklineGroups[gi].Sparklines[si].Formula != "" {
						other.SparklineGroups[gi].Sparklines[si].Formula = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.SparklineGroups[gi].Sparklines[si].Formula, oName, targetName, isRow, at, delta, rewriteCtx)
					}
				}
				if other.SparklineGroups[gi].DateAxisFormula != "" {
					other.SparklineGroups[gi].DateAxisFormula = xlsxAdjustFormulaForInsertDeleteSheetWithCtx(other.SparklineGroups[gi].DateAxisFormula, oName, targetName, isRow, at, delta, rewriteCtx)
				}
			}
			for chi := range other.Charts {
				ch := other.Charts[chi].Chart
				if ch == nil {
					continue
				}
				chartChanged := false
				adjFn := func(expr string) string {
					upd := xlsxAdjustFormulaForInsertDeleteSheetWithCtx(expr, oName, targetName, isRow, at, delta, rewriteCtx)
					if upd != expr {
						chartChanged = true
					}
					return upd
				}
				if ch.TitleFormula != "" {
					ch.TitleFormula = adjFn(ch.TitleFormula)
				}
				for sj := range ch.Series {
					xlsxRewriteChartSeriesFormulas(&ch.Series[sj], adjFn)
				}
				if chartChanged {
					if len(ch.Series) > 0 {
						ch.RawXML = nil
						ch.hasOrigFingerprint = false
						ch.hasOrigSeriesFingerprint = false
					} else if len(ch.RawXML) > 0 {
						ch.RawXML, _ = xlsxRewriteRawChartFormulaXML(ch.RawXML, adjFn)
					}
				} else if len(ch.RawXML) > 0 {
					if upd, ok := xlsxRewriteRawChartFormulaXML(ch.RawXML, adjFn); ok {
						if len(ch.Series) > 0 {
							ch.RawXML = nil
							ch.hasOrigFingerprint = false
							ch.hasOrigSeriesFingerprint = false
						} else {
							ch.RawXML = upd
						}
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
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) InsertRows(row, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || count < 0 || count > math.MaxInt-row {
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
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) DeleteRows(startRow, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || count < 0 || count > math.MaxInt-startRow {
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
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) InsertCols(col, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 || count < 0 || count > math.MaxInt-col {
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
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) DeleteCols(startCol, count int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startCol < 0 || count < 0 || count > math.MaxInt-startCol {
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

// FindTextRegexp 使用已编译正则表达式在当前工作表中按行列升序查找匹配单元格位置与文本内容
// 入参: re 编译后的正则表达式
// 返回: []CellTextMatch 命中单元格结果切片
func (s *Sheet) FindTextRegexp(re *regexp.Regexp) []CellTextMatch {
	if s == nil || re == nil {
		return nil
	}
	var matches []CellTextMatch
	xlsxFindSheetTextRegexp(s, xlsxResolveSheetIndex(s), re, &matches)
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
			if len(cell.richText()) > 0 {
				runs := cell.richText()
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
					xlsxRemoveCalcChainCell(s, r, c)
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
				xlsxRemoveCalcChainCell(s, r, c)
				total += cellHits
			}
		}
	}
	if total > 0 && s.wb != nil {
		s.wb.markFullDirty()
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
			if len(cell.richText()) > 0 {
				newRuns, plain, n := xlsxReplaceRichRunsRegexp(cell.richText(), re, repl)
				if n > 0 {
					cols[c] = xlsxApplyReplacedCell(cell, plain, newRuns)
					xlsxRemoveCalcChainCell(s, r, c)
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
				xlsxRemoveCalcChainCell(s, r, c)
				total += n
			}
		}
	}
	if total > 0 && s.wb != nil {
		s.wb.markFullDirty()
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
		pt.Name = "PivotTable" + strconv.Itoa(len(s.PivotTables)+1)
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
// 返回: error 接收者为nil或未找到错误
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

// CopyRange 将源矩形区域的单元格值、样式、富文本、内嵌图片、超链接、合并格、批注、条件格式与数据验证复制到目标起始位置并自动平移相对公式引用
// 入参: srcStartRow 源起始零基行号, srcStartCol 源起始零基列号, srcEndRow 源结束零基行号, srcEndCol 源结束零基列号, dstRow 目标起始零基行号, dstCol 目标起始零基列号
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) CopyRange(srcStartRow, srcStartCol, srcEndRow, srcEndCol, dstRow, dstCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if srcStartRow < 0 || srcStartCol < 0 || srcEndRow < srcStartRow || srcEndCol < srcStartCol || dstRow < 0 || dstCol < 0 {
		return fmt.Errorf("%w: copy range", ErrOutOfRange)
	}
	if srcEndRow-srcStartRow == math.MaxInt || srcEndCol-srcStartCol == math.MaxInt {
		return fmt.Errorf("%w: copy range", ErrOutOfRange)
	}
	h := srcEndRow - srcStartRow + 1
	w := srcEndCol - srcStartCol + 1
	if dstRow > math.MaxInt-(h-1) || dstCol > math.MaxInt-(w-1) {
		return fmt.Errorf("%w: copy range", ErrOutOfRange)
	}
	srcRect := CellRange{StartRow: srcStartRow, StartCol: srcStartCol, EndRow: srcEndRow, EndCol: srcEndCol}
	dstRect := CellRange{StartRow: dstRow, StartCol: dstCol, EndRow: dstRow + h - 1, EndCol: dstCol + w - 1}
	dRow := dstRow - srcStartRow
	dCol := dstCol - srcStartCol
	xlsxExpandSharedFormulasOutsideRange(s, dstRect.StartRow, dstRect.StartCol, dstRect.EndRow, dstRect.EndCol)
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
					cp.ensureExtra().Formula = resolved
					if wasShared {
						if cp.Extra != nil {
							cp.Extra.FormulaType = ""
						}
						if cp.Extra != nil {
							cp.Extra.FormulaRef = ""
						}
						if cp.Extra != nil {
							cp.Extra.FormulaSharedIndex = -1
						}
						if cp.Extra != nil {
							cp.Extra.sharedShiftedFormula = ""
						}
					}
				}
				snap[dr][dc] = cp
				hasCell[dr][dc] = true
			}
		}
	}
	var srcMerges []CellRange
	for _, m := range s.Merges {
		if m.StartRow >= srcRect.StartRow && m.EndRow <= srcRect.EndRow && m.StartCol >= srcRect.StartCol && m.EndCol <= srcRect.EndCol {
			srcMerges = append(srcMerges, CellRange{StartRow: m.StartRow + dRow, StartCol: m.StartCol + dCol, EndRow: m.EndRow + dRow, EndCol: m.EndCol + dCol})
		}
	}
	var srcComments []SheetComment
	usedCommentIDs, maxCommentSeq := xlsxCollectUsedCommentIDs(s)
	threadIDMap := make(map[string]string)
	for _, cm := range s.Comments {
		if cm.Row >= srcRect.StartRow && cm.Row <= srcRect.EndRow && cm.Col >= srcRect.StartCol && cm.Col <= srcRect.EndCol {
			cp := xlsxCloneSheetComment(cm)
			cp.Row += dRow
			cp.Col += dCol
			if cp.HasAnchor {
				cp.FromRow = max(0, cp.FromRow+dRow)
				cp.FromCol = max(0, cp.FromCol+dCol)
				cp.ToRow = max(0, cp.ToRow+dRow)
				cp.ToCol = max(0, cp.ToCol+dCol)
			}
			if cp.Threaded || cp.ID != "" || cp.ParentID != "" {
				cp.Threaded = true
				oldID := cp.ID
				newID := xlsxAllocUniqueCommentID("{30000000-0000-0000-0002-", usedCommentIDs, &maxCommentSeq)
				if oldID != "" {
					threadIDMap[oldID] = newID
				}
				cp.ID = newID
			}
			srcComments = append(srcComments, cp)
		}
	}
	for i := range srcComments {
		if srcComments[i].ParentID != "" {
			if mapped, ok := threadIDMap[srcComments[i].ParentID]; ok {
				srcComments[i].ParentID = mapped
			}
		}
	}
	var srcCFs []ConditionalFormatting
	for _, cf := range s.ConditionalFormats {
		rngs := cf.Ranges
		if len(rngs) == 0 && cf.RangeRef != "" {
			rngs = xlsxParseSqRef(cf.RangeRef)
		}
		origAR, origAC := xlsxRangesAnchor(rngs)
		var shiftedRngs []CellRange
		for _, rg := range rngs {
			if inter, ok := xlsxIntersectCellRange(rg, srcRect); ok {
				shiftedRngs = append(shiftedRngs, CellRange{StartRow: inter.StartRow + dRow, StartCol: inter.StartCol + dCol, EndRow: inter.EndRow + dRow, EndCol: inter.EndCol + dCol})
			}
		}
		shiftedRngs = xlsxDedupCellRanges(shiftedRngs)
		if len(shiftedRngs) > 0 {
			newAR, newAC := xlsxRangesAnchor(shiftedRngs)
			cp := xlsxCloneConditionalFormat(cf)
			cp.Ranges = shiftedRngs
			cp.RangeRef = xlsxFormatSqRef(shiftedRngs)
			xlsxShiftCFFormulas(&cp, newAR-origAR, newAC-origAC)
			srcCFs = append(srcCFs, cp)
		}
	}
	var srcDVs []DataValidation
	for _, dv := range s.DataValidations {
		rngs := dv.Ranges
		if len(rngs) == 0 && dv.RangeRef != "" {
			rngs = xlsxParseSqRef(dv.RangeRef)
		}
		origAR, origAC := xlsxRangesAnchor(rngs)
		var shiftedRngs []CellRange
		for _, rg := range rngs {
			if inter, ok := xlsxIntersectCellRange(rg, srcRect); ok {
				shiftedRngs = append(shiftedRngs, CellRange{StartRow: inter.StartRow + dRow, StartCol: inter.StartCol + dCol, EndRow: inter.EndRow + dRow, EndCol: inter.EndCol + dCol})
			}
		}
		shiftedRngs = xlsxDedupCellRanges(shiftedRngs)
		if len(shiftedRngs) > 0 {
			newAR, newAC := xlsxRangesAnchor(shiftedRngs)
			cp := xlsxCloneDataValidation(dv)
			cp.Ranges = shiftedRngs
			cp.RangeRef = xlsxFormatSqRef(shiftedRngs)
			xlsxShiftDVFormulas(&cp, newAR-origAR, newAC-origAC)
			srcDVs = append(srcDVs, cp)
		}
	}
	copyCtx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
	for dr := 0; dr < h; dr++ {
		for dc := 0; dc < w; dc++ {
			tr, tc := dstRow+dr, dstCol+dc
			if !hasCell[dr][dc] {
				_ = s.ClearCell(tr, tc)
				continue
			}
			cp := snap[dr][dc]
			if cp.formula() != "" {
				cp.ensureExtra().Formula = xlsxShiftFormulaWithCtx(cp.formula(), dRow, dCol, copyCtx)
				if cp.Extra != nil {
					cp.Extra.FormulaType = ""
				}
				if cp.Extra != nil {
					cp.Extra.FormulaRef = ""
				}
				if cp.Extra != nil {
					cp.Extra.FormulaSharedIndex = -1
				}
				if cp.Extra != nil {
					cp.Extra.sharedShiftedFormula = ""
				}
			}
			cp.IsSpill = false
			if cp.Extra != nil {
				cp.Extra.SpillRef = ""
			}
			s.SetCell(tr, tc, cp)
		}
	}
	if len(s.Merges) > 0 || len(srcMerges) > 0 {
		kept := make([]CellRange, 0, len(s.Merges)+len(srcMerges))
		for _, m := range s.Merges {
			if !xlsxRangesOverlap(m, dstRect) {
				kept = append(kept, m)
			}
		}
		s.Merges = append(kept, srcMerges...)
	}
	if len(s.Comments) > 0 || len(srcComments) > 0 {
		kept := make([]SheetComment, 0, len(s.Comments)+len(srcComments))
		for _, cm := range s.Comments {
			if cm.Row >= dstRect.StartRow && cm.Row <= dstRect.EndRow && cm.Col >= dstRect.StartCol && cm.Col <= dstRect.EndCol {
				continue
			}
			kept = append(kept, cm)
		}
		s.Comments = append(kept, srcComments...)
	}
	if len(s.ConditionalFormats) > 0 || len(srcCFs) > 0 {
		nextCFs := make([]ConditionalFormatting, 0, len(s.ConditionalFormats)+len(srcCFs))
		for _, cf := range s.ConditionalFormats {
			rngs := cf.Ranges
			if len(rngs) == 0 && cf.RangeRef != "" {
				rngs = xlsxParseSqRef(cf.RangeRef)
			}
			origAR, origAC := xlsxRangesAnchor(rngs)
			var keptRngs []CellRange
			for _, rg := range rngs {
				keptRngs = append(keptRngs, xlsxSubtractCellRange(rg, dstRect)...)
			}
			keptRngs = xlsxDedupCellRanges(keptRngs)
			if len(keptRngs) > 0 {
				cp := xlsxCloneConditionalFormat(cf)
				cp.Ranges = keptRngs
				cp.RangeRef = xlsxFormatSqRef(keptRngs)
				newAR, newAC := xlsxRangesAnchor(keptRngs)
				xlsxShiftCFFormulas(&cp, newAR-origAR, newAC-origAC)
				nextCFs = append(nextCFs, cp)
			}
		}
		s.ConditionalFormats = append(nextCFs, srcCFs...)
	}
	if len(s.DataValidations) > 0 || len(srcDVs) > 0 {
		nextDVs := make([]DataValidation, 0, len(s.DataValidations)+len(srcDVs))
		for _, dv := range s.DataValidations {
			rngs := dv.Ranges
			if len(rngs) == 0 && dv.RangeRef != "" {
				rngs = xlsxParseSqRef(dv.RangeRef)
			}
			origAR, origAC := xlsxRangesAnchor(rngs)
			var keptRngs []CellRange
			for _, rg := range rngs {
				keptRngs = append(keptRngs, xlsxSubtractCellRange(rg, dstRect)...)
			}
			keptRngs = xlsxDedupCellRanges(keptRngs)
			if len(keptRngs) > 0 {
				cp := xlsxCloneDataValidation(dv)
				cp.Ranges = keptRngs
				cp.RangeRef = xlsxFormatSqRef(keptRngs)
				newAR, newAC := xlsxRangesAnchor(keptRngs)
				xlsxShiftDVFormulas(&cp, newAR-origAR, newAC-origAC)
				nextDVs = append(nextDVs, cp)
			}
		}
		s.DataValidations = append(nextDVs, srcDVs...)
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// MoveRange 将源矩形区域完整移动至目标起始位置（随迁合并格、批注、条件格式、数据验证与超链接，保护区外共享公式从格并重指向全工作簿指向源区域的公式引用）
// 入参: srcStartRow 源起始零基行号, srcStartCol 源起始零基列号, srcEndRow 源结束零基行号, srcEndCol 源结束零基列号, dstRow 目标起始零基行号, dstCol 目标起始零基列号
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) MoveRange(srcStartRow, srcStartCol, srcEndRow, srcEndCol, dstRow, dstCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if srcStartRow < 0 || srcStartCol < 0 || srcEndRow < srcStartRow || srcEndCol < srcStartCol || dstRow < 0 || dstCol < 0 {
		return fmt.Errorf("%w: move range", ErrOutOfRange)
	}
	if srcEndRow-srcStartRow == math.MaxInt || srcEndCol-srcStartCol == math.MaxInt {
		return fmt.Errorf("%w: move range", ErrOutOfRange)
	}
	h := srcEndRow - srcStartRow + 1
	w := srcEndCol - srcStartCol + 1
	if dstRow > math.MaxInt-(h-1) || dstCol > math.MaxInt-(w-1) {
		return fmt.Errorf("%w: move range", ErrOutOfRange)
	}
	if dstRow == srcStartRow && dstCol == srcStartCol {
		return nil
	}
	srcRect := CellRange{StartRow: srcStartRow, StartCol: srcStartCol, EndRow: srcEndRow, EndCol: srcEndCol}
	dstRect := CellRange{StartRow: dstRow, StartCol: dstCol, EndRow: dstRow + h - 1, EndCol: dstCol + w - 1}
	dRow := dstRow - srcStartRow
	dCol := dstCol - srcStartCol
	xlsxExpandSharedFormulasOutsideRange(s, srcRect.StartRow, srcRect.StartCol, srcRect.EndRow, srcRect.EndCol)
	xlsxExpandSharedFormulasOutsideRange(s, dstRect.StartRow, dstRect.StartCol, dstRect.EndRow, dstRect.EndCol)
	masters := xlsxCollectSharedFormulaMasters(s)
	snap := make([][]Cell, h)
	hasCell := make([][]bool, h)
	var oldSpillRects []CellRange
	for dr := 0; dr < h; dr++ {
		snap[dr] = make([]Cell, w)
		hasCell[dr] = make([]bool, w)
		rowMap := s.Rows[srcStartRow+dr]
		if rowMap == nil {
			continue
		}
		for dc := 0; dc < w; dc++ {
			if c, ok := rowMap[srcStartCol+dc]; ok {
				if c.spillRef() != "" {
					if sr, okSR := xlsxParseRangeRef(c.spillRef()); okSR {
						oldSpillRects = append(oldSpillRects, sr)
					}
				}
				cp := xlsxCloneCell(c)
				if resolved, wasShared := xlsxResolveSharedCellFormula(masters, srcStartRow+dr, srcStartCol+dc, cp); resolved != "" {
					cp.ensureExtra().Formula = resolved
					if wasShared {
						if cp.Extra != nil {
							cp.Extra.FormulaType = ""
						}
						if cp.Extra != nil {
							cp.Extra.FormulaRef = ""
						}
						if cp.Extra != nil {
							cp.Extra.FormulaSharedIndex = -1
						}
						if cp.Extra != nil {
							cp.Extra.sharedShiftedFormula = ""
						}
					}
				}
				if cp.formulaRef() != "" {
					if fr, okFR := xlsxParseRangeRef(cp.formulaRef()); okFR && fr.StartRow >= srcRect.StartRow && fr.EndRow <= srcRect.EndRow && fr.StartCol >= srcRect.StartCol && fr.EndCol <= srcRect.EndCol {
						cp.ensureExtra().FormulaRef = xlsxFormatRangeRef(CellRange{StartRow: fr.StartRow + dRow, StartCol: fr.StartCol + dCol, EndRow: fr.EndRow + dRow, EndCol: fr.EndCol + dCol})
					} else {
						if cp.Extra != nil {
							cp.Extra.FormulaRef = ""
						}
						if strings.EqualFold(cp.formulaType(), "array") && !cp.DynamicArray {
							if cp.Extra != nil {
								cp.Extra.FormulaType = ""
							}
						}
					}
				}
				snap[dr][dc] = cp
				hasCell[dr][dc] = true
			}
		}
	}
	var movedMerges []CellRange
	if len(s.Merges) > 0 {
		kept := make([]CellRange, 0, len(s.Merges))
		for _, m := range s.Merges {
			if m.StartRow >= srcRect.StartRow && m.EndRow <= srcRect.EndRow && m.StartCol >= srcRect.StartCol && m.EndCol <= srcRect.EndCol {
				movedMerges = append(movedMerges, CellRange{StartRow: m.StartRow + dRow, StartCol: m.StartCol + dCol, EndRow: m.EndRow + dRow, EndCol: m.EndCol + dCol})
				continue
			}
			if xlsxRangesOverlap(m, srcRect) || xlsxRangesOverlap(m, dstRect) {
				continue
			}
			kept = append(kept, m)
		}
		s.Merges = append(kept, movedMerges...)
	}
	if len(s.Comments) > 0 {
		kept := make([]SheetComment, 0, len(s.Comments))
		var movedComments []SheetComment
		for _, cm := range s.Comments {
			if cm.Row >= srcRect.StartRow && cm.Row <= srcRect.EndRow && cm.Col >= srcRect.StartCol && cm.Col <= srcRect.EndCol {
				cp := xlsxCloneSheetComment(cm)
				cp.Row += dRow
				cp.Col += dCol
				if cp.HasAnchor {
					cp.FromRow = max(0, cp.FromRow+dRow)
					cp.FromCol = max(0, cp.FromCol+dCol)
					cp.ToRow = max(0, cp.ToRow+dRow)
					cp.ToCol = max(0, cp.ToCol+dCol)
				}
				movedComments = append(movedComments, cp)
				continue
			}
			if cm.Row >= dstRect.StartRow && cm.Row <= dstRect.EndRow && cm.Col >= dstRect.StartCol && cm.Col <= dstRect.EndCol {
				continue
			}
			kept = append(kept, cm)
		}
		s.Comments = append(kept, movedComments...)
	}
	if len(s.ConditionalFormats) > 0 {
		nextCFs := make([]ConditionalFormatting, 0, len(s.ConditionalFormats))
		for _, cf := range s.ConditionalFormats {
			rngs := cf.Ranges
			if len(rngs) == 0 && cf.RangeRef != "" {
				rngs = xlsxParseSqRef(cf.RangeRef)
			}
			origAR, origAC := xlsxRangesAnchor(rngs)
			var remRngs []CellRange
			var movedRngs []CellRange
			for _, rg := range rngs {
				if inter, ok := xlsxIntersectCellRange(rg, srcRect); ok {
					movedRngs = append(movedRngs, CellRange{StartRow: inter.StartRow + dRow, StartCol: inter.StartCol + dCol, EndRow: inter.EndRow + dRow, EndCol: inter.EndCol + dCol})
				}
				for _, sub := range xlsxSubtractCellRange(rg, srcRect) {
					remRngs = append(remRngs, xlsxSubtractCellRange(sub, dstRect)...)
				}
			}
			remRngs = xlsxDedupCellRanges(remRngs)
			movedRngs = xlsxDedupCellRanges(movedRngs)
			if len(remRngs) > 0 {
				remAR, remAC := xlsxRangesAnchor(remRngs)
				cp := xlsxCloneConditionalFormat(cf)
				cp.Ranges = remRngs
				cp.RangeRef = xlsxFormatSqRef(remRngs)
				xlsxShiftCFFormulas(&cp, remAR-origAR, remAC-origAC)
				nextCFs = append(nextCFs, cp)
			}
			if len(movedRngs) > 0 {
				movAR, movAC := xlsxRangesAnchor(movedRngs)
				cp := xlsxCloneConditionalFormat(cf)
				cp.Ranges = movedRngs
				cp.RangeRef = xlsxFormatSqRef(movedRngs)
				xlsxShiftCFFormulas(&cp, movAR-origAR, movAC-origAC)
				nextCFs = append(nextCFs, cp)
			}
		}
		s.ConditionalFormats = nextCFs
	}
	if len(s.DataValidations) > 0 {
		nextDVs := make([]DataValidation, 0, len(s.DataValidations))
		for _, dv := range s.DataValidations {
			rngs := dv.Ranges
			if len(rngs) == 0 && dv.RangeRef != "" {
				rngs = xlsxParseSqRef(dv.RangeRef)
			}
			origAR, origAC := xlsxRangesAnchor(rngs)
			var remRngs []CellRange
			var movedRngs []CellRange
			for _, rg := range rngs {
				if inter, ok := xlsxIntersectCellRange(rg, srcRect); ok {
					movedRngs = append(movedRngs, CellRange{StartRow: inter.StartRow + dRow, StartCol: inter.StartCol + dCol, EndRow: inter.EndRow + dRow, EndCol: inter.EndCol + dCol})
				}
				for _, sub := range xlsxSubtractCellRange(rg, srcRect) {
					remRngs = append(remRngs, xlsxSubtractCellRange(sub, dstRect)...)
				}
			}
			remRngs = xlsxDedupCellRanges(remRngs)
			movedRngs = xlsxDedupCellRanges(movedRngs)
			if len(remRngs) > 0 {
				remAR, remAC := xlsxRangesAnchor(remRngs)
				cp := xlsxCloneDataValidation(dv)
				cp.Ranges = remRngs
				cp.RangeRef = xlsxFormatSqRef(remRngs)
				xlsxShiftDVFormulas(&cp, remAR-origAR, remAC-origAC)
				nextDVs = append(nextDVs, cp)
			}
			if len(movedRngs) > 0 {
				movAR, movAC := xlsxRangesAnchor(movedRngs)
				cp := xlsxCloneDataValidation(dv)
				cp.Ranges = movedRngs
				cp.RangeRef = xlsxFormatSqRef(movedRngs)
				xlsxShiftDVFormulas(&cp, movAR-origAR, movAC-origAC)
				nextDVs = append(nextDVs, cp)
			}
		}
		s.DataValidations = nextDVs
	}
	for _, sr := range oldSpillRects {
		for r := sr.StartRow; r <= sr.EndRow; r++ {
			if cols := s.Rows[r]; cols != nil {
				for c := sr.StartCol; c <= sr.EndCol; c++ {
					if cell, ok := cols[c]; ok && cell.IsSpill {
						_ = s.ClearCell(r, c)
					}
				}
			}
		}
	}
	for r := srcStartRow; r <= srcEndRow; r++ {
		for c := srcStartCol; c <= srcEndCol; c++ {
			if r >= dstRect.StartRow && r <= dstRect.EndRow && c >= dstRect.StartCol && c <= dstRect.EndCol {
				continue
			}
			_ = s.ClearCell(r, c)
		}
	}
	for dr := 0; dr < h; dr++ {
		for dc := 0; dc < w; dc++ {
			tr, tc := dstRow+dr, dstCol+dc
			if !hasCell[dr][dc] {
				_ = s.ClearCell(tr, tc)
				continue
			}
			cp := snap[dr][dc]
			cp.IsSpill = false
			if cp.Extra != nil {
				cp.Extra.SpillRef = ""
			}
			s.SetCell(tr, tc, cp)
		}
	}
	targetName := s.Name
	moveMaxR, moveMaxC := xlsxSheetDataBounds(s)
	moveCtx := xlsxBuildRefRewriteCtx(s.wb, s, max(moveMaxR, srcRect.EndRow), max(moveMaxC, srcRect.EndCol), true)
	redirectSheet := func(sh *Sheet) {
		if sh == nil {
			return
		}
		shName := sh.Name
		shMasters := xlsxCollectSharedFormulaMasters(sh)
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				changed := false
				resolved, wasShared := xlsxResolveSharedCellFormula(shMasters, r, c, cell)
				if resolved != "" {
					nf := xlsxRedirectMovedFormulaRefsWithCtx(resolved, shName, targetName, srcRect, dRow, dCol, moveCtx)
					if nf != resolved {
						cell.ensureExtra().Formula = nf
						if wasShared {
							if cell.Extra != nil {
								cell.Extra.FormulaType = ""
							}
							if cell.Extra != nil {
								cell.Extra.FormulaRef = ""
							}
							if cell.Extra != nil {
								cell.Extra.FormulaSharedIndex = -1
							}
							if cell.Extra != nil {
								cell.Extra.sharedShiftedFormula = ""
							}
						}
						changed = true
					}
				}
				if cell.linkLocation() != "" {
					nl := xlsxRedirectMovedFormulaRefsWithCtx(cell.linkLocation(), shName, targetName, srcRect, dRow, dCol, moveCtx)
					if nl != cell.linkLocation() {
						cell.ensureExtra().LinkLocation = nl
						changed = true
					}
				}
				if changed {
					cols[c] = cell
				}
			}
		}
		for ci := range sh.ConditionalFormats {
			for ri := range sh.ConditionalFormats[ci].Rules {
				for fi := range sh.ConditionalFormats[ci].Rules[ri].Formulas {
					sh.ConditionalFormats[ci].Rules[ri].Formulas[fi] = xlsxRedirectMovedFormulaRefsWithCtx(sh.ConditionalFormats[ci].Rules[ri].Formulas[fi], shName, targetName, srcRect, dRow, dCol, moveCtx)
				}
				for vi := range sh.ConditionalFormats[ci].Rules[ri].Values {
					if strings.EqualFold(sh.ConditionalFormats[ci].Rules[ri].Values[vi].Type, "formula") && sh.ConditionalFormats[ci].Rules[ri].Values[vi].Value != "" {
						sh.ConditionalFormats[ci].Rules[ri].Values[vi].Value = xlsxRedirectMovedFormulaRefsWithCtx(sh.ConditionalFormats[ci].Rules[ri].Values[vi].Value, shName, targetName, srcRect, dRow, dCol, moveCtx)
					}
				}
			}
		}
		for di := range sh.DataValidations {
			if sh.DataValidations[di].Formula1 != "" {
				sh.DataValidations[di].Formula1 = xlsxRedirectMovedFormulaRefsWithCtx(sh.DataValidations[di].Formula1, shName, targetName, srcRect, dRow, dCol, moveCtx)
			}
			if sh.DataValidations[di].Formula2 != "" {
				sh.DataValidations[di].Formula2 = xlsxRedirectMovedFormulaRefsWithCtx(sh.DataValidations[di].Formula2, shName, targetName, srcRect, dRow, dCol, moveCtx)
			}
		}
		for gi := range sh.SparklineGroups {
			for si := range sh.SparklineGroups[gi].Sparklines {
				if sh.SparklineGroups[gi].Sparklines[si].Formula != "" {
					sh.SparklineGroups[gi].Sparklines[si].Formula = xlsxRedirectMovedFormulaRefsWithCtx(sh.SparklineGroups[gi].Sparklines[si].Formula, shName, targetName, srcRect, dRow, dCol, moveCtx)
				}
			}
			if sh.SparklineGroups[gi].DateAxisFormula != "" {
				sh.SparklineGroups[gi].DateAxisFormula = xlsxRedirectMovedFormulaRefsWithCtx(sh.SparklineGroups[gi].DateAxisFormula, shName, targetName, srcRect, dRow, dCol, moveCtx)
			}
		}
		for fci := range sh.FormControls {
			if sh.FormControls[fci].LinkedCell != "" {
				sh.FormControls[fci].LinkedCell = xlsxRedirectMovedFormulaRefsWithCtx(sh.FormControls[fci].LinkedCell, shName, targetName, srcRect, dRow, dCol, moveCtx)
			}
			if sh.FormControls[fci].InputRange != "" {
				sh.FormControls[fci].InputRange = xlsxRedirectMovedFormulaRefsWithCtx(sh.FormControls[fci].InputRange, shName, targetName, srcRect, dRow, dCol, moveCtx)
			}
		}
		for chi := range sh.Charts {
			if sh.Charts[chi].Chart == nil {
				continue
			}
			redirFn := func(expr string) string {
				return xlsxRedirectMovedFormulaRefsWithCtx(expr, shName, targetName, srcRect, dRow, dCol, moveCtx)
			}
			for sj := range sh.Charts[chi].Chart.Series {
				xlsxRewriteChartSeriesFormulas(&sh.Charts[chi].Chart.Series[sj], redirFn)
			}
		}
	}
	if s.wb != nil {
		s.wb.markFullDirty()
		for i := range s.wb.DefinedNames {
			if s.wb.DefinedNames[i].Formula != "" {
				curCtx := ""
				if s.wb.DefinedNames[i].HasLocalSheetID && s.wb.DefinedNames[i].LocalSheetID >= 0 && s.wb.DefinedNames[i].LocalSheetID < len(s.wb.Sheets) && s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID] != nil {
					curCtx = s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID].Name
				}
				s.wb.DefinedNames[i].Formula = xlsxRedirectMovedFormulaRefsWithCtx(s.wb.DefinedNames[i].Formula, curCtx, targetName, srcRect, dRow, dCol, moveCtx)
			}
		}
		for _, sh := range s.wb.Sheets {
			redirectSheet(sh)
		}
	} else {
		redirectSheet(s)
	}
	xlsxRecomputeSheetMaxBounds(s)
	return nil
}

// SortRange 按多列升降序排序键对指定矩形区域内的行执行稳定排序（支持按值、填充色、字体色、条件格式图标、自定义列表排序并随迁批注、合并格、超链接、数据验证与条件格式）
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, keys 排序键列表（Ref指定列如"A"或"A1:A10"）
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) SortRange(startRow, startCol, endRow, endCol int, keys ...SheetSortCondition) error {
	return s.SortRangeWithState(startRow, startCol, endRow, endCol, SheetSortState{Conditions: keys})
}

// SortRangeWithState 按完整SheetSortState配置对指定矩形区域执行行排序或横向按列排序（支持填充色、字体色、图标、自定义列表、区分大小写并随迁批注、合并格、超链接、数据验证与条件格式）
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, state 排序状态配置
// 返回: error 接收者为nil或坐标越界错误
func (s *Sheet) SortRangeWithState(startRow, startCol, endRow, endCol int, state SheetSortState) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < startRow || endCol < startCol {
		return fmt.Errorf("%w: sort range", ErrOutOfRange)
	}
	colSort := state.ColumnSort
	count := endRow - startRow + 1
	if colSort {
		count = endCol - startCol + 1
	}
	if count <= 1 {
		return nil
	}
	sortRectPre := CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol}
	for _, m := range s.Merges {
		if !xlsxRangesOverlap(m, sortRectPre) {
			continue
		}
		if m.StartRow < startRow || m.EndRow > endRow || m.StartCol < startCol || m.EndCol > endCol {
			return fmt.Errorf("%w: cannot sort range crossing merged cells %s", ErrInvalidReference, xlsxFormatRangeRef(m))
		}
		if !colSort && m.StartRow != m.EndRow {
			return fmt.Errorf("%w: cannot row-sort range containing multi-row merged cells %s", ErrInvalidReference, xlsxFormatRangeRef(m))
		}
		if colSort && m.StartCol != m.EndCol {
			return fmt.Errorf("%w: cannot column-sort range containing multi-column merged cells %s", ErrInvalidReference, xlsxFormatRangeRef(m))
		}
	}
	type sortKey struct {
		axisIdx    int
		desc       bool
		sortBy     string
		targetClr  *gfxgo.Color
		hasTarget  bool
		iconSet    string
		iconID     int
		customRank map[string]int
	}
	needCF := false
	var resolvedKeys []sortKey
	for _, k := range state.Conditions {
		axisIdx := startCol
		if colSort {
			axisIdx = startRow
		}
		ref := strings.TrimSpace(k.Ref)
		if ref != "" {
			if colSort {
				if rng, ok := xlsxParseRangeRef(ref); ok {
					axisIdx = rng.StartRow
				} else if r0, _, ok2 := xlsxParseCellRef(ref); ok2 {
					axisIdx = r0
				} else if r1, err := strconv.Atoi(strings.ReplaceAll(ref, "$", "")); err == nil && r1 >= 1 {
					axisIdx = r1 - 1
				}
			} else {
				if rng, ok := xlsxParseRangeRef(ref); ok {
					axisIdx = rng.StartCol
				} else if _, c0, ok2 := xlsxParseCellRef(ref); ok2 {
					axisIdx = c0
				} else if cIdx, ok3 := xlsxColNameToIndex(strings.ReplaceAll(ref, "$", "")); ok3 {
					axisIdx = cIdx
				}
			}
		}
		if colSort {
			if axisIdx < startRow || axisIdx > endRow {
				axisIdx = startRow
			}
		} else if axisIdx < startCol || axisIdx > endCol {
			axisIdx = startCol
		}
		sb := strings.ToLower(strings.TrimSpace(k.SortBy))
		if sb == "" {
			sb = "value"
		}
		sk := sortKey{axisIdx: axisIdx, desc: k.Descending, sortBy: sb, iconSet: strings.TrimSpace(k.IconSet), iconID: k.IconID}
		if sb == "cellcolor" || sb == "fontcolor" {
			needCF = true
			sk.hasTarget = k.Color != nil || k.HasDXFID
			sk.targetClr = xlsxResolveColorFromDXFOrDirect(s, k.Color, k.DXFID, k.HasDXFID, sb == "cellcolor")
		} else if sb == "icon" {
			needCF = true
		}
		if k.CustomList != "" {
			sk.customRank = make(map[string]int)
			for idx, part := range strings.Split(k.CustomList, ",") {
				item := strings.TrimSpace(part)
				if !state.CaseSensitive {
					item = strings.ToLower(item)
				}
				if _, exists := sk.customRank[item]; !exists {
					sk.customRank[item] = idx
				}
			}
		}
		resolvedKeys = append(resolvedKeys, sk)
	}
	if len(resolvedKeys) == 0 {
		defAxis := startCol
		if colSort {
			defAxis = startRow
		}
		resolvedKeys = []sortKey{{axisIdx: defAxis, sortBy: "value"}}
	}
	var cfMap map[xlsxMergeKey]*xlsxCFCellEffect
	if needCF {
		cfMap = xlsxEvalSheetCFEffects(s)
	}
	xlsxExpandSharedFormulasOutsideRange(s, startRow, startCol, endRow, endCol)
	masters := xlsxCollectSharedFormulaMasters(s)
	type sliceSnap struct {
		origIdx int
		cells   map[int]Cell
		cfEffs  map[int]*xlsxCFCellEffect
	}
	snaps := make([]sliceSnap, count)
	for i := 0; i < count; i++ {
		m := make(map[int]Cell)
		em := make(map[int]*xlsxCFCellEffect)
		if colSort {
			c := startCol + i
			for r := startRow; r <= endRow; r++ {
				if rowMap := s.Rows[r]; rowMap != nil {
					if cell, ok := rowMap[c]; ok {
						cp := xlsxCloneCell(cell)
						if resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, c, cp); resolved != "" {
							cp.ensureExtra().Formula = resolved
							if wasShared {
								if cp.Extra != nil {
									cp.Extra.FormulaType = ""
								}
								if cp.Extra != nil {
									cp.Extra.FormulaRef = ""
								}
								if cp.Extra != nil {
									cp.Extra.FormulaSharedIndex = -1
								}
								if cp.Extra != nil {
									cp.Extra.sharedShiftedFormula = ""
								}
							}
						}
						m[r] = cp
					}
				}
				if cfMap != nil {
					if eff := cfMap[xlsxMergeKey{r, c}]; eff != nil {
						em[r] = eff
					}
				}
			}
			snaps[i] = sliceSnap{origIdx: c, cells: m, cfEffs: em}
		} else {
			r := startRow + i
			if rowMap := s.Rows[r]; rowMap != nil {
				for c := startCol; c <= endCol; c++ {
					if cell, ok := rowMap[c]; ok {
						cp := xlsxCloneCell(cell)
						if resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, c, cp); resolved != "" {
							cp.ensureExtra().Formula = resolved
							if wasShared {
								if cp.Extra != nil {
									cp.Extra.FormulaType = ""
								}
								if cp.Extra != nil {
									cp.Extra.FormulaRef = ""
								}
								if cp.Extra != nil {
									cp.Extra.FormulaSharedIndex = -1
								}
								if cp.Extra != nil {
									cp.Extra.sharedShiftedFormula = ""
								}
							}
						}
						m[c] = cp
					}
				}
			}
			if cfMap != nil {
				for c := startCol; c <= endCol; c++ {
					if eff := cfMap[xlsxMergeKey{r, c}]; eff != nil {
						em[c] = eff
					}
				}
			}
			snaps[i] = sliceSnap{origIdx: r, cells: m, cfEffs: em}
		}
	}
	compareByKey := func(a, b sliceSnap, k sortKey) int {
		ca, cb := a.cells[k.axisIdx], b.cells[k.axisIdx]
		switch k.sortBy {
		case "cellcolor", "fontcolor":
			isFill := k.sortBy == "cellcolor"
			clrA := xlsxCellEffectiveColor(ca, a.cfEffs[k.axisIdx], isFill)
			clrB := xlsxCellEffectiveColor(cb, b.cfEffs[k.axisIdx], isFill)
			if k.hasTarget {
				ma := xlsxColorEqual(clrA, k.targetClr)
				mb := xlsxColorEqual(clrB, k.targetClr)
				if ma == mb {
					return 0
				}
				if ma {
					if k.desc {
						return 1
					}
					return -1
				}
				if k.desc {
					return -1
				}
				return 1
			}
			keyColor := func(cl *gfxgo.Color) int {
				if cl == nil {
					return 1 << 25
				}
				toByte := func(v float32) int {
					iv := int(math.Round(float64(v) * 255.0))
					if iv < 0 {
						return 0
					}
					if iv > 255 {
						return 255
					}
					return iv
				}
				return (toByte(cl.R) << 16) | (toByte(cl.G) << 8) | toByte(cl.B)
			}
			ka, kb := keyColor(clrA), keyColor(clrB)
			if ka == kb {
				return 0
			}
			cmp := -1
			if ka > kb {
				cmp = 1
			}
			if k.desc {
				return -cmp
			}
			return cmp
		case "icon":
			matchIcon := func(eff *xlsxCFCellEffect) bool {
				if eff == nil || eff.iconSet == nil {
					return k.iconID < 0
				}
				if k.iconID < 0 {
					return false
				}
				if k.iconSet != "" && !strings.EqualFold(eff.iconSet.setName, k.iconSet) {
					return false
				}
				return eff.iconSet.index == k.iconID
			}
			ma := matchIcon(a.cfEffs[k.axisIdx])
			mb := matchIcon(b.cfEffs[k.axisIdx])
			if ma == mb {
				return 0
			}
			if ma {
				if k.desc {
					return 1
				}
				return -1
			}
			if k.desc {
				return -1
			}
			return 1
		default:
			if len(k.customRank) > 0 {
				txtOf := func(cl Cell) string {
					t := strings.TrimSpace(cl.Text)
					if t == "" {
						t = strings.TrimSpace(cl.Raw)
					}
					if !state.CaseSensitive {
						t = strings.ToLower(t)
					}
					return t
				}
				ra, oka := k.customRank[txtOf(ca)]
				rb, okb := k.customRank[txtOf(cb)]
				if oka || okb {
					if oka && okb {
						if ra != rb {
							cmp := -1
							if ra > rb {
								cmp = 1
							}
							if k.desc {
								return -cmp
							}
							return cmp
						}
						return 0
					}
					if oka {
						return -1
					}
					return 1
				}
			}
			return xlsxCompareSortCells(ca, cb, state.CaseSensitive, k.desc)
		}
	}
	sort.SliceStable(snaps, func(i, j int) bool {
		for _, k := range resolvedKeys {
			cmp := compareByKey(snaps[i], snaps[j], k)
			if cmp != 0 {
				return cmp < 0
			}
		}
		return false
	})
	oldToNew := make(map[int]int, count)
	sortCtx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
	for i, sn := range snaps {
		if colSort {
			newC := startCol + i
			oldToNew[sn.origIdx] = newC
			dCol := newC - sn.origIdx
			for r := startRow; r <= endRow; r++ {
				cell, ok := sn.cells[r]
				if !ok {
					_ = s.ClearCell(r, newC)
					continue
				}
				if cell.formula() != "" && dCol != 0 {
					cell.ensureExtra().Formula = xlsxShiftFormulaWithCtx(cell.formula(), 0, dCol, sortCtx)
					if cell.Extra != nil {
						cell.Extra.FormulaType = ""
					}
					if cell.Extra != nil {
						cell.Extra.FormulaRef = ""
					}
					if cell.Extra != nil {
						cell.Extra.FormulaSharedIndex = -1
					}
					if cell.Extra != nil {
						cell.Extra.sharedShiftedFormula = ""
					}
				} else if dCol != 0 && cell.formulaRef() != "" {
					if cell.Extra != nil {
						cell.Extra.FormulaRef = ""
					}
					if strings.EqualFold(cell.formulaType(), "array") && !cell.DynamicArray {
						if cell.Extra != nil {
							cell.Extra.FormulaType = ""
						}
					}
				}
				cell.IsSpill = false
				if cell.Extra != nil {
					cell.Extra.SpillRef = ""
				}
				s.SetCell(r, newC, cell)
			}
		} else {
			newR := startRow + i
			oldToNew[sn.origIdx] = newR
			dRow := newR - sn.origIdx
			for c := startCol; c <= endCol; c++ {
				cell, ok := sn.cells[c]
				if !ok {
					_ = s.ClearCell(newR, c)
					continue
				}
				if cell.formula() != "" && dRow != 0 {
					cell.ensureExtra().Formula = xlsxShiftFormulaWithCtx(cell.formula(), dRow, 0, sortCtx)
					if cell.Extra != nil {
						cell.Extra.FormulaType = ""
					}
					if cell.Extra != nil {
						cell.Extra.FormulaRef = ""
					}
					if cell.Extra != nil {
						cell.Extra.FormulaSharedIndex = -1
					}
					if cell.Extra != nil {
						cell.Extra.sharedShiftedFormula = ""
					}
				} else if dRow != 0 && cell.formulaRef() != "" {
					if cell.Extra != nil {
						cell.Extra.FormulaRef = ""
					}
					if strings.EqualFold(cell.formulaType(), "array") && !cell.DynamicArray {
						if cell.Extra != nil {
							cell.Extra.FormulaType = ""
						}
					}
				}
				cell.IsSpill = false
				if cell.Extra != nil {
					cell.Extra.SpillRef = ""
				}
				s.SetCell(newR, c, cell)
			}
		}
	}
	if !colSort {
		remapRowFlags := func(m map[int]bool) {
			if len(m) == 0 {
				return
			}
			next := make(map[int]bool, len(m))
			for r, v := range m {
				if !v {
					continue
				}
				if r >= startRow && r <= endRow {
					if nr, ok := oldToNew[r]; ok {
						next[nr] = true
						continue
					}
				}
				next[r] = true
			}
			for r := range m {
				delete(m, r)
			}
			for r, v := range next {
				m[r] = v
			}
		}
		remapRowFlags(s.HiddenRows)
		remapRowFlags(s.filterHiddenRows)
		remapRowFlags(s.explicitRowHidden)
	}
	for i := range s.Comments {
		cm := &s.Comments[i]
		if cm.Row < startRow || cm.Row > endRow || cm.Col < startCol || cm.Col > endCol {
			continue
		}
		if colSort {
			if nc, ok := oldToNew[cm.Col]; ok && nc != cm.Col {
				dc := nc - cm.Col
				cm.Col = nc
				if cm.HasAnchor {
					cm.FromCol = max(0, cm.FromCol+dc)
					cm.ToCol = max(0, cm.ToCol+dc)
				}
			}
		} else if nr, ok := oldToNew[cm.Row]; ok && nr != cm.Row {
			dr := nr - cm.Row
			cm.Row = nr
			if cm.HasAnchor {
				cm.FromRow = max(0, cm.FromRow+dr)
				cm.ToRow = max(0, cm.ToRow+dr)
			}
		}
	}
	for i := range s.Merges {
		m := &s.Merges[i]
		if m.StartRow < startRow || m.EndRow > endRow || m.StartCol < startCol || m.EndCol > endCol {
			continue
		}
		if colSort && m.StartCol == m.EndCol {
			if nc, ok := oldToNew[m.StartCol]; ok {
				m.StartCol, m.EndCol = nc, nc
			}
		} else if !colSort && m.StartRow == m.EndRow {
			if nr, ok := oldToNew[m.StartRow]; ok {
				m.StartRow, m.EndRow = nr, nr
			}
		}
	}
	sortRect := CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol}
	remapRanges := func(rngs []CellRange) ([]CellRange, []CellRange, bool) {
		changed := false
		var remOut []CellRange
		var movedOut []CellRange
		for _, rg := range rngs {
			if !xlsxRangesOverlap(rg, sortRect) {
				remOut = append(remOut, rg)
				continue
			}
			if rg.StartRow <= startRow && rg.EndRow >= endRow && rg.StartCol <= startCol && rg.EndCol >= endCol {
				remOut = append(remOut, rg)
				continue
			}
			inter, ok := xlsxIntersectCellRange(rg, sortRect)
			if !ok {
				remOut = append(remOut, rg)
				continue
			}
			if !colSort && inter.StartRow == startRow && inter.EndRow == endRow {
				remOut = append(remOut, rg)
				continue
			}
			if colSort && inter.StartCol == startCol && inter.EndCol == endCol {
				remOut = append(remOut, rg)
				continue
			}
			changed = true
			remOut = append(remOut, xlsxSubtractCellRange(rg, sortRect)...)
			if colSort {
				for c := inter.StartCol; c <= inter.EndCol; c++ {
					if nc, ok2 := oldToNew[c]; ok2 {
						movedOut = append(movedOut, CellRange{StartRow: inter.StartRow, StartCol: nc, EndRow: inter.EndRow, EndCol: nc})
					}
				}
			} else {
				for r := inter.StartRow; r <= inter.EndRow; r++ {
					if nr, ok2 := oldToNew[r]; ok2 {
						movedOut = append(movedOut, CellRange{StartRow: nr, StartCol: inter.StartCol, EndRow: nr, EndCol: inter.EndCol})
					}
				}
			}
		}
		return xlsxDedupCellRanges(remOut), xlsxDedupCellRanges(movedOut), changed
	}
	if len(s.DataValidations) > 0 {
		nextDVs := make([]DataValidation, 0, len(s.DataValidations))
		for _, dv := range s.DataValidations {
			rngs := dv.Ranges
			if len(rngs) == 0 && dv.RangeRef != "" {
				rngs = xlsxParseSqRef(dv.RangeRef)
			}
			origAR, origAC := xlsxRangesAnchor(rngs)
			remRngs, movedRngs, ch := remapRanges(rngs)
			if !ch {
				nextDVs = append(nextDVs, dv)
				continue
			}
			hasFormula := xlsxDVFormulaNeedsShift(dv.Type, dv.Formula1) || xlsxDVFormulaNeedsShift(dv.Type, dv.Formula2)
			if !hasFormula {
				allRngs := xlsxDedupCellRanges(append(remRngs, movedRngs...))
				if len(allRngs) > 0 {
					cp := xlsxCloneDataValidation(dv)
					cp.Ranges = allRngs
					cp.RangeRef = xlsxFormatSqRef(allRngs)
					nextDVs = append(nextDVs, cp)
				}
				continue
			}
			if len(remRngs) > 0 {
				remAR, remAC := xlsxRangesAnchor(remRngs)
				cp := xlsxCloneDataValidation(dv)
				cp.Ranges = remRngs
				cp.RangeRef = xlsxFormatSqRef(remRngs)
				xlsxShiftDVFormulas(&cp, remAR-origAR, remAC-origAC)
				nextDVs = append(nextDVs, cp)
			}
			if len(movedRngs) > 0 {
				movAR, movAC := xlsxRangesAnchor(movedRngs)
				cp := xlsxCloneDataValidation(dv)
				cp.Ranges = movedRngs
				cp.RangeRef = xlsxFormatSqRef(movedRngs)
				xlsxShiftDVFormulas(&cp, movAR-origAR, movAC-origAC)
				nextDVs = append(nextDVs, cp)
			}
		}
		s.DataValidations = nextDVs
	}
	if len(s.ConditionalFormats) > 0 {
		nextCFs := make([]ConditionalFormatting, 0, len(s.ConditionalFormats))
		for _, cf := range s.ConditionalFormats {
			rngs := cf.Ranges
			if len(rngs) == 0 && cf.RangeRef != "" {
				rngs = xlsxParseSqRef(cf.RangeRef)
			}
			origAR, origAC := xlsxRangesAnchor(rngs)
			remRngs, movedRngs, ch := remapRanges(rngs)
			if !ch {
				nextCFs = append(nextCFs, cf)
				continue
			}
			if !xlsxCFHasRelativeFormula(cf) {
				allRngs := xlsxDedupCellRanges(append(remRngs, movedRngs...))
				if len(allRngs) > 0 {
					cp := xlsxCloneConditionalFormat(cf)
					cp.Ranges = allRngs
					cp.RangeRef = xlsxFormatSqRef(allRngs)
					nextCFs = append(nextCFs, cp)
				}
				continue
			}
			if len(remRngs) > 0 {
				remAR, remAC := xlsxRangesAnchor(remRngs)
				cp := xlsxCloneConditionalFormat(cf)
				cp.Ranges = remRngs
				cp.RangeRef = xlsxFormatSqRef(remRngs)
				xlsxShiftCFFormulas(&cp, remAR-origAR, remAC-origAC)
				nextCFs = append(nextCFs, cp)
			}
			if len(movedRngs) > 0 {
				movAR, movAC := xlsxRangesAnchor(movedRngs)
				cp := xlsxCloneConditionalFormat(cf)
				cp.Ranges = movedRngs
				cp.RangeRef = xlsxFormatSqRef(movedRngs)
				xlsxShiftCFFormulas(&cp, movAR-origAR, movAC-origAC)
				nextCFs = append(nextCFs, cp)
			}
		}
		s.ConditionalFormats = nextCFs
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// ApplyAutoFilter 根据工作表AutoFilter、结构化表格内置AutoFilter、表关联切片器与SortState实时排序并过滤匹配行，精准维护筛选隐藏行以与手动隐藏行隔离
// 返回: error 接收者为nil或排序错误
func (s *Sheet) ApplyAutoFilter() error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	applySortIfAny := func(ss *SheetSortState, baseRef string, headerRows, skipBottomRows int) error {
		if ss == nil || len(ss.Conditions) == 0 {
			return nil
		}
		explicitRef := strings.TrimSpace(ss.Ref)
		refStr := explicitRef
		if refStr == "" {
			refStr = strings.TrimSpace(baseRef)
		}
		rng, ok := xlsxParseRangeRef(refStr)
		if !ok {
			return nil
		}
		sr := rng.StartRow
		er := rng.EndRow
		if baseRng, okBase := xlsxParseRangeRef(strings.TrimSpace(baseRef)); okBase {
			if headerRows > 0 {
				dataStart := baseRng.StartRow + headerRows
				if sr < dataStart {
					sr = dataStart
				}
			}
			if skipBottomRows > 0 {
				dataEnd := baseRng.EndRow - skipBottomRows
				if er > dataEnd {
					er = dataEnd
				}
			}
		} else {
			if headerRows > 0 && er > sr {
				sr += headerRows
			}
			er -= skipBottomRows
		}
		if er <= sr {
			return nil
		}
		return s.SortRangeWithState(sr, rng.StartCol, er, rng.EndCol, *ss)
	}
	if s.AutoFilter != nil && s.AutoFilter.SortState != nil {
		if err := applySortIfAny(s.AutoFilter.SortState, s.AutoFilter.Ref, 1, 0); err != nil {
			return err
		}
	}
	if s.SortState != nil {
		if err := applySortIfAny(s.SortState, s.SortState.Ref, 0, 0); err != nil {
			return err
		}
	}
	for i := range s.Tables {
		tbl := &s.Tables[i]
		totSkip := 0
		if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
			totSkip = tbl.TotalsRowCount
		}
		hdrCnt := max(0, tbl.HeaderRowCount)
		tblRef := xlsxFormatRangeRef(tbl.Ref)
		if tbl.SortState != nil {
			if err := applySortIfAny(tbl.SortState, tblRef, hdrCnt, totSkip); err != nil {
				return err
			}
		} else if tbl.AutoFilter != nil && tbl.AutoFilter.SortState != nil {
			if err := applySortIfAny(tbl.AutoFilter.SortState, tblRef, hdrCnt, totSkip); err != nil {
				return err
			}
		}
	}
	var cfMap map[xlsxMergeKey]*xlsxCFCellEffect
	rowTouched := make(map[int]bool)
	rowHiddenByAny := make(map[int]bool)
	if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
		xlsxApplyOneAutoFilter(s, s.AutoFilter, &cfMap, rowTouched, rowHiddenByAny)
	}
	for i := range s.Tables {
		if s.Tables[i].AutoFilter != nil && s.Tables[i].AutoFilter.Ref != "" {
			xlsxApplyOneAutoFilter(s, s.Tables[i].AutoFilter, &cfMap, rowTouched, rowHiddenByAny)
		}
	}
	var allSlicers []SheetSlicer
	if s.wb != nil {
		for _, sh := range s.wb.Sheets {
			if sh != nil && len(sh.Slicers) > 0 {
				allSlicers = append(allSlicers, sh.Slicers...)
			}
		}
	} else {
		allSlicers = s.Slicers
	}
	for _, sl := range allSlicers {
		if sl.TableName == "" || len(sl.Items) == 0 {
			continue
		}
		for ti := range s.Tables {
			tbl := &s.Tables[ti]
			if !strings.EqualFold(tbl.Name, sl.TableName) && !strings.EqualFold(tbl.DisplayName, sl.TableName) {
				continue
			}
			srcField := strings.TrimSpace(sl.SourceField)
			if srcField == "" {
				srcField = strings.TrimSpace(sl.Caption)
			}
			if srcField == "" {
				srcField = strings.TrimSpace(sl.Name)
			}
			colOffset := -1
			for ci, cd := range tbl.Columns {
				if strings.EqualFold(strings.TrimSpace(cd.Name), srcField) {
					colOffset = ci
					break
				}
			}
			if colOffset < 0 && tbl.HeaderRowCount > 0 {
				for c := tbl.Ref.StartCol; c <= tbl.Ref.EndCol; c++ {
					hc := s.Cell(tbl.Ref.StartRow, c)
					ht := strings.TrimSpace(hc.Text)
					if ht == "" {
						ht = strings.TrimSpace(hc.Raw)
					}
					if strings.EqualFold(ht, srcField) {
						colOffset = c - tbl.Ref.StartCol
						break
					}
				}
			}
			if colOffset < 0 {
				continue
			}
			targetCol := tbl.Ref.StartCol + colOffset
			allow := make(map[string]bool)
			for _, it := range sl.Items {
				if it.Selected {
					allow[strings.ToLower(strings.TrimSpace(it.Value))] = true
				}
			}
			dataStart := tbl.Ref.StartRow + max(0, tbl.HeaderRowCount)
			dataEnd := tbl.Ref.EndRow
			if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
				dataEnd -= tbl.TotalsRowCount
			}
			for r := dataStart; r <= dataEnd; r++ {
				rowTouched[r] = true
				cell := s.Cell(r, targetCol)
				txt := strings.TrimSpace(cell.Text)
				if txt == "" {
					txt = strings.TrimSpace(cell.Raw)
				}
				if !allow[strings.ToLower(txt)] {
					rowHiddenByAny[r] = true
				}
			}
		}
	}
	if s.AutoFilter != nil && strings.TrimSpace(s.AutoFilter.Ref) != "" {
		if afRng, ok := xlsxParseRangeRef(s.AutoFilter.Ref); ok && afRng.EndRow > afRng.StartRow {
			for _, sl := range s.Slicers {
				if sl.TableName != "" || len(sl.PivotNames) > 0 || len(sl.Items) == 0 {
					continue
				}
				allow := make(map[string]bool)
				allSelected := true
				for _, it := range sl.Items {
					if it.Selected {
						allow[strings.ToLower(strings.TrimSpace(it.Value))] = true
					} else {
						allSelected = false
					}
				}
				if allSelected {
					continue
				}
				srcField := strings.TrimSpace(sl.SourceField)
				if srcField == "" {
					srcField = strings.TrimSpace(sl.Caption)
				}
				if srcField == "" {
					srcField = strings.TrimSpace(sl.Name)
				}
				if srcField == "" {
					continue
				}
				targetCol := -1
				for c := afRng.StartCol; c <= afRng.EndCol; c++ {
					hc := s.Cell(afRng.StartRow, c)
					ht := strings.TrimSpace(hc.Text)
					if ht == "" {
						ht = strings.TrimSpace(hc.Raw)
					}
					if strings.EqualFold(ht, srcField) {
						targetCol = c
						break
					}
				}
				if targetCol < 0 {
					continue
				}
				for r := afRng.StartRow + 1; r <= afRng.EndRow; r++ {
					rowTouched[r] = true
					cell := s.Cell(r, targetCol)
					txt := strings.TrimSpace(cell.Text)
					if txt == "" {
						txt = strings.TrimSpace(cell.Raw)
					}
					if !allow[strings.ToLower(txt)] {
						rowHiddenByAny[r] = true
					}
				}
			}
		}
	}
	if s.HiddenRows == nil {
		s.HiddenRows = make(map[int]bool)
	}
	manualHidden := make(map[int]bool)
	for r, h := range s.HiddenRows {
		if h && (s.filterHiddenRows == nil || !s.filterHiddenRows[r]) {
			manualHidden[r] = true
		}
	}
	for r := range s.filterHiddenRows {
		if !rowHiddenByAny[r] && !manualHidden[r] {
			delete(s.HiddenRows, r)
		}
	}
	newFilterHidden := make(map[int]bool)
	for r := range rowTouched {
		if rowHiddenByAny[r] {
			s.HiddenRows[r] = true
			if !manualHidden[r] {
				newFilterHidden[r] = true
			}
		} else if s.filterHiddenRows != nil && s.filterHiddenRows[r] && !manualHidden[r] {
			delete(s.HiddenRows, r)
		}
	}
	s.filterHiddenRows = newFilterHidden
	s.updateSlicerCrossFilter()
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// UngroupRows 降低指定闭区间零基行的分组大纲层级（降为0时移除分组并解除隐藏）
// 入参: startRow 起始零基行号, endRow 结束零基行号
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) UngroupRows(startRow, endRow int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startRow < 0 {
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
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) UngroupCols(startCol, endCol int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	if startCol < 0 {
		return fmt.Errorf("%w: cols %d..%d", ErrOutOfRange, startCol, endCol)
	}
	for c := startCol; c <= endCol; c++ {
		s.materializeColRangeMetaAt(c)
		if lv := s.ColOutlineLevels[c]; lv > 1 {
			s.ColOutlineLevels[c] = lv - 1
		} else {
			delete(s.ColOutlineLevels, c)
			delete(s.HiddenCols, c)
		}
	}
	return nil
}

// SetRowCollapsed 设置指定零基行的大纲折叠按钮状态并按OutlineSummaryBelow联动更新相邻大纲分组成员行的隐藏态
// 入参: row 零基行号, collapsed 是否标记为折叠
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) SetRowCollapsed(row int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 {
		return fmt.Errorf("%w: row %d", ErrOutOfRange, row)
	}
	if collapsed {
		if s.CollapsedRows == nil {
			s.CollapsedRows = make(map[int]bool)
		}
		s.CollapsedRows[row] = true
		if s.HiddenRows == nil {
			s.HiddenRows = make(map[int]bool)
		}
	} else {
		delete(s.CollapsedRows, row)
	}
	summaryBelow := s.OutlineSummaryBelow == nil || *s.OutlineSummaryBelow
	baseLevel := s.RowOutlineLevels[row]
	step := -1
	if !summaryBelow {
		step = 1
	}
	if step > 0 && row == math.MaxInt {
		if s.wb != nil {
			s.wb.dirtyData = true
		}
		return nil
	}
	cur := row + step
	for cur >= 0 {
		lvl := s.RowOutlineLevels[cur]
		if lvl <= baseLevel {
			break
		}
		if collapsed {
			s.HiddenRows[cur] = true
		} else if lvl == baseLevel+1 {
			delete(s.HiddenRows, cur)
		} else {
			nestedHidden := false
			minSeenLvl := lvl
			check := cur - step
			for check >= 0 && check != row {
				cLvl := s.RowOutlineLevels[check]
				if cLvl <= baseLevel {
					break
				}
				if cLvl < minSeenLvl {
					minSeenLvl = cLvl
					if s.CollapsedRows[check] {
						nestedHidden = true
						break
					}
				}
				check -= step
			}
			if !nestedHidden {
				delete(s.HiddenRows, cur)
			}
		}
		if step > 0 && cur == math.MaxInt {
			break
		}
		cur += step
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// SetColCollapsed 设置指定零基列的大纲折叠按钮状态并按OutlineSummaryRight联动更新相邻大纲分组成员列的隐藏态
// 入参: col 零基列号, collapsed 是否标记为折叠
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) SetColCollapsed(col int, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col < 0 {
		return fmt.Errorf("%w: col %d", ErrOutOfRange, col)
	}
	s.materializeColRangeMetaAt(col)
	if collapsed {
		if s.CollapsedCols == nil {
			s.CollapsedCols = make(map[int]bool)
		}
		s.CollapsedCols[col] = true
		if s.HiddenCols == nil {
			s.HiddenCols = make(map[int]bool)
		}
	} else {
		delete(s.CollapsedCols, col)
	}
	summaryRight := s.OutlineSummaryRight == nil || *s.OutlineSummaryRight
	baseLevel := s.colOutlineLevelAt(col)
	step := -1
	if !summaryRight {
		step = 1
	}
	if step > 0 && col == math.MaxInt {
		return nil
	}
	cur := col + step
	for cur >= 0 {
		lvl := s.colOutlineLevelAt(cur)
		if lvl <= baseLevel {
			break
		}
		s.materializeColRangeMetaAt(cur)
		if collapsed {
			s.HiddenCols[cur] = true
		} else if lvl == baseLevel+1 {
			delete(s.HiddenCols, cur)
		} else {
			nestedHidden := false
			minSeenLvl := lvl
			check := cur - step
			for check >= 0 && check != col {
				cLvl := s.colOutlineLevelAt(check)
				if cLvl <= baseLevel {
					break
				}
				if cLvl < minSeenLvl {
					minSeenLvl = cLvl
					if s.colCollapsedAt(check) {
						nestedHidden = true
						break
					}
				}
				check -= step
			}
			if !nestedHidden {
				delete(s.HiddenCols, cur)
			}
		}
		if step > 0 && cur == math.MaxInt {
			break
		}
		cur += step
	}
	return nil
}

// DeleteShape 按零基索引删除工作表中的矢量形状并同步清理已加载绘图缓存
// 入参: index 矢量形状零基索引
// 返回: error 接收者为nil或索引越界错误
func (s *Sheet) DeleteShape(index int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if index < 0 || index >= len(s.Shapes) {
		return fmt.Errorf("%w: shape index %d", ErrOutOfRange, index)
	}
	s.Shapes = append(s.Shapes[:index], s.Shapes[index+1:]...)
	if index < s.loadedShapeCount {
		seen := 0
		for i := range s.drawings {
			if s.drawings[i].kind == xlsxDrawShape || s.drawings[i].kind == xlsxDrawCxn {
				if seen == index {
					s.drawings = append(s.drawings[:i], s.drawings[i+1:]...)
					break
				}
				seen++
			}
		}
		s.loadedShapeCount--
	}
	return nil
}

// DeleteSparklineGroup 按零基索引删除工作表中的迷你图分组
// 入参: index 迷你图分组零基索引
// 返回: error 接收者为nil或索引越界错误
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
// 返回: error 接收者为nil或行号越界错误
func (s *Sheet) AddRowBreak(row int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row <= 0 {
		return fmt.Errorf("%w: row break %d", ErrOutOfRange, row)
	}
	for i := range s.RowBreaks {
		if s.RowBreaks[i].ID == row {
			if !s.RowBreaks[i].Manual {
				s.RowBreaks[i].Manual = true
				if s.wb != nil {
					s.wb.dirtyData = true
				}
			}
			return nil
		}
	}
	s.RowBreaks = append(s.RowBreaks, SheetPageBreak{ID: row, Max: max(s.MaxCol, xlsxMaxColIdx), Manual: true})
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// AddColBreak 在指定零基列左侧插入手动垂直分页符（col为新页起始0基列号）
// 入参: col 新页起始零基列号（须大于0）
// 返回: error 接收者为nil或列号越界错误
func (s *Sheet) AddColBreak(col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col <= 0 {
		return fmt.Errorf("%w: col break %d", ErrOutOfRange, col)
	}
	for i := range s.ColBreaks {
		if s.ColBreaks[i].ID == col {
			if !s.ColBreaks[i].Manual {
				s.ColBreaks[i].Manual = true
				if s.wb != nil {
					s.wb.dirtyData = true
				}
			}
			return nil
		}
	}
	s.ColBreaks = append(s.ColBreaks, SheetPageBreak{ID: col, Max: max(s.MaxRow, xlsxMaxRowIdx), Manual: true})
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// DeleteRowBreak 删除指定零基行上方的水平分页符
// 入参: row 分页符对应的零基行号（须大于0）
// 返回: error 接收者为nil、行号越界或未找到错误
func (s *Sheet) DeleteRowBreak(row int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row <= 0 {
		return fmt.Errorf("%w: row break %d", ErrOutOfRange, row)
	}
	for i, b := range s.RowBreaks {
		if b.ID == row {
			s.RowBreaks = append(s.RowBreaks[:i], s.RowBreaks[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: row break %d", ErrNotFound, row)
}

// DeleteColBreak 删除指定零基列左侧的垂直分页符
// 入参: col 分页符对应的零基列号（须大于0）
// 返回: error 接收者为nil、列号越界或未找到错误
func (s *Sheet) DeleteColBreak(col int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if col <= 0 {
		return fmt.Errorf("%w: col break %d", ErrOutOfRange, col)
	}
	for i, b := range s.ColBreaks {
		if b.ID == col {
			s.ColBreaks = append(s.ColBreaks[:i], s.ColBreaks[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: col break %d", ErrNotFound, col)
}

// ClearPageBreaks 清除工作表中的全部手动与自动行列分页符
func (s *Sheet) ClearPageBreaks() {
	if s == nil {
		return
	}
	s.RowBreaks = nil
	s.ColBreaks = nil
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
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if override == nil {
		return fmt.Errorf("%w: style override", ErrNilArgument)
	}
	merged := s.Cell(row, col).Style.Merge(override)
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
	evLive := xlsxNewFormulaEvalWithLinks(sheets, defNames, extLinks, date1904)
	evLive.preferCached = false
	evLive.readOnly = true
	evalFormulaScalar := func(ev *xlsxFormulaEval, expr string, r, c int) xlsxFormulaValue {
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
		if ser, ok := xlsxParseTimeLiteral(f); ok {
			return ser, true
		}
		v := evalFormulaScalar(evLive, f, r, c)
		if v.kind == xlsxValErr || v.kind == xlsxValEmpty {
			return 0, false
		}
		if v.kind == xlsxValNum {
			return v.num, true
		}
		if v.kind == xlsxValStr {
			if ser, ok := xlsxParseISODate(v.str, date1904); ok {
				return ser, true
			}
			if ser, ok := xlsxParseTimeLiteral(v.str); ok {
				return ser, true
			}
		}
		if nv, ec := xlsxValToNumber(v); ec == "" && !math.IsNaN(nv) && !math.IsInf(nv, 0) {
			return nv, true
		}
		return 0, false
	}
	opNeedsTwoBounds := func(op string) bool {
		switch strings.ToLower(strings.TrimSpace(op)) {
		case "", "between", "notbetween":
			return true
		default:
			return false
		}
	}
	checkOp := func(op string, val, b1, b2 float64, hasB2 bool) bool {
		switch strings.ToLower(strings.TrimSpace(op)) {
		case "", "between":
			if !hasB2 {
				return false
			}
			lo, hi := b1, b2
			if lo > hi {
				lo, hi = hi, lo
			}
			return val >= lo && val <= hi
		case "notbetween":
			if !hasB2 {
				return false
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
			return false
		}
	}
	resolveList := func(formula string, r, c int) []string {
		f := strings.TrimSpace(formula)
		if xlsxIsQuotedLiteralList(f) {
			inner := strings.ReplaceAll(f[1:len(f)-1], `""`, `"`)
			return strings.Split(inner, ",")
		}
		if !strings.HasPrefix(f, "=") && xlsxHasTopLevelComma(f) {
			return strings.Split(f, ",")
		}
		body := strings.TrimPrefix(f, "=")
		isFormulaExpr := strings.HasPrefix(f, "=") || xlsxIsUnprefixedListFormula(f)
		ast := evLive.parseCached(body)
		if ast != nil {
			v := evLive.evalExpr(ast, sheetIdx, r, c)
			mat, ec := evLive.expandToMatrix(v)
			if ec == "" && len(mat) > 0 {
				var out []string
				for _, row := range mat {
					for _, it := range row {
						if it.kind != xlsxValEmpty {
							out = append(out, xlsxValToString(it))
						}
					}
				}
				if len(out) > 0 || isFormulaExpr {
					return out
				}
			} else if isFormulaExpr {
				return nil
			}
		} else if isFormulaExpr {
			return nil
		}
		return strings.Split(body, ",")
	}
	var errs []CellValidationError
	for _, dv := range xlsxNormalizeDataValidations(s.DataValidations) {
		rngs := dv.Ranges
		if len(rngs) == 0 && dv.RangeRef != "" {
			rngs = xlsxParseSqRef(dv.RangeRef)
		}
		if len(rngs) == 0 {
			continue
		}
		dvType := strings.ToLower(strings.TrimSpace(dv.Type))
		if dvType == "" || dvType == "none" {
			continue
		}
		anchorR, anchorC := rngs[0].StartRow, rngs[0].StartCol
		for _, rg := range rngs {
			if rg.StartRow < anchorR || (rg.StartRow == anchorR && rg.StartCol < anchorC) {
				anchorR, anchorC = rg.StartRow, rg.StartCol
			}
		}
		shiftRuleFormula := func(expr string, r, c int) string {
			tr := strings.TrimSpace(expr)
			if tr == "" || (r == anchorR && c == anchorC) {
				return expr
			}
			if !xlsxDVFormulaNeedsShift(dvType, expr) {
				return expr
			}
			hasEq := strings.HasPrefix(tr, "=")
			body := strings.TrimPrefix(tr, "=")
			shifted := xlsxShiftFormulaWithCtx(body, r-anchorR, c-anchorC, xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false))
			if hasEq {
				return "=" + shifted
			}
			return shifted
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
				rawStr := cell.Raw
				evalNum := 0.0
				hasEvalNum := false
				isBlank := cell.Type == CellEmpty && txt == "" && cell.formula() == ""
				if cell.formula() != "" || (strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0) {
					fv := evLive.evalCell(sheetIdx, r, c)
					switch fv.kind {
					case xlsxValEmpty:
						isBlank = true
						txt = ""
						rawStr = ""
					case xlsxValNum:
						isBlank = false
						evalNum = fv.num
						hasEvalNum = true
						rawStr = strconv.FormatFloat(fv.num, 'g', 15, 64)
						txt = rawStr
					case xlsxValBool:
						isBlank = false
						if fv.bval {
							txt = "TRUE"
							rawStr = "1"
						} else {
							txt = "FALSE"
							rawStr = "0"
						}
					case xlsxValStr:
						isBlank = false
						txt = fv.str
						rawStr = fv.str
					case xlsxValErr:
						isBlank = false
						txt = fv.str
						rawStr = fv.str
					}
				}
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
					numVal, okNum := evalNum, hasEvalNum
					if !okNum {
						numVal, okNum = s.CellFloat(r, c)
					}
					if !okNum && (dvType == "date" || dvType == "time") {
						if ser, okD := xlsxParseISODate(strings.TrimSpace(txt), date1904); okD {
							numVal = ser
							okNum = true
						} else if dvType == "time" {
							if ser, okT := xlsxParseTimeLiteral(txt); okT {
								numVal = ser
								okNum = true
							}
						}
					}
					if !okNum {
						valid = false
					} else if dvType == "whole" && math.Abs(numVal-math.Round(numVal)) > 1e-9 {
						valid = false
					} else {
						b1, ok1 := evalBoundNum(shiftRuleFormula(dv.Formula1, r, c), r, c)
						if !ok1 {
							valid = false
						} else if opNeedsTwoBounds(dv.Operator) {
							b2, ok2 := evalBoundNum(shiftRuleFormula(dv.Formula2, r, c), r, c)
							if !ok2 {
								valid = false
							} else {
								valid = checkOp(dv.Operator, numVal, b1, b2, true)
							}
						} else {
							valid = checkOp(dv.Operator, numVal, b1, 0, false)
						}
					}
				case "textlength":
					tLen := float64(utf8.RuneCountInString(txt))
					b1, ok1 := evalBoundNum(shiftRuleFormula(dv.Formula1, r, c), r, c)
					if !ok1 {
						valid = false
					} else if opNeedsTwoBounds(dv.Operator) {
						b2, ok2 := evalBoundNum(shiftRuleFormula(dv.Formula2, r, c), r, c)
						if !ok2 {
							valid = false
						} else {
							valid = checkOp(dv.Operator, tLen, b1, b2, true)
						}
					} else {
						valid = checkOp(dv.Operator, tLen, b1, 0, false)
					}
				case "list":
					allowed := resolveList(shiftRuleFormula(dv.Formula1, r, c), r, c)
					matched := false
					for _, item := range allowed {
						if strings.EqualFold(txt, item) || (rawStr != "" && strings.EqualFold(rawStr, item)) {
							matched = true
							break
						}
					}
					valid = matched
				case "custom":
					v := evalFormulaScalar(evLive, shiftRuleFormula(dv.Formula1, r, c), r, c)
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

// FlattenFormulas 将工作表中全部含公式单元格展平为当前计算结果值并清空公式、数组与溢出元数据，返回展平单元格数
// 返回: int 实际展平的公式单元格数量
func (s *Sheet) FlattenFormulas() int {
	if s == nil || len(s.Rows) == 0 {
		return 0
	}
	count := 0
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			cell := cols[c]
			if !xlsxCellHasFormula(cell) && !cell.IsSpill && cell.spillRef() == "" && cell.formulaRef() == "" && !cell.DynamicArray {
				continue
			}
			hasF := xlsxCellHasFormula(cell)
			if cell.Extra != nil {
				cell.Extra.Formula = ""
			}
			if cell.Extra != nil {
				cell.Extra.FormulaType = ""
			}
			if cell.Extra != nil {
				cell.Extra.FormulaRef = ""
			}
			if cell.Extra != nil {
				cell.Extra.FormulaSharedIndex = -1
			}
			if cell.Extra != nil {
				cell.Extra.DataTable2D = false
			}
			if cell.Extra != nil {
				cell.Extra.DataTableRow = false
			}
			if cell.Extra != nil {
				cell.Extra.DataTableR1 = ""
			}
			if cell.Extra != nil {
				cell.Extra.DataTableR2 = ""
			}
			if cell.Extra != nil {
				cell.Extra.DataTableDel1 = false
			}
			if cell.Extra != nil {
				cell.Extra.DataTableDel2 = false
			}
			cell.DynamicArray = false
			if cell.Extra != nil {
				cell.Extra.SpillRef = ""
			}
			cell.IsSpill = false
			if cell.Extra != nil {
				cell.Extra.sharedShiftedFormula = ""
			}
			cell.setFlag(cellFlagDAHasProps, false)
			cell.setFlag(cellFlagDADynamic, false)
			cell.setFlag(cellFlagDACollapsed, false)
			if cell.Extra != nil {
				cell.Extra.origCM = 0
			}
			cols[c] = cell
			if hasF {
				xlsxRemoveCalcChainCell(s, r, c)
				count++
			}
		}
	}
	if count > 0 && s.wb != nil {
		s.wb.markFullDirty()
	}
	return count
}

// FlattenFormulas 将整份工作簿全部工作表中的公式单元格展平为静态值并返回展平总数
// 返回: int 实际展平的公式单元格总数
func (wb *Workbook) FlattenFormulas() int {
	if wb == nil {
		return 0
	}
	total := 0
	for _, sh := range wb.Sheets {
		if sh != nil {
			total += sh.FlattenFormulas()
		}
	}
	return total
}

// SetArrayFormula 在指定零基矩形区域写入传统CSE固定区域数组公式(t="array")
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, formula 公式文本（可带或不带前导=）
// 返回: error 接收者为nil、区域越界或空公式错误
func (s *Sheet) SetArrayFormula(startRow, startCol, endRow, endCol int, formula string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < startRow || endCol < startCol {
		return fmt.Errorf("%w: array formula range", ErrOutOfRange)
	}
	clean := strings.TrimPrefix(strings.TrimSpace(formula), "=")
	if clean == "" {
		return fmt.Errorf("%w: empty formula", ErrInvalidArgument)
	}
	ref := xlsxFormatRangeRef(CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol})
	existing := s.Cell(startRow, startCol)
	cell := Cell{
		Type:  CellEmpty,
		Style: existing.Style,
		Extra: &CellExtra{
			Formula:            clean,
			FormulaType:        "array",
			FormulaRef:         ref,
			FormulaSharedIndex: -1,
			LinkURI:            existing.linkURI(),
			LinkLocation:       existing.linkLocation(),
			LinkTooltip:        existing.linkTooltip(),
		},
	}
	cell.setFlag(cellFlagIsPython, xlsxFormulaHasPythonCall(clean))
	s.SetCell(startRow, startCol, cell)
	for r := startRow; r <= endRow; r++ {
		for c := startCol; c <= endCol; c++ {
			if r == startRow && c == startCol {
				continue
			}
			exSub := s.Cell(r, c)
			sub := Cell{Type: CellEmpty, Style: exSub.Style}
			if exSub.linkURI() != "" || exSub.linkLocation() != "" || exSub.linkTooltip() != "" {
				sub.Extra = &CellExtra{FormulaSharedIndex: -1, LinkURI: exSub.linkURI(), LinkLocation: exSub.linkLocation(), LinkTooltip: exSub.linkTooltip()}
			}
			s.SetCell(r, c, sub)
		}
	}
	return nil
}

// SetDynamicArrayFormula 在指定零基单元格写入Office 365动态数组公式并标记自动溢出属性
// 入参: row 零基行号, col 零基列号, formula 公式文本（可带或不带前导=）
// 返回: error 接收者为nil、坐标越界或空公式错误
func (s *Sheet) SetDynamicArrayFormula(row, col int, formula string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	clean := strings.TrimPrefix(strings.TrimSpace(formula), "=")
	if clean == "" {
		return fmt.Errorf("%w: empty formula", ErrInvalidArgument)
	}
	existing := s.Cell(row, col)
	cell := Cell{
		Type:         CellEmpty,
		DynamicArray: true,
		Style:        existing.Style,
		flags:        cellFlagDAHasProps | cellFlagDADynamic,
		Extra: &CellExtra{
			Formula:            clean,
			FormulaType:        "array",
			FormulaRef:         xlsxFormatCellRef(row, col),
			FormulaSharedIndex: -1,
			LinkURI:            existing.linkURI(),
			LinkLocation:       existing.linkLocation(),
			LinkTooltip:        existing.linkTooltip(),
		},
	}
	cell.setFlag(cellFlagIsPython, xlsxFormulaHasPythonCall(clean))
	s.SetCell(row, col, cell)
	return nil
}

// SetSharedFormula 在指定零基矩形区域写入共享公式组（自动分配唯一si，主格保存ref与模板公式，从格保存平移后的公式并共享si）
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号, formula 主格公式文本（可带或不带前导=）
// 返回: error 接收者为nil、区域越界或空公式错误
func (s *Sheet) SetSharedFormula(startRow, startCol, endRow, endCol int, formula string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if startRow < 0 || startCol < 0 || endRow < startRow || endCol < startCol {
		return fmt.Errorf("%w: shared formula range", ErrOutOfRange)
	}
	clean := strings.TrimPrefix(strings.TrimSpace(formula), "=")
	if clean == "" {
		return fmt.Errorf("%w: empty formula", ErrInvalidArgument)
	}
	if s.Rows == nil {
		s.Rows = make(map[int]map[int]Cell)
	}
	s.ensureSharedIndex()
	si := s.maxSharedSI + 1
	s.maxSharedSI = si
	targetRect := CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol}
	type oldSharedHint struct {
		row     int
		col     int
		formula string
		ref     string
	}
	var oldShared map[int]oldSharedHint
	type oldSpill struct {
		row int
		col int
		ref string
	}
	var oldSpills []oldSpill
	collectExisting := func(rr, cc int, ex Cell) {
		if ex.spillRef() != "" {
			oldSpills = append(oldSpills, oldSpill{row: rr, col: cc, ref: ex.spillRef()})
		}
		if strings.EqualFold(ex.formulaType(), "shared") && ex.formulaSharedIndex() >= 0 {
			if oldShared == nil {
				oldShared = make(map[int]oldSharedHint)
			}
			prev, ok := oldShared[ex.formulaSharedIndex()]
			if !ok || (prev.ref == "" && ex.formulaRef() != "") || (prev.formula == "" && ex.formula() != "") {
				oldShared[ex.formulaSharedIndex()] = oldSharedHint{row: rr, col: cc, formula: ex.formula(), ref: ex.formulaRef()}
			}
		}
	}
	spanR := int64(endRow - startRow + 1)
	spanC := int64(endCol - startCol + 1)
	if len(s.Rows) > 0 {
		if spanR <= int64(len(s.Rows)) {
			for rr := startRow; rr <= endRow; rr++ {
				cols := s.Rows[rr]
				if len(cols) == 0 {
					continue
				}
				if spanC <= int64(len(cols)) {
					for cc := startCol; cc <= endCol; cc++ {
						if ex, ok := cols[cc]; ok {
							collectExisting(rr, cc, ex)
						}
					}
				} else {
					for cc, ex := range cols {
						if cc >= startCol && cc <= endCol {
							collectExisting(rr, cc, ex)
						}
					}
				}
			}
		} else {
			for rr, cols := range s.Rows {
				if rr < startRow || rr > endRow || len(cols) == 0 {
					continue
				}
				for cc, ex := range cols {
					if cc >= startCol && cc <= endCol {
						collectExisting(rr, cc, ex)
					}
				}
			}
		}
	}
	for _, sp := range oldSpills {
		s.clearSpillRefOutside(sp.row, sp.col, sp.ref, &targetRect)
	}
	for oldSI, hint := range oldShared {
		s.detachSharedGroup(oldSI, &targetRect, hint.row, hint.col, hint.formula, hint.ref)
	}
	ref := xlsxFormatRangeRef(targetRect)
	var pyFlag uint8
	if xlsxFormulaHasPythonCall(clean) {
		pyFlag = cellFlagIsPython
	}
	for r := startRow; r <= endRow; r++ {
		rowMap := s.Rows[r]
		if rowMap == nil {
			rowMap = make(map[int]Cell, endCol-startCol+1)
			s.Rows[r] = rowMap
		}
		for c := startCol; c <= endCol; c++ {
			ex := rowMap[c]
			if r == startRow && c == startCol {
				rowMap[c] = Cell{
					Type:  CellEmpty,
					Style: ex.Style,
					flags: pyFlag,
					Extra: &CellExtra{
						Formula:            clean,
						FormulaType:        "shared",
						FormulaRef:         ref,
						FormulaSharedIndex: si,
						LinkURI:            ex.linkURI(),
						LinkLocation:       ex.linkLocation(),
						LinkTooltip:        ex.linkTooltip(),
					},
				}
				continue
			}
			shifted := xlsxShiftFormula(clean, r-startRow, c-startCol)
			rowMap[c] = Cell{
				Type:  CellEmpty,
				Style: ex.Style,
				flags: pyFlag,
				Extra: &CellExtra{
					Formula:              shifted,
					FormulaType:          "shared",
					FormulaSharedIndex:   si,
					sharedShiftedFormula: shifted,
					LinkURI:              ex.linkURI(),
					LinkLocation:         ex.linkLocation(),
					LinkTooltip:          ex.linkTooltip(),
				},
			}
		}
	}
	if s.sharedGroupSpans == nil {
		s.sharedGroupSpans = make(map[int]CellRange)
	}
	s.sharedGroupSpans[si] = targetRect
	s.hasFormula = true
	if endRow > s.MaxRow {
		s.MaxRow = endRow
	}
	if endCol > s.MaxCol {
		s.MaxCol = endCol
	}
	if s.wb != nil {
		s.wb.markCellDirty(s, startRow, startCol, true)
	}
	return nil
}
