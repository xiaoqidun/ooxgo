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
	"bufio"
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/binary"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"path"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"

	"github.com/xiaoqidun/gfxgo"
)

// XLSX流式读写引擎缓冲尺寸、初始容量、防OOM列界与磁盘SST有界LRU上限常量
const (
	xlsxStreamBufSize           = 64 * 1024
	xlsxStreamRowInitCap        = 4096
	xlsxStreamSSTCacheMaxItems  = 4096
	xlsxStreamSSTCacheMaxBytes  = 4 * 1024 * 1024
	xlsxStreamMaxSafeCol        = 65535
	xlsxStreamSnapPartMemLimit  = 4 * 1024 * 1024
	xlsxStreamSnapTotalMemLimit = 16 * 1024 * 1024
)

// 流式读写sharedStrings内存上限阈值与写侧去重索引上限（超出后自动切换至临时磁盘文件并在Close时清理）
var (
	xlsxStreamSSMemLimitBytes      int64 = 64 * 1024 * 1024
	xlsxStreamSSMemLimitItems            = 250000
	xlsxStreamWriteSSMemLimitBytes int64 = 16 * 1024 * 1024
	xlsxStreamWriteSSMemLimitItems       = 100000
	xlsxStreamWriteSSDedupLimit          = 200000
	xlsxStreamSheetBufPool               = sync.Pool{}
	xlsxXMLCommentEnd                    = []byte("-->")
	xlsxXMLCDATAEnd                      = []byte("]]>")
	xlsxFastCloseC                       = []byte("</c>")
	xlsxFastTagF                         = []byte("<f")
	xlsxFastXEsc                         = []byte("_x")
	xlsxFastSheetDataClose               = []byte("</sheetData>")
)

// SheetStreamOption 配置流式写出工作表的页面设置、冻结/拆分窗格、视图、标签色、隐藏状态、筛选、保护、维度与字符串存储模式
type SheetStreamOption func(*xlsxStreamSheetConfig)

// SheetRowOption 配置流式读取工作表时的跳过行数、行区间过滤、列投影、图片/批注按需加载与原始高速读取模式
type SheetRowOption func(*xlsxSheetRowsConfig)

// SheetStreamPatchOption 配置模板工作表行级流式修补器的模板变量与样式继承行为
type SheetStreamPatchOption func(*xlsxStreamPatchConfig)

// xlsxStreamPatchConfig 保存模板工作表行级流式修补器配置
type xlsxStreamPatchConfig struct {
	vars          map[string]any
	hasInheritRow bool
	inheritRow    int
	useSharedStr  bool
}

// xlsxStreamPatchRow 表示表内流式修补待写入、稀疏修补或追加的单行数据与行选项
type xlsxStreamPatchRow struct {
	row      int
	cells    []SheetStreamCell
	sparse   map[int]SheetStreamCell
	isSparse bool
	opts     SheetStreamRowOptions
	hasOp    bool
}

// xlsxSheetRowsConfig 保存单个SheetRowReader流式读取器的过滤、按需加载与模式选项
type xlsxSheetRowsConfig struct {
	skipRows     int
	hasRange     bool
	startRow     int
	endRow       int
	colSet       map[int]bool
	rawMode      bool
	hasImagesOpt bool
	loadImages   bool
	loadComments bool
	maxDenseCols int
}

// xlsxStreamSheetConfig 保存单个流式工作表的初始化选项
type xlsxStreamSheetConfig struct {
	pageSetup        *SheetPageSetup
	hasFreeze        bool
	freezeRows       int
	freezeCols       int
	splitPane        *SheetPane
	view             *SheetView
	hidden           bool
	veryHidden       bool
	hasHidden        bool
	tabColor         *gfxgo.Color
	autoFilter       string
	autoFilterSpec   *SheetAutoFilter
	protection       *SheetProtection
	protErr          error
	useSharedStrings bool
	dimension        string
}

// SheetStreamCell 描述流式写入单行中的单个单元格数据、公式（含数组/动态数组/共享/模拟运算表）、预注册样式、富文本、注音、内嵌图片、复选框与内外超链接
type SheetStreamCell struct {
	Value              any
	Formula            string
	FormulaType        string
	FormulaRef         string
	FormulaSharedIndex int
	DataTable2D        bool
	DataTableRow       bool
	DataTableR1        string
	DataTableR2        string
	DataTableDel1      bool
	DataTableDel2      bool
	DynamicArray       bool
	StyleID            int
	RichText           []CellRichRun
	Phonetic           string
	Image              *CellImage
	IsCheckbox         bool
	LinkURI            string
	LinkLocation       string
	LinkTooltip        string
}

// SheetColumnMeta 描述流式读取工作表<cols>节点解析出的列区间宽度、隐藏、折叠、大纲层级与样式元数据
type SheetColumnMeta struct {
	MinCol       int
	MaxCol       int
	WidthChars   float64
	WidthPt      float64
	CustomWidth  bool
	Hidden       bool
	Collapsed    bool
	OutlineLevel int
	Style        *CellStyle
}

// SheetStreamRowOptions 描述流式写入单行的行高、自定义行高锁定、隐藏、折叠、默认样式与分组大纲级别选项
type SheetStreamRowOptions struct {
	HeightPt     float64
	CustomHeight bool
	Hidden       bool
	Collapsed    bool
	StyleID      int
	OutlineLevel int
}

// xlsxStreamColSpec 记录流式工作表首行前设置的列宽、样式、隐藏、折叠与分组大纲级别区间规格
type xlsxStreamColSpec struct {
	minCol       int
	maxCol       int
	widthChars   float64
	hasWidth     bool
	styleID      int
	hasStyle     bool
	hidden       bool
	hasHidden    bool
	collapsed    bool
	hasCollapsed bool
	outlineLevel int
	hasOutline   bool
}

// xlsxStreamHyperlink 记录流式工作表待Flush写出的单元格超链接条目
type xlsxStreamHyperlink struct {
	row      int
	col      int
	uri      string
	location string
	tooltip  string
	rid      string
}

// xlsxStreamSheetRecord 记录流式工作簿已创建或模板继承工作表的名称、部件路径、隐藏状态与页面设置
type xlsxStreamSheetRecord struct {
	name         string
	partPath     string
	relTarget    string
	origRID      string
	origSheetID  int
	isChartSheet bool
	replaced     bool
	writtenToOPC bool
	hidden       bool
	veryHidden   bool
	pageSetup    SheetPageSetup
}

// xlsxStreamPendingCellImage 保存流式工作表在Sheet XML关闭后待写入ZIP的单元格内嵌图片媒体数据
type xlsxStreamPendingCellImage struct {
	path string
	ext  string
	mime string
	data []byte
}

// xlsxStreamPartSnapshot 保存已流式写出XML部件的有界内存与自动溢盘只读快照供DuplicateSheet复用
type xlsxStreamPartSnapshot struct {
	wb       *WorkbookStreamWriter
	mem      []byte
	diskFile *os.File
	diskPath string
	size     int64
	overflow bool
	err      error
}

// xlsxStreamTeeWriter 将流式工作表XML同步写入底层OPC部件与快照存储
type xlsxStreamTeeWriter struct {
	dst  io.Writer
	snap *xlsxStreamPartSnapshot
}

// xlsxStreamWriteSST 实现带自动磁盘溢盘与有界去重哈希表的常数内存写侧共享字符串构建器
type xlsxStreamWriteSST struct {
	items            []xlsxSSItem
	index            map[string]int
	hashIndex        map[[2]uint64]int
	total            int
	uniqueCnt        int
	memBytes         int64
	tempDir          string
	disableTempFiles bool
	maxMemBytes      int64
	diskMode         bool
	spillFail        bool
	diskFile         *os.File
	diskPath         string
	diskBuf          *bufio.Writer
	encBuf           []byte
	baseOffset       int
	err              error
}

// xlsxStreamColStyleRange 记录流式读取工作表时<cols>定义的列样式闭区间
type xlsxStreamColStyleRange struct {
	minCol  int
	maxCol  int
	styleID int
}

// xlsxSSTCacheNode 记录磁盘模式共享字符串有界LRU缓存链表节点
type xlsxSSTCacheNode struct {
	idx   int
	item  xlsxSharedStringItem
	bytes int64
	prev  *xlsxSSTCacheNode
	next  *xlsxSSTCacheNode
}

// xlsxStreamSST 实现带自动磁盘临时文件回退与有界LRU缓存的常数内存共享字符串随机索引表
type xlsxStreamSST struct {
	items            []xlsxSharedStringItem
	memBytes         int64
	tempDir          string
	disableTempFiles bool
	maxMemBytes      int64
	diskMode         bool
	spillFail        bool
	diskFile         *os.File
	diskPath         string
	diskBuf          *bufio.Writer
	diskOff          int64
	offsets          []int64
	lengths          []uint32
	readBuf          []byte
	cache            map[int]*xlsxSSTCacheNode
	cacheHead        *xlsxSSTCacheNode
	cacheTail        *xlsxSSTCacheNode
	cacheBytes       int64
}

// WorkbookStreamWriter 提供O(1)常数内存的多工作表真流式XLSX写出器（支持模板覆写、磁盘溢盘SST与流式加密）
type WorkbookStreamWriter struct {
	cfg                    writeConfig
	opc                    *opcStreamWriter
	sink                   *ooxmlStreamSink
	sb                     *xlsxStyleBuilder
	ss                     *xlsxStreamWriteSST
	theme                  *Theme
	calcProps              *WorkbookCalcProperties
	view                   *WorkbookView
	codeName               string
	date1904               bool
	activeSheet            int
	hasActiveSheet         bool
	tabSelectedWritten     bool
	definedNames           []DefinedName
	protection             *WorkbookProtection
	fileSharing            *WorkbookFileSharing
	sheets                 []xlsxStreamSheetRecord
	curSheet               *SheetStreamWriter
	curPatcher             *SheetStreamPatcher
	pendingPatchers        []*SheetStreamPatcher
	dateStyleID            int
	dateTimeStyleID        int
	dateCustomStyleCache   map[int64]int
	checkboxStyleCache     map[int]int
	hasDynamicArray        bool
	richItems              []xlsxRichImageWriteItem
	richItemIdx            map[string]int
	wpsItems               []xlsxWPSCellImageWriteItem
	wpsHashByID            map[string][32]byte
	wpsAnonByHash          map[[32]byte]string
	wpsPairID              map[string]string
	allPersons             []WorkbookPerson
	personIDByAuthor       map[string]string
	personSeenID           map[string]bool
	personSeenUpper        map[string]bool
	usedCommentGUIDs       map[string]bool
	nextCommentGUIDSeq     int
	nextMentionGUIDSeq     int
	mediaPool              *xlsxMediaPool
	nextDrawingID          int
	nextCommentID          int
	nextThreadedCommentID  int
	nextVMLID              int
	nextTableID            int
	nextChartID            int
	nextChartExID          int
	nextChartStyleID       int
	nextSheetFileID        int
	nextChartSheetFileID   int
	nextPivotID            int
	nextPivotCacheID       int
	usedPivotCacheIDs      map[int]bool
	nextSlicerID           int
	nextTimelineID         int
	nextCtrlPropID         int
	nextQueryTableID       int
	nextActiveXID          int
	nextPrinterSettingsID  int
	writtenParts           map[string]*xlsxStreamPartSnapshot
	writtenPartMemBytes    int64
	usedTableNames         map[string]bool
	usedPivotNames         map[string]bool
	usedSlicerNames        map[string]bool
	usedTimelineNames      map[string]bool
	usedQueryTableNames    map[string]bool
	copyNamesLoaded        bool
	pivotCacheRefs         []xlsxPivotCacheWriteRef
	slicerCacheTargets     []string
	timelineCacheTargets   []string
	tplMode                bool
	tplStrict              bool
	tplReader              *Reader
	tplPkg                 *opcPackage
	tplWBPath              string
	tplWBContentType       string
	tplOrigWBXML           []byte
	tplStylesPath          string
	tplOrigStylesXML       []byte
	tplStyles              *xlsxStyles
	tplOrigSSTPath         string
	tplOrigSSTOpenTag      string
	tplOrigSSTCloseTag     string
	tplOrigSSTBody         []byte
	tplOrigSSTTail         []byte
	tplOrigSSTCount        int
	tplOrigSSTUnique       int
	tplSSTPlainIndex       map[string]int
	tplSSTReusedTotal      int
	tplOrigXfCount         int
	tplOrigFontCount       int
	tplOrigFillCount       int
	tplOrigBorderCount     int
	tplOrigDXFCount        int
	tplOrigNumFmtCount     int
	tplOrigMaxNumFmtID     int
	tplOrigPersonCount     int
	tplCellImagesPath      string
	tplOrigCellImagesXML   []byte
	tplOrigWPSNextRID      int
	tplOrigWPSNextObjID    int
	tplOrigMetaPath        string
	tplOrigMetaXML         []byte
	tplOrigCMCount         int
	tplOrigDACMIdx         int
	tplOrigPyCMIdx         int
	tplOrigVMCount         int
	tplOrigRichStructPath  string
	tplOrigRichStructXML   []byte
	tplOrigRichStructCount int
	tplOrigRichImgStruct   int
	tplOrigRichImgKeys     []string
	tplOrigRichValPath     string
	tplOrigRichValXML      []byte
	tplOrigRichValCount    int
	tplOrigRichRelPath     string
	tplOrigRichRelXML      []byte
	tplOrigRichRelCount    int
	tplOrigRichNextRID     int
	tplFPBPath             string
	tplOrigFPBXML          []byte
	tplNextSheetFileID     int
	tplNextChartSheetID    int
	tplNextSheetID         int
	tplNextWBRID           int
	tplOrigSheetIDs        []int
	tplReplacedParts       map[string]bool
	tplPatchedParts        map[string]bool
	tplDeletedParts        map[string]bool
	tplDeletedSheetIDs     map[int]bool
	tplDeletedWBRIDs       map[string]bool
	tplRenamedSheets       map[int]string
	tplRenamePairs         [][2]string
	tplSheetStates         map[int]string
	tplReusedMedia         map[string]bool
	tplAddedSheets         []xlsxStreamSheetRecord
	tplDataModified        bool
	bytesWritten           int64
	err                    error
	closed                 bool
}

// SheetStreamWriter 提供O(1)常数内存的单工作表逐行真流式XML写出器
type SheetStreamWriter struct {
	wb                  *WorkbookStreamWriter
	sheetIdx            int
	sheetPart           string
	cfg                 xlsxStreamSheetConfig
	pageSetup           SheetPageSetup
	dimension           string
	bw                  *bufio.Writer
	snap                *xlsxStreamPartSnapshot
	rowBuf              []byte
	headerWritten       bool
	flushed             bool
	closed              bool
	lastRow             int
	cols                []xlsxStreamColSpec
	outlineSummaryBelow *bool
	outlineSummaryRight *bool
	defColWidthPt       float64
	defRowHeightPt      float64
	merges              []CellRange
	mergeSet            map[CellRange]struct{}
	mergeRowBuckets     map[int][]int
	mergeLargeIdx       []int
	dataValidations     []DataValidation
	conditionalFormats  []ConditionalFormatting
	tables              []SheetTable
	charts              []SheetChart
	shapes              []SheetShape
	sparklineGroups     []SparklineGroup
	pivots              []PivotTable
	slicers             []SheetSlicer
	timelines           []SheetTimeline
	formControls        []SheetFormControl
	ignoredErrors       []SheetIgnoredError
	bgImage             []byte
	bgFormat            string
	hfImages            map[string]SheetHeaderFooterImage
	rowBreaks           []SheetPageBreak
	colBreaks           []SheetPageBreak
	hyperlinks          []xlsxStreamHyperlink
	images              []SheetImage
	pendingCellImages   []xlsxStreamPendingCellImage
	comments            []SheetComment
	xmlTagPfx           string
	nextRID             int
	err                 error
}

// SheetStreamPatcher 提供模板模式下的表内行级流式修补与{{key}}模板变量流式填充能力（原样保留模板表头、样式、图表、条件格式与公式）
type SheetStreamPatcher struct {
	wb               *WorkbookStreamWriter
	sheetIdx         int
	sheetPart        string
	cfg              xlsxStreamPatchConfig
	cellWriter       *SheetStreamWriter
	xmlTagPfx        string
	overrides        map[int]xlsxStreamPatchRow
	appends          []xlsxStreamPatchRow
	inheritColStyles map[int]int
	materializedSnap *xlsxStreamPartSnapshot
	materializedRels []opcRel
	flushed          bool
	closed           bool
	err              error
}

// SheetRowReader 提供O(1)常数内存的单工作表逐行真流式XLSX读取器（支持行跳过、行区间、列投影、按需图片/批注加载与原始高速模式）
type SheetRowReader struct {
	owner           *Reader
	xp              *xlsxProvider
	partPath        string
	cfg             xlsxSheetRowsConfig
	rc              io.ReadCloser
	sc              *xmlStreamScanner
	rawBuf          *[]byte
	styles          *xlsxStyles
	pal             *[64][3]uint8
	sst             *xlsxStreamSST
	ssLoaded        bool
	metaInfo        *xlsxMetadataInfo
	metaLoaded      bool
	richImages      map[int]CellImage
	richLoaded      bool
	wpsImages       map[string]CellImage
	wpsLoaded       bool
	hasMeta         bool
	hasCheckboxes   bool
	hasWPSImages    bool
	hyperlinks      map[xlsxMergeKey]xlsxStreamHyperlink
	rangeHyperlinks []xlsxSheetHyperlink
	hlPending       bool
	colStyles       []xlsxStreamColStyleRange
	colsMeta        []SheetColumnMeta
	colsLoaded      bool
	tables          []SheetTable
	tablesLoaded    bool
	comments        []SheetComment
	commentsLoaded  bool
	commentsByRow   map[int][]SheetComment
	commentsByCell  map[xlsxMergeKey][]SheetComment
	commentsIdxed   bool
	sharedMasters   map[int]xlsxSharedFormulaMaster
	merges          []CellRange
	mergesLoaded    bool
	inSheetData     bool
	sheetDataDone   bool
	skippedRows     int
	curRowIdx       int
	curRowHidden    bool
	curRowHeight    float64
	curRowOutline   int
	curRowStyle     *CellStyle
	curCells        []Cell
	curSparse       []xlsxStreamSparseCell
	styleFast       []xlsxStreamStyleFast
	err             error
	closed          bool
}

// xlsxStreamStyleFast 缓存流式读取中已解析样式索引对应的只读样式指针与数字格式类型标记
type xlsxStreamStyleFast struct {
	style      *CellStyle
	numFmtID   int
	numFmtCode string
	isGeneral  bool
	isDate     bool
	isCheckbox bool
	loaded     bool
}

// xlsxStreamSparseCell 记录流式读取当前行中的单个非空或投影命中的单元格及其0基列号
type xlsxStreamSparseCell struct {
	col          int
	cell         Cell
	rawBytes     []byte
	formulaBytes []byte
}

// xlsxStreamSharedSeg 表示拆分后单个连续存活共享公式矩形段的组号与行列边界
type xlsxStreamSharedSeg struct {
	si       int
	startRow int
	endRow   int
	startCol int
	endCol   int
}

// xlsxStreamOrphanShared 保存表修补覆写行中被移除或被子行截断的共享公式主格信息以供后续存活从格拆分提升
type xlsxStreamOrphanShared struct {
	masterRow      int
	masterCol      int
	formula        string
	hasRef         bool
	refRng         CellRange
	splitAfterRow  int
	canReuseOrigSI bool
	segs           []xlsxStreamSharedSeg
}

// xlsxStreamErrorVal 标识流式单元格中的Excel错误值以便写出t="e"错误节点
type xlsxStreamErrorVal string

// xlsxStreamDateSerial 标识流式单元格中的日期序列号以便在缺失日期样式时自动附加日期格式
type xlsxStreamDateSerial float64

// WithSheetStreamPageSetup 为流式工作表配置纸张、方向、页边距、缩放适应与页眉页脚
// 入参: ps 工作表页面设置
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamPageSetup(ps SheetPageSetup) SheetStreamOption {
	cp := ps
	if len(ps.PrintAreas) > 0 {
		cp.PrintAreas = append([]CellRange(nil), ps.PrintAreas...)
	}
	return func(c *xlsxStreamSheetConfig) {
		c.pageSetup = &cp
	}
}

// WithSheetStreamFreezePane 为流式工作表配置首部冻结行数与冻结列数
// 入参: rows 顶部冻结行数, cols 左侧冻结列数
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamFreezePane(rows, cols int) SheetStreamOption {
	return func(c *xlsxStreamSheetConfig) {
		c.hasFreeze = true
		c.freezeRows = max(0, rows)
		c.freezeCols = max(0, cols)
	}
}

// WithSheetStreamAutoFilter 为流式工作表配置自动筛选区域引用（如"A1:F100"）
// 入参: ref 自动筛选区域引用
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamAutoFilter(ref string) SheetStreamOption {
	trimmed := strings.TrimSpace(ref)
	return func(c *xlsxStreamSheetConfig) {
		c.autoFilter = trimmed
	}
}

// WithSheetStreamProtection 为流式工作表配置工作表保护权限与口令哈希
// 入参: prot 工作表保护配置
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamProtection(prot SheetProtection) SheetStreamOption {
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	clear(cp.Password)
	cp.Password = nil
	if err != nil {
		return func(c *xlsxStreamSheetConfig) {
			c.protErr = err
		}
	}
	cp.Hash = ph
	return func(c *xlsxStreamSheetConfig) {
		clone := cp
		clone.Hash = xlsxCloneProtectionHash(cp.Hash)
		c.protection = &clone
	}
}

// WithSheetStreamSharedStrings 控制流式工作表是否将文本写入共享字符串表，默认false使用inlineStr实现零内存膨胀
// 入参: enable 是否启用共享字符串表
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamSharedStrings(enable bool) SheetStreamOption {
	return func(c *xlsxStreamSheetConfig) {
		c.useSharedStrings = enable
	}
}

// WithSheetStreamDimension 为流式工作表预设数据维度引用（如"A1:Z1000"），将在写入工作表头时输出<dimension>
// 入参: ref 工作表数据维度引用
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamDimension(ref string) SheetStreamOption {
	trimmed := strings.TrimSpace(ref)
	return func(c *xlsxStreamSheetConfig) {
		c.dimension = trimmed
	}
}

// WithSheetStreamSplitPane 为流式工作表配置任意冻结或拆分窗格属性
// 入参: pane 窗格配置
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamSplitPane(pane SheetPane) SheetStreamOption {
	cp := pane
	return func(c *xlsxStreamSheetConfig) {
		clone := cp
		c.splitPane = &clone
	}
}

// WithSheetStreamView 为流式工作表配置视图缩放、零值/公式显示、大纲符号、从右到左与选区状态
// 入参: view 工作表视图配置
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamView(view SheetView) SheetStreamOption {
	cp := view
	if view.ShowRowColHeaders != nil {
		v := *view.ShowRowColHeaders
		cp.ShowRowColHeaders = &v
	}
	if view.ShowZeros != nil {
		v := *view.ShowZeros
		cp.ShowZeros = &v
	}
	if view.ShowOutlineSymbols != nil {
		v := *view.ShowOutlineSymbols
		cp.ShowOutlineSymbols = &v
	}
	return func(c *xlsxStreamSheetConfig) {
		clone := cp
		c.view = &clone
	}
}

// WithSheetStreamHidden 配置流式工作表的隐藏或深度隐藏状态
// 入参: hidden 是否普通隐藏, veryHidden 是否深度隐藏（优先于hidden）
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamHidden(hidden, veryHidden bool) SheetStreamOption {
	return func(c *xlsxStreamSheetConfig) {
		c.hidden = hidden
		c.veryHidden = veryHidden
		c.hasHidden = true
	}
}

// WithSheetStreamTabColor 为流式工作表设置页签颜色
// 入参: col 页签颜色
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamTabColor(col gfxgo.Color) SheetStreamOption {
	cp := col
	return func(c *xlsxStreamSheetConfig) {
		clone := cp
		c.tabColor = &clone
	}
}

// WithSheetStreamAutoFilterSpec 为流式工作表配置含列筛选条件与排序状态的完整自动筛选定义
// 入参: af 自动筛选完整配置
// 返回: SheetStreamOption 流式工作表配置选项
func WithSheetStreamAutoFilterSpec(af SheetAutoFilter) SheetStreamOption {
	cp := af
	return func(c *xlsxStreamSheetConfig) {
		clone := cp
		c.autoFilterSpec = &clone
	}
}

// WithSheetRowSkip 配置流式行读取器在返回首行前跳过前n条存在的行记录
// 入参: n 跳过行数
// 返回: SheetRowOption 流式行读取选项
func WithSheetRowSkip(n int) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		if n > 0 {
			c.skipRows = n
		}
	}
}

// WithSheetRowRange 配置流式行读取器仅读取0基闭区间[startRow,endRow]内的行（endRow<0表示无上限，越过endRow即提前停止）
// 入参: startRow 起始0基行号, endRow 结束0基行号（<0不限）
// 返回: SheetRowOption 流式行读取选项
func WithSheetRowRange(startRow, endRow int) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		c.hasRange = true
		c.startRow = max(0, startRow)
		c.endRow = endRow
	}
}

// WithSheetRowCols 配置流式行读取器仅解析并保留指定的0基列集合，跳过无关列
// 入参: cols 需要读取的0基列号列表
// 返回: SheetRowOption 流式行读取选项
func WithSheetRowCols(cols ...int) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		if len(cols) == 0 {
			return
		}
		if c.colSet == nil {
			c.colSet = make(map[int]bool, len(cols))
		}
		for _, col := range cols {
			if col >= 0 {
				c.colSet[col] = true
			}
		}
	}
}

// WithSheetRowRawMode 配置流式行读取器启用原始高速模式（跳过数字格式渲染与样式对象克隆，极限降低内存与CPU开销）
// 入参: raw 是否启用原始模式
// 返回: SheetRowOption 流式行读取选项
func WithSheetRowRawMode(raw bool) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		c.rawMode = raw
	}
}

// WithSheetRowImages 配置流式行读取器是否按需加载单元格内嵌图片(RichData与WPS DISPIMG)
// 入参: enable 是否开启单元格内嵌图片按需加载
// 返回: SheetRowOption 流式行读取配置选项
func WithSheetRowImages(enable bool) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		c.hasImagesOpt = true
		c.loadImages = enable
	}
}

// WithSheetRowComments 配置流式行读取器是否按需加载并按行/坐标索引工作表批注(传统批注与对话式批注)
// 入参: enable 是否开启批注按需加载
// 返回: SheetRowOption 流式行读取配置选项
func WithSheetRowComments(enable bool) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		c.loadComments = enable
	}
}

// WithSheetRowMaxDenseCols 配置Cells与Values返回稠密切片时的最大列数上限（0采用默认防OOM上限65536，负值表示不限；SparseCells始终保留全部合法列）
// 入参: maxCols 最大稠密列数上限
// 返回: SheetRowOption 流式行读取配置选项
func WithSheetRowMaxDenseCols(maxCols int) SheetRowOption {
	return func(c *xlsxSheetRowsConfig) {
		c.maxDenseCols = maxCols
	}
}

// WithSheetStreamPatchVars 配置模板工作表流式修补器要替换的{{key}}模板变量映射
// 入参: vars 变量名到替换值的映射(整格纯占位符支持原生数值、布尔与时间类型)
// 返回: SheetStreamPatchOption 修补器配置选项
func WithSheetStreamPatchVars(vars map[string]any) SheetStreamPatchOption {
	cp := make(map[string]any, len(vars))
	for k, v := range vars {
		cp[k] = v
	}
	return func(c *xlsxStreamPatchConfig) {
		c.vars = cp
	}
}

// WithSheetStreamPatchInheritRowStyle 配置模板修补器在覆写或追加数据行时按列继承指定模板0基行的单元格样式
// 入参: row 模板样式参考0基行号
// 返回: SheetStreamPatchOption 修补器配置选项
func WithSheetStreamPatchInheritRowStyle(row int) SheetStreamPatchOption {
	return func(c *xlsxStreamPatchConfig) {
		if row >= 0 {
			c.hasInheritRow = true
			c.inheritRow = row
		}
	}
}

// WithSheetStreamPatchSharedStrings 配置模板修补器写出新增字符串单元格时是否使用共享字符串表
// 入参: use 是否使用共享字符串表
// 返回: SheetStreamPatchOption 修补器配置选项
func WithSheetStreamPatchSharedStrings(use bool) SheetStreamPatchOption {
	return func(c *xlsxStreamPatchConfig) {
		c.useSharedStr = use
	}
}

// NewWorkbookStreamWriter 创建支持明文直出与流式加密的O(1)常数内存XLSX工作簿流式写出器
// 入参: w 目标输出流, opts 写出配置选项
// 返回: *WorkbookStreamWriter 工作簿流式写出器, error 参数或初始化错误
func NewWorkbookStreamWriter(w io.Writer, opts ...WriteOption) (*WorkbookStreamWriter, error) {
	if w == nil {
		return nil, fmt.Errorf("%w: destination writer", ErrNilArgument)
	}
	cfg := applyWriteOptions(opts)
	if err := cfg.validate(); err != nil {
		clear(cfg.encryption.Password)
		cfg.encryption.Password = nil
		return nil, err
	}
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		clear(cfg.encryption.Password)
		cfg.encryption.Password = nil
		return nil, err
	}
	opc := newOPCStreamWriter(sink)
	opc.stripMacros = cfg.stripMacros
	if cfg.hasCompressionLevel {
		opc.setCompressionLevel(cfg.compressionLevel)
	}
	props := DocumentProperties{Application: "xiaoqidun/ooxgo"}
	if cfg.hasProps {
		props = cfg.props
	}
	opc.SetProperties(props)
	opc.AddRootRel("rId1", relTypeOfficeDocument, "xl/workbook.xml")
	return &WorkbookStreamWriter{
		cfg:                   cfg,
		opc:                   opc,
		sink:                  sink,
		sb:                    xlsxNewStyleBuilder("", "", 0),
		dateStyleID:           -1,
		dateTimeStyleID:       -1,
		dateCustomStyleCache:  make(map[int64]int),
		checkboxStyleCache:    make(map[int]int),
		richItemIdx:           make(map[string]int),
		wpsHashByID:           make(map[string][32]byte),
		wpsAnonByHash:         make(map[[32]byte]string),
		wpsPairID:             make(map[string]string),
		personIDByAuthor:      make(map[string]string),
		personSeenID:          make(map[string]bool),
		personSeenUpper:       make(map[string]bool),
		usedCommentGUIDs:      make(map[string]bool),
		mediaPool:             xlsxNewMediaPool(nil),
		nextDrawingID:         1,
		nextCommentID:         1,
		nextThreadedCommentID: 1,
		nextVMLID:             1,
		nextTableID:           1,
		nextChartID:           1,
		nextChartExID:         1,
		nextChartStyleID:      1,
		nextSheetFileID:       1,
		nextChartSheetFileID:  1,
		nextPivotID:           1,
		nextPivotCacheID:      1,
		usedPivotCacheIDs:     make(map[int]bool),
		nextSlicerID:          1,
		nextTimelineID:        1,
		nextCtrlPropID:        1,
		nextQueryTableID:      1,
		nextActiveXID:         1,
		nextPrinterSettingsID: 1,
		writtenParts:          make(map[string]*xlsxStreamPartSnapshot),
	}, nil
}

// NewWorkbookStreamWriterFromReader 以已有打开的XLSX模板Reader为底本创建流式写出器，原样流式保留封面、公式表、图表、宏、样式与主题，仅对通过ReplaceSheet/NewSheet指定的目标工作表执行常数内存流式写出
// 入参: w 目标输出流, src 已打开的模板XLSX读取器（须在Close前保持打开）, opts 写出配置选项
// 返回: *WorkbookStreamWriter 模板流式写出器, error 参数、格式或初始化错误
func NewWorkbookStreamWriterFromReader(w io.Writer, src *Reader, opts ...WriteOption) (*WorkbookStreamWriter, error) {
	if w == nil || src == nil {
		return nil, fmt.Errorf("%w: writer or reader", ErrNilArgument)
	}
	checkCfg := applyWriteOptions(opts)
	checkErr := checkCfg.validate()
	clear(checkCfg.encryption.Password)
	checkCfg.encryption.Password = nil
	if checkErr != nil {
		return nil, checkErr
	}
	if !src.acquireRead() {
		return nil, os.ErrClosed
	}
	releaseOnErr := true
	defer func() {
		if releaseOnErr {
			src.releaseRead()
		}
	}()
	xp, ok := src.provider.(*xlsxProvider)
	if !ok || xp == nil || xp.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	sw, err := NewWorkbookStreamWriter(w, opts...)
	if err != nil {
		return nil, err
	}
	sw.tplReader = src
	releaseOnErr = false
	wbPath := xp.wbPath
	if wbPath == "" {
		wbPath = xlsxFindWorkbookPath(xp.pkg)
	}
	wbXML, err := xp.pkg.readPart(wbPath)
	if err != nil {
		sw.Abort()
		return nil, err
	}
	wbCT := resolveMainContentType(FormatXLSX, sw.cfg, xp.pkg.contentType(wbPath))
	sw.tplMode = true
	sw.tplStrict = xp.pkg.isStrictOOXML()
	sw.tplPkg = xp.pkg
	sw.tplWBPath = wbPath
	sw.tplWBContentType = wbCT
	sw.tplOrigWBXML = wbXML
	sw.date1904 = xp.date1904
	sw.tplReplacedParts = make(map[string]bool)
	sw.tplPatchedParts = make(map[string]bool)
	sw.tplDeletedParts = make(map[string]bool)
	sw.tplDeletedSheetIDs = make(map[int]bool)
	sw.tplDeletedWBRIDs = make(map[string]bool)
	sw.tplRenamedSheets = make(map[int]string)
	sw.tplSheetStates = make(map[int]string)
	sw.tplReusedMedia = make(map[string]bool)
	sw.tplNextSheetFileID = 1
	sw.tplNextChartSheetID = 1
	sw.tplNextSheetID = 1
	sw.tplNextWBRID = 1
	sw.tplOrigRichImgStruct = -1
	sw.mediaPool = xlsxNewMediaPool(xp.pkg)
	if stylesPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelStyles, "xl/styles.xml"); stylesPath != "" {
		sw.tplStylesPath = stylesPath
		origStyles, serr := xp.pkg.readPart(stylesPath)
		if serr != nil && !errors.Is(serr, ErrPartNotFound) {
			sw.Abort()
			return nil, serr
		}
		if serr == nil && len(origStyles) > 0 {
			sw.tplOrigStylesXML = origStyles
			sw.tplStyles = xp.loadStyles()
			var cntErr error
			sw.tplOrigXfCount, sw.tplOrigFontCount, sw.tplOrigFillCount, sw.tplOrigBorderCount, sw.tplOrigDXFCount, sw.tplOrigNumFmtCount, sw.tplOrigMaxNumFmtID, cntErr = xlsxStreamCountStylesSectionsCheckedWithPkg(origStyles, xp.pkg)
			if cntErr != nil {
				sw.Abort()
				return nil, cntErr
			}
			if sw.tplOrigMaxNumFmtID >= sw.sb.nextNumFmtID {
				sw.sb.nextNumFmtID = sw.tplOrigMaxNumFmtID + 1
			}
		}
	}
	if sstPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelSharedStrings, "xl/sharedStrings.xml"); sstPath != "" {
		sstRaw, sstErr := xp.pkg.readPart(sstPath)
		if sstErr != nil && !errors.Is(sstErr, ErrPartNotFound) {
			sw.Abort()
			return nil, sstErr
		}
		if sstErr == nil && len(sstRaw) > 0 {
			sw.tplOrigSSTPath = sstPath
			sw.tplSSTPlainIndex = make(map[string]int)
			if osPos, oePos, csPos, cePos, fullName, selfClose, found := xlsxStreamFindXMLElementBytes(sstRaw, "sst"); found {
				if selfClose {
					openBytes := sstRaw[osPos:oePos]
					if bytes.HasSuffix(openBytes, []byte("/>")) {
						sw.tplOrigSSTOpenTag = string(openBytes[:len(openBytes)-2]) + ">"
					} else {
						sw.tplOrigSSTOpenTag = string(openBytes)
					}
					sw.tplOrigSSTCloseTag = "</" + string(fullName) + ">"
				} else if csPos >= oePos {
					sw.tplOrigSSTOpenTag = string(sstRaw[osPos:oePos])
					sw.tplOrigSSTCloseTag = string(sstRaw[csPos:cePos])
					if eos, _, _, _, _, _, hasExt := xlsxStreamFindDirectChildXMLElementBytes(sstRaw, "extLst"); hasExt && eos >= oePos && eos <= csPos {
						sw.tplOrigSSTBody = append([]byte(nil), sstRaw[oePos:eos]...)
						sw.tplOrigSSTTail = append([]byte(nil), sstRaw[eos:csPos]...)
					} else {
						sw.tplOrigSSTBody = append([]byte(nil), sstRaw[oePos:csPos]...)
					}
				}
			}
			ssc := newXMLStreamScanner(bytes.NewReader(sstRaw))
			ssc.applyOPCPackageLimits(xp.pkg)
			idx := 0
			for ssc.next() {
				ev := ssc.event()
				if ev != xmlStart && ev != xmlSelfClose {
					continue
				}
				switch string(ssc.localName()) {
				case "sst":
					if c, okC := parseIntBytes(xlsxStreamAttrBytes(ssc, "count")); okC && c > 0 {
						sw.tplOrigSSTCount = int(c)
					}
				case "si":
					if ev == xmlStart {
						txt, runs, phon := xlsxStreamScanRichStringBlock(ssc, xp.theme, nil)
						if len(runs) == 0 && phon == "" {
							if _, exists := sw.tplSSTPlainIndex[txt]; !exists {
								sw.tplSSTPlainIndex[txt] = idx
							}
						}
					} else {
						if _, exists := sw.tplSSTPlainIndex[""]; !exists {
							sw.tplSSTPlainIndex[""] = idx
						}
					}
					idx++
				}
			}
			if serr := ssc.err(); serr != nil {
				sw.Abort()
				return nil, serr
			}
			sw.tplOrigSSTUnique = idx
			if sw.tplOrigSSTCount < idx {
				sw.tplOrigSSTCount = idx
			}
		}
	}
	if wbRels, rerr := xp.pkg.relsFor(wbPath); rerr == nil {
		for rid := range wbRels {
			if strings.HasPrefix(rid, "rId") {
				if n, nerr := strconv.Atoi(rid[3:]); nerr == nil && n >= sw.tplNextWBRID {
					sw.tplNextWBRID = n + 1
				}
			}
		}
	}
	if personPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelPersons, "xl/persons/person.xml"); personPath != "" {
		if pRaw, perr := xp.pkg.readPart(personPath); perr == nil && len(pRaw) > 0 {
			origPersons, _ := xlsxParsePersonsXML(pRaw)
			for _, p := range origPersons {
				upper := strings.ToUpper(p.ID)
				if p.ID != "" && !sw.personSeenUpper[upper] {
					sw.personSeenID[p.ID] = true
					sw.personSeenUpper[upper] = true
					sw.allPersons = append(sw.allPersons, p)
					if p.DisplayName != "" {
						if _, ok := sw.personIDByAuthor[p.DisplayName]; !ok {
							sw.personIDByAuthor[p.DisplayName] = p.ID
						}
					}
				}
			}
			sw.tplOrigPersonCount = len(sw.allPersons)
		}
	}
	if ciPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelWPSCellImages, "xl/cellimages.xml"); ciPath != "" {
		if ciRaw, cierr := xp.pkg.readPart(ciPath); cierr == nil && len(ciRaw) > 0 {
			sw.tplCellImagesPath = ciPath
			sw.tplOrigCellImagesXML = ciRaw
			sw.tplOrigWPSNextRID = 1
			sw.tplOrigWPSNextObjID = 2
			if ciRels, rerr := xp.pkg.relsFor(ciPath); rerr == nil {
				for rid := range ciRels {
					if strings.HasPrefix(rid, "rId") {
						if n, nerr := strconv.Atoi(rid[3:]); nerr == nil && n >= sw.tplOrigWPSNextRID {
							sw.tplOrigWPSNextRID = n + 1
						}
					}
				}
			}
			csc := newXMLScanner(ciRaw)
			for csc.next() {
				if (csc.kind == xmlStart || csc.kind == xmlSelfClose) && csc.isLocal("cNvPr") {
					if oid, ok := parseIntBytes(attrOrEmpty(csc, "id")); ok && int(oid) >= sw.tplOrigWPSNextObjID {
						sw.tplOrigWPSNextObjID = int(oid) + 1
					}
				}
			}
			if wpsImgs, _ := xlsxParseWPSCellImages(xp.pkg, wbPath); len(wpsImgs) > 0 {
				for id, ci := range wpsImgs {
					if id != "" && len(ci.Data) > 0 {
						sw.wpsHashByID[id] = sha256.Sum256(ci.Data)
					}
				}
			}
		}
	}
	if metaPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelMetadata, "xl/metadata.xml"); metaPath != "" {
		if mRaw, merr := xp.pkg.readPart(metaPath); merr == nil && len(mRaw) > 0 {
			sw.tplOrigMetaPath = metaPath
			sw.tplOrigMetaXML = mRaw
			mInfo := xlsxParseMetadataXML(mRaw)
			for cm := range mInfo.dynamicArrayCM {
				if sw.tplOrigDACMIdx == 0 || cm < sw.tplOrigDACMIdx {
					sw.tplOrigDACMIdx = cm
				}
			}
			for cm := range mInfo.pythonCM {
				if sw.tplOrigPyCMIdx == 0 || cm < sw.tplOrigPyCMIdx {
					sw.tplOrigPyCMIdx = cm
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
							sw.tplOrigCMCount++
						} else if sec == "valueMetadata" {
							sw.tplOrigVMCount++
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
	if rsPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelRichValueStruct, "xl/richData/rdrichvaluestructure.xml"); rsPath != "" {
		if rsRaw, rserr := xp.pkg.readPart(rsPath); rserr == nil && len(rsRaw) > 0 {
			sw.tplOrigRichStructPath = rsPath
			sw.tplOrigRichStructXML = rsRaw
			rsc := newXMLScanner(rsRaw)
			inImgS := false
			for rsc.next() {
				switch rsc.kind {
				case xmlStart, xmlSelfClose:
					if rsc.isLocal("s") {
						isLocalImg := strings.EqualFold(rsc.attrValue("t"), "_localImage") && sw.tplOrigRichImgStruct < 0
						if isLocalImg {
							sw.tplOrigRichImgStruct = sw.tplOrigRichStructCount
							inImgS = rsc.kind == xmlStart
						}
						sw.tplOrigRichStructCount++
					} else if inImgS && rsc.isLocal("k") {
						sw.tplOrigRichImgKeys = append(sw.tplOrigRichImgKeys, rsc.attrValue("n"))
					}
				case xmlEnd:
					if inImgS && rsc.isLocal("s") {
						inImgS = false
					}
				}
			}
		}
	}
	if rvPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelRichValue, "xl/richData/rdrichvalue.xml"); rvPath != "" {
		if rvRaw, rverr := xp.pkg.readPart(rvPath); rverr == nil && len(rvRaw) > 0 {
			sw.tplOrigRichValPath = rvPath
			sw.tplOrigRichValXML = rvRaw
			rvsc := newXMLScanner(rvRaw)
			for rvsc.next() {
				if (rvsc.kind == xmlStart || rvsc.kind == xmlSelfClose) && rvsc.isLocal("rv") {
					sw.tplOrigRichValCount++
				}
			}
		}
	}
	if rrPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelRichValueRel, "xl/richData/richValueRel.xml"); rrPath != "" {
		if rrRaw, rrerr := xp.pkg.readPart(rrPath); rrerr == nil && len(rrRaw) > 0 {
			sw.tplOrigRichRelPath = rrPath
			sw.tplOrigRichRelXML = rrRaw
			sw.tplOrigRichNextRID = 1
			if rRels, rerr := xp.pkg.relsFor(rrPath); rerr == nil {
				for rid := range rRels {
					if strings.HasPrefix(rid, "rId") {
						if n, nerr := strconv.Atoi(rid[3:]); nerr == nil && n >= sw.tplOrigRichNextRID {
							sw.tplOrigRichNextRID = n + 1
						}
					}
				}
			}
			rrsc := newXMLScanner(rrRaw)
			for rrsc.next() {
				if (rrsc.kind == xmlStart || rrsc.kind == xmlSelfClose) && rrsc.isLocal("rel") {
					sw.tplOrigRichRelCount++
				}
			}
		}
	}
	if fpbPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelFeaturePropertyBag, "xl/featurePropertyBag/featurePropertyBag.xml"); fpbPath != "" {
		if fpbRaw, ferr := xp.pkg.readPart(fpbPath); ferr == nil && len(fpbRaw) > 0 {
			sw.tplFPBPath = fpbPath
			sw.tplOrigFPBXML = fpbRaw
		}
	}
	origSheetIDByName := make(map[string]int, len(xp.sheets))
	origSheetRIDByName := make(map[string]string, len(xp.sheets))
	strippedMacroRIDs := make(map[string]bool)
	if sw.cfg.stripMacros {
		if wbRels, rerr := xp.pkg.relsFor(wbPath); rerr == nil {
			for rid, rel := range wbRels {
				if isOPCMacroRel(xp.pkg, wbPath, rel) || xlsxIsMacroOrDialogSheetRel(xp.pkg, wbPath, rel) {
					strippedMacroRIDs[rid] = true
					sw.tplDeletedWBRIDs[rid] = true
					if !strings.EqualFold(rel.TargetMode, "External") && rel.Target != "" {
						tgt := normalizeOPCPartName(xp.pkg.resolveTarget(wbPath, rel.Target))
						if tgt != "" {
							sw.tplDeletedParts[tgt] = true
						}
					}
				}
			}
		}
	}
	wsc := newXMLScanner(wbXML)
	for wsc.next() {
		if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("sheet") {
			sName := decodeXString(wsc.attrValue("name"))
			rid := xlsxAttrRelID(wsc, "id")
			sidVal := 0
			if sid, ok := parseIntBytes(attrOrEmpty(wsc, "sheetId")); ok && sid > 0 {
				sidVal = int(sid)
				if sidVal >= sw.tplNextSheetID {
					sw.tplNextSheetID = sidVal + 1
				}
				if sName != "" {
					origSheetIDByName[strings.ToLower(sName)] = sidVal
				}
			}
			if rid != "" && sName != "" {
				origSheetRIDByName[strings.ToLower(sName)] = rid
			}
			if sw.cfg.stripMacros && rid != "" && strippedMacroRIDs[rid] && sidVal > 0 {
				sw.tplDeletedSheetIDs[sidVal] = true
			}
		} else if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("workbookView") {
			if at, ok := parseIntBytes(attrOrEmpty(wsc, "activeTab")); ok {
				sw.activeSheet = int(at)
			}
		} else if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("pivotCache") {
			if cid, ok := parseIntBytes(attrOrEmpty(wsc, "cacheId")); ok && cid > 0 {
				sw.usedPivotCacheIDs[int(cid)] = true
				if int(cid) >= sw.nextPivotCacheID {
					sw.nextPivotCacheID = int(cid) + 1
				}
			}
		}
	}
	extractNum := func(path, prefix, suffix string) int {
		low := strings.ToLower(path)
		if !strings.HasPrefix(low, prefix) || !strings.HasSuffix(low, suffix) {
			return 0
		}
		mid := low[len(prefix) : len(low)-len(suffix)]
		n, _ := strconv.Atoi(mid)
		return n
	}
	for _, p := range xp.pkg.listParts() {
		if n := extractNum(p, "xl/worksheets/sheet", ".xml"); n >= sw.tplNextSheetFileID {
			sw.tplNextSheetFileID = n + 1
		}
		if n := extractNum(p, "xl/chartsheets/sheet", ".xml"); n >= sw.tplNextChartSheetID {
			sw.tplNextChartSheetID = n + 1
		}
		if n := extractNum(p, "xl/drawings/drawing", ".xml"); n >= sw.nextDrawingID {
			sw.nextDrawingID = n + 1
		}
		if n := extractNum(p, "xl/drawings/vmldrawing", ".vml"); n >= sw.nextVMLID {
			sw.nextVMLID = n + 1
		}
		if n := extractNum(p, "xl/comments", ".xml"); n >= sw.nextCommentID {
			sw.nextCommentID = n + 1
		}
		if n := extractNum(p, "xl/threadedcomments/threadedcomment", ".xml"); n >= sw.nextThreadedCommentID {
			sw.nextThreadedCommentID = n + 1
		}
		if strings.HasPrefix(strings.ToLower(p), "xl/threadedcomments/") && strings.HasSuffix(strings.ToLower(p), ".xml") {
			if tcRaw, terr := xp.pkg.readPart(p); terr == nil && len(tcRaw) > 0 {
				for _, tc := range xlsxParseThreadedCommentsXML(tcRaw, nil) {
					if tc.ID != "" {
						sw.usedCommentGUIDs[strings.ToUpper(tc.ID)] = true
					}
					if tc.ParentID != "" {
						sw.usedCommentGUIDs[strings.ToUpper(tc.ParentID)] = true
					}
					for _, mt := range tc.Mentions {
						if mt.MentionID != "" {
							sw.usedCommentGUIDs[strings.ToUpper(mt.MentionID)] = true
						}
					}
				}
			}
		}
		if n := extractNum(p, "xl/tables/table", ".xml"); n >= sw.nextTableID {
			sw.nextTableID = n + 1
		}
		if strings.HasPrefix(strings.ToLower(p), "xl/tables/") && strings.HasSuffix(strings.ToLower(p), ".xml") {
			if tRaw, terr := xp.pkg.readPart(p); terr == nil && len(tRaw) > 0 {
				if tid := xlsxStreamScanTableID(xp.pkg, tRaw); tid >= sw.nextTableID {
					sw.nextTableID = tid + 1
				}
			}
		}
		if n := extractNum(p, "xl/charts/chart", ".xml"); n >= sw.nextChartID {
			sw.nextChartID = n + 1
		}
		if n := extractNum(p, "xl/charts/chartex", ".xml"); n >= sw.nextChartExID {
			sw.nextChartExID = n + 1
		}
		if n := extractNum(p, "xl/charts/style", ".xml"); n >= sw.nextChartStyleID {
			sw.nextChartStyleID = n + 1
		}
		if n := extractNum(p, "xl/charts/colors", ".xml"); n >= sw.nextChartStyleID {
			sw.nextChartStyleID = n + 1
		}
		if n := extractNum(p, "xl/pivottables/pivottable", ".xml"); n >= sw.nextPivotID {
			sw.nextPivotID = n + 1
		}
		if n := extractNum(p, "xl/pivotcache/pivotcachedefinition", ".xml"); n >= sw.nextPivotID {
			sw.nextPivotID = n + 1
		}
		if n := extractNum(p, "xl/pivotcache/pivotcacherecords", ".xml"); n >= sw.nextPivotID {
			sw.nextPivotID = n + 1
		}
		if n := extractNum(p, "xl/slicers/slicer", ".xml"); n >= sw.nextSlicerID {
			sw.nextSlicerID = n + 1
		}
		if n := extractNum(p, "xl/slicercaches/slicercache", ".xml"); n >= sw.nextSlicerID {
			sw.nextSlicerID = n + 1
		}
		if n := extractNum(p, "xl/timelines/timeline", ".xml"); n >= sw.nextTimelineID {
			sw.nextTimelineID = n + 1
		}
		if n := extractNum(p, "xl/timelinecaches/timelinecache", ".xml"); n >= sw.nextTimelineID {
			sw.nextTimelineID = n + 1
		}
		if n := extractNum(p, "xl/ctrlprops/ctrlprop", ".xml"); n >= sw.nextCtrlPropID {
			sw.nextCtrlPropID = n + 1
		}
		if n := extractNum(p, "xl/querytables/querytable", ".xml"); n >= sw.nextQueryTableID {
			sw.nextQueryTableID = n + 1
		}
		if n := extractNum(p, "xl/activex/activex", ".xml"); n >= sw.nextActiveXID {
			sw.nextActiveXID = n + 1
		}
		if n := extractNum(p, "xl/activex/activex", ".bin"); n >= sw.nextActiveXID {
			sw.nextActiveXID = n + 1
		}
		if n := extractNum(p, "xl/printersettings/printersettings", ".bin"); n >= sw.nextPrinterSettingsID {
			sw.nextPrinterSettingsID = n + 1
		}
	}
	scannedTables := make(map[string]bool)
	for _, sm := range xp.sheets {
		if sm == nil || sm.partPath == "" {
			continue
		}
		if tRels, terr := xp.pkg.relsByType(sm.partPath, relTypeTable); terr == nil {
			for _, tr := range tRels {
				tp := xp.pkg.resolveTarget(sm.partPath, tr.Target)
				lowTP := normalizeOPCPartName(tp)
				if lowTP == "" || scannedTables[lowTP] {
					continue
				}
				scannedTables[lowTP] = true
				if tRaw, rerr := xp.pkg.readPart(tp); rerr == nil && len(tRaw) > 0 {
					if tid := xlsxStreamScanTableID(xp.pkg, tRaw); tid >= sw.nextTableID {
						sw.nextTableID = tid + 1
					}
				}
			}
		}
	}
	origActiveSheet := sw.activeSheet
	remappedActive := -1
	for i, sm := range xp.sheets {
		sid := origSheetIDByName[strings.ToLower(sm.name)]
		if sid <= 0 {
			sid = i + 1
		}
		if sid >= sw.tplNextSheetID {
			sw.tplNextSheetID = sid + 1
		}
		origRID := origSheetRIDByName[strings.ToLower(sm.name)]
		if sw.cfg.stripMacros && (xlsxIsMacroOrDialogSheetPart(sm.partPath) || (origRID != "" && strippedMacroRIDs[origRID])) {
			sw.tplDeletedSheetIDs[sid] = true
			if origRID != "" {
				sw.tplDeletedWBRIDs[origRID] = true
			}
			if sm.partPath != "" {
				sw.tplDeletedParts[normalizeOPCPartName(sm.partPath)] = true
			}
			continue
		}
		if i == origActiveSheet {
			remappedActive = len(sw.sheets)
		}
		sw.tplOrigSheetIDs = append(sw.tplOrigSheetIDs, sid)
		sw.sheets = append(sw.sheets, xlsxStreamSheetRecord{
			name:         sm.name,
			partPath:     sm.partPath,
			origRID:      origRID,
			origSheetID:  sid,
			isChartSheet: sm.isChartSheet,
			hidden:       sm.hidden,
			veryHidden:   sm.veryHidden,
			pageSetup:    DefaultSheetPageSetup(),
		})
	}
	if sw.cfg.stripMacros && len(sw.tplDeletedSheetIDs) > 0 {
		if remappedActive >= 0 {
			sw.activeSheet = remappedActive
		} else {
			sw.activeSheet = 0
		}
		sw.hasActiveSheet = true
	}
	return sw, nil
}

// xlsxNewStreamWriteSSTWithConfig 按指定临时文件与内存预算配置创建写侧共享字符串构建器
// 入参: tempDir 临时文件目录(空用系统默认), disableTempFiles 是否禁止写临时文件, maxMemBytes 内存模式硬上限字节数(0采用默认上限,<0不限)
// 返回: *xlsxStreamWriteSST 写侧共享字符串构建器
func xlsxNewStreamWriteSSTWithConfig(tempDir string, disableTempFiles bool, maxMemBytes int64) *xlsxStreamWriteSST {
	return &xlsxStreamWriteSST{
		index:            make(map[string]int),
		tempDir:          tempDir,
		disableTempFiles: disableTempFiles,
		maxMemBytes:      maxMemBytes,
	}
}

// xlsxStreamWriteSITHash 计算字符串的双64位独立哈希值供溢盘后低内存去重使用
// 入参: s 目标字符串
// 返回: [2]uint64 128位双哈希键
func xlsxStreamWriteSITHash(s string) [2]uint64 {
	var h1 uint64 = 14695981039346656037
	var h2 uint64 = 1099511628211 ^ 0x9e3779b97f4a7c15
	for i := 0; i < len(s); i++ {
		b := uint64(s[i])
		h1 ^= b
		h1 *= 1099511628211
		h2 = (h2 << 5) + h2 + b + 1315423911
	}
	return [2]uint64{h1, h2}
}

// xlsxStreamEncodeSIXML 将单条共享字符串条目序列化为<si>...</si> XML片段追加至目标缓冲（支持<rPh>注音读音文本）
// 入参: buf 目标字节缓冲, plain 纯文本内容, runs 可选富文本片段切片, phonetic 可选注音读音文本
// 返回: []byte 追加<si>节点后的字节切片
func xlsxStreamEncodeSIXML(buf []byte, plain string, runs []CellRichRun, phonetic string) []byte {
	if len(runs) > 0 {
		buf = append(buf, `<si>`...)
		buf = xlsxWriteRichRunsXML(buf, runs)
		if phonetic != "" {
			baseLen := 0
			for _, r := range runs {
				baseLen += xlsxUTF16Len(r.Text)
			}
			buf = xlsxAppendPhoneticXML(buf, phonetic, baseLen)
		}
		return append(buf, `</si>`...)
	}
	enc := encodeXString(plain)
	buf = append(buf, `<si><t`...)
	if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
		buf = append(buf, ` xml:space="preserve"`...)
	}
	buf = append(buf, '>')
	buf = appendXMLEscaped(buf, enc)
	buf = append(buf, `</t>`...)
	if phonetic != "" {
		buf = xlsxAppendPhoneticXML(buf, phonetic, xlsxUTF16Len(plain))
	}
	return append(buf, `</si>`...)
}

// xlsxStreamFindTemplatePart 按关系类型或回退路径在模板OPC包中查找已有部件路径
// 入参: pkg 模板只读OPC包, wbPath 工作簿部件路径, relType 关系类型URI, fallback 默认回退路径
// 返回: string 命中的部件规范路径（未找到为空串）
func xlsxStreamFindTemplatePart(pkg *opcPackage, wbPath, relType, fallback string) string {
	if pkg == nil {
		return ""
	}
	if relType != "" {
		if r, ok := pkg.firstRelByType(wbPath, relType); ok {
			if p := pkg.resolveTarget(wbPath, r.Target); p != "" && pkg.hasPart(p) {
				return p
			}
		}
	}
	if fallback != "" && pkg.hasPart(fallback) {
		return fallback
	}
	return ""
}

// xlsxStreamScanTableID 流式扫描表格部件XML根元素<table id="...">属性并返回正整数表格ID
// 入参: pkg 模板只读OPC包(可为nil), raw 表格部件XML原始字节
// 返回: int 解析得到的正整数表格ID（未找到或无效返回0）
func xlsxStreamScanTableID(pkg *opcPackage, raw []byte) int {
	if len(raw) == 0 {
		return 0
	}
	sc := newXMLStreamScanner(bytes.NewReader(raw))
	sc.applyOPCPackageLimits(pkg)
	for sc.next() {
		ev := sc.event()
		if (ev == xmlStart || ev == xmlSelfClose) && sc.isLocal("table") {
			if tid, ok := parseIntBytes(xlsxStreamAttrBytes(sc, "id")); ok && tid > 0 {
				return int(tid)
			}
			return 0
		}
	}
	return 0
}

// xlsxStreamCountStylesSectionsChecked 统计模板styles.xml各节条目数与最大numFmtId并传播底层扫描错误
// 入参: stylesXML 模板styles.xml原始字节切片
// 返回: int cellXfs数, int fonts数, int fills数, int borders数, int dxfs数, int numFmts数, int 最大numFmtId, error XML扫描错误
func xlsxStreamCountStylesSectionsChecked(stylesXML []byte) (int, int, int, int, int, int, int, error) {
	return xlsxStreamCountStylesSectionsCheckedWithPkg(stylesXML, nil)
}

// xlsxStreamCountStylesSectionsCheckedWithPkg 按OPC包安全上限统计模板styles.xml各节条目数与最大numFmtId并传播扫描错误
// 入参: stylesXML 模板styles.xml原始字节切片, pkg 源只读OPC包(可为nil)
// 返回: int cellXfs数, int fonts数, int fills数, int borders数, int dxfs数, int numFmts数, int 最大numFmtId, error XML扫描错误
func xlsxStreamCountStylesSectionsCheckedWithPkg(stylesXML []byte, pkg *opcPackage) (int, int, int, int, int, int, int, error) {
	var xfCnt, fontCnt, fillCnt, borderCnt, dxfCnt, numFmtCnt, maxNumFmtID int
	sc := newXMLStreamScanner(bytes.NewReader(stylesXML))
	sc.applyOPCPackageLimits(pkg)
	inCellXfs, inFonts, inFills, inBorders, inDxfs, inNumFmts := false, false, false, false, false, false
	depth := 0
	for sc.next() {
		ev := sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			name := string(sc.localName())
			switch name {
			case "cellXfs":
				if ev == xmlStart {
					inCellXfs = true
				}
			case "fonts":
				if ev == xmlStart {
					inFonts = true
				}
			case "fills":
				if ev == xmlStart {
					inFills = true
				}
			case "borders":
				if ev == xmlStart {
					inBorders = true
				}
			case "dxfs":
				if ev == xmlStart {
					inDxfs = true
				}
			case "numFmts":
				if ev == xmlStart {
					inNumFmts = true
				}
			case "xf":
				if inCellXfs && depth == 2 {
					xfCnt++
				}
			case "font":
				if inFonts && depth == 2 {
					fontCnt++
				}
			case "fill":
				if inFills && depth == 2 {
					fillCnt++
				}
			case "border":
				if inBorders && depth == 2 {
					borderCnt++
				}
			case "dxf":
				if inDxfs && depth == 2 {
					dxfCnt++
				}
			case "numFmt":
				if inNumFmts && depth == 2 {
					numFmtCnt++
				}
				if id, ok := parseIntBytes(xlsxStreamAttrBytes(sc, "numFmtId")); ok && int(id) > maxNumFmtID {
					maxNumFmtID = int(id)
				}
			}
			if ev == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			name := string(sc.localName())
			switch name {
			case "cellXfs":
				inCellXfs = false
			case "fonts":
				inFonts = false
			case "fills":
				inFills = false
			case "borders":
				inBorders = false
			case "dxfs":
				inDxfs = false
			case "numFmts":
				inNumFmts = false
			}
		}
	}
	if err := sc.err(); err != nil {
		return 0, 0, 0, 0, 0, 0, 0, err
	}
	return xfCnt, fontCnt, fillCnt, borderCnt, dxfCnt, numFmtCnt, maxNumFmtID, nil
}

// xlsxStreamXMLIndexByte 在string或[]byte中查找目标字节首次出现位置，复用标准库SIMD实现
// 入参: s XML文本或字节切片, c 目标字节
// 返回: int 首次出现下标，未找到返回-1
func xlsxStreamXMLIndexByte[T ~string | ~[]byte](s T, c byte) int {
	switch v := any(s).(type) {
	case []byte:
		return bytes.IndexByte(v, c)
	case string:
		return strings.IndexByte(v, c)
	default:
		for i := 0; i < len(s); i++ {
			if s[i] == c {
				return i
			}
		}
		return -1
	}
}

// xlsxStreamXMLIndex 在string或[]byte中查找短定界符子串首次出现位置，复用标准库查找且零额外分配
// 入参: s XML文本或字节切片, sep 目标ASCII定界符
// 返回: int 首次出现下标，未找到返回-1
func xlsxStreamXMLIndex[T ~string | ~[]byte](s T, sep string) int {
	switch v := any(s).(type) {
	case []byte:
		switch sep {
		case "-->":
			return bytes.Index(v, xlsxXMLCommentEnd)
		case "]]>":
			return bytes.Index(v, xlsxXMLCDATAEnd)
		default:
			return bytes.Index(v, []byte(sep))
		}
	case string:
		return strings.Index(v, sep)
	default:
		m := len(sep)
		if m == 0 {
			return 0
		}
		for i := 0; i+m <= len(s); i++ {
			ok := true
			for j := 0; j < m; j++ {
				if s[i+j] != sep[j] {
					ok = false
					break
				}
			}
			if ok {
				return i
			}
		}
		return -1
	}
}

// xlsxStreamXMLEqualLocal 零分配比较string或[]byte本地标签名与目标名称是否相等
// 入参: loc 扫描得到的本地标签名视图, localName 目标本地标签名
// 返回: bool 是否完全相等
func xlsxStreamXMLEqualLocal[T ~string | ~[]byte](loc T, localName string) bool {
	if len(loc) != len(localName) {
		return false
	}
	for i := 0; i < len(localName); i++ {
		if loc[i] != localName[i] {
			return false
		}
	}
	return true
}

// xlsxStreamXMLHasCDATA 判断偏移pos处是否以<![CDATA[前缀开始
// 入参: data XML文本或字节切片, pos 当前偏移
// 返回: bool 是否为CDATA起始标记
func xlsxStreamXMLHasCDATA[T ~string | ~[]byte](data T, pos int) bool {
	return pos+9 <= len(data) &&
		data[pos+1] == '!' && data[pos+2] == '[' && data[pos+3] == 'C' &&
		data[pos+4] == 'D' && data[pos+5] == 'A' && data[pos+6] == 'T' &&
		data[pos+7] == 'A' && data[pos+8] == '['
}

// xlsxStreamFindXMLElementGeneric 在string或[]byte中零拷贝按本地标签名查找首个目标元素起止字节位置
// 入参: data 原始XML文本或字节切片, localName 目标本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始(自闭合时等于openEnd), int 闭标签结束, T 完整标签名视图, bool 是否自闭合, bool 是否命中
func xlsxStreamFindXMLElementGeneric[T ~string | ~[]byte](data T, localName string) (int, int, int, int, T, bool, bool) {
	var zero T
	n := len(data)
	i := 0
	for i < n {
		lt := xlsxStreamXMLIndexByte(data[i:], '<')
		if lt < 0 {
			break
		}
		pos := i + lt
		if pos+1 >= n {
			break
		}
		if pos+4 <= n && data[pos+1] == '!' && data[pos+2] == '-' && data[pos+3] == '-' {
			if end := xlsxStreamXMLIndex(data[pos+4:], "-->"); end >= 0 {
				i = pos + 4 + end + 3
				continue
			}
			break
		}
		if xlsxStreamXMLHasCDATA(data, pos) {
			if end := xlsxStreamXMLIndex(data[pos+9:], "]]>"); end >= 0 {
				i = pos + 9 + end + 3
				continue
			}
			break
		}
		if data[pos+1] == '?' || data[pos+1] == '!' || data[pos+1] == '/' {
			if gt := xlsxStreamXMLIndexByte(data[pos:], '>'); gt >= 0 {
				i = pos + gt + 1
				continue
			}
			break
		}
		nameStart := pos + 1
		j := nameStart
		for j < n && data[j] != ' ' && data[j] != '\t' && data[j] != '\r' && data[j] != '\n' && data[j] != '>' && data[j] != '/' {
			j++
		}
		fullName := data[nameStart:j]
		loc := fullName
		if colon := xlsxStreamXMLIndexByte(fullName, ':'); colon >= 0 {
			loc = fullName[colon+1:]
		}
		k := j
		var quote byte
		for k < n {
			c := data[k]
			if quote != 0 {
				if c == quote {
					quote = 0
				}
				k++
				continue
			}
			if c == '"' || c == '\'' {
				quote = c
				k++
				continue
			}
			if c == '>' {
				break
			}
			k++
		}
		if k >= n {
			break
		}
		openEnd := k + 1
		selfClose := k > pos && data[k-1] == '/'
		if !xlsxStreamXMLEqualLocal(loc, localName) {
			i = openEnd
			continue
		}
		if selfClose {
			return pos, openEnd, openEnd, openEnd, fullName, true, true
		}
		depth := 1
		scan := openEnd
		for scan < n && depth > 0 {
			nlt := xlsxStreamXMLIndexByte(data[scan:], '<')
			if nlt < 0 {
				break
			}
			p := scan + nlt
			if p+1 >= n {
				break
			}
			if p+4 <= n && data[p+1] == '!' && data[p+2] == '-' && data[p+3] == '-' {
				if end := xlsxStreamXMLIndex(data[p+4:], "-->"); end >= 0 {
					scan = p + 4 + end + 3
					continue
				}
				break
			}
			if xlsxStreamXMLHasCDATA(data, p) {
				if end := xlsxStreamXMLIndex(data[p+9:], "]]>"); end >= 0 {
					scan = p + 9 + end + 3
					continue
				}
				break
			}
			if data[p+1] == '?' || data[p+1] == '!' {
				if gt := xlsxStreamXMLIndexByte(data[p:], '>'); gt >= 0 {
					scan = p + gt + 1
					continue
				}
				break
			}
			isEnd := data[p+1] == '/'
			ns := p + 1
			if isEnd {
				ns++
			}
			ne := ns
			for ne < n && data[ne] != ' ' && data[ne] != '\t' && data[ne] != '\r' && data[ne] != '\n' && data[ne] != '>' && data[ne] != '/' {
				ne++
			}
			fn := data[ns:ne]
			floc := fn
			if colon := xlsxStreamXMLIndexByte(fn, ':'); colon >= 0 {
				floc = fn[colon+1:]
			}
			q := byte(0)
			gt := ne
			for gt < n {
				c := data[gt]
				if q != 0 {
					if c == q {
						q = 0
					}
					gt++
					continue
				}
				if c == '"' || c == '\'' {
					q = c
					gt++
					continue
				}
				if c == '>' {
					break
				}
				gt++
			}
			if gt >= n {
				break
			}
			scFlag := !isEnd && gt > p && data[gt-1] == '/'
			if xlsxStreamXMLEqualLocal(floc, localName) {
				if isEnd {
					depth--
					if depth == 0 {
						return pos, openEnd, p, gt + 1, fullName, false, true
					}
				} else if !scFlag {
					depth++
				}
			}
			scan = gt + 1
		}
		return pos, openEnd, n, n, fullName, false, true
	}
	return -1, -1, -1, -1, zero, false, false
}

// xlsxStreamFindDirectChildXMLElementGeneric 在string或[]byte中零拷贝仅查找根元素直接子级(深度1)的首个指定本地标签起止位置
// 入参: data 原始XML文本或字节切片, localName 目标直接子元素本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始, int 闭标签结束, T 完整标签名视图, bool 是否自闭合, bool 是否命中
func xlsxStreamFindDirectChildXMLElementGeneric[T ~string | ~[]byte](data T, localName string) (int, int, int, int, T, bool, bool) {
	var zero T
	n := len(data)
	i := 0
	depth := 0
	for i < n {
		lt := xlsxStreamXMLIndexByte(data[i:], '<')
		if lt < 0 {
			break
		}
		pos := i + lt
		if pos+1 >= n {
			break
		}
		if pos+4 <= n && data[pos+1] == '!' && data[pos+2] == '-' && data[pos+3] == '-' {
			if end := xlsxStreamXMLIndex(data[pos+4:], "-->"); end >= 0 {
				i = pos + 4 + end + 3
				continue
			}
			break
		}
		if xlsxStreamXMLHasCDATA(data, pos) {
			if end := xlsxStreamXMLIndex(data[pos+9:], "]]>"); end >= 0 {
				i = pos + 9 + end + 3
				continue
			}
			break
		}
		if data[pos+1] == '?' || data[pos+1] == '!' {
			if gt := xlsxStreamXMLIndexByte(data[pos:], '>'); gt >= 0 {
				i = pos + gt + 1
				continue
			}
			break
		}
		isEnd := data[pos+1] == '/'
		nameStart := pos + 1
		if isEnd {
			nameStart++
		}
		j := nameStart
		for j < n && data[j] != ' ' && data[j] != '\t' && data[j] != '\r' && data[j] != '\n' && data[j] != '>' && data[j] != '/' {
			j++
		}
		fullName := data[nameStart:j]
		loc := fullName
		if colon := xlsxStreamXMLIndexByte(fullName, ':'); colon >= 0 {
			loc = fullName[colon+1:]
		}
		k := j
		var quote byte
		for k < n {
			c := data[k]
			if quote != 0 {
				if c == quote {
					quote = 0
				}
				k++
				continue
			}
			if c == '"' || c == '\'' {
				quote = c
				k++
				continue
			}
			if c == '>' {
				break
			}
			k++
		}
		if k >= n {
			break
		}
		openEnd := k + 1
		if isEnd {
			depth--
			i = openEnd
			continue
		}
		selfClose := k > pos && data[k-1] == '/'
		if depth == 1 && xlsxStreamXMLEqualLocal(loc, localName) {
			if selfClose {
				return pos, openEnd, openEnd, openEnd, fullName, true, true
			}
			subDepth := 1
			scan := openEnd
			for scan < n && subDepth > 0 {
				nlt := xlsxStreamXMLIndexByte(data[scan:], '<')
				if nlt < 0 {
					break
				}
				p := scan + nlt
				if p+1 >= n {
					break
				}
				if p+4 <= n && data[p+1] == '!' && data[p+2] == '-' && data[p+3] == '-' {
					if end := xlsxStreamXMLIndex(data[p+4:], "-->"); end >= 0 {
						scan = p + 4 + end + 3
						continue
					}
					break
				}
				if xlsxStreamXMLHasCDATA(data, p) {
					if end := xlsxStreamXMLIndex(data[p+9:], "]]>"); end >= 0 {
						scan = p + 9 + end + 3
						continue
					}
					break
				}
				if data[p+1] == '?' || data[p+1] == '!' {
					if gt := xlsxStreamXMLIndexByte(data[p:], '>'); gt >= 0 {
						scan = p + gt + 1
						continue
					}
					break
				}
				subEnd := data[p+1] == '/'
				ns := p + 1
				if subEnd {
					ns++
				}
				ne := ns
				for ne < n && data[ne] != ' ' && data[ne] != '\t' && data[ne] != '\r' && data[ne] != '\n' && data[ne] != '>' && data[ne] != '/' {
					ne++
				}
				q := byte(0)
				gt := ne
				for gt < n {
					c := data[gt]
					if q != 0 {
						if c == q {
							q = 0
						}
						gt++
						continue
					}
					if c == '"' || c == '\'' {
						q = c
						gt++
						continue
					}
					if c == '>' {
						break
					}
					gt++
				}
				if gt >= n {
					break
				}
				scFlag := !subEnd && gt > p && data[gt-1] == '/'
				if subEnd {
					subDepth--
					if subDepth == 0 {
						return pos, openEnd, p, gt + 1, fullName, false, true
					}
				} else if !scFlag {
					subDepth++
				}
				scan = gt + 1
			}
			return pos, openEnd, n, n, fullName, false, true
		}
		if !selfClose {
			depth++
		}
		i = openEnd
	}
	return -1, -1, -1, -1, zero, false, false
}

// xlsxStreamFindXMLElementBytes 在XML字节切片中零string拷贝按本地标签名查找首个目标元素起止字节位置
// 入参: data 原始XML字节切片, localName 目标本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始(自闭合时等于openEnd), int 闭标签结束, []byte 完整标签名字节视图, bool 是否自闭合, bool 是否命中
func xlsxStreamFindXMLElementBytes(data []byte, localName string) (int, int, int, int, []byte, bool, bool) {
	return xlsxStreamFindXMLElementGeneric(data, localName)
}

// xlsxStreamFindDirectChildXMLElementBytes 在XML字节切片中零string拷贝仅查找根元素直接子级(深度1)的首个指定本地标签起止位置
// 入参: data 原始XML字节切片, localName 目标直接子元素本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始, int 闭标签结束, []byte 完整标签名字节视图, bool 是否自闭合, bool 是否命中
func xlsxStreamFindDirectChildXMLElementBytes(data []byte, localName string) (int, int, int, int, []byte, bool, bool) {
	return xlsxStreamFindDirectChildXMLElementGeneric(data, localName)
}

// xlsxStreamFindXMLElement 在XML字符串中按本地标签名查找首个顶层/指定元素的起止字节位置
// 入参: xmlStr 原始XML文本, localName 目标本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始(自闭合时等于openEnd), int 闭标签结束, string 完整标签名(含前缀), bool 是否自闭合, bool 是否命中
func xlsxStreamFindXMLElement(xmlStr, localName string) (int, int, int, int, string, bool, bool) {
	return xlsxStreamFindXMLElementGeneric(xmlStr, localName)
}

// xlsxStreamFindDirectChildXMLElement 在XML字符串中仅查找根元素直接子级(深度1)的首个指定本地标签起止位置
// 入参: xmlStr 原始XML文本, localName 目标直接子元素本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始, int 闭标签结束, string 完整标签名, bool 是否自闭合, bool 是否命中
func xlsxStreamFindDirectChildXMLElement(xmlStr, localName string) (int, int, int, int, string, bool, bool) {
	return xlsxStreamFindDirectChildXMLElementGeneric(xmlStr, localName)
}

// xlsxStreamEscapeAttrVal 对XML属性值字符串执行严格转义并过滤非法XML控制字符
// 入参: val 原始属性值字符串
// 返回: string 转义后的安全XML属性值字符串
func xlsxStreamEscapeAttrVal(val string) string {
	if val == "" {
		return ""
	}
	buf := appendXMLEscaped(nil, val)
	if !bytes.ContainsAny(buf, "\t\n\r") {
		return string(buf)
	}
	out := make([]byte, 0, len(buf)+8)
	for _, b := range buf {
		switch b {
		case '\t':
			out = append(out, "&#x9;"...)
		case '\n':
			out = append(out, "&#xA;"...)
		case '\r':
			out = append(out, "&#xD;"...)
		default:
			out = append(out, b)
		}
	}
	return string(out)
}

// xlsxStreamSetTagAttr 更新或补齐XML开标签字符串中的指定属性值并严格执行XML属性转义（兼容双引号与单引号不产生重复属性）
// 入参: openTag 完整开标签(如<fonts count="1">或<dxfs count='0'/>), attr 属性名, val 属性值
// 返回: string 更新后的开标签字符串
func xlsxStreamSetTagAttr(openTag, attr, val string) string {
	escVal := xlsxStreamEscapeAttrVal(val)
	selfClose := strings.HasSuffix(openTag, "/>")
	tail := ">"
	body := openTag[:len(openTag)-1]
	if selfClose {
		tail = "/>"
		body = openTag[:len(openTag)-2]
	}
	n := len(body)
	i := 0
	for i < n && body[i] != ' ' && body[i] != '\t' && body[i] != '\r' && body[i] != '\n' {
		i++
	}
	for i < n {
		for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
			i++
		}
		if i >= n {
			break
		}
		nameStart := i
		for i < n && body[i] != '=' && body[i] != ' ' && body[i] != '\t' && body[i] != '\r' && body[i] != '\n' {
			i++
		}
		name := body[nameStart:i]
		for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
			i++
		}
		if i >= n || body[i] != '=' {
			continue
		}
		i++
		for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
			i++
		}
		if i >= n || (body[i] != '"' && body[i] != '\'') {
			continue
		}
		q := body[i]
		vStart := i + 1
		vRel := strings.IndexByte(body[vStart:], q)
		if vRel < 0 {
			break
		}
		vEnd := vStart + vRel
		if name == attr {
			return body[:vStart] + escVal + body[vEnd:] + tail
		}
		i = vEnd + 1
	}
	return body + ` ` + attr + `="` + escVal + `"` + tail
}

// xlsxStreamRemoveTagAttr 从XML开标签字符串中删除指定属性（兼容双引号与单引号）
// 入参: openTag 完整开标签, attr 待删除属性名
// 返回: string 删除属性后的开标签字符串
func xlsxStreamRemoveTagAttr(openTag, attr string) string {
	selfClose := strings.HasSuffix(openTag, "/>")
	tail := ">"
	body := openTag[:len(openTag)-1]
	if selfClose {
		tail = "/>"
		body = openTag[:len(openTag)-2]
	}
	n := len(body)
	i := 0
	for i < n && body[i] != ' ' && body[i] != '\t' && body[i] != '\r' && body[i] != '\n' {
		i++
	}
	for i < n {
		wsStart := i
		for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
			i++
		}
		if i >= n {
			break
		}
		nameStart := i
		for i < n && body[i] != '=' && body[i] != ' ' && body[i] != '\t' && body[i] != '\r' && body[i] != '\n' {
			i++
		}
		name := body[nameStart:i]
		for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
			i++
		}
		if i >= n || body[i] != '=' {
			continue
		}
		i++
		for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
			i++
		}
		if i >= n || (body[i] != '"' && body[i] != '\'') {
			continue
		}
		q := body[i]
		vStart := i + 1
		vRel := strings.IndexByte(body[vStart:], q)
		if vRel < 0 {
			break
		}
		vEnd := vStart + vRel + 1
		if name == attr {
			return body[:wsStart] + body[vEnd:] + tail
		}
		i = vEnd
	}
	return openTag
}

// xlsxStreamRootPrefix 提取XML文档首个根元素所使用的命名空间前缀（无前缀返回空串）
// 入参: xmlStr XML文本
// 返回: string 带冒号的命名空间前缀或空串
func xlsxStreamRootPrefix(xmlStr string) string {
	i := 0
	n := len(xmlStr)
	for i < n {
		lt := strings.IndexByte(xmlStr[i:], '<')
		if lt < 0 {
			return ""
		}
		pos := i + lt
		if pos+1 >= n {
			return ""
		}
		if strings.HasPrefix(xmlStr[pos:], "<!--") {
			if end := strings.Index(xmlStr[pos+4:], "-->"); end >= 0 {
				i = pos + 4 + end + 3
				continue
			}
			return ""
		}
		if strings.HasPrefix(xmlStr[pos:], "<![CDATA[") {
			if end := strings.Index(xmlStr[pos+9:], "]]>"); end >= 0 {
				i = pos + 9 + end + 3
				continue
			}
			return ""
		}
		if xmlStr[pos+1] == '?' || xmlStr[pos+1] == '!' {
			if gt := strings.IndexByte(xmlStr[pos:], '>'); gt >= 0 {
				i = pos + gt + 1
				continue
			}
			return ""
		}
		j := pos + 1
		for j < n && xmlStr[j] != ' ' && xmlStr[j] != '\t' && xmlStr[j] != '\r' && xmlStr[j] != '\n' && xmlStr[j] != '>' && xmlStr[j] != '/' {
			j++
		}
		name := xmlStr[pos+1 : j]
		if colon := strings.IndexByte(name, ':'); colon >= 0 {
			return name[:colon+1]
		}
		return ""
	}
	return ""
}

// xlsxStreamInsertBeforeTags 在目标XML文档中按优先顺序查找任一顶层子参考元素的起始位置并插入新节点片段
// 入参: xmlStr 原XML文本, insertXML 待插入XML片段, beforeLocals 顺序排列的锚点本地标签名, rootLocal 根元素本地标签名
// 返回: string 插入后的XML文本
func xlsxStreamInsertBeforeTags(xmlStr, insertXML string, beforeLocals []string, rootLocal string) string {
	for _, anchor := range beforeLocals {
		if os, _, _, _, _, _, ok := xlsxStreamFindDirectChildXMLElement(xmlStr, anchor); ok {
			return xmlStr[:os] + insertXML + xmlStr[os:]
		}
	}
	if _, _, cs, _, _, sc, ok := xlsxStreamFindXMLElement(xmlStr, rootLocal); ok && !sc {
		return xmlStr[:cs] + insertXML + xmlStr[cs:]
	}
	return xmlStr
}

// xlsxStreamMergeXMLSection 将新增XML子项合并至目标容器节点（按深度区分根元素与直接子级容器、兼容命名空间前缀与自闭合展开）
// 入参: xmlStr 原XML文本, localTag 容器本地标签名, itemsXML 新增子项XML字节, newCount 合并后的count值(<0表示不写count), insertBefore 新建时的锚点标签顺序, rootLocal 根元素本地标签名
// 返回: string 合并后的XML文本
func xlsxStreamMergeXMLSection(xmlStr, localTag string, itemsXML []byte, newCount int, insertBefore []string, rootLocal string) string {
	if len(itemsXML) == 0 {
		return xmlStr
	}
	var os, oe, cs, ce int
	var fullName string
	var selfClose, found bool
	if localTag == rootLocal {
		os, oe, cs, ce, fullName, selfClose, found = xlsxStreamFindXMLElement(xmlStr, localTag)
	} else {
		os, oe, cs, ce, fullName, selfClose, found = xlsxStreamFindDirectChildXMLElement(xmlStr, localTag)
	}
	if found {
		itemPfx := ""
		if colon := strings.IndexByte(fullName, ':'); colon > 0 {
			itemPfx = fullName[:colon+1]
		} else {
			itemPfx = xlsxStreamRootPrefix(xmlStr)
		}
		prefixedItems := xlsxStreamPrefixXMLTags(itemsXML, itemPfx)
		openTag := xmlStr[os:oe]
		if selfClose {
			openTag = openTag[:len(openTag)-2] + ">"
			if newCount >= 0 {
				openTag = xlsxStreamSetTagAttr(openTag, "count", strconv.Itoa(newCount))
			}
			return xmlStr[:os] + openTag + string(prefixedItems) + "</" + fullName + ">" + xmlStr[ce:]
		}
		if newCount >= 0 {
			openTag = xlsxStreamSetTagAttr(openTag, "count", strconv.Itoa(newCount))
		}
		return xmlStr[:os] + openTag + xmlStr[oe:cs] + string(prefixedItems) + xmlStr[cs:]
	}
	prefix := xlsxStreamRootPrefix(xmlStr)
	prefixedItems := xlsxStreamPrefixXMLTags(itemsXML, prefix)
	tagName := prefix + localTag
	var built string
	if newCount >= 0 {
		built = "<" + tagName + ` count="` + strconv.Itoa(newCount) + `">` + string(prefixedItems) + "</" + tagName + ">"
	} else {
		built = "<" + tagName + ">" + string(prefixedItems) + "</" + tagName + ">"
	}
	return xlsxStreamInsertBeforeTags(xmlStr, built, insertBefore, rootLocal)
}

// xlsxStreamFindGray125FillIndex 在模板styles.xml的<fills>节中查找纯gray125图案填充的零基索引并传播扫描错误
// 入参: origXML 模板styles.xml字节切片
// 返回: int gray125填充零基索引(未找到为-1), error XML扫描错误
func xlsxStreamFindGray125FillIndex(origXML []byte) (int, error) {
	return xlsxStreamFindGray125FillIndexWithPkg(origXML, nil)
}

// xlsxStreamFindGray125FillIndexWithPkg 按OPC包安全上限在模板styles.xml的<fills>节中查找纯gray125图案填充零基索引并传播扫描错误
// 入参: origXML 模板styles.xml字节切片, pkg 源只读OPC包(可为nil)
// 返回: int gray125填充零基索引(未找到为-1), error XML扫描错误
func xlsxStreamFindGray125FillIndexWithPkg(origXML []byte, pkg *opcPackage) (int, error) {
	sc := newXMLStreamScanner(bytes.NewReader(origXML))
	sc.applyOPCPackageLimits(pkg)
	inFills := false
	inFill := false
	depth := 0
	fillIdx := -1
	isGray125 := false
	hasColorChild := false
	for sc.next() {
		ev := sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			loc := string(sc.localName())
			if loc == "fills" && depth == 1 && ev == xmlStart {
				inFills = true
			} else if inFills && loc == "fill" && depth == 2 {
				fillIdx++
				isGray125 = false
				hasColorChild = false
				if ev == xmlStart {
					inFill = true
				}
			} else if inFill && loc == "patternFill" && depth == 3 {
				if strings.EqualFold(strings.TrimSpace(sc.attrValue("patternType")), "gray125") {
					isGray125 = true
				}
			} else if inFill && (loc == "fgColor" || loc == "bgColor" || loc == "gradientFill") {
				hasColorChild = true
			}
			if ev == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			loc := string(sc.localName())
			if loc == "fill" && inFill && depth == 2 {
				if isGray125 && !hasColorChild {
					return fillIdx, sc.err()
				}
				inFill = false
			} else if loc == "fills" && inFills && depth == 1 {
				return -1, sc.err()
			}
		}
	}
	if err := sc.err(); err != nil {
		return -1, err
	}
	return -1, nil
}

// xlsxStreamMergeTemplateStylesXMLErr 将流式表新增样式与dxf增量并入模板原styles.xml并传播扫描错误
// 入参: origXML 模板原styles.xml, sb 流式样式构建器, origXf 原cellXfs数, origFont 原fonts数, origFill 原fills数, origBorder 原borders数, origDxf 原dxfs数, origNumFmt 原numFmts数, origMaxNumFmtID 模板最大numFmtId
// 返回: []byte 合并后的styles.xml字节切片, error 扫描错误
func xlsxStreamMergeTemplateStylesXMLErr(origXML []byte, sb *xlsxStyleBuilder, origXf, origFont, origFill, origBorder, origDxf, origNumFmt, origMaxNumFmtID int) ([]byte, error) {
	return xlsxStreamMergeTemplateStylesXMLErrWithPkg(origXML, sb, origXf, origFont, origFill, origBorder, origDxf, origNumFmt, origMaxNumFmtID, nil)
}

// xlsxStreamMergeTemplateStylesXMLErrWithPkg 按OPC包安全上限将流式表新增样式与dxf增量并入模板原styles.xml并传播扫描错误
// 入参: origXML 模板原styles.xml, sb 流式样式构建器, origXf 原cellXfs数, origFont 原fonts数, origFill 原fills数, origBorder 原borders数, origDxf 原dxfs数, origNumFmt 原numFmts数, origMaxNumFmtID 模板最大numFmtId, pkg 源只读OPC包(可为nil)
// 返回: []byte 合并后的styles.xml字节切片, error 扫描错误
func xlsxStreamMergeTemplateStylesXMLErrWithPkg(origXML []byte, sb *xlsxStyleBuilder, origXf, origFont, origFill, origBorder, origDxf, origNumFmt, origMaxNumFmtID int, pkg *opcPackage) ([]byte, error) {
	if sb == nil {
		return origXML, nil
	}
	if len(origXML) == 0 || origXf == 0 {
		return sb.buildXML(), nil
	}
	if len(sb.xfs) <= 1 && len(sb.customFmts) == 0 && len(sb.dxfs) == 0 {
		return origXML, nil
	}
	numFmtBase := xlsxCustomNumFmtStart
	if origMaxNumFmtID >= numFmtBase {
		numFmtBase = origMaxNumFmtID + 1
	}
	needShiftNumFmt := len(sb.customFmts) > 0 && sb.customFmts[0].id < numFmtBase
	mapNumFmtID := func(id int) int {
		if needShiftNumFmt && id >= xlsxCustomNumFmtStart {
			return numFmtBase + (id - xlsxCustomNumFmtStart)
		}
		return id
	}
	out := string(origXML)
	if len(sb.customFmts) > 0 {
		var nfBuf []byte
		for _, nf := range sb.customFmts {
			nfBuf = append(nfBuf, `<numFmt numFmtId="`...)
			nfBuf = strconv.AppendInt(nfBuf, int64(mapNumFmtID(nf.id)), 10)
			nfBuf = append(nfBuf, `" formatCode="`...)
			nfBuf = xlsxAppendXStringXML(nfBuf, nf.code)
			nfBuf = append(nfBuf, `"/>`...)
		}
		out = xlsxStreamMergeXMLSection(out, "numFmts", nfBuf, origNumFmt+len(sb.customFmts), []string{"fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "dxfs"}, "styleSheet")
	}
	if len(sb.fonts) > 1 {
		var fBuf []byte
		for _, f := range sb.fonts[1:] {
			fBuf = xlsxAppendStyleFontXML(fBuf, f)
		}
		out = xlsxStreamMergeXMLSection(out, "fonts", fBuf, origFont+len(sb.fonts)-1, []string{"fills", "borders", "cellStyleXfs", "cellXfs", "dxfs"}, "styleSheet")
	}
	needGray125 := false
	for _, xf := range sb.xfs[1:] {
		if xf.fillID == 1 {
			needGray125 = true
			break
		}
	}
	gray125Mapped := -1
	extraFillShift := 0
	if needGray125 {
		var gErr error
		gray125Mapped, gErr = xlsxStreamFindGray125FillIndexWithPkg(origXML, pkg)
		if gErr != nil {
			return nil, gErr
		}
		if gray125Mapped < 0 {
			gray125Mapped = origFill
			extraFillShift = 1
		}
	}
	if extraFillShift > 0 || len(sb.fills) > 2 {
		var flBuf []byte
		if extraFillShift > 0 && len(sb.fills) > 1 {
			flBuf = xlsxAppendStyleFillXML(flBuf, sb.fills[1])
		}
		if len(sb.fills) > 2 {
			for _, fl := range sb.fills[2:] {
				flBuf = xlsxAppendStyleFillXML(flBuf, fl)
			}
		}
		addedFills := extraFillShift
		if len(sb.fills) > 2 {
			addedFills += len(sb.fills) - 2
		}
		out = xlsxStreamMergeXMLSection(out, "fills", flBuf, origFill+addedFills, []string{"borders", "cellStyleXfs", "cellXfs", "dxfs"}, "styleSheet")
	}
	if len(sb.borders) > 1 {
		var bBuf []byte
		for _, bd := range sb.borders[1:] {
			bBuf = xlsxAppendStyleBorderXML(bBuf, bd)
		}
		out = xlsxStreamMergeXMLSection(out, "borders", bBuf, origBorder+len(sb.borders)-1, []string{"cellStyleXfs", "cellXfs", "dxfs"}, "styleSheet")
	}
	if len(sb.xfs) > 1 {
		var xBuf []byte
		for _, xf := range sb.xfs[1:] {
			numID := mapNumFmtID(xf.numFmtID)
			fID := 0
			if xf.fontID > 0 {
				fID = origFont + xf.fontID - 1
			}
			flID := 0
			if xf.fillID == 1 && gray125Mapped >= 0 {
				flID = gray125Mapped
			} else if xf.fillID > 1 {
				flID = origFill + extraFillShift + xf.fillID - 2
			}
			bID := 0
			if xf.borderID > 0 {
				bID = origBorder + xf.borderID - 1
			}
			xBuf = xlsxAppendStyleXfXMLWithBagID(xBuf, xf, numID, fID, flID, bID, sb.checkboxBagID)
		}
		out = xlsxStreamMergeXMLSection(out, "cellXfs", xBuf, origXf+len(sb.xfs)-1, []string{"cellStyles", "dxfs", "tableStyles", "colors", "extLst"}, "styleSheet")
	}
	if len(sb.dxfs) > 0 {
		var dBuf []byte
		for _, d := range sb.dxfs {
			dBuf = xlsxAppendDXFBodyXML(dBuf, "dxf", d)
		}
		out = xlsxStreamMergeXMLSection(out, "dxfs", dBuf, origDxf+len(sb.dxfs), []string{"tableStyles", "colors", "extLst"}, "styleSheet")
	}
	return []byte(out), nil
}

// xlsxStreamLoadTemplatePlainSST 从源模板sharedStrings.xml提取各共享字符串纯文本序列供模板变量替换查询
// 入参: pkg 源OPC包, wbPath 源工作簿路径
// 返回: []string 共享字符串纯文本列表, error 读取或扫描错误
func xlsxStreamLoadTemplatePlainSST(pkg *opcPackage, wbPath string) ([]string, error) {
	if pkg == nil {
		return nil, nil
	}
	sstPath := xlsxStreamFindTemplatePart(pkg, wbPath, xlsxRelSharedStrings, "xl/sharedStrings.xml")
	if sstPath == "" {
		return nil, nil
	}
	rc, err := pkg.openPart(sstPath)
	if err != nil {
		return nil, err
	}
	defer func() {
		_ = rc.Close()
	}()
	var out []string
	sc := newXMLStreamScanner(rc)
	sc.applyOPCPackageLimits(pkg)
	for sc.next() {
		if sc.event() == xmlStart && sc.isLocal("si") {
			txt, _, _ := xlsxStreamScanRichStringBlock(sc, nil, nil)
			out = append(out, txt)
		} else if sc.event() == xmlSelfClose && sc.isLocal("si") {
			out = append(out, "")
		}
	}
	if serr := sc.err(); serr != nil {
		return nil, serr
	}
	return out, nil
}

// xlsxStreamExtractRowColStyles 从单个<row>XML片段提取各0基列号对应的样式索引映射
// 入参: rowXML 原始<row>XML字节切片
// 返回: map[int]int 零基列号到样式索引映射
func xlsxStreamExtractRowColStyles(rowXML []byte) map[int]int {
	if len(rowXML) == 0 {
		return nil
	}
	out := make(map[int]int)
	sc := newXMLScanner(rowXML)
	curCol := -1
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("c") {
			col := curCol + 1
			if rb := attrOrEmpty(sc, "r"); len(rb) > 0 {
				if _, pc, ok := xlsxParseCellRefBytes(rb); ok {
					col = pc
				}
			}
			curCol = col
			if sb := attrOrEmpty(sc, "s"); len(sb) > 0 {
				if sv, ok := parseIntBytes(sb); ok && sv > 0 {
					out[col] = int(sv)
				}
			}
		}
	}
	return out
}

// xlsxStreamExpandDimensionXML 将工作表原<dimension ref="..."/>与新增或修补行列的真实起止范围合并扩展（缺失时按需补插）
// 入参: headXML 工作表<sheetData>之前的头部XML, minRow 最小0基行号(<0忽略), minCol 最小0基列号(<0忽略), maxRow 最大0基行号(<0忽略), maxCol 最大0基列号(<0忽略)
// 返回: []byte 必要时更新后的头部XML
func xlsxStreamExpandDimensionXML(headXML []byte, minRow, minCol, maxRow, maxCol int) []byte {
	if len(headXML) == 0 || (minRow < 0 && minCol < 0 && maxRow < 0 && maxCol < 0) {
		return headXML
	}
	s := string(headXML)
	os, oe, _, _, _, _, ok := xlsxStreamFindXMLElement(s, "dimension")
	if !ok || oe <= os {
		if minRow >= 0 && minCol >= 0 && maxRow >= minRow && maxCol >= minCol {
			if wos, woe, _, _, wFull, sc, okW := xlsxStreamFindXMLElement(s, "worksheet"); okW && !sc && woe > wos {
				tagPfx := ""
				if colon := strings.IndexByte(wFull, ':'); colon > 0 {
					tagPfx = wFull[:colon+1]
				}
				dimTag := "<" + tagPfx + `dimension ref="` + xlsxFormatRangeRef(CellRange{StartRow: minRow, StartCol: minCol, EndRow: maxRow, EndCol: maxCol}) + `"/>`
				if _, _, _, spCE, _, _, okSP := xlsxStreamFindDirectChildXMLElement(s, "sheetPr"); okSP && spCE >= woe {
					return []byte(s[:spCE] + dimTag + s[spCE:])
				}
				return []byte(s[:woe] + dimTag + s[woe:])
			}
		}
		return headXML
	}
	tag := s[os:oe]
	ri := strings.Index(tag, `ref="`)
	if ri < 0 {
		return headXML
	}
	vStart := ri + 5
	vEndRel := strings.IndexByte(tag[vStart:], '"')
	if vEndRel <= 0 {
		return headXML
	}
	origRef := tag[vStart : vStart+vEndRel]
	rng, okRng := xlsxParseRangeRef(origRef)
	if !okRng {
		return headXML
	}
	changed := false
	if minRow >= 0 && minRow < rng.StartRow {
		rng.StartRow = minRow
		changed = true
	}
	if minCol >= 0 && minCol < rng.StartCol {
		rng.StartCol = minCol
		changed = true
	}
	if maxRow > rng.EndRow {
		rng.EndRow = maxRow
		changed = true
	}
	if maxCol > rng.EndCol {
		rng.EndCol = maxCol
		changed = true
	}
	if !changed {
		return headXML
	}
	newTag := tag[:vStart] + xlsxFormatRangeRef(rng) + tag[vStart+vEndRel:]
	return []byte(s[:os] + newTag + s[oe:])
}

// xlsxSortedRelIDs 返回关系映射表按rId自然升序排列的键切片以保证确定性写出顺序
// 入参: rels 关系ID到关系对象的映射表
// 返回: []string 排序后的关系ID切片
func xlsxSortedRelIDs(rels map[string]opcRel) []string {
	keys := make([]string, 0, len(rels))
	for rid := range rels {
		keys = append(keys, rid)
	}
	sort.Slice(keys, func(i, j int) bool {
		ai, okA := strconv.Atoi(strings.TrimPrefix(keys[i], "rId"))
		aj, okB := strconv.Atoi(strings.TrimPrefix(keys[j], "rId"))
		if okA == nil && okB == nil && strings.HasPrefix(keys[i], "rId") && strings.HasPrefix(keys[j], "rId") && ai != aj {
			return ai < aj
		}
		return keys[i] < keys[j]
	})
	return keys
}

// xlsxPutStreamSheetBuf 清零流式工作表预载缓冲底层字节并归还至对象池防跨文件数据泄漏
// 入参: bp 待归还的字节切片指针
func xlsxPutStreamSheetBuf(bp *[]byte) {
	if bp == nil {
		return
	}
	full := (*bp)[:cap(*bp)]
	clear(full)
	*bp = (*bp)[:0]
	xlsxStreamSheetBufPool.Put(bp)
}

// xlsxSubtractCellFromRange 从矩形区域中剔除单个零基单元格坐标并返回最多4个互不相交的剩余子矩形
// 入参: rng 原始零基闭区间矩形, r 待剔除0基行号, c 待剔除0基列号
// 返回: []CellRange 剔除后的剩余子矩形切片
func xlsxSubtractCellFromRange(rng CellRange, r, c int) []CellRange {
	if r < rng.StartRow || r > rng.EndRow || c < rng.StartCol || c > rng.EndCol {
		return []CellRange{rng}
	}
	var out []CellRange
	if r > rng.StartRow {
		out = append(out, CellRange{StartRow: rng.StartRow, StartCol: rng.StartCol, EndRow: r - 1, EndCol: rng.EndCol})
	}
	if r < rng.EndRow {
		out = append(out, CellRange{StartRow: r + 1, StartCol: rng.StartCol, EndRow: rng.EndRow, EndCol: rng.EndCol})
	}
	if c > rng.StartCol {
		out = append(out, CellRange{StartRow: r, StartCol: rng.StartCol, EndRow: r, EndCol: c - 1})
	}
	if c < rng.EndCol {
		out = append(out, CellRange{StartRow: r, StartCol: c + 1, EndRow: r, EndCol: rng.EndCol})
	}
	return out
}

// xlsxStreamCollectRowSharedMasters 扫描被覆写模板行XML中含公式文本的共享公式主格供后续从格提升使用
// 入参: rowXML 原模板<row>XML字节切片, rowIdx 当前行0基行号
// 返回: map[int]xlsxStreamOrphanShared 按共享公式组号si索引的主格元数据映射
func xlsxStreamCollectRowSharedMasters(rowXML []byte, rowIdx int) map[int]xlsxStreamOrphanShared {
	if !bytes.Contains(rowXML, []byte("shared")) {
		return nil
	}
	var res map[int]xlsxStreamOrphanShared
	sc := newXMLScanner(rowXML)
	curCol := -1
	inCell := false
	cellRow, cellCol := rowIdx, 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("c") {
				cellRow, cellCol = rowIdx, curCol+1
				if rAttr := sc.attrValue("r"); rAttr != "" {
					if pr, pc, ok := xlsxParseCellRef(rAttr); ok {
						cellRow, cellCol = pr, pc
					}
				}
				curCol = cellCol
				inCell = sc.kind == xmlStart
			} else if inCell && sc.isLocal("f") && sc.kind == xmlStart {
				if strings.EqualFold(sc.attrValue("t"), "shared") {
					if siV, okSI := parseIntBytes([]byte(sc.attrValue("si"))); okSI && siV >= 0 {
						refAttr := sc.attrValue("ref")
						formula := decodeXString(sc.readElementText())
						if formula != "" {
							if res == nil {
								res = make(map[int]xlsxStreamOrphanShared)
							}
							m := xlsxStreamOrphanShared{
								masterRow: cellRow,
								masterCol: cellCol,
								formula:   formula,
							}
							if refAttr != "" {
								if rng, okRng := xlsxParseRangeRef(refAttr); okRng {
									m.hasRef = true
									m.refRng = rng
								}
							}
							res[int(siV)] = m
						}
					}
				}
			}
		case xmlEnd:
			if sc.isLocal("c") {
				inCell = false
			}
		}
	}
	return res
}

// xlsxStreamRowMaxSharedSI 扫描单个模板<row>XML中出现的全部共享公式组号si，登记至已占用集合并返回最大值（无则返回-1）
// 入参: rowXML 原始<row>XML字节切片, used 可选已占用共享公式组号集合
// 返回: int 最大共享公式组号si
func xlsxStreamRowMaxSharedSI(rowXML []byte, used map[int]bool) int {
	if !bytes.Contains(rowXML, []byte("shared")) {
		return -1
	}
	maxSI := -1
	sc := newXMLScanner(rowXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("f") && strings.EqualFold(sc.attrValue("t"), "shared") {
			if siV, ok := parseIntBytes([]byte(sc.attrValue("si"))); ok && siV >= 0 {
				si := int(siV)
				if used != nil {
					used[si] = true
				}
				if si > maxSI {
					maxSI = si
				}
			}
		}
	}
	return maxSI
}

// xlsxStreamFindNextSharedCutRow 在有序覆写行列表overrideKeys中查找首个会打断共享公式区间(startRow..endRow, startCol..endCol)的覆写行号
// 入参: startRow 起始搜索0基行号(不含自身), endRow 共享公式区末行, startCol 共享公式区起列, endCol 共享公式区末列, si 共享公式组号, overrideKeys 升序覆写行号切片, overrides 覆写行映射表
// 返回: int 首个冲突覆写行号，无冲突返回-1
func xlsxStreamFindNextSharedCutRow(startRow, endRow, startCol, endCol, si int, overrideKeys []int, overrides map[int]xlsxStreamPatchRow) int {
	if endRow <= startRow || len(overrideKeys) == 0 {
		return -1
	}
	lo := sort.SearchInts(overrideKeys, startRow+1)
	for i := lo; i < len(overrideKeys); i++ {
		r := overrideKeys[i]
		if r > endRow {
			break
		}
		pr := overrides[r]
		if pr.isSparse {
			for col, sc := range pr.sparse {
				if col >= startCol && col <= endCol {
					if !(strings.EqualFold(sc.FormulaType, "shared") && sc.FormulaSharedIndex == si) {
						return r
					}
				}
			}
			continue
		}
		for col := startCol; col <= endCol; col++ {
			if col >= len(pr.cells) {
				return r
			}
			oc := pr.cells[col]
			if !(strings.EqualFold(oc.FormulaType, "shared") && oc.FormulaSharedIndex == si) {
				return r
			}
		}
	}
	return -1
}

// xlsxStreamShrinkRowSharedMasters 扫描透传模板行中的共享公式主格，若后续存在被覆写的子行则原地收缩其ref范围并登记待拆分从格模板
// 入参: rowXML 待写出模板<row>XML字节切片, rowIdx 当前行0基行号, tagPfx 命名空间标签前缀, overrideKeys 升序覆写行号切片, overrides 覆写行映射表, splitMap 待拆分共享公式模板映射
// 返回: []byte 收缩共享公式ref后的行XML字节切片
func xlsxStreamShrinkRowSharedMasters(rowXML []byte, rowIdx int, tagPfx string, overrideKeys []int, overrides map[int]xlsxStreamPatchRow, splitMap *map[int]xlsxStreamOrphanShared) []byte {
	if len(overrideKeys) == 0 || !bytes.Contains(rowXML, []byte("shared")) {
		return rowXML
	}
	s := string(rowXML)
	pos := 0
	curCol := -1
	changed := false
	var out strings.Builder
	for pos < len(s) {
		cos, coe, _, cce, _, cSelf, okC := xlsxStreamFindXMLElement(s[pos:], "c")
		if !okC {
			break
		}
		absOS, absOE, absCE := pos+cos, pos+coe, pos+cce
		cellRow, cellCol := rowIdx, curCol+1
		csc := newXMLScanner([]byte(s[absOS:absOE]))
		for csc.next() {
			if csc.kind == xmlStart || csc.kind == xmlSelfClose {
				if rAttr := csc.attrValue("r"); rAttr != "" {
					if pr, pc, ok := xlsxParseCellRef(rAttr); ok {
						cellRow, cellCol = pr, pc
					}
				}
				break
			}
		}
		curCol = cellCol
		if !cSelf {
			cellInner := s[absOE:absCE]
			fos, foe, fcs, fce, fFull, fSelf, okF := xlsxStreamFindXMLElement(cellInner, "f")
			if okF && !fSelf && fcs >= foe {
				fOpen := cellInner[fos:foe]
				fTextRaw := cellInner[foe:fcs]
				fsc := newXMLScanner([]byte(fOpen))
				fType, fRef := "", ""
				fSI := -1
				for fsc.next() {
					if fsc.kind == xmlStart || fsc.kind == xmlSelfClose {
						fType = fsc.attrValue("t")
						fRef = fsc.attrValue("ref")
						if siV, okSI := parseIntBytes([]byte(fsc.attrValue("si"))); okSI && siV >= 0 {
							fSI = int(siV)
						}
						break
					}
				}
				if strings.EqualFold(fType, "shared") && fSI >= 0 && fRef != "" && strings.TrimSpace(fTextRaw) != "" {
					if rng, okRng := xlsxParseRangeRef(fRef); okRng && rng.EndRow > cellRow {
						cutRow := xlsxStreamFindNextSharedCutRow(cellRow, rng.EndRow, rng.StartCol, rng.EndCol, fSI, overrideKeys, overrides)
						if cutRow > cellRow {
							newEndR := cutRow - 1
							newRef := xlsxFormatCellRef(cellRow, cellCol)
							if newEndR > cellRow || rng.EndCol > cellCol {
								newRef = xlsxFormatRangeRef(CellRange{StartRow: cellRow, StartCol: cellCol, EndRow: newEndR, EndCol: max(cellCol, rng.EndCol)})
							}
							newOpen := xlsxStreamSetTagAttr(fOpen, "ref", newRef)
							if !changed {
								out.Grow(len(s) + 64)
								out.WriteString(s[:absOE+fos])
								changed = true
							} else {
								out.WriteString(s[pos : absOE+fos])
							}
							out.WriteString(newOpen)
							out.WriteString(cellInner[foe:fce])
							out.WriteString(s[absOE+fce : absCE])
							if *splitMap == nil {
								*splitMap = make(map[int]xlsxStreamOrphanShared)
							}
							fRawDecoded := decodeXMLText([]byte(fTextRaw))
							if fBodySc := newXMLScanner([]byte(cellInner[fos:fce])); fBodySc.next() && fBodySc.kind == xmlStart {
								fRawDecoded = fBodySc.readElementText()
							}
							formula := decodeXString(fRawDecoded)
							(*splitMap)[fSI] = xlsxStreamOrphanShared{
								masterRow:     cellRow,
								masterCol:     cellCol,
								formula:       formula,
								hasRef:        true,
								refRng:        rng,
								splitAfterRow: cutRow,
							}
							pos = absCE
							continue
						}
					}
				}
				_ = fFull
			}
		}
		if changed {
			out.WriteString(s[pos:absCE])
		}
		pos = absCE
	}
	if !changed {
		return rowXML
	}
	out.WriteString(s[pos:])
	return []byte(out.String())
}

// xlsxStreamPromoteOrphanedSharedInRow 将被覆写行孤立或被子行截断的共享公式主格按连续存活段安全拆分并提升至后续存活从格，确保ref严格连续不跨覆写行且si全局唯一
// 入参: rowXML 待写出模板<row>XML字节切片, rowIdx 当前行0基行号, tagPfx 命名空间标签前缀, orphaned 孤立与待拆分共享公式映射, nextSI 下一个可用全局唯一si指针, usedSI 已占用共享公式组号集合, overrideKeys 升序覆写行号切片, overrides 覆写行映射表
// 返回: []byte 提升或重映射共享公式后的行XML字节切片
func xlsxStreamPromoteOrphanedSharedInRow(rowXML []byte, rowIdx int, tagPfx string, orphaned map[int]xlsxStreamOrphanShared, nextSI *int, usedSI map[int]bool, overrideKeys []int, overrides map[int]xlsxStreamPatchRow) []byte {
	if len(orphaned) == 0 || !bytes.Contains(rowXML, []byte("shared")) {
		return rowXML
	}
	prCur, hasCurOv := overrides[rowIdx]
	curIsSparse := hasCurOv && prCur.isSparse
	cellOverridden := func(col, si int) bool {
		if !curIsSparse {
			return false
		}
		sc, touched := prCur.sparse[col]
		return touched && !(strings.EqualFold(sc.FormulaType, "shared") && sc.FormulaSharedIndex == si)
	}
	rowHasSparseConflict := func(m xlsxStreamOrphanShared, si int) bool {
		if !curIsSparse {
			return false
		}
		for col, sc := range prCur.sparse {
			if m.hasRef && (col < m.refRng.StartCol || col > m.refRng.EndCol) {
				continue
			}
			if !(strings.EqualFold(sc.FormulaType, "shared") && sc.FormulaSharedIndex == si) {
				return true
			}
		}
		return false
	}
	s := string(rowXML)
	pos := 0
	curCol := -1
	changed := false
	var out strings.Builder
	for pos < len(s) && len(orphaned) > 0 {
		cos, coe, _, cce, _, cSelf, okC := xlsxStreamFindXMLElement(s[pos:], "c")
		if !okC {
			break
		}
		absOS, absOE, absCE := pos+cos, pos+coe, pos+cce
		cellRow, cellCol := rowIdx, curCol+1
		csc := newXMLScanner([]byte(s[absOS:absOE]))
		for csc.next() {
			if csc.kind == xmlStart || csc.kind == xmlSelfClose {
				if rAttr := csc.attrValue("r"); rAttr != "" {
					if pr, pc, ok := xlsxParseCellRef(rAttr); ok {
						cellRow, cellCol = pr, pc
					}
				}
				break
			}
		}
		curCol = cellCol
		if !cSelf {
			cellInner := s[absOE:absCE]
			fos, foe, fcs, fce, fFull, fSelf, okF := xlsxStreamFindXMLElement(cellInner, "f")
			if okF {
				fOpen := cellInner[fos:foe]
				fText := ""
				if !fSelf && fcs >= foe {
					fText = strings.TrimSpace(cellInner[foe:fcs])
				}
				fsc := newXMLScanner([]byte(fOpen))
				fType := ""
				fSI := -1
				for fsc.next() {
					if fsc.kind == xmlStart || fsc.kind == xmlSelfClose {
						fType = fsc.attrValue("t")
						if siV, okSI := parseIntBytes([]byte(fsc.attrValue("si"))); okSI && siV >= 0 {
							fSI = int(siV)
						}
						break
					}
				}
				if strings.EqualFold(fType, "shared") && fSI >= 0 {
					if master, hit := orphaned[fSI]; hit && !cellOverridden(cellCol, fSI) {
						isSlave := fText == ""
						isBrokenMaster := !isSlave && cellRow == master.masterRow && cellCol == master.masterCol
						matchedSegIdx := -1
						if isSlave {
							for siIdx, seg := range master.segs {
								if cellRow >= seg.startRow && cellRow <= seg.endRow && cellCol >= seg.startCol && cellCol <= seg.endCol {
									matchedSegIdx = siIdx
									break
								}
							}
						}
						if matchedSegIdx >= 0 {
							segSI := master.segs[matchedSegIdx].si
							if segSI != fSI {
								fTagName := fFull
								if fTagName == "" {
									fTagName = tagPfx + "f"
								}
								var fBuf []byte
								fBuf = append(fBuf, '<')
								fBuf = append(fBuf, fTagName...)
								fBuf = append(fBuf, ` t="shared" si="`...)
								fBuf = strconv.AppendInt(fBuf, int64(segSI), 10)
								fBuf = append(fBuf, `"/>`...)
								if !changed {
									out.Grow(len(s) + len(fBuf))
									out.WriteString(s[:absOE+fos])
									changed = true
								} else {
									out.WriteString(s[pos : absOE+fos])
								}
								out.Write(fBuf)
								out.WriteString(s[absOE+fce : absCE])
								pos = absCE
								continue
							}
						} else if (isSlave || isBrokenMaster) && rowHasSparseConflict(master, fSI) && cellRow >= master.splitAfterRow {
							shifted := master.formula
							if cellRow != master.masterRow || cellCol != master.masterCol {
								shifted = xlsxShiftFormula(master.formula, cellRow-master.masterRow, cellCol-master.masterCol)
							}
							fTagName := fFull
							if fTagName == "" {
								fTagName = tagPfx + "f"
							}
							var fBuf []byte
							fBuf = append(fBuf, '<')
							fBuf = append(fBuf, fTagName...)
							fBuf = append(fBuf, '>')
							fBuf = appendXMLEscaped(fBuf, shifted)
							fBuf = append(fBuf, `</`...)
							fBuf = append(fBuf, fTagName...)
							fBuf = append(fBuf, '>')
							if !changed {
								out.Grow(len(s) + len(fBuf))
								out.WriteString(s[:absOE+fos])
								changed = true
							} else {
								out.WriteString(s[pos : absOE+fos])
							}
							out.Write(fBuf)
							out.WriteString(s[absOE+fce : absCE])
							if cellRow > master.splitAfterRow {
								master.splitAfterRow = cellRow
								orphaned[fSI] = master
							}
							pos = absCE
							continue
						} else if isSlave && cellRow > master.splitAfterRow {
							shifted := xlsxShiftFormula(master.formula, cellRow-master.masterRow, cellCol-master.masterCol)
							segEndR := cellRow
							segEndC := cellCol
							if master.hasRef {
								segEndR = max(cellRow, master.refRng.EndRow)
								segEndC = max(cellCol, master.refRng.EndCol)
							}
							for _, seg := range master.segs {
								if seg.endRow >= cellRow && seg.startCol > cellCol && seg.startCol-1 < segEndC {
									segEndC = seg.startCol - 1
								}
							}
							if master.hasRef {
								if cut := xlsxStreamFindNextSharedCutRow(cellRow, segEndR, cellCol, segEndC, fSI, overrideKeys, overrides); cut > cellRow {
									segEndR = cut - 1
								}
							}
							useSI := fSI
							if master.canReuseOrigSI {
								master.canReuseOrigSI = false
							} else if nextSI != nil {
								const maxInt = int(^uint(0) >> 1)
								for usedSI != nil && usedSI[*nextSI] && *nextSI < maxInt {
									*nextSI++
								}
								useSI = *nextSI
								if *nextSI < maxInt {
									*nextSI++
								}
							}
							if usedSI != nil {
								usedSI[useSI] = true
							}
							newRef := xlsxFormatCellRef(cellRow, cellCol)
							if segEndR > cellRow || segEndC > cellCol {
								newRef = xlsxFormatRangeRef(CellRange{StartRow: cellRow, StartCol: cellCol, EndRow: segEndR, EndCol: segEndC})
							}
							fTagName := fFull
							if fTagName == "" {
								fTagName = tagPfx + "f"
							}
							var fBuf []byte
							fBuf = append(fBuf, '<')
							fBuf = append(fBuf, fTagName...)
							fBuf = append(fBuf, ` t="shared" ref="`...)
							fBuf = append(fBuf, newRef...)
							fBuf = append(fBuf, `" si="`...)
							fBuf = strconv.AppendInt(fBuf, int64(useSI), 10)
							fBuf = append(fBuf, `">`...)
							fBuf = appendXMLEscaped(fBuf, shifted)
							fBuf = append(fBuf, `</`...)
							fBuf = append(fBuf, fTagName...)
							fBuf = append(fBuf, '>')
							if !changed {
								out.Grow(len(s) + len(fBuf))
								out.WriteString(s[:absOE+fos])
								changed = true
							} else {
								out.WriteString(s[pos : absOE+fos])
							}
							out.Write(fBuf)
							out.WriteString(s[absOE+fce : absCE])
							master.segs = append(master.segs, xlsxStreamSharedSeg{
								si:       useSI,
								startRow: cellRow,
								endRow:   segEndR,
								startCol: cellCol,
								endCol:   segEndC,
							})
							orphaned[fSI] = master
							pos = absCE
							continue
						}
					}
				}
			}
		}
		if changed {
			out.WriteString(s[pos:absCE])
		}
		pos = absCE
	}
	for si, m := range orphaned {
		if len(m.segs) > 0 {
			kept := m.segs[:0]
			for _, seg := range m.segs {
				if seg.endRow > rowIdx {
					kept = append(kept, seg)
				}
			}
			m.segs = kept
			orphaned[si] = m
		}
		if len(m.segs) == 0 && m.hasRef && rowIdx >= m.refRng.EndRow {
			delete(orphaned, si)
		}
	}
	if !changed {
		return rowXML
	}
	out.WriteString(s[pos:])
	return []byte(out.String())
}

// xlsxStreamFilterTablePartsXML 按缺失关系ID集合仅移除对应<tablePart>条目并更新count，剩余有效项为0时才移除<tableParts>容器
// 入参: sheetXML 工作表XML字节切片, droppedRIDs 需剔除的结构化表格关系ID集合
// 返回: []byte 更新后的工作表XML字节切片
func xlsxStreamFilterTablePartsXML(sheetXML []byte, droppedRIDs map[string]bool) []byte {
	if len(droppedRIDs) == 0 || len(sheetXML) == 0 {
		return sheetXML
	}
	s := string(sheetXML)
	osPos, oePos, csPos, cePos, _, isSelf, ok := xlsxStreamFindDirectChildXMLElement(s, "tableParts")
	if !ok {
		return sheetXML
	}
	if isSelf {
		return []byte(s[:osPos] + s[cePos:])
	}
	inner := s[oePos:csPos]
	var keptInner strings.Builder
	keptInner.Grow(len(inner))
	pos := 0
	keptCount := 0
	for pos < len(inner) {
		eos, eoe, _, ece, _, _, okTP := xlsxStreamFindXMLElement(inner[pos:], "tablePart")
		if !okTP {
			keptInner.WriteString(inner[pos:])
			break
		}
		keptInner.WriteString(inner[pos : pos+eos])
		rid := ""
		sc := newXMLScanner([]byte(inner[pos+eos : pos+eoe]))
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				rid = xlsxAttrRelID(sc, "id")
				break
			}
		}
		if !droppedRIDs[rid] {
			keptInner.WriteString(inner[pos+eos : pos+ece])
			keptCount++
		}
		pos += ece
	}
	if keptCount == 0 {
		return []byte(s[:osPos] + s[cePos:])
	}
	newOpen := xlsxStreamSetTagAttr(s[osPos:oePos], "count", strconv.Itoa(keptCount))
	var out strings.Builder
	out.Grow(len(s))
	out.WriteString(s[:osPos])
	out.WriteString(newOpen)
	out.WriteString(keptInner.String())
	out.WriteString(s[csPos:])
	return []byte(out.String())
}

// xlsxStreamMergeSparseRowXML 将稀疏列修补精准合并到模板原<row>XML中，仅替换或插入指定列并原样透传其余未修改单元格
// 入参: origRowXML 原模板<row>XML字节切片, rowIdx 当前行0基行号, tagPfx 命名空间标签前缀, pr 稀疏修补行配置, inheritStyles 继承列样式映射, cw 单元格流式写出器, maxStyleID 最大合法样式ID指针
// 返回: []byte 合并后的完整<row>XML字节切片
func xlsxStreamMergeSparseRowXML(origRowXML []byte, rowIdx int, tagPfx string, pr xlsxStreamPatchRow, inheritStyles map[int]int, cw *SheetStreamWriter, maxStyleID *int) []byte {
	s := string(origRowXML)
	ros, roe, rcs, _, rFull, rSelf, okR := xlsxStreamFindXMLElement(s, "row")
	if !okR {
		return origRowXML
	}
	rowTagName := rFull
	if rowTagName == "" {
		rowTagName = tagPfx + "row"
	}
	openTag := s[ros:roe]
	if rSelf {
		openTag = strings.TrimSuffix(strings.TrimSpace(openTag), "/>") + ">"
	}
	if pr.hasOp {
		if pr.opts.StyleID > 0 && pr.opts.StyleID <= *maxStyleID {
			openTag = xlsxStreamSetTagAttr(openTag, "s", strconv.Itoa(pr.opts.StyleID))
			openTag = xlsxStreamSetTagAttr(openTag, "customFormat", "1")
		}
		if pr.opts.HeightPt > 0 && !math.IsNaN(pr.opts.HeightPt) && !math.IsInf(pr.opts.HeightPt, 0) {
			openTag = xlsxStreamSetTagAttr(openTag, "ht", xlsxFormatFloatTrim(pr.opts.HeightPt, 2))
			openTag = xlsxStreamSetTagAttr(openTag, "customHeight", "1")
		} else if pr.opts.CustomHeight {
			openTag = xlsxStreamSetTagAttr(openTag, "customHeight", "1")
		}
		if pr.opts.Hidden {
			openTag = xlsxStreamSetTagAttr(openTag, "hidden", "1")
		}
		if pr.opts.OutlineLevel > 0 {
			openTag = xlsxStreamSetTagAttr(openTag, "outlineLevel", strconv.Itoa(pr.opts.OutlineLevel))
		}
		if pr.opts.Collapsed {
			openTag = xlsxStreamSetTagAttr(openTag, "collapsed", "1")
		}
	}
	type origCellSeg struct {
		col     int
		styleID int
		raw     string
	}
	var origCells []origCellSeg
	if !rSelf && rcs >= roe {
		inner := s[roe:rcs]
		pos := 0
		curCol := -1
		for pos < len(inner) {
			cos, coe, _, cce, _, _, okC := xlsxStreamFindXMLElement(inner[pos:], "c")
			if !okC {
				break
			}
			absOS, absOE, absCE := pos+cos, pos+coe, pos+cce
			col := curCol + 1
			sid := 0
			csc := newXMLScanner([]byte(inner[absOS:absOE]))
			for csc.next() {
				if csc.kind == xmlStart || csc.kind == xmlSelfClose {
					if rAttr := csc.attrValue("r"); rAttr != "" {
						if _, pc, ok := xlsxParseCellRef(rAttr); ok {
							col = pc
						}
					}
					if sv, okS := parseIntBytes([]byte(csc.attrValue("s"))); okS && sv > 0 {
						sid = int(sv)
					}
					break
				}
			}
			curCol = col
			origCells = append(origCells, origCellSeg{col: col, styleID: sid, raw: inner[absOS:absCE]})
			pos = absCE
		}
	}
	patchCols := make([]int, 0, len(pr.sparse))
	for c := range pr.sparse {
		patchCols = append(patchCols, c)
	}
	sort.Ints(patchCols)
	var buf []byte
	buf = append(buf, openTag...)
	oi, pi := 0, 0
	for oi < len(origCells) || pi < len(patchCols) {
		if oi < len(origCells) && (pi >= len(patchCols) || origCells[oi].col < patchCols[pi]) {
			buf = append(buf, origCells[oi].raw...)
			oi++
			continue
		}
		pCol := patchCols[pi]
		pi++
		cell := pr.sparse[pCol]
		origSID := 0
		if oi < len(origCells) && origCells[oi].col == pCol {
			origSID = origCells[oi].styleID
			oi++
		}
		if cell.StyleID == 0 {
			if origSID > 0 {
				cell.StyleID = origSID
			} else if inheritStyles != nil && inheritStyles[pCol] > 0 {
				cell.StyleID = inheritStyles[pCol]
			}
		}
		buf = cw.appendStreamCellXML(buf, rowIdx, pCol, &cell, maxStyleID)
	}
	buf = append(buf, "</"...)
	buf = append(buf, rowTagName...)
	return append(buf, '>')
}

// xlsxStreamEnsureWorksheetRelNS 确保工作表头部<worksheet>开标签已声明关系命名空间xmlns:r供外部超链接r:id使用
// 入参: headXML 工作表<sheetData>之前的头部XML, relNS 关系命名空间URI（留空采用Transitional URI）
// 返回: []byte 补齐命名空间声明后的头部XML
func xlsxStreamEnsureWorksheetRelNS(headXML []byte, relNS string) []byte {
	s := string(headXML)
	os, oe, _, _, _, _, ok := xlsxStreamFindXMLElement(s, "worksheet")
	if !ok || oe <= os {
		return headXML
	}
	openTag := s[os:oe]
	if strings.Contains(openTag, "xmlns:r=") {
		return headXML
	}
	if relNS == "" {
		relNS = xlsxNSRels
	}
	updated := xlsxStreamSetTagAttr(openTag, "xmlns:r", relNS)
	return []byte(s[:os] + updated + s[oe:])
}

// xlsxStreamMergeSheetHyperlinksTailWithPrefix 将流式修补收集到的超链接条目合并写入工作表尾部XML的<hyperlinks>节（使用准确标签前缀防注释误判、支持重叠区域超链接矩形差集拆分并返回最终保留的原外部关系ID集合）
// 入参: tailXML 工作表</sheetData>之后的尾部XML文本, tagPfx 真实工作表命名空间标签前缀, links 本次修补收集到的超链接切片
// 返回: string 合并超链接后的尾部XML文本, map[string]bool 最终仍被引用的模板原有r:id集合
func xlsxStreamMergeSheetHyperlinksTailWithPrefix(tailXML, tagPfx string, links []xlsxStreamHyperlink) (string, map[string]bool) {
	if len(links) == 0 {
		return tailXML, nil
	}
	rootFull := tagPfx + "worksheet"
	prefixWrap := "<" + rootFull + ">"
	wrapped := prefixWrap + tailXML
	os, oe, cs, ce, fullName, selfClose, hasExisting := xlsxStreamFindDirectChildXMLElement(wrapped, "hyperlinks")
	hlTagPfx := tagPfx
	if hasExisting {
		if colon := strings.IndexByte(fullName, ':'); colon > 0 {
			hlTagPfx = fullName[:colon+1]
		} else {
			hlTagPfx = ""
		}
	}
	patchCoords := make([]xlsxMergeKey, 0, len(links))
	patchSet := make(map[xlsxMergeKey]bool, len(links))
	var addBuf []byte
	for _, hl := range links {
		k := xlsxMergeKey{row: hl.row, col: hl.col}
		if !patchSet[k] {
			patchSet[k] = true
			patchCoords = append(patchCoords, k)
		}
		ref := xlsxFormatCellRef(hl.row, hl.col)
		addBuf = append(addBuf, '<')
		addBuf = append(addBuf, hlTagPfx...)
		addBuf = append(addBuf, `hyperlink ref="`...)
		addBuf = append(addBuf, ref...)
		addBuf = append(addBuf, '"')
		if hl.rid != "" {
			addBuf = append(addBuf, ` r:id="`...)
			addBuf = append(addBuf, hl.rid...)
			addBuf = append(addBuf, '"')
		}
		if hl.location != "" {
			addBuf = append(addBuf, ` location="`...)
			addBuf = xlsxAppendXStringXML(addBuf, hl.location)
			addBuf = append(addBuf, '"')
		}
		if hl.tooltip != "" {
			addBuf = append(addBuf, ` tooltip="`...)
			addBuf = xlsxAppendXStringXML(addBuf, hl.tooltip)
			addBuf = append(addBuf, '"')
		}
		addBuf = append(addBuf, `/>`...)
	}
	keptOrigRIDs := make(map[string]bool)
	if hasExisting {
		if selfClose {
			openTag := strings.TrimSuffix(strings.TrimSpace(wrapped[os:oe]), "/>") + ">"
			merged := wrapped[:os] + openTag + string(addBuf) + "</" + fullName + ">" + wrapped[ce:]
			return merged[len(prefixWrap):], keptOrigRIDs
		}
		inner := wrapped[oe:cs]
		var kept strings.Builder
		pos := 0
		for pos < len(inner) {
			hos, hoe, _, hce, _, _, hok := xlsxStreamFindXMLElement(inner[pos:], "hyperlink")
			if !hok {
				kept.WriteString(inner[pos:])
				break
			}
			kept.WriteString(inner[pos : pos+hos])
			elem := inner[pos+hos : pos+hce]
			openLen := hoe - hos
			refVal := ""
			origRID := ""
			hsc := newXMLScanner([]byte(elem))
			for hsc.next() {
				if (hsc.kind == xmlStart || hsc.kind == xmlSelfClose) && hsc.isLocal("hyperlink") {
					refVal = strings.TrimSpace(hsc.attrValue("ref"))
					origRID = strings.TrimSpace(hsc.attrValue("id"))
					break
				}
			}
			if rng, okRng := xlsxParseRangeRef(refVal); okRng {
				var overlaps []xlsxMergeKey
				for _, pk := range patchCoords {
					if pk.row >= rng.StartRow && pk.row <= rng.EndRow && pk.col >= rng.StartCol && pk.col <= rng.EndCol {
						overlaps = append(overlaps, pk)
					}
				}
				if len(overlaps) == 0 {
					kept.WriteString(elem)
					if origRID != "" {
						keptOrigRIDs[origRID] = true
					}
				} else {
					rem := []CellRange{rng}
					for _, pk := range overlaps {
						var nextRem []CellRange
						for _, sub := range rem {
							nextRem = append(nextRem, xlsxSubtractCellFromRange(sub, pk.row, pk.col)...)
						}
						rem = nextRem
						if len(rem) == 0 {
							break
						}
					}
					if len(rem) > 0 {
						openPart := elem[:openLen]
						restPart := elem[openLen:]
						for _, sub := range rem {
							subRef := xlsxFormatCellRef(sub.StartRow, sub.StartCol)
							if sub.EndRow > sub.StartRow || sub.EndCol > sub.StartCol {
								subRef = xlsxFormatRangeRef(sub)
							}
							kept.WriteString(xlsxStreamSetTagAttr(openPart, "ref", subRef))
							kept.WriteString(restPart)
						}
						if origRID != "" {
							keptOrigRIDs[origRID] = true
						}
					}
				}
			} else {
				kept.WriteString(elem)
				if origRID != "" {
					keptOrigRIDs[origRID] = true
				}
			}
			pos += hce
		}
		merged := wrapped[:oe] + kept.String() + string(addBuf) + wrapped[cs:]
		return merged[len(prefixWrap):], keptOrigRIDs
	}
	hlBlock := "<" + tagPfx + "hyperlinks>" + string(addBuf) + "</" + tagPfx + "hyperlinks>"
	merged := xlsxStreamInsertBeforeTags(wrapped, hlBlock, []string{
		"printOptions", "pageMargins", "pageSetup", "headerFooter",
		"rowBreaks", "colBreaks", "customProperties", "cellWatches",
		"ignoredErrors", "smartTags", "drawing", "legacyDrawing",
		"legacyDrawingHF", "drawingHF", "picture",
		"oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
	}, "worksheet")
	return merged[len(prefixWrap):], keptOrigRIDs
}

// xlsxStreamReplaceTemplateString 将文本中的{{key}}占位符替换为映射表中的对应字符串值
// 入参: s 原始文本, vars 模板变量映射表
// 返回: string 替换后的文本, any 若整格恰好为单个纯占位符则返回其原生Go值, bool 是否为纯占位符, bool 是否发生替换
func xlsxStreamReplaceTemplateString(s string, vars map[string]any) (string, any, bool, bool) {
	if len(vars) == 0 || !strings.Contains(s, "{{") {
		return s, nil, false, false
	}
	tr := strings.TrimSpace(s)
	if strings.HasPrefix(tr, "{{") && strings.HasSuffix(tr, "}}") && strings.Count(tr, "{{") == 1 && strings.Count(tr, "}}") == 1 {
		key := strings.TrimSpace(tr[2 : len(tr)-2])
		if v, ok := vars[key]; ok {
			return "", v, true, true
		}
		return s, nil, false, false
	}
	var sb strings.Builder
	changed := false
	i := 0
	for i < len(s) {
		openIdx := strings.Index(s[i:], "{{")
		if openIdx < 0 {
			if changed {
				sb.WriteString(s[i:])
			}
			break
		}
		absOpen := i + openIdx
		closeRel := strings.Index(s[absOpen+2:], "}}")
		if closeRel < 0 {
			if changed {
				sb.WriteString(s[i:])
			}
			break
		}
		absClose := absOpen + 2 + closeRel
		key := strings.TrimSpace(s[absOpen+2 : absClose])
		if v, ok := vars[key]; ok {
			if !changed {
				sb.Grow(len(s) + 32)
				changed = true
			}
			sb.WriteString(s[i:absOpen])
			if v != nil {
				sb.WriteString(fmt.Sprint(v))
			}
			i = absClose + 2
			continue
		}
		if changed {
			sb.WriteString(s[i : absClose+2])
		}
		i = absClose + 2
	}
	if !changed {
		return s, nil, false, false
	}
	return sb.String(), nil, false, true
}

// xlsxStreamReadBytesUntilLimit 从缓冲读取器读取字节直至遇到目标分隔字节delim（含delim），仅在maxBytes>0且超限时返回ErrLimitExceeded
// 入参: br 缓冲读取器, delim 终止分隔字节, maxBytes 允许读取的最大字节预算(<=0表示不设限)
// 返回: []byte 读入的字节切片, error 读取或超限错误
func xlsxStreamReadBytesUntilLimit(br *bufio.Reader, delim byte, maxBytes int64) ([]byte, error) {
	var out []byte
	for {
		frag, err := br.ReadSlice(delim)
		if maxBytes > 0 && int64(len(out))+int64(len(frag)) > maxBytes {
			return nil, fmt.Errorf("%w: stream xml buffer exceeds %d bytes", ErrLimitExceeded, maxBytes)
		}
		out = append(out, frag...)
		if err == nil {
			return out, nil
		}
		if errors.Is(err, bufio.ErrBufferFull) {
			continue
		}
		return out, err
	}
}

// xlsxStreamReadUntilSheetDataLimit 流式读取模板工作表头部直至<sheetData>开始标签或<sheetData/>自闭合标签（maxBytes<=0表示不设限）
// 入参: br 源工作表缓冲读取器, maxBytes 允许缓冲的最大字节上限(<=0表示不设限)
// 返回: []byte <sheetData>之前的头部字节, []byte <sheetData...>起始标签字节, bool 是否为自闭合<sheetData/>, error 读取、超限或格式错误
func xlsxStreamReadUntilSheetDataLimit(br *bufio.Reader, maxBytes int64) ([]byte, []byte, bool, error) {
	var head []byte
	for {
		var chunkLim int64
		if maxBytes > 0 {
			rem := maxBytes - int64(len(head))
			if rem <= 0 {
				return nil, nil, false, fmt.Errorf("%w: worksheet header exceeds %d bytes", ErrLimitExceeded, maxBytes)
			}
			chunkLim = rem + 1
		}
		chunk, err := xlsxStreamReadBytesUntilLimit(br, '<', chunkLim)
		if err != nil {
			return head, nil, false, err
		}
		head = append(head, chunk[:len(chunk)-1]...)
		var tagLim int64
		if maxBytes > 0 {
			rem := maxBytes - int64(len(head))
			if rem <= 0 {
				return nil, nil, false, fmt.Errorf("%w: worksheet header exceeds %d bytes", ErrLimitExceeded, maxBytes)
			}
			tagLim = rem
		}
		tag, err := xlsxStreamReadTagRestLimit(br, tagLim)
		if err != nil {
			return head, nil, false, err
		}
		name, isClose, isSelf := xlsxStreamInspectTagHeader(tag)
		if !isClose && name == "sheetData" {
			return head, tag, isSelf, nil
		}
		head = append(head, tag...)
	}
}

// xlsxStreamReadTagRest 在已读入起始'<'后流式读取完整XML标签、注释或CDATA并返回完整字节切片
// 入参: br 缓冲读取器
// 返回: []byte 完整标签、注释或CDATA字节, error 读取错误
func xlsxStreamReadTagRest(br *bufio.Reader) ([]byte, error) {
	return xlsxStreamReadTagRestLimit(br, 0)
}

// xlsxStreamReadTagRestLimit 在已读入起始'<'后读取完整XML标签、注释或CDATA并返回完整字节切片（maxBytes<=0表示不设限）
// 入参: br 缓冲读取器, maxBytes 允许读取的最大字节上限(<=0表示不设限)
// 返回: []byte 完整标签、注释或CDATA字节, error 读取或超限错误
func xlsxStreamReadTagRestLimit(br *bufio.Reader, maxBytes int64) ([]byte, error) {
	tag := []byte{'<'}
	var quote byte
	inComment := false
	inCDATA := false
	for {
		b, err := br.ReadByte()
		if err != nil {
			return nil, err
		}
		if maxBytes > 0 && int64(len(tag))+1 > maxBytes {
			return nil, fmt.Errorf("%w: xml tag exceeds %d bytes", ErrLimitExceeded, maxBytes)
		}
		tag = append(tag, b)
		if inComment {
			if len(tag) >= 7 && bytes.HasSuffix(tag, []byte("-->")) {
				return tag, nil
			}
			continue
		}
		if inCDATA {
			if len(tag) >= 12 && bytes.HasSuffix(tag, []byte("]]>")) {
				return tag, nil
			}
			continue
		}
		if len(tag) == 4 && bytes.Equal(tag, []byte("<!--")) {
			inComment = true
			continue
		}
		if len(tag) == 9 && bytes.Equal(tag, []byte("<![CDATA[")) {
			inCDATA = true
			continue
		}
		if quote != 0 {
			if b == quote {
				quote = 0
			}
			continue
		}
		if b == '"' || b == '\'' {
			quote = b
			continue
		}
		if b == '>' {
			return tag, nil
		}
	}
}

// xlsxStreamInspectTagHeader 提取XML标签的本地名称、是否闭标签与是否自闭合标签
// 入参: tag 以'<'开头以'>'结尾的XML标签切片
// 返回: string 本地标签名, bool 是否为闭标签, bool 是否为自闭合标签
func xlsxStreamInspectTagHeader(tag []byte) (string, bool, bool) {
	n := len(tag)
	if n < 3 || tag[0] != '<' || tag[n-1] != '>' {
		return "", false, false
	}
	i := 1
	isClose := false
	if tag[i] == '/' {
		isClose = true
		i++
	} else if tag[i] == '!' || tag[i] == '?' {
		return "", false, false
	}
	start := i
	for i < n-1 && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	raw := tag[start:i]
	if colon := bytes.IndexByte(raw, ':'); colon >= 0 {
		raw = raw[colon+1:]
	}
	isSelf := !isClose && n >= 4 && tag[n-2] == '/'
	return string(raw), isClose, isSelf
}

// xlsxStreamTagPrefix 提取XML起始或闭标签名称中的命名空间前缀(含冒号，无前缀返回空串)
// 入参: tag 以'<'开头以'>'结尾的XML标签切片
// 返回: string 命名空间前缀(如"x:")或空串
func xlsxStreamTagPrefix(tag []byte) string {
	n := len(tag)
	if n < 3 || tag[0] != '<' || tag[n-1] != '>' {
		return ""
	}
	i := 1
	if tag[i] == '/' {
		i++
	} else if tag[i] == '!' || tag[i] == '?' {
		return ""
	}
	start := i
	for i < n-1 && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	raw := tag[start:i]
	if colon := bytes.IndexByte(raw, ':'); colon > 0 {
		return string(raw[:colon+1])
	}
	return ""
}

// xlsxStreamPrefixXMLTags 为无前缀SpreadsheetML片段中所有元素开闭标签名注入目标命名空间前缀
// 入参: xmlBytes 无前缀元素XML片段, tagPfx 目标命名空间前缀(如"x:")
// 返回: []byte 注入前缀后的XML字节切片
func xlsxStreamPrefixXMLTags(xmlBytes []byte, tagPfx string) []byte {
	if tagPfx == "" || len(xmlBytes) == 0 {
		return xmlBytes
	}
	out := make([]byte, 0, len(xmlBytes)+len(tagPfx)*8)
	n := len(xmlBytes)
	for i := 0; i < n; {
		lt := bytes.IndexByte(xmlBytes[i:], '<')
		if lt < 0 {
			out = append(out, xmlBytes[i:]...)
			break
		}
		if lt > 0 {
			out = append(out, xmlBytes[i:i+lt]...)
			i += lt
		}
		if bytes.HasPrefix(xmlBytes[i:], []byte("<!--")) {
			if end := bytes.Index(xmlBytes[i+4:], []byte("-->")); end >= 0 {
				out = append(out, xmlBytes[i:i+4+end+3]...)
				i = i + 4 + end + 3
				continue
			}
			out = append(out, xmlBytes[i:]...)
			break
		}
		if bytes.HasPrefix(xmlBytes[i:], []byte("<![CDATA[")) {
			if end := bytes.Index(xmlBytes[i+9:], []byte("]]>")); end >= 0 {
				out = append(out, xmlBytes[i:i+9+end+3]...)
				i = i + 9 + end + 3
				continue
			}
			out = append(out, xmlBytes[i:]...)
			break
		}
		end := i + 1
		var quote byte
		for end < n {
			b := xmlBytes[end]
			if quote != 0 {
				if b == quote {
					quote = 0
				}
				end++
				continue
			}
			if b == '"' || b == '\'' {
				quote = b
				end++
				continue
			}
			if b == '>' {
				break
			}
			end++
		}
		if end >= n {
			out = append(out, xmlBytes[i:]...)
			break
		}
		tag := xmlBytes[i : end+1]
		if len(tag) >= 3 && tag[1] != '!' && tag[1] != '?' {
			nameStart := 1
			if tag[1] == '/' {
				nameStart = 2
			}
			nameEnd := nameStart
			for nameEnd < len(tag)-1 && tag[nameEnd] != ' ' && tag[nameEnd] != '\t' && tag[nameEnd] != '\r' && tag[nameEnd] != '\n' && tag[nameEnd] != '/' && tag[nameEnd] != '>' {
				nameEnd++
			}
			if nameEnd > nameStart && bytes.IndexByte(tag[nameStart:nameEnd], ':') < 0 {
				out = append(out, tag[:nameStart]...)
				out = append(out, tagPfx...)
				out = append(out, tag[nameStart:]...)
			} else {
				out = append(out, tag...)
			}
		} else {
			out = append(out, tag...)
		}
		i = end + 1
	}
	return out
}

// xlsxStreamReadNextRowFromSheetDataLimit 在<sheetData>内部流式读取下一条完整<row>XML切片直至遇到</sheetData>（maxBytes<=0表示不设限）
// 入参: br 缓冲读取器, maxBytes 允许单行缓冲的最大字节上限(<=0表示不设限)
// 返回: []byte 完整<row>XML切片, int 0基行号(未带r属性时返回-1), bool 是否到达</sheetData>, error 读取或超限错误
func xlsxStreamReadNextRowFromSheetDataLimit(br *bufio.Reader, maxBytes int64) ([]byte, int, bool, error) {
	for {
		if _, err := xlsxStreamReadBytesUntilLimit(br, '<', maxBytes); err != nil {
			return nil, -1, true, err
		}
		tag, err := xlsxStreamReadTagRestLimit(br, maxBytes)
		if err != nil {
			return nil, -1, true, err
		}
		name, isClose, isSelf := xlsxStreamInspectTagHeader(tag)
		if isClose && name == "sheetData" {
			return nil, -1, true, nil
		}
		if !isClose && name == "row" {
			rowIdx := -1
			sc := newXMLScanner(tag)
			if sc.next() {
				if rb := attrOrEmpty(sc, "r"); len(rb) > 0 {
					if rv, ok := parseIntBytes(rb); ok && rv > 0 {
						rowIdx = int(rv) - 1
					}
				}
			}
			if isSelf {
				return tag, rowIdx, false, nil
			}
			rowBuf := append([]byte(nil), tag...)
			for {
				var chunkLim int64
				if maxBytes > 0 {
					rem := maxBytes - int64(len(rowBuf))
					if rem <= 0 {
						return nil, -1, true, fmt.Errorf("%w: worksheet row exceeds %d bytes", ErrLimitExceeded, maxBytes)
					}
					chunkLim = rem + 1
				}
				textChunk, rerr := xlsxStreamReadBytesUntilLimit(br, '<', chunkLim)
				if rerr != nil {
					return nil, -1, true, rerr
				}
				rowBuf = append(rowBuf, textChunk[:len(textChunk)-1]...)
				var tagLim int64
				if maxBytes > 0 {
					rem := maxBytes - int64(len(rowBuf))
					if rem <= 0 {
						return nil, -1, true, fmt.Errorf("%w: worksheet row exceeds %d bytes", ErrLimitExceeded, maxBytes)
					}
					tagLim = rem
				}
				innerTag, rerr := xlsxStreamReadTagRestLimit(br, tagLim)
				if rerr != nil {
					return nil, -1, true, rerr
				}
				rowBuf = append(rowBuf, innerTag...)
				inName, inClose, _ := xlsxStreamInspectTagHeader(innerTag)
				if inClose && inName == "row" {
					return rowBuf, rowIdx, false, nil
				}
			}
		}
	}
}

// xlsxStreamPatchRowVars 扫描单条原模板<row>XML仅对命中{{key}}占位符的字符串单元格执行替换(其余单元格字节零拷贝透传)
// 入参: rowXML 原模板<row>XML字节切片, rowIdx 当前0基行号, vars 模板变量映射, tplSST 源模板SST纯文本表, cw 单元格序列化器, maxStyleID 最大样式索引指针
// 返回: []byte 替换后的<row>XML字节切片
func xlsxStreamPatchRowVars(rowXML []byte, rowIdx int, vars map[string]any, tplSST []string, cw *SheetStreamWriter, maxStyleID *int) []byte {
	if len(rowXML) == 0 || len(vars) == 0 {
		return rowXML
	}
	br := bufio.NewReaderSize(bytes.NewReader(rowXML), len(rowXML)+16)
	var out []byte
	changed := false
	curCol := -1
	for {
		chunk, err := br.ReadBytes('<')
		if err != nil {
			if changed && len(chunk) > 0 {
				out = append(out, chunk...)
			}
			break
		}
		prefix := chunk[:len(chunk)-1]
		tag, err := xlsxStreamReadTagRest(br)
		if err != nil {
			break
		}
		name, isClose, isSelf := xlsxStreamInspectTagHeader(tag)
		if !isClose && name == "c" {
			cellBytes := append([]byte(nil), tag...)
			if !isSelf {
				for {
					cChunk, cerr := br.ReadBytes('<')
					if cerr != nil {
						cellBytes = append(cellBytes, cChunk...)
						break
					}
					cellBytes = append(cellBytes, cChunk[:len(cChunk)-1]...)
					cTag, cerr := xlsxStreamReadTagRest(br)
					if cerr != nil {
						break
					}
					cellBytes = append(cellBytes, cTag...)
					cn, cClose, _ := xlsxStreamInspectTagHeader(cTag)
					if cClose && cn == "c" {
						break
					}
				}
			}
			col := curCol + 1
			styleID := 0
			cType := ""
			hasFormula := false
			cellText := ""
			sc := newXMLScanner(cellBytes)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("c") {
					if rb := attrOrEmpty(sc, "r"); len(rb) > 0 {
						if _, pc, ok := xlsxParseCellRefBytes(rb); ok {
							col = pc
						}
					}
					if sb := attrOrEmpty(sc, "s"); len(sb) > 0 {
						if sv, ok := parseIntBytes(sb); ok && sv > 0 {
							styleID = int(sv)
						}
					}
					cType = strings.TrimSpace(sc.attrValue("t"))
				} else if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("f") {
					hasFormula = true
				} else if sc.kind == xmlStart && sc.isLocal("v") {
					if cType == "s" {
						if si, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil && si >= 0 && si < len(tplSST) {
							cellText = tplSST[si]
						}
					} else if cType == "str" {
						cellText = decodeXString(sc.readElementText())
					}
				} else if sc.kind == xmlStart && sc.isLocal("is") && cType == "inlineStr" {
					var isb strings.Builder
					depth := 1
					for depth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart:
							if sc.isLocal("t") {
								isb.WriteString(decodeXString(sc.readElementText()))
							} else {
								depth++
							}
						case xmlEnd:
							depth--
						}
					}
					cellText = isb.String()
				}
			}
			curCol = col
			if !hasFormula && (cType == "s" || cType == "inlineStr" || cType == "str") && strings.Contains(cellText, "{{") {
				repStr, pureVal, isPure, hit := xlsxStreamReplaceTemplateString(cellText, vars)
				if hit {
					if !changed {
						changed = true
						pos := len(rowXML) - br.Buffered() - len(cellBytes)
						if pos < 0 {
							pos = 0
						}
						out = make([]byte, 0, len(rowXML)+64)
						out = append(out, rowXML[:pos]...)
					} else {
						out = append(out, prefix...)
					}
					var val any = repStr
					if isPure {
						val = pureVal
					}
					scell := SheetStreamCell{Value: val, StyleID: styleID}
					out = cw.appendStreamCellXML(out, rowIdx, col, &scell, maxStyleID)
					continue
				}
			}
			if changed {
				out = append(out, prefix...)
				out = append(out, cellBytes...)
			}
			continue
		}
		if changed {
			out = append(out, prefix...)
			out = append(out, tag...)
		}
	}
	if !changed {
		return rowXML
	}
	return out
}

// xlsxStreamPatchSheetsInXML 在模板workbook.xml的<sheets>节中执行删除、重命名与隐藏状态补丁（兼容带命名空间前缀的闭标签）
// 入参: wbXML 原始workbook.xml文本, deletedIDs 被删除工作表sheetId集合, renamed 需重命名工作表sheetId到新名称映射, states 需更新可见状态的工作表sheetId到state值映射
// 返回: string 更新后的workbook.xml文本
func xlsxStreamPatchSheetsInXML(wbXML string, deletedIDs map[int]bool, renamed map[int]string, states map[int]string) string {
	if len(deletedIDs) == 0 && len(renamed) == 0 && len(states) == 0 {
		return wbXML
	}
	os, oe, cs, ce, _, selfClose, ok := xlsxStreamFindDirectChildXMLElement(wbXML, "sheets")
	if !ok || selfClose {
		return wbXML
	}
	inner := wbXML[oe:cs]
	var sb strings.Builder
	sb.Grow(len(inner))
	pos := 0
	n := len(inner)
	for pos < n {
		lt := strings.IndexByte(inner[pos:], '<')
		if lt < 0 {
			sb.WriteString(inner[pos:])
			break
		}
		sb.WriteString(inner[pos : pos+lt])
		tagStart := pos + lt
		if strings.HasPrefix(inner[tagStart:], "<!--") {
			if end := strings.Index(inner[tagStart+4:], "-->"); end >= 0 {
				sb.WriteString(inner[tagStart : tagStart+4+end+3])
				pos = tagStart + 4 + end + 3
				continue
			}
			sb.WriteString(inner[tagStart:])
			break
		}
		if strings.HasPrefix(inner[tagStart:], "<![CDATA[") {
			if end := strings.Index(inner[tagStart+9:], "]]>"); end >= 0 {
				sb.WriteString(inner[tagStart : tagStart+9+end+3])
				pos = tagStart + 9 + end + 3
				continue
			}
			sb.WriteString(inner[tagStart:])
			break
		}
		gt := tagStart + 1
		var q byte
		for gt < n {
			c := inner[gt]
			if q != 0 {
				if c == q {
					q = 0
				}
				gt++
				continue
			}
			if c == '"' || c == '\'' {
				q = c
				gt++
				continue
			}
			if c == '>' {
				break
			}
			gt++
		}
		if gt >= n {
			sb.WriteString(inner[tagStart:])
			break
		}
		tagEnd := gt + 1
		tag := inner[tagStart:tagEnd]
		nameEnd := 1
		for nameEnd < len(tag) && tag[nameEnd] != ' ' && tag[nameEnd] != '\t' && tag[nameEnd] != '\r' && tag[nameEnd] != '\n' && tag[nameEnd] != '/' && tag[nameEnd] != '>' {
			nameEnd++
		}
		rawTagName := tag[1:nameEnd]
		tagName := rawTagName
		if colon := strings.IndexByte(tagName, ':'); colon >= 0 {
			tagName = tagName[colon+1:]
		}
		if tagName != "sheet" {
			sb.WriteString(tag)
			pos = tagEnd
			continue
		}
		fullEnd := tagEnd
		if !strings.HasSuffix(strings.TrimSpace(tag[:len(tag)-1]), "/") {
			closeTag := "</" + rawTagName + ">"
			if closeIdx := strings.Index(inner[tagEnd:], closeTag); closeIdx >= 0 {
				fullEnd = tagEnd + closeIdx + len(closeTag)
			} else if closeIdx := strings.Index(inner[tagEnd:], "</sheet>"); closeIdx >= 0 {
				fullEnd = tagEnd + closeIdx + len("</sheet>")
			}
		}
		sc := newXMLScanner([]byte(tag))
		sid := 0
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				if v, okID := parseIntBytes(attrOrEmpty(sc, "sheetId")); okID {
					sid = int(v)
				}
				break
			}
		}
		if deletedIDs[sid] {
			pos = fullEnd
			continue
		}
		patchedOpen := tag
		if newName, okRen := renamed[sid]; okRen && newName != "" {
			patchedOpen = xlsxStreamSetTagAttr(patchedOpen, "name", encodeXString(newName))
		}
		if stVal, okSt := states[sid]; okSt {
			if stVal == "" {
				patchedOpen = xlsxStreamRemoveTagAttr(patchedOpen, "state")
			} else {
				patchedOpen = xlsxStreamSetTagAttr(patchedOpen, "state", stVal)
			}
		}
		sb.WriteString(patchedOpen)
		sb.WriteString(inner[tagEnd:fullEnd])
		pos = fullEnd
	}
	return wbXML[:os] + wbXML[os:oe] + sb.String() + wbXML[cs:ce] + wbXML[ce:]
}

// xlsxStreamCollectPartTree 递归收集工作表或部件通过.rels引用的从属子部件（不跨越工作簿级共享部件）
// 入参: pkg 模板只读OPC包, startPart 起始部件规范路径, visited 收集结果集合
func xlsxStreamCollectPartTree(pkg *opcPackage, startPart string, visited map[string]bool) {
	if pkg == nil || startPart == "" {
		return
	}
	rels, err := pkg.relsFor(startPart)
	if err != nil || len(rels) == 0 {
		return
	}
	for _, rel := range rels {
		if strings.EqualFold(rel.TargetMode, "External") || rel.Target == "" {
			continue
		}
		if matchRelType(rel.Type, xlsxRelStyles) || matchRelType(rel.Type, xlsxRelSharedStrings) || matchRelType(rel.Type, relTypeTheme) || matchRelType(rel.Type, xlsxRelPersons) || matchRelType(rel.Type, xlsxRelMetadata) || matchRelType(rel.Type, xlsxRelPivotCacheDef) || matchRelType(rel.Type, xlsxRelSlicerCache) || matchRelType(rel.Type, xlsxRelTimelineCache) {
			continue
		}
		target := normalizeOPCPartName(pkg.resolveTarget(startPart, rel.Target))
		if target == "" || visited[target] {
			continue
		}
		visited[target] = true
		xlsxStreamCollectPartTree(pkg, target, visited)
	}
}

// xlsxStreamCollectOrphanParts 精确计算模板工作表被替换或删除后仅由这些表独占的孤儿部件（drawing/table/comments/vmlDrawing/chart等）
// 入参: pkg 模板只读OPC包, wbPath 工作簿路径, droppedSheets 被替换或删除的原工作表规范路径集合, keptSheets 仍保留的模板工作表规范路径集合
// 返回: map[string]bool 可安全跳过的独占孤儿部件规范路径集合
func xlsxStreamCollectOrphanParts(pkg *opcPackage, wbPath string, droppedSheets, keptSheets []string) map[string]bool {
	if pkg == nil || len(droppedSheets) == 0 {
		return nil
	}
	live := make(map[string]bool)
	for _, ks := range keptSheets {
		nk := normalizeOPCPartName(ks)
		if nk == "" {
			continue
		}
		live[nk] = true
		xlsxStreamCollectPartTree(pkg, nk, live)
	}
	if wbRels, err := pkg.relsFor(wbPath); err == nil {
		for _, rel := range wbRels {
			if strings.EqualFold(rel.TargetMode, "External") || rel.Target == "" {
				continue
			}
			if matchRelType(rel.Type, xlsxRelWorksheet) || matchRelType(rel.Type, xlsxRelChartsheet) {
				continue
			}
			target := normalizeOPCPartName(pkg.resolveTarget(wbPath, rel.Target))
			if target != "" && !live[target] {
				live[target] = true
				xlsxStreamCollectPartTree(pkg, target, live)
			}
		}
	}
	orphans := make(map[string]bool)
	for _, ds := range droppedSheets {
		nd := normalizeOPCPartName(ds)
		if nd == "" {
			continue
		}
		cand := make(map[string]bool)
		xlsxStreamCollectPartTree(pkg, nd, cand)
		for p := range cand {
			if !live[p] {
				orphans[p] = true
			}
		}
	}
	return orphans
}

// xlsxStreamMergeExtURI 在顶层<extLst>中合并或去重覆盖指定URI的<ext>节点（同URI合并容器子项不产生重复<ext>）
// 入参: xmlStr 原XML文本, extURI 扩展URI, extOpenXML 新建<ext>开标签含命名空间声明与容器开标签, containerLocal 容器本地标签名, itemsXML 新增子项XML字节, extCloseXML 闭标签(如</x14:slicerCaches></ext>)
// 返回: string 更新后的XML文本
func xlsxStreamMergeExtURI(xmlStr, extURI, extOpenXML, containerLocal string, itemsXML []byte, extCloseXML string) string {
	if len(itemsXML) == 0 {
		return xmlStr
	}
	fullExt := extOpenXML + string(itemsXML) + extCloseXML
	os, oe, cs, ce, fullName, selfClose, hasExtLst := xlsxStreamFindDirectChildXMLElement(xmlStr, "extLst")
	if !hasExtLst {
		return xlsxStreamMergeXMLSection(xmlStr, "extLst", []byte(fullExt), -1, nil, "workbook")
	}
	if selfClose {
		openTag := xmlStr[os:oe]
		openTag = openTag[:len(openTag)-2] + ">"
		return xmlStr[:os] + openTag + fullExt + "</" + fullName + ">" + xmlStr[ce:]
	}
	inner := xmlStr[oe:cs]
	pos := 0
	for pos < len(inner) {
		eos, eoe, ecs, ece, _, esc, ok := xlsxStreamFindXMLElement(inner[pos:], "ext")
		if !ok {
			break
		}
		absOS, absOE, absCS, absCE := pos+eos, pos+eoe, pos+ecs, pos+ece
		extOpen := inner[absOS:absOE]
		sc := newXMLScanner([]byte(extOpen))
		matchedURI := false
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				if strings.EqualFold(strings.TrimSpace(sc.attrValue("uri")), extURI) {
					matchedURI = true
				}
				break
			}
		}
		if matchedURI {
			if !esc && containerLocal != "" {
				extBody := inner[absOE:absCS]
				if cos, coe, ccs, cce, cFull, cSC, hasC := xlsxStreamFindXMLElement(extBody, containerLocal); hasC {
					var mergedBody string
					if cSC {
						cOpen := extBody[cos:coe]
						cOpen = cOpen[:len(cOpen)-2] + ">"
						mergedBody = extBody[:cos] + cOpen + string(itemsXML) + "</" + cFull + ">" + extBody[cce:]
					} else {
						mergedBody = extBody[:ccs] + string(itemsXML) + extBody[ccs:]
					}
					newInner := inner[:absOE] + mergedBody + inner[absCS:]
					return xmlStr[:oe] + newInner + xmlStr[cs:]
				}
			}
			newInner := inner[:absOS] + fullExt + inner[absCE:]
			return xmlStr[:oe] + newInner + xmlStr[cs:]
		}
		pos = absCE
	}
	return xmlStr[:cs] + fullExt + xmlStr[cs:]
}

// xlsxStreamPatchDefinedNamesXML 在模板workbook.xml的<definedNames>中更新删除表后的localSheetId、重命名工作表引用并剔除待覆盖的打印定义名称
// 入参: wbXML 原workbook.xml文本, origIdxMap 原0基表索引到新0基表索引映射(删除表不在映射中), hasDeletes 是否发生过删表, replacePrintArea 需要覆盖Print_Area的最终0基表索引集合, replacePrintTitles 需要覆盖Print_Titles的最终0基表索引集合, renamePairs 重命名表名对切片
// 返回: string 更新后的workbook.xml文本
func xlsxStreamPatchDefinedNamesXML(wbXML string, origIdxMap map[int]int, hasDeletes bool, replacePrintArea, replacePrintTitles map[int]bool, renamePairs [][2]string) string {
	if !hasDeletes && len(replacePrintArea) == 0 && len(replacePrintTitles) == 0 && len(renamePairs) == 0 {
		return wbXML
	}
	os, oe, cs, ce, _, selfClose, ok := xlsxStreamFindDirectChildXMLElement(wbXML, "definedNames")
	if !ok || selfClose {
		return wbXML
	}
	inner := wbXML[oe:cs]
	var sb strings.Builder
	sb.Grow(len(inner))
	keptCount := 0
	pos := 0
	for pos < len(inner) {
		dos, doe, dcs, dce, _, dSelf, found := xlsxStreamFindXMLElement(inner[pos:], "definedName")
		if !found {
			sb.WriteString(inner[pos:])
			break
		}
		sb.WriteString(inner[pos : pos+dos])
		absOS, absOE, absCS, absCE := pos+dos, pos+doe, pos+dcs, pos+dce
		openTag := inner[absOS:absOE]
		sc := newXMLScanner([]byte(openTag))
		dnName := ""
		localID := -1
		hasLocal := false
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				dnName = decodeXString(sc.attrValue("name"))
				if v, okID := parseIntBytes(attrOrEmpty(sc, "localSheetId")); okID {
					localID = int(v)
					hasLocal = true
				}
				break
			}
		}
		drop := false
		if hasLocal {
			if hasDeletes {
				if mapped, exists := origIdxMap[localID]; exists {
					if mapped != localID {
						openTag = xlsxStreamSetTagAttr(openTag, "localSheetId", strconv.Itoa(mapped))
					}
					localID = mapped
				} else {
					drop = true
				}
			}
			if !drop {
				if strings.EqualFold(dnName, "_xlnm.Print_Area") && replacePrintArea[localID] {
					drop = true
				} else if strings.EqualFold(dnName, "_xlnm.Print_Titles") && replacePrintTitles[localID] {
					drop = true
				}
			}
		}
		if !drop {
			sb.WriteString(openTag)
			if !dSelf && len(renamePairs) > 0 && absCS >= absOE {
				expr := decodeXString(inner[absOE:absCS])
				updated := expr
				for _, pair := range renamePairs {
					updated = xlsxRenameSheetInFormula(updated, pair[0], pair[1])
				}
				if updated != expr {
					var esc []byte
					esc = xlsxAppendXStringXML(esc, updated)
					sb.Write(esc)
					sb.WriteString(inner[absCS:absCE])
				} else {
					sb.WriteString(inner[absOE:absCE])
				}
			} else {
				sb.WriteString(inner[absOE:absCE])
			}
			keptCount++
		}
		pos = absCE
	}
	if keptCount == 0 {
		return wbXML[:os] + wbXML[ce:]
	}
	return wbXML[:oe] + sb.String() + wbXML[cs:]
}

// xlsxStreamPatchTemplateWorkbookXML 将新增、删除与重命名工作表、保护配置、定义名称、打印区域与重复行列、视图、计算属性、透视缓存与切片器日程表缓存增量合并到模板原workbook.xml
// 入参: origWBXML 模板原workbook.xml, added 新增流式工作表记录切片, w 流式工作簿写出器, addedPCs 新增透视缓存引用切片, addedSlicerRIDs 新增切片器缓存rId切片, addedTimelineRIDs 新增日程表缓存rId切片
// 返回: []byte 更新后的workbook.xml字节切片, error 保护口令哈希派生错误
func xlsxStreamPatchTemplateWorkbookXML(origWBXML []byte, added []xlsxStreamSheetRecord, w *WorkbookStreamWriter, addedPCs []xlsxPivotCacheWriteRef, addedSlicerRIDs, addedTimelineRIDs []string) ([]byte, error) {
	out := string(origWBXML)
	wbPfx := xlsxStreamRootPrefix(out)
	if w != nil {
		out = xlsxStreamPatchSheetsInXML(out, w.tplDeletedSheetIDs, w.tplRenamedSheets, w.tplSheetStates)
	}
	replaceOrInsert := func(localTag, newXML string, insertBefore []string) {
		if wbPfx != "" {
			newXML = string(xlsxStreamPrefixXMLTags([]byte(newXML), wbPfx))
		}
		if os, _, _, ce, _, _, ok := xlsxStreamFindDirectChildXMLElement(out, localTag); ok {
			out = out[:os] + newXML + out[ce:]
			return
		}
		out = xlsxStreamInsertBeforeTags(out, newXML, insertBefore, "workbook")
	}
	if len(added) > 0 {
		var ins []byte
		for _, sr := range added {
			if w != nil && w.tplDeletedSheetIDs[sr.origSheetID] {
				continue
			}
			ins = append(ins, `<sheet name="`...)
			ins = xlsxAppendXStringXML(ins, sr.name)
			ins = append(ins, `" sheetId="`...)
			ins = strconv.AppendInt(ins, int64(sr.origSheetID), 10)
			if sr.veryHidden {
				ins = append(ins, `" state="veryHidden`...)
			} else if sr.hidden {
				ins = append(ins, `" state="hidden`...)
			}
			ins = append(ins, `" r:id="`...)
			ins = append(ins, sr.origRID...)
			ins = append(ins, `"/>`...)
		}
		if len(ins) > 0 {
			out = xlsxStreamMergeXMLSection(out, "sheets", ins, -1, []string{"externalReferences", "definedNames", "calcPr", "extLst"}, "workbook")
		}
	}
	if len(addedPCs) > 0 {
		var pcBuf []byte
		for _, pc := range addedPCs {
			pcBuf = append(pcBuf, `<pivotCache cacheId="`...)
			pcBuf = strconv.AppendInt(pcBuf, int64(pc.cacheID), 10)
			pcBuf = append(pcBuf, `" r:id="`...)
			pcBuf = append(pcBuf, pc.rid...)
			pcBuf = append(pcBuf, `"/>`...)
		}
		out = xlsxStreamMergeXMLSection(out, "pivotCaches", pcBuf, -1, []string{"smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"}, "workbook")
	}
	if len(addedSlicerRIDs) > 0 {
		var scItems []byte
		for _, rid := range addedSlicerRIDs {
			scItems = append(scItems, `<x14:slicerCache r:id="`...)
			scItems = append(scItems, rid...)
			scItems = append(scItems, `"/>`...)
		}
		out = xlsxStreamMergeExtURI(out, xlsxExtURISlicerCacheList, `<ext uri="`+xlsxExtURISlicerCacheList+`" xmlns:x14="`+xlsxNSX14+`"><x14:slicerCaches>`, "slicerCaches", scItems, `</x14:slicerCaches></ext>`)
	}
	if len(addedTimelineRIDs) > 0 {
		var tlItems []byte
		for _, rid := range addedTimelineRIDs {
			tlItems = append(tlItems, `<x15:timelineCacheRef r:id="`...)
			tlItems = append(tlItems, rid...)
			tlItems = append(tlItems, `"/>`...)
		}
		out = xlsxStreamMergeExtURI(out, xlsxExtURITimelineCaches, `<ext uri="`+xlsxExtURITimelineCaches+`" xmlns:x15="`+xlsxNSX15+`"><x15:timelineCacheRefs>`, "timelineCacheRefs", tlItems, `</x15:timelineCacheRefs></ext>`)
	}
	if w == nil {
		return []byte(out), nil
	}
	if w.fileSharing != nil {
		ph, err := xlsxResolveProtectionHash(w.fileSharing.Password, w.fileSharing.Hash)
		if err != nil {
			return nil, err
		}
		var buf []byte
		buf = append(buf, `<fileSharing`...)
		if w.fileSharing.ReadOnlyRecommended {
			buf = append(buf, ` readOnlyRecommended="1"`...)
		}
		if w.fileSharing.UserName != "" {
			buf = append(buf, ` userName="`...)
			buf = xlsxAppendXStringXML(buf, w.fileSharing.UserName)
			buf = append(buf, '"')
		}
		buf = xlsxAppendProtectionHashAttrs(buf, ph, "algorithmName", "hashValue", "saltValue", "spinCount", "reservationPassword")
		buf = append(buf, `/>`...)
		replaceOrInsert("fileSharing", string(buf), []string{"workbookPr", "workbookProtection", "bookViews", "sheets"})
	}
	if w.codeName != "" {
		if os, oe, _, _, _, _, ok := xlsxStreamFindDirectChildXMLElement(out, "workbookPr"); ok {
			openTag := xlsxStreamSetTagAttr(out[os:oe], "codeName", w.codeName)
			out = out[:os] + openTag + out[oe:]
		} else {
			var buf []byte
			buf = append(buf, `<workbookPr`...)
			if w.date1904 {
				buf = append(buf, ` date1904="1"`...)
			}
			buf = append(buf, ` codeName="`...)
			buf = appendXMLEscaped(buf, w.codeName)
			buf = append(buf, `"/>`...)
			replaceOrInsert("workbookPr", string(buf), []string{"workbookProtection", "bookViews", "sheets"})
		}
	}
	if w.protection != nil {
		ph, err := xlsxResolveProtectionHash(w.protection.Password, w.protection.Hash)
		if err != nil {
			return nil, err
		}
		var buf []byte
		buf = append(buf, `<workbookProtection`...)
		buf = xlsxAppendProtectionHashAttrs(buf, ph, "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount", "workbookPassword")
		if w.protection.LockStructure {
			buf = append(buf, ` lockStructure="1"`...)
		}
		if w.protection.LockWindows {
			buf = append(buf, ` lockWindows="1"`...)
		}
		buf = append(buf, `/>`...)
		replaceOrInsert("workbookProtection", string(buf), []string{"bookViews", "sheets"})
	}
	if w.view != nil {
		activeSheet := w.activeSheet
		if activeSheet < 0 || activeSheet >= len(w.sheets) {
			activeSheet = 0
		}
		v := w.view
		var buf []byte
		buf = append(buf, `<bookViews><workbookView`...)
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
		if activeSheet > 0 {
			buf = append(buf, ` activeTab="`...)
			buf = strconv.AppendInt(buf, int64(activeSheet), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></bookViews>`...)
		replaceOrInsert("bookViews", string(buf), []string{"sheets"})
	} else if w.hasActiveSheet || len(w.tplDeletedSheetIDs) > 0 {
		activeSheet := w.activeSheet
		if activeSheet < 0 || activeSheet >= len(w.sheets) {
			activeSheet = 0
		}
		if bos, boe, bcs, bce, bFull, bsc, hasBV := xlsxStreamFindDirectChildXMLElement(out, "bookViews"); hasBV && !bsc {
			bvInner := out[boe:bcs]
			if vos, voe, _, _, _, _, hasWV := xlsxStreamFindXMLElement(bvInner, "workbookView"); hasWV {
				openTag := xlsxStreamSetTagAttr(bvInner[vos:voe], "activeTab", strconv.Itoa(activeSheet))
				out = out[:boe+vos] + openTag + out[boe+voe:]
			} else {
				bPfx := ""
				if colon := strings.IndexByte(bFull, ':'); colon > 0 {
					bPfx = bFull[:colon+1]
				}
				out = out[:bos] + "<" + bPfx + "bookViews><" + bPfx + `workbookView activeTab="` + strconv.Itoa(activeSheet) + `"/></` + bPfx + "bookViews>" + out[bce:]
			}
		} else {
			replaceOrInsert("bookViews", `<bookViews><workbookView activeTab="`+strconv.Itoa(activeSheet)+`"/></bookViews>`, []string{"sheets"})
		}
	}
	finalPosBySheetID := make(map[int]int, len(w.sheets))
	for si, sr := range w.sheets {
		finalPosBySheetID[sr.origSheetID] = si
	}
	origIdxMap := make(map[int]int, len(w.tplOrigSheetIDs))
	for origIdx, sid := range w.tplOrigSheetIDs {
		if newIdx, ok := finalPosBySheetID[sid]; ok {
			origIdxMap[origIdx] = newIdx
		}
	}
	var printNames []DefinedName
	replacePrintArea := make(map[int]bool)
	replacePrintTitles := make(map[int]bool)
	for si, sr := range w.sheets {
		if !sr.replaced {
			continue
		}
		quoted := xlsxQuoteSheetName(sr.name)
		if len(sr.pageSetup.PrintAreas) > 0 {
			var parts []string
			for _, pa := range sr.pageSetup.PrintAreas {
				sr0, sc0 := max(0, pa.StartRow), max(0, pa.StartCol)
				er0, ec0 := max(sr0, pa.EndRow), max(sc0, pa.EndCol)
				parts = append(parts, fmt.Sprintf("%s!$%s$%d:$%s$%d", quoted, xlsxColIndexToName(sc0), sr0+1, xlsxColIndexToName(ec0), er0+1))
			}
			printNames = append(printNames, DefinedName{
				Name:            "_xlnm.Print_Area",
				Formula:         strings.Join(parts, ","),
				LocalSheetID:    si,
				HasLocalSheetID: true,
			})
			replacePrintArea[si] = true
		}
		var titleParts []string
		if rc0, rc1, ok := xlsxParseRepeatCols(sr.pageSetup.RepeatCols); ok {
			titleParts = append(titleParts, fmt.Sprintf("%s!$%s:$%s", quoted, xlsxColIndexToName(rc0), xlsxColIndexToName(rc1)))
		}
		if rr0, rr1, ok := xlsxParseRepeatRows(sr.pageSetup.RepeatRows); ok {
			titleParts = append(titleParts, fmt.Sprintf("%s!$%d:$%d", quoted, rr0+1, rr1+1))
		}
		if len(titleParts) > 0 {
			printNames = append(printNames, DefinedName{
				Name:            "_xlnm.Print_Titles",
				Formula:         strings.Join(titleParts, ","),
				LocalSheetID:    si,
				HasLocalSheetID: true,
			})
			replacePrintTitles[si] = true
		}
	}
	out = xlsxStreamPatchDefinedNamesXML(out, origIdxMap, len(w.tplDeletedSheetIDs) > 0, replacePrintArea, replacePrintTitles, w.tplRenamePairs)
	if len(w.definedNames) > 0 || len(printNames) > 0 {
		var dnBuf []byte
		appendDN := func(dn DefinedName) {
			if dn.Name == "" || dn.Formula == "" {
				return
			}
			dnBuf = append(dnBuf, `<definedName name="`...)
			dnBuf = xlsxAppendXStringXML(dnBuf, dn.Name)
			dnBuf = append(dnBuf, '"')
			if dn.HasLocalSheetID && dn.LocalSheetID >= 0 && dn.LocalSheetID < len(w.sheets) {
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
		for _, dn := range w.definedNames {
			appendDN(dn)
		}
		for _, dn := range printNames {
			appendDN(dn)
		}
		out = xlsxStreamMergeXMLSection(out, "definedNames", dnBuf, -1, []string{"calcPr", "pivotCaches", "extLst"}, "workbook")
	}
	if w.calcProps != nil {
		cp := *w.calcProps
		if w.tplDataModified && !strings.EqualFold(strings.TrimSpace(cp.CalcMode), "manual") {
			cp.FullCalcOnLoad = true
		}
		var buf []byte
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
		if isFiniteFloat(cp.IterateDelta) && cp.IterateDelta > 0 {
			buf = append(buf, ` iterateDelta="`...)
			buf = append(buf, strconv.FormatFloat(cp.IterateDelta, 'g', 10, 64)...)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
		replaceOrInsert("calcPr", string(buf), []string{"pivotCaches", "extLst"})
	} else if w.tplDataModified {
		os, oe, _, _, _, _, okCalc := xlsxStreamFindDirectChildXMLElement(out, "calcPr")
		if okCalc && oe > os {
			patchedTag := xlsxStreamSetTagAttr(out[os:oe], "fullCalcOnLoad", "1")
			out = out[:os] + patchedTag + out[oe:]
		} else {
			replaceOrInsert("calcPr", `<calcPr calcId="191029" fullCalcOnLoad="1"/>`, []string{"pivotCaches", "extLst"})
		}
	}
	return []byte(out), nil
}

// xlsxStreamMergeTemplateCellImagesXML 将新增WPS单元格内嵌图片条目增量追加至模板原cellimages.xml
// 入参: origXML 模板原cellimages.xml, items 新增WPS内嵌图片条目切片, startObjID 起始cNvPr编号, startRID 起始rId编号
// 返回: []byte 合并后的cellimages.xml字节切片, []string 新增条目的rId切片
func xlsxStreamMergeTemplateCellImagesXML(origXML []byte, items []xlsxWPSCellImageWriteItem, startObjID, startRID int) ([]byte, []string) {
	if len(origXML) == 0 {
		rids := make([]string, len(items))
		for i := range items {
			rids[i] = "rId" + strconv.Itoa(i+1)
		}
		return xlsxBuildWPSCellImagesXML(items), rids
	}
	if startObjID < 2 {
		startObjID = 2
	}
	if startRID < 1 {
		startRID = 1
	}
	var addBuf []byte
	rids := make([]string, len(items))
	for i, it := range items {
		rid := "rId" + strconv.Itoa(startRID+i)
		rids[i] = rid
		addBuf = append(addBuf, `<etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="`...)
		addBuf = strconv.AppendInt(addBuf, int64(startObjID+i), 10)
		addBuf = append(addBuf, `" name="`...)
		addBuf = appendXMLEscaped(addBuf, it.id)
		if it.alt != "" {
			addBuf = append(addBuf, `" descr="`...)
			addBuf = appendXMLEscaped(addBuf, it.alt)
		}
		addBuf = append(addBuf, `"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="`...)
		addBuf = append(addBuf, rid...)
		addBuf = append(addBuf, `"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></etc:cellImage>`...)
	}
	out := xlsxStreamMergeXMLSection(string(origXML), "cellImages", addBuf, -1, nil, "cellImages")
	return []byte(out), rids
}

// xlsxStreamMergeTemplateMetadataXML 将新增动态数组、Python单元格或内嵌图片元数据增量并入模板原metadata.xml以保护原表vm/cm索引
// 入参: origXML 模板原metadata.xml, needDA 新增流式表是否使用动态数组, origDACM 模板原动态数组cm索引(0表示原无), needPython 是否需要XLPYTHON元数据, origPyCM 模板原Python cm索引(0表示原无), origCMCount 模板原cellMetadata数量, origVMCount 模板原valueMetadata数量, origRichValCount 模板原richValue数量, addedRichCount 新增内嵌图片数量
// 返回: []byte 合并后的metadata.xml字节切片
func xlsxStreamMergeTemplateMetadataXML(origXML []byte, needDA bool, origDACM int, needPython bool, origPyCM int, origCMCount, origVMCount, origRichValCount, addedRichCount int) []byte {
	if len(origXML) == 0 {
		var daProps []xlsxDynamicArrayProp
		if needDA {
			daProps = []xlsxDynamicArrayProp{{fDynamic: true, fCollapsed: false}}
		}
		return xlsxBuildMetadataXMLFull(daProps, needPython, addedRichCount)
	}
	out := string(origXML)
	metaPfx := xlsxStreamRootPrefix(out)
	sc := newXMLScanner(origXML)
	var mTypes []string
	inTypes := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "metadataTypes" && sc.kind == xmlStart {
				inTypes = true
			} else if loc == "metadataType" && inTypes {
				mTypes = append(mTypes, strings.ToUpper(strings.TrimSpace(sc.attrValue("name"))))
			}
		case xmlEnd:
			if sc.isLocal("metadataTypes") {
				inTypes = false
			}
		}
	}
	daTypeIdx, pyTypeIdx, rvTypeIdx := 0, 0, 0
	for i, name := range mTypes {
		if name == "XLDAPR" {
			daTypeIdx = i + 1
		} else if name == "XLPYTHON" {
			pyTypeIdx = i + 1
		} else if name == "XLRICHVALUE" {
			rvTypeIdx = i + 1
		}
	}
	var addTypes []byte
	typeCount := len(mTypes)
	if needDA && origDACM == 0 && daTypeIdx == 0 {
		typeCount++
		daTypeIdx = typeCount
		addTypes = append(addTypes, `<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`...)
	}
	if needPython && origPyCM == 0 && pyTypeIdx == 0 {
		typeCount++
		pyTypeIdx = typeCount
		addTypes = append(addTypes, `<metadataType name="XLPYTHON" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`...)
	}
	if addedRichCount > 0 && rvTypeIdx == 0 {
		typeCount++
		rvTypeIdx = typeCount
		addTypes = append(addTypes, `<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`...)
	}
	if len(addTypes) > 0 {
		out = xlsxStreamMergeXMLSection(out, "metadataTypes", addTypes, typeCount, []string{"futureMetadata", "cellMetadata", "valueMetadata"}, "metadata")
	}
	mergeFutureMetadata := func(targetName string, items []byte, addCount int) int {
		searchPos := 0
		for searchPos < len(out) {
			os, oe, cs, ce, fullName, selfClose, ok := xlsxStreamFindXMLElement(out[searchPos:], "futureMetadata")
			if !ok {
				break
			}
			absOS, absOE, absCS, absCE := searchPos+os, searchPos+oe, searchPos+cs, searchPos+ce
			openTag := out[absOS:absOE]
			fsc := newXMLScanner([]byte(openTag))
			fmName := ""
			for fsc.next() {
				if (fsc.kind == xmlStart || fsc.kind == xmlSelfClose) && fsc.isLocal("futureMetadata") {
					fmName = strings.TrimSpace(fsc.attrValue("name"))
					break
				}
			}
			if strings.EqualFold(fmName, targetName) {
				existingCount := 0
				if !selfClose && absCS > absOE {
					bsc := newXMLScanner([]byte(out[absOE:absCS]))
					depth := 0
					for bsc.next() {
						switch bsc.kind {
						case xmlStart, xmlSelfClose:
							if depth == 0 && bsc.isLocal("bk") {
								existingCount++
							}
							if bsc.kind == xmlStart {
								depth++
							}
						case xmlEnd:
							if depth > 0 {
								depth--
							}
						}
					}
				}
				blockPfx := metaPfx
				if colon := strings.IndexByte(fullName, ':'); colon > 0 {
					blockPfx = fullName[:colon+1]
				} else {
					blockPfx = ""
				}
				prefixedItems := items
				if blockPfx != "" {
					prefixedItems = xlsxStreamPrefixXMLTags(items, blockPfx)
				}
				if selfClose {
					newOpen := xlsxStreamSetTagAttr(openTag[:len(openTag)-2]+">", "count", strconv.Itoa(existingCount+addCount))
					out = out[:absOS] + newOpen + string(prefixedItems) + "</" + fullName + ">" + out[absCE:]
				} else {
					newOpen := xlsxStreamSetTagAttr(openTag, "count", strconv.Itoa(existingCount+addCount))
					out = out[:absOS] + newOpen + out[absOE:absCS] + string(prefixedItems) + out[absCS:]
				}
				return existingCount
			}
			searchPos = absCE
		}
		prefixedItems := items
		if metaPfx != "" {
			prefixedItems = xlsxStreamPrefixXMLTags(items, metaPfx)
		}
		fmBlock := "<" + metaPfx + `futureMetadata name="` + targetName + `" count="` + strconv.Itoa(addCount) + `">` + string(prefixedItems) + "</" + metaPfx + "futureMetadata>"
		out = xlsxStreamInsertBeforeTags(out, fmBlock, []string{"cellMetadata", "valueMetadata"}, "metadata")
		return 0
	}
	cmTotal := origCMCount
	if needDA && origDACM == 0 {
		if os, oe, _, _, _, _, ok := xlsxStreamFindXMLElement(out, "metadata"); ok {
			if !strings.Contains(out[os:oe], "xmlns:xda=") {
				openTag := xlsxStreamSetTagAttr(out[os:oe], "xmlns:xda", xlsxNSXDA)
				out = out[:os] + openTag + out[oe:]
			}
		}
		daBK := []byte(`<bk><extLst><ext uri="` + xlsxExtURIDynamicArray + `"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>`)
		daVIdx := mergeFutureMetadata("XLDAPR", daBK, 1)
		cmTotal++
		cmEntry := []byte(`<bk><rc t="` + strconv.Itoa(daTypeIdx) + `" v="` + strconv.Itoa(daVIdx) + `"/></bk>`)
		out = xlsxStreamMergeXMLSection(out, "cellMetadata", cmEntry, cmTotal, []string{"valueMetadata"}, "metadata")
	}
	if needPython && origPyCM == 0 {
		pyBK := []byte(`<bk/>`)
		pyVIdx := mergeFutureMetadata("XLPYTHON", pyBK, 1)
		cmTotal++
		cmEntry := []byte(`<bk><rc t="` + strconv.Itoa(pyTypeIdx) + `" v="` + strconv.Itoa(pyVIdx) + `"/></bk>`)
		out = xlsxStreamMergeXMLSection(out, "cellMetadata", cmEntry, cmTotal, []string{"valueMetadata"}, "metadata")
	}
	if addedRichCount > 0 {
		var fmItems []byte
		for i := 0; i < addedRichCount; i++ {
			fmItems = append(fmItems, `<bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><xlrd:rvb xmlns:xlrd="`+xlsxNSRichData+`" i="`...)
			fmItems = strconv.AppendInt(fmItems, int64(origRichValCount+i), 10)
			fmItems = append(fmItems, `"/></ext></extLst></bk>`...)
		}
		rvVBase := mergeFutureMetadata("XLRICHVALUE", fmItems, addedRichCount)
		var vmItems []byte
		for i := 0; i < addedRichCount; i++ {
			vmItems = append(vmItems, `<bk><rc t="`...)
			vmItems = strconv.AppendInt(vmItems, int64(rvTypeIdx), 10)
			vmItems = append(vmItems, `" v="`...)
			vmItems = strconv.AppendInt(vmItems, int64(rvVBase+i), 10)
			vmItems = append(vmItems, `"/></bk>`...)
		}
		out = xlsxStreamMergeXMLSection(out, "valueMetadata", vmItems, origVMCount+addedRichCount, nil, "metadata")
	}
	return []byte(out)
}

// xlsxStreamMergeTemplateRichDataParts 将新增单元格内嵌图片增量追加至模板原richData三部件（保持结构字段数、键顺序与偏移一致）
// 入参: origStructXML 原结构XML, origRVXML 原富值XML, origRelXML 原关系XML, origStructCnt 原结构数, origImgStruct 原_localImage结构下标(<0表示无), origImgKeys 原_localImage结构键列表, origRVCnt 原富值数, origRelCnt 原关系数, startRID 新关系起始rId编号, items 新增图片切片
// 返回: []byte 结构XML, []byte 富值XML, []byte 关系XML, []string 新增关系rId切片
func xlsxStreamMergeTemplateRichDataParts(origStructXML, origRVXML, origRelXML []byte, origStructCnt, origImgStruct int, origImgKeys []string, origRVCnt, origRelCnt, startRID int, items []xlsxRichImageWriteItem) ([]byte, []byte, []byte, []string) {
	if len(origStructXML) == 0 && len(origRVXML) == 0 && len(origRelXML) == 0 {
		sXML, rvXML, relXML := xlsxBuildRichDataParts(items)
		rids := make([]string, len(items))
		for i := range items {
			rids[i] = "rId" + strconv.Itoa(i+1)
		}
		return sXML, rvXML, relXML, rids
	}
	useOrigKeys := false
	if origImgStruct >= 0 && len(origImgKeys) > 0 {
		for _, k := range origImgKeys {
			if strings.EqualFold(k, "_rvRel:LocalImageIdentifier") {
				useOrigKeys = true
				break
			}
		}
	}
	structIdx := origImgStruct
	finalStruct := origStructXML
	keys := origImgKeys
	if len(origStructXML) == 0 {
		structIdx = 0
		keys = []string{"_rvRel:LocalImageIdentifier", "CalcOrigin", "AltText"}
		finalStruct = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><rvStructures xmlns="` + xlsxNSRichData + `" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="AltText" t="s"/></s></rvStructures>`)
	} else if !useOrigKeys {
		structIdx = origStructCnt
		keys = []string{"_rvRel:LocalImageIdentifier", "CalcOrigin", "AltText"}
		newS := []byte(`<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="AltText" t="s"/></s>`)
		finalStruct = []byte(xlsxStreamMergeXMLSection(string(origStructXML), "rvStructures", newS, origStructCnt+1, nil, "rvStructures"))
	}
	relBase := origRelCnt
	if len(origRelXML) == 0 {
		relBase = 0
		startRID = 1
	} else if startRID < 1 {
		startRID = 1
	}
	var addRV, addRel []byte
	rids := make([]string, len(items))
	for i, it := range items {
		rid := "rId" + strconv.Itoa(startRID+i)
		rids[i] = rid
		addRV = append(addRV, `<rv s="`...)
		addRV = strconv.AppendInt(addRV, int64(structIdx), 10)
		addRV = append(addRV, `">`...)
		for _, k := range keys {
			addRV = append(addRV, `<v>`...)
			switch {
			case strings.EqualFold(k, "_rvRel:LocalImageIdentifier"):
				addRV = strconv.AppendInt(addRV, int64(relBase+i), 10)
			case strings.EqualFold(k, "CalcOrigin"):
				addRV = append(addRV, '5')
			case strings.EqualFold(k, "AltText"):
				addRV = xlsxAppendXStringXML(addRV, it.alt)
			}
			addRV = append(addRV, `</v>`...)
		}
		addRV = append(addRV, `</rv>`...)
		addRel = append(addRel, `<rel r:id="`...)
		addRel = append(addRel, rid...)
		addRel = append(addRel, `"/>`...)
	}
	var finalRV []byte
	if len(origRVXML) > 0 {
		finalRV = []byte(xlsxStreamMergeXMLSection(string(origRVXML), "rvData", addRV, origRVCnt+len(items), nil, "rvData"))
	} else {
		var b []byte
		b = append(b, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><rvData xmlns="`+xlsxNSRichData+`" count="`...)
		b = strconv.AppendInt(b, int64(len(items)), 10)
		b = append(b, `">`...)
		b = append(b, addRV...)
		b = append(b, `</rvData>`...)
		finalRV = b
	}
	var finalRel []byte
	if len(origRelXML) > 0 {
		finalRel = []byte(xlsxStreamMergeXMLSection(string(origRelXML), "richValueRels", addRel, -1, nil, "richValueRels"))
	} else {
		var b []byte
		b = append(b, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><richValueRels xmlns="`+xlsxNSRichData2+`" xmlns:r="`+xlsxNSRels+`">`...)
		b = append(b, addRel...)
		b = append(b, `</richValueRels>`...)
		finalRel = b
	}
	return finalStruct, finalRV, finalRel, rids
}

// xlsxFastFindTagEnd 在XML字节切片中按单双引号状态机查找开始标签的闭合'>'位置（忽略属性值内的'>'）
// 入参: b XML字节切片, start 开始搜索的字节偏移
// 返回: int 引号外闭合'>'的绝对下标，未找到返回-1
func xlsxFastFindTagEnd(b []byte, start int) int {
	inQ := byte(0)
	for i := start; i < len(b); i++ {
		c := b[i]
		if inQ != 0 {
			if c == inQ {
				inQ = 0
			}
			continue
		}
		if c == '"' || c == '\'' {
			inQ = c
			continue
		}
		if c == '>' {
			return i
		}
	}
	return -1
}

// xlsxStreamParseHyperlinksFromReaderWithPkg 使用标准流式XML扫描器无损提取工作表<hyperlinks>映射与大范围超链接切片（完整支持命名空间前缀、自闭合sheetData、CDATA/注释与任意大尾部）
// 入参: r 工作表XML输入流, rels 工作表关系映射表, pkg 源只读OPC包(可为nil)
// 返回: map[xlsxMergeKey]xlsxStreamHyperlink 单格与小范围超链接映射, []xlsxSheetHyperlink 大范围超链接切片, error XML扫描错误
func xlsxStreamParseHyperlinksFromReaderWithPkg(r io.Reader, rels map[string]opcRel, pkg *opcPackage) (map[xlsxMergeKey]xlsxStreamHyperlink, []xlsxSheetHyperlink, error) {
	if r == nil {
		return nil, nil, nil
	}
	sc := newXMLStreamScanner(r)
	sc.applyOPCPackageLimits(pkg)
	var out map[xlsxMergeKey]xlsxStreamHyperlink
	var ranges []xlsxSheetHyperlink
	inHyperlinks := false
	hlDepth := 0
	for sc.next() {
		ev := sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			if !inHyperlinks {
				if ev == xmlStart && sc.isLocal("sheetData") {
					if err := sc.skipElement(); err != nil {
						return nil, nil, err
					}
					continue
				}
				if sc.isLocal("hyperlinks") {
					if ev == xmlStart {
						inHyperlinks = true
						hlDepth = 1
					}
					continue
				}
				continue
			}
			if hlDepth == 1 && sc.isLocal("hyperlink") {
				ref := sc.attrValue("ref")
				rid := sc.attrValue("id")
				loc := decodeXString(sc.attrValue("location"))
				tip := decodeXString(sc.attrValue("tooltip"))
				uri := ""
				if rid != "" && rels != nil {
					if rel, ok := rels[rid]; ok {
						uri = rel.Target
					}
				}
				if uri != "" && loc != "" {
					if !strings.Contains(uri, "#") {
						uri = uri + "#" + loc
					}
					loc = ""
				}
				if rng, ok := xlsxParseRangeRef(ref); ok {
					rows := int64(rng.EndRow-rng.StartRow) + 1
					cols := int64(rng.EndCol-rng.StartCol) + 1
					if rows > 0 && cols > 0 && rows <= xlsxMaxRangeHyperlinkExpand && cols <= xlsxMaxRangeHyperlinkExpand/rows {
						if out == nil {
							out = make(map[xlsxMergeKey]xlsxStreamHyperlink)
						}
						for rr := rng.StartRow; rr <= rng.EndRow; rr++ {
							for cc := rng.StartCol; cc <= rng.EndCol; cc++ {
								out[xlsxMergeKey{row: rr, col: cc}] = xlsxStreamHyperlink{
									row:      rr,
									col:      cc,
									uri:      uri,
									location: loc,
									tooltip:  tip,
								}
							}
						}
					} else {
						ranges = append(ranges, xlsxSheetHyperlink{
							rng:      rng,
							uri:      uri,
							location: loc,
							tooltip:  tip,
						})
					}
				} else if r0, c0, ok2 := xlsxParseCellRef(ref); ok2 {
					if out == nil {
						out = make(map[xlsxMergeKey]xlsxStreamHyperlink)
					}
					out[xlsxMergeKey{row: r0, col: c0}] = xlsxStreamHyperlink{
						row:      r0,
						col:      c0,
						uri:      uri,
						location: loc,
						tooltip:  tip,
					}
				}
			}
			if ev == xmlStart {
				hlDepth++
			}
		case xmlEnd:
			if inHyperlinks {
				hlDepth--
				if hlDepth <= 0 {
					inHyperlinks = false
				}
			}
		}
	}
	if err := sc.err(); err != nil {
		return nil, nil, err
	}
	return out, ranges, nil
}

// xlsxStreamParseHyperlinksBytes 解析工作表XML字节中的<hyperlinks>并返回单格映射与大范围切片（防大范围超链接展开OOM）
// 入参: raw 完整工作表XML字节或<hyperlinks>片段, rels 工作表关系映射表
// 返回: map[xlsxMergeKey]xlsxStreamHyperlink 单格与小范围超链接映射, []xlsxSheetHyperlink 大范围超链接切片, error XML扫描错误
func xlsxStreamParseHyperlinksBytes(raw []byte, rels map[string]opcRel) (map[xlsxMergeKey]xlsxStreamHyperlink, []xlsxSheetHyperlink, error) {
	return xlsxStreamParseHyperlinksBytesWithPkg(raw, rels, nil)
}

// xlsxStreamParseHyperlinksBytesWithPkg 按OPC包安全上限流式解析工作表XML字节中的<hyperlinks>并返回单格映射与大范围切片
// 入参: raw 完整工作表XML字节或<hyperlinks>片段, rels 工作表关系映射表, pkg 源只读OPC包(可为nil)
// 返回: map[xlsxMergeKey]xlsxStreamHyperlink 单格与小范围超链接映射, []xlsxSheetHyperlink 大范围超链接切片, error XML扫描错误
func xlsxStreamParseHyperlinksBytesWithPkg(raw []byte, rels map[string]opcRel, pkg *opcPackage) (map[xlsxMergeKey]xlsxStreamHyperlink, []xlsxSheetHyperlink, error) {
	if len(raw) == 0 {
		return nil, nil, nil
	}
	return xlsxStreamParseHyperlinksFromReaderWithPkg(bytes.NewReader(raw), rels, pkg)
}

// xlsxEncodeSSTItem 将单条共享字符串记录编码为紧凑二进制缓冲供磁盘临时索引文件存储
// 入参: dst 目标字节缓冲, it 共享字符串条目
// 返回: []byte 追加编码后的字节切片
func xlsxEncodeSSTItem(dst []byte, it xlsxSharedStringItem) []byte {
	dst = binary.LittleEndian.AppendUint32(dst, uint32(len(it.text)))
	dst = append(dst, it.text...)
	dst = binary.LittleEndian.AppendUint32(dst, uint32(len(it.runs)))
	for _, r := range it.runs {
		dst = binary.LittleEndian.AppendUint32(dst, uint32(len(r.Text)))
		dst = append(dst, r.Text...)
		dst = binary.LittleEndian.AppendUint32(dst, uint32(len(r.FontFamily)))
		dst = append(dst, r.FontFamily...)
		dst = binary.LittleEndian.AppendUint64(dst, math.Float64bits(r.FontSize))
		var flags uint8
		if r.Bold {
			flags |= 1 << 0
		}
		if r.Italic {
			flags |= 1 << 1
		}
		if r.Underline {
			flags |= 1 << 2
		}
		if r.Strikeout {
			flags |= 1 << 3
		}
		if r.Color != nil {
			flags |= 1 << 4
		}
		dst = append(dst, flags)
		dst = binary.LittleEndian.AppendUint32(dst, uint32(len(r.UnderlineStyle)))
		dst = append(dst, r.UnderlineStyle...)
		dst = binary.LittleEndian.AppendUint32(dst, uint32(len(r.FontBaseline)))
		dst = append(dst, r.FontBaseline...)
		if r.Color != nil {
			dst = binary.LittleEndian.AppendUint32(dst, math.Float32bits(r.Color.R))
			dst = binary.LittleEndian.AppendUint32(dst, math.Float32bits(r.Color.G))
			dst = binary.LittleEndian.AppendUint32(dst, math.Float32bits(r.Color.B))
			dst = binary.LittleEndian.AppendUint32(dst, math.Float32bits(r.Color.A))
		}
	}
	dst = binary.LittleEndian.AppendUint32(dst, uint32(len(it.phonetic)))
	dst = append(dst, it.phonetic...)
	return dst
}

// xlsxDecodeSSTItem 从磁盘临时索引文件读取的字节切片安全还原单条共享字符串记录（32位防高位uint32负截断与OOM校验）
// 入参: b 二进制编码字节切片
// 返回: xlsxSharedStringItem 还原后的共享字符串条目, bool 解码是否成功
func xlsxDecodeSSTItem(b []byte) (xlsxSharedStringItem, bool) {
	pos := uint64(0)
	n := uint64(len(b))
	readU32 := func() (uint64, bool) {
		if n-pos < 4 {
			return 0, false
		}
		v := uint64(binary.LittleEndian.Uint32(b[pos : pos+4]))
		pos += 4
		return v, true
	}
	readStr := func() (string, bool) {
		ln, ok := readU32()
		if !ok || ln > n-pos || ln > uint64(math.MaxInt32) {
			return "", false
		}
		s := string(b[pos : pos+ln])
		pos += ln
		return s, true
	}
	text, ok := readStr()
	if !ok {
		return xlsxSharedStringItem{}, false
	}
	runCntU, ok := readU32()
	if !ok || runCntU > uint64(math.MaxInt32) || runCntU > (n-pos)/25 {
		return xlsxSharedStringItem{}, false
	}
	runCnt := int(runCntU)
	var runs []CellRichRun
	if runCnt > 0 {
		runs = make([]CellRichRun, runCnt)
		for i := 0; i < runCnt; i++ {
			rt, ok1 := readStr()
			if !ok1 {
				return xlsxSharedStringItem{}, false
			}
			fam, ok2 := readStr()
			if !ok2 || n-pos < 9 {
				return xlsxSharedStringItem{}, false
			}
			fs := math.Float64frombits(binary.LittleEndian.Uint64(b[pos : pos+8]))
			pos += 8
			flags := b[pos]
			pos++
			ulStyle, ok3 := readStr()
			if !ok3 {
				return xlsxSharedStringItem{}, false
			}
			va, ok4 := readStr()
			if !ok4 {
				return xlsxSharedStringItem{}, false
			}
			var clr *gfxgo.Color
			if flags&(1<<4) != 0 {
				if n-pos < 16 {
					return xlsxSharedStringItem{}, false
				}
				c := gfxgo.Color{
					R: math.Float32frombits(binary.LittleEndian.Uint32(b[pos : pos+4])),
					G: math.Float32frombits(binary.LittleEndian.Uint32(b[pos+4 : pos+8])),
					B: math.Float32frombits(binary.LittleEndian.Uint32(b[pos+8 : pos+12])),
					A: math.Float32frombits(binary.LittleEndian.Uint32(b[pos+12 : pos+16])),
				}
				pos += 16
				clr = &c
			}
			runs[i] = CellRichRun{
				Text:           rt,
				FontFamily:     fam,
				FontSize:       fs,
				Bold:           flags&(1<<0) != 0,
				Italic:         flags&(1<<1) != 0,
				Underline:      flags&(1<<2) != 0,
				UnderlineStyle: ulStyle,
				Strikeout:      flags&(1<<3) != 0,
				FontBaseline:   va,
				Color:          clr,
			}
		}
	}
	phonetic := ""
	if n-pos >= 4 {
		pLen, okP := readU32()
		if okP && pLen > 0 && pLen <= n-pos && pLen <= uint64(math.MaxInt32) {
			phonetic = string(b[pos : pos+pLen])
		}
	}
	return xlsxSharedStringItem{text: text, runs: runs, phonetic: phonetic}, true
}

// xlsxEstimateSSTItemBytes 估算单条共享字符串在堆内存中占用的字节数
// 入参: it 共享字符串条目
// 返回: int64 估算的堆内存字节数
func xlsxEstimateSSTItemBytes(it xlsxSharedStringItem) int64 {
	sz := int64(32 + len(it.text) + len(it.phonetic))
	for _, r := range it.runs {
		sz += int64(80 + len(r.Text) + len(r.FontFamily) + len(r.UnderlineStyle) + len(r.FontBaseline))
	}
	return sz
}

// xlsxAppendCellRef 零分配将零基行列坐标按A1记法追加到目标字节切片
// 入参: buf 目标字节缓冲, row 零基行号, col 零基列号
// 返回: []byte 追加A1引用后的字节切片
func xlsxAppendCellRef(buf []byte, row, col int) []byte {
	var tmp [16]byte
	i := len(tmp)
	if col < 0 {
		buf = append(buf, 'A')
	} else {
		n := uint64(col) + 1
		for n > 0 {
			n--
			i--
			tmp[i] = byte('A' + n%26)
			n /= 26
		}
		buf = append(buf, tmp[i:]...)
	}
	return strconv.AppendInt(buf, int64(row)+1, 10)
}

// xlsxStreamAppendInlineStringXML 向流式缓冲区追加<is><t>...</t></is>内联字符串节点（可选附带<rPh>注音读音文本）
// 入参: buf 目标字节缓冲, s 待写出纯文本, phonetic 可选注音读音文本
// 返回: []byte 追加内联字符串XML后的字节切片
func xlsxStreamAppendInlineStringXML(buf []byte, s, phonetic string) []byte {
	enc := encodeXString(s)
	buf = append(buf, `<is><t`...)
	if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
		buf = append(buf, ` xml:space="preserve"`...)
	}
	buf = append(buf, '>')
	buf = appendXMLEscaped(buf, enc)
	buf = append(buf, `</t>`...)
	if phonetic != "" {
		buf = xlsxAppendPhoneticXML(buf, phonetic, xlsxUTF16Len(s))
	}
	return append(buf, `</is>`...)
}

// xlsxStreamAppendPageTailXML 将工作表尾部打印选项、页边距、页面设置与页眉页脚节点追加至缓冲区
// 入参: buf 目标字节缓冲, ps 工作表页面设置, useFit 是否启用适应页面缩放, explicitOri 是否显式设置页面方向
// 返回: []byte 追加尾部页面配置XML后的字节切片
func xlsxStreamAppendPageTailXML(buf []byte, ps SheetPageSetup, useFit, explicitOri bool) []byte {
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
	pw := xlsxFinitePosOr(ps.PaperWidth, 595.28)
	ph := xlsxFinitePosOr(ps.PaperHeight, 841.89)
	paperID, exactPaper := xlsxMatchPaperSize(pw, ph)
	if ps.PaperSize > 0 && !ps.HasCustomPaperSize && exactPaper {
		paperID = ps.PaperSize
	}
	ori := "default"
	if ps.Landscape {
		ori = "landscape"
	} else if explicitOri {
		ori = "portrait"
	}
	buf = append(buf, `<pageSetup`...)
	if ps.HasCustomPaperSize || !exactPaper {
		buf = append(buf, ` paperWidth="`...)
		buf = append(buf, xlsxFormatFloatTrim(pw*25.4/72.0, 2)...)
		buf = append(buf, `mm" paperHeight="`...)
		buf = append(buf, xlsxFormatFloatTrim(ph*25.4/72.0, 2)...)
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
	return buf
}

// xlsxStreamBuildColsXML 将可能重叠的列规格切分为严格升序不重叠的<cols>片段
// 入参: buf 目标字节缓冲, specs 列配置规格切片, defColWChars 默认列宽字符数
// 返回: []byte 追加列定义XML后的字节切片
func xlsxStreamBuildColsXML(buf []byte, specs []xlsxStreamColSpec, defColWChars float64) []byte {
	if len(specs) == 0 {
		return buf
	}
	pts := make([]int, 0, len(specs)*2)
	for _, sp := range specs {
		pts = append(pts, sp.minCol, sp.maxCol+1)
	}
	sort.Ints(pts)
	uniq := pts[:0]
	for _, p := range pts {
		if len(uniq) == 0 || uniq[len(uniq)-1] != p {
			uniq = append(uniq, p)
		}
	}
	type resolvedColSeg struct {
		minCol       int
		maxCol       int
		widthChars   float64
		hasWidth     bool
		styleID      int
		hasStyle     bool
		hidden       bool
		collapsed    bool
		outlineLevel int
	}
	var segs []resolvedColSeg
	for i := 0; i+1 < len(uniq); i++ {
		lo := uniq[i]
		hi := uniq[i+1] - 1
		if lo > hi {
			continue
		}
		var seg resolvedColSeg
		seg.minCol = lo
		seg.maxCol = hi
		covered := false
		for _, sp := range specs {
			if sp.minCol <= lo && sp.maxCol >= hi {
				covered = true
				if sp.hasWidth {
					seg.hasWidth = true
					seg.widthChars = sp.widthChars
				}
				if sp.hasStyle {
					seg.hasStyle = true
					seg.styleID = sp.styleID
				}
				if sp.hasHidden {
					seg.hidden = sp.hidden
				} else if sp.hidden {
					seg.hidden = true
				}
				if sp.hasCollapsed {
					seg.collapsed = sp.collapsed
				}
				if sp.hasOutline {
					seg.outlineLevel = sp.outlineLevel
				}
			}
		}
		if !covered {
			continue
		}
		if len(segs) > 0 {
			prev := &segs[len(segs)-1]
			if prev.maxCol+1 == seg.minCol && prev.hasWidth == seg.hasWidth && prev.widthChars == seg.widthChars && prev.hasStyle == seg.hasStyle && prev.styleID == seg.styleID && prev.hidden == seg.hidden && prev.collapsed == seg.collapsed && prev.outlineLevel == seg.outlineLevel {
				prev.maxCol = seg.maxCol
				continue
			}
		}
		segs = append(segs, seg)
	}
	if len(segs) == 0 {
		return buf
	}
	buf = append(buf, `<cols>`...)
	for _, seg := range segs {
		buf = append(buf, `<col min="`...)
		buf = strconv.AppendInt(buf, int64(seg.minCol+1), 10)
		buf = append(buf, `" max="`...)
		buf = strconv.AppendInt(buf, int64(seg.maxCol+1), 10)
		buf = append(buf, '"')
		if seg.hasWidth && seg.widthChars > 0 {
			buf = append(buf, ` width="`...)
			buf = append(buf, xlsxFormatFloatTrim(seg.widthChars, 2)...)
			buf = append(buf, `" customWidth="1"`...)
		} else if seg.hidden {
			buf = append(buf, ` width="0"`...)
		} else {
			buf = append(buf, ` width="`...)
			buf = append(buf, xlsxFormatFloatTrim(defColWChars, 2)...)
			buf = append(buf, '"')
		}
		if seg.hidden {
			buf = append(buf, ` hidden="1"`...)
		}
		if seg.hasStyle && seg.styleID > 0 {
			buf = append(buf, ` style="`...)
			buf = strconv.AppendInt(buf, int64(seg.styleID), 10)
			buf = append(buf, '"')
		}
		if seg.outlineLevel > 0 {
			buf = append(buf, ` outlineLevel="`...)
			buf = strconv.AppendInt(buf, int64(seg.outlineLevel), 10)
			buf = append(buf, '"')
		}
		if seg.collapsed {
			buf = append(buf, ` collapsed="1"`...)
		}
		buf = append(buf, `/>`...)
	}
	return append(buf, `</cols>`...)
}

// xlsxParseCellRefBytes 零分配将原始字节切片中的Excel单元格A1引用解析为零基行列坐标
// 入参: ref Excel单元格A1引用字节切片
// 返回: int 零基行号, int 零基列号, bool 是否解析成功
func xlsxParseCellRefBytes(ref []byte) (int, int, bool) {
	start, end := 0, len(ref)
	for start < end && isXMLSpace(ref[start]) {
		start++
	}
	for end > start && isXMLSpace(ref[end-1]) {
		end--
	}
	if start >= end {
		return 0, 0, false
	}
	const maxInt = int(^uint(0) >> 1)
	col := 0
	hasCol := false
	row := 0
	hasRow := false
	inRow := false
	for i := start; i < end; i++ {
		c := ref[i]
		if c == '$' {
			continue
		}
		if !inRow && ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) {
			if c >= 'a' && c <= 'z' {
				c -= 'a' - 'A'
			}
			d := int(c - 'A' + 1)
			if col > (maxInt-d)/26 {
				return 0, 0, false
			}
			col = col*26 + d
			hasCol = true
			continue
		}
		if c >= '0' && c <= '9' {
			inRow = true
			d := int(c - '0')
			if row > (maxInt-d)/10 {
				return 0, 0, false
			}
			row = row*10 + d
			hasRow = true
			continue
		}
		return 0, 0, false
	}
	if !hasCol || !hasRow || row <= 0 || col <= 0 {
		return 0, 0, false
	}
	return row - 1, col - 1, true
}

// xlsxParseBoolBytes 零分配解析原始XML布尔字节切片
// 入参: b XML布尔属性值字节切片
// 返回: bool 解析后的布尔值
func xlsxParseBoolBytes(b []byte) bool {
	start, end := 0, len(b)
	for start < end && isXMLSpace(b[start]) {
		start++
	}
	for end > start && isXMLSpace(b[end-1]) {
		end--
	}
	n := end - start
	if n == 1 {
		return b[start] == '1'
	}
	if n == 4 {
		return (b[start]|0x20) == 't' && (b[start+1]|0x20) == 'r' && (b[start+2]|0x20) == 'u' && (b[start+3]|0x20) == 'e'
	}
	if n == 2 {
		return (b[start]|0x20) == 'o' && (b[start+1]|0x20) == 'n'
	}
	if n == 3 {
		return (b[start]|0x20) == 'y' && (b[start+1]|0x20) == 'e' && (b[start+2]|0x20) == 's'
	}
	return false
}

// xlsxStreamCellHasContent 判断流式单元格是否包含需要写出的数据、公式、样式、富文本、内嵌图片、复选框或超链接
// 入参: c 待判定流式单元格指针
// 返回: bool 是否需要写出该单元格
func xlsxStreamCellHasContent(c *SheetStreamCell) bool {
	if c.Formula != "" || c.FormulaType != "" || c.StyleID > 0 || len(c.RichText) > 0 || c.LinkURI != "" || c.LinkLocation != "" || c.IsCheckbox || c.DynamicArray || (c.Image != nil && len(c.Image.Data) > 0) {
		return true
	}
	if c.Value == nil {
		return false
	}
	if tv, ok := c.Value.(time.Time); ok && tv.IsZero() {
		return false
	}
	return true
}

// xlsxStreamAttrBytes 读取流式XML扫描器当前元素的指定属性原始字节切片，缺失返回nil
// 入参: sc 流式XML扫描器, name 属性名
// 返回: []byte 属性值原始字节切片
func xlsxStreamAttrBytes(sc *xmlStreamScanner, name string) []byte {
	v, ok := sc.attr(name)
	if !ok {
		return nil
	}
	return v
}

// xlsxStreamScanColorAttr 从流式XML扫描器解析SpreadsheetML颜色元素（支持rgb、theme、indexed与tint）
// 入参: sc 流式XML扫描器, theme 主题配色数据, defaultAuto 自动颜色回退值, pal 64色索引调色板
// 返回: *gfxgo.Color 解析得到的颜色指针
func xlsxStreamScanColorAttr(sc *xmlStreamScanner, theme *themeData, defaultAuto *gfxgo.Color, pal *[64][3]uint8) *gfxgo.Color {
	if pal == nil {
		pal = &xlsxIndexedColors
	}
	if rgbStr, ok := sc.attrString("rgb"); ok && rgbStr != "" {
		if c, cok := parseHexRGB(rgbStr); cok {
			if c.A == 0 && len(strings.TrimSpace(rgbStr)) == 8 && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(rgbStr)), "00") {
				c.A = 1
			}
			if tint, tok := parseFloatBytes(xlsxStreamAttrBytes(sc, "tint")); tok {
				c = xlsxApplyTint(c, tint)
			}
			return &c
		}
	}
	if themeIdx, ok := parseIntBytes(xlsxStreamAttrBytes(sc, "theme")); ok && themeIdx >= 0 && int(themeIdx) < len(xlsxThemeSlots) {
		th := theme
		if th == nil {
			th = builtinDefaultTheme
		}
		slot := xlsxThemeSlots[themeIdx]
		if c, cok := th.Colors[slot]; cok {
			if tint, tok := parseFloatBytes(xlsxStreamAttrBytes(sc, "tint")); tok {
				c = xlsxApplyTint(c, tint)
			}
			return &c
		}
	}
	if idxVal, ok := parseIntBytes(xlsxStreamAttrBytes(sc, "indexed")); ok {
		var c gfxgo.Color
		has := false
		if idxVal >= 0 && int(idxVal) < len(*pal) {
			rgb := (*pal)[idxVal]
			c = rgb8Color(rgb[0], rgb[1], rgb[2])
			has = true
		} else if idxVal == 64 {
			c = gfxgo.Black
			has = true
		} else if idxVal == 65 {
			c = gfxgo.White
			has = true
		}
		if has {
			if tint, tok := parseFloatBytes(xlsxStreamAttrBytes(sc, "tint")); tok {
				c = xlsxApplyTint(c, tint)
			}
			return &c
		}
	}
	if autoStr, ok := sc.attrString("auto"); ok && parseXMLBoolAttr(autoStr) && defaultAuto != nil {
		cp := *defaultAuto
		return &cp
	}
	return nil
}

// xlsxStreamScanRichRunPr 流式扫描<rPr>富文本片段样式属性并返回CellRichRun模板
// 入参: sc 流式XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: CellRichRun 富文本片段样式模板
func xlsxStreamScanRichRunPr(sc *xmlStreamScanner, theme *themeData, pal *[64][3]uint8) CellRichRun {
	var run CellRichRun
	if sc.event() != xmlStart {
		return run
	}
	black := gfxgo.Black
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.event() {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.localName()) {
				case "rFont", "name":
					run.FontFamily = sc.attrValue("val")
				case "sz":
					if sz, ok := parseFloatBytes(xlsxStreamAttrBytes(sc, "val")); ok && sz > 0 {
						run.FontSize = sz
					}
				case "b":
					v, has := sc.attrString("val")
					run.Bold = !has || parseXMLBoolAttr(v)
				case "i":
					v, has := sc.attrString("val")
					run.Italic = !has || parseXMLBoolAttr(v)
				case "u":
					v, has := sc.attrString("val")
					if !has {
						run.Underline = true
						run.UnderlineStyle = "single"
					} else if !strings.EqualFold(v, "none") {
						run.Underline = true
						run.UnderlineStyle = v
					}
				case "strike":
					v, has := sc.attrString("val")
					run.Strikeout = !has || parseXMLBoolAttr(v)
				case "vertAlign":
					run.FontBaseline = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "color":
					run.Color = xlsxStreamScanColorAttr(sc, theme, &black, pal)
				}
			}
			if sc.event() == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return run
}

// xlsxStreamScanRichStringBlock 流式扫描<si>或<is>容器内的纯文本、多段富文本片段与<rPh>注音读音文本
// 入参: sc 流式XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: string 拼接后的纯文本, []CellRichRun 富文本片段切片, string 拼接后的注音读音文本
func xlsxStreamScanRichStringBlock(sc *xmlStreamScanner, theme *themeData, pal *[64][3]uint8) (string, []CellRichRun, string) {
	if sc.event() != xmlStart {
		return "", nil, ""
	}
	var sb strings.Builder
	var phonSB strings.Builder
	var runText strings.Builder
	var runs []CellRichRun
	var curRun CellRichRun
	inRun := false
	inRPh := false
	hasRunTag := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.event() {
		case xmlStart, xmlSelfClose:
			switch string(sc.localName()) {
			case "rPh":
				if depth == 1 && sc.event() == xmlStart {
					inRPh = true
					depth++
					continue
				}
			case "r":
				if depth == 1 {
					hasRunTag = true
					curRun = CellRichRun{}
					runText.Reset()
					if sc.event() == xmlStart {
						inRun = true
						depth++
					}
					continue
				}
			case "rPr":
				if inRun && depth == 2 && sc.event() == xmlStart {
					curRun = xlsxStreamScanRichRunPr(sc, theme, pal)
					continue
				}
			case "t":
				if sc.event() == xmlStart {
					txtRaw, _ := sc.readElementText()
					txt := decodeXString(txtRaw)
					if inRPh {
						phonSB.WriteString(txt)
					} else {
						sb.WriteString(txt)
						if inRun {
							runText.WriteString(txt)
						}
					}
					continue
				}
			}
			if sc.event() == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				if inRun {
					curRun.Text = runText.String()
					runs = append(runs, curRun)
					inRun = false
				}
				if inRPh {
					inRPh = false
				}
			}
		}
	}
	if !hasRunTag {
		runs = nil
	}
	return sb.String(), runs, phonSB.String()
}

// xlsxStreamParseSharedStringsStoreWithConfigPkg 按OPC包安全上限与临时文件内存配置增量流式解析xl/sharedStrings.xml
// 入参: r 共享字符串部件输入流, theme 主题配色数据, pal 64色索引调色板, tempDir 临时文件目录, disableTempFiles 是否禁止写临时文件, maxMemBytes 内存模式硬上限字节数, pkg 源只读OPC包(可为nil)
// 返回: *xlsxStreamSST 共享字符串索引表, error 读取、解析、超限或刷盘错误
func xlsxStreamParseSharedStringsStoreWithConfigPkg(r io.Reader, theme *themeData, pal *[64][3]uint8, tempDir string, disableTempFiles bool, maxMemBytes int64, pkg *opcPackage) (*xlsxStreamSST, error) {
	sc := newXMLStreamScanner(r)
	sc.applyOPCPackageLimits(pkg)
	sst := &xlsxStreamSST{
		tempDir:          tempDir,
		disableTempFiles: disableTempFiles,
		maxMemBytes:      maxMemBytes,
	}
	var encBuf []byte
	for sc.next() {
		if sc.event() != xmlStart && sc.event() != xmlSelfClose {
			continue
		}
		switch string(sc.localName()) {
		case "sst":
			if capHint, ok := parseIntBytes(xlsxStreamAttrBytes(sc, "uniqueCount")); ok && capHint > 0 && int(capHint) < xlsxStreamSSMemLimitItems && capHint < (1<<20) {
				sst.items = make([]xlsxSharedStringItem, 0, int(capHint))
			}
		case "si":
			var it xlsxSharedStringItem
			if sc.event() == xmlStart {
				txt, runs, phon := xlsxStreamScanRichStringBlock(sc, theme, pal)
				it = xlsxSharedStringItem{text: txt, runs: runs, phonetic: phon}
			}
			var err error
			encBuf, err = sst.appendItem(encBuf, it)
			if err != nil {
				_ = sst.close()
				return nil, err
			}
		}
	}
	if err := sc.err(); err != nil {
		_ = sst.close()
		return nil, err
	}
	if err := sst.seal(); err != nil {
		_ = sst.close()
		return nil, err
	}
	return sst, nil
}

// xlsxStreamScanMergesFromReaderWithPkg 按OPC包安全上限流式扫描工作表XML中的<mergeCells>区域集合
// 入参: r 工作表XML输入流, pkg 源只读OPC包(可为nil)
// 返回: []CellRange 合并单元格区域切片, error 扫描或读取错误
func xlsxStreamScanMergesFromReaderWithPkg(r io.Reader, pkg *opcPackage) ([]CellRange, error) {
	sc := newXMLStreamScanner(r)
	sc.applyOPCPackageLimits(pkg)
	var merges []CellRange
	for sc.next() {
		ev := sc.event()
		if (ev == xmlStart || ev == xmlSelfClose) && sc.isLocal("mergeCell") {
			if m, ok := xlsxParseRangeRef(sc.attrValue("ref")); ok {
				merges = append(merges, m)
			}
		}
	}
	return merges, sc.err()
}

// xlsxStreamPatchSheetViewTabSelected 在工作表头部XML块中设置或剥离<sheetView>的tabSelected属性以消除重复选中页签
// 入参: head 工作表XML首部字节切片, wantSelected 是否应带有tabSelected="1"
// 返回: []byte 补丁后的首部字节切片
func xlsxStreamPatchSheetViewTabSelected(head []byte, wantSelected bool) []byte {
	s := string(head)
	os, oe, _, _, _, _, ok := xlsxStreamFindXMLElement(s, "sheetView")
	if !ok {
		return head
	}
	openTag := s[os:oe]
	var patched string
	if wantSelected {
		patched = xlsxStreamSetTagAttr(openTag, "tabSelected", "1")
	} else {
		patched = xlsxStreamRemoveTagAttr(openTag, "tabSelected")
	}
	if patched == openTag {
		return head
	}
	out := make([]byte, 0, len(head)-len(openTag)+len(patched))
	out = append(out, head[:os]...)
	out = append(out, patched...)
	out = append(out, head[oe:]...)
	return out
}

// xlsxStreamShouldSnapshotPart 判断部件是否属于DuplicateSheet需保留快照的工作表或附属部件
// 入参: partPath 部件路径, ct 内容类型
// 返回: bool 是否应记录快照
func xlsxStreamShouldSnapshotPart(partPath, ct string) bool {
	low := normalizeOPCPartName(partPath)
	if low == "" {
		return false
	}
	if strings.HasPrefix(low, "xl/media/") || strings.HasPrefix(low, "xl/theme/") || strings.HasPrefix(low, "xl/richdata/") || strings.HasPrefix(low, "docprops/") {
		return false
	}
	if low == "xl/workbook.xml" || low == "xl/styles.xml" || low == "xl/sharedstrings.xml" || low == "xl/metadata.xml" || low == "xl/cellimages.xml" || low == "xl/calcchain.xml" {
		return false
	}
	return strings.HasPrefix(low, "xl/worksheets/") ||
		strings.HasPrefix(low, "xl/chartsheets/") ||
		strings.HasPrefix(low, "xl/drawings/") ||
		strings.HasPrefix(low, "xl/charts/") ||
		strings.HasPrefix(low, "xl/comments") ||
		strings.HasPrefix(low, "xl/threadedcomments/") ||
		strings.HasPrefix(low, "xl/tables/") ||
		strings.HasPrefix(low, "xl/pivottables/") ||
		strings.HasPrefix(low, "xl/slicers/") ||
		strings.HasPrefix(low, "xl/timelines/") ||
		strings.HasPrefix(low, "xl/ctrlprops/") ||
		strings.HasPrefix(low, "xl/querytables/") ||
		strings.HasPrefix(low, "xl/activex/") ||
		strings.HasPrefix(low, "xl/printersettings/") ||
		strings.Contains(strings.ToLower(ct), "vmldrawing")
}

// xlsxStreamResolveCasePreservedTarget 基于源部件路径与关系目标计算保留原始大小写的包内规范路径
// 入参: basePart 源部件路径, target 相对或绝对关系目标
// 返回: string 保留大小写的规范部件路径，非法或越界返回空串
func xlsxStreamResolveCasePreservedTarget(basePart, target string) string {
	if target == "" || strings.IndexByte(target, 0) >= 0 {
		return ""
	}
	t := strings.ReplaceAll(strings.TrimSpace(target), "\\", "/")
	if idx := strings.IndexByte(t, '#'); idx >= 0 {
		t = t[:idx]
	}
	if t == "" {
		return ""
	}
	joined := t
	if t[0] != '/' {
		baseClean := cleanOPCCanonPartPath(basePart)
		if baseClean != "" {
			dir := path.Dir(baseClean)
			if dir != "." && dir != "/" {
				joined = dir + "/" + t
			}
		}
	}
	if isOPCEscapingPath(joined) {
		return ""
	}
	return cleanOPCCanonPartPath(joined)
}

// xlsxStreamEnsureDistinctUniqueName 在不区分大小写已占名称集合内分配全局唯一名称
// 入参: base 期望基础名称, defPrefix 基础名称为空时的默认前缀, used 已占用小写名称集合
// 返回: string 分配的唯一名称
func xlsxStreamEnsureDistinctUniqueName(base, defPrefix string, used map[string]bool) string {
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

// xlsxStreamPatchXMLTagAttrsByLocal 基于xmlScanner剥离BOM后精准覆写指定本地名元素开标签的多个属性
// 入参: raw 原始XML字节, elemLocal 目标元素本地名, updates 属性名到新值映射, firstOnly 是否仅修改首个命中元素
// 返回: []byte 修改后的XML字节
func xlsxStreamPatchXMLTagAttrsByLocal(raw []byte, elemLocal string, updates map[string]string, firstOnly bool) []byte {
	if len(raw) == 0 || len(updates) == 0 {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	keys := make([]string, 0, len(updates))
	for k := range updates {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	sc := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	changed := false
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal(elemLocal) {
			continue
		}
		if sc.tagStart < lastPos || sc.pos <= sc.tagStart || sc.pos > len(raw) {
			continue
		}
		tagStr := string(raw[sc.tagStart:sc.pos])
		patched := tagStr
		for _, k := range keys {
			patched = xlsxStreamSetTagAttr(patched, k, updates[k])
		}
		if patched != tagStr {
			if !changed {
				out = make([]byte, 0, len(raw)+64)
				changed = true
			}
			out = append(out, raw[lastPos:sc.tagStart]...)
			out = append(out, patched...)
			lastPos = sc.pos
		}
		if firstOnly {
			break
		}
	}
	if !changed {
		return raw
	}
	return append(out, raw[lastPos:]...)
}

// xlsxStreamRewriteThreadedCommentsGUIDs 重写克隆对话式批注XML内全部id、parentId与mentionId为全局唯一新GUID并维持父子映射
// 入参: raw 原始threadedComment XML字节, allocGUID 分配全局唯一GUID回调
// 返回: []byte 重写GUID后的XML字节
func xlsxStreamRewriteThreadedCommentsGUIDs(raw []byte, allocGUID func() string) []byte {
	if len(raw) == 0 || allocGUID == nil {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	guidMap := make(map[string]string)
	mapGUID := func(old string) string {
		if old == "" {
			return ""
		}
		key := strings.ToUpper(strings.TrimSpace(old))
		if v, ok := guidMap[key]; ok {
			return v
		}
		nv := allocGUID()
		guidMap[key] = nv
		return nv
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("threadedComment") {
			if id := sc.attrValue("id"); id != "" {
				mapGUID(id)
			}
			if pid := sc.attrValue("parentId"); pid != "" {
				mapGUID(pid)
			}
		} else if sc.isLocal("mention") {
			if mid := sc.attrValue("mentionId"); mid != "" {
				mapGUID(mid)
			}
		}
	}
	if len(guidMap) == 0 {
		return raw
	}
	sc2 := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	changed := false
	for sc2.next() {
		if sc2.kind != xmlStart && sc2.kind != xmlSelfClose {
			continue
		}
		if sc2.tagStart < lastPos || sc2.pos <= sc2.tagStart || sc2.pos > len(raw) {
			continue
		}
		if !sc2.isLocal("threadedComment") && !sc2.isLocal("mention") {
			continue
		}
		tagStr := string(raw[sc2.tagStart:sc2.pos])
		patched := tagStr
		if sc2.isLocal("threadedComment") {
			if id := sc2.attrValue("id"); id != "" {
				patched = xlsxStreamSetTagAttr(patched, "id", mapGUID(id))
			}
			if pid := sc2.attrValue("parentId"); pid != "" {
				patched = xlsxStreamSetTagAttr(patched, "parentId", mapGUID(pid))
			}
		} else if sc2.isLocal("mention") {
			if mid := sc2.attrValue("mentionId"); mid != "" {
				patched = xlsxStreamSetTagAttr(patched, "mentionId", mapGUID(mid))
			}
		}
		if patched != tagStr {
			if !changed {
				out = make([]byte, 0, len(raw)+64)
				changed = true
			}
			out = append(out, raw[lastPos:sc2.tagStart]...)
			out = append(out, patched...)
			lastPos = sc2.pos
		}
	}
	if !changed {
		return raw
	}
	return append(out, raw[lastPos:]...)
}

// xlsxStreamRenameSlicerOrTimelineXML 为克隆的slicer或timeline部件内全部条目分配唯一name并返回旧名到新名映射
// 入参: raw 原始slicer或timeline XML字节, itemLocal 条目元素本地名("slicer"或"timeline"), allocName 唯一名称分配回调
// 返回: []byte 重命名后的XML字节, map[string]string 小写旧名到新名的映射表
func xlsxStreamRenameSlicerOrTimelineXML(raw []byte, itemLocal string, allocName func(old string) string) ([]byte, map[string]string) {
	if len(raw) == 0 || allocName == nil {
		return raw, nil
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	renameMap := make(map[string]string)
	sc := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	changed := false
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal(itemLocal) {
			continue
		}
		if sc.tagStart < lastPos || sc.pos <= sc.tagStart || sc.pos > len(raw) {
			continue
		}
		oldName := decodeXString(sc.attrValue("name"))
		newName := allocName(oldName)
		if oldName != "" {
			renameMap[strings.ToLower(oldName)] = newName
		}
		tagStr := string(raw[sc.tagStart:sc.pos])
		patched := xlsxStreamSetTagAttr(tagStr, "name", encodeXString(newName))
		if patched != tagStr {
			if !changed {
				out = make([]byte, 0, len(raw)+32)
				changed = true
			}
			out = append(out, raw[lastPos:sc.tagStart]...)
			out = append(out, patched...)
			lastPos = sc.pos
		}
	}
	if !changed {
		return raw, renameMap
	}
	return append(out, raw[lastPos:]...), renameMap
}

// xlsxStreamRemapDrawingControlNames 同步更新克隆drawing XML中切片器与日程表图形节点的name引用
// 入参: raw 原始drawing XML字节, slicerMap 切片器小写旧名到新名映射, timelineMap 日程表小写旧名到新名映射
// 返回: []byte 更新后的drawing XML字节
func xlsxStreamRemapDrawingControlNames(raw []byte, slicerMap, timelineMap map[string]string) []byte {
	if len(raw) == 0 || (len(slicerMap) == 0 && len(timelineMap) == 0) {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	sc := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	changed := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.tagStart < lastPos || sc.pos <= sc.tagStart || sc.pos > len(raw) {
			continue
		}
		loc := string(sc.local)
		var newName string
		if loc == "slicer" && len(slicerMap) > 0 {
			if mapped, ok := slicerMap[strings.ToLower(decodeXString(sc.attrValue("name")))]; ok {
				newName = mapped
			}
		} else if loc == "timeline" && len(timelineMap) > 0 {
			if mapped, ok := timelineMap[strings.ToLower(decodeXString(sc.attrValue("name")))]; ok {
				newName = mapped
			}
		} else if loc == "cNvPr" {
			cur := strings.ToLower(decodeXString(sc.attrValue("name")))
			if mapped, ok := slicerMap[cur]; ok {
				newName = mapped
			} else if mapped, ok := timelineMap[cur]; ok {
				newName = mapped
			}
		}
		if newName == "" {
			continue
		}
		tagStr := string(raw[sc.tagStart:sc.pos])
		patched := xlsxStreamSetTagAttr(tagStr, "name", encodeXString(newName))
		if patched != tagStr {
			if !changed {
				out = make([]byte, 0, len(raw)+32)
				changed = true
			}
			out = append(out, raw[lastPos:sc.tagStart]...)
			out = append(out, patched...)
			lastPos = sc.pos
		}
	}
	if !changed {
		return raw
	}
	return append(out, raw[lastPos:]...)
}

// xlsxStreamIsExclusiveSheetRelType 判断工作表级关系类型是否指向禁止跨表共享的独占部件
// 入参: relType 关系类型URI, targetPath 目标部件路径
// 返回: bool 是否为独占部件关系
func xlsxStreamIsExclusiveSheetRelType(relType, targetPath string) bool {
	if matchRelType(relType, relTypeComments) ||
		matchRelType(relType, xlsxRelThreadedComments) ||
		matchRelType(relType, relTypeVMLDrawing) ||
		matchRelType(relType, relTypeDrawing) ||
		matchRelType(relType, xlsxRelDrawing) ||
		matchRelType(relType, relTypeTable) ||
		matchRelType(relType, xlsxRelPivotTable) ||
		matchRelType(relType, xlsxRelSlicer) ||
		matchRelType(relType, xlsxRelTimeline) ||
		matchRelType(relType, xlsxRelCtrlProp) ||
		matchRelType(relType, xlsxRelQueryTable) ||
		matchRelType(relType, xlsxRelControl) ||
		matchRelType(relType, relTypeChart) ||
		matchRelType(relType, relTypeChartEx) ||
		matchRelType(relType, chartRelTypeStyle) ||
		matchRelType(relType, chartRelTypeColorStyle) ||
		matchRelType(relType, chartRelTypeUserShapes) {
		return true
	}
	lowType := strings.ToLower(relType)
	lowPath := strings.ToLower(targetPath)
	return strings.Contains(lowType, "printersettings") || strings.Contains(lowPath, "/printersettings/")
}

// xlsxStreamScanXMLFirstAttr 扫描XML首个匹配本地名元素的指定属性值
// 入参: raw XML字节切片, elemLocal 目标元素本地名, attrName 属性名
// 返回: string 解码后的属性值
func xlsxStreamScanXMLFirstAttr(raw []byte, elemLocal, attrName string) string {
	sc := newXMLScanner(raw)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal(elemLocal) {
			return decodeXString(sc.attrValue(attrName))
		}
	}
	return ""
}

// appendItem 向共享字符串索引表追加一条记录并在达到内存上限时尝试切至临时磁盘文件（无盘或WASM环境自动回退内存模式）
// 入参: encBuf 可复用的编码临时缓冲, it 待追加的共享字符串条目
// 返回: []byte 复用后的编码缓冲, error 磁盘写入错误
func (s *xlsxStreamSST) appendItem(encBuf []byte, it xlsxSharedStringItem) ([]byte, error) {
	if !s.diskMode {
		est := xlsxEstimateSSTItemBytes(it)
		spillThresh := xlsxStreamSSMemLimitBytes
		if s.maxMemBytes > 0 && s.maxMemBytes < spillThresh {
			spillThresh = s.maxMemBytes
		}
		if !s.disableTempFiles && !s.spillFail && (s.memBytes+est > spillThresh || len(s.items) >= xlsxStreamSSMemLimitItems) {
			var err error
			encBuf, err = s.spillToDisk(encBuf)
			if err != nil {
				s.spillFail = true
			}
		}
		if !s.diskMode {
			if s.maxMemBytes >= 0 {
				hardLimit := s.maxMemBytes
				if hardLimit == 0 {
					hardLimit = xlsxStreamSSMemLimitBytes * 2
					if hardLimit <= 0 {
						hardLimit = 128 * 1024 * 1024
					}
				}
				if s.memBytes+est > hardLimit {
					return encBuf, fmt.Errorf("%w: sharedStrings memory limit exceeded", ErrLimitExceeded)
				}
			}
			s.items = append(s.items, it)
			s.memBytes += est
			return encBuf, nil
		}
	}
	encBuf = xlsxEncodeSSTItem(encBuf[:0], it)
	if _, err := s.diskBuf.Write(encBuf); err != nil {
		return encBuf, err
	}
	s.offsets = append(s.offsets, s.diskOff)
	s.lengths = append(s.lengths, uint32(len(encBuf)))
	s.diskOff += int64(len(encBuf))
	return encBuf, nil
}

// spillToDisk 将已有内存共享字符串刷入临时文件并释放堆切片以维持常数内存
// 入参: encBuf 可复用的编码临时缓冲
// 返回: []byte 复用后的编码缓冲, error 临时文件创建或写入错误
func (s *xlsxStreamSST) spillToDisk(encBuf []byte) ([]byte, error) {
	if s.disableTempFiles {
		return encBuf, os.ErrPermission
	}
	f, err := createTempFile(s.tempDir, "ooxgo-sst-*")
	if err != nil {
		return encBuf, err
	}
	bw := bufio.NewWriterSize(f, xlsxStreamBufSize)
	s.diskFile = f
	s.diskPath = f.Name()
	s.diskBuf = bw
	s.diskOff = 0
	s.offsets = make([]int64, 0, len(s.items)+64)
	s.lengths = make([]uint32, 0, len(s.items)+64)
	for _, it := range s.items {
		encBuf = xlsxEncodeSSTItem(encBuf[:0], it)
		if _, werr := bw.Write(encBuf); werr != nil {
			_ = f.Close()
			_ = os.Remove(s.diskPath)
			s.diskFile = nil
			s.diskPath = ""
			s.diskBuf = nil
			s.diskOff = 0
			s.offsets = nil
			s.lengths = nil
			return encBuf, werr
		}
		s.offsets = append(s.offsets, s.diskOff)
		s.lengths = append(s.lengths, uint32(len(encBuf)))
		s.diskOff += int64(len(encBuf))
	}
	s.items = nil
	s.memBytes = 0
	s.diskMode = true
	return encBuf, nil
}

// seal 刷盘磁盘索引文件缓冲以备后续按索引随机读取
// 返回: error 刷盘错误
func (s *xlsxStreamSST) seal() error {
	if s == nil || !s.diskMode || s.diskBuf == nil {
		return nil
	}
	err := s.diskBuf.Flush()
	s.diskBuf = nil
	return err
}

// moveCacheFront 将已命中的LRU节点移至缓存链表头部
// 入参: node 缓存节点指针
func (s *xlsxStreamSST) moveCacheFront(node *xlsxSSTCacheNode) {
	if node == s.cacheHead {
		return
	}
	if node.prev != nil {
		node.prev.next = node.next
	}
	if node.next != nil {
		node.next.prev = node.prev
	} else {
		s.cacheTail = node.prev
	}
	node.prev = nil
	node.next = s.cacheHead
	if s.cacheHead != nil {
		s.cacheHead.prev = node
	}
	s.cacheHead = node
	if s.cacheTail == nil {
		s.cacheTail = node
	}
}

// putCache 将磁盘解码得到的共享字符串条目写入有界LRU缓存并在超预算时淘汰尾节点
// 入参: idx 共享字符串零基索引, it 解码得到的共享字符串条目
func (s *xlsxStreamSST) putCache(idx int, it xlsxSharedStringItem) {
	est := xlsxEstimateSSTItemBytes(it)
	if est > xlsxStreamSSTCacheMaxBytes/2 {
		return
	}
	if s.cache == nil {
		s.cache = make(map[int]*xlsxSSTCacheNode, 256)
	}
	node := &xlsxSSTCacheNode{
		idx:   idx,
		item:  it,
		bytes: est,
		next:  s.cacheHead,
	}
	if s.cacheHead != nil {
		s.cacheHead.prev = node
	}
	s.cacheHead = node
	if s.cacheTail == nil {
		s.cacheTail = node
	}
	s.cache[idx] = node
	s.cacheBytes += est
	for (len(s.cache) > xlsxStreamSSTCacheMaxItems || s.cacheBytes > xlsxStreamSSTCacheMaxBytes) && s.cacheTail != nil {
		ev := s.cacheTail
		s.cacheTail = ev.prev
		if s.cacheTail != nil {
			s.cacheTail.next = nil
		} else {
			s.cacheHead = nil
		}
		ev.prev = nil
		ev.next = nil
		delete(s.cache, ev.idx)
		s.cacheBytes -= ev.bytes
	}
}

// get 按零基索引随机读取共享字符串条目（内存模式直取，磁盘模式走有界LRU缓存与复用读缓冲）
// 入参: idx 零基共享字符串索引
// 返回: xlsxSharedStringItem 共享字符串条目, bool 是否读取成功
func (s *xlsxStreamSST) get(idx int) (xlsxSharedStringItem, bool) {
	if s == nil || idx < 0 {
		return xlsxSharedStringItem{}, false
	}
	if !s.diskMode {
		if idx >= len(s.items) {
			return xlsxSharedStringItem{}, false
		}
		return s.items[idx], true
	}
	if idx >= len(s.offsets) || s.diskFile == nil {
		return xlsxSharedStringItem{}, false
	}
	if node, ok := s.cache[idx]; ok {
		s.moveCacheFront(node)
		return node.item, true
	}
	n := int(s.lengths[idx])
	if cap(s.readBuf) < n {
		s.readBuf = make([]byte, n)
	}
	buf := s.readBuf[:n]
	if _, err := s.diskFile.ReadAt(buf, s.offsets[idx]); err != nil {
		return xlsxSharedStringItem{}, false
	}
	it, ok := xlsxDecodeSSTItem(buf)
	if !ok {
		return xlsxSharedStringItem{}, false
	}
	s.putCache(idx, it)
	return it, true
}

// close 关闭并自动删除共享字符串临时磁盘索引文件及有界LRU缓存
// 返回: error 关闭或删除临时文件错误
func (s *xlsxStreamSST) close() error {
	if s == nil {
		return nil
	}
	s.items = nil
	s.offsets = nil
	s.lengths = nil
	s.diskBuf = nil
	s.readBuf = nil
	s.cache = nil
	s.cacheHead = nil
	s.cacheTail = nil
	s.cacheBytes = 0
	var firstErr error
	if s.diskFile != nil {
		if err := s.diskFile.Close(); err != nil {
			firstErr = err
		}
		s.diskFile = nil
	}
	if s.diskPath != "" {
		if err := os.Remove(s.diskPath); err != nil && !os.IsNotExist(err) && firstErr == nil {
			firstErr = err
		}
		s.diskPath = ""
	}
	return firstErr
}

// spillToDisk 将写侧共享字符串表已积累的内存条目刷新至系统临时磁盘文件并切换为常数内存模式
func (b *xlsxStreamWriteSST) spillToDisk() {
	if b.diskMode || b.spillFail || b.disableTempFiles {
		return
	}
	f, err := createTempFile(b.tempDir, "ooxgo-wsst-*.xml")
	if err != nil {
		b.spillFail = true
		return
	}
	bw := bufio.NewWriterSize(f, xlsxStreamBufSize)
	hMap := make(map[[2]uint64]int, min(len(b.items), xlsxStreamWriteSSDedupLimit))
	for i, it := range b.items {
		b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], it.plain, it.runs, it.phonetic)
		if _, werr := bw.Write(b.encBuf); werr != nil {
			_ = f.Close()
			_ = os.Remove(f.Name())
			b.spillFail = true
			return
		}
		if len(it.runs) == 0 && it.phonetic == "" && len(hMap) < xlsxStreamWriteSSDedupLimit {
			hMap[xlsxStreamWriteSITHash(it.plain)] = i
		}
	}
	b.diskMode = true
	b.diskFile = f
	b.diskPath = f.Name()
	b.diskBuf = bw
	b.items = nil
	b.index = nil
	b.hashIndex = hMap
	b.memBytes = 0
}

// addWithPhonetic 将纯文本字符串及可选注音读音文本加入写侧共享字符串表并返回零基索引
// 入参: s 纯文本字符串, phonetic 可选注音读音文本
// 返回: int 共享字符串零基索引
func (b *xlsxStreamWriteSST) addWithPhonetic(s, phonetic string) int {
	b.total++
	if !b.diskMode {
		key := "p:" + strconv.Itoa(len(s)) + ":" + s + ":" + phonetic
		if idx, ok := b.index[key]; ok {
			return b.baseOffset + idx
		}
		est := int64(len(s)+len(phonetic))*2 + 64
		spillThresh := xlsxStreamWriteSSMemLimitBytes
		if b.maxMemBytes > 0 && b.maxMemBytes < spillThresh {
			spillThresh = b.maxMemBytes
		}
		if !b.disableTempFiles && !b.spillFail && (b.uniqueCnt >= xlsxStreamWriteSSMemLimitItems || b.memBytes+est >= spillThresh) {
			b.spillToDisk()
		}
		if !b.diskMode {
			if b.maxMemBytes >= 0 {
				hardLimit := b.maxMemBytes
				if hardLimit == 0 {
					hardLimit = xlsxStreamWriteSSMemLimitBytes * 4
					if hardLimit <= 0 {
						hardLimit = 64 * 1024 * 1024
					}
				}
				if b.memBytes+est > hardLimit {
					if b.err == nil {
						b.err = fmt.Errorf("%w: stream sharedStrings memory limit exceeded", ErrLimitExceeded)
					}
					return b.baseOffset
				}
			}
			idx := b.uniqueCnt
			b.uniqueCnt++
			b.items = append(b.items, xlsxSSItem{plain: s, phonetic: phonetic})
			b.index[key] = idx
			b.memBytes += est
			return b.baseOffset + idx
		}
	}
	if phonetic == "" {
		hk := xlsxStreamWriteSITHash(s)
		if idx, ok := b.hashIndex[hk]; ok {
			return b.baseOffset + idx
		}
		idx := b.uniqueCnt
		b.uniqueCnt++
		b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], s, nil, "")
		if _, err := b.diskBuf.Write(b.encBuf); err != nil && b.err == nil {
			b.err = err
		}
		if len(b.hashIndex) < xlsxStreamWriteSSDedupLimit {
			if b.hashIndex == nil {
				b.hashIndex = make(map[[2]uint64]int)
			}
			b.hashIndex[hk] = idx
		}
		return b.baseOffset + idx
	}
	idx := b.uniqueCnt
	b.uniqueCnt++
	b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], s, nil, phonetic)
	if _, err := b.diskBuf.Write(b.encBuf); err != nil && b.err == nil {
		b.err = err
	}
	return b.baseOffset + idx
}

// addRichWithPhonetic 将富文本片段切片及可选注音读音文本加入写侧共享字符串表并返回零基索引
// 入参: runs 富文本片段切片, phonetic 可选注音读音文本
// 返回: int 共享字符串零基索引
func (b *xlsxStreamWriteSST) addRichWithPhonetic(runs []CellRichRun, phonetic string) int {
	b.total++
	if !b.diskMode {
		var kb strings.Builder
		kb.WriteString("r:")
		kb.WriteString(strconv.Itoa(len(runs)))
		kb.WriteByte(':')
		for _, r := range runs {
			kb.WriteString(strconv.Itoa(len(r.Text)))
			kb.WriteByte(':')
			kb.WriteString(r.Text)
			kb.WriteByte('\x00')
			kb.WriteString(r.FontFamily)
			kb.WriteByte('\x01')
			fs := r.FontSize
			if !isFiniteFloat(fs) || fs <= 0 {
				fs = 0
			}
			kb.WriteString(xlsxFormatFloatTrim(fs, 1))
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
			kb.WriteString(r.FontBaseline)
			if r.Color != nil {
				kb.WriteString(xlsxColorToARGBHex(*r.Color))
			}
			kb.WriteByte('\x02')
		}
		kb.WriteString(strconv.Itoa(len(phonetic)))
		kb.WriteByte(':')
		kb.WriteString(phonetic)
		key := kb.String()
		if idx, ok := b.index[key]; ok {
			return b.baseOffset + idx
		}
		est := int64(len(key))*2 + 128
		spillThresh := xlsxStreamWriteSSMemLimitBytes
		if b.maxMemBytes > 0 && b.maxMemBytes < spillThresh {
			spillThresh = b.maxMemBytes
		}
		if !b.disableTempFiles && !b.spillFail && (b.uniqueCnt >= xlsxStreamWriteSSMemLimitItems || b.memBytes+est >= spillThresh) {
			b.spillToDisk()
		}
		if !b.diskMode {
			if b.maxMemBytes >= 0 {
				hardLimit := b.maxMemBytes
				if hardLimit == 0 {
					hardLimit = xlsxStreamWriteSSMemLimitBytes * 4
					if hardLimit <= 0 {
						hardLimit = 64 * 1024 * 1024
					}
				}
				if b.memBytes+est > hardLimit {
					if b.err == nil {
						b.err = fmt.Errorf("%w: stream sharedStrings memory limit exceeded", ErrLimitExceeded)
					}
					return b.baseOffset
				}
			}
			idx := b.uniqueCnt
			b.uniqueCnt++
			b.items = append(b.items, xlsxSSItem{runs: xlsxCloneRichRuns(runs), phonetic: phonetic})
			b.index[key] = idx
			b.memBytes += est
			return b.baseOffset + idx
		}
	}
	idx := b.uniqueCnt
	b.uniqueCnt++
	b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], "", runs, phonetic)
	if _, err := b.diskBuf.Write(b.encBuf); err != nil && b.err == nil {
		b.err = err
	}
	return b.baseOffset + idx
}

// hasItems 判断写侧共享字符串表是否包含至少一条记录
// 返回: bool 是否非空
func (b *xlsxStreamWriteSST) hasItems() bool {
	return b != nil && b.uniqueCnt > 0
}

// writeXMLTo 将共享字符串表以真流式分块方式直接写出至目标io.Writer（磁盘溢盘模式下零整块内存峰值）
// 入参: w 目标输出流
// 返回: error 刷新、读取临时文件或写入错误
func (b *xlsxStreamWriteSST) writeXMLTo(w io.Writer) error {
	return b.writeMergedXMLTo(w, "", "", nil, nil, 0, 0, 0, xlsxNSMain)
}

// writeMergedXMLTo 将模板原有SST主体与写侧新增SST条目增量合并并以流式方式直接写出至目标io.Writer（兼容命名空间前缀并确保新条目插在<extLst>之前）
// 入参: w 目标输出流, origOpenTag 模板原<sst>开标签, origCloseTag 模板原</sst>闭标签, origBody 模板原<si>主体字节, origTail 模板原<extLst>尾部字节, origCount 模板原count计数, origUnique 模板原uniqueCount计数, reusedTotal 本次复用模板原条目次数, mainNS 主命名空间URI
// 返回: error 刷新、读取临时文件或写入错误
func (b *xlsxStreamWriteSST) writeMergedXMLTo(w io.Writer, origOpenTag, origCloseTag string, origBody, origTail []byte, origCount, origUnique, reusedTotal int, mainNS string) error {
	if b != nil && b.err != nil {
		return b.err
	}
	if mainNS == "" {
		mainNS = xlsxNSMain
	}
	bw := bufio.NewWriterSize(w, xlsxStreamBufSize)
	newTotal := 0
	newUnique := 0
	if b != nil {
		newTotal = b.total
		newUnique = b.uniqueCnt
	}
	totalCount := origCount + reusedTotal + newTotal
	totalUnique := origUnique + newUnique
	var hdr []byte
	hdr = append(hdr, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	sstPfx := ""
	if origOpenTag != "" {
		openTag := xlsxStreamSetTagAttr(origOpenTag, "count", strconv.Itoa(totalCount))
		openTag = xlsxStreamSetTagAttr(openTag, "uniqueCount", strconv.Itoa(totalUnique))
		sstPfx = xlsxStreamTagPrefix([]byte(origOpenTag))
		if sstPfx == "" && b != nil && b.uniqueCnt > 0 && !strings.Contains(openTag, " xmlns=") {
			openTag = xlsxStreamSetTagAttr(openTag, "xmlns", mainNS)
		}
		hdr = append(hdr, openTag...)
	} else {
		hdr = append(hdr, `<sst xmlns="`...)
		hdr = append(hdr, mainNS...)
		hdr = append(hdr, `" count="`...)
		hdr = strconv.AppendInt(hdr, int64(totalCount), 10)
		hdr = append(hdr, `" uniqueCount="`...)
		hdr = strconv.AppendInt(hdr, int64(totalUnique), 10)
		hdr = append(hdr, `">`...)
	}
	if _, err := bw.Write(hdr); err != nil {
		return err
	}
	if len(origBody) > 0 {
		if _, err := bw.Write(origBody); err != nil {
			return err
		}
	}
	if b != nil && b.uniqueCnt > 0 {
		if b.diskMode && b.diskFile != nil {
			if b.diskBuf != nil {
				if err := b.diskBuf.Flush(); err != nil {
					return err
				}
			}
			if _, err := b.diskFile.Seek(0, io.SeekStart); err != nil {
				return err
			}
			if sstPfx != "" {
				dbr := bufio.NewReaderSize(b.diskFile, xlsxStreamBufSize)
				for {
					chunk, rerr := dbr.ReadBytes('>')
					if len(chunk) > 0 {
						if _, werr := bw.Write(xlsxStreamPrefixXMLTags(chunk, sstPfx)); werr != nil {
							return werr
						}
					}
					if rerr != nil {
						if errors.Is(rerr, io.EOF) {
							break
						}
						return rerr
					}
				}
			} else {
				if _, err := io.Copy(bw, b.diskFile); err != nil {
					return err
				}
			}
		} else {
			var tmp []byte
			for _, it := range b.items {
				tmp = xlsxStreamEncodeSIXML(tmp[:0], it.plain, it.runs, it.phonetic)
				outItem := tmp
				if sstPfx != "" {
					outItem = xlsxStreamPrefixXMLTags(tmp, sstPfx)
				}
				if _, err := bw.Write(outItem); err != nil {
					return err
				}
			}
		}
	}
	if len(origTail) > 0 {
		if _, err := bw.Write(origTail); err != nil {
			return err
		}
	}
	closeTag := origCloseTag
	if closeTag == "" {
		closeTag = `</sst>`
	}
	if _, err := bw.WriteString(closeTag); err != nil {
		return err
	}
	return bw.Flush()
}

// close 关闭并清理写侧共享字符串临时磁盘文件与内存索引
// 返回: error 关闭或删除临时文件错误
func (b *xlsxStreamWriteSST) close() error {
	if b == nil {
		return nil
	}
	var firstErr error
	b.diskBuf = nil
	if b.diskFile != nil {
		if err := b.diskFile.Close(); err != nil {
			firstErr = err
		}
		b.diskFile = nil
	}
	if b.diskPath != "" {
		if err := os.Remove(b.diskPath); err != nil && !os.IsNotExist(err) && firstErr == nil {
			firstErr = err
		}
		b.diskPath = ""
	}
	b.items = nil
	b.index = nil
	b.hashIndex = nil
	b.encBuf = nil
	return firstErr
}

// allocMedia 经由媒体去重池分配媒体部件路径并在复用模板原有媒体时登记防孤儿清理集合
// 入参: data 媒体原始字节, format 媒体扩展名
// 返回: string 部件路径, string xl相对路径, string 子目录相对路径, string 扩展名, string MIME类型, bool 是否为新媒体
func (w *WorkbookStreamWriter) allocMedia(data []byte, format string) (string, string, string, string, string, bool) {
	mPath, relXL, relSub, ext, mime, isNew := w.mediaPool.alloc(data, format)
	if !isNew && mPath != "" && w.tplMode {
		if w.tplReusedMedia == nil {
			w.tplReusedMedia = make(map[string]bool)
		}
		w.tplReusedMedia[normalizeOPCPartName(mPath)] = true
	}
	return mPath, relXL, relSub, ext, mime, isNew
}

// fail 记录首次流式工作簿错误以维持错误粘性并阻断Close写出残缺包
// 入参: err 校验或IO错误
// 返回: error 原错误对象
func (w *WorkbookStreamWriter) fail(err error) error {
	if err == nil {
		return nil
	}
	if w != nil && w.err == nil {
		w.err = err
	}
	return err
}

// releaseTplReader 幂等释放模板流式写出器持有的源Reader读引用计数
func (w *WorkbookStreamWriter) releaseTplReader() {
	if w == nil || w.tplReader == nil {
		return
	}
	rd := w.tplReader
	w.tplReader = nil
	rd.releaseRead()
}

// maxValidStyleID 返回当前流式工作簿允许的最大有效cellXfs样式索引（兼容模板原有与新增样式）
// 返回: int 最大合法样式索引
func (w *WorkbookStreamWriter) maxValidStyleID() int {
	if w == nil || w.sb == nil {
		return 0
	}
	if w.tplMode && w.tplOrigXfCount > 0 {
		return w.tplOrigXfCount + len(w.sb.xfs) - 2
	}
	return len(w.sb.xfs) - 1
}

// allocPivotCacheID 分配在当前流式工作簿内全局唯一的透视表cacheId（兼容模板已有与新增透视缓存去重）
// 入参: preferred 期望复用的首选cacheId（<=0或冲突时自动分配新ID）
// 返回: int 唯一透视表cacheId
func (w *WorkbookStreamWriter) allocPivotCacheID(preferred int) int {
	if w.usedPivotCacheIDs == nil {
		w.usedPivotCacheIDs = make(map[int]bool)
	}
	if preferred > 0 && !w.usedPivotCacheIDs[preferred] {
		w.usedPivotCacheIDs[preferred] = true
		if preferred >= w.nextPivotCacheID {
			w.nextPivotCacheID = preferred + 1
		}
		return preferred
	}
	cid := w.nextPivotCacheID
	if cid <= 0 {
		cid = 1
	}
	for w.usedPivotCacheIDs[cid] {
		cid++
	}
	w.usedPivotCacheIDs[cid] = true
	w.nextPivotCacheID = cid + 1
	return cid
}

// mapStyleID 将内部样式构建器cellXfs索引映射为最终输出样式索引（模板原styles.xml缺失时不偏移）
// 入参: id 内部样式构建器索引
// 返回: int 最终cellXfs样式索引
func (w *WorkbookStreamWriter) mapStyleID(id int) int {
	if id <= 0 {
		return 0
	}
	if w.tplMode && w.tplOrigXfCount > 0 {
		return w.tplOrigXfCount + id - 1
	}
	return id
}

// dynamicArrayCMIndex 返回当前工作簿动态数组单元格应使用的1基cm元数据索引
// 返回: int 1基cm索引
func (w *WorkbookStreamWriter) dynamicArrayCMIndex() int {
	if w.tplMode && len(w.tplOrigMetaXML) > 0 {
		if w.tplOrigDACMIdx > 0 {
			return w.tplOrigDACMIdx
		}
		return w.tplOrigCMCount + 1
	}
	return 1
}

// NewStyle 预注册CellStyle并返回可复用的cellXfs样式索引，实现百万行零重复样式哈希（模板模式下自动偏移保留模板原索引）
// 入参: style 单元格样式定义
// 返回: int 预注册的cellXfs样式索引
func (w *WorkbookStreamWriter) NewStyle(style *CellStyle) int {
	if w == nil || w.closed || w.sb == nil || style == nil {
		return 0
	}
	return w.mapStyleID(w.sb.addStyle(style))
}

// SetTheme 设置流式工作簿自定义主题配置
// 入参: t 统一主题模型指针
func (w *WorkbookStreamWriter) SetTheme(t *Theme) {
	if w == nil || w.closed || w.opc == nil {
		return
	}
	w.theme = t
}

// SetCalcProperties 设置流式工作簿<calcPr>计算模式、重算与迭代收敛配置
// 入参: cp 工作簿计算属性
func (w *WorkbookStreamWriter) SetCalcProperties(cp WorkbookCalcProperties) {
	if w == nil || w.closed || w.opc == nil {
		return
	}
	c := cp
	w.calcProps = &c
}

// outMainNS 返回当前流式写出器应使用的电子表格主命名空间URI（Strict模板保持Strict URI）
// 返回: string 主命名空间URI
func (w *WorkbookStreamWriter) outMainNS() string {
	if w != nil && w.tplStrict {
		return "http://purl.oclc.org/ooxml/spreadsheetml/main"
	}
	return xlsxNSMain
}

// outRelNS 返回当前流式写出器应使用的关系命名空间URI（Strict模板保持Strict URI）
// 返回: string 关系命名空间URI
func (w *WorkbookStreamWriter) outRelNS() string {
	if w != nil && w.tplStrict {
		return "http://purl.oclc.org/ooxml/officeDocument/relationships"
	}
	return xlsxNSRels
}

// outRelType 将关系类型URI按当前流式写出器的Strict模式规范化
// 入参: relType 原始关系类型URI
// 返回: string 规范化后的关系类型URI
func (w *WorkbookStreamWriter) outRelType(relType string) string {
	if w != nil && w.tplStrict {
		return upgradeStrictRelType(relType)
	}
	return relType
}

// fail 记录快照写入I/O错误并清理残缺临时文件与内存计数
// 入参: err 底层写入或溢盘错误
// 返回: error 传入错误
func (s *xlsxStreamPartSnapshot) fail(err error) error {
	if s == nil {
		return err
	}
	if s.err == nil {
		s.err = err
	}
	if s.diskFile != nil {
		_ = s.diskFile.Close()
		s.diskFile = nil
	}
	if s.diskPath != "" {
		_ = os.Remove(s.diskPath)
		s.diskPath = ""
	}
	if s.wb != nil && len(s.mem) > 0 {
		s.wb.writtenPartMemBytes -= int64(len(s.mem))
		if s.wb.writtenPartMemBytes < 0 {
			s.wb.writtenPartMemBytes = 0
		}
	}
	s.mem = nil
	return s.err
}

// Write 将流式XML字节写入有界内存快照并在超限时自动溢盘至临时文件
// 入参: p 待追加字节切片
// 返回: int 写入字节数, error 写入或溢盘错误
func (s *xlsxStreamPartSnapshot) Write(p []byte) (int, error) {
	if s == nil || len(p) == 0 {
		return len(p), nil
	}
	if s.err != nil {
		return 0, s.err
	}
	if s.overflow {
		return len(p), nil
	}
	if s.diskFile != nil {
		n, err := s.diskFile.Write(p)
		s.size += int64(n)
		if err != nil {
			return n, s.fail(err)
		}
		if n != len(p) {
			return n, s.fail(io.ErrShortWrite)
		}
		return n, nil
	}
	need := int64(len(p))
	overPart := int64(len(s.mem))+need > xlsxStreamSnapPartMemLimit
	overTotal := s.wb != nil && s.wb.writtenPartMemBytes+need > xlsxStreamSnapTotalMemLimit
	if overPart || overTotal {
		if s.wb != nil && s.wb.cfg.disableTempFiles {
			if s.wb != nil && len(s.mem) > 0 {
				s.wb.writtenPartMemBytes -= int64(len(s.mem))
			}
			s.mem = nil
			s.overflow = true
			return len(p), nil
		}
		tmpDir := ""
		if s.wb != nil {
			tmpDir = s.wb.cfg.tempDir
		}
		f, err := createTempFile(tmpDir, "ooxgo-sheet-snap-*")
		if err != nil {
			if s.wb != nil {
				emitStreamWarning(s.wb.cfg.warning, "disklessFallback", fmt.Sprintf("temp file unavailable for sheet snapshot, falling back to overflow mode: %v", err))
				if len(s.mem) > 0 {
					s.wb.writtenPartMemBytes -= int64(len(s.mem))
					if s.wb.writtenPartMemBytes < 0 {
						s.wb.writtenPartMemBytes = 0
					}
				}
			}
			s.mem = nil
			s.overflow = true
			return len(p), nil
		}
		if len(s.mem) > 0 {
			if wn, werr := f.Write(s.mem); werr != nil || wn != len(s.mem) {
				_ = f.Close()
				_ = os.Remove(f.Name())
				if werr == nil {
					werr = io.ErrShortWrite
				}
				return 0, s.fail(werr)
			}
			if s.wb != nil {
				s.wb.writtenPartMemBytes -= int64(len(s.mem))
			}
			s.mem = nil
		}
		s.diskFile = f
		s.diskPath = f.Name()
		n, werr := f.Write(p)
		s.size += int64(n)
		if werr != nil {
			return n, s.fail(werr)
		}
		if n != len(p) {
			return n, s.fail(io.ErrShortWrite)
		}
		return n, nil
	}
	s.mem = append(s.mem, p...)
	s.size += need
	if s.wb != nil {
		s.wb.writtenPartMemBytes += need
	}
	return len(p), nil
}

// bytes 读取当前快照完整字节内容（支持内存与溢盘临时文件重复读取）
// 返回: []byte 完整快照字节切片, error 溢盘超限或磁盘读取错误
func (s *xlsxStreamPartSnapshot) bytes() ([]byte, error) {
	if s == nil {
		return nil, ErrPartNotFound
	}
	if s.err != nil {
		return nil, s.err
	}
	if s.overflow {
		return nil, fmt.Errorf("%w: stream sheet snapshot exceeds diskless memory limit", ErrLimitExceeded)
	}
	if s.diskFile != nil {
		if _, err := s.diskFile.Seek(0, io.SeekStart); err != nil {
			return nil, err
		}
		return io.ReadAll(s.diskFile)
	}
	return bytes.Clone(s.mem), nil
}

// close 关闭并删除当前快照关联的临时文件并释放内存计数
func (s *xlsxStreamPartSnapshot) close() {
	if s == nil {
		return
	}
	if s.diskFile != nil {
		_ = s.diskFile.Close()
		s.diskFile = nil
	}
	if s.diskPath != "" {
		_ = os.Remove(s.diskPath)
		s.diskPath = ""
	}
	if s.wb != nil && len(s.mem) > 0 {
		s.wb.writtenPartMemBytes -= int64(len(s.mem))
		if s.wb.writtenPartMemBytes < 0 {
			s.wb.writtenPartMemBytes = 0
		}
	}
	s.mem = nil
}

// Write 将数据先写入底层OPC部件再镜像写入快照存储并传播溢盘错误
// 入参: p 待写入字节切片
// 返回: int 写入字节数, error 写入错误
func (t *xlsxStreamTeeWriter) Write(p []byte) (int, error) {
	n, err := t.dst.Write(p)
	if n > 0 && t.snap != nil {
		if _, serr := t.snap.Write(p[:n]); serr != nil && err == nil {
			return n, serr
		}
	}
	return n, err
}

// addPartXML 向底层流式OPC写出XML部件，在Strict模板模式下自动转换Transitional命名空间为Strict URI
// 入参: partPath 部件路径, ct 内容类型, data XML字节切片
// 返回: error 写入错误
func (w *WorkbookStreamWriter) addPartXML(partPath, ct string, data []byte) error {
	if w != nil && w.tplStrict && isOPCXMLPart(partPath, ct) {
		data, _ = convertXMLPartToStrict(data, false)
	}
	if err := w.opc.AddPart(partPath, ct, data); err != nil {
		return err
	}
	return w.recordWrittenPart(partPath, ct, data)
}

// recordWrittenPart 为已写入OPC的工作表及附属可复制部件登记快照供后续DuplicateSheet读取
// 入参: partPath 部件路径, ct 内容类型, data 部件字节内容
// 返回: error 快照溢盘写入错误
func (w *WorkbookStreamWriter) recordWrittenPart(partPath, ct string, data []byte) error {
	if w == nil || !xlsxStreamShouldSnapshotPart(partPath, ct) {
		return nil
	}
	key := normalizeOPCPartName(partPath)
	if key == "" {
		return nil
	}
	if w.writtenParts == nil {
		w.writtenParts = make(map[string]*xlsxStreamPartSnapshot)
	}
	if prev, ok := w.writtenParts[key]; ok && prev != nil {
		prev.close()
	}
	snap := &xlsxStreamPartSnapshot{wb: w}
	if _, err := snap.Write(data); err != nil {
		w.writtenParts[key] = snap
		return err
	}
	w.writtenParts[key] = snap
	return nil
}

// cleanupWrittenParts 清理当前流式工作簿保存的全部工作表与附属部件临时快照文件
func (w *WorkbookStreamWriter) cleanupWrittenParts() {
	if w == nil {
		return
	}
	for k, snap := range w.writtenParts {
		if snap != nil {
			snap.close()
		}
		delete(w.writtenParts, k)
	}
	w.writtenPartMemBytes = 0
}

// resolveRealPartPath 按源部件路径解析目标关系路径并保留OPC包或当前流中的真实大小写路径
// 入参: basePart 源部件路径, target 相对或绝对关系目标
// 返回: string 保留真实大小写的规范部件路径
func (w *WorkbookStreamWriter) resolveRealPartPath(basePart, target string) string {
	resolved := xlsxStreamResolveCasePreservedTarget(basePart, target)
	if resolved == "" {
		return ""
	}
	low := normalizeOPCPartName(resolved)
	if w != nil && w.opc != nil && w.opc.partNames != nil {
		if canon, ok := w.opc.partNames[low]; ok && canon != "" {
			return canon
		}
	}
	if w != nil && w.tplPkg != nil {
		if canon := w.tplPkg.partOriginalName(resolved); canon != "" {
			return canon
		}
	}
	return resolved
}

// readPartForCopy 读取DuplicateSheet所需的源部件字节与内容类型，优先从当前输出快照读取并回退至原模板包
// 入参: canonPath 保留大小写的规范部件路径
// 返回: []byte 部件字节内容, string 部件内容类型, error 查找或读取错误
func (w *WorkbookStreamWriter) readPartForCopy(canonPath string) ([]byte, string, error) {
	low := normalizeOPCPartName(canonPath)
	if low == "" {
		return nil, "", ErrPartNotFound
	}
	if w.writtenParts != nil {
		if snap, ok := w.writtenParts[low]; ok && snap != nil {
			b, err := snap.bytes()
			if err != nil {
				return nil, "", err
			}
			ct := ""
			if w.opc != nil && w.opc.overrideIdx != nil {
				if idx, ok2 := w.opc.overrideIdx[low]; ok2 && idx >= 0 && idx < len(w.opc.overrides) {
					ct = w.opc.overrides[idx].contentType
				}
			}
			return b, ct, nil
		}
	}
	if w.tplPkg != nil {
		b, err := w.tplPkg.readPart(canonPath)
		if err != nil {
			return nil, "", err
		}
		return b, w.tplPkg.contentType(canonPath), nil
	}
	return nil, "", ErrPartNotFound
}

// partRelsForCopy 返回DuplicateSheet所需的源部件关系列表，已显式替换或写入OPC的部件严格采用当前关系不回退模板旧关系
// 入参: canonPath 保留大小写的规范部件路径
// 返回: []opcRel 按顺序排列的关系条目切片
func (w *WorkbookStreamWriter) partRelsForCopy(canonPath string) []opcRel {
	low := normalizeOPCPartName(canonPath)
	if low == "" {
		return nil
	}
	if w.opc != nil && w.opc.partRels != nil {
		if key, ok := w.opc.partRelCanon[low]; ok {
			if rels := w.opc.partRels[key]; len(rels) > 0 {
				return append([]opcRel(nil), rels...)
			}
		}
		if rels := w.opc.partRels[cleanOPCPartPath(canonPath)]; len(rels) > 0 {
			return append([]opcRel(nil), rels...)
		}
	}
	replaced := w.tplReplacedParts[low] || (w.writtenParts != nil && w.writtenParts[low] != nil) || (w.opc != nil && w.opc.partNames != nil && w.opc.partNames[low] != "")
	if replaced {
		return nil
	}
	if w.tplPkg != nil {
		if prels, err := w.tplPkg.relsFor(canonPath); err == nil && len(prels) > 0 {
			ids := xlsxSortedRelIDs(prels)
			out := make([]opcRel, 0, len(ids))
			for _, rid := range ids {
				out = append(out, prels[rid])
			}
			return out
		}
	}
	return nil
}

// markTemplatePartReused 标记模板包共享部件及其传递依赖为被复制表复用，防止删除源表时被孤儿清理误删
// 入参: canonPath 模板包内共享部件路径
func (w *WorkbookStreamWriter) markTemplatePartReused(canonPath string) {
	if w == nil || !w.tplMode || w.tplPkg == nil || canonPath == "" {
		return
	}
	if w.tplReusedMedia == nil {
		w.tplReusedMedia = make(map[string]bool)
	}
	queue := []string{canonPath}
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		low := normalizeOPCPartName(cur)
		if low == "" || w.tplReusedMedia[low] || !w.tplPkg.hasPart(cur) {
			continue
		}
		w.tplReusedMedia[low] = true
		if rels, err := w.tplPkg.relsFor(cur); err == nil {
			for _, rid := range xlsxSortedRelIDs(rels) {
				rel := rels[rid]
				if strings.EqualFold(rel.TargetMode, "External") {
					continue
				}
				if tgt := w.resolveRealPartPath(cur, rel.Target); tgt != "" {
					queue = append(queue, tgt)
				}
			}
		}
	}
}

// allocStreamCommentGUID 分配在当前流式工作簿内全局唯一的对话式批注大括号GUID
// 返回: string 全局唯一GUID字符串
func (w *WorkbookStreamWriter) allocStreamCommentGUID() string {
	if w.usedCommentGUIDs == nil {
		w.usedCommentGUIDs = make(map[string]bool)
	}
	for {
		w.nextCommentGUIDSeq++
		cand := fmt.Sprintf("{%08X-C0DE-4000-8000-%012X}", uint32(w.nextCommentGUIDSeq), uint64(w.nextCommentGUIDSeq))
		if !w.usedCommentGUIDs[cand] {
			w.usedCommentGUIDs[cand] = true
			return cand
		}
	}
}

// ensureCopyUniqueNamesLoaded 懒加载工作簿已有结构化表格、透视表、切片器、日程表与查询表名称以保障DuplicateSheet重命名全局唯一
func (w *WorkbookStreamWriter) ensureCopyUniqueNamesLoaded() {
	if w.usedTableNames == nil {
		w.usedTableNames = make(map[string]bool)
	}
	if w.usedPivotNames == nil {
		w.usedPivotNames = make(map[string]bool)
	}
	if w.usedSlicerNames == nil {
		w.usedSlicerNames = make(map[string]bool)
	}
	if w.usedTimelineNames == nil {
		w.usedTimelineNames = make(map[string]bool)
	}
	if w.usedQueryTableNames == nil {
		w.usedQueryTableNames = make(map[string]bool)
	}
	recordPartNames := func(part string, raw []byte) {
		low := normalizeOPCPartName(part)
		switch {
		case strings.HasPrefix(low, "xl/tables/"):
			if n := xlsxStreamScanXMLFirstAttr(raw, "table", "name"); n != "" {
				w.usedTableNames[strings.ToLower(n)] = true
			}
			if dn := xlsxStreamScanXMLFirstAttr(raw, "table", "displayName"); dn != "" {
				w.usedTableNames[strings.ToLower(dn)] = true
			}
		case strings.HasPrefix(low, "xl/pivottables/"):
			if n := xlsxStreamScanXMLFirstAttr(raw, "pivotTableDefinition", "name"); n != "" {
				w.usedPivotNames[strings.ToLower(n)] = true
			}
		case strings.HasPrefix(low, "xl/slicers/"):
			sc := newXMLScanner(raw)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("slicer") {
					if n := decodeXString(sc.attrValue("name")); n != "" {
						w.usedSlicerNames[strings.ToLower(n)] = true
					}
				}
			}
		case strings.HasPrefix(low, "xl/timelines/"):
			sc := newXMLScanner(raw)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("timeline") {
					if n := decodeXString(sc.attrValue("name")); n != "" {
						w.usedTimelineNames[strings.ToLower(n)] = true
					}
				}
			}
		case strings.HasPrefix(low, "xl/querytables/"):
			if n := xlsxStreamScanXMLFirstAttr(raw, "queryTable", "name"); n != "" {
				w.usedQueryTableNames[strings.ToLower(n)] = true
			}
		}
	}
	if !w.copyNamesLoaded {
		w.copyNamesLoaded = true
		if w.tplPkg != nil {
			for _, p := range w.tplPkg.listParts() {
				low := normalizeOPCPartName(p)
				if strings.HasPrefix(low, "xl/tables/") || strings.HasPrefix(low, "xl/pivottables/") || strings.HasPrefix(low, "xl/slicers/") || strings.HasPrefix(low, "xl/timelines/") || strings.HasPrefix(low, "xl/querytables/") {
					if raw, err := w.tplPkg.readPart(p); err == nil && len(raw) > 0 {
						recordPartNames(p, raw)
					}
				}
			}
		}
	}
	for low, snap := range w.writtenParts {
		if snap != nil && (strings.HasPrefix(low, "xl/tables/") || strings.HasPrefix(low, "xl/pivottables/") || strings.HasPrefix(low, "xl/slicers/") || strings.HasPrefix(low, "xl/timelines/") || strings.HasPrefix(low, "xl/querytables/")) {
			if raw, err := snap.bytes(); err == nil && len(raw) > 0 {
				recordPartNames(low, raw)
			}
		}
	}
}

// cloneCopySubPart 递归克隆工作表独占子部件、分配唯一编号与名称并按新目录精确重算保留大小写的子关系目标
// 入参: srcPart 源部件保留大小写路径, srcRelType 指向源部件的关系类型, visited 本次DuplicateSheet内旧路径到新路径去重映射, slicerRename 切片器名称重映射表, timelineRename 日程表名称重映射表
// 返回: string 克隆生成的新部件路径（缺失时为空）, error 读取或写出错误
func (w *WorkbookStreamWriter) cloneCopySubPart(srcPart, srcRelType string, visited map[string]string, slicerRename, timelineRename map[string]string) (string, error) {
	lowSrc := normalizeOPCPartName(srcPart)
	if lowSrc == "" {
		return "", nil
	}
	if existing, ok := visited[lowSrc]; ok {
		return existing, nil
	}
	subRaw, origCT, err := w.readPartForCopy(srcPart)
	if err != nil {
		if errors.Is(err, ErrPartNotFound) {
			return "", nil
		}
		return "", err
	}
	var newSub, subCT string
	isXMLWrite := true
	switch {
	case matchRelType(srcRelType, relTypeComments):
		id := w.nextCommentID
		w.nextCommentID++
		newSub = "xl/comments" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTComments
	case matchRelType(srcRelType, xlsxRelThreadedComments):
		id := w.nextThreadedCommentID
		w.nextThreadedCommentID++
		newSub = "xl/threadedComments/threadedComment" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTThreadedComments
		subRaw = xlsxStreamRewriteThreadedCommentsGUIDs(subRaw, w.allocStreamCommentGUID)
	case matchRelType(srcRelType, relTypeVMLDrawing):
		id := w.nextVMLID
		w.nextVMLID++
		newSub = "xl/drawings/vmlDrawing" + strconv.Itoa(id) + ".vml"
		subCT = ""
		isXMLWrite = false
		w.opc.SetDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
	case matchRelType(srcRelType, relTypeDrawing) || matchRelType(srcRelType, xlsxRelDrawing):
		id := w.nextDrawingID
		w.nextDrawingID++
		newSub = "xl/drawings/drawing" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTDrawing
		subRaw = xlsxStreamRemapDrawingControlNames(subRaw, slicerRename, timelineRename)
	case matchRelType(srcRelType, chartRelTypeUserShapes):
		id := w.nextDrawingID
		w.nextDrawingID++
		newSub = "xl/drawings/drawing" + strconv.Itoa(id) + ".xml"
		subCT = origCT
		if subCT == "" {
			subCT = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"
		}
	case matchRelType(srcRelType, relTypeChart):
		id := w.nextChartID
		w.nextChartID++
		newSub = "xl/charts/chart" + strconv.Itoa(id) + ".xml"
		subCT = chartContentType
	case matchRelType(srcRelType, relTypeChartEx):
		id := w.nextChartExID
		w.nextChartExID++
		newSub = "xl/charts/chartEx" + strconv.Itoa(id) + ".xml"
		subCT = chartExContentType
	case matchRelType(srcRelType, chartRelTypeStyle):
		id := w.nextChartStyleID
		w.nextChartStyleID++
		newSub = "xl/charts/style" + strconv.Itoa(id) + ".xml"
		subCT = chartStyleContentType
	case matchRelType(srcRelType, chartRelTypeColorStyle):
		id := w.nextChartStyleID
		w.nextChartStyleID++
		newSub = "xl/charts/colors" + strconv.Itoa(id) + ".xml"
		subCT = chartColorStyleContentType
	case matchRelType(srcRelType, relTypeTable):
		id := w.nextTableID
		w.nextTableID++
		newSub = "xl/tables/table" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTTable
		oldName := xlsxStreamScanXMLFirstAttr(subRaw, "table", "name")
		if oldName == "" {
			oldName = xlsxStreamScanXMLFirstAttr(subRaw, "table", "displayName")
		}
		newName := xlsxStreamEnsureDistinctUniqueName(oldName, "Table", w.usedTableNames)
		encName := encodeXString(newName)
		subRaw = xlsxStreamPatchXMLTagAttrsByLocal(subRaw, "table", map[string]string{
			"id":          strconv.Itoa(id),
			"name":        encName,
			"displayName": encName,
		}, true)
	case matchRelType(srcRelType, xlsxRelPivotTable):
		id := w.nextPivotID
		w.nextPivotID++
		newSub = "xl/pivotTables/pivotTable" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTPivotTable
		oldName := xlsxStreamScanXMLFirstAttr(subRaw, "pivotTableDefinition", "name")
		newName := xlsxStreamEnsureDistinctUniqueName(oldName, "PivotTable", w.usedPivotNames)
		subRaw = xlsxStreamPatchXMLTagAttrsByLocal(subRaw, "pivotTableDefinition", map[string]string{
			"name": encodeXString(newName),
		}, true)
	case matchRelType(srcRelType, xlsxRelSlicer):
		id := w.nextSlicerID
		w.nextSlicerID++
		newSub = "xl/slicers/slicer" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTSlicer
		var ren map[string]string
		subRaw, ren = xlsxStreamRenameSlicerOrTimelineXML(subRaw, "slicer", func(old string) string {
			return xlsxStreamEnsureDistinctUniqueName(old, "Slicer", w.usedSlicerNames)
		})
		for k, v := range ren {
			slicerRename[k] = v
		}
	case matchRelType(srcRelType, xlsxRelTimeline):
		id := w.nextTimelineID
		w.nextTimelineID++
		newSub = "xl/timelines/timeline" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTTimeline
		var ren map[string]string
		subRaw, ren = xlsxStreamRenameSlicerOrTimelineXML(subRaw, "timeline", func(old string) string {
			return xlsxStreamEnsureDistinctUniqueName(old, "Timeline", w.usedTimelineNames)
		})
		for k, v := range ren {
			timelineRename[k] = v
		}
	case matchRelType(srcRelType, xlsxRelCtrlProp):
		id := w.nextCtrlPropID
		w.nextCtrlPropID++
		newSub = "xl/ctrlProps/ctrlProp" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTCtrlProp
	case matchRelType(srcRelType, xlsxRelQueryTable):
		id := w.nextQueryTableID
		w.nextQueryTableID++
		newSub = "xl/queryTables/queryTable" + strconv.Itoa(id) + ".xml"
		subCT = xlsxCTQueryTable
		oldName := xlsxStreamScanXMLFirstAttr(subRaw, "queryTable", "name")
		newName := xlsxStreamEnsureDistinctUniqueName(oldName, "QueryTable", w.usedQueryTableNames)
		subRaw = xlsxStreamPatchXMLTagAttrsByLocal(subRaw, "queryTable", map[string]string{
			"name": encodeXString(newName),
		}, true)
	case matchRelType(srcRelType, xlsxRelControl):
		id := w.nextActiveXID
		w.nextActiveXID++
		if strings.HasSuffix(lowSrc, ".bin") {
			newSub = "xl/activeX/activeX" + strconv.Itoa(id) + ".bin"
			subCT = origCT
			if subCT == "" {
				subCT = xlsxCTActiveXBin
			}
			isXMLWrite = false
		} else {
			newSub = "xl/activeX/activeX" + strconv.Itoa(id) + ".xml"
			subCT = origCT
			if subCT == "" {
				subCT = xlsxCTActiveX
			}
		}
	default:
		if strings.Contains(strings.ToLower(srcRelType), "printersettings") || strings.Contains(lowSrc, "/printersettings/") {
			if w.cfg.stripPrinterSettings {
				return "", nil
			}
			id := w.nextPrinterSettingsID
			w.nextPrinterSettingsID++
			ext := path.Ext(srcPart)
			if ext == "" {
				ext = ".bin"
			}
			newSub = "xl/printerSettings/printerSettings" + strconv.Itoa(id) + ext
			subCT = origCT
			isXMLWrite = false
		} else if strings.Contains(strings.ToLower(srcRelType), "activexcontrolbinary") || strings.HasSuffix(lowSrc, ".bin") {
			id := w.nextActiveXID
			w.nextActiveXID++
			newSub = "xl/activeX/activeX" + strconv.Itoa(id) + ".bin"
			subCT = origCT
			if subCT == "" {
				subCT = xlsxCTActiveXBin
			}
			isXMLWrite = false
		} else {
			return "", nil
		}
	}
	visited[lowSrc] = newSub
	if isXMLWrite {
		if err := w.addPartXML(newSub, subCT, subRaw); err != nil {
			return "", err
		}
	} else {
		if err := w.opc.AddPart(newSub, subCT, subRaw); err != nil {
			return "", err
		}
		if err := w.recordWrittenPart(newSub, subCT, subRaw); err != nil {
			return "", err
		}
	}
	subRels := w.partRelsForCopy(srcPart)
	for _, srel := range subRels {
		if w.tplPkg != nil && isOPCSignatureRel(w.tplPkg, srcPart, srel) {
			continue
		}
		if w.cfg.stripMacros && w.tplPkg != nil && isOPCMacroRel(w.tplPkg, srcPart, srel) {
			continue
		}
		if strings.EqualFold(srel.TargetMode, "External") {
			w.opc.AddPartRel(newSub, srel.ID, srel.Type, srel.Target, srel.TargetMode)
			continue
		}
		subReal := w.resolveRealPartPath(srcPart, srel.Target)
		if subReal == "" {
			continue
		}
		needCloneChild := xlsxStreamIsExclusiveSheetRelType(srel.Type, subReal) || strings.Contains(strings.ToLower(srel.Type), "activexcontrolbinary")
		if needCloneChild {
			clonedChild, cerr := w.cloneCopySubPart(subReal, srel.Type, visited, slicerRename, timelineRename)
			if cerr != nil {
				return "", cerr
			}
			if clonedChild != "" {
				w.opc.AddPartRel(newSub, srel.ID, srel.Type, xlsxRelPathBetween(path.Dir(newSub), clonedChild), "")
			}
			continue
		}
		w.markTemplatePartReused(subReal)
		w.opc.AddPartRel(newSub, srel.ID, srel.Type, xlsxRelPathBetween(path.Dir(newSub), subReal), "")
	}
	return newSub, nil
}

// SetView 设置流式工作簿<workbookView>窗口几何与滚动条/页签栏显示开关并同步ActiveSheet
// 入参: v 工作簿视图配置
func (w *WorkbookStreamWriter) SetView(v WorkbookView) {
	if w == nil || w.closed || w.opc == nil {
		return
	}
	c := v
	if c.ActiveTab > 0 && !w.hasActiveSheet {
		w.activeSheet = c.ActiveTab
		w.hasActiveSheet = true
	} else if w.hasActiveSheet {
		c.ActiveTab = w.activeSheet
	}
	w.view = &c
}

// SetCodeName 设置流式工作簿VBA代码名（workbookPr codeName）
// 入参: name VBA代码名
func (w *WorkbookStreamWriter) SetCodeName(name string) {
	if w == nil || w.closed || w.opc == nil {
		return
	}
	w.codeName = strings.TrimSpace(name)
}

// ensureCheckboxStyleID 为指定样式索引分配或复用附带Office 365原生复选框标记的样式索引
// 入参: baseStyleID 基础cellXfs样式索引
// 返回: int 带复选框标记的cellXfs样式索引
func (w *WorkbookStreamWriter) ensureCheckboxStyleID(baseStyleID int) int {
	if baseStyleID < 0 {
		baseStyleID = 0
	}
	if cached, ok := w.checkboxStyleCache[baseStyleID]; ok {
		return cached
	}
	var newID int
	if w.tplMode && w.tplOrigXfCount > 0 {
		if baseStyleID == 0 {
			newID = w.mapStyleID(w.sb.addStyleWithCheckbox(nil, true))
		} else if baseStyleID < w.tplOrigXfCount {
			var baseSt *CellStyle
			if w.tplStyles != nil {
				baseSt, _ = w.tplStyles.styleAt(baseStyleID)
			}
			newID = w.mapStyleID(w.sb.addStyleWithCheckbox(baseSt, true))
		} else {
			sbIdx := baseStyleID - w.tplOrigXfCount + 1
			var xk xlsxXfKey
			if sbIdx > 0 && sbIdx < len(w.sb.xfs) {
				xk = w.sb.xfs[sbIdx]
			}
			xk.isCheckbox = true
			w.sb.hasCheckbox = true
			var id int
			if existing, ok := w.sb.xfIndex[xk]; ok {
				id = existing
			} else {
				id = len(w.sb.xfs)
				w.sb.xfs = append(w.sb.xfs, xk)
				w.sb.xfIndex[xk] = id
			}
			newID = w.mapStyleID(id)
		}
		w.checkboxStyleCache[baseStyleID] = newID
		return newID
	}
	var xk xlsxXfKey
	if baseStyleID > 0 && baseStyleID < len(w.sb.xfs) {
		xk = w.sb.xfs[baseStyleID]
	}
	xk.isCheckbox = true
	w.sb.hasCheckbox = true
	if existing, ok := w.sb.xfIndex[xk]; ok {
		newID = existing
	} else {
		newID = len(w.sb.xfs)
		w.sb.xfs = append(w.sb.xfs, xk)
		w.sb.xfIndex[xk] = newID
	}
	w.checkboxStyleCache[baseStyleID] = newID
	return newID
}

// ensurePerson 为流式对话式批注作者分配或复用唯一PersonID（跨表大小写不敏感查重防GUID碰撞）
// 入参: author 作者显示名, pid 已有PersonID（可为空）
// 返回: string 归属的PersonID
func (w *WorkbookStreamWriter) ensurePerson(author, pid string) string {
	if w.personSeenUpper == nil {
		w.personSeenUpper = make(map[string]bool)
	}
	if w.personSeenID == nil {
		w.personSeenID = make(map[string]bool)
	}
	if w.personIDByAuthor == nil {
		w.personIDByAuthor = make(map[string]string)
	}
	if pid != "" {
		upper := strings.ToUpper(pid)
		if !w.personSeenUpper[upper] {
			w.personSeenID[pid] = true
			w.personSeenUpper[upper] = true
			dn := author
			if dn == "" {
				dn = "User"
			}
			w.allPersons = append(w.allPersons, WorkbookPerson{ID: pid, DisplayName: dn, ProviderID: "None"})
			if author != "" {
				if _, exists := w.personIDByAuthor[author]; !exists {
					w.personIDByAuthor[author] = pid
				}
			}
		}
		return pid
	}
	if author == "" {
		author = "User"
	}
	if existing, ok := w.personIDByAuthor[author]; ok {
		return existing
	}
	seq := len(w.allPersons)
	var newID string
	for {
		seq++
		cand := "{10000000-0000-0000-0000-" + xlsxFormatPad12(seq) + "}"
		upper := strings.ToUpper(cand)
		if !w.personSeenUpper[upper] {
			w.personSeenUpper[upper] = true
			w.personSeenID[cand] = true
			newID = cand
			break
		}
	}
	w.personIDByAuthor[author] = newID
	w.allPersons = append(w.allPersons, WorkbookPerson{ID: newID, DisplayName: author, ProviderID: "None"})
	return newID
}

// patchBufLimit 返回模板流式修补单行与头部扫描允许的最大字节预算（<=0表示不设限）
// 返回: int64 最大字节预算
func (w *WorkbookStreamWriter) patchBufLimit() int64 {
	if w != nil && w.cfg.maxMemoryBytes > 0 {
		return w.cfg.maxMemoryBytes
	}
	return 0
}

// registerCellImage 分配单元格内嵌图片媒体路径与Office 365 richData或WPS cellimages索引（支持按ID与摘要去重防冲突），并将媒体字节交由Flush延后写入ZIP
// 入参: ci 单元格内嵌图片指针
// 返回: int Office365的1基vm索引(非WPS时>0), string WPS模式的ID字符串(WPS模式时非空), xlsxStreamPendingCellImage 待写出媒体条目
func (w *WorkbookStreamWriter) registerCellImage(ci *CellImage) (int, string, xlsxStreamPendingCellImage) {
	if ci == nil || len(ci.Data) == 0 {
		return 0, "", xlsxStreamPendingCellImage{}
	}
	if ci.WPSMode {
		sum := sha256.Sum256(ci.Data)
		wantID := strings.TrimSpace(ci.ID)
		var imgID string
		needWrite := false
		if wantID != "" {
			pairKey := wantID + "\x00" + string(sum[:])
			if mapped, ok := w.wpsPairID[pairKey]; ok {
				imgID = mapped
			} else if prevHash, exists := w.wpsHashByID[wantID]; !exists {
				imgID = wantID
				w.wpsHashByID[imgID] = sum
				w.wpsPairID[pairKey] = imgID
				needWrite = true
			} else if prevHash == sum {
				imgID = wantID
				w.wpsPairID[pairKey] = imgID
			} else {
				for seq := 1; ; seq++ {
					cand := wantID + "_" + strconv.Itoa(seq)
					if _, used := w.wpsHashByID[cand]; !used {
						imgID = cand
						break
					}
				}
				w.wpsHashByID[imgID] = sum
				w.wpsPairID[pairKey] = imgID
				needWrite = true
			}
		} else if existing, ok := w.wpsAnonByHash[sum]; ok {
			imgID = existing
		} else {
			for seq := len(w.wpsItems) + 1; ; seq++ {
				cand := "ID_" + xlsxFormatPad12(seq)
				if _, used := w.wpsHashByID[cand]; !used {
					imgID = cand
					break
				}
			}
			w.wpsHashByID[imgID] = sum
			w.wpsAnonByHash[sum] = imgID
			needWrite = true
		}
		if !needWrite {
			return 0, imgID, xlsxStreamPendingCellImage{}
		}
		mPath, relXL, _, ext, mime, isNew := w.allocMedia(ci.Data, ci.Format)
		var pending xlsxStreamPendingCellImage
		if isNew {
			pending = xlsxStreamPendingCellImage{
				path: mPath,
				ext:  ext,
				mime: mime,
				data: append([]byte(nil), ci.Data...),
			}
		}
		w.wpsItems = append(w.wpsItems, xlsxWPSCellImageWriteItem{
			id:          imgID,
			mediaTarget: relXL,
			alt:         ci.Alt,
		})
		return 0, imgID, pending
	}
	mPath, _, relSub, ext, mime, isNew := w.allocMedia(ci.Data, ci.Format)
	var pending xlsxStreamPendingCellImage
	if isNew {
		pending = xlsxStreamPendingCellImage{
			path: mPath,
			ext:  ext,
			mime: mime,
			data: append([]byte(nil), ci.Data...),
		}
	}
	richKey := relSub + "\x00" + ci.Alt
	if vm, ok := w.richItemIdx[richKey]; ok {
		return vm, "", pending
	}
	w.richItems = append(w.richItems, xlsxRichImageWriteItem{
		mediaTarget: relSub,
		alt:         ci.Alt,
	})
	vm := w.tplOrigVMCount + len(w.richItems)
	w.richItemIdx[richKey] = vm
	return vm, "", pending
}

// SetDate1904 设置流式工作簿是否启用1904日期历法
// 入参: enable 是否启用1904日期历法
func (w *WorkbookStreamWriter) SetDate1904(enable bool) {
	if w == nil || w.closed || w.opc == nil {
		return
	}
	w.date1904 = enable
}

// SetActiveSheet 设置流式工作簿默认激活的0基工作表索引
// 入参: idx 默认激活的0基工作表索引
func (w *WorkbookStreamWriter) SetActiveSheet(idx int) {
	if w == nil || w.closed || w.opc == nil {
		return
	}
	if idx < 0 {
		idx = 0
	}
	w.activeSheet = idx
	w.hasActiveSheet = true
	if w.view != nil {
		w.view.ActiveTab = idx
	}
}

// AddDefinedName 向流式工作簿追加命名常量或命名区域定义
// 入参: dn 命名常量或命名区域定义
func (w *WorkbookStreamWriter) AddDefinedName(dn DefinedName) {
	if w == nil || w.closed || w.opc == nil || strings.TrimSpace(dn.Name) == "" {
		return
	}
	w.definedNames = append(w.definedNames, dn)
}

// SetProtection 设置流式工作簿结构与窗口保护配置（明文Password自动派生SHA-512保护哈希；已关闭返回os.ErrClosed并置位错误粘性）
// 入参: prot 工作簿保护配置
// 返回: error 空写出器、已关闭、口令哈希派生或粘性错误
func (w *WorkbookStreamWriter) SetProtection(prot WorkbookProtection) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed || w.opc == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	clear(cp.Password)
	cp.Password = nil
	if err != nil {
		return w.fail(err)
	}
	cp.Hash = ph
	w.protection = &cp
	return nil
}

// SetFileSharing 设置流式工作簿只读推荐与修改保护口令配置
// 入参: fs 工作簿共享与修改保护配置
// 返回: error 空写出器、已关闭、口令哈希派生或粘性错误
func (w *WorkbookStreamWriter) SetFileSharing(fs WorkbookFileSharing) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed || w.opc == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	cp := fs
	cp.Password = bytes.Clone(fs.Password)
	ph, err := xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(fs.Hash))
	clear(cp.Password)
	cp.Password = nil
	if err != nil {
		return w.fail(err)
	}
	cp.Hash = ph
	w.fileSharing = &cp
	return nil
}

// uniqueSheetName 为新创建的流式工作表生成合法且不与已有工作表重复的名称
// 入参: name 原始工作表名称, idx 工作表0基序号
// 返回: string 规范化且不重复的工作表名称
func (w *WorkbookStreamWriter) uniqueSheetName(name string, idx int) string {
	base := xlsxSanitizeSheetName(name, idx)
	used := make(map[string]bool, len(w.sheets))
	for _, s := range w.sheets {
		used[strings.ToLower(s.name)] = true
	}
	cand := base
	for seq := 2; used[strings.ToLower(cand)]; seq++ {
		suffix := strconv.Itoa(seq)
		runes := []rune(base)
		if len(runes)+len(suffix) > 31 {
			runes = runes[:31-len(suffix)]
		}
		cand = string(runes) + suffix
	}
	return cand
}

// defaultDateStyleID 按需惰性注册并缓存默认日期或日期时间格式样式索引
// 入参: withTime 是否包含时分秒部分
// 返回: int 默认日期或日期时间样式索引
func (w *WorkbookStreamWriter) defaultDateStyleID(withTime bool) int {
	if withTime {
		if w.dateTimeStyleID < 0 {
			w.dateTimeStyleID = w.sb.addStyle(&CellStyle{NumberFormat: "yyyy-mm-dd hh:mm:ss"})
		}
		return w.dateTimeStyleID
	}
	if w.dateStyleID < 0 {
		w.dateStyleID = w.sb.addStyle(&CellStyle{NumberFormat: "yyyy-mm-dd"})
	}
	return w.dateStyleID
}

// ensureDateStyleID 在保留自定义样式属性前提下为非日期格式样式自动附加日期数字格式并缓存复用（兼容模板原生与新增样式）
// 入参: styleID 原样式索引, withTime 是否包含时分秒部分
// 返回: int 包含有效日期数字格式的样式索引
func (w *WorkbookStreamWriter) ensureDateStyleID(styleID int, withTime bool) int {
	if styleID <= 0 {
		return w.mapStyleID(w.defaultDateStyleID(withTime))
	}
	cacheKey := int64(styleID) << 1
	if withTime {
		cacheKey |= 1
	}
	if cached, ok := w.dateCustomStyleCache[cacheKey]; ok {
		return cached
	}
	dateFmt := "yyyy-mm-dd"
	if withTime {
		dateFmt = "yyyy-mm-dd hh:mm:ss"
	}
	if w.tplMode && w.tplOrigXfCount > 0 {
		if styleID < w.tplOrigXfCount {
			if w.tplStyles != nil {
				st, nfID := w.tplStyles.styleAt(styleID)
				code := ""
				if st != nil {
					code = st.NumberFormat
				}
				if xlsxIsDateFormat(nfID, code) {
					w.dateCustomStyleCache[cacheKey] = styleID
					return styleID
				}
				var cloned CellStyle
				if st != nil {
					cloned = *st
				}
				cloned.NumberFormat = dateFmt
				cloned.NumberFormatID = 0
				newID := w.mapStyleID(w.sb.addStyle(&cloned))
				w.dateCustomStyleCache[cacheKey] = newID
				return newID
			}
			newID := w.mapStyleID(w.defaultDateStyleID(withTime))
			w.dateCustomStyleCache[cacheKey] = newID
			return newID
		}
		sbIdx := styleID - w.tplOrigXfCount + 1
		if sbIdx <= 0 || sbIdx >= len(w.sb.xfs) {
			newID := w.mapStyleID(w.defaultDateStyleID(withTime))
			w.dateCustomStyleCache[cacheKey] = newID
			return newID
		}
		xf := w.sb.xfs[sbIdx]
		code := ""
		if xf.numFmtID >= xlsxCustomNumFmtStart {
			for _, cf := range w.sb.customFmts {
				if cf.id == xf.numFmtID {
					code = cf.code
					break
				}
			}
		}
		if xlsxIsDateFormat(xf.numFmtID, code) {
			w.dateCustomStyleCache[cacheKey] = styleID
			return styleID
		}
		xf.numFmtID = w.sb.addNumFmt(dateFmt)
		var id int
		if existing, ok := w.sb.xfIndex[xf]; ok {
			id = existing
		} else {
			id = len(w.sb.xfs)
			w.sb.xfs = append(w.sb.xfs, xf)
			w.sb.xfIndex[xf] = id
		}
		newID := w.mapStyleID(id)
		w.dateCustomStyleCache[cacheKey] = newID
		return newID
	}
	if styleID >= len(w.sb.xfs) {
		return w.defaultDateStyleID(withTime)
	}
	xf := w.sb.xfs[styleID]
	code := ""
	if xf.numFmtID >= xlsxCustomNumFmtStart {
		for _, cf := range w.sb.customFmts {
			if cf.id == xf.numFmtID {
				code = cf.code
				break
			}
		}
	}
	if xlsxIsDateFormat(xf.numFmtID, code) {
		w.dateCustomStyleCache[cacheKey] = styleID
		return styleID
	}
	xf.numFmtID = w.sb.addNumFmt(dateFmt)
	var newID int
	if existing, ok := w.sb.xfIndex[xf]; ok {
		newID = existing
	} else {
		newID = len(w.sb.xfs)
		w.sb.xfs = append(w.sb.xfs, xf)
		w.sb.xfIndex[xf] = newID
	}
	w.dateCustomStyleCache[cacheKey] = newID
	return newID
}

// ensureWriteSST 惰性初始化写侧共享字符串构建器并在模板模式下对齐原有SST唯一条目偏移
// 返回: *xlsxStreamWriteSST 写侧共享字符串构建器
func (w *WorkbookStreamWriter) ensureWriteSST() *xlsxStreamWriteSST {
	if w.ss == nil {
		w.ss = xlsxNewStreamWriteSSTWithConfig(w.cfg.tempDir, w.cfg.disableTempFiles, w.cfg.maxMemoryBytes)
		if w.tplMode && w.tplOrigSSTUnique > 0 {
			w.ss.baseOffset = w.tplOrigSSTUnique
		}
	}
	return w.ss
}

// addSharedString 惰性初始化写侧共享字符串构建器并登记去重纯文本条目（模板模式优先复用模板原SST索引，超阈值自动溢盘）
// 入参: s 待登记纯文本
// 返回: int 共享字符串零基索引
func (w *WorkbookStreamWriter) addSharedString(s string) int {
	return w.addSharedStringWithPhonetic(s, "")
}

// addSharedStringWithPhonetic 登记纯文本及可选注音读音文本至共享字符串表并返回零基索引
// 入参: s 待登记纯文本, phonetic 可选注音读音文本
// 返回: int 共享字符串零基索引
func (w *WorkbookStreamWriter) addSharedStringWithPhonetic(s, phonetic string) int {
	if w.tplMode && phonetic == "" && w.tplSSTPlainIndex != nil {
		if idx, ok := w.tplSSTPlainIndex[s]; ok {
			w.tplSSTReusedTotal++
			return idx
		}
	}
	return w.ensureWriteSST().addWithPhonetic(s, phonetic)
}

// addSharedRichWithPhonetic 登记富文本片段切片及可选注音读音文本至共享字符串表并返回零基索引
// 入参: runs 富文本片段切片, phonetic 可选注音读音文本
// 返回: int 共享字符串零基索引
func (w *WorkbookStreamWriter) addSharedRichWithPhonetic(runs []CellRichRun, phonetic string) int {
	return w.ensureWriteSST().addRichWithPhonetic(runs, phonetic)
}

// ReplaceSheet 在模板流式写表模式下按名称定位已有工作表并开启流式覆写器（保留模板内其他封面、公式表、图表与宏，支持增量复用模板SST）
// 入参: name 模板中已存在的工作表名称, opts 流式工作表配置选项
// 返回: *SheetStreamWriter 目标工作表流式写出器, error 状态、未找到或创建部件错误
func (w *WorkbookStreamWriter) ReplaceSheet(name string, opts ...SheetStreamOption) (*SheetStreamWriter, error) {
	if w == nil || w.closed || w.opc == nil || w.sb == nil {
		return nil, os.ErrClosed
	}
	if w.err != nil {
		return nil, w.err
	}
	if !w.tplMode {
		return w.NewSheet(name, opts...)
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			w.err = err
			return nil, err
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			w.err = err
			return nil, err
		}
	}
	targetIdx := -1
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, name) {
			targetIdx = i
			break
		}
	}
	if targetIdx < 0 {
		return nil, w.fail(fmt.Errorf("%w: sheet %q", ErrNotFound, name))
	}
	rec := &w.sheets[targetIdx]
	if rec.replaced {
		return nil, w.fail(fmt.Errorf("%w: sheet %q already replaced in stream writer", ErrInvalidReference, name))
	}
	if rec.partPath == "" || rec.isChartSheet {
		return nil, w.fail(fmt.Errorf("%w: cannot stream-replace chart sheet %q", ErrUnsupportedFormat, name))
	}
	var scfg xlsxStreamSheetConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&scfg)
		}
	}
	if scfg.protErr != nil {
		return nil, w.fail(scfg.protErr)
	}
	ps := DefaultSheetPageSetup()
	if scfg.pageSetup != nil {
		ps = xlsxNormalizePageSetup(*scfg.pageSetup)
	}
	rec.replaced = true
	rec.pageSetup = ps
	if scfg.hasHidden {
		rec.hidden = scfg.hidden
		rec.veryHidden = scfg.veryHidden
		if rec.origSheetID > 0 {
			stVal := ""
			if scfg.veryHidden {
				stVal = "veryHidden"
			} else if scfg.hidden {
				stVal = "hidden"
			}
			w.tplSheetStates[rec.origSheetID] = stVal
		}
	}
	w.tplReplacedParts[normalizeOPCPartName(rec.partPath)] = true
	sw := &SheetStreamWriter{
		wb:        w,
		sheetIdx:  targetIdx,
		sheetPart: rec.partPath,
		cfg:       scfg,
		pageSetup: ps,
		dimension: scfg.dimension,
		rowBuf:    make([]byte, 0, xlsxStreamRowInitCap),
		lastRow:   -1,
		nextRID:   1,
	}
	w.curSheet = sw
	return sw, nil
}

// NewSheet 自动封闭前一张流式工作表并开启新的工作表流式写出器（模板模式下若同名则自动覆写对应模板表并支持增量复用模板SST）
// 入参: name 新工作表名称, opts 流式工作表配置选项
// 返回: *SheetStreamWriter 工作表流式写出器, error 关闭、刷写或创建部件错误
func (w *WorkbookStreamWriter) NewSheet(name string, opts ...SheetStreamOption) (*SheetStreamWriter, error) {
	if w == nil || w.closed || w.opc == nil || w.sb == nil {
		return nil, os.ErrClosed
	}
	if w.err != nil {
		return nil, w.err
	}
	if w.tplMode {
		for i := range w.sheets {
			if strings.EqualFold(w.sheets[i].name, name) && !w.sheets[i].replaced && !w.sheets[i].isChartSheet {
				return w.ReplaceSheet(name, opts...)
			}
		}
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			w.err = err
			return nil, err
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			w.err = err
			return nil, err
		}
	}
	var scfg xlsxStreamSheetConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&scfg)
		}
	}
	if scfg.protErr != nil {
		return nil, w.fail(scfg.protErr)
	}
	ps := DefaultSheetPageSetup()
	if scfg.pageSetup != nil {
		ps = xlsxNormalizePageSetup(*scfg.pageSetup)
	}
	idx := len(w.sheets)
	safeName := w.uniqueSheetName(name, idx)
	var sheetPart, relTarget, relID string
	var sheetID int
	if w.tplMode {
		fID := w.tplNextSheetFileID
		w.tplNextSheetFileID++
		sheetID = w.tplNextSheetID
		w.tplNextSheetID++
		relID = "rId" + strconv.Itoa(w.tplNextWBRID)
		w.tplNextWBRID++
		sheetPart = "xl/worksheets/sheet" + strconv.Itoa(fID) + ".xml"
		relTarget = "worksheets/sheet" + strconv.Itoa(fID) + ".xml"
	} else {
		fID := w.nextSheetFileID
		w.nextSheetFileID++
		sheetID = idx + 1
		relID = "rId" + strconv.Itoa(idx+1)
		sheetPart = "xl/worksheets/sheet" + strconv.Itoa(fID) + ".xml"
		relTarget = "worksheets/sheet" + strconv.Itoa(fID) + ".xml"
	}
	rec := xlsxStreamSheetRecord{
		name:        safeName,
		partPath:    sheetPart,
		relTarget:   relTarget,
		origRID:     relID,
		origSheetID: sheetID,
		replaced:    true,
		hidden:      scfg.hidden,
		veryHidden:  scfg.veryHidden,
		pageSetup:   ps,
	}
	w.sheets = append(w.sheets, rec)
	if w.tplMode {
		w.tplAddedSheets = append(w.tplAddedSheets, rec)
		w.tplReplacedParts[normalizeOPCPartName(sheetPart)] = true
	}
	sw := &SheetStreamWriter{
		wb:        w,
		sheetIdx:  idx,
		sheetPart: sheetPart,
		cfg:       scfg,
		pageSetup: ps,
		dimension: scfg.dimension,
		rowBuf:    make([]byte, 0, xlsxStreamRowInitCap),
		lastRow:   -1,
		nextRID:   1,
	}
	w.curSheet = sw
	return sw, nil
}

// DeleteSheet 从流式工作簿目录中删除指定名称的工作表（禁止删空全部表，自动同步activeTab与LocalSheetID，删刚建活跃表时不先Flush写脏包）
// 入参: name 待删除工作表名称
// 返回: error 空参数、已关闭、未找到、仅剩单表或错误状态
func (w *WorkbookStreamWriter) DeleteSheet(name string) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed || w.opc == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	idx := -1
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, name) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return w.fail(fmt.Errorf("%w: sheet %q", ErrNotFound, name))
	}
	if len(w.sheets) <= 1 {
		return fmt.Errorf("%w: cannot delete the last remaining sheet %q", ErrInvalidArgument, name)
	}
	rec := w.sheets[idx]
	if rec.writtenToOPC || (w.curSheet != nil && w.curSheet.sheetPart == rec.partPath && w.curSheet.headerWritten) {
		return fmt.Errorf("%w: sheet %q already written to stream", ErrInvalidArgument, name)
	}
	if w.curSheet != nil && w.curSheet.sheetPart == rec.partPath {
		if w.curSheet.sheetIdx == w.activeSheet {
			w.tabSelectedWritten = false
		}
		w.curSheet.closed = true
		w.curSheet.flushed = true
		w.curSheet.rowBuf = nil
		w.curSheet.bw = nil
		if w.curSheet.snap != nil {
			w.curSheet.snap.close()
			w.curSheet.snap = nil
		}
		w.curSheet = nil
	}
	if w.curPatcher != nil && w.curPatcher.sheetPart == rec.partPath {
		w.curPatcher.closed = true
		w.curPatcher.flushed = true
		w.curPatcher.overrides = nil
		w.curPatcher.appends = nil
		if w.curPatcher.materializedSnap != nil {
			w.curPatcher.materializedSnap.close()
			w.curPatcher.materializedSnap = nil
		}
		w.curPatcher.materializedRels = nil
		if w.curPatcher.cellWriter != nil {
			w.curPatcher.cellWriter.hyperlinks = nil
			w.curPatcher.cellWriter.pendingCellImages = nil
		}
		w.curPatcher = nil
		delete(w.tplPatchedParts, normalizeOPCPartName(rec.partPath))
	}
	if len(w.pendingPatchers) > 0 {
		keptPP := w.pendingPatchers[:0]
		for _, pp := range w.pendingPatchers {
			if pp.sheetPart == rec.partPath {
				pp.closed = true
				pp.flushed = true
				pp.overrides = nil
				pp.appends = nil
				if pp.materializedSnap != nil {
					pp.materializedSnap.close()
					pp.materializedSnap = nil
				}
				pp.materializedRels = nil
				if pp.cellWriter != nil {
					pp.cellWriter.hyperlinks = nil
					pp.cellWriter.pendingCellImages = nil
				}
				delete(w.tplPatchedParts, normalizeOPCPartName(rec.partPath))
				continue
			}
			if pp.sheetIdx > idx {
				pp.sheetIdx--
				if pp.cellWriter != nil {
					pp.cellWriter.sheetIdx--
				}
			}
			keptPP = append(keptPP, pp)
		}
		w.pendingPatchers = keptPP
	}
	if w.tplMode {
		normPart := normalizeOPCPartName(rec.partPath)
		delete(w.tplReplacedParts, normPart)
		delete(w.tplPatchedParts, normPart)
		if rec.partPath != "" {
			w.tplDeletedParts[normPart] = true
		}
		if rec.origSheetID > 0 {
			w.tplDeletedSheetIDs[rec.origSheetID] = true
			delete(w.tplRenamedSheets, rec.origSheetID)
			delete(w.tplSheetStates, rec.origSheetID)
		}
		if rec.origRID != "" {
			w.tplDeletedWBRIDs[rec.origRID] = true
		}
		if len(w.tplAddedSheets) > 0 {
			keptAdded := w.tplAddedSheets[:0]
			for _, as := range w.tplAddedSheets {
				if as.partPath != rec.partPath && as.origSheetID != rec.origSheetID {
					keptAdded = append(keptAdded, as)
				}
			}
			w.tplAddedSheets = keptAdded
		}
	}
	w.sheets = append(w.sheets[:idx], w.sheets[idx+1:]...)
	if w.curSheet != nil && w.curSheet.sheetIdx > idx {
		w.curSheet.sheetIdx--
	}
	if w.curPatcher != nil && w.curPatcher.sheetIdx > idx {
		w.curPatcher.sheetIdx--
		if w.curPatcher.cellWriter != nil {
			w.curPatcher.cellWriter.sheetIdx--
		}
	}
	if len(w.definedNames) > 0 {
		kept := w.definedNames[:0]
		for _, dn := range w.definedNames {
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
		w.definedNames = kept
	}
	if w.activeSheet > idx {
		w.activeSheet--
	} else if w.activeSheet >= len(w.sheets) {
		w.activeSheet = len(w.sheets) - 1
	}
	w.hasActiveSheet = true
	return nil
}

// RenameSheet 重命名流式工作簿中的已有工作表（校验名称合法性与重名冲突，模板模式同步补丁workbook.xml）
// 入参: oldName 原工作表名称, newName 新工作表名称
// 返回: error 空参数、已关闭、未找到或名称非法冲突错误
func (w *WorkbookStreamWriter) RenameSheet(oldName, newName string) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed || w.opc == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	trimmed := strings.TrimSpace(newName)
	if trimmed == "" {
		return w.fail(fmt.Errorf("%w: empty sheet name", ErrInvalidArgument))
	}
	idx := -1
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, oldName) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return w.fail(fmt.Errorf("%w: sheet %q", ErrNotFound, oldName))
	}
	cleanName := xlsxSanitizeSheetName(trimmed, idx)
	for i := range w.sheets {
		if i != idx && strings.EqualFold(w.sheets[i].name, cleanName) {
			return w.fail(fmt.Errorf("%w: duplicate sheet name %q", ErrInvalidArgument, cleanName))
		}
	}
	prevName := w.sheets[idx].name
	w.sheets[idx].name = cleanName
	for di := range w.definedNames {
		if w.definedNames[di].Formula != "" {
			w.definedNames[di].Formula = xlsxRenameSheetInFormula(w.definedNames[di].Formula, prevName, cleanName)
		}
	}
	if w.tplMode {
		w.tplRenamePairs = append(w.tplRenamePairs, [2]string{prevName, cleanName})
		sid := w.sheets[idx].origSheetID
		if sid > 0 {
			w.tplRenamedSheets[sid] = cleanName
		}
		for ai := range w.tplAddedSheets {
			if w.tplAddedSheets[ai].origSheetID == sid {
				w.tplAddedSheets[ai].name = cleanName
				break
			}
		}
	}
	return nil
}

// DuplicateSheet 克隆指定名称的源工作表（支持模板原表、已修补表、已替换表与流式新建表），独立克隆全部独占子部件并保留路径大小写
// 入参: srcName 源工作表名称, dstName 目标新工作表名称
// 返回: error 参数无效、已关闭、未找到、重名冲突或读写错误
func (w *WorkbookStreamWriter) DuplicateSheet(srcName, dstName string) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed || w.opc == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			w.err = err
			return err
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			w.err = err
			return err
		}
	}
	trimmed := strings.TrimSpace(dstName)
	if trimmed == "" {
		return w.fail(fmt.Errorf("%w: empty destination sheet name", ErrInvalidArgument))
	}
	srcIdx := -1
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, srcName) {
			srcIdx = i
			break
		}
	}
	if srcIdx < 0 {
		return w.fail(fmt.Errorf("%w: sheet %q", ErrNotFound, srcName))
	}
	cleanName := xlsxSanitizeSheetName(trimmed, len(w.sheets))
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, cleanName) {
			return w.fail(fmt.Errorf("%w: duplicate sheet name %q", ErrInvalidArgument, cleanName))
		}
	}
	srcRec := w.sheets[srcIdx]
	srcNorm := normalizeOPCPartName(srcRec.partPath)
	var raw []byte
	var srcRels []opcRel
	var pendingPP *SheetStreamPatcher
	for _, pp := range w.pendingPatchers {
		if pp != nil && normalizeOPCPartName(pp.sheetPart) == srcNorm {
			pendingPP = pp
			break
		}
	}
	if pendingPP != nil {
		if err := pendingPP.materializeSnapshot(); err != nil {
			return w.fail(err)
		}
		var bErr error
		raw, bErr = pendingPP.materializedSnap.bytes()
		if bErr != nil {
			return w.fail(bErr)
		}
		srcRels = append([]opcRel(nil), pendingPP.materializedRels...)
	} else {
		var rErr error
		raw, _, rErr = w.readPartForCopy(srcRec.partPath)
		if rErr != nil {
			return w.fail(rErr)
		}
		srcRels = w.partRelsForCopy(srcRec.partPath)
	}
	var dstPart, dstRelTarget, relID, ct string
	var sheetID int
	if srcRec.isChartSheet {
		if w.tplMode {
			fID := w.tplNextChartSheetID
			w.tplNextChartSheetID++
			dstPart = fmt.Sprintf("xl/chartsheets/sheet%d.xml", fID)
			dstRelTarget = fmt.Sprintf("chartsheets/sheet%d.xml", fID)
			sheetID = w.tplNextSheetID
			w.tplNextSheetID++
			relID = "rId" + strconv.Itoa(w.tplNextWBRID)
			w.tplNextWBRID++
		} else {
			fID := w.nextChartSheetFileID
			w.nextChartSheetFileID++
			dstPart = fmt.Sprintf("xl/chartsheets/sheet%d.xml", fID)
			dstRelTarget = fmt.Sprintf("chartsheets/sheet%d.xml", fID)
			sheetID = len(w.sheets) + 1
			relID = "rId" + strconv.Itoa(len(w.sheets)+1)
		}
		ct = xlsxCTChartsheet
	} else {
		if w.tplMode {
			fID := w.tplNextSheetFileID
			w.tplNextSheetFileID++
			dstPart = fmt.Sprintf("xl/worksheets/sheet%d.xml", fID)
			dstRelTarget = fmt.Sprintf("worksheets/sheet%d.xml", fID)
			sheetID = w.tplNextSheetID
			w.tplNextSheetID++
			relID = "rId" + strconv.Itoa(w.tplNextWBRID)
			w.tplNextWBRID++
		} else {
			fID := w.nextSheetFileID
			w.nextSheetFileID++
			dstPart = fmt.Sprintf("xl/worksheets/sheet%d.xml", fID)
			dstRelTarget = fmt.Sprintf("worksheets/sheet%d.xml", fID)
			sheetID = len(w.sheets) + 1
			relID = "rId" + strconv.Itoa(len(w.sheets)+1)
		}
		ct = xlsxCTWorksheet
		raw = xlsxStreamPatchSheetViewTabSelected(raw, false)
	}
	w.ensureCopyUniqueNamesLoaded()
	visited := make(map[string]string)
	slicerRename := make(map[string]string)
	timelineRename := make(map[string]string)
	droppedTableRIDs := make(map[string]bool)
	orderedRels := make([]opcRel, 0, len(srcRels))
	var deferredDrawRels []opcRel
	for _, rel := range srcRels {
		if matchRelType(rel.Type, relTypeDrawing) || matchRelType(rel.Type, xlsxRelDrawing) {
			deferredDrawRels = append(deferredDrawRels, rel)
			continue
		}
		orderedRels = append(orderedRels, rel)
	}
	orderedRels = append(orderedRels, deferredDrawRels...)
	for _, rel := range orderedRels {
		if w.tplPkg != nil && isOPCSignatureRel(w.tplPkg, srcRec.partPath, rel) {
			continue
		}
		if w.cfg.stripMacros && w.tplPkg != nil && isOPCMacroRel(w.tplPkg, srcRec.partPath, rel) {
			continue
		}
		if strings.EqualFold(rel.TargetMode, "External") {
			w.opc.AddPartRel(dstPart, rel.ID, rel.Type, rel.Target, rel.TargetMode)
			continue
		}
		realTarget := w.resolveRealPartPath(srcRec.partPath, rel.Target)
		if realTarget == "" {
			if matchRelType(rel.Type, relTypeTable) {
				droppedTableRIDs[rel.ID] = true
			}
			continue
		}
		if xlsxStreamIsExclusiveSheetRelType(rel.Type, realTarget) {
			clonedPart, cerr := w.cloneCopySubPart(realTarget, rel.Type, visited, slicerRename, timelineRename)
			if cerr != nil {
				return w.fail(cerr)
			}
			if clonedPart == "" {
				if matchRelType(rel.Type, relTypeTable) {
					droppedTableRIDs[rel.ID] = true
				}
				continue
			}
			w.opc.AddPartRel(dstPart, rel.ID, rel.Type, xlsxRelPathBetween(path.Dir(dstPart), clonedPart), "")
			continue
		}
		w.markTemplatePartReused(realTarget)
		w.opc.AddPartRel(dstPart, rel.ID, rel.Type, xlsxRelPathBetween(path.Dir(dstPart), realTarget), "")
	}
	if len(droppedTableRIDs) > 0 && !srcRec.isChartSheet {
		raw = xlsxStreamFilterTablePartsXML(raw, droppedTableRIDs)
	}
	if err := w.addPartXML(dstPart, ct, raw); err != nil {
		return w.fail(err)
	}
	rec := xlsxStreamSheetRecord{
		name:         cleanName,
		partPath:     dstPart,
		relTarget:    dstRelTarget,
		origRID:      relID,
		origSheetID:  sheetID,
		replaced:     true,
		writtenToOPC: true,
		isChartSheet: srcRec.isChartSheet,
		hidden:       srcRec.hidden,
		veryHidden:   srcRec.veryHidden,
		pageSetup:    srcRec.pageSetup,
	}
	w.sheets = append(w.sheets, rec)
	if w.tplMode {
		w.tplAddedSheets = append(w.tplAddedSheets, rec)
		w.tplReplacedParts[normalizeOPCPartName(dstPart)] = true
	}
	return nil
}

// WriteSheet 将内存Sheet对象的列属性、行数据、样式、合并格、批注、验证、条件格式、结构化表格、图表与图形直接流式写出为工作表
// 入参: sheet 待流式写出的内存工作表指针
// 返回: error 空参数、已关闭或写出错误
func (w *WorkbookStreamWriter) WriteSheet(sheet *Sheet) error {
	if w == nil || sheet == nil {
		return fmt.Errorf("%w: workbook stream writer or sheet", ErrNilArgument)
	}
	if w.closed || w.opc == nil || w.sb == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	if sheet.IsChartSheet {
		var ch Chart
		for _, sc := range sheet.Charts {
			if sc.Chart != nil {
				ch = *sc.Chart
				break
			}
		}
		if len(ch.Series) == 0 && len(ch.RawXML) == 0 {
			return w.fail(fmt.Errorf("%w: chart sheet %q has no chart", ErrInvalidArgument, sheet.Name))
		}
		if err := w.WriteChartSheet(sheet.Name, ch); err != nil {
			return err
		}
		if len(w.sheets) > 0 && (sheet.Hidden || sheet.VeryHidden) {
			w.sheets[len(w.sheets)-1].hidden = sheet.Hidden
			w.sheets[len(w.sheets)-1].veryHidden = sheet.VeryHidden
			if w.tplMode && len(w.tplAddedSheets) > 0 {
				w.tplAddedSheets[len(w.tplAddedSheets)-1].hidden = sheet.Hidden
				w.tplAddedSheets[len(w.tplAddedSheets)-1].veryHidden = sheet.VeryHidden
			}
		}
		return nil
	}
	var opts []SheetStreamOption
	opts = append(opts, WithSheetStreamPageSetup(sheet.PageSetup))
	if sheet.View.ShowRowColHeaders != nil || sheet.View.ShowZeros != nil || sheet.View.ShowFormulas || sheet.View.ShowOutlineSymbols != nil || sheet.View.RTL || sheet.View.ZoomScale != 0 || sheet.View.ViewMode != "" || sheet.View.ActiveCell != "" || sheet.View.Selection != "" {
		opts = append(opts, WithSheetStreamView(sheet.View))
	}
	if sheet.Pane != nil {
		opts = append(opts, WithSheetStreamSplitPane(*sheet.Pane))
	}
	if sheet.Protection != nil {
		opts = append(opts, WithSheetStreamProtection(*sheet.Protection))
	}
	if sheet.TabColor != nil {
		opts = append(opts, WithSheetStreamTabColor(*sheet.TabColor))
	}
	if sheet.AutoFilter != nil {
		opts = append(opts, WithSheetStreamAutoFilterSpec(*sheet.AutoFilter))
	}
	if sheet.Hidden || sheet.VeryHidden {
		opts = append(opts, WithSheetStreamHidden(sheet.Hidden, sheet.VeryHidden))
	}
	sw, err := w.NewSheet(sheet.Name, opts...)
	if err != nil {
		return err
	}
	if sheet.OutlineSummaryBelow != nil || sheet.OutlineSummaryRight != nil {
		below := sheet.OutlineSummaryBelow == nil || *sheet.OutlineSummaryBelow
		right := sheet.OutlineSummaryRight == nil || *sheet.OutlineSummaryRight
		if err := sw.SetOutlineSummary(below, right); err != nil {
			return err
		}
	}
	if sheet.DefaultColWidth > 0 {
		if err := sw.SetDefaultColWidthPt(sheet.DefaultColWidth); err != nil {
			return err
		}
	}
	if sheet.DefaultRowHeight > 0 {
		if err := sw.SetDefaultRowHeightPt(sheet.DefaultRowHeight); err != nil {
			return err
		}
	}
	styleCache := make(map[*CellStyle]int)
	regStyle := func(st *CellStyle) int {
		if st == nil {
			return 0
		}
		if id, ok := styleCache[st]; ok {
			return id
		}
		id := w.NewStyle(st)
		styleCache[st] = id
		return id
	}
	for _, rm := range sheet.colRangeMetas {
		if rm.hasWidth && rm.widthPt > 0 {
			if err := sw.SetColWidthPt(rm.minCol, rm.maxCol, rm.widthPt); err != nil {
				return err
			}
		}
		if rm.hidden {
			if err := sw.SetColHidden(rm.minCol, rm.maxCol, true); err != nil {
				return err
			}
		}
		if rm.outline > 0 {
			if err := sw.SetColOutlineLevel(rm.minCol, rm.maxCol, rm.outline); err != nil {
				return err
			}
		}
		if rm.collapsed {
			if err := sw.SetColCollapsed(rm.minCol, rm.maxCol, true); err != nil {
				return err
			}
		}
	}
	for _, sr := range sheet.colStyleRanges {
		if sr.style != nil {
			if sid := regStyle(sr.style); sid > 0 {
				if err := sw.SetColStyle(sr.minCol, sr.maxCol, sid); err != nil {
					return err
				}
			}
		}
	}
	if len(sheet.ColWidths) > 0 {
		cols := make([]int, 0, len(sheet.ColWidths))
		for c := range sheet.ColWidths {
			cols = append(cols, c)
		}
		sort.Ints(cols)
		for _, c := range cols {
			if wPt := sheet.ColWidths[c]; wPt > 0 {
				if err := sw.SetColWidthPt(c, c, wPt); err != nil {
					return err
				}
			}
		}
	}
	if len(sheet.ColStyles) > 0 {
		cols := make([]int, 0, len(sheet.ColStyles))
		for c := range sheet.ColStyles {
			cols = append(cols, c)
		}
		sort.Ints(cols)
		for _, c := range cols {
			if sid := regStyle(sheet.ColStyles[c]); sid > 0 {
				if err := sw.SetColStyle(c, c, sid); err != nil {
					return err
				}
			}
		}
	}
	if len(sheet.HiddenCols) > 0 {
		cols := make([]int, 0, len(sheet.HiddenCols))
		for c, h := range sheet.HiddenCols {
			if h {
				cols = append(cols, c)
			}
		}
		sort.Ints(cols)
		for _, c := range cols {
			if err := sw.SetColHidden(c, c, true); err != nil {
				return err
			}
		}
	}
	if len(sheet.ColOutlineLevels) > 0 {
		cols := make([]int, 0, len(sheet.ColOutlineLevels))
		for c, ol := range sheet.ColOutlineLevels {
			if ol > 0 {
				cols = append(cols, c)
			}
		}
		sort.Ints(cols)
		for _, c := range cols {
			if err := sw.SetColOutlineLevel(c, c, sheet.ColOutlineLevels[c]); err != nil {
				return err
			}
		}
	}
	if len(sheet.CollapsedCols) > 0 {
		cols := make([]int, 0, len(sheet.CollapsedCols))
		for c, cl := range sheet.CollapsedCols {
			if cl {
				cols = append(cols, c)
			}
		}
		sort.Ints(cols)
		for _, c := range cols {
			if err := sw.SetColCollapsed(c, c, true); err != nil {
				return err
			}
		}
	}
	rowSet := make(map[int]struct{}, len(sheet.Rows)+len(sheet.RowHeights))
	for r := range sheet.Rows {
		if r >= 0 {
			rowSet[r] = struct{}{}
		}
	}
	for r := range sheet.RowHeights {
		if r >= 0 {
			rowSet[r] = struct{}{}
		}
	}
	for r, h := range sheet.HiddenRows {
		if r >= 0 && h {
			rowSet[r] = struct{}{}
		}
	}
	for r, st := range sheet.RowStyles {
		if r >= 0 && st != nil {
			rowSet[r] = struct{}{}
		}
	}
	for r, ol := range sheet.RowOutlineLevels {
		if r >= 0 && ol > 0 {
			rowSet[r] = struct{}{}
		}
	}
	for r, cl := range sheet.CollapsedRows {
		if r >= 0 && cl {
			rowSet[r] = struct{}{}
		}
	}
	rowKeys := make([]int, 0, len(rowSet))
	for r := range rowSet {
		rowKeys = append(rowKeys, r)
	}
	sort.Ints(rowKeys)
	for _, r := range rowKeys {
		var ro SheetStreamRowOptions
		if h, ok := sheet.RowHeights[r]; ok && h > 0 {
			ro.HeightPt = h
			ro.CustomHeight = true
		}
		if sheet.HiddenRows[r] {
			ro.Hidden = true
		}
		if sheet.CollapsedRows[r] {
			ro.Collapsed = true
		}
		if ol := sheet.RowOutlineLevels[r]; ol > 0 {
			ro.OutlineLevel = ol
		}
		if rst := sheet.RowStyles[r]; rst != nil {
			ro.StyleID = regStyle(rst)
		}
		srcCols := sheet.Rows[r]
		var sparse map[int]SheetStreamCell
		if len(srcCols) > 0 {
			sparse = make(map[int]SheetStreamCell, len(srcCols))
			srcColKeys := make([]int, 0, len(srcCols))
			for c := range srcCols {
				if c >= 0 {
					srcColKeys = append(srcColKeys, c)
				}
			}
			sort.Ints(srcColKeys)
			for _, c := range srcColKeys {
				cell := srcCols[c]
				sc := SheetStreamCell{
					Formula:            cell.Formula,
					FormulaType:        cell.FormulaType,
					FormulaRef:         cell.FormulaRef,
					FormulaSharedIndex: cell.FormulaSharedIndex,
					DataTable2D:        cell.DataTable2D,
					DataTableRow:       cell.DataTableRow,
					DataTableR1:        cell.DataTableR1,
					DataTableR2:        cell.DataTableR2,
					DataTableDel1:      cell.DataTableDel1,
					DataTableDel2:      cell.DataTableDel2,
					DynamicArray:       cell.DynamicArray,
					StyleID:            regStyle(cell.Style),
					RichText:           xlsxCloneRichRuns(cell.RichText),
					Phonetic:           cell.Phonetic,
					IsCheckbox:         cell.IsCheckbox,
					LinkURI:            cell.LinkURI,
					LinkLocation:       cell.LinkLocation,
					LinkTooltip:        cell.LinkTooltip,
				}
				if cell.Image != nil {
					imgCopy := *cell.Image
					imgCopy.Data = bytes.Clone(cell.Image.Data)
					sc.Image = &imgCopy
				}
				switch cell.Type {
				case CellString:
					if len(cell.RichText) == 0 {
						if cell.Raw != "" {
							sc.Value = cell.Raw
						} else {
							sc.Value = cell.Text
						}
					}
				case CellNumber:
					if fv, perr := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); perr == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
						sc.Value = fv
					} else if cell.Text != "" {
						sc.Value = cell.Text
					}
				case CellDate:
					if fv, perr := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); perr == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
						sc.Value = xlsxStreamDateSerial(fv)
					} else if cell.Text != "" {
						sc.Value = cell.Text
					}
				case CellBool:
					sc.Value = cell.Raw == "1" || strings.EqualFold(cell.Text, "TRUE")
				case CellError:
					ev := cell.Raw
					if ev == "" {
						ev = cell.Text
					}
					if ev == "" {
						ev = "#VALUE!"
					}
					sc.Value = xlsxStreamErrorVal(ev)
				}
				sparse[c] = sc
			}
		}
		if err := sw.WriteSparseRow(r, sparse, ro); err != nil {
			return err
		}
	}
	for _, m := range sheet.Merges {
		if err := sw.MergeCells(m.StartRow, m.StartCol, m.EndRow, m.EndCol); err != nil {
			return err
		}
	}
	for _, dv := range sheet.DataValidations {
		if err := sw.AddDataValidation(dv); err != nil {
			return err
		}
	}
	for _, cf := range sheet.ConditionalFormats {
		if err := sw.AddConditionalFormatting(cf); err != nil {
			return err
		}
	}
	for _, tbl := range sheet.Tables {
		if err := sw.AddTable(tbl); err != nil {
			return err
		}
	}
	for _, ch := range sheet.Charts {
		if err := sw.AddChart(ch); err != nil {
			return err
		}
	}
	for _, img := range sheet.Images {
		if err := sw.AddImage(img); err != nil {
			return err
		}
	}
	for _, sh := range sheet.Shapes {
		if err := sw.AddShape(sh); err != nil {
			return err
		}
	}
	for _, sg := range sheet.SparklineGroups {
		if err := sw.AddSparklineGroup(sg); err != nil {
			return err
		}
	}
	for _, cm := range sheet.Comments {
		if err := sw.AddComment(cm); err != nil {
			return err
		}
	}
	for _, pt := range sheet.PivotTables {
		if err := sw.AddPivotTable(pt); err != nil {
			return err
		}
	}
	for _, sl := range sheet.Slicers {
		if err := sw.AddSlicer(sl); err != nil {
			return err
		}
	}
	for _, tl := range sheet.Timelines {
		if err := sw.AddTimeline(tl); err != nil {
			return err
		}
	}
	for _, fc := range sheet.FormControls {
		if err := sw.AddFormControl(fc); err != nil {
			return err
		}
	}
	for _, ie := range sheet.IgnoredErrors {
		if err := sw.AddIgnoredError(ie); err != nil {
			return err
		}
	}
	if len(sheet.BackgroundImage) > 0 {
		if err := sw.SetBackgroundImage(sheet.BackgroundImage, sheet.BackgroundFormat); err != nil {
			return err
		}
	}
	if len(sheet.HeaderFooterImages) > 0 {
		hfKeys := make([]string, 0, len(sheet.HeaderFooterImages))
		for k := range sheet.HeaderFooterImages {
			hfKeys = append(hfKeys, k)
		}
		sort.Strings(hfKeys)
		for _, k := range hfKeys {
			if err := sw.SetHeaderFooterImage(k, sheet.HeaderFooterImages[k]); err != nil {
				return err
			}
		}
	}
	if len(sheet.RowBreaks) > 0 {
		sw.rowBreaks = append(sw.rowBreaks, sheet.RowBreaks...)
	}
	if len(sheet.ColBreaks) > 0 {
		sw.colBreaks = append(sw.colBreaks, sheet.ColBreaks...)
	}
	return sw.Flush()
}

// WriteChartSheet 向流式工作簿写入一张独立的图表工作表（xl/chartsheets/sheetN.xml）
// 入参: name 图表工作表名称, ch 图表定义
// 返回: error 空参数、已关闭、空图表或写出部件错误
func (w *WorkbookStreamWriter) WriteChartSheet(name string, ch Chart) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed || w.opc == nil || w.sb == nil {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	if len(ch.Series) == 0 && len(ch.RawXML) == 0 {
		return w.fail(fmt.Errorf("%w: chart", ErrInvalidArgument))
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			return w.fail(err)
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			return w.fail(err)
		}
	}
	idx := len(w.sheets)
	safeName := w.uniqueSheetName(name, idx)
	var csPart, relTarget, relID string
	var sheetID int
	if w.tplMode {
		fID := w.tplNextChartSheetID
		w.tplNextChartSheetID++
		sheetID = w.tplNextSheetID
		w.tplNextSheetID++
		relID = "rId" + strconv.Itoa(w.tplNextWBRID)
		w.tplNextWBRID++
		csPart = fmt.Sprintf("xl/chartsheets/sheet%d.xml", fID)
		relTarget = fmt.Sprintf("chartsheets/sheet%d.xml", fID)
	} else {
		fID := w.nextChartSheetFileID
		w.nextChartSheetFileID++
		sheetID = idx + 1
		relID = "rId" + strconv.Itoa(idx+1)
		csPart = fmt.Sprintf("xl/chartsheets/sheet%d.xml", fID)
		relTarget = fmt.Sprintf("chartsheets/sheet%d.xml", fID)
	}
	cp := cloneChartPtr(&ch)
	ct, relType, prefix, isEx := chartPartMeta(cp)
	seq := 0
	if isEx {
		seq = w.nextChartExID
		w.nextChartExID++
	} else {
		seq = w.nextChartID
		w.nextChartID++
	}
	chartPart := fmt.Sprintf("xl/charts/%s%d.xml", prefix, seq)
	if err := w.addPartXML(chartPart, ct, buildChartSpaceXML(cp)); err != nil {
		return w.fail(err)
	}
	if stXML, csXML := chartResolveAuxStyleParts(cp, isEx); len(stXML) > 0 || len(csXML) > 0 {
		styleSeq := w.nextChartStyleID
		w.nextChartStyleID++
		nextCRel := 1
		if len(stXML) > 0 {
			sf := fmt.Sprintf("style%d.xml", styleSeq)
			if err := w.addPartXML("xl/charts/"+sf, chartStyleContentType, stXML); err != nil {
				return w.fail(err)
			}
			w.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), w.outRelType(chartRelTypeStyle), sf, "")
			nextCRel++
		}
		if len(csXML) > 0 {
			cf := fmt.Sprintf("colors%d.xml", styleSeq)
			if err := w.addPartXML("xl/charts/"+cf, chartColorStyleContentType, csXML); err != nil {
				return w.fail(err)
			}
			w.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), w.outRelType(chartRelTypeColorStyle), cf, "")
		}
	}
	drawID := w.nextDrawingID
	w.nextDrawingID++
	drawPath := fmt.Sprintf("xl/drawings/drawing%d.xml", drawID)
	w.opc.AddPartRel(drawPath, "rId1", w.outRelType(relType), fmt.Sprintf("../charts/%s%d.xml", prefix, seq), "")
	fbRID := ""
	if isEx {
		if fbChart := chartBuildExFallbackChart(cp); fbChart != nil {
			fbSeq := w.nextChartID
			w.nextChartID++
			fbPart := fmt.Sprintf("xl/charts/chart%d.xml", fbSeq)
			if err := w.addPartXML(fbPart, chartContentType, buildChartSpaceXML(fbChart)); err != nil {
				return w.fail(err)
			}
			fbRID = "rId2"
			w.opc.AddPartRel(drawPath, fbRID, w.outRelType(relTypeChart), fmt.Sprintf("../charts/chart%d.xml", fbSeq), "")
		}
	}
	sc := SheetChart{Chart: cp, Name: cp.Title}
	if err := w.addPartXML(drawPath, xlsxCTDrawing, xlsxBuildChartSheetDrawingXML([]SheetChart{sc}, []string{"rId1"}, []bool{isEx}, []string{fbRID})); err != nil {
		return w.fail(err)
	}
	w.opc.AddPartRel(csPart, "rId1", w.outRelType(xlsxRelDrawing), fmt.Sprintf("../drawings/drawing%d.xml", drawID), "")
	ps := DefaultSheetPageSetup()
	ps.Landscape = true
	metaSheet := &Sheet{Name: safeName, IsChartSheet: true, PageSetup: ps}
	csXML, csErr := xlsxBuildChartSheetXML(metaSheet, idx, w.activeSheet, "rId1", "")
	if csErr != nil {
		return w.fail(csErr)
	}
	if err := w.addPartXML(csPart, xlsxCTChartsheet, csXML); err != nil {
		return w.fail(err)
	}
	rec := xlsxStreamSheetRecord{
		name:         safeName,
		partPath:     csPart,
		relTarget:    relTarget,
		origRID:      relID,
		origSheetID:  sheetID,
		isChartSheet: true,
		replaced:     true,
		writtenToOPC: true,
		pageSetup:    ps,
	}
	w.sheets = append(w.sheets, rec)
	if w.tplMode {
		w.tplAddedSheets = append(w.tplAddedSheets, rec)
		w.tplReplacedParts[normalizeOPCPartName(csPart)] = true
	}
	return nil
}

// PatchSheet 在模板流式模式下开启表内行级流式修补与模板变量填充器，原样保留原模板表头、样式、图表、条件格式、合并格与公式
// 入参: name 模板中已存在的工作表名称, opts 修补器配置选项(模板变量、行样式继承与共享字符串开关)
// 返回: *SheetStreamPatcher 表内行级流式修补器, error 非模板模式、已关闭、未找到或格式错误
func (w *WorkbookStreamWriter) PatchSheet(name string, opts ...SheetStreamPatchOption) (*SheetStreamPatcher, error) {
	if w == nil || w.closed || w.opc == nil || w.sb == nil {
		return nil, os.ErrClosed
	}
	if w.err != nil {
		return nil, w.err
	}
	if !w.tplMode || w.tplPkg == nil {
		return nil, w.fail(fmt.Errorf("%w: PatchSheet requires template stream writer", ErrUnsupportedFormat))
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			w.err = err
			return nil, err
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			w.err = err
			return nil, err
		}
	}
	targetIdx := -1
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, name) {
			targetIdx = i
			break
		}
	}
	if targetIdx < 0 {
		return nil, w.fail(fmt.Errorf("%w: sheet %q", ErrNotFound, name))
	}
	rec := &w.sheets[targetIdx]
	if rec.replaced {
		return nil, w.fail(fmt.Errorf("%w: sheet %q already modified in stream writer", ErrInvalidReference, name))
	}
	if rec.partPath == "" || rec.isChartSheet {
		return nil, w.fail(fmt.Errorf("%w: cannot patch chart sheet %q", ErrUnsupportedFormat, name))
	}
	var pcfg xlsxStreamPatchConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&pcfg)
		}
	}
	rec.replaced = true
	w.tplPatchedParts[normalizeOPCPartName(rec.partPath)] = true
	nextRID := 1
	if prels, rerr := w.tplPkg.relsFor(rec.partPath); rerr == nil {
		for rid := range prels {
			if strings.HasPrefix(rid, "rId") {
				if n, nerr := strconv.Atoi(rid[3:]); nerr == nil && n >= nextRID {
					nextRID = n + 1
				}
			}
		}
	}
	cw := &SheetStreamWriter{
		wb:        w,
		sheetIdx:  targetIdx,
		sheetPart: rec.partPath,
		cfg:       xlsxStreamSheetConfig{useSharedStrings: pcfg.useSharedStr},
		nextRID:   nextRID,
	}
	p := &SheetStreamPatcher{
		wb:         w,
		sheetIdx:   targetIdx,
		sheetPart:  rec.partPath,
		cfg:        pcfg,
		cellWriter: cw,
		overrides:  make(map[int]xlsxStreamPatchRow),
	}
	w.curPatcher = p
	return p, nil
}

// ReplaceChartSheet 在模板流式模式下按名称流式替换已有独立图表表的图表内容并自动清理旧图表孤儿部件
// 入参: name 模板中已存在的图表表名称, ch 新图表定义
// 返回: error 空参数、非模板模式、未找到、目标非图表表或写出错误
func (w *WorkbookStreamWriter) ReplaceChartSheet(name string, ch Chart) error {
	if w == nil || w.closed || w.opc == nil || w.sb == nil {
		return os.ErrClosed
	}
	if w.err != nil {
		return w.err
	}
	if !w.tplMode || w.tplPkg == nil {
		return w.fail(fmt.Errorf("%w: ReplaceChartSheet requires template stream writer", ErrUnsupportedFormat))
	}
	if len(ch.Series) == 0 && len(ch.RawXML) == 0 {
		return w.fail(fmt.Errorf("%w: chart", ErrInvalidArgument))
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			return w.fail(err)
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			return w.fail(err)
		}
	}
	targetIdx := -1
	for i := range w.sheets {
		if strings.EqualFold(w.sheets[i].name, name) {
			targetIdx = i
			break
		}
	}
	if targetIdx < 0 {
		return w.fail(fmt.Errorf("%w: chart sheet %q", ErrNotFound, name))
	}
	rec := &w.sheets[targetIdx]
	if !rec.isChartSheet || rec.partPath == "" {
		return w.fail(fmt.Errorf("%w: sheet %q is not a chart sheet", ErrUnsupportedFormat, name))
	}
	if rec.replaced {
		return w.fail(fmt.Errorf("%w: chart sheet %q already replaced in stream writer", ErrInvalidReference, name))
	}
	cp := cloneChartPtr(&ch)
	ct, relType, prefix, isEx := chartPartMeta(cp)
	seq := 0
	if isEx {
		seq = w.nextChartExID
		w.nextChartExID++
	} else {
		seq = w.nextChartID
		w.nextChartID++
	}
	chartPart := fmt.Sprintf("xl/charts/%s%d.xml", prefix, seq)
	if err := w.addPartXML(chartPart, ct, buildChartSpaceXML(cp)); err != nil {
		return w.fail(err)
	}
	if stXML, csXML := chartResolveAuxStyleParts(cp, isEx); len(stXML) > 0 || len(csXML) > 0 {
		styleSeq := w.nextChartStyleID
		w.nextChartStyleID++
		nextCRel := 1
		if len(stXML) > 0 {
			sf := fmt.Sprintf("style%d.xml", styleSeq)
			if err := w.addPartXML("xl/charts/"+sf, chartStyleContentType, stXML); err != nil {
				return w.fail(err)
			}
			w.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), w.outRelType(chartRelTypeStyle), sf, "")
			nextCRel++
		}
		if len(csXML) > 0 {
			cf := fmt.Sprintf("colors%d.xml", styleSeq)
			if err := w.addPartXML("xl/charts/"+cf, chartColorStyleContentType, csXML); err != nil {
				return w.fail(err)
			}
			w.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), w.outRelType(chartRelTypeColorStyle), cf, "")
		}
	}
	drawID := w.nextDrawingID
	w.nextDrawingID++
	drawPath := fmt.Sprintf("xl/drawings/drawing%d.xml", drawID)
	w.opc.AddPartRel(drawPath, "rId1", w.outRelType(relType), fmt.Sprintf("../charts/%s%d.xml", prefix, seq), "")
	fbRID := ""
	if isEx {
		if fbChart := chartBuildExFallbackChart(cp); fbChart != nil {
			fbSeq := w.nextChartID
			w.nextChartID++
			fbPart := fmt.Sprintf("xl/charts/chart%d.xml", fbSeq)
			if err := w.addPartXML(fbPart, chartContentType, buildChartSpaceXML(fbChart)); err != nil {
				return w.fail(err)
			}
			fbRID = "rId2"
			w.opc.AddPartRel(drawPath, fbRID, w.outRelType(relTypeChart), fmt.Sprintf("../charts/chart%d.xml", fbSeq), "")
		}
	}
	sc := SheetChart{Chart: cp, Name: cp.Title}
	if err := w.addPartXML(drawPath, xlsxCTDrawing, xlsxBuildChartSheetDrawingXML([]SheetChart{sc}, []string{"rId1"}, []bool{isEx}, []string{fbRID})); err != nil {
		return w.fail(err)
	}
	w.opc.AddPartRel(rec.partPath, "rId1", w.outRelType(xlsxRelDrawing), fmt.Sprintf("../drawings/drawing%d.xml", drawID), "")
	ps := rec.pageSetup
	if ps.PaperSize == 0 {
		ps = DefaultSheetPageSetup()
		ps.Landscape = true
	}
	metaSheet := &Sheet{Name: rec.name, IsChartSheet: true, PageSetup: ps}
	csXML, csErr := xlsxBuildChartSheetXML(metaSheet, targetIdx, w.activeSheet, "rId1", "")
	if csErr != nil {
		return w.fail(csErr)
	}
	if err := w.addPartXML(rec.partPath, xlsxCTChartsheet, csXML); err != nil {
		return w.fail(err)
	}
	rec.replaced = true
	rec.writtenToOPC = true
	w.tplReplacedParts[normalizeOPCPartName(rec.partPath)] = true
	return nil
}

// fail 记录表修补器首次粘性错误并传播至所属WorkbookStreamWriter以阻断残缺封口
// 入参: err 校验或IO错误
// 返回: error 原错误对象
func (p *SheetStreamPatcher) fail(err error) error {
	if err == nil {
		return nil
	}
	if p.err == nil {
		p.err = err
	}
	if p.wb != nil && p.wb.err == nil {
		p.wb.err = err
	}
	return err
}

// WriteRow 登记对指定0基行号的流式覆写或插入数据（未显式设StyleID的列自动继承原模板行或参考行样式）
// 入参: row 零基行号, cells 该行单元格切片, opts 可选行级选项
// 返回: error 关闭或行列坐标越界错误
func (p *SheetStreamPatcher) WriteRow(row int, cells []SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if p == nil || p.closed || p.flushed || p.wb == nil || p.wb.closed || p.overrides == nil {
		return os.ErrClosed
	}
	if p.err != nil {
		return p.err
	}
	const maxInt = int(^uint(0) >> 1)
	if row < 0 || row >= maxInt {
		return p.fail(fmt.Errorf("%w: row %d", ErrOutOfRange, row))
	}
	if len(cells) >= maxInt {
		return p.fail(fmt.Errorf("%w: col %d", ErrOutOfRange, len(cells)-1))
	}
	pr := xlsxStreamPatchRow{
		row:   row,
		cells: append([]SheetStreamCell(nil), cells...),
	}
	if len(opts) > 0 {
		if math.IsNaN(opts[0].HeightPt) || math.IsInf(opts[0].HeightPt, 0) || opts[0].HeightPt < 0 {
			return p.fail(fmt.Errorf("%w: row height %v", ErrInvalidArgument, opts[0].HeightPt))
		}
		if opts[0].OutlineLevel < 0 {
			return p.fail(fmt.Errorf("%w: outline level %d", ErrOutOfRange, opts[0].OutlineLevel))
		}
		pr.opts = opts[0]
		pr.hasOp = true
	}
	p.overrides[row] = pr
	return nil
}

// WriteSparseRow 登记对指定0基行号的稀疏列流式补丁，仅更新cells中列出的列并原样透传该行其他模板单元格
// 入参: row 零基行号, cells 按零基列号索引的待修补单元格映射, opts 可选行级选项
// 返回: error 关闭或行列坐标越界错误
func (p *SheetStreamPatcher) WriteSparseRow(row int, cells map[int]SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if p == nil || p.closed || p.flushed || p.wb == nil || p.wb.closed || p.overrides == nil {
		return os.ErrClosed
	}
	if p.err != nil {
		return p.err
	}
	const maxInt = int(^uint(0) >> 1)
	if row < 0 || row >= maxInt {
		return p.fail(fmt.Errorf("%w: row %d", ErrOutOfRange, row))
	}
	for col := range cells {
		if col < 0 || col >= maxInt {
			return p.fail(fmt.Errorf("%w: col %d", ErrOutOfRange, col))
		}
	}
	existing, hasExisting := p.overrides[row]
	var pr xlsxStreamPatchRow
	if hasExisting && existing.isSparse {
		pr = existing
	} else if hasExisting && !existing.isSparse {
		pr = existing
		for col, sc := range cells {
			if col >= len(pr.cells) {
				grown := make([]SheetStreamCell, col+1)
				copy(grown, pr.cells)
				pr.cells = grown
			}
			pr.cells[col] = sc
		}
	} else {
		pr = xlsxStreamPatchRow{
			row:      row,
			sparse:   make(map[int]SheetStreamCell, len(cells)),
			isSparse: true,
		}
	}
	if pr.isSparse {
		if pr.sparse == nil {
			pr.sparse = make(map[int]SheetStreamCell, len(cells))
		}
		for col, sc := range cells {
			pr.sparse[col] = sc
		}
	}
	if len(opts) > 0 {
		if math.IsNaN(opts[0].HeightPt) || math.IsInf(opts[0].HeightPt, 0) || opts[0].HeightPt < 0 {
			return p.fail(fmt.Errorf("%w: row height %v", ErrInvalidArgument, opts[0].HeightPt))
		}
		if opts[0].OutlineLevel < 0 {
			return p.fail(fmt.Errorf("%w: outline level %d", ErrOutOfRange, opts[0].OutlineLevel))
		}
		pr.opts = opts[0]
		pr.hasOp = true
	}
	p.overrides[row] = pr
	return nil
}

// PatchCell 登记对指定零基坐标(row,col)的单格精准流式补丁，原样保留同行其余单元格内容、公式与样式
// 入参: row 零基行号, col 零基列号, cell 待写入的单元格数据
// 返回: error 关闭或坐标越界错误
func (p *SheetStreamPatcher) PatchCell(row, col int, cell SheetStreamCell) error {
	if p == nil || p.closed || p.flushed || p.wb == nil || p.wb.closed || p.overrides == nil {
		return os.ErrClosed
	}
	if p.err != nil {
		return p.err
	}
	const maxInt = int(^uint(0) >> 1)
	if row < 0 || row >= maxInt {
		return p.fail(fmt.Errorf("%w: row %d", ErrOutOfRange, row))
	}
	if col < 0 || col >= maxInt {
		return p.fail(fmt.Errorf("%w: col %d", ErrOutOfRange, col))
	}
	return p.WriteSparseRow(row, map[int]SheetStreamCell{col: cell})
}

// AppendRow 登记向原模板工作表已有末行之后追加一行流式数据（未显式设StyleID的列按WithSheetStreamPatchInheritRowStyle自动继承模板列样式）
// 入参: cells 该行单元格切片, opts 可选行级选项
// 返回: error 关闭或行列坐标越界错误
func (p *SheetStreamPatcher) AppendRow(cells []SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if p == nil || p.closed || p.flushed || p.wb == nil || p.wb.closed || p.overrides == nil {
		return os.ErrClosed
	}
	if p.err != nil {
		return p.err
	}
	const maxInt = int(^uint(0) >> 1)
	if len(cells) >= maxInt {
		return p.fail(fmt.Errorf("%w: col %d", ErrOutOfRange, len(cells)-1))
	}
	if len(p.appends) >= maxInt-1 {
		return p.fail(fmt.Errorf("%w: row %d", ErrOutOfRange, len(p.appends)))
	}
	pr := xlsxStreamPatchRow{
		row:   -1,
		cells: append([]SheetStreamCell(nil), cells...),
	}
	if len(opts) > 0 {
		if math.IsNaN(opts[0].HeightPt) || math.IsInf(opts[0].HeightPt, 0) || opts[0].HeightPt < 0 {
			return p.fail(fmt.Errorf("%w: row height %v", ErrInvalidArgument, opts[0].HeightPt))
		}
		if opts[0].OutlineLevel < 0 {
			return p.fail(fmt.Errorf("%w: outline level %d", ErrOutOfRange, opts[0].OutlineLevel))
		}
		pr.opts = opts[0]
		pr.hasOp = true
	}
	p.appends = append(p.appends, pr)
	return nil
}

// writeRowBytes 将单条修补、稀疏新建或追加行按列继承模板样式后流式写入目标工作表缓冲
// 入参: bw 目标缓冲写入器, rowIdx 零基行号, pr 待写行数据, fallbackStyles 优先样式映射(如被覆写原行各列样式), maxStyleID 当前最大样式索引指针
// 返回: error 写出错误
func (p *SheetStreamPatcher) writeRowBytes(bw *bufio.Writer, rowIdx int, pr xlsxStreamPatchRow, fallbackStyles map[int]int, maxStyleID *int) error {
	var buf []byte
	buf = append(buf, '<')
	buf = append(buf, p.xmlTagPfx...)
	buf = append(buf, `row r="`...)
	buf = strconv.AppendInt(buf, int64(rowIdx+1), 10)
	buf = append(buf, '"')
	if pr.hasOp {
		if pr.opts.StyleID > 0 && pr.opts.StyleID <= *maxStyleID {
			buf = append(buf, ` s="`...)
			buf = strconv.AppendInt(buf, int64(pr.opts.StyleID), 10)
			buf = append(buf, `" customFormat="1"`...)
		}
		if pr.opts.HeightPt > 0 && !math.IsNaN(pr.opts.HeightPt) && !math.IsInf(pr.opts.HeightPt, 0) {
			buf = append(buf, ` ht="`...)
			buf = append(buf, xlsxFormatFloatTrim(pr.opts.HeightPt, 2)...)
			buf = append(buf, `" customHeight="1"`...)
		} else if pr.opts.CustomHeight {
			buf = append(buf, ` customHeight="1"`...)
		}
		if pr.opts.Hidden {
			buf = append(buf, ` hidden="1"`...)
		}
		if pr.opts.OutlineLevel > 0 {
			buf = append(buf, ` outlineLevel="`...)
			buf = strconv.AppendInt(buf, int64(pr.opts.OutlineLevel), 10)
			buf = append(buf, '"')
		}
		if pr.opts.Collapsed {
			buf = append(buf, ` collapsed="1"`...)
		}
	}
	buf = append(buf, '>')
	if pr.isSparse {
		cols := make([]int, 0, len(pr.sparse))
		for col := range pr.sparse {
			cols = append(cols, col)
		}
		sort.Ints(cols)
		for _, col := range cols {
			cell := pr.sparse[col]
			if cell.StyleID == 0 {
				if fallbackStyles != nil && fallbackStyles[col] > 0 {
					cell.StyleID = fallbackStyles[col]
				} else if p.inheritColStyles != nil && p.inheritColStyles[col] > 0 {
					cell.StyleID = p.inheritColStyles[col]
				}
			}
			buf = p.cellWriter.appendStreamCellXML(buf, rowIdx, col, &cell, maxStyleID)
		}
	} else {
		for col, cell := range pr.cells {
			if cell.StyleID == 0 {
				if fallbackStyles != nil && fallbackStyles[col] > 0 {
					cell.StyleID = fallbackStyles[col]
				} else if p.inheritColStyles != nil && p.inheritColStyles[col] > 0 {
					cell.StyleID = p.inheritColStyles[col]
				}
			}
			buf = p.cellWriter.appendStreamCellXML(buf, rowIdx, col, &cell, maxStyleID)
		}
	}
	buf = append(buf, "</"...)
	buf = append(buf, p.xmlTagPfx...)
	buf = append(buf, "row>"...)
	_, err := bw.Write(buf)
	return err
}

// Flush 封口当前表修补器并将其排入关闭阶段统一流式归并写出（确保SetActiveSheet与DeleteSheet触发的tabSelected状态同步完整生效）
// 返回: error 修补器粘性错误
func (p *SheetStreamPatcher) Flush() error {
	if p == nil {
		return nil
	}
	if p.wb == nil {
		return os.ErrClosed
	}
	if p.err != nil {
		return p.err
	}
	if p.flushed {
		return nil
	}
	if p.closed || p.wb.closed {
		return os.ErrClosed
	}
	p.flushed = true
	if p.wb.curPatcher == p {
		p.wb.curPatcher = nil
	}
	p.wb.pendingPatchers = append(p.wb.pendingPatchers, p)
	return nil
}

// materializeSnapshot 在不提前写入目标工作表ZIP条目的前提下单次生成表修补结果快照，供DuplicateSheet读取最新修补内容并在Close阶段直接复用
// 返回: error 归并或写入快照错误
func (p *SheetStreamPatcher) materializeSnapshot() error {
	if p == nil || p.closed {
		return nil
	}
	if p.err != nil {
		return p.err
	}
	if p.materializedSnap != nil {
		return nil
	}
	snap := &xlsxStreamPartSnapshot{wb: p.wb}
	rels, err := p.mergeToWriter(snap, -1, false, false)
	if err != nil {
		snap.close()
		return err
	}
	if snap.overflow {
		snap.close()
		return fmt.Errorf("%w: stream sheet snapshot exceeds diskless memory limit", ErrLimitExceeded)
	}
	p.materializedSnap = snap
	p.materializedRels = rels
	return nil
}

// writeToOPC 执行单遍流式归并：原样透传模板表头、样式与尾部部件(图表/条件格式/合并格/结构化表格)，同步tabSelected与{{key}}模板变量并写出全部覆写与追加行
// 入参: finalActiveIdx 最终激活工作表0基索引, needFixTabSel 是否需要重写sheetView的tabSelected属性
// 返回: error 读取模板或写入部件错误
func (p *SheetStreamPatcher) writeToOPC(finalActiveIdx int, needFixTabSel bool) error {
	if p == nil || p.closed {
		return nil
	}
	if p.err != nil {
		return p.err
	}
	p.closed = true
	if p.materializedSnap != nil {
		raw, err := p.materializedSnap.bytes()
		p.materializedSnap.close()
		p.materializedSnap = nil
		if err != nil {
			p.err = err
			return err
		}
		if needFixTabSel {
			wantSel := p.sheetIdx == finalActiveIdx && !p.wb.tabSelectedWritten
			raw = xlsxStreamPatchSheetViewTabSelected(raw, wantSel)
			if wantSel {
				p.wb.tabSelectedWritten = true
			}
		}
		if err := p.wb.opc.AddPart(p.sheetPart, xlsxCTWorksheet, raw); err != nil {
			p.err = err
			return err
		}
		for _, rel := range p.materializedRels {
			p.wb.opc.AddPartRel(p.sheetPart, rel.ID, rel.Type, rel.Target, rel.TargetMode)
		}
		p.materializedRels = nil
		return nil
	}
	pw, err := p.wb.opc.CreatePart(p.sheetPart, xlsxCTWorksheet)
	if err != nil {
		p.err = err
		return err
	}
	rels, err := p.mergeToWriter(pw, finalActiveIdx, needFixTabSel, true)
	if err != nil {
		return err
	}
	for _, rel := range rels {
		p.wb.opc.AddPartRel(p.sheetPart, rel.ID, rel.Type, rel.Target, rel.TargetMode)
	}
	return nil
}

// mergeToWriter 执行单遍流式归并将修补后的工作表XML写出至指定io.Writer并返回最终有效关系列表
// 入参: dst 目标输出流, finalActiveIdx 最终激活工作表0基索引, needFixTabSel 是否需要重写tabSelected, trackTabSel 是否更新工作簿tabSelectedWritten标记
// 返回: []opcRel 工作表最终有效关系列表, error 读取模板或写出错误
func (p *SheetStreamPatcher) mergeToWriter(dst io.Writer, finalActiveIdx int, needFixTabSel bool, trackTabSel bool) ([]opcRel, error) {
	var overrideKeys []int
	minPatchRow := -1
	maxPatchRow := -1
	minPatchCol := -1
	maxPatchCol := -1
	hasExternalLink := false
	maxSharedSI := -1
	usedSharedSI := make(map[int]bool)
	userSharedSI := make(map[int]bool)
	scanOneCell := func(ci int, cell SheetStreamCell) {
		if cell.LinkURI != "" && !strings.HasPrefix(cell.LinkURI, "#") {
			hasExternalLink = true
		}
		if strings.EqualFold(cell.FormulaType, "shared") {
			si := max(0, cell.FormulaSharedIndex)
			usedSharedSI[si] = true
			userSharedSI[si] = true
			if si > maxSharedSI {
				maxSharedSI = si
			}
		}
		hasContent := cell.Value != nil || strings.TrimSpace(cell.Formula) != "" || strings.EqualFold(cell.FormulaType, "shared") || strings.EqualFold(cell.FormulaType, "dataTable") || len(cell.RichText) > 0 || cell.StyleID > 0 || (cell.Image != nil && len(cell.Image.Data) > 0) || cell.DynamicArray || cell.IsCheckbox || cell.LinkURI != "" || cell.LinkLocation != "" || (p.inheritColStyles != nil && p.inheritColStyles[ci] > 0)
		if hasContent {
			if minPatchCol < 0 || ci < minPatchCol {
				minPatchCol = ci
			}
			if ci > maxPatchCol {
				maxPatchCol = ci
			}
		}
	}
	scanRowCells := func(pr xlsxStreamPatchRow) {
		if pr.isSparse {
			for ci, cell := range pr.sparse {
				scanOneCell(ci, cell)
			}
			return
		}
		for ci, cell := range pr.cells {
			scanOneCell(ci, cell)
		}
	}
	for r := range p.overrides {
		overrideKeys = append(overrideKeys, r)
		if minPatchRow < 0 || r < minPatchRow {
			minPatchRow = r
		}
		if r > maxPatchRow {
			maxPatchRow = r
		}
	}
	sort.Ints(overrideKeys)
	if len(overrideKeys) > 0 || len(p.appends) > 0 {
		p.wb.tplDataModified = true
	}
	bufLimit := p.wb.patchBufLimit()
	preScannedMaxOrigRow := -1
	needPreScan := len(p.appends) > 0 || len(overrideKeys) > 0 || (p.cfg.hasInheritRow && (len(overrideKeys) > 0 || len(p.appends) > 0))
	if needPreScan {
		scanRC, serr := p.wb.tplPkg.openPart(p.sheetPart)
		if serr != nil {
			p.err = serr
			return nil, serr
		}
		scanBR := bufio.NewReaderSize(scanRC, xlsxStreamBufSize)
		_, _, scanSelfClose, shErr := xlsxStreamReadUntilSheetDataLimit(scanBR, bufLimit)
		if shErr != nil && !errors.Is(shErr, io.EOF) {
			_ = scanRC.Close()
			p.err = shErr
			return nil, shErr
		}
		if shErr == nil && !scanSelfClose {
			for {
				rowXML, origRow, done, rerr := xlsxStreamReadNextRowFromSheetDataLimit(scanBR, bufLimit)
				if rerr != nil {
					_ = scanRC.Close()
					p.err = rerr
					return nil, rerr
				}
				if done {
					break
				}
				if origRow < 0 {
					origRow = preScannedMaxOrigRow + 1
				}
				if origRow > preScannedMaxOrigRow {
					preScannedMaxOrigRow = origRow
				}
				if si := xlsxStreamRowMaxSharedSI(rowXML, usedSharedSI); si > maxSharedSI {
					maxSharedSI = si
				}
				if p.cfg.hasInheritRow && origRow == p.cfg.inheritRow {
					p.inheritColStyles = xlsxStreamExtractRowColStyles(rowXML)
				}
			}
		}
		_ = scanRC.Close()
	}
	for _, rk := range overrideKeys {
		scanRowCells(p.overrides[rk])
	}
	for _, ap := range p.appends {
		scanRowCells(ap)
	}
	const maxIntSI = int(^uint(0) >> 1)
	nextSplitSI := 0
	if maxSharedSI < maxIntSI {
		nextSplitSI = maxSharedSI + 1
	}
	for usedSharedSI[nextSplitSI] && nextSplitSI < maxIntSI {
		nextSplitSI++
	}
	finalLastRow := preScannedMaxOrigRow
	if maxPatchRow > finalLastRow {
		finalLastRow = maxPatchRow
	}
	if len(p.appends) > 0 {
		const maxInt = int(^uint(0) >> 1)
		if finalLastRow >= maxInt-len(p.appends) {
			err := fmt.Errorf("%w: row overflow", ErrOutOfRange)
			p.err = err
			return nil, err
		}
		firstAppRow := finalLastRow + 1
		lastAppRow := finalLastRow + len(p.appends)
		if minPatchRow < 0 || firstAppRow < minPatchRow {
			minPatchRow = firstAppRow
		}
		if lastAppRow > maxPatchRow {
			maxPatchRow = lastAppRow
		}
	}
	rc, err := p.wb.tplPkg.openPart(p.sheetPart)
	if err != nil {
		p.err = err
		return nil, err
	}
	defer func() {
		_ = rc.Close()
	}()
	bw := bufio.NewWriterSize(dst, xlsxStreamBufSize)
	br := bufio.NewReaderSize(rc, xlsxStreamBufSize)
	headXML, sdTag, sdSelfClose, err := xlsxStreamReadUntilSheetDataLimit(br, bufLimit)
	if err != nil {
		p.err = err
		return nil, err
	}
	tagPfx := xlsxStreamTagPrefix(sdTag)
	p.xmlTagPfx = tagPfx
	if p.cellWriter != nil {
		p.cellWriter.xmlTagPfx = tagPfx
	}
	sdCloseTag := "</" + tagPfx + "sheetData>"
	if hasExternalLink {
		headXML = xlsxStreamEnsureWorksheetRelNS(headXML, p.wb.outRelNS())
	}
	if minPatchRow >= 0 || minPatchCol >= 0 || maxPatchRow >= 0 || maxPatchCol >= 0 {
		headXML = xlsxStreamExpandDimensionXML(headXML, minPatchRow, minPatchCol, maxPatchRow, maxPatchCol)
	}
	if needFixTabSel {
		wantSel := p.sheetIdx == finalActiveIdx && (!trackTabSel || !p.wb.tabSelectedWritten)
		headXML = xlsxStreamPatchSheetViewTabSelected(headXML, wantSel)
		if wantSel && trackTabSel {
			p.wb.tabSelectedWritten = true
		}
	}
	if _, err := bw.Write(headXML); err != nil {
		p.err = err
		return nil, err
	}
	var tplSST []string
	if len(p.cfg.vars) > 0 {
		var sstErr error
		tplSST, sstErr = xlsxStreamLoadTemplatePlainSST(p.wb.tplPkg, p.wb.tplWBPath)
		if sstErr != nil {
			p.err = sstErr
			return nil, sstErr
		}
	}
	maxStyleID := p.wb.maxValidStyleID()
	if sdSelfClose {
		if len(overrideKeys) == 0 && len(p.appends) == 0 {
			if _, err := bw.Write(sdTag); err != nil {
				p.err = err
				return nil, err
			}
		} else {
			sdOpenTag := strings.TrimSuffix(strings.TrimSpace(string(sdTag)), "/>") + ">"
			if _, err := bw.WriteString(sdOpenTag); err != nil {
				p.err = err
				return nil, err
			}
			lastWritten := -1
			for _, rk := range overrideKeys {
				if err := p.writeRowBytes(bw, rk, p.overrides[rk], nil, &maxStyleID); err != nil {
					p.err = err
					return nil, err
				}
				lastWritten = rk
			}
			nextAppRow := lastWritten + 1
			for _, ap := range p.appends {
				if err := p.writeRowBytes(bw, nextAppRow, ap, nil, &maxStyleID); err != nil {
					p.err = err
					return nil, err
				}
				nextAppRow++
			}
			if _, err := bw.WriteString(sdCloseTag); err != nil {
				p.err = err
				return nil, err
			}
		}
	} else {
		if _, err := bw.Write(sdTag); err != nil {
			p.err = err
			return nil, err
		}
		ovPos := 0
		maxOrigRow := -1
		var orphanedShared map[int]xlsxStreamOrphanShared
		for {
			rowXML, origRow, done, rerr := xlsxStreamReadNextRowFromSheetDataLimit(br, bufLimit)
			if rerr != nil {
				p.err = rerr
				return nil, rerr
			}
			if done {
				break
			}
			if origRow < 0 {
				origRow = maxOrigRow + 1
			}
			if origRow > maxOrigRow {
				maxOrigRow = origRow
			}
			if p.cfg.hasInheritRow && origRow == p.cfg.inheritRow {
				p.inheritColStyles = xlsxStreamExtractRowColStyles(rowXML)
			}
			for ovPos < len(overrideKeys) && overrideKeys[ovPos] < origRow {
				rk := overrideKeys[ovPos]
				ovPos++
				if err := p.writeRowBytes(bw, rk, p.overrides[rk], nil, &maxStyleID); err != nil {
					p.err = err
					return nil, err
				}
			}
			if ovPos < len(overrideKeys) && overrideKeys[ovPos] == origRow {
				ovPos++
				ovRow := p.overrides[origRow]
				if masters := xlsxStreamCollectRowSharedMasters(rowXML, origRow); len(masters) > 0 {
					keptSI := make(map[int]bool)
					if ovRow.isSparse {
						for si, m := range masters {
							if sc, touched := ovRow.sparse[m.masterCol]; !touched {
								conflict := false
								if m.hasRef {
									for col, spc := range ovRow.sparse {
										if col >= m.refRng.StartCol && col <= m.refRng.EndCol {
											if !(strings.EqualFold(spc.FormulaType, "shared") && spc.FormulaSharedIndex == si) {
												conflict = true
												break
											}
										}
									}
								}
								if !conflict {
									keptSI[si] = true
								}
							} else if strings.EqualFold(sc.FormulaType, "shared") && sc.FormulaSharedIndex == si && strings.TrimSpace(sc.Formula) != "" {
								keptSI[si] = true
							}
						}
					} else {
						for _, oc := range ovRow.cells {
							if strings.EqualFold(oc.FormulaType, "shared") && oc.FormulaSharedIndex >= 0 && strings.TrimSpace(oc.Formula) != "" {
								keptSI[oc.FormulaSharedIndex] = true
							}
						}
					}
					for si, m := range masters {
						if !keptSI[si] {
							m.splitAfterRow = m.masterRow
							m.canReuseOrigSI = !userSharedSI[si]
							if orphanedShared == nil {
								orphanedShared = make(map[int]xlsxStreamOrphanShared)
							}
							orphanedShared[si] = m
						}
					}
				}
				if ovRow.isSparse {
					baseRow := rowXML
					if len(orphanedShared) > 0 {
						baseRow = xlsxStreamPromoteOrphanedSharedInRow(baseRow, origRow, tagPfx, orphanedShared, &nextSplitSI, usedSharedSI, overrideKeys, p.overrides)
					}
					baseRow = xlsxStreamShrinkRowSharedMasters(baseRow, origRow, tagPfx, overrideKeys, p.overrides, &orphanedShared)
					mergedRow := xlsxStreamMergeSparseRowXML(baseRow, origRow, tagPfx, ovRow, p.inheritColStyles, p.cellWriter, &maxStyleID)
					if len(p.cfg.vars) > 0 {
						patched := xlsxStreamPatchRowVars(mergedRow, origRow, p.cfg.vars, tplSST, p.cellWriter, &maxStyleID)
						if !bytes.Equal(patched, mergedRow) {
							p.wb.tplDataModified = true
						}
						mergedRow = patched
					}
					if _, err := bw.Write(mergedRow); err != nil {
						p.err = err
						return nil, err
					}
					continue
				}
				origStyles := xlsxStreamExtractRowColStyles(rowXML)
				if err := p.writeRowBytes(bw, origRow, ovRow, origStyles, &maxStyleID); err != nil {
					p.err = err
					return nil, err
				}
				continue
			}
			outRow := rowXML
			if len(orphanedShared) > 0 {
				outRow = xlsxStreamPromoteOrphanedSharedInRow(outRow, origRow, tagPfx, orphanedShared, &nextSplitSI, usedSharedSI, overrideKeys, p.overrides)
			}
			if len(overrideKeys) > 0 {
				outRow = xlsxStreamShrinkRowSharedMasters(outRow, origRow, tagPfx, overrideKeys, p.overrides, &orphanedShared)
			}
			if len(p.cfg.vars) > 0 {
				patched := xlsxStreamPatchRowVars(outRow, origRow, p.cfg.vars, tplSST, p.cellWriter, &maxStyleID)
				if !bytes.Equal(patched, outRow) {
					p.wb.tplDataModified = true
				}
				outRow = patched
			}
			if _, err := bw.Write(outRow); err != nil {
				p.err = err
				return nil, err
			}
		}
		lastRow := maxOrigRow
		for ovPos < len(overrideKeys) {
			rk := overrideKeys[ovPos]
			ovPos++
			if err := p.writeRowBytes(bw, rk, p.overrides[rk], nil, &maxStyleID); err != nil {
				p.err = err
				return nil, err
			}
			if rk > lastRow {
				lastRow = rk
			}
		}
		nextAppRow := lastRow + 1
		for _, ap := range p.appends {
			if err := p.writeRowBytes(bw, nextAppRow, ap, nil, &maxStyleID); err != nil {
				p.err = err
				return nil, err
			}
			nextAppRow++
		}
		if _, err := bw.WriteString(sdCloseTag); err != nil {
			p.err = err
			return nil, err
		}
	}
	var keptOrigHLRIDs map[string]bool
	mergedHyperlinks := len(p.cellWriter.hyperlinks) > 0
	if mergedHyperlinks {
		tailBytes, rerr := io.ReadAll(br)
		if rerr != nil {
			p.err = rerr
			return nil, rerr
		}
		mergedTail, keptRIDs := xlsxStreamMergeSheetHyperlinksTailWithPrefix(string(tailBytes), tagPfx, p.cellWriter.hyperlinks)
		keptOrigHLRIDs = keptRIDs
		if _, err := bw.WriteString(mergedTail); err != nil {
			p.err = err
			return nil, err
		}
	} else {
		if _, err := io.Copy(bw, br); err != nil {
			p.err = err
			return nil, err
		}
	}
	if err := bw.Flush(); err != nil {
		p.err = err
		return nil, err
	}
	var finalRels []opcRel
	if prels, rerr := p.wb.tplPkg.relsFor(p.sheetPart); rerr == nil && len(prels) > 0 {
		for _, rid := range xlsxSortedRelIDs(prels) {
			rel := prels[rid]
			if isOPCSignatureRel(p.wb.tplPkg, p.sheetPart, rel) {
				continue
			}
			if mergedHyperlinks && matchRelType(rel.Type, relTypeHyperlink) && !keptOrigHLRIDs[rid] {
				continue
			}
			finalRels = append(finalRels, rel)
		}
	}
	for _, hl := range p.cellWriter.hyperlinks {
		if hl.rid != "" && hl.uri != "" {
			finalRels = append(finalRels, opcRel{
				ID:         hl.rid,
				Type:       p.wb.outRelType(relTypeHyperlink),
				Target:     hl.uri,
				TargetMode: "External",
			})
		}
	}
	p.cellWriter.hyperlinks = nil
	for _, img := range p.cellWriter.pendingCellImages {
		p.wb.opc.SetDefaultContentType(img.ext, img.mime)
		if !p.wb.opc.written[normalizeOPCPartName(img.path)] {
			if err := p.wb.opc.AddPart(img.path, "", img.data); err != nil {
				p.err = err
				return nil, err
			}
		}
	}
	p.cellWriter.pendingCellImages = nil
	p.overrides = nil
	p.appends = nil
	return finalRels, nil
}

// Close 封闭活跃工作表，写出workbook.xml、styles.xml、可选流式sharedStrings.xml与theme1.xml；若此前已出错则拒绝封口残缺包
// 返回: error 写出、封装或关闭错误
func (w *WorkbookStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带上下文封闭活跃工作表、写出工作簿部件（含模板保真、磁盘溢盘SST流式写出、内嵌图片/动态数组/复选框/对话式批注）并完成流式加密收尾
// 入参: ctx 取消上下文，nil采用Background
// 返回: error 取消、写出或流式加密收尾错误
func (w *WorkbookStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil {
		return nil
	}
	if w.closed {
		return w.err
	}
	if w.opc == nil || w.sink == nil {
		return os.ErrClosed
	}
	defer w.releaseTplReader()
	if ctx == nil {
		ctx = context.Background()
	}
	cleanupSST := func() {
		if w.ss != nil {
			_ = w.ss.close()
			w.ss = nil
		}
		w.cleanupWrittenParts()
	}
	abort := func(err error) error {
		w.err = err
		w.closed = true
		if w.curSheet != nil {
			w.curSheet.closed = true
			w.curSheet.flushed = true
			w.curSheet.rowBuf = nil
			w.curSheet.bw = nil
			if w.curSheet.snap != nil {
				w.curSheet.snap.close()
				w.curSheet.snap = nil
			}
			w.curSheet = nil
		}
		if w.curPatcher != nil {
			w.curPatcher.closed = true
			w.curPatcher.flushed = true
			w.curPatcher.overrides = nil
			w.curPatcher.appends = nil
			if w.curPatcher.materializedSnap != nil {
				w.curPatcher.materializedSnap.close()
				w.curPatcher.materializedSnap = nil
			}
			w.curPatcher.materializedRels = nil
			if w.curPatcher.cellWriter != nil {
				w.curPatcher.cellWriter.hyperlinks = nil
				w.curPatcher.cellWriter.pendingCellImages = nil
			}
			w.curPatcher = nil
		}
		for _, pp := range w.pendingPatchers {
			if pp != nil {
				pp.closed = true
				pp.flushed = true
				pp.overrides = nil
				pp.appends = nil
				if pp.materializedSnap != nil {
					pp.materializedSnap.close()
					pp.materializedSnap = nil
				}
				pp.materializedRels = nil
				if pp.cellWriter != nil {
					pp.cellWriter.hyperlinks = nil
					pp.cellWriter.pendingCellImages = nil
				}
			}
		}
		w.pendingPatchers = nil
		cleanupSST()
		if w.sink != nil {
			if w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
				w.bytesWritten = w.sink.outCW.n
			}
			w.sink.Abort()
		}
		clear(w.cfg.encryption.Password)
		w.cfg.encryption.Password = nil
		return err
	}
	if w.err != nil {
		return abort(w.err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if w.tplMode && len(w.sheets) > 0 && (w.activeSheet < 0 || w.activeSheet >= len(w.sheets)) {
		w.activeSheet = 0
		w.hasActiveSheet = true
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
			return abort(err)
		}
	}
	if w.curPatcher != nil {
		if err := w.curPatcher.Flush(); err != nil {
			return abort(err)
		}
	}
	if !w.tplMode && len(w.sheets) == 0 {
		sw, err := w.NewSheet("Sheet1")
		if err != nil {
			return abort(err)
		}
		if err := sw.Flush(); err != nil {
			return abort(err)
		}
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	w.closed = true
	defer cleanupSST()
	if w.tplMode && w.tplPkg != nil {
		finalActiveIdx := w.activeSheet
		if finalActiveIdx < 0 || finalActiveIdx >= len(w.sheets) {
			finalActiveIdx = 0
		}
		patchNeedFixTabSel := len(w.tplDeletedSheetIDs) > 0 || w.hasActiveSheet || w.tabSelectedWritten
		for _, pp := range w.pendingPatchers {
			if err := ctx.Err(); err != nil {
				return abort(err)
			}
			if err := pp.writeToOPC(finalActiveIdx, patchNeedFixTabSel); err != nil {
				return abort(err)
			}
		}
		w.pendingPatchers = nil
		var outProps DocumentProperties
		if w.cfg.hasProps {
			var perr error
			outProps, perr = opcMergeCustomPropsFromPkgStrict(w.tplPkg, w.cfg.hasProps, w.cfg.props)
			if perr != nil {
				return abort(perr)
			}
		} else {
			var perr error
			outProps, perr = w.tplPkg.propertiesStrict()
			if perr != nil {
				return abort(perr)
			}
			if outProps.Application == "" {
				outProps.Application = "xiaoqidun/ooxgo"
			}
		}
		w.opc.SetProperties(outProps)
		wbPath := w.tplWBPath
		if wbPath == "" {
			wbPath = "xl/workbook.xml"
		}
		if wbPath != "xl/workbook.xml" || w.tplStrict {
			w.opc.AddRootRel("rId1", w.outRelType(relTypeOfficeDocument), wbPath)
		}
		usedRootRIDs := map[string]bool{"rId1": true}
		if w.tplStrict {
			nextRootRID := 2
			if err := w.addPartXML("docProps/core.xml", ctCoreProps, buildCorePropsXML(outProps)); err != nil {
				return abort(err)
			}
			ridCore := "rId" + strconv.Itoa(nextRootRID)
			w.opc.AddRootRel(ridCore, relTypeCoreProps, "docProps/core.xml")
			usedRootRIDs[ridCore] = true
			nextRootRID++
			if outProps.hasAppProps() {
				if err := w.addPartXML("docProps/app.xml", ctExtProps, buildAppPropsXML(outProps)); err != nil {
					return abort(err)
				}
				ridApp := "rId" + strconv.Itoa(nextRootRID)
				w.opc.AddRootRel(ridApp, w.outRelType(relTypeExtProps), "docProps/app.xml")
				usedRootRIDs[ridApp] = true
				nextRootRID++
			}
			if len(outProps.Custom) > 0 {
				if err := w.addPartXML("docProps/custom.xml", ctCustomProps, buildCustomPropsXML(outProps.Custom)); err != nil {
					return abort(err)
				}
				ridCustom := "rId" + strconv.Itoa(nextRootRID)
				w.opc.AddRootRel(ridCustom, w.outRelType(relTypeCustomProps), "docProps/custom.xml")
				usedRootRIDs[ridCustom] = true
			}
		}
		var preservedRootRelTargets []string
		if origRootRels, rrErr := w.tplPkg.partRelsList(""); rrErr == nil {
			for _, rr := range origRootRels {
				if matchRelType(rr.Type, relTypeOfficeDocument) || matchRelType(rr.Type, relTypeStrictOfficeDocument) || matchRelType(rr.Type, relTypeCoreProps) || matchRelType(rr.Type, relTypeExtProps) || matchRelType(rr.Type, relTypeCustomProps) {
					continue
				}
				if isOPCSignatureRel(w.tplPkg, "", rr) {
					continue
				}
				if w.cfg.stripMacros && isOPCMacroRel(w.tplPkg, "", rr) {
					continue
				}
				if w.cfg.hasThumbnail && matchRelType(rr.Type, relTypeThumbnail) {
					continue
				}
				if !w.cfg.shouldPreserveOriginal() && !matchRelType(rr.Type, relTypeThumbnail) {
					continue
				}
				if !strings.EqualFold(rr.TargetMode, "External") && rr.Target != "" {
					tgt := normalizeOPCPartName(w.tplPkg.resolveTarget("", rr.Target))
					if tgt != "" && w.tplPkg.hasPart(tgt) {
						preservedRootRelTargets = append(preservedRootRelTargets, tgt)
					}
				}
				rid := rr.ID
				if rid == "" || usedRootRIDs[rid] {
					rid = ""
				} else {
					usedRootRIDs[rid] = true
				}
				w.opc.AddRootRel(rid, rr.Type, rr.Target)
			}
		}
		stylesPart := w.tplStylesPath
		if stylesPart == "" {
			stylesPart = "xl/styles.xml"
		}
		skipParts := map[string]bool{
			normalizeOPCPartName(wbPath):     true,
			normalizeOPCPartName(stylesPart): true,
			"xl/calcchain.xml":               true,
			"docprops/core.xml":              true,
			"docprops/app.xml":               true,
			"docprops/custom.xml":            true,
		}
		if ccRels, ccErr := w.tplPkg.relsByType(wbPath, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"); ccErr == nil {
			for _, rel := range ccRels {
				if ccTarget := normalizeOPCPartName(w.tplPkg.resolveTarget(wbPath, rel.Target)); ccTarget != "" {
					skipParts[ccTarget] = true
				}
			}
		}
		if w.cfg.hasThumbnail {
			for _, tp := range opcCollectThumbnailParts(w.tplPkg) {
				skipParts[tp] = true
			}
		}
		for k := range w.tplReplacedParts {
			skipParts[k] = true
		}
		for k := range w.tplPatchedParts {
			skipParts[k] = true
		}
		for k := range w.tplDeletedParts {
			skipParts[k] = true
		}
		var droppedSheets, keptSheets []string
		keptSheetIdxByPart := make(map[string]int, len(w.sheets))
		for k := range w.tplReplacedParts {
			if w.tplPkg.hasPart(k) {
				droppedSheets = append(droppedSheets, k)
			}
		}
		for k := range w.tplDeletedParts {
			if w.tplPkg.hasPart(k) {
				droppedSheets = append(droppedSheets, k)
			}
		}
		for si, sr := range w.sheets {
			np := normalizeOPCPartName(sr.partPath)
			if np != "" && w.tplPatchedParts[np] && !w.tplDeletedParts[np] {
				keptSheets = append(keptSheets, np)
				continue
			}
			if !sr.replaced && sr.partPath != "" {
				if !w.tplDeletedParts[np] {
					keptSheets = append(keptSheets, np)
					if !sr.isChartSheet {
						keptSheetIdxByPart[np] = si
					}
				}
			}
		}
		for orphan := range xlsxStreamCollectOrphanParts(w.tplPkg, wbPath, droppedSheets, keptSheets) {
			if !w.tplReusedMedia[orphan] {
				skipParts[orphan] = true
			}
		}
		sstPart := w.tplOrigSSTPath
		if sstPart == "" {
			sstPart = "xl/sharedStrings.xml"
		}
		rewriteSST := w.ss.hasItems() || w.tplSSTReusedTotal > 0
		if rewriteSST {
			skipParts[normalizeOPCPartName(sstPart)] = true
		}
		var customThemeBytes []byte
		customThemePath := ""
		if w.theme != nil {
			if tb, terr := w.theme.MarshalXMLBytes(); terr == nil && len(tb) > 0 {
				customThemeBytes = tb
				customThemePath = xlsxStreamFindTemplatePart(w.tplPkg, wbPath, relTypeTheme, "xl/theme/theme1.xml")
				if customThemePath == "" {
					customThemePath = "xl/theme/theme1.xml"
				}
				skipParts[normalizeOPCPartName(customThemePath)] = true
			}
		}
		cellImagesPart := w.tplCellImagesPath
		if cellImagesPart == "" {
			cellImagesPart = "xl/cellimages.xml"
		}
		personsPart := xlsxStreamFindTemplatePart(w.tplPkg, wbPath, xlsxRelPersons, "xl/persons/person.xml")
		if personsPart == "" {
			personsPart = "xl/persons/person.xml"
		}
		metaPart := w.tplOrigMetaPath
		if metaPart == "" {
			metaPart = "xl/metadata.xml"
		}
		rsPart := w.tplOrigRichStructPath
		if rsPart == "" {
			rsPart = "xl/richData/rdrichvaluestructure.xml"
		}
		rvPart := w.tplOrigRichValPath
		if rvPart == "" {
			rvPart = "xl/richData/rdrichvalue.xml"
		}
		rrPart := w.tplOrigRichRelPath
		if rrPart == "" {
			rrPart = "xl/richData/richValueRel.xml"
		}
		rewritePersons := len(w.allPersons) > w.tplOrigPersonCount
		rewriteWPS := len(w.wpsItems) > 0
		rewriteRich := len(w.richItems) > 0
		rewriteMeta := rewriteRich || (w.hasDynamicArray && w.tplOrigDACMIdx == 0)
		if rewriteWPS {
			skipParts[normalizeOPCPartName(cellImagesPart)] = true
		}
		if rewritePersons {
			skipParts[normalizeOPCPartName(personsPart)] = true
		}
		if rewriteMeta {
			skipParts[normalizeOPCPartName(metaPart)] = true
		}
		if rewriteRich {
			skipParts[normalizeOPCPartName(rsPart)] = true
			skipParts[normalizeOPCPartName(rvPart)] = true
			skipParts[normalizeOPCPartName(rrPart)] = true
		}
		fpbPart := w.tplFPBPath
		if fpbPart == "" {
			fpbPart = "xl/featurePropertyBag/featurePropertyBag.xml"
		}
		if w.sb.hasCheckbox {
			skipParts[normalizeOPCPartName(fpbPart)] = true
		}
		hasThemeRel, hasStylesRel, hasSSTRel := false, false, false
		hasWPSRel, hasPersonsRel, hasMetaRel := false, false, false
		hasRStructRel, hasRValRel, hasRRelRel, hasFPBRel := false, false, false, false
		if wbRels, rerr := w.tplPkg.relsFor(wbPath); rerr == nil {
			for _, rid := range xlsxSortedRelIDs(wbRels) {
				rel := wbRels[rid]
				if w.tplDeletedWBRIDs[rid] {
					continue
				}
				if isOPCSignatureRel(w.tplPkg, wbPath, rel) {
					continue
				}
				if w.cfg.stripMacros && (isOPCMacroRel(w.tplPkg, wbPath, rel) || xlsxIsMacroOrDialogSheetRel(w.tplPkg, wbPath, rel)) {
					continue
				}
				if matchRelType(rel.Type, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain") {
					if ccTarget := normalizeOPCPartName(w.tplPkg.resolveTarget(wbPath, rel.Target)); ccTarget != "" {
						skipParts[ccTarget] = true
					}
					continue
				}
				if matchRelType(rel.Type, relTypeTheme) {
					hasThemeRel = true
				} else if matchRelType(rel.Type, xlsxRelStyles) {
					hasStylesRel = true
				} else if matchRelType(rel.Type, xlsxRelSharedStrings) {
					hasSSTRel = true
				} else if matchRelType(rel.Type, xlsxRelWPSCellImages) {
					hasWPSRel = true
				} else if matchRelType(rel.Type, xlsxRelPersons) {
					hasPersonsRel = true
				} else if matchRelType(rel.Type, xlsxRelMetadata) {
					hasMetaRel = true
				} else if matchRelType(rel.Type, xlsxRelRichValueStruct) {
					hasRStructRel = true
				} else if matchRelType(rel.Type, xlsxRelRichValue) {
					hasRValRel = true
				} else if matchRelType(rel.Type, xlsxRelRichValueRel) {
					hasRRelRel = true
				} else if matchRelType(rel.Type, xlsxRelFeaturePropertyBag) {
					hasFPBRel = true
				}
				w.opc.AddPartRel(wbPath, rid, rel.Type, rel.Target, rel.TargetMode)
			}
		}
		for _, sr := range w.tplAddedSheets {
			if w.tplDeletedSheetIDs[sr.origSheetID] {
				continue
			}
			rt := xlsxRelWorksheet
			if sr.isChartSheet {
				rt = xlsxRelChartsheet
			}
			w.opc.AddPartRel(wbPath, sr.origRID, w.outRelType(rt), sr.relTarget, "")
		}
		allocTplWBRID := func() string {
			id := "rId" + strconv.Itoa(w.tplNextWBRID)
			w.tplNextWBRID++
			return id
		}
		if !hasStylesRel {
			w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelStyles), strings.TrimPrefix(stylesPart, "xl/"), "")
		}
		if rewriteSST {
			if !hasSSTRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelSharedStrings), strings.TrimPrefix(sstPart, "xl/"), "")
			}
			pw, err := w.opc.CreatePart(sstPart, xlsxCTSharedStrings)
			if err != nil {
				return abort(err)
			}
			if err := w.ss.writeMergedXMLTo(pw, w.tplOrigSSTOpenTag, w.tplOrigSSTCloseTag, w.tplOrigSSTBody, w.tplOrigSSTTail, w.tplOrigSSTCount, w.tplOrigSSTUnique, w.tplSSTReusedTotal, w.outMainNS()); err != nil {
				return abort(err)
			}
		}
		var addedPCs []xlsxPivotCacheWriteRef
		for _, pc := range w.pivotCacheRefs {
			rid := allocTplWBRID()
			w.opc.AddPartRel(wbPath, rid, w.outRelType(xlsxRelPivotCacheDef), pc.rid, "")
			addedPCs = append(addedPCs, xlsxPivotCacheWriteRef{cacheID: pc.cacheID, rid: rid})
		}
		var addedSlicerRIDs []string
		for _, tgt := range w.slicerCacheTargets {
			rid := allocTplWBRID()
			w.opc.AddPartRel(wbPath, rid, w.outRelType(xlsxRelSlicerCache), tgt, "")
			addedSlicerRIDs = append(addedSlicerRIDs, rid)
		}
		var addedTimelineRIDs []string
		for _, tgt := range w.timelineCacheTargets {
			rid := allocTplWBRID()
			w.opc.AddPartRel(wbPath, rid, w.outRelType(xlsxRelTimelineCache), tgt, "")
			addedTimelineRIDs = append(addedTimelineRIDs, rid)
		}
		if len(customThemeBytes) > 0 {
			if !hasThemeRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(relTypeTheme), strings.TrimPrefix(customThemePath, "xl/"), "")
			}
			if err := w.addPartXML(customThemePath, xlsxCTTheme, customThemeBytes); err != nil {
				return abort(err)
			}
		}
		if rewriteWPS {
			if !hasWPSRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelWPSCellImages), strings.TrimPrefix(cellImagesPart, "xl/"), "")
			}
			mergedCI, newRIDs := xlsxStreamMergeTemplateCellImagesXML(w.tplOrigCellImagesXML, w.wpsItems, w.tplOrigWPSNextObjID, w.tplOrigWPSNextRID)
			if err := w.addPartXML(cellImagesPart, xlsxCTWPSCellImages, mergedCI); err != nil {
				return abort(err)
			}
			if w.tplCellImagesPath != "" {
				if origRels, rerr := w.tplPkg.relsFor(w.tplCellImagesPath); rerr == nil {
					for _, rid := range xlsxSortedRelIDs(origRels) {
						rel := origRels[rid]
						w.opc.AddPartRel(cellImagesPart, rid, rel.Type, rel.Target, rel.TargetMode)
					}
				}
			}
			for wi, it := range w.wpsItems {
				w.opc.AddPartRel(cellImagesPart, newRIDs[wi], w.outRelType(relTypeImage), it.mediaTarget, "")
			}
		}
		if rewritePersons {
			if !hasPersonsRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelPersons), strings.TrimPrefix(personsPart, "xl/"), "")
			}
			if err := w.addPartXML(personsPart, xlsxCTPersons, xlsxBuildPersonsXML(w.allPersons)); err != nil {
				return abort(err)
			}
		}
		if rewriteMeta {
			if !hasMetaRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelMetadata), strings.TrimPrefix(metaPart, "xl/"), "")
			}
			rvBaseCnt := w.tplOrigRichValCount
			if len(w.tplOrigRichValXML) == 0 {
				rvBaseCnt = 0
			}
			mergedMeta := xlsxStreamMergeTemplateMetadataXML(w.tplOrigMetaXML, w.hasDynamicArray, w.tplOrigDACMIdx, false, w.tplOrigPyCMIdx, w.tplOrigCMCount, w.tplOrigVMCount, rvBaseCnt, len(w.richItems))
			if err := w.addPartXML(metaPart, xlsxCTMetadata, mergedMeta); err != nil {
				return abort(err)
			}
		}
		if rewriteRich {
			structXML, rvXML, relXML, newRIDs := xlsxStreamMergeTemplateRichDataParts(w.tplOrigRichStructXML, w.tplOrigRichValXML, w.tplOrigRichRelXML, w.tplOrigRichStructCount, w.tplOrigRichImgStruct, w.tplOrigRichImgKeys, w.tplOrigRichValCount, w.tplOrigRichRelCount, w.tplOrigRichNextRID, w.richItems)
			if !hasRStructRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelRichValueStruct), strings.TrimPrefix(rsPart, "xl/"), "")
			}
			if !hasRValRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelRichValue), strings.TrimPrefix(rvPart, "xl/"), "")
			}
			if !hasRRelRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelRichValueRel), strings.TrimPrefix(rrPart, "xl/"), "")
			}
			if err := w.addPartXML(rsPart, xlsxCTRichValueStruct, structXML); err != nil {
				return abort(err)
			}
			if err := w.addPartXML(rvPart, xlsxCTRichValue, rvXML); err != nil {
				return abort(err)
			}
			if err := w.addPartXML(rrPart, xlsxCTRichValueRel, relXML); err != nil {
				return abort(err)
			}
			if w.tplOrigRichRelPath != "" {
				if origRels, rerr := w.tplPkg.relsFor(w.tplOrigRichRelPath); rerr == nil {
					for _, rid := range xlsxSortedRelIDs(origRels) {
						rel := origRels[rid]
						w.opc.AddPartRel(rrPart, rid, rel.Type, rel.Target, rel.TargetMode)
					}
				}
			}
			for ri, it := range w.richItems {
				w.opc.AddPartRel(rrPart, newRIDs[ri], w.outRelType(relTypeImage), it.mediaTarget, "")
			}
		}
		if w.sb.hasCheckbox {
			if !hasFPBRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), w.outRelType(xlsxRelFeaturePropertyBag), strings.TrimPrefix(fpbPart, "xl/"), "")
			}
			var fpbXML []byte
			if len(w.tplOrigFPBXML) > 0 {
				merged, bagIdx := xlsxMergeFeaturePropertyBagXML(w.tplOrigFPBXML)
				fpbXML = merged
				w.sb.checkboxBagID = bagIdx
			} else {
				fpbXML = xlsxBuildFeaturePropertyBagXML()
				w.sb.checkboxBagID = 1
			}
			if err := w.addPartXML(fpbPart, xlsxCTFeaturePropertyBag, fpbXML); err != nil {
				return abort(err)
			}
		}
		finalWBCT := resolveMainContentType(FormatXLSX, w.cfg, w.tplWBContentType)
		finalWBXML, wbPatchErr := xlsxStreamPatchTemplateWorkbookXML(w.tplOrigWBXML, w.tplAddedSheets, w, addedPCs, addedSlicerRIDs, addedTimelineRIDs)
		if wbPatchErr != nil {
			return abort(wbPatchErr)
		}
		if err := w.opc.AddPart(wbPath, finalWBCT, finalWBXML); err != nil {
			return abort(err)
		}
		finalStyles, stErr := xlsxStreamMergeTemplateStylesXMLErrWithPkg(w.tplOrigStylesXML, w.sb, w.tplOrigXfCount, w.tplOrigFontCount, w.tplOrigFillCount, w.tplOrigBorderCount, w.tplOrigDXFCount, w.tplOrigNumFmtCount, w.tplOrigMaxNumFmtID, w.tplPkg)
		if stErr != nil {
			return abort(stErr)
		}
		if len(finalStyles) == 0 {
			finalStyles = w.sb.buildXML()
		}
		if err := w.addPartXML(stylesPart, xlsxCTStyles, finalStyles); err != nil {
			return abort(err)
		}
		var allowedParts map[string]bool
		if !w.cfg.shouldPreserveOriginal() {
			allowedParts = make(map[string]bool)
			var queue []string
			enqueue := func(p string) {
				np := normalizeOPCPartName(p)
				if np == "" || allowedParts[np] {
					return
				}
				allowedParts[np] = true
				queue = append(queue, np)
			}
			for _, ks := range keptSheets {
				enqueue(ks)
			}
			for mp := range w.tplReusedMedia {
				enqueue(mp)
			}
			for _, rt := range preservedRootRelTargets {
				if !skipParts[rt] {
					enqueue(rt)
				}
			}
			if wbRels, rerr := w.tplPkg.relsFor(wbPath); rerr == nil {
				for _, rid := range xlsxSortedRelIDs(wbRels) {
					rel := wbRels[rid]
					if w.tplDeletedWBRIDs[rid] || strings.EqualFold(rel.TargetMode, "External") {
						continue
					}
					tgt := normalizeOPCPartName(w.tplPkg.resolveTarget(wbPath, rel.Target))
					if tgt != "" && !skipParts[tgt] {
						enqueue(tgt)
					}
				}
			}
			for len(queue) > 0 {
				cur := queue[0]
				queue = queue[1:]
				if rels, rerr := w.tplPkg.relsFor(cur); rerr == nil {
					for _, rid := range xlsxSortedRelIDs(rels) {
						rel := rels[rid]
						if strings.EqualFold(rel.TargetMode, "External") {
							continue
						}
						tgt := normalizeOPCPartName(w.tplPkg.resolveTarget(cur, rel.Target))
						if tgt != "" && !skipParts[tgt] {
							enqueue(tgt)
						}
					}
				}
			}
		}
		needFixTabSel := len(w.tplDeletedSheetIDs) > 0 || w.hasActiveSheet || w.tabSelectedWritten
		for _, part := range w.tplPkg.listParts() {
			if err := ctx.Err(); err != nil {
				return abort(err)
			}
			low := normalizeOPCPartName(part)
			if low == "" || low == "[content_types].xml" || strings.HasSuffix(low, ".rels") || skipParts[low] || isOPCSignaturePart(low) || w.tplPkg.isSignaturePart(part) {
				continue
			}
			if allowedParts != nil && !allowedParts[low] {
				continue
			}
			if w.cfg.stripMacros && (isOPCMacroPart(low) || xlsxIsMacroOrDialogSheetPart(low)) {
				continue
			}
			if len(w.cfg.vbaProject) > 0 && low == normalizeOPCPartName(resolveVBAPartPathForMain(wbPath)) {
				continue
			}
			ct := w.tplPkg.contentType(part)
			if isOPCSignatureContentType(ct) {
				continue
			}
			rc, oerr := w.tplPkg.openPart(part)
			if oerr != nil {
				return abort(oerr)
			}
			pw, cerr := w.opc.CreatePart(part, ct)
			if cerr != nil {
				_ = rc.Close()
				return abort(cerr)
			}
			if sIdx, isKeptSheet := keptSheetIdxByPart[low]; isKeptSheet && needFixTabSel {
				sbr := bufio.NewReaderSize(rc, xlsxStreamBufSize)
				headXML, sdTag, _, herr := xlsxStreamReadUntilSheetDataLimit(sbr, w.patchBufLimit())
				if herr != nil && !errors.Is(herr, io.EOF) {
					_ = rc.Close()
					return abort(herr)
				}
				wantSel := sIdx == finalActiveIdx && !w.tabSelectedWritten
				patchedHead := xlsxStreamPatchSheetViewTabSelected(headXML, wantSel)
				if wantSel {
					w.tabSelectedWritten = true
				}
				if _, werr := pw.Write(patchedHead); werr != nil {
					_ = rc.Close()
					return abort(werr)
				}
				if len(sdTag) > 0 {
					if _, werr := pw.Write(sdTag); werr != nil {
						_ = rc.Close()
						return abort(werr)
					}
				}
				if !errors.Is(herr, io.EOF) {
					if _, cpErr := io.Copy(pw, sbr); cpErr != nil {
						_ = rc.Close()
						return abort(cpErr)
					}
				}
				_ = rc.Close()
			} else {
				_, cpErr := io.Copy(pw, rc)
				_ = rc.Close()
				if cpErr != nil {
					return abort(cpErr)
				}
			}
			if prels, rerr := w.tplPkg.relsFor(part); rerr == nil && len(prels) > 0 {
				for _, rid := range xlsxSortedRelIDs(prels) {
					rel := prels[rid]
					if isOPCSignatureRel(w.tplPkg, part, rel) {
						continue
					}
					if w.cfg.stripMacros && (isOPCMacroRel(w.tplPkg, part, rel) || xlsxIsMacroOrDialogSheetRel(w.tplPkg, part, rel)) {
						continue
					}
					w.opc.AddPartRel(part, rid, rel.Type, rel.Target, rel.TargetMode)
				}
			}
		}
		if err := w.opc.ApplyExtra(w.cfg); err != nil {
			return abort(err)
		}
		if err := w.opc.Close(); err != nil {
			return abort(err)
		}
		n, err := w.sink.FinishContext(ctx)
		if err != nil {
			return abort(err)
		}
		w.bytesWritten = n
		return nil
	}
	metaSheets := make([]*Sheet, len(w.sheets))
	names := make([]string, len(w.sheets))
	for i, sr := range w.sheets {
		metaSheets[i] = &Sheet{Name: sr.name, IsChartSheet: sr.isChartSheet, PageSetup: sr.pageSetup, Hidden: sr.hidden, VeryHidden: sr.veryHidden}
		names[i] = sr.name
		rt := xlsxRelWorksheet
		if sr.isChartSheet {
			rt = xlsxRelChartsheet
		}
		w.opc.AddPartRel("xl/workbook.xml", "rId"+strconv.Itoa(i+1), rt, sr.relTarget, "")
	}
	activeSheet := w.activeSheet
	if activeSheet < 0 || activeSheet >= len(w.sheets) {
		activeSheet = 0
	}
	nextRID := len(w.sheets) + 1
	allocRID := func() string {
		id := "rId" + strconv.Itoa(nextRID)
		nextRID++
		return id
	}
	w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelStyles, "styles.xml", "")
	hasSS := w.ss.hasItems()
	if hasSS {
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelSharedStrings, "sharedStrings.xml", "")
	}
	w.opc.AddPartRel("xl/workbook.xml", allocRID(), relTypeTheme, "theme/theme1.xml", "")
	if len(w.wpsItems) > 0 {
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelWPSCellImages, "cellimages.xml", "")
	}
	if len(w.allPersons) > 0 {
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelPersons, "persons/person.xml", "")
	}
	if w.hasDynamicArray || len(w.richItems) > 0 {
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelMetadata, "metadata.xml", "")
	}
	if len(w.richItems) > 0 {
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelRichValueStruct, "richData/rdrichvaluestructure.xml", "")
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelRichValue, "richData/rdrichvalue.xml", "")
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelRichValueRel, "richData/richValueRel.xml", "")
	}
	if w.sb.hasCheckbox {
		w.opc.AddPartRel("xl/workbook.xml", allocRID(), xlsxRelFeaturePropertyBag, "featurePropertyBag/featurePropertyBag.xml", "")
	}
	var pcRefs []xlsxPivotCacheWriteRef
	for _, pc := range w.pivotCacheRefs {
		rid := allocRID()
		w.opc.AddPartRel("xl/workbook.xml", rid, xlsxRelPivotCacheDef, pc.rid, "")
		pcRefs = append(pcRefs, xlsxPivotCacheWriteRef{cacheID: pc.cacheID, rid: rid})
	}
	var slicerRIDs []string
	for _, tgt := range w.slicerCacheTargets {
		rid := allocRID()
		w.opc.AddPartRel("xl/workbook.xml", rid, xlsxRelSlicerCache, tgt, "")
		slicerRIDs = append(slicerRIDs, rid)
	}
	var timelineRIDs []string
	for _, tgt := range w.timelineCacheTargets {
		rid := allocRID()
		w.opc.AddPartRel("xl/workbook.xml", rid, xlsxRelTimelineCache, tgt, "")
		timelineRIDs = append(timelineRIDs, rid)
	}
	wbMeta := xlsxWorkbookWriteMeta{
		calcProps:         w.calcProps,
		codeName:          w.codeName,
		view:              w.view,
		pivotCaches:       pcRefs,
		slicerCacheRIDs:   slicerRIDs,
		timelineCacheRIDs: timelineRIDs,
	}
	wbCT := resolveMainContentType(FormatXLSX, w.cfg, ctExcelMain)
	wbXML, wbErr := xlsxBuildWorkbookXML(metaSheets, names, w.definedNames, w.date1904, activeSheet, w.protection, w.fileSharing, wbMeta)
	if wbErr != nil {
		return abort(wbErr)
	}
	if err := w.opc.AddPart("xl/workbook.xml", wbCT, wbXML); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if err := w.opc.AddPart("xl/styles.xml", xlsxCTStyles, w.sb.buildXML()); err != nil {
		return abort(err)
	}
	if hasSS {
		if err := ctx.Err(); err != nil {
			return abort(err)
		}
		pw, err := w.opc.CreatePart("xl/sharedStrings.xml", xlsxCTSharedStrings)
		if err != nil {
			return abort(err)
		}
		if err := w.ss.writeXMLTo(pw); err != nil {
			return abort(err)
		}
	}
	themeXML := []byte(xlsxDefaultTheme1XML)
	if w.theme != nil {
		if tb, terr := w.theme.MarshalXMLBytes(); terr == nil && len(tb) > 0 {
			themeXML = tb
		}
	}
	if err := w.opc.AddPart("xl/theme/theme1.xml", xlsxCTTheme, themeXML); err != nil {
		return abort(err)
	}
	if len(w.wpsItems) > 0 {
		if err := w.opc.AddPart("xl/cellimages.xml", xlsxCTWPSCellImages, xlsxBuildWPSCellImagesXML(w.wpsItems)); err != nil {
			return abort(err)
		}
		for wi, it := range w.wpsItems {
			w.opc.AddPartRel("xl/cellimages.xml", "rId"+strconv.Itoa(wi+1), relTypeImage, it.mediaTarget, "")
		}
	}
	if len(w.allPersons) > 0 {
		if err := w.opc.AddPart("xl/persons/person.xml", xlsxCTPersons, xlsxBuildPersonsXML(w.allPersons)); err != nil {
			return abort(err)
		}
	}
	if w.hasDynamicArray || len(w.richItems) > 0 {
		if err := w.opc.AddPart("xl/metadata.xml", xlsxCTMetadata, xlsxBuildMetadataXML(w.hasDynamicArray, len(w.richItems))); err != nil {
			return abort(err)
		}
	}
	if len(w.richItems) > 0 {
		structXML, rvXML, relXML := xlsxBuildRichDataParts(w.richItems)
		if err := w.opc.AddPart("xl/richData/rdrichvaluestructure.xml", xlsxCTRichValueStruct, structXML); err != nil {
			return abort(err)
		}
		if err := w.opc.AddPart("xl/richData/rdrichvalue.xml", xlsxCTRichValue, rvXML); err != nil {
			return abort(err)
		}
		if err := w.opc.AddPart("xl/richData/richValueRel.xml", xlsxCTRichValueRel, relXML); err != nil {
			return abort(err)
		}
		for ri, it := range w.richItems {
			w.opc.AddPartRel("xl/richData/richValueRel.xml", "rId"+strconv.Itoa(ri+1), relTypeImage, it.mediaTarget, "")
		}
	}
	if w.sb.hasCheckbox {
		w.sb.checkboxBagID = 1
		if err := w.opc.AddPart("xl/featurePropertyBag/featurePropertyBag.xml", xlsxCTFeaturePropertyBag, xlsxBuildFeaturePropertyBagXML()); err != nil {
			return abort(err)
		}
	}
	if err := w.opc.ApplyExtra(w.cfg); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if err := w.opc.Close(); err != nil {
		return abort(err)
	}
	n, err := w.sink.FinishContext(ctx)
	if err != nil {
		return abort(err)
	}
	clear(w.cfg.encryption.Password)
	w.cfg.encryption.Password = nil
	w.bytesWritten = n
	return nil
}

// Abort 中止流式工作簿写出并释放临时加密文件、临时共享字符串溢盘文件与内部缓冲，绝不封口且已Close后为空操作
func (w *WorkbookStreamWriter) Abort() {
	if w == nil || w.closed {
		return
	}
	w.closed = true
	if w.curSheet != nil {
		w.curSheet.closed = true
		w.curSheet.flushed = true
		w.curSheet.rowBuf = nil
		w.curSheet.bw = nil
		if w.curSheet.snap != nil {
			w.curSheet.snap.close()
			w.curSheet.snap = nil
		}
		w.curSheet = nil
	}
	if w.curPatcher != nil {
		w.curPatcher.closed = true
		w.curPatcher.flushed = true
		w.curPatcher.overrides = nil
		w.curPatcher.appends = nil
		if w.curPatcher.materializedSnap != nil {
			w.curPatcher.materializedSnap.close()
			w.curPatcher.materializedSnap = nil
		}
		w.curPatcher.materializedRels = nil
		if w.curPatcher.cellWriter != nil {
			w.curPatcher.cellWriter.hyperlinks = nil
			w.curPatcher.cellWriter.pendingCellImages = nil
		}
		w.curPatcher = nil
	}
	for _, pp := range w.pendingPatchers {
		if pp != nil {
			pp.closed = true
			pp.flushed = true
			pp.overrides = nil
			pp.appends = nil
			if pp.materializedSnap != nil {
				pp.materializedSnap.close()
				pp.materializedSnap = nil
			}
			pp.materializedRels = nil
			if pp.cellWriter != nil {
				pp.cellWriter.hyperlinks = nil
				pp.cellWriter.pendingCellImages = nil
			}
		}
	}
	w.pendingPatchers = nil
	w.cleanupWrittenParts()
	if w.err == nil {
		w.err = os.ErrClosed
	}
	if w.opc != nil {
		w.opc.closed = true
	}
	if w.sink != nil {
		if w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
			w.bytesWritten = w.sink.outCW.n
		}
		w.sink.Abort()
	}
	clear(w.cfg.encryption.Password)
	w.cfg.encryption.Password = nil
	if w.ss != nil {
		_ = w.ss.close()
		w.ss = nil
	}
	w.sb = nil
	w.releaseTplReader()
}

// BytesWritten 返回流式工作簿实际写入底层目标流的精确字节数（中途出错或Abort后仍准确反映已写字节数）
// 返回: int64 已写入底层目标流的字节数
func (w *WorkbookStreamWriter) BytesWritten() int64 {
	if w == nil {
		return 0
	}
	if w.sink != nil && w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
		return w.sink.outCW.n
	}
	return w.bytesWritten
}

// checkOpen 校验流式工作表及所属工作簿均处于未关闭且无粘性错误的可写状态
// 返回: error 已关闭或首次粘性错误
func (s *SheetStreamWriter) checkOpen() error {
	if s == nil || s.closed || s.flushed || s.wb == nil || s.wb.closed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if s.wb.err != nil {
		return s.wb.err
	}
	return nil
}

// fail 记录首次流式工作表错误并同步粘性传播至所属WorkbookStreamWriter以阻断封口残缺包
// 入参: err 校验或IO错误
// 返回: error 原错误对象
func (s *SheetStreamWriter) fail(err error) error {
	if err == nil {
		return nil
	}
	if s.err == nil {
		s.err = err
	}
	if s.wb != nil && s.wb.err == nil {
		s.wb.err = err
	}
	return err
}

// checkColRange 校验列配置区间有效性并确认尚未写出任何数据行
// 入参: startCol 起始0基列号, endCol 结束0基列号
// 返回: error 状态或列区间越界错误
func (s *SheetStreamWriter) checkColRange(startCol, endCol int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("%w: cannot configure columns after writing rows", ErrInvalidReference))
	}
	const maxInt = int(^uint(0) >> 1)
	if startCol < 0 || endCol < startCol || endCol >= maxInt {
		return s.fail(fmt.Errorf("%w: invalid column range %d..%d", ErrOutOfRange, startCol, endCol))
	}
	return nil
}

// SetColWidthChars 按Excel字符宽度单位为0基闭区间[startCol,endCol]设置列宽，必须在写入首行前调用
// 入参: startCol 起始0基列号, endCol 结束0基列号, widthChars Excel字符单位列宽
// 返回: error 状态、列区间或宽度非法错误
func (s *SheetStreamWriter) SetColWidthChars(startCol, endCol int, widthChars float64) error {
	if err := s.checkColRange(startCol, endCol); err != nil {
		return err
	}
	if widthChars < 0 || math.IsNaN(widthChars) || math.IsInf(widthChars, 0) {
		return s.fail(fmt.Errorf("%w: invalid column width %v", ErrOutOfRange, widthChars))
	}
	spec := xlsxStreamColSpec{
		minCol:     startCol,
		maxCol:     endCol,
		widthChars: widthChars,
		hasWidth:   true,
	}
	if widthChars == 0 {
		spec.hidden = true
		spec.hasHidden = true
	}
	s.cols = append(s.cols, spec)
	return nil
}

// SetColWidthPt 按磅值单位为0基闭区间[startCol,endCol]设置列宽，必须在写入首行前调用
// 入参: startCol 起始0基列号, endCol 结束0基列号, widthPt 磅值单位列宽
// 返回: error 状态、列区间或宽度非法错误
func (s *SheetStreamWriter) SetColWidthPt(startCol, endCol int, widthPt float64) error {
	if err := s.checkColRange(startCol, endCol); err != nil {
		return err
	}
	if widthPt < 0 || math.IsNaN(widthPt) || math.IsInf(widthPt, 0) {
		return s.fail(fmt.Errorf("%w: invalid column width %v", ErrOutOfRange, widthPt))
	}
	chars := 0.0
	if widthPt > 0 {
		chars = xlsxColWidthPtToChars(widthPt, 0)
	}
	spec := xlsxStreamColSpec{
		minCol:     startCol,
		maxCol:     endCol,
		widthChars: chars,
		hasWidth:   true,
	}
	if widthPt == 0 {
		spec.hidden = true
		spec.hasHidden = true
	}
	s.cols = append(s.cols, spec)
	return nil
}

// SetColStyle 为0基闭区间[startCol,endCol]设置预注册列默认样式ID，必须在写入首行前调用
// 入参: startCol 起始0基列号, endCol 结束0基列号, styleID 预注册样式索引
// 返回: error 状态、列区间或样式索引非法错误
func (s *SheetStreamWriter) SetColStyle(startCol, endCol, styleID int) error {
	if err := s.checkColRange(startCol, endCol); err != nil {
		return err
	}
	if styleID < 0 || styleID > s.wb.maxValidStyleID() {
		return s.fail(fmt.Errorf("%w: style id %d", ErrOutOfRange, styleID))
	}
	s.cols = append(s.cols, xlsxStreamColSpec{
		minCol:   startCol,
		maxCol:   endCol,
		styleID:  styleID,
		hasStyle: true,
	})
	return nil
}

// SetColHidden 为0基闭区间[startCol,endCol]设置或取消列隐藏状态，必须在写入首行前调用
// 入参: startCol 起始0基列号, endCol 结束0基列号, hidden 是否隐藏列
// 返回: error 状态或列区间非法错误
func (s *SheetStreamWriter) SetColHidden(startCol, endCol int, hidden bool) error {
	if err := s.checkColRange(startCol, endCol); err != nil {
		return err
	}
	s.cols = append(s.cols, xlsxStreamColSpec{
		minCol:    startCol,
		maxCol:    endCol,
		hidden:    hidden,
		hasHidden: true,
	})
	return nil
}

// SetColOutlineLevel 为0基闭区间[startCol,endCol]设置列大纲分组级别(0..7)，必须在写入首行前调用
// 入参: startCol 起始0基列号, endCol 结束0基列号, level 大纲分组级别(0..7)
// 返回: error 状态、列区间或级别越界错误
func (s *SheetStreamWriter) SetColOutlineLevel(startCol, endCol, level int) error {
	if err := s.checkColRange(startCol, endCol); err != nil {
		return err
	}
	if level < 0 {
		return s.fail(fmt.Errorf("%w: outline level %d", ErrOutOfRange, level))
	}
	s.cols = append(s.cols, xlsxStreamColSpec{
		minCol:       startCol,
		maxCol:       endCol,
		outlineLevel: level,
		hasOutline:   true,
	})
	return nil
}

// SetColCollapsed 批量设置[startCol,endCol]列的折叠状态，必须在写入首行前调用
// 入参: startCol 起始0基列号, endCol 结束0基列号, collapsed 是否折叠
// 返回: error 状态或列区间越界错误
func (s *SheetStreamWriter) SetColCollapsed(startCol, endCol int, collapsed bool) error {
	if err := s.checkColRange(startCol, endCol); err != nil {
		return err
	}
	s.cols = append(s.cols, xlsxStreamColSpec{
		minCol:       startCol,
		maxCol:       endCol,
		collapsed:    collapsed,
		hasCollapsed: true,
	})
	return nil
}

// SetDimension 设置流式工作表的<dimension ref="..."/>元数据引用，必须在写入首行前调用
// 入参: ref 工作表数据维度引用
// 返回: error 状态或已开始写行错误
func (s *SheetStreamWriter) SetDimension(ref string) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("%w: cannot set dimension after writing rows", ErrInvalidReference))
	}
	s.dimension = strings.TrimSpace(ref)
	return nil
}

// SetOutlineSummary 在写入首行数据前配置流式工作表大纲汇总行与汇总列的方向（below=true摘要在下方，right=true摘要在右侧）
// 入参: below 行分组摘要是否位于下方, right 列分组摘要是否位于右侧
// 返回: error 状态错误或已在写行后调用错误
func (s *SheetStreamWriter) SetOutlineSummary(below, right bool) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("%w: outline summary must be set before writing rows", ErrInvalidReference))
	}
	b, r := below, right
	s.outlineSummaryBelow = &b
	s.outlineSummaryRight = &r
	return nil
}

// SetDefaultColWidthPt 在写入首行数据前设置流式工作表的默认列宽（单位磅）
// 入参: widthPt 默认列宽磅值（须大于0）
// 返回: error 状态、参数非法或已在写行后调用错误
func (s *SheetStreamWriter) SetDefaultColWidthPt(widthPt float64) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("%w: default col width must be set before writing rows", ErrInvalidReference))
	}
	if widthPt <= 0 || math.IsNaN(widthPt) || math.IsInf(widthPt, 0) {
		return s.fail(fmt.Errorf("%w: default col width %v", ErrInvalidArgument, widthPt))
	}
	s.defColWidthPt = widthPt
	return nil
}

// SetDefaultRowHeightPt 在写入首行数据前设置流式工作表的默认行高（单位磅）
// 入参: heightPt 默认行高磅值（须大于0）
// 返回: error 状态、参数非法或已在写行后调用错误
func (s *SheetStreamWriter) SetDefaultRowHeightPt(heightPt float64) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("%w: default row height must be set before writing rows", ErrInvalidReference))
	}
	if heightPt <= 0 || math.IsNaN(heightPt) || math.IsInf(heightPt, 0) {
		return s.fail(fmt.Errorf("%w: default row height %v", ErrInvalidArgument, heightPt))
	}
	s.defRowHeightPt = heightPt
	return nil
}

// SetTabColor 在写入首行数据前设置流式工作表标签页颜色（传nil清除标签颜色）
// 入参: c 标签颜色指针
// 返回: error 状态或已在写行后调用错误
func (s *SheetStreamWriter) SetTabColor(c *gfxgo.Color) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("%w: tab color must be set before writing rows", ErrInvalidReference))
	}
	if c == nil {
		s.cfg.tabColor = nil
		return nil
	}
	cp := *c
	s.cfg.tabColor = &cp
	return nil
}

// writeHeader 写出工作表开头XML直至<sheetData>开始标签
// 返回: error 写入工作表头XML错误
func (s *SheetStreamWriter) writeHeader() error {
	if s.headerWritten {
		return nil
	}
	if s.bw == nil {
		pw, err := s.wb.opc.CreatePart(s.sheetPart, xlsxCTWorksheet)
		if err != nil {
			return s.fail(err)
		}
		snap := &xlsxStreamPartSnapshot{wb: s.wb}
		s.snap = snap
		s.bw = bufio.NewWriterSize(&xlsxStreamTeeWriter{dst: pw, snap: snap}, xlsxStreamBufSize)
		if s.sheetIdx >= 0 && s.sheetIdx < len(s.wb.sheets) {
			s.wb.sheets[s.sheetIdx].writtenToOPC = true
		}
	}
	s.headerWritten = true
	ps := s.pageSetup
	useFit := ps.FitToPage
	hasOutlinePr := (s.outlineSummaryBelow != nil && !*s.outlineSummaryBelow) || (s.outlineSummaryRight != nil && !*s.outlineSummaryRight)
	buf := s.rowBuf[:0]
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<worksheet xmlns="`...)
	buf = append(buf, s.wb.outMainNS()...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, s.wb.outRelNS()...)
	buf = append(buf, `">`...)
	if useFit || s.cfg.tabColor != nil || hasOutlinePr {
		buf = append(buf, `<sheetPr>`...)
		if s.cfg.tabColor != nil {
			buf = append(buf, `<tabColor rgb="`...)
			buf = append(buf, xlsxColorToARGBHex(*s.cfg.tabColor)...)
			buf = append(buf, `"/>`...)
		}
		if hasOutlinePr {
			buf = append(buf, `<outlinePr`...)
			if s.outlineSummaryBelow != nil && !*s.outlineSummaryBelow {
				buf = append(buf, ` summaryBelow="0"`...)
			}
			if s.outlineSummaryRight != nil && !*s.outlineSummaryRight {
				buf = append(buf, ` summaryRight="0"`...)
			}
			buf = append(buf, `/>`...)
		}
		if useFit {
			buf = append(buf, `<pageSetUpPr fitToPage="1"/>`...)
		}
		buf = append(buf, `</sheetPr>`...)
	}
	if s.dimension != "" {
		buf = append(buf, `<dimension ref="`...)
		buf = appendXMLEscaped(buf, s.dimension)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `<sheetViews><sheetView workbookViewId="0"`...)
	if s.wb != nil && !s.wb.tabSelectedWritten && s.sheetIdx == s.wb.activeSheet {
		buf = append(buf, ` tabSelected="1"`...)
		s.wb.tabSelectedWritten = true
	}
	if !ps.ShowGridLines {
		buf = append(buf, ` showGridLines="0"`...)
	}
	var vw SheetView
	if s.cfg.view != nil {
		vw = *s.cfg.view
		if vw.ShowRowColHeaders != nil && !*vw.ShowRowColHeaders {
			buf = append(buf, ` showRowColHeaders="0"`...)
		}
		if vw.ShowZeros != nil && !*vw.ShowZeros {
			buf = append(buf, ` showZeros="0"`...)
		}
		if vw.ShowFormulas {
			buf = append(buf, ` showFormulas="1"`...)
		}
		if vw.ShowOutlineSymbols != nil && !*vw.ShowOutlineSymbols {
			buf = append(buf, ` showOutlineSymbols="0"`...)
		}
		if vw.RTL {
			buf = append(buf, ` rightToLeft="1"`...)
		}
		if vw.ZoomScale > 0 && vw.ZoomScale != 100 {
			buf = append(buf, ` zoomScale="`...)
			buf = strconv.AppendInt(buf, int64(vw.ZoomScale), 10)
			buf = append(buf, '"')
		}
		if vw.ViewMode != "" && !strings.EqualFold(vw.ViewMode, "normal") {
			buf = append(buf, ` view="`...)
			buf = appendXMLEscaped(buf, vw.ViewMode)
			buf = append(buf, '"')
		}
	}
	hasSplitPane := s.cfg.splitPane != nil && ((isFiniteFloat(s.cfg.splitPane.XSplit) && s.cfg.splitPane.XSplit > 0) || (isFiniteFloat(s.cfg.splitPane.YSplit) && s.cfg.splitPane.YSplit > 0) || s.cfg.splitPane.State != "")
	hasFreeze := !hasSplitPane && s.cfg.hasFreeze && (s.cfg.freezeRows > 0 || s.cfg.freezeCols > 0)
	hasSel := vw.ActiveCell != "" || vw.Selection != ""
	if hasSplitPane || hasFreeze || hasSel {
		buf = append(buf, '>')
		if hasSplitPane {
			sp := s.cfg.splitPane
			buf = append(buf, `<pane`...)
			if isFiniteFloat(sp.XSplit) && sp.XSplit > 0 {
				buf = append(buf, ` xSplit="`+xlsxFormatFloatTrim(sp.XSplit, 2)+`"`...)
			}
			if isFiniteFloat(sp.YSplit) && sp.YSplit > 0 {
				buf = append(buf, ` ySplit="`+xlsxFormatFloatTrim(sp.YSplit, 2)+`"`...)
			}
			if sp.TopLeftCell != "" {
				buf = append(buf, ` topLeftCell="`...)
				buf = appendXMLEscaped(buf, sp.TopLeftCell)
				buf = append(buf, '"')
			}
			if sp.ActivePane != "" {
				buf = append(buf, ` activePane="`...)
				buf = appendXMLEscaped(buf, sp.ActivePane)
				buf = append(buf, '"')
			}
			if sp.State != "" {
				buf = append(buf, ` state="`...)
				buf = appendXMLEscaped(buf, sp.State)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		} else if hasFreeze {
			buf = append(buf, `<pane`...)
			if s.cfg.freezeCols > 0 {
				buf = append(buf, ` xSplit="`...)
				buf = strconv.AppendInt(buf, int64(s.cfg.freezeCols), 10)
				buf = append(buf, '"')
			}
			if s.cfg.freezeRows > 0 {
				buf = append(buf, ` ySplit="`...)
				buf = strconv.AppendInt(buf, int64(s.cfg.freezeRows), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, ` topLeftCell="`...)
			buf = xlsxAppendCellRef(buf, s.cfg.freezeRows, s.cfg.freezeCols)
			activePane := "bottomLeft"
			if s.cfg.freezeRows > 0 && s.cfg.freezeCols > 0 {
				activePane = "bottomRight"
			} else if s.cfg.freezeCols > 0 {
				activePane = "topRight"
			}
			buf = append(buf, `" activePane="`+activePane+`" state="frozen"/>`...)
		}
		if hasSel {
			buf = append(buf, `<selection`...)
			if vw.ActiveCell != "" {
				buf = append(buf, ` activeCell="`...)
				buf = appendXMLEscaped(buf, vw.ActiveCell)
				buf = append(buf, '"')
			}
			sq := vw.Selection
			if sq == "" {
				sq = vw.ActiveCell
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
	defColPt := xlsxFinitePosOr(s.defColWidthPt, xlsxDefaultColWidthPt)
	defRowPt := xlsxFinitePosOr(s.defRowHeightPt, xlsxDefaultRowHeightPt)
	defColWChars := xlsxColWidthPtToChars(defColPt, 0)
	buf = append(buf, `<sheetFormatPr defaultColWidth="`...)
	buf = append(buf, xlsxFormatFloatTrim(defColWChars, 2)...)
	buf = append(buf, `" defaultRowHeight="`...)
	buf = append(buf, xlsxFormatFloatTrim(defRowPt, 2)...)
	if isFiniteFloat(s.defRowHeightPt) && s.defRowHeightPt > 0 {
		buf = append(buf, `" customHeight="1`...)
	}
	buf = append(buf, `"/>`...)
	buf = xlsxStreamBuildColsXML(buf, s.cols, defColWChars)
	buf = append(buf, `<sheetData>`...)
	s.cols = nil
	s.rowBuf = buf
	_, err := s.bw.Write(buf)
	return s.fail(err)
}

// appendStreamCellXML 将单个流式单元格序列化为<c>节点（含动态数组/CSE/共享公式、内嵌图片、复选框与可选命名空间前缀）并追加至行缓冲区
// 入参: buf 目标行缓冲区, row 零基行号, col 零基列号, cell 流式单元格数据, maxStyleID 当前最大有效样式索引指针
// 返回: []byte 追加单元格XML后的字节切片
func (s *SheetStreamWriter) appendStreamCellXML(buf []byte, row, col int, cell *SheetStreamCell, maxStyleID *int) []byte {
	start := len(buf)
	buf = s.appendStreamCellXMLRaw(buf, row, col, cell, maxStyleID)
	if s.xmlTagPfx != "" && len(buf) > start {
		prefixed := xlsxStreamPrefixXMLTags(buf[start:], s.xmlTagPfx)
		buf = append(buf[:start], prefixed...)
	}
	return buf
}

// appendStreamCellXMLRaw 将单个流式单元格按无前缀SpreadsheetML序列化为<c>节点并追加至行缓冲区
// 入参: buf 目标行缓冲区, row 零基行号, col 零基列号, cell 流式单元格数据, maxStyleID 当前最大有效样式索引指针
// 返回: []byte 追加单元格XML后的字节切片
func (s *SheetStreamWriter) appendStreamCellXMLRaw(buf []byte, row, col int, cell *SheetStreamCell, maxStyleID *int) []byte {
	if cell.Formula == "" && cell.FormulaType == "" && len(cell.RichText) == 0 && cell.Phonetic == "" && cell.Image == nil && !cell.IsCheckbox && !cell.DynamicArray && cell.LinkURI == "" && cell.LinkLocation == "" {
		styleID := cell.StyleID
		if styleID < 0 || styleID > *maxStyleID {
			styleID = 0
		}
		if cell.Value == nil {
			if styleID == 0 {
				return buf
			}
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			buf = append(buf, `" s="`...)
			buf = strconv.AppendInt(buf, int64(styleID), 10)
			return append(buf, `"/>`...)
		}
		switch v := cell.Value.(type) {
		case int:
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			buf = append(buf, `"><v>`...)
			buf = strconv.AppendInt(buf, int64(v), 10)
			return append(buf, `</v></c>`...)
		case int64:
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			buf = append(buf, `"><v>`...)
			buf = strconv.AppendInt(buf, v, 10)
			return append(buf, `</v></c>`...)
		case float64:
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			if math.IsNaN(v) || math.IsInf(v, 0) {
				return append(buf, `" t="e"><v>#NUM!</v></c>`...)
			}
			buf = append(buf, `"><v>`...)
			buf = strconv.AppendFloat(buf, v, 'g', 15, 64)
			return append(buf, `</v></c>`...)
		case string:
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			if s.cfg.useSharedStrings {
				ssIdx := s.wb.addSharedString(v)
				buf = append(buf, `" t="s"><v>`...)
				buf = strconv.AppendInt(buf, int64(ssIdx), 10)
				return append(buf, `</v></c>`...)
			}
			buf = append(buf, `" t="inlineStr">`...)
			buf = xlsxStreamAppendInlineStringXML(buf, v, "")
			return append(buf, `</c>`...)
		case bool:
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			if v {
				return append(buf, `" t="b"><v>1</v></c>`...)
			}
			return append(buf, `" t="b"><v>0</v></c>`...)
		case []byte:
			sv := string(v)
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			if s.cfg.useSharedStrings {
				ssIdx := s.wb.addSharedString(sv)
				buf = append(buf, `" t="s"><v>`...)
				buf = strconv.AppendInt(buf, int64(ssIdx), 10)
				return append(buf, `</v></c>`...)
			}
			buf = append(buf, `" t="inlineStr">`...)
			buf = xlsxStreamAppendInlineStringXML(buf, sv, "")
			return append(buf, `</c>`...)
		case xlsxStreamErrorVal:
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			buf = append(buf, `" t="e"><v>`...)
			buf = appendXMLEscaped(buf, string(v))
			return append(buf, `</v></c>`...)
		case xlsxStreamDateSerial:
			fv := float64(v)
			if !isFiniteFloat(fv) {
				buf = append(buf, `<c r="`...)
				buf = xlsxAppendCellRef(buf, row, col)
				if styleID > 0 {
					buf = append(buf, `" s="`...)
					buf = strconv.AppendInt(buf, int64(styleID), 10)
				}
				return append(buf, `" t="e"><v>#NUM!</v></c>`...)
			}
			withTime := math.Abs(fv-math.Floor(fv)) > 1e-9
			styleID = s.wb.ensureDateStyleID(styleID, withTime)
			*maxStyleID = s.wb.maxValidStyleID()
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			buf = append(buf, `"><v>`...)
			buf = append(buf, xlsxFormatFloatTrim(fv, 10)...)
			return append(buf, `</v></c>`...)
		case time.Time:
			if v.IsZero() {
				if styleID == 0 {
					return buf
				}
				buf = append(buf, `<c r="`...)
				buf = xlsxAppendCellRef(buf, row, col)
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
				return append(buf, `"/>`...)
			}
			withTime := v.Hour() != 0 || v.Minute() != 0 || v.Second() != 0 || v.Nanosecond() != 0
			if xlsxTimeBeforeEpoch(v, s.wb.date1904) {
				sv := v.Format("2006-01-02")
				if withTime {
					sv = v.Format("2006-01-02 15:04:05")
				}
				buf = append(buf, `<c r="`...)
				buf = xlsxAppendCellRef(buf, row, col)
				if styleID > 0 {
					buf = append(buf, `" s="`...)
					buf = strconv.AppendInt(buf, int64(styleID), 10)
				}
				if s.cfg.useSharedStrings {
					ssIdx := s.wb.addSharedString(sv)
					buf = append(buf, `" t="s"><v>`...)
					buf = strconv.AppendInt(buf, int64(ssIdx), 10)
					return append(buf, `</v></c>`...)
				}
				buf = append(buf, `" t="inlineStr">`...)
				buf = xlsxStreamAppendInlineStringXML(buf, sv, "")
				return append(buf, `</c>`...)
			}
			dateSerial := xlsxTimeToSerial(v, s.wb.date1904)
			styleID = s.wb.ensureDateStyleID(styleID, withTime)
			*maxStyleID = s.wb.maxValidStyleID()
			buf = append(buf, `<c r="`...)
			buf = xlsxAppendCellRef(buf, row, col)
			if styleID > 0 {
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, int64(styleID), 10)
			}
			buf = append(buf, `"><v>`...)
			buf = append(buf, xlsxFormatFloatTrim(dateSerial, 10)...)
			return append(buf, `</v></c>`...)
		}
	}
	if cell.LinkURI != "" || cell.LinkLocation != "" {
		hl := xlsxStreamHyperlink{row: row, col: col, tooltip: cell.LinkTooltip}
		if cell.LinkLocation != "" {
			hl.location = strings.TrimPrefix(cell.LinkLocation, "#")
		}
		if cell.LinkURI != "" {
			if strings.HasPrefix(cell.LinkURI, "#") {
				if hl.location == "" {
					hl.location = strings.TrimPrefix(cell.LinkURI, "#")
				}
			} else {
				hl.uri = cell.LinkURI
				if strings.Contains(hl.uri, "#") {
					hl.location = ""
				}
				hl.rid = "rId" + strconv.Itoa(s.nextRID)
				s.nextRID++
			}
		}
		s.hyperlinks = append(s.hyperlinks, hl)
	}
	formula := strings.TrimPrefix(strings.TrimSpace(cell.Formula), "=")
	hasFormula := formula != "" || strings.EqualFold(cell.FormulaType, "shared") || strings.EqualFold(cell.FormulaType, "dataTable")
	styleID := cell.StyleID
	if styleID < 0 || styleID > *maxStyleID {
		styleID = 0
	}
	if cell.IsCheckbox {
		styleID = s.wb.ensureCheckboxStyleID(styleID)
		*maxStyleID = s.wb.maxValidStyleID()
	}
	var vmIdx int
	var wpsImgID string
	if cell.Image != nil && len(cell.Image.Data) > 0 {
		v, wid, pending := s.wb.registerCellImage(cell.Image)
		vmIdx = v
		wpsImgID = wid
		if pending.path != "" {
			s.pendingCellImages = append(s.pendingCellImages, pending)
		}
	}
	cmIdx := 0
	if cell.DynamicArray {
		s.wb.hasDynamicArray = true
		cmIdx = s.wb.dynamicArrayCMIndex()
	}
	val := cell.Value
	var dateSerial float64
	isDateVal := false
	if ds, ok := val.(xlsxStreamDateSerial); ok {
		fv := float64(ds)
		if isFiniteFloat(fv) {
			isDateVal = true
			dateSerial = fv
			withTime := math.Abs(fv-math.Floor(fv)) > 1e-9
			styleID = s.wb.ensureDateStyleID(styleID, withTime)
			*maxStyleID = s.wb.maxValidStyleID()
		} else {
			val = xlsxStreamErrorVal("#NUM!")
		}
	} else if tv, ok := val.(time.Time); ok {
		if tv.IsZero() {
			val = nil
		} else {
			withTime := tv.Hour() != 0 || tv.Minute() != 0 || tv.Second() != 0 || tv.Nanosecond() != 0
			if xlsxTimeBeforeEpoch(tv, s.wb.date1904) {
				if withTime {
					val = tv.Format("2006-01-02 15:04:05")
				} else {
					val = tv.Format("2006-01-02")
				}
			} else {
				isDateVal = true
				dateSerial = xlsxTimeToSerial(tv, s.wb.date1904)
				styleID = s.wb.ensureDateStyleID(styleID, withTime)
				*maxStyleID = s.wb.maxValidStyleID()
			}
		}
	}
	if val == nil && !hasFormula && len(cell.RichText) == 0 && styleID == 0 && vmIdx == 0 && cmIdx == 0 && wpsImgID == "" && !cell.IsCheckbox && cell.LinkURI == "" && cell.LinkLocation == "" {
		return buf
	}
	buf = append(buf, `<c r="`...)
	buf = xlsxAppendCellRef(buf, row, col)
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
	if wpsImgID != "" {
		dispFormula := formula
		if curID, okDisp := xlsxExtractDispImgID(dispFormula); !okDisp || curID != wpsImgID {
			dispFormula = `DISPIMG("` + strings.ReplaceAll(wpsImgID, `"`, `""`) + `",1)`
		}
		buf = append(buf, ` t="str"><f>`...)
		buf = xlsxAppendXStringXML(buf, dispFormula)
		return append(buf, `</f><v></v></c>`...)
	}
	if vmIdx > 0 && !hasFormula && val == nil {
		return append(buf, ` t="e"><v>#VALUE!</v></c>`...)
	}
	appendFormula := func() {
		if !hasFormula {
			return
		}
		fType := cell.FormulaType
		fRef := cell.FormulaRef
		if cell.DynamicArray {
			fType = "array"
			if fRef == "" {
				fRef = xlsxFormatCellRef(row, col)
			}
		}
		if strings.EqualFold(fType, "shared") {
			buf = append(buf, `<f t="shared"`...)
			if fRef != "" {
				buf = append(buf, ` ref="`...)
				buf = appendXMLEscaped(buf, fRef)
				buf = append(buf, '"')
			}
			buf = append(buf, ` si="`...)
			buf = strconv.AppendInt(buf, int64(max(0, cell.FormulaSharedIndex)), 10)
			buf = append(buf, '"')
			if formula == "" {
				buf = append(buf, `/>`...)
				return
			}
			buf = append(buf, '>')
			buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(formula))
			buf = append(buf, `</f>`...)
			return
		}
		if strings.EqualFold(fType, "dataTable") {
			buf = append(buf, `<f t="dataTable"`...)
			if cell.DataTable2D {
				buf = append(buf, ` dt2D="1"`...)
			}
			if cell.DataTableRow {
				buf = append(buf, ` dtr="1"`...)
			}
			if cell.DataTableDel1 {
				buf = append(buf, ` del1="1"`...)
			}
			if cell.DataTableDel2 {
				buf = append(buf, ` del2="1"`...)
			}
			if cell.DataTableR1 != "" {
				buf = append(buf, ` r1="`...)
				buf = appendXMLEscaped(buf, cell.DataTableR1)
				buf = append(buf, '"')
			}
			if cell.DataTableR2 != "" {
				buf = append(buf, ` r2="`...)
				buf = appendXMLEscaped(buf, cell.DataTableR2)
				buf = append(buf, '"')
			}
			if fRef != "" {
				buf = append(buf, ` ref="`...)
				buf = appendXMLEscaped(buf, fRef)
				buf = append(buf, '"')
			}
			if formula != "" {
				buf = append(buf, '>')
				buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(formula))
				buf = append(buf, `</f>`...)
			} else {
				buf = append(buf, `/>`...)
			}
			return
		}
		buf = append(buf, `<f`...)
		if fType != "" && !strings.EqualFold(fType, "normal") {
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
		buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(formula))
		buf = append(buf, `</f>`...)
	}
	appendStringCell := func(strVal string) {
		if hasFormula {
			buf = append(buf, ` t="str">`...)
			appendFormula()
			buf = append(buf, `<v>`...)
			buf = xlsxAppendXStringXML(buf, strVal)
			buf = append(buf, `</v></c>`...)
			return
		}
		if s.cfg.useSharedStrings {
			ssIdx := s.wb.addSharedStringWithPhonetic(strVal, cell.Phonetic)
			buf = append(buf, ` t="s"><v>`...)
			buf = strconv.AppendInt(buf, int64(ssIdx), 10)
			buf = append(buf, `</v></c>`...)
			return
		}
		buf = append(buf, ` t="inlineStr">`...)
		buf = xlsxStreamAppendInlineStringXML(buf, strVal, cell.Phonetic)
		buf = append(buf, `</c>`...)
	}
	if len(cell.RichText) > 0 && !hasFormula {
		if s.cfg.useSharedStrings {
			ssIdx := s.wb.addSharedRichWithPhonetic(cell.RichText, cell.Phonetic)
			buf = append(buf, ` t="s"><v>`...)
			buf = strconv.AppendInt(buf, int64(ssIdx), 10)
			buf = append(buf, `</v></c>`...)
		} else {
			buf = append(buf, ` t="inlineStr"><is>`...)
			buf = xlsxWriteRichRunsXML(buf, cell.RichText)
			if cell.Phonetic != "" {
				baseLen := 0
				for _, r := range cell.RichText {
					baseLen += xlsxUTF16Len(r.Text)
				}
				buf = xlsxAppendPhoneticXML(buf, cell.Phonetic, baseLen)
			}
			buf = append(buf, `</is></c>`...)
		}
		return buf
	}
	if isDateVal {
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = append(buf, xlsxFormatFloatTrim(dateSerial, 10)...)
		buf = append(buf, `</v></c>`...)
		return buf
	}
	switch v := val.(type) {
	case nil:
		if hasFormula {
			buf = append(buf, '>')
			appendFormula()
			buf = append(buf, `</c>`...)
		} else {
			buf = append(buf, `/>`...)
		}
	case xlsxStreamErrorVal:
		buf = append(buf, ` t="e">`...)
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = appendXMLEscaped(buf, string(v))
		buf = append(buf, `</v></c>`...)
	case string:
		appendStringCell(v)
	case []byte:
		appendStringCell(string(v))
	case bool:
		buf = append(buf, ` t="b">`...)
		appendFormula()
		if v {
			buf = append(buf, `<v>1</v></c>`...)
		} else {
			buf = append(buf, `<v>0</v></c>`...)
		}
	case int:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendInt(buf, int64(v), 10)
		buf = append(buf, `</v></c>`...)
	case int8:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendInt(buf, int64(v), 10)
		buf = append(buf, `</v></c>`...)
	case int16:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendInt(buf, int64(v), 10)
		buf = append(buf, `</v></c>`...)
	case int32:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendInt(buf, int64(v), 10)
		buf = append(buf, `</v></c>`...)
	case int64:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendInt(buf, v, 10)
		buf = append(buf, `</v></c>`...)
	case uint:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendUint(buf, uint64(v), 10)
		buf = append(buf, `</v></c>`...)
	case uint8:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendUint(buf, uint64(v), 10)
		buf = append(buf, `</v></c>`...)
	case uint16:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendUint(buf, uint64(v), 10)
		buf = append(buf, `</v></c>`...)
	case uint32:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendUint(buf, uint64(v), 10)
		buf = append(buf, `</v></c>`...)
	case uint64:
		buf = append(buf, '>')
		appendFormula()
		buf = append(buf, `<v>`...)
		buf = strconv.AppendUint(buf, v, 10)
		buf = append(buf, `</v></c>`...)
	case float32:
		fv := float64(v)
		if math.IsNaN(fv) || math.IsInf(fv, 0) {
			buf = append(buf, ` t="e">`...)
			appendFormula()
			buf = append(buf, `<v>#NUM!</v></c>`...)
		} else {
			buf = append(buf, '>')
			appendFormula()
			buf = append(buf, `<v>`...)
			buf = strconv.AppendFloat(buf, fv, 'g', -1, 32)
			buf = append(buf, `</v></c>`...)
		}
	case float64:
		if math.IsNaN(v) || math.IsInf(v, 0) {
			buf = append(buf, ` t="e">`...)
			appendFormula()
			buf = append(buf, `<v>#NUM!</v></c>`...)
		} else {
			buf = append(buf, '>')
			appendFormula()
			buf = append(buf, `<v>`...)
			buf = strconv.AppendFloat(buf, v, 'g', 15, 64)
			buf = append(buf, `</v></c>`...)
		}
	case fmt.Stringer:
		appendStringCell(v.String())
	default:
		appendStringCell(fmt.Sprint(v))
	}
	return buf
}

// WriteRow 按严格递增的0基行号流式写入一行单元格并直接刷入底层缓冲ZIP流
// 入参: row 零基行号, cells 该行单元格切片, opts 行级样式与高度选项
// 返回: error 状态、行号越界、非递增或写入错误
func (s *SheetStreamWriter) WriteRow(row int, cells []SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	const maxInt = int(^uint(0) >> 1)
	if row < 0 || row >= maxInt {
		return s.fail(fmt.Errorf("%w: row index %d", ErrOutOfRange, row))
	}
	if len(cells) >= maxInt {
		return s.fail(fmt.Errorf("%w: col index %d", ErrOutOfRange, len(cells)-1))
	}
	if row <= s.lastRow {
		return s.fail(fmt.Errorf("%w: stream row %d must be strictly greater than previous row %d", ErrOutOfRange, row, s.lastRow))
	}
	var ro SheetStreamRowOptions
	for _, opt := range opts {
		if math.IsNaN(opt.HeightPt) || math.IsInf(opt.HeightPt, 0) || opt.HeightPt < 0 {
			return s.fail(fmt.Errorf("%w: row height %v", ErrInvalidArgument, opt.HeightPt))
		}
		if opt.OutlineLevel < 0 {
			return s.fail(fmt.Errorf("%w: outline level %d", ErrOutOfRange, opt.OutlineLevel))
		}
		if opt.HeightPt > 0 {
			ro.HeightPt = opt.HeightPt
		}
		if opt.CustomHeight {
			ro.CustomHeight = true
		}
		if opt.Hidden {
			ro.Hidden = true
		}
		if opt.Collapsed {
			ro.Collapsed = true
		}
		if opt.StyleID > 0 {
			ro.StyleID = opt.StyleID
		}
		if opt.OutlineLevel > 0 {
			ro.OutlineLevel = opt.OutlineLevel
		}
	}
	hasRowOpt := ro.HeightPt > 0 || ro.CustomHeight || ro.Hidden || ro.Collapsed || ro.StyleID > 0 || ro.OutlineLevel > 0
	hasAnyCell := false
	for i := range cells {
		if xlsxStreamCellHasContent(&cells[i]) {
			hasAnyCell = true
			break
		}
	}
	if !hasAnyCell && !hasRowOpt {
		s.lastRow = row
		return nil
	}
	if !s.headerWritten {
		if err := s.writeHeader(); err != nil {
			return err
		}
	}
	s.lastRow = row
	buf := s.rowBuf[:0]
	buf = append(buf, `<row r="`...)
	buf = strconv.AppendInt(buf, int64(row+1), 10)
	buf = append(buf, '"')
	maxStyleID := s.wb.maxValidStyleID()
	if ro.StyleID > 0 && ro.StyleID <= maxStyleID {
		buf = append(buf, ` s="`...)
		buf = strconv.AppendInt(buf, int64(ro.StyleID), 10)
		buf = append(buf, `" customFormat="1"`...)
	}
	if ro.HeightPt > 0 {
		buf = append(buf, ` ht="`...)
		buf = append(buf, xlsxFormatFloatTrim(ro.HeightPt, 2)...)
		buf = append(buf, '"')
	}
	if ro.CustomHeight {
		buf = append(buf, ` customHeight="1"`...)
	}
	if ro.Hidden {
		buf = append(buf, ` hidden="1"`...)
	}
	if ro.OutlineLevel > 0 {
		buf = append(buf, ` outlineLevel="`...)
		buf = strconv.AppendInt(buf, int64(ro.OutlineLevel), 10)
		buf = append(buf, '"')
	}
	if ro.Collapsed {
		buf = append(buf, ` collapsed="1"`...)
	}
	if !hasAnyCell {
		buf = append(buf, `/>`...)
		s.rowBuf = buf
		_, err := s.bw.Write(buf)
		return s.fail(err)
	}
	buf = append(buf, '>')
	for col := range cells {
		buf = s.appendStreamCellXML(buf, row, col, &cells[col], &maxStyleID)
	}
	buf = append(buf, `</row>`...)
	s.rowBuf = buf
	if s.wb.ss != nil && s.wb.ss.err != nil {
		return s.fail(s.wb.ss.err)
	}
	_, err := s.bw.Write(buf)
	return s.fail(err)
}

// WriteSparseRow 按严格递增的0基行号流式写入稀疏列映射（自动按列号升序跳空写出，零空隙分配）
// 入参: row 零基行号, cells 按0基列号索引的稀疏单元格映射, opts 行级样式与高度选项
// 返回: error 状态、行列越界、非递增或写入错误
func (s *SheetStreamWriter) WriteSparseRow(row int, cells map[int]SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	const maxInt = int(^uint(0) >> 1)
	if row < 0 || row >= maxInt {
		return s.fail(fmt.Errorf("%w: row index %d", ErrOutOfRange, row))
	}
	if row <= s.lastRow {
		return s.fail(fmt.Errorf("%w: stream row %d must be strictly greater than previous row %d", ErrOutOfRange, row, s.lastRow))
	}
	var ro SheetStreamRowOptions
	for _, opt := range opts {
		if math.IsNaN(opt.HeightPt) || math.IsInf(opt.HeightPt, 0) || opt.HeightPt < 0 {
			return s.fail(fmt.Errorf("%w: row height %v", ErrInvalidArgument, opt.HeightPt))
		}
		if opt.OutlineLevel < 0 {
			return s.fail(fmt.Errorf("%w: outline level %d", ErrOutOfRange, opt.OutlineLevel))
		}
		if opt.HeightPt > 0 {
			ro.HeightPt = opt.HeightPt
		}
		if opt.CustomHeight {
			ro.CustomHeight = true
		}
		if opt.Hidden {
			ro.Hidden = true
		}
		if opt.Collapsed {
			ro.Collapsed = true
		}
		if opt.StyleID > 0 {
			ro.StyleID = opt.StyleID
		}
		if opt.OutlineLevel > 0 {
			ro.OutlineLevel = opt.OutlineLevel
		}
	}
	colKeys := make([]int, 0, len(cells))
	for col, c := range cells {
		if col < 0 || col >= maxInt {
			return s.fail(fmt.Errorf("%w: col index %d", ErrOutOfRange, col))
		}
		if xlsxStreamCellHasContent(&c) {
			colKeys = append(colKeys, col)
		}
	}
	hasRowOpt := ro.HeightPt > 0 || ro.CustomHeight || ro.Hidden || ro.Collapsed || ro.StyleID > 0 || ro.OutlineLevel > 0
	if len(colKeys) == 0 && !hasRowOpt {
		s.lastRow = row
		return nil
	}
	sort.Ints(colKeys)
	if !s.headerWritten {
		if err := s.writeHeader(); err != nil {
			return err
		}
	}
	s.lastRow = row
	buf := s.rowBuf[:0]
	buf = append(buf, `<row r="`...)
	buf = strconv.AppendInt(buf, int64(row+1), 10)
	buf = append(buf, '"')
	maxStyleID := s.wb.maxValidStyleID()
	if ro.StyleID > 0 && ro.StyleID <= maxStyleID {
		buf = append(buf, ` s="`...)
		buf = strconv.AppendInt(buf, int64(ro.StyleID), 10)
		buf = append(buf, `" customFormat="1"`...)
	}
	if ro.HeightPt > 0 {
		buf = append(buf, ` ht="`...)
		buf = append(buf, xlsxFormatFloatTrim(ro.HeightPt, 2)...)
		buf = append(buf, '"')
	}
	if ro.CustomHeight {
		buf = append(buf, ` customHeight="1"`...)
	}
	if ro.Hidden {
		buf = append(buf, ` hidden="1"`...)
	}
	if ro.OutlineLevel > 0 {
		buf = append(buf, ` outlineLevel="`...)
		buf = strconv.AppendInt(buf, int64(ro.OutlineLevel), 10)
		buf = append(buf, '"')
	}
	if ro.Collapsed {
		buf = append(buf, ` collapsed="1"`...)
	}
	if len(colKeys) == 0 {
		buf = append(buf, `/>`...)
		s.rowBuf = buf
		_, err := s.bw.Write(buf)
		return s.fail(err)
	}
	buf = append(buf, '>')
	for _, col := range colKeys {
		cell := cells[col]
		buf = s.appendStreamCellXML(buf, row, col, &cell, &maxStyleID)
	}
	buf = append(buf, `</row>`...)
	s.rowBuf = buf
	if s.wb.ss != nil && s.wb.ss.err != nil {
		return s.fail(s.wb.ss.err)
	}
	_, err := s.bw.Write(buf)
	return s.fail(err)
}

// AddImage 登记流式工作表锚定图片，将在工作表Flush时自动写出drawing与媒体部件
// 入参: img 锚定图片定义
// 返回: error 状态或空图片数据错误
func (s *SheetStreamWriter) AddImage(img SheetImage) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if len(img.Data) == 0 {
		return s.fail(fmt.Errorf("%w: image data", ErrNilArgument))
	}
	cp := img
	cp.Data = append([]byte(nil), img.Data...)
	s.images = append(s.images, cp)
	return nil
}

// AddComment 登记流式工作表传统批注或现代对话式批注，将在工作表Flush时自动写出comments/threadedComments与VML部件
// 入参: c 单元格批注定义
// 返回: error 状态或坐标越界错误
func (s *SheetStreamWriter) AddComment(c SheetComment) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if c.Row < 0 || c.Col < 0 {
		return s.fail(fmt.Errorf("%w: comment coords (%d,%d)", ErrOutOfRange, c.Row, c.Col))
	}
	c.RichText = xlsxCloneRichRuns(c.RichText)
	c.Mentions = append([]SheetCommentMention(nil), c.Mentions...)
	if c.Threaded || c.ID != "" || c.ParentID != "" || c.PersonID != "" || c.Done || c.Date != "" {
		c.Threaded = true
		s.comments = append(s.comments, c)
		return nil
	}
	for i := range s.comments {
		if !s.comments[i].Threaded && s.comments[i].Row == c.Row && s.comments[i].Col == c.Col {
			s.comments[i] = c
			return nil
		}
	}
	s.comments = append(s.comments, c)
	return nil
}

// AddShape 登记流式工作表矢量形状（支持3D、WordArt与OMML公式），将在工作表Flush时写入drawing部件
// 入参: sh 矢量形状定义
// 返回: error 状态或锚点越界错误
func (s *SheetStreamWriter) AddShape(sh SheetShape) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if sh.FromCol < 0 || sh.FromRow < 0 {
		return s.fail(fmt.Errorf("%w: shape anchor", ErrOutOfRange))
	}
	s.shapes = append(s.shapes, sh)
	return nil
}

// AddSparklineGroup 登记流式工作表迷你图分组，将在工作表Flush时写入x14扩展列表
// 入参: sg 迷你图分组定义
// 返回: error 状态或空分组错误
func (s *SheetStreamWriter) AddSparklineGroup(sg SparklineGroup) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if len(sg.Sparklines) == 0 {
		return s.fail(fmt.Errorf("%w: sparkline group", ErrNilArgument))
	}
	cp := sg
	cp.Sparklines = append([]Sparkline(nil), sg.Sparklines...)
	s.sparklineGroups = append(s.sparklineGroups, cp)
	return nil
}

// SetBackgroundImage 设置流式工作表平铺背景图片，将在工作表Flush时写入<picture>与媒体部件
// 入参: data 图片原始字节, format 图片格式扩展名（空则自动探测）
// 返回: error 状态或空图片数据错误
func (s *SheetStreamWriter) SetBackgroundImage(data []byte, format string) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if len(data) == 0 {
		return s.fail(fmt.Errorf("%w: background image data", ErrNilArgument))
	}
	s.bgImage = append([]byte(nil), data...)
	s.bgFormat = format
	return nil
}

// SetHeaderFooterImage 设置流式工作表指定槽位（如LH/CH/RH/LF/CF/RF）的页眉页脚&G图片
// 入参: slot 页眉页脚图片槽位名, img 图片定义
// 返回: error 状态或参数错误
func (s *SheetStreamWriter) SetHeaderFooterImage(slot string, img SheetHeaderFooterImage) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	slot = strings.TrimSpace(slot)
	if slot == "" || len(img.Data) == 0 {
		return s.fail(fmt.Errorf("%w: header footer image", ErrNilArgument))
	}
	if s.hfImages == nil {
		s.hfImages = make(map[string]SheetHeaderFooterImage)
	}
	cp := img
	cp.Data = append([]byte(nil), img.Data...)
	s.hfImages[slot] = cp
	return nil
}

// AppendRow 自动自增行号并流式写入下一行单元格
// 入参: cells 该行单元格切片, opts 行级样式与高度选项
// 返回: error 状态、行号越界或写入错误
func (s *SheetStreamWriter) AppendRow(cells []SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	const maxInt = int(^uint(0) >> 1)
	if s.lastRow >= maxInt-1 {
		return s.fail(fmt.Errorf("%w: row overflow", ErrOutOfRange))
	}
	return s.WriteRow(s.lastRow+1, cells, opts...)
}

// MergeCells 登记0基闭区间合并单元格，使用精确去重与行桶索引避免O(N^2)退化并在Flush时写入<mergeCells>
// 入参: startRow 起始0基行号, startCol 起始0基列号, endRow 结束0基行号, endCol 结束0基列号
// 返回: error 状态、负坐标或区域重叠冲突错误
func (s *SheetStreamWriter) MergeCells(startRow, startCol, endRow, endCol int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 {
		return s.fail(fmt.Errorf("%w: merge cell coordinates", ErrOutOfRange))
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	m := CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol}
	if s.mergeSet != nil {
		if _, dup := s.mergeSet[m]; dup {
			return nil
		}
	}
	for _, li := range s.mergeLargeIdx {
		ex := s.merges[li]
		if xlsxRangesOverlap(ex, m) {
			return s.fail(fmt.Errorf("%w: merge range %s overlaps existing merge range %s", ErrInvalidReference, xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex)))
		}
	}
	const bucketSpanMax = 32
	if len(s.mergeRowBuckets) > 0 {
		if m.EndRow-m.StartRow <= bucketSpanMax {
			for r := m.StartRow; r <= m.EndRow; r++ {
				for _, idx := range s.mergeRowBuckets[r] {
					ex := s.merges[idx]
					if xlsxRangesOverlap(ex, m) {
						return s.fail(fmt.Errorf("%w: merge range %s overlaps existing merge range %s", ErrInvalidReference, xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex)))
					}
				}
			}
		} else {
			for _, ex := range s.merges {
				if xlsxRangesOverlap(ex, m) {
					return s.fail(fmt.Errorf("%w: merge range %s overlaps existing merge range %s", ErrInvalidReference, xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex)))
				}
			}
		}
	}
	idx := len(s.merges)
	s.merges = append(s.merges, m)
	if s.mergeSet == nil {
		s.mergeSet = make(map[CellRange]struct{})
	}
	s.mergeSet[m] = struct{}{}
	if m.EndRow-m.StartRow <= bucketSpanMax {
		if s.mergeRowBuckets == nil {
			s.mergeRowBuckets = make(map[int][]int)
		}
		for r := m.StartRow; r <= m.EndRow; r++ {
			s.mergeRowBuckets[r] = append(s.mergeRowBuckets[r], idx)
		}
	} else {
		s.mergeLargeIdx = append(s.mergeLargeIdx, idx)
	}
	return nil
}

// AddDataValidation 登记流式工作表数据验证规则，将在工作表Flush时写出<dataValidations>与跨表x14扩展
// 入参: dv 数据验证规则定义
// 返回: error 状态或无效作用区域错误
func (s *SheetStreamWriter) AddDataValidation(dv DataValidation) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	sq := strings.TrimSpace(dv.RangeRef)
	if sq == "" && len(dv.Ranges) == 0 {
		return s.fail(fmt.Errorf("%w: data validation rangeRef", ErrNilArgument))
	}
	cp := dv
	if len(dv.Ranges) > 0 {
		cp.Ranges = append([]CellRange(nil), dv.Ranges...)
	} else {
		cp.Ranges = xlsxParseSqRef(sq)
	}
	s.dataValidations = append(s.dataValidations, cp)
	return nil
}

// AddConditionalFormatting 登记流式工作表条件格式规则，将在工作表Flush时写出<conditionalFormatting>与x14扩展
// 入参: cf 条件格式规则集合
// 返回: error 状态或空规则集错误
func (s *SheetStreamWriter) AddConditionalFormatting(cf ConditionalFormatting) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if len(cf.Rules) == 0 || (strings.TrimSpace(cf.RangeRef) == "" && len(cf.Ranges) == 0) {
		return s.fail(fmt.Errorf("%w: conditional formatting", ErrNilArgument))
	}
	cp := cf
	if len(cf.Ranges) > 0 {
		cp.Ranges = append([]CellRange(nil), cf.Ranges...)
	} else {
		cp.Ranges = xlsxParseSqRef(cf.RangeRef)
	}
	cp.Rules = append([]ConditionalFormatRule(nil), cf.Rules...)
	s.conditionalFormats = append(s.conditionalFormats, cp)
	return nil
}

// AddTable 登记流式工作表Excel结构化表格ListObject，将在工作表Flush时写出<tableParts>与tableN.xml部件
// 入参: tbl 结构化表格定义
// 返回: error 状态或区域坐标越界错误
func (s *SheetStreamWriter) AddTable(tbl SheetTable) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if tbl.Ref.StartRow < 0 || tbl.Ref.StartCol < 0 || tbl.Ref.EndRow < 0 || tbl.Ref.EndCol < 0 {
		return s.fail(fmt.Errorf("%w: table range", ErrOutOfRange))
	}
	if tbl.Ref.StartRow > tbl.Ref.EndRow {
		tbl.Ref.StartRow, tbl.Ref.EndRow = tbl.Ref.EndRow, tbl.Ref.StartRow
	}
	if tbl.Ref.StartCol > tbl.Ref.EndCol {
		tbl.Ref.StartCol, tbl.Ref.EndCol = tbl.Ref.EndCol, tbl.Ref.StartCol
	}
	if tbl.HeaderRowCount == 0 && len(tbl.Columns) > 0 {
		tbl.HeaderRowCount = 1
	}
	tbl.Columns = append([]SheetTableColumn(nil), tbl.Columns...)
	s.tables = append(s.tables, tbl)
	return nil
}

// AddChart 登记流式工作表锚定原生DrawingML或ChartEx图表，将在工作表Flush时写出drawing与chart部件
// 入参: sc 锚定图表定义（锚点与尺寸全零时自动顺序排布默认双格锚点；仅指定起始锚点且未指定尺寸时补默认宽高）
// 返回: error 状态、空图表或锚点坐标越界错误
func (s *SheetStreamWriter) AddChart(sc SheetChart) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if sc.Chart == nil || (len(sc.Chart.Series) == 0 && len(sc.Chart.RawXML) == 0) {
		return s.fail(fmt.Errorf("%w: chart", ErrNilArgument))
	}
	if sc.FromCol < 0 || sc.FromRow < 0 || sc.ToCol < 0 || sc.ToRow < 0 {
		return s.fail(fmt.Errorf("%w: chart anchor", ErrOutOfRange))
	}
	cp := cloneChartPtr(sc.Chart)
	entry := sc
	entry.Chart = cp
	if entry.Name == "" {
		entry.Name = cp.Title
	}
	if entry.FromCol == 0 && entry.FromRow == 0 && entry.ToCol == 0 && entry.ToRow == 0 && entry.Width <= 0 && entry.Height <= 0 {
		fromRow := len(s.charts) * 16
		entry.FromCol = 0
		entry.FromRow = fromRow
		entry.ToCol = 8
		entry.ToRow = fromRow + 15
		entry.Width = 360
		entry.Height = 216
	} else if entry.ToCol == 0 && entry.ToRow == 0 && entry.Width <= 0 && entry.Height <= 0 {
		entry.Width = 360
		entry.Height = 216
	}
	s.charts = append(s.charts, entry)
	return nil
}

// AddRowBreak 在指定零基行之前登记手动行分页符（row>=1，等价于OOXML 1基第row行之后分页）
// 入参: row 零基新页起始行号（>=1）
// 返回: error 状态或行号越界错误
func (s *SheetStreamWriter) AddRowBreak(row int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if row < 1 {
		return s.fail(fmt.Errorf("%w: row break %d", ErrOutOfRange, row))
	}
	for _, b := range s.rowBreaks {
		if b.ID == row {
			return nil
		}
	}
	s.rowBreaks = append(s.rowBreaks, SheetPageBreak{ID: row, Max: 16383, Manual: true})
	return nil
}

// AddColBreak 在指定零基列之前登记手动列分页符（col>=1，等价于OOXML 1基第col列之后分页）
// 入参: col 零基新页起始列号（>=1）
// 返回: error 状态或列号越界错误
func (s *SheetStreamWriter) AddColBreak(col int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if col < 1 {
		return s.fail(fmt.Errorf("%w: col break %d", ErrOutOfRange, col))
	}
	for _, b := range s.colBreaks {
		if b.ID == col {
			return nil
		}
	}
	s.colBreaks = append(s.colBreaks, SheetPageBreak{ID: col, Max: 1048575, Manual: true})
	return nil
}

// AddPivotTable 向流式工作表登记数据透视表定义，将在工作表Flush时生成透视表及缓存部件
// 入参: pt 数据透视表定义
// 返回: error 状态或参数错误
func (s *SheetStreamWriter) AddPivotTable(pt PivotTable) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if pt.Location.StartRow < 0 || pt.Location.StartCol < 0 || pt.Location.EndRow < pt.Location.StartRow || pt.Location.EndCol < pt.Location.StartCol {
		return s.fail(fmt.Errorf("%w: pivot table location", ErrOutOfRange))
	}
	cp := pt
	if cp.Name == "" {
		cp.Name = "PivotTable" + strconv.Itoa(len(s.pivots)+1)
	}
	s.pivots = append(s.pivots, cp)
	return nil
}

// AddSlicer 向流式工作表登记切片器控件定义，将在工作表Flush时生成切片器与缓存部件
// 入参: sl 切片器控件定义
// 返回: error 状态或参数错误
func (s *SheetStreamWriter) AddSlicer(sl SheetSlicer) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	cp := sl
	if cp.Name == "" {
		cp.Name = "Slicer_" + strconv.Itoa(len(s.slicers)+1)
	}
	if cp.CacheName == "" {
		cp.CacheName = "SlicerCache_" + cp.Name
	}
	cp.Items = append([]SheetSlicerItem(nil), sl.Items...)
	cp.PivotNames = append([]string(nil), sl.PivotNames...)
	s.slicers = append(s.slicers, cp)
	return nil
}

// AddTimeline 向流式工作表登记日程表控件定义，将在工作表Flush时生成日程表与缓存部件
// 入参: tl 日程表控件定义
// 返回: error 状态或参数错误
func (s *SheetStreamWriter) AddTimeline(tl SheetTimeline) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	cp := tl
	if cp.Name == "" {
		cp.Name = "Timeline_" + strconv.Itoa(len(s.timelines)+1)
	}
	if cp.CacheName == "" {
		cp.CacheName = "NativeTimeline_" + cp.Name
	}
	cp.PivotNames = append([]string(nil), tl.PivotNames...)
	s.timelines = append(s.timelines, cp)
	return nil
}

// AddFormControl 向流式工作表登记传统表单控件定义，将在工作表Flush时生成VML、controls与ctrlProp部件
// 入参: fc 表单控件定义
// 返回: error 状态或参数错误
func (s *SheetStreamWriter) AddFormControl(fc SheetFormControl) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	cp := fc
	if cp.Name == "" {
		cp.Name = "Control " + strconv.Itoa(len(s.formControls)+1)
	}
	if cp.ObjectType == "" {
		cp.ObjectType = "CheckBox"
	}
	s.formControls = append(s.formControls, cp)
	return nil
}

// AddIgnoredError 向流式工作表登记忽略错误声明（如数字以文本存储、公式错误等）
// 入参: ie 忽略错误配置
// 返回: error 状态或空RangeRef参数错误
func (s *SheetStreamWriter) AddIgnoredError(ie SheetIgnoredError) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if strings.TrimSpace(ie.RangeRef) == "" {
		return s.fail(fmt.Errorf("%w: ignored error rangeRef", ErrInvalidArgument))
	}
	s.ignoredErrors = append(s.ignoredErrors, ie)
	return nil
}

// Flush 封闭当前流式工作表的sheetData、保护、筛选、合并、条件格式、数据验证、超链接、页面设置、分页符、绘图图表、批注、结构化表格与扩展并刷新至底层ZIP流
// 返回: error 写出尾部XML、绘图、图表、结构化表格或批注部件错误
func (s *SheetStreamWriter) Flush() error {
	if s == nil {
		return nil
	}
	if s.wb == nil {
		return os.ErrClosed
	}
	if s.flushed {
		return s.err
	}
	if s.wb.closed {
		return os.ErrClosed
	}
	s.flushed = true
	s.closed = true
	if s.wb.curSheet == s {
		s.wb.curSheet = nil
	}
	if s.err != nil {
		return s.err
	}
	if s.wb.err != nil {
		return s.wb.err
	}
	if !s.headerWritten {
		if s.dimension == "" {
			s.dimension = "A1"
		}
		if err := s.writeHeader(); err != nil {
			return err
		}
	}
	buf := s.rowBuf[:0]
	buf = append(buf, `</sheetData>`...)
	var protErr error
	buf, protErr = xlsxAppendSheetProtectionXML(buf, s.cfg.protection)
	if protErr != nil {
		return s.fail(protErr)
	}
	if s.cfg.autoFilterSpec != nil && s.cfg.autoFilterSpec.Ref != "" {
		buf = xlsxAppendAutoFilterXML(buf, s.cfg.autoFilterSpec, s.wb.sb, nil)
	} else if s.cfg.autoFilter != "" {
		buf = append(buf, `<autoFilter ref="`...)
		buf = appendXMLEscaped(buf, s.cfg.autoFilter)
		buf = append(buf, `"/>`...)
	}
	if len(s.merges) > 0 {
		buf = append(buf, `<mergeCells count="`...)
		buf = strconv.AppendInt(buf, int64(len(s.merges)), 10)
		buf = append(buf, `">`...)
		for _, m := range s.merges {
			buf = append(buf, `<mergeCell ref="`...)
			buf = xlsxAppendCellRef(buf, m.StartRow, m.StartCol)
			buf = append(buf, ':')
			buf = xlsxAppendCellRef(buf, m.EndRow, m.EndCol)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</mergeCells>`...)
	}
	var x14Bars []xlsxX14DataBarItem
	if len(s.conditionalFormats) > 0 {
		dxfOff := 0
		if s.wb.tplMode && len(s.wb.tplOrigStylesXML) > 0 {
			dxfOff = s.wb.tplOrigDXFCount
		}
		buf, x14Bars = xlsxAppendConditionalFormattingsXMLWithDXFOffset(buf, s.conditionalFormats, s.wb.sb, dxfOff)
	}
	buf = xlsxAppendDataValidationsXML(buf, s.dataValidations)
	if len(s.hyperlinks) > 0 {
		buf = append(buf, `<hyperlinks>`...)
		for _, hl := range s.hyperlinks {
			buf = append(buf, `<hyperlink ref="`...)
			buf = xlsxAppendCellRef(buf, hl.row, hl.col)
			buf = append(buf, '"')
			if hl.rid != "" {
				buf = append(buf, ` r:id="`...)
				buf = append(buf, hl.rid...)
				buf = append(buf, '"')
				s.wb.opc.AddPartRel(s.sheetPart, hl.rid, s.wb.outRelType(relTypeHyperlink), hl.uri, "External")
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
	ps := s.pageSetup
	useFit := ps.FitToPage
	buf = xlsxStreamAppendPageTailXML(buf, ps, useFit, s.cfg.pageSetup != nil)
	buf = xlsxAppendPageBreaksXML(buf, s.rowBreaks, s.colBreaks)
	if len(s.ignoredErrors) > 0 {
		buf = append(buf, `<ignoredErrors>`...)
		for _, ie := range s.ignoredErrors {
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
	drawRID := ""
	if len(s.images) > 0 || len(s.shapes) > 0 || len(s.charts) > 0 || len(s.slicers) > 0 || len(s.timelines) > 0 {
		drawRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<drawing r:id="`+drawRID+`"/>`...)
	}
	var threadedComments []SheetComment
	var legacyComments []SheetComment
	var localCommentGUIDs map[string]bool
	if len(s.comments) > 0 {
		if s.wb.usedCommentGUIDs == nil {
			s.wb.usedCommentGUIDs = make(map[string]bool)
		}
		localCommentGUIDs = make(map[string]bool, len(s.comments)*2)
		for _, cm := range s.comments {
			if cm.ID != "" {
				localCommentGUIDs[strings.ToUpper(strings.TrimSpace(cm.ID))] = true
			}
			if cm.ParentID != "" {
				localCommentGUIDs[strings.ToUpper(strings.TrimSpace(cm.ParentID))] = true
			}
			for _, mt := range cm.Mentions {
				if mt.MentionID != "" {
					localCommentGUIDs[strings.ToUpper(strings.TrimSpace(mt.MentionID))] = true
				}
			}
		}
		seenThreaded := make(map[xlsxMergeKey]bool)
		for _, cm := range s.comments {
			if cm.Threaded || cm.ID != "" || cm.ParentID != "" || cm.PersonID != "" || cm.Done || cm.Date != "" {
				cm.Threaded = true
				cm.PersonID = s.wb.ensurePerson(cm.Author, cm.PersonID)
				if len(cm.Mentions) > 0 {
					mentions := make([]SheetCommentMention, len(cm.Mentions))
					for mi, mt := range cm.Mentions {
						if mt.PersonID != "" {
							mt.PersonID = s.wb.ensurePerson("", mt.PersonID)
						}
						mentions[mi] = mt
					}
					cm.Mentions = mentions
				}
				threadedComments = append(threadedComments, cm)
				k := xlsxMergeKey{row: cm.Row, col: cm.Col}
				if !seenThreaded[k] {
					seenThreaded[k] = true
					legacyComments = append(legacyComments, SheetComment{
						Row:    cm.Row,
						Col:    cm.Col,
						Author: cm.Author,
						Text:   "[Threaded comment]\n" + cm.Text,
					})
				}
			} else {
				legacyComments = append(legacyComments, cm)
			}
		}
	}
	vmlRID := ""
	commentRID := ""
	threadedRID := ""
	if len(threadedComments) > 0 {
		threadedRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
	}
	if len(legacyComments) > 0 {
		commentRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
	}
	if len(legacyComments) > 0 || len(s.formControls) > 0 {
		vmlRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<legacyDrawing r:id="`+vmlRID+`"/>`...)
	}
	hfVMLRID := ""
	if len(s.hfImages) > 0 {
		hfVMLRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<legacyDrawingHF r:id="`+hfVMLRID+`"/>`...)
	}
	bgPicRID := ""
	if len(s.bgImage) > 0 {
		bgPicRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<picture r:id="`+bgPicRID+`"/>`...)
	}
	ctrlBaseID := 1025 + len(legacyComments) + 1
	ctrlPropRIDs := make([]string, len(s.formControls))
	if len(s.formControls) > 0 {
		buf = append(buf, `<controls>`...)
		for ci, fc := range s.formControls {
			rid := "rId" + strconv.Itoa(s.nextRID)
			s.nextRID++
			ctrlPropRIDs[ci] = rid
			name := fc.Name
			if name == "" {
				name = "Control " + strconv.Itoa(ci+1)
			}
			shapeID := int64(ctrlBaseID + ci)
			buf = append(buf, `<mc:AlternateContent xmlns:mc="`+nsMarkupCompat+`" xmlns:x14="`+xlsxNSX14+`"><mc:Choice Requires="x14"><control shapeId="`...)
			buf = strconv.AppendInt(buf, shapeID, 10)
			buf = append(buf, `" r:id="`...)
			buf = append(buf, rid...)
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
			buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.FromColOff, 0)*emuPerPt)), 10)
			buf = append(buf, `</xdr:colOff><xdr:row xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(0, fc.FromRow)), 10)
			buf = append(buf, `</xdr:row><xdr:rowOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.FromRowOff, 0)*emuPerPt)), 10)
			buf = append(buf, `</xdr:rowOff></from><to><xdr:col xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(fc.FromCol+1, fc.ToCol)), 10)
			buf = append(buf, `</xdr:col><xdr:colOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.ToColOff, 0)*emuPerPt)), 10)
			buf = append(buf, `</xdr:colOff><xdr:row xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(max(fc.FromRow+1, fc.ToRow)), 10)
			buf = append(buf, `</xdr:row><xdr:rowOff xmlns:xdr="`+xlsxNSXdr+`">`...)
			buf = strconv.AppendInt(buf, int64(math.Round(xlsxFiniteOr(fc.ToRowOff, 0)*emuPerPt)), 10)
			buf = append(buf, `</xdr:rowOff></to></anchor></controlPr></control></mc:Choice><mc:Fallback><control shapeId="`...)
			buf = strconv.AppendInt(buf, shapeID, 10)
			buf = append(buf, `" r:id="`...)
			buf = append(buf, rid...)
			buf = append(buf, `" name="`...)
			buf = xlsxAppendXStringXML(buf, name)
			buf = append(buf, `"/></mc:Fallback></mc:AlternateContent>`...)
		}
		buf = append(buf, `</controls>`...)
	}
	tableRIDs := make([]string, len(s.tables))
	if len(s.tables) > 0 {
		buf = append(buf, `<tableParts count="`...)
		buf = strconv.AppendInt(buf, int64(len(s.tables)), 10)
		buf = append(buf, `">`...)
		for i := range s.tables {
			rid := "rId" + strconv.Itoa(s.nextRID)
			s.nextRID++
			tableRIDs[i] = rid
			buf = append(buf, `<tablePart r:id="`+rid+`"/>`...)
		}
		buf = append(buf, `</tableParts>`...)
	}
	slicerRIDs := make([]string, len(s.slicers))
	for i := range s.slicers {
		rid := "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		slicerRIDs[i] = rid
	}
	timelineRIDs := make([]string, len(s.timelines))
	for i := range s.timelines {
		rid := "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		timelineRIDs[i] = rid
	}
	buf = xlsxAppendSheetExtLstXMLFull(buf, s.sparklineGroups, s.dataValidations, x14Bars, slicerRIDs, timelineRIDs)
	buf = append(buf, `</worksheet>`...)
	_, werr := s.bw.Write(buf)
	ferr := s.bw.Flush()
	if s.snap != nil {
		if werr == nil && ferr == nil {
			key := normalizeOPCPartName(s.sheetPart)
			if s.wb.writtenParts == nil {
				s.wb.writtenParts = make(map[string]*xlsxStreamPartSnapshot)
			}
			if prev, ok := s.wb.writtenParts[key]; ok && prev != nil {
				prev.close()
			}
			s.wb.writtenParts[key] = s.snap
		} else {
			s.snap.close()
		}
		s.snap = nil
	}
	images := s.images
	pendingCellImages := s.pendingCellImages
	shapes := s.shapes
	charts := s.charts
	tables := s.tables
	pivots := s.pivots
	slicers := s.slicers
	timelines := s.timelines
	formControls := s.formControls
	bgImage := s.bgImage
	bgFormat := s.bgFormat
	hfImages := s.hfImages
	s.rowBuf = nil
	s.bw = nil
	s.merges = nil
	s.dataValidations = nil
	s.conditionalFormats = nil
	s.tables = nil
	s.charts = nil
	s.shapes = nil
	s.sparklineGroups = nil
	s.pivots = nil
	s.slicers = nil
	s.timelines = nil
	s.formControls = nil
	s.ignoredErrors = nil
	s.bgImage = nil
	s.hfImages = nil
	s.rowBreaks = nil
	s.colBreaks = nil
	s.hyperlinks = nil
	s.images = nil
	s.pendingCellImages = nil
	s.comments = nil
	if werr != nil {
		return s.fail(werr)
	}
	if ferr != nil {
		return s.fail(ferr)
	}
	for _, pci := range pendingCellImages {
		s.wb.opc.SetDefaultContentType(pci.ext, pci.mime)
		if err := s.wb.opc.AddPart(pci.path, "", pci.data); err != nil {
			return s.fail(err)
		}
	}
	if len(images) > 0 || len(shapes) > 0 || len(charts) > 0 || len(slicers) > 0 || len(timelines) > 0 {
		drawID := s.wb.nextDrawingID
		s.wb.nextDrawingID++
		drawPath := "xl/drawings/drawing" + strconv.Itoa(drawID) + ".xml"
		s.wb.opc.AddPartRel(s.sheetPart, drawRID, s.wb.outRelType(xlsxRelDrawing), "../drawings/drawing"+strconv.Itoa(drawID)+".xml", "")
		imgRIDs := make([]xlsxDrawImageRIDs, len(images))
		dRelSeq := 1
		for i, img := range images {
			ext, _ := normalizeImageExtAndCT(img.Data, img.Format)
			if ext == "svg" {
				fbData := xlsxRasterizeSVGFallbackPNG(img.Data, img.Width, img.Height)
				fbPath, _, fbRel, fbExt, fbMime, fbNew := s.wb.allocMedia(fbData, "png")
				if fbNew {
					s.wb.opc.SetDefaultContentType(fbExt, fbMime)
					if err := s.wb.opc.AddPart(fbPath, "", fbData); err != nil {
						return s.fail(err)
					}
				}
				mainRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, mainRID, s.wb.outRelType(relTypeImage), fbRel, "")
				svgPath, _, svgRel, svgExt, svgMime, svgNew := s.wb.allocMedia(img.Data, "svg")
				if svgNew {
					s.wb.opc.SetDefaultContentType(svgExt, svgMime)
					if err := s.wb.opc.AddPart(svgPath, "", img.Data); err != nil {
						return s.fail(err)
					}
				}
				svgRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, svgRID, s.wb.outRelType(relTypeImage), svgRel, "")
				imgRIDs[i] = xlsxDrawImageRIDs{mainRID: mainRID, svgRID: svgRID}
			} else {
				mPath, _, relSub, mExt, mMime, isNew := s.wb.allocMedia(img.Data, img.Format)
				if isNew {
					s.wb.opc.SetDefaultContentType(mExt, mMime)
					if err := s.wb.opc.AddPart(mPath, "", img.Data); err != nil {
						return s.fail(err)
					}
				}
				mRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, mRID, s.wb.outRelType(relTypeImage), relSub, "")
				imgRIDs[i] = xlsxDrawImageRIDs{mainRID: mRID}
			}
		}
		chartRIDs := make([]string, len(charts))
		chartIsEx := make([]bool, len(charts))
		chartFallbackRIDs := make([]string, len(charts))
		for i, sc := range charts {
			ct, relType, prefix, isEx := chartPartMeta(sc.Chart)
			chartIsEx[i] = isEx
			seq := 0
			if isEx {
				seq = s.wb.nextChartExID
				s.wb.nextChartExID++
			} else {
				seq = s.wb.nextChartID
				s.wb.nextChartID++
			}
			chartPart := fmt.Sprintf("xl/charts/%s%d.xml", prefix, seq)
			if err := s.wb.addPartXML(chartPart, ct, buildChartSpaceXML(sc.Chart)); err != nil {
				return s.fail(err)
			}
			if stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
				styleSeq := s.wb.nextChartStyleID
				s.wb.nextChartStyleID++
				nextCRel := 1
				if len(stXML) > 0 {
					sf := fmt.Sprintf("style%d.xml", styleSeq)
					if err := s.wb.addPartXML("xl/charts/"+sf, chartStyleContentType, stXML); err != nil {
						return s.fail(err)
					}
					s.wb.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), s.wb.outRelType(chartRelTypeStyle), sf, "")
					nextCRel++
				}
				if len(csXML) > 0 {
					cf := fmt.Sprintf("colors%d.xml", styleSeq)
					if err := s.wb.addPartXML("xl/charts/"+cf, chartColorStyleContentType, csXML); err != nil {
						return s.fail(err)
					}
					s.wb.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), s.wb.outRelType(chartRelTypeColorStyle), cf, "")
				}
			}
			cRID := "rId" + strconv.Itoa(dRelSeq)
			dRelSeq++
			chartRIDs[i] = cRID
			s.wb.opc.AddPartRel(drawPath, cRID, s.wb.outRelType(relType), fmt.Sprintf("../charts/%s%d.xml", prefix, seq), "")
			if isEx {
				if fbChart := chartBuildExFallbackChart(sc.Chart); fbChart != nil {
					fbSeq := s.wb.nextChartID
					s.wb.nextChartID++
					fbPart := fmt.Sprintf("xl/charts/chart%d.xml", fbSeq)
					if err := s.wb.addPartXML(fbPart, chartContentType, buildChartSpaceXML(fbChart)); err != nil {
						return s.fail(err)
					}
					fbRID := "rId" + strconv.Itoa(dRelSeq)
					dRelSeq++
					chartFallbackRIDs[i] = fbRID
					s.wb.opc.AddPartRel(drawPath, fbRID, s.wb.outRelType(relTypeChart), fmt.Sprintf("../charts/chart%d.xml", fbSeq), "")
				}
			}
		}
		if err := s.wb.addPartXML(drawPath, xlsxCTDrawing, xlsxBuildDrawingXML(images, imgRIDs, shapes, charts, chartRIDs, chartIsEx, chartFallbackRIDs, slicers, timelines)); err != nil {
			return s.fail(err)
		}
	}
	if len(bgImage) > 0 {
		mPath, _, relSub, ext, mime, isNew := s.wb.allocMedia(bgImage, bgFormat)
		if isNew {
			s.wb.opc.SetDefaultContentType(ext, mime)
			if err := s.wb.opc.AddPart(mPath, "", bgImage); err != nil {
				return s.fail(err)
			}
		}
		s.wb.opc.AddPartRel(s.sheetPart, bgPicRID, s.wb.outRelType(relTypeImage), relSub, "")
	}
	if len(hfImages) > 0 {
		hfVMLID := s.wb.nextVMLID
		s.wb.nextVMLID++
		hfVMLPath := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", hfVMLID)
		s.wb.opc.SetDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
		hfKeys := make([]string, 0, len(hfImages))
		for k := range hfImages {
			hfKeys = append(hfKeys, k)
		}
		sort.Strings(hfKeys)
		hfRIDs := make(map[string]string, len(hfKeys))
		for idxK, k := range hfKeys {
			img := hfImages[k]
			mPath, _, relSub, ext, mime, isNew := s.wb.allocMedia(img.Data, img.Format)
			if isNew {
				s.wb.opc.SetDefaultContentType(ext, mime)
				if err := s.wb.opc.AddPart(mPath, "", img.Data); err != nil {
					return s.fail(err)
				}
			}
			rid := "rId" + strconv.Itoa(idxK+1)
			hfRIDs[k] = rid
			s.wb.opc.AddPartRel(hfVMLPath, rid, s.wb.outRelType(relTypeImage), relSub, "")
		}
		hfVMLBytes := xlsxBuildHeaderFooterVML(hfImages, hfRIDs)
		if err := s.wb.opc.AddPart(hfVMLPath, "", hfVMLBytes); err != nil {
			return s.fail(err)
		}
		if err := s.wb.recordWrittenPart(hfVMLPath, "application/vnd.openxmlformats-officedocument.vmlDrawing", hfVMLBytes); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, hfVMLRID, s.wb.outRelType(relTypeVMLDrawing), fmt.Sprintf("../drawings/vmlDrawing%d.vml", hfVMLID), "")
	}
	tableMetaByName := make(map[string]struct {
		id   int
		cols []SheetTableColumn
		ref  string
	}, len(tables))
	for i, tbl := range tables {
		tID := s.wb.nextTableID
		s.wb.nextTableID++
		tblPart := "xl/tables/table" + strconv.Itoa(tID) + ".xml"
		s.wb.opc.AddPartRel(s.sheetPart, tableRIDs[i], s.wb.outRelType(relTypeTable), "../tables/table"+strconv.Itoa(tID)+".xml", "")
		if err := s.wb.addPartXML(tblPart, xlsxCTTable, xlsxBuildTableXML(tbl, tID, s.wb.sb, nil)); err != nil {
			return s.fail(err)
		}
		if tbl.Name != "" {
			tableMetaByName[strings.ToLower(tbl.Name)] = struct {
				id   int
				cols []SheetTableColumn
				ref  string
			}{id: tID, cols: tbl.Columns, ref: xlsxFormatRangeRef(tbl.Ref)}
		}
	}
	pivotByName := make(map[string]struct {
		cacheID     int
		tabID       int
		fieldLabels map[string][]string
	}, len(pivots))
	if len(pivots) > 0 {
		dummyWB := &Workbook{Date1904: s.wb.date1904}
		for _, pt := range pivots {
			pSeq := s.wb.nextPivotID
			s.wb.nextPivotID++
			cacheID := s.wb.allocPivotCacheID(pt.CacheID)
			cacheDefPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", pSeq)
			cacheRecPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", pSeq)
			ptPart := fmt.Sprintf("xl/pivotTables/pivotTable%d.xml", pSeq)
			defXML, recXML, ptXML, fieldLabels := xlsxBuildPivotParts(dummyWB, pt, cacheID, "rId1", s.wb.sb)
			if err := s.wb.addPartXML(cacheDefPart, xlsxCTPivotCacheDef, defXML); err != nil {
				return s.fail(err)
			}
			if err := s.wb.addPartXML(cacheRecPart, xlsxCTPivotCacheRecords, recXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(cacheDefPart, "rId1", s.wb.outRelType(xlsxRelPivotCacheRecords), fmt.Sprintf("pivotCacheRecords%d.xml", pSeq), "")
			if err := s.wb.addPartXML(ptPart, xlsxCTPivotTable, ptXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(ptPart, "rId1", s.wb.outRelType(xlsxRelPivotCacheDef), fmt.Sprintf("../pivotCache/pivotCacheDefinition%d.xml", pSeq), "")
			pRID := "rId" + strconv.Itoa(s.nextRID)
			s.nextRID++
			s.wb.opc.AddPartRel(s.sheetPart, pRID, s.wb.outRelType(xlsxRelPivotTable), fmt.Sprintf("../pivotTables/pivotTable%d.xml", pSeq), "")
			s.wb.pivotCacheRefs = append(s.wb.pivotCacheRefs, xlsxPivotCacheWriteRef{
				cacheID: cacheID,
				rid:     fmt.Sprintf("pivotCache/pivotCacheDefinition%d.xml", pSeq),
			})
			pName := pt.Name
			if pName == "" {
				pName = fmt.Sprintf("PivotTable%d", cacheID)
			}
			realTabID := s.sheetIdx + 1
			if s.sheetIdx >= 0 && s.sheetIdx < len(s.wb.sheets) && s.wb.sheets[s.sheetIdx].origSheetID > 0 {
				realTabID = s.wb.sheets[s.sheetIdx].origSheetID
			}
			pivotByName[strings.ToLower(pName)] = struct {
				cacheID     int
				tabID       int
				fieldLabels map[string][]string
			}{cacheID: cacheID, tabID: realTabID, fieldLabels: fieldLabels}
		}
	}
	for i, sl := range slicers {
		slID := s.wb.nextSlicerID
		s.wb.nextSlicerID++
		slPart := fmt.Sprintf("xl/slicers/slicer%d.xml", slID)
		if err := s.wb.addPartXML(slPart, xlsxCTSlicer, xlsxBuildSlicerXML(sl, slID)); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, slicerRIDs[i], s.wb.outRelType(xlsxRelSlicer), fmt.Sprintf("../slicers/slicer%d.xml", slID), "")
		cacheID := 0
		var sharedItems []string
		pivotTabIDs := make(map[string]int)
		tableID, tableColID := 0, 0
		for _, pn := range sl.PivotNames {
			lowPN := strings.ToLower(pn)
			if pm, ok := pivotByName[lowPN]; ok {
				if cacheID == 0 {
					cacheID = pm.cacheID
					sharedItems = pm.fieldLabels[strings.ToLower(sl.SourceField)]
				}
				pivotTabIDs[lowPN] = pm.tabID
			}
		}
		tableSrcRef := "A1:A1"
		if sl.TableName != "" {
			if tm, ok := tableMetaByName[strings.ToLower(sl.TableName)]; ok {
				tableID = tm.id
				if tm.ref != "" {
					tableSrcRef = tm.ref
				}
				for ci, col := range tm.cols {
					if strings.EqualFold(col.Name, sl.SourceField) || strings.EqualFold(col.Name, sl.Caption) {
						if col.ID > 0 {
							tableColID = col.ID
						} else {
							tableColID = ci + 1
						}
						break
					}
				}
				if tableColID == 0 {
					tableColID = 1
				}
			}
		}
		if cacheID == 0 {
			pSeq := s.wb.nextPivotID
			s.wb.nextPivotID++
			cacheID = s.wb.allocPivotCacheID(0)
			var items []string
			for _, it := range sl.Items {
				items = append(items, it.Value)
			}
			sharedItems = items
			shName := "Sheet1"
			if s.sheetIdx >= 0 && s.sheetIdx < len(s.wb.sheets) {
				shName = s.wb.sheets[s.sheetIdx].name
			}
			srcField := sl.SourceField
			if srcField == "" {
				srcField = sl.Caption
			}
			defXML, recXML := xlsxBuildSlicerPivotCacheParts(shName, tableSrcRef, srcField, items, "rId1")
			cDefPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", pSeq)
			cRecPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", pSeq)
			if err := s.wb.addPartXML(cDefPart, xlsxCTPivotCacheDef, defXML); err != nil {
				return s.fail(err)
			}
			if err := s.wb.addPartXML(cRecPart, xlsxCTPivotCacheRecords, recXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(cDefPart, "rId1", s.wb.outRelType(xlsxRelPivotCacheRecords), fmt.Sprintf("pivotCacheRecords%d.xml", pSeq), "")
			s.wb.pivotCacheRefs = append(s.wb.pivotCacheRefs, xlsxPivotCacheWriteRef{
				cacheID: cacheID,
				rid:     fmt.Sprintf("pivotCache/pivotCacheDefinition%d.xml", pSeq),
			})
		}
		scPart := fmt.Sprintf("xl/slicerCaches/slicerCache%d.xml", slID)
		if err := s.wb.addPartXML(scPart, xlsxCTSlicerCache, xlsxBuildSlicerCacheXML(sl, slID, cacheID, sharedItems, pivotTabIDs, tableID, tableColID)); err != nil {
			return s.fail(err)
		}
		s.wb.slicerCacheTargets = append(s.wb.slicerCacheTargets, fmt.Sprintf("slicerCaches/slicerCache%d.xml", slID))
	}
	if len(timelines) > 0 {
		tlPivotTabIDs := make(map[string]int, len(pivotByName))
		for pn, pm := range pivotByName {
			tlPivotTabIDs[pn] = pm.tabID
		}
		for i, tl := range timelines {
			tlID := s.wb.nextTimelineID
			s.wb.nextTimelineID++
			tlPart := fmt.Sprintf("xl/timelines/timeline%d.xml", tlID)
			tcPart := fmt.Sprintf("xl/timelineCaches/timelineCache%d.xml", tlID)
			tXML, tcXML := xlsxBuildTimelineParts(tl, tlID, tlPivotTabIDs)
			if err := s.wb.addPartXML(tlPart, xlsxCTTimeline, tXML); err != nil {
				return s.fail(err)
			}
			if err := s.wb.addPartXML(tcPart, xlsxCTTimelineCache, tcXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(s.sheetPart, timelineRIDs[i], s.wb.outRelType(xlsxRelTimeline), fmt.Sprintf("../timelines/timeline%d.xml", tlID), "")
			s.wb.timelineCacheTargets = append(s.wb.timelineCacheTargets, fmt.Sprintf("timelineCaches/timelineCache%d.xml", tlID))
		}
	}
	for ci, fc := range formControls {
		cpID := s.wb.nextCtrlPropID
		s.wb.nextCtrlPropID++
		cpPart := fmt.Sprintf("xl/ctrlProps/ctrlProp%d.xml", cpID)
		if err := s.wb.addPartXML(cpPart, xlsxCTCtrlProp, xlsxBuildCtrlPropXML(fc)); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, ctrlPropRIDs[ci], s.wb.outRelType(xlsxRelCtrlProp), fmt.Sprintf("../ctrlProps/ctrlProp%d.xml", cpID), "")
	}
	if len(threadedComments) > 0 {
		tcID := s.wb.nextThreadedCommentID
		s.wb.nextThreadedCommentID++
		tcPath := fmt.Sprintf("xl/threadedComments/threadedComment%d.xml", tcID)
		s.wb.opc.AddPartRel(s.sheetPart, threadedRID, s.wb.outRelType(xlsxRelThreadedComments), fmt.Sprintf("../threadedComments/threadedComment%d.xml", tcID), "")
		detDT := ""
		if s.wb.cfg.deterministic {
			detDT = s.wb.cfg.effectiveDeterministicModTime().UTC().Format("2006-01-02T15:04:05.00")
		}
		if err := s.wb.addPartXML(tcPath, xlsxCTThreadedComments, xlsxBuildThreadedCommentsXMLWithUsed(threadedComments, s.wb.personIDByAuthor, detDT, s.wb.usedCommentGUIDs, localCommentGUIDs, &s.wb.nextCommentGUIDSeq, &s.wb.nextMentionGUIDSeq)); err != nil {
			return s.fail(err)
		}
	}
	if len(legacyComments) > 0 {
		cmID := s.wb.nextCommentID
		s.wb.nextCommentID++
		cmPath := fmt.Sprintf("xl/comments%d.xml", cmID)
		s.wb.opc.AddPartRel(s.sheetPart, commentRID, s.wb.outRelType(relTypeComments), fmt.Sprintf("../comments%d.xml", cmID), "")
		if err := s.wb.addPartXML(cmPath, xlsxCTComments, xlsxBuildCommentsXML(legacyComments)); err != nil {
			return s.fail(err)
		}
	}
	if len(legacyComments) > 0 || len(formControls) > 0 {
		vmlID := s.wb.nextVMLID
		s.wb.nextVMLID++
		vmlPath := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlID)
		s.wb.opc.AddPartRel(s.sheetPart, vmlRID, s.wb.outRelType(relTypeVMLDrawing), fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlID), "")
		s.wb.opc.SetDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
		vmlBytes := xlsxBuildVMLWithControls(legacyComments, formControls, ctrlBaseID, nil, nil, nil)
		if err := s.wb.opc.AddPart(vmlPath, "", vmlBytes); err != nil {
			return s.fail(err)
		}
		if err := s.wb.recordWrittenPart(vmlPath, "application/vnd.openxmlformats-officedocument.vmlDrawing", vmlBytes); err != nil {
			return s.fail(err)
		}
	}
	return nil
}

// SheetNames 仅从workbook.xml目录返回全部工作表名称列表，不加载任何工作表数据
// 返回: []string 工作表名称列表, error 关闭或格式不匹配错误
func (r *Reader) SheetNames() ([]string, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	xp, ok := r.provider.(*xlsxProvider)
	if !ok {
		return nil, ErrUnsupportedFormat
	}
	names := make([]string, len(xp.sheets))
	for i, sm := range xp.sheets {
		names[i] = sm.name
	}
	return names, nil
}

// OpenSheetRows 按工作表名称打开O(1)常数内存逐行流式读取器（支持可选行跳过、行区间、列投影与原始模式选项）
// 入参: sheet 目标工作表名称, opts 可选流式行读取配置
// 返回: *SheetRowReader 工作表流式行读取器, error 关闭、格式错误、未找到或打开部件错误
func (r *Reader) OpenSheetRows(sheet string, opts ...SheetRowOption) (*SheetRowReader, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	xp, ok := r.provider.(*xlsxProvider)
	if !ok {
		r.releaseRead()
		return nil, ErrUnsupportedFormat
	}
	idx := -1
	for i, sm := range xp.sheets {
		if sm.name == sheet {
			idx = i
			break
		}
	}
	if idx < 0 {
		for i, sm := range xp.sheets {
			if strings.EqualFold(sm.name, sheet) {
				idx = i
				break
			}
		}
	}
	r.releaseRead()
	if idx < 0 {
		return nil, fmt.Errorf("%w: sheet %q", ErrNotFound, sheet)
	}
	return r.OpenSheetRowsByIndex(idx, opts...)
}

// OpenSheetRowsByIndex 按0基工作表索引打开O(1)常数内存逐行流式读取器（支持可选行跳过、行区间、列投影与原始模式选项）
// 入参: index 工作表0基索引, opts 可选流式行读取配置
// 返回: *SheetRowReader 工作表流式行读取器, error 关闭、格式错误、索引越界或打开部件错误
func (r *Reader) OpenSheetRowsByIndex(index int, opts ...SheetRowOption) (*SheetRowReader, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	keepRead := false
	defer func() {
		if !keepRead {
			r.releaseRead()
		}
	}()
	xp, ok := r.provider.(*xlsxProvider)
	if !ok {
		return nil, ErrUnsupportedFormat
	}
	if index < 0 || index >= len(xp.sheets) {
		return nil, fmt.Errorf("%w: sheet index %d", ErrOutOfRange, index)
	}
	if merr := xp.getMCEErr(); merr != nil {
		return nil, merr
	}
	var cfg xlsxSheetRowsConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&cfg)
		}
	}
	sm := xp.sheets[index]
	if sm.partPath == "" || sm.isChartSheet {
		keepRead = true
		return &SheetRowReader{
			owner:         r,
			xp:            xp,
			partPath:      sm.partPath,
			cfg:           cfg,
			sheetDataDone: true,
			mergesLoaded:  true,
			curRowIdx:     -1,
		}, nil
	}
	var hyperlinks map[xlsxMergeKey]xlsxStreamHyperlink
	var rangeHyperlinks []xlsxSheetHyperlink
	var rc io.ReadCloser
	var sc *xmlStreamScanner
	var rawBuf *[]byte
	var uncompSize uint64
	if zf := xp.pkg.files[normalizeOPCPartName(sm.partPath)]; zf != nil {
		uncompSize = zf.UncompressedSize64
	} else if xp.pkg.fastZip != nil {
		if fidx, ok := xp.pkg.fastZip.lookup(canonicalOPCPartKey(sm.partPath)); ok {
			uncompSize = xp.pkg.fastZip.entries[fidx].uncompSize
		}
	}
	const maxPreloadBytes = 4 * 1024 * 1024
	preloaded := false
	if !cfg.rawMode && uncompSize > 0 && uncompSize <= maxPreloadBytes {
		prc, perr := xp.pkg.openPart(sm.partPath)
		if perr != nil {
			return nil, perr
		}
		initCap := int(uncompSize)
		var bp *[]byte
		if pooled := xlsxStreamSheetBufPool.Get(); pooled != nil {
			bp = pooled.(*[]byte)
		}
		if bp == nil || cap(*bp) < initCap {
			b := make([]byte, 0, initCap)
			bp = &b
		} else {
			*bp = (*bp)[:0]
		}
		tmp := make([]byte, 32*1024)
		overflow := false
		var rerr error
		for {
			n, err := prc.Read(tmp)
			if n > 0 {
				if len(*bp)+n > maxPreloadBytes {
					overflow = true
					break
				}
				*bp = append(*bp, tmp[:n]...)
			}
			if err != nil {
				if !errors.Is(err, io.EOF) {
					rerr = err
				}
				break
			}
		}
		_ = prc.Close()
		if rerr != nil {
			xlsxPutStreamSheetBuf(bp)
			return nil, rerr
		}
		if overflow {
			xlsxPutStreamSheetBuf(bp)
		} else {
			raw := *bp
			var processed []byte
			var merr error
			if xp.pkg != nil && xp.pkg.maxDepth != 0 {
				processed, merr = preprocessMCEXML(raw, mceWithMaxDepth(xp.pkg.maxDepth))
			} else {
				processed, merr = preprocessMCEXML(raw)
			}
			if merr != nil {
				xlsxPutStreamSheetBuf(bp)
				return nil, merr
			}
			rawBuf = bp
			hlRels, _ := xp.pkg.relsByType(sm.partPath, relTypeHyperlink)
			var relMap map[string]opcRel
			if len(hlRels) > 0 {
				relMap = make(map[string]opcRel, len(hlRels))
				for _, rel := range hlRels {
					relMap[rel.ID] = rel
				}
			}
			var hlErr error
			hyperlinks, rangeHyperlinks, hlErr = xlsxStreamParseHyperlinksBytesWithPkg(processed, relMap, xp.pkg)
			if hlErr != nil {
				xlsxPutStreamSheetBuf(bp)
				return nil, hlErr
			}
			sc = &xmlStreamScanner{
				buf:         processed,
				end:         len(processed),
				eof:         true,
				maxTokenBuf: xmlStreamMaxTokenBufSize,
				maxElemText: xmlStreamMaxElemTextSize,
				maxCapture:  xmlStreamMaxCaptureSize,
				maxDepth:    xmlStreamMaxDepth,
				maxNSStack:  xmlStreamMaxNSStack,
			}
			sc.attrs = sc.attrScratch[:0]
			sc.nsStack = sc.nsScratch[:0]
			sc.applyOPCPackageLimits(xp.pkg)
			preloaded = true
		}
	}
	hlPending := false
	if !preloaded {
		if !cfg.rawMode {
			hlPending = true
		}
		var err error
		rc, err = xp.pkg.openXMLPartMCE(sm.partPath)
		if err != nil {
			return nil, err
		}
		sc = newXMLStreamScanner(rc)
		sc.applyOPCPackageLimits(xp.pkg)
	}
	var styles *xlsxStyles
	var pal *[64][3]uint8
	if !cfg.rawMode {
		styles = xp.loadStyles()
		if merr := xp.getMCEErr(); merr != nil {
			if rc != nil {
				_ = rc.Close()
			}
			if rawBuf != nil {
				xlsxPutStreamSheetBuf(rawBuf)
			}
			return nil, merr
		}
		if styles != nil {
			pal = &styles.palette
		}
	}
	_, hasMetaRel := xp.pkg.firstRelByType(xp.wbPath, xlsxRelMetadata)
	hasMeta := xp.pkg.hasPart("xl/metadata.xml") || hasMetaRel
	_, hasWPSRel := xp.pkg.firstRelByType(xp.wbPath, xlsxRelWPSCellImages)
	hasWPSImages := xp.pkg.hasPart("xl/cellimages.xml") || hasWPSRel
	hasCheckboxes := styles != nil && len(styles.checkboxXfIDs) > 0
	keepRead = true
	sr := &SheetRowReader{
		owner:           r,
		xp:              xp,
		partPath:        sm.partPath,
		cfg:             cfg,
		rc:              rc,
		sc:              sc,
		rawBuf:          rawBuf,
		styles:          styles,
		pal:             pal,
		hasMeta:         hasMeta,
		hasCheckboxes:   hasCheckboxes,
		hasWPSImages:    hasWPSImages,
		hyperlinks:      hyperlinks,
		rangeHyperlinks: rangeHyperlinks,
		hlPending:       hlPending,
		sharedMasters:   make(map[int]xlsxSharedFormulaMaster),
		curRowIdx:       -1,
	}
	if cfg.loadComments {
		if _, cerr := sr.Comments(); cerr != nil {
			_ = sr.Close()
			return nil, cerr
		}
		sr.ensureCommentsIndex()
	}
	return sr, nil
}

// ensureSharedStrings 仅在真正遇到共享字符串单元格时按需流式读取sharedStrings.xml，超阈值自动落盘防OOM并在Close时清理
// 返回: error 解析或刷盘共享字符串错误
func (sr *SheetRowReader) ensureSharedStrings() error {
	if sr.ssLoaded {
		return nil
	}
	ssPath := "xl/sharedStrings.xml"
	if r, ok := sr.xp.pkg.firstRelByType(sr.xp.wbPath, relTypeSharedStrings); ok {
		ssPath = sr.xp.pkg.resolveTarget(sr.xp.wbPath, r.Target)
	}
	rc, err := sr.xp.pkg.openXMLPartMCE(ssPath)
	if err != nil {
		if errors.Is(err, ErrPartNotFound) {
			sr.ssLoaded = true
			return nil
		}
		return err
	}
	defer func() {
		_ = rc.Close()
	}()
	sst, perr := xlsxStreamParseSharedStringsStoreWithConfigPkg(rc, sr.xp.theme, sr.pal, sr.xp.tempDir, sr.xp.disableTempFiles, sr.xp.maxSSTMemBytes, sr.xp.pkg)
	if perr != nil {
		return perr
	}
	sr.sst = sst
	sr.ssLoaded = true
	return nil
}

// lookupColStyle 按0基列号查找<cols>区间配置的默认样式索引
// 入参: col 零基列号
// 返回: int 列默认样式索引
func (sr *SheetRowReader) lookupColStyle(col int) int {
	for i := range sr.colStyles {
		r := sr.colStyles[i]
		if col >= r.minCol && col <= r.maxCol {
			return r.styleID
		}
	}
	return 0
}

// parseStreamRowCells 流式消费当前<row>内部全部<c>节点（支持稀疏跳列、空<c>递增与行内乱序共享公式回填）
// 入参: rowIdx 当前行0基行号, rowStyleIdx 当前行默认样式索引
// 返回: error 读取共享字符串或扫描XML错误
func (sr *SheetRowReader) parseStreamRowCells(rowIdx, rowStyleIdx int) error {
	clear(sr.curSparse)
	sr.curSparse = sr.curSparse[:0]
	clear(sr.curCells)
	sr.curCells = sr.curCells[:0]
	curCol := -1
	var pendingShared []int
	depth := 1
	for depth > 0 && sr.sc.next() {
		ev := sr.sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sr.sc.isLocal("c") {
				var refBytes, cTypeBytes, sBytes, cmBytes, vmBytes []byte
				attrs := sr.sc.attrs
				for i := range attrs {
					an := attrs[i].name
					if bytes.IndexByte(an, ':') >= 0 {
						an = xmlLocalNameBytes(an)
					}
					switch len(an) {
					case 1:
						switch an[0] {
						case 'r':
							refBytes = attrs[i].value
						case 't':
							cTypeBytes = attrs[i].value
						case 's':
							sBytes = attrs[i].value
						}
					case 2:
						if sr.hasMeta {
							if an[0] == 'c' && an[1] == 'm' {
								cmBytes = attrs[i].value
							} else if an[0] == 'v' && an[1] == 'm' {
								vmBytes = attrs[i].value
							}
						}
					}
				}
				cellRow, cellCol := rowIdx, -1
				if len(refBytes) > 0 {
					pr, pc, pok := xlsxParseCellRefBytes(refBytes)
					if !pok {
						if ev == xmlStart {
							if err := sr.sc.skipElement(); err != nil {
								return err
							}
						}
						continue
					}
					cellRow, cellCol = pr, pc
				} else {
					if curCol >= math.MaxInt-1 {
						if ev == xmlStart {
							if err := sr.sc.skipElement(); err != nil {
								return err
							}
						}
						continue
					}
					cellCol = curCol + 1
				}
				if cellCol < 0 {
					if ev == xmlStart {
						if err := sr.sc.skipElement(); err != nil {
							return err
						}
					}
					continue
				}
				curCol = cellCol
				if len(sr.cfg.colSet) > 0 && !sr.cfg.colSet[cellCol] {
					if ev == xmlStart {
						cDepth := 1
						for cDepth > 0 && sr.sc.next() {
							cev := sr.sc.event()
							switch cev {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sr.sc.isLocal("f") {
									fType := ""
									fSI := -1
									for i := range sr.sc.attrs {
										an := sr.sc.attrs[i].name
										if bytes.IndexByte(an, ':') >= 0 {
											an = xmlLocalNameBytes(an)
										}
										if len(an) == 1 && an[0] == 't' {
											fType = decodeXMLText(sr.sc.attrs[i].value)
										} else if len(an) == 2 && an[0] == 's' && an[1] == 'i' {
											if siV, ok := parseIntBytes(sr.sc.attrs[i].value); ok && siV >= 0 {
												fSI = int(siV)
											}
										}
									}
									if cev == xmlStart {
										if strings.EqualFold(fType, "shared") && fSI >= 0 {
											fRaw, _ := sr.sc.readElementText()
											if formula := decodeXString(fRaw); formula != "" {
												sr.sharedMasters[fSI] = xlsxSharedFormulaMaster{row: cellRow, col: cellCol, formula: formula}
											}
										} else {
											_ = sr.sc.skipElement()
										}
									}
									continue
								}
								if cev == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
					}
					continue
				}
				cTypeCode := byte(0)
				if len(cTypeBytes) == 1 {
					cTypeCode = cTypeBytes[0]
				} else if len(cTypeBytes) == 3 && cTypeBytes[0] == 's' && cTypeBytes[1] == 't' && cTypeBytes[2] == 'r' {
					cTypeCode = 1
				} else if len(cTypeBytes) == 9 && string(cTypeBytes) == "inlineStr" {
					cTypeCode = 2
				}
				styleIdx := 0
				if !sr.cfg.rawMode {
					if len(sBytes) > 0 {
						if sv, ok := parseIntBytes(sBytes); ok && sv >= 0 {
							styleIdx = int(sv)
						}
					} else if rowStyleIdx > 0 {
						styleIdx = rowStyleIdx
					} else if len(sr.colStyles) > 0 {
						if cs := sr.lookupColStyle(cellCol); cs > 0 {
							styleIdx = cs
						}
					}
				}
				cmIdx := 0
				if len(cmBytes) > 0 {
					if cv, ok := parseIntBytes(cmBytes); ok && cv > 0 {
						cmIdx = int(cv)
					}
				}
				vmIdx := 0
				if len(vmBytes) > 0 {
					if vv, ok := parseIntBytes(vmBytes); ok && vv > 0 {
						vmIdx = int(vv)
					}
				}
				var rawVal, formula, fType, fRef, fR1, fR2, inlineStr, inlinePhonetic string
				var rawInt int64
				var rawFloat float64
				hasRawInt := false
				hasRawFloat := false
				rawBool := false
				var inlineRuns []CellRichRun
				fSI := -1
				fDT2D, fDTR, fDel1, fDel2 := false, false, false, false
				hasFormulaTag := false
				hasCachedVal := false
				if ev == xmlStart {
					cDepth := 1
					for cDepth > 0 && sr.sc.next() {
						cev := sr.sc.event()
						switch cev {
						case xmlStart, xmlSelfClose:
							switch string(sr.sc.localName()) {
							case "v":
								if cDepth == 1 {
									hasCachedVal = true
									if cev == xmlStart {
										vb, _ := sr.sc.readElementBytes()
										if len(vb) > 0 {
											switch cTypeCode {
											case 's':
												if si, ok := parseIntBytes(vb); ok {
													rawInt = si
													hasRawInt = true
												} else {
													rawVal = string(vb)
												}
											case 'b':
												rawBool = xlsxParseBoolBytes(vb)
												if len(vb) == 1 && vb[0] == '1' {
													rawVal = "1"
												} else if len(vb) == 1 && vb[0] == '0' {
													rawVal = "0"
												} else {
													rawVal = string(vb)
												}
											case 0, 'n':
												rawVal = string(vb)
												if fv, ok := parseFloatBytes(vb); ok {
													rawFloat = fv
													hasRawFloat = true
												}
											default:
												rawVal = string(vb)
											}
										}
									}
									continue
								}
							case "f":
								if cDepth == 1 {
									hasFormulaTag = true
									fAttrs := sr.sc.attrs
									for i := range fAttrs {
										an := fAttrs[i].name
										if bytes.IndexByte(an, ':') >= 0 {
											an = xmlLocalNameBytes(an)
										}
										switch len(an) {
										case 1:
											if an[0] == 't' {
												fType = decodeXMLText(fAttrs[i].value)
											}
										case 2:
											if an[0] == 's' && an[1] == 'i' {
												if siV, ok := parseIntBytes(fAttrs[i].value); ok && siV >= 0 {
													fSI = int(siV)
												}
											} else if an[0] == 'r' && an[1] == '1' {
												fR1 = decodeXMLText(fAttrs[i].value)
											} else if an[0] == 'r' && an[1] == '2' {
												fR2 = decodeXMLText(fAttrs[i].value)
											}
										case 3:
											if an[0] == 'r' && an[1] == 'e' && an[2] == 'f' {
												fRef = decodeXMLText(fAttrs[i].value)
											} else if an[0] == 'd' && an[1] == 't' && an[2] == 'r' {
												fDTR = xlsxParseBoolBytes(fAttrs[i].value)
											}
										case 4:
											if an[0] == 'd' && an[1] == 't' && an[2] == '2' && an[3] == 'D' {
												fDT2D = xlsxParseBoolBytes(fAttrs[i].value)
											} else if an[0] == 'd' && an[1] == 'e' && an[2] == 'l' && an[3] == '1' {
												fDel1 = xlsxParseBoolBytes(fAttrs[i].value)
											} else if an[0] == 'd' && an[1] == 'e' && an[2] == 'l' && an[3] == '2' {
												fDel2 = xlsxParseBoolBytes(fAttrs[i].value)
											}
										}
									}
									if cev == xmlStart {
										fRaw, _ := sr.sc.readElementText()
										formula = decodeXString(fRaw)
									}
									continue
								}
							case "is":
								if cDepth == 1 && cev == xmlStart {
									inlineStr, inlineRuns, inlinePhonetic = xlsxStreamScanRichStringBlock(sr.sc, sr.xp.theme, sr.pal)
									continue
								}
							case "rPh":
								if cev == xmlStart {
									pDepth := 1
									for pDepth > 0 && sr.sc.next() {
										pev := sr.sc.event()
										if pev == xmlStart {
											if sr.sc.isLocal("t") {
												pRaw, _ := sr.sc.readElementText()
												inlinePhonetic += decodeXString(pRaw)
												continue
											}
											pDepth++
										} else if pev == xmlEnd {
											pDepth--
										}
									}
								}
								continue
							case "t":
								if cev == xmlStart {
									tRaw, _ := sr.sc.readElementText()
									inlineStr += decodeXString(tRaw)
									continue
								}
							}
							if cev == xmlStart {
								cDepth++
							}
						case xmlEnd:
							cDepth--
						}
					}
				}
				needLateShared := false
				if hasFormulaTag && strings.EqualFold(fType, "shared") && fSI >= 0 {
					if formula != "" {
						sr.sharedMasters[fSI] = xlsxSharedFormulaMaster{row: cellRow, col: cellCol, formula: formula}
					} else if master, ok := sr.sharedMasters[fSI]; ok {
						formula = xlsxShiftFormula(master.formula, cellRow-master.row, cellCol-master.col)
					} else {
						needLateShared = true
					}
				}
				var st *CellStyle
				numFmtID := 0
				if !sr.cfg.rawMode && sr.styles != nil {
					st, numFmtID = sr.styles.styleAt(styleIdx)
				}
				var cell Cell
				cell.Formula = formula
				cell.FormulaType = fType
				cell.FormulaRef = fRef
				cell.FormulaSharedIndex = fSI
				cell.DataTable2D = fDT2D
				cell.DataTableRow = fDTR
				cell.DataTableR1 = fR1
				cell.DataTableR2 = fR2
				cell.DataTableDel1 = fDel1
				cell.DataTableDel2 = fDel2
				cell.hasCachedValue = hasCachedVal
				if cmIdx > 0 {
					if !sr.metaLoaded && sr.xp != nil {
						sr.metaLoaded = true
						sr.metaInfo = sr.xp.loadMetadata()
					}
					if sr.metaInfo != nil {
						if daProp, okDA := sr.metaInfo.dynamicArrayCM[cmIdx]; okDA {
							cell.DynamicArray = true
							cell.daHasProps = true
							cell.daDynamic = daProp.fDynamic
							cell.daCollapsed = daProp.fCollapsed
							if fRef != "" {
								cell.SpillRef = fRef
							}
						}
						if sr.metaInfo.pythonCM[cmIdx] {
							cell.isPython = true
						}
					}
				}
				wantImages := !sr.cfg.rawMode
				if sr.cfg.hasImagesOpt {
					wantImages = sr.cfg.loadImages
				}
				if vmIdx > 0 && wantImages {
					if !sr.metaLoaded && sr.xp != nil {
						sr.metaLoaded = true
						sr.metaInfo = sr.xp.loadMetadata()
					}
					if sr.metaInfo != nil {
						if rvIdx, ok := sr.metaInfo.richValueVM[vmIdx]; ok {
							if !sr.richLoaded && sr.xp != nil {
								sr.richLoaded = true
								sr.richImages = sr.xp.loadRichImages()
							}
							if ci, cok := sr.richImages[rvIdx]; cok {
								cp := ci
								cp.Data = append([]byte(nil), ci.Data...)
								cell.Image = &cp
							}
						}
					}
				}
				if sr.hasWPSImages && cell.Image == nil && formula != "" && wantImages {
					if dispID, ok := xlsxExtractDispImgID(formula); ok {
						if !sr.wpsLoaded && sr.xp != nil {
							sr.wpsLoaded = true
							sr.wpsImages = sr.xp.loadWPSCellImages()
						}
						if ci, cok := sr.wpsImages[dispID]; cok {
							cp := ci
							cp.Data = append([]byte(nil), ci.Data...)
							cell.Image = &cp
						}
					}
				}
				if sr.hasCheckboxes && !sr.cfg.rawMode && sr.styles.checkboxXfIDs[styleIdx] {
					cell.IsCheckbox = true
				}
				if sr.hyperlinks != nil {
					if hl, ok := sr.hyperlinks[xlsxMergeKey{row: cellRow, col: cellCol}]; ok {
						cell.LinkURI = hl.uri
						cell.LinkLocation = hl.location
						cell.LinkTooltip = hl.tooltip
					}
				}
				if cell.LinkURI == "" && cell.LinkLocation == "" && len(sr.rangeHyperlinks) > 0 {
					for i := len(sr.rangeHyperlinks) - 1; i >= 0; i-- {
						rhl := sr.rangeHyperlinks[i]
						if cellRow >= rhl.rng.StartRow && cellRow <= rhl.rng.EndRow && cellCol >= rhl.rng.StartCol && cellCol <= rhl.rng.EndCol {
							cell.LinkURI = rhl.uri
							cell.LinkLocation = rhl.location
							cell.LinkTooltip = rhl.tooltip
							break
						}
					}
				}
				if st != nil {
					cell.Style = st
				}
				numFmtCode := ""
				if st != nil {
					numFmtCode = st.NumberFormat
				}
				switch cTypeCode {
				case 's':
					if hasRawInt || rawVal != "" {
						if err := sr.ensureSharedStrings(); err != nil {
							return err
						}
						cell.Type = CellString
						si := int(rawInt)
						okSI := hasRawInt
						if !okSI {
							if parsed, err := strconv.Atoi(strings.TrimSpace(rawVal)); err == nil {
								si = parsed
								okSI = true
							}
						}
						if okSI && sr.sst != nil {
							if item, ok := sr.sst.get(si); ok {
								cell.Raw = item.text
								cell.Text = item.text
								cell.Phonetic = item.phonetic
								if !sr.cfg.rawMode {
									if len(item.runs) > 0 {
										cell.RichText = xlsxCloneRichRuns(item.runs)
									} else if numFmtCode != "" {
										fv := xlsxFormatTextValue(item.text, numFmtCode, sr.pal)
										cell.Text = fv.text
										cell.NumColor = fv.color
									}
								}
							}
						}
					}
				case 2:
					cell.Type = CellString
					cell.Raw = inlineStr
					cell.Text = inlineStr
					cell.Phonetic = inlinePhonetic
					if !sr.cfg.rawMode {
						if len(inlineRuns) > 0 {
							cell.RichText = inlineRuns
						} else if numFmtCode != "" {
							fv := xlsxFormatTextValue(inlineStr, numFmtCode, sr.pal)
							cell.Text = fv.text
							cell.NumColor = fv.color
						}
					}
				case 1:
					decoded := decodeXString(rawVal)
					cell.Type = CellString
					cell.Raw = decoded
					if !sr.cfg.rawMode && numFmtCode != "" {
						fv := xlsxFormatTextValue(decoded, numFmtCode, sr.pal)
						cell.Text = fv.text
						cell.NumColor = fv.color
					} else {
						cell.Text = decoded
					}
				case 'b':
					cell.Type = CellBool
					cell.Raw = rawVal
					if rawBool {
						cell.Text = "TRUE"
					} else {
						cell.Text = "FALSE"
					}
				case 'e':
					cell.Type = CellError
					cell.Raw = rawVal
					cell.Text = rawVal
				case 'd':
					cell.Type = CellDate
					cell.origDateISO = true
					if sr.cfg.rawMode {
						cell.Raw = rawVal
						cell.Text = rawVal
					} else if ser, ok := xlsxParseISODate(rawVal, sr.xp.date1904); ok {
						cell.Raw = strconv.FormatFloat(ser, 'g', 15, 64)
						useFmt := numFmtCode
						useID := numFmtID
						if useFmt == "" || strings.EqualFold(strings.TrimSpace(useFmt), "General") {
							if strings.ContainsAny(rawVal, "T:") {
								useFmt = "yyyy-mm-dd hh:mm:ss"
							} else {
								useFmt = "yyyy-mm-dd"
							}
							useID = 0
						}
						fv := xlsxFormatNumberFull(ser, useID, useFmt, sr.xp.date1904, sr.pal)
						cell.Text = fv.text
						cell.NumColor = fv.color
					} else {
						cell.Raw = rawVal
						cell.Text = rawVal
					}
				default:
					if rawVal != "" {
						cell.Raw = rawVal
						fv := rawFloat
						isNum := hasRawFloat
						if !isNum {
							if parsed, err := strconv.ParseFloat(strings.TrimSpace(rawVal), 64); err == nil {
								fv = parsed
								isNum = true
							}
						}
						if isNum {
							if sr.cfg.rawMode {
								cell.Type = CellNumber
								cell.Text = rawVal
							} else if numFmtID == 0 && (numFmtCode == "" || numFmtCode == "General") {
								cell.Type = CellNumber
								cell.Text = xlsxFormatGeneralNumber(fv)
							} else {
								if xlsxIsDateFormat(numFmtID, numFmtCode) {
									cell.Type = CellDate
								} else {
									cell.Type = CellNumber
								}
								res := xlsxFormatNumberFull(fv, numFmtID, numFmtCode, sr.xp.date1904, sr.pal)
								cell.Text = res.text
								cell.NumColor = res.color
							}
						} else {
							decoded := decodeXString(rawVal)
							cell.Type = CellString
							cell.Text = decoded
						}
					} else if inlineStr != "" || len(inlineRuns) > 0 {
						cell.Type = CellString
						cell.Raw = inlineStr
						cell.Text = inlineStr
						cell.Phonetic = inlinePhonetic
						if !sr.cfg.rawMode {
							if len(inlineRuns) > 0 {
								cell.RichText = inlineRuns
							} else if numFmtCode != "" {
								fv := xlsxFormatTextValue(inlineStr, numFmtCode, sr.pal)
								cell.Text = fv.text
								cell.NumColor = fv.color
							}
						}
					}
				}
				if cellCol >= 0 {
					pos := -1
					nSp := len(sr.curSparse)
					if nSp > 0 && sr.curSparse[nSp-1].col == cellCol {
						pos = nSp - 1
					} else if nSp == 0 || cellCol > sr.curSparse[nSp-1].col {
						sr.curSparse = append(sr.curSparse, xlsxStreamSparseCell{col: cellCol, cell: cell})
						pos = nSp
					} else {
						idx := sort.Search(nSp, func(i int) bool {
							return sr.curSparse[i].col >= cellCol
						})
						if idx < nSp && sr.curSparse[idx].col == cellCol {
							pos = idx
						} else {
							sr.curSparse = append(sr.curSparse, xlsxStreamSparseCell{})
							copy(sr.curSparse[idx+1:], sr.curSparse[idx:])
							sr.curSparse[idx] = xlsxStreamSparseCell{col: cellCol, cell: cell}
							pos = idx
						}
					}
					if pos >= 0 && pos < len(sr.curSparse) && sr.curSparse[pos].col == cellCol {
						prev := sr.curSparse[pos].cell
						if !(cell.Type == CellEmpty && cell.Formula == "" && cell.Style == nil && !hasFormulaTag && (prev.Type != CellEmpty || prev.Formula != "" || prev.FormulaType != "")) {
							sr.curSparse[pos].cell = cell
						}
					}
					if needLateShared {
						pendingShared = append(pendingShared, cellCol)
					}
				}
				continue
			}
			if ev == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	for _, col := range pendingShared {
		idx := sort.Search(len(sr.curSparse), func(i int) bool {
			return sr.curSparse[i].col >= col
		})
		if idx < len(sr.curSparse) && sr.curSparse[idx].col == col {
			fSI := sr.curSparse[idx].cell.FormulaSharedIndex
			if master, ok := sr.sharedMasters[fSI]; ok {
				sr.curSparse[idx].cell.Formula = xlsxShiftFormula(master.formula, rowIdx-master.row, col-master.col)
			}
		}
	}
	return sr.sc.err()
}

// scanSkippedRowSharedMasters 在跳行区间内轻量扫描被跳过的<row>节点，仅提取共享公式主格模板以防后续行从格丢失公式
// 入参: rowIdx 当前被跳过行的零基行号
// 返回: error XML流扫描错误
func (sr *SheetRowReader) scanSkippedRowSharedMasters(rowIdx int) error {
	curCol := -1
	depth := 1
	for depth > 0 && sr.sc.next() {
		ev := sr.sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sr.sc.isLocal("c") {
				cellRow, cellCol := rowIdx, -1
				if rBytes := xlsxStreamAttrBytes(sr.sc, "r"); len(rBytes) > 0 {
					pr, pc, pok := xlsxParseCellRefBytes(rBytes)
					if !pok {
						if ev == xmlStart {
							if err := sr.sc.skipElement(); err != nil {
								return err
							}
						}
						continue
					}
					cellRow, cellCol = pr, pc
				} else {
					if curCol >= math.MaxInt-1 {
						if ev == xmlStart {
							if err := sr.sc.skipElement(); err != nil {
								return err
							}
						}
						continue
					}
					cellCol = curCol + 1
				}
				if cellCol < 0 {
					if ev == xmlStart {
						if err := sr.sc.skipElement(); err != nil {
							return err
						}
					}
					continue
				}
				curCol = cellCol
				if ev == xmlStart {
					cDepth := 1
					for cDepth > 0 && sr.sc.next() {
						cev := sr.sc.event()
						switch cev {
						case xmlStart, xmlSelfClose:
							if cDepth == 1 && sr.sc.isLocal("f") {
								fType := ""
								fSI := -1
								for i := range sr.sc.attrs {
									an := sr.sc.attrs[i].name
									if bytes.IndexByte(an, ':') >= 0 {
										an = xmlLocalNameBytes(an)
									}
									if len(an) == 1 && an[0] == 't' {
										fType = decodeXMLText(sr.sc.attrs[i].value)
									} else if len(an) == 2 && an[0] == 's' && an[1] == 'i' {
										if siV, ok := parseIntBytes(sr.sc.attrs[i].value); ok && siV >= 0 {
											fSI = int(siV)
										}
									}
								}
								if cev == xmlStart {
									if strings.EqualFold(fType, "shared") && fSI >= 0 {
										fRaw, _ := sr.sc.readElementText()
										if formula := decodeXString(fRaw); formula != "" {
											sr.sharedMasters[fSI] = xlsxSharedFormulaMaster{row: cellRow, col: cellCol, formula: formula}
										}
									} else {
										_ = sr.sc.skipElement()
									}
								}
								continue
							}
							if cev == xmlStart {
								cDepth++
							}
						case xmlEnd:
							cDepth--
						}
					}
				}
				continue
			}
			if ev == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return sr.sc.err()
}

// Next 流式推进至工作表中的下一行数据，并在</sheetData>后自动采集<mergeCells>供查询
// 返回: bool 是否成功读取到下一行数据
func (sr *SheetRowReader) Next() bool {
	return sr.NextContext(context.Background())
}

// styleFastAt 缓存并返回指定样式索引对应的样式指针与格式类型快查条目
// 入参: styleIdx 零基样式索引
// 返回: xlsxStreamStyleFast 样式快查结果
func (sr *SheetRowReader) styleFastAt(styleIdx int) xlsxStreamStyleFast {
	if sr.cfg.rawMode || sr.styles == nil || styleIdx < 0 {
		return xlsxStreamStyleFast{isGeneral: true, loaded: true}
	}
	if styleIdx < len(sr.styleFast) && sr.styleFast[styleIdx].loaded {
		return sr.styleFast[styleIdx]
	}
	st, numFmtID := sr.styles.styleAt(styleIdx)
	numFmtCode := ""
	if st != nil {
		numFmtCode = st.NumberFormat
	}
	isGeneral := numFmtID == 0 && (numFmtCode == "" || numFmtCode == "General")
	isDate := !isGeneral && xlsxIsDateFormat(numFmtID, numFmtCode)
	isCheckbox := sr.hasCheckboxes && sr.styles.checkboxXfIDs[styleIdx]
	entry := xlsxStreamStyleFast{
		style:      st,
		numFmtID:   numFmtID,
		numFmtCode: numFmtCode,
		isGeneral:  isGeneral,
		isDate:     isDate,
		isCheckbox: isCheckbox,
		loaded:     true,
	}
	if styleIdx < 4096 {
		if styleIdx >= len(sr.styleFast) {
			need := max(styleIdx+1, len(sr.styleFast)*2)
			if need < 32 {
				need = 32
			}
			if need > 4096 {
				need = 4096
			}
			next := make([]xlsxStreamStyleFast, need)
			copy(next, sr.styleFast)
			sr.styleFast = next
		}
		sr.styleFast[styleIdx] = entry
	}
	return entry
}

// fastEnsureSheetBytes 确保流式扫描器缓冲内至少拥有足够未读字节以供零压栈行快扫使用
// 入参: minNeed 最少需要的未读字节数
// 返回: bool 是否满足或已成功填充新数据
func (sr *SheetRowReader) fastEnsureSheetBytes(minNeed int) bool {
	sc := sr.sc
	if sc == nil || sc.readErr != nil {
		return false
	}
	if sc.end-sc.pos >= minNeed {
		return true
	}
	if sc.eof || sc.r == nil {
		return sc.end-sc.pos > 0
	}
	if sc.pos > 0 {
		rem := sc.end - sc.pos
		if rem > 0 {
			copy(sc.buf, sc.buf[sc.pos:sc.end])
		}
		sc.pos = 0
		sc.end = rem
	}
	if sc.end == len(sc.buf) {
		newCap := len(sc.buf) * 2
		if newCap < 65536 {
			newCap = 65536
		}
		if sc.maxTokenBuf > 0 && newCap > sc.maxTokenBuf {
			if len(sc.buf) >= sc.maxTokenBuf {
				return false
			}
			newCap = sc.maxTokenBuf
		}
		nb := make([]byte, newCap)
		copy(nb, sc.buf[:sc.end])
		sc.buf = nb
	}
	for sc.end-sc.pos < minNeed && !sc.eof {
		if sc.end == len(sc.buf) {
			break
		}
		n, err := sc.r.Read(sc.buf[sc.end:])
		if n > 0 {
			sc.end += n
		}
		if err != nil {
			if errors.Is(err, io.EOF) {
				sc.eof = true
			} else {
				sc.readErr = err
				return false
			}
		}
		if n == 0 && !sc.eof {
			break
		}
	}
	return sc.end-sc.pos >= minNeed || (sc.eof && sc.end-sc.pos > 0)
}

// nextFastRowContext 在<sheetData>内执行零压栈字节直扫读取下一行，遇到复杂构造时零副作用返回handled=false回退通用扫描器
// 入参: ctx 取消上下文
// 返回: bool handled是否由快扫器接管处理, bool hasRow是否成功读取到一行数据
func (sr *SheetRowReader) nextFastRowContext(ctx context.Context) (bool, bool) {
	sc := sr.sc
	if sc == nil || sc.readErr != nil || sc.capture != nil {
		return false, false
	}
	if sc.maxDepth > 0 && sc.depth+2 >= sc.maxDepth {
		return false, false
	}
	clear(sr.curSparse)
	sr.curSparse = sr.curSparse[:0]
	clear(sr.curCells)
	sr.curCells = sr.curCells[:0]
	for {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				sr.err = err
				return true, false
			}
		}
		for {
			if sc.pos >= sc.end {
				if !sr.fastEnsureSheetBytes(1) {
					if sc.readErr != nil {
						sr.err = sc.readErr
						return true, false
					}
					return false, false
				}
			}
			b := sc.buf[sc.pos]
			if b == ' ' || b == '\t' || b == '\n' || b == '\r' {
				sc.pos++
				continue
			}
			break
		}
		if !sr.fastEnsureSheetBytes(16) {
			if sc.readErr != nil {
				sr.err = sc.readErr
				return true, false
			}
		}
		if sc.pos >= sc.end || sc.buf[sc.pos] != '<' {
			return false, false
		}
		rem := sc.buf[sc.pos:sc.end]
		if len(rem) >= 12 && bytes.HasPrefix(rem, xlsxFastSheetDataClose) {
			sc.pos += 12
			if sc.depth > 0 {
				sc.depth--
			}
			sr.sheetDataDone = true
			sr.drainTailMerges()
			return true, false
		}
		if len(rem) < 5 || rem[1] != 'r' || rem[2] != 'o' || rem[3] != 'w' {
			return false, false
		}
		ch4 := rem[4]
		if ch4 != ' ' && ch4 != '\t' && ch4 != '\n' && ch4 != '\r' && ch4 != '>' && ch4 != '/' {
			return false, false
		}
		rowEndRel := -1
		headEndRel := -1
		selfClosed := false
		searchFrom := 0
		for {
			rem = sc.buf[sc.pos:sc.end]
			if headEndRel < 0 {
				if endIdx := xlsxFastFindTagEnd(rem, 4); endIdx >= 0 {
					headEndRel = endIdx
					if endIdx > 4 && rem[endIdx-1] == '/' {
						selfClosed = true
						rowEndRel = endIdx + 1
					} else {
						searchFrom = headEndRel + 1
					}
				}
			}
			if headEndRel >= 0 && !selfClosed {
				scan := rem[searchFrom:]
				for p := 0; p < len(scan); {
					lt := bytes.IndexByte(scan[p:], '<')
					if lt < 0 {
						break
					}
					p += lt
					if p+1 >= len(scan) {
						break
					}
					c1 := scan[p+1]
					if c1 == '!' || c1 == '?' {
						return false, false
					}
					if c1 == '/' && p+5 <= len(scan) && scan[p+2] == 'r' && scan[p+3] == 'o' && scan[p+4] == 'w' {
						if p+5 == len(scan) {
							break
						}
						if scan[p+5] == '>' {
							rowEndRel = searchFrom + p + 6
							break
						}
						if scan[p+5] == ' ' || scan[p+5] == '\t' || scan[p+5] == '\n' || scan[p+5] == '\r' {
							return false, false
						}
					}
					p++
				}
				if rowEndRel < 0 && len(rem)-6 > searchFrom {
					searchFrom = len(rem) - 6
				}
			}
			if rowEndRel >= 0 {
				break
			}
			prevLen := len(rem)
			if !sr.fastEnsureSheetBytes(prevLen + 1) {
				if sc.readErr != nil {
					sr.err = sc.readErr
					return true, false
				}
				return false, false
			}
			if sc.end-sc.pos == prevLen {
				return false, false
			}
		}
		savedPos := sc.pos
		savedRowIdx := sr.curRowIdx
		rowBuf := sc.buf[sc.pos : sc.pos+rowEndRel]
		sc.pos += rowEndRel
		headAttrEnd := headEndRel
		if selfClosed {
			headAttrEnd = headEndRel - 1
		}
		var rBytes, hiddenBytes, htBytes, olBytes, cfBytes, sBytes []byte
		hasCF := false
		for i := 4; i < headAttrEnd; {
			for i < headAttrEnd && (rowBuf[i] == ' ' || rowBuf[i] == '\t' || rowBuf[i] == '\n' || rowBuf[i] == '\r') {
				i++
			}
			if i >= headAttrEnd {
				break
			}
			ns := i
			for i < headAttrEnd && rowBuf[i] != '=' && rowBuf[i] != ' ' && rowBuf[i] != '\t' && rowBuf[i] != '\n' && rowBuf[i] != '\r' {
				i++
			}
			ne := i
			for i < headAttrEnd && (rowBuf[i] == ' ' || rowBuf[i] == '\t' || rowBuf[i] == '\n' || rowBuf[i] == '\r') {
				i++
			}
			if i >= headAttrEnd || rowBuf[i] != '=' {
				break
			}
			i++
			for i < headAttrEnd && (rowBuf[i] == ' ' || rowBuf[i] == '\t' || rowBuf[i] == '\n' || rowBuf[i] == '\r') {
				i++
			}
			if i >= headAttrEnd {
				break
			}
			q := rowBuf[i]
			if q != '"' && q != '\'' {
				break
			}
			i++
			vs := i
			for i < headAttrEnd && rowBuf[i] != q {
				i++
			}
			ve := i
			if i < headAttrEnd {
				i++
			}
			an := rowBuf[ns:ne]
			if ci := bytes.IndexByte(an, ':'); ci >= 0 {
				an = an[ci+1:]
			}
			val := rowBuf[vs:ve]
			switch len(an) {
			case 1:
				if an[0] == 'r' {
					rBytes = val
				} else if an[0] == 's' {
					sBytes = val
				}
			case 2:
				if an[0] == 'h' && an[1] == 't' {
					htBytes = val
				}
			case 6:
				if string(an) == "hidden" {
					hiddenBytes = val
				}
			case 12:
				if string(an) == "outlineLevel" {
					olBytes = val
				} else if string(an) == "customFormat" {
					cfBytes = val
					hasCF = true
				}
			}
		}
		nextRowIdx := sr.curRowIdx + 1
		if len(rBytes) > 0 {
			if rv, ok := parseIntBytes(rBytes); ok && rv > 0 {
				nextRowIdx = int(rv) - 1
			}
		}
		if sr.cfg.hasRange && sr.cfg.endRow >= 0 && nextRowIdx > sr.cfg.endRow {
			sr.sheetDataDone = true
			return true, false
		}
		sr.curRowIdx = nextRowIdx
		skipThis := false
		if sr.cfg.hasRange && sr.curRowIdx < sr.cfg.startRow {
			skipThis = true
		} else if sr.skippedRows < sr.cfg.skipRows {
			sr.skippedRows++
			skipThis = true
		}
		if skipThis {
			if !selfClosed {
				inner := rowBuf[headEndRel+1 : rowEndRel-6]
				if bytes.Contains(inner, xlsxFastTagF) || bytes.Contains(inner, []byte(":f")) {
					sr.scanFastSkippedRowShared(sr.curRowIdx, 0, inner)
				}
			}
			continue
		}
		sr.curRowHidden = len(hiddenBytes) > 0 && xlsxParseBoolBytes(hiddenBytes)
		sr.curRowHeight = 0
		if len(htBytes) > 0 {
			if ht, ok := parseFloatBytes(htBytes); ok && ht > 0 {
				sr.curRowHeight = ht
			}
		}
		sr.curRowOutline = 0
		if len(olBytes) > 0 {
			if ol, ok := parseIntBytes(olBytes); ok && ol > 0 {
				sr.curRowOutline = int(ol)
			}
		}
		rowStyleIdx := 0
		if len(sBytes) > 0 && (!hasCF || xlsxParseBoolBytes(cfBytes)) {
			if rs, ok := parseIntBytes(sBytes); ok && rs > 0 {
				rowStyleIdx = int(rs)
			}
		}
		sr.curRowStyle = nil
		if !sr.cfg.rawMode && rowStyleIdx > 0 && sr.styles != nil {
			sr.curRowStyle = sr.styleFastAt(rowStyleIdx).style
		}
		if selfClosed {
			return true, true
		}
		inner := rowBuf[headEndRel+1 : rowEndRel-6]
		fallback, err := sr.parseFastRowCells(sr.curRowIdx, rowStyleIdx, inner)
		if fallback {
			clear(sr.curSparse)
			sr.curSparse = sr.curSparse[:0]
			sr.curRowIdx = savedRowIdx
			sc.pos = savedPos
			return false, false
		}
		if err != nil {
			clear(sr.curSparse)
			sr.curSparse = sr.curSparse[:0]
			sr.err = err
			return true, false
		}
		return true, true
	}
}

// scanFastSkippedRowShared 在被跳过的快扫行或单格字节内提取共享公式主格模板并按真实起始列号推算无r属性列坐标
// 入参: rowIdx 当前0基行号, startCol 首格起始0基列号（整行跳过为0，单格跳过为真实cellCol）, inner XML原始字节切片
func (sr *SheetRowReader) scanFastSkippedRowShared(rowIdx, startCol int, inner []byte) {
	sc := acquireXMLScanner(inner)
	defer releaseXMLScanner(sc)
	curCol := startCol - 1
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("c") {
			cellRow, cellCol := rowIdx, -1
			if rAttr := sc.attrValue("r"); rAttr != "" {
				if pr, pc, ok := xlsxParseCellRef(rAttr); ok {
					cellRow, cellCol = pr, pc
				}
			} else if curCol < math.MaxInt-1 {
				cellCol = curCol + 1
			}
			if cellCol < 0 {
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			curCol = cellCol
			if sc.kind == xmlStart {
				cDepth := 1
				for cDepth > 0 && sc.next() {
					if sc.kind == xmlStart || sc.kind == xmlSelfClose {
						if cDepth == 1 && sc.isLocal("f") {
							fType := sc.attrValue("t")
							siV, okSI := parseIntBytes(attrOrEmpty(sc, "si"))
							if sc.kind == xmlStart {
								if strings.EqualFold(fType, "shared") && okSI && siV >= 0 {
									if formula := decodeXString(sc.readElementText()); formula != "" {
										sr.sharedMasters[int(siV)] = xlsxSharedFormulaMaster{row: cellRow, col: cellCol, formula: formula}
									}
								} else {
									sc.skipElement()
								}
							}
							continue
						}
						if sc.kind == xmlStart {
							cDepth++
						}
					} else if sc.kind == xmlEnd {
						cDepth--
					}
				}
			}
		}
	}
}

// parseFastRowCells 对完整<row>内部XML字节执行零压栈单遍单元格解码并填充sr.curSparse，遇到命名空间前缀、CDATA/注释或复杂构造时返回fallback=true回退通用扫描器
// 入参: rowIdx 当前0基行号, rowStyleIdx 当前行默认样式索引, inner <row>内部原始字节切片
// 返回: bool 是否需回退通用扫描器, error 读取共享字符串或解析错误
func (sr *SheetRowReader) parseFastRowCells(rowIdx, rowStyleIdx int, inner []byte) (bool, error) {
	n := len(inner)
	pos := 0
	curCol := -1
	var pendingShared []int
	isXMLSpace := func(b byte) bool {
		return b == ' ' || b == '\t' || b == '\n' || b == '\r'
	}
	skipFastCellClose := func(from int) (int, bool) {
		closeIdx := bytes.Index(inner[from:], xlsxFastCloseC)
		if closeIdx < 0 {
			return 0, false
		}
		body := inner[from : from+closeIdx]
		for p := 0; p < len(body); {
			lt := bytes.IndexByte(body[p:], '<')
			if lt < 0 {
				break
			}
			p += lt
			if p+1 >= len(body) {
				return 0, false
			}
			b1 := body[p+1]
			if b1 == '!' || b1 == '?' {
				return 0, false
			}
			if b1 == '/' && p+2 < len(body) && body[p+2] == 'c' && (p+3 >= len(body) || isXMLSpace(body[p+3])) {
				return 0, false
			}
			end := xlsxFastFindTagEnd(body, p+1)
			if end < 0 {
				return 0, false
			}
			nameStart := p + 1
			if nameStart < end && body[nameStart] == '/' {
				nameStart++
			}
			nameEnd := nameStart
			for nameEnd < end && !isXMLSpace(body[nameEnd]) && body[nameEnd] != '/' {
				nameEnd++
			}
			if bytes.IndexByte(body[nameStart:nameEnd], ':') >= 0 {
				return 0, false
			}
			p = end + 1
		}
		return from + closeIdx + 4, true
	}
	for pos < n {
		lt := bytes.IndexByte(inner[pos:], '<')
		if lt < 0 {
			break
		}
		pos += lt
		if pos+2 >= n {
			return true, nil
		}
		c1 := inner[pos+1]
		if c1 != 'c' {
			return true, nil
		}
		ch2 := inner[pos+2]
		if !isXMLSpace(ch2) && ch2 != '>' && ch2 != '/' {
			return true, nil
		}
		headEnd := xlsxFastFindTagEnd(inner, pos+2)
		if headEnd < 0 {
			return true, nil
		}
		cSelfClose := inner[headEnd-1] == '/'
		attrEnd := headEnd
		if cSelfClose {
			attrEnd = headEnd - 1
		}
		var refBytes, cTypeBytes, sBytes, cmBytes, vmBytes []byte
		for i := pos + 2; i < attrEnd; {
			for i < attrEnd && isXMLSpace(inner[i]) {
				i++
			}
			if i >= attrEnd {
				break
			}
			ns := i
			for i < attrEnd && inner[i] != '=' && !isXMLSpace(inner[i]) {
				i++
			}
			ne := i
			for i < attrEnd && isXMLSpace(inner[i]) {
				i++
			}
			if i >= attrEnd || inner[i] != '=' {
				return true, nil
			}
			i++
			for i < attrEnd && isXMLSpace(inner[i]) {
				i++
			}
			if i >= attrEnd {
				return true, nil
			}
			q := inner[i]
			if q != '"' && q != '\'' {
				return true, nil
			}
			i++
			vs := i
			for i < attrEnd && inner[i] != q {
				i++
			}
			ve := i
			if i < attrEnd {
				i++
			}
			an := inner[ns:ne]
			if ci := bytes.IndexByte(an, ':'); ci >= 0 {
				an = an[ci+1:]
			}
			val := inner[vs:ve]
			switch len(an) {
			case 1:
				switch an[0] {
				case 'r':
					refBytes = val
				case 't':
					cTypeBytes = val
				case 's':
					sBytes = val
				}
			case 2:
				if sr.hasMeta {
					if an[0] == 'c' && an[1] == 'm' {
						cmBytes = val
					} else if an[0] == 'v' && an[1] == 'm' {
						vmBytes = val
					}
				}
			}
		}
		cellRow, cellCol := rowIdx, -1
		if len(refBytes) > 0 {
			pr, pc, pok := xlsxParseCellRefBytes(refBytes)
			if !pok {
				if cSelfClose {
					pos = headEnd + 1
				} else if nextPos, okSkip := skipFastCellClose(headEnd + 1); okSkip {
					pos = nextPos
				} else {
					return true, nil
				}
				continue
			}
			cellRow, cellCol = pr, pc
		} else {
			if curCol >= math.MaxInt-1 {
				if cSelfClose {
					pos = headEnd + 1
				} else if nextPos, okSkip := skipFastCellClose(headEnd + 1); okSkip {
					pos = nextPos
				} else {
					return true, nil
				}
				continue
			}
			cellCol = curCol + 1
		}
		if cellCol < 0 {
			if cSelfClose {
				pos = headEnd + 1
			} else if nextPos, okSkip := skipFastCellClose(headEnd + 1); okSkip {
				pos = nextPos
			} else {
				return true, nil
			}
			continue
		}
		curCol = cellCol
		if len(sr.cfg.colSet) > 0 && !sr.cfg.colSet[cellCol] {
			if cSelfClose {
				pos = headEnd + 1
			} else {
				nextPos, okSkip := skipFastCellClose(headEnd + 1)
				if !okSkip {
					return true, nil
				}
				body := inner[headEnd+1 : nextPos-4]
				cellStart := pos
				pos = nextPos
				if len(body) > 0 && bytes.Contains(body, xlsxFastTagF) {
					sr.scanFastSkippedRowShared(cellRow, cellCol, inner[cellStart:pos])
				}
			}
			continue
		}
		cTypeCode := byte(0)
		if len(cTypeBytes) == 1 {
			cTypeCode = cTypeBytes[0]
		} else if len(cTypeBytes) == 3 && cTypeBytes[0] == 's' && cTypeBytes[1] == 't' && cTypeBytes[2] == 'r' {
			cTypeCode = 1
		} else if len(cTypeBytes) == 9 && string(cTypeBytes) == "inlineStr" {
			cTypeCode = 2
		}
		styleIdx := 0
		if !sr.cfg.rawMode {
			if len(sBytes) > 0 {
				if sv, ok := parseIntBytes(sBytes); ok && sv >= 0 {
					styleIdx = int(sv)
				}
			} else if rowStyleIdx > 0 {
				styleIdx = rowStyleIdx
			} else if len(sr.colStyles) > 0 {
				if cs := sr.lookupColStyle(cellCol); cs > 0 {
					styleIdx = cs
				}
			}
		}
		cmIdx := 0
		if len(cmBytes) > 0 {
			if cv, ok := parseIntBytes(cmBytes); ok && cv > 0 {
				cmIdx = int(cv)
			}
		}
		vmIdx := 0
		if len(vmBytes) > 0 {
			if vv, ok := parseIntBytes(vmBytes); ok && vv > 0 {
				vmIdx = int(vv)
			}
		}
		var rawVal, formula, fType, fRef, fR1, fR2, inlineStr string
		var rawBytes, formulaBytes []byte
		var rawInt int64
		var rawFloat float64
		hasRawInt := false
		hasRawFloat := false
		rawBool := false
		fSI := -1
		fDT2D, fDTR, fDel1, fDel2 := false, false, false, false
		hasFormulaTag := false
		hasCachedVal := false
		if cSelfClose {
			pos = headEnd + 1
		} else {
			bp := headEnd + 1
			closedC := false
			for bp < n {
				blt := bytes.IndexByte(inner[bp:], '<')
				if blt < 0 {
					return true, nil
				}
				bp += blt
				if bp+2 >= n {
					return true, nil
				}
				b1 := inner[bp+1]
				if b1 == '!' || b1 == '?' {
					return true, nil
				}
				if b1 == '/' {
					if bp+3 < n && inner[bp+2] == 'c' && inner[bp+3] == '>' {
						bp += 4
						closedC = true
						break
					}
					return true, nil
				}
				b2 := inner[bp+2]
				if b1 == 'v' && (b2 == '>' || b2 == '/' || isXMLSpace(b2)) {
					hasCachedVal = true
					var vOpenEnd int
					if b2 == '>' {
						vOpenEnd = bp + 2
					} else {
						vOpenEnd = xlsxFastFindTagEnd(inner, bp+2)
						if vOpenEnd < 0 {
							return true, nil
						}
						if inner[vOpenEnd-1] == '/' {
							bp = vOpenEnd + 1
							continue
						}
					}
					vs := vOpenEnd + 1
					vclt := bytes.IndexByte(inner[vs:], '<')
					if vclt < 0 {
						return true, nil
					}
					vb := inner[vs : vs+vclt]
					bp = vs + vclt
					if bp+3 >= n || inner[bp+1] != '/' || inner[bp+2] != 'v' || inner[bp+3] != '>' {
						return true, nil
					}
					bp += 4
					if len(vb) > 0 {
						if bytes.IndexByte(vb, '&') >= 0 {
							rawVal = decodeXMLText(vb)
							rawBytes = nil
							if cTypeCode == 's' {
								if si, ok := parseIntBytes([]byte(rawVal)); ok {
									rawInt = si
									hasRawInt = true
								}
							} else if cTypeCode == 'b' {
								rawBool = xlsxParseBoolBytes([]byte(rawVal))
							} else if cTypeCode == 0 || cTypeCode == 'n' {
								if fv, ok := parseFloatBytes([]byte(rawVal)); ok {
									rawFloat = fv
									hasRawFloat = true
								}
							}
						} else {
							switch cTypeCode {
							case 's':
								if si, ok := parseIntBytes(vb); ok {
									rawInt = si
									hasRawInt = true
								} else {
									rawVal = string(vb)
								}
							case 'b':
								rawBool = xlsxParseBoolBytes(vb)
								if len(vb) == 1 && vb[0] == '1' {
									rawVal = "1"
								} else if len(vb) == 1 && vb[0] == '0' {
									rawVal = "0"
								} else {
									rawVal = string(vb)
								}
							case 0, 'n':
								rawBytes = vb
							default:
								rawVal = string(vb)
							}
						}
					}
					continue
				}
				if b1 == 'f' && (b2 == '>' || b2 == '/' || isXMLSpace(b2)) {
					hasFormulaTag = true
					var fOpenEnd int
					fSelf := false
					if b2 == '>' {
						fOpenEnd = bp + 2
					} else {
						fOpenEnd = xlsxFastFindTagEnd(inner, bp+2)
						if fOpenEnd < 0 {
							return true, nil
						}
						fSelf = inner[fOpenEnd-1] == '/'
						fAttrEnd := fOpenEnd
						if fSelf {
							fAttrEnd = fOpenEnd - 1
						}
						for fi := bp + 2; fi < fAttrEnd; {
							for fi < fAttrEnd && isXMLSpace(inner[fi]) {
								fi++
							}
							if fi >= fAttrEnd {
								break
							}
							fns := fi
							for fi < fAttrEnd && inner[fi] != '=' && !isXMLSpace(inner[fi]) {
								fi++
							}
							fne := fi
							for fi < fAttrEnd && isXMLSpace(inner[fi]) {
								fi++
							}
							if fi >= fAttrEnd || inner[fi] != '=' {
								return true, nil
							}
							fi++
							for fi < fAttrEnd && isXMLSpace(inner[fi]) {
								fi++
							}
							if fi >= fAttrEnd {
								return true, nil
							}
							fq := inner[fi]
							if fq != '"' && fq != '\'' {
								return true, nil
							}
							fi++
							fvs := fi
							for fi < fAttrEnd && inner[fi] != fq {
								fi++
							}
							fve := fi
							if fi < fAttrEnd {
								fi++
							}
							fan := inner[fns:fne]
							if ci := bytes.IndexByte(fan, ':'); ci >= 0 {
								fan = fan[ci+1:]
							}
							fval := inner[fvs:fve]
							switch len(fan) {
							case 1:
								if fan[0] == 't' {
									fType = decodeXMLText(fval)
								}
							case 2:
								if fan[0] == 's' && fan[1] == 'i' {
									if siV, ok := parseIntBytes(fval); ok && siV >= 0 {
										fSI = int(siV)
									}
								} else if fan[0] == 'r' && fan[1] == '1' {
									fR1 = decodeXMLText(fval)
								} else if fan[0] == 'r' && fan[1] == '2' {
									fR2 = decodeXMLText(fval)
								}
							case 3:
								if fan[0] == 'r' && fan[1] == 'e' && fan[2] == 'f' {
									fRef = decodeXMLText(fval)
								} else if fan[0] == 'd' && fan[1] == 't' && fan[2] == 'r' {
									fDTR = xlsxParseBoolBytes(fval)
								}
							case 4:
								if fan[0] == 'd' && fan[1] == 't' && fan[2] == '2' && fan[3] == 'D' {
									fDT2D = xlsxParseBoolBytes(fval)
								} else if fan[0] == 'd' && fan[1] == 'e' && fan[2] == 'l' && fan[3] == '1' {
									fDel1 = xlsxParseBoolBytes(fval)
								} else if fan[0] == 'd' && fan[1] == 'e' && fan[2] == 'l' && fan[3] == '2' {
									fDel2 = xlsxParseBoolBytes(fval)
								}
							}
						}
					}
					if fSelf {
						bp = fOpenEnd + 1
					} else {
						fs := fOpenEnd + 1
						fclt := bytes.IndexByte(inner[fs:], '<')
						if fclt < 0 {
							return true, nil
						}
						fb := inner[fs : fs+fclt]
						bp = fs + fclt
						if bp+3 >= n || inner[bp+1] != '/' || inner[bp+2] != 'f' || inner[bp+3] != '>' {
							return true, nil
						}
						bp += 4
						if len(fb) > 0 {
							if strings.EqualFold(fType, "shared") || sr.hasWPSImages {
								if bytes.IndexByte(fb, '&') >= 0 {
									formula = decodeXString(decodeXMLText(fb))
								} else if bytes.Contains(fb, xlsxFastXEsc) {
									formula = decodeXString(string(fb))
								} else {
									formula = string(fb)
								}
							} else {
								formulaBytes = fb
							}
						}
					}
					continue
				}
				if b1 == 't' && (b2 == '>' || b2 == '/' || isXMLSpace(b2)) {
					var tOpenEnd int
					if b2 == '>' {
						tOpenEnd = bp + 2
					} else {
						tOpenEnd = xlsxFastFindTagEnd(inner, bp+2)
						if tOpenEnd < 0 {
							return true, nil
						}
						if inner[tOpenEnd-1] == '/' {
							bp = tOpenEnd + 1
							continue
						}
					}
					ts := tOpenEnd + 1
					tclt := bytes.IndexByte(inner[ts:], '<')
					if tclt < 0 {
						return true, nil
					}
					tb := inner[ts : ts+tclt]
					bp = ts + tclt
					if bp+3 >= n || inner[bp+1] != '/' || inner[bp+2] != 't' || inner[bp+3] != '>' {
						return true, nil
					}
					bp += 4
					if len(tb) > 0 {
						if bytes.IndexByte(tb, '&') >= 0 {
							inlineStr += decodeXString(decodeXMLText(tb))
						} else if bytes.Contains(tb, xlsxFastXEsc) {
							inlineStr += decodeXString(string(tb))
						} else {
							inlineStr += string(tb)
						}
					}
					continue
				}
				return true, nil
			}
			if !closedC {
				return true, nil
			}
			pos = bp
		}
		needLateShared := false
		if hasFormulaTag && strings.EqualFold(fType, "shared") && fSI >= 0 {
			if formula != "" {
				sr.sharedMasters[fSI] = xlsxSharedFormulaMaster{row: cellRow, col: cellCol, formula: formula}
			} else if master, ok := sr.sharedMasters[fSI]; ok {
				formula = xlsxShiftFormula(master.formula, cellRow-master.row, cellCol-master.col)
			} else {
				needLateShared = true
			}
		}
		sf := sr.styleFastAt(styleIdx)
		var cell Cell
		cell.Formula = formula
		cell.FormulaType = fType
		cell.FormulaRef = fRef
		cell.FormulaSharedIndex = fSI
		cell.DataTable2D = fDT2D
		cell.DataTableRow = fDTR
		cell.DataTableR1 = fR1
		cell.DataTableR2 = fR2
		cell.DataTableDel1 = fDel1
		cell.DataTableDel2 = fDel2
		cell.hasCachedValue = hasCachedVal
		if cmIdx > 0 {
			if !sr.metaLoaded && sr.xp != nil {
				sr.metaLoaded = true
				sr.metaInfo = sr.xp.loadMetadata()
			}
			if sr.metaInfo != nil {
				if daProp, okDA := sr.metaInfo.dynamicArrayCM[cmIdx]; okDA {
					cell.DynamicArray = true
					cell.daHasProps = true
					cell.daDynamic = daProp.fDynamic
					cell.daCollapsed = daProp.fCollapsed
					if fRef != "" {
						cell.SpillRef = fRef
					}
				}
				if sr.metaInfo.pythonCM[cmIdx] {
					cell.isPython = true
				}
			}
		}
		wantImages := !sr.cfg.rawMode
		if sr.cfg.hasImagesOpt {
			wantImages = sr.cfg.loadImages
		}
		if vmIdx > 0 && wantImages {
			if !sr.metaLoaded && sr.xp != nil {
				sr.metaLoaded = true
				sr.metaInfo = sr.xp.loadMetadata()
			}
			if sr.metaInfo != nil {
				if rvIdx, ok := sr.metaInfo.richValueVM[vmIdx]; ok {
					if !sr.richLoaded && sr.xp != nil {
						sr.richLoaded = true
						sr.richImages = sr.xp.loadRichImages()
					}
					if ci, cok := sr.richImages[rvIdx]; cok {
						cp := ci
						cp.Data = append([]byte(nil), ci.Data...)
						cell.Image = &cp
					}
				}
			}
		}
		if sr.hasWPSImages && cell.Image == nil && formula != "" && wantImages {
			if dispID, ok := xlsxExtractDispImgID(formula); ok {
				if !sr.wpsLoaded && sr.xp != nil {
					sr.wpsLoaded = true
					sr.wpsImages = sr.xp.loadWPSCellImages()
				}
				if ci, cok := sr.wpsImages[dispID]; cok {
					cp := ci
					cp.Data = append([]byte(nil), ci.Data...)
					cell.Image = &cp
				}
			}
		}
		if sf.isCheckbox {
			cell.IsCheckbox = true
		}
		if sr.hyperlinks != nil {
			if hl, ok := sr.hyperlinks[xlsxMergeKey{row: cellRow, col: cellCol}]; ok {
				cell.LinkURI = hl.uri
				cell.LinkLocation = hl.location
				cell.LinkTooltip = hl.tooltip
			}
		}
		if cell.LinkURI == "" && cell.LinkLocation == "" && len(sr.rangeHyperlinks) > 0 {
			for i := len(sr.rangeHyperlinks) - 1; i >= 0; i-- {
				rhl := sr.rangeHyperlinks[i]
				if cellRow >= rhl.rng.StartRow && cellRow <= rhl.rng.EndRow && cellCol >= rhl.rng.StartCol && cellCol <= rhl.rng.EndCol {
					cell.LinkURI = rhl.uri
					cell.LinkLocation = rhl.location
					cell.LinkTooltip = rhl.tooltip
					break
				}
			}
		}
		if sf.style != nil {
			cell.Style = sf.style
		}
		switch cTypeCode {
		case 's':
			if hasRawInt || rawVal != "" {
				if err := sr.ensureSharedStrings(); err != nil {
					return false, err
				}
				cell.Type = CellString
				si := int(rawInt)
				okSI := hasRawInt
				if !okSI {
					if parsed, err := strconv.Atoi(strings.TrimSpace(rawVal)); err == nil {
						si = parsed
						okSI = true
					}
				}
				if okSI && sr.sst != nil {
					if item, ok := sr.sst.get(si); ok {
						cell.Raw = item.text
						cell.Text = item.text
						cell.Phonetic = item.phonetic
						if !sr.cfg.rawMode {
							if len(item.runs) > 0 {
								cell.RichText = xlsxCloneRichRuns(item.runs)
							} else if sf.numFmtCode != "" {
								fv := xlsxFormatTextValue(item.text, sf.numFmtCode, sr.pal)
								cell.Text = fv.text
								cell.NumColor = fv.color
							}
						}
					}
				}
			}
		case 2:
			cell.Type = CellString
			cell.Raw = inlineStr
			cell.Text = inlineStr
			if !sr.cfg.rawMode && sf.numFmtCode != "" {
				fv := xlsxFormatTextValue(inlineStr, sf.numFmtCode, sr.pal)
				cell.Text = fv.text
				cell.NumColor = fv.color
			}
		case 1:
			decoded := decodeXString(rawVal)
			cell.Type = CellString
			cell.Raw = decoded
			if !sr.cfg.rawMode && sf.numFmtCode != "" {
				fv := xlsxFormatTextValue(decoded, sf.numFmtCode, sr.pal)
				cell.Text = fv.text
				cell.NumColor = fv.color
			} else {
				cell.Text = decoded
			}
		case 'b':
			cell.Type = CellBool
			cell.Raw = rawVal
			if rawBool {
				cell.Text = "TRUE"
			} else {
				cell.Text = "FALSE"
			}
		case 'e':
			cell.Type = CellError
			cell.Raw = rawVal
			cell.Text = rawVal
		case 'd':
			cell.Type = CellDate
			cell.origDateISO = true
			if sr.cfg.rawMode {
				cell.Raw = rawVal
				cell.Text = rawVal
			} else if ser, ok := xlsxParseISODate(rawVal, sr.xp.date1904); ok {
				cell.Raw = strconv.FormatFloat(ser, 'g', 15, 64)
				useFmt := sf.numFmtCode
				useID := sf.numFmtID
				if useFmt == "" || strings.EqualFold(strings.TrimSpace(useFmt), "General") {
					if strings.ContainsAny(rawVal, "T:") {
						useFmt = "yyyy-mm-dd hh:mm:ss"
					} else {
						useFmt = "yyyy-mm-dd"
					}
					useID = 0
				}
				fv := xlsxFormatNumberFull(ser, useID, useFmt, sr.xp.date1904, sr.pal)
				cell.Text = fv.text
				cell.NumColor = fv.color
			} else {
				cell.Raw = rawVal
				cell.Text = rawVal
			}
		default:
			if len(rawBytes) > 0 || rawVal != "" {
				if sr.cfg.rawMode {
					if rawVal == "" {
						rawVal = string(rawBytes)
					}
					cell.Raw = rawVal
					if hasRawFloat {
						cell.Type = CellNumber
						cell.Text = rawVal
					} else if len(rawBytes) > 0 {
						if _, ok := parseFloatBytes(rawBytes); ok {
							cell.Type = CellNumber
							cell.Text = rawVal
						} else {
							cell.Type = CellString
							cell.Text = decodeXString(rawVal)
						}
					} else if _, err := strconv.ParseFloat(strings.TrimSpace(rawVal), 64); err == nil {
						cell.Type = CellNumber
						cell.Text = rawVal
					} else {
						cell.Type = CellString
						cell.Text = decodeXString(rawVal)
					}
				} else if sf.isGeneral && len(rawBytes) > 0 && xlsxIsCanonicalGeneralNumBytes(rawBytes) {
					s := string(rawBytes)
					cell.Type = CellNumber
					cell.Raw = s
					cell.Text = s
					rawBytes = nil
				} else if !sf.isGeneral && !sf.isDate && len(rawBytes) > 0 {
					if fastText, ok := xlsxTryFormatDecimalBytesFast(rawBytes, sf.numFmtCode); ok {
						cell.Type = CellNumber
						cell.Text = fastText
					} else if fv, ok := parseFloatBytes(rawBytes); ok {
						cell.Type = CellNumber
						res := xlsxFormatNumberFull(fv, sf.numFmtID, sf.numFmtCode, sr.xp.date1904, sr.pal)
						cell.Text = res.text
						cell.NumColor = res.color
					} else {
						rawVal = string(rawBytes)
						rawBytes = nil
						cell.Raw = rawVal
						cell.Type = CellString
						cell.Text = decodeXString(rawVal)
					}
				} else if len(rawBytes) > 0 {
					if fv, ok := parseFloatBytes(rawBytes); ok {
						if sf.isGeneral {
							cell.Type = CellNumber
							cell.Text = xlsxFormatGeneralNumber(fv)
						} else {
							if sf.isDate {
								cell.Type = CellDate
							} else {
								cell.Type = CellNumber
							}
							res := xlsxFormatNumberFull(fv, sf.numFmtID, sf.numFmtCode, sr.xp.date1904, sr.pal)
							cell.Text = res.text
							cell.NumColor = res.color
						}
					} else {
						rawVal = string(rawBytes)
						rawBytes = nil
						cell.Raw = rawVal
						cell.Type = CellString
						cell.Text = decodeXString(rawVal)
					}
				} else {
					cell.Raw = rawVal
					fv := rawFloat
					isNum := hasRawFloat
					if !isNum {
						if parsed, err := strconv.ParseFloat(strings.TrimSpace(rawVal), 64); err == nil {
							fv = parsed
							isNum = true
						}
					}
					if isNum {
						if sf.isGeneral {
							cell.Type = CellNumber
							cell.Text = xlsxFormatGeneralNumber(fv)
						} else {
							if sf.isDate {
								cell.Type = CellDate
							} else {
								cell.Type = CellNumber
							}
							res := xlsxFormatNumberFull(fv, sf.numFmtID, sf.numFmtCode, sr.xp.date1904, sr.pal)
							cell.Text = res.text
							cell.NumColor = res.color
						}
					} else {
						cell.Type = CellString
						cell.Text = decodeXString(rawVal)
					}
				}
			} else if inlineStr != "" {
				cell.Type = CellString
				cell.Raw = inlineStr
				cell.Text = inlineStr
				if !sr.cfg.rawMode && sf.numFmtCode != "" {
					fv := xlsxFormatTextValue(inlineStr, sf.numFmtCode, sr.pal)
					cell.Text = fv.text
					cell.NumColor = fv.color
				}
			}
		}
		nSp := len(sr.curSparse)
		posIdx := -1
		if nSp > 0 && sr.curSparse[nSp-1].col == cellCol {
			posIdx = nSp - 1
		} else if nSp == 0 || cellCol > sr.curSparse[nSp-1].col {
			sr.curSparse = append(sr.curSparse, xlsxStreamSparseCell{col: cellCol, cell: cell, rawBytes: rawBytes, formulaBytes: formulaBytes})
			posIdx = nSp
		} else {
			idx := sort.Search(nSp, func(i int) bool {
				return sr.curSparse[i].col >= cellCol
			})
			if idx < nSp && sr.curSparse[idx].col == cellCol {
				posIdx = idx
			} else {
				sr.curSparse = append(sr.curSparse, xlsxStreamSparseCell{})
				copy(sr.curSparse[idx+1:], sr.curSparse[idx:])
				sr.curSparse[idx] = xlsxStreamSparseCell{col: cellCol, cell: cell, rawBytes: rawBytes, formulaBytes: formulaBytes}
				posIdx = idx
			}
		}
		if posIdx >= 0 && posIdx < len(sr.curSparse) && sr.curSparse[posIdx].col == cellCol {
			prev := sr.curSparse[posIdx].cell
			if !(cell.Type == CellEmpty && cell.Formula == "" && len(formulaBytes) == 0 && cell.Style == nil && !hasFormulaTag && (prev.Type != CellEmpty || prev.Formula != "" || len(sr.curSparse[posIdx].formulaBytes) > 0 || prev.FormulaType != "")) {
				sr.curSparse[posIdx].cell = cell
				sr.curSparse[posIdx].rawBytes = rawBytes
				sr.curSparse[posIdx].formulaBytes = formulaBytes
			}
		}
		if needLateShared {
			pendingShared = append(pendingShared, cellCol)
		}
	}
	for _, col := range pendingShared {
		idx := sort.Search(len(sr.curSparse), func(i int) bool {
			return sr.curSparse[i].col >= col
		})
		if idx < len(sr.curSparse) && sr.curSparse[idx].col == col {
			fSI := sr.curSparse[idx].cell.FormulaSharedIndex
			if master, ok := sr.sharedMasters[fSI]; ok {
				sr.curSparse[idx].cell.Formula = xlsxShiftFormula(master.formula, rowIdx-master.row, col-master.col)
			}
		}
	}
	return false, nil
}

// NextContext 在支持上下文取消的前提下流式推进至工作表的下一行匹配数据（支持行跳过、行范围截断与行元数据采集）
// 入参: ctx 取消上下文，nil时不检查取消
// 返回: bool 是否成功读取到下一行数据
func (sr *SheetRowReader) NextContext(ctx context.Context) bool {
	if sr == nil || sr.closed || sr.sheetDataDone || sr.err != nil || sr.sc == nil {
		return false
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			sr.err = err
			return false
		}
	}
	if sr.inSheetData {
		if handled, hasRow := sr.nextFastRowContext(ctx); handled {
			return hasRow
		}
	} else {
		clear(sr.curSparse)
		sr.curSparse = sr.curSparse[:0]
		clear(sr.curCells)
		sr.curCells = sr.curCells[:0]
	}
	for sr.sc.next() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				sr.err = err
				return false
			}
		}
		ev := sr.sc.event()
		if !sr.inSheetData {
			if ev == xmlStart || ev == xmlSelfClose {
				switch string(sr.sc.localName()) {
				case "col":
					minC, ok1 := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "min"))
					maxC, ok2 := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "max"))
					cStyle, hasStyle := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "style"))
					if ok1 && ok2 && minC > 0 && maxC >= minC {
						if hasStyle && cStyle > 0 {
							sr.colStyles = append(sr.colStyles, xlsxStreamColStyleRange{
								minCol:  int(minC) - 1,
								maxCol:  int(maxC) - 1,
								styleID: int(cStyle),
							})
						}
						if !sr.colsLoaded {
							cm := SheetColumnMeta{
								MinCol:      int(minC) - 1,
								MaxCol:      int(maxC) - 1,
								CustomWidth: xlsxParseBoolBytes(xlsxStreamAttrBytes(sr.sc, "customWidth")),
								Hidden:      xlsxParseBoolBytes(xlsxStreamAttrBytes(sr.sc, "hidden")),
								Collapsed:   xlsxParseBoolBytes(xlsxStreamAttrBytes(sr.sc, "collapsed")),
							}
							if wChars, okW := parseFloatBytes(xlsxStreamAttrBytes(sr.sc, "width")); okW && wChars > 0 {
								cm.WidthChars = wChars
								cm.WidthPt = xlsxColWidthCharsToPt(wChars, 0)
							}
							if ol, okOL := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "outlineLevel")); okOL && ol > 0 {
								cm.OutlineLevel = int(ol)
							}
							if hasStyle && cStyle > 0 && sr.styles != nil {
								cm.Style, _ = sr.styles.styleAt(int(cStyle))
							}
							sr.colsMeta = append(sr.colsMeta, cm)
						}
					}
				case "sheetData":
					sr.colsLoaded = true
					if ev == xmlSelfClose {
						sr.sheetDataDone = true
						sr.drainTailMerges()
						return false
					}
					sr.inSheetData = true
					if handled, hasRow := sr.nextFastRowContext(ctx); handled {
						return hasRow
					}
				}
			}
			continue
		}
		if ev == xmlEnd && sr.sc.isLocal("sheetData") {
			sr.sheetDataDone = true
			sr.drainTailMerges()
			return false
		}
		if (ev == xmlStart || ev == xmlSelfClose) && sr.sc.isLocal("row") {
			var rBytes, hiddenBytes, htBytes, olBytes, cfBytes, sBytes []byte
			hasCF := false
			rAttrs := sr.sc.attrs
			for i := range rAttrs {
				an := rAttrs[i].name
				if bytes.IndexByte(an, ':') >= 0 {
					an = xmlLocalNameBytes(an)
				}
				switch len(an) {
				case 1:
					if an[0] == 'r' {
						rBytes = rAttrs[i].value
					} else if an[0] == 's' {
						sBytes = rAttrs[i].value
					}
				case 2:
					if an[0] == 'h' && an[1] == 't' {
						htBytes = rAttrs[i].value
					}
				case 6:
					if string(an) == "hidden" {
						hiddenBytes = rAttrs[i].value
					}
				case 12:
					if string(an) == "outlineLevel" {
						olBytes = rAttrs[i].value
					} else if string(an) == "customFormat" {
						cfBytes = rAttrs[i].value
						hasCF = true
					}
				}
			}
			nextRowIdx := sr.curRowIdx + 1
			if len(rBytes) > 0 {
				if rv, ok := parseIntBytes(rBytes); ok && rv > 0 {
					nextRowIdx = int(rv) - 1
				}
			}
			if sr.cfg.hasRange && sr.cfg.endRow >= 0 && nextRowIdx > sr.cfg.endRow {
				sr.sheetDataDone = true
				return false
			}
			sr.curRowIdx = nextRowIdx
			skipThis := false
			if sr.cfg.hasRange && sr.curRowIdx < sr.cfg.startRow {
				skipThis = true
			} else if sr.skippedRows < sr.cfg.skipRows {
				sr.skippedRows++
				skipThis = true
			}
			if skipThis {
				if ev == xmlStart {
					if err := sr.scanSkippedRowSharedMasters(sr.curRowIdx); err != nil {
						sr.err = err
						return false
					}
				}
				continue
			}
			sr.curRowHidden = len(hiddenBytes) > 0 && xlsxParseBoolBytes(hiddenBytes)
			sr.curRowHeight = 0
			if len(htBytes) > 0 {
				if ht, ok := parseFloatBytes(htBytes); ok && ht > 0 {
					sr.curRowHeight = ht
				}
			}
			sr.curRowOutline = 0
			if len(olBytes) > 0 {
				if ol, ok := parseIntBytes(olBytes); ok && ol > 0 {
					sr.curRowOutline = int(ol)
				}
			}
			rowStyleIdx := 0
			if len(sBytes) > 0 && (!hasCF || xlsxParseBoolBytes(cfBytes)) {
				if rs, ok := parseIntBytes(sBytes); ok && rs > 0 {
					rowStyleIdx = int(rs)
				}
			}
			sr.curRowStyle = nil
			if !sr.cfg.rawMode && rowStyleIdx > 0 && sr.styles != nil {
				sr.curRowStyle, _ = sr.styles.styleAt(rowStyleIdx)
			}
			if ev == xmlSelfClose {
				clear(sr.curSparse)
				sr.curSparse = sr.curSparse[:0]
				clear(sr.curCells)
				sr.curCells = sr.curCells[:0]
				return true
			}
			if err := sr.parseStreamRowCells(sr.curRowIdx, rowStyleIdx); err != nil {
				sr.err = err
				return false
			}
			return true
		}
	}
	if err := sr.sc.err(); err != nil {
		sr.err = err
	}
	sr.sheetDataDone = true
	return false
}

// drainTailMerges 在流式读取完</sheetData>后顺带消费尾部<mergeCells>列表以零额外开销支持MergedCells查询
func (sr *SheetRowReader) drainTailMerges() {
	if sr.mergesLoaded || sr.sc == nil {
		return
	}
	sr.mergesLoaded = true
	for sr.sc.next() {
		ev := sr.sc.event()
		if (ev == xmlStart || ev == xmlSelfClose) && sr.sc.isLocal("mergeCell") {
			if m, ok := xlsxParseRangeRef(sr.sc.attrValue("ref")); ok {
				sr.merges = append(sr.merges, m)
			}
		}
	}
}

// MergedCells 返回当前流式工作表的全部合并单元格区域清单（随时可调用，按需流式扫描并缓存）
// 返回: []CellRange 合并单元格区域副本切片, error 关闭、打开或扫描错误
func (sr *SheetRowReader) MergedCells() ([]CellRange, error) {
	if sr == nil || sr.closed {
		return nil, os.ErrClosed
	}
	if !sr.mergesLoaded {
		sr.mergesLoaded = true
		if sr.xp != nil && sr.partPath != "" {
			rc, err := sr.xp.pkg.openXMLPartMCE(sr.partPath)
			if err != nil {
				return nil, err
			}
			merges, perr := xlsxStreamScanMergesFromReaderWithPkg(rc, sr.xp.pkg)
			_ = rc.Close()
			if perr != nil {
				return nil, perr
			}
			sr.merges = merges
		}
	}
	if len(sr.merges) == 0 {
		return nil, nil
	}
	out := make([]CellRange, len(sr.merges))
	copy(out, sr.merges)
	return out, nil
}

// Columns 返回当前流式工作表<cols>节定义的列宽、隐藏、折叠、大纲层级与列样式元数据（按需流式扫描头节点并缓存）
// 返回: []SheetColumnMeta 列元数据副本切片, error 关闭、打开或扫描错误
func (sr *SheetRowReader) Columns() ([]SheetColumnMeta, error) {
	if sr == nil || sr.closed {
		return nil, os.ErrClosed
	}
	if !sr.colsLoaded {
		sr.colsLoaded = true
		sr.colsMeta = nil
		if sr.xp != nil && sr.partPath != "" {
			styles := sr.styles
			if styles == nil {
				styles = sr.xp.loadStyles()
			}
			rc, err := sr.xp.pkg.openXMLPartMCE(sr.partPath)
			if err != nil {
				return nil, err
			}
			sc := newXMLStreamScanner(rc)
			sc.applyOPCPackageLimits(sr.xp.pkg)
			for sc.next() {
				ev := sc.event()
				if ev == xmlEnd && sc.isLocal("cols") {
					break
				}
				if ev != xmlStart && ev != xmlSelfClose {
					continue
				}
				if sc.isLocal("sheetData") {
					break
				}
				if sc.isLocal("col") {
					minC, ok1 := parseIntBytes(xlsxStreamAttrBytes(sc, "min"))
					maxC, ok2 := parseIntBytes(xlsxStreamAttrBytes(sc, "max"))
					if ok1 && ok2 && minC > 0 && maxC >= minC {
						cm := SheetColumnMeta{
							MinCol:      int(minC) - 1,
							MaxCol:      int(maxC) - 1,
							CustomWidth: xlsxParseBoolBytes(xlsxStreamAttrBytes(sc, "customWidth")),
							Hidden:      xlsxParseBoolBytes(xlsxStreamAttrBytes(sc, "hidden")),
							Collapsed:   xlsxParseBoolBytes(xlsxStreamAttrBytes(sc, "collapsed")),
						}
						if wChars, okW := parseFloatBytes(xlsxStreamAttrBytes(sc, "width")); okW && wChars > 0 {
							cm.WidthChars = wChars
							cm.WidthPt = xlsxColWidthCharsToPt(wChars, 0)
						}
						if ol, okOL := parseIntBytes(xlsxStreamAttrBytes(sc, "outlineLevel")); okOL && ol > 0 {
							cm.OutlineLevel = int(ol)
						}
						if cStyle, hasStyle := parseIntBytes(xlsxStreamAttrBytes(sc, "style")); hasStyle && cStyle > 0 && styles != nil {
							cm.Style, _ = styles.styleAt(int(cStyle))
						}
						sr.colsMeta = append(sr.colsMeta, cm)
					}
				}
			}
			perr := sc.err()
			_ = rc.Close()
			if perr != nil {
				return nil, perr
			}
		}
	}
	if len(sr.colsMeta) == 0 {
		return nil, nil
	}
	out := make([]SheetColumnMeta, len(sr.colsMeta))
	for i, cm := range sr.colsMeta {
		if cm.Style != nil {
			cm.Style = cm.Style.Clone()
		}
		out[i] = cm
	}
	return out, nil
}

// Tables 返回当前流式工作表关联的全部Excel结构化表格（ListObject）元数据切片（按需读取表部件并缓存）
// 返回: []SheetTable 结构化表格副本切片, error 关闭或读取错误
func (sr *SheetRowReader) Tables() ([]SheetTable, error) {
	if sr == nil || sr.closed {
		return nil, os.ErrClosed
	}
	if !sr.tablesLoaded {
		sr.tablesLoaded = true
		if sr.xp != nil && sr.partPath != "" {
			if tRels, err := sr.xp.pkg.relsByType(sr.partPath, relTypeTable); err == nil {
				for _, rel := range tRels {
					target := sr.xp.pkg.resolveTarget(sr.partPath, rel.Target)
					raw, rerr := sr.xp.pkg.readXMLPartMCE(target)
					if xlsxIsMCEFatalErr(rerr) {
						sr.tablesLoaded = false
						return nil, rerr
					}
					if rerr == nil && len(raw) > 0 {
						if tbl, ok := xlsxParseTableXML(raw); ok {
							sr.tables = append(sr.tables, tbl)
						}
					}
				}
			}
		}
	}
	if len(sr.tables) == 0 {
		return nil, nil
	}
	out := make([]SheetTable, len(sr.tables))
	for i, tbl := range sr.tables {
		cp := tbl
		cp.Columns = append([]SheetTableColumn(nil), tbl.Columns...)
		cp.AutoFilter = xlsxCloneAutoFilter(tbl.AutoFilter)
		cp.SortState = xlsxCloneSortState(tbl.SortState)
		out[i] = cp
	}
	return out, nil
}

// Comments 返回当前流式工作表关联的全部传统批注与Office 365对话式批注切片（按需读取批注部件并缓存）
// 返回: []SheetComment 批注副本切片, error 关闭或读取错误
func (sr *SheetRowReader) Comments() ([]SheetComment, error) {
	if sr == nil || sr.closed {
		return nil, os.ErrClosed
	}
	if !sr.commentsLoaded {
		sr.commentsLoaded = true
		if sr.xp != nil && sr.partPath != "" {
			var threaded []SheetComment
			threadedCells := make(map[xlsxMergeKey]bool)
			if tcRels, err := sr.xp.pkg.relsByType(sr.partPath, xlsxRelThreadedComments); err == nil {
				for _, rel := range tcRels {
					target := sr.xp.pkg.resolveTarget(sr.partPath, rel.Target)
					raw, rerr := sr.xp.pkg.readXMLPartMCE(target)
					if xlsxIsMCEFatalErr(rerr) {
						sr.commentsLoaded = false
						return nil, rerr
					}
					if rerr == nil && len(raw) > 0 {
						for _, tc := range xlsxParseThreadedCommentsXML(raw, sr.xp.persons) {
							threaded = append(threaded, tc)
							threadedCells[xlsxMergeKey{row: tc.Row, col: tc.Col}] = true
						}
					}
				}
			}
			pal := sr.pal
			if pal == nil {
				if st := sr.xp.loadStyles(); st != nil {
					pal = &st.palette
				}
			}
			if cRels, err := sr.xp.pkg.relsByType(sr.partPath, relTypeComments); err == nil {
				for _, rel := range cRels {
					target := sr.xp.pkg.resolveTarget(sr.partPath, rel.Target)
					raw, rerr := sr.xp.pkg.readXMLPartMCE(target)
					if xlsxIsMCEFatalErr(rerr) {
						sr.commentsLoaded = false
						return nil, rerr
					}
					if rerr == nil && len(raw) > 0 {
						for _, cm := range xlsxParseCommentsXML(raw, sr.xp.theme, pal) {
							if threadedCells[xlsxMergeKey{row: cm.Row, col: cm.Col}] && xlsxIsThreadedCommentFallback(cm.Text) {
								continue
							}
							sr.comments = append(sr.comments, cm)
						}
					}
				}
			}
			sr.comments = append(sr.comments, threaded...)
		}
	}
	if len(sr.comments) == 0 {
		return nil, nil
	}
	out := make([]SheetComment, len(sr.comments))
	for i, cm := range sr.comments {
		out[i] = xlsxCloneSheetComment(cm)
	}
	return out, nil
}

// ensureHyperlinks 对超大数据表按需惰性扫描工作表尾部超链接并为当前已解码行补齐超链接字段，遇到打开或扫描错误时记录至sr.err
func (sr *SheetRowReader) ensureHyperlinks() {
	if sr == nil || sr.closed || !sr.hlPending || sr.xp == nil || sr.partPath == "" {
		return
	}
	sr.hlPending = false
	hrc, herr := sr.xp.pkg.openXMLPartMCE(sr.partPath)
	if herr != nil {
		if sr.err == nil {
			sr.err = herr
		}
		return
	}
	hlRels, rerr := sr.xp.pkg.relsByType(sr.partPath, relTypeHyperlink)
	if rerr != nil && xlsxIsMCEFatalErr(rerr) {
		_ = hrc.Close()
		if sr.err == nil {
			sr.err = rerr
		}
		return
	}
	var relMap map[string]opcRel
	if len(hlRels) > 0 {
		relMap = make(map[string]opcRel, len(hlRels))
		for _, rel := range hlRels {
			relMap[rel.ID] = rel
		}
	}
	hl, rhl, hlErr := xlsxStreamParseHyperlinksFromReaderWithPkg(hrc, relMap, sr.xp.pkg)
	_ = hrc.Close()
	if hlErr != nil {
		if sr.err == nil {
			sr.err = hlErr
		}
		return
	}
	sr.hyperlinks = hl
	sr.rangeHyperlinks = rhl
	if len(sr.curSparse) == 0 || (len(hl) == 0 && len(rhl) == 0) {
		return
	}
	for i := range sr.curSparse {
		it := &sr.curSparse[i]
		if it.cell.LinkURI != "" || it.cell.LinkLocation != "" {
			continue
		}
		if hl != nil {
			if h, ok := hl[xlsxMergeKey{row: sr.curRowIdx, col: it.col}]; ok {
				it.cell.LinkURI = h.uri
				it.cell.LinkLocation = h.location
				it.cell.LinkTooltip = h.tooltip
				continue
			}
		}
		for ri := len(rhl) - 1; ri >= 0; ri-- {
			rh := rhl[ri]
			if sr.curRowIdx >= rh.rng.StartRow && sr.curRowIdx <= rh.rng.EndRow && it.col >= rh.rng.StartCol && it.col <= rh.rng.EndCol {
				it.cell.LinkURI = rh.uri
				it.cell.LinkLocation = rh.location
				it.cell.LinkTooltip = rh.tooltip
				break
			}
		}
	}
}

// materializeCell 补齐当前行稀疏单元格延迟解码的Raw与Formula字符串字段
// 入参: it 稀疏单元格条目指针
// 返回: Cell 完整解码后的单元格值
func (sr *SheetRowReader) materializeCell(it *xlsxStreamSparseCell) Cell {
	c := it.cell
	if c.Raw == "" && len(it.rawBytes) > 0 {
		c.Raw = string(it.rawBytes)
		it.cell.Raw = c.Raw
		it.rawBytes = nil
	}
	if c.Formula == "" && len(it.formulaBytes) > 0 {
		fb := it.formulaBytes
		if bytes.IndexByte(fb, '&') >= 0 {
			c.Formula = decodeXString(decodeXMLText(fb))
		} else if bytes.Contains(fb, xlsxFastXEsc) {
			c.Formula = decodeXString(string(fb))
		} else {
			c.Formula = string(fb)
		}
		it.cell.Formula = c.Formula
		it.formulaBytes = nil
	}
	return c
}

// SparseCells 返回当前行非空单元格按0基列号索引的深拷贝稀疏映射（零宽列槽位膨胀）
// 返回: map[int]Cell 按0基列号索引的非空单元格深拷贝映射
func (sr *SheetRowReader) SparseCells() map[int]Cell {
	if sr == nil || sr.closed || len(sr.curSparse) == 0 {
		return nil
	}
	if sr.hlPending {
		sr.ensureHyperlinks()
	}
	out := make(map[int]Cell, len(sr.curSparse))
	for i := range sr.curSparse {
		it := &sr.curSparse[i]
		cell := sr.materializeCell(it)
		if cell.Type != CellEmpty || cell.Formula != "" || cell.Style != nil || cell.Raw != "" || cell.Text != "" || cell.Image != nil || cell.IsCheckbox || cell.LinkURI != "" || cell.LinkLocation != "" {
			out[it.col] = xlsxCloneCell(cell)
		}
	}
	return out
}

// RowIndex 返回当前流式读取行的0基行号
// 返回: int 当前行0基行号，未就绪或已关闭时为-1
func (sr *SheetRowReader) RowIndex() int {
	if sr == nil || sr.closed {
		return -1
	}
	return sr.curRowIdx
}

// RowHidden 返回当前流式读取行是否设置了hidden="1"隐藏属性
// 返回: bool 当前行是否隐藏
func (sr *SheetRowReader) RowHidden() bool {
	if sr == nil || sr.closed {
		return false
	}
	return sr.curRowHidden
}

// RowHeight 返回当前流式读取行的显式行高磅值（未显式设置或已关闭时返回0）
// 返回: float64 当前行显式行高（单位pt）
func (sr *SheetRowReader) RowHeight() float64 {
	if sr == nil || sr.closed {
		return 0
	}
	return sr.curRowHeight
}

// RowOutlineLevel 返回当前流式读取行的大纲分组层级（0表示未分组或已关闭）
// 返回: int 当前行大纲分组层级
func (sr *SheetRowReader) RowOutlineLevel() int {
	if sr == nil || sr.closed {
		return 0
	}
	return sr.curRowOutline
}

// RowStyle 返回当前流式读取行的默认行样式副本（未设置、原始模式或已关闭时返回nil）
// 返回: *CellStyle 当前行默认样式指针
func (sr *SheetRowReader) RowStyle() *CellStyle {
	if sr == nil || sr.closed || sr.curRowStyle == nil {
		return nil
	}
	return sr.curRowStyle.Clone()
}

// denseColCap 返回当前流式行读取器在Cells与Values中允许稠密展开的最大列索引（-1表示不限）
// 返回: int 最大稠密0基列号（-1表示不限）
func (sr *SheetRowReader) denseColCap() int {
	if sr.cfg.maxDenseCols < 0 {
		return -1
	}
	if sr.cfg.maxDenseCols > 0 {
		return sr.cfg.maxDenseCols - 1
	}
	if sr.xp != nil && sr.xp.pkg != nil && sr.xp.pkg.rawMaxPartBytes < 0 {
		return -1
	}
	return xlsxStreamMaxSafeCol
}

// Cells 返回当前行按0基列号对齐的单元格深拷贝切片（行内共享只读样式按指针去重克隆）
// 返回: []Cell 按0基列号对齐的单元格深拷贝切片
func (sr *SheetRowReader) Cells() []Cell {
	if sr == nil || sr.closed || len(sr.curSparse) == 0 {
		return nil
	}
	if sr.hlPending {
		sr.ensureHyperlinks()
	}
	capCol := sr.denseColCap()
	maxCol := -1
	for _, it := range sr.curSparse {
		if it.col >= 0 && (capCol < 0 || it.col <= capCol) && it.col > maxCol {
			maxCol = it.col
		}
	}
	if maxCol < 0 {
		return nil
	}
	if capCol >= 0 && maxCol > capCol {
		maxCol = capCol
	}
	out := make([]Cell, maxCol+1)
	var styleClones map[*CellStyle]*CellStyle
	for i := range sr.curSparse {
		it := &sr.curSparse[i]
		if it.col >= 0 && it.col < len(out) {
			c := sr.materializeCell(it)
			cp := c
			if c.Style != nil {
				if styleClones == nil {
					styleClones = make(map[*CellStyle]*CellStyle, 4)
				}
				if cs, ok := styleClones[c.Style]; ok {
					cp.Style = cs
				} else {
					cs = c.Style.Clone()
					styleClones[c.Style] = cs
					cp.Style = cs
				}
			}
			if len(c.RichText) > 0 {
				cp.RichText = xlsxCloneRichRuns(c.RichText)
			}
			if len(c.PhoneticRuns) > 0 {
				cp.PhoneticRuns = append([]CellPhoneticRun(nil), c.PhoneticRuns...)
			}
			if c.PhoneticProperties != nil {
				pp := *c.PhoneticProperties
				cp.PhoneticProperties = &pp
			}
			if c.Image != nil {
				im := *c.Image
				im.Data = bytes.Clone(c.Image.Data)
				cp.Image = &im
			}
			if c.NumColor != nil {
				nc := *c.NumColor
				cp.NumColor = &nc
			}
			if c.RichValue != nil {
				cp.RichValue = xlsxCloneCellRichValue(c.RichValue)
			}
			out[it.col] = cp
		}
	}
	return out
}

// Values 返回当前行已自动套用NumberFormat数字与日期格式化的显示文本切片
// 返回: []string 当前行格式化显示文本切片
func (sr *SheetRowReader) Values() []string {
	if sr == nil || sr.closed || len(sr.curSparse) == 0 {
		return nil
	}
	capCol := sr.denseColCap()
	maxCol := -1
	for _, it := range sr.curSparse {
		if it.col >= 0 && (capCol < 0 || it.col <= capCol) && it.col > maxCol {
			maxCol = it.col
		}
	}
	if maxCol < 0 {
		return nil
	}
	if capCol >= 0 && maxCol > capCol {
		maxCol = capCol
	}
	out := make([]string, maxCol+1)
	for _, it := range sr.curSparse {
		if it.col >= 0 && it.col < len(out) {
			out[it.col] = it.cell.Text
		}
	}
	return out
}

// Err 返回流式行读取过程中遇到的底层IO或解析错误
// 返回: error 底层读取或解析错误
func (sr *SheetRowReader) Err() error {
	if sr == nil {
		return nil
	}
	return sr.err
}

// ensureCommentsIndex 按需构建按行号与单元格坐标索引的批注查找表
func (sr *SheetRowReader) ensureCommentsIndex() {
	if sr == nil || sr.closed || sr.commentsIdxed {
		return
	}
	if !sr.commentsLoaded {
		_, _ = sr.Comments()
	}
	sr.commentsIdxed = true
	if len(sr.comments) == 0 {
		return
	}
	sr.commentsByRow = make(map[int][]SheetComment)
	sr.commentsByCell = make(map[xlsxMergeKey][]SheetComment)
	for _, cm := range sr.comments {
		sr.commentsByRow[cm.Row] = append(sr.commentsByRow[cm.Row], cm)
		k := xlsxMergeKey{row: cm.Row, col: cm.Col}
		sr.commentsByCell[k] = append(sr.commentsByCell[k], cm)
	}
}

// RowComments 返回当前流式读取行上的全部传统批注与对话式批注副本切片
// 返回: []SheetComment 当前行批注切片
func (sr *SheetRowReader) RowComments() []SheetComment {
	if sr == nil || sr.closed || sr.curRowIdx < 0 {
		return nil
	}
	sr.ensureCommentsIndex()
	list := sr.commentsByRow[sr.curRowIdx]
	if len(list) == 0 {
		return nil
	}
	out := make([]SheetComment, len(list))
	for i, cm := range list {
		out[i] = xlsxCloneSheetComment(cm)
	}
	return out
}

// CommentsAt 返回指定0基单元格坐标上的全部传统批注与对话式批注副本切片
// 入参: row 零基行号, col 零基列号
// 返回: []SheetComment 目标单元格批注切片
func (sr *SheetRowReader) CommentsAt(row, col int) []SheetComment {
	if sr == nil || sr.closed || row < 0 || col < 0 {
		return nil
	}
	sr.ensureCommentsIndex()
	list := sr.commentsByCell[xlsxMergeKey{row: row, col: col}]
	if len(list) == 0 {
		return nil
	}
	out := make([]SheetComment, len(list))
	for i, cm := range list {
		out[i] = xlsxCloneSheetComment(cm)
	}
	return out
}

// Close 关闭底层工作表部件流并自动清理共享字符串临时磁盘文件、当前行元数据与全部缓存资源
// 返回: error 关闭部件流或清理临时文件错误
func (sr *SheetRowReader) Close() error {
	if sr == nil || sr.closed {
		return nil
	}
	owner := sr.owner
	sst := sr.sst
	rawBuf := sr.rawBuf
	rc := sr.rc
	savedErr := sr.err
	*sr = SheetRowReader{
		sheetDataDone: true,
		curRowIdx:     -1,
		err:           savedErr,
		closed:        true,
	}
	var firstErr error
	if sst != nil {
		if err := sst.close(); err != nil {
			firstErr = err
		}
	}
	if rawBuf != nil {
		xlsxPutStreamSheetBuf(rawBuf)
	}
	if rc != nil {
		if err := rc.Close(); err != nil && firstErr == nil {
			firstErr = err
		}
	}
	if owner != nil {
		owner.releaseRead()
	}
	return firstErr
}
