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
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"

	"github.com/xiaoqidun/gfxgo"
)

// XLSX流式读写引擎缓冲尺寸、初始容量与磁盘SST有界LRU上限常量
const (
	xlsxStreamBufSize          = 64 * 1024
	xlsxStreamRowInitCap       = 4096
	xlsxStreamSSTCacheMaxItems = 4096
	xlsxStreamSSTCacheMaxBytes = 4 * 1024 * 1024
)

// 流式读写sharedStrings内存上限阈值与写侧去重索引上限（超出后自动切换至临时磁盘文件并在Close时清理）
var (
	xlsxStreamSSMemLimitBytes      int64 = 64 * 1024 * 1024
	xlsxStreamSSMemLimitItems            = 250000
	xlsxStreamWriteSSMemLimitBytes int64 = 16 * 1024 * 1024
	xlsxStreamWriteSSMemLimitItems       = 100000
	xlsxStreamWriteSSDedupLimit          = 200000
	xlsxStreamSheetBufPool               = sync.Pool{}
)

// SheetStreamOption 配置流式写出工作表的页面设置、冻结/拆分窗格、视图、标签色、隐藏状态、筛选、保护、维度与字符串存储模式
type SheetStreamOption func(*xlsxStreamSheetConfig)

// SheetRowsOption 配置流式读取工作表时的跳过行数、行区间过滤、列投影与原始高速读取模式
type SheetRowsOption func(*xlsxSheetRowsConfig)

// xlsxSheetRowsConfig 保存单个SheetRows流式读取器的过滤与模式选项
type xlsxSheetRowsConfig struct {
	skipRows int
	hasRange bool
	startRow int
	endRow   int
	colSet   map[int]bool
	rawMode  bool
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
	useSharedStrings bool
	dimension        string
}

// SheetStreamCell 描述流式写入单行中的单个单元格数据、公式（含数组/动态数组/共享）、预注册样式、富文本、注音、内嵌图片、复选框与内外超链接
type SheetStreamCell struct {
	Value            any
	Formula          string
	FormulaType      string
	FormulaRef       string
	FormulaSharedIdx int
	DynamicArray     bool
	StyleID          int
	RichText         []CellRichRun
	Phonetic         string
	Image            *CellImage
	IsCheckbox       bool
	LinkURI          string
	LinkLocation     string
	LinkTooltip      string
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

// xlsxStreamWriteSST 实现带自动磁盘溢盘与有界去重哈希表的常数内存写侧共享字符串构建器
type xlsxStreamWriteSST struct {
	items      []xlsxSSItem
	index      map[string]int
	hashIndex  map[[2]uint64]int
	total      int
	uniqueCnt  int
	memBytes   int64
	diskMode   bool
	spillFail  bool
	diskFile   *os.File
	diskPath   string
	diskBuf    *bufio.Writer
	encBuf     []byte
	baseOffset int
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

// xlsxStreamSST 实现带自动磁盘临时文件回落与有界LRU缓存的常数内存共享字符串随机索引表
type xlsxStreamSST struct {
	items      []xlsxSharedStringItem
	memBytes   int64
	diskMode   bool
	spillFail  bool
	diskFile   *os.File
	diskPath   string
	diskBuf    *bufio.Writer
	diskOff    int64
	offsets    []int64
	lengths    []uint32
	readBuf    []byte
	cache      map[int]*xlsxSSTCacheNode
	cacheHead  *xlsxSSTCacheNode
	cacheTail  *xlsxSSTCacheNode
	cacheBytes int64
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
	allPersons             []WorkbookCommentPerson
	personIDByAuthor       map[string]string
	personSeenID           map[string]bool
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
	nextSlicerID           int
	nextTimelineID         int
	nextCtrlPropID         int
	pivotCacheRefs         []xlsxPivotCacheWriteRef
	slicerCacheTargets     []string
	timelineCacheTargets   []string
	tplMode                bool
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
	tplOrigDxfCount        int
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
	tplNextSheetFileID     int
	tplNextChartSheetID    int
	tplNextSheetID         int
	tplNextWBRID           int
	tplOrigSheetIDs        []int
	tplReplacedParts       map[string]bool
	tplDeletedParts        map[string]bool
	tplDeletedSheetIDs     map[int]bool
	tplDeletedWBRIDs       map[string]bool
	tplRenamedSheets       map[int]string
	tplSheetStates         map[int]string
	tplReusedMedia         map[string]bool
	tplAddedSheets         []xlsxStreamSheetRecord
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
	nextRID             int
	err                 error
}

// SheetRows 提供O(1)常数内存的单工作表逐行真流式XLSX读取器（支持行跳过、行区间、列投影与原始高速模式）
type SheetRows struct {
	xp             *xlsxProvider
	partPath       string
	cfg            xlsxSheetRowsConfig
	rc             io.ReadCloser
	sc             *xmlStreamScanner
	rawBuf         *[]byte
	styles         *xlsxStyles
	pal            *[64][3]uint8
	sst            *xlsxStreamSST
	ssLoaded       bool
	metaInfo       *xlsxMetadataInfo
	metaLoaded     bool
	richImages     map[int]CellImage
	richLoaded     bool
	wpsImages      map[string]CellImage
	wpsLoaded      bool
	hasMeta        bool
	hasCheckboxes  bool
	hasWPSImages   bool
	hyperlinks     map[xlsxMergeKey]xlsxStreamHyperlink
	colStyles      []xlsxStreamColStyleRange
	colsMeta       []SheetColumnMeta
	colsLoaded     bool
	tables         []SheetTable
	tablesLoaded   bool
	comments       []SheetComment
	commentsLoaded bool
	sharedMasters  map[int]xlsxSharedFormulaMaster
	merges         []CellRange
	mergesLoaded   bool
	inSheetData    bool
	sheetDataDone  bool
	skippedRows    int
	curRowIdx      int
	curRowHidden   bool
	curRowHeight   float64
	curRowOutline  int
	curRowStyle    *CellStyle
	curCells       []Cell
	err            error
	closed         bool
}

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
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	return func(c *xlsxStreamSheetConfig) {
		clone := cp
		clone.Password = bytes.Clone(cp.Password)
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

// WithSheetRowsSkip 配置流式行读取器在返回首行前跳过前n条存在的行记录
// 入参: n 跳过行数
// 返回: SheetRowsOption 流式行读取选项
func WithSheetRowsSkip(n int) SheetRowsOption {
	return func(c *xlsxSheetRowsConfig) {
		if n > 0 {
			c.skipRows = n
		}
	}
}

// WithSheetRowsRange 配置流式行读取器仅读取0基闭区间[startRow,endRow]内的行（endRow<0表示无上限，越过endRow即提前停止）
// 入参: startRow 起始0基行号, endRow 结束0基行号（<0不限）
// 返回: SheetRowsOption 流式行读取选项
func WithSheetRowsRange(startRow, endRow int) SheetRowsOption {
	return func(c *xlsxSheetRowsConfig) {
		c.hasRange = true
		c.startRow = max(0, startRow)
		c.endRow = endRow
	}
}

// WithSheetRowsCols 配置流式行读取器仅解析并保留指定的0基列集合，跳过无关列
// 入参: cols 需要读取的0基列号列表
// 返回: SheetRowsOption 流式行读取选项
func WithSheetRowsCols(cols ...int) SheetRowsOption {
	return func(c *xlsxSheetRowsConfig) {
		if len(cols) == 0 {
			return
		}
		if c.colSet == nil {
			c.colSet = make(map[int]bool, len(cols))
		}
		for _, col := range cols {
			if col >= 0 && col <= xlsxMaxColIdx {
				c.colSet[col] = true
			}
		}
	}
}

// WithSheetRowsRawMode 配置流式行读取器启用原始高速模式（跳过数字格式渲染与样式对象克隆，极限降低内存与CPU开销）
// 入参: raw 是否启用原始模式
// 返回: SheetRowsOption 流式行读取选项
func WithSheetRowsRawMode(raw bool) SheetRowsOption {
	return func(c *xlsxSheetRowsConfig) {
		c.rawMode = raw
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
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return nil, err
	}
	opc := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		opc.setCompressionLevel(cfg.compressionLevel)
	}
	props := DocProperties{Application: "ooxgo"}
	if cfg.hasProps {
		props = cfg.props
		if props.Application == "" {
			props.Application = "ooxgo"
		}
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
		nextSlicerID:          1,
		nextTimelineID:        1,
		nextCtrlPropID:        1,
	}, nil
}

// NewWorkbookStreamWriterFromReader 以已有打开的XLSX模板Reader为底本创建流式写出器，原样流式保留封面、公式表、图表、宏、样式与主题，仅对通过ReplaceSheet/NewSheet指定的目标工作表执行常数内存流式写出
// 入参: w 目标输出流, src 已打开的模板XLSX读取器（须在Close前保持打开）, opts 写出配置选项
// 返回: *WorkbookStreamWriter 模板流式写出器, error 参数、格式或初始化错误
func NewWorkbookStreamWriterFromReader(w io.Writer, src *Reader, opts ...WriteOption) (*WorkbookStreamWriter, error) {
	if w == nil || src == nil {
		return nil, fmt.Errorf("%w: writer or reader", ErrNilArgument)
	}
	if src.isClosed() {
		return nil, os.ErrClosed
	}
	xp, ok := src.provider.(*xlsxProvider)
	if !ok || xp == nil || xp.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	sw, err := NewWorkbookStreamWriter(w, opts...)
	if err != nil {
		return nil, err
	}
	wbPath := xp.wbPath
	if wbPath == "" {
		wbPath = xlsxFindWorkbookPath(xp.pkg)
	}
	wbXML, err := xp.pkg.readPart(wbPath)
	if err != nil {
		sw.Abort()
		return nil, err
	}
	wbCT := xp.pkg.contentType(wbPath)
	if wbCT != ctExcelMacro && wbCT != ctExcelTemplate && wbCT != ctExcelMacroTemplate {
		wbCT = ctExcelMain
	}
	sw.tplMode = true
	sw.tplPkg = xp.pkg
	sw.tplWBPath = wbPath
	sw.tplWBContentType = wbCT
	sw.tplOrigWBXML = wbXML
	sw.date1904 = xp.date1904
	sw.tplReplacedParts = make(map[string]bool)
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
		if origStyles, serr := xp.pkg.readPart(stylesPath); serr == nil && len(origStyles) > 0 {
			sw.tplOrigStylesXML = origStyles
			sw.tplStyles = xp.loadStyles()
			sw.tplOrigXfCount, sw.tplOrigFontCount, sw.tplOrigFillCount, sw.tplOrigBorderCount, sw.tplOrigDxfCount, sw.tplOrigNumFmtCount, sw.tplOrigMaxNumFmtID = xlsxStreamCountStylesSections(origStyles)
			if sw.tplOrigMaxNumFmtID >= sw.sb.nextNumFmtID {
				sw.sb.nextNumFmtID = sw.tplOrigMaxNumFmtID + 1
			}
		}
	}
	if sstPath := xlsxStreamFindTemplatePart(xp.pkg, wbPath, xlsxRelSharedStrings, "xl/sharedStrings.xml"); sstPath != "" {
		if sstRaw, sstErr := xp.pkg.readPart(sstPath); sstErr == nil && len(sstRaw) > 0 {
			sw.tplOrigSSTPath = sstPath
			sw.tplSSTPlainIndex = make(map[string]int)
			sStr := string(sstRaw)
			if os, oe, cs, ce, fullName, selfClose, found := xlsxStreamFindXMLElement(sStr, "sst"); found {
				if selfClose {
					openTag := sStr[os:oe]
					if strings.HasSuffix(openTag, "/>") {
						openTag = openTag[:len(openTag)-2] + ">"
					}
					sw.tplOrigSSTOpenTag = openTag
					sw.tplOrigSSTCloseTag = "</" + fullName + ">"
				} else if cs >= oe {
					sw.tplOrigSSTOpenTag = sStr[os:oe]
					sw.tplOrigSSTCloseTag = sStr[cs:ce]
					if eos, _, _, _, _, _, hasExt := xlsxStreamFindDirectChildXMLElement(sStr, "extLst"); hasExt && eos >= oe && eos <= cs {
						sw.tplOrigSSTBody = append([]byte(nil), sstRaw[oe:eos]...)
						sw.tplOrigSSTTail = append([]byte(nil), sstRaw[eos:cs]...)
					} else {
						sw.tplOrigSSTBody = append([]byte(nil), sstRaw[oe:cs]...)
					}
				}
			}
			ssc := newXMLStreamScanner(bytes.NewReader(sstRaw))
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
				if p.ID != "" && !sw.personSeenID[p.ID] {
					sw.personSeenID[p.ID] = true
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
			for id, ci := range xlsxParseWPSCellImages(xp.pkg, wbPath) {
				if id != "" && len(ci.Data) > 0 {
					sw.wpsHashByID[id] = sha256.Sum256(ci.Data)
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
	origSheetIDByName := make(map[string]int, len(xp.sheets))
	origSheetRIDByName := make(map[string]string, len(xp.sheets))
	wsc := newXMLScanner(wbXML)
	for wsc.next() {
		if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("sheet") {
			sName := decodeXString(wsc.attrValue("name"))
			if sid, ok := parseIntBytes(attrOrEmpty(wsc, "sheetId")); ok && sid > 0 {
				if int(sid) >= sw.tplNextSheetID {
					sw.tplNextSheetID = int(sid) + 1
				}
				if sName != "" {
					origSheetIDByName[strings.ToLower(sName)] = int(sid)
				}
			}
			if rid := wsc.attrValue("id"); rid != "" && sName != "" {
				origSheetRIDByName[strings.ToLower(sName)] = rid
			}
		} else if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("workbookView") {
			if at, ok := parseIntBytes(attrOrEmpty(wsc, "activeTab")); ok && at >= 0 {
				sw.activeSheet = int(at)
			}
		} else if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("pivotCache") {
			if cid, ok := parseIntBytes(attrOrEmpty(wsc, "cacheId")); ok && int(cid) >= sw.nextPivotCacheID {
				sw.nextPivotCacheID = int(cid) + 1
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
		if n := extractNum(p, "xl/tables/table", ".xml"); n >= sw.nextTableID {
			sw.nextTableID = n + 1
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
	}
	for i, sm := range xp.sheets {
		sid := origSheetIDByName[strings.ToLower(sm.name)]
		if sid <= 0 {
			sid = i + 1
		}
		if sid >= sw.tplNextSheetID {
			sw.tplNextSheetID = sid + 1
		}
		sw.tplOrigSheetIDs = append(sw.tplOrigSheetIDs, sid)
		sw.sheets = append(sw.sheets, xlsxStreamSheetRecord{
			name:         sm.name,
			partPath:     sm.partPath,
			origRID:      origSheetRIDByName[strings.ToLower(sm.name)],
			origSheetID:  sid,
			isChartSheet: sm.isChartSheet,
			hidden:       sm.hidden,
			veryHidden:   sm.veryHidden,
			pageSetup:    DefaultSheetPageSetup(),
		})
	}
	return sw, nil
}

// xlsxNewStreamWriteSST 创建支持自动磁盘溢盘与有界去重的写侧共享字符串构建器
// 返回: *xlsxStreamWriteSST 写侧共享字符串构建器
func xlsxNewStreamWriteSST() *xlsxStreamWriteSST {
	return &xlsxStreamWriteSST{
		index: make(map[string]int),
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

// xlsxStreamCountStylesSections 快速统计模板styles.xml中cellXfs/fonts/fills/borders/dxfs/numFmts各节已有条目数及最大numFmtId
// 入参: stylesXML 模板styles.xml原始字节切片
// 返回: int cellXfs数, int fonts数, int fills数, int borders数, int dxfs数, int numFmts数, int 最大numFmtId
func xlsxStreamCountStylesSections(stylesXML []byte) (int, int, int, int, int, int, int) {
	var xfCnt, fontCnt, fillCnt, borderCnt, dxfCnt, numFmtCnt, maxNumFmtID int
	sc := newXMLStreamScanner(bytes.NewReader(stylesXML))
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
	return xfCnt, fontCnt, fillCnt, borderCnt, dxfCnt, numFmtCnt, maxNumFmtID
}

// xlsxStreamFindXMLElement 在XML字符串中按本地标签名查找首个顶层/指定元素的起止字节位置（兼容命名空间前缀与自闭合标签）
// 入参: xmlStr 原始XML文本, localName 目标本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始(自闭合时等于openEnd), int 闭标签结束, string 完整标签名(含前缀), bool 是否自闭合, bool 是否命中
func xlsxStreamFindXMLElement(xmlStr, localName string) (int, int, int, int, string, bool, bool) {
	n := len(xmlStr)
	i := 0
	for i < n {
		lt := strings.IndexByte(xmlStr[i:], '<')
		if lt < 0 {
			break
		}
		pos := i + lt
		if pos+1 >= n {
			break
		}
		if strings.HasPrefix(xmlStr[pos:], "<!--") {
			if end := strings.Index(xmlStr[pos+4:], "-->"); end >= 0 {
				i = pos + 4 + end + 3
				continue
			}
			break
		}
		if xmlStr[pos+1] == '?' || xmlStr[pos+1] == '!' {
			if gt := strings.IndexByte(xmlStr[pos:], '>'); gt >= 0 {
				i = pos + gt + 1
				continue
			}
			break
		}
		if xmlStr[pos+1] == '/' {
			if gt := strings.IndexByte(xmlStr[pos:], '>'); gt >= 0 {
				i = pos + gt + 1
				continue
			}
			break
		}
		nameStart := pos + 1
		j := nameStart
		for j < n && xmlStr[j] != ' ' && xmlStr[j] != '\t' && xmlStr[j] != '\r' && xmlStr[j] != '\n' && xmlStr[j] != '>' && xmlStr[j] != '/' {
			j++
		}
		fullName := xmlStr[nameStart:j]
		loc := fullName
		if colon := strings.IndexByte(fullName, ':'); colon >= 0 {
			loc = fullName[colon+1:]
		}
		k := j
		var quote byte
		for k < n {
			c := xmlStr[k]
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
		selfClose := k > pos && xmlStr[k-1] == '/'
		if loc != localName {
			i = openEnd
			continue
		}
		if selfClose {
			return pos, openEnd, openEnd, openEnd, fullName, true, true
		}
		depth := 1
		scan := openEnd
		for scan < n && depth > 0 {
			nlt := strings.IndexByte(xmlStr[scan:], '<')
			if nlt < 0 {
				break
			}
			p := scan + nlt
			if p+1 >= n {
				break
			}
			if strings.HasPrefix(xmlStr[p:], "<!--") {
				if end := strings.Index(xmlStr[p+4:], "-->"); end >= 0 {
					scan = p + 4 + end + 3
					continue
				}
				break
			}
			if xmlStr[p+1] == '?' || xmlStr[p+1] == '!' {
				if gt := strings.IndexByte(xmlStr[p:], '>'); gt >= 0 {
					scan = p + gt + 1
					continue
				}
				break
			}
			isEnd := xmlStr[p+1] == '/'
			ns := p + 1
			if isEnd {
				ns++
			}
			ne := ns
			for ne < n && xmlStr[ne] != ' ' && xmlStr[ne] != '\t' && xmlStr[ne] != '\r' && xmlStr[ne] != '\n' && xmlStr[ne] != '>' && xmlStr[ne] != '/' {
				ne++
			}
			fn := xmlStr[ns:ne]
			floc := fn
			if colon := strings.IndexByte(fn, ':'); colon >= 0 {
				floc = fn[colon+1:]
			}
			q := byte(0)
			gt := ne
			for gt < n {
				c := xmlStr[gt]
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
			scFlag := !isEnd && gt > p && xmlStr[gt-1] == '/'
			if floc == localName {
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
	return -1, -1, -1, -1, "", false, false
}

// xlsxStreamFindDirectChildXMLElement 在XML字符串中仅查找根元素直接子级(深度1)的首个指定本地标签起止位置（兼容前缀与自闭合）
// 入参: xmlStr 原始XML文本, localName 目标直接子元素本地标签名
// 返回: int 开标签起始, int 开标签结束(含'>'), int 闭标签起始, int 闭标签结束, string 完整标签名, bool 是否自闭合, bool 是否命中
func xlsxStreamFindDirectChildXMLElement(xmlStr, localName string) (int, int, int, int, string, bool, bool) {
	n := len(xmlStr)
	i := 0
	depth := 0
	for i < n {
		lt := strings.IndexByte(xmlStr[i:], '<')
		if lt < 0 {
			break
		}
		pos := i + lt
		if pos+1 >= n {
			break
		}
		if strings.HasPrefix(xmlStr[pos:], "<!--") {
			if end := strings.Index(xmlStr[pos+4:], "-->"); end >= 0 {
				i = pos + 4 + end + 3
				continue
			}
			break
		}
		if xmlStr[pos+1] == '?' || xmlStr[pos+1] == '!' {
			if gt := strings.IndexByte(xmlStr[pos:], '>'); gt >= 0 {
				i = pos + gt + 1
				continue
			}
			break
		}
		isEnd := xmlStr[pos+1] == '/'
		nameStart := pos + 1
		if isEnd {
			nameStart++
		}
		j := nameStart
		for j < n && xmlStr[j] != ' ' && xmlStr[j] != '\t' && xmlStr[j] != '\r' && xmlStr[j] != '\n' && xmlStr[j] != '>' && xmlStr[j] != '/' {
			j++
		}
		fullName := xmlStr[nameStart:j]
		loc := fullName
		if colon := strings.IndexByte(fullName, ':'); colon >= 0 {
			loc = fullName[colon+1:]
		}
		k := j
		var quote byte
		for k < n {
			c := xmlStr[k]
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
		selfClose := k > pos && xmlStr[k-1] == '/'
		if depth == 1 && loc == localName {
			if selfClose {
				return pos, openEnd, openEnd, openEnd, fullName, true, true
			}
			subDepth := 1
			scan := openEnd
			for scan < n && subDepth > 0 {
				nlt := strings.IndexByte(xmlStr[scan:], '<')
				if nlt < 0 {
					break
				}
				p := scan + nlt
				if p+1 >= n {
					break
				}
				if strings.HasPrefix(xmlStr[p:], "<!--") {
					if end := strings.Index(xmlStr[p+4:], "-->"); end >= 0 {
						scan = p + 4 + end + 3
						continue
					}
					break
				}
				if xmlStr[p+1] == '?' || xmlStr[p+1] == '!' {
					if gt := strings.IndexByte(xmlStr[p:], '>'); gt >= 0 {
						scan = p + gt + 1
						continue
					}
					break
				}
				subEnd := xmlStr[p+1] == '/'
				ns := p + 1
				if subEnd {
					ns++
				}
				ne := ns
				for ne < n && xmlStr[ne] != ' ' && xmlStr[ne] != '\t' && xmlStr[ne] != '\r' && xmlStr[ne] != '\n' && xmlStr[ne] != '>' && xmlStr[ne] != '/' {
					ne++
				}
				q := byte(0)
				gt := ne
				for gt < n {
					c := xmlStr[gt]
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
				scFlag := !subEnd && gt > p && xmlStr[gt-1] == '/'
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
	return -1, -1, -1, -1, "", false, false
}

// xlsxStreamSetTagAttr 更新或补齐XML开标签字符串中的指定属性值（同时兼容双引号与单引号不产生重复属性）
// 入参: openTag 完整开标签(如<fonts count="1">或<dxfs count='0'/>), attr 属性名, val 属性值
// 返回: string 更新后的开标签字符串
func xlsxStreamSetTagAttr(openTag, attr, val string) string {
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
			return body[:vStart] + val + body[vEnd:] + tail
		}
		i = vEnd + 1
	}
	return body + ` ` + attr + `="` + val + `"` + tail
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
		openTag := xmlStr[os:oe]
		if selfClose {
			openTag = openTag[:len(openTag)-2] + ">"
			if newCount >= 0 {
				openTag = xlsxStreamSetTagAttr(openTag, "count", strconv.Itoa(newCount))
			}
			return xmlStr[:os] + openTag + string(itemsXML) + "</" + fullName + ">" + xmlStr[ce:]
		}
		if newCount >= 0 {
			openTag = xlsxStreamSetTagAttr(openTag, "count", strconv.Itoa(newCount))
		}
		return xmlStr[:os] + openTag + xmlStr[oe:cs] + string(itemsXML) + xmlStr[cs:]
	}
	prefix := xlsxStreamRootPrefix(xmlStr)
	tagName := prefix + localTag
	var built string
	if newCount >= 0 {
		built = "<" + tagName + ` count="` + strconv.Itoa(newCount) + `">` + string(itemsXML) + "</" + tagName + ">"
	} else {
		built = "<" + tagName + ">" + string(itemsXML) + "</" + tagName + ">"
	}
	return xlsxStreamInsertBeforeTags(xmlStr, built, insertBefore, rootLocal)
}

// xlsxStreamFindGray125FillIndex 在模板styles.xml的<fills>节中查找纯gray125图案填充的零基索引（未找到返回-1）
// 入参: origXML 模板styles.xml字节切片
// 返回: int gray125填充零基索引，未找到为-1
func xlsxStreamFindGray125FillIndex(origXML []byte) int {
	sc := newXMLStreamScanner(bytes.NewReader(origXML))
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
					return fillIdx
				}
				inFill = false
			} else if loc == "fills" && inFills && depth == 1 {
				return -1
			}
		}
	}
	return -1
}

// xlsxStreamMergeTemplateStylesXML 将流式表新增样式、数字格式、渐变填充、斜线边框、对齐保护、复选框标记与dxf差分格式增量并入模板原styles.xml
// 入参: origXML 模板原styles.xml, sb 流式样式构建器, origXf 原cellXfs数, origFont 原fonts数, origFill 原fills数, origBorder 原borders数, origDxf 原dxfs数, origNumFmt 原numFmts数, origMaxNumFmtID 模板最大numFmtId
// 返回: []byte 合并后的styles.xml字节切片
func xlsxStreamMergeTemplateStylesXML(origXML []byte, sb *xlsxStyleBuilder, origXf, origFont, origFill, origBorder, origDxf, origNumFmt, origMaxNumFmtID int) []byte {
	if sb == nil {
		return origXML
	}
	if len(origXML) == 0 || origXf == 0 {
		return sb.buildXML()
	}
	if len(sb.xfs) <= 1 && len(sb.customFmts) == 0 && len(sb.dxfs) == 0 {
		return origXML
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
		gray125Mapped = xlsxStreamFindGray125FillIndex(origXML)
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
			xBuf = xlsxAppendStyleXfXML(xBuf, xf, numID, fID, flID, bID)
		}
		out = xlsxStreamMergeXMLSection(out, "cellXfs", xBuf, origXf+len(sb.xfs)-1, []string{"cellStyles", "dxfs", "tableStyles", "colors", "extLst"}, "styleSheet")
	}
	if len(sb.dxfs) > 0 {
		var dBuf []byte
		for _, d := range sb.dxfs {
			dBuf = xlsxAppendDxfBodyXML(dBuf, "dxf", d)
		}
		out = xlsxStreamMergeXMLSection(out, "dxfs", dBuf, origDxf+len(sb.dxfs), []string{"tableStyles", "colors", "extLst"}, "styleSheet")
	}
	return []byte(out)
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
			patchedOpen = xlsxStreamSetTagAttr(patchedOpen, "name", string(xlsxAppendXStringXML(nil, newName)))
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

// xlsxStreamPatchDefinedNamesXML 在模板workbook.xml的<definedNames>中更新删除表后的localSheetId并剔除待覆盖的打印定义名称
// 入参: wbXML 原workbook.xml文本, origIdxMap 原0基表索引到新0基表索引映射(删除表不在映射中), hasDeletes 是否发生过删表, replacePrintArea 需要覆盖Print_Area的最终0基表索引集合, replacePrintTitles 需要覆盖Print_Titles的最终0基表索引集合
// 返回: string 更新后的workbook.xml文本
func xlsxStreamPatchDefinedNamesXML(wbXML string, origIdxMap map[int]int, hasDeletes bool, replacePrintArea, replacePrintTitles map[int]bool) string {
	if !hasDeletes && len(replacePrintArea) == 0 && len(replacePrintTitles) == 0 {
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
		dos, doe, _, dce, _, _, found := xlsxStreamFindXMLElement(inner[pos:], "definedName")
		if !found {
			sb.WriteString(inner[pos:])
			break
		}
		sb.WriteString(inner[pos : pos+dos])
		absOS, absOE, absCE := pos+dos, pos+doe, pos+dce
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
			sb.WriteString(inner[absOE:absCE])
			keptCount++
		}
		pos = absCE
	}
	if keptCount == 0 {
		return wbXML[:os] + wbXML[ce:]
	}
	return wbXML[:oe] + sb.String() + wbXML[cs:]
}

// xlsxStreamPatchTemplateWorkbookXML 将新增、删除与重命名工作表、保护配置、定义名称、打印区域与重复行列、视图、计算属性、透视缓存与切片器时间线缓存增量合并到模板原workbook.xml
// 入参: origWBXML 模板原workbook.xml, added 新增流式工作表记录切片, w 流式工作簿写出器, addedPCs 新增透视缓存引用切片, addedSlicerRIDs 新增切片器缓存rId切片, addedTimelineRIDs 新增时间线缓存rId切片
// 返回: []byte 更新后的workbook.xml字节切片
func xlsxStreamPatchTemplateWorkbookXML(origWBXML []byte, added []xlsxStreamSheetRecord, w *WorkbookStreamWriter, addedPCs []xlsxPivotCacheWriteRef, addedSlicerRIDs, addedTimelineRIDs []string) []byte {
	out := string(origWBXML)
	if w != nil {
		out = xlsxStreamPatchSheetsInXML(out, w.tplDeletedSheetIDs, w.tplRenamedSheets, w.tplSheetStates)
	}
	replaceOrInsert := func(localTag, newXML string, insertBefore []string) {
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
		return []byte(out)
	}
	if w.fileSharing != nil {
		ph := xlsxResolveProtectionHash(w.fileSharing.Password, w.fileSharing.Hash)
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
			openTag := xlsxStreamSetTagAttr(out[os:oe], "codeName", string(appendXMLEscaped(nil, w.codeName)))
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
		ph := xlsxResolveProtectionHash(w.protection.Password, w.protection.Hash)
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
		if bos, boe, bcs, _, _, bsc, hasBV := xlsxStreamFindDirectChildXMLElement(out, "bookViews"); hasBV && !bsc {
			bvInner := out[boe:bcs]
			if vos, voe, _, _, _, _, hasWV := xlsxStreamFindXMLElement(bvInner, "workbookView"); hasWV {
				openTag := xlsxStreamSetTagAttr(bvInner[vos:voe], "activeTab", strconv.Itoa(activeSheet))
				out = out[:boe+vos] + openTag + out[boe+voe:]
			} else {
				out = out[:bos] + `<bookViews><workbookView activeTab="` + strconv.Itoa(activeSheet) + `"/></bookViews>` + out[bcs+len("</bookViews>"):]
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
				Name:         "_xlnm.Print_Area",
				Formula:      strings.Join(parts, ","),
				LocalSheetID: si,
				HasLocalID:   true,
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
				Name:         "_xlnm.Print_Titles",
				Formula:      strings.Join(titleParts, ","),
				LocalSheetID: si,
				HasLocalID:   true,
			})
			replacePrintTitles[si] = true
		}
	}
	out = xlsxStreamPatchDefinedNamesXML(out, origIdxMap, len(w.tplDeletedSheetIDs) > 0, replacePrintArea, replacePrintTitles)
	if len(w.definedNames) > 0 || len(printNames) > 0 {
		var dnBuf []byte
		appendDN := func(dn DefinedName) {
			if dn.Name == "" || dn.Formula == "" {
				return
			}
			dnBuf = append(dnBuf, `<definedName name="`...)
			dnBuf = xlsxAppendXStringXML(dnBuf, dn.Name)
			dnBuf = append(dnBuf, '"')
			if dn.HasLocalID && dn.LocalSheetID >= 0 && dn.LocalSheetID < len(w.sheets) {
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
		if cp.IterateDelta > 0 {
			buf = append(buf, ` iterateDelta="`...)
			buf = append(buf, strconv.FormatFloat(cp.IterateDelta, 'g', 10, 64)...)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
		replaceOrInsert("calcPr", string(buf), []string{"pivotCaches", "extLst"})
	}
	return []byte(out)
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

// xlsxStreamMergeTemplateMetadataXML 将新增动态数组或内嵌图片元数据增量并入模板原metadata.xml以保护原表vm/cm索引
// 入参: origXML 模板原metadata.xml, needDA 新增流式表是否使用动态数组, origDACM 模板原动态数组cm索引(0表示原无), origCMCount 模板原cellMetadata数量, origVMCount 模板原valueMetadata数量, origRichValCount 模板原richValue数量, addedRichCount 新增内嵌图片数量
// 返回: []byte 合并后的metadata.xml字节切片
func xlsxStreamMergeTemplateMetadataXML(origXML []byte, needDA bool, origDACM, origCMCount, origVMCount, origRichValCount, addedRichCount int) []byte {
	if len(origXML) == 0 {
		return xlsxBuildMetadataXML(needDA, addedRichCount)
	}
	out := string(origXML)
	sc := newXMLScanner(origXML)
	var mTypes []string
	inTypes := false
	origXLRVFutureCount := 0
	inFutureRV := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "metadataTypes" && sc.kind == xmlStart {
				inTypes = true
			} else if loc == "metadataType" && inTypes {
				mTypes = append(mTypes, strings.ToUpper(strings.TrimSpace(sc.attrValue("name"))))
			} else if loc == "futureMetadata" && sc.kind == xmlStart {
				if strings.EqualFold(strings.TrimSpace(sc.attrValue("name")), "XLRICHVALUE") {
					inFutureRV = true
				}
			} else if loc == "bk" && inFutureRV {
				origXLRVFutureCount++
			}
		case xmlEnd:
			if sc.isLocal("metadataTypes") {
				inTypes = false
			} else if sc.isLocal("futureMetadata") {
				inFutureRV = false
			}
		}
	}
	daTypeIdx, rvTypeIdx := 0, 0
	for i, name := range mTypes {
		if name == "XLDAPR" {
			daTypeIdx = i + 1
		} else if name == "XLRICHVALUE" {
			rvTypeIdx = i + 1
		}
	}
	var addTypes []byte
	typeCount := len(mTypes)
	if needDA && daTypeIdx == 0 {
		typeCount++
		daTypeIdx = typeCount
		addTypes = append(addTypes, `<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`...)
	}
	if addedRichCount > 0 && rvTypeIdx == 0 {
		typeCount++
		rvTypeIdx = typeCount
		addTypes = append(addTypes, `<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`...)
	}
	if len(addTypes) > 0 {
		out = xlsxStreamMergeXMLSection(out, "metadataTypes", addTypes, typeCount, []string{"futureMetadata", "cellMetadata", "valueMetadata"}, "metadata")
	}
	if needDA && origDACM == 0 {
		if os, oe, _, _, _, _, ok := xlsxStreamFindXMLElement(out, "metadata"); ok {
			if !strings.Contains(out[os:oe], "xmlns:xda=") {
				openTag := xlsxStreamSetTagAttr(out[os:oe], "xmlns:xda", xlsxNSXDA)
				out = out[:os] + openTag + out[oe:]
			}
		}
		daFM := `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="` + xlsxExtURIDynamicArray + `"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>`
		out = xlsxStreamInsertBeforeTags(out, daFM, []string{"cellMetadata", "valueMetadata"}, "metadata")
		cmEntry := []byte(`<bk><rc t="` + strconv.Itoa(daTypeIdx) + `" v="0"/></bk>`)
		out = xlsxStreamMergeXMLSection(out, "cellMetadata", cmEntry, origCMCount+1, []string{"valueMetadata"}, "metadata")
	}
	if addedRichCount > 0 {
		var fmItems []byte
		for i := 0; i < addedRichCount; i++ {
			fmItems = append(fmItems, `<bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><xlrd:rvb xmlns:xlrd="`+xlsxNSRichData+`" i="`...)
			fmItems = strconv.AppendInt(fmItems, int64(origRichValCount+i), 10)
			fmItems = append(fmItems, `"/></ext></extLst></bk>`...)
		}
		if origXLRVFutureCount > 0 {
			searchPos := 0
			inserted := false
			for searchPos < len(out) {
				os, oe, cs, ce, fullName, selfClose, ok := xlsxStreamFindXMLElement(out[searchPos:], "futureMetadata")
				if !ok {
					break
				}
				absOS, absOE, absCS, absCE := searchPos+os, searchPos+oe, searchPos+cs, searchPos+ce
				if strings.Contains(out[absOS:absOE], `name="XLRICHVALUE"`) {
					openTag := out[absOS:absOE]
					if selfClose {
						openTag = xlsxStreamSetTagAttr(openTag[:len(openTag)-2]+">", "count", strconv.Itoa(origXLRVFutureCount+addedRichCount))
						out = out[:absOS] + openTag + string(fmItems) + "</" + fullName + ">" + out[absCE:]
					} else {
						openTag = xlsxStreamSetTagAttr(openTag, "count", strconv.Itoa(origXLRVFutureCount+addedRichCount))
						out = out[:absOS] + openTag + out[absOE:absCS] + string(fmItems) + out[absCS:]
					}
					inserted = true
					break
				}
				searchPos = absCE
			}
			if !inserted {
				fmBlock := `<futureMetadata name="XLRICHVALUE" count="` + strconv.Itoa(addedRichCount) + `">` + string(fmItems) + `</futureMetadata>`
				out = xlsxStreamInsertBeforeTags(out, fmBlock, []string{"cellMetadata", "valueMetadata"}, "metadata")
			}
		} else {
			fmBlock := `<futureMetadata name="XLRICHVALUE" count="` + strconv.Itoa(addedRichCount) + `">` + string(fmItems) + `</futureMetadata>`
			out = xlsxStreamInsertBeforeTags(out, fmBlock, []string{"cellMetadata", "valueMetadata"}, "metadata")
		}
		var vmItems []byte
		for i := 0; i < addedRichCount; i++ {
			vmItems = append(vmItems, `<bk><rc t="`...)
			vmItems = strconv.AppendInt(vmItems, int64(rvTypeIdx), 10)
			vmItems = append(vmItems, `" v="`...)
			vmItems = strconv.AppendInt(vmItems, int64(origXLRVFutureCount+i), 10)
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

// xlsxStreamFindTagSliceBytes 在字节切片中提取首个匹配指定本地标签名的完整XML片段（兼容命名空间前缀）
// 入参: raw XML字节切片, localName 目标本地标签名
// 返回: []byte 匹配到的完整元素切片（未找到为nil）
func xlsxStreamFindTagSliceBytes(raw []byte, localName string) []byte {
	needle := []byte(localName)
	n := len(raw)
	pos := 0
	for pos < n {
		rel := bytes.Index(raw[pos:], needle)
		if rel < 0 {
			return nil
		}
		idx := pos + rel
		after := idx + len(needle)
		if after < n && raw[after] != '>' && raw[after] != ' ' && raw[after] != '\t' && raw[after] != '\r' && raw[after] != '\n' && raw[after] != '/' {
			pos = after
			continue
		}
		lt := idx - 1
		if lt >= 0 && raw[lt] == ':' {
			lt--
			for lt >= 0 && raw[lt] != '<' && raw[lt] != '>' && raw[lt] != ' ' && raw[lt] != '\t' && raw[lt] != '\r' && raw[lt] != '\n' && raw[lt] != '/' {
				lt--
			}
		}
		if lt < 0 || raw[lt] != '<' {
			pos = after
			continue
		}
		fullTag := string(raw[lt+1 : after])
		closeSeq := []byte("</" + fullTag + ">")
		if endIdx := bytes.Index(raw[after:], closeSeq); endIdx >= 0 {
			return raw[lt : after+endIdx+len(closeSeq)]
		}
		if gt := bytes.IndexByte(raw[after:], '>'); gt >= 0 && gt > 0 && raw[after+gt-1] == '/' {
			return raw[lt : after+gt+1]
		}
		return raw[lt:]
	}
	return nil
}

// xlsxStreamParseHyperlinksBytes 解析已定位的<hyperlinks>XML字节片段并返回按单元格坐标索引的超链接映射（兼容命名空间前缀与xstring解码）
// 入参: raw 完整工作表XML字节或<hyperlinks>片段, rels 工作表关系映射表
// 返回: map[xlsxMergeKey]xlsxStreamHyperlink 按零基单元格坐标索引的超链接映射
func xlsxStreamParseHyperlinksBytes(raw []byte, rels map[string]opcRel) map[xlsxMergeKey]xlsxStreamHyperlink {
	if len(raw) == 0 {
		return nil
	}
	tail := raw
	if sdIdx := bytes.LastIndex(raw, []byte("sheetData>")); sdIdx >= 2 {
		tail = raw[sdIdx+len("sheetData>"):]
	}
	sub := xlsxStreamFindTagSliceBytes(tail, "hyperlinks")
	if len(sub) == 0 {
		return nil
	}
	out := make(map[xlsxMergeKey]xlsxStreamHyperlink)
	sc := newXMLStreamScanner(bytes.NewReader(sub))
	for sc.next() {
		ev := sc.event()
		if (ev == xmlStart || ev == xmlSelfClose) && sc.isLocal("hyperlink") {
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
			if rng, ok := xlsxParseRangeRef(ref); ok {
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
			} else if r0, c0, ok2 := xlsxParseCellRef(ref); ok2 {
				out[xlsxMergeKey{row: r0, col: c0}] = xlsxStreamHyperlink{
					row:      r0,
					col:      c0,
					uri:      uri,
					location: loc,
					tooltip:  tip,
				}
			}
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxStreamScanHyperlinksFromReader 使用64KB块高速滑动扫描提取工作表尾部的<hyperlinks>映射（兼容命名空间前缀与常数内存读取）
// 入参: r 工作表XML只读流, rels 工作表关系映射表
// 返回: map[xlsxMergeKey]xlsxStreamHyperlink 按零基单元格坐标索引的超链接映射
func xlsxStreamScanHyperlinksFromReader(r io.Reader, rels map[string]opcRel) map[xlsxMergeKey]xlsxStreamHyperlink {
	if r == nil {
		return nil
	}
	const keep = 64
	needleBytes := []byte("hyperlinks")
	buf := make([]byte, keep+64*1024)
	validPrefix := 0
	var captured []byte
	found := false
	var endSeq []byte
	for {
		n, err := r.Read(buf[validPrefix:])
		if n > 0 {
			total := validPrefix + n
			chunk := buf[:total]
			if !found {
				searchFrom := 0
				for searchFrom < total {
					rel := bytes.Index(chunk[searchFrom:], needleBytes)
					if rel < 0 {
						break
					}
					idx := searchFrom + rel
					after := idx + len(needleBytes)
					if after < total && chunk[after] != '>' && chunk[after] != ' ' && chunk[after] != '\t' && chunk[after] != '\r' && chunk[after] != '\n' && chunk[after] != '/' {
						searchFrom = after
						continue
					}
					lt := idx - 1
					if lt >= 0 && chunk[lt] == ':' {
						lt--
						for lt >= 0 && chunk[lt] != '<' && chunk[lt] != '>' && chunk[lt] != ' ' && chunk[lt] != '\t' && chunk[lt] != '\r' && chunk[lt] != '\n' && chunk[lt] != '/' {
							lt--
						}
					}
					if lt >= 0 && chunk[lt] == '<' {
						fullTag := string(chunk[lt+1 : after])
						endSeq = []byte("</" + fullTag + ">")
						found = true
						captured = append(captured, chunk[lt:]...)
						if endIdx := bytes.Index(captured, endSeq); endIdx >= 0 {
							captured = captured[:endIdx+len(endSeq)]
							goto done
						}
						validPrefix = 0
						break
					}
					searchFrom = after
				}
				if !found {
					if total >= keep {
						copy(buf[:keep], chunk[total-keep:total])
						validPrefix = keep
					} else {
						validPrefix = total
					}
				}
			} else {
				captured = append(captured, buf[validPrefix:total]...)
				validPrefix = 0
				if endIdx := bytes.Index(captured, endSeq); endIdx >= 0 {
					captured = captured[:endIdx+len(endSeq)]
					break
				}
				if len(captured) > 4*1024*1024 {
					break
				}
			}
		}
		if err != nil {
			break
		}
	}
done:
	if !found || len(captured) == 0 {
		return nil
	}
	return xlsxStreamParseHyperlinksBytes(captured, rels)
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
		dst = binary.LittleEndian.AppendUint16(dst, uint16(len(r.FontFamily)))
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
		dst = binary.LittleEndian.AppendUint16(dst, uint16(len(r.UnderlineStyle)))
		dst = append(dst, r.UnderlineStyle...)
		dst = binary.LittleEndian.AppendUint16(dst, uint16(len(r.VertAlign)))
		dst = append(dst, r.VertAlign...)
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

// xlsxDecodeSSTItem 从磁盘临时索引文件读取的字节切片还原单条共享字符串记录
// 入参: b 二进制编码字节切片
// 返回: xlsxSharedStringItem 还原后的共享字符串条目, bool 解码是否成功
func xlsxDecodeSSTItem(b []byte) (xlsxSharedStringItem, bool) {
	pos := 0
	n := len(b)
	if pos+4 > n {
		return xlsxSharedStringItem{}, false
	}
	tLen := int(binary.LittleEndian.Uint32(b[pos : pos+4]))
	pos += 4
	if pos+tLen+4 > n {
		return xlsxSharedStringItem{}, false
	}
	text := string(b[pos : pos+tLen])
	pos += tLen
	runCnt := int(binary.LittleEndian.Uint32(b[pos : pos+4]))
	pos += 4
	var runs []CellRichRun
	if runCnt > 0 {
		runs = make([]CellRichRun, runCnt)
		for i := 0; i < runCnt; i++ {
			if pos+4 > n {
				return xlsxSharedStringItem{}, false
			}
			rtLen := int(binary.LittleEndian.Uint32(b[pos : pos+4]))
			pos += 4
			if pos+rtLen+2 > n {
				return xlsxSharedStringItem{}, false
			}
			rt := string(b[pos : pos+rtLen])
			pos += rtLen
			famLen := int(binary.LittleEndian.Uint16(b[pos : pos+2]))
			pos += 2
			if pos+famLen+9 > n {
				return xlsxSharedStringItem{}, false
			}
			fam := string(b[pos : pos+famLen])
			pos += famLen
			fs := math.Float64frombits(binary.LittleEndian.Uint64(b[pos : pos+8]))
			pos += 8
			flags := b[pos]
			pos++
			if pos+2 > n {
				return xlsxSharedStringItem{}, false
			}
			ulLen := int(binary.LittleEndian.Uint16(b[pos : pos+2]))
			pos += 2
			if pos+ulLen+2 > n {
				return xlsxSharedStringItem{}, false
			}
			ulStyle := string(b[pos : pos+ulLen])
			pos += ulLen
			vaLen := int(binary.LittleEndian.Uint16(b[pos : pos+2]))
			pos += 2
			if pos+vaLen > n {
				return xlsxSharedStringItem{}, false
			}
			va := string(b[pos : pos+vaLen])
			pos += vaLen
			var clr *gfxgo.Color
			if flags&(1<<4) != 0 {
				if pos+16 > n {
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
				VertAlign:      va,
				Color:          clr,
			}
		}
	}
	phonetic := ""
	if pos+4 <= n {
		pLen := int(binary.LittleEndian.Uint32(b[pos : pos+4]))
		pos += 4
		if pLen > 0 && pos+pLen <= n {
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
		sz += int64(80 + len(r.Text) + len(r.FontFamily) + len(r.UnderlineStyle) + len(r.VertAlign))
	}
	return sz
}

// xlsxAppendCellRef 零分配将零基行列坐标按A1记法追加到目标字节切片
// 入参: buf 目标字节缓冲, row 零基行号, col 零基列号
// 返回: []byte 追加A1引用后的字节切片
func xlsxAppendCellRef(buf []byte, row, col int) []byte {
	var tmp [8]byte
	i := len(tmp)
	n := col
	for n >= 0 {
		i--
		tmp[i] = byte('A' + n%26)
		n = n/26 - 1
	}
	buf = append(buf, tmp[i:]...)
	return strconv.AppendInt(buf, int64(row+1), 10)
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
	ori := "default"
	if ps.Landscape {
		ori = "landscape"
	} else if explicitOri {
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
			col = col*26 + int(c-'A'+1)
			hasCol = true
			continue
		}
		if c >= '0' && c <= '9' {
			inRow = true
			row = row*10 + int(c-'0')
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
					run.VertAlign = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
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

// xlsxStreamParseSharedStringsStore 从io.Reader增量流式解析xl/sharedStrings.xml，超阈值时自动溢出至临时磁盘文件
// 入参: r 共享字符串部件输入流, theme 主题配色数据, pal 64色索引调色板
// 返回: *xlsxStreamSST 共享字符串索引表, error 读取、解析或刷盘错误
func xlsxStreamParseSharedStringsStore(r io.Reader, theme *themeData, pal *[64][3]uint8) (*xlsxStreamSST, error) {
	sc := newXMLStreamScanner(r)
	sst := &xlsxStreamSST{}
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

// xlsxStreamScanMergesFromReader 流式扫描工作表XML中的<mergeCells>区域集合
// 入参: r 工作表XML输入流
// 返回: []CellRange 合并单元格区域切片, error 扫描或读取错误
func xlsxStreamScanMergesFromReader(r io.Reader) ([]CellRange, error) {
	sc := newXMLStreamScanner(r)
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

// appendItem 向共享字符串索引表追加一条记录并在达到内存上限时尝试切至临时磁盘文件（无盘或WASM环境自动回退内存模式）
// 入参: encBuf 可复用的编码临时缓冲, it 待追加的共享字符串条目
// 返回: []byte 复用后的编码缓冲, error 磁盘写入错误
func (s *xlsxStreamSST) appendItem(encBuf []byte, it xlsxSharedStringItem) ([]byte, error) {
	if !s.diskMode {
		est := xlsxEstimateSSTItemBytes(it)
		if !s.spillFail && (s.memBytes+est > xlsxStreamSSMemLimitBytes || len(s.items) >= xlsxStreamSSMemLimitItems) {
			var err error
			encBuf, err = s.spillToDisk(encBuf)
			if err != nil {
				s.spillFail = true
			}
		}
		if !s.diskMode {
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
	f, err := createTempFile("", "ooxgo-sst-*")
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

// spillToDisk 将写侧共享字符串表已积累的内存条目冲刷至系统临时磁盘文件并切换为常数内存模式
func (b *xlsxStreamWriteSST) spillToDisk() {
	if b.diskMode || b.spillFail {
		return
	}
	f, err := createTempFile("", "ooxgo-wsst-*.xml")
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
		idx := b.uniqueCnt
		b.uniqueCnt++
		b.items = append(b.items, xlsxSSItem{plain: s, phonetic: phonetic})
		b.index[key] = idx
		b.memBytes += int64(len(s)+len(phonetic))*2 + 64
		if !b.spillFail && (b.uniqueCnt >= xlsxStreamWriteSSMemLimitItems || b.memBytes >= xlsxStreamWriteSSMemLimitBytes) {
			b.spillToDisk()
		}
		return b.baseOffset + idx
	}
	if phonetic == "" {
		hk := xlsxStreamWriteSITHash(s)
		if idx, ok := b.hashIndex[hk]; ok {
			return b.baseOffset + idx
		}
		idx := b.uniqueCnt
		b.uniqueCnt++
		b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], s, nil, "")
		_, _ = b.diskBuf.Write(b.encBuf)
		if len(b.hashIndex) < xlsxStreamWriteSSDedupLimit {
			b.hashIndex[hk] = idx
		}
		return b.baseOffset + idx
	}
	idx := b.uniqueCnt
	b.uniqueCnt++
	b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], s, nil, phonetic)
	_, _ = b.diskBuf.Write(b.encBuf)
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
		kb.WriteString(strconv.Itoa(len(phonetic)))
		kb.WriteByte(':')
		kb.WriteString(phonetic)
		key := kb.String()
		if idx, ok := b.index[key]; ok {
			return b.baseOffset + idx
		}
		idx := b.uniqueCnt
		b.uniqueCnt++
		b.items = append(b.items, xlsxSSItem{runs: xlsxCloneRichRuns(runs), phonetic: phonetic})
		b.index[key] = idx
		b.memBytes += int64(len(key))*2 + 128
		if !b.spillFail && (b.uniqueCnt >= xlsxStreamWriteSSMemLimitItems || b.memBytes >= xlsxStreamWriteSSMemLimitBytes) {
			b.spillToDisk()
		}
		return b.baseOffset + idx
	}
	idx := b.uniqueCnt
	b.uniqueCnt++
	b.encBuf = xlsxStreamEncodeSIXML(b.encBuf[:0], "", runs, phonetic)
	_, _ = b.diskBuf.Write(b.encBuf)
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
	return b.writeMergedXMLTo(w, "", "", nil, nil, 0, 0, 0)
}

// writeMergedXMLTo 将模板原有SST主体与写侧新增SST条目增量合并并以流式方式直接写出至目标io.Writer（兼容命名空间前缀并确保新条目插在<extLst>之前）
// 入参: w 目标输出流, origOpenTag 模板原<sst>开标签, origCloseTag 模板原</sst>闭标签, origBody 模板原<si>主体字节, origTail 模板原<extLst>尾部字节, origCount 模板原count计数, origUnique 模板原uniqueCount计数, reusedTotal 本次复用模板原条目次数
// 返回: error 刷新、读取临时文件或写入错误
func (b *xlsxStreamWriteSST) writeMergedXMLTo(w io.Writer, origOpenTag, origCloseTag string, origBody, origTail []byte, origCount, origUnique, reusedTotal int) error {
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
	if origOpenTag != "" {
		openTag := xlsxStreamSetTagAttr(origOpenTag, "count", strconv.Itoa(totalCount))
		openTag = xlsxStreamSetTagAttr(openTag, "uniqueCount", strconv.Itoa(totalUnique))
		if b != nil && b.uniqueCnt > 0 && !strings.Contains(openTag, " xmlns=") {
			openTag = xlsxStreamSetTagAttr(openTag, "xmlns", xlsxNSMain)
		}
		hdr = append(hdr, openTag...)
	} else {
		hdr = append(hdr, `<sst xmlns="`+xlsxNSMain+`" count="`...)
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
			if _, err := io.Copy(bw, b.diskFile); err != nil {
				return err
			}
		} else {
			var tmp []byte
			for _, it := range b.items {
				tmp = xlsxStreamEncodeSIXML(tmp[:0], it.plain, it.runs, it.phonetic)
				if _, err := bw.Write(tmp); err != nil {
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
	if w == nil || w.closed || style == nil {
		return 0
	}
	return w.mapStyleID(w.sb.addStyle(style))
}

// SetTheme 设置流式工作簿自定义主题配置
// 入参: t 统一主题模型指针
func (w *WorkbookStreamWriter) SetTheme(t *Theme) {
	if w == nil || w.closed {
		return
	}
	w.theme = t
}

// SetCalcProps 设置流式工作簿<calcPr>计算模式、重算与迭代收敛配置
// 入参: cp 工作簿计算属性
func (w *WorkbookStreamWriter) SetCalcProps(cp WorkbookCalcProperties) {
	if w == nil || w.closed {
		return
	}
	c := cp
	w.calcProps = &c
}

// SetView 设置流式工作簿<workbookView>窗口几何与滚动条/页签栏显示开关
// 入参: v 工作簿视图配置
func (w *WorkbookStreamWriter) SetView(v WorkbookView) {
	if w == nil || w.closed {
		return
	}
	c := v
	w.view = &c
}

// SetCodeName 设置流式工作簿VBA代码名（workbookPr codeName）
// 入参: name VBA代码名
func (w *WorkbookStreamWriter) SetCodeName(name string) {
	if w == nil || w.closed {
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

// ensurePerson 为流式线程批注作者分配或复用唯一PersonID
// 入参: author 作者显示名, pid 已有PersonID（可为空）
// 返回: string 归属的PersonID
func (w *WorkbookStreamWriter) ensurePerson(author, pid string) string {
	if pid != "" {
		if !w.personSeenID[pid] {
			w.personSeenID[pid] = true
			dn := author
			if dn == "" {
				dn = "User"
			}
			w.allPersons = append(w.allPersons, WorkbookCommentPerson{ID: pid, DisplayName: dn, ProviderID: "None"})
			if _, exists := w.personIDByAuthor[dn]; !exists {
				w.personIDByAuthor[dn] = pid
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
	newID := fmt.Sprintf("{10000000-0000-0000-0000-%012d}", len(w.allPersons)+1)
	w.personSeenID[newID] = true
	w.personIDByAuthor[author] = newID
	w.allPersons = append(w.allPersons, WorkbookCommentPerson{ID: newID, DisplayName: author, ProviderID: "None"})
	return newID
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
					cand := fmt.Sprintf("%s_%d", wantID, seq)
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
				cand := fmt.Sprintf("ID_%012d", seq)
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
	if w == nil || w.closed {
		return
	}
	w.date1904 = enable
}

// SetActiveSheet 设置流式工作簿默认激活的0基工作表索引
// 入参: idx 默认激活的0基工作表索引
func (w *WorkbookStreamWriter) SetActiveSheet(idx int) {
	if w == nil || w.closed {
		return
	}
	if idx < 0 {
		idx = 0
	}
	w.activeSheet = idx
	w.hasActiveSheet = true
}

// AddDefinedName 向流式工作簿追加命名常量或命名区域定义
// 入参: dn 命名常量或命名区域定义
func (w *WorkbookStreamWriter) AddDefinedName(dn DefinedName) {
	if w == nil || w.closed || strings.TrimSpace(dn.Name) == "" {
		return
	}
	w.definedNames = append(w.definedNames, dn)
}

// SetProtection 设置流式工作簿结构与窗口保护配置（明文Password自动派生SHA-512保护哈希；已关闭返回os.ErrClosed并置位错误粘性）
// 入参: prot 工作簿保护配置
// 返回: error 空写出器、已关闭或粘性错误
func (w *WorkbookStreamWriter) SetProtection(prot WorkbookProtection) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed {
		return w.fail(os.ErrClosed)
	}
	if w.err != nil {
		return w.err
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	w.protection = &cp
	return nil
}

// SetFileSharing 设置流式工作簿只读推荐与修改保护口令配置
// 入参: fs 工作簿共享与修改保护配置
func (w *WorkbookStreamWriter) SetFileSharing(fs WorkbookFileSharing) {
	if w == nil || w.closed {
		return
	}
	cp := fs
	cp.Password = bytes.Clone(fs.Password)
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(fs.Hash))
	w.fileSharing = &cp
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
			w.dateTimeStyleID = w.sb.addStyle(&CellStyle{NumFmt: "yyyy-mm-dd hh:mm:ss"})
		}
		return w.dateTimeStyleID
	}
	if w.dateStyleID < 0 {
		w.dateStyleID = w.sb.addStyle(&CellStyle{NumFmt: "yyyy-mm-dd"})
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
					code = st.NumFmt
				}
				if xlsxIsDateFormat(nfID, code) {
					w.dateCustomStyleCache[cacheKey] = styleID
					return styleID
				}
				var cloned CellStyle
				if st != nil {
					cloned = *st
				}
				cloned.NumFmt = dateFmt
				cloned.NumFmtID = 0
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
		w.ss = xlsxNewStreamWriteSST()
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
	if w == nil || w.closed {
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
	ps := DefaultSheetPageSetup()
	if scfg.pageSetup != nil {
		ps = xlsxNormalizePageSetup(*scfg.pageSetup)
	}
	pw, err := w.opc.CreatePart(rec.partPath, xlsxCTWorksheet)
	if err != nil {
		w.err = err
		return nil, err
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
		bw:        bufio.NewWriterSize(pw, xlsxStreamBufSize),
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
	if w == nil || w.closed {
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
	var scfg xlsxStreamSheetConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&scfg)
		}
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
		sheetPart = fmt.Sprintf("xl/worksheets/sheet%d.xml", fID)
		relTarget = fmt.Sprintf("worksheets/sheet%d.xml", fID)
	} else {
		fID := w.nextSheetFileID
		w.nextSheetFileID++
		sheetID = idx + 1
		relID = fmt.Sprintf("rId%d", idx+1)
		sheetPart = fmt.Sprintf("xl/worksheets/sheet%d.xml", fID)
		relTarget = fmt.Sprintf("worksheets/sheet%d.xml", fID)
	}
	pw, err := w.opc.CreatePart(sheetPart, xlsxCTWorksheet)
	if err != nil {
		w.err = err
		return nil, err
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
		bw:        bufio.NewWriterSize(pw, xlsxStreamBufSize),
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
	if w.closed {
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
	if w.curSheet != nil && w.curSheet.sheetPart == rec.partPath {
		if w.curSheet.sheetIdx == w.activeSheet {
			w.tabSelectedWritten = false
		}
		w.curSheet.closed = true
		w.curSheet.flushed = true
		w.curSheet.rowBuf = nil
		w.curSheet.bw = nil
		w.curSheet = nil
	}
	if w.tplMode {
		if rec.partPath != "" {
			w.tplDeletedParts[normalizeOPCPartName(rec.partPath)] = true
		}
		if rec.origSheetID > 0 {
			w.tplDeletedSheetIDs[rec.origSheetID] = true
			delete(w.tplRenamedSheets, rec.origSheetID)
			delete(w.tplSheetStates, rec.origSheetID)
		}
		if rec.origRID != "" {
			w.tplDeletedWBRIDs[rec.origRID] = true
		}
	}
	w.sheets = append(w.sheets[:idx], w.sheets[idx+1:]...)
	if w.curSheet != nil && w.curSheet.sheetIdx > idx {
		w.curSheet.sheetIdx--
	}
	if len(w.definedNames) > 0 {
		kept := w.definedNames[:0]
		for _, dn := range w.definedNames {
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
	if w.closed {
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
	w.sheets[idx].name = cleanName
	if w.tplMode {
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

// NewChartSheet 向流式工作簿写入一张独立的图表工作表（xl/chartsheets/sheetN.xml）
// 入参: name 图表工作表名称, ch 图表定义
// 返回: error 空参数、已关闭、空图表或写出部件错误
func (w *WorkbookStreamWriter) NewChartSheet(name string, ch Chart) error {
	if w == nil {
		return fmt.Errorf("%w: workbook stream writer", ErrNilArgument)
	}
	if w.closed {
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
		relID = fmt.Sprintf("rId%d", idx+1)
		csPart = fmt.Sprintf("xl/chartsheets/sheet%d.xml", fID)
		relTarget = fmt.Sprintf("chartsheets/sheet%d.xml", fID)
	}
	cp := xlsxCloneChart(&ch)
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
	if err := w.opc.AddPart(chartPart, ct, buildChartSpaceXML(cp)); err != nil {
		return w.fail(err)
	}
	if stXML, csXML := chartResolveAuxStyleParts(cp, isEx); len(stXML) > 0 || len(csXML) > 0 {
		styleSeq := w.nextChartStyleID
		w.nextChartStyleID++
		nextCRel := 1
		if len(stXML) > 0 {
			sf := fmt.Sprintf("style%d.xml", styleSeq)
			if err := w.opc.AddPart("xl/charts/"+sf, chartStyleContentType, stXML); err != nil {
				return w.fail(err)
			}
			w.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeStyle, sf, "")
			nextCRel++
		}
		if len(csXML) > 0 {
			cf := fmt.Sprintf("colors%d.xml", styleSeq)
			if err := w.opc.AddPart("xl/charts/"+cf, chartColorStyleContentType, csXML); err != nil {
				return w.fail(err)
			}
			w.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeColorStyle, cf, "")
		}
	}
	drawID := w.nextDrawingID
	w.nextDrawingID++
	drawPath := fmt.Sprintf("xl/drawings/drawing%d.xml", drawID)
	w.opc.AddPartRel(drawPath, "rId1", relType, fmt.Sprintf("../charts/%s%d.xml", prefix, seq), "")
	fbRID := ""
	if isEx {
		if fbChart := chartBuildExFallbackChart(cp); fbChart != nil {
			fbSeq := w.nextChartID
			w.nextChartID++
			fbPart := fmt.Sprintf("xl/charts/chart%d.xml", fbSeq)
			if err := w.opc.AddPart(fbPart, chartContentType, buildChartSpaceXML(fbChart)); err != nil {
				return w.fail(err)
			}
			fbRID = "rId2"
			w.opc.AddPartRel(drawPath, fbRID, relTypeChart, fmt.Sprintf("../charts/chart%d.xml", fbSeq), "")
		}
	}
	sc := SheetChart{Chart: cp, Name: cp.Title}
	if err := w.opc.AddPart(drawPath, xlsxCTDrawing, xlsxBuildChartSheetDrawingXML([]SheetChart{sc}, []string{"rId1"}, []bool{isEx}, []string{fbRID})); err != nil {
		return w.fail(err)
	}
	w.opc.AddPartRel(csPart, "rId1", xlsxRelDrawing, fmt.Sprintf("../drawings/drawing%d.xml", drawID), "")
	ps := DefaultSheetPageSetup()
	ps.Landscape = true
	metaSheet := &Sheet{Name: safeName, IsChartSheet: true, PageSetup: ps}
	if err := w.opc.AddPart(csPart, xlsxCTChartsheet, xlsxBuildChartSheetXML(metaSheet, idx, w.activeSheet, "rId1", "")); err != nil {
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
		pageSetup:    ps,
	}
	w.sheets = append(w.sheets, rec)
	if w.tplMode {
		w.tplAddedSheets = append(w.tplAddedSheets, rec)
		w.tplReplacedParts[normalizeOPCPartName(csPart)] = true
	}
	return nil
}

// Close 封闭活跃工作表，写出workbook.xml、styles.xml、可选流式sharedStrings.xml与theme1.xml；若此前已出错则拒绝封口残缺包
// 返回: error 写出、封装或关闭错误
func (w *WorkbookStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带Context封闭活跃工作表、写出工作簿部件（含模板保真、磁盘溢盘SST流式写出、内嵌图片/动态数组/复选框/线程批注）并完成流式加密收尾
// 入参: ctx 取消Context，nil采用Background
// 返回: error 取消、写出或流式加密收尾错误
func (w *WorkbookStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil || w.closed {
		return nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	cleanupSST := func() {
		if w.ss != nil {
			_ = w.ss.close()
			w.ss = nil
		}
	}
	abort := func(err error) error {
		w.err = err
		w.closed = true
		if w.curSheet != nil {
			w.curSheet.closed = true
			w.curSheet.flushed = true
			w.curSheet.rowBuf = nil
			w.curSheet.bw = nil
			w.curSheet = nil
		}
		cleanupSST()
		if w.sink != nil {
			if w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
				w.bytesWritten = w.sink.outCW.n
			}
			w.sink.Abort()
		}
		return err
	}
	if w.err != nil {
		return abort(w.err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if w.curSheet != nil {
		if err := w.curSheet.Flush(); err != nil {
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
		wbPath := w.tplWBPath
		if wbPath == "" {
			wbPath = "xl/workbook.xml"
		}
		if wbPath != "xl/workbook.xml" {
			w.opc.AddRootRel("rId1", relTypeOfficeDocument, wbPath)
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
		for k := range w.tplReplacedParts {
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
			if !sr.replaced && sr.partPath != "" {
				np := normalizeOPCPartName(sr.partPath)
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
		if w.sb.hasCheckbox {
			skipParts["xl/featurepropertybag/featurepropertybag.xml"] = true
		}
		hasThemeRel, hasStylesRel, hasSSTRel := false, false, false
		hasWPSRel, hasPersonsRel, hasMetaRel := false, false, false
		hasRStructRel, hasRValRel, hasRRelRel, hasFPBRel := false, false, false, false
		if wbRels, rerr := w.tplPkg.relsFor(wbPath); rerr == nil {
			for rid, rel := range wbRels {
				if w.tplDeletedWBRIDs[rid] {
					continue
				}
				if isOPCSignatureRel(w.tplPkg, wbPath, rel) {
					continue
				}
				if matchRelType(rel.Type, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain") {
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
			w.opc.AddPartRel(wbPath, sr.origRID, rt, sr.relTarget, "")
		}
		allocTplWBRID := func() string {
			id := "rId" + strconv.Itoa(w.tplNextWBRID)
			w.tplNextWBRID++
			return id
		}
		if !hasStylesRel {
			w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelStyles, strings.TrimPrefix(stylesPart, "xl/"), "")
		}
		if rewriteSST {
			if !hasSSTRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelSharedStrings, strings.TrimPrefix(sstPart, "xl/"), "")
			}
			pw, err := w.opc.CreatePart(sstPart, xlsxCTSharedStrings)
			if err != nil {
				return abort(err)
			}
			if err := w.ss.writeMergedXMLTo(pw, w.tplOrigSSTOpenTag, w.tplOrigSSTCloseTag, w.tplOrigSSTBody, w.tplOrigSSTTail, w.tplOrigSSTCount, w.tplOrigSSTUnique, w.tplSSTReusedTotal); err != nil {
				return abort(err)
			}
		}
		var addedPCs []xlsxPivotCacheWriteRef
		for _, pc := range w.pivotCacheRefs {
			rid := allocTplWBRID()
			w.opc.AddPartRel(wbPath, rid, xlsxRelPivotCacheDef, pc.rid, "")
			addedPCs = append(addedPCs, xlsxPivotCacheWriteRef{cacheID: pc.cacheID, rid: rid})
		}
		var addedSlicerRIDs []string
		for _, tgt := range w.slicerCacheTargets {
			rid := allocTplWBRID()
			w.opc.AddPartRel(wbPath, rid, xlsxRelSlicerCache, tgt, "")
			addedSlicerRIDs = append(addedSlicerRIDs, rid)
		}
		var addedTimelineRIDs []string
		for _, tgt := range w.timelineCacheTargets {
			rid := allocTplWBRID()
			w.opc.AddPartRel(wbPath, rid, xlsxRelTimelineCache, tgt, "")
			addedTimelineRIDs = append(addedTimelineRIDs, rid)
		}
		if len(customThemeBytes) > 0 {
			if !hasThemeRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), relTypeTheme, strings.TrimPrefix(customThemePath, "xl/"), "")
			}
			if err := w.opc.AddPart(customThemePath, xlsxCTTheme, customThemeBytes); err != nil {
				return abort(err)
			}
		}
		if rewriteWPS {
			if !hasWPSRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelWPSCellImages, strings.TrimPrefix(cellImagesPart, "xl/"), "")
			}
			mergedCI, newRIDs := xlsxStreamMergeTemplateCellImagesXML(w.tplOrigCellImagesXML, w.wpsItems, w.tplOrigWPSNextObjID, w.tplOrigWPSNextRID)
			if err := w.opc.AddPart(cellImagesPart, xlsxCTWPSCellImages, mergedCI); err != nil {
				return abort(err)
			}
			if w.tplCellImagesPath != "" {
				if origRels, rerr := w.tplPkg.relsFor(w.tplCellImagesPath); rerr == nil {
					for rid, rel := range origRels {
						w.opc.AddPartRel(cellImagesPart, rid, rel.Type, rel.Target, rel.TargetMode)
					}
				}
			}
			for wi, it := range w.wpsItems {
				w.opc.AddPartRel(cellImagesPart, newRIDs[wi], relTypeImage, it.mediaTarget, "")
			}
		}
		if rewritePersons {
			if !hasPersonsRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelPersons, strings.TrimPrefix(personsPart, "xl/"), "")
			}
			if err := w.opc.AddPart(personsPart, xlsxCTPersons, xlsxBuildPersonsXML(w.allPersons)); err != nil {
				return abort(err)
			}
		}
		if rewriteMeta {
			if !hasMetaRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelMetadata, strings.TrimPrefix(metaPart, "xl/"), "")
			}
			rvBaseCnt := w.tplOrigRichValCount
			if len(w.tplOrigRichValXML) == 0 {
				rvBaseCnt = 0
			}
			mergedMeta := xlsxStreamMergeTemplateMetadataXML(w.tplOrigMetaXML, w.hasDynamicArray, w.tplOrigDACMIdx, w.tplOrigCMCount, w.tplOrigVMCount, rvBaseCnt, len(w.richItems))
			if err := w.opc.AddPart(metaPart, xlsxCTMetadata, mergedMeta); err != nil {
				return abort(err)
			}
		}
		if rewriteRich {
			structXML, rvXML, relXML, newRIDs := xlsxStreamMergeTemplateRichDataParts(w.tplOrigRichStructXML, w.tplOrigRichValXML, w.tplOrigRichRelXML, w.tplOrigRichStructCount, w.tplOrigRichImgStruct, w.tplOrigRichImgKeys, w.tplOrigRichValCount, w.tplOrigRichRelCount, w.tplOrigRichNextRID, w.richItems)
			if !hasRStructRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelRichValueStruct, strings.TrimPrefix(rsPart, "xl/"), "")
			}
			if !hasRValRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelRichValue, strings.TrimPrefix(rvPart, "xl/"), "")
			}
			if !hasRRelRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelRichValueRel, strings.TrimPrefix(rrPart, "xl/"), "")
			}
			if err := w.opc.AddPart(rsPart, xlsxCTRichValueStruct, structXML); err != nil {
				return abort(err)
			}
			if err := w.opc.AddPart(rvPart, xlsxCTRichValue, rvXML); err != nil {
				return abort(err)
			}
			if err := w.opc.AddPart(rrPart, xlsxCTRichValueRel, relXML); err != nil {
				return abort(err)
			}
			if w.tplOrigRichRelPath != "" {
				if origRels, rerr := w.tplPkg.relsFor(w.tplOrigRichRelPath); rerr == nil {
					for rid, rel := range origRels {
						w.opc.AddPartRel(rrPart, rid, rel.Type, rel.Target, rel.TargetMode)
					}
				}
			}
			for ri, it := range w.richItems {
				w.opc.AddPartRel(rrPart, newRIDs[ri], relTypeImage, it.mediaTarget, "")
			}
		}
		if w.sb.hasCheckbox {
			if !hasFPBRel {
				w.opc.AddPartRel(wbPath, allocTplWBRID(), xlsxRelFeaturePropertyBag, "featurePropertyBag/featurePropertyBag.xml", "")
			}
			if err := w.opc.AddPart("xl/featurePropertyBag/featurePropertyBag.xml", xlsxCTFeaturePropertyBag, xlsxBuildFeaturePropertyBagXML()); err != nil {
				return abort(err)
			}
		}
		finalWBXML := xlsxStreamPatchTemplateWorkbookXML(w.tplOrigWBXML, w.tplAddedSheets, w, addedPCs, addedSlicerRIDs, addedTimelineRIDs)
		if err := w.opc.AddPart(wbPath, w.tplWBContentType, finalWBXML); err != nil {
			return abort(err)
		}
		finalStyles := xlsxStreamMergeTemplateStylesXML(w.tplOrigStylesXML, w.sb, w.tplOrigXfCount, w.tplOrigFontCount, w.tplOrigFillCount, w.tplOrigBorderCount, w.tplOrigDxfCount, w.tplOrigNumFmtCount, w.tplOrigMaxNumFmtID)
		if len(finalStyles) == 0 {
			finalStyles = w.sb.buildXML()
		}
		if err := w.opc.AddPart(stylesPart, xlsxCTStyles, finalStyles); err != nil {
			return abort(err)
		}
		finalActiveIdx := w.activeSheet
		if finalActiveIdx < 0 || finalActiveIdx >= len(w.sheets) {
			finalActiveIdx = 0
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
				headBuf := make([]byte, 64*1024)
				hn, herr := io.ReadFull(rc, headBuf)
				if herr != nil && !errors.Is(herr, io.EOF) && !errors.Is(herr, io.ErrUnexpectedEOF) {
					_ = rc.Close()
					return abort(herr)
				}
				wantSel := sIdx == finalActiveIdx && !w.tabSelectedWritten
				patchedHead := xlsxStreamPatchSheetViewTabSelected(headBuf[:hn], wantSel)
				if wantSel {
					w.tabSelectedWritten = true
				}
				if _, werr := pw.Write(patchedHead); werr != nil {
					_ = rc.Close()
					return abort(werr)
				}
				if !errors.Is(herr, io.EOF) && !errors.Is(herr, io.ErrUnexpectedEOF) {
					if _, cpErr := io.Copy(pw, rc); cpErr != nil {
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
				for rid, rel := range prels {
					if isOPCSignatureRel(w.tplPkg, part, rel) {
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
	if err := w.opc.AddPart("xl/workbook.xml", ctExcelMain, xlsxBuildWorkbookXML(metaSheets, names, w.definedNames, w.date1904, activeSheet, w.protection, w.fileSharing, wbMeta)); err != nil {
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
		w.curSheet = nil
	}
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
	if w.ss != nil {
		_ = w.ss.close()
		w.ss = nil
	}
	w.sb = nil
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
	if startCol < 0 || endCol < startCol || endCol > xlsxMaxColIdx {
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
	if widthChars < 0 {
		return s.fail(fmt.Errorf("%w: negative column width %v", ErrOutOfRange, widthChars))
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
	if widthPt < 0 {
		return s.fail(fmt.Errorf("%w: negative column width %v", ErrOutOfRange, widthPt))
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
	if styleID < 0 {
		return s.fail(fmt.Errorf("%w: negative style id %d", ErrOutOfRange, styleID))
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
	if level < 0 || level > 7 {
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
	s.headerWritten = true
	ps := s.pageSetup
	useFit := ps.FitToPage
	hasOutlinePr := (s.outlineSummaryBelow != nil && !*s.outlineSummaryBelow) || (s.outlineSummaryRight != nil && !*s.outlineSummaryRight)
	buf := s.rowBuf[:0]
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<worksheet xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`">`...)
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
	hasSplitPane := s.cfg.splitPane != nil && (s.cfg.splitPane.XSplit > 0 || s.cfg.splitPane.YSplit > 0 || s.cfg.splitPane.State != "")
	hasFreeze := !hasSplitPane && s.cfg.hasFreeze && (s.cfg.freezeRows > 0 || s.cfg.freezeCols > 0)
	hasSel := vw.ActiveCell != "" || vw.Selection != ""
	if hasSplitPane || hasFreeze || hasSel {
		buf = append(buf, '>')
		if hasSplitPane {
			sp := s.cfg.splitPane
			buf = append(buf, `<pane`...)
			if sp.XSplit > 0 {
				buf = append(buf, ` xSplit="`+xlsxFormatFloatTrim(sp.XSplit, 2)+`"`...)
			}
			if sp.YSplit > 0 {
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
	defColPt := s.defColWidthPt
	if defColPt <= 0 {
		defColPt = xlsxDefaultColWidthPt
	}
	defRowPt := s.defRowHeightPt
	if defRowPt <= 0 {
		defRowPt = xlsxDefaultRowHeightPt
	}
	defColWChars := xlsxColWidthPtToChars(defColPt, 0)
	buf = append(buf, `<sheetFormatPr defaultColWidth="`...)
	buf = append(buf, xlsxFormatFloatTrim(defColWChars, 2)...)
	buf = append(buf, `" defaultRowHeight="`...)
	buf = append(buf, xlsxFormatFloatTrim(defRowPt, 2)...)
	if s.defRowHeightPt > 0 {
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

// appendStreamCellXML 将单个流式单元格序列化为<c>节点（含动态数组/CSE/共享公式、内嵌图片与复选框）并追加至行缓冲区
// 入参: buf 目标行缓冲区, row 零基行号, col 零基列号, cell 流式单元格数据, maxStyleID 当前最大有效样式索引指针
// 返回: []byte 追加单元格XML后的字节切片
func (s *SheetStreamWriter) appendStreamCellXML(buf []byte, row, col int, cell *SheetStreamCell, maxStyleID *int) []byte {
	if cell.Formula == "" && cell.FormulaType == "" && len(cell.RichText) == 0 && cell.Phonetic == "" && cell.Image == nil && !cell.IsCheckbox && !cell.DynamicArray && cell.LinkURI == "" && cell.LinkLocation == "" {
		styleID := cell.StyleID
		if styleID < 0 || (!s.wb.tplMode && styleID > *maxStyleID) {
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
			*maxStyleID = len(s.wb.sb.xfs) - 1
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
				hl.rid = "rId" + strconv.Itoa(s.nextRID)
				s.nextRID++
			}
		}
		s.hyperlinks = append(s.hyperlinks, hl)
	}
	formula := strings.TrimPrefix(strings.TrimSpace(cell.Formula), "=")
	hasFormula := formula != "" || strings.EqualFold(cell.FormulaType, "shared")
	styleID := cell.StyleID
	if styleID < 0 || (!s.wb.tplMode && styleID > *maxStyleID) {
		styleID = 0
	}
	if cell.IsCheckbox {
		styleID = s.wb.ensureCheckboxStyleID(styleID)
		*maxStyleID = len(s.wb.sb.xfs) - 1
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
	if tv, ok := val.(time.Time); ok {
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
				*maxStyleID = len(s.wb.sb.xfs) - 1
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
			dispFormula = fmt.Sprintf(`DISPIMG("%s",1)`, wpsImgID)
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
			buf = strconv.AppendInt(buf, int64(max(0, cell.FormulaSharedIdx)), 10)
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
	if row < 0 || row > xlsxMaxRowIdx {
		return s.fail(fmt.Errorf("%w: row index %d", ErrOutOfRange, row))
	}
	if row <= s.lastRow {
		return s.fail(fmt.Errorf("%w: stream row %d must be strictly greater than previous row %d", ErrOutOfRange, row, s.lastRow))
	}
	var ro SheetStreamRowOptions
	for _, opt := range opts {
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
	maxStyleID := len(s.wb.sb.xfs) - 1
	if ro.StyleID > 0 && (s.wb.tplMode || ro.StyleID <= maxStyleID) {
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
		if col > xlsxMaxColIdx {
			break
		}
		buf = s.appendStreamCellXML(buf, row, col, &cells[col], &maxStyleID)
	}
	buf = append(buf, `</row>`...)
	s.rowBuf = buf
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
	if row < 0 || row > xlsxMaxRowIdx {
		return s.fail(fmt.Errorf("%w: row index %d", ErrOutOfRange, row))
	}
	if row <= s.lastRow {
		return s.fail(fmt.Errorf("%w: stream row %d must be strictly greater than previous row %d", ErrOutOfRange, row, s.lastRow))
	}
	var ro SheetStreamRowOptions
	for _, opt := range opts {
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
		if col < 0 || col > xlsxMaxColIdx {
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
	maxStyleID := len(s.wb.sb.xfs) - 1
	if ro.StyleID > 0 && (s.wb.tplMode || ro.StyleID <= maxStyleID) {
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

// AddComment 登记流式工作表传统批注或现代线程批注，将在工作表Flush时自动写出comments/threadedComments与VML部件
// 入参: c 单元格批注定义
// 返回: error 状态或坐标越界错误
func (s *SheetStreamWriter) AddComment(c SheetComment) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if c.Row < 0 || c.Col < 0 || c.Row > xlsxMaxRowIdx || c.Col > xlsxMaxColIdx {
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
	if sh.FromCol < 0 || sh.FromRow < 0 || sh.FromCol > xlsxMaxColIdx || sh.FromRow > xlsxMaxRowIdx {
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
	return s.WriteRow(s.lastRow+1, cells, opts...)
}

// MergeCells 登记0基闭区间合并单元格，将在工作表Flush时写入<mergeCells>（完全相同幂等跳过，部分重叠返回错误）
// 入参: startRow 起始0基行号, startCol 起始0基列号, endRow 结束0基行号, endCol 结束0基列号
// 返回: error 状态、坐标越界或区域重叠冲突错误
func (s *SheetStreamWriter) MergeCells(startRow, startCol, endRow, endCol int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0 || startRow > xlsxMaxRowIdx || endRow > xlsxMaxRowIdx || startCol > xlsxMaxColIdx || endCol > xlsxMaxColIdx {
		return s.fail(fmt.Errorf("%w: merge cell coordinates", ErrOutOfRange))
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	m := CellRange{StartRow: startRow, StartCol: startCol, EndRow: endRow, EndCol: endCol}
	for _, ex := range s.merges {
		if ex == m {
			return nil
		}
		if xlsxRangesOverlap(ex, m) {
			return s.fail(fmt.Errorf("%w: merge range %s overlaps existing merge range %s", ErrInvalidReference, xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex)))
		}
	}
	s.merges = append(s.merges, m)
	return nil
}

// AddDataValidation 登记流式工作表数据验证规则，将在工作表Flush时写出<dataValidations>与跨表x14扩展
// 入参: dv 数据验证规则定义
// 返回: error 状态或无效作用区域错误
func (s *SheetStreamWriter) AddDataValidation(dv DataValidation) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	sq := strings.TrimSpace(dv.SqRef)
	if sq == "" && len(dv.Ranges) == 0 {
		return s.fail(fmt.Errorf("%w: data validation sqref", ErrNilArgument))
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
	if len(cf.Rules) == 0 || (strings.TrimSpace(cf.SqRef) == "" && len(cf.Ranges) == 0) {
		return s.fail(fmt.Errorf("%w: conditional formatting", ErrNilArgument))
	}
	cp := cf
	if len(cf.Ranges) > 0 {
		cp.Ranges = append([]CellRange(nil), cf.Ranges...)
	} else {
		cp.Ranges = xlsxParseSqRef(cf.SqRef)
	}
	cp.Rules = append([]ConditionalFormatRule(nil), cf.Rules...)
	s.conditionalFormats = append(s.conditionalFormats, cp)
	return nil
}

// AddTable 登记流式工作表Excel超级表ListObject，将在工作表Flush时写出<tableParts>与tableN.xml部件
// 入参: tbl 超级表定义
// 返回: error 状态或区域坐标越界错误
func (s *SheetStreamWriter) AddTable(tbl SheetTable) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if tbl.Ref.StartRow < 0 || tbl.Ref.StartCol < 0 || tbl.Ref.EndRow < 0 || tbl.Ref.EndCol < 0 || tbl.Ref.StartRow > xlsxMaxRowIdx || tbl.Ref.EndRow > xlsxMaxRowIdx || tbl.Ref.StartCol > xlsxMaxColIdx || tbl.Ref.EndCol > xlsxMaxColIdx {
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
	tbl.Columns = append([]string(nil), tbl.Columns...)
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
	if sc.FromCol < 0 || sc.FromRow < 0 || sc.ToCol < 0 || sc.ToRow < 0 || sc.FromCol > xlsxMaxColIdx || sc.ToCol > xlsxMaxColIdx || sc.FromRow > xlsxMaxRowIdx || sc.ToRow > xlsxMaxRowIdx {
		return s.fail(fmt.Errorf("%w: chart anchor", ErrOutOfRange))
	}
	cp := xlsxCloneChart(sc.Chart)
	entry := sc
	entry.Chart = cp
	if entry.Name == "" {
		entry.Name = cp.Title
	}
	if entry.FromCol == 0 && entry.FromRow == 0 && entry.ToCol == 0 && entry.ToRow == 0 && entry.Width <= 0 && entry.Height <= 0 {
		fromRow := len(s.charts) * 16
		if fromRow+15 > xlsxMaxRowIdx {
			fromRow = max(0, xlsxMaxRowIdx-15)
		}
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

// AddRowBreak 在指定零基行之前登记手动行分页符（有效范围1..1048575，等价于OOXML 1基第row行之后分页）
// 入参: row 零基新页起始行号（1..1048575）
// 返回: error 状态或行号越界错误
func (s *SheetStreamWriter) AddRowBreak(row int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if row < 1 || row > xlsxMaxRowIdx {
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

// AddColBreak 在指定零基列之前登记手动列分页符（有效范围1..16383，等价于OOXML 1基第col列之后分页）
// 入参: col 零基新页起始列号（1..16383）
// 返回: error 状态或列号越界错误
func (s *SheetStreamWriter) AddColBreak(col int) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if col < 1 || col > xlsxMaxColIdx {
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
		cp.Name = fmt.Sprintf("PivotTable%d", len(s.pivots)+1)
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
		cp.Name = fmt.Sprintf("Slicer_%d", len(s.slicers)+1)
	}
	if cp.CacheName == "" {
		cp.CacheName = "SlicerCache_" + cp.Name
	}
	cp.Items = append([]SheetSlicerItem(nil), sl.Items...)
	cp.PivotNames = append([]string(nil), sl.PivotNames...)
	s.slicers = append(s.slicers, cp)
	return nil
}

// AddTimeline 向流式工作表登记时间线控件定义，将在工作表Flush时生成时间线与缓存部件
// 入参: tl 时间线控件定义
// 返回: error 状态或参数错误
func (s *SheetStreamWriter) AddTimeline(tl SheetTimeline) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	cp := tl
	if cp.Name == "" {
		cp.Name = fmt.Sprintf("Timeline_%d", len(s.timelines)+1)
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
		cp.Name = fmt.Sprintf("Control %d", len(s.formControls)+1)
	}
	if cp.ObjectType == "" {
		cp.ObjectType = "CheckBox"
	}
	s.formControls = append(s.formControls, cp)
	return nil
}

// AddIgnoredError 向流式工作表登记忽略错误声明（如数字以文本存储、公式错误等）
// 入参: ie 忽略错误配置
// 返回: error 状态或空SqRef参数错误
func (s *SheetStreamWriter) AddIgnoredError(ie SheetIgnoredError) error {
	if err := s.checkOpen(); err != nil {
		return err
	}
	if strings.TrimSpace(ie.SqRef) == "" {
		return s.fail(fmt.Errorf("%w: ignored error sqref", ErrInvalidArgument))
	}
	s.ignoredErrors = append(s.ignoredErrors, ie)
	return nil
}

// Flush 封闭当前流式工作表的sheetData、保护、筛选、合并、条件格式、数据验证、超链接、页面设置、分页符、绘图图表、批注、超级表与扩展并刷新至底层ZIP流
// 返回: error 写出尾部XML、绘图、图表、超级表或批注部件错误
func (s *SheetStreamWriter) Flush() error {
	if s == nil || s.wb == nil {
		return nil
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
	buf = xlsxAppendSheetProtectionXML(buf, s.cfg.protection)
	if s.cfg.autoFilterSpec != nil && s.cfg.autoFilterSpec.Ref != "" {
		buf = xlsxAppendAutoFilterXML(buf, s.cfg.autoFilterSpec)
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
			dxfOff = s.wb.tplOrigDxfCount
		}
		buf, x14Bars = xlsxAppendConditionalFormattingsXMLWithDxfOffset(buf, s.conditionalFormats, s.wb.sb, dxfOff)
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
				s.wb.opc.AddPartRel(s.sheetPart, hl.rid, relTypeHyperlink, hl.uri, "External")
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
	drawRID := ""
	if len(s.images) > 0 || len(s.shapes) > 0 || len(s.charts) > 0 || len(s.slicers) > 0 || len(s.timelines) > 0 {
		drawRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<drawing r:id="`+drawRID+`"/>`...)
	}
	var threadedComments []SheetComment
	var legacyComments []SheetComment
	if len(s.comments) > 0 {
		seenThreaded := make(map[xlsxMergeKey]bool)
		for _, cm := range s.comments {
			if cm.Threaded || cm.ID != "" || cm.ParentID != "" || cm.PersonID != "" || cm.Done || cm.Date != "" {
				cm.Threaded = true
				cm.PersonID = s.wb.ensurePerson(cm.Author, cm.PersonID)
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
				name = fmt.Sprintf("Control %d", ci+1)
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
		drawPath := fmt.Sprintf("xl/drawings/drawing%d.xml", drawID)
		s.wb.opc.AddPartRel(s.sheetPart, drawRID, xlsxRelDrawing, fmt.Sprintf("../drawings/drawing%d.xml", drawID), "")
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
				s.wb.opc.AddPartRel(drawPath, mainRID, relTypeImage, fbRel, "")
				svgPath, _, svgRel, svgExt, svgMime, svgNew := s.wb.allocMedia(img.Data, "svg")
				if svgNew {
					s.wb.opc.SetDefaultContentType(svgExt, svgMime)
					if err := s.wb.opc.AddPart(svgPath, "", img.Data); err != nil {
						return s.fail(err)
					}
				}
				svgRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, svgRID, relTypeImage, svgRel, "")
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
				s.wb.opc.AddPartRel(drawPath, mRID, relTypeImage, relSub, "")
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
			if err := s.wb.opc.AddPart(chartPart, ct, buildChartSpaceXML(sc.Chart)); err != nil {
				return s.fail(err)
			}
			if stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
				styleSeq := s.wb.nextChartStyleID
				s.wb.nextChartStyleID++
				nextCRel := 1
				if len(stXML) > 0 {
					sf := fmt.Sprintf("style%d.xml", styleSeq)
					if err := s.wb.opc.AddPart("xl/charts/"+sf, chartStyleContentType, stXML); err != nil {
						return s.fail(err)
					}
					s.wb.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeStyle, sf, "")
					nextCRel++
				}
				if len(csXML) > 0 {
					cf := fmt.Sprintf("colors%d.xml", styleSeq)
					if err := s.wb.opc.AddPart("xl/charts/"+cf, chartColorStyleContentType, csXML); err != nil {
						return s.fail(err)
					}
					s.wb.opc.AddPartRel(chartPart, "rId"+strconv.Itoa(nextCRel), chartRelTypeColorStyle, cf, "")
				}
			}
			cRID := "rId" + strconv.Itoa(dRelSeq)
			dRelSeq++
			chartRIDs[i] = cRID
			s.wb.opc.AddPartRel(drawPath, cRID, relType, fmt.Sprintf("../charts/%s%d.xml", prefix, seq), "")
			if isEx {
				if fbChart := chartBuildExFallbackChart(sc.Chart); fbChart != nil {
					fbSeq := s.wb.nextChartID
					s.wb.nextChartID++
					fbPart := fmt.Sprintf("xl/charts/chart%d.xml", fbSeq)
					if err := s.wb.opc.AddPart(fbPart, chartContentType, buildChartSpaceXML(fbChart)); err != nil {
						return s.fail(err)
					}
					fbRID := "rId" + strconv.Itoa(dRelSeq)
					dRelSeq++
					chartFallbackRIDs[i] = fbRID
					s.wb.opc.AddPartRel(drawPath, fbRID, relTypeChart, fmt.Sprintf("../charts/chart%d.xml", fbSeq), "")
				}
			}
		}
		if err := s.wb.opc.AddPart(drawPath, xlsxCTDrawing, xlsxBuildDrawingXML(images, imgRIDs, shapes, charts, chartRIDs, chartIsEx, chartFallbackRIDs, slicers, timelines)); err != nil {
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
		s.wb.opc.AddPartRel(s.sheetPart, bgPicRID, relTypeImage, relSub, "")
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
			s.wb.opc.AddPartRel(hfVMLPath, rid, relTypeImage, relSub, "")
		}
		if err := s.wb.opc.AddPart(hfVMLPath, "", xlsxBuildHeaderFooterVML(hfImages, hfRIDs)); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, hfVMLRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", hfVMLID), "")
	}
	tableMetaByName := make(map[string]struct {
		id   int
		cols []string
	}, len(tables))
	for i, tbl := range tables {
		tID := s.wb.nextTableID
		s.wb.nextTableID++
		tblPart := fmt.Sprintf("xl/tables/table%d.xml", tID)
		s.wb.opc.AddPartRel(s.sheetPart, tableRIDs[i], relTypeTable, fmt.Sprintf("../tables/table%d.xml", tID), "")
		if err := s.wb.opc.AddPart(tblPart, xlsxCTTable, xlsxBuildTableXML(tbl, tID)); err != nil {
			return s.fail(err)
		}
		if tbl.Name != "" {
			tableMetaByName[strings.ToLower(tbl.Name)] = struct {
				id   int
				cols []string
			}{id: tID, cols: tbl.Columns}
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
			cacheID := pt.CacheID
			if cacheID <= 0 {
				cacheID = s.wb.nextPivotCacheID
				s.wb.nextPivotCacheID++
			} else if cacheID >= s.wb.nextPivotCacheID {
				s.wb.nextPivotCacheID = cacheID + 1
			}
			cacheDefPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", pSeq)
			cacheRecPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", pSeq)
			ptPart := fmt.Sprintf("xl/pivotTables/pivotTable%d.xml", pSeq)
			defXML, recXML, ptXML, fieldLabels := xlsxBuildPivotParts(dummyWB, pt, cacheID, "rId1", s.wb.sb)
			if err := s.wb.opc.AddPart(cacheDefPart, xlsxCTPivotCacheDef, defXML); err != nil {
				return s.fail(err)
			}
			if err := s.wb.opc.AddPart(cacheRecPart, xlsxCTPivotCacheRecords, recXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(cacheDefPart, "rId1", xlsxRelPivotCacheRecords, fmt.Sprintf("pivotCacheRecords%d.xml", pSeq), "")
			if err := s.wb.opc.AddPart(ptPart, xlsxCTPivotTable, ptXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(ptPart, "rId1", xlsxRelPivotCacheDef, fmt.Sprintf("../pivotCache/pivotCacheDefinition%d.xml", pSeq), "")
			pRID := "rId" + strconv.Itoa(s.nextRID)
			s.nextRID++
			s.wb.opc.AddPartRel(s.sheetPart, pRID, xlsxRelPivotTable, fmt.Sprintf("../pivotTables/pivotTable%d.xml", pSeq), "")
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
		if err := s.wb.opc.AddPart(slPart, xlsxCTSlicer, xlsxBuildSlicerXML(sl, slID)); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, slicerRIDs[i], xlsxRelSlicer, fmt.Sprintf("../slicers/slicer%d.xml", slID), "")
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
		if sl.TableName != "" {
			if tm, ok := tableMetaByName[strings.ToLower(sl.TableName)]; ok {
				tableID = tm.id
				for ci, colName := range tm.cols {
					if strings.EqualFold(colName, sl.SourceField) || strings.EqualFold(colName, sl.Caption) {
						tableColID = ci + 1
						break
					}
				}
				if tableColID == 0 {
					tableColID = 1
				}
			}
		}
		if cacheID == 0 && tableID == 0 {
			pSeq := s.wb.nextPivotID
			s.wb.nextPivotID++
			cacheID = s.wb.nextPivotCacheID
			s.wb.nextPivotCacheID++
			var items []string
			for _, it := range sl.Items {
				items = append(items, it.Value)
			}
			sharedItems = items
			shName := "Sheet1"
			if s.sheetIdx >= 0 && s.sheetIdx < len(s.wb.sheets) {
				shName = s.wb.sheets[s.sheetIdx].name
			}
			defXML, recXML := xlsxBuildSlicerPivotCacheParts(shName, "A1:A1", sl.SourceField, items, "rId1")
			cDefPart := fmt.Sprintf("xl/pivotCache/pivotCacheDefinition%d.xml", pSeq)
			cRecPart := fmt.Sprintf("xl/pivotCache/pivotCacheRecords%d.xml", pSeq)
			if err := s.wb.opc.AddPart(cDefPart, xlsxCTPivotCacheDef, defXML); err != nil {
				return s.fail(err)
			}
			if err := s.wb.opc.AddPart(cRecPart, xlsxCTPivotCacheRecords, recXML); err != nil {
				return s.fail(err)
			}
			s.wb.opc.AddPartRel(cDefPart, "rId1", xlsxRelPivotCacheRecords, fmt.Sprintf("pivotCacheRecords%d.xml", pSeq), "")
			s.wb.pivotCacheRefs = append(s.wb.pivotCacheRefs, xlsxPivotCacheWriteRef{
				cacheID: cacheID,
				rid:     fmt.Sprintf("pivotCache/pivotCacheDefinition%d.xml", pSeq),
			})
		}
		scPart := fmt.Sprintf("xl/slicerCaches/slicerCache%d.xml", slID)
		if err := s.wb.opc.AddPart(scPart, xlsxCTSlicerCache, xlsxBuildSlicerCacheXML(sl, slID, cacheID, sharedItems, pivotTabIDs, tableID, tableColID)); err != nil {
			return s.fail(err)
		}
		s.wb.slicerCacheTargets = append(s.wb.slicerCacheTargets, fmt.Sprintf("slicerCaches/slicerCache%d.xml", slID))
	}
	for i, tl := range timelines {
		tlID := s.wb.nextTimelineID
		s.wb.nextTimelineID++
		tlPart := fmt.Sprintf("xl/timelines/timeline%d.xml", tlID)
		tcPart := fmt.Sprintf("xl/timelineCaches/timelineCache%d.xml", tlID)
		tXML, tcXML := xlsxBuildTimelineParts(tl, tlID)
		if err := s.wb.opc.AddPart(tlPart, xlsxCTTimeline, tXML); err != nil {
			return s.fail(err)
		}
		if err := s.wb.opc.AddPart(tcPart, xlsxCTTimelineCache, tcXML); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, timelineRIDs[i], xlsxRelTimeline, fmt.Sprintf("../timelines/timeline%d.xml", tlID), "")
		s.wb.timelineCacheTargets = append(s.wb.timelineCacheTargets, fmt.Sprintf("timelineCaches/timelineCache%d.xml", tlID))
	}
	for ci, fc := range formControls {
		cpID := s.wb.nextCtrlPropID
		s.wb.nextCtrlPropID++
		cpPart := fmt.Sprintf("xl/ctrlProps/ctrlProp%d.xml", cpID)
		if err := s.wb.opc.AddPart(cpPart, xlsxCTCtrlProp, xlsxBuildCtrlPropXML(fc)); err != nil {
			return s.fail(err)
		}
		s.wb.opc.AddPartRel(s.sheetPart, ctrlPropRIDs[ci], xlsxRelCtrlProp, fmt.Sprintf("../ctrlProps/ctrlProp%d.xml", cpID), "")
	}
	if len(threadedComments) > 0 {
		tcID := s.wb.nextThreadedCommentID
		s.wb.nextThreadedCommentID++
		tcPath := fmt.Sprintf("xl/threadedComments/threadedComment%d.xml", tcID)
		s.wb.opc.AddPartRel(s.sheetPart, threadedRID, xlsxRelThreadedComments, fmt.Sprintf("../threadedComments/threadedComment%d.xml", tcID), "")
		if err := s.wb.opc.AddPart(tcPath, xlsxCTThreadedComments, xlsxBuildThreadedCommentsXML(threadedComments, s.wb.personIDByAuthor)); err != nil {
			return s.fail(err)
		}
	}
	if len(legacyComments) > 0 {
		cmID := s.wb.nextCommentID
		s.wb.nextCommentID++
		cmPath := fmt.Sprintf("xl/comments%d.xml", cmID)
		s.wb.opc.AddPartRel(s.sheetPart, commentRID, relTypeComments, fmt.Sprintf("../comments%d.xml", cmID), "")
		if err := s.wb.opc.AddPart(cmPath, xlsxCTComments, xlsxBuildCommentsXML(legacyComments)); err != nil {
			return s.fail(err)
		}
	}
	if len(legacyComments) > 0 || len(formControls) > 0 {
		vmlID := s.wb.nextVMLID
		s.wb.nextVMLID++
		vmlPath := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlID)
		s.wb.opc.AddPartRel(s.sheetPart, vmlRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlID), "")
		s.wb.opc.SetDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
		if err := s.wb.opc.AddPart(vmlPath, "", xlsxBuildVMLWithControls(legacyComments, formControls, ctrlBaseID, nil, nil, nil)); err != nil {
			return s.fail(err)
		}
	}
	return nil
}

// SheetNames 仅从workbook.xml目录返回全部工作表名称列表，不加载任何工作表数据
// 返回: []string 工作表名称列表, error 关闭或格式不匹配错误
func (r *Reader) SheetNames() ([]string, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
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
// 返回: *SheetRows 工作表流式行读取器, error 关闭、格式错误、未找到或打开部件错误
func (r *Reader) OpenSheetRows(sheet string, opts ...SheetRowsOption) (*SheetRows, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	xp, ok := r.provider.(*xlsxProvider)
	if !ok {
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
	if idx < 0 {
		return nil, fmt.Errorf("%w: sheet %q", ErrNotFound, sheet)
	}
	return r.OpenSheetRowsByIndex(idx, opts...)
}

// OpenSheetRowsByIndex 按0基工作表索引打开O(1)常数内存逐行流式读取器（支持可选行跳过、行区间、列投影与原始模式选项）
// 入参: index 工作表0基索引, opts 可选流式行读取配置
// 返回: *SheetRows 工作表流式行读取器, error 关闭、格式错误、索引越界或打开部件错误
func (r *Reader) OpenSheetRowsByIndex(index int, opts ...SheetRowsOption) (*SheetRows, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	xp, ok := r.provider.(*xlsxProvider)
	if !ok {
		return nil, ErrUnsupportedFormat
	}
	if index < 0 || index >= len(xp.sheets) {
		return nil, fmt.Errorf("%w: sheet index %d", ErrOutOfRange, index)
	}
	var cfg xlsxSheetRowsConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&cfg)
		}
	}
	sm := xp.sheets[index]
	if sm.partPath == "" || sm.isChartSheet {
		return &SheetRows{
			xp:            xp,
			partPath:      sm.partPath,
			cfg:           cfg,
			sheetDataDone: true,
			mergesLoaded:  true,
			curRowIdx:     -1,
		}, nil
	}
	var hyperlinks map[xlsxMergeKey]xlsxStreamHyperlink
	var rc io.ReadCloser
	var sc *xmlStreamScanner
	var rawBuf *[]byte
	zf := xp.pkg.files[normalizeOPCPartName(sm.partPath)]
	const maxPreloadBytes = 4 * 1024 * 1024
	preloaded := false
	if !cfg.rawMode && zf != nil && zf.UncompressedSize64 > 0 && zf.UncompressedSize64 <= maxPreloadBytes {
		prc, perr := xp.pkg.openPart(sm.partPath)
		if perr != nil {
			return nil, perr
		}
		initCap := int(zf.UncompressedSize64)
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
			xlsxStreamSheetBufPool.Put(bp)
			return nil, rerr
		}
		if overflow {
			xlsxStreamSheetBufPool.Put(bp)
		} else {
			raw := *bp
			rawBuf = bp
			hlRels, _ := xp.pkg.relsByType(sm.partPath, relTypeHyperlink)
			var relMap map[string]opcRel
			if len(hlRels) > 0 {
				relMap = make(map[string]opcRel, len(hlRels))
				for _, rel := range hlRels {
					relMap[rel.ID] = rel
				}
			}
			hyperlinks = xlsxStreamParseHyperlinksBytes(raw, relMap)
			sc = newXMLStreamScanner(bytes.NewReader(raw))
			preloaded = true
		}
	}
	if !preloaded {
		if !cfg.rawMode {
			hlRels, _ := xp.pkg.relsByType(sm.partPath, relTypeHyperlink)
			if hrc, herr := xp.pkg.openPart(sm.partPath); herr == nil {
				var relMap map[string]opcRel
				if len(hlRels) > 0 {
					relMap = make(map[string]opcRel, len(hlRels))
					for _, rel := range hlRels {
						relMap[rel.ID] = rel
					}
				}
				hyperlinks = xlsxStreamScanHyperlinksFromReader(hrc, relMap)
				_ = hrc.Close()
			}
		}
		var err error
		rc, err = xp.pkg.openPart(sm.partPath)
		if err != nil {
			return nil, err
		}
		sc = newXMLStreamScanner(rc)
	}
	var styles *xlsxStyles
	var pal *[64][3]uint8
	if !cfg.rawMode {
		styles = xp.loadStyles()
		if styles != nil {
			pal = &styles.palette
		}
	}
	_, hasMetaRel := xp.pkg.firstRelByType(xp.wbPath, xlsxRelMetadata)
	hasMeta := xp.pkg.hasPart("xl/metadata.xml") || hasMetaRel
	_, hasWPSRel := xp.pkg.firstRelByType(xp.wbPath, xlsxRelWPSCellImages)
	hasWPSImages := xp.pkg.hasPart("xl/cellimages.xml") || hasWPSRel
	hasCheckboxes := styles != nil && len(styles.checkboxXfIDs) > 0
	return &SheetRows{
		xp:            xp,
		partPath:      sm.partPath,
		cfg:           cfg,
		rc:            rc,
		sc:            sc,
		rawBuf:        rawBuf,
		styles:        styles,
		pal:           pal,
		hasMeta:       hasMeta,
		hasCheckboxes: hasCheckboxes,
		hasWPSImages:  hasWPSImages,
		hyperlinks:    hyperlinks,
		sharedMasters: make(map[int]xlsxSharedFormulaMaster),
		curRowIdx:     -1,
	}, nil
}

// ensureSharedStrings 仅在真正遇到共享字符串单元格时按需流式读取sharedStrings.xml，超阈值自动落盘防OOM并在Close时清理
// 返回: error 解析或刷盘共享字符串错误
func (sr *SheetRows) ensureSharedStrings() error {
	if sr.ssLoaded {
		return nil
	}
	sr.ssLoaded = true
	ssPath := "xl/sharedStrings.xml"
	if r, ok := sr.xp.pkg.firstRelByType(sr.xp.wbPath, relTypeSharedStrings); ok {
		ssPath = sr.xp.pkg.resolveTarget(sr.xp.wbPath, r.Target)
	}
	rc, err := sr.xp.pkg.openPart(ssPath)
	if err != nil {
		return nil
	}
	defer func() {
		_ = rc.Close()
	}()
	sst, perr := xlsxStreamParseSharedStringsStore(rc, sr.xp.theme, sr.pal)
	if perr != nil {
		return perr
	}
	sr.sst = sst
	return nil
}

// lookupColStyle 按0基列号查找<cols>区间配置的默认样式索引
// 入参: col 零基列号
// 返回: int 列默认样式索引
func (sr *SheetRows) lookupColStyle(col int) int {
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
func (sr *SheetRows) parseStreamRowCells(rowIdx, rowStyleIdx int) error {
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
				cellRow, cellCol := rowIdx, curCol+1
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
				if len(refBytes) > 0 {
					if pr, pc, pok := xlsxParseCellRefBytes(refBytes); pok {
						cellRow, cellCol = pr, pc
					}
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
					cTypeCode = 'S'
				} else if len(cTypeBytes) == 9 && string(cTypeBytes) == "inlineStr" {
					cTypeCode = 'I'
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
				var rawVal, formula, fType, fRef, inlineStr, inlinePhonetic string
				var rawInt int64
				var rawFloat float64
				hasRawInt := false
				hasRawFloat := false
				rawBool := false
				var inlineRuns []CellRichRun
				fSI := -1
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
											}
										case 3:
											if an[0] == 'r' && an[1] == 'e' && an[2] == 'f' {
												fRef = decodeXMLText(fAttrs[i].value)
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
				cell.FormulaSharedIdx = fSI
				cell.hasCachedValue = hasCachedVal
				if cmIdx > 0 {
					if !sr.metaLoaded && sr.xp != nil {
						sr.metaLoaded = true
						sr.metaInfo = sr.xp.loadMetadata()
					}
					if sr.metaInfo != nil && sr.metaInfo.dynamicArrayCM[cmIdx] {
						cell.DynamicArray = true
						if fRef != "" {
							cell.SpillRef = fRef
						}
					}
				}
				if vmIdx > 0 && !sr.cfg.rawMode {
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
				if sr.hasWPSImages && cell.Image == nil && formula != "" && !sr.cfg.rawMode {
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
				if st != nil {
					cell.Style = st
				}
				numFmtCode := ""
				if st != nil {
					numFmtCode = st.NumFmt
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
				case 'I':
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
				case 'S':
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
				if cellCol >= 0 && cellCol <= xlsxMaxColIdx {
					need := cellCol + 1
					if need > len(sr.curCells) {
						if need <= cap(sr.curCells) {
							oldLen := len(sr.curCells)
							sr.curCells = sr.curCells[:need]
							clear(sr.curCells[oldLen:need])
						} else {
							newCap := cap(sr.curCells) * 2
							if newCap < need {
								newCap = need
							}
							if newCap < 16 {
								newCap = 16
							}
							grown := make([]Cell, need, newCap)
							copy(grown, sr.curCells)
							sr.curCells = grown
						}
					}
					if !(cell.Type == CellEmpty && cell.Formula == "" && cell.Style == nil && !hasFormulaTag && (sr.curCells[cellCol].Type != CellEmpty || sr.curCells[cellCol].Formula != "" || sr.curCells[cellCol].FormulaType != "")) {
						sr.curCells[cellCol] = cell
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
		if col >= 0 && col < len(sr.curCells) {
			fSI := sr.curCells[col].FormulaSharedIdx
			if master, ok := sr.sharedMasters[fSI]; ok {
				sr.curCells[col].Formula = xlsxShiftFormula(master.formula, rowIdx-master.row, col-master.col)
			}
		}
	}
	return sr.sc.err()
}

// scanSkippedRowSharedMasters 在跳行区间内轻量扫描被跳过的<row>节点，仅提取共享公式主格模板以防后续行从格丢失公式
// 入参: rowIdx 当前被跳过行的零基行号
// 返回: error XML流扫描错误
func (sr *SheetRows) scanSkippedRowSharedMasters(rowIdx int) error {
	curCol := -1
	depth := 1
	for depth > 0 && sr.sc.next() {
		ev := sr.sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sr.sc.isLocal("c") {
				cellRow, cellCol := rowIdx, curCol+1
				if rBytes := xlsxStreamAttrBytes(sr.sc, "r"); len(rBytes) > 0 {
					if pr, pc, pok := xlsxParseCellRefBytes(rBytes); pok {
						cellRow, cellCol = pr, pc
					}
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
func (sr *SheetRows) Next() bool {
	return sr.NextContext(context.Background())
}

// NextContext 在支持Context取消的前提下流式推进至工作表的下一行匹配数据（支持行跳过、行范围截断与行元数据采集）
// 入参: ctx 取消Context，nil时不检查取消
// 返回: bool 是否成功读取到下一行数据
func (sr *SheetRows) NextContext(ctx context.Context) bool {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			if sr != nil {
				sr.err = err
			}
			return false
		}
	}
	if sr == nil || sr.closed || sr.sheetDataDone || sr.err != nil || sr.sc == nil {
		return false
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
						if maxC > xlsxMaxColIdx+1 {
							maxC = xlsxMaxColIdx + 1
						}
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
			if len(rBytes) > 0 {
				if rv, ok := parseIntBytes(rBytes); ok && rv > 0 {
					sr.curRowIdx = int(rv) - 1
				} else {
					sr.curRowIdx++
				}
			} else {
				sr.curRowIdx++
			}
			if sr.cfg.hasRange && sr.cfg.endRow >= 0 && sr.curRowIdx > sr.cfg.endRow {
				sr.sheetDataDone = true
				return false
			}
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
func (sr *SheetRows) drainTailMerges() {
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
func (sr *SheetRows) MergedCells() ([]CellRange, error) {
	if sr == nil || sr.closed {
		return nil, os.ErrClosed
	}
	if !sr.mergesLoaded {
		sr.mergesLoaded = true
		if sr.xp != nil && sr.partPath != "" {
			rc, err := sr.xp.pkg.openPart(sr.partPath)
			if err != nil {
				return nil, err
			}
			merges, perr := xlsxStreamScanMergesFromReader(rc)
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
func (sr *SheetRows) Columns() ([]SheetColumnMeta, error) {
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
			rc, err := sr.xp.pkg.openPart(sr.partPath)
			if err != nil {
				return nil, err
			}
			sc := newXMLStreamScanner(rc)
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
						if maxC > xlsxMaxColIdx+1 {
							maxC = xlsxMaxColIdx + 1
						}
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

// Tables 返回当前流式工作表关联的全部Excel超级表（ListObject）元数据切片（按需读取表部件并缓存）
// 返回: []SheetTable 超级表副本切片, error 关闭或读取错误
func (sr *SheetRows) Tables() ([]SheetTable, error) {
	if sr == nil || sr.closed {
		return nil, os.ErrClosed
	}
	if !sr.tablesLoaded {
		sr.tablesLoaded = true
		if sr.xp != nil && sr.partPath != "" {
			if tRels, err := sr.xp.pkg.relsByType(sr.partPath, relTypeTable); err == nil {
				for _, rel := range tRels {
					target := sr.xp.pkg.resolveTarget(sr.partPath, rel.Target)
					if raw, rerr := sr.xp.pkg.readPart(target); rerr == nil && len(raw) > 0 {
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
		tbl.Columns = append([]string(nil), tbl.Columns...)
		tbl.ColumnDefs = append([]SheetTableColumn(nil), tbl.ColumnDefs...)
		out[i] = tbl
	}
	return out, nil
}

// Comments 返回当前流式工作表关联的全部传统批注与Office 365线程批注切片（按需读取批注部件并缓存）
// 返回: []SheetComment 批注副本切片, error 关闭或读取错误
func (sr *SheetRows) Comments() ([]SheetComment, error) {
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
					if raw, rerr := sr.xp.pkg.readPart(target); rerr == nil && len(raw) > 0 {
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
					if raw, rerr := sr.xp.pkg.readPart(target); rerr == nil && len(raw) > 0 {
						for _, cm := range xlsxParseCommentsXML(raw, sr.xp.theme, pal) {
							if threadedCells[xlsxMergeKey{row: cm.Row, col: cm.Col}] && strings.Contains(cm.Text, "[Threaded comment]") {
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

// SparseCells 返回当前行非空单元格按0基列号索引的稀疏映射
// 返回: map[int]Cell 按0基列号索引的非空单元格映射
func (sr *SheetRows) SparseCells() map[int]Cell {
	if sr == nil || len(sr.curCells) == 0 {
		return nil
	}
	out := make(map[int]Cell)
	for c, cell := range sr.curCells {
		if cell.Type != CellEmpty || cell.Formula != "" || cell.Style != nil || cell.Raw != "" || cell.Text != "" || cell.Image != nil || cell.IsCheckbox || cell.LinkURI != "" || cell.LinkLocation != "" {
			out[c] = cell
		}
	}
	return out
}

// RowIndex 返回当前流式读取行的0基行号
// 返回: int 当前行0基行号，未就绪时为-1
func (sr *SheetRows) RowIndex() int {
	if sr == nil {
		return -1
	}
	return sr.curRowIdx
}

// RowHidden 返回当前流式读取行是否设置了hidden="1"隐藏属性
// 返回: bool 当前行是否隐藏
func (sr *SheetRows) RowHidden() bool {
	if sr == nil {
		return false
	}
	return sr.curRowHidden
}

// RowHeight 返回当前流式读取行的显式行高磅值（未显式设置时返回0）
// 返回: float64 当前行显式行高（单位pt）
func (sr *SheetRows) RowHeight() float64 {
	if sr == nil {
		return 0
	}
	return sr.curRowHeight
}

// RowOutlineLevel 返回当前流式读取行的大纲分组层级（0表示未分组）
// 返回: int 当前行大纲分组层级
func (sr *SheetRows) RowOutlineLevel() int {
	if sr == nil {
		return 0
	}
	return sr.curRowOutline
}

// RowStyle 返回当前流式读取行的默认行样式副本（未设置或原始模式下返回nil）
// 返回: *CellStyle 当前行默认样式指针
func (sr *SheetRows) RowStyle() *CellStyle {
	if sr == nil || sr.curRowStyle == nil {
		return nil
	}
	return sr.curRowStyle.Clone()
}

// Cells 返回当前行按0基列号对齐的单元格副本切片
// 返回: []Cell 按0基列号对齐的单元格副本切片
func (sr *SheetRows) Cells() []Cell {
	if sr == nil || len(sr.curCells) == 0 {
		return nil
	}
	out := make([]Cell, len(sr.curCells))
	copy(out, sr.curCells)
	return out
}

// Values 返回当前行已自动套用NumFmt数字与日期格式化的显示文本切片
// 返回: []string 当前行格式化显示文本切片
func (sr *SheetRows) Values() []string {
	if sr == nil || len(sr.curCells) == 0 {
		return nil
	}
	out := make([]string, len(sr.curCells))
	for i := range sr.curCells {
		out[i] = sr.curCells[i].Text
	}
	return out
}

// Err 返回流式行读取过程中遇到的底层IO或解析错误
// 返回: error 底层读取或解析错误
func (sr *SheetRows) Err() error {
	if sr == nil {
		return nil
	}
	return sr.err
}

// Close 关闭底层工作表部件流并自动清理共享字符串临时磁盘文件与扫描缓冲资源
// 返回: error 关闭部件流或清理临时文件错误
func (sr *SheetRows) Close() error {
	if sr == nil || sr.closed {
		return nil
	}
	sr.closed = true
	var firstErr error
	if sr.sst != nil {
		if err := sr.sst.close(); err != nil {
			firstErr = err
		}
		sr.sst = nil
	}
	sr.curCells = nil
	sr.colStyles = nil
	sr.colsMeta = nil
	sr.tables = nil
	sr.comments = nil
	sr.sharedMasters = nil
	sr.merges = nil
	sr.sc = nil
	if sr.rawBuf != nil {
		xlsxStreamSheetBufPool.Put(sr.rawBuf)
		sr.rawBuf = nil
	}
	if sr.rc != nil {
		if err := sr.rc.Close(); err != nil && firstErr == nil {
			firstErr = err
		}
		sr.rc = nil
	}
	return firstErr
}
