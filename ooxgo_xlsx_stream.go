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
	"encoding/binary"
	"fmt"
	"io"
	"math"
	"os"
	"sort"
	"strconv"
	"strings"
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

// 流式读取sharedStrings内存上限阈值（超出后自动切换至临时磁盘索引文件并在Close时清理）
var (
	xlsxStreamSSMemLimitBytes int64 = 64 * 1024 * 1024
	xlsxStreamSSMemLimitItems       = 250000
)

// SheetStreamOption 配置流式写出工作表的页面设置、冻结窗格、筛选、保护、维度与字符串存储模式
type SheetStreamOption func(*xlsxStreamSheetConfig)

// xlsxStreamSheetConfig 保存单个流式工作表的初始化选项
type xlsxStreamSheetConfig struct {
	pageSetup        *SheetPageSetup
	hasFreeze        bool
	freezeRows       int
	freezeCols       int
	autoFilter       string
	protection       *SheetProtection
	useSharedStrings bool
	dimension        string
}

// SheetStreamCell 描述流式写入单行中的单个单元格数据、公式、预注册样式、富文本与内外超链接
type SheetStreamCell struct {
	Value        any
	Formula      string
	StyleID      int
	RichText     []CellRichRun
	LinkURI      string
	LinkLocation string
	LinkTooltip  string
}

// SheetStreamRowOptions 描述流式写入单行的行高、自定义行高锁定、隐藏、默认样式与分组大纲级别选项
type SheetStreamRowOptions struct {
	HeightPt     float64
	CustomHeight bool
	Hidden       bool
	StyleID      int
	OutlineLevel int
}

// xlsxStreamColSpec 记录流式工作表首行前设置的列宽、样式、隐藏与分组大纲级别区间规格
type xlsxStreamColSpec struct {
	minCol       int
	maxCol       int
	widthChars   float64
	hasWidth     bool
	styleID      int
	hasStyle     bool
	hidden       bool
	hasHidden    bool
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

// xlsxStreamSheetRecord 记录流式工作簿已创建工作表的名称与页面设置供Close写出workbook.xml
type xlsxStreamSheetRecord struct {
	name      string
	pageSetup SheetPageSetup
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

// WorkbookStreamWriter 提供O(1)常数内存的多工作表真流式XLSX写出器（支持流式AES/Standard加密）
type WorkbookStreamWriter struct {
	cfg                  writeConfig
	opc                  *opcStreamWriter
	sink                 *ooxmlStreamSink
	sb                   *xlsxStyleBuilder
	ss                   *xlsxSSBuilder
	date1904             bool
	activeSheet          int
	tabSelectedWritten   bool
	definedNames         []DefinedName
	protection           *WorkbookProtection
	fileSharing          *WorkbookFileSharing
	sheets               []xlsxStreamSheetRecord
	curSheet             *SheetStreamWriter
	dateStyleID          int
	dateTimeStyleID      int
	dateCustomStyleCache map[int64]int
	nextMediaID          int
	nextDrawingID        int
	nextCommentID        int
	nextVMLID            int
	nextTableID          int
	nextChartID          int
	nextChartExID        int
	nextChartStyleID     int
	bytesWritten         int64
	err                  error
	closed               bool
}

// SheetStreamWriter 提供O(1)常数内存的单工作表逐行真流式XML写出器
type SheetStreamWriter struct {
	wb                 *WorkbookStreamWriter
	sheetIdx           int
	sheetPart          string
	cfg                xlsxStreamSheetConfig
	pageSetup          SheetPageSetup
	dimension          string
	bw                 *bufio.Writer
	rowBuf             []byte
	headerWritten      bool
	flushed            bool
	closed             bool
	lastRow            int
	cols               []xlsxStreamColSpec
	merges             []CellRange
	dataValidations    []DataValidation
	conditionalFormats []ConditionalFormatting
	tables             []SheetTable
	charts             []SheetChart
	rowBreaks          []SheetPageBreak
	colBreaks          []SheetPageBreak
	hyperlinks         []xlsxStreamHyperlink
	images             []SheetImage
	comments           []SheetComment
	nextRID            int
	err                error
}

// SheetRows 提供O(1)常数内存的单工作表逐行真流式XLSX读取器
type SheetRows struct {
	xp            *xlsxProvider
	partPath      string
	rc            io.ReadCloser
	sc            *xmlStreamScanner
	styles        *xlsxStyles
	pal           *[64][3]uint8
	sst           *xlsxStreamSST
	ssLoaded      bool
	colStyles     []xlsxStreamColStyleRange
	sharedMasters map[int]xlsxSharedFormulaMaster
	merges        []CellRange
	mergesLoaded  bool
	inSheetData   bool
	sheetDataDone bool
	curRowIdx     int
	curCells      []Cell
	err           error
	closed        bool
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
		cfg:                  cfg,
		opc:                  opc,
		sink:                 sink,
		sb:                   xlsxNewStyleBuilder("", "", 0),
		dateStyleID:          -1,
		dateTimeStyleID:      -1,
		dateCustomStyleCache: make(map[int64]int),
		nextMediaID:          1,
		nextDrawingID:        1,
		nextCommentID:        1,
		nextVMLID:            1,
		nextTableID:          1,
		nextChartID:          1,
		nextChartExID:        1,
		nextChartStyleID:     1,
	}, nil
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
	return xlsxSharedStringItem{text: text, runs: runs}, true
}

// xlsxEstimateSSTItemBytes 估算单条共享字符串在堆内存中占用的字节数
// 入参: it 共享字符串条目
// 返回: int64 估算的堆内存字节数
func xlsxEstimateSSTItemBytes(it xlsxSharedStringItem) int64 {
	sz := int64(32 + len(it.text))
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

// xlsxStreamAppendInlineStringXML 向流式缓冲区追加<is><t>...</t></is>内联字符串节点
// 入参: buf 目标字节缓冲, s 待写出纯文本
// 返回: []byte 追加内联字符串XML后的字节切片
func xlsxStreamAppendInlineStringXML(buf []byte, s string) []byte {
	enc := encodeXString(s)
	buf = append(buf, `<is><t`...)
	if len(enc) > 0 && (enc[0] == ' ' || enc[len(enc)-1] == ' ' || strings.ContainsAny(enc, "\r\n\t")) {
		buf = append(buf, ` xml:space="preserve"`...)
	}
	buf = append(buf, '>')
	buf = appendXMLEscaped(buf, enc)
	return append(buf, `</t></is>`...)
}

// xlsxStreamAppendPageTailXML 将工作表尾部打印选项、页边距、页面设置与页眉页脚节点追加至缓冲区
// 入参: buf 目标字节缓冲, ps 工作表页面设置, useFit 是否启用适应页面缩放
// 返回: []byte 追加尾部页面配置XML后的字节切片
func xlsxStreamAppendPageTailXML(buf []byte, ps SheetPageSetup, useFit bool) []byte {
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
			if prev.maxCol+1 == seg.minCol && prev.hasWidth == seg.hasWidth && prev.widthChars == seg.widthChars && prev.hasStyle == seg.hasStyle && prev.styleID == seg.styleID && prev.hidden == seg.hidden && prev.outlineLevel == seg.outlineLevel {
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

// xlsxStreamCellHasContent 判断流式单元格是否包含需要写出的数据、公式、样式、富文本或超链接
// 入参: c 待判定流式单元格指针
// 返回: bool 是否需要写出该单元格
func xlsxStreamCellHasContent(c *SheetStreamCell) bool {
	if c.Formula != "" || c.StyleID > 0 || len(c.RichText) > 0 || c.LinkURI != "" || c.LinkLocation != "" {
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

// xlsxStreamScanRichStringBlock 流式扫描<si>或<is>容器内的纯文本与多段富文本片段并跳过<rPh>注音
// 入参: sc 流式XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: string 拼接后的纯文本, []CellRichRun 富文本片段切片
func xlsxStreamScanRichStringBlock(sc *xmlStreamScanner, theme *themeData, pal *[64][3]uint8) (string, []CellRichRun) {
	if sc.event() != xmlStart {
		return "", nil
	}
	var sb strings.Builder
	var runText strings.Builder
	var runs []CellRichRun
	var curRun CellRichRun
	inRun := false
	hasRunTag := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.event() {
		case xmlStart, xmlSelfClose:
			switch string(sc.localName()) {
			case "rPh":
				if sc.event() == xmlStart {
					_ = sc.skipElement()
				}
				continue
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
					sb.WriteString(txt)
					if inRun {
						runText.WriteString(txt)
					}
					continue
				}
			}
			if sc.event() == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 && inRun {
				curRun.Text = runText.String()
				runs = append(runs, curRun)
				inRun = false
			}
		}
	}
	if !hasRunTag {
		runs = nil
	}
	return sb.String(), runs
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
				txt, runs := xlsxStreamScanRichStringBlock(sc, theme, pal)
				it = xlsxSharedStringItem{text: txt, runs: runs}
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

// NewStyle 预注册CellStyle并返回可复用的cellXfs样式索引，实现百万行零重复样式哈希
// 入参: style 单元格样式定义
// 返回: int 预注册的cellXfs样式索引
func (w *WorkbookStreamWriter) NewStyle(style *CellStyle) int {
	if w == nil || w.closed || style == nil {
		return 0
	}
	return w.sb.addStyle(style)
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
}

// AddDefinedName 向流式工作簿追加命名常量或命名区域定义
// 入参: dn 命名常量或命名区域定义
func (w *WorkbookStreamWriter) AddDefinedName(dn DefinedName) {
	if w == nil || w.closed || strings.TrimSpace(dn.Name) == "" {
		return
	}
	w.definedNames = append(w.definedNames, dn)
}

// SetProtection 设置流式工作簿结构与窗口保护配置（明文Password自动派生SHA-512保护哈希）
// 入参: prot 工作簿保护配置
func (w *WorkbookStreamWriter) SetProtection(prot WorkbookProtection) {
	if w == nil || w.closed {
		return
	}
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	cp.Hash = xlsxResolveProtectionHash(cp.Password, xlsxCloneProtectionHash(prot.Hash))
	w.protection = &cp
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

// ensureDateStyleID 在保留自定义样式属性前提下为非日期格式样式自动附加日期数字格式并缓存复用
// 入参: styleID 原样式索引, withTime 是否包含时分秒部分
// 返回: int 包含有效日期数字格式的样式索引
func (w *WorkbookStreamWriter) ensureDateStyleID(styleID int, withTime bool) int {
	if styleID <= 0 || styleID >= len(w.sb.xfs) {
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
		return styleID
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

// addSharedString 惰性初始化共享字符串构建器并登记去重纯文本条目
// 入参: s 待登记纯文本
// 返回: int 共享字符串零基索引
func (w *WorkbookStreamWriter) addSharedString(s string) int {
	if w.ss == nil {
		w.ss = xlsxNewSSBuilder()
	}
	return w.ss.add(s)
}

// addSharedRich 惰性初始化共享字符串构建器并登记去重富文本片段条目
// 入参: runs 待登记富文本片段切片
// 返回: int 共享字符串零基索引
func (w *WorkbookStreamWriter) addSharedRich(runs []CellRichRun) int {
	if w.ss == nil {
		w.ss = xlsxNewSSBuilder()
	}
	return w.ss.addRich(runs)
}

// NewSheet 自动封闭前一张流式工作表并开启新的工作表流式写出器
// 入参: name 新工作表名称, opts 流式工作表配置选项
// 返回: *SheetStreamWriter 工作表流式写出器, error 关闭、刷写或创建部件错误
func (w *WorkbookStreamWriter) NewSheet(name string, opts ...SheetStreamOption) (*SheetStreamWriter, error) {
	if w == nil || w.closed {
		return nil, os.ErrClosed
	}
	if w.err != nil {
		return nil, w.err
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
	sheetPart := fmt.Sprintf("xl/worksheets/sheet%d.xml", idx+1)
	pw, err := w.opc.CreatePart(sheetPart, xlsxCTWorksheet)
	if err != nil {
		w.err = err
		return nil, err
	}
	w.opc.AddPartRel("xl/workbook.xml", fmt.Sprintf("rId%d", idx+1), xlsxRelWorksheet, fmt.Sprintf("worksheets/sheet%d.xml", idx+1), "")
	w.sheets = append(w.sheets, xlsxStreamSheetRecord{name: safeName, pageSetup: ps})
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

// Close 封闭活跃工作表，写出workbook.xml、styles.xml、可选sharedStrings.xml与theme1.xml；若此前已出错则拒绝封口残缺包
// 返回: error 写出、封装或关闭错误
func (w *WorkbookStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带Context封闭活跃工作表、写出工作簿部件并完成流式加密收尾（取消时中止并零残留清理）
// 入参: ctx 取消Context，nil采用Background
// 返回: error 取消、写出或流式加密收尾错误
func (w *WorkbookStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil || w.closed {
		return nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	abort := func(err error) error {
		w.err = err
		w.closed = true
		if w.sink != nil {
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
	if len(w.sheets) == 0 {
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
	metaSheets := make([]*Sheet, len(w.sheets))
	names := make([]string, len(w.sheets))
	for i, sr := range w.sheets {
		metaSheets[i] = &Sheet{Name: sr.name, PageSetup: sr.pageSetup}
		names[i] = sr.name
	}
	activeSheet := w.activeSheet
	if activeSheet < 0 || activeSheet >= len(w.sheets) {
		activeSheet = 0
	}
	nextRID := len(w.sheets) + 1
	w.opc.AddPartRel("xl/workbook.xml", fmt.Sprintf("rId%d", nextRID), xlsxRelStyles, "styles.xml", "")
	nextRID++
	hasSS := w.ss != nil && len(w.ss.items) > 0
	if hasSS {
		w.opc.AddPartRel("xl/workbook.xml", fmt.Sprintf("rId%d", nextRID), xlsxRelSharedStrings, "sharedStrings.xml", "")
		nextRID++
	}
	w.opc.AddPartRel("xl/workbook.xml", fmt.Sprintf("rId%d", nextRID), relTypeTheme, "theme/theme1.xml", "")
	if err := w.opc.AddPart("xl/workbook.xml", ctExcelMain, xlsxBuildWorkbookXML(metaSheets, names, w.definedNames, w.date1904, activeSheet, w.protection, w.fileSharing)); err != nil {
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
		if err := w.opc.AddPart("xl/sharedStrings.xml", xlsxCTSharedStrings, w.ss.buildXML()); err != nil {
			return abort(err)
		}
	}
	if err := w.opc.AddPart("xl/theme/theme1.xml", xlsxCTTheme, []byte(xlsxDefaultTheme1XML)); err != nil {
		return abort(err)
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

// Abort 中止流式工作簿写出并释放临时加密文件与内部缓冲，绝不封口且已Close后为空操作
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
		w.sink.Abort()
	}
	w.ss = nil
	w.sb = nil
}

// BytesWritten 返回流式工作簿Close完成后实际写入底层目标流的精确字节数
// 返回: int64 已写入底层目标流的字节数
func (w *WorkbookStreamWriter) BytesWritten() int64 {
	if w == nil {
		return 0
	}
	return w.bytesWritten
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("ooxgo: cannot configure columns after writing rows"))
	}
	if startCol < 0 || endCol < startCol || endCol > xlsxMaxColIdx {
		return s.fail(fmt.Errorf("ooxgo: invalid column range %d..%d", startCol, endCol))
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
		return s.fail(fmt.Errorf("ooxgo: negative column width %v", widthChars))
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
		return s.fail(fmt.Errorf("ooxgo: negative column width %v", widthPt))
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
		return s.fail(fmt.Errorf("ooxgo: negative style id %d", styleID))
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

// SetDimension 设置流式工作表的<dimension ref="..."/>元数据引用，必须在写入首行前调用
// 入参: ref 工作表数据维度引用
// 返回: error 状态或已开始写行错误
func (s *SheetStreamWriter) SetDimension(ref string) error {
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if s.headerWritten {
		return s.fail(fmt.Errorf("ooxgo: cannot set dimension after writing rows"))
	}
	s.dimension = strings.TrimSpace(ref)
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
	buf := s.rowBuf[:0]
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<worksheet xmlns="`+xlsxNSMain+`" xmlns:r="`+xlsxNSRels+`">`...)
	if useFit {
		buf = append(buf, `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>`...)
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
	if s.cfg.hasFreeze && (s.cfg.freezeRows > 0 || s.cfg.freezeCols > 0) {
		buf = append(buf, `><pane`...)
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
		buf = append(buf, `" activePane="`+activePane+`" state="frozen"/></sheetView></sheetViews>`...)
	} else {
		buf = append(buf, `/></sheetViews>`...)
	}
	defColWChars := xlsxColWidthPtToChars(xlsxDefaultColWidthPt, 0)
	buf = append(buf, `<sheetFormatPr defaultColWidth="`...)
	buf = append(buf, xlsxFormatFloatTrim(defColWChars, 2)...)
	buf = append(buf, `" defaultRowHeight="`...)
	buf = append(buf, xlsxFormatFloatTrim(xlsxDefaultRowHeightPt, 2)...)
	buf = append(buf, `"/>`...)
	buf = xlsxStreamBuildColsXML(buf, s.cols, defColWChars)
	buf = append(buf, `<sheetData>`...)
	s.cols = nil
	s.rowBuf = buf
	_, err := s.bw.Write(buf)
	return s.fail(err)
}

// appendStreamCellXML 将单个流式单元格序列化为<c>节点并追加至行缓冲区
// 入参: buf 目标行缓冲区, row 零基行号, col 零基列号, cell 流式单元格数据, maxStyleID 当前最大有效样式索引指针
// 返回: []byte 追加单元格XML后的字节切片
func (s *SheetStreamWriter) appendStreamCellXML(buf []byte, row, col int, cell *SheetStreamCell, maxStyleID *int) []byte {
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
	styleID := cell.StyleID
	if styleID < 0 || styleID > *maxStyleID {
		styleID = 0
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
	if val == nil && formula == "" && len(cell.RichText) == 0 && styleID == 0 && cell.LinkURI == "" && cell.LinkLocation == "" {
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
	appendFormula := func() {
		if formula != "" {
			buf = append(buf, `<f>`...)
			buf = xlsxAppendXStringXML(buf, xlsxNormalizeExcelFormulaForWrite(formula))
			buf = append(buf, `</f>`...)
		}
	}
	appendStringCell := func(strVal string) {
		if formula != "" {
			buf = append(buf, ` t="str">`...)
			appendFormula()
			buf = append(buf, `<v>`...)
			buf = xlsxAppendXStringXML(buf, strVal)
			buf = append(buf, `</v></c>`...)
			return
		}
		if s.cfg.useSharedStrings {
			ssIdx := s.wb.addSharedString(strVal)
			buf = append(buf, ` t="s"><v>`...)
			buf = strconv.AppendInt(buf, int64(ssIdx), 10)
			buf = append(buf, `</v></c>`...)
			return
		}
		buf = append(buf, ` t="inlineStr">`...)
		buf = xlsxStreamAppendInlineStringXML(buf, strVal)
		buf = append(buf, `</c>`...)
	}
	if len(cell.RichText) > 0 && formula == "" {
		if s.cfg.useSharedStrings {
			ssIdx := s.wb.addSharedRich(cell.RichText)
			buf = append(buf, ` t="s"><v>`...)
			buf = strconv.AppendInt(buf, int64(ssIdx), 10)
			buf = append(buf, `</v></c>`...)
		} else {
			buf = append(buf, ` t="inlineStr"><is>`...)
			buf = xlsxWriteRichRunsXML(buf, cell.RichText)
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
		if formula != "" {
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if row < 0 || row > xlsxMaxRowIdx {
		return s.fail(fmt.Errorf("%w: row index %d", ErrOutOfRange, row))
	}
	if row <= s.lastRow {
		return s.fail(fmt.Errorf("ooxgo: stream row %d must be strictly greater than previous row %d", row, s.lastRow))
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
		if opt.StyleID > 0 {
			ro.StyleID = opt.StyleID
		}
		if opt.OutlineLevel > 0 {
			ro.OutlineLevel = opt.OutlineLevel
		}
	}
	hasRowOpt := ro.HeightPt > 0 || ro.CustomHeight || ro.Hidden || ro.StyleID > 0 || ro.OutlineLevel > 0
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if row < 0 || row > xlsxMaxRowIdx {
		return s.fail(fmt.Errorf("%w: row index %d", ErrOutOfRange, row))
	}
	if row <= s.lastRow {
		return s.fail(fmt.Errorf("ooxgo: stream row %d must be strictly greater than previous row %d", row, s.lastRow))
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
	hasRowOpt := ro.HeightPt > 0 || ro.CustomHeight || ro.Hidden || ro.StyleID > 0 || ro.OutlineLevel > 0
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if len(img.Data) == 0 {
		return s.fail(fmt.Errorf("%w: image data", ErrNilArgument))
	}
	cp := img
	cp.Data = append([]byte(nil), img.Data...)
	s.images = append(s.images, cp)
	return nil
}

// AddComment 登记流式工作表单元格批注，将在工作表Flush时自动写出comments与VML部件
// 入参: c 单元格批注定义
// 返回: error 状态或坐标越界错误
func (s *SheetStreamWriter) AddComment(c SheetComment) error {
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
	}
	if c.Row < 0 || c.Col < 0 || c.Row > xlsxMaxRowIdx || c.Col > xlsxMaxColIdx {
		return s.fail(fmt.Errorf("%w: comment coords (%d,%d)", ErrOutOfRange, c.Row, c.Col))
	}
	c.RichText = xlsxCloneRichRuns(c.RichText)
	for i := range s.comments {
		if s.comments[i].Row == c.Row && s.comments[i].Col == c.Col {
			s.comments[i] = c
			return nil
		}
	}
	s.comments = append(s.comments, c)
	return nil
}

// AppendRow 自动自增行号并流式写入下一行单元格
// 入参: cells 该行单元格切片, opts 行级样式与高度选项
// 返回: error 状态、行号越界或写入错误
func (s *SheetStreamWriter) AppendRow(cells []SheetStreamCell, opts ...SheetStreamRowOptions) error {
	if s == nil {
		return os.ErrClosed
	}
	return s.WriteRow(s.lastRow+1, cells, opts...)
}

// MergeCells 登记0基闭区间合并单元格，将在工作表Flush时写入<mergeCells>（完全相同幂等跳过，部分重叠返回错误）
// 入参: startRow 起始0基行号, startCol 起始0基列号, endRow 结束0基行号, endCol 结束0基列号
// 返回: error 状态、坐标越界或区域重叠冲突错误
func (s *SheetStreamWriter) MergeCells(startRow, startCol, endRow, endCol int) error {
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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
			return s.fail(fmt.Errorf("ooxgo: merge range %s overlaps existing merge range %s", xlsxFormatRangeRef(m), xlsxFormatRangeRef(ex)))
		}
	}
	s.merges = append(s.merges, m)
	return nil
}

// AddDataValidation 登记流式工作表数据验证规则，将在工作表Flush时写出<dataValidations>与跨表x14扩展
// 入参: dv 数据验证规则定义
// 返回: error 状态或无效作用区域错误
func (s *SheetStreamWriter) AddDataValidation(dv DataValidation) error {
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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
	if s == nil || s.closed || s.flushed {
		return os.ErrClosed
	}
	if s.err != nil {
		return s.err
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

// Flush 封闭当前流式工作表的sheetData、保护、筛选、合并、条件格式、数据验证、超链接、页面设置、分页符、绘图图表、批注、超级表与扩展并刷新至底层ZIP流
// 返回: error 写出尾部XML、绘图、图表、超级表或批注部件错误
func (s *SheetStreamWriter) Flush() error {
	if s == nil || s.wb == nil {
		return nil
	}
	if s.flushed {
		return s.err
	}
	s.flushed = true
	s.closed = true
	if s.wb.curSheet == s {
		s.wb.curSheet = nil
	}
	if s.err != nil {
		return s.err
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
	if s.cfg.autoFilter != "" {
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
		buf, x14Bars = xlsxAppendConditionalFormattingsXML(buf, s.conditionalFormats, s.wb.sb)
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
	buf = xlsxStreamAppendPageTailXML(buf, ps, useFit)
	buf = xlsxAppendPageBreaksXML(buf, s.rowBreaks, s.colBreaks)
	drawRID := ""
	if len(s.images) > 0 || len(s.charts) > 0 {
		drawRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<drawing r:id="`+drawRID+`"/>`...)
	}
	vmlRID := ""
	commentRID := ""
	if len(s.comments) > 0 {
		commentRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		vmlRID = "rId" + strconv.Itoa(s.nextRID)
		s.nextRID++
		buf = append(buf, `<legacyDrawing r:id="`+vmlRID+`"/>`...)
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
	buf = xlsxAppendSheetExtLstXML(buf, nil, s.dataValidations, x14Bars)
	buf = append(buf, `</worksheet>`...)
	_, werr := s.bw.Write(buf)
	ferr := s.bw.Flush()
	images := s.images
	charts := s.charts
	comments := s.comments
	tables := s.tables
	s.rowBuf = nil
	s.bw = nil
	s.merges = nil
	s.dataValidations = nil
	s.conditionalFormats = nil
	s.tables = nil
	s.charts = nil
	s.rowBreaks = nil
	s.colBreaks = nil
	s.hyperlinks = nil
	s.images = nil
	s.comments = nil
	if werr != nil {
		return s.fail(werr)
	}
	if ferr != nil {
		return s.fail(ferr)
	}
	if len(images) > 0 || len(charts) > 0 {
		drawID := s.wb.nextDrawingID
		s.wb.nextDrawingID++
		drawPath := fmt.Sprintf("xl/drawings/drawing%d.xml", drawID)
		s.wb.opc.AddPartRel(s.sheetPart, drawRID, xlsxRelDrawing, fmt.Sprintf("../drawings/drawing%d.xml", drawID), "")
		imgRIDs := make([]xlsxDrawImageRIDs, len(images))
		dRelSeq := 1
		for i, img := range images {
			ext, mime := detectMediaExtAndMIME(img.Data, img.Format)
			if ext == "svg" {
				fbID := s.wb.nextMediaID
				s.wb.nextMediaID++
				fbPath := fmt.Sprintf("xl/media/image%d.png", fbID)
				s.wb.opc.SetDefaultContentType("png", mediaMIMETypeByExt("png"))
				if err := s.wb.opc.AddPart(fbPath, "", xlsxFallbackPNG); err != nil {
					return s.fail(err)
				}
				mainRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, mainRID, relTypeImage, fmt.Sprintf("../media/image%d.png", fbID), "")
				svgID := s.wb.nextMediaID
				s.wb.nextMediaID++
				svgPath := fmt.Sprintf("xl/media/image%d.svg", svgID)
				s.wb.opc.SetDefaultContentType("svg", mime)
				if err := s.wb.opc.AddPart(svgPath, "", img.Data); err != nil {
					return s.fail(err)
				}
				svgRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, svgRID, relTypeImage, fmt.Sprintf("../media/image%d.svg", svgID), "")
				imgRIDs[i] = xlsxDrawImageRIDs{mainRID: mainRID, svgRID: svgRID}
			} else {
				mID := s.wb.nextMediaID
				s.wb.nextMediaID++
				mPath := fmt.Sprintf("xl/media/image%d.%s", mID, ext)
				s.wb.opc.SetDefaultContentType(ext, mime)
				if err := s.wb.opc.AddPart(mPath, "", img.Data); err != nil {
					return s.fail(err)
				}
				mRID := "rId" + strconv.Itoa(dRelSeq)
				dRelSeq++
				s.wb.opc.AddPartRel(drawPath, mRID, relTypeImage, fmt.Sprintf("../media/image%d.%s", mID, ext), "")
				imgRIDs[i] = xlsxDrawImageRIDs{mainRID: mRID}
			}
		}
		chartRIDs := make([]string, len(charts))
		chartIsEx := make([]bool, len(charts))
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
		}
		if err := s.wb.opc.AddPart(drawPath, xlsxCTDrawing, xlsxBuildDrawingXML(images, imgRIDs, nil, charts, chartRIDs, chartIsEx)); err != nil {
			return s.fail(err)
		}
	}
	for i, tbl := range tables {
		tID := s.wb.nextTableID
		s.wb.nextTableID++
		tblPart := fmt.Sprintf("xl/tables/table%d.xml", tID)
		s.wb.opc.AddPartRel(s.sheetPart, tableRIDs[i], relTypeTable, fmt.Sprintf("../tables/table%d.xml", tID), "")
		if err := s.wb.opc.AddPart(tblPart, xlsxCTTable, xlsxBuildTableXML(tbl, tID)); err != nil {
			return s.fail(err)
		}
	}
	if len(comments) > 0 {
		cmID := s.wb.nextCommentID
		s.wb.nextCommentID++
		vmlID := s.wb.nextVMLID
		s.wb.nextVMLID++
		cmPath := fmt.Sprintf("xl/comments%d.xml", cmID)
		vmlPath := fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", vmlID)
		s.wb.opc.AddPartRel(s.sheetPart, commentRID, relTypeComments, fmt.Sprintf("../comments%d.xml", cmID), "")
		s.wb.opc.AddPartRel(s.sheetPart, vmlRID, relTypeVMLDrawing, fmt.Sprintf("../drawings/vmlDrawing%d.vml", vmlID), "")
		s.wb.opc.SetDefaultContentType("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
		if err := s.wb.opc.AddPart(cmPath, xlsxCTComments, xlsxBuildCommentsXML(comments)); err != nil {
			return s.fail(err)
		}
		if err := s.wb.opc.AddPart(vmlPath, "", xlsxBuildCommentVML(comments)); err != nil {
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

// OpenSheetRows 按工作表名称打开O(1)常数内存逐行流式读取器
// 入参: sheet 目标工作表名称
// 返回: *SheetRows 工作表流式行读取器, error 关闭、格式错误、未找到或打开部件错误
func (r *Reader) OpenSheetRows(sheet string) (*SheetRows, error) {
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
	return r.OpenSheetRowsByIndex(idx)
}

// OpenSheetRowsByIndex 按0基工作表索引打开O(1)常数内存逐行流式读取器
// 入参: index 工作表0基索引
// 返回: *SheetRows 工作表流式行读取器, error 关闭、格式错误、索引越界或打开部件错误
func (r *Reader) OpenSheetRowsByIndex(index int) (*SheetRows, error) {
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
	sm := xp.sheets[index]
	if sm.partPath == "" || sm.isChartSheet {
		return &SheetRows{
			xp:            xp,
			partPath:      sm.partPath,
			sheetDataDone: true,
			mergesLoaded:  true,
			curRowIdx:     -1,
		}, nil
	}
	rc, err := xp.pkg.openPart(sm.partPath)
	if err != nil {
		return nil, err
	}
	styles := xp.loadStyles()
	var pal *[64][3]uint8
	if styles != nil {
		pal = &styles.palette
	}
	return &SheetRows{
		xp:            xp,
		partPath:      sm.partPath,
		rc:            rc,
		sc:            newXMLStreamScanner(rc),
		styles:        styles,
		pal:           pal,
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
				if refBytes, ok := sr.sc.attr("r"); ok && len(refBytes) > 0 {
					if pr, pc, pok := xlsxParseCellRefBytes(refBytes); pok {
						cellRow, cellCol = pr, pc
					}
				}
				curCol = cellCol
				cTypeBytes, _ := sr.sc.attr("t")
				cTypeCode := byte(0)
				if len(cTypeBytes) == 1 {
					cTypeCode = cTypeBytes[0]
				} else if len(cTypeBytes) == 3 && cTypeBytes[0] == 's' && cTypeBytes[1] == 't' && cTypeBytes[2] == 'r' {
					cTypeCode = 'S'
				} else if len(cTypeBytes) == 9 && string(cTypeBytes) == "inlineStr" {
					cTypeCode = 'I'
				}
				styleIdx := 0
				if sv, ok := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "s")); ok && sv >= 0 {
					styleIdx = int(sv)
				} else if rowStyleIdx > 0 {
					styleIdx = rowStyleIdx
				} else if cs := sr.lookupColStyle(cellCol); cs > 0 {
					styleIdx = cs
				}
				var rawVal, formula, fType, fRef, inlineStr string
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
									fType = sr.sc.attrValue("t")
									fRef = sr.sc.attrValue("ref")
									if siV, ok := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "si")); ok && siV >= 0 {
										fSI = int(siV)
									}
									if cev == xmlStart {
										fRaw, _ := sr.sc.readElementText()
										formula = decodeXString(fRaw)
									}
									continue
								}
							case "is":
								if cDepth == 1 && cev == xmlStart {
									inlineStr, inlineRuns = xlsxStreamScanRichStringBlock(sr.sc, sr.xp.theme, sr.pal)
									continue
								}
							case "rPh":
								if cev == xmlStart {
									_ = sr.sc.skipElement()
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
				st, numFmtID := sr.styles.styleAt(styleIdx)
				var cell Cell
				cell.Formula = formula
				cell.FormulaType = fType
				cell.FormulaRef = fRef
				cell.FormulaSharedIdx = fSI
				cell.hasCachedValue = hasCachedVal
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
				case 'I':
					cell.Type = CellString
					cell.Raw = inlineStr
					cell.Text = inlineStr
					if len(inlineRuns) > 0 {
						cell.RichText = inlineRuns
					} else if numFmtCode != "" {
						fv := xlsxFormatTextValue(inlineStr, numFmtCode, sr.pal)
						cell.Text = fv.text
						cell.NumColor = fv.color
					}
				case 'S':
					decoded := decodeXString(rawVal)
					cell.Type = CellString
					cell.Raw = decoded
					if numFmtCode != "" {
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
					if ser, ok := xlsxParseISODate(rawVal, sr.xp.date1904); ok {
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
							if xlsxIsDateFormat(numFmtID, numFmtCode) {
								cell.Type = CellDate
							} else {
								cell.Type = CellNumber
							}
							res := xlsxFormatNumberFull(fv, numFmtID, numFmtCode, sr.xp.date1904, sr.pal)
							cell.Text = res.text
							cell.NumColor = res.color
						} else {
							decoded := decodeXString(rawVal)
							cell.Type = CellString
							cell.Text = decoded
						}
					} else if inlineStr != "" || len(inlineRuns) > 0 {
						cell.Type = CellString
						cell.Raw = inlineStr
						cell.Text = inlineStr
						if len(inlineRuns) > 0 {
							cell.RichText = inlineRuns
						} else if numFmtCode != "" {
							fv := xlsxFormatTextValue(inlineStr, numFmtCode, sr.pal)
							cell.Text = fv.text
							cell.NumColor = fv.color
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

// Next 流式推进至工作表中的下一行数据，并在</sheetData>后自动采集<mergeCells>供查询
// 返回: bool 是否成功读取到下一行数据
func (sr *SheetRows) Next() bool {
	if sr == nil || sr.closed || sr.sheetDataDone || sr.err != nil || sr.sc == nil {
		return false
	}
	for sr.sc.next() {
		ev := sr.sc.event()
		if !sr.inSheetData {
			if ev == xmlStart || ev == xmlSelfClose {
				switch string(sr.sc.localName()) {
				case "col":
					minC, ok1 := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "min"))
					maxC, ok2 := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "max"))
					cStyle, hasStyle := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "style"))
					if ok1 && ok2 && hasStyle && cStyle > 0 && minC > 0 && maxC >= minC {
						if maxC > xlsxMaxColIdx+1 {
							maxC = xlsxMaxColIdx + 1
						}
						sr.colStyles = append(sr.colStyles, xlsxStreamColStyleRange{
							minCol:  int(minC) - 1,
							maxCol:  int(maxC) - 1,
							styleID: int(cStyle),
						})
					}
				case "sheetData":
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
			if rv, ok := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "r")); ok && rv > 0 {
				sr.curRowIdx = int(rv) - 1
			} else {
				sr.curRowIdx++
			}
			rowStyleIdx := 0
			cfBytes, hasCF := sr.sc.attr("customFormat")
			if !hasCF || xlsxParseBoolBytes(cfBytes) {
				if rs, ok := parseIntBytes(xlsxStreamAttrBytes(sr.sc, "s")); ok && rs > 0 {
					rowStyleIdx = int(rs)
				}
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

// SparseCells 返回当前行非空单元格按0基列号索引的稀疏映射
// 返回: map[int]Cell 按0基列号索引的非空单元格映射
func (sr *SheetRows) SparseCells() map[int]Cell {
	if sr == nil || len(sr.curCells) == 0 {
		return nil
	}
	out := make(map[int]Cell)
	for c, cell := range sr.curCells {
		if cell.Type != CellEmpty || cell.Formula != "" || cell.Style != nil || cell.Raw != "" || cell.Text != "" {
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
	sr.sharedMasters = nil
	sr.merges = nil
	sr.sc = nil
	if sr.rc != nil {
		if err := sr.rc.Close(); err != nil && firstErr == nil {
			firstErr = err
		}
		sr.rc = nil
	}
	return firstErr
}
