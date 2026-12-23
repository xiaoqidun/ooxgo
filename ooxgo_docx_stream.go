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
	"fmt"
	"io"
	"math"
	"os"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// DOCX流式读写固定缓冲尺寸常量
const (
	docxStreamBufSize = 32 * 1024
)

// docxAbortableWriter 统计写入目标流的精确字节数并在流中止后阻断后续写出，防止输出残缺包
type docxAbortableWriter struct {
	w       io.Writer
	n       int64
	aborted bool
}

// WordStreamWriter 提供常数内存的超大DOCX流式写出器，支持明文零拷贝与全算法流式加密
type WordStreamWriter struct {
	abortW             *docxAbortableWriter
	cfg                writeConfig
	sink               *ooxmlStreamSink
	osw                *opcStreamWriter
	bodyFile           *os.File
	bodyMem            *bytes.Buffer
	bodyBuf            *bufio.Writer
	st                 *docxWriterState
	curSec             WordSection
	styles             []WordStyleDef
	protection         *WordProtection
	theme              *Theme
	docVars            map[string]string
	comments           []WordComment
	footnotes          []WordNote
	endnotes           []WordNote
	watermarkOpts      *WordWatermarkOptions
	tocHeadings        []docxTOCHeadingEntry
	usedBookmarks      map[string]bool
	tocBookmarkSeq     int
	estPage            int
	estY               float64
	evenOdd            bool
	gutterTop          bool
	trackRevisions     bool
	updateFieldsOnOpen bool
	bytesWritten       int64
	scratch            bytes.Buffer
	flushedRels        map[string]int
	flushedDefExt      map[string]bool
	closed             bool
	stickyErr          error
}

// WordBlockReader 提供常数内存的DOCX正文块流式迭代器，逐块产出段落、表格与内容控件并追踪分节属性与跨段批注事件
type WordBlockReader struct {
	rc                io.ReadCloser
	sc                *xmlStreamScanner
	parser            *docxParser
	mainPart          string
	cur               WordBlock
	curSec            *WordSection
	secChanged        bool
	pendingSecChanged bool
	hasCur            bool
	done              bool
	err               error
	closed            bool
	inBody            bool
	depth             int
	pending           []WordBlock
}

// NewWordStreamWriter 创建面向任意目标流的DOCX常数内存流式写出器（支持加密、元数据与额外部件选项）
// 入参: w 目标输出流, opts 写出选项列表
// 返回: *WordStreamWriter 流式写出器实例, error 创建或初始化错误
func NewWordStreamWriter(w io.Writer, opts ...WriteOption) (*WordStreamWriter, error) {
	if w == nil {
		return nil, ErrNilArgument
	}
	abortW := &docxAbortableWriter{w: w}
	cfg := applyWriteOptions(opts)
	sink, err := newOOXMLStreamSink(abortW, cfg)
	if err != nil {
		return nil, err
	}
	var bodyFile *os.File
	var bodyMem *bytes.Buffer
	var bodyDst io.Writer
	if tmp, err := createTempFile("", "ooxgo-docx-body-*.xml"); err == nil {
		bodyFile = tmp
		bodyDst = tmp
	} else {
		bodyMem = &bytes.Buffer{}
		bodyDst = bodyMem
	}
	osw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		osw.setCompressionLevel(cfg.compressionLevel)
	}
	bw := bufio.NewWriterSize(bodyDst, docxStreamBufSize)
	if _, err := bw.WriteString(docxXMLHeader + `<w:document` + docxRootXMLNS + `><w:body>`); err != nil {
		if bodyFile != nil {
			name := bodyFile.Name()
			_ = bodyFile.Close()
			_ = os.Remove(name)
		}
		abortW.aborted = true
		sink.Abort()
		return nil, err
	}
	st := &docxWriterState{
		ow:              newOPCWriter(),
		nextDocPrID:     1,
		nextParaID:      0x10000001,
		partRelSeq:      make(map[string]int),
		partRelCache:    make(map[string]string),
		mediaCache:      make(map[string]string),
		copiedSrcParts:  make(map[string]string),
		numByListID:     make(map[int]int),
		hfRIDCache:      make(map[*WordHeaderFooter]string),
		commentReplies:  make(map[int][]int),
		activeComments:  make(map[int]bool),
		activeBookmarks: make(map[string]int),
	}
	return &WordStreamWriter{
		abortW:         abortW,
		cfg:            cfg,
		sink:           sink,
		osw:            osw,
		bodyFile:       bodyFile,
		bodyMem:        bodyMem,
		bodyBuf:        bw,
		st:             st,
		curSec:         docxDefaultSection(),
		usedBookmarks:  make(map[string]bool),
		tocBookmarkSeq: 10001,
		estPage:        1,
		flushedRels:    make(map[string]int),
		flushedDefExt:  make(map[string]bool),
	}, nil
}

// Write 将字节透传写入底层目标流并累计写入字节数，中止状态下拒绝输出
// 入参: p 待写入字节切片
// 返回: int 实际写入字节数, error 写入或中止错误
func (a *docxAbortableWriter) Write(p []byte) (int, error) {
	if a == nil || a.aborted {
		return 0, io.ErrClosedPipe
	}
	n, err := a.w.Write(p)
	a.n += int64(n)
	return n, err
}

// BytesWritten 返回迄今已写入底层目标流的精确总字节数
// 返回: int64 已写入字节总数
func (w *WordStreamWriter) BytesWritten() int64 {
	if w == nil {
		return 0
	}
	n := w.bytesWritten
	if w.abortW != nil && w.abortW.n > n {
		n = w.abortW.n
	}
	return n
}

// SetPageSetup 设置当前活跃节的页面尺寸、边距、方向、多栏、装订线与网格参数
// 入参: sec 页面与分节配置
func (w *WordStreamWriter) SetPageSetup(sec WordSection) {
	if w == nil || w.closed {
		return
	}
	hdr := w.curSec.Header
	ftr := w.curSec.Footer
	fHdr := w.curSec.FirstHeader
	fFtr := w.curSec.FirstFooter
	eHdr := w.curSec.EvenHeader
	eFtr := w.curSec.EvenFooter
	norm := docxNormalizeSection(sec)
	if norm.Header == nil {
		norm.Header = hdr
	}
	if norm.Footer == nil {
		norm.Footer = ftr
	}
	if norm.FirstHeader == nil {
		norm.FirstHeader = fHdr
	}
	if norm.FirstFooter == nil {
		norm.FirstFooter = fFtr
	}
	if norm.EvenHeader == nil {
		norm.EvenHeader = eHdr
	}
	if norm.EvenFooter == nil {
		norm.EvenFooter = eFtr
	}
	if norm.DifferentOddEven || norm.EvenHeader != nil || norm.EvenFooter != nil {
		w.evenOdd = true
	}
	if norm.GutterTop {
		w.gutterTop = true
	}
	w.curSec = norm
}

// SetHeader 设置当前活跃节富块页眉，kind支持""/"default"（常规页）、"first"（首页）与"even"（偶数页），缺省或未知值按"default"处理
// 入参: kind 页眉类型标识, hf 页眉内容指针，nil或空块清空
func (w *WordStreamWriter) SetHeader(kind string, hf *WordHeaderFooter) {
	if w == nil || w.closed {
		return
	}
	var ptr *WordHeaderFooter
	if hf != nil && len(hf.Blocks) > 0 {
		cp := WordHeaderFooter{Blocks: docxCloneBlocks(hf.Blocks)}
		ptr = &cp
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		w.curSec.FirstHeader = ptr
		if ptr != nil {
			w.curSec.DifferentFirst = true
		}
	case "even":
		w.curSec.EvenHeader = ptr
		if ptr != nil {
			w.curSec.DifferentOddEven = true
			w.evenOdd = true
		}
	default:
		w.curSec.Header = ptr
	}
}

// SetFooter 设置当前活跃节富块页脚，kind支持""/"default"（常规页）、"first"（首页）与"even"（偶数页），缺省或未知值按"default"处理
// 入参: kind 页脚类型标识, hf 页脚内容指针，nil或空块清空
func (w *WordStreamWriter) SetFooter(kind string, hf *WordHeaderFooter) {
	if w == nil || w.closed {
		return
	}
	var ptr *WordHeaderFooter
	if hf != nil && len(hf.Blocks) > 0 {
		cp := WordHeaderFooter{Blocks: docxCloneBlocks(hf.Blocks)}
		ptr = &cp
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		w.curSec.FirstFooter = ptr
		if ptr != nil {
			w.curSec.DifferentFirst = true
		}
	case "even":
		w.curSec.EvenFooter = ptr
		if ptr != nil {
			w.curSec.DifferentOddEven = true
			w.evenOdd = true
		}
	default:
		w.curSec.Footer = ptr
	}
}

// SetStyles 批量设置自定义Word样式定义以在关闭流时写出至word/styles.xml
// 入参: styles 自定义样式定义切片
func (w *WordStreamWriter) SetStyles(styles []WordStyleDef) {
	if w == nil || w.closed {
		return
	}
	w.styles = append([]WordStyleDef(nil), styles...)
}

// AddStyle 注册或覆盖单个自定义Word样式定义
// 入参: def 单个自定义样式定义
func (w *WordStreamWriter) AddStyle(def WordStyleDef) {
	if w == nil || w.closed || def.ID == "" {
		return
	}
	for i := range w.styles {
		if w.styles[i].ID == def.ID {
			w.styles[i] = def
			return
		}
	}
	w.styles = append(w.styles, def)
}

// SetLists 批量注册多级自动编号列表定义以在word/numbering.xml中写出
// 入参: lists 多级自动编号列表定义切片
func (w *WordStreamWriter) SetLists(lists []WordListDef) {
	if w == nil || w.closed || w.st == nil {
		return
	}
	w.st.registerWordLists(lists)
}

// AddList 注册单个多级自动编号列表定义以供后续段落通过ListID引用
// 入参: def 单个多级自动编号列表定义
func (w *WordStreamWriter) AddList(def WordListDef) {
	if w == nil || w.closed || w.st == nil {
		return
	}
	w.st.registerWordLists([]WordListDef{def})
}

// SetProtection 设置流式DOCX的文档编辑保护与写保护配置
// 入参: prot 文档保护配置，nil表示清除保护
func (w *WordStreamWriter) SetProtection(prot *WordProtection) {
	if w == nil || w.closed {
		return
	}
	if prot == nil {
		w.protection = nil
		return
	}
	cp := *prot
	cp.Password = bytes.Clone(prot.Password)
	cp.Hash.Hash = bytes.Clone(prot.Hash.Hash)
	cp.Hash.Salt = bytes.Clone(prot.Hash.Salt)
	cp.WriteHash.Hash = bytes.Clone(prot.WriteHash.Hash)
	cp.WriteHash.Salt = bytes.Clone(prot.WriteHash.Salt)
	w.protection = &cp
}

// SetTheme 设置流式DOCX的主题定义，关闭流时写出word/theme/theme1.xml并建立主题关系
// 入参: t 文档主题指针，nil表示不写出主题部件
func (w *WordStreamWriter) SetTheme(t *Theme) {
	if w == nil || w.closed {
		return
	}
	w.theme = docxCloneTheme(t)
}

// SetDocVar 设置单个DOCVARIABLE文档变量并在关闭流时写入word/settings.xml的<w:docVars>
// 入参: name 变量名, val 变量值
func (w *WordStreamWriter) SetDocVar(name, val string) {
	if w == nil || w.closed || name == "" {
		return
	}
	if w.docVars == nil {
		w.docVars = make(map[string]string)
	}
	w.docVars[name] = val
}

// SetDocVars 批量设置DOCVARIABLE文档变量映射表
// 入参: vars 变量名至变量值映射
func (w *WordStreamWriter) SetDocVars(vars map[string]string) {
	if w == nil || w.closed {
		return
	}
	if len(vars) == 0 {
		w.docVars = nil
		return
	}
	w.docVars = make(map[string]string, len(vars))
	for k, v := range vars {
		if k != "" {
			w.docVars[k] = v
		}
	}
}

// SetEvenAndOddHeaders 显式设置word/settings.xml中的<w:evenAndOddHeaders/>奇偶页不同页眉页脚开关
// 入参: enable 是否启用奇偶页不同页眉页脚
func (w *WordStreamWriter) SetEvenAndOddHeaders(enable bool) {
	if w == nil || w.closed {
		return
	}
	w.evenOdd = enable
}

// SetTrackRevisions 显式设置word/settings.xml中的<w:trackRevisions/>修订追踪开关
// 入参: enable 是否开启修订追踪
func (w *WordStreamWriter) SetTrackRevisions(enable bool) {
	if w == nil || w.closed {
		return
	}
	w.trackRevisions = enable
}

// SetWatermark 为当前节及后续所有节页眉背景层设置标准斜向半透明文字水印
// 入参: text 水印文字, color 水印颜色, fontSize 水印字号pt
func (w *WordStreamWriter) SetWatermark(text string, color gfxgo.Color, fontSize float64) {
	if w == nil || w.closed || text == "" {
		return
	}
	w.SetWatermarkWithOptions(WordWatermarkOptions{
		Text:       text,
		Color:      color,
		FontSize:   fontSize,
		FontFamily: "Calibri",
	})
}

// SetWatermarkWithOptions 为当前节及后续所有节页眉背景层设置文字（斜向或水平）或图片水印
// 入参: opts 水印配置项
func (w *WordStreamWriter) SetWatermarkWithOptions(opts WordWatermarkOptions) {
	if w == nil || w.closed {
		return
	}
	if opts.Image == nil && opts.Text == "" {
		w.watermarkOpts = nil
		return
	}
	cp := opts
	if opts.Image != nil {
		cp.Image = docxCloneImage(opts.Image)
	}
	w.watermarkOpts = &cp
}

// applyWatermarkToSection 将已配置的水印挂载到指定节的页眉背景层（幂等去重，不重复叠加）
// 入参: sec 目标节指针
func (w *WordStreamWriter) applyWatermarkToSection(sec *WordSection) {
	if w == nil || w.watermarkOpts == nil || sec == nil {
		return
	}
	tmpDoc := &WordDocument{Sections: []*WordSection{sec}}
	tmpDoc.SetWatermarkWithOptions(*w.watermarkOpts)
}

// AddComment 注册一条流式批注并返回批注ID以供后续段落通过CommentIDs引用
// 入参: author 批注作者, text 批注正文文本
// 返回: int 新分配的批注ID
func (w *WordStreamWriter) AddComment(author, text string) int {
	if w == nil || w.closed {
		return 0
	}
	nextID := 1
	for _, c := range w.comments {
		if c.ID >= nextID {
			nextID = c.ID + 1
		}
	}
	initials := ""
	if author != "" {
		rs := []rune(author)
		initials = string(rs[0])
	}
	w.comments = append(w.comments, WordComment{
		ID:       nextID,
		Author:   author,
		Initials: initials,
		ParaID:   w.st.allocParaID(),
		Blocks: []WordBlock{
			{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}},
			},
		},
	})
	return nextID
}

// ReplyComment 在指定父批注下追加一条Office365现代线程回复批注并返回新批注ID
// 入参: parentID 父批注ID, author 回复作者, text 回复正文文本
// 返回: int 新分配的回复批注ID, error 参数为空或父批注不存在错误
func (w *WordStreamWriter) ReplyComment(parentID int, author, text string) (int, error) {
	if w == nil || w.closed {
		return 0, os.ErrClosed
	}
	if w.stickyErr != nil {
		return 0, w.stickyErr
	}
	parentIdx := -1
	nextID := 1
	for i := range w.comments {
		if w.comments[i].ID == parentID {
			parentIdx = i
		}
		if w.comments[i].ID >= nextID {
			nextID = w.comments[i].ID + 1
		}
	}
	if parentIdx < 0 {
		return 0, w.failWrite(fmt.Errorf("%w: parent comment %d", ErrNotFound, parentID))
	}
	if w.comments[parentIdx].ParaID == "" {
		w.comments[parentIdx].ParaID = w.st.allocParaID()
	}
	initials := ""
	if author != "" {
		rs := []rune(author)
		initials = string(rs[0])
	}
	w.comments = append(w.comments, WordComment{
		ID:           nextID,
		Author:       author,
		Initials:     initials,
		ParaID:       w.st.allocParaID(),
		ParentParaID: w.comments[parentIdx].ParaID,
		Blocks: []WordBlock{
			{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}},
			},
		},
	})
	if w.st != nil {
		if w.st.commentReplies == nil {
			w.st.commentReplies = make(map[int][]int)
		}
		w.st.commentReplies[parentID] = docxAppendUniqueInt(w.st.commentReplies[parentID], nextID)
	}
	return nextID, nil
}

// ResolveComment 更新指定流式批注的解决状态
// 入参: id 批注ID, resolved 是否已解决
// 返回: error 关闭状态或批注不存在错误
func (w *WordStreamWriter) ResolveComment(id int, resolved bool) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	for i := range w.comments {
		if w.comments[i].ID == id {
			if w.comments[i].ParaID == "" && w.st != nil {
				w.comments[i].ParaID = w.st.allocParaID()
			}
			w.comments[i].Done = resolved
			return nil
		}
	}
	return w.failWrite(fmt.Errorf("%w: comment %d", ErrNotFound, id))
}

// AddFootnote 注册一条流式脚注并返回脚注ID以供后续段落Run的FootnoteID引用
// 入参: text 脚注纯文本
// 返回: int 新分配的脚注ID
func (w *WordStreamWriter) AddFootnote(text string) int {
	return w.AddFootnoteBlocks([]WordBlock{
		{
			Kind:      "paragraph",
			Paragraph: &WordParagraph{Runs: []WordRun{{Text: text, FontSize: 9.0}}},
		},
	})
}

// AddFootnoteBlocks 注册一条富块流式脚注并返回脚注ID
// 入参: blocks 脚注块内容切片
// 返回: int 新分配的脚注ID
func (w *WordStreamWriter) AddFootnoteBlocks(blocks []WordBlock) int {
	if w == nil || w.closed {
		return 0
	}
	nextID := 1
	for _, fn := range w.footnotes {
		if fn.ID >= nextID {
			nextID = fn.ID + 1
		}
	}
	w.footnotes = append(w.footnotes, WordNote{ID: nextID, Blocks: docxCloneBlocks(blocks)})
	return nextID
}

// AddEndnote 注册一条流式尾注并返回尾注ID以供后续段落Run的EndnoteID引用
// 入参: text 尾注纯文本
// 返回: int 新分配的尾注ID
func (w *WordStreamWriter) AddEndnote(text string) int {
	return w.AddEndnoteBlocks([]WordBlock{
		{
			Kind:      "paragraph",
			Paragraph: &WordParagraph{Runs: []WordRun{{Text: text, FontSize: 9.0}}},
		},
	})
}

// AddEndnoteBlocks 注册一条富块流式尾注并返回尾注ID
// 入参: blocks 尾注块内容切片
// 返回: int 新分配的尾注ID
func (w *WordStreamWriter) AddEndnoteBlocks(blocks []WordBlock) int {
	if w == nil || w.closed {
		return 0
	}
	nextID := 1
	for _, en := range w.endnotes {
		if en.ID >= nextID {
			nextID = en.ID + 1
		}
	}
	w.endnotes = append(w.endnotes, WordNote{ID: nextID, Blocks: docxCloneBlocks(blocks)})
	return nextID
}

// WriteSDT 流式序列化并写出单个块级<w:sdt>内容控件，内部媒体即时刷入ZIP流
// 入参: sdt 内容控件定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteSDT(sdt WordSDT) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.st.activeAutoListKey = ""
	w.st.activeAutoListNumID = 0
	w.scratch.Reset()
	w.st.writeBlockSDT(&w.scratch, "word/document.xml", &sdt, "", w.secAvailWidth())
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// WriteTOC 流式写出带完整TOC域包裹的目录内容控件并开启打开时域更新（收录此前流式写入的标题条目）
// 入参: title 目录标题文本, maxLevel 最大收录标题级别，非正数默认3
// 返回: error 写入错误
func (w *WordStreamWriter) WriteTOC(title string, maxLevel int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if maxLevel <= 0 {
		maxLevel = 3
	}
	if maxLevel > 9 {
		maxLevel = 9
	}
	w.updateFieldsOnOpen = true
	var filtered []docxTOCHeadingEntry
	for _, ent := range w.tocHeadings {
		if ent.level >= 1 && ent.level <= maxLevel {
			filtered = append(filtered, ent)
		}
	}
	instr := `TOC \o "1-` + strconv.Itoa(maxLevel) + `" \h \z \u`
	spec := docxParseTOCSwitches(instr, maxLevel)
	tocBlocks := docxBuildTOCCacheBlocksWithSpec(filtered, title, spec, w.secAvailWidth())
	return w.WriteSDT(WordSDT{
		Tag:       "TOC",
		Alias:     "Table of Contents",
		Type:      "richText",
		Blocks:    tocBlocks,
		isTOC:     true,
		tocTitle:  title,
		tocMaxLvl: maxLevel,
		tocInstr:  instr,
	})
}

// secAvailWidth 返回当前活跃节正文区可用宽度（单位pt）
// 返回: float64 正文区可用宽度，单位pt
func (w *WordStreamWriter) secAvailWidth() float64 {
	return math.Max(72.0, w.curSec.PageWidth-w.curSec.MarginLeft-w.curSec.MarginRight-w.curSec.Gutter)
}

// failWrite 记录流式写出期间的首个致命错误并阻断后续目标流输出
// 入参: err 致命写入错误
// 返回: error 首个记录的粘滞错误
func (w *WordStreamWriter) failWrite(err error) error {
	if err != nil && w.stickyErr == nil {
		w.stickyErr = err
	}
	if w.abortW != nil {
		w.abortW.aborted = true
	}
	return w.stickyErr
}

// flushPendingParts 将最近序列化产生的媒体、图表或页眉页脚部件立即刷入底层OPC流并释放内存引用
// 返回: error 刷写部件错误
func (w *WordStreamWriter) flushPendingParts() error {
	for ext, ct := range w.st.ow.defaults {
		if !w.flushedDefExt[ext] {
			w.osw.SetDefaultContentType(ext, ct)
			w.flushedDefExt[ext] = true
		}
	}
	for _, pt := range w.st.ow.parts {
		if err := w.osw.AddPart(pt.name, pt.contentType, pt.data); err != nil {
			return w.failWrite(err)
		}
	}
	if len(w.st.ow.parts) > 0 {
		w.st.ow.parts = w.st.ow.parts[:0]
		clear(w.st.ow.partIndex)
	}
	for part, rels := range w.st.ow.partRels {
		sent := w.flushedRels[part]
		for i := sent; i < len(rels); i++ {
			rel := rels[i]
			w.osw.AddPartRel(part, rel.ID, rel.Type, rel.Target, rel.TargetMode)
		}
		w.flushedRels[part] = len(rels)
	}
	return nil
}

// WriteParagraph 流式序列化并写出单个段落，内嵌媒体即时哈希去重直写ZIP
// 入参: p 段落定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteParagraph(p WordParagraph) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if p.ListID <= 0 && p.ListLabel == "" {
		w.st.activeAutoListKey = ""
		w.st.activeAutoListNumID = 0
	}
	pageH := math.Max(144.0, w.curSec.PageHeight-w.curSec.MarginTop-w.curSec.MarginBottom)
	if p.PageBreakBefore && w.estY > 0 {
		w.estPage++
		w.estY = 0
	}
	for _, bm := range p.Bookmarks {
		if bm != "" {
			w.usedBookmarks[bm] = true
		}
	}
	if lvl := docxParagraphHeadingLevel(&p); lvl >= 1 && lvl <= 9 {
		txt := strings.TrimSpace(docxParagraphPlainText(&p))
		if txt != "" {
			bmName := ""
			for _, ex := range p.Bookmarks {
				if strings.HasPrefix(ex, "_Toc") {
					bmName = ex
					break
				}
			}
			if bmName == "" && len(p.Bookmarks) > 0 {
				bmName = p.Bookmarks[0]
			}
			if bmName == "" {
				for {
					cand := "_Toc" + strconv.Itoa(w.tocBookmarkSeq)
					w.tocBookmarkSeq++
					if !w.usedBookmarks[cand] {
						w.usedBookmarks[cand] = true
						bmName = cand
						break
					}
				}
				p.Bookmarks = append(p.Bookmarks, bmName)
			}
			w.tocHeadings = append(w.tocHeadings, docxTOCHeadingEntry{
				title:    txt,
				level:    lvl,
				bookmark: bmName,
				page:     max(w.estPage, 1),
			})
		}
	}
	estH := math.Max(16.0, p.SpaceBefore+p.SpaceAfter+15.0)
	if w.estY+estH > pageH {
		w.estPage++
		w.estY = estH
	} else {
		w.estY += estH
	}
	for _, r := range p.Runs {
		if r.PageBreak {
			w.estPage++
			w.estY = 0
		}
	}
	w.scratch.Reset()
	w.st.writeParagraph(&w.scratch, "word/document.xml", &p, "", w.secAvailWidth())
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// WriteHeading 流式写出1至6级标准大纲标题段落
// 入参: level 标题级别，超出范围自动钳制在1至6, text 标题文本
// 返回: error 写入错误
func (w *WordStreamWriter) WriteHeading(level int, text string) error {
	if level < 1 {
		level = 1
	}
	if level > 6 {
		level = 6
	}
	spec := docxWriteHeadingSizes[level]
	clr := rgb8Color(0x2F, 0x54, 0x96)
	if level >= 3 {
		clr = rgb8Color(0x1F, 0x37, 0x63)
	}
	return w.WriteParagraph(WordParagraph{
		StyleID:      "Heading" + strconv.Itoa(level),
		OutlineLevel: level,
		Align:        "left",
		SpaceBefore:  spec[1],
		SpaceAfter:   spec[2],
		KeepNext:     true,
		KeepLines:    true,
		Runs: []WordRun{
			{
				Text:       text,
				FontFamily: "Calibri Light",
				FontSize:   spec[0],
				Bold:       true,
				Color:      clr,
			},
		},
	})
}

// WriteTable 流式序列化并写出单个表格，单元格内媒体即时刷入ZIP释放内存
// 入参: tbl 表格定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteTable(tbl WordTable) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.st.activeAutoListKey = ""
	w.st.activeAutoListNumID = 0
	w.scratch.Reset()
	w.st.writeTable(&w.scratch, "word/document.xml", &tbl, w.secAvailWidth())
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// WriteImage 流式写出内嵌或浮动图像段落（自动探测像素尺寸并经SHA-256去重直写word/media）
// 入参: img 图像对象定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteImage(img WordImage) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	cp := img
	if cp.Format == "" && len(cp.Data) > 0 {
		cp.Format = baseimg.Detect(cp.Data)
	}
	if (cp.Width <= 0 || cp.Height <= 0) && len(cp.Data) > 0 {
		if info, err := baseimg.Probe(cp.Data); err == nil && info.Width > 0 && info.Height > 0 {
			dpiX, dpiY := info.DPIX, info.DPIY
			if dpiX <= 0 {
				dpiX = 96.0
			}
			if dpiY <= 0 {
				dpiY = 96.0
			}
			natW := float64(info.Width) * 72.0 / dpiX
			natH := float64(info.Height) * 72.0 / dpiY
			maxW := w.secAvailWidth()
			if cp.Width <= 0 && cp.Height <= 0 {
				cp.Width, cp.Height = natW, natH
				if cp.Width > maxW {
					scale := maxW / cp.Width
					cp.Width *= scale
					cp.Height *= scale
				}
			} else if cp.Width <= 0 {
				cp.Width = cp.Height * (natW / natH)
			} else {
				cp.Height = cp.Width * (natH / natW)
			}
		}
	}
	if cp.Width <= 0 {
		cp.Width = 72.0
	}
	if cp.Height <= 0 {
		cp.Height = 72.0
	}
	if !cp.Inline && cp.Wrap == "" {
		cp.Inline = true
	}
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{{Image: &cp}},
	})
}

// WriteChart 流式写出经典图表或ChartEx扩展图表段落并即时将图表部件刷入ZIP流
// 入参: chart 图表对象, widthPt 图表宽度，单位pt，非正数默认360, heightPt 图表高度，单位pt，非正数默认220
// 返回: error 写入错误
func (w *WordStreamWriter) WriteChart(chart *Chart, widthPt, heightPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if chart == nil {
		return w.failWrite(ErrNilArgument)
	}
	if widthPt <= 0 {
		widthPt = 360.0
	}
	if heightPt <= 0 {
		heightPt = 220.0
	}
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Chart: &WordChart{
					Chart:  chart,
					Width:  widthPt,
					Height: heightPt,
					Inline: true,
					Alt:    chart.Title,
				},
			},
		},
	})
}

// WritePageBreak 流式写出显式分页符段落
// 返回: error 写入错误
func (w *WordStreamWriter) WritePageBreak() error {
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{{PageBreak: true}},
	})
}

// WriteSectionBreak 结束当前节并写出分节符后切换至下一节页面配置
// 入参: next 下一节页面配置
// 返回: error 写入错误
func (w *WordStreamWriter) WriteSectionBreak(next WordSection) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.curSec.DifferentOddEven || w.curSec.EvenHeader != nil || w.curSec.EvenFooter != nil {
		w.evenOdd = true
	}
	if w.curSec.GutterTop {
		w.gutterTop = true
	}
	w.applyWatermarkToSection(&w.curSec)
	sectXML := w.st.buildSectPrXML("word/document.xml", w.curSec, w.secAvailWidth())
	if _, err := w.bodyBuf.WriteString(`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`); err != nil {
		return w.failWrite(err)
	}
	if _, err := w.bodyBuf.WriteString(sectXML); err != nil {
		return w.failWrite(err)
	}
	if _, err := w.bodyBuf.WriteString(`</w:pPr></w:p>`); err != nil {
		return w.failWrite(err)
	}
	if err := w.flushPendingParts(); err != nil {
		return err
	}
	norm := docxNormalizeSection(next)
	if norm.DifferentOddEven || norm.EvenHeader != nil || norm.EvenFooter != nil {
		w.evenOdd = true
	}
	if norm.GutterTop {
		w.gutterTop = true
	}
	if !strings.EqualFold(norm.SectionType, "continuous") {
		w.estPage++
		w.estY = 0
	}
	w.curSec = norm
	return nil
}

// Abort 中止流式DOCX写出并释放临时正文缓冲文件与加密临时文件，绝不封口且已Close后为空操作
func (w *WordStreamWriter) Abort() {
	if w == nil || w.closed {
		return
	}
	w.closed = true
	if w.stickyErr == nil {
		w.stickyErr = os.ErrClosed
	}
	if w.abortW != nil {
		w.abortW.aborted = true
	}
	if w.osw != nil {
		w.osw.closed = true
	}
	if w.bodyFile != nil {
		tmpName := w.bodyFile.Name()
		_ = w.bodyFile.Close()
		w.bodyFile = nil
		if tmpName != "" {
			_ = os.Remove(tmpName)
		}
	}
	w.bodyMem = nil
	w.bodyBuf = nil
	if w.sink != nil {
		w.sink.Abort()
	}
}

// Close 结束正文流、写出样式/设置/编号部件、流式拷贝document.xml并封闭OPC与加密流
// 返回: error 封包或关闭错误
func (w *WordStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带Context结束正文流、写出部件、流式拷贝document.xml并封闭OPC与加密流（取消时中止并零残留清理）
// 入参: ctx 取消Context，nil采用Background
// 返回: error 封包、关闭或取消错误
func (w *WordStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil || w.closed {
		return nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	w.closed = true
	tmpName := ""
	if w.bodyFile != nil {
		tmpName = w.bodyFile.Name()
	}
	cleanup := func() {
		if w.bodyFile != nil {
			_ = w.bodyFile.Close()
			w.bodyFile = nil
		}
		w.bodyMem = nil
		if tmpName != "" {
			_ = os.Remove(tmpName)
		}
	}
	defer cleanup()
	abortClose := func(err error) error {
		if err != nil && w.stickyErr == nil {
			w.stickyErr = err
		}
		if w.abortW != nil {
			w.abortW.aborted = true
		}
		if w.sink != nil {
			w.sink.Abort()
		}
		return err
	}
	if w.stickyErr != nil {
		return abortClose(w.stickyErr)
	}
	if err := ctx.Err(); err != nil {
		return abortClose(err)
	}
	if w.curSec.DifferentOddEven || w.curSec.EvenHeader != nil || w.curSec.EvenFooter != nil {
		w.evenOdd = true
	}
	if w.curSec.GutterTop {
		w.gutterTop = true
	}
	w.applyWatermarkToSection(&w.curSec)
	sectXML := w.st.buildSectPrXML("word/document.xml", w.curSec, w.secAvailWidth())
	if _, err := w.bodyBuf.WriteString(sectXML); err != nil {
		return abortClose(err)
	}
	if _, err := w.bodyBuf.WriteString(`</w:body></w:document>`); err != nil {
		return abortClose(err)
	}
	if err := w.bodyBuf.Flush(); err != nil {
		return abortClose(err)
	}
	docPart := "word/document.xml"
	if w.theme != nil {
		w.st.writeThemePart(docPart, w.theme)
	}
	w.st.ow.addPart("word/styles.xml", docxCTStyles, docxBuildStylesXMLWithCustom(w.styles, nil, nil))
	w.st.addInternalRel(docPart, docxRelTypeStyles, "styles.xml")
	settingsDoc := &WordDocument{
		Protection:         w.protection,
		DefaultTabStop:     docxDefaultTabStop,
		DocVars:            w.docVars,
		TrackRevisions:     w.trackRevisions,
		UpdateFieldsOnOpen: w.updateFieldsOnOpen,
	}
	w.st.ow.addPart("word/settings.xml", docxCTSettings, docxBuildSettingsXMLDoc(settingsDoc, w.evenOdd, w.gutterTop))
	w.st.addInternalRel(docPart, docxRelTypeSettings, "settings.xml")
	if len(w.footnotes) > 0 {
		w.st.writeNotesPart(docPart, true, w.footnotes, nil, nil, nil, w.secAvailWidth())
	}
	if len(w.endnotes) > 0 {
		w.st.writeNotesPart(docPart, false, w.endnotes, nil, nil, nil, w.secAvailWidth())
	}
	if len(w.comments) > 0 {
		idByPara := make(map[string]int, len(w.comments))
		for _, c := range w.comments {
			pid := strings.ToUpper(strings.TrimSpace(c.ParaID))
			if pid == "" {
				pid = fmt.Sprintf("1000%04X", c.ID&0xFFFF)
			}
			if c.ID >= 0 {
				idByPara[pid] = c.ID
			}
		}
		for _, c := range w.comments {
			ppid := strings.ToUpper(strings.TrimSpace(c.ParentParaID))
			if ppid == "" || c.ID < 0 {
				continue
			}
			if parentID, ok := idByPara[ppid]; ok && parentID != c.ID {
				w.st.commentReplies[parentID] = docxAppendUniqueInt(w.st.commentReplies[parentID], c.ID)
			}
		}
		w.st.writeCommentsPart(docPart, w.comments, w.secAvailWidth())
	}
	if len(w.st.numDefs) > 0 {
		w.st.ow.addPart("word/numbering.xml", docxCTNumbering, w.st.buildNumberingXML())
		w.st.addInternalRel(docPart, docxRelTypeNumbering, "numbering.xml")
	}
	if err := w.flushPendingParts(); err != nil {
		return abortClose(err)
	}
	if err := ctx.Err(); err != nil {
		return abortClose(err)
	}
	props := DocProperties{Application: "ooxgo"}
	if w.cfg.hasProps {
		props = w.cfg.props
		if props.Application == "" {
			props.Application = "ooxgo"
		}
	}
	w.osw.SetProperties(props)
	w.osw.AddRootRel("rId1", relTypeOfficeDocument, "word/document.xml")
	if err := w.osw.ApplyExtra(w.cfg); err != nil {
		return abortClose(err)
	}
	var bodySrc io.Reader
	if w.bodyFile != nil {
		if _, err := w.bodyFile.Seek(0, io.SeekStart); err != nil {
			return abortClose(err)
		}
		bodySrc = w.bodyFile
	} else if w.bodyMem != nil {
		bodySrc = bytes.NewReader(w.bodyMem.Bytes())
	} else {
		bodySrc = bytes.NewReader(nil)
	}
	pw, err := w.osw.CreatePart(docPart, ctWordMain)
	if err != nil {
		return abortClose(err)
	}
	buf := make([]byte, docxStreamBufSize)
	for {
		if err := ctx.Err(); err != nil {
			return abortClose(err)
		}
		nr, rerr := bodySrc.Read(buf)
		if nr > 0 {
			if _, werr := pw.Write(buf[:nr]); werr != nil {
				return abortClose(werr)
			}
		}
		if rerr == io.EOF {
			break
		}
		if rerr != nil {
			return abortClose(rerr)
		}
	}
	if err := w.osw.Close(); err != nil {
		return abortClose(err)
	}
	n, err := w.sink.FinishContext(ctx)
	if err != nil {
		return abortClose(err)
	}
	if n > w.bytesWritten {
		w.bytesWritten = n
	}
	if w.abortW != nil && w.abortW.n > w.bytesWritten {
		w.bytesWritten = w.abortW.n
	}
	return nil
}

// OpenWordBlocks 打开基于流式XML扫描的DOCX正文块迭代器而不一次性全量加载document.xml
// 返回: *WordBlockReader 正文块流式迭代器, error 打开或格式错误
func (r *Reader) OpenWordBlocks() (*WordBlockReader, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	if r.format != FormatDOCX || r.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	mainPart := "word/document.xml"
	if rel, ok := r.pkg.firstRelByType("", relTypeOfficeDocument); ok {
		if target := r.pkg.resolveTarget("", rel.Target); target != "" {
			mainPart = target
		}
	}
	parser := &docxParser{
		pkg:             r.pkg,
		mainPart:        mainPart,
		props:           r.pkg.properties(),
		theme:           builtinDefaultTheme,
		docVars:         make(map[string]string),
		styles:          make(map[string]*docxStyle),
		abstractNums:    make(map[int]*docxAbstractNum),
		nums:            make(map[int]*docxNumDef),
		picBullets:      make(map[int]*WordImage),
		numState:        docxNumState{counters: make(map[int][9]int), started: make(map[int][9]bool)},
		defaultTabStop:  docxDefaultTabStop,
		hfCache:         make(map[string]*WordHeaderFooter),
		styleChainCache: make(map[string][]*docxStyle),
		seqCounters:     make(map[string]int),
		activeBookmarks: make(map[string]string),
		boundBookmarks:  make(map[string]bool),
		bookmarkTexts:   make(map[string]*strings.Builder),
		styleNumMap:     make(map[string][2]int),
	}
	parser.loadTheme()
	parser.loadSettings()
	parser.loadStyles()
	parser.loadNumbering()
	rc, err := r.pkg.openPart(mainPart)
	if err != nil {
		return nil, fmt.Errorf("open word main part %q: %w", mainPart, err)
	}
	sc := newXMLStreamScanner(rc)
	br := &WordBlockReader{
		rc:       rc,
		sc:       sc,
		parser:   parser,
		mainPart: mainPart,
	}
	for sc.next() {
		if sc.event() == xmlStart && sc.isLocal("body") {
			br.inBody = true
			br.depth = 1
			break
		}
	}
	if err := sc.err(); err != nil {
		_ = rc.Close()
		return nil, err
	}
	if !br.inBody {
		br.done = true
	}
	return br, nil
}

// Next 流式推进至下一个正文段落、表格或内容控件块，并同步追踪分节属性变更与跨段批注事件
// 返回: bool 是否成功读取到下一个正文块
func (r *WordBlockReader) Next() bool {
	if r == nil || r.closed || r.done || r.err != nil {
		return false
	}
	r.secChanged = r.pendingSecChanged
	r.pendingSecChanged = false
	if len(r.pending) > 0 {
		r.cur = r.pending[0]
		r.pending = r.pending[1:]
		r.hasCur = true
		return true
	}
	for r.depth > 0 && r.sc.next() {
		ev := r.sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			local := string(r.sc.localName())
			switch local {
			case "p":
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				subSc := newXMLScanner(raw)
				var para *WordParagraph
				var sectBreak *docxSectSpec
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("p") {
						para, sectBreak = r.parser.parseParagraph(subSc, r.mainPart, nil)
						break
					}
					if subSc.kind == xmlSelfClose && subSc.isLocal("p") {
						para = r.parser.emptyParagraph(nil)
						break
					}
				}
				if sectBreak != nil {
					r.curSec = r.parser.buildSection(*sectBreak, nil, r.curSec)
					r.secChanged = true
				}
				if para == nil {
					if sectBreak != nil {
						r.pendingSecChanged = true
					}
					continue
				}
				if sectBreak != nil && len(para.Runs) == 0 && para.ListLabel == "" && para.MathPara == nil && para.LineRule == "exact" && para.LineSpacing <= 1.5 {
					r.pendingSecChanged = true
					continue
				}
				r.cur = WordBlock{Kind: "paragraph", Paragraph: para}
				r.hasCur = true
				return true
			case "tbl":
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				subSc := newXMLScanner(raw)
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("tbl") {
						tbl := r.parser.parseTable(subSc, r.mainPart)
						if tbl != nil {
							r.cur = WordBlock{Kind: "table", Table: tbl}
							r.hasCur = true
							return true
						}
						break
					}
				}
				continue
			case "sdt":
				if ev == xmlSelfClose {
					continue
				}
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				subSc := newXMLScanner(raw)
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("sdt") {
						blks := r.parser.parseSDTBlocks(subSc, r.mainPart, nil)
						if len(blks) > 0 {
							r.cur = blks[0]
							if len(blks) > 1 {
								r.pending = append(r.pending, blks[1:]...)
							}
							r.hasCur = true
							return true
						}
						break
					}
				}
				continue
			case "sectPr":
				if ev == xmlSelfClose {
					spec := r.parser.parseSectPr(newXMLScanner([]byte("<w:sectPr/>")))
					r.curSec = r.parser.buildSection(spec, nil, r.curSec)
					r.secChanged = true
					continue
				}
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				subSc := newXMLScanner(raw)
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("sectPr") {
						spec := r.parser.parseSectPr(subSc)
						r.curSec = r.parser.buildSection(spec, nil, r.curSec)
						r.secChanged = true
						break
					}
				}
				continue
			case "commentRangeStart":
				if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
					r.parser.activeComments = docxAppendUniqueInt(r.parser.activeComments, v)
				}
				if ev == xmlStart {
					r.depth++
				}
				continue
			case "commentRangeEnd":
				if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
					r.parser.activeComments = docxRemoveInt(r.parser.activeComments, v)
				}
				if ev == xmlStart {
					r.depth++
				}
				continue
			case "oMathPara", "oMath":
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				subSc := newXMLScanner(raw)
				for subSc.next() {
					if (subSc.kind == xmlStart || subSc.kind == xmlSelfClose) && (subSc.isLocal("oMathPara") || subSc.isLocal("oMath")) {
						if node := parseOMMLMath(subSc); node != nil {
							para := r.parser.emptyParagraph(nil)
							para.MathPara = &WordMath{
								PlainText: ommlExtractPlainText(node),
								Display:   node.Kind == ommlKindMathPara,
								Align:     node.JC,
								RawXML:    bytes.Clone(raw),
								node:      node,
							}
							r.cur = WordBlock{Kind: "paragraph", Paragraph: para}
							r.hasCur = true
							return true
						}
						break
					}
				}
				continue
			case "sdtContent", "smartTag", "customXml", "ins", "moveTo":
				if ev == xmlStart {
					r.depth++
				}
				continue
			case "del", "moveFrom", "sdtPr", "sdtEndPr":
				if ev == xmlStart {
					if err := r.sc.skipElement(); err != nil {
						r.err = err
						return false
					}
				}
				continue
			case "AlternateContent":
				if ev == xmlStart {
					raw, err := r.sc.captureElementXML()
					if err != nil {
						r.err = err
						return false
					}
					subSc := newXMLScanner(raw)
					for subSc.next() {
						if subSc.kind == xmlStart && subSc.isLocal("AlternateContent") {
							var blks []WordBlock
							docxScanAlternateContent(subSc, func(bSc *xmlScanner) bool {
								got := r.parser.parseContainerBlocks(bSc, r.mainPart, nil)
								if len(got) > 0 {
									blks = append(blks, got...)
									return true
								}
								return false
							})
							if len(blks) > 0 {
								r.cur = blks[0]
								if len(blks) > 1 {
									r.pending = append(r.pending, blks[1:]...)
								}
								r.hasCur = true
								return true
							}
							break
						}
					}
				}
				continue
			case "bookmarkStart":
				id := r.sc.attrValue("id")
				name := r.sc.attrValue("name")
				if name != "" && name != "_GoBack" {
					r.parser.activeBookmarks[id] = name
					r.parser.bookmarks = append(r.parser.bookmarks, WordBookmark{ID: id, Name: name})
				}
				if ev == xmlStart {
					r.depth++
				}
				continue
			case "bookmarkEnd":
				delete(r.parser.activeBookmarks, r.sc.attrValue("id"))
				if ev == xmlStart {
					r.depth++
				}
				continue
			default:
				if ev == xmlStart {
					if err := r.sc.skipElement(); err != nil {
						r.err = err
						return false
					}
				}
			}
		case xmlEnd:
			r.depth--
		}
	}
	if err := r.sc.err(); err != nil {
		r.err = err
	}
	r.done = true
	r.hasCur = false
	return false
}

// Block 返回当前迭代到的正文段落、表格或内容控件块
// 返回: WordBlock 当前正文块
func (r *WordBlockReader) Block() WordBlock {
	if r == nil || !r.hasCur {
		return WordBlock{}
	}
	return r.cur
}

// CurrentSection 返回流式读取最近解析到的分节属性指针（含页面尺寸、边距与页眉页脚）
// 返回: *WordSection 当前分节属性指针，尚未遇到sectPr时返回nil
func (r *WordBlockReader) CurrentSection() *WordSection {
	if r == nil {
		return nil
	}
	return r.curSec
}

// SectionChanged 返回当前步是否触发了新的分节属性更新
// 返回: bool 是否刚解析到新分节属性
func (r *WordBlockReader) SectionChanged() bool {
	if r == nil {
		return false
	}
	return r.secChanged
}

// ActiveCommentIDs 返回流式扫描当前位置仍处于开启状态的跨段落批注ID切片副本
// 返回: []int 活跃批注ID切片
func (r *WordBlockReader) ActiveCommentIDs() []int {
	if r == nil || r.parser == nil || len(r.parser.activeComments) == 0 {
		return nil
	}
	return append([]int(nil), r.parser.activeComments...)
}

// Err 返回流式读取期间遇到的首个底层IO或XML错误
// 返回: error 首个底层IO或XML解析错误
func (r *WordBlockReader) Err() error {
	if r == nil {
		return nil
	}
	return r.err
}

// Close 关闭底层document.xml流并释放相关读句柄
// 返回: error 关闭流错误
func (r *WordBlockReader) Close() error {
	if r == nil || r.closed {
		return nil
	}
	r.closed = true
	r.done = true
	if r.rc != nil {
		err := r.rc.Close()
		r.rc = nil
		return err
	}
	return nil
}
