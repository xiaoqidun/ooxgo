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
	"sort"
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

// docxStreamTOCPlaceholder 记录流式写出的TOC占位注释标记与回填规格
type docxStreamTOCPlaceholder struct {
	marker   string
	title    string
	maxLevel int
	availW   float64
}

// WordStreamWriter 提供常数内存的超大DOCX流式写出器，支持明文零拷贝、模板增量流式追加与全算法流式加密
type WordStreamWriter struct {
	abortW                  *docxAbortableWriter
	cfg                     writeConfig
	sink                    *ooxmlStreamSink
	osw                     *opcStreamWriter
	bodyFile                *os.File
	bodyMem                 *bytes.Buffer
	bodyBuf                 *bufio.Writer
	st                      *docxWriterState
	curSec                  WordSection
	prevSec                 *WordSection
	pendingPara             *WordParagraph
	styles                  []WordStyleDef
	docDefaults             *WordDocDefaults
	latentStyles            *WordLatentStyles
	pageBackground          *ScenePaint
	footnoteProps           *WordNoteProperties
	endnoteProps            *WordNoteProperties
	embeddedFonts           []WordEmbeddedFont
	customXML               []CustomXMLPart
	protection              *WordProtection
	theme                   *Theme
	docVars                 map[string]string
	comments                []WordComment
	footnotes               []WordNote
	endnotes                []WordNote
	watermarkOpts           *WordWatermarkOptions
	tocHeadings             []docxTOCHeadingEntry
	tocPlaceholders         []docxStreamTOCPlaceholder
	usedBookmarks           map[string]bool
	tocBookmarkSeq          int
	estPage                 int
	estY                    float64
	evenOdd                 bool
	gutterTop               bool
	mirrorMargins           bool
	autoHyphenation         bool
	hyphenationZone         float64
	consecutiveHyphenLimit  int
	doNotHyphenateCaps      bool
	characterSpacingControl string
	defaultTabStop          float64
	trackRevisions          bool
	updateFieldsOnOpen      bool
	bytesWritten            int64
	scratch                 bytes.Buffer
	flushedRels             map[string]int
	flushedDefExt           map[string]bool
	writtenParts            map[string]bool
	srcPkg                  *opcPackage
	mainPart                string
	mainCT                  string
	tplTrailingSectPr       []byte
	tplSectPrDirty          bool
	tplSettingsDirty        bool
	tplDocRels              []opcRel
	tplMaxFootnoteID        int
	tplMaxEndnoteID         int
	tplMaxCommentID         int
	protectionSet           bool
	docVarsReplace          bool
	evenOddSet              bool
	gutterTopSet            bool
	trackRevisionsSet       bool
	pageBackgroundSet       bool
	footnotePropsSet        bool
	endnotePropsSet         bool
	mirrorMarginsSet        bool
	autoHyphenationSet      bool
	charSpacingSet          bool
	defaultTabStopSet       bool
	updateFieldsSet         bool
	usedRunes               map[rune]bool
	closed                  bool
	stickyErr               error
}

// docxStreamHFRef 描述模板sectPr中单个页眉或页脚引用标签
type docxStreamHFRef struct {
	isHeader bool
	kind     string
	rid      string
	rawTag   string
}

// WordBlockReader 提供常数内存的DOCX正文块流式迭代器，逐块产出段落、表格与内容控件并追踪分节属性、书签与跨段批注事件
type WordBlockReader struct {
	rc                io.ReadCloser
	sc                *xmlStreamScanner
	parser            *docxParser
	mainPart          string
	cur               WordBlock
	sections          []*WordSection
	secIdx            int
	advanceSecOnNext  bool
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
	prescanBookmarks  []WordBookmark
	stylesLoaded      bool
	stylesCache       []WordStyleDef
	listsLoaded       bool
	listsCache        []WordListDef
	themeLoaded       bool
	themeCache        *Theme
	commentsLoaded    bool
	commentsCache     []WordComment
	footnotesLoaded   bool
	footnotesCache    []WordNote
	endnotesLoaded    bool
	endnotesCache     []WordNote
	customXMLLoaded   bool
	customXMLCache    []CustomXMLPart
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
		writtenParts:   make(map[string]bool),
		mainPart:       "word/document.xml",
		mainCT:         ctWordMain,
	}, nil
}

// NewWordStreamWriterFromReader 基于既有DOCX模板Reader创建模板增量流式写出器，原样保留全部未受管部件并以常数内存向正文尾部追加新块
// 入参: w 目标输出流, src 源DOCX模板Reader（须保持打开直至写出器Close完成）, opts 写出选项列表
// 返回: *WordStreamWriter 模板增量流式写出器实例, error 创建、格式或流式读取错误
func NewWordStreamWriterFromReader(w io.Writer, src *Reader, opts ...WriteOption) (*WordStreamWriter, error) {
	if w == nil || src == nil {
		return nil, ErrNilArgument
	}
	if src.isClosed() {
		return nil, os.ErrClosed
	}
	if src.format != FormatDOCX || src.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	mainPart := "word/document.xml"
	if rel, ok := src.pkg.firstRelByType("", relTypeOfficeDocument); ok {
		if target := src.pkg.resolveTarget("", rel.Target); target != "" {
			mainPart = cleanOPCPartPath(target)
		}
	}
	mainCT := src.pkg.contentType(mainPart)
	if mainCT == "" {
		mainCT = ctWordMain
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
	cleanupFail := func(e error) (*WordStreamWriter, error) {
		if bodyFile != nil {
			name := bodyFile.Name()
			_ = bodyFile.Close()
			_ = os.Remove(name)
		}
		abortW.aborted = true
		sink.Abort()
		return nil, e
	}
	osw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		osw.setCompressionLevel(cfg.compressionLevel)
	}
	bw := bufio.NewWriterSize(bodyDst, docxStreamBufSize)
	rc, err := src.pkg.openPart(mainPart)
	if err != nil {
		return cleanupFail(fmt.Errorf("open template main part %q: %w", mainPart, err))
	}
	trailingSectPr, err := docxStreamCopyTemplateBody(rc, bw)
	_ = rc.Close()
	if err != nil {
		return cleanupFail(err)
	}
	curSec := docxDefaultSection()
	if len(trailingSectPr) > 0 {
		p := &docxParser{pkg: src.pkg, mainPart: mainPart, theme: builtinDefaultTheme}
		subSc := newXMLScanner(trailingSectPr)
		for subSc.next() {
			if (subSc.kind == xmlStart || subSc.kind == xmlSelfClose) && subSc.isLocal("sectPr") {
				sp := p.parseSectPr(subSc)
				curSec = docxNormalizeSection(WordSection{
					PageWidth:          sp.pageWidth,
					PageHeight:         sp.pageHeight,
					Landscape:          sp.landscape,
					MarginTop:          sp.marginTop,
					MarginBottom:       sp.marginBottom,
					MarginLeft:         sp.marginLeft,
					MarginRight:        sp.marginRight,
					HeaderDist:         sp.headerDist,
					FooterDist:         sp.footerDist,
					DifferentFirst:     sp.differentFirst,
					SectionType:        sp.sectionType,
					Gutter:             sp.gutter,
					GutterTop:          sp.gutterTop,
					Columns:            sp.columns,
					PageNumStart:       sp.pageNumStart,
					HasPageNumStart:    sp.hasPageNumStart,
					PageNumFormat:      sp.pageNumFormat,
					PageBorders:        sp.pageBorders,
					DocGrid:            sp.docGrid,
					TextDirection:      sp.textDirection,
					VerticalAlign:      sp.verticalAlign,
					RTL:                sp.bidi,
					FootnoteProperties: sp.footnoteProps,
					EndnoteProperties:  sp.endnoteProps,
					LineNumbers:        sp.lineNumbers,
				})
				break
			}
		}
	}
	maxAbsID, maxNumID := docxStreamScanTemplateNumberingIDs(src.pkg)
	st := &docxWriterState{
		ow:              newOPCWriter(),
		srcPkg:          src.pkg,
		nextDocPrID:     100001,
		nextBookmarkID:  100001,
		nextRevID:       100001,
		nextParaID:      0x20000001,
		baseNumID:       maxNumID,
		baseAbstractID:  maxAbsID + 1,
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
	tplDocRels, _ := src.pkg.partRelsList(mainPart)
	maxRID := 0
	for _, rel := range tplDocRels {
		if n := docxStreamParseTrailingInt(rel.ID); n > maxRID {
			maxRID = n
		}
	}
	st.partRelSeq[cleanOPCPartPath(mainPart)] = maxRID
	for _, auxPart := range []string{"word/footnotes.xml", "word/endnotes.xml", "word/comments.xml", "word/fontTable.xml", "word/numbering.xml"} {
		if auxRels, aerr := src.pkg.partRelsList(auxPart); aerr == nil {
			auxMax := 0
			for _, rel := range auxRels {
				if n := docxStreamParseTrailingInt(rel.ID); n > auxMax {
					auxMax = n
				}
			}
			if auxMax > 0 {
				st.partRelSeq[auxPart] = auxMax
			}
		}
	}
	docxStreamScanTemplateMaxIDs(src.pkg, st)
	tplMaxFN := docxStreamScanTemplateMaxNoteID(src.pkg, "word/footnotes.xml", "footnote")
	tplMaxEN := docxStreamScanTemplateMaxNoteID(src.pkg, "word/endnotes.xml", "endnote")
	tplMaxCM := docxStreamScanTemplateMaxNoteID(src.pkg, "word/comments.xml", "comment")
	return &WordStreamWriter{
		abortW:            abortW,
		cfg:               cfg,
		sink:              sink,
		osw:               osw,
		bodyFile:          bodyFile,
		bodyMem:           bodyMem,
		bodyBuf:           bw,
		st:                st,
		curSec:            curSec,
		usedBookmarks:     make(map[string]bool),
		tocBookmarkSeq:    100001,
		estPage:           1,
		flushedRels:       make(map[string]int),
		flushedDefExt:     make(map[string]bool),
		writtenParts:      make(map[string]bool),
		srcPkg:            src.pkg,
		mainPart:          mainPart,
		mainCT:            mainCT,
		tplTrailingSectPr: trailingSectPr,
		tplDocRels:        tplDocRels,
		tplMaxFootnoteID:  tplMaxFN,
		tplMaxEndnoteID:   tplMaxEN,
		tplMaxCommentID:   tplMaxCM,
	}, nil
}

// docxStreamParseTrailingInt 提取字符串末尾连续十进制数字（用于扫描既有rId与部件文件名最大序号）
// 入参: s 目标字符串
// 返回: int 末尾整数值，无末尾数字返回0
func docxStreamParseTrailingInt(s string) int {
	end := len(s)
	for end > 0 && (s[end-1] < '0' || s[end-1] > '9') {
		end--
	}
	if end == 0 {
		return 0
	}
	start := end
	for start > 0 && s[start-1] >= '0' && s[start-1] <= '9' {
		start--
	}
	v, err := strconv.Atoi(s[start:end])
	if err != nil || v < 0 {
		return 0
	}
	return v
}

// docxStreamScanTemplateMaxIDs 扫描模板OPC包内现有媒体、图表、嵌入、图示、页眉页脚与字体部件最大序号以防追加冲突
// 入参: pkg 模板OPC包, st 流式写出状态指针
func docxStreamScanTemplateMaxIDs(pkg *opcPackage, st *docxWriterState) {
	if pkg == nil || st == nil {
		return
	}
	for _, name := range pkg.partNames() {
		low := strings.ToLower(cleanOPCPartPath(name))
		base := low
		if slash := strings.LastIndexByte(base, '/'); slash >= 0 {
			base = base[slash+1:]
		}
		if dot := strings.LastIndexByte(base, '.'); dot >= 0 {
			base = base[:dot]
		}
		n := docxStreamParseTrailingInt(base)
		switch {
		case strings.HasPrefix(low, "word/media/"):
			if n > st.nextMediaID {
				st.nextMediaID = n
			}
		case strings.HasPrefix(low, "word/charts/"):
			if n > st.nextChartID {
				st.nextChartID = n
			}
		case strings.HasPrefix(low, "word/embeddings/"):
			if n > st.nextEmbedID {
				st.nextEmbedID = n
			}
		case strings.HasPrefix(low, "word/diagrams/"):
			if n > st.nextSmartArtID {
				st.nextSmartArtID = n
			}
		case strings.HasPrefix(low, "word/header"):
			if n > st.nextHeaderID {
				st.nextHeaderID = n
			}
		case strings.HasPrefix(low, "word/footer"):
			if n > st.nextFooterID {
				st.nextFooterID = n
			}
		case strings.HasPrefix(low, "word/fonts/"):
			if n > st.nextFontID {
				st.nextFontID = n
			}
		}
	}
}

// docxStreamScanTemplateNumberingIDs 扫描模板word/numbering.xml中已占用的最大abstractNumId与numId
// 入参: pkg 模板OPC包
// 返回: int 最大abstractNumId, int 最大numId
func docxStreamScanTemplateNumberingIDs(pkg *opcPackage) (int, int) {
	if pkg == nil || !pkg.hasPart("word/numbering.xml") {
		return 0, 0
	}
	data, err := pkg.readPart("word/numbering.xml")
	if err != nil || len(data) == 0 {
		return 0, 0
	}
	maxAbs, maxNum := 0, 0
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("abstractNum") {
			if v, ok := parseIntBytes(attrOrEmpty(sc, "abstractNumId")); ok && int(v) > maxAbs {
				maxAbs = int(v)
			}
		} else if sc.isLocal("num") {
			if v, ok := parseIntBytes(attrOrEmpty(sc, "numId")); ok && int(v) > maxNum {
				maxNum = int(v)
			}
		}
	}
	return maxAbs, maxNum
}

// docxStreamEnsureRootXMLNS 为模板<w:document>开标签补齐追加块所需的标准OOXML命名空间前缀声明
// 入参: openTag 模板原始<w:document ...>开标签字节
// 返回: []byte 补齐缺失命名空间后的开标签字节
func docxStreamEnsureRootXMLNS(openTag []byte) []byte {
	tagStr := string(openTag)
	if !strings.HasSuffix(tagStr, ">") {
		return openTag
	}
	reqNS := [][2]string{
		{"xmlns:w=", docxNSWord},
		{"xmlns:r=", docxNSRel},
		{"xmlns:wp=", docxNSWP},
		{"xmlns:wp14=", docxNSWP14},
		{"xmlns:a=", docxNSDrawing},
		{"xmlns:pic=", docxNSPic},
		{"xmlns:wps=", docxNSWPS},
		{"xmlns:wpg=", docxNSWPG},
		{"xmlns:wpc=", docxNSWPC},
		{"xmlns:c=", docxNSChart},
		{"xmlns:cx=", docxNSCX},
		{"xmlns:dgm=", docxNSDiagram},
		{"xmlns:m=", docxNSMath},
		{"xmlns:mc=", docxNSMC},
		{"xmlns:v=", docxNSVML},
		{"xmlns:o=", docxNSOffice},
		{"xmlns:w10=", docxNSW10},
		{"xmlns:w14=", docxNSW14},
		{"xmlns:w15=", docxNSW15},
		{"xmlns:w16cex=", docxNSW16CEX},
	}
	var add strings.Builder
	for _, pair := range reqNS {
		if !strings.Contains(tagStr, pair[0]) {
			add.WriteByte(' ')
			add.WriteString(pair[0])
			add.WriteByte('"')
			add.WriteString(pair[1])
			add.WriteByte('"')
		}
	}
	if add.Len() == 0 {
		return openTag
	}
	var out bytes.Buffer
	out.Grow(len(openTag) + add.Len())
	if strings.HasSuffix(tagStr, "/>") {
		out.WriteString(tagStr[:len(tagStr)-2])
		out.WriteString(add.String())
		out.WriteString("/>")
	} else {
		out.WriteString(tagStr[:len(tagStr)-1])
		out.WriteString(add.String())
		out.WriteByte('>')
	}
	return out.Bytes()
}

// docxStreamMergeFontTableXML 将新生成的<w:font>节点按名称去重替换或追加合并入模板word/fontTable.xml
// 入参: orig 模板原始fontTable.xml字节, extra 新生成的fontTable.xml字节
// 返回: []byte 合并后的fontTable.xml字节
func docxStreamMergeFontTableXML(orig, extra []byte) []byte {
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	extraFonts := make(map[string]bool)
	var extraBody bytes.Buffer
	esc := newXMLScanner(extra)
	depth := 0
	for esc.next() {
		switch esc.kind {
		case xmlStart:
			if depth == 1 && esc.isLocal("font") {
				nm := strings.ToLower(strings.TrimSpace(esc.attrValue("name")))
				if nm != "" {
					extraFonts[nm] = true
				}
				raw := esc.captureElementXML()
				extraBody.Write(raw)
				continue
			}
			depth++
		case xmlSelfClose:
			if depth == 1 && esc.isLocal("font") {
				nm := strings.ToLower(strings.TrimSpace(esc.attrValue("name")))
				if nm != "" {
					extraFonts[nm] = true
				}
				extraBody.Write(extra[esc.tagStart:esc.pos])
			}
		case xmlEnd:
			depth--
		}
	}
	if extraBody.Len() == 0 {
		return orig
	}
	origExpanded := docxStreamExpandSelfClosingRoot(orig, "fonts")
	type byteSpan struct {
		start int
		end   int
	}
	var removeSpans []byteSpan
	osc := newXMLScanner(origExpanded)
	depth = 0
	for osc.next() {
		switch osc.kind {
		case xmlStart:
			if depth == 1 && osc.isLocal("font") {
				nm := strings.ToLower(strings.TrimSpace(osc.attrValue("name")))
				spStart := osc.tagStart
				osc.skipElement()
				if extraFonts[nm] {
					removeSpans = append(removeSpans, byteSpan{start: spStart, end: osc.pos})
				}
				continue
			}
			depth++
		case xmlSelfClose:
			if depth == 1 && osc.isLocal("font") {
				nm := strings.ToLower(strings.TrimSpace(osc.attrValue("name")))
				if extraFonts[nm] {
					removeSpans = append(removeSpans, byteSpan{start: osc.tagStart, end: osc.pos})
				}
			}
		case xmlEnd:
			depth--
		}
	}
	var cleaned bytes.Buffer
	cleaned.Grow(len(origExpanded) + extraBody.Len() + 64)
	cursor := 0
	for _, sp := range removeSpans {
		if sp.start > cursor && sp.start <= len(origExpanded) {
			cleaned.Write(origExpanded[cursor:sp.start])
		}
		if sp.end > cursor {
			cursor = sp.end
		}
	}
	if cursor < len(origExpanded) {
		cleaned.Write(origExpanded[cursor:])
	}
	base := cleaned.Bytes()
	closeIdx := docxStreamFindClosingTag(base, "fonts")
	if closeIdx < 0 {
		return orig
	}
	head := base[:closeIdx]
	if !bytes.Contains(head, []byte("xmlns:r=")) {
		rsc := newXMLScanner(head)
		for rsc.next() {
			if rsc.kind == xmlStart {
				openEnd := rsc.pos - 1
				if openEnd > 0 && openEnd < len(head) && head[openEnd] == '>' {
					var inj bytes.Buffer
					inj.Grow(len(head) + 64)
					inj.Write(head[:openEnd])
					inj.WriteString(` xmlns:r="`)
					inj.WriteString(docxNSRel)
					inj.WriteByte('"')
					inj.Write(head[openEnd:])
					head = inj.Bytes()
				}
				break
			}
		}
	}
	var out bytes.Buffer
	out.Grow(len(head) + extraBody.Len() + len(base) - closeIdx)
	out.Write(head)
	out.Write(extraBody.Bytes())
	out.Write(base[closeIdx:])
	return out.Bytes()
}

// docxStreamTagLocalName 提取XML原始标签字节的本地元素名及起止自闭合标记
// 入参: tag 完整<...>标签字节
// 返回: string 标签本地名, bool 是否结束标签, bool 是否自闭合标签
func docxStreamTagLocalName(tag []byte) (string, bool, bool) {
	if len(tag) < 3 || tag[0] != '<' || tag[len(tag)-1] != '>' {
		return "", false, false
	}
	if tag[1] == '?' || tag[1] == '!' {
		return "", false, true
	}
	isEnd := tag[1] == '/'
	isSelf := !isEnd && tag[len(tag)-2] == '/'
	i := 1
	if isEnd {
		i = 2
	}
	for i < len(tag)-1 && (tag[i] == ' ' || tag[i] == '\t' || tag[i] == '\r' || tag[i] == '\n') {
		i++
	}
	start := i
	for i < len(tag)-1 && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	name := string(tag[start:i])
	if colon := strings.IndexByte(name, ':'); colon >= 0 {
		name = name[colon+1:]
	}
	return name, isEnd, isSelf
}

// docxStreamCopyTemplateBody 以常数内存逐标签流式拷贝模板document.xml至</w:body>前，并剥离返回末尾直接子元素<w:sectPr>
// 入参: src 模板document.xml可读流, dst 目标缓冲写出器
// 返回: []byte 剥离出的模板末尾<w:sectPr>原始XML字节, error 流读取或写入错误
func docxStreamCopyTemplateBody(src io.Reader, dst *bufio.Writer) ([]byte, error) {
	br := bufio.NewReaderSize(src, docxStreamBufSize)
	if bom, err := br.Peek(3); err == nil && len(bom) == 3 && bom[0] == 0xEF && bom[1] == 0xBB && bom[2] == 0xBF {
		_, _ = br.Discard(3)
	}
	var pendingSectPr bytes.Buffer
	capturingSectPr := false
	sectPrDepth := 0
	inBody := false
	bodyDepth := 0
	rootSeen := false
	writeOut := func(p []byte) error {
		if len(p) == 0 {
			return nil
		}
		if capturingSectPr {
			pendingSectPr.Write(p)
			return nil
		}
		_, err := dst.Write(p)
		return err
	}
	flushPendingSectPr := func() error {
		if pendingSectPr.Len() > 0 {
			if _, err := dst.Write(pendingSectPr.Bytes()); err != nil {
				return err
			}
			pendingSectPr.Reset()
		}
		return nil
	}
	var tagBuf bytes.Buffer
	for {
		chunk, err := br.ReadSlice('<')
		if len(chunk) > 0 {
			hasLT := chunk[len(chunk)-1] == '<'
			textPart := chunk
			if hasLT {
				textPart = chunk[:len(chunk)-1]
			}
			if werr := writeOut(textPart); werr != nil {
				return nil, werr
			}
			if !hasLT {
				if err == bufio.ErrBufferFull {
					continue
				}
				if err == io.EOF {
					break
				}
				return nil, err
			}
			tagBuf.Reset()
			tagBuf.WriteByte('<')
			inQuote := byte(0)
			for {
				b, rerr := br.ReadByte()
				if rerr != nil {
					return nil, rerr
				}
				tagBuf.WriteByte(b)
				if tagBuf.Len() == 4 && bytes.Equal(tagBuf.Bytes(), []byte("<!--")) {
					for {
						cb, cerr := br.ReadByte()
						if cerr != nil {
							return nil, cerr
						}
						tagBuf.WriteByte(cb)
						if tagBuf.Len() >= 7 && bytes.HasSuffix(tagBuf.Bytes(), []byte("-->")) {
							break
						}
					}
					break
				}
				if tagBuf.Len() == 9 && bytes.Equal(tagBuf.Bytes(), []byte("<![CDATA[")) {
					for {
						cb, cerr := br.ReadByte()
						if cerr != nil {
							return nil, cerr
						}
						tagBuf.WriteByte(cb)
						if tagBuf.Len() >= 12 && bytes.HasSuffix(tagBuf.Bytes(), []byte("]]>")) {
							break
						}
					}
					break
				}
				if inQuote != 0 {
					if b == inQuote {
						inQuote = 0
					}
					continue
				}
				if b == '"' || b == '\'' {
					inQuote = b
					continue
				}
				if b == '>' {
					break
				}
			}
			rawTag := tagBuf.Bytes()
			local, isEnd, isSelf := docxStreamTagLocalName(rawTag)
			if !rootSeen && local == "document" && !isEnd {
				rootSeen = true
				enriched := docxStreamEnsureRootXMLNS(rawTag)
				if _, werr := dst.Write(enriched); werr != nil {
					return nil, werr
				}
				continue
			}
			if !inBody {
				if local == "body" && !isEnd {
					inBody = true
					bodyDepth = 1
					if isSelf {
						if _, werr := dst.WriteString(`<w:body>`); werr != nil {
							return nil, werr
						}
						return nil, nil
					}
				}
				if _, werr := dst.Write(rawTag); werr != nil {
					return nil, werr
				}
				continue
			}
			if capturingSectPr {
				pendingSectPr.Write(rawTag)
				if !isSelf {
					if isEnd {
						sectPrDepth--
					} else if local != "" {
						sectPrDepth++
					}
				}
				if sectPrDepth <= 0 {
					capturingSectPr = false
				}
				continue
			}
			if isEnd {
				bodyDepth--
				if bodyDepth <= 0 && local == "body" {
					return bytes.Clone(pendingSectPr.Bytes()), nil
				}
				if _, werr := dst.Write(rawTag); werr != nil {
					return nil, werr
				}
				continue
			}
			if bodyDepth == 1 && local == "sectPr" {
				if werr := flushPendingSectPr(); werr != nil {
					return nil, werr
				}
				pendingSectPr.Write(rawTag)
				if !isSelf {
					capturingSectPr = true
					sectPrDepth = 1
				}
				continue
			}
			if bodyDepth == 1 && local != "" {
				if werr := flushPendingSectPr(); werr != nil {
					return nil, werr
				}
			}
			if !isSelf && local != "" {
				bodyDepth++
			}
			if _, werr := dst.Write(rawTag); werr != nil {
				return nil, werr
			}
		} else {
			if err == io.EOF {
				break
			}
			if err != nil {
				return nil, err
			}
		}
	}
	if !inBody {
		return nil, fmt.Errorf("template document missing <w:body>")
	}
	return bytes.Clone(pendingSectPr.Bytes()), nil
}

// docxStreamMergeNumberingXML 按CT_Numbering Schema顺序将新列表定义合并插入模板word/numbering.xml（abstractNum在首个num前，num在结尾前）
// 入参: orig 模板原始numbering.xml字节, extra 新生成的numbering.xml字节
// 返回: []byte 合并后的numbering.xml字节
func docxStreamMergeNumberingXML(orig, extra []byte) []byte {
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	origExpanded := docxStreamExpandSelfClosingRoot(orig, "numbering")
	closeIdx := docxStreamFindClosingTag(origExpanded, "numbering")
	if closeIdx < 0 {
		return orig
	}
	picBullets, absNums, nums := docxStreamSplitNumberingParts(extra)
	if len(picBullets) == 0 && len(absNums) == 0 && len(nums) == 0 {
		return orig
	}
	firstAbs := docxStreamFindTopElement(origExpanded, "abstractNum")
	firstNum := docxStreamFindTopElement(origExpanded, "num")
	firstCleanup := docxStreamFindTopElement(origExpanded, "numIdMacAtCleanup")
	numIns := closeIdx
	if firstCleanup >= 0 && firstCleanup < numIns {
		numIns = firstCleanup
	}
	absIns := numIns
	if firstNum >= 0 && firstNum < absIns {
		absIns = firstNum
	}
	picIns := absIns
	if firstAbs >= 0 && firstAbs < picIns {
		picIns = firstAbs
	}
	var out bytes.Buffer
	out.Grow(len(origExpanded) + len(picBullets) + len(absNums) + len(nums))
	out.Write(origExpanded[:picIns])
	out.Write(picBullets)
	out.Write(origExpanded[picIns:absIns])
	out.Write(absNums)
	out.Write(origExpanded[absIns:numIns])
	out.Write(nums)
	out.Write(origExpanded[numIns:])
	return out.Bytes()
}

// docxStreamSplitNumberingParts 从numbering.xml中分别提取顶层numPicBullet、abstractNum与num元素片段
// 入参: data numbering.xml原始字节
// 返回: []byte numPicBullet片段, []byte abstractNum片段, []byte num片段
func docxStreamSplitNumberingParts(data []byte) ([]byte, []byte, []byte) {
	var picBuf, absBuf, numBuf bytes.Buffer
	depth := 0
	pos := 0
	for pos < len(data) {
		lt := bytes.IndexByte(data[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(data, tagStart)
		if gt < 0 {
			break
		}
		rawTag := data[tagStart : gt+1]
		local, isEnd, isSelf := docxStreamTagLocalName(rawTag)
		pos = gt + 1
		if local == "" {
			continue
		}
		if isEnd {
			if depth > 0 {
				depth--
			}
			continue
		}
		if depth == 1 && (local == "numPicBullet" || local == "abstractNum" || local == "num") {
			elemEnd := pos
			if !isSelf {
				subDepth := 1
				for pos < len(data) && subDepth > 0 {
					slt := bytes.IndexByte(data[pos:], '<')
					if slt < 0 {
						pos = len(data)
						break
					}
					sStart := pos + slt
					sEnd := docxStreamFindTagEnd(data, sStart)
					if sEnd < 0 {
						pos = len(data)
						break
					}
					sLocal, sIsEnd, sIsSelf := docxStreamTagLocalName(data[sStart : sEnd+1])
					pos = sEnd + 1
					if sLocal == "" || sIsSelf {
						continue
					}
					if sIsEnd {
						subDepth--
					} else {
						subDepth++
					}
				}
				elemEnd = pos
			}
			elem := data[tagStart:elemEnd]
			switch local {
			case "numPicBullet":
				picBuf.Write(elem)
			case "abstractNum":
				absBuf.Write(elem)
			case "num":
				numBuf.Write(elem)
			}
			continue
		}
		if !isSelf {
			depth++
		}
	}
	return picBuf.Bytes(), absBuf.Bytes(), numBuf.Bytes()
}

// docxStreamFindTagEnd 查找从tagStart开始的XML标签结束符'>'索引，正确跳过注释、CDATA与引号
// 入参: data XML字节切片, tagStart '<'所在偏移
// 返回: int '>'所在偏移，未找到返回-1
func docxStreamFindTagEnd(data []byte, tagStart int) int {
	if tagStart < 0 || tagStart >= len(data) || data[tagStart] != '<' {
		return -1
	}
	if tagStart+4 <= len(data) && bytes.Equal(data[tagStart:tagStart+4], []byte("<!--")) {
		if idx := bytes.Index(data[tagStart+4:], []byte("-->")); idx >= 0 {
			return tagStart + 4 + idx + 2
		}
		return -1
	}
	if tagStart+9 <= len(data) && bytes.Equal(data[tagStart:tagStart+9], []byte("<![CDATA[")) {
		if idx := bytes.Index(data[tagStart+9:], []byte("]]>")); idx >= 0 {
			return tagStart + 9 + idx + 2
		}
		return -1
	}
	inQuote := byte(0)
	for i := tagStart + 1; i < len(data); i++ {
		b := data[i]
		if inQuote != 0 {
			if b == inQuote {
				inQuote = 0
			}
			continue
		}
		if b == '"' || b == '\'' {
			inQuote = b
			continue
		}
		if b == '>' {
			return i
		}
	}
	return -1
}

// docxStreamFindTopElement 在XML字节中查找根元素下首个指定本地名的直接子元素起始偏移
// 入参: data XML字节切片, targetLocal 目标子元素本地名
// 返回: int 起始字节偏移，未找到返回-1
func docxStreamFindTopElement(data []byte, targetLocal string) int {
	depth := 0
	pos := 0
	for pos < len(data) {
		lt := bytes.IndexByte(data[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(data, tagStart)
		if gt < 0 {
			break
		}
		local, isEnd, isSelf := docxStreamTagLocalName(data[tagStart : gt+1])
		pos = gt + 1
		if local == "" {
			continue
		}
		if isEnd {
			if depth > 0 {
				depth--
			}
			continue
		}
		if depth == 1 && local == targetLocal {
			return tagStart
		}
		if !isSelf {
			depth++
		}
	}
	return -1
}

// docxStreamFindClosingTag 查找指定本地名的最末结束标签起始偏移
// 入参: data XML字节切片, rootLocal 根元素本地名
// 返回: int 结束标签起始偏移，未找到返回-1
func docxStreamFindClosingTag(data []byte, rootLocal string) int {
	last := -1
	pos := 0
	for pos < len(data) {
		lt := bytes.IndexByte(data[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(data, tagStart)
		if gt < 0 {
			break
		}
		local, isEnd, _ := docxStreamTagLocalName(data[tagStart : gt+1])
		pos = gt + 1
		if isEnd && local == rootLocal {
			last = tagStart
		}
	}
	return last
}

// docxStreamExpandSelfClosingRoot 将自闭合根元素（如<w:numbering .../>）展开为成对起止标签
// 入参: data XML字节切片, rootLocal 根元素本地名
// 返回: []byte 展开后的XML字节切片
func docxStreamExpandSelfClosingRoot(data []byte, rootLocal string) []byte {
	pos := 0
	for pos < len(data) {
		lt := bytes.IndexByte(data[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(data, tagStart)
		if gt < 0 {
			break
		}
		rawTag := data[tagStart : gt+1]
		local, isEnd, isSelf := docxStreamTagLocalName(rawTag)
		pos = gt + 1
		if local == "" || isEnd {
			continue
		}
		if local == rootLocal && isSelf && len(rawTag) >= 4 {
			i := 1
			for i < len(rawTag)-1 && (rawTag[i] == ' ' || rawTag[i] == '\t' || rawTag[i] == '\r' || rawTag[i] == '\n') {
				i++
			}
			nameStart := i
			for i < len(rawTag)-1 && rawTag[i] != ' ' && rawTag[i] != '\t' && rawTag[i] != '\r' && rawTag[i] != '\n' && rawTag[i] != '/' && rawTag[i] != '>' {
				i++
			}
			fullName := rawTag[nameStart:i]
			var out bytes.Buffer
			out.Grow(len(data) + len(fullName) + 4)
			out.Write(data[:gt-1])
			out.WriteByte('>')
			out.WriteString("</")
			out.Write(fullName)
			out.WriteByte('>')
			out.Write(data[gt+1:])
			return out.Bytes()
		}
		break
	}
	return data
}

// docxStreamScanTemplateMaxNoteID 扫描模板footnotes/endnotes/comments部件中已有条目的最大数字ID
// 入参: pkg 模板OPC包, partPath 目标部件路径, itemLocal 条目元素本地名
// 返回: int 最大正整数ID，无部件或无条目返回0
func docxStreamScanTemplateMaxNoteID(pkg *opcPackage, partPath, itemLocal string) int {
	if pkg == nil || !pkg.hasPart(partPath) {
		return 0
	}
	data, err := pkg.readPart(partPath)
	if err != nil || len(data) == 0 {
		return 0
	}
	maxID := 0
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal(itemLocal) {
			if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && int(v) > maxID {
				maxID = int(v)
			}
		}
	}
	return maxID
}

// docxStreamEnsureRootTagXMLNS 为XML文档根开标签补齐缺失的标准OOXML命名空间前缀声明
// 入参: data XML原始字节切片, rootLocal 根元素本地名
// 返回: []byte 补齐命名空间后的XML字节切片
func docxStreamEnsureRootTagXMLNS(data []byte, rootLocal string) []byte {
	pos := 0
	for pos < len(data) {
		lt := bytes.IndexByte(data[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(data, tagStart)
		if gt < 0 {
			break
		}
		rawTag := data[tagStart : gt+1]
		local, isEnd, _ := docxStreamTagLocalName(rawTag)
		pos = gt + 1
		if local == "" || isEnd {
			continue
		}
		if local == rootLocal {
			enriched := docxStreamEnsureRootXMLNS(rawTag)
			if len(enriched) == len(rawTag) {
				return data
			}
			var out bytes.Buffer
			out.Grow(len(data) + len(enriched) - len(rawTag))
			out.Write(data[:tagStart])
			out.Write(enriched)
			out.Write(data[gt+1:])
			return out.Bytes()
		}
		break
	}
	return data
}

// docxStreamMergeNotesXML 将新生成的正ID脚注或尾注条目安全合并入模板已有footnotes.xml或endnotes.xml末尾
// 入参: orig 模板原始XML字节, extra 新生成的完整XML字节, rootLocal 根元素本地名, itemLocal 条目元素本地名
// 返回: []byte 合并后的完整XML字节切片
func docxStreamMergeNotesXML(orig, extra []byte, rootLocal, itemLocal string) []byte {
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	origExp := docxStreamEnsureRootTagXMLNS(docxStreamExpandSelfClosingRoot(orig, rootLocal), rootLocal)
	closeIdx := docxStreamFindClosingTag(origExp, rootLocal)
	if closeIdx < 0 {
		return orig
	}
	var addBuf bytes.Buffer
	depth := 0
	pos := 0
	for pos < len(extra) {
		lt := bytes.IndexByte(extra[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(extra, tagStart)
		if gt < 0 {
			break
		}
		rawTag := extra[tagStart : gt+1]
		local, isEnd, isSelf := docxStreamTagLocalName(rawTag)
		pos = gt + 1
		if local == "" {
			continue
		}
		if isEnd {
			if depth > 0 {
				depth--
			}
			continue
		}
		if depth == 1 && local == itemLocal {
			elemEnd := pos
			if !isSelf {
				subDepth := 1
				for pos < len(extra) && subDepth > 0 {
					slt := bytes.IndexByte(extra[pos:], '<')
					if slt < 0 {
						pos = len(extra)
						break
					}
					sStart := pos + slt
					sEnd := docxStreamFindTagEnd(extra, sStart)
					if sEnd < 0 {
						pos = len(extra)
						break
					}
					sLocal, sIsEnd, sIsSelf := docxStreamTagLocalName(extra[sStart : sEnd+1])
					pos = sEnd + 1
					if sLocal == "" || sIsSelf {
						continue
					}
					if sIsEnd {
						subDepth--
					} else {
						subDepth++
					}
				}
				elemEnd = pos
			}
			if !bytes.Contains(rawTag, []byte(`type="separator"`)) && !bytes.Contains(rawTag, []byte(`type="continuationSeparator"`)) && !bytes.Contains(rawTag, []byte(`type="continuationNotice"`)) {
				addBuf.Write(extra[tagStart:elemEnd])
			}
			continue
		}
		if !isSelf {
			depth++
		}
	}
	if addBuf.Len() == 0 {
		return orig
	}
	var out bytes.Buffer
	out.Grow(len(origExp) + addBuf.Len())
	out.Write(origExp[:closeIdx])
	out.Write(addBuf.Bytes())
	out.Write(origExp[closeIdx:])
	return out.Bytes()
}

// docxStreamMergeRootInnerXML 将extra根元素内全部子元素追加合并到模板orig根元素结束标签前
// 入参: orig 模板原始XML字节, extra 新生成的完整XML字节, rootLocal 根元素本地名, ensureWordNS 是否补齐Word标准命名空间
// 返回: []byte 合并后的完整XML字节切片
func docxStreamMergeRootInnerXML(orig, extra []byte, rootLocal string, ensureWordNS bool) []byte {
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	origExp := docxStreamExpandSelfClosingRoot(orig, rootLocal)
	if ensureWordNS {
		origExp = docxStreamEnsureRootTagXMLNS(origExp, rootLocal)
	}
	closeIdx := docxStreamFindClosingTag(origExp, rootLocal)
	if closeIdx < 0 {
		return orig
	}
	exClose := docxStreamFindClosingTag(extra, rootLocal)
	if exClose < 0 {
		return orig
	}
	innerStart := -1
	pos := 0
	for pos < exClose {
		lt := bytes.IndexByte(extra[pos:exClose], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(extra, tagStart)
		if gt < 0 || gt >= exClose {
			break
		}
		local, isEnd, isSelf := docxStreamTagLocalName(extra[tagStart : gt+1])
		pos = gt + 1
		if local == "" || isEnd {
			continue
		}
		if local == rootLocal && !isSelf {
			innerStart = gt + 1
		}
		break
	}
	if innerStart < 0 || innerStart >= exClose {
		return orig
	}
	var out bytes.Buffer
	out.Grow(len(origExp) + (exClose - innerStart))
	out.Write(origExp[:closeIdx])
	out.Write(extra[innerStart:exClose])
	out.Write(origExp[closeIdx:])
	return out.Bytes()
}

// docxStreamExtractSectHFRefs 从sectPr原始XML中提取全部headerReference与footerReference引用标签
// 入参: sectPr sectPr原始XML字节
// 返回: []docxStreamHFRef 提取到的页眉页脚引用列表
func docxStreamExtractSectHFRefs(sectPr []byte) []docxStreamHFRef {
	if len(sectPr) == 0 {
		return nil
	}
	var refs []docxStreamHFRef
	pos := 0
	for pos < len(sectPr) {
		lt := bytes.IndexByte(sectPr[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(sectPr, tagStart)
		if gt < 0 {
			break
		}
		rawTag := sectPr[tagStart : gt+1]
		local, isEnd, _ := docxStreamTagLocalName(rawTag)
		pos = gt + 1
		if isEnd || (local != "headerReference" && local != "footerReference") {
			continue
		}
		sc := newXMLScanner(rawTag)
		kind := "default"
		rid := ""
		if sc.next() {
			if tp := strings.ToLower(strings.TrimSpace(sc.attrValue("type"))); tp != "" {
				kind = tp
			}
			rid = strings.TrimSpace(sc.attrValue("id"))
		}
		refs = append(refs, docxStreamHFRef{
			isHeader: local == "headerReference",
			kind:     kind,
			rid:      rid,
			rawTag:   string(rawTag),
		})
	}
	return refs
}

// docxStreamPreserveSectHFRefs 将模板原sectPr中未被本次新sectPr覆盖的headerReference/footerReference插回新sectPr头部
// 入参: newSectXML 新生成的sectPr XML字符串, origSectPr 模板原始sectPr字节
// 返回: string 保留模板未覆写页眉页脚引用后的sectPr XML字符串
func docxStreamPreserveSectHFRefs(newSectXML string, origSectPr []byte) string {
	origRefs := docxStreamExtractSectHFRefs(origSectPr)
	if len(origRefs) == 0 {
		return newSectXML
	}
	type hfKey struct {
		isHeader bool
		kind     string
	}
	present := make(map[hfKey]bool, 6)
	for _, r := range docxStreamExtractSectHFRefs([]byte(newSectXML)) {
		present[hfKey{isHeader: r.isHeader, kind: r.kind}] = true
	}
	var inject strings.Builder
	for _, r := range origRefs {
		if !present[hfKey{isHeader: r.isHeader, kind: r.kind}] {
			inject.WriteString(r.rawTag)
		}
	}
	if inject.Len() == 0 {
		return newSectXML
	}
	openEnd := strings.IndexByte(newSectXML, '>')
	if openEnd < 0 {
		return newSectXML
	}
	return newSectXML[:openEnd+1] + inject.String() + newSectXML[openEnd+1:]
}

// docxStreamPrescanSections 轻量流式预扫document.xml内所有分节sectPr与书签表，使流式首块即可准确读取每节与末节配置
// 入参: pkg OPC容器包, parser DOC解析器, mainPart 主文档部件路径
// 返回: []*WordSection 按节顺序排列的分节配置切片, []WordBookmark 文档书签表
func docxStreamPrescanSections(pkg *opcPackage, parser *docxParser, mainPart string) ([]*WordSection, []WordBookmark) {
	if pkg == nil || parser == nil {
		return nil, nil
	}
	rc, err := pkg.openPart(mainPart)
	if err != nil {
		return nil, nil
	}
	defer rc.Close()
	sc := newXMLStreamScanner(rc)
	var secs []*WordSection
	var bms []WordBookmark
	var prev *WordSection
	inBody := false
	bodyDepth := 0
	for sc.next() {
		ev := sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			local := string(sc.localName())
			if !inBody {
				if local == "body" && ev == xmlStart {
					inBody = true
					bodyDepth = 1
				}
				continue
			}
			if local == "bookmarkStart" {
				id := sc.attrValue("id")
				name := sc.attrValue("name")
				if name != "" && name != "_GoBack" {
					bms = append(bms, WordBookmark{ID: id, Name: name})
				}
				if ev == xmlStart {
					bodyDepth++
				}
				continue
			}
			if local == "sectPr" {
				if ev == xmlSelfClose {
					spec := parser.parseSectPr(newXMLScanner([]byte("<w:sectPr/>")))
					sec := parser.buildSection(spec, nil, prev)
					secs = append(secs, sec)
					prev = sec
					continue
				}
				if raw, rerr := sc.captureElementXML(); rerr == nil {
					sub := newXMLScanner(raw)
					for sub.next() {
						if sub.kind == xmlStart && sub.isLocal("sectPr") {
							spec := parser.parseSectPr(sub)
							sec := parser.buildSection(spec, nil, prev)
							secs = append(secs, sec)
							prev = sec
							break
						}
					}
				}
				continue
			}
			if ev == xmlStart {
				bodyDepth++
			}
		case xmlEnd:
			if inBody {
				bodyDepth--
				if bodyDepth <= 0 {
					return secs, bms
				}
			}
		}
	}
	return secs, bms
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

// docPart 返回当前流式写出器目标主文档OPC部件路径
// 返回: string 主文档部件路径
func (w *WordStreamWriter) docPart() string {
	if w != nil && w.mainPart != "" {
		return w.mainPart
	}
	return "word/document.xml"
}

// checkWritable 校验流式写出器是否处于可写状态并返回关闭或粘性错误
// 返回: error 关闭错误或历史粘性错误
func (w *WordStreamWriter) checkWritable() error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	return nil
}

// SetPageSetup 设置当前活跃节的页面尺寸、边距、方向、多栏、装订线与网格参数
// 入参: sec 页面与分节配置
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetPageSetup(sec WordSection) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if sec.PageWidth < 0 || sec.PageHeight < 0 || sec.MarginTop < 0 || sec.MarginBottom < 0 || sec.MarginLeft < 0 || sec.MarginRight < 0 || sec.Gutter < 0 {
		return w.failWrite(fmt.Errorf("%w: negative page dimension or margin", ErrInvalidArgument))
	}
	w.tplSectPrDirty = true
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
		w.evenOddSet = true
	}
	if norm.GutterTop {
		w.gutterTop = true
		w.gutterTopSet = true
	}
	w.curSec = norm
	for _, hf := range []*WordHeaderFooter{norm.Header, norm.Footer, norm.FirstHeader, norm.FirstFooter, norm.EvenHeader, norm.EvenFooter} {
		if hf != nil {
			w.collectBlocksRunes(hf.Blocks)
		}
	}
	return nil
}

// collectStringRunes 将字符串内非空字符登记到流式用字集合以支持内嵌字体子集化
// 入参: s 待采样字符串
func (w *WordStreamWriter) collectStringRunes(s string) {
	if s == "" {
		return
	}
	if w.usedRunes == nil {
		w.usedRunes = make(map[rune]bool, 128)
	}
	for _, r := range s {
		w.usedRunes[r] = true
	}
}

// collectRunsRunes 递归采集Run切片及其内嵌SDT/形状/拼音/公式中的全部用字
// 入参: runs Run切片
func (w *WordStreamWriter) collectRunsRunes(runs []WordRun) {
	for i := range runs {
		r := &runs[i]
		w.collectStringRunes(r.Text)
		if r.SDT != nil {
			w.collectRunsRunes(r.SDT.Runs)
			w.collectBlocksRunes(r.SDT.Blocks)
		}
		if r.Ruby != nil {
			w.collectRunsRunes(r.Ruby.Base)
			w.collectRunsRunes(r.Ruby.RT)
		}
		if r.Math != nil {
			w.collectStringRunes(r.Math.PlainText)
		}
		if r.Shape != nil {
			w.collectBlocksRunes(r.Shape.Blocks)
			for pi := range r.Shape.Paragraphs {
				w.collectRunsRunes(r.Shape.Paragraphs[pi].Runs)
			}
			for _, ch := range r.Shape.Children {
				if ch != nil {
					w.collectBlocksRunes(ch.Blocks)
					for pi := range ch.Paragraphs {
						w.collectRunsRunes(ch.Paragraphs[pi].Runs)
					}
				}
			}
		}
		if r.VML != nil {
			for _, blks := range r.VML.textBoxes {
				w.collectBlocksRunes(blks)
			}
		}
	}
}

// collectBlocksRunes 递归采集块切片中段落、表格与内容控件的全部实际用字
// 入参: blocks 块切片
func (w *WordStreamWriter) collectBlocksRunes(blocks []WordBlock) {
	for i := range blocks {
		blk := &blocks[i]
		if blk.Paragraph != nil {
			w.collectStringRunes(blk.Paragraph.ListLabel)
			if blk.Paragraph.MathPara != nil {
				w.collectStringRunes(blk.Paragraph.MathPara.PlainText)
			}
			w.collectRunsRunes(blk.Paragraph.Runs)
		}
		if blk.Table != nil {
			for ri := range blk.Table.Rows {
				for ci := range blk.Table.Rows[ri].Cells {
					w.collectBlocksRunes(blk.Table.Rows[ri].Cells[ci].Blocks)
				}
			}
		}
		if blk.SDT != nil {
			w.collectBlocksRunes(blk.SDT.Blocks)
			w.collectRunsRunes(blk.SDT.Runs)
		}
	}
}

// SetPageSize 设置当前活跃节的页面宽高尺寸（单位pt）
// 入参: widthPt 页面宽度pt, heightPt 页面高度pt
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetPageSize(widthPt, heightPt float64) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if widthPt <= 0 || heightPt <= 0 {
		return w.failWrite(fmt.Errorf("%w: page size must be positive", ErrInvalidArgument))
	}
	w.tplSectPrDirty = true
	w.curSec.PageWidth = widthPt
	w.curSec.PageHeight = heightPt
	w.curSec.Landscape = widthPt > heightPt
	return nil
}

// SetMargins 设置当前活跃节的四周边距（单位pt）
// 入参: top 上边距pt, bottom 下边距pt, left 左边距pt, right 右边距pt
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetMargins(top, bottom, left, right float64) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if top < 0 || bottom < 0 || left < 0 || right < 0 {
		return w.failWrite(fmt.Errorf("%w: margin must be non-negative", ErrInvalidArgument))
	}
	w.tplSectPrDirty = true
	w.curSec.MarginTop = top
	w.curSec.MarginBottom = bottom
	w.curSec.MarginLeft = left
	w.curSec.MarginRight = right
	return nil
}

// SetHeader 设置当前活跃节富块页眉，kind支持""/"default"（常规页）、"first"（首页）与"even"（偶数页）
// 入参: kind 页眉类型标识, hf 页眉内容指针，nil或空块清空
// 返回: error 关闭、非法类型或粘性错误
func (w *WordStreamWriter) SetHeader(kind string, hf *WordHeaderFooter) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	k := strings.ToLower(strings.TrimSpace(kind))
	switch k {
	case "", "default", "first", "even":
	default:
		return w.failWrite(fmt.Errorf("%w: invalid header kind %q", ErrInvalidArgument, kind))
	}
	w.tplSectPrDirty = true
	var ptr *WordHeaderFooter
	if hf != nil && len(hf.Blocks) > 0 {
		cp := WordHeaderFooter{Blocks: docxCloneBlocks(hf.Blocks)}
		ptr = &cp
	}
	switch k {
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
			w.evenOddSet = true
		}
	default:
		w.curSec.Header = ptr
	}
	if ptr != nil {
		w.collectBlocksRunes(ptr.Blocks)
	}
	return nil
}

// SetFooter 设置当前活跃节富块页脚，kind支持""/"default"（常规页）、"first"（首页）与"even"（偶数页）
// 入参: kind 页脚类型标识, hf 页脚内容指针，nil或空块清空
// 返回: error 关闭、非法类型或粘性错误
func (w *WordStreamWriter) SetFooter(kind string, hf *WordHeaderFooter) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	k := strings.ToLower(strings.TrimSpace(kind))
	switch k {
	case "", "default", "first", "even":
	default:
		return w.failWrite(fmt.Errorf("%w: invalid footer kind %q", ErrInvalidArgument, kind))
	}
	w.tplSectPrDirty = true
	var ptr *WordHeaderFooter
	if hf != nil && len(hf.Blocks) > 0 {
		cp := WordHeaderFooter{Blocks: docxCloneBlocks(hf.Blocks)}
		ptr = &cp
	}
	switch k {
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
			w.evenOddSet = true
		}
	default:
		w.curSec.Footer = ptr
	}
	if ptr != nil {
		w.collectBlocksRunes(ptr.Blocks)
	}
	return nil
}

// SetStyles 批量设置自定义Word样式定义以在关闭流时写出至word/styles.xml
// 入参: styles 自定义样式定义切片
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetStyles(styles []WordStyleDef) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.styles = append([]WordStyleDef(nil), styles...)
	return nil
}

// AddStyle 注册或覆盖单个自定义Word样式定义
// 入参: def 单个自定义样式定义
// 返回: error 关闭、空样式ID或粘性错误
func (w *WordStreamWriter) AddStyle(def WordStyleDef) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if strings.TrimSpace(def.ID) == "" {
		return w.failWrite(fmt.Errorf("%w: empty style id", ErrInvalidArgument))
	}
	for i := range w.styles {
		if w.styles[i].ID == def.ID {
			w.styles[i] = def
			return nil
		}
	}
	w.styles = append(w.styles, def)
	return nil
}

// SetLists 批量注册多级自动编号列表定义以在word/numbering.xml中写出
// 入参: lists 多级自动编号列表定义切片
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetLists(lists []WordListDef) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.st == nil {
		return w.failWrite(os.ErrClosed)
	}
	w.st.registerWordLists(lists)
	return nil
}

// AddList 注册单个多级自动编号列表定义以供后续段落通过ListID引用
// 入参: def 单个多级自动编号列表定义
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) AddList(def WordListDef) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.st == nil {
		return w.failWrite(os.ErrClosed)
	}
	w.st.registerWordLists([]WordListDef{def})
	return nil
}

// SetProtection 设置流式DOCX的文档编辑保护与写保护配置（与WordDocument.SetProtection完全对称）
// 入参: prot 文档保护配置
// 返回: error 关闭、非法保护模式、口令哈希或粘性错误
func (w *WordStreamWriter) SetProtection(prot WordProtection) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	norm, err := docxNormalizeWordProtection(prot)
	if err != nil {
		return w.failWrite(err)
	}
	w.tplSettingsDirty = true
	w.protectionSet = true
	w.protection = norm
	return nil
}

// SetTheme 设置流式DOCX的主题定义，关闭流时写出word/theme/theme1.xml并建立主题关系
// 入参: t 文档主题指针，nil表示不写出主题部件
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetTheme(t *Theme) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.theme = docxCloneTheme(t)
	return nil
}

// SetDocVar 设置单个DOCVARIABLE文档变量并在关闭流时写入word/settings.xml的<w:docVars>
// 入参: name 变量名, val 变量值
// 返回: error 关闭、空变量名或粘性错误
func (w *WordStreamWriter) SetDocVar(name, val string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if name == "" {
		return w.failWrite(fmt.Errorf("%w: empty docVar name", ErrInvalidArgument))
	}
	w.tplSettingsDirty = true
	if w.docVars == nil {
		w.docVars = make(map[string]string)
	}
	w.docVars[name] = val
	return nil
}

// SetDocVars 批量设置DOCVARIABLE文档变量映射表
// 入参: vars 变量名至变量值映射
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetDocVars(vars map[string]string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.docVarsReplace = true
	if len(vars) == 0 {
		w.docVars = nil
		return nil
	}
	w.docVars = make(map[string]string, len(vars))
	for k, v := range vars {
		if k != "" {
			w.docVars[k] = v
		}
	}
	return nil
}

// SetEvenAndOddHeaders 显式设置word/settings.xml中的<w:evenAndOddHeaders/>奇偶页不同页眉页脚开关
// 入参: enable 是否启用奇偶页不同页眉页脚
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetEvenAndOddHeaders(enable bool) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.evenOddSet = true
	w.evenOdd = enable
	return nil
}

// SetTrackRevisions 显式设置word/settings.xml中的<w:trackRevisions/>修订追踪开关
// 入参: enable 是否开启修订追踪
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetTrackRevisions(enable bool) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.trackRevisionsSet = true
	w.trackRevisions = enable
	return nil
}

// SetDocDefaults 设置流式DOCX的文档级默认字符与段落属性<w:docDefaults>
// 入参: defaults 文档默认属性指针，nil表示清空
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetDocDefaults(defaults *WordDocDefaults) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if defaults == nil {
		w.docDefaults = nil
		return nil
	}
	cp := &WordDocDefaults{}
	if defaults.Paragraph != nil {
		cp.Paragraph = docxCloneParagraph(defaults.Paragraph)
	}
	if defaults.Run != nil {
		r := docxCloneRun(*defaults.Run)
		cp.Run = &r
	}
	w.docDefaults = cp
	return nil
}

// SetLatentStyles 设置流式DOCX的<w:latentStyles>潜在样式配置
// 入参: ls 潜在样式指针，nil表示清空
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetLatentStyles(ls *WordLatentStyles) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if ls == nil {
		w.latentStyles = nil
		return nil
	}
	cp := *ls
	cp.RawXML = bytes.Clone(ls.RawXML)
	if len(ls.Exceptions) > 0 {
		cp.Exceptions = make([]WordLatentStyleException, len(ls.Exceptions))
		for i, ex := range ls.Exceptions {
			ec := ex
			ec.Locked = docxCloneBoolPtr(ex.Locked)
			ec.SemiHidden = docxCloneBoolPtr(ex.SemiHidden)
			ec.UnhideWhenUsed = docxCloneBoolPtr(ex.UnhideWhenUsed)
			ec.QFormat = docxCloneBoolPtr(ex.QFormat)
			if ex.UIPriority != nil {
				v := *ex.UIPriority
				ec.UIPriority = &v
			}
			cp.Exceptions[i] = ec
		}
	}
	w.latentStyles = &cp
	return nil
}

// SetPageBackground 设置流式DOCX的文档级页面背景填充（纯色、渐变或图片）
// 入参: paint 背景填充画刷指针，nil表示清空
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetPageBackground(paint *ScenePaint) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.pageBackground = cloneScenePaintPtr(paint)
	w.tplSettingsDirty = true
	w.pageBackgroundSet = true
	return nil
}

// SetFootnoteProperties 设置流式DOCX的文档级脚注编号与位置配置
// 入参: props 脚注属性指针，nil表示清空
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetFootnoteProperties(props *WordNoteProperties) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.footnotePropsSet = true
	if props == nil {
		w.footnoteProps = nil
		return nil
	}
	cp := *props
	w.footnoteProps = &cp
	return nil
}

// SetEndnoteProperties 设置流式DOCX的文档级尾注编号与位置配置
// 入参: props 尾注属性指针，nil表示清空
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetEndnoteProperties(props *WordNoteProperties) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.endnotePropsSet = true
	if props == nil {
		w.endnoteProps = nil
		return nil
	}
	cp := *props
	w.endnoteProps = &cp
	return nil
}

// AddEmbeddedFont 向流式DOCX注册需要内嵌的字体文件数据（关闭时自动ODTTF混淆写入word/fontTable.xml）
// 入参: font 内嵌字体定义
// 返回: error 关闭、空字体名/数据或粘性错误
func (w *WordStreamWriter) AddEmbeddedFont(font WordEmbeddedFont) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if strings.TrimSpace(font.Family) == "" || len(font.Data) == 0 {
		return w.failWrite(fmt.Errorf("%w: embedded font requires non-empty family and data", ErrInvalidArgument))
	}
	cp := font
	cp.Data = bytes.Clone(font.Data)
	w.embeddedFonts = append(w.embeddedFonts, cp)
	return nil
}

// AddCustomXML 向流式DOCX注册自定义XML数据部件（关闭时写入customXml/部件与关系）
// 入参: part 自定义XML部件定义
// 返回: error 关闭、空数据或粘性错误
func (w *WordStreamWriter) AddCustomXML(part CustomXMLPart) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if len(part.Data) == 0 {
		return w.failWrite(fmt.Errorf("%w: custom xml data is empty", ErrInvalidArgument))
	}
	cp := part
	cp.Data = bytes.Clone(part.Data)
	cp.PropsXML = bytes.Clone(part.PropsXML)
	if len(part.SchemaURIs) > 0 {
		cp.SchemaURIs = append([]string(nil), part.SchemaURIs...)
	}
	w.customXML = append(w.customXML, cp)
	return nil
}

// SetMirrorMargins 设置流式DOCX的奇偶页镜像页边距开关<w:mirrorMargins/>
// 入参: enable 是否启用镜像页边距
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetMirrorMargins(enable bool) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.mirrorMarginsSet = true
	w.mirrorMargins = enable
	return nil
}

// SetAutoHyphenation 设置流式DOCX的自动断字参数（断字区宽度pt、连续断字上限与是否跳过全大写词）
// 入参: enable 是否开启自动断字, zonePt 断字区宽度pt, limit 连续断字行上限, noCaps 是否不对全大写词断字
// 返回: error 关闭、负数参数或粘性错误
func (w *WordStreamWriter) SetAutoHyphenation(enable bool, zonePt float64, limit int, noCaps bool) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if zonePt < 0 || limit < 0 {
		return w.failWrite(fmt.Errorf("%w: hyphenation zone and limit must be non-negative", ErrInvalidArgument))
	}
	w.tplSettingsDirty = true
	w.autoHyphenationSet = true
	w.autoHyphenation = enable
	w.hyphenationZone = zonePt
	w.consecutiveHyphenLimit = limit
	w.doNotHyphenateCaps = noCaps
	return nil
}

// SetCharacterSpacingControl 设置流式DOCX的东亚标点压缩模式（""/"doNotCompress"/"compressPunctuation"/"compressPunctuationAndJapaneseKana"）
// 入参: mode 标点压缩模式字符串
// 返回: error 关闭、非法模式或粘性错误
func (w *WordStreamWriter) SetCharacterSpacingControl(mode string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	m := strings.TrimSpace(mode)
	switch m {
	case "", "doNotCompress", "compressPunctuation", "compressPunctuationAndJapaneseKana":
	default:
		return w.failWrite(fmt.Errorf("%w: invalid characterSpacingControl %q", ErrInvalidArgument, mode))
	}
	w.tplSettingsDirty = true
	w.charSpacingSet = true
	w.characterSpacingControl = m
	return nil
}

// SetDefaultTabStop 设置流式DOCX的默认制表位间距（单位pt，必须大于0）
// 入参: pt 默认制表位宽度pt
// 返回: error 关闭、非正数参数或粘性错误
func (w *WordStreamWriter) SetDefaultTabStop(pt float64) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if pt <= 0 {
		return w.failWrite(fmt.Errorf("%w: defaultTabStop must be positive", ErrInvalidArgument))
	}
	w.tplSettingsDirty = true
	w.defaultTabStopSet = true
	w.defaultTabStop = pt
	return nil
}

// SetWatermark 为当前节及后续所有节页眉背景层设置标准斜向半透明文字水印
// 入参: text 水印文字, color 水印颜色, fontSize 水印字号pt
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetWatermark(text string, color gfxgo.Color, fontSize float64) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if text == "" {
		return w.failWrite(fmt.Errorf("%w: empty watermark text", ErrInvalidArgument))
	}
	if fontSize < 0 {
		return w.failWrite(fmt.Errorf("%w: negative watermark fontSize", ErrInvalidArgument))
	}
	return w.SetWatermarkWithOptions(WordWatermarkOptions{
		Text:       text,
		Color:      color,
		FontSize:   fontSize,
		FontFamily: "Calibri",
	})
}

// SetWatermarkWithOptions 为当前节及后续所有节页眉背景层设置文字（斜向或水平）或图片水印
// 入参: opts 水印配置项
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetWatermarkWithOptions(opts WordWatermarkOptions) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if opts.FontSize < 0 || opts.Scale < 0 {
		return w.failWrite(fmt.Errorf("%w: negative watermark fontSize or scale", ErrInvalidArgument))
	}
	w.tplSectPrDirty = true
	if opts.Image == nil && opts.Text == "" {
		w.watermarkOpts = nil
		return nil
	}
	cp := opts
	if opts.Image != nil {
		cp.Image = docxCloneImage(opts.Image)
	}
	w.watermarkOpts = &cp
	return nil
}

// applyWatermarkToSection 将已配置的水印挂载到指定节的页眉背景层（幂等去重，不重复叠加，模板模式下保留原默认页眉内容）
// 入参: sec 目标节指针
func (w *WordStreamWriter) applyWatermarkToSection(sec *WordSection) {
	if w == nil || w.watermarkOpts == nil || sec == nil {
		return
	}
	if w.srcPkg != nil && sec.Header == nil && len(w.tplTrailingSectPr) > 0 {
		for _, ref := range docxStreamExtractSectHFRefs(w.tplTrailingSectPr) {
			if ref.isHeader && ref.kind == "default" && ref.rid != "" {
				if target, ok := w.srcPkg.resolveRel(w.docPart(), ref.rid); ok && target != "" {
					p := &docxParser{
						pkg:             w.srcPkg,
						mainPart:        w.docPart(),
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
					p.loadTheme()
					p.loadSettings()
					p.loadStyles()
					p.loadNumbering()
					if hf := p.loadHeaderFooter(ref.rid); hf != nil && len(hf.Blocks) > 0 {
						sec.Header = hf
					}
				}
				break
			}
		}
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
	nextID := w.tplMaxCommentID + 1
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
	nextID := w.tplMaxCommentID + 1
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
	nextID := w.tplMaxFootnoteID + 1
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
	nextID := w.tplMaxEndnoteID + 1
	for _, en := range w.endnotes {
		if en.ID >= nextID {
			nextID = en.ID + 1
		}
	}
	w.endnotes = append(w.endnotes, WordNote{ID: nextID, Blocks: docxCloneBlocks(blocks)})
	return nextID
}

// flushPendingPara 将单段write-behind缓冲中的上一段落连同可选sectPr一起刷入bodyBuf并即时刷写挂起部件
// 入参: sectXML 可选内嵌至该段pPr的分节属性XML
// 返回: error 写入错误
func (w *WordStreamWriter) flushPendingPara(sectXML string) error {
	if w.pendingPara == nil {
		return nil
	}
	p := w.pendingPara
	w.pendingPara = nil
	w.scratch.Reset()
	w.st.writeParagraph(&w.scratch, w.docPart(), p, sectXML, w.secAvailWidth())
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// WriteBlock 按WordBlock.Kind统一流式写出段落、表格或内容控件块
// 入参: blk 待写出的正文块
// 返回: error 写入或非法块参数错误
func (w *WordStreamWriter) WriteBlock(blk WordBlock) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	switch blk.Kind {
	case "paragraph":
		if blk.Paragraph == nil {
			return w.failWrite(ErrNilArgument)
		}
		return w.WriteParagraph(*blk.Paragraph)
	case "table":
		if blk.Table == nil {
			return w.failWrite(ErrNilArgument)
		}
		return w.WriteTable(*blk.Table)
	case "sdt":
		if blk.SDT == nil {
			return w.failWrite(ErrNilArgument)
		}
		return w.WriteSDT(*blk.SDT)
	case "altChunk":
		if blk.AltChunk == nil {
			return w.failWrite(ErrNilArgument)
		}
		if err := w.flushPendingPara(""); err != nil {
			return err
		}
		w.scratch.Reset()
		w.st.writeAltChunkBlock(&w.scratch, w.docPart(), blk.AltChunk)
		if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
			return w.failWrite(err)
		}
		w.scratch.Reset()
		return w.flushPendingParts()
	default:
		return w.failWrite(fmt.Errorf("%w: unsupported block kind %q", ErrInvalidArgument, blk.Kind))
	}
}

// WriteHyperlink 流式写出带标准超链接样式的外部或书签链接段落
// 入参: text 显示文本, uri 目标URL或#书签锚点
// 返回: error 写入或非法参数错误
func (w *WordStreamWriter) WriteHyperlink(text, uri string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if strings.TrimSpace(uri) == "" {
		return w.failWrite(fmt.Errorf("%w: empty hyperlink uri", ErrInvalidArgument))
	}
	if text == "" {
		text = uri
	}
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Text:      text,
				LinkURI:   uri,
				Underline: true,
				Color:     rgb8Color(0x05, 0x63, 0xC1),
			},
		},
	})
}

// WriteField 流式写出包含指定Word域指令与显示文本的段落
// 入参: instr 域指令字符串, display 初始缓存显示文本
// 返回: error 写入或非法参数错误
func (w *WordStreamWriter) WriteField(instr, display string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if strings.TrimSpace(instr) == "" {
		return w.failWrite(fmt.Errorf("%w: empty field instruction", ErrInvalidArgument))
	}
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Text:       display,
				FieldInstr: strings.TrimSpace(instr),
			},
		},
	})
}

// WriteSDT 流式序列化并写出单个块级<w:sdt>内容控件，内部媒体即时刷入ZIP流
// 入参: sdt 内容控件定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteSDT(sdt WordSDT) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	w.collectBlocksRunes(sdt.Blocks)
	w.collectRunsRunes(sdt.Runs)
	w.st.activeAutoListKey = ""
	w.st.activeAutoListNumID = 0
	w.scratch.Reset()
	w.st.writeBlockSDT(&w.scratch, w.docPart(), &sdt, "", w.secAvailWidth())
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// WriteTOC 流式写出支持置顶与任意位置占位回填的TOC目录内容控件并开启打开时域更新（关闭流时自动回填全文档全部标题与页码）
// 入参: title 目录标题文本, maxLevel 最大收录标题级别，非正数默认3
// 返回: error 写入错误
func (w *WordStreamWriter) WriteTOC(title string, maxLevel int) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	if maxLevel <= 0 {
		maxLevel = 3
	}
	if maxLevel > 9 {
		maxLevel = 9
	}
	w.updateFieldsOnOpen = true
	w.updateFieldsSet = true
	w.tplSettingsDirty = true
	w.collectStringRunes(title)
	marker := fmt.Sprintf("<!--OOXGO_TOC_PLACEHOLDER_%d-->", len(w.tocPlaceholders)+1)
	w.tocPlaceholders = append(w.tocPlaceholders, docxStreamTOCPlaceholder{
		marker:   marker,
		title:    title,
		maxLevel: maxLevel,
		availW:   w.secAvailWidth(),
	})
	w.estY += 54.0
	if _, err := w.bodyBuf.WriteString(marker); err != nil {
		return w.failWrite(err)
	}
	return nil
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
		if w.writtenParts != nil {
			w.writtenParts[normalizeOPCPartName(pt.name)] = true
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
	if err := w.checkWritable(); err != nil {
		return err
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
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
	cp := docxCloneParagraph(&p)
	w.collectBlocksRunes([]WordBlock{{Kind: "paragraph", Paragraph: cp}})
	w.pendingPara = cp
	return nil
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

// WriteTable 流式序列化并写出单个表格，计入表格估算高度推进页码并将单元格内媒体即时刷入ZIP释放内存
// 入参: tbl 表格定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteTable(tbl WordTable) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	pageH := math.Max(144.0, w.curSec.PageHeight-w.curSec.MarginTop-w.curSec.MarginBottom)
	for _, row := range tbl.Rows {
		rowH := math.Max(row.Height, 22.0)
		for _, cell := range row.Cells {
			cH := float64(max(len(cell.Blocks), 1)) * 18.0
			if cH > rowH {
				rowH = cH
			}
		}
		if w.estY > 0 && w.estY+rowH > pageH {
			w.estPage++
			w.estY = rowH
		} else {
			w.estY += rowH
		}
		for w.estY > pageH {
			w.estPage++
			w.estY -= pageH
		}
	}
	w.collectBlocksRunes([]WordBlock{{Kind: "table", Table: &tbl}})
	w.st.activeAutoListKey = ""
	w.st.activeAutoListNumID = 0
	w.scratch.Reset()
	w.st.writeTable(&w.scratch, w.docPart(), &tbl, w.secAvailWidth())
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

// WriteSectionBreak 结束当前节并写出分节符后切换至下一节页面配置（保留LinkToPrevious且优先把sectPr内嵌至上一段pPr，不强插多余空段）
// 入参: next 下一节页面配置
// 返回: error 写入错误
func (w *WordStreamWriter) WriteSectionBreak(next WordSection) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.curSec.DifferentOddEven || w.curSec.EvenHeader != nil || w.curSec.EvenFooter != nil {
		w.evenOdd = true
	}
	if w.curSec.GutterTop {
		w.gutterTop = true
	}
	w.applyWatermarkToSection(&w.curSec)
	for _, hf := range []*WordHeaderFooter{w.curSec.Header, w.curSec.Footer, w.curSec.FirstHeader, w.curSec.FirstFooter, w.curSec.EvenHeader, w.curSec.EvenFooter} {
		if hf != nil {
			w.collectBlocksRunes(hf.Blocks)
		}
	}
	var sectXML string
	if w.srcPkg != nil && !w.tplSectPrDirty && len(w.tplTrailingSectPr) > 0 {
		sectXML = string(w.tplTrailingSectPr)
		w.tplTrailingSectPr = nil
		w.tplSectPrDirty = true
	} else {
		sectXML = w.st.buildSectPrXMLWithPrev(w.docPart(), w.curSec, w.prevSec, w.secAvailWidth())
		if w.srcPkg != nil && len(w.tplTrailingSectPr) > 0 {
			sectXML = docxStreamPreserveSectHFRefs(sectXML, w.tplTrailingSectPr)
			w.tplTrailingSectPr = nil
		}
	}
	if w.pendingPara != nil {
		if err := w.flushPendingPara(sectXML); err != nil {
			return err
		}
	} else {
		if _, err := w.bodyBuf.WriteString(`<w:p><w:pPr>`); err != nil {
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
	}
	w.prevSec = docxCloneSection(&w.curSec)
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
	if err := w.flushPendingPara(""); err != nil {
		return abortClose(err)
	}
	if w.curSec.DifferentOddEven || w.curSec.EvenHeader != nil || w.curSec.EvenFooter != nil {
		w.evenOdd = true
	}
	if w.curSec.GutterTop {
		w.gutterTop = true
	}
	w.applyWatermarkToSection(&w.curSec)
	docPart := w.docPart()
	mainCT := w.mainCT
	if mainCT == "" {
		mainCT = ctWordMain
	}
	var sectXML string
	if w.srcPkg != nil && !w.tplSectPrDirty && len(w.tplTrailingSectPr) > 0 {
		sectXML = string(w.tplTrailingSectPr)
	} else {
		sectXML = w.st.buildSectPrXMLWithPrev(docPart, w.curSec, w.prevSec, w.secAvailWidth())
		if w.srcPkg != nil && len(w.tplTrailingSectPr) > 0 {
			sectXML = docxStreamPreserveSectHFRefs(sectXML, w.tplTrailingSectPr)
		}
	}
	if _, err := w.bodyBuf.WriteString(sectXML); err != nil {
		return abortClose(err)
	}
	if _, err := w.bodyBuf.WriteString(`</w:body></w:document>`); err != nil {
		return abortClose(err)
	}
	if err := w.bodyBuf.Flush(); err != nil {
		return abortClose(err)
	}
	replacedDocRelTypes := make(map[string]bool)
	var bgXMLBytes []byte
	if w.pageBackground != nil {
		var bgBuf bytes.Buffer
		w.st.writePageBackground(&bgBuf, docPart, w.pageBackground)
		bgXMLBytes = bgBuf.Bytes()
	}
	tocReplaceMap := make(map[string][]byte, len(w.tocPlaceholders))
	for _, ph := range w.tocPlaceholders {
		var filtered []docxTOCHeadingEntry
		for _, ent := range w.tocHeadings {
			if ent.level >= 1 && ent.level <= ph.maxLevel {
				filtered = append(filtered, ent)
			}
		}
		instr := `TOC \o "1-` + strconv.Itoa(ph.maxLevel) + `" \h \z \u`
		spec := docxParseTOCSwitches(instr, ph.maxLevel)
		tocBlocks := docxBuildTOCCacheBlocksWithStyles(filtered, ph.title, spec, ph.availW, w.styles)
		w.collectBlocksRunes(tocBlocks)
		sdt := WordSDT{
			Tag:       "TOC",
			Alias:     "Table of Contents",
			Type:      "richText",
			Blocks:    tocBlocks,
			isTOC:     true,
			tocTitle:  ph.title,
			tocMaxLvl: ph.maxLevel,
			tocInstr:  instr,
		}
		var sb bytes.Buffer
		w.st.writeBlockSDT(&sb, docPart, &sdt, "", ph.availW)
		tocReplaceMap[ph.marker] = sb.Bytes()
	}
	mergedRelParts := make([]string, 0, 6)
	if w.theme != nil {
		w.st.writeThemePart(docPart, w.theme)
		replacedDocRelTypes[relTypeTheme] = true
	}
	if len(w.embeddedFonts) > 0 {
		var usedRunes map[rune]bool
		needSubset := false
		for _, ef := range w.embeddedFonts {
			if ef.Subset {
				needSubset = true
				break
			}
		}
		if needSubset {
			for _, hf := range []*WordHeaderFooter{w.curSec.Header, w.curSec.Footer, w.curSec.FirstHeader, w.curSec.FirstFooter, w.curSec.EvenHeader, w.curSec.EvenFooter} {
				if hf != nil {
					w.collectBlocksRunes(hf.Blocks)
				}
			}
			for _, fn := range w.footnotes {
				w.collectBlocksRunes(fn.Blocks)
			}
			for _, en := range w.endnotes {
				w.collectBlocksRunes(en.Blocks)
			}
			for _, cm := range w.comments {
				w.collectBlocksRunes(cm.Blocks)
			}
			for _, hd := range w.tocHeadings {
				w.collectStringRunes(hd.title)
			}
			if w.watermarkOpts != nil {
				w.collectStringRunes(w.watermarkOpts.Text)
			}
			usedRunes = w.usedRunes
		}
		w.st.writeFontTablePart(docPart, w.embeddedFonts, usedRunes)
		if w.srcPkg != nil && w.srcPkg.hasPart("word/fontTable.xml") {
			if origFT, rerr := w.srcPkg.readPart("word/fontTable.xml"); rerr == nil && len(origFT) > 0 {
				if idx, ok := w.st.ow.partIndex["word/fonttable.xml"]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
					w.st.ow.parts[idx].data = docxStreamMergeFontTableXML(origFT, w.st.ow.parts[idx].data)
				}
			}
			mergedRelParts = append(mergedRelParts, "word/fontTable.xml")
		}
		replacedDocRelTypes[docxRelTypeFontTable] = true
	}
	if len(w.customXML) > 0 {
		w.st.writeCustomXMLParts(docPart, w.customXML)
		if w.srcPkg == nil {
			replacedDocRelTypes[relTypeCustomXML] = true
		}
	}
	if w.srcPkg == nil {
		w.st.ow.addPart("word/styles.xml", docxCTStyles, docxBuildStylesXMLWithCustom(w.styles, w.docDefaults, w.latentStyles))
		w.st.addInternalRel(docPart, docxRelTypeStyles, "styles.xml")
	} else if len(w.styles) > 0 || w.docDefaults != nil || w.latentStyles != nil || !w.srcPkg.hasPart("word/styles.xml") {
		var stylesBytes []byte
		if origStyles, rerr := w.srcPkg.readPart("word/styles.xml"); rerr == nil && len(origStyles) > 0 {
			mergeIDs := make(map[string]bool, len(w.styles))
			for _, st := range w.styles {
				if st.ID != "" {
					mergeIDs[st.ID] = true
				}
			}
			stylesBytes = docxMergeStylesXML(origStyles, w.styles, mergeIDs, w.docDefaults, w.docDefaults != nil, w.latentStyles, w.latentStyles != nil)
		} else {
			stylesBytes = docxBuildStylesXMLWithCustom(w.styles, w.docDefaults, w.latentStyles)
		}
		w.st.ow.addPart("word/styles.xml", docxCTStyles, stylesBytes)
		w.st.addInternalRel(docPart, docxRelTypeStyles, "styles.xml")
		replacedDocRelTypes[docxRelTypeStyles] = true
	}
	defTab := w.defaultTabStop
	if defTab <= 0 {
		defTab = docxDefaultTabStop
	}
	var dispBG *bool
	if w.pageBackground != nil {
		t := true
		dispBG = &t
	}
	settingsDoc := &WordDocument{
		Protection:              w.protection,
		DefaultTabStop:          defTab,
		MirrorMargins:           w.mirrorMargins,
		PageBackground:          w.pageBackground,
		DisplayBackgroundShape:  dispBG,
		FootnoteProperties:      w.footnoteProps,
		EndnoteProperties:       w.endnoteProps,
		AutoHyphenation:         w.autoHyphenation,
		HyphenationZone:         w.hyphenationZone,
		ConsecutiveHyphenLimit:  w.consecutiveHyphenLimit,
		DoNotHyphenateCaps:      w.doNotHyphenateCaps,
		CharacterSpacingControl: w.characterSpacingControl,
		DocVars:                 w.docVars,
		TrackRevisions:          w.trackRevisions,
		UpdateFieldsOnOpen:      w.updateFieldsOnOpen,
		EmbeddedFonts:           w.embeddedFonts,
	}
	if w.srcPkg == nil {
		w.st.ow.addPart("word/settings.xml", docxCTSettings, docxBuildSettingsXMLDoc(settingsDoc, w.evenOdd, w.gutterTop))
		w.st.addInternalRel(docPart, docxRelTypeSettings, "settings.xml")
	} else if w.tplSettingsDirty || w.evenOdd || w.gutterTop || len(w.embeddedFonts) > 0 || !w.srcPkg.hasPart("word/settings.xml") {
		var settingsBytes []byte
		if origSettings, rerr := w.srcPkg.readPart("word/settings.xml"); rerr == nil && len(origSettings) > 0 {
			tplP := &docxParser{
				pkg:            w.srcPkg,
				mainPart:       docPart,
				docVars:        make(map[string]string),
				defaultTabStop: docxDefaultTabStop,
			}
			tplP.loadSettings()
			mergedDoc := &WordDocument{
				Protection:              tplP.protection,
				DefaultTabStop:          tplP.defaultTabStop,
				MirrorMargins:           tplP.mirrorMargins,
				DisplayBackgroundShape:  docxCloneBoolPtr(tplP.displayBgShape),
				FootnoteProperties:      tplP.footnoteProps,
				EndnoteProperties:       tplP.endnoteProps,
				AutoHyphenation:         tplP.autoHyphenation,
				HyphenationZone:         tplP.hyphenationZone,
				ConsecutiveHyphenLimit:  tplP.consecutiveHyphenLimit,
				DoNotHyphenateCaps:      tplP.doNotHyphenateCaps,
				CharacterSpacingControl: tplP.characterSpacingControl,
				NoLineBreaksBefore:      tplP.noLineBreaksBefore,
				NoLineBreaksAfter:       tplP.noLineBreaksAfter,
				ThemeFontLang:           tplP.themeFontLangVal,
				ThemeFontLangEastAsia:   tplP.themeFontLangEA,
				ThemeFontLangBidi:       tplP.themeFontLangBidi,
				DocVars:                 tplP.docVars,
				MailMerge:               tplP.mailMerge,
				MathProperties:          tplP.mathProps,
				TrackRevisions:          tplP.trackRevisions,
				UpdateFieldsOnOpen:      tplP.updateFields,
				EmbeddedFonts:           w.embeddedFonts,
			}
			effEvenOdd := tplP.evenOddHeaders
			effGutterTop := tplP.gutterAtTop
			if w.protectionSet {
				mergedDoc.Protection = w.protection
			}
			if w.defaultTabStopSet {
				mergedDoc.DefaultTabStop = defTab
			}
			if w.mirrorMarginsSet {
				mergedDoc.MirrorMargins = w.mirrorMargins
			}
			if w.pageBackgroundSet {
				mergedDoc.PageBackground = w.pageBackground
				mergedDoc.DisplayBackgroundShape = dispBG
			}
			if w.footnotePropsSet {
				mergedDoc.FootnoteProperties = w.footnoteProps
			}
			if w.endnotePropsSet {
				mergedDoc.EndnoteProperties = w.endnoteProps
			}
			if w.autoHyphenationSet {
				mergedDoc.AutoHyphenation = w.autoHyphenation
				mergedDoc.HyphenationZone = w.hyphenationZone
				mergedDoc.ConsecutiveHyphenLimit = w.consecutiveHyphenLimit
				mergedDoc.DoNotHyphenateCaps = w.doNotHyphenateCaps
			}
			if w.charSpacingSet {
				mergedDoc.CharacterSpacingControl = w.characterSpacingControl
			}
			if w.trackRevisionsSet {
				mergedDoc.TrackRevisions = w.trackRevisions
			}
			if w.updateFieldsSet {
				mergedDoc.UpdateFieldsOnOpen = w.updateFieldsOnOpen
			}
			if w.evenOddSet {
				effEvenOdd = w.evenOdd
			} else if w.evenOdd {
				effEvenOdd = true
			}
			if w.gutterTopSet {
				effGutterTop = w.gutterTop
			} else if w.gutterTop {
				effGutterTop = true
			}
			if w.docVarsReplace {
				mergedDoc.DocVars = w.docVars
			} else if len(w.docVars) > 0 {
				if mergedDoc.DocVars == nil {
					mergedDoc.DocVars = make(map[string]string, len(w.docVars))
				}
				for k, v := range w.docVars {
					mergedDoc.DocVars[k] = v
				}
			}
			settingsBytes = docxMergeSettingsXML(origSettings, mergedDoc, effEvenOdd, effGutterTop)
		} else {
			settingsBytes = docxBuildSettingsXMLDoc(settingsDoc, w.evenOdd, w.gutterTop)
		}
		w.st.ow.addPart("word/settings.xml", docxCTSettings, settingsBytes)
		w.st.addInternalRel(docPart, docxRelTypeSettings, "settings.xml")
		replacedDocRelTypes[docxRelTypeSettings] = true
	}
	if len(w.footnotes) > 0 {
		w.st.writeNotesPart(docPart, true, w.footnotes, nil, nil, nil, w.secAvailWidth())
		if w.srcPkg != nil && w.srcPkg.hasPart("word/footnotes.xml") {
			if origFN, rerr := w.srcPkg.readPart("word/footnotes.xml"); rerr == nil && len(origFN) > 0 {
				if idx, ok := w.st.ow.partIndex["word/footnotes.xml"]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
					w.st.ow.parts[idx].data = docxStreamMergeNotesXML(origFN, w.st.ow.parts[idx].data, "footnotes", "footnote")
				}
			}
			mergedRelParts = append(mergedRelParts, "word/footnotes.xml")
		}
		replacedDocRelTypes[relTypeFootnotes] = true
	}
	if len(w.endnotes) > 0 {
		w.st.writeNotesPart(docPart, false, w.endnotes, nil, nil, nil, w.secAvailWidth())
		if w.srcPkg != nil && w.srcPkg.hasPart("word/endnotes.xml") {
			if origEN, rerr := w.srcPkg.readPart("word/endnotes.xml"); rerr == nil && len(origEN) > 0 {
				if idx, ok := w.st.ow.partIndex["word/endnotes.xml"]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
					w.st.ow.parts[idx].data = docxStreamMergeNotesXML(origEN, w.st.ow.parts[idx].data, "endnotes", "endnote")
				}
			}
			mergedRelParts = append(mergedRelParts, "word/endnotes.xml")
		}
		replacedDocRelTypes[relTypeEndnotes] = true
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
		if w.srcPkg != nil {
			mergeSpecs := [][3]string{
				{"word/comments.xml", "comments", "1"},
				{"word/commentsExtended.xml", "commentsEx", "0"},
				{"word/commentsIds.xml", "commentsIds", "0"},
				{"word/commentsExtensible.xml", "commentsExtensible", "0"},
				{"word/people.xml", "people", "0"},
			}
			for _, sp := range mergeSpecs {
				if !w.srcPkg.hasPart(sp[0]) {
					continue
				}
				if origRaw, rerr := w.srcPkg.readPart(sp[0]); rerr == nil && len(origRaw) > 0 {
					if idx, ok := w.st.ow.partIndex[strings.ToLower(sp[0])]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
						w.st.ow.parts[idx].data = docxStreamMergeRootInnerXML(origRaw, w.st.ow.parts[idx].data, sp[1], sp[2] == "1")
					}
				}
			}
			if w.srcPkg.hasPart("word/comments.xml") {
				mergedRelParts = append(mergedRelParts, "word/comments.xml")
			}
		}
		replacedDocRelTypes[relTypeComments] = true
		replacedDocRelTypes[docxRelTypeCommentsExtended] = true
		replacedDocRelTypes[docxRelTypeCommentsExtensible] = true
		replacedDocRelTypes[docxRelTypeCommentsIds] = true
		replacedDocRelTypes[docxRelTypePeople] = true
	}
	if len(w.st.numDefs) > 0 {
		numBytes := w.st.buildNumberingXML()
		if w.srcPkg != nil && w.srcPkg.hasPart("word/numbering.xml") {
			if origNum, rerr := w.srcPkg.readPart("word/numbering.xml"); rerr == nil && len(origNum) > 0 {
				numBytes = docxStreamMergeNumberingXML(origNum, numBytes)
			}
			mergedRelParts = append(mergedRelParts, "word/numbering.xml")
		}
		w.st.ow.addPart("word/numbering.xml", docxCTNumbering, numBytes)
		w.st.addInternalRel(docPart, docxRelTypeNumbering, "numbering.xml")
		replacedDocRelTypes[docxRelTypeNumbering] = true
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
	} else if w.srcPkg != nil {
		props = w.srcPkg.properties()
		if props.Application == "" {
			props.Application = "ooxgo"
		}
	}
	w.osw.SetProperties(props)
	w.osw.AddRootRel("rId1", relTypeOfficeDocument, docPart)
	if w.srcPkg != nil {
		if err := w.osw.mergePreservedPartRels(w.srcPkg, docPart, replacedDocRelTypes); err != nil {
			return abortClose(err)
		}
		for _, mp := range mergedRelParts {
			if err := w.osw.mergePreservedPartRels(w.srcPkg, mp, nil); err != nil {
				return abortClose(err)
			}
		}
		managedParts := map[string]bool{
			normalizeOPCPartName(docPart): true,
			"docprops/core.xml":           true,
			"docprops/app.xml":            true,
			"docprops/custom.xml":         true,
		}
		for wp := range w.writtenParts {
			managedParts[wp] = true
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if err := w.osw.CopyPreservedParts(w.srcPkg, managedParts, managedRootRels); err != nil {
			return abortClose(err)
		}
	}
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
	pw, err := w.osw.CreatePart(docPart, mainCT)
	if err != nil {
		return abortClose(err)
	}
	needPatch := len(bgXMLBytes) > 0 || len(tocReplaceMap) > 0
	bgInserted := len(bgXMLBytes) == 0
	buf := make([]byte, docxStreamBufSize)
	var carry []byte
	maxTokLen := len("<w:body>")
	for mk := range tocReplaceMap {
		if len(mk) > maxTokLen {
			maxTokLen = len(mk)
		}
	}
	for {
		if err := ctx.Err(); err != nil {
			return abortClose(err)
		}
		nr, rerr := bodySrc.Read(buf)
		if nr > 0 {
			if !needPatch {
				if _, werr := pw.Write(buf[:nr]); werr != nil {
					return abortClose(werr)
				}
			} else {
				chunk := append(carry, buf[:nr]...)
				if !bgInserted {
					if bi := bytes.Index(chunk, []byte("<w:body>")); bi >= 0 {
						var patched bytes.Buffer
						patched.Grow(len(chunk) + len(bgXMLBytes))
						patched.Write(chunk[:bi])
						patched.Write(bgXMLBytes)
						patched.Write(chunk[bi:])
						chunk = patched.Bytes()
						bgInserted = true
					}
				}
				for mk, rep := range tocReplaceMap {
					if bytes.Contains(chunk, []byte(mk)) {
						chunk = bytes.ReplaceAll(chunk, []byte(mk), rep)
					}
				}
				if rerr == io.EOF {
					if _, werr := pw.Write(chunk); werr != nil {
						return abortClose(werr)
					}
					carry = nil
				} else {
					keep := maxTokLen - 1
					if keep > len(chunk) {
						keep = len(chunk)
					}
					emitLen := len(chunk) - keep
					if emitLen > 0 {
						if _, werr := pw.Write(chunk[:emitLen]); werr != nil {
							return abortClose(werr)
						}
					}
					carry = append(carry[:0], chunk[emitLen:]...)
				}
			}
		}
		if rerr == io.EOF {
			if len(carry) > 0 {
				if !bgInserted {
					if bi := bytes.Index(carry, []byte("<w:body>")); bi >= 0 {
						var patched bytes.Buffer
						patched.Write(carry[:bi])
						patched.Write(bgXMLBytes)
						patched.Write(carry[bi:])
						carry = patched.Bytes()
					}
				}
				for mk, rep := range tocReplaceMap {
					if bytes.Contains(carry, []byte(mk)) {
						carry = bytes.ReplaceAll(carry, []byte(mk), rep)
					}
				}
				if _, werr := pw.Write(carry); werr != nil {
					return abortClose(werr)
				}
			}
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
	parser.loadExtendedDocProps()
	parser.loadSettings()
	parser.loadStyles()
	parser.loadNumbering()
	prescanSecs, prescanBMs := docxStreamPrescanSections(r.pkg, parser, mainPart)
	rc, err := r.pkg.openPart(mainPart)
	if err != nil {
		return nil, fmt.Errorf("open word main part %q: %w", mainPart, err)
	}
	sc := newXMLStreamScanner(rc)
	br := &WordBlockReader{
		rc:               rc,
		sc:               sc,
		parser:           parser,
		mainPart:         mainPart,
		sections:         prescanSecs,
		prescanBookmarks: prescanBMs,
	}
	if len(prescanSecs) > 0 {
		br.curSec = prescanSecs[0]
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
	return r.NextContext(context.Background())
}

// NextContext 携带Context流式推进至下一个正文段落、表格或内容控件块，并支持取消中断
// 入参: ctx 取消Context，nil采用Background
// 返回: bool 是否成功读取到下一个正文块
func (r *WordBlockReader) NextContext(ctx context.Context) bool {
	if r == nil || r.closed || r.done || r.err != nil {
		return false
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			r.err = err
			r.done = true
			return false
		}
	}
	r.secChanged = r.pendingSecChanged
	r.pendingSecChanged = false
	if r.advanceSecOnNext {
		r.advanceSecOnNext = false
		if r.secIdx+1 < len(r.sections) {
			r.secIdx++
			r.curSec = r.sections[r.secIdx]
			r.secChanged = true
		}
	}
	if len(r.pending) > 0 {
		r.cur = r.pending[0]
		r.pending = r.pending[1:]
		r.hasCur = true
		return true
	}
	for r.depth > 0 && r.sc.next() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				r.err = err
				r.done = true
				return false
			}
		}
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
					if r.secIdx < len(r.sections) {
						r.curSec = r.sections[r.secIdx]
						r.advanceSecOnNext = true
					} else {
						r.curSec = r.parser.buildSection(*sectBreak, nil, r.curSec)
						r.secChanged = true
					}
				}
				if para == nil {
					if sectBreak != nil {
						if r.advanceSecOnNext && r.secIdx+1 < len(r.sections) {
							r.secIdx++
							r.curSec = r.sections[r.secIdx]
							r.advanceSecOnNext = false
						}
						r.pendingSecChanged = true
					}
					continue
				}
				if sectBreak != nil && len(para.Runs) == 0 && para.ListLabel == "" && para.MathPara == nil && para.LineRule == "exact" && para.LineSpacing <= 1.5 {
					if r.advanceSecOnNext && r.secIdx+1 < len(r.sections) {
						r.secIdx++
						r.curSec = r.sections[r.secIdx]
						r.advanceSecOnNext = false
					}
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
			case "altChunk":
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				subSc := newXMLScanner(raw)
				for subSc.next() {
					if (subSc.kind == xmlStart || subSc.kind == xmlSelfClose) && subSc.isLocal("altChunk") {
						if ac := r.parser.parseAltChunkElement(subSc, r.mainPart); ac != nil {
							r.cur = WordBlock{Kind: "altChunk", AltChunk: ac}
							r.hasCur = true
							return true
						}
						break
					}
				}
				continue
			case "sectPr":
				if ev == xmlSelfClose {
					if r.curSec == nil && len(r.sections) == 0 {
						spec := r.parser.parseSectPr(newXMLScanner([]byte("<w:sectPr/>")))
						r.curSec = r.parser.buildSection(spec, nil, r.curSec)
					}
					continue
				}
				raw, err := r.sc.captureElementXML()
				if err != nil {
					r.err = err
					return false
				}
				if r.curSec == nil && len(r.sections) == 0 {
					subSc := newXMLScanner(raw)
					for subSc.next() {
						if subSc.kind == xmlStart && subSc.isLocal("sectPr") {
							spec := r.parser.parseSectPr(subSc)
							r.curSec = r.parser.buildSection(spec, nil, r.curSec)
							break
						}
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
			case "sdtContent", "smartTag", "customXml":
				if ev == xmlStart {
					r.depth++
				}
				continue
			case "ins", "del", "moveTo", "moveFrom":
				if ev == xmlStart {
					revType := local
					raw, err := r.sc.captureElementXML()
					if err != nil {
						r.err = err
						return false
					}
					subSc := newXMLScanner(raw)
					for subSc.next() {
						if subSc.kind == xmlStart && subSc.isLocal(revType) {
							rev := docxParseRevisionAttr(subSc, revType)
							blks := r.parser.parseContainerBlocks(subSc, r.mainPart, nil)
							docxApplyBlockRevision(blks, rev)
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
			case "sdtPr", "sdtEndPr":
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

// ActiveBookmarks 返回流式扫描当前位置仍处于开启状态的跨段落书签名有序去重切片副本
// 返回: []string 活跃书签名切片
func (r *WordBlockReader) ActiveBookmarks() []string {
	if r == nil || r.parser == nil || len(r.parser.activeBookmarks) == 0 {
		return nil
	}
	seen := make(map[string]bool, len(r.parser.activeBookmarks))
	out := make([]string, 0, len(r.parser.activeBookmarks))
	for _, nm := range r.parser.activeBookmarks {
		if nm != "" && !seen[nm] {
			seen[nm] = true
			out = append(out, nm)
		}
	}
	sort.Strings(out)
	return out
}

// Styles 懒加载并返回文档样式定义切片只读副本
// 返回: []WordStyleDef 样式定义切片
func (r *WordBlockReader) Styles() []WordStyleDef {
	if r == nil || r.parser == nil {
		return nil
	}
	if !r.stylesLoaded {
		r.stylesCache = r.parser.exportStyleDefs()
		r.stylesLoaded = true
	}
	return append([]WordStyleDef(nil), r.stylesCache...)
}

// Lists 懒加载并返回文档编号列表定义切片只读副本
// 返回: []WordListDef 编号列表定义切片
func (r *WordBlockReader) Lists() []WordListDef {
	if r == nil || r.parser == nil {
		return nil
	}
	if !r.listsLoaded {
		r.listsCache = r.parser.exportListDefs()
		r.listsLoaded = true
	}
	return append([]WordListDef(nil), r.listsCache...)
}

// Theme 懒加载并返回文档主题定义只读副本
// 返回: *Theme 主题指针
func (r *WordBlockReader) Theme() *Theme {
	if r == nil || r.parser == nil {
		return nil
	}
	if !r.themeLoaded {
		if len(r.parser.themeRawXML) > 0 {
			if parsed, err := ParseThemeXML(r.parser.themeRawXML); err == nil {
				r.themeCache = parsed
			} else {
				r.themeCache = publicThemeFromData(r.parser.theme)
			}
		} else if r.parser.theme != nil {
			r.themeCache = publicThemeFromData(r.parser.theme)
		}
		r.themeLoaded = true
	}
	return docxCloneTheme(r.themeCache)
}

// Properties 返回文档核心、扩展与自定义元数据属性只读副本
// 返回: DocProperties 文档属性
func (r *WordBlockReader) Properties() DocProperties {
	if r == nil || r.parser == nil {
		return DocProperties{}
	}
	return docxCloneDocProperties(r.parser.props)
}

// DocVars 返回文档DOCVARIABLE变量映射表只读副本
// 返回: map[string]string 文档变量映射表
func (r *WordBlockReader) DocVars() map[string]string {
	if r == nil || r.parser == nil || len(r.parser.docVars) == 0 {
		return nil
	}
	out := make(map[string]string, len(r.parser.docVars))
	for k, v := range r.parser.docVars {
		out[k] = v
	}
	return out
}

// Protection 返回文档保护与写保护配置只读副本
// 返回: *WordProtection 保护配置指针
func (r *WordBlockReader) Protection() *WordProtection {
	if r == nil || r.parser == nil || r.parser.protection == nil {
		return nil
	}
	cp := *r.parser.protection
	cp.Password = bytes.Clone(r.parser.protection.Password)
	cp.WritePassword = bytes.Clone(r.parser.protection.WritePassword)
	return &cp
}

// Comments 懒加载并返回文档全部批注条目只读副本
// 返回: []WordComment 批注切片
func (r *WordBlockReader) Comments() []WordComment {
	if r == nil || r.parser == nil {
		return nil
	}
	if !r.commentsLoaded {
		r.commentsCache = r.parser.loadComments()
		r.commentsLoaded = true
	}
	return append([]WordComment(nil), r.commentsCache...)
}

// Footnotes 懒加载并返回文档全部脚注条目只读副本
// 返回: []WordNote 脚注切片
func (r *WordBlockReader) Footnotes() []WordNote {
	if r == nil || r.parser == nil {
		return nil
	}
	if !r.footnotesLoaded {
		r.footnotesCache = r.parser.loadFootnotes()
		r.footnotesLoaded = true
	}
	return append([]WordNote(nil), r.footnotesCache...)
}

// Endnotes 懒加载并返回文档全部尾注条目只读副本
// 返回: []WordNote 尾注切片
func (r *WordBlockReader) Endnotes() []WordNote {
	if r == nil || r.parser == nil {
		return nil
	}
	if !r.endnotesLoaded {
		r.endnotesCache = r.parser.loadEndnotes()
		r.endnotesLoaded = true
	}
	return append([]WordNote(nil), r.endnotesCache...)
}

// Bookmarks 返回文档书签表只读副本（来自轻量预扫与流式扫描结果）
// 返回: []WordBookmark 书签切片
func (r *WordBlockReader) Bookmarks() []WordBookmark {
	if r == nil {
		return nil
	}
	if len(r.prescanBookmarks) > 0 {
		return append([]WordBookmark(nil), r.prescanBookmarks...)
	}
	if r.parser == nil || len(r.parser.bookmarks) == 0 {
		return nil
	}
	return append([]WordBookmark(nil), r.parser.bookmarks...)
}

// CustomXML 懒加载并返回文档自定义XML部件切片只读副本
// 返回: []CustomXMLPart 自定义XML部件切片
func (r *WordBlockReader) CustomXML() []CustomXMLPart {
	if r == nil || r.parser == nil || r.parser.pkg == nil {
		return nil
	}
	if !r.customXMLLoaded {
		if parts, err := r.parser.pkg.customXMLParts(); err == nil {
			r.customXMLCache = parts
		}
		r.customXMLLoaded = true
	}
	return append([]CustomXMLPart(nil), r.customXMLCache...)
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
