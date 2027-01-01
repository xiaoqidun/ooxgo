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
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// DOCX流式读写固定缓冲与模板解析上限常量
const (
	docxStreamBufSize            = 32 * 1024
	docxStreamBodySpillThreshold = 2 << 20
	docxStreamMaxTagBytes        = xmlStreamMaxTokenBufSize
	docxStreamMaxSectPrBytes     = xmlStreamMaxTokenBufSize
)

// docxStreamExternalBookmarkSentinel 标识由流式BeginBookmark外部托管的跨段落书签，防止writeParagraph在段尾提前闭合
var docxStreamExternalBookmarkSentinel WordParagraph

// docxStreamExternalCommentSentinel 标识由流式BeginComment外部托管的跨段落批注，防止writeParagraph重复开闭起止标签
var docxStreamExternalCommentSentinel WordParagraph

// docxStreamAnchorEvent 记录流式表格行间扫描到的书签或批注起止事件以隔离预读锚点状态
type docxStreamAnchorEvent struct {
	kind uint8
	id   string
	name string
	cid  int
}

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

// docxStreamBodyWriter 在正文写入低于阈值时使用内存缓冲，超过阈值后自动溢出至磁盘临时文件并在建盘失败时降级至有界内存
type docxStreamBodyWriter struct {
	w              *WordStreamWriter
	spillThreshold int64
	diskFailed     bool
}

// WordStreamWriter 提供常数内存的超大DOCX流式写出器，支持明文零拷贝、模板增量流式追加与全算法流式加密
type WordStreamWriter struct {
	abortW                   *docxAbortableWriter
	cfg                      writeConfig
	sink                     *ooxmlStreamSink
	osw                      *opcStreamWriter
	bodyFile                 *os.File
	bodyMem                  *limitedMemBuffer
	bodySpill                *docxStreamBodyWriter
	bodyBuf                  *bufio.Writer
	st                       *docxWriterState
	curSec                   WordSection
	prevSec                  *WordSection
	pendingPara              *WordParagraph
	styles                   []WordStyleDef
	docDefaults              *WordDocDefaults
	latentStyles             *WordLatentStyles
	pageBackground           *ScenePaint
	footnoteProps            *WordNoteProperties
	endnoteProps             *WordNoteProperties
	footnoteSep              []WordBlock
	footnoteContSep          []WordBlock
	footnoteContNotice       []WordBlock
	endnoteSep               []WordBlock
	endnoteContSep           []WordBlock
	endnoteContNotice        []WordBlock
	mathProps                *WordMathProperties
	noLineBreaksBefore       string
	noLineBreaksAfter        string
	embeddedFonts            []WordEmbeddedFont
	customXML                []CustomXMLPart
	boundSDTs                []*WordSDT
	boundTableRepItems       map[*WordSDT][][]*WordSDT
	streamTableRepMap        map[*WordSDT]*WordSDT
	streamTableItemMap       map[*WordSDT]*WordSDT
	streamTableRepLastItem   *WordSDT
	streamTableRepLastRep    *WordSDT
	streamTableRepLastIdx    map[*WordSDT]int
	protection               *WordProtection
	theme                    *Theme
	docVars                  map[string]string
	comments                 []WordComment
	footnotes                []WordNote
	endnotes                 []WordNote
	watermarkOpts            *WordWatermarkOptions
	tocHeadings              []docxTOCHeadingEntry
	tocPlaceholders          []docxStreamTOCPlaceholder
	usedBookmarks            map[string]bool
	openBookmarks            map[string]int
	openBookmarkOrder        []string
	autoBookmarks            map[string]bool
	autoBookmarkOrder        []string
	openComments             map[int]bool
	openCommentOrder         []int
	pendingParaEndComments   []int
	inStreamTable            bool
	streamTableDef           *WordTable
	streamTableHeader        []byte
	streamTableHeaderWritten bool
	streamTableCols          []float64
	streamTableOpenRowSDTs   []*WordSDT
	tplReplacements          map[string]string
	tplSDTValues             map[string]string
	tplMailMerge             map[string]string
	tocBookmarkSeq           int
	estPage                  int
	estY                     float64
	evenOdd                  bool
	gutterTop                bool
	mirrorMargins            bool
	autoHyphenation          bool
	hyphenationZone          float64
	consecutiveHyphenLimit   int
	doNotHyphenateCaps       bool
	characterSpacingControl  string
	defaultTabStop           float64
	trackRevisions           bool
	updateFieldsOnOpen       bool
	bytesWritten             int64
	scratch                  bytes.Buffer
	flushedPartCount         int
	flushedRels              map[string]int
	flushedDefExt            map[string]bool
	writtenParts             map[string]bool
	srcReader                *Reader
	readerHeld               bool
	srcPkg                   *opcPackage
	mainPart                 string
	mainCT                   string
	tplDocTagName            string
	tplBodyTagName           string
	tplTrailingSectPr        []byte
	tplSectPrDirty           bool
	tplSettingsDirty         bool
	tplDocRels               []opcRel
	tplMaxFootnoteID         int
	tplMaxEndnoteID          int
	tplMaxCommentID          int
	protectionSet            bool
	docVarsReplace           bool
	evenOddSet               bool
	gutterTopSet             bool
	trackRevisionsSet        bool
	pageBackgroundSet        bool
	footnotePropsSet         bool
	endnotePropsSet          bool
	mathPropsSet             bool
	lineBreakRulesSet        bool
	mirrorMarginsSet         bool
	autoHyphenationSet       bool
	charSpacingSet           bool
	defaultTabStopSet        bool
	updateFieldsSet          bool
	usedRunes                map[rune]bool
	closed                   bool
	stickyErr                error
}

// docxStreamHFRef 描述模板sectPr中单个页眉或页脚引用标签
type docxStreamHFRef struct {
	isHeader bool
	kind     string
	rid      string
	rawTag   string
}

// docxStreamTemplateIDs 记录模板包XML部件中已占用的最大对象、书签、修订与段落ID
type docxStreamTemplateIDs struct {
	maxDocPrID    int
	maxBookmarkID int
	maxRevID      int
	maxParaID     uint32
}

// WordBlockReader 提供常数内存的DOCX单遍正文块流式迭代器，逐块产出段落、表格与内容控件并支持超大表格行级流式读取
type WordBlockReader struct {
	src                 *Reader
	readerHeld          bool
	rc                  io.ReadCloser
	sc                  *xmlStreamScanner
	parser              *docxParser
	mainPart            string
	cur                 WordBlock
	curSec              *WordSection
	secChanged          bool
	pendingSecChanged   bool
	hasCur              bool
	done                bool
	err                 error
	closed              bool
	inBody              bool
	depth               int
	tagStack            []string
	pending             []WordBlock
	lookaheadBlock      *WordBlock
	lookaheadSectChg    bool
	lookaheadSec        *WordSection
	lookaheadHasSec     bool
	lookaheadPendingSec bool
	lookaheadStreamTb   bool
	lookaheadComments   []int
	lookaheadBookmarks  map[string]string
	lookaheadHasMarks   bool
	skippedPreSec       *WordSection
	streamTableRows     bool
	inStreamTable       bool
	streamTblDepth      int
	streamTblStack      []string
	streamTblRowIdx     int
	streamTblPrXML      []byte
	streamTblGridXML    []byte
	pendingTblRowXML    []byte
	pendingTblRowSDT    *WordSDT
	pendingTblRowRev    *WordRevision
	pendingTblRowEvents []docxStreamAnchorEvent
	streamTblSDTDepths  []int
	streamTblSDTs       []*WordSDT
	streamTblRevDepths  []int
	streamTblRevs       []*WordRevision
	stylesLoaded        bool
	stylesCache         []WordStyleDef
	listsLoaded         bool
	listsCache          []WordListDef
	themeLoaded         bool
	themeCache          *Theme
	commentsLoaded      bool
	commentsCache       []WordComment
	footnotesLoaded     bool
	footnotesCache      []WordNote
	endnotesLoaded      bool
	endnotesCache       []WordNote
	customXMLLoaded     bool
	customXMLCache      []CustomXMLPart
	fontsLoaded         bool
	fontsCache          []WordEmbeddedFont
	cachedNSStack       []xmlNSBinding
	cachedNSRaw         []xmlStreamNSBinding
	elemBuf             bytes.Buffer
}

// docxStreamCaptureClosedElementBuf 从流式XML扫描器单遍捕获完整元素至复用缓冲并同步严格校验标签配对闭合
// 入参: sc 流式XML扫描器, dst 目标复用缓冲
// 返回: []byte 捕获的完整元素XML切片（与dst共享底层字节）, error 读取、超限、标签错位或截断EOF错误
func docxStreamCaptureClosedElementBuf(sc *xmlStreamScanner, dst *bytes.Buffer) ([]byte, error) {
	if sc.kind != xmlStart && sc.kind != xmlSelfClose {
		return nil, sc.readErr
	}
	limit := sc.captureLimit()
	if limit > 0 && sc.pos-sc.tokStart > limit {
		if sc.readErr == nil {
			sc.readErr = errXMLStreamElemTooLarge
		}
		sc.eof = true
		return nil, sc.readErr
	}
	dst.Reset()
	if sc.kind == xmlSelfClose {
		dst.Write(sc.buf[sc.tokStart:sc.pos])
		if sc.readErr != nil {
			return nil, sc.readErr
		}
		return dst.Bytes(), nil
	}
	var nameArenaBuf [256]byte
	nameArena := nameArenaBuf[:0]
	var stackBuf [32][2]int
	stack := stackBuf[:0]
	rootStart := len(nameArena)
	nameArena = append(nameArena, sc.rawName...)
	stack = append(stack, [2]int{rootStart, len(nameArena)})
	dst.Write(sc.buf[sc.tokStart:sc.pos])
	sc.capture = dst
	sc.capPos = sc.pos
	for len(stack) > 0 && sc.next() {
		pending := sc.pos - sc.capPos
		if pending < 0 {
			pending = 0
		}
		if sc.capture == nil || (limit > 0 && dst.Len() > limit-pending) {
			if sc.readErr == nil {
				sc.readErr = errXMLStreamElemTooLarge
			}
			sc.eof = true
			sc.capture = nil
			sc.capPos = 0
			return nil, sc.readErr
		}
		switch sc.kind {
		case xmlStart:
			off := len(nameArena)
			nameArena = append(nameArena, sc.rawName...)
			stack = append(stack, [2]int{off, len(nameArena)})
		case xmlEnd:
			top := stack[len(stack)-1]
			if !bytes.Equal(nameArena[top[0]:top[1]], sc.rawName) {
				sc.capture = nil
				sc.capPos = 0
				return nil, fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, string(sc.rawName))
			}
			stack = stack[:len(stack)-1]
			nameArena = nameArena[:top[0]]
		}
	}
	if sc.capture == nil {
		if sc.readErr == nil {
			sc.readErr = errXMLStreamElemTooLarge
		}
		return nil, sc.readErr
	}
	if sc.pos > sc.capPos {
		tailLen := sc.pos - sc.capPos
		if limit > 0 && dst.Len() > limit-tailLen {
			if sc.readErr == nil {
				sc.readErr = errXMLStreamElemTooLarge
			}
			sc.eof = true
			sc.capture = nil
			sc.capPos = 0
			return nil, sc.readErr
		}
		dst.Write(sc.buf[sc.capPos:sc.pos])
	}
	sc.capture = nil
	sc.capPos = 0
	if errors.Is(sc.readErr, errXMLStreamElemTooLarge) || errors.Is(sc.readErr, errXMLStreamTokenTooLarge) {
		return nil, sc.readErr
	}
	if sc.readErr != nil {
		return nil, sc.readErr
	}
	if len(stack) != 0 {
		return nil, io.ErrUnexpectedEOF
	}
	return dst.Bytes(), nil
}

// docxStreamCaptureClosedElement 从流式XML扫描器捕获当前完整元素独立副本并校验标签配对闭合（防截断EOF或错位闭合静默产出残缺XML）
// 入参: sc 流式XML扫描器
// 返回: []byte 完整元素原始XML独立字节切片, error 读取、标签不配对或截断错误
func docxStreamCaptureClosedElement(sc *xmlStreamScanner) ([]byte, error) {
	var buf bytes.Buffer
	return docxStreamCaptureClosedElementBuf(sc, &buf)
}

// docxOpenStreamFastMCE 为OpenWordBlocks打开带根级已理解mc:Ignorable零重写直通的流式MCE读取器（strict模式严格沿用完整MCE流）
// 入参: pkg OPC包指针, mainPart 主文档部件路径
// 返回: io.ReadCloser 流式MCE直通或过滤读取器, error 打开错误
func docxOpenStreamFastMCE(pkg *opcPackage, mainPart string) (io.ReadCloser, error) {
	if pkg == nil || pkg.strict {
		return pkg.openXMLPartMCE(mainPart)
	}
	rc, err := pkg.openPart(mainPart)
	if err != nil {
		return nil, err
	}
	var allOpts []mceOption
	if pkg.maxDepth != 0 || pkg.rawMaxPartBytes != 0 || pkg.maxStreamBytes != 0 {
		allOpts = make([]mceOption, 0, 2)
		if pkg.maxDepth != 0 {
			allOpts = append(allOpts, mceWithMaxDepth(pkg.maxDepth))
		}
		if effBufLim := resolveStreamXMLBufferLimit(pkg.rawMaxPartBytes, pkg.maxStreamBytes); effBufLim < 0 {
			allOpts = append(allOpts, mceWithMaxTokenBuf(-1))
		} else if effBufLim > 0 {
			allOpts = append(allOpts, mceWithMaxTokenBuf(effBufLim))
		}
	}
	return newMCEBypassReadCloser(rc, allOpts...), nil
}

// docxStreamSkipClosedElement 跳过流式XML扫描器当前元素子树并严格校验嵌套标签配对与完整闭合
// 入参: sc 流式XML扫描器
// 返回: error 读取、标签不配对或截断EOF错误
func docxStreamSkipClosedElement(sc *xmlStreamScanner) error {
	if sc.event() != xmlStart {
		return sc.err()
	}
	stack := []string{string(sc.rawName)}
	for len(stack) > 0 && sc.next() {
		switch sc.event() {
		case xmlStart:
			stack = append(stack, string(sc.rawName))
		case xmlEnd:
			endName := string(sc.rawName)
			if stack[len(stack)-1] != endName {
				return fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
			}
			stack = stack[:len(stack)-1]
		}
	}
	if err := sc.err(); err != nil {
		return err
	}
	if len(stack) > 0 {
		return io.ErrUnexpectedEOF
	}
	return nil
}

// docxOpenStreamBodyBuffer 按写出配置构造流式正文内存暂存缓冲，超阈值后由docxStreamBodyWriter自动溢盘
// 入参: cfg 写出内部配置
// 返回: *limitedMemBuffer 有界内存缓冲
func docxOpenStreamBodyBuffer(cfg writeConfig) *limitedMemBuffer {
	maxMem := int64(0)
	if cfg.maxMemoryBytes > 0 {
		maxMem = cfg.maxMemoryBytes
	}
	mem := &limitedMemBuffer{
		limit:     maxMem,
		warning:   cfg.warning,
		nextWarn:  streamMemWarnLimit,
		warnLabel: "docx stream body buffer",
	}
	if cfg.disableTempFiles && !cfg.encrypted && len(cfg.signatures) == 0 && !cfg.needsStreamPostProcess() {
		emitStreamWarning(cfg.warning, "disklessFallback", "temp files disabled by option, buffering docx body in memory")
	}
	return mem
}

// docxStreamBodySpillLimit 根据写出配置计算正文内存缓冲自动溢出至磁盘临时文件的字节阈值（0表示禁用自动溢盘）
// 入参: cfg 写出内部配置
// 返回: int64 自动溢盘字节阈值
func docxStreamBodySpillLimit(cfg writeConfig) int64 {
	if cfg.disableTempFiles {
		return 0
	}
	limit := int64(docxStreamBodySpillThreshold)
	if cfg.maxMemoryBytes > 0 && cfg.maxMemoryBytes < limit {
		limit = cfg.maxMemoryBytes
	}
	return limit
}

// docxStreamIsFinite 判断浮点数是否为有限值（非NaN且非±Inf）
// 入参: v 浮点数值
// 返回: bool 是否为有限值
func docxStreamIsFinite(v float64) bool {
	return !math.IsNaN(v) && !math.IsInf(v, 0)
}

// docxStreamResolveAuxPart 按模板主文档关系解析辅助部件实际路径，无对应部件时回退默认路径
// 入参: pkg 模板OPC包, docPart 主文档路径, relType 关系类型URI, defaultPath 默认路径
// 返回: string 规范化后的辅助部件路径
func docxStreamResolveAuxPart(pkg *opcPackage, docPart, relType, defaultPath string) string {
	if pkg != nil && docPart != "" {
		if rel, ok := pkg.firstRelByType(docPart, relType); ok {
			if target := pkg.resolveTarget(docPart, rel.Target); target != "" && pkg.hasPart(target) {
				if orig := pkg.partOriginalName(target); orig != "" {
					return orig
				}
				return cleanOPCPartPath(target)
			}
		}
	}
	return defaultPath
}

// docxStreamScanTemplateCommentIDs 扫描模板批注相关部件中已占用的paraId与durableId集合以防冲突
// 入参: pkg 模板OPC包, docPart 主文档路径, st 写出状态指针
func docxStreamScanTemplateCommentIDs(pkg *opcPackage, docPart string, st *docxWriterState) {
	if pkg == nil || st == nil {
		return
	}
	parts := []string{
		docxStreamResolveAuxPart(pkg, docPart, relTypeComments, "word/comments.xml"),
		docxStreamResolveAuxPart(pkg, docPart, docxRelTypeCommentsExtended, "word/commentsExtended.xml"),
		docxStreamResolveAuxPart(pkg, docPart, docxRelTypeCommentsIDs, "word/commentsIds.xml"),
		docxStreamResolveAuxPart(pkg, docPart, docxRelTypeCommentsExtensible, "word/commentsExtensible.xml"),
	}
	for _, part := range parts {
		if !pkg.hasPart(part) {
			continue
		}
		raw, err := pkg.readPart(part)
		if err != nil || len(raw) == 0 {
			continue
		}
		sc := newXMLScanner(raw)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			for _, attr := range []string{"w14:paraId", "w15:paraId", "w16cid:paraId", "paraId"} {
				if v := sc.attrValue(attr); v != "" {
					if valid, ok := docxIsValidHexParaID(v); ok {
						if st.usedCommentParaIDs == nil {
							st.usedCommentParaIDs = make(map[string]bool)
						}
						st.usedCommentParaIDs[valid] = true
					}
				}
			}
			for _, attr := range []string{"w16cid:durableId", "w16cex:durableId", "durableId"} {
				if v := strings.ToUpper(strings.TrimSpace(sc.attrValue(attr))); v != "" {
					if st.usedDurableIDs == nil {
						st.usedDurableIDs = make(map[string]bool)
					}
					st.usedDurableIDs[v] = true
				}
			}
		}
	}
}

// docxStreamEnsureMergedNS 提取extra根元素声明的全部命名空间前缀并补齐至orig根开标签以兼容默认命名空间合并
// 入参: orig 模板原始XML字节, extra 新生成XML字节, rootLocal 根元素本地名
// 返回: []byte 补齐命名空间前缀后的XML字节
func docxStreamEnsureMergedNS(orig, extra []byte, rootLocal string) []byte {
	orig = stripUTF8BOM(orig)
	extra = stripUTF8BOM(extra)
	if len(orig) == 0 || len(extra) == 0 {
		return orig
	}
	var extraNS [][2]string
	esc := newXMLScanner(extra)
	for esc.next() {
		if (esc.kind == xmlStart || esc.kind == xmlSelfClose) && esc.isLocal(rootLocal) {
			for _, a := range esc.attrs {
				if bytes.HasPrefix(a.name, []byte("xmlns:")) {
					extraNS = append(extraNS, [2]string{string(a.name) + "=", decodeXMLText(a.value)})
				}
			}
			break
		}
	}
	if len(extraNS) == 0 {
		return orig
	}
	pos := 0
	for pos < len(orig) {
		lt := bytes.IndexByte(orig[pos:], '<')
		if lt < 0 {
			break
		}
		tagStart := pos + lt
		gt := docxStreamFindTagEnd(orig, tagStart)
		if gt < 0 {
			break
		}
		rawTag := orig[tagStart : gt+1]
		local, isEnd, _ := docxStreamTagLocalName(rawTag)
		pos = gt + 1
		if local == "" || isEnd {
			continue
		}
		if local == rootLocal {
			tagStr := string(rawTag)
			var add bytes.Buffer
			for _, pair := range extraNS {
				if !strings.Contains(tagStr, pair[0]) {
					add.WriteByte(' ')
					add.WriteString(pair[0])
					add.WriteByte('"')
					writeXMLEscaped(&add, pair[1])
					add.WriteByte('"')
				}
			}
			if add.Len() == 0 {
				return orig
			}
			var out bytes.Buffer
			out.Grow(len(orig) + add.Len())
			out.Write(orig[:tagStart])
			if strings.HasSuffix(tagStr, "/>") {
				out.WriteString(tagStr[:len(tagStr)-2])
				out.Write(add.Bytes())
				out.WriteString("/>")
			} else {
				out.WriteString(tagStr[:len(tagStr)-1])
				out.Write(add.Bytes())
				out.WriteByte('>')
			}
			out.Write(orig[gt+1:])
			return out.Bytes()
		}
		break
	}
	return orig
}

// docxStreamMergePeopleXML 将新生成的<w15:person>按author去重追加合并入模板word/people.xml并补齐命名空间前缀
// 入参: orig 模板原始people.xml字节, extra 新生成的people.xml字节
// 返回: []byte 合并去重后的people.xml字节
func docxStreamMergePeopleXML(orig, extra []byte) []byte {
	orig = stripUTF8BOM(orig)
	extra = stripUTF8BOM(extra)
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	existing := make(map[string]bool)
	osc := newXMLScanner(orig)
	for osc.next() {
		if (osc.kind == xmlStart || osc.kind == xmlSelfClose) && osc.isLocal("person") {
			if a := osc.attrValue("w15:author"); a != "" {
				existing[a] = true
			} else if a := osc.attrValue("author"); a != "" {
				existing[a] = true
			}
		}
	}
	var addBuf bytes.Buffer
	esc := newXMLScanner(extra)
	depth := 0
	for esc.next() {
		switch esc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && esc.isLocal("person") {
				a := esc.attrValue("w15:author")
				if a == "" {
					a = esc.attrValue("author")
				}
				st := esc.tagStart
				if esc.kind == xmlStart {
					esc.skipElement()
				}
				ed := esc.pos
				if a != "" && !existing[a] && st >= 0 && ed > st && ed <= len(extra) {
					existing[a] = true
					addBuf.Write(extra[st:ed])
				}
				continue
			}
			if esc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth > 0 {
				depth--
			}
		}
	}
	if addBuf.Len() == 0 {
		return orig
	}
	origExp := docxStreamEnsureMergedNS(docxStreamExpandSelfClosingRoot(orig, "people"), extra, "people")
	closeIdx := docxStreamFindClosingTag(origExp, "people")
	if closeIdx < 0 {
		return orig
	}
	var out bytes.Buffer
	out.Grow(len(origExp) + addBuf.Len())
	out.Write(origExp[:closeIdx])
	out.Write(addBuf.Bytes())
	out.Write(origExp[closeIdx:])
	return out.Bytes()
}

// NewWordStreamWriter 创建面向任意目标流的DOCX常数内存流式写出器（支持加密、元数据与额外部件选项）
// 入参: w 目标输出流, opts 写出选项列表
// 返回: *WordStreamWriter 流式写出器实例, error 创建或初始化错误
func NewWordStreamWriter(w io.Writer, opts ...WriteOption) (*WordStreamWriter, error) {
	if w == nil {
		return nil, ErrNilArgument
	}
	cfg := applyWriteOptions(opts)
	if err := cfg.validate(); err != nil {
		clear(cfg.encryption.Password)
		return nil, err
	}
	abortW := &docxAbortableWriter{w: w}
	sink, err := newOOXMLStreamSink(abortW, cfg)
	if err != nil {
		clear(cfg.encryption.Password)
		return nil, err
	}
	bodyMem := docxOpenStreamBodyBuffer(cfg)
	osw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		osw.setCompressionLevel(cfg.compressionLevel)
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
		emittedComments: make(map[int]bool),
		activeComments:  make(map[int]bool),
		activeBookmarks: make(map[string]int),
	}
	sw := &WordStreamWriter{
		abortW:         abortW,
		cfg:            cfg,
		sink:           sink,
		osw:            osw,
		bodyMem:        bodyMem,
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
	}
	sw.bodySpill = &docxStreamBodyWriter{w: sw, spillThreshold: docxStreamBodySpillLimit(cfg)}
	sw.bodyBuf = bufio.NewWriterSize(sw.bodySpill, docxStreamBufSize)
	if _, err := sw.bodyBuf.WriteString(docxXMLHeader + `<w:document` + docxRootXMLNS + `><w:body>`); err != nil {
		if sw.bodyFile != nil {
			name := sw.bodyFile.Name()
			_ = sw.bodyFile.Close()
			_ = os.Remove(name)
		}
		abortW.aborted = true
		sink.Abort()
		clear(cfg.encryption.Password)
		return nil, err
	}
	return sw, nil
}

// NewWordStreamWriterFromReader 基于既有DOCX模板Reader创建模板增量流式写出器，原样保留全部未受管部件并以常数内存向正文尾部追加新块
// 入参: w 目标输出流, src 源DOCX模板Reader（须保持打开直至写出器Close完成）, opts 写出选项列表
// 返回: *WordStreamWriter 模板增量流式写出器实例, error 创建、格式或流式读取错误
func NewWordStreamWriterFromReader(w io.Writer, src *Reader, opts ...WriteOption) (*WordStreamWriter, error) {
	if w == nil || src == nil {
		return nil, ErrNilArgument
	}
	cfg := applyWriteOptions(opts)
	if err := cfg.validate(); err != nil {
		clear(cfg.encryption.Password)
		return nil, err
	}
	if !src.acquireRead() {
		clear(cfg.encryption.Password)
		return nil, os.ErrClosed
	}
	keepHeld := false
	defer func() {
		if !keepHeld {
			src.releaseRead()
		}
	}()
	if src.format != FormatDOCX || src.pkg == nil {
		clear(cfg.encryption.Password)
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
	sink, err := newOOXMLStreamSink(abortW, cfg)
	if err != nil {
		clear(cfg.encryption.Password)
		return nil, err
	}
	bodyMem := docxOpenStreamBodyBuffer(cfg)
	sw := &WordStreamWriter{
		abortW:         abortW,
		cfg:            cfg,
		sink:           sink,
		bodyMem:        bodyMem,
		usedBookmarks:  make(map[string]bool),
		tocBookmarkSeq: 100001,
		estPage:        1,
		flushedRels:    make(map[string]int),
		flushedDefExt:  make(map[string]bool),
		writtenParts:   make(map[string]bool),
		srcReader:      src,
		srcPkg:         src.pkg,
		mainPart:       mainPart,
		mainCT:         mainCT,
	}
	sw.bodySpill = &docxStreamBodyWriter{w: sw, spillThreshold: docxStreamBodySpillLimit(cfg)}
	cleanupFail := func(e error) (*WordStreamWriter, error) {
		if sw.bodyFile != nil {
			name := sw.bodyFile.Name()
			_ = sw.bodyFile.Close()
			sw.bodyFile = nil
			_ = os.Remove(name)
		}
		abortW.aborted = true
		sink.Abort()
		clear(cfg.encryption.Password)
		return nil, e
	}
	osw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		osw.setCompressionLevel(cfg.compressionLevel)
	}
	bw := bufio.NewWriterSize(sw.bodySpill, docxStreamBufSize)
	sw.osw = osw
	sw.bodyBuf = bw
	rc, err := src.pkg.openPart(mainPart)
	if err != nil {
		return cleanupFail(fmt.Errorf("open template main part %q: %w", mainPart, err))
	}
	sectPrLim, tagLim := int64(0), int64(0)
	if cfg.maxMemoryBytes < 0 {
		sectPrLim, tagLim = -1, -1
	} else {
		if cfg.maxMemoryBytes > docxStreamMaxSectPrBytes {
			sectPrLim = cfg.maxMemoryBytes
		}
		if cfg.maxMemoryBytes > docxStreamMaxTagBytes {
			tagLim = cfg.maxMemoryBytes
		}
	}
	trailingSectPr, tplDocTag, tplBodyTag, tplIDs, err := docxStreamCopyTemplateBodyWithLimits(rc, bw, sectPrLim, tagLim)
	_ = rc.Close()
	if err != nil {
		return cleanupFail(err)
	}
	curSec := docxDefaultSection()
	curSec.ExplicitDifferentFirst = true
	curSec.ExplicitDifferentOddEven = true
	tplSettingsParser := &docxParser{pkg: src.pkg, mainPart: mainPart, theme: builtinDefaultTheme, docVars: make(map[string]string), defaultTabStop: docxDefaultTabStop}
	tplSettingsParser.loadSettings()
	if len(trailingSectPr) > 0 {
		p := &docxParser{pkg: src.pkg, mainPart: mainPart, theme: builtinDefaultTheme}
		subSc := newXMLScanner(trailingSectPr)
		for subSc.next() {
			if (subSc.kind == xmlStart || subSc.kind == xmlSelfClose) && subSc.isLocal("sectPr") {
				sp := p.parseSectPr(subSc)
				curSec = docxNormalizeSection(WordSection{
					PageWidth:                sp.pageWidth,
					PageHeight:               sp.pageHeight,
					Landscape:                sp.landscape,
					MarginTop:                sp.marginTop,
					MarginBottom:             sp.marginBottom,
					MarginLeft:               sp.marginLeft,
					MarginRight:              sp.marginRight,
					HasMargins:               sp.hasMargins,
					HeaderDist:               sp.headerDist,
					FooterDist:               sp.footerDist,
					DifferentFirst:           sp.differentFirst,
					ExplicitDifferentFirst:   true,
					DifferentOddEven:         tplSettingsParser.evenOddHeaders,
					ExplicitDifferentOddEven: true,
					SectionType:              sp.sectionType,
					Gutter:                   sp.gutter,
					GutterTop:                sp.gutterTop,
					Columns:                  sp.columns,
					PageNumStart:             sp.pageNumStart,
					HasPageNumStart:          sp.hasPageNumStart,
					PageNumFormat:            sp.pageNumFormat,
					PageBorders:              sp.pageBorders,
					DocGrid:                  sp.docGrid,
					TextDirection:            sp.textDirection,
					VerticalAlign:            sp.verticalAlign,
					RTL:                      sp.bidi,
					FootnoteProperties:       sp.footnoteProps,
					EndnoteProperties:        sp.endnoteProps,
					LineNumbers:              sp.lineNumbers,
				})
				break
			}
		}
	} else {
		curSec.DifferentOddEven = tplSettingsParser.evenOddHeaders
	}
	tplNumPart := docxStreamResolveAuxPart(src.pkg, mainPart, docxRelTypeNumbering, "word/numbering.xml")
	tplFNPart := docxStreamResolveAuxPart(src.pkg, mainPart, relTypeFootnotes, "word/footnotes.xml")
	tplENPart := docxStreamResolveAuxPart(src.pkg, mainPart, relTypeEndnotes, "word/endnotes.xml")
	tplCMPart := docxStreamResolveAuxPart(src.pkg, mainPart, relTypeComments, "word/comments.xml")
	tplFTPart := docxStreamResolveAuxPart(src.pkg, mainPart, docxRelTypeFontTable, "word/fontTable.xml")
	tplSetPart := docxStreamResolveAuxPart(src.pkg, mainPart, docxRelTypeSettings, "word/settings.xml")
	tplStyPart := docxStreamResolveAuxPart(src.pkg, mainPart, docxRelTypeStyles, "word/styles.xml")
	maxAbsID, maxNumID := docxStreamScanTemplateNumberingIDsPart(src.pkg, tplNumPart)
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
		emittedComments: make(map[int]bool),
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
	st.reserveSrcPartRelIDs(mainPart, nil)
	for _, auxPart := range []string{tplFNPart, tplENPart, tplCMPart, tplFTPart, tplNumPart, tplSetPart, tplStyPart} {
		cleanAux := cleanOPCPartPath(auxPart)
		st.reserveSrcPartRelIDs(cleanAux, nil)
		if auxRels, aerr := src.pkg.partRelsList(cleanAux); aerr == nil {
			auxMax := 0
			for _, rel := range auxRels {
				if n := docxStreamParseTrailingInt(rel.ID); n > auxMax {
					auxMax = n
				}
			}
			if auxMax > 0 {
				st.partRelSeq[cleanAux] = auxMax
			}
		}
	}
	docxStreamApplyTemplateIDs(st, tplIDs)
	docxStreamScanTemplateMaxIDs(src.pkg, st)
	docxStreamScanTemplateCommentIDs(src.pkg, mainPart, st)
	tplMaxFN := docxStreamScanTemplateMaxNoteID(src.pkg, tplFNPart, "footnote")
	tplMaxEN := docxStreamScanTemplateMaxNoteID(src.pkg, tplENPart, "endnote")
	tplMaxCM := docxStreamScanTemplateMaxNoteID(src.pkg, tplCMPart, "comment")
	keepHeld = true
	sw.st = st
	sw.curSec = curSec
	sw.readerHeld = true
	sw.tplDocTagName = tplDocTag
	sw.tplBodyTagName = tplBodyTag
	sw.tplTrailingSectPr = trailingSectPr
	sw.tplDocRels = tplDocRels
	sw.tplMaxFootnoteID = tplMaxFN
	sw.tplMaxEndnoteID = tplMaxEN
	sw.tplMaxCommentID = tplMaxCM
	return sw, nil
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

// docxStreamCollectXMLTagMaxIDs 从单个XML起始或自闭合标签中采集最大对象、书签、修订与段落ID
// 入参: rawTag 原始XML标签字节, local 标签本地名, ids 模板ID统计结构指针
func docxStreamCollectXMLTagMaxIDs(rawTag []byte, local string, ids *docxStreamTemplateIDs) {
	if ids == nil || len(rawTag) < 4 {
		return
	}
	hasParaID := bytes.Contains(rawTag, []byte("paraId"))
	kind := 0
	switch local {
	case "docPr", "cNvPr":
		kind = 1
	case "bookmarkStart":
		kind = 2
	case "ins", "del", "moveTo", "moveFrom", "rPrChange", "pPrChange", "tblPrChange", "trPrChange", "tcPrChange", "sectPrChange", "cellIns", "cellDel", "cellMerge", "tblGridChange":
		kind = 3
	}
	if kind == 0 && !hasParaID {
		return
	}
	sc := newXMLScanner(rawTag)
	if !sc.next() {
		return
	}
	if kind != 0 {
		if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && v > 0 {
			iv := int(v)
			switch kind {
			case 1:
				if iv > ids.maxDocPrID {
					ids.maxDocPrID = iv
				}
			case 2:
				if iv > ids.maxBookmarkID {
					ids.maxBookmarkID = iv
				}
			case 3:
				if iv > ids.maxRevID {
					ids.maxRevID = iv
				}
			}
		}
	}
	if hasParaID {
		if pv := strings.TrimSpace(sc.attrValue("paraId")); pv != "" {
			if u, err := strconv.ParseUint(pv, 16, 32); err == nil && uint32(u) > ids.maxParaID {
				ids.maxParaID = uint32(u)
			}
		}
	}
}

// docxStreamScanXMLMaxIDs 扫描完整XML部件中已占用的最大对象、书签、修订与段落ID
// 入参: data XML原始字节切片, ids 模板ID统计结构指针
func docxStreamScanXMLMaxIDs(data []byte, ids *docxStreamTemplateIDs) {
	if len(data) == 0 || ids == nil {
		return
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if pv := strings.TrimSpace(sc.attrValue("paraId")); pv != "" {
			if u, err := strconv.ParseUint(pv, 16, 32); err == nil && uint32(u) > ids.maxParaID {
				ids.maxParaID = uint32(u)
			}
		}
		switch string(sc.local) {
		case "docPr", "cNvPr":
			if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && int(v) > ids.maxDocPrID {
				ids.maxDocPrID = int(v)
			}
		case "bookmarkStart":
			if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && int(v) > ids.maxBookmarkID {
				ids.maxBookmarkID = int(v)
			}
		case "ins", "del", "moveTo", "moveFrom", "rPrChange", "pPrChange", "tblPrChange", "trPrChange", "tcPrChange", "sectPrChange", "cellIns", "cellDel", "cellMerge", "tblGridChange":
			if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && int(v) > ids.maxRevID {
				ids.maxRevID = int(v)
			}
		}
	}
}

// docxStreamApplyTemplateIDs 将扫描到的模板最大ID下界应用至流式写出状态以杜绝新旧ID碰撞
// 入参: st 流式写出状态指针, ids 模板最大ID统计值
func docxStreamApplyTemplateIDs(st *docxWriterState, ids docxStreamTemplateIDs) {
	if st == nil {
		return
	}
	if ids.maxDocPrID >= st.nextDocPrID {
		st.nextDocPrID = ids.maxDocPrID + 1
	}
	if ids.maxBookmarkID >= st.nextBookmarkID {
		st.nextBookmarkID = ids.maxBookmarkID + 1
	}
	if ids.maxRevID >= st.nextRevID {
		st.nextRevID = ids.maxRevID + 1
	}
	if ids.maxParaID >= st.nextParaID && ids.maxParaID < 0xFFFFFFFE {
		st.nextParaID = ids.maxParaID + 1
	}
}

// docxStreamScanTemplateMaxIDs 扫描模板OPC包内现有媒体、图表、嵌入、图示、页眉页脚、控件、altChunk、字体部件及XML最大ID以防追加冲突
// 入参: pkg 模板OPC包, st 流式写出状态指针
func docxStreamScanTemplateMaxIDs(pkg *opcPackage, st *docxWriterState) {
	if pkg == nil || st == nil {
		return
	}
	var auxIDs docxStreamTemplateIDs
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
			if strings.HasSuffix(low, ".xml") {
				if raw, err := pkg.readPart(name); err == nil && len(raw) > 0 {
					docxStreamScanXMLMaxIDs(raw, &auxIDs)
				}
			}
		case strings.HasPrefix(low, "word/footer"):
			if n > st.nextFooterID {
				st.nextFooterID = n
			}
			if strings.HasSuffix(low, ".xml") {
				if raw, err := pkg.readPart(name); err == nil && len(raw) > 0 {
					docxStreamScanXMLMaxIDs(raw, &auxIDs)
				}
			}
		case strings.HasPrefix(low, "word/fonts/"):
			if n > st.nextFontID {
				st.nextFontID = n
			}
		case strings.HasPrefix(low, "word/activex/"):
			if n > st.nextControlID {
				st.nextControlID = n
			}
		case strings.HasPrefix(low, "word/afchunk"):
			if n > st.nextAltChunkID {
				st.nextAltChunkID = n
			}
		case strings.HasPrefix(low, "word/ink/"):
			if n > st.nextContentPartID {
				st.nextContentPartID = n
			}
		case low == "word/comments.xml" || low == "word/commentsextended.xml" || low == "word/footnotes.xml" || low == "word/endnotes.xml":
			if raw, err := pkg.readPart(name); err == nil && len(raw) > 0 {
				docxStreamScanXMLMaxIDs(raw, &auxIDs)
			}
		}
	}
	docxStreamApplyTemplateIDs(st, auxIDs)
}

// docxStreamScanTemplateNumberingIDsPart 扫描模板指定编号部件中已占用的最大abstractNumId与numId
// 入参: pkg 模板OPC包, partPath 编号部件路径
// 返回: int 最大abstractNumId, int 最大numId
func docxStreamScanTemplateNumberingIDsPart(pkg *opcPackage, partPath string) (int, int) {
	if pkg == nil || partPath == "" || !pkg.hasPart(partPath) {
		return 0, 0
	}
	data, err := pkg.readPart(partPath)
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
	orig = stripUTF8BOM(orig)
	extra = stripUTF8BOM(extra)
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
	origExpanded := docxStreamEnsureMergedNS(docxStreamExpandSelfClosingRoot(orig, "fonts"), extra, "fonts")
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

// docxStreamTagRawName 提取XML起始或结束标签的完整限定名（含可选命名空间前缀）
// 入参: tag 原始尖括号标签字节切片
// 返回: string 标签限定名
func docxStreamTagRawName(tag []byte) string {
	if len(tag) < 3 || tag[0] != '<' {
		return ""
	}
	i := 1
	if tag[i] == '?' || tag[i] == '!' {
		return ""
	}
	if tag[i] == '/' {
		i++
	}
	start := i
	for i < len(tag) && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\n' && tag[i] != '\r' && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	if i <= start {
		return ""
	}
	return string(tag[start:i])
}

// docxStreamCopyTemplateBody 以常数内存逐标签流式拷贝模板document.xml至</w:body>前，同时统计模板最大ID并剥离返回末尾直接子元素<w:sectPr>与根/正文标签限定名
// 入参: src 模板document.xml可读流, dst 目标缓冲写出器
// 返回: []byte 剥离出的模板末尾<w:sectPr>原始XML字节, string 根document标签限定名, string 正文body标签限定名, docxStreamTemplateIDs 扫描到的模板最大ID, error 流读取或写入错误
func docxStreamCopyTemplateBody(src io.Reader, dst *bufio.Writer) ([]byte, string, string, docxStreamTemplateIDs, error) {
	return docxStreamCopyTemplateBodyWithLimits(src, dst, 0, 0)
}

// docxStreamCopyTemplateBodyWithLimits 按可配置sectPr与标签字节上限流式拷贝模板document.xml（0采用默认上限，负值放开）
// 入参: src 模板document.xml可读流, dst 目标缓冲写出器, maxSectPrBytes sectPr缓存上限, maxTagBytes 单标签缓存上限
// 返回: []byte 剥离出的模板末尾<w:sectPr>原始XML字节, string 根document标签限定名, string 正文body标签限定名, docxStreamTemplateIDs 扫描到的模板最大ID, error 流读取或写入错误
func docxStreamCopyTemplateBodyWithLimits(src io.Reader, dst *bufio.Writer, maxSectPrBytes, maxTagBytes int64) ([]byte, string, string, docxStreamTemplateIDs, error) {
	var tplIDs docxStreamTemplateIDs
	sectPrLimit := int64(docxStreamMaxSectPrBytes)
	if maxSectPrBytes < 0 {
		sectPrLimit = 0
	} else if maxSectPrBytes > 0 {
		sectPrLimit = maxSectPrBytes
	}
	tagLimit := int64(docxStreamMaxTagBytes)
	if maxTagBytes < 0 {
		tagLimit = 0
	} else if maxTagBytes > 0 {
		tagLimit = maxTagBytes
	}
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
	docTagName := "w:document"
	bodyTagName := "w:body"
	appendSectPr := func(p []byte) error {
		if len(p) == 0 {
			return nil
		}
		if sectPrLimit > 0 && int64(pendingSectPr.Len())+int64(len(p)) > sectPrLimit {
			return fmt.Errorf("%w: template sectPr exceeds size limit", ErrLimitExceeded)
		}
		pendingSectPr.Write(p)
		return nil
	}
	writeOut := func(p []byte) error {
		if len(p) == 0 {
			return nil
		}
		if capturingSectPr {
			return appendSectPr(p)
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
	appendTagByte := func(b byte) error {
		if tagLimit > 0 && int64(tagBuf.Len()) >= tagLimit {
			return fmt.Errorf("%w: template xml tag exceeds size limit", ErrLimitExceeded)
		}
		tagBuf.WriteByte(b)
		return nil
	}
	readTagByte := func() (byte, error) {
		cb, cerr := br.ReadByte()
		if cerr != nil {
			if errors.Is(cerr, io.EOF) {
				return 0, io.ErrUnexpectedEOF
			}
			return 0, cerr
		}
		if lerr := appendTagByte(cb); lerr != nil {
			return 0, lerr
		}
		return cb, nil
	}
	for {
		chunk, err := br.ReadSlice('<')
		if len(chunk) > 0 {
			hasLT := chunk[len(chunk)-1] == '<'
			textPart := chunk
			if hasLT {
				textPart = chunk[:len(chunk)-1]
			}
			if werr := writeOut(textPart); werr != nil {
				return nil, docTagName, bodyTagName, tplIDs, werr
			}
			if !hasLT {
				if err == bufio.ErrBufferFull {
					continue
				}
				if err == io.EOF {
					break
				}
				return nil, docTagName, bodyTagName, tplIDs, err
			}
			tagBuf.Reset()
			tagBuf.WriteByte('<')
			inQuote := byte(0)
			for {
				b, rerr := readTagByte()
				if rerr != nil {
					return nil, docTagName, bodyTagName, tplIDs, rerr
				}
				if tagBuf.Len() == 2 && b == '?' {
					for {
						if _, cerr := readTagByte(); cerr != nil {
							return nil, docTagName, bodyTagName, tplIDs, cerr
						}
						if tagBuf.Len() >= 4 && bytes.HasSuffix(tagBuf.Bytes(), []byte("?>")) {
							break
						}
					}
					break
				}
				if tagBuf.Len() == 2 && b == '!' {
					b3, cerr := readTagByte()
					if cerr != nil {
						return nil, docTagName, bodyTagName, tplIDs, cerr
					}
					if b3 == '-' {
						b4, cerr := readTagByte()
						if cerr != nil {
							return nil, docTagName, bodyTagName, tplIDs, cerr
						}
						if b4 == '-' {
							for {
								if _, cerr := readTagByte(); cerr != nil {
									return nil, docTagName, bodyTagName, tplIDs, cerr
								}
								if tagBuf.Len() >= 7 && bytes.HasSuffix(tagBuf.Bytes(), []byte("-->")) {
									break
								}
							}
							break
						}
						if b4 == '>' {
							break
						}
						b3 = b4
					}
					bracketDepth := 0
					declQuote := byte(0)
					inDeclComment := false
					inDeclPI := false
					commentStartLen := 0
					piStartLen := 0
					if b3 == '>' {
						break
					} else if b3 == '[' {
						bracketDepth = 1
					} else if b3 == '"' || b3 == '\'' {
						declQuote = b3
					}
					for {
						cb, cerr := readTagByte()
						if cerr != nil {
							return nil, docTagName, bodyTagName, tplIDs, cerr
						}
						if inDeclComment {
							if tagBuf.Len()-commentStartLen >= 7 && bytes.HasSuffix(tagBuf.Bytes(), []byte("-->")) {
								inDeclComment = false
							}
							continue
						}
						if inDeclPI {
							if tagBuf.Len()-piStartLen >= 4 && bytes.HasSuffix(tagBuf.Bytes(), []byte("?>")) {
								inDeclPI = false
							}
							continue
						}
						if declQuote != 0 {
							if cb == declQuote {
								declQuote = 0
							}
							continue
						}
						if bracketDepth == 1 && tagBuf.Len() == 9 && bytes.Equal(tagBuf.Bytes(), []byte("<![CDATA[")) {
							for {
								if _, cerr := readTagByte(); cerr != nil {
									return nil, docTagName, bodyTagName, tplIDs, cerr
								}
								if tagBuf.Len() >= 12 && bytes.HasSuffix(tagBuf.Bytes(), []byte("]]>")) {
									break
								}
							}
							break
						}
						if bracketDepth > 0 && bytes.HasSuffix(tagBuf.Bytes(), []byte("<!--")) {
							inDeclComment = true
							commentStartLen = tagBuf.Len() - 4
							continue
						}
						if bracketDepth > 0 && bytes.HasSuffix(tagBuf.Bytes(), []byte("<?")) {
							inDeclPI = true
							piStartLen = tagBuf.Len() - 2
							continue
						}
						if cb == '"' || cb == '\'' {
							declQuote = cb
							continue
						}
						if cb == '[' {
							bracketDepth++
							continue
						}
						if cb == ']' && bracketDepth > 0 {
							bracketDepth--
							continue
						}
						if cb == '>' && bracketDepth == 0 {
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
			if !isEnd && local != "" {
				docxStreamCollectXMLTagMaxIDs(rawTag, local, &tplIDs)
			}
			if !rootSeen && local == "document" && !isEnd {
				rootSeen = true
				if rn := docxStreamTagRawName(rawTag); rn != "" {
					docTagName = rn
				}
				enriched := docxStreamEnsureRootXMLNS(rawTag)
				if _, werr := dst.Write(enriched); werr != nil {
					return nil, docTagName, bodyTagName, tplIDs, werr
				}
				continue
			}
			if !inBody {
				if local == "body" && !isEnd {
					inBody = true
					bodyDepth = 1
					if rn := docxStreamTagRawName(rawTag); rn != "" {
						bodyTagName = rn
					}
					if isSelf {
						if _, werr := dst.WriteString("<" + bodyTagName + ">"); werr != nil {
							return nil, docTagName, bodyTagName, tplIDs, werr
						}
						return nil, docTagName, bodyTagName, tplIDs, nil
					}
				}
				if _, werr := dst.Write(rawTag); werr != nil {
					return nil, docTagName, bodyTagName, tplIDs, werr
				}
				continue
			}
			if capturingSectPr {
				if serr := appendSectPr(rawTag); serr != nil {
					return nil, docTagName, bodyTagName, tplIDs, serr
				}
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
					return bytes.Clone(pendingSectPr.Bytes()), docTagName, bodyTagName, tplIDs, nil
				}
				if _, werr := dst.Write(rawTag); werr != nil {
					return nil, docTagName, bodyTagName, tplIDs, werr
				}
				continue
			}
			if bodyDepth == 1 && local == "sectPr" {
				if werr := flushPendingSectPr(); werr != nil {
					return nil, docTagName, bodyTagName, tplIDs, werr
				}
				if serr := appendSectPr(rawTag); serr != nil {
					return nil, docTagName, bodyTagName, tplIDs, serr
				}
				if !isSelf {
					capturingSectPr = true
					sectPrDepth = 1
				}
				continue
			}
			if bodyDepth == 1 && local != "" {
				if werr := flushPendingSectPr(); werr != nil {
					return nil, docTagName, bodyTagName, tplIDs, werr
				}
			}
			if !isSelf && local != "" {
				bodyDepth++
			}
			if _, werr := dst.Write(rawTag); werr != nil {
				return nil, docTagName, bodyTagName, tplIDs, werr
			}
		} else {
			if err == io.EOF {
				break
			}
			if err != nil {
				return nil, docTagName, bodyTagName, tplIDs, err
			}
		}
	}
	if !inBody {
		return nil, docTagName, bodyTagName, tplIDs, fmt.Errorf("template document missing <w:body>")
	}
	return bytes.Clone(pendingSectPr.Bytes()), docTagName, bodyTagName, tplIDs, nil
}

// docxStreamMergeNumberingXML 按CT_Numbering Schema顺序将新列表定义合并插入模板word/numbering.xml（abstractNum在首个num前，num在结尾前，并补齐根命名空间）
// 入参: orig 模板原始numbering.xml字节, extra 新生成的numbering.xml字节
// 返回: []byte 合并后的numbering.xml字节
func docxStreamMergeNumberingXML(orig, extra []byte) []byte {
	orig = stripUTF8BOM(orig)
	extra = stripUTF8BOM(extra)
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	origExpanded := docxStreamEnsureMergedNS(docxStreamEnsureRootTagXMLNS(docxStreamExpandSelfClosingRoot(orig, "numbering"), "numbering"), extra, "numbering")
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

// docxStreamMergeNotesXML 将新生成的正ID脚注或尾注及可选自定义分隔线安全合并入模板已有footnotes.xml或endnotes.xml
// 入参: orig 模板原始XML字节, extra 新生成的完整XML字节, rootLocal 根元素本地名, itemLocal 条目元素本地名, replaceSep 是否替换分隔线, replaceContSep 是否替换续页分隔线, replaceContNotice 是否替换续注提示
// 返回: []byte 合并后的完整XML字节切片
func docxStreamMergeNotesXML(orig, extra []byte, rootLocal, itemLocal string, replaceSep, replaceContSep, replaceContNotice bool) []byte {
	orig = stripUTF8BOM(orig)
	extra = stripUTF8BOM(extra)
	if len(orig) == 0 {
		return extra
	}
	if len(extra) == 0 {
		return orig
	}
	origExp := docxStreamEnsureMergedNS(docxStreamEnsureRootTagXMLNS(docxStreamExpandSelfClosingRoot(orig, rootLocal), rootLocal), extra, rootLocal)
	var sepElem, contSepElem, contNoticeElem []byte
	var normalNotes bytes.Buffer
	scExtra := newXMLScanner(extra)
	depth := 0
	for scExtra.next() {
		switch scExtra.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && scExtra.isLocal(itemLocal) {
				typ := strings.TrimSpace(scExtra.attrValue("type"))
				st := scExtra.tagStart
				if scExtra.kind == xmlStart {
					scExtra.skipElement()
				}
				ed := scExtra.pos
				if st >= 0 && ed > st && ed <= len(extra) {
					elem := extra[st:ed]
					switch typ {
					case "separator":
						sepElem = elem
					case "continuationSeparator":
						contSepElem = elem
					case "continuationNotice":
						contNoticeElem = elem
					default:
						normalNotes.Write(elem)
					}
				}
				continue
			}
			if scExtra.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth > 0 {
				depth--
			}
		}
	}
	if normalNotes.Len() == 0 && (!replaceSep || len(sepElem) == 0) && (!replaceContSep || len(contSepElem) == 0) && (!replaceContNotice || len(contNoticeElem) == 0) {
		return orig
	}
	type noteSpan struct {
		start int
		end   int
		rep   []byte
	}
	var spans []noteSpan
	rootOpenEnd := -1
	rootCloseStart := -1
	wroteSep, wroteContSep, wroteContNotice := false, false, false
	scOrig := newXMLScanner(origExp)
	depth = 0
	for scOrig.next() {
		switch scOrig.kind {
		case xmlStart, xmlSelfClose:
			if depth == 0 && scOrig.isLocal(rootLocal) {
				if scOrig.kind == xmlStart {
					rootOpenEnd = scOrig.pos
					depth++
				}
				continue
			}
			if depth == 1 && scOrig.isLocal(itemLocal) {
				typ := strings.TrimSpace(scOrig.attrValue("type"))
				st := scOrig.tagStart
				if scOrig.kind == xmlStart {
					scOrig.skipElement()
				}
				ed := scOrig.pos
				switch typ {
				case "separator":
					if replaceSep && len(sepElem) > 0 {
						spans = append(spans, noteSpan{start: st, end: ed, rep: sepElem})
						wroteSep = true
					}
				case "continuationSeparator":
					if replaceContSep && len(contSepElem) > 0 {
						spans = append(spans, noteSpan{start: st, end: ed, rep: contSepElem})
						wroteContSep = true
					}
				case "continuationNotice":
					if replaceContNotice && len(contNoticeElem) > 0 {
						spans = append(spans, noteSpan{start: st, end: ed, rep: contNoticeElem})
						wroteContNotice = true
					}
				}
				continue
			}
			if scOrig.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth > 0 {
				depth--
				if depth == 0 && scOrig.isLocal(rootLocal) {
					rootCloseStart = scOrig.tagStart
				}
			}
		}
	}
	if rootOpenEnd < 0 || rootCloseStart < rootOpenEnd {
		closeIdx := docxStreamFindClosingTag(origExp, rootLocal)
		if closeIdx < 0 {
			return orig
		}
		rootCloseStart = closeIdx
	}
	var headInsert bytes.Buffer
	if replaceSep && !wroteSep && len(sepElem) > 0 {
		headInsert.Write(sepElem)
	}
	if replaceContSep && !wroteContSep && len(contSepElem) > 0 {
		headInsert.Write(contSepElem)
	}
	if replaceContNotice && !wroteContNotice && len(contNoticeElem) > 0 {
		headInsert.Write(contNoticeElem)
	}
	var out bytes.Buffer
	out.Grow(len(origExp) + headInsert.Len() + normalNotes.Len() + 128)
	cursor := 0
	if headInsert.Len() > 0 && rootOpenEnd >= 0 {
		out.Write(origExp[:rootOpenEnd])
		out.Write(headInsert.Bytes())
		cursor = rootOpenEnd
	}
	for _, sp := range spans {
		if sp.start > cursor && sp.start <= len(origExp) {
			out.Write(origExp[cursor:sp.start])
		}
		out.Write(sp.rep)
		if sp.end > cursor {
			cursor = sp.end
		}
	}
	if rootCloseStart > cursor && rootCloseStart <= len(origExp) {
		out.Write(origExp[cursor:rootCloseStart])
		cursor = rootCloseStart
	}
	out.Write(normalNotes.Bytes())
	if cursor < len(origExp) {
		out.Write(origExp[cursor:])
	}
	return out.Bytes()
}

// docxStreamMergeRootInnerXML 将extra根元素内全部子元素追加合并到模板orig根元素结束标签前
// 入参: orig 模板原始XML字节, extra 新生成的完整XML字节, rootLocal 根元素本地名, ensureWordNS 是否补齐Word标准命名空间
// 返回: []byte 合并后的完整XML字节切片
func docxStreamMergeRootInnerXML(orig, extra []byte, rootLocal string, ensureWordNS bool) []byte {
	orig = stripUTF8BOM(orig)
	extra = stripUTF8BOM(extra)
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
	origExp = docxStreamEnsureMergedNS(origExp, extra, rootLocal)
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

// docxStreamInferRowColWidths 按流式表格首行单元格数量与显式宽度推算初始网格列宽切片
// 入参: row 流式表格首行数据, secAvailW 正文可用宽度pt
// 返回: []float64 各网格列宽度pt切片
func docxStreamInferRowColWidths(row WordTableRow, secAvailW float64) []float64 {
	if !docxStreamIsFinite(secAvailW) || secAvailW <= 0 {
		secAvailW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	numCols := max(row.GridBefore, 0) + max(row.GridAfter, 0)
	for _, c := range row.Cells {
		span := c.ColSpan
		if span < 1 {
			span = 1
		}
		numCols += span
	}
	if numCols <= 0 {
		numCols = 1
	}
	colLimit := max(len(row.Cells)*2, docxMaxTableGridCols)
	if numCols > colLimit {
		numCols = colLimit
	}
	colWidths := make([]float64, numCols)
	fixedSum := 0.0
	fixedCount := 0
	col := max(row.GridBefore, 0)
	for _, c := range row.Cells {
		span := c.ColSpan
		if span < 1 {
			span = 1
		}
		if span == 1 && col < numCols && c.Width > 0 && docxStreamIsFinite(c.Width) {
			colWidths[col] = c.Width
			fixedSum += c.Width
			fixedCount++
		}
		col += span
	}
	unfixed := numCols - fixedCount
	if unfixed > 0 {
		rem := secAvailW - fixedSum
		defW := rem / float64(unfixed)
		if rem <= 12.0*float64(unfixed) {
			defW = secAvailW / float64(numCols)
		}
		for i := range colWidths {
			if colWidths[i] <= 0 {
				colWidths[i] = defW
			}
		}
	}
	return colWidths
}

// docxStreamWriteTableHeader 写出流式表格的<w:tbl><w:tblPr>与<w:tblGrid>并返回最终列宽数组
// 入参: s 写出状态指针, b 目标字节缓冲, tbl 表格配置指针, secAvailW 正文可用宽度pt
// 返回: []float64 各网格列宽度pt切片
func docxStreamWriteTableHeader(s *docxWriterState, b *bytes.Buffer, tbl *WordTable, secAvailW float64) []float64 {
	numCols := docxTableTotalCols(tbl)
	if numCols <= 0 {
		numCols = 1
	}
	if !docxStreamIsFinite(secAvailW) || secAvailW <= 0 {
		secAvailW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	colWidths := make([]float64, numCols)
	totalW := 0.0
	for i := 0; i < numCols; i++ {
		if i < len(tbl.ColWidths) && tbl.ColWidths[i] > 0 {
			colWidths[i] = tbl.ColWidths[i]
		} else {
			colWidths[i] = secAvailW / float64(numCols)
		}
		totalW += colWidths[i]
	}
	b.WriteString(`<w:tbl><w:tblPr>`)
	if tbl.StyleID != "" {
		b.WriteString(`<w:tblStyle w:val="`)
		writeXMLEscaped(b, tbl.StyleID)
		b.WriteString(`"/>`)
	}
	if tbl.Floating != nil {
		tf := tbl.Floating
		b.WriteString(`<w:tblpPr`)
		if tf.HorizontalAnchor != "" {
			b.WriteString(` w:horzAnchor="`)
			writeXMLEscaped(b, tf.HorizontalAnchor)
			b.WriteByte('"')
		}
		if tf.VerticalAnchor != "" {
			b.WriteString(` w:vertAnchor="`)
			writeXMLEscaped(b, tf.VerticalAnchor)
			b.WriteByte('"')
		}
		if tf.HasX {
			b.WriteString(` w:tblpX="`)
			docxWriteInt(b, docxPtToTwips(tf.X))
			b.WriteByte('"')
		}
		if tf.HasY {
			b.WriteString(` w:tblpY="`)
			docxWriteInt(b, docxPtToTwips(tf.Y))
			b.WriteByte('"')
		}
		if tf.HorizontalAlign != "" {
			b.WriteString(` w:tblpXSpec="`)
			writeXMLEscaped(b, tf.HorizontalAlign)
			b.WriteByte('"')
		}
		if tf.VerticalAlign != "" {
			b.WriteString(` w:tblpYSpec="`)
			writeXMLEscaped(b, tf.VerticalAlign)
			b.WriteByte('"')
		}
		if tf.HasLeftFromText || tf.LeftFromText > 0 {
			b.WriteString(` w:leftFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.LeftFromText))
			b.WriteByte('"')
		}
		if tf.HasRightFromText || tf.RightFromText > 0 {
			b.WriteString(` w:rightFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.RightFromText))
			b.WriteByte('"')
		}
		if tf.HasTopFromText || tf.TopFromText > 0 {
			b.WriteString(` w:topFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.TopFromText))
			b.WriteByte('"')
		}
		if tf.HasBottomFromText || tf.BottomFromText > 0 {
			b.WriteString(` w:bottomFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.BottomFromText))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
		if tf.Overlap != "" {
			b.WriteString(`<w:tblOverlap w:val="`)
			writeXMLEscaped(b, tf.Overlap)
			b.WriteString(`"/>`)
		}
	}
	if tbl.RTL {
		b.WriteString(`<w:bidiVisual/>`)
	}
	if strings.EqualFold(tbl.WidthType, "auto") {
		b.WriteString(`<w:tblW w:w="0" w:type="auto"/>`)
	} else if strings.EqualFold(tbl.WidthType, "nil") {
		b.WriteString(`<w:tblW w:w="0" w:type="nil"/>`)
	} else if tbl.WidthType == "pct" && tbl.Width > 0 {
		b.WriteString(`<w:tblW w:w="`)
		docxWriteInt(b, docxRoundInt64(tbl.Width*5000.0))
		b.WriteString(`" w:type="pct"/>`)
	} else {
		b.WriteString(`<w:tblW w:w="`)
		docxWriteInt(b, docxPtToTwips(totalW))
		b.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Align != "" {
		b.WriteString(`<w:jc w:val="`)
		writeXMLEscaped(b, tbl.Align)
		b.WriteString(`"/>`)
	}
	if tbl.CellSpacing > 0 {
		b.WriteString(`<w:tblCellSpacing w:w="`)
		docxWriteInt(b, docxPtToTwips(tbl.CellSpacing))
		b.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Indent != 0 {
		b.WriteString(`<w:tblInd w:w="`)
		docxWriteInt(b, docxPtToTwips(tbl.Indent))
		b.WriteString(`" w:type="dxa"/>`)
	}
	hasTblBdr := false
	for i := 0; i < 6; i++ {
		if tbl.Borders[i] != nil || tbl.ExplicitBorders[i] {
			hasTblBdr = true
			break
		}
	}
	if hasTblBdr {
		b.WriteString(`<w:tblBorders>`)
		docxWriteBorderTagEx(b, "top", tbl.Borders[0], tbl.BorderStyles[0], tbl.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(b, "left", tbl.Borders[3], tbl.BorderStyles[3], tbl.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(b, "bottom", tbl.Borders[2], tbl.BorderStyles[2], tbl.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(b, "right", tbl.Borders[1], tbl.BorderStyles[1], tbl.ExplicitBorders[1], 0)
		docxWriteBorderTagEx(b, "insideH", tbl.Borders[4], tbl.BorderStyles[4], tbl.ExplicitBorders[4], 0)
		docxWriteBorderTagEx(b, "insideV", tbl.Borders[5], tbl.BorderStyles[5], tbl.ExplicitBorders[5], 0)
		b.WriteString(`</w:tblBorders>`)
	}
	docxWriteWordShd(b, tbl.Shading, tbl.ShadingPaint)
	if tbl.HasLayout && tbl.LayoutFixed {
		b.WriteString(`<w:tblLayout w:type="fixed"/>`)
	} else {
		b.WriteString(`<w:tblLayout w:type="autofit"/>`)
	}
	if tbl.HasDefaultPadding[0] || tbl.HasDefaultPadding[1] || tbl.HasDefaultPadding[2] || tbl.HasDefaultPadding[3] {
		b.WriteString(`<w:tblCellMar>`)
		if tbl.HasDefaultPadding[0] {
			b.WriteString(`<w:top w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[0]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[3] {
			b.WriteString(`<w:left w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[3]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[2] {
			b.WriteString(`<w:bottom w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[2]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[1] {
			b.WriteString(`<w:right w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[1]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		b.WriteString(`</w:tblCellMar>`)
	}
	if tbl.Look != nil {
		docxWriteTableLookXML(b, tbl.Look)
	}
	if tbl.Caption != "" {
		b.WriteString(`<w:tblCaption w:val="`)
		writeXMLEscaped(b, tbl.Caption)
		b.WriteString(`"/>`)
	}
	if tbl.Description != "" {
		b.WriteString(`<w:tblDescription w:val="`)
		writeXMLEscaped(b, tbl.Description)
		b.WriteString(`"/>`)
	}
	if tbl.Revision != nil && strings.EqualFold(tbl.Revision.Type, "tblPrChange") {
		docxWriteRevChangeTag(b, "tblPrChange", "tblPr", tbl.Revision)
	}
	b.WriteString(`</w:tblPr><w:tblGrid>`)
	for _, cw := range colWidths {
		b.WriteString(`<w:gridCol w:w="`)
		docxWriteInt(b, docxPtToTwips(cw))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w:tblGrid>`)
	return colWidths
}

// docxStreamWriteTableRow 流式写出单行<w:tr>表格XML内容（不加载整表，支持跨行SDT与完整单元格属性）
// 入参: s 写出状态指针, b 目标字节缓冲, part 所属部件路径, row 表格行数据, colWidths 网格列宽切片, openRowSDTs 当前打开的行级SDT栈指针
func docxStreamWriteTableRow(s *docxWriterState, b *bytes.Buffer, part string, row WordTableRow, colWidths []float64, openRowSDTs *[]*WordSDT) {
	sdtChain := func(sdt *WordSDT) []*WordSDT {
		if sdt == nil {
			return nil
		}
		var rev []*WordSDT
		seen := make(map[*WordSDT]bool)
		for cur := sdt; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			rev = append(rev, cur)
		}
		for i, j := 0, len(rev)-1; i < j; i, j = i+1, j-1 {
			rev[i], rev[j] = rev[j], rev[i]
		}
		return rev
	}
	syncOpenSDTs := func(open *[]*WordSDT, want []*WordSDT) {
		common := 0
		for common < len(*open) && common < len(want) && (*open)[common] == want[common] {
			common++
		}
		for i := len(*open) - 1; i >= common; i-- {
			b.WriteString(`</w:sdtContent></w:sdt>`)
		}
		*open = (*open)[:common]
		for i := common; i < len(want); i++ {
			b.WriteString(`<w:sdt>`)
			s.writeSDTPr(b, want[i])
			b.WriteString(`<w:sdtContent>`)
			*open = append(*open, want[i])
		}
	}
	if openRowSDTs != nil {
		syncOpenSDTs(openRowSDTs, sdtChain(row.SDT))
	}
	b.WriteString(`<w:tr>`)
	if row.HasConditionalStyle || row.Height > 0 || row.CantSplit || row.IsHeader || row.GridBefore > 0 || row.GridAfter > 0 || row.WidthBefore > 0 || row.WidthAfter > 0 || row.Revision != nil {
		b.WriteString(`<w:trPr>`)
		if row.HasConditionalStyle {
			b.WriteString(`<w:cnfStyle w:val="`)
			b.WriteString(docxFormatCnfStyleBits(row.ConditionalStyle))
			b.WriteString(`"/>`)
		}
		if row.GridBefore > 0 {
			b.WriteString(`<w:gridBefore w:val="`)
			docxWriteInt(b, int64(row.GridBefore))
			b.WriteString(`"/>`)
		}
		if row.GridAfter > 0 {
			b.WriteString(`<w:gridAfter w:val="`)
			docxWriteInt(b, int64(row.GridAfter))
			b.WriteString(`"/>`)
		}
		if row.WidthBefore > 0 {
			b.WriteString(`<w:wBefore w:w="`)
			docxWriteInt(b, docxPtToTwips(row.WidthBefore))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if row.WidthAfter > 0 {
			b.WriteString(`<w:wAfter w:w="`)
			docxWriteInt(b, docxPtToTwips(row.WidthAfter))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if row.CantSplit {
			b.WriteString(`<w:cantSplit/>`)
		}
		if row.Height > 0 {
			rule := "atLeast"
			if row.ExactHeight {
				rule = "exact"
			}
			b.WriteString(`<w:trHeight w:val="`)
			docxWriteInt(b, docxPtToTwips(row.Height))
			b.WriteString(`" w:hRule="`)
			b.WriteString(rule)
			b.WriteString(`"/>`)
		}
		if row.IsHeader {
			b.WriteString(`<w:tblHeader/>`)
		}
		if row.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
			if rt == "ins" || rt == "del" {
				rid := row.Revision.ID
				if rid <= 0 {
					s.nextRevID++
					rid = s.nextRevID
				} else if rid > s.nextRevID {
					s.nextRevID = rid
				}
				b.WriteString(`<w:`)
				b.WriteString(rt)
				b.WriteString(` w:id="`)
				docxWriteInt(b, int64(rid))
				b.WriteByte('"')
				if row.Revision.Author != "" {
					b.WriteString(` w:author="`)
					writeXMLEscaped(b, row.Revision.Author)
					b.WriteByte('"')
				}
				if row.Revision.Date != "" {
					b.WriteString(` w:date="`)
					writeXMLEscaped(b, row.Revision.Date)
					b.WriteByte('"')
				}
				b.WriteString(`/>`)
			} else if rt == "trprchange" {
				docxWriteRevChangeTag(b, "trPrChange", "trPr", row.Revision)
			}
		}
		b.WriteString(`</w:trPr>`)
	}
	colCap := max(len(colWidths), docxMaxTableGridCols)
	if s != nil && s.srcPkg != nil && s.srcPkg.maxDepth < 0 {
		colCap = 0
	}
	col := docxClampGridCount(row.GridBefore, len(colWidths))
	var openCellSDTs []*WordSDT
	for _, cell := range row.Cells {
		span := max(docxClampGridCount(cell.ColSpan, colCap), 1)
		cw := cell.Width
		if cw <= 0 {
			for k := 0; k < span && col+k < len(colWidths); k++ {
				cw += colWidths[col+k]
			}
			if cw <= 0 && len(colWidths) > 0 {
				cw = colWidths[len(colWidths)-1]
			}
		}
		syncOpenSDTs(&openCellSDTs, sdtChain(cell.SDT))
		b.WriteString(`<w:tc><w:tcPr>`)
		if cell.HasConditionalStyle {
			b.WriteString(`<w:cnfStyle w:val="`)
			b.WriteString(docxFormatCnfStyleBits(cell.ConditionalStyle))
			b.WriteString(`"/>`)
		}
		if strings.EqualFold(cell.WidthType, "auto") {
			b.WriteString(`<w:tcW w:w="0" w:type="auto"/>`)
		} else if strings.EqualFold(cell.WidthType, "nil") {
			b.WriteString(`<w:tcW w:w="0" w:type="nil"/>`)
		} else if cell.WidthType == "pct" || cell.WidthPct > 0 {
			b.WriteString(`<w:tcW w:w="`)
			docxWriteInt(b, docxRoundInt64(cell.WidthPct*5000.0))
			b.WriteString(`" w:type="pct"/>`)
		} else {
			b.WriteString(`<w:tcW w:w="`)
			docxWriteInt(b, docxPtToTwips(cw))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if span > 1 {
			b.WriteString(`<w:gridSpan w:val="`)
			docxWriteInt(b, int64(span))
			b.WriteString(`"/>`)
		}
		if cell.VMergeContinue {
			b.WriteString(`<w:vMerge/>`)
		} else if cell.RowSpan > 1 {
			b.WriteString(`<w:vMerge w:val="restart"/>`)
		}
		hasCBdr := cell.DiagTLBR != nil || cell.DiagBLTR != nil
		for i := 0; i < 4; i++ {
			if cell.Borders[i] != nil || cell.ExplicitBorders[i] {
				hasCBdr = true
				break
			}
		}
		if hasCBdr {
			b.WriteString(`<w:tcBorders>`)
			docxWriteBorderTagEx(b, "top", cell.Borders[0], cell.BorderStyles[0], cell.ExplicitBorders[0], 0)
			docxWriteBorderTagEx(b, "left", cell.Borders[3], cell.BorderStyles[3], cell.ExplicitBorders[3], 0)
			docxWriteBorderTagEx(b, "bottom", cell.Borders[2], cell.BorderStyles[2], cell.ExplicitBorders[2], 0)
			docxWriteBorderTagEx(b, "right", cell.Borders[1], cell.BorderStyles[1], cell.ExplicitBorders[1], 0)
			if cell.DiagTLBR != nil {
				docxWriteBorderTagEx(b, "tl2br", cell.DiagTLBR, cell.DiagTLBRStyle, false, 0)
			}
			if cell.DiagBLTR != nil {
				docxWriteBorderTagEx(b, "tr2bl", cell.DiagBLTR, cell.DiagBLTRStyle, false, 0)
			}
			b.WriteString(`</w:tcBorders>`)
		}
		docxWriteWordShd(b, cell.Shading, cell.ShadingPaint)
		if cell.NoWrap {
			b.WriteString(`<w:noWrap/>`)
		}
		hasMar := cell.HasPadding[0] || cell.HasPadding[1] || cell.HasPadding[2] || cell.HasPadding[3]
		if hasMar {
			b.WriteString(`<w:tcMar>`)
			if cell.HasPadding[0] {
				b.WriteString(`<w:top w:w="`)
				docxWriteInt(b, docxPtToTwips(cell.Padding[0]))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if cell.HasPadding[3] {
				b.WriteString(`<w:left w:w="`)
				docxWriteInt(b, docxPtToTwips(cell.Padding[3]))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if cell.HasPadding[2] {
				b.WriteString(`<w:bottom w:w="`)
				docxWriteInt(b, docxPtToTwips(cell.Padding[2]))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if cell.HasPadding[1] {
				b.WriteString(`<w:right w:w="`)
				docxWriteInt(b, docxPtToTwips(cell.Padding[1]))
				b.WriteString(`" w:type="dxa"/>`)
			}
			b.WriteString(`</w:tcMar>`)
		}
		if cell.TextDirection != "" {
			b.WriteString(`<w:textDirection w:val="`)
			writeXMLEscaped(b, cell.TextDirection)
			b.WriteString(`"/>`)
		}
		if cell.VerticalAlign != "" {
			b.WriteString(`<w:vAlign w:val="`)
			writeXMLEscaped(b, cell.VerticalAlign)
			b.WriteString(`"/>`)
		}
		if cell.CellRevision != nil {
			tag := ""
			switch strings.ToLower(strings.TrimSpace(cell.CellRevision.Type)) {
			case "cellins":
				tag = "cellIns"
			case "celldel":
				tag = "cellDel"
			case "cellmerge":
				tag = "cellMerge"
			}
			if tag != "" {
				rid := cell.CellRevision.ID
				if rid <= 0 {
					s.nextRevID++
					rid = s.nextRevID
				} else if rid > s.nextRevID {
					s.nextRevID = rid
				}
				b.WriteString(`<w:`)
				b.WriteString(tag)
				b.WriteString(` w:id="`)
				docxWriteInt(b, int64(rid))
				b.WriteByte('"')
				if cell.CellRevision.Author != "" {
					b.WriteString(` w:author="`)
					writeXMLEscaped(b, cell.CellRevision.Author)
					b.WriteByte('"')
				}
				if cell.CellRevision.Date != "" {
					b.WriteString(` w:date="`)
					writeXMLEscaped(b, cell.CellRevision.Date)
					b.WriteByte('"')
				}
				if tag == "cellMerge" {
					if cell.CellRevision.VMerge != "" {
						b.WriteString(` w:vMerge="`)
						writeXMLEscaped(b, cell.CellRevision.VMerge)
						b.WriteByte('"')
					}
					if cell.CellRevision.VMergeOrig != "" {
						b.WriteString(` w:vMergeOrig="`)
						writeXMLEscaped(b, cell.CellRevision.VMergeOrig)
						b.WriteByte('"')
					}
				}
				b.WriteString(`/>`)
			}
		}
		if cell.Revision != nil && strings.EqualFold(cell.Revision.Type, "tcPrChange") {
			docxWriteRevChangeTag(b, "tcPrChange", "tcPr", cell.Revision)
		}
		b.WriteString(`</w:tcPr>`)
		if len(cell.Blocks) == 0 {
			b.WriteString(`<w:p/>`)
		} else {
			beforeLen := b.Len()
			savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
			s.activeAutoListKey, s.activeAutoListNumID = "", 0
			s.writeBlocks(b, part, cell.Blocks, "", math.Max(cw-10.0, 24.0))
			s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
			if b.Len() == beforeLen || !docxBytesEndWithPara(b.Bytes()[beforeLen:]) {
				b.WriteString(`<w:p/>`)
			}
		}
		b.WriteString(`</w:tc>`)
		if col < colCap {
			if span > colCap-col {
				col = colCap
			} else {
				col += span
			}
		}
	}
	syncOpenSDTs(&openCellSDTs, nil)
	b.WriteString(`</w:tr>`)
}

// docxStreamLookupMapFold 在字符串映射表中按大小写不敏感查找目标键
// 入参: m 键值映射表, key 目标键名
// 返回: string 命中值, bool 是否命中
func docxStreamLookupMapFold(m map[string]string, key string) (string, bool) {
	if len(m) == 0 || key == "" {
		return "", false
	}
	if v, ok := m[key]; ok {
		return v, true
	}
	want := strings.TrimSpace(key)
	for k, v := range m {
		if strings.EqualFold(strings.TrimSpace(k), want) {
			return v, true
		}
	}
	return "", false
}

// docxStreamCloneNSBase 快照当前XML扫描器的命名空间栈并将深度归一化为-1以安全透传至子切片扫描器
// 入参: stack 当前扫描器命名空间绑定栈
// 返回: []xmlNSBinding 继承用命名空间绑定切片
func docxStreamCloneNSBase(stack []xmlNSBinding) []xmlNSBinding {
	if len(stack) == 0 {
		return nil
	}
	out := make([]xmlNSBinding, len(stack))
	for i, b := range stack {
		out[i] = xmlNSBinding{prefix: b.prefix, uri: b.uri, depth: -1}
	}
	return out
}

// docxStreamNewXMLScannerWithNS 创建预载父级命名空间绑定的XML扫描器以支持非w前缀子切片扫描
// 入参: data 待扫描XML字节切片, nsBase 父级命名空间绑定切片
// 返回: *xmlScanner 预载命名空间后的扫描器指针
func docxStreamNewXMLScannerWithNS(data []byte, nsBase []xmlNSBinding) *xmlScanner {
	sc := newXMLScanner(data)
	if len(nsBase) > 0 {
		sc.nsStack = make([]xmlNSBinding, len(nsBase))
		for i, b := range nsBase {
			sc.nsStack[i] = xmlNSBinding{prefix: b.prefix, uri: b.uri, depth: -1}
		}
	}
	return sc
}

// docxStreamWordMLTagPrefix 按当前命名空间作用域与参考标签名解析用于写出WordprocessingML元素的前缀（含冒号或空串）
// 入参: nsBase 当前命名空间绑定切片, hintRawName 参考原始元素标签名
// 返回: string 带冒号的前缀或默认命名空间空串
func docxStreamWordMLTagPrefix(nsBase []xmlNSBinding, hintRawName []byte) string {
	if colon := bytes.IndexByte(hintRawName, ':'); colon >= 0 {
		pfx := hintRawName[:colon]
		for i := len(nsBase) - 1; i >= 0; i-- {
			if bytes.Equal(nsBase[i].prefix, pfx) {
				if strings.Contains(string(nsBase[i].uri), "wordprocessingml") {
					return string(pfx) + ":"
				}
				break
			}
		}
		if len(nsBase) == 0 && bytes.Equal(pfx, []byte("w")) {
			return "w:"
		}
	} else if len(hintRawName) > 0 {
		for i := len(nsBase) - 1; i >= 0; i-- {
			if len(nsBase[i].prefix) == 0 {
				if strings.Contains(string(nsBase[i].uri), "wordprocessingml") {
					return ""
				}
				break
			}
		}
	}
	hasDefaultWML := false
	for i := len(nsBase) - 1; i >= 0; i-- {
		if strings.Contains(string(nsBase[i].uri), "wordprocessingml") {
			if len(nsBase[i].prefix) > 0 {
				return string(nsBase[i].prefix) + ":"
			}
			hasDefaultWML = true
		}
	}
	if hasDefaultWML {
		return ""
	}
	return "w:"
}

// docxStreamWordMLAttrPrefix 按当前命名空间作用域与标签自身声明解析用于写出WordprocessingML限定属性的前缀与可选xmlns声明
// 入参: nsBase 当前命名空间绑定切片, hintRawName 参考原始元素标签名
// 返回: string 属性前缀（不含冒号）, string 缺省绑定时需附加的局部xmlns声明片段
func docxStreamWordMLAttrPrefix(nsBase []xmlNSBinding, hintRawName []byte) (string, string) {
	if colon := bytes.IndexByte(hintRawName, ':'); colon >= 0 {
		pfx := hintRawName[:colon]
		for i := len(nsBase) - 1; i >= 0; i-- {
			if bytes.Equal(nsBase[i].prefix, pfx) {
				if strings.Contains(string(nsBase[i].uri), "wordprocessingml") {
					return string(pfx), ""
				}
				break
			}
		}
		if len(nsBase) == 0 && bytes.Equal(pfx, []byte("w")) {
			return "w", ""
		}
	}
	wBound := false
	wmlURI := docxNSWord
	for i := len(nsBase) - 1; i >= 0; i-- {
		uri := string(nsBase[i].uri)
		if bytes.Equal(nsBase[i].prefix, []byte("w")) {
			wBound = true
		}
		if strings.Contains(uri, "wordprocessingml") {
			if len(nsBase[i].prefix) > 0 {
				return string(nsBase[i].prefix), ""
			}
			wmlURI = uri
		}
	}
	if len(nsBase) == 0 {
		return "w", ""
	}
	if !wBound {
		return "w", ` xmlns:w="` + wmlURI + `"`
	}
	return "wml", ` xmlns:wml="` + wmlURI + `"`
}

// docxStreamW14CheckedTag 根据当前命名空间作用域生成合法绑定的w14:checked复选框状态标签（未绑定前缀时自动附带局部xmlns声明）
// 入参: nsBase 目标标签所在作用域命名空间绑定切片, hintRawName 参考checkbox或checked原始标签名, checked 是否选中
// 返回: string 命名空间合法的checked自闭合标签XML字符串
func docxStreamW14CheckedTag(nsBase []xmlNSBinding, hintRawName []byte, checked bool) string {
	const w14URI = "http://schemas.microsoft.com/office/word/2010/wordml"
	val := "0"
	if checked {
		val = "1"
	}
	pfx := ""
	needDecl := false
	if colon := bytes.IndexByte(hintRawName, ':'); colon >= 0 {
		cand := hintRawName[:colon]
		for i := len(nsBase) - 1; i >= 0; i-- {
			if bytes.Equal(nsBase[i].prefix, cand) {
				if strings.Contains(string(nsBase[i].uri), "2010/wordml") {
					pfx = string(cand)
				}
				break
			}
		}
		if pfx == "" && len(nsBase) == 0 && bytes.Equal(cand, []byte("w14")) {
			pfx = "w14"
		}
	}
	if pfx == "" {
		w14Bound := false
		for i := len(nsBase) - 1; i >= 0; i-- {
			if bytes.Equal(nsBase[i].prefix, []byte("w14")) {
				w14Bound = true
			}
			if len(nsBase[i].prefix) > 0 && strings.Contains(string(nsBase[i].uri), "2010/wordml") {
				pfx = string(nsBase[i].prefix)
				break
			}
		}
		if pfx == "" {
			if len(nsBase) == 0 {
				pfx = "w14"
			} else if !w14Bound {
				pfx = "w14"
				needDecl = true
			} else {
				pfx = "w14x"
				needDecl = true
			}
		}
	}
	if needDecl {
		return `<` + pfx + `:checked xmlns:` + pfx + `="` + w14URI + `" ` + pfx + `:val="` + val + `"/>`
	}
	return `<` + pfx + `:checked ` + pfx + `:val="` + val + `"/>`
}

// docxStreamIsWordMLTag 判断当前XML事件是否为WordprocessingML命名空间的指定本地名标签（排除DrawingML与OMML等非Word标签）
// 入参: sc XML扫描器指针, local 目标本地名
// 返回: bool 是否匹配WordprocessingML标签
func docxStreamIsWordMLTag(sc *xmlScanner, local string) bool {
	if sc == nil || !sc.isLocal(local) {
		return false
	}
	colon := bytes.IndexByte(sc.rawName, ':')
	if colon < 0 {
		for i := len(sc.nsStack) - 1; i >= 0; i-- {
			if len(sc.nsStack[i].prefix) == 0 {
				uri := string(sc.nsStack[i].uri)
				return uri == "" || strings.Contains(uri, "wordprocessingml")
			}
		}
		return true
	}
	pfx := sc.rawName[:colon]
	for i := len(sc.nsStack) - 1; i >= 0; i-- {
		if bytes.Equal(sc.nsStack[i].prefix, pfx) {
			return strings.Contains(string(sc.nsStack[i].uri), "wordprocessingml")
		}
	}
	return bytes.Equal(pfx, []byte("w"))
}

// docxStreamPosInRanges 判断字节偏移是否落入已保护跳过区间集合
// 入参: pos 字节偏移, ranges 半开保护区间切片
// 返回: bool 是否位于保护区间内
func docxStreamPosInRanges(pos int, ranges [][2]int) bool {
	for _, rg := range ranges {
		if pos >= rg[0] && pos < rg[1] {
			return true
		}
	}
	return false
}

// docxStreamReplaceStringByMap 按最长键优先顺序对纯文本字符串执行一次单遍模板占位符替换
// 入参: text 原始字符串, repl 占位符替换映射表
// 返回: string 替换后的字符串
func docxStreamReplaceStringByMap(text string, repl map[string]string) string {
	if text == "" || len(repl) == 0 {
		return text
	}
	keys := make([]string, 0, len(repl))
	for k := range repl {
		if k != "" {
			keys = append(keys, k)
		}
	}
	if len(keys) == 0 {
		return text
	}
	sort.Slice(keys, func(i, j int) bool {
		if len(keys[i]) != len(keys[j]) {
			return len(keys[i]) > len(keys[j])
		}
		return keys[i] < keys[j]
	})
	var out strings.Builder
	searchFrom := 0
	for searchFrom < len(text) {
		bestPos := -1
		bestKey := ""
		for _, k := range keys {
			if pos := strings.Index(text[searchFrom:], k); pos >= 0 {
				abs := searchFrom + pos
				if bestPos < 0 || abs < bestPos || (abs == bestPos && len(k) > len(bestKey)) {
					bestPos = abs
					bestKey = k
				}
			}
		}
		if bestPos < 0 {
			out.WriteString(text[searchFrom:])
			break
		}
		out.WriteString(text[searchFrom:bestPos])
		out.WriteString(repl[bestKey])
		searchFrom = bestPos + len(bestKey)
	}
	return out.String()
}

// docxStreamPatchBodyBackground 在主文档头段中按需移除旧background节点并在body开始标签前插入新background节点
// 入参: head 文档头部XML字节切片, replaceBG 是否清除已有background并按newBG重写, newBG 新页面背景XML字节
// 返回: []byte 修补后的头段字节, bool 是否已定位到body起始标签并完成修补
func docxStreamPatchBodyBackground(head []byte, replaceBG bool, newBG []byte) ([]byte, bool) {
	head = stripUTF8BOM(head)
	newBG = stripUTF8BOM(newBG)
	if len(head) == 0 {
		return head, false
	}
	type bgSpan struct {
		start int
		end   int
	}
	var bgSpans []bgSpan
	bodyStart := -1
	sc := newXMLScanner(head)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("body") {
			bodyStart = sc.tagStart
			break
		}
		if replaceBG && sc.isLocal("background") {
			st := sc.tagStart
			if sc.kind == xmlStart {
				sc.skipElement()
			}
			ed := sc.pos
			if st >= 0 && ed > st && ed <= len(head) {
				bgSpans = append(bgSpans, bgSpan{start: st, end: ed})
			}
		}
	}
	if bodyStart < 0 {
		return head, false
	}
	var out bytes.Buffer
	out.Grow(len(head) + len(newBG))
	cursor := 0
	for _, sp := range bgSpans {
		if sp.start >= cursor && sp.end <= bodyStart {
			out.Write(head[cursor:sp.start])
			cursor = sp.end
		}
	}
	out.Write(head[cursor:bodyStart])
	if len(newBG) > 0 {
		out.Write(newBG)
	}
	out.Write(head[bodyStart:])
	return out.Bytes(), true
}

// docxStreamCollectXMLRunesReader 以常数内存流式扫描XML输入流中的文本节点并登记用字集合
// 入参: dst 用字集合指针, r 待扫描XML输入流
// 返回: error 底层读取或XML扫描错误
func docxStreamCollectXMLRunesReader(dst *map[rune]bool, r io.Reader) error {
	return docxStreamCollectXMLRunesReaderWithPkg(dst, r, nil)
}

// docxStreamCollectXMLRunesReaderWithPkg 携带可选源OPC包限额流式扫描XML输入流中的文本节点并登记用字集合
// 入参: dst 用字集合指针, r 待扫描XML输入流, pkg 可选源OPC包（用于同步扫描上限）
// 返回: error 底层读取或XML扫描错误
func docxStreamCollectXMLRunesReaderWithPkg(dst *map[rune]bool, r io.Reader, pkg *opcPackage) error {
	if dst == nil || r == nil {
		return nil
	}
	sc := newXMLStreamScanner(r)
	sc.applyOPCPackageLimits(pkg)
	for sc.next() {
		if sc.event() == xmlStart && sc.isLocal("t") {
			txt, err := sc.readElementText()
			if err != nil {
				return err
			}
			if txt == "" {
				continue
			}
			if *dst == nil {
				*dst = make(map[rune]bool, 128)
			}
			for _, rn := range txt {
				if rn >= 0x20 {
					(*dst)[rn] = true
				}
			}
		}
	}
	return sc.err()
}

// docxStreamAppendPendingCommentReplyChain 按深度优先顺序收集已写出父批注下尚未写出正文锚点的后代回复批注ID
// 入参: parentID 父批注ID, replies 父ID到直接子回复ID列表的映射, emitted 已写出正文锚点的批注ID集合, seen 已访问批注ID集合, out 输出待补写后代ID切片指针
func docxStreamAppendPendingCommentReplyChain(parentID int, replies map[int][]int, emitted map[int]bool, seen map[int]bool, out *[]int) {
	for _, rid := range replies[parentID] {
		if rid < 0 || seen[rid] || emitted[rid] {
			continue
		}
		seen[rid] = true
		*out = append(*out, rid)
		docxStreamAppendPendingCommentReplyChain(rid, replies, emitted, seen, out)
	}
}

// docxStreamPatchDateOpenTag 在date起始标签上更新、补充或清除fullDate属性值并严格遵守当前命名空间绑定
// 入参: rawTag 原始date起始或自闭合标签字节, fullDate 目标日期值（空串表示清除已有fullDate属性）, nsBase 当前命名空间绑定切片
// 返回: []byte 更新后的date标签字节
func docxStreamPatchDateOpenTag(rawTag []byte, fullDate string, nsBase []xmlNSBinding) []byte {
	if len(rawTag) < 6 {
		return rawTag
	}
	i := 1
	for i < len(rawTag) && rawTag[i] != ' ' && rawTag[i] != '\t' && rawTag[i] != '\r' && rawTag[i] != '\n' && rawTag[i] != '>' && rawTag[i] != '/' {
		i++
	}
	tagRawName := rawTag[1:i]
	attrSpaceStart, valStart, valEnd, attrEnd := -1, -1, -1, -1
	for i < len(rawTag) {
		spStart := i
		for i < len(rawTag) && (rawTag[i] == ' ' || rawTag[i] == '\t' || rawTag[i] == '\r' || rawTag[i] == '\n') {
			i++
		}
		if i >= len(rawTag) || rawTag[i] == '>' || rawTag[i] == '/' {
			break
		}
		nameStart := i
		for i < len(rawTag) && rawTag[i] != '=' && rawTag[i] != ' ' && rawTag[i] != '\t' && rawTag[i] != '\r' && rawTag[i] != '\n' && rawTag[i] != '>' && rawTag[i] != '/' {
			i++
		}
		nameBytes := rawTag[nameStart:i]
		for i < len(rawTag) && (rawTag[i] == ' ' || rawTag[i] == '\t' || rawTag[i] == '\r' || rawTag[i] == '\n') {
			i++
		}
		if i >= len(rawTag) || rawTag[i] != '=' {
			continue
		}
		i++
		for i < len(rawTag) && (rawTag[i] == ' ' || rawTag[i] == '\t' || rawTag[i] == '\r' || rawTag[i] == '\n') {
			i++
		}
		if i >= len(rawTag) || (rawTag[i] != '"' && rawTag[i] != '\'') {
			continue
		}
		q := rawTag[i]
		vStart := i + 1
		i++
		for i < len(rawTag) && rawTag[i] != q {
			i++
		}
		vEnd := i
		if i < len(rawTag) {
			i++
		}
		loc := nameBytes
		if colon := bytes.LastIndexByte(nameBytes, ':'); colon >= 0 {
			loc = nameBytes[colon+1:]
		}
		if bytes.Equal(loc, []byte("fullDate")) {
			attrSpaceStart = spStart
			valStart = vStart
			valEnd = vEnd
			attrEnd = i
			break
		}
	}
	if fullDate == "" {
		if attrSpaceStart >= 0 && attrEnd > attrSpaceStart {
			var out bytes.Buffer
			out.Write(rawTag[:attrSpaceStart])
			out.Write(rawTag[attrEnd:])
			return out.Bytes()
		}
		return rawTag
	}
	var esc bytes.Buffer
	writeXMLEscaped(&esc, fullDate)
	escVal := esc.Bytes()
	if valStart >= 0 && valEnd >= valStart {
		var out bytes.Buffer
		out.Write(rawTag[:valStart])
		out.Write(escVal)
		out.Write(rawTag[valEnd:])
		return out.Bytes()
	}
	tagSc := docxStreamNewXMLScannerWithNS(rawTag, nsBase)
	effNS := nsBase
	if tagSc.next() {
		effNS = docxStreamCloneNSBase(tagSc.nsStack)
	}
	attrPfx, xmlnsDecl := docxStreamWordMLAttrPrefix(effNS, tagRawName)
	insertAt := len(rawTag) - 1
	if bytes.HasSuffix(rawTag, []byte("/>")) {
		insertAt = len(rawTag) - 2
	}
	var out bytes.Buffer
	out.Write(rawTag[:insertAt])
	out.WriteString(xmlnsDecl)
	out.WriteByte(' ')
	out.WriteString(attrPfx)
	out.WriteString(`:fullDate="`)
	out.Write(escVal)
	out.WriteByte('"')
	out.Write(rawTag[insertAt:])
	return out.Bytes()
}

// docxStreamInsertTextIntoTableSDTContent 向不含Word文本节点的表格行级或单元格级SDT内容首个单元格安全写入文本而不破坏表格Schema
// 入参: origCnt 原始sdtContent内部XML字节, dispVal 待写入的显示文本, nsBase 当前命名空间绑定切片
// 返回: []byte 写入后的XML字节, bool 是否命中表格单元格结构并完成插入
func docxStreamInsertTextIntoTableSDTContent(origCnt []byte, dispVal string, nsBase []xmlNSBinding) ([]byte, bool) {
	if len(origCnt) == 0 {
		return nil, false
	}
	tcOpenEnd, tcCloseStart, tcSelfStart, tcSelfEnd := -1, -1, -1, -1
	tcRawName := ""
	var tcNS []xmlNSBinding
	sc := docxStreamNewXMLScannerWithNS(origCnt, nsBase)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && docxStreamIsWordMLTag(sc, "tc") {
			tcRawName = string(sc.rawName)
			tcNS = docxStreamCloneNSBase(sc.nsStack)
			if sc.kind == xmlStart {
				tcOpenEnd = sc.pos
				sc.skipElement()
				tcCloseStart = sc.tagStart
			} else {
				tcSelfStart = sc.tagStart
				tcSelfEnd = sc.pos
			}
			break
		}
	}
	wPfx := docxStreamWordMLTagPrefix(tcNS, []byte(tcRawName))
	if tcSelfStart >= 0 && tcSelfEnd > tcSelfStart {
		var out bytes.Buffer
		rawTag := origCnt[tcSelfStart:tcSelfEnd]
		out.Write(origCnt[:tcSelfStart])
		out.Write(rawTag[:len(rawTag)-2])
		out.WriteString(`><` + wPfx + `p><` + wPfx + `r><` + wPfx + `t xml:space="preserve">`)
		writeXMLEscaped(&out, dispVal)
		out.WriteString(`</` + wPfx + `t></` + wPfx + `r></` + wPfx + `p></`)
		out.WriteString(tcRawName)
		out.WriteByte('>')
		out.Write(origCnt[tcSelfEnd:])
		return out.Bytes(), true
	}
	if tcOpenEnd < 0 || tcCloseStart < tcOpenEnd {
		return nil, false
	}
	tcInner := origCnt[tcOpenEnd:tcCloseStart]
	pCloseStart, pSelfStart, pSelfEnd := -1, -1, -1
	pRawName := ""
	pNS := tcNS
	psc := docxStreamNewXMLScannerWithNS(tcInner, tcNS)
	for psc.next() {
		if (psc.kind == xmlStart || psc.kind == xmlSelfClose) && docxStreamIsWordMLTag(psc, "p") {
			pRawName = string(psc.rawName)
			pNS = docxStreamCloneNSBase(psc.nsStack)
			if psc.kind == xmlStart {
				psc.skipElement()
				pCloseStart = tcOpenEnd + psc.tagStart
			} else {
				pSelfStart = tcOpenEnd + psc.tagStart
				pSelfEnd = tcOpenEnd + psc.pos
			}
			break
		}
	}
	pwPfx := docxStreamWordMLTagPrefix(pNS, []byte(pRawName))
	var out bytes.Buffer
	if pSelfStart >= 0 && pSelfEnd > pSelfStart {
		rawP := origCnt[pSelfStart:pSelfEnd]
		out.Write(origCnt[:pSelfStart])
		out.Write(rawP[:len(rawP)-2])
		out.WriteString(`><` + pwPfx + `r><` + pwPfx + `t xml:space="preserve">`)
		writeXMLEscaped(&out, dispVal)
		out.WriteString(`</` + pwPfx + `t></` + pwPfx + `r></`)
		out.WriteString(pRawName)
		out.WriteByte('>')
		out.Write(origCnt[pSelfEnd:])
		return out.Bytes(), true
	}
	if pCloseStart >= 0 {
		out.Write(origCnt[:pCloseStart])
		out.WriteString(`<` + pwPfx + `r><` + pwPfx + `t xml:space="preserve">`)
		writeXMLEscaped(&out, dispVal)
		out.WriteString(`</` + pwPfx + `t></` + pwPfx + `r>`)
		out.Write(origCnt[pCloseStart:])
		return out.Bytes(), true
	}
	out.Write(origCnt[:tcCloseStart])
	out.WriteString(`<` + wPfx + `p><` + wPfx + `r><` + wPfx + `t xml:space="preserve">`)
	writeXMLEscaped(&out, dispVal)
	out.WriteString(`</` + wPfx + `t></` + wPfx + `r></` + wPfx + `p>`)
	out.Write(origCnt[tcCloseStart:])
	return out.Bytes(), true
}

// docxStreamReplaceTextInParagraphXML 在单个段落XML切片内跨文本片段安全替换占位符并保留原Run格式，严格限定WordprocessingML文本节点并跳过保护区与嵌套容器
// 入参: paraXML 单个段落原始XML字节, keys 按长度降序排序的键列表, repl 替换映射表, skipRanges 已替换行内SDT或嵌套容器保护区间, nsBase 当前命名空间绑定切片
// 返回: []byte 替换后的段落XML字节
func docxStreamReplaceTextInParagraphXML(paraXML []byte, keys []string, repl map[string]string, skipRanges [][2]int, nsBase []xmlNSBinding) []byte {
	paraXML = stripUTF8BOM(paraXML)
	if len(paraXML) == 0 || len(keys) == 0 {
		return paraXML
	}
	type tSpan struct {
		openStart int
		openEnd   int
		valStart  int
		valEnd    int
		text      string
		changed   bool
	}
	var spans []tSpan
	sc := docxStreamNewXMLScannerWithNS(paraXML, nsBase)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		if sc.isLocal("txbxContent") || sc.isLocal("drawing") || sc.isLocal("pict") || sc.isLocal("oMath") || sc.isLocal("oMathPara") {
			sc.skipElement()
			continue
		}
		if docxStreamPosInRanges(sc.tagStart, skipRanges) {
			sc.skipElement()
			continue
		}
		if docxStreamIsWordMLTag(sc, "t") {
			openS := sc.tagStart
			openE := sc.pos
			valS := sc.pos
			sc.skipElement()
			valE := sc.tagStart
			if valE >= valS && valE <= len(paraXML) {
				spans = append(spans, tSpan{
					openStart: openS,
					openEnd:   openE,
					valStart:  valS,
					valEnd:    valE,
					text:      decodeXMLText(paraXML[valS:valE]),
				})
			}
		}
	}
	if len(spans) == 0 {
		return paraXML
	}
	anyChanged := false
	searchFrom := 0
	for {
		var sb strings.Builder
		starts := make([]int, len(spans))
		ends := make([]int, len(spans))
		for i := range spans {
			starts[i] = sb.Len()
			sb.WriteString(spans[i].text)
			ends[i] = sb.Len()
		}
		joined := sb.String()
		if searchFrom >= len(joined) {
			break
		}
		bestPos := -1
		bestKey := ""
		for _, k := range keys {
			if pos := strings.Index(joined[searchFrom:], k); pos >= 0 {
				abs := searchFrom + pos
				if bestPos < 0 || abs < bestPos || (abs == bestPos && len(k) > len(bestKey)) {
					bestPos = abs
					bestKey = k
				}
			}
		}
		if bestPos < 0 {
			break
		}
		val := repl[bestKey]
		matchEnd := bestPos + len(bestKey)
		firstHit := -1
		for i := range spans {
			if ends[i] <= bestPos {
				continue
			}
			if starts[i] >= matchEnd {
				break
			}
			if firstHit < 0 {
				firstHit = i
				pre := spans[i].text[:bestPos-starts[i]]
				suf := ""
				if ends[i] > matchEnd {
					suf = spans[i].text[matchEnd-starts[i]:]
				}
				spans[i].text = pre + val + suf
			} else if ends[i] <= matchEnd {
				spans[i].text = ""
			} else {
				spans[i].text = spans[i].text[matchEnd-starts[i]:]
			}
			spans[i].changed = true
		}
		anyChanged = true
		searchFrom = bestPos + len(val)
	}
	if !anyChanged {
		return paraXML
	}
	var out bytes.Buffer
	out.Grow(len(paraXML) + 64)
	cursor := 0
	for _, sp := range spans {
		if !sp.changed {
			continue
		}
		out.Write(paraXML[cursor:sp.openStart])
		openTag := paraXML[sp.openStart:sp.openEnd]
		if !bytes.Contains(openTag, []byte("xml:space")) && len(openTag) >= 2 && openTag[len(openTag)-1] == '>' {
			out.Write(openTag[:len(openTag)-1])
			out.WriteString(` xml:space="preserve">`)
		} else {
			out.Write(openTag)
		}
		writeXMLEscaped(&out, sp.text)
		cursor = sp.valEnd
	}
	out.Write(paraXML[cursor:])
	return out.Bytes()
}

// docxStreamApplyMailMergeInParagraphXML 在单个段落XML切片内流式替换简单域与复杂域MERGEFIELD，保留穿插的非域节点、单Run多内容及单Run多域事件
// 入参: paraXML 单个段落原始XML字节, rec 邮件合并字段记录映射表, skipRanges 已保护跳过区间, nsBase 当前命名空间绑定切片
// 返回: []byte 合并替换后的段落XML字节, [][2]int 调整偏移后的保护区间切片
func docxStreamApplyMailMergeInParagraphXML(paraXML []byte, rec map[string]string, skipRanges [][2]int, nsBase []xmlNSBinding) ([]byte, [][2]int) {
	paraXML = stripUTF8BOM(paraXML)
	if len(paraXML) == 0 || len(rec) == 0 {
		return paraXML, skipRanges
	}
	resolveMerge := func(instr string) (string, bool) {
		fp := docxParseFieldInstruction(strings.TrimSpace(instr))
		if fp.cmd != "MERGEFIELD" || len(fp.args) == 0 {
			return "", false
		}
		val, ok := docxStreamLookupMapFold(rec, fp.args[0])
		if !ok {
			return "", false
		}
		if fmtSw := fp.switches[`\*`]; fmtSw != "" {
			val = docxFormatFieldText(val, fmtSw)
		}
		return val, true
	}
	extractFirstRPr := func(seg []byte, segNS []xmlNSBinding) []byte {
		s := docxStreamNewXMLScannerWithNS(seg, segNS)
		for s.next() {
			if (s.kind == xmlStart || s.kind == xmlSelfClose) && docxStreamIsWordMLTag(s, "rPr") {
				st := s.tagStart
				if s.kind == xmlStart {
					s.skipElement()
				}
				if st >= 0 && s.pos > st && s.pos <= len(seg) {
					return seg[st:s.pos]
				}
				break
			}
		}
		return nil
	}
	type repSpan struct {
		start int
		end   int
		rep   []byte
	}
	applyRepSpans := func(src []byte, spans []repSpan, ranges [][2]int) ([]byte, [][2]int) {
		if len(spans) == 0 {
			return src, ranges
		}
		sort.Slice(spans, func(i, j int) bool {
			return spans[i].start < spans[j].start
		})
		var b bytes.Buffer
		var nextRanges [][2]int
		if len(ranges) > 0 {
			nextRanges = make([][2]int, len(ranges))
			copy(nextRanges, ranges)
		}
		c := 0
		for _, rp := range spans {
			if rp.start < c {
				continue
			}
			b.Write(src[c:rp.start])
			b.Write(rp.rep)
			diff := len(rp.rep) - (rp.end - rp.start)
			for i := range nextRanges {
				if ranges[i][0] >= rp.end {
					nextRanges[i][0] += diff
					nextRanges[i][1] += diff
				}
			}
			c = rp.end
		}
		b.Write(src[c:])
		return b.Bytes(), nextRanges
	}
	var reps []repSpan
	sc := docxStreamNewXMLScannerWithNS(paraXML, nsBase)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		if sc.isLocal("txbxContent") || sc.isLocal("drawing") || sc.isLocal("pict") || sc.isLocal("oMath") || sc.isLocal("oMathPara") {
			sc.skipElement()
			continue
		}
		if docxStreamPosInRanges(sc.tagStart, skipRanges) {
			sc.skipElement()
			continue
		}
		if docxStreamIsWordMLTag(sc, "fldSimple") {
			instr := sc.attrValue("instr")
			st := sc.tagStart
			fNS := docxStreamCloneNSBase(sc.nsStack)
			wPfx := docxStreamWordMLTagPrefix(fNS, sc.rawName)
			sc.skipElement()
			ed := sc.pos
			if val, ok := resolveMerge(instr); ok && st >= 0 && ed > st {
				rPr := extractFirstRPr(paraXML[st:ed], fNS)
				var rb bytes.Buffer
				rb.WriteByte('<')
				rb.WriteString(wPfx)
				rb.WriteString("r>")
				rb.Write(rPr)
				rb.WriteByte('<')
				rb.WriteString(wPfx)
				rb.WriteString(`t xml:space="preserve">`)
				writeXMLEscaped(&rb, val)
				rb.WriteString("</")
				rb.WriteString(wPfx)
				rb.WriteString("t></")
				rb.WriteString(wPfx)
				rb.WriteString("r>")
				reps = append(reps, repSpan{start: st, end: ed, rep: rb.Bytes()})
			}
		}
	}
	cur, curRanges := applyRepSpans(paraXML, reps, skipRanges)
	if !bytes.Contains(cur, []byte("fldChar")) {
		return cur, curRanges
	}
	type runChild struct {
		kind     string
		local    string
		instr    string
		raw      []byte
		removed  bool
		replaced bool
		repVal   string
		repRPr   []byte
		repWPfx  string
	}
	type runInfo struct {
		start    int
		end      int
		openTag  []byte
		closeTag []byte
		rPr      []byte
		wPfx     string
		children []runChild
		dirty    bool
	}
	type flatEvt struct {
		runIdx int
		chIdx  int
	}
	var runs []runInfo
	var evts []flatEvt
	sc2 := docxStreamNewXMLScannerWithNS(cur, nsBase)
	for sc2.next() {
		if sc2.kind != xmlStart {
			continue
		}
		if sc2.isLocal("txbxContent") || sc2.isLocal("drawing") || sc2.isLocal("pict") || sc2.isLocal("oMath") || sc2.isLocal("oMathPara") {
			sc2.skipElement()
			continue
		}
		if docxStreamPosInRanges(sc2.tagStart, curRanges) {
			sc2.skipElement()
			continue
		}
		if docxStreamIsWordMLTag(sc2, "r") {
			rs := sc2.tagStart
			openEnd := sc2.pos
			runNS := docxStreamCloneNSBase(sc2.nsStack)
			wPfx := docxStreamWordMLTagPrefix(runNS, sc2.rawName)
			sc2.skipElement()
			closeStart := sc2.tagStart
			re := sc2.pos
			if rs < 0 || openEnd < rs || closeStart < openEnd || re > len(cur) {
				continue
			}
			innerSeg := cur[openEnd:closeStart]
			ri := runInfo{
				start:    rs,
				end:      re,
				openTag:  cur[rs:openEnd],
				closeTag: cur[closeStart:re],
				wPfx:     wPfx,
			}
			sub := docxStreamNewXMLScannerWithNS(innerSeg, runNS)
			for sub.next() {
				if sub.kind != xmlStart && sub.kind != xmlSelfClose {
					continue
				}
				cs := sub.tagStart
				loc := string(sub.local)
				if docxStreamIsWordMLTag(sub, "rPr") {
					if sub.kind == xmlStart {
						sub.skipElement()
					}
					if cs >= 0 && sub.pos > cs && sub.pos <= len(innerSeg) {
						ri.rPr = innerSeg[cs:sub.pos]
					}
					continue
				}
				if docxStreamIsWordMLTag(sub, "fldChar") {
					ft := strings.ToLower(strings.TrimSpace(sub.attrValue("fldCharType")))
					if sub.kind == xmlStart {
						sub.skipElement()
					}
					if cs >= 0 && sub.pos > cs && sub.pos <= len(innerSeg) {
						kind := ft
						if kind == "" {
							kind = "other"
						}
						ri.children = append(ri.children, runChild{kind: kind, local: loc, raw: innerSeg[cs:sub.pos]})
					}
					continue
				}
				if docxStreamIsWordMLTag(sub, "instrText") {
					instrTxt := ""
					if sub.kind == xmlStart {
						instrTxt = sub.readElementText()
					}
					if cs >= 0 && sub.pos > cs && sub.pos <= len(innerSeg) {
						ri.children = append(ri.children, runChild{kind: "instr", local: loc, instr: instrTxt, raw: innerSeg[cs:sub.pos]})
					}
					continue
				}
				if sub.kind == xmlStart {
					sub.skipElement()
				}
				if cs >= 0 && sub.pos > cs && sub.pos <= len(innerSeg) {
					ri.children = append(ri.children, runChild{kind: "other", local: loc, raw: innerSeg[cs:sub.pos]})
				}
			}
			rIdx := len(runs)
			runs = append(runs, ri)
			for ci := range runs[rIdx].children {
				evts = append(evts, flatEvt{runIdx: rIdx, chIdx: ci})
			}
		}
	}
	for ei := 0; ei < len(evts); ei++ {
		if runs[evts[ei].runIdx].children[evts[ei].chIdx].kind != "begin" {
			continue
		}
		depth := 0
		var instrBuf strings.Builder
		var resRPr []byte
		inResult := false
		endEvt := -1
		for ej := ei; ej < len(evts); ej++ {
			ch := &runs[evts[ej].runIdx].children[evts[ej].chIdx]
			switch ch.kind {
			case "begin":
				depth++
			case "separate":
				if depth == 1 {
					inResult = true
				}
			case "end":
				depth--
				if depth == 0 {
					endEvt = ej
				}
			case "instr":
				if depth == 1 && !inResult {
					instrBuf.WriteString(ch.instr)
				}
			default:
				if depth == 1 && inResult && len(resRPr) == 0 && len(runs[evts[ej].runIdx].rPr) > 0 {
					resRPr = runs[evts[ej].runIdx].rPr
				}
			}
			if endEvt >= 0 {
				break
			}
		}
		if endEvt < 0 {
			continue
		}
		if val, ok := resolveMerge(instrBuf.String()); ok {
			if len(resRPr) == 0 {
				resRPr = runs[evts[ei].runIdx].rPr
			}
			firstRun := &runs[evts[ei].runIdx]
			firstCh := &firstRun.children[evts[ei].chIdx]
			firstCh.replaced = true
			firstCh.repVal = val
			firstCh.repRPr = resRPr
			firstCh.repWPfx = firstRun.wPfx
			firstRun.dirty = true
			for k := ei + 1; k <= endEvt; k++ {
				rk := &runs[evts[k].runIdx]
				ck := &rk.children[evts[k].chIdx]
				if ck.kind == "other" && (ck.local == "commentReference" || ck.local == "footnoteReference" || ck.local == "endnoteReference") {
					continue
				}
				ck.removed = true
				rk.dirty = true
			}
			ei = endEvt
		}
	}
	var cReps []repSpan
	for i := range runs {
		ri := &runs[i]
		if !ri.dirty {
			continue
		}
		var rb bytes.Buffer
		inOrigRun := false
		openOrigRun := func() {
			if !inOrigRun {
				rb.Write(ri.openTag)
				rb.Write(ri.rPr)
				inOrigRun = true
			}
		}
		closeOrigRun := func() {
			if inOrigRun {
				rb.Write(ri.closeTag)
				inOrigRun = false
			}
		}
		for ci := range ri.children {
			ch := &ri.children[ci]
			if ch.removed {
				continue
			}
			if ch.replaced {
				closeOrigRun()
				rb.WriteByte('<')
				rb.WriteString(ch.repWPfx)
				rb.WriteString("r>")
				rb.Write(ch.repRPr)
				rb.WriteByte('<')
				rb.WriteString(ch.repWPfx)
				rb.WriteString(`t xml:space="preserve">`)
				writeXMLEscaped(&rb, ch.repVal)
				rb.WriteString("</")
				rb.WriteString(ch.repWPfx)
				rb.WriteString("t></")
				rb.WriteString(ch.repWPfx)
				rb.WriteString("r>")
				continue
			}
			openOrigRun()
			rb.Write(ch.raw)
		}
		closeOrigRun()
		cReps = append(cReps, repSpan{start: ri.start, end: ri.end, rep: rb.Bytes()})
	}
	return applyRepSpans(cur, cReps, curRanges)
}

// docxStreamTransformSDTXML 流式匹配sdt的tag或alias并替换内容，同时透传命名空间、返回受保护子区间并采集带dataBinding的SDT以便回写CustomXML
// 入参: sdtXML 单个sdt原始XML字节, sdtVals SDT键值映射表, replKeys 排序占位符键, repl 占位符映射表, mergeRec 邮件合并记录, boundOut 绑定SDT收集切片指针, inParagraph 是否位于段落行内上下文, nsBase 当前命名空间绑定切片
// 返回: []byte 变换后的SDT XML字节, [][2]int 相对返回切片起点的已保护跳过区间切片
func docxStreamTransformSDTXML(sdtXML []byte, sdtVals map[string]string, replKeys []string, repl map[string]string, mergeRec map[string]string, boundOut *[]*WordSDT, inParagraph bool, nsBase []xmlNSBinding) ([]byte, [][2]int) {
	if len(sdtXML) == 0 {
		return sdtXML, nil
	}
	tag, alias, sdtType := "", "", ""
	var db *WordSDTDataBinding
	prStart, prEnd := -1, -1
	cntStart, cntEnd := -1, -1
	cntTagStart, cntTagEnd := -1, -1
	cntSelfClose := false
	cntRawName := ""
	sdtNS := nsBase
	prNS := nsBase
	cntNS := nsBase
	sc := docxStreamNewXMLScannerWithNS(sdtXML, nsBase)
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 0 && sc.kind == xmlStart {
				sdtNS = docxStreamCloneNSBase(sc.nsStack)
			}
			if depth == 1 {
				if sc.isLocal("sdtPr") {
					prStart = sc.tagStart
					prNS = sdtNS
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					prEnd = sc.pos
					sub := docxStreamNewXMLScannerWithNS(sdtXML[prStart:prEnd], prNS)
					for sub.next() {
						if sub.kind == xmlStart || sub.kind == xmlSelfClose {
							switch string(sub.local) {
							case "tag":
								tag = sub.attrValue("val")
							case "alias":
								alias = sub.attrValue("val")
							case "checkbox":
								sdtType = "checkbox"
							case "date":
								sdtType = "date"
							case "picture":
								sdtType = "picture"
							case "dataBinding":
								db = &WordSDTDataBinding{
									XPath:          sub.attrValue("xpath"),
									PrefixMappings: sub.attrValue("prefixMappings"),
									StoreItemID:    sub.attrValue("storeItemID"),
								}
							}
						}
					}
					continue
				}
				if sc.isLocal("sdtContent") {
					cntTagStart = sc.tagStart
					cntRawName = string(sc.rawName)
					cntNS = docxStreamCloneNSBase(sc.nsStack)
					if sc.kind == xmlStart {
						cntStart = sc.pos
						sc.skipElement()
						cntEnd = sc.tagStart
						cntTagEnd = sc.pos
						cntSelfClose = false
					} else {
						cntStart = sc.pos
						cntEnd = sc.pos
						cntTagEnd = sc.pos
						cntSelfClose = true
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
	matchedVal := ""
	matched := false
	if len(sdtVals) > 0 {
		if tag != "" {
			if v, ok := docxStreamLookupMapFold(sdtVals, tag); ok {
				matchedVal = v
				matched = true
			}
		}
		if !matched && alias != "" {
			if v, ok := docxStreamLookupMapFold(sdtVals, alias); ok {
				matchedVal = v
				matched = true
			}
		}
	}
	if !matched {
		if !cntSelfClose && cntStart >= 0 && cntEnd >= cntStart && cntEnd <= len(sdtXML) {
			inner, innerProt := docxStreamTransformXMLContextWithNS(sdtXML[cntStart:cntEnd], repl, sdtVals, mergeRec, boundOut, inParagraph, cntNS)
			var shifted [][2]int
			if inParagraph && len(innerProt) > 0 {
				shifted = make([][2]int, len(innerProt))
				for i, rg := range innerProt {
					shifted[i] = [2]int{cntStart + rg[0], cntStart + rg[1]}
				}
			}
			if !bytes.Equal(inner, sdtXML[cntStart:cntEnd]) {
				var out bytes.Buffer
				out.Write(sdtXML[:cntStart])
				out.Write(inner)
				out.Write(sdtXML[cntEnd:])
				return out.Bytes(), shifted
			}
			return sdtXML, shifted
		}
		return sdtXML, nil
	}
	checked := false
	dispVal := matchedVal
	if sdtType == "checkbox" {
		low := strings.ToLower(strings.TrimSpace(matchedVal))
		checked = low == "1" || low == "true" || low == "yes" || low == "on" || low == "☑" || low == "x"
		if checked {
			dispVal = "☑"
		} else {
			dispVal = "☐"
		}
	}
	prBytes := []byte(nil)
	if prStart >= 0 && prEnd > prStart && prEnd <= len(sdtXML) {
		prBytes = sdtXML[prStart:prEnd]
		var cleanPr bytes.Buffer
		psc := docxStreamNewXMLScannerWithNS(prBytes, prNS)
		cursor := 0
		sawChecked := false
		for psc.next() {
			if (psc.kind == xmlStart || psc.kind == xmlSelfClose) && psc.isLocal("showingPlcHdr") {
				cleanPr.Write(prBytes[cursor:psc.tagStart])
				if psc.kind == xmlStart {
					psc.skipElement()
				}
				cursor = psc.pos
			} else if sdtType == "checkbox" && (psc.kind == xmlStart || psc.kind == xmlSelfClose) && psc.isLocal("checked") {
				sawChecked = true
				cleanPr.Write(prBytes[cursor:psc.tagStart])
				parentNS := make([]xmlNSBinding, 0, len(psc.nsStack))
				for _, b := range psc.nsStack {
					if b.depth < psc.depth {
						parentNS = append(parentNS, xmlNSBinding{prefix: b.prefix, uri: b.uri, depth: -1})
					}
				}
				cleanPr.WriteString(docxStreamW14CheckedTag(parentNS, psc.rawName, checked))
				if psc.kind == xmlStart {
					psc.skipElement()
				}
				cursor = psc.pos
			} else if sdtType == "date" && (psc.kind == xmlStart || psc.kind == xmlSelfClose) && psc.isLocal("date") {
				cleanPr.Write(prBytes[cursor:psc.tagStart])
				parentNS := make([]xmlNSBinding, 0, len(psc.nsStack))
				for _, b := range psc.nsStack {
					if b.depth < psc.depth {
						parentNS = append(parentNS, xmlNSBinding{prefix: b.prefix, uri: b.uri, depth: -1})
					}
				}
				cleanPr.Write(docxStreamPatchDateOpenTag(prBytes[psc.tagStart:psc.pos], matchedVal, parentNS))
				cursor = psc.pos
			}
		}
		cleanPr.Write(prBytes[cursor:])
		prBytes = cleanPr.Bytes()
		if sdtType == "checkbox" && !sawChecked {
			var insPr bytes.Buffer
			csc := docxStreamNewXMLScannerWithNS(prBytes, prNS)
			injected := false
			for csc.next() {
				if (csc.kind == xmlStart || csc.kind == xmlSelfClose) && csc.isLocal("checkbox") {
					chkNS := docxStreamCloneNSBase(csc.nsStack)
					chkTag := docxStreamW14CheckedTag(chkNS, csc.rawName, checked)
					if csc.kind == xmlSelfClose {
						rawTag := prBytes[csc.tagStart:csc.pos]
						insPr.Write(prBytes[:csc.tagStart])
						insPr.Write(rawTag[:len(rawTag)-2])
						insPr.WriteByte('>')
						insPr.WriteString(chkTag)
						insPr.WriteString("</")
						insPr.Write(csc.rawName)
						insPr.WriteByte('>')
						insPr.Write(prBytes[csc.pos:])
					} else {
						insPr.Write(prBytes[:csc.pos])
						insPr.WriteString(chkTag)
						insPr.Write(prBytes[csc.pos:])
					}
					injected = true
					break
				}
			}
			if injected {
				prBytes = insPr.Bytes()
			}
		}
	}
	if db != nil && db.XPath != "" && boundOut != nil {
		bSDT := &WordSDT{
			Tag:         tag,
			Alias:       alias,
			Type:        sdtType,
			Checked:     checked,
			DataBinding: db,
			Runs:        []WordRun{{Text: dispVal}},
		}
		if sdtType == "date" {
			bSDT.FullDate = matchedVal
		}
		*boundOut = append(*boundOut, bSDT)
	}
	cntWPfx := docxStreamWordMLTagPrefix(cntNS, []byte(cntRawName))
	var cntBytes []byte
	if cntTagStart >= 0 && cntTagEnd >= cntTagStart && cntTagEnd <= len(sdtXML) {
		type tLoc struct {
			openStart int
			openEnd   int
			valStart  int
			valEnd    int
			selfClose bool
			rawName   string
		}
		var tlocs []tLoc
		var origCnt []byte
		if !cntSelfClose && cntStart >= 0 && cntEnd >= cntStart && cntEnd <= len(sdtXML) {
			origCnt = sdtXML[cntStart:cntEnd]
			tsc := docxStreamNewXMLScannerWithNS(origCnt, cntNS)
			for tsc.next() {
				if tsc.kind == xmlStart && (tsc.isLocal("drawing") || tsc.isLocal("pict") || tsc.isLocal("oMath") || tsc.isLocal("oMathPara")) {
					tsc.skipElement()
					continue
				}
				if tsc.kind == xmlStart && docxStreamIsWordMLTag(tsc, "t") {
					os := tsc.tagStart
					oe := tsc.pos
					vs := tsc.pos
					tsc.skipElement()
					ve := tsc.tagStart
					if ve >= vs && ve <= len(origCnt) {
						tlocs = append(tlocs, tLoc{openStart: os, openEnd: oe, valStart: vs, valEnd: ve})
					}
				} else if tsc.kind == xmlSelfClose && docxStreamIsWordMLTag(tsc, "t") {
					tlocs = append(tlocs, tLoc{openStart: tsc.tagStart, openEnd: tsc.pos, valStart: tsc.pos, valEnd: tsc.pos, selfClose: true, rawName: string(tsc.rawName)})
				}
			}
		}
		if len(tlocs) > 0 {
			var cb bytes.Buffer
			cur := 0
			for i, tl := range tlocs {
				cb.Write(origCnt[cur:tl.openStart])
				openTag := origCnt[tl.openStart:tl.openEnd]
				if tl.selfClose {
					if i == 0 && dispVal != "" {
						base := openTag[:len(openTag)-2]
						cb.Write(base)
						if !bytes.Contains(base, []byte("xml:space")) {
							cb.WriteString(` xml:space="preserve"`)
						}
						cb.WriteByte('>')
						writeXMLEscaped(&cb, dispVal)
						cb.WriteString("</")
						cb.WriteString(tl.rawName)
						cb.WriteByte('>')
					} else {
						cb.Write(openTag)
					}
					cur = tl.openEnd
					continue
				}
				if !bytes.Contains(openTag, []byte("xml:space")) && len(openTag) >= 2 && openTag[len(openTag)-1] == '>' {
					cb.Write(openTag[:len(openTag)-1])
					cb.WriteString(` xml:space="preserve">`)
				} else {
					cb.Write(openTag)
				}
				if i == 0 {
					writeXMLEscaped(&cb, dispVal)
				}
				cur = tl.valEnd
			}
			cb.Write(origCnt[cur:])
			cntBytes = cb.Bytes()
		} else if patchedTbl, ok := docxStreamInsertTextIntoTableSDTContent(origCnt, dispVal, cntNS); ok {
			cntBytes = patchedTbl
		} else {
			var cb bytes.Buffer
			if inParagraph {
				cb.WriteString(`<` + cntWPfx + `r><` + cntWPfx + `t xml:space="preserve">`)
				writeXMLEscaped(&cb, dispVal)
				cb.WriteString(`</` + cntWPfx + `t></` + cntWPfx + `r>`)
			} else {
				cb.WriteString(`<` + cntWPfx + `p><` + cntWPfx + `r><` + cntWPfx + `t xml:space="preserve">`)
				writeXMLEscaped(&cb, dispVal)
				cb.WriteString(`</` + cntWPfx + `t></` + cntWPfx + `r></` + cntWPfx + `p>`)
			}
			cntBytes = cb.Bytes()
		}
	}
	var out bytes.Buffer
	out.Grow(len(sdtXML) + len(dispVal) + 64)
	if prStart >= 0 && prEnd > prStart && cntTagStart >= prEnd && cntTagEnd >= cntTagStart && cntTagEnd <= len(sdtXML) {
		out.Write(sdtXML[:prStart])
		out.Write(prBytes)
		if cntSelfClose {
			rawCntTag := sdtXML[cntTagStart:cntTagEnd]
			out.Write(sdtXML[prEnd:cntTagStart])
			if len(rawCntTag) >= 2 && bytes.HasSuffix(rawCntTag, []byte("/>")) {
				out.Write(rawCntTag[:len(rawCntTag)-2])
				out.WriteByte('>')
			} else {
				out.WriteString(`<` + cntWPfx + `sdtContent>`)
			}
			out.Write(cntBytes)
			if cntRawName != "" {
				out.WriteString("</")
				out.WriteString(cntRawName)
				out.WriteByte('>')
			} else {
				out.WriteString(`</` + cntWPfx + `sdtContent>`)
			}
			out.Write(sdtXML[cntTagEnd:])
		} else {
			out.Write(sdtXML[prEnd:cntStart])
			out.Write(cntBytes)
			out.Write(sdtXML[cntEnd:])
		}
		res := out.Bytes()
		return res, [][2]int{{0, len(res)}}
	}
	return sdtXML, [][2]int{{0, len(sdtXML)}}
}

// docxStreamTransformXML 对任意DOCX正文或页眉页脚XML切片按块流式应用模板占位符替换、SDT填充与MailMerge
// 入参: data 原始XML字节, repl 占位符替换表, sdtVals SDT填充表, mergeRec 邮件合并记录, boundOut 绑定SDT收集切片指针
// 返回: []byte 变换后的XML字节
func docxStreamTransformXML(data []byte, repl map[string]string, sdtVals map[string]string, mergeRec map[string]string, boundOut *[]*WordSDT) []byte {
	out, _ := docxStreamTransformXMLContextWithNS(data, repl, sdtVals, mergeRec, boundOut, false, nil)
	return out
}

// docxStreamTransformXMLContextWithNS 携带段落层级状态与父级命名空间绑定执行模板占位符替换、SDT填充与MailMerge并冒泡保护区
// 入参: data 原始XML字节, repl 占位符替换表, sdtVals SDT填充表, mergeRec 邮件合并记录, boundOut 绑定SDT收集切片指针, inParagraph 当前是否处于段落内部, nsBase 父级命名空间绑定切片
// 返回: []byte 变换后的XML字节, [][2]int 相对返回切片起点的已保护跳过区间切片
func docxStreamTransformXMLContextWithNS(data []byte, repl map[string]string, sdtVals map[string]string, mergeRec map[string]string, boundOut *[]*WordSDT, inParagraph bool, nsBase []xmlNSBinding) ([]byte, [][2]int) {
	data = stripUTF8BOM(data)
	if len(data) == 0 || (len(repl) == 0 && len(sdtVals) == 0 && len(mergeRec) == 0) {
		return data, nil
	}
	var replKeys []string
	if len(repl) > 0 {
		replKeys = make([]string, 0, len(repl))
		for k := range repl {
			if k != "" {
				replKeys = append(replKeys, k)
			}
		}
		sort.Slice(replKeys, func(i, j int) bool {
			if len(replKeys[i]) != len(replKeys[j]) {
				return len(replKeys[i]) > len(replKeys[j])
			}
			return replKeys[i] < replKeys[j]
		})
	}
	var out bytes.Buffer
	out.Grow(len(data) + 128)
	var outProtected [][2]int
	cursor := 0
	sc := docxStreamNewXMLScannerWithNS(data, nsBase)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		if docxStreamIsWordMLTag(sc, "sdt") && len(sdtVals) > 0 {
			st := sc.tagStart
			parentNS := make([]xmlNSBinding, 0, len(sc.nsStack))
			for _, b := range sc.nsStack {
				if b.depth < sc.depth {
					parentNS = append(parentNS, xmlNSBinding{prefix: b.prefix, uri: b.uri, depth: -1})
				}
			}
			sc.skipElement()
			ed := sc.pos
			if st >= cursor && ed <= len(data) {
				out.Write(data[cursor:st])
				baseOff := out.Len()
				transformed, subProt := docxStreamTransformSDTXML(data[st:ed], sdtVals, replKeys, repl, mergeRec, boundOut, inParagraph, parentNS)
				out.Write(transformed)
				if inParagraph && len(subProt) > 0 {
					for _, rg := range subProt {
						outProtected = append(outProtected, [2]int{baseOff + rg[0], baseOff + rg[1]})
					}
				}
				cursor = ed
			}
			continue
		}
		if sc.isLocal("txbxContent") || docxStreamIsWordMLTag(sc, "tc") {
			openStart := sc.tagStart
			openEnd := sc.pos
			elemNS := docxStreamCloneNSBase(sc.nsStack)
			isTxbx := sc.isLocal("txbxContent")
			sc.skipElement()
			closeStart := sc.tagStart
			closeEnd := sc.pos
			if openStart >= cursor && openEnd >= openStart && closeStart >= openEnd && closeEnd <= len(data) {
				out.Write(data[cursor:openEnd])
				protStart := out.Len() - (openEnd - openStart)
				innerOut, _ := docxStreamTransformXMLContextWithNS(data[openEnd:closeStart], repl, sdtVals, mergeRec, boundOut, false, elemNS)
				out.Write(innerOut)
				out.Write(data[closeStart:closeEnd])
				if inParagraph && isTxbx {
					outProtected = append(outProtected, [2]int{protStart, out.Len()})
				}
				cursor = closeEnd
			}
			continue
		}
		if docxStreamIsWordMLTag(sc, "p") {
			openStart := sc.tagStart
			openEnd := sc.pos
			pNS := docxStreamCloneNSBase(sc.nsStack)
			sc.skipElement()
			closeStart := sc.tagStart
			closeEnd := sc.pos
			if openStart >= cursor && openEnd >= openStart && closeStart >= openEnd && closeEnd <= len(data) {
				out.Write(data[cursor:openStart])
				inner := data[openEnd:closeStart]
				var pb bytes.Buffer
				pb.Grow(closeEnd - openStart + 32)
				pb.Write(data[openStart:openEnd])
				var protected [][2]int
				inCur := 0
				isc := docxStreamNewXMLScannerWithNS(inner, pNS)
				for isc.next() {
					if isc.kind != xmlStart {
						continue
					}
					if isc.isLocal("txbxContent") {
						tOpenStart := isc.tagStart
						tOpenEnd := isc.pos
						tNS := docxStreamCloneNSBase(isc.nsStack)
						isc.skipElement()
						tCloseStart := isc.tagStart
						tCloseEnd := isc.pos
						if tOpenStart >= inCur && tCloseEnd <= len(inner) {
							pb.Write(inner[inCur:tOpenEnd])
							protStart := pb.Len() - (tOpenEnd - tOpenStart)
							tInner, _ := docxStreamTransformXMLContextWithNS(inner[tOpenEnd:tCloseStart], repl, sdtVals, mergeRec, boundOut, false, tNS)
							pb.Write(tInner)
							pb.Write(inner[tCloseStart:tCloseEnd])
							protected = append(protected, [2]int{protStart, pb.Len()})
							inCur = tCloseEnd
						}
						continue
					}
					if docxStreamIsWordMLTag(isc, "sdt") && len(sdtVals) > 0 {
						sStart := isc.tagStart
						sParentNS := make([]xmlNSBinding, 0, len(isc.nsStack))
						for _, b := range isc.nsStack {
							if b.depth < isc.depth {
								sParentNS = append(sParentNS, xmlNSBinding{prefix: b.prefix, uri: b.uri, depth: -1})
							}
						}
						isc.skipElement()
						sEnd := isc.pos
						if sStart >= inCur && sEnd <= len(inner) {
							pb.Write(inner[inCur:sStart])
							protStart := pb.Len()
							nextSDT, subProt := docxStreamTransformSDTXML(inner[sStart:sEnd], sdtVals, replKeys, repl, mergeRec, boundOut, true, sParentNS)
							pb.Write(nextSDT)
							for _, rg := range subProt {
								protected = append(protected, [2]int{protStart + rg[0], protStart + rg[1]})
							}
							inCur = sEnd
						}
					}
				}
				pb.Write(inner[inCur:])
				pb.Write(data[closeStart:closeEnd])
				pBytes := pb.Bytes()
				if len(mergeRec) > 0 {
					pBytes, protected = docxStreamApplyMailMergeInParagraphXML(pBytes, mergeRec, protected, pNS)
				}
				if len(replKeys) > 0 {
					pBytes = docxStreamReplaceTextInParagraphXML(pBytes, replKeys, repl, protected, pNS)
				}
				out.Write(pBytes)
				cursor = closeEnd
			}
		}
	}
	if cursor < len(data) {
		out.Write(data[cursor:])
	}
	return out.Bytes(), outProtected
}

// docxStreamCollectXMLRunes 扫描DOCX XML字节切片内全部<w:t>文本节点并将字符登记至用字集合
// 入参: dst 用字集合指针, data 待扫描XML字节
func docxStreamCollectXMLRunes(dst *map[rune]bool, data []byte) {
	if dst == nil || len(data) == 0 {
		return
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("t") {
			txt := sc.readElementText()
			if txt == "" {
				continue
			}
			if *dst == nil {
				*dst = make(map[rune]bool, 128)
			}
			for _, r := range txt {
				if r >= 0x20 {
					(*dst)[r] = true
				}
			}
		}
	}
}

// docxStreamParseBackgroundXML 从<w:background>原始XML片段解析页面背景纯色、渐变或图片填充
// 入参: p DOCX解析器指针, part 当前部件路径, raw <w:background>原始XML字节
func docxStreamParseBackgroundXML(p *docxParser, part string, raw []byte) {
	if p == nil || len(raw) == 0 {
		return
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("background") {
			var baseBg *gfxgo.Color
			if c, ok := docxResolveWordColor(sc.attrValue("color"), sc.attrValue("themeColor"), sc.attrValue("themeTint"), sc.attrValue("themeShade"), p.theme); ok {
				p.pageBg = &c
				baseBg = &c
			}
			if sc.kind == xmlStart {
				for sc.next() {
					if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("fill") {
						ft := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
						if ft == "gradient" || ft == "gradientradial" {
							c1 := gfxgo.White
							if baseBg != nil {
								c1 = *baseBg
							}
							if fc, ok := parseVMLColor(sc.attrValue("color"), 1); ok {
								c1 = fc
							}
							c2 := gfxgo.White
							if fc2, ok := parseVMLColor(sc.attrValue("color2"), 1); ok {
								c2 = fc2
							}
							ang := 0.0
							if av, err := strconv.ParseFloat(strings.TrimSpace(sc.attrValue("angle")), 64); err == nil {
								ang = av
							}
							rad := ang * math.Pi / 180.0
							dx, dy := math.Sin(rad), math.Cos(rad)
							paint := ScenePaint{
								Kind:  ScenePaintLinear,
								Start: gfxgo.Pt(0.5-dx*0.5, 0.5-dy*0.5),
								End:   gfxgo.Pt(0.5+dx*0.5, 0.5+dy*0.5),
								Stops: []SceneGradientStop{{Offset: 0, Color: c1}, {Offset: 1, Color: c2}},
							}
							p.pageBgFill = &paint
						} else if ft == "frame" || ft == "tile" || ft == "pattern" {
							rid := sc.attrValue("id")
							if rid == "" {
								rid = sc.attrValue("relid")
							}
							if rid != "" && p.pkg != nil {
								if target, ok := p.pkg.resolveRel(part, rid); ok {
									if imgRaw, err := p.pkg.readPart(target); err == nil && len(imgRaw) > 0 {
										paint := ScenePaint{
											Kind:        ScenePaintImage,
											ImageData:   imgRaw,
											ImageFormat: baseimg.Detect(imgRaw),
											Tile:        ft == "tile" || ft == "pattern",
										}
										p.pageBgFill = &paint
									}
								}
							}
						}
					}
				}
			}
			break
		}
	}
}

// docxStreamCollectBoundSDTsInBlocks 递归收集已克隆块切片内携带DataBinding的SDT指针（含表行/单元格/形状/VML外链）用于流关闭前同步写回CustomXML
// 入参: blocks 块切片, out 收集切片指针
func docxStreamCollectBoundSDTsInBlocks(blocks []WordBlock, out *[]*WordSDT) {
	seen := make(map[*WordSDT]bool)
	for _, ex := range *out {
		if ex != nil {
			seen[ex] = true
		}
	}
	addChain := func(sdt *WordSDT, isRow bool) {
		for cur := sdt; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			if isRow {
				cur.isTableRowContainer = true
			}
			if cur.DataBinding != nil && cur.DataBinding.XPath != "" {
				*out = append(*out, cur)
			}
		}
	}
	var walkBlocks func(blks []WordBlock)
	var walkShape func(sh *WordShape)
	var walkRuns func(runs []WordRun)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for ci := range sh.Children {
			walkShape(sh.Children[ci])
		}
	}
	walkRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].SDT != nil {
				addChain(runs[i].SDT, false)
				walkRuns(runs[i].SDT.Runs)
				walkBlocks(runs[i].SDT.Blocks)
			}
			if runs[i].Shape != nil {
				walkShape(runs[i].Shape)
			}
			if runs[i].VML != nil {
				for _, vblks := range runs[i].VML.textBoxes {
					walkBlocks(vblks)
				}
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			if blks[i].SDT != nil {
				addChain(blks[i].SDT, false)
				walkBlocks(blks[i].SDT.Blocks)
				walkRuns(blks[i].SDT.Runs)
			}
			if blks[i].Paragraph != nil {
				walkRuns(blks[i].Paragraph.Runs)
			}
			if blks[i].Table != nil {
				for ri := range blks[i].Table.Rows {
					row := &blks[i].Table.Rows[ri]
					addChain(row.SDT, true)
					for ci := range row.Cells {
						addChain(row.Cells[ci].SDT, false)
						walkBlocks(row.Cells[ci].Blocks)
					}
				}
			}
		}
	}
	walkBlocks(blocks)
}

// docxStreamWriteCustomXMLParts 将流式新增或经同步修改的CustomXML部件写入OPC包，在模板模式下保留既有关系且避免重复挂接
// 入参: s 写出状态指针, docPart 主文档路径, parts 待写出CustomXML部件切片, srcPkg 可选源模板OPC包, tplDocRels 源主文档关系切片, writtenParts 已写出部件路径集合, mergedRelParts 待合并保留原局部关系的部件列表指针
func docxStreamWriteCustomXMLParts(s *docxWriterState, docPart string, parts []CustomXMLPart, srcPkg *opcPackage, tplDocRels []opcRel, writtenParts map[string]bool, mergedRelParts *[]string) {
	if s == nil || len(parts) == 0 {
		return
	}
	tplDocTargets := make(map[string]bool)
	if srcPkg != nil {
		for _, rel := range tplDocRels {
			if !matchRelType(rel.Type, relTypeCustomXML) {
				continue
			}
			target := cleanOPCPartPath(srcPkg.resolveTarget(docPart, rel.Target))
			if target != "" {
				tplDocTargets[normalizeOPCPartName(target)] = true
			}
		}
	}
	occupied := make(map[string]bool, len(parts)*2)
	for _, cp := range parts {
		if len(cp.Data) == 0 {
			continue
		}
		selfItem := normalizeOPCPartName(cp.Path)
		selfProps := normalizeOPCPartName(cp.ItemPropsPath)
		exists := func(norm string) bool {
			if occupied[norm] || s.ow.hasPart(norm) {
				return true
			}
			if norm == selfItem || norm == selfProps {
				return false
			}
			return srcPkg != nil && srcPkg.hasPart(norm)
		}
		itemPath, propsPath := allocCustomXMLPaths(cp, exists)
		normItem := normalizeOPCPartName(itemPath)
		normProps := normalizeOPCPartName(propsPath)
		occupied[normItem] = true
		occupied[normProps] = true
		s.ow.addPart(itemPath, "", cp.Data)
		propsData := cp.PropsXML
		if len(propsData) == 0 {
			propsData = buildCustomXMLProps(cp.ItemID, cp.SchemaURIs)
		}
		s.ow.addPart(propsPath, ctCustomXMLProps, propsData)
		_ = writtenParts
		hasTplPropsRel := false
		if srcPkg != nil && srcPkg.hasPart(itemPath) {
			if itemRels, err := srcPkg.partRelsList(itemPath); err == nil {
				for _, ir := range itemRels {
					if !matchRelType(ir.Type, relTypeCustomXMLProps) {
						continue
					}
					t := normalizeOPCPartName(cleanOPCPartPath(srcPkg.resolveTarget(itemPath, ir.Target)))
					if t == normProps {
						hasTplPropsRel = true
						break
					}
				}
			}
		}
		if hasTplPropsRel {
			if mergedRelParts != nil {
				*mergedRelParts = append(*mergedRelParts, itemPath)
			}
		} else {
			propsRelTarget := opcRelRelativePath(itemPath, propsPath)
			s.addInternalRel(itemPath, relTypeCustomXMLProps, propsRelTarget)
		}
		if !tplDocTargets[normItem] {
			itemRelTarget := opcRelRelativePath(docPart, itemPath)
			s.addInternalRel(docPart, relTypeCustomXML, itemRelTarget)
		}
	}
}

// docxStreamCollectSDTBookmarks 递归收集行内SDT中出现的全部非空书签名称
// 入参: s 内容控件指针, dst 目标书签集合
func docxStreamCollectSDTBookmarks(s *WordSDT, dst map[string]bool) {
	if s == nil {
		return
	}
	for _, sr := range s.Runs {
		for _, bm := range sr.BookmarkNames {
			if bm != "" {
				dst[bm] = true
			}
		}
		if sr.SDT != nil {
			docxStreamCollectSDTBookmarks(sr.SDT, dst)
		}
	}
}

// docxStreamCollectParaBookmarks 收集段落级、Run级及行内SDT中出现的全部非空书签名称集合
// 入参: p 目标段落指针
// 返回: map[string]bool 书签名称集合
func docxStreamCollectParaBookmarks(p *WordParagraph) map[string]bool {
	if p == nil {
		return nil
	}
	out := make(map[string]bool, len(p.Bookmarks)+4)
	for _, bm := range p.Bookmarks {
		if bm != "" {
			out[bm] = true
		}
	}
	for _, r := range p.Runs {
		for _, bm := range r.BookmarkNames {
			if bm != "" {
				out[bm] = true
			}
		}
		if r.SDT != nil {
			docxStreamCollectSDTBookmarks(r.SDT, out)
		}
	}
	return out
}

// docxStreamParseRevisionAttr 从流式XML扫描器当前开始标签属性解析修订元数据
// 入参: sc 流式XML扫描器, typ 修订类型标识
// 返回: *WordRevision 修订元数据指针
func docxStreamParseRevisionAttr(sc *xmlStreamScanner, typ string) *WordRevision {
	id, _ := strconv.Atoi(strings.TrimSpace(sc.attrValue("id")))
	return &WordRevision{
		Type:   typ,
		ID:     id,
		Author: sc.attrValue("author"),
		Date:   sc.attrValue("date"),
	}
}

// docxStreamCloneNotes 深拷贝脚注或尾注条目切片
// 入参: src 源注释切片
// 返回: []WordNote 独立深拷贝切片
func docxStreamCloneNotes(src []WordNote) []WordNote {
	if len(src) == 0 {
		return nil
	}
	out := make([]WordNote, len(src))
	for i, n := range src {
		out[i] = WordNote{
			ID:     n.ID,
			Blocks: docxCloneBlocks(n.Blocks),
		}
	}
	return out
}

// docxStreamCloneCustomXML 深拷贝自定义XML部件切片
// 入参: src 源自定义XML切片
// 返回: []CustomXMLPart 独立深拷贝切片
func docxStreamCloneCustomXML(src []CustomXMLPart) []CustomXMLPart {
	if len(src) == 0 {
		return nil
	}
	out := make([]CustomXMLPart, len(src))
	for i, p := range src {
		cp := p
		cp.Data = bytes.Clone(p.Data)
		cp.PropsXML = bytes.Clone(p.PropsXML)
		if len(p.SchemaURIs) > 0 {
			cp.SchemaURIs = append([]string(nil), p.SchemaURIs...)
		}
		out[i] = cp
	}
	return out
}

// spillToDisk 将当前内存中的正文缓冲溢出至临时文件并立即释放内存占用
// 返回: error 临时文件创建或写入错误
func (d *docxStreamBodyWriter) spillToDisk() error {
	if d == nil || d.w == nil || d.w.bodyFile != nil {
		return nil
	}
	tmp, err := createTempFile(d.w.cfg.tempDir, "ooxgo-docx-body-*.xml")
	if err != nil {
		d.diskFailed = true
		emitStreamWarning(d.w.cfg.warning, "disklessFallback", fmt.Sprintf("docx body temp file unavailable, falling back to memory buffer: %v", err))
		return err
	}
	if d.w.bodyMem != nil && d.w.bodyMem.buf.Len() > 0 {
		if _, werr := tmp.Write(d.w.bodyMem.buf.Bytes()); werr != nil {
			name := tmp.Name()
			_ = tmp.Close()
			_ = os.Remove(name)
			d.diskFailed = true
			emitStreamWarning(d.w.cfg.warning, "disklessFallback", fmt.Sprintf("docx body temp file write failed, falling back to memory buffer: %v", werr))
			return werr
		}
	}
	d.w.bodyFile = tmp
	d.w.bodyMem = nil
	return nil
}

// Write 写入正文XML片段并在超过内存溢盘阈值时自动切换至磁盘临时文件，建盘失败时无缝降级至有界内存缓冲
// 入参: p 待写入字节切片
// 返回: int 实际写入字节数, error 写入或内存超限错误
func (d *docxStreamBodyWriter) Write(p []byte) (int, error) {
	if d == nil || d.w == nil {
		return 0, os.ErrClosed
	}
	if d.w.bodyFile != nil {
		return d.w.bodyFile.Write(p)
	}
	if d.w.bodyMem == nil {
		return 0, os.ErrClosed
	}
	if !d.diskFailed && d.spillThreshold > 0 && int64(d.w.bodyMem.buf.Len())+int64(len(p)) > d.spillThreshold {
		if err := d.spillToDisk(); err == nil && d.w.bodyFile != nil {
			return d.w.bodyFile.Write(p)
		}
	}
	return d.w.bodyMem.Write(p)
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

// releaseSrcReader 幂等释放模板流式写出器持有的源Reader读引用计数
func (w *WordStreamWriter) releaseSrcReader() {
	if w == nil || !w.readerHeld {
		return
	}
	w.readerHeld = false
	src := w.srcReader
	w.srcReader = nil
	if src != nil {
		src.releaseRead()
	}
}

// advanceEstY 以有限步推进估算页码与当前页纵坐标，避免非有限或超大高度触发死循环
// 入参: h 本次追加估算高度pt, pageH 当前节单页可用高度pt
func (w *WordStreamWriter) advanceEstY(h, pageH float64) {
	if math.IsNaN(pageH) || math.IsInf(pageH, 0) || pageH < 144.0 {
		pageH = 144.0
	}
	if math.IsNaN(h) || math.IsInf(h, 0) || h <= 0 {
		return
	}
	if math.IsNaN(w.estY) || math.IsInf(w.estY, 0) || w.estY < 0 {
		w.estY = 0
	}
	if w.estY > 0 && w.estY+h > pageH {
		w.estPage++
		w.estY = h
	} else {
		w.estY += h
	}
	if w.estY > pageH {
		extra := math.Floor(w.estY / pageH)
		if math.IsInf(extra, 0) || extra > 1e9 {
			w.estPage++
			w.estY = 0
			return
		}
		if math.Mod(w.estY, pageH) == 0 && extra >= 1 {
			extra--
		}
		w.estPage += int(extra)
		w.estY -= extra * pageH
		if w.estY > pageH {
			w.estPage++
			w.estY -= pageH
		}
		if math.IsNaN(w.estY) || math.IsInf(w.estY, 0) || w.estY < 0 {
			w.estY = 0
		}
	}
}

// collectStreamTableRowBoundSDTs 采集行级流式表格单行内的绑定SDT与repeatingSection条目映射
// 入参: row 当前流式写入的表格行指针
func (w *WordStreamWriter) collectStreamTableRowBoundSDTs(row *WordTableRow) {
	if w == nil || row == nil {
		return
	}
	var rowChildren []*WordSDT
	for ci := range row.Cells {
		if row.Cells[ci].SDT != nil {
			cpCellSDT := docxCloneSDT(row.Cells[ci].SDT)
			docxStreamCollectBoundSDTsInBlocks([]WordBlock{{Kind: "sdt", SDT: cpCellSDT}}, &rowChildren)
		}
		if len(row.Cells[ci].Blocks) > 0 {
			cpBlks := docxCloneBlocks(row.Cells[ci].Blocks)
			if w.boundTableRepItems == nil {
				w.boundTableRepItems = make(map[*WordSDT][][]*WordSDT)
			}
			docxCollectTableRepeatingSectionItems(cpBlks, w.boundTableRepItems)
			docxStreamCollectBoundSDTsInBlocks(cpBlks, &rowChildren)
		}
	}
	if len(rowChildren) > 0 {
		w.boundSDTs = append(w.boundSDTs, rowChildren...)
	}
	if row.SDT == nil {
		w.streamTableRepLastItem = nil
		w.streamTableRepLastRep = nil
		return
	}
	var repOrig, itemOrig *WordSDT
	seen := make(map[*WordSDT]bool)
	for cur := row.SDT; cur != nil && !seen[cur]; cur = cur.OuterSDT {
		seen[cur] = true
		typ := strings.TrimSpace(cur.Type)
		if strings.EqualFold(typ, "repeatingSectionItem") && itemOrig == nil {
			itemOrig = cur
		}
		if strings.EqualFold(typ, "repeatingSection") && cur.DataBinding != nil && cur.DataBinding.XPath != "" {
			repOrig = cur
			break
		}
	}
	if repOrig == nil {
		w.streamTableRepLastItem = nil
		w.streamTableRepLastRep = nil
		return
	}
	if w.streamTableRepMap == nil {
		w.streamTableRepMap = make(map[*WordSDT]*WordSDT)
	}
	if w.streamTableItemMap == nil {
		w.streamTableItemMap = make(map[*WordSDT]*WordSDT)
	}
	if w.streamTableRepLastIdx == nil {
		w.streamTableRepLastIdx = make(map[*WordSDT]int)
	}
	if w.boundTableRepItems == nil {
		w.boundTableRepItems = make(map[*WordSDT][][]*WordSDT)
	}
	repClone := w.streamTableRepMap[repOrig]
	if repClone == nil {
		repClone = docxCloneSDT(repOrig)
		repClone.isTableRowContainer = true
		w.streamTableRepMap[repOrig] = repClone
		w.boundSDTs = append(w.boundSDTs, repClone)
	}
	var itemClone *WordSDT
	if itemOrig != nil {
		itemClone = w.streamTableItemMap[itemOrig]
		if itemClone == nil {
			itemClone = docxCloneSDT(itemOrig)
			itemClone.isTableRowContainer = true
			itemClone.OuterSDT = repClone
			w.streamTableItemMap[itemOrig] = itemClone
		}
	}
	if itemClone != nil && itemClone == w.streamTableRepLastItem && repClone == w.streamTableRepLastRep {
		if idx, ok := w.streamTableRepLastIdx[repClone]; ok && idx >= 0 && idx < len(w.boundTableRepItems[repClone]) {
			w.boundTableRepItems[repClone][idx] = append(w.boundTableRepItems[repClone][idx], rowChildren...)
		}
		return
	}
	w.boundTableRepItems[repClone] = append(w.boundTableRepItems[repClone], rowChildren)
	w.streamTableRepLastIdx[repClone] = len(w.boundTableRepItems[repClone]) - 1
	w.streamTableRepLastItem = itemClone
	w.streamTableRepLastRep = repClone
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
	if w == nil || w.closed || w.osw == nil || w.bodyBuf == nil || w.st == nil {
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
	if !docxStreamIsFinite(sec.PageWidth) || !docxStreamIsFinite(sec.PageHeight) || !docxStreamIsFinite(sec.MarginTop) || !docxStreamIsFinite(sec.MarginBottom) || !docxStreamIsFinite(sec.MarginLeft) || !docxStreamIsFinite(sec.MarginRight) || !docxStreamIsFinite(sec.Gutter) || !docxStreamIsFinite(sec.HeaderDist) || !docxStreamIsFinite(sec.FooterDist) || sec.PageWidth < 0 || sec.PageHeight < 0 || sec.MarginTop < 0 || sec.MarginBottom < 0 || sec.MarginLeft < 0 || sec.MarginRight < 0 || sec.Gutter < 0 || sec.HeaderDist < 0 || sec.FooterDist < 0 {
		return w.failWrite(fmt.Errorf("%w: invalid page dimension or margin", ErrInvalidArgument))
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
	if norm.ExplicitDifferentOddEven {
		w.evenOdd = norm.DifferentOddEven
		w.evenOddSet = true
	} else if docxSectionEvenOdd(norm) {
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

// collectShapeRunes 递归采集形状及其任意层级嵌套子形状文本框内的全部用字
// 入参: sh 形状指针
func (w *WordStreamWriter) collectShapeRunes(sh *WordShape) {
	if sh == nil {
		return
	}
	w.collectBlocksRunes(sh.Blocks)
	for _, ch := range sh.Children {
		w.collectShapeRunes(ch)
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
			w.collectRunsRunes(r.Ruby.RubyText)
		}
		if r.Math != nil {
			w.collectStringRunes(r.Math.PlainText())
		}
		if r.Shape != nil {
			w.collectShapeRunes(r.Shape)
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
				w.collectStringRunes(blk.Paragraph.MathPara.PlainText())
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
	if !docxStreamIsFinite(widthPt) || !docxStreamIsFinite(heightPt) || widthPt <= 0 || heightPt <= 0 {
		return w.failWrite(fmt.Errorf("%w: page size must be positive finite number", ErrInvalidArgument))
	}
	w.tplSectPrDirty = true
	w.curSec.PageWidth = widthPt
	w.curSec.PageHeight = heightPt
	w.curSec.Landscape = widthPt > heightPt
	return nil
}

// SetMargins 设置当前活跃节的上、右、下、左边距（单位pt）
// 入参: top 上边距pt, right 右边距pt, bottom 下边距pt, left 左边距pt
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetMargins(top, right, bottom, left float64) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if !docxStreamIsFinite(top) || !docxStreamIsFinite(right) || !docxStreamIsFinite(bottom) || !docxStreamIsFinite(left) || top < 0 || right < 0 || bottom < 0 || left < 0 {
		return w.failWrite(fmt.Errorf("%w: margin must be non-negative finite number", ErrInvalidArgument))
	}
	w.tplSectPrDirty = true
	w.curSec.MarginTop = top
	w.curSec.MarginRight = right
	w.curSec.MarginBottom = bottom
	w.curSec.MarginLeft = left
	w.curSec.HasMargins = true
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
			w.curSec.ExplicitDifferentFirst = true
		}
	case "even":
		w.curSec.EvenHeader = ptr
		if ptr != nil {
			w.curSec.DifferentOddEven = true
			w.curSec.ExplicitDifferentOddEven = true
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
			w.curSec.ExplicitDifferentFirst = true
		}
	case "even":
		w.curSec.EvenFooter = ptr
		if ptr != nil {
			w.curSec.DifferentOddEven = true
			w.curSec.ExplicitDifferentOddEven = true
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
	want := strings.TrimSpace(def.ID)
	for i := range w.styles {
		if strings.EqualFold(strings.TrimSpace(w.styles[i].ID), want) {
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

// SetUpdateFieldsOnOpen 显式设置word/settings.xml中的<w:updateFields w:val="true"/>打开时自动更新域开关
// 入参: enabled 是否开启打开文档时自动更新域
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetUpdateFieldsOnOpen(enabled bool) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.updateFieldsSet = true
	w.updateFieldsOnOpen = enabled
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
			ec.QuickFormat = docxCloneBoolPtr(ex.QuickFormat)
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

// SetFootnoteSeparators 设置流式DOCX自定义脚注分隔线、续页分隔线与续注提示块
// 入参: separator 脚注分隔线块, continuationSeparator 续页分隔线块, continuationNotice 续注提示块
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetFootnoteSeparators(separator, continuationSeparator, continuationNotice []WordBlock) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.footnoteSep = docxCloneBlocks(separator)
	w.footnoteContSep = docxCloneBlocks(continuationSeparator)
	w.footnoteContNotice = docxCloneBlocks(continuationNotice)
	return nil
}

// SetEndnoteSeparators 设置流式DOCX自定义尾注分隔线、续页分隔线与续注提示块
// 入参: separator 尾注分隔线块, continuationSeparator 续页分隔线块, continuationNotice 续注提示块
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetEndnoteSeparators(separator, continuationSeparator, continuationNotice []WordBlock) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.endnoteSep = docxCloneBlocks(separator)
	w.endnoteContSep = docxCloneBlocks(continuationSeparator)
	w.endnoteContNotice = docxCloneBlocks(continuationNotice)
	return nil
}

// SetMathProperties 设置流式DOCX的word/settings.xml文档级数学公式属性<m:mathPr>
// 入参: props 数学公式属性指针，nil表示清空
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetMathProperties(props *WordMathProperties) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.mathPropsSet = true
	if props == nil {
		w.mathProps = nil
		return nil
	}
	cp := *props
	w.mathProps = &cp
	return nil
}

// SetLineBreakRules 设置流式DOCX的东亚行首禁排与行尾禁排字符集规则
// 入参: noBefore 行首禁排字符集合, noAfter 行尾禁排字符集合
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetLineBreakRules(noBefore, noAfter string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	w.tplSettingsDirty = true
	w.lineBreakRulesSet = true
	w.noLineBreaksBefore = noBefore
	w.noLineBreaksAfter = noAfter
	return nil
}

// SetTemplateReplacements 配置模板流式写出期间自动执行的跨Run占位符替换映射（覆盖正文与页眉页脚）
// 入参: replacements 占位符到替换文本映射表
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetTemplateReplacements(replacements map[string]string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if len(replacements) == 0 {
		w.tplReplacements = nil
		return nil
	}
	cp := make(map[string]string, len(replacements))
	for k, v := range replacements {
		if k != "" {
			cp[k] = v
		}
	}
	w.tplReplacements = cp
	return nil
}

// SetTemplateSDTValues 配置模板流式写出期间按tag或alias实时填充的SDT内容控件值映射
// 入参: values 内容控件tag或alias到目标值的映射表
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetTemplateSDTValues(values map[string]string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if len(values) == 0 {
		w.tplSDTValues = nil
		return nil
	}
	cp := make(map[string]string, len(values))
	for k, v := range values {
		if strings.TrimSpace(k) != "" {
			cp[k] = v
		}
	}
	w.tplSDTValues = cp
	return nil
}

// SetTemplateMailMerge 配置模板流式写出期间对MERGEFIELD简单域与复杂域实时执行的邮件合并字段记录
// 入参: record 字段名到合并值的映射表
// 返回: error 关闭或粘性错误
func (w *WordStreamWriter) SetTemplateMailMerge(record map[string]string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if len(record) == 0 {
		w.tplMailMerge = nil
		return nil
	}
	cp := make(map[string]string, len(record))
	for k, v := range record {
		if strings.TrimSpace(k) != "" {
			cp[k] = v
		}
	}
	w.tplMailMerge = cp
	return nil
}

// BeginBookmark 开启跨段落书签范围并立即向正文流写出<w:bookmarkStart>
// 入参: name 书签名称
// 返回: error 关闭、名称为空、重复开启或写入错误
func (w *WordStreamWriter) BeginBookmark(name string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	bmName := strings.TrimSpace(name)
	if bmName == "" {
		return w.failWrite(fmt.Errorf("%w: bookmark name is empty", ErrInvalidArgument))
	}
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: cannot start top-level bookmark inside open streaming table", ErrInvalidArgument))
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	if w.openBookmarks == nil {
		w.openBookmarks = make(map[string]int)
	}
	if _, exists := w.openBookmarks[bmName]; exists {
		return w.failWrite(fmt.Errorf("%w: bookmark %q already open", ErrInvalidArgument, bmName))
	}
	w.st.nextBookmarkID++
	id := w.st.nextBookmarkID
	w.openBookmarks[bmName] = id
	w.openBookmarkOrder = append(w.openBookmarkOrder, bmName)
	w.usedBookmarks[bmName] = true
	if w.st.activeBookmarks == nil {
		w.st.activeBookmarks = make(map[string]int)
	}
	if w.st.bookmarkEndPara == nil {
		w.st.bookmarkEndPara = make(map[string]*WordParagraph)
	}
	w.st.activeBookmarks[bmName] = id
	w.st.bookmarkEndPara[bmName] = &docxStreamExternalBookmarkSentinel
	w.scratch.Reset()
	w.scratch.WriteString(`<w:bookmarkStart w:id="`)
	docxWriteInt(&w.scratch, int64(id))
	w.scratch.WriteString(`" w:name="`)
	writeXMLEscaped(&w.scratch, bmName)
	w.scratch.WriteString(`"/>`)
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return nil
}

// EndBookmark 闭合指定跨段落书签范围并立即向正文流写出<w:bookmarkEnd>
// 入参: name 已开启的书签名称
// 返回: error 关闭、未开启或写入错误
func (w *WordStreamWriter) EndBookmark(name string) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before EndBookmark", ErrInvalidArgument))
	}
	bmName := strings.TrimSpace(name)
	id, ok := w.openBookmarks[bmName]
	if !ok {
		return w.failWrite(fmt.Errorf("%w: bookmark %q not open", ErrNotFound, bmName))
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	delete(w.openBookmarks, bmName)
	if w.st != nil {
		delete(w.st.activeBookmarks, bmName)
		delete(w.st.bookmarkEndPara, bmName)
	}
	w.scratch.Reset()
	w.scratch.WriteString(`<w:bookmarkEnd w:id="`)
	docxWriteInt(&w.scratch, int64(id))
	w.scratch.WriteString(`"/>`)
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return nil
}

// BeginComment 注册批注并开启跨段落批注范围，立即写出<w:commentRangeStart>并返回分配的批注ID
// 入参: comment 批注条目定义
// 返回: int 新分配的批注ID, error 关闭或写入错误
func (w *WordStreamWriter) BeginComment(comment WordComment) (int, error) {
	if err := w.checkWritable(); err != nil {
		return 0, err
	}
	if w.inStreamTable {
		return 0, w.failWrite(fmt.Errorf("%w: cannot start top-level comment inside open streaming table", ErrInvalidArgument))
	}
	if err := w.flushPendingPara(""); err != nil {
		return 0, err
	}
	cid := comment.ID
	if cid <= 0 {
		cid = w.tplMaxCommentID + 1
		for _, c := range w.comments {
			if c.ID >= cid {
				cid = c.ID + 1
			}
		}
	}
	cm := comment
	cm.ID = cid
	if cm.Initials == "" && cm.Author != "" {
		rs := []rune(cm.Author)
		cm.Initials = string(rs[0])
	}
	if cm.Date == "" {
		cm.Date = time.Now().UTC().Format(time.RFC3339)
	}
	if cm.ParaID == "" {
		cm.ParaID = w.allocUniqueCommentParaID()
	}
	cm.Blocks = docxCloneBlocks(comment.Blocks)
	if len(comment.Mentions) > 0 {
		cm.Mentions = append([]WordCommentMention(nil), comment.Mentions...)
	}
	if len(comment.Reactions) > 0 {
		cm.Reactions = make([]WordCommentReaction, len(comment.Reactions))
		for i, rx := range comment.Reactions {
			cm.Reactions[i] = WordCommentReaction{
				Type:  rx.Type,
				Users: append([]WordCommentReactionUser(nil), rx.Users...),
			}
		}
	}
	if comment.Task != nil {
		tk := *comment.Task
		if len(comment.Task.AssignedTo) > 0 {
			tk.AssignedTo = append([]WordCommentTaskUser(nil), comment.Task.AssignedTo...)
		}
		cm.Task = &tk
	}
	cm.RawExtXML = bytes.Clone(comment.RawExtXML)
	w.comments = append(w.comments, cm)
	if w.openComments == nil {
		w.openComments = make(map[int]bool)
	}
	w.openComments[cid] = true
	w.openCommentOrder = append(w.openCommentOrder, cid)
	if w.st != nil {
		if w.st.emittedComments == nil {
			w.st.emittedComments = make(map[int]bool)
		}
		w.st.emittedComments[cid] = true
		if w.st.activeComments == nil {
			w.st.activeComments = make(map[int]bool)
		}
		if w.st.commentEndPara == nil {
			w.st.commentEndPara = make(map[int]*WordParagraph)
		}
		w.st.activeComments[cid] = true
		w.st.commentEndPara[cid] = &docxStreamExternalCommentSentinel
	}
	w.scratch.Reset()
	w.scratch.WriteString(`<w:commentRangeStart w:id="`)
	docxWriteInt(&w.scratch, int64(cid))
	w.scratch.WriteString(`"/>`)
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return 0, w.failWrite(err)
	}
	w.scratch.Reset()
	return cid, nil
}

// EndComment 闭合指定跨段落批注范围，优先内联锚定至当前挂起段落末尾而不插入多余可见空段落
// 入参: id 已开启的批注ID
// 返回: error 关闭、未开启或写入错误
func (w *WordStreamWriter) EndComment(id int) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before EndComment", ErrInvalidArgument))
	}
	if !w.openComments[id] {
		return w.failWrite(fmt.Errorf("%w: comment %d not open", ErrNotFound, id))
	}
	delete(w.openComments, id)
	if w.pendingPara != nil {
		w.pendingParaEndComments = append(w.pendingParaEndComments, id)
		return nil
	}
	if w.st != nil {
		delete(w.st.activeComments, id)
		delete(w.st.commentEndPara, id)
	}
	w.scratch.Reset()
	w.scratch.WriteString(`<w:commentRangeEnd w:id="`)
	docxWriteInt(&w.scratch, int64(id))
	w.scratch.WriteString(`"/><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:vanish/><w:sz w:val="2"/></w:rPr></w:pPr><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="`)
	docxWriteInt(&w.scratch, int64(id))
	w.scratch.WriteString(`"/></w:r></w:p>`)
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return nil
}

// BeginTable 开启超大表格行级流式写出并延迟写出<w:tbl><w:tblPr>与<w:tblGrid>直至写入首行（随后逐行调用WriteTableRow并以EndTable结束）
// 入参: tbl 表格表头与列网格配置（若包含初始Rows亦将立即流式写出）
// 返回: error 关闭、重入或写入错误
func (w *WordStreamWriter) BeginTable(tbl WordTable) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: streaming table already open", ErrInvalidArgument))
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	w.st.activeAutoListKey = ""
	w.st.activeAutoListNumID = 0
	tblDef := tbl
	tblDef.Rows = nil
	w.streamTableDef = &tblDef
	w.scratch.Reset()
	if len(tbl.ColWidths) > 0 || len(tbl.Rows) > 0 {
		colWidths := docxStreamWriteTableHeader(w.st, &w.scratch, &tbl, w.secAvailWidth())
		w.streamTableHeader = bytes.Clone(w.scratch.Bytes())
		w.streamTableCols = colWidths
	} else {
		w.streamTableHeader = nil
		w.streamTableCols = nil
	}
	w.streamTableHeaderWritten = false
	w.scratch.Reset()
	w.inStreamTable = true
	w.streamTableOpenRowSDTs = nil
	w.streamTableRepMap = nil
	w.streamTableItemMap = nil
	w.streamTableRepLastItem = nil
	w.streamTableRepLastRep = nil
	w.streamTableRepLastIdx = nil
	for _, row := range tbl.Rows {
		if err := w.WriteTableRow(row); err != nil {
			return err
		}
	}
	return w.flushPendingParts()
}

// WriteTableRow 在已开启的流式表格中以常数内存写出单行<w:tr>并即时刷写单元格内媒体部件
// 入参: row 单行表格数据
// 返回: error 关闭、未开启流式表格或写入错误
func (w *WordStreamWriter) WriteTableRow(row WordTableRow) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if !w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: no open streaming table", ErrInvalidArgument))
	}
	if !w.streamTableHeaderWritten {
		if len(w.streamTableHeader) == 0 {
			var hdrTbl WordTable
			if w.streamTableDef != nil {
				hdrTbl = *w.streamTableDef
			}
			hdrTbl.ColWidths = docxStreamInferRowColWidths(row, w.secAvailWidth())
			w.scratch.Reset()
			w.streamTableCols = docxStreamWriteTableHeader(w.st, &w.scratch, &hdrTbl, w.secAvailWidth())
			w.streamTableHeader = bytes.Clone(w.scratch.Bytes())
			w.scratch.Reset()
		}
		if len(w.streamTableHeader) > 0 {
			if _, err := w.bodyBuf.Write(w.streamTableHeader); err != nil {
				return w.failWrite(err)
			}
		}
		w.streamTableHeader = nil
		w.streamTableDef = nil
		w.streamTableHeaderWritten = true
	}
	pageH := math.Max(144.0, docxFiniteOrZero(w.curSec.PageHeight-w.curSec.MarginTop-w.curSec.MarginBottom))
	rowH := math.Max(docxFiniteOrZero(row.Height), 22.0)
	for _, cell := range row.Cells {
		cH := float64(max(len(cell.Blocks), 1)) * 18.0
		if cH > rowH {
			rowH = cH
		}
		w.collectBlocksRunes(cell.Blocks)
	}
	w.collectStreamTableRowBoundSDTs(&row)
	w.advanceEstY(rowH, pageH)
	w.scratch.Reset()
	docxStreamWriteTableRow(w.st, &w.scratch, w.docPart(), row, w.streamTableCols, &w.streamTableOpenRowSDTs)
	if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
		return w.failWrite(err)
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// EndTable 结束当前行级流式表格写出并闭合未关闭的行级SDT与</w:tbl>标签（0行流式表自动跳过不写非法空表）
// 返回: error 关闭、未开启流式表格或写入错误
func (w *WordStreamWriter) EndTable() error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if !w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: no open streaming table", ErrInvalidArgument))
	}
	wroteHeader := w.streamTableHeaderWritten
	w.scratch.Reset()
	for i := len(w.streamTableOpenRowSDTs) - 1; i >= 0; i-- {
		w.scratch.WriteString(`</w:sdtContent></w:sdt>`)
	}
	w.streamTableOpenRowSDTs = nil
	w.streamTableRepMap = nil
	w.streamTableItemMap = nil
	w.streamTableRepLastItem = nil
	w.streamTableRepLastRep = nil
	w.streamTableRepLastIdx = nil
	w.streamTableDef = nil
	w.streamTableHeader = nil
	w.streamTableHeaderWritten = false
	w.inStreamTable = false
	w.streamTableCols = nil
	if wroteHeader {
		w.scratch.WriteString(`</w:tbl>`)
		if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
			return w.failWrite(err)
		}
	}
	w.scratch.Reset()
	return w.flushPendingParts()
}

// WriteShape 流式写出包含单个矢量形状或文本框的段落
// 入参: sh 形状定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteShape(sh WordShape) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	cp := docxCloneShape(&sh)
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{{Shape: cp}},
	})
}

// WriteMath 流式写出OMML行内公式或块级独立显示公式段落
// 入参: m 数学公式模型指针
// 返回: error 写入错误
func (w *WordStreamWriter) WriteMath(m *MathFormula) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if m == nil {
		return w.failWrite(ErrNilArgument)
	}
	cp := docxCloneMath(m)
	if cp.Display {
		return w.WriteParagraph(WordParagraph{MathPara: cp})
	}
	return w.WriteParagraph(WordParagraph{
		Runs: []WordRun{{Math: cp}},
	})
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
	if !docxStreamIsFinite(zonePt) || zonePt < 0 || limit < 0 {
		return w.failWrite(fmt.Errorf("%w: hyphenation zone and limit must be non-negative finite numbers", ErrInvalidArgument))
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
	if !docxStreamIsFinite(pt) || pt <= 0 {
		return w.failWrite(fmt.Errorf("%w: defaultTabStop must be positive finite number", ErrInvalidArgument))
	}
	w.tplSettingsDirty = true
	w.defaultTabStopSet = true
	w.defaultTabStop = pt
	return nil
}

// SetWatermark 为当前节及后续所有节页眉背景层设置文字（斜向或水平）或图片水印
// 入参: opts 水印配置项
// 返回: error 关闭、非法参数或粘性错误
func (w *WordStreamWriter) SetWatermark(opts WordWatermarkOptions) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if !docxStreamIsFinite(opts.FontSize) || !docxStreamIsFinite(opts.Scale) || !docxStreamIsFinite(opts.Opacity) || opts.FontSize < 0 || opts.Scale < 0 || opts.Opacity < 0 {
		return w.failWrite(fmt.Errorf("%w: invalid watermark fontSize, scale or opacity", ErrInvalidArgument))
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

// applyWatermarkToSection 将已配置的水印挂载到指定节的页眉背景层（幂等去重，不重复叠加，模板模式下保留原常规、首页与偶数页页眉内容）
// 入参: sec 目标节指针
func (w *WordStreamWriter) applyWatermarkToSection(sec *WordSection) {
	if w == nil || w.watermarkOpts == nil || sec == nil {
		return
	}
	if w.srcPkg != nil && len(w.tplTrailingSectPr) > 0 && (sec.Header == nil || sec.FirstHeader == nil || sec.EvenHeader == nil) {
		var hdrParser *docxParser
		ensureParser := func() *docxParser {
			if hdrParser != nil {
				return hdrParser
			}
			hdrParser = &docxParser{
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
			hdrParser.loadTheme()
			hdrParser.loadSettings()
			hdrParser.loadStyles()
			hdrParser.loadNumbering()
			return hdrParser
		}
		for _, ref := range docxStreamExtractSectHFRefs(w.tplTrailingSectPr) {
			if !ref.isHeader || ref.rid == "" {
				continue
			}
			var slot **WordHeaderFooter
			switch ref.kind {
			case "default":
				if sec.Header == nil {
					slot = &sec.Header
				}
			case "first":
				if sec.FirstHeader == nil {
					slot = &sec.FirstHeader
				}
			case "even":
				if sec.EvenHeader == nil {
					slot = &sec.EvenHeader
				}
			}
			if slot == nil {
				continue
			}
			if target, ok := w.srcPkg.resolveRel(w.docPart(), ref.rid); ok && target != "" {
				if hf := ensureParser().loadHeaderFooter(ref.rid); hf != nil && len(hf.Blocks) > 0 {
					*slot = hf
				}
			}
		}
	}
	tmpDoc := &WordDocument{Sections: []*WordSection{sec}}
	tmpDoc.SetWatermark(*w.watermarkOpts)
}

// allocUniqueCommentParaID 分配不与已注册批注及模板已有ID冲突的8位大写十六进制ParaID
// 返回: string 唯一ParaID字符串
func (w *WordStreamWriter) allocUniqueCommentParaID() string {
	used := make(map[string]bool, len(w.comments))
	if w.st != nil {
		for k := range w.st.usedCommentParaIDs {
			if valid, ok := docxIsValidHexParaID(k); ok {
				used[valid] = true
			}
		}
	}
	for _, c := range w.comments {
		if valid, ok := docxIsValidHexParaID(c.ParaID); ok {
			used[valid] = true
		}
	}
	for i := 0; i <= len(used)+4; i++ {
		cand := ""
		if w.st != nil {
			cand = strings.ToUpper(strings.TrimSpace(w.st.allocParaID()))
		} else {
			cand = docxAllocUniqueCommentParaID(w.comments)
		}
		if valid, ok := docxIsValidHexParaID(cand); ok && !used[valid] {
			return valid
		}
	}
	return docxAllocUniqueCommentParaID(w.comments)
}

// AddComment 注册一条流式批注并返回批注ID以供后续段落通过CommentIDs引用
// 入参: author 批注作者, text 批注正文文本
// 返回: int 新分配的批注ID
func (w *WordStreamWriter) AddComment(author, text string) int {
	if w.checkWritable() != nil {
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
		ParaID:   w.allocUniqueCommentParaID(),
		Blocks: []WordBlock{
			{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}},
			},
		},
	})
	return nextID
}

// ReplyComment 在指定父批注下追加一条Office 365现代线程回复批注并返回新批注ID
// 入参: parentID 父批注ID, author 回复作者, text 回复正文文本
// 返回: int 新分配的回复批注ID, error 参数为空或父批注不存在错误
func (w *WordStreamWriter) ReplyComment(parentID int, author, text string) (int, error) {
	if err := w.checkWritable(); err != nil {
		return 0, err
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
	if _, ok := docxIsValidHexParaID(w.comments[parentIdx].ParaID); !ok {
		w.comments[parentIdx].ParaID = w.allocUniqueCommentParaID()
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
		ParaID:       w.allocUniqueCommentParaID(),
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
	if err := w.checkWritable(); err != nil {
		return err
	}
	for i := range w.comments {
		if w.comments[i].ID == id {
			if _, ok := docxIsValidHexParaID(w.comments[i].ParaID); !ok {
				w.comments[i].ParaID = w.allocUniqueCommentParaID()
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
	if w.checkWritable() != nil {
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
	if w.checkWritable() != nil {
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

// flushPendingPara 将单段write-behind缓冲中的上一段落连同可选sectPr及内联闭合批注一起刷入bodyBuf并即时刷写挂起部件
// 入参: sectXML 可选内嵌至该段pPr的分节属性XML
// 返回: error 写入错误
func (w *WordStreamWriter) flushPendingPara(sectXML string) error {
	return w.flushPendingParaWithNext(sectXML, nil)
}

// flushPendingParaWithNext 结合下一段前瞻信息刷写挂起段落，确保跨段转发书签仅在首段开启、末段闭合而不重复开闭
// 入参: sectXML 可选内嵌至该段pPr的分节属性XML, nextPara 即将紧随其后的下一段指针（非段落或结束传nil）
// 返回: error 写入错误
func (w *WordStreamWriter) flushPendingParaWithNext(sectXML string, nextPara *WordParagraph) error {
	if w.pendingPara == nil {
		return nil
	}
	p := w.pendingPara
	w.pendingPara = nil
	endComments := w.pendingParaEndComments
	w.pendingParaEndComments = nil
	curBMs := docxStreamCollectParaBookmarks(p)
	nextBMs := docxStreamCollectParaBookmarks(nextPara)
	var closingAuto []string
	if w.st != nil {
		if w.st.bookmarkEndPara == nil && (len(curBMs) > 0 || len(w.autoBookmarks) > 0) {
			w.st.bookmarkEndPara = make(map[string]*WordParagraph)
		}
		if len(curBMs) > 0 {
			curBMKeys := make([]string, 0, len(curBMs))
			for bm := range curBMs {
				curBMKeys = append(curBMKeys, bm)
			}
			sort.Strings(curBMKeys)
			for _, bm := range curBMKeys {
				if _, ext := w.openBookmarks[bm]; ext {
					continue
				}
				if nextBMs[bm] {
					if w.autoBookmarks == nil {
						w.autoBookmarks = make(map[string]bool)
					}
					if !w.autoBookmarks[bm] {
						w.autoBookmarks[bm] = true
						w.autoBookmarkOrder = append(w.autoBookmarkOrder, bm)
					}
					w.st.bookmarkEndPara[bm] = &docxStreamExternalBookmarkSentinel
				} else if w.autoBookmarks[bm] {
					delete(w.autoBookmarks, bm)
					w.st.bookmarkEndPara[bm] = p
					closingAuto = append(closingAuto, bm)
				}
			}
		}
		for i := len(w.autoBookmarkOrder) - 1; i >= 0; i-- {
			bm := w.autoBookmarkOrder[i]
			if !w.autoBookmarks[bm] || curBMs[bm] {
				continue
			}
			if !nextBMs[bm] {
				delete(w.autoBookmarks, bm)
				closingAuto = append(closingAuto, bm)
			}
		}
		if len(w.autoBookmarkOrder) > len(w.autoBookmarks) {
			dst := w.autoBookmarkOrder[:0]
			for _, bm := range w.autoBookmarkOrder {
				if w.autoBookmarks[bm] {
					dst = append(dst, bm)
				}
			}
			w.autoBookmarkOrder = dst
		}
	}
	w.scratch.Reset()
	w.st.writeParagraph(&w.scratch, w.docPart(), p, sectXML, w.secAvailWidth())
	if w.st != nil && len(closingAuto) > 0 {
		for _, bm := range closingAuto {
			if w.st.bookmarkEndPara != nil && w.st.bookmarkEndPara[bm] == p {
				delete(w.st.bookmarkEndPara, bm)
			}
			if bid, stillOpen := w.st.activeBookmarks[bm]; stillOpen {
				delete(w.st.activeBookmarks, bm)
				if w.st.bookmarkEndPara != nil {
					delete(w.st.bookmarkEndPara, bm)
				}
				w.scratch.WriteString(`<w:bookmarkEnd w:id="`)
				docxWriteInt(&w.scratch, int64(bid))
				w.scratch.WriteString(`"/>`)
			}
		}
	}
	if len(endComments) > 0 {
		for _, cid := range endComments {
			if w.st != nil {
				delete(w.st.activeComments, cid)
				delete(w.st.commentEndPara, cid)
			}
		}
		raw := w.scratch.Bytes()
		if closeIdx := bytes.LastIndex(raw, []byte("</w:p>")); closeIdx >= 0 {
			var merged bytes.Buffer
			merged.Grow(len(raw) + len(endComments)*128)
			merged.Write(raw[:closeIdx])
			for _, cid := range endComments {
				merged.WriteString(`<w:commentRangeEnd w:id="`)
				docxWriteInt(&merged, int64(cid))
				merged.WriteString(`"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="`)
				docxWriteInt(&merged, int64(cid))
				merged.WriteString(`"/></w:r>`)
			}
			merged.Write(raw[closeIdx:])
			if _, err := w.bodyBuf.Write(merged.Bytes()); err != nil {
				return w.failWrite(err)
			}
			w.scratch.Reset()
			return w.flushPendingParts()
		}
	}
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
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before WriteBlock", ErrInvalidArgument))
	}
	switch docxNormalizeBlockKind(blk) {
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

// WriteSDT 流式序列化并写出单个块级<w:sdt>内容控件，内部媒体即时刷入ZIP流并采集绑定SDT
// 入参: sdt 内容控件定义
// 返回: error 写入错误
func (w *WordStreamWriter) WriteSDT(sdt WordSDT) error {
	if err := w.checkWritable(); err != nil {
		return err
	}
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before WriteSDT", ErrInvalidArgument))
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	w.collectBlocksRunes(sdt.Blocks)
	w.collectRunsRunes(sdt.Runs)
	cpSDT := docxCloneSDT(&sdt)
	if w.boundTableRepItems == nil {
		w.boundTableRepItems = make(map[*WordSDT][][]*WordSDT)
	}
	docxCollectTableRepeatingSectionItems([]WordBlock{{Kind: "sdt", SDT: cpSDT}}, w.boundTableRepItems)
	docxStreamCollectBoundSDTsInBlocks([]WordBlock{{Kind: "sdt", SDT: cpSDT}}, &w.boundSDTs)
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
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before WriteTOC", ErrInvalidArgument))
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
	avail := w.curSec.PageWidth - w.curSec.MarginLeft - w.curSec.MarginRight - w.curSec.Gutter
	if !docxStreamIsFinite(avail) || avail < 72.0 {
		return 72.0
	}
	return avail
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

// flushPendingParts 将最近序列化产生的媒体、图表或页眉页脚部件立即刷入底层OPC流并释放载荷引用（保留partIndex避免重名冲突与关系丢失）
// 返回: error 刷写部件错误
func (w *WordStreamWriter) flushPendingParts() error {
	for ext, ct := range w.st.ow.defaults {
		if !w.flushedDefExt[ext] {
			w.osw.SetDefaultContentType(ext, ct)
			w.flushedDefExt[ext] = true
		}
	}
	for i := w.flushedPartCount; i < len(w.st.ow.parts); i++ {
		pt := &w.st.ow.parts[i]
		norm := normalizeOPCPartName(pt.name)
		if w.writtenParts == nil || !w.writtenParts[norm] {
			if err := w.osw.AddPart(pt.name, pt.contentType, pt.data); err != nil {
				return w.failWrite(err)
			}
			if w.writtenParts != nil {
				w.writtenParts[norm] = true
			}
		}
		pt.data = nil
		pt.rawFile = nil
		pt.rawZip = nil
		pt.rawIdx = -1
	}
	w.flushedPartCount = len(w.st.ow.parts)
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
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before WriteParagraph", ErrInvalidArgument))
	}
	cp := docxCloneParagraph(&p)
	if err := w.flushPendingParaWithNext("", cp); err != nil {
		return err
	}
	if cp.ListID <= 0 && cp.ListLabel == "" {
		w.st.activeAutoListKey = ""
		w.st.activeAutoListNumID = 0
	}
	pageH := math.Max(144.0, docxFiniteOrZero(w.curSec.PageHeight-w.curSec.MarginTop-w.curSec.MarginBottom))
	if cp.PageBreakBefore && w.estY > 0 {
		w.estPage++
		w.estY = 0
	}
	for _, bm := range cp.Bookmarks {
		if bm != "" {
			w.usedBookmarks[bm] = true
		}
	}
	if lvl := docxParagraphHeadingLevel(cp); lvl >= 1 && lvl <= 9 {
		txt := strings.TrimSpace(docxParagraphPlainText(cp))
		if txt != "" {
			bmName := ""
			for _, ex := range cp.Bookmarks {
				if strings.HasPrefix(ex, "_Toc") {
					bmName = ex
					break
				}
			}
			if bmName == "" && len(cp.Bookmarks) > 0 {
				bmName = cp.Bookmarks[0]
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
				cp.Bookmarks = append(cp.Bookmarks, bmName)
			}
			w.tocHeadings = append(w.tocHeadings, docxTOCHeadingEntry{
				title:    txt,
				level:    lvl,
				bookmark: bmName,
				page:     max(w.estPage, 1),
			})
		}
	}
	estH := math.Max(16.0, docxFiniteOrZero(cp.SpaceBefore)+docxFiniteOrZero(cp.SpaceAfter)+15.0)
	w.advanceEstY(estH, pageH)
	for _, r := range cp.Runs {
		if r.PageBreak {
			w.estPage++
			w.estY = 0
		}
	}
	w.collectBlocksRunes([]WordBlock{{Kind: "paragraph", Paragraph: cp}})
	if w.boundTableRepItems == nil {
		w.boundTableRepItems = make(map[*WordSDT][][]*WordSDT)
	}
	docxCollectTableRepeatingSectionItems([]WordBlock{{Kind: "paragraph", Paragraph: cp}}, w.boundTableRepItems)
	docxStreamCollectBoundSDTsInBlocks([]WordBlock{{Kind: "paragraph", Paragraph: cp}}, &w.boundSDTs)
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
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before WriteTable", ErrInvalidArgument))
	}
	if err := w.flushPendingPara(""); err != nil {
		return err
	}
	if len(tbl.Rows) == 0 {
		return nil
	}
	pageH := math.Max(144.0, docxFiniteOrZero(w.curSec.PageHeight-w.curSec.MarginTop-w.curSec.MarginBottom))
	for _, row := range tbl.Rows {
		rowH := math.Max(docxFiniteOrZero(row.Height), 22.0)
		for _, cell := range row.Cells {
			cH := float64(max(len(cell.Blocks), 1)) * 18.0
			if cH > rowH {
				rowH = cH
			}
		}
		w.advanceEstY(rowH, pageH)
	}
	cpTbl := docxCloneTable(&tbl)
	w.collectBlocksRunes([]WordBlock{{Kind: "table", Table: cpTbl}})
	if w.boundTableRepItems == nil {
		w.boundTableRepItems = make(map[*WordSDT][][]*WordSDT)
	}
	docxCollectTableRepeatingSectionItems([]WordBlock{{Kind: "table", Table: cpTbl}}, w.boundTableRepItems)
	docxStreamCollectBoundSDTsInBlocks([]WordBlock{{Kind: "table", Table: cpTbl}}, &w.boundSDTs)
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
	if err := w.checkWritable(); err != nil {
		return err
	}
	if !docxStreamIsFinite(img.Width) || !docxStreamIsFinite(img.Height) || img.Width < 0 || img.Height < 0 {
		return w.failWrite(fmt.Errorf("%w: invalid image dimension", ErrInvalidArgument))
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
	if err := w.checkWritable(); err != nil {
		return err
	}
	if chart == nil {
		return w.failWrite(ErrNilArgument)
	}
	if !docxStreamIsFinite(widthPt) || !docxStreamIsFinite(heightPt) {
		return w.failWrite(fmt.Errorf("%w: invalid chart dimension", ErrInvalidArgument))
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
	if w.inStreamTable {
		return w.failWrite(fmt.Errorf("%w: close streaming table before WriteSectionBreak", ErrInvalidArgument))
	}
	if !docxStreamIsFinite(next.PageWidth) || !docxStreamIsFinite(next.PageHeight) || !docxStreamIsFinite(next.MarginTop) || !docxStreamIsFinite(next.MarginBottom) || !docxStreamIsFinite(next.MarginLeft) || !docxStreamIsFinite(next.MarginRight) || !docxStreamIsFinite(next.Gutter) || !docxStreamIsFinite(next.HeaderDist) || !docxStreamIsFinite(next.FooterDist) || next.PageWidth < 0 || next.PageHeight < 0 || next.MarginTop < 0 || next.MarginBottom < 0 || next.MarginLeft < 0 || next.MarginRight < 0 || next.Gutter < 0 || next.HeaderDist < 0 || next.FooterDist < 0 {
		return w.failWrite(fmt.Errorf("%w: invalid section dimension or margin", ErrInvalidArgument))
	}
	if !w.evenOddSet && docxSectionEvenOdd(w.curSec) {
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
	if !w.evenOddSet && docxSectionEvenOdd(norm) {
		w.evenOdd = true
	}
	if norm.GutterTop {
		w.gutterTop = true
	}
	if !strings.EqualFold(norm.SectionType, "continuous") && !strings.EqualFold(norm.SectionType, "nextColumn") {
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
	clear(w.cfg.encryption.Password)
	w.releaseSrcReader()
}

// copyTemplateBodyDependencies 在禁用全包原样保留时沿模板正文与已合并辅助部件的关系图BFS拷贝所需内部依赖部件及其子关系，杜绝悬空引用
// 入参: docPart 主文档部件路径, mergedRelParts 已合并原关系的辅助部件路径列表, managedParts 已受管部件路径集合
// 返回: error 读取或拷贝依赖部件错误
func (w *WordStreamWriter) copyTemplateBodyDependencies(docPart string, mergedRelParts []string, managedParts map[string]bool) error {
	if w == nil || w.srcPkg == nil || w.osw == nil {
		return nil
	}
	managedNorm := make(map[string]bool, len(managedParts))
	for k, v := range managedParts {
		if v {
			if norm := normalizeOPCPartName(k); norm != "" {
				managedNorm[norm] = true
			}
		}
	}
	srcDefaults := w.srcPkg.defaultContentTypes()
	visited := make(map[string]bool)
	var queue []string
	enqueueFromRels := func(srcPart string) {
		key := w.osw.resolveRelSourceKey(srcPart)
		for _, rel := range w.osw.partRels[key] {
			if strings.EqualFold(rel.TargetMode, "External") {
				continue
			}
			target := cleanOPCPartPath(w.srcPkg.resolveTarget(srcPart, rel.Target))
			norm := normalizeOPCPartName(target)
			if norm == "" || visited[norm] {
				continue
			}
			queue = append(queue, target)
		}
	}
	enqueueFromRels(docPart)
	for _, mp := range mergedRelParts {
		enqueueFromRels(mp)
	}
	for len(queue) > 0 {
		part := queue[0]
		queue = queue[1:]
		norm := normalizeOPCPartName(part)
		if norm == "" || visited[norm] {
			continue
		}
		visited[norm] = true
		if norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) {
			continue
		}
		overrideCT := w.srcPkg.partOverrideContentType(part)
		if w.osw.stripMacros && (isOPCMacroPart(norm) || (overrideCT != "" && isOPCMacroContentType(overrideCT))) {
			continue
		}
		if w.osw.stripPrinterSettings && (isOPCPrinterSettingsPart(norm) || (overrideCT != "" && isOPCPrinterSettingsContentType(overrideCT))) {
			continue
		}
		if managedNorm[norm] || w.osw.written[norm] || !w.srcPkg.hasPart(part) {
			continue
		}
		ext := ""
		if dot := strings.LastIndexByte(norm, '.'); dot >= 0 && dot > strings.LastIndexByte(norm, '/') {
			ext = norm[dot+1:]
		}
		if ext != "" {
			if _, exists := w.osw.defaults[ext]; !exists {
				if defCT := srcDefaults[ext]; defCT != "" && !isOPCSignatureContentType(defCT) && !(w.osw.stripMacros && isOPCMacroContentType(defCT)) && !(w.osw.stripPrinterSettings && isOPCPrinterSettingsContentType(defCT)) {
					w.osw.defaults[ext] = defCT
				}
			}
		}
		ct := overrideCT
		if ct == "" {
			if _, ok := w.osw.defaults[ext]; !ok {
				ct = w.srcPkg.contentType(part)
			}
		}
		if (w.osw.stripMacros && isOPCMacroContentType(ct)) || (w.osw.stripPrinterSettings && isOPCPrinterSettingsContentType(ct)) {
			ct = "application/octet-stream"
		}
		if w.srcPkg.fastZip != nil {
			if fidx, fok := w.srcPkg.fastZip.lookup(norm); fok {
				if err := w.osw.copyFastEntryBounded(w.srcPkg.fastZip, fidx, part, ct, w.srcPkg); err != nil {
					return err
				}
			} else {
				data, err := w.srcPkg.readPart(part)
				if err != nil {
					return err
				}
				if err := w.osw.AddPart(part, ct, data); err != nil {
					return err
				}
			}
		} else if zf, ok := w.srcPkg.files[norm]; ok && zf != nil {
			if err := w.osw.copyZipFileBounded(zf, part, ct, w.srcPkg); err != nil {
				return err
			}
		} else {
			data, err := w.srcPkg.readPart(part)
			if err != nil {
				return err
			}
			if err := w.osw.AddPart(part, ct, data); err != nil {
				return err
			}
		}
		if err := w.osw.mergePreservedPartRels(w.srcPkg, part, nil); err != nil {
			return err
		}
		enqueueFromRels(part)
	}
	return nil
}

// Close 结束正文流、写出样式/设置/编号部件、流式拷贝document.xml并封闭OPC与加密流
// 返回: error 封包或关闭错误
func (w *WordStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带上下文结束正文流、写出部件、流式拷贝document.xml并封闭OPC与加密流（取消时中止并零残留清理）
// 入参: ctx 取消上下文，nil采用Background
// 返回: error 封包、关闭或取消错误
func (w *WordStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil {
		return nil
	}
	if w.closed {
		return w.stickyErr
	}
	if w.osw == nil || w.bodyBuf == nil || w.st == nil {
		w.closed = true
		w.stickyErr = os.ErrClosed
		return os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	w.closed = true
	cleanup := func() {
		if w.bodyFile != nil {
			tmpName := w.bodyFile.Name()
			_ = w.bodyFile.Close()
			w.bodyFile = nil
			if tmpName != "" {
				_ = os.Remove(tmpName)
			}
		}
		w.bodyMem = nil
		clear(w.cfg.encryption.Password)
		w.releaseSrcReader()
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
	if w.inStreamTable {
		wroteHeader := w.streamTableHeaderWritten
		w.scratch.Reset()
		for i := len(w.streamTableOpenRowSDTs) - 1; i >= 0; i-- {
			w.scratch.WriteString(`</w:sdtContent></w:sdt>`)
		}
		w.streamTableOpenRowSDTs = nil
		w.streamTableDef = nil
		w.streamTableHeader = nil
		w.streamTableHeaderWritten = false
		w.inStreamTable = false
		w.streamTableCols = nil
		if wroteHeader {
			w.scratch.WriteString(`</w:tbl>`)
			if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
				return abortClose(err)
			}
		}
		w.scratch.Reset()
	}
	if w.pendingPara != nil {
		for i := len(w.openCommentOrder) - 1; i >= 0; i-- {
			cid := w.openCommentOrder[i]
			if w.openComments[cid] {
				delete(w.openComments, cid)
				w.pendingParaEndComments = append(w.pendingParaEndComments, cid)
			}
		}
	}
	if err := w.flushPendingPara(""); err != nil {
		return abortClose(err)
	}
	for i := len(w.autoBookmarkOrder) - 1; i >= 0; i-- {
		nm := w.autoBookmarkOrder[i]
		if !w.autoBookmarks[nm] {
			continue
		}
		delete(w.autoBookmarks, nm)
		if w.st != nil {
			if id, ok := w.st.activeBookmarks[nm]; ok {
				delete(w.st.activeBookmarks, nm)
				if w.st.bookmarkEndPara != nil {
					delete(w.st.bookmarkEndPara, nm)
				}
				w.scratch.Reset()
				w.scratch.WriteString(`<w:bookmarkEnd w:id="`)
				docxWriteInt(&w.scratch, int64(id))
				w.scratch.WriteString(`"/>`)
				if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
					return abortClose(err)
				}
			}
		}
	}
	for i := len(w.openBookmarkOrder) - 1; i >= 0; i-- {
		nm := w.openBookmarkOrder[i]
		if id, ok := w.openBookmarks[nm]; ok {
			delete(w.openBookmarks, nm)
			if w.st != nil {
				delete(w.st.activeBookmarks, nm)
				delete(w.st.bookmarkEndPara, nm)
			}
			w.scratch.Reset()
			w.scratch.WriteString(`<w:bookmarkEnd w:id="`)
			docxWriteInt(&w.scratch, int64(id))
			w.scratch.WriteString(`"/>`)
			if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
				return abortClose(err)
			}
		}
	}
	for i := len(w.openCommentOrder) - 1; i >= 0; i-- {
		cid := w.openCommentOrder[i]
		if w.openComments[cid] {
			delete(w.openComments, cid)
			if w.st != nil {
				delete(w.st.activeComments, cid)
				delete(w.st.commentEndPara, cid)
			}
			w.scratch.Reset()
			w.scratch.WriteString(`<w:commentRangeEnd w:id="`)
			docxWriteInt(&w.scratch, int64(cid))
			w.scratch.WriteString(`"/><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:vanish/><w:sz w:val="2"/></w:rPr></w:pPr><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="`)
			docxWriteInt(&w.scratch, int64(cid))
			w.scratch.WriteString(`"/></w:r></w:p>`)
			if _, err := w.bodyBuf.Write(w.scratch.Bytes()); err != nil {
				return abortClose(err)
			}
		}
	}
	w.scratch.Reset()
	if !w.evenOddSet && docxSectionEvenOdd(w.curSec) {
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
	bodyCloseTag := w.tplBodyTagName
	if bodyCloseTag == "" {
		bodyCloseTag = "w:body"
	}
	docCloseTag := w.tplDocTagName
	if docCloseTag == "" {
		docCloseTag = "w:document"
	}
	if _, err := w.bodyBuf.WriteString("</" + bodyCloseTag + "></" + docCloseTag + ">"); err != nil {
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
	if len(w.tplReplacements) > 0 && len(w.tocHeadings) > 0 {
		for i := range w.tocHeadings {
			w.tocHeadings[i].title = docxStreamReplaceStringByMap(w.tocHeadings[i].title, w.tplReplacements)
		}
	}
	bodyPatchMap := make(map[string][]byte, len(w.tocPlaceholders))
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
			Tag:              "TOC",
			Alias:            "Table of Contents",
			Type:             "docPartObj",
			Blocks:           tocBlocks,
			TOCInstr:         instr,
			isTOC:            true,
			tocAutoGenerated: true,
			tocTitle:         ph.title,
			tocMaxLvl:        ph.maxLevel,
		}
		var sb bytes.Buffer
		w.st.writeBlockSDT(&sb, docPart, &sdt, "", ph.availW)
		bodyPatchMap[ph.marker] = sb.Bytes()
	}
	mergedRelParts := make([]string, 0, 6)
	preserveOrig := w.srcPkg != nil && w.cfg.shouldPreserveOriginal()
	if w.theme != nil {
		w.st.writeThemePart(docPart, w.theme)
		replacedDocRelTypes[relTypeTheme] = true
	}
	hasTplTransform := len(w.tplReplacements) > 0 || len(w.tplSDTValues) > 0 || len(w.tplMailMerge) > 0
	var transformedBodyBytes []byte
	transformedHFMap := make(map[string][]byte)
	if hasTplTransform {
		maxRead := int64(0)
		if w.cfg.maxMemoryBytes > 0 {
			maxRead = w.cfg.maxMemoryBytes
		}
		var rawBody []byte
		if w.bodyFile != nil {
			if _, err := w.bodyFile.Seek(0, io.SeekStart); err != nil {
				return abortClose(err)
			}
			var rerr error
			if maxRead > 0 {
				rawBody, rerr = io.ReadAll(io.LimitReader(w.bodyFile, maxRead+1))
				if rerr == nil && int64(len(rawBody)) > maxRead {
					return abortClose(fmt.Errorf("%w: template transform body exceeds memory limit %d", ErrLimitExceeded, maxRead))
				}
			} else {
				rawBody, rerr = io.ReadAll(w.bodyFile)
			}
			if rerr != nil {
				return abortClose(rerr)
			}
		} else if w.bodyMem != nil {
			if maxRead > 0 && int64(w.bodyMem.buf.Len()) > maxRead {
				return abortClose(fmt.Errorf("%w: template transform body exceeds memory limit %d", ErrLimitExceeded, maxRead))
			}
			rawBody = bytes.Clone(w.bodyMem.buf.Bytes())
		}
		transformedBodyBytes = docxStreamTransformXML(rawBody, w.tplReplacements, w.tplSDTValues, w.tplMailMerge, &w.boundSDTs)
		if w.srcPkg != nil {
			for _, rel := range w.tplDocRels {
				if !matchRelType(rel.Type, docxRelTypeHeader) && !matchRelType(rel.Type, docxRelTypeFooter) {
					continue
				}
				target := cleanOPCPartPath(w.srcPkg.resolveTarget(docPart, rel.Target))
				normTarget := normalizeOPCPartName(target)
				if target == "" || w.writtenParts[normTarget] || transformedHFMap[normTarget] != nil {
					continue
				}
				if origHF, rerr := w.srcPkg.readPart(target); rerr != nil {
					if !errors.Is(rerr, ErrPartNotFound) {
						return abortClose(rerr)
					}
				} else if len(origHF) > 0 {
					nextHF := docxStreamTransformXML(origHF, w.tplReplacements, w.tplSDTValues, w.tplMailMerge, &w.boundSDTs)
					if !bytes.Equal(origHF, nextHF) {
						ct := w.srcPkg.contentType(target)
						if ct == "" {
							if matchRelType(rel.Type, docxRelTypeHeader) {
								ct = docxCTHeader
							} else {
								ct = docxCTFooter
							}
						}
						w.st.ow.addPart(target, ct, nextHF)
						transformedHFMap[normTarget] = nextHF
						mergedRelParts = append(mergedRelParts, target)
					}
				}
			}
		}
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
			for _, blks := range [][]WordBlock{w.footnoteSep, w.footnoteContSep, w.footnoteContNotice, w.endnoteSep, w.endnoteContSep, w.endnoteContNotice} {
				w.collectBlocksRunes(blks)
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
			for _, v := range w.tplReplacements {
				w.collectStringRunes(v)
			}
			for _, v := range w.tplSDTValues {
				w.collectStringRunes(v)
			}
			for _, v := range w.tplMailMerge {
				w.collectStringRunes(v)
			}
			for _, bsdt := range w.boundSDTs {
				if bsdt != nil {
					w.collectRunsRunes(bsdt.Runs)
					w.collectBlocksRunes(bsdt.Blocks)
				}
			}
			if len(transformedBodyBytes) > 0 {
				docxStreamCollectXMLRunes(&w.usedRunes, transformedBodyBytes)
			} else if w.srcPkg != nil {
				if w.bodyFile != nil {
					if _, err := w.bodyFile.Seek(0, io.SeekStart); err != nil {
						return abortClose(err)
					}
					if err := docxStreamCollectXMLRunesReaderWithPkg(&w.usedRunes, w.bodyFile, w.srcPkg); err != nil {
						return abortClose(err)
					}
					if _, err := w.bodyFile.Seek(0, io.SeekStart); err != nil {
						return abortClose(err)
					}
				} else if w.bodyMem != nil {
					docxStreamCollectXMLRunes(&w.usedRunes, w.bodyMem.buf.Bytes())
				}
			}
			for _, hfXML := range transformedHFMap {
				docxStreamCollectXMLRunes(&w.usedRunes, hfXML)
			}
			if w.srcPkg != nil {
				for _, rel := range w.tplDocRels {
					if !matchRelType(rel.Type, docxRelTypeHeader) && !matchRelType(rel.Type, docxRelTypeFooter) {
						continue
					}
					target := cleanOPCPartPath(w.srcPkg.resolveTarget(docPart, rel.Target))
					normTarget := normalizeOPCPartName(target)
					if target == "" || transformedHFMap[normTarget] != nil || w.writtenParts[normTarget] {
						continue
					}
					if origHF, rerr := w.srcPkg.readPart(target); rerr != nil {
						if !errors.Is(rerr, ErrPartNotFound) {
							return abortClose(rerr)
						}
					} else if len(origHF) > 0 {
						docxStreamCollectXMLRunes(&w.usedRunes, origHF)
					}
				}
				for _, auxSpec := range [][2]string{
					{relTypeFootnotes, "word/footnotes.xml"},
					{relTypeEndnotes, "word/endnotes.xml"},
					{relTypeComments, "word/comments.xml"},
				} {
					auxPart := w.st.resolveAuxPartPath(docPart, auxSpec[0], auxSpec[1])
					if rawAux, rerr := w.srcPkg.readPart(auxPart); rerr != nil {
						if !errors.Is(rerr, ErrPartNotFound) {
							return abortClose(rerr)
						}
					} else if len(rawAux) > 0 {
						docxStreamCollectXMLRunes(&w.usedRunes, rawAux)
					}
				}
			}
			usedRunes = w.usedRunes
		}
		w.st.writeFontTablePart(docPart, w.embeddedFonts, usedRunes)
		srcFTPart := w.st.resolveAuxPartPath(docPart, docxRelTypeFontTable, "word/fontTable.xml")
		if w.srcPkg != nil && w.srcPkg.hasPart(srcFTPart) {
			if origFT, rerr := w.srcPkg.readPart(srcFTPart); rerr != nil {
				if !errors.Is(rerr, ErrPartNotFound) {
					return abortClose(rerr)
				}
			} else if len(origFT) > 0 {
				if idx, ok := w.st.ow.partIndex[normalizeOPCPartName(srcFTPart)]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
					w.st.ow.parts[idx].data = docxStreamMergeFontTableXML(origFT, w.st.ow.parts[idx].data)
				}
			}
			mergedRelParts = append(mergedRelParts, srcFTPart)
		}
		replacedDocRelTypes[docxRelTypeFontTable] = true
	}
	if w.srcPkg == nil {
		if len(w.customXML) > 0 {
			if len(w.boundSDTs) > 0 {
				docxSyncCustomXMLFromSDTsWithTable(w.boundSDTs, w.customXML, w.boundTableRepItems)
			}
			w.st.writeCustomXMLParts(docPart, w.customXML)
		}
	} else if len(w.customXML) > 0 || len(w.boundSDTs) > 0 {
		var tplCXML []CustomXMLPart
		if len(w.boundSDTs) > 0 {
			if loaded, cerr := w.srcPkg.customXMLParts(); cerr == nil && len(loaded) > 0 {
				tplCXML = loaded
			}
		}
		userPaths := make(map[string]bool, len(w.customXML))
		for _, up := range w.customXML {
			if up.Path != "" {
				userPaths[normalizeOPCPartName(up.Path)] = true
			}
		}
		var syncParts []CustomXMLPart
		var tplSyncIdx []int
		var origTplData [][]byte
		for i := range tplCXML {
			if tplCXML[i].Path != "" && userPaths[normalizeOPCPartName(tplCXML[i].Path)] {
				continue
			}
			tplSyncIdx = append(tplSyncIdx, len(syncParts))
			origTplData = append(origTplData, bytes.Clone(tplCXML[i].Data))
			syncParts = append(syncParts, tplCXML[i])
		}
		userStart := len(syncParts)
		syncParts = append(syncParts, w.customXML...)
		if len(w.boundSDTs) > 0 && len(syncParts) > 0 {
			docxSyncCustomXMLFromSDTsWithTable(w.boundSDTs, syncParts, w.boundTableRepItems)
		}
		var emitParts []CustomXMLPart
		for i, sidx := range tplSyncIdx {
			if !bytes.Equal(origTplData[i], syncParts[sidx].Data) {
				emitParts = append(emitParts, syncParts[sidx])
			}
		}
		for i := userStart; i < len(syncParts); i++ {
			emitParts = append(emitParts, syncParts[i])
		}
		if len(emitParts) > 0 {
			docxStreamWriteCustomXMLParts(w.st, docPart, emitParts, w.srcPkg, w.tplDocRels, w.writtenParts, &mergedRelParts)
		}
	}
	srcStylesPart := w.st.resolveAuxPartPath(docPart, docxRelTypeStyles, "word/styles.xml")
	srcSettingsPart := w.st.resolveAuxPartPath(docPart, docxRelTypeSettings, "word/settings.xml")
	if w.srcPkg != nil {
		for _, p := range []string{
			docPart,
			srcStylesPart,
			srcSettingsPart,
			w.st.resolveAuxPartPath(docPart, relTypeFootnotes, "word/footnotes.xml"),
			w.st.resolveAuxPartPath(docPart, relTypeEndnotes, "word/endnotes.xml"),
			w.st.resolveAuxPartPath(docPart, relTypeComments, "word/comments.xml"),
			w.st.resolveAuxPartPath(docPart, docxRelTypeFontTable, "word/fontTable.xml"),
			w.st.resolveAuxPartPath(docPart, docxRelTypeNumbering, "word/numbering.xml"),
		} {
			w.st.reserveSrcPartRelIDs(p, nil)
		}
	}
	if w.srcPkg == nil {
		w.st.ow.addPart(srcStylesPart, docxCTStyles, docxBuildStylesXMLWithCustom(w.styles, w.docDefaults, w.latentStyles))
		w.st.addInternalRel(docPart, docxRelTypeStyles, docxRelTargetPath(docPart, srcStylesPart))
	} else if !preserveOrig || len(w.styles) > 0 || w.docDefaults != nil || w.latentStyles != nil || !w.srcPkg.hasPart(srcStylesPart) {
		var stylesBytes []byte
		origStyles, rerr := w.srcPkg.readPart(srcStylesPart)
		if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
			return abortClose(rerr)
		}
		if rerr == nil && len(origStyles) > 0 {
			mergeIDs := make(map[string]bool, len(w.styles))
			for _, st := range w.styles {
				if st.ID != "" {
					mergeIDs[st.ID] = true
				}
			}
			stylesBytes = docxMergeStylesXML(origStyles, w.styles, mergeIDs, nil, w.docDefaults, w.docDefaults != nil, w.latentStyles, w.latentStyles != nil)
		} else {
			stylesBytes = docxBuildStylesXMLWithCustom(w.styles, w.docDefaults, w.latentStyles)
		}
		w.st.ow.addPart(srcStylesPart, docxCTStyles, stylesBytes)
		w.st.addInternalRel(docPart, docxRelTypeStyles, docxRelTargetPath(docPart, srcStylesPart))
		replacedDocRelTypes[docxRelTypeStyles] = true
		if w.srcPkg.hasPart(srcStylesPart) {
			mergedRelParts = append(mergedRelParts, srcStylesPart)
		}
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
		MathProperties:          w.mathProps,
		NoLineBreaksBefore:      w.noLineBreaksBefore,
		NoLineBreaksAfter:       w.noLineBreaksAfter,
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
	settingsAddExtRel := func(relType, target string) string {
		return w.st.addExternalRel(srcSettingsPart, relType, target)
	}
	if w.srcPkg == nil {
		w.st.ow.addPart(srcSettingsPart, docxCTSettings, docxBuildSettingsXMLDocWithRel(settingsDoc, w.evenOdd, w.gutterTop, settingsAddExtRel))
		w.st.addInternalRel(docPart, docxRelTypeSettings, docxRelTargetPath(docPart, srcSettingsPart))
	} else if !preserveOrig || w.tplSettingsDirty || w.evenOdd || w.gutterTop || len(w.embeddedFonts) > 0 || !w.srcPkg.hasPart(srcSettingsPart) {
		var settingsBytes []byte
		origSettings, rerr := w.srcPkg.readPart(srcSettingsPart)
		if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
			return abortClose(rerr)
		}
		if rerr == nil && len(origSettings) > 0 {
			tplP := &docxParser{
				pkg:            w.srcPkg,
				mainPart:       docPart,
				docVars:        make(map[string]string),
				defaultTabStop: docxDefaultTabStop,
			}
			tplP.loadSettings()
			mergedDoc := &WordDocument{
				Protection:                       tplP.protection,
				DefaultTabStop:                   tplP.defaultTabStop,
				MirrorMargins:                    tplP.mirrorMargins,
				compatBordersDoNotSurroundHeader: tplP.compatBordersDoNotSurroundHeader,
				compatBordersDoNotSurroundFooter: tplP.compatBordersDoNotSurroundFooter,
				DisplayBackgroundShape:           docxCloneBoolPtr(tplP.displayBgShape),
				FootnoteProperties:               tplP.footnoteProps,
				EndnoteProperties:                tplP.endnoteProps,
				AutoHyphenation:                  tplP.autoHyphenation,
				HyphenationZone:                  tplP.hyphenationZone,
				ConsecutiveHyphenLimit:           tplP.consecutiveHyphenLimit,
				DoNotHyphenateCaps:               tplP.doNotHyphenateCaps,
				CharacterSpacingControl:          tplP.characterSpacingControl,
				NoLineBreaksBefore:               tplP.noLineBreaksBefore,
				NoLineBreaksAfter:                tplP.noLineBreaksAfter,
				ThemeFontLang:                    tplP.themeFontLangVal,
				ThemeFontLangEastAsia:            tplP.themeFontLangEA,
				ThemeFontLangBIDI:                tplP.themeFontLangBIDI,
				DocVars:                          tplP.docVars,
				MailMerge:                        tplP.mailMerge,
				MathProperties:                   tplP.mathProps,
				TrackRevisions:                   tplP.trackRevisions,
				UpdateFieldsOnOpen:               tplP.updateFields,
				EmbeddedFonts:                    w.embeddedFonts,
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
			if w.mathPropsSet {
				mergedDoc.MathProperties = w.mathProps
			}
			if w.lineBreakRulesSet {
				mergedDoc.NoLineBreaksBefore = w.noLineBreaksBefore
				mergedDoc.NoLineBreaksAfter = w.noLineBreaksAfter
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
			settingsBytes = docxMergeSettingsXMLWithRel(origSettings, mergedDoc, effEvenOdd, effGutterTop, settingsAddExtRel)
		} else {
			settingsBytes = docxBuildSettingsXMLDocWithRel(settingsDoc, w.evenOdd, w.gutterTop, settingsAddExtRel)
		}
		w.st.ow.addPart(srcSettingsPart, docxCTSettings, settingsBytes)
		w.st.addInternalRel(docPart, docxRelTypeSettings, docxRelTargetPath(docPart, srcSettingsPart))
		replacedDocRelTypes[docxRelTypeSettings] = true
		if w.srcPkg.hasPart(srcSettingsPart) {
			mergedRelParts = append(mergedRelParts, srcSettingsPart)
		}
	}
	if len(w.footnotes) > 0 || len(w.footnoteSep) > 0 || len(w.footnoteContSep) > 0 || len(w.footnoteContNotice) > 0 {
		w.st.writeNotesPart(docPart, true, w.footnotes, w.footnoteSep, w.footnoteContSep, w.footnoteContNotice, w.secAvailWidth())
		srcFNPart := w.st.resolveAuxPartPath(docPart, relTypeFootnotes, "word/footnotes.xml")
		if w.srcPkg != nil && w.srcPkg.hasPart(srcFNPart) {
			origFN, rerr := w.srcPkg.readPart(srcFNPart)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				return abortClose(rerr)
			}
			if rerr == nil && len(origFN) > 0 {
				if idx, ok := w.st.ow.partIndex[normalizeOPCPartName(srcFNPart)]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
					w.st.ow.parts[idx].data = docxStreamMergeNotesXML(origFN, w.st.ow.parts[idx].data, "footnotes", "footnote", len(w.footnoteSep) > 0, len(w.footnoteContSep) > 0, len(w.footnoteContNotice) > 0)
				}
			}
			mergedRelParts = append(mergedRelParts, srcFNPart)
		}
		replacedDocRelTypes[relTypeFootnotes] = true
	}
	if len(w.endnotes) > 0 || len(w.endnoteSep) > 0 || len(w.endnoteContSep) > 0 || len(w.endnoteContNotice) > 0 {
		w.st.writeNotesPart(docPart, false, w.endnotes, w.endnoteSep, w.endnoteContSep, w.endnoteContNotice, w.secAvailWidth())
		srcENPart := w.st.resolveAuxPartPath(docPart, relTypeEndnotes, "word/endnotes.xml")
		if w.srcPkg != nil && w.srcPkg.hasPart(srcENPart) {
			origEN, rerr := w.srcPkg.readPart(srcENPart)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				return abortClose(rerr)
			}
			if rerr == nil && len(origEN) > 0 {
				if idx, ok := w.st.ow.partIndex[normalizeOPCPartName(srcENPart)]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
					w.st.ow.parts[idx].data = docxStreamMergeNotesXML(origEN, w.st.ow.parts[idx].data, "endnotes", "endnote", len(w.endnoteSep) > 0, len(w.endnoteContSep) > 0, len(w.endnoteContNotice) > 0)
				}
			}
			mergedRelParts = append(mergedRelParts, srcENPart)
		}
		replacedDocRelTypes[relTypeEndnotes] = true
	}
	if len(w.comments) > 0 {
		w.st.prepareComments(w.comments)
		if len(w.st.commentReplies) > 0 {
			emitted := w.st.emittedComments
			if emitted == nil {
				emitted = make(map[int]bool, len(w.openCommentOrder))
			}
			for _, oid := range w.openCommentOrder {
				emitted[oid] = true
			}
			parentOrder := make([]int, 0, len(w.openCommentOrder)+len(w.comments))
			seenParent := make(map[int]bool, len(w.openCommentOrder)+len(w.comments))
			for _, oid := range w.openCommentOrder {
				if oid >= 0 && !seenParent[oid] {
					seenParent[oid] = true
					parentOrder = append(parentOrder, oid)
				}
			}
			for _, c := range w.comments {
				if c.ID >= 0 && !seenParent[c.ID] {
					seenParent[c.ID] = true
					parentOrder = append(parentOrder, c.ID)
				}
			}
			for _, pid := range parentOrder {
				if !emitted[pid] || len(w.st.commentReplies[pid]) == 0 {
					continue
				}
				seen := map[int]bool{pid: true}
				var chain []int
				docxStreamAppendPendingCommentReplyChain(pid, w.st.commentReplies, emitted, seen, &chain)
				if len(chain) == 0 {
					continue
				}
				startKey := `<w:commentRangeStart w:id="` + strconv.Itoa(pid) + `"/>`
				var startVal bytes.Buffer
				startVal.WriteString(startKey)
				for _, rid := range chain {
					startVal.WriteString(`<w:commentRangeStart w:id="`)
					docxWriteInt(&startVal, int64(rid))
					startVal.WriteString(`"/>`)
				}
				bodyPatchMap[startKey] = startVal.Bytes()
				refKey := `<w:commentReference w:id="` + strconv.Itoa(pid) + `"/></w:r>`
				var refVal bytes.Buffer
				refVal.WriteString(refKey)
				for _, rid := range chain {
					refVal.WriteString(`<w:commentRangeEnd w:id="`)
					docxWriteInt(&refVal, int64(rid))
					refVal.WriteString(`"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="`)
					docxWriteInt(&refVal, int64(rid))
					refVal.WriteString(`"/></w:r>`)
				}
				bodyPatchMap[refKey] = refVal.Bytes()
			}
		}
		w.st.writeCommentsPart(docPart, w.comments, w.secAvailWidth())
		srcCMPart := w.st.resolveAuxPartPath(docPart, relTypeComments, "word/comments.xml")
		srcCMExtPart := w.st.resolveAuxPartPath(docPart, docxRelTypeCommentsExtended, "word/commentsExtended.xml")
		srcCMIdsPart := w.st.resolveAuxPartPath(docPart, docxRelTypeCommentsIDs, "word/commentsIds.xml")
		srcCMExtsPart := w.st.resolveAuxPartPath(docPart, docxRelTypeCommentsExtensible, "word/commentsExtensible.xml")
		srcTasksPart := w.st.resolveAuxPartPath(docPart, docxRelTypeTasks, "word/tasks.xml")
		srcPplPart := w.st.resolveAuxPartPath(docPart, docxRelTypePeople, "word/people.xml")
		if w.srcPkg != nil {
			mergeSpecs := [][3]string{
				{srcCMPart, "comments", "1"},
				{srcCMExtPart, "commentsEx", "0"},
				{srcCMIdsPart, "commentsIds", "0"},
				{srcCMExtsPart, "commentsExtensible", "0"},
				{srcTasksPart, "Tasks", "0"},
				{srcPplPart, "people", "0"},
			}
			for _, sp := range mergeSpecs {
				if !w.srcPkg.hasPart(sp[0]) {
					continue
				}
				origRaw, rerr := w.srcPkg.readPart(sp[0])
				if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
					return abortClose(rerr)
				}
				if rerr == nil && len(origRaw) > 0 {
					if idx, ok := w.st.ow.partIndex[normalizeOPCPartName(sp[0])]; ok && idx >= 0 && idx < len(w.st.ow.parts) {
						if sp[1] == "people" {
							w.st.ow.parts[idx].data = docxStreamMergePeopleXML(origRaw, w.st.ow.parts[idx].data)
						} else {
							w.st.ow.parts[idx].data = docxStreamMergeRootInnerXML(origRaw, w.st.ow.parts[idx].data, sp[1], sp[2] == "1")
						}
					}
				}
			}
			if w.srcPkg.hasPart(srcCMPart) {
				mergedRelParts = append(mergedRelParts, srcCMPart)
			}
		}
		replacedDocRelTypes[relTypeComments] = true
		if w.st.ow.hasPart(srcCMExtPart) {
			replacedDocRelTypes[docxRelTypeCommentsExtended] = true
		}
		if w.st.ow.hasPart(srcCMExtsPart) {
			replacedDocRelTypes[docxRelTypeCommentsExtensible] = true
		}
		if w.st.ow.hasPart(srcCMIdsPart) {
			replacedDocRelTypes[docxRelTypeCommentsIDs] = true
		}
		if w.st.ow.hasPart(srcTasksPart) {
			replacedDocRelTypes[docxRelTypeTasks] = true
		}
		if w.st.ow.hasPart(srcPplPart) {
			replacedDocRelTypes[docxRelTypePeople] = true
		}
	}
	if len(w.st.numDefs) > 0 {
		numBytes := w.st.buildNumberingXML()
		srcNumPart := w.st.resolveAuxPartPath(docPart, docxRelTypeNumbering, "word/numbering.xml")
		if w.srcPkg != nil && w.srcPkg.hasPart(srcNumPart) {
			origNum, rerr := w.srcPkg.readPart(srcNumPart)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				return abortClose(rerr)
			}
			if rerr == nil && len(origNum) > 0 {
				numBytes = docxStreamMergeNumberingXML(origNum, numBytes)
			}
			mergedRelParts = append(mergedRelParts, srcNumPart)
		}
		w.st.ow.addPart(srcNumPart, docxCTNumbering, numBytes)
		w.st.addInternalRel(docPart, docxRelTypeNumbering, docxRelTargetPath(docPart, srcNumPart))
		replacedDocRelTypes[docxRelTypeNumbering] = true
	}
	if err := w.flushPendingParts(); err != nil {
		return abortClose(err)
	}
	if err := ctx.Err(); err != nil {
		return abortClose(err)
	}
	props := DocumentProperties{Application: "xiaoqidun/ooxgo"}
	if w.cfg.hasProps {
		var perr error
		props, perr = opcMergeCustomPropsFromPkgStrict(w.srcPkg, true, w.cfg.props)
		if perr != nil {
			return abortClose(perr)
		}
	} else if w.srcPkg != nil {
		var perr error
		props, perr = w.srcPkg.propertiesStrict()
		if perr != nil {
			return abortClose(perr)
		}
	}
	w.osw.SetProperties(props)
	w.osw.AddRootRel("rId1", relTypeOfficeDocument, docPart)
	if w.cfg.stripMacros {
		w.osw.stripMacros = true
	}
	if w.srcPkg != nil {
		if w.cfg.stripMacros {
			replacedDocRelTypes[relTypeVBAProject] = true
			replacedDocRelTypes[relTypeVBAData] = true
			replacedDocRelTypes[relTypeVBASig] = true
		} else if len(w.cfg.vbaProject) > 0 {
			replacedDocRelTypes[relTypeVBAProject] = true
		}
		if err := w.osw.mergePreservedPartRels(w.srcPkg, docPart, replacedDocRelTypes); err != nil {
			return abortClose(err)
		}
		settingsNorm := normalizeOPCPartName(srcSettingsPart)
		settingsClean := cleanOPCPartPath(srcSettingsPart)
		for _, mp := range mergedRelParts {
			var skipTypes map[string]bool
			if normalizeOPCPartName(mp) == settingsNorm && len(w.st.ow.partRels[settingsClean]) > 0 {
				skipTypes = make(map[string]bool)
				for _, r := range w.st.ow.partRels[settingsClean] {
					skipTypes[r.Type] = true
				}
			}
			if err := w.osw.mergePreservedPartRels(w.srcPkg, mp, skipTypes); err != nil {
				return abortClose(err)
			}
		}
		managedParts := map[string]bool{
			normalizeOPCPartName(docPart): true,
			"docprops/core.xml":           true,
			"docprops/app.xml":            true,
			"docprops/custom.xml":         true,
		}
		if w.cfg.stripMacros {
			managedParts["word/vbaproject.bin"] = true
			managedParts["word/vbadata.xml"] = true
			managedParts["word/vbasignature.bin"] = true
		} else if len(w.cfg.vbaProject) > 0 {
			managedParts[normalizeOPCPartName(resolveVBAPartPathForMain(docPart))] = true
		}
		if w.cfg.hasThumbnail {
			for _, tp := range opcCollectThumbnailParts(w.srcPkg) {
				managedParts[tp] = true
			}
		}
		for wp := range w.writtenParts {
			managedParts[wp] = true
		}
		for rt := range replacedDocRelTypes {
			if rel, ok := w.srcPkg.firstRelByType(docPart, rt); ok {
				if target := w.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
					managedParts[normalizeOPCPartName(target)] = true
				}
			}
		}
		if preserveOrig {
			managedRootRels := map[string]bool{
				relTypeOfficeDocument:       true,
				relTypeStrictOfficeDocument: true,
				relTypeCoreProps:            true,
				relTypeExtProps:             true,
				relTypeCustomProps:          true,
			}
			if w.cfg.hasThumbnail {
				managedRootRels[relTypeThumbnail] = true
			}
			if err := w.osw.CopyPreservedParts(w.srcPkg, managedParts, managedRootRels); err != nil {
				return abortClose(err)
			}
		} else {
			if err := w.copyTemplateBodyDependencies(docPart, mergedRelParts, managedParts); err != nil {
				return abortClose(err)
			}
		}
	}
	if err := w.osw.ApplyExtra(w.cfg); err != nil {
		return abortClose(err)
	}
	mainCT = resolveMainContentType(FormatDOCX, w.cfg, mainCT)
	var bodySrc io.Reader
	if transformedBodyBytes != nil {
		bodySrc = bytes.NewReader(transformedBodyBytes)
	} else if w.bodyFile != nil {
		if _, err := w.bodyFile.Seek(0, io.SeekStart); err != nil {
			return abortClose(err)
		}
		bodySrc = w.bodyFile
	} else if w.bodyMem != nil {
		bodySrc = bytes.NewReader(w.bodyMem.buf.Bytes())
	} else {
		bodySrc = bytes.NewReader(nil)
	}
	pw, err := w.osw.CreatePart(docPart, mainCT)
	if err != nil {
		return abortClose(err)
	}
	needPatch := w.pageBackgroundSet || len(bgXMLBytes) > 0 || len(bodyPatchMap) > 0
	bgPatched := !w.pageBackgroundSet && len(bgXMLBytes) == 0
	buf := make([]byte, docxStreamBufSize)
	var carry []byte
	var bgHeadBuf []byte
	maxTokLen := 1
	for mk := range bodyPatchMap {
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
				var chunk []byte
				if !bgPatched {
					bgHeadBuf = append(bgHeadBuf, buf[:nr]...)
					patchedHead, ok := docxStreamPatchBodyBackground(bgHeadBuf, w.pageBackgroundSet, bgXMLBytes)
					if !ok && rerr != io.EOF {
						continue
					}
					if ok {
						bgPatched = true
						chunk = append(carry, patchedHead...)
					} else {
						chunk = append(carry, bgHeadBuf...)
					}
					bgHeadBuf = nil
				} else {
					chunk = append(carry, buf[:nr]...)
				}
				for mk, rep := range bodyPatchMap {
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
			if len(bgHeadBuf) > 0 {
				if !bgPatched {
					if patchedHead, ok := docxStreamPatchBodyBackground(bgHeadBuf, w.pageBackgroundSet, bgXMLBytes); ok {
						bgHeadBuf = patchedHead
					}
				}
				carry = append(carry, bgHeadBuf...)
				bgHeadBuf = nil
			}
			if len(carry) > 0 {
				for mk, rep := range bodyPatchMap {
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
	if err := w.osw.FinishContext(ctx); err != nil {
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

// OpenWordBlocks 打开基于单遍顺序XML扫描的DOCX正文块迭代器（无双遍预扫，支持页面背景/数学属性/内嵌字体暴露与超大表格行级流式读取）
// 返回: *WordBlockReader 正文块流式迭代器, error 打开或格式错误
func (r *Reader) OpenWordBlocks() (*WordBlockReader, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	keepHeld := false
	defer func() {
		if !keepHeld {
			r.releaseRead()
		}
	}()
	if r.format != FormatDOCX || r.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	var mainPart string
	var parser *docxParser
	if dp, ok := r.provider.(*docxProvider); ok && dp != nil {
		meta, merr := dp.getStreamSharedMeta()
		if merr != nil {
			return nil, merr
		}
		mainPart = meta.mainPart
		parser = &docxParser{
			pkg:                     r.pkg,
			mainPart:                mainPart,
			props:                   meta.props,
			theme:                   meta.theme,
			themeRawXML:             meta.themeRawXML,
			numberingRawXML:         meta.numberingRawXML,
			docVars:                 meta.docVars,
			styles:                  meta.styles,
			styleOrder:              meta.styleOrder,
			defaultParaID:           meta.defaultParaID,
			defaultCharID:           meta.defaultCharID,
			defaultTableID:          meta.defaultTableID,
			defaultNumID:            meta.defaultNumID,
			docDefaultPPr:           meta.docDefaultPPr,
			docDefaultRPr:           meta.docDefaultRPr,
			latentStyles:            meta.latentStyles,
			abstractNums:            meta.abstractNums,
			nums:                    meta.nums,
			picBullets:              meta.picBullets,
			styleNumMap:             meta.styleNumMap,
			defaultTabStop:          meta.defaultTabStop,
			evenOddHeaders:          meta.evenOddHeaders,
			mirrorMargins:           meta.mirrorMargins,
			gutterAtTop:             meta.gutterAtTop,
			trackRevisions:          meta.trackRevisions,
			updateFields:            meta.updateFields,
			protection:              meta.protection,
			mathProps:               meta.mathProps,
			footnoteProps:           meta.footnoteProps,
			endnoteProps:            meta.endnoteProps,
			themeFontLangVal:        meta.themeFontLangVal,
			themeFontLangEA:         meta.themeFontLangEA,
			themeFontLangBIDI:       meta.themeFontLangBIDI,
			autoHyphenation:         meta.autoHyphenation,
			hyphenationZone:         meta.hyphenationZone,
			consecutiveHyphenLimit:  meta.consecutiveHyphenLimit,
			doNotHyphenateCaps:      meta.doNotHyphenateCaps,
			characterSpacingControl: meta.characterSpacingControl,
			noLineBreaksBefore:      meta.noLineBreaksBefore,
			noLineBreaksAfter:       meta.noLineBreaksAfter,
			compatibilityMode:       meta.compatibilityMode,
			displayBgShape:          meta.displayBgShape,
			editTime:                meta.editTime,
			lastPrinted:             meta.lastPrinted,
			numState:                docxNumState{counters: make(map[int][9]int), started: make(map[int][9]bool)},
			hfCache:                 make(map[string]*WordHeaderFooter),
			styleChainCache:         make(map[string][]*docxStyle, 16),
			seqCounters:             make(map[string]int),
			activeBookmarks:         make(map[string]string),
			boundBookmarks:          make(map[string]bool),
			bookmarkTexts:           make(map[string]*strings.Builder),
		}
	} else {
		mainPart = "word/document.xml"
		if rel, ok := r.pkg.firstRelByType("", relTypeOfficeDocument); ok {
			if target := r.pkg.resolveTarget("", rel.Target); target != "" {
				mainPart = target
			}
		}
		props, err := r.pkg.propertiesStrict()
		if err != nil {
			return nil, err
		}
		parser = &docxParser{
			pkg:             r.pkg,
			mainPart:        mainPart,
			props:           props,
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
		if parser.mceErr != nil {
			return nil, parser.mceErr
		}
	}
	rc, err := docxOpenStreamFastMCE(r.pkg, mainPart)
	if err != nil {
		return nil, fmt.Errorf("open word main part %q: %w", mainPart, err)
	}
	sc := newXMLStreamScanner(rc)
	sc.applyOPCPackageLimits(r.pkg)
	defSec := docxDefaultSection()
	br := &WordBlockReader{
		rc:       rc,
		sc:       sc,
		parser:   parser,
		mainPart: mainPart,
		curSec:   &defSec,
	}
	var preStack []string
	for sc.next() {
		ev := sc.event()
		if (ev == xmlStart || ev == xmlSelfClose) && sc.isLocal("background") {
			raw, rerr := docxStreamCaptureClosedElement(sc)
			if rerr != nil {
				_ = rc.Close()
				return nil, rerr
			}
			docxStreamParseBackgroundXML(parser, mainPart, raw)
			continue
		}
		if ev == xmlStart && sc.isLocal("body") {
			br.inBody = true
			br.depth = 1
			br.tagStack = []string{string(sc.rawName)}
			break
		}
		if ev == xmlStart {
			preStack = append(preStack, string(sc.rawName))
		} else if ev == xmlEnd {
			endName := string(sc.rawName)
			if len(preStack) == 0 || preStack[len(preStack)-1] != endName {
				_ = rc.Close()
				return nil, fmt.Errorf("%w: malformed document.xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
			}
			preStack = preStack[:len(preStack)-1]
		}
	}
	if err := sc.err(); err != nil {
		_ = rc.Close()
		return nil, err
	}
	if !br.inBody {
		if len(preStack) > 0 {
			_ = rc.Close()
			return nil, io.ErrUnexpectedEOF
		}
		br.done = true
	}
	br.src = r
	br.readerHeld = true
	keepHeld = true
	return br, nil
}

// SetStreamTableRows 开启或关闭超大表格行级流式读取模式（开启后Next遇到表格仅产出表头元信息并可通过NextTableRow常数内存逐行读取）
// 入参: enable 是否开启表格行级流式读取
func (r *WordBlockReader) SetStreamTableRows(enable bool) {
	if r == nil || r.closed {
		return
	}
	r.streamTableRows = enable
}

// HasTableRows 返回当前停驻的表格块是否仍有未消费的流式表格行
// 返回: bool 是否处于流式读表模式且有待读行
func (r *WordBlockReader) HasTableRows() bool {
	if r == nil || r.closed {
		return false
	}
	return r.inStreamTable
}

// newSubScanner 从对象池借用继承根命名空间作用域的块级xmlScanner（为每个子扫描器分配独立命名空间副本防止归还清零破坏缓存，调用方使用完毕应调用releaseXMLScanner归还）
// 入参: raw 待扫描的子元素XML字节
// 返回: *xmlScanner 继承根命名空间作用域的池化XML扫描器
func (r *WordBlockReader) newSubScanner(raw []byte) *xmlScanner {
	var sub *xmlScanner
	if r != nil && r.parser != nil && r.parser.pkg != nil && r.parser.pkg.maxDepth != 0 {
		sub = acquireXMLScannerWithDepth(raw, r.parser.pkg.maxDepth)
	} else {
		sub = acquireXMLScanner(raw)
	}
	if r != nil && r.sc != nil && len(r.sc.nsStack) > 0 {
		srcNS := r.sc.nsStack
		n := len(srcNS)
		changed := n != len(r.cachedNSRaw)
		if !changed {
			for i := n - 1; i >= 0; i-- {
				if srcNS[i].prefix != r.cachedNSRaw[i].prefix || srcNS[i].uri != r.cachedNSRaw[i].uri {
					changed = true
					break
				}
			}
		}
		if changed {
			stack := make([]xmlNSBinding, n)
			for i, b := range srcNS {
				var pfx []byte
				if b.prefix != "" {
					pfx = []byte(b.prefix)
				}
				stack[i] = xmlNSBinding{
					prefix: pfx,
					uri:    []byte(b.uri),
					depth:  0,
				}
			}
			r.cachedNSStack = stack[:n:n]
			r.cachedNSRaw = append(r.cachedNSRaw[:0], srcNS...)
		}
		sub.nsStack = append([]xmlNSBinding(nil), r.cachedNSStack...)
	}
	return sub
}

// applyAnchorEvents 按扫描顺序将录制的行间书签与批注起止事件重放至解析器活跃状态
// 入参: events 待重放的锚点事件切片
func (r *WordBlockReader) applyAnchorEvents(events []docxStreamAnchorEvent) {
	if r == nil || r.parser == nil || len(events) == 0 {
		return
	}
	for _, ev := range events {
		switch ev.kind {
		case 1:
			r.parser.activeBookmarks[ev.id] = ev.name
			r.parser.bookmarks = append(r.parser.bookmarks, WordBookmark{ID: ev.id, Name: ev.name})
		case 2:
			delete(r.parser.activeBookmarks, ev.id)
		case 3:
			r.parser.activeComments = docxAppendUniqueInt(r.parser.activeComments, ev.cid)
		case 4:
			r.parser.activeComments = docxRemoveInt(r.parser.activeComments, ev.cid)
		}
	}
}

// peekNextBodyBlock 执行单块前瞻以在当前块或流式表收尾时即时刷新末尾sectPr节属性并隔离后续块状态
// 入参: ctx 取消上下文
func (r *WordBlockReader) peekNextBodyBlock(ctx context.Context) {
	if r == nil || r.closed || r.done || r.err != nil || r.inStreamTable || len(r.pending) > 0 || r.lookaheadBlock != nil {
		return
	}
	savedSec := r.curSec
	savedPendingSec := r.pendingSecChanged
	var savedComments []int
	if len(r.parser.activeComments) > 0 {
		savedComments = append([]int(nil), r.parser.activeComments...)
	}
	var savedBookmarks map[string]string
	if len(r.parser.activeBookmarks) > 0 {
		savedBookmarks = make(map[string]string, len(r.parser.activeBookmarks))
		for bk, bv := range r.parser.activeBookmarks {
			savedBookmarks[bk] = bv
		}
	}
	r.pendingSecChanged = false
	r.skippedPreSec = nil
	nextBlk, nextOK, nextSecEnded, _ := r.readNextBodyBlock(ctx)
	skippedPreSec := r.skippedPreSec
	r.skippedPreSec = nil
	if nextOK {
		r.lookaheadBlock = &nextBlk
		r.lookaheadSectChg = nextSecEnded
		r.lookaheadPendingSec = r.pendingSecChanged
		r.lookaheadStreamTb = r.inStreamTable
		r.inStreamTable = false
		if len(r.parser.activeComments) > 0 {
			r.lookaheadComments = append([]int(nil), r.parser.activeComments...)
		} else {
			r.lookaheadComments = nil
		}
		if len(r.parser.activeBookmarks) > 0 {
			r.lookaheadBookmarks = make(map[string]string, len(r.parser.activeBookmarks))
			for bk, bv := range r.parser.activeBookmarks {
				r.lookaheadBookmarks[bk] = bv
			}
		} else {
			r.lookaheadBookmarks = nil
		}
		r.lookaheadHasMarks = true
		r.parser.activeComments = savedComments
		if savedBookmarks != nil {
			r.parser.activeBookmarks = savedBookmarks
		} else if len(r.parser.activeBookmarks) > 0 {
			clear(r.parser.activeBookmarks)
		}
		if skippedPreSec != nil {
			afterSec := r.curSec
			r.curSec = skippedPreSec
			r.pendingSecChanged = savedPendingSec
			if afterSec != skippedPreSec {
				r.lookaheadSec = afterSec
				r.lookaheadHasSec = true
			} else {
				r.lookaheadSec = nil
				r.lookaheadHasSec = false
			}
		} else {
			if r.curSec != savedSec {
				r.lookaheadSec = r.curSec
				r.lookaheadHasSec = true
			}
			r.curSec = savedSec
			r.pendingSecChanged = savedPendingSec
		}
	} else {
		if skippedPreSec != nil {
			r.curSec = skippedPreSec
		}
		r.parser.activeComments = savedComments
		if savedBookmarks != nil {
			r.parser.activeBookmarks = savedBookmarks
		} else if len(r.parser.activeBookmarks) > 0 {
			clear(r.parser.activeBookmarks)
		}
		r.pendingSecChanged = savedPendingSec || r.pendingSecChanged
	}
}

// skipRemainingStreamTable 跳过尚未通过NextTableRow消费完毕的流式表格剩余行以恢复主块流扫描
// 返回: error XML扫描或标签不匹配错误
func (r *WordBlockReader) skipRemainingStreamTable() error {
	if r == nil || !r.inStreamTable {
		return nil
	}
	r.applyAnchorEvents(r.pendingTblRowEvents)
	r.pendingTblRowEvents = nil
	r.pendingTblRowXML = nil
	var skipErr error
	for r.streamTblDepth > 0 && r.sc.next() {
		ev := r.sc.event()
		if ev == xmlStart {
			r.streamTblDepth++
			r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
		} else if ev == xmlEnd {
			endName := string(r.sc.rawName)
			if len(r.streamTblStack) > 0 {
				if r.streamTblStack[len(r.streamTblStack)-1] != endName {
					skipErr = fmt.Errorf("%w: malformed document.xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
					break
				}
				r.streamTblStack = r.streamTblStack[:len(r.streamTblStack)-1]
			}
			r.streamTblDepth--
		}
	}
	if skipErr == nil {
		if err := r.sc.err(); err != nil {
			skipErr = err
		} else if r.streamTblDepth > 0 {
			skipErr = io.ErrUnexpectedEOF
		}
	}
	r.inStreamTable = false
	r.streamTblDepth = 0
	r.streamTblStack = nil
	r.streamTblRowIdx = 0
	r.streamTblPrXML = nil
	r.streamTblGridXML = nil
	r.pendingTblRowXML = nil
	r.pendingTblRowSDT = nil
	r.pendingTblRowRev = nil
	r.pendingTblRowEvents = nil
	r.streamTblSDTDepths = nil
	r.streamTblSDTs = nil
	r.streamTblRevDepths = nil
	r.streamTblRevs = nil
	return skipErr
}

// readNextStreamTableRowRaw 从底层流式扫描器推进读取下一条原始表格行<w:tr>及其外包行级SDT、修订与行间锚点事件（不提前修改活跃锚点状态）
// 入参: ctx 取消上下文
// 返回: []byte 原始<w:tr>XML字节, *WordSDT 行级外包内容控件指针, *WordRevision 行级外包修订指针, []docxStreamAnchorEvent 行间锚点事件切片, bool 是否成功读到下一行
func (r *WordBlockReader) readNextStreamTableRowRaw(ctx context.Context) ([]byte, *WordSDT, *WordRevision, []docxStreamAnchorEvent, bool) {
	var events []docxStreamAnchorEvent
	for r.streamTblDepth > 0 && r.sc.next() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				r.err = err
				return nil, nil, nil, events, false
			}
		}
		ev := r.sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			local := string(r.sc.localName())
			if local == "tr" {
				raw, err := docxStreamCaptureClosedElement(r.sc)
				if err != nil {
					r.err = err
					return nil, nil, nil, events, false
				}
				var wrapSDT *WordSDT
				for i := len(r.streamTblSDTs) - 1; i >= 0; i-- {
					if r.streamTblSDTs[i] != nil {
						wrapSDT = r.streamTblSDTs[i]
						break
					}
				}
				var wrapRev *WordRevision
				for i := len(r.streamTblRevs) - 1; i >= 0; i-- {
					if r.streamTblRevs[i] != nil {
						wrapRev = r.streamTblRevs[i]
						break
					}
				}
				return raw, wrapSDT, wrapRev, events, true
			}
			switch local {
			case "bookmarkStart":
				id := r.sc.attrValue("id")
				name := r.sc.attrValue("name")
				if name != "" && name != "_GoBack" {
					events = append(events, docxStreamAnchorEvent{kind: 1, id: id, name: name})
				}
				if ev == xmlStart {
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
				}
				continue
			case "bookmarkEnd":
				events = append(events, docxStreamAnchorEvent{kind: 2, id: r.sc.attrValue("id")})
				if ev == xmlStart {
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
				}
				continue
			case "commentRangeStart":
				if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
					events = append(events, docxStreamAnchorEvent{kind: 3, cid: v})
				}
				if ev == xmlStart {
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
				}
				continue
			case "commentRangeEnd":
				if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
					events = append(events, docxStreamAnchorEvent{kind: 4, cid: v})
				}
				if ev == xmlStart {
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
				}
				continue
			}
			if ev == xmlStart {
				if local == "sdt" {
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
					r.streamTblSDTDepths = append(r.streamTblSDTDepths, r.streamTblDepth)
					r.streamTblSDTs = append(r.streamTblSDTs, nil)
				} else if local == "sdtPr" && len(r.streamTblSDTDepths) > 0 && r.streamTblDepth == r.streamTblSDTDepths[len(r.streamTblSDTDepths)-1] {
					rawPr, err := docxStreamCaptureClosedElement(r.sc)
					if err != nil {
						r.err = err
						return nil, nil, nil, events, false
					}
					sub := r.newSubScanner(rawPr)
					for sub.next() {
						if sub.kind == xmlStart && sub.isLocal("sdtPr") {
							sdt := r.parser.parseSDTPr(sub)
							if sdt != nil {
								sdt.isTableRowContainer = true
								for i := len(r.streamTblSDTs) - 2; i >= 0; i-- {
									if r.streamTblSDTs[i] != nil {
										sdt.OuterSDT = r.streamTblSDTs[i]
										break
									}
								}
							}
							r.streamTblSDTs[len(r.streamTblSDTs)-1] = sdt
							break
						}
					}
					releaseXMLScanner(sub)
				} else if local == "sdtContent" {
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
				} else if local == "ins" || local == "del" || local == "moveFrom" || local == "moveTo" {
					rev := docxStreamParseRevisionAttr(r.sc, local)
					r.streamTblDepth++
					r.streamTblStack = append(r.streamTblStack, string(r.sc.rawName))
					r.streamTblRevDepths = append(r.streamTblRevDepths, r.streamTblDepth)
					r.streamTblRevs = append(r.streamTblRevs, rev)
				} else {
					if err := docxStreamSkipClosedElement(r.sc); err != nil {
						r.err = err
						return nil, nil, nil, events, false
					}
				}
			}
		case xmlEnd:
			endName := string(r.sc.rawName)
			if len(r.streamTblStack) > 0 {
				if r.streamTblStack[len(r.streamTblStack)-1] != endName {
					r.err = fmt.Errorf("%w: malformed document.xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
					return nil, nil, nil, events, false
				}
				r.streamTblStack = r.streamTblStack[:len(r.streamTblStack)-1]
			}
			if len(r.streamTblSDTDepths) > 0 && r.streamTblDepth == r.streamTblSDTDepths[len(r.streamTblSDTDepths)-1] {
				r.streamTblSDTDepths = r.streamTblSDTDepths[:len(r.streamTblSDTDepths)-1]
				r.streamTblSDTs = r.streamTblSDTs[:len(r.streamTblSDTs)-1]
			}
			if len(r.streamTblRevDepths) > 0 && r.streamTblDepth == r.streamTblRevDepths[len(r.streamTblRevDepths)-1] {
				r.streamTblRevDepths = r.streamTblRevDepths[:len(r.streamTblRevDepths)-1]
				r.streamTblRevs = r.streamTblRevs[:len(r.streamTblRevs)-1]
			}
			r.streamTblDepth--
		}
	}
	if err := r.sc.err(); err != nil {
		r.err = err
	} else if r.streamTblDepth > 0 {
		r.err = io.ErrUnexpectedEOF
	}
	return nil, nil, nil, events, false
}

// NextTableRow 在开启SetStreamTableRows并停驻于表格块时，以常数内存流式读取并返回下一行<w:tr>（按真实行序与末行位置应用表格条件样式并保留行级SDT与修订）
// 返回: *WordTableRow 解析出的单行表格指针, bool 是否成功读到下一行
func (r *WordBlockReader) NextTableRow() (*WordTableRow, bool) {
	return r.NextTableRowContext(context.Background())
}

// NextTableRowContext 携带上下文在开启SetStreamTableRows并停驻于表格块时以常数内存流式读取并返回下一行<w:tr>
// 入参: ctx 取消上下文，nil采用Background
// 返回: *WordTableRow 解析出的单行表格指针, bool 是否成功读到下一行
func (r *WordBlockReader) NextTableRowContext(ctx context.Context) (*WordTableRow, bool) {
	if r == nil || r.closed || r.err != nil {
		return nil, false
	}
	if r.sc == nil || r.parser == nil {
		r.err = os.ErrClosed
		r.done = true
		return nil, false
	}
	if !r.inStreamTable {
		return nil, false
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			r.err = err
			return nil, false
		}
	}
	clearStreamTbl := func() {
		r.inStreamTable = false
		r.streamTblDepth = 0
		r.streamTblStack = nil
		r.streamTblRowIdx = 0
		r.streamTblPrXML = nil
		r.streamTblGridXML = nil
		r.pendingTblRowXML = nil
		r.pendingTblRowSDT = nil
		r.pendingTblRowRev = nil
		r.pendingTblRowEvents = nil
		r.streamTblSDTDepths = nil
		r.streamTblSDTs = nil
		r.streamTblRevDepths = nil
		r.streamTblRevs = nil
	}
	parseOneRow := func(rawTr []byte, rowIdx int, isLast bool, wrapSDT *WordSDT, wrapRev *WordRevision) (*WordTableRow, bool) {
		var buf bytes.Buffer
		buf.Grow(len(r.streamTblPrXML) + len(r.streamTblGridXML) + len(rawTr) + 24)
		buf.WriteString(`<w:tbl>`)
		buf.Write(r.streamTblPrXML)
		buf.Write(r.streamTblGridXML)
		buf.Write(rawTr)
		buf.WriteString(`</w:tbl>`)
		sub := r.newSubScanner(buf.Bytes())
		defer releaseXMLScanner(sub)
		for sub.next() {
			if sub.kind == xmlStart && sub.isLocal("tbl") {
				tbl := r.parser.parseTableWithStreamRow(sub, r.mainPart, rowIdx, isLast, wrapSDT)
				if tbl != nil && len(tbl.Rows) > 0 {
					row := tbl.Rows[0]
					if wrapRev != nil && row.Revision == nil {
						row.Revision = docxCloneRevision(wrapRev)
					}
					return &row, true
				}
				break
			}
		}
		return nil, false
	}
	curXML := r.pendingTblRowXML
	curSDT := r.pendingTblRowSDT
	curRev := r.pendingTblRowRev
	curEvents := r.pendingTblRowEvents
	r.pendingTblRowXML = nil
	r.pendingTblRowSDT = nil
	r.pendingTblRowRev = nil
	r.pendingTblRowEvents = nil
	if len(curXML) == 0 {
		var ok bool
		curXML, curSDT, curRev, curEvents, ok = r.readNextStreamTableRowRaw(ctx)
		if !ok {
			if r.err == nil {
				r.applyAnchorEvents(curEvents)
			}
			clearStreamTbl()
			if r.err == nil {
				r.peekNextBodyBlock(ctx)
			}
			return nil, false
		}
	}
	r.applyAnchorEvents(curEvents)
	nextXML, nextSDT, nextRev, nextEvents, hasNext := r.readNextStreamTableRowRaw(ctx)
	if !hasNext && r.err != nil {
		clearStreamTbl()
		return nil, false
	}
	if hasNext {
		r.pendingTblRowXML = nextXML
		r.pendingTblRowSDT = nextSDT
		r.pendingTblRowRev = nextRev
		r.pendingTblRowEvents = nextEvents
	} else {
		r.inStreamTable = false
		r.streamTblSDTDepths = nil
		r.streamTblSDTs = nil
		r.streamTblRevDepths = nil
		r.streamTblRevs = nil
	}
	rowIdx := r.streamTblRowIdx
	r.streamTblRowIdx++
	row, ok := parseOneRow(curXML, rowIdx, !hasNext, curSDT, curRev)
	if !hasNext {
		r.applyAnchorEvents(nextEvents)
		r.streamTblRowIdx = 0
		r.streamTblPrXML = nil
		r.streamTblGridXML = nil
		r.peekNextBodyBlock(ctx)
	}
	return row, ok
}

// readNextBodyBlock 单遍顺序推进底层扫描器读取下一个正文块或更新末尾sectPr（不含二次扫描）
// 入参: ctx 取消上下文
// 返回: WordBlock 读到的块, bool 是否读到有效块, bool 该块后是否进入下一节, bool 是否已抵达</w:body>尾节sectPr
func (r *WordBlockReader) readNextBodyBlock(ctx context.Context) (WordBlock, bool, bool, bool) {
	if len(r.pending) > 0 {
		blk := r.pending[0]
		r.pending = r.pending[1:]
		return blk, true, false, false
	}
	for r.depth > 0 && r.sc.next() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				r.err = err
				r.done = true
				return WordBlock{}, false, false, false
			}
		}
		ev := r.sc.event()
		switch ev {
		case xmlStart, xmlSelfClose:
			switch string(r.sc.localName()) {
			case "p":
				if r.elemBuf.Cap() > 256*1024 {
					r.elemBuf = bytes.Buffer{}
				}
				raw, err := docxStreamCaptureClosedElementBuf(r.sc, &r.elemBuf)
				if err != nil {
					r.err = err
					r.done = true
					return WordBlock{}, false, false, false
				}
				subSc := r.newSubScanner(raw)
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
				releaseXMLScanner(subSc)
				secEnded := false
				if sectBreak != nil {
					r.curSec = r.parser.buildSection(*sectBreak, nil, r.curSec)
					secEnded = true
				}
				if para == nil {
					if secEnded {
						if r.skippedPreSec == nil {
							r.skippedPreSec = r.curSec
						}
						r.pendingSecChanged = true
					}
					continue
				}
				if sectBreak != nil && len(para.Runs) == 0 && para.ListLabel == "" && para.MathPara == nil && para.LineRule == "exact" && para.LineSpacing <= 1.5 {
					if r.skippedPreSec == nil {
						r.skippedPreSec = r.curSec
					}
					r.pendingSecChanged = true
					continue
				}
				return WordBlock{Kind: "paragraph", Paragraph: para}, true, secEnded, false
			case "tbl":
				if r.streamTableRows && ev == xmlStart {
					var prXML, gridXML, firstTrXML []byte
					var firstTrSDT *WordSDT
					var firstTrRev *WordRevision
					var firstEvents []docxStreamAnchorEvent
					var sdtDepths []int
					var sdtStack []*WordSDT
					var revDepths []int
					var revStack []*WordRevision
					tblDepth := 1
					tblTagStack := []string{string(r.sc.rawName)}
					for tblDepth > 0 && r.sc.next() {
						if ctx != nil {
							if err := ctx.Err(); err != nil {
								r.err = err
								r.done = true
								return WordBlock{}, false, false, false
							}
						}
						tev := r.sc.event()
						switch tev {
						case xmlStart, xmlSelfClose:
							tl := string(r.sc.localName())
							if tblDepth == 1 && tl == "tblPr" {
								raw, err := docxStreamCaptureClosedElement(r.sc)
								if err != nil {
									r.err = err
									r.done = true
									return WordBlock{}, false, false, false
								}
								prXML = raw
								continue
							}
							if tblDepth == 1 && tl == "tblGrid" {
								raw, err := docxStreamCaptureClosedElement(r.sc)
								if err != nil {
									r.err = err
									r.done = true
									return WordBlock{}, false, false, false
								}
								gridXML = raw
								continue
							}
							if tl == "tr" {
								raw, err := docxStreamCaptureClosedElement(r.sc)
								if err != nil {
									r.err = err
									r.done = true
									return WordBlock{}, false, false, false
								}
								firstTrXML = raw
								for i := len(sdtStack) - 1; i >= 0; i-- {
									if sdtStack[i] != nil {
										firstTrSDT = sdtStack[i]
										break
									}
								}
								for i := len(revStack) - 1; i >= 0; i-- {
									if revStack[i] != nil {
										firstTrRev = revStack[i]
										break
									}
								}
								break
							}
							switch tl {
							case "bookmarkStart":
								id := r.sc.attrValue("id")
								name := r.sc.attrValue("name")
								if name != "" && name != "_GoBack" {
									firstEvents = append(firstEvents, docxStreamAnchorEvent{kind: 1, id: id, name: name})
								}
								if tev == xmlStart {
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
								}
								continue
							case "bookmarkEnd":
								firstEvents = append(firstEvents, docxStreamAnchorEvent{kind: 2, id: r.sc.attrValue("id")})
								if tev == xmlStart {
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
								}
								continue
							case "commentRangeStart":
								if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
									firstEvents = append(firstEvents, docxStreamAnchorEvent{kind: 3, cid: v})
								}
								if tev == xmlStart {
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
								}
								continue
							case "commentRangeEnd":
								if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
									firstEvents = append(firstEvents, docxStreamAnchorEvent{kind: 4, cid: v})
								}
								if tev == xmlStart {
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
								}
								continue
							}
							if tev == xmlStart {
								if tl == "sdt" {
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
									sdtDepths = append(sdtDepths, tblDepth)
									sdtStack = append(sdtStack, nil)
								} else if tl == "sdtPr" && len(sdtDepths) > 0 && tblDepth == sdtDepths[len(sdtDepths)-1] {
									rawPr, err := docxStreamCaptureClosedElement(r.sc)
									if err != nil {
										r.err = err
										r.done = true
										return WordBlock{}, false, false, false
									}
									sub := r.newSubScanner(rawPr)
									for sub.next() {
										if sub.kind == xmlStart && sub.isLocal("sdtPr") {
											sdt := r.parser.parseSDTPr(sub)
											if sdt != nil {
												sdt.isTableRowContainer = true
												for i := len(sdtStack) - 2; i >= 0; i-- {
													if sdtStack[i] != nil {
														sdt.OuterSDT = sdtStack[i]
														break
													}
												}
											}
											sdtStack[len(sdtStack)-1] = sdt
											break
										}
									}
									releaseXMLScanner(sub)
								} else if tl == "sdtContent" {
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
								} else if tl == "ins" || tl == "del" || tl == "moveFrom" || tl == "moveTo" {
									rev := docxStreamParseRevisionAttr(r.sc, tl)
									tblDepth++
									tblTagStack = append(tblTagStack, string(r.sc.rawName))
									revDepths = append(revDepths, tblDepth)
									revStack = append(revStack, rev)
								} else if err := docxStreamSkipClosedElement(r.sc); err != nil {
									r.err = err
									r.done = true
									return WordBlock{}, false, false, false
								}
							}
						case xmlEnd:
							endName := string(r.sc.rawName)
							if len(tblTagStack) == 0 || tblTagStack[len(tblTagStack)-1] != endName {
								r.err = fmt.Errorf("%w: malformed document.xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
								r.done = true
								return WordBlock{}, false, false, false
							}
							tblTagStack = tblTagStack[:len(tblTagStack)-1]
							if len(sdtDepths) > 0 && tblDepth == sdtDepths[len(sdtDepths)-1] {
								sdtDepths = sdtDepths[:len(sdtDepths)-1]
								sdtStack = sdtStack[:len(sdtStack)-1]
							}
							if len(revDepths) > 0 && tblDepth == revDepths[len(revDepths)-1] {
								revDepths = revDepths[:len(revDepths)-1]
								revStack = revStack[:len(revStack)-1]
							}
							tblDepth--
						}
						if len(firstTrXML) > 0 {
							break
						}
					}
					if err := r.sc.err(); err != nil {
						r.err = err
						r.done = true
						return WordBlock{}, false, false, false
					}
					if len(firstTrXML) == 0 && tblDepth > 0 {
						r.err = io.ErrUnexpectedEOF
						r.done = true
						return WordBlock{}, false, false, false
					}
					var hdrBuf bytes.Buffer
					hdrBuf.WriteString(`<w:tbl>`)
					hdrBuf.Write(prXML)
					hdrBuf.Write(gridXML)
					hdrBuf.WriteString(`</w:tbl>`)
					var hdrTbl *WordTable
					sub := r.newSubScanner(hdrBuf.Bytes())
					for sub.next() {
						if sub.kind == xmlStart && sub.isLocal("tbl") {
							hdrTbl = r.parser.parseTable(sub, r.mainPart)
							break
						}
					}
					releaseXMLScanner(sub)
					if hdrTbl == nil {
						hdrTbl = &WordTable{}
					}
					if tblDepth > 0 || len(firstTrXML) > 0 {
						r.inStreamTable = true
						r.streamTblDepth = tblDepth
						r.streamTblStack = tblTagStack
						r.streamTblRowIdx = 0
						r.streamTblPrXML = prXML
						r.streamTblGridXML = gridXML
						r.pendingTblRowXML = firstTrXML
						r.pendingTblRowSDT = firstTrSDT
						r.pendingTblRowRev = firstTrRev
						r.pendingTblRowEvents = firstEvents
						r.streamTblSDTDepths = sdtDepths
						r.streamTblSDTs = sdtStack
						r.streamTblRevDepths = revDepths
						r.streamTblRevs = revStack
					} else {
						r.applyAnchorEvents(firstEvents)
					}
					return WordBlock{Kind: "table", Table: hdrTbl}, true, false, false
				}
				if r.elemBuf.Cap() > 256*1024 {
					r.elemBuf = bytes.Buffer{}
				}
				raw, err := docxStreamCaptureClosedElementBuf(r.sc, &r.elemBuf)
				if err != nil {
					r.err = err
					r.done = true
					return WordBlock{}, false, false, false
				}
				subSc := r.newSubScanner(raw)
				var tbl *WordTable
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("tbl") {
						tbl = r.parser.parseTable(subSc, r.mainPart)
						break
					}
				}
				releaseXMLScanner(subSc)
				if tbl != nil {
					return WordBlock{Kind: "table", Table: tbl}, true, false, false
				}
				continue
			case "sdt":
				if ev == xmlSelfClose {
					continue
				}
				if r.elemBuf.Cap() > 256*1024 {
					r.elemBuf = bytes.Buffer{}
				}
				raw, err := docxStreamCaptureClosedElementBuf(r.sc, &r.elemBuf)
				if err != nil {
					r.err = err
					r.done = true
					return WordBlock{}, false, false, false
				}
				subSc := r.newSubScanner(raw)
				var blks []WordBlock
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("sdt") {
						blks = r.parser.parseSDTBlocks(subSc, r.mainPart, nil)
						break
					}
				}
				releaseXMLScanner(subSc)
				if len(blks) > 0 {
					if len(blks) > 1 {
						r.pending = append(r.pending, blks[1:]...)
					}
					return blks[0], true, false, false
				}
				continue
			case "altChunk":
				if r.elemBuf.Cap() > 256*1024 {
					r.elemBuf = bytes.Buffer{}
				}
				raw, err := docxStreamCaptureClosedElementBuf(r.sc, &r.elemBuf)
				if err != nil {
					r.err = err
					r.done = true
					return WordBlock{}, false, false, false
				}
				subSc := r.newSubScanner(raw)
				var ac *WordAltChunk
				for subSc.next() {
					if (subSc.kind == xmlStart || subSc.kind == xmlSelfClose) && subSc.isLocal("altChunk") {
						ac = r.parser.parseAltChunkElement(subSc, r.mainPart)
						break
					}
				}
				releaseXMLScanner(subSc)
				if ac != nil {
					return WordBlock{Kind: "altChunk", AltChunk: ac}, true, false, false
				}
				continue
			case "sectPr":
				if ev == xmlSelfClose {
					emptySc := r.newSubScanner([]byte("<w:sectPr/>"))
					spec := r.parser.parseSectPr(emptySc)
					releaseXMLScanner(emptySc)
					r.curSec = r.parser.buildSection(spec, nil, r.curSec)
					return WordBlock{}, false, false, true
				}
				if r.elemBuf.Cap() > 256*1024 {
					r.elemBuf = bytes.Buffer{}
				}
				raw, err := docxStreamCaptureClosedElementBuf(r.sc, &r.elemBuf)
				if err != nil {
					r.err = err
					r.done = true
					return WordBlock{}, false, false, false
				}
				subSc := r.newSubScanner(raw)
				for subSc.next() {
					if subSc.kind == xmlStart && subSc.isLocal("sectPr") {
						spec := r.parser.parseSectPr(subSc)
						r.curSec = r.parser.buildSection(spec, nil, r.curSec)
						break
					}
				}
				releaseXMLScanner(subSc)
				return WordBlock{}, false, false, true
			case "commentRangeStart":
				if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
					r.parser.activeComments = docxAppendUniqueInt(r.parser.activeComments, v)
				}
				if ev == xmlStart {
					r.depth++
					r.tagStack = append(r.tagStack, string(r.sc.rawName))
				}
				continue
			case "commentRangeEnd":
				if v, err := strconv.Atoi(strings.TrimSpace(r.sc.attrValue("id"))); err == nil && v >= 0 {
					r.parser.activeComments = docxRemoveInt(r.parser.activeComments, v)
				}
				if ev == xmlStart {
					r.depth++
					r.tagStack = append(r.tagStack, string(r.sc.rawName))
				}
				continue
			case "oMathPara", "oMath":
				raw, err := docxStreamCaptureClosedElement(r.sc)
				if err != nil {
					r.err = err
					r.done = true
					return WordBlock{}, false, false, false
				}
				subSc := r.newSubScanner(raw)
				var mathPara *WordParagraph
				for subSc.next() {
					if (subSc.kind == xmlStart || subSc.kind == xmlSelfClose) && (subSc.isLocal("oMathPara") || subSc.isLocal("oMath")) {
						if node := parseOMMLMath(subSc); node != nil {
							para := r.parser.emptyParagraph(nil)
							para.MathPara = &MathFormula{
								Display:    node.Kind == ommlKindMathPara,
								Align:      node.JC,
								RawXML:     bytes.Clone(raw),
								parsedRaw:  bytes.Clone(raw),
								origRawXML: bytes.Clone(raw),
								node:       node,
							}
							mathPara = para
						}
						break
					}
				}
				releaseXMLScanner(subSc)
				if mathPara != nil {
					return WordBlock{Kind: "paragraph", Paragraph: mathPara}, true, false, false
				}
				continue
			case "sdtContent", "smartTag", "customXml":
				if ev == xmlStart {
					r.depth++
					r.tagStack = append(r.tagStack, string(r.sc.rawName))
				}
				continue
			case "ins", "del", "moveTo", "moveFrom":
				if ev == xmlStart {
					revType := string(r.sc.localName())
					if r.elemBuf.Cap() > 256*1024 {
						r.elemBuf = bytes.Buffer{}
					}
					raw, err := docxStreamCaptureClosedElementBuf(r.sc, &r.elemBuf)
					if err != nil {
						r.err = err
						r.done = true
						return WordBlock{}, false, false, false
					}
					subSc := r.newSubScanner(raw)
					var blks []WordBlock
					for subSc.next() {
						if subSc.kind == xmlStart && subSc.isLocal(revType) {
							rev := docxParseRevisionAttr(subSc, revType)
							blks = r.parser.parseContainerBlocks(subSc, r.mainPart, nil)
							docxApplyBlockRevision(blks, rev)
							break
						}
					}
					releaseXMLScanner(subSc)
					if len(blks) > 0 {
						if len(blks) > 1 {
							r.pending = append(r.pending, blks[1:]...)
						}
						return blks[0], true, false, false
					}
				}
				continue
			case "sdtPr", "sdtEndPr":
				if ev == xmlStart {
					if err := docxStreamSkipClosedElement(r.sc); err != nil {
						r.err = err
						r.done = true
						return WordBlock{}, false, false, false
					}
				}
				continue
			case "AlternateContent":
				if ev == xmlStart {
					raw, err := docxStreamCaptureClosedElement(r.sc)
					if err != nil {
						r.err = err
						r.done = true
						return WordBlock{}, false, false, false
					}
					subSc := r.newSubScanner(raw)
					var blks []WordBlock
					for subSc.next() {
						if subSc.kind == xmlStart && subSc.isLocal("AlternateContent") {
							docxScanAlternateContent(subSc, func(bSc *xmlScanner) bool {
								got := r.parser.parseContainerBlocks(bSc, r.mainPart, nil)
								if len(got) > 0 {
									blks = append(blks, got...)
									return true
								}
								return false
							})
							break
						}
					}
					releaseXMLScanner(subSc)
					if len(blks) > 0 {
						if len(blks) > 1 {
							r.pending = append(r.pending, blks[1:]...)
						}
						return blks[0], true, false, false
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
					r.tagStack = append(r.tagStack, string(r.sc.rawName))
				}
				continue
			case "bookmarkEnd":
				delete(r.parser.activeBookmarks, r.sc.attrValue("id"))
				if ev == xmlStart {
					r.depth++
					r.tagStack = append(r.tagStack, string(r.sc.rawName))
				}
				continue
			default:
				if ev == xmlStart {
					if err := docxStreamSkipClosedElement(r.sc); err != nil {
						r.err = err
						r.done = true
						return WordBlock{}, false, false, false
					}
				}
			}
		case xmlEnd:
			endName := string(r.sc.rawName)
			if len(r.tagStack) == 0 || r.tagStack[len(r.tagStack)-1] != endName {
				r.err = fmt.Errorf("%w: malformed document.xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
				r.done = true
				return WordBlock{}, false, false, false
			}
			r.tagStack = r.tagStack[:len(r.tagStack)-1]
			r.depth--
		}
	}
	if r.err == nil {
		if err := r.sc.err(); err != nil {
			r.err = err
		} else if r.depth > 0 {
			r.err = io.ErrUnexpectedEOF
		}
	}
	return WordBlock{}, false, false, false
}

// Next 流式推进至下一个正文段落、表格或内容控件块，并同步追踪分节属性变更与跨段批注事件
// 返回: bool 是否成功读取到下一个正文块
func (r *WordBlockReader) Next() bool {
	return r.NextContext(context.Background())
}

// NextContext 携带上下文单遍流式推进至下一个正文段落、表格或内容控件块，并支持取消中断与尾节属性即时关联
// 入参: ctx 取消上下文，nil采用Background
// 返回: bool 是否成功读取到下一个正文块
func (r *WordBlockReader) NextContext(ctx context.Context) bool {
	if r == nil || r.closed || r.done || r.err != nil {
		return false
	}
	if r.sc == nil || r.parser == nil {
		r.err = os.ErrClosed
		r.done = true
		r.hasCur = false
		return false
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			r.err = err
			r.done = true
			return false
		}
	}
	if r.inStreamTable {
		if err := r.skipRemainingStreamTable(); err != nil {
			r.err = err
			r.done = true
			return false
		}
	}
	r.secChanged = r.pendingSecChanged
	r.pendingSecChanged = false
	var cur WordBlock
	var ok bool
	var secEnded bool
	if r.lookaheadBlock != nil {
		cur = *r.lookaheadBlock
		r.lookaheadBlock = nil
		secEnded = r.lookaheadSectChg
		r.lookaheadSectChg = false
		if r.lookaheadHasSec {
			r.curSec = r.lookaheadSec
			r.lookaheadSec = nil
			r.lookaheadHasSec = false
		}
		if r.lookaheadPendingSec {
			r.secChanged = true
			r.lookaheadPendingSec = false
		}
		if r.lookaheadStreamTb {
			r.inStreamTable = true
			r.lookaheadStreamTb = false
		}
		if r.lookaheadHasMarks {
			r.parser.activeComments = r.lookaheadComments
			if r.lookaheadBookmarks != nil {
				r.parser.activeBookmarks = r.lookaheadBookmarks
			} else if len(r.parser.activeBookmarks) > 0 {
				clear(r.parser.activeBookmarks)
			}
			r.lookaheadComments = nil
			r.lookaheadBookmarks = nil
			r.lookaheadHasMarks = false
		}
		ok = true
	} else {
		r.skippedPreSec = nil
		cur, ok, secEnded, _ = r.readNextBodyBlock(ctx)
		r.skippedPreSec = nil
		if ok && r.pendingSecChanged {
			r.secChanged = true
			r.pendingSecChanged = false
		}
	}
	if !ok {
		if r.err == nil {
			if err := r.sc.err(); err != nil {
				r.err = err
			} else if r.inBody && r.depth > 0 {
				r.err = io.ErrUnexpectedEOF
			}
		}
		r.done = true
		r.hasCur = false
		return false
	}
	if secEnded {
		r.pendingSecChanged = true
	} else {
		r.peekNextBodyBlock(ctx)
	}
	r.cur = cur
	r.hasCur = true
	return true
}

// Block 返回当前迭代到的正文段落、表格或内容控件块
// 返回: WordBlock 当前正文块
func (r *WordBlockReader) Block() WordBlock {
	if r == nil || r.closed || !r.hasCur {
		return WordBlock{}
	}
	return r.cur
}

// CurrentSection 返回流式读取最近解析到的分节属性独立深拷贝副本（含页面尺寸、边距与页眉页脚）
// 返回: *WordSection 当前分节属性独立副本指针，尚未遇到sectPr或已关闭时返回nil
func (r *WordBlockReader) CurrentSection() *WordSection {
	if r == nil || r.closed || r.curSec == nil {
		return nil
	}
	return docxCloneSection(r.curSec)
}

// SectionChanged 返回当前步是否触发了新的分节属性更新
// 返回: bool 是否刚解析到新分节属性
func (r *WordBlockReader) SectionChanged() bool {
	if r == nil || r.closed {
		return false
	}
	return r.secChanged
}

// ActiveCommentIDs 返回流式扫描当前位置仍处于开启状态的跨段落批注ID切片副本
// 返回: []int 活跃批注ID切片
func (r *WordBlockReader) ActiveCommentIDs() []int {
	if r == nil || r.closed || r.parser == nil || len(r.parser.activeComments) == 0 {
		return nil
	}
	return append([]int(nil), r.parser.activeComments...)
}

// ActiveBookmarks 返回流式扫描当前位置仍处于开启状态的跨段落书签名有序去重切片副本
// 返回: []string 活跃书签名切片
func (r *WordBlockReader) ActiveBookmarks() []string {
	if r == nil || r.closed || r.parser == nil || len(r.parser.activeBookmarks) == 0 {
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

// Styles 懒加载并返回文档样式定义切片独立深拷贝副本
// 返回: []WordStyleDef 样式定义切片
func (r *WordBlockReader) Styles() []WordStyleDef {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.stylesLoaded {
		r.stylesCache = r.parser.exportStyleDefs()
		r.stylesLoaded = true
	}
	if len(r.stylesCache) == 0 {
		return nil
	}
	out := make([]WordStyleDef, len(r.stylesCache))
	for i, st := range r.stylesCache {
		out[i] = docxCloneStyleDef(st)
	}
	return out
}

// Lists 懒加载并返回文档编号列表定义切片独立深拷贝副本
// 返回: []WordListDef 编号列表定义切片
func (r *WordBlockReader) Lists() []WordListDef {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.listsLoaded {
		r.listsCache = r.parser.exportListDefs()
		r.listsLoaded = true
	}
	if len(r.listsCache) == 0 {
		return nil
	}
	out := make([]WordListDef, len(r.listsCache))
	for i, ld := range r.listsCache {
		out[i] = docxCloneListDef(ld)
	}
	return out
}

// Theme 懒加载并返回文档主题定义只读副本
// 返回: *Theme 主题指针
func (r *WordBlockReader) Theme() *Theme {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.themeLoaded {
		if len(r.parser.themeRawXML) > 0 || r.parser.theme != nil {
			r.themeCache = publicThemeFromData(r.parser.theme)
		}
		r.themeLoaded = true
	}
	return docxCloneTheme(r.themeCache)
}

// Properties 返回文档核心、扩展与自定义元数据属性只读副本
// 返回: DocumentProperties 文档属性
func (r *WordBlockReader) Properties() DocumentProperties {
	if r == nil || r.closed || r.parser == nil {
		return DocumentProperties{}
	}
	return docxCloneDocProperties(r.parser.props)
}

// DocVars 返回文档DOCVARIABLE变量映射表只读副本
// 返回: map[string]string 文档变量映射表
func (r *WordBlockReader) DocVars() map[string]string {
	if r == nil || r.closed || r.parser == nil || len(r.parser.docVars) == 0 {
		return nil
	}
	out := make(map[string]string, len(r.parser.docVars))
	for k, v := range r.parser.docVars {
		out[k] = v
	}
	return out
}

// Protection 返回文档保护与写保护配置独立深拷贝副本
// 返回: *WordProtection 保护配置指针
func (r *WordBlockReader) Protection() *WordProtection {
	if r == nil || r.closed || r.parser == nil || r.parser.protection == nil {
		return nil
	}
	return docxCloneProtection(r.parser.protection)
}

// Comments 懒加载并返回文档全部批注条目独立深拷贝副本
// 返回: []WordComment 批注切片
func (r *WordBlockReader) Comments() []WordComment {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.commentsLoaded {
		r.commentsCache = r.parser.loadComments()
		r.commentsLoaded = true
	}
	if len(r.commentsCache) == 0 {
		return nil
	}
	out := make([]WordComment, len(r.commentsCache))
	for i, c := range r.commentsCache {
		out[i] = docxCloneComment(c)
	}
	return out
}

// Footnotes 懒加载并返回文档全部脚注条目独立深拷贝副本
// 返回: []WordNote 脚注切片
func (r *WordBlockReader) Footnotes() []WordNote {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.footnotesLoaded {
		r.footnotesCache = r.parser.loadFootnotes()
		r.footnotesLoaded = true
	}
	return docxStreamCloneNotes(r.footnotesCache)
}

// Endnotes 懒加载并返回文档全部尾注条目独立深拷贝副本
// 返回: []WordNote 尾注切片
func (r *WordBlockReader) Endnotes() []WordNote {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.endnotesLoaded {
		r.endnotesCache = r.parser.loadEndnotes()
		r.endnotesLoaded = true
	}
	return docxStreamCloneNotes(r.endnotesCache)
}

// Bookmarks 返回单遍流式扫描迄今收集到的文档书签表只读副本
// 返回: []WordBookmark 书签切片
func (r *WordBlockReader) Bookmarks() []WordBookmark {
	if r == nil || r.closed || r.parser == nil || len(r.parser.bookmarks) == 0 {
		return nil
	}
	return append([]WordBookmark(nil), r.parser.bookmarks...)
}

// PageBackground 返回document.xml解析到的页面背景画刷只读副本
// 返回: *ScenePaint 页面背景填充画刷，未设置返回nil
func (r *WordBlockReader) PageBackground() *ScenePaint {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if r.parser.pageBgFill != nil {
		return cloneScenePaintPtr(r.parser.pageBgFill)
	}
	if r.parser.pageBg != nil {
		bg := SolidScenePaint(*r.parser.pageBg)
		return &bg
	}
	return nil
}

// MathProperties 返回word/settings.xml解析到的文档级数学公式属性只读副本
// 返回: *WordMathProperties 数学公式属性指针，未设置返回nil
func (r *WordBlockReader) MathProperties() *WordMathProperties {
	if r == nil || r.closed || r.parser == nil || r.parser.mathProps == nil {
		return nil
	}
	cp := *r.parser.mathProps
	return &cp
}

// EmbeddedFonts 懒加载并返回word/fontTable.xml中的全部内嵌字体资源只读副本
// 返回: []WordEmbeddedFont 内嵌字体切片
func (r *WordBlockReader) EmbeddedFonts() []WordEmbeddedFont {
	if r == nil || r.closed || r.parser == nil {
		return nil
	}
	if !r.fontsLoaded {
		r.parser.loadFontTable()
		if len(r.parser.embeddedFonts) > 0 {
			r.fontsCache = make([]WordEmbeddedFont, len(r.parser.embeddedFonts))
			for i, ef := range r.parser.embeddedFonts {
				r.fontsCache[i] = WordEmbeddedFont{
					Family: ef.family,
					Style:  ef.style,
					Data:   bytes.Clone(ef.data),
					GUID:   ef.guid,
				}
			}
		}
		r.fontsLoaded = true
	}
	if len(r.fontsCache) == 0 {
		return nil
	}
	out := make([]WordEmbeddedFont, len(r.fontsCache))
	for i, ef := range r.fontsCache {
		out[i] = WordEmbeddedFont{
			Family: ef.Family,
			Style:  ef.Style,
			Data:   bytes.Clone(ef.Data),
			GUID:   ef.GUID,
		}
	}
	return out
}

// CustomXML 懒加载并返回文档自定义XML部件切片独立深拷贝副本
// 返回: []CustomXMLPart 自定义XML部件切片
func (r *WordBlockReader) CustomXML() []CustomXMLPart {
	if r == nil || r.closed || r.parser == nil || r.parser.pkg == nil {
		return nil
	}
	if !r.customXMLLoaded {
		if parts, err := r.parser.pkg.customXMLParts(); err == nil {
			r.customXMLCache = parts
		}
		r.customXMLLoaded = true
	}
	return docxStreamCloneCustomXML(r.customXMLCache)
}

// Err 返回流式读取期间遇到的首个底层IO或XML错误
// 返回: error 首个底层IO或XML解析错误
func (r *WordBlockReader) Err() error {
	if r == nil {
		return nil
	}
	return r.err
}

// Close 关闭底层document.xml流、释放源Reader读引用并清空全部当前块与缓存状态以释放资源
// 返回: error 关闭流错误
func (r *WordBlockReader) Close() error {
	if r == nil || r.closed {
		return nil
	}
	rc := r.rc
	savedErr := r.err
	src := r.src
	held := r.readerHeld
	*r = WordBlockReader{
		done:   true,
		closed: true,
		err:    savedErr,
	}
	var closeErr error
	if rc != nil {
		closeErr = rc.Close()
	}
	if held && src != nil {
		src.releaseRead()
	}
	return closeErr
}

// ExecuteMailMergeStream 以常数内存流式执行多记录邮件合并并将结果DOCX直接写出至目标输出流
// 入参: w 目标输出流, records 记录切片, mergeOpts 邮件合并选项, writeOpts 可选写出选项
// 返回: int64 写入字节总数, error 合并或写出错误
func (d *WordDocument) ExecuteMailMergeStream(w io.Writer, records []map[string]any, mergeOpts WordMailMergeOptions, writeOpts ...WriteOption) (int64, error) {
	return d.ExecuteMailMergeStreamContext(context.Background(), w, records, mergeOpts, writeOpts...)
}

// ExecuteMailMergeStreamContext 以常数内存流式执行多记录邮件合并并将结果DOCX直接写出至目标输出流
// 入参: ctx 取消上下文，nil采用Background, w 目标输出流, records 记录切片, mergeOpts 邮件合并选项, writeOpts 可选写出选项
// 返回: int64 写入字节总数, error 合并或写出错误
func (d *WordDocument) ExecuteMailMergeStreamContext(ctx context.Context, w io.Writer, records []map[string]any, mergeOpts WordMailMergeOptions, writeOpts ...WriteOption) (int64, error) {
	idx := 0
	return d.ExecuteMailMergeStreamFuncContext(ctx, w, func() (map[string]any, bool, error) {
		if idx >= len(records) {
			return nil, false, nil
		}
		rec := records[idx]
		idx++
		return rec, true, nil
	}, mergeOpts, writeOpts...)
}

// ExecuteMailMergeStreamFunc 按迭代器拉取数据记录以常数内存流式执行邮件合并并直接写出标准DOCX
// 入参: w 目标输出流, next 记录迭代回调（返回record, ok, err）, mergeOpts 邮件合并选项, writeOpts 可选写出选项
// 返回: int64 写入字节总数, error 合并或写出错误
func (d *WordDocument) ExecuteMailMergeStreamFunc(w io.Writer, next func() (map[string]any, bool, error), mergeOpts WordMailMergeOptions, writeOpts ...WriteOption) (int64, error) {
	return d.ExecuteMailMergeStreamFuncContext(context.Background(), w, next, mergeOpts, writeOpts...)
}

// ExecuteMailMergeStreamFuncContext 按迭代器拉取数据记录以常数内存流式执行邮件合并并直接写出标准DOCX
// 入参: ctx 取消上下文，nil采用Background, w 目标输出流, next 记录迭代回调（返回record, ok, err）, mergeOpts 邮件合并选项, writeOpts 可选写出选项
// 返回: int64 写入字节总数, error 合并或写出错误
func (d *WordDocument) ExecuteMailMergeStreamFuncContext(ctx context.Context, w io.Writer, next func() (map[string]any, bool, error), mergeOpts WordMailMergeOptions, writeOpts ...WriteOption) (int64, error) {
	if d == nil || w == nil || next == nil {
		return 0, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	allWriteOpts := writeOpts
	if !d.Properties.isZero() {
		allWriteOpts = make([]WriteOption, 0, len(writeOpts)+1)
		allWriteOpts = append(allWriteOpts, WithProperties(d.Properties))
		allWriteOpts = append(allWriteOpts, writeOpts...)
	}
	sw, err := NewWordStreamWriter(w, allWriteOpts...)
	if err != nil {
		return 0, err
	}
	if len(d.Styles) > 0 {
		if err := sw.SetStyles(d.Styles); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if len(d.Lists) > 0 {
		if err := sw.SetLists(d.Lists); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.Theme != nil {
		if err := sw.SetTheme(d.Theme); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.DocDefaults != nil {
		if err := sw.SetDocDefaults(d.DocDefaults); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.LatentStyles != nil {
		if err := sw.SetLatentStyles(d.LatentStyles); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if len(d.DocVars) > 0 {
		if err := sw.SetDocVars(d.DocVars); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.PageBackground != nil {
		if err := sw.SetPageBackground(d.PageBackground); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.FootnoteProperties != nil {
		if err := sw.SetFootnoteProperties(d.FootnoteProperties); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.EndnoteProperties != nil {
		if err := sw.SetEndnoteProperties(d.EndnoteProperties); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if len(d.FootnoteSeparator) > 0 || len(d.FootnoteContinuationSeparator) > 0 || len(d.FootnoteContinuationNotice) > 0 {
		if err := sw.SetFootnoteSeparators(d.FootnoteSeparator, d.FootnoteContinuationSeparator, d.FootnoteContinuationNotice); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if len(d.EndnoteSeparator) > 0 || len(d.EndnoteContinuationSeparator) > 0 || len(d.EndnoteContinuationNotice) > 0 {
		if err := sw.SetEndnoteSeparators(d.EndnoteSeparator, d.EndnoteContinuationSeparator, d.EndnoteContinuationNotice); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.MathProperties != nil {
		if err := sw.SetMathProperties(d.MathProperties); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.NoLineBreaksBefore != "" || d.NoLineBreaksAfter != "" {
		if err := sw.SetLineBreakRules(d.NoLineBreaksBefore, d.NoLineBreaksAfter); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if d.DefaultTabStop > 0 {
		if err := sw.SetDefaultTabStop(d.DefaultTabStop); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	if len(d.People) > 0 && sw.st != nil {
		sw.st.people = append([]WordPerson(nil), d.People...)
	}
	for _, ef := range d.EmbeddedFonts {
		if err := sw.AddEmbeddedFont(ef); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	for _, cx := range d.CustomXML {
		if err := sw.AddCustomXML(cx); err != nil {
			sw.Abort()
			return 0, err
		}
	}
	nextFN := sw.tplMaxFootnoteID
	nextEN := sw.tplMaxEndnoteID
	nextCmt := sw.tplMaxCommentID
	usedParaIDs := make(map[string]bool)
	usedDurableIDs := make(map[string]bool)
	nextParaSeq := uint32(0x20000001)
	nextDurableSeq := uint32(0x20000001)
	usedBMs := make(map[string]bool)
	registerMergedAux := func(doc *WordDocument) {
		if doc == nil {
			return
		}
		fnMap := make(map[int]int, len(doc.Footnotes))
		for i := range doc.Footnotes {
			oldID := doc.Footnotes[i].ID
			nextFN++
			doc.Footnotes[i].ID = nextFN
			if oldID > 0 {
				fnMap[oldID] = nextFN
			}
		}
		enMap := make(map[int]int, len(doc.Endnotes))
		for i := range doc.Endnotes {
			oldID := doc.Endnotes[i].ID
			nextEN++
			doc.Endnotes[i].ID = nextEN
			if oldID > 0 {
				enMap[oldID] = nextEN
			}
		}
		cmtMap := make(map[int]int, len(doc.Comments))
		paraIDMap := make(map[string]string, len(doc.Comments))
		for i := range doc.Comments {
			oldID := doc.Comments[i].ID
			nextCmt++
			doc.Comments[i].ID = nextCmt
			if oldID >= 0 {
				cmtMap[oldID] = nextCmt
			}
			oldPID := strings.ToUpper(strings.TrimSpace(doc.Comments[i].ParaID))
			if oldPID != "" && usedParaIDs[oldPID] {
				for {
					cand := docxFormatParaID(nextParaSeq)
					nextParaSeq++
					if nextParaSeq == 0 {
						nextParaSeq = 1
					}
					if !usedParaIDs[cand] {
						usedParaIDs[cand] = true
						paraIDMap[oldPID] = cand
						doc.Comments[i].ParaID = cand
						break
					}
				}
			} else if oldPID != "" {
				usedParaIDs[oldPID] = true
			}
			if did, ok := docxNormalizeValidDurableID(doc.Comments[i].DurableID); ok {
				if usedDurableIDs[did] {
					for {
						cand := docxFormatHexUpper(uint64(nextDurableSeq), 8)
						nextDurableSeq++
						if !usedDurableIDs[cand] {
							usedDurableIDs[cand] = true
							doc.Comments[i].DurableID = cand
							break
						}
					}
				} else {
					usedDurableIDs[did] = true
					doc.Comments[i].DurableID = did
				}
			}
		}
		for i := range doc.Comments {
			pp := strings.ToUpper(strings.TrimSpace(doc.Comments[i].ParentParaID))
			if np, ok := paraIDMap[pp]; ok {
				doc.Comments[i].ParentParaID = np
			}
		}
		otherBMs := make(map[string]bool, len(doc.Bookmarks))
		docxCollectDocumentBookmarks(doc, otherBMs)
		bmMap := make(map[string]string)
		for nm := range otherBMs {
			if usedBMs[nm] {
				for k := 2; ; k++ {
					cand := nm + "_" + strconv.Itoa(k)
					if !usedBMs[cand] && !otherBMs[cand] {
						usedBMs[cand] = true
						bmMap[nm] = cand
						break
					}
				}
			} else {
				usedBMs[nm] = true
			}
		}
		if len(fnMap) > 0 || len(enMap) > 0 || len(cmtMap) > 0 || len(bmMap) > 0 {
			seenHF := make(map[*WordHeaderFooter]bool)
			for _, sec := range doc.Sections {
				if sec == nil {
					continue
				}
				docxRemapBlocksIDs(sec.Blocks, nil, cmtMap, fnMap, enMap, bmMap)
				for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
					if hf != nil && !seenHF[hf] {
						seenHF[hf] = true
						docxRemapBlocksIDs(hf.Blocks, nil, cmtMap, fnMap, enMap, bmMap)
					}
				}
			}
			for i := range doc.Footnotes {
				docxRemapBlocksIDs(doc.Footnotes[i].Blocks, nil, cmtMap, fnMap, enMap, bmMap)
			}
			for i := range doc.Endnotes {
				docxRemapBlocksIDs(doc.Endnotes[i].Blocks, nil, cmtMap, fnMap, enMap, bmMap)
			}
			for i := range doc.Comments {
				docxRemapBlocksIDs(doc.Comments[i].Blocks, nil, cmtMap, fnMap, enMap, bmMap)
			}
		}
		for _, fn := range doc.Footnotes {
			sw.collectBlocksRunes(fn.Blocks)
			sw.footnotes = append(sw.footnotes, WordNote{ID: fn.ID, Blocks: docxCloneBlocks(fn.Blocks)})
		}
		for _, en := range doc.Endnotes {
			sw.collectBlocksRunes(en.Blocks)
			sw.endnotes = append(sw.endnotes, WordNote{ID: en.ID, Blocks: docxCloneBlocks(en.Blocks)})
		}
		for _, c := range doc.Comments {
			sw.collectBlocksRunes(c.Blocks)
			sw.comments = append(sw.comments, docxCloneComment(c))
		}
	}
	firstSectionWritten := false
	recordCount := 0
	for {
		if err := ctx.Err(); err != nil {
			sw.Abort()
			return 0, err
		}
		rec, ok, rerr := next()
		if rerr != nil {
			sw.Abort()
			return 0, rerr
		}
		if !ok {
			break
		}
		recordCount++
		merged, merr := d.executeMailMergeWithRegionsContext(ctx, rec, recordCount, recordCount, mergeOpts)
		if merr != nil {
			sw.Abort()
			return 0, merr
		}
		registerMergedAux(merged)
		for si, sec := range merged.Sections {
			if sec == nil {
				continue
			}
			secCopy := docxCloneSection(sec)
			secCopy.Blocks = nil
			if !firstSectionWritten {
				if err := sw.SetPageSetup(*secCopy); err != nil {
					sw.Abort()
					return 0, err
				}
				firstSectionWritten = true
			} else {
				if si == 0 && recordCount > 1 {
					unlink := false
					secCopy.LinkToPrevious = &unlink
					if secCopy.Header == nil {
						secCopy.headerUnlinked = true
					}
					if secCopy.Footer == nil {
						secCopy.footerUnlinked = true
					}
					if secCopy.FirstHeader == nil {
						secCopy.firstHeaderUnlinked = true
					}
					if secCopy.FirstFooter == nil {
						secCopy.firstFooterUnlinked = true
					}
					if secCopy.EvenHeader == nil {
						secCopy.evenHeaderUnlinked = true
					}
					if secCopy.EvenFooter == nil {
						secCopy.evenFooterUnlinked = true
					}
				}
				if secCopy.SectionType == "" || (si == 0 && strings.EqualFold(secCopy.SectionType, "continuous")) {
					secCopy.SectionType = "nextPage"
				}
				if err := sw.WriteSectionBreak(*secCopy); err != nil {
					sw.Abort()
					return 0, err
				}
			}
			for _, blk := range sec.Blocks {
				if err := sw.WriteBlock(blk); err != nil {
					sw.Abort()
					return 0, err
				}
			}
		}
	}
	if recordCount == 0 && len(d.Sections) > 0 {
		emptyDoc := docxCloneDocument(d)
		registerMergedAux(emptyDoc)
		for _, sec := range emptyDoc.Sections {
			if sec == nil {
				continue
			}
			secCopy := docxCloneSection(sec)
			secCopy.Blocks = nil
			if !firstSectionWritten {
				if err := sw.SetPageSetup(*secCopy); err != nil {
					sw.Abort()
					return 0, err
				}
				firstSectionWritten = true
			} else {
				if secCopy.SectionType == "" {
					secCopy.SectionType = "nextPage"
				}
				if err := sw.WriteSectionBreak(*secCopy); err != nil {
					sw.Abort()
					return 0, err
				}
			}
			for _, blk := range sec.Blocks {
				if err := sw.WriteBlock(blk); err != nil {
					sw.Abort()
					return 0, err
				}
			}
		}
	}
	if err := sw.CloseContext(ctx); err != nil {
		return 0, err
	}
	return sw.BytesWritten(), nil
}
