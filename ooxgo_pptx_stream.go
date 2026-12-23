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
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
)

// pptxOPCStreamAdapter 将流式opcStreamWriter适配为pptxOPCSink
type pptxOPCStreamAdapter struct {
	sw *opcStreamWriter
}

// PresentationStreamWriter 提供逐页即时压缩落盘的O(1)常数内存PPTX流式写出器
type PresentationStreamWriter struct {
	cfg                  writeConfig
	sink                 *ooxmlStreamSink
	sw                   *opcStreamWriter
	ctx                  *pptxWriteContext
	width                float64
	height               float64
	sizeType             string
	notesWidth           float64
	notesHeight          float64
	firstSlideNum        int
	theme                *Theme
	masters              []*SlideMaster
	layoutTargets        map[*SlideLayout]string
	notesMaster          *NotesMaster
	handoutMaster        *HandoutMaster
	presProps            *PresentationProperties
	viewProps            *ViewProperties
	tableStyles          []TableStyleDef
	defaultTableStyleID  string
	sections             []SlideSection
	customShows          []CustomShow
	embeddedFonts        []PresentationEmbeddedFont
	protection           *PresentationProtection
	slideCount           int
	slideRelIDs          []string
	tplMode              bool
	tplPkg               *opcPackage
	tplPresPath          string
	tplPresCT            string
	tplOrigPresXML       []byte
	tplNextSlideNum      int
	tplNextNotesNum      int
	tplNextPresRID       int
	tplNextSlideID       int64
	tplDefaultLayout     string
	tplLayoutByName      map[string]string
	tplAddedSlides       []pptxPresSlideEntry
	tplLegacyAuthorsPath string
	tplModernAuthorsPath string
	bytesWritten         int64
	closed               bool
	stickyErr            error
}

// NewPresentationStreamWriter 创建支持明文零拷贝与流式AES/Standard加密的PPTX流式写出器
// 入参: w 底层输出流, opts 可选写出配置项
// 返回: *PresentationStreamWriter 流式写出器实例, error 参数或初始化错误
func NewPresentationStreamWriter(w io.Writer, opts ...WriteOption) (*PresentationStreamWriter, error) {
	if w == nil {
		return nil, fmt.Errorf("%w: nil writer", ErrNilArgument)
	}
	cfg := applyWriteOptions(opts)
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return nil, err
	}
	sw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		sw.setCompressionLevel(cfg.compressionLevel)
	}
	return &PresentationStreamWriter{
		cfg:           cfg,
		sink:          sink,
		sw:            sw,
		ctx:           newPPTXWriteContext(&pptxOPCStreamAdapter{sw: sw}),
		width:         pptxDefaultWidthPt,
		height:        pptxDefaultHeightPt,
		notesWidth:    pptxDefaultNotesWidthPt,
		notesHeight:   pptxDefaultNotesHeightPt,
		firstSlideNum: 1,
	}, nil
}

// NewPresentationStreamWriterFromReader 以已打开的PPTX模板Reader为底本创建模板增量流式写出器，零解压保留原母版、版式、主题、已有幻灯片与媒体并以常数内存流式追加新幻灯片
// 入参: w 目标输出流, src 已打开的模板PPTX读取器（须在Close前保持打开）, opts 可选写出配置项
// 返回: *PresentationStreamWriter 模板流式写出器实例, error 参数、格式或初始化错误
func NewPresentationStreamWriterFromReader(w io.Writer, src *Reader, opts ...WriteOption) (*PresentationStreamWriter, error) {
	if w == nil || src == nil {
		return nil, fmt.Errorf("%w: writer or reader", ErrNilArgument)
	}
	if src.isClosed() {
		return nil, os.ErrClosed
	}
	prov, ok := src.provider.(*pptxProvider)
	if !ok || prov == nil || prov.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	presPath := cleanOPCPartPath(prov.presPath)
	if presPath == "" {
		presPath = "ppt/presentation.xml"
	}
	origPresXML, err := prov.pkg.readPart(presPath)
	if err != nil {
		return nil, err
	}
	presCT := prov.pkg.contentType(presPath)
	if presCT == "" {
		presCT = ctPPTMain
	}
	cfg := applyWriteOptions(opts)
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return nil, err
	}
	sw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		sw.setCompressionLevel(cfg.compressionLevel)
	}
	wctx := newPPTXWriteContext(&pptxOPCStreamAdapter{sw: sw})
	pptxSeedWriteContextFromPkg(wctx, prov.pkg)
	origLegacyAuthors, origModernAuthors := pptxSeedCommentAuthorsFromPkg(wctx, prov.pkg, presPath)
	pool := newOPCMediaPool("ppt/media/")
	pool.warmFromPackage(prov.pkg)
	wctx.mediaPool = pool
	if prov.notesMasterPath != "" {
		wctx.notesMasterTarget = cleanOPCPartPath(prov.notesMasterPath)
	}
	nextSlideNum := 1
	nextNotesNum := 1
	nextPresRID := 1
	var nextSlideID int64 = 256
	layoutByName := make(map[string]string)
	var layoutParts []string
	extractTrailingNum := func(base, prefix string) int {
		if !strings.HasPrefix(base, prefix) {
			return 0
		}
		n, nerr := strconv.Atoi(base[len(prefix):])
		if nerr != nil || n <= 0 {
			return 0
		}
		return n
	}
	for _, p := range prov.pkg.listParts() {
		cleanP := cleanOPCPartPath(p)
		low := strings.ToLower(cleanP)
		base := strings.TrimSuffix(path.Base(low), path.Ext(low))
		switch {
		case strings.HasPrefix(low, "ppt/slides/slide") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "slide"); n >= nextSlideNum {
				nextSlideNum = n + 1
			}
		case strings.HasPrefix(low, "ppt/notesslides/notesslide") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "notesslide"); n >= nextNotesNum {
				nextNotesNum = n + 1
			}
		case strings.HasPrefix(low, "ppt/slidelayouts/") && strings.HasSuffix(low, ".xml"):
			layoutParts = append(layoutParts, cleanP)
		}
	}
	sort.Strings(layoutParts)
	defaultLayout := "../slideLayouts/slideLayout1.xml"
	for i, lp := range layoutParts {
		relTgt := "../" + strings.TrimPrefix(lp, "ppt/")
		if i == 0 {
			defaultLayout = relTgt
		}
		if raw, rerr := prov.pkg.readPart(lp); rerr == nil && len(raw) > 0 {
			sc := newXMLScanner(raw)
			for sc.next() {
				if sc.kind != xmlStart && sc.kind != xmlSelfClose {
					continue
				}
				if sc.isLocal("sldLayout") {
					if tp := strings.ToLower(strings.TrimSpace(sc.attrValue("type"))); tp != "" {
						if _, exists := layoutByName[tp]; !exists {
							layoutByName[tp] = relTgt
						}
					}
				} else if sc.isLocal("cSld") {
					if nm := strings.ToLower(strings.TrimSpace(sc.attrValue("name"))); nm != "" {
						if _, exists := layoutByName[nm]; !exists {
							layoutByName[nm] = relTgt
						}
					}
					break
				}
			}
		}
	}
	if presRels, rerr := prov.pkg.relsFor(presPath); rerr == nil {
		for rid := range presRels {
			if strings.HasPrefix(rid, "rId") {
				if n, nerr := strconv.Atoi(rid[3:]); nerr == nil && n >= nextPresRID {
					nextPresRID = n + 1
				}
			}
		}
	}
	for _, sid := range prov.slideIDs {
		if sid >= nextSlideID {
			nextSlideID = sid + 1
		}
	}
	psc := newXMLScanner(origPresXML)
	for psc.next() {
		if (psc.kind == xmlStart || psc.kind == xmlSelfClose) && psc.isLocal("sldId") {
			if sid, ok := parseIntBytes(attrOrEmpty(psc, "id")); ok && sid >= nextSlideID {
				nextSlideID = sid + 1
			}
		}
	}
	wPt := prov.width
	if wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := prov.height
	if hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	nwPt := prov.notesWidth
	if nwPt <= 0 {
		nwPt = pptxDefaultNotesWidthPt
	}
	nhPt := prov.notesHeight
	if nhPt <= 0 {
		nhPt = pptxDefaultNotesHeightPt
	}
	firstNum := prov.firstSlideNum
	if firstNum <= 0 {
		firstNum = 1
	}
	return &PresentationStreamWriter{
		cfg:                  cfg,
		sink:                 sink,
		sw:                   sw,
		ctx:                  wctx,
		width:                wPt,
		height:               hPt,
		sizeType:             prov.slideSizeType,
		notesWidth:           nwPt,
		notesHeight:          nhPt,
		firstSlideNum:        firstNum,
		tplMode:              true,
		tplPkg:               prov.pkg,
		tplPresPath:          presPath,
		tplPresCT:            presCT,
		tplOrigPresXML:       origPresXML,
		tplNextSlideNum:      nextSlideNum,
		tplNextNotesNum:      nextNotesNum,
		tplNextPresRID:       nextPresRID,
		tplNextSlideID:       nextSlideID,
		tplDefaultLayout:     defaultLayout,
		tplLayoutByName:      layoutByName,
		tplLegacyAuthorsPath: origLegacyAuthors,
		tplModernAuthorsPath: origModernAuthors,
	}, nil
}

// pptxStreamDetectPresPrefix 检测presentation.xml根元素的PresentationML命名空间前缀（如"p:"或默认无前缀""）
// 入参: raw presentation.xml原始字节
// 返回: string 前缀字符串（含冒号或空串）
func pptxStreamDetectPresPrefix(raw []byte) string {
	pos := 0
	for pos < len(raw) {
		lt := bytes.IndexByte(raw[pos:], '<')
		if lt < 0 {
			break
		}
		start := pos + lt
		gt := docxStreamFindTagEnd(raw, start)
		if gt < 0 {
			break
		}
		tag := raw[start : gt+1]
		local, isEnd, _ := docxStreamTagLocalName(tag)
		pos = gt + 1
		if local == "" || isEnd {
			continue
		}
		if local == "presentation" {
			i := 1
			for i < len(tag)-1 && (tag[i] == ' ' || tag[i] == '\t' || tag[i] == '\r' || tag[i] == '\n') {
				i++
			}
			ns := i
			for i < len(tag)-1 && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
				i++
			}
			name := string(tag[ns:i])
			if colon := strings.IndexByte(name, ':'); colon >= 0 {
				return name[:colon+1]
			}
			return ""
		}
		break
	}
	return "p:"
}

// pptxStreamExpandSelfClosingChild 展开presentation.xml根下指定本地名的自闭合子元素（如<p:sldIdLst/>）为成对标签
// 入参: raw presentation.xml字节, targetLocal 目标子元素本地名
// 返回: []byte 展开后的字节切片
func pptxStreamExpandSelfClosingChild(raw []byte, targetLocal string) []byte {
	depth := 0
	pos := 0
	for pos < len(raw) {
		lt := bytes.IndexByte(raw[pos:], '<')
		if lt < 0 {
			break
		}
		start := pos + lt
		gt := docxStreamFindTagEnd(raw, start)
		if gt < 0 {
			break
		}
		tag := raw[start : gt+1]
		local, isEnd, isSelf := docxStreamTagLocalName(tag)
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
		if depth == 1 && local == targetLocal && isSelf && len(tag) >= 4 {
			i := 1
			for i < len(tag)-1 && (tag[i] == ' ' || tag[i] == '\t' || tag[i] == '\r' || tag[i] == '\n') {
				i++
			}
			ns := i
			for i < len(tag)-1 && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
				i++
			}
			fullName := tag[ns:i]
			out := make([]byte, 0, len(raw)+len(fullName)+4)
			out = append(out, raw[:gt-1]...)
			out = append(out, '>')
			out = append(out, "</"...)
			out = append(out, fullName...)
			out = append(out, '>')
			out = append(out, raw[gt+1:]...)
			return out
		}
		if !isSelf {
			depth++
		}
	}
	return raw
}

// pptxStreamFindInsertOffset 按CT_Presentation Schema顺序查找应插在哪些后续兄弟元素之前的字节偏移
// 入参: raw presentation.xml字节, afterLocals 合法后续兄弟元素本地名列表
// 返回: int 首个匹配后续元素或</presentation>的偏移，未找到返回-1
func pptxStreamFindInsertOffset(raw []byte, afterLocals []string) int {
	want := make(map[string]bool, len(afterLocals))
	for _, s := range afterLocals {
		want[s] = true
	}
	depth := 0
	pos := 0
	for pos < len(raw) {
		lt := bytes.IndexByte(raw[pos:], '<')
		if lt < 0 {
			break
		}
		start := pos + lt
		gt := docxStreamFindTagEnd(raw, start)
		if gt < 0 {
			break
		}
		local, isEnd, isSelf := docxStreamTagLocalName(raw[start : gt+1])
		pos = gt + 1
		if local == "" {
			continue
		}
		if isEnd {
			if depth == 1 && local == "presentation" {
				return start
			}
			if depth > 0 {
				depth--
			}
			continue
		}
		if depth == 1 && want[local] {
			return start
		}
		if !isSelf {
			depth++
		}
	}
	return docxStreamFindClosingTag(raw, "presentation")
}

// pptxStreamAdaptPrefix 将带p:前缀的PresentationML XML片段转换为目标前缀（如默认无前缀命名空间）
// 入参: xmlBytes 带p:前缀的XML片段, pfx 目标前缀（含冒号或空串）
// 返回: []byte 前缀适配后的XML片段
func pptxStreamAdaptPrefix(xmlBytes []byte, pfx string) []byte {
	if pfx == "p:" {
		return xmlBytes
	}
	out := bytes.ReplaceAll(xmlBytes, []byte("<p:"), []byte("<"+pfx))
	return bytes.ReplaceAll(out, []byte("</p:"), []byte("</"+pfx))
}

// pptxStreamPatchTemplatePresXML 将流式追加的幻灯片与新增内嵌字体按CT_Presentation Schema顺序无损合入模板presentation.xml
// 入参: origXML 模板原始presentation.xml字节, addedSlides 追加的幻灯片ID与关系ID切片, embFontXML 可选新增<p:embeddedFontLst>XML片段
// 返回: []byte 修补后的presentation.xml字节切片
func pptxStreamPatchTemplatePresXML(origXML []byte, addedSlides []pptxPresSlideEntry, embFontXML []byte) []byte {
	out := docxStreamExpandSelfClosingRoot(origXML, "presentation")
	pfx := pptxStreamDetectPresPrefix(out)
	if len(addedSlides) > 0 {
		out = pptxStreamExpandSelfClosingChild(out, "sldIdLst")
		var addBuf []byte
		for _, ent := range addedSlides {
			addBuf = append(addBuf, '<')
			addBuf = append(addBuf, pfx...)
			addBuf = append(addBuf, `sldId id="`...)
			addBuf = strconv.AppendInt(addBuf, ent.id, 10)
			addBuf = append(addBuf, `" r:id="`...)
			addBuf = appendXMLEscaped(addBuf, ent.rid)
			addBuf = append(addBuf, `"/>`...)
		}
		if idx := docxStreamFindClosingTag(out, "sldIdLst"); idx >= 0 {
			next := make([]byte, 0, len(out)+len(addBuf))
			next = append(next, out[:idx]...)
			next = append(next, addBuf...)
			next = append(next, out[idx:]...)
			out = next
		} else if ins := pptxStreamFindInsertOffset(out, []string{"sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst", "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst"}); ins >= 0 {
			block := make([]byte, 0, len(addBuf)+len(pfx)*2+24)
			block = append(block, '<')
			block = append(block, pfx...)
			block = append(block, `sldIdLst>`...)
			block = append(block, addBuf...)
			block = append(block, "</"...)
			block = append(block, pfx...)
			block = append(block, `sldIdLst>`...)
			next := make([]byte, 0, len(out)+len(block))
			next = append(next, out[:ins]...)
			next = append(next, block...)
			next = append(next, out[ins:]...)
			out = next
		}
	}
	if len(embFontXML) > 0 {
		out = pptxStreamExpandSelfClosingChild(out, "embeddedFontLst")
		adapted := pptxStreamAdaptPrefix(embFontXML, pfx)
		if idx := docxStreamFindClosingTag(out, "embeddedFontLst"); idx >= 0 {
			openTag := []byte("<" + pfx + "embeddedFontLst>")
			closeTag := []byte("</" + pfx + "embeddedFontLst>")
			inner := bytes.TrimPrefix(adapted, openTag)
			inner = bytes.TrimSuffix(inner, closeTag)
			next := make([]byte, 0, len(out)+len(inner))
			next = append(next, out[:idx]...)
			next = append(next, inner...)
			next = append(next, out[idx:]...)
			out = next
		} else if ins := pptxStreamFindInsertOffset(out, []string{"custShowLst", "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst"}); ins >= 0 {
			next := make([]byte, 0, len(out)+len(adapted))
			next = append(next, out[:ins]...)
			next = append(next, adapted...)
			next = append(next, out[ins:]...)
			out = next
		}
	}
	return out
}

// pptxStreamResolveLayoutTarget 根据当前注册的多母版版式列表与原始指针映射表解析指定幻灯片对应的相对版式目标路径
// 入参: masters 已注册母版列表, layoutTargets 原版式指针至目标路径映射表, layoutRef 目标版式指针, layoutName 目标版式名称或类型
// 返回: string 相对slide部件的版式路径
func pptxStreamResolveLayoutTarget(masters []*SlideMaster, layoutTargets map[*SlideLayout]string, layoutRef *SlideLayout, layoutName string) string {
	if layoutRef != nil && len(layoutTargets) > 0 {
		if target, ok := layoutTargets[layoutRef]; ok && target != "" {
			return target
		}
	}
	if len(masters) == 0 {
		return "../slideLayouts/slideLayout1.xml"
	}
	layoutSeq := 0
	firstTarget := "../slideLayouts/slideLayout1.xml"
	byName := ""
	byType := ""
	for _, m := range masters {
		if m == nil {
			continue
		}
		layouts := m.Layouts
		if len(layouts) == 0 {
			layouts = []*SlideLayout{{Name: "Blank", Type: "blank"}}
		}
		for _, ly := range layouts {
			if ly == nil {
				continue
			}
			layoutSeq++
			target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
			if layoutSeq == 1 {
				firstTarget = target
			}
			if layoutRef != nil && ly == layoutRef {
				return target
			}
			if layoutName != "" {
				if ly.Name == layoutName {
					return target
				}
				if byName == "" && strings.EqualFold(ly.Name, layoutName) {
					byName = target
				}
				if byType == "" && strings.EqualFold(ly.Type, layoutName) {
					byType = target
				}
			}
		}
	}
	if byName != "" {
		return byName
	}
	if byType != "" {
		return byType
	}
	return firstTarget
}

// addPart 将部件字节流式写入底层opcStreamWriter
// 入参: name 部件路径, contentType 内容类型, data 部件字节数据
// 返回: error 写入错误
func (a *pptxOPCStreamAdapter) addPart(name, contentType string, data []byte) error {
	return a.sw.AddPart(name, contentType, data)
}

// setDefaultContentType 向流式opcStreamWriter注册扩展名默认内容类型
// 入参: ext 文件扩展名, ct 默认内容类型
func (a *pptxOPCStreamAdapter) setDefaultContentType(ext, ct string) {
	a.sw.SetDefaultContentType(ext, ct)
}

// addRootRel 向流式opcStreamWriter添加根级包关系
// 入参: id 关系ID, relType 关系类型URI, target 目标部件路径
func (a *pptxOPCStreamAdapter) addRootRel(id, relType, target string) {
	a.sw.AddRootRel(id, relType, target)
}

// addPartRel 向流式opcStreamWriter添加带可选TargetMode的部件局部关系
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或URI, targetMode 目标模式
func (a *pptxOPCStreamAdapter) addPartRel(part, id, relType, target, targetMode string) {
	a.sw.AddPartRel(part, id, relType, target, targetMode)
}

// fail 记录流式演示文稿写出期间的首个致命或校验错误以阻断后续写出与封口
// 入参: err 首个错误
// 返回: error 首个记录的粘滞错误
func (w *PresentationStreamWriter) fail(err error) error {
	if err != nil && w.stickyErr == nil {
		w.stickyErr = err
	}
	return w.stickyErr
}

// SetSize 设置流式演示文稿幻灯片逻辑宽高（单位pt，必须在写入首张幻灯片前调用）
// 入参: wPt 幻灯片宽度(pt), hPt 幻灯片高度(pt)
// 返回: error 状态、模板模式不支持或尺寸非法错误
func (w *PresentationStreamWriter) SetSize(wPt, hPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetSize in template stream mode", errors.ErrUnsupported))
	}
	if w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set slide size after %d slide(s) written", w.slideCount))
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("invalid slide size %.2fx%.2f", wPt, hPt))
	}
	w.width = wPt
	w.height = hPt
	return nil
}

// SetNotesSize 设置流式演示文稿备注页与讲义页逻辑宽高（单位pt）
// 入参: wPt 备注页宽度(pt), hPt 备注页高度(pt)
// 返回: error 状态、模板模式不支持或尺寸非法错误
func (w *PresentationStreamWriter) SetNotesSize(wPt, hPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetNotesSize in template stream mode", errors.ErrUnsupported))
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("invalid notes size %.2fx%.2f", wPt, hPt))
	}
	w.notesWidth = wPt
	w.notesHeight = hPt
	return nil
}

// SetFirstSlideNum 设置流式演示文稿起始幻灯片页码
// 入参: num 起始页码（必须大于0）
// 返回: error 状态、模板模式不支持或参数非法错误
func (w *PresentationStreamWriter) SetFirstSlideNum(num int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetFirstSlideNum in template stream mode", errors.ErrUnsupported))
	}
	if num <= 0 {
		return w.fail(fmt.Errorf("%w: invalid first slide number %d", ErrOutOfRange, num))
	}
	w.firstSlideNum = num
	return nil
}

// SetTheme 设置流式演示文稿的共享DrawingML文档主题
// 入参: theme 文档主题配置
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetTheme(theme *Theme) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetTheme in template stream mode", errors.ErrUnsupported))
	}
	w.theme = pptxCloneThemePublicPtr(theme)
	return nil
}

// AddMaster 向流式演示文稿注册一个幻灯片母版（须在写入首张幻灯片前调用）
// 入参: master 幻灯片母版模型指针
// 返回: int 已注册母版0基索引, error 状态、模板模式不支持或参数错误
func (w *PresentationStreamWriter) AddMaster(master *SlideMaster) (int, error) {
	if w == nil || w.closed {
		return -1, os.ErrClosed
	}
	if w.stickyErr != nil {
		return -1, w.stickyErr
	}
	if w.tplMode {
		return -1, w.fail(fmt.Errorf("%w: AddMaster in template stream mode", errors.ErrUnsupported))
	}
	if master == nil {
		return -1, w.fail(ErrNilArgument)
	}
	if w.slideCount > 0 {
		return -1, w.fail(fmt.Errorf("cannot add master after %d slide(s) written", w.slideCount))
	}
	layoutSeq := 0
	for _, existing := range w.masters {
		if existing == nil {
			continue
		}
		if len(existing.Layouts) == 0 {
			layoutSeq++
			continue
		}
		for _, ly := range existing.Layouts {
			if ly != nil {
				layoutSeq++
			}
		}
	}
	cloned := pptxCloneSlideMasterPtr(master)
	if w.layoutTargets == nil {
		w.layoutTargets = make(map[*SlideLayout]string)
	}
	for i, origLy := range master.Layouts {
		if origLy == nil {
			continue
		}
		layoutSeq++
		target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
		w.layoutTargets[origLy] = target
		if i < len(cloned.Layouts) && cloned.Layouts[i] != nil {
			w.layoutTargets[cloned.Layouts[i]] = target
		}
	}
	w.masters = append(w.masters, cloned)
	return len(w.masters) - 1, nil
}

// SetMasters 整体替换流式演示文稿的幻灯片母版列表（须在写入首张幻灯片前调用）
// 入参: masters 幻灯片母版指针切片
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetMasters(masters []*SlideMaster) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetMasters in template stream mode", errors.ErrUnsupported))
	}
	if w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set masters after %d slide(s) written", w.slideCount))
	}
	w.masters = make([]*SlideMaster, 0, len(masters))
	w.layoutTargets = make(map[*SlideLayout]string)
	layoutSeq := 0
	for _, m := range masters {
		if m == nil {
			continue
		}
		cloned := pptxCloneSlideMasterPtr(m)
		if len(m.Layouts) == 0 {
			layoutSeq++
		} else {
			for i, origLy := range m.Layouts {
				if origLy == nil {
					continue
				}
				layoutSeq++
				target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
				w.layoutTargets[origLy] = target
				if i < len(cloned.Layouts) && cloned.Layouts[i] != nil {
					w.layoutTargets[cloned.Layouts[i]] = target
				}
			}
		}
		w.masters = append(w.masters, cloned)
	}
	return nil
}

// SetNotesMaster 设置流式演示文稿备注母版（必须在写入首张幻灯片前调用）
// 入参: nm 备注母版模型指针
// 返回: error 关闭、模板模式不支持或写页后状态错误
func (w *PresentationStreamWriter) SetNotesMaster(nm *NotesMaster) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetNotesMaster in template stream mode", errors.ErrUnsupported))
	}
	if w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set notes master after %d slide(s) written", w.slideCount))
	}
	w.notesMaster = pptxCloneNotesMasterPtr(nm)
	if w.notesMaster != nil && w.ctx != nil {
		w.ctx.notesMasterTarget = "ppt/notesMasters/notesMaster1.xml"
	} else if w.ctx != nil {
		w.ctx.notesMasterTarget = ""
	}
	return nil
}

// SetHandoutMaster 设置流式演示文稿讲义母版
// 入参: hm 讲义母版模型指针
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetHandoutMaster(hm *HandoutMaster) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetHandoutMaster in template stream mode", errors.ErrUnsupported))
	}
	w.handoutMaster = pptxCloneHandoutMasterPtr(hm)
	return nil
}

// SetPresentationProperties 设置流式演示文稿放映属性(ppt/presProps.xml)
// 入参: pp 演示属性模型指针
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetPresentationProperties(pp *PresentationProperties) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetPresentationProperties in template stream mode", errors.ErrUnsupported))
	}
	w.presProps = pptxClonePresPropsPtr(pp)
	return nil
}

// SetViewProperties 设置流式演示文稿视图属性(ppt/viewProps.xml)
// 入参: vp 视图属性模型指针
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetViewProperties(vp *ViewProperties) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetViewProperties in template stream mode", errors.ErrUnsupported))
	}
	w.viewProps = pptxCloneViewPropsPtr(vp)
	return nil
}

// SetTableStyles 设置流式演示文稿自定义表格样式列表与默认表格样式GUID
// 入参: styles 自定义表样式列表, defaultID 默认表格样式GUID
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetTableStyles(styles []TableStyleDef, defaultID string) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetTableStyles in template stream mode", errors.ErrUnsupported))
	}
	w.tableStyles = pptxCloneTableStyles(styles)
	w.defaultTableStyleID = defaultID
	return nil
}

// AddEmbeddedFont 向流式演示文稿注册一个内嵌字体资源
// 入参: font 内嵌字体资源
// 返回: error 状态或参数非法错误
func (w *PresentationStreamWriter) AddEmbeddedFont(font PresentationEmbeddedFont) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if font.Family == "" || len(font.Data) == 0 {
		return w.fail(ErrNilArgument)
	}
	w.embeddedFonts = append(w.embeddedFonts, PresentationEmbeddedFont{
		Family: font.Family,
		Style:  font.Style,
		Data:   bytes.Clone(font.Data),
	})
	return nil
}

// AddSection 向流式演示文稿追加一个幻灯片分节定义
// 入参: name 分节名称, slideIndices 归属该分节的0基幻灯片索引列表
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) AddSection(name string, slideIndices ...int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: AddSection in template stream mode", errors.ErrUnsupported))
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.sections = append(w.sections, SlideSection{
		ID:           fmt.Sprintf("{%08X-5E00-4000-8000-%012X}", len(w.sections)+1, len(w.sections)+1),
		Name:         name,
		SlideIndices: idxCopy,
	})
	return nil
}

// AddCustomShow 向流式演示文稿追加一个自定义放映方案
// 入参: name 自定义放映名称, slideIndices 放映包含的0基幻灯片索引列表
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) AddCustomShow(name string, slideIndices ...int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: AddCustomShow in template stream mode", errors.ErrUnsupported))
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.customShows = append(w.customShows, CustomShow{
		ID:           uint32(len(w.customShows) + 1),
		Name:         name,
		SlideIndices: idxCopy,
	})
	return nil
}

// SetModifyProtection 设置流式演示文稿的修改保护口令或哈希配置
// 入参: p 修改保护配置
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetModifyProtection(p PresentationProtection) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.tplMode {
		return w.fail(fmt.Errorf("%w: SetModifyProtection in template stream mode", errors.ErrUnsupported))
	}
	if len(p.Password) == 0 && len(p.Hash.Hash) == 0 && p.Hash.LegacyXOR == 0 {
		w.protection = nil
		return nil
	}
	w.protection = pptxCloneProtectionPtr(&p)
	return nil
}

// WriteSlide 将单张幻灯片及其备注、图表（含内嵌表）、SmartArt与去重媒体即时压缩写入底层ZIP流
// 入参: slide 待写出的幻灯片模型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlide(slide Slide) error {
	return w.WriteSlideWithLayout(slide, slide.LayoutName)
}

// WriteSlideWithLayout 按指定版式名称或类型匹配已注册母版版式并将单张幻灯片即时写入底层ZIP流
// 入参: slide 待写出的幻灯片模型, layoutName 目标版式名称或类型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlideWithLayout(slide Slide, layoutName string) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.slideCount++
	pageBounds := gfxgo.RectXYWH(0, 0, w.width, w.height)
	if w.tplMode {
		sNum := w.tplNextSlideNum
		w.tplNextSlideNum++
		nNum := w.tplNextNotesNum
		w.tplNextNotesNum++
		slideRID := "rId" + strconv.Itoa(w.tplNextPresRID)
		w.tplNextPresRID++
		slideID := w.tplNextSlideID
		w.tplNextSlideID++
		layoutTarget := w.tplDefaultLayout
		if key := strings.ToLower(strings.TrimSpace(layoutName)); key != "" {
			if matched, ok := w.tplLayoutByName[key]; ok && matched != "" {
				layoutTarget = matched
			}
		}
		slidePart := fmt.Sprintf("ppt/slides/slide%d.xml", sNum)
		notesPart := fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", nNum)
		if err := pptxWriteSlidePartAt(w.ctx, slide, slidePart, notesPart, sNum, w.tplPresPath, slideRID, layoutTarget, pageBounds); err != nil {
			return w.fail(err)
		}
		w.tplAddedSlides = append(w.tplAddedSlides, pptxPresSlideEntry{id: slideID, rid: slideRID})
		return nil
	}
	slideRID := "rId" + strconv.Itoa(1000+w.slideCount)
	w.slideRelIDs = append(w.slideRelIDs, slideRID)
	layoutTarget := pptxStreamResolveLayoutTarget(w.masters, w.layoutTargets, slide.layoutRef, layoutName)
	if err := pptxWriteSlidePartExt(w.ctx, slide, w.slideCount, "ppt/presentation.xml", slideRID, layoutTarget, pageBounds); err != nil {
		return w.fail(err)
	}
	return nil
}

// Abort 中止流式演示文稿写出并释放底层输出与临时文件资源，绝不封口且已Close后为空操作
func (w *PresentationStreamWriter) Abort() {
	if w == nil || w.closed {
		return
	}
	w.closed = true
	if w.stickyErr == nil {
		w.stickyErr = os.ErrClosed
	}
	if w.sw != nil {
		w.sw.closed = true
	}
	if w.sink != nil {
		w.sink.Abort()
	}
}

// Close 写出presentation.xml、母版主题、关系表并封闭ZIP与可选加密流（发生写错时不再封口残缺包）
// 返回: error 封闭或写出错误
func (w *PresentationStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带Context写出基础结构部件并封闭ZIP与可选加密流（取消时中止并零残留清理）
// 入参: ctx 取消Context，nil采用Background
// 返回: error 取消、封闭或写出错误
func (w *PresentationStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil || w.closed {
		return nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	w.closed = true
	abort := func(err error) error {
		w.stickyErr = err
		if w.sink != nil {
			w.sink.Abort()
		}
		return err
	}
	if w.stickyErr != nil {
		return abort(w.stickyErr)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if w.tplMode {
		allocPresRID := func() string {
			rid := "rId" + strconv.Itoa(w.tplNextPresRID)
			w.tplNextPresRID++
			return rid
		}
		embFontXML, err := pptxWriteEmbeddedFonts(w.ctx, w.tplPresPath, w.embeddedFonts, nil, allocPresRID)
		if err != nil {
			return abort(err)
		}
		skipPresRelTypes := make(map[string]bool)
		managedParts := map[string]bool{
			normalizeOPCPartName(w.tplPresPath): true,
			"docprops/core.xml":                 true,
			"docprops/app.xml":                  true,
			"docprops/custom.xml":               true,
		}
		if w.ctx.wroteLegacyComments && len(w.ctx.legacyAuthors) > 0 {
			if err := w.ctx.sink.addPart("ppt/commentAuthors.xml", pptxCTCommentAuthors, pptxBuildLegacyCommentAuthorsXML(w.ctx.legacyAuthors)); err != nil {
				return abort(err)
			}
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypeCommentAuthors, "commentAuthors.xml", "")
			managedParts["ppt/commentauthors.xml"] = true
			if w.tplLegacyAuthorsPath != "" {
				managedParts[normalizeOPCPartName(w.tplLegacyAuthorsPath)] = true
			}
			skipPresRelTypes[pptxRelTypeCommentAuthors] = true
		}
		if w.ctx.wroteModernComments && len(w.ctx.modernAuthors) > 0 {
			if err := w.ctx.sink.addPart("ppt/authors.xml", pptxCTModernAuthors, pptxBuildModernAuthorsXML(w.ctx.modernAuthors)); err != nil {
				return abort(err)
			}
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypeModernAuthors, "authors.xml", "")
			managedParts["ppt/authors.xml"] = true
			if w.tplModernAuthorsPath != "" {
				managedParts[normalizeOPCPartName(w.tplModernAuthorsPath)] = true
			}
			skipPresRelTypes[pptxRelTypeModernAuthors] = true
		}
		patchedPres := pptxStreamPatchTemplatePresXML(w.tplOrigPresXML, w.tplAddedSlides, embFontXML)
		if err := w.sw.AddPart(w.tplPresPath, w.tplPresCT, patchedPres); err != nil {
			return abort(err)
		}
		w.sw.AddRootRel("rId1", relTypeOfficeDocument, w.tplPresPath)
		if err := w.sw.mergePreservedPartRels(w.tplPkg, w.tplPresPath, skipPresRelTypes); err != nil {
			return abort(err)
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if err := w.sw.CopyPreservedParts(w.tplPkg, managedParts, managedRootRels); err != nil {
			return abort(err)
		}
	} else {
		spec := pptxScaffoldSpec{
			width:               w.width,
			height:              w.height,
			sizeType:            w.sizeType,
			notesWidth:          w.notesWidth,
			notesHeight:         w.notesHeight,
			firstSlideNum:       w.firstSlideNum,
			slideCount:          w.slideCount,
			slideRelIDs:         w.slideRelIDs,
			theme:               w.theme,
			masters:             w.masters,
			notesMaster:         w.notesMaster,
			handoutMaster:       w.handoutMaster,
			presProps:           w.presProps,
			viewProps:           w.viewProps,
			tableStyles:         w.tableStyles,
			defaultTableStyleID: w.defaultTableStyleID,
			sections:            w.sections,
			customShows:         w.customShows,
			embeddedFonts:       w.embeddedFonts,
			prot:                w.protection,
		}
		if err := pptxWriteScaffoldParts(w.ctx, spec); err != nil {
			return abort(err)
		}
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	props := w.cfg.props
	if !w.cfg.hasProps && w.tplMode && w.tplPkg != nil {
		props = w.tplPkg.properties()
	}
	if props.Application == "" {
		props.Application = "ooxgo"
	}
	w.sw.SetProperties(props)
	if err := w.sw.ApplyExtra(w.cfg); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if err := w.sw.Close(); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if w.sink != nil {
		n, err := w.sink.FinishContext(ctx)
		w.bytesWritten = n
		if err != nil {
			return abort(err)
		}
	}
	return nil
}

// BytesWritten 返回关闭完成后实际写入底层目标Writer的总字节数
// 返回: int64 已写入字节数
func (w *PresentationStreamWriter) BytesWritten() int64 {
	if w == nil {
		return 0
	}
	return w.bytesWritten
}

// SlideCount 返回PPTX演示文稿总幻灯片数量而不解析或加载任何单页内容
// 返回: int 幻灯片总数, error 状态或格式错误
func (r *Reader) SlideCount() (int, error) {
	if r == nil || r.isClosed() {
		return 0, os.ErrClosed
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		return 0, ErrUnsupportedFormat
	}
	return len(prov.slidePaths), nil
}

// ReadSlide 按需独立解析并返回指定0基索引的单张幻灯片而不永久驻留提供者缓存
// 入参: index 0基幻灯片索引
// 返回: *Slide 幻灯片模型, error 状态、格式、越界或解析错误
func (r *Reader) ReadSlide(index int) (*Slide, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		return nil, ErrUnsupportedFormat
	}
	if index < 0 || index >= len(prov.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(prov.slidePaths))
	}
	return prov.pptxReadSlideUncached(index)
}
