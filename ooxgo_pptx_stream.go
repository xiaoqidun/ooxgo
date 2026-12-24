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

// pptxStreamSlideSlot 描述模板流式模式下单张幻灯片的逻辑顺序、sldId、关系ID及源部件信息
type pptxStreamSlideSlot struct {
	id       int64
	rid      string
	origPart string
	origRel  opcRel
	isOrig   bool
}

// pptxStreamEmbFontEntry 描述presentation.xml中单个<p:embeddedFont>家族及其四字形槽位关系ID
type pptxStreamEmbFontEntry struct {
	family    string
	fontTag   []byte
	styleRIDs [4]string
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
	usedRunes            map[rune]bool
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
	tplSlides            []pptxStreamSlideSlot
	tplRemovedOrigSlides []string
	tplDefaultMaster     string
	tplPresThemePath     string
	tplMasterThemePath   string
	tplOtherThemeParts   map[string]bool
	tplPresPropsPath     string
	tplViewPropsPath     string
	tplLegacyAuthorsPath string
	tplModernAuthorsPath string
	tplSlidesDirty       bool
	tplSizeDirty         bool
	tplNotesSizeDirty    bool
	tplFirstNumDirty     bool
	tplThemeDirty        bool
	tplPresPropsDirty    bool
	tplViewPropsDirty    bool
	tplSectionsDirty     bool
	tplCustShowsDirty    bool
	tplProtDirty         bool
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
		usedRunes:     make(map[rune]bool, 128),
	}, nil
}

// NewPresentationStreamWriterFromReader 以已打开的PPTX模板Reader为底本创建模板增量流式写出器，支持零解压保真追加、插入、替换、删除幻灯片及修改主题、分节、自定义放映、保护、尺寸与视图/演示属性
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
	presRelByID := make(map[string]opcRel)
	if relList, rerr := prov.pkg.partRelsList(presPath); rerr == nil {
		for _, r := range relList {
			presRelByID[r.ID] = r
			if strings.HasPrefix(r.ID, "rId") {
				if n, nerr := strconv.Atoi(r.ID[3:]); nerr == nil && n >= nextPresRID {
					nextPresRID = n + 1
				}
			}
		}
	}
	var tplSlides []pptxStreamSlideSlot
	inSldIdLst := false
	inSectionLst := false
	psc := newXMLScanner(origPresXML)
	for psc.next() {
		switch psc.kind {
		case xmlStart, xmlSelfClose:
			switch string(psc.local) {
			case "sectionLst":
				if psc.kind == xmlStart {
					inSectionLst = true
				}
			case "sldIdLst":
				if psc.kind == xmlStart && !inSectionLst {
					inSldIdLst = true
				}
			case "sldId":
				if inSldIdLst && !inSectionLst {
					sid, _ := parseIntBytes(attrOrEmpty(psc, "id"))
					rid := pptxAttrRID(psc)
					if sid >= nextSlideID {
						nextSlideID = sid + 1
					}
					rel := presRelByID[rid]
					origPart := ""
					if rel.Target != "" && !strings.EqualFold(rel.TargetMode, "External") {
						origPart = cleanOPCPartPath(prov.pkg.resolveTarget(presPath, rel.Target))
					}
					tplSlides = append(tplSlides, pptxStreamSlideSlot{
						id:       sid,
						rid:      rid,
						origPart: origPart,
						origRel:  rel,
						isOrig:   true,
					})
				}
			}
		case xmlEnd:
			switch string(psc.local) {
			case "sectionLst":
				inSectionLst = false
			case "sldIdLst":
				if !inSectionLst {
					inSldIdLst = false
				}
			}
		}
	}
	for _, sid := range prov.slideIDs {
		if sid >= nextSlideID {
			nextSlideID = sid + 1
		}
	}
	defaultMaster := cleanOPCPartPath(prov.defaultMaster)
	presThemePath := cleanOPCPartPath(pptxFindRelBySuffix(prov.pkg, presPath, relTypeTheme, "/theme"))
	masterThemePath := ""
	if defaultMaster != "" {
		masterThemePath = cleanOPCPartPath(pptxFindRelBySuffix(prov.pkg, defaultMaster, relTypeTheme, "/theme"))
	}
	otherThemeParts := make(map[string]bool)
	defaultMasterNorm := normalizeOPCPartName(defaultMaster)
	for _, mp := range prov.masterPaths {
		if normalizeOPCPartName(mp) == defaultMasterNorm {
			continue
		}
		if tp := pptxFindRelBySuffix(prov.pkg, mp, relTypeTheme, "/theme"); tp != "" {
			otherThemeParts[normalizeOPCPartName(tp)] = true
		}
	}
	if prov.notesMasterPath != "" {
		if tp := pptxFindRelBySuffix(prov.pkg, prov.notesMasterPath, relTypeTheme, "/theme"); tp != "" {
			otherThemeParts[normalizeOPCPartName(tp)] = true
		}
	}
	if prov.handoutMasterPath != "" {
		if tp := pptxFindRelBySuffix(prov.pkg, prov.handoutMasterPath, relTypeTheme, "/theme"); tp != "" {
			otherThemeParts[normalizeOPCPartName(tp)] = true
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
		sections:             pptxCloneSections(prov.sections),
		customShows:          pptxCloneCustomShows(prov.customShows),
		usedRunes:            make(map[rune]bool, 128),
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
		tplSlides:            tplSlides,
		tplDefaultMaster:     defaultMaster,
		tplPresThemePath:     presThemePath,
		tplMasterThemePath:   masterThemePath,
		tplOtherThemeParts:   otherThemeParts,
		tplPresPropsPath:     cleanOPCPartPath(prov.presPropsPath),
		tplViewPropsPath:     cleanOPCPartPath(prov.viewPropsPath),
		tplLegacyAuthorsPath: origLegacyAuthors,
		tplModernAuthorsPath: origModernAuthors,
	}, nil
}

// pptxStreamCollectSlideRunes 将单张幻灯片的全部文本字符（含表格、图表、SmartArt、备注元素与批注富文本）汇入用字集合以支持流式字体真子集化
// 入参: slide 幻灯片模型, used 目标用字集合
func pptxStreamCollectSlideRunes(slide *Slide, used map[rune]bool) {
	if slide == nil || used == nil {
		return
	}
	for _, el := range slide.Elements {
		pptxCollectSingleElementRunes(el, used)
	}
	for _, ch := range slide.Notes {
		used[ch] = true
	}
	for pi := range slide.NotesParagraphs {
		for _, ch := range slide.NotesParagraphs[pi].Bullet {
			used[ch] = true
		}
		for ri := range slide.NotesParagraphs[pi].Runs {
			for _, ch := range slide.NotesParagraphs[pi].Runs[ri].Text {
				used[ch] = true
			}
		}
	}
	for _, nel := range slide.NotesElements {
		pptxCollectSingleElementRunes(nel, used)
	}
	var walkCmts func(list []SlideComment)
	walkCmts = func(list []SlideComment) {
		for i := range list {
			for _, ch := range list[i].Text {
				used[ch] = true
			}
			for _, ch := range list[i].Author {
				used[ch] = true
			}
			for pi := range list[i].Paragraphs {
				for _, ch := range list[i].Paragraphs[pi].Bullet {
					used[ch] = true
				}
				for ri := range list[i].Paragraphs[pi].Runs {
					for _, ch := range list[i].Paragraphs[pi].Runs[ri].Text {
						used[ch] = true
					}
				}
			}
			for mi := range list[i].Mentions {
				used['@'] = true
				for _, ch := range list[i].Mentions[mi].Name {
					used[ch] = true
				}
			}
			if len(list[i].Replies) > 0 {
				walkCmts(list[i].Replies)
			}
		}
	}
	walkCmts(slide.Comments)
}

// pptxStreamScanXMLPartRunes 从单个PPTX关联XML部件中提取文本节点及项目符号字符并汇入用字集合
// 入参: data XML部件字节, isChart 是否为图表部件, used 目标用字集合
func pptxStreamScanXMLPartRunes(data []byte, isChart bool, used map[rune]bool) {
	if len(data) == 0 || used == nil {
		return
	}
	sc := newXMLScanner(data)
	textDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "buChar" {
				for _, ch := range sc.attrValue("char") {
					used[ch] = true
				}
			}
			isTextTag := loc == "t" || loc == "text" || (isChart && (loc == "v" || loc == "pt"))
			if isTextTag && sc.kind == xmlStart {
				textDepth++
			}
		case xmlEnd:
			loc := string(sc.local)
			isTextTag := loc == "t" || loc == "text" || (isChart && (loc == "v" || loc == "pt"))
			if isTextTag && textDepth > 0 {
				textDepth--
			}
		case xmlText:
			if textDepth > 0 {
				for _, ch := range decodeXMLText(sc.text) {
					used[ch] = true
				}
			}
		}
	}
}

// pptxStreamCollectTemplateRunes 从模板保留的幻灯片、母版、版式、备注、图表、SmartArt与批注部件提取全部用字以防止流式子集化漏字
// 入参: pkg 模板OPC包, presPath 演示文稿主部件路径, slots 当前逻辑幻灯片槽位列表, orphans 被排除的孤儿部件集合, used 目标用字集合
func pptxStreamCollectTemplateRunes(pkg *opcPackage, presPath string, slots []pptxStreamSlideSlot, orphans map[string]bool, used map[rune]bool) {
	if pkg == nil || used == nil {
		return
	}
	var queue []string
	for _, sl := range slots {
		if sl.isOrig && sl.origPart != "" {
			queue = append(queue, sl.origPart)
		}
	}
	if presRels, err := pkg.partRelsList(presPath); err == nil {
		for _, r := range presRels {
			if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
				continue
			}
			tgt := cleanOPCPartPath(pkg.resolveTarget(presPath, r.Target))
			if tgt != "" {
				queue = append(queue, tgt)
			}
		}
	}
	visited := make(map[string]bool, len(queue)*2)
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		norm := normalizeOPCPartName(cur)
		if norm == "" || visited[norm] || orphans[norm] {
			continue
		}
		visited[norm] = true
		if strings.HasSuffix(norm, ".xml") {
			isChart := strings.HasPrefix(norm, "ppt/charts/")
			isTextPart := isChart ||
				strings.HasPrefix(norm, "ppt/slides/") ||
				strings.HasPrefix(norm, "ppt/slidemasters/") ||
				strings.HasPrefix(norm, "ppt/slidelayouts/") ||
				strings.HasPrefix(norm, "ppt/notesmasters/") ||
				strings.HasPrefix(norm, "ppt/handoutmasters/") ||
				strings.HasPrefix(norm, "ppt/notesslides/") ||
				strings.HasPrefix(norm, "ppt/diagrams/") ||
				strings.HasPrefix(norm, "ppt/comments/")
			if isTextPart {
				if data, err := pkg.readPart(cur); err == nil && len(data) > 0 {
					pptxStreamScanXMLPartRunes(data, isChart, used)
				}
			}
		}
		if rels, err := pkg.partRelsList(cur); err == nil {
			for _, r := range rels {
				if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
					continue
				}
				tgt := cleanOPCPartPath(pkg.resolveTarget(cur, r.Target))
				tnorm := normalizeOPCPartName(tgt)
				if tnorm == "" || visited[tnorm] || orphans[tnorm] {
					continue
				}
				queue = append(queue, tgt)
			}
		}
	}
}

// pptxStreamCollectOrphanParts 计算被删除或被替换模板幻灯片独占的孤儿部件集合（不误删被存活幻灯片、母版或版式共享引用的部件）
// 入参: pkg 模板OPC包, presPath 演示文稿主部件路径, liveSlots 最终存活幻灯片槽位列表, removedSlides 被删或被替换的原始幻灯片规范路径列表
// 返回: map[string]bool 应排除拷贝的规范化小写孤儿部件集合
func pptxStreamCollectOrphanParts(pkg *opcPackage, presPath string, liveSlots []pptxStreamSlideSlot, removedSlides []string) map[string]bool {
	orphans := make(map[string]bool)
	if pkg == nil || len(removedSlides) == 0 {
		return orphans
	}
	removedSet := make(map[string]bool, len(removedSlides))
	for _, rp := range removedSlides {
		if norm := normalizeOPCPartName(rp); norm != "" {
			removedSet[norm] = true
			orphans[norm] = true
		}
	}
	liveSlideParts := make(map[string]bool, len(liveSlots))
	for _, sl := range liveSlots {
		if sl.isOrig && sl.origPart != "" {
			liveSlideParts[normalizeOPCPartName(sl.origPart)] = true
		}
	}
	liveReach := make(map[string]bool)
	walk := func(startParts []string, dst map[string]bool) {
		queue := append([]string(nil), startParts...)
		for len(queue) > 0 {
			cur := queue[0]
			queue = queue[1:]
			norm := normalizeOPCPartName(cur)
			if norm == "" || dst[norm] {
				continue
			}
			dst[norm] = true
			rels, err := pkg.partRelsList(cur)
			if err != nil {
				continue
			}
			for _, r := range rels {
				if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
					continue
				}
				tgt := cleanOPCPartPath(pkg.resolveTarget(cur, r.Target))
				tnorm := normalizeOPCPartName(tgt)
				if tnorm == "" || dst[tnorm] {
					continue
				}
				if removedSet[tnorm] {
					continue
				}
				queue = append(queue, tgt)
			}
		}
	}
	var liveRoots []string
	if presRels, err := pkg.partRelsList(presPath); err == nil {
		for _, r := range presRels {
			if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			tgt := cleanOPCPartPath(pkg.resolveTarget(presPath, r.Target))
			tnorm := normalizeOPCPartName(tgt)
			if tnorm == "" {
				continue
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
				if liveSlideParts[tnorm] && !removedSet[tnorm] {
					liveRoots = append(liveRoots, tgt)
				}
				continue
			}
			liveRoots = append(liveRoots, tgt)
		}
	}
	walk(liveRoots, liveReach)
	deadReach := make(map[string]bool)
	walk(removedSlides, deadReach)
	for p := range deadReach {
		if !liveReach[p] {
			orphans[p] = true
		}
	}
	return orphans
}

// pptxStreamParseEmbeddedFontLst 解析XML片段中的<embeddedFontLst>全部字体家族与四字形关系ID列表
// 入参: data 包含embeddedFontLst的XML字节
// 返回: []pptxStreamEmbFontEntry 解析后的内嵌字体条目列表
func pptxStreamParseEmbeddedFontLst(data []byte) []pptxStreamEmbFontEntry {
	if len(data) == 0 {
		return nil
	}
	var out []pptxStreamEmbFontEntry
	sc := newXMLScanner(data)
	inList := false
	listDepth := 0
	inFont := false
	fontDepth := 0
	depth := 0
	var cur pptxStreamEmbFontEntry
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if !inList && loc == "embeddedFontLst" {
				if sc.kind == xmlStart {
					inList = true
					listDepth = depth
				}
			} else if inList && !inFont && loc == "embeddedFont" {
				if sc.kind == xmlStart {
					inFont = true
					fontDepth = depth
					cur = pptxStreamEmbFontEntry{}
				}
			} else if inFont {
				switch loc {
				case "font":
					cur.family = sc.attrValue("typeface")
					if sc.tagStart >= 0 && sc.pos > sc.tagStart && sc.pos <= len(sc.data) {
						tag := bytes.Clone(sc.data[sc.tagStart:sc.pos])
						if !bytes.HasSuffix(tag, []byte("/>")) {
							tag = append(bytes.TrimSuffix(tag, []byte(">")), '/', '>')
						}
						if idx := bytes.IndexByte(tag, ':'); idx > 1 && bytes.HasPrefix(tag, []byte("<")) {
							spaceIdx := bytes.IndexAny(tag, " \t\r\n/>")
							if spaceIdx < 0 || idx < spaceIdx {
								tag = append([]byte("<p:"), tag[idx+1:]...)
							}
						} else if bytes.HasPrefix(tag, []byte("<font")) {
							tag = append([]byte("<p:font"), tag[5:]...)
						}
						cur.fontTag = tag
					}
				case "regular":
					if rid := pptxAttrRID(sc); rid != "" {
						cur.styleRIDs[0] = rid
					}
				case "bold":
					if rid := pptxAttrRID(sc); rid != "" {
						cur.styleRIDs[1] = rid
					}
				case "italic":
					if rid := pptxAttrRID(sc); rid != "" {
						cur.styleRIDs[2] = rid
					}
				case "boldItalic":
					if rid := pptxAttrRID(sc); rid != "" {
						cur.styleRIDs[3] = rid
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if inFont && depth == fontDepth {
				if cur.family != "" {
					out = append(out, cur)
				}
				inFont = false
			} else if inList && depth == listDepth {
				inList = false
			}
		}
	}
	return out
}

// pptxStreamMergeEmbeddedFontsXML 将模板原有<embeddedFontLst>与本会话新增内嵌字体按家族样式增量合并并计算被取代的旧字体关系与孤儿部件
// 入参: tplPkg 模板OPC包, presPart 演示文稿主部件路径, origPresXML 原presentation.xml字节, newEmbFontXML 本会话新写出的embeddedFontLst字节
// 返回: []byte 合并后的embeddedFontLst字节, map[string]bool 应从presentation.xml.rels剔除的旧字体rId集合, []string 可安全清理的旧孤儿字体规范化路径列表
func pptxStreamMergeEmbeddedFontsXML(tplPkg *opcPackage, presPart string, origPresXML, newEmbFontXML []byte) ([]byte, map[string]bool, []string) {
	if len(newEmbFontXML) == 0 {
		return nil, nil, nil
	}
	origEntries := pptxStreamParseEmbeddedFontLst(origPresXML)
	if len(origEntries) == 0 {
		return newEmbFontXML, nil, nil
	}
	newEntries := pptxStreamParseEmbeddedFontLst(newEmbFontXML)
	if len(newEntries) == 0 {
		return newEmbFontXML, nil, nil
	}
	merged := make([]pptxStreamEmbFontEntry, len(origEntries))
	copy(merged, origEntries)
	byFamily := make(map[string]int, len(merged))
	for i, e := range merged {
		byFamily[strings.ToLower(e.family)] = i
	}
	replacedRIDs := make(map[string]bool)
	for _, ne := range newEntries {
		key := strings.ToLower(ne.family)
		if idx, exists := byFamily[key]; exists {
			for si := 0; si < 4; si++ {
				if ne.styleRIDs[si] != "" {
					if oldRID := merged[idx].styleRIDs[si]; oldRID != "" && oldRID != ne.styleRIDs[si] {
						replacedRIDs[oldRID] = true
					}
					merged[idx].styleRIDs[si] = ne.styleRIDs[si]
				}
			}
		} else {
			byFamily[key] = len(merged)
			merged = append(merged, ne)
		}
	}
	keptRIDs := make(map[string]bool)
	for _, e := range merged {
		for si := 0; si < 4; si++ {
			if e.styleRIDs[si] != "" {
				keptRIDs[e.styleRIDs[si]] = true
			}
		}
	}
	deadRIDs := make(map[string]bool)
	for rid := range replacedRIDs {
		if !keptRIDs[rid] {
			deadRIDs[rid] = true
		}
	}
	var orphanParts []string
	if len(deadRIDs) > 0 && tplPkg != nil {
		if presRels, err := tplPkg.partRelsList(presPart); err == nil {
			liveTargets := make(map[string]bool)
			deadTargets := make(map[string]bool)
			for _, r := range presRels {
				if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
					continue
				}
				tgtNorm := normalizeOPCPartName(tplPkg.resolveTarget(presPart, r.Target))
				if tgtNorm == "" {
					continue
				}
				if deadRIDs[r.ID] {
					deadTargets[tgtNorm] = true
				} else {
					liveTargets[tgtNorm] = true
				}
			}
			for tgt := range deadTargets {
				if !liveTargets[tgt] {
					orphanParts = append(orphanParts, tgt)
				}
			}
		}
	}
	styleTags := [4]string{"p:regular", "p:bold", "p:italic", "p:boldItalic"}
	buf := make([]byte, 0, 128+len(merged)*128)
	buf = append(buf, `<p:embeddedFontLst>`...)
	for _, e := range merged {
		buf = append(buf, `<p:embeddedFont>`...)
		if len(e.fontTag) > 0 {
			buf = append(buf, e.fontTag...)
		} else {
			buf = append(buf, `<p:font typeface="`...)
			buf = appendXMLEscaped(buf, e.family)
			buf = append(buf, `"/>`...)
		}
		for si, rid := range e.styleRIDs {
			if rid == "" {
				continue
			}
			buf = append(buf, '<')
			buf = append(buf, styleTags[si]...)
			buf = append(buf, ` r:id="`...)
			buf = appendXMLEscaped(buf, rid)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</p:embeddedFont>`...)
	}
	buf = append(buf, `</p:embeddedFontLst>`...)
	return buf, deadRIDs, orphanParts
}

// pptxStreamAllocNextPartRID 扫描源包指定部件的已有关系表并分配不冲突的下一关系ID
// 入参: pkg 源OPC包, partPath 源部件路径
// 返回: string 新的无冲突关系ID
func pptxStreamAllocNextPartRID(pkg *opcPackage, partPath string) string {
	maxID := 0
	if pkg != nil && partPath != "" {
		if rels, err := pkg.partRelsList(partPath); err == nil {
			for _, r := range rels {
				if strings.HasPrefix(r.ID, "rId") {
					if n, nerr := strconv.Atoi(r.ID[3:]); nerr == nil && n > maxID {
						maxID = n
					}
				}
			}
		}
	}
	return "rId" + strconv.Itoa(maxID+1)
}

// pptxStreamAllocFreshThemePart 为无主题或冲突双主题模板分配不与源包现有部件碰撞的新主题路径
// 入参: pkg 源OPC包
// 返回: string 新主题部件规范路径
func pptxStreamAllocFreshThemePart(pkg *opcPackage) string {
	for i := 1; ; i++ {
		cand := fmt.Sprintf("ppt/theme/theme%d.xml", i)
		if pkg == nil || !pkg.hasPart(cand) {
			return cand
		}
	}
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

// SetSize 设置流式演示文稿幻灯片逻辑宽高（单位pt，新建模式须在写入首张幻灯片前调用，模板模式可随时修补presentation.xml尺寸）
// 入参: wPt 幻灯片宽度(pt), hPt 幻灯片高度(pt)
// 返回: error 状态或尺寸非法错误
func (w *PresentationStreamWriter) SetSize(wPt, hPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode && w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set slide size after %d slide(s) written", w.slideCount))
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("%w: invalid slide size %.2fx%.2f", ErrInvalidArgument, wPt, hPt))
	}
	w.width = wPt
	w.height = hPt
	w.sizeType = ""
	if w.tplMode {
		w.tplSizeDirty = true
	}
	return nil
}

// SetNotesSize 设置流式演示文稿备注页与讲义页逻辑宽高（单位pt，新建与模板模式均支持）
// 入参: wPt 备注页宽度(pt), hPt 备注页高度(pt)
// 返回: error 状态或尺寸非法错误
func (w *PresentationStreamWriter) SetNotesSize(wPt, hPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("%w: invalid notes size %.2fx%.2f", ErrInvalidArgument, wPt, hPt))
	}
	w.notesWidth = wPt
	w.notesHeight = hPt
	if w.tplMode {
		w.tplNotesSizeDirty = true
	}
	return nil
}

// SetFirstSlideNum 设置流式演示文稿起始幻灯片页码（新建与模板模式均支持）
// 入参: num 起始页码（必须大于0）
// 返回: error 状态或参数非法错误
func (w *PresentationStreamWriter) SetFirstSlideNum(num int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if num <= 0 {
		return w.fail(fmt.Errorf("%w: invalid first slide number %d", ErrOutOfRange, num))
	}
	w.firstSlideNum = num
	if w.tplMode {
		w.tplFirstNumDirty = true
	}
	return nil
}

// SetTheme 设置流式演示文稿的共享DrawingML文档主题（新建与模板模式均支持写回）
// 入参: theme 文档主题配置
// 返回: error 状态错误
func (w *PresentationStreamWriter) SetTheme(theme *Theme) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.theme = pptxCloneThemePublicPtr(theme)
	if w.tplMode {
		w.tplThemeDirty = true
	}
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

// SetPresentationProperties 设置流式演示文稿放映属性(ppt/presProps.xml，新建与模板模式均支持)
// 入参: pp 演示属性模型指针
// 返回: error 状态错误
func (w *PresentationStreamWriter) SetPresentationProperties(pp *PresentationProperties) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.presProps = pptxClonePresPropsPtr(pp)
	if w.tplMode {
		w.tplPresPropsDirty = true
	}
	return nil
}

// SetViewProperties 设置流式演示文稿视图属性(ppt/viewProps.xml，新建与模板模式均支持)
// 入参: vp 视图属性模型指针
// 返回: error 状态错误
func (w *PresentationStreamWriter) SetViewProperties(vp *ViewProperties) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.viewProps = pptxCloneViewPropsPtr(vp)
	if w.tplMode {
		w.tplViewPropsDirty = true
	}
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

// AddEmbeddedFont 向流式演示文稿注册一个内嵌字体资源（支持Subset真子集化标记）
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
		Subset: font.Subset,
	})
	return nil
}

// AddSection 向流式演示文稿追加一个幻灯片分节定义（新建与模板模式均支持）
// 入参: name 分节名称, slideIndices 归属该分节的0基幻灯片索引列表
// 返回: error 状态错误
func (w *PresentationStreamWriter) AddSection(name string, slideIndices ...int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	usedIDs := make(map[string]bool, len(w.sections))
	var maxSeq uint64
	for _, sec := range w.sections {
		up := strings.ToUpper(strings.TrimSpace(sec.ID))
		if up != "" {
			usedIDs[up] = true
			if len(up) == 38 && up[0] == '{' && up[37] == '}' && up[9:25] == "-5E00-4000-8000-" {
				if v, err := strconv.ParseUint(up[1:9], 16, 64); err == nil && v > maxSeq {
					maxSeq = v
				}
			}
		}
	}
	seq := maxSeq + 1
	if seq == 0 {
		seq = 1
	}
	secID := fmt.Sprintf("{%08X-5E00-4000-8000-%012X}", seq, seq)
	for usedIDs[secID] {
		seq++
		secID = fmt.Sprintf("{%08X-5E00-4000-8000-%012X}", seq, seq)
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.sections = append(w.sections, SlideSection{
		ID:           secID,
		Name:         name,
		SlideIndices: idxCopy,
	})
	if w.tplMode {
		w.tplSectionsDirty = true
	}
	return nil
}

// AddCustomShow 向流式演示文稿追加一个自定义放映方案（新建与模板模式均支持）
// 入参: name 自定义放映名称, slideIndices 放映包含的0基幻灯片索引列表
// 返回: error 状态错误
func (w *PresentationStreamWriter) AddCustomShow(name string, slideIndices ...int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	var maxID uint32
	for _, cs := range w.customShows {
		if cs.ID > maxID {
			maxID = cs.ID
		}
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.customShows = append(w.customShows, CustomShow{
		ID:           maxID + 1,
		Name:         name,
		SlideIndices: idxCopy,
	})
	if w.tplMode {
		w.tplCustShowsDirty = true
	}
	return nil
}

// SetProtection 设置流式演示文稿的修改保护配置，提供明文口令且未含哈希时自动派生SHA-512哈希，空配置清除保护（新建与模板模式均支持）
// 入参: prot 修改保护配置结构体
// 返回: error 状态或哈希计算错误
func (w *PresentationStreamWriter) SetProtection(prot PresentationProtection) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if len(prot.Password) == 0 && len(prot.Hash.Hash) == 0 && prot.Hash.LegacyXOR == 0 {
		w.protection = nil
		if w.tplMode {
			w.tplProtDirty = true
		}
		return nil
	}
	cp := pptxCloneProtectionPtr(&prot)
	if len(cp.Hash.Hash) == 0 && cp.Hash.LegacyXOR == 0 && len(cp.Password) > 0 {
		ph, err := hashProtectionPassword(cp.Password, "SHA-512", offCryptoDefaultSpinCount)
		if err != nil {
			return w.fail(err)
		}
		cp.Hash = ph
		cp.Password = nil
	}
	w.protection = cp
	if w.tplMode {
		w.tplProtDirty = true
	}
	return nil
}

// streamWriteTemplateSlide 内部辅助函数：立即将单张幻灯片流式写出为模板模式下的新幻灯片部件并返回对应槽位
// 入参: slide 待写出幻灯片模型, layoutName 目标版式名, reuseID 可选复用的原sldId（<=0时自动分配新ID）
// 返回: pptxStreamSlideSlot 新建幻灯片槽位, error 写出错误
func (w *PresentationStreamWriter) streamWriteTemplateSlide(slide Slide, layoutName string, reuseID int64) (pptxStreamSlideSlot, error) {
	sNum := w.tplNextSlideNum
	w.tplNextSlideNum++
	nNum := w.tplNextNotesNum
	w.tplNextNotesNum++
	slideRID := "rId" + strconv.Itoa(w.tplNextPresRID)
	w.tplNextPresRID++
	slideID := reuseID
	if slideID <= 0 {
		slideID = w.tplNextSlideID
		w.tplNextSlideID++
	}
	layoutTarget := w.tplDefaultLayout
	if key := strings.ToLower(strings.TrimSpace(layoutName)); key != "" {
		if matched, ok := w.tplLayoutByName[key]; ok && matched != "" {
			layoutTarget = matched
		}
	}
	slidePart := fmt.Sprintf("ppt/slides/slide%d.xml", sNum)
	notesPart := fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", nNum)
	pageBounds := gfxgo.RectXYWH(0, 0, w.width, w.height)
	pptxStreamCollectSlideRunes(&slide, w.usedRunes)
	if err := pptxWriteSlidePartAt(w.ctx, slide, slidePart, notesPart, sNum, slideID, w.tplPresPath, slideRID, layoutTarget, pageBounds); err != nil {
		return pptxStreamSlideSlot{}, w.fail(err)
	}
	return pptxStreamSlideSlot{id: slideID, rid: slideRID}, nil
}

// DeleteSlide 在模板流式模式下按0基逻辑索引删除指定幻灯片并在封包时清理其独占孤儿部件
// 入参: index 0基逻辑幻灯片索引
// 返回: error 状态、非模板模式或越界错误
func (w *PresentationStreamWriter) DeleteSlide(index int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode {
		return w.fail(fmt.Errorf("%w: DeleteSlide requires template stream mode", errors.ErrUnsupported))
	}
	if index < 0 || index >= len(w.tplSlides) {
		return w.fail(fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(w.tplSlides)))
	}
	slot := w.tplSlides[index]
	if slot.isOrig && slot.origPart != "" {
		w.tplRemovedOrigSlides = append(w.tplRemovedOrigSlides, slot.origPart)
	}
	w.tplSlides = append(w.tplSlides[:index], w.tplSlides[index+1:]...)
	for i := range w.sections {
		w.sections[i].SlideIndices = pptxShiftIndicesOnDelete(w.sections[i].SlideIndices, index)
	}
	for i := range w.customShows {
		w.customShows[i].SlideIndices = pptxShiftIndicesOnDelete(w.customShows[i].SlideIndices, index)
	}
	w.tplSlidesDirty = true
	return nil
}

// ReplaceSlide 在模板流式模式下将指定0基逻辑索引处的幻灯片替换为新幻灯片并清理旧页独占孤儿部件
// 入参: index 0基逻辑幻灯片索引, slide 新幻灯片模型
// 返回: error 状态、非模板模式、越界或写出错误
func (w *PresentationStreamWriter) ReplaceSlide(index int, slide Slide) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode {
		return w.fail(fmt.Errorf("%w: ReplaceSlide requires template stream mode", errors.ErrUnsupported))
	}
	if index < 0 || index >= len(w.tplSlides) {
		return w.fail(fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(w.tplSlides)))
	}
	oldSlot := w.tplSlides[index]
	newSlot, err := w.streamWriteTemplateSlide(slide, slide.LayoutName, oldSlot.id)
	if err != nil {
		return err
	}
	if oldSlot.isOrig && oldSlot.origPart != "" {
		w.tplRemovedOrigSlides = append(w.tplRemovedOrigSlides, oldSlot.origPart)
	}
	w.tplSlides[index] = newSlot
	w.tplSlidesDirty = true
	return nil
}

// InsertSlide 在模板流式模式下将新幻灯片流式写出并插入至指定0基逻辑索引位置（0..当前页数）
// 入参: index 0基插入位置索引, slide 新幻灯片模型
// 返回: error 状态、非模板模式、越界或写出错误
func (w *PresentationStreamWriter) InsertSlide(index int, slide Slide) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode {
		return w.fail(fmt.Errorf("%w: InsertSlide requires template stream mode", errors.ErrUnsupported))
	}
	if index < 0 || index > len(w.tplSlides) {
		return w.fail(fmt.Errorf("%w: slide insert index %d out of [0,%d]", ErrOutOfRange, index, len(w.tplSlides)))
	}
	newSlot, err := w.streamWriteTemplateSlide(slide, slide.LayoutName, 0)
	if err != nil {
		return err
	}
	w.tplSlides = append(w.tplSlides, pptxStreamSlideSlot{})
	copy(w.tplSlides[index+1:], w.tplSlides[index:])
	w.tplSlides[index] = newSlot
	for i := range w.sections {
		w.sections[i].SlideIndices = pptxShiftIndicesOnInsert(w.sections[i].SlideIndices, index)
	}
	for i := range w.customShows {
		w.customShows[i].SlideIndices = pptxShiftIndicesOnInsert(w.customShows[i].SlideIndices, index)
	}
	w.tplSlidesDirty = true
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
	if w.tplMode {
		slot, err := w.streamWriteTemplateSlide(slide, layoutName, 0)
		if err != nil {
			return err
		}
		w.tplSlides = append(w.tplSlides, slot)
		w.tplSlidesDirty = true
		return nil
	}
	pptxStreamCollectSlideRunes(&slide, w.usedRunes)
	pageBounds := gfxgo.RectXYWH(0, 0, w.width, w.height)
	slideRID := "rId" + strconv.Itoa(1000+w.slideCount)
	w.slideRelIDs = append(w.slideRelIDs, slideRID)
	realSlideID := int64(256 + w.slideCount - 1)
	layoutTarget := pptxStreamResolveLayoutTarget(w.masters, w.layoutTargets, slide.layoutRef, layoutName)
	if err := pptxWriteSlidePartExt(w.ctx, slide, w.slideCount, realSlideID, "ppt/presentation.xml", slideRID, layoutTarget, pageBounds); err != nil {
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
		if w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
			w.bytesWritten = w.sink.outCW.n
		}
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
			if w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
				w.bytesWritten = w.sink.outCW.n
			}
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
		orphans := pptxStreamCollectOrphanParts(w.tplPkg, w.tplPresPath, w.tplSlides, w.tplRemovedOrigSlides)
		needSubsetRunes := false
		for _, ef := range w.embeddedFonts {
			if ef.Subset {
				needSubsetRunes = true
				break
			}
		}
		if needSubsetRunes {
			pptxStreamCollectTemplateRunes(w.tplPkg, w.tplPresPath, w.tplSlides, orphans, w.usedRunes)
		}
		newEmbFontXML, err := pptxWriteEmbeddedFonts(w.ctx, w.tplPresPath, w.embeddedFonts, w.usedRunes, allocPresRID)
		if err != nil {
			return abort(err)
		}
		embFontXML, dropPresRelIDs, orphanFontParts := pptxStreamMergeEmbeddedFontsXML(w.tplPkg, w.tplPresPath, w.tplOrigPresXML, newEmbFontXML)
		skipPresRelTypes := make(map[string]bool)
		managedParts := map[string]bool{
			normalizeOPCPartName(w.tplPresPath): true,
			"docprops/core.xml":                 true,
			"docprops/app.xml":                  true,
			"docprops/custom.xml":               true,
		}
		for p := range orphans {
			managedParts[p] = true
		}
		for _, fp := range orphanFontParts {
			managedParts[normalizeOPCPartName(fp)] = true
		}
		if w.tplThemeDirty && w.theme != nil {
			themeBytes, terr := w.theme.MarshalXMLBytes()
			if terr != nil {
				return abort(terr)
			}
			presThemeNorm := normalizeOPCPartName(w.tplPresThemePath)
			masterThemeNorm := normalizeOPCPartName(w.tplMasterThemePath)
			writeThemePart := func(target string) error {
				if err := w.ctx.sink.addPart(target, pptxCTTheme, themeBytes); err != nil {
					return err
				}
				managedParts[normalizeOPCPartName(target)] = true
				return nil
			}
			switch {
			case masterThemeNorm != "":
				if err := writeThemePart(w.tplMasterThemePath); err != nil {
					return abort(err)
				}
				if presThemeNorm == "" {
					relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+w.tplMasterThemePath, "", w.tplPresPath)
					w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
				} else if presThemeNorm != masterThemeNorm {
					if w.tplOtherThemeParts[presThemeNorm] {
						relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+w.tplMasterThemePath, "", w.tplPresPath)
						w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
						skipPresRelTypes[relTypeTheme] = true
					} else if err := writeThemePart(w.tplPresThemePath); err != nil {
						return abort(err)
					}
				}
			case presThemeNorm != "":
				if w.tplOtherThemeParts[presThemeNorm] {
					freshTheme := pptxStreamAllocFreshThemePart(w.tplPkg)
					if err := writeThemePart(freshTheme); err != nil {
						return abort(err)
					}
					relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+freshTheme, "", w.tplPresPath)
					w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
					skipPresRelTypes[relTypeTheme] = true
					if w.tplDefaultMaster != "" {
						mRelTgt := pptxResolveRelativeTarget(w.tplDefaultMaster, "/"+freshTheme, "", w.tplDefaultMaster)
						w.ctx.sink.addPartRel(w.tplDefaultMaster, pptxStreamAllocNextPartRID(w.tplPkg, w.tplDefaultMaster), relTypeTheme, mRelTgt, "")
					}
				} else if err := writeThemePart(w.tplPresThemePath); err != nil {
					return abort(err)
				}
			default:
				freshTheme := pptxStreamAllocFreshThemePart(w.tplPkg)
				if err := writeThemePart(freshTheme); err != nil {
					return abort(err)
				}
				relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+freshTheme, "", w.tplPresPath)
				w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
				if w.tplDefaultMaster != "" {
					mRelTgt := pptxResolveRelativeTarget(w.tplDefaultMaster, "/"+freshTheme, "", w.tplDefaultMaster)
					w.ctx.sink.addPartRel(w.tplDefaultMaster, pptxStreamAllocNextPartRID(w.tplPkg, w.tplDefaultMaster), relTypeTheme, mRelTgt, "")
				}
			}
		}
		if w.tplPresPropsDirty {
			ppPart := w.tplPresPropsPath
			if ppPart == "" {
				ppPart = "ppt/presProps.xml"
			}
			if err := w.ctx.sink.addPart(ppPart, pptxCTPresProps, pptxBuildPresPropsXML(w.presProps)); err != nil {
				return abort(err)
			}
			relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+ppPart, "", w.tplPresPath)
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypePresProps, relTgt, "")
			managedParts[normalizeOPCPartName(ppPart)] = true
			skipPresRelTypes[pptxRelTypePresProps] = true
		}
		if w.tplViewPropsDirty {
			vpPart := w.tplViewPropsPath
			if vpPart == "" {
				vpPart = "ppt/viewProps.xml"
			}
			if err := w.ctx.sink.addPart(vpPart, pptxCTViewProps, pptxBuildViewPropsXML(w.viewProps)); err != nil {
				return abort(err)
			}
			relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+vpPart, "", w.tplPresPath)
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypeViewProps, relTgt, "")
			managedParts[normalizeOPCPartName(vpPart)] = true
			skipPresRelTypes[pptxRelTypeViewProps] = true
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
		if w.tplSlidesDirty {
			skipPresRelTypes[pptxRelTypeSlide] = true
			for _, sl := range w.tplSlides {
				if sl.isOrig && sl.rid != "" && sl.origRel.Target != "" {
					w.sw.AddPartRel(w.tplPresPath, sl.rid, sl.origRel.Type, sl.origRel.Target, sl.origRel.TargetMode)
				}
			}
		}
		entries := make([]pptxPresSlideEntry, len(w.tplSlides))
		for i, sl := range w.tplSlides {
			entries[i] = pptxPresSlideEntry{id: sl.id, rid: sl.rid}
		}
		patchSpec := pptxPresPatchSpec{
			slideEntries:    entries,
			updateSections:  w.tplSectionsDirty || (len(w.sections) > 0 && w.tplSlidesDirty),
			sections:        w.sections,
			updateCustShows: w.tplCustShowsDirty || (len(w.customShows) > 0 && w.tplSlidesDirty),
			customShows:     w.customShows,
			updateSize:      w.tplSizeDirty,
			width:           w.width,
			height:          w.height,
			sizeType:        w.sizeType,
			updateNotesSize: w.tplNotesSizeDirty,
			notesWidth:      w.notesWidth,
			notesHeight:     w.notesHeight,
			updateFirstNum:  w.tplFirstNumDirty,
			firstSlideNum:   w.firstSlideNum,
			updateEmbFonts:  len(embFontXML) > 0,
			embeddedFontXML: embFontXML,
			updateProt:      w.tplProtDirty,
			prot:            w.protection,
		}
		patchedPres, ok := pptxPatchPresentationXML(w.tplOrigPresXML, patchSpec)
		if !ok {
			patchedPres = w.tplOrigPresXML
		}
		if err := w.sw.AddPart(w.tplPresPath, w.tplPresCT, patchedPres); err != nil {
			return abort(err)
		}
		w.sw.AddRootRel("rId1", relTypeOfficeDocument, w.tplPresPath)
		if err := w.sw.mergePreservedPartRels(w.tplPkg, w.tplPresPath, skipPresRelTypes); err != nil {
			return abort(err)
		}
		liveSlideRIDs := make(map[string]bool, len(w.tplSlides))
		for _, sl := range w.tplSlides {
			if sl.rid != "" {
				liveSlideRIDs[sl.rid] = true
			}
		}
		presRelKey := cleanOPCPartPath(w.tplPresPath)
		if curRels := w.sw.partRels[presRelKey]; len(curRels) > 0 {
			filtered := curRels[:0]
			for _, r := range curRels {
				if dropPresRelIDs[r.ID] {
					continue
				}
				if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") && !liveSlideRIDs[r.ID] {
					continue
				}
				filtered = append(filtered, r)
			}
			w.sw.partRels[presRelKey] = filtered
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
		for _, m := range w.masters {
			if m == nil {
				continue
			}
			for _, ph := range m.Placeholders {
				pptxCollectSingleElementRunes(ph, w.usedRunes)
			}
			for i := range m.Elements {
				pptxCollectSingleElementRunes(&m.Elements[i], w.usedRunes)
			}
			for _, lay := range m.Layouts {
				if lay == nil {
					continue
				}
				for _, ph := range lay.Placeholders {
					pptxCollectSingleElementRunes(ph, w.usedRunes)
				}
				for i := range lay.Elements {
					pptxCollectSingleElementRunes(&lay.Elements[i], w.usedRunes)
				}
			}
		}
		if w.notesMaster != nil {
			for _, ph := range w.notesMaster.Placeholders {
				pptxCollectSingleElementRunes(ph, w.usedRunes)
			}
			for i := range w.notesMaster.Elements {
				pptxCollectSingleElementRunes(&w.notesMaster.Elements[i], w.usedRunes)
			}
		}
		if w.handoutMaster != nil {
			for _, ph := range w.handoutMaster.Placeholders {
				pptxCollectSingleElementRunes(ph, w.usedRunes)
			}
			for i := range w.handoutMaster.Elements {
				pptxCollectSingleElementRunes(&w.handoutMaster.Elements[i], w.usedRunes)
			}
		}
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
			usedRunes:           w.usedRunes,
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

// BytesWritten 返回实际已写入底层目标Writer的总字节数（含写错或Abort中止前已落盘字节）
// 返回: int64 已写入字节数
func (w *PresentationStreamWriter) BytesWritten() int64 {
	if w == nil {
		return 0
	}
	if w.sink != nil && w.sink.outCW != nil && w.sink.outCW.n > w.bytesWritten {
		return w.sink.outCW.n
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
	return r.ReadSlideContext(context.Background(), index)
}

// ReadSlideContext 携带Context按需独立解析并返回指定0基索引的单张幻灯片而不永久驻留提供者缓存
// 入参: ctx 取消Context，nil采用Background, index 0基幻灯片索引
// 返回: *Slide 幻灯片模型, error 状态、取消、格式、越界或解析错误
func (r *Reader) ReadSlideContext(ctx context.Context, index int) (*Slide, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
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
