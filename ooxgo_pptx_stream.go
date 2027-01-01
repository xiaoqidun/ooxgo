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
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"sort"
	"strconv"
	"strings"
	"sync/atomic"

	"github.com/xiaoqidun/gfxgo"
)

// pptxOPCStreamAdapter 将流式opcStreamWriter适配为pptxOPCSink
type pptxOPCStreamAdapter struct {
	sw              *opcStreamWriter
	downgradeStrict bool
}

// pptxStreamSlideSlot 描述模板流式模式下单张幻灯片的逻辑顺序、sldId、关系ID、待写出模型及源部件信息
type pptxStreamSlideSlot struct {
	id           int64
	rid          string
	origPart     string
	partPath     string
	notesPart    string
	slideNum     int
	layoutTarget string
	origRel      opcRel
	isOrig       bool
	pending      *Slide
}

// pptxStreamEmbFontEntry 描述presentation.xml中单个<p:embeddedFont>家族及其四字形槽位关系ID
type pptxStreamEmbFontEntry struct {
	family    string
	fontTag   []byte
	styleRIDs [4]string
}

// PresentationStreamWriter 提供逐页即时压缩落盘的O(1)常数内存PPTX流式写出器
type PresentationStreamWriter struct {
	cfg                    writeConfig
	sink                   *ooxmlStreamSink
	sw                     *opcStreamWriter
	ctx                    *pptxWriteContext
	width                  float64
	height                 float64
	sizeType               string
	notesWidth             float64
	notesHeight            float64
	firstSlideNum          int
	theme                  *Theme
	masters                []*SlideMaster
	layoutTargets          map[*SlideLayout]string
	notesMaster            *SlideNotesMaster
	handoutMaster          *SlideHandoutMaster
	defaultTextStyle       *SlideTextStyle
	presProps              *PresentationProperties
	viewProps              *PresentationViewProperties
	tableStyles            []SlideTableStyleDef
	defaultTableStyleID    string
	sections               []SlideSection
	customShows            []PresentationCustomShow
	embeddedFonts          []PresentationEmbeddedFont
	usedRunes              map[rune]bool
	protection             *PresentationProtection
	slideCount             int
	slideRelIDs            []string
	tplMode                bool
	tplSrc                 *Reader
	tplReadHeld            atomic.Bool
	tplPkg                 *opcPackage
	tplPresPath            string
	tplPresDir             string
	tplPresCT              string
	tplOrigPresXML         []byte
	tplNextSlideNum        int
	tplNextNotesNum        int
	tplNextPresRID         int
	tplNextSlideID         int64
	tplUsedSlideIDs        map[int64]bool
	tplOrigSlideNorms      map[string]bool
	tplMaxThemeNum         int
	nextThemeOverrideIdx   int
	tplNextMasterNum       int
	tplNextLayoutNum       int
	tplNextMasterID        int64
	tplOrigMasterRelIDs    []string
	tplOrigMasterIDs       []int64
	tplAddedMasters        []*SlideMaster
	tplAddedMasterPaths    []string
	tplAddedMasterRIDs     []string
	tplAddedMasterIDs      []int64
	tplAddedLayoutPaths    map[*SlideLayout]string
	tplMastersDirty        bool
	tplDefaultLayout       string
	tplLayoutByName        map[string]string
	tplSlides              []pptxStreamSlideSlot
	tplRemovedOrigSlides   []string
	tplReplacedOrigPart    map[string]string
	tplDeletedOrigPart     map[string]bool
	tplDefaultMaster       string
	tplPresThemePath       string
	tplMasterThemePath     string
	tplNotesMasterPath     string
	tplHandoutMasterPath   string
	tplOtherThemeParts     map[string]bool
	tplPresPropsPath       string
	tplViewPropsPath       string
	tplLegacyAuthorsPath   string
	tplModernAuthorsPath   string
	tplSlidesDirty         bool
	tplWroteSlides         int
	tplStrictDisabled      bool
	tplDowngradeStrict     bool
	tplSizeDirty           bool
	tplNotesSizeDirty      bool
	tplFirstNumDirty       bool
	tplThemeDirty          bool
	tplNotesMasterDirty    bool
	tplHandoutMasterDirty  bool
	tplDefaultTxStyleDirty bool
	tplPresPropsDirty      bool
	tplViewPropsDirty      bool
	tplSectionsDirty       bool
	tplCustShowsDirty      bool
	tplProtDirty           bool
	bytesWritten           int64
	closed                 bool
	stickyErr              error
}

// SlideReader 提供逐页按需解析PPTX幻灯片的低内存流式读取迭代器
type SlideReader struct {
	r        *Reader
	prov     *pptxProvider
	readHeld atomic.Bool
	total    int
	next     int
	curIdx   int
	cur      *Slide
	err      error
	done     bool
	closed   bool
}

// NewPresentationStreamWriter 创建支持明文零拷贝与流式AES/Standard加密的PPTX流式写出器
// 入参: w 底层输出流, opts 可选写出配置项
// 返回: *PresentationStreamWriter 流式写出器实例, error 参数或初始化错误
func NewPresentationStreamWriter(w io.Writer, opts ...WriteOption) (*PresentationStreamWriter, error) {
	if w == nil {
		return nil, fmt.Errorf("%w: nil writer", ErrNilArgument)
	}
	cfg := applyWriteOptions(opts)
	if err := cfg.validate(); err != nil {
		clear(cfg.encryption.Password)
		return nil, err
	}
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		clear(cfg.encryption.Password)
		return nil, err
	}
	sw := newOPCStreamWriter(sink)
	sw.stripMacros = cfg.stripMacros
	if cfg.hasCompressionLevel {
		sw.setCompressionLevel(cfg.compressionLevel)
	}
	wctx := newPPTXWriteContext(&pptxOPCStreamAdapter{sw: sw})
	wctx.slideIDByNorm = make(map[string]int64)
	wctx.origSlideIDToFinal = make(map[int64]int64)
	wctx.resolveSlideJump = func(uri string) (string, bool) {
		if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 {
			part := "ppt/slides/slide" + strconv.Itoa(n) + ".xml"
			if sid := int64(pptxMinSlideID + n - 1); sid >= pptxMinSlideID && sid <= pptxMaxSlideID {
				wctx.slideIDByNorm[normalizeOPCPartName(part)] = sid
			}
			return part, true
		}
		return "", false
	}
	return &PresentationStreamWriter{
		cfg:           cfg,
		sink:          sink,
		sw:            sw,
		ctx:           wctx,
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
	if !src.acquireRead() {
		return nil, os.ErrClosed
	}
	readTransferred := false
	defer func() {
		if !readTransferred {
			src.releaseRead()
		}
	}()
	prov, ok := src.provider.(*pptxProvider)
	if !ok || prov == nil || prov.pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	if prov.presPath == "" || pptxIsStandaloneSlidePkg(prov.pkg, prov.presPath) {
		return nil, fmt.Errorf("%w: standalone slide cannot be used as presentation stream template", ErrUnsupportedFormat)
	}
	presPath := cleanOPCPartPath(prov.presPath)
	presDir := pptxPartDirPrefix(presPath)
	presDirLow := strings.ToLower(presDir)
	origPresXML, err := prov.pkg.readPart(presPath)
	if err != nil {
		return nil, err
	}
	presScanXML, err := prov.pkg.readXMLPartMCE(presPath)
	if err != nil {
		return nil, err
	}
	if !pptxIsPresentationRootXML(presScanXML) {
		return nil, fmt.Errorf("%w: template main part is not a presentation", ErrUnsupportedFormat)
	}
	presCT := prov.pkg.contentType(presPath)
	if presCT == "" {
		presCT = ctPPTMain
	}
	cfg := applyWriteOptions(opts)
	defer func() {
		if !readTransferred {
			clear(cfg.encryption.Password)
		}
	}()
	if err := cfg.validate(); err != nil {
		return nil, err
	}
	srcStrict := prov.pkg.isStrictOOXML()
	strictDisabled := pptxExplicitStrictDisabled(opts)
	downgradeStrict := srcStrict && strictDisabled && !cfg.strictConformance
	if srcStrict && !strictDisabled {
		cfg.strictConformance = true
	}
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return nil, err
	}
	sw := newOPCStreamWriter(sink)
	sw.stripMacros = cfg.stripMacros
	if cfg.hasCompressionLevel {
		sw.setCompressionLevel(cfg.compressionLevel)
	}
	wctx := newPPTXWriteContext(&pptxOPCStreamAdapter{sw: sw, downgradeStrict: downgradeStrict})
	wctx.setRootDir(presDir)
	wctx.hasPreservedPkg = true
	wctx.preservedPkg = prov.pkg
	pptxSeedWriteContextFromPkg(wctx, prov.pkg)
	origLegacyAuthors, origModernAuthors := pptxSeedCommentAuthorsFromPkg(wctx, prov.pkg, presPath)
	pool := newOPCMediaPool(presDir + "media/")
	pool.warmFromPackage(prov.pkg)
	wctx.mediaPool = pool
	if prov.notesMasterPath != "" {
		wctx.notesMasterTarget = cleanOPCPartPath(prov.notesMasterPath)
	}
	nextSlideNum := 1
	nextNotesNum := 1
	nextPresRID := 1
	maxThemeNum := 0
	maxThemeOverrideNum := 0
	nextMasterNum := 1
	nextLayoutNum := 1
	var nextMasterID int64 = 2147483648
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
		relLow := low
		if presDirLow != "" && strings.HasPrefix(low, presDirLow) {
			relLow = low[len(presDirLow):]
		} else if strings.HasPrefix(low, "ppt/") {
			relLow = low[4:]
		} else if presDirLow != "" {
			continue
		}
		base := strings.TrimSuffix(path.Base(low), path.Ext(low))
		switch {
		case strings.HasPrefix(relLow, "slides/slide") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "slide"); n >= nextSlideNum {
				nextSlideNum = n + 1
			}
		case strings.HasPrefix(relLow, "notesslides/notesslide") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "notesslide"); n >= nextNotesNum {
				nextNotesNum = n + 1
			}
		case strings.HasPrefix(relLow, "theme/themeoverride") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "themeoverride"); n > maxThemeOverrideNum {
				maxThemeOverrideNum = n
			}
		case strings.HasPrefix(relLow, "theme/theme") && !strings.HasPrefix(relLow, "theme/themeoverride") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "theme"); n > maxThemeNum {
				maxThemeNum = n
			}
		case strings.HasPrefix(relLow, "slidelayouts/") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "slidelayout"); n >= nextLayoutNum {
				nextLayoutNum = n + 1
			}
			layoutParts = append(layoutParts, cleanP)
		case strings.HasPrefix(relLow, "slidemasters/") && strings.HasSuffix(low, ".xml"):
			if n := extractTrailingNum(base, "slidemaster"); n >= nextMasterNum {
				nextMasterNum = n + 1
			}
		}
	}
	if maxThemeOverrideNum > wctx.themeOvrSeq {
		wctx.themeOvrSeq = maxThemeOverrideNum
	}
	nextThemeOverrideIdx := wctx.themeOvrSeq + 1
	sort.Strings(layoutParts)
	sampleSlidePart := presDir + "slides/slide1.xml"
	defaultLayout := "../slideLayouts/slideLayout1.xml"
	for i, lp := range layoutParts {
		relTgt := pptxResolveRelativeTarget(sampleSlidePart, "/"+lp, "", sampleSlidePart)
		if i == 0 {
			defaultLayout = relTgt
		}
		if mp := pptxFindRelBySuffix(prov.pkg, lp, pptxRelTypeSlideMaster, "/slideMaster"); mp != "" {
			m, merr := prov.pptxLoadMaster(mp)
			if merr != nil && pptxIsFatalPartErr(merr, prov.strict) {
				sink.Abort()
				return nil, merr
			}
			if merr == nil && m != nil && len(m.clrMap) > 0 {
				if wctx.layoutMasterClrMap == nil {
					wctx.layoutMasterClrMap = make(map[string]map[string]string)
				}
				wctx.layoutMasterClrMap[normalizeOPCPartName(lp)] = m.clrMap
			}
		}
		raw, rerr := prov.pkg.readXMLPartMCE(lp)
		if rerr != nil {
			if pptxIsFatalPartErr(rerr, prov.strict) {
				sink.Abort()
				return nil, rerr
			}
			continue
		}
		if len(raw) > 0 {
			sc := acquireXMLScanner(raw)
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
			releaseXMLScanner(sc)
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
	type tplRawSec struct {
		id  string
		nm  string
		ids []int64
	}
	type tplRawShow struct {
		id   uint32
		nm   string
		rids []string
	}
	var rawSecs []tplRawSec
	var rawShows []tplRawShow
	var tplSlides []pptxStreamSlideSlot
	var tplOrigMasterRelIDs []string
	var tplOrigMasterIDs []int64
	usedSlideIDs := make(map[int64]bool)
	origSlideNorms := make(map[string]bool)
	inSldMasterIdLst := false
	inSldIdLst := false
	inSectionLst := false
	curSecIdx := -1
	inCustShow := false
	curShowIdx := -1
	psc := acquireXMLScanner(presScanXML)
	defer releaseXMLScanner(psc)
	for psc.next() {
		switch psc.kind {
		case xmlStart, xmlSelfClose:
			switch string(psc.local) {
			case "sldMasterIdLst":
				if psc.kind == xmlStart {
					inSldMasterIdLst = true
				}
			case "sldMasterId":
				if inSldMasterIdLst {
					mid, _ := parseIntBytes(attrOrEmpty(psc, "id"))
					mrid := pptxAttrRID(psc)
					if mrid != "" {
						tplOrigMasterRelIDs = append(tplOrigMasterRelIDs, mrid)
						tplOrigMasterIDs = append(tplOrigMasterIDs, mid)
					}
					if mid >= nextMasterID {
						nextMasterID = mid + 1024
					}
				}
			case "sectionLst":
				if psc.kind == xmlStart {
					inSectionLst = true
				}
			case "section":
				if inSectionLst {
					rawSecs = append(rawSecs, tplRawSec{
						id: psc.attrValue("id"),
						nm: psc.attrValue("name"),
					})
					curSecIdx = len(rawSecs) - 1
				}
			case "sldIdLst":
				if psc.kind == xmlStart && !inSectionLst {
					inSldIdLst = true
				}
			case "sldId":
				if inSectionLst && curSecIdx >= 0 {
					if sid, ok := parseIntBytes(attrOrEmpty(psc, "id")); ok && sid > 0 {
						rawSecs[curSecIdx].ids = append(rawSecs[curSecIdx].ids, sid)
					}
				} else if inSldIdLst && !inSectionLst {
					sid, _ := parseIntBytes(attrOrEmpty(psc, "id"))
					rid := pptxAttrRID(psc)
					if sid >= pptxMinSlideID && sid <= pptxMaxSlideID {
						usedSlideIDs[sid] = true
						if sid >= nextSlideID {
							if sid < pptxMaxSlideID {
								nextSlideID = sid + 1
							} else {
								nextSlideID = pptxMinSlideID
							}
						}
					}
					rel := presRelByID[rid]
					origPart := ""
					if rel.Target != "" && !strings.EqualFold(rel.TargetMode, "External") {
						origPart = cleanOPCPartPath(prov.pkg.resolveTarget(presPath, rel.Target))
						if origNorm := normalizeOPCPartName(origPart); origNorm != "" {
							origSlideNorms[origNorm] = true
						}
					}
					tplSlides = append(tplSlides, pptxStreamSlideSlot{
						id:       sid,
						rid:      rid,
						origPart: origPart,
						partPath: origPart,
						origRel:  rel,
						isOrig:   true,
					})
				}
			case "custShow":
				idVal, _ := parseIntBytes(attrOrEmpty(psc, "id"))
				rawShows = append(rawShows, tplRawShow{
					id: uint32(max(idVal, 0)),
					nm: psc.attrValue("name"),
				})
				if psc.kind == xmlStart {
					inCustShow = true
					curShowIdx = len(rawShows) - 1
				}
			case "sld":
				if inCustShow && curShowIdx >= 0 {
					if rid := pptxAttrRID(psc); rid != "" {
						rawShows[curShowIdx].rids = append(rawShows[curShowIdx].rids, rid)
					}
				}
			}
		case xmlEnd:
			switch string(psc.local) {
			case "sldMasterIdLst":
				inSldMasterIdLst = false
			case "section":
				curSecIdx = -1
			case "sectionLst":
				inSectionLst = false
				curSecIdx = -1
			case "sldIdLst":
				if !inSectionLst {
					inSldIdLst = false
				}
			case "custShow":
				inCustShow = false
				curShowIdx = -1
			}
		}
	}
	tplIDToIdx := make(map[int64]int, len(tplSlides))
	tplRIDToIdx := make(map[string]int, len(tplSlides))
	for i, sl := range tplSlides {
		if sl.id > 0 {
			tplIDToIdx[sl.id] = i
		}
		if sl.rid != "" {
			tplRIDToIdx[sl.rid] = i
		}
	}
	var tplSections []SlideSection
	for _, rs := range rawSecs {
		sec := SlideSection{ID: rs.id, Name: rs.nm}
		for _, sid := range rs.ids {
			if idx, ok := tplIDToIdx[sid]; ok {
				sec.SlideIndices = append(sec.SlideIndices, idx)
			}
		}
		tplSections = append(tplSections, sec)
	}
	var tplCustShows []PresentationCustomShow
	for _, rc := range rawShows {
		cs := PresentationCustomShow{ID: rc.id, Name: rc.nm}
		for _, rid := range rc.rids {
			if idx, ok := tplRIDToIdx[rid]; ok {
				cs.SlideIndices = append(cs.SlideIndices, idx)
			}
		}
		tplCustShows = append(tplCustShows, cs)
	}
	for _, sid := range prov.slideIDs {
		if sid >= pptxMinSlideID && sid <= pptxMaxSlideID {
			usedSlideIDs[sid] = true
			if sid >= nextSlideID {
				if sid < pptxMaxSlideID {
					nextSlideID = sid + 1
				} else {
					nextSlideID = pptxMinSlideID
				}
			}
		}
	}
	for i := range tplSlides {
		if tplSlides[i].id < pptxMinSlideID || tplSlides[i].id > pptxMaxSlideID {
			if validID, verr := pptxAllocValidSlideID(0, &nextSlideID, usedSlideIDs); verr == nil {
				tplSlides[i].id = validID
			}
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
	if !pptxIsFinite(wPt) || wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := prov.height
	if !pptxIsFinite(hPt) || hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	nwPt := prov.notesWidth
	if !pptxIsFinite(nwPt) || nwPt <= 0 {
		nwPt = pptxDefaultNotesWidthPt
	}
	nhPt := prov.notesHeight
	if !pptxIsFinite(nhPt) || nhPt <= 0 {
		nhPt = pptxDefaultNotesHeightPt
	}
	firstNum := prov.firstSlideNum
	if firstNum < 0 {
		firstNum = 1
	}
	pw := &PresentationStreamWriter{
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
		sections:             tplSections,
		customShows:          tplCustShows,
		usedRunes:            make(map[rune]bool, 128),
		tplMode:              true,
		tplSrc:               src,
		tplPkg:               prov.pkg,
		tplPresPath:          presPath,
		tplPresDir:           presDir,
		tplPresCT:            presCT,
		tplOrigPresXML:       origPresXML,
		tplNextSlideNum:      nextSlideNum,
		tplNextNotesNum:      nextNotesNum,
		tplNextPresRID:       nextPresRID,
		tplNextSlideID:       nextSlideID,
		tplUsedSlideIDs:      usedSlideIDs,
		tplOrigSlideNorms:    origSlideNorms,
		tplMaxThemeNum:       maxThemeNum,
		nextThemeOverrideIdx: nextThemeOverrideIdx,
		tplNextMasterNum:     nextMasterNum,
		tplNextLayoutNum:     nextLayoutNum,
		tplNextMasterID:      nextMasterID,
		tplOrigMasterRelIDs:  tplOrigMasterRelIDs,
		tplOrigMasterIDs:     tplOrigMasterIDs,
		tplAddedLayoutPaths:  make(map[*SlideLayout]string),
		tplDefaultLayout:     defaultLayout,
		tplLayoutByName:      layoutByName,
		tplSlides:            tplSlides,
		tplReplacedOrigPart:  make(map[string]string),
		tplDeletedOrigPart:   make(map[string]bool),
		tplDefaultMaster:     defaultMaster,
		tplPresThemePath:     presThemePath,
		tplMasterThemePath:   masterThemePath,
		tplNotesMasterPath:   cleanOPCPartPath(prov.notesMasterPath),
		tplHandoutMasterPath: cleanOPCPartPath(prov.handoutMasterPath),
		tplOtherThemeParts:   otherThemeParts,
		tplPresPropsPath:     cleanOPCPartPath(prov.presPropsPath),
		tplViewPropsPath:     cleanOPCPartPath(prov.viewPropsPath),
		tplLegacyAuthorsPath: origLegacyAuthors,
		tplModernAuthorsPath: origModernAuthors,
		tplStrictDisabled:    strictDisabled,
		tplDowngradeStrict:   downgradeStrict,
	}
	pw.tplReadHeld.Store(true)
	readTransferred = true
	return pw, nil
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
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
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

// pptxStreamCollectTemplateRunes 从模板保留的幻灯片、母版、版式、备注、图表、SmartArt与批注部件提取全部用字以防止流式子集化漏字，并向上传播MCE致命错误
// 入参: pkg 模板OPC包, presPath 演示文稿主部件路径, slots 当前逻辑幻灯片槽位列表, orphans 被排除的孤儿部件集合, used 目标用字集合
// 返回: error MCE校验或深度超限致命错误
func pptxStreamCollectTemplateRunes(pkg *opcPackage, presPath string, slots []pptxStreamSlideSlot, orphans map[string]bool, used map[rune]bool) error {
	if pkg == nil || used == nil {
		return nil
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
	presDirLow := strings.ToLower(pptxPartDirPrefix(presPath))
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		norm := normalizeOPCPartName(cur)
		if norm == "" || visited[norm] || orphans[norm] {
			continue
		}
		visited[norm] = true
		if strings.HasSuffix(norm, ".xml") {
			relNorm := norm
			if presDirLow != "" && strings.HasPrefix(norm, presDirLow) {
				relNorm = norm[len(presDirLow):]
			} else if strings.HasPrefix(norm, "ppt/") {
				relNorm = norm[4:]
			}
			isChart := strings.HasPrefix(relNorm, "charts/")
			isTextPart := isChart ||
				strings.HasPrefix(relNorm, "slides/") ||
				strings.HasPrefix(relNorm, "slidemasters/") ||
				strings.HasPrefix(relNorm, "slidelayouts/") ||
				strings.HasPrefix(relNorm, "notesmasters/") ||
				strings.HasPrefix(relNorm, "handoutmasters/") ||
				strings.HasPrefix(relNorm, "notesslides/") ||
				strings.HasPrefix(relNorm, "diagrams/") ||
				strings.HasPrefix(relNorm, "comments/")
			if isTextPart {
				data, err := pkg.readXMLPartMCE(cur)
				if err != nil {
					if !errors.Is(err, ErrPartNotFound) {
						pkg.warn("parse", "mcePreprocessFailed", cur, err.Error())
						if errors.Is(err, ErrUnsupportedFormat) || errors.Is(err, ErrLimitExceeded) {
							return err
						}
					}
				} else if len(data) > 0 {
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
	return nil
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

// pptxStreamParseEmbeddedFontLstChecked 经MCE预处理后解析XML片段中的<embeddedFontLst>并上报MCE错误
// 入参: data 包含embeddedFontLst的XML字节, maxDepth 可选MCE最大嵌套深度（0默认，负值不限）
// 返回: []pptxStreamEmbFontEntry 解析后的内嵌字体条目列表, error MCE校验或深度超限错误
func pptxStreamParseEmbeddedFontLstChecked(data []byte, maxDepth int) ([]pptxStreamEmbFontEntry, error) {
	if len(data) == 0 {
		return nil, nil
	}
	var processed []byte
	var err error
	if maxDepth != 0 {
		processed, err = preprocessMCEXML(data, mceWithMaxDepth(maxDepth))
	} else {
		processed, err = preprocessMCEXML(data)
	}
	if err != nil {
		return nil, err
	}
	var out []pptxStreamEmbFontEntry
	sc := acquireXMLScanner(processed)
	defer releaseXMLScanner(sc)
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
	return out, nil
}

// pptxStreamMergeEmbeddedFontsXML 将模板原有<embeddedFontLst>与本会话新增内嵌字体按家族样式增量合并并计算被取代的旧字体关系与孤儿部件
// 入参: tplPkg 模板OPC包, presPart 演示文稿主部件路径, origPresXML 原presentation.xml字节, newEmbFontXML 本会话新写出的embeddedFontLst字节
// 返回: []byte 合并后的embeddedFontLst字节, map[string]bool 应从presentation.xml.rels剔除的旧字体rId集合, []string 可安全清理的旧孤儿字体规范化路径列表, error MCE预处理错误
func pptxStreamMergeEmbeddedFontsXML(tplPkg *opcPackage, presPart string, origPresXML, newEmbFontXML []byte) ([]byte, map[string]bool, []string, error) {
	if len(newEmbFontXML) == 0 {
		return nil, nil, nil, nil
	}
	maxDepth := 0
	if tplPkg != nil {
		maxDepth = tplPkg.maxDepth
	}
	origEntries, err := pptxStreamParseEmbeddedFontLstChecked(origPresXML, maxDepth)
	if err != nil {
		return nil, nil, nil, err
	}
	if len(origEntries) == 0 {
		return newEmbFontXML, nil, nil, nil
	}
	newEntries, err := pptxStreamParseEmbeddedFontLstChecked(newEmbFontXML, maxDepth)
	if err != nil {
		return nil, nil, nil, err
	}
	if len(newEntries) == 0 {
		return newEmbFontXML, nil, nil, nil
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
	return buf, deadRIDs, orphanParts, nil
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

// pptxStreamAllocFreshThemePartForWriter 分配不与源OPC包、已写出部件及保留主题集合碰撞的新主题路径
// 入参: baseDir 主目录前缀, pkg 源OPC包, sw 流式OPC写出器, managed 已受管部件规范路径集合
// 返回: string 新主题部件规范路径
func pptxStreamAllocFreshThemePartForWriter(baseDir string, pkg *opcPackage, sw *opcStreamWriter, managed map[string]bool) string {
	for i := 1; ; i++ {
		cand := fmt.Sprintf("%stheme/theme%d.xml", baseDir, i)
		norm := normalizeOPCPartName(cand)
		if pkg != nil && pkg.hasPart(cand) {
			continue
		}
		if sw != nil && sw.written[norm] {
			continue
		}
		if managed != nil && managed[norm] {
			continue
		}
		return cand
	}
}

// pptxStreamExpandProtectedParts 展开直接受保护源部件集合并纳入其沿源包关系图可达的全部次级子部件以防孤儿清理误删
// 入参: pkg 模板OPC包, reusedMedia 复用的媒体部件规范路径集合, preservedRefs 经由addRawRel引用的源部件规范路径集合
// 返回: map[string]bool 受保护的规范化小写源部件路径集合
func pptxStreamExpandProtectedParts(pkg *opcPackage, reusedMedia map[string]bool, preservedRefs map[string]bool) map[string]bool {
	out := make(map[string]bool, len(reusedMedia)+len(preservedRefs))
	for p := range reusedMedia {
		if norm := normalizeOPCPartName(p); norm != "" {
			out[norm] = true
		}
	}
	if len(preservedRefs) == 0 {
		return out
	}
	queue := make([]string, 0, len(preservedRefs))
	for p := range preservedRefs {
		if norm := normalizeOPCPartName(p); norm != "" && !out[norm] {
			out[norm] = true
			queue = append(queue, norm)
		}
	}
	if pkg == nil {
		return out
	}
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		rels, err := pkg.partRelsList(cur)
		if err != nil || len(rels) == 0 {
			continue
		}
		for _, r := range rels {
			if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
				continue
			}
			tgt := cleanOPCPartPath(pkg.resolveTarget(cur, r.Target))
			tnorm := normalizeOPCPartName(tgt)
			if tnorm != "" && !out[tnorm] {
				out[tnorm] = true
				queue = append(queue, tnorm)
			}
		}
	}
	return out
}

// pptxStreamCopyPreservedPartsContext 携带上下文从源OPC容器增量零解压透传未受管部件并严格沿用源包安全限额
// 入参: ctx 取消上下文, sw 流式OPC写出器, srcPkg 源OPC容器, managedParts 已受管部件路径集合, managedRootRelTypes 已受管根级关系类型集合
// 返回: error 取消、读取或透传错误
func pptxStreamCopyPreservedPartsContext(ctx context.Context, sw *opcStreamWriter, srcPkg *opcPackage, managedParts map[string]bool, managedRootRelTypes map[string]bool) error {
	if sw == nil || sw.closed {
		return os.ErrClosed
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return err
		}
	}
	if srcPkg == nil {
		return nil
	}
	for ext, ct := range srcPkg.defaultContentTypes() {
		if isOPCSignatureContentType(ct) {
			continue
		}
		if sw.stripMacros && isOPCMacroContentType(ct) {
			continue
		}
		if sw.stripPrinterSettings && isOPCPrinterSettingsContentType(ct) {
			continue
		}
		if _, exists := sw.defaults[ext]; !exists && ext != "" && ct != "" {
			sw.defaults[ext] = ct
		}
	}
	managedNorm := make(map[string]bool, len(managedParts))
	for k, v := range managedParts {
		if v {
			if norm := normalizeOPCPartName(k); norm != "" {
				managedNorm[norm] = true
			}
		}
	}
	customNorm := normalizeOPCPartName(opcCustomPropsPath(srcPkg))
	coreNorm := normalizeOPCPartName(opcCorePropsPath(srcPkg))
	appNorm := normalizeOPCPartName(opcAppPropsPath(srcPkg))
	clearAllProps := sw.hasProps && sw.props.isZero()
	for _, part := range srcPkg.listParts() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		norm := normalizeOPCPartName(part)
		if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) || srcPkg.isSignaturePart(norm) {
			continue
		}
		if sw.stripMacros && isOPCMacroPart(norm) {
			continue
		}
		if sw.stripPrinterSettings && isOPCPrinterSettingsPart(norm) {
			continue
		}
		if managedNorm[norm] || sw.written[norm] {
			continue
		}
		if clearAllProps && (norm == "docprops/core.xml" || norm == "docprops/app.xml" || norm == "docprops/custom.xml" || (coreNorm != "" && norm == coreNorm) || (appNorm != "" && norm == appNorm) || (customNorm != "" && norm == customNorm)) {
			continue
		}
		if sw.hasProps && (norm == "docprops/custom.xml" || (customNorm != "" && norm == customNorm)) {
			raw, rerr := srcPkg.readXMLPartMCE(part)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				return rerr
			}
			if rerr == nil && len(raw) > 0 {
				cp, cerr := parseCustomPropsXMLStrictWithDepth(raw, srcPkg.maxDepth)
				if cerr != nil {
					return cerr
				}
				sw.props.Custom = mergeCustomPropsWithLabels(cp, true, sw.props.Custom, nil)
			}
			continue
		}
		ct := srcPkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := sw.defaults[ext]; !ok {
				ct = srcPkg.contentType(part)
			}
		}
		if (sw.stripMacros && isOPCMacroContentType(ct)) || (sw.stripPrinterSettings && isOPCPrinterSettingsContentType(ct)) {
			ct = "application/octet-stream"
		}
		if srcPkg.fastZip != nil {
			if fidx, fok := srcPkg.fastZip.lookup(norm); fok {
				if err := sw.copyFastEntryBounded(srcPkg.fastZip, fidx, part, ct, srcPkg); err != nil {
					return err
				}
			} else {
				data, err := srcPkg.readPart(part)
				if err != nil {
					return err
				}
				if err := sw.AddPart(part, ct, data); err != nil {
					return err
				}
			}
		} else if zf, ok := srcPkg.files[norm]; ok && zf != nil {
			if err := sw.copyZipFileBounded(zf, part, ct, srcPkg); err != nil {
				return err
			}
		} else {
			data, err := srcPkg.readPart(part)
			if err != nil {
				return err
			}
			if err := sw.AddPart(part, ct, data); err != nil {
				return err
			}
		}
		if err := sw.mergePreservedPartRels(srcPkg, part, nil); err != nil {
			return err
		}
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return err
		}
	}
	return sw.mergePreservedPartRels(srcPkg, "", managedRootRelTypes)
}

// pptxStreamCopyPreservedPartsTransitionalContext 携带上下文在降级Strict模板至Transitional时透传未受管部件并沿用源包安全限额
// 入参: ctx 取消上下文, sw 流式OPC写出器, srcPkg 源OPC容器, managedParts 已受管部件路径集合, managedRootRelTypes 已受管根级关系类型集合
// 返回: error 读取、取消或写出错误
func pptxStreamCopyPreservedPartsTransitionalContext(ctx context.Context, sw *opcStreamWriter, srcPkg *opcPackage, managedParts map[string]bool, managedRootRelTypes map[string]bool) error {
	if sw == nil || sw.closed {
		return os.ErrClosed
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return err
		}
	}
	if srcPkg == nil {
		return nil
	}
	for ext, ct := range srcPkg.defaultContentTypes() {
		if isOPCSignatureContentType(ct) {
			continue
		}
		if sw.stripMacros && isOPCMacroContentType(ct) {
			continue
		}
		if sw.stripPrinterSettings && isOPCPrinterSettingsContentType(ct) {
			continue
		}
		if _, exists := sw.defaults[ext]; !exists && ext != "" && ct != "" {
			sw.defaults[ext] = ct
		}
	}
	managedNorm := make(map[string]bool, len(managedParts))
	for k, v := range managedParts {
		if v {
			if norm := normalizeOPCPartName(k); norm != "" {
				managedNorm[norm] = true
			}
		}
	}
	customNorm := normalizeOPCPartName(opcCustomPropsPath(srcPkg))
	coreNorm := normalizeOPCPartName(opcCorePropsPath(srcPkg))
	appNorm := normalizeOPCPartName(opcAppPropsPath(srcPkg))
	clearAllProps := sw.hasProps && sw.props.isZero()
	for _, part := range srcPkg.listParts() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		norm := normalizeOPCPartName(part)
		if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) || srcPkg.isSignaturePart(norm) {
			continue
		}
		if sw.stripMacros && isOPCMacroPart(norm) {
			continue
		}
		if sw.stripPrinterSettings && isOPCPrinterSettingsPart(norm) {
			continue
		}
		if managedNorm[norm] || sw.written[norm] {
			continue
		}
		if clearAllProps && (norm == "docprops/core.xml" || norm == "docprops/app.xml" || norm == "docprops/custom.xml" || (coreNorm != "" && norm == coreNorm) || (appNorm != "" && norm == appNorm) || (customNorm != "" && norm == customNorm)) {
			continue
		}
		if sw.hasProps && (norm == "docprops/custom.xml" || (customNorm != "" && norm == customNorm)) {
			raw, rerr := srcPkg.readXMLPartMCE(part)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				return rerr
			}
			if rerr == nil && len(raw) > 0 {
				cp, cerr := parseCustomPropsXMLStrictWithDepth(raw, srcPkg.maxDepth)
				if cerr != nil {
					return cerr
				}
				sw.props.Custom = mergeCustomPropsWithLabels(cp, true, sw.props.Custom, nil)
			}
			continue
		}
		ct := srcPkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := sw.defaults[ext]; !ok {
				ct = srcPkg.contentType(part)
			}
		}
		if (sw.stripMacros && isOPCMacroContentType(ct)) || (sw.stripPrinterSettings && isOPCPrinterSettingsContentType(ct)) {
			ct = "application/octet-stream"
		}
		effCT := ct
		if effCT == "" {
			effCT = srcPkg.contentType(part)
		}
		if isOPCXMLPart(part, effCT) {
			data, err := srcPkg.readPart(part)
			if err != nil {
				return err
			}
			data, _ = pptxConvertXMLPartToTransitional(data, false)
			if err := sw.AddPart(part, ct, data); err != nil {
				return err
			}
		} else if srcPkg.fastZip != nil {
			if fidx, fok := srcPkg.fastZip.lookup(norm); fok {
				if err := sw.copyFastEntryBounded(srcPkg.fastZip, fidx, part, ct, srcPkg); err != nil {
					return err
				}
			} else {
				data, err := srcPkg.readPart(part)
				if err != nil {
					return err
				}
				if err := sw.AddPart(part, ct, data); err != nil {
					return err
				}
			}
		} else if zf, ok := srcPkg.files[norm]; ok && zf != nil {
			if err := sw.copyZipFileBounded(zf, part, ct, srcPkg); err != nil {
				return err
			}
		} else {
			data, err := srcPkg.readPart(part)
			if err != nil {
				return err
			}
			if err := sw.AddPart(part, ct, data); err != nil {
				return err
			}
		}
		if err := sw.mergePreservedPartRels(srcPkg, part, nil); err != nil {
			return err
		}
	}
	if err := sw.mergePreservedPartRels(srcPkg, "", managedRootRelTypes); err != nil {
		return err
	}
	sw.rootRels, _ = pptxDowngradeStrictRels(sw.rootRels)
	for rp, rels := range sw.partRels {
		sw.partRels[rp], _ = pptxDowngradeStrictRels(rels)
	}
	return nil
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
		layouts := make([]*SlideLayout, 0, len(m.Layouts))
		for _, ly := range m.Layouts {
			if ly != nil {
				layouts = append(layouts, ly)
			}
		}
		if len(layouts) == 0 {
			layouts = []*SlideLayout{{Name: "Blank", Type: "blank"}}
		}
		for _, ly := range layouts {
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

// pptxStreamCollectReachableParts 在关闭原包部件透传时计算模板最终演示文稿必需引用的活跃源部件集合
// 入参: pkg 模板OPC包, presPath 演示文稿主部件路径, liveSlots 存活幻灯片槽位列表, skipPresRelTypes 跳过的主部件关系类型集合, dropPresRelIDs 跳过的主部件关系ID集合
// 返回: map[string]bool 必需保留的规范化小写源部件路径集合
func pptxStreamCollectReachableParts(pkg *opcPackage, presPath string, liveSlots []pptxStreamSlideSlot, skipPresRelTypes map[string]bool, dropPresRelIDs map[string]bool) map[string]bool {
	reach := make(map[string]bool)
	if pkg == nil {
		return reach
	}
	liveSlideParts := make(map[string]bool, len(liveSlots))
	var queue []string
	for _, sl := range liveSlots {
		if sl.isOrig && sl.origPart != "" {
			norm := normalizeOPCPartName(sl.origPart)
			if norm != "" {
				liveSlideParts[norm] = true
				queue = append(queue, sl.origPart)
			}
		}
	}
	isCorePresRel := func(relType string) bool {
		return pptxRelMatches(relType, pptxRelTypeSlideMaster, "/slideMaster") ||
			pptxRelMatches(relType, pptxRelTypeNotesMaster, "/notesMaster") ||
			pptxRelMatches(relType, pptxRelTypeHandoutMaster, "/handoutMaster") ||
			pptxRelMatches(relType, relTypeTheme, "/theme") ||
			pptxRelMatches(relType, pptxRelTypePresProps, "/presProps") ||
			pptxRelMatches(relType, pptxRelTypeViewProps, "/viewProps") ||
			pptxRelMatches(relType, pptxRelTypeTableStyles, "/tableStyles") ||
			pptxRelMatches(relType, pptxRelTypeFont, "/font") ||
			pptxRelMatches(relType, pptxRelTypeCommentAuthors, "/commentAuthors") ||
			pptxRelMatches(relType, pptxRelTypeModernAuthors, "/authors") ||
			pptxRelMatches(relType, relTypeImage, "/image")
	}
	if presRels, err := pkg.partRelsList(presPath); err == nil {
		for _, r := range presRels {
			if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			if dropPresRelIDs[r.ID] || skipPresRelTypes[r.Type] {
				continue
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
				continue
			}
			if !isCorePresRel(r.Type) {
				continue
			}
			if tgt := cleanOPCPartPath(pkg.resolveTarget(presPath, r.Target)); tgt != "" {
				queue = append(queue, tgt)
			}
		}
	}
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		norm := normalizeOPCPartName(cur)
		if norm == "" || reach[norm] {
			continue
		}
		reach[norm] = true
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
			if tnorm == "" || reach[tnorm] {
				continue
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") && !liveSlideParts[tnorm] {
				continue
			}
			queue = append(queue, tgt)
		}
	}
	return reach
}

// addPart 将部件字节流式写入底层opcStreamWriter
// 入参: name 部件路径, contentType 内容类型, data 部件字节数据
// 返回: error 写入错误
func (a *pptxOPCStreamAdapter) addPart(name, contentType string, data []byte) error {
	if a.downgradeStrict && isOPCXMLPart(name, contentType) {
		data, _ = pptxConvertXMLPartToTransitional(data, false)
	}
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
	if a.downgradeStrict {
		relType = pptxDowngradeStrictRelType(relType)
	}
	a.sw.AddRootRel(id, relType, target)
}

// addPartRel 向流式opcStreamWriter添加带可选TargetMode的部件局部关系
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或URI, targetMode 目标模式
func (a *pptxOPCStreamAdapter) addPartRel(part, id, relType, target, targetMode string) {
	if a.downgradeStrict {
		relType = pptxDowngradeStrictRelType(relType)
	}
	a.sw.AddPartRel(part, id, relType, target, targetMode)
}

// isClosedOrUninit 判断流式写出器是否为空、已关闭或未通过构造函数初始化（零值安全防护）
// 返回: bool 是否不可用
func (w *PresentationStreamWriter) isClosedOrUninit() bool {
	return w == nil || w.closed || w.sw == nil || w.sink == nil || w.ctx == nil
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

// releaseTplRead 幂等释放模板流式写出器持有的源Reader读引用计数
func (w *PresentationStreamWriter) releaseTplRead() {
	if w == nil {
		return
	}
	if w.tplReadHeld.CompareAndSwap(true, false) && w.tplSrc != nil {
		w.tplSrc.releaseRead()
	}
}

// SetSize 设置流式演示文稿幻灯片逻辑宽高（单位pt，新建模式须在写入首张幻灯片前调用，模板模式可随时修补presentation.xml尺寸）
// 入参: wPt 幻灯片宽度(pt), hPt 幻灯片高度(pt)
// 返回: error 状态或尺寸非法错误
func (w *PresentationStreamWriter) SetSize(wPt, hPt float64) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode && w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set slide size after %d slide(s) written", w.slideCount))
	}
	if !pptxIsFinite(wPt) || wPt <= 0 || !pptxIsFinite(hPt) || hPt <= 0 {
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
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !pptxIsFinite(wPt) || wPt <= 0 || !pptxIsFinite(hPt) || hPt <= 0 {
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
// 入参: num 起始页码（必须大于等于0）
// 返回: error 状态或参数非法错误
func (w *PresentationStreamWriter) SetFirstSlideNum(num int) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if num < 0 {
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
	if w.isClosedOrUninit() {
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

// AddMaster 向新建流式演示文稿注册一个幻灯片母版（须在写入首张幻灯片前调用，模板模式不支持请使用AddTemplateMaster）
// 入参: master 幻灯片母版模型指针
// 返回: int 已注册母版0基索引, error 状态或参数错误
func (w *PresentationStreamWriter) AddMaster(master *SlideMaster) (int, error) {
	if w.isClosedOrUninit() {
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
		validCount := 0
		for _, ly := range existing.Layouts {
			if ly != nil {
				validCount++
			}
		}
		if validCount == 0 {
			layoutSeq++
		} else {
			layoutSeq += validCount
		}
	}
	cloned := pptxCloneSlideMasterPtr(master)
	if w.layoutTargets == nil {
		w.layoutTargets = make(map[*SlideLayout]string)
	}
	addedLayouts := 0
	for i, origLy := range master.Layouts {
		if origLy == nil {
			continue
		}
		addedLayouts++
		layoutSeq++
		target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
		w.layoutTargets[origLy] = target
		if i < len(cloned.Layouts) && cloned.Layouts[i] != nil {
			w.layoutTargets[cloned.Layouts[i]] = target
		}
		if len(cloned.ColorMap) > 0 {
			if w.ctx.layoutMasterClrMap == nil {
				w.ctx.layoutMasterClrMap = make(map[string]map[string]string)
			}
			w.ctx.layoutMasterClrMap[normalizeOPCPartName(fmt.Sprintf("ppt/slideLayouts/slideLayout%d.xml", layoutSeq))] = cloned.ColorMap
		}
	}
	if addedLayouts == 0 {
		layoutSeq++
	}
	w.masters = append(w.masters, cloned)
	return len(w.masters) - 1, nil
}

// AddTemplateMaster 向模板流式演示文稿追加新母版与关联版式（非模板模式自动委托AddMaster）
// 入参: master 幻灯片母版模型指针
// 返回: int 追加后的母版0基索引, error 状态或参数错误
func (w *PresentationStreamWriter) AddTemplateMaster(master *SlideMaster) (int, error) {
	if w.isClosedOrUninit() {
		return -1, os.ErrClosed
	}
	if w.stickyErr != nil {
		return -1, w.stickyErr
	}
	if master == nil {
		return -1, w.fail(ErrNilArgument)
	}
	if !w.tplMode {
		return w.AddMaster(master)
	}
	cloned := pptxCloneSlideMasterPtr(master)
	mNum := w.tplNextMasterNum
	w.tplNextMasterNum++
	masterPart := fmt.Sprintf("%sslideMasters/slideMaster%d.xml", w.tplPresDir, mNum)
	masterRID := "rId" + strconv.Itoa(w.tplNextPresRID)
	w.tplNextPresRID++
	masterID := w.tplNextMasterID
	if masterID < 2147483648 {
		masterID = 2147483648
	}
	w.tplNextMasterID = masterID + 1024
	if w.layoutTargets == nil {
		w.layoutTargets = make(map[*SlideLayout]string)
	}
	if w.tplAddedLayoutPaths == nil {
		w.tplAddedLayoutPaths = make(map[*SlideLayout]string)
	}
	if w.tplLayoutByName == nil {
		w.tplLayoutByName = make(map[string]string)
	}
	sampleSlidePart := w.tplPresDir + "slides/slide1.xml"
	regLayout := func(origLy, clonedLy *SlideLayout) {
		lNum := w.tplNextLayoutNum
		w.tplNextLayoutNum++
		lp := fmt.Sprintf("%sslideLayouts/slideLayout%d.xml", w.tplPresDir, lNum)
		relTgt := pptxResolveRelativeTarget(sampleSlidePart, "/"+lp, "", sampleSlidePart)
		if origLy != nil {
			w.layoutTargets[origLy] = relTgt
		}
		if clonedLy != nil {
			w.layoutTargets[clonedLy] = relTgt
			w.tplAddedLayoutPaths[clonedLy] = lp
			if nm := strings.ToLower(strings.TrimSpace(clonedLy.Name)); nm != "" {
				w.tplLayoutByName[nm] = relTgt
			}
			if tp := strings.ToLower(strings.TrimSpace(clonedLy.Type)); tp != "" {
				if _, exists := w.tplLayoutByName[tp]; !exists {
					w.tplLayoutByName[tp] = relTgt
				}
			}
		}
		if len(cloned.ColorMap) > 0 {
			if w.ctx.layoutMasterClrMap == nil {
				w.ctx.layoutMasterClrMap = make(map[string]map[string]string)
			}
			w.ctx.layoutMasterClrMap[normalizeOPCPartName(lp)] = cloned.ColorMap
		}
	}
	addedLayouts := 0
	for i, origLy := range master.Layouts {
		if origLy == nil {
			continue
		}
		var clonedLy *SlideLayout
		if i < len(cloned.Layouts) {
			clonedLy = cloned.Layouts[i]
		}
		regLayout(origLy, clonedLy)
		addedLayouts++
	}
	if addedLayouts == 0 {
		defLy := &SlideLayout{Name: "Blank", Type: "blank"}
		cloned.Layouts = []*SlideLayout{defLy}
		regLayout(nil, defLy)
	}
	w.tplAddedMasters = append(w.tplAddedMasters, cloned)
	w.tplAddedMasterPaths = append(w.tplAddedMasterPaths, masterPart)
	w.tplAddedMasterRIDs = append(w.tplAddedMasterRIDs, masterRID)
	w.tplAddedMasterIDs = append(w.tplAddedMasterIDs, masterID)
	w.tplMastersDirty = true
	return len(w.tplOrigMasterRelIDs) + len(w.tplAddedMasters) - 1, nil
}

// SetMasters 整体替换流式演示文稿的幻灯片母版列表（须在写入首张幻灯片前调用）
// 入参: masters 幻灯片母版指针切片
// 返回: error 状态或模板模式不支持错误
func (w *PresentationStreamWriter) SetMasters(masters []*SlideMaster) error {
	if w.isClosedOrUninit() {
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
	w.ctx.layoutMasterClrMap = nil
	layoutSeq := 0
	for _, m := range masters {
		if m == nil {
			continue
		}
		cloned := pptxCloneSlideMasterPtr(m)
		validCount := 0
		for i, origLy := range m.Layouts {
			if origLy == nil {
				continue
			}
			validCount++
			layoutSeq++
			target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
			w.layoutTargets[origLy] = target
			if i < len(cloned.Layouts) && cloned.Layouts[i] != nil {
				w.layoutTargets[cloned.Layouts[i]] = target
			}
			if len(cloned.ColorMap) > 0 {
				if w.ctx.layoutMasterClrMap == nil {
					w.ctx.layoutMasterClrMap = make(map[string]map[string]string)
				}
				w.ctx.layoutMasterClrMap[normalizeOPCPartName(fmt.Sprintf("ppt/slideLayouts/slideLayout%d.xml", layoutSeq))] = cloned.ColorMap
			}
		}
		if validCount == 0 {
			layoutSeq++
		}
		w.masters = append(w.masters, cloned)
	}
	return nil
}

// SetNotesMaster 设置流式演示文稿备注母版（新建模式须在写首张幻灯片前调用，模板模式写页后禁止置nil破坏已写页关系）
// 入参: nm 备注母版模型指针
// 返回: error 关闭或写页后状态错误
func (w *PresentationStreamWriter) SetNotesMaster(nm *SlideNotesMaster) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode && w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set notes master after %d slide(s) written", w.slideCount))
	}
	if w.tplMode && nm == nil && (w.slideCount > 0 || w.tplWroteSlides > 0) {
		return w.fail(fmt.Errorf("cannot clear notes master after slide(s) written in template stream mode"))
	}
	w.notesMaster = pptxCloneNotesMasterPtr(nm)
	if w.notesMaster != nil && w.ctx != nil {
		if w.tplMode && w.tplNotesMasterPath != "" {
			w.ctx.notesMasterTarget = w.tplNotesMasterPath
		} else if w.tplMode {
			w.ctx.notesMasterTarget = w.tplPresDir + "notesMasters/notesMaster1.xml"
		} else {
			w.ctx.notesMasterTarget = "ppt/notesMasters/notesMaster1.xml"
		}
	} else if w.ctx != nil {
		w.ctx.notesMasterTarget = ""
	}
	if w.tplMode {
		w.tplNotesMasterDirty = true
	}
	return nil
}

// SetHandoutMaster 设置流式演示文稿讲义母版（新建与模板模式均支持）
// 入参: hm 讲义母版模型指针
// 返回: error 关闭或状态错误
func (w *PresentationStreamWriter) SetHandoutMaster(hm *SlideHandoutMaster) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.handoutMaster = pptxCloneHandoutMasterPtr(hm)
	if w.tplMode {
		w.tplHandoutMasterDirty = true
	}
	return nil
}

// SetDefaultTextStyle 设置流式演示文稿全局默认文本样式<p:defaultTextStyle>（新建与模板模式均支持）
// 入参: ts 默认文本样式链指针
// 返回: error 关闭或状态错误
func (w *PresentationStreamWriter) SetDefaultTextStyle(ts *SlideTextStyle) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.defaultTextStyle = pptxCloneTextStylePtr(ts)
	if w.tplMode {
		w.tplDefaultTxStyleDirty = true
	}
	return nil
}

// SetPresentationProperties 设置流式演示文稿放映属性(ppt/presProps.xml，新建与模板模式均支持)
// 入参: pp 演示属性模型指针
// 返回: error 状态错误
func (w *PresentationStreamWriter) SetPresentationProperties(pp *PresentationProperties) error {
	if w.isClosedOrUninit() {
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
func (w *PresentationStreamWriter) SetViewProperties(vp *PresentationViewProperties) error {
	if w.isClosedOrUninit() {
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
func (w *PresentationStreamWriter) SetTableStyles(styles []SlideTableStyleDef, defaultID string) error {
	if w.isClosedOrUninit() {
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
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if font.Family == "" || len(font.Data) == 0 {
		return w.fail(ErrNilArgument)
	}
	ef := PresentationEmbeddedFont{
		Family: font.Family,
		Style:  font.Style,
		Data:   bytes.Clone(font.Data),
		Subset: font.Subset,
	}
	w.embeddedFonts = append(w.embeddedFonts, ef)
	if w.ctx != nil {
		w.ctx.embeddedFonts = append(w.ctx.embeddedFonts, ef)
		w.ctx.svgFontInit = false
		w.ctx.svgFontCat = nil
	}
	return nil
}

// AddSection 向流式演示文稿追加一个幻灯片分节定义（新建与模板模式均支持）
// 入参: name 分节名称, slideIndices 归属该分节的0基幻灯片索引列表
// 返回: error 状态错误
func (w *PresentationStreamWriter) AddSection(name string, slideIndices ...int) error {
	if w.isClosedOrUninit() {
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

// AddCustomShow 向流式演示文稿追加一个自定义放映方案（防uint32回绕重复，新建与模板模式均支持）
// 入参: name 自定义放映名称, slideIndices 放映包含的0基幻灯片索引列表
// 返回: error 状态或ID耗尽错误
func (w *PresentationStreamWriter) AddCustomShow(name string, slideIndices ...int) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	nextID, ok := pptxAllocCustomShowID(w.customShows)
	if !ok {
		return w.fail(fmt.Errorf("%w: exhausted custom show IDs", ErrOutOfRange))
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.customShows = append(w.customShows, PresentationCustomShow{
		ID:           nextID,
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
	if w.isClosedOrUninit() {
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
	pw := cp.Password
	cp.Password = nil
	defer clear(pw)
	if len(cp.Hash.Hash) == 0 && cp.Hash.LegacyXOR == 0 && len(pw) > 0 {
		alg := cp.Hash.Algorithm
		if alg == "" {
			alg = "SHA-512"
		}
		spin := cp.Hash.SpinCount
		if spin <= 0 {
			spin = offCryptoDefaultSpinCount
		}
		ph, err := hashProtectionPassword(pw, alg, spin)
		if err != nil {
			return w.fail(err)
		}
		cp.Hash = ph
	}
	w.protection = cp
	if w.tplMode {
		w.tplProtDirty = true
	}
	return nil
}

// streamWriteTemplateSlide 内部辅助函数：为模板模式新幻灯片分配槽位并暂存深拷贝模型至CloseContext统一写出以杜绝删替页脏部件与跳转悬空rId
// 入参: slide 待写出幻灯片模型, layoutName 目标版式名, reuseID 可选复用的原sldId（超出合法范围时自动分配新ID）
// 返回: pptxStreamSlideSlot 新建幻灯片槽位, error 分配错误
func (w *PresentationStreamWriter) streamWriteTemplateSlide(slide Slide, layoutName string, reuseID int64) (pptxStreamSlideSlot, error) {
	sNum := w.tplNextSlideNum
	w.tplNextSlideNum++
	nNum := w.tplNextNotesNum
	w.tplNextNotesNum++
	slideRID := "rId" + strconv.Itoa(w.tplNextPresRID)
	w.tplNextPresRID++
	var slideID int64
	if reuseID >= pptxMinSlideID && reuseID <= pptxMaxSlideID {
		slideID = reuseID
		if w.tplUsedSlideIDs == nil {
			w.tplUsedSlideIDs = make(map[int64]bool)
		}
		w.tplUsedSlideIDs[slideID] = true
	} else {
		if w.tplUsedSlideIDs == nil {
			w.tplUsedSlideIDs = make(map[int64]bool)
		}
		var err error
		slideID, err = pptxAllocValidSlideID(0, &w.tplNextSlideID, w.tplUsedSlideIDs)
		if err != nil {
			return pptxStreamSlideSlot{}, w.fail(err)
		}
	}
	layoutTarget := w.tplDefaultLayout
	if slide.layoutRef != nil && len(w.layoutTargets) > 0 {
		if matched, ok := w.layoutTargets[slide.layoutRef]; ok && matched != "" {
			layoutTarget = matched
		}
	}
	if layoutTarget == w.tplDefaultLayout {
		if key := strings.ToLower(strings.TrimSpace(layoutName)); key != "" {
			if matched, ok := w.tplLayoutByName[key]; ok && matched != "" {
				layoutTarget = matched
			}
		}
	}
	slidePart := fmt.Sprintf("%sslides/slide%d.xml", w.tplPresDir, sNum)
	notesPart := fmt.Sprintf("%snotesSlides/notesSlide%d.xml", w.tplPresDir, nNum)
	cloned := pptxCloneSlide(slide)
	w.tplWroteSlides++
	return pptxStreamSlideSlot{
		id:           slideID,
		rid:          slideRID,
		partPath:     slidePart,
		notesPart:    notesPart,
		slideNum:     sNum,
		layoutTarget: layoutTarget,
		pending:      &cloned,
	}, nil
}

// DeleteSlide 在模板流式模式下按0基逻辑索引删除指定幻灯片并在封包时清理其独占孤儿部件
// 入参: index 0基逻辑幻灯片索引
// 返回: error 状态、非模板模式或越界错误
func (w *PresentationStreamWriter) DeleteSlide(index int) error {
	if w.isClosedOrUninit() {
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
	delParts := make([]string, 0, 2)
	if slot.isOrig && slot.origPart != "" {
		w.tplRemovedOrigSlides = append(w.tplRemovedOrigSlides, slot.origPart)
		delParts = append(delParts, normalizeOPCPartName(slot.origPart))
	}
	if slot.partPath != "" {
		delParts = append(delParts, normalizeOPCPartName(slot.partPath))
	}
	for _, dp := range delParts {
		if dp != "" {
			w.tplDeletedOrigPart[dp] = true
			delete(w.tplReplacedOrigPart, dp)
		}
	}
	for k, v := range w.tplReplacedOrigPart {
		vn := normalizeOPCPartName(v)
		for _, dp := range delParts {
			if dp != "" && vn == dp {
				delete(w.tplReplacedOrigPart, k)
				w.tplDeletedOrigPart[k] = true
				break
			}
		}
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
	if w.isClosedOrUninit() {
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
	oldParts := make([]string, 0, 2)
	if oldSlot.isOrig && oldSlot.origPart != "" {
		w.tplRemovedOrigSlides = append(w.tplRemovedOrigSlides, oldSlot.origPart)
		oldParts = append(oldParts, normalizeOPCPartName(oldSlot.origPart))
	}
	if oldSlot.partPath != "" {
		oldParts = append(oldParts, normalizeOPCPartName(oldSlot.partPath))
	}
	for _, op := range oldParts {
		if op != "" {
			w.tplReplacedOrigPart[op] = newSlot.partPath
			delete(w.tplDeletedOrigPart, op)
		}
	}
	for k, v := range w.tplReplacedOrigPart {
		vn := normalizeOPCPartName(v)
		for _, op := range oldParts {
			if op != "" && vn == op {
				w.tplReplacedOrigPart[k] = newSlot.partPath
				break
			}
		}
	}
	w.tplSlides[index] = newSlot
	w.tplSlidesDirty = true
	return nil
}

// InsertSlide 在模板流式模式下将新幻灯片流式写出并插入至指定0基逻辑索引位置（0..当前页数）
// 入参: index 0基插入位置索引, slide 新幻灯片模型
// 返回: error 状态、非模板模式、越界或写出错误
func (w *PresentationStreamWriter) InsertSlide(index int, slide Slide) error {
	if w.isClosedOrUninit() {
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

// MoveSlide 在模板流式模式下将指定0基逻辑索引处的幻灯片移动至目标0基索引位置并同步更新分节与自定义放映索引
// 入参: from 源0基逻辑幻灯片索引, to 目标0基逻辑索引
// 返回: error 状态、非模板模式或越界错误
func (w *PresentationStreamWriter) MoveSlide(from, to int) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode {
		return w.fail(fmt.Errorf("%w: MoveSlide requires template stream mode", errors.ErrUnsupported))
	}
	n := len(w.tplSlides)
	if from < 0 || from >= n || to < 0 || to >= n {
		return w.fail(fmt.Errorf("%w: slide move indices (%d -> %d) out of [0,%d)", ErrOutOfRange, from, to, n))
	}
	if from == to {
		return nil
	}
	slot := w.tplSlides[from]
	if from < to {
		copy(w.tplSlides[from:to], w.tplSlides[from+1:to+1])
	} else {
		copy(w.tplSlides[to+1:from+1], w.tplSlides[to:from])
	}
	w.tplSlides[to] = slot
	for i := range w.sections {
		w.sections[i].SlideIndices = pptxShiftIndicesOnMove(w.sections[i].SlideIndices, from, to)
	}
	for i := range w.customShows {
		w.customShows[i].SlideIndices = pptxShiftIndicesOnMove(w.customShows[i].SlideIndices, from, to)
	}
	w.tplSlidesDirty = true
	return nil
}

// DuplicateSlide 在模板流式模式下深拷贝指定0基逻辑索引处的幻灯片并原地插入至其后方（同时重分配现代批注GUID并同步分节与自定义放映偏移）
// 入参: index 源0基逻辑幻灯片索引
// 返回: error 状态、非模板模式、越界或克隆错误
func (w *PresentationStreamWriter) DuplicateSlide(index int) error {
	if w.isClosedOrUninit() {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if !w.tplMode {
		return w.fail(fmt.Errorf("%w: DuplicateSlide requires template stream mode", errors.ErrUnsupported))
	}
	if index < 0 || index >= len(w.tplSlides) {
		return w.fail(fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(w.tplSlides)))
	}
	srcSlot := w.tplSlides[index]
	var dupSlide Slide
	prefLayoutTarget := srcSlot.layoutTarget
	if srcSlot.pending != nil {
		dupSlide = pptxCloneSlide(*srcSlot.pending)
	} else if srcSlot.isOrig && srcSlot.origPart != "" && w.tplSrc != nil {
		prov, ok := w.tplSrc.provider.(*pptxProvider)
		if !ok || prov == nil {
			return w.fail(ErrUnsupportedFormat)
		}
		origNorm := normalizeOPCPartName(srcSlot.origPart)
		origIdx := -1
		for si, sp := range prov.slidePaths {
			if normalizeOPCPartName(sp) == origNorm {
				origIdx = si
				break
			}
		}
		if origIdx < 0 {
			return w.fail(fmt.Errorf("%w: original slide part %q not found", ErrNotFound, srcSlot.origPart))
		}
		parsed, err := prov.pptxLoadSlide(origIdx)
		if err != nil {
			return w.fail(err)
		}
		slModel, err := prov.pptxEnsureSlideModel(parsed)
		if err != nil {
			return w.fail(err)
		}
		dupSlide = pptxCloneSlide(*slModel)
		if parsed.layoutPath != "" {
			sampleSlidePart := w.tplPresDir + "slides/slide1.xml"
			prefLayoutTarget = pptxResolveRelativeTarget(sampleSlidePart, "/"+cleanOPCPartPath(parsed.layoutPath), "", sampleSlidePart)
		}
	} else {
		return w.fail(fmt.Errorf("%w: empty template slide slot %d", ErrInvalidReference, index))
	}
	pptxClearSlideSrcBindings(&dupSlide)
	if len(dupSlide.Comments) > 0 {
		idMap := make(map[string]string, len(dupSlide.Comments))
		for i := range dupSlide.Comments {
			c := &dupSlide.Comments[i]
			c.CreationID = ""
			c.rawAnchorXML = nil
			c.origAnchorSnap = ""
			isModern := c.Threaded || len(c.Replies) > 0 || c.Status != "" || c.ParentID != "" || c.AnchorShapeID > 0 || c.HasTextAnchor || c.HasTableAnchor || c.UserID != "" || c.ProviderID != "" || len(c.Paragraphs) > 0 || len(c.Mentions) > 0 || pptxIsValidGUID(c.ID)
			if isModern {
				oldID := strings.TrimSpace(c.ID)
				newID := generateOPCItemUUID()
				c.ID = newID
				if oldID != "" {
					idMap[strings.ToUpper(oldID)] = newID
				}
			}
		}
		for i := range dupSlide.Comments {
			c := &dupSlide.Comments[i]
			if pid := strings.TrimSpace(c.ParentID); pid != "" {
				if mapped, ok := idMap[strings.ToUpper(pid)]; ok {
					c.ParentID = mapped
				}
			}
			for ri := range c.Replies {
				c.Replies[ri].ID = generateOPCItemUUID()
				c.Replies[ri].ParentID = c.ID
				c.Replies[ri].CreationID = ""
				c.Replies[ri].rawAnchorXML = nil
				c.Replies[ri].origAnchorSnap = ""
			}
		}
	}
	newSlot, err := w.streamWriteTemplateSlide(dupSlide, dupSlide.LayoutName, 0)
	if err != nil {
		return err
	}
	if prefLayoutTarget != "" {
		newSlot.layoutTarget = prefLayoutTarget
	}
	dstIdx := index + 1
	w.tplSlides = append(w.tplSlides, pptxStreamSlideSlot{})
	copy(w.tplSlides[dstIdx+1:], w.tplSlides[dstIdx:])
	w.tplSlides[dstIdx] = newSlot
	for i := range w.sections {
		w.sections[i].SlideIndices = pptxShiftIndicesOnInsert(w.sections[i].SlideIndices, dstIdx)
	}
	for i := range w.customShows {
		w.customShows[i].SlideIndices = pptxShiftIndicesOnInsert(w.customShows[i].SlideIndices, dstIdx)
	}
	w.tplSlidesDirty = true
	return nil
}

// WriteSlide 将单张幻灯片及其备注、图表（含内嵌表）、SmartArt与去重媒体即时压缩写入底层ZIP流
// 入参: slide 待写出的幻灯片模型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlide(slide Slide) error {
	return w.WriteSlideWithLayoutName(slide, slide.LayoutName)
}

// WriteSlideWithLayoutName 按指定版式名称或类型匹配已注册母版版式并将单张幻灯片即时写入底层ZIP流
// 入参: slide 待写出的幻灯片模型, layoutName 目标版式名称或类型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlideWithLayoutName(slide Slide, layoutName string) error {
	if w.isClosedOrUninit() {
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
	realSlideID := int64(pptxMinSlideID + w.slideCount - 1)
	if realSlideID > pptxMaxSlideID {
		return w.fail(fmt.Errorf("%w: slide count exceeds ST_SlideId limit", ErrOutOfRange))
	}
	if w.ctx.slideIDByNorm == nil {
		w.ctx.slideIDByNorm = make(map[string]int64)
	}
	curPart := "ppt/slides/slide" + strconv.Itoa(w.slideCount) + ".xml"
	w.ctx.slideIDByNorm[normalizeOPCPartName(curPart)] = realSlideID
	if slide.origSlideID >= pptxMinSlideID {
		if w.ctx.origSlideIDToFinal == nil {
			w.ctx.origSlideIDToFinal = make(map[int64]int64)
		}
		w.ctx.origSlideIDToFinal[slide.origSlideID] = realSlideID
	}
	layoutTarget := pptxStreamResolveLayoutTarget(w.masters, w.layoutTargets, slide.layoutRef, layoutName)
	if err := pptxWriteSlidePartExt(w.ctx, slide, w.slideCount, realSlideID, "ppt/presentation.xml", slideRID, layoutTarget, pageBounds); err != nil {
		return w.fail(err)
	}
	return nil
}

// Abort 中止流式演示文稿写出并释放底层输出与临时文件资源，绝不封口且已Close后为空操作
func (w *PresentationStreamWriter) Abort() {
	if w == nil {
		return
	}
	defer func() {
		clear(w.cfg.encryption.Password)
		w.cfg.encryption.Password = nil
		w.releaseTplRead()
	}()
	if w.closed {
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

// CloseContext 携带上下文写出基础结构部件并封闭ZIP与可选加密流（取消时中止并零残留清理）
// 入参: ctx 取消上下文，nil采用Background
// 返回: error 取消、封闭或写出错误
func (w *PresentationStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil {
		return nil
	}
	if w.closed {
		clear(w.cfg.encryption.Password)
		w.cfg.encryption.Password = nil
		return w.stickyErr
	}
	if w.sw == nil || w.sink == nil || w.ctx == nil {
		w.closed = true
		return os.ErrClosed
	}
	defer func() {
		clear(w.cfg.encryption.Password)
		w.cfg.encryption.Password = nil
		w.releaseTplRead()
	}()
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
		presDir := w.tplPresDir
		presDirLow := strings.ToLower(presDir)
		allocPresRID := func() string {
			rid := "rId" + strconv.Itoa(w.tplNextPresRID)
			w.tplNextPresRID++
			return rid
		}
		liveSlideRIDs := make(map[string]bool, len(w.tplSlides))
		liveSlideParts := make(map[string]string, len(w.tplSlides)*2)
		for _, sl := range w.tplSlides {
			if sl.rid != "" {
				liveSlideRIDs[sl.rid] = true
			}
			if sl.isOrig && sl.origPart != "" {
				liveSlideParts[normalizeOPCPartName(sl.origPart)] = cleanOPCPartPath(sl.origPart)
			}
			if sl.partPath != "" {
				liveSlideParts[normalizeOPCPartName(sl.partPath)] = cleanOPCPartPath(sl.partPath)
			}
		}
		resolveFinalJump := func(uri string) (string, bool) {
			norm := normalizeOPCPartName(uri)
			if norm == "" {
				return "", false
			}
			checkNorm := func(cand string) (string, bool, bool) {
				if w.tplDeletedOrigPart[cand] {
					return "", false, true
				}
				if mapped, ok := w.tplReplacedOrigPart[cand]; ok && mapped != "" {
					mnorm := normalizeOPCPartName(mapped)
					if w.tplDeletedOrigPart[mnorm] || liveSlideParts[mnorm] == "" {
						return "", false, true
					}
					return liveSlideParts[mnorm], true, true
				}
				if exact := liveSlideParts[cand]; exact != "" {
					return exact, true, true
				}
				if w.tplOrigSlideNorms[cand] {
					return "", false, true
				}
				return "", false, false
			}
			if tgt, ok, handled := checkNorm(norm); handled {
				return tgt, ok
			}
			if !strings.Contains(norm, "/") {
				candFull := normalizeOPCPartName(presDir + "slides/" + norm)
				if tgt, ok, handled := checkNorm(candFull); handled {
					return tgt, ok
				}
			}
			if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= len(w.tplSlides) {
				sl := w.tplSlides[n-1]
				if sl.partPath != "" {
					return sl.partPath, true
				}
				if sl.origPart != "" {
					return sl.origPart, true
				}
			}
			return "", false
		}
		w.ctx.resolveSlideJump = resolveFinalJump
		w.ctx.slideIDByNorm = make(map[string]int64, len(w.tplSlides)*2)
		w.ctx.origSlideIDToFinal = make(map[int64]int64, len(w.tplSlides))
		w.ctx.deadOrigSlideIDs = make(map[int64]bool)
		for _, sl := range w.tplSlides {
			if sl.id < pptxMinSlideID {
				continue
			}
			if sl.partPath != "" {
				w.ctx.slideIDByNorm[normalizeOPCPartName(sl.partPath)] = sl.id
			}
			if sl.isOrig && sl.origPart != "" {
				w.ctx.slideIDByNorm[normalizeOPCPartName(sl.origPart)] = sl.id
			}
			if sl.pending != nil && sl.pending.origSlideID >= pptxMinSlideID {
				w.ctx.origSlideIDToFinal[sl.pending.origSlideID] = sl.id
			}
		}
		if w.tplPkg != nil && w.tplPresPath != "" {
			origMeta := pptxScanOrigPresentationMeta(w.tplPkg, w.tplPresPath)
			for normS, entry := range origMeta.slidesByNorm {
				if entry.id < pptxMinSlideID {
					continue
				}
				if mapped, ok := resolveFinalJump(normS); ok && mapped != "" {
					if finalSID, sok := w.ctx.slideIDByNorm[normalizeOPCPartName(mapped)]; sok && finalSID >= pptxMinSlideID {
						w.ctx.origSlideIDToFinal[entry.id] = finalSID
						continue
					}
				}
				w.ctx.deadOrigSlideIDs[entry.id] = true
			}
		}
		if len(w.sections) > 0 {
			w.ctx.sectionFirstSlideIDs = make(map[string]string, len(w.sections))
			for _, sec := range w.sections {
				secKey := strings.ToUpper(strings.TrimSpace(sec.ID))
				if secKey == "" {
					continue
				}
				for _, si := range sec.SlideIndices {
					if si >= 0 && si < len(w.tplSlides) {
						sp := w.tplSlides[si].partPath
						if sp == "" {
							sp = w.tplSlides[si].origPart
						}
						if sp != "" {
							w.ctx.sectionFirstSlideIDs[secKey] = cleanOPCPartPath(sp)
							break
						}
					}
				}
			}
		}
		writtenManagedParts := map[string]bool{
			normalizeOPCPartName(w.tplPresPath): true,
			"docprops/core.xml":                 true,
			"docprops/app.xml":                  true,
			"docprops/custom.xml":               true,
		}
		if customNorm := normalizeOPCPartName(opcCustomPropsPath(w.tplPkg)); customNorm != "" {
			writtenManagedParts[customNorm] = true
		}
		pageBounds := gfxgo.RectXYWH(0, 0, w.width, w.height)
		for i := range w.tplSlides {
			if err := ctx.Err(); err != nil {
				return abort(err)
			}
			sl := &w.tplSlides[i]
			if sl.pending == nil {
				continue
			}
			pptxStreamCollectSlideRunes(sl.pending, w.usedRunes)
			if err := pptxWriteSlidePartAt(w.ctx, *sl.pending, sl.partPath, sl.notesPart, sl.slideNum, sl.id, w.tplPresPath, sl.rid, sl.layoutTarget, pageBounds); err != nil {
				return abort(err)
			}
			writtenManagedParts[normalizeOPCPartName(sl.partPath)] = true
			if sl.notesPart != "" && w.sw.written[normalizeOPCPartName(sl.notesPart)] {
				writtenManagedParts[normalizeOPCPartName(sl.notesPart)] = true
			}
			sl.pending = nil
		}
		if err := ctx.Err(); err != nil {
			return abort(err)
		}
		needSubsetRunes := false
		for _, ef := range w.embeddedFonts {
			if ef.Subset {
				needSubsetRunes = true
				break
			}
		}
		if w.tplNotesMasterDirty && w.notesMaster != nil {
			for _, ph := range w.notesMaster.Placeholders {
				pptxCollectSingleElementRunes(ph, w.usedRunes)
			}
			for i := range w.notesMaster.Elements {
				pptxCollectSingleElementRunes(&w.notesMaster.Elements[i], w.usedRunes)
			}
		}
		if w.tplHandoutMasterDirty && w.handoutMaster != nil {
			for _, ph := range w.handoutMaster.Placeholders {
				pptxCollectSingleElementRunes(ph, w.usedRunes)
			}
			for i := range w.handoutMaster.Elements {
				pptxCollectSingleElementRunes(&w.handoutMaster.Elements[i], w.usedRunes)
			}
		}
		if needSubsetRunes {
			baseOrphans := pptxStreamCollectOrphanParts(w.tplPkg, w.tplPresPath, w.tplSlides, w.tplRemovedOrigSlides)
			if rerr := pptxStreamCollectTemplateRunes(w.tplPkg, w.tplPresPath, w.tplSlides, baseOrphans, w.usedRunes); rerr != nil {
				return abort(rerr)
			}
		}
		newEmbFontXML, err := pptxWriteEmbeddedFonts(w.ctx, w.tplPresPath, w.embeddedFonts, w.usedRunes, allocPresRID)
		if err != nil {
			return abort(err)
		}
		embFontXML, dropPresRelIDs, orphanFontParts, err := pptxStreamMergeEmbeddedFontsXML(w.tplPkg, w.tplPresPath, w.tplOrigPresXML, newEmbFontXML)
		if err != nil {
			return abort(err)
		}
		skipPresRelTypes := make(map[string]bool)
		isThemePartLow := func(low string) bool {
			relLow := low
			if presDirLow != "" && strings.HasPrefix(low, presDirLow) {
				relLow = low[len(presDirLow):]
			} else if strings.HasPrefix(low, "ppt/") {
				relLow = low[4:]
			} else if presDirLow != "" {
				return false
			}
			return strings.HasPrefix(relLow, "theme/theme") && !strings.HasPrefix(relLow, "theme/themeoverride") && strings.HasSuffix(low, ".xml")
		}
		activeThemePart := ""
		if w.tplPresThemePath != "" && w.tplPkg != nil && w.tplPkg.hasPart(w.tplPresThemePath) {
			activeThemePart = cleanOPCPartPath(w.tplPresThemePath)
		} else if w.tplMasterThemePath != "" && w.tplPkg != nil && w.tplPkg.hasPart(w.tplMasterThemePath) {
			activeThemePart = cleanOPCPartPath(w.tplMasterThemePath)
		}
		if activeThemePart == "" && w.tplPkg != nil {
			for _, pt := range w.tplPkg.listParts() {
				low := strings.ToLower(cleanOPCPartPath(pt))
				if isThemePartLow(low) {
					activeThemePart = cleanOPCPartPath(pt)
					break
				}
			}
		}
		recordThemeNum := func(target string) {
			low := strings.ToLower(cleanOPCPartPath(target))
			if isThemePartLow(low) {
				base := strings.TrimSuffix(path.Base(low), ".xml")
				if n, nerr := strconv.Atoi(strings.TrimPrefix(base, "theme")); nerr == nil && n > w.tplMaxThemeNum {
					w.tplMaxThemeNum = n
				}
			}
		}
		rebindDefaultMasterTheme := func(newTheme string) error {
			if w.tplDefaultMaster == "" || w.tplPkg == nil || !w.tplPkg.hasPart(w.tplDefaultMaster) {
				return nil
			}
			masterNorm := normalizeOPCPartName(w.tplDefaultMaster)
			if !writtenManagedParts[masterNorm] {
				ct := w.tplPkg.partOverrideContentType(w.tplDefaultMaster)
				if ct == "" {
					ct = w.tplPkg.contentType(w.tplDefaultMaster)
				}
				if ct == "" {
					ct = pptxCTSlideMaster
				}
				if w.tplDowngradeStrict {
					raw, rerr := w.tplPkg.readPart(w.tplDefaultMaster)
					if rerr != nil {
						return rerr
					}
					raw, _ = pptxConvertXMLPartToTransitional(raw, false)
					if err := w.sw.AddPart(w.tplDefaultMaster, ct, raw); err != nil {
						return err
					}
				} else if w.tplPkg.fastZip != nil {
					if fidx, fok := w.tplPkg.fastZip.lookup(masterNorm); fok {
						if err := w.sw.copyFastEntryBounded(w.tplPkg.fastZip, fidx, w.tplDefaultMaster, ct, w.tplPkg); err != nil {
							return err
						}
					} else {
						raw, rerr := w.tplPkg.readPart(w.tplDefaultMaster)
						if rerr != nil {
							return rerr
						}
						if err := w.sw.AddPart(w.tplDefaultMaster, ct, raw); err != nil {
							return err
						}
					}
				} else if zf, ok := w.tplPkg.files[masterNorm]; ok && zf != nil {
					if err := w.sw.copyZipFileBounded(zf, w.tplDefaultMaster, ct, w.tplPkg); err != nil {
						return err
					}
				} else {
					raw, rerr := w.tplPkg.readPart(w.tplDefaultMaster)
					if rerr != nil {
						return rerr
					}
					if err := w.sw.AddPart(w.tplDefaultMaster, ct, raw); err != nil {
						return err
					}
				}
				writtenManagedParts[masterNorm] = true
			}
			if err := w.sw.mergePreservedPartRels(w.tplPkg, w.tplDefaultMaster, map[string]bool{relTypeTheme: true}); err != nil {
				return err
			}
			cleanMaster := cleanOPCPartPath(w.tplDefaultMaster)
			usedIDs := make(map[string]bool)
			for _, r := range w.sw.partRels[cleanMaster] {
				usedIDs[r.ID] = true
			}
			themeRID := ""
			if srcRels, rerr := w.tplPkg.partRelsList(w.tplDefaultMaster); rerr == nil {
				for _, r := range srcRels {
					if pptxRelMatches(r.Type, relTypeTheme, "/theme") && r.ID != "" && !usedIDs[r.ID] {
						themeRID = r.ID
						break
					}
				}
			}
			if themeRID == "" {
				themeRID = pptxStreamAllocNextPartRID(w.tplPkg, w.tplDefaultMaster)
			}
			mRelTgt := pptxResolveRelativeTarget(w.tplDefaultMaster, "/"+newTheme, "", w.tplDefaultMaster)
			w.ctx.sink.addPartRel(w.tplDefaultMaster, themeRID, relTypeTheme, mRelTgt, "")
			return nil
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
				writtenManagedParts[normalizeOPCPartName(target)] = true
				recordThemeNum(target)
				return nil
			}
			switch {
			case masterThemeNorm != "":
				if w.tplOtherThemeParts[masterThemeNorm] {
					freshTheme := pptxStreamAllocFreshThemePartForWriter(presDir, w.tplPkg, w.sw, writtenManagedParts)
					if err := writeThemePart(freshTheme); err != nil {
						return abort(err)
					}
					activeThemePart = cleanOPCPartPath(freshTheme)
					if err := rebindDefaultMasterTheme(freshTheme); err != nil {
						return abort(err)
					}
					relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+freshTheme, "", w.tplPresPath)
					w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
					skipPresRelTypes[relTypeTheme] = true
				} else {
					if err := writeThemePart(w.tplMasterThemePath); err != nil {
						return abort(err)
					}
					activeThemePart = cleanOPCPartPath(w.tplMasterThemePath)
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
				}
			case presThemeNorm != "":
				if w.tplOtherThemeParts[presThemeNorm] {
					freshTheme := pptxStreamAllocFreshThemePartForWriter(presDir, w.tplPkg, w.sw, writtenManagedParts)
					if err := writeThemePart(freshTheme); err != nil {
						return abort(err)
					}
					activeThemePart = cleanOPCPartPath(freshTheme)
					relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+freshTheme, "", w.tplPresPath)
					w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
					skipPresRelTypes[relTypeTheme] = true
					if err := rebindDefaultMasterTheme(freshTheme); err != nil {
						return abort(err)
					}
				} else {
					if err := writeThemePart(w.tplPresThemePath); err != nil {
						return abort(err)
					}
					activeThemePart = cleanOPCPartPath(w.tplPresThemePath)
				}
			default:
				freshTheme := pptxStreamAllocFreshThemePartForWriter(presDir, w.tplPkg, w.sw, writtenManagedParts)
				if err := writeThemePart(freshTheme); err != nil {
					return abort(err)
				}
				activeThemePart = cleanOPCPartPath(freshTheme)
				relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+freshTheme, "", w.tplPresPath)
				w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), relTypeTheme, relTgt, "")
				if err := rebindDefaultMasterTheme(freshTheme); err != nil {
					return abort(err)
				}
			}
		}
		nmRID := ""
		hmRID := ""
		if w.tplNotesMasterDirty || w.tplHandoutMasterDirty {
			needFallbackTheme := activeThemePart == "" && ((w.tplNotesMasterDirty && w.notesMaster != nil && w.notesMaster.Theme == nil) || (w.tplHandoutMasterDirty && w.handoutMaster != nil && w.handoutMaster.Theme == nil))
			if needFallbackTheme {
				fallbackTheme := pptxStreamAllocFreshThemePartForWriter(presDir, w.tplPkg, w.sw, writtenManagedParts)
				if err := w.ctx.sink.addPart(fallbackTheme, pptxCTTheme, pptxMarshalThemeBytes(nil)); err != nil {
					return abort(err)
				}
				writtenManagedParts[normalizeOPCPartName(fallbackTheme)] = true
				recordThemeNum(fallbackTheme)
				activeThemePart = cleanOPCPartPath(fallbackTheme)
			}
			notesBounds := gfxgo.RectXYWH(0, 0, w.notesWidth, w.notesHeight)
			themeSeq := w.tplMaxThemeNum
			if w.tplNotesMasterDirty {
				skipPresRelTypes[pptxRelTypeNotesMaster] = true
				nmPart := cleanOPCPartPath(w.tplNotesMasterPath)
				if nmPart == "" {
					nmPart = presDir + "notesMasters/notesMaster1.xml"
				}
				if w.tplNotesMasterPath != "" {
					writtenManagedParts[normalizeOPCPartName(w.tplNotesMasterPath)] = true
				}
				if w.notesMaster != nil {
					prevSeq := themeSeq
					var nmErr error
					nmRID, _, nmErr = pptxWriteNotesAndHandoutMastersToSink(w.ctx, w.tplPresPath, w.notesMaster, nil, notesBounds, &themeSeq, allocPresRID, pptxNotesHandoutWriteOpts{
						notesMasterPart:  nmPart,
						defaultThemePart: activeThemePart,
					})
					if nmErr != nil {
						return abort(nmErr)
					}
					writtenManagedParts[normalizeOPCPartName(nmPart)] = true
					for t := prevSeq + 1; t <= themeSeq; t++ {
						writtenManagedParts[normalizeOPCPartName(fmt.Sprintf("%stheme/theme%d.xml", presDir, t))] = true
					}
				}
			}
			if w.tplHandoutMasterDirty {
				skipPresRelTypes[pptxRelTypeHandoutMaster] = true
				hmPart := cleanOPCPartPath(w.tplHandoutMasterPath)
				if hmPart == "" {
					hmPart = presDir + "handoutMasters/handoutMaster1.xml"
				}
				if w.tplHandoutMasterPath != "" {
					writtenManagedParts[normalizeOPCPartName(w.tplHandoutMasterPath)] = true
				}
				if w.handoutMaster != nil {
					prevSeq := themeSeq
					var hmErr error
					_, hmRID, hmErr = pptxWriteNotesAndHandoutMastersToSink(w.ctx, w.tplPresPath, nil, w.handoutMaster, notesBounds, &themeSeq, allocPresRID, pptxNotesHandoutWriteOpts{
						handoutMasterPart: hmPart,
						defaultThemePart:  activeThemePart,
					})
					if hmErr != nil {
						return abort(hmErr)
					}
					writtenManagedParts[normalizeOPCPartName(hmPart)] = true
					for t := prevSeq + 1; t <= themeSeq; t++ {
						writtenManagedParts[normalizeOPCPartName(fmt.Sprintf("%stheme/theme%d.xml", presDir, t))] = true
					}
				}
			}
			w.tplMaxThemeNum = themeSeq
		}
		if w.tplPresPropsDirty {
			ppPart := w.tplPresPropsPath
			if ppPart == "" {
				ppPart = presDir + "presProps.xml"
			}
			if err := w.ctx.sink.addPart(ppPart, pptxCTPresProps, pptxBuildPresPropsXML(w.presProps)); err != nil {
				return abort(err)
			}
			relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+ppPart, "", w.tplPresPath)
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypePresProps, relTgt, "")
			writtenManagedParts[normalizeOPCPartName(ppPart)] = true
			skipPresRelTypes[pptxRelTypePresProps] = true
		}
		if w.tplViewPropsDirty {
			vpPart := w.tplViewPropsPath
			if vpPart == "" {
				vpPart = presDir + "viewProps.xml"
			}
			if err := w.ctx.sink.addPart(vpPart, pptxCTViewProps, pptxBuildViewPropsXML(w.viewProps)); err != nil {
				return abort(err)
			}
			relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+vpPart, "", w.tplPresPath)
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypeViewProps, relTgt, "")
			writtenManagedParts[normalizeOPCPartName(vpPart)] = true
			skipPresRelTypes[pptxRelTypeViewProps] = true
		}
		keptHasLegacyComments := false
		keptHasModernComments := false
		for _, sl := range w.tplSlides {
			if !sl.isOrig || sl.origPart == "" {
				continue
			}
			if rels, rerr := w.tplPkg.partRelsList(sl.origPart); rerr == nil {
				for _, rel := range rels {
					if rel.Target == "" || strings.EqualFold(rel.TargetMode, "External") {
						continue
					}
					if pptxRelMatches(rel.Type, pptxRelTypeComments, "/comments") {
						if strings.Contains(strings.ToLower(rel.Type), "2018/10/relationships/comments") {
							keptHasModernComments = true
						} else {
							keptHasLegacyComments = true
						}
					}
				}
			}
		}
		if w.ctx.wroteLegacyComments && len(w.ctx.legacyAuthors) > 0 {
			caPart := w.tplLegacyAuthorsPath
			if caPart == "" {
				caPart = presDir + "commentAuthors.xml"
			}
			if err := w.ctx.sink.addPart(caPart, pptxCTCommentAuthors, pptxBuildLegacyCommentAuthorsXML(w.ctx.legacyAuthors)); err != nil {
				return abort(err)
			}
			relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+caPart, "", w.tplPresPath)
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypeCommentAuthors, relTgt, "")
			writtenManagedParts[normalizeOPCPartName(caPart)] = true
			skipPresRelTypes[pptxRelTypeCommentAuthors] = true
		} else if !keptHasLegacyComments {
			skipPresRelTypes[pptxRelTypeCommentAuthors] = true
			if w.tplLegacyAuthorsPath != "" {
				writtenManagedParts[normalizeOPCPartName(w.tplLegacyAuthorsPath)] = true
			}
			writtenManagedParts[normalizeOPCPartName(presDir+"commentAuthors.xml")] = true
			writtenManagedParts["ppt/commentauthors.xml"] = true
		}
		if w.ctx.wroteModernComments && len(w.ctx.modernAuthors) > 0 {
			maPart := w.tplModernAuthorsPath
			if maPart == "" {
				maPart = presDir + "authors.xml"
			}
			if err := w.ctx.sink.addPart(maPart, pptxCTModernAuthors, pptxBuildModernAuthorsXML(w.ctx.modernAuthors)); err != nil {
				return abort(err)
			}
			relTgt := pptxResolveRelativeTarget(w.tplPresPath, "/"+maPart, "", w.tplPresPath)
			w.ctx.sink.addPartRel(w.tplPresPath, allocPresRID(), pptxRelTypeModernAuthors, relTgt, "")
			writtenManagedParts[normalizeOPCPartName(maPart)] = true
			skipPresRelTypes[pptxRelTypeModernAuthors] = true
		} else if !keptHasModernComments {
			skipPresRelTypes[pptxRelTypeModernAuthors] = true
			if w.tplModernAuthorsPath != "" {
				writtenManagedParts[normalizeOPCPartName(w.tplModernAuthorsPath)] = true
			}
			writtenManagedParts[normalizeOPCPartName(presDir+"authors.xml")] = true
			writtenManagedParts["ppt/authors.xml"] = true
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
		tplPresMediaRels := make(map[string]string)
		addTplPresMedia := func(data []byte, format string) (string, bool) {
			partName, ok := w.ctx.pptxAllocMediaPart(data, format)
			if !ok {
				return "", false
			}
			relTarget := pptxResolveRelativeTarget(w.tplPresPath, "/"+partName, "", w.tplPresPath)
			if rid, exists := tplPresMediaRels[relTarget]; exists {
				return rid, true
			}
			rid := allocPresRID()
			tplPresMediaRels[relTarget] = rid
			w.ctx.sink.addPartRel(w.tplPresPath, rid, relTypeImage, relTarget, "")
			return rid, true
		}
		if w.tplMastersDirty && len(w.tplAddedMasters) > 0 {
			for mi, m := range w.tplAddedMasters {
				if m == nil {
					continue
				}
				masterPart := w.tplAddedMasterPaths[mi]
				masterRID := w.tplAddedMasterRIDs[mi]
				mThemePart := pptxStreamAllocFreshThemePartForWriter(presDir, w.tplPkg, w.sw, writtenManagedParts)
				mThemeBytes := pptxMarshalThemeBytes(m.Theme)
				if err := w.ctx.sink.addPart(mThemePart, pptxCTTheme, mThemeBytes); err != nil {
					return abort(err)
				}
				writtenManagedParts[normalizeOPCPartName(mThemePart)] = true
				recordThemeNum(mThemePart)
				masterNextRID := 1
				masterMediaRels := make(map[string]string)
				addMasterMedia := func(data []byte, format string) (string, bool) {
					partName, ok := w.ctx.pptxAllocMediaPart(data, format)
					if !ok {
						return "", false
					}
					relTgt := pptxResolveRelativeTarget(masterPart, "/"+partName, "", masterPart)
					if rid, exists := masterMediaRels[relTgt]; exists {
						return rid, true
					}
					rid := "rId" + strconv.Itoa(masterNextRID)
					masterNextRID++
					masterMediaRels[relTgt] = rid
					w.ctx.sink.addPartRel(masterPart, rid, relTypeImage, relTgt, "")
					return rid, true
				}
				var layoutRIDs []string
				for _, ly := range m.Layouts {
					if ly == nil {
						continue
					}
					lp := w.tplAddedLayoutPaths[ly]
					if lp == "" {
						lNum := w.tplNextLayoutNum
						w.tplNextLayoutNum++
						lp = fmt.Sprintf("%sslideLayouts/slideLayout%d.xml", presDir, lNum)
					}
					lrid := "rId" + strconv.Itoa(masterNextRID)
					masterNextRID++
					layoutRIDs = append(layoutRIDs, lrid)
					w.ctx.sink.addPartRel(masterPart, lrid, pptxRelTypeSlideLayout, pptxResolveRelativeTarget(masterPart, "/"+lp, "", masterPart), "")
					lyNextRID := 1
					mRelOnLy := "rId" + strconv.Itoa(lyNextRID)
					lyNextRID++
					w.ctx.sink.addPartRel(lp, mRelOnLy, pptxRelTypeSlideMaster, pptxResolveRelativeTarget(lp, "/"+masterPart, "", lp), "")
					lyMediaRels := make(map[string]string)
					addLyMedia := func(data []byte, format string) (string, bool) {
						partName, ok := w.ctx.pptxAllocMediaPart(data, format)
						if !ok {
							return "", false
						}
						relTgt := pptxResolveRelativeTarget(lp, "/"+partName, "", lp)
						if rid, exists := lyMediaRels[relTgt]; exists {
							return rid, true
						}
						rid := "rId" + strconv.Itoa(lyNextRID)
						lyNextRID++
						lyMediaRels[relTgt] = rid
						w.ctx.sink.addPartRel(lp, rid, relTypeImage, relTgt, "")
						return rid, true
					}
					if ly.ThemeOverride != nil {
						if w.ctx != nil && w.ctx.themeOvrSeq >= w.nextThemeOverrideIdx {
							w.nextThemeOverrideIdx = w.ctx.themeOvrSeq + 1
						}
						if w.nextThemeOverrideIdx <= 0 {
							w.nextThemeOverrideIdx = 1
						}
						ovrSeq := w.nextThemeOverrideIdx
						w.nextThemeOverrideIdx++
						if w.ctx != nil && ovrSeq > w.ctx.themeOvrSeq {
							w.ctx.themeOvrSeq = ovrSeq
						}
						ovrPart := fmt.Sprintf("%stheme/themeOverride%d.xml", presDir, ovrSeq)
						if err := w.ctx.sink.addPart(ovrPart, pptxCTThemeOverride, pptxBuildThemeOverrideXML(ly.ThemeOverride)); err != nil {
							return abort(err)
						}
						writtenManagedParts[normalizeOPCPartName(ovrPart)] = true
						ovrRID := "rId" + strconv.Itoa(lyNextRID)
						lyNextRID++
						w.ctx.sink.addPartRel(lp, ovrRID, relTypeThemeOverride, pptxResolveRelativeTarget(lp, "/"+ovrPart, "", lp), "")
					}
					lyXML := pptxBuildCustomSlideLayoutXML(ly, lp, w.ctx, &lyNextRID, pageBounds, addLyMedia, m.ColorMap)
					if w.ctx.err != nil {
						return abort(w.ctx.err)
					}
					if err := w.ctx.sink.addPart(lp, pptxCTSlideLayout, lyXML); err != nil {
						return abort(err)
					}
					writtenManagedParts[normalizeOPCPartName(lp)] = true
				}
				themeRIDOnMaster := "rId" + strconv.Itoa(masterNextRID)
				masterNextRID++
				w.ctx.sink.addPartRel(masterPart, themeRIDOnMaster, relTypeTheme, pptxResolveRelativeTarget(masterPart, "/"+mThemePart, "", masterPart), "")
				layoutIDBase := w.tplAddedMasterIDs[mi] + 1
				masterXML := pptxBuildCustomSlideMasterXML(m, masterPart, w.ctx, &masterNextRID, layoutRIDs, layoutIDBase, pageBounds, addMasterMedia)
				if w.ctx.err != nil {
					return abort(w.ctx.err)
				}
				if err := w.ctx.sink.addPart(masterPart, pptxCTSlideMaster, masterXML); err != nil {
					return abort(err)
				}
				writtenManagedParts[normalizeOPCPartName(masterPart)] = true
				w.ctx.sink.addPartRel(w.tplPresPath, masterRID, pptxRelTypeSlideMaster, pptxResolveRelativeTarget(w.tplPresPath, "/"+masterPart, "", w.tplPresPath), "")
			}
		}
		var allMasterRIDs []string
		var allMasterIDs []int64
		if w.tplMastersDirty && len(w.tplAddedMasters) > 0 {
			allMasterRIDs = append(allMasterRIDs, w.tplOrigMasterRelIDs...)
			allMasterRIDs = append(allMasterRIDs, w.tplAddedMasterRIDs...)
			allMasterIDs = append(allMasterIDs, w.tplOrigMasterIDs...)
			allMasterIDs = append(allMasterIDs, w.tplAddedMasterIDs...)
		}
		patchSpec := pptxPresPatchSpec{
			slideEntries:         entries,
			updateMasters:        w.tplMastersDirty && len(allMasterRIDs) > 0,
			masterRelIDs:         allMasterRIDs,
			masterIDs:            allMasterIDs,
			updateNotesMaster:    w.tplNotesMasterDirty,
			notesMasterRelID:     nmRID,
			updateHandoutMaster:  w.tplHandoutMasterDirty,
			handoutMasterRelID:   hmRID,
			updateSections:       w.tplSectionsDirty || (len(w.sections) > 0 && w.tplSlidesDirty),
			sections:             w.sections,
			updateCustShows:      w.tplCustShowsDirty || (len(w.customShows) > 0 && w.tplSlidesDirty),
			customShows:          w.customShows,
			updateSize:           w.tplSizeDirty,
			width:                w.width,
			height:               w.height,
			sizeType:             w.sizeType,
			updateNotesSize:      w.tplNotesSizeDirty,
			notesWidth:           w.notesWidth,
			notesHeight:          w.notesHeight,
			updateFirstNum:       w.tplFirstNumDirty,
			firstSlideNum:        w.firstSlideNum,
			updateDefaultTxStyle: w.tplDefaultTxStyleDirty,
			defaultTextStyle:     w.defaultTextStyle,
			addPresMedia:         addTplPresMedia,
			updateEmbFonts:       len(embFontXML) > 0,
			embeddedFontXML:      embFontXML,
			updateProt:           w.tplProtDirty,
			prot:                 w.protection,
		}
		patchedPres, ok, perr := pptxPatchPresentationXMLChecked(w.tplOrigPresXML, patchSpec)
		if perr != nil {
			return abort(perr)
		}
		if !ok {
			patchedPres = w.tplOrigPresXML
		}
		if w.tplDowngradeStrict {
			patchedPres, _ = pptxConvertXMLPartToTransitional(patchedPres, true)
		}
		mainCT := resolveMainContentType(FormatPPTX, w.cfg, w.tplPresCT)
		if err := w.sw.AddPart(w.tplPresPath, mainCT, patchedPres); err != nil {
			return abort(err)
		}
		rootOfficeRelType := relTypeOfficeDocument
		if !w.tplStrictDisabled && !w.tplDowngradeStrict {
			rootOfficeRelType = pptxDetectRootOfficeDocRelType(w.tplPkg)
		}
		w.sw.AddRootRel("rId1", rootOfficeRelType, w.tplPresPath)
		if !w.cfg.stripMacros && len(w.cfg.vbaProject) > 0 {
			skipPresRelTypes[relTypeVBAProject] = true
			if vbaPart := resolveVBAPartPathForMain(w.tplPresPath); vbaPart != "" {
				writtenManagedParts[normalizeOPCPartName(vbaPart)] = true
			}
		}
		if err := w.sw.mergePreservedPartRels(w.tplPkg, w.tplPresPath, skipPresRelTypes); err != nil {
			return abort(err)
		}
		protectedOrig := pptxStreamExpandProtectedParts(w.tplPkg, w.ctx.reusedMediaParts, w.ctx.preservedRefParts)
		orphans := pptxStreamCollectOrphanParts(w.tplPkg, w.tplPresPath, w.tplSlides, w.tplRemovedOrigSlides)
		for p := range protectedOrig {
			delete(orphans, p)
		}
		managedParts := make(map[string]bool, len(writtenManagedParts)+len(orphans)+len(orphanFontParts))
		for k, v := range writtenManagedParts {
			if v {
				managedParts[k] = true
			}
		}
		for p := range orphans {
			managedParts[p] = true
		}
		for _, fp := range orphanFontParts {
			if fn := normalizeOPCPartName(fp); fn != "" && !protectedOrig[fn] {
				managedParts[fn] = true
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
		if w.tplSlidesDirty && w.tplPkg != nil && (len(w.tplRemovedOrigSlides) > 0 || len(w.tplReplacedOrigPart) > 0 || len(w.tplDeletedOrigPart) > 0) {
			presNorm := normalizeOPCPartName(w.tplPresPath)
			for _, part := range w.tplPkg.listParts() {
				if err := ctx.Err(); err != nil {
					return abort(err)
				}
				norm := normalizeOPCPartName(part)
				if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) || w.tplPkg.isSignaturePart(norm) {
					continue
				}
				if w.sw.stripMacros && isOPCMacroPart(norm) {
					continue
				}
				if managedParts[norm] || w.sw.written[norm] || norm == presNorm {
					continue
				}
				srcRels, rerr := w.tplPkg.partRelsList(part)
				if rerr != nil || len(srcRels) == 0 {
					continue
				}
				deadRIDs := make(map[string]bool)
				remapTargets := make(map[string]string)
				for _, r := range srcRels {
					if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
						continue
					}
					if !pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
						continue
					}
					absTgt := cleanOPCPartPath(w.tplPkg.resolveTarget(part, r.Target))
					normTgt := normalizeOPCPartName(absTgt)
					if mapped, ok := w.tplReplacedOrigPart[normTgt]; ok && liveSlideParts[normalizeOPCPartName(mapped)] != "" {
						newRel := pptxResolveRelativeTarget(part, "/"+liveSlideParts[normalizeOPCPartName(mapped)], "", part)
						if newRel != r.Target {
							remapTargets[r.ID] = newRel
						}
					} else if liveSlideParts[normTgt] == "" {
						deadRIDs[r.ID] = true
					}
				}
				if len(deadRIDs) == 0 && len(remapTargets) == 0 {
					continue
				}
				ct := w.tplPkg.partOverrideContentType(part)
				if ct == "" {
					ext := strings.TrimPrefix(path.Ext(norm), ".")
					if _, ok := w.sw.defaults[ext]; !ok {
						ct = w.tplPkg.contentType(part)
					}
				}
				if w.sw.stripMacros && isOPCMacroContentType(ct) {
					ct = "application/octet-stream"
				}
				effCT := ct
				if effCT == "" {
					effCT = w.tplPkg.contentType(part)
				}
				if len(deadRIDs) > 0 {
					rawPart, perr := w.tplPkg.readPart(part)
					if perr != nil {
						return abort(perr)
					}
					if isOPCXMLPart(part, effCT) {
						rawPart, _ = pptxStripDeadHyperlinkActionsXML(rawPart, deadRIDs)
						if w.tplDowngradeStrict {
							rawPart, _ = pptxConvertXMLPartToTransitional(rawPart, false)
						}
					}
					if err := w.sw.AddPart(part, ct, rawPart); err != nil {
						return abort(err)
					}
				} else if w.tplDowngradeStrict && isOPCXMLPart(part, effCT) {
					rawPart, perr := w.tplPkg.readPart(part)
					if perr != nil {
						return abort(perr)
					}
					rawPart, _ = pptxConvertXMLPartToTransitional(rawPart, false)
					if err := w.sw.AddPart(part, ct, rawPart); err != nil {
						return abort(err)
					}
				} else if w.tplPkg.fastZip != nil {
					if fidx, fok := w.tplPkg.fastZip.lookup(norm); fok {
						if err := w.sw.copyFastEntryBounded(w.tplPkg.fastZip, fidx, part, ct, w.tplPkg); err != nil {
							return abort(err)
						}
					} else {
						rawPart, perr := w.tplPkg.readPart(part)
						if perr != nil {
							return abort(perr)
						}
						if err := w.sw.AddPart(part, ct, rawPart); err != nil {
							return abort(err)
						}
					}
				} else if zf, ok := w.tplPkg.files[norm]; ok && zf != nil {
					if err := w.sw.copyZipFileBounded(zf, part, ct, w.tplPkg); err != nil {
						return abort(err)
					}
				} else {
					rawPart, perr := w.tplPkg.readPart(part)
					if perr != nil {
						return abort(perr)
					}
					if err := w.sw.AddPart(part, ct, rawPart); err != nil {
						return abort(err)
					}
				}
				managedParts[norm] = true
				for _, r := range srcRels {
					if deadRIDs[r.ID] {
						continue
					}
					if isOPCSignatureRel(w.tplPkg, part, r) {
						continue
					}
					if w.sw.stripMacros && isOPCMacroRel(w.tplPkg, part, r) {
						continue
					}
					if w.sw.stripPrinterSettings && isOPCPrinterSettingsRel(w.tplPkg, part, r) {
						continue
					}
					if w.sw.stripExternalLinks && isOPCExternalLinkRel(r) {
						continue
					}
					tgt := r.Target
					if nt, ok := remapTargets[r.ID]; ok {
						tgt = nt
					}
					w.sw.AddPartRel(part, r.ID, r.Type, tgt, r.TargetMode)
				}
			}
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if !w.cfg.shouldPreserveOriginal() && w.tplPkg != nil {
			reachable := pptxStreamCollectReachableParts(w.tplPkg, w.tplPresPath, w.tplSlides, skipPresRelTypes, dropPresRelIDs)
			for rp := range protectedOrig {
				reachable[rp] = true
			}
			for _, pt := range w.tplPkg.listParts() {
				norm := normalizeOPCPartName(pt)
				if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") {
					continue
				}
				if !reachable[norm] && !w.sw.written[norm] {
					managedParts[norm] = true
				}
			}
			if rootRels, rerr := w.tplPkg.partRelsList(""); rerr == nil {
				for _, r := range rootRels {
					if r.Type != "" {
						managedRootRels[r.Type] = true
					}
				}
			}
			if curRels := w.sw.partRels[presRelKey]; len(curRels) > 0 {
				kept := curRels[:0]
				for _, r := range curRels {
					if r.Target != "" && !strings.EqualFold(r.TargetMode, "External") {
						tgtNorm := normalizeOPCPartName(w.tplPkg.resolveTarget(w.tplPresPath, r.Target))
						if tgtNorm != "" && !w.sw.written[tgtNorm] && !reachable[tgtNorm] {
							continue
						}
					}
					kept = append(kept, r)
				}
				w.sw.partRels[presRelKey] = kept
			}
		}
		if w.cfg.hasThumbnail {
			managedRootRels[relTypeThumbnail] = true
			for _, tp := range opcCollectThumbnailParts(w.tplPkg) {
				managedParts[tp] = true
			}
		}
		props := w.cfg.props
		if w.tplPkg != nil {
			var perr error
			if !w.cfg.hasProps {
				props, perr = w.tplPkg.propertiesStrict()
			} else {
				props, perr = opcMergeCustomPropsFromPkgStrict(w.tplPkg, true, props)
			}
			if perr != nil {
				return abort(perr)
			}
		}
		w.sw.SetProperties(props)
		if w.tplDowngradeStrict {
			if err := pptxStreamCopyPreservedPartsTransitionalContext(ctx, w.sw, w.tplPkg, managedParts, managedRootRels); err != nil {
				return abort(err)
			}
		} else if err := pptxStreamCopyPreservedPartsContext(ctx, w.sw, w.tplPkg, managedParts, managedRootRels); err != nil {
			return abort(err)
		}
		if w.tplNotesMasterDirty && w.notesMaster == nil {
			for sp, rels := range w.sw.partRels {
				normSP := normalizeOPCPartName(sp)
				if !strings.HasPrefix(normSP, presDirLow+"notesslides/") && !strings.HasPrefix(normSP, "ppt/notesslides/") {
					continue
				}
				kept := rels[:0]
				for _, r := range rels {
					if pptxRelMatches(r.Type, pptxRelTypeNotesMaster, "/notesMaster") {
						continue
					}
					kept = append(kept, r)
				}
				if len(kept) == 0 {
					delete(w.sw.partRels, sp)
				} else {
					w.sw.partRels[sp] = kept
				}
			}
		}
	} else {
		w.ctx.slideIDByNorm = make(map[string]int64, w.slideCount)
		for i := 1; i <= w.slideCount; i++ {
			part := "ppt/slides/slide" + strconv.Itoa(i) + ".xml"
			if sid := int64(pptxMinSlideID + i - 1); sid >= pptxMinSlideID && sid <= pptxMaxSlideID {
				w.ctx.slideIDByNorm[normalizeOPCPartName(part)] = sid
			}
		}
		w.ctx.resolveSlideJump = func(uri string) (string, bool) {
			if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= w.slideCount {
				return "ppt/slides/slide" + strconv.Itoa(n) + ".xml", true
			}
			return "", false
		}
		if len(w.sections) > 0 {
			w.ctx.sectionFirstSlideIDs = make(map[string]string, len(w.sections))
			for _, sec := range w.sections {
				secKey := strings.ToUpper(strings.TrimSpace(sec.ID))
				if secKey == "" {
					continue
				}
				for _, si := range sec.SlideIndices {
					if si >= 0 && si < w.slideCount {
						w.ctx.sectionFirstSlideIDs[secKey] = "ppt/slides/slide" + strconv.Itoa(si+1) + ".xml"
						break
					}
				}
			}
		}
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
			mainCT:              resolveMainContentType(FormatPPTX, w.cfg, ctPPTMain),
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
			defaultTextStyle:    w.defaultTextStyle,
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
	if !w.tplMode {
		props := w.cfg.props
		if !w.cfg.hasProps {
			props = DocumentProperties{Application: "xiaoqidun/ooxgo"}
		}
		w.sw.SetProperties(props)
	}
	if err := w.sw.ApplyExtra(w.cfg); err != nil {
		return abort(err)
	}
	if w.tplDowngradeStrict {
		w.sw.rootRels, _ = pptxDowngradeStrictRels(w.sw.rootRels)
		for rp, rels := range w.sw.partRels {
			w.sw.partRels[rp], _ = pptxDowngradeStrictRels(rels)
		}
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if err := w.sw.FinishContext(ctx); err != nil {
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
	if !r.acquireRead() {
		return 0, os.ErrClosed
	}
	defer r.releaseRead()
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

// ReadSlideContext 携带上下文按需独立解析并返回指定0基索引的单张幻灯片而不永久驻留提供者缓存
// 入参: ctx 取消上下文，nil采用Background, index 0基幻灯片索引
// 返回: *Slide 幻灯片模型, error 状态、取消、格式、越界或解析错误
func (r *Reader) ReadSlideContext(ctx context.Context, index int) (*Slide, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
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
	return prov.pptxReadSlideUncached(ctx, index)
}

// OpenPresentationSlides 打开逐页流式读取PPTX幻灯片的低内存迭代器（不一次性载入全量幻灯片）
// 返回: *SlideReader 幻灯片流式迭代器, error 关闭或格式错误
func (r *Reader) OpenPresentationSlides() (*SlideReader, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		r.releaseRead()
		return nil, ErrUnsupportedFormat
	}
	total := len(prov.slidePaths)
	sr := &SlideReader{
		r:      r,
		prov:   prov,
		total:  total,
		curIdx: -1,
		done:   total == 0,
	}
	if total == 0 {
		r.releaseRead()
	} else {
		sr.readHeld.Store(true)
	}
	return sr, nil
}

// releaseRead 幂等释放流式读取迭代器持有的Reader读引用计数
func (s *SlideReader) releaseRead() {
	if s == nil {
		return
	}
	if s.readHeld.CompareAndSwap(true, false) && s.r != nil {
		s.r.releaseRead()
	}
}

// Next 流式推进并按需解析下一张幻灯片（前一张幻灯片不再驻留缓存）
// 返回: bool 是否成功读取到下一张幻灯片
func (s *SlideReader) Next() bool {
	return s.NextContext(context.Background())
}

// NextContext 携带上下文流式推进并按需解析下一张幻灯片（支持取消中断）
// 入参: ctx 取消上下文，nil采用Background
// 返回: bool 是否成功读取到下一张幻灯片
func (s *SlideReader) NextContext(ctx context.Context) bool {
	if s == nil || s.closed || s.done || s.err != nil {
		return false
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			s.err = err
			s.done = true
			s.cur = nil
			s.curIdx = -1
			s.releaseRead()
			return false
		}
	}
	if s.r == nil || s.r.isClosed() || !s.readHeld.Load() {
		s.err = os.ErrClosed
		s.done = true
		s.cur = nil
		s.curIdx = -1
		s.releaseRead()
		return false
	}
	if s.next >= s.total {
		s.done = true
		s.cur = nil
		s.curIdx = -1
		s.releaseRead()
		return false
	}
	idx := s.next
	sl, err := s.prov.pptxReadSlideUncached(ctx, idx)
	if err != nil {
		s.err = err
		s.done = true
		s.cur = nil
		s.curIdx = -1
		s.releaseRead()
		return false
	}
	s.cur = sl
	s.curIdx = idx
	s.next = idx + 1
	return true
}

// SlideSize 返回当前演示文稿的逻辑幻灯片宽度与高度（单位pt）
// 返回: float64 幻灯片宽度(pt), float64 幻灯片高度(pt)
func (s *SlideReader) SlideSize() (float64, float64) {
	if s == nil || s.closed || s.prov == nil {
		return 0, 0
	}
	return s.prov.width, s.prov.height
}

// SectionNames 返回当前演示文稿已定义的全部幻灯片分节名称副本
// 返回: []string 分节名称切片，无分节或已关闭返回nil
func (s *SlideReader) SectionNames() []string {
	if s == nil || s.closed || s.prov == nil || len(s.prov.sections) == 0 {
		return nil
	}
	names := make([]string, len(s.prov.sections))
	for i, sec := range s.prov.sections {
		names[i] = sec.Name
	}
	return names
}

// Seek 将流式迭代器游标跳转至指定0基幻灯片索引位置供下一次Next或NextContext读取
// 入参: index 目标0基幻灯片索引
// 返回: error 关闭或越界错误
func (s *SlideReader) Seek(index int) error {
	if s == nil || s.closed {
		return os.ErrClosed
	}
	if index < 0 || index >= s.total {
		return fmt.Errorf("%w: slide seek index %d out of [0,%d)", ErrOutOfRange, index, s.total)
	}
	if !s.readHeld.Load() {
		if s.r == nil || !s.r.acquireRead() {
			return os.ErrClosed
		}
		s.readHeld.Store(true)
	}
	s.next = index
	s.cur = nil
	s.curIdx = -1
	s.done = false
	s.err = nil
	return nil
}

// Slide 返回当前迭代位置解析出的幻灯片模型（尚未推进或已结束时返回nil）
// 返回: *Slide 当前幻灯片模型指针
func (s *SlideReader) Slide() *Slide {
	if s == nil || s.closed {
		return nil
	}
	return s.cur
}

// Index 返回当前已读取幻灯片的0基索引（尚未推进或已结束时返回-1）
// 返回: int 当前0基索引
func (s *SlideReader) Index() int {
	if s == nil || s.closed || (s.r == nil && s.prov == nil) {
		return -1
	}
	return s.curIdx
}

// Total 返回当前演示文稿的总幻灯片数
// 返回: int 总幻灯片数
func (s *SlideReader) Total() int {
	if s == nil {
		return 0
	}
	return s.total
}

// Err 返回流式迭代过程中遇到的首条错误
// 返回: error 迭代错误，正常结束时为nil
func (s *SlideReader) Err() error {
	if s == nil {
		return nil
	}
	return s.err
}

// Close 关闭幻灯片流式迭代器并释放当前页引用（不关闭外层Reader）
// 返回: error 关闭错误，恒为nil
func (s *SlideReader) Close() error {
	if s == nil {
		return nil
	}
	s.closed = true
	s.done = true
	s.cur = nil
	s.curIdx = -1
	s.releaseRead()
	return nil
}
