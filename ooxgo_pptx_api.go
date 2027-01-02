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
	"cmp"
	"context"
	"errors"
	"fmt"
	"image"
	"math"
	"slices"
	"strconv"
	"strings"
	"unicode"

	"github.com/xiaoqidun/gfxgo"
)

// SlideDiffKind 幻灯片与元素差异类型枚举
const (
	SlideDiffAdded     SlideDiffKind = "added"
	SlideDiffRemoved   SlideDiffKind = "removed"
	SlideDiffModified  SlideDiffKind = "modified"
	SlideDiffMoved     SlideDiffKind = "moved"
	SlideDiffUnchanged SlideDiffKind = "unchanged"
)

// PPTX大纲视图、缩放定位对象与动画逐帧渲染默认参数常量
const (
	pptxOutlineMarginX         = 48.0
	pptxOutlineMarginY         = 48.0
	pptxOutlineGutterW         = 46.0
	pptxOutlineIndentStep      = 16.0
	pptxOutlineTitleFontSize   = 12.5
	pptxOutlineBodyFontSize    = 10.5
	pptxDefaultAnimFPS         = 24.0
	pptxDefaultAnimDPI         = 96.0
	pptxDefaultAnimHoldMs      = 1000.0
	pptxDefaultAnimClickWaitMs = 300.0
	pptxDefaultAnimTransMs     = 500.0
)

// SlideDiffKind 描述幻灯片或元素的差异类型
type SlideDiffKind string

// PresentationCompareOptions 配置两份演示文稿结构与内容比较行为
type PresentationCompareOptions struct {
	IgnoreFormatting    bool
	IgnoreNotes         bool
	IgnoreComments      bool
	IgnoreHiddenSlides  bool
	IgnoreSlideOrder    bool
	IgnoreMetadata      bool
	PositionTolerancePt float64
}

// SlideElementDiff 描述单张幻灯片中单个元素的增删改差异详情
type SlideElementDiff struct {
	Kind        SlideDiffKind
	ShapeID     uint32
	Name        string
	ElementKind string
	OldText     string
	NewText     string
	Changes     []string
}

// SlideDiff 描述两份演示文稿中对应幻灯片的增删移动与元素、表格、图表、备注、批注及切换差异，OldIndex与NewIndex分别为基准(旧)与目标(新)演示文稿中的0基幻灯片索引（新增时OldIndex为-1，删除时NewIndex为-1）
type SlideDiff struct {
	Kind              SlideDiffKind
	OldIndex          int
	NewIndex          int
	OldTitle          string
	NewTitle          string
	ElementDiffs      []SlideElementDiff
	TableDiffs        []string
	ChartDiffs        []string
	NotesChanged      bool
	OldNotes          string
	NewNotes          string
	CommentsAdded     int
	CommentsRemoved   int
	CommentsModified  int
	TransitionChanged bool
	HiddenChanged     bool
	LayoutChanged     bool
	Summary           []string
}

// PresentationDiff 汇总两份演示文稿的整体差异结果，AddedSlides与ModifiedSlides为目标(新)演示文稿0基索引，RemovedSlides为基准(旧)演示文稿0基索引，MovedSlides各项为[旧0基索引,新0基索引]
type PresentationDiff struct {
	Equal            bool
	AddedSlides      []int
	RemovedSlides    []int
	MovedSlides      [][2]int
	ModifiedSlides   []int
	Slides           []SlideDiff
	MetadataChanges  []string
	ThemeChanged     bool
	SlideSizeChanged bool
}

// PresentationSanitizeOptions 配置演示文稿文档检查器的单项清理开关
type PresentationSanitizeOptions struct {
	RemoveComments        bool
	RemoveNotes           bool
	RemoveHiddenSlides    bool
	RemoveOffSlideObjects bool
	RemoveHiddenObjects   bool
	RemoveProperties      bool
	RemovePersonalInfo    bool
	RemoveExternalLinks   bool
	RemoveThumbnails      bool
	RemoveRevisionHistory bool
	SanitizeAll           bool
}

// PresentationSanitizeReport 汇总演示文稿文档检查器的各项清理统计结果
type PresentationSanitizeReport struct {
	CommentsRemoved        int
	NotesRemoved           int
	HiddenSlidesRemoved    int
	OffSlideObjectsRemoved int
	HiddenObjectsRemoved   int
	PropertiesCleared      bool
	PersonalInfoCleared    bool
	ExternalLinksRemoved   int
	ThumbnailsRemoved      int
	RevisionTracesRemoved  int
}

// PresentationAnimationOptions 配置演示文稿动画与切换逐帧流式光栅化输出参数（分辨率优先级为RenderOptions.DPI>DPI>Width/Height等比适配>默认96DPI）
type PresentationAnimationOptions struct {
	FPS                 float64
	DPI                 float64
	Width               int
	Height              int
	SlideIndices        []int
	IncludeTransitions  bool
	DefaultSlideHoldMs  float64
	DefaultClickPauseMs float64
	DefaultTransitionMs float64
	MaxFrames           int
	ReaderOptions       []ReaderOption
	RenderOptions       RenderOptions
}

// ThemeVariantOptions 配置主题变体名称、颜色方案、字体方案与背景画刷的深度编辑项（同时指定BackgroundFill与Background时BackgroundFill优先）
type ThemeVariantOptions struct {
	Name           string
	Colors         *ThemeColorScheme
	ColorOverrides map[string]gfxgo.Color
	Fonts          *ThemeFontScheme
	Background     *ScenePaint
	BackgroundFill *ThemeFillStyle
}

// pptxOutlineBodyEntry 表示大纲打印视图中单张幻灯片的一条多级缩进正文条目
type pptxOutlineBodyEntry struct {
	level int
	text  string
}

// pptxOutlineSlideBlock 表示大纲打印视图中单张幻灯片的编号、标题与正文条目集合
type pptxOutlineSlideBlock struct {
	slideNum int
	title    string
	entries  []pptxOutlineBodyEntry
}

// pptxCompareElemKey 表示无文本幻灯片结构相似度比对的元素标识键
type pptxCompareElemKey struct {
	id   uint32
	kind string
	name string
}

// pptxCompareShapeKey 表示幻灯片非零ShapeID结构相似度比对键
type pptxCompareShapeKey struct {
	id   uint32
	kind string
}

// pptxSlideCompareSig 缓存单张幻灯片用于相似度匹配的预提取标题、词频与形状结构特征
type pptxSlideCompareSig struct {
	creationID    string
	title         string
	textSummary   string
	tokenFreq     map[string]int
	tokenCount    int
	elemCount     int
	emptyElemSet  map[pptxCompareElemKey]struct{}
	emptyElemList []pptxCompareElemKey
	shapeSet      map[pptxCompareShapeKey]struct{}
	shapeList     []pptxCompareShapeKey
}

// pptxExtractSlideOutlineBlock 从单张幻灯片提取用于大纲打印视图的标题与多级缩进正文条目
// 入参: sl 幻灯片模型指针, slideNum 幻灯片显示编号
// 返回: pptxOutlineSlideBlock 提取后的大纲块
func pptxExtractSlideOutlineBlock(sl *Slide, slideNum int) pptxOutlineSlideBlock {
	blk := pptxOutlineSlideBlock{slideNum: slideNum}
	if sl == nil {
		return blk
	}
	isHFIgnore := func(ph string) bool {
		switch strings.ToLower(strings.TrimSpace(ph)) {
		case "hdr", "ftr", "dt", "sldnum":
			return true
		}
		return false
	}
	firstNonEmptyPara := func(paras []SlideParagraph) (int, string) {
		for pi, para := range paras {
			if txt := strings.TrimSpace(pptxParagraphsPlainText([]SlideParagraph{para})); txt != "" {
				return pi, txt
			}
		}
		return -1, ""
	}
	titleElIdx := -1
	titleParaIdx := -1
	titleIsPlaceholder := false
	for i, el := range sl.Elements {
		if el == nil || el.Hidden || len(el.Paragraphs) == 0 {
			continue
		}
		ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
		if ph == "title" || ph == "ctrtitle" {
			var lines []string
			for _, para := range el.Paragraphs {
				if txt := strings.TrimSpace(pptxParagraphsPlainText([]SlideParagraph{para})); txt != "" {
					lines = append(lines, txt)
				}
			}
			if len(lines) > 0 {
				blk.title = strings.Join(lines, "\n")
				titleElIdx = i
				titleIsPlaceholder = true
				break
			}
		}
	}
	if blk.title == "" {
		for i, el := range sl.Elements {
			if el == nil || el.Hidden || len(el.Paragraphs) == 0 || isHFIgnore(el.Placeholder) {
				continue
			}
			if pi, txt := firstNonEmptyPara(el.Paragraphs); pi >= 0 {
				blk.title = txt
				titleElIdx = i
				titleParaIdx = pi
				break
			}
		}
	}
	var collectElem func(el *SlideElement, skipParaIdx int)
	collectElem = func(el *SlideElement, skipParaIdx int) {
		if el == nil || el.Hidden || isHFIgnore(el.Placeholder) {
			return
		}
		for pi, para := range el.Paragraphs {
			if pi == skipParaIdx {
				continue
			}
			line := strings.TrimSpace(pptxParagraphsPlainText([]SlideParagraph{para}))
			if line == "" {
				continue
			}
			lvl := para.Level
			if lvl < 0 {
				lvl = 0
			}
			if lvl > 8 {
				lvl = 8
			}
			blk.entries = append(blk.entries, pptxOutlineBodyEntry{level: lvl, text: line})
		}
		for ci := range el.Children {
			collectElem(&el.Children[ci], -1)
		}
	}
	for i, el := range sl.Elements {
		if i == titleElIdx {
			if titleIsPlaceholder {
				continue
			}
			collectElem(el, titleParaIdx)
			continue
		}
		collectElem(el, -1)
	}
	return blk
}

// pptxWrapOutlineText 按可用行宽与字体度量将大纲单条文本折分为适配多行
// 入参: text 待折行文本, fontFamily 字体族名, fontSize 字号pt, bold 是否加粗, maxW 最大可用行宽pt, fonts 字体目录
// 返回: []string 折行后的文本行列表
func pptxWrapOutlineText(text, fontFamily string, fontSize float64, bold bool, maxW float64, fonts *fontCatalog) []string {
	s := strings.TrimSpace(text)
	if s == "" {
		return nil
	}
	if maxW <= fontSize*2 {
		return []string{s}
	}
	if fontFamily == "" {
		fontFamily = "Calibri"
	}
	measure := func(seg string) float64 {
		if fonts != nil {
			return fonts.measureText(fontFamily, bold, false, fontSize, seg)
		}
		w := 0.0
		for _, r := range seg {
			w += estimateRuneAdvance(r, fontSize)
		}
		return w
	}
	if measure(s) <= maxW {
		return []string{s}
	}
	var lines []string
	runes := []rune(s)
	start := 0
	for start < len(runes) {
		for start < len(runes) && unicode.IsSpace(runes[start]) {
			start++
		}
		if start >= len(runes) {
			break
		}
		end := start
		lastBreak := -1
		for end < len(runes) {
			cand := string(runes[start : end+1])
			if measure(cand) > maxW && end > start {
				break
			}
			if unicode.IsSpace(runes[end]) || isCJKRune(runes[end]) {
				lastBreak = end + 1
			}
			end++
		}
		cut := end
		if end < len(runes) && lastBreak > start {
			cut = lastBreak
		}
		if cut <= start {
			cut = start + 1
		}
		line := strings.TrimSpace(string(runes[start:cut]))
		if line != "" {
			lines = append(lines, line)
		}
		start = cut
	}
	if len(lines) == 0 {
		return []string{s}
	}
	return lines
}

// pptxOutlineBulletGlyph 根据大纲缩进层级返回对应层级项目符号
// 入参: level 0基缩进层级
// 返回: string 层级项目符号字符
func pptxOutlineBulletGlyph(level int) string {
	switch level % 3 {
	case 0:
		return "•"
	case 1:
		return "–"
	default:
		return "▪"
	}
}

// pptxBuildZoomGraphicXML 构造符合PowerPoint 365 [MS-PPTX]规范的p:graphicFrame+sldZm/sectionZm mc:AlternateContent原始XML片段
// 入参: isSection true为SectionZoom/false为SlideZoom, shapeID 形状ID, name 元素名称, bounds 外框坐标pt, targetRelID 回退超链接目标幻灯片关系ID, imgRelID 缩略图关系ID, targetSlideID 目标幻灯片初始ST_SlideId(SlideZoom专用), sectionID 节GUID(SectionZoom专用)
// 返回: []byte 完整自包含mc:AlternateContent字节切片
func pptxBuildZoomGraphicXML(isSection bool, shapeID uint32, name string, bounds gfxgo.Rect, targetRelID, imgRelID string, targetSlideID int64, sectionID string) []byte {
	zoomGUID := generateOPCItemUUID()
	xEMU := pptxSafePtToEMU(bounds.Min.X)
	yEMU := pptxSafePtToEMU(bounds.Min.Y)
	cxEMU := pptxSafeNonNegPtToEMU(bounds.Width())
	cyEMU := pptxSafeNonNegPtToEMU(bounds.Height())
	var buf []byte
	buf = append(buf, `<mc:AlternateContent xmlns:mc="`+pptxNSMC+`">`...)
	appendFrameHead := func(uri string) {
		buf = append(buf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(shapeID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		buf = append(buf, `"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="`...)
		buf = strconv.AppendInt(buf, xEMU, 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, yEMU, 10)
		buf = append(buf, `"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cxEMU, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cyEMU, 10)
		buf = append(buf, `"/></p:xfrm><a:graphic><a:graphicData uri="`...)
		buf = append(buf, uri...)
		buf = append(buf, `">`...)
	}
	appendZmPrBody := func() {
		buf = append(buf, `" returnToParent="1" imageType="preview"><p166:blipFill xmlns:p166="`+pptxNSP166+`"><a:blip r:embed="`...)
		buf = appendXMLEscaped(buf, imgRelID)
		buf = append(buf, `"/><a:stretch><a:fillRect/></a:stretch></p166:blipFill><p166:spPr xmlns:p166="`+pptxNSP166+`"><a:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
		buf = strconv.AppendInt(buf, cxEMU, 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, cyEMU, 10)
		buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p166:spPr>`...)
	}
	if isSection {
		buf = append(buf, `<mc:Choice xmlns:psez="`+pptxNSSectionZoom+`" Requires="psez">`...)
		appendFrameHead(pptxNSSectionZoom)
		buf = append(buf, `<psez:sectionZm><psez:sectionZmObj sectionId="`...)
		buf = appendXMLEscaped(buf, sectionID)
		buf = append(buf, `"><psez:zmPr id="`...)
		buf = appendXMLEscaped(buf, zoomGUID)
		appendZmPrBody()
		buf = append(buf, `</psez:zmPr></psez:sectionZmObj></psez:sectionZm></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>`...)
	} else {
		if targetSlideID < pptxMinSlideID {
			targetSlideID = pptxMinSlideID
		}
		buf = append(buf, `<mc:Choice xmlns:pslz="`+pptxNSSlideZoom+`" Requires="pslz">`...)
		appendFrameHead(pptxNSSlideZoom)
		buf = append(buf, `<pslz:sldZm><pslz:sldZmObj sldId="`...)
		buf = strconv.AppendInt(buf, targetSlideID, 10)
		buf = append(buf, `" cId="0"><pslz:zmPr id="`...)
		buf = appendXMLEscaped(buf, zoomGUID)
		appendZmPrBody()
		buf = append(buf, `</pslz:zmPr></pslz:sldZmObj></pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>`...)
	}
	buf = append(buf, `<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="`...)
	buf = strconv.AppendUint(buf, uint64(shapeID), 10)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	buf = append(buf, `"><a:hlinkClick r:id="`...)
	buf = appendXMLEscaped(buf, targetRelID)
	buf = append(buf, `" action="ppaction://hlinksldjump"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="`...)
	buf = appendXMLEscaped(buf, imgRelID)
	buf = append(buf, `"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="`...)
	buf = strconv.AppendInt(buf, xEMU, 10)
	buf = append(buf, `" y="`...)
	buf = strconv.AppendInt(buf, yEMU, 10)
	buf = append(buf, `"/><a:ext cx="`...)
	buf = strconv.AppendInt(buf, cxEMU, 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, cyEMU, 10)
	buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></mc:Fallback></mc:AlternateContent>`...)
	return buf
}

// pptxRenderSlideThumbnailPNG 将指定索引幻灯片渲染为紧凑静态PNG缩略图供缩放定位对象回退预览使用
// 入参: p 演示文稿模型指针, slideIdx 目标0基幻灯片索引
// 返回: []byte 编码后的PNG字节切片，失败时回退默认占位PNG
func pptxRenderSlideThumbnailPNG(p *Presentation, slideIdx int) []byte {
	if p == nil || slideIdx < 0 || slideIdx >= len(p.Slides) {
		return pptxDefaultPosterBytes()
	}
	scenes, err := p.LayoutSlideIndices(context.Background(), []int{slideIdx}, WithSceneOutlineMode(SceneOutlineSkip))
	if err != nil || len(scenes) == 0 || scenes[0] == nil {
		return pptxDefaultPosterBytes()
	}
	var buf bytes.Buffer
	if err := RenderScenePNG(context.Background(), scenes[0], &buf, RenderOptions{DPI: 36, Workers: 1}); err != nil || buf.Len() == 0 {
		return pptxDefaultPosterBytes()
	}
	return buf.Bytes()
}

// pptxThemeFillFromScenePaint 将公开ScenePaint转换为可写入ThemeFormatScheme的ThemeFillStyle
// 入参: paint 场景画刷配置
// 返回: ThemeFillStyle 主题填充样式结构
func pptxThemeFillFromScenePaint(paint ScenePaint) ThemeFillStyle {
	switch paint.Kind {
	case ScenePaintSolid:
		c := paint.Color
		return ThemeFillStyle{Kind: "solid", Color: &c}
	case ScenePaintLinear:
		pStops := paint.stops()
		stops := make([]ThemeGradientStop, 0, len(pStops))
		for _, st := range pStops {
			stops = append(stops, ThemeGradientStop{
				Offset:   st.Offset,
				Color:    st.Color,
				HasColor: true,
			})
		}
		pStart, pEnd := paint.start(), paint.end()
		ang := math.Atan2(pEnd.Y-pStart.Y, pEnd.X-pStart.X) * 180.0 / math.Pi
		if ang < 0 {
			ang += 360.0
		}
		return ThemeFillStyle{Kind: "gradient", GradientAngle: ang, GradientStops: stops}
	case ScenePaintRadial, ScenePaintPathGradient:
		pStops := paint.stops()
		stops := make([]ThemeGradientStop, 0, len(pStops))
		for _, st := range pStops {
			stops = append(stops, ThemeGradientStop{
				Offset:   st.Offset,
				Color:    st.Color,
				HasColor: true,
			})
		}
		return ThemeFillStyle{Kind: "gradient", PathType: "circle", GradientStops: stops}
	default:
		return ThemeFillStyle{Kind: "none"}
	}
}

// pptxSlidePlainTitle 提取单张幻灯片标题文本供比较结果展示
// 入参: sl 幻灯片模型指针
// 返回: string 幻灯片标题文本
func pptxSlidePlainTitle(sl *Slide) string {
	if sl == nil {
		return ""
	}
	for _, el := range sl.Elements {
		if el == nil || len(el.Paragraphs) == 0 {
			continue
		}
		ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
		if ph == "title" || ph == "ctrtitle" {
			if txt := pptxFirstNonEmptyLine(pptxParagraphsPlainText(el.Paragraphs)); txt != "" {
				return txt
			}
		}
	}
	for _, el := range sl.Elements {
		if el == nil || len(el.Paragraphs) == 0 {
			continue
		}
		if txt := pptxFirstNonEmptyLine(pptxParagraphsPlainText(el.Paragraphs)); txt != "" {
			return txt
		}
	}
	return sl.Name
}

// pptxSlideAllTextSummary 收集单张幻灯片全部元素的合并文本用于相似度评分与匹配
// 入参: sl 幻灯片模型指针
// 返回: string 归一化拼接文本
func pptxSlideAllTextSummary(sl *Slide) string {
	if sl == nil {
		return ""
	}
	var sb strings.Builder
	var walk func(el *SlideElement)
	walk = func(el *SlideElement) {
		if el == nil {
			return
		}
		if t := strings.TrimSpace(pptxParagraphsPlainText(el.Paragraphs)); t != "" {
			if sb.Len() > 0 {
				sb.WriteByte('\n')
			}
			sb.WriteString(t)
		}
		if el.Table != nil {
			for _, row := range el.Table.Rows {
				for _, cell := range row {
					if t := strings.TrimSpace(pptxParagraphsPlainText(cell.Paragraphs)); t != "" {
						if sb.Len() > 0 {
							sb.WriteByte('\n')
						}
						sb.WriteString(t)
					}
				}
			}
		}
		if el.Chart != nil && el.Chart.Title != "" {
			if sb.Len() > 0 {
				sb.WriteByte('\n')
			}
			sb.WriteString(el.Chart.Title)
		}
		for i := range el.Children {
			walk(&el.Children[i])
		}
	}
	for _, el := range sl.Elements {
		walk(el)
	}
	return sb.String()
}

// pptxSplitCompareTokens 将文本按拉丁词与单个CJK字符切分为比较词元集合以兼容中英文修订比对
// 入参: s 待切分文本
// 返回: []string 归一化词元切片
func pptxSplitCompareTokens(s string) []string {
	var out []string
	var buf strings.Builder
	flush := func() {
		if buf.Len() > 0 {
			out = append(out, buf.String())
			buf.Reset()
		}
	}
	for _, r := range strings.ToLower(s) {
		if unicode.IsSpace(r) || unicode.IsPunct(r) || unicode.IsSymbol(r) {
			flush()
			continue
		}
		if isCJKRune(r) {
			flush()
			out = append(out, string(r))
			continue
		}
		buf.WriteRune(r)
	}
	flush()
	return out
}

// pptxBuildSlideCompareSig 预提取单张幻灯片的标题、词频多重集合与形状结构特征供相似度匹配复用
// 入参: sl 幻灯片指针
// 返回: *pptxSlideCompareSig 预提取特征摘要
func pptxBuildSlideCompareSig(sl *Slide) *pptxSlideCompareSig {
	if sl == nil {
		return nil
	}
	sig := &pptxSlideCompareSig{
		creationID:  sl.creationID,
		title:       strings.TrimSpace(pptxSlidePlainTitle(sl)),
		textSummary: pptxSlideAllTextSummary(sl),
		elemCount:   len(sl.Elements),
	}
	toks := pptxSplitCompareTokens(sig.textSummary)
	sig.tokenCount = len(toks)
	if len(toks) > 0 {
		freq := make(map[string]int, len(toks))
		for _, tok := range toks {
			freq[tok]++
		}
		sig.tokenFreq = freq
	}
	if len(sl.Elements) > 0 {
		if sig.tokenCount == 0 && sig.title == "" {
			sig.emptyElemSet = make(map[pptxCompareElemKey]struct{}, len(sl.Elements))
			sig.emptyElemList = make([]pptxCompareElemKey, 0, len(sl.Elements))
			for _, el := range sl.Elements {
				if el == nil {
					continue
				}
				var k pptxCompareElemKey
				if el.ShapeID > 0 {
					k = pptxCompareElemKey{id: el.ShapeID, kind: el.Kind}
				} else if el.Name != "" {
					k = pptxCompareElemKey{kind: el.Kind, name: strings.ToLower(el.Name)}
				} else {
					continue
				}
				sig.emptyElemSet[k] = struct{}{}
				sig.emptyElemList = append(sig.emptyElemList, k)
			}
		} else {
			sig.shapeSet = make(map[pptxCompareShapeKey]struct{}, len(sl.Elements))
			sig.shapeList = make([]pptxCompareShapeKey, 0, len(sl.Elements))
			for _, el := range sl.Elements {
				if el != nil && el.ShapeID > 0 {
					k := pptxCompareShapeKey{id: el.ShapeID, kind: el.Kind}
					sig.shapeSet[k] = struct{}{}
					sig.shapeList = append(sig.shapeList, k)
				}
			}
		}
	}
	return sig
}

// pptxSlideSimilarityBySig 基于预提取特征摘要计算两张幻灯片的内容、标题与ShapeID结构综合相似度分值[0,1]
// 入参: a 源幻灯片特征摘要, b 目标幻灯片特征摘要
// 返回: float64 相似度分值[0,1]
func pptxSlideSimilarityBySig(a, b *pptxSlideCompareSig) float64 {
	if a == nil || b == nil {
		return 0
	}
	if a.creationID != "" && b.creationID != "" && a.creationID == b.creationID {
		return 1.0
	}
	if a.textSummary == b.textSummary && a.textSummary != "" {
		return 0.98
	}
	if a.tokenCount == 0 && b.tokenCount == 0 && a.title == "" && b.title == "" {
		if a.elemCount == 0 && b.elemCount == 0 {
			return 0.90
		}
		if a.elemCount == 0 || b.elemCount == 0 {
			return 0
		}
		shared := 0
		for _, k := range b.emptyElemList {
			if _, ok := a.emptyElemSet[k]; ok {
				shared++
			}
		}
		unionS := len(a.emptyElemSet) + len(b.emptyElemList) - shared
		structSim := 0.0
		if unionS > 0 {
			structSim = float64(shared) / float64(unionS)
		}
		countSim := float64(min(a.elemCount, b.elemCount)) / float64(max(a.elemCount, b.elemCount))
		return math.Min(1.0, 0.80*structSim+0.20*countSim)
	}
	score := 0.0
	if a.title != "" && a.title == b.title {
		score += 0.35
	}
	if a.tokenCount > 0 && b.tokenCount > 0 {
		small, large := a.tokenFreq, b.tokenFreq
		if len(small) > len(large) {
			small, large = large, small
		}
		inter := 0
		for tok, cnt := range small {
			if oc := large[tok]; oc > 0 {
				inter += min(cnt, oc)
			}
		}
		union := a.tokenCount + b.tokenCount - inter
		if union > 0 {
			score += 0.45 * float64(inter) / float64(union)
		}
	} else if a.tokenCount == 0 && b.tokenCount == 0 && a.elemCount == b.elemCount {
		score += 0.45
	}
	if a.elemCount > 0 && b.elemCount > 0 {
		shared := 0
		for _, k := range b.shapeList {
			if _, ok := a.shapeSet[k]; ok {
				shared++
			}
		}
		unionS := len(a.shapeSet) + len(b.shapeList) - shared
		if unionS > 0 {
			score += 0.35 * float64(shared) / float64(unionS)
		}
	}
	if score > 1.0 {
		return 1.0
	}
	return score
}

// pptxSlideSimilarity 计算两张幻灯片的内容、标题与ShapeID结构综合相似度分值[0,1]
// 入参: a 源幻灯片指针, b 目标幻灯片指针
// 返回: float64 相似度分值[0,1]
func pptxSlideSimilarity(a, b *Slide) float64 {
	if a == nil || b == nil {
		return 0
	}
	if a.creationID != "" && b.creationID != "" && a.creationID == b.creationID {
		return 1.0
	}
	return pptxSlideSimilarityBySig(pptxBuildSlideCompareSig(a), pptxBuildSlideCompareSig(b))
}

// pptxFloatDiff 按公差比对两个浮点数并正确处理NaN与Inf（同为NaN视为相等，仅一方为NaN视为不同）
// 入参: a 源数值, b 目标数值, tol 绝对误差公差
// 返回: bool 两者是否存在差异
func pptxFloatDiff(a, b, tol float64) bool {
	if math.IsNaN(a) || math.IsNaN(b) {
		return math.IsNaN(a) != math.IsNaN(b)
	}
	if math.IsInf(a, 0) || math.IsInf(b, 0) {
		return a != b
	}
	return math.Abs(a-b) > tol
}

// pptxScenePaintEqual 比对两个场景画刷（含纯色、渐变色标与方向、图案及图片填充）是否等价
// 入参: a 源画刷指针, b 目标画刷指针
// 返回: bool 两者是否等价
func pptxScenePaintEqual(a, b *ScenePaint) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if a.Kind != b.Kind || a.Color != b.Color || a.backgroundColor() != b.backgroundColor() || a.pattern() != b.pattern() || a.pathType() != b.pathType() || a.gradientFlip() != b.gradientFlip() || a.tile() != b.tile() || a.spread() != b.spread() {
		return false
	}
	aStart, bStart := a.start(), b.start()
	aEnd, bEnd := a.end(), b.end()
	if pptxFloatDiff(aStart.X, bStart.X, 1e-4) || pptxFloatDiff(aStart.Y, bStart.Y, 1e-4) ||
		pptxFloatDiff(aEnd.X, bEnd.X, 1e-4) || pptxFloatDiff(aEnd.Y, bEnd.Y, 1e-4) ||
		pptxFloatDiff(a.startRadius(), b.startRadius(), 1e-4) || pptxFloatDiff(a.radius(), b.radius(), 1e-4) ||
		pptxFloatDiff(a.startAngle(), b.startAngle(), 1e-4) || pptxFloatDiff(a.endAngle(), b.endAngle(), 1e-4) {
		return false
	}
	aStops, bStops := a.stops(), b.stops()
	if len(aStops) != len(bStops) {
		return false
	}
	for i := range aStops {
		if pptxFloatDiff(aStops[i].Offset, bStops[i].Offset, 1e-4) || aStops[i].Color != bStops[i].Color {
			return false
		}
	}
	return bytes.Equal(a.imageData(), b.imageData())
}

// pptxSceneStrokeEqual 比对两个描边样式（含线宽、画刷、线型虚线）是否等价
// 入参: a 源描边指针, b 目标描边指针
// 返回: bool 两者是否等价
func pptxSceneStrokeEqual(a, b *SceneStroke) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	ad, bd := a.dash(), b.dash()
	if pptxFloatDiff(a.Width, b.Width, 0.1) || !pptxScenePaintEqual(&a.Paint, &b.Paint) || len(ad) != len(bd) {
		return false
	}
	for i := range ad {
		if pptxFloatDiff(ad[i], bd[i], 1e-3) {
			return false
		}
	}
	return true
}

// pptxParagraphStylesEqual 比对两组段落的排版对齐、缩进、项目符号及各Run文本样式是否一致
// 入参: a 源段落切片, b 目标段落切片
// 返回: bool 文本样式是否一致
func pptxParagraphStylesEqual(a, b []SlideParagraph) bool {
	if len(a) != len(b) {
		return false
	}
	colorPtrEq := func(x, y *gfxgo.Color) bool {
		if x == nil && y == nil {
			return true
		}
		if x == nil || y == nil {
			return false
		}
		return *x == *y
	}
	for i := range a {
		pa, pb := a[i], b[i]
		if pa.Align != pb.Align || pa.Level != pb.Level || pa.Bullet != pb.Bullet || pa.BulletAutoType != pb.BulletAutoType || pa.BulletNone != pb.BulletNone ||
			pptxFloatDiff(pa.LineSpacing, pb.LineSpacing, 1e-3) || pptxFloatDiff(pa.SpaceBefore, pb.SpaceBefore, 0.1) || pptxFloatDiff(pa.SpaceAfter, pb.SpaceAfter, 0.1) ||
			len(pa.Runs) != len(pb.Runs) {
			return false
		}
		for ri := range pa.Runs {
			ra, rb := pa.Runs[ri], pb.Runs[ri]
			if ra.FontFamily != rb.FontFamily || ra.FontEastAsia != rb.FontEastAsia || ra.FontCS != rb.FontCS ||
				pptxFloatDiff(ra.FontSize, rb.FontSize, 0.1) || ra.Bold != rb.Bold || ra.Italic != rb.Italic ||
				ra.Underline != rb.Underline || ra.UnderlineStyle != rb.UnderlineStyle || ra.Strikeout != rb.Strikeout || ra.DoubleStrike != rb.DoubleStrike ||
				ra.Color != rb.Color || !pptxScenePaintEqual(ra.Fill, rb.Fill) || !colorPtrEq(ra.Highlight, rb.Highlight) || !colorPtrEq(ra.UnderlineColor, rb.UnderlineColor) {
				return false
			}
		}
	}
	return true
}

// pptxMediaEqual 比对两个音视频媒体元素的内容、元数据、书签与字幕轨是否一致
// 入参: a 源媒体指针, b 目标媒体指针
// 返回: bool 两者是否一致
func pptxMediaEqual(a, b *SlideMedia) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if a.Kind != b.Kind || a.Format != b.Format || a.ExternalURI != b.ExternalURI ||
		a.AutoPlay != b.AutoPlay || a.Loop != b.Loop || pptxFloatDiff(a.Volume, b.Volume, 1e-3) ||
		a.TrimStartMs != b.TrimStartMs || a.TrimEndMs != b.TrimEndMs ||
		a.FadeInMs != b.FadeInMs || a.FadeOutMs != b.FadeOutMs ||
		a.PlayAcrossSlides != b.PlayAcrossSlides || a.HideDuringShow != b.HideDuringShow ||
		a.FullScreen != b.FullScreen || a.IsNarration != b.IsNarration ||
		!bytes.Equal(a.Data, b.Data) || !bytes.Equal(a.PosterData, b.PosterData) ||
		len(a.Bookmarks) != len(b.Bookmarks) || len(a.Captions) != len(b.Captions) {
		return false
	}
	for i := range a.Bookmarks {
		if a.Bookmarks[i] != b.Bookmarks[i] {
			return false
		}
	}
	for i := range a.Captions {
		ca, cb := a.Captions[i], b.Captions[i]
		if ca.Label != cb.Label || ca.Lang != cb.Lang || ca.Format != cb.Format || !bytes.Equal(ca.Data, cb.Data) {
			return false
		}
	}
	return true
}

// pptxSmartArtEqual 比对两个SmartArt部件包的全部XML与内嵌图片是否一致
// 入参: a 源SmartArt指针, b 目标SmartArt指针
// 返回: bool 两者是否一致
func pptxSmartArtEqual(a, b *SmartArtParts) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if !bytes.Equal(a.DataXML, b.DataXML) || !bytes.Equal(a.LayoutXML, b.LayoutXML) ||
		!bytes.Equal(a.QuickStyleXML, b.QuickStyleXML) || !bytes.Equal(a.ColorXML, b.ColorXML) ||
		!bytes.Equal(a.DrawingXML, b.DrawingXML) || len(a.Images) != len(b.Images) {
		return false
	}
	for k, va := range a.Images {
		vb, ok := b.Images[k]
		if !ok || !bytes.Equal(va, vb) {
			return false
		}
	}
	return true
}

// pptxCommentContentEqual 递归比对单条批注及其全部嵌套回复的正文、状态与数量是否构成严格双射一致
// 入参: a 源批注, b 目标批注
// 返回: bool 批注及全部回复内容是否一致
func pptxCommentContentEqual(a, b SlideComment) bool {
	if strings.TrimSpace(a.Text) != strings.TrimSpace(b.Text) || a.Status != b.Status || len(a.Replies) != len(b.Replies) {
		return false
	}
	if len(a.Replies) == 0 {
		return true
	}
	usedA := make([]bool, len(a.Replies))
	for bi, repB := range b.Replies {
		matched := false
		if repB.ID != "" {
			for ai, repA := range a.Replies {
				if usedA[ai] || repA.ID != repB.ID {
					continue
				}
				if pptxCommentContentEqual(repA, repB) {
					usedA[ai] = true
					matched = true
					break
				}
			}
		} else if bi < len(a.Replies) && !usedA[bi] && a.Replies[bi].ID == "" && pptxCommentContentEqual(a.Replies[bi], repB) {
			usedA[bi] = true
			matched = true
		}
		if !matched {
			return false
		}
	}
	return true
}

// pptxCompareTable 逐行列比对两个幻灯片表格的尺寸与单元格文本差异
// 入参: a 源表格指针, b 目标表格指针
// 返回: []string 差异说明列表
func pptxCompareTable(a, b *SlideTable) []string {
	if a == nil && b == nil {
		return nil
	}
	if a == nil || b == nil {
		return []string{"table presence changed"}
	}
	var diffs []string
	if len(a.Rows) != len(b.Rows) {
		diffs = append(diffs, "table rows changed: "+strconv.Itoa(len(a.Rows))+" -> "+strconv.Itoa(len(b.Rows)))
	}
	if len(a.ColWidths) != len(b.ColWidths) {
		diffs = append(diffs, "table cols changed: "+strconv.Itoa(len(a.ColWidths))+" -> "+strconv.Itoa(len(b.ColWidths)))
	}
	minR := min(len(a.Rows), len(b.Rows))
	for r := 0; r < minR; r++ {
		minC := min(len(a.Rows[r]), len(b.Rows[r]))
		for c := 0; c < minC; c++ {
			ta := strings.TrimSpace(pptxParagraphsPlainText(a.Rows[r][c].Paragraphs))
			tb := strings.TrimSpace(pptxParagraphsPlainText(b.Rows[r][c].Paragraphs))
			if ta != tb {
				diffs = append(diffs, "cell("+strconv.Itoa(r)+","+strconv.Itoa(c)+") changed: "+ta+" -> "+tb)
			}
		}
	}
	return diffs
}

// pptxCompareChart 比对两个幻灯片图表的类型、标题、分类标签与系列数值差异
// 入参: a 源图表指针, b 目标图表指针
// 返回: []string 差异说明列表
func pptxCompareChart(a, b *Chart) []string {
	if a == nil && b == nil {
		return nil
	}
	if a == nil || b == nil {
		return []string{"chart presence changed"}
	}
	var diffs []string
	if a.Type != b.Type {
		diffs = append(diffs, "chart type changed")
	}
	if a.Title != b.Title {
		diffs = append(diffs, "chart title changed: "+a.Title+" -> "+b.Title)
	}
	if len(a.Series) != len(b.Series) {
		diffs = append(diffs, "chart series count changed: "+strconv.Itoa(len(a.Series))+" -> "+strconv.Itoa(len(b.Series)))
	}
	minS := min(len(a.Series), len(b.Series))
	for i := 0; i < minS; i++ {
		sa, sb := a.Series[i], b.Series[i]
		if sa.Name != sb.Name {
			diffs = append(diffs, "series["+strconv.Itoa(i)+"] name changed: "+sa.Name+" -> "+sb.Name)
		}
		if !slices.Equal(sa.Categories, sb.Categories) {
			diffs = append(diffs, "series["+strconv.Itoa(i)+"] categories changed")
		}
		levelsDiff := len(sa.CategoryLevels) != len(sb.CategoryLevels)
		if !levelsDiff {
			for li := range sa.CategoryLevels {
				if !slices.Equal(sa.CategoryLevels[li], sb.CategoryLevels[li]) {
					levelsDiff = true
					break
				}
			}
		}
		if levelsDiff {
			diffs = append(diffs, "series["+strconv.Itoa(i)+"] category levels changed")
		}
		if len(sa.Values) != len(sb.Values) {
			diffs = append(diffs, "series["+strconv.Itoa(i)+"] length changed: "+strconv.Itoa(len(sa.Values))+" -> "+strconv.Itoa(len(sb.Values)))
		} else {
			for vi := range sa.Values {
				if pptxFloatDiff(sa.Values[vi], sb.Values[vi], 1e-6) {
					diffs = append(diffs, "series["+strconv.Itoa(i)+"]["+strconv.Itoa(vi)+"] value changed")
					break
				}
			}
		}
		if len(sa.XValues) != len(sb.XValues) {
			diffs = append(diffs, "series["+strconv.Itoa(i)+"] xValues length changed")
		} else {
			for vi := range sa.XValues {
				if pptxFloatDiff(sa.XValues[vi], sb.XValues[vi], 1e-6) {
					diffs = append(diffs, "series["+strconv.Itoa(i)+"]["+strconv.Itoa(vi)+"] xValue changed")
					break
				}
			}
		}
		if len(sa.BubbleSizes) != len(sb.BubbleSizes) {
			diffs = append(diffs, "series["+strconv.Itoa(i)+"] bubbleSizes length changed")
		} else {
			for vi := range sa.BubbleSizes {
				if pptxFloatDiff(sa.BubbleSizes[vi], sb.BubbleSizes[vi], 1e-6) {
					diffs = append(diffs, "series["+strconv.Itoa(i)+"]["+strconv.Itoa(vi)+"] bubbleSize changed")
					break
				}
			}
		}
	}
	return diffs
}

// pptxCompareComments 比对两张幻灯片的批注增删改数量（递归比对回复正文变更）
// 入参: a 源批注列表, b 目标批注列表
// 返回: int 新增数, int 删除数, int 修改数
func pptxCompareComments(a, b []SlideComment) (added, removed, modified int) {
	keyOf := func(c SlideComment, idx int) string {
		if c.ID != "" {
			return "id:" + c.ID
		}
		return "pos:" + c.Author + "#" + strconv.Itoa(idx)
	}
	mapA := make(map[string]SlideComment, len(a))
	for i, c := range a {
		mapA[keyOf(c, i)] = c
	}
	seen := make(map[string]bool, len(b))
	for i, c := range b {
		k := keyOf(c, i)
		seen[k] = true
		oldC, ok := mapA[k]
		if !ok {
			added++
			continue
		}
		if !pptxCommentContentEqual(oldC, c) {
			modified++
		}
	}
	for k := range mapA {
		if !seen[k] {
			removed++
		}
	}
	return added, removed, modified
}

// pptxMovedMatchMask 基于按新页序排列的旧索引序列最长严格递增子序列(LIS)精确识别真正发生乱序移动的匹配项
// 入参: oiSeq 按新页序排列的对应旧页索引切片
// 返回: []bool 与oiSeq等长的乱序移动标记切片
func pptxMovedMatchMask(oiSeq []int) []bool {
	n := len(oiSeq)
	moved := make([]bool, n)
	if n <= 1 {
		return moved
	}
	tails := make([]int, 0, n)
	prev := make([]int, n)
	for i := range prev {
		prev[i] = -1
	}
	for i, v := range oiSeq {
		lo, hi := 0, len(tails)
		for lo < hi {
			mid := (lo + hi) / 2
			if oiSeq[tails[mid]] < v {
				lo = mid + 1
			} else {
				hi = mid
			}
		}
		if lo > 0 {
			prev[i] = tails[lo-1]
		}
		if lo == len(tails) {
			tails = append(tails, i)
		} else {
			tails[lo] = i
		}
	}
	inLIS := make([]bool, n)
	for idx := tails[len(tails)-1]; idx >= 0; idx = prev[idx] {
		inLIS[idx] = true
	}
	for i := range moved {
		moved[i] = !inLIS[i]
	}
	return moved
}

// pptxCompareElementSlices 递归比对两组同级幻灯片元素（含组合形状Children）的结构、几何、格式、表格、图表与图像/SVG差异
// 入参: aElems 源元素指针切片, bElems 目标元素指针切片, opt 比较配置选项, diffs 输出元素差异切片地址, tableDiffs 输出表格差异切片地址, chartDiffs 输出图表差异切片地址
func pptxCompareElementSlices(aElems, bElems []*SlideElement, opt PresentationCompareOptions, diffs *[]SlideElementDiff, tableDiffs *[]string, chartDiffs *[]string) {
	tol := opt.PositionTolerancePt
	if tol <= 0 {
		tol = 0.5
	}
	usedA := make([]bool, len(aElems))
	usedB := make([]bool, len(bElems))
	type elemPair struct {
		ai int
		bi int
	}
	var pairs []elemPair
	for bi, eb := range bElems {
		if eb == nil {
			continue
		}
		for ai, ea := range aElems {
			if usedA[ai] || ea == nil {
				continue
			}
			if (ea.ShapeID > 0 && ea.ShapeID == eb.ShapeID && ea.Kind == eb.Kind) || (ea.Placeholder != "" && ea.Placeholder == eb.Placeholder && ea.PlaceholderIndex == eb.PlaceholderIndex) {
				usedA[ai] = true
				usedB[bi] = true
				pairs = append(pairs, elemPair{ai: ai, bi: bi})
				break
			}
		}
	}
	for bi, eb := range bElems {
		if usedB[bi] || eb == nil {
			continue
		}
		for ai, ea := range aElems {
			if usedA[ai] || ea == nil || ea.Kind != eb.Kind {
				continue
			}
			if eb.Name != "" && strings.EqualFold(ea.Name, eb.Name) {
				usedA[ai] = true
				usedB[bi] = true
				pairs = append(pairs, elemPair{ai: ai, bi: bi})
				break
			}
		}
	}
	for _, pr := range pairs {
		ea := aElems[pr.ai]
		eb := bElems[pr.bi]
		oldTxt := strings.TrimSpace(pptxParagraphsPlainText(ea.Paragraphs))
		newTxt := strings.TrimSpace(pptxParagraphsPlainText(eb.Paragraphs))
		var changes []string
		if oldTxt != newTxt {
			changes = append(changes, "text changed")
		}
		if math.Abs(ea.Bounds.Min.X-eb.Bounds.Min.X) > tol || math.Abs(ea.Bounds.Min.Y-eb.Bounds.Min.Y) > tol {
			changes = append(changes, "position changed")
		}
		if math.Abs(ea.Bounds.Width()-eb.Bounds.Width()) > tol || math.Abs(ea.Bounds.Height()-eb.Bounds.Height()) > tol {
			changes = append(changes, "size changed")
		}
		if math.Abs(ea.Rotation-eb.Rotation) > 0.1 {
			changes = append(changes, "rotation changed")
		}
		if ea.Hidden != eb.Hidden {
			changes = append(changes, "visibility changed")
		}
		if !opt.IgnoreFormatting {
			if ea.PresetGeometry != eb.PresetGeometry {
				changes = append(changes, "geometry changed")
			}
			if !pptxScenePaintEqual(ea.Fill, eb.Fill) {
				changes = append(changes, "fill changed")
			}
			if !pptxSceneStrokeEqual(ea.Stroke, eb.Stroke) {
				changes = append(changes, "stroke changed")
			}
			if oldTxt == newTxt && !pptxParagraphStylesEqual(ea.Paragraphs, eb.Paragraphs) {
				changes = append(changes, "text style changed")
			}
		}
		if td := pptxCompareTable(ea.Table, eb.Table); len(td) > 0 {
			changes = append(changes, td...)
			*tableDiffs = append(*tableDiffs, td...)
		}
		if cd := pptxCompareChart(ea.Chart, eb.Chart); len(cd) > 0 {
			changes = append(changes, cd...)
			*chartDiffs = append(*chartDiffs, cd...)
		}
		if ea.Kind == "image" {
			if !bytes.Equal(ea.ImageData, eb.ImageData) {
				changes = append(changes, "image data changed")
			}
			if !bytes.Equal(ea.SVGData, eb.SVGData) {
				changes = append(changes, "svg data changed")
			}
			if !bytes.Equal(ea.RawGraphicXML, eb.RawGraphicXML) {
				changes = append(changes, "graphic xml changed")
			}
		}
		if ea.Kind == "media" || ea.Media != nil || eb.Media != nil {
			if !pptxMediaEqual(ea.Media, eb.Media) {
				changes = append(changes, "media changed")
			}
		}
		if ea.Kind == "smartart" || ea.SmartArt != nil || eb.SmartArt != nil {
			if !pptxSmartArtEqual(ea.SmartArt, eb.SmartArt) {
				changes = append(changes, "smartart changed")
			}
		}
		if ea.Kind == "ole" || ea.Kind == "graphicFrame" {
			if !bytes.Equal(ea.RawGraphicXML, eb.RawGraphicXML) || !bytes.Equal(ea.ImageData, eb.ImageData) || !bytes.Equal(ea.SVGData, eb.SVGData) {
				changes = append(changes, ea.Kind+" changed")
			}
		}
		if len(changes) > 0 {
			*diffs = append(*diffs, SlideElementDiff{
				Kind:        SlideDiffModified,
				ShapeID:     eb.ShapeID,
				Name:        eb.Name,
				ElementKind: eb.Kind,
				OldText:     oldTxt,
				NewText:     newTxt,
				Changes:     changes,
			})
		}
		if len(ea.Children) > 0 || len(eb.Children) > 0 {
			aCh := make([]*SlideElement, len(ea.Children))
			for i := range ea.Children {
				aCh[i] = &ea.Children[i]
			}
			bCh := make([]*SlideElement, len(eb.Children))
			for i := range eb.Children {
				bCh[i] = &eb.Children[i]
			}
			pptxCompareElementSlices(aCh, bCh, opt, diffs, tableDiffs, chartDiffs)
		}
	}
	for ai, ea := range aElems {
		if usedA[ai] || ea == nil {
			continue
		}
		*diffs = append(*diffs, SlideElementDiff{
			Kind:        SlideDiffRemoved,
			ShapeID:     ea.ShapeID,
			Name:        ea.Name,
			ElementKind: ea.Kind,
			OldText:     strings.TrimSpace(pptxParagraphsPlainText(ea.Paragraphs)),
			Changes:     []string{"element removed"},
		})
	}
	for bi, eb := range bElems {
		if usedB[bi] || eb == nil {
			continue
		}
		*diffs = append(*diffs, SlideElementDiff{
			Kind:        SlideDiffAdded,
			ShapeID:     eb.ShapeID,
			Name:        eb.Name,
			ElementKind: eb.Kind,
			NewText:     strings.TrimSpace(pptxParagraphsPlainText(eb.Paragraphs)),
			Changes:     []string{"element added"},
		})
	}
}

// pptxCompareSlideElements 比对两张配对幻灯片内的全部形状、文本框、图像、表格、图表与组合子元素差异
// 入参: a 源幻灯片指针, b 目标幻灯片指针, opt 比较配置选项
// 返回: []SlideElementDiff 元素差异列表, []string 表格差异摘要, []string 图表差异摘要
func pptxCompareSlideElements(a, b *Slide, opt PresentationCompareOptions) ([]SlideElementDiff, []string, []string) {
	var diffs []SlideElementDiff
	var tableDiffs []string
	var chartDiffs []string
	pptxCompareElementSlices(a.Elements, b.Elements, opt, &diffs, &tableDiffs, &chartDiffs)
	return diffs, tableDiffs, chartDiffs
}

// pptxIsExternalURI 判断URI字符串是否为指向演示文稿外部的链接地址
// 入参: uri 待判定链接地址
// 返回: bool 是否为外部链接
func pptxIsExternalURI(uri string) bool {
	low := strings.ToLower(strings.TrimSpace(uri))
	if low == "" || pptxIsInternalSlideURI(low) {
		return false
	}
	return strings.HasPrefix(low, "http://") ||
		strings.HasPrefix(low, "https://") ||
		strings.HasPrefix(low, "mailto:") ||
		strings.HasPrefix(low, "ftp://") ||
		strings.HasPrefix(low, "file:") ||
		strings.HasPrefix(low, "\\\\")
}

// pptxIsRectOffSlide 判断矩形（含零宽或零高退化线段）是否完全位于幻灯片可视画布之外
// 入参: r 待检测画布坐标矩形, slideW 幻灯片宽度pt, slideH 幻灯片高度pt
// 返回: bool 是否完全位于画布外
func pptxIsRectOffSlide(r gfxgo.Rect, slideW, slideH float64) bool {
	if slideW <= 0 || slideH <= 0 || r.Max.X < r.Min.X || r.Max.Y < r.Min.Y {
		return false
	}
	w, h := r.Width(), r.Height()
	if w == 0 && h == 0 {
		return false
	}
	offX := (w > 0 && (r.Max.X <= 0 || r.Min.X >= slideW)) || (w == 0 && (r.Max.X < 0 || r.Min.X > slideW))
	offY := (h > 0 && (r.Max.Y <= 0 || r.Min.Y >= slideH)) || (h == 0 && (r.Max.Y < 0 || r.Min.Y > slideH))
	return offX || offY
}

// pptxTransformRectAllowDegenerate 将矩形（含零宽或零高退化线段）四个角经仿射矩阵变换后返回轴对齐包围盒
// 入参: r 局部矩形, m 仿射变换矩阵
// 返回: gfxgo.Rect 变换后的包围盒
func pptxTransformRectAllowDegenerate(r gfxgo.Rect, m gfxgo.Matrix) gfxgo.Rect {
	if r.Max.X < r.Min.X || r.Max.Y < r.Min.Y {
		return gfxgo.Rect{}
	}
	if m.IsZero() || m.IsIdentity() {
		return r
	}
	p0 := m.TransformPoint(r.Min)
	p1 := m.TransformPoint(gfxgo.Pt(r.Max.X, r.Min.Y))
	p2 := m.TransformPoint(r.Max)
	p3 := m.TransformPoint(gfxgo.Pt(r.Min.X, r.Max.Y))
	return gfxgo.Rect{
		Min: gfxgo.Pt(min(min(p0.X, p1.X), min(p2.X, p3.X)), min(min(p0.Y, p1.Y), min(p2.Y, p3.Y))),
		Max: gfxgo.Pt(max(max(p0.X, p1.X), max(p2.X, p3.X)), max(max(p0.Y, p1.Y), max(p2.Y, p3.Y))),
	}
}

// pptxElementWorldBounds 计算元素在组合变换与缩放传播后的画布坐标包围盒（支持零宽或零高退化线段）
// 入参: el 待计算元素指针, parentMat 父级累计矩阵, grpScale 父组合非等比缩放映射
// 返回: gfxgo.Rect 画布坐标包围盒, dmlTransform 生效变换结构
func pptxElementWorldBounds(el *SlideElement, parentMat gfxgo.Matrix, grpScale pptxGroupScaleMap) (gfxgo.Rect, dmlTransform) {
	if el == nil {
		return gfxgo.Rect{}, dmlTransform{}
	}
	bounds := el.Bounds
	if el.Kind == "group" {
		var chBounds gfxgo.Rect
		if el.GroupChildBounds != nil {
			chBounds = *el.GroupChildBounds
		} else {
			chBounds = pptxGroupChildrenBounds(el.Children, bounds)
		}
		if bounds.Empty() && !chBounds.Empty() {
			bounds = chBounds
		}
		grpXF := dmlTransform{
			X:        bounds.Min.X,
			Y:        bounds.Min.Y,
			W:        bounds.Width(),
			H:        bounds.Height(),
			Rot:      el.Rotation,
			FlipH:    el.FlipH,
			FlipV:    el.FlipV,
			HasChOff: true,
			ChX:      chBounds.Min.X,
			ChY:      chBounds.Min.Y,
			ChW:      chBounds.Width(),
			ChH:      chBounds.Height(),
		}
		effXF, _, _ := pptxMapTransformByGroupScale(grpXF, grpScale)
		if effXF.W < 0 || effXF.H < 0 || (effXF.W == 0 && effXF.H == 0) {
			return gfxgo.Rect{}, effXF
		}
		rigidMat := dmlTransformMatrix(effXF)
		worldMat := rigidMat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			worldMat = parentMat.Mul(rigidMat)
		}
		return pptxTransformRectAllowDegenerate(gfxgo.RectXYWH(0, 0, effXF.W, effXF.H), worldMat), effXF
	}
	if bounds.Max.X < bounds.Min.X || bounds.Max.Y < bounds.Min.Y || (bounds.Width() == 0 && bounds.Height() == 0) {
		return gfxgo.Rect{}, dmlTransform{}
	}
	if !grpScale.active && (parentMat.IsZero() || parentMat.IsIdentity()) && el.Rotation == 0 && !el.FlipH && !el.FlipV {
		return bounds, dmlTransform{X: bounds.Min.X, Y: bounds.Min.Y, W: bounds.Width(), H: bounds.Height()}
	}
	xf := dmlTransform{
		X:     bounds.Min.X,
		Y:     bounds.Min.Y,
		W:     bounds.Width(),
		H:     bounds.Height(),
		Rot:   el.Rotation,
		FlipH: el.FlipH,
		FlipV: el.FlipV,
	}
	effXF, _, _ := pptxMapTransformByGroupScale(xf, grpScale)
	if effXF.W < 0 || effXF.H < 0 || (effXF.W == 0 && effXF.H == 0) {
		return gfxgo.Rect{}, effXF
	}
	rigidMat := dmlTransformMatrix(effXF)
	worldMat := rigidMat
	if !parentMat.IsZero() && !parentMat.IsIdentity() {
		worldMat = parentMat.Mul(rigidMat)
	}
	return pptxTransformRectAllowDegenerate(gfxgo.RectXYWH(0, 0, effXF.W, effXF.H), worldMat), effXF
}

// pptxPruneElementNode 递归清理单个元素及其组合子树中的隐藏对象与幻灯片外对象并累计统计
// 入参: el 待检测元素指针, rmOffSlide 是否移除幻灯片外对象, rmHidden 是否移除隐藏对象, slideW 幻灯片宽度pt, slideH 幻灯片高度pt, parentMat 父级累计矩阵, grpScale 父组合缩放映射, rep 清理统计报告指针
// 返回: bool 该元素是否应保留
func pptxPruneElementNode(el *SlideElement, rmOffSlide, rmHidden bool, slideW, slideH float64, parentMat gfxgo.Matrix, grpScale pptxGroupScaleMap, rep *PresentationSanitizeReport) bool {
	if el == nil {
		return false
	}
	if rmHidden && el.Hidden {
		rep.HiddenObjectsRemoved++
		return false
	}
	worldRect, effXF := pptxElementWorldBounds(el, parentMat, grpScale)
	if rmOffSlide && pptxIsRectOffSlide(worldRect, slideW, slideH) {
		rep.OffSlideObjectsRemoved++
		return false
	}
	if len(el.Children) > 0 {
		nextMat := parentMat
		nextScale := grpScale
		if el.Kind == "group" {
			var chBounds gfxgo.Rect
			if el.GroupChildBounds != nil {
				chBounds = *el.GroupChildBounds
			} else {
				chBounds = pptxGroupChildrenBounds(el.Children, el.Bounds)
			}
			rigidMat := dmlTransformMatrix(effXF)
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				nextMat = parentMat.Mul(rigidMat)
			} else {
				nextMat = rigidMat
			}
			chW, chH := chBounds.Width(), chBounds.Height()
			if chW <= 0 {
				chW = effXF.W
			}
			if chH <= 0 {
				chH = effXF.H
			}
			sx, sy := 1.0, 1.0
			if chW > 0 && effXF.W > 0 {
				sx = effXF.W / chW
			}
			if chH > 0 && effXF.H > 0 {
				sy = effXF.H / chH
			}
			nextScale = pptxGroupScaleMap{
				active: true,
				chX:    chBounds.Min.X,
				chY:    chBounds.Min.Y,
				sx:     sx,
				sy:     sy,
			}
		}
		kept := el.Children[:0]
		for i := range el.Children {
			if pptxPruneElementNode(&el.Children[i], rmOffSlide, rmHidden, slideW, slideH, nextMat, nextScale, rep) {
				kept = append(kept, el.Children[i])
			}
		}
		if len(kept) != len(el.Children) {
			clear(el.Children[len(kept):])
			el.Children = kept
		}
	}
	return true
}

// pptxStripCommentPersonalInfo 递归清除批注及回复中的作者标识、个人账号、@mention列表与mention域ID
// 入参: comments 批注切片
// 返回: bool 是否实际清除了任何个人信息
func pptxStripCommentPersonalInfo(comments []SlideComment) bool {
	cleared := false
	for i := range comments {
		c := &comments[i]
		if c.Author != "" || c.Initials != "" || c.AuthorID != "" || c.UserID != "" || c.ProviderID != "" {
			c.Author = ""
			c.Initials = ""
			c.AuthorID = ""
			c.UserID = ""
			c.ProviderID = ""
			cleared = true
		}
		if len(c.Mentions) > 0 {
			c.Mentions = nil
			cleared = true
		}
		for pi := range c.Paragraphs {
			for ri := range c.Paragraphs[pi].Runs {
				r := &c.Paragraphs[pi].Runs[ri]
				if strings.EqualFold(r.FieldType, "mention") && r.FieldID != "" {
					r.FieldID = ""
					cleared = true
				}
			}
		}
		if len(c.Replies) > 0 && pptxStripCommentPersonalInfo(c.Replies) {
			cleared = true
		}
	}
	return cleared
}

// pptxSlideContainsElement 递归检查指定元素指针是否归属于目标幻灯片或其组合形状子树
// 入参: s 幻灯片模型指针, target 待校验元素指针
// 返回: bool 元素是否归属于当前幻灯片
func pptxSlideContainsElement(s *Slide, target *SlideElement) bool {
	if s == nil || target == nil {
		return false
	}
	var walk func(el *SlideElement) bool
	walk = func(el *SlideElement) bool {
		if el == nil {
			return false
		}
		if el == target {
			return true
		}
		for i := range el.Children {
			if walk(&el.Children[i]) {
				return true
			}
		}
		return false
	}
	for _, item := range s.Elements {
		if walk(item) {
			return true
		}
	}
	return false
}

// pptxEnsureSlideJumpPartPath 为目标幻灯片返回用于Zoom内部关系稳定追踪的部件路径（新建页按需分配唯一jumpPartPath避免插删页导致目标错位）
// 入参: p 所属演示文稿指针, sl 目标幻灯片指针, presDir 演示文稿目录前缀（如"ppt/"）
// 返回: string 目标幻灯片稳定部件路径
func pptxEnsureSlideJumpPartPath(p *Presentation, sl *Slide, presDir string) string {
	if sl == nil {
		return ""
	}
	if clean := cleanOPCPartPath(sl.srcPartPath); clean != "" {
		return clean
	}
	if clean := cleanOPCPartPath(sl.jumpPartPath); clean != "" {
		return clean
	}
	if presDir == "" {
		presDir = "ppt/"
	}
	used := make(map[string]bool, len(p.Slides)*2)
	for _, item := range p.Slides {
		if item == nil {
			continue
		}
		if item.srcPartPath != "" {
			used[normalizeOPCPartName(item.srcPartPath)] = true
		}
		if item.jumpPartPath != "" {
			used[normalizeOPCPartName(item.jumpPartPath)] = true
		}
	}
	for n := 1; ; n++ {
		cand := presDir + "slides/slideRef" + strconv.Itoa(n) + ".xml"
		if !used[normalizeOPCPartName(cand)] {
			sl.jumpPartPath = cand
			return cand
		}
	}
}

// pptxSlideOwnPartPath 解析当前幻灯片在其所属演示文稿中的真实部件路径（优先srcPartPath/jumpPartPath，否则按真实索引推导）
// 入参: s 当前幻灯片指针, presDir 演示文稿目录前缀
// 返回: string 当前幻灯片部件路径, error 幻灯片未归属演示文稿错误
func pptxSlideOwnPartPath(s *Slide, presDir string) (string, error) {
	if s == nil || s.owner == nil {
		return "", fmt.Errorf("%w: slide is not attached to a presentation", ErrInvalidArgument)
	}
	if clean := cleanOPCPartPath(s.srcPartPath); clean != "" {
		return clean, nil
	}
	if clean := cleanOPCPartPath(s.jumpPartPath); clean != "" {
		return clean, nil
	}
	curIdx := -1
	for i, sl := range s.owner.Slides {
		if sl == s {
			curIdx = i
			break
		}
	}
	if curIdx < 0 {
		return "", fmt.Errorf("%w: slide does not belong to presentation", ErrInvalidArgument)
	}
	if presDir == "" {
		presDir = "ppt/"
	}
	return presDir + "slides/slide" + strconv.Itoa(curIdx+1) + ".xml", nil
}

// pptxIsValidThemeColorSlot 判断给定槽位名是否为合法的DrawingML主题颜色槽位
// 入参: slot 颜色槽位名称
// 返回: bool 是否合法
func pptxIsValidThemeColorSlot(slot string) bool {
	switch strings.ToLower(strings.TrimSpace(slot)) {
	case "dk1", "dark1", "lt1", "light1", "dk2", "dark2", "lt2", "light2",
		"accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
		"hlink", "hyperlink", "folhlink", "followedhyperlink":
		return true
	default:
		return false
	}
}

// pptxStripParagraphsExternalLinks 清除段落切片中各Run的超链接、单击动作与悬停动作外部链接URI
// 入参: paras 待清理段落切片
// 返回: int 移除的外部链接数量
func pptxStripParagraphsExternalLinks(paras []SlideParagraph) int {
	count := 0
	for pi := range paras {
		for ri := range paras[pi].Runs {
			r := &paras[pi].Runs[ri]
			if pptxIsExternalURI(r.LinkURI) {
				count++
				r.LinkURI = ""
			}
			if r.Action != nil && pptxIsExternalURI(r.Action.URI) {
				count++
				r.Action.URI = ""
			}
			if r.HoverAction != nil && pptxIsExternalURI(r.HoverAction.URI) {
				count++
				r.HoverAction.URI = ""
			}
		}
	}
	return count
}

// pptxStripElementExternalLinks 递归清除元素、文本片段、表格单元格与媒体中的外部链接URI
// 入参: el 目标元素指针
// 返回: int 移除的外部链接数量
func pptxStripElementExternalLinks(el *SlideElement) int {
	if el == nil {
		return 0
	}
	count := 0
	if pptxIsExternalURI(el.LinkURI) {
		count++
		el.LinkURI = ""
	}
	if el.Action != nil && pptxIsExternalURI(el.Action.URI) {
		count++
		el.Action.URI = ""
	}
	if el.HoverAction != nil && pptxIsExternalURI(el.HoverAction.URI) {
		count++
		el.HoverAction.URI = ""
	}
	if el.Media != nil && strings.TrimSpace(el.Media.ExternalURI) != "" {
		count++
		el.Media.ExternalURI = ""
	}
	count += pptxStripParagraphsExternalLinks(el.Paragraphs)
	if el.Table != nil {
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				count += pptxStripParagraphsExternalLinks(el.Table.Rows[r][c].Paragraphs)
			}
		}
	}
	for i := range el.Children {
		count += pptxStripElementExternalLinks(&el.Children[i])
	}
	return count
}

// LayoutOutlinePages 按PowerPoint“打印→大纲”格式生成分页大纲视图PageScene切片（含逐页编号、幻灯片标题与多级缩进正文自动分页）
// 页面尺寸优先采用演示文稿竖版备注页尺寸(NotesWidth×NotesHeight)，未设置或为横版(NotesWidth>NotesHeight)时回退默认竖版备注页尺寸(540×720pt)
// 字体优先采用演示文稿主题主副字体(Theme.Fonts.Major/Minor)，未配置时回退Calibri
// 入参: ctx 取消上下文，nil采用Background, opts 可选阅读器与字体配置项（支持WithSkipHiddenSlides/WithFonts/WithFontCache/WithSceneOutlineMode）
// 返回: []*PageScene 大纲打印视图页面场景列表, error 参数、取消或排版错误
func (p *Presentation) LayoutOutlinePages(ctx context.Context, opts ...ReaderOption) ([]*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	fonts, err := p.directFontCatalog(cfg)
	if err != nil {
		return nil, err
	}
	majorFont := "Calibri"
	minorFont := "Calibri"
	if p.Theme != nil {
		if f := strings.TrimSpace(p.Theme.Fonts.Major.Latin); f != "" {
			majorFont = f
		} else if f := strings.TrimSpace(p.Theme.Fonts.Major.EastAsia); f != "" {
			majorFont = f
		}
		if f := strings.TrimSpace(p.Theme.Fonts.Minor.Latin); f != "" {
			minorFont = f
		} else if f := strings.TrimSpace(p.Theme.Fonts.Minor.EastAsia); f != "" {
			minorFont = f
		}
	}
	pageW := p.NotesWidth
	pageH := p.NotesHeight
	if pageW <= 0 || pageH <= 0 || pageW > pageH {
		pageW = pptxDefaultNotesWidthPt
		pageH = pptxDefaultNotesHeightPt
	}
	firstNum := pptxEffectiveFirstSlideNum(p.FirstSlideNum, p.HasFirstSlideNum)
	blocks := make([]pptxOutlineSlideBlock, 0, len(p.Slides))
	for i, sl := range p.Slides {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if sl == nil || (cfg.skipHiddenSlides && sl.Hidden) {
			continue
		}
		blocks = append(blocks, pptxExtractSlideOutlineBlock(sl, firstNum+i))
	}
	materialize := cfg.sceneOutlineMode != SceneOutlineSkip
	contentLeft := pptxOutlineMarginX + pptxOutlineGutterW
	contentRight := pageW - pptxOutlineMarginX
	contentBottom := pageH - pptxOutlineMarginY - 18.0
	titleMaxW := math.Max(contentRight-contentLeft, 120.0)
	titleLineH := pptxOutlineTitleFontSize * 1.38
	bodyLineH := pptxOutlineBodyFontSize * 1.42
	iconStroke := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x64, 0x74, 0x8B)), Width: 0.85}
	iconFill := SolidScenePaint(rgb8Color(0xF8, 0xFA, 0xFC))
	titleColor := rgb8Color(0x0F, 0x17, 0x2A)
	bodyColor := rgb8Color(0x33, 0x41, 0x55)
	numColor := rgb8Color(0x47, 0x55, 0x69)
	var pages []*PageScene
	var curScene *PageScene
	curY := pptxOutlineMarginY
	newOutlinePage := func() bool {
		sc := &PageScene{
			Index:      len(pages),
			Width:      pageW,
			Height:     pageH,
			Background: gfxgo.White,
		}
		pages = append(pages, sc)
		curScene = sc
		curY = pptxOutlineMarginY
		pageNumStr := strconv.Itoa(len(pages))
		pNum := pptxBuildSceneTextArena(sc, fonts, pageW-pptxOutlineMarginX-16.0, pageH-pptxOutlineMarginY+2.0, 9.0, minorFont, 0, false, false, numColor, pageNumStr, nil)
		sc.AddText(pNum)
		return true
	}
	if len(blocks) == 0 {
		if newOutlinePage() && materialize {
			materializePageSceneOutlines(pages[0], false)
		}
		return pages, nil
	}
	if !newOutlinePage() {
		return pages, nil
	}
	for _, blk := range blocks {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		titleText := blk.title
		if titleText == "" {
			titleText = "(无标题幻灯片)"
		}
		var titleLines []string
		for _, seg := range strings.Split(titleText, "\n") {
			if seg := strings.TrimSpace(seg); seg != "" {
				titleLines = append(titleLines, pptxWrapOutlineText(seg, majorFont, pptxOutlineTitleFontSize, true, titleMaxW, fonts)...)
			}
		}
		if len(titleLines) == 0 {
			titleLines = []string{"(无标题幻灯片)"}
		}
		minNeeded := float64(len(titleLines))*titleLineH + 6.0
		if len(blk.entries) > 0 {
			minNeeded += bodyLineH
		}
		if curY > pptxOutlineMarginY+1.0 && curY+minNeeded > contentBottom {
			if !newOutlinePage() {
				goto doneOutline
			}
		}
		numStr := strconv.Itoa(blk.slideNum)
		numST := pptxBuildSceneTextArena(curScene, fonts, pptxOutlineMarginX, curY+1.0, 10.0, minorFont, 0, true, false, numColor, numStr, nil)
		curScene.AddText(numST)
		var ipb gfxgo.PathBuilder
		ipb.AddRect(gfxgo.RectXYWH(pptxOutlineMarginX+22.0, curY+2.0, 16.0, 11.0))
		curScene.AddPath(&ScenePath{Path: ipb.Build(), Fill: iconFill, FillRule: gfxgo.FillNonZero, Stroke: iconStroke, Matrix: gfxgo.Identity(), Opacity: 1})
		for _, tl := range titleLines {
			if curY+titleLineH > contentBottom {
				if !newOutlinePage() {
					goto doneOutline
				}
			}
			st := pptxBuildSceneTextArena(curScene, fonts, contentLeft, curY, pptxOutlineTitleFontSize, majorFont, 0, true, false, titleColor, tl, nil)
			curScene.AddText(st)
			curY += titleLineH
		}
		curY += 3.0
		for _, ent := range blk.entries {
			indent := float64(ent.level+1) * pptxOutlineIndentStep
			entryX := contentLeft + indent
			availW := math.Max(contentRight-entryX-12.0, 80.0)
			wrapped := pptxWrapOutlineText(ent.text, minorFont, pptxOutlineBodyFontSize, false, availW, fonts)
			for li, line := range wrapped {
				if curY+bodyLineH > contentBottom {
					if !newOutlinePage() {
						goto doneOutline
					}
				}
				if li == 0 {
					bt := pptxBuildSceneTextArena(curScene, fonts, entryX-10.0, curY, pptxOutlineBodyFontSize, minorFont, 0, false, false, numColor, pptxOutlineBulletGlyph(ent.level), nil)
					curScene.AddText(bt)
				}
				st := pptxBuildSceneTextArena(curScene, fonts, entryX, curY, pptxOutlineBodyFontSize, minorFont, 0, false, false, bodyColor, line, nil)
				curScene.AddText(st)
				curY += bodyLineH
			}
		}
		curY += 10.0
	}
doneOutline:
	if materialize {
		for _, sc := range pages {
			materializePageSceneOutlines(sc, false)
		}
	}
	return pages, nil
}

// AddMediaCaption 向幻灯片音视频媒体元素添加一条内嵌WebVTT或TTML字幕轨（支持组合形状内媒体元素归属校验）
// 入参: el 目标音视频SlideElement指针, caption 字幕轨元数据与内容字节
// 返回: error 参数非法、元素不归属幻灯片或元素非媒体错误
func (s *Slide) AddMediaCaption(el *SlideElement, caption SlideMediaCaption) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	if el.Media == nil {
		return fmt.Errorf("%w: element is not a media element", ErrInvalidArgument)
	}
	if len(caption.Data) == 0 {
		return fmt.Errorf("%w: empty caption data", ErrInvalidArgument)
	}
	if !pptxSlideContainsElement(s, el) {
		return fmt.Errorf("%w: media element does not belong to slide", ErrInvalidArgument)
	}
	cp := SlideMediaCaption{
		Label:  strings.TrimSpace(caption.Label),
		Lang:   strings.TrimSpace(caption.Lang),
		Format: strings.TrimPrefix(strings.ToLower(strings.TrimSpace(caption.Format)), "."),
		Data:   bytes.Clone(caption.Data),
	}
	if cp.Format == "" {
		if bytes.Contains(bytes.ToLower(cp.Data), []byte("<tt")) {
			cp.Format = "ttml"
		} else {
			cp.Format = "vtt"
		}
	}
	el.Media.Captions = append(el.Media.Captions, cp)
	return nil
}

// MediaCaptions 返回幻灯片音视频媒体元素关联的全部字幕轨深拷贝切片（支持组合形状内媒体元素归属校验）
// 入参: el 目标音视频SlideElement指针
// 返回: []SlideMediaCaption 字幕轨列表副本
func (s *Slide) MediaCaptions(el *SlideElement) []SlideMediaCaption {
	if s == nil || el == nil || el.Media == nil || !pptxSlideContainsElement(s, el) || len(el.Media.Captions) == 0 {
		return nil
	}
	out := make([]SlideMediaCaption, len(el.Media.Captions))
	for i, c := range el.Media.Captions {
		c.Data = bytes.Clone(c.Data)
		out[i] = c
	}
	return out
}

// DeleteMediaCaption 按0基索引删除幻灯片音视频媒体元素中的指定字幕轨（支持组合形状内媒体元素归属校验）
// 入参: el 目标音视频SlideElement指针, index 0基字幕轨索引
// 返回: error 参数非法、元素不归属幻灯片或索引越界错误
func (s *Slide) DeleteMediaCaption(el *SlideElement, index int) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	if el.Media == nil {
		return fmt.Errorf("%w: element is not a media element", ErrInvalidArgument)
	}
	if !pptxSlideContainsElement(s, el) {
		return fmt.Errorf("%w: media element does not belong to slide", ErrInvalidArgument)
	}
	if index < 0 || index >= len(el.Media.Captions) {
		return fmt.Errorf("%w: caption index %d out of [0,%d)", ErrOutOfRange, index, len(el.Media.Captions))
	}
	el.Media.Captions = append(el.Media.Captions[:index], el.Media.Captions[index+1:]...)
	return nil
}

// SetTransitionTiming 配置当前幻灯片切换(<p:transition>)的自动换片时间（毫秒）与单击换片开关（与<p:timing>动画时间轴无关，会重置原始切换扩展XML以触发重新序列化）
// 入参: advanceAfterMs 自动换片时间（毫秒，<0表示关闭自动换片）, advanceOnClick 是否允许鼠标单击换片
// 返回: error 接收者为空错误
func (s *Slide) SetTransitionTiming(advanceAfterMs int, advanceOnClick bool) error {
	if s == nil {
		return ErrNilArgument
	}
	if s.Transition == nil {
		s.Transition = &SlideTransition{}
	}
	ac := advanceOnClick
	s.Transition.AdvanceClick = &ac
	if advanceAfterMs < 0 {
		s.Transition.AdvanceAfterMs = 0
		s.Transition.HasAdvanceAfter = false
	} else {
		s.Transition.AdvanceAfterMs = advanceAfterMs
		s.Transition.HasAdvanceAfter = true
	}
	s.Transition.RawXML = nil
	s.Transition.rawSnap = ""
	return nil
}

// AddNarrationAudio 向幻灯片添加带IsNarration标记的演示者旁白音轨（默认自动播放且放映时隐藏图标）
// 入参: bounds 音频图标外框pt, audioData 音频原始字节, format 音频格式扩展名（如"wav"/"mp3"/"m4a"）
// 返回: *SlideElement 新建旁白音频元素指针, error 参数错误
func (s *Slide) AddNarrationAudio(bounds gfxgo.Rect, audioData []byte, format string) (*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil, fmt.Errorf("%w: invalid narration audio bounds", ErrInvalidArgument)
	}
	if len(audioData) == 0 {
		return nil, fmt.Errorf("%w: empty narration audio data", ErrInvalidArgument)
	}
	el := s.AddMedia(bounds, SlideMedia{
		Kind:           "audio",
		Data:           bytes.Clone(audioData),
		Format:         format,
		AutoPlay:       true,
		HideDuringShow: true,
		IsNarration:    true,
		Volume:         1.0,
	})
	return el, nil
}

// UpdateThemeVariant 深度编辑指定0基索引处的主题变体（支持修改名称、配色方案、颜色槽位覆写、主副字体与背景画刷）并清理旧RawXML以触发重新序列化
// 同时指定BackgroundFill与Background时BackgroundFill优先；ColorOverrides包含未知槽位名时返回ErrInvalidArgument
// 入参: index 0基主题变体索引, opts 变体深度编辑选项
// 返回: error 参数为空、越界、未知颜色槽位或变体主题解析错误
func (p *Presentation) UpdateThemeVariant(index int, opts ThemeVariantOptions) error {
	if p == nil {
		return ErrNilArgument
	}
	if index < 0 || index >= len(p.ThemeVariants) {
		return fmt.Errorf("%w: theme variant index %d out of [0,%d)", ErrOutOfRange, index, len(p.ThemeVariants))
	}
	for slot := range opts.ColorOverrides {
		if !pptxIsValidThemeColorSlot(slot) {
			return fmt.Errorf("%w: unknown theme color slot %q", ErrInvalidArgument, slot)
		}
	}
	v := &p.ThemeVariants[index]
	if v.Theme == nil {
		if len(v.RawXML) > 0 {
			parsed, err := ParseThemeXML(v.RawXML)
			if err != nil {
				return err
			}
			v.Theme = parsed
		} else {
			v.Theme = DefaultTheme()
		}
	}
	if opts.Name != "" {
		v.Name = opts.Name
		v.Theme.Name = opts.Name
	}
	if opts.Colors != nil {
		v.Theme.Colors = *opts.Colors
	}
	for slot, col := range opts.ColorOverrides {
		switch strings.ToLower(strings.TrimSpace(slot)) {
		case "dk1", "dark1":
			v.Theme.Colors.Dark1 = col
		case "lt1", "light1":
			v.Theme.Colors.Light1 = col
		case "dk2", "dark2":
			v.Theme.Colors.Dark2 = col
		case "lt2", "light2":
			v.Theme.Colors.Light2 = col
		case "accent1":
			v.Theme.Colors.Accent1 = col
		case "accent2":
			v.Theme.Colors.Accent2 = col
		case "accent3":
			v.Theme.Colors.Accent3 = col
		case "accent4":
			v.Theme.Colors.Accent4 = col
		case "accent5":
			v.Theme.Colors.Accent5 = col
		case "accent6":
			v.Theme.Colors.Accent6 = col
		case "hlink", "hyperlink":
			v.Theme.Colors.Hyperlink = col
		case "folhlink", "followedhyperlink":
			v.Theme.Colors.FollowedHyperlink = col
		}
	}
	if opts.Fonts != nil {
		mergeFontSpec := func(dst *ThemeFontSpec, src ThemeFontSpec) {
			if src.Latin != "" {
				dst.Latin = src.Latin
			}
			if src.EastAsia != "" {
				dst.EastAsia = src.EastAsia
			}
			if src.ComplexScript != "" {
				dst.ComplexScript = src.ComplexScript
			}
			if len(src.Scripts) > 0 {
				if dst.Scripts == nil {
					dst.Scripts = make(map[string]string, len(src.Scripts))
				}
				for k, val := range src.Scripts {
					if k != "" && val != "" {
						dst.Scripts[k] = val
					}
				}
			}
		}
		if opts.Fonts.Name != "" {
			v.Theme.Fonts.Name = opts.Fonts.Name
		}
		mergeFontSpec(&v.Theme.Fonts.Major, opts.Fonts.Major)
		mergeFontSpec(&v.Theme.Fonts.Minor, opts.Fonts.Minor)
	}
	if opts.Background != nil || opts.BackgroundFill != nil {
		if v.Theme.FormatScheme == nil {
			v.Theme.FormatScheme = &ThemeFormatScheme{Name: "VariantFormat"}
		}
		var bgFill ThemeFillStyle
		if opts.BackgroundFill != nil {
			bgFill = *opts.BackgroundFill
		} else {
			bgFill = pptxThemeFillFromScenePaint(*opts.Background)
		}
		if len(v.Theme.FormatScheme.BackgroundFillStyles) == 0 {
			v.Theme.FormatScheme.BackgroundFillStyles = []ThemeFillStyle{bgFill, bgFill, bgFill}
		} else {
			v.Theme.FormatScheme.BackgroundFillStyles[0] = bgFill
		}
	}
	v.Theme.RawXML = nil
	v.RawXML = nil
	return nil
}

// DeleteThemeVariant 按0基索引删除演示文稿中的指定主题变体
// 入参: index 0基主题变体索引
// 返回: error 参数为空或越界错误
func (p *Presentation) DeleteThemeVariant(index int) error {
	if p == nil {
		return ErrNilArgument
	}
	if index < 0 || index >= len(p.ThemeVariants) {
		return fmt.Errorf("%w: theme variant index %d out of [0,%d)", ErrOutOfRange, index, len(p.ThemeVariants))
	}
	p.ThemeVariants = append(p.ThemeVariants[:index], p.ThemeVariants[index+1:]...)
	return nil
}

// AddSVG 向幻灯片添加原生矢量SVG图像元素并自动生成PNG光栅回退图（写出时自动编码asvg:svgBlip扩展）
// 入参: bounds 图像外框坐标pt, svgData SVG矢量原始字节
// 返回: *SlideElement 新建SVG图像元素指针, error 参数或SVG数据无效错误
func (s *Slide) AddSVG(bounds gfxgo.Rect, svgData []byte) (*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if len(bytes.TrimSpace(svgData)) == 0 {
		return nil, fmt.Errorf("%w: empty svg data", ErrInvalidArgument)
	}
	if bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil, fmt.Errorf("%w: invalid svg bounds", ErrInvalidArgument)
	}
	svgCopy := bytes.Clone(svgData)
	fbPNG, _, _, err := buildSVGBlipFallbackPNG(svgCopy, bounds.Width(), bounds.Height())
	if err != nil || len(fbPNG) == 0 {
		if err == nil {
			err = errors.New("empty svg fallback png")
		}
		return nil, fmt.Errorf("%w: invalid svg data: %w", ErrInvalidArgument, err)
	}
	el := &SlideElement{
		ShapeID:             s.nextShapeID(),
		Kind:                "image",
		Name:                "SVG " + strconv.Itoa(len(s.Elements)+1),
		Bounds:              bounds,
		ImageData:           svgCopy,
		ImageFormat:         "svg",
		SVGData:             svgCopy,
		FallbackImageData:   fbPNG,
		FallbackImageFormat: "png",
		PresetGeometry:      "rect",
	}
	s.Elements = append(s.Elements, el)
	return el, nil
}

// AddSlideZoom 向幻灯片添加PowerPoint 365幻灯片缩放定位(Slide Zoom)对象并绑定目标幻灯片关系与静态缩略图
// 入参: bounds 幻灯片缩放定位对象外框坐标pt, targetSlideIdx 目标0基幻灯片索引
// 返回: *SlideElement 新建幻灯片缩放定位(Slide Zoom)对象元素指针, error 参数非法或目标索引越界错误
func (s *Slide) AddSlideZoom(bounds gfxgo.Rect, targetSlideIdx int) (*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil, fmt.Errorf("%w: invalid slide zoom bounds", ErrInvalidArgument)
	}
	if s.owner == nil {
		return nil, fmt.Errorf("%w: slide is not attached to a presentation", ErrInvalidArgument)
	}
	if targetSlideIdx < 0 || targetSlideIdx >= len(s.owner.Slides) || s.owner.Slides[targetSlideIdx] == nil {
		return nil, fmt.Errorf("%w: target slide index %d out of range", ErrOutOfRange, targetSlideIdx)
	}
	presDir := pptxPartDirPrefix(cleanOPCPartPath(s.owner.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	curPart, err := pptxSlideOwnPartPath(s, presDir)
	if err != nil {
		return nil, err
	}
	targetSlide := s.owner.Slides[targetSlideIdx]
	targetPart := pptxEnsureSlideJumpPartPath(s.owner, targetSlide, presDir)
	targetSlideID := targetSlide.origSlideID
	if targetSlideID < pptxMinSlideID {
		used := make(map[int64]bool, len(s.owner.Slides))
		var maxID int64 = pptxMinSlideID - 1
		for _, slItem := range s.owner.Slides {
			if slItem != nil && slItem.origSlideID >= pptxMinSlideID {
				used[slItem.origSlideID] = true
				if slItem.origSlideID > maxID {
					maxID = slItem.origSlideID
				}
			}
		}
		pref := int64(pptxMinSlideID + targetSlideIdx)
		if !used[pref] && pref <= pptxMaxSlideID {
			targetSlideID = pref
		} else {
			next := maxID + 1
			if id, idErr := pptxAllocValidSlideID(pref, &next, used); idErr == nil {
				targetSlideID = id
			} else {
				targetSlideID = pref
			}
		}
		targetSlide.origSlideID = targetSlideID
	}
	targetRel := pptxResolveRelativeTarget(curPart, "/"+targetPart, "", curPart)
	shapeID := s.nextShapeID()
	name := "Slide Zoom " + strconv.Itoa(targetSlideIdx+1)
	previewPNG := pptxRenderSlideThumbnailPNG(s.owner, targetSlideIdx)
	imgFile := "slideZoom" + strconv.FormatUint(uint64(shapeID), 10) + ".png"
	imgPart := presDir + "media/" + imgFile
	imgRel := pptxResolveRelativeTarget(curPart, "/"+imgPart, "", curPart)
	slideRelID := "rIdZoomSlide1"
	imgRelID := "rIdZoomImg1"
	rawXML := pptxBuildZoomGraphicXML(false, shapeID, name, bounds, slideRelID, imgRelID, targetSlideID, "")
	el := &SlideElement{
		ShapeID:             shapeID,
		Kind:                "graphicFrame",
		Name:                name,
		Bounds:              bounds,
		ImageData:           previewPNG,
		ImageFormat:         "png",
		FallbackImageData:   previewPNG,
		FallbackImageFormat: "png",
		RawGraphicXML:       rawXML,
		srcPartPath:         curPart,
		rawRels: []opcRel{
			{ID: slideRelID, Type: pptxRelTypeSlide, Target: targetRel},
			{ID: imgRelID, Type: relTypeImage, Target: imgRel},
		},
		rawParts: map[string]OPCPart{
			imgPart: {Path: imgPart, ContentType: "image/png", Data: previewPNG},
		},
	}
	s.Elements = append(s.Elements, el)
	return el, nil
}

// AddSectionZoom 向幻灯片添加PowerPoint 365节缩放定位(Section Zoom)对象并绑定指定节首张幻灯片关系与静态缩略图
// 入参: bounds 节缩放定位对象外框坐标pt, sectionName 目标幻灯片节名称
// 返回: *SlideElement 新建节缩放定位(Section Zoom)对象元素指针, error 参数非法或未找到目标节错误
func (s *Slide) AddSectionZoom(bounds gfxgo.Rect, sectionName string) (*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil, fmt.Errorf("%w: invalid section zoom bounds", ErrInvalidArgument)
	}
	trimmed := strings.TrimSpace(sectionName)
	if trimmed == "" {
		return nil, fmt.Errorf("%w: empty section name", ErrInvalidArgument)
	}
	if s.owner == nil {
		return nil, fmt.Errorf("%w: slide is not attached to a presentation", ErrInvalidArgument)
	}
	var matchedSec *SlideSection
	for i := range s.owner.Sections {
		if strings.EqualFold(strings.TrimSpace(s.owner.Sections[i].Name), trimmed) {
			matchedSec = &s.owner.Sections[i]
			break
		}
	}
	if matchedSec == nil {
		return nil, fmt.Errorf("%w: section %q not found", ErrNotFound, sectionName)
	}
	targetIdx := -1
	for _, idx := range matchedSec.SlideIndices {
		if idx >= 0 && idx < len(s.owner.Slides) && s.owner.Slides[idx] != nil {
			targetIdx = idx
			break
		}
	}
	if targetIdx < 0 {
		return nil, fmt.Errorf("%w: section %q has no valid slides", ErrInvalidArgument, sectionName)
	}
	presDir := pptxPartDirPrefix(cleanOPCPartPath(s.owner.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	curPart, err := pptxSlideOwnPartPath(s, presDir)
	if err != nil {
		return nil, err
	}
	targetPart := pptxEnsureSlideJumpPartPath(s.owner, s.owner.Slides[targetIdx], presDir)
	targetRel := pptxResolveRelativeTarget(curPart, "/"+targetPart, "", curPart)
	secID := strings.TrimSpace(matchedSec.ID)
	if !pptxIsValidGUID(secID) {
		secID = generateOPCItemUUID()
		matchedSec.ID = secID
	}
	shapeID := s.nextShapeID()
	name := "Section Zoom " + matchedSec.Name
	previewPNG := pptxRenderSlideThumbnailPNG(s.owner, targetIdx)
	imgFile := "sectionZoom" + strconv.FormatUint(uint64(shapeID), 10) + ".png"
	imgPart := presDir + "media/" + imgFile
	imgRel := pptxResolveRelativeTarget(curPart, "/"+imgPart, "", curPart)
	slideRelID := "rIdZoomSlide1"
	imgRelID := "rIdZoomImg1"
	rawXML := pptxBuildZoomGraphicXML(true, shapeID, name, bounds, slideRelID, imgRelID, 0, secID)
	el := &SlideElement{
		ShapeID:             shapeID,
		Kind:                "graphicFrame",
		Name:                name,
		Bounds:              bounds,
		ImageData:           previewPNG,
		ImageFormat:         "png",
		FallbackImageData:   previewPNG,
		FallbackImageFormat: "png",
		RawGraphicXML:       rawXML,
		srcPartPath:         curPart,
		rawRels: []opcRel{
			{ID: slideRelID, Type: pptxRelTypeSlide, Target: targetRel},
			{ID: imgRelID, Type: relTypeImage, Target: imgRel},
		},
		rawParts: map[string]OPCPart{
			imgPart: {Path: imgPart, ContentType: "image/png", Data: previewPNG},
		},
	}
	s.Elements = append(s.Elements, el)
	return el, nil
}

// Compare 比较当前基准演示文稿与目标演示文稿的逐页增删移动、形状/文本/表格/图表/备注/批注与元数据差异
// 入参: other 目标对比演示文稿指针, opts 可选比较配置项（多次传入取末项）
// 返回: *PresentationDiff 结构化差异报告, error 参数为空错误
func (p *Presentation) Compare(other *Presentation, opts ...PresentationCompareOptions) (*PresentationDiff, error) {
	return p.CompareContext(context.Background(), other, opts...)
}

// CompareContext 携带上下文比较当前基准演示文稿与目标演示文稿的逐页结构与内容差异
// 入参: ctx 取消上下文，nil采用Background, other 目标对比演示文稿指针, opts 可选比较配置项（多次传入取末项）
// 返回: *PresentationDiff 结构化差异报告, error 参数为空或取消错误
func (p *Presentation) CompareContext(ctx context.Context, other *Presentation, opts ...PresentationCompareOptions) (*PresentationDiff, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if p == nil || other == nil {
		return nil, ErrNilArgument
	}
	var opt PresentationCompareOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	diff := &PresentationDiff{Equal: true}
	if math.Abs(p.Width-other.Width) > 0.1 || math.Abs(p.Height-other.Height) > 0.1 {
		diff.SlideSizeChanged = true
		diff.Equal = false
		diff.MetadataChanges = append(diff.MetadataChanges, "slide size changed")
	}
	if !opt.IgnoreFormatting && pptxThemeFingerprint(p.Theme) != pptxThemeFingerprint(other.Theme) {
		diff.ThemeChanged = true
		diff.Equal = false
		diff.MetadataChanges = append(diff.MetadataChanges, "theme changed")
	}
	if !opt.IgnoreMetadata {
		if p.Properties.Title != other.Properties.Title {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "title changed")
		}
		if p.Properties.Subject != other.Properties.Subject {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "subject changed")
		}
		if p.Properties.Creator != other.Properties.Creator {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "creator changed")
		}
		if p.Properties.Keywords != other.Properties.Keywords {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "keywords changed")
		}
		if p.Properties.Description != other.Properties.Description {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "description changed")
		}
		if p.Properties.LastModifiedBy != other.Properties.LastModifiedBy {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "lastModifiedBy changed")
		}
		if p.Properties.Category != other.Properties.Category {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "category changed")
		}
		if p.Properties.ContentStatus != other.Properties.ContentStatus {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "contentStatus changed")
		}
		if p.Properties.Revision != other.Properties.Revision {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "revision changed")
		}
		if p.Properties.Identifier != other.Properties.Identifier {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "identifier changed")
		}
		if p.Properties.Version != other.Properties.Version {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "version changed")
		}
		if p.Properties.Company != other.Properties.Company {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "company changed")
		}
		if p.Properties.Manager != other.Properties.Manager {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "manager changed")
		}
		if p.Properties.Language != other.Properties.Language {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "language changed")
		}
	}
	type indexedSlide struct {
		idx int
		sl  *Slide
	}
	var oldList []indexedSlide
	for i, sl := range p.Slides {
		if sl == nil || (opt.IgnoreHiddenSlides && sl.Hidden) {
			continue
		}
		oldList = append(oldList, indexedSlide{idx: i, sl: sl})
	}
	var newList []indexedSlide
	for i, sl := range other.Slides {
		if sl == nil || (opt.IgnoreHiddenSlides && sl.Hidden) {
			continue
		}
		newList = append(newList, indexedSlide{idx: i, sl: sl})
	}
	usedOld := make([]bool, len(oldList))
	usedNew := make([]bool, len(newList))
	type slideMatch struct {
		oi int
		ni int
	}
	var matches []slideMatch
	for ni, ns := range newList {
		if ns.sl.creationID == "" {
			continue
		}
		for oi, os := range oldList {
			if usedOld[oi] || os.sl.creationID == "" {
				continue
			}
			if os.sl.creationID == ns.sl.creationID {
				usedOld[oi] = true
				usedNew[ni] = true
				matches = append(matches, slideMatch{oi: oi, ni: ni})
				break
			}
		}
	}
	var oldSigs []*pptxSlideCompareSig
	for ni, ns := range newList {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if usedNew[ni] {
			continue
		}
		if oldSigs == nil {
			oldSigs = make([]*pptxSlideCompareSig, len(oldList))
		}
		newSig := pptxBuildSlideCompareSig(ns.sl)
		bestOI := -1
		bestScore := 0.45
		for oi, os := range oldList {
			if usedOld[oi] {
				continue
			}
			oldSig := oldSigs[oi]
			if oldSig == nil {
				oldSig = pptxBuildSlideCompareSig(os.sl)
				oldSigs[oi] = oldSig
			}
			sc := pptxSlideSimilarityBySig(oldSig, newSig)
			if oi == ni && sc >= 0.45 {
				sc += 0.05
			}
			if sc > bestScore {
				bestScore = sc
				bestOI = oi
			}
		}
		if bestOI >= 0 {
			usedOld[bestOI] = true
			usedNew[ni] = true
			matches = append(matches, slideMatch{oi: bestOI, ni: ni})
		}
	}
	slices.SortFunc(matches, func(a, b slideMatch) int {
		return cmp.Compare(a.ni, b.ni)
	})
	oiSeq := make([]int, len(matches))
	for i, m := range matches {
		oiSeq[i] = m.oi
	}
	movedMask := pptxMovedMatchMask(oiSeq)
	for oi, os := range oldList {
		if usedOld[oi] {
			continue
		}
		diff.Equal = false
		diff.RemovedSlides = append(diff.RemovedSlides, os.idx)
		diff.Slides = append(diff.Slides, SlideDiff{
			Kind:     SlideDiffRemoved,
			OldIndex: os.idx,
			NewIndex: -1,
			OldTitle: pptxSlidePlainTitle(os.sl),
			Summary:  []string{"slide removed"},
		})
	}
	for mi, m := range matches {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		os := oldList[m.oi]
		ns := newList[m.ni]
		sd := SlideDiff{
			Kind:     SlideDiffUnchanged,
			OldIndex: os.idx,
			NewIndex: ns.idx,
			OldTitle: pptxSlidePlainTitle(os.sl),
			NewTitle: pptxSlidePlainTitle(ns.sl),
		}
		moved := !opt.IgnoreSlideOrder && movedMask[mi]
		elemDiffs, tblDiffs, chDiffs := pptxCompareSlideElements(os.sl, ns.sl, opt)
		sd.ElementDiffs = elemDiffs
		sd.TableDiffs = tblDiffs
		sd.ChartDiffs = chDiffs
		if !opt.IgnoreNotes {
			oldNotes := strings.TrimSpace(os.sl.Notes)
			newNotes := strings.TrimSpace(ns.sl.Notes)
			if oldNotes != newNotes {
				sd.NotesChanged = true
				sd.OldNotes = oldNotes
				sd.NewNotes = newNotes
				sd.Summary = append(sd.Summary, "notes changed")
			}
		}
		if !opt.IgnoreComments {
			ca, cr, cm := pptxCompareComments(os.sl.Comments, ns.sl.Comments)
			sd.CommentsAdded = ca
			sd.CommentsRemoved = cr
			sd.CommentsModified = cm
			if ca > 0 || cr > 0 || cm > 0 {
				sd.Summary = append(sd.Summary, "comments changed")
			}
		}
		if !opt.IgnoreFormatting {
			if pptxTransitionSignature(os.sl.Transition) != pptxTransitionSignature(ns.sl.Transition) {
				sd.TransitionChanged = true
				sd.Summary = append(sd.Summary, "transition changed")
			}
			if os.sl.LayoutName != ns.sl.LayoutName {
				sd.LayoutChanged = true
				sd.Summary = append(sd.Summary, "layout changed")
			}
		}
		if os.sl.Hidden != ns.sl.Hidden {
			sd.HiddenChanged = true
			sd.Summary = append(sd.Summary, "hidden state changed")
		}
		contentChanged := len(elemDiffs) > 0 || sd.NotesChanged || sd.CommentsAdded > 0 || sd.CommentsRemoved > 0 || sd.CommentsModified > 0 || sd.TransitionChanged || sd.HiddenChanged || sd.LayoutChanged
		if len(elemDiffs) > 0 {
			sd.Summary = append(sd.Summary, strconv.Itoa(len(elemDiffs))+" element diff(s)")
		}
		if moved {
			diff.MovedSlides = append(diff.MovedSlides, [2]int{os.idx, ns.idx})
			sd.Summary = append(sd.Summary, "slide moved")
		}
		if contentChanged {
			sd.Kind = SlideDiffModified
			diff.ModifiedSlides = append(diff.ModifiedSlides, ns.idx)
			diff.Equal = false
		} else if moved {
			sd.Kind = SlideDiffMoved
			diff.Equal = false
		}
		diff.Slides = append(diff.Slides, sd)
	}
	for ni, ns := range newList {
		if usedNew[ni] {
			continue
		}
		diff.Equal = false
		diff.AddedSlides = append(diff.AddedSlides, ns.idx)
		diff.Slides = append(diff.Slides, SlideDiff{
			Kind:     SlideDiffAdded,
			OldIndex: -1,
			NewIndex: ns.idx,
			NewTitle: pptxSlidePlainTitle(ns.sl),
			Summary:  []string{"slide added"},
		})
	}
	return diff, nil
}

// InspectAndSanitize 按PresentationSanitizeOptions清理演示文稿批注、演讲者备注、隐藏页、幻灯片外对象、隐藏对象、文档属性、个人信息、外部链接、缩略图与审阅痕迹
// 入参: opts 文档检查器清理配置
// 返回: PresentationSanitizeReport 清理执行统计报告
func (p *Presentation) InspectAndSanitize(opts PresentationSanitizeOptions) PresentationSanitizeReport {
	var rep PresentationSanitizeReport
	if p == nil {
		return rep
	}
	all := opts.SanitizeAll
	rmProps := all || opts.RemoveProperties
	rmPersonal := all || opts.RemovePersonalInfo
	rmThumbs := all || opts.RemoveThumbnails
	rmComments := all || opts.RemoveComments
	rmNotes := all || opts.RemoveNotes
	rmOffSlide := all || opts.RemoveOffSlideObjects
	rmHiddenObjs := all || opts.RemoveHiddenObjects
	rmExtLinks := all || opts.RemoveExternalLinks
	rmRev := all || opts.RemoveRevisionHistory
	rmHidden := all || opts.RemoveHiddenSlides
	slideW := p.Width
	if slideW <= 0 {
		slideW = pptxDefaultWidthPt
	}
	slideH := p.Height
	if slideH <= 0 {
		slideH = pptxDefaultHeightPt
	}
	hadAnyProps := !p.Properties.isZero()
	hadPersonal := p.Properties.Creator != "" || p.Properties.LastModifiedBy != "" || p.Properties.Company != "" || p.Properties.Manager != ""
	if rmProps && hadAnyProps {
		p.Properties = DocumentProperties{}
		rep.PropertiesCleared = true
	}
	if rmPersonal {
		p.Properties.Creator = ""
		p.Properties.LastModifiedBy = ""
		p.Properties.Company = ""
		p.Properties.Manager = ""
		p.personalInfoStripped = true
	}
	if rmThumbs {
		if p.srcPkg != nil && !p.stripThumbnails {
			thumbs := opcCollectThumbnailParts(p.srcPkg)
			if len(thumbs) > 0 {
				rep.ThumbnailsRemoved = len(thumbs)
				p.hasOrigMetaSnap = false
			}
		}
		p.stripThumbnails = true
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		if rmPersonal && len(sl.Comments) > 0 {
			if pptxStripCommentPersonalInfo(sl.Comments) {
				hadPersonal = true
			}
		}
		if rmComments && len(sl.Comments) > 0 {
			rep.CommentsRemoved += len(sl.Comments)
			sl.Comments = nil
		}
		if rmNotes && (strings.TrimSpace(sl.Notes) != "" || len(sl.NotesParagraphs) > 0 || len(sl.NotesElements) > 0 || len(sl.notesRawXML) > 0) {
			rep.NotesRemoved++
			sl.Notes = ""
			sl.NotesParagraphs = nil
			sl.NotesElements = nil
			sl.NotesBackground = nil
			sl.notesRawXML = nil
			sl.notesRawRels = nil
			sl.notesRawParts = nil
		}
		if (rmOffSlide || rmHiddenObjs) && len(sl.Elements) > 0 {
			kept := make([]*SlideElement, 0, len(sl.Elements))
			for _, el := range sl.Elements {
				if pptxPruneElementNode(el, rmOffSlide, rmHiddenObjs, slideW, slideH, gfxgo.Identity(), pptxGroupScaleMap{}, &rep) {
					kept = append(kept, el)
				}
			}
			if len(kept) != len(sl.Elements) {
				sl.Elements = kept
			}
		}
		if rmExtLinks {
			for _, el := range sl.Elements {
				rep.ExternalLinksRemoved += pptxStripElementExternalLinks(el)
			}
			notesStripped := pptxStripParagraphsExternalLinks(sl.NotesParagraphs)
			for _, nel := range sl.NotesElements {
				notesStripped += pptxStripElementExternalLinks(nel)
			}
			if notesStripped > 0 {
				rep.ExternalLinksRemoved += notesStripped
				sl.notesRawXML = nil
				sl.notesRawRels = nil
				sl.notesRawParts = nil
			}
		}
		if rmRev && (sl.creationID != "" || len(sl.extLstXML) > 0 || len(sl.cSldExtLstXML) > 0) {
			rep.RevisionTracesRemoved++
			sl.creationID = ""
			sl.extLstXML = nil
			sl.cSldExtLstXML = nil
			sl.extRels = nil
			sl.extParts = nil
		}
	}
	if rmExtLinks {
		for _, m := range p.Masters {
			if m == nil {
				continue
			}
			mStripped := 0
			for _, ph := range m.Placeholders {
				mStripped += pptxStripElementExternalLinks(ph)
			}
			for i := range m.Elements {
				mStripped += pptxStripElementExternalLinks(&m.Elements[i])
			}
			if mStripped > 0 {
				rep.ExternalLinksRemoved += mStripped
				m.rawXML = nil
			}
			for _, ly := range m.Layouts {
				if ly == nil {
					continue
				}
				lyStripped := 0
				for _, ph := range ly.Placeholders {
					lyStripped += pptxStripElementExternalLinks(ph)
				}
				for i := range ly.Elements {
					lyStripped += pptxStripElementExternalLinks(&ly.Elements[i])
				}
				if lyStripped > 0 {
					rep.ExternalLinksRemoved += lyStripped
					ly.rawXML = nil
				}
			}
		}
		if p.NotesMaster != nil {
			nmStripped := 0
			for _, ph := range p.NotesMaster.Placeholders {
				nmStripped += pptxStripElementExternalLinks(ph)
			}
			for i := range p.NotesMaster.Elements {
				nmStripped += pptxStripElementExternalLinks(&p.NotesMaster.Elements[i])
			}
			if nmStripped > 0 {
				rep.ExternalLinksRemoved += nmStripped
				p.NotesMaster.rawXML = nil
			}
		}
		if p.HandoutMaster != nil {
			hmStripped := 0
			for _, ph := range p.HandoutMaster.Placeholders {
				hmStripped += pptxStripElementExternalLinks(ph)
			}
			for i := range p.HandoutMaster.Elements {
				hmStripped += pptxStripElementExternalLinks(&p.HandoutMaster.Elements[i])
			}
			if hmStripped > 0 {
				rep.ExternalLinksRemoved += hmStripped
				p.HandoutMaster.rawXML = nil
			}
		}
	}
	if rmPersonal && hadPersonal {
		rep.PersonalInfoCleared = true
	}
	if rmRev && len(p.extLstXML) > 0 {
		rep.RevisionTracesRemoved++
		p.extLstXML = nil
		p.extRels = nil
		p.extParts = nil
	}
	if rmHidden {
		for i := len(p.Slides) - 1; i >= 0; i-- {
			if p.Slides[i] != nil && p.Slides[i].Hidden {
				rep.HiddenSlidesRemoved++
				_ = p.DeleteSlide(i)
			}
		}
	}
	return rep
}

// RenderAnimationFrames 串联时间轴编译、动画帧求值、切换插值与场景光栅化按指定FPS流式产出演示文稿逐帧RGBA图像
// 分辨率优先级为RenderOptions.DPI>opts.DPI>opts.Width/Height（同时指定时按min(widthDPI,heightDPI)等比适配）>默认96DPI
// 静态停留与停顿帧的img可能只读复用同一RGBA缓冲，调用方不得跨帧修改像素内容
// 入参: ctx 取消上下文，nil采用Background, opts 逐帧渲染与时间控制参数, onFrame 逐帧回调函数(frameIdx为0基帧序号，tsMs为毫秒时间戳，img为当前帧RGBA图像，返回非nil错误将立即中止)
// 返回: error 参数、取消、排版、光栅化或回调返回的错误
func (p *Presentation) RenderAnimationFrames(ctx context.Context, opts PresentationAnimationOptions, onFrame func(frameIdx int, tsMs float64, img *image.RGBA) error) error {
	if p == nil || onFrame == nil {
		return ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	fps := opts.FPS
	if !isFiniteFloat(fps) || fps <= 0 {
		fps = pptxDefaultAnimFPS
	}
	stepMs := 1000.0 / fps
	holdDefMs := opts.DefaultSlideHoldMs
	if !isFiniteFloat(holdDefMs) || holdDefMs <= 0 {
		holdDefMs = pptxDefaultAnimHoldMs
	}
	clickPauseMs := opts.DefaultClickPauseMs
	if !isFiniteFloat(clickPauseMs) || clickPauseMs < 0 {
		clickPauseMs = pptxDefaultAnimClickWaitMs
	}
	transDefMs := opts.DefaultTransitionMs
	if !isFiniteFloat(transDefMs) || transDefMs <= 0 {
		transDefMs = pptxDefaultAnimTransMs
	}
	rcfg := applyReaderOptions(opts.ReaderOptions)
	clear(rcfg.password)
	rcfg.password = nil
	indices := opts.SlideIndices
	if len(indices) == 0 {
		indices = make([]int, 0, len(p.Slides))
		for i, sl := range p.Slides {
			if sl == nil || (rcfg.skipHiddenSlides && sl.Hidden) {
				continue
			}
			indices = append(indices, i)
		}
	}
	if len(indices) == 0 {
		return nil
	}
	fonts, err := p.directFontCatalog(rcfg)
	if err != nil {
		return err
	}
	tblStyles := pptxBuildDirectTableStyleMap(p.TableStyles)
	slideW := p.Width
	if slideW <= 0 {
		slideW = pptxDefaultWidthPt
	}
	slideH := p.Height
	if slideH <= 0 {
		slideH = pptxDefaultHeightPt
	}
	renOpts := opts.RenderOptions
	if !isFiniteFloat(renOpts.DPI) || renOpts.DPI <= 0 {
		if isFiniteFloat(opts.DPI) && opts.DPI > 0 {
			renOpts.DPI = opts.DPI
		} else if opts.Width > 0 && opts.Height > 0 {
			widthDPI := float64(opts.Width) * 72.0 / slideW
			heightDPI := float64(opts.Height) * 72.0 / slideH
			renOpts.DPI = min(widthDPI, heightDPI)
		} else if opts.Width > 0 {
			renOpts.DPI = float64(opts.Width) * 72.0 / slideW
		} else if opts.Height > 0 {
			renOpts.DPI = float64(opts.Height) * 72.0 / slideH
		} else {
			renOpts.DPI = pptxDefaultAnimDPI
		}
	}
	imgCache := newRenderImageCacheWithBudget(renOpts.CacheMaxBytes)
	frameIdx := 0
	tsMs := 0.0
	stop := false
	emitScene := func(sc *PageScene) (*image.RGBA, error) {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		img, rerr := renderSceneToRGBACore(ctx, sc, renOpts, fonts, renOpts.Warning, imgCache)
		if rerr != nil {
			return nil, rerr
		}
		if cerr := onFrame(frameIdx, tsMs, img); cerr != nil {
			return nil, cerr
		}
		frameIdx++
		tsMs += stepMs
		if opts.MaxFrames > 0 && frameIdx >= opts.MaxFrames {
			stop = true
		}
		return img, nil
	}
	emitCached := func(img *image.RGBA) error {
		if err := ctx.Err(); err != nil {
			return err
		}
		if cerr := onFrame(frameIdx, tsMs, img); cerr != nil {
			return cerr
		}
		frameIdx++
		tsMs += stepMs
		if opts.MaxFrames > 0 && frameIdx >= opts.MaxFrames {
			stop = true
		}
		return nil
	}
	var prevEndScene *PageScene
	for _, sIdx := range indices {
		if stop {
			break
		}
		if sIdx < 0 || sIdx >= len(p.Slides) || p.Slides[sIdx] == nil {
			return fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, sIdx, len(p.Slides))
		}
		sl := p.Slides[sIdx]
		baseScene, serr := pptxRenderDirectSlide(ctx, p, sIdx, fonts, tblStyles, rcfg.showComments)
		if serr != nil {
			return serr
		}
		tl := CompileSlideTimeline(sl)
		startScene := baseScene
		if tl != nil && len(tl.ClickSteps) > 0 {
			startScene = EvaluateSlideAt(baseScene, tl, 0, 0)
		}
		if opts.IncludeTransitions && prevEndScene != nil && sl.Transition != nil && (sl.Transition.Type != "" || sl.Transition.DurationMs > 0) {
			trDur := float64(sl.Transition.DurationMs)
			if trDur <= 0 {
				trDur = transDefMs
			}
			nFrames := max(int(math.Ceil(trDur/stepMs)), 1)
			for fi := 0; fi < nFrames && !stop; fi++ {
				prog := float64(fi+1) / float64(nFrames)
				trScene := EvaluateSlideTransition(prevEndScene, startScene, sl.Transition, prog)
				if _, err := emitScene(trScene); err != nil {
					return err
				}
			}
		}
		if stop {
			break
		}
		slideHoldMs := holdDefMs
		if sl.Transition != nil && sl.Transition.HasAdvanceAfter && sl.Transition.AdvanceAfterMs >= 0 {
			slideHoldMs = float64(sl.Transition.AdvanceAfterMs)
		}
		if tl == nil || len(tl.ClickSteps) == 0 {
			nHold := max(int(math.Ceil(slideHoldMs/stepMs)), 1)
			cachedImg, err := emitScene(baseScene)
			if err != nil {
				return err
			}
			for hi := 1; hi < nHold && !stop; hi++ {
				if err := emitCached(cachedImg); err != nil {
					return err
				}
			}
			prevEndScene = baseScene
			continue
		}
		var lastScene *PageScene
		var lastFrameImg *image.RGBA
		for stepIdx, cs := range tl.ClickSteps {
			if stop {
				break
			}
			durMs := cs.DurationMs
			if !isFiniteFloat(durMs) || durMs < 0 {
				durMs = 0
			}
			nStep := max(int(math.Ceil(durMs/stepMs)), 1)
			var stepEndImg *image.RGBA
			for fi := 0; fi < nStep && !stop; fi++ {
				elMs := durMs
				if nStep > 1 {
					elMs = durMs * float64(fi) / float64(nStep-1)
				}
				sc := EvaluateSlideAt(baseScene, tl, cs.Step, elMs)
				lastScene = sc
				img, err := emitScene(sc)
				if err != nil {
					return err
				}
				stepEndImg = img
				lastFrameImg = img
			}
			if !stop && stepIdx < len(tl.ClickSteps)-1 && clickPauseMs > 0 && stepEndImg != nil {
				nPause := int(math.Round(clickPauseMs / stepMs))
				for pi := 0; pi < nPause && !stop; pi++ {
					if err := emitCached(stepEndImg); err != nil {
						return err
					}
				}
			}
		}
		if !stop && lastFrameImg != nil && sl.Transition != nil && sl.Transition.HasAdvanceAfter && sl.Transition.AdvanceAfterMs > 0 {
			nEndHold := max(int(math.Ceil(float64(sl.Transition.AdvanceAfterMs)/stepMs)), 1)
			for hi := 0; hi < nEndHold && !stop; hi++ {
				if err := emitCached(lastFrameImg); err != nil {
					return err
				}
			}
		}
		if lastScene == nil {
			lastScene = baseScene
		}
		prevEndScene = lastScene
	}
	return nil
}
