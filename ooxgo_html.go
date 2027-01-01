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
	"encoding/base64"
	"encoding/binary"
	"encoding/json"
	"errors"
	"fmt"
	"html"
	"io"
	"math"
	"os"
	"path"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// 原生HTML导出模式枚举常量
const (
	// HTMLModeAuto 根据源文档自动选择最佳HTML模式（多页PPTX或含动画/切换效果的PPTX选演示模式，单页静态文档选洁净固定版式）
	HTMLModeAuto HTMLMode = iota
	// HTMLModeFixed 表示固定版式自包含单文件HTML5导出（支持命名@page异形页精准打印、公共defs去重与按需大纲侧栏）
	HTMLModeFixed
	// HTMLModeFlow 表示响应式流式语义单文件HTML5导出（保留标题、嵌套列表、富表格、二维公式、超链接、脚注批注、矢量图形与媒体）
	HTMLModeFlow
	// HTMLModeSlides 表示PPTX动态交互演示幻灯片HTML5导出（含CSS关键帧动画、Morph过渡、键盘步进、自动换片与演讲者备注批注）
	HTMLModeSlides
)

// 默认HTML生成器标识、语言与内置矢量图标常量
const (
	htmlDefaultGenerator = "xiaoqidun/ooxgo"
	htmlDefaultLang      = "zh-CN"
	htmlIconSide         = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="2.5" width="12" height="11" rx="2"/><path d="M5.8 2.5v11"/></svg>`
	htmlIconPrev         = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M10 3.5L5.5 8 10 12.5"/></svg>`
	htmlIconNext         = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3.5L10.5 8 6 12.5"/></svg>`
	htmlIconNotes        = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round"><rect x="2.5" y="2.5" width="11" height="11" rx="2"/><path d="M5 6h6M5 9.2h4"/></svg>`
	htmlIconTheme        = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round"><circle cx="8" cy="8" r="2.8"/><path d="M8 1.8v1.4M8 12.8v1.4M1.8 8h1.4M12.8 8h1.4M3.6 3.6l1 1M11.4 11.4l1 1M12.4 3.6l-1 1M4.6 11.4l-1 1"/></svg>`
	htmlIconFS           = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round"><path d="M2.5 5.8V3.5a1 1 0 0 1 1-1h2.3M10.2 2.5h2.3a1 1 0 0 1 1 1v2.3M13.5 10.2v2.3a1 1 0 0 1-1 1h-2.3M5.8 13.5H3.5a1 1 0 0 1-1-1v-2.3"/></svg>`
	htmlIconClose        = `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><path d="M4 4l8 8M12 4l-8 8"/></svg>`
)

// htmlBufioWriterPool 复用流式HTML可重入局部渲染所需的bufio.Writer以避免重复4KB堆分配
var htmlBufioWriterPool = sync.Pool{
	New: func() any {
		return bufio.NewWriterSize(io.Discard, 512)
	},
}

// HTMLMode 表示OOXGo原生HTML导出模式枚举
type HTMLMode uint8

// HTMLOptions 配置OOXGo原生固定版式、PPTX动态交互幻灯片或响应式流式语义单文件HTML5导出参数
// Lang为空时默认采用"zh-CN"，IncludeOutline为nil时仅对含真实大纲的多页文档启用目录侧栏（传入指针可显式强制开关），InteractiveAnimations为nil时默认开启，Embed为true时启用无外框纯净嵌入模式
type HTMLOptions struct {
	Title                 string
	Lang                  string
	Mode                  HTMLMode
	Generator             string
	SVGOptions            SVGOptions
	IncludeOutline        *bool
	IncludeNotes          bool
	InteractiveAnimations *bool
	AutoPlayMs            int
	Pages                 []int
	Embed                 bool
}

// HTMLSlideMeta 描述单页附加的时间轴、切换效果、演讲者备注、批注与标题元数据
type HTMLSlideMeta struct {
	Timeline   *SlideTimeline
	Transition *SlideTransition
	Notes      string
	Comments   []string
	Title      string
}

// htmlL10n 保存单文件HTML导出按语言自适应的界面文案集合
type htmlL10n struct {
	docTitle         string
	presTitle        string
	outlineBtn       string
	notesBtn         string
	fsBtn            string
	prevBtn          string
	nextBtn          string
	themeBtn         string
	collapseBtn      string
	expandBtn        string
	notesHeading     string
	commentsHeading  string
	footnotesHeading string
	mediaHeading     string
	backToText       string
	pageFmt          string
	slideNotesFmt    string
	notesSuffix      string
	attachmentAction string
	sparklineLabel   string
}

// htmlNamedPageSize 保存按页面尺寸去重后的CSS命名@page规则参数
type htmlNamedPageSize struct {
	name   string
	width  float64
	height float64
}

// htmlRenderedPage 保存单页编译完成后的SVG缓冲区间、尺寸、命名页样式名、标题与备注批注元数据
type htmlRenderedPage struct {
	width         float64
	height        float64
	pageSizeClass string
	svgStart      int
	svgEnd        int
	title         string
	notes         string
	comments      []string
}

// htmlCompiledAnim 表示编译为前端CSS动画驱动的单个对象动画指令
type htmlCompiledAnim struct {
	ShapeID       string `json:"shapeId,omitempty"`
	BuildTarget   string `json:"buildTarget,omitempty"`
	ParaStart     int    `json:"paraStart,omitempty"`
	ParaEnd       int    `json:"paraEnd,omitempty"`
	HasParaRange  bool   `json:"hasParaRange,omitempty"`
	EffectClass   string `json:"effectClass"`
	KeyframeName  string `json:"kf"`
	DurationMs    int    `json:"dur"`
	DelayMs       int    `json:"delay"`
	Easing        string `json:"ease"`
	Direction     string `json:"dir,omitempty"`
	Iterations    string `json:"iter,omitempty"`
	AfterEffect   string `json:"after,omitempty"`
	DimColor      string `json:"dimColor,omitempty"`
	TriggerKind   string `json:"triggerKind,omitempty"`
	TriggerTarget string `json:"triggerTarget,omitempty"`
}

// htmlCompiledStep 表示单个点击步进触发的全部动画指令集合
type htmlCompiledStep struct {
	Step  int                `json:"step"`
	Anims []htmlCompiledAnim `json:"anims"`
}

// htmlMorphPair 表示相邻幻灯片间Morph平滑过渡匹配的单个同名元素几何与颜色差值参数
type htmlMorphPair struct {
	Key        string  `json:"key"`
	FromX      float64 `json:"fx"`
	FromY      float64 `json:"fy"`
	FromW      float64 `json:"fw"`
	FromH      float64 `json:"fh"`
	ToX        float64 `json:"tx"`
	ToY        float64 `json:"ty"`
	ToW        float64 `json:"tw"`
	ToH        float64 `json:"th"`
	FromColor  string  `json:"fc,omitempty"`
	ToColor    string  `json:"tc,omitempty"`
	DurationMs int     `json:"dur"`
}

// htmlSlideRuntime 表示单张幻灯片在HTMLModeSlides交互控制器中的完整运行态元数据
type htmlSlideRuntime struct {
	Index          int                `json:"index"`
	Title          string             `json:"title,omitempty"`
	Notes          string             `json:"notes,omitempty"`
	Comments       []string           `json:"comments,omitempty"`
	Width          float64            `json:"w"`
	Height         float64            `json:"h"`
	InitialHidden  []string           `json:"hidden,omitempty"`
	Steps          []htmlCompiledStep `json:"steps,omitempty"`
	Triggers       []htmlCompiledAnim `json:"triggers,omitempty"`
	TransType      string             `json:"transType,omitempty"`
	TransDir       string             `json:"transDir,omitempty"`
	TransDurMs     int                `json:"transDur,omitempty"`
	AdvanceAfterMs int                `json:"advanceAfterMs,omitempty"`
	MorphPairs     []htmlMorphPair    `json:"morph,omitempty"`
}

// htmlAnchorInfo 保存单个动画或Morph锚点对象在页面中的联合包围盒与主颜色
type htmlAnchorInfo struct {
	key        string
	shapeID    string
	objectName string
	bounds     gfxgo.Rect
	colorHex   string
}

// htmlFlowOutlineNode 保存流式语义HTML目录侧栏的单个锚点条目
type htmlFlowOutlineNode struct {
	title    string
	page     int
	anchorID string
}

// htmlFlowListFrame 保存流式HTML多级嵌套列表栈中的单层标签、缩进层级、编号样式、列表标识与项开闭状态
type htmlFlowListFrame struct {
	tag    string
	level  int
	style  string
	listID int
	inItem bool
}

// htmlFlowListWriter 管理流式HTML单级与多级嵌套有序/无序列表标签的开闭状态
type htmlFlowListWriter struct {
	bw     *bufio.Writer
	tag    string
	frames []htmlFlowListFrame
}

// htmlFlowFeatures 记录流式HTML正文实际使用的语义模块以实现按需最小化CSS与JS裁剪
type htmlFlowFeatures struct {
	hasOutline      bool
	hasTable        bool
	hasMath         bool
	hasNotes        bool
	hasSheetTabs    bool
	hasSheetLinks   bool
	hasMedia        bool
	hasHeaderFooter bool
	hasPageBreak    bool
	hasVector       bool
	hasFormControl  bool
	hasRevisions    bool
	hasSparkline    bool
	isPureSheet     bool
	embed           bool
	sheetCount      int
	bgColor         string
	extraPageCSS    string
	fontFaceCSS     string
	embeddedFonts   *fontCatalog
}

// htmlFlowNoteItem 描述文末集中呈现的脚注、尾注或批注及其富文本正文与正向回跳锚点
type htmlFlowNoteItem struct {
	id         string
	refID      string
	author     string
	bodyHTML   string
	plainText  string
	backToText string
}

// htmlFlowImage 保存单张提取图像的原始内容、引用来源与惰性编码后的浏览器兼容载荷
type htmlFlowImage struct {
	path        string
	format      string
	contentType string
	data        []byte
	hash        [32]byte
	width       int
	height      int
	usedBy      []string
	mu          sync.Mutex
	encoded     bool
	dispMIME    string
	dispData    []byte
	dispDPI     float64
	dispLimPx   int64
	dispLimMem  int64
}

// htmlPPTXFlowSlot 描述PPTX流式导出中单个逻辑视图页与真实OPC部件集合的映射关系
type htmlPPTXFlowSlot struct {
	slideIdx   int
	slideNum   int
	isNotes    bool
	hidden     bool
	bodyParts  map[string]bool
	notesParts map[string]bool
}

// htmlXLSXFlowSheet 描述XLSX流式导出中单个工作表的真实关联OPC部件集合
type htmlXLSXFlowSheet struct {
	relParts map[string]bool
}

// htmlDOCXPageMap 保存构建完成后只读不可变的DOCX分页文本与图像映射快照
type htmlDOCXPageMap struct {
	pageNorms     []string
	pageCompacts  []string
	pageFallback  []string
	pageImgHashes []map[[32]byte]bool
}

// htmlFlowSnapshot 缓存单文档在HTMLModeFlow多次导出间复用的结构化块、原生文档模型、图像与媒体资源快照
type htmlFlowSnapshot struct {
	format                string
	defaultTitle          string
	blocks                []StructuredBlock
	images                []*htmlFlowImage
	media                 []opcExtractedMedia
	docxDoc               *WordDocument
	docxOutlines          []OutlineItem
	xlsxWB                *Workbook
	pptxPres              *Presentation
	pptxSlots             []htmlPPTXFlowSlot
	pptxSkipHidden        bool
	pptxIncludeNotesPages bool
	pptxHasHiddenSlide    bool
	xlsxSheets            []htmlXLSXFlowSheet
	xlsxPageMu            sync.Mutex
	xlsxPageReady         bool
	xlsxPageSheetIdx      []int
	docxPageMu            sync.Mutex
	docxPageMap           *htmlDOCXPageMap
}

// htmlFlowSnapshotCache 按字体目录ID隔离并并发安全地维护同一Renderer及Fork共享的流式HTML导出文档快照
type htmlFlowSnapshotCache struct {
	mu     sync.Mutex
	byFont map[uint64]*htmlFlowSnapshot
}

// htmlSceneFlowItem 保存纯PageScene流式导出期间参与Y序混排的单个语义块
type htmlSceneFlowItem struct {
	y        float64
	x        float64
	order    int
	htmlBody string
	outline  *htmlFlowOutlineNode
}

// htmlDocxStyleResolved 保存沿DOCX样式继承链合并后的有效字符样式属性
type htmlDocxStyleResolved struct {
	fontSize     float64
	fontFamily   string
	fontASCII    string
	fontHighANSI string
	fontEastAsia string
	fontCS       string
	color        gfxgo.Color
	hasColor     bool
	colorAuto    bool
	bold         bool
	hasBold      bool
	italic       bool
	hasItalic    bool
	underline    bool
	hasUnderline bool
	strikeout    bool
	hasStrikeout bool
}

// htmlDocxFlowStyleRec 记录单个DOCX段落的样式引用文本与编号以供STYLEREF域求解
type htmlDocxFlowStyleRec struct {
	styleID   string
	styleName string
	secIdx    int
	text      string
	label     string
	fullLabel string
}

// htmlDocxFlowFieldCtx 保存DOCX流式导出期间动态域求解所需的只读汇总索引
type htmlDocxFlowFieldCtx struct {
	doc           *WordDocument
	totalPages    int
	numWords      int
	numChars      int
	secStartPage  []int
	secPageCounts []int
	styleRecs     []htmlDocxFlowStyleRec
	styleIDNames  map[string]string
	bookmarkText  map[string]string
	bookmarkPage  map[string]int
	noteSeq       map[string]int
}

// htmlDocxFlowListState 维护DOCX流式导出期间多级自动编号列表的实时层级计数状态
type htmlDocxFlowListState struct {
	listByID map[int]WordListDef
	counters map[int][9]int
	started  map[int][9]bool
}

// htmlXLSXSparklineEntry 记录挂载于单个工作表单元格的迷你图组配置与数据源项
type htmlXLSXSparklineEntry struct {
	grp SparklineGroup
	sp  Sparkline
}

// htmlLimitsCtxKey 作为上下文键在HTML导出链路中透传调用方配置的光栅与解码资源上限
type htmlLimitsCtxKey struct{}

// htmlWarnCtxKey 作为上下文键在HTML导出链路中透传调用方配置的诊断回调
type htmlWarnCtxKey struct{}

// acquireHTMLBufioWriter 从对象池借用并绑定目标写入器的bufio.Writer
// 入参: w 目标底层写入器
// 返回: *bufio.Writer 绑定目标写入器后的缓冲写入器
func acquireHTMLBufioWriter(w io.Writer) *bufio.Writer {
	bw := htmlBufioWriterPool.Get().(*bufio.Writer)
	bw.Reset(w)
	return bw
}

// releaseHTMLBufioWriter 解除外部引用并将bufio.Writer归还对象池
// 入参: bw 待归还的缓冲写入器
func releaseHTMLBufioWriter(bw *bufio.Writer) {
	if bw == nil {
		return
	}
	bw.Reset(io.Discard)
	htmlBufioWriterPool.Put(bw)
}

// htmlWithRenderLimits 将可选光栅与解码资源上限绑定至HTML导出上下文
// 入参: ctx 基础上下文, limits 可选资源上限指针
// 返回: context.Context 携带资源上限的上下文
func htmlWithRenderLimits(ctx context.Context, limits *gfxgo.Limits) context.Context {
	if ctx == nil {
		ctx = context.Background()
	}
	if limits == nil {
		return ctx
	}
	return context.WithValue(ctx, htmlLimitsCtxKey{}, limits)
}

// htmlRenderLimitsFromContext 从HTML导出上下文中读取可选光栅与解码资源上限
// 入参: ctx 导出上下文
// 返回: *gfxgo.Limits 资源上限指针（未配置返回nil）
func htmlRenderLimitsFromContext(ctx context.Context) *gfxgo.Limits {
	if ctx == nil {
		return nil
	}
	if lim, ok := ctx.Value(htmlLimitsCtxKey{}).(*gfxgo.Limits); ok {
		return lim
	}
	return nil
}

// htmlWithWarning 将可选非致命诊断回调绑定至HTML导出上下文
// 入参: ctx 基础上下文, warn 可选诊断回调函数
// 返回: context.Context 携带诊断回调的上下文
func htmlWithWarning(ctx context.Context, warn WarningFunc) context.Context {
	if ctx == nil {
		ctx = context.Background()
	}
	if warn == nil {
		return ctx
	}
	return context.WithValue(ctx, htmlWarnCtxKey{}, warn)
}

// htmlWarningFromContext 从HTML导出上下文或备用字体目录中读取有效诊断回调
// 入参: ctx 导出上下文, fonts 可选字体目录
// 返回: WarningFunc 生效诊断回调（未配置返回nil）
func htmlWarningFromContext(ctx context.Context, fonts *fontCatalog) WarningFunc {
	if ctx != nil {
		if fn, ok := ctx.Value(htmlWarnCtxKey{}).(WarningFunc); ok && fn != nil {
			return fn
		}
	}
	if fonts != nil && fonts.warning != nil {
		return fonts.warning
	}
	return nil
}

// ExportHTML 携带可选幻灯片时间轴/备注元数据与文档大纲树将PageScene切片导出为固定版式、动态交互或流式语义单文件HTML5
// 入参: ctx 取消上下文, scenes 页面场景切片, meta 可选逐页幻灯片元数据切片, outlines 可选文档大纲目录树, w 目标HTML输出流, opts HTML导出选项
// 返回: error 参数、取消或写入错误
func ExportHTML(ctx context.Context, scenes []*PageScene, meta []HTMLSlideMeta, outlines []OutlineItem, w io.Writer, opts HTMLOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil HTML writer", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, opts.SVGOptions.Warning)
	selected := htmlSelectIndices(len(scenes), opts.Pages)
	if len(selected) == 0 && len(scenes) > 0 && len(opts.Pages) > 0 {
		return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
	}
	fonts, warn, err := resolveStandaloneFontsWithCache(opts.SVGOptions.FontCache, opts.SVGOptions.Fonts, opts.SVGOptions.Warning)
	if err != nil {
		return err
	}
	imgCache := newRenderImageCache()
	pngEnc := gfxgo.NewPNGEncoder()
	filteredScenes := make([]*PageScene, 0, len(selected))
	filteredMeta := make([]HTMLSlideMeta, 0, len(selected))
	for _, idx := range selected {
		if idx < 0 || idx >= len(scenes) || scenes[idx] == nil {
			return fmt.Errorf("%w: invalid page scene at index %d", ErrInvalidArgument, idx)
		}
		filteredScenes = append(filteredScenes, scenes[idx])
		if idx < len(meta) {
			filteredMeta = append(filteredMeta, meta[idx])
		} else {
			filteredMeta = append(filteredMeta, HTMLSlideMeta{})
		}
	}
	effOpts := opts
	if effOpts.Mode == HTMLModeAuto {
		if htmlMetaHasSlidesEffects(filteredMeta) {
			effOpts.Mode = HTMLModeSlides
		} else {
			effOpts.Mode = HTMLModeFixed
		}
	}
	effOutlines := outlines
	var pageRemap map[int]int
	if len(opts.Pages) > 0 {
		pageRemap = htmlBuildPageRemap(selected)
		if len(effOutlines) > 0 {
			effOutlines = htmlRemapOutlinesForSelected(effOutlines, selected)
		}
	}
	if effOpts.Mode == HTMLModeFlow {
		return htmlWriteScenesFlowCore(ctx, filteredScenes, filteredMeta, effOutlines, pageRemap, w, effOpts, fonts, pngEnc, imgCache)
	}
	return htmlWriteDocumentCoreWithMedia(ctx, filteredScenes, filteredMeta, effOutlines, pageRemap, nil, w, effOpts, fonts, warn, pngEnc, imgCache)
}

// htmlIncludeOutline 返回是否允许输出大纲侧栏（显式false时关闭，nil由按需策略决定）
// 入参: opts HTML导出选项
// 返回: bool 是否未显式关闭大纲侧栏
func htmlIncludeOutline(opts HTMLOptions) bool {
	return opts.IncludeOutline == nil || *opts.IncludeOutline
}

// htmlShouldShowOutline 依据调用选项、页面数量与真实大纲存在性判定是否输出目录侧栏（默认单页或无真实大纲保持纯净无侧栏）
// 入参: opts HTML导出选项, pageCount 页面数量, hasRealOutline 是否存在真实文档大纲
// 返回: bool 是否展示目录侧栏
func htmlShouldShowOutline(opts HTMLOptions, pageCount int, hasRealOutline bool) bool {
	if opts.IncludeOutline != nil {
		return *opts.IncludeOutline && (hasRealOutline || pageCount > 0)
	}
	return pageCount > 1 && hasRealOutline
}

// htmlInteractiveAnimations 返回是否启用交互式幻灯片动画（InteractiveAnimations为nil时默认开启）
// 入参: opts HTML导出选项
// 返回: bool 是否编译并启用交互动画
func htmlInteractiveAnimations(opts HTMLOptions) bool {
	return opts.InteractiveAnimations == nil || *opts.InteractiveAnimations
}

// htmlEffectiveLang 返回生效的HTML根元素lang属性值（空值默认回退"zh-CN"）
// 入参: opts HTML导出选项
// 返回: string 生效语言标识
func htmlEffectiveLang(opts HTMLOptions) string {
	if lang := strings.TrimSpace(opts.Lang); lang != "" {
		return lang
	}
	return htmlDefaultLang
}

// htmlIsChineseLang 判断语言标识是否属于中文语境
// 入参: lang BCP-47语言标识字符串
// 返回: bool 是否为中文语言
func htmlIsChineseLang(lang string) bool {
	low := strings.ToLower(strings.TrimSpace(lang))
	return low == "" || strings.HasPrefix(low, "zh")
}

// htmlStringsForLang 按生效语言标识返回完全一致的本地化界面文案集合
// 入参: lang BCP-47语言标识字符串
// 返回: htmlL10n 本地化文案集合
func htmlStringsForLang(lang string) htmlL10n {
	if htmlIsChineseLang(lang) {
		return htmlL10n{
			docTitle:         "文档",
			presTitle:        "演示",
			outlineBtn:       "目录",
			notesBtn:         "备注",
			fsBtn:            "全屏",
			prevBtn:          "上页",
			nextBtn:          "下页",
			themeBtn:         "主题",
			collapseBtn:      "收起",
			expandBtn:        "目录",
			notesHeading:     "备注",
			commentsHeading:  "批注",
			footnotesHeading: "注释",
			mediaHeading:     "附件",
			backToText:       "返回",
			pageFmt:          "第%d页",
			slideNotesFmt:    "第%d页备注",
			notesSuffix:      "（备注）",
			attachmentAction: "下载",
			sparklineLabel:   "迷你图",
		}
	}
	return htmlL10n{
		docTitle:         "Document",
		presTitle:        "Presentation",
		outlineBtn:       "Outline",
		notesBtn:         "Notes",
		fsBtn:            "Fullscreen",
		prevBtn:          "Previous",
		nextBtn:          "Next",
		themeBtn:         "Theme",
		collapseBtn:      "Collapse",
		expandBtn:        "Outline",
		notesHeading:     "Notes",
		commentsHeading:  "Comments",
		footnotesHeading: "Notes",
		mediaHeading:     "Attachments",
		backToText:       "Back",
		pageFmt:          "Page %d",
		slideNotesFmt:    "Slide %d Notes",
		notesSuffix:      " (Notes)",
		attachmentAction: "Download",
		sparklineLabel:   "Sparkline",
	}
}

// htmlEscapeCSSString 对CSS双引号字符串字面量执行严格转义（含引号、反斜杠、控制字符与<、>、/、&）杜绝闭合style标签与CSS注入
// 入参: s 原始字符串
// 返回: string 安全转义后的CSS字符串内容
func htmlEscapeCSSString(s string) string {
	var sb strings.Builder
	sb.Grow(len(s) + 8)
	for _, r := range s {
		if r == 0 || r < 0x20 || r == 0x7f || r == '\u2028' || r == '\u2029' {
			continue
		}
		switch r {
		case '\\':
			sb.WriteString(`\\`)
		case '"':
			sb.WriteString(`\"`)
		case '\'':
			sb.WriteString(`\'`)
		case '<':
			sb.WriteString(`\3c `)
		case '>':
			sb.WriteString(`\3e `)
		case '/':
			sb.WriteString(`\2f `)
		case '&':
			sb.WriteString(`\26 `)
		default:
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// htmlSanitizeStyleBlock 对嵌入style标签内的动态CSS做纵深防御过滤以杜绝闭合标签序列
// 入参: css 待写入style标签的CSS文本
// 返回: string 绝不含闭合标签序列的安全CSS文本
func htmlSanitizeStyleBlock(css string) string {
	if css == "" || !strings.Contains(css, "</") {
		return css
	}
	return strings.ReplaceAll(css, "</", `\3c \2f `)
}

// htmlCSSFontFamilyValue 为HTML内联style属性构建严格清洗且全引号包裹的CSS字体回退栈
// 入参: family 原始字体族名, text 文本内容
// 返回: string 安全CSS font-family声明值
func htmlCSSFontFamilyValue(family, text string) string {
	return buildSafeFontFamilyStack(family, text, true)
}

// htmlAccumVisibleRowHeight 按O(|HiddenRows|+|RowHeights|)精确累加指定行区间内全部非隐藏行的总高度(pt)
// 入参: sh 目标工作表, lo 起始行号(含), hi 结束行号(含)
// 返回: float64 区间非隐藏行累加总高度(pt)
func htmlAccumVisibleRowHeight(sh *Sheet, lo, hi int) float64 {
	if sh == nil {
		return 0
	}
	if lo < 0 {
		lo = 0
	}
	if hi < lo {
		return 0
	}
	defH := sh.DefaultRowHeight
	if !isFiniteFloat(defH) || defH <= 0 {
		defH = xlsxDefaultRowHeightPt
	}
	total := (float64(hi-lo) + 1.0) * defH
	for r, hidden := range sh.HiddenRows {
		if hidden && r >= lo && r <= hi {
			total -= defH
		}
	}
	for r, rh := range sh.RowHeights {
		if r >= lo && r <= hi && !sh.HiddenRows[r] && rh > 0 && isFiniteFloat(rh) {
			total += rh - defH
		}
	}
	if total < 0 || !isFiniteFloat(total) {
		return 0
	}
	return total
}

// htmlAccumVisibleColWidth 通过分段断点扫线精确累加指定列区间内全部非隐藏列的总宽度(pt)
// 入参: sh 目标工作表, lo 起始列号(含), hi 结束列号(含)
// 返回: float64 区间非隐藏列累加总宽度(pt)
func htmlAccumVisibleColWidth(sh *Sheet, lo, hi int) float64 {
	if sh == nil {
		return 0
	}
	if lo < 0 {
		lo = 0
	}
	if hi < lo {
		return 0
	}
	defW := sh.DefaultColWidth
	if !isFiniteFloat(defW) || defW <= 0 {
		defW = xlsxDefaultColWidthPt
	}
	colEffW := func(c int) float64 {
		if sh.ColHidden(c) {
			return 0
		}
		if cw, _, _, ok := sh.colWidthAt(c); ok && cw > 0 && isFiniteFloat(cw) {
			return cw
		}
		return defW
	}
	if hi-lo < 2048 {
		total := 0.0
		for c := lo; c <= hi; c++ {
			total += colEffW(c)
		}
		return total
	}
	pts := make([]uint64, 0, 2+len(sh.colRangeMetas)*2+len(sh.ColWidths)*2+len(sh.HiddenCols)*2+len(sh.CollapsedCols)*2+len(sh.ColOutlineLevels)*2)
	pts = append(pts, uint64(lo), uint64(hi)+1)
	addRange := func(a, b int) {
		if b < lo || a > hi {
			return
		}
		if a < lo {
			a = lo
		}
		if b > hi {
			b = hi
		}
		pts = append(pts, uint64(a), uint64(b)+1)
	}
	for _, rm := range sh.colRangeMetas {
		addRange(rm.minCol, rm.maxCol)
	}
	for c := range sh.ColWidths {
		if c >= lo && c <= hi {
			pts = append(pts, uint64(c), uint64(c)+1)
		}
	}
	for c := range sh.HiddenCols {
		if c >= lo && c <= hi {
			pts = append(pts, uint64(c), uint64(c)+1)
		}
	}
	for c := range sh.CollapsedCols {
		if c >= lo && c <= hi {
			pts = append(pts, uint64(c), uint64(c)+1)
		}
	}
	for c := range sh.ColOutlineLevels {
		if c >= lo && c <= hi {
			pts = append(pts, uint64(c), uint64(c)+1)
		}
	}
	sort.Slice(pts, func(i, j int) bool { return pts[i] < pts[j] })
	total := 0.0
	for i := 0; i+1 < len(pts); i++ {
		segL, segR := pts[i], pts[i+1]
		if segR <= segL {
			continue
		}
		total += colEffW(int(segL)) * float64(segR-segL)
	}
	if total < 0 || !isFiniteFloat(total) {
		return 0
	}
	return total
}

// htmlWriteBase64Stream 通过流式Base64编码器将原始字节直接写入目标输出流避免分配整块Base64字符串
// 入参: w 目标输出流, data 原始字节切片
func htmlWriteBase64Stream(w io.Writer, data []byte) {
	if w == nil || len(data) == 0 {
		return
	}
	enc := base64.NewEncoder(base64.StdEncoding, w)
	_, _ = enc.Write(data)
	_ = enc.Close()
}

// htmlSafeCSSDataURI 按安全图像MIME白名单构造可供CSS background-image使用的纯净data URI
// 入参: mime 图像MIME类型, data 图像字节切片
// 返回: string 安全data URI，非法或空数据时返回空串
func htmlSafeCSSDataURI(mime string, data []byte) string {
	safeMIME := htmlFlowSanitizeImageMIME(mime)
	if safeMIME == "" || len(data) == 0 {
		return ""
	}
	var sb strings.Builder
	sb.Grow(len("data:") + len(safeMIME) + len(";base64,") + base64.StdEncoding.EncodedLen(len(data)))
	sb.WriteString("data:")
	sb.WriteString(safeMIME)
	sb.WriteString(";base64,")
	htmlWriteBase64Stream(&sb, data)
	return sb.String()
}

// htmlWriteEmbeddedFontFaceCSS 提取字体目录中全部文档内嵌去混淆SFNT字体并通过流式Base64编码直写@font-face CSS规则
// 入参: w 目标输出流, fonts 生效字体目录
func htmlWriteEmbeddedFontFaceCSS(w io.Writer, fonts *fontCatalog) {
	if w == nil || fonts == nil {
		return
	}
	var entries []embeddedFontEntry
	collect := func(c *fontCatalog) {
		if c == nil {
			return
		}
		c.mu.RLock()
		if len(c.embeddedList) > 0 {
			entries = append(entries, c.embeddedList...)
		}
		c.mu.RUnlock()
	}
	collect(fonts)
	if fonts.sharedBase != nil && fonts.sharedBase != fonts {
		collect(fonts.sharedBase)
	}
	if len(entries) == 0 {
		return
	}
	type faceKey struct {
		family string
		weight int
		italic bool
		sum    [32]byte
	}
	seen := make(map[faceKey]bool, len(entries))
	for _, e := range entries {
		if e.face == nil || strings.TrimSpace(e.family) == "" {
			continue
		}
		raw := e.face.RawData()
		if len(raw) < 12 {
			continue
		}
		mime := ""
		fmtStr := ""
		if string(raw[0:4]) == "OTTO" {
			mime = "font/otf"
			fmtStr = "opentype"
		} else if bytes.Equal(raw[0:4], []byte{0x00, 0x01, 0x00, 0x00}) || string(raw[0:4]) == "true" {
			mime = "font/ttf"
			fmtStr = "truetype"
		} else if string(raw[0:4]) == "wOFF" {
			mime = "font/woff"
			fmtStr = "woff"
		} else if string(raw[0:4]) == "wOF2" {
			mime = "font/woff2"
			fmtStr = "woff2"
		} else {
			continue
		}
		weight := e.weight
		if weight <= 0 {
			if e.bold {
				weight = 700
			} else {
				weight = 400
			}
		}
		k := faceKey{family: strings.ToLower(strings.TrimSpace(e.family)), weight: weight, italic: e.italic, sum: sha256.Sum256(raw)}
		if seen[k] {
			continue
		}
		seen[k] = true
		safeFam := htmlEscapeCSSString(strings.TrimSpace(e.family))
		if safeFam == "" {
			continue
		}
		styleStr := "normal"
		if e.italic {
			styleStr = "italic"
		}
		_, _ = io.WriteString(w, `@font-face{font-family:"`)
		_, _ = io.WriteString(w, safeFam)
		_, _ = io.WriteString(w, `";font-weight:`)
		_, _ = io.WriteString(w, strconv.Itoa(weight))
		_, _ = io.WriteString(w, `;font-style:`)
		_, _ = io.WriteString(w, styleStr)
		_, _ = io.WriteString(w, `;font-display:swap;src:url(data:`)
		_, _ = io.WriteString(w, mime)
		_, _ = io.WriteString(w, `;base64,`)
		htmlWriteBase64Stream(w, raw)
		_, _ = io.WriteString(w, `) format("`)
		_, _ = io.WriteString(w, fmtStr)
		_, _ = io.WriteString(w, `")}`)
	}
}

// htmlSanitizeMediaMIME 按安全音视频白名单校验并返回规范MIME类型
// 入参: mime 原始MIME字符串
// 返回: string 安全音视频MIME类型，不在白名单时返回空串
func htmlSanitizeMediaMIME(mime string) string {
	if semi := strings.IndexByte(mime, ';'); semi >= 0 {
		mime = mime[:semi]
	}
	norm := strings.ToLower(strings.TrimSpace(mime))
	switch norm {
	case "audio/mpeg", "audio/mp4", "audio/wav", "audio/ogg", "audio/webm", "audio/flac", "audio/aac",
		"video/mp4", "video/webm", "video/ogg", "video/quicktime":
		return norm
	default:
		return ""
	}
}

// htmlWriteMediaItem 将单条音视频或OLE附件按安全白名单输出为audio/video控件或安全下载链接
// 入参: bw 输出缓冲写入器, item 媒体或附件条目, posterMIME 可选封面MIME, posterData 可选封面字节, l10n 本地化文案
func htmlWriteMediaItem(bw *bufio.Writer, item opcExtractedMedia, posterMIME string, posterData []byte, l10n htmlL10n) {
	if len(item.data) == 0 {
		return
	}
	dispName := strings.TrimSpace(item.name)
	if dispName == "" {
		dispName = path.Base(item.path)
	}
	safeMIME := htmlSanitizeMediaMIME(item.contentType)
	if item.kind == "audio" && strings.HasPrefix(safeMIME, "audio/") {
		_, _ = bw.WriteString(`<figure class="oox-media"><audio controls preload="metadata" src="data:`)
		_, _ = bw.WriteString(safeMIME)
		_, _ = bw.WriteString(`;base64,`)
		htmlWriteBase64Stream(bw, item.data)
		_, _ = bw.WriteString(`"></audio>`)
		if dispName != "" {
			_, _ = bw.WriteString(`<figcaption>`)
			_, _ = bw.WriteString(html.EscapeString(dispName))
			_, _ = bw.WriteString(`</figcaption>`)
		}
		_, _ = bw.WriteString(`</figure>`)
		return
	}
	if item.kind == "video" && strings.HasPrefix(safeMIME, "video/") {
		_, _ = bw.WriteString(`<figure class="oox-media"><video controls preload="metadata"`)
		if pMIME := htmlFlowSanitizeImageMIME(posterMIME); pMIME != "" && len(posterData) > 0 {
			_, _ = bw.WriteString(` poster="data:`)
			_, _ = bw.WriteString(pMIME)
			_, _ = bw.WriteString(`;base64,`)
			htmlWriteBase64Stream(bw, posterData)
			_ = bw.WriteByte('"')
		}
		_, _ = bw.WriteString(` src="data:`)
		_, _ = bw.WriteString(safeMIME)
		_, _ = bw.WriteString(`;base64,`)
		htmlWriteBase64Stream(bw, item.data)
		_, _ = bw.WriteString(`"></video>`)
		if dispName != "" {
			_, _ = bw.WriteString(`<figcaption>`)
			_, _ = bw.WriteString(html.EscapeString(dispName))
			_, _ = bw.WriteString(`</figcaption>`)
		}
		_, _ = bw.WriteString(`</figure>`)
		return
	}
	safeDL := strings.NewReplacer(`/`, `_`, `\`, `_`, `"`, `_`, `'`, `_`, "\r", "", "\n", "").Replace(dispName)
	if safeDL == "" {
		safeDL = "attachment.bin"
	}
	_, _ = bw.WriteString(`<div class="oox-attachment-item"><a class="oox-attachment" download="`)
	_, _ = bw.WriteString(html.EscapeString(safeDL))
	_, _ = bw.WriteString(`" href="data:application/octet-stream;base64,`)
	htmlWriteBase64Stream(bw, item.data)
	_, _ = bw.WriteString(`">`)
	_, _ = bw.WriteString(html.EscapeString(l10n.attachmentAction))
	_, _ = bw.WriteString(`: `)
	_, _ = bw.WriteString(html.EscapeString(dispName))
	_, _ = bw.WriteString(`</a></div>`)
}

// htmlWriteMediaSection 统一输出文档附加音视频与OLE附件区块
// 入参: bw 输出缓冲写入器, items 媒体与附件切片, l10n 本地化文案
func htmlWriteMediaSection(bw *bufio.Writer, items []opcExtractedMedia, l10n htmlL10n) {
	if len(items) == 0 {
		return
	}
	_, _ = bw.WriteString(`<section class="oox-media-section"><h3>`)
	_, _ = bw.WriteString(html.EscapeString(l10n.mediaHeading))
	_, _ = bw.WriteString(`</h3>`)
	for _, it := range items {
		htmlWriteMediaItem(bw, it, "", nil, l10n)
	}
	_, _ = bw.WriteString(`</section>`)
}

// htmlIsThumbnailPath 检测OPC路径是否为文档缩略图部件以避免误作正文插图
// 入参: p OPC部件路径
// 返回: bool 是否为缩略图路径
func htmlIsThumbnailPath(p string) bool {
	norm := strings.ToLower(strings.TrimSpace(normalizeOPCPartName(p)))
	return strings.HasPrefix(norm, "docprops/thumbnail") || strings.Contains(norm, "/thumbnail.")
}

// htmlCleanAltText 清洗图像替代文本，过滤内部OPC部件路径且不生成默认占位文本
// 入参: alt 原始替代文本
// 返回: string 洁净替代文本或空串
func htmlCleanAltText(alt string) string {
	s := strings.TrimSpace(alt)
	if s == "" {
		return ""
	}
	low := strings.ToLower(strings.ReplaceAll(s, `\`, `/`))
	for _, prefix := range []string{"word/media/", "xl/media/", "ppt/media/", "media/", "/word/media/", "/xl/media/", "/ppt/media/", "docprops/"} {
		if strings.HasPrefix(low, prefix) {
			return ""
		}
	}
	return s
}

// htmlMetaHasSlidesEffects 判断幻灯片元数据切片是否包含动画轨道或页面切换效果
// 入参: meta 逐页幻灯片元数据切片
// 返回: bool 是否包含动画或切换效果
func htmlMetaHasSlidesEffects(meta []HTMLSlideMeta) bool {
	for _, m := range meta {
		if m.Transition != nil {
			return true
		}
		if m.Timeline != nil && (len(m.Timeline.Tracks) > 0 || m.Timeline.Transition != nil) {
			return true
		}
	}
	return false
}

// htmlSelectIndices 按可选Pages过滤列表返回去重保序的有效0基页索引切片
// 入参: total 总页数, pages 调用方指定页索引切片（为空返回0..total-1）
// 返回: []int 筛选后的有效0基页索引切片
func htmlSelectIndices(total int, pages []int) []int {
	if total <= 0 {
		return nil
	}
	if len(pages) == 0 {
		out := make([]int, total)
		for i := range out {
			out[i] = i
		}
		return out
	}
	seen := make(map[int]bool, len(pages))
	out := make([]int, 0, len(pages))
	for _, p := range pages {
		if p >= 0 && p < total && !seen[p] {
			seen[p] = true
			out = append(out, p)
		}
	}
	return out
}

// htmlBuildPageRemap 构建原始0基页索引到导出后连续0基页索引的重映射表
// 入参: selected 筛选后的原始0基页索引切片
// 返回: map[int]int 原始页索引到新页索引映射
func htmlBuildPageRemap(selected []int) map[int]int {
	remap := make(map[int]int, len(selected))
	for newIdx, origIdx := range selected {
		if _, exists := remap[origIdx]; !exists {
			remap[origIdx] = newIdx
		}
	}
	return remap
}

// htmlFormatPt 将pt数值紧凑格式化为CSS长度字符串
// 入参: v 磅值浮点
// 返回: string 紧凑浮点文本
func htmlFormatPt(v float64) string {
	if !isFiniteFloat(v) || v <= 0 {
		return "0"
	}
	var buf [32]byte
	b := strconv.AppendFloat(buf[:0], v, 'f', 2, 64)
	if dot := bytes.IndexByte(b, '.'); dot >= 0 {
		for len(b) > dot+1 && b[len(b)-1] == '0' {
			b = b[:len(b)-1]
		}
		if b[len(b)-1] == '.' {
			b = b[:len(b)-1]
		}
	}
	return string(b)
}

// htmlFormatPageTitle 生成单页默认本地化页标题避免热路径fmt.Sprintf反射开销
// 入参: l10n 本地化文案集合, pageNum 1基页码
// 返回: string 本地化页标题
func htmlFormatPageTitle(l10n htmlL10n, pageNum int) string {
	if l10n.pageFmt == "第%d页" {
		return "第" + strconv.Itoa(pageNum) + "页"
	}
	if l10n.pageFmt == "Page %d" {
		return "Page " + strconv.Itoa(pageNum)
	}
	return fmt.Sprintf(l10n.pageFmt, pageNum)
}

// htmlAllocNamedPageSize 按0.01pt精度去重分配命名CSS@page标识以保留A4等异形页精准打印尺寸
// 入参: wPt 页宽(pt), hPt 页高(pt), registry 尺寸键到规则名映射, list 规则列表指针
// 返回: string 命名@page规则名
func htmlAllocNamedPageSize(wPt, hPt float64, registry map[string]string, list *[]htmlNamedPageSize) string {
	rw := math.Round(wPt*100) / 100
	rh := math.Round(hPt*100) / 100
	key := htmlFormatPt(rw) + "x" + htmlFormatPt(rh)
	if name, ok := registry[key]; ok {
		return name
	}
	name := "ooxp" + strconv.Itoa(len(*list))
	registry[key] = name
	*list = append(*list, htmlNamedPageSize{name: name, width: rw, height: rh})
	return name
}

// htmlRectsOverlap 判断两个逻辑矩形是否存在交集（允许轻微排版容差）
// 入参: a 矩形A, b 矩形B
// 返回: bool 是否重叠
func htmlRectsOverlap(a, b gfxgo.Rect) bool {
	if a.Empty() || b.Empty() {
		return false
	}
	const eps = 2.0
	return a.Min.X <= b.Max.X+eps && a.Max.X+eps >= b.Min.X && a.Min.Y <= b.Max.Y+eps && a.Max.Y+eps >= b.Min.Y
}

// htmlSceneLinkIsInternalJump 判断SceneLink是否表示应优先生成页内锚点的内部跳页链接
// 入参: lk 场景超链接对象
// 返回: bool 是否优先按TargetPage输出页内锚点
func htmlSceneLinkIsInternalJump(lk SceneLink) bool {
	if lk.TargetPage < 0 {
		return false
	}
	u := strings.TrimSpace(lk.URI)
	if u == "" || strings.HasPrefix(u, "#") {
		return true
	}
	low := strings.ToLower(u)
	if strings.HasPrefix(low, "http://") || strings.HasPrefix(low, "https://") || strings.HasPrefix(low, "mailto:") || strings.HasPrefix(low, "tel:") || strings.HasPrefix(low, "ftp://") {
		return false
	}
	return true
}

// htmlNormalizeDOCXFlowHref 规范化DOCX流式HTML超链接并统一为页内书签引用补齐#bm-锚点前缀
// 入参: linkURI Run上的LinkURI字段, linkAnchor Run上的LinkAnchor字段
// 返回: string 安全可用的HTML href属性文本
func htmlNormalizeDOCXFlowHref(linkURI, linkAnchor string) string {
	raw := strings.TrimSpace(linkURI)
	if raw == "" {
		anc := strings.TrimSpace(linkAnchor)
		if anc != "" {
			if strings.HasPrefix(anc, "#") {
				raw = anc
			} else {
				raw = "#" + anc
			}
		}
	}
	if raw == "" {
		return ""
	}
	if strings.HasPrefix(raw, "#") {
		frag := strings.TrimSpace(strings.TrimPrefix(raw, "#"))
		if frag == "" {
			return ""
		}
		if strings.HasPrefix(frag, "bm-") || strings.HasPrefix(frag, "page-") || strings.HasPrefix(frag, "fn-") || strings.HasPrefix(frag, "en-") || strings.HasPrefix(frag, "cm-") || strings.HasPrefix(frag, "fnref-") || strings.HasPrefix(frag, "enref-") || strings.HasPrefix(frag, "cmref-") || strings.HasPrefix(frag, "h-") {
			return sanitizeSVGLinkURI("#" + frag)
		}
		return sanitizeSVGLinkURI("#bm-" + frag)
	}
	return sanitizeSVGLinkURI(raw)
}

// htmlRenderPageSVGFragmentInto 复用单个svgSceneWriter并将单页PageScene直接序列化到共享目标缓冲以消除多页重复分配与拷贝
// 入参: dst 共享SVG输出缓冲, sw 可跨页复用的SVG写入器, page 页面场景, pageSeq 页面顺序编号, pageRemap 可选原始页码重映射表, opts HTML导出选项
// 返回: error 渲染错误
func htmlRenderPageSVGFragmentInto(dst *bytes.Buffer, sw *svgSceneWriter, page *PageScene, pageSeq int, pageRemap map[int]int, opts HTMLOptions) error {
	if page == nil {
		return ErrNilArgument
	}
	if !isFiniteFloat(page.Width) || !isFiniteFloat(page.Height) || page.Width <= 0 || page.Height <= 0 {
		return fmt.Errorf("%w: invalid page dimensions", ErrInvalidArgument)
	}
	sw.resetForPage(sw.ctx, pageSeq)
	sw.ctm = gfxgo.Identity()
	sw.viewport = gfxgo.RectXYWH(0, 0, page.Width, page.Height)
	sw.hasViewport = true
	if sw.maxDepth == 0 && sw.maxEffectDepth == 0 {
		sw.maxDepth, sw.maxEffectDepth = resolveSceneRecursionLimits(sw.opts.Limits, 0)
	}
	if sw.gfr == nil {
		sw.gfr = &glyphFaceResolver{fonts: sw.fonts, imgCache: sw.imgCache}
	}
	var bg gfxgo.Color
	hasBG := false
	if opts.SVGOptions.Background != nil {
		bg = *opts.SVGOptions.Background
		hasBG = bg.A > 0
	} else if page.Background.A > 0 {
		bg = page.Background
		hasBG = true
	}
	if hasBG {
		sw.body.WriteString(`<rect width="`)
		sw.writeNum(&sw.body, page.Width)
		sw.body.WriteString(`" height="`)
		sw.writeNum(&sw.body, page.Height)
		sw.body.WriteString(`" fill="`)
		sw.writeHexColor(&sw.body, bg)
		sw.body.WriteByte('"')
		if bg.A < 1-1e-4 {
			sw.body.WriteString(` fill-opacity="`)
			sw.writeNum(&sw.body, float64(bg.A))
			sw.body.WriteByte('"')
		}
		sw.body.WriteString(`/>`)
	}
	if err := sw.writeElements(sw.ctx, page.Elements); err != nil {
		return err
	}
	if sw.ctxErr != nil {
		return sw.ctxErr
	}
	if opts.SVGOptions.TextAsPath {
		htmlAppendSelectableTextOverlay(&sw.body, page.Elements, sw)
	}
	for _, lk := range page.Links {
		if lk.Bounds.Empty() {
			continue
		}
		href := ""
		targetAttr := ""
		dataPageAttr := ""
		if htmlSceneLinkIsInternalJump(lk) {
			target := lk.TargetPage
			if pageRemap != nil {
				mapped, ok := pageRemap[target]
				if !ok {
					continue
				}
				target = mapped
			}
			href = "#page-" + strconv.Itoa(target+1)
			dataPageAttr = ` data-target-page="` + strconv.Itoa(target) + `"`
		} else if lk.URI != "" {
			href = sanitizeSVGLinkURI(lk.URI)
			if href != "" {
				dup := false
				for _, em := range sw.emittedLinks {
					if em.href == href && htmlRectsOverlap(lk.Bounds, em.bounds) {
						dup = true
						break
					}
				}
				if dup {
					continue
				}
				lowHref := strings.ToLower(href)
				if strings.HasPrefix(lowHref, "http://") || strings.HasPrefix(lowHref, "https://") {
					targetAttr = ` target="_blank" rel="noopener noreferrer"`
				}
			}
		}
		if href == "" {
			continue
		}
		sw.body.WriteString(`<a class="oox-link" href="`)
		sw.writeEscaped(&sw.body, href)
		sw.body.WriteByte('"')
		sw.body.WriteString(targetAttr)
		sw.body.WriteString(dataPageAttr)
		sw.body.WriteString(`><rect x="`)
		sw.writeNum(&sw.body, lk.Bounds.Min.X)
		sw.body.WriteString(`" y="`)
		sw.writeNum(&sw.body, lk.Bounds.Min.Y)
		sw.body.WriteString(`" width="`)
		sw.writeNum(&sw.body, lk.Bounds.Width())
		sw.body.WriteString(`" height="`)
		sw.writeNum(&sw.body, lk.Bounds.Height())
		sw.body.WriteString(`" fill="none" pointer-events="all"/></a>`)
	}
	dst.Grow(sw.defs.Len() + sw.body.Len() + 160)
	dst.WriteString(`<svg class="oox-svg" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 `)
	sw.writeNum(dst, page.Width)
	dst.WriteByte(' ')
	sw.writeNum(dst, page.Height)
	dst.WriteString(`" width="`)
	sw.writeNum(dst, page.Width)
	dst.WriteString(`pt" height="`)
	sw.writeNum(dst, page.Height)
	dst.WriteString(`pt">`)
	if sw.defs.Len() > 0 {
		dst.WriteString(`<defs>`)
		dst.Write(sw.defs.Bytes())
		dst.WriteString(`</defs>`)
	}
	dst.Write(sw.body.Bytes())
	dst.WriteString(`</svg>`)
	return nil
}

// htmlAppendSelectableTextOverlay 在TextAsPath启用时叠加透明可选SVG文本层，完整遵循组变换、裁剪栈、竖排、水平缩放与文本超链接
// 入参: dst SVG体缓冲, elems 场景元素列表, sw SVG写入辅助器
func htmlAppendSelectableTextOverlay(dst *bytes.Buffer, elems []SceneElement, sw *svgSceneWriter) {
	hasText := false
	for _, el := range elems {
		if el.Kind == SceneElementText && el.Text != nil && strings.TrimSpace(el.Text.Text) != "" {
			hasText = true
			break
		}
	}
	if !hasText {
		return
	}
	dst.WriteString(`<g class="oox-text-layer" fill="transparent" stroke="none">`)
	matStack := []gfxgo.Matrix{gfxgo.Identity()}
	clipStack := make([]bool, 0, 8)
	emitAnchors := sw != nil && sw.emitAnchors
	anchorOpen := false
	curAnchorKey := ""
	closeAnchor := func() {
		if anchorOpen {
			dst.WriteString(`</g>`)
			anchorOpen = false
			curAnchorKey = ""
		}
	}
	syncAnchor := func(el SceneElement) {
		if !emitAnchors {
			return
		}
		if el.ShapeID == "" && el.BuildTarget == "" && el.ObjectName == "" {
			closeAnchor()
			return
		}
		hasParaIdx := strings.HasPrefix(el.BuildTarget, "p:") && el.ParagraphIndex >= 0
		key := el.ShapeID + "\x00" + el.BuildTarget + "\x00" + el.ObjectName + "\x00" + strconv.Itoa(el.ParagraphIndex)
		if anchorOpen && curAnchorKey == key {
			return
		}
		closeAnchor()
		dst.WriteString(`<g class="oox-el oox-text-el"`)
		if el.ShapeID != "" {
			dst.WriteString(` data-shape-id="`)
			sw.writeEscaped(dst, el.ShapeID)
			dst.WriteByte('"')
		}
		if el.BuildTarget != "" {
			dst.WriteString(` data-build-target="`)
			sw.writeEscaped(dst, el.BuildTarget)
			dst.WriteByte('"')
		}
		if el.ObjectName != "" {
			dst.WriteString(` data-object-name="`)
			sw.writeEscaped(dst, el.ObjectName)
			dst.WriteByte('"')
		}
		if hasParaIdx {
			dst.WriteString(` data-para-idx="`)
			dst.WriteString(strconv.Itoa(el.ParagraphIndex))
			dst.WriteByte('"')
		}
		dst.WriteByte('>')
		anchorOpen = true
		curAnchorKey = key
	}
	for _, el := range elems {
		curMat := matStack[len(matStack)-1]
		switch el.Kind {
		case SceneElementGroupPush:
			closeAnchor()
			nextMat := curMat
			if el.Group != nil && !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
				nextMat = curMat.Mul(el.Group.Matrix)
			}
			matStack = append(matStack, nextMat)
			continue
		case SceneElementGroupPop:
			closeAnchor()
			if len(matStack) > 1 {
				matStack = matStack[:len(matStack)-1]
			}
			continue
		case SceneElementClipPush:
			closeAnchor()
			if sw != nil && el.Clip != nil && !el.Clip.Path.Empty() {
				cp := el.Clip.Path
				if !el.Clip.Matrix.IsZero() && !el.Clip.Matrix.IsIdentity() {
					cp = cp.Transform(el.Clip.Matrix)
				}
				if !curMat.IsZero() && !curMat.IsIdentity() {
					cp = cp.Transform(curMat)
				}
				cid := sw.addClipDef(cp, el.Clip.Rule)
				dst.WriteString(`<g clip-path="url(#`)
				dst.WriteString(cid)
				dst.WriteString(`)">`)
				clipStack = append(clipStack, true)
			} else {
				clipStack = append(clipStack, false)
			}
			continue
		case SceneElementClipPop:
			closeAnchor()
			if len(clipStack) > 0 {
				pushed := clipStack[len(clipStack)-1]
				clipStack = clipStack[:len(clipStack)-1]
				if pushed {
					dst.WriteString(`</g>`)
				}
			}
			continue
		}
		if el.Kind != SceneElementText || el.Text == nil || strings.TrimSpace(el.Text.Text) == "" {
			continue
		}
		syncAnchor(el)
		t := el.Text
		size := t.FontSize
		if !isFiniteFloat(size) || size <= 0 {
			size = 11
		}
		ascMetric := size * 0.85
		if sw != nil && sw.fonts != nil {
			if asc, _, _ := sw.fonts.lineMetricsWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size); asc > 0 {
				ascMetric = asc
			}
		}
		baseY := t.Baseline
		if !isFiniteFloat(baseY) || baseY == 0 {
			baseY = t.Y + ascMetric
		}
		isVertRot := t.Vertical && !t.Kumimoji && isVerticalRotateMode(t.VerticalMode)
		isStackVert := t.Vertical && !t.Kumimoji && !isVertRot
		var swFonts *fontCatalog
		if sw != nil {
			swFonts = sw.fonts
		}
		scaleX := resolveTextScaleX(t, size, 0, swFonts)
		textX := t.X
		textY := baseY
		if isStackVert {
			textX = t.X + size*scaleX*0.5
			textY = t.Y
			if textY == 0 && t.Baseline > 0 {
				textY = t.Baseline - ascMetric
			}
		}
		effMat := curMat
		if !t.Matrix.IsZero() && !t.Matrix.IsIdentity() {
			if effMat.IsZero() || effMat.IsIdentity() {
				effMat = t.Matrix
			} else {
				effMat = effMat.Mul(t.Matrix)
			}
		}
		if isVertRot {
			rm := verticalRotateMatrix(t)
			if effMat.IsZero() || effMat.IsIdentity() {
				effMat = rm
			} else {
				effMat = effMat.Mul(rm)
			}
		}
		if math.Abs(scaleX-1.0) > 1e-4 {
			sm := gfxgo.Translate(textX, 0).Mul(gfxgo.Scale(scaleX, 1)).Mul(gfxgo.Translate(-textX, 0))
			if effMat.IsZero() || effMat.IsIdentity() {
				effMat = sm
			} else {
				effMat = effMat.Mul(sm)
			}
		}
		href := sanitizeSVGLinkURI(t.LinkURI)
		if href != "" {
			dst.WriteString(`<a href="`)
			sw.writeEscaped(dst, href)
			dst.WriteByte('"')
			lowHref := strings.ToLower(href)
			if strings.HasPrefix(lowHref, "http://") || strings.HasPrefix(lowHref, "https://") {
				dst.WriteString(` target="_blank" rel="noopener noreferrer"`)
			}
			dst.WriteByte('>')
			if sw != nil {
				sw.emittedLinks = append(sw.emittedLinks, svgEmittedLink{
					href:   href,
					bounds: transformRectBounds(estimateTextBounds(t, sw.fonts), effMat),
				})
			}
		}
		dst.WriteString(`<text x="`)
		sw.writeNum(dst, textX)
		dst.WriteString(`" y="`)
		sw.writeNum(dst, textY)
		dst.WriteString(`" font-size="`)
		sw.writeNum(dst, math.Max(size, 1))
		dst.WriteByte('"')
		if isStackVert {
			switch t.VerticalMode {
			case "wordArtVert":
				dst.WriteString(` writing-mode="vertical-lr" text-orientation="upright" dominant-baseline="central"`)
			case "wordArtVertRtl":
				dst.WriteString(` writing-mode="vertical-rl" text-orientation="upright" dominant-baseline="central"`)
			case "mongolianVert":
				dst.WriteString(` writing-mode="vertical-lr" dominant-baseline="central"`)
			default:
				dst.WriteString(` writing-mode="vertical-rl" dominant-baseline="central"`)
			}
		} else if isFiniteFloat(t.Width) && t.Width > 0 && math.Abs(scaleX-1.0) <= 1e-4 {
			dst.WriteString(` textLength="`)
			sw.writeNum(dst, t.Width)
			dst.WriteString(`" lengthAdjust="spacingAndGlyphs"`)
		}
		sw.writeMatrixAttr(dst, effMat)
		dst.WriteByte('>')
		sw.writeEscaped(dst, t.Text)
		dst.WriteString(`</text>`)
		if href != "" {
			dst.WriteString(`</a>`)
		}
	}
	closeAnchor()
	for len(clipStack) > 0 {
		pushed := clipStack[len(clipStack)-1]
		clipStack = clipStack[:len(clipStack)-1]
		if pushed {
			dst.WriteString(`</g>`)
		}
	}
	dst.WriteString(`</g>`)
}

// htmlRenderElementsInlineSVG 将任意SceneElement切片按紧凑视口渲染为自包含内联SVG标记
// 入参: ctx 取消上下文, elems 场景元素列表, bounds 可选预设边界（为空则自动估算）, className CSS类名, ariaLabel 可选无障碍描述, idPrefix 局部ID前缀, fonts 字体目录, enc PNG编码器, imgCache 图像缓存, fallbackDPI 回退光栅DPI
// 返回: string 内联SVG HTML文本, error 取消或序列化错误
func htmlRenderElementsInlineSVG(ctx context.Context, elems []SceneElement, bounds gfxgo.Rect, className, ariaLabel, idPrefix string, fonts *fontCatalog, enc *gfxgo.PNGEncoder, imgCache *renderImageCache, fallbackDPI float64) (string, error) {
	if len(elems) == 0 {
		return "", nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return "", err
	}
	limits := htmlRenderLimitsFromContext(ctx)
	maxDepth, _ := resolveSceneRecursionLimits(limits, 0)
	b := bounds
	if b.Empty() {
		b = estimateElementsBoundsWithLimit(elems, fonts, maxDepth)
	}
	if b.Empty() || !isFiniteFloat(b.Min.X) || !isFiniteFloat(b.Min.Y) || !isFiniteFloat(b.Max.X) || !isFiniteFloat(b.Max.Y) || b.Width() <= 0 || b.Height() <= 0 {
		return "", nil
	}
	pad := 1.0
	vx := b.Min.X - pad
	vy := b.Min.Y - pad
	vw := b.Width() + pad*2
	vh := b.Height() + pad*2
	sw := &svgSceneWriter{
		ctx:             ctx,
		prec:            2,
		opts:            SVGOptions{FallbackDPI: fallbackDPI, Limits: limits},
		fonts:           fonts,
		imgCache:        imgCache,
		pngEnc:          enc,
		fallbackDPI:     fallbackDPI,
		idPrefix:        idPrefix,
		htmlTargetBlank: true,
	}
	if err := sw.writeElements(ctx, elems); err != nil {
		return "", err
	}
	if sw.ctxErr != nil {
		return "", sw.ctxErr
	}
	if sw.body.Len() == 0 {
		return "", nil
	}
	var out bytes.Buffer
	out.WriteString(`<svg class="`)
	out.WriteString(html.EscapeString(className))
	out.WriteString(`" xmlns="http://www.w3.org/2000/svg" viewBox="`)
	sw.writeNum(&out, vx)
	out.WriteByte(' ')
	sw.writeNum(&out, vy)
	out.WriteByte(' ')
	sw.writeNum(&out, vw)
	out.WriteByte(' ')
	sw.writeNum(&out, vh)
	out.WriteString(`" width="`)
	sw.writeNum(&out, vw)
	out.WriteString(`pt" height="`)
	sw.writeNum(&out, vh)
	out.WriteString(`pt" role="img"`)
	if ariaLabel != "" {
		out.WriteString(` aria-label="`)
		sw.writeEscaped(&out, ariaLabel)
		out.WriteByte('"')
	}
	out.WriteByte('>')
	if ariaLabel != "" {
		out.WriteString(`<title>`)
		sw.writeEscaped(&out, ariaLabel)
		out.WriteString(`</title>`)
	}
	if sw.defs.Len() > 0 {
		out.WriteString(`<defs>`)
		out.Write(sw.defs.Bytes())
		out.WriteString(`</defs>`)
	}
	out.Write(sw.body.Bytes())
	out.WriteString(`</svg>`)
	return out.String(), nil
}

// htmlRenderMathInlineSVG 使用OOXGo原生OMML排版引擎将数学公式渲染为内联SVG并附带无障碍可选中纯文本
// 入参: ctx 取消上下文, mf 数学公式模型, fontSize 基准字号(pt), color 字体颜色, inline 是否行内公式, props 可选文档数学属性, idPrefix 局部ID前缀, fonts 字体目录, enc PNG编码器, imgCache 图像缓存
// 返回: string 内联公式HTML片段, error 取消或渲染错误
func htmlRenderMathInlineSVG(ctx context.Context, mf *MathFormula, fontSize float64, color gfxgo.Color, inline bool, props *WordMathProperties, idPrefix string, fonts *fontCatalog, enc *gfxgo.PNGEncoder, imgCache *renderImageCache) (string, error) {
	if mf == nil {
		return "", nil
	}
	plain := strings.TrimSpace(mf.PlainText())
	if fontSize <= 0 || !isFiniteFloat(fontSize) {
		fontSize = 12
	}
	if color.A == 0 {
		color = gfxgo.Black
	}
	elems, w, asc, desc := renderMathFormulaToSceneWithProps(mf, fonts, 0, fontSize, fontSize, color, 0, props)
	if len(elems) == 0 {
		if plain == "" {
			return "", nil
		}
		if inline {
			return `<span class="oox-math-inline">` + html.EscapeString(plain) + `</span>`, nil
		}
		return `<div class="oox-math-block">` + html.EscapeString(plain) + `</div>`, nil
	}
	maxDepth, _ := resolveSceneRecursionLimits(htmlRenderLimitsFromContext(ctx), 0)
	estB := estimateElementsBoundsWithLimit(elems, fonts, maxDepth)
	if w > 0 && asc+desc > 0 {
		mb := gfxgo.Rect{Min: gfxgo.Pt(0, fontSize-asc), Max: gfxgo.Pt(w, fontSize+desc)}
		if estB.Empty() {
			estB = mb
		} else {
			estB = estB.Union(mb)
		}
	}
	cls := "oox-math-svg"
	svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, estB, cls, plain, idPrefix, fonts, enc, imgCache, 0)
	if err != nil {
		return "", err
	}
	if svgStr == "" {
		if plain == "" {
			return "", nil
		}
		if inline {
			return `<span class="oox-math-inline">` + html.EscapeString(plain) + `</span>`, nil
		}
		return `<div class="oox-math-block">` + html.EscapeString(plain) + `</div>`, nil
	}
	var sb strings.Builder
	if inline {
		sb.WriteString(`<span class="oox-math-inline">`)
		sb.WriteString(svgStr)
		if plain != "" {
			sb.WriteString(`<span class="oox-sr-only">`)
			sb.WriteString(html.EscapeString(plain))
			sb.WriteString(`</span>`)
		}
		sb.WriteString(`</span>`)
	} else {
		sb.WriteString(`<div class="oox-math-block">`)
		sb.WriteString(svgStr)
		if plain != "" {
			sb.WriteString(`<span class="oox-sr-only">`)
			sb.WriteString(html.EscapeString(plain))
			sb.WriteString(`</span>`)
		}
		sb.WriteString(`</div>`)
	}
	return sb.String(), nil
}

// htmlRenderChartInlineSVG 将公开Chart模型或OPC图表部件渲染为内联矢量SVG
// 入参: ctx 取消上下文, ch 公开Chart模型, pkg 可选源OPC包, partPath 可选图表部件路径, theme 主题数据, wPt 目标宽(pt), hPt 目标高(pt), alt 可选替代描述, idPrefix ID前缀, fonts 字体目录, enc PNG编码器, imgCache 图像缓存, fallbackDPI 回退光栅DPI
// 返回: string 内联SVG片段, error 取消或渲染错误
func htmlRenderChartInlineSVG(ctx context.Context, ch *Chart, pkg *opcPackage, partPath string, theme *themeData, wPt, hPt float64, alt, idPrefix string, fonts *fontCatalog, enc *gfxgo.PNGEncoder, imgCache *renderImageCache, fallbackDPI float64) (string, error) {
	return htmlRenderChartInlineSVGWithLookup(ctx, ch, pkg, partPath, theme, wPt, hPt, alt, idPrefix, fonts, enc, imgCache, fallbackDPI, nil, nil)
}

// htmlRenderChartInlineSVGWithLookup 携带工作表公式数据查找回调将公开Chart模型或OPC图表部件渲染为内联矢量SVG
// 入参: ctx 取消上下文, ch 公开Chart模型, pkg 可选源OPC包, partPath 可选图表部件路径, theme 主题数据, wPt 目标宽(pt), hPt 目标高(pt), alt 可选替代描述, idPrefix ID前缀, fonts 字体目录, enc PNG编码器, imgCache 图像缓存, fallbackDPI 回退光栅DPI, dataLookup 公式数据查找回调, dataLookupVis 可见性感知公式数据查找回调
// 返回: string 内联SVG片段, error 取消或渲染错误
func htmlRenderChartInlineSVGWithLookup(ctx context.Context, ch *Chart, pkg *opcPackage, partPath string, theme *themeData, wPt, hPt float64, alt, idPrefix string, fonts *fontCatalog, enc *gfxgo.PNGEncoder, imgCache *renderImageCache, fallbackDPI float64, dataLookup chartFormulaLookup, dataLookupVis chartFormulaLookupVis) (string, error) {
	if wPt <= 0 || !isFiniteFloat(wPt) {
		wPt = 420
	}
	if hPt <= 0 || !isFiniteFloat(hPt) {
		hPt = 260
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	bounds := gfxgo.RectXYWH(0, 0, wPt, hPt)
	var elems []SceneElement
	if ch != nil {
		xmlBytes := buildChartSpaceXML(ch)
		_, _, _, isEx := chartPartMeta(ch)
		stXML, csXML := chartResolveAuxStyleParts(ch, isEx)
		elems = renderChartXMLWithStylesToSceneElements(xmlBytes, stXML, csXML, th, nil, fonts, bounds, dataLookup, dataLookupVis)
	}
	if len(elems) == 0 && pkg != nil && partPath != "" {
		elems = renderChartPartToSceneElements(pkg, partPath, th, nil, fonts, bounds, dataLookup, dataLookupVis)
	}
	label := htmlCleanAltText(alt)
	if label == "" && ch != nil {
		label = summarizeChartForStructuredBlock(ch)
	}
	if len(elems) == 0 {
		if label != "" {
			return `<figure class="oox-fig oox-chart-fig"><figcaption>` + html.EscapeString(label) + `</figcaption></figure>`, nil
		}
		return "", nil
	}
	svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, bounds, "oox-chart-svg", label, idPrefix, fonts, enc, imgCache, fallbackDPI)
	if err != nil || svgStr == "" {
		return "", err
	}
	return `<figure class="oox-fig oox-chart-fig">` + svgStr + `</figure>`, nil
}

// htmlRenderSmartArtInlineSVG 将自包含SmartArtParts渲染为内联矢量SVG
// 入参: ctx 取消上下文, parts SmartArt资源包, theme 主题数据, wPt 目标宽(pt), hPt 目标高(pt), alt 可选替代描述, idPrefix ID前缀, fonts 字体目录, enc PNG编码器, imgCache 图像缓存, fallbackDPI 回退光栅DPI
// 返回: string 内联SVG片段, error 取消或渲染错误
func htmlRenderSmartArtInlineSVG(ctx context.Context, parts *SmartArtParts, theme *themeData, wPt, hPt float64, alt, idPrefix string, fonts *fontCatalog, enc *gfxgo.PNGEncoder, imgCache *renderImageCache, fallbackDPI float64) (string, error) {
	if parts == nil {
		return "", nil
	}
	if wPt <= 0 || !isFiniteFloat(wPt) {
		wPt = 420
	}
	if hPt <= 0 || !isFiniteFloat(hPt) {
		hPt = 240
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	bounds := gfxgo.RectXYWH(0, 0, wPt, hPt)
	elems := renderSmartArtPartsToSceneElements(parts, th, nil, fonts, bounds)
	label := htmlCleanAltText(alt)
	if label == "" {
		label = extractSmartArtPartsPlainText(parts)
	}
	if len(elems) == 0 {
		if label != "" {
			return `<figure class="oox-fig oox-smartart-fig"><figcaption>` + html.EscapeString(label) + `</figcaption></figure>`, nil
		}
		return "", nil
	}
	svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, bounds, "oox-smartart-svg", label, idPrefix, fonts, enc, imgCache, fallbackDPI)
	if err != nil || svgStr == "" {
		return "", err
	}
	return `<figure class="oox-fig oox-smartart-fig">` + svgStr + `</figure>`, nil
}

// htmlBuildWordShapeOwnSceneElements 仅将单个WordShape自身背景几何与图片填充转换为SceneElement（不递归子形状）
// 入参: sh Word形状模型, ox X偏移, oy Y偏移, out 输出场景元素切片指针
func htmlBuildWordShapeOwnSceneElements(sh *WordShape, ox, oy float64, out *[]SceneElement) {
	if sh == nil {
		return
	}
	w, h := sh.Width, sh.Height
	if w <= 0 {
		w = 120
	}
	if h <= 0 {
		h = 60
	}
	rect := gfxgo.RectXYWH(ox, oy, w, h)
	mat := gfxgo.Identity()
	if sh.Rotation != 0 || sh.FlipH || sh.FlipV {
		cx, cy := ox+w*0.5, oy+h*0.5
		m := gfxgo.Translate(cx, cy)
		if sh.Rotation != 0 {
			m = m.Mul(gfxgo.Rotate(sh.Rotation * math.Pi / 180.0))
		}
		sx, sy := 1.0, 1.0
		if sh.FlipH {
			sx = -1
		}
		if sh.FlipV {
			sy = -1
		}
		if sx != 1 || sy != 1 {
			m = m.Mul(gfxgo.Scale(sx, sy))
		}
		mat = m.Mul(gfxgo.Translate(-cx, -cy))
	}
	if len(sh.ImageData) > 0 {
		*out = append(*out, SceneElement{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Data:         sh.ImageData,
				Format:       sh.ImageFormat,
				Bounds:       rect,
				Crop:         sh.Crop,
				Matrix:       mat,
				Opacity:      1,
				ImageEffects: sh.ImageEffects,
				Effects:      sh.Effects,
			},
		})
	} else {
		var fill ScenePaint
		if sh.Fill != nil {
			fill = *sh.Fill
			if fill.Bounds.Empty() {
				fill.Bounds = rect
			}
		}
		if fill.Kind != ScenePaintNone || sh.Stroke != nil {
			if sh.CustomPath != nil && !sh.CustomPath.Empty() {
				p := sh.CustomPath.Transform(gfxgo.Translate(ox, oy))
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:    p,
						Fill:    fill,
						Stroke:  sh.Stroke,
						Effects: sh.Effects,
						Matrix:  mat,
						Opacity: 1,
					},
				})
			} else {
				preset := sh.PresetGeometry
				if preset == "" {
					if sh.IsConnector {
						preset = "line"
					} else {
						preset = "rect"
					}
				}
				parts := buildPresetGeometryParts(preset, w, h, sh.AdjustValues)
				for _, pt := range parts {
					if pt.Path.Empty() {
						continue
					}
					gp := pt.Path.Transform(gfxgo.Translate(ox, oy))
					spFill := fill
					if pt.FillMode == "none" {
						spFill = ScenePaint{Kind: ScenePaintNone}
					}
					var spStroke *SceneStroke
					if pt.Stroke {
						spStroke = sh.Stroke
					}
					if spFill.Kind == ScenePaintNone && spStroke == nil {
						continue
					}
					*out = append(*out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{
							Path:    gp,
							Fill:    spFill,
							Stroke:  spStroke,
							Effects: sh.Effects,
							Matrix:  mat,
							Opacity: 1,
						},
					})
				}
			}
		}
	}
}

// htmlCollectSceneAnchors 统计单页场景中全部带ObjectName或ShapeID图元的联合包围盒与主颜色供Morph过渡匹配
// 入参: scene 目标页面场景指针
// 返回: []htmlAnchorInfo 按出现顺序排列的锚点信息列表
func htmlCollectSceneAnchors(scene *PageScene) []htmlAnchorInfo {
	if scene == nil || len(scene.Elements) == 0 {
		return nil
	}
	byKey := make(map[string]*htmlAnchorInfo)
	order := make([]string, 0, 16)
	matStack := []gfxgo.Matrix{gfxgo.Identity()}
	for _, el := range scene.Elements {
		curMat := matStack[len(matStack)-1]
		switch el.Kind {
		case SceneElementGroupPush:
			nextMat := curMat
			if el.Group != nil && !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
				nextMat = curMat.Mul(el.Group.Matrix)
			}
			matStack = append(matStack, nextMat)
			continue
		case SceneElementGroupPop:
			if len(matStack) > 1 {
				matStack = matStack[:len(matStack)-1]
			}
			continue
		}
		key := strings.TrimSpace(el.ObjectName)
		if key == "" {
			key = strings.TrimSpace(el.ShapeID)
		}
		if key == "" {
			continue
		}
		b, ok := timelineElementBounds(el, curMat)
		if !ok || b.Empty() || !isFiniteFloat(b.Min.X) || !isFiniteFloat(b.Min.Y) || !isFiniteFloat(b.Max.X) || !isFiniteFloat(b.Max.Y) || !isFiniteFloat(b.Width()) || !isFiniteFloat(b.Height()) {
			continue
		}
		info, exists := byKey[key]
		if !exists {
			info = &htmlAnchorInfo{
				key:        key,
				shapeID:    el.ShapeID,
				objectName: el.ObjectName,
				bounds:     b,
			}
			byKey[key] = info
			order = append(order, key)
		} else {
			info.bounds = info.bounds.Union(b)
		}
		if info.colorHex == "" {
			if el.Kind == SceneElementPath && el.Path != nil && el.Path.Fill.Kind == ScenePaintSolid && el.Path.Fill.Color.A > 0 {
				info.colorHex = svgHexColor(el.Path.Fill.Color)
			} else if el.Kind == SceneElementText && el.Text != nil && el.Text.Color.A > 0 {
				info.colorHex = svgHexColor(el.Text.Color)
			}
		}
	}
	out := make([]htmlAnchorInfo, 0, len(order))
	for _, k := range order {
		out = append(out, *byKey[k])
	}
	return out
}

// htmlComputeMorphPairs 计算相邻两张幻灯片同名对象（含!!强制Morph名称与同ShapeID）的位置、尺寸与颜色平滑过渡表
// 入参: prevScene 上一张幻灯片场景, curScene 当前幻灯片场景, durMs 过渡时长(ms)
// 返回: []htmlMorphPair 匹配到的Morph元素过渡列表
func htmlComputeMorphPairs(prevScene, curScene *PageScene, durMs int) []htmlMorphPair {
	if prevScene == nil || curScene == nil {
		return nil
	}
	prevAnchors := htmlCollectSceneAnchors(prevScene)
	curAnchors := htmlCollectSceneAnchors(curScene)
	if len(prevAnchors) == 0 || len(curAnchors) == 0 {
		return nil
	}
	prevByName := make(map[string]htmlAnchorInfo, len(prevAnchors))
	prevByID := make(map[string]htmlAnchorInfo, len(prevAnchors))
	for _, a := range prevAnchors {
		if a.objectName != "" {
			prevByName[a.objectName] = a
		}
		if a.shapeID != "" {
			prevByID[a.shapeID] = a
		}
	}
	if durMs <= 0 {
		durMs = 700
	}
	var pairs []htmlMorphPair
	for _, cur := range curAnchors {
		var prev htmlAnchorInfo
		matched := false
		matchKey := ""
		if cur.objectName != "" {
			if p, ok := prevByName[cur.objectName]; ok {
				prev = p
				matched = true
				matchKey = cur.objectName
			}
		}
		if !matched && cur.shapeID != "" {
			if p, ok := prevByID[cur.shapeID]; ok {
				prev = p
				matched = true
				matchKey = cur.shapeID
			}
		}
		if !matched {
			continue
		}
		pw, ph := prev.bounds.Width(), prev.bounds.Height()
		cw, ch := cur.bounds.Width(), cur.bounds.Height()
		if !isFiniteFloat(prev.bounds.Min.X) || !isFiniteFloat(prev.bounds.Min.Y) || !isFiniteFloat(pw) || !isFiniteFloat(ph) || !isFiniteFloat(cur.bounds.Min.X) || !isFiniteFloat(cur.bounds.Min.Y) || !isFiniteFloat(cw) || !isFiniteFloat(ch) {
			continue
		}
		moved := math.Abs(prev.bounds.Min.X-cur.bounds.Min.X) > 0.5 ||
			math.Abs(prev.bounds.Min.Y-cur.bounds.Min.Y) > 0.5 ||
			math.Abs(pw-cw) > 0.5 ||
			math.Abs(ph-ch) > 0.5 ||
			(prev.colorHex != "" && cur.colorHex != "" && prev.colorHex != cur.colorHex)
		if !moved {
			continue
		}
		pairs = append(pairs, htmlMorphPair{
			Key:        matchKey,
			FromX:      prev.bounds.Min.X,
			FromY:      prev.bounds.Min.Y,
			FromW:      math.Max(pw, 1),
			FromH:      math.Max(ph, 1),
			ToX:        cur.bounds.Min.X,
			ToY:        cur.bounds.Min.Y,
			ToW:        math.Max(cw, 1),
			ToH:        math.Max(ch, 1),
			FromColor:  prev.colorHex,
			ToColor:    cur.colorHex,
			DurationMs: durMs,
		})
	}
	return pairs
}

// htmlAccelDecelToCSSBezier 将PowerPoint动画加速/减速参数映射为标准CSS cubic-bezier缓动函数
// 入参: accel 加速段比例[0,1], decel 减速段比例[0,1]
// 返回: string CSS timing-function表达式
func htmlAccelDecelToCSSBezier(accel, decel float64) string {
	if !isFiniteFloat(accel) {
		accel = 0
	}
	if !isFiniteFloat(decel) {
		decel = 0
	}
	a := clamp01(accel)
	d := clamp01(decel)
	if a <= 0.01 && d <= 0.01 {
		return "ease"
	}
	x1 := math.Min(0.85, 0.25+a*0.55)
	x2 := math.Max(0.15, 0.75-d*0.55)
	return fmt.Sprintf("cubic-bezier(%.2f,0,%.2f,1)", x1, x2)
}

// htmlCompileTrackKeyframe 将单条SlideTimelineTrack编译为标准CSS@keyframes名称与样式规则文本，取消时长/次数/缩放/旋转硬截断并补全全向画布飞入及多类独立滤镜动画
// 入参: slideIdx 幻灯片顺序索引, tr 编译后的时间轴轨道, pageW 页宽(pt), pageH 页高(pt), kfCSS CSS缓冲指针
// 返回: htmlCompiledAnim 前端控制器可直接执行的动画指令
func htmlCompileTrackKeyframe(slideIdx int, tr SlideTimelineTrack, pageW, pageH float64, kfCSS *strings.Builder) htmlCompiledAnim {
	kfName := fmt.Sprintf("oox_s%d_t%d", slideIdx, tr.Index)
	durMs := 500
	if isFiniteFloat(tr.DurationMs) && tr.DurationMs > 0 {
		if tr.DurationMs > float64(math.MaxInt32) {
			durMs = math.MaxInt32
		} else {
			durMs = int(math.Round(tr.DurationMs))
			if durMs <= 0 {
				durMs = 1
			}
		}
	}
	delayMs := 0
	if isFiniteFloat(tr.StartOffsetMs) && tr.StartOffsetMs > 0 {
		if tr.StartOffsetMs > float64(math.MaxInt32) {
			delayMs = math.MaxInt32
		} else {
			delayMs = int(math.Round(tr.StartOffsetMs))
		}
	}
	if !isFiniteFloat(pageW) || pageW < 0 {
		pageW = 0
	}
	if !isFiniteFloat(pageH) || pageH < 0 {
		pageH = 0
	}
	ease := htmlAccelDecelToCSSBezier(tr.Accel, tr.Decel)
	animDir := "normal"
	if tr.AutoReverse {
		animDir = "alternate"
	}
	iter := "1"
	if tr.RepeatIndefinite {
		iter = "infinite"
	} else if tr.AutoReverse {
		rep := 1.0
		if isFiniteFloat(tr.RepeatCount) && tr.RepeatCount > 0 {
			rep = tr.RepeatCount
		}
		iter = strconv.FormatFloat(rep*2.0, 'f', -1, 64)
	} else if isFiniteFloat(tr.RepeatCount) && tr.RepeatCount > 1.001 {
		iter = strconv.FormatFloat(tr.RepeatCount, 'f', -1, 64)
	}
	cls := tr.EffectClass
	isExit := cls == "exit"
	kind := tr.BehaviorKind
	if kind == "" {
		kind = "fade"
	}
	kfCSS.WriteString("@keyframes ")
	kfCSS.WriteString(kfName)
	kfCSS.WriteByte('{')
	switch kind {
	case "path":
		validSamples := make([]SlideTimelineMotionSample, 0, len(tr.MotionSamples))
		for _, smp := range tr.MotionSamples {
			if !isFiniteFloat(smp.T) || !isFiniteFloat(smp.X) || !isFiniteFloat(smp.Y) {
				continue
			}
			tx := smp.X * pageW
			ty := smp.Y * pageH
			if !isFiniteFloat(tx) || !isFiniteFloat(ty) {
				continue
			}
			validSamples = append(validSamples, smp)
		}
		if len(validSamples) >= 2 {
			for i, smp := range validSamples {
				pct := clamp01(smp.T) * 100.0
				if i == 0 {
					pct = 0
				} else if i == len(validSamples)-1 {
					pct = 100
				}
				tx := smp.X * pageW
				ty := smp.Y * pageH
				fmt.Fprintf(kfCSS, "%.1f%%{transform:translate(%.2fpx,%.2fpx)}", pct, tx, ty)
			}
		} else {
			kfCSS.WriteString("0%{transform:translate(0,0)}100%{transform:translate(120px,0)}")
		}
	case "fly":
		ox, oy := 0.0, pageH
		switch strings.ToLower(strings.TrimSpace(tr.Direction)) {
		case "fromleft", "left", "l":
			ox, oy = -pageW, 0
		case "fromright", "right", "r":
			ox, oy = pageW, 0
		case "fromtop", "top", "up", "u":
			ox, oy = 0, -pageH
		case "fromtopleft", "lu":
			ox, oy = -pageW, -pageH
		case "fromtopright", "ru":
			ox, oy = pageW, -pageH
		case "frombottomleft", "ld":
			ox, oy = -pageW, pageH
		case "frombottomright", "rd":
			ox, oy = pageW, pageH
		}
		if !isFiniteFloat(ox) {
			ox = 0
		}
		if !isFiniteFloat(oy) {
			oy = 0
		}
		if isExit {
			fmt.Fprintf(kfCSS, "0%%{opacity:1;transform:translate(0,0)}100%%{opacity:0;transform:translate(%.1fpx,%.1fpx)}", ox, oy)
		} else {
			fmt.Fprintf(kfCSS, "0%%{opacity:0;transform:translate(%.1fpx,%.1fpx)}100%%{opacity:1;transform:translate(0,0)}", ox, oy)
		}
	case "zoom", "scale":
		if cls == "emph" {
			sx, sy := tr.ByX, tr.ByY
			if !isFiniteFloat(sx) || sx <= 0 {
				sx = 1.25
			}
			if !isFiniteFloat(sy) || sy <= 0 {
				sy = sx
			}
			fmt.Fprintf(kfCSS, "0%%{transform:scale(1,1)}50%%{transform:scale(%.3f,%.3f)}100%%{transform:scale(1,1)}", sx, sy)
		} else if isExit {
			kfCSS.WriteString("0%{opacity:1;transform:scale(1)}100%{opacity:0;transform:scale(0.15)}")
		} else {
			kfCSS.WriteString("0%{opacity:0;transform:scale(0.15)}100%{opacity:1;transform:scale(1)}")
		}
	case "rot":
		ang := tr.Angle
		if !isFiniteFloat(ang) || math.Abs(ang) < 1e-3 {
			ang = 360
		}
		if cls == "emph" {
			fmt.Fprintf(kfCSS, "0%%{transform:rotate(0deg)}100%%{transform:rotate(%.1fdeg)}", ang)
		} else if isExit {
			fmt.Fprintf(kfCSS, "0%%{opacity:1;transform:rotate(0deg) scale(1)}100%%{opacity:0;transform:rotate(%.1fdeg) scale(0.3)}", ang)
		} else {
			fmt.Fprintf(kfCSS, "0%%{opacity:0;transform:rotate(%.1fdeg) scale(0.3)}100%%{opacity:1;transform:rotate(0deg) scale(1)}", -ang)
		}
	case "pulse":
		kfCSS.WriteString("0%{transform:scale(1);opacity:1}50%{transform:scale(1.12);opacity:.78}100%{transform:scale(1);opacity:1}")
	case "opacity":
		kfCSS.WriteString("0%{opacity:1}50%{opacity:.35}100%{opacity:1}")
	case "color":
		kfCSS.WriteString("0%{filter:none}50%{filter:saturate(1.6) brightness(1.12)}100%{filter:none}")
	case "filter":
		fl := strings.ToLower(strings.TrimSpace(tr.Filter))
		dir := strings.ToLower(strings.TrimSpace(tr.Direction))
		switch fl {
		case "wipe":
			hiddenInset := "inset(0 100% 0 0)"
			switch dir {
			case "fromright", "right", "r":
				hiddenInset = "inset(0 0 0 100%)"
			case "fromtop", "top", "up", "u":
				hiddenInset = "inset(0 0 100% 0)"
			case "frombottom", "bottom", "down", "d":
				hiddenInset = "inset(100% 0 0 0)"
			}
			if isExit {
				fmt.Fprintf(kfCSS, "0%%{clip-path:inset(0 0 0 0);opacity:1}100%%{clip-path:%s;opacity:0}", hiddenInset)
			} else {
				fmt.Fprintf(kfCSS, "0%%{clip-path:%s;opacity:.2}100%%{clip-path:inset(0 0 0 0);opacity:1}", hiddenInset)
			}
		case "barn", "split":
			hiddenInset := "inset(0 50% 0 50%)"
			if strings.Contains(dir, "horz") || strings.Contains(dir, "top") || strings.Contains(dir, "bottom") || dir == "v" {
				hiddenInset = "inset(50% 0 50% 0)"
			}
			if isExit {
				fmt.Fprintf(kfCSS, "0%%{clip-path:inset(0 0 0 0);opacity:1}100%%{clip-path:%s;opacity:0}", hiddenInset)
			} else {
				fmt.Fprintf(kfCSS, "0%%{clip-path:%s;opacity:.2}100%%{clip-path:inset(0 0 0 0);opacity:1}", hiddenInset)
			}
		case "blinds":
			if isExit {
				kfCSS.WriteString("0%{clip-path:inset(0 0 0 0);transform:scaleY(1);opacity:1}50%{clip-path:inset(20% 0 20% 0);transform:scaleY(.6);opacity:.55}100%{clip-path:inset(50% 0 50% 0);transform:scaleY(.05);opacity:0}")
			} else {
				kfCSS.WriteString("0%{clip-path:inset(50% 0 50% 0);transform:scaleY(.05);opacity:0}50%{clip-path:inset(20% 0 20% 0);transform:scaleY(.65);opacity:.6}100%{clip-path:inset(0 0 0 0);transform:scaleY(1);opacity:1}")
			}
		case "box":
			if isExit {
				kfCSS.WriteString("0%{clip-path:inset(0 0 0 0);opacity:1}100%{clip-path:inset(50% 50% 50% 50%);opacity:0}")
			} else {
				kfCSS.WriteString("0%{clip-path:inset(50% 50% 50% 50%);opacity:.15}100%{clip-path:inset(0 0 0 0);opacity:1}")
			}
		case "dissolve":
			if isExit {
				kfCSS.WriteString("0%{opacity:1;filter:none}60%{opacity:.45;filter:blur(1.5px)}100%{opacity:0;filter:blur(3px)}")
			} else {
				kfCSS.WriteString("0%{opacity:0;filter:blur(3px)}40%{opacity:.55;filter:blur(1.5px)}100%{opacity:1;filter:none}")
			}
		case "wheel", "wedge":
			if isExit {
				kfCSS.WriteString("0%{clip-path:circle(100% at 50% 50%);opacity:1}100%{clip-path:circle(0% at 50% 50%);opacity:0}")
			} else {
				kfCSS.WriteString("0%{clip-path:polygon(50% 50%,50% 0%,50% 0%);opacity:.2}50%{clip-path:polygon(50% 50%,50% 0%,100% 0%,100% 100%,50% 100%);opacity:.85}100%{clip-path:polygon(50% 50%,50% 0%,100% 0%,100% 100%,0% 100%,0% 0%,50% 0%);opacity:1}")
			}
		case "strips", "randombars":
			if isExit {
				kfCSS.WriteString("0%{clip-path:polygon(0 0,100% 0,100% 100%,0 100%);opacity:1}100%{clip-path:polygon(100% 0,100% 0,100% 100%,100% 100%);opacity:0}")
			} else {
				kfCSS.WriteString("0%{clip-path:polygon(0 0,0 0,0 100%,0 100%);opacity:.15}50%{clip-path:polygon(0 0,70% 0,30% 100%,0 100%);opacity:.7}100%{clip-path:polygon(0 0,100% 0,100% 100%,0 100%);opacity:1}")
			}
		case "circle", "diamond", "plus":
			if isExit {
				kfCSS.WriteString("0%{clip-path:circle(75% at 50% 50%);opacity:1}100%{clip-path:circle(0% at 50% 50%);opacity:0}")
			} else {
				kfCSS.WriteString("0%{clip-path:circle(0% at 50% 50%);opacity:.2}100%{clip-path:circle(75% at 50% 50%);opacity:1}")
			}
		default:
			if isExit {
				kfCSS.WriteString("0%{opacity:1}100%{opacity:0}")
			} else {
				kfCSS.WriteString("0%{opacity:0}100%{opacity:1}")
			}
		}
	case "appear":
		if isExit {
			kfCSS.WriteString("0%{opacity:1}99%{opacity:1}100%{opacity:0}")
		} else {
			kfCSS.WriteString("0%{opacity:0}1%{opacity:1}100%{opacity:1}")
		}
	default:
		if isExit {
			kfCSS.WriteString("0%{opacity:1}100%{opacity:0}")
		} else {
			kfCSS.WriteString("0%{opacity:0}100%{opacity:1}")
		}
	}
	kfCSS.WriteByte('}')
	dimHex := ""
	if tr.DimColor != nil {
		dimHex = svgHexColor(*tr.DimColor)
	}
	anim := htmlCompiledAnim{
		ShapeID:       tr.ShapeID,
		BuildTarget:   tr.BuildTarget,
		EffectClass:   cls,
		KeyframeName:  kfName,
		DurationMs:    durMs,
		DelayMs:       delayMs,
		Easing:        ease,
		Direction:     animDir,
		Iterations:    iter,
		AfterEffect:   tr.AfterEffect,
		DimColor:      dimHex,
		TriggerKind:   tr.Trigger,
		TriggerTarget: tr.TriggerShapeID,
	}
	if tr.HasParagraphRange {
		lo, hi := tr.ParagraphStart, tr.ParagraphEnd
		if lo > hi {
			lo, hi = hi, lo
		}
		if lo < 0 {
			lo = 0
		}
		if hi < lo {
			hi = lo
		}
		anim.HasParaRange = true
		anim.ParaStart = lo
		anim.ParaEnd = hi
	}
	return anim
}

// htmlCompileSlideRuntime 将单张幻灯片的SlideTimeline、SlideTransition、自动换片、批注与Morph信息编译为前端运行态对象与CSS关键帧
// 入参: slideIdx 幻灯片顺序索引, prevScene 上一张幻灯片场景, curScene 当前幻灯片场景, meta 幻灯片元数据, interactive 是否编译交互动画, kfCSS 关键帧CSS累积缓冲
// 返回: htmlSlideRuntime 幻灯片前端运行态配置
func htmlCompileSlideRuntime(slideIdx int, prevScene, curScene *PageScene, meta HTMLSlideMeta, interactive bool, kfCSS *strings.Builder) htmlSlideRuntime {
	rt := htmlSlideRuntime{
		Index:    slideIdx,
		Title:    meta.Title,
		Notes:    meta.Notes,
		Comments: append([]string(nil), meta.Comments...),
		Width:    curScene.Width,
		Height:   curScene.Height,
	}
	tr := meta.Transition
	if tr == nil && meta.Timeline != nil {
		tr = meta.Timeline.Transition
	}
	if tr != nil {
		rt.TransType = strings.ToLower(strings.TrimSpace(tr.Type))
		if rt.TransType == "" && tr.Preset != "" {
			rt.TransType = strings.ToLower(strings.TrimSpace(tr.Preset))
		}
		rt.TransDir = strings.ToLower(strings.TrimSpace(tr.Direction))
		if rt.TransDir == "" && tr.SplitDirection != "" {
			rt.TransDir = strings.ToLower(strings.TrimSpace(tr.SplitDirection))
		}
		dur := tr.DurationMs
		if dur <= 0 {
			switch strings.ToLower(strings.TrimSpace(tr.Speed)) {
			case "fast":
				dur = 350
			case "slow":
				dur = 1000
			default:
				dur = 650
			}
		}
		if rt.TransType == "cut" {
			dur = 1
		}
		rt.TransDurMs = dur
		if tr.HasAdvanceAfter && tr.AdvanceAfterMs > 0 {
			rt.AdvanceAfterMs = tr.AdvanceAfterMs
		}
		if rt.TransType == "morph" && prevScene != nil {
			rt.MorphPairs = htmlComputeMorphPairs(prevScene, curScene, dur)
		}
	}
	if !interactive || meta.Timeline == nil {
		return rt
	}
	tl := meta.Timeline
	if len(tl.InitialHiddenIDs) > 0 {
		rt.InitialHidden = append([]string(nil), tl.InitialHiddenIDs...)
	}
	compiledByTrack := make(map[int]htmlCompiledAnim, len(tl.Tracks))
	for _, track := range tl.Tracks {
		compiledByTrack[track.Index] = htmlCompileTrackKeyframe(slideIdx, track, curScene.Width, curScene.Height, kfCSS)
	}
	for _, cs := range tl.ClickSteps {
		step := htmlCompiledStep{
			Step: cs.Step,
		}
		for _, tIdx := range cs.TrackIndices {
			if anim, ok := compiledByTrack[tIdx]; ok {
				step.Anims = append(step.Anims, anim)
			}
		}
		if len(step.Anims) > 0 {
			rt.Steps = append(rt.Steps, step)
		}
	}
	for _, trig := range tl.Triggers {
		for _, tIdx := range trig.TrackIndices {
			if anim, ok := compiledByTrack[tIdx]; ok {
				anim.TriggerKind = trig.Kind
				anim.TriggerTarget = trig.TargetShapeID
				rt.Triggers = append(rt.Triggers, anim)
			}
		}
	}
	return rt
}

// htmlWriteOutlineList 递归输出可折叠大纲侧边栏导航列表HTML
// 入参: bw 输出缓冲写入器, items 大纲条目切片, isSlides 是否为幻灯片模式
func htmlWriteOutlineList(bw *bufio.Writer, items []OutlineItem, isSlides bool) {
	if len(items) == 0 {
		return
	}
	_, _ = bw.WriteString(`<ul class="oox-ol-list">`)
	for _, it := range items {
		pg := it.Page
		if pg < 0 {
			pg = 0
		}
		_, _ = bw.WriteString(`<li><a class="oox-ol-item" href="#page-`)
		_, _ = bw.WriteString(strconv.Itoa(pg + 1))
		_, _ = bw.WriteString(`" data-target-page="`)
		_, _ = bw.WriteString(strconv.Itoa(pg))
		_, _ = bw.WriteString(`"><span>`)
		_, _ = bw.WriteString(html.EscapeString(it.Title))
		_, _ = bw.WriteString(`</span>`)
		if !isSlides {
			_, _ = bw.WriteString(`<span class="oox-ol-pg">`)
			_, _ = bw.WriteString(strconv.Itoa(pg + 1))
			_, _ = bw.WriteString(`</span>`)
		}
		_, _ = bw.WriteString(`</a>`)
		if len(it.Children) > 0 {
			htmlWriteOutlineList(bw, it.Children, isSlides)
		}
		_, _ = bw.WriteString(`</li>`)
	}
	_, _ = bw.WriteString(`</ul>`)
}

// htmlWriteDocumentCoreWithMedia 携带可选选页链接重映射表与内嵌媒体附件将页面场景与元数据编码为完整自包含单文件HTML5
// 入参: ctx 取消上下文, scenes 页面场景切片, meta 逐页元数据切片, outlines 大纲树, pageRemap 可选原始页码到新页码重映射表, media 可选内嵌音视频与附件列表, w 目标输出流, opts HTML导出选项, fonts 字体目录, warn 诊断回调, enc PNG编码器, imgCache 图像缓存
// 返回: error 渲染或写入错误
func htmlWriteDocumentCoreWithMedia(ctx context.Context, scenes []*PageScene, meta []HTMLSlideMeta, outlines []OutlineItem, pageRemap map[int]int, media []opcExtractedMedia, w io.Writer, opts HTMLOptions, fonts *fontCatalog, warn WarningFunc, enc *gfxgo.PNGEncoder, imgCache *renderImageCache) error {
	return htmlWriteDocumentCoreStreamWithMedia(ctx, len(scenes), func(i int, fn func(*PageScene) error) error {
		return fn(scenes[i])
	}, meta, outlines, pageRemap, media, w, opts, fonts, warn, enc, imgCache)
}

// htmlWriteDocumentCoreStreamWithMedia 通过逐页零拷贝只读访问与复用的SVG写入器和共享输出缓冲将多页文档流式编码为单文件HTML5
// 入参: ctx 取消上下文, pageCount 总页数, visitPage 逐页只读访问回调, meta 逐页元数据切片, outlines 大纲树, pageRemap 可选页码重映射表, media 内嵌媒体附件列表, w 目标输出流, opts HTML导出选项, fonts 字体目录, warn 诊断回调, enc PNG编码器, imgCache 图像缓存
// 返回: error 渲染或写入错误
func htmlWriteDocumentCoreStreamWithMedia(ctx context.Context, pageCount int, visitPage func(i int, fn func(*PageScene) error) error, meta []HTMLSlideMeta, outlines []OutlineItem, pageRemap map[int]int, media []opcExtractedMedia, w io.Writer, opts HTMLOptions, fonts *fontCatalog, warn WarningFunc, enc *gfxgo.PNGEncoder, imgCache *renderImageCache) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, warn)
	if opts.Mode == HTMLModeAuto {
		if htmlMetaHasSlidesEffects(meta) {
			opts.Mode = HTMLModeSlides
		} else {
			opts.Mode = HTMLModeFixed
		}
	}
	prec := defaultSVGPrecision
	if opts.SVGOptions.Precision != nil {
		if *opts.SVGOptions.Precision < 0 || *opts.SVGOptions.Precision > 12 {
			return fmt.Errorf("%w: invalid SVG precision %d", ErrInvalidArgument, *opts.SVGOptions.Precision)
		}
		prec = *opts.SVGOptions.Precision
	}
	lang := htmlEffectiveLang(opts)
	l10n := htmlStringsForLang(lang)
	gen := strings.TrimSpace(opts.Generator)
	if gen == "" {
		gen = htmlDefaultGenerator
	}
	title := strings.TrimSpace(opts.Title)
	if title == "" {
		if opts.Mode == HTMLModeSlides {
			title = l10n.presTitle
		} else {
			title = l10n.docTitle
		}
	}
	interactiveAnims := htmlInteractiveAnimations(opts)
	sharedPool := &svgSharedResourcePool{}
	maxGroupD, maxEffD := resolveSceneRecursionLimits(opts.SVGOptions.Limits, 0)
	newPageSW := func(pageCtx context.Context, pageEnc *gfxgo.PNGEncoder) *svgSceneWriter {
		wInst := &svgSceneWriter{
			ctx:             pageCtx,
			prec:            prec,
			opts:            opts.SVGOptions,
			fonts:           fonts,
			imgCache:        imgCache,
			gfr:             &glyphFaceResolver{fonts: fonts, imgCache: imgCache},
			pngEnc:          pageEnc,
			fallbackDPI:     opts.SVGOptions.FallbackDPI,
			warning:         warn,
			maxDepth:        maxGroupD,
			maxEffectDepth:  maxEffD,
			ctm:             gfxgo.Identity(),
			sharedPool:      sharedPool,
			emitAnchors:     opts.Mode == HTMLModeSlides,
			skipTextLinks:   opts.SVGOptions.TextAsPath,
			htmlTargetBlank: true,
		}
		wInst.body.Grow(16 << 10)
		return wInst
	}
	var pagesBuf bytes.Buffer
	if pageCount > 0 {
		estCap := pageCount * 12288
		if estCap > 16<<20 {
			estCap = 16 << 20
		}
		pagesBuf.Grow(estCap)
	}
	sizeReg := make(map[string]string)
	var pageSizes []htmlNamedPageSize
	rendered := make([]htmlRenderedPage, 0, pageCount)
	var kfCSS strings.Builder
	var runtimes []htmlSlideRuntime
	hasAnyFixedNotes := false
	singlePageBG := "#ffffff"
	var prevSlideScene *PageScene
	commitPageResult := func(i int, svgBytes []byte, pageW, pageH float64, pageBG gfxgo.Color, slideScene *PageScene) {
		if pageCount == 1 && i == 0 && pageBG.A > 0 {
			singlePageBG = svgHexColor(pageBG)
		}
		svgStart := pagesBuf.Len()
		_, _ = pagesBuf.Write(svgBytes)
		svgEnd := pagesBuf.Len()
		sizeName := htmlAllocNamedPageSize(pageW, pageH, sizeReg, &pageSizes)
		var m HTMLSlideMeta
		if i < len(meta) {
			m = meta[i]
		}
		pTitle := strings.TrimSpace(m.Title)
		if pTitle == "" {
			pTitle = htmlFormatPageTitle(l10n, i+1)
		}
		if opts.IncludeNotes && (strings.TrimSpace(m.Notes) != "" || len(m.Comments) > 0) {
			hasAnyFixedNotes = true
		}
		rendered = append(rendered, htmlRenderedPage{
			width:         pageW,
			height:        pageH,
			pageSizeClass: sizeName,
			svgStart:      svgStart,
			svgEnd:        svgEnd,
			title:         pTitle,
			notes:         strings.TrimSpace(m.Notes),
			comments:      m.Comments,
		})
		if opts.Mode == HTMLModeSlides && slideScene != nil {
			rt := htmlCompileSlideRuntime(i, prevSlideScene, slideScene, m, interactiveAnims, &kfCSS)
			runtimes = append(runtimes, rt)
			prevSlideScene = slideScene
		}
	}
	winSize := runtime.GOMAXPROCS(0)
	if winSize > 8 {
		winSize = 8
	}
	if winSize < 4 && runtime.GOMAXPROCS(0) >= 2 {
		winSize = 4
	}
	if winSize > pageCount {
		winSize = pageCount
	}
	if pageCount < 2 || runtime.GOMAXPROCS(0) < 2 {
		sw := newPageSW(ctx, enc)
		for i := 0; i < pageCount; i++ {
			if err := ctx.Err(); err != nil {
				return err
			}
			err := visitPage(i, func(sc *PageScene) error {
				if sc == nil {
					return ErrNilArgument
				}
				if pageCount == 1 && i == 0 && sc.Background.A > 0 {
					singlePageBG = svgHexColor(sc.Background)
				}
				svgStart := pagesBuf.Len()
				if err := htmlRenderPageSVGFragmentInto(&pagesBuf, sw, sc, i, pageRemap, opts); err != nil {
					return err
				}
				svgEnd := pagesBuf.Len()
				sizeName := htmlAllocNamedPageSize(sc.Width, sc.Height, sizeReg, &pageSizes)
				var m HTMLSlideMeta
				if i < len(meta) {
					m = meta[i]
				}
				pTitle := strings.TrimSpace(m.Title)
				if pTitle == "" {
					pTitle = htmlFormatPageTitle(l10n, i+1)
				}
				if opts.IncludeNotes && (strings.TrimSpace(m.Notes) != "" || len(m.Comments) > 0) {
					hasAnyFixedNotes = true
				}
				rendered = append(rendered, htmlRenderedPage{
					width:         sc.Width,
					height:        sc.Height,
					pageSizeClass: sizeName,
					svgStart:      svgStart,
					svgEnd:        svgEnd,
					title:         pTitle,
					notes:         strings.TrimSpace(m.Notes),
					comments:      m.Comments,
				})
				if opts.Mode == HTMLModeSlides {
					rt := htmlCompileSlideRuntime(i, prevSlideScene, sc, m, interactiveAnims, &kfCSS)
					runtimes = append(runtimes, rt)
					prevSlideScene = sc
				}
				return nil
			})
			if err != nil {
				return err
			}
		}
	} else {
		type htmlFixedWindowSlot struct {
			sw         *svgSceneWriter
			svgBuf     bytes.Buffer
			width      float64
			height     float64
			background gfxgo.Color
			slideScene *PageScene
			err        error
		}
		slots := make([]htmlFixedWindowSlot, winSize)
		for k := 0; k < winSize; k++ {
			slotEnc := enc
			if k > 0 || slotEnc == nil {
				slotEnc = gfxgo.NewPNGEncoder()
			}
			slots[k].sw = newPageSW(ctx, slotEnc)
		}
		for base := 0; base < pageCount; base += winSize {
			if err := ctx.Err(); err != nil {
				return err
			}
			batchN := min(winSize, pageCount-base)
			batchCtx, cancel := context.WithCancel(ctx)
			var wg sync.WaitGroup
			wg.Add(batchN)
			for k := 0; k < batchN; k++ {
				k := k
				pageIdx := base + k
				go func() {
					defer wg.Done()
					slot := &slots[k]
					slot.svgBuf.Reset()
					slot.slideScene = nil
					slot.err = nil
					slot.sw.ctx = batchCtx
					if err := batchCtx.Err(); err != nil {
						slot.err = err
						return
					}
					err := visitPage(pageIdx, func(sc *PageScene) error {
						if sc == nil {
							return ErrNilArgument
						}
						slot.width = sc.Width
						slot.height = sc.Height
						slot.background = sc.Background
						if opts.Mode == HTMLModeSlides {
							slot.slideScene = sc
						}
						return htmlRenderPageSVGFragmentInto(&slot.svgBuf, slot.sw, sc, pageIdx, pageRemap, opts)
					})
					if err != nil {
						slot.err = err
						cancel()
					}
				}()
			}
			wg.Wait()
			cancel()
			for k := 0; k < batchN; k++ {
				if slots[k].err != nil {
					return slots[k].err
				}
			}
			for k := 0; k < batchN; k++ {
				commitPageResult(base+k, slots[k].svgBuf.Bytes(), slots[k].width, slots[k].height, slots[k].background, slots[k].slideScene)
				slots[k].slideScene = nil
			}
		}
	}
	pagesBytes := pagesBuf.Bytes()
	effOutlines := outlines
	hasRealOutline := len(effOutlines) > 0
	showOutline := htmlShouldShowOutline(opts, len(rendered), hasRealOutline)
	if showOutline && len(effOutlines) == 0 && len(rendered) > 0 {
		effOutlines = make([]OutlineItem, len(rendered))
		for i, rp := range rendered {
			effOutlines[i] = OutlineItem{Title: rp.title, Level: 0, Page: i}
		}
	}
	var safeJSON string
	if opts.Mode == HTMLModeSlides {
		metaJSON, err := json.Marshal(struct {
			AutoPlayMs      int                `json:"autoPlayMs"`
			Interactive     bool               `json:"interactive"`
			NotesHeading    string             `json:"notesHeading"`
			CommentsHeading string             `json:"commentsHeading"`
			Slides          []htmlSlideRuntime `json:"slides"`
		}{
			AutoPlayMs:      opts.AutoPlayMs,
			Interactive:     interactiveAnims,
			NotesHeading:    l10n.notesHeading,
			CommentsHeading: l10n.commentsHeading,
			Slides:          runtimes,
		})
		if err != nil {
			return err
		}
		safeJSON = strings.ReplaceAll(string(metaJSON), "</", `<\/`)
	}
	bw := bufio.NewWriterSize(w, 64<<10)
	_, _ = bw.WriteString(`<!DOCTYPE html><html lang="`)
	_, _ = bw.WriteString(html.EscapeString(lang))
	_ = bw.WriteByte('"')
	if opts.Embed {
		_, _ = bw.WriteString(` data-embed="1"`)
	}
	_, _ = bw.WriteString(`><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="generator" content="`)
	_, _ = bw.WriteString(html.EscapeString(gen))
	_, _ = bw.WriteString(`"><title>`)
	_, _ = bw.WriteString(html.EscapeString(title))
	_, _ = bw.WriteString(`</title><style>`)
	htmlWriteEmbeddedFontFaceCSS(bw, fonts)
	for _, ps := range pageSizes {
		_, _ = bw.WriteString(`@page `)
		_, _ = bw.WriteString(ps.name)
		_, _ = bw.WriteString(`{size:`)
		_, _ = bw.WriteString(htmlFormatPt(ps.width))
		_, _ = bw.WriteString(`pt `)
		_, _ = bw.WriteString(htmlFormatPt(ps.height))
		_, _ = bw.WriteString(`pt;margin:0}`)
		_, _ = bw.WriteString(`.oox-ps-`)
		_, _ = bw.WriteString(ps.name)
		_, _ = bw.WriteString(`{page:`)
		_, _ = bw.WriteString(ps.name)
		_ = bw.WriteByte('}')
	}
	if opts.Mode == HTMLModeSlides {
		_, _ = bw.WriteString(`:root{--stage:#ffffff;--pill:rgba(255,255,255,.88);--pill-bd:rgba(15,23,42,.1);--pill-ink:#18181b;--pill-muted:#6b7280;--prog:#18181b;--slide-bd:rgba(15,23,42,.06)}html[data-theme="dark"]{--stage:#0e1014;--pill:rgba(20,22,28,.76);--pill-bd:rgba(255,255,255,.12);--pill-ink:#f4f4f5;--pill-muted:#9ca3af;--prog:rgba(255,255,255,.82);--slide-bd:transparent}`)
		_, _ = bw.WriteString(`*{box-sizing:border-box}html,body{margin:0;padding:0;width:100%;height:100%;background:var(--stage);color:var(--pill-ink);font-family:system-ui,-apple-system,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;overflow:hidden;-webkit-font-smoothing:antialiased}`)
		_, _ = bw.WriteString(`.oox-app{position:relative;width:100%;height:100%;display:flex;flex-direction:column}`)
		_, _ = bw.WriteString(`.oox-stage{position:relative;flex:1;min-height:0;width:100%;container-type:size;display:flex;align-items:center;justify-content:center;padding:0;overflow:hidden;cursor:pointer}`)
		_, _ = bw.WriteString(`.oox-slide{display:none;position:relative;width:min(100cqw,calc(100cqh * var(--ar,16/9)));aspect-ratio:var(--ar,16/9);max-width:100%;max-height:100%;background:#fff;border:1px solid var(--slide-bd);overflow:hidden}.oox-slide.active{display:flex;align-items:center;justify-content:center}`)
		_, _ = bw.WriteString(`.oox-slide .oox-svg{width:100%;height:100%;display:block}.oox-el{transform-box:fill-box;transform-origin:center}.oox-hidden{opacity:0!important;visibility:hidden!important;pointer-events:none!important;user-select:none!important;-webkit-user-select:none!important}.oox-text-layer [data-oox-trigger]{pointer-events:none!important;user-select:none!important;-webkit-user-select:none!important}`)
		if showOutline {
			_, _ = bw.WriteString(`.oox-side{position:absolute;top:0;left:0;bottom:0;width:min(240px,78vw);background:var(--pill);backdrop-filter:blur(18px);border-right:1px solid var(--pill-bd);color:var(--pill-ink);padding:8px;overflow:auto;scrollbar-width:thin;z-index:30;visibility:hidden;transform:translateX(-100%);transition:transform .2s ease,visibility .2s ease;display:flex;flex-direction:column;gap:2px}.oox-side.open{transform:translateX(0);visibility:visible}`)
			_, _ = bw.WriteString(`.oox-side-hd{display:flex;align-items:center;justify-content:space-between;padding:0 0 6px 8px;font-size:12px;font-weight:600;color:var(--pill-muted)}.oox-side-close{width:26px;height:26px;border:none;border-radius:6px;background:transparent;color:var(--pill-muted);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}.oox-side-close:hover{background:rgba(128,128,128,.16);color:var(--pill-ink)}`)
			_, _ = bw.WriteString(`.oox-ol-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:1px}.oox-ol-list .oox-ol-list{padding-left:10px}.oox-ol-item{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:5px 8px;border-radius:6px;color:var(--pill-ink);text-decoration:none;font-size:13px;white-space:nowrap}.oox-ol-item span:first-child{overflow:hidden;text-overflow:ellipsis}.oox-ol-item:hover,.oox-ol-item.active{background:rgba(128,128,128,.16)}.oox-ol-pg{color:var(--pill-muted);font-size:11px;font-variant-numeric:tabular-nums}`)
		}
		if opts.IncludeNotes {
			_, _ = bw.WriteString(`.oox-notes{display:none;position:absolute;left:50%;bottom:54px;transform:translateX(-50%);width:min(640px,calc(100% - 24px));max-height:28%;overflow:auto;padding:10px 14px;border-radius:8px;background:var(--pill);backdrop-filter:blur(16px);border:1px solid var(--pill-bd);color:var(--pill-ink);font-size:13px;line-height:1.6;white-space:pre-wrap;z-index:22}.oox-notes.open{display:block}.oox-notes-blk{margin-bottom:8px}.oox-notes-blk:last-child{margin-bottom:0}.oox-notes-lbl{font-weight:600;color:var(--pill-muted);margin-bottom:3px;font-size:12px}`)
		}
		if len(media) > 0 {
			_, _ = bw.WriteString(`.oox-media-section{background:var(--pill);border-top:1px solid var(--pill-bd);padding:8px 14px;max-height:18%;overflow:auto;font-size:13px;flex-shrink:0}.oox-media-section h3{margin:0 0 6px;font-size:12.5px;color:var(--pill-muted)}.oox-media{margin:6px 0}.oox-media audio,.oox-media video{max-width:100%;max-height:120px}.oox-attachment{color:var(--pill-ink);text-decoration:none;border-bottom:1px solid var(--pill-bd)}`)
		}
		_, _ = bw.WriteString(`.oox-bar{position:absolute;left:50%;bottom:14px;transform:translateX(-50%);z-index:20;display:flex;align-items:center;gap:2px;padding:3px 7px;max-width:calc(100% - 16px);white-space:nowrap;border-radius:999px;background:var(--pill);backdrop-filter:blur(14px);border:1px solid var(--pill-bd);color:var(--pill-ink);box-shadow:0 4px 18px rgba(0,0,0,.12);transition:opacity .28s ease}.oox-bar.idle{opacity:0;pointer-events:none}.oox-bar:hover,.oox-bar:focus-within{opacity:1;pointer-events:auto}`)
		_, _ = bw.WriteString(`.oox-bar button{width:28px;height:28px;flex-shrink:0;border:none;border-radius:999px;background:transparent;color:var(--pill-ink);display:inline-flex;align-items:center;justify-content:center;cursor:pointer;padding:0;transition:background .15s}.oox-bar button:hover{background:rgba(128,128,128,.16)}`)
		_, _ = bw.WriteString(`.oox-cnt{font-size:11.5px;color:var(--pill-muted);padding:0 5px;font-variant-numeric:tabular-nums;min-width:40px;text-align:center;white-space:nowrap;flex-shrink:0}.oox-sep{width:1px;height:13px;flex-shrink:0;background:var(--pill-bd);margin:0 2px}`)
		_, _ = bw.WriteString(`.oox-prog{position:absolute;left:0;right:0;bottom:0;height:2px;background:rgba(128,128,128,.12);z-index:25}.oox-prog-fill{height:100%;background:var(--prog);width:0;transition:width .24s ease}`)
		_, _ = bw.WriteString(`html[data-embed="1"] .oox-slide{border:none}html[data-embed="1"] .oox-btn-fs{display:none}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_fade{0%{opacity:0}100%{opacity:1}}@keyframes oox_tr_cut{0%{opacity:1}100%{opacity:1}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_push_l{0%{transform:translateX(100%)}100%{transform:translateX(0)}}@keyframes oox_tr_push_r{0%{transform:translateX(-100%)}100%{transform:translateX(0)}}@keyframes oox_tr_push_u{0%{transform:translateY(100%)}100%{transform:translateY(0)}}@keyframes oox_tr_push_d{0%{transform:translateY(-100%)}100%{transform:translateY(0)}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_cover_l{0%{transform:translateX(100%);opacity:.95}100%{transform:translateX(0);opacity:1}}@keyframes oox_tr_cover_r{0%{transform:translateX(-100%);opacity:.95}100%{transform:translateX(0);opacity:1}}@keyframes oox_tr_cover_u{0%{transform:translateY(100%);opacity:.95}100%{transform:translateY(0);opacity:1}}@keyframes oox_tr_cover_d{0%{transform:translateY(-100%);opacity:.95}100%{transform:translateY(0);opacity:1}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_uncover_l{0%{opacity:.4;transform:scale(.96) translateX(6%)}100%{opacity:1;transform:scale(1) translateX(0)}}@keyframes oox_tr_uncover_r{0%{opacity:.4;transform:scale(.96) translateX(-6%)}100%{opacity:1;transform:scale(1) translateX(0)}}@keyframes oox_tr_uncover_u{0%{opacity:.4;transform:scale(.96) translateY(6%)}100%{opacity:1;transform:scale(1) translateY(0)}}@keyframes oox_tr_uncover_d{0%{opacity:.4;transform:scale(.96) translateY(-6%)}100%{opacity:1;transform:scale(1) translateY(0)}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_wipe_l{0%{clip-path:inset(0 100% 0 0)}100%{clip-path:inset(0 0 0 0)}}@keyframes oox_tr_wipe_r{0%{clip-path:inset(0 0 0 100%)}100%{clip-path:inset(0 0 0 0)}}@keyframes oox_tr_wipe_u{0%{clip-path:inset(100% 0 0 0)}100%{clip-path:inset(0 0 0 0)}}@keyframes oox_tr_wipe_d{0%{clip-path:inset(0 0 100% 0)}100%{clip-path:inset(0 0 0 0)}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_barn_h{0%{clip-path:inset(0 50% 0 50%)}100%{clip-path:inset(0 0 0 0)}}@keyframes oox_tr_barn_v{0%{clip-path:inset(50% 0 50% 0)}100%{clip-path:inset(0 0 0 0)}}@keyframes oox_tr_split_h{0%{clip-path:inset(0 50% 0 50%);opacity:.3}100%{clip-path:inset(0 0 0 0);opacity:1}}@keyframes oox_tr_split_v{0%{clip-path:inset(50% 0 50% 0);opacity:.3}100%{clip-path:inset(0 0 0 0);opacity:1}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_blinds_h{0%{clip-path:inset(50% 0 50% 0);transform:scaleY(.2);opacity:.2}100%{clip-path:inset(0 0 0 0);transform:scaleY(1);opacity:1}}@keyframes oox_tr_blinds_v{0%{clip-path:inset(0 50% 0 50%);transform:scaleX(.2);opacity:.2}100%{clip-path:inset(0 0 0 0);transform:scaleX(1);opacity:1}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_box{0%{clip-path:inset(50% 50% 50% 50%);opacity:.25}100%{clip-path:inset(0 0 0 0);opacity:1}}@keyframes oox_tr_dissolve{0%{opacity:0;filter:blur(3px)}50%{opacity:.6;filter:blur(1px)}100%{opacity:1;filter:none}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_wheel{0%{clip-path:polygon(50% 50%,50% 0%,50% 0%)}50%{clip-path:polygon(50% 50%,50% 0%,100% 0%,100% 100%,50% 100%)}100%{clip-path:polygon(50% 50%,50% 0%,100% 0%,100% 100%,0% 100%,0% 0%,50% 0%)}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_wedge{0%{clip-path:polygon(50% 50%,50% 0%,50% 0%)}50%{clip-path:polygon(50% 50%,100% 0%,100% 100%,0% 100%,0% 0%)}100%{clip-path:inset(0 0 0 0)}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_randombars{0%{clip-path:inset(0 100% 0 0);opacity:.3}50%{clip-path:inset(0 30% 0 10%);opacity:.75}100%{clip-path:inset(0 0 0 0);opacity:1}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_strips{0%{clip-path:polygon(0 0,0 0,0 100%,0 100%)}50%{clip-path:polygon(0 0,75% 0,25% 100%,0 100%)}100%{clip-path:polygon(0 0,100% 0,100% 100%,0 100%)}}`)
		_, _ = bw.WriteString(`@keyframes oox_tr_zoom{0%{opacity:0;transform:scale(.82)}100%{opacity:1;transform:scale(1)}}`)
		_, _ = bw.WriteString(kfCSS.String())
		_, _ = bw.WriteString(`@media print{html,body{height:auto;background:#fff;overflow:visible}.oox-side,.oox-bar,.oox-prog,.oox-notes,.oox-media-section{display:none!important}.oox-app,.oox-stage{display:block;height:auto;width:auto;padding:0;overflow:visible}.oox-slide{display:block!important;width:100%;max-width:none;max-height:none;border:none;margin:0;break-after:page;page-break-after:always}.oox-slide:last-child{break-after:auto;page-break-after:auto}.oox-slide .oox-svg{width:100%;height:auto}.oox-hidden{opacity:1!important;visibility:visible!important}.oox-el{animation:none!important;transform:none!important;opacity:1!important}}`)
	} else {
		bodyBG := singlePageBG
		_, _ = bw.WriteString(`:root{--bg:`)
		_, _ = bw.WriteString(bodyBG)
		_, _ = bw.WriteString(`;--surface:#ffffff;--ink:#18181b;--muted:#6b7280;--border:#eceef2;--glass:rgba(255,255,255,.88);--hover:rgba(15,23,42,.045);--note-bg:#faf9f6;--note-bd:#d6ccb8}html[data-theme="dark"]{--bg:#111215;--surface:#181a1f;--ink:#f4f4f5;--muted:#9ca3af;--border:#252832;--glass:rgba(24,26,31,.88);--hover:rgba(255,255,255,.08);--note-bg:#1b1a17;--note-bd:#5c5340}`)
		_, _ = bw.WriteString(`*{box-sizing:border-box}html,body{margin:0;padding:0;min-height:100%;background:var(--bg);color:var(--ink);font-family:system-ui,-apple-system,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;-webkit-font-smoothing:antialiased}`)
		if showOutline {
			_, _ = bw.WriteString(`.oox-shell{display:flex;min-height:100%;width:100%}`)
			_, _ = bw.WriteString(`.oox-side{width:240px;min-width:240px;flex-shrink:0;background:var(--surface);border-right:1px solid var(--border);position:sticky;top:0;height:100dvh;padding:8px;overflow:auto;scrollbar-width:thin;display:flex;flex-direction:column;gap:2px;transition:width .18s ease,min-width .18s ease,padding .18s ease,border-width .18s ease,opacity .18s ease}`)
			_, _ = bw.WriteString(`.oox-side.collapsed{width:0;min-width:0;padding:0;border-right-width:0;opacity:0;visibility:hidden;overflow:hidden;pointer-events:none}`)
			_, _ = bw.WriteString(`.oox-side-hd{display:flex;align-items:center;justify-content:space-between;padding:0 0 6px 8px;font-size:12px;font-weight:600;color:var(--muted);letter-spacing:.04em}`)
			_, _ = bw.WriteString(`.oox-icon-btn{width:26px;height:26px;border:none;border-radius:6px;background:transparent;color:var(--muted);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}.oox-icon-btn:hover{background:var(--hover);color:var(--ink)}`)
			_, _ = bw.WriteString(`.oox-ol-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:1px}.oox-ol-list .oox-ol-list{padding-left:10px}.oox-ol-item{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:5px 8px;border-radius:6px;color:var(--muted);text-decoration:none;font-size:13px;white-space:nowrap;transition:background .15s,color .15s}.oox-ol-item span:first-child{overflow:hidden;text-overflow:ellipsis}.oox-ol-item:hover,.oox-ol-item.active{background:var(--hover);color:var(--ink)}.oox-ol-pg{font-size:11px;opacity:.6;font-variant-numeric:tabular-nums}`)
			_, _ = bw.WriteString(`.oox-toggle{position:fixed;bottom:10px;left:10px;z-index:30;width:32px;height:32px;border-radius:8px;border:1px solid var(--border);background:var(--glass);backdrop-filter:blur(10px);color:var(--ink);display:none;align-items:center;justify-content:center;cursor:pointer;opacity:.85;transition:opacity .22s,box-shadow .15s}.oox-toggle.show{display:inline-flex}.oox-toggle.idle{opacity:0;pointer-events:none}.oox-toggle:hover,.oox-toggle:focus-visible{opacity:1;pointer-events:auto;box-shadow:0 4px 12px rgba(15,23,42,.1)}`)
			_, _ = bw.WriteString(`.oox-backdrop{position:fixed;inset:0;z-index:35;background:rgba(15,23,42,.16);opacity:0;pointer-events:none;transition:opacity .18s}.oox-backdrop.open{opacity:1;pointer-events:auto}`)
			_, _ = bw.WriteString(`.oox-pill{position:fixed;right:10px;bottom:10px;z-index:25;padding:3px 9px;border-radius:999px;border:1px solid var(--border);background:var(--glass);backdrop-filter:blur(10px);color:var(--muted);font-size:11.5px;font-variant-numeric:tabular-nums;white-space:nowrap;opacity:0;pointer-events:none;transition:opacity .22s}.oox-pill.show{opacity:1}`)
			_, _ = bw.WriteString(`@media(max-width:1040px){.oox-side{position:fixed;top:0;left:0;bottom:0;height:auto;z-index:40;width:min(248px,80vw);min-width:0;background:var(--glass);backdrop-filter:blur(18px);border-right:1px solid var(--border);box-shadow:8px 0 30px rgba(15,23,42,.12);transform:translateX(-100%);opacity:1;padding:8px;overflow:auto;pointer-events:auto}.oox-side.collapsed{width:min(248px,80vw);min-width:0;padding:8px;border-right-width:1px;opacity:1;overflow:auto;pointer-events:auto}.oox-side:not(.open){visibility:hidden}.oox-side.open{transform:translateX(0)}.oox-side.open{visibility:visible}.oox-toggle{display:inline-flex}}`)
			_, _ = bw.WriteString(`html[data-embed="1"] .oox-side,html[data-embed="1"] .oox-toggle,html[data-embed="1"] .oox-pill{display:none!important}`)
		}
		pageMaxW := "min(100%,1000px)"
		if len(rendered) <= 1 && !showOutline {
			pageMaxW = "min(100%,1120px)"
		}
		_, _ = bw.WriteString(`.oox-main{flex:1;min-width:0;padding:0;display:flex;flex-direction:column;align-items:center;gap:0}.oox-page{width:`)
		_, _ = bw.WriteString(pageMaxW)
		_, _ = bw.WriteString(`;background:transparent;line-height:0}.oox-page+.oox-page{border-top:1px solid var(--border)}.oox-page .oox-svg{display:block;width:100%;height:auto}html[data-embed="1"] .oox-page{width:100%;max-width:none}`)
		if hasAnyFixedNotes {
			_, _ = bw.WriteString(`.oox-page-notes{width:min(100%,1000px);background:var(--note-bg);border-left:2.5px solid var(--note-bd);padding:10px 16px;font-size:13.5px;line-height:1.65;color:var(--ink);margin:0}.oox-page-notes-title{font-weight:600;margin-bottom:3px;font-size:12.5px;color:var(--muted)}`)
		}
		if len(media) > 0 {
			_, _ = bw.WriteString(`.oox-media-section{width:min(100%,1000px);padding:12px 16px;border-top:1px solid var(--border);background:var(--surface)}.oox-media-section h3{margin:0 0 8px;font-size:13px;color:var(--muted)}.oox-media{margin:8px 0}.oox-media audio,.oox-media video{max-width:100%}.oox-attachment-item{margin:4px 0}.oox-attachment{color:var(--ink);text-decoration:none;border-bottom:1px solid var(--border)}.oox-attachment:hover{border-bottom-color:var(--ink)}`)
		}
		_, _ = bw.WriteString(`@media print{html,body{background:#fff}.oox-side,.oox-backdrop,.oox-toggle,.oox-pill{display:none!important}.oox-shell,.oox-main{display:block;padding:0;gap:0;background:#fff}.oox-page{width:100%;max-width:none;border:none!important;margin:0;break-after:page;page-break-after:always}.oox-page:last-child{break-after:auto;page-break-after:auto}.oox-page .oox-svg{width:100%;height:auto}}`)
	}
	_, _ = bw.WriteString(`</style></head><body>`)
	if sharedPool.defs.Len() > 0 {
		_, _ = bw.WriteString(`<svg aria-hidden="true" style="position:absolute;width:0;height:0;overflow:hidden"><defs>`)
		_, _ = bw.Write(sharedPool.defs.Bytes())
		_, _ = bw.WriteString(`</defs></svg>`)
	}
	if opts.Mode == HTMLModeSlides {
		_, _ = bw.WriteString(`<div class="oox-app">`)
		if showOutline {
			_, _ = bw.WriteString(`<aside id="ooxSide" class="oox-side" aria-hidden="true" inert><div class="oox-side-hd"><span>`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`</span><button id="ooxSideClose" class="oox-side-close" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
			_, _ = bw.WriteString(`" aria-label="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
			_, _ = bw.WriteString(`">`)
			_, _ = bw.WriteString(htmlIconClose)
			_, _ = bw.WriteString(`</button></div>`)
			htmlWriteOutlineList(bw, effOutlines, true)
			_, _ = bw.WriteString(`</aside>`)
		}
		_, _ = bw.WriteString(`<main id="ooxStage" class="oox-stage">`)
		for i, rp := range rendered {
			_, _ = bw.WriteString(`<section id="page-`)
			_, _ = bw.WriteString(strconv.Itoa(i + 1))
			_, _ = bw.WriteString(`" class="oox-slide oox-ps-`)
			_, _ = bw.WriteString(rp.pageSizeClass)
			if i == 0 {
				_, _ = bw.WriteString(` active`)
			}
			_, _ = bw.WriteString(`" data-slide-index="`)
			_, _ = bw.WriteString(strconv.Itoa(i))
			_, _ = bw.WriteString(`" style="--ar:`)
			_, _ = bw.WriteString(htmlFormatPt(rp.width))
			_ = bw.WriteByte('/')
			_, _ = bw.WriteString(htmlFormatPt(rp.height))
			_, _ = bw.WriteString(`">`)
			_, _ = bw.Write(pagesBytes[rp.svgStart:rp.svgEnd])
			_, _ = bw.WriteString(`</section>`)
		}
		if opts.IncludeNotes {
			_, _ = bw.WriteString(`<section id="ooxNotes" class="oox-notes"></section>`)
		}
		_, _ = bw.WriteString(`<footer id="ooxBar" class="oox-bar">`)
		if showOutline {
			_, _ = bw.WriteString(`<button id="ooxBtnOut" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`" aria-label="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`" aria-expanded="false" aria-controls="ooxSide">`)
			_, _ = bw.WriteString(htmlIconSide)
			_, _ = bw.WriteString(`</button><span class="oox-sep"></span>`)
		}
		_, _ = bw.WriteString(`<button id="ooxPrev" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.prevBtn))
		_, _ = bw.WriteString(`" aria-label="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.prevBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconPrev)
		_, _ = bw.WriteString(`</button><span id="ooxCounter" class="oox-cnt">1 / `)
		_, _ = bw.WriteString(strconv.Itoa(max(len(rendered), 1)))
		_, _ = bw.WriteString(`</span><button id="ooxNext" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.nextBtn))
		_, _ = bw.WriteString(`" aria-label="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.nextBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconNext)
		_, _ = bw.WriteString(`</button><span class="oox-sep"></span>`)
		if opts.IncludeNotes {
			_, _ = bw.WriteString(`<button id="ooxBtnNotes" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.notesBtn))
			_, _ = bw.WriteString(`" aria-label="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.notesBtn))
			_, _ = bw.WriteString(`" aria-expanded="false" aria-controls="ooxNotes">`)
			_, _ = bw.WriteString(htmlIconNotes)
			_, _ = bw.WriteString(`</button>`)
		}
		_, _ = bw.WriteString(`<button id="ooxBtnTheme" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.themeBtn))
		_, _ = bw.WriteString(`" aria-label="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.themeBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconTheme)
		_, _ = bw.WriteString(`</button><button id="ooxBtnFS" class="oox-btn-fs" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.fsBtn))
		_, _ = bw.WriteString(`" aria-label="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.fsBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconFS)
		_, _ = bw.WriteString(`</button></footer><div class="oox-prog"><div id="ooxProg" class="oox-prog-fill"></div></div></main>`)
		if len(media) > 0 {
			htmlWriteMediaSection(bw, media, l10n)
		}
		_, _ = bw.WriteString(`</div>`)
		_, _ = bw.WriteString(`<script>(function(){var D=`)
		_, _ = bw.WriteString(safeJSON)
		_, _ = bw.WriteString(`;var slides=Array.from(document.querySelectorAll('.oox-slide'));var cur=0,step=0,timers=[],advTimer=0,downX=0,downY=0,idleT=0;`)
		_, _ = bw.WriteString(`var counter=document.getElementById('ooxCounter'),prog=document.getElementById('ooxProg'),notes=document.getElementById('ooxNotes'),side=document.getElementById('ooxSide'),stage=document.getElementById('ooxStage'),bar=document.getElementById('ooxBar');`)
		_, _ = bw.WriteString(`var bo=document.getElementById('ooxBtnOut'),bc=document.getElementById('ooxSideClose'),bn=document.getElementById('ooxBtnNotes'),bt=document.getElementById('ooxBtnTheme'),bfs=document.getElementById('ooxBtnFS');`)
		_, _ = bw.WriteString(`function setSide(open){if(!side)return;var v=!!open;side.classList.toggle('open',v);side.inert=!v;side.setAttribute('aria-hidden',v?'false':'true');if(bo)bo.setAttribute('aria-expanded',v?'true':'false');}`)
		_, _ = bw.WriteString(`function setNotes(open){if(!notes)return;var v=!!open;notes.classList.toggle('open',v);if(bn)bn.setAttribute('aria-expanded',v?'true':'false');}`)
		_, _ = bw.WriteString(`function keepBar(){return(bar&&bar.matches&&(bar.matches(':hover')||bar.matches(':focus-within')))||(side&&side.classList.contains('open'))||(notes&&notes.classList.contains('open'));}function hideBar(force){if(!bar)return;clearTimeout(idleT);if(!force&&keepBar())return;bar.classList.add('idle');}function wake(){if(!bar)return;bar.classList.remove('idle');clearTimeout(idleT);idleT=setTimeout(function(){hideBar(false);},1200);}`)
		_, _ = bw.WriteString(`function escSel(s){return String(s).replace(/\\/g,'\\\\').replace(/"/g,'\\"').replace(/\n/g,'\\a ').replace(/\r/g,'\\d ').replace(/\f/g,'\\c ');}`)
		_, _ = bw.WriteString(`function clearAdv(){if(advTimer){clearTimeout(advTimer);advTimer=0;}}`)
		_, _ = bw.WriteString(`function clearTimers(){while(timers.length)clearTimeout(timers.pop());}`)
		_, _ = bw.WriteString(`function targetsOf(sl,a){if(!a||!a.shapeId)return [];var sid=escSel(a.shapeId),bt=a.buildTarget||'';if(a.hasParaRange){var lo=Number(a.paraStart)||0,hi=Number(a.paraEnd);if(!isFinite(hi)||hi<lo)hi=lo;var res=Array.from(sl.querySelectorAll('[data-shape-id="'+sid+'"][data-para-idx]')).filter(function(n){var pi=Number(n.getAttribute('data-para-idx'));return isFinite(pi)&&pi>=lo&&pi<=hi;});if(res.length)return res;for(var k=lo;k<=hi;k++){sl.querySelectorAll('[data-shape-id="'+sid+'"][data-build-target="p:'+k+'"]').forEach(function(n){res.push(n);});}return res;}if(!bt||bt==='shape')return Array.from(sl.querySelectorAll('[data-shape-id="'+sid+'"]'));return Array.from(sl.querySelectorAll('[data-shape-id="'+sid+'"][data-build-target="'+escSel(bt)+'"]'));}`)
		_, _ = bw.WriteString(`function applyDim(e,col){e.style.color=col;e.querySelectorAll('path,rect,circle,ellipse,polygon,polyline,line,text').forEach(function(n){var af=(n.getAttribute('fill')||'').trim().toLowerCase(),sf=(n.style.fill||'').trim().toLowerCase(),cf=window.getComputedStyle?window.getComputedStyle(n).fill:'';var hf=(sf&&sf!=='none'&&sf!=='transparent')||(!sf&&af!=='none'&&af!=='transparent'&&cf!=='none'&&cf!=='rgba(0, 0, 0, 0)');if(hf){if(n.dataset.ooxOrigFill===undefined)n.dataset.ooxOrigFill=n.style.fill||'';n.style.fill=col;}var as=(n.getAttribute('stroke')||'').trim().toLowerCase(),ss=(n.style.stroke||'').trim().toLowerCase();var hs=(ss&&ss!=='none'&&ss!=='transparent')||(!ss&&as&&as!=='none'&&as!=='transparent');if(hs){if(n.dataset.ooxOrigStroke===undefined)n.dataset.ooxOrigStroke=n.style.stroke||'';n.style.stroke=col;}});}`)
		_, _ = bw.WriteString(`function clearDim(e){e.style.color='';e.querySelectorAll('path,rect,circle,ellipse,polygon,polyline,line,text').forEach(function(n){if(n.dataset.ooxOrigFill!==undefined){n.style.fill=n.dataset.ooxOrigFill;delete n.dataset.ooxOrigFill;}if(n.dataset.ooxOrigStroke!==undefined){n.style.stroke=n.dataset.ooxOrigStroke;delete n.dataset.ooxOrigStroke;}});}`)
		_, _ = bw.WriteString(`function resetSlide(idx){clearTimers();clearAdv();var sl=slides[idx],m=D.slides[idx];if(!sl||!m)return;sl.querySelectorAll('.oox-el').forEach(function(e){e.classList.remove('oox-hidden');e.style.animation='';e.style.transition='';e.style.transform='';e.style.opacity='';clearDim(e);});if(D.interactive&&m.hidden){m.hidden.forEach(function(id){var s=String(id),h=s.indexOf('#'),sel=h>=0?'[data-shape-id="'+escSel(s.slice(0,h))+'"][data-build-target="'+escSel(s.slice(h+1))+'"]':'[data-shape-id="'+escSel(s)+'"]';sl.querySelectorAll(sel).forEach(function(e){e.classList.add('oox-hidden');});});}}`)
		_, _ = bw.WriteString(`function runAnim(sl,a){targetsOf(sl,a).forEach(function(e){e.classList.remove('oox-hidden');clearDim(e);e.style.animation='none';void e.offsetWidth;var fill=a.effectClass==='exit'?'forwards':'both';e.style.animation=a.kf+' '+a.dur+'ms '+a.ease+' '+a.delay+'ms '+(a.iter||'1')+' '+(a.dir||'normal')+' '+fill;if(a.iter!=='infinite'){var it=Number(a.iter);if(!isFinite(it)||it<=0)it=1;var tot=Math.round(a.dur*it+a.delay+20);if(a.after==='hide'&&a.effectClass!=='exit'){timers.push(setTimeout(function(){e.classList.add('oox-hidden');},tot));}else if(a.after==='dim'&&a.dimColor){timers.push(setTimeout(function(){applyDim(e,a.dimColor);},tot));}}});}`)
		_, _ = bw.WriteString(`function pickTransKF(t,dir){var d=dir||'';if(t==='cut')return 'oox_tr_cut';if(t==='push')return d==='r'?'oox_tr_push_r':(d==='u'?'oox_tr_push_u':(d==='d'?'oox_tr_push_d':'oox_tr_push_l'));if(t==='cover')return d==='r'?'oox_tr_cover_r':(d==='u'?'oox_tr_cover_u':(d==='d'?'oox_tr_cover_d':'oox_tr_cover_l'));if(t==='uncover')return d==='r'?'oox_tr_uncover_r':(d==='u'?'oox_tr_uncover_u':(d==='d'?'oox_tr_uncover_d':'oox_tr_uncover_l'));if(t==='wipe')return d==='r'?'oox_tr_wipe_r':(d==='u'?'oox_tr_wipe_u':(d==='d'?'oox_tr_wipe_d':'oox_tr_wipe_l'));if(t==='barn')return d==='v'||d==='vert'?'oox_tr_barn_v':'oox_tr_barn_h';if(t==='split')return d==='v'||d==='vert'?'oox_tr_split_v':'oox_tr_split_h';if(t==='blinds')return d==='v'||d==='vert'?'oox_tr_blinds_v':'oox_tr_blinds_h';if(t==='box')return 'oox_tr_box';if(t==='dissolve')return 'oox_tr_dissolve';if(t==='wheel')return 'oox_tr_wheel';if(t==='wedge')return 'oox_tr_wedge';if(t==='randombars')return 'oox_tr_randombars';if(t==='strips')return 'oox_tr_strips';if(t==='zoom')return 'oox_tr_zoom';return 'oox_tr_fade';}`)
		_, _ = bw.WriteString(`function runTransition(sl,m){if(!sl||!m||!m.transType)return;var d=m.transDur||650;if(m.transType==='morph'&&m.morph&&m.morph.length){m.morph.forEach(function(p){var k=escSel(p.key);var els=sl.querySelectorAll('[data-object-name="'+k+'"],[data-shape-id="'+k+'"]');els.forEach(function(e){var dx=(p.fx+p.fw/2)-(p.tx+p.tw/2),dy=(p.fy+p.fh/2)-(p.ty+p.th/2),sx=p.fw/Math.max(p.tw,1),sy=p.fh/Math.max(p.th,1);e.style.transition='none';e.style.transform='translate('+dx+'px,'+dy+'px) scale('+sx+','+sy+')';var sh=e.querySelector('path,rect,circle,ellipse,polygon');if(sh&&p.fc&&p.tc&&p.fc!==p.tc){sh.style.transition='none';sh.style.fill=p.fc;}void e.offsetWidth;e.style.transition='transform '+p.dur+'ms cubic-bezier(.4,0,.2,1),opacity '+p.dur+'ms ease';e.style.transform='translate(0,0) scale(1,1)';if(sh&&p.fc&&p.tc&&p.fc!==p.tc){sh.style.transition='fill '+p.dur+'ms ease';sh.style.fill=p.tc;}});});return;}var kf=pickTransKF(m.transType,m.transDir);sl.style.animation='none';void sl.offsetWidth;sl.style.animation=kf+' '+d+'ms ease both';}`)
		_, _ = bw.WriteString(`function bindTriggers(idx){var sl=slides[idx],m=D.slides[idx];if(!sl||!m||!m.triggers||!m.triggers.length||sl._ooxTB)return;sl._ooxTB=1;m.triggers.forEach(function(a){if(!a.triggerTarget)return;sl.querySelectorAll('[data-shape-id="'+escSel(a.triggerTarget)+'"]').forEach(function(btn){btn.setAttribute('data-oox-trigger','1');if(btn.closest&&btn.closest('.oox-text-layer')){btn.style.pointerEvents='none';btn.style.userSelect='none';return;}btn.style.cursor='pointer';if(!btn.hasAttribute('tabindex'))btn.setAttribute('tabindex','0');if(!btn.hasAttribute('role'))btn.setAttribute('role','button');btn.addEventListener('click',function(ev){ev.stopPropagation();runAnim(sl,a);});btn.addEventListener('keydown',function(ev){if(ev.key==='Enter'||ev.key===' '){ev.preventDefault();ev.stopPropagation();runAnim(sl,a);}});});});}`)
		_, _ = bw.WriteString(`function renderNotesPanel(m){if(!notes)return;notes.textContent='';if(m.notes){var nb=document.createElement('div');nb.className='oox-notes-blk';var nl=document.createElement('div');nl.className='oox-notes-lbl';nl.textContent=D.notesHeading||'Notes';var nt=document.createElement('div');nt.textContent=m.notes;nb.appendChild(nl);nb.appendChild(nt);notes.appendChild(nb);}if(m.comments&&m.comments.length){var cb=document.createElement('div');cb.className='oox-notes-blk';var cl=document.createElement('div');cl.className='oox-notes-lbl';cl.textContent=D.commentsHeading||'Comments';cb.appendChild(cl);m.comments.forEach(function(c){var ci=document.createElement('div');ci.textContent=c;cb.appendChild(ci);});notes.appendChild(cb);}}`)
		_, _ = bw.WriteString(`function scheduleAdvance(){clearAdv();if(!slides.length)return;if(D.autoPlayMs>0){advTimer=setTimeout(next,D.autoPlayMs);return;}var m=D.slides[cur]||{};var done=!D.interactive||!m.steps||step>=m.steps.length;if(done&&m.advanceAfterMs&&m.advanceAfterMs>0&&cur+1<slides.length){advTimer=setTimeout(function(){showSlide(cur+1,true);},m.advanceAfterMs);}}`)
		_, _ = bw.WriteString(`function showSlide(idx,animate){clearTimers();clearAdv();if(!slides.length)return;if(idx<0)idx=0;if(idx>=slides.length)idx=slides.length-1;slides.forEach(function(s,i){s.classList.toggle('active',i===idx);});cur=idx;step=0;resetSlide(cur);bindTriggers(cur);if(animate)runTransition(slides[cur],D.slides[cur]);var m=D.slides[cur]||{};if(counter)counter.textContent=(cur+1)+' / '+slides.length;if(prog)prog.style.width=((cur+1)/slides.length*100)+'%';renderNotesPanel(m);document.querySelectorAll('.oox-ol-item').forEach(function(a){a.classList.toggle('active',Number(a.getAttribute('data-target-page'))===cur);});if(D.interactive&&m.steps&&m.steps.length&&m.steps[0].step===0){m.steps[0].anims.forEach(function(a){runAnim(slides[cur],a);});step=1;}scheduleAdvance();wake();}`)
		_, _ = bw.WriteString(`function next(){var m=D.slides[cur]||{};if(D.interactive&&m.steps&&step<m.steps.length){clearAdv();m.steps[step].anims.forEach(function(a){runAnim(slides[cur],a);});step++;scheduleAdvance();wake();return;}if(cur+1<slides.length)showSlide(cur+1,true);else if(D.autoPlayMs>0)showSlide(0,true);}`)
		_, _ = bw.WriteString(`function prev(){var m=D.slides[cur]||{};var base=(D.interactive&&m.steps&&m.steps.length&&m.steps[0].step===0)?1:0;if(step>base){var tgt=step-1;showSlide(cur,false);while(step<tgt&&m.steps&&step<m.steps.length){m.steps[step].anims.forEach(function(a){runAnim(slides[cur],a);});step++;}scheduleAdvance();wake();return;}if(cur>0)showSlide(cur-1,true);}`)
		_, _ = bw.WriteString(`document.getElementById('ooxNext').onclick=function(e){e.stopPropagation();next();};document.getElementById('ooxPrev').onclick=function(e){e.stopPropagation();prev();};`)
		_, _ = bw.WriteString(`if(stage){stage.addEventListener('pointerdown',function(e){downX=e.clientX;downY=e.clientY;});stage.addEventListener('click',function(e){if(e.target.closest('a,button,input,select,textarea,audio,video,summary,.oox-bar,.oox-notes,.oox-side,[data-oox-trigger]'))return;if(Math.hypot(e.clientX-downX,e.clientY-downY)>5)return;var sel=window.getSelection&&window.getSelection().toString();if(sel&&sel.trim().length>0)return;setSide(false);next();});}`)
		_, _ = bw.WriteString(`if(bo&&side)bo.onclick=function(e){e.stopPropagation();setSide(!side.classList.contains('open'));wake();};if(bc&&side)bc.onclick=function(e){e.stopPropagation();setSide(false);wake();};if(bn&&notes)bn.onclick=function(e){e.stopPropagation();setNotes(!notes.classList.contains('open'));wake();};if(bt)bt.onclick=function(e){e.stopPropagation();var t=document.documentElement.getAttribute('data-theme')==='dark'?'light':'dark';if(t==='dark')document.documentElement.setAttribute('data-theme','dark');else document.documentElement.removeAttribute('data-theme');wake();};if(bfs)bfs.onclick=function(e){e.stopPropagation();if(document.documentElement.getAttribute('data-embed')==='1')return;if(!document.fullscreenElement)document.documentElement.requestFullscreen&&document.documentElement.requestFullscreen();else document.exitFullscreen&&document.exitFullscreen();wake();};`)
		_, _ = bw.WriteString(`document.querySelectorAll('[data-target-page]').forEach(function(a){a.addEventListener('click',function(e){e.preventDefault();e.stopPropagation();var p=Number(a.getAttribute('data-target-page'));if(!isNaN(p)){showSlide(p,true);setSide(false);}});});`)
		_, _ = bw.WriteString(`if(bar)bar.addEventListener('mouseleave',wake);document.addEventListener('pointermove',wake,{passive:true});document.addEventListener('pointerdown',wake,{passive:true});document.addEventListener('focusin',wake);document.addEventListener('mouseleave',function(){hideBar(false);});window.addEventListener('blur',function(){hideBar(true);});document.addEventListener('keydown',function(e){if(e.ctrlKey||e.metaKey||e.altKey)return;wake();var t=e.target;if(t&&(t.isContentEditable||(t.closest&&t.closest('input,textarea,select,[contenteditable="true"]'))))return;if(e.key==='Escape'){var cl=false;if(side&&side.classList.contains('open')){setSide(false);cl=true;}if(notes&&notes.classList.contains('open')){setNotes(false);cl=true;}if(cl){e.preventDefault();wake();}return;}var isMedia=t&&t.closest&&t.closest('audio,video');var isAct=t&&t.closest&&t.closest('button,a,summary,audio,video,[role="button"]');if((e.key==='ArrowRight'&&!isMedia)||e.key==='PageDown'||((e.key===' '||e.key==='Enter')&&!isAct)){e.preventDefault();next();}else if((e.key==='ArrowLeft'&&!isMedia)||e.key==='Backspace'||e.key==='PageUp'){e.preventDefault();prev();}else if(e.key==='Home'){showSlide(0,true);}else if(e.key==='End'){showSlide(slides.length-1,true);}else if((e.key==='n'||e.key==='N')&&notes){setNotes(!notes.classList.contains('open'));}else if((e.key==='o'||e.key==='O')&&side){setSide(!side.classList.contains('open'));}else if((e.key==='f'||e.key==='F')&&bfs&&document.documentElement.getAttribute('data-embed')!=='1'){bfs.click();}});`)
		_, _ = bw.WriteString(`setSide(false);setNotes(false);showSlide(0,false);})();</script>`)
	} else {
		if showOutline {
			_, _ = bw.WriteString(`<button id="ooxToggle" class="oox-toggle" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.expandBtn))
			_, _ = bw.WriteString(`" aria-label="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.expandBtn))
			_, _ = bw.WriteString(`" aria-expanded="false" aria-controls="ooxSide">`)
			_, _ = bw.WriteString(htmlIconSide)
			_, _ = bw.WriteString(`</button><div id="ooxBackdrop" class="oox-backdrop"></div><div class="oox-shell"><aside id="ooxSide" class="oox-side"><div class="oox-side-hd"><span>`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`</span><button id="ooxCollapse" class="oox-icon-btn" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
			_, _ = bw.WriteString(`" aria-label="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
			_, _ = bw.WriteString(`" aria-expanded="true" aria-controls="ooxSide">`)
			_, _ = bw.WriteString(htmlIconSide)
			_, _ = bw.WriteString(`</button></div>`)
			htmlWriteOutlineList(bw, effOutlines, false)
			_, _ = bw.WriteString(`</aside>`)
		}
		_, _ = bw.WriteString(`<main class="oox-main">`)
		for i, rp := range rendered {
			_, _ = bw.WriteString(`<section id="page-`)
			_, _ = bw.WriteString(strconv.Itoa(i + 1))
			_, _ = bw.WriteString(`" class="oox-page oox-ps-`)
			_, _ = bw.WriteString(rp.pageSizeClass)
			_, _ = bw.WriteString(`" data-page-index="`)
			_, _ = bw.WriteString(strconv.Itoa(i))
			_, _ = bw.WriteString(`">`)
			_, _ = bw.Write(pagesBytes[rp.svgStart:rp.svgEnd])
			_, _ = bw.WriteString(`</section>`)
			if opts.IncludeNotes && (rp.notes != "" || len(rp.comments) > 0) {
				_, _ = bw.WriteString(`<aside class="oox-page-notes">`)
				if rp.notes != "" {
					_, _ = bw.WriteString(`<div class="oox-page-notes-title">`)
					_, _ = bw.WriteString(html.EscapeString(l10n.notesHeading))
					_, _ = bw.WriteString(`</div><div>`)
					_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(rp.notes), "\n", "<br>"))
					_, _ = bw.WriteString(`</div>`)
				}
				if len(rp.comments) > 0 {
					_, _ = bw.WriteString(`<div class="oox-page-notes-title">`)
					_, _ = bw.WriteString(html.EscapeString(l10n.commentsHeading))
					_, _ = bw.WriteString(`</div>`)
					for _, cm := range rp.comments {
						_, _ = bw.WriteString(`<div>`)
						_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(cm), "\n", "<br>"))
						_, _ = bw.WriteString(`</div>`)
					}
				}
				_, _ = bw.WriteString(`</aside>`)
			}
		}
		if len(media) > 0 {
			htmlWriteMediaSection(bw, media, l10n)
		}
		_, _ = bw.WriteString(`</main>`)
		if showOutline {
			_, _ = bw.WriteString(`</div><div id="ooxPill" class="oox-pill">1 / `)
			_, _ = bw.WriteString(strconv.Itoa(max(len(rendered), 1)))
			_, _ = bw.WriteString(`</div><script>(function(){var pages=Array.from(document.querySelectorAll('.oox-page')),b=document.getElementById('ooxToggle'),c=document.getElementById('ooxCollapse'),s=document.getElementById('ooxSide'),k=document.getElementById('ooxBackdrop'),pill=document.getElementById('ooxPill'),links=Array.from(document.querySelectorAll('.oox-ol-item')),mq=window.matchMedia('(max-width:1040px)'),hideT=0,btnT=0;function hideBtn(force){if(!b)return;clearTimeout(btnT);if(!force&&((b.matches&&(b.matches(':hover')||b.matches(':focus-visible')))||(s&&s.classList.contains('open'))))return;b.classList.add('idle');}function wakeBtn(){if(!b)return;b.classList.remove('idle');clearTimeout(btnT);btnT=setTimeout(function(){hideBtn(false);},1200);}function sync(){if(!s)return;if(mq.matches){s.classList.remove('collapsed');if(k)k.classList.toggle('open',s.classList.contains('open'));}else{if(k)k.classList.remove('open');s.classList.remove('open');if(b)b.classList.toggle('show',s.classList.contains('collapsed'));}var vis=mq.matches?s.classList.contains('open'):!s.classList.contains('collapsed');s.inert=!vis;s.setAttribute('aria-hidden',vis?'false':'true');if(b)b.setAttribute('aria-expanded',vis?'true':'false');if(c)c.setAttribute('aria-expanded',vis?'true':'false');wakeBtn();}function toggle(f){if(!s)return;if(mq.matches){var v=typeof f==='boolean'?f:!s.classList.contains('open');s.classList.toggle('open',v);}else{var col=typeof f==='boolean'?!f:!s.classList.contains('collapsed');s.classList.toggle('collapsed',col);}sync();}if(b){b.onclick=function(){toggle(true);};b.addEventListener('mouseleave',wakeBtn);b.addEventListener('focus',wakeBtn);}if(c)c.onclick=function(){toggle(false);};if(k)k.onclick=function(){toggle(false);};links.forEach(function(a){a.addEventListener('click',function(){if(mq.matches)toggle(false);});});function setCur(i){if(i<0||i>=pages.length)return;if(pill)pill.textContent=(i+1)+' / '+pages.length;links.forEach(function(a){a.classList.toggle('active',Number(a.getAttribute('data-target-page'))===i);});}document.addEventListener('pointermove',wakeBtn,{passive:true});document.addEventListener('pointerdown',wakeBtn,{passive:true});document.addEventListener('mouseleave',function(){hideBtn(false);});document.addEventListener('keydown',function(e){if(e.ctrlKey||e.metaKey||e.altKey)return;if(e.key==='Escape'&&s&&s.classList.contains('open')){var t=e.target;if(t&&(t.isContentEditable||(t.closest&&t.closest('input,textarea,select,[contenteditable="true"]'))))return;e.preventDefault();toggle(false);}});window.addEventListener('blur',function(){hideBtn(true);if(pill){clearTimeout(hideT);pill.classList.remove('show');}});window.addEventListener('scroll',function(){wakeBtn();if(pill&&pages.length>1){pill.classList.add('show');clearTimeout(hideT);hideT=setTimeout(function(){pill.classList.remove('show');},1200);}var mid=window.innerHeight*0.35;pages.forEach(function(p,i){var r=p.getBoundingClientRect();if(r.top<=mid&&r.bottom>mid)setCur(i);});},{passive:true});mq.addEventListener&&mq.addEventListener('change',sync);sync();})();</script>`)
		}
	}
	_, _ = bw.WriteString(`</body></html>`)
	return bw.Flush()
}

// htmlRemapOutlinesForSelected 按选页索引过滤大纲树并将原始页码重映射为导出后的连续新页码（跨页条目命中任意有效分页均保留并指向首个选中页）
// 入参: items 原始大纲条目切片, selected 选中的原始0基页索引切片
// 返回: []OutlineItem 过滤并重映射后的大纲树
func htmlRemapOutlinesForSelected(items []OutlineItem, selected []int) []OutlineItem {
	if len(items) == 0 || len(selected) == 0 {
		return nil
	}
	oldToNew := htmlBuildPageRemap(selected)
	firstInRange := func(lo, hi int) (int, bool) {
		for _, p := range selected {
			if p >= lo && p < hi {
				if mapped, ok := oldToNew[p]; ok {
					return mapped, true
				}
			}
		}
		return 0, false
	}
	var walk func(src []OutlineItem, parentEnd int) []OutlineItem
	walk = func(src []OutlineItem, parentEnd int) []OutlineItem {
		var out []OutlineItem
		for i, it := range src {
			rangeEnd := parentEnd
			if i+1 < len(src) {
				if src[i+1].Page >= it.Page {
					rangeEnd = src[i+1].Page
				}
			}
			kids := walk(it.Children, rangeEnd)
			if mapped, ok := oldToNew[it.Page]; ok {
				cp := it
				cp.Page = mapped
				cp.Children = kids
				out = append(out, cp)
			} else if rangeEnd > it.Page+1 {
				if mapped, ok := firstInRange(it.Page+1, rangeEnd); ok {
					cp := it
					cp.Page = mapped
					cp.Children = kids
					out = append(out, cp)
				} else if len(kids) > 0 {
					out = append(out, kids...)
				}
			} else if len(kids) > 0 {
				out = append(out, kids...)
			}
		}
		return out
	}
	return walk(items, math.MaxInt)
}

// htmlFlowWriteDocumentHeadWithOpts 按实际使用的特性开关裁剪CSS写出洁净、零遮挡、窄屏抽屉就绪的流式HTML5头部
// 入参: bw 输出缓冲写入器, title 文档标题, lang 文档语言标识, gen 生成器标识, outlines 目录锚点列表, feats 实际使用的特性集合
func htmlFlowWriteDocumentHeadWithOpts(bw *bufio.Writer, title, lang, gen string, outlines []htmlFlowOutlineNode, feats htmlFlowFeatures) {
	l10n := htmlStringsForLang(lang)
	showOutline := feats.hasOutline && len(outlines) > 0
	bg := feats.bgColor
	if bg == "" {
		bg = "#ffffff"
	}
	_, _ = bw.WriteString(`<!DOCTYPE html><html lang="`)
	_, _ = bw.WriteString(html.EscapeString(lang))
	_ = bw.WriteByte('"')
	if feats.embed {
		_, _ = bw.WriteString(` data-embed="1"`)
	}
	_, _ = bw.WriteString(`><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="generator" content="`)
	_, _ = bw.WriteString(html.EscapeString(gen))
	_, _ = bw.WriteString(`"><title>`)
	_, _ = bw.WriteString(html.EscapeString(title))
	_, _ = bw.WriteString(`</title><style>`)
	if feats.embeddedFonts != nil {
		htmlWriteEmbeddedFontFaceCSS(bw, feats.embeddedFonts)
	}
	if feats.fontFaceCSS != "" {
		_, _ = bw.WriteString(htmlSanitizeStyleBlock(feats.fontFaceCSS))
	}
	if feats.extraPageCSS != "" {
		_, _ = bw.WriteString(htmlSanitizeStyleBlock(feats.extraPageCSS))
	}
	_, _ = bw.WriteString(`:root{--bg:`)
	_, _ = bw.WriteString(bg)
	_, _ = bw.WriteString(`;--surface:#ffffff;--ink:#18181b;--body:#374151;--muted:#6b7280;--border:#eceef2;--soft:#f8f9fb;--bar:#fafafa;--note-bg:#faf9f6;--note-bd:#d6ccb8;--glass:rgba(255,255,255,.88);--hover:rgba(15,23,42,.045);--accent:#18181b;--doc-pad:18px 28px 36px}`)
	_, _ = bw.WriteString(`html[data-theme="dark"]{--bg:#131418;--surface:#181a1f;--ink:#f4f4f5;--body:#d1d5db;--muted:#9ca3af;--border:#252832;--soft:#1a1d24;--bar:#17191f;--note-bg:#1b1a17;--note-bd:#5c5340;--glass:rgba(24,26,31,.9);--hover:rgba(255,255,255,.08);--accent:#f4f4f5}`)
	if feats.isPureSheet || feats.hasSheetTabs {
		_, _ = bw.WriteString(`*{box-sizing:border-box}html,body{margin:0;padding:0;height:100%;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;font-size:13.5px;line-height:1.5;-webkit-font-smoothing:antialiased}`)
	} else {
		_, _ = bw.WriteString(`*{box-sizing:border-box}html,body{margin:0;padding:0;min-height:100%;background:var(--bg);color:var(--body);font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;font-size:15.5px;line-height:1.78;-webkit-font-smoothing:antialiased}`)
	}
	if showOutline {
		_, _ = bw.WriteString(`.oox-shell{display:flex;min-height:100%;width:100%}`)
		if feats.isPureSheet || feats.hasSheetTabs {
			_, _ = bw.WriteString(`.oox-shell{height:100%}`)
		}
		_, _ = bw.WriteString(`.oox-side{width:240px;min-width:240px;flex-shrink:0;background:var(--surface);border-right:1px solid var(--border);position:sticky;top:0;height:100dvh;padding:8px;overflow:auto;scrollbar-width:thin;display:flex;flex-direction:column;gap:2px;transition:width .18s ease,min-width .18s ease,padding .18s ease,border-width .18s ease,opacity .18s ease}`)
		_, _ = bw.WriteString(`.oox-side.collapsed{width:0;min-width:0;padding:0;border-right-width:0;opacity:0;visibility:hidden;overflow:hidden;pointer-events:none}`)
		_, _ = bw.WriteString(`.oox-side-hd{display:flex;align-items:center;justify-content:space-between;padding:0 0 6px 8px;font-size:12px;font-weight:600;color:var(--muted);letter-spacing:.04em}`)
		_, _ = bw.WriteString(`.oox-icon-btn{width:26px;height:26px;border:none;border-radius:6px;background:transparent;color:var(--muted);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}.oox-icon-btn:hover{background:var(--hover);color:var(--ink)}`)
		_, _ = bw.WriteString(`.oox-ol-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:1px}.oox-ol-item{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:5px 8px;border-radius:6px;color:var(--muted);text-decoration:none;font-size:13px;line-height:1.45;white-space:nowrap;transition:background .15s,color .15s}.oox-ol-item span:first-child{overflow:hidden;text-overflow:ellipsis}.oox-ol-item:hover,.oox-ol-item.active{background:var(--soft);color:var(--ink)}.oox-ol-pg{font-size:11px;opacity:.6;font-variant-numeric:tabular-nums}`)
		_, _ = bw.WriteString(`.oox-toggle{position:fixed;bottom:10px;left:10px;z-index:30;width:32px;height:32px;border-radius:8px;border:1px solid var(--border);background:var(--glass);backdrop-filter:blur(10px);color:var(--ink);display:none;align-items:center;justify-content:center;cursor:pointer;opacity:.85;transition:opacity .22s,box-shadow .15s}.oox-toggle.show{display:inline-flex}.oox-toggle.idle{opacity:0;pointer-events:none}.oox-toggle:hover,.oox-toggle:focus-visible{opacity:1;pointer-events:auto;box-shadow:0 4px 12px rgba(15,23,42,.1)}`)
		_, _ = bw.WriteString(`.oox-backdrop{position:fixed;inset:0;z-index:35;background:rgba(15,23,42,.16);opacity:0;pointer-events:none;transition:opacity .18s}.oox-backdrop.open{opacity:1;pointer-events:auto}`)
		_, _ = bw.WriteString(`html[data-embed="1"] .oox-side,html[data-embed="1"] .oox-toggle{display:none!important}`)
	}
	if feats.isPureSheet {
		_, _ = bw.WriteString(`.oox-flow-wrap{width:100%;height:100%;padding:0;overflow:auto}.oox-flow{width:100%;margin:0;padding:0}`)
	} else if feats.hasSheetTabs {
		_, _ = bw.WriteString(`.oox-flow-wrap{flex:1;min-width:0;width:100%;height:100%;padding:0;overflow:hidden}.oox-flow{width:100%;height:100%;margin:0;padding:0}`)
	} else {
		_, _ = bw.WriteString(`.oox-flow-wrap{flex:1;min-width:0;padding:var(--doc-pad)}.oox-flow{max-width:1060px;margin:0 auto;padding:0}html[data-embed="1"] .oox-flow-wrap{padding:12px 18px 24px}`)
	}
	_, _ = bw.WriteString(`.oox-flow h1,.oox-flow h2,.oox-flow h3,.oox-flow h4,.oox-flow h5,.oox-flow h6{color:var(--ink);line-height:1.35;margin:1.5em 0 .6em}.oox-flow h1{font-size:1.78em;font-weight:700;margin-top:0;letter-spacing:-.015em}.oox-flow h2{font-size:1.25em;font-weight:650}.oox-flow h3{font-size:1.1em;font-weight:600}`)
	_, _ = bw.WriteString(`.oox-flow p{margin:.65em 0;text-align:left;word-break:break-word}.oox-flow ul,.oox-flow ol{margin:.5em 0 .9em 1.4em;padding:0}.oox-flow li{margin:.25em 0}.oox-flow a{color:var(--ink);text-decoration-color:var(--border);text-underline-offset:3px}.oox-flow a:hover{text-decoration-color:var(--ink)}`)
	_, _ = bw.WriteString(`.oox-fig{margin:1.1em 0;text-align:center}.oox-fig img,.oox-inline-img{max-width:100%;height:auto}.oox-inline-img{vertical-align:middle}.oox-page-anchor{height:0;overflow:hidden}.oox-sr-only{position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap;border:0}`)
	if feats.hasTable {
		if feats.isPureSheet || feats.hasSheetTabs {
			_, _ = bw.WriteString(`.oox-table-wrap{overflow:visible;margin:0}.oox-table{border-collapse:collapse;font-size:13.5px;width:100%}.oox-table th,.oox-table td{border-right:1px solid var(--border);border-bottom:1px solid var(--border);padding:8px 14px;vertical-align:middle;font-variant-numeric:tabular-nums}.oox-table th:last-child,.oox-table td:last-child{border-right:none}.oox-table thead th{position:sticky;top:0;z-index:2;background:var(--soft);color:var(--ink);font-weight:600;border-bottom:1.5px solid var(--border)}.oox-table-xlsx{width:100%}.oox-table-xlsx td,.oox-table-xlsx th{white-space:pre-wrap}.oox-sparse-gap{border:none!important;background:transparent!important;padding:0!important}`)
		} else {
			_, _ = bw.WriteString(`.oox-table-wrap{overflow-x:auto;margin:1.1em 0;border:1px solid var(--border);border-radius:6px}.oox-table-wrap.oox-table-borderless{border:none}.oox-table{border-collapse:collapse;font-size:14px;width:100%}.oox-table th,.oox-table td{border-bottom:1px solid var(--border);border-right:1px solid var(--border);padding:8px 12px;vertical-align:middle;font-variant-numeric:tabular-nums}.oox-table th:last-child,.oox-table td:last-child{border-right:none}.oox-table tbody tr:last-child td{border-bottom:none}.oox-table th{background:var(--soft);color:var(--ink);font-weight:600;font-size:13px}`)
		}
	}
	if feats.hasMath {
		_, _ = bw.WriteString(`.oox-math-inline{display:inline-flex;align-items:center;vertical-align:middle;margin:0 2px}.oox-math-block{margin:1.1em 0;padding:12px 14px;background:var(--soft);border-radius:6px;text-align:center;color:var(--ink);overflow-x:auto}.oox-math-svg{max-width:100%;height:auto;vertical-align:middle}`)
	}
	if feats.hasVector {
		_, _ = bw.WriteString(`.oox-chart-svg,.oox-smartart-svg,.oox-shape-svg,.oox-vec-svg{max-width:100%;height:auto;display:inline-block;vertical-align:middle}.oox-shape-box{position:relative;margin:.8em 0;padding:10px 14px;border-radius:4px}.oox-shape-visual{position:relative;margin:.9em 0;padding:12px 16px;overflow:hidden;display:flex;flex-direction:column;justify-content:center}.oox-shape-bg{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:0}.oox-shape-bg svg{width:100%;height:100%;display:block}.oox-shape-fg{position:relative;z-index:1;width:100%}`)
	}
	if feats.hasRevisions {
		_, _ = bw.WriteString(`.oox-rev-ins{color:#0b6bcb;text-decoration:underline;text-underline-offset:2px;background:rgba(11,107,203,.08);padding:0 1px;border-radius:2px}.oox-rev-del{color:#c62828;text-decoration:line-through;background:rgba(198,40,40,.08);padding:0 1px;border-radius:2px}`)
	}
	if feats.hasSparkline {
		_, _ = bw.WriteString(`.oox-sparkline{display:inline-block;vertical-align:middle;max-width:100%;height:auto}`)
	}
	_, _ = bw.WriteString(`.oox-list-marker{display:inline-block;margin-right:.35em}.oox-flow-slide{background-size:cover;background-position:center;background-repeat:no-repeat;margin-bottom:18px;border-radius:6px}`)
	if feats.hasHeaderFooter {
		_, _ = bw.WriteString(`.oox-header,.oox-footer{font-size:12px;color:var(--muted);padding:4px 0}.oox-header{border-bottom:1px solid var(--border);margin-bottom:16px}.oox-footer{border-top:1px solid var(--border);margin-top:20px;padding-top:8px}.oox-hf-grid{display:flex;justify-content:space-between;align-items:baseline;gap:12px}.oox-hf-left{text-align:left;flex:1}.oox-hf-center{text-align:center;flex:1}.oox-hf-right{text-align:right;flex:1}`)
	}
	if feats.hasNotes {
		_, _ = bw.WriteString(`.oox-note{margin:1.1em 0;padding:11px 15px;background:var(--note-bg);border-left:2.5px solid var(--note-bd);border-radius:0 6px 6px 0;font-size:14px;color:var(--ink)}.oox-notes{margin-top:24px;padding-top:12px;border-top:1px solid var(--border);font-size:13px;color:var(--muted)}.oox-notes h3{margin:0 0 8px;font-size:13px;color:var(--ink)}.oox-notes ol{margin:0;padding-left:1.35em}.oox-notes li{margin:.35em 0}.oox-note-ref,.oox-cmt-mark{text-decoration:none;color:var(--muted);font-size:.8em}.oox-note-ref:hover,.oox-cmt-mark:hover{color:var(--ink)}.oox-note-back{margin-left:6px;text-decoration:none;color:var(--muted)}`)
	}
	if feats.hasSheetTabs {
		_, _ = bw.WriteString(`.oox-sheet-app{display:flex;flex-direction:column;width:100%;height:100%}.oox-sheet-radio{position:absolute;opacity:0;pointer-events:none}.oox-sheet-panels{flex:1;overflow:auto;order:1}.oox-sheet{display:none}.oox-sheet-title{display:none}`)
		_, _ = bw.WriteString(`.oox-sheet-tabs{order:2;height:34px;flex-shrink:0;background:var(--bar);border-top:1px solid var(--border);display:flex;align-items:stretch;gap:2px;padding:0 8px;overflow-x:auto}.oox-sheet-tab{padding:0 14px;display:inline-flex;align-items:center;cursor:pointer;color:var(--muted);font-size:12.5px;position:relative;white-space:nowrap;transition:color .15s}.oox-sheet-tab:hover{color:var(--ink)}`)
		if feats.sheetCount > 0 {
			for i := range feats.sheetCount {
				if i > 0 {
					_ = bw.WriteByte(',')
				}
				_, _ = bw.WriteString(`#ooxSheet`)
				_, _ = bw.WriteString(strconv.Itoa(i))
				_, _ = bw.WriteString(`:checked~.oox-sheet-panels>[data-sheet-index="`)
				_, _ = bw.WriteString(strconv.Itoa(i))
				_, _ = bw.WriteString(`"]`)
			}
			_, _ = bw.WriteString(`{display:block}`)
			for i := range feats.sheetCount {
				if i > 0 {
					_ = bw.WriteByte(',')
				}
				_, _ = bw.WriteString(`#ooxSheet`)
				_, _ = bw.WriteString(strconv.Itoa(i))
				_, _ = bw.WriteString(`:checked~.oox-sheet-tabs>[data-sheet-index="`)
				_, _ = bw.WriteString(strconv.Itoa(i))
				_, _ = bw.WriteString(`"]`)
			}
			_, _ = bw.WriteString(`{color:var(--ink);font-weight:600}`)
			for i := range feats.sheetCount {
				if i > 0 {
					_ = bw.WriteByte(',')
				}
				_, _ = bw.WriteString(`#ooxSheet`)
				_, _ = bw.WriteString(strconv.Itoa(i))
				_, _ = bw.WriteString(`:checked~.oox-sheet-tabs>[data-sheet-index="`)
				_, _ = bw.WriteString(strconv.Itoa(i))
				_, _ = bw.WriteString(`"]::after`)
			}
			_, _ = bw.WriteString(`{content:"";position:absolute;left:10px;right:10px;bottom:0;height:2px;background:var(--accent);border-radius:2px 2px 0 0}`)
		}
	}
	if feats.hasMedia {
		_, _ = bw.WriteString(`.oox-media-section{margin-top:20px;padding-top:12px;border-top:1px solid var(--border)}.oox-media-section h3{margin:0 0 8px;font-size:13px;color:var(--muted)}.oox-media{margin:8px 0}.oox-media audio,.oox-media video{max-width:100%}.oox-attachment-item{margin:4px 0}.oox-attachment{color:var(--ink);text-decoration:none;border-bottom:1px solid var(--border)}.oox-attachment:hover{border-bottom-color:var(--ink)}`)
	}
	if feats.hasFormControl {
		_, _ = bw.WriteString(`.oox-ctrl{display:inline-flex;align-items:center;gap:4px;margin:2px 6px 2px 0;font-size:.92em}.oox-form-text{display:inline-block;min-width:3em;border-bottom:1px solid var(--border);padding:0 4px}`)
	}
	if feats.hasPageBreak {
		_, _ = bw.WriteString(`.oox-page-break{height:0;margin:2em 0;border:none;border-top:1px dashed var(--border)}`)
	}
	if showOutline {
		_, _ = bw.WriteString(`@media(max-width:1040px){.oox-side{position:fixed;top:0;left:0;bottom:0;height:auto;z-index:40;width:min(248px,80vw);min-width:0;background:var(--glass);backdrop-filter:blur(18px);border-right:1px solid var(--border);box-shadow:8px 0 30px rgba(15,23,42,.12);transform:translateX(-100%);opacity:1;padding:8px;overflow:auto;pointer-events:auto}.oox-side.collapsed{width:min(248px,80vw);min-width:0;padding:8px;border-right-width:1px;opacity:1;overflow:auto;pointer-events:auto}.oox-side:not(.open){visibility:hidden}.oox-side.open{transform:translateX(0)}.oox-side.open{visibility:visible}.oox-toggle{display:inline-flex}`)
		if !feats.isPureSheet && !feats.hasSheetTabs {
			_, _ = bw.WriteString(`.oox-flow-wrap{padding:14px 16px 32px}`)
		}
		_ = bw.WriteByte('}')
	} else if !feats.isPureSheet && !feats.hasSheetTabs {
		_, _ = bw.WriteString(`@media(max-width:768px){.oox-flow-wrap{padding:12px 14px 24px}}`)
	}
	_, _ = bw.WriteString(`@media print{html,body{height:auto;background:#fff}`)
	if showOutline {
		_, _ = bw.WriteString(`.oox-side,.oox-backdrop,.oox-toggle{display:none!important}.oox-shell{display:block;height:auto}`)
	}
	_, _ = bw.WriteString(`.oox-flow-wrap{display:block;height:auto;overflow:visible;padding:0}.oox-flow{max-width:none;height:auto;padding:0}`)
	if feats.hasPageBreak {
		_, _ = bw.WriteString(`.oox-page-break{border:none;margin:0;break-before:page;page-break-before:always}`)
	}
	if feats.hasSheetTabs {
		_, _ = bw.WriteString(`.oox-sheet-app{height:auto}.oox-sheet-panels{overflow:visible}.oox-sheet-tabs{display:none!important}.oox-sheet{display:block!important;padding:0;break-after:page;page-break-after:always}.oox-sheet:last-child{break-after:auto;page-break-after:auto}.oox-sheet-title{display:block;font-size:1.1em;margin:0 0 8px}`)
	}
	_, _ = bw.WriteString(`}</style></head><body>`)
	if showOutline {
		_, _ = bw.WriteString(`<button id="ooxToggle" class="oox-toggle" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.expandBtn))
		_, _ = bw.WriteString(`" aria-label="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.expandBtn))
		_, _ = bw.WriteString(`" aria-expanded="false" aria-controls="ooxSide">`)
		_, _ = bw.WriteString(htmlIconSide)
		_, _ = bw.WriteString(`</button><div id="ooxBackdrop" class="oox-backdrop"></div><div class="oox-shell"><aside id="ooxSide" class="oox-side"><div class="oox-side-hd"><span>`)
		_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
		_, _ = bw.WriteString(`</span><button id="ooxCollapse" class="oox-icon-btn" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
		_, _ = bw.WriteString(`" aria-label="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
		_, _ = bw.WriteString(`" aria-expanded="true" aria-controls="ooxSide">`)
		_, _ = bw.WriteString(htmlIconSide)
		_, _ = bw.WriteString(`</button></div><ul class="oox-ol-list">`)
		for _, node := range outlines {
			_, _ = bw.WriteString(`<li><a class="oox-ol-item" href="#`)
			_, _ = bw.WriteString(html.EscapeString(node.anchorID))
			_, _ = bw.WriteString(`"><span>`)
			_, _ = bw.WriteString(html.EscapeString(node.title))
			_, _ = bw.WriteString(`</span>`)
			if node.page >= 0 {
				_, _ = bw.WriteString(`<span class="oox-ol-pg">`)
				_, _ = bw.WriteString(strconv.Itoa(node.page + 1))
				_, _ = bw.WriteString(`</span>`)
			}
			_, _ = bw.WriteString(`</a></li>`)
		}
		_, _ = bw.WriteString(`</ul></aside>`)
	}
	_, _ = bw.WriteString(`<main class="oox-flow-wrap"><article class="oox-flow">`)
}

// htmlFlowWriteDocumentTailWithOpts 写出流式HTML5的按需目录折叠脚本、跨表跳转脚本与文档闭合标签
// 入参: bw 输出缓冲写入器, hasOutline 是否启用目录侧栏, hasSheetTabs 是否包含多工作表切换栏, hasSheetLinks 是否含多表内部跨表链接
func htmlFlowWriteDocumentTailWithOpts(bw *bufio.Writer, hasOutline, hasSheetTabs, hasSheetLinks bool) {
	_, _ = bw.WriteString(`</article></main>`)
	if hasOutline {
		_, _ = bw.WriteString(`</div><script>(function(){var b=document.getElementById('ooxToggle'),c=document.getElementById('ooxCollapse'),s=document.getElementById('ooxSide'),k=document.getElementById('ooxBackdrop'),links=Array.from(document.querySelectorAll('.oox-ol-item')),mq=window.matchMedia('(max-width:1040px)'),btnT=0;function hideBtn(force){if(!b)return;clearTimeout(btnT);if(!force&&((b.matches&&(b.matches(':hover')||b.matches(':focus-visible')))||(s&&s.classList.contains('open'))))return;b.classList.add('idle');}function wakeBtn(){if(!b)return;b.classList.remove('idle');clearTimeout(btnT);btnT=setTimeout(function(){hideBtn(false);},1200);}function sync(){if(!s)return;if(mq.matches){s.classList.remove('collapsed');if(k)k.classList.toggle('open',s.classList.contains('open'));}else{if(k)k.classList.remove('open');s.classList.remove('open');if(b)b.classList.toggle('show',s.classList.contains('collapsed'));}var vis=mq.matches?s.classList.contains('open'):!s.classList.contains('collapsed');s.inert=!vis;s.setAttribute('aria-hidden',vis?'false':'true');if(b)b.setAttribute('aria-expanded',vis?'true':'false');if(c)c.setAttribute('aria-expanded',vis?'true':'false');wakeBtn();}function toggle(f){if(!s)return;if(mq.matches){var v=typeof f==='boolean'?f:!s.classList.contains('open');s.classList.toggle('open',v);}else{var col=typeof f==='boolean'?!f:!s.classList.contains('collapsed');s.classList.toggle('collapsed',col);}sync();}if(b){b.onclick=function(){toggle(true);};b.addEventListener('mouseleave',wakeBtn);b.addEventListener('focus',wakeBtn);}if(c)c.onclick=function(){toggle(false);};if(k)k.onclick=function(){toggle(false);};links.forEach(function(a){a.addEventListener('click',function(){links.forEach(function(x){x.classList.remove('active');});a.classList.add('active');`)
		if hasSheetTabs {
			_, _ = bw.WriteString(`var href=a.getAttribute('href')||'';if(href.indexOf('#sheet-')===0){var idx=Number(href.slice(7))-1;var r=document.getElementById('ooxSheet'+idx);if(r)r.checked=true;}`)
		}
		_, _ = bw.WriteString(`if(mq.matches)toggle(false);});});document.addEventListener('pointermove',wakeBtn,{passive:true});document.addEventListener('pointerdown',wakeBtn,{passive:true});document.addEventListener('mouseleave',function(){hideBtn(false);});document.addEventListener('keydown',function(e){if(e.ctrlKey||e.metaKey||e.altKey)return;if(e.key==='Escape'&&s&&s.classList.contains('open')){var t=e.target;if(t&&(t.isContentEditable||(t.closest&&t.closest('input,textarea,select,[contenteditable="true"]'))))return;e.preventDefault();toggle(false);}});window.addEventListener('blur',function(){hideBtn(true);});window.addEventListener('scroll',wakeBtn,{passive:true});mq.addEventListener&&mq.addEventListener('change',sync);sync();})();</script>`)
	}
	if hasSheetTabs && hasSheetLinks {
		_, _ = bw.WriteString(`<script>(function(){document.addEventListener('click',function(e){var a=e.target&&e.target.closest?e.target.closest('a[data-sheet-target]'):null;if(!a)return;var idx=a.getAttribute('data-sheet-target');var r=document.getElementById('ooxSheet'+idx);if(r)r.checked=true;var href=a.getAttribute('href')||'';if(href.charAt(0)==='#'){var el=document.getElementById(href.slice(1));if(el)setTimeout(function(){el.scrollIntoView({block:'center',inline:'nearest'});},0);}});})();</script>`)
	}
	_, _ = bw.WriteString(`</body></html>`)
}

// htmlFlowWriteTable 将结构化表格块序列化为HTML5表格，严格跳过RowSpans或ColSpans为0的合并覆盖占位单元格
// 入参: bw 输出缓冲写入器, blk 结构化表格块
func htmlFlowWriteTable(bw *bufio.Writer, blk StructuredBlock) {
	_, _ = bw.WriteString(`<div class="oox-table-wrap"><table class="oox-table">`)
	if len(blk.Headers) > 0 {
		_, _ = bw.WriteString(`<thead><tr>`)
		for _, h := range blk.Headers {
			_, _ = bw.WriteString(`<th>`)
			_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(h), "\n", "<br>"))
			_, _ = bw.WriteString(`</th>`)
		}
		_, _ = bw.WriteString(`</tr></thead>`)
	}
	if len(blk.Rows) > 0 {
		_, _ = bw.WriteString(`<tbody>`)
		for rIdx, row := range blk.Rows {
			_, _ = bw.WriteString(`<tr>`)
			for cIdx, cell := range row {
				rs := 1
				cs := 1
				if rIdx < len(blk.RowSpans) && cIdx < len(blk.RowSpans[rIdx]) {
					if blk.RowSpans[rIdx][cIdx] == 0 {
						continue
					}
					if blk.RowSpans[rIdx][cIdx] > 1 {
						rs = min(blk.RowSpans[rIdx][cIdx], len(blk.Rows)-rIdx)
					}
				}
				if rIdx < len(blk.ColSpans) && cIdx < len(blk.ColSpans[rIdx]) {
					if blk.ColSpans[rIdx][cIdx] == 0 {
						continue
					}
					if blk.ColSpans[rIdx][cIdx] > 1 {
						cs = blk.ColSpans[rIdx][cIdx]
					}
				}
				_, _ = bw.WriteString(`<td`)
				if rs > 1 {
					_, _ = bw.WriteString(` rowspan="`)
					_, _ = bw.WriteString(strconv.Itoa(rs))
					_ = bw.WriteByte('"')
				}
				if cs > 1 {
					_, _ = bw.WriteString(` colspan="`)
					_, _ = bw.WriteString(strconv.Itoa(cs))
					_ = bw.WriteByte('"')
				}
				_ = bw.WriteByte('>')
				_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(cell), "\n", "<br>"))
				_, _ = bw.WriteString(`</td>`)
			}
			_, _ = bw.WriteString(`</tr>`)
		}
		_, _ = bw.WriteString(`</tbody>`)
	}
	_, _ = bw.WriteString(`</table></div>`)
}

// htmlFlowWriteNoteAside 将演讲者备注、批注、脚注或尾注序列化为语义aside块
// 入参: bw 输出缓冲写入器, author 可选作者名称, text 备注正文内容
func htmlFlowWriteNoteAside(bw *bufio.Writer, author, text string) {
	txt := strings.TrimSpace(text)
	if txt == "" {
		return
	}
	_, _ = bw.WriteString(`<aside class="oox-note">`)
	if a := strings.TrimSpace(author); a != "" {
		_, _ = bw.WriteString(`<strong>`)
		_, _ = bw.WriteString(html.EscapeString(a))
		_, _ = bw.WriteString(`: </strong>`)
	}
	_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
	_, _ = bw.WriteString(`</aside>`)
}

// htmlFlowWriteBlock 将单个StructuredBlock按其语义类型写入流式HTML主体并记录标题大纲锚点
// 入参: bw 输出缓冲写入器, listW 列表状态写入器, blk 结构化语义块, headingSeq 标题序号指针, outlines 大纲节点切片指针
func htmlFlowWriteBlock(bw *bufio.Writer, listW *htmlFlowListWriter, blk StructuredBlock, headingSeq *int, outlines *[]htmlFlowOutlineNode) {
	if blk.Type != "list" {
		listW.close()
	}
	switch blk.Type {
	case "heading":
		txt := strings.TrimSpace(blk.Text)
		if txt == "" {
			return
		}
		lvl := min(max(blk.Level, 1), 6)
		*headingSeq++
		hid := "h-" + strconv.Itoa(*headingSeq)
		*outlines = append(*outlines, htmlFlowOutlineNode{
			title:    txt,
			page:     max(blk.Page-1, 0),
			anchorID: hid,
		})
		_, _ = bw.WriteString(`<h`)
		_, _ = bw.WriteString(strconv.Itoa(lvl))
		_, _ = bw.WriteString(` id="`)
		_, _ = bw.WriteString(hid)
		_, _ = bw.WriteString(`">`)
		if href := sanitizeSVGLinkURI(blk.LinkURI); href != "" {
			htmlFlowWriteAnchor(bw, href, txt)
		} else {
			_, _ = bw.WriteString(html.EscapeString(txt))
		}
		_, _ = bw.WriteString(`</h`)
		_, _ = bw.WriteString(strconv.Itoa(lvl))
		_ = bw.WriteByte('>')
	case "list":
		txt := strings.TrimSpace(blk.Text)
		if txt == "" {
			return
		}
		tag := "ul"
		if li := strings.TrimSpace(blk.ListItem); li != "" {
			if r := rune(li[0]); unicode.IsDigit(r) {
				tag = "ol"
			}
		}
		lvl := max(blk.Level-1, 0)
		listW.beginItem(tag, lvl, "", 0, 1, "")
		if href := sanitizeSVGLinkURI(blk.LinkURI); href != "" {
			htmlFlowWriteAnchor(bw, href, txt)
		} else {
			_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
		}
	case "table":
		htmlFlowWriteTable(bw, blk)
	case "math":
		txt := strings.TrimSpace(blk.Text)
		if txt == "" {
			txt = strings.TrimSpace(blk.Formula)
		}
		if txt != "" {
			_, _ = bw.WriteString(`<div class="oox-math-block">`)
			_, _ = bw.WriteString(html.EscapeString(txt))
			_, _ = bw.WriteString(`</div>`)
		}
	case "header":
		if txt := strings.TrimSpace(blk.Text); txt != "" {
			_, _ = bw.WriteString(`<header class="oox-header">`)
			_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
			_, _ = bw.WriteString(`</header>`)
		}
	case "footer":
		if txt := strings.TrimSpace(blk.Text); txt != "" {
			_, _ = bw.WriteString(`<footer class="oox-footer">`)
			_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
			_, _ = bw.WriteString(`</footer>`)
		}
	case "notes", "comment", "footnote", "endnote":
		htmlFlowWriteNoteAside(bw, blk.Author, blk.Text)
	default:
		txt := strings.TrimSpace(blk.Text)
		if txt == "" {
			return
		}
		_, _ = bw.WriteString(`<p>`)
		if href := sanitizeSVGLinkURI(blk.LinkURI); href != "" {
			htmlFlowWriteAnchor(bw, href, txt)
		} else {
			_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
		}
		_, _ = bw.WriteString(`</p>`)
	}
}

// htmlFlowWriteAnchor 输出经过安全协议过滤的流式HTML超链接标签（绝不为页内#锚点附加target=_blank）
// 入参: bw 输出缓冲写入器, href 已过滤的安全链接地址, text 链接展示文本
func htmlFlowWriteAnchor(bw *bufio.Writer, href, text string) {
	safe := sanitizeSVGLinkURI(href)
	if safe == "" {
		_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(text), "\n", "<br>"))
		return
	}
	_, _ = bw.WriteString(`<a href="`)
	_, _ = bw.WriteString(html.EscapeString(safe))
	_ = bw.WriteByte('"')
	low := strings.ToLower(safe)
	if strings.HasPrefix(low, "http://") || strings.HasPrefix(low, "https://") {
		_, _ = bw.WriteString(` target="_blank" rel="noopener noreferrer"`)
	}
	_ = bw.WriteByte('>')
	_, _ = bw.WriteString(strings.ReplaceAll(html.EscapeString(text), "\n", "<br>"))
	_, _ = bw.WriteString(`</a>`)
}

// htmlFlowIsMetafileBytes 依据真实二进制魔数检测数据是否为EMF/WMF或Gzip压缩的EMZ/WMZ元文件
// 入参: data 原始图像字节切片
// 返回: bool 是否为受支持的元文件格式
func htmlFlowIsMetafileBytes(data []byte) bool {
	return probeMetafileFormat(data) != ""
}

// htmlFlowIsSVGBytes 依据实际XML/SVG字节特征判断载荷是否为矢量SVG文档（兼容前导BOM、XML声明、注释与DOCTYPE声明）
// 入参: data 原始字节切片
// 返回: bool 是否为SVG载荷
func htmlFlowIsSVGBytes(data []byte) bool {
	head := data
	if len(head) > 64<<10 {
		head = head[:64<<10]
	}
	s := bytes.TrimPrefix(head, []byte{0xEF, 0xBB, 0xBF})
	for {
		s = bytes.TrimLeft(s, " \t\r\n")
		if len(s) < 4 {
			return false
		}
		if bytes.HasPrefix(s, []byte("<!--")) {
			end := bytes.Index(s[4:], []byte("-->"))
			if end < 0 {
				return false
			}
			s = s[4+end+3:]
			continue
		}
		if bytes.HasPrefix(s, []byte("<?")) {
			end := bytes.Index(s[2:], []byte("?>"))
			if end < 0 {
				return false
			}
			s = s[2+end+2:]
			continue
		}
		if len(s) >= 9 && strings.EqualFold(string(s[:9]), "<!doctype") {
			pos := 9
			inBracket := false
			closed := false
			for pos < len(s) {
				ch := s[pos]
				if ch == '[' {
					inBracket = true
				} else if ch == ']' {
					inBracket = false
				} else if ch == '>' && !inBracket {
					s = s[pos+1:]
					closed = true
					break
				}
				pos++
			}
			if !closed {
				return false
			}
			continue
		}
		break
	}
	if len(s) < 4 || !strings.EqualFold(string(s[:4]), "<svg") {
		return false
	}
	if len(s) == 4 {
		return true
	}
	next := s[4]
	return next == ' ' || next == '\t' || next == '\r' || next == '\n' || next == '>' || next == '/' || next == ':'
}

// htmlFlowIsAVIFBytes 依据ISO BMFF ftyp品牌魔数判断载荷是否为AVIF图像
// 入参: data 原始字节切片
// 返回: bool 是否为AVIF载荷
func htmlFlowIsAVIFBytes(data []byte) bool {
	if len(data) < 12 || string(data[4:8]) != "ftyp" {
		return false
	}
	major := string(data[8:12])
	if major == "avif" || major == "avis" {
		return true
	}
	boxLen := int(binary.BigEndian.Uint32(data[0:4]))
	if boxLen < 16 || boxLen > len(data) {
		boxLen = len(data)
	}
	if boxLen > 128 {
		boxLen = 128
	}
	for off := 16; off+4 <= boxLen; off += 4 {
		brand := string(data[off : off+4])
		if brand == "avif" || brand == "avis" {
			return true
		}
	}
	return false
}

// htmlFlowSanitizeImageMIME 截去MIME参数并规范小写后按严格安全图像白名单校验
// 入参: mime 待校验MIME类型字符串
// 返回: string 命中的安全标准MIME类型，不合法或不在白名单时返回空串
func htmlFlowSanitizeImageMIME(mime string) string {
	if semi := strings.IndexByte(mime, ';'); semi >= 0 {
		mime = mime[:semi]
	}
	norm := strings.ToLower(strings.TrimSpace(mime))
	switch norm {
	case "image/png", "image/jpeg", "image/webp", "image/gif", "image/svg+xml", "image/bmp", "image/avif":
		return norm
	default:
		return ""
	}
}

// htmlBuildPPTXSlideIndexMaps 构建PPTX部件路径与原始物理页序到已加载Presentation.Slides下标的映射表
// 入参: pres 已加载的PPTX演示文稿模型
// 返回: map[string]int 规范化部件路径到Slides下标映射, map[int]int 原始物理页序到Slides下标映射
func htmlBuildPPTXSlideIndexMaps(pres *Presentation) (map[string]int, map[int]int) {
	if pres == nil || len(pres.Slides) == 0 {
		return nil, nil
	}
	partMap := make(map[string]int, len(pres.Slides))
	origMap := make(map[int]int, len(pres.Slides))
	for si, sl := range pres.Slides {
		if sl == nil {
			continue
		}
		if norm := normalizeOPCPartName(sl.srcPartPath); norm != "" {
			if _, exists := partMap[norm]; !exists {
				partMap[norm] = si
			}
		}
		origIdx := sl.origSlideIdx
		if !sl.hasOrigSlideIdx && origIdx == 0 {
			origIdx = si
		}
		if _, exists := origMap[origIdx]; !exists {
			origMap[origIdx] = si
		}
	}
	return partMap, origMap
}

// htmlResolvePPTXSlideIndex 将PageInfo中的物理幻灯片元数据解析为Presentation.Slides与SlideTimeline使用的0基下标
// 入参: pi 逻辑页元数据, pres 已加载的PPTX演示文稿模型, partMap 部件路径到Slides下标映射, origMap 原始物理页序到Slides下标映射
// 返回: int 对应的已加载Slides下标，无法匹配时返回-1
func htmlResolvePPTXSlideIndex(pi PageInfo, pres *Presentation, partMap map[string]int, origMap map[int]int) int {
	if pi.PartPath != "" && len(partMap) > 0 {
		if si, ok := partMap[normalizeOPCPartName(pi.PartPath)]; ok {
			return si
		}
	}
	if pi.SlideIndex >= 0 && len(origMap) > 0 {
		if si, ok := origMap[pi.SlideIndex]; ok {
			return si
		}
	}
	if pi.SlideIndex >= 0 && (pres == nil || pi.SlideIndex < len(pres.Slides)) {
		return pi.SlideIndex
	}
	if pi.PageIndex >= 0 && (pres == nil || pi.PageIndex < len(pres.Slides)) {
		return pi.PageIndex
	}
	return -1
}

// htmlFlowMetafileTargetSize 从EMF/WMF/EMZ/WMZ头部探头或已知宽高提取真实pt尺寸，避免整包解压与64MiB硬限阻断
// 入参: data 元文件原始或压缩字节, hintW 已知像素宽, hintH 已知像素高
// 返回: float64 真实目标宽(pt), float64 真实目标高(pt)
func htmlFlowMetafileTargetSize(data []byte, hintW, hintH int) (float64, float64) {
	if w, h, ok := metafileNaturalSizePt(data); ok && isFiniteFloat(w) && isFiniteFloat(h) && w > 0 && h > 0 {
		return math.Max(w, 1), math.Max(h, 1)
	}
	if hintW > 0 && hintH > 0 {
		w := float64(hintW) * 72.0 / 96.0
		h := float64(hintH) * 72.0 / 96.0
		if isFiniteFloat(w) && isFiniteFloat(h) && w > 0 && h > 0 {
			return math.Max(w, 1), math.Max(h, 1)
		}
	}
	return 480, 360
}

// htmlNormalizeRenderLimitPair 将渲染资源上限规范化为像素与内存双缓存键（全0表示默认，负值或另一侧显式配置下的0规范为-1）
// 入参: limits 可选渲染资源上限
// 返回: int64 规范化像素限额键, int64 规范化内存限额键
func htmlNormalizeRenderLimitPair(limits *gfxgo.Limits) (int64, int64) {
	if limits == nil || (limits.MaxPixels == 0 && limits.MaxMemoryBytes == 0) {
		return 0, 0
	}
	limPx := int64(-1)
	if limits.MaxPixels > 0 {
		limPx = limits.MaxPixels
	}
	limMem := int64(-1)
	if limits.MaxMemoryBytes > 0 {
		limMem = limits.MaxMemoryBytes
	}
	return limPx, limMem
}

// htmlFlowResolveBrowserImageWithDPI 按指定FallbackDPI与完整像素/内存限额将图像转换为浏览器可直接显示的MIME与字节，不负缓存失败结果
// 入参: ctx 取消上下文, img 流式图像条目指针, fallbackDPI 可选目标光栅DPI（<=0采用默认144）, fonts 字体目录, pngEnc PNG编码器, imgCache 图像解码缓存
// 返回: string 浏览器兼容MIME类型, []byte 对应编码字节, error 取消或编码错误
func htmlFlowResolveBrowserImageWithDPI(ctx context.Context, img *htmlFlowImage, fallbackDPI float64, fonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache) (string, []byte, error) {
	if img == nil || len(img.data) == 0 {
		return "", nil, nil
	}
	if err := ctx.Err(); err != nil {
		return "", nil, err
	}
	effDPI := fallbackDPI
	if !isFiniteFloat(effDPI) || effDPI <= 0 {
		effDPI = 144.0
	}
	limPx, limMem := htmlNormalizeRenderLimitPair(htmlRenderLimitsFromContext(ctx))
	img.mu.Lock()
	if img.encoded && math.Abs(img.dispDPI-effDPI) < 1e-3 && img.dispLimPx == limPx && img.dispLimMem == limMem {
		mime, data := img.dispMIME, img.dispData
		img.mu.Unlock()
		return mime, data, nil
	}
	img.mu.Unlock()
	mime, payload, err := htmlFlowEncodeBrowserPayloadWithDPI(ctx, img.data, img.format, img.width, img.height, effDPI, fonts, pngEnc, imgCache)
	if err != nil {
		return "", nil, err
	}
	if mime == "" || len(payload) == 0 {
		return "", nil, nil
	}
	img.mu.Lock()
	img.dispMIME = mime
	img.dispData = payload
	img.dispDPI = effDPI
	img.dispLimPx = limPx
	img.dispLimMem = limMem
	img.encoded = true
	outMIME, outData := img.dispMIME, img.dispData
	img.mu.Unlock()
	return outMIME, outData, nil
}

// htmlFlowEncodeBrowserPayloadWithDPI 按真实尺寸、调用方FallbackDPI与安全总像素预算将原始图像或EMF/WMF元文件转换为浏览器原生可渲染的MIME与载荷
// 入参: ctx 取消上下文, data 原始图像字节, format 提示格式名, hintW 提示宽, hintH 提示高, fallbackDPI 可选目标光栅DPI, fonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存
// 返回: string 真实MIME类型, []byte 对应字节, error 取消或编码错误
func htmlFlowEncodeBrowserPayloadWithDPI(ctx context.Context, data []byte, format string, hintW, hintH int, fallbackDPI float64, fonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache) (string, []byte, error) {
	if len(data) == 0 {
		return "", nil, nil
	}
	if err := ctx.Err(); err != nil {
		return "", nil, err
	}
	limits := htmlRenderLimitsFromContext(ctx)
	warn := htmlWarningFromContext(ctx, fonts)
	_, maxMem := extractBaseImageLimits(limits)
	det := strings.ToLower(strings.TrimSpace(baseimg.DetectWithLimits(data, maxMem)))
	switch det {
	case "png":
		return htmlFlowSanitizeImageMIME("image/png"), data, nil
	case "jpeg", "jpg":
		return htmlFlowSanitizeImageMIME("image/jpeg"), data, nil
	case "gif":
		return htmlFlowSanitizeImageMIME("image/gif"), data, nil
	case "webp":
		return htmlFlowSanitizeImageMIME("image/webp"), data, nil
	case "svg":
		return htmlFlowSanitizeImageMIME("image/svg+xml"), data, nil
	}
	if htmlFlowIsSVGBytes(data) {
		return htmlFlowSanitizeImageMIME("image/svg+xml"), data, nil
	}
	if htmlFlowIsAVIFBytes(data) {
		return htmlFlowSanitizeImageMIME("image/avif"), data, nil
	}
	enc := pngEnc
	if enc == nil {
		enc = gfxgo.NewPNGEncoder()
	}
	fmtLow := strings.ToLower(strings.TrimSpace(format))
	if fmtLow == "emf" || fmtLow == "wmf" || fmtLow == "emz" || fmtLow == "wmz" || htmlFlowIsMetafileBytes(data) {
		wPt, hPt := htmlFlowMetafileTargetSize(data, hintW, hintH)
		elems, ok := parseMetafileToSceneElementsWithLimits(data, wPt, hPt, fonts, limits, warn)
		if !ok || len(elems) == 0 {
			if warn != nil {
				warn(Diagnostic{Stage: "html", Code: "metafileDecodeFailed", Message: "failed to decode embedded metafile"})
			}
			return "", nil, nil
		}
		if err := ctx.Err(); err != nil {
			return "", nil, err
		}
		dpi := fallbackDPI
		if !isFiniteFloat(dpi) || dpi <= 0 {
			dpi = 144.0
		}
		if limPx, hasLim := resolveRenderPixelLimit(limits, renderMaxDecodePixels); hasLim {
			scale := dpi / 72.0
			maxPixels := float64(limPx)
			if area := (wPt * scale) * (hPt * scale); !isFiniteFloat(area) || area > maxPixels {
				if area > 0 && isFiniteFloat(area) {
					dpi *= math.Sqrt(maxPixels / area)
				} else {
					dpi = 144.0
				}
			}
		}
		if !isFiniteFloat(dpi) || dpi <= 0 {
			dpi = 72.0
		}
		tr := gfxgo.Transparent
		tmpScene := &PageScene{Width: wPt, Height: hPt, Background: gfxgo.Transparent, Elements: elems}
		ic := imgCache
		if ic == nil {
			ic = newRenderImageCache()
		}
		rgba, rerr := renderSceneToRGBACore(ctx, tmpScene, RenderOptions{DPI: dpi, Background: &tr, Limits: limits}, fonts, warn, ic)
		if rerr != nil {
			if isContextCancelErr(rerr, ctx) {
				return "", nil, contextCancelErr(rerr, ctx)
			}
			if errors.Is(rerr, ErrLimitExceeded) || errors.Is(rerr, gfxgo.ErrLimit) {
				return "", nil, rerr
			}
			if warn != nil {
				warn(Diagnostic{Stage: "html", Code: "metafileDecodeFailed", Message: rerr.Error()})
			}
			return "", nil, nil
		}
		if rgba == nil {
			if warn != nil {
				warn(Diagnostic{Stage: "html", Code: "metafileDecodeFailed", Message: "failed to rasterize embedded metafile"})
			}
			return "", nil, nil
		}
		var pngBuf bytes.Buffer
		if err := enc.EncodeContext(ctx, &pngBuf, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
			if isContextCancelErr(err, ctx) {
				return "", nil, contextCancelErr(err, ctx)
			}
			if errors.Is(err, ErrLimitExceeded) || errors.Is(err, gfxgo.ErrLimit) {
				return "", nil, err
			}
			if warn != nil {
				warn(Diagnostic{Stage: "html", Code: "imageEncodeFailed", Message: err.Error()})
			}
			return "", nil, nil
		}
		return htmlFlowSanitizeImageMIME("image/png"), pngBuf.Bytes(), nil
	}
	var bm *cachedBitmap
	var derr error
	if imgCache != nil {
		bm, _, derr = imgCache.loadBitmapWithSumLimits(ctx, data, limits)
	} else {
		bm, derr = decodeBitmapDirectWithLimits(ctx, data, limits)
	}
	if derr != nil {
		if isContextCancelErr(derr, ctx) {
			return "", nil, contextCancelErr(derr, ctx)
		}
		if errors.Is(derr, ErrLimitExceeded) || errors.Is(derr, gfxgo.ErrLimit) {
			return "", nil, derr
		}
		if det == "bmp" {
			return htmlFlowSanitizeImageMIME("image/bmp"), data, nil
		}
		if warn != nil {
			warn(Diagnostic{Stage: "html", Code: "imageDecodeFailed", Message: derr.Error()})
		}
		return "", nil, nil
	}
	if bm == nil {
		if det == "bmp" {
			return htmlFlowSanitizeImageMIME("image/bmp"), data, nil
		}
		if warn != nil {
			warn(Diagnostic{Stage: "html", Code: "imageDecodeFailed", Message: "failed to decode embedded image"})
		}
		return "", nil, nil
	}
	rgba := bm.ensureRGBA()
	if rgba == nil {
		if det == "bmp" {
			return htmlFlowSanitizeImageMIME("image/bmp"), data, nil
		}
		if warn != nil {
			warn(Diagnostic{Stage: "html", Code: "imageDecodeFailed", Message: "failed to convert decoded image to RGBA"})
		}
		return "", nil, nil
	}
	var pngBuf bytes.Buffer
	if err := enc.EncodeContext(ctx, &pngBuf, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
		if isContextCancelErr(err, ctx) {
			return "", nil, contextCancelErr(err, ctx)
		}
		if errors.Is(err, ErrLimitExceeded) || errors.Is(err, gfxgo.ErrLimit) {
			return "", nil, err
		}
		if warn != nil {
			warn(Diagnostic{Stage: "html", Code: "imageEncodeFailed", Message: err.Error()})
		}
		return "", nil, nil
	}
	return htmlFlowSanitizeImageMIME("image/png"), pngBuf.Bytes(), nil
}

// htmlFlowWriteFigure 将单张浏览器兼容图像经严格MIME白名单、内部路径清洗与属性转义流式Base64输出为HTML5 figure标签
// 入参: bw 输出缓冲写入器, mime 真实图像MIME类型, data 对应字节, alt 替代文本
func htmlFlowWriteFigure(bw *bufio.Writer, mime string, data []byte, alt string) {
	safeMIME := htmlFlowSanitizeImageMIME(mime)
	if safeMIME == "" || len(data) == 0 {
		return
	}
	cleanAlt := htmlCleanAltText(alt)
	_, _ = bw.WriteString(`<figure class="oox-fig"><img src="data:`)
	_, _ = bw.WriteString(safeMIME)
	_, _ = bw.WriteString(`;base64,`)
	htmlWriteBase64Stream(bw, data)
	_, _ = bw.WriteString(`" alt="`)
	_, _ = bw.WriteString(html.EscapeString(cleanAlt))
	_, _ = bw.WriteString(`"></figure>`)
}

// htmlFlowWriteInlineImg 流式Base64输出行内img标签并可选附带尺寸约束样式
// 入参: bw 输出缓冲写入器, mime 真实图像MIME类型, data 图像字节, alt 替代文本, wPt 可选宽pt, hPt 可选高pt
func htmlFlowWriteInlineImg(bw *bufio.Writer, mime string, data []byte, alt string, wPt, hPt float64) {
	safeMIME := htmlFlowSanitizeImageMIME(mime)
	if safeMIME == "" || len(data) == 0 {
		return
	}
	cleanAlt := htmlCleanAltText(alt)
	_, _ = bw.WriteString(`<img class="oox-inline-img" src="data:`)
	_, _ = bw.WriteString(safeMIME)
	_, _ = bw.WriteString(`;base64,`)
	htmlWriteBase64Stream(bw, data)
	_, _ = bw.WriteString(`" alt="`)
	_, _ = bw.WriteString(html.EscapeString(cleanAlt))
	_ = bw.WriteByte('"')
	if wPt > 0 && isFiniteFloat(wPt) {
		_, _ = bw.WriteString(` style="width:`)
		_, _ = bw.WriteString(htmlFormatPt(wPt))
		_, _ = bw.WriteString(`pt`)
		if hPt > 0 && isFiniteFloat(hPt) {
			_, _ = bw.WriteString(`;height:auto`)
		}
		_ = bw.WriteByte('"')
	}
	_ = bw.WriteByte('>')
}

// htmlFlowCollectOPCPartGraph 从指定OPC源部件出发沿自有子部件关系BFS收集关联部件路径集合，避免跨页或穿透母版/工作簿共享关系
// 入参: pkg 只读OPC容器包, rootPart 起始部件路径, isNotes 是否按备注页边界遍历
// 返回: map[string]bool 规范化后的归属部件路径集合
func htmlFlowCollectOPCPartGraph(pkg *opcPackage, rootPart string, isNotes bool) map[string]bool {
	out := make(map[string]bool)
	normRoot := normalizeOPCPartName(rootPart)
	if normRoot == "" {
		return out
	}
	out[normRoot] = true
	if pkg == nil {
		return out
	}
	queue := []string{normRoot}
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		rels, err := pkg.partRelsList(cur)
		if err != nil {
			continue
		}
		for _, rel := range rels {
			if strings.EqualFold(rel.TargetMode, "External") {
				continue
			}
			lowType := strings.ToLower(rel.Type)
			if strings.HasSuffix(lowType, "/slidelayout") || strings.HasSuffix(lowType, "/slidemaster") || strings.HasSuffix(lowType, "/notesmaster") || strings.HasSuffix(lowType, "/handoutmaster") || strings.HasSuffix(lowType, "/theme") || strings.HasSuffix(lowType, "/themeoverride") || strings.HasSuffix(lowType, "/officedocument") || strings.HasSuffix(lowType, "/worksheet") || strings.HasSuffix(lowType, "/chartsheet") {
				continue
			}
			if strings.HasSuffix(lowType, "/slide") {
				continue
			}
			if !isNotes && strings.HasSuffix(lowType, "/notesslide") {
				continue
			}
			if strings.HasSuffix(lowType, "/image") || strings.Contains(lowType, "/thumbnail") {
				continue
			}
			target := normalizeOPCPartName(pkg.resolveTarget(cur, rel.Target))
			if target == "" || out[target] {
				continue
			}
			out[target] = true
			queue = append(queue, target)
		}
	}
	return out
}

// htmlFlowNormText 将文本折叠空白并转为小写用于DOCX块与页文本的稳健顺序匹配
// 入参: s 原始文本字符串
// 返回: string 空白折叠后的规范化文本
func htmlFlowNormText(s string) string {
	var sb strings.Builder
	sb.Grow(len(s))
	inSpace := true
	for _, r := range s {
		if unicode.IsSpace(r) || r == '\u00A0' || r == '\u200B' || r == '\uFEFF' {
			if !inSpace {
				sb.WriteByte(' ')
				inSpace = true
			}
			continue
		}
		sb.WriteRune(unicode.ToLower(r))
		inSpace = false
	}
	return strings.TrimSpace(sb.String())
}

// htmlFlowCompactText 去除文本全部空白字符用于拆字排版页面的次级子串匹配
// 入参: s 规范化或原始文本
// 返回: string 无空白紧凑小写文本
func htmlFlowCompactText(s string) string {
	var sb strings.Builder
	sb.Grow(len(s))
	for _, r := range s {
		if unicode.IsSpace(r) || r == '\u00A0' || r == '\u200B' || r == '\uFEFF' {
			continue
		}
		sb.WriteRune(unicode.ToLower(r))
	}
	return sb.String()
}

// htmlFlowBuildAnchorNeedle 提取语义块用于页面子串匹配的高辨识度前缀锚点
// 入参: norm 规范化后的文本, maxRunes 最大锚点字符数
// 返回: string 锚点子串
func htmlFlowBuildAnchorNeedle(norm string, maxRunes int) string {
	if norm == "" || maxRunes <= 0 {
		return norm
	}
	cnt := 0
	for i := range norm {
		if cnt >= maxRunes {
			return strings.TrimSpace(norm[:i])
		}
		cnt++
	}
	return norm
}

// htmlBorderToCSS 将SceneStroke转换为CSS边框声明文本
// 入参: st 场景描边规格
// 返回: string CSS边框值（如"1pt solid #000000"），无可见边框返回空串
func htmlBorderToCSS(st *SceneStroke) string {
	if st == nil || st.Paint.Kind == ScenePaintNone {
		return ""
	}
	w := st.Width
	if !isFiniteFloat(w) || w <= 0 {
		w = 0.75
	}
	style := "solid"
	if st.Compound == "dbl" {
		style = "double"
		if w < 1.5 {
			w = 2.25
		}
	} else if len(st.Dash) > 0 {
		if st.Dash[0] <= w*1.6 {
			style = "dotted"
		} else {
			style = "dashed"
		}
	}
	col := "#d1d5db"
	if st.Paint.Kind == ScenePaintSolid {
		col = svgHexColor(st.Paint.Color)
	}
	return htmlFormatPt(w) + "pt " + style + " " + col
}

// htmlCellBorderToCSS 将Excel CellBorder转换为CSS边框声明文本
// 入参: b 单元格边框指针
// 返回: string CSS边框值，无可见边框返回空串
func htmlCellBorderToCSS(b *CellBorder) string {
	if b == nil || b.Style == "" || strings.EqualFold(b.Style, "none") {
		return ""
	}
	w := "1px"
	style := "solid"
	switch strings.ToLower(strings.TrimSpace(b.Style)) {
	case "hair", "thin":
		w = "1px"
	case "medium":
		w = "2px"
	case "thick":
		w = "3px"
	case "double":
		w = "3px"
		style = "double"
	case "dotted":
		style = "dotted"
	case "dashed", "dashdot", "dashdotdot", "mediumdashed", "mediumdashdot", "mediumdashdotdot", "slantdashdot":
		style = "dashed"
		if strings.HasPrefix(strings.ToLower(b.Style), "medium") {
			w = "2px"
		}
	}
	col := "#1f2329"
	if b.Color != nil && b.Color.A > 0 {
		col = svgHexColor(*b.Color)
	}
	return w + " " + style + " " + col
}

// htmlListStyleFromWordFormat 将WordprocessingML编号格式名映射为HTML列表标签与CSS list-style-type
// 入参: format OOXML w:numFmt名称
// 返回: string 列表标签("ul"或"ol"), string CSS list-style-type值
func htmlListStyleFromWordFormat(format string) (string, string) {
	switch strings.TrimSpace(format) {
	case "bullet", "none":
		return "ul", ""
	case "decimal", "decimalZero", "decimalEnclosedCircle", "decimalEnclosedFullstop":
		return "ol", "decimal"
	case "lowerRoman":
		return "ol", "lower-roman"
	case "upperRoman":
		return "ol", "upper-roman"
	case "lowerLetter":
		return "ol", "lower-alpha"
	case "upperLetter":
		return "ol", "upper-alpha"
	case "chineseCounting", "chineseCountingThousand", "ideographTraditional", "japaneseCounting", "ideographDigital":
		return "ol", "cjk-ideographic"
	case "simpChineseFormal", "tradChineseFormal", "chineseLegalSimplified":
		return "ol", "simp-chinese-formal"
	case "lowerGreek":
		return "ol", "lower-greek"
	default:
		if format == "" {
			return "", ""
		}
		return "ol", "decimal"
	}
}

// htmlListStyleFromPPTXBullet 将PPTX项目符号或自动编号类型映射为HTML列表标签与CSS list-style-type
// 入参: autoType BulletAutoType值, bullet 普通项目符号文本
// 返回: string 列表标签("ul"或"ol"), string CSS list-style-type值
func htmlListStyleFromPPTXBullet(autoType, bullet string) (string, string) {
	at := strings.ToLower(strings.TrimSpace(autoType))
	if at != "" {
		switch {
		case strings.Contains(at, "romanlc"):
			return "ol", "lower-roman"
		case strings.Contains(at, "romanuc"):
			return "ol", "upper-roman"
		case strings.Contains(at, "alphalc"):
			return "ol", "lower-alpha"
		case strings.Contains(at, "alphauc"):
			return "ol", "upper-alpha"
		case strings.Contains(at, "ea1chs") || strings.Contains(at, "ea2chs") || strings.Contains(at, "ea1cht"):
			return "ol", "cjk-ideographic"
		default:
			return "ol", "decimal"
		}
	}
	b := strings.TrimSpace(bullet)
	if b != "" {
		if r := rune(b[0]); unicode.IsDigit(r) {
			return "ol", "decimal"
		}
	}
	return "ul", ""
}

// htmlParagraphAlignCSS 将OOXML段落水平对齐名映射为合法CSS text-align值（默认left不输出）
// 入参: align 源对齐字符串
// 返回: string CSS text-align值，无需显式输出时返回空串
func htmlParagraphAlignCSS(align string) string {
	switch strings.ToLower(strings.TrimSpace(align)) {
	case "center", "ctr":
		return "center"
	case "right", "end", "r":
		return "right"
	case "both", "justify", "just", "distribute", "dist":
		return "justify"
	default:
		return ""
	}
}

// htmlVAlignCSS 将OOXML单元格垂直对齐名映射为合法CSS vertical-align值
// 入参: va 源垂直对齐字符串
// 返回: string CSS vertical-align值
func htmlVAlignCSS(va string) string {
	switch strings.ToLower(strings.TrimSpace(va)) {
	case "top", "t":
		return "top"
	case "bottom", "b":
		return "bottom"
	case "center", "ctr", "middle":
		return "middle"
	default:
		return ""
	}
}

// htmlWriteSceneTableHTML 将PageScene中的结构化SceneTable输出为高保真语义HTML表格
// 入参: dst 目标缓冲, tbl 页面语义表格
func htmlWriteSceneTableHTML(dst *bytes.Buffer, tbl SceneTable) {
	if tbl.Rows <= 0 || tbl.Cols <= 0 || len(tbl.Cells) == 0 {
		return
	}
	grid := make([][]*SceneTableCell, tbl.Rows)
	covered := make([][]bool, tbl.Rows)
	for r := 0; r < tbl.Rows; r++ {
		grid[r] = make([]*SceneTableCell, tbl.Cols)
		covered[r] = make([]bool, tbl.Cols)
	}
	for i := range tbl.Cells {
		c := &tbl.Cells[i]
		if c.Row < 0 || c.Row >= tbl.Rows || c.Col < 0 || c.Col >= tbl.Cols {
			continue
		}
		grid[c.Row][c.Col] = c
		rs := max(c.RowSpan, 1)
		cs := max(c.ColSpan, 1)
		for rr := c.Row; rr < min(c.Row+rs, tbl.Rows); rr++ {
			for cc := c.Col; cc < min(c.Col+cs, tbl.Cols); cc++ {
				if rr != c.Row || cc != c.Col {
					covered[rr][cc] = true
				}
			}
		}
	}
	dst.WriteString(`<div class="oox-table-wrap"><table class="oox-table">`)
	if len(tbl.ColWidths) > 0 {
		totalW := 0.0
		for _, cw := range tbl.ColWidths {
			if cw > 0 && isFiniteFloat(cw) {
				totalW += cw
			}
		}
		if isFiniteFloat(totalW) && totalW > 0 {
			dst.WriteString(`<colgroup>`)
			for _, cw := range tbl.ColWidths {
				pct := (cw / totalW) * 100.0
				if cw > 0 && isFiniteFloat(cw) && isFiniteFloat(pct) && pct > 0 {
					fmt.Fprintf(dst, `<col style="width:%.2f%%">`, pct)
				} else {
					dst.WriteString(`<col>`)
				}
			}
			dst.WriteString(`</colgroup>`)
		}
	}
	headerRows := 0
	for r := 0; r < tbl.Rows; r++ {
		rowAllHdr := false
		for c := 0; c < tbl.Cols; c++ {
			if cell := grid[r][c]; cell != nil && cell.IsHeader {
				rowAllHdr = true
				break
			}
		}
		if rowAllHdr && r == headerRows {
			headerRows++
		} else {
			break
		}
	}
	headerCrossesBody := false
	if headerRows > 0 && headerRows < tbl.Rows {
		for r := 0; r < headerRows && !headerCrossesBody; r++ {
			for c := 0; c < tbl.Cols; c++ {
				if covered[r][c] {
					continue
				}
				if cell := grid[r][c]; cell != nil {
					rs := min(max(cell.RowSpan, 1), tbl.Rows-r)
					if r+rs > headerRows {
						headerCrossesBody = true
						break
					}
				}
			}
		}
	}
	emitRow := func(r int, asHeader bool) {
		dst.WriteString(`<tr>`)
		tag := "td"
		if asHeader {
			tag = "th"
		}
		for c := 0; c < tbl.Cols; c++ {
			if covered[r][c] {
				continue
			}
			cell := grid[r][c]
			dst.WriteByte('<')
			dst.WriteString(tag)
			if cell != nil {
				rs := max(cell.RowSpan, 1)
				cs := max(cell.ColSpan, 1)
				if rs > 1 {
					dst.WriteString(` rowspan="`)
					dst.WriteString(strconv.Itoa(min(rs, tbl.Rows-r)))
					dst.WriteByte('"')
				}
				if cs > 1 {
					dst.WriteString(` colspan="`)
					dst.WriteString(strconv.Itoa(min(cs, tbl.Cols-c)))
					dst.WriteByte('"')
				}
				var st strings.Builder
				if al := htmlParagraphAlignCSS(cell.Align); al != "" {
					st.WriteString("text-align:")
					st.WriteString(al)
					st.WriteByte(';')
				}
				if va := htmlVAlignCSS(cell.VerticalAlign); va != "" {
					st.WriteString("vertical-align:")
					st.WriteString(va)
					st.WriteByte(';')
				}
				if cell.Background != nil && cell.Background.A > 0 {
					st.WriteString("background-color:")
					st.WriteString(svgHexColor(*cell.Background))
					st.WriteByte(';')
				}
				sideNames := [4]string{"border-top", "border-right", "border-bottom", "border-left"}
				for si := 0; si < 4; si++ {
					if bc := htmlBorderToCSS(cell.Borders[si]); bc != "" {
						st.WriteString(sideNames[si])
						st.WriteByte(':')
						st.WriteString(bc)
						st.WriteByte(';')
					}
				}
				if st.Len() > 0 {
					dst.WriteString(` style="`)
					dst.WriteString(st.String())
					dst.WriteByte('"')
				}
			}
			dst.WriteByte('>')
			if cell != nil && cell.Text != "" {
				dst.WriteString(strings.ReplaceAll(html.EscapeString(strings.TrimSpace(cell.Text)), "\n", "<br>"))
			}
			dst.WriteString(`</`)
			dst.WriteString(tag)
			dst.WriteByte('>')
		}
		dst.WriteString(`</tr>`)
	}
	if headerCrossesBody {
		dst.WriteString(`<tbody>`)
		for r := 0; r < tbl.Rows; r++ {
			emitRow(r, r < headerRows)
		}
		dst.WriteString(`</tbody>`)
	} else {
		if headerRows > 0 {
			dst.WriteString(`<thead>`)
			for r := 0; r < headerRows; r++ {
				emitRow(r, true)
			}
			dst.WriteString(`</thead>`)
		}
		if headerRows < tbl.Rows {
			dst.WriteString(`<tbody>`)
			for r := headerRows; r < tbl.Rows; r++ {
				emitRow(r, false)
			}
			dst.WriteString(`</tbody>`)
		}
	}
	dst.WriteString(`</table></div>`)
}

// htmlWriteScenesFlowCore 将纯内存PageScene切片高保真导出为响应式流式语义HTML5，复用Tables/Links、字号聚类推断标题与带变换裁剪栈的矢量路径聚类内联SVG
// 入参: ctx 取消上下文, scenes 页面场景切片, meta 可选逐页元数据, outlines 可选大纲树, pageRemap 可选原始页码到新页码重映射表, w 目标输出流, opts HTML导出选项, fonts 字体目录, enc PNG编码器, imgCache 图像缓存
// 返回: error 导出或取消错误
func htmlWriteScenesFlowCore(ctx context.Context, scenes []*PageScene, meta []HTMLSlideMeta, outlines []OutlineItem, pageRemap map[int]int, w io.Writer, opts HTMLOptions, fonts *fontCatalog, enc *gfxgo.PNGEncoder, imgCache *renderImageCache) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	lang := htmlEffectiveLang(opts)
	l10n := htmlStringsForLang(lang)
	gen := strings.TrimSpace(opts.Generator)
	if gen == "" {
		gen = htmlDefaultGenerator
	}
	title := strings.TrimSpace(opts.Title)
	if title == "" {
		title = l10n.docTitle
	}
	var bodyBuf bytes.Buffer
	bodyW := bufio.NewWriter(&bodyBuf)
	var flowOutlines []htmlFlowOutlineNode
	feats := htmlFlowFeatures{
		embeddedFonts: fonts,
	}
	headingSeq := 0
	vecSeq := 0
	for i, sc := range scenes {
		if err := ctx.Err(); err != nil {
			return err
		}
		if sc == nil {
			continue
		}
		anchorID := "page-" + strconv.Itoa(i+1)
		_, _ = bodyW.WriteString(`<div id="`)
		_, _ = bodyW.WriteString(anchorID)
		_, _ = bodyW.WriteString(`" class="oox-page-anchor"></div>`)
		pTitle := ""
		if i < len(meta) {
			pTitle = strings.TrimSpace(meta[i].Title)
		}
		if pTitle != "" {
			headingSeq++
			hid := "h-" + strconv.Itoa(headingSeq)
			flowOutlines = append(flowOutlines, htmlFlowOutlineNode{title: pTitle, page: i, anchorID: hid})
			_, _ = bodyW.WriteString(`<h2 id="`)
			_, _ = bodyW.WriteString(hid)
			_, _ = bodyW.WriteString(`">`)
			_, _ = bodyW.WriteString(html.EscapeString(pTitle))
			_, _ = bodyW.WriteString(`</h2>`)
		}
		var items []htmlSceneFlowItem
		seq := 0
		for _, tbl := range sc.Tables {
			if tbl.Rows <= 0 || tbl.Cols <= 0 || len(tbl.Cells) == 0 {
				continue
			}
			var tb bytes.Buffer
			htmlWriteSceneTableHTML(&tb, tbl)
			if tb.Len() > 0 {
				feats.hasTable = true
				seq++
				items = append(items, htmlSceneFlowItem{y: tbl.Bounds.Min.Y, x: tbl.Bounds.Min.X, order: seq, htmlBody: tb.String()})
			}
		}
		inAnyTable := func(r gfxgo.Rect) bool {
			if r.Empty() {
				return false
			}
			cx, cy := (r.Min.X+r.Max.X)*0.5, (r.Min.Y+r.Max.Y)*0.5
			for _, tbl := range sc.Tables {
				if !tbl.Bounds.Empty() && cx >= tbl.Bounds.Min.X-1 && cx <= tbl.Bounds.Max.X+1 && cy >= tbl.Bounds.Min.Y-1 && cy <= tbl.Bounds.Max.Y+1 {
					return true
				}
			}
			return false
		}
		findLinkForRect := func(r gfxgo.Rect) string {
			for _, lk := range sc.Links {
				if !htmlRectsOverlap(r, lk.Bounds) {
					continue
				}
				if htmlSceneLinkIsInternalJump(lk) {
					target := lk.TargetPage
					if pageRemap != nil {
						mapped, ok := pageRemap[target]
						if !ok {
							continue
						}
						target = mapped
					}
					return "#page-" + strconv.Itoa(target+1)
				}
				if safe := sanitizeSVGLinkURI(lk.URI); safe != "" {
					return safe
				}
			}
			return ""
		}
		if pt := sc.ExtractPageText(); pt != nil && len(pt.Runs) > 0 {
			type textLine struct {
				y       float64
				x       float64
				maxFont float64
				allBold bool
				runs    []PageTextRun
			}
			sizeChars := make(map[int]int)
			var lines []textLine
			for _, run := range pt.Runs {
				if strings.TrimSpace(run.Text) == "" || inAnyTable(run.Bounds) {
					continue
				}
				if run.FontSize > 0 && isFiniteFloat(run.FontSize) {
					k := int(math.Round(run.FontSize * 2))
					sizeChars[k] += utf8.RuneCountInString(strings.TrimSpace(run.Text))
				}
				placed := false
				for li := len(lines) - 1; li >= 0; li-- {
					tol := math.Max(lines[li].maxFont*0.55, 4.0)
					if math.Abs(lines[li].y-run.Bounds.Min.Y) <= tol {
						lines[li].runs = append(lines[li].runs, run)
						if run.FontSize > lines[li].maxFont {
							lines[li].maxFont = run.FontSize
						}
						if !run.Bold {
							lines[li].allBold = false
						}
						placed = true
						break
					}
				}
				if !placed {
					lines = append(lines, textLine{
						y:       run.Bounds.Min.Y,
						x:       run.Bounds.Min.X,
						maxFont: run.FontSize,
						allBold: run.Bold,
						runs:    []PageTextRun{run},
					})
				}
			}
			baseSize := 12.0
			bestCount := -1
			bestKey := 0
			for k, cnt := range sizeChars {
				if cnt > bestCount || (cnt == bestCount && (bestKey == 0 || k < bestKey)) {
					bestCount = cnt
					bestKey = k
				}
			}
			if bestKey > 0 {
				baseSize = float64(bestKey) / 2.0
			}
			var lb, inner bytes.Buffer
			lw := bufio.NewWriter(&lb)
			for _, ln := range lines {
				sort.SliceStable(ln.runs, func(a, b int) bool { return ln.runs[a].Bounds.Min.X < ln.runs[b].Bounds.Min.X })
				var plainSB strings.Builder
				for _, r := range ln.runs {
					plainSB.WriteString(r.Text)
				}
				plainTxt := strings.TrimSpace(plainSB.String())
				if plainTxt == "" {
					continue
				}
				ratio := ln.maxFont / baseSize
				hLevel := 0
				if ratio >= 1.65 && utf8.RuneCountInString(plainTxt) <= 120 {
					hLevel = 1
				} else if ratio >= 1.35 && utf8.RuneCountInString(plainTxt) <= 120 {
					hLevel = 2
				} else if (ratio >= 1.15 || (ln.allBold && ratio >= 1.05)) && utf8.RuneCountInString(plainTxt) <= 80 {
					hLevel = 3
				}
				lb.Reset()
				lw.Reset(&lb)
				var olNode *htmlFlowOutlineNode
				if hLevel > 0 {
					headingSeq++
					hid := "h-" + strconv.Itoa(headingSeq)
					olNode = &htmlFlowOutlineNode{title: plainTxt, page: i, anchorID: hid}
					_, _ = lw.WriteString(`<h`)
					_, _ = lw.WriteString(strconv.Itoa(hLevel))
					_, _ = lw.WriteString(` id="`)
					_, _ = lw.WriteString(hid)
					_, _ = lw.WriteString(`">`)
				} else {
					_, _ = lw.WriteString(`<p>`)
				}
				for _, r := range ln.runs {
					href := sanitizeSVGLinkURI(r.LinkURI)
					if href == "" {
						href = findLinkForRect(r.Bounds)
					}
					inner.Reset()
					if r.Bold && hLevel == 0 {
						inner.WriteString(`<strong>`)
					}
					if r.Italic {
						inner.WriteString(`<em>`)
					}
					inner.WriteString(html.EscapeString(r.Text))
					if r.Italic {
						inner.WriteString(`</em>`)
					}
					if r.Bold && hLevel == 0 {
						inner.WriteString(`</strong>`)
					}
					if href != "" {
						_, _ = lw.WriteString(`<a href="`)
						_, _ = lw.WriteString(html.EscapeString(href))
						_ = lw.WriteByte('"')
						lowH := strings.ToLower(href)
						if strings.HasPrefix(lowH, "http://") || strings.HasPrefix(lowH, "https://") {
							_, _ = lw.WriteString(` target="_blank" rel="noopener noreferrer"`)
						}
						_ = lw.WriteByte('>')
						_, _ = lw.Write(inner.Bytes())
						_, _ = lw.WriteString(`</a>`)
					} else {
						_, _ = lw.Write(inner.Bytes())
					}
				}
				if hLevel > 0 {
					_, _ = lw.WriteString(`</h`)
					_, _ = lw.WriteString(strconv.Itoa(hLevel))
					_ = lw.WriteByte('>')
				} else {
					_, _ = lw.WriteString(`</p>`)
				}
				_ = lw.Flush()
				seq++
				items = append(items, htmlSceneFlowItem{y: ln.y, x: ln.x, order: seq, htmlBody: lb.String(), outline: olNode})
			}
		} else if pt != nil && strings.TrimSpace(pt.Text) != "" {
			for _, ln := range strings.Split(strings.ReplaceAll(pt.Text, "\r\n", "\n"), "\n") {
				trimmed := strings.TrimSpace(ln)
				if trimmed == "" {
					continue
				}
				seq++
				items = append(items, htmlSceneFlowItem{y: float64(seq), order: seq, htmlBody: `<p>` + html.EscapeString(trimmed) + `</p>`})
			}
		}
		type vecCluster struct {
			bounds gfxgo.Rect
			elems  []SceneElement
		}
		type encodedImgEntry struct {
			mime    string
			payload []byte
		}
		var clusters []vecCluster
		encodedImgCache := make(map[[32]byte]encodedImgEntry)
		pageArea := sc.Width * sc.Height
		matStack := []gfxgo.Matrix{gfxgo.Identity()}
		opStack := []float64{1.0}
		clipStack := make([]*SceneClip, 0, 8)
		var fb bytes.Buffer
		fw := bufio.NewWriter(&fb)
		for _, el := range sc.Elements {
			if err := ctx.Err(); err != nil {
				return err
			}
			curMat := matStack[len(matStack)-1]
			curOp := opStack[len(opStack)-1]
			switch el.Kind {
			case SceneElementGroupPush:
				nextMat := curMat
				nextOp := curOp
				if el.Group != nil {
					if !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
						if curMat.IsZero() || curMat.IsIdentity() {
							nextMat = el.Group.Matrix
						} else {
							nextMat = curMat.Mul(el.Group.Matrix)
						}
					}
					if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
						nextOp = curOp * el.Group.Opacity
					}
				}
				matStack = append(matStack, nextMat)
				opStack = append(opStack, nextOp)
				continue
			case SceneElementGroupPop:
				if len(matStack) > 1 {
					matStack = matStack[:len(matStack)-1]
				}
				if len(opStack) > 1 {
					opStack = opStack[:len(opStack)-1]
				}
				continue
			case SceneElementClipPush:
				if el.Clip != nil && !el.Clip.Path.Empty() {
					cp := el.Clip.Path
					if !el.Clip.Matrix.IsZero() && !el.Clip.Matrix.IsIdentity() {
						cp = cp.Transform(el.Clip.Matrix)
					}
					if !curMat.IsZero() && !curMat.IsIdentity() {
						cp = cp.Transform(curMat)
					}
					clipStack = append(clipStack, &SceneClip{Path: cp, Rule: el.Clip.Rule})
				} else {
					clipStack = append(clipStack, nil)
				}
				continue
			case SceneElementClipPop:
				if len(clipStack) > 0 {
					clipStack = clipStack[:len(clipStack)-1]
				}
				continue
			}
			if el.Kind == SceneElementImage && el.Image != nil && (len(el.Image.Data) > 0 || (el.Image.bitmap != nil && el.Image.bitmap.surf != nil)) {
				imgMat := curMat
				if !el.Image.Matrix.IsZero() && !el.Image.Matrix.IsIdentity() {
					if imgMat.IsZero() || imgMat.IsIdentity() {
						imgMat = el.Image.Matrix
					} else {
						imgMat = imgMat.Mul(el.Image.Matrix)
					}
				}
				worldB := el.Image.Bounds
				if !imgMat.IsZero() && !imgMat.IsIdentity() {
					worldB = transformRectBounds(worldB, imgMat)
				}
				var mime string
				var payload []byte
				if len(el.Image.Data) > 0 {
					sum := sha256.Sum256(el.Image.Data)
					if cached, ok := encodedImgCache[sum]; ok {
						mime, payload = cached.mime, cached.payload
					} else {
						var ierr error
						mime, payload, ierr = htmlFlowEncodeBrowserPayloadWithDPI(ctx, el.Image.Data, el.Image.Format, int(math.Round(worldB.Width()*96.0/72.0)), int(math.Round(worldB.Height()*96.0/72.0)), opts.SVGOptions.FallbackDPI, fonts, enc, imgCache)
						if ierr != nil {
							return ierr
						}
						if mime != "" && len(payload) > 0 {
							encodedImgCache[sum] = encodedImgEntry{mime: mime, payload: payload}
						}
					}
				} else if rgba := surfaceToRGBA(el.Image.bitmap.surf); rgba != nil {
					pngEncoder := enc
					if pngEncoder == nil {
						pngEncoder = gfxgo.NewPNGEncoder()
					}
					var pngBuf bytes.Buffer
					if perr := pngEncoder.EncodeContext(ctx, &pngBuf, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); perr != nil {
						if isContextCancelErr(perr, ctx) {
							return contextCancelErr(perr, ctx)
						}
					} else if pngBuf.Len() > 0 {
						mime = htmlFlowSanitizeImageMIME("image/png")
						payload = pngBuf.Bytes()
					}
				}
				if mime != "" && len(payload) > 0 {
					fb.Reset()
					fw.Reset(&fb)
					htmlFlowWriteFigure(fw, mime, payload, el.Image.Alt)
					_ = fw.Flush()
					seq++
					items = append(items, htmlSceneFlowItem{y: worldB.Min.Y, x: worldB.Min.X, order: seq, htmlBody: fb.String()})
				}
				continue
			}
			if el.Kind == SceneElementPath && el.Path != nil && !el.Path.Path.Empty() {
				effMat := curMat
				if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
					if effMat.IsZero() || effMat.IsIdentity() {
						effMat = el.Path.Matrix
					} else {
						effMat = effMat.Mul(el.Path.Matrix)
					}
				}
				pb := el.Path.Path.Bounds()
				if !effMat.IsZero() && !effMat.IsIdentity() {
					pb = el.Path.Path.Transform(effMat).Bounds()
				}
				for _, cl := range clipStack {
					if cl != nil && !cl.Path.Empty() {
						pb = pb.Intersect(cl.Path.Bounds())
					}
				}
				if pb.Empty() || inAnyTable(pb) {
					continue
				}
				if pageArea > 0 && pb.Width()*pb.Height() >= pageArea*0.92 && el.Path.Fill.Kind == ScenePaintSolid && el.Path.Stroke == nil {
					continue
				}
				if pb.Width() < 0.5 && pb.Height() < 0.5 {
					continue
				}
				cpPath := *el.Path
				cpPath.Matrix = effMat
				if curOp < 1-1e-4 {
					baseOp := cpPath.Opacity
					if baseOp <= 0 {
						baseOp = 1.0
					}
					cpPath.Opacity = baseOp * curOp
				}
				pathEl := el
				pathEl.Path = &cpPath
				var wrapped []SceneElement
				pushedClips := 0
				for _, cl := range clipStack {
					if cl != nil && !cl.Path.Empty() {
						wrapped = append(wrapped, SceneElement{Kind: SceneElementClipPush, Clip: cl})
						pushedClips++
					}
				}
				wrapped = append(wrapped, pathEl)
				for k := 0; k < pushedClips; k++ {
					wrapped = append(wrapped, SceneElement{Kind: SceneElementClipPop})
				}
				merged := false
				const pad = 12.0
				exp := gfxgo.Rect{Min: gfxgo.Pt(pb.Min.X-pad, pb.Min.Y-pad), Max: gfxgo.Pt(pb.Max.X+pad, pb.Max.Y+pad)}
				for ci := range clusters {
					if htmlRectsOverlap(clusters[ci].bounds, exp) {
						clusters[ci].bounds = clusters[ci].bounds.Union(pb)
						clusters[ci].elems = append(clusters[ci].elems, wrapped...)
						merged = true
						break
					}
				}
				if !merged {
					clusters = append(clusters, vecCluster{bounds: pb, elems: wrapped})
				}
			}
		}
		for _, cl := range clusters {
			vecSeq++
			svgStr, serr := htmlRenderElementsInlineSVG(ctx, cl.elems, cl.bounds, "oox-vec-svg", "", "sv"+strconv.Itoa(vecSeq)+"_", fonts, enc, imgCache, opts.SVGOptions.FallbackDPI)
			if serr != nil {
				return serr
			}
			if svgStr != "" {
				feats.hasVector = true
				seq++
				items = append(items, htmlSceneFlowItem{y: cl.bounds.Min.Y, x: cl.bounds.Min.X, order: seq, htmlBody: `<figure class="oox-fig">` + svgStr + `</figure>`})
			}
		}
		sort.SliceStable(items, func(a, b int) bool {
			if math.Abs(items[a].y-items[b].y) > 4.0 {
				return items[a].y < items[b].y
			}
			if math.Abs(items[a].x-items[b].x) > 4.0 {
				return items[a].x < items[b].x
			}
			return items[a].order < items[b].order
		})
		for _, it := range items {
			_, _ = bodyW.WriteString(it.htmlBody)
			if it.outline != nil {
				flowOutlines = append(flowOutlines, *it.outline)
			}
		}
		if opts.IncludeNotes && i < len(meta) {
			if strings.TrimSpace(meta[i].Notes) != "" {
				feats.hasNotes = true
				htmlFlowWriteNoteAside(bodyW, "", meta[i].Notes)
			}
			for _, cm := range meta[i].Comments {
				if strings.TrimSpace(cm) != "" {
					feats.hasNotes = true
					htmlFlowWriteNoteAside(bodyW, l10n.commentsHeading, cm)
				}
			}
		}
	}
	if err := bodyW.Flush(); err != nil {
		return err
	}
	if len(outlines) > 0 {
		flowOutlines = flowOutlines[:0]
		var flatten func(items []OutlineItem)
		flatten = func(items []OutlineItem) {
			for _, it := range items {
				pg := max(it.Page, 0)
				flowOutlines = append(flowOutlines, htmlFlowOutlineNode{
					title:    it.Title,
					page:     pg,
					anchorID: "page-" + strconv.Itoa(pg+1),
				})
				if len(it.Children) > 0 {
					flatten(it.Children)
				}
			}
		}
		flatten(outlines)
	}
	showOutline := htmlShouldShowOutline(opts, len(scenes), len(flowOutlines) > 0)
	if showOutline && len(flowOutlines) == 0 && len(scenes) > 0 {
		for i := range scenes {
			flowOutlines = append(flowOutlines, htmlFlowOutlineNode{
				title:    fmt.Sprintf(l10n.pageFmt, i+1),
				page:     i,
				anchorID: "page-" + strconv.Itoa(i+1),
			})
		}
	}
	feats.hasOutline = showOutline && len(flowOutlines) > 0
	feats.embed = opts.Embed
	bw := bufio.NewWriterSize(w, 64<<10)
	htmlFlowWriteDocumentHeadWithOpts(bw, title, lang, gen, flowOutlines, feats)
	_, _ = bw.Write(bodyBuf.Bytes())
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false, false)
	return bw.Flush()
}

// htmlDocxRunIsBlock 判断单个WordRun是否会生成HTML块级元素（用于防止在p或h1..h6内非法嵌套块级标签）
// 入参: run Word行内片段
// 返回: bool 是否含块级输出
func htmlDocxRunIsBlock(run WordRun) bool {
	if run.PageBreak || run.Chart != nil || run.SmartArt != nil || run.Shape != nil || run.VML != nil || run.SignatureLine != nil {
		return true
	}
	if run.SDT != nil {
		if len(run.SDT.Blocks) > 0 {
			return true
		}
		for _, sr := range run.SDT.Runs {
			if htmlDocxRunIsBlock(sr) {
				return true
			}
		}
	}
	return false
}

// htmlDocxRunsHaveVisible 递归统计可见WordRun切片中是否含内容、图片数量与非图片项数量（兼容Ruby、SDT、VML、签名行与表单控件）
// 入参: runs Word行内片段切片, revMode 修订显示模式
// 返回: bool 是否存在可见内容, int 图片数量, int 非图片可见项数量
func htmlDocxRunsHaveVisible(runs []WordRun, revMode string) (bool, int, int) {
	has := false
	imgCnt := 0
	nonImgCnt := 0
	for _, run := range runs {
		if !docxRunVisible(run, revMode) || run.Hidden || run.WebHidden {
			continue
		}
		if run.Image != nil {
			imgCnt++
			has = true
		}
		if run.SDT != nil {
			if strings.EqualFold(run.SDT.Type, "checkbox") {
				nonImgCnt++
				has = true
			}
			sh, si, sn := htmlDocxRunsHaveVisible(run.SDT.Runs, revMode)
			if sh {
				has = true
				imgCnt += si
				nonImgCnt += sn
			}
			if htmlDocxBlocksHaveVisible(run.SDT.Blocks, revMode) {
				has = true
				nonImgCnt++
			}
			continue
		}
		if run.Ruby != nil {
			bh, bi, bn := htmlDocxRunsHaveVisible(run.Ruby.Base, revMode)
			rh, ri, rn := htmlDocxRunsHaveVisible(run.Ruby.RubyText, revMode)
			if bh || rh {
				has = true
				imgCnt += bi + ri
				nonImgCnt += bn + rn
				if bn+rn == 0 {
					nonImgCnt++
				}
			}
		}
		if strings.TrimSpace(run.Text) != "" || run.Math != nil || run.Chart != nil || run.SmartArt != nil || run.Shape != nil || run.VML != nil || run.FormField != nil || run.Control != nil || run.SignatureLine != nil || run.IsFootnoteRef || run.IsEndnoteRef || run.FootnoteID > 0 || run.EndnoteID > 0 || run.PageBreak {
			nonImgCnt++
			has = true
		}
	}
	return has, imgCnt, nonImgCnt
}

// htmlDocxBlocksHaveVisible 递归判断WordBlock切片是否包含任何可见文本、图像、矢量、公式、表单控件或表格（保留纯图片Logo页眉页脚）
// 入参: blks Word块切片, revMode 修订显示模式
// 返回: bool 是否存在任意可见内容
func htmlDocxBlocksHaveVisible(blks []WordBlock, revMode string) bool {
	for _, blk := range blks {
		switch resolveWordBlockKind(blk) {
		case "paragraph":
			p := blk.Paragraph
			if p == nil {
				continue
			}
			if p.MathPara != nil {
				return true
			}
			if has, _, _ := htmlDocxRunsHaveVisible(p.Runs, revMode); has {
				return true
			}
		case "table":
			if blk.Table != nil && len(blk.Table.Rows) > 0 {
				return true
			}
		case "sdt":
			if blk.SDT != nil {
				if strings.EqualFold(blk.SDT.Type, "checkbox") {
					return true
				}
				if htmlDocxBlocksHaveVisible(blk.SDT.Blocks, revMode) {
					return true
				}
				if has, _, _ := htmlDocxRunsHaveVisible(blk.SDT.Runs, revMode); has {
					return true
				}
			}
		case "altChunk":
			if blk.AltChunk != nil && htmlDocxBlocksHaveVisible(blk.AltChunk.Blocks, revMode) {
				return true
			}
		}
	}
	return false
}

// htmlDocxRunRevisionKind 按修订视图模式返回单个Run应套用的HTML修订标签类型("ins"/"del"/"")
// 入参: run Word行内片段, revMode 修订显示模式
// 返回: string 修订标签类型，非标记模式或无修订返回空串
func htmlDocxRunRevisionKind(run WordRun, revMode string) string {
	rm := strings.ToLower(strings.TrimSpace(revMode))
	if rm != "all" && rm != "markup" {
		return ""
	}
	classify := func(rev *WordRevision) string {
		if rev == nil {
			return ""
		}
		switch strings.ToLower(strings.TrimSpace(rev.Type)) {
		case "ins", "moveto", "cellins":
			return "ins"
		case "del", "movefrom", "celldel":
			return "del"
		}
		return ""
	}
	if k := classify(run.Revision); k != "" {
		return k
	}
	for i := len(run.outerRevisions) - 1; i >= 0; i-- {
		if k := classify(run.outerRevisions[i]); k != "" {
			return k
		}
	}
	return ""
}

// htmlDocxRunRevisionMeta 提取Run最内层修订的作者与时间戳元数据用于HTML提示属性
// 入参: run Word行内片段
// 返回: string 作者名称, string 修订日期
func htmlDocxRunRevisionMeta(run WordRun) (string, string) {
	if run.Revision != nil {
		return strings.TrimSpace(run.Revision.Author), strings.TrimSpace(run.Revision.Date)
	}
	for i := len(run.outerRevisions) - 1; i >= 0; i-- {
		if run.outerRevisions[i] != nil {
			return strings.TrimSpace(run.outerRevisions[i].Author), strings.TrimSpace(run.outerRevisions[i].Date)
		}
	}
	return "", ""
}

// htmlDocxNormStyleKey 归一化样式ID或样式名以便STYLEREF与样式查找兼容空格与大小写差异
// 入参: s 原始样式标识或名称
// 返回: string 归一化后的小写紧凑键
func htmlDocxNormStyleKey(s string) string {
	s = strings.TrimSpace(strings.Trim(s, `"'`))
	if s == "" {
		return ""
	}
	var sb strings.Builder
	for _, r := range strings.ToLower(s) {
		if r == ' ' || r == '\t' || r == '_' || r == '-' {
			continue
		}
		sb.WriteRune(r)
	}
	return sb.String()
}

// htmlDocxCountBlocksExplicitBreaks 统计Word块树中显式分页符与段前分页数量用于无分页快照时估算节页数
// 入参: blks Word块切片, revMode 修订显示模式
// 返回: int 显式分页次数
func htmlDocxCountBlocksExplicitBreaks(blks []WordBlock, revMode string) int {
	cnt := 0
	var countRuns func(runs []WordRun)
	countRuns = func(runs []WordRun) {
		for _, r := range runs {
			if !docxRunVisible(r, revMode) || r.Hidden || r.WebHidden {
				continue
			}
			if r.PageBreak {
				cnt++
			}
			if r.SDT != nil {
				countRuns(r.SDT.Runs)
				cnt += htmlDocxCountBlocksExplicitBreaks(r.SDT.Blocks, revMode)
			}
		}
	}
	for _, blk := range blks {
		switch resolveWordBlockKind(blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				if blk.Paragraph.PageBreakBefore {
					cnt++
				}
				countRuns(blk.Paragraph.Runs)
			}
		case "sdt":
			if blk.SDT != nil {
				countRuns(blk.SDT.Runs)
				cnt += htmlDocxCountBlocksExplicitBreaks(blk.SDT.Blocks, revMode)
			}
		case "altChunk":
			if blk.AltChunk != nil {
				cnt += htmlDocxCountBlocksExplicitBreaks(blk.AltChunk.Blocks, revMode)
			}
		}
	}
	return cnt
}

// htmlDocxBuildFieldCtx 预扫描WordDocument构建流式HTML动态域求解索引上下文
// 入参: doc Word文档模型, pageMap 可选不可变分页映射, totalPages 文档总页数
// 返回: *htmlDocxFlowFieldCtx 动态域求解索引上下文
func htmlDocxBuildFieldCtx(doc *WordDocument, pageMap *htmlDOCXPageMap, totalPages int) *htmlDocxFlowFieldCtx {
	fctx := &htmlDocxFlowFieldCtx{
		doc:          doc,
		totalPages:   max(totalPages, 1),
		styleIDNames: make(map[string]string, len(doc.Styles)),
		bookmarkText: make(map[string]string, len(doc.bookmarkTexts)+8),
		bookmarkPage: make(map[string]int, len(doc.Bookmarks)+8),
		noteSeq:      make(map[string]int),
	}
	for _, st := range doc.Styles {
		if st.ID != "" && st.Name != "" {
			fctx.styleIDNames[strings.ToLower(st.ID)] = st.Name
		}
	}
	for k, v := range doc.bookmarkTexts {
		fctx.bookmarkText[strings.ToLower(strings.TrimSpace(k))] = v
	}
	for _, bm := range doc.Bookmarks {
		if name := strings.TrimSpace(bm.Name); name != "" && bm.Page >= 0 {
			fctx.bookmarkPage[strings.ToLower(name)] = bm.Page + 1
		}
	}
	fnIdx, enIdx := 0, 0
	for _, fn := range doc.Footnotes {
		if fn.Type == "separator" || fn.Type == "continuationSeparator" || fn.Type == "continuationNotice" {
			continue
		}
		fnIdx++
		fctx.noteSeq["fn:"+strconv.Itoa(fn.ID)] = fnIdx
	}
	for _, en := range doc.Endnotes {
		if en.Type == "separator" || en.Type == "continuationSeparator" || en.Type == "continuationNotice" {
			continue
		}
		enIdx++
		fctx.noteSeq["en:"+strconv.Itoa(en.ID)] = enIdx
	}
	var walkBlocks func(blks []WordBlock, secIdx int)
	walkBlocks = func(blks []WordBlock, secIdx int) {
		for _, blk := range blks {
			switch resolveWordBlockKind(blk) {
			case "paragraph":
				p := blk.Paragraph
				if p == nil {
					continue
				}
				plain, _ := docxParagraphNonMathTextWithMode(p, doc.RevisionMode)
				cleanPlain := strings.TrimSpace(htmlDocxStripInternalTokens(plain))
				if cleanPlain != "" {
					fctx.numChars += utf8.RuneCountInString(cleanPlain)
					fctx.numWords += len(strings.Fields(cleanPlain))
				}
				sid := strings.TrimSpace(p.StyleID)
				sname := fctx.styleIDNames[strings.ToLower(sid)]
				if sid != "" || p.OutlineLevel > 0 {
					if sid == "" && p.OutlineLevel > 0 {
						sid = "Heading" + strconv.Itoa(p.OutlineLevel)
					}
					fctx.styleRecs = append(fctx.styleRecs, htmlDocxFlowStyleRec{
						styleID:   sid,
						styleName: sname,
						secIdx:    secIdx,
						text:      cleanPlain,
						label:     strings.TrimSpace(p.ListLabel),
						fullLabel: strings.TrimSpace(p.FullListLabel),
					})
				}
				for _, bm := range p.Bookmarks {
					low := strings.ToLower(strings.TrimSpace(bm))
					if low == "" {
						continue
					}
					if fctx.bookmarkText[low] == "" && cleanPlain != "" {
						fctx.bookmarkText[low] = cleanPlain
					}
					if fctx.bookmarkPage[low] == 0 && pageMap != nil && cleanPlain != "" {
						nd := htmlFlowBuildAnchorNeedle(htmlFlowNormText(cleanPlain), 36)
						for pi, pn := range pageMap.pageNorms {
							if nd != "" && strings.Contains(pn, nd) {
								fctx.bookmarkPage[low] = pi + 1
								break
							}
						}
					}
				}
				for _, r := range p.Runs {
					for _, bm := range r.BookmarkNames {
						low := strings.ToLower(strings.TrimSpace(bm))
						if low == "" {
							continue
						}
						rt := strings.TrimSpace(htmlDocxStripInternalTokens(r.Text))
						if fctx.bookmarkText[low] == "" {
							if rt != "" {
								fctx.bookmarkText[low] = rt
							} else if cleanPlain != "" {
								fctx.bookmarkText[low] = cleanPlain
							}
						}
						if r.FootnoteID > 0 {
							if seq := fctx.noteSeq["fn:"+strconv.Itoa(r.FootnoteID)]; seq > 0 {
								fctx.noteSeq["bm:"+low] = seq
							}
						}
						if r.EndnoteID > 0 {
							if seq := fctx.noteSeq["en:"+strconv.Itoa(r.EndnoteID)]; seq > 0 {
								fctx.noteSeq["bm:"+low] = seq
							}
						}
						if fctx.bookmarkPage[low] == 0 && pageMap != nil {
							needleSrc := rt
							if needleSrc == "" {
								needleSrc = cleanPlain
							}
							nd := htmlFlowBuildAnchorNeedle(htmlFlowNormText(needleSrc), 36)
							for pi, pn := range pageMap.pageNorms {
								if nd != "" && strings.Contains(pn, nd) {
									fctx.bookmarkPage[low] = pi + 1
									break
								}
							}
						}
					}
				}
			case "table":
				if blk.Table != nil {
					for _, row := range blk.Table.Rows {
						for _, cell := range row.Cells {
							walkBlocks(cell.Blocks, secIdx)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					walkBlocks(blk.SDT.Blocks, secIdx)
				}
			case "altChunk":
				if blk.AltChunk != nil {
					walkBlocks(blk.AltChunk.Blocks, secIdx)
				}
			}
		}
	}
	nSec := len(doc.Sections)
	fctx.secStartPage = make([]int, nSec)
	fctx.secPageCounts = make([]int, nSec)
	secMinPage := make([]int, nSec)
	secMaxPage := make([]int, nSec)
	for i := range secMinPage {
		secMinPage[i] = -1
		secMaxPage[i] = -1
	}
	scanPage := 0
	var trackSecPage func(blks []WordBlock, secIdx int)
	trackSecPage = func(blks []WordBlock, secIdx int) {
		if pageMap == nil || len(pageMap.pageNorms) == 0 {
			return
		}
		recordPage := func(pg int) {
			if secMinPage[secIdx] < 0 || pg < secMinPage[secIdx] {
				secMinPage[secIdx] = pg
			}
			if pg > secMaxPage[secIdx] {
				secMaxPage[secIdx] = pg
			}
		}
		for _, blk := range blks {
			switch resolveWordBlockKind(blk) {
			case "paragraph":
				p := blk.Paragraph
				if p == nil {
					continue
				}
				if p.PageBreakBefore && scanPage+1 < len(pageMap.pageNorms) {
					scanPage++
				}
				txt, _ := docxParagraphNonMathTextWithMode(p, doc.RevisionMode)
				nd := htmlFlowBuildAnchorNeedle(htmlFlowNormText(txt), 48)
				if nd != "" {
					cp := htmlFlowCompactText(nd)
					for pi := scanPage; pi < len(pageMap.pageNorms); pi++ {
						if strings.Contains(pageMap.pageNorms[pi], nd) || (cp != "" && strings.Contains(pageMap.pageCompacts[pi], cp)) {
							scanPage = pi
							recordPage(pi)
							break
						}
					}
				}
			case "table":
				if blk.Table != nil {
					for _, row := range blk.Table.Rows {
						for _, cell := range row.Cells {
							if cell.VMergeContinue {
								continue
							}
							nd := htmlFlowBuildAnchorNeedle(htmlFlowNormText(docxStructuredBlocksPlainText(cell.Blocks, doc.RevisionMode)), 36)
							if nd == "" {
								continue
							}
							cp := htmlFlowCompactText(nd)
							for pi := scanPage; pi < len(pageMap.pageNorms); pi++ {
								if strings.Contains(pageMap.pageNorms[pi], nd) || (cp != "" && strings.Contains(pageMap.pageCompacts[pi], cp)) {
									scanPage = pi
									recordPage(pi)
									break
								}
							}
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					trackSecPage(blk.SDT.Blocks, secIdx)
				}
			case "altChunk":
				if blk.AltChunk != nil {
					trackSecPage(blk.AltChunk.Blocks, secIdx)
				}
			}
		}
	}
	for si, sec := range doc.Sections {
		if sec != nil {
			walkBlocks(sec.Blocks, si)
			trackSecPage(sec.Blocks, si)
		}
	}
	if nSec > 0 {
		effTot := max(totalPages, 1)
		if pageMap != nil && len(pageMap.pageNorms) > 0 {
			if len(pageMap.pageNorms) > effTot {
				effTot = len(pageMap.pageNorms)
			}
			if nSec == 1 {
				fctx.secStartPage[0] = 0
				fctx.secPageCounts[0] = effTot
			} else {
				curS := 0
				for si := 0; si < nSec; si++ {
					if secMinPage[si] >= 0 {
						if secMinPage[si] > curS {
							curS = secMinPage[si]
						}
					}
					fctx.secStartPage[si] = curS
					if secMaxPage[si] >= curS {
						curS = secMaxPage[si] + 1
					} else if si < nSec-1 && curS+1 < effTot {
						curS++
					}
				}
				for si := 0; si < nSec; si++ {
					endP := effTot
					if si+1 < nSec && fctx.secStartPage[si+1] > fctx.secStartPage[si] {
						endP = fctx.secStartPage[si+1]
					}
					fctx.secPageCounts[si] = max(endP-fctx.secStartPage[si], 1)
				}
			}
		} else {
			curS := 0
			for si, sec := range doc.Sections {
				fctx.secStartPage[si] = curS
				cnt := 1
				if sec != nil {
					cnt += htmlDocxCountBlocksExplicitBreaks(sec.Blocks, doc.RevisionMode)
				}
				fctx.secPageCounts[si] = cnt
				curS += cnt
			}
			if nSec == 1 && effTot > fctx.secPageCounts[0] {
				fctx.secPageCounts[0] = effTot
			} else if curS < effTot {
				fctx.secPageCounts[nSec-1] += effTot - curS
			}
		}
	}
	return fctx
}

// htmlDocxStripInternalTokens 剥离文本中尚未求值的内部动态域占位令牌以避免裸露源码令牌（对令牌与前缀执行大小写无关匹配）
// 入参: s 原始文本
// 返回: string 剥离内部占位令牌后的安全文本
func htmlDocxStripInternalTokens(s string) string {
	if !strings.ContainsRune(s, '{') {
		return s
	}
	hasPrefixFold := func(str, pref string) bool {
		return len(str) >= len(pref) && strings.EqualFold(str[:len(pref)], pref)
	}
	var sb strings.Builder
	sb.Grow(len(s))
	pos := 0
	for pos < len(s) {
		rel := strings.IndexByte(s[pos:], '{')
		if rel < 0 {
			sb.WriteString(s[pos:])
			break
		}
		if rel > 0 {
			sb.WriteString(s[pos : pos+rel])
			pos += rel
		}
		rest := s[pos:]
		matched := false
		for _, tok := range [6]string{docxFieldPageToken, docxFieldNumPagesToken, docxFieldNumWordsToken, docxFieldNumCharsToken, docxFieldSectionPagesToken, docxFieldSectionToken} {
			if hasPrefixFold(rest, tok) {
				pos += len(tok)
				matched = true
				break
			}
		}
		if matched {
			continue
		}
		if hasPrefixFold(rest, "{{__DOCX_") {
			end := strings.Index(rest[2:], "}}")
			if end < 0 {
				break
			}
			pos += 2 + end + 2
			continue
		}
		for _, pref := range [7]string{docxFieldPageRefPrefix, docxFieldStyleRefPrefix, docxFieldIfPagePrefix, docxFieldRefPrefix, docxFieldNoteRefPrefix, docxFieldDocVarPrefix, docxFieldDocPropPrefix} {
			if hasPrefixFold(rest, pref) {
				end := docxFindMatchingBrace(s, pos)
				if end < 0 {
					pos = len(s)
				} else {
					pos = end + 1
				}
				matched = true
				break
			}
		}
		if matched {
			continue
		}
		sb.WriteByte('{')
		pos++
	}
	return sb.String()
}

// htmlDocxLookupStyleRef 在流式索引中查找STYLEREF目标样式对应的标题文本或编号标签
// 入参: fctx 动态域求解上下文, rawSpec STYLEREF参数与开关文本, secIdx 当前节0基索引
// 返回: string 匹配到的标题或编号文本，未命中返回空串
func htmlDocxLookupStyleRef(fctx *htmlDocxFlowFieldCtx, rawSpec string, secIdx int) string {
	if fctx == nil {
		return ""
	}
	spec := strings.TrimSpace(rawSpec)
	reverse := false
	numMode := ""
	stripNonDelim := false
	for {
		low := strings.ToLower(spec)
		if strings.HasPrefix(low, `\l `) {
			reverse = true
			spec = strings.TrimSpace(spec[3:])
		} else if strings.HasPrefix(low, `\n `) {
			numMode = "n"
			spec = strings.TrimSpace(spec[3:])
		} else if strings.HasPrefix(low, `\r `) {
			numMode = "r"
			spec = strings.TrimSpace(spec[3:])
		} else if strings.HasPrefix(low, `\w `) {
			numMode = "w"
			spec = strings.TrimSpace(spec[3:])
		} else if strings.HasPrefix(low, `\t `) {
			stripNonDelim = true
			spec = strings.TrimSpace(spec[3:])
		} else if strings.HasPrefix(low, `\p `) {
			spec = strings.TrimSpace(spec[3:])
		} else {
			break
		}
	}
	wantKey := htmlDocxNormStyleKey(spec)
	if wantKey == "" {
		return ""
	}
	if n, err := strconv.Atoi(wantKey); err == nil && n >= 1 && n <= 9 {
		wantKey = "heading" + strconv.Itoa(n)
	}
	matchRec := func(rec htmlDocxFlowStyleRec) bool {
		if htmlDocxNormStyleKey(rec.styleID) == wantKey || htmlDocxNormStyleKey(rec.styleName) == wantKey {
			return true
		}
		if strings.HasPrefix(wantKey, "标题") {
			if htmlDocxNormStyleKey(rec.styleID) == "heading"+strings.TrimPrefix(wantKey, "标题") {
				return true
			}
		}
		return false
	}
	formatRec := func(rec htmlDocxFlowStyleRec) string {
		if numMode == "" {
			return rec.text
		}
		val := rec.label
		if numMode == "w" && rec.fullLabel != "" {
			val = rec.fullLabel
		}
		if stripNonDelim {
			val = docxStripStyleRefNonDelim(val)
		}
		return val
	}
	var chosen *htmlDocxFlowStyleRec
	if reverse {
		for i := len(fctx.styleRecs) - 1; i >= 0; i-- {
			if matchRec(fctx.styleRecs[i]) && fctx.styleRecs[i].secIdx <= secIdx {
				r := fctx.styleRecs[i]
				chosen = &r
				break
			}
		}
	} else {
		for i := range fctx.styleRecs {
			if matchRec(fctx.styleRecs[i]) && fctx.styleRecs[i].secIdx == secIdx {
				r := fctx.styleRecs[i]
				chosen = &r
				break
			}
		}
		if chosen == nil {
			for i := len(fctx.styleRecs) - 1; i >= 0; i-- {
				if matchRec(fctx.styleRecs[i]) && fctx.styleRecs[i].secIdx < secIdx {
					r := fctx.styleRecs[i]
					chosen = &r
					break
				}
			}
		}
	}
	if chosen == nil {
		for i := range fctx.styleRecs {
			if matchRec(fctx.styleRecs[i]) {
				r := fctx.styleRecs[i]
				chosen = &r
				break
			}
		}
	}
	if chosen == nil {
		return ""
	}
	return formatRec(*chosen)
}

// htmlDocxResolveFieldText 单趟求解或安全清理DOCX流式HTML文本中的动态域占位符与双花括号内部令牌
// 入参: raw 原始文本, fieldFmt 域格式开关, fctx 动态域求解上下文, curPage 当前0基页码, secIdx 当前0基节索引, totalPages 文档总页数
// 返回: string 求值并清理后的可展示文本
func htmlDocxResolveFieldText(raw, fieldFmt string, fctx *htmlDocxFlowFieldCtx, curPage, secIdx, totalPages int) string {
	return htmlDocxResolveFieldTextAtDepth(raw, fieldFmt, fctx, curPage, secIdx, totalPages, 0, nil)
}

// htmlDocxResolveFieldTextAtDepth 按递归深度上限与防重入表求解DOCX流式动态域与条件页码IFPAGE令牌
// 入参: raw 原始文本, fieldFmt 域格式开关, fctx 动态域求解上下文, curPage 当前0基页码, secIdx 当前0基节索引, totalPages 文档总页数, depth 当前递归深度, seen 已访问IF键集合
// 返回: string 求值并清理后的可展示文本
func htmlDocxResolveFieldTextAtDepth(raw, fieldFmt string, fctx *htmlDocxFlowFieldCtx, curPage, secIdx, totalPages, depth int, seen map[string]bool) string {
	if !strings.ContainsRune(raw, '{') {
		return raw
	}
	if depth > 16 {
		return htmlDocxStripInternalTokens(raw)
	}
	hasPrefixFold := func(str, pref string) bool {
		return len(str) >= len(pref) && strings.EqualFold(str[:len(pref)], pref)
	}
	secStart := 0
	if fctx != nil && secIdx >= 0 && secIdx < len(fctx.secStartPage) {
		secStart = fctx.secStartPage[secIdx]
	}
	pageNum := max(curPage+1, 1)
	totPages := max(totalPages, 1)
	secPages := totPages
	if fctx != nil && secIdx >= 0 && secIdx < len(fctx.secPageCounts) && fctx.secPageCounts[secIdx] > 0 {
		secPages = fctx.secPageCounts[secIdx]
	}
	secFmt := ""
	if fctx != nil && fctx.doc != nil && secIdx >= 0 && secIdx < len(fctx.doc.Sections) && fctx.doc.Sections[secIdx] != nil {
		sec := fctx.doc.Sections[secIdx]
		secFmt = sec.PageNumFormat
		if sec.HasPageNumStart && sec.PageNumStart >= 0 {
			pageNum = sec.PageNumStart + max(curPage-secStart, 0)
		} else {
			for prev := secIdx - 1; prev >= 0; prev-- {
				if ps := fctx.doc.Sections[prev]; ps != nil && ps.HasPageNumStart && ps.PageNumStart >= 0 {
					pStart := 0
					if prev < len(fctx.secStartPage) {
						pStart = fctx.secStartPage[prev]
					}
					pageNum = ps.PageNumStart + max(curPage-pStart, 0)
					break
				}
			}
		}
	}
	stripSwitches := func(spec string) string {
		spec = strings.TrimSpace(spec)
		for strings.HasPrefix(spec, `\`) {
			if sp := strings.IndexByte(spec, ' '); sp >= 0 {
				spec = strings.TrimSpace(spec[sp+1:])
			} else {
				return ""
			}
		}
		return spec
	}
	resolveDocVar := func(rawSpec string) string {
		fp := docxParseFieldInstruction("DOCVARIABLE " + strings.TrimSpace(rawSpec))
		key := strings.TrimSpace(strings.Join(fp.args, " "))
		rep := ""
		if fctx != nil && fctx.doc != nil && key != "" {
			if v, ok := fctx.doc.DocVars[key]; ok {
				rep = v
			} else {
				for dk, dv := range fctx.doc.DocVars {
					if strings.EqualFold(strings.TrimSpace(dk), key) {
						rep = dv
						break
					}
				}
			}
		}
		rep = htmlDocxStripInternalTokens(rep)
		if sw := fp.switches[`\*`]; sw != "" {
			rep = docxFormatFieldText(rep, sw)
		}
		return docxFormatFieldText(rep, fieldFmt)
	}
	resolveDocProp := func(rawSpec string) string {
		fp := docxParseFieldInstruction("DOCPROPERTY " + strings.TrimSpace(rawSpec))
		key := strings.TrimSpace(strings.Join(fp.args, " "))
		rep := ""
		if fctx != nil && fctx.doc != nil && key != "" {
			if v, ok := docxEvalDocProperty(fctx.doc.Properties, key); ok {
				rep = v
			}
		}
		rep = htmlDocxStripInternalTokens(rep)
		if sw := fp.switches[`\*`]; sw != "" {
			rep = docxFormatFieldText(rep, sw)
		}
		return docxFormatFieldText(rep, fieldFmt)
	}
	resolveNoteRef := func(rawSpec string) string {
		fp := docxParseFieldInstruction("NOTEREF " + strings.TrimSpace(rawSpec))
		bm := ""
		if len(fp.args) > 0 {
			bm = strings.TrimSpace(fp.args[0])
		}
		rep := ""
		if fctx != nil && bm != "" {
			if seq := fctx.noteSeq["bm:"+strings.ToLower(bm)]; seq > 0 {
				rep = strconv.Itoa(seq)
			}
		}
		if sw := fp.switches[`\*`]; sw != "" {
			rep = docxFormatFieldText(rep, sw)
		}
		return docxFormatFieldText(rep, fieldFmt)
	}
	resolveIfSub := func(inner string) (string, bool) {
		fp := docxParseFieldInstruction(inner)
		if fp.cmd == "" {
			return "", false
		}
		subFmt := fp.switches[`\*`]
		switch fp.cmd {
		case "PAGE":
			return docxFormatFieldNumber(pageNum, subFmt, secFmt), true
		case "NUMPAGES":
			return docxFormatFieldNumber(totPages, subFmt, ""), true
		case "SECTIONPAGES":
			return docxFormatFieldNumber(secPages, subFmt, ""), true
		case "SECTION":
			return docxFormatFieldNumber(secIdx+1, subFmt, ""), true
		case "NUMWORDS":
			if fctx != nil {
				return docxFormatFieldNumber(fctx.numWords, subFmt, ""), true
			}
			return "0", true
		case "NUMCHARS":
			if fctx != nil {
				return docxFormatFieldNumber(fctx.numChars, subFmt, ""), true
			}
			return "0", true
		case "DOCPROPERTY":
			if fctx != nil && fctx.doc != nil && len(fp.args) > 0 {
				if v, ok := docxEvalDocProperty(fctx.doc.Properties, strings.Join(fp.args, " ")); ok {
					return docxFormatFieldText(htmlDocxStripInternalTokens(v), subFmt), true
				}
			}
			return "", true
		case "DOCVARIABLE":
			if fctx != nil && fctx.doc != nil && len(fp.args) > 0 {
				key := strings.TrimSpace(strings.Join(fp.args, " "))
				if v, ok := fctx.doc.DocVars[key]; ok {
					return docxFormatFieldText(htmlDocxStripInternalTokens(v), subFmt), true
				}
				for dk, dv := range fctx.doc.DocVars {
					if strings.EqualFold(strings.TrimSpace(dk), key) {
						return docxFormatFieldText(htmlDocxStripInternalTokens(dv), subFmt), true
					}
				}
			}
			return "", true
		case "REF":
			if fctx != nil && len(fp.args) > 0 {
				return docxFormatFieldText(htmlDocxStripInternalTokens(fctx.bookmarkText[strings.ToLower(strings.TrimSpace(fp.args[0]))]), subFmt), true
			}
			return "", true
		case "PAGEREF":
			if fctx != nil && len(fp.args) > 0 {
				if pg := fctx.bookmarkPage[strings.ToLower(strings.TrimSpace(fp.args[0]))]; pg > 0 {
					return docxFormatFieldNumber(pg, subFmt, ""), true
				}
			}
			return "", true
		case "STYLEREF":
			if len(fp.args) > 0 {
				return docxFormatFieldText(htmlDocxStripInternalTokens(htmlDocxLookupStyleRef(fctx, strings.Join(fp.args, " "), secIdx)), subFmt), true
			}
			return "", true
		case "NOTEREF":
			if fctx != nil && len(fp.args) > 0 {
				if seq := fctx.noteSeq["bm:"+strings.ToLower(strings.TrimSpace(fp.args[0]))]; seq > 0 {
					return docxFormatFieldText(strconv.Itoa(seq), subFmt), true
				}
			}
			return "", true
		}
		return "", false
	}
	var sb strings.Builder
	sb.Grow(len(raw))
	pos := 0
	for pos < len(raw) {
		rel := strings.IndexByte(raw[pos:], '{')
		if rel < 0 {
			sb.WriteString(raw[pos:])
			break
		}
		if rel > 0 {
			sb.WriteString(raw[pos : pos+rel])
			pos += rel
		}
		rest := raw[pos:]
		switch {
		case hasPrefixFold(rest, docxFieldPageToken):
			sb.WriteString(docxFormatFieldNumber(pageNum, fieldFmt, secFmt))
			pos += len(docxFieldPageToken)
		case hasPrefixFold(rest, docxFieldNumPagesToken):
			sb.WriteString(docxFormatFieldNumber(totPages, fieldFmt, ""))
			pos += len(docxFieldNumPagesToken)
		case hasPrefixFold(rest, docxFieldSectionPagesToken):
			sb.WriteString(docxFormatFieldNumber(secPages, fieldFmt, ""))
			pos += len(docxFieldSectionPagesToken)
		case hasPrefixFold(rest, docxFieldSectionToken):
			sb.WriteString(docxFormatFieldNumber(secIdx+1, fieldFmt, ""))
			pos += len(docxFieldSectionToken)
		case hasPrefixFold(rest, docxFieldNumWordsToken):
			if fctx != nil {
				sb.WriteString(docxFormatFieldNumber(fctx.numWords, fieldFmt, ""))
			}
			pos += len(docxFieldNumWordsToken)
		case hasPrefixFold(rest, docxFieldNumCharsToken):
			if fctx != nil {
				sb.WriteString(docxFormatFieldNumber(fctx.numChars, fieldFmt, ""))
			}
			pos += len(docxFieldNumCharsToken)
		case hasPrefixFold(rest, "{{__DOCX_STYLEREF__:"):
			end := strings.Index(rest[2:], "}}")
			if end < 0 {
				pos = len(raw)
				break
			}
			spec := rest[len("{{__DOCX_STYLEREF__:") : 2+end]
			sb.WriteString(docxFormatFieldText(htmlDocxStripInternalTokens(htmlDocxLookupStyleRef(fctx, spec, secIdx)), fieldFmt))
			pos += 2 + end + 2
		case hasPrefixFold(rest, "{{__DOCX_"):
			end := strings.Index(rest[2:], "}}")
			if end < 0 {
				pos = len(raw)
				break
			}
			pos += 2 + end + 2
		case hasPrefixFold(rest, docxFieldStyleRefPrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			spec := raw[pos+len(docxFieldStyleRefPrefix) : end]
			sb.WriteString(docxFormatFieldText(htmlDocxStripInternalTokens(htmlDocxLookupStyleRef(fctx, spec, secIdx)), fieldFmt))
			pos = end + 1
		case hasPrefixFold(rest, docxFieldPageRefPrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			spec := stripSwitches(raw[pos+len(docxFieldPageRefPrefix) : end])
			if fctx != nil && spec != "" {
				if pg := fctx.bookmarkPage[strings.ToLower(spec)]; pg > 0 {
					sb.WriteString(docxFormatFieldNumber(pg, fieldFmt, ""))
				}
			}
			pos = end + 1
		case hasPrefixFold(rest, docxFieldRefPrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			spec := stripSwitches(raw[pos+len(docxFieldRefPrefix) : end])
			if fctx != nil && spec != "" {
				sb.WriteString(docxFormatFieldText(htmlDocxStripInternalTokens(fctx.bookmarkText[strings.ToLower(spec)]), fieldFmt))
			}
			pos = end + 1
		case hasPrefixFold(rest, docxFieldNoteRefPrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			sb.WriteString(resolveNoteRef(raw[pos+len(docxFieldNoteRefPrefix) : end]))
			pos = end + 1
		case hasPrefixFold(rest, docxFieldDocVarPrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			sb.WriteString(resolveDocVar(raw[pos+len(docxFieldDocVarPrefix) : end]))
			pos = end + 1
		case hasPrefixFold(rest, docxFieldDocPropPrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			sb.WriteString(resolveDocProp(raw[pos+len(docxFieldDocPropPrefix) : end]))
			pos = end + 1
		case hasPrefixFold(rest, docxFieldIfPagePrefix):
			end := docxFindMatchingBrace(raw, pos)
			if end < 0 {
				pos = len(raw)
				break
			}
			rawIf := raw[pos+len(docxFieldIfPagePrefix) : end]
			key := "ifpage:" + strings.ToLower(rawIf)
			if seen == nil {
				seen = make(map[string]bool, 4)
			}
			if !seen[key] {
				seen[key] = true
				resolvedIf := htmlDocxResolveFieldTextAtDepth(rawIf, "", fctx, curPage, secIdx, totalPages, depth+1, seen)
				if res, ok := docxEvalIfFieldRecursive(resolvedIf, resolveIfSub, depth); ok {
					res = htmlDocxStripInternalTokens(res)
					if fieldFmt != "" && docxParseFieldInstruction(rawIf).switches[`\*`] == "" {
						res = docxFormatFieldText(res, fieldFmt)
					}
					sb.WriteString(res)
				}
				delete(seen, key)
			}
			pos = end + 1
		default:
			sb.WriteByte('{')
			pos++
		}
	}
	return sb.String()
}

// htmlDocxPickFontForText 按文本语言脚本在Run与样式字体槽中选取有效字体族名称
// 入参: fam 综合字体族, ascii 西文字体, hAnsi ANSI字体, ea 东亚字体, cs 复杂脚本字体, text 目标文本
// 返回: string 选中的有效字体族名称
func htmlDocxPickFontForText(fam, ascii, hAnsi, ea, cs, text string) string {
	hasEA := false
	for _, r := range text {
		if r >= 0x2E80 && r <= 0x9FFF || r >= 0xAC00 && r <= 0xD7AF || r >= 0xF900 && r <= 0xFAFF || r >= 0xFF00 && r <= 0xFFEF {
			hasEA = true
			break
		}
	}
	if hasEA && strings.TrimSpace(ea) != "" {
		return strings.TrimSpace(ea)
	}
	if strings.TrimSpace(fam) != "" {
		return strings.TrimSpace(fam)
	}
	if strings.TrimSpace(ascii) != "" {
		return strings.TrimSpace(ascii)
	}
	if strings.TrimSpace(hAnsi) != "" {
		return strings.TrimSpace(hAnsi)
	}
	if strings.TrimSpace(ea) != "" {
		return strings.TrimSpace(ea)
	}
	return strings.TrimSpace(cs)
}

// htmlDocxMergeRunStyle 将单层WordRun样式合并覆盖至已解析样式汇总结构
// 入参: dst 目标汇总结构指针, src 源Run指针, th 主题数据
func htmlDocxMergeRunStyle(dst *htmlDocxStyleResolved, src *WordRun, th *themeData) {
	if dst == nil || src == nil {
		return
	}
	if src.FontSize > 0 && isFiniteFloat(src.FontSize) {
		dst.fontSize = src.FontSize
	}
	if f := strings.TrimSpace(src.FontFamily); f != "" {
		dst.fontFamily = f
	}
	if f := strings.TrimSpace(src.FontASCII); f != "" {
		dst.fontASCII = f
	} else if src.FontASCIITheme != "" && th != nil {
		if tf := th.resolveThemeFontForLang(src.FontASCIITheme, ""); tf != "" {
			dst.fontASCII = tf
		}
	}
	if f := strings.TrimSpace(src.FontHighANSI); f != "" {
		dst.fontHighANSI = f
	} else if src.FontHighANSITheme != "" && th != nil {
		if tf := th.resolveThemeFontForLang(src.FontHighANSITheme, ""); tf != "" {
			dst.fontHighANSI = tf
		}
	}
	if f := strings.TrimSpace(src.FontEastAsia); f != "" {
		dst.fontEastAsia = f
	} else if src.FontEastAsiaTheme != "" && th != nil {
		if tf := th.resolveThemeFontForLang(src.FontEastAsiaTheme, ""); tf != "" {
			dst.fontEastAsia = tf
		}
	}
	if f := strings.TrimSpace(src.FontCS); f != "" {
		dst.fontCS = f
	} else if src.FontCSTheme != "" && th != nil {
		if tf := th.resolveThemeFontForLang(src.FontCSTheme, ""); tf != "" {
			dst.fontCS = tf
		}
	}
	if src.hasExplicitColor || (!src.ColorAuto && src.Color.A > 0 && (src.Color.R > 0.02 || src.Color.G > 0.02 || src.Color.B > 0.02)) {
		dst.color = src.Color
		dst.hasColor = true
		dst.colorAuto = src.ColorAuto
	}
	if src.Bold || src.ExplicitBold {
		dst.bold = src.Bold
		dst.hasBold = true
	}
	if src.Italic || src.ExplicitItalic {
		dst.italic = src.Italic
		dst.hasItalic = true
	}
	if src.Underline || src.ExplicitUnderline {
		dst.underline = src.Underline
		dst.hasUnderline = true
	}
	if src.Strikeout || src.DoubleStrike || src.ExplicitStrikeout || src.ExplicitDoubleStrike {
		dst.strikeout = src.Strikeout || src.DoubleStrike
		dst.hasStrikeout = true
	}
}

// htmlDocxResolveStyleChain 沿DOCX文档默认值、段落样式链与字符样式链解析有效继承字符样式
// 入参: styleByID 样式ID查找表, defParaID 默认段落样式ID, docDefaults 文档默认样式, pStyleID 段落样式ID, rStyleID 字符样式ID, th 主题数据
// 返回: htmlDocxStyleResolved 解析合并后的继承字符样式
func htmlDocxResolveStyleChain(styleByID map[string]*WordStyleDef, defParaID string, docDefaults *WordDocDefaults, pStyleID, rStyleID string, th *themeData) htmlDocxStyleResolved {
	var out htmlDocxStyleResolved
	if docDefaults != nil && docDefaults.Run != nil {
		htmlDocxMergeRunStyle(&out, docDefaults.Run, th)
	}
	applyChain := func(startID string) {
		if startID == "" {
			return
		}
		var chain []*WordStyleDef
		seen := make(map[string]bool, 8)
		cur := strings.ToLower(strings.TrimSpace(startID))
		for cur != "" && len(chain) < 32 && !seen[cur] {
			seen[cur] = true
			st := styleByID[cur]
			if st == nil {
				break
			}
			chain = append(chain, st)
			cur = strings.ToLower(strings.TrimSpace(st.BasedOn))
		}
		for i := len(chain) - 1; i >= 0; i-- {
			if chain[i].Run != nil {
				htmlDocxMergeRunStyle(&out, chain[i].Run, th)
			}
		}
	}
	effPID := strings.TrimSpace(pStyleID)
	if effPID == "" {
		effPID = defParaID
	}
	applyChain(effPID)
	applyChain(rStyleID)
	return out
}

// htmlDocxIsDefaultFamily 判断字体名称是否属于Office内置默认回退字体族
// 入参: fam 字体族名称
// 返回: bool 是否为默认回退字体族
func htmlDocxIsDefaultFamily(fam string) bool {
	switch strings.ToLower(strings.TrimSpace(fam)) {
	case "", "calibri", "aptos", "dengxian", "等线":
		return true
	}
	return false
}

// htmlDocxNewFlowListState 初始化DOCX多级自动编号流式计数状态机
// 入参: doc Word文档模型
// 返回: *htmlDocxFlowListState 初始化后的多级列表状态机
func htmlDocxNewFlowListState(doc *WordDocument) *htmlDocxFlowListState {
	st := &htmlDocxFlowListState{
		listByID: make(map[int]WordListDef, len(doc.Lists)),
		counters: make(map[int][9]int, len(doc.Lists)),
		started:  make(map[int][9]bool, len(doc.Lists)),
	}
	for _, ld := range doc.Lists {
		st.listByID[ld.ID] = ld
	}
	return st
}

// htmlDocxResolveListLevelDef 获取指定列表ID与层级的合并覆写后级别定义与有效起始编号
// 入参: st 多级列表状态机, listID 列表ID, level 0基层级
// 返回: *WordListLevel 级别定义指针, int 有效起始编号
func htmlDocxResolveListLevelDef(st *htmlDocxFlowListState, listID, level int) (*WordListLevel, int) {
	if st == nil || listID <= 0 {
		return nil, 1
	}
	ld, ok := st.listByID[listID]
	if !ok {
		return nil, 1
	}
	var base *WordListLevel
	for i := range ld.Levels {
		if ld.Levels[i].Level == level {
			cp := ld.Levels[i]
			base = &cp
			break
		}
	}
	start := 1
	if base != nil && base.Start > 0 {
		start = base.Start
	}
	for _, ov := range ld.Overrides {
		if ov.Level != level {
			continue
		}
		if ov.LevelDef != nil {
			cp := *ov.LevelDef
			if base == nil {
				base = &cp
			} else {
				if cp.Format != "" {
					base.Format = cp.Format
				}
				if cp.Text != "" {
					base.Text = cp.Text
				}
				if cp.Suffix != "" {
					base.Suffix = cp.Suffix
				}
				if cp.Start > 0 {
					base.Start = cp.Start
					start = cp.Start
				}
				if cp.IndentLeft != 0 {
					base.IndentLeft = cp.IndentLeft
				}
				if cp.RestartLevel != nil {
					base.RestartLevel = cp.RestartLevel
				}
				if cp.IsLegal {
					base.IsLegal = true
				}
			}
		}
		if ov.StartOverride != nil && *ov.StartOverride > 0 {
			start = *ov.StartOverride
		}
	}
	return base, start
}

// htmlDocxListTemplateIsCustom 判断多级编号模板是否超出CSS list-style-type单级表达能力而需输出显式编号文本
// 入参: lvl 列表级别定义, level 0基层级, label 解析或计算出的实际编号文本
// 返回: bool 是否应输出显式编号文本
func htmlDocxListTemplateIsCustom(lvl *WordListLevel, level int, label string) bool {
	if lvl == nil {
		return false
	}
	fmtName := strings.TrimSpace(lvl.Format)
	if fmtName == "bullet" || fmtName == "none" {
		return false
	}
	tmpl := strings.TrimSpace(lvl.Text)
	if tmpl != "" {
		refs := 0
		refParent := false
		for k := 0; k < 9; k++ {
			tok := "%" + strconv.Itoa(k+1)
			if strings.Contains(tmpl, tok) {
				refs++
				if k != level {
					refParent = true
				}
			}
		}
		if refs > 1 || refParent {
			return true
		}
		selfTok := "%" + strconv.Itoa(level+1)
		if tmpl != selfTok && tmpl != selfTok+"." && tmpl != selfTok+"、" {
			return true
		}
	}
	switch fmtName {
	case "", "decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter", "chineseCounting", "chineseCountingThousand", "japaneseCounting", "ideographDigital", "simpChineseFormal", "tradChineseFormal", "chineseLegalSimplified", "lowerGreek":
	default:
		return true
	}
	if strings.Count(strings.TrimSpace(label), ".") >= 2 {
		return true
	}
	return false
}

// htmlDocxAdvanceList 推进多级列表计数器并按WordListDef模板计算当前段落真实编号、格式、起始值与层级缩进
// 入参: st 多级列表状态机, p 当前段落指针
// 返回: string 计算出的真实编号标签, bool 是否需以自定义编号文本输出, string 格式名, int 起始值, float64 缩进值pt
func htmlDocxAdvanceList(st *htmlDocxFlowListState, p *WordParagraph) (string, bool, string, int, float64) {
	if p == nil || p.ListID <= 0 || st == nil {
		return strings.TrimSpace(p.ListLabel), false, "", 1, 0
	}
	lvlIdx := min(max(p.ListLevel, 0), 8)
	lvl, start := htmlDocxResolveListLevelDef(st, p.ListID, lvlIdx)
	cnts := st.counters[p.ListID]
	started := st.started[p.ListID]
	if !started[lvlIdx] {
		cnts[lvlIdx] = start
		started[lvlIdx] = true
	} else {
		cnts[lvlIdx]++
	}
	for k := lvlIdx + 1; k < 9; k++ {
		kLvl, _ := htmlDocxResolveListLevelDef(st, p.ListID, k)
		shouldReset := true
		if kLvl != nil && kLvl.RestartLevel != nil {
			rl := *kLvl.RestartLevel
			if rl == 0 || lvlIdx+1 > rl {
				shouldReset = false
			}
		}
		if shouldReset {
			cnts[k] = 0
			started[k] = false
		}
	}
	st.counters[p.ListID] = cnts
	st.started[p.ListID] = started
	fmtName := ""
	indentPt := p.IndentLeft
	if lvl != nil {
		fmtName = lvl.Format
		if indentPt <= 0 && lvl.IndentLeft > 0 {
			indentPt = lvl.IndentLeft
		}
	}
	computed := strings.TrimSpace(p.ListLabel)
	if computed == "" && lvl != nil {
		if fmtName == "bullet" {
			computed = lvl.Text
		} else if fmtName != "none" {
			tmpl := lvl.Text
			if tmpl == "" {
				tmpl = "%" + strconv.Itoa(lvlIdx+1) + "."
			}
			for k := 0; k < 9; k++ {
				tok := "%" + strconv.Itoa(k+1)
				if !strings.Contains(tmpl, tok) {
					continue
				}
				kLvl, kStart := htmlDocxResolveListLevelDef(st, p.ListID, k)
				val := cnts[k]
				if !started[k] || val == 0 {
					val = kStart
				}
				kFmt := "decimal"
				if lvl.IsLegal {
					kFmt = "decimal"
				} else if kLvl != nil && kLvl.Format != "" {
					kFmt = kLvl.Format
				}
				tmpl = strings.ReplaceAll(tmpl, tok, docxFormatNumberExt(kFmt, val))
			}
			computed = strings.TrimSpace(tmpl)
		}
	}
	isCustom := htmlDocxListTemplateIsCustom(lvl, lvlIdx, computed)
	return computed, isCustom, fmtName, start, indentPt
}

// htmlDocxBorderIsExplicitNone 判断Word表格或单元格单边是否被显式配置为隐藏无边框(none/nil)
// 入参: stroke 描边指针, explicit 是否显式配置, style 边框线型名, spec 原始边框解析规格
// 返回: bool 是否显式隐藏
func htmlDocxBorderIsExplicitNone(stroke *SceneStroke, explicit bool, style string, spec docxBorderSpec) bool {
	if spec.none || spec.isNil {
		return true
	}
	low := strings.ToLower(strings.TrimSpace(style))
	if low == "none" || low == "nil" {
		return true
	}
	if stroke != nil && stroke.Paint.Kind == ScenePaintNone {
		return true
	}
	return explicit && stroke == nil
}

// htmlDocxSharedCellBorderCSS 复用docxComputeTableSharedBorders共享边框仲裁矩阵解析Word单元格单边CSS边框并支持纵向合并末行续格底边
// 入参: tbl 所属表格指针, shared 共享边框仲裁矩阵, cell 单元格指针, tailCell 纵向合并末行续格指针(无纵向合并时为nil), ri 行索引, ci 列索引, rs 行跨度, cs 列跨度, numRows 总行数, numCols 总列数, side 边索引(0上1右2下3左)
// 返回: string CSS边框声明值（含"none"或空串）
func htmlDocxSharedCellBorderCSS(tbl *WordTable, shared docxTableSharedBorders, cell, tailCell *WordTableCell, ri, ci, rs, cs, numRows, numCols, side int) string {
	if cell == nil || side < 0 || side > 3 {
		return ""
	}
	if shared.isReady(numRows) {
		var best docxBorderSpec
		hasVisible := false
		hasExplicitNone := false
		collect := func(sp docxBorderSpec) {
			if !sp.set {
				return
			}
			if sp.none || sp.stroke == nil {
				hasExplicitNone = true
				return
			}
			if !hasVisible {
				best = sp
				hasVisible = true
				return
			}
			best = docxResolveBorderConflict(best, sp)
		}
		switch side {
		case 0:
			for c := ci; c < ci+cs; c++ {
				collect(shared.getH(ri, c))
			}
		case 2:
			for c := ci; c < ci+cs; c++ {
				collect(shared.getH(ri+rs, c))
			}
		case 3:
			for r := ri; r < ri+rs; r++ {
				collect(shared.getV(r, ci))
			}
		case 1:
			for r := ri; r < ri+rs; r++ {
				collect(shared.getV(r, ci+cs))
			}
		}
		if hasVisible && best.stroke != nil {
			if bc := htmlBorderToCSS(best.stroke); bc != "" {
				return bc
			}
		}
		if hasExplicitNone {
			return "none"
		}
		if side == 2 && tailCell != nil {
			if htmlDocxBorderIsExplicitNone(tailCell.Borders[2], tailCell.ExplicitBorders[2], tailCell.BorderStyles[2], tailCell.borderSpecs[2]) {
				return "none"
			}
		}
	}
	if side == 2 && tailCell != nil {
		if bc := htmlDocxCellBorderCSS(tbl, tailCell, ri+rs-1, ci, 1, cs, numRows, numCols, 2); bc != "" {
			return bc
		}
	}
	return htmlDocxCellBorderCSS(tbl, cell, ri, ci, rs, cs, numRows, numCols, side)
}

// htmlDocxCellBorderCSS 解析Word表格单元格单边生效的CSS边框值，严格保留显式none/nil以抑制默认表格细边框
// 入参: tbl 所属表格指针, cell 单元格指针, ri 行索引, ci 列索引, rs 行跨度, cs 列跨度, numRows 总行数, numCols 总列数, side 边索引(0上1右2下3左)
// 返回: string CSS边框声明值（含"none"或空串）
func htmlDocxCellBorderCSS(tbl *WordTable, cell *WordTableCell, ri, ci, rs, cs, numRows, numCols, side int) string {
	if cell == nil || side < 0 || side > 3 {
		return ""
	}
	if htmlDocxBorderIsExplicitNone(cell.Borders[side], cell.ExplicitBorders[side], cell.BorderStyles[side], cell.borderSpecs[side]) {
		return "none"
	}
	if bc := htmlBorderToCSS(cell.Borders[side]); bc != "" {
		return bc
	}
	if tbl == nil {
		return ""
	}
	tblIdx := side
	switch side {
	case 0:
		if ri > 0 {
			tblIdx = 4
		}
	case 1:
		if ci+cs < numCols {
			tblIdx = 5
		}
	case 2:
		if ri+rs < numRows {
			tblIdx = 4
		}
	case 3:
		if ci > 0 {
			tblIdx = 5
		}
	}
	if htmlDocxBorderIsExplicitNone(tbl.Borders[tblIdx], tbl.ExplicitBorders[tblIdx], tbl.BorderStyles[tblIdx], docxBorderSpec{}) {
		return "none"
	}
	if bc := htmlBorderToCSS(tbl.Borders[tblIdx]); bc != "" {
		return bc
	}
	if tblIdx >= 4 {
		if htmlDocxBorderIsExplicitNone(tbl.Borders[side], tbl.ExplicitBorders[side], tbl.BorderStyles[side], docxBorderSpec{}) {
			return "none"
		}
	}
	return ""
}

// htmlDocxTableIsBorderless 判断Word表格外框四边是否均被显式隐藏以抑制外层容器默认边框
// 入参: tbl Word表格指针
// 返回: bool 是否应抑制外层容器默认细边框
func htmlDocxTableIsBorderless(tbl *WordTable) bool {
	if tbl == nil {
		return false
	}
	explicitNoneSides := 0
	for si := 0; si < 4; si++ {
		if htmlDocxBorderIsExplicitNone(tbl.Borders[si], tbl.ExplicitBorders[si], tbl.BorderStyles[si], docxBorderSpec{}) {
			explicitNoneSides++
		}
	}
	return explicitNoneSides == 4
}

// htmlWriteDOCXFlowCore 直接消费WordDocument原生模型与不可变分页快照输出高保真流式语义HTML5
// 入参: ctx 取消上下文, doc Word文档模型, snap 流式快照, pageMap 可选只读不可变分页映射, selected 选中页索引切片, partialPages 是否选页导出, totalPages 文档总页数, title 生效标题, lang 语言标识, gen 生成器标识, opts HTML导出选项, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存, w 目标输出流
// 返回: error 导出或取消错误
func htmlWriteDOCXFlowCore(ctx context.Context, doc *WordDocument, snap *htmlFlowSnapshot, pageMap *htmlDOCXPageMap, selected []int, partialPages bool, totalPages int, title, lang, gen string, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache, w io.Writer) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	l10n := htmlStringsForLang(lang)
	th := themeDataFromPublic(doc.Theme)
	if th == nil {
		th = builtinDefaultTheme
	}
	styleByID := make(map[string]*WordStyleDef, len(doc.Styles))
	defParaStyleID := ""
	for i := range doc.Styles {
		st := &doc.Styles[i]
		if st.ID != "" {
			styleByID[strings.ToLower(strings.TrimSpace(st.ID))] = st
			if st.IsDefault && strings.EqualFold(st.Type, "paragraph") && defParaStyleID == "" {
				defParaStyleID = st.ID
			}
		}
	}
	baseStyle := htmlDocxResolveStyleChain(styleByID, defParaStyleID, doc.DocDefaults, "", "", th)
	baseFontSize := baseStyle.fontSize
	if baseFontSize <= 0 {
		baseFontSize = docxDefaultFontSize
	}
	baseFontFamily := htmlDocxPickFontForText(baseStyle.fontFamily, baseStyle.fontASCII, baseStyle.fontHighANSI, baseStyle.fontEastAsia, baseStyle.fontCS, "")
	fieldCtx := htmlDocxBuildFieldCtx(doc, pageMap, totalPages)
	listState := htmlDocxNewFlowListState(doc)
	curSecIdx := 0
	footnoteMap := make(map[int]WordNote, len(doc.Footnotes))
	for _, fn := range doc.Footnotes {
		if fn.Type == "separator" || fn.Type == "continuationSeparator" || fn.Type == "continuationNotice" {
			continue
		}
		footnoteMap[fn.ID] = fn
	}
	endnoteMap := make(map[int]WordNote, len(doc.Endnotes))
	for _, en := range doc.Endnotes {
		if en.Type == "separator" || en.Type == "continuationSeparator" || en.Type == "continuationNotice" {
			continue
		}
		endnoteMap[en.ID] = en
	}
	commentMap := make(map[int]WordComment, len(doc.Comments))
	for _, cm := range doc.Comments {
		commentMap[cm.ID] = cm
	}
	outlinePageByTitle := make(map[string][]int)
	var collectOLPages func(items []OutlineItem)
	collectOLPages = func(items []OutlineItem) {
		for _, it := range items {
			key := htmlFlowNormText(it.Title)
			if key != "" {
				outlinePageByTitle[key] = append(outlinePageByTitle[key], max(it.Page, 0))
			}
			if len(it.Children) > 0 {
				collectOLPages(it.Children)
			}
		}
	}
	collectOLPages(snap.docxOutlines)
	selectedPageSet := make(map[int]bool, len(selected))
	for _, p := range selected {
		selectedPageSet[p] = true
	}
	var pageNorms, pageCompacts, pageFallback []string
	var pageImgHashes []map[[32]byte]bool
	if pageMap != nil {
		pageNorms = pageMap.pageNorms
		pageCompacts = pageMap.pageCompacts
		pageFallback = pageMap.pageFallback
		pageImgHashes = pageMap.pageImgHashes
	}
	cursors := make([]int, len(pageNorms))
	compactCursors := make([]int, len(pageCompacts))
	curPage := 0
	findForwardPage := func(startPage int, needle, compactNeedle string) (int, bool) {
		if needle != "" {
			for p := startPage; p < len(pageNorms); p++ {
				if cursors[p] <= len(pageNorms[p]) {
					if idx := strings.Index(pageNorms[p][cursors[p]:], needle); idx >= 0 {
						cursors[p] += idx + len(needle)
						return p, true
					}
				}
			}
		}
		if compactNeedle != "" {
			for p := startPage; p < len(pageCompacts); p++ {
				if compactCursors[p] <= len(pageCompacts[p]) {
					if idx := strings.Index(pageCompacts[p][compactCursors[p]:], compactNeedle); idx >= 0 {
						compactCursors[p] += idx + len(compactNeedle)
						return p, true
					}
				}
			}
		}
		return -1, false
	}
	var feats htmlFlowFeatures
	feats.embeddedFonts = effFonts
	if doc.PageBackground != nil && doc.PageBackground.Kind == ScenePaintSolid && doc.PageBackground.Color.A > 0 {
		feats.bgColor = svgHexColor(doc.PageBackground.Color)
	}
	var pageCSS strings.Builder
	var docBaseCSS strings.Builder
	baseDispFam := baseFontFamily
	if (baseDispFam == "" || htmlDocxIsDefaultFamily(baseDispFam)) && baseStyle.fontEastAsia != "" && !htmlDocxIsDefaultFamily(baseStyle.fontEastAsia) {
		baseDispFam = baseStyle.fontEastAsia
	}
	if baseDispFam != "" && !htmlDocxIsDefaultFamily(baseDispFam) {
		if safeFam := htmlCSSFontFamilyValue(baseDispFam, ""); safeFam != "" {
			docBaseCSS.WriteString("font-family:")
			docBaseCSS.WriteString(safeFam)
			docBaseCSS.WriteByte(';')
		}
	}
	if baseStyle.fontSize > 0 && isFiniteFloat(baseStyle.fontSize) && math.Abs(baseStyle.fontSize-11.0) > 0.5 && math.Abs(baseStyle.fontSize-10.5) > 0.5 {
		docBaseCSS.WriteString("font-size:")
		docBaseCSS.WriteString(htmlFormatPt(baseStyle.fontSize))
		docBaseCSS.WriteString("pt;")
	}
	if docBaseCSS.Len() > 0 {
		pageCSS.WriteString(".oox-flow{")
		pageCSS.WriteString(docBaseCSS.String())
		pageCSS.WriteByte('}')
	}
	var outlines []htmlFlowOutlineNode
	var bodyBuf bytes.Buffer
	bodyW := bufio.NewWriter(&bodyBuf)
	headingSeq := 0
	svgSeq := 0
	fnSeq := 0
	enSeq := 0
	cmSeq := 0
	curSecW, curSecH := 595.28, 841.89
	var collectedNotes []htmlFlowNoteItem
	emittedFN := make(map[int]bool)
	emittedEN := make(map[int]bool)
	emittedCM := make(map[int]bool)
	emittedImgHashes := make(map[[32]byte]bool)
	matchedPages := make(map[int]bool)
	markImgHash := func(img *WordImage) {
		if img == nil {
			return
		}
		if len(img.Data) > 0 {
			emittedImgHashes[sha256.Sum256(img.Data)] = true
		}
		if len(img.SVGData) > 0 {
			emittedImgHashes[sha256.Sum256(img.SVGData)] = true
		}
	}
	var markBlocksImages func(blks []WordBlock)
	var markShapeImages func(sh *WordShape)
	var markRunImages func(run WordRun)
	markShapeImages = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if len(sh.ImageData) > 0 {
			emittedImgHashes[sha256.Sum256(sh.ImageData)] = true
		}
		for _, cim := range sh.ChildImages {
			markImgHash(cim)
		}
		markBlocksImages(sh.Blocks)
		for _, ch := range sh.Children {
			markShapeImages(ch)
		}
	}
	markRunImages = func(run WordRun) {
		markImgHash(run.Image)
		markShapeImages(run.Shape)
		if run.VML != nil {
			markImgHash(run.VML.PreviewImage)
			for _, blks := range run.VML.textBoxes {
				markBlocksImages(blks)
			}
		}
		if run.SDT != nil {
			for _, sr := range run.SDT.Runs {
				markRunImages(sr)
			}
			markBlocksImages(run.SDT.Blocks)
		}
		if run.Ruby != nil {
			for _, rr := range run.Ruby.Base {
				markRunImages(rr)
			}
			for _, rr := range run.Ruby.RubyText {
				markRunImages(rr)
			}
		}
	}
	markBlocksImages = func(blks []WordBlock) {
		for _, blk := range blks {
			switch resolveWordBlockKind(blk) {
			case "paragraph":
				if blk.Paragraph != nil {
					for _, r := range blk.Paragraph.Runs {
						markRunImages(r)
					}
				}
			case "table":
				if blk.Table != nil {
					for _, row := range blk.Table.Rows {
						for _, cell := range row.Cells {
							markBlocksImages(cell.Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					markBlocksImages(blk.SDT.Blocks)
					for _, r := range blk.SDT.Runs {
						markRunImages(r)
					}
				}
			case "altChunk":
				if blk.AltChunk != nil {
					markBlocksImages(blk.AltChunk.Blocks)
				}
			}
		}
	}
	var renderBlocks func(dst *bufio.Writer, blks []WordBlock, topLevel bool) error
	renderInlineImg := func(dst *bufio.Writer, img *WordImage, standalone bool) error {
		if img == nil {
			return nil
		}
		rawData := img.SVGData
		rawFmt := "svg"
		if len(rawData) == 0 {
			rawData = img.Data
			rawFmt = img.Format
		}
		if len(rawData) == 0 {
			return nil
		}
		markImgHash(img)
		hintW := int(math.Round(img.Width * 96.0 / 72.0))
		hintH := int(math.Round(img.Height * 96.0 / 72.0))
		mime, payload, err := htmlFlowEncodeBrowserPayloadWithDPI(ctx, rawData, rawFmt, hintW, hintH, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
		if err != nil || mime == "" || len(payload) == 0 {
			return err
		}
		if standalone {
			htmlFlowWriteFigure(dst, mime, payload, img.Alt)
		} else {
			htmlFlowWriteInlineImg(dst, mime, payload, img.Alt, img.Width, img.Height)
		}
		return nil
	}
	renderSignatureLine := func(dst *bufio.Writer, sl *WordSignatureLine, wPt, hPt float64) error {
		if sl == nil {
			return nil
		}
		if !isFiniteFloat(wPt) || wPt <= 0 {
			wPt = 192
		}
		if !isFiniteFloat(hPt) || hPt <= 0 {
			hPt = 96
		}
		elems := buildSignatureLineElements(SignatureLineSpec{
			Bounds:       gfxgo.RectXYWH(0, 0, wPt, hPt),
			Signer:       sl.SuggestedSigner,
			Title:        sl.SuggestedSigner2,
			Email:        sl.SuggestedSignerEmail,
			Instructions: sl.SigningInstructions,
		}, effFonts)
		if len(elems) == 0 {
			return nil
		}
		svgSeq++
		svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, gfxgo.RectXYWH(0, 0, wPt, hPt), "oox-shape-svg", strings.TrimSpace(sl.SuggestedSigner), "wsig"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
		if err != nil {
			return err
		}
		if svgStr != "" {
			feats.hasVector = true
			_, _ = dst.WriteString(`<figure class="oox-fig">`)
			_, _ = dst.WriteString(svgStr)
			_, _ = dst.WriteString(`</figure>`)
		}
		return nil
	}
	renderVML := func(dst *bufio.Writer, v *WordVML) error {
		if v == nil {
			return nil
		}
		if v.SignatureLine != nil {
			if err := renderSignatureLine(dst, v.SignatureLine, v.Width, v.Height); err != nil {
				return err
			}
		}
		if v.PreviewImage != nil && len(v.PreviewImage.Data) > 0 {
			if err := renderInlineImg(dst, v.PreviewImage, true); err != nil {
				return err
			}
		}
		if len(v.shapes) > 0 {
			vCtx := vmlRenderContext{
				fonts: effFonts,
				pageW: curSecW,
				pageH: curSecH,
				resolveRel: func(rid string) (string, []byte, string) {
					if v.pkg == nil || rid == "" {
						return "", nil, ""
					}
					if target, ok := v.pkg.resolveRel(v.PartPath, rid); ok {
						if raw, err := v.pkg.readPart(target); err == nil && len(raw) > 0 {
							emittedImgHashes[sha256.Sum256(raw)] = true
							_, maxMem := extractBaseImageLimits(htmlRenderLimitsFromContext(ctx))
							return target, raw, baseimg.DetectWithLimits(raw, maxMem)
						}
					}
					return "", nil, ""
				},
			}
			if elems, _ := renderVMLShapesToScene(v.shapes, vCtx); len(elems) > 0 {
				svgSeq++
				svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, gfxgo.Rect{}, "oox-shape-svg", "", "wvml"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
				if err != nil {
					return err
				}
				if svgStr != "" {
					feats.hasVector = true
					_, _ = dst.WriteString(`<figure class="oox-fig">`)
					_, _ = dst.WriteString(svgStr)
					_, _ = dst.WriteString(`</figure>`)
				}
			}
		}
		emittedTB := make(map[string]bool, len(v.textBoxes))
		for _, k := range v.textBoxOrder {
			if blks := v.textBoxes[k]; len(blks) > 0 && !emittedTB[k] {
				emittedTB[k] = true
				if err := renderBlocks(dst, blks, false); err != nil {
					return err
				}
			}
		}
		if len(emittedTB) < len(v.textBoxes) {
			rem := make([]string, 0, len(v.textBoxes)-len(emittedTB))
			for k := range v.textBoxes {
				if !emittedTB[k] {
					rem = append(rem, k)
				}
			}
			sort.Strings(rem)
			for _, k := range rem {
				if blks := v.textBoxes[k]; len(blks) > 0 {
					if err := renderBlocks(dst, blks, false); err != nil {
						return err
					}
				}
			}
		}
		if v.SignatureLine == nil && v.PreviewImage == nil && len(v.shapes) == 0 && len(v.textBoxes) == 0 && v.IsOLE {
			feats.hasFormControl = true
			lbl := "[OLE]"
			if strings.TrimSpace(v.OLEProgID) != "" {
				lbl = "[OLE: " + strings.TrimSpace(v.OLEProgID) + "]"
			}
			_, _ = dst.WriteString(`<div class="oox-ctrl">`)
			_, _ = dst.WriteString(html.EscapeString(lbl))
			_, _ = dst.WriteString(`</div>`)
		}
		return nil
	}
	var renderShape func(dst *bufio.Writer, sh *WordShape) error
	renderShape = func(dst *bufio.Writer, sh *WordShape) error {
		if sh == nil {
			return nil
		}
		if len(sh.ImageData) > 0 {
			emittedImgHashes[sha256.Sum256(sh.ImageData)] = true
		}
		var regShapeBlips func(s *WordShape)
		regShapeBlips = func(s *WordShape) {
			if s == nil {
				return
			}
			if len(s.ImageData) > 0 {
				emittedImgHashes[sha256.Sum256(s.ImageData)] = true
			}
			for _, c := range s.Children {
				regShapeBlips(c)
			}
		}
		regShapeBlips(sh)
		hasBlocks := len(sh.Blocks) > 0
		var ownElems []SceneElement
		htmlBuildWordShapeOwnSceneElements(sh, 0, 0, &ownElems)
		hasVisual := len(ownElems) > 0 && (!hasBlocks || sh.PresetGeometry != "" || sh.CustomPath != nil || sh.Fill != nil || sh.Stroke != nil || len(sh.ImageData) > 0)
		if hasBlocks && hasVisual {
			hasVisFill := sh.Fill != nil && sh.Fill.Kind != ScenePaintNone && (sh.Fill.Kind != ScenePaintSolid || sh.Fill.Color.A > 0)
			hasVisStroke := sh.Stroke != nil && sh.Stroke.Paint.Kind != ScenePaintNone && sh.Stroke.Width > 0
			hasNonPlainGeom := sh.CustomPath != nil || (sh.PresetGeometry != "" && sh.PresetGeometry != "rect" && sh.PresetGeometry != "textBox" && sh.PresetGeometry != "roundRect")
			isSimpleRect := !hasNonPlainGeom && (!hasVisFill || sh.Fill.Kind == ScenePaintSolid) && len(sh.ImageData) == 0 && sh.Rotation == 0 && !sh.FlipH && !sh.FlipV && sh.Effects == nil
			if isSimpleRect {
				feats.hasVector = true
				var boxCSS strings.Builder
				if hasVisFill && sh.Fill.Kind == ScenePaintSolid {
					boxCSS.WriteString("background-color:")
					boxCSS.WriteString(svgHexColor(sh.Fill.Color))
					boxCSS.WriteByte(';')
				}
				if hasVisStroke {
					if bc := htmlBorderToCSS(sh.Stroke); bc != "" {
						boxCSS.WriteString("border:")
						boxCSS.WriteString(bc)
						boxCSS.WriteByte(';')
					}
				}
				if sh.PresetGeometry == "roundRect" {
					boxCSS.WriteString("border-radius:10px;")
				}
				if sh.Width > 0 && isFiniteFloat(sh.Width) {
					boxCSS.WriteString("max-width:")
					boxCSS.WriteString(htmlFormatPt(sh.Width))
					boxCSS.WriteString("pt;")
				}
				if sh.Height > 0 && isFiniteFloat(sh.Height) {
					boxCSS.WriteString("min-height:")
					boxCSS.WriteString(htmlFormatPt(sh.Height))
					boxCSS.WriteString("pt;")
				}
				_, _ = dst.WriteString(`<div class="oox-shape-box"`)
				if boxCSS.Len() > 0 {
					_, _ = dst.WriteString(` style="`)
					_, _ = dst.WriteString(boxCSS.String())
					_ = dst.WriteByte('"')
				}
				_ = dst.WriteByte('>')
				if err := renderBlocks(dst, sh.Blocks, false); err != nil {
					return err
				}
				_, _ = dst.WriteString(`</div>`)
			} else {
				svgSeq++
				svgStr, err := htmlRenderElementsInlineSVG(ctx, ownElems, gfxgo.Rect{}, "oox-shape-svg", htmlCleanAltText(sh.Alt), "wsh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
				if err != nil {
					return err
				}
				if svgStr != "" {
					feats.hasVector = true
					var visCSS strings.Builder
					if sh.Width > 0 && isFiniteFloat(sh.Width) {
						visCSS.WriteString("max-width:")
						visCSS.WriteString(htmlFormatPt(sh.Width))
						visCSS.WriteString("pt;")
					}
					if sh.Height > 0 && isFiniteFloat(sh.Height) {
						visCSS.WriteString("min-height:")
						visCSS.WriteString(htmlFormatPt(sh.Height))
						visCSS.WriteString("pt;")
					}
					_, _ = dst.WriteString(`<div class="oox-shape-visual"`)
					if visCSS.Len() > 0 {
						_, _ = dst.WriteString(` style="`)
						_, _ = dst.WriteString(visCSS.String())
						_ = dst.WriteByte('"')
					}
					_, _ = dst.WriteString(`><div class="oox-shape-bg">`)
					_, _ = dst.WriteString(svgStr)
					_, _ = dst.WriteString(`</div><div class="oox-shape-fg">`)
					if err := renderBlocks(dst, sh.Blocks, false); err != nil {
						return err
					}
					_, _ = dst.WriteString(`</div></div>`)
				} else if err := renderBlocks(dst, sh.Blocks, false); err != nil {
					return err
				}
			}
		} else {
			if hasVisual {
				svgSeq++
				svgStr, err := htmlRenderElementsInlineSVG(ctx, ownElems, gfxgo.Rect{}, "oox-shape-svg", htmlCleanAltText(sh.Alt), "wsh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
				if err != nil {
					return err
				}
				if svgStr != "" {
					feats.hasVector = true
					_, _ = dst.WriteString(`<figure class="oox-fig">`)
					_, _ = dst.WriteString(svgStr)
					_, _ = dst.WriteString(`</figure>`)
				}
			}
			if hasBlocks {
				if err := renderBlocks(dst, sh.Blocks, false); err != nil {
					return err
				}
			}
		}
		for _, ch := range sh.ChildCharts {
			if ch == nil {
				continue
			}
			svgSeq++
			chHTML, err := htmlRenderChartInlineSVG(ctx, ch.Chart, ch.pkg, ch.PartPath, th, ch.Width, ch.Height, ch.Alt, "wch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
			if err != nil {
				return err
			}
			if chHTML != "" {
				feats.hasVector = true
				_, _ = dst.WriteString(chHTML)
			}
		}
		for _, sa := range sh.ChildSmartArts {
			if sa == nil {
				continue
			}
			svgSeq++
			saHTML, err := htmlRenderSmartArtInlineSVG(ctx, sa.Parts, th, sa.Width, sa.Height, sa.Alt, "wsa"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
			if err != nil {
				return err
			}
			if saHTML != "" {
				feats.hasVector = true
				_, _ = dst.WriteString(saHTML)
			}
		}
		for _, cim := range sh.ChildImages {
			if err := renderInlineImg(dst, cim, true); err != nil {
				return err
			}
		}
		for _, child := range sh.Children {
			if err := renderShape(dst, child); err != nil {
				return err
			}
		}
		return nil
	}
	var renderRuns func(dst *bufio.Writer, runs []WordRun, singleImageOnly, inHeading bool, pStyleID string) error
	renderNoteBlocksHTML := func(blks []WordBlock) (string, error) {
		if len(blks) == 0 {
			return "", nil
		}
		var nb bytes.Buffer
		nw := acquireHTMLBufioWriter(&nb)
		defer releaseHTMLBufioWriter(nw)
		if len(blks) == 1 && resolveWordBlockKind(blks[0]) == "paragraph" && blks[0].Paragraph != nil && blks[0].Paragraph.MathPara == nil {
			hasBlk := false
			for _, r := range blks[0].Paragraph.Runs {
				if htmlDocxRunIsBlock(r) {
					hasBlk = true
					break
				}
			}
			if !hasBlk {
				if err := renderRuns(nw, blks[0].Paragraph.Runs, false, false, blks[0].Paragraph.StyleID); err != nil {
					return "", err
				}
				_ = nw.Flush()
				return strings.TrimSpace(nb.String()), nil
			}
		}
		if err := renderBlocks(nw, blks, false); err != nil {
			return "", err
		}
		_ = nw.Flush()
		return strings.TrimSpace(nb.String()), nil
	}
	var runListHasFollowingContent func(runs []WordRun, idx int, outerFollowing bool) bool
	runListHasFollowingContent = func(runs []WordRun, idx int, outerFollowing bool) bool {
		for j := idx + 1; j < len(runs); j++ {
			rj := runs[j]
			if !docxRunVisible(rj, doc.RevisionMode) || rj.Hidden || rj.WebHidden {
				continue
			}
			if rj.Break || rj.PageBreak {
				return false
			}
			if rj.SDT != nil {
				if strings.EqualFold(rj.SDT.Type, "checkbox") && len(rj.SDT.Runs) == 0 {
					return true
				}
				if len(rj.SDT.Runs) > 0 {
					subOuter := false
					if len(rj.SDT.Blocks) == 0 {
						subOuter = runListHasFollowingContent(runs, j, outerFollowing)
					}
					return runListHasFollowingContent(rj.SDT.Runs, -1, subOuter)
				}
				if len(rj.SDT.Blocks) > 0 {
					return false
				}
				continue
			}
			if rj.Image != nil || rj.Math != nil || rj.Ruby != nil || rj.FormField != nil || rj.Control != nil || rj.Tab || rj.FootnoteID > 0 || rj.EndnoteID > 0 {
				return true
			}
			txt := htmlDocxResolveFieldText(rj.Text, rj.FieldFormat, fieldCtx, curPage, curSecIdx, totalPages)
			if nl := strings.IndexByte(txt, '\n'); nl >= 0 {
				return strings.TrimSpace(txt[:nl]) != ""
			}
			if strings.TrimSpace(txt) != "" {
				return true
			}
			if htmlDocxRunIsBlock(rj) {
				return false
			}
		}
		return outerFollowing
	}
	var renderOneRunInline func(dst *bufio.Writer, run WordRun, singleImageOnly, inHeading bool, pStyleID string, blockDst *bufio.Writer, hasFollowingNonSpace bool) error
	renderOneRunInline = func(dst *bufio.Writer, run WordRun, singleImageOnly, inHeading bool, pStyleID string, blockDst *bufio.Writer, hasFollowingNonSpace bool) error {
		for _, bm := range run.BookmarkNames {
			if bm = strings.TrimSpace(bm); bm != "" {
				_, _ = dst.WriteString(`<span id="bm-`)
				_, _ = dst.WriteString(html.EscapeString(bm))
				_, _ = dst.WriteString(`"></span>`)
			}
		}
		if run.PageBreak {
			feats.hasPageBreak = true
			if pageMap == nil || len(pageNorms) == 0 {
				curPage++
			}
			_, _ = blockDst.WriteString(`<div class="oox-page-break"></div>`)
		}
		if run.SDT != nil {
			if strings.EqualFold(run.SDT.Type, "checkbox") && len(run.SDT.Runs) == 0 {
				feats.hasFormControl = true
				_, _ = dst.WriteString(`<input class="oox-ctrl" type="checkbox" disabled`)
				if run.SDT.Checked {
					_, _ = dst.WriteString(` checked`)
				}
				_ = dst.WriteByte('>')
			}
			if len(run.SDT.Runs) > 0 {
				sdtOuter := hasFollowingNonSpace
				if len(run.SDT.Blocks) > 0 {
					sdtOuter = false
				}
				for si, sr := range run.SDT.Runs {
					if err := ctx.Err(); err != nil {
						return err
					}
					if !docxRunVisible(sr, doc.RevisionMode) || sr.Hidden || sr.WebHidden {
						markRunImages(sr)
						continue
					}
					if err := renderOneRunInline(dst, sr, false, inHeading, pStyleID, blockDst, runListHasFollowingContent(run.SDT.Runs, si, sdtOuter)); err != nil {
						return err
					}
				}
			}
			if len(run.SDT.Blocks) > 0 {
				if err := renderBlocks(blockDst, run.SDT.Blocks, false); err != nil {
					return err
				}
			}
			return nil
		}
		if run.FormField != nil {
			feats.hasFormControl = true
			ff := run.FormField
			switch strings.ToUpper(strings.TrimSpace(ff.Type)) {
			case "FORMCHECKBOX", "CHECKBOX":
				_, _ = dst.WriteString(`<input class="oox-ctrl" type="checkbox" disabled`)
				if ff.Checked || ff.DefaultChecked {
					_, _ = dst.WriteString(` checked`)
				}
				_ = dst.WriteByte('>')
			case "FORMDROPDOWN", "DROPDOWN":
				_, _ = dst.WriteString(`<select class="oox-ctrl" disabled>`)
				for idx, opt := range ff.ListEntries {
					_, _ = dst.WriteString(`<option`)
					if idx == ff.SelectedIndex {
						_, _ = dst.WriteString(` selected`)
					}
					_ = dst.WriteByte('>')
					_, _ = dst.WriteString(html.EscapeString(opt))
					_, _ = dst.WriteString(`</option>`)
				}
				_, _ = dst.WriteString(`</select>`)
			default:
				val := ff.TextValue
				if val == "" {
					val = ff.DefaultText
				}
				_, _ = dst.WriteString(`<span class="oox-form-text">`)
				_, _ = dst.WriteString(html.EscapeString(val))
				_, _ = dst.WriteString(`</span>`)
			}
		}
		if run.Control != nil {
			feats.hasFormControl = true
			lbl := strings.TrimSpace(run.Control.Name)
			if lbl == "" {
				lbl = "Control"
			}
			_, _ = dst.WriteString(`<span class="oox-ctrl">[`)
			_, _ = dst.WriteString(html.EscapeString(lbl))
			_, _ = dst.WriteString(`]</span>`)
		}
		if run.SignatureLine != nil {
			if err := renderSignatureLine(blockDst, run.SignatureLine, 192, 96); err != nil {
				return err
			}
		}
		if run.Ruby != nil {
			_, _ = dst.WriteString(`<ruby>`)
			if err := renderRuns(dst, run.Ruby.Base, false, inHeading, pStyleID); err != nil {
				return err
			}
			_, _ = dst.WriteString(`<rp>(</rp><rt>`)
			if err := renderRuns(dst, run.Ruby.RubyText, false, false, pStyleID); err != nil {
				return err
			}
			_, _ = dst.WriteString(`</rt><rp>)</rp></ruby>`)
		}
		if run.Image != nil {
			if err := renderInlineImg(dst, run.Image, singleImageOnly); err != nil {
				return err
			}
		}
		if run.Math != nil {
			svgSeq++
			mHTML, err := htmlRenderMathInlineSVG(ctx, run.Math, run.FontSize, run.Color, true, doc.MathProperties, "wm"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
			if err != nil {
				return err
			}
			if mHTML != "" {
				feats.hasMath = true
				_, _ = dst.WriteString(mHTML)
			}
		}
		if run.Chart != nil {
			svgSeq++
			chHTML, err := htmlRenderChartInlineSVG(ctx, run.Chart.Chart, run.Chart.pkg, run.Chart.PartPath, th, run.Chart.Width, run.Chart.Height, run.Chart.Alt, "wch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
			if err != nil {
				return err
			}
			if chHTML != "" {
				feats.hasVector = true
				_, _ = blockDst.WriteString(chHTML)
			}
		}
		if run.SmartArt != nil {
			svgSeq++
			saHTML, err := htmlRenderSmartArtInlineSVG(ctx, run.SmartArt.Parts, th, run.SmartArt.Width, run.SmartArt.Height, run.SmartArt.Alt, "wsa"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
			if err != nil {
				return err
			}
			if saHTML != "" {
				feats.hasVector = true
				_, _ = blockDst.WriteString(saHTML)
			}
		}
		if run.Shape != nil {
			if err := renderShape(blockDst, run.Shape); err != nil {
				return err
			}
		}
		if run.VML != nil {
			if err := renderVML(blockDst, run.VML); err != nil {
				return err
			}
		}
		if run.Break {
			_, _ = dst.WriteString(`<br>`)
		}
		if run.Tab {
			_, _ = dst.WriteString(`&emsp;`)
		}
		resolvedText := htmlDocxResolveFieldText(run.Text, run.FieldFormat, fieldCtx, curPage, curSecIdx, totalPages)
		if resolvedText != "" {
			inherited := htmlDocxResolveStyleChain(styleByID, defParaStyleID, doc.DocDefaults, pStyleID, run.StyleID, th)
			effSize := run.FontSize
			if effSize <= 0 {
				effSize = inherited.fontSize
			}
			runFam := htmlDocxPickFontForText(run.FontFamily, run.FontASCII, run.FontHighANSI, run.FontEastAsia, run.FontCS, resolvedText)
			inhFam := htmlDocxPickFontForText(inherited.fontFamily, inherited.fontASCII, inherited.fontHighANSI, inherited.fontEastAsia, inherited.fontCS, resolvedText)
			effFam := runFam
			if effFam == "" {
				effFam = inhFam
			}
			effBold := run.Bold
			if !run.ExplicitBold && !effBold && inherited.hasBold {
				effBold = inherited.bold
			}
			effItalic := run.Italic
			if !run.ExplicitItalic && !effItalic && inherited.hasItalic {
				effItalic = inherited.italic
			}
			effUnderline := run.Underline || (run.UnderlineStyle != "" && !strings.EqualFold(run.UnderlineStyle, "none"))
			if !run.ExplicitUnderline && !effUnderline && inherited.hasUnderline {
				effUnderline = inherited.underline
			}
			effStrike := run.Strikeout || run.DoubleStrike
			if !run.ExplicitStrikeout && !run.ExplicitDoubleStrike && !effStrike && inherited.hasStrikeout {
				effStrike = inherited.strikeout
			}
			hasOtherSpaceDecor := effStrike || (run.Highlight != nil && run.Highlight.A > 0) || (run.Shading != nil && run.Shading.A > 0) || (run.ShadingPaint != nil && run.ShadingPaint.Kind != ScenePaintNone) || run.Border != nil
			href := htmlNormalizeDOCXFlowHref(run.LinkURI, run.LinkAnchor)
			revKind := htmlDocxRunRevisionKind(run, doc.RevisionMode)
			hasParentUL := href != "" || revKind == "ins"
			canSuppressTrailUL := !doc.compatUlTrailSpace && (effUnderline || hasParentUL)
			effColor := run.Color
			hasEffColor := run.directColor || (!run.fromParsedStyle && !run.ColorAuto && run.Color.A > 0 && (run.Color.R > 0.02 || run.Color.G > 0.02 || run.Color.B > 0.02)) || (run.hasExplicitColor && !run.ColorAuto)
			if !hasEffColor && inherited.hasColor && !inherited.colorAuto {
				effColor = inherited.color
				hasEffColor = true
			}
			var st strings.Builder
			if !inHeading {
				hasDirectFont := run.directFontASCII || run.directFontHighANSI || run.directFontEA || run.directFontCS
				sizeDiffFromBase := effSize > 0 && isFiniteFloat(effSize) && math.Abs(effSize-baseFontSize) > 0.5
				sizeNonStd := effSize > 0 && isFiniteFloat(effSize) && math.Abs(effSize-11.0) > 0.5 && math.Abs(effSize-10.5) > 0.5
				if (run.directFontSize && sizeNonStd) || sizeDiffFromBase || (!run.fromParsedStyle && sizeNonStd) {
					st.WriteString("font-size:")
					st.WriteString(htmlFormatPt(effSize))
					st.WriteString("pt;")
				}
				famDiffFromBase := effFam != "" && !strings.EqualFold(effFam, baseFontFamily) && (!htmlDocxIsDefaultFamily(effFam) || !htmlDocxIsDefaultFamily(baseFontFamily))
				if hasDirectFont || famDiffFromBase || (!run.fromParsedStyle && effFam != "" && !htmlDocxIsDefaultFamily(effFam)) {
					if safeFam := htmlCSSFontFamilyValue(effFam, resolvedText); safeFam != "" {
						st.WriteString("font-family:")
						st.WriteString(html.EscapeString(safeFam))
						st.WriteByte(';')
					}
				}
				if hasEffColor && effColor.A > 0 && (effColor.R > 0.02 || effColor.G > 0.02 || effColor.B > 0.02) {
					st.WriteString("color:")
					st.WriteString(svgHexColor(effColor))
					st.WriteByte(';')
				}
			}
			if run.Highlight != nil && run.Highlight.A > 0 {
				st.WriteString("background-color:")
				st.WriteString(svgHexColor(*run.Highlight))
				st.WriteByte(';')
			} else if run.Shading != nil && run.Shading.A > 0 {
				st.WriteString("background-color:")
				st.WriteString(svgHexColor(*run.Shading))
				st.WriteByte(';')
			}
			emitBold := effBold && !inHeading
			writeLinkOpen := func() {
				_, _ = dst.WriteString(`<a href="`)
				_, _ = dst.WriteString(html.EscapeString(href))
				_ = dst.WriteByte('"')
				lowH := strings.ToLower(href)
				if strings.HasPrefix(lowH, "http://") || strings.HasPrefix(lowH, "https://") {
					_, _ = dst.WriteString(` target="_blank" rel="noopener noreferrer"`)
				}
				_ = dst.WriteByte('>')
			}
			writeRevOpen := func() {
				feats.hasRevisions = true
				revAuthor, revDate := htmlDocxRunRevisionMeta(run)
				_, _ = dst.WriteString(`<` + revKind + ` class="oox-rev-` + revKind + `"`)
				if revAuthor != "" {
					_, _ = dst.WriteString(` data-author="`)
					_, _ = dst.WriteString(html.EscapeString(revAuthor))
					_ = dst.WriteByte('"')
				}
				if revDate != "" {
					_, _ = dst.WriteString(` datetime="`)
					_, _ = dst.WriteString(html.EscapeString(revDate))
					_ = dst.WriteByte('"')
				}
				_ = dst.WriteByte('>')
			}
			emitTextSegment := func(segText string, suppressSegTrail bool) {
				if segText == "" {
					return
				}
				coreText := segText
				trailSpaces := ""
				if suppressSegTrail {
					trimmed := strings.TrimRight(segText, " \t")
					if len(trimmed) < len(segText) {
						coreText = trimmed
						trailSpaces = segText[len(trimmed):]
					}
				}
				writeStyledCore := func() {
					if st.Len() > 0 {
						_, _ = dst.WriteString(`<span style="`)
						_, _ = dst.WriteString(st.String())
						_, _ = dst.WriteString(`">`)
					}
					if emitBold {
						_, _ = dst.WriteString(`<strong>`)
					}
					if effItalic {
						_, _ = dst.WriteString(`<em>`)
					}
					if effUnderline {
						_, _ = dst.WriteString(`<u>`)
					}
					if effStrike {
						_, _ = dst.WriteString(`<s>`)
					}
					if run.Superscript {
						_, _ = dst.WriteString(`<sup>`)
					}
					if run.Subscript {
						_, _ = dst.WriteString(`<sub>`)
					}
					escapedCore := html.EscapeString(coreText)
					if effUnderline || hasOtherSpaceDecor {
						escapedCore = htmlPreserveDecorSpaces(escapedCore)
					}
					_, _ = dst.WriteString(strings.ReplaceAll(escapedCore, "\n", "<br>"))
					if run.Subscript {
						_, _ = dst.WriteString(`</sub>`)
					}
					if run.Superscript {
						_, _ = dst.WriteString(`</sup>`)
					}
					if effStrike {
						_, _ = dst.WriteString(`</s>`)
					}
					if effUnderline {
						_, _ = dst.WriteString(`</u>`)
					}
					if effItalic {
						_, _ = dst.WriteString(`</em>`)
					}
					if emitBold {
						_, _ = dst.WriteString(`</strong>`)
					}
					if st.Len() > 0 {
						_, _ = dst.WriteString(`</span>`)
					}
				}
				if trailSpaces != "" && hasParentUL {
					if revKind != "" {
						writeRevOpen()
					}
					if coreText != "" {
						if href != "" {
							writeLinkOpen()
						}
						writeStyledCore()
						if href != "" {
							_, _ = dst.WriteString(`</a>`)
						}
					}
					closeTrailSpan := false
					if revKind == "ins" {
						_, _ = dst.WriteString(`<span style="display:inline-block;text-decoration:none;`)
						if hasOtherSpaceDecor && st.Len() > 0 {
							_, _ = dst.WriteString(st.String())
						}
						_, _ = dst.WriteString(`">`)
						closeTrailSpan = true
					} else if hasOtherSpaceDecor && st.Len() > 0 {
						_, _ = dst.WriteString(`<span style="`)
						_, _ = dst.WriteString(st.String())
						_, _ = dst.WriteString(`">`)
						closeTrailSpan = true
					}
					if hasOtherSpaceDecor {
						if emitBold {
							_, _ = dst.WriteString(`<strong>`)
						}
						if effItalic {
							_, _ = dst.WriteString(`<em>`)
						}
						if effStrike {
							_, _ = dst.WriteString(`<s>`)
						}
						if run.Superscript {
							_, _ = dst.WriteString(`<sup>`)
						}
						if run.Subscript {
							_, _ = dst.WriteString(`<sub>`)
						}
						_, _ = dst.WriteString(htmlPreserveDecorSpaces(html.EscapeString(trailSpaces)))
						if run.Subscript {
							_, _ = dst.WriteString(`</sub>`)
						}
						if run.Superscript {
							_, _ = dst.WriteString(`</sup>`)
						}
						if effStrike {
							_, _ = dst.WriteString(`</s>`)
						}
						if effItalic {
							_, _ = dst.WriteString(`</em>`)
						}
						if emitBold {
							_, _ = dst.WriteString(`</strong>`)
						}
					} else {
						_, _ = dst.WriteString(html.EscapeString(trailSpaces))
					}
					if closeTrailSpan {
						_, _ = dst.WriteString(`</span>`)
					}
					if revKind != "" {
						_, _ = dst.WriteString(`</` + revKind + `>`)
					}
				} else {
					if href != "" {
						writeLinkOpen()
					}
					if revKind != "" {
						writeRevOpen()
					}
					if st.Len() > 0 {
						_, _ = dst.WriteString(`<span style="`)
						_, _ = dst.WriteString(st.String())
						_, _ = dst.WriteString(`">`)
					}
					if emitBold {
						_, _ = dst.WriteString(`<strong>`)
					}
					if effItalic {
						_, _ = dst.WriteString(`<em>`)
					}
					if coreText != "" {
						if effUnderline {
							_, _ = dst.WriteString(`<u>`)
						}
						if effStrike {
							_, _ = dst.WriteString(`<s>`)
						}
						if run.Superscript {
							_, _ = dst.WriteString(`<sup>`)
						}
						if run.Subscript {
							_, _ = dst.WriteString(`<sub>`)
						}
						escapedCore := html.EscapeString(coreText)
						if effUnderline || hasOtherSpaceDecor {
							escapedCore = htmlPreserveDecorSpaces(escapedCore)
						}
						_, _ = dst.WriteString(strings.ReplaceAll(escapedCore, "\n", "<br>"))
						if run.Subscript {
							_, _ = dst.WriteString(`</sub>`)
						}
						if run.Superscript {
							_, _ = dst.WriteString(`</sup>`)
						}
						if effStrike {
							_, _ = dst.WriteString(`</s>`)
						}
						if effUnderline {
							_, _ = dst.WriteString(`</u>`)
						}
					}
					if trailSpaces != "" {
						if effStrike {
							_, _ = dst.WriteString(`<s>`)
						}
						if run.Superscript {
							_, _ = dst.WriteString(`<sup>`)
						}
						if run.Subscript {
							_, _ = dst.WriteString(`<sub>`)
						}
						escapedTrail := html.EscapeString(trailSpaces)
						if hasOtherSpaceDecor {
							escapedTrail = htmlPreserveDecorSpaces(escapedTrail)
						}
						_, _ = dst.WriteString(escapedTrail)
						if run.Subscript {
							_, _ = dst.WriteString(`</sub>`)
						}
						if run.Superscript {
							_, _ = dst.WriteString(`</sup>`)
						}
						if effStrike {
							_, _ = dst.WriteString(`</s>`)
						}
					}
					if effItalic {
						_, _ = dst.WriteString(`</em>`)
					}
					if emitBold {
						_, _ = dst.WriteString(`</strong>`)
					}
					if st.Len() > 0 {
						_, _ = dst.WriteString(`</span>`)
					}
					if revKind != "" {
						_, _ = dst.WriteString(`</` + revKind + `>`)
					}
					if href != "" {
						_, _ = dst.WriteString(`</a>`)
					}
				}
			}
			if canSuppressTrailUL && strings.ContainsRune(resolvedText, '\n') {
				segs := strings.Split(resolvedText, "\n")
				for si, seg := range segs {
					if si > 0 {
						_, _ = dst.WriteString(`<br>`)
					}
					segSuppress := si < len(segs)-1 || !hasFollowingNonSpace
					emitTextSegment(seg, segSuppress)
				}
			} else {
				emitTextSegment(resolvedText, canSuppressTrailUL && !hasFollowingNonSpace)
			}
		}
		if (run.IsFootnoteRef || run.FootnoteID > 0) && run.FootnoteID > 0 {
			if fn, ok := footnoteMap[run.FootnoteID]; ok {
				fnSeq++
				nid := "fn-" + strconv.Itoa(fn.ID)
				rid := "fnref-" + strconv.Itoa(fn.ID)
				_, _ = dst.WriteString(`<a id="`)
				_, _ = dst.WriteString(rid)
				_, _ = dst.WriteString(`" class="oox-note-ref" href="#`)
				_, _ = dst.WriteString(nid)
				_, _ = dst.WriteString(`"><sup>[`)
				_, _ = dst.WriteString(strconv.Itoa(fnSeq))
				_, _ = dst.WriteString(`]</sup></a>`)
				if !emittedFN[fn.ID] {
					emittedFN[fn.ID] = true
					feats.hasNotes = true
					bodyH, berr := renderNoteBlocksHTML(fn.Blocks)
					if berr != nil {
						return berr
					}
					collectedNotes = append(collectedNotes, htmlFlowNoteItem{
						id:         nid,
						refID:      rid,
						bodyHTML:   bodyH,
						plainText:  strings.TrimSpace(docxStructuredBlocksPlainText(fn.Blocks, doc.RevisionMode)),
						backToText: l10n.backToText,
					})
				}
			}
		}
		if (run.IsEndnoteRef || run.EndnoteID > 0) && run.EndnoteID > 0 {
			if en, ok := endnoteMap[run.EndnoteID]; ok {
				enSeq++
				nid := "en-" + strconv.Itoa(en.ID)
				rid := "enref-" + strconv.Itoa(en.ID)
				_, _ = dst.WriteString(`<a id="`)
				_, _ = dst.WriteString(rid)
				_, _ = dst.WriteString(`" class="oox-note-ref" href="#`)
				_, _ = dst.WriteString(nid)
				_, _ = dst.WriteString(`"><sup>[E`)
				_, _ = dst.WriteString(strconv.Itoa(enSeq))
				_, _ = dst.WriteString(`]</sup></a>`)
				if !emittedEN[en.ID] {
					emittedEN[en.ID] = true
					feats.hasNotes = true
					bodyH, berr := renderNoteBlocksHTML(en.Blocks)
					if berr != nil {
						return berr
					}
					collectedNotes = append(collectedNotes, htmlFlowNoteItem{
						id:         nid,
						refID:      rid,
						bodyHTML:   bodyH,
						plainText:  strings.TrimSpace(docxStructuredBlocksPlainText(en.Blocks, doc.RevisionMode)),
						backToText: l10n.backToText,
					})
				}
			}
		}
		if opts.IncludeNotes || doc.ShowComments {
			for _, cid := range run.CommentIDs {
				if emittedCM[cid] {
					continue
				}
				if cm, ok := commentMap[cid]; ok {
					emittedCM[cid] = true
					cmSeq++
					nid := "cm-" + strconv.Itoa(cm.ID)
					rid := "cmref-" + strconv.Itoa(cm.ID)
					feats.hasNotes = true
					_, _ = dst.WriteString(`<a id="`)
					_, _ = dst.WriteString(rid)
					_, _ = dst.WriteString(`" class="oox-cmt-mark" href="#`)
					_, _ = dst.WriteString(nid)
					_, _ = dst.WriteString(`"><sup>[`)
					_, _ = dst.WriteString(html.EscapeString(l10n.commentsHeading))
					_, _ = dst.WriteString(strconv.Itoa(cmSeq))
					_, _ = dst.WriteString(`]</sup></a>`)
					bodyH, berr := renderNoteBlocksHTML(cm.Blocks)
					if berr != nil {
						return berr
					}
					collectedNotes = append(collectedNotes, htmlFlowNoteItem{
						id:         nid,
						refID:      rid,
						author:     cm.Author,
						bodyHTML:   bodyH,
						plainText:  strings.TrimSpace(docxStructuredBlocksPlainText(cm.Blocks, doc.RevisionMode)),
						backToText: l10n.backToText,
					})
				}
			}
		}
		return nil
	}
	renderRuns = func(dst *bufio.Writer, runs []WordRun, singleImageOnly, inHeading bool, pStyleID string) error {
		for ri, run := range runs {
			if err := ctx.Err(); err != nil {
				return err
			}
			if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
				markRunImages(run)
				continue
			}
			if err := renderOneRunInline(dst, run, singleImageOnly, inHeading, pStyleID, dst, runListHasFollowingContent(runs, ri, false)); err != nil {
				return err
			}
		}
		return nil
	}
	renderWordTable := func(dst *bufio.Writer, tbl *WordTable) error {
		if tbl == nil || len(tbl.Rows) == 0 {
			return nil
		}
		feats.hasTable = true
		numRows := len(tbl.Rows)
		numCols := len(tbl.ColWidths)
		for _, row := range tbl.Rows {
			c := max(row.GridBefore, 0)
			for _, cell := range row.Cells {
				c += max(cell.ColSpan, 1)
			}
			if c > numCols {
				numCols = c
			}
		}
		if numCols <= 0 {
			return nil
		}
		grid := make([][]*WordTableCell, numRows)
		rsGrid := make([][]int, numRows)
		csGrid := make([][]int, numRows)
		declaredRS := make([][]int, numRows)
		vMergeRow := make([]int, numCols)
		vMergeTail := make([][]*WordTableCell, numRows)
		for ri := range vMergeTail {
			vMergeTail[ri] = make([]*WordTableCell, numCols)
		}
		vMergeCol := make([]int, numCols)
		for ci := range vMergeRow {
			vMergeRow[ci] = -1
			vMergeCol[ci] = -1
		}
		for ri, row := range tbl.Rows {
			grid[ri] = make([]*WordTableCell, numCols)
			rsGrid[ri] = make([]int, numCols)
			csGrid[ri] = make([]int, numCols)
			declaredRS[ri] = make([]int, numCols)
			gridBefore := min(max(row.GridBefore, 0), numCols)
			for ci := 0; ci < gridBefore; ci++ {
				vMergeRow[ci] = -1
				vMergeCol[ci] = -1
				rsGrid[ri][ci] = 1
				csGrid[ri][ci] = 1
			}
			seenAnchor := make(map[[2]int]bool)
			col := gridBefore
			for idx := range row.Cells {
				cell := &tbl.Rows[ri].Cells[idx]
				span := max(cell.ColSpan, 1)
				if col >= numCols {
					break
				}
				if col+span > numCols {
					span = numCols - col
				}
				if cell.VMergeContinue {
					ar, ac := vMergeRow[col], vMergeCol[col]
					if ar >= 0 && ar < ri && ac >= 0 {
						ak := [2]int{ar, ac}
						if !seenAnchor[ak] {
							seenAnchor[ak] = true
							rsGrid[ar][ac]++
						}
						vMergeTail[ar][ac] = cell
					}
					for k := col; k < col+span; k++ {
						rsGrid[ri][k] = 0
						csGrid[ri][k] = 0
					}
				} else {
					grid[ri][col] = cell
					rsGrid[ri][col] = 1
					declaredRS[ri][col] = max(cell.RowSpan, 1)
					csGrid[ri][col] = span
					for k := col + 1; k < col+span; k++ {
						rsGrid[ri][k] = 0
						csGrid[ri][k] = 0
					}
					for k := col; k < col+span; k++ {
						vMergeRow[k] = ri
						vMergeCol[k] = col
					}
				}
				col += span
			}
			for ci := col; ci < numCols; ci++ {
				vMergeRow[ci] = -1
				vMergeCol[ci] = -1
			}
		}
		for ri := 0; ri < numRows; ri++ {
			for ci := 0; ci < numCols; ci++ {
				if grid[ri][ci] == nil || rsGrid[ri][ci] <= 0 || declaredRS[ri][ci] <= rsGrid[ri][ci] {
					continue
				}
				cs := max(csGrid[ri][ci], 1)
				want := min(declaredRS[ri][ci], numRows-ri)
				for rsGrid[ri][ci] < want {
					nextR := ri + rsGrid[ri][ci]
					blocked := false
					for k := ci; k < min(ci+cs, numCols); k++ {
						if grid[nextR][k] != nil || rsGrid[nextR][k] > 0 {
							blocked = true
							break
						}
					}
					if blocked {
						break
					}
					rsGrid[ri][ci]++
				}
			}
		}
		sharedBorders := docxComputeTableSharedBorders(tbl)
		wrapCls := "oox-table-wrap"
		if htmlDocxTableIsBorderless(tbl) {
			wrapCls = "oox-table-wrap oox-table-borderless"
		}
		_, _ = dst.WriteString(`<div class="` + wrapCls + `"><table class="oox-table">`)
		if len(tbl.ColWidths) > 0 {
			totalW := 0.0
			for _, cw := range tbl.ColWidths {
				if cw > 0 && isFiniteFloat(cw) {
					totalW += cw
				}
			}
			if isFiniteFloat(totalW) && totalW > 0 {
				_, _ = dst.WriteString(`<colgroup>`)
				for _, cw := range tbl.ColWidths {
					pct := (cw / totalW) * 100.0
					if cw > 0 && isFiniteFloat(cw) && isFiniteFloat(pct) && pct > 0 {
						fmt.Fprintf(dst, `<col style="width:%.2f%%">`, pct)
					} else {
						_, _ = dst.WriteString(`<col>`)
					}
				}
				_, _ = dst.WriteString(`</colgroup>`)
			}
		}
		headerRows := 0
		for ri, row := range tbl.Rows {
			if row.IsHeader && ri == headerRows {
				headerRows++
			} else {
				break
			}
		}
		headerCrossesBody := false
		if headerRows > 0 && headerRows < numRows {
			for ri := 0; ri < headerRows && !headerCrossesBody; ri++ {
				for ci := 0; ci < numCols; ci++ {
					if rsGrid[ri][ci] <= 0 || csGrid[ri][ci] <= 0 {
						continue
					}
					if ri+min(rsGrid[ri][ci], numRows-ri) > headerRows {
						headerCrossesBody = true
						break
					}
				}
			}
		}
		emitRow := func(ri int, asHeader bool) error {
			_, _ = dst.WriteString(`<tr>`)
			tag := "td"
			if asHeader {
				tag = "th"
			}
			for ci := 0; ci < numCols; ci++ {
				if rsGrid[ri][ci] == 0 || csGrid[ri][ci] == 0 {
					continue
				}
				cell := grid[ri][ci]
				if cell == nil {
					padSpan := 1
					for ci+padSpan < numCols && grid[ri][ci+padSpan] == nil && rsGrid[ri][ci+padSpan] == 1 && csGrid[ri][ci+padSpan] == 1 {
						padSpan++
					}
					_, _ = dst.WriteString(`<` + tag + ` class="oox-grid-pad"`)
					if padSpan > 1 {
						_, _ = dst.WriteString(` colspan="`)
						_, _ = dst.WriteString(strconv.Itoa(padSpan))
						_ = dst.WriteByte('"')
					}
					_, _ = dst.WriteString(` style="border:none;background:transparent"></` + tag + `>`)
					ci += padSpan - 1
					continue
				}
				rs := min(max(rsGrid[ri][ci], 1), numRows-ri)
				cs := max(csGrid[ri][ci], 1)
				_, _ = dst.WriteString(`<` + tag)
				if rs > 1 {
					_, _ = dst.WriteString(` rowspan="`)
					_, _ = dst.WriteString(strconv.Itoa(rs))
					_ = dst.WriteByte('"')
				}
				if cs > 1 {
					_, _ = dst.WriteString(` colspan="`)
					_, _ = dst.WriteString(strconv.Itoa(cs))
					_ = dst.WriteByte('"')
				}
				var st strings.Builder
				if len(cell.Blocks) == 1 && resolveWordBlockKind(cell.Blocks[0]) == "paragraph" && cell.Blocks[0].Paragraph != nil {
					if al := htmlParagraphAlignCSS(cell.Blocks[0].Paragraph.Align); al != "" {
						st.WriteString("text-align:")
						st.WriteString(al)
						st.WriteByte(';')
					}
				}
				if va := htmlVAlignCSS(cell.VerticalAlign); va != "" {
					st.WriteString("vertical-align:")
					st.WriteString(va)
					st.WriteByte(';')
				}
				if cell.Shading != nil && cell.Shading.A > 0 {
					st.WriteString("background-color:")
					st.WriteString(svgHexColor(*cell.Shading))
					st.WriteByte(';')
				} else if tbl.Shading != nil && tbl.Shading.A > 0 {
					st.WriteString("background-color:")
					st.WriteString(svgHexColor(*tbl.Shading))
					st.WriteByte(';')
				}
				sideNames := [4]string{"border-top", "border-right", "border-bottom", "border-left"}
				for si := 0; si < 4; si++ {
					if bc := htmlDocxSharedCellBorderCSS(tbl, sharedBorders, cell, vMergeTail[ri][ci], ri, ci, rs, cs, numRows, numCols, si); bc != "" {
						st.WriteString(sideNames[si])
						st.WriteByte(':')
						st.WriteString(bc)
						st.WriteByte(';')
					}
				}
				if st.Len() > 0 {
					_, _ = dst.WriteString(` style="`)
					_, _ = dst.WriteString(st.String())
					_ = dst.WriteByte('"')
				}
				_ = dst.WriteByte('>')
				if len(cell.Blocks) == 1 && resolveWordBlockKind(cell.Blocks[0]) == "paragraph" && cell.Blocks[0].Paragraph != nil {
					cp := cell.Blocks[0].Paragraph
					if cp.MathPara != nil {
						svgSeq++
						mHTML, err := htmlRenderMathInlineSVG(ctx, cp.MathPara, 11, gfxgo.Black, false, doc.MathProperties, "wcm"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
						if err != nil {
							return err
						}
						if mHTML != "" {
							feats.hasMath = true
							_, _ = dst.WriteString(mHTML)
						}
					}
					if err := renderRuns(dst, cp.Runs, false, false, cp.StyleID); err != nil {
						return err
					}
				} else if len(cell.Blocks) > 0 {
					if err := renderBlocks(dst, cell.Blocks, false); err != nil {
						return err
					}
				}
				_, _ = dst.WriteString(`</` + tag + `>`)
			}
			_, _ = dst.WriteString(`</tr>`)
			return nil
		}
		if headerCrossesBody {
			_, _ = dst.WriteString(`<tbody>`)
			for ri := 0; ri < numRows; ri++ {
				if err := emitRow(ri, ri < headerRows); err != nil {
					return err
				}
			}
			_, _ = dst.WriteString(`</tbody>`)
		} else {
			if headerRows > 0 {
				_, _ = dst.WriteString(`<thead>`)
				for ri := 0; ri < headerRows; ri++ {
					if err := emitRow(ri, true); err != nil {
						return err
					}
				}
				_, _ = dst.WriteString(`</thead>`)
			}
			if headerRows < numRows {
				_, _ = dst.WriteString(`<tbody>`)
				for ri := headerRows; ri < numRows; ri++ {
					if err := emitRow(ri, false); err != nil {
						return err
					}
				}
				_, _ = dst.WriteString(`</tbody>`)
			}
		}
		_, _ = dst.WriteString(`</table></div>`)
		return nil
	}
	resolveBlockPages := func(blk WordBlock) (map[int]bool, int) {
		pgSet := make(map[int]bool)
		if pageMap == nil || len(pageNorms) == 0 {
			pgSet[curPage] = true
			return pgSet, curPage
		}
		kind := resolveWordBlockKind(blk)
		if kind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			if p.PageBreakBefore && curPage+1 < len(pageNorms) {
				curPage++
			}
			txt, _ := docxParagraphNonMathTextWithMode(p, doc.RevisionMode)
			if txt == "" && p.MathPara != nil {
				txt = strings.TrimSpace(p.MathPara.PlainText())
			}
			norm := htmlFlowBuildAnchorNeedle(htmlFlowNormText(txt), 48)
			if norm != "" {
				if pg, ok := findForwardPage(curPage, norm, htmlFlowCompactText(norm)); ok {
					curPage = pg
				}
			}
			pgSet[curPage] = true
			for _, run := range p.Runs {
				if run.Image != nil && len(run.Image.Data) > 0 {
					sum := sha256.Sum256(run.Image.Data)
					for pIdx, hSet := range pageImgHashes {
						if hSet[sum] {
							pgSet[pIdx] = true
						}
					}
				}
			}
			return pgSet, curPage
		}
		if kind == "table" && blk.Table != nil {
			searchStart := curPage
			for _, row := range blk.Table.Rows {
				for _, cell := range row.Cells {
					if cell.VMergeContinue {
						continue
					}
					nd := htmlFlowBuildAnchorNeedle(htmlFlowNormText(docxStructuredBlocksPlainText(cell.Blocks, doc.RevisionMode)), 36)
					if nd == "" {
						continue
					}
					if pg, ok := findForwardPage(searchStart, nd, htmlFlowCompactText(nd)); ok {
						pgSet[pg] = true
						if pg > searchStart {
							searchStart = pg
						}
						if pg > curPage {
							curPage = pg
						}
						break
					}
				}
			}
			if len(pgSet) == 0 {
				pgSet[curPage] = true
			}
			return pgSet, curPage
		}
		pgSet[curPage] = true
		return pgSet, curPage
	}
	renderParaRunsSplitBlocks := func(dst *bufio.Writer, runs []WordRun, pStyleStr string, bookmarks []string, pStyleID string) error {
		pOpenTag := `<p>`
		if pStyleStr != "" {
			pOpenTag = `<p style="` + pStyleStr + `">`
		}
		pOpen := false
		bmEmitted := false
		emitBMs := func() {
			if bmEmitted {
				return
			}
			bmEmitted = true
			for _, bm := range bookmarks {
				if bm = strings.TrimSpace(bm); bm != "" {
					_, _ = dst.WriteString(`<span id="bm-`)
					_, _ = dst.WriteString(html.EscapeString(bm))
					_, _ = dst.WriteString(`"></span>`)
				}
			}
		}
		openP := func() {
			if !pOpen {
				_, _ = dst.WriteString(pOpenTag)
				pOpen = true
				emitBMs()
			}
		}
		closeP := func() {
			if pOpen {
				_, _ = dst.WriteString(`</p>`)
				pOpen = false
			}
		}
		for ri, run := range runs {
			if err := ctx.Err(); err != nil {
				return err
			}
			if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
				markRunImages(run)
				continue
			}
			hasFollow := runListHasFollowingContent(runs, ri, false)
			if htmlDocxRunIsBlock(run) {
				var inBuf, blkBuf bytes.Buffer
				inW := acquireHTMLBufioWriter(&inBuf)
				blkW := acquireHTMLBufioWriter(&blkBuf)
				err := renderOneRunInline(inW, run, false, false, pStyleID, blkW, hasFollow)
				_ = inW.Flush()
				_ = blkW.Flush()
				releaseHTMLBufioWriter(inW)
				releaseHTMLBufioWriter(blkW)
				if err != nil {
					return err
				}
				if inBuf.Len() > 0 {
					openP()
					_, _ = dst.Write(inBuf.Bytes())
				}
				if blkBuf.Len() > 0 {
					closeP()
					if len(bookmarks) > 0 {
						emitBMs()
					}
					_, _ = dst.Write(blkBuf.Bytes())
				}
				continue
			}
			openP()
			if err := renderOneRunInline(dst, run, false, false, pStyleID, dst, hasFollow); err != nil {
				return err
			}
		}
		closeP()
		return nil
	}
	renderBlocks = func(dst *bufio.Writer, blks []WordBlock, topLevel bool) error {
		listW := htmlFlowListWriter{bw: dst}
		for _, blk := range blks {
			if err := ctx.Err(); err != nil {
				return err
			}
			kind := resolveWordBlockKind(blk)
			blockPage := curPage
			if topLevel && (partialPages || len(pageNorms) > 1) {
				if kind == "paragraph" || kind == "table" {
					pgSet, bp := resolveBlockPages(blk)
					blockPage = bp
					if partialPages {
						hit := false
						for p := range pgSet {
							if selectedPageSet[p] {
								hit = true
								matchedPages[p] = true
							}
						}
						if !hit {
							continue
						}
					}
				}
			}
			switch kind {
			case "paragraph":
				p := blk.Paragraph
				if p == nil {
					continue
				}
				if p.PageBreakBefore {
					listW.close()
					feats.hasPageBreak = true
					if pageMap == nil || len(pageNorms) == 0 {
						curPage++
					}
					_, _ = dst.WriteString(`<div class="oox-page-break"></div>`)
				}
				for _, run := range p.Runs {
					if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
						markRunImages(run)
					}
				}
				hasRuns, imgRunCount, nonImgRunCount := htmlDocxRunsHaveVisible(p.Runs, doc.RevisionMode)
				hasVisibleContent := p.MathPara != nil || hasRuns
				if !hasVisibleContent {
					continue
				}
				singleImgOnly := imgRunCount == 1 && nonImgRunCount == 0 && p.MathPara == nil && p.OutlineLevel == 0 && p.ListID == 0 && p.ListLabel == ""
				if p.ListID == 0 && p.ListLabel == "" {
					listW.close()
				}
				if p.MathPara != nil && nonImgRunCount == 0 && imgRunCount == 0 && p.OutlineLevel == 0 && p.ListID == 0 && p.ListLabel == "" {
					listW.close()
					svgSeq++
					mHTML, err := htmlRenderMathInlineSVG(ctx, p.MathPara, 12, gfxgo.Black, false, doc.MathProperties, "wmp"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
					if err != nil {
						return err
					}
					if mHTML != "" {
						feats.hasMath = true
						_, _ = dst.WriteString(mHTML)
					}
					continue
				}
				if singleImgOnly {
					if err := renderRuns(dst, p.Runs, true, false, p.StyleID); err != nil {
						return err
					}
					continue
				}
				var pStyle strings.Builder
				if al := htmlParagraphAlignCSS(p.Align); al != "" {
					pStyle.WriteString("text-align:")
					pStyle.WriteString(al)
					pStyle.WriteByte(';')
				}
				if p.Shading != nil && p.Shading.A > 0 {
					pStyle.WriteString("background-color:")
					pStyle.WriteString(svgHexColor(*p.Shading))
					pStyle.WriteByte(';')
				}
				sideNames := [4]string{"border-top", "border-right", "border-bottom", "border-left"}
				for si := 0; si < 4; si++ {
					if bc := htmlBorderToCSS(p.Borders[si]); bc != "" {
						pStyle.WriteString(sideNames[si])
						pStyle.WriteByte(':')
						pStyle.WriteString(bc)
						pStyle.WriteByte(';')
					}
				}
				emitBookmarks := func(target *bufio.Writer) {
					for _, bm := range p.Bookmarks {
						if bm = strings.TrimSpace(bm); bm != "" {
							_, _ = target.WriteString(`<span id="bm-`)
							_, _ = target.WriteString(html.EscapeString(bm))
							_, _ = target.WriteString(`"></span>`)
						}
					}
				}
				if p.OutlineLevel > 0 {
					listW.close()
					lvl := min(max(p.OutlineLevel, 1), 6)
					headingSeq++
					hid := "h-" + strconv.Itoa(headingSeq)
					hPlain, _ := docxParagraphNonMathTextWithMode(p, doc.RevisionMode)
					hPlain = strings.TrimSpace(htmlDocxResolveFieldText(hPlain, "", fieldCtx, blockPage, curSecIdx, totalPages))
					if hPlain == "" && p.MathPara != nil {
						hPlain = strings.TrimSpace(p.MathPara.PlainText())
					}
					realPg := blockPage
					if key := htmlFlowNormText(hPlain); key != "" {
						if pgs := outlinePageByTitle[key]; len(pgs) > 0 {
							realPg = pgs[0]
							outlinePageByTitle[key] = pgs[1:]
						}
					}
					if hPlain != "" && topLevel {
						outlines = append(outlines, htmlFlowOutlineNode{
							title:    hPlain,
							page:     max(realPg, 0),
							anchorID: hid,
						})
					}
					var postBlocks bytes.Buffer
					postW := acquireHTMLBufioWriter(&postBlocks)
					_, _ = dst.WriteString(`<h`)
					_, _ = dst.WriteString(strconv.Itoa(lvl))
					_, _ = dst.WriteString(` id="`)
					_, _ = dst.WriteString(hid)
					_ = dst.WriteByte('"')
					if pStyle.Len() > 0 {
						_, _ = dst.WriteString(` style="`)
						_, _ = dst.WriteString(pStyle.String())
						_ = dst.WriteByte('"')
					}
					_ = dst.WriteByte('>')
					emitBookmarks(dst)
					for ri, run := range p.Runs {
						if err := ctx.Err(); err != nil {
							releaseHTMLBufioWriter(postW)
							return err
						}
						if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
							markRunImages(run)
							continue
						}
						if err := renderOneRunInline(dst, run, false, true, p.StyleID, postW, runListHasFollowingContent(p.Runs, ri, false)); err != nil {
							releaseHTMLBufioWriter(postW)
							return err
						}
					}
					if p.MathPara != nil {
						svgSeq++
						mHTML, err := htmlRenderMathInlineSVG(ctx, p.MathPara, 12, gfxgo.Black, true, doc.MathProperties, "wmp"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
						if err != nil {
							releaseHTMLBufioWriter(postW)
							return err
						}
						if mHTML != "" {
							feats.hasMath = true
							_, _ = dst.WriteString(mHTML)
						}
					}
					_, _ = dst.WriteString(`</h`)
					_, _ = dst.WriteString(strconv.Itoa(lvl))
					_ = dst.WriteByte('>')
					_ = postW.Flush()
					releaseHTMLBufioWriter(postW)
					if postBlocks.Len() > 0 {
						_, _ = dst.Write(postBlocks.Bytes())
					}
				} else if p.ListID > 0 || p.ListLabel != "" {
					tag := "ul"
					styleType := ""
					startNum := 1
					emitManualPrefix := false
					manualLabel := ""
					if p.ListID > 0 {
						compLabel, isCustom, fmtName, cfgStart, indentPt := htmlDocxAdvanceList(listState, p)
						t, st := htmlListStyleFromWordFormat(fmtName)
						if t != "" {
							tag = t
							styleType = st
						}
						if cfgStart > 0 {
							startNum = cfgStart
						}
						if isCustom && compLabel != "" {
							styleType = "none"
							emitManualPrefix = true
							manualLabel = compLabel
							if indentPt > 0 && isFiniteFloat(indentPt) && p.ListLevel > 0 {
								pStyle.WriteString("padding-left:")
								pStyle.WriteString(htmlFormatPt(indentPt * 0.25))
								pStyle.WriteString("pt;")
							}
						}
					}
					if p.ListID == 0 && strings.TrimSpace(p.ListLabel) != "" {
						styleType = "none"
						emitManualPrefix = true
						manualLabel = p.ListLabel
						li := strings.TrimSpace(p.ListLabel)
						if r := rune(li[0]); unicode.IsDigit(r) {
							tag = "ol"
						}
					} else if !emitManualPrefix && styleType == "" && strings.TrimSpace(p.ListLabel) != "" {
						li := strings.TrimSpace(p.ListLabel)
						if r := rune(li[0]); unicode.IsDigit(r) {
							tag = "ol"
							styleType = "decimal"
						}
					}
					listW.beginItem(tag, max(p.ListLevel, 0), styleType, p.ListID, startNum, pStyle.String())
					emitBookmarks(dst)
					if emitManualPrefix {
						if p.ListID > 0 {
							_, _ = dst.WriteString(`<span class="oox-list-marker">`)
							_, _ = dst.WriteString(html.EscapeString(manualLabel))
							_, _ = dst.WriteString(`</span>`)
						} else {
							_, _ = dst.WriteString(html.EscapeString(manualLabel))
						}
					}
					if err := renderRuns(dst, p.Runs, false, false, p.StyleID); err != nil {
						return err
					}
					if p.MathPara != nil {
						svgSeq++
						mHTML, err := htmlRenderMathInlineSVG(ctx, p.MathPara, 12, gfxgo.Black, false, doc.MathProperties, "wmp"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
						if err != nil {
							return err
						}
						if mHTML != "" {
							feats.hasMath = true
							_, _ = dst.WriteString(mHTML)
						}
					}
				} else {
					if p.MathPara != nil {
						svgSeq++
						mHTML, err := htmlRenderMathInlineSVG(ctx, p.MathPara, 12, gfxgo.Black, false, doc.MathProperties, "wmp"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
						if err != nil {
							return err
						}
						if mHTML != "" {
							feats.hasMath = true
							_, _ = dst.WriteString(mHTML)
						}
					}
					if err := renderParaRunsSplitBlocks(dst, p.Runs, pStyle.String(), p.Bookmarks, p.StyleID); err != nil {
						return err
					}
				}
			case "table":
				listW.close()
				if err := renderWordTable(dst, blk.Table); err != nil {
					return err
				}
			case "sdt":
				listW.close()
				if blk.SDT != nil {
					if err := renderBlocks(dst, blk.SDT.Blocks, topLevel); err != nil {
						return err
					}
					if len(blk.SDT.Runs) > 0 {
						if has, _, _ := htmlDocxRunsHaveVisible(blk.SDT.Runs, doc.RevisionMode); has {
							if err := renderParaRunsSplitBlocks(dst, blk.SDT.Runs, "", nil, ""); err != nil {
								return err
							}
						}
					}
				}
			case "altChunk":
				listW.close()
				if blk.AltChunk != nil {
					if err := renderBlocks(dst, blk.AltChunk.Blocks, topLevel); err != nil {
						return err
					}
				}
			}
		}
		listW.close()
		return nil
	}
	pickSectionHF := func(defHF, firstHF, evenHF *WordHeaderFooter, diffFirst, diffOddEven bool) *WordHeaderFooter {
		hasVis := func(hf *WordHeaderFooter) bool {
			return hf != nil && len(hf.Blocks) > 0 && htmlDocxBlocksHaveVisible(hf.Blocks, doc.RevisionMode)
		}
		var chosen *WordHeaderFooter
		if diffFirst && hasVis(firstHF) && (!hasVis(defHF) || (partialPages && selectedPageSet[0] && len(selectedPageSet) == 1) || totalPages <= 1) {
			chosen = firstHF
		} else if hasVis(defHF) {
			chosen = defHF
		} else if diffFirst && hasVis(firstHF) {
			chosen = firstHF
		} else if diffOddEven && hasVis(evenHF) {
			chosen = evenHF
		}
		for _, cand := range []*WordHeaderFooter{defHF, firstHF, evenHF} {
			if cand != nil && cand != chosen {
				markBlocksImages(cand.Blocks)
			}
		}
		return chosen
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for si, sec := range doc.Sections {
		if sec == nil {
			continue
		}
		curSecIdx = si
		if (pageMap == nil || len(pageNorms) == 0) && si < len(fieldCtx.secStartPage) {
			curPage = fieldCtx.secStartPage[si]
		}
		pw, ph := sec.PageWidth, sec.PageHeight
		if !isFiniteFloat(pw) || !isFiniteFloat(ph) || pw <= 0 || ph <= 0 {
			pw, ph = 595.28, 841.89
		}
		if sec.Landscape && pw < ph {
			pw, ph = ph, pw
		}
		curSecW, curSecH = pw, ph
		var secBodyBuf bytes.Buffer
		secBodyW := bufio.NewWriter(&secBodyBuf)
		if err := renderBlocks(secBodyW, sec.Blocks, true); err != nil {
			return err
		}
		if err := secBodyW.Flush(); err != nil {
			return err
		}
		if partialPages && secBodyBuf.Len() == 0 {
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.FirstHeader, sec.EvenHeader, sec.Footer, sec.FirstFooter, sec.EvenFooter} {
				if hf != nil {
					markBlocksImages(hf.Blocks)
				}
			}
			continue
		}
		secPageName := "ooxs" + strconv.Itoa(si)
		mt, mr, mb, ml := sec.MarginTop, sec.MarginRight, sec.MarginBottom, sec.MarginLeft
		if !sec.HasMargins {
			mt, mr, mb, ml = 72, 72, 72, 72
		}
		if !isFiniteFloat(mt) || mt < 0 {
			mt = 0
		}
		if !isFiniteFloat(mr) || mr < 0 {
			mr = 0
		}
		if !isFiniteFloat(mb) || mb < 0 {
			mb = 0
		}
		if !isFiniteFloat(ml) || ml < 0 {
			ml = 0
		}
		fmt.Fprintf(&pageCSS, `@page %s{size:%spt %spt;margin:%spt %spt %spt %spt}.oox-sec-%d{page:%s}`, secPageName, htmlFormatPt(pw), htmlFormatPt(ph), htmlFormatPt(mt), htmlFormatPt(mr), htmlFormatPt(mb), htmlFormatPt(ml), si, secPageName)
		_, _ = bodyW.WriteString(`<section class="oox-section oox-sec-`)
		_, _ = bodyW.WriteString(strconv.Itoa(si))
		_, _ = bodyW.WriteString(`"`)
		if sec.Background != nil && sec.Background.A > 0 {
			_, _ = bodyW.WriteString(` style="background-color:`)
			_, _ = bodyW.WriteString(svgHexColor(*sec.Background))
			_, _ = bodyW.WriteString(`"`)
		}
		_ = bodyW.WriteByte('>')
		emitHF := func(tag, cls string, hf *WordHeaderFooter) error {
			if hf == nil || seenHF[hf] || len(hf.Blocks) == 0 {
				return nil
			}
			seenHF[hf] = true
			if !htmlDocxBlocksHaveVisible(hf.Blocks, doc.RevisionMode) {
				markBlocksImages(hf.Blocks)
				return nil
			}
			feats.hasHeaderFooter = true
			_, _ = bodyW.WriteString(`<` + tag + ` class="` + cls + `">`)
			if err := renderBlocks(bodyW, hf.Blocks, false); err != nil {
				return err
			}
			_, _ = bodyW.WriteString(`</` + tag + `>`)
			return nil
		}
		if hdr := pickSectionHF(sec.Header, sec.FirstHeader, sec.EvenHeader, sec.DifferentFirst, sec.DifferentOddEven); hdr != nil {
			if err := emitHF("header", "oox-header", hdr); err != nil {
				return err
			}
		}
		_, _ = bodyW.Write(secBodyBuf.Bytes())
		if ftr := pickSectionHF(sec.Footer, sec.FirstFooter, sec.EvenFooter, sec.DifferentFirst, sec.DifferentOddEven); ftr != nil {
			if err := emitHF("footer", "oox-footer", ftr); err != nil {
				return err
			}
		}
		_, _ = bodyW.WriteString(`</section>`)
	}
	if partialPages && pageMap != nil {
		for _, p := range selected {
			if matchedPages[p] || p < 0 || p >= len(pageFallback) {
				continue
			}
			fb := strings.TrimSpace(pageFallback[p])
			if fb == "" {
				continue
			}
			for _, ln := range strings.Split(strings.ReplaceAll(fb, "\r\n", "\n"), "\n") {
				trimmed := strings.TrimSpace(ln)
				if trimmed == "" {
					continue
				}
				_, _ = bodyW.WriteString(`<p>`)
				_, _ = bodyW.WriteString(html.EscapeString(trimmed))
				_, _ = bodyW.WriteString(`</p>`)
			}
		}
	}
	for _, fn := range doc.Footnotes {
		if fn.Type == "separator" || fn.Type == "continuationSeparator" || fn.Type == "continuationNotice" || emittedFN[fn.ID] {
			continue
		}
		if partialPages {
			markBlocksImages(fn.Blocks)
			continue
		}
		if !htmlDocxBlocksHaveVisible(fn.Blocks, doc.RevisionMode) {
			continue
		}
		bodyH, berr := renderNoteBlocksHTML(fn.Blocks)
		if berr != nil {
			return berr
		}
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(fn.Blocks, doc.RevisionMode))
		if bodyH == "" && txt == "" {
			continue
		}
		fnSeq++
		feats.hasNotes = true
		collectedNotes = append(collectedNotes, htmlFlowNoteItem{
			id:         "fn-" + strconv.Itoa(fn.ID),
			bodyHTML:   bodyH,
			plainText:  txt,
			backToText: l10n.backToText,
		})
	}
	for _, en := range doc.Endnotes {
		if en.Type == "separator" || en.Type == "continuationSeparator" || en.Type == "continuationNotice" || emittedEN[en.ID] {
			continue
		}
		if partialPages {
			markBlocksImages(en.Blocks)
			continue
		}
		if !htmlDocxBlocksHaveVisible(en.Blocks, doc.RevisionMode) {
			continue
		}
		bodyH, berr := renderNoteBlocksHTML(en.Blocks)
		if berr != nil {
			return berr
		}
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(en.Blocks, doc.RevisionMode))
		if bodyH == "" && txt == "" {
			continue
		}
		enSeq++
		feats.hasNotes = true
		collectedNotes = append(collectedNotes, htmlFlowNoteItem{
			id:         "en-" + strconv.Itoa(en.ID),
			bodyHTML:   bodyH,
			plainText:  txt,
			backToText: l10n.backToText,
		})
	}
	if (opts.IncludeNotes || doc.ShowComments) && !partialPages {
		for _, cm := range doc.Comments {
			if emittedCM[cm.ID] {
				continue
			}
			if !htmlDocxBlocksHaveVisible(cm.Blocks, doc.RevisionMode) {
				continue
			}
			bodyH, berr := renderNoteBlocksHTML(cm.Blocks)
			if berr != nil {
				return berr
			}
			txt := strings.TrimSpace(docxStructuredBlocksPlainText(cm.Blocks, doc.RevisionMode))
			if bodyH == "" && txt == "" {
				continue
			}
			cmSeq++
			feats.hasNotes = true
			collectedNotes = append(collectedNotes, htmlFlowNoteItem{
				id:         "cm-" + strconv.Itoa(cm.ID),
				author:     cm.Author,
				bodyHTML:   bodyH,
				plainText:  txt,
				backToText: l10n.backToText,
			})
		}
	} else {
		for _, cm := range doc.Comments {
			if !emittedCM[cm.ID] {
				markBlocksImages(cm.Blocks)
			}
		}
	}
	if len(collectedNotes) > 0 {
		feats.hasNotes = true
		_, _ = bodyW.WriteString(`<section class="oox-notes"><h3>`)
		_, _ = bodyW.WriteString(html.EscapeString(l10n.footnotesHeading))
		_, _ = bodyW.WriteString(`</h3><ol>`)
		for _, n := range collectedNotes {
			_, _ = bodyW.WriteString(`<li id="`)
			_, _ = bodyW.WriteString(html.EscapeString(n.id))
			_, _ = bodyW.WriteString(`">`)
			if a := strings.TrimSpace(n.author); a != "" {
				_, _ = bodyW.WriteString(`<strong>`)
				_, _ = bodyW.WriteString(html.EscapeString(a))
				_, _ = bodyW.WriteString(`: </strong>`)
			}
			if n.bodyHTML != "" {
				_, _ = bodyW.WriteString(n.bodyHTML)
			} else {
				_, _ = bodyW.WriteString(strings.ReplaceAll(html.EscapeString(n.plainText), "\n", "<br>"))
			}
			if n.refID != "" {
				_, _ = bodyW.WriteString(` <a class="oox-note-back" href="#`)
				_, _ = bodyW.WriteString(html.EscapeString(n.refID))
				_, _ = bodyW.WriteString(`" title="`)
				_, _ = bodyW.WriteString(html.EscapeString(n.backToText))
				_, _ = bodyW.WriteString(`">↩</a>`)
			}
			_, _ = bodyW.WriteString(`</li>`)
		}
		_, _ = bodyW.WriteString(`</ol></section>`)
	}
	allowedImgHashes := make(map[[32]byte]bool)
	if partialPages && pageMap != nil {
		for _, p := range selected {
			if p >= 0 && p < len(pageImgHashes) {
				for h := range pageImgHashes[p] {
					allowedImgHashes[h] = true
				}
			}
		}
	}
	for _, im := range snap.images {
		if err := ctx.Err(); err != nil {
			return err
		}
		if htmlIsThumbnailPath(im.path) || emittedImgHashes[im.hash] {
			continue
		}
		if partialPages && pageMap != nil && !allowedImgHashes[im.hash] {
			continue
		}
		emittedImgHashes[im.hash] = true
		mime, payload, ierr := htmlFlowResolveBrowserImageWithDPI(ctx, im, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
		if ierr != nil {
			return ierr
		}
		htmlFlowWriteFigure(bodyW, mime, payload, "")
	}
	if len(snap.media) > 0 && !partialPages {
		feats.hasMedia = true
		htmlWriteMediaSection(bodyW, snap.media, l10n)
	}
	if err := bodyW.Flush(); err != nil {
		return err
	}
	effPageCount := max(totalPages, len(doc.Sections))
	showOutline := htmlShouldShowOutline(opts, effPageCount, len(outlines) > 0)
	feats.hasOutline = showOutline && len(outlines) > 0
	feats.embed = opts.Embed
	feats.extraPageCSS = pageCSS.String()
	bw := bufio.NewWriterSize(w, 64<<10)
	htmlFlowWriteDocumentHeadWithOpts(bw, title, lang, gen, outlines, feats)
	_, _ = bw.Write(bodyBuf.Bytes())
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false, false)
	return bw.Flush()
}

// htmlWriteXLSXHeaderFooter 解析Excel页眉或页脚控制码并按左中右三区写出流式HTML片段
// 入参: ctx 取消上下文, dst 目标缓冲写入器, tag HTML标签("header"或"footer"), cls CSS类名, raw 原始页眉页脚控制串, isHeader 是否为页眉, sh 工作表指针, wb 工作簿指针, pageNum 1基页码, totalPages 总页数, docTitle 文档标题, th 主题数据, feats 流式特性标记指针, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存, fallbackDPI 光栅回退DPI
// 返回: error 取消或编码错误
func htmlWriteXLSXHeaderFooter(ctx context.Context, dst *bufio.Writer, tag, cls, raw string, isHeader bool, sh *Sheet, wb *Workbook, pageNum, totalPages int, docTitle string, th *themeData, feats *htmlFlowFeatures, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache, fallbackDPI float64) error {
	if strings.TrimSpace(raw) == "" {
		return nil
	}
	defFont := ""
	defSize := 11.0
	if wb != nil {
		defFont = wb.NormalFontFamily
		if wb.NormalFontSize > 0 {
			defSize = wb.NormalFontSize
		}
	}
	zones := xlsxParseHeaderFooter(raw, pageNum, totalPages, sh.Name, docTitle, defFont, defSize, th, nil, "", "", "")
	hasAny := false
	for z := 0; z < 3; z++ {
		for _, sp := range zones[z] {
			if sp.isImage || strings.TrimSpace(sp.text) != "" {
				hasAny = true
				break
			}
		}
		if hasAny {
			break
		}
	}
	if !hasAny {
		return nil
	}
	feats.hasHeaderFooter = true
	_, _ = dst.WriteString(`<` + tag + ` class="` + cls + ` oox-hf-grid">`)
	zoneClasses := [3]string{"oox-hf-left", "oox-hf-center", "oox-hf-right"}
	slotKeys := [3]string{"LF", "CF", "RF"}
	if isHeader {
		slotKeys = [3]string{"LH", "CH", "RH"}
	}
	for z := 0; z < 3; z++ {
		_, _ = dst.WriteString(`<div class="` + zoneClasses[z] + `">`)
		for _, sp := range zones[z] {
			if sp.isImage {
				if img, ok := sh.HeaderFooterImages[slotKeys[z]]; ok && len(img.Data) > 0 {
					mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, img.Data, img.Format, 0, 0, fallbackDPI, effFonts, pngEnc, imgCache)
					if ierr != nil {
						return ierr
					}
					htmlFlowWriteInlineImg(dst, mime, payload, "", img.Width, img.Height)
				}
				continue
			}
			if sp.text == "" {
				continue
			}
			var st strings.Builder
			if sp.color != nil && sp.color.A > 0 {
				st.WriteString("color:")
				st.WriteString(svgHexColor(*sp.color))
				st.WriteByte(';')
			}
			if sp.fontSize > 0 && isFiniteFloat(sp.fontSize) && math.Abs(sp.fontSize-defSize) > 0.5 {
				st.WriteString("font-size:")
				st.WriteString(htmlFormatPt(sp.fontSize))
				st.WriteString("pt;")
			}
			if fam := strings.TrimSpace(sp.fontFamily); fam != "" && !strings.EqualFold(fam, defFont) {
				if safeFam := htmlCSSFontFamilyValue(fam, sp.text); safeFam != "" {
					st.WriteString("font-family:")
					st.WriteString(html.EscapeString(safeFam))
					st.WriteByte(';')
				}
			}
			if st.Len() > 0 {
				_, _ = dst.WriteString(`<span style="`)
				_, _ = dst.WriteString(st.String())
				_, _ = dst.WriteString(`">`)
			}
			if sp.bold {
				_, _ = dst.WriteString(`<strong>`)
			}
			if sp.italic {
				_, _ = dst.WriteString(`<em>`)
			}
			if sp.underline || sp.doubleUnd {
				_, _ = dst.WriteString(`<u>`)
			}
			if sp.strikeout {
				_, _ = dst.WriteString(`<s>`)
			}
			if sp.vertAlign == "superscript" {
				_, _ = dst.WriteString(`<sup>`)
			} else if sp.vertAlign == "subscript" {
				_, _ = dst.WriteString(`<sub>`)
			}
			_, _ = dst.WriteString(strings.ReplaceAll(html.EscapeString(sp.text), "\n", "<br>"))
			if sp.vertAlign == "subscript" {
				_, _ = dst.WriteString(`</sub>`)
			} else if sp.vertAlign == "superscript" {
				_, _ = dst.WriteString(`</sup>`)
			}
			if sp.strikeout {
				_, _ = dst.WriteString(`</s>`)
			}
			if sp.underline || sp.doubleUnd {
				_, _ = dst.WriteString(`</u>`)
			}
			if sp.italic {
				_, _ = dst.WriteString(`</em>`)
			}
			if sp.bold {
				_, _ = dst.WriteString(`</strong>`)
			}
			if st.Len() > 0 {
				_, _ = dst.WriteString(`</span>`)
			}
		}
		_, _ = dst.WriteString(`</div>`)
	}
	_, _ = dst.WriteString(`</` + tag + `>`)
	return nil
}

// htmlRenderSparklineInlineSVG 将单条Excel迷你图数值序列渲染为轻量自包含内联SVG
// 入参: grp 所属迷你图组样式配置, vals 数据值切片, valid 对应位置是否有效, label 本地化无障碍标签文案
// 返回: string 内联SVG字符串，无有效数据时返回空串
func htmlRenderSparklineInlineSVG(grp SparklineGroup, vals []float64, valid []bool, label string) string {
	n := len(vals)
	if n == 0 {
		return ""
	}
	emptyMode := strings.ToLower(strings.TrimSpace(grp.DisplayEmptyAs))
	effVals := make([]float64, n)
	effValid := make([]bool, n)
	minV, maxV := 0.0, 0.0
	hasAny := false
	hiIdx, loIdx, firstIdx, lastIdx := -1, -1, -1, -1
	for i := 0; i < n; i++ {
		if i < len(valid) && valid[i] && isFiniteFloat(vals[i]) {
			effVals[i] = vals[i]
			effValid[i] = true
		} else if emptyMode == "zero" {
			effVals[i] = 0
			effValid[i] = true
		} else {
			continue
		}
		v := effVals[i]
		if !hasAny {
			minV, maxV = v, v
			hiIdx, loIdx, firstIdx, lastIdx = i, i, i, i
			hasAny = true
		} else {
			if v > maxV {
				maxV = v
				hiIdx = i
			}
			if v < minV {
				minV = v
				loIdx = i
			}
			lastIdx = i
		}
	}
	if !hasAny {
		return ""
	}
	if grp.ManualMin != nil && isFiniteFloat(*grp.ManualMin) {
		minV = *grp.ManualMin
	}
	if grp.ManualMax != nil && isFiniteFloat(*grp.ManualMax) {
		maxV = *grp.ManualMax
	}
	kind := strings.ToLower(strings.TrimSpace(grp.Type))
	if kind == "" {
		kind = "line"
	}
	if kind == "column" || kind == "stacked" || kind == "winloss" {
		if minV > 0 {
			minV = 0
		}
		if maxV < 0 {
			maxV = 0
		}
	}
	if math.Abs(maxV-minV) < 1e-9 {
		minV -= 1
		maxV += 1
	}
	pickColor := func(c *gfxgo.Color, def string) string {
		if c != nil && c.A > 0 {
			return svgHexColor(*c)
		}
		return def
	}
	serHex := pickColor(grp.SeriesColor, "#376092")
	negHex := pickColor(grp.NegativeColor, "#c0504d")
	axHex := pickColor(grp.AxisColor, "#595959")
	mkHex := pickColor(grp.MarkersColor, "#d00000")
	hiHex := pickColor(grp.HighColor, mkHex)
	loHex := pickColor(grp.LowColor, mkHex)
	fstHex := pickColor(grp.FirstColor, mkHex)
	lstHex := pickColor(grp.LastColor, mkHex)
	const w, h, padX, padY = 80.0, 24.0, 3.0, 3.0
	plotW := w - padX*2
	plotH := h - padY*2
	mapY := func(v float64) float64 {
		frac := (v - minV) / (maxV - minV)
		return padY + (1.0-clamp01(frac))*plotH
	}
	mapX := func(i int) float64 {
		idx := i
		if grp.RTL {
			idx = n - 1 - i
		}
		if n == 1 {
			return padX + plotW*0.5
		}
		return padX + (float64(idx)/float64(n-1))*plotW
	}
	if label == "" {
		label = "Sparkline"
	}
	var sb strings.Builder
	sb.WriteString(`<svg class="oox-sparkline" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 80 24" width="80" height="24" role="img" aria-label="`)
	sb.WriteString(html.EscapeString(label))
	sb.WriteString(`">`)
	zeroY := mapY(0)
	if grp.DisplayXAxis || (minV < 0 && maxV > 0) {
		fmt.Fprintf(&sb, `<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-width="0.6"/>`, padX, zeroY, w-padX, zeroY, axHex)
	}
	switch kind {
	case "column", "stacked", "winloss":
		slotW := plotW / float64(n)
		barW := math.Max(slotW*0.72, 1.5)
		midY := padY + plotH*0.5
		for i := 0; i < n; i++ {
			if !effValid[i] {
				continue
			}
			v := effVals[i]
			pos := i
			if grp.RTL {
				pos = n - 1 - i
			}
			bx := padX + float64(pos)*slotW + (slotW-barW)*0.5
			var by, bh float64
			if kind == "stacked" || kind == "winloss" {
				if v > 0 {
					by = padY
					bh = plotH*0.5 - 1
				} else if v < 0 {
					by = midY + 1
					bh = plotH*0.5 - 1
				} else {
					continue
				}
			} else {
				vy := mapY(v)
				if vy < zeroY {
					by = vy
					bh = math.Max(zeroY-vy, 1.0)
				} else {
					by = zeroY
					bh = math.Max(vy-zeroY, 1.0)
				}
			}
			fill := serHex
			if grp.Negative && v < 0 {
				fill = negHex
			}
			if grp.High && i == hiIdx {
				fill = hiHex
			} else if grp.Low && i == loIdx {
				fill = loHex
			} else if grp.First && i == firstIdx {
				fill = fstHex
			} else if grp.Last && i == lastIdx {
				fill = lstHex
			}
			fmt.Fprintf(&sb, `<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s"/>`, bx, by, barW, bh, fill)
		}
	default:
		lw := grp.LineWeight
		if lw <= 0 || !isFiniteFloat(lw) {
			lw = 1.2
		}
		var segPts []string
		flushSeg := func() {
			if len(segPts) >= 2 {
				fmt.Fprintf(&sb, `<polyline fill="none" stroke="%s" stroke-width="%.2f" points="%s"/>`, serHex, lw, strings.Join(segPts, " "))
			}
			segPts = segPts[:0]
		}
		for i := 0; i < n; i++ {
			if !effValid[i] {
				if emptyMode != "span" {
					flushSeg()
				}
				continue
			}
			segPts = append(segPts, fmt.Sprintf("%.1f,%.1f", mapX(i), mapY(effVals[i])))
		}
		flushSeg()
		for i := 0; i < n; i++ {
			if !effValid[i] {
				continue
			}
			dotClr := ""
			if grp.Markers {
				dotClr = mkHex
			}
			if grp.Negative && effVals[i] < 0 {
				dotClr = negHex
			}
			if grp.First && i == firstIdx {
				dotClr = fstHex
			}
			if grp.Last && i == lastIdx {
				dotClr = lstHex
			}
			if grp.Low && i == loIdx {
				dotClr = loHex
			}
			if grp.High && i == hiIdx {
				dotClr = hiHex
			}
			if dotClr != "" {
				fmt.Fprintf(&sb, `<circle cx="%.1f" cy="%.1f" r="1.8" fill="%s"/>`, mapX(i), mapY(effVals[i]), dotClr)
			}
		}
	}
	sb.WriteString(`</svg>`)
	return sb.String()
}

// htmlRenderCFIconInlineSVG 将条件格式图标集索引渲染为轻量内联指示图标SVG
// 入参: ic 条件格式图标求值结果
// 返回: string 内联SVG片段
func htmlRenderCFIconInlineSVG(ic *xlsxCFIconEval) string {
	if ic == nil || ic.count <= 0 {
		return ""
	}
	clr := "#64748b"
	frac := 0.5
	if ic.count > 1 {
		frac = float64(ic.index) / float64(ic.count-1)
	}
	if frac >= 0.67 {
		clr = "#16a34a"
	} else if frac >= 0.34 {
		clr = "#eab308"
	} else {
		clr = "#dc2626"
	}
	return `<svg class="oox-cf-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 12 12" width="10" height="10" style="vertical-align:middle;margin-right:4px"><circle cx="6" cy="6" r="4.5" fill="` + clr + `"/></svg>`
}

// htmlResolveXLSXCellLink 解析Excel单元格外部或内部超链接为安全HTML目标地址与工作表坐标
// 入参: cell 单元格对象, curSheetIdx 当前工作表0基索引, wb 工作簿指针, sheetPosByName 可见表名到位置映射, sheetPosByIdx 物理表索引到位置映射
// 返回: string HTML href值, int 目标可见表位置(-1非内部), int 目标0基行号(-1无), int 目标0基列号(-1无), bool 是否内部跨表/表内链接
func htmlResolveXLSXCellLink(cell Cell, curSheetIdx int, wb *Workbook, sheetPosByName map[string]int, sheetPosByIdx map[int]int) (string, int, int, int, bool) {
	rawURI := strings.TrimSpace(cell.LinkURI)
	rawLoc := strings.TrimSpace(cell.LinkLocation)
	if rawURI != "" && !strings.HasPrefix(rawURI, "#") {
		combined := rawURI
		if rawLoc != "" && !strings.ContainsRune(combined, '#') {
			combined += "#" + strings.TrimPrefix(rawLoc, "#")
		}
		return sanitizeSVGLinkURI(combined), -1, -1, -1, false
	}
	loc := strings.TrimPrefix(rawLoc, "#")
	if loc == "" && strings.HasPrefix(rawURI, "#") {
		loc = strings.TrimPrefix(rawURI, "#")
	}
	loc = strings.TrimSpace(loc)
	if loc == "" {
		return "", -1, -1, -1, false
	}
	targetPos, hasCur := sheetPosByIdx[curSheetIdx]
	if !hasCur {
		targetPos = -1
	}
	cellPart := loc
	if bang := strings.LastIndexByte(loc, '!'); bang > 0 {
		shName := strings.ToLower(strings.TrimSpace(xlsxUnquoteSheetName(loc[:bang])))
		cellPart = strings.TrimSpace(loc[bang+1:])
		if pos, ok := sheetPosByName[shName]; ok {
			targetPos = pos
		} else {
			targetPos = -1
		}
	} else if _, _, okC := xlsxParseCellRef(loc); !okC {
		if _, okR := xlsxParseRangeRef(loc); !okR && wb != nil {
			for _, dn := range wb.DefinedNames {
				if strings.EqualFold(strings.TrimSpace(dn.Name), loc) && dn.Formula != "" {
					df := strings.TrimPrefix(strings.TrimSpace(dn.Formula), "=")
					if b := strings.LastIndexByte(df, '!'); b > 0 {
						shName := strings.ToLower(strings.TrimSpace(xlsxUnquoteSheetName(df[:b])))
						cellPart = strings.TrimSpace(df[b+1:])
						if pos, ok := sheetPosByName[shName]; ok {
							targetPos = pos
						}
					}
					break
				}
			}
		}
	}
	if targetPos < 0 {
		return "", -1, -1, -1, false
	}
	tr, tc, okCell := xlsxParseCellRef(cellPart)
	if !okCell {
		if rng, okRng := xlsxParseRangeRef(cellPart); okRng {
			tr, tc, okCell = rng.StartRow, rng.StartCol, true
		}
	}
	if okCell && tr >= 0 && tc >= 0 {
		ref := xlsxFormatCellRef(tr, tc)
		return "#s" + strconv.Itoa(targetPos+1) + "-" + ref, targetPos, tr, tc, true
	}
	return "#sheet-" + strconv.Itoa(targetPos+1), targetPos, -1, -1, true
}

// htmlXLSXCellStyleHasVisual 判断单元格样式是否包含可见纯色背景、渐变背景或可见边框
// 入参: st 单元格样式指针
// 返回: bool 是否具有可见视觉样式
func htmlXLSXCellStyleHasVisual(st *CellStyle) bool {
	if st == nil {
		return false
	}
	if st.FillColor != nil && st.FillColor.A > 0 {
		return true
	}
	if st.GradientFill != nil && len(st.GradientFill.Stops) > 0 {
		return true
	}
	for bi := 0; bi < 4; bi++ {
		if htmlCellBorderToCSS(st.Borders[bi]) != "" {
			return true
		}
	}
	return false
}

// htmlXLSXCellGradientToCSS 将XLSX单元格线性或路径渐变填充转换为CSS背景图像表达式与回退底色
// 入参: grad 单元格渐变填充指针
// 返回: string CSS渐变函数表达式, string 首色标回退颜色值
func htmlXLSXCellGradientToCSS(grad *CellGradientFill) (string, string) {
	if grad == nil || len(grad.Stops) == 0 {
		return "", ""
	}
	stops := make([]CellGradientStop, len(grad.Stops))
	copy(stops, grad.Stops)
	sort.SliceStable(stops, func(i, j int) bool {
		return stops[i].Offset < stops[j].Offset
	})
	fallback := htmlCSSColorWithAlpha(stops[0].Color)
	if len(stops) == 1 {
		stops = []CellGradientStop{
			{Offset: 0, Color: stops[0].Color},
			{Offset: 1, Color: stops[0].Color},
		}
	}
	var sb strings.Builder
	if strings.EqualFold(strings.TrimSpace(grad.Type), "path") {
		cx := clamp01((grad.Left+grad.Right)*0.5) * 100.0
		cy := clamp01((grad.Top+grad.Bottom)*0.5) * 100.0
		fmt.Fprintf(&sb, "radial-gradient(ellipse at %.1f%% %.1f%%", cx, cy)
	} else {
		deg := math.Mod(grad.Degree+90.0, 360.0)
		if deg < 0 {
			deg += 360.0
		}
		fmt.Fprintf(&sb, "linear-gradient(%.1fdeg", deg)
	}
	for _, st := range stops {
		sb.WriteByte(',')
		sb.WriteString(htmlCSSColorWithAlpha(st.Color))
		fmt.Fprintf(&sb, " %.1f%%", clamp01(st.Offset)*100.0)
	}
	sb.WriteByte(')')
	return sb.String(), fallback
}

// htmlXLSXCFEffectHasVisual 判断条件格式求值效果是否包含可见视觉样式
// 入参: cf 条件格式单元格求值效果指针
// 返回: bool 是否具有可见条件格式渲染效果
func htmlXLSXCFEffectHasVisual(cf *xlsxCFCellEffect) bool {
	if cf == nil {
		return false
	}
	if cf.colorScaleBg != nil && cf.colorScaleBg.A > 0 {
		return true
	}
	if cf.dataBar != nil || cf.iconSet != nil {
		return true
	}
	if cf.style != nil {
		if cf.style.FillColor != nil && cf.style.FillColor.A > 0 {
			return true
		}
		if cf.style.GradientFill != nil && len(cf.style.GradientFill.Stops) > 0 {
			return true
		}
		for bi := 0; bi < 4; bi++ {
			if htmlCellBorderToCSS(cf.style.Borders[bi]) != "" {
				return true
			}
		}
	}
	return false
}

// htmlXLSXSheetHasHeaderRow 基于显式表头语义与显著独立表头特征判断工作表首个可见行是否应作为表头行渲染
// 入参: wb 工作簿模型, sh 工作表模型, sheetIdx 工作表索引, visibleRows 可见行索引切片, visibleCols 可见列索引切片, firstRowCrossesBody 首行是否存在向下跨入数据行的合并单元格
// 返回: bool 首行是否具备表头语义
func htmlXLSXSheetHasHeaderRow(wb *Workbook, sh *Sheet, sheetIdx int, visibleRows, visibleCols []int, firstRowCrossesBody bool) bool {
	if sh == nil || len(visibleRows) <= 1 || len(visibleCols) == 0 {
		return false
	}
	firstRow := visibleRows[0]
	if sh.Pane != nil && sh.Pane.YSplit >= 1 {
		st := strings.TrimSpace(sh.Pane.State)
		if (st == "" || strings.EqualFold(st, "frozen") || strings.EqualFold(st, "frozenSplit")) && firstRow < int(sh.Pane.YSplit) {
			return true
		}
	}
	if sh.PageSetup.RepeatRows != "" {
		if r0, r1, ok := xlsxParseRepeatRows(sh.PageSetup.RepeatRows); ok && firstRow >= r0 && firstRow <= r1 {
			return true
		}
	}
	if wb != nil && len(wb.DefinedNames) > 0 {
		for _, dn := range wb.DefinedNames {
			if !strings.EqualFold(strings.TrimSpace(dn.Name), "_xlnm.print_titles") {
				continue
			}
			if dn.HasLocalSheetID && dn.LocalSheetID != sheetIdx {
				continue
			}
			if repRows, _ := xlsxParsePrintTitles(dn.Formula); repRows != "" {
				if r0, r1, ok := xlsxParseRepeatRows(repRows); ok && firstRow >= r0 && firstRow <= r1 {
					return true
				}
			}
		}
	}
	for _, tbl := range sh.Tables {
		if tbl.HeaderRowCount > 0 && firstRow >= tbl.Ref.StartRow && firstRow < tbl.Ref.StartRow+tbl.HeaderRowCount {
			return true
		}
	}
	colMap := sh.Rows[firstRow]
	if len(colMap) == 0 {
		return false
	}
	cellText := func(cell Cell) string {
		txt := strings.TrimSpace(cell.Text)
		if txt == "" && len(cell.RichText) > 0 {
			var sb strings.Builder
			for _, rt := range cell.RichText {
				sb.WriteString(rt.Text)
			}
			txt = strings.TrimSpace(sb.String())
		}
		if txt == "" {
			txt = strings.TrimSpace(cell.Raw)
		}
		return txt
	}
	nonEmptyCnt := 0
	allBold := true
	allFilled := true
	allBottomBorder := true
	allCentered := true
	hasKVColon := false
	firstTextCols := make(map[int]bool, len(colMap))
	firstSampleCol := -1
	for _, c := range visibleCols {
		cell, ok := colMap[c]
		if !ok {
			continue
		}
		txt := cellText(cell)
		if txt == "" {
			continue
		}
		if cell.Type == CellNumber {
			return false
		}
		if strings.HasSuffix(txt, ":") || strings.HasSuffix(txt, "：") {
			hasKVColon = true
		}
		nonEmptyCnt++
		firstTextCols[c] = true
		if firstSampleCol < 0 {
			firstSampleCol = c
		}
		st := sh.effectiveCellStyle(firstRow, c)
		if st == nil || !st.Bold {
			allBold = false
		}
		if st == nil || ((st.FillColor == nil || st.FillColor.A == 0) && st.GradientFill == nil) {
			allFilled = false
		}
		if st == nil || htmlCellBorderToCSS(st.Borders[2]) == "" {
			allBottomBorder = false
		}
		if st == nil || !strings.EqualFold(strings.TrimSpace(st.Align), "center") {
			allCentered = false
		}
	}
	if nonEmptyCnt < 2 || hasKVColon {
		return false
	}
	if allBold || allFilled || allBottomBorder || allCentered {
		nextRow := visibleRows[1]
		nextMap := sh.Rows[nextRow]
		nextHasDistinctStyle := false
		nextNonEmpty := 0
		for _, c := range visibleCols {
			cell, ok := nextMap[c]
			if !ok {
				continue
			}
			if cellText(cell) == "" {
				continue
			}
			nextNonEmpty++
			if cell.Type == CellNumber {
				nextHasDistinctStyle = true
				break
			}
			st := sh.effectiveCellStyle(nextRow, c)
			refCol := c
			if !firstTextCols[refCol] && firstSampleCol >= 0 {
				refCol = firstSampleCol
			}
			firstSt := sh.effectiveCellStyle(firstRow, refCol)
			if allBold && (st == nil || !st.Bold) {
				nextHasDistinctStyle = true
				break
			}
			if allFilled {
				nextHasFill := st != nil && ((st.FillColor != nil && st.FillColor.A > 0) || st.GradientFill != nil)
				if !nextHasFill || (firstSt != nil && firstSt.FillColor != nil && (st.FillColor == nil || *st.FillColor != *firstSt.FillColor)) {
					nextHasDistinctStyle = true
					break
				}
			}
			if allBottomBorder {
				nextBdr := ""
				if st != nil {
					nextBdr = htmlCellBorderToCSS(st.Borders[2])
				}
				firstBdr := ""
				if firstSt != nil {
					firstBdr = htmlCellBorderToCSS(firstSt.Borders[2])
				}
				if nextBdr == "" || (firstBdr != "" && nextBdr != firstBdr) {
					nextHasDistinctStyle = true
					break
				}
			}
			if allCentered && (st == nil || !strings.EqualFold(strings.TrimSpace(st.Align), "center")) {
				nextHasDistinctStyle = true
				break
			}
		}
		if nextNonEmpty == 0 || nextHasDistinctStyle {
			return true
		}
	}
	if firstRowCrossesBody {
		return len(visibleRows) == 2
	}
	firstCoveredCols := make(map[int]bool, len(firstTextCols))
	for c := range firstTextCols {
		firstCoveredCols[c] = true
	}
	for _, m := range sh.Merges {
		if m.StartRow == firstRow && m.EndRow == firstRow && firstTextCols[m.StartCol] {
			c0 := sort.SearchInts(visibleCols, m.StartCol)
			for cp := c0; cp < len(visibleCols) && visibleCols[cp] <= m.EndCol; cp++ {
				firstCoveredCols[visibleCols[cp]] = true
			}
		}
	}
	scanRows := len(visibleRows)
	if scanRows > 16 {
		scanRows = 16
	}
	numCnt := make(map[int]int, len(firstTextCols))
	nonNumCnt := make(map[int]int, len(firstTextCols))
	bodyMaxNonEmpty := 0
	bodyOutsideFirst := false
	firstVisCol := visibleCols[0]
	for rPos := 1; rPos < scanRows; rPos++ {
		rm := sh.Rows[visibleRows[rPos]]
		rowNonEmpty := 0
		for _, c := range visibleCols {
			cell, ok := rm[c]
			if !ok {
				continue
			}
			txt := cellText(cell)
			if txt == "" {
				continue
			}
			rowNonEmpty++
			if c == firstVisCol && (strings.HasSuffix(txt, ":") || strings.HasSuffix(txt, "：")) {
				return false
			}
			if !firstCoveredCols[c] {
				bodyOutsideFirst = true
			}
			if firstTextCols[c] {
				if cell.Type == CellNumber {
					numCnt[c]++
				} else {
					nonNumCnt[c]++
				}
			}
		}
		if rowNonEmpty > bodyMaxNonEmpty {
			bodyMaxNonEmpty = rowNonEmpty
		}
	}
	if bodyOutsideFirst && len(firstCoveredCols) < bodyMaxNonEmpty {
		return false
	}
	consistentNumCols := 0
	multiRowNumCols := 0
	for c := range firstTextCols {
		if numCnt[c] > 0 && nonNumCnt[c] == 0 {
			consistentNumCols++
			if numCnt[c] >= 2 {
				multiRowNumCols++
			}
		}
	}
	if len(visibleRows) == 2 {
		return consistentNumCols >= 2 || (consistentNumCols > 0 && consistentNumCols == bodyMaxNonEmpty)
	}
	return multiRowNumCols > 0
}

// htmlBuildXLSXMemStyles 构造包含自定义超级表样式、原始差分样式dxfs与IndexedColors调色板的完整XLSX样式表
// 入参: wb Excel工作簿指针
// 返回: *xlsxStyles 完整样式表指针（无自定义样式或调色板时返回nil）
func htmlBuildXLSXMemStyles(wb *Workbook) *xlsxStyles {
	if wb == nil || (len(wb.CustomTableStyles) == 0 && len(wb.srcDxfs) == 0 && wb.IndexedColors == nil) {
		return nil
	}
	memStyles := &xlsxStyles{
		palette:     xlsxIndexedColors,
		tableStyles: make(map[string]xlsxTableStyleDef, len(wb.CustomTableStyles)),
	}
	if wb.IndexedColors != nil {
		memStyles.palette = *wb.IndexedColors
		memStyles.hasIndexedColors = true
	}
	if len(wb.srcDxfs) > 0 {
		memStyles.dxfs = make([]ConditionalFormatStyle, len(wb.srcDxfs))
		for i := range wb.srcDxfs {
			memStyles.dxfs[i] = *xlsxCloneConditionalFormatStyle(&wb.srcDxfs[i])
		}
	}
	for _, cts := range wb.CustomTableStyles {
		tsd := xlsxTableStyleDef{
			name:     cts.Name,
			pivot:    cts.Pivot,
			table:    cts.Table,
			elements: make(map[string]int, len(cts.Elements)),
			sizes:    make(map[string]int, len(cts.ElementSizes)),
		}
		keys := make([]string, 0, len(cts.Elements))
		for k := range cts.Elements {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for _, k := range keys {
			tsd.elements[strings.ToLower(k)] = len(memStyles.dxfs)
			memStyles.dxfs = append(memStyles.dxfs, cts.Elements[k])
		}
		for k, sz := range cts.ElementSizes {
			if sz > 0 {
				tsd.sizes[strings.ToLower(k)] = sz
			}
		}
		memStyles.tableStyles[strings.ToLower(cts.Name)] = tsd
	}
	return memStyles
}

// htmlWriteXLSXFlowCore 直接消费Workbook原生模型输出贴近Excel显示效果的流式HTML5（单表洁净无脚本、多表切换标签栏、无256列硬限完整合并、富样式/条件格式/迷你图/内部超链接/图表SVG/控件/透视表/批注双向锚点）
// 入参: ctx 取消上下文, wb Excel工作簿模型, snap 流式快照, selected 选中页索引切片, partialPages 是否选页导出, title 生效标题, lang 语言标识, gen 生成器标识, opts HTML导出选项, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存, w 目标输出流
// 返回: error 导出或取消错误
func htmlWriteXLSXFlowCore(ctx context.Context, wb *Workbook, snap *htmlFlowSnapshot, selected []int, partialPages bool, title, lang, gen string, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache, w io.Writer) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	forceEval := wb.dirtyData || (wb.CalcProperties != nil && wb.CalcProperties.FullCalcOnLoad)
	needEval := forceEval
	if !needEval {
		for _, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			for _, cols := range sh.Rows {
				for _, cell := range cols {
					if (strings.EqualFold(cell.FormulaType, "dataTable") && cell.FormulaRef != "" && !cell.hasCachedValue && cell.Raw == "" && cell.Text == "") || (xlsxCellHasFormula(cell) && !cell.hasCachedValue && cell.Raw == "" && cell.Text == "") {
						needEval = true
						break
					}
				}
				if needEval {
					break
				}
			}
			if needEval {
				break
			}
		}
	}
	if needEval && len(wb.Sheets) > 0 {
		preserveOrig := wb.srcPkg != nil
		workSheets := make([]*Sheet, len(wb.Sheets))
		for i, sh := range wb.Sheets {
			if sh != nil {
				cs := xlsxCloneSheetWithOrigin(sh, preserveOrig)
				if wb.NormalFontSize > 0 {
					cs.normalFontSize = wb.NormalFontSize
				}
				if wb.NormalFontFamily != "" {
					cs.normalFontFamily = wb.NormalFontFamily
				}
				workSheets[i] = cs
			}
		}
		if err := xlsxEvalWorkbookContextWithConfig(ctx, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties, forceEval, wb.IndexedColors, evalConfig{}); err != nil {
			return err
		}
		evalWB := *wb
		evalWB.Sheets = workSheets
		wb = &evalWB
	}
	l10n := htmlStringsForLang(lang)
	th := themeDataFromPublic(wb.Theme)
	if th == nil {
		th = builtinDefaultTheme
	}
	memStyles := htmlBuildXLSXMemStyles(wb)
	selectedSheetSet := make(map[int]bool)
	if partialPages {
		for _, p := range selected {
			if snap != nil && p >= 0 && p < len(snap.xlsxPageSheetIdx) {
				selectedSheetSet[snap.xlsxPageSheetIdx[p]] = true
			} else if p >= 0 && p < len(wb.Sheets) {
				selectedSheetSet[p] = true
			}
		}
	}
	var visSheets []int
	for si, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		if partialPages {
			if !selectedSheetSet[si] {
				continue
			}
		} else if sh.Hidden || sh.VeryHidden {
			continue
		}
		visSheets = append(visSheets, si)
	}
	if !partialPages && len(visSheets) == 0 && len(wb.Sheets) > 0 {
		fallbackIdx := -1
		for si, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			if fallbackIdx < 0 {
				fallbackIdx = si
			}
			if len(sh.Rows) > 0 || len(sh.Charts) > 0 || len(sh.Images) > 0 || len(sh.Shapes) > 0 || len(sh.PivotTables) > 0 || len(sh.drawings) > 0 {
				fallbackIdx = si
				break
			}
		}
		if fallbackIdx >= 0 {
			visSheets = append(visSheets, fallbackIdx)
		}
	}
	multiSheet := len(visSheets) > 1
	activeIdx := 0
	if multiSheet && wb.ActiveSheet >= 0 {
		for pos, si := range visSheets {
			if si == wb.ActiveSheet {
				activeIdx = pos
				break
			}
		}
	}
	sheetPosByName := make(map[string]int, len(visSheets))
	sheetPosByIdx := make(map[int]int, len(visSheets))
	for pos, si := range visSheets {
		sh := wb.Sheets[si]
		sheetPosByName[strings.ToLower(strings.TrimSpace(sh.Name))] = pos
		sheetPosByIdx[si] = pos
	}
	cellAnchorTargets := make(map[[3]int]bool)
	for _, si := range visSheets {
		sh := wb.Sheets[si]
		for _, cols := range sh.Rows {
			for _, cell := range cols {
				if cell.LinkLocation == "" && !strings.HasPrefix(strings.TrimSpace(cell.LinkURI), "#") {
					continue
				}
				_, tPos, tRow, tCol, isInt := htmlResolveXLSXCellLink(cell, si, wb, sheetPosByName, sheetPosByIdx)
				if isInt && tPos >= 0 && tRow >= 0 && tCol >= 0 {
					cellAnchorTargets[[3]int{tPos, tRow, tCol}] = true
				}
			}
		}
	}
	var feats htmlFlowFeatures
	feats.hasTable = true
	feats.hasSheetTabs = multiSheet
	feats.isPureSheet = !multiSheet
	feats.embed = opts.Embed
	feats.sheetCount = len(visSheets)
	feats.embeddedFonts = effFonts
	var outlines []htmlFlowOutlineNode
	var bodyBuf bytes.Buffer
	bodyW := bufio.NewWriter(&bodyBuf)
	svgSeq := 0
	if multiSheet {
		_, _ = bodyW.WriteString(`<div class="oox-sheet-app">`)
		for pos := range visSheets {
			_, _ = bodyW.WriteString(`<input class="oox-sheet-radio" type="radio" name="ooxSheet" id="ooxSheet`)
			_, _ = bodyW.WriteString(strconv.Itoa(pos))
			_ = bodyW.WriteByte('"')
			if pos == activeIdx {
				_, _ = bodyW.WriteString(` checked`)
			}
			_ = bodyW.WriteByte('>')
		}
		_, _ = bodyW.WriteString(`<div class="oox-sheet-panels">`)
	}
	emittedMedia := make(map[string]bool)
	allowedPartPaths := make(map[string]bool)
	totalSheets := max(len(visSheets), 1)
	for pos, si := range visSheets {
		if err := ctx.Err(); err != nil {
			return err
		}
		sh := wb.Sheets[si]
		if snap != nil && si < len(snap.xlsxSheets) {
			for p := range snap.xlsxSheets[si].relParts {
				allowedPartPaths[p] = true
			}
		}
		secID := "sheet-" + strconv.Itoa(pos+1)
		emittedSheetImgHashes := make(map[[32]byte]bool)
		bgStyle := ""
		if len(sh.BackgroundImage) > 0 {
			emittedSheetImgHashes[sha256.Sum256(sh.BackgroundImage)] = true
			mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, sh.BackgroundImage, sh.BackgroundFormat, 0, 0, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
			if ierr != nil {
				return ierr
			}
			if uri := htmlSafeCSSDataURI(mime, payload); uri != "" {
				bgStyle = ` style="background-image:url('` + uri + `');background-repeat:repeat;background-position:top left"`
			}
		}
		if multiSheet {
			outlines = append(outlines, htmlFlowOutlineNode{title: sh.Name, page: pos, anchorID: secID})
			_, _ = bodyW.WriteString(`<section class="oox-sheet`)
			if pos == activeIdx {
				_, _ = bodyW.WriteString(` active`)
			}
			_, _ = bodyW.WriteString(`" id="`)
			_, _ = bodyW.WriteString(secID)
			_, _ = bodyW.WriteString(`" data-sheet-index="`)
			_, _ = bodyW.WriteString(strconv.Itoa(pos))
			_ = bodyW.WriteByte('"')
			_, _ = bodyW.WriteString(bgStyle)
			_, _ = bodyW.WriteString(`>`)
			_, _ = bodyW.WriteString(`<h2 class="oox-sheet-title">`)
			_, _ = bodyW.WriteString(html.EscapeString(sh.Name))
			_, _ = bodyW.WriteString(`</h2>`)
		} else {
			_, _ = bodyW.WriteString(`<section id="`)
			_, _ = bodyW.WriteString(secID)
			_, _ = bodyW.WriteString(`" data-sheet-index="0"`)
			_, _ = bodyW.WriteString(bgStyle)
			_, _ = bodyW.WriteString(`>`)
		}
		hf := sh.PageSetup.HeaderFooter
		hdrRaw := strings.TrimSpace(hf.OddHeader)
		if hf.DifferentFirst && strings.TrimSpace(hf.FirstHeader) != "" {
			hdrRaw = strings.TrimSpace(hf.FirstHeader)
		}
		if hdrRaw != "" {
			if err := htmlWriteXLSXHeaderFooter(ctx, bodyW, "header", "oox-header", hdrRaw, true, sh, wb, pos+1, totalSheets, title, th, &feats, effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI); err != nil {
				return err
			}
		}
		commentAt := make(map[[2]int][]int)
		if opts.IncludeNotes && len(sh.Comments) > 0 {
			for ci, cm := range sh.Comments {
				if strings.TrimSpace(cm.Text) == "" {
					continue
				}
				commentAt[[2]int{cm.Row, cm.Col}] = append(commentAt[[2]int{cm.Row, cm.Col}], ci)
			}
		}
		sparklineAt := make(map[[2]int]htmlXLSXSparklineEntry)
		for _, grp := range sh.SparklineGroups {
			for _, sp := range grp.Sparklines {
				sr, sc, ok := xlsxParseCellRef(sp.Location)
				if !ok || sr < 0 || sc < 0 || sh.HiddenRows[sr] || sh.ColHidden(sc) {
					continue
				}
				sparklineAt[[2]int{sr, sc}] = htmlXLSXSparklineEntry{grp: grp, sp: sp}
			}
		}
		var cfMap map[xlsxMergeKey]*xlsxCFCellEffect
		if len(sh.ConditionalFormats) > 0 {
			cfMap = xlsxEvaluateConditionalFormats(sh, si, wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, nil)
		}
		cfRowCols := make(map[int][]int)
		for k := range cfMap {
			if k.row >= 0 && k.col >= 0 && !sh.HiddenRows[k.row] && !sh.ColHidden(k.col) {
				cfRowCols[k.row] = append(cfRowCols[k.row], k.col)
			}
		}
		cellDisplayText := func(cell Cell) string {
			if len(cell.RichText) > 0 {
				var sb strings.Builder
				for _, r := range cell.RichText {
					sb.WriteString(r.Text)
				}
				if s := sb.String(); s != "" {
					return s
				}
			}
			if cell.Text != "" {
				return cell.Text
			}
			return cell.Raw
		}
		activeRowSet := make(map[int]bool)
		activeColSet := make(map[int]bool)
		maxRow, maxCol := -1, -1
		markActive := func(rIdx, cIdx int) {
			activeRowSet[rIdx] = true
			activeColSet[cIdx] = true
			if rIdx > maxRow {
				maxRow = rIdx
			}
			if cIdx > maxCol {
				maxCol = cIdx
			}
		}
		for rIdx, cols := range sh.Rows {
			if err := ctx.Err(); err != nil {
				return err
			}
			if rIdx < 0 || sh.HiddenRows[rIdx] {
				continue
			}
			cIter := 0
			for cIdx, cell := range cols {
				cIter++
				if cIter&255 == 0 {
					if err := ctx.Err(); err != nil {
						return err
					}
				}
				if cIdx < 0 || sh.ColHidden(cIdx) {
					continue
				}
				if strings.TrimSpace(cellDisplayText(cell)) != "" || cell.Image != nil || cell.IsCheckbox || len(commentAt[[2]int{rIdx, cIdx}]) > 0 || cell.LinkURI != "" || cell.LinkLocation != "" || htmlXLSXCellStyleHasVisual(cell.Style) || htmlXLSXCellStyleHasVisual(sh.effectiveCellStyle(rIdx, cIdx)) {
					markActive(rIdx, cIdx)
				}
			}
		}
		for k, eff := range cfMap {
			if k.row >= 0 && k.col >= 0 && !sh.HiddenRows[k.row] && !sh.ColHidden(k.col) && htmlXLSXCFEffectHasVisual(eff) {
				markActive(k.row, k.col)
			}
		}
		for key := range sparklineAt {
			markActive(key[0], key[1])
		}
		for key := range cellAnchorTargets {
			if key[0] == pos && !sh.HiddenRows[key[1]] && !sh.ColHidden(key[2]) {
				markActive(key[1], key[2])
			}
		}
		if opts.IncludeNotes {
			for key := range commentAt {
				if key[0] >= 0 && key[1] >= 0 && !sh.HiddenRows[key[0]] && !sh.ColHidden(key[1]) {
					markActive(key[0], key[1])
				}
			}
		}
		const maxHTMLAutoGapRows = 64
		const maxHTMLAutoGapCols = 32
		const xlsxMaxValidRow = 1048575
		const xlsxMaxValidCol = 16383
		if maxRow >= 0 && maxCol >= 0 {
			findLastVisibleRow := func(lo, hi int) (int, bool) {
				for rr := hi; rr > lo; rr-- {
					if !sh.HiddenRows[rr] {
						return rr, true
					}
				}
				return 0, false
			}
			findLastVisibleCol := func(lo, hi int) (int, bool) {
				if hi <= lo {
					return 0, false
				}
				if !sh.ColHidden(hi) {
					return hi, true
				}
				minC := lo + 1
				pts := make([]uint64, 0, 2+len(sh.colRangeMetas)*2+len(sh.HiddenCols)*2+len(sh.CollapsedCols)*2+len(sh.ColOutlineLevels)*2)
				pts = append(pts, uint64(minC), uint64(hi)+1)
				for _, rm := range sh.colRangeMetas {
					a, b := rm.minCol, rm.maxCol
					if b < minC || a > hi {
						continue
					}
					if a < minC {
						a = minC
					}
					if b > hi {
						b = hi
					}
					pts = append(pts, uint64(a), uint64(b)+1)
				}
				for c := range sh.HiddenCols {
					if c >= minC && c <= hi {
						pts = append(pts, uint64(c), uint64(c)+1)
					}
				}
				for c := range sh.CollapsedCols {
					if c >= minC && c <= hi {
						pts = append(pts, uint64(c), uint64(c)+1)
					}
				}
				for c := range sh.ColOutlineLevels {
					if c >= minC && c <= hi {
						pts = append(pts, uint64(c), uint64(c)+1)
					}
				}
				sort.Slice(pts, func(i, j int) bool { return pts[i] < pts[j] })
				for i := len(pts) - 1; i > 0; i-- {
					segL, segR := pts[i-1], pts[i]
					if segR <= segL {
						continue
					}
					cand := int(segR - 1)
					if !sh.ColHidden(cand) {
						return cand, true
					}
				}
				return 0, false
			}
			var largeMergeRowRanges [][2]int
			var largeMergeColRanges [][2]int
			for mi, mr := range sh.Merges {
				if mi&255 == 0 {
					if err := ctx.Err(); err != nil {
						return err
					}
				}
				if mr.StartRow < 0 || mr.StartCol < 0 || mr.EndRow < mr.StartRow || mr.EndCol < mr.StartCol {
					continue
				}
				if mr.StartRow > maxRow || mr.StartCol > maxCol {
					continue
				}
				if !sh.HiddenRows[mr.StartRow] {
					activeRowSet[mr.StartRow] = true
				}
				effEndR := mr.EndRow
				if effEndR > maxRow && effEndR > xlsxMaxValidRow {
					effEndR = maxRow
				}
				if effEndR-mr.StartRow <= maxHTMLAutoGapRows {
					for rr := mr.StartRow + 1; rr <= effEndR; rr++ {
						if !sh.HiddenRows[rr] {
							activeRowSet[rr] = true
						}
					}
				} else {
					largeMergeRowRanges = append(largeMergeRowRanges, [2]int{mr.StartRow, effEndR})
					if rr, ok := findLastVisibleRow(mr.StartRow, effEndR); ok {
						activeRowSet[rr] = true
					}
				}
				if !sh.ColHidden(mr.StartCol) {
					activeColSet[mr.StartCol] = true
				}
				effEndC := mr.EndCol
				if effEndC > maxCol && effEndC > xlsxMaxValidCol {
					effEndC = maxCol
				}
				if effEndC-mr.StartCol <= maxHTMLAutoGapCols {
					for cc := mr.StartCol + 1; cc <= effEndC; cc++ {
						if !sh.ColHidden(cc) {
							activeColSet[cc] = true
						}
					}
				} else {
					largeMergeColRanges = append(largeMergeColRanges, [2]int{mr.StartCol, effEndC})
					if cc, ok := findLastVisibleCol(mr.StartCol, effEndC); ok {
						activeColSet[cc] = true
					}
				}
			}
			actRows := make([]int, 0, len(activeRowSet))
			for r := range activeRowSet {
				actRows = append(actRows, r)
			}
			sort.Ints(actRows)
			actCols := make([]int, 0, len(activeColSet))
			for c := range activeColSet {
				actCols = append(actCols, c)
			}
			sort.Ints(actCols)
			hasLargeMergeSpanning := func(ranges [][2]int, lo, hi int) bool {
				for _, rg := range ranges {
					if rg[0] < lo && rg[1] > hi {
						return true
					}
				}
				return false
			}
			rowSpacerHeight := make(map[int]float64)
			visibleRows := make([]int, 0, len(actRows))
			for i, r := range actRows {
				if i == 0 && r > 0 && r <= maxHTMLAutoGapRows {
					for k := 0; k < r; k++ {
						if !sh.HiddenRows[k] {
							visibleRows = append(visibleRows, k)
						}
					}
				} else if i > 0 {
					gap := r - actRows[i-1] - 1
					if gap > 0 && gap <= maxHTMLAutoGapRows {
						for k := actRows[i-1] + 1; k < r; k++ {
							if !sh.HiddenRows[k] {
								visibleRows = append(visibleRows, k)
							}
						}
					} else if gap > maxHTMLAutoGapRows && hasLargeMergeSpanning(largeMergeRowRanges, actRows[i-1]+1, r-1) {
						if spH := htmlAccumVisibleRowHeight(sh, actRows[i-1]+1, r-1); spH > 0 {
							spR := actRows[i-1] + 1
							visibleRows = append(visibleRows, spR)
							rowSpacerHeight[spR] = spH
						}
					}
				}
				visibleRows = append(visibleRows, r)
			}
			colSpacerWidth := make(map[int]float64)
			visibleCols := make([]int, 0, len(actCols))
			for i, c := range actCols {
				if i == 0 && c > 0 && c <= maxHTMLAutoGapCols {
					for k := 0; k < c; k++ {
						if !sh.ColHidden(k) {
							visibleCols = append(visibleCols, k)
						}
					}
				} else if i > 0 {
					gap := c - actCols[i-1] - 1
					if gap > 0 && gap <= maxHTMLAutoGapCols {
						for k := actCols[i-1] + 1; k < c; k++ {
							if !sh.ColHidden(k) {
								visibleCols = append(visibleCols, k)
							}
						}
					} else if gap > maxHTMLAutoGapCols && hasLargeMergeSpanning(largeMergeColRanges, actCols[i-1]+1, c-1) {
						if spW := htmlAccumVisibleColWidth(sh, actCols[i-1]+1, c-1); spW > 0 {
							spC := actCols[i-1] + 1
							visibleCols = append(visibleCols, spC)
							colSpacerWidth[spC] = spW
						}
					}
				}
				visibleCols = append(visibleCols, c)
			}
			if len(visibleRows) > 0 && len(visibleCols) > 0 {
				colPosMap := make(map[int]int, len(visibleCols))
				for cPos, c := range visibleCols {
					colPosMap[c] = cPos
				}
				styledColPos := make([]int, 0)
				for cPos, c := range visibleCols {
					if sh.ColStyle(c) != nil {
						styledColPos = append(styledColPos, cPos)
					}
				}
				type xlsxMergeSpan struct {
					r0, r1, c0, c1 int
					origEndR       int
					origEndC       int
				}
				rawSpans := make([]xlsxMergeSpan, 0, len(sh.Merges))
				for mi, mr := range sh.Merges {
					if mi&255 == 0 {
						if err := ctx.Err(); err != nil {
							return err
						}
					}
					if mr.StartRow < 0 || mr.StartCol < 0 || mr.EndRow < mr.StartRow || mr.EndCol < mr.StartCol {
						continue
					}
					r0 := sort.SearchInts(visibleRows, mr.StartRow)
					r1 := sort.Search(len(visibleRows), func(i int) bool { return visibleRows[i] > mr.EndRow }) - 1
					if r0 > r1 || r0 >= len(visibleRows) || r1 < 0 {
						continue
					}
					c0 := sort.SearchInts(visibleCols, mr.StartCol)
					c1 := sort.Search(len(visibleCols), func(i int) bool { return visibleCols[i] > mr.EndCol }) - 1
					if c0 > c1 || c0 >= len(visibleCols) || c1 < 0 {
						continue
					}
					if r0 == r1 && c0 == c1 {
						continue
					}
					rawSpans = append(rawSpans, xlsxMergeSpan{r0: r0, r1: r1, c0: c0, c1: c1, origEndR: mr.EndRow, origEndC: mr.EndCol})
				}
				sort.Slice(rawSpans, func(a, b int) bool {
					if rawSpans[a].r0 != rawSpans[b].r0 {
						return rawSpans[a].r0 < rawSpans[b].r0
					}
					return rawSpans[a].c0 < rawSpans[b].c0
				})
				mergeSpans := make([]xlsxMergeSpan, 0, len(rawSpans))
				mergeMaster := make(map[[2]int][2]int, len(rawSpans))
				mergeBounds := make(map[[2]int][4]int, len(rawSpans))
				for _, sp := range rawSpans {
					conflict := false
					for _, prev := range mergeSpans {
						if prev.r1 < sp.r0 {
							continue
						}
						if prev.r0 <= sp.r1 && prev.r1 >= sp.r0 && prev.c0 <= sp.c1 && prev.c1 >= sp.c0 {
							conflict = true
							break
						}
					}
					if conflict {
						continue
					}
					mergeSpans = append(mergeSpans, sp)
					mergeMaster[[2]int{sp.r0, sp.c0}] = [2]int{sp.r1 - sp.r0 + 1, sp.c1 - sp.c0 + 1}
					mergeBounds[[2]int{sp.r0, sp.c0}] = [4]int{sp.r1, sp.c1, sp.origEndR, sp.origEndC}
				}
				rowSparkCols := make(map[int][]int)
				for key := range sparklineAt {
					if cp, ok := colPosMap[key[1]]; ok {
						rowSparkCols[key[0]] = append(rowSparkCols[key[0]], cp)
					}
				}
				rowCommentCols := make(map[int][]int)
				for key := range commentAt {
					if cp, ok := colPosMap[key[1]]; ok {
						rowCommentCols[key[0]] = append(rowCommentCols[key[0]], cp)
					}
				}
				rowAnchorCols := make(map[int][]int)
				for key := range cellAnchorTargets {
					if key[0] == pos {
						if cp, ok := colPosMap[key[2]]; ok {
							rowAnchorCols[key[1]] = append(rowAnchorCols[key[1]], cp)
						}
					}
				}
				_, _ = bodyW.WriteString(`<div class="oox-table-wrap"><table class="oox-table oox-table-xlsx">`)
				if len(sh.ColWidths) > 0 || len(sh.colRangeMetas) > 0 || len(colSpacerWidth) > 0 {
					_, _ = bodyW.WriteString(`<colgroup>`)
					for _, c := range visibleCols {
						if spW, isSpacer := colSpacerWidth[c]; isSpacer && spW > 0 && isFiniteFloat(spW) {
							fmt.Fprintf(bodyW, `<col class="oox-spacer-col" style="width:%.1fpt;min-width:%.1fpt">`, spW, spW)
						} else if cw, _, _, ok := sh.colWidthAt(c); ok && cw > 0 && isFiniteFloat(cw) {
							fmt.Fprintf(bodyW, `<col style="min-width:%.1fpt">`, cw)
						} else {
							_, _ = bodyW.WriteString(`<col>`)
						}
					}
					_, _ = bodyW.WriteString(`</colgroup>`)
				}
				headerCrossesBody := false
				for _, sp := range mergeSpans {
					if sp.r0 == 0 && sp.r1 >= 1 {
						headerCrossesBody = true
						break
					}
					if sp.r0 > 0 {
						break
					}
				}
				hasHeader := htmlXLSXSheetHasHeaderRow(wb, sh, si, visibleRows, visibleCols, headerCrossesBody)
				tblOverlayCache := make(map[xlsxMergeKey]*xlsxTableOverlay)
				tableOverlayAt := func(rr, cc int) *xlsxTableOverlay {
					if len(sh.Tables) == 0 && len(sh.PivotTables) == 0 {
						return nil
					}
					k := xlsxMergeKey{row: rr, col: cc}
					if ov, ok := tblOverlayCache[k]; ok {
						return ov
					}
					ov := xlsxResolveTableOverlay(sh, rr, cc, th, memStyles)
					if ov == nil && len(sh.PivotTables) > 0 {
						ov = xlsxResolvePivotOverlay(sh, rr, cc, th, memStyles)
					}
					tblOverlayCache[k] = ov
					return ov
				}
				cellBorderAt := func(rr, cc, side int) *CellBorder {
					if len(cfMap) > 0 {
						if cfe := cfMap[xlsxMergeKey{row: rr, col: cc}]; cfe != nil && cfe.style != nil && cfe.style.Borders[side] != nil {
							return cfe.style.Borders[side]
						}
					}
					if cst := sh.effectiveCellStyle(rr, cc); cst != nil && cst.Borders[side] != nil {
						return cst.Borders[side]
					}
					if ov := tableOverlayAt(rr, cc); ov != nil && ov.borders[side] != nil {
						return ov.borders[side]
					}
					return nil
				}
				nextMergeIdx := 0
				var activeMerges []xlsxMergeSpan
				emitOneCell := func(rPos, cPos, r, c int, tag string, asHeader bool, colMap map[int]Cell) error {
					cell := colMap[c]
					_, _ = bodyW.WriteString(`<` + tag)
					if cellAnchorTargets[[3]int{pos, r, c}] {
						_, _ = bodyW.WriteString(` id="s`)
						_, _ = bodyW.WriteString(strconv.Itoa(pos + 1))
						_ = bodyW.WriteByte('-')
						_, _ = bodyW.WriteString(xlsxFormatCellRef(r, c))
						_ = bodyW.WriteByte('"')
					}
					if sp, ok := mergeMaster[[2]int{rPos, cPos}]; ok {
						if sp[0] > 1 {
							_, _ = bodyW.WriteString(` rowspan="`)
							_, _ = bodyW.WriteString(strconv.Itoa(sp[0]))
							_ = bodyW.WriteByte('"')
						}
						if sp[1] > 1 {
							_, _ = bodyW.WriteString(` colspan="`)
							_, _ = bodyW.WriteString(strconv.Itoa(sp[1]))
							_ = bodyW.WriteByte('"')
						}
					}
					st := sh.effectiveCellStyle(r, c)
					ov := tableOverlayAt(r, c)
					var cf *xlsxCFCellEffect
					if len(cfMap) > 0 {
						cf = cfMap[xlsxMergeKey{row: r, col: c}]
					}
					var effFill *gfxgo.Color
					var effGrad *CellGradientFill
					if ov != nil {
						if ov.gradientFill != nil && len(ov.gradientFill.Stops) > 0 {
							effGrad = ov.gradientFill
						} else if ov.hasFill && ov.fillColor.A > 0 {
							cCopy := ov.fillColor
							effFill = &cCopy
						}
					}
					if st != nil {
						if st.FillColor != nil && st.FillColor.A > 0 {
							effFill = st.FillColor
							effGrad = nil
						}
						if st.GradientFill != nil && len(st.GradientFill.Stops) > 0 {
							effGrad = st.GradientFill
							effFill = nil
						}
					}
					if cf != nil {
						if cf.style != nil && cf.style.GradientFill != nil && len(cf.style.GradientFill.Stops) > 0 {
							effGrad = cf.style.GradientFill
							effFill = nil
						} else if cf.style != nil && cf.style.FillColor != nil && cf.style.FillColor.A > 0 {
							effFill = cf.style.FillColor
							effGrad = nil
						} else if cf.colorScaleBg != nil && cf.colorScaleBg.A > 0 {
							effFill = cf.colorScaleBg
							effGrad = nil
						}
					}
					gradExpr, gradFallback := htmlXLSXCellGradientToCSS(effGrad)
					hasCellFill := (effFill != nil && effFill.A > 0) || gradExpr != "" || gradFallback != ""
					var effFontColor *gfxgo.Color
					if ov != nil && ov.hasText && ov.textColor.A > 0 {
						tc := ov.textColor
						effFontColor = &tc
					}
					if st != nil && st.FontColor != nil && st.FontColor.A > 0 {
						effFontColor = st.FontColor
					}
					if cf != nil && cf.style != nil && cf.style.FontColor != nil && cf.style.FontColor.A > 0 {
						effFontColor = cf.style.FontColor
					}
					var css strings.Builder
					if effFill != nil && effFill.A > 0 {
						css.WriteString("background-color:")
						css.WriteString(svgHexColor(*effFill))
						css.WriteByte(';')
					} else if gradFallback != "" {
						css.WriteString("background-color:")
						css.WriteString(gradFallback)
						css.WriteByte(';')
					}
					if cf != nil && cf.dataBar != nil {
						pct := clamp01(cf.dataBar.ratio) * 100.0
						barClr := svgHexColor(cf.dataBar.fillColor)
						dir := "to right"
						if cf.dataBar.rtl {
							dir = "to left"
						}
						if gradExpr != "" {
							fmt.Fprintf(&css, "background-image:linear-gradient(%s,%s %.1f%%,transparent %.1f%%),%s;", dir, barClr, pct, pct, gradExpr)
						} else {
							fmt.Fprintf(&css, "background-image:linear-gradient(%s,%s %.1f%%,transparent %.1f%%);", dir, barClr, pct, pct)
						}
					} else if gradExpr != "" {
						css.WriteString("background-image:")
						css.WriteString(gradExpr)
						css.WriteByte(';')
					}
					if effFontColor != nil && effFontColor.A > 0 && (hasCellFill || effFontColor.R > 0.02 || effFontColor.G > 0.02 || effFontColor.B > 0.02) {
						css.WriteString("color:")
						css.WriteString(svgHexColor(*effFontColor))
						css.WriteByte(';')
					}
					effSize := 0.0
					if st != nil && st.FontSize > 0 && isFiniteFloat(st.FontSize) {
						effSize = st.FontSize
					}
					if cf != nil && cf.style != nil && cf.style.FontSize > 0 && isFiniteFloat(cf.style.FontSize) {
						effSize = cf.style.FontSize
					}
					if effSize > 0 && math.Abs(effSize-11.0) > 0.5 {
						css.WriteString("font-size:")
						css.WriteString(htmlFormatPt(effSize))
						css.WriteString("pt;")
					}
					effFam := ""
					if st != nil {
						effFam = strings.TrimSpace(st.FontFamily)
					}
					if cf != nil && cf.style != nil && strings.TrimSpace(cf.style.FontFamily) != "" {
						effFam = strings.TrimSpace(cf.style.FontFamily)
					}
					if effFam != "" && !strings.EqualFold(effFam, wb.NormalFontFamily) && !strings.EqualFold(effFam, "Calibri") {
						if safeFam := htmlCSSFontFamilyValue(effFam, cell.Text); safeFam != "" {
							css.WriteString("font-family:")
							css.WriteString(html.EscapeString(safeFam))
							css.WriteByte(';')
						}
					}
					effBold := (st != nil && st.Bold) || (ov != nil && ov.hasBold && ov.bold)
					if cf != nil && cf.style != nil && cf.style.Bold != nil {
						effBold = *cf.style.Bold
					}
					effItalic := (st != nil && st.Italic) || (ov != nil && ov.hasItalic && ov.italic)
					if cf != nil && cf.style != nil && cf.style.Italic != nil {
						effItalic = *cf.style.Italic
					}
					effUnd := (st != nil && st.Underline) || (ov != nil && ov.hasUnderline && ov.underline)
					if cf != nil && cf.style != nil && cf.style.Underline != nil {
						effUnd = *cf.style.Underline
					}
					effStrike := (st != nil && st.Strikeout) || (ov != nil && ov.hasStrikeout && ov.strikeout)
					if cf != nil && cf.style != nil && cf.style.Strikeout != nil {
						effStrike = *cf.style.Strikeout
					}
					if effBold && !asHeader {
						css.WriteString("font-weight:700;")
					}
					if effItalic {
						css.WriteString("font-style:italic;")
					}
					if effUnd && effStrike {
						css.WriteString("text-decoration:underline line-through;")
					} else if effUnd {
						css.WriteString("text-decoration:underline;")
					} else if effStrike {
						css.WriteString("text-decoration:line-through;")
					}
					if st != nil {
						if al := htmlParagraphAlignCSS(st.Align); al != "" {
							css.WriteString("text-align:")
							css.WriteString(al)
							css.WriteByte(';')
						} else if cell.Type == CellNumber && !asHeader {
							css.WriteString("text-align:right;")
						}
						if va := htmlVAlignCSS(st.VerticalAlign); va != "" {
							css.WriteString("vertical-align:")
							css.WriteString(va)
							css.WriteByte(';')
						}
					} else if cell.Type == CellNumber && !asHeader {
						css.WriteString("text-align:right;")
					}
					sideNames := [4]string{"border-top", "border-right", "border-bottom", "border-left"}
					mb, isMergedMaster := mergeBounds[[2]int{rPos, cPos}]
					for bi := 0; bi < 4; bi++ {
						var bdr *CellBorder
						if isMergedMaster {
							endRPos, endCPos, origEndR, origEndC := mb[0], mb[1], mb[2], mb[3]
							endR, endC := visibleRows[endRPos], visibleCols[endCPos]
							switch bi {
							case 0:
								for cp := cPos; bdr == nil && cp <= endCPos; cp++ {
									cc := visibleCols[cp]
									if _, isSp := colSpacerWidth[cc]; isSp {
										continue
									}
									bdr = cellBorderAt(r, cc, 0)
								}
							case 1:
								for rp := rPos; bdr == nil && rp <= endRPos; rp++ {
									rr := visibleRows[rp]
									if _, isSp := rowSpacerHeight[rr]; isSp {
										continue
									}
									bdr = cellBorderAt(rr, endC, 1)
								}
								if bdr == nil && origEndC != endC {
									bdr = cellBorderAt(r, origEndC, 1)
								}
								if bdr == nil {
									bdr = cellBorderAt(r, c, 1)
								}
							case 2:
								for cp := cPos; bdr == nil && cp <= endCPos; cp++ {
									cc := visibleCols[cp]
									if _, isSp := colSpacerWidth[cc]; isSp {
										continue
									}
									bdr = cellBorderAt(endR, cc, 2)
								}
								if bdr == nil && origEndR != endR {
									bdr = cellBorderAt(origEndR, c, 2)
								}
								if bdr == nil {
									bdr = cellBorderAt(r, c, 2)
								}
							case 3:
								for rp := rPos; bdr == nil && rp <= endRPos; rp++ {
									rr := visibleRows[rp]
									if _, isSp := rowSpacerHeight[rr]; isSp {
										continue
									}
									bdr = cellBorderAt(rr, c, 3)
								}
							}
						} else {
							bdr = cellBorderAt(r, c, bi)
						}
						if bc := htmlCellBorderToCSS(bdr); bc != "" {
							css.WriteString(sideNames[bi])
							css.WriteByte(':')
							css.WriteString(bc)
							css.WriteByte(';')
						}
					}
					if cell.NumColor != nil && cell.NumColor.A > 0 && (hasCellFill || cell.NumColor.R > 0.02 || cell.NumColor.G > 0.02 || cell.NumColor.B > 0.02) {
						css.WriteString("color:")
						css.WriteString(svgHexColor(*cell.NumColor))
						css.WriteByte(';')
					}
					if css.Len() > 0 {
						_, _ = bodyW.WriteString(` style="`)
						_, _ = bodyW.WriteString(css.String())
						_ = bodyW.WriteByte('"')
					}
					_ = bodyW.WriteByte('>')
					if cf != nil && cf.iconSet != nil {
						if icSVG := htmlRenderCFIconInlineSVG(cf.iconSet); icSVG != "" {
							_, _ = bodyW.WriteString(icSVG)
						}
					}
					if spEntry, hasSp := sparklineAt[[2]int{r, c}]; hasSp {
						sVals, sValid := xlsxCollectSparklineValuesOpts(spEntry.sp.Formula, sh, wb.Sheets, si, wb.DefinedNames, spEntry.grp.DisplayHidden)
						if spSVG := htmlRenderSparklineInlineSVG(spEntry.grp, sVals, sValid, l10n.sparklineLabel); spSVG != "" {
							feats.hasSparkline = true
							_, _ = bodyW.WriteString(spSVG)
						}
					}
					hideVal := cf != nil && cf.hideValue
					if cell.IsCheckbox {
						feats.hasFormControl = true
						_, _ = bodyW.WriteString(`<input type="checkbox" disabled`)
						if strings.EqualFold(strings.TrimSpace(cell.Raw), "1") || strings.EqualFold(strings.TrimSpace(cell.Text), "true") {
							_, _ = bodyW.WriteString(` checked`)
						}
						_ = bodyW.WriteByte('>')
					} else if cell.Image != nil && len(cell.Image.Data) > 0 {
						emittedSheetImgHashes[sha256.Sum256(cell.Image.Data)] = true
						mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, cell.Image.Data, cell.Image.Format, 0, 0, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
						if ierr != nil {
							return ierr
						}
						htmlFlowWriteInlineImg(bodyW, mime, payload, cell.Image.Alt, cell.Image.Width, cell.Image.Height)
					} else if !hideVal {
						href, targetSheetPos, _, _, isIntLink := htmlResolveXLSXCellLink(cell, si, wb, sheetPosByName, sheetPosByIdx)
						if href != "" {
							_, _ = bodyW.WriteString(`<a href="`)
							_, _ = bodyW.WriteString(html.EscapeString(href))
							_ = bodyW.WriteByte('"')
							if isIntLink && multiSheet && targetSheetPos >= 0 {
								feats.hasSheetLinks = true
								_, _ = bodyW.WriteString(` data-sheet-target="`)
								_, _ = bodyW.WriteString(strconv.Itoa(targetSheetPos))
								_ = bodyW.WriteByte('"')
							} else {
								lowH := strings.ToLower(href)
								if strings.HasPrefix(lowH, "http://") || strings.HasPrefix(lowH, "https://") {
									_, _ = bodyW.WriteString(` target="_blank" rel="noopener noreferrer"`)
								}
							}
							_ = bodyW.WriteByte('>')
						}
						if len(cell.RichText) > 0 {
							for _, rt := range cell.RichText {
								var rst strings.Builder
								if rt.Color != nil && rt.Color.A > 0 && (hasCellFill || rt.Color.R > 0.02 || rt.Color.G > 0.02 || rt.Color.B > 0.02) {
									rst.WriteString("color:")
									rst.WriteString(svgHexColor(*rt.Color))
									rst.WriteByte(';')
								}
								if rt.FontSize > 0 && isFiniteFloat(rt.FontSize) {
									rst.WriteString("font-size:")
									rst.WriteString(htmlFormatPt(rt.FontSize))
									rst.WriteString("pt;")
								}
								if fam := strings.TrimSpace(rt.FontFamily); fam != "" {
									if safeFam := htmlCSSFontFamilyValue(fam, rt.Text); safeFam != "" {
										rst.WriteString("font-family:")
										rst.WriteString(html.EscapeString(safeFam))
										rst.WriteByte(';')
									}
								}
								if rst.Len() > 0 {
									_, _ = bodyW.WriteString(`<span style="`)
									_, _ = bodyW.WriteString(rst.String())
									_, _ = bodyW.WriteString(`">`)
								}
								if rt.Bold {
									_, _ = bodyW.WriteString(`<strong>`)
								}
								if rt.Italic {
									_, _ = bodyW.WriteString(`<em>`)
								}
								if rt.Underline {
									_, _ = bodyW.WriteString(`<u>`)
								}
								if rt.Strikeout {
									_, _ = bodyW.WriteString(`<s>`)
								}
								if strings.EqualFold(rt.FontBaseline, "superscript") {
									_, _ = bodyW.WriteString(`<sup>`)
								} else if strings.EqualFold(rt.FontBaseline, "subscript") {
									_, _ = bodyW.WriteString(`<sub>`)
								}
								_, _ = bodyW.WriteString(strings.ReplaceAll(html.EscapeString(rt.Text), "\n", "<br>"))
								if strings.EqualFold(rt.FontBaseline, "subscript") {
									_, _ = bodyW.WriteString(`</sub>`)
								} else if strings.EqualFold(rt.FontBaseline, "superscript") {
									_, _ = bodyW.WriteString(`</sup>`)
								}
								if rt.Strikeout {
									_, _ = bodyW.WriteString(`</s>`)
								}
								if rt.Underline {
									_, _ = bodyW.WriteString(`</u>`)
								}
								if rt.Italic {
									_, _ = bodyW.WriteString(`</em>`)
								}
								if rt.Bold {
									_, _ = bodyW.WriteString(`</strong>`)
								}
								if rst.Len() > 0 {
									_, _ = bodyW.WriteString(`</span>`)
								}
							}
						} else {
							_, _ = bodyW.WriteString(strings.ReplaceAll(html.EscapeString(cellDisplayText(cell)), "\n", "<br>"))
						}
						if href != "" {
							_, _ = bodyW.WriteString(`</a>`)
						}
					}
					if cIdxs := commentAt[[2]int{r, c}]; len(cIdxs) > 0 {
						feats.hasNotes = true
						posStr := strconv.Itoa(pos)
						for _, cIdx := range cIdxs {
							cIdxStr := strconv.Itoa(cIdx)
							_, _ = bodyW.WriteString(` <a id="cmtref-`)
							_, _ = bodyW.WriteString(posStr)
							_ = bodyW.WriteByte('-')
							_, _ = bodyW.WriteString(cIdxStr)
							_, _ = bodyW.WriteString(`" class="oox-cmt-mark" href="#cmt-`)
							_, _ = bodyW.WriteString(posStr)
							_ = bodyW.WriteByte('-')
							_, _ = bodyW.WriteString(cIdxStr)
							_, _ = bodyW.WriteString(`"><sup>[`)
							_, _ = bodyW.WriteString(strconv.Itoa(cIdx + 1))
							_, _ = bodyW.WriteString(`]</sup></a>`)
						}
					}
					_, _ = bodyW.WriteString(`</` + tag + `>`)
					return nil
				}
				emitXLSXRow := func(rPos int, asHeader bool) error {
					if err := ctx.Err(); err != nil {
						return err
					}
					keep := 0
					for _, ms := range activeMerges {
						if ms.r1 >= rPos {
							activeMerges[keep] = ms
							keep++
						}
					}
					activeMerges = activeMerges[:keep]
					added := false
					for nextMergeIdx < len(mergeSpans) && mergeSpans[nextMergeIdx].r0 == rPos {
						activeMerges = append(activeMerges, mergeSpans[nextMergeIdx])
						nextMergeIdx++
						added = true
					}
					if added && len(activeMerges) > 1 {
						sort.Slice(activeMerges, func(a, b int) bool { return activeMerges[a].c0 < activeMerges[b].c0 })
					}
					r := visibleRows[rPos]
					spH, isSpacerRow := rowSpacerHeight[r]
					if isSpacerRow {
						fmt.Fprintf(bodyW, `<tr class="oox-spacer-row" style="height:%spt">`, htmlFormatPt(spH))
					} else {
						_, _ = bodyW.WriteString(`<tr`)
						if rh, ok := sh.RowHeights[r]; ok && rh > 0 && isFiniteFloat(rh) {
							fmt.Fprintf(bodyW, ` style="height:%spt"`, htmlFormatPt(rh))
						}
						_ = bodyW.WriteByte('>')
					}
					tag := "td"
					if asHeader {
						tag = "th"
					}
					var colMap map[int]Cell
					if !isSpacerRow {
						colMap = sh.Rows[r]
					}
					useSparseSkip := isSpacerRow || (!asHeader && len(visibleCols) > 32 && sh.RowStyles[r] == nil && len(styledColPos) == 0)
					if useSparseSkip {
						rowCols := make([]int, 0, len(colMap)+len(activeMerges)*2+len(rowSparkCols[r])+len(rowCommentCols[r])+len(rowAnchorCols[r])+len(cfRowCols[r]))
						for c := range colMap {
							if cp, ok := colPosMap[c]; ok {
								rowCols = append(rowCols, cp)
							}
						}
						for _, cp := range rowSparkCols[r] {
							rowCols = append(rowCols, cp)
						}
						for _, cp := range rowCommentCols[r] {
							rowCols = append(rowCols, cp)
						}
						for _, cp := range rowAnchorCols[r] {
							rowCols = append(rowCols, cp)
						}
						for _, c := range cfRowCols[r] {
							if cp, ok := colPosMap[c]; ok {
								rowCols = append(rowCols, cp)
							}
						}
						for _, ms := range activeMerges {
							rowCols = append(rowCols, ms.c0)
						}
						sort.Ints(rowCols)
						uniqCols := rowCols[:0]
						for _, cp := range rowCols {
							if len(uniqCols) == 0 || uniqCols[len(uniqCols)-1] != cp {
								uniqCols = append(uniqCols, cp)
							}
						}
						emitGap := func(span int) {
							if span <= 0 {
								return
							}
							if span == 1 {
								_, _ = bodyW.WriteString(`<` + tag + ` class="oox-sparse-gap"></` + tag + `>`)
							} else {
								_, _ = bodyW.WriteString(`<` + tag + ` class="oox-sparse-gap" colspan="`)
								_, _ = bodyW.WriteString(strconv.Itoa(span))
								_, _ = bodyW.WriteString(`"></` + tag + `>`)
							}
						}
						curPos := 0
						mCur := 0
						for ui, cPos := range uniqCols {
							if ui&255 == 0 {
								if err := ctx.Err(); err != nil {
									return err
								}
							}
							if cPos < curPos {
								continue
							}
							for mCur < len(activeMerges) && activeMerges[mCur].c1 < curPos {
								mCur++
							}
							for mCur < len(activeMerges) && activeMerges[mCur].c0 < cPos {
								ms := activeMerges[mCur]
								if ms.c0 > curPos {
									emitGap(ms.c0 - curPos)
								}
								if rPos == ms.r0 {
									if err := emitOneCell(rPos, ms.c0, r, visibleCols[ms.c0], tag, asHeader, colMap); err != nil {
										return err
									}
								}
								curPos = ms.c1 + 1
								mCur++
							}
							if cPos < curPos {
								continue
							}
							if cPos > curPos {
								emitGap(cPos - curPos)
							}
							for mCur < len(activeMerges) && activeMerges[mCur].c1 < cPos {
								mCur++
							}
							if mCur < len(activeMerges) && cPos >= activeMerges[mCur].c0 && cPos <= activeMerges[mCur].c1 {
								ms := activeMerges[mCur]
								if rPos == ms.r0 && cPos == ms.c0 {
									if err := emitOneCell(rPos, cPos, r, visibleCols[cPos], tag, asHeader, colMap); err != nil {
										return err
									}
								}
								curPos = ms.c1 + 1
								mCur++
								continue
							}
							if err := emitOneCell(rPos, cPos, r, visibleCols[cPos], tag, asHeader, colMap); err != nil {
								return err
							}
							curPos = cPos + 1
						}
						for mCur < len(activeMerges) {
							ms := activeMerges[mCur]
							if ms.c1 >= curPos {
								if ms.c0 > curPos {
									emitGap(ms.c0 - curPos)
								}
								if rPos == ms.r0 {
									if err := emitOneCell(rPos, ms.c0, r, visibleCols[ms.c0], tag, asHeader, colMap); err != nil {
										return err
									}
								}
								curPos = ms.c1 + 1
							}
							mCur++
						}
						if curPos < len(visibleCols) {
							emitGap(len(visibleCols) - curPos)
						}
					} else {
						mCur := 0
						for cPos, c := range visibleCols {
							if cPos&255 == 0 {
								if err := ctx.Err(); err != nil {
									return err
								}
							}
							for mCur < len(activeMerges) && activeMerges[mCur].c1 < cPos {
								mCur++
							}
							if mCur < len(activeMerges) && cPos >= activeMerges[mCur].c0 && cPos <= activeMerges[mCur].c1 {
								if !(rPos == activeMerges[mCur].r0 && cPos == activeMerges[mCur].c0) {
									continue
								}
							}
							if err := emitOneCell(rPos, cPos, r, c, tag, asHeader, colMap); err != nil {
								return err
							}
						}
					}
					_, _ = bodyW.WriteString(`</tr>`)
					return nil
				}
				if hasHeader && !headerCrossesBody {
					_, _ = bodyW.WriteString(`<thead>`)
					if err := emitXLSXRow(0, true); err != nil {
						return err
					}
					_, _ = bodyW.WriteString(`</thead><tbody>`)
					for rPos := 1; rPos < len(visibleRows); rPos++ {
						if err := emitXLSXRow(rPos, false); err != nil {
							return err
						}
					}
					_, _ = bodyW.WriteString(`</tbody>`)
				} else if hasHeader {
					_, _ = bodyW.WriteString(`<tbody>`)
					for rPos := 0; rPos < len(visibleRows); rPos++ {
						if err := emitXLSXRow(rPos, rPos == 0); err != nil {
							return err
						}
					}
					_, _ = bodyW.WriteString(`</tbody>`)
				} else {
					_, _ = bodyW.WriteString(`<tbody>`)
					for rPos := 0; rPos < len(visibleRows); rPos++ {
						if err := emitXLSXRow(rPos, false); err != nil {
							return err
						}
					}
					_, _ = bodyW.WriteString(`</tbody>`)
				}
				_, _ = bodyW.WriteString(`</table></div>`)
			}
		}
		for _, pt := range sh.PivotTables {
			if strings.TrimSpace(pt.Name) == "" && len(pt.Fields) == 0 {
				continue
			}
			_, _ = bodyW.WriteString(`<div class="oox-pivot" data-pivot-name="`)
			_, _ = bodyW.WriteString(html.EscapeString(strings.TrimSpace(pt.Name)))
			_, _ = bodyW.WriteString(`">`)
			if maxRow < 0 && len(pt.Fields) > 0 {
				_, _ = bodyW.WriteString(`<div class="oox-table-wrap"><table class="oox-table"><thead><tr>`)
				for _, f := range pt.Fields {
					_, _ = bodyW.WriteString(`<th>`)
					_, _ = bodyW.WriteString(html.EscapeString(f.Name))
					_, _ = bodyW.WriteString(`</th>`)
				}
				_, _ = bodyW.WriteString(`</tr></thead></table></div>`)
			}
			_, _ = bodyW.WriteString(`</div>`)
		}
		var chartLookupVis chartFormulaLookupVis
		var chartLookup chartFormulaLookup
		if len(sh.Charts) > 0 || len(sh.drawings) > 0 {
			chartLookupVis = xlsxMakeChartFormulaLookup(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, si)
			chartLookup = func(ref string) ([]string, []float64, bool) {
				cats, vals, _, ok := chartLookupVis(ref, true)
				return cats, vals, ok
			}
		}
		renderedChartCount := 0
		for _, ch := range sh.Charts {
			if ch.Hidden || ch.Chart == nil {
				continue
			}
			svgSeq++
			chHTML, err := htmlRenderChartInlineSVGWithLookup(ctx, ch.Chart, wb.srcPkg, "", th, ch.Width, ch.Height, ch.Name, "xch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI, chartLookup, chartLookupVis)
			if err != nil {
				return err
			}
			if chHTML != "" {
				feats.hasVector = true
				renderedChartCount++
				_, _ = bodyW.WriteString(chHTML)
			}
		}
		if wb.srcPkg != nil && len(sh.drawings) > 0 {
			drawChartIdx := 0
			for _, dr := range sh.drawings {
				if dr.kind != xlsxDrawChart || dr.hidden || dr.chartPart == "" {
					continue
				}
				drawChartIdx++
				if drawChartIdx <= renderedChartCount {
					continue
				}
				svgSeq++
				chHTML, err := htmlRenderChartInlineSVGWithLookup(ctx, nil, wb.srcPkg, dr.chartPart, th, dr.width, dr.height, dr.name, "xch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI, chartLookup, chartLookupVis)
				if err != nil {
					return err
				}
				if chHTML != "" {
					feats.hasVector = true
					_, _ = bodyW.WriteString(chHTML)
				}
			}
		}
		for _, shp := range sh.Shapes {
			if shp.Hidden {
				continue
			}
			if shp.MathFormula != nil {
				svgSeq++
				mHTML, err := htmlRenderMathInlineSVG(ctx, shp.MathFormula, 12, gfxgo.Black, false, nil, "xm"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
				if err != nil {
					return err
				}
				if mHTML != "" {
					feats.hasMath = true
					_, _ = bodyW.WriteString(mHTML)
				}
			}
			sw, shH := shp.Width, shp.Height
			if sw <= 0 {
				sw = 240
			}
			if shH <= 0 {
				shH = 140
			}
			elems := xlsxRenderPublicSheetShape(shp, gfxgo.RectXYWH(0, 0, sw, shH), gfxgo.Identity(), th, effFonts, wb.NormalFontFamily, 1.0, false)
			if len(elems) > 0 {
				svgSeq++
				cls := "oox-shape-svg"
				if shp.Kind == SheetShapeSmartArt {
					cls = "oox-smartart-svg"
				}
				svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, gfxgo.RectXYWH(0, 0, sw, shH), cls, htmlCleanAltText(shp.Name), "xsh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
				if err != nil {
					return err
				}
				if svgStr != "" {
					feats.hasVector = true
					_, _ = bodyW.WriteString(`<figure class="oox-fig">`)
					_, _ = bodyW.WriteString(svgStr)
					_, _ = bodyW.WriteString(`</figure>`)
				}
			} else if txt := strings.TrimSpace(shp.Text); txt != "" {
				_, _ = bodyW.WriteString(`<p>`)
				_, _ = bodyW.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
				_, _ = bodyW.WriteString(`</p>`)
			}
		}
		for _, fc := range sh.FormControls {
			feats.hasFormControl = true
			ot := strings.ToLower(strings.TrimSpace(fc.ObjectType))
			_, _ = bodyW.WriteString(`<span class="oox-ctrl">`)
			switch {
			case strings.Contains(ot, "check"):
				_, _ = bodyW.WriteString(`<label><input type="checkbox" disabled`)
				if fc.Checked {
					_, _ = bodyW.WriteString(` checked`)
				}
				_, _ = bodyW.WriteString(`> `)
				_, _ = bodyW.WriteString(html.EscapeString(strings.TrimSpace(fc.Text)))
				_, _ = bodyW.WriteString(`</label>`)
			case strings.Contains(ot, "radio") || strings.Contains(ot, "option"):
				_, _ = bodyW.WriteString(`<label><input type="radio" disabled`)
				if fc.Checked {
					_, _ = bodyW.WriteString(` checked`)
				}
				_, _ = bodyW.WriteString(`> `)
				_, _ = bodyW.WriteString(html.EscapeString(strings.TrimSpace(fc.Text)))
				_, _ = bodyW.WriteString(`</label>`)
			case strings.Contains(ot, "drop") || strings.Contains(ot, "combo") || strings.Contains(ot, "list"):
				_, _ = bodyW.WriteString(`<select disabled><option>`)
				lbl := strings.TrimSpace(fc.Text)
				if lbl == "" {
					lbl = strings.TrimSpace(fc.Name)
				}
				_, _ = bodyW.WriteString(html.EscapeString(lbl))
				_, _ = bodyW.WriteString(`</option></select>`)
			default:
				_, _ = bodyW.WriteString(`<button type="button" disabled>`)
				lbl := strings.TrimSpace(fc.Text)
				if lbl == "" {
					lbl = strings.TrimSpace(fc.Name)
				}
				_, _ = bodyW.WriteString(html.EscapeString(lbl))
				_, _ = bodyW.WriteString(`</button>`)
			}
			_, _ = bodyW.WriteString(`</span>`)
		}
		for _, im := range sh.Images {
			if im.Hidden || len(im.Data) == 0 {
				continue
			}
			sum := sha256.Sum256(im.Data)
			if emittedSheetImgHashes[sum] {
				continue
			}
			emittedSheetImgHashes[sum] = true
			mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, im.Data, im.Format, 0, 0, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
			if ierr != nil {
				return ierr
			}
			htmlFlowWriteFigure(bodyW, mime, payload, im.Alt)
		}
		if opts.IncludeNotes && len(sh.Comments) > 0 {
			var validCmts []int
			for ci, cm := range sh.Comments {
				if strings.TrimSpace(cm.Text) != "" {
					validCmts = append(validCmts, ci)
				}
			}
			if len(validCmts) > 0 {
				feats.hasNotes = true
				_, _ = bodyW.WriteString(`<section class="oox-notes"><h3>`)
				_, _ = bodyW.WriteString(html.EscapeString(l10n.commentsHeading))
				_, _ = bodyW.WriteString(`</h3><ol>`)
				for _, ci := range validCmts {
					cm := sh.Comments[ci]
					cid := fmt.Sprintf("cmt-%d-%d", pos, ci)
					rid := fmt.Sprintf("cmtref-%d-%d", pos, ci)
					_, _ = bodyW.WriteString(`<li id="`)
					_, _ = bodyW.WriteString(cid)
					_, _ = bodyW.WriteString(`"><strong>`)
					_, _ = bodyW.WriteString(html.EscapeString(xlsxFormatCellRef(cm.Row, cm.Col)))
					if a := strings.TrimSpace(cm.Author); a != "" {
						_, _ = bodyW.WriteString(` (`)
						_, _ = bodyW.WriteString(html.EscapeString(a))
						_ = bodyW.WriteByte(')')
					}
					_, _ = bodyW.WriteString(`: </strong>`)
					_, _ = bodyW.WriteString(strings.ReplaceAll(html.EscapeString(strings.TrimSpace(cm.Text)), "\n", "<br>"))
					_, _ = bodyW.WriteString(` <a class="oox-note-back" href="#`)
					_, _ = bodyW.WriteString(rid)
					_, _ = bodyW.WriteString(`" title="`)
					_, _ = bodyW.WriteString(html.EscapeString(l10n.backToText))
					_, _ = bodyW.WriteString(`">↩</a></li>`)
				}
				_, _ = bodyW.WriteString(`</ol></section>`)
			}
		}
		ftrRaw := strings.TrimSpace(hf.OddFooter)
		if hf.DifferentFirst && strings.TrimSpace(hf.FirstFooter) != "" {
			ftrRaw = strings.TrimSpace(hf.FirstFooter)
		}
		if ftrRaw != "" {
			if err := htmlWriteXLSXHeaderFooter(ctx, bodyW, "footer", "oox-footer", ftrRaw, false, sh, wb, pos+1, totalSheets, title, th, &feats, effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI); err != nil {
				return err
			}
		}
		var sheetRelParts map[string]bool
		if snap != nil && si < len(snap.xlsxSheets) {
			sheetRelParts = snap.xlsxSheets[si].relParts
		}
		if snap != nil && len(sheetRelParts) > 0 {
			for _, m := range snap.media {
				if emittedMedia[m.path] {
					continue
				}
				for _, u := range m.usedBy {
					if sheetRelParts[normalizeOPCPartName(u)] {
						emittedMedia[m.path] = true
						feats.hasMedia = true
						htmlWriteMediaItem(bodyW, m, "", nil, l10n)
						break
					}
				}
			}
		}
		_, _ = bodyW.WriteString(`</section>`)
	}
	if !partialPages && snap != nil {
		var remainMedia []opcExtractedMedia
		for _, m := range snap.media {
			if emittedMedia[m.path] {
				continue
			}
			if len(allowedPartPaths) == 0 || len(m.usedBy) == 0 {
				remainMedia = append(remainMedia, m)
				continue
			}
			for _, u := range m.usedBy {
				if allowedPartPaths[normalizeOPCPartName(u)] {
					remainMedia = append(remainMedia, m)
					break
				}
			}
		}
		if len(remainMedia) > 0 {
			feats.hasMedia = true
			htmlWriteMediaSection(bodyW, remainMedia, l10n)
		}
	}
	if multiSheet {
		_, _ = bodyW.WriteString(`</div><footer class="oox-sheet-tabs" role="tablist">`)
		for pos, si := range visSheets {
			sh := wb.Sheets[si]
			_, _ = bodyW.WriteString(`<label for="ooxSheet`)
			_, _ = bodyW.WriteString(strconv.Itoa(pos))
			_, _ = bodyW.WriteString(`" class="oox-sheet-tab" role="tab" data-sheet-index="`)
			_, _ = bodyW.WriteString(strconv.Itoa(pos))
			_ = bodyW.WriteByte('"')
			if sh.TabColor != nil && sh.TabColor.A > 0 {
				_, _ = bodyW.WriteString(` style="box-shadow:inset 0 2px 0 `)
				_, _ = bodyW.WriteString(svgHexColor(*sh.TabColor))
				_, _ = bodyW.WriteString(`"`)
			}
			_ = bodyW.WriteByte('>')
			_, _ = bodyW.WriteString(html.EscapeString(sh.Name))
			_, _ = bodyW.WriteString(`</label>`)
		}
		_, _ = bodyW.WriteString(`</footer></div>`)
	}
	if err := bodyW.Flush(); err != nil {
		return err
	}
	showOutline := false
	if opts.IncludeOutline != nil && *opts.IncludeOutline && len(outlines) > 0 {
		showOutline = true
	}
	feats.hasOutline = showOutline
	bw := bufio.NewWriterSize(w, 64<<10)
	htmlFlowWriteDocumentHeadWithOpts(bw, title, lang, gen, outlines, feats)
	_, _ = bw.Write(bodyBuf.Bytes())
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, feats.hasSheetTabs, feats.hasSheetLinks)
	return bw.Flush()
}

// htmlCSSColorWithAlpha 将gfxgo.Color转换为标准CSS十六进制或rgba颜色文本
// 入参: c 目标颜色值
// 返回: string CSS颜色值文本
func htmlCSSColorWithAlpha(c gfxgo.Color) string {
	if c.A >= 0.995 {
		return svgHexColor(c)
	}
	var buf [40]byte
	b := append(buf[:0], "rgba("...)
	b = strconv.AppendInt(b, int64(math.Round(clamp01(float64(c.R))*255.0)), 10)
	b = append(b, ',')
	b = strconv.AppendInt(b, int64(math.Round(clamp01(float64(c.G))*255.0)), 10)
	b = append(b, ',')
	b = strconv.AppendInt(b, int64(math.Round(clamp01(float64(c.B))*255.0)), 10)
	b = append(b, ',')
	b = strconv.AppendFloat(b, clamp01(float64(c.A)), 'f', 3, 64)
	b = append(b, ')')
	return string(b)
}

// htmlColorIsDarkOnWhite 计算颜色按透明度叠在白底上的相对亮度并判断是否属于深色背景
// 入参: c 背景颜色值
// 返回: bool 是否为深色背景
func htmlColorIsDarkOnWhite(c gfxgo.Color) bool {
	a := clamp01(float64(c.A))
	r := clamp01(float64(c.R))*a + (1.0 - a)
	g := clamp01(float64(c.G))*a + (1.0 - a)
	b := clamp01(float64(c.B))*a + (1.0 - a)
	lum := 0.2126*r + 0.7152*g + 0.0722*b
	return lum < 0.38
}

// htmlScenePaintToCSS 将ScenePaint纯色、线性渐变、径向渐变或图片填充转换为CSS背景属性声明
// 入参: ctx 取消上下文, p 场景画刷指针, fallbackDPI 光栅回退DPI, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存
// 返回: string CSS背景属性声明, bool 是否为深色背景, bool 是否产生了可见背景, error 取消或编码错误
func htmlScenePaintToCSS(ctx context.Context, p *ScenePaint, fallbackDPI float64, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache) (string, bool, bool, error) {
	if p == nil || p.Kind == ScenePaintNone {
		return "", false, false, nil
	}
	switch p.Kind {
	case ScenePaintSolid:
		if p.Color.A <= 0 {
			return "", false, false, nil
		}
		return "background-color:" + htmlCSSColorWithAlpha(p.Color) + ";", htmlColorIsDarkOnWhite(p.Color), true, nil
	case ScenePaintLinear:
		if len(p.Stops) == 0 {
			return "", false, false, nil
		}
		dx := p.End.X - p.Start.X
		dy := p.End.Y - p.Start.Y
		deg := 180.0
		if math.Hypot(dx, dy) > 1e-6 {
			deg = math.Atan2(dx, -dy) * 180.0 / math.Pi
			deg = math.Mod(deg+360.0, 360.0)
		}
		var sb strings.Builder
		var numBuf [32]byte
		sb.WriteString("background-color:")
		sb.WriteString(htmlCSSColorWithAlpha(p.Stops[0].Color))
		sb.WriteString(";background-image:linear-gradient(")
		sb.Write(strconv.AppendFloat(numBuf[:0], deg, 'f', 1, 64))
		sb.WriteString("deg")
		var sumR, sumG, sumB, sumA float64
		for _, st := range p.Stops {
			sb.WriteByte(',')
			sb.WriteString(htmlCSSColorWithAlpha(st.Color))
			sb.WriteByte(' ')
			sb.Write(strconv.AppendFloat(numBuf[:0], clamp01(st.Offset)*100.0, 'f', 1, 64))
			sb.WriteByte('%')
			sumR += float64(st.Color.R)
			sumG += float64(st.Color.G)
			sumB += float64(st.Color.B)
			sumA += float64(st.Color.A)
		}
		sb.WriteString(");")
		n := float64(len(p.Stops))
		avg := gfxgo.Color{R: float32(sumR / n), G: float32(sumG / n), B: float32(sumB / n), A: float32(sumA / n)}
		return sb.String(), htmlColorIsDarkOnWhite(avg), true, nil
	case ScenePaintRadial, ScenePaintPathGradient:
		if len(p.Stops) == 0 {
			return "", false, false, nil
		}
		cx, cy := 50.0, 50.0
		if !p.Bounds.Empty() && p.Bounds.Width() > 1e-4 && p.Bounds.Height() > 1e-4 {
			cx = clamp01((p.Start.X-p.Bounds.Min.X)/p.Bounds.Width()) * 100.0
			cy = clamp01((p.Start.Y-p.Bounds.Min.Y)/p.Bounds.Height()) * 100.0
		}
		var sb strings.Builder
		var numBuf [32]byte
		sb.WriteString("background-color:")
		sb.WriteString(htmlCSSColorWithAlpha(p.Stops[0].Color))
		sb.WriteString(";background-image:radial-gradient(circle at ")
		sb.Write(strconv.AppendFloat(numBuf[:0], cx, 'f', 1, 64))
		sb.WriteString("% ")
		sb.Write(strconv.AppendFloat(numBuf[:0], cy, 'f', 1, 64))
		sb.WriteByte('%')
		var sumR, sumG, sumB, sumA float64
		for _, st := range p.Stops {
			sb.WriteByte(',')
			sb.WriteString(htmlCSSColorWithAlpha(st.Color))
			sb.WriteByte(' ')
			sb.Write(strconv.AppendFloat(numBuf[:0], clamp01(st.Offset)*100.0, 'f', 1, 64))
			sb.WriteByte('%')
			sumR += float64(st.Color.R)
			sumG += float64(st.Color.G)
			sumB += float64(st.Color.B)
			sumA += float64(st.Color.A)
		}
		sb.WriteString(");")
		n := float64(len(p.Stops))
		avg := gfxgo.Color{R: float32(sumR / n), G: float32(sumG / n), B: float32(sumB / n), A: float32(sumA / n)}
		return sb.String(), htmlColorIsDarkOnWhite(avg), true, nil
	case ScenePaintImage:
		if len(p.ImageData) == 0 {
			return "", false, false, nil
		}
		mime, payload, err := htmlFlowEncodeBrowserPayloadWithDPI(ctx, p.ImageData, p.ImageFormat, 0, 0, fallbackDPI, effFonts, pngEnc, imgCache)
		if err != nil {
			return "", false, false, err
		}
		if uri := htmlSafeCSSDataURI(mime, payload); uri != "" {
			return "background-image:url('" + uri + "');", false, true, nil
		}
	}
	return "", false, false, nil
}

// htmlPPTXResolveSlideBackgroundCSS 沿幻灯片、版式与母版继承链解析有效纯色、渐变或图片背景CSS属性
// 入参: ctx 取消上下文, pres 演示文稿模型, sl 幻灯片指针, master 所属母版指针, layout 所属版式指针, th 生效主题数据, clrMap 颜色映射表, slideSeenImg 本页已输出图像去重表, fallbackDPI 光栅回退DPI, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存
// 返回: string 含style前缀的属性文本, bool 是否存在非默认可见背景, error 取消或编码错误
func htmlPPTXResolveSlideBackgroundCSS(ctx context.Context, pres *Presentation, sl *Slide, master *SlideMaster, layout *SlideLayout, th *themeData, clrMap map[string]string, slideSeenImg map[[32]byte]bool, fallbackDPI float64, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache) (string, bool, error) {
	wPt := pres.Width
	if wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := pres.Height
	if hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	pageRect := gfxgo.RectXYWH(0, 0, wPt, hPt)
	if len(sl.BackgroundImage) > 0 {
		slideSeenImg[sha256.Sum256(sl.BackgroundImage)] = true
		mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, sl.BackgroundImage, sl.BackgroundImageFormat, 0, 0, fallbackDPI, effFonts, pngEnc, imgCache)
		if ierr != nil {
			return "", false, ierr
		}
		if uri := htmlSafeCSSDataURI(mime, payload); uri != "" {
			return ` style="background-image:url('` + uri + `');padding:20px 24px;"`, true, nil
		}
	}
	var bgPaint *ScenePaint
	explicitNoFill := false
	if sl != nil {
		if sl.Background != nil {
			if sl.Background.Kind == ScenePaintNone {
				explicitNoFill = true
			} else {
				bgPaint = sl.Background
			}
		} else if sl.BackgroundRef != nil {
			bgPaint = pptxResolveDirectBgRef(sl.BackgroundRef, pageRect, th, clrMap)
		}
	}
	if !explicitNoFill && bgPaint == nil && layout != nil {
		if layout.Background != nil {
			if layout.Background.Kind == ScenePaintNone {
				explicitNoFill = true
			} else {
				bgPaint = layout.Background
			}
		} else if layout.BackgroundRef != nil {
			bgPaint = pptxResolveDirectBgRef(layout.BackgroundRef, pageRect, th, clrMap)
		}
	}
	if !explicitNoFill && bgPaint == nil && master != nil {
		if master.Background != nil {
			if master.Background.Kind == ScenePaintNone {
				explicitNoFill = true
			} else {
				bgPaint = master.Background
			}
		} else if master.BackgroundRef != nil {
			bgPaint = pptxResolveDirectBgRef(master.BackgroundRef, pageRect, th, clrMap)
		}
	}
	if explicitNoFill || bgPaint == nil {
		return "", false, nil
	}
	if bgPaint.Kind == ScenePaintImage && len(bgPaint.ImageData) > 0 {
		slideSeenImg[sha256.Sum256(bgPaint.ImageData)] = true
	}
	css, isDark, hasBG, err := htmlScenePaintToCSS(ctx, bgPaint, fallbackDPI, effFonts, pngEnc, imgCache)
	if err != nil || !hasBG {
		return "", false, err
	}
	if bgPaint.Kind == ScenePaintSolid && bgPaint.Color.A >= 0.995 && bgPaint.Color.R >= 0.99 && bgPaint.Color.G >= 0.99 && bgPaint.Color.B >= 0.99 {
		return "", false, nil
	}
	var full strings.Builder
	full.WriteString(css)
	full.WriteString("padding:20px 24px;")
	if isDark {
		full.WriteString("color:#f4f4f5;--ink:#f4f4f5;--body:#e5e7eb;--muted:#cbd5e1;")
	}
	return ` style="` + full.String() + `"`, true, nil
}

// htmlPPTXCSSTransform 将组合传播后的旋转与翻转参数转换为CSS transform属性值
// 入参: rotDeg 累计旋转角度(度), flipH 是否水平翻转, flipV 是否垂直翻转
// 返回: string CSS transform值，无旋转翻转时返回空串
func htmlPPTXCSSTransform(rotDeg float64, flipH, flipV bool) string {
	normRot := math.Mod(rotDeg, 360.0)
	if normRot < 0 {
		normRot += 360.0
	}
	hasRot := math.Abs(normRot) > 0.1 && math.Abs(normRot-360.0) > 0.1
	if !hasRot && !flipH && !flipV {
		return ""
	}
	var parts []string
	if hasRot {
		parts = append(parts, fmt.Sprintf("rotate(%.2fdeg)", normRot))
	}
	if flipH {
		parts = append(parts, "scaleX(-1)")
	}
	if flipV {
		parts = append(parts, "scaleY(-1)")
	}
	return strings.Join(parts, " ")
}

// htmlPPTXSlideNotesText 提取幻灯片演讲者备注纯文本并支持NotesParagraphs回退
// 入参: sl 幻灯片模型指针
// 返回: string 去除首尾空白后的演讲者备注文本
func htmlPPTXSlideNotesText(sl *Slide) string {
	if sl == nil {
		return ""
	}
	notesTxt := strings.TrimSpace(sl.Notes)
	if notesTxt == "" && len(sl.NotesParagraphs) > 0 {
		var nb strings.Builder
		for _, np := range sl.NotesParagraphs {
			if pt := slideParagraphPlainText(np); pt != "" {
				if nb.Len() > 0 {
					nb.WriteByte('\n')
				}
				nb.WriteString(pt)
			}
		}
		notesTxt = nb.String()
	}
	return notesTxt
}

// htmlPPTXCollectSlideComments 递归提取幻灯片批注及其回复文本列表
// 入参: list 幻灯片批注切片
// 返回: []string 格式化后的批注文本切片
func htmlPPTXCollectSlideComments(list []SlideComment) []string {
	var out []string
	var walk func(items []SlideComment)
	walk = func(items []SlideComment) {
		for _, c := range items {
			txt := strings.TrimSpace(c.Text)
			if txt == "" && len(c.Paragraphs) > 0 {
				var sb strings.Builder
				for _, p := range c.Paragraphs {
					if pt := slideParagraphPlainText(p); pt != "" {
						if sb.Len() > 0 {
							sb.WriteByte('\n')
						}
						sb.WriteString(pt)
					}
				}
				txt = sb.String()
			}
			if txt != "" {
				if a := strings.TrimSpace(c.Author); a != "" {
					out = append(out, a+": "+txt)
				} else {
					out = append(out, txt)
				}
			}
			if len(c.Replies) > 0 {
				walk(c.Replies)
			}
		}
	}
	walk(list)
	return out
}

// htmlDocxBuildFixedSlideMeta 按选中页列表与只读批注页码快照构建DOCX非流式导出逐页批注元数据
// 入参: doc Word文档模型, cmtSnap 排版返回的只读批注页码快照, selected 选中的原始0基页索引切片, partialPages 是否为选页导出
// 返回: []HTMLSlideMeta 与selected对齐的逐页元数据切片
func htmlDocxBuildFixedSlideMeta(doc *WordDocument, cmtSnap []WordComment, selected []int, partialPages bool) []HTMLSlideMeta {
	if doc == nil || len(selected) == 0 || len(doc.Comments) == 0 {
		return nil
	}
	pageByID := make(map[int]int, len(cmtSnap))
	for _, sc := range cmtSnap {
		pageByID[sc.ID] = sc.Page
	}
	fixedMeta := make([]HTMLSlideMeta, len(selected))
	for idx, cm := range doc.Comments {
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(cm.Blocks, doc.RevisionMode))
		if txt == "" {
			continue
		}
		line := txt
		if a := strings.TrimSpace(cm.Author); a != "" {
			line = a + ": " + txt
		}
		pg := cm.Page
		if idx < len(cmtSnap) && cmtSnap[idx].ID == cm.ID {
			pg = cmtSnap[idx].Page
		} else if snapPg, ok := pageByID[cm.ID]; ok {
			pg = snapPg
		}
		pg = max(pg, 0)
		targetIdx := -1
		for i, origP := range selected {
			if origP == pg {
				targetIdx = i
				break
			}
		}
		if targetIdx < 0 && !partialPages && len(fixedMeta) > 0 {
			targetIdx = min(pg, len(fixedMeta)-1)
		}
		if targetIdx >= 0 && targetIdx < len(fixedMeta) {
			fixedMeta[targetIdx].Comments = append(fixedMeta[targetIdx].Comments, line)
		}
	}
	return fixedMeta
}

// htmlXLSXLayoutWorkbook 对内存Workbook执行完整分页排版并同步返回每页对应的Workbook.Sheets零基索引（覆盖图表表、纯绘图空表与独立批注页）
// 入参: ctx 取消上下文, wb 工作簿模型指针, fonts 生效字体目录
// 返回: []*PageScene 全部可见工作表分页场景切片, []int 每页所属工作表0基索引切片, error 取消或排版错误
func htmlXLSXLayoutWorkbook(ctx context.Context, wb *Workbook, fonts *fontCatalog) ([]*PageScene, []int, error) {
	if wb == nil {
		return nil, nil, ErrNilArgument
	}
	if err := ctx.Err(); err != nil {
		return nil, nil, err
	}
	if fonts == nil {
		fonts = getDefaultSceneFonts()
	}
	var td *themeData
	var ts *xlsxThemeStyle
	if wb.Theme != nil {
		if len(wb.Theme.RawXML) > 0 {
			var terr error
			ts, terr = xlsxParseThemeStyleChecked(wb.Theme.RawXML)
			if terr != nil {
				return nil, nil, terr
			}
		}
		td = themeDataFromPublic(wb.Theme)
		if ts == nil {
			ts = &xlsxThemeStyle{theme: td}
		} else {
			ts.theme = td
		}
	} else if len(wb.origThemeRaw) > 0 {
		var terr error
		ts, terr = xlsxParseThemeStyleChecked(wb.origThemeRaw)
		if terr != nil {
			return nil, nil, terr
		}
		td = ts.theme
	} else {
		td = builtinDefaultTheme
		ts = &xlsxThemeStyle{theme: td}
	}
	preserveOrig := wb.srcPkg != nil
	workSheets := make([]*Sheet, len(wb.Sheets))
	for i, sh := range wb.Sheets {
		if sh != nil {
			cs := xlsxCloneSheetWithOrigin(sh, preserveOrig)
			if wb.NormalFontSize > 0 {
				cs.normalFontSize = wb.NormalFontSize
			}
			if wb.NormalFontFamily != "" {
				cs.normalFontFamily = wb.NormalFontFamily
			}
			workSheets[i] = cs
		}
	}
	forceAll := wb.dirtyData || (wb.CalcProperties != nil && wb.CalcProperties.FullCalcOnLoad)
	if err := xlsxEvalWorkbookContextWithConfig(ctx, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties, forceAll, wb.IndexedColors, evalConfig{}); err != nil {
		return nil, nil, err
	}
	var visibleIndices []int
	for i, sh := range workSheets {
		if sh != nil && !sh.Hidden && !sh.VeryHidden {
			visibleIndices = append(visibleIndices, i)
		}
	}
	if len(visibleIndices) == 0 && len(workSheets) > 0 {
		for i, sh := range workSheets {
			if sh != nil {
				visibleIndices = append(visibleIndices, i)
				break
			}
		}
	}
	pal := wb.IndexedColors
	memStyles := htmlBuildXLSXMemStyles(wb)
	layOpts := xlsxLayoutOptions{styles: memStyles}
	layouts := make(map[int]*xlsxSheetLayout, len(visibleIndices))
	sheetStart := make(map[int]int, len(visibleIndices))
	var pageRefs []xlsxPageRef
	for _, si := range visibleIndices {
		if err := ctx.Err(); err != nil {
			return nil, nil, err
		}
		sh := workSheets[si]
		lay := xlsxComputeSheetLayout(sh, fonts, td, si, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, pal, layOpts)
		layouts[si] = lay
		sheetStart[si] = len(pageRefs)
		for pi := range lay.slices {
			pageRefs = append(pageRefs, xlsxPageRef{sheetIdx: si, sliceIdx: pi})
		}
	}
	docTitle := wb.FileName
	scenes := make([]*PageScene, 0, len(pageRefs))
	sceneSheetIdx := make([]int, 0, len(pageRefs))
	for i, ref := range pageRefs {
		if err := ctx.Err(); err != nil {
			return nil, nil, err
		}
		sh := workSheets[ref.sheetIdx]
		sc := xlsxBuildPageScene(i, ref.sheetIdx, ref.sliceIdx, sh, layouts[ref.sheetIdx], layouts, fonts, ts, wb.srcPkg, memStyles, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, sheetStart, docTitle, layOpts)
		materializePageSceneOutlines(sc, false)
		scenes = append(scenes, sc)
		sceneSheetIdx = append(sceneSheetIdx, ref.sheetIdx)
	}
	return scenes, sceneSheetIdx, nil
}

// htmlFilterExtractedMediaByParts 按允许的OPC部件路径集合过滤提取的音视频与附件列表
// 入参: all 全部提取媒体条目, allowedParts 允许关联的规范化部件路径集合, partialPages 是否为选页导出
// 返回: []opcExtractedMedia 过滤后的媒体条目切片
func htmlFilterExtractedMediaByParts(all []opcExtractedMedia, allowedParts map[string]bool, partialPages bool) []opcExtractedMedia {
	if len(all) == 0 {
		return nil
	}
	filtered := make([]opcExtractedMedia, 0, len(all))
	for _, item := range all {
		if len(item.usedBy) == 0 {
			if !partialPages {
				filtered = append(filtered, item)
			}
			continue
		}
		for _, u := range item.usedBy {
			if allowedParts[normalizeOPCPartName(u)] {
				filtered = append(filtered, item)
				break
			}
		}
	}
	return filtered
}

// htmlPPTXExtractDirectSlideTitle 从内存Slide对象提取标题占位符文本或幻灯片名称作为大纲与目录标题
// 入参: sl 幻灯片模型指针, idx 0基幻灯片索引
// 返回: string 幻灯片标题文本
func htmlPPTXExtractDirectSlideTitle(sl *Slide, idx int) string {
	if sl != nil {
		var walkElem func(el *SlideElement) string
		walkElem = func(el *SlideElement) string {
			if el == nil || el.Hidden {
				return ""
			}
			ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
			if ph == "title" || ph == "ctrtitle" {
				for _, p := range el.Paragraphs {
					if txt := strings.TrimSpace(slideParagraphPlainText(p)); txt != "" {
						return txt
					}
				}
			}
			for i := range el.Children {
				if hit := walkElem(&el.Children[i]); hit != "" {
					return hit
				}
			}
			return ""
		}
		for _, el := range sl.Elements {
			if title := walkElem(el); title != "" {
				return title
			}
		}
		if name := strings.TrimSpace(sl.Name); name != "" {
			return name
		}
	}
	return fmt.Sprintf("Slide %d", idx+1)
}

// htmlPPTXBuildDirectOutlines 基于内存Presentation的幻灯片与分节结构构建非流式HTML大纲目录树
// 入参: p 演示文稿模型指针, totalScenes 已排版的场景总数
// 返回: []OutlineItem 构建完成的大纲目录树
func htmlPPTXBuildDirectOutlines(p *Presentation, totalScenes int) []OutlineItem {
	if p == nil || totalScenes <= 0 {
		return nil
	}
	count := min(len(p.Slides), totalScenes)
	if count <= 0 {
		return nil
	}
	slideItems := make([]OutlineItem, count)
	for i := 0; i < count; i++ {
		slideItems[i] = OutlineItem{
			Title: htmlPPTXExtractDirectSlideTitle(p.Slides[i], i),
			Level: 0,
			Page:  i,
		}
	}
	if len(p.Sections) == 0 {
		return slideItems
	}
	assigned := make([]bool, count)
	items := make([]OutlineItem, 0, len(p.Sections))
	for si, sec := range p.Sections {
		secTitle := strings.TrimSpace(sec.Name)
		if secTitle == "" {
			secTitle = fmt.Sprintf("Section %d", si+1)
		}
		secItem := OutlineItem{Title: secTitle, Level: 0}
		firstSet := false
		for _, idx := range sec.SlideIndices {
			if idx < 0 || idx >= count || assigned[idx] {
				continue
			}
			assigned[idx] = true
			ch := slideItems[idx]
			ch.Level = 1
			if !firstSet {
				secItem.Page = ch.Page
				firstSet = true
			}
			secItem.Children = append(secItem.Children, ch)
		}
		if len(secItem.Children) > 0 {
			items = append(items, secItem)
		}
	}
	for i, used := range assigned {
		if !used {
			items = append(items, slideItems[i])
		}
	}
	return items
}

// htmlPPTXCollectInlineDirectMedia 从内存Slide元素树递归收集音视频载荷并按内容哈希去重
// 入参: elems 幻灯片元素指针切片, seen 已有媒体内容SHA-256摘要集合, dst 目标媒体列表指针
func htmlPPTXCollectInlineDirectMedia(elems []*SlideElement, seen map[[32]byte]bool, dst *[]opcExtractedMedia) {
	var walk func(el *SlideElement)
	walk = func(el *SlideElement) {
		if el == nil || el.Hidden {
			return
		}
		if el.Media != nil && len(el.Media.Data) > 0 {
			sum := sha256.Sum256(el.Media.Data)
			if !seen[sum] {
				seen[sum] = true
				mKind := "video"
				if strings.EqualFold(el.Media.Kind, "audio") {
					mKind = "audio"
				}
				mMIME := mediaMIMETypeByExt(el.Media.Format)
				if mMIME == "" {
					_, mMIME = detectMediaExtAndMIME(el.Media.Data, el.Media.Format)
				}
				*dst = append(*dst, opcExtractedMedia{
					name:        el.Name,
					kind:        mKind,
					contentType: mMIME,
					data:        el.Media.Data,
				})
			}
		}
		for i := range el.Children {
			walk(&el.Children[i])
		}
	}
	for _, el := range elems {
		walk(el)
	}
}

// htmlWritePPTXFlowCore 直接消费Presentation原生模型与视图页槽映射输出高保真PPTX流式语义HTML5（保留背景、组合矩阵变换、图文矢量图表表格公式音视频备注批注与隐藏页媒体）
// 入参: ctx 取消上下文, pres 演示文稿模型, snap 流式快照, selected 选中视图页索引切片, partialPages 是否选页导出, title 生效标题, lang 语言标识, gen 生成器标识, opts HTML导出选项, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存, w 目标输出流
// 返回: error 导出或取消错误
func htmlWritePPTXFlowCore(ctx context.Context, pres *Presentation, snap *htmlFlowSnapshot, selected []int, partialPages bool, title, lang, gen string, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache, w io.Writer) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	l10n := htmlStringsForLang(lang)
	baseTh := themeDataFromPublic(pres.Theme)
	if baseTh == nil {
		baseTh = builtinDefaultTheme
	}
	var feats htmlFlowFeatures
	feats.embeddedFonts = effFonts
	var outlines []htmlFlowOutlineNode
	var bodyBuf bytes.Buffer
	bodyW := bufio.NewWriter(&bodyBuf)
	headingSeq := 0
	svgSeq := 0
	emittedMedia := make(map[string]bool)
	emittedMediaHashes := make(map[[32]byte]bool)
	emitSlideParas := func(dst *bufio.Writer, paras []SlideParagraph, ph string, slidePage int, fallbackLink string, hasBoxFill bool) error {
		listW := htmlFlowListWriter{bw: dst}
		for _, para := range paras {
			hasContent := false
			for _, r := range para.Runs {
				if strings.TrimSpace(r.Text) != "" || r.Math != nil {
					hasContent = true
					break
				}
			}
			if !hasContent {
				continue
			}
			isBullet := !para.BulletNone && (para.Bullet != "" || para.BulletAutoType != "") && ph != "title" && ph != "ctrtitle" && ph != "subtitle" && ph != "hdr" && ph != "ftr" && ph != "sldnum" && ph != "dt"
			if !isBullet {
				listW.close()
			}
			renderSlideRuns := func() error {
				for _, run := range para.Runs {
					if run.Math != nil {
						svgSeq++
						mHTML, err := htmlRenderMathInlineSVG(ctx, run.Math, run.FontSize, run.Color, true, nil, "pm"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
						if err != nil {
							return err
						}
						if mHTML != "" {
							feats.hasMath = true
							_, _ = dst.WriteString(mHTML)
						}
						continue
					}
					if run.Text == "" {
						continue
					}
					href := sanitizeSVGLinkURI(run.LinkURI)
					if href == "" {
						href = sanitizeSVGLinkURI(fallbackLink)
					}
					var st strings.Builder
					if run.Color.A > 0 && (hasBoxFill || run.Color.R > 0.02 || run.Color.G > 0.02 || run.Color.B > 0.02) {
						st.WriteString("color:")
						st.WriteString(svgHexColor(run.Color))
						st.WriteByte(';')
					}
					if run.Highlight != nil && run.Highlight.A > 0 {
						st.WriteString("background-color:")
						st.WriteString(svgHexColor(*run.Highlight))
						st.WriteByte(';')
					}
					if href != "" {
						_, _ = dst.WriteString(`<a href="`)
						_, _ = dst.WriteString(html.EscapeString(href))
						_ = dst.WriteByte('"')
						lowH := strings.ToLower(href)
						if strings.HasPrefix(lowH, "http://") || strings.HasPrefix(lowH, "https://") {
							_, _ = dst.WriteString(` target="_blank" rel="noopener noreferrer"`)
						}
						_ = dst.WriteByte('>')
					}
					if st.Len() > 0 {
						_, _ = dst.WriteString(`<span style="`)
						_, _ = dst.WriteString(st.String())
						_, _ = dst.WriteString(`">`)
					}
					if run.Bold {
						_, _ = dst.WriteString(`<strong>`)
					}
					if run.Italic {
						_, _ = dst.WriteString(`<em>`)
					}
					if run.Underline {
						_, _ = dst.WriteString(`<u>`)
					}
					if run.Strikeout || run.DoubleStrike {
						_, _ = dst.WriteString(`<s>`)
					}
					if run.Baseline > 0.1 {
						_, _ = dst.WriteString(`<sup>`)
					} else if run.Baseline < -0.1 {
						_, _ = dst.WriteString(`<sub>`)
					}
					_, _ = dst.WriteString(strings.ReplaceAll(html.EscapeString(run.Text), "\n", "<br>"))
					if run.Baseline < -0.1 {
						_, _ = dst.WriteString(`</sub>`)
					} else if run.Baseline > 0.1 {
						_, _ = dst.WriteString(`</sup>`)
					}
					if run.Strikeout || run.DoubleStrike {
						_, _ = dst.WriteString(`</s>`)
					}
					if run.Underline {
						_, _ = dst.WriteString(`</u>`)
					}
					if run.Italic {
						_, _ = dst.WriteString(`</em>`)
					}
					if run.Bold {
						_, _ = dst.WriteString(`</strong>`)
					}
					if st.Len() > 0 {
						_, _ = dst.WriteString(`</span>`)
					}
					if href != "" {
						_, _ = dst.WriteString(`</a>`)
					}
				}
				return nil
			}
			var alignAttr string
			if al := htmlParagraphAlignCSS(para.Align); al != "" {
				alignAttr = ` style="text-align:` + al + `"`
			}
			switch ph {
			case "title", "ctrtitle":
				headingSeq++
				hid := "h-" + strconv.Itoa(headingSeq)
				plain := slideParagraphPlainText(para)
				if plain != "" {
					outlines = append(outlines, htmlFlowOutlineNode{title: plain, page: slidePage, anchorID: hid})
				}
				_, _ = dst.WriteString(`<h1 id="` + hid + `"` + alignAttr + `>`)
				if err := renderSlideRuns(); err != nil {
					return err
				}
				_, _ = dst.WriteString(`</h1>`)
			case "subtitle":
				headingSeq++
				hid := "h-" + strconv.Itoa(headingSeq)
				plain := slideParagraphPlainText(para)
				if plain != "" {
					outlines = append(outlines, htmlFlowOutlineNode{title: plain, page: slidePage, anchorID: hid})
				}
				_, _ = dst.WriteString(`<h2 id="` + hid + `"` + alignAttr + `>`)
				if err := renderSlideRuns(); err != nil {
					return err
				}
				_, _ = dst.WriteString(`</h2>`)
			case "hdr":
				feats.hasHeaderFooter = true
				_, _ = dst.WriteString(`<header class="oox-header"` + alignAttr + `>`)
				if err := renderSlideRuns(); err != nil {
					return err
				}
				_, _ = dst.WriteString(`</header>`)
			case "ftr", "sldnum", "dt":
				feats.hasHeaderFooter = true
				_, _ = dst.WriteString(`<footer class="oox-footer"` + alignAttr + `>`)
				if err := renderSlideRuns(); err != nil {
					return err
				}
				_, _ = dst.WriteString(`</footer>`)
			default:
				if isBullet {
					tag, st := htmlListStyleFromPPTXBullet(para.BulletAutoType, para.Bullet)
					alCSS := ""
					if al := htmlParagraphAlignCSS(para.Align); al != "" {
						alCSS = "text-align:" + al
					}
					listW.beginItem(tag, max(para.Level, 0), st, 0, 1, alCSS)
					if err := renderSlideRuns(); err != nil {
						return err
					}
				} else {
					_, _ = dst.WriteString(`<p` + alignAttr + `>`)
					if err := renderSlideRuns(); err != nil {
						return err
					}
					_, _ = dst.WriteString(`</p>`)
				}
			}
		}
		listW.close()
		return nil
	}
	var emitSlideElems func(dst *bufio.Writer, elems []*SlideElement, slideIdx int, seenImg map[[32]byte]bool, parentMat gfxgo.Matrix, cumRot float64, parentFlipH, parentFlipV bool, grpScale pptxGroupScaleMap, thSlide *themeData, clrMap map[string]string, master *SlideMaster, hasSlideBG bool, depth int) error
	emitSlideElems = func(dst *bufio.Writer, elems []*SlideElement, slideIdx int, seenImg map[[32]byte]bool, parentMat gfxgo.Matrix, cumRot float64, parentFlipH, parentFlipV bool, grpScale pptxGroupScaleMap, thSlide *themeData, clrMap map[string]string, master *SlideMaster, hasSlideBG bool, depth int) error {
		if depth >= pptxMaxGroupDepth || len(elems) == 0 {
			return nil
		}
		calcWorld := func(el *SlideElement) (dmlTransform, gfxgo.Matrix, gfxgo.Rect, float64, bool, bool) {
			b := el.Bounds
			if b.Empty() && len(el.Children) > 0 {
				b = pptxGroupChildrenBounds(el.Children, b)
			}
			xf0 := dmlTransform{X: b.Min.X, Y: b.Min.Y, W: b.Width(), H: b.Height(), Rot: el.Rotation, FlipH: el.FlipH, FlipV: el.FlipV}
			xf, mat, _, _, _ := pptxGroupScaledMatrix(xf0, grpScale)
			fullMat := mat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				fullMat = parentMat.Mul(mat)
			}
			wRect := transformRectBounds(gfxgo.RectXYWH(0, 0, max(xf.W, 0), max(xf.H, 0)), fullMat)
			effRot := cumRot + xf.Rot
			effFlipH := parentFlipH != xf.FlipH
			effFlipV := parentFlipV != xf.FlipV
			return xf, fullMat, wRect, effRot, effFlipH, effFlipV
		}
		type worldOrdered struct {
			el    *SlideElement
			prio  int
			wRect gfxgo.Rect
			order int
		}
		wrapped := make([]worldOrdered, len(elems))
		for i, el := range elems {
			prio := 2
			var wr gfxgo.Rect
			if el != nil {
				ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
				if ph == "title" || ph == "ctrtitle" {
					prio = 0
				} else if ph == "subtitle" {
					prio = 1
				} else if ph == "ftr" || ph == "sldnum" || ph == "dt" {
					prio = 3
				}
				_, _, wr, _, _, _ = calcWorld(el)
			}
			wrapped[i] = worldOrdered{el: el, prio: prio, wRect: wr, order: i}
		}
		sort.SliceStable(wrapped, func(i, j int) bool {
			if wrapped[i].prio != wrapped[j].prio {
				return wrapped[i].prio < wrapped[j].prio
			}
			if math.Abs(wrapped[i].wRect.Min.Y-wrapped[j].wRect.Min.Y) > 8.0 {
				return wrapped[i].wRect.Min.Y < wrapped[j].wRect.Min.Y
			}
			if math.Abs(wrapped[i].wRect.Min.X-wrapped[j].wRect.Min.X) > 8.0 {
				return wrapped[i].wRect.Min.X < wrapped[j].wRect.Min.X
			}
			return wrapped[i].order < wrapped[j].order
		})
		for _, item := range wrapped {
			el := item.el
			if err := ctx.Err(); err != nil {
				return err
			}
			if el == nil || el.Hidden {
				continue
			}
			if len(el.Children) > 0 {
				grpBounds := el.Bounds
				var chBounds gfxgo.Rect
				if el.GroupChildBounds != nil {
					chBounds = *el.GroupChildBounds
				} else {
					chBounds = pptxGroupChildrenBounds(el.Children, grpBounds)
				}
				if grpBounds.Empty() && !chBounds.Empty() {
					grpBounds = chBounds
				}
				grpXF := dmlTransform{
					X:        grpBounds.Min.X,
					Y:        grpBounds.Min.Y,
					W:        grpBounds.Width(),
					H:        grpBounds.Height(),
					Rot:      el.Rotation,
					FlipH:    el.FlipH,
					FlipV:    el.FlipV,
					HasChOff: true,
					ChX:      chBounds.Min.X,
					ChY:      chBounds.Min.Y,
					ChW:      chBounds.Width(),
					ChH:      chBounds.Height(),
				}
				effGrpXF, rigidMat, _, _, _ := pptxGroupScaledMatrix(grpXF, grpScale)
				nextParent := rigidMat
				if !parentMat.IsZero() && !parentMat.IsIdentity() {
					nextParent = parentMat.Mul(rigidMat)
				}
				chW, chH := grpXF.ChW, grpXF.ChH
				if chW <= 0 {
					chW = effGrpXF.W
				}
				if chH <= 0 {
					chH = effGrpXF.H
				}
				sx, sy := 1.0, 1.0
				if chW > 0 && effGrpXF.W > 0 {
					sx = effGrpXF.W / chW
				}
				if chH > 0 && effGrpXF.H > 0 {
					sy = effGrpXF.H / chH
				}
				nextOrthoMat, nextOrthoRot, nextOrthoDet := pptxNextGroupOrtho(grpScale, effGrpXF)
				childScale := pptxGroupScaleMap{
					active:     true,
					chX:        grpXF.ChX,
					chY:        grpXF.ChY,
					sx:         sx,
					sy:         sy,
					hasGrpFill: el.Fill != nil && el.Fill.Kind != ScenePaintNone,
					grpPaint:   el.Fill,
					grpBounds:  gfxgo.RectXYWH(0, 0, effGrpXF.W, effGrpXF.H),
					toGroupMat: gfxgo.Identity(),
					hasOrtho:   true,
					orthoMat:   nextOrthoMat,
					orthoRot:   nextOrthoRot,
					orthoDet:   nextOrthoDet,
				}
				if !childScale.hasGrpFill && grpScale.hasGrpFill {
					childScale.hasGrpFill = true
					childScale.grpPaint = grpScale.grpPaint
					childScale.grpBounds = grpScale.grpBounds
					childScale.toGroupMat = grpScale.toGroupMat.Mul(rigidMat)
				}
				nextFlipH := parentFlipH != effGrpXF.FlipH
				nextFlipV := parentFlipV != effGrpXF.FlipV
				childPtrs := make([]*SlideElement, len(el.Children))
				for i := range el.Children {
					childPtrs[i] = &el.Children[i]
				}
				if err := emitSlideElems(dst, childPtrs, slideIdx, seenImg, nextParent, nextOrthoRot, nextFlipH, nextFlipV, childScale, thSlide, clrMap, master, hasSlideBG, depth+1); err != nil {
					return err
				}
				continue
			}
			_, _, worldRect, effRot, effFlipH, effFlipV := calcWorld(el)
			cssXF := htmlPPTXCSSTransform(effRot, effFlipH, effFlipV)
			if el.Media != nil && len(el.Media.Data) > 0 {
				feats.hasMedia = true
				emittedMediaHashes[sha256.Sum256(el.Media.Data)] = true
				mKind := "video"
				if strings.EqualFold(el.Media.Kind, "audio") {
					mKind = "audio"
				}
				mMIME := mediaMIMETypeByExt(el.Media.Format)
				if mMIME == "" {
					_, mMIME = detectMediaExtAndMIME(el.Media.Data, el.Media.Format)
				}
				pMIME := ""
				var pData []byte
				if len(el.Media.PosterData) > 0 {
					seenImg[sha256.Sum256(el.Media.PosterData)] = true
					var perr error
					pMIME, pData, perr = htmlFlowEncodeBrowserPayloadWithDPI(ctx, el.Media.PosterData, el.Media.PosterFormat, 0, 0, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
					if perr != nil {
						return perr
					}
				}
				htmlWriteMediaItem(dst, opcExtractedMedia{
					name:        el.Name,
					kind:        mKind,
					contentType: mMIME,
					data:        el.Media.Data,
				}, pMIME, pData, l10n)
				continue
			}
			if el.Chart != nil {
				svgSeq++
				cw, ch := worldRect.Width(), worldRect.Height()
				if cw <= 0 {
					cw = el.Bounds.Width()
				}
				if ch <= 0 {
					ch = el.Bounds.Height()
				}
				chHTML, err := htmlRenderChartInlineSVG(ctx, el.Chart, pres.srcPkg, "", thSlide, cw, ch, el.Alt, "pch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
				if err != nil {
					return err
				}
				if chHTML != "" {
					feats.hasVector = true
					_, _ = dst.WriteString(chHTML)
				}
				continue
			}
			if el.SmartArt != nil {
				svgSeq++
				sw, shH := worldRect.Width(), worldRect.Height()
				if sw <= 0 {
					sw = el.Bounds.Width()
				}
				if shH <= 0 {
					shH = el.Bounds.Height()
				}
				saHTML, err := htmlRenderSmartArtInlineSVG(ctx, el.SmartArt, thSlide, sw, shH, el.Alt, "psa"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
				if err != nil {
					return err
				}
				if saHTML != "" {
					feats.hasVector = true
					_, _ = dst.WriteString(saHTML)
				}
				continue
			}
			if el.Table != nil && len(el.Table.Rows) > 0 {
				feats.hasTable = true
				tbl := el.Table
				_, _ = dst.WriteString(`<div class="oox-table-wrap"><table class="oox-table">`)
				if len(tbl.ColWidths) > 0 {
					totalW := 0.0
					for _, cw := range tbl.ColWidths {
						if cw > 0 && isFiniteFloat(cw) {
							totalW += cw
						}
					}
					if isFiniteFloat(totalW) && totalW > 0 {
						_, _ = dst.WriteString(`<colgroup>`)
						for _, cw := range tbl.ColWidths {
							pct := (cw / totalW) * 100.0
							if cw > 0 && isFiniteFloat(cw) && isFiniteFloat(pct) && pct > 0 {
								fmt.Fprintf(dst, `<col style="width:%.2f%%">`, pct)
							} else {
								_, _ = dst.WriteString(`<col>`)
							}
						}
						_, _ = dst.WriteString(`</colgroup>`)
					}
				}
				emitPTblRow := func(ri int, asHeader bool) error {
					_, _ = dst.WriteString(`<tr>`)
					tag := "td"
					if asHeader {
						tag = "th"
					}
					for _, cell := range tbl.Rows[ri] {
						if cell.Merged {
							continue
						}
						_, _ = dst.WriteString(`<` + tag)
						rs := min(max(cell.RowSpan, 1), len(tbl.Rows)-ri)
						if rs > 1 {
							_, _ = dst.WriteString(` rowspan="`)
							_, _ = dst.WriteString(strconv.Itoa(rs))
							_ = dst.WriteByte('"')
						}
						if cell.ColSpan > 1 {
							_, _ = dst.WriteString(` colspan="`)
							_, _ = dst.WriteString(strconv.Itoa(cell.ColSpan))
							_ = dst.WriteByte('"')
						}
						hasCellFill := cell.Fill != nil && cell.Fill.A > 0
						var css strings.Builder
						if hasCellFill {
							css.WriteString("background-color:")
							css.WriteString(svgHexColor(*cell.Fill))
							css.WriteByte(';')
						}
						if va := htmlVAlignCSS(cell.TextVerticalAlign); va != "" {
							css.WriteString("vertical-align:")
							css.WriteString(va)
							css.WriteByte(';')
						}
						sideNames := [4]string{"border-top", "border-right", "border-bottom", "border-left"}
						for si := 0; si < 4; si++ {
							if bc := htmlBorderToCSS(cell.Borders[si]); bc != "" {
								css.WriteString(sideNames[si])
								css.WriteByte(':')
								css.WriteString(bc)
								css.WriteByte(';')
							}
						}
						if css.Len() > 0 {
							_, _ = dst.WriteString(` style="`)
							_, _ = dst.WriteString(css.String())
							_ = dst.WriteByte('"')
						}
						_ = dst.WriteByte('>')
						if len(cell.Paragraphs) > 0 {
							if err := emitSlideParas(dst, cell.Paragraphs, "", slideIdx, "", hasCellFill || hasSlideBG); err != nil {
								return err
							}
						} else if txt := strings.TrimSpace(cell.Text); txt != "" {
							_, _ = dst.WriteString(strings.ReplaceAll(html.EscapeString(txt), "\n", "<br>"))
						}
						_, _ = dst.WriteString(`</` + tag + `>`)
					}
					_, _ = dst.WriteString(`</tr>`)
					return nil
				}
				headerCrossesBody := false
				if tbl.FirstRow && len(tbl.Rows) > 1 {
					for _, cell := range tbl.Rows[0] {
						if !cell.Merged && min(max(cell.RowSpan, 1), len(tbl.Rows)) > 1 {
							headerCrossesBody = true
							break
						}
					}
				}
				if headerCrossesBody {
					_, _ = dst.WriteString(`<tbody>`)
					for ri := 0; ri < len(tbl.Rows); ri++ {
						if err := emitPTblRow(ri, ri == 0); err != nil {
							return err
						}
					}
					_, _ = dst.WriteString(`</tbody>`)
				} else {
					startBody := 0
					if tbl.FirstRow {
						_, _ = dst.WriteString(`<thead>`)
						if err := emitPTblRow(0, true); err != nil {
							return err
						}
						_, _ = dst.WriteString(`</thead>`)
						startBody = 1
					}
					if startBody < len(tbl.Rows) {
						_, _ = dst.WriteString(`<tbody>`)
						for ri := startBody; ri < len(tbl.Rows); ri++ {
							if err := emitPTblRow(ri, false); err != nil {
								return err
							}
						}
						_, _ = dst.WriteString(`</tbody>`)
					}
				}
				_, _ = dst.WriteString(`</table></div>`)
				continue
			}
			if el.Kind == "image" || len(el.ImageData) > 0 || len(el.SVGData) > 0 {
				rawData := el.SVGData
				rawFmt := "svg"
				usedSVG := len(rawData) > 0
				if !usedSVG {
					rawData = el.ImageData
					rawFmt = el.ImageFormat
				}
				if len(rawData) > 0 {
					sum := sha256.Sum256(rawData)
					seenImg[sum] = true
					if len(el.ImageData) > 0 {
						seenImg[sha256.Sum256(el.ImageData)] = true
					}
					iw, ih := worldRect.Width(), worldRect.Height()
					if iw <= 0 {
						iw = el.Bounds.Width()
					}
					if ih <= 0 {
						ih = el.Bounds.Height()
					}
					hintW := int(math.Round(iw * 96.0 / 72.0))
					hintH := int(math.Round(ih * 96.0 / 72.0))
					mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, rawData, rawFmt, hintW, hintH, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
					if ierr != nil {
						return ierr
					}
					safeMIME := htmlFlowSanitizeImageMIME(mime)
					if (safeMIME == "" || len(payload) == 0) && usedSVG && len(el.ImageData) > 0 {
						mime, payload, ierr = htmlFlowEncodeBrowserPayloadWithDPI(ctx, el.ImageData, el.ImageFormat, hintW, hintH, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
						if ierr != nil {
							return ierr
						}
						safeMIME = htmlFlowSanitizeImageMIME(mime)
					}
					if safeMIME != "" && len(payload) > 0 {
						if cssXF != "" {
							_, _ = dst.WriteString(`<figure class="oox-fig" style="transform:` + cssXF + `"><img src="data:`)
							_, _ = dst.WriteString(safeMIME)
							_, _ = dst.WriteString(`;base64,`)
							htmlWriteBase64Stream(dst, payload)
							_, _ = dst.WriteString(`" alt="`)
							_, _ = dst.WriteString(html.EscapeString(htmlCleanAltText(el.Alt)))
							_, _ = dst.WriteString(`" loading="lazy"></figure>`)
						} else {
							htmlFlowWriteFigure(dst, safeMIME, payload, el.Alt)
						}
					}
				}
				if len(el.Paragraphs) == 0 {
					continue
				}
			}
			renderDirectElemSVG := func(targetEl SlideElement) (string, error) {
				tmpScene := &PageScene{Width: max(max(worldRect.Max.X, el.Bounds.Max.X), 1), Height: max(max(worldRect.Max.Y, el.Bounds.Max.Y), 1)}
				tblSeq := 0
				hasParentMat := !parentMat.IsZero() && !parentMat.IsIdentity()
				if hasParentMat {
					tmpScene.PushGroup(&SceneGroup{Opacity: 1, Matrix: parentMat})
				}
				pptxRenderDirectElement(tmpScene, effFonts, -1, targetEl, parentMat, cumRot, parentFlipH, parentFlipV, grpScale, thSlide, clrMap, nil, "", master, pres.DefaultTextStyle, &tblSeq, depth)
				if hasParentMat {
					tmpScene.PopGroup()
				}
				if len(tmpScene.Elements) == 0 {
					return "", nil
				}
				svgSeq++
				vb := gfxgo.Rect{}
				if !hasParentMat && !grpScale.active && !el.Bounds.Empty() && el.Rotation == 0 && !el.FlipH && !el.FlipV {
					vb = el.Bounds
				}
				return htmlRenderElementsInlineSVG(ctx, tmpScene.Elements, vb, "oox-shape-svg", htmlCleanAltText(el.Alt), "psh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
			}
			hasParaText := false
			for _, p := range el.Paragraphs {
				if slideParagraphPlainText(p) != "" {
					hasParaText = true
					break
				}
			}
			if hasParaText {
				ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
				hasVisFill := (el.Fill != nil && el.Fill.Kind != ScenePaintNone && (el.Fill.Kind != ScenePaintSolid || el.Fill.Color.A > 0)) || (el.UseGroupFill && grpScale.hasGrpFill)
				hasVisStroke := el.Stroke != nil && el.Stroke.Paint.Kind != ScenePaintNone && el.Stroke.Width > 0
				hasNonPlainGeom := el.CustomPath != nil || (el.PresetGeometry != "" && el.PresetGeometry != "rect" && el.PresetGeometry != "textBox")
				if !el.Bounds.Empty() && (hasVisFill || hasVisStroke || hasNonPlainGeom) {
					isSimpleRect := (!hasNonPlainGeom || el.PresetGeometry == "roundRect") && (!hasVisFill || (el.Fill != nil && el.Fill.Kind == ScenePaintSolid && !el.UseGroupFill)) && cssXF == ""
					if isSimpleRect {
						feats.hasVector = true
						hasBoxFill := hasVisFill && el.Fill != nil && el.Fill.Kind == ScenePaintSolid
						var boxCSS strings.Builder
						if hasBoxFill {
							boxCSS.WriteString("background-color:")
							boxCSS.WriteString(svgHexColor(el.Fill.Color))
							boxCSS.WriteByte(';')
						}
						if hasVisStroke {
							if bc := htmlBorderToCSS(el.Stroke); bc != "" {
								boxCSS.WriteString("border:")
								boxCSS.WriteString(bc)
								boxCSS.WriteByte(';')
							}
						}
						if el.PresetGeometry == "roundRect" {
							boxCSS.WriteString("border-radius:10px;")
						}
						_, _ = dst.WriteString(`<div class="oox-shape-box"`)
						if boxCSS.Len() > 0 {
							_, _ = dst.WriteString(` style="`)
							_, _ = dst.WriteString(boxCSS.String())
							_ = dst.WriteByte('"')
						}
						_ = dst.WriteByte('>')
						if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasBoxFill || hasSlideBG); err != nil {
							return err
						}
						_, _ = dst.WriteString(`</div>`)
					} else {
						bgEl := *el
						bgEl.Paragraphs = nil
						bgSVG, serr := renderDirectElemSVG(bgEl)
						if serr != nil {
							return serr
						}
						if bgSVG != "" {
							feats.hasVector = true
							_, _ = dst.WriteString(`<div class="oox-shape-visual"><div class="oox-shape-bg">`)
							_, _ = dst.WriteString(bgSVG)
							_, _ = dst.WriteString(`</div><div class="oox-shape-fg">`)
							if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasVisFill || hasSlideBG); err != nil {
								return err
							}
							_, _ = dst.WriteString(`</div></div>`)
						} else if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasSlideBG); err != nil {
							return err
						}
					}
				} else if cssXF != "" {
					feats.hasVector = true
					_, _ = dst.WriteString(`<div class="oox-shape-box" style="transform:` + cssXF + `">`)
					if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasSlideBG); err != nil {
						return err
					}
					_, _ = dst.WriteString(`</div>`)
				} else if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasSlideBG); err != nil {
					return err
				}
			} else if !el.Bounds.Empty() && (el.Fill != nil || el.Stroke != nil || el.PresetGeometry != "" || el.CustomPath != nil || el.IsConnector || (el.UseGroupFill && grpScale.hasGrpFill)) {
				svgStr, err := renderDirectElemSVG(*el)
				if err != nil {
					return err
				}
				if svgStr != "" {
					feats.hasVector = true
					_, _ = dst.WriteString(`<figure class="oox-fig">`)
					_, _ = dst.WriteString(svgStr)
					_, _ = dst.WriteString(`</figure>`)
				}
			}
		}
		return nil
	}
	allowedPartPaths := make(map[string]bool)
	emitSlideComments := func(comments []SlideComment) {
		var walk func(list []SlideComment)
		walk = func(list []SlideComment) {
			for _, c := range list {
				txt := strings.TrimSpace(c.Text)
				if txt == "" && len(c.Paragraphs) > 0 {
					var sb strings.Builder
					for _, p := range c.Paragraphs {
						if pt := slideParagraphPlainText(p); pt != "" {
							if sb.Len() > 0 {
								sb.WriteByte('\n')
							}
							sb.WriteString(pt)
						}
					}
					txt = sb.String()
				}
				if txt != "" {
					feats.hasNotes = true
					htmlFlowWriteNoteAside(bodyW, c.Author, txt)
				}
				if len(c.Replies) > 0 {
					walk(c.Replies)
				}
			}
		}
		walk(comments)
	}
	emitSlideNotes := func(sl *Slide) {
		if notesTxt := htmlPPTXSlideNotesText(sl); notesTxt != "" {
			feats.hasNotes = true
			htmlFlowWriteNoteAside(bodyW, "", notesTxt)
		}
	}
	var mediaHashes [][32]byte
	var mediaHashed []bool
	if snap != nil && len(snap.media) > 0 {
		mediaHashes = make([][32]byte, len(snap.media))
		mediaHashed = make([]bool, len(snap.media))
	}
	getMediaHash := func(mi int, data []byte) [32]byte {
		if !mediaHashed[mi] {
			mediaHashes[mi] = sha256.Sum256(data)
			mediaHashed[mi] = true
		}
		return mediaHashes[mi]
	}
	renderedSlides := 0
	for _, p := range selected {
		if err := ctx.Err(); err != nil {
			return err
		}
		var slot htmlPPTXFlowSlot
		if snap != nil && p >= 0 && p < len(snap.pptxSlots) {
			slot = snap.pptxSlots[p]
		} else if p >= 0 && p < len(pres.Slides) {
			slot = htmlPPTXFlowSlot{slideIdx: p, slideNum: p + 1, hidden: pres.Slides[p] != nil && pres.Slides[p].Hidden}
		} else {
			continue
		}
		skipHidden := snap != nil && snap.pptxSkipHidden
		if (slot.hidden && skipHidden) || slot.slideIdx < 0 || slot.slideIdx >= len(pres.Slides) || pres.Slides[slot.slideIdx] == nil {
			continue
		}
		sl := pres.Slides[slot.slideIdx]
		if len(slot.bodyParts) == 0 && pres.srcPkg != nil && sl.srcPartPath != "" {
			slot.bodyParts = htmlFlowCollectOPCPartGraph(pres.srcPkg, sl.srcPartPath, false)
		}
		if len(slot.notesParts) == 0 && pres.srcPkg != nil && sl.notesPartPath != "" {
			slot.notesParts = htmlFlowCollectOPCPartGraph(pres.srcPkg, sl.notesPartPath, true)
		}
		if slot.isNotes {
			for part := range slot.notesParts {
				allowedPartPaths[part] = true
			}
			emitSlideNotes(sl)
			continue
		}
		renderedSlides++
		for part := range slot.bodyParts {
			allowedPartPaths[part] = true
		}
		slideSeenImg := make(map[[32]byte]bool)
		master, layout := pptxResolveDirectSlideMasterLayout(pres, sl)
		thSlide, clrMap := pptxResolveDirectThemeAndClrMap(pres, master, layout, sl)
		if thSlide == nil {
			thSlide = baseTh
		}
		slideBGStyle, hasSlideBG, bgErr := htmlPPTXResolveSlideBackgroundCSS(ctx, pres, sl, master, layout, thSlide, clrMap, slideSeenImg, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
		if bgErr != nil {
			return bgErr
		}
		_, _ = bodyW.WriteString(`<section class="oox-flow-slide" id="slide-`)
		_, _ = bodyW.WriteString(strconv.Itoa(slot.slideNum))
		_ = bodyW.WriteByte('"')
		if slot.hidden {
			_, _ = bodyW.WriteString(` data-hidden="true"`)
		}
		_, _ = bodyW.WriteString(slideBGStyle)
		_ = bodyW.WriteByte('>')
		if err := emitSlideElems(bodyW, sl.Elements, slot.slideIdx, slideSeenImg, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, thSlide, clrMap, master, hasSlideBG, 0); err != nil {
			return err
		}
		if opts.IncludeNotes {
			if snap == nil || !snap.pptxIncludeNotesPages {
				for part := range slot.notesParts {
					allowedPartPaths[part] = true
				}
				emitSlideNotes(sl)
			}
			emitSlideComments(sl.Comments)
		}
		if snap != nil {
			for mi, m := range snap.media {
				if emittedMedia[m.path] {
					continue
				}
				if len(emittedMediaHashes) > 0 && emittedMediaHashes[getMediaHash(mi, m.data)] {
					continue
				}
				for _, u := range m.usedBy {
					nu := normalizeOPCPartName(u)
					if slot.bodyParts[nu] || (opts.IncludeNotes && slot.notesParts[nu]) {
						emittedMedia[m.path] = true
						emittedMediaHashes[getMediaHash(mi, m.data)] = true
						feats.hasMedia = true
						htmlWriteMediaItem(bodyW, m, "", nil, l10n)
						break
					}
				}
			}
		}
		_, _ = bodyW.WriteString(`</section>`)
	}
	if !partialPages && snap != nil {
		var remainMedia []opcExtractedMedia
		for mi, m := range snap.media {
			if emittedMedia[m.path] {
				continue
			}
			if len(emittedMediaHashes) > 0 && emittedMediaHashes[getMediaHash(mi, m.data)] {
				continue
			}
			if len(allowedPartPaths) == 0 || len(m.usedBy) == 0 {
				remainMedia = append(remainMedia, m)
				continue
			}
			for _, u := range m.usedBy {
				if allowedPartPaths[normalizeOPCPartName(u)] {
					remainMedia = append(remainMedia, m)
					break
				}
			}
		}
		if len(remainMedia) > 0 {
			feats.hasMedia = true
			htmlWriteMediaSection(bodyW, remainMedia, l10n)
		}
	}
	if err := bodyW.Flush(); err != nil {
		return err
	}
	showOutline := htmlShouldShowOutline(opts, renderedSlides, len(outlines) > 0)
	feats.hasOutline = showOutline && len(outlines) > 0
	feats.embed = opts.Embed
	bw := bufio.NewWriterSize(w, 64<<10)
	htmlFlowWriteDocumentHeadWithOpts(bw, title, lang, gen, outlines, feats)
	_, _ = bw.Write(bodyBuf.Bytes())
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false, false)
	return bw.Flush()
}

// htmlFlowFontKey 返回字体目录对应的流式快照隔离缓存键
// 入参: fonts 生效字体目录
// 返回: uint64 缓存隔离键
func htmlFlowFontKey(fonts *fontCatalog) uint64 {
	if fonts == nil {
		return 0
	}
	if fonts.sharedBase != nil {
		return fonts.sharedBase.id
	}
	return fonts.id
}

// buildHTMLFlowSnapshot 按文档格式按需加载原生模型、视图页元数据与媒体资源并构建流式HTML导出文档快照
// 入参: ctx 取消上下文, rd 已打开的只读Reader, effFonts 生效字体目录
// 返回: *htmlFlowSnapshot 构建完成的流式导出快照, error 取消、关闭或读取错误
func buildHTMLFlowSnapshot(ctx context.Context, rd *Reader, effFonts *fontCatalog) (*htmlFlowSnapshot, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	docFormat := rd.Format()
	var extractedMedia []opcExtractedMedia
	loadMedia := func() error {
		if !rd.acquireRead() {
			return os.ErrClosed
		}
		defer rd.releaseRead()
		if rd.pkg == nil {
			return nil
		}
		m, merr := rd.pkg.extractMediaParts(ctx)
		if merr != nil {
			return merr
		}
		extractedMedia = m
		return nil
	}
	if err := loadMedia(); err != nil {
		return nil, err
	}
	defTitle := ""
	if props, pErr := rd.Properties(); pErr == nil {
		defTitle = strings.TrimSpace(props.Title)
	}
	snap := &htmlFlowSnapshot{
		format:       docFormat,
		defaultTitle: defTitle,
		media:        extractedMedia,
	}
	collectFlowImages := func() error {
		rawImgs, ierr := rd.ExtractImages(ctx)
		if ierr != nil {
			return ierr
		}
		flowImgs := make([]*htmlFlowImage, 0, len(rawImgs))
		for _, im := range rawImgs {
			if len(im.Data) == 0 || htmlIsThumbnailPath(im.Path) {
				continue
			}
			usedBy := make([]string, 0, len(im.UsedBy))
			for _, u := range im.UsedBy {
				if norm := normalizeOPCPartName(u); norm != "" {
					usedBy = append(usedBy, norm)
				}
			}
			flowImgs = append(flowImgs, &htmlFlowImage{
				path:        im.Path,
				format:      im.Format,
				contentType: im.ContentType,
				data:        im.Data,
				hash:        sha256.Sum256(im.Data),
				width:       im.Width,
				height:      im.Height,
				usedBy:      usedBy,
			})
		}
		snap.images = flowImgs
		return nil
	}
	switch docFormat {
	case FormatDOCX:
		doc, dErr := rd.WordContext(ctx)
		if dErr != nil {
			return nil, dErr
		}
		snap.docxDoc = doc
		if err := collectFlowImages(); err != nil {
			return nil, err
		}
		if ol, oErr := rd.Outlines(ctx); oErr == nil {
			snap.docxOutlines = ol
		}
	case FormatPPTX:
		pageInfos, err := rd.pagesInfoWithFonts(ctx, effFonts)
		if err != nil {
			return nil, err
		}
		pres, pErr := rd.PresentationContext(ctx)
		if pErr != nil {
			return nil, pErr
		}
		snap.pptxPres = pres
		for _, sl := range pres.Slides {
			if sl == nil {
				continue
			}
			if sl.Hidden {
				snap.pptxHasHiddenSlide = true
			}
			if sl.hasOrigSlideIdx {
				snap.pptxSkipHidden = true
			}
		}
		partMap, origMap := htmlBuildPPTXSlideIndexMaps(pres)
		slideBodyParts := make([]map[string]bool, len(pres.Slides))
		slideNotesParts := make([]map[string]bool, len(pres.Slides))
		pagePartBySlide := make([]string, len(pres.Slides))
		pageNotesPartBySlide := make([]string, len(pres.Slides))
		includedSlides := make(map[int]bool, len(pageInfos))
		for _, pi := range pageInfos {
			if pi.IsNotes {
				snap.pptxIncludeNotesPages = true
			}
			si := htmlResolvePPTXSlideIndex(pi, pres, partMap, origMap)
			if si >= 0 && si < len(pres.Slides) {
				includedSlides[si] = true
				if pi.SlideIndex >= 0 && pi.SlideIndex != si {
					snap.pptxSkipHidden = true
				}
				if pi.PartPath != "" && pagePartBySlide[si] == "" {
					pagePartBySlide[si] = pi.PartPath
				}
				if pi.NotesPartPath != "" && pageNotesPartBySlide[si] == "" {
					pageNotesPartBySlide[si] = pi.NotesPartPath
				}
			}
		}
		if snap.pptxHasHiddenSlide {
			for si, sl := range pres.Slides {
				if sl != nil && sl.Hidden && !includedSlides[si] {
					snap.pptxSkipHidden = true
					break
				}
			}
		}
		collectPPTXParts := func() error {
			if !rd.acquireRead() {
				return os.ErrClosed
			}
			defer rd.releaseRead()
			pkg := rd.pkg
			for si, sl := range pres.Slides {
				if err := ctx.Err(); err != nil {
					return err
				}
				sp := pagePartBySlide[si]
				if sp == "" && sl != nil {
					sp = sl.srcPartPath
				}
				np := pageNotesPartBySlide[si]
				if np == "" && sl != nil {
					np = sl.notesPartPath
				}
				slideBodyParts[si] = htmlFlowCollectOPCPartGraph(pkg, sp, false)
				slideNotesParts[si] = htmlFlowCollectOPCPartGraph(pkg, np, true)
			}
			return nil
		}
		if err := collectPPTXParts(); err != nil {
			return nil, err
		}
		if len(pageInfos) > 0 {
			for _, pi := range pageInfos {
				si := htmlResolvePPTXSlideIndex(pi, pres, partMap, origMap)
				if si < 0 || si >= len(pres.Slides) {
					continue
				}
				isHidden := pi.Hidden || (pres.Slides[si] != nil && pres.Slides[si].Hidden)
				snap.pptxSlots = append(snap.pptxSlots, htmlPPTXFlowSlot{
					slideIdx:   si,
					slideNum:   si + 1,
					isNotes:    pi.IsNotes,
					hidden:     isHidden,
					bodyParts:  slideBodyParts[si],
					notesParts: slideNotesParts[si],
				})
			}
		} else {
			for si := range pres.Slides {
				isHidden := pres.Slides[si] != nil && pres.Slides[si].Hidden
				snap.pptxSlots = append(snap.pptxSlots, htmlPPTXFlowSlot{
					slideIdx:   si,
					slideNum:   si + 1,
					isNotes:    false,
					hidden:     isHidden,
					bodyParts:  slideBodyParts[si],
					notesParts: slideNotesParts[si],
				})
			}
		}
	case FormatXLSX:
		wb, wErr := rd.WorkbookContext(ctx)
		if wErr != nil {
			return nil, wErr
		}
		snap.xlsxWB = wb
		snap.xlsxSheets = make([]htmlXLSXFlowSheet, len(wb.Sheets))
		collectXLSXParts := func() error {
			if !rd.acquireRead() {
				return os.ErrClosed
			}
			defer rd.releaseRead()
			pkg := rd.pkg
			for si, sh := range wb.Sheets {
				if err := ctx.Err(); err != nil {
					return err
				}
				if sh == nil {
					continue
				}
				snap.xlsxSheets[si] = htmlXLSXFlowSheet{
					relParts: htmlFlowCollectOPCPartGraph(pkg, sh.srcPartPath, false),
				}
			}
			return nil
		}
		if err := collectXLSXParts(); err != nil {
			return nil, err
		}
	default:
		blocks, bErr := rd.StructuredBlocks(ctx)
		if bErr != nil {
			return nil, bErr
		}
		snap.blocks = blocks
		if err := collectFlowImages(); err != nil {
			return nil, err
		}
	}
	return snap, nil
}

// htmlPreserveDecorSpaces 保留带装饰文本的首尾与连续空白防HTML折叠同时允许普通词间单空格自然折行
// 入参: s 已转义的待输出HTML文本
// 返回: string 空格保真处理后的HTML文本
func htmlPreserveDecorSpaces(s string) string {
	if s == "" || strings.IndexByte(s, ' ') < 0 {
		return s
	}
	if strings.TrimSpace(s) == "" {
		return strings.ReplaceAll(s, " ", "\u00A0")
	}
	leadEnd := 0
	for leadEnd < len(s) && s[leadEnd] == ' ' {
		leadEnd++
	}
	trailStart := len(s)
	for trailStart > leadEnd && s[trailStart-1] == ' ' {
		trailStart--
	}
	var sb strings.Builder
	sb.Grow(len(s) + 8)
	for i := 0; i < len(s); i++ {
		if s[i] != ' ' {
			sb.WriteByte(s[i])
			continue
		}
		if i < leadEnd || i >= trailStart || (i > 0 && (s[i-1] == ' ' || s[i-1] == '\n')) || (i+1 < len(s) && s[i+1] == '\n') {
			sb.WriteString("\u00A0")
		} else {
			sb.WriteByte(' ')
		}
	}
	return sb.String()
}

// beginItem 维护符合HTML5规范的多级嵌套列表栈，按ListID/样式/自定义start开闭列表并将子列表嵌套在父li内
// 入参: tag 目标列表标签("ul"或"ol"), level 0基缩进层级, styleType 可选CSS list-style-type值, listID 列表标识（0表示匿名）, start 有序列表起始编号, liStyle 可选li内联样式
func (l *htmlFlowListWriter) beginItem(tag string, level int, styleType string, listID int, start int, liStyle string) {
	if level < 0 {
		level = 0
	}
	popFrame := func() {
		top := l.frames[len(l.frames)-1]
		l.frames = l.frames[:len(l.frames)-1]
		if top.inItem {
			_, _ = l.bw.WriteString(`</li>`)
		}
		_, _ = l.bw.WriteString(`</`)
		_, _ = l.bw.WriteString(top.tag)
		_ = l.bw.WriteByte('>')
	}
	for len(l.frames) > 0 && l.frames[len(l.frames)-1].level > level {
		popFrame()
	}
	if len(l.frames) > 0 && listID > 0 && l.frames[len(l.frames)-1].listID != listID {
		for len(l.frames) > 0 && (l.frames[len(l.frames)-1].level >= level || (l.frames[len(l.frames)-1].listID > 0 && l.frames[len(l.frames)-1].listID != listID)) {
			popFrame()
		}
	}
	if len(l.frames) > 0 {
		top := &l.frames[len(l.frames)-1]
		if top.level == level {
			if top.tag == tag && top.style == styleType && top.listID == listID {
				if top.inItem {
					_, _ = l.bw.WriteString(`</li>`)
				}
				top.inItem = true
				l.tag = tag
				_, _ = l.bw.WriteString(`<li`)
				if liStyle != "" {
					_, _ = l.bw.WriteString(` style="`)
					_, _ = l.bw.WriteString(liStyle)
					_ = l.bw.WriteByte('"')
				}
				_ = l.bw.WriteByte('>')
				return
			}
			popFrame()
		}
	}
	if len(l.frames) > 0 {
		parent := &l.frames[len(l.frames)-1]
		if !parent.inItem {
			_, _ = l.bw.WriteString(`<li>`)
			parent.inItem = true
		}
	}
	_ = l.bw.WriteByte('<')
	_, _ = l.bw.WriteString(tag)
	if tag == "ol" && start > 0 && start != 1 {
		_, _ = l.bw.WriteString(` start="`)
		_, _ = l.bw.WriteString(strconv.Itoa(start))
		_ = l.bw.WriteByte('"')
	}
	if styleType != "" {
		_, _ = l.bw.WriteString(` style="list-style-type:`)
		_, _ = l.bw.WriteString(styleType)
		_ = l.bw.WriteByte('"')
	}
	_ = l.bw.WriteByte('>')
	l.frames = append(l.frames, htmlFlowListFrame{tag: tag, level: level, style: styleType, listID: listID, inItem: true})
	l.tag = tag
	_, _ = l.bw.WriteString(`<li`)
	if liStyle != "" {
		_, _ = l.bw.WriteString(` style="`)
		_, _ = l.bw.WriteString(liStyle)
		_ = l.bw.WriteByte('"')
	}
	_ = l.bw.WriteByte('>')
}

// close 闭合当前全部尚未关闭的列表项与多级流式HTML列表标签
func (l *htmlFlowListWriter) close() {
	for len(l.frames) > 0 {
		top := l.frames[len(l.frames)-1]
		l.frames = l.frames[:len(l.frames)-1]
		if top.inItem {
			_, _ = l.bw.WriteString(`</li>`)
		}
		_, _ = l.bw.WriteString(`</`)
		_, _ = l.bw.WriteString(top.tag)
		_ = l.bw.WriteByte('>')
	}
	l.tag = ""
}

// get 按字体目录键查询已缓存的流式导出文档快照
// 入参: fontID 字体目录唯一标识
// 返回: *htmlFlowSnapshot 命中快照指针，未命中返回nil
func (c *htmlFlowSnapshotCache) get(fontID uint64) *htmlFlowSnapshot {
	if c == nil {
		return nil
	}
	c.mu.Lock()
	snap := c.byFont[fontID]
	c.mu.Unlock()
	return snap
}

// putIfAbsent 按字体目录键并发安全地写入流式导出文档快照（带容量上限防无限增长）
// 入参: fontID 字体目录唯一标识, snap 待写入快照
// 返回: *htmlFlowSnapshot 最终生效快照指针
func (c *htmlFlowSnapshotCache) putIfAbsent(fontID uint64, snap *htmlFlowSnapshot) *htmlFlowSnapshot {
	if c == nil || snap == nil {
		return snap
	}
	c.mu.Lock()
	if c.byFont == nil {
		c.byFont = make(map[uint64]*htmlFlowSnapshot, 2)
	}
	if prev, ok := c.byFont[fontID]; ok && prev != nil {
		c.mu.Unlock()
		return prev
	}
	if len(c.byFont) >= 8 {
		clear(c.byFont)
	}
	c.byFont[fontID] = snap
	c.mu.Unlock()
	return snap
}

// clear 清空全部字体键下的流式导出文档快照缓存
func (c *htmlFlowSnapshotCache) clear() {
	if c == nil {
		return
	}
	c.mu.Lock()
	c.byFont = nil
	c.mu.Unlock()
}

// ensureFlowSnapshot 按字体目录键为指定Reader惰性构建并缓存隔离的流式导出文档快照
// 入参: ctx 取消上下文, rd 已打开的只读Reader, effFonts 生效字体目录
// 返回: *htmlFlowSnapshot 可复用的流式文档快照, error 关闭、取消或读取错误
func (r *Renderer) ensureFlowSnapshot(ctx context.Context, rd *Reader, effFonts *fontCatalog) (*htmlFlowSnapshot, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	fontKey := htmlFlowFontKey(effFonts)
	r.mu.Lock()
	fc := r.flowCache
	r.mu.Unlock()
	if fc != nil {
		if snap := fc.get(fontKey); snap != nil {
			return snap, nil
		}
	}
	snap, err := buildHTMLFlowSnapshot(ctx, rd, effFonts)
	if err != nil {
		return nil, err
	}
	if fc != nil {
		return fc.putIfAbsent(fontKey, snap), nil
	}
	return snap, nil
}

// ensureDOCXBlockPageMap 按PageScene排版文本与图像为DOCX构建并缓存只读不可变分页映射快照
// 入参: ctx 取消上下文, rd 已打开的只读Reader, snap 流式导出文档快照, totalPages 文档总页数, effFonts 生效字体目录
// 返回: *htmlDOCXPageMap 只读不可变分页映射快照, error 取消或加载场景错误
func (r *Renderer) ensureDOCXBlockPageMap(ctx context.Context, rd *Reader, snap *htmlFlowSnapshot, totalPages int, effFonts *fontCatalog) (*htmlDOCXPageMap, error) {
	snap.docxPageMu.Lock()
	if snap.docxPageMap != nil {
		pm := snap.docxPageMap
		snap.docxPageMu.Unlock()
		return pm, nil
	}
	snap.docxPageMu.Unlock()
	pageNorms := make([]string, totalPages)
	pageCompacts := make([]string, totalPages)
	pageFallback := make([]string, totalPages)
	pageImgHashes := make([]map[[32]byte]bool, totalPages)
	for p := 0; p < totalPages; p++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		sc, _, _, serr := r.loadPageSceneWithGen(ctx, rd, p, effFonts)
		if serr != nil {
			return nil, serr
		}
		hashes := make(map[[32]byte]bool)
		if sc != nil {
			if pt := sc.ExtractPageText(); pt != nil {
				pageFallback[p] = pt.Text
				pageNorms[p] = htmlFlowNormText(pt.Text)
				pageCompacts[p] = htmlFlowCompactText(pageNorms[p])
			}
			for _, el := range sc.Elements {
				if el.Kind != SceneElementImage || el.Image == nil || len(el.Image.Data) == 0 {
					continue
				}
				hashes[sha256.Sum256(el.Image.Data)] = true
			}
		}
		pageImgHashes[p] = hashes
	}
	built := &htmlDOCXPageMap{
		pageNorms:     pageNorms,
		pageCompacts:  pageCompacts,
		pageFallback:  pageFallback,
		pageImgHashes: pageImgHashes,
	}
	snap.docxPageMu.Lock()
	if snap.docxPageMap == nil {
		snap.docxPageMap = built
	}
	pm := snap.docxPageMap
	snap.docxPageMu.Unlock()
	return pm, nil
}

// ensureXLSXPageSheetMap 按需为选页流式导出构建并缓存XLSX打印页到工作表索引的映射
// 入参: ctx 取消上下文, rd 已打开的只读Reader, snap 流式导出快照, effFonts 生效字体目录
// 返回: error 取消或加载分页信息错误
func (r *Renderer) ensureXLSXPageSheetMap(ctx context.Context, rd *Reader, snap *htmlFlowSnapshot, effFonts *fontCatalog) error {
	snap.xlsxPageMu.Lock()
	if snap.xlsxPageReady {
		snap.xlsxPageMu.Unlock()
		return nil
	}
	snap.xlsxPageMu.Unlock()
	pageInfos, err := rd.pagesInfoWithFonts(ctx, effFonts)
	if err != nil {
		return err
	}
	pageSheetIdx := make([]int, len(pageInfos))
	for i, pi := range pageInfos {
		pageSheetIdx[i] = pi.SheetIndex
	}
	snap.xlsxPageMu.Lock()
	if !snap.xlsxPageReady {
		snap.xlsxPageSheetIdx = pageSheetIdx
		snap.xlsxPageReady = true
	}
	snap.xlsxPageMu.Unlock()
	return nil
}

// renderReaderFlowHTML 基于可复用流式快照与原生文档模型将DOCX/XLSX/PPTX文档（全页或选页）高保真导出为响应式流式语义单文件HTML5
// 入参: ctx 取消上下文, rd 已打开的只读Reader, w 目标HTML输出流, opts HTML导出选项, effFonts 生效字体目录, pngEnc 安全快照PNG编码器, imgCache 图像缓存
// 返回: error 关闭、参数、取消或写入错误
func (r *Renderer) renderReaderFlowHTML(ctx context.Context, rd *Reader, w io.Writer, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, opts.SVGOptions.Warning)
	docFormat := rd.Format()
	skipXLSXPagination := docFormat == FormatXLSX && len(opts.Pages) == 0
	totalPages := 0
	if !skipXLSXPagination {
		if !rd.acquireRead() {
			return os.ErrClosed
		}
		if rd.provider == nil {
			rd.releaseRead()
			return os.ErrClosed
		}
		var pErr error
		totalPages, pErr = rd.provider.pageCount(ctx, effFonts)
		if pErr == nil {
			switch prov := rd.provider.(type) {
			case *pptxProvider:
				prov.pptxEnsureEmbeddedFonts(effFonts)
			case *docxProvider:
				prov.ensureFontsRegistered(effFonts)
			}
		}
		rd.releaseRead()
		if pErr != nil {
			return pErr
		}
	} else {
		if !rd.acquireRead() {
			return os.ErrClosed
		}
		hasProv := rd.provider != nil
		rd.releaseRead()
		if !hasProv {
			return os.ErrClosed
		}
	}
	selected := htmlSelectIndices(totalPages, opts.Pages)
	if len(selected) == 0 && totalPages > 0 && len(opts.Pages) > 0 {
		return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
	}
	snap, err := r.ensureFlowSnapshot(ctx, rd, effFonts)
	if err != nil {
		return err
	}
	lang := htmlEffectiveLang(opts)
	l10n := htmlStringsForLang(lang)
	gen := strings.TrimSpace(opts.Generator)
	if gen == "" {
		gen = htmlDefaultGenerator
	}
	title := strings.TrimSpace(opts.Title)
	if title == "" {
		title = snap.defaultTitle
	}
	if title == "" {
		if snap.format == FormatPPTX {
			title = l10n.presTitle
		} else {
			title = l10n.docTitle
		}
	}
	selectedPageSet := make(map[int]bool, len(selected))
	for _, p := range selected {
		selectedPageSet[p] = true
	}
	partialPages := len(opts.Pages) > 0 && (totalPages <= 0 || len(selectedPageSet) < totalPages)
	if snap.format == FormatDOCX && snap.docxDoc != nil {
		var pageMap *htmlDOCXPageMap
		if (partialPages || totalPages > 1) && totalPages > 0 {
			pm, perr := r.ensureDOCXBlockPageMap(ctx, rd, snap, totalPages, effFonts)
			if perr != nil {
				return perr
			}
			pageMap = pm
		}
		return htmlWriteDOCXFlowCore(ctx, snap.docxDoc, snap, pageMap, selected, partialPages, totalPages, title, lang, gen, opts, effFonts, pngEnc, imgCache, w)
	}
	if snap.format == FormatXLSX && snap.xlsxWB != nil {
		if partialPages {
			if merr := r.ensureXLSXPageSheetMap(ctx, rd, snap, effFonts); merr != nil {
				return merr
			}
		}
		return htmlWriteXLSXFlowCore(ctx, snap.xlsxWB, snap, selected, partialPages, title, lang, gen, opts, effFonts, pngEnc, imgCache, w)
	}
	if snap.format == FormatPPTX && snap.pptxPres != nil {
		return htmlWritePPTXFlowCore(ctx, snap.pptxPres, snap, selected, partialPages, title, lang, gen, opts, effFonts, pngEnc, imgCache, w)
	}
	var outlines []htmlFlowOutlineNode
	var bodyBuf bytes.Buffer
	bodyW := bufio.NewWriter(&bodyBuf)
	headingSeq := 0
	listW := htmlFlowListWriter{bw: bodyW}
	feats := htmlFlowFeatures{embeddedFonts: effFonts}
	for _, blk := range snap.blocks {
		if err := ctx.Err(); err != nil {
			return err
		}
		if blk.Hidden {
			continue
		}
		if (blk.Type == "notes" || blk.Type == "comment") && !opts.IncludeNotes {
			continue
		}
		switch blk.Type {
		case "table":
			feats.hasTable = true
		case "math":
			feats.hasMath = true
		case "notes", "comment", "footnote", "endnote":
			feats.hasNotes = true
		case "header", "footer":
			feats.hasHeaderFooter = true
		}
		htmlFlowWriteBlock(bodyW, &listW, blk, &headingSeq, &outlines)
	}
	listW.close()
	seenImg := make(map[[32]byte]bool, len(snap.images))
	for _, im := range snap.images {
		if err := ctx.Err(); err != nil {
			return err
		}
		if htmlIsThumbnailPath(im.path) || seenImg[im.hash] {
			continue
		}
		seenImg[im.hash] = true
		mime, payload, ierr := htmlFlowResolveBrowserImageWithDPI(ctx, im, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
		if ierr != nil {
			return ierr
		}
		htmlFlowWriteFigure(bodyW, mime, payload, "")
	}
	if len(snap.media) > 0 {
		feats.hasMedia = true
		htmlWriteMediaSection(bodyW, snap.media, l10n)
	}
	if err := bodyW.Flush(); err != nil {
		return err
	}
	showOutline := htmlShouldShowOutline(opts, totalPages, len(outlines) > 0)
	feats.hasOutline = showOutline && len(outlines) > 0
	feats.embed = opts.Embed
	bw := bufio.NewWriterSize(w, 64<<10)
	htmlFlowWriteDocumentHeadWithOpts(bw, title, lang, gen, outlines, feats)
	_, _ = bw.Write(bodyBuf.Bytes())
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false, false)
	return bw.Flush()
}

// viewPageSceneForHTML 以零拷贝只读视图方式向HTML导出提供单页PageScene并在回调期间持有Reader读锁防并发Close
// 入参: ctx 取消上下文, rd 可选底层Reader, index 0基页码, effFonts 生效字体目录, fn 只读页面场景处理回调
// 返回: error 关闭、越界、取消、构建或回调错误
func (r *Renderer) viewPageSceneForHTML(ctx context.Context, rd *Reader, index int, effFonts *fontCatalog, fn func(*PageScene) error) error {
	if rd != nil {
		if !rd.acquireRead() {
			return os.ErrClosed
		}
		defer rd.releaseRead()
		if rd.provider == nil {
			return os.ErrClosed
		}
		var sc *PageScene
		var serr error
		if effFonts == rd.fonts {
			sc, serr = rd.getOrBuildPageScene(ctx, index)
		} else {
			sc, serr = rd.provider.pageScene(ctx, index, effFonts)
		}
		if serr != nil {
			return serr
		}
		return fn(sc)
	}
	sc, serr := r.sceneAt(index)
	if serr != nil {
		return serr
	}
	return fn(sc)
}

// ExportHTML 将Renderer当前绑定的Reader或内存场景批量导出为固定版式、PPTX动态交互或响应式流式语义单文件HTML5
// 入参: ctx 取消上下文, w 目标HTML输出流, opts HTML导出选项
// 返回: error 关闭、参数、取消或写入错误
func (r *Renderer) ExportHTML(ctx context.Context, w io.Writer, opts HTMLOptions) error {
	if r == nil || w == nil {
		return fmt.Errorf("%w: invalid renderer HTML arguments", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, opts.SVGOptions.Warning)
	rd, total, baseFonts, imgCache, pngEnc, err := r.stateWithEncoder()
	if err != nil {
		return err
	}
	effFonts, warn, err := r.fontsForSVG(opts.SVGOptions, baseFonts)
	if err != nil {
		return err
	}
	if opts.Mode == HTMLModeFlow && rd != nil {
		return r.renderReaderFlowHTML(ctx, rd, w, opts, effFonts, pngEnc, imgCache)
	}
	var pageInfos []PageInfo
	if rd != nil {
		pageInfos, err = rd.pagesInfoWithFonts(ctx, effFonts)
		if err != nil {
			return err
		}
		total = len(pageInfos)
	}
	selected := htmlSelectIndices(total, opts.Pages)
	if len(selected) == 0 && total > 0 && len(opts.Pages) > 0 {
		return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
	}
	partialPages := len(opts.Pages) > 0 && (total <= 0 || len(selected) < total)
	var outlines []OutlineItem
	var meta []HTMLSlideMeta
	var extractedMedia []opcExtractedMedia
	effOpts := opts
	var pageRemap map[int]int
	if len(opts.Pages) > 0 {
		pageRemap = htmlBuildPageRemap(selected)
	}
	lang := htmlEffectiveLang(effOpts)
	l10n := htmlStringsForLang(lang)
	if rd != nil {
		if effOpts.Title == "" {
			if props, perr := rd.Properties(); perr == nil && props.Title != "" {
				effOpts.Title = props.Title
			}
		}
		if htmlIncludeOutline(effOpts) {
			if ol, oerr := rd.Outlines(ctx); oerr == nil {
				if len(opts.Pages) > 0 {
					outlines = htmlRemapOutlinesForSelected(ol, selected)
				} else {
					outlines = ol
				}
			}
		}
		loadMedia := func() error {
			if !rd.acquireRead() {
				return os.ErrClosed
			}
			defer rd.releaseRead()
			if rd.pkg == nil {
				return nil
			}
			m, merr := rd.pkg.extractMediaParts(ctx)
			if merr != nil {
				return merr
			}
			if len(m) == 0 {
				return nil
			}
			docFmt := rd.Format()
			if docFmt == FormatDOCX {
				if !partialPages {
					extractedMedia = m
				}
				return nil
			}
			if docFmt == FormatPPTX || docFmt == FormatXLSX {
				allowedParts := make(map[string]bool)
				for _, idx := range selected {
					if idx < 0 || idx >= len(pageInfos) {
						continue
					}
					pi := pageInfos[idx]
					if pi.IsNotes {
						for part := range htmlFlowCollectOPCPartGraph(rd.pkg, pi.NotesPartPath, true) {
							allowedParts[part] = true
						}
					} else {
						for part := range htmlFlowCollectOPCPartGraph(rd.pkg, pi.PartPath, false) {
							allowedParts[part] = true
						}
						if docFmt == FormatPPTX && effOpts.IncludeNotes && pi.NotesPartPath != "" {
							for part := range htmlFlowCollectOPCPartGraph(rd.pkg, pi.NotesPartPath, true) {
								allowedParts[part] = true
							}
						}
					}
				}
				filtered := make([]opcExtractedMedia, 0, len(m))
				for _, item := range m {
					if len(item.usedBy) == 0 {
						if !partialPages {
							filtered = append(filtered, item)
						}
						continue
					}
					for _, u := range item.usedBy {
						if allowedParts[normalizeOPCPartName(u)] {
							filtered = append(filtered, item)
							break
						}
					}
				}
				extractedMedia = filtered
				return nil
			}
			if !partialPages {
				extractedMedia = m
			}
			return nil
		}
		if err := loadMedia(); err != nil {
			return err
		}
		if rd.Format() == FormatPPTX {
			var pres *Presentation
			if p, perr := rd.PresentationContext(ctx); perr == nil {
				pres = p
			} else if isContextCancelErr(perr, ctx) {
				return contextCancelErr(perr, ctx)
			}
			partMap, origMap := htmlBuildPPTXSlideIndexMaps(pres)
			slideMeta := make([]HTMLSlideMeta, len(selected))
			for i, idx := range selected {
				if err := ctx.Err(); err != nil {
					return err
				}
				slideIdx := idx
				isNotes := false
				if idx >= 0 && idx < len(pageInfos) {
					isNotes = pageInfos[idx].IsNotes
					slideIdx = htmlResolvePPTXSlideIndex(pageInfos[idx], pres, partMap, origMap)
				}
				var m HTMLSlideMeta
				if isNotes {
					if pres != nil && slideIdx >= 0 && slideIdx < len(pres.Slides) && pres.Slides[slideIdx] != nil && pres.Slides[slideIdx].Name != "" {
						m.Title = pres.Slides[slideIdx].Name + l10n.notesSuffix
					} else {
						dispNum := slideIdx + 1
						if dispNum <= 0 {
							dispNum = idx + 1
						}
						m.Title = fmt.Sprintf(l10n.slideNotesFmt, dispNum)
					}
					slideMeta[i] = m
					continue
				}
				if (effOpts.Mode == HTMLModeSlides || effOpts.Mode == HTMLModeAuto) && slideIdx >= 0 {
					if tl, terr := rd.SlideTimeline(ctx, slideIdx); terr == nil && tl != nil {
						m.Timeline = tl
						m.Transition = tl.Transition
						m.Title = tl.SlideName
					} else if isContextCancelErr(terr, ctx) {
						return contextCancelErr(terr, ctx)
					}
				}
				if pres != nil && slideIdx >= 0 && slideIdx < len(pres.Slides) && pres.Slides[slideIdx] != nil {
					sl := pres.Slides[slideIdx]
					if m.Title == "" {
						m.Title = sl.Name
					}
					m.Notes = htmlPPTXSlideNotesText(sl)
					m.Comments = htmlPPTXCollectSlideComments(sl.Comments)
					if m.Transition == nil {
						m.Transition = sl.Transition
					}
				}
				slideMeta[i] = m
			}
			meta = slideMeta
			if effOpts.Mode == HTMLModeAuto {
				if len(selected) > 1 || htmlMetaHasSlidesEffects(slideMeta) {
					effOpts.Mode = HTMLModeSlides
				} else {
					effOpts.Mode = HTMLModeFixed
				}
			}
		} else {
			if effOpts.Mode == HTMLModeAuto {
				effOpts.Mode = HTMLModeFixed
			}
			if effOpts.IncludeNotes && len(selected) > 0 {
				var fixedMeta []HTMLSlideMeta
				switch rd.Format() {
				case FormatDOCX:
					if doc, derr := rd.WordContext(ctx); derr == nil && doc != nil {
						fixedMeta = htmlDocxBuildFixedSlideMeta(doc, nil, selected, partialPages)
					}
				case FormatXLSX:
					fixedMeta = make([]HTMLSlideMeta, len(selected))
					if wb, werr := rd.WorkbookContext(ctx); werr == nil && wb != nil {
						sheetFirstIdx := make(map[int]int)
						for i, origP := range selected {
							if origP >= 0 && origP < len(pageInfos) {
								si := pageInfos[origP].SheetIndex
								if _, exists := sheetFirstIdx[si]; !exists {
									sheetFirstIdx[si] = i
								}
							}
						}
						for si, sh := range wb.Sheets {
							if sh == nil {
								continue
							}
							targetIdx, ok := sheetFirstIdx[si]
							if !ok {
								continue
							}
							for _, cm := range sh.Comments {
								txt := strings.TrimSpace(cm.Text)
								if txt == "" {
									continue
								}
								prefix := xlsxFormatCellRef(cm.Row, cm.Col)
								if a := strings.TrimSpace(cm.Author); a != "" {
									prefix += " (" + a + ")"
								}
								fixedMeta[targetIdx].Comments = append(fixedMeta[targetIdx].Comments, prefix+": "+txt)
							}
						}
					}
				}
				meta = fixedMeta
			}
		}
	} else if effOpts.Mode == HTMLModeAuto {
		effOpts.Mode = HTMLModeFixed
	}
	if effOpts.Mode == HTMLModeFlow {
		scenes := make([]*PageScene, 0, len(selected))
		for _, idx := range selected {
			if err := ctx.Err(); err != nil {
				return err
			}
			sc, _, _, serr := r.loadPageSceneWithGen(ctx, rd, idx, effFonts)
			if serr != nil {
				return serr
			}
			scenes = append(scenes, sc)
		}
		return htmlWriteScenesFlowCore(ctx, scenes, meta, outlines, pageRemap, w, effOpts, effFonts, pngEnc, imgCache)
	}
	return htmlWriteDocumentCoreStreamWithMedia(ctx, len(selected), func(i int, fn func(*PageScene) error) error {
		return r.viewPageSceneForHTML(ctx, rd, selected[i], effFonts, fn)
	}, meta, outlines, pageRemap, extractedMedia, w, effOpts, effFonts, warn, pngEnc, imgCache)
}

// ExportHTML 将Reader打开的DOCX/XLSX/PPTX文档导出为自包含单文件HTML5（支持固定版式、PPTX动态交互演示与响应式流式语义模式）
// 入参: ctx 取消上下文, w 目标HTML输出流, opts HTML导出选项
// 返回: error 关闭、参数、取消或导出错误
func (r *Reader) ExportHTML(ctx context.Context, w io.Writer, opts HTMLOptions) error {
	if r == nil || w == nil {
		return fmt.Errorf("%w: invalid reader HTML arguments", ErrNilArgument)
	}
	if r.isClosed() {
		return os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	ren, err := NewRenderer(r, RenderOptions{
		Fonts:     opts.SVGOptions.Fonts,
		FontCache: opts.SVGOptions.FontCache,
		Warning:   opts.SVGOptions.Warning,
	})
	if err != nil {
		return err
	}
	defer func() {
		_ = ren.Close()
	}()
	return ren.ExportHTML(ctx, w, opts)
}

// ExportHTML 将内存中的WordDocument直接导出为自包含单文件HTML5（默认HTMLModeAuto/HTMLModeFlow直出原生流式语义HTML，支持固定版式回退）
// 入参: ctx 取消上下文, w 目标HTML输出流, opts HTML导出选项
// 返回: error 参数、取消或导出错误
func (d *WordDocument) ExportHTML(ctx context.Context, w io.Writer, opts HTMLOptions) error {
	if d == nil || w == nil {
		return fmt.Errorf("%w: invalid word document HTML arguments", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, opts.SVGOptions.Warning)
	effFonts, warn, err := resolveStandaloneFontsWithCache(opts.SVGOptions.FontCache, opts.SVGOptions.Fonts, opts.SVGOptions.Warning)
	if err != nil {
		return err
	}
	if len(d.EmbeddedFonts) > 0 {
		hasValidEmb := false
		for _, ef := range d.EmbeddedFonts {
			if len(ef.Data) > 0 && ef.Family != "" {
				hasValidEmb = true
				break
			}
		}
		if hasValidEmb {
			effFonts = isolateEmbeddedFontCatalog(effFonts, warn)
			for _, ef := range d.EmbeddedFonts {
				if len(ef.Data) > 0 && ef.Family != "" {
					_ = effFonts.registerEmbedded(ef.Family, ef.Style, ef.Data, ef.GUID)
				}
			}
		}
	}
	effOpts := opts
	if effOpts.Mode == HTMLModeAuto {
		effOpts.Mode = HTMLModeFlow
	}
	lang := htmlEffectiveLang(effOpts)
	l10n := htmlStringsForLang(lang)
	gen := strings.TrimSpace(effOpts.Generator)
	if gen == "" {
		gen = htmlDefaultGenerator
	}
	title := strings.TrimSpace(effOpts.Title)
	if title == "" {
		title = strings.TrimSpace(d.Properties.Title)
	}
	if title == "" {
		title = l10n.docTitle
	}
	if effOpts.Mode != HTMLModeFlow {
		scenes, outlines, _, cmtSnap, err := d.layoutWithFullResult(ctx, effFonts, false)
		if err != nil {
			return err
		}
		selected := htmlSelectIndices(len(scenes), effOpts.Pages)
		if len(selected) == 0 && len(scenes) > 0 && len(effOpts.Pages) > 0 {
			return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
		}
		partialPages := len(effOpts.Pages) > 0 && (len(scenes) <= 0 || len(selected) < len(scenes))
		var pageRemap map[int]int
		selScenes := make([]*PageScene, 0, len(selected))
		for _, idx := range selected {
			selScenes = append(selScenes, scenes[idx])
		}
		if len(effOpts.Pages) > 0 {
			pageRemap = htmlBuildPageRemap(selected)
			outlines = htmlRemapOutlinesForSelected(outlines, selected)
		}
		var meta []HTMLSlideMeta
		if effOpts.IncludeNotes {
			meta = htmlDocxBuildFixedSlideMeta(d, cmtSnap, selected, partialPages)
		}
		effOpts.Title = title
		return htmlWriteDocumentCoreWithMedia(ctx, selScenes, meta, outlines, pageRemap, nil, w, effOpts, effFonts, warn, gfxgo.NewPNGEncoder(), newRenderImageCache())
	}
	snap := &htmlFlowSnapshot{
		format:       FormatDOCX,
		defaultTitle: strings.TrimSpace(d.Properties.Title),
		docxDoc:      d,
	}
	var pageMap *htmlDOCXPageMap
	totalPages := 0
	for _, sec := range d.Sections {
		if sec != nil {
			totalPages += 1 + htmlDocxCountBlocksExplicitBreaks(sec.Blocks, d.RevisionMode)
		}
	}
	totalPages = max(totalPages, 1)
	var selected []int
	partialPages := false
	if len(effOpts.Pages) > 0 {
		scenes, outlines, _, lerr := d.layoutWithResult(ctx, effFonts, false)
		if lerr != nil {
			return lerr
		}
		snap.docxOutlines = outlines
		totalPages = len(scenes)
		selected = htmlSelectIndices(totalPages, effOpts.Pages)
		if len(selected) == 0 && totalPages > 0 {
			return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
		}
		partialPages = totalPages <= 0 || len(selected) < totalPages
		pageNorms := make([]string, totalPages)
		pageCompacts := make([]string, totalPages)
		pageFallback := make([]string, totalPages)
		pageImgHashes := make([]map[[32]byte]bool, totalPages)
		for p, sc := range scenes {
			hashes := make(map[[32]byte]bool)
			if sc != nil {
				if pt := sc.ExtractPageText(); pt != nil {
					pageFallback[p] = pt.Text
					pageNorms[p] = htmlFlowNormText(pt.Text)
					pageCompacts[p] = htmlFlowCompactText(pageNorms[p])
				}
				for _, el := range sc.Elements {
					if el.Kind == SceneElementImage && el.Image != nil && len(el.Image.Data) > 0 {
						hashes[sha256.Sum256(el.Image.Data)] = true
					}
				}
			}
			pageImgHashes[p] = hashes
		}
		pageMap = &htmlDOCXPageMap{
			pageNorms:     pageNorms,
			pageCompacts:  pageCompacts,
			pageFallback:  pageFallback,
			pageImgHashes: pageImgHashes,
		}
	} else {
		selected = htmlSelectIndices(totalPages, nil)
	}
	return htmlWriteDOCXFlowCore(ctx, d, snap, pageMap, selected, partialPages, totalPages, title, lang, gen, effOpts, effFonts, gfxgo.NewPNGEncoder(), newRenderImageCache(), w)
}

// ExportHTML 将内存中的Workbook直接导出为自包含单文件HTML5（默认HTMLModeAuto/HTMLModeFlow直出原生流式HTML且跳过打印分页布局，支持固定版式回退）
// 入参: ctx 取消上下文, w 目标HTML输出流, opts HTML导出选项
// 返回: error 参数、取消或导出错误
func (wb *Workbook) ExportHTML(ctx context.Context, w io.Writer, opts HTMLOptions) error {
	if wb == nil || w == nil {
		return fmt.Errorf("%w: invalid workbook HTML arguments", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, opts.SVGOptions.Warning)
	effFonts, warn, err := resolveStandaloneFontsWithCache(opts.SVGOptions.FontCache, opts.SVGOptions.Fonts, opts.SVGOptions.Warning)
	if err != nil {
		return err
	}
	effOpts := opts
	if effOpts.Mode == HTMLModeAuto {
		effOpts.Mode = HTMLModeFlow
	}
	lang := htmlEffectiveLang(effOpts)
	l10n := htmlStringsForLang(lang)
	gen := strings.TrimSpace(effOpts.Generator)
	if gen == "" {
		gen = htmlDefaultGenerator
	}
	title := strings.TrimSpace(effOpts.Title)
	if title == "" {
		title = strings.TrimSpace(wb.Properties.Title)
	}
	if title == "" {
		title = l10n.docTitle
	}
	if effOpts.Mode != HTMLModeFlow {
		scenes, sceneSheetIdx, lerr := htmlXLSXLayoutWorkbook(ctx, wb, effFonts)
		if lerr != nil {
			return lerr
		}
		selected := htmlSelectIndices(len(scenes), effOpts.Pages)
		if len(selected) == 0 && len(scenes) > 0 && len(effOpts.Pages) > 0 {
			return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
		}
		partialPages := len(effOpts.Pages) > 0 && (len(scenes) <= 0 || len(selected) < len(scenes))
		sheetFirstPage := make(map[int]int, len(wb.Sheets))
		for i, si := range sceneSheetIdx {
			if si >= 0 {
				if _, exists := sheetFirstPage[si]; !exists {
					sheetFirstPage[si] = i
				}
			}
		}
		var pageRemap map[int]int
		selScenes := make([]*PageScene, 0, len(selected))
		for _, idx := range selected {
			selScenes = append(selScenes, scenes[idx])
		}
		if len(effOpts.Pages) > 0 {
			pageRemap = htmlBuildPageRemap(selected)
		}
		var outlines []OutlineItem
		if htmlIncludeOutline(effOpts) {
			for si, sh := range wb.Sheets {
				if sh == nil {
					continue
				}
				if startPage, ok := sheetFirstPage[si]; ok {
					outlines = append(outlines, OutlineItem{
						Title: sh.Name,
						Level: 0,
						Page:  startPage,
					})
				}
			}
			if len(effOpts.Pages) > 0 && len(outlines) > 0 {
				outlines = htmlRemapOutlinesForSelected(outlines, selected)
			}
		}
		var meta []HTMLSlideMeta
		if len(selected) > 0 {
			meta = make([]HTMLSlideMeta, len(selected))
			sheetFirstSelIdx := make(map[int]int)
			for i, origP := range selected {
				si := -1
				if origP >= 0 && origP < len(sceneSheetIdx) {
					si = sceneSheetIdx[origP]
				}
				if si >= 0 && si < len(wb.Sheets) && wb.Sheets[si] != nil {
					meta[i].Title = wb.Sheets[si].Name
					if _, exists := sheetFirstSelIdx[si]; !exists {
						sheetFirstSelIdx[si] = i
					}
				}
			}
			if effOpts.IncludeNotes {
				for si, sh := range wb.Sheets {
					if sh == nil {
						continue
					}
					targetIdx, ok := sheetFirstSelIdx[si]
					if !ok {
						continue
					}
					for _, cm := range sh.Comments {
						txt := strings.TrimSpace(cm.Text)
						if txt == "" {
							continue
						}
						prefix := xlsxFormatCellRef(cm.Row, cm.Col)
						if a := strings.TrimSpace(cm.Author); a != "" {
							prefix += " (" + a + ")"
						}
						meta[targetIdx].Comments = append(meta[targetIdx].Comments, prefix+": "+txt)
					}
				}
			}
		}
		var extractedMedia []opcExtractedMedia
		if wb.srcPkg != nil {
			allMedia, merr := wb.srcPkg.extractMediaParts(ctx)
			if merr != nil {
				return merr
			}
			if len(allMedia) > 0 {
				allowedParts := make(map[string]bool)
				for _, origP := range selected {
					if origP >= 0 && origP < len(sceneSheetIdx) {
						si := sceneSheetIdx[origP]
						if si >= 0 && si < len(wb.Sheets) && wb.Sheets[si] != nil && wb.Sheets[si].srcPartPath != "" {
							for part := range htmlFlowCollectOPCPartGraph(wb.srcPkg, wb.Sheets[si].srcPartPath, false) {
								allowedParts[part] = true
							}
						}
					}
				}
				extractedMedia = htmlFilterExtractedMediaByParts(allMedia, allowedParts, partialPages)
			}
		}
		effOpts.Title = title
		return htmlWriteDocumentCoreWithMedia(ctx, selScenes, meta, outlines, pageRemap, extractedMedia, w, effOpts, effFonts, warn, gfxgo.NewPNGEncoder(), newRenderImageCache())
	}
	snap := &htmlFlowSnapshot{
		format:       FormatXLSX,
		defaultTitle: strings.TrimSpace(wb.Properties.Title),
		xlsxWB:       wb,
		xlsxSheets:   make([]htmlXLSXFlowSheet, len(wb.Sheets)),
	}
	if wb.srcPkg != nil {
		if m, merr := wb.srcPkg.extractMediaParts(ctx); merr == nil {
			snap.media = m
		} else if isContextCancelErr(merr, ctx) {
			return contextCancelErr(merr, ctx)
		}
		for si, sh := range wb.Sheets {
			if sh != nil && sh.srcPartPath != "" {
				snap.xlsxSheets[si] = htmlXLSXFlowSheet{
					relParts: htmlFlowCollectOPCPartGraph(wb.srcPkg, sh.srcPartPath, false),
				}
			}
		}
	}
	selected := htmlSelectIndices(len(wb.Sheets), effOpts.Pages)
	if len(selected) == 0 && len(wb.Sheets) > 0 && len(effOpts.Pages) > 0 {
		return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
	}
	partialPages := len(effOpts.Pages) > 0 && (len(wb.Sheets) <= 0 || len(selected) < len(wb.Sheets))
	return htmlWriteXLSXFlowCore(ctx, wb, snap, selected, partialPages, title, lang, gen, effOpts, effFonts, gfxgo.NewPNGEncoder(), newRenderImageCache(), w)
}

// ExportHTML 将内存中的Presentation直接导出为自包含单文件HTML5（默认HTMLModeAuto/HTMLModeFlow直出原生流式语义HTML，支持固定版式与交互演示模式）
// 入参: ctx 取消上下文, w 目标HTML输出流, opts HTML导出选项
// 返回: error 参数、取消或导出错误
func (p *Presentation) ExportHTML(ctx context.Context, w io.Writer, opts HTMLOptions) error {
	if p == nil || w == nil {
		return fmt.Errorf("%w: invalid presentation HTML arguments", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	ctx = htmlWithRenderLimits(ctx, opts.SVGOptions.Limits)
	ctx = htmlWithWarning(ctx, opts.SVGOptions.Warning)
	effFonts, warn, err := resolveStandaloneFontsWithCache(opts.SVGOptions.FontCache, opts.SVGOptions.Fonts, opts.SVGOptions.Warning)
	if err != nil {
		return err
	}
	if len(p.EmbeddedFonts) > 0 {
		hasValidEmb := false
		for _, ef := range p.EmbeddedFonts {
			if len(ef.Data) > 0 && ef.Family != "" {
				hasValidEmb = true
				break
			}
		}
		if hasValidEmb {
			effFonts = isolateEmbeddedFontCatalog(effFonts, warn)
			for _, ef := range p.EmbeddedFonts {
				if len(ef.Data) > 0 && ef.Family != "" {
					_ = effFonts.registerEmbedded(ef.Family, ef.Style, ef.Data, "")
				}
			}
		}
	}
	effOpts := opts
	if effOpts.Mode == HTMLModeAuto {
		effOpts.Mode = HTMLModeFlow
	}
	lang := htmlEffectiveLang(effOpts)
	l10n := htmlStringsForLang(lang)
	gen := strings.TrimSpace(effOpts.Generator)
	if gen == "" {
		gen = htmlDefaultGenerator
	}
	title := strings.TrimSpace(effOpts.Title)
	if title == "" {
		title = strings.TrimSpace(p.Properties.Title)
	}
	if title == "" {
		title = l10n.presTitle
	}
	if effOpts.Mode != HTMLModeFlow {
		var rOpts []ReaderOption
		if effOpts.SVGOptions.FontCache != nil {
			rOpts = append(rOpts, WithFontCache(effOpts.SVGOptions.FontCache))
		} else if effOpts.SVGOptions.Fonts != nil {
			rOpts = append(rOpts, WithFonts(*effOpts.SVGOptions.Fonts))
		}
		if effOpts.SVGOptions.Warning != nil {
			rOpts = append(rOpts, WithWarning(effOpts.SVGOptions.Warning))
		}
		scenes, lerr := p.Layout(ctx, rOpts...)
		if lerr != nil {
			return lerr
		}
		selected := htmlSelectIndices(len(scenes), effOpts.Pages)
		if len(selected) == 0 && len(scenes) > 0 && len(effOpts.Pages) > 0 {
			return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
		}
		partialPages := len(effOpts.Pages) > 0 && (len(scenes) <= 0 || len(selected) < len(scenes))
		var pageRemap map[int]int
		selScenes := make([]*PageScene, 0, len(selected))
		meta := make([]HTMLSlideMeta, 0, len(selected))
		for _, idx := range selected {
			if err := ctx.Err(); err != nil {
				return err
			}
			selScenes = append(selScenes, scenes[idx])
			var sm HTMLSlideMeta
			if idx >= 0 && idx < len(p.Slides) && p.Slides[idx] != nil {
				sl := p.Slides[idx]
				if effOpts.Mode == HTMLModeSlides {
					if tl, terr := p.SlideTimeline(ctx, idx); terr == nil && tl != nil {
						sm.Timeline = tl
						sm.Transition = tl.Transition
						sm.Title = tl.SlideName
					} else if isContextCancelErr(terr, ctx) {
						return contextCancelErr(terr, ctx)
					}
				}
				if sm.Title == "" {
					sm.Title = htmlPPTXExtractDirectSlideTitle(sl, idx)
				}
				if sm.Transition == nil {
					sm.Transition = sl.Transition
				}
				if effOpts.IncludeNotes {
					sm.Notes = htmlPPTXSlideNotesText(sl)
					sm.Comments = htmlPPTXCollectSlideComments(sl.Comments)
				}
			}
			meta = append(meta, sm)
		}
		if len(effOpts.Pages) > 0 {
			pageRemap = htmlBuildPageRemap(selected)
		}
		var outlines []OutlineItem
		if htmlIncludeOutline(effOpts) {
			outlines = htmlPPTXBuildDirectOutlines(p, len(scenes))
			if len(effOpts.Pages) > 0 && len(outlines) > 0 {
				outlines = htmlRemapOutlinesForSelected(outlines, selected)
			}
		}
		var extractedMedia []opcExtractedMedia
		seenMediaHashes := make(map[[32]byte]bool)
		if p.srcPkg != nil {
			allMedia, merr := p.srcPkg.extractMediaParts(ctx)
			if merr != nil {
				return merr
			}
			if len(allMedia) > 0 {
				allowedParts := make(map[string]bool)
				for _, idx := range selected {
					if idx >= 0 && idx < len(p.Slides) && p.Slides[idx] != nil {
						sl := p.Slides[idx]
						if sl.srcPartPath != "" {
							for part := range htmlFlowCollectOPCPartGraph(p.srcPkg, sl.srcPartPath, false) {
								allowedParts[part] = true
							}
						}
						if effOpts.IncludeNotes && sl.notesPartPath != "" {
							for part := range htmlFlowCollectOPCPartGraph(p.srcPkg, sl.notesPartPath, true) {
								allowedParts[part] = true
							}
						}
					}
				}
				extractedMedia = htmlFilterExtractedMediaByParts(allMedia, allowedParts, partialPages)
				for _, item := range extractedMedia {
					if len(item.data) > 0 {
						seenMediaHashes[sha256.Sum256(item.data)] = true
					}
				}
			}
		}
		for _, idx := range selected {
			if idx >= 0 && idx < len(p.Slides) && p.Slides[idx] != nil {
				htmlPPTXCollectInlineDirectMedia(p.Slides[idx].Elements, seenMediaHashes, &extractedMedia)
			}
		}
		effOpts.Title = title
		return htmlWriteDocumentCoreWithMedia(ctx, selScenes, meta, outlines, pageRemap, extractedMedia, w, effOpts, effFonts, warn, gfxgo.NewPNGEncoder(), newRenderImageCache())
	}
	slots := make([]htmlPPTXFlowSlot, len(p.Slides))
	for si, sl := range p.Slides {
		var bodyParts, notesParts map[string]bool
		isHidden := false
		if sl != nil {
			isHidden = sl.Hidden
			if p.srcPkg != nil {
				if sl.srcPartPath != "" {
					bodyParts = htmlFlowCollectOPCPartGraph(p.srcPkg, sl.srcPartPath, false)
				}
				if sl.notesPartPath != "" {
					notesParts = htmlFlowCollectOPCPartGraph(p.srcPkg, sl.notesPartPath, true)
				}
			}
		}
		slots[si] = htmlPPTXFlowSlot{
			slideIdx:   si,
			slideNum:   si + 1,
			hidden:     isHidden,
			bodyParts:  bodyParts,
			notesParts: notesParts,
		}
	}
	snap := &htmlFlowSnapshot{
		format:       FormatPPTX,
		defaultTitle: strings.TrimSpace(p.Properties.Title),
		pptxPres:     p,
		pptxSlots:    slots,
	}
	if p.srcPkg != nil {
		if m, merr := p.srcPkg.extractMediaParts(ctx); merr == nil {
			snap.media = m
		} else if isContextCancelErr(merr, ctx) {
			return contextCancelErr(merr, ctx)
		}
	}
	selected := htmlSelectIndices(len(slots), effOpts.Pages)
	if len(selected) == 0 && len(slots) > 0 && len(effOpts.Pages) > 0 {
		return fmt.Errorf("%w: no valid page indices selected", ErrOutOfRange)
	}
	partialPages := len(effOpts.Pages) > 0 && (len(slots) <= 0 || len(selected) < len(slots))
	return htmlWritePPTXFlowCore(ctx, p, snap, selected, partialPages, title, lang, gen, effOpts, effFonts, gfxgo.NewPNGEncoder(), newRenderImageCache(), w)
}
