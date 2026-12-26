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
	"encoding/base64"
	"encoding/binary"
	"encoding/json"
	"fmt"
	"html"
	"io"
	"math"
	"os"
	"path"
	"sort"
	"strconv"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// 原生HTML导出模式枚举与默认生成器标识常量
const (
	// HTMLModeAuto 根据源文档自动选择最佳HTML模式（多页PPTX或含动画/切换效果的PPTX选演示模式，单页静态文档选洁净固定版式）
	HTMLModeAuto HTMLMode = iota
	// HTMLModeFixed 表示固定版式自包含单文件HTML5导出（支持命名@page异形页精准打印、公共defs去重与按需大纲侧栏）
	HTMLModeFixed
	// HTMLModeFlow 表示响应式流式语义单文件HTML5导出（保留标题、嵌套列表、富表格、二维公式、超链接、脚注批注、矢量图形与媒体）
	HTMLModeFlow
	// HTMLModeSlides 表示PPTX动态交互演示幻灯片HTML5导出（含CSS关键帧动画、Morph过渡、键盘步进、自动换片与演讲者备注批注）
	HTMLModeSlides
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
}

// htmlNamedPageSize 保存按页面尺寸去重后的CSS命名@page规则参数
type htmlNamedPageSize struct {
	name   string
	width  float64
	height float64
}

// htmlRenderedPage 保存单页编译完成后的SVG体、尺寸、命名页样式名、标题与备注批注元数据
type htmlRenderedPage struct {
	width         float64
	height        float64
	pageSizeClass string
	svgHTML       string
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
	hasMedia        bool
	hasHeaderFooter bool
	hasPageBreak    bool
	hasVector       bool
	hasFormControl  bool
	isPureSheet     bool
	embed           bool
	sheetCount      int
	bgColor         string
	extraPageCSS    string
	fontFaceCSS     string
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

// htmlSafeCSSDataURI 按安全图像MIME白名单构造可供CSS background-image使用的纯净data URI
// 入参: mime 图像MIME类型, data 图像字节切片
// 返回: string 安全data URI，非法或空数据时返回空串
func htmlSafeCSSDataURI(mime string, data []byte) string {
	safeMIME := htmlFlowSanitizeImageMIME(mime)
	if safeMIME == "" || len(data) == 0 {
		return ""
	}
	return "data:" + safeMIME + ";base64," + base64.StdEncoding.EncodeToString(data)
}

// htmlBuildEmbeddedFontFaceCSS 提取字体目录中全部文档内嵌去混淆SFNT字体并生成去重@font-face CSS规则
// 入参: fonts 生效字体目录
// 返回: string 生成的@font-face CSS文本
func htmlBuildEmbeddedFontFaceCSS(fonts *fontCatalog) string {
	if fonts == nil {
		return ""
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
		return ""
	}
	type faceKey struct {
		family string
		weight int
		italic bool
		sum    [32]byte
	}
	seen := make(map[faceKey]bool, len(entries))
	var sb strings.Builder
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
		sb.WriteString(`@font-face{font-family:"`)
		sb.WriteString(safeFam)
		sb.WriteString(`";font-weight:`)
		sb.WriteString(strconv.Itoa(weight))
		sb.WriteString(`;font-style:`)
		sb.WriteString(styleStr)
		sb.WriteString(`;font-display:swap;src:url(data:`)
		sb.WriteString(mime)
		sb.WriteString(`;base64,`)
		sb.WriteString(base64.StdEncoding.EncodeToString(raw))
		sb.WriteString(`) format("`)
		sb.WriteString(fmtStr)
		sb.WriteString(`")}`)
	}
	return sb.String()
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
		_, _ = bw.WriteString(base64.StdEncoding.EncodeToString(item.data))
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
			_, _ = bw.WriteString(base64.StdEncoding.EncodeToString(posterData))
			_ = bw.WriteByte('"')
		}
		_, _ = bw.WriteString(` src="data:`)
		_, _ = bw.WriteString(safeMIME)
		_, _ = bw.WriteString(`;base64,`)
		_, _ = bw.WriteString(base64.StdEncoding.EncodeToString(item.data))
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
	_, _ = bw.WriteString(base64.StdEncoding.EncodeToString(item.data))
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

// htmlCleanAltText 清洗图像替代文本，严格过滤内部OPC部件路径且不伪造假占位文本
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
	s := strconv.FormatFloat(v, 'f', 2, 64)
	s = strings.TrimRight(s, "0")
	return strings.TrimRight(s, ".")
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

// htmlRenderPageSVGFragmentWithRemap 使用共享defs去重池与可选选页链接重映射表将单页PageScene渲染为内联SVG字符串并杜绝双层重复超链接
// 入参: ctx 取消上下文, page 页面场景, pageSeq 页面顺序编号, pageRemap 可选原始页码到新页码重映射表, opts HTML导出选项, fonts 字体目录, warn 诊断回调, enc PNG编码器, imgCache 图像缓存, sharedPool 跨页共享defs池
// 返回: string 内联SVG字符串, error 渲染错误
func htmlRenderPageSVGFragmentWithRemap(ctx context.Context, page *PageScene, pageSeq int, pageRemap map[int]int, opts HTMLOptions, fonts *fontCatalog, warn WarningFunc, enc *gfxgo.PNGEncoder, imgCache *renderImageCache, sharedPool *svgSharedResourcePool) (string, error) {
	if page == nil {
		return "", ErrNilArgument
	}
	if !isFiniteFloat(page.Width) || !isFiniteFloat(page.Height) || page.Width <= 0 || page.Height <= 0 {
		return "", fmt.Errorf("%w: invalid page dimensions", ErrInvalidArgument)
	}
	prec := defaultSVGPrecision
	if opts.SVGOptions.Precision != nil {
		if *opts.SVGOptions.Precision < 0 || *opts.SVGOptions.Precision > 12 {
			return "", fmt.Errorf("%w: invalid SVG precision %d", ErrInvalidArgument, *opts.SVGOptions.Precision)
		}
		prec = *opts.SVGOptions.Precision
	}
	sw := &svgSceneWriter{
		ctx:             ctx,
		prec:            prec,
		opts:            opts.SVGOptions,
		fonts:           fonts,
		imgCache:        imgCache,
		pngEnc:          enc,
		fallbackDPI:     opts.SVGOptions.FallbackDPI,
		warning:         warn,
		idPrefix:        "p" + strconv.Itoa(pageSeq) + "_",
		sharedPool:      sharedPool,
		emitAnchors:     opts.Mode == HTMLModeSlides,
		skipTextLinks:   opts.SVGOptions.TextAsPath,
		htmlTargetBlank: true,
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
	if err := sw.writeElements(ctx, page.Elements); err != nil {
		return "", err
	}
	if sw.ctxErr != nil {
		return "", sw.ctxErr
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
		if lk.URI == "" && lk.TargetPage >= 0 {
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
	var out bytes.Buffer
	out.WriteString(`<svg class="oox-svg" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 `)
	sw.writeNum(&out, page.Width)
	out.WriteByte(' ')
	sw.writeNum(&out, page.Height)
	out.WriteString(`" width="`)
	sw.writeNum(&out, page.Width)
	out.WriteString(`pt" height="`)
	sw.writeNum(&out, page.Height)
	out.WriteString(`pt">`)
	if sw.defs.Len() > 0 {
		out.WriteString(`<defs>`)
		out.Write(sw.defs.Bytes())
		out.WriteString(`</defs>`)
	}
	out.Write(sw.body.Bytes())
	out.WriteString(`</svg>`)
	return out.String(), nil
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
		scaleX := t.CharScaleX
		if !isFiniteFloat(scaleX) || scaleX <= 0 {
			scaleX = 1.0
		}
		if t.Vertical && t.Kumimoji {
			rawSpan := t.Width
			if rawSpan <= 0 {
				rawSpan = size * float64(utf8.RuneCountInString(t.Text)) * 0.6
			}
			if rawSpan*scaleX > size {
				scaleX = size / rawSpan
			}
		}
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
	b := bounds
	if b.Empty() {
		b = estimateElementsBounds(elems, fonts)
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
	estB := estimateElementsBounds(elems, fonts)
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
		elems = renderChartXMLWithStylesToSceneElements(xmlBytes, stXML, csXML, th, nil, fonts, bounds, nil, nil)
	}
	if len(elems) == 0 && pkg != nil && partPath != "" {
		elems = renderChartPartToSceneElements(pkg, partPath, th, nil, fonts, bounds, nil, nil)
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

// htmlBuildWordShapeSceneElements 将WordShape及其嵌套子形状几何外观转换为SceneElement切片供流式SVG导出
// 入参: sh Word矢量形状指针, ox 偏移X, oy 偏移Y, out 目标场景元素切片指针
func htmlBuildWordShapeSceneElements(sh *WordShape, ox, oy float64, out *[]SceneElement) {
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
	if len(sh.BlipData) > 0 {
		*out = append(*out, SceneElement{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Data:         sh.BlipData,
				Format:       sh.BlipFormat,
				Bounds:       rect,
				Crop:         sh.BlipCrop,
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
				preset := sh.PresetGeom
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
	for _, ch := range sh.Children {
		if ch != nil {
			htmlBuildWordShapeSceneElements(ch, ox+ch.X, oy+ch.Y, out)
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

// htmlCompileTrackKeyframe 将单条TimelineTrack编译为标准CSS@keyframes名称与样式规则文本，取消时长/次数/缩放/旋转硬截断并补全全向画布飞入及多类独立滤镜动画
// 入参: slideIdx 幻灯片顺序索引, tr 编译后的时间轴轨道, pageW 页宽(pt), pageH 页高(pt), kfCSS CSS缓冲指针
// 返回: htmlCompiledAnim 前端控制器可直接执行的动画指令
func htmlCompileTrackKeyframe(slideIdx int, tr TimelineTrack, pageW, pageH float64, kfCSS *strings.Builder) htmlCompiledAnim {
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
		validSamples := make([]TimelineMotionSample, 0, len(tr.MotionSamples))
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
		if rt.TransDir == "" && tr.SplitDir != "" {
			rt.TransDir = strings.ToLower(strings.TrimSpace(tr.SplitDir))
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
	if err := ctx.Err(); err != nil {
		return err
	}
	if opts.Mode == HTMLModeAuto {
		if htmlMetaHasSlidesEffects(meta) {
			opts.Mode = HTMLModeSlides
		} else {
			opts.Mode = HTMLModeFixed
		}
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
	sizeReg := make(map[string]string)
	var pageSizes []htmlNamedPageSize
	rendered := make([]htmlRenderedPage, 0, len(scenes))
	var kfCSS strings.Builder
	var runtimes []htmlSlideRuntime
	hasAnyFixedNotes := false
	for i, sc := range scenes {
		if err := ctx.Err(); err != nil {
			return err
		}
		svgFrag, err := htmlRenderPageSVGFragmentWithRemap(ctx, sc, i, pageRemap, opts, fonts, warn, enc, imgCache, sharedPool)
		if err != nil {
			return err
		}
		sizeName := htmlAllocNamedPageSize(sc.Width, sc.Height, sizeReg, &pageSizes)
		var m HTMLSlideMeta
		if i < len(meta) {
			m = meta[i]
		}
		pTitle := strings.TrimSpace(m.Title)
		if pTitle == "" {
			pTitle = fmt.Sprintf(l10n.pageFmt, i+1)
		}
		if opts.IncludeNotes && (strings.TrimSpace(m.Notes) != "" || len(m.Comments) > 0) {
			hasAnyFixedNotes = true
		}
		rendered = append(rendered, htmlRenderedPage{
			width:         sc.Width,
			height:        sc.Height,
			pageSizeClass: sizeName,
			svgHTML:       svgFrag,
			title:         pTitle,
			notes:         strings.TrimSpace(m.Notes),
			comments:      m.Comments,
		})
		if opts.Mode == HTMLModeSlides {
			var prev *PageScene
			if i > 0 {
				prev = scenes[i-1]
			}
			rt := htmlCompileSlideRuntime(i, prev, sc, m, interactiveAnims, &kfCSS)
			runtimes = append(runtimes, rt)
		}
	}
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
	fontFaceCSS := htmlBuildEmbeddedFontFaceCSS(fonts)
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
	if fontFaceCSS != "" {
		_, _ = bw.WriteString(htmlSanitizeStyleBlock(fontFaceCSS))
	}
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
			_, _ = bw.WriteString(`.oox-side{position:absolute;top:0;left:0;bottom:0;width:min(240px,78vw);background:var(--pill);backdrop-filter:blur(18px);border-right:1px solid var(--pill-bd);color:var(--pill-ink);padding:8px;overflow:auto;scrollbar-width:thin;z-index:30;transform:translateX(-100%);transition:transform .2s ease;display:flex;flex-direction:column;gap:2px}.oox-side.open{transform:translateX(0)}`)
			_, _ = bw.WriteString(`.oox-side-hd{display:flex;align-items:center;justify-content:space-between;padding:0 0 6px 8px;font-size:12px;font-weight:600;color:var(--pill-muted)}.oox-side-close{width:26px;height:26px;border:none;border-radius:6px;background:transparent;color:var(--pill-muted);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}.oox-side-close:hover{background:rgba(128,128,128,.16);color:var(--pill-ink)}`)
			_, _ = bw.WriteString(`.oox-ol-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:1px}.oox-ol-list .oox-ol-list{padding-left:10px}.oox-ol-item{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:5px 8px;border-radius:6px;color:var(--pill-ink);text-decoration:none;font-size:13px;white-space:nowrap}.oox-ol-item span:first-child{overflow:hidden;text-overflow:ellipsis}.oox-ol-item:hover,.oox-ol-item.active{background:rgba(128,128,128,.16)}.oox-ol-pg{color:var(--pill-muted);font-size:11px;font-variant-numeric:tabular-nums}`)
		}
		if opts.IncludeNotes {
			_, _ = bw.WriteString(`.oox-notes{display:none;position:absolute;left:50%;bottom:54px;transform:translateX(-50%);width:min(640px,calc(100% - 24px));max-height:28%;overflow:auto;padding:10px 14px;border-radius:8px;background:var(--pill);backdrop-filter:blur(16px);border:1px solid var(--pill-bd);color:var(--pill-ink);font-size:13px;line-height:1.6;white-space:pre-wrap;z-index:22}.oox-notes.open{display:block}.oox-notes-blk{margin-bottom:8px}.oox-notes-blk:last-child{margin-bottom:0}.oox-notes-lbl{font-weight:600;color:var(--pill-muted);margin-bottom:3px;font-size:12px}`)
		}
		if len(media) > 0 {
			_, _ = bw.WriteString(`.oox-media-section{background:var(--pill);border-top:1px solid var(--pill-bd);padding:8px 14px;max-height:18%;overflow:auto;font-size:13px;flex-shrink:0}.oox-media-section h3{margin:0 0 6px;font-size:12.5px;color:var(--pill-muted)}.oox-media{margin:6px 0}.oox-media audio,.oox-media video{max-width:100%;max-height:120px}.oox-attachment{color:var(--pill-ink);text-decoration:none;border-bottom:1px solid var(--pill-bd)}`)
		}
		_, _ = bw.WriteString(`.oox-bar{position:absolute;left:50%;bottom:14px;transform:translateX(-50%);z-index:20;display:flex;align-items:center;gap:2px;padding:3px 7px;border-radius:999px;background:var(--pill);backdrop-filter:blur(14px);border:1px solid var(--pill-bd);color:var(--pill-ink);box-shadow:0 4px 18px rgba(0,0,0,.12);transition:opacity .28s ease}.oox-bar.idle{opacity:.14}.oox-bar:hover{opacity:1}`)
		_, _ = bw.WriteString(`.oox-bar button{width:28px;height:28px;border:none;border-radius:999px;background:transparent;color:var(--pill-ink);display:inline-flex;align-items:center;justify-content:center;cursor:pointer;padding:0;transition:background .15s}.oox-bar button:hover{background:rgba(128,128,128,.16)}`)
		_, _ = bw.WriteString(`.oox-cnt{font-size:11.5px;color:var(--pill-muted);padding:0 5px;font-variant-numeric:tabular-nums;min-width:40px;text-align:center}.oox-sep{width:1px;height:13px;background:var(--pill-bd);margin:0 2px}`)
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
		bodyBG := "#ffffff"
		if len(scenes) == 1 && scenes[0] != nil && scenes[0].Background.A > 0 {
			bodyBG = svgHexColor(scenes[0].Background)
		}
		_, _ = bw.WriteString(`:root{--bg:`)
		_, _ = bw.WriteString(bodyBG)
		_, _ = bw.WriteString(`;--surface:#ffffff;--ink:#18181b;--muted:#6b7280;--border:#eceef2;--glass:rgba(255,255,255,.88);--hover:rgba(15,23,42,.045);--note-bg:#faf9f6;--note-bd:#d6ccb8}html[data-theme="dark"]{--bg:#111215;--surface:#181a1f;--ink:#f4f4f5;--muted:#9ca3af;--border:#252832;--glass:rgba(24,26,31,.88);--hover:rgba(255,255,255,.08);--note-bg:#1b1a17;--note-bd:#5c5340}`)
		_, _ = bw.WriteString(`*{box-sizing:border-box}html,body{margin:0;padding:0;min-height:100%;background:var(--bg);color:var(--ink);font-family:system-ui,-apple-system,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;-webkit-font-smoothing:antialiased}`)
		if showOutline {
			_, _ = bw.WriteString(`.oox-shell{display:flex;min-height:100%;width:100%}`)
			_, _ = bw.WriteString(`.oox-side{width:240px;min-width:240px;flex-shrink:0;background:var(--surface);border-right:1px solid var(--border);position:sticky;top:0;height:100dvh;padding:8px;overflow:auto;scrollbar-width:thin;display:flex;flex-direction:column;gap:2px;transition:width .18s ease,min-width .18s ease,padding .18s ease,border-width .18s ease,opacity .18s ease}`)
			_, _ = bw.WriteString(`.oox-side.collapsed{width:0;min-width:0;padding:0;border-right-width:0;opacity:0;overflow:hidden;pointer-events:none}`)
			_, _ = bw.WriteString(`.oox-side-hd{display:flex;align-items:center;justify-content:space-between;padding:0 0 6px 8px;font-size:12px;font-weight:600;color:var(--muted);letter-spacing:.04em}`)
			_, _ = bw.WriteString(`.oox-icon-btn{width:26px;height:26px;border:none;border-radius:6px;background:transparent;color:var(--muted);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}.oox-icon-btn:hover{background:var(--hover);color:var(--ink)}`)
			_, _ = bw.WriteString(`.oox-ol-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:1px}.oox-ol-list .oox-ol-list{padding-left:10px}.oox-ol-item{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:5px 8px;border-radius:6px;color:var(--muted);text-decoration:none;font-size:13px;white-space:nowrap;transition:background .15s,color .15s}.oox-ol-item span:first-child{overflow:hidden;text-overflow:ellipsis}.oox-ol-item:hover,.oox-ol-item.active{background:var(--hover);color:var(--ink)}.oox-ol-pg{font-size:11px;opacity:.6;font-variant-numeric:tabular-nums}`)
			_, _ = bw.WriteString(`.oox-toggle{position:fixed;bottom:10px;left:10px;z-index:30;width:32px;height:32px;border-radius:8px;border:1px solid var(--border);background:var(--glass);backdrop-filter:blur(10px);color:var(--ink);display:none;align-items:center;justify-content:center;cursor:pointer;opacity:.55;transition:opacity .15s,box-shadow .15s}.oox-toggle:hover{opacity:1;box-shadow:0 4px 12px rgba(15,23,42,.1)}.oox-toggle.show{display:inline-flex}`)
			_, _ = bw.WriteString(`.oox-backdrop{position:fixed;inset:0;z-index:35;background:rgba(15,23,42,.16);opacity:0;pointer-events:none;transition:opacity .18s}.oox-backdrop.open{opacity:1;pointer-events:auto}`)
			_, _ = bw.WriteString(`.oox-pill{position:fixed;right:10px;bottom:10px;z-index:25;padding:3px 9px;border-radius:999px;border:1px solid var(--border);background:var(--glass);backdrop-filter:blur(10px);color:var(--muted);font-size:11.5px;font-variant-numeric:tabular-nums;opacity:0;pointer-events:none;transition:opacity .22s}.oox-pill.show{opacity:1}`)
			_, _ = bw.WriteString(`@media(max-width:1040px){.oox-side{position:fixed;top:0;left:0;bottom:0;height:auto;z-index:40;width:min(248px,80vw);min-width:0;background:var(--glass);backdrop-filter:blur(18px);border-right:1px solid var(--border);box-shadow:8px 0 30px rgba(15,23,42,.12);transform:translateX(-100%);opacity:1;padding:8px;overflow:auto;pointer-events:auto}.oox-side.collapsed{width:min(248px,80vw);min-width:0;padding:8px;border-right-width:1px;opacity:1;overflow:auto;pointer-events:auto}.oox-side.open{transform:translateX(0)}.oox-toggle{display:inline-flex}}`)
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
			_, _ = bw.WriteString(`<aside id="ooxSide" class="oox-side"><div class="oox-side-hd"><span>`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`</span><button id="ooxSideClose" class="oox-side-close" type="button" title="`)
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
			_, _ = bw.WriteString(rp.svgHTML)
			_, _ = bw.WriteString(`</section>`)
		}
		if opts.IncludeNotes {
			_, _ = bw.WriteString(`<section id="ooxNotes" class="oox-notes"></section>`)
		}
		_, _ = bw.WriteString(`<footer id="ooxBar" class="oox-bar">`)
		if showOutline {
			_, _ = bw.WriteString(`<button id="ooxBtnOut" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`">`)
			_, _ = bw.WriteString(htmlIconSide)
			_, _ = bw.WriteString(`</button><span class="oox-sep"></span>`)
		}
		_, _ = bw.WriteString(`<button id="ooxPrev" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.prevBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconPrev)
		_, _ = bw.WriteString(`</button><span id="ooxCounter" class="oox-cnt">1 / `)
		_, _ = bw.WriteString(strconv.Itoa(max(len(rendered), 1)))
		_, _ = bw.WriteString(`</span><button id="ooxNext" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.nextBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconNext)
		_, _ = bw.WriteString(`</button><span class="oox-sep"></span>`)
		if opts.IncludeNotes {
			_, _ = bw.WriteString(`<button id="ooxBtnNotes" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.notesBtn))
			_, _ = bw.WriteString(`">`)
			_, _ = bw.WriteString(htmlIconNotes)
			_, _ = bw.WriteString(`</button>`)
		}
		_, _ = bw.WriteString(`<button id="ooxBtnTheme" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.themeBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconTheme)
		_, _ = bw.WriteString(`</button><button id="ooxBtnFS" class="oox-btn-fs" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.fsBtn))
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconFS)
		_, _ = bw.WriteString(`</button></footer><div class="oox-prog"><div id="ooxProg" class="oox-prog-fill"></div></div></main>`)
		if len(media) > 0 {
			htmlWriteMediaSection(bw, media, l10n)
		}
		_, _ = bw.WriteString(`</div>`)
		_, _ = bw.WriteString(`<script>(function(){var q=new URLSearchParams(location.search);if(q.get('embed')==='1')document.documentElement.setAttribute('data-embed','1');var th=q.get('theme');if(th==='dark')document.documentElement.setAttribute('data-theme','dark');else if(th==='light')document.documentElement.removeAttribute('data-theme');var D=`)
		_, _ = bw.WriteString(safeJSON)
		_, _ = bw.WriteString(`;var slides=Array.from(document.querySelectorAll('.oox-slide'));var cur=0,step=0,timers=[],advTimer=0,downX=0,downY=0,idleT=0;`)
		_, _ = bw.WriteString(`var counter=document.getElementById('ooxCounter'),prog=document.getElementById('ooxProg'),notes=document.getElementById('ooxNotes'),side=document.getElementById('ooxSide'),stage=document.getElementById('ooxStage'),bar=document.getElementById('ooxBar');`)
		_, _ = bw.WriteString(`function targetOrigin(){var l=location.origin||'';if(l&&l!=='null')return l;try{if(document.referrer){var u=new URL(document.referrer);if(u.origin&&u.origin!=='null')return u.origin;}}catch(_){}return '*';}`)
		_, _ = bw.WriteString(`function allowedOrigin(e){if(e.source!==window.parent&&e.source!==window.opener&&e.source!==window)return false;var o=e.origin||'',l=location.origin||'';if(l&&l!=='null'&&o&&o!=='null'&&o!==l)return false;return true;}`)
		_, _ = bw.WriteString(`function post(t,p){if(window.parent!==window)window.parent.postMessage({source:'doc-preview',type:t,payload:p},targetOrigin());}`)
		_, _ = bw.WriteString(`function wake(){if(!bar)return;bar.classList.remove('idle');clearTimeout(idleT);idleT=setTimeout(function(){bar.classList.add('idle');},2000);}`)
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
		_, _ = bw.WriteString(`function bindTriggers(idx){var sl=slides[idx],m=D.slides[idx];if(!sl||!m||!m.triggers||!m.triggers.length||sl._ooxTB)return;sl._ooxTB=1;m.triggers.forEach(function(a){if(!a.triggerTarget)return;sl.querySelectorAll('[data-shape-id="'+escSel(a.triggerTarget)+'"]').forEach(function(btn){btn.setAttribute('data-oox-trigger','1');if(btn.closest&&btn.closest('.oox-text-layer')){btn.style.pointerEvents='none';btn.style.userSelect='none';return;}btn.style.cursor='pointer';btn.addEventListener('click',function(ev){ev.stopPropagation();runAnim(sl,a);});});});}`)
		_, _ = bw.WriteString(`function renderNotesPanel(m){if(!notes)return;notes.textContent='';if(m.notes){var nb=document.createElement('div');nb.className='oox-notes-blk';var nl=document.createElement('div');nl.className='oox-notes-lbl';nl.textContent=D.notesHeading||'Notes';var nt=document.createElement('div');nt.textContent=m.notes;nb.appendChild(nl);nb.appendChild(nt);notes.appendChild(nb);}if(m.comments&&m.comments.length){var cb=document.createElement('div');cb.className='oox-notes-blk';var cl=document.createElement('div');cl.className='oox-notes-lbl';cl.textContent=D.commentsHeading||'Comments';cb.appendChild(cl);m.comments.forEach(function(c){var ci=document.createElement('div');ci.textContent=c;cb.appendChild(ci);});notes.appendChild(cb);}}`)
		_, _ = bw.WriteString(`function scheduleAdvance(){clearAdv();if(!slides.length)return;if(D.autoPlayMs>0){advTimer=setTimeout(next,D.autoPlayMs);return;}var m=D.slides[cur]||{};var done=!D.interactive||!m.steps||step>=m.steps.length;if(done&&m.advanceAfterMs&&m.advanceAfterMs>0&&cur+1<slides.length){advTimer=setTimeout(function(){showSlide(cur+1,true);},m.advanceAfterMs);}}`)
		_, _ = bw.WriteString(`function showSlide(idx,animate){clearTimers();clearAdv();if(!slides.length)return;if(idx<0)idx=0;if(idx>=slides.length)idx=slides.length-1;slides.forEach(function(s,i){s.classList.toggle('active',i===idx);});cur=idx;step=0;resetSlide(cur);bindTriggers(cur);if(animate)runTransition(slides[cur],D.slides[cur]);var m=D.slides[cur]||{};if(counter)counter.textContent=(cur+1)+' / '+slides.length;if(prog)prog.style.width=((cur+1)/slides.length*100)+'%';renderNotesPanel(m);document.querySelectorAll('.oox-ol-item').forEach(function(a){a.classList.toggle('active',Number(a.getAttribute('data-target-page'))===cur);});if(D.interactive&&m.steps&&m.steps.length&&m.steps[0].step===0){m.steps[0].anims.forEach(function(a){runAnim(slides[cur],a);});step=1;}scheduleAdvance();post('page',{page:cur+1,total:slides.length});wake();}`)
		_, _ = bw.WriteString(`function next(){var m=D.slides[cur]||{};if(D.interactive&&m.steps&&step<m.steps.length){clearAdv();m.steps[step].anims.forEach(function(a){runAnim(slides[cur],a);});step++;scheduleAdvance();wake();return;}if(cur+1<slides.length)showSlide(cur+1,true);else if(D.autoPlayMs>0)showSlide(0,true);}`)
		_, _ = bw.WriteString(`function prev(){var m=D.slides[cur]||{};var base=(D.interactive&&m.steps&&m.steps.length&&m.steps[0].step===0)?1:0;if(step>base){var tgt=step-1;showSlide(cur,false);while(step<tgt&&m.steps&&step<m.steps.length){m.steps[step].anims.forEach(function(a){runAnim(slides[cur],a);});step++;}scheduleAdvance();wake();return;}if(cur>0)showSlide(cur-1,true);}`)
		_, _ = bw.WriteString(`document.getElementById('ooxNext').onclick=function(e){e.stopPropagation();next();};document.getElementById('ooxPrev').onclick=function(e){e.stopPropagation();prev();};`)
		_, _ = bw.WriteString(`if(stage){stage.addEventListener('pointerdown',function(e){downX=e.clientX;downY=e.clientY;});stage.addEventListener('click',function(e){if(e.target.closest('a,button,input,select,textarea,audio,video,summary,.oox-bar,.oox-notes,.oox-side,[data-oox-trigger]'))return;if(Math.hypot(e.clientX-downX,e.clientY-downY)>5)return;var sel=window.getSelection&&window.getSelection().toString();if(sel&&sel.trim().length>0)return;if(side)side.classList.remove('open');next();});}`)
		_, _ = bw.WriteString(`var bo=document.getElementById('ooxBtnOut'),bc=document.getElementById('ooxSideClose'),bn=document.getElementById('ooxBtnNotes'),bt=document.getElementById('ooxBtnTheme'),bfs=document.getElementById('ooxBtnFS');`)
		_, _ = bw.WriteString(`if(bo&&side)bo.onclick=function(e){e.stopPropagation();side.classList.toggle('open');};if(bc&&side)bc.onclick=function(e){e.stopPropagation();side.classList.remove('open');};if(bn&&notes)bn.onclick=function(e){e.stopPropagation();notes.classList.toggle('open');};if(bt)bt.onclick=function(e){e.stopPropagation();var t=document.documentElement.getAttribute('data-theme')==='dark'?'light':'dark';if(t==='dark')document.documentElement.setAttribute('data-theme','dark');else document.documentElement.removeAttribute('data-theme');};if(bfs)bfs.onclick=function(e){e.stopPropagation();if(!document.fullscreenElement)document.documentElement.requestFullscreen&&document.documentElement.requestFullscreen();else document.exitFullscreen&&document.exitFullscreen();};`)
		_, _ = bw.WriteString(`document.querySelectorAll('[data-target-page]').forEach(function(a){a.addEventListener('click',function(e){e.preventDefault();e.stopPropagation();var p=Number(a.getAttribute('data-target-page'));if(!isNaN(p)){showSlide(p,true);if(side)side.classList.remove('open');}});});`)
		_, _ = bw.WriteString(`document.addEventListener('mousemove',wake,{passive:true});document.addEventListener('keydown',function(e){if(e.key==='ArrowRight'||e.key===' '||e.key==='Enter'||e.key==='PageDown'){e.preventDefault();next();}else if(e.key==='ArrowLeft'||e.key==='Backspace'||e.key==='PageUp'){e.preventDefault();prev();}else if(e.key==='Home'){showSlide(0,true);}else if(e.key==='End'){showSlide(slides.length-1,true);}else if((e.key==='n'||e.key==='N')&&notes){notes.classList.toggle('open');}else if((e.key==='o'||e.key==='O')&&side){side.classList.toggle('open');}else if((e.key==='f'||e.key==='F')&&bfs){bfs.click();}});`)
		_, _ = bw.WriteString(`window.addEventListener('message',function(e){if(!allowedOrigin(e))return;var m=e.data;if(!m||typeof m!=='object'||m.target!=='doc-preview'||typeof m.cmd!=='string')return;if(m.cmd==='goto'){var p=parseInt(m.page,10);if(p>=1&&p<=slides.length)showSlide(p-1,true);}else if(m.cmd==='prev')prev();else if(m.cmd==='next')next();else if(m.cmd==='toggleOutline'&&side)side.classList.toggle('open');else if(m.cmd==='theme'){if(m.value==='dark')document.documentElement.setAttribute('data-theme','dark');else if(m.value==='light')document.documentElement.removeAttribute('data-theme');}});`)
		_, _ = bw.WriteString(`showSlide(0,false);post('ready',{mode:'slides',pages:slides.length});})();</script>`)
	} else {
		if showOutline {
			_, _ = bw.WriteString(`<button id="ooxToggle" class="oox-toggle" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.expandBtn))
			_, _ = bw.WriteString(`">`)
			_, _ = bw.WriteString(htmlIconSide)
			_, _ = bw.WriteString(`</button><div id="ooxBackdrop" class="oox-backdrop"></div><div class="oox-shell"><aside id="ooxSide" class="oox-side"><div class="oox-side-hd"><span>`)
			_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
			_, _ = bw.WriteString(`</span><button id="ooxCollapse" class="oox-icon-btn" type="button" title="`)
			_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
			_, _ = bw.WriteString(`">`)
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
			_, _ = bw.WriteString(rp.svgHTML)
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
			_, _ = bw.WriteString(`</div>`)
		}
		_, _ = bw.WriteString(`<script>(function(){var q=new URLSearchParams(location.search);if(q.get('embed')==='1')document.documentElement.setAttribute('data-embed','1');var th=q.get('theme');if(th==='dark')document.documentElement.setAttribute('data-theme','dark');else if(th==='light')document.documentElement.removeAttribute('data-theme');var pages=Array.from(document.querySelectorAll('.oox-page')),cur=0;function targetOrigin(){var l=location.origin||'';if(l&&l!=='null')return l;try{if(document.referrer){var u=new URL(document.referrer);if(u.origin&&u.origin!=='null')return u.origin;}}catch(_){}return '*';}function allowedOrigin(e){if(e.source!==window.parent&&e.source!==window.opener&&e.source!==window)return false;var o=e.origin||'',l=location.origin||'';if(l&&l!=='null'&&o&&o!=='null'&&o!==l)return false;return true;}function post(t,p){if(window.parent!==window)window.parent.postMessage({source:'doc-preview',type:t,payload:p},targetOrigin());}`)
		if showOutline {
			_, _ = bw.WriteString(`var b=document.getElementById('ooxToggle'),c=document.getElementById('ooxCollapse'),s=document.getElementById('ooxSide'),k=document.getElementById('ooxBackdrop'),pill=document.getElementById('ooxPill'),links=Array.from(document.querySelectorAll('.oox-ol-item')),mq=window.matchMedia('(max-width:1040px)'),hideT=0;function sync(){if(!s)return;if(mq.matches){s.classList.remove('collapsed');if(k)k.classList.toggle('open',s.classList.contains('open'));}else{if(k)k.classList.remove('open');s.classList.remove('open');if(b)b.classList.toggle('show',s.classList.contains('collapsed'));}}function toggle(f){if(!s)return;if(mq.matches){var v=typeof f==='boolean'?f:!s.classList.contains('open');s.classList.toggle('open',v);}else{var col=typeof f==='boolean'?!f:!s.classList.contains('collapsed');s.classList.toggle('collapsed',col);}sync();}if(b)b.onclick=function(){toggle(true);};if(c)c.onclick=function(){toggle(false);};if(k)k.onclick=function(){toggle(false);};links.forEach(function(a){a.addEventListener('click',function(){if(mq.matches)toggle(false);});});mq.addEventListener&&mq.addEventListener('change',sync);sync();`)
		} else {
			_, _ = bw.WriteString(`var pill=null,links=[],hideT=0;function toggle(){}`)
		}
		_, _ = bw.WriteString(`function setCur(i){if(i<0||i>=pages.length)return;cur=i;if(pill)pill.textContent=(cur+1)+' / '+pages.length;links.forEach(function(a){a.classList.toggle('active',Number(a.getAttribute('data-target-page'))===cur);});post('page',{page:cur+1,total:pages.length});}function goTo(i){if(i<0||i>=pages.length)return;pages[i].scrollIntoView({behavior:'smooth',block:'start'});setCur(i);}window.addEventListener('scroll',function(){if(pill&&pages.length>1){pill.classList.add('show');clearTimeout(hideT);hideT=setTimeout(function(){pill.classList.remove('show');},1200);}var mid=window.innerHeight*0.35;pages.forEach(function(p,i){var r=p.getBoundingClientRect();if(r.top<=mid&&r.bottom>mid)setCur(i);});},{passive:true});window.addEventListener('message',function(e){if(!allowedOrigin(e))return;var m=e.data;if(!m||typeof m!=='object'||m.target!=='doc-preview'||typeof m.cmd!=='string')return;if(m.cmd==='goto'){var pg=parseInt(m.page,10);if(pg>=1&&pg<=pages.length)goTo(pg-1);}else if(m.cmd==='prev')goTo(cur-1);else if(m.cmd==='next')goTo(cur+1);else if(m.cmd==='toggleOutline')toggle();else if(m.cmd==='theme'){if(m.value==='dark')document.documentElement.setAttribute('data-theme','dark');else if(m.value==='light')document.documentElement.removeAttribute('data-theme');}});if(window.ResizeObserver){new ResizeObserver(function(){post('resize',{height:document.documentElement.scrollHeight});}).observe(document.body);}post('ready',{mode:'fixed',pages:pages.length});})();</script>`)
	}
	_, _ = bw.WriteString(`</body></html>`)
	return bw.Flush()
}

// htmlRemapOutlinesForSelected 按选页索引过滤大纲树并将原始页码重映射为导出后的连续新页码
// 入参: items 原始大纲条目切片, selected 选中的原始0基页索引切片
// 返回: []OutlineItem 过滤并重映射后的大纲树
func htmlRemapOutlinesForSelected(items []OutlineItem, selected []int) []OutlineItem {
	if len(items) == 0 || len(selected) == 0 {
		return nil
	}
	oldToNew := htmlBuildPageRemap(selected)
	var walk func(src []OutlineItem) []OutlineItem
	walk = func(src []OutlineItem) []OutlineItem {
		var out []OutlineItem
		for _, it := range src {
			kids := walk(it.Children)
			if mapped, ok := oldToNew[it.Page]; ok {
				cp := it
				cp.Page = mapped
				cp.Children = kids
				out = append(out, cp)
			} else if len(kids) > 0 {
				out = append(out, kids...)
			}
		}
		return out
	}
	return walk(items)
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
		_, _ = bw.WriteString(`.oox-side.collapsed{width:0;min-width:0;padding:0;border-right-width:0;opacity:0;overflow:hidden;pointer-events:none}`)
		_, _ = bw.WriteString(`.oox-side-hd{display:flex;align-items:center;justify-content:space-between;padding:0 0 6px 8px;font-size:12px;font-weight:600;color:var(--muted);letter-spacing:.04em}`)
		_, _ = bw.WriteString(`.oox-icon-btn{width:26px;height:26px;border:none;border-radius:6px;background:transparent;color:var(--muted);display:inline-flex;align-items:center;justify-content:center;cursor:pointer}.oox-icon-btn:hover{background:var(--hover);color:var(--ink)}`)
		_, _ = bw.WriteString(`.oox-ol-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:1px}.oox-ol-item{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:5px 8px;border-radius:6px;color:var(--muted);text-decoration:none;font-size:13px;line-height:1.45;white-space:nowrap;transition:background .15s,color .15s}.oox-ol-item span:first-child{overflow:hidden;text-overflow:ellipsis}.oox-ol-item:hover,.oox-ol-item.active{background:var(--soft);color:var(--ink)}.oox-ol-pg{font-size:11px;opacity:.6;font-variant-numeric:tabular-nums}`)
		_, _ = bw.WriteString(`.oox-toggle{position:fixed;bottom:10px;left:10px;z-index:30;width:32px;height:32px;border-radius:8px;border:1px solid var(--border);background:var(--glass);backdrop-filter:blur(10px);color:var(--ink);display:none;align-items:center;justify-content:center;cursor:pointer;opacity:.55;transition:opacity .15s,box-shadow .15s}.oox-toggle:hover{opacity:1;box-shadow:0 4px 12px rgba(15,23,42,.1)}.oox-toggle.show{display:inline-flex}`)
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
			_, _ = bw.WriteString(`.oox-table-wrap{overflow:visible;margin:0}.oox-table{border-collapse:collapse;font-size:13.5px;width:100%}.oox-table th,.oox-table td{border-right:1px solid var(--border);border-bottom:1px solid var(--border);padding:8px 14px;vertical-align:middle;font-variant-numeric:tabular-nums}.oox-table th:last-child,.oox-table td:last-child{border-right:none}.oox-table thead th{position:sticky;top:0;z-index:2;background:var(--soft);color:var(--ink);font-weight:600;border-bottom:1.5px solid var(--border)}.oox-table-xlsx{width:100%}.oox-table-xlsx td,.oox-table-xlsx th{white-space:pre-wrap}`)
		} else {
			_, _ = bw.WriteString(`.oox-table-wrap{overflow-x:auto;margin:1.1em 0;border:1px solid var(--border);border-radius:6px}.oox-table{border-collapse:collapse;font-size:14px;width:100%}.oox-table th,.oox-table td{border-bottom:1px solid var(--border);border-right:1px solid var(--border);padding:8px 12px;vertical-align:middle;font-variant-numeric:tabular-nums}.oox-table th:last-child,.oox-table td:last-child{border-right:none}.oox-table tbody tr:last-child td{border-bottom:none}.oox-table th{background:var(--soft);color:var(--ink);font-weight:600;font-size:13px}`)
		}
	}
	if feats.hasMath {
		_, _ = bw.WriteString(`.oox-math-inline{display:inline-flex;align-items:center;vertical-align:middle;margin:0 2px}.oox-math-block{margin:1.1em 0;padding:12px 14px;background:var(--soft);border-radius:6px;text-align:center;color:var(--ink);overflow-x:auto}.oox-math-svg{max-width:100%;height:auto;vertical-align:middle}`)
	}
	if feats.hasVector {
		_, _ = bw.WriteString(`.oox-chart-svg,.oox-smartart-svg,.oox-shape-svg,.oox-vec-svg{max-width:100%;height:auto;display:inline-block;vertical-align:middle}.oox-shape-box{position:relative;margin:.8em 0;padding:10px 14px;border-radius:4px}.oox-shape-visual{position:relative;margin:.9em 0;padding:12px 16px;overflow:hidden}.oox-shape-bg{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:0}.oox-shape-bg svg{width:100%;height:100%;display:block}.oox-shape-fg{position:relative;z-index:1}`)
	}
	_, _ = bw.WriteString(`.oox-flow-slide{background-size:cover;background-position:center;background-repeat:no-repeat}`)
	if feats.hasHeaderFooter {
		_, _ = bw.WriteString(`.oox-header,.oox-footer{font-size:12px;color:var(--muted);padding:4px 0}.oox-header{border-bottom:1px solid var(--border);margin-bottom:16px}.oox-footer{border-top:1px solid var(--border);margin-top:20px;padding-top:8px}`)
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
		_, _ = bw.WriteString(`@media(max-width:1040px){.oox-side{position:fixed;top:0;left:0;bottom:0;height:auto;z-index:40;width:min(248px,80vw);min-width:0;background:var(--glass);backdrop-filter:blur(18px);border-right:1px solid var(--border);box-shadow:8px 0 30px rgba(15,23,42,.12);transform:translateX(-100%);opacity:1;padding:8px;overflow:auto;pointer-events:auto}.oox-side.collapsed{width:min(248px,80vw);min-width:0;padding:8px;border-right-width:1px;opacity:1;overflow:auto;pointer-events:auto}.oox-side.open{transform:translateX(0)}.oox-toggle{display:inline-flex}`)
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
		_, _ = bw.WriteString(`">`)
		_, _ = bw.WriteString(htmlIconSide)
		_, _ = bw.WriteString(`</button><div id="ooxBackdrop" class="oox-backdrop"></div><div class="oox-shell"><aside id="ooxSide" class="oox-side"><div class="oox-side-hd"><span>`)
		_, _ = bw.WriteString(html.EscapeString(l10n.outlineBtn))
		_, _ = bw.WriteString(`</span><button id="ooxCollapse" class="oox-icon-btn" type="button" title="`)
		_, _ = bw.WriteString(html.EscapeString(l10n.collapseBtn))
		_, _ = bw.WriteString(`">`)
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

// htmlFlowWriteDocumentTailWithOpts 写出流式HTML5的宿主联动、URL主题嵌入参数与按需目录折叠脚本
// 入参: bw 输出缓冲写入器, hasOutline 是否启用目录侧栏, hasSheetTabs 是否包含多工作表切换栏
func htmlFlowWriteDocumentTailWithOpts(bw *bufio.Writer, hasOutline, hasSheetTabs bool) {
	_, _ = bw.WriteString(`</article></main>`)
	if hasOutline {
		_, _ = bw.WriteString(`</div>`)
	}
	_, _ = bw.WriteString(`<script>(function(){var q=new URLSearchParams(location.search);if(q.get('embed')==='1')document.documentElement.setAttribute('data-embed','1');var th=q.get('theme');if(th==='dark')document.documentElement.setAttribute('data-theme','dark');else if(th==='light')document.documentElement.removeAttribute('data-theme');function targetOrigin(){var l=location.origin||'';if(l&&l!=='null')return l;try{if(document.referrer){var u=new URL(document.referrer);if(u.origin&&u.origin!=='null')return u.origin;}}catch(_){}return '*';}function allowedOrigin(e){if(e.source!==window.parent&&e.source!==window.opener&&e.source!==window)return false;var o=e.origin||'',l=location.origin||'';if(l&&l!=='null'&&o&&o!=='null'&&o!==l)return false;return true;}function post(t,p){if(window.parent!==window)window.parent.postMessage({source:'doc-preview',type:t,payload:p},targetOrigin());}`)
	if hasOutline {
		_, _ = bw.WriteString(`var b=document.getElementById('ooxToggle'),c=document.getElementById('ooxCollapse'),s=document.getElementById('ooxSide'),k=document.getElementById('ooxBackdrop'),links=Array.from(document.querySelectorAll('.oox-ol-item')),mq=window.matchMedia('(max-width:1040px)');function sync(){if(!s)return;if(mq.matches){s.classList.remove('collapsed');if(k)k.classList.toggle('open',s.classList.contains('open'));}else{if(k)k.classList.remove('open');s.classList.remove('open');if(b)b.classList.toggle('show',s.classList.contains('collapsed'));}}function toggle(f){if(!s)return;if(mq.matches){var v=typeof f==='boolean'?f:!s.classList.contains('open');s.classList.toggle('open',v);}else{var col=typeof f==='boolean'?!f:!s.classList.contains('collapsed');s.classList.toggle('collapsed',col);}sync();}if(b)b.onclick=function(){toggle(true);};if(c)c.onclick=function(){toggle(false);};if(k)k.onclick=function(){toggle(false);};links.forEach(function(a){a.addEventListener('click',function(){links.forEach(function(x){x.classList.remove('active');});a.classList.add('active');`)
		if hasSheetTabs {
			_, _ = bw.WriteString(`var href=a.getAttribute('href')||'';if(href.indexOf('#sheet-')===0){var idx=Number(href.slice(7))-1;var r=document.getElementById('ooxSheet'+idx);if(r)r.checked=true;}`)
		}
		_, _ = bw.WriteString(`if(mq.matches)toggle(false);});});mq.addEventListener&&mq.addEventListener('change',sync);sync();`)
	} else {
		_, _ = bw.WriteString(`function toggle(){}`)
	}
	_, _ = bw.WriteString(`window.addEventListener('message',function(e){if(!allowedOrigin(e))return;var m=e.data;if(!m||typeof m!=='object'||m.target!=='doc-preview'||typeof m.cmd!=='string')return;if(m.cmd==='toggleOutline')toggle();else if(m.cmd==='theme'){if(m.value==='dark')document.documentElement.setAttribute('data-theme','dark');else if(m.value==='light')document.documentElement.removeAttribute('data-theme');}else if(m.cmd==='goto'){var pg=parseInt(m.page,10);if(pg>0){var el=document.getElementById('page-'+pg)||document.getElementById('slide-'+pg)||document.getElementById('sheet-'+pg);if(el)el.scrollIntoView({behavior:'smooth'});}}});if(window.ResizeObserver){new ResizeObserver(function(){post('resize',{height:document.documentElement.scrollHeight});}).observe(document.body);}post('ready',{mode:'flow'});})();</script></body></html>`)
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
	raw := data
	if len(raw) >= 10 && raw[0] == 0x1F && raw[1] == 0x8B {
		dec, ok := decompressMetafileGzip(raw)
		if !ok {
			return false
		}
		raw = dec
	}
	if len(raw) >= 88 && binary.LittleEndian.Uint32(raw[0:4]) == emrHeader && binary.LittleEndian.Uint32(raw[40:44]) == emfSignature {
		return true
	}
	if len(raw) >= 22 && binary.LittleEndian.Uint32(raw[0:4]) == wmfAldusMagic {
		return true
	}
	if len(raw) >= 18 {
		ft := binary.LittleEndian.Uint16(raw[0:2])
		hs := binary.LittleEndian.Uint16(raw[2:4])
		if (ft == 1 || ft == 2) && hs == 9 {
			return true
		}
	}
	return false
}

// htmlFlowIsSVGBytes 依据实际XML/SVG字节特征判断载荷是否为矢量SVG文档
// 入参: data 原始字节切片
// 返回: bool 是否为SVG载荷
func htmlFlowIsSVGBytes(data []byte) bool {
	head := data
	if len(head) > 1024 {
		head = head[:1024]
	}
	s := strings.ToLower(strings.TrimSpace(string(bytes.TrimPrefix(head, []byte{0xEF, 0xBB, 0xBF}))))
	return strings.HasPrefix(s, "<svg") || (strings.HasPrefix(s, "<?xml") && strings.Contains(s, "<svg"))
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

// htmlFlowMetafileTargetSize 从EMF/WMF头信息或已知宽高提取真实pt尺寸，取消64pt~720pt人为硬限
// 入参: data 元文件原始或压缩字节, hintW 已知像素宽, hintH 已知像素高
// 返回: float64 真实目标宽(pt), float64 真实目标高(pt)
func htmlFlowMetafileTargetSize(data []byte, hintW, hintH int) (float64, float64) {
	w, h := 0.0, 0.0
	raw := data
	if len(raw) >= 10 && raw[0] == 0x1F && raw[1] == 0x8B {
		if dec, ok := decompressMetafileGzip(raw); ok {
			raw = dec
		}
	}
	if len(raw) >= 88 && binary.LittleEndian.Uint32(raw[0:4]) == emrHeader && binary.LittleEndian.Uint32(raw[40:44]) == emfSignature {
		fLeft := float64(int32(binary.LittleEndian.Uint32(raw[24:28])))
		fTop := float64(int32(binary.LittleEndian.Uint32(raw[28:32])))
		fRight := float64(int32(binary.LittleEndian.Uint32(raw[32:36])))
		fBottom := float64(int32(binary.LittleEndian.Uint32(raw[36:40])))
		if fRight > fLeft && fBottom > fTop {
			w = (fRight - fLeft) * 72.0 / 2540.0
			h = (fBottom - fTop) * 72.0 / 2540.0
		} else {
			bLeft := float64(int32(binary.LittleEndian.Uint32(raw[8:12])))
			bTop := float64(int32(binary.LittleEndian.Uint32(raw[12:16])))
			bRight := float64(int32(binary.LittleEndian.Uint32(raw[16:20])))
			bBottom := float64(int32(binary.LittleEndian.Uint32(raw[20:24])))
			if bRight > bLeft && bBottom > bTop {
				w = (bRight - bLeft) * 72.0 / 96.0
				h = (bBottom - bTop) * 72.0 / 96.0
			}
		}
	} else if len(raw) >= 22 && binary.LittleEndian.Uint32(raw[0:4]) == wmfAldusMagic {
		left := float64(int16(binary.LittleEndian.Uint16(raw[6:8])))
		top := float64(int16(binary.LittleEndian.Uint16(raw[8:10])))
		right := float64(int16(binary.LittleEndian.Uint16(raw[10:12])))
		bottom := float64(int16(binary.LittleEndian.Uint16(raw[12:14])))
		inch := float64(binary.LittleEndian.Uint16(raw[14:16]))
		if inch <= 0 {
			inch = 1440
		}
		if math.Abs(right-left) > 0 && math.Abs(bottom-top) > 0 {
			w = math.Abs(right-left) * 72.0 / inch
			h = math.Abs(bottom-top) * 72.0 / inch
		}
	}
	if (!isFiniteFloat(w) || !isFiniteFloat(h) || w <= 0 || h <= 0) && hintW > 0 && hintH > 0 {
		w = float64(hintW) * 72.0 / 96.0
		h = float64(hintH) * 72.0 / 96.0
	}
	if !isFiniteFloat(w) || !isFiniteFloat(h) || w <= 0 || h <= 0 {
		return 480, 360
	}
	return math.Max(w, 1), math.Max(h, 1)
}

// htmlFlowResolveBrowserImageWithDPI 按指定FallbackDPI将图像转换为浏览器可直接显示的MIME与字节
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
	img.mu.Lock()
	if img.encoded && math.Abs(img.dispDPI-effDPI) < 1e-3 {
		mime, data := img.dispMIME, img.dispData
		img.mu.Unlock()
		return mime, data, nil
	}
	img.mu.Unlock()
	mime, payload, err := htmlFlowEncodeBrowserPayloadWithDPI(ctx, img.data, img.format, img.width, img.height, effDPI, fonts, pngEnc, imgCache)
	if err != nil {
		return "", nil, err
	}
	img.mu.Lock()
	img.dispMIME = mime
	img.dispData = payload
	img.dispDPI = effDPI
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
	det := strings.ToLower(strings.TrimSpace(baseimg.Detect(data)))
	switch det {
	case "png":
		return htmlFlowSanitizeImageMIME("image/png"), data, nil
	case "jpeg", "jpg":
		return htmlFlowSanitizeImageMIME("image/jpeg"), data, nil
	case "gif":
		return htmlFlowSanitizeImageMIME("image/gif"), data, nil
	case "webp":
		return htmlFlowSanitizeImageMIME("image/webp"), data, nil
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
		elems, ok := parseMetafileToSceneElements(data, wPt, hPt, fonts)
		if !ok || len(elems) == 0 {
			return "", nil, nil
		}
		if err := ctx.Err(); err != nil {
			return "", nil, err
		}
		dpi := fallbackDPI
		if !isFiniteFloat(dpi) || dpi <= 0 {
			dpi = 144.0
		}
		scale := dpi / 72.0
		maxPixels := float64(renderMaxDecodePixels)
		if area := (wPt * scale) * (hPt * scale); !isFiniteFloat(area) || area > maxPixels {
			if area > 0 && isFiniteFloat(area) {
				dpi *= math.Sqrt(maxPixels / area)
			} else {
				dpi = 144.0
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
		rgba, rerr := renderSceneToRGBACore(ctx, tmpScene, RenderOptions{DPI: dpi, Background: &tr}, fonts, nil, ic)
		if rerr != nil {
			if isContextCancelErr(rerr, ctx) {
				return "", nil, contextCancelErr(rerr, ctx)
			}
			return "", nil, nil
		}
		if rgba == nil {
			return "", nil, nil
		}
		var pngBuf bytes.Buffer
		if err := enc.EncodeContext(ctx, &pngBuf, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
			if isContextCancelErr(err, ctx) {
				return "", nil, contextCancelErr(err, ctx)
			}
			return "", nil, nil
		}
		return htmlFlowSanitizeImageMIME("image/png"), pngBuf.Bytes(), nil
	}
	var bm *cachedBitmap
	var derr error
	if imgCache != nil {
		bm, _, derr = imgCache.loadBitmapWithSumLimits(ctx, data, nil)
	} else {
		bm, derr = decodeBitmapDirectWithLimits(ctx, data, nil)
	}
	if derr != nil {
		if isContextCancelErr(derr, ctx) {
			return "", nil, contextCancelErr(derr, ctx)
		}
		if det == "bmp" {
			return htmlFlowSanitizeImageMIME("image/bmp"), data, nil
		}
		return "", nil, nil
	}
	if bm == nil {
		if det == "bmp" {
			return htmlFlowSanitizeImageMIME("image/bmp"), data, nil
		}
		return "", nil, nil
	}
	rgba := bm.ensureRGBA()
	if rgba == nil {
		if det == "bmp" {
			return htmlFlowSanitizeImageMIME("image/bmp"), data, nil
		}
		return "", nil, nil
	}
	var pngBuf bytes.Buffer
	if err := enc.EncodeContext(ctx, &pngBuf, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
		if isContextCancelErr(err, ctx) {
			return "", nil, contextCancelErr(err, ctx)
		}
		return "", nil, nil
	}
	return htmlFlowSanitizeImageMIME("image/png"), pngBuf.Bytes(), nil
}

// htmlFlowWriteFigure 将单张浏览器兼容图像经严格MIME白名单、内部路径清洗与属性转义输出为HTML5 figure标签
// 入参: bw 输出缓冲写入器, mime 真实图像MIME类型, data 对应字节, alt 替代文本
func htmlFlowWriteFigure(bw *bufio.Writer, mime string, data []byte, alt string) {
	safeMIME := htmlFlowSanitizeImageMIME(mime)
	if safeMIME == "" || len(data) == 0 {
		return
	}
	cleanAlt := htmlCleanAltText(alt)
	dataURI := "data:" + safeMIME + ";base64," + base64.StdEncoding.EncodeToString(data)
	_, _ = bw.WriteString(`<figure class="oox-fig"><img src="`)
	_, _ = bw.WriteString(html.EscapeString(dataURI))
	_, _ = bw.WriteString(`" alt="`)
	_, _ = bw.WriteString(html.EscapeString(cleanAlt))
	_, _ = bw.WriteString(`"></figure>`)
}

// htmlFlowWriteInlineImg 输出行内img标签并可选附带尺寸约束样式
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
	_, _ = bw.WriteString(base64.StdEncoding.EncodeToString(data))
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
				if va := htmlVAlignCSS(cell.VAlign); va != "" {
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
		fontFaceCSS: htmlBuildEmbeddedFontFaceCSS(fonts),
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
		if len(scenes) > 1 {
			_, _ = bodyW.WriteString(`<div id="`)
			_, _ = bodyW.WriteString(anchorID)
			_, _ = bodyW.WriteString(`" class="oox-page-anchor"></div>`)
		}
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
				if lk.URI == "" && lk.TargetPage >= 0 {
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
				var lb bytes.Buffer
				lw := bufio.NewWriter(&lb)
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
					var inner bytes.Buffer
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
		var clusters []vecCluster
		seenImg := make(map[[32]byte]bool)
		pageArea := sc.Width * sc.Height
		matStack := []gfxgo.Matrix{gfxgo.Identity()}
		opStack := []float64{1.0}
		clipStack := make([]*SceneClip, 0, 8)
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
			if el.Kind == SceneElementImage && el.Image != nil && len(el.Image.Data) > 0 {
				sum := sha256.Sum256(el.Image.Data)
				if seenImg[sum] {
					continue
				}
				seenImg[sum] = true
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
				mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, el.Image.Data, el.Image.Format, int(math.Round(worldB.Width()*96.0/72.0)), int(math.Round(worldB.Height()*96.0/72.0)), opts.SVGOptions.FallbackDPI, fonts, enc, imgCache)
				if ierr != nil {
					return ierr
				}
				if mime != "" && len(payload) > 0 {
					var fb bytes.Buffer
					fw := bufio.NewWriter(&fb)
					htmlFlowWriteFigure(fw, mime, payload, "")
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
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false)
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
			rh, ri, rn := htmlDocxRunsHaveVisible(run.Ruby.RT, revMode)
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
	type listLevelCfg struct {
		format string
		start  int
	}
	listCfgMap := make(map[int]map[int]listLevelCfg, len(doc.Lists))
	for _, ld := range doc.Lists {
		lvls := make(map[int]listLevelCfg, len(ld.Levels))
		for _, lv := range ld.Levels {
			lvls[lv.Level] = listLevelCfg{format: lv.Format, start: lv.Start}
		}
		for _, ov := range ld.Overrides {
			cfg := lvls[ov.Level]
			if ov.LevelDef != nil {
				if ov.LevelDef.Format != "" {
					cfg.format = ov.LevelDef.Format
				}
				if ov.LevelDef.Start > 0 {
					cfg.start = ov.LevelDef.Start
				}
			}
			if ov.StartOverride != nil && *ov.StartOverride > 0 {
				cfg.start = *ov.StartOverride
			}
			lvls[ov.Level] = cfg
		}
		listCfgMap[ld.ID] = lvls
	}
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
	feats.fontFaceCSS = htmlBuildEmbeddedFontFaceCSS(effFonts)
	if doc.PageBackground != nil && doc.PageBackground.Kind == ScenePaintSolid && doc.PageBackground.Color.A > 0 {
		feats.bgColor = svgHexColor(doc.PageBackground.Color)
	}
	var pageCSS strings.Builder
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
		if len(sh.BlipData) > 0 {
			emittedImgHashes[sha256.Sum256(sh.BlipData)] = true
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
			for _, rr := range run.Ruby.RT {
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
							return target, raw, baseimg.Detect(raw)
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
		if len(sh.BlipData) > 0 {
			emittedImgHashes[sha256.Sum256(sh.BlipData)] = true
		}
		var regShapeBlips func(s *WordShape)
		regShapeBlips = func(s *WordShape) {
			if s == nil {
				return
			}
			if len(s.BlipData) > 0 {
				emittedImgHashes[sha256.Sum256(s.BlipData)] = true
			}
			for _, c := range s.Children {
				regShapeBlips(c)
			}
		}
		regShapeBlips(sh)
		hasBlocks := len(sh.Blocks) > 0
		var elems []SceneElement
		htmlBuildWordShapeSceneElements(sh, 0, 0, &elems)
		if len(elems) > 0 && (!hasBlocks || sh.PresetGeom != "" || sh.CustomPath != nil || sh.Fill != nil || sh.Stroke != nil || len(sh.BlipData) > 0) {
			svgSeq++
			svgStr, err := htmlRenderElementsInlineSVG(ctx, elems, gfxgo.Rect{}, "oox-shape-svg", htmlCleanAltText(sh.Alt), "wsh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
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
		if len(sh.Blocks) > 0 {
			if err := renderBlocks(dst, sh.Blocks, false); err != nil {
				return err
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
	var renderRuns func(dst *bufio.Writer, runs []WordRun, singleImageOnly, inHeading bool) error
	renderNoteBlocksHTML := func(blks []WordBlock) (string, error) {
		if len(blks) == 0 {
			return "", nil
		}
		var nb bytes.Buffer
		nw := bufio.NewWriter(&nb)
		if len(blks) == 1 && resolveWordBlockKind(blks[0]) == "paragraph" && blks[0].Paragraph != nil && blks[0].Paragraph.MathPara == nil {
			hasBlk := false
			for _, r := range blks[0].Paragraph.Runs {
				if htmlDocxRunIsBlock(r) {
					hasBlk = true
					break
				}
			}
			if !hasBlk {
				if err := renderRuns(nw, blks[0].Paragraph.Runs, false, false); err != nil {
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
	var renderOneRunInline func(dst *bufio.Writer, run WordRun, singleImageOnly, inHeading bool, blockDst *bufio.Writer) error
	renderOneRunInline = func(dst *bufio.Writer, run WordRun, singleImageOnly, inHeading bool, blockDst *bufio.Writer) error {
		for _, bm := range run.BookmarkNames {
			if bm = strings.TrimSpace(bm); bm != "" {
				_, _ = dst.WriteString(`<span id="bm-`)
				_, _ = dst.WriteString(html.EscapeString(bm))
				_, _ = dst.WriteString(`"></span>`)
			}
		}
		if run.PageBreak {
			feats.hasPageBreak = true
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
				for _, sr := range run.SDT.Runs {
					if err := ctx.Err(); err != nil {
						return err
					}
					if !docxRunVisible(sr, doc.RevisionMode) || sr.Hidden || sr.WebHidden {
						markRunImages(sr)
						continue
					}
					if err := renderOneRunInline(dst, sr, false, inHeading, blockDst); err != nil {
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
			if err := renderRuns(dst, run.Ruby.Base, false, inHeading); err != nil {
				return err
			}
			_, _ = dst.WriteString(`<rp>(</rp><rt>`)
			if err := renderRuns(dst, run.Ruby.RT, false, false); err != nil {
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
		if run.Text != "" {
			var st strings.Builder
			if !inHeading {
				hasDirectFont := run.directFontAscii || run.directFontHAnsi || run.directFontEA || run.directFontCS
				emitSize := run.directFontSize || !run.fromParsedStyle
				if emitSize && run.FontSize > 0 && isFiniteFloat(run.FontSize) && math.Abs(run.FontSize-11.0) > 0.5 && math.Abs(run.FontSize-10.5) > 0.5 {
					st.WriteString("font-size:")
					st.WriteString(htmlFormatPt(run.FontSize))
					st.WriteString("pt;")
				}
				emitFamily := hasDirectFont || !run.fromParsedStyle
				if emitFamily {
					if fam := strings.TrimSpace(run.FontFamily); fam != "" {
						if safeFam := htmlCSSFontFamilyValue(fam, run.Text); safeFam != "" {
							st.WriteString("font-family:")
							st.WriteString(html.EscapeString(safeFam))
							st.WriteByte(';')
						}
					}
				}
				emitColor := run.directColor || (!run.fromParsedStyle && !run.ColorAuto && run.Color.A > 0 && (run.Color.R > 0.02 || run.Color.G > 0.02 || run.Color.B > 0.02)) || (run.hasExplicitColor && !run.ColorAuto)
				if emitColor && run.Color.A > 0 && (run.Color.R > 0.02 || run.Color.G > 0.02 || run.Color.B > 0.02) {
					st.WriteString("color:")
					st.WriteString(svgHexColor(run.Color))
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
			href := sanitizeSVGLinkURI(run.LinkURI)
			if href == "" && strings.TrimSpace(run.LinkAnchor) != "" {
				href = "#bm-" + strings.TrimSpace(run.LinkAnchor)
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
			emitBold := run.Bold && !inHeading
			if emitBold {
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
			if run.Superscript {
				_, _ = dst.WriteString(`<sup>`)
			}
			if run.Subscript {
				_, _ = dst.WriteString(`<sub>`)
			}
			_, _ = dst.WriteString(strings.ReplaceAll(html.EscapeString(run.Text), "\n", "<br>"))
			if run.Subscript {
				_, _ = dst.WriteString(`</sub>`)
			}
			if run.Superscript {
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
			if emitBold {
				_, _ = dst.WriteString(`</strong>`)
			}
			if st.Len() > 0 {
				_, _ = dst.WriteString(`</span>`)
			}
			if href != "" {
				_, _ = dst.WriteString(`</a>`)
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
	renderRuns = func(dst *bufio.Writer, runs []WordRun, singleImageOnly, inHeading bool) error {
		for _, run := range runs {
			if err := ctx.Err(); err != nil {
				return err
			}
			if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
				markRunImages(run)
				continue
			}
			if err := renderOneRunInline(dst, run, singleImageOnly, inHeading, dst); err != nil {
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
				if va := htmlVAlignCSS(cell.VAlign); va != "" {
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
					bc := htmlBorderToCSS(cell.Borders[si])
					if bc == "" {
						bc = htmlBorderToCSS(tbl.Borders[si])
					}
					if bc != "" {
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
					if err := renderRuns(dst, cp.Runs, false, false); err != nil {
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
	renderParaRunsSplitBlocks := func(dst *bufio.Writer, runs []WordRun, pStyleStr string, bookmarks []string) error {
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
		for _, run := range runs {
			if err := ctx.Err(); err != nil {
				return err
			}
			if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
				markRunImages(run)
				continue
			}
			if htmlDocxRunIsBlock(run) {
				var inBuf, blkBuf bytes.Buffer
				inW := bufio.NewWriter(&inBuf)
				blkW := bufio.NewWriter(&blkBuf)
				if err := renderOneRunInline(inW, run, false, false, blkW); err != nil {
					return err
				}
				_ = inW.Flush()
				_ = blkW.Flush()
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
			if err := renderOneRunInline(dst, run, false, false, dst); err != nil {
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
					if err := renderRuns(dst, p.Runs, true, false); err != nil {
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
					postW := bufio.NewWriter(&postBlocks)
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
					for _, run := range p.Runs {
						if err := ctx.Err(); err != nil {
							return err
						}
						if !docxRunVisible(run, doc.RevisionMode) || run.Hidden || run.WebHidden {
							markRunImages(run)
							continue
						}
						if err := renderOneRunInline(dst, run, false, true, postW); err != nil {
							return err
						}
					}
					if p.MathPara != nil {
						svgSeq++
						mHTML, err := htmlRenderMathInlineSVG(ctx, p.MathPara, 12, gfxgo.Black, true, doc.MathProperties, "wmp"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache)
						if err != nil {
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
					if postBlocks.Len() > 0 {
						_, _ = dst.Write(postBlocks.Bytes())
					}
				} else if p.ListID > 0 || p.ListLabel != "" {
					tag := "ul"
					styleType := ""
					startNum := 1
					emitManualPrefix := false
					if p.ListID > 0 {
						if lvls, ok := listCfgMap[p.ListID]; ok {
							if cfg, fok := lvls[p.ListLevel]; fok {
								t, st := htmlListStyleFromWordFormat(cfg.format)
								if t != "" {
									tag = t
									styleType = st
								}
								if cfg.start > 0 {
									startNum = cfg.start
								}
							}
						}
					}
					if p.ListID == 0 && strings.TrimSpace(p.ListLabel) != "" {
						emitManualPrefix = true
						li := strings.TrimSpace(p.ListLabel)
						if r := rune(li[0]); unicode.IsDigit(r) {
							tag = "ol"
						}
					} else if styleType == "" && strings.TrimSpace(p.ListLabel) != "" {
						li := strings.TrimSpace(p.ListLabel)
						if r := rune(li[0]); unicode.IsDigit(r) {
							tag = "ol"
							styleType = "decimal"
						}
					}
					listW.beginItem(tag, max(p.ListLevel, 0), styleType, p.ListID, startNum, pStyle.String())
					emitBookmarks(dst)
					if emitManualPrefix {
						_, _ = dst.WriteString(html.EscapeString(p.ListLabel))
					}
					if err := renderRuns(dst, p.Runs, false, false); err != nil {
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
					if err := renderParaRunsSplitBlocks(dst, p.Runs, pStyle.String(), p.Bookmarks); err != nil {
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
							if err := renderParaRunsSplitBlocks(dst, blk.SDT.Runs, "", nil); err != nil {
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
		} else if hasVis(firstHF) {
			chosen = firstHF
		} else if hasVis(evenHF) {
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
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false)
	return bw.Flush()
}

// htmlWriteXLSXFlowCore 直接消费Workbook原生模型输出对标Excel实机的流式HTML5（单表洁净无脚本、多表切换标签栏、无256列硬限完整合并、富样式/图表SVG/控件/透视表/批注双向锚点）
// 入参: ctx 取消上下文, wb Excel工作簿模型, snap 流式快照, selected 选中页索引切片, partialPages 是否选页导出, title 生效标题, lang 语言标识, gen 生成器标识, opts HTML导出选项, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存, w 目标输出流
// 返回: error 导出或取消错误
func htmlWriteXLSXFlowCore(ctx context.Context, wb *Workbook, snap *htmlFlowSnapshot, selected []int, partialPages bool, title, lang, gen string, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache, w io.Writer) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	l10n := htmlStringsForLang(lang)
	th := themeDataFromPublic(wb.Theme)
	if th == nil {
		th = builtinDefaultTheme
	}
	selectedSheetSet := make(map[int]bool)
	if partialPages {
		for _, p := range selected {
			if p >= 0 && p < len(snap.xlsxPageSheetIdx) {
				selectedSheetSet[snap.xlsxPageSheetIdx[p]] = true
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
	var feats htmlFlowFeatures
	feats.hasTable = true
	feats.hasSheetTabs = multiSheet
	feats.isPureSheet = !multiSheet
	feats.embed = opts.Embed
	feats.sheetCount = len(visSheets)
	feats.fontFaceCSS = htmlBuildEmbeddedFontFaceCSS(effFonts)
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
	for pos, si := range visSheets {
		if err := ctx.Err(); err != nil {
			return err
		}
		sh := wb.Sheets[si]
		if si < len(snap.xlsxSheets) {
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
		for _, hdr := range []string{hf.OddHeader, hf.FirstHeader} {
			if txt := strings.TrimSpace(hdr); txt != "" {
				feats.hasHeaderFooter = true
				_, _ = bodyW.WriteString(`<header class="oox-header">`)
				_, _ = bodyW.WriteString(html.EscapeString(txt))
				_, _ = bodyW.WriteString(`</header>`)
				break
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
		for rIdx, cols := range sh.Rows {
			if err := ctx.Err(); err != nil {
				return err
			}
			if rIdx < 0 || sh.HiddenRows[rIdx] {
				continue
			}
			for cIdx, cell := range cols {
				if cIdx < 0 || sh.HiddenCols[cIdx] {
					continue
				}
				if strings.TrimSpace(cellDisplayText(cell)) != "" || cell.Image != nil || cell.IsCheckbox || len(commentAt[[2]int{rIdx, cIdx}]) > 0 {
					activeRowSet[rIdx] = true
					activeColSet[cIdx] = true
					if rIdx > maxRow {
						maxRow = rIdx
					}
					if cIdx > maxCol {
						maxCol = cIdx
					}
				}
			}
		}
		if opts.IncludeNotes {
			for key := range commentAt {
				if key[0] >= 0 && key[1] >= 0 && !sh.HiddenRows[key[0]] && !sh.HiddenCols[key[1]] {
					activeRowSet[key[0]] = true
					activeColSet[key[1]] = true
					if key[0] > maxRow {
						maxRow = key[0]
					}
					if key[1] > maxCol {
						maxCol = key[1]
					}
				}
			}
		}
		const maxSparseGap = 8
		const maxExpandMergeSpan = 16
		if maxRow >= 0 && maxCol >= 0 {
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
				if mr.EndRow-mr.StartRow <= maxExpandMergeSpan {
					for rr := mr.StartRow; rr <= mr.EndRow; rr++ {
						if !sh.HiddenRows[rr] {
							activeRowSet[rr] = true
						}
					}
				} else if !sh.HiddenRows[mr.StartRow] {
					activeRowSet[mr.StartRow] = true
				}
				if mr.EndCol-mr.StartCol <= maxExpandMergeSpan {
					for cc := mr.StartCol; cc <= mr.EndCol; cc++ {
						if !sh.HiddenCols[cc] {
							activeColSet[cc] = true
						}
					}
				} else if !sh.HiddenCols[mr.StartCol] {
					activeColSet[mr.StartCol] = true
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
			visibleRows := make([]int, 0, len(actRows))
			for i, r := range actRows {
				if i == 0 && r > 0 && r <= maxSparseGap {
					for k := 0; k < r; k++ {
						if !sh.HiddenRows[k] {
							visibleRows = append(visibleRows, k)
						}
					}
				} else if i > 0 && r-actRows[i-1]-1 > 0 && r-actRows[i-1]-1 <= maxSparseGap {
					for k := actRows[i-1] + 1; k < r; k++ {
						if !sh.HiddenRows[k] {
							visibleRows = append(visibleRows, k)
						}
					}
				}
				visibleRows = append(visibleRows, r)
			}
			visibleCols := make([]int, 0, len(actCols))
			for i, c := range actCols {
				if i == 0 && c > 0 && c <= maxSparseGap {
					for k := 0; k < c; k++ {
						if !sh.HiddenCols[k] {
							visibleCols = append(visibleCols, k)
						}
					}
				} else if i > 0 && c-actCols[i-1]-1 > 0 && c-actCols[i-1]-1 <= maxSparseGap {
					for k := actCols[i-1] + 1; k < c; k++ {
						if !sh.HiddenCols[k] {
							visibleCols = append(visibleCols, k)
						}
					}
				}
				visibleCols = append(visibleCols, c)
			}
			if len(visibleRows) > 0 && len(visibleCols) > 0 {
				type xlsxMergeSpan struct {
					r0, r1, c0, c1 int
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
					rawSpans = append(rawSpans, xlsxMergeSpan{r0: r0, r1: r1, c0: c0, c1: c1})
				}
				sort.Slice(rawSpans, func(a, b int) bool {
					if rawSpans[a].r0 != rawSpans[b].r0 {
						return rawSpans[a].r0 < rawSpans[b].r0
					}
					return rawSpans[a].c0 < rawSpans[b].c0
				})
				mergeSpans := make([]xlsxMergeSpan, 0, len(rawSpans))
				mergeMaster := make(map[[2]int][2]int, len(rawSpans))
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
				}
				_, _ = bodyW.WriteString(`<div class="oox-table-wrap"><table class="oox-table oox-table-xlsx">`)
				if len(sh.ColWidths) > 0 {
					_, _ = bodyW.WriteString(`<colgroup>`)
					for _, c := range visibleCols {
						if cw, ok := sh.ColWidths[c]; ok && cw > 0 && isFiniteFloat(cw) {
							fmt.Fprintf(bodyW, `<col style="min-width:%.1fpt">`, cw)
						} else {
							_, _ = bodyW.WriteString(`<col>`)
						}
					}
					_, _ = bodyW.WriteString(`</colgroup>`)
				}
				hasHeader := len(visibleRows) > 1
				headerCrossesBody := false
				if hasHeader {
					for _, sp := range mergeSpans {
						if sp.r0 == 0 && sp.r1 >= 1 {
							headerCrossesBody = true
							break
						}
						if sp.r0 > 0 {
							break
						}
					}
				}
				nextMergeIdx := 0
				var activeMerges []xlsxMergeSpan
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
					_, _ = bodyW.WriteString(`<tr`)
					if rh, ok := sh.RowHeights[r]; ok && rh > 0 && isFiniteFloat(rh) {
						fmt.Fprintf(bodyW, ` style="height:%spt"`, htmlFormatPt(rh))
					}
					_ = bodyW.WriteByte('>')
					tag := "td"
					if asHeader {
						tag = "th"
					}
					colMap := sh.Rows[r]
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
						cell := colMap[c]
						_, _ = bodyW.WriteString(`<` + tag)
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
						hasCellFill := st != nil && st.FillColor != nil && st.FillColor.A > 0
						var css strings.Builder
						if st != nil {
							if hasCellFill {
								css.WriteString("background-color:")
								css.WriteString(svgHexColor(*st.FillColor))
								css.WriteByte(';')
							}
							if st.FontColor != nil && st.FontColor.A > 0 && (hasCellFill || st.FontColor.R > 0.02 || st.FontColor.G > 0.02 || st.FontColor.B > 0.02) {
								css.WriteString("color:")
								css.WriteString(svgHexColor(*st.FontColor))
								css.WriteByte(';')
							}
							if st.FontSize > 0 && isFiniteFloat(st.FontSize) && math.Abs(st.FontSize-11.0) > 0.5 {
								css.WriteString("font-size:")
								css.WriteString(htmlFormatPt(st.FontSize))
								css.WriteString("pt;")
							}
							if fam := strings.TrimSpace(st.FontFamily); fam != "" && !strings.EqualFold(fam, wb.NormalFontFamily) && !strings.EqualFold(fam, "Calibri") {
								if safeFam := htmlCSSFontFamilyValue(fam, cell.Text); safeFam != "" {
									css.WriteString("font-family:")
									css.WriteString(html.EscapeString(safeFam))
									css.WriteByte(';')
								}
							}
							if st.Bold && !asHeader {
								css.WriteString("font-weight:700;")
							}
							if st.Italic {
								css.WriteString("font-style:italic;")
							}
							if st.Underline && st.Strikeout {
								css.WriteString("text-decoration:underline line-through;")
							} else if st.Underline {
								css.WriteString("text-decoration:underline;")
							} else if st.Strikeout {
								css.WriteString("text-decoration:line-through;")
							}
							if al := htmlParagraphAlignCSS(st.HAlign); al != "" {
								css.WriteString("text-align:")
								css.WriteString(al)
								css.WriteByte(';')
							} else if cell.Type == CellNumber && !asHeader {
								css.WriteString("text-align:right;")
							}
							if va := htmlVAlignCSS(st.VAlign); va != "" {
								css.WriteString("vertical-align:")
								css.WriteString(va)
								css.WriteByte(';')
							}
							sideNames := [4]string{"border-top", "border-right", "border-bottom", "border-left"}
							for bi := 0; bi < 4; bi++ {
								if bc := htmlCellBorderToCSS(st.Borders[bi]); bc != "" {
									css.WriteString(sideNames[bi])
									css.WriteByte(':')
									css.WriteString(bc)
									css.WriteByte(';')
								}
							}
						} else if cell.Type == CellNumber && !asHeader {
							css.WriteString("text-align:right;")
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
						} else {
							href := sanitizeSVGLinkURI(cell.LinkURI)
							if href != "" {
								_, _ = bodyW.WriteString(`<a href="`)
								_, _ = bodyW.WriteString(html.EscapeString(href))
								_ = bodyW.WriteByte('"')
								lowH := strings.ToLower(href)
								if strings.HasPrefix(lowH, "http://") || strings.HasPrefix(lowH, "https://") {
									_, _ = bodyW.WriteString(` target="_blank" rel="noopener noreferrer"`)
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
									if strings.EqualFold(rt.VertAlign, "superscript") {
										_, _ = bodyW.WriteString(`<sup>`)
									} else if strings.EqualFold(rt.VertAlign, "subscript") {
										_, _ = bodyW.WriteString(`<sub>`)
									}
									_, _ = bodyW.WriteString(strings.ReplaceAll(html.EscapeString(rt.Text), "\n", "<br>"))
									if strings.EqualFold(rt.VertAlign, "subscript") {
										_, _ = bodyW.WriteString(`</sub>`)
									} else if strings.EqualFold(rt.VertAlign, "superscript") {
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
							for _, cIdx := range cIdxs {
								cid := fmt.Sprintf("cmt-%d-%d", pos, cIdx)
								rid := fmt.Sprintf("cmtref-%d-%d", pos, cIdx)
								_, _ = bodyW.WriteString(` <a id="`)
								_, _ = bodyW.WriteString(rid)
								_, _ = bodyW.WriteString(`" class="oox-cmt-mark" href="#`)
								_, _ = bodyW.WriteString(cid)
								_, _ = bodyW.WriteString(`"><sup>[`)
								_, _ = bodyW.WriteString(strconv.Itoa(cIdx + 1))
								_, _ = bodyW.WriteString(`]</sup></a>`)
							}
						}
						_, _ = bodyW.WriteString(`</` + tag + `>`)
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
					if err := emitXLSXRow(0, false); err != nil {
						return err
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
		for _, ch := range sh.Charts {
			if ch.Hidden || ch.Chart == nil {
				continue
			}
			svgSeq++
			chHTML, err := htmlRenderChartInlineSVG(ctx, ch.Chart, wb.srcPkg, "", th, ch.Width, ch.Height, ch.Name, "xch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
			if err != nil {
				return err
			}
			if chHTML != "" {
				feats.hasVector = true
				_, _ = bodyW.WriteString(chHTML)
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
		for _, ftr := range []string{hf.OddFooter, hf.FirstFooter} {
			if txt := strings.TrimSpace(ftr); txt != "" {
				feats.hasHeaderFooter = true
				_, _ = bodyW.WriteString(`<footer class="oox-footer">`)
				_, _ = bodyW.WriteString(html.EscapeString(txt))
				_, _ = bodyW.WriteString(`</footer>`)
				break
			}
		}
		var sheetRelParts map[string]bool
		if si < len(snap.xlsxSheets) {
			sheetRelParts = snap.xlsxSheets[si].relParts
		}
		if len(sheetRelParts) > 0 {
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
	if !partialPages {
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
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, feats.hasSheetTabs)
	return bw.Flush()
}

// htmlWritePPTXFlowCore 直接消费Presentation原生模型与视图页槽映射输出高保真PPTX流式语义HTML5（保留图文矢量图表表格公式音视频备注批注与隐藏页隔离）
// 入参: ctx 取消上下文, pres 演示文稿模型, snap 流式快照, selected 选中视图页索引切片, partialPages 是否选页导出, title 生效标题, lang 语言标识, gen 生成器标识, opts HTML导出选项, effFonts 字体目录, pngEnc PNG编码器, imgCache 图像缓存, w 目标输出流
// 返回: error 导出或取消错误
func htmlWritePPTXFlowCore(ctx context.Context, pres *Presentation, snap *htmlFlowSnapshot, selected []int, partialPages bool, title, lang, gen string, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache, w io.Writer) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	l10n := htmlStringsForLang(lang)
	th := themeDataFromPublic(pres.Theme)
	if th == nil {
		th = builtinDefaultTheme
	}
	var feats htmlFlowFeatures
	feats.fontFaceCSS = htmlBuildEmbeddedFontFaceCSS(effFonts)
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
	var emitSlideElems func(dst *bufio.Writer, elems []*SlideElement, slideIdx int, seenImg map[[32]byte]bool) error
	emitSlideElems = func(dst *bufio.Writer, elems []*SlideElement, slideIdx int, seenImg map[[32]byte]bool) error {
		ordered := sortSlideElementsVisualOrder(elems)
		for _, el := range ordered {
			if err := ctx.Err(); err != nil {
				return err
			}
			if el == nil || el.Hidden {
				continue
			}
			if len(el.Children) > 0 {
				childPtrs := make([]*SlideElement, len(el.Children))
				for i := range el.Children {
					childPtrs[i] = &el.Children[i]
				}
				if err := emitSlideElems(dst, childPtrs, slideIdx, seenImg); err != nil {
					return err
				}
				continue
			}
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
				chHTML, err := htmlRenderChartInlineSVG(ctx, el.Chart, pres.srcPkg, "", th, el.Bounds.Width(), el.Bounds.Height(), el.Alt, "pch"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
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
				saHTML, err := htmlRenderSmartArtInlineSVG(ctx, el.SmartArt, th, el.Bounds.Width(), el.Bounds.Height(), el.Alt, "psa"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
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
						if va := htmlVAlignCSS(cell.VAlign); va != "" {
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
							if err := emitSlideParas(dst, cell.Paragraphs, "", slideIdx, "", hasCellFill); err != nil {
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
				if len(rawData) == 0 {
					rawData = el.ImageData
					rawFmt = el.ImageFormat
				}
				if len(rawData) > 0 {
					sum := sha256.Sum256(rawData)
					seenImg[sum] = true
					if len(el.ImageData) > 0 {
						seenImg[sha256.Sum256(el.ImageData)] = true
					}
					mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, rawData, rawFmt, int(math.Round(el.Bounds.Width()*96.0/72.0)), int(math.Round(el.Bounds.Height()*96.0/72.0)), opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
					if ierr != nil {
						return ierr
					}
					htmlFlowWriteFigure(dst, mime, payload, el.Alt)
				}
				if len(el.Paragraphs) == 0 {
					continue
				}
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
				hasVisFill := el.Fill != nil && el.Fill.Kind != ScenePaintNone && (el.Fill.Kind != ScenePaintSolid || el.Fill.Color.A > 0)
				hasVisStroke := el.Stroke != nil && el.Stroke.Paint.Kind != ScenePaintNone && el.Stroke.Width > 0
				hasNonPlainGeom := el.CustomPath != nil || (el.PresetGeom != "" && el.PresetGeom != "rect" && el.PresetGeom != "textBox")
				if !el.Bounds.Empty() && (hasVisFill || hasVisStroke || hasNonPlainGeom) {
					isSimpleRect := (!hasNonPlainGeom || el.PresetGeom == "roundRect") && (!hasVisFill || el.Fill.Kind == ScenePaintSolid)
					if isSimpleRect {
						feats.hasVector = true
						hasBoxFill := hasVisFill && el.Fill.Kind == ScenePaintSolid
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
						if el.PresetGeom == "roundRect" {
							boxCSS.WriteString("border-radius:10px;")
						}
						_, _ = dst.WriteString(`<div class="oox-shape-box"`)
						if boxCSS.Len() > 0 {
							_, _ = dst.WriteString(` style="`)
							_, _ = dst.WriteString(boxCSS.String())
							_ = dst.WriteByte('"')
						}
						_ = dst.WriteByte('>')
						if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasBoxFill); err != nil {
							return err
						}
						_, _ = dst.WriteString(`</div>`)
					} else {
						bgEl := *el
						bgEl.Paragraphs = nil
						tmpScene := &PageScene{Width: max(el.Bounds.Max.X, 1), Height: max(el.Bounds.Max.Y, 1)}
						tblSeq := 0
						pptxRenderDirectElement(tmpScene, effFonts, -1, bgEl, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, nil, nil, "", nil, pres.DefaultTextStyle, &tblSeq, 0)
						var bgSVG string
						if len(tmpScene.Elements) > 0 {
							svgSeq++
							var serr error
							bgSVG, serr = htmlRenderElementsInlineSVG(ctx, tmpScene.Elements, el.Bounds, "oox-shape-svg", htmlCleanAltText(el.Alt), "psh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
							if serr != nil {
								return serr
							}
						}
						if bgSVG != "" {
							feats.hasVector = true
							_, _ = dst.WriteString(`<div class="oox-shape-visual"><div class="oox-shape-bg">`)
							_, _ = dst.WriteString(bgSVG)
							_, _ = dst.WriteString(`</div><div class="oox-shape-fg">`)
							if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, hasVisFill); err != nil {
								return err
							}
							_, _ = dst.WriteString(`</div></div>`)
						} else if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, false); err != nil {
							return err
						}
					}
				} else if err := emitSlideParas(dst, el.Paragraphs, ph, slideIdx, el.LinkURI, false); err != nil {
					return err
				}
			} else if !el.Bounds.Empty() && (el.Fill != nil || el.Stroke != nil || el.PresetGeom != "" || el.CustomPath != nil || el.IsConnector) {
				tmpScene := &PageScene{Width: max(el.Bounds.Max.X, 1), Height: max(el.Bounds.Max.Y, 1)}
				tblSeq := 0
				pptxRenderDirectElement(tmpScene, effFonts, -1, *el, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, nil, nil, "", nil, pres.DefaultTextStyle, &tblSeq, 0)
				if len(tmpScene.Elements) > 0 {
					svgSeq++
					svgStr, err := htmlRenderElementsInlineSVG(ctx, tmpScene.Elements, el.Bounds, "oox-shape-svg", htmlCleanAltText(el.Alt), "psh"+strconv.Itoa(svgSeq)+"_", effFonts, pngEnc, imgCache, opts.SVGOptions.FallbackDPI)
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
		if notesTxt != "" {
			feats.hasNotes = true
			htmlFlowWriteNoteAside(bodyW, "", notesTxt)
		}
	}
	renderedSlides := 0
	for _, p := range selected {
		if err := ctx.Err(); err != nil {
			return err
		}
		var slot htmlPPTXFlowSlot
		if p >= 0 && p < len(snap.pptxSlots) {
			slot = snap.pptxSlots[p]
		} else if p >= 0 && p < len(pres.Slides) {
			slot = htmlPPTXFlowSlot{slideIdx: p, slideNum: p + 1, hidden: pres.Slides[p] != nil && pres.Slides[p].Hidden}
		} else {
			continue
		}
		if (slot.hidden && snap.pptxSkipHidden) || slot.slideIdx < 0 || slot.slideIdx >= len(pres.Slides) || pres.Slides[slot.slideIdx] == nil {
			continue
		}
		sl := pres.Slides[slot.slideIdx]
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
		slideBGStyle := ""
		if len(sl.BackgroundImage) > 0 {
			slideSeenImg[sha256.Sum256(sl.BackgroundImage)] = true
			mime, payload, ierr := htmlFlowEncodeBrowserPayloadWithDPI(ctx, sl.BackgroundImage, sl.BackgroundImageFormat, 0, 0, opts.SVGOptions.FallbackDPI, effFonts, pngEnc, imgCache)
			if ierr != nil {
				return ierr
			}
			if uri := htmlSafeCSSDataURI(mime, payload); uri != "" {
				slideBGStyle = ` style="background-image:url('` + uri + `')"`
			}
		}
		_, _ = bodyW.WriteString(`<section class="oox-flow-slide" id="slide-`)
		_, _ = bodyW.WriteString(strconv.Itoa(slot.slideNum))
		_ = bodyW.WriteByte('"')
		if slot.hidden {
			_, _ = bodyW.WriteString(` data-hidden="true"`)
		}
		_, _ = bodyW.WriteString(slideBGStyle)
		_ = bodyW.WriteByte('>')
		if err := emitSlideElems(bodyW, sl.Elements, slot.slideIdx, slideSeenImg); err != nil {
			return err
		}
		if opts.IncludeNotes {
			if !snap.pptxIncludeNotesPages {
				for part := range slot.notesParts {
					allowedPartPaths[part] = true
				}
				emitSlideNotes(sl)
			}
			emitSlideComments(sl.Comments)
		}
		for _, m := range snap.media {
			if emittedMedia[m.path] || emittedMediaHashes[sha256.Sum256(m.data)] {
				continue
			}
			for _, u := range m.usedBy {
				nu := normalizeOPCPartName(u)
				if slot.bodyParts[nu] || (opts.IncludeNotes && slot.notesParts[nu]) {
					emittedMedia[m.path] = true
					emittedMediaHashes[sha256.Sum256(m.data)] = true
					feats.hasMedia = true
					htmlWriteMediaItem(bodyW, m, "", nil, l10n)
					break
				}
			}
		}
		_, _ = bodyW.WriteString(`</section>`)
	}
	if !partialPages {
		var remainMedia []opcExtractedMedia
		for _, m := range snap.media {
			if emittedMedia[m.path] || emittedMediaHashes[sha256.Sum256(m.data)] {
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
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false)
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
	pageInfos, err := rd.pagesInfoWithFonts(ctx, effFonts)
	if err != nil {
		return nil, err
	}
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
		ranges, rErr := rd.sheetPageRangesWithFonts(ctx, effFonts)
		if rErr != nil {
			return nil, rErr
		}
		rangeByIdx := make(map[int]SheetPageRange, len(ranges))
		for _, rg := range ranges {
			rangeByIdx[rg.SheetIndex] = rg
		}
		pageSheetIdx := make([]int, len(pageInfos))
		for i, pi := range pageInfos {
			pageSheetIdx[i] = pi.SheetIndex
		}
		snap.xlsxPageSheetIdx = pageSheetIdx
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
				rg, hasRg := rangeByIdx[si]
				sp := ""
				if hasRg && rg.PartPath != "" {
					sp = rg.PartPath
				} else {
					sp = sh.srcPartPath
				}
				snap.xlsxSheets[si] = htmlXLSXFlowSheet{
					relParts: htmlFlowCollectOPCPartGraph(pkg, sp, false),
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

// renderReaderFlowHTML 基于可复用流式快照与原生文档模型将DOCX/XLSX/PPTX文档（全页或选页）高保真导出为响应式流式语义单文件HTML5
// 入参: ctx 取消上下文, rd 已打开的只读Reader, w 目标HTML输出流, opts HTML导出选项, effFonts 生效字体目录, pngEnc 安全快照PNG编码器, imgCache 图像缓存
// 返回: error 关闭、参数、取消或写入错误
func (r *Renderer) renderReaderFlowHTML(ctx context.Context, rd *Reader, w io.Writer, opts HTMLOptions, effFonts *fontCatalog, pngEnc *gfxgo.PNGEncoder, imgCache *renderImageCache) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	if !rd.acquireRead() {
		return os.ErrClosed
	}
	if rd.provider == nil {
		rd.releaseRead()
		return os.ErrClosed
	}
	totalPages, pErr := rd.provider.pageCount(ctx, effFonts)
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
	feats := htmlFlowFeatures{fontFaceCSS: htmlBuildEmbeddedFontFaceCSS(effFonts)}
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
	htmlFlowWriteDocumentTailWithOpts(bw, feats.hasOutline, false)
	return bw.Flush()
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
					if pi.Hidden {
						continue
					}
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
			collectSlideComments := func(list []SlideComment) []string {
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
					m.Notes = sl.Notes
					m.Comments = collectSlideComments(sl.Comments)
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
				fixedMeta := make([]HTMLSlideMeta, len(selected))
				switch rd.Format() {
				case FormatDOCX:
					if doc, derr := rd.WordContext(ctx); derr == nil && doc != nil {
						for _, cm := range doc.Comments {
							txt := strings.TrimSpace(docxStructuredBlocksPlainText(cm.Blocks, doc.RevisionMode))
							if txt == "" {
								continue
							}
							line := txt
							if a := strings.TrimSpace(cm.Author); a != "" {
								line = a + ": " + txt
							}
							pg := max(cm.Page, 0)
							targetIdx := -1
							for i, origP := range selected {
								if origP == pg {
									targetIdx = i
									break
								}
							}
							if targetIdx < 0 && !partialPages && len(fixedMeta) > 0 {
								targetIdx = min(max(pg, 0), len(fixedMeta)-1)
							}
							if targetIdx >= 0 && targetIdx < len(fixedMeta) {
								fixedMeta[targetIdx].Comments = append(fixedMeta[targetIdx].Comments, line)
							}
						}
					}
				case FormatXLSX:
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
		return htmlWriteScenesFlowCore(ctx, scenes, meta, outlines, pageRemap, w, effOpts, effFonts, pngEnc, imgCache)
	}
	return htmlWriteDocumentCoreWithMedia(ctx, scenes, meta, outlines, pageRemap, extractedMedia, w, effOpts, effFonts, warn, pngEnc, imgCache)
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
