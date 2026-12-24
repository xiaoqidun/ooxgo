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
	"errors"
	"fmt"
	"image"
	"image/draw"
	"io"
	"math"
	"os"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"unsafe"

	"github.com/xiaoqidun/gfxgo"
	"github.com/xiaoqidun/gfxgo/svg"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// 默认光栅DPI、SVG浮点精度、JPEG压缩质量、图像特效并行阈值与渲染图像缓存预算常量
const (
	defaultRenderDPI             = 96.0
	defaultSVGPrecision          = 3
	defaultJPEGQuality           = 90
	syntheticItalicSkew          = 0.22
	syntheticBoldRatio           = 0.032
	imageEffectParallelMinPixels = 32768
	renderImageCacheMaxBytes     = 128 << 20
	renderImageCacheMaxBitmaps   = 512
	renderImageCacheMaxPatterns  = 256
	renderImageCacheMaxSVGs      = 128
	renderImageCacheMaxFaces     = 128
	maxSceneGroupRecursionDepth  = 256
	maxEffectGroupRecursionDepth = 8
)

// 东亚竖排标点旋转与定位修正模式枚举
const (
	vertPunctNormal vertPunctKind = iota
	vertPunctRotate90
	vertPunctTopRight
)

// dmlPatternBits 定义全部54种ECMA-376预置图案填充的8x8标准像素位掩码（涵盖48种Office常用图案及扩展变体）
var dmlPatternBits = map[string][8]uint8{
	"pct5":       {0x80, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x00},
	"pct10":      {0x80, 0x00, 0x08, 0x00, 0x80, 0x00, 0x08, 0x00},
	"pct20":      {0x88, 0x00, 0x22, 0x00, 0x88, 0x00, 0x22, 0x00},
	"pct25":      {0xAA, 0x00, 0x55, 0x00, 0xAA, 0x00, 0x55, 0x00},
	"pct30":      {0xAA, 0x44, 0xAA, 0x11, 0xAA, 0x44, 0xAA, 0x11},
	"pct40":      {0xAA, 0x55, 0xAA, 0x22, 0xAA, 0x55, 0xAA, 0x88},
	"pct50":      {0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55},
	"pct60":      {0x55, 0xAA, 0x55, 0xDD, 0x55, 0xAA, 0x55, 0x77},
	"pct70":      {0x55, 0xBB, 0x55, 0xEE, 0x55, 0xBB, 0x55, 0xEE},
	"pct75":      {0x55, 0xFF, 0xAA, 0xFF, 0x55, 0xFF, 0xAA, 0xFF},
	"pct80":      {0x77, 0xFF, 0xDD, 0xFF, 0x77, 0xFF, 0xDD, 0xFF},
	"pct90":      {0x7F, 0xFF, 0xF7, 0xFF, 0x7F, 0xFF, 0xF7, 0xFF},
	"horz":       {0xFF, 0x00, 0x00, 0x00, 0xFF, 0x00, 0x00, 0x00},
	"ltHorz":     {0xFF, 0x00, 0x00, 0x00, 0xFF, 0x00, 0x00, 0x00},
	"dkHorz":     {0xFF, 0xFF, 0x00, 0x00, 0xFF, 0xFF, 0x00, 0x00},
	"narHorz":    {0xFF, 0x00, 0xFF, 0x00, 0xFF, 0x00, 0xFF, 0x00},
	"dashHorz":   {0xF0, 0x00, 0x00, 0x00, 0x0F, 0x00, 0x00, 0x00},
	"vert":       {0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88},
	"ltVert":     {0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88},
	"dkVert":     {0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC},
	"narVert":    {0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA},
	"dashVert":   {0x80, 0x80, 0x80, 0x80, 0x08, 0x08, 0x08, 0x08},
	"dnDiag":     {0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11},
	"ltDnDiag":   {0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11},
	"dkDnDiag":   {0xCC, 0x66, 0x33, 0x99, 0xCC, 0x66, 0x33, 0x99},
	"wdDnDiag":   {0xE0, 0x70, 0x38, 0x1C, 0x0E, 0x07, 0x83, 0xC1},
	"dashDnDiag": {0x80, 0x40, 0x20, 0x10, 0x00, 0x00, 0x00, 0x00},
	"upDiag":     {0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88},
	"ltUpDiag":   {0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88},
	"dkUpDiag":   {0x33, 0x66, 0xCC, 0x99, 0x33, 0x66, 0xCC, 0x99},
	"wdUpDiag":   {0x07, 0x0E, 0x1C, 0x38, 0x70, 0xE0, 0xC1, 0x83},
	"dashUpDiag": {0x00, 0x00, 0x00, 0x00, 0x10, 0x20, 0x40, 0x80},
	"cross":      {0xFF, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80},
	"diagCross":  {0x81, 0x42, 0x24, 0x18, 0x18, 0x24, 0x42, 0x81},
	"smGrid":     {0xFF, 0x88, 0x88, 0x88, 0xFF, 0x88, 0x88, 0x88},
	"lgGrid":     {0xFF, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80},
	"dotGrid":    {0xAA, 0x80, 0x00, 0x80, 0x00, 0x80, 0x00, 0x80},
	"smCheck":    {0xCC, 0xCC, 0x33, 0x33, 0xCC, 0xCC, 0x33, 0x33},
	"lgCheck":    {0xF0, 0xF0, 0xF0, 0xF0, 0x0F, 0x0F, 0x0F, 0x0F},
	"smConfetti": {0x40, 0x04, 0x00, 0x80, 0x08, 0x20, 0x02, 0x10},
	"lgConfetti": {0xC0, 0xC0, 0x0C, 0x0C, 0x30, 0x30, 0x03, 0x03},
	"horzBrick":  {0xFF, 0x80, 0x80, 0x80, 0xFF, 0x08, 0x08, 0x08},
	"diagBrick":  {0x81, 0x42, 0x24, 0x18, 0x08, 0x04, 0x02, 0x01},
	"solidDmnd":  {0x10, 0x38, 0x7C, 0xFE, 0x7C, 0x38, 0x10, 0x00},
	"openDmnd":   {0x10, 0x28, 0x44, 0x82, 0x44, 0x28, 0x10, 0x00},
	"dotDmnd":    {0x82, 0x00, 0x28, 0x00, 0x82, 0x00, 0x28, 0x00},
	"plaid":      {0xAA, 0x55, 0xAA, 0x55, 0xF0, 0xF0, 0xF0, 0xF0},
	"sphere":     {0x38, 0x7C, 0xEE, 0xFE, 0xFE, 0x7C, 0x38, 0x00},
	"weave":      {0x88, 0x54, 0x22, 0x11, 0x28, 0x44, 0x82, 0x11},
	"divot":      {0x00, 0x40, 0x20, 0x40, 0x00, 0x04, 0x02, 0x04},
	"shingle":    {0x81, 0x41, 0x22, 0x14, 0x08, 0x10, 0x20, 0xC0},
	"wave":       {0x00, 0x38, 0x44, 0x82, 0x01, 0x38, 0x44, 0x82},
	"trellis":    {0xFF, 0x66, 0xFF, 0x99, 0xFF, 0x66, 0xFF, 0x99},
	"zigZag":     {0x81, 0x42, 0x24, 0x18, 0x81, 0x42, 0x24, 0x18},
}

// errRenderCacheFlightPanicked 表示渲染缓存singleFlight执行者发生panic导致本次并发加载中止
var errRenderCacheFlightPanicked = errors.New("render cache flight panicked")

// renderInvAlpha255LUT 预计算0..255预乘Alpha倒数表以消除逐像素解预乘浮点除法
var renderInvAlpha255LUT = func() [256]float64 {
	var t [256]float64
	for i := 1; i < 256; i++ {
		t[i] = 1.0 / float64(i)
	}
	return t
}()

// defaultSceneFontsOnce与defaultSceneFontsInst为无Reader直接渲染API惰性复用默认系统字体目录
var (
	defaultSceneFontsOnce sync.Once
	defaultSceneFontsInst *fontCatalog
)

// vertPunctKind 定义东亚竖排标点修正模式
type vertPunctKind uint8

// RenderOptions 配置OOXML页面光栅化渲染参数，Region为可选输出像素坐标系局部视口矩形（单位像素，原点左上角）
type RenderOptions struct {
	DPI        float64
	Scale      float64
	Region     *image.Rectangle
	Background *gfxgo.Color
	Workers    int
	Limits     *gfxgo.Limits
	Fonts      *FontOptions
	Warning    WarningFunc
}

// SVGOptions 配置OOXML页面矢量SVG导出参数，零值默认嵌入图像
type SVGOptions struct {
	TextAsPath  bool
	OmitImages  bool
	Precision   int
	Background  *gfxgo.Color
	FallbackDPI float64
	Fonts       *FontOptions
	Warning     WarningFunc
}

// Renderer 提供复用文档阅读器或内存页面场景、字体目录与图像解码缓存的高性能多页渲染器
// 实例需单Goroutine顺序使用，多核并行渲染请调用Fork克隆共享缓存的工作视图
type Renderer struct {
	reader     *Reader
	scenes     []*PageScene
	opts       RenderOptions
	fonts      *fontCatalog
	imgCache   *renderImageCache
	pngEncoder *gfxgo.PNGEncoder
	mu         sync.Mutex
	closed     bool
}

// cachedBitmap 保存已解码的位图零拷贝gfxgo表面、按需延迟转换的RGBA视图与原始格式信息
type cachedBitmap struct {
	surf     *gfxgo.Surface
	rgba     *image.RGBA
	rgbaOnce sync.Once
	format   string
	bytes    int64
}

// cachedSVGDoc 保存已解析的嵌入式SVG文档及视口尺寸
type cachedSVGDoc struct {
	scene *gfxgo.Scene
	w, h  float64
}

// patternCacheKey 唯一标识预置图案名称与前背景量化RGBA8颜色组合
type patternCacheKey struct {
	pattern string
	fg      uint32
	bg      uint32
}

// effectBitmapKey 唯一标识源图像哈希与图像特效参数哈希组合
type effectBitmapKey struct {
	sum [32]byte
	eff [32]byte
}

// svgCacheKey 唯一标识SVG内容摘要与字体目录标识组合
type svgCacheKey struct {
	sum           [32]byte
	fontCatalogID uint64
}

// bitmapCacheNode 表示有界字节预算LRU链表中的单个位图或特效位图缓存节点
type bitmapCacheNode struct {
	isEffect bool
	sum      [32]byte
	effKey   effectBitmapKey
	bm       *cachedBitmap
	bytes    int64
	prev     *bitmapCacheNode
	next     *bitmapCacheNode
}

// bitmapFlightCall 协调并发同键位图或特效位图解码的singleFlight等待状态
type bitmapFlightCall struct {
	done chan struct{}
	bm   *cachedBitmap
	err  error
}

// svgFlightCall 协调并发同键SVG解析的singleFlight等待状态
type svgFlightCall struct {
	done chan struct{}
	doc  *cachedSVGDoc
	err  error
}

// renderImageCache 提供跨Fork并发安全共享的有界LRU位图、特效位图、图案瓦片与SVG解码缓存
type renderImageCache struct {
	mu              sync.Mutex
	maxBytes        int64
	curBytes        int64
	head            *bitmapCacheNode
	tail            *bitmapCacheNode
	bitmaps         map[[32]byte]*bitmapCacheNode
	effectBitmaps   map[effectBitmapKey]*bitmapCacheNode
	inflightBitmaps map[[32]byte]*bitmapFlightCall
	inflightEffects map[effectBitmapKey]*bitmapFlightCall
	patterns        map[patternCacheKey]*gfxgo.Surface
	svgs            map[svgCacheKey]*cachedSVGDoc
	inflightSVGs    map[svgCacheKey]*svgFlightCall
	faceMu          sync.RWMutex
	facesByHash     map[fontBlobKey]*basefont.Face
}

// glyphFaceResolver 维护单次文本或场景渲染中的字体内容哈希解析缓存
type glyphFaceResolver struct {
	fonts     *fontCatalog
	imgCache  *renderImageCache
	lastKey   fontBlobKey
	lastFace  *basefont.Face
	hasLast   bool
	localHash map[fontBlobKey]*basefont.Face
}

// renderContext 封装页面场景编译期间的取消Context、字体目录、缓存、诊断回调、DPI缩放倍率、累计变换矩阵与组递归深度
type renderContext struct {
	ctx         context.Context
	fonts       *fontCatalog
	imgCache    *renderImageCache
	warning     WarningFunc
	scale       float64
	ctm         gfxgo.Matrix
	depth       int
	effectDepth int
}

// textStrokeDecor 描述文本单条描边类装饰线（虚线/波浪下划线等）
type textStrokeDecor struct {
	path  gfxgo.Path
	width float64
	dash  []float64
	color gfxgo.Color
}

// textColorLayer 描述COLR v0/v1彩色字形已变换到页面空间的单个填色路径层
type textColorLayer struct {
	glyphIdx      int
	path          gfxgo.Path
	color         gfxgo.Color
	useForeground bool
	alpha         float64
	paint         *ScenePaint
	clipBoxPath   gfxgo.Path
	clipGlyphPath gfxgo.Path
	compositeMode uint8
	hasComposite  bool
}

// textBitmapGlyph 描述CBDT/sbix/SVG彩色Emoji在页面空间的绘制方框与原始载荷
type textBitmapGlyph struct {
	bounds gfxgo.Rect
	data   []byte
	format string
}

// textBuildResult 汇总SceneText展开后的字形运行、单色轮廓、彩色图层、位图字形、装饰线与总边界框
type textBuildResult struct {
	glyphRuns    []gfxgo.GlyphRun
	glyphPath    gfxgo.Path
	synBoldPath  gfxgo.Path
	fillDecor    gfxgo.Path
	strokeDecors []textStrokeDecor
	colorLayers  []textColorLayer
	bitmapGlyphs []textBitmapGlyph
	bounds       gfxgo.Rect
}

// svgSceneWriter 维护单页矢量SVG序列化过程中的上下文、定义区、元素正文、诊断回调、去重编号与组递归深度状态
type svgSceneWriter struct {
	ctx            context.Context
	ctxErr         error
	prec           int
	opts           SVGOptions
	fonts          *fontCatalog
	pngEnc         *gfxgo.PNGEncoder
	fallbackDPI    float64
	warning        WarningFunc
	defs           bytes.Buffer
	body           bytes.Buffer
	nextID         int
	numBuf         [64]byte
	recursionDepth int
	effectDepth    int
}

// getDefaultSceneFonts 惰性初始化并返回脱离Reader渲染API复用的默认字体目录
// 返回: *fontCatalog 默认字体目录实例
func getDefaultSceneFonts() *fontCatalog {
	defaultSceneFontsOnce.Do(func() {
		defaultSceneFontsInst = newFontCatalogWithOptions(FontOptions{}, nil)
	})
	return defaultSceneFontsInst
}

// resolveStandaloneFonts 为无Reader直接渲染API解析生效的字体目录与诊断回调
// 入参: overrideFonts 可选字体配置指针, warn 可选诊断回调
// 返回: *fontCatalog 生效字体目录, WarningFunc 生效诊断回调
func resolveStandaloneFonts(overrideFonts *FontOptions, warn WarningFunc) (*fontCatalog, WarningFunc) {
	if overrideFonts != nil {
		return newFontCatalogWithOptions(cloneFontOptions(*overrideFonts), warn), warn
	}
	if warn != nil {
		return newFontCatalogWithOptions(FontOptions{}, warn), warn
	}
	return getDefaultSceneFonts(), nil
}

// NewRenderer 基于已打开的OOXML阅读器构造可复用多页渲染器
// 入参: reader 已打开的OOXML只读阅读器, opts 默认页面渲染选项
// 返回: *Renderer 多页渲染器实例, error 参数或关闭状态错误
func NewRenderer(reader *Reader, opts RenderOptions) (*Renderer, error) {
	if reader == nil {
		return nil, fmt.Errorf("%w: nil reader", ErrNilArgument)
	}
	if reader.isClosed() {
		return nil, os.ErrClosed
	}
	fonts, _ := resolveRenderFonts(reader.fonts, reader.fontOpts, reader.warning, opts)
	return &Renderer{
		reader:     reader,
		opts:       opts,
		fonts:      fonts,
		imgCache:   newRenderImageCache(),
		pngEncoder: gfxgo.NewPNGEncoder(),
	}, nil
}

// NewRendererFromScenes 基于内存PageScene切片构造脱离Reader的多页渲染器，复用图像解码与字体缓存并支持并发批量渲染
// 入参: scenes 页面矢量语义场景切片, opts 默认页面渲染选项
// 返回: *Renderer 多页渲染器实例, error 参数无效错误
func NewRendererFromScenes(scenes []*PageScene, opts RenderOptions) (*Renderer, error) {
	cp := make([]*PageScene, len(scenes))
	for i, s := range scenes {
		if s == nil {
			return nil, fmt.Errorf("%w: nil page scene at index %d", ErrNilArgument, i)
		}
		cp[i] = s
	}
	fonts, _ := resolveStandaloneFonts(opts.Fonts, opts.Warning)
	return &Renderer{
		scenes:     cp,
		opts:       opts,
		fonts:      fonts,
		imgCache:   newRenderImageCache(),
		pngEncoder: gfxgo.NewPNGEncoder(),
	}, nil
}

// RenderScene 脱离Reader直接将内存PageScene光栅化为*image.RGBA图像
// 入参: ctx 取消Context, scene 页面矢量语义场景, opts 渲染选项
// 返回: *image.RGBA 光栅化像素图像, error 参数、取消或渲染错误
func RenderScene(ctx context.Context, scene *PageScene, opts RenderOptions) (*image.RGBA, error) {
	if scene == nil {
		return nil, fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn := resolveStandaloneFonts(opts.Fonts, opts.Warning)
	return renderSceneToRGBACore(ctx, scene, opts, fonts, warn, newRenderImageCache())
}

// RenderScenePNG 脱离Reader直接将内存PageScene流式分带渲染并编码为无损PNG
// 入参: ctx 取消Context, scene 页面矢量语义场景, w 目标PNG输出流, opts 渲染选项
// 返回: error 参数、取消、渲染或写入错误
func RenderScenePNG(ctx context.Context, scene *PageScene, w io.Writer, opts RenderOptions) error {
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn := resolveStandaloneFonts(opts.Fonts, opts.Warning)
	return renderSceneToPNGCore(ctx, scene, w, opts, fonts, warn, newRenderImageCache(), gfxgo.NewPNGEncoder())
}

// RenderSceneJPEG 脱离Reader直接将内存PageScene流式分带渲染并编码为白底JPEG
// 入参: ctx 取消Context, scene 页面矢量语义场景, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值采用默认值), opts 渲染选项
// 返回: error 参数、取消、渲染或写入错误
func RenderSceneJPEG(ctx context.Context, scene *PageScene, w io.Writer, quality int, opts RenderOptions) error {
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn := resolveStandaloneFonts(opts.Fonts, opts.Warning)
	return renderSceneToJPEGCore(ctx, scene, w, quality, opts, fonts, warn, newRenderImageCache())
}

// RenderSceneSVG 脱离Reader直接将内存PageScene导出为高精度矢量SVG文档
// 入参: ctx 取消Context, scene 页面矢量语义场景, w 目标SVG输出流, opts SVG导出选项
// 返回: error 参数、取消或写入错误
func RenderSceneSVG(ctx context.Context, scene *PageScene, w io.Writer, opts SVGOptions) error {
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn := resolveStandaloneFonts(opts.Fonts, opts.Warning)
	return renderSceneToSVGCore(ctx, scene, w, opts, fonts, warn, gfxgo.NewPNGEncoder())
}

// extractPageTextFromScene 从页面场景提取结构化文本供Reader.PageText与Renderer.PageText共享复用
// 入参: scene 目标页面场景
// 返回: *PageText 结构化页面文本
func extractPageTextFromScene(scene *PageScene) *PageText {
	if scene == nil {
		return &PageText{}
	}
	return scene.ExtractPageText()
}

// resolveOverrideFonts 按覆盖字体选项与诊断回调决定复用基准目录或派生新的字体目录
// 入参: base 基准字体目录, baseOpts 基准字体选项, baseWarn 基准诊断回调, overrideFonts 覆盖字体选项指针, overrideWarn 覆盖诊断回调, createOnWarnOnly 无基准目录且仅覆盖诊断时是否新建字体目录
// 返回: *fontCatalog 生效的字体目录, WarningFunc 生效的诊断回调函数
func resolveOverrideFonts(base *fontCatalog, baseOpts FontOptions, baseWarn WarningFunc, overrideFonts *FontOptions, overrideWarn WarningFunc, createOnWarnOnly bool) (*fontCatalog, WarningFunc) {
	warn := overrideWarn
	if warn == nil {
		warn = baseWarn
	}
	if overrideFonts != nil {
		eff := cloneFontOptions(*overrideFonts)
		if base != nil {
			return base.cloneWithOptions(eff, warn), warn
		}
		return newFontCatalogWithOptions(eff, warn), warn
	}
	if overrideWarn != nil {
		if base != nil {
			return base.cloneWithOptions(baseOpts, warn), warn
		}
		if createOnWarnOnly {
			return newFontCatalogWithOptions(cloneFontOptions(baseOpts), warn), warn
		}
	}
	return base, warn
}

// resolveRenderFonts 根据基准字体目录与RenderOptions决定复用或派生新的字体目录与有效诊断回调
// 入参: base 基准字体目录, baseOpts 基准字体选项, baseWarn 基准诊断回调, opts 本次渲染选项
// 返回: *fontCatalog 生效的字体目录, WarningFunc 生效的诊断回调函数
func resolveRenderFonts(base *fontCatalog, baseOpts FontOptions, baseWarn WarningFunc, opts RenderOptions) (*fontCatalog, WarningFunc) {
	return resolveOverrideFonts(base, baseOpts, baseWarn, opts.Fonts, opts.Warning, true)
}

// resolveSVGFonts 根据基准字体目录与SVGOptions决定复用或派生新的字体目录与有效诊断回调
// 入参: base 基准字体目录, baseOpts 基准字体选项, baseWarn 基准诊断回调, opts SVG导出选项
// 返回: *fontCatalog 生效的字体目录, WarningFunc 生效的诊断回调函数
func resolveSVGFonts(base *fontCatalog, baseOpts FontOptions, baseWarn WarningFunc, opts SVGOptions) (*fontCatalog, WarningFunc) {
	return resolveOverrideFonts(base, baseOpts, baseWarn, opts.Fonts, opts.Warning, false)
}

// newRenderImageCache 创建并发安全且带字节预算LRU与singleFlight去重的渲染图像与图案瓦片缓存
// 返回: *renderImageCache 图像与图案解码缓存实例
func newRenderImageCache() *renderImageCache {
	return &renderImageCache{
		maxBytes:        renderImageCacheMaxBytes,
		bitmaps:         make(map[[32]byte]*bitmapCacheNode),
		effectBitmaps:   make(map[effectBitmapKey]*bitmapCacheNode),
		inflightBitmaps: make(map[[32]byte]*bitmapFlightCall),
		inflightEffects: make(map[effectBitmapKey]*bitmapFlightCall),
		patterns:        make(map[patternCacheKey]*gfxgo.Surface),
		svgs:            make(map[svgCacheKey]*cachedSVGDoc),
		inflightSVGs:    make(map[svgCacheKey]*svgFlightCall),
	}
}

// surfaceToRGBA 将任意像素格式的gfxgo.Surface转换为预乘*image.RGBA（RGBA8格式零拷贝直出）
// 入参: surf 源gfxgo像素表面
// 返回: *image.RGBA 预乘RGBA图像，空表面返回nil
func surfaceToRGBA(surf *gfxgo.Surface) *image.RGBA {
	if surf == nil {
		return nil
	}
	if rgba := surf.AsRGBA(); rgba != nil {
		return rgba
	}
	img := surf.ToImage()
	if img == nil {
		return nil
	}
	if rgba, ok := img.(*image.RGBA); ok {
		return rgba
	}
	b := img.Bounds()
	dst := image.NewRGBA(image.Rect(0, 0, b.Dx(), b.Dy()))
	draw.Draw(dst, dst.Bounds(), img, b.Min, draw.Src)
	return dst
}

// decodeBitmapDirect 优先使用gfxgo直解PNG/JPEG至Surface并支持EXIF方向校正，其余格式无缝回退baseimg.Decode
// 入参: ctx 取消Context, data 位图原始编码字节
// 返回: *cachedBitmap 解码后的缓存位图条目, error 解码或取消错误
func decodeBitmapDirect(ctx context.Context, data []byte) (*cachedBitmap, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	format := baseimg.Detect(data)
	switch format {
	case "png":
		if surf, err := gfxgo.DecodePNGToSurfaceContext(ctx, data); err == nil && surf != nil {
			return &cachedBitmap{
				surf:   surf,
				rgba:   surf.AsRGBA(),
				format: "png",
				bytes:  max(int64(len(surf.Data)), 64),
			}, nil
		} else if ctx.Err() != nil {
			return nil, ctx.Err()
		}
	case "jpeg":
		orient := baseimg.JPEGOrientation(data)
		if surf, err := gfxgo.DecodeJPEGToSurfaceContext(ctx, data, gfxgo.JPEGDecodeOptions{}); err == nil && surf != nil {
			if orient >= 2 && orient <= 8 {
				rgba := surfaceToRGBA(surf)
				if rgba != nil {
					rotated := baseimg.ApplyOrientationRGBA(rgba, orient)
					if rotSurf, serr := gfxgo.SurfaceFromRGBA(rotated, gfxgo.SRGB()); serr == nil && rotSurf != nil {
						return &cachedBitmap{
							surf:   rotSurf,
							rgba:   rotated,
							format: "jpeg",
							bytes:  max(int64(len(rotSurf.Data)), 64),
						}, nil
					}
				}
			} else {
				return &cachedBitmap{
					surf:   surf,
					rgba:   surf.AsRGBA(),
					format: "jpeg",
					bytes:  max(int64(len(surf.Data)), 64),
				}, nil
			}
		} else if ctx.Err() != nil {
			return nil, ctx.Err()
		}
	}
	rgba, info, err := baseimg.Decode(data)
	if err != nil {
		return nil, err
	}
	surf, err := gfxgo.SurfaceFromRGBA(rgba, gfxgo.SRGB())
	if err != nil {
		return nil, err
	}
	return &cachedBitmap{
		surf:   surf,
		rgba:   rgba,
		format: info.Format,
		bytes:  max(int64(len(surf.Data)), 64),
	}, nil
}

// packColorRGBA8 将非预乘gfxgo.Color量化打包为32位缓存键值
// 入参: c 非预乘颜色值
// 返回: uint32 打包后的RGBA8键值
func packColorRGBA8(c gfxgo.Color) uint32 {
	r := uint32(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint32(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint32(math.Round(clamp01(float64(c.B)) * 255.0))
	a := uint32(math.Round(clamp01(float64(c.A)) * 255.0))
	return r | g<<8 | b<<16 | a<<24
}

// hashImageEffects 为SceneImageEffects计算确定性SHA-256摘要用于特效位图缓存索引
// 入参: eff 图像色彩特效配置
// 返回: [32]byte 确定性SHA-256摘要
func hashImageEffects(eff *SceneImageEffects) [32]byte {
	var buf bytes.Buffer
	writeF := func(v float64) {
		var b [8]byte
		binary.LittleEndian.PutUint64(b[:], math.Float64bits(v))
		buf.Write(b[:])
	}
	writeB := func(v bool) {
		if v {
			buf.WriteByte(1)
		} else {
			buf.WriteByte(0)
		}
	}
	writeBPtr := func(v *bool) {
		if v == nil {
			buf.WriteByte(0)
			return
		}
		if *v {
			buf.WriteByte(2)
		} else {
			buf.WriteByte(1)
		}
	}
	writeC := func(c *gfxgo.Color) {
		if c == nil {
			buf.WriteByte(0)
			return
		}
		buf.WriteByte(1)
		var b [4]byte
		binary.LittleEndian.PutUint32(b[:], packColorRGBA8(*c))
		buf.Write(b[:])
	}
	writeS := func(s string) {
		var b [4]byte
		binary.LittleEndian.PutUint32(b[:], uint32(len(s)))
		buf.Write(b[:])
		buf.WriteString(s)
	}
	writeF(eff.AlphaModFix)
	writeB(eff.HasAlphaMod)
	writeF(eff.Luminance)
	writeF(eff.Contrast)
	writeB(eff.Grayscale)
	writeF(eff.BiLevel)
	writeB(eff.HasBiLevel)
	writeC(eff.ColorFrom)
	writeC(eff.ColorTo)
	writeC(eff.ColorKeyHigh)
	writeB(eff.HasDuotone)
	if eff.HasDuotone {
		c0, c1 := eff.Duotone[0], eff.Duotone[1]
		writeC(&c0)
		writeC(&c1)
	}
	writeC(eff.ColorReplace)
	writeB(eff.ColorMatrix != nil)
	if eff.ColorMatrix != nil {
		for _, v := range eff.ColorMatrix {
			writeF(v)
		}
	}
	writeB(eff.HasTint)
	writeF(eff.TintHue)
	writeF(eff.TintAmt)
	writeB(eff.HasHSL)
	writeF(eff.HSLHue)
	writeF(eff.HSLSat)
	writeF(eff.HSLLum)
	writeF(eff.BlurRadius)
	writeBPtr(eff.BlurGrow)
	writeS(eff.FillOverlayBlend)
	writeC(eff.FillOverlayColor)
	writeB(eff.HasAlphaBiLevel)
	writeF(eff.AlphaBiLevel)
	writeB(eff.AlphaInv)
	writeB(eff.HasAlphaRepl)
	writeF(eff.AlphaRepl)
	writeB(eff.AlphaCeiling)
	writeB(eff.AlphaFloor)
	writeB(eff.HasBrightContrast)
	writeF(eff.Brightness)
	writeF(eff.ImgContrast)
	writeB(eff.HasSaturation)
	writeF(eff.Saturation)
	writeB(eff.HasColorTemp)
	writeF(eff.ColorTemp)
	writeB(eff.HasSharpenSoften)
	writeF(eff.SharpenSoften)
	writeB(eff.HasBgRemoval)
	writeF(eff.BgRemovalRect.Min.X)
	writeF(eff.BgRemovalRect.Min.Y)
	writeF(eff.BgRemovalRect.Max.X)
	writeF(eff.BgRemovalRect.Max.Y)
	writeS(eff.ArtisticEffect)
	writeF(eff.ArtisticTrans)
	writeF(eff.ArtisticRadius)
	writeF(eff.ArtisticAmount)
	writeF(eff.ArtisticScale)
	writeF(eff.ArtisticCrackSpace)
	return sha256.Sum256(buf.Bytes())
}

// hasPixelImageEffects 判断SceneImageEffects是否包含需要像素重算或卷积滤波的色彩、透明与艺术特效
// 入参: eff 图像特效配置
// 返回: bool 是否需要执行像素级处理
func hasPixelImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	return eff.HasAlphaMod || eff.AlphaModFix > 0 || eff.Luminance != 0 || eff.Contrast != 0 || eff.Grayscale || eff.HasBiLevel || (eff.ColorFrom != nil && eff.ColorTo != nil) || eff.HasDuotone || eff.ColorReplace != nil || eff.ColorMatrix != nil || eff.HasTint || eff.HasHSL || eff.BlurRadius > 0 || eff.FillOverlayColor != nil || eff.HasAlphaBiLevel || eff.AlphaInv || eff.HasAlphaRepl || eff.AlphaCeiling || eff.AlphaFloor || (eff.HasBrightContrast && (eff.Brightness != 0 || eff.ImgContrast != 0)) || eff.HasSaturation || eff.HasColorTemp || (eff.HasSharpenSoften && eff.SharpenSoften != 0) || eff.HasBgRemoval || eff.ArtisticEffect != ""
}

// hasAdvancedImageEffects 判断图像特效是否包含现代调色、扩展Alpha或空间卷积艺术滤镜
// 入参: eff 图像特效配置
// 返回: bool 是否包含高级像素或空间特效
func hasAdvancedImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	return eff.ColorKeyHigh != nil || eff.ColorMatrix != nil || eff.HasTint || eff.HasHSL || eff.BlurRadius > 0 || eff.FillOverlayColor != nil || eff.HasAlphaBiLevel || eff.AlphaInv || eff.HasAlphaRepl || eff.AlphaCeiling || eff.AlphaFloor || (eff.HasBrightContrast && (eff.Brightness != 0 || eff.ImgContrast != 0)) || eff.HasSaturation || eff.HasColorTemp || (eff.HasSharpenSoften && eff.SharpenSoften != 0) || eff.HasBgRemoval || eff.ArtisticEffect != ""
}

// hasSpatialImageEffects 判断图像特效是否包含依赖邻域卷积的空间模糊、锐化或艺术滤镜
// 入参: eff 图像特效配置
// 返回: bool 是否包含空间卷积滤镜
func hasSpatialImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	return eff.BlurRadius > 0 || (eff.HasSharpenSoften && eff.SharpenSoften != 0) || eff.HasBgRemoval || eff.ArtisticEffect != ""
}

// rgbToHSLNorm 将归一化[0,1]RGB颜色转换为HSL（H为度[0,360)，S和L为[0,1]）
// 入参: r 红色分量, g 绿色分量, b 蓝色分量
// 返回: float64 色相角(度), float64 饱和度, float64 亮度
func rgbToHSLNorm(r, g, b float64) (float64, float64, float64) {
	maxV := math.Max(r, math.Max(g, b))
	minV := math.Min(r, math.Min(g, b))
	l := 0.5 * (maxV + minV)
	d := maxV - minV
	if d <= 1e-9 {
		return 0, 0, l
	}
	var s float64
	if l > 0.5 {
		s = d / (2.0 - maxV - minV)
	} else {
		s = d / (maxV + minV)
	}
	var h float64
	switch maxV {
	case r:
		h = (g - b) / d
		if g < b {
			h += 6.0
		}
	case g:
		h = (b-r)/d + 2.0
	default:
		h = (r-g)/d + 4.0
	}
	return h * 60.0, clamp01(s), clamp01(l)
}

// hslNormToRGB 将HSL（H为度，S和L为[0,1]）转换为归一化[0,1]RGB颜色
// 入参: h 色相角(度), s 饱和度, l 亮度
// 返回: float64 红色分量, float64 绿色分量, float64 蓝色分量
func hslNormToRGB(h, s, l float64) (float64, float64, float64) {
	h = math.Mod(h, 360.0)
	if h < 0 {
		h += 360.0
	}
	s = clamp01(s)
	l = clamp01(l)
	if s <= 1e-9 {
		return l, l, l
	}
	var q float64
	if l < 0.5 {
		q = l * (1.0 + s)
	} else {
		q = l + s - l*s
	}
	p := 2.0*l - q
	hk := h / 360.0
	hue2rgb := func(t float64) float64 {
		if t < 0 {
			t += 1.0
		}
		if t > 1 {
			t -= 1.0
		}
		if t < 1.0/6.0 {
			return p + (q-p)*6.0*t
		}
		if t < 0.5 {
			return q
		}
		if t < 2.0/3.0 {
			return p + (q-p)*(2.0/3.0-t)*6.0
		}
		return p
	}
	return clamp01(hue2rgb(hk + 1.0/3.0)), clamp01(hue2rgb(hk)), clamp01(hue2rgb(hk - 1.0/3.0))
}

// colorTempBalanceGains 将色温Kelvin(1500..11500)转换为相对6500K中性白点的RGB平衡增益系数
// 入参: kelvin 目标色温值(K)
// 返回: float64 红色增益, float64 绿色增益, float64 蓝色增益
func colorTempBalanceGains(kelvin float64) (float64, float64, float64) {
	k := math.Max(1500.0, math.Min(11500.0, kelvin))
	kelvinRGB := func(t float64) (float64, float64, float64) {
		tmp := t / 100.0
		var r, g, b float64
		if tmp <= 66.0 {
			r = 255.0
			g = 99.4708025861*math.Log(math.Max(tmp, 1.0)) - 161.1195681661
			if tmp <= 19.0 {
				b = 0.0
			} else {
				b = 138.5177312231*math.Log(tmp-10.0) - 305.0447927307
			}
		} else {
			r = 329.698727446 * math.Pow(tmp-60.0, -0.1332047592)
			g = 288.1221695283 * math.Pow(tmp-60.0, -0.0755148492)
			b = 255.0
		}
		return math.Max(1.0, math.Min(255.0, r)) / 255.0, math.Max(1.0, math.Min(255.0, g)) / 255.0, math.Max(1.0, math.Min(255.0, b)) / 255.0
	}
	r0, g0, b0 := kelvinRGB(6500.0)
	rk, gk, bk := kelvinRGB(k)
	return rk / r0, gk / g0, bk / b0
}

// blendFillOverlayChannel 按DrawingML fillOverlay混合模式计算单通道混合结果
// 入参: base 原图通道值, ov 覆盖色通道值, mode 混合模式名称
// 返回: float64 混合后的通道值[0,1]
func blendFillOverlayChannel(base, ov float64, mode string) float64 {
	switch mode {
	case "mult":
		return clamp01(base * ov)
	case "screen":
		return clamp01(1.0 - (1.0-base)*(1.0-ov))
	case "darken":
		return math.Min(base, ov)
	case "lighten":
		return math.Max(base, ov)
	default:
		return clamp01(ov)
	}
}

// artisticPixelHash 返回确定性伪随机[0,1]浮点用于颗粒、粉笔与水泥等艺术纹理滤镜
// 入参: x 像素横坐标, y 像素纵坐标
// 返回: float64 确定性归一化伪随机值
func artisticPixelHash(x, y int) float64 {
	u := uint32(x)*374761393 + uint32(y)*668265263
	u = (u ^ (u >> 13)) * 1274126177
	u ^= u >> 16
	return float64(u&0xFFFF) / 65535.0
}

// applyImageSpatialEffects 对已处理点滤镜的预乘RGBA图像执行模糊、锐化柔化、背景边缘扣图与艺术滤镜
// 入参: ctx 取消Context, src 源预乘RGBA图像, eff 图像特效配置
// 返回: *image.RGBA 空间滤镜处理后的预乘RGBA图像, error 取消或滤镜错误
func applyImageSpatialEffects(ctx context.Context, src *image.RGBA, eff *SceneImageEffects) (*image.RGBA, error) {
	if src == nil || !hasSpatialImageEffects(eff) {
		return src, nil
	}
	cur := src
	blurRGBA := func(in *image.RGBA, rad float64) (*image.RGBA, error) {
		if rad <= 0.1 {
			return in, nil
		}
		sf, err := gfxgo.SurfaceFromRGBA(in, gfxgo.SRGB())
		if err != nil || sf == nil {
			return in, err
		}
		outSF, err := (gfxgo.BlurFilter{Radius: rad}).Apply(ctx, sf)
		if err != nil || outSF == nil {
			return in, err
		}
		outRGBA := surfaceToRGBA(outSF)
		if outRGBA == nil {
			return in, nil
		}
		if outRGBA.Bounds().Dx() == in.Bounds().Dx() && outRGBA.Bounds().Dy() == in.Bounds().Dy() {
			return outRGBA, nil
		}
		b := in.Bounds()
		ob := outRGBA.Bounds()
		offX := (ob.Dx() - b.Dx()) / 2
		offY := (ob.Dy() - b.Dy()) / 2
		cropped := image.NewRGBA(image.Rect(0, 0, b.Dx(), b.Dy()))
		draw.Draw(cropped, cropped.Bounds(), outRGBA, image.Pt(ob.Min.X+offX, ob.Min.Y+offY), draw.Src)
		return cropped, nil
	}
	if eff.BlurRadius > 0 {
		bImg, err := blurRGBA(cur, math.Max(eff.BlurRadius*0.5, 0.5))
		if err != nil {
			return nil, err
		}
		cur = bImg
	}
	if eff.HasSharpenSoften && eff.SharpenSoften != 0 {
		amt := eff.SharpenSoften
		if amt < 0 {
			rad := math.Max(math.Min(-amt*4.0, 12.0), 0.5)
			bImg, err := blurRGBA(cur, rad)
			if err != nil {
				return nil, err
			}
			cur = bImg
		} else {
			blurred, err := blurRGBA(cur, 1.2)
			if err != nil {
				return nil, err
			}
			b := cur.Bounds()
			w, h := b.Dx(), b.Dy()
			dst := image.NewRGBA(image.Rect(0, 0, w, h))
			strength := math.Min(amt*2.4, 3.0)
			sPix, bPix, dPix := cur.Pix, blurred.Pix, dst.Pix
			err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
				for y := y0; y < y1; y++ {
					if (y-y0)&31 == 0 {
						if err := ctx.Err(); err != nil {
							return err
						}
					}
					so := y * cur.Stride
					bo := y * blurred.Stride
					do := y * dst.Stride
					for x := 0; x < w; x++ {
						i := x * 4
						sa := sPix[so+i+3]
						if sa == 0 {
							continue
						}
						aF := float64(sa) / 255.0
						for ch := 0; ch < 3; ch++ {
							sv := float64(sPix[so+i+ch]) / 255.0
							bv := float64(bPix[bo+i+ch]) / 255.0
							nv := math.Max(0, math.Min(aF, sv+strength*(sv-bv)))
							dPix[do+i+ch] = uint8(math.Round(nv * 255.0))
						}
						dPix[do+i+3] = sa
					}
				}
				return nil
			})
			if err != nil {
				return nil, err
			}
			cur = dst
		}
	}
	if eff.HasBgRemoval && !eff.BgRemovalRect.Empty() {
		b := cur.Bounds()
		w, h := b.Dx(), b.Dy()
		dst := image.NewRGBA(image.Rect(0, 0, w, h))
		copy(dst.Pix, cur.Pix)
		x0 := int(math.Floor(clamp01(eff.BgRemovalRect.Min.X) * float64(w)))
		y0 := int(math.Floor(clamp01(eff.BgRemovalRect.Min.Y) * float64(h)))
		x1 := int(math.Ceil(clamp01(eff.BgRemovalRect.Max.X) * float64(w)))
		y1 := int(math.Ceil(clamp01(eff.BgRemovalRect.Max.Y) * float64(h)))
		for y := 0; y < h; y++ {
			row := y * dst.Stride
			for x := 0; x < w; x++ {
				if x < x0 || x >= x1 || y < y0 || y >= y1 {
					o := row + x*4
					dst.Pix[o], dst.Pix[o+1], dst.Pix[o+2], dst.Pix[o+3] = 0, 0, 0, 0
				}
			}
		}
		cur = dst
	}
	if eff.ArtisticEffect != "" {
		artOut, err := applyArtisticEffectRGBA(ctx, cur, eff, blurRGBA)
		if err != nil {
			return nil, err
		}
		cur = artOut
	}
	return cur, nil
}

// applyArtisticEffectRGBA 执行Office2010+<a14:artistic*>艺术滤镜并按trans参数与原图融合
// 入参: ctx 取消Context, src 源预乘RGBA图像, eff 图像特效配置, blurRGBA 模糊辅助函数
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 取消或滤镜错误
func applyArtisticEffectRGBA(ctx context.Context, src *image.RGBA, eff *SceneImageEffects, blurRGBA func(*image.RGBA, float64) (*image.RGBA, error)) (*image.RGBA, error) {
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	if w <= 0 || h <= 0 {
		return src, nil
	}
	trans := clamp01(eff.ArtisticTrans)
	rad := eff.ArtisticRadius
	if rad <= 0 {
		rad = 4.0
	}
	name := eff.ArtisticEffect
	var filtered *image.RGBA
	var err error
	switch name {
	case "artisticBlur":
		filtered, err = blurRGBA(src, math.Max(rad*0.45, 1.0))
	case "artisticGlowDiffused":
		blurred, berr := blurRGBA(src, math.Max(rad*0.5, 1.5))
		if berr != nil {
			return nil, berr
		}
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			for y := y0; y < y1; y++ {
				so, bo, do := y*src.Stride, y*blurred.Stride, y*filtered.Stride
				for x := 0; x < w; x++ {
					i := x * 4
					sa := src.Pix[so+i+3]
					if sa == 0 {
						continue
					}
					aF := float64(sa) / 255.0
					invA := renderInvAlpha255LUT[sa]
					for ch := 0; ch < 3; ch++ {
						sv := clamp01(float64(src.Pix[so+i+ch]) * invA)
						bv := clamp01(float64(blurred.Pix[bo+i+ch]) / 255.0)
						v := clamp01(1.0 - (1.0-sv)*(1.0-bv*0.65))
						filtered.Pix[do+i+ch] = uint8(math.Round(v * aF * 255.0))
					}
					filtered.Pix[do+i+3] = sa
				}
			}
			return nil
		})
	case "artisticGrayscale", "artisticPastelsSmooth", "artisticPaintStrokes", "artisticPaintBrush", "artisticWatercolorSponge", "artisticMarker", "artisticCutout":
		baseImg := src
		if name != "artisticGrayscale" {
			baseImg, err = blurRGBA(src, math.Max(math.Min(rad*0.35, 4.0), 0.8))
			if err != nil {
				return nil, err
			}
		}
		levels := 0.0
		if name == "artisticCutout" || name == "artisticMarker" {
			levels = 5.0
		} else if name == "artisticWatercolorSponge" || name == "artisticPaintBrush" {
			levels = 8.0
		}
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			for y := y0; y < y1; y++ {
				so, do := y*baseImg.Stride, y*filtered.Stride
				for x := 0; x < w; x++ {
					i := x * 4
					sa := baseImg.Pix[so+i+3]
					if sa == 0 {
						continue
					}
					invA := renderInvAlpha255LUT[sa]
					r := clamp01(float64(baseImg.Pix[so+i]) * invA)
					g := clamp01(float64(baseImg.Pix[so+i+1]) * invA)
					bl := clamp01(float64(baseImg.Pix[so+i+2]) * invA)
					if name == "artisticGrayscale" {
						l := clamp01(0.2126*r + 0.7152*g + 0.0722*bl)
						r, g, bl = l, l, l
					} else if levels > 0 {
						r = math.Round(r*levels) / levels
						g = math.Round(g*levels) / levels
						bl = math.Round(bl*levels) / levels
					}
					aScale := float64(sa)
					filtered.Pix[do+i] = uint8(math.Round(r * aScale))
					filtered.Pix[do+i+1] = uint8(math.Round(g * aScale))
					filtered.Pix[do+i+2] = uint8(math.Round(bl * aScale))
					filtered.Pix[do+i+3] = sa
				}
			}
			return nil
		})
	case "artisticMosaicBubbles":
		block := max(2, int(math.Round(math.Min(math.Max(rad, 4.0), 24.0))))
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		for by := 0; by < h; by += block {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			ey := min(by+block, h)
			for bx := 0; bx < w; bx += block {
				ex := min(bx+block, w)
				var sr, sg, sb, sa uint64
				cnt := uint64((ey - by) * (ex - bx))
				for y := by; y < ey; y++ {
					row := y * src.Stride
					for x := bx; x < ex; x++ {
						o := row + x*4
						sr += uint64(src.Pix[o])
						sg += uint64(src.Pix[o+1])
						sb += uint64(src.Pix[o+2])
						sa += uint64(src.Pix[o+3])
					}
				}
				mr, mg, mb, ma := uint8(sr/cnt), uint8(sg/cnt), uint8(sb/cnt), uint8(sa/cnt)
				for y := by; y < ey; y++ {
					row := y * filtered.Stride
					for x := bx; x < ex; x++ {
						o := row + x*4
						filtered.Pix[o], filtered.Pix[o+1], filtered.Pix[o+2], filtered.Pix[o+3] = mr, mg, mb, ma
					}
				}
			}
		}
	case "artisticPhotocopy":
		blurred, berr := blurRGBA(src, math.Max(math.Min(rad*0.6, 6.0), 1.5))
		if berr != nil {
			return nil, berr
		}
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			for y := y0; y < y1; y++ {
				so, bo, do := y*src.Stride, y*blurred.Stride, y*filtered.Stride
				for x := 0; x < w; x++ {
					i := x * 4
					sa := src.Pix[so+i+3]
					if sa == 0 {
						continue
					}
					invA := renderInvAlpha255LUT[sa]
					lumS := 0.2126*float64(src.Pix[so+i])*invA + 0.7152*float64(src.Pix[so+i+1])*invA + 0.0722*float64(src.Pix[so+i+2])*invA
					ba := blurred.Pix[bo+i+3]
					lumB := lumS
					if ba > 0 {
						invB := renderInvAlpha255LUT[ba]
						lumB = 0.2126*float64(blurred.Pix[bo+i])*invB + 0.7152*float64(blurred.Pix[bo+i+1])*invB + 0.0722*float64(blurred.Pix[bo+i+2])*invB
					}
					v := clamp01(0.5 + (lumS-lumB)*6.5 + (lumS-0.45)*0.65)
					px := uint8(math.Round(v * float64(sa)))
					filtered.Pix[do+i], filtered.Pix[do+i+1], filtered.Pix[do+i+2], filtered.Pix[do+i+3] = px, px, px, sa
				}
			}
			return nil
		})
	case "artisticLightScreen":
		grid := max(2, int(math.Round(math.Min(math.Max(rad, 3.0), 16.0))))
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			for y := y0; y < y1; y++ {
				so, do := y*src.Stride, y*filtered.Stride
				onGridY := (y % grid) == 0
				for x := 0; x < w; x++ {
					i := x * 4
					sa := src.Pix[so+i+3]
					if sa == 0 {
						continue
					}
					invA := renderInvAlpha255LUT[sa]
					r := clamp01(float64(src.Pix[so+i]) * invA)
					g := clamp01(float64(src.Pix[so+i+1]) * invA)
					bl := clamp01(float64(src.Pix[so+i+2]) * invA)
					if onGridY || (x%grid) == 0 {
						r = clamp01(r*0.75 + 0.25)
						g = clamp01(g*0.75 + 0.25)
						bl = clamp01(bl*0.75 + 0.25)
					} else {
						r *= 0.85
						g *= 0.85
						bl *= 0.85
					}
					aScale := float64(sa)
					filtered.Pix[do+i] = uint8(math.Round(r * aScale))
					filtered.Pix[do+i+1] = uint8(math.Round(g * aScale))
					filtered.Pix[do+i+2] = uint8(math.Round(bl * aScale))
					filtered.Pix[do+i+3] = sa
				}
			}
			return nil
		})
	case "artisticFilmGrain":
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			for y := y0; y < y1; y++ {
				so, do := y*src.Stride, y*filtered.Stride
				for x := 0; x < w; x++ {
					i := x * 4
					sa := src.Pix[so+i+3]
					if sa == 0 {
						continue
					}
					invA := renderInvAlpha255LUT[sa]
					noise := (artisticPixelHash(x, y) - 0.5) * 0.28
					r := clamp01(float64(src.Pix[so+i])*invA + noise)
					g := clamp01(float64(src.Pix[so+i+1])*invA + noise)
					bl := clamp01(float64(src.Pix[so+i+2])*invA + noise)
					aScale := float64(sa)
					filtered.Pix[do+i] = uint8(math.Round(r * aScale))
					filtered.Pix[do+i+1] = uint8(math.Round(g * aScale))
					filtered.Pix[do+i+2] = uint8(math.Round(bl * aScale))
					filtered.Pix[do+i+3] = sa
				}
			}
			return nil
		})
	default:
		lum := make([]float64, w*h)
		for y := 0; y < h; y++ {
			so := y * src.Stride
			row := y * w
			for x := 0; x < w; x++ {
				i := x * 4
				sa := src.Pix[so+i+3]
				if sa > 0 {
					invA := renderInvAlpha255LUT[sa]
					lum[row+x] = 0.2126*float64(src.Pix[so+i])*invA + 0.7152*float64(src.Pix[so+i+1])*invA + 0.0722*float64(src.Pix[so+i+2])*invA
				}
			}
		}
		filtered = image.NewRGBA(image.Rect(0, 0, w, h))
		err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			sampleLum := func(px, py int) float64 {
				if px < 0 {
					px = 0
				} else if px >= w {
					px = w - 1
				}
				if py < 0 {
					py = 0
				} else if py >= h {
					py = h - 1
				}
				return lum[py*w+px]
			}
			for y := y0; y < y1; y++ {
				if (y-y0)&31 == 0 {
					if err := ctx.Err(); err != nil {
						return err
					}
				}
				so, do := y*src.Stride, y*filtered.Stride
				for x := 0; x < w; x++ {
					i := x * 4
					sa := src.Pix[so+i+3]
					if sa == 0 {
						continue
					}
					invA := renderInvAlpha255LUT[sa]
					r := clamp01(float64(src.Pix[so+i]) * invA)
					g := clamp01(float64(src.Pix[so+i+1]) * invA)
					bl := clamp01(float64(src.Pix[so+i+2]) * invA)
					tl := sampleLum(x-1, y-1)
					tc := sampleLum(x, y-1)
					tr := sampleLum(x+1, y-1)
					ml := sampleLum(x-1, y)
					mr := sampleLum(x+1, y)
					blL := sampleLum(x-1, y+1)
					bc := sampleLum(x, y+1)
					brL := sampleLum(x+1, y+1)
					gx := -tl - 2*ml - blL + tr + 2*mr + brL
					gy := -tl - 2*tc - tr + blL + 2*bc + brL
					mag := clamp01(math.Hypot(gx, gy) * 1.35)
					switch name {
					case "artisticGlowEdges":
						r = clamp01(r*mag*1.6 + mag*0.25)
						g = clamp01(g*mag*1.6 + mag*0.25)
						bl = clamp01(bl*mag*1.6 + mag*0.25)
					case "artisticLineDrawing", "artisticPencilGrayscale", "artisticPencilSketch":
						edge := clamp01(1.0 - mag*1.25)
						if name == "artisticPencilSketch" {
							r = clamp01(r*0.35 + edge*0.65)
							g = clamp01(g*0.35 + edge*0.65)
							bl = clamp01(bl*0.35 + edge*0.65)
						} else {
							r, g, bl = edge, edge, edge
						}
					case "artisticChalkSketch":
						grain := (artisticPixelHash(x, y) - 0.5) * 0.22
						v := clamp01((1.0-mag*1.15)*0.85 + lum[y*w+x]*0.15 + grain)
						r, g, bl = v, v, v
					case "artisticCement", "artisticTexturizer", "artisticCrisscrossEtching", "artisticPlasticWrap", "artisticGlass":
						emboss := (brL - tl) * 0.65
						weave := 0.0
						if name == "artisticTexturizer" || name == "artisticCrisscrossEtching" {
							if ((x + y) & 3) == 0 {
								weave = 0.08
							} else if ((x - y) & 3) == 0 {
								weave = -0.06
							}
						} else if name == "artisticCement" {
							weave = (artisticPixelHash(x/2, y/2) - 0.5) * 0.16
						} else if name == "artisticPlasticWrap" {
							weave = mag * 0.35
						}
						delta := emboss + weave
						r = clamp01(r + delta)
						g = clamp01(g + delta)
						bl = clamp01(bl + delta)
					default:
						v := clamp01(1.0 - mag)
						r = clamp01(r*0.5 + v*0.5)
						g = clamp01(g*0.5 + v*0.5)
						bl = clamp01(bl*0.5 + v*0.5)
					}
					aScale := float64(sa)
					filtered.Pix[do+i] = uint8(math.Round(r * aScale))
					filtered.Pix[do+i+1] = uint8(math.Round(g * aScale))
					filtered.Pix[do+i+2] = uint8(math.Round(bl * aScale))
					filtered.Pix[do+i+3] = sa
				}
			}
			return nil
		})
	}
	if err != nil || filtered == nil {
		return src, err
	}
	if trans <= 1e-4 {
		return filtered, nil
	}
	out := image.NewRGBA(image.Rect(0, 0, w, h))
	keep := 1.0 - trans
	err = runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
		for y := y0; y < y1; y++ {
			so, fo, do := y*src.Stride, y*filtered.Stride, y*out.Stride
			for x := 0; x < w; x++ {
				i := x * 4
				for ch := 0; ch < 4; ch++ {
					v := float64(src.Pix[so+i+ch])*trans + float64(filtered.Pix[fo+i+ch])*keep
					out.Pix[do+i+ch] = uint8(math.Round(math.Max(0, math.Min(255, v))))
				}
			}
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	return out, nil
}

// mulColorMatrix5x4 将两个非预乘归一化5x4色彩矩阵按先后顺序复合为单个5x4色彩矩阵(b作用于a的输出)
// 入参: b 后置5x4色彩矩阵, a 前置5x4色彩矩阵
// 返回: [20]float64 复合后的5x4色彩矩阵
func mulColorMatrix5x4(b, a [20]float64) [20]float64 {
	var out [20]float64
	for row := 0; row < 4; row++ {
		rb := row * 5
		for col := 0; col < 4; col++ {
			out[rb+col] = b[rb]*a[col] + b[rb+1]*a[5+col] + b[rb+2]*a[10+col] + b[rb+3]*a[15+col]
		}
		out[rb+4] = b[rb]*a[4] + b[rb+1]*a[9] + b[rb+2]*a[14] + b[rb+3]*a[19] + b[rb+4]
	}
	return out
}

// compileImageEffectsColorMatrix 将无非线性与无中间截断耦合的图像色彩特效精确编译为单个5x4色彩矩阵
// 入参: eff 图像色彩特效配置
// 返回: [20]float64 编译后的5x4色彩矩阵, bool 是否可无损编译为单一ColorMatrixFilter
func compileImageEffectsColorMatrix(eff *SceneImageEffects) ([20]float64, bool) {
	if eff == nil || (eff.ColorFrom != nil && eff.ColorTo != nil) || eff.ColorReplace != nil || eff.HasBiLevel || hasSpatialImageEffects(eff) {
		return [20]float64{}, false
	}
	if eff.HasTint || eff.HasHSL || eff.FillOverlayColor != nil || eff.HasAlphaBiLevel || eff.AlphaInv || eff.HasAlphaRepl || eff.AlphaCeiling || eff.AlphaFloor || eff.HasBrightContrast {
		return [20]float64{}, false
	}
	if eff.HasDuotone && (eff.Contrast != 0 || eff.Luminance != 0 || eff.HasSaturation || eff.HasColorTemp || eff.ColorMatrix != nil) {
		return [20]float64{}, false
	}
	if eff.Contrast != 0 && eff.Luminance != 0 {
		return [20]float64{}, false
	}
	m := [20]float64{
		1, 0, 0, 0, 0,
		0, 1, 0, 0, 0,
		0, 0, 1, 0, 0,
		0, 0, 0, 1, 0,
	}
	if eff.ColorMatrix != nil {
		m = mulColorMatrix5x4(*eff.ColorMatrix, m)
	}
	if eff.Grayscale {
		m = mulColorMatrix5x4([20]float64{
			0.2126, 0.7152, 0.0722, 0, 0,
			0.2126, 0.7152, 0.0722, 0, 0,
			0.2126, 0.7152, 0.0722, 0, 0,
			0, 0, 0, 1, 0,
		}, m)
	}
	if eff.HasSaturation {
		s := math.Max(0, eff.Saturation)
		inv := 1.0 - s
		m = mulColorMatrix5x4([20]float64{
			0.2126*inv + s, 0.7152 * inv, 0.0722 * inv, 0, 0,
			0.2126 * inv, 0.7152*inv + s, 0.0722 * inv, 0, 0,
			0.2126 * inv, 0.7152 * inv, 0.0722*inv + s, 0, 0,
			0, 0, 0, 1, 0,
		}, m)
	}
	if eff.HasColorTemp {
		rg, gg, bg := colorTempBalanceGains(eff.ColorTemp)
		m = mulColorMatrix5x4([20]float64{
			rg, 0, 0, 0, 0,
			0, gg, 0, 0, 0,
			0, 0, bg, 0, 0,
			0, 0, 0, 1, 0,
		}, m)
	}
	if eff.Contrast != 0 {
		c := math.Max(-0.99, math.Min(0.99, eff.Contrast))
		cf := (1.0 + c) / (1.0 - c)
		off := 0.5 - 0.5*cf
		m = mulColorMatrix5x4([20]float64{
			cf, 0, 0, 0, off,
			0, cf, 0, 0, off,
			0, 0, cf, 0, off,
			0, 0, 0, 1, 0,
		}, m)
	}
	if eff.Luminance != 0 {
		m = mulColorMatrix5x4([20]float64{
			1, 0, 0, 0, eff.Luminance,
			0, 1, 0, 0, eff.Luminance,
			0, 0, 1, 0, eff.Luminance,
			0, 0, 0, 1, 0,
		}, m)
	}
	if eff.HasDuotone {
		c0, c1 := eff.Duotone[0], eff.Duotone[1]
		dr, dg, db := float64(c1.R-c0.R), float64(c1.G-c0.G), float64(c1.B-c0.B)
		m = mulColorMatrix5x4([20]float64{
			0.2126 * dr, 0.7152 * dr, 0.0722 * dr, 0, float64(c0.R),
			0.2126 * dg, 0.7152 * dg, 0.0722 * dg, 0, float64(c0.G),
			0.2126 * db, 0.7152 * db, 0.0722 * db, 0, float64(c0.B),
			0, 0, 0, 1, 0,
		}, m)
	}
	if eff.HasAlphaMod || eff.AlphaModFix > 0 {
		am := clamp01(eff.AlphaModFix)
		m[15] *= am
		m[16] *= am
		m[17] *= am
		m[18] *= am
		m[19] *= am
	}
	return m, true
}

// runImageEffectRows 按行条带多核并发执行逐像素图像特效处理并响应Context取消
// 入参: ctx 取消Context, w 图像宽度, h 图像高度, fn 行区间[y0,y1)处理回调
// 返回: error 首个执行或取消错误
func runImageEffectRows(ctx context.Context, w, h int, fn func(y0, y1 int) error) error {
	if ctx == nil {
		ctx = context.Background()
	}
	workers := 1
	if w*h >= imageEffectParallelMinPixels && h >= 16 {
		workers = min(runtime.GOMAXPROCS(0), h/8)
	}
	if workers <= 1 {
		return fn(0, h)
	}
	step := (h + workers - 1) / workers
	firstEnd := min(step, h)
	if firstEnd >= h {
		return fn(0, h)
	}
	var wg sync.WaitGroup
	var errMu sync.Mutex
	var firstErr error
	recordErr := func(err error) {
		if err == nil {
			return
		}
		errMu.Lock()
		if firstErr == nil {
			firstErr = err
		}
		errMu.Unlock()
	}
	for y := firstEnd; y < h; y += step {
		y0 := y
		y1 := min(y+step, h)
		wg.Add(1)
		go func() {
			defer wg.Done()
			if err := fn(y0, y1); err != nil {
				recordErr(err)
			}
		}()
	}
	if err := fn(0, firstEnd); err != nil {
		recordErr(err)
	}
	wg.Wait()
	return firstErr
}

// applyImageColorEffectsLUT 使用256级查表LUT与行条带并行执行纯亮度、对比度与AlphaMod调节
// 入参: ctx 取消Context, src 源预乘RGBA图像, eff 仅含亮度/对比度/AlphaMod的图像特效配置
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 取消错误
func applyImageColorEffectsLUT(ctx context.Context, src *image.RGBA, eff *SceneImageEffects) (*image.RGBA, error) {
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	dst := image.NewRGBA(image.Rect(0, 0, w, h))
	contrastFactor := 1.0
	if eff.Contrast != 0 {
		c := math.Max(-0.99, math.Min(0.99, eff.Contrast))
		contrastFactor = (1.0 + c) / (1.0 - c)
	}
	useAlphaMod := eff.HasAlphaMod || eff.AlphaModFix > 0
	alphaMod := 1.0
	if useAlphaMod {
		alphaMod = clamp01(eff.AlphaModFix)
	}
	var opaquePremulLUT [256]uint8
	var alphaByteLUT [256]uint8
	var alphaFloatLUT [256]float64
	for i := 0; i < 256; i++ {
		v := float64(i) / 255.0
		if eff.Contrast != 0 {
			v = clamp01((v-0.5)*contrastFactor + 0.5)
		}
		if eff.Luminance != 0 {
			v = clamp01(v + eff.Luminance)
		}
		a := float64(i) / 255.0
		if useAlphaMod {
			a = clamp01(a * alphaMod)
		}
		alphaFloatLUT[i] = a
		alphaByteLUT[i] = uint8(math.Round(a * 255.0))
		opaquePremulLUT[i] = uint8(math.Round(v * alphaMod * 255.0))
	}
	opaqueAlpha := alphaByteLUT[255]
	sPix := src.Pix
	dPix := dst.Pix
	err := runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
		for y := y0; y < y1; y++ {
			if (y-y0)&31 == 0 {
				if err := ctx.Err(); err != nil {
					return err
				}
			}
			sOff := src.PixOffset(b.Min.X, b.Min.Y+y)
			dOff := y * dst.Stride
			for x := 0; x < w; x++ {
				so := sOff + x*4
				do := dOff + x*4
				sa := sPix[so+3]
				if sa == 255 {
					dPix[do] = opaquePremulLUT[sPix[so]]
					dPix[do+1] = opaquePremulLUT[sPix[so+1]]
					dPix[do+2] = opaquePremulLUT[sPix[so+2]]
					dPix[do+3] = opaqueAlpha
					continue
				}
				if sa == 0 {
					dPix[do] = 0
					dPix[do+1] = 0
					dPix[do+2] = 0
					dPix[do+3] = 0
					continue
				}
				invA := renderInvAlpha255LUT[sa]
				r := clamp01(float64(sPix[so]) * invA)
				g := clamp01(float64(sPix[so+1]) * invA)
				bl := clamp01(float64(sPix[so+2]) * invA)
				if eff.Contrast != 0 {
					r = clamp01((r-0.5)*contrastFactor + 0.5)
					g = clamp01((g-0.5)*contrastFactor + 0.5)
					bl = clamp01((bl-0.5)*contrastFactor + 0.5)
				}
				if eff.Luminance != 0 {
					r = clamp01(r + eff.Luminance)
					g = clamp01(g + eff.Luminance)
					bl = clamp01(bl + eff.Luminance)
				}
				aScale := alphaFloatLUT[sa] * 255.0
				dPix[do] = uint8(math.Round(r * aScale))
				dPix[do+1] = uint8(math.Round(g * aScale))
				dPix[do+2] = uint8(math.Round(bl * aScale))
				dPix[do+3] = alphaByteLUT[sa]
			}
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	return dst, nil
}

// applyImageColorEffectsGeneral 按行条带并发执行含非线性色替、二值化、现代调色、扩展Alpha或空间滤镜的通用图像特效
// 入参: ctx 取消Context, src 源预乘RGBA图像, eff 图像色彩特效配置
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 取消错误
func applyImageColorEffectsGeneral(ctx context.Context, src *image.RGBA, eff *SceneImageEffects) (*image.RGBA, error) {
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	dst := image.NewRGBA(image.Rect(0, 0, w, h))
	contrastFactor := 1.0
	if eff.Contrast != 0 {
		c := math.Max(-0.99, math.Min(0.99, eff.Contrast))
		contrastFactor = (1.0 + c) / (1.0 - c)
	}
	imgContrastFactor := 1.0
	if eff.HasBrightContrast && eff.ImgContrast != 0 {
		c := math.Max(-0.99, math.Min(0.99, eff.ImgContrast))
		imgContrastFactor = (1.0 + c) / (1.0 - c)
	}
	useAlphaMod := eff.HasAlphaMod || eff.AlphaModFix > 0
	alphaMod := eff.AlphaModFix
	if useAlphaMod {
		alphaMod = clamp01(alphaMod)
	}
	tempRG, tempGG, tempBG := 1.0, 1.0, 1.0
	if eff.HasColorTemp {
		tempRG, tempGG, tempBG = colorTempBalanceGains(eff.ColorTemp)
	}
	tintR, tintG, tintB := 0.0, 0.0, 0.0
	if eff.HasTint {
		tintR, tintG, tintB = hslNormToRGB(eff.TintHue, 1.0, 0.5)
	}
	sPix := src.Pix
	dPix := dst.Pix
	err := runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
		for y := y0; y < y1; y++ {
			if (y-y0)&31 == 0 {
				if err := ctx.Err(); err != nil {
					return err
				}
			}
			sOff := src.PixOffset(b.Min.X, b.Min.Y+y)
			dOff := y * dst.Stride
			for x := 0; x < w; x++ {
				so := sOff + x*4
				do := dOff + x*4
				sa := sPix[so+3]
				pa := float64(sa) / 255.0
				var r, g, bl float64
				if sa > 0 {
					invA := renderInvAlpha255LUT[sa]
					r = clamp01(float64(sPix[so]) * invA)
					g = clamp01(float64(sPix[so+1]) * invA)
					bl = clamp01(float64(sPix[so+2]) * invA)
				}
				a := pa
				if eff.ColorFrom != nil && eff.ColorTo != nil {
					if eff.ColorKeyHigh != nil {
						loR, hiR := math.Min(float64(eff.ColorFrom.R), float64(eff.ColorKeyHigh.R)), math.Max(float64(eff.ColorFrom.R), float64(eff.ColorKeyHigh.R))
						loG, hiG := math.Min(float64(eff.ColorFrom.G), float64(eff.ColorKeyHigh.G)), math.Max(float64(eff.ColorFrom.G), float64(eff.ColorKeyHigh.G))
						loB, hiB := math.Min(float64(eff.ColorFrom.B), float64(eff.ColorKeyHigh.B)), math.Max(float64(eff.ColorFrom.B), float64(eff.ColorKeyHigh.B))
						if r >= loR-0.01 && r <= hiR+0.01 && g >= loG-0.01 && g <= hiG+0.01 && bl >= loB-0.01 && bl <= hiB+0.01 {
							r = float64(eff.ColorTo.R)
							g = float64(eff.ColorTo.G)
							bl = float64(eff.ColorTo.B)
							a *= float64(eff.ColorTo.A)
						}
					} else {
						dr := math.Abs(r - float64(eff.ColorFrom.R))
						dg := math.Abs(g - float64(eff.ColorFrom.G))
						db := math.Abs(bl - float64(eff.ColorFrom.B))
						if dr <= 0.08 && dg <= 0.08 && db <= 0.08 {
							r = float64(eff.ColorTo.R)
							g = float64(eff.ColorTo.G)
							bl = float64(eff.ColorTo.B)
							a *= float64(eff.ColorTo.A)
						}
					}
				}
				if eff.ColorMatrix != nil {
					cm := *eff.ColorMatrix
					nr := clamp01(cm[0]*r + cm[1]*g + cm[2]*bl + cm[3]*a + cm[4])
					ng := clamp01(cm[5]*r + cm[6]*g + cm[7]*bl + cm[8]*a + cm[9])
					nb := clamp01(cm[10]*r + cm[11]*g + cm[12]*bl + cm[13]*a + cm[14])
					na := clamp01(cm[15]*r + cm[16]*g + cm[17]*bl + cm[18]*a + cm[19])
					r, g, bl, a = nr, ng, nb, na
				}
				if eff.ColorReplace != nil && a > 1e-6 {
					r = float64(eff.ColorReplace.R)
					g = float64(eff.ColorReplace.G)
					bl = float64(eff.ColorReplace.B)
				}
				if eff.Grayscale {
					l := clamp01(0.2126*r + 0.7152*g + 0.0722*bl)
					r, g, bl = l, l, l
				}
				if eff.HasBiLevel {
					l := 0.2126*r + 0.7152*g + 0.0722*bl
					if l >= eff.BiLevel {
						r, g, bl = 1, 1, 1
					} else {
						r, g, bl = 0, 0, 0
					}
				}
				if eff.Contrast != 0 {
					r = clamp01((r-0.5)*contrastFactor + 0.5)
					g = clamp01((g-0.5)*contrastFactor + 0.5)
					bl = clamp01((bl-0.5)*contrastFactor + 0.5)
				}
				if eff.Luminance != 0 {
					r = clamp01(r + eff.Luminance)
					g = clamp01(g + eff.Luminance)
					bl = clamp01(bl + eff.Luminance)
				}
				if eff.HasBrightContrast {
					if eff.ImgContrast != 0 {
						r = clamp01((r-0.5)*imgContrastFactor + 0.5)
						g = clamp01((g-0.5)*imgContrastFactor + 0.5)
						bl = clamp01((bl-0.5)*imgContrastFactor + 0.5)
					}
					if eff.Brightness != 0 {
						r = clamp01(r + eff.Brightness)
						g = clamp01(g + eff.Brightness)
						bl = clamp01(bl + eff.Brightness)
					}
				}
				if eff.HasHSL {
					hh, hs, hl := rgbToHSLNorm(r, g, bl)
					r, g, bl = hslNormToRGB(hh+eff.HSLHue, clamp01(hs+eff.HSLSat), clamp01(hl+eff.HSLLum))
				}
				if eff.HasTint && eff.TintAmt != 0 {
					t := clamp01(math.Abs(eff.TintAmt))
					if eff.TintAmt > 0 {
						r = clamp01(r*(1-t) + tintR*t)
						g = clamp01(g*(1-t) + tintG*t)
						bl = clamp01(bl*(1-t) + tintB*t)
					} else {
						r = clamp01(r*(1-t) + (1-tintR)*t)
						g = clamp01(g*(1-t) + (1-tintG)*t)
						bl = clamp01(bl*(1-t) + (1-tintB)*t)
					}
				}
				if eff.HasSaturation {
					l := 0.2126*r + 0.7152*g + 0.0722*bl
					s := math.Max(0, eff.Saturation)
					r = clamp01(l + (r-l)*s)
					g = clamp01(l + (g-l)*s)
					bl = clamp01(l + (bl-l)*s)
				}
				if eff.HasColorTemp {
					r = clamp01(r * tempRG)
					g = clamp01(g * tempGG)
					bl = clamp01(bl * tempBG)
				}
				if eff.HasDuotone {
					l := clamp01(0.2126*r + 0.7152*g + 0.0722*bl)
					c0, c1 := eff.Duotone[0], eff.Duotone[1]
					r = clamp01(float64(c0.R)*(1-l) + float64(c1.R)*l)
					g = clamp01(float64(c0.G)*(1-l) + float64(c1.G)*l)
					bl = clamp01(float64(c0.B)*(1-l) + float64(c1.B)*l)
				}
				if eff.FillOverlayColor != nil {
					fc := *eff.FillOverlayColor
					fa := clamp01(float64(fc.A))
					mr := blendFillOverlayChannel(r, float64(fc.R), eff.FillOverlayBlend)
					mg := blendFillOverlayChannel(g, float64(fc.G), eff.FillOverlayBlend)
					mb := blendFillOverlayChannel(bl, float64(fc.B), eff.FillOverlayBlend)
					r = clamp01(r*(1-fa) + mr*fa)
					g = clamp01(g*(1-fa) + mg*fa)
					bl = clamp01(bl*(1-fa) + mb*fa)
				}
				if eff.HasAlphaBiLevel {
					if a >= eff.AlphaBiLevel {
						a = 1
					} else {
						a = 0
					}
				}
				if eff.AlphaInv {
					a = clamp01(1.0 - a)
				}
				if eff.HasAlphaRepl {
					a = clamp01(eff.AlphaRepl)
				}
				if eff.AlphaCeiling {
					if a > 0 {
						a = 1
					}
				}
				if eff.AlphaFloor {
					if a < 1 {
						a = 0
					}
				}
				if useAlphaMod {
					a = clamp01(a * alphaMod)
				}
				dPix[do] = uint8(math.Round(r * a * 255.0))
				dPix[do+1] = uint8(math.Round(g * a * 255.0))
				dPix[do+2] = uint8(math.Round(bl * a * 255.0))
				dPix[do+3] = uint8(math.Round(a * 255.0))
			}
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	if hasSpatialImageEffects(eff) {
		return applyImageSpatialEffects(ctx, dst, eff)
	}
	return dst, nil
}

// applyImageColorEffectsSurface 对gfxgo.Surface优先经256级查表LUT或gfxgo.ColorMatrixFilter多核并行执行色彩与空间特效
// 入参: ctx 取消Context, src 源gfxgo像素表面, eff 图像色彩特效配置
// 返回: *gfxgo.Surface 处理后的像素表面, *image.RGBA 零拷贝RGBA视图（若可用）, error 取消或滤镜错误
func applyImageColorEffectsSurface(ctx context.Context, src *gfxgo.Surface, eff *SceneImageEffects) (*gfxgo.Surface, *image.RGBA, error) {
	if src == nil || !hasPixelImageEffects(eff) {
		if src == nil {
			return nil, nil, nil
		}
		return src, src.AsRGBA(), nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	isPureLUT := (eff.ColorFrom == nil || eff.ColorTo == nil) && eff.ColorReplace == nil && !eff.Grayscale && !eff.HasBiLevel && !eff.HasDuotone && !hasAdvancedImageEffects(eff)
	if isPureLUT {
		rgbaSrc := surfaceToRGBA(src)
		if rgbaSrc != nil {
			out, err := applyImageColorEffectsLUT(ctx, rgbaSrc, eff)
			if err != nil {
				return nil, nil, err
			}
			surf, serr := gfxgo.SurfaceFromRGBA(out, gfxgo.SRGB())
			if serr == nil && surf != nil {
				return surf, out, nil
			}
		}
	}
	if mat, ok := compileImageEffectsColorMatrix(eff); ok {
		outSurf, err := (gfxgo.ColorMatrixFilter{Matrix: mat}).Apply(ctx, src)
		if err != nil {
			return nil, nil, err
		}
		return outSurf, outSurf.AsRGBA(), nil
	}
	rgbaSrc := surfaceToRGBA(src)
	if rgbaSrc == nil {
		return src, nil, nil
	}
	out, err := applyImageColorEffectsGeneral(ctx, rgbaSrc, eff)
	if err != nil {
		return nil, nil, err
	}
	surf, serr := gfxgo.SurfaceFromRGBA(out, gfxgo.SRGB())
	if serr != nil {
		return src, rgbaSrc, serr
	}
	return surf, out, nil
}

// applyImageColorEffects 对源*image.RGBA执行解预乘色彩与空间特效处理并输出新的预乘*image.RGBA
// 入参: src 源预乘RGBA图像, eff 图像色彩特效配置
// 返回: *image.RGBA 处理后的预乘RGBA图像
func applyImageColorEffects(src *image.RGBA, eff *SceneImageEffects) *image.RGBA {
	if src == nil || !hasPixelImageEffects(eff) {
		return src
	}
	isPureLUT := (eff.ColorFrom == nil || eff.ColorTo == nil) && eff.ColorReplace == nil && !eff.Grayscale && !eff.HasBiLevel && !eff.HasDuotone && !hasAdvancedImageEffects(eff)
	if isPureLUT {
		if out, err := applyImageColorEffectsLUT(context.Background(), src, eff); err == nil && out != nil {
			return out
		}
	}
	if mat, ok := compileImageEffectsColorMatrix(eff); ok {
		if srcSurf, err := gfxgo.SurfaceFromRGBA(src, gfxgo.SRGB()); err == nil && srcSurf != nil {
			if outSurf, ferr := (gfxgo.ColorMatrixFilter{Matrix: mat}).Apply(context.Background(), srcSurf); ferr == nil && outSurf != nil {
				if rgba := surfaceToRGBA(outSurf); rgba != nil {
					return rgba
				}
			}
		}
	}
	if out, err := applyImageColorEffectsGeneral(context.Background(), src, eff); err == nil && out != nil {
		return out
	}
	return src
}

// buildFlippedTileRGBA 根据DrawingML平铺镜像模式构造单轴或双轴镜像无缝瓦片
// 入参: src 源RGBA瓦片图像, flip 平铺镜像模式（x、y或xy）
// 返回: *image.RGBA 镜像拼接后的RGBA瓦片图像
func buildFlippedTileRGBA(src *image.RGBA, flip string) *image.RGBA {
	if src == nil || (flip != "x" && flip != "y" && flip != "xy") {
		return src
	}
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	mw, mh := w, h
	if flip == "x" || flip == "xy" {
		mw = w * 2
	}
	if flip == "y" || flip == "xy" {
		mh = h * 2
	}
	dst := image.NewRGBA(image.Rect(0, 0, mw, mh))
	for y := 0; y < mh; y++ {
		sy := y
		if sy >= h {
			sy = 2*h - 1 - sy
		}
		for x := 0; x < mw; x++ {
			sx := x
			if sx >= w {
				sx = 2*w - 1 - sx
			}
			so := src.PixOffset(b.Min.X+sx, b.Min.Y+sy)
			do := y*dst.Stride + x*4
			copy(dst.Pix[do:do+4], src.Pix[so:so+4])
		}
	}
	return dst
}

// sampleSceneStops 在有序SceneGradientStop序列中按归一化位置t线性插值颜色
// 入参: stops 有序渐变色标切片, t 归一化采样位置[0,1]
// 返回: gfxgo.Color 线性插值后的颜色值
func sampleSceneStops(stops []SceneGradientStop, t float64) gfxgo.Color {
	if len(stops) == 0 {
		return gfxgo.Transparent
	}
	t = clamp01(t)
	if len(stops) == 1 || t <= stops[0].Offset {
		return stops[0].Color
	}
	last := stops[len(stops)-1]
	if t >= last.Offset {
		return last.Color
	}
	lo, hi := 0, len(stops)-1
	for lo+1 < hi {
		mid := (lo + hi) >> 1
		if stops[mid].Offset <= t {
			lo = mid
		} else {
			hi = mid
		}
	}
	s0, s1 := stops[lo], stops[hi]
	span := s1.Offset - s0.Offset
	if span <= 1e-12 {
		return s1.Color
	}
	f := float32((t - s0.Offset) / span)
	u := 1 - f
	return gfxgo.Color{
		R: s0.Color.R*u + s1.Color.R*f,
		G: s0.Color.G*u + s1.Color.G*f,
		B: s0.Color.B*u + s1.Color.B*f,
		A: s0.Color.A*u + s1.Color.A*f,
	}
}

// buildPathGradientPaint 通过gfxgo.ShaderPaint精确求值矩形或形状路径渐变距离场
// 入参: p 路径渐变场景画刷
// 返回: gfxgo.Paint 着色器画刷
func buildPathGradientPaint(p ScenePaint) gfxgo.Paint {
	if len(p.Stops) == 0 {
		return gfxgo.Solid(gfxgo.Transparent)
	}
	stops := make([]SceneGradientStop, len(p.Stops))
	copy(stops, p.Stops)
	sort.SliceStable(stops, func(i, j int) bool {
		return stops[i].Offset < stops[j].Offset
	})
	b := p.Bounds
	if b.Empty() {
		b = gfxgo.RectXYWH(0, 0, 1, 1)
	}
	bw, bh := b.Width(), b.Height()
	l, t, r, bot := p.FillToRect[0], p.FillToRect[1], p.FillToRect[2], p.FillToRect[3]
	if l == 0 && t == 0 && r == 0 && bot == 0 {
		l, t, r, bot = 0.5, 0.5, 0.5, 0.5
	}
	fx0 := b.Min.X + bw*l
	fy0 := b.Min.Y + bh*t
	fx1 := b.Max.X - bw*r
	fy1 := b.Max.Y - bh*bot
	if fx0 > fx1 {
		fx0, fx1 = fx1, fx0
	}
	if fy0 > fy1 {
		fy0, fy1 = fy1, fy0
	}
	dLeft := math.Max(fx0-b.Min.X, 1e-6)
	dRight := math.Max(b.Max.X-fx1, 1e-6)
	dTop := math.Max(fy0-b.Min.Y, 1e-6)
	dBot := math.Max(b.Max.Y-fy1, 1e-6)
	isShape := p.PathType == "shape"
	return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
		dx := 0.0
		if pt.X < fx0 {
			dx = (fx0 - pt.X) / dLeft
		} else if pt.X > fx1 {
			dx = (pt.X - fx1) / dRight
		}
		dy := 0.0
		if pt.Y < fy0 {
			dy = (fy0 - pt.Y) / dTop
		} else if pt.Y > fy1 {
			dy = (pt.Y - fy1) / dBot
		}
		dx = clamp01(dx)
		dy = clamp01(dy)
		var dist float64
		if isShape {
			dist = dx + dy - dx*dy
		} else {
			dist = math.Max(dx, dy)
		}
		return sampleSceneStops(stops, dist)
	}, gfxgo.Identity())
}

// computeTilePatternBox 统一计算DrawingML平铺瓦片在目标边界内的对齐起点坐标与瓦片尺寸（光栅与SVG共享）
// 入参: bounds 目标填充边界, imgW 瓦片像素宽, imgH 瓦片像素高, sx 水平缩放比, sy 垂直缩放比, tx 水平偏移pt, ty 垂直偏移pt, align 平铺对齐锚点
// 返回: ox 平铺起点X, oy 平铺起点Y, tw 单瓦片宽pt, th 单瓦片高pt, scaleX X轴缩放, scaleY Y轴缩放
func computeTilePatternBox(bounds gfxgo.Rect, imgW, imgH int, sx, sy, tx, ty float64, align string) (ox, oy, tw, th, scaleX, scaleY float64) {
	if sx <= 0 {
		sx = 1
	}
	if sy <= 0 {
		sy = 1
	}
	scaleX = 0.75 * sx
	scaleY = 0.75 * sy
	tw = math.Max(float64(imgW)*scaleX, 1)
	th = math.Max(float64(imgH)*scaleY, 1)
	ox = bounds.Min.X + tx
	oy = bounds.Min.Y + ty
	switch align {
	case "t", "ctr", "b":
		ox = bounds.Center().X - tw*0.5 + tx
	case "tr", "r", "br":
		ox = bounds.Max.X - tw + tx
	}
	switch align {
	case "l", "ctr", "r":
		oy = bounds.Center().Y - th*0.5 + ty
	case "bl", "b", "br":
		oy = bounds.Max.Y - th + ty
	}
	return ox, oy, tw, th, scaleX, scaleY
}

// buildTileImageMatrix 计算平铺图像画刷从像素空间到目标边界坐标的变换矩阵
// 入参: bounds 目标填充边界, imgW 瓦片像素宽, imgH 瓦片像素高, sx 水平缩放比, sy 垂直缩放比, tx 水平偏移pt, ty 垂直偏移pt, align 平铺对齐锚点
// 返回: gfxgo.Matrix 像素空间到边界坐标的变换矩阵
func buildTileImageMatrix(bounds gfxgo.Rect, imgW, imgH int, sx, sy, tx, ty float64, align string) gfxgo.Matrix {
	ox, oy, _, _, scaleX, scaleY := computeTilePatternBox(bounds, imgW, imgH, sx, sy, tx, ty, align)
	return gfxgo.Translate(ox, oy).Mul(gfxgo.Scale(scaleX, scaleY))
}

// colrExtendToSpread 将OpenType COLR v1 Extend模式转换为gfxgo渐变延展模式
// 入参: ext COLR v1 Extend枚举值
// 返回: gfxgo.SpreadMode 对应的渐变延展模式
func colrExtendToSpread(ext uint8) gfxgo.SpreadMode {
	switch ext {
	case 1:
		return gfxgo.SpreadRepeat
	case 2:
		return gfxgo.SpreadReflect
	default:
		return gfxgo.SpreadPad
	}
}

// colrCompositeToGFXBlend 将OpenType COLR v1 CompositeMode编号映射为gfxgo混合模式
// 入参: mode COLR v1 CompositeMode编号
// 返回: gfxgo.BlendMode 对应的图形混合模式
func colrCompositeToGFXBlend(mode uint8) gfxgo.BlendMode {
	switch mode {
	case 0:
		return gfxgo.BlendClear
	case 1:
		return gfxgo.BlendSrc
	case 2:
		return gfxgo.BlendDst
	case 3:
		return gfxgo.BlendNormal
	case 4:
		return gfxgo.BlendDstOver
	case 5:
		return gfxgo.BlendSrcIn
	case 6:
		return gfxgo.BlendDstIn
	case 7:
		return gfxgo.BlendSrcOut
	case 8:
		return gfxgo.BlendDstOut
	case 9:
		return gfxgo.BlendSrcAtop
	case 10:
		return gfxgo.BlendDstAtop
	case 11:
		return gfxgo.BlendXor
	case 12:
		return gfxgo.BlendPlus
	case 13:
		return gfxgo.BlendScreen
	case 14:
		return gfxgo.BlendOverlay
	case 15:
		return gfxgo.BlendDarken
	case 16:
		return gfxgo.BlendLighten
	case 17:
		return gfxgo.BlendColorDodge
	case 18:
		return gfxgo.BlendColorBurn
	case 19:
		return gfxgo.BlendHardLight
	case 20:
		return gfxgo.BlendSoftLight
	case 21:
		return gfxgo.BlendDifference
	case 22:
		return gfxgo.BlendExclusion
	case 23:
		return gfxgo.BlendMultiply
	case 24:
		return gfxgo.BlendHue
	case 25:
		return gfxgo.BlendSaturation
	case 26:
		return gfxgo.BlendColor
	case 27:
		return gfxgo.BlendLuminosity
	default:
		return gfxgo.BlendNormal
	}
}

// matrixScale 返回仿射矩阵的等效均匀缩放倍率（零矩阵返回1）
// 入参: m 仿射变换矩阵
// 返回: float64 等效均匀缩放倍率
func matrixScale(m gfxgo.Matrix) float64 {
	if m.IsZero() || m.IsIdentity() {
		return 1
	}
	a := m.AffineParams()
	sx := math.Hypot(a[0], a[1])
	sy := math.Hypot(a[2], a[3])
	s := 0.5 * (sx + sy)
	if s <= 1e-6 || math.IsNaN(s) || math.IsInf(s, 0) {
		return 1
	}
	return s
}

// effectiveRenderScale 计算包含DPI缩放、父级累计矩阵与局部矩阵的等效像素缩放倍率
// 入参: rc 场景编译状态, localMat 当前元素局部仿射矩阵
// 返回: float64 综合等效像素缩放倍率
func effectiveRenderScale(rc *renderContext, localMat gfxgo.Matrix) float64 {
	base := 1.0
	ctm := gfxgo.Identity()
	if rc != nil {
		if rc.scale > 0 {
			base = rc.scale
		}
		if !rc.ctm.IsZero() && !rc.ctm.IsIdentity() {
			ctm = rc.ctm
		}
	}
	if !localMat.IsZero() && !localMat.IsIdentity() {
		ctm = ctm.Mul(localMat)
	}
	return base * matrixScale(ctm)
}

// transformRectBounds 计算矩形经仿射矩阵变换后的轴对齐外接包围盒
// 入参: r 源局部矩形, m 仿射变换矩阵
// 返回: gfxgo.Rect 变换后的轴对齐外接包围盒
func transformRectBounds(r gfxgo.Rect, m gfxgo.Matrix) gfxgo.Rect {
	if m.IsZero() || m.IsIdentity() {
		return r
	}
	if r.Min == (gfxgo.Point{}) && r.Max == (gfxgo.Point{}) {
		return r
	}
	p0 := m.TransformPoint(gfxgo.Pt(r.Min.X, r.Min.Y))
	p1 := m.TransformPoint(gfxgo.Pt(r.Max.X, r.Min.Y))
	p2 := m.TransformPoint(gfxgo.Pt(r.Max.X, r.Max.Y))
	p3 := m.TransformPoint(gfxgo.Pt(r.Min.X, r.Max.Y))
	minX := math.Min(math.Min(p0.X, p1.X), math.Min(p2.X, p3.X))
	maxX := math.Max(math.Max(p0.X, p1.X), math.Max(p2.X, p3.X))
	minY := math.Min(math.Min(p0.Y, p1.Y), math.Min(p2.Y, p3.Y))
	maxY := math.Max(math.Max(p0.Y, p1.Y), math.Max(p2.Y, p3.Y))
	return gfxgo.Rect{Min: gfxgo.Pt(minX, minY), Max: gfxgo.Pt(maxX, maxY)}
}

// rectToPath 将矩形构造为单闭合矢量路径
// 入参: r 目标矩形
// 返回: gfxgo.Path 闭合矩形矢量路径
func rectToPath(r gfxgo.Rect) gfxgo.Path {
	if r.Empty() {
		return gfxgo.Path{}
	}
	var pb gfxgo.PathBuilder
	pb.AddRect(r)
	return pb.Build()
}

// resolveAnchorPoint 按DrawingML九宫格对齐名称返回包围盒锚点坐标
// 入参: bounds 目标包围盒, align 对齐名称(tl/t/tr/l/ctr/r/bl/b/br), defAlign 默认对齐名称
// 返回: float64 锚点X坐标, float64 锚点Y坐标
func resolveAnchorPoint(bounds gfxgo.Rect, align, defAlign string) (float64, float64) {
	al := align
	if al == "" {
		al = defAlign
	}
	ax, ay := bounds.Center().X, bounds.Center().Y
	switch al {
	case "tl":
		ax, ay = bounds.Min.X, bounds.Min.Y
	case "t":
		ax, ay = bounds.Center().X, bounds.Min.Y
	case "tr":
		ax, ay = bounds.Max.X, bounds.Min.Y
	case "l":
		ax, ay = bounds.Min.X, bounds.Center().Y
	case "r":
		ax, ay = bounds.Max.X, bounds.Center().Y
	case "bl":
		ax, ay = bounds.Min.X, bounds.Max.Y
	case "b":
		ax, ay = bounds.Center().X, bounds.Max.Y
	case "br":
		ax, ay = bounds.Max.X, bounds.Max.Y
	}
	return ax, ay
}

// matrixRotationDeg 提取仿射矩阵的平面旋转角度（单位度）
// 入参: m 仿射变换矩阵
// 返回: float64 旋转角度（度）
func matrixRotationDeg(m gfxgo.Matrix) float64 {
	if m.IsZero() || m.IsIdentity() {
		return 0
	}
	a := m.AffineParams()
	return math.Atan2(a[1], a[0]) * 180.0 / math.Pi
}

// computePresetShadowPerspectiveMatrix 基于gfxgo.QuadToQuad为全部20种ECMA-376预设阴影(shdw1..shdw20)构造几何投影矩阵
// 入参: prst 预设阴影名称(shdw1..shdw20), bounds 世界空间本体包围盒
// 返回: gfxgo.Matrix 透视或仿射阴影变换矩阵, bool 是否存在预设几何变换
func computePresetShadowPerspectiveMatrix(prst string, bounds gfxgo.Rect) (gfxgo.Matrix, bool) {
	if prst == "" || bounds.Empty() {
		return gfxgo.Identity(), false
	}
	w, h := bounds.Width(), bounds.Height()
	if w <= 1e-4 || h <= 1e-4 {
		return gfxgo.Identity(), false
	}
	x0, y0, x1, y1 := bounds.Min.X, bounds.Min.Y, bounds.Max.X, bounds.Max.Y
	src := [4]gfxgo.Point{
		gfxgo.Pt(x0, y0),
		gfxgo.Pt(x1, y0),
		gfxgo.Pt(x1, y1),
		gfxgo.Pt(x0, y1),
	}
	var dst [4]gfxgo.Point
	switch strings.ToLower(strings.TrimSpace(prst)) {
	case "shdw1":
		return gfxgo.Translate(-w*0.04, -h*0.04), true
	case "shdw2":
		return gfxgo.Translate(w*0.04, -h*0.04), true
	case "shdw3":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0-w*0.18, y0-h*0.16), gfxgo.Pt(x1-w*0.26, y0-h*0.16), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw4":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.26, y0-h*0.16), gfxgo.Pt(x1+w*0.18, y0-h*0.16), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw5":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.18, y0+h*0.10), gfxgo.Pt(x1+w*0.18, y0+h*0.10), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw6":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0-w*0.18, y0+h*0.10), gfxgo.Pt(x1-w*0.18, y0+h*0.10), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw7":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0-w*0.16, y0+h*0.24), gfxgo.Pt(x1-w*0.08, y0+h*0.24), gfxgo.Pt(x1-w*0.02, y1+h*0.14), gfxgo.Pt(x0-w*0.18, y1+h*0.14)}
	case "shdw8":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.08, y0+h*0.24), gfxgo.Pt(x1+w*0.16, y0+h*0.24), gfxgo.Pt(x1+w*0.18, y1+h*0.14), gfxgo.Pt(x0+w*0.02, y1+h*0.14)}
	case "shdw9":
		return gfxgo.Translate(-w*0.02, -h*0.02), true
	case "shdw10":
		return gfxgo.Translate(bounds.Center().X, bounds.Center().Y).Mul(gfxgo.Scale(1.06, 1.06)).Mul(gfxgo.Translate(-bounds.Center().X, -bounds.Center().Y)), true
	case "shdw11":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0-w*0.32, y0-h*0.24), gfxgo.Pt(x1-w*0.38, y0-h*0.24), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw12":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.38, y0-h*0.24), gfxgo.Pt(x1+w*0.32, y0-h*0.24), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw13":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.12, y0+h*0.45), gfxgo.Pt(x1-w*0.12, y0+h*0.45), gfxgo.Pt(x1+w*0.04, y1+h*0.08), gfxgo.Pt(x0-w*0.04, y1+h*0.08)}
	case "shdw14":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0-w*0.24, y0+h*0.32), gfxgo.Pt(x1-w*0.16, y0+h*0.32), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw15":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.16, y0+h*0.32), gfxgo.Pt(x1+w*0.24, y0+h*0.32), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw16":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0, y0), gfxgo.Pt(x1, y0), gfxgo.Pt(x1-w*0.16, y1+h*0.28), gfxgo.Pt(x0-w*0.24, y1+h*0.28)}
	case "shdw17":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0, y0), gfxgo.Pt(x1, y0), gfxgo.Pt(x1+w*0.24, y1+h*0.28), gfxgo.Pt(x0+w*0.16, y1+h*0.28)}
	case "shdw18":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.14, y0+h*0.52), gfxgo.Pt(x1-w*0.14, y0+h*0.52), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw19":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0-w*0.12, y1+h*0.36), gfxgo.Pt(x1+w*0.12, y1+h*0.36), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1)}
	case "shdw20":
		dst = [4]gfxgo.Point{gfxgo.Pt(x0+w*0.08, y1+h*0.06), gfxgo.Pt(x1-w*0.08, y1+h*0.06), gfxgo.Pt(x1-w*0.18, y1+h*0.24), gfxgo.Pt(x0+w*0.18, y1+h*0.24)}
	default:
		return gfxgo.Identity(), false
	}
	hm, ok := gfxgo.QuadToQuad(src, dst)
	if !ok {
		return gfxgo.Identity(), false
	}
	return hm, true
}

// computeShadowTransformMatrix 计算带对齐锚点、ScaleX/ScaleY缩放、SkewX/SkewY错切、RotWithShape旋转与prstShdw透视投影的外阴影变换矩阵
// 入参: sh 外阴影效果参数, bounds 本体世界空间包围盒, localMat 图形局部变换矩阵, distScale 阴影距离缩放倍率
// 返回: gfxgo.Matrix 外阴影变换矩阵, bool 是否存在非单位平移、缩放、错切或透视变换
func computeShadowTransformMatrix(sh *SceneEffect, bounds gfxgo.Rect, localMat gfxgo.Matrix, distScale float64) (gfxgo.Matrix, bool) {
	if sh == nil {
		return gfxgo.Identity(), false
	}
	if distScale <= 0 {
		distScale = 1
	}
	effDir := sh.Dir
	if sh.RotWithShape != nil && *sh.RotWithShape {
		effDir += matrixRotationDeg(localMat)
	}
	rad := effDir * math.Pi / 180.0
	dx := sh.Dist * distScale * math.Cos(rad)
	dy := sh.Dist * distScale * math.Sin(rad)
	sx, sy := sh.ScaleX, sh.ScaleY
	if sx == 0 {
		sx = 1
	}
	if sy == 0 {
		sy = 1
	}
	m := gfxgo.Identity()
	changed := false
	if dx != 0 || dy != 0 {
		m = m.Mul(gfxgo.Translate(dx, dy))
		changed = true
	}
	if pm, ok := computePresetShadowPerspectiveMatrix(sh.Preset, bounds); ok {
		m = m.Mul(pm)
		changed = true
	}
	hasScale := math.Abs(sx-1) > 1e-4 || math.Abs(sy-1) > 1e-4
	hasSkew := math.Abs(sh.SkewX) > 1e-4 || math.Abs(sh.SkewY) > 1e-4
	if (hasScale || hasSkew) && !bounds.Empty() {
		ax, ay := resolveAnchorPoint(bounds, sh.Align, "ctr")
		localT := gfxgo.Identity()
		if hasSkew {
			kx := math.Tan(math.Max(-80, math.Min(80, sh.SkewX)) * math.Pi / 180.0)
			ky := math.Tan(math.Max(-80, math.Min(80, sh.SkewY)) * math.Pi / 180.0)
			localT = localT.Mul(gfxgo.Skew(kx, ky))
		}
		if hasScale {
			localT = localT.Mul(gfxgo.Scale(sx, sy))
		}
		m = m.Mul(gfxgo.Translate(ax, ay).Mul(localT).Mul(gfxgo.Translate(-ax, -ay)))
		changed = true
	}
	return m, changed
}

// computeReflectionTransformMatrix 按倒影方向、距离、缩放、错切与对齐锚点计算完整倒影变换矩阵与倒影包围盒
// 入参: rf 倒影效果参数, bounds 本体世界空间包围盒, distScale 距离缩放倍率
// 返回: gfxgo.Matrix 倒影几何变换矩阵, gfxgo.Rect 倒影覆盖包围盒
func computeReflectionTransformMatrix(rf *SceneEffect, bounds gfxgo.Rect, distScale float64) (gfxgo.Matrix, gfxgo.Rect) {
	if rf == nil || bounds.Empty() {
		return gfxgo.Identity(), gfxgo.Rect{}
	}
	if distScale <= 0 {
		distScale = 1
	}
	sx := rf.ScaleX
	if sx == 0 {
		sx = 1
	}
	sy := rf.ScaleY
	if sy == 0 {
		sy = -1
	}
	dir := rf.Dir
	if dir == 0 && rf.Dist > 0 {
		dir = 90.0
	}
	rad := dir * math.Pi / 180.0
	dx := rf.Dist * distScale * math.Cos(rad)
	dy := rf.Dist * distScale * math.Sin(rad)
	ax, ay := resolveAnchorPoint(bounds, rf.Align, "b")
	localT := gfxgo.Identity()
	if math.Abs(rf.SkewX) > 1e-4 || math.Abs(rf.SkewY) > 1e-4 {
		kx := math.Tan(math.Max(-80, math.Min(80, rf.SkewX)) * math.Pi / 180.0)
		ky := math.Tan(math.Max(-80, math.Min(80, rf.SkewY)) * math.Pi / 180.0)
		localT = localT.Mul(gfxgo.Skew(kx, ky))
	}
	localT = localT.Mul(gfxgo.Scale(sx, sy))
	mat := gfxgo.Translate(dx, dy).Mul(gfxgo.Translate(ax, ay)).Mul(localT).Mul(gfxgo.Translate(-ax, -ay))
	return mat, transformRectBounds(bounds, mat)
}

// computeReflectionGradientLine 按FadeDir角度与stPos/endPos起止位置在倒影包围盒内求解渐变渐隐起止点与色标偏移
// 入参: bounds 倒影覆盖包围盒, rf 倒影效果参数
// 返回: p0 渐变起点, p1 渐变终点, stPos 起始色标位置, endPos 终止色标位置
func computeReflectionGradientLine(bounds gfxgo.Rect, rf *SceneEffect) (gfxgo.Point, gfxgo.Point, float64, float64) {
	fadeDir := rf.FadeDir
	if fadeDir == 0 && rf.StartAlpha == 0 && rf.EndAlpha == 0 {
		fadeDir = 90.0
	}
	rad := fadeDir * math.Pi / 180.0
	ux, uy := math.Cos(rad), math.Sin(rad)
	cx, cy := bounds.Center().X, bounds.Center().Y
	halfLen := 0.5 * (math.Abs(bounds.Width()*ux) + math.Abs(bounds.Height()*uy))
	if halfLen <= 1e-6 {
		halfLen = math.Max(bounds.Height()*0.5, 1.0)
	}
	p0 := gfxgo.Pt(cx-ux*halfLen, cy-uy*halfLen)
	p1 := gfxgo.Pt(cx+ux*halfLen, cy+uy*halfLen)
	stPos := clamp01(rf.StartPos)
	endPos := rf.EndPos
	if !rf.HasEndPos && endPos == 0 {
		endPos = 1.0
	}
	endPos = clamp01(endPos)
	if endPos < stPos {
		endPos = stPos
	}
	return p0, p1, stPos, endPos
}

// hasScaledOuterShadow 判断视觉效果是否启用了非单位缩放、错切、随形旋转或透视预设的外阴影
// 入参: eff 视觉效果集合
// 返回: bool 是否需要独立变换层渲染外阴影
func hasScaledOuterShadow(eff *SceneEffects) bool {
	if eff == nil || eff.OuterShadow == nil {
		return false
	}
	sh := eff.OuterShadow
	sx, sy := sh.ScaleX, sh.ScaleY
	return (sx != 0 && math.Abs(sx-1) > 1e-4) || (sy != 0 && math.Abs(sy-1) > 1e-4) || math.Abs(sh.SkewX) > 1e-4 || math.Abs(sh.SkewY) > 1e-4 || sh.Preset != "" || (sh.RotWithShape != nil && *sh.RotWithShape)
}

// stripOuterShadowAndReflection 构造不含外阴影与倒影的剩余效果副本用于SVG分层导出
// 入参: eff 源视觉效果集合, stripOuter 是否同时剥离外阴影
// 返回: *SceneEffects 剩余生效效果副本，无剩余效果时返回nil
func stripOuterShadowAndReflection(eff *SceneEffects, stripOuter bool) *SceneEffects {
	if eff == nil {
		return nil
	}
	cp := *eff
	cp.Reflection = nil
	if stripOuter {
		cp.OuterShadow = nil
	}
	if !hasActiveEffects(&cp) {
		return nil
	}
	return &cp
}

// transformScenePaintForGlyph 将1-EM空间COLR v1渐变画刷经字形矩阵变换到页面空间并解析前景色色标
// 入参: src 源1-EM空间画刷, stopUseFg 各色标是否跟随前景色的标志切片, fg 当前文本前景色, gm 字形到页面空间的仿射矩阵
// 返回: *ScenePaint 变换至页面空间的画刷指针
func transformScenePaintForGlyph(src *ScenePaint, stopUseFg []bool, fg gfxgo.Color, gm gfxgo.Matrix) *ScenePaint {
	if src == nil {
		return nil
	}
	cp := *src
	if len(src.Stops) > 0 {
		stops := make([]SceneGradientStop, len(src.Stops))
		for i, s := range src.Stops {
			col := s.Color
			if i < len(stopUseFg) && stopUseFg[i] {
				col = gfxgo.Color{R: fg.R, G: fg.G, B: fg.B, A: fg.A * s.Color.A}
			}
			stops[i] = SceneGradientStop{Offset: s.Offset, Color: col}
		}
		cp.Stops = stops
	}
	switch cp.Kind {
	case ScenePaintLinear:
		cp.Start = gm.TransformPoint(src.Start)
		cp.End = gm.TransformPoint(src.End)
	case ScenePaintRadial:
		cp.Start = gm.TransformPoint(src.Start)
		cp.End = gm.TransformPoint(src.End)
		sc := matrixScale(gm)
		cp.StartRadius = src.StartRadius * sc
		cp.Radius = src.Radius * sc
	case ScenePaintSweep:
		cp.Start = gm.TransformPoint(src.Start)
		a := gm.AffineParams()
		rot := math.Atan2(a[1], a[0])
		cp.StartAngle = src.StartAngle + rot
		cp.EndAngle = src.EndAngle + rot
	}
	return &cp
}

// scenePaintToGFX 将场景画刷转换为gfxgo.Paint着色器（支持纯色、线性、径向、扫描、路径渐变、图案与图片纹理）
// 入参: ctx 取消Context, p 场景画刷配置, imgCache 共享图像与图案解码缓存
// 返回: gfxgo.Paint 对应的gfxgo着色器画刷
func scenePaintToGFX(ctx context.Context, p ScenePaint, imgCache *renderImageCache) gfxgo.Paint {
	switch p.Kind {
	case ScenePaintSolid:
		return gfxgo.Solid(p.Color)
	case ScenePaintLinear:
		stops := make([]gfxgo.ColorStop, len(p.Stops))
		for i, s := range p.Stops {
			stops[i] = gfxgo.ColorStop{Offset: s.Offset, Color: s.Color}
		}
		return gfxgo.LinearGradient(p.Start, p.End, stops, colrExtendToSpread(p.Spread))
	case ScenePaintRadial:
		stops := make([]gfxgo.ColorStop, len(p.Stops))
		for i, s := range p.Stops {
			stops[i] = gfxgo.ColorStop{Offset: s.Offset, Color: s.Color}
		}
		r := p.Radius
		if r <= 0 && p.StartRadius <= 0 {
			r = 1
		}
		return gfxgo.RadialGradient(p.Start, p.StartRadius, p.End, r, stops, colrExtendToSpread(p.Spread))
	case ScenePaintSweep:
		stops := make([]gfxgo.ColorStop, len(p.Stops))
		for i, s := range p.Stops {
			stops[i] = gfxgo.ColorStop{Offset: s.Offset, Color: s.Color}
		}
		return gfxgo.SweepGradient(p.Start, p.StartAngle, p.EndAngle, stops, colrExtendToSpread(p.Spread))
	case ScenePaintPathGradient:
		return buildPathGradientPaint(p)
	case ScenePaintPattern:
		if imgCache == nil {
			imgCache = newRenderImageCache()
		}
		surf := imgCache.loadPatternSurface(p.Pattern, p.Color, p.BgColor)
		if surf == nil {
			return gfxgo.Solid(p.Color)
		}
		return gfxgo.PatternPaint(gfxgo.PatternSpec{
			Surface: surf,
			Bounds:  gfxgo.RectXYWH(0, 0, 8, 8),
			XStep:   8,
			YStep:   8,
			Matrix:  gfxgo.Identity(),
			Filter:  gfxgo.FilterNearest,
		})
	case ScenePaintImage:
		if len(p.ImageData) == 0 {
			return gfxgo.Solid(gfxgo.Transparent)
		}
		if imgCache == nil {
			imgCache = newRenderImageCache()
		}
		bm, err := imgCache.loadBitmapWithEffects(ctx, p.ImageData, p.ImageEffects)
		if err != nil || bm == nil || bm.surf == nil {
			return gfxgo.Solid(gfxgo.Transparent)
		}
		surf := bm.surf
		imgW, imgH := surf.Width, surf.Height
		b := p.Bounds
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, float64(imgW), float64(imgH))
		}
		if p.Tile {
			spread := gfxgo.SpreadRepeat
			if p.TileFlip == "x" || p.TileFlip == "y" {
				if flipped := buildFlippedTileRGBA(bm.ensureRGBA(), p.TileFlip); flipped != nil {
					if fs, ferr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); ferr == nil {
						surf = fs
						imgW, imgH = fs.Width, fs.Height
					}
				}
			} else if p.TileFlip == "xy" {
				spread = gfxgo.SpreadReflect
			}
			m := buildTileImageMatrix(b, imgW, imgH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
			paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
			paint.Image.Spread = spread
			return paint
		}
		drawRect, _ := computeImageCropRect(b, p.Crop)
		sx := drawRect.Width() / math.Max(float64(imgW), 1)
		sy := drawRect.Height() / math.Max(float64(imgH), 1)
		m := gfxgo.Translate(drawRect.Min.X, drawRect.Min.Y).Mul(gfxgo.Scale(sx, sy))
		paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
		paint.Image.Spread = gfxgo.SpreadNone
		return paint
	default:
		return gfxgo.Solid(gfxgo.Transparent)
	}
}

// sceneStrokeToGFX 将场景描边规格转换为gfxgo.StrokeStyle
// 入参: st 场景描边规格, closed 目标路径是否闭合（决定内对齐是否生效）
// 返回: gfxgo.StrokeStyle 对应的gfxgo描边样式
func sceneStrokeToGFX(st *SceneStroke, closed bool) gfxgo.StrokeStyle {
	var miter *float64
	if st.MiterLimit > 0 {
		m := st.MiterLimit
		miter = &m
	}
	align := gfxgo.AlignCenter
	if st.Align == "in" && closed {
		align = gfxgo.AlignInside
	}
	return gfxgo.StrokeStyle{
		Width:      st.Width,
		MiterLimit: miter,
		Cap:        st.Cap,
		Join:       st.Join,
		Align:      align,
		DashOffset: st.DashOffset,
		Dashes:     st.Dash,
	}
}

// pathHasClosedSubpath 判断路径是否包含至少一个闭合子路径
// 入参: p 目标矢量路径
// 返回: bool 是否包含闭合子路径
func pathHasClosedSubpath(p gfxgo.Path) bool {
	for seg := range p.Segments() {
		if seg.Verb == gfxgo.VerbClose {
			return true
		}
	}
	return false
}

// offsetPathNormal 沿展平子路径法向偏移生成平行轨迹路径以支持非对称复合线型
// 入参: p 源矢量路径, offset 法向偏移距离pt
// 返回: gfxgo.Path 偏移后的平行轨迹路径
func offsetPathNormal(p gfxgo.Path, offset float64) gfxgo.Path {
	if p.Empty() || math.Abs(offset) <= 1e-6 {
		return p
	}
	flat := p.Flatten(0.35)
	var out gfxgo.PathBuilder
	var cur []gfxgo.Point
	flush := func(closed bool) {
		if len(cur) < 2 {
			cur = cur[:0]
			return
		}
		n := len(cur)
		if closed && cur[0].Dist(cur[n-1]) < 1e-6 {
			cur = cur[:n-1]
			n = len(cur)
			if n < 2 {
				cur = cur[:0]
				return
			}
		}
		norms := make([]gfxgo.Point, n)
		for i := 0; i < n; i++ {
			var pPrev, pNext gfxgo.Point
			hasPrev, hasNext := false, false
			if i > 0 {
				pPrev = cur[i-1]
				hasPrev = true
			} else if closed {
				pPrev = cur[n-1]
				hasPrev = true
			}
			if i+1 < n {
				pNext = cur[i+1]
				hasNext = true
			} else if closed {
				pNext = cur[0]
				hasNext = true
			}
			var n1, n2 gfxgo.Point
			if hasPrev {
				d := cur[i].Sub(pPrev).Norm()
				n1 = gfxgo.Pt(-d.Y, d.X)
			}
			if hasNext {
				d := pNext.Sub(cur[i]).Norm()
				n2 = gfxgo.Pt(-d.Y, d.X)
			}
			if hasPrev && hasNext {
				bis := n1.Add(n2)
				if bis.LenSq() > 1e-9 {
					bu := bis.Norm()
					denom := bu.Dot(n1)
					if denom < 0.35 {
						denom = 0.35
					}
					norms[i] = bu.Scale(1.0 / denom)
				} else {
					norms[i] = n1
				}
			} else if hasNext {
				norms[i] = n2
			} else {
				norms[i] = n1
			}
		}
		for i := 0; i < n; i++ {
			pt := cur[i].Add(norms[i].Scale(offset))
			if i == 0 {
				out.MoveTo(pt)
			} else {
				out.LineTo(pt)
			}
		}
		if closed {
			out.Close()
		}
		cur = cur[:0]
	}
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			flush(false)
			cur = append(cur, seg.P0)
		case gfxgo.VerbLine:
			cur = append(cur, seg.P0)
		case gfxgo.VerbClose:
			flush(true)
		}
	}
	flush(false)
	return out.Build()
}

// recordStrokeWithCompound 将支持单线、双线、粗细双线、细粗双线、三线与内对齐的描边录制到Recorder
// 入参: rec gfxgo命令录制器, path 目标矢量路径, st 场景描边规格, paint 描边着色器画刷
func recordStrokeWithCompound(rec *gfxgo.Recorder, path gfxgo.Path, st *SceneStroke, paint gfxgo.Paint) {
	if path.Empty() || st == nil || st.Width <= 0 {
		return
	}
	closed := pathHasClosedSubpath(path)
	baseStyle := sceneStrokeToGFX(st, closed)
	w := st.Width
	switch st.Compound {
	case "dbl":
		outer, err1 := gfxgo.StrokePath(path, baseStyle)
		gapStyle := baseStyle
		gapStyle.Width = w / 3.0
		gapStyle.Align = gfxgo.AlignCenter
		inner, err2 := gfxgo.StrokePath(path, gapStyle)
		if err1 == nil && err2 == nil && !outer.Empty() && !inner.Empty() {
			if combined, err := gfxgo.Combine(outer, inner, gfxgo.BoolSubtract, 0.2); err == nil && !combined.Empty() {
				rec.Fill(combined, gfxgo.FillNonZero, paint)
				return
			}
		}
		rec.Stroke(path, baseStyle, paint)
	case "tri":
		outer, err1 := gfxgo.StrokePath(path, baseStyle)
		gapStyle := baseStyle
		gapStyle.Width = w * 0.72
		gapStyle.Align = gfxgo.AlignCenter
		gap, err2 := gfxgo.StrokePath(path, gapStyle)
		midStyle := baseStyle
		midStyle.Width = w * 0.36
		midStyle.Align = gfxgo.AlignCenter
		if err1 == nil && err2 == nil && !outer.Empty() && !gap.Empty() {
			if ring, err := gfxgo.Combine(outer, gap, gfxgo.BoolSubtract, 0.2); err == nil && !ring.Empty() {
				rec.Fill(ring, gfxgo.FillNonZero, paint)
				rec.Stroke(path, midStyle, paint)
				return
			}
		}
		rec.Stroke(path, baseStyle, paint)
	case "thickThin":
		thick := baseStyle
		thick.Width = w * 0.55
		thick.Align = gfxgo.AlignCenter
		thin := baseStyle
		thin.Width = w * 0.22
		thin.Align = gfxgo.AlignCenter
		rec.Stroke(offsetPathNormal(path, -w*0.225), thick, paint)
		rec.Stroke(offsetPathNormal(path, w*0.39), thin, paint)
	case "thinThick":
		thin := baseStyle
		thin.Width = w * 0.22
		thin.Align = gfxgo.AlignCenter
		thick := baseStyle
		thick.Width = w * 0.55
		thick.Align = gfxgo.AlignCenter
		rec.Stroke(offsetPathNormal(path, -w*0.39), thin, paint)
		rec.Stroke(offsetPathNormal(path, w*0.225), thick, paint)
	default:
		rec.Stroke(path, baseStyle, paint)
	}
}

// hasActiveEffects 判断SceneEffects是否启用了任意可见视觉效果
// 入参: eff 视觉效果集合
// 返回: bool 是否包含至少一项激活效果
func hasActiveEffects(eff *SceneEffects) bool {
	if eff == nil {
		return false
	}
	return eff.OuterShadow != nil || eff.InnerShadow != nil || eff.Glow != nil || eff.SoftEdge != nil || eff.Reflection != nil || eff.Blur != nil
}

// buildReflectionMaskScene 构造支持任意渐隐方向与起止位置的倒影SoftMask矢量场景
// 入参: bounds 倒影覆盖区域矩形, rf 倒影效果参数
// 返回: *gfxgo.Scene 线性渐隐遮罩矢量场景
func buildReflectionMaskScene(bounds gfxgo.Rect, rf *SceneEffect) *gfxgo.Scene {
	rec := gfxgo.NewRecorder()
	var pb gfxgo.PathBuilder
	pb.AddRect(bounds)
	p0, p1, stPos, endPos := computeReflectionGradientLine(bounds, rf)
	stops := make([]gfxgo.ColorStop, 0, 4)
	if stPos > 1e-4 {
		stops = append(stops, gfxgo.ColorStop{Offset: 0, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: float32(clamp01(rf.StartAlpha))}})
	}
	stops = append(stops, gfxgo.ColorStop{Offset: stPos, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: float32(clamp01(rf.StartAlpha))}})
	stops = append(stops, gfxgo.ColorStop{Offset: endPos, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: float32(clamp01(rf.EndAlpha))}})
	if endPos < 1-1e-4 {
		stops = append(stops, gfxgo.ColorStop{Offset: 1, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: float32(clamp01(rf.EndAlpha))}})
	}
	rec.Fill(pb.Build(), gfxgo.FillNonZero, gfxgo.LinearGradient(p0, p1, stops, gfxgo.SpreadPad))
	return rec.Finish()
}

// recordWithEffectsMatrix 携带局部变换矩阵按标准视觉合成顺序叠加外阴影、发光、柔边、模糊、内阴影与倒影效果
// 入参: rec gfxgo命令录制器, eff 视觉效果集合, worldBounds 世界空间本体包围盒, localMat 对象局部变换矩阵, distScale 效果偏移距离倍率, filterScale 滤镜像素缩放倍率, draw 本体绘制闭包
func recordWithEffectsMatrix(rec *gfxgo.Recorder, eff *SceneEffects, worldBounds gfxgo.Rect, localMat gfxgo.Matrix, distScale, filterScale float64, draw func(r *gfxgo.Recorder)) {
	if !hasActiveEffects(eff) {
		draw(rec)
		return
	}
	if distScale <= 0 {
		distScale = 1
	}
	if filterScale <= 0 {
		filterScale = 1
	}
	if sh := eff.OuterShadow; sh != nil {
		sigma := math.Max(sh.Blur*filterScale*0.5, 0)
		rec.Save()
		if shMat, hasMat := computeShadowTransformMatrix(sh, worldBounds, localMat, distScale); hasMat {
			rec.Concat(shMat)
		}
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: gfxgo.DropShadowFilter{
				Radius:     sigma,
				Color:      sh.Color,
				ShadowOnly: true,
			},
		})
		draw(rec)
		rec.PopLayer()
		rec.Restore()
	}
	if gl := eff.Glow; gl != nil && gl.Radius > 0 {
		sigma := math.Max(gl.Radius*filterScale*0.5, 0.5)
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: gfxgo.GlowFilter{
				Radius:   sigma,
				Color:    gl.Color,
				GlowOnly: true,
			},
		})
		draw(rec)
		rec.PopLayer()
	}
	clipBlurNoGrow := eff.Blur != nil && eff.Blur.Radius > 0 && eff.Blur.Grow != nil && !*eff.Blur.Grow && !worldBounds.Empty()
	if clipBlurNoGrow {
		rec.PushClip(rectToPath(worldBounds), gfxgo.FillNonZero)
	}
	pushedMain := 0
	if se := eff.SoftEdge; se != nil && se.Radius > 0 {
		radPx := math.Max(se.Radius*filterScale, 0.5)
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter:   gfxgo.SoftEdgeFilter{Radius: radPx},
		})
		pushedMain++
	}
	if bl := eff.Blur; bl != nil && bl.Radius > 0 {
		sigma := math.Max(bl.Radius*filterScale*0.5, 0.5)
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter:   gfxgo.BlurFilter{Radius: sigma},
		})
		pushedMain++
	}
	if is := eff.InnerShadow; is != nil {
		rad := is.Dir * math.Pi / 180.0
		ox := is.Dist * math.Cos(rad) * filterScale
		oy := is.Dist * math.Sin(rad) * filterScale
		sigma := math.Max(is.Blur*filterScale*0.5, 0.5)
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: gfxgo.InnerShadowFilter{
				DX:     ox,
				DY:     oy,
				Radius: sigma,
				Color:  is.Color,
			},
		})
		pushedMain++
	}
	draw(rec)
	for pushedMain > 0 {
		rec.PopLayer()
		pushedMain--
	}
	if clipBlurNoGrow {
		rec.PopClip()
	}
	if rf := eff.Reflection; rf != nil && !worldBounds.Empty() {
		reflMat, reflBounds := computeReflectionTransformMatrix(rf, worldBounds, distScale)
		if !reflBounds.Empty() {
			maskScene := buildReflectionMaskScene(reflBounds, rf)
			layer := gfxgo.LayerSpec{
				Isolated: true,
				Mask: &gfxgo.SoftMask{
					Scene:  maskScene,
					Bounds: reflBounds,
					Matrix: gfxgo.Identity(),
					Mode:   gfxgo.MaskAlpha,
				},
			}
			if rf.Blur > 0 {
				layer.Filter = gfxgo.BlurFilter{Radius: math.Max(rf.Blur*filterScale*0.5, 0.5)}
			}
			rec.Save()
			rec.PushLayer(layer)
			rec.Concat(reflMat)
			draw(rec)
			rec.PopLayer()
			rec.Restore()
		}
	}
}

// resolvePageBackground 计算页面有效背景色（渲染选项优先，其次页面自身背景，默认纯白）
// 入参: page 页面场景, opts 渲染选项
// 返回: gfxgo.Color 生效的页面背景色
func resolvePageBackground(page *PageScene, opts RenderOptions) gfxgo.Color {
	if opts.Background != nil {
		return *opts.Background
	}
	if page != nil && page.Background.A > 0 {
		return page.Background
	}
	return gfxgo.White
}

// computePageViewport 按页面逻辑尺寸、DPI、Scale与局部像素Region视口计算输出像素尺寸、有效缩放倍率与视口变换矩阵
// 入参: page 页面场景, opts 渲染选项
// 返回: int 输出像素宽度, int 输出像素高度, float64 有效像素缩放倍率, gfxgo.Matrix 逻辑到像素视口变换矩阵, error 页面或视口尺寸非法错误
func computePageViewport(page *PageScene, opts RenderOptions) (pxW, pxH int, scale float64, transform gfxgo.Matrix, err error) {
	if page == nil || page.Width <= 0 || page.Height <= 0 {
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("empty page dimensions")
	}
	dpi := opts.DPI
	if dpi <= 0 {
		dpi = defaultRenderDPI
	}
	mul := opts.Scale
	if mul <= 0 {
		mul = 1.0
	}
	scale = (dpi / 72.0) * mul
	if opts.Region != nil {
		if opts.Region.Empty() {
			return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("empty render region")
		}
		pxW = opts.Region.Dx()
		pxH = opts.Region.Dy()
		transform = gfxgo.Translate(-float64(opts.Region.Min.X), -float64(opts.Region.Min.Y)).Mul(gfxgo.Scale(scale, scale))
		return pxW, pxH, scale, transform, nil
	}
	pxW = max(1, int(math.Ceil(page.Width*scale)))
	pxH = max(1, int(math.Ceil(page.Height*scale)))
	transform = gfxgo.Scale(scale, scale)
	return pxW, pxH, scale, transform, nil
}

// buildGFXRenderOptions 汇总页面变换、背景色、并发工作线程数与可选资源上限为gfxgo.RenderOptions（Limits为nil时不施加默认限制）
// 入参: bg 生效页面背景色, transform 视口仿射变换矩阵, opts 渲染选项
// 返回: gfxgo.RenderOptions gfxgo底层光栅化渲染选项
func buildGFXRenderOptions(bg gfxgo.Color, transform gfxgo.Matrix, opts RenderOptions) gfxgo.RenderOptions {
	var limits gfxgo.Limits
	if opts.Limits != nil {
		limits = *opts.Limits
	}
	return gfxgo.RenderOptions{
		Transform:  transform,
		Background: &bg,
		Workers:    opts.Workers,
		GlyphCache: gfxgo.DefaultGlyphCache(),
		Limits:     limits,
	}
}

// compilePageSceneToGFXScaledWithWarning 携带可选诊断回调将PageScene编译为不可变gfxgo.Scene
// 入参: ctx 取消Context, page 页面场景, fonts 字体目录, imgCache 共享图像缓存, scale 像素缩放倍率, warn 非致命诊断回调函数
// 返回: *gfxgo.Scene 编译后的不可变gfxgo场景, error 参数或取消错误
func compilePageSceneToGFXScaledWithWarning(ctx context.Context, page *PageScene, fonts *fontCatalog, imgCache *renderImageCache, scale float64, warn WarningFunc) (*gfxgo.Scene, error) {
	if page == nil {
		return nil, fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if imgCache == nil {
		imgCache = newRenderImageCache()
	}
	if scale <= 0 {
		scale = 1.0
	}
	rc := &renderContext{ctx: ctx, fonts: fonts, imgCache: imgCache, warning: warn, scale: scale, ctm: gfxgo.Identity()}
	rec := gfxgo.NewRecorder()
	if err := recordSceneElements(rec, page.Elements, rc); err != nil {
		return nil, err
	}
	return rec.Finish(), nil
}

// recordSceneElements 递归将SceneElement序列（含带效果合成组与裁剪栈）录制到gfxgo.Recorder并防范恶意深层组递归栈溢出
// 入参: rec gfxgo命令录制器, elems 场景元素切片, rc 场景编译状态
// 返回: error Context取消错误
func recordSceneElements(rec *gfxgo.Recorder, elems []SceneElement, rc *renderContext) error {
	if rc.depth >= maxSceneGroupRecursionDepth {
		return nil
	}
	type groupFrame struct {
		pushedLayer bool
		prevCTM     gfxgo.Matrix
	}
	groupStack := make([]groupFrame, 0, 8)
	clipDepth := 0
	for i := 0; i < len(elems); i++ {
		if err := rc.ctx.Err(); err != nil {
			return err
		}
		el := elems[i]
		switch el.Kind {
		case SceneElementPath:
			recordScenePath(rec, el.Path, rc)
		case SceneElementText:
			recordSceneText(rec, el.Text, rc)
		case SceneElementImage:
			recordSceneImage(rec, el.Image, rc)
		case SceneElementClipPush:
			if el.Clip != nil && !el.Clip.Path.Empty() {
				cp := el.Clip.Path
				if !el.Clip.Matrix.IsZero() && !el.Clip.Matrix.IsIdentity() {
					cp = cp.Transform(el.Clip.Matrix)
				}
				rec.PushClip(cp, el.Clip.Rule)
				clipDepth++
			}
		case SceneElementClipPop:
			if clipDepth > 0 {
				rec.PopClip()
				clipDepth--
			}
		case SceneElementGroupPush:
			if el.Group != nil && hasActiveEffects(el.Group.Effects) && rc.effectDepth < maxEffectGroupRecursionDepth {
				endIdx := findMatchingGroupPop(elems, i)
				subRC := *rc
				subRC.depth = rc.depth + 1
				subRC.effectDepth = rc.effectDepth + 1
				localMat := el.Group.Matrix
				if !localMat.IsZero() && !localMat.IsIdentity() {
					subRC.ctm = rc.ctm.Mul(localMat)
				}
				subRec := gfxgo.NewRecorder()
				if err := recordSceneElements(subRec, elems[i+1:endIdx], &subRC); err != nil {
					return err
				}
				subScene := subRec.Finish()
				worldBounds := transformRectBounds(subScene.Bounds(), localMat)
				distScale := matrixScale(localMat)
				filterScale := effectiveRenderScale(rc, localMat)
				rec.Save()
				useOp := el.Group.Opacity > 0 && el.Group.Opacity < 1
				if useOp {
					op := float32(el.Group.Opacity)
					rec.PushLayer(gfxgo.LayerSpec{Opacity: &op, Isolated: true})
				}
				recordWithEffectsMatrix(rec, el.Group.Effects, worldBounds, localMat, distScale, filterScale, func(r *gfxgo.Recorder) {
					r.Save()
					if !localMat.IsZero() && !localMat.IsIdentity() {
						r.Concat(localMat)
					}
					r.DrawScene(subScene, gfxgo.Identity(), 1)
					r.Restore()
				})
				if useOp {
					rec.PopLayer()
				}
				rec.Restore()
				i = endIdx
				continue
			}
			rec.Save()
			pushedLayer := false
			prevCTM := rc.ctm
			if el.Group != nil {
				if !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
					rec.Concat(el.Group.Matrix)
					rc.ctm = rc.ctm.Mul(el.Group.Matrix)
				}
				if el.Group.Opacity > 0 && el.Group.Opacity < 1 {
					op := float32(el.Group.Opacity)
					rec.PushLayer(gfxgo.LayerSpec{Opacity: &op, Isolated: true})
					pushedLayer = true
				}
			}
			groupStack = append(groupStack, groupFrame{pushedLayer: pushedLayer, prevCTM: prevCTM})
		case SceneElementGroupPop:
			if len(groupStack) > 0 {
				top := groupStack[len(groupStack)-1]
				groupStack = groupStack[:len(groupStack)-1]
				if top.pushedLayer {
					rec.PopLayer()
				}
				rc.ctm = top.prevCTM
				rec.Restore()
			}
		}
	}
	for len(groupStack) > 0 {
		top := groupStack[len(groupStack)-1]
		groupStack = groupStack[:len(groupStack)-1]
		if top.pushedLayer {
			rec.PopLayer()
		}
		rc.ctm = top.prevCTM
		rec.Restore()
	}
	for clipDepth > 0 {
		rec.PopClip()
		clipDepth--
	}
	return nil
}

// findMatchingGroupPop 在元素切片中查找与指定GroupPush索引配对的GroupPop索引
// 入参: elems 场景元素切片, startIdx 起始GroupPush元素索引
// 返回: int 配对的GroupPop索引，未找到时返回切片长度
func findMatchingGroupPop(elems []SceneElement, startIdx int) int {
	depth := 1
	for j := startIdx + 1; j < len(elems); j++ {
		switch elems[j].Kind {
		case SceneElementGroupPush:
			depth++
		case SceneElementGroupPop:
			depth--
			if depth == 0 {
				return j
			}
		}
	}
	return len(elems)
}

// paintNoRotateWithShape 当画刷声明RotWithShape=false且矩阵含旋转或翻转时将填充展开到未旋转世界空间
// 入参: p 源场景画刷, path 局部矢量路径, mat 元素局部变换矩阵
// 返回: ScenePaint 世界空间画刷, gfxgo.Path 变换后的世界空间路径, bool 是否执行了世界空间展开
func paintNoRotateWithShape(p ScenePaint, path gfxgo.Path, mat gfxgo.Matrix) (ScenePaint, gfxgo.Path, bool) {
	if p.RotWithShape == nil || *p.RotWithShape {
		return p, path, false
	}
	if p.Kind == ScenePaintNone || p.Kind == ScenePaintSolid || mat.IsZero() || mat.IsIdentity() {
		return p, path, false
	}
	a := mat.AffineParams()
	if math.Abs(a[1]) <= 1e-6 && math.Abs(a[2]) <= 1e-6 && a[0] > 0 && a[3] > 0 {
		return p, path, false
	}
	worldPath := path.Transform(mat)
	wb := worldPath.Bounds()
	if wb.Empty() {
		return p, path, false
	}
	wp := p
	wp.RotWithShape = nil
	switch p.Kind {
	case ScenePaintLinear:
		dir := p.End.Sub(p.Start)
		u := gfxgo.Pt(1, 0)
		if dir.LenSq() > 1e-12 {
			u = dir.Norm()
		}
		wc := wb.Center()
		halfLen := 0.5 * (math.Abs(wb.Width()*u.X) + math.Abs(wb.Height()*u.Y))
		if halfLen <= 1e-6 {
			halfLen = 0.5
		}
		wp.Start = gfxgo.Pt(wc.X-u.X*halfLen, wc.Y-u.Y*halfLen)
		wp.End = gfxgo.Pt(wc.X+u.X*halfLen, wc.Y+u.Y*halfLen)
		wp.Bounds = wb
	case ScenePaintRadial:
		wc := wb.Center()
		ft := p.FillToRect
		if ft[0] != 0 || ft[1] != 0 || ft[2] != 0 || ft[3] != 0 {
			fx := clamp01(0.5 * (ft[0] + (1.0 - ft[2])))
			fy := clamp01(0.5 * (ft[1] + (1.0 - ft[3])))
			wc = gfxgo.Pt(wb.Min.X+wb.Width()*fx, wb.Min.Y+wb.Height()*fy)
		}
		r := math.Max(
			math.Max(wc.Dist(wb.Min), wc.Dist(wb.Max)),
			math.Max(wc.Dist(gfxgo.Pt(wb.Max.X, wb.Min.Y)), wc.Dist(gfxgo.Pt(wb.Min.X, wb.Max.Y))),
		)
		if r <= 1e-6 {
			r = 1
		}
		wp.Start = wc
		wp.End = wc
		wp.Radius = r
		wp.Bounds = wb
	case ScenePaintPathGradient, ScenePaintImage:
		wp.Bounds = wb
	}
	return wp, worldPath, true
}

// recordScenePath 将单个ScenePath元素（含图案、路径渐变、RotWithShape=false、复合线型与视觉效果）录制到gfxgo.Recorder
// 入参: rec gfxgo命令录制器, p 矢量路径图元, rc 场景编译状态
func recordScenePath(rec *gfxgo.Recorder, p *ScenePath, rc *renderContext) {
	if p == nil || p.Path.Empty() {
		return
	}
	hasFill := p.Fill.Kind != ScenePaintNone
	hasStroke := p.Stroke != nil && p.Stroke.Paint.Kind != ScenePaintNone && p.Stroke.Width > 0
	if !hasFill && !hasStroke {
		return
	}
	worldFill, worldPath, noRotFill := ScenePaint{}, gfxgo.Path{}, false
	if hasFill {
		worldFill, worldPath, noRotFill = paintNoRotateWithShape(p.Fill, p.Path, p.Matrix)
	}
	hasMat := !p.Matrix.IsZero() && !p.Matrix.IsIdentity()
	hasEff := hasActiveEffects(p.Effects)
	rec.Save()
	useLayer := p.Opacity > 0 && p.Opacity < 1
	if useLayer {
		op := float32(p.Opacity)
		rec.PushLayer(gfxgo.LayerSpec{Opacity: &op, Isolated: true})
	}
	drawCore := func(r *gfxgo.Recorder) {
		if hasFill {
			if noRotFill {
				r.Fill(worldPath, p.FillRule, scenePaintToGFX(rc.ctx, worldFill, rc.imgCache))
			} else {
				r.Fill(p.Path, p.FillRule, scenePaintToGFX(rc.ctx, p.Fill, rc.imgCache))
			}
		}
		if hasStroke {
			if noRotFill {
				r.Save()
				if hasMat {
					r.Concat(p.Matrix)
				}
				recordStrokeWithCompound(r, p.Path, p.Stroke, scenePaintToGFX(rc.ctx, p.Stroke.Paint, rc.imgCache))
				r.Restore()
			} else {
				recordStrokeWithCompound(r, p.Path, p.Stroke, scenePaintToGFX(rc.ctx, p.Stroke.Paint, rc.imgCache))
			}
		}
	}
	if !hasEff {
		if !noRotFill && hasMat {
			rec.Concat(p.Matrix)
		}
		drawCore(rec)
	} else {
		var worldBounds gfxgo.Rect
		if noRotFill {
			worldBounds = worldPath.Bounds()
		} else if hasMat {
			worldBounds = p.Path.Transform(p.Matrix).Bounds()
		} else {
			worldBounds = p.Path.Bounds()
		}
		distScale := matrixScale(p.Matrix)
		filterScale := effectiveRenderScale(rc, p.Matrix)
		recordWithEffectsMatrix(rec, p.Effects, worldBounds, p.Matrix, distScale, filterScale, func(r *gfxgo.Recorder) {
			if !noRotFill && hasMat {
				r.Save()
				r.Concat(p.Matrix)
				drawCore(r)
				r.Restore()
			} else {
				drawCore(r)
			}
		})
	}
	if useLayer {
		rec.PopLayer()
	}
	rec.Restore()
}

// verticalPunctStyle 返回无GSUB vert替换表时东亚竖排标点的旋转或右上象限偏移模式
// 入参: r 标点字符Unicode码点
// 返回: vertPunctKind 东亚竖排标点修正模式
func verticalPunctStyle(r rune) vertPunctKind {
	switch r {
	case '（', '）', '《', '》', '【', '】', '「', '」', '『', '』', '〈', '〉', '〔', '〕', '｛', '｝', '［', '］', '〖', '〗',
		'“', '”', '‘', '’', '·', '‧',
		'—', '–', '―', '…', '‥', '～', '〜', '＝', '：', '；', '－':
		return vertPunctRotate90
	case '。', '，', '、', '．':
		return vertPunctTopRight
	}
	return vertPunctNormal
}

// effectiveUnderlineStyle 返回文本生效的下划线样式标识
// 入参: t 场景文本图元
// 返回: string 生效的下划线样式名，无下划线时返回空串
func effectiveUnderlineStyle(t *SceneText) string {
	if t.UnderlineStyle != "" && t.UnderlineStyle != "none" {
		return t.UnderlineStyle
	}
	if t.Underline {
		return "single"
	}
	return ""
}

// appendUnderlineDecor 按17种ECMA-376标准下划线样式生成横排或竖排矢量描边/填充装饰路径
// 入参: uStyle 生效下划线样式名, vertical 是否为竖排堆叠模式, x0 起点横坐标, y0 起点纵坐标, length 装饰线总长度, size 字号pt, thick 基础线宽pt, uColor 下划线颜色, hasExplicitColor 是否显式指定独立下划线颜色, fdB 填充装饰路径构建器, decors 描边装饰切片指针
func appendUnderlineDecor(uStyle string, vertical bool, x0, y0, length, size, thick float64, uColor gfxgo.Color, hasExplicitColor bool, fdB *gfxgo.PathBuilder, decors *[]textStrokeDecor) {
	if length <= 0 {
		return
	}
	heavy := thick * 2.0
	addLine := func(offset, width float64, dash []float64) {
		var lp gfxgo.PathBuilder
		if vertical {
			lp.MoveTo(gfxgo.Pt(x0+offset, y0))
			lp.LineTo(gfxgo.Pt(x0+offset, y0+length))
		} else {
			lp.MoveTo(gfxgo.Pt(x0, y0+offset))
			lp.LineTo(gfxgo.Pt(x0+length, y0+offset))
		}
		*decors = append(*decors, textStrokeDecor{path: lp.Build(), width: width, dash: dash, color: uColor})
	}
	addWave := func(offset, width float64) {
		var lp gfxgo.PathBuilder
		step := math.Max(size*0.24, 2.5)
		amp := math.Max(size*0.09, 0.9)
		sign := 1.0
		if vertical {
			cx := x0 + offset + amp
			lp.MoveTo(gfxgo.Pt(cx, y0))
			for y := y0; y < y0+length; y += step {
				ny := math.Min(y+step, y0+length)
				my := 0.5 * (y + ny)
				lp.QuadTo(gfxgo.Pt(cx+sign*amp, my), gfxgo.Pt(cx, ny))
				sign = -sign
			}
		} else {
			cy := y0 + offset + amp
			lp.MoveTo(gfxgo.Pt(x0, cy))
			for x := x0; x < x0+length; x += step {
				nx := math.Min(x+step, x0+length)
				mx := 0.5 * (x + nx)
				lp.QuadTo(gfxgo.Pt(mx, cy+sign*amp), gfxgo.Pt(nx, cy))
				sign = -sign
			}
		}
		*decors = append(*decors, textStrokeDecor{path: lp.Build(), width: width, color: uColor})
	}
	switch uStyle {
	case "thick":
		addLine(thick, heavy, nil)
	case "double":
		var lp gfxgo.PathBuilder
		if vertical {
			lp.MoveTo(gfxgo.Pt(x0, y0))
			lp.LineTo(gfxgo.Pt(x0, y0+length))
			lp.MoveTo(gfxgo.Pt(x0+thick*2.2, y0))
			lp.LineTo(gfxgo.Pt(x0+thick*2.2, y0+length))
		} else {
			lp.MoveTo(gfxgo.Pt(x0, y0))
			lp.LineTo(gfxgo.Pt(x0+length, y0))
			lp.MoveTo(gfxgo.Pt(x0, y0+thick*2.2))
			lp.LineTo(gfxgo.Pt(x0+length, y0+thick*2.2))
		}
		*decors = append(*decors, textStrokeDecor{path: lp.Build(), width: thick * 0.85, color: uColor})
	case "dotted":
		addLine(thick*0.5, thick, []float64{thick, thick * 1.5})
	case "dottedHeavy":
		addLine(thick, heavy, []float64{heavy, heavy * 1.2})
	case "dash", "dashed":
		addLine(thick*0.5, thick, []float64{thick * 4, thick * 2.5})
	case "dashedHeavy":
		addLine(thick, heavy, []float64{heavy * 3.5, heavy * 2.0})
	case "dashLong":
		addLine(thick*0.5, thick, []float64{thick * 8, thick * 3.0})
	case "dashLongHeavy":
		addLine(thick, heavy, []float64{heavy * 6, heavy * 2.5})
	case "dotDash":
		addLine(thick*0.5, thick, []float64{thick * 4, thick * 2, thick, thick * 2})
	case "dashDotHeavy":
		addLine(thick, heavy, []float64{heavy * 3.5, heavy * 1.8, heavy, heavy * 1.8})
	case "dotDotDash":
		addLine(thick*0.5, thick, []float64{thick * 4, thick * 2, thick, thick * 2, thick, thick * 2})
	case "dashDotDotHeavy":
		addLine(thick, heavy, []float64{heavy * 3.5, heavy * 1.6, heavy, heavy * 1.6, heavy, heavy * 1.6})
	case "wave", "wavy":
		addWave(0, math.Max(thick*0.9, 0.5))
	case "wavyHeavy":
		addWave(0, math.Max(thick*1.8, 1.0))
	case "wavyDouble":
		gap := math.Max(size*0.18, thick*2.2)
		w := math.Max(thick*0.8, 0.45)
		addWave(0, w)
		addWave(gap, w)
	default:
		if hasExplicitColor {
			addLine(thick*0.5, thick, nil)
		} else if vertical {
			fdB.AddRect(gfxgo.RectXYWH(x0, y0, thick, length))
		} else {
			fdB.AddRect(gfxgo.RectXYWH(x0, y0, length, thick))
		}
	}
}

// buildTextRenderData 构建SceneText的合并单色字形轮廓、彩色图层、位图字形、竖排修正与全部装饰线路径
// 入参: t 场景文本图元, fonts 字体目录
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderData(t *SceneText, fonts *fontCatalog) textBuildResult {
	return buildTextRenderDataCore(t, fonts, nil, 0)
}

// buildTextRenderDataWithDPI 按目标回退DPI构建SceneText的合并单色字形轮廓、彩色图层、位图字形与装饰线路径
// 入参: t 场景文本图元, fonts 字体目录, fallbackDPI 位图字形PPEM计算采用的回退DPI（0采用默认倍率）
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderDataWithDPI(t *SceneText, fonts *fontCatalog, fallbackDPI float64) textBuildResult {
	return buildTextRenderDataCore(t, fonts, nil, fallbackDPI)
}

// buildTextRenderDataCore 按目标字体目录、共享渲染缓存与回退DPI展开SceneText的全部矢量与位图字形数据
// 入参: t 场景文本图元, fonts 字体目录, imgCache 共享渲染缓存（fonts为空时提供字体切片去重缓存）, fallbackDPI 回退DPI
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderDataCore(t *SceneText, fonts *fontCatalog, imgCache *renderImageCache, fallbackDPI float64) textBuildResult {
	return buildTextRenderDataEx(t, fonts, imgCache, fallbackDPI, false)
}

// buildTextRenderDataEx 按目标字体目录、共享渲染缓存、回退DPI与GlyphRun开关展开SceneText渲染数据
// 入参: t 场景文本图元, fonts 字体目录, imgCache 共享渲染缓存, fallbackDPI 回退DPI, allowGlyphRuns 是否将常规单色字形打包为gfxgo.GlyphRun
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderDataEx(t *SceneText, fonts *fontCatalog, imgCache *renderImageCache, fallbackDPI float64, allowGlyphRuns bool) textBuildResult {
	var res textBuildResult
	size := t.FontSize
	if size <= 0 {
		size = 11
	}
	ascMetric, descMetric := size*0.85, size*0.15
	if fonts != nil {
		if a, d, _ := fonts.lineMetricsWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size); a > 0 || d > 0 {
			ascMetric, descMetric = a, d
		}
	}
	baseY := t.Baseline
	if baseY == 0 {
		baseY = t.Y + ascMetric
	}
	glyphs := t.Glyphs
	if len(glyphs) == 0 && t.Text != "" && fonts != nil {
		built := buildSceneTextWithOpenType(fonts, t.X, t.Y, size, t.FontFamily, t.Weight, t.Bold, t.Italic, t.Color, t.Text, t.OpenType)
		glyphs = built.Glyphs
	}
	scaleX := t.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	var gpB, sbB gfxgo.PathBuilder
	measuredEnd := 0.0
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	isStackVert := t.Vertical && isVerticalStackMode(vMode)
	if isStackVert {
		allowGlyphRuns = false
	}
	curY := baseY
	colTop := baseY - ascMetric
	colBot := colTop
	type vertGlyphSlot struct {
		r       rune
		topY    float64
		botY    float64
		centerY float64
	}
	var vertSlots []vertGlyphSlot
	type glyphRunKey struct {
		face  *basefont.Face
		synIt bool
		idx   int
	}
	var runKeyStack [4]glyphRunKey
	runKeys := runKeyStack[:0]
	ppem := max(16, int(math.Round(size*2.0)))
	if fallbackDPI > 0 {
		ppem = max(16, int(math.Round(size*fallbackDPI/72.0)))
	}
	spacingAcc := 0.0
	seenBase := false
	lastVertBaseY := curY
	lastVertSlotTop := colTop
	lastVertStep := size * 1.12
	var isMarkStack [64]bool
	var glyphVisualXStack [64]float64
	var isMarkFlags []bool
	var glyphVisualX []float64
	if len(glyphs) <= len(isMarkStack) {
		isMarkFlags = isMarkStack[:len(glyphs)]
		glyphVisualX = glyphVisualXStack[:len(glyphs)]
	} else {
		isMarkFlags = make([]bool, len(glyphs))
		glyphVisualX = make([]float64, len(glyphs))
	}
	gfr := glyphFaceResolver{fonts: fonts, imgCache: imgCache}
	for i := range glyphs {
		g := &glyphs[i]
		face, gid := resolveSceneGlyphFaceAndGIDFast(g, t, &gfr)
		isMark := (face != nil && gid != 0 && face.IsMarkGlyph(gid)) || isCombiningMarkRune(g.Rune)
		isMarkFlags[i] = isMark
		if !isMark {
			if seenBase {
				spacingAcc += t.CharSpacing
			}
			seenBase = true
		}
		gx := g.X*scaleX + spacingAcc
		glyphVisualX[i] = gx
		effXOff := g.XOffset * scaleX
		adv := g.Advance * scaleX
		if !isMark {
			if endX := gx + adv; endX > measuredEnd {
				measuredEnd = endX
			}
		}
		colorLayers, bmpData, bmpFmt, bmpMetrics := resolveSceneGlyphColorPayload(*g, face, gid, fonts, ppem)
		if (face == nil || gid == 0) && g.Outline.Empty() && len(colorLayers) == 0 && len(bmpData) == 0 && fonts != nil && g.Rune != 0 {
			fam := g.FontFamily
			if fam == "" {
				fam = t.FontFamily
			}
			w := g.Weight
			if w <= 0 {
				w = t.Weight
			}
			if rf, rgid := fonts.resolveGlyphWithWeight(fam, w, t.Bold || g.Bold, t.Italic || g.Italic, g.Rune); rf != nil && rgid != 0 {
				face = rf
				gid = rgid
			}
		}
		glyphWeight := g.Weight
		if glyphWeight <= 0 {
			glyphWeight = t.Weight
		}
		wantWeight := basefont.EffectiveWeight(glyphWeight, t.Bold || g.Bold)
		wantItalic := t.Italic || g.Italic
		synBold := wantWeight >= 600 && (face == nil || (!face.Info.Bold && basefont.EffectiveWeight(face.Info.Weight, face.Info.Bold) < 600))
		synItalic := wantItalic && (face == nil || !face.Info.Italic)
		skew := 0.0
		if synItalic {
			skew = syntheticItalicSkew * size
		}
		if allowGlyphRuns && len(colorLayers) == 0 && len(bmpData) == 0 && !synBold && face != nil && gid != 0 && face.ID() != 0 && (g.Outline.Empty() || g.face == face) {
			runIdx := -1
			for ki := range runKeys {
				if runKeys[ki].face == face && runKeys[ki].synIt == synItalic {
					runIdx = runKeys[ki].idx
					break
				}
			}
			if runIdx < 0 {
				runIdx = len(res.glyphRuns)
				initCap := len(glyphs) - i
				if initCap > 64 && runIdx > 0 {
					initCap = 16
				}
				res.glyphRuns = append(res.glyphRuns, gfxgo.GlyphRun{
					FontID:     face.ID(),
					Glyphs:     make([]gfxgo.GlyphItem, 0, initCap),
					FontMatrix: gfxgo.Affine(size*scaleX, 0, skew, -size, 0, 0),
					Rule:       gfxgo.FillNonZero,
					Outline:    face.GlyphOutlineFunc(),
				})
				runKeys = append(runKeys, glyphRunKey{face: face, synIt: synItalic, idx: runIdx})
			}
			gxPos := t.X + gx + effXOff
			gyPos := baseY - g.YOffset
			run := &res.glyphRuns[runIdx]
			run.Glyphs = append(run.Glyphs, gfxgo.GlyphItem{GID: uint32(gid), X: gxPos, Y: gyPos})
			padX := size*scaleX*0.35 + math.Abs(skew) + 1.0
			gRect := gfxgo.Rect{
				Min: gfxgo.Pt(gxPos-padX, gyPos-ascMetric-size*0.35),
				Max: gfxgo.Pt(gxPos+math.Max(adv, size*scaleX)+padX, gyPos+descMetric+size*0.35),
			}
			if run.Bounds.Empty() {
				run.Bounds = gRect
			} else {
				run.Bounds = run.Bounds.Union(gRect)
			}
			continue
		}
		outline := g.Outline
		if outline.Empty() && len(colorLayers) == 0 && len(bmpData) == 0 && face != nil {
			if p, ok, err := face.Outline(gid); err == nil && ok {
				outline = p
			}
		}
		var gm gfxgo.Matrix
		var slotTop, slotBot, slotCenter float64
		if isStackVert {
			vm := resolveVerticalGlyphMetrics(face, gid, g.Rune, size, adv, vMode, t.Lang)
			if vm.UsedVertSub && len(colorLayers) == 0 && len(bmpData) == 0 {
				var vp gfxgo.Path
				var vok bool
				if op, ook, verr := face.Outline(vm.GID); verr == nil && ook {
					vp, vok = op, true
				}
				if vok && !vp.Empty() {
					outline = vp
				} else {
					vm.UsedVertSub = false
					vm.PunctKind = verticalPunctStyle(g.Rune)
				}
			}
			step := vm.Step
			vpStyle := vm.PunctKind
			if isMark {
				slotTop = lastVertSlotTop
				gm = gfxgo.Affine(size*scaleX, 0, skew, -size, t.X+effXOff, lastVertBaseY-g.YOffset)
				slotBot = lastVertSlotTop + lastVertStep
				slotCenter = lastVertSlotTop + lastVertStep*0.5
			} else {
				slotTop = curY - ascMetric
				glyphBaseY := curY
				if vm.HasVOrigin {
					glyphBaseY = slotTop + vm.VOriginY*size/1000.0
				} else if vm.HasTSB && !outline.Empty() {
					glyphBaseY = slotTop + (vm.TSB/1000.0+outline.Bounds().Max.Y)*size
				} else {
					emAsc, emDesc := ascMetric*1000.0/size, descMetric*1000.0/size
					if face != nil {
						if ta, td := face.TypoAscent(), -face.TypoDescent(); ta > 0 || td > 0 {
							emAsc, emDesc = ta, td
						} else if ha, hd := face.HheaAscent(), -face.HheaDescent(); ha > 0 || hd > 0 {
							emAsc, emDesc = ha, hd
						}
					}
					glyphBaseY = slotTop + step*0.5 + (emAsc-emDesc)*size/2000.0
				}
				switch {
				case vpStyle == vertPunctRotate90 || g.RotatedVertical:
					ocx, ocy := 0.5, 0.38
					if !outline.Empty() {
						oc := outline.Bounds().Center()
						ocx, ocy = oc.X, oc.Y
					}
					dstX := t.X + size*scaleX*0.5
					dstY := slotTop + step*0.5
					gm = gfxgo.Translate(dstX, dstY).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Affine(size*scaleX, 0, skew, -size, 0, 0)).Mul(gfxgo.Translate(-ocx, -ocy))
					slotBot = slotTop + step
					slotCenter = dstY
					lastVertBaseY = glyphBaseY
					lastVertSlotTop = slotTop
					lastVertStep = step
					curY += step + t.CharSpacing
				case vpStyle == vertPunctTopRight:
					shiftX, shiftY := 0.52, 0.52
					if !outline.Empty() {
						oc := outline.Bounds().Center()
						shiftX = 0.76 - oc.X
						shiftY = 0.72 - oc.Y
					}
					gm = gfxgo.Affine(size*scaleX, 0, skew, -size, t.X, glyphBaseY).Mul(gfxgo.Translate(shiftX, shiftY))
					slotBot = slotTop + step
					slotCenter = slotTop + step*0.5
					lastVertBaseY = glyphBaseY
					lastVertSlotTop = slotTop
					lastVertStep = step
					curY += step + t.CharSpacing
				case vm.RotateLatin:
					colCenterX := t.X + size*scaleX*0.5
					rotBaseX := colCenterX - 0.5*(ascMetric-descMetric)
					gm = gfxgo.Translate(rotBaseX, slotTop).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Affine(size*scaleX, 0, skew, -size, 0, 0))
					slotBot = slotTop + step
					slotCenter = slotTop + step*0.5
					lastVertBaseY = glyphBaseY
					lastVertSlotTop = slotTop
					lastVertStep = step
					curY += step + t.CharSpacing
				default:
					gm = gfxgo.Affine(size*scaleX, 0, skew, -size, t.X+effXOff, glyphBaseY-g.YOffset)
					slotBot = slotTop + step
					slotCenter = slotTop + step*0.5
					lastVertBaseY = glyphBaseY
					lastVertSlotTop = slotTop
					lastVertStep = step
					curY += step + t.CharSpacing
				}
				if slotBot > colBot {
					colBot = slotBot
				}
				vertSlots = append(vertSlots, vertGlyphSlot{r: g.Rune, topY: slotTop, botY: slotBot, centerY: slotCenter})
			}
		} else {
			gm = gfxgo.Affine(size*scaleX, 0, skew, -size, t.X+gx+effXOff, baseY-g.YOffset)
		}
		if len(colorLayers) > 0 {
			for _, cl := range colorLayers {
				if cl.Outline.Empty() {
					continue
				}
				var clipBoxP, clipGlyphP gfxgo.Path
				if cl.HasClipBox && !cl.ClipBox.Empty() {
					clipBoxP = rectToPath(cl.ClipBox).Transform(gm)
				}
				if !cl.ClipOutline.Empty() {
					clipGlyphP = cl.ClipOutline.Transform(gm)
				}
				var layerPaint *ScenePaint
				if cl.Paint != nil {
					layerPaint = transformScenePaintForGlyph(cl.Paint, cl.StopUseFg, t.Color, gm)
				}
				al := cl.Alpha
				if al == 0 && !cl.UseForeground && cl.Color.A > 0 {
					al = 1
				}
				res.colorLayers = append(res.colorLayers, textColorLayer{
					glyphIdx:      i,
					path:          cl.Outline.Transform(gm),
					color:         cl.Color,
					useForeground: cl.UseForeground,
					alpha:         al,
					paint:         layerPaint,
					clipBoxPath:   clipBoxP,
					clipGlyphPath: clipGlyphP,
					compositeMode: cl.CompositeMode,
					hasComposite:  cl.HasComposite,
				})
			}
			continue
		}
		if len(bmpData) > 0 {
			var rect gfxgo.Rect
			if bmpMetrics.HasMetrics && bmpMetrics.PPEM > 0 {
				pxScale := size / float64(bmpMetrics.PPEM)
				bw := bmpMetrics.Width * pxScale * scaleX
				bh := bmpMetrics.Height * pxScale
				originX := t.X + gx + effXOff
				originBaseY := baseY - g.YOffset
				if isStackVert {
					originX = t.X + effXOff
					originBaseY = lastVertBaseY - g.YOffset
				}
				if bmpMetrics.IsOriginOnly {
					rx := originX + bmpMetrics.OriginX*pxScale*scaleX
					ry := originBaseY - bmpMetrics.OriginY*pxScale - bh
					rect = gfxgo.RectXYWH(rx, ry, bw, bh)
				} else {
					rx := originX + bmpMetrics.BearingX*pxScale*scaleX
					ry := originBaseY - bmpMetrics.BearingY*pxScale
					rect = gfxgo.RectXYWH(rx, ry, bw, bh)
				}
			} else if isStackVert {
				rect = gfxgo.RectXYWH(t.X+effXOff, slotTop-g.YOffset, size*scaleX, size)
			} else {
				bw := math.Max(adv, size*scaleX)
				if bmpFmt == "svg" && face != nil {
					ascPt := face.Ascent() * size / 1000.0
					descPt := math.Abs(face.Descent()) * size / 1000.0
					bh := ascPt + descPt
					if bh <= 0 {
						ascPt = ascMetric
						bh = ascMetric + descMetric
					}
					rect = gfxgo.RectXYWH(t.X+gx+effXOff, baseY-ascPt-g.YOffset, bw, bh)
				} else {
					rect = gfxgo.RectXYWH(t.X+gx+effXOff, baseY-ascMetric-g.YOffset, bw, ascMetric+descMetric)
				}
			}
			res.bitmapGlyphs = append(res.bitmapGlyphs, textBitmapGlyph{bounds: rect, data: bmpData, format: bmpFmt})
			continue
		}
		if outline.Empty() {
			continue
		}
		gpB.AddPath(outline, gm)
		if synBold {
			sbB.AddPath(outline, gm)
		}
	}
	res.glyphPath = gpB.Build()
	res.synBoldPath = sbB.Build()
	lineW := t.Width
	if lineW <= 0 {
		lineW = measuredEnd
	}
	if lineW <= 0 && fonts != nil && t.Text != "" {
		lineW = fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text) * scaleX
	}
	var fdB gfxgo.PathBuilder
	uStyle := effectiveUnderlineStyle(t)
	uColor := t.Color
	if t.UnderlineColor != nil {
		uColor = *t.UnderlineColor
	}
	thick := math.Max(size*0.065, 0.5)
	if isStackVert {
		colW := size * scaleX
		if colBot <= colTop {
			colBot = colTop + math.Max(t.Height, size)
		}
		colH := colBot - colTop
		if uStyle != "" && colH > 0 {
			ux := t.X + colW + math.Max(size*0.10, 0.8)
			if vMode == "mongolianVert" {
				ux = t.X - math.Max(size*0.10, 0.8) - thick
			}
			if uStyle == "words" {
				var lp gfxgo.PathBuilder
				for _, sl := range vertSlots {
					if sl.r == ' ' || sl.r == '\t' || sl.r == '\n' {
						continue
					}
					lp.MoveTo(gfxgo.Pt(ux+thick*0.5, sl.topY))
					lp.LineTo(gfxgo.Pt(ux+thick*0.5, sl.botY))
				}
				if p := lp.Build(); !p.Empty() {
					res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: p, width: thick, color: uColor})
				}
			} else {
				appendUnderlineDecor(uStyle, true, ux, colTop, colH, size, thick, uColor, t.UnderlineColor != nil, &fdB, &res.strokeDecors)
			}
		}
		if t.DoubleStrike && colH > 0 {
			sx := t.X + colW*0.5
			fdB.AddRect(gfxgo.RectXYWH(sx-thick*1.3, colTop, thick*0.85, colH))
			fdB.AddRect(gfxgo.RectXYWH(sx+thick*0.45, colTop, thick*0.85, colH))
		} else if t.Strikeout && colH > 0 {
			sx := t.X + colW*0.5 - thick*0.5
			fdB.AddRect(gfxgo.RectXYWH(sx, colTop, thick, colH))
		}
		if t.EmphasisMark != "" && !strings.EqualFold(t.EmphasisMark, "none") {
			emLow := strings.ToLower(t.EmphasisMark)
			ex := t.X + colW + math.Max(size*0.20, 1.6)
			if emLow == "underdot" {
				ex = t.X - math.Max(size*0.20, 1.6)
			}
			er := math.Max(size*0.075, 0.7)
			var ringB gfxgo.PathBuilder
			for _, sl := range vertSlots {
				if sl.r == ' ' || sl.r == '\t' || sl.r == '\n' {
					continue
				}
				ey := sl.centerY
				switch emLow {
				case "circle":
					ringB.AddCircle(gfxgo.Pt(ex, ey), er*1.1)
				case "comma":
					fdB.MoveTo(gfxgo.Pt(ex-er*0.8, ey-er*0.9))
					fdB.LineTo(gfxgo.Pt(ex+er*0.9, ey+er*0.2))
					fdB.LineTo(gfxgo.Pt(ex+er*0.2, ey+er*1.0))
					fdB.Close()
				default:
					fdB.AddCircle(gfxgo.Pt(ex, ey), er)
				}
			}
			if rp := ringB.Build(); !rp.Empty() {
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: rp, width: math.Max(size*0.04, 0.45), color: t.Color})
			}
		}
	} else {
		if uStyle != "" && lineW > 0 {
			uy := baseY + math.Max(size*0.12, 0.8)
			if uStyle == "words" {
				var lp gfxgo.PathBuilder
				inWord := false
				wStart, wEnd := 0.0, 0.0
				for i, g := range glyphs {
					if isMarkFlags[i] {
						continue
					}
					gx := t.X + glyphVisualX[i]
					adv := g.Advance * scaleX
					if g.Rune == ' ' || g.Rune == '\t' {
						if inWord && wEnd > wStart {
							lp.MoveTo(gfxgo.Pt(wStart, uy+thick*0.5))
							lp.LineTo(gfxgo.Pt(wEnd, uy+thick*0.5))
						}
						inWord = false
					} else {
						if !inWord {
							wStart = gx
							inWord = true
						}
						wEnd = gx + adv
					}
				}
				if inWord && wEnd > wStart {
					lp.MoveTo(gfxgo.Pt(wStart, uy+thick*0.5))
					lp.LineTo(gfxgo.Pt(wEnd, uy+thick*0.5))
				}
				if p := lp.Build(); !p.Empty() {
					res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: p, width: thick, color: uColor})
				}
			} else {
				appendUnderlineDecor(uStyle, false, t.X, uy, lineW, size, thick, uColor, t.UnderlineColor != nil, &fdB, &res.strokeDecors)
			}
		}
		if t.DoubleStrike && lineW > 0 {
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.36, lineW, thick*0.85))
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.21, lineW, thick*0.85))
		} else if t.Strikeout && lineW > 0 {
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.30, lineW, thick))
		}
		if t.EmphasisMark != "" && !strings.EqualFold(t.EmphasisMark, "none") {
			emLow := strings.ToLower(t.EmphasisMark)
			ey := baseY - ascMetric - math.Max(size*0.14, 1.2)
			if emLow == "underdot" {
				ey = baseY + math.Max(size*0.24, 1.8)
			}
			er := math.Max(size*0.075, 0.7)
			var ringB gfxgo.PathBuilder
			empSpacingAcc := 0.0
			empSeenBase := false
			for _, g := range glyphs {
				if isCombiningMarkRune(g.Rune) {
					continue
				}
				if empSeenBase {
					empSpacingAcc += t.CharSpacing
				}
				empSeenBase = true
				if g.Rune == ' ' || g.Rune == '\t' || g.Rune == '\n' {
					continue
				}
				cx := t.X + g.X*scaleX + empSpacingAcc + g.Advance*scaleX*0.5
				switch emLow {
				case "circle":
					ringB.AddCircle(gfxgo.Pt(cx, ey), er*1.1)
				case "comma":
					fdB.MoveTo(gfxgo.Pt(cx-er*0.8, ey-er*0.9))
					fdB.LineTo(gfxgo.Pt(cx+er*0.9, ey+er*0.2))
					fdB.LineTo(gfxgo.Pt(cx+er*0.2, ey+er*1.0))
					fdB.Close()
				default:
					fdB.AddCircle(gfxgo.Pt(cx, ey), er)
				}
			}
			if rp := ringB.Build(); !rp.Empty() {
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: rp, width: math.Max(size*0.04, 0.45), color: t.Color})
			}
		}
	}
	res.fillDecor = fdB.Build()
	res.bounds = gfxgo.RectXYWH(t.X, t.Y, math.Max(lineW, size), math.Max(t.Height, size))
	if isStackVert && colBot > colTop {
		res.bounds = res.bounds.Union(gfxgo.RectXYWH(t.X, colTop, size*scaleX, colBot-colTop))
	}
	if !res.glyphPath.Empty() {
		res.bounds = res.bounds.Union(res.glyphPath.Bounds())
	}
	for i := range res.glyphRuns {
		if !res.glyphRuns[i].Bounds.Empty() {
			res.bounds = res.bounds.Union(res.glyphRuns[i].Bounds)
		}
	}
	if !res.fillDecor.Empty() {
		res.bounds = res.bounds.Union(res.fillDecor.Bounds())
	}
	for _, sd := range res.strokeDecors {
		if !sd.path.Empty() {
			res.bounds = res.bounds.Union(sd.path.Bounds())
		}
	}
	for _, cl := range res.colorLayers {
		if !cl.path.Empty() {
			res.bounds = res.bounds.Union(cl.path.Bounds())
		}
	}
	for _, bg := range res.bitmapGlyphs {
		if !bg.bounds.Empty() {
			res.bounds = res.bounds.Union(bg.bounds)
		}
	}
	return res
}

// recordSceneText 将单个SceneText元素（含渐变/图案字、描边字、COLR v1/位图彩色Emoji、多下划线、着重号、竖排与视觉效果）录制到gfxgo.Recorder
// 入参: rec gfxgo命令录制器, t 场景文本图元, rc 场景编译状态
func recordSceneText(rec *gfxgo.Recorder, t *SceneText, rc *renderContext) {
	if t == nil {
		return
	}
	localMat := gfxgo.Identity()
	if !t.Matrix.IsZero() && !t.Matrix.IsIdentity() {
		localMat = t.Matrix
	}
	if t.Vertical && isVerticalRotateMode(t.VerticalMode) {
		localMat = localMat.Mul(verticalRotateMatrix(t))
	}
	hasMat := !localMat.IsZero() && !localMat.IsIdentity()
	rec.Save()
	if t.Background != nil && t.Background.A > 0 && t.Width > 0 && t.Height > 0 {
		rec.Save()
		if hasMat {
			rec.Concat(localMat)
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(gfxgo.RectXYWH(t.X, t.Y, t.Width, t.Height))
		rec.FillBuilder(&pb, gfxgo.FillNonZero, gfxgo.Solid(*t.Background))
		rec.Restore()
	}
	size := t.FontSize
	if size <= 0 {
		size = 11
	}
	fillPaint := gfxgo.Solid(t.Color)
	if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		fillPaint = scenePaintToGFX(rc.ctx, *t.Fill, rc.imgCache)
	}
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	allowGlyphRuns := !t.Emboss && !t.Imprint &&
		!hasActiveEffects(t.Effects) &&
		(t.Stroke == nil || t.Stroke.Paint.Kind == ScenePaintNone || t.Stroke.Width <= 0) &&
		fillPaint.Kind == gfxgo.PaintSolid &&
		!(t.Vertical && isVerticalStackMode(vMode)) &&
		fillPaint.Color.A >= 1.0-1e-6
	tr := buildTextRenderDataEx(t, rc.fonts, rc.imgCache, 0, allowGlyphRuns)
	drawCore := func(r *gfxgo.Recorder) {
		for i := range tr.glyphRuns {
			r.DrawGlyphRunOwned(tr.glyphRuns[i], fillPaint)
		}
		if !tr.glyphPath.Empty() {
			if t.Emboss || t.Imprint {
				off := math.Max(size*0.045, 0.45)
				hiClr := gfxgo.Color{R: 1, G: 1, B: 1, A: 0.78}
				loClr := gfxgo.Color{R: 0.25, G: 0.25, B: 0.25, A: 0.65}
				tlClr, brClr := hiClr, loClr
				if t.Imprint && !t.Emboss {
					tlClr, brClr = loClr, hiClr
				}
				r.Save()
				r.Concat(gfxgo.Translate(-off, -off))
				r.Fill(tr.glyphPath, gfxgo.FillNonZero, gfxgo.Solid(tlClr))
				r.Restore()
				r.Save()
				r.Concat(gfxgo.Translate(off, off))
				r.Fill(tr.glyphPath, gfxgo.FillNonZero, gfxgo.Solid(brClr))
				r.Restore()
			}
			r.Fill(tr.glyphPath, gfxgo.FillNonZero, fillPaint)
		}
		if !tr.synBoldPath.Empty() {
			r.Stroke(tr.synBoldPath, gfxgo.StrokeStyle{
				Width: size * syntheticBoldRatio,
				Cap:   gfxgo.CapRound,
				Join:  gfxgo.JoinRound,
			}, fillPaint)
		}
		if len(tr.colorLayers) > 0 {
			for li := 0; li < len(tr.colorLayers); {
				gIdx := tr.colorLayers[li].glyphIdx
				lj := li + 1
				needIso := tr.colorLayers[li].hasComposite && tr.colorLayers[li].compositeMode != 3
				for lj < len(tr.colorLayers) && tr.colorLayers[lj].glyphIdx == gIdx {
					if tr.colorLayers[lj].hasComposite && tr.colorLayers[lj].compositeMode != 3 {
						needIso = true
					}
					lj++
				}
				if needIso {
					r.PushLayer(gfxgo.LayerSpec{Isolated: true})
				}
				for lk := li; lk < lj; lk++ {
					cl := tr.colorLayers[lk]
					clips := 0
					if !cl.clipBoxPath.Empty() {
						r.PushClip(cl.clipBoxPath, gfxgo.FillNonZero)
						clips++
					}
					if !cl.clipGlyphPath.Empty() {
						r.PushClip(cl.clipGlyphPath, gfxgo.FillNonZero)
						clips++
					}
					useBlend := cl.hasComposite && cl.compositeMode != 3
					if useBlend {
						r.PushLayer(gfxgo.LayerSpec{Blend: colrCompositeToGFXBlend(cl.compositeMode)})
					}
					var lp gfxgo.Paint
					if cl.paint != nil {
						lp = scenePaintToGFX(rc.ctx, *cl.paint, rc.imgCache)
					} else if cl.useForeground {
						lp = fillPaint
						if cl.alpha > 0 && cl.alpha < 1-1e-4 && t.Fill == nil {
							fc := t.Color
							fc.A *= float32(cl.alpha)
							lp = gfxgo.Solid(fc)
						}
					} else {
						lp = gfxgo.Solid(cl.color)
					}
					r.Fill(cl.path, gfxgo.FillNonZero, lp)
					if useBlend {
						r.PopLayer()
					}
					for clips > 0 {
						r.PopClip()
						clips--
					}
				}
				if needIso {
					r.PopLayer()
				}
				li = lj
			}
		}
		for _, bg := range tr.bitmapGlyphs {
			recordSceneImage(r, &SceneImage{
				Data:    bg.data,
				Format:  bg.format,
				Bounds:  bg.bounds,
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			}, rc)
		}
		if t.Stroke != nil && t.Stroke.Paint.Kind != ScenePaintNone && t.Stroke.Width > 0 && !tr.glyphPath.Empty() {
			recordStrokeWithCompound(r, tr.glyphPath, t.Stroke, scenePaintToGFX(rc.ctx, t.Stroke.Paint, rc.imgCache))
		}
		if !tr.fillDecor.Empty() {
			r.Fill(tr.fillDecor, gfxgo.FillNonZero, fillPaint)
		}
		for _, sd := range tr.strokeDecors {
			r.Stroke(sd.path, gfxgo.StrokeStyle{
				Width:  sd.width,
				Cap:    gfxgo.CapButt,
				Join:   gfxgo.JoinRound,
				Dashes: sd.dash,
			}, gfxgo.Solid(sd.color))
		}
	}
	if !hasActiveEffects(t.Effects) {
		if hasMat {
			rec.Concat(localMat)
		}
		drawCore(rec)
	} else {
		worldBounds := transformRectBounds(tr.bounds, localMat)
		distScale := matrixScale(localMat)
		filterScale := effectiveRenderScale(rc, localMat)
		recordWithEffectsMatrix(rec, t.Effects, worldBounds, localMat, distScale, filterScale, func(r *gfxgo.Recorder) {
			if hasMat {
				r.Save()
				r.Concat(localMat)
				drawCore(r)
				r.Restore()
			} else {
				drawCore(r)
			}
		})
	}
	rec.Restore()
}

// resolveSceneGlyphFaceAndGIDFast 优先直用SceneGlyph内置Face引用，外部仅填FontData时经内容SHA-256摘要缓存零重复解析
// 入参: g 场景字形指针, t 所属场景文本图元, gfr 单次渲染字形字体解析器
// 返回: *basefont.Face 解析出的字体面, uint16 有效字形编号
func resolveSceneGlyphFaceAndGIDFast(g *SceneGlyph, t *SceneText, gfr *glyphFaceResolver) (*basefont.Face, uint16) {
	var face *basefont.Face
	if g.face != nil && g.face.FaceIndex() == g.FontIndex {
		if len(g.FontData) == 0 {
			face = g.face
		} else {
			raw := g.face.RawData()
			if len(g.FontData) == len(raw) && unsafe.SliceData(g.FontData) == unsafe.SliceData(raw) {
				face = g.face
			}
		}
	}
	if face == nil && len(g.FontData) > 0 {
		hk := fontBlobKey{sum: sha256.Sum256(g.FontData), index: g.FontIndex}
		if gfr.hasLast && gfr.lastKey == hk {
			face = gfr.lastFace
		} else {
			if gfr.fonts != nil {
				if f, err := gfr.fonts.parseAndCacheByKey(g.FontData, hk); err == nil {
					face = f
				}
			} else if gfr.imgCache != nil {
				if f, err := gfr.imgCache.loadFaceByKey(g.FontData, hk); err == nil {
					face = f
				}
			} else {
				if gfr.localHash != nil {
					face = gfr.localHash[hk]
				}
				if face == nil {
					if f, err := basefont.Parse(g.FontData, g.FontIndex); err == nil {
						face = f
						if gfr.localHash == nil {
							gfr.localHash = make(map[fontBlobKey]*basefont.Face, 4)
						} else if len(gfr.localHash) >= renderImageCacheMaxFaces {
							clear(gfr.localHash)
						}
						gfr.localHash[hk] = f
					}
				}
			}
			if face != nil {
				gfr.lastKey = hk
				gfr.lastFace = face
				gfr.hasLast = true
			}
		}
	}
	gid := g.GID
	if face != nil {
		if gid == 0 && g.Rune != 0 {
			if mapped, ok := face.GlyphID(g.Rune); ok {
				gid = mapped
			}
		}
		return face, gid
	}
	if gfr.fonts != nil && g.Rune != 0 {
		fam := g.FontFamily
		if fam == "" {
			fam = t.FontFamily
		}
		w := g.Weight
		if w <= 0 {
			w = t.Weight
		}
		return gfr.fonts.resolveGlyphWithWeight(fam, w, t.Bold || g.Bold, t.Italic || g.Italic, g.Rune)
	}
	return nil, gid
}

// resolveSceneGlyphColorPayload 提取SceneGlyph的COLR v0/v1矢量图层或CBDT/sbix/SVG彩色位图载荷及真实度量
// 入参: g 场景字形, face 解析出的字体面, gid 有效字形编号, fonts 字体目录, ppem 目标位图字号像素
// 返回: []SceneColorGlyphLayer COLR矢量图层切片, []byte 彩色位图原始字节, string 彩色位图格式, SceneColorGlyphMetrics 位图定位度量
func resolveSceneGlyphColorPayload(g SceneGlyph, face *basefont.Face, gid uint16, fonts *fontCatalog, ppem int) ([]SceneColorGlyphLayer, []byte, string, SceneColorGlyphMetrics) {
	if len(g.ColorLayers) > 0 {
		return g.ColorLayers, nil, "", SceneColorGlyphMetrics{}
	}
	if len(g.BitmapData) > 0 {
		return nil, g.BitmapData, g.BitmapFormat, g.BitmapMetrics
	}
	if face == nil || gid == 0 {
		return nil, nil, "", SceneColorGlyphMetrics{}
	}
	if rawLayers, ok := face.ColorGlyphLayers(gid); ok && len(rawLayers) > 0 {
		out := make([]SceneColorGlyphLayer, 0, len(rawLayers))
		for _, lr := range rawLayers {
			if sl, sok := convertBaseColorLayer(fonts, face, lr); sok {
				out = append(out, sl)
			}
		}
		if len(out) > 0 {
			return out, nil, "", SceneColorGlyphMetrics{}
		}
	}
	if data, format, metrics, ok := face.ColorGlyphBitmapWithMetrics(gid, ppem); ok && len(data) > 0 {
		return nil, data, format, toSceneColorGlyphMetrics(metrics)
	}
	return nil, nil, "", SceneColorGlyphMetrics{}
}

// computeImageCropRect 按归一化裁剪框（支持负值与>1留白扩展）计算展开后绘制矩形及是否需裁剪
// 入参: bounds 图像目标边界矩形, crop 归一化可见区域矩形
// 返回: gfxgo.Rect 展开后的完整图像绘制矩形, bool 是否需要以bounds裁剪
func computeImageCropRect(bounds, crop gfxgo.Rect) (gfxgo.Rect, bool) {
	if crop.Empty() {
		return bounds, false
	}
	if math.Abs(crop.Min.X) <= 1e-6 && math.Abs(crop.Min.Y) <= 1e-6 && math.Abs(crop.Max.X-1) <= 1e-6 && math.Abs(crop.Max.Y-1) <= 1e-6 {
		return bounds, false
	}
	cw := crop.Max.X - crop.Min.X
	ch := crop.Max.Y - crop.Min.Y
	if cw <= 1e-6 || ch <= 1e-6 {
		return bounds, false
	}
	fullW := bounds.Width() / cw
	fullH := bounds.Height() / ch
	return gfxgo.RectXYWH(
		bounds.Min.X-crop.Min.X*fullW,
		bounds.Min.Y-crop.Min.Y*fullH,
		fullW,
		fullH,
	), true
}

// makeSVGTextResolver 构造将gfxgo/svg文本节点桥接至ooxgo fontCatalog矢量字形轮廓（含合成粗斜体）的回调函数
// 入参: fonts 字体目录
// 返回: func(context.Context, svg.TextSpan) (gfxgo.Path, error) SVG文本转矢量路径解析回调
func makeSVGTextResolver(fonts *fontCatalog) func(context.Context, svg.TextSpan) (gfxgo.Path, error) {
	if fonts == nil {
		return nil
	}
	return func(_ context.Context, span svg.TextSpan) (gfxgo.Path, error) {
		if span.Text == "" {
			return gfxgo.Path{}, nil
		}
		size := span.FontSize
		if size <= 0 {
			size = 12
		}
		fw := strings.ToLower(strings.TrimSpace(span.FontWeight))
		weight := 0
		if numW, err := strconv.Atoi(fw); err == nil && numW >= 100 && numW <= 900 {
			weight = numW
		} else {
			switch fw {
			case "bold", "bolder":
				weight = 700
			case "semibold", "demibold":
				weight = 600
			case "medium":
				weight = 500
			case "light", "lighter":
				weight = 300
			case "normal":
				weight = 400
			}
		}
		bold := weight >= 600
		fs := strings.ToLower(strings.TrimSpace(span.FontStyle))
		italic := fs == "italic" || fs == "oblique"
		family := span.FontFamily
		if idx := strings.IndexByte(family, ','); idx >= 0 {
			family = strings.TrimSpace(family[:idx])
		}
		family = strings.Trim(family, `"' `)
		posGlyphs, totalW := fonts.measureRunesWithWeight(family, weight, bold, italic, size, span.Text, false)
		startX := span.X
		switch strings.ToLower(strings.TrimSpace(span.TextAnchor)) {
		case "middle":
			startX -= totalW * 0.5
		case "end":
			startX -= totalW
		}
		_, effBold, effItalic := resolveEffectiveStyle(family, weight, bold, italic)
		var pb gfxgo.PathBuilder
		for _, pg := range posGlyphs {
			if pg.Face == nil || pg.GID == 0 {
				continue
			}
			outline, ok := fonts.glyphOutline(pg.Face, pg.GID)
			if !ok || outline.Empty() {
				continue
			}
			skew := 0.0
			if effItalic && !pg.Face.Info.Italic {
				skew = syntheticItalicSkew * size
			}
			gm := gfxgo.Affine(size, 0, skew, -size, startX+pg.X+pg.XOffset, span.Y-pg.YOffset)
			pb.AddPath(outline, gm)
			synBold := effBold && !pg.Face.Info.Bold && basefont.EffectiveWeight(pg.Face.Info.Weight, pg.Face.Info.Bold) < 600
			if synBold {
				if expanded, serr := gfxgo.StrokePath(outline.Transform(gm), gfxgo.StrokeStyle{
					Width: size * syntheticBoldRatio,
					Cap:   gfxgo.CapRound,
					Join:  gfxgo.JoinRound,
				}); serr == nil && !expanded.Empty() {
					pb.AddPath(expanded, gfxgo.Identity())
				}
			}
		}
		return pb.Build(), nil
	}
}

// rasterizeSVGToRGBA 将SVG矢量数据光栅化为预乘RGBA像素图像并强制挂载字体文本轮廓解析器
// 入参: ctx 取消Context, svgData SVG原始字节, widthPt 目标宽度pt, heightPt 目标高度pt, scale 像素倍率, maxDim 单边最大像素上限, fonts 字体目录
// 返回: *image.RGBA 光栅化后的预乘RGBA图像, error 解析、取消或光栅化错误
func rasterizeSVGToRGBA(ctx context.Context, svgData []byte, widthPt, heightPt, scale float64, maxDim int, fonts *fontCatalog) (*image.RGBA, error) {
	if len(svgData) == 0 {
		return nil, fmt.Errorf("%w: empty svg data", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	decOpts := svg.DecodeOptions{ResolveText: makeSVGTextResolver(fonts)}
	doc, err := svg.Parse(ctx, bytes.NewReader(svgData), decOpts)
	if err != nil || doc == nil {
		return nil, err
	}
	scene, err := doc.BuildScene(ctx, decOpts)
	if err != nil || scene == nil {
		return nil, err
	}
	sw, sh := doc.Width(), doc.Height()
	if sw <= 0 || sh <= 0 {
		if vb, ok := doc.ViewBox(); ok {
			if sw <= 0 {
				sw = vb.Width()
			}
			if sh <= 0 {
				sh = vb.Height()
			}
		}
	}
	if sw <= 0 || sh <= 0 {
		b := scene.Bounds()
		sw, sh = b.Width(), b.Height()
	}
	if sw <= 0 || sh <= 0 {
		sw, sh = 100, 100
	}
	if widthPt <= 0 {
		widthPt = sw
	}
	if heightPt <= 0 {
		heightPt = sh
	}
	if scale <= 0 {
		scale = 2.0
	}
	if maxDim <= 0 {
		maxDim = 1024
	}
	pxW := max(1, int(math.Ceil(math.Max(widthPt, 16)*scale)))
	pxH := max(1, int(math.Ceil(math.Max(heightPt, 16)*scale)))
	if pxW > maxDim || pxH > maxDim {
		fit := math.Min(float64(maxDim)/float64(pxW), float64(maxDim)/float64(pxH))
		pxW = max(1, int(math.Round(float64(pxW)*fit)))
		pxH = max(1, int(math.Round(float64(pxH)*fit)))
	}
	bg := gfxgo.Transparent
	return gfxgo.RenderImage(ctx, scene, pxW, pxH, gfxgo.RenderOptions{
		Transform:  gfxgo.Scale(float64(pxW)/sw, float64(pxH)/sh),
		Background: &bg,
	})
}

// rasterizeSVGToFallbackPNG 统一将内嵌SVG矢量数据光栅化为PNG回退字节供DOCX/XLSX/PPTX三格式共享使用，强制挂载字体文本轮廓解析器
// 入参: svgData SVG原始字节, widthPt 目标宽度pt, heightPt 目标高度pt, fonts 字体目录（为nil时使用默认图元字体目录）
// 返回: []byte PNG编码字节切片, bool 是否光栅化成功
func rasterizeSVGToFallbackPNG(svgData []byte, widthPt, heightPt float64, fonts *fontCatalog) ([]byte, bool) {
	rgba, err := rasterizeSVGToRGBA(context.Background(), svgData, widthPt, heightPt, 2.0, 1024, fonts)
	if err != nil || rgba == nil {
		return nil, false
	}
	var out bytes.Buffer
	if err := gfxgo.EncodePNG(&out, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
		return nil, false
	}
	return out.Bytes(), true
}

// recordSceneImage 将位图、SVG或EMF/WMF图元（含裁剪、平铺、色彩特效、三维旋转挤出与视觉效果）录制到gfxgo.Recorder
// 入参: rec gfxgo命令录制器, img 场景图像图元, rc 场景编译状态
func recordSceneImage(rec *gfxgo.Recorder, img *SceneImage, rc *renderContext) {
	hasPredecoded := img != nil && img.bitmap != nil && img.bitmap.surf != nil
	if img == nil || (len(img.Data) == 0 && !hasPredecoded) || img.Bounds.Empty() {
		return
	}
	opacity := img.Opacity
	if opacity <= 0 {
		opacity = 1
	}
	if opacity > 1 {
		opacity = 1
	}
	format := strings.ToLower(strings.TrimSpace(img.Format))
	if format == "" && len(img.Data) > 0 {
		format = baseimg.Detect(img.Data)
	}
	hasMat := !img.Matrix.IsZero() && !img.Matrix.IsIdentity()
	sc3 := dmlScene3DFromPublic(img.Scene3D)
	sp3 := dmlShape3DFromPublic(img.Shape3D)
	var back3D, front3D []SceneElement
	if dmlHas3D(sp3) {
		rectP := rectToPath(img.Bounds)
		back3D, front3D = dmlBuild3DExtrusionElements(rectP, SolidScenePaint(gfxgo.RGBA8(110, 120, 135, 255)), sp3, sc3, gfxgo.Identity(), builtinDefaultTheme, nil, nil)
	}
	quad3DMat, has3DProj := dmlProject3DQuadMatrix(img.Bounds, sc3, sp3.Z)
	rec.Save()
	drawBody := func(r *gfxgo.Recorder) {
		if len(back3D) > 0 {
			_ = recordSceneElements(r, back3D, rc)
		}
		if has3DProj {
			r.Save()
			r.Concat(quad3DMat)
		}
		switch format {
		case "svg":
			if cached, err := rc.imgCache.loadSVG(rc.ctx, img.Data, rc.fonts); err == nil && cached.scene != nil {
				sw, sh := cached.w, cached.h
				if sw <= 0 || sh <= 0 {
					b := cached.scene.Bounds()
					sw, sh = b.Width(), b.Height()
				}
				if sw > 0 && sh > 0 {
					drawRect, _ := computeImageCropRect(img.Bounds, img.Crop)
					needRasterFX := hasPixelImageEffects(img.ImageEffects) || (img.ImageEffects != nil && img.ImageEffects.Tile)
					if needRasterFX {
						effScale := math.Max(effectiveRenderScale(rc, img.Matrix), 1.0)
						pxW := max(1, min(2048, int(math.Ceil(math.Max(drawRect.Width(), 16)*effScale))))
						pxH := max(1, min(2048, int(math.Ceil(math.Max(drawRect.Height(), 16)*effScale))))
						bg := gfxgo.Transparent
						if rgbaSVG, rerr := gfxgo.RenderImage(rc.ctx, cached.scene, pxW, pxH, gfxgo.RenderOptions{
							Transform:  gfxgo.Scale(float64(pxW)/sw, float64(pxH)/sh),
							Background: &bg,
						}); rerr == nil && rgbaSVG != nil {
							if sf, serr := gfxgo.SurfaceFromRGBA(rgbaSVG, gfxgo.SRGB()); serr == nil && sf != nil {
								if hasPixelImageEffects(img.ImageEffects) {
									if effSF, _, ferr := applyImageColorEffectsSurface(rc.ctx, sf, img.ImageEffects); ferr == nil && effSF != nil {
										sf = effSF
									}
								}
								if img.ImageEffects != nil && img.ImageEffects.Tile {
									imgW, imgH := sf.Width, sf.Height
									spread := gfxgo.SpreadRepeat
									flip := img.ImageEffects.TileFlip
									if flip == "x" || flip == "y" {
										if flipped := buildFlippedTileRGBA(surfaceToRGBA(sf), flip); flipped != nil {
											if fs, ferr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); ferr == nil {
												sf = fs
												imgW, imgH = fs.Width, fs.Height
											}
										}
									} else if flip == "xy" {
										spread = gfxgo.SpreadReflect
									}
									m := buildTileImageMatrix(img.Bounds, imgW, imgH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
									paint := gfxgo.ImagePaint(sf, m, gfxgo.FilterBilinear)
									paint.Image.Spread = spread
									paint.Image.Opacity = float32(opacity)
									r.Fill(rectToPath(img.Bounds), gfxgo.FillNonZero, paint)
								} else {
									r.PushClip(rectToPath(img.Bounds), gfxgo.FillNonZero)
									r.DrawImage(sf, drawRect, gfxgo.FilterBilinear, float32(opacity))
									r.PopClip()
								}
							}
						}
					} else {
						var clipPB gfxgo.PathBuilder
						clipPB.AddRect(img.Bounds)
						r.PushClip(clipPB.Build(), gfxgo.FillNonZero)
						fit := gfxgo.Translate(drawRect.Min.X, drawRect.Min.Y).Mul(gfxgo.Scale(drawRect.Width()/sw, drawRect.Height()/sh))
						r.DrawScene(cached.scene, fit, float32(opacity))
						r.PopClip()
					}
				}
			} else if err != nil && rc.warning != nil {
				rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: err.Error()})
			}
		case "emf", "wmf":
			drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
			if elems, ok := parseMetafileToSceneElements(img.Data, drawRect.Width(), drawRect.Height(), rc.fonts); ok && len(elems) > 0 {
				if needClip {
					var clipPB gfxgo.PathBuilder
					clipPB.AddRect(img.Bounds)
					r.PushClip(clipPB.Build(), gfxgo.FillNonZero)
				}
				useLayer := opacity < 1
				if useLayer {
					op := float32(opacity)
					r.PushLayer(gfxgo.LayerSpec{Opacity: &op, Isolated: true})
				}
				r.Save()
				r.Concat(gfxgo.Translate(drawRect.Min.X, drawRect.Min.Y))
				_ = recordSceneElements(r, elems, rc)
				r.Restore()
				if useLayer {
					r.PopLayer()
				}
				if needClip {
					r.PopClip()
				}
			}
		default:
			var bm *cachedBitmap
			var err error
			if hasPredecoded {
				surf := img.bitmap.surf
				rgba := surf.AsRGBA()
				if hasPixelImageEffects(img.ImageEffects) {
					if effSurf, effRGBA, eerr := applyImageColorEffectsSurface(rc.ctx, surf, img.ImageEffects); eerr == nil && effSurf != nil {
						surf = effSurf
						rgba = effRGBA
					} else if eerr != nil {
						err = eerr
					}
				}
				if err == nil {
					bm = &cachedBitmap{
						surf:   surf,
						rgba:   rgba,
						format: format,
						bytes:  max(int64(len(surf.Data)), 64),
					}
				}
			} else {
				bm, err = rc.imgCache.loadBitmapWithEffects(rc.ctx, img.Data, img.ImageEffects)
			}
			if err == nil && bm != nil && bm.surf != nil {
				if img.ImageEffects != nil && img.ImageEffects.Tile {
					surf := bm.surf
					imgW, imgH := surf.Width, surf.Height
					spread := gfxgo.SpreadRepeat
					flip := img.ImageEffects.TileFlip
					if flip == "x" || flip == "y" {
						if flipped := buildFlippedTileRGBA(bm.ensureRGBA(), flip); flipped != nil {
							if fs, ferr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); ferr == nil {
								surf = fs
								imgW, imgH = fs.Width, fs.Height
							}
						}
					} else if flip == "xy" {
						spread = gfxgo.SpreadReflect
					}
					m := buildTileImageMatrix(img.Bounds, imgW, imgH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
					paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
					paint.Image.Spread = spread
					paint.Image.Opacity = float32(opacity)
					var pb gfxgo.PathBuilder
					pb.AddRect(img.Bounds)
					r.Fill(pb.Build(), gfxgo.FillNonZero, paint)
				} else {
					drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
					drawnCropped := false
					if needClip && img.Crop.Min.X >= 0 && img.Crop.Min.Y >= 0 && img.Crop.Max.X <= 1 && img.Crop.Max.Y <= 1 {
						if rgba := bm.ensureRGBA(); rgba != nil {
							b := rgba.Bounds()
							x0 := int(math.Floor(clamp01(img.Crop.Min.X) * float64(b.Dx())))
							y0 := int(math.Floor(clamp01(img.Crop.Min.Y) * float64(b.Dy())))
							x1 := int(math.Ceil(clamp01(img.Crop.Max.X) * float64(b.Dx())))
							y1 := int(math.Ceil(clamp01(img.Crop.Max.Y) * float64(b.Dy())))
							if x1 > x0 && y1 > y0 {
								sub := rgba.SubImage(image.Rect(x0, y0, x1, y1)).(*image.RGBA)
								if cropped, serr := gfxgo.SurfaceFromRGBA(sub, gfxgo.SRGB()); serr == nil {
									r.DrawImage(cropped, img.Bounds, gfxgo.FilterBilinear, float32(opacity))
									drawnCropped = true
								}
							}
						}
					}
					if !drawnCropped {
						if needClip {
							var clipPB gfxgo.PathBuilder
							clipPB.AddRect(img.Bounds)
							r.PushClip(clipPB.Build(), gfxgo.FillNonZero)
							r.DrawImage(bm.surf, drawRect, gfxgo.FilterBilinear, float32(opacity))
							r.PopClip()
						} else {
							r.DrawImage(bm.surf, img.Bounds, gfxgo.FilterBilinear, float32(opacity))
						}
					}
				}
			} else if err != nil && rc.warning != nil {
				rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: err.Error()})
			}
		}
		if has3DProj {
			r.Restore()
		}
		if len(front3D) > 0 {
			_ = recordSceneElements(r, front3D, rc)
		}
	}
	if !hasActiveEffects(img.Effects) {
		if hasMat {
			rec.Concat(img.Matrix)
		}
		drawBody(rec)
	} else {
		worldBounds := transformRectBounds(img.Bounds, img.Matrix)
		distScale := matrixScale(img.Matrix)
		filterScale := effectiveRenderScale(rc, img.Matrix)
		recordWithEffectsMatrix(rec, img.Effects, worldBounds, img.Matrix, distScale, filterScale, func(r *gfxgo.Recorder) {
			if hasMat {
				r.Save()
				r.Concat(img.Matrix)
				drawBody(r)
				r.Restore()
			} else {
				drawBody(r)
			}
		})
	}
	rec.Restore()
}

// renderSceneToRGBACore 使用已解析字体目录与诊断回调将PageScene光栅化为*image.RGBA像素图像
// 入参: ctx 取消Context, page 页面场景, opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: *image.RGBA 光栅化像素图像, error 参数、取消或渲染错误
func renderSceneToRGBACore(ctx context.Context, page *PageScene, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) (*image.RGBA, error) {
	pxW, pxH, scale, transform, err := computePageViewport(page, opts)
	if err != nil {
		return nil, err
	}
	scene, err := compilePageSceneToGFXScaledWithWarning(ctx, page, fonts, imgCache, scale, warn)
	if err != nil {
		return nil, err
	}
	bg := resolvePageBackground(page, opts)
	return gfxgo.RenderImage(ctx, scene, pxW, pxH, buildGFXRenderOptions(bg, transform, opts))
}

// renderSceneToPNGCore 使用已解析字体目录与诊断回调将PageScene流式分带渲染并编码为PNG
// 入参: ctx 取消Context, page 页面场景, w 目标PNG输出流, opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存, enc 可复用PNG编码器
// 返回: error 参数、取消、渲染或编码写入错误
func renderSceneToPNGCore(ctx context.Context, page *PageScene, w io.Writer, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache, enc *gfxgo.PNGEncoder) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	pxW, pxH, scale, transform, err := computePageViewport(page, opts)
	if err != nil {
		return err
	}
	scene, err := compilePageSceneToGFXScaledWithWarning(ctx, page, fonts, imgCache, scale, warn)
	if err != nil {
		return err
	}
	bg := resolvePageBackground(page, opts)
	return gfxgo.RenderPNGContext(ctx, w, scene, pxW, pxH, buildGFXRenderOptions(bg, transform, opts), gfxgo.PNGEncodeOptions{
		CompressionLevel: 5,
		Workers:          opts.Workers,
		Encoder:          enc,
		KnownOpaque:      bg.A >= 1,
	})
}

// renderSceneToJPEGCore 使用已解析字体目录与诊断回调将PageScene流式分带渲染并编码为JPEG
// 入参: ctx 取消Context, page 页面场景, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值采用默认值), opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: error 参数、取消、渲染或编码写入错误
func renderSceneToJPEGCore(ctx context.Context, page *PageScene, w io.Writer, quality int, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	pxW, pxH, scale, transform, err := computePageViewport(page, opts)
	if err != nil {
		return err
	}
	scene, err := compilePageSceneToGFXScaledWithWarning(ctx, page, fonts, imgCache, scale, warn)
	if err != nil {
		return err
	}
	bg := resolvePageBackground(page, opts)
	if quality <= 0 {
		quality = defaultJPEGQuality
	} else if quality > 100 {
		quality = 100
	}
	white := gfxgo.White
	return gfxgo.RenderJPEGContext(ctx, w, scene, pxW, pxH, buildGFXRenderOptions(bg, transform, opts), gfxgo.JPEGEncodeOptions{
		Quality:    quality,
		Workers:    opts.Workers,
		Background: &white,
	})
}

// renderSceneToSVGCore 复用可选gfxgo.PNGEncoder将PageScene序列化为高精度矢量SVG文档
// 入参: ctx 取消Context, page 页面场景, w 目标SVG输出流, opts SVG导出选项, fonts 生效字体目录, warn 生效诊断回调, enc 可复用PNG编码器
// 返回: error 参数、取消或写入错误
func renderSceneToSVGCore(ctx context.Context, page *PageScene, w io.Writer, opts SVGOptions, fonts *fontCatalog, warn WarningFunc, enc *gfxgo.PNGEncoder) error {
	if page == nil || w == nil {
		return fmt.Errorf("%w: invalid SVG render arguments", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if page.Width <= 0 || page.Height <= 0 {
		return fmt.Errorf("empty page dimensions")
	}
	prec := opts.Precision
	if prec <= 0 {
		prec = defaultSVGPrecision
	}
	sw := &svgSceneWriter{
		ctx:         ctx,
		prec:        prec,
		opts:        opts,
		fonts:       fonts,
		pngEnc:      enc,
		fallbackDPI: opts.FallbackDPI,
		warning:     warn,
	}
	var bg gfxgo.Color
	hasBG := false
	if opts.Background != nil {
		bg = *opts.Background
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
		return err
	}
	for _, lk := range page.Links {
		if lk.Bounds.Empty() {
			continue
		}
		href := sanitizeSVGLinkURI(lk.URI)
		if href == "" {
			continue
		}
		sw.body.WriteString(`<a href="`)
		sw.writeEscaped(&sw.body, href)
		sw.body.WriteString(`"><rect x="`)
		sw.writeNum(&sw.body, lk.Bounds.Min.X)
		sw.body.WriteString(`" y="`)
		sw.writeNum(&sw.body, lk.Bounds.Min.Y)
		sw.body.WriteString(`" width="`)
		sw.writeNum(&sw.body, lk.Bounds.Width())
		sw.body.WriteString(`" height="`)
		sw.writeNum(&sw.body, lk.Bounds.Height())
		sw.body.WriteString(`" fill="none" pointer-events="all"/></a>`)
	}
	bw := bufio.NewWriterSize(w, 32<<10)
	var hdr bytes.Buffer
	hdr.WriteString(`<svg xmlns="http://www.w3.org/2000/svg" width="`)
	sw.writeNum(&hdr, page.Width)
	hdr.WriteString(`pt" height="`)
	sw.writeNum(&hdr, page.Height)
	hdr.WriteString(`pt" viewBox="0 0 `)
	sw.writeNum(&hdr, page.Width)
	hdr.WriteByte(' ')
	sw.writeNum(&hdr, page.Height)
	hdr.WriteString(`">`)
	_, _ = bw.Write(hdr.Bytes())
	if sw.defs.Len() > 0 {
		_, _ = bw.WriteString(`<defs>`)
		_, _ = bw.Write(sw.defs.Bytes())
		_, _ = bw.WriteString(`</defs>`)
	}
	_, _ = bw.Write(sw.body.Bytes())
	_, _ = bw.WriteString(`</svg>`)
	return bw.Flush()
}

// sanitizeSVGLinkURI 校验并过滤超链接地址以杜绝javascript/vbscript/data等XSS伪协议
// 入参: uri 原始超链接地址
// 返回: string 过滤后的安全超链接，不安全或空值返回空串
func sanitizeSVGLinkURI(uri string) string {
	u := strings.TrimSpace(uri)
	if u == "" {
		return ""
	}
	for i := 0; i < len(u); i++ {
		if u[i] < 0x20 || u[i] == 0x7F {
			return ""
		}
	}
	low := strings.ToLower(u)
	if strings.HasPrefix(low, "http://") || strings.HasPrefix(low, "https://") || strings.HasPrefix(low, "mailto:") || strings.HasPrefix(low, "tel:") || strings.HasPrefix(low, "#") {
		return u
	}
	if !strings.ContainsRune(low, ':') {
		return u
	}
	return ""
}

// svgHexColor 将非预乘gfxgo.Color格式化为#RRGGBB十六进制色值
// 入参: c 非预乘颜色值
// 返回: string 小写#RRGGBB格式色值字符串
func svgHexColor(c gfxgo.Color) string {
	r := uint8(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255.0))
	const hexDigits = "0123456789abcdef"
	var out [7]byte
	out[0] = '#'
	out[1] = hexDigits[r>>4]
	out[2] = hexDigits[r&0x0F]
	out[3] = hexDigits[g>>4]
	out[4] = hexDigits[g&0x0F]
	out[5] = hexDigits[b>>4]
	out[6] = hexDigits[b&0x0F]
	return string(out[:])
}

// svgImageMIME 返回受支持内嵌位图格式的MIME类型
// 入参: format 图像格式标识
// 返回: string 对应MIME类型，不支持时返回空串
func svgImageMIME(format string) string {
	switch strings.ToLower(format) {
	case "png":
		return "image/png"
	case "jpeg", "jpg":
		return "image/jpeg"
	case "gif":
		return "image/gif"
	case "svg":
		return "image/svg+xml"
	}
	return ""
}

// svgFontFamilyValue 为含东亚字符的纯西文字族追加兼容中文回退字族
// 入参: family 原始字体族名, text 文本内容
// 返回: string SVG font-family属性值
func svgFontFamilyValue(family, text string) string {
	if cjk := cjkFamilyForLatinFont(family); cjk != "" {
		for _, r := range text {
			if isCJKRune(r) {
				return family + ", " + cjk
			}
		}
	}
	return family
}

// svgSpreadMethodAttr 将OpenType Extend枚举映射为SVG渐变spreadMethod属性
// 入参: ext OpenType Extend枚举值
// 返回: string SVG spreadMethod属性片段，默认pad返回空串
func svgSpreadMethodAttr(ext uint8) string {
	switch ext {
	case 1:
		return ` spreadMethod="repeat"`
	case 2:
		return ` spreadMethod="reflect"`
	default:
		return ""
	}
}

// svgFilterPadding 计算SVG userSpaceOnUse滤镜所需的安全外扩边距
// 入参: eff 视觉效果集合, strokePad 描边宽度带来的基础边距
// 返回: float64 滤镜区域外扩边距pt
func svgFilterPadding(eff *SceneEffects, strokePad float64) float64 {
	pad := math.Max(strokePad, 16.0)
	if eff == nil {
		return pad
	}
	if sh := eff.OuterShadow; sh != nil {
		if v := math.Abs(sh.Dist) + sh.Blur*3.0 + 8.0; v > pad {
			pad = v
		}
	}
	if gl := eff.Glow; gl != nil && gl.Radius > 0 {
		if v := gl.Radius*3.0 + 8.0; v > pad {
			pad = v
		}
	}
	if se := eff.SoftEdge; se != nil && se.Radius > 0 {
		if v := se.Radius*3.0 + 8.0; v > pad {
			pad = v
		}
	}
	if bl := eff.Blur; bl != nil && bl.Radius > 0 {
		if v := bl.Radius*3.0 + 8.0; v > pad {
			pad = v
		}
	}
	if is := eff.InnerShadow; is != nil {
		if v := math.Abs(is.Dist) + is.Blur*3.0 + 8.0; v > pad {
			pad = v
		}
	}
	return pad
}

// svgBoundsNeedsUserSpaceFilter 判断包围盒是否呈现零宽或零高（如水平/垂直直线），从而避免objectBoundingBox裁切消失
// 入参: b 对象局部包围盒
// 返回: bool 是否需要改用userSpaceOnUse滤镜坐标系
func svgBoundsNeedsUserSpaceFilter(b gfxgo.Rect) bool {
	if b.Min == (gfxgo.Point{}) && b.Max == (gfxgo.Point{}) {
		return false
	}
	return b.Max.X-b.Min.X <= 1e-4 || b.Max.Y-b.Min.Y <= 1e-4
}

// isVerticalStackMode 判断竖排模式是否采用逐字垂直堆叠排版（含eaVert/mongolianVert/wordArtVert/wordArtVertRtl）
// 入参: mode 场景文本VerticalMode字段值
// 返回: bool 是否为逐字栈式竖排模式
func isVerticalStackMode(mode string) bool {
	switch mode {
	case "", "eaVert", "mongolianVert", "wordArtVert", "wordArtVertRtl":
		return true
	}
	return false
}

// isVerticalRotateMode 判断竖排模式是否采用整段90度或270度旋转变换（vert/vert270）
// 入参: mode 场景文本VerticalMode字段值
// 返回: bool 是否为整段旋转竖排模式
func isVerticalRotateMode(mode string) bool {
	return mode == "vert" || mode == "vert270"
}

// verticalRotateMatrix 构造vert(+90度)或vert270(-90度)整段旋转竖排的局部变换矩阵
// 入参: t 场景文本图元
// 返回: gfxgo.Matrix 局部旋转仿射矩阵
func verticalRotateMatrix(t *SceneText) gfxgo.Matrix {
	if t.VerticalMode == "vert" {
		return gfxgo.Translate(t.X+t.Height, t.Y).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
	}
	return gfxgo.Translate(t.X, t.Y+t.Width).Mul(gfxgo.Rotate(-math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
}

// estimateTextBounds 估算SceneText在局部空间中的包围盒
// 入参: t 场景文本图元, fonts 字体目录
// 返回: gfxgo.Rect 估算局部包围盒
func estimateTextBounds(t *SceneText, fonts *fontCatalog) gfxgo.Rect {
	if t == nil {
		return gfxgo.Rect{}
	}
	size := t.FontSize
	if size <= 0 {
		size = 11
	}
	scaleX := t.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	if t.Vertical && isVerticalStackMode(t.VerticalMode) {
		w := t.Width
		if w <= 0 {
			w = size * scaleX
		}
		h := t.Height
		if h <= 0 {
			if fonts != nil && t.Text != "" {
				vMode := t.VerticalMode
				if vMode == "" {
					vMode = "eaVert"
				}
				_, h = fonts.measureVerticalText(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.CharSpacing, scaleX, t.Text, vMode, t.Lang)
			}
			if h <= 0 {
				cnt := len(t.Glyphs)
				if cnt == 0 && t.Text != "" {
					cnt = len([]rune(t.Text))
				}
				if cnt == 0 {
					cnt = 1
				}
				h = float64(cnt) * size * 1.12
			}
		}
		return gfxgo.RectXYWH(t.X, t.Y, w, h)
	}
	w := t.Width
	if w <= 0 {
		if fonts != nil && t.Text != "" {
			w = fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text) * scaleX
		} else {
			w = size
		}
	}
	h := t.Height
	if h <= 0 {
		if fonts != nil {
			asc, desc, _ := fonts.lineMetricsWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size)
			h = asc + desc
		}
		if h <= 0 {
			h = size * 1.2
		}
	}
	return gfxgo.RectXYWH(t.X, t.Y, w, h)
}

// estimateElementsBounds 递归估算场景元素切片在当前坐标系中的合并包围盒
// 入参: elems 场景元素切片, fonts 字体目录
// 返回: gfxgo.Rect 合并后的外接包围盒
func estimateElementsBounds(elems []SceneElement, fonts *fontCatalog) gfxgo.Rect {
	return estimateElementsBoundsDepth(elems, fonts, 0)
}

// estimateElementsBoundsDepth 携带深度上限递归估算场景元素切片的合并包围盒防止恶意深层嵌套栈溢出
// 入参: elems 场景元素切片, fonts 字体目录, depth 当前组递归深度
// 返回: gfxgo.Rect 合并后的外接包围盒
func estimateElementsBoundsDepth(elems []SceneElement, fonts *fontCatalog, depth int) gfxgo.Rect {
	if depth >= maxSceneGroupRecursionDepth {
		return gfxgo.Rect{}
	}
	var out gfxgo.Rect
	has := false
	addRect := func(r gfxgo.Rect) {
		if r.Min == (gfxgo.Point{}) && r.Max == (gfxgo.Point{}) {
			return
		}
		if !has {
			out = r
			has = true
			return
		}
		out = gfxgo.Rect{
			Min: gfxgo.Pt(math.Min(out.Min.X, r.Min.X), math.Min(out.Min.Y, r.Min.Y)),
			Max: gfxgo.Pt(math.Max(out.Max.X, r.Max.X), math.Max(out.Max.Y, r.Max.Y)),
		}
	}
	for i := 0; i < len(elems); i++ {
		el := elems[i]
		switch el.Kind {
		case SceneElementPath:
			if el.Path != nil && !el.Path.Path.Empty() {
				b := el.Path.Path.Bounds()
				if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
					b = el.Path.Path.Transform(el.Path.Matrix).Bounds()
				}
				addRect(b)
			}
		case SceneElementText:
			if el.Text != nil {
				b := estimateTextBounds(el.Text, fonts)
				m := el.Text.Matrix
				if el.Text.Vertical && isVerticalRotateMode(el.Text.VerticalMode) {
					rm := verticalRotateMatrix(el.Text)
					if m.IsZero() || m.IsIdentity() {
						m = rm
					} else {
						m = m.Mul(rm)
					}
				}
				addRect(transformRectBounds(b, m))
			}
		case SceneElementImage:
			if el.Image != nil && !el.Image.Bounds.Empty() {
				addRect(transformRectBounds(el.Image.Bounds, el.Image.Matrix))
			}
		case SceneElementGroupPush:
			endIdx := findMatchingGroupPop(elems, i)
			sub := estimateElementsBoundsDepth(elems[i+1:endIdx], fonts, depth+1)
			if el.Group != nil {
				sub = transformRectBounds(sub, el.Group.Matrix)
			}
			addRect(sub)
			i = endIdx
		}
	}
	return out
}

// renderRendererPages 复用Fork与共享缓存多核并发渲染指定页码，统一预解析共享*fontCatalog校验页数并在所有Worker间复用
// 入参: r 渲染器实例, ctx 取消Context, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, overrideFonts 覆盖字体选项指针, overrideWarn 覆盖诊断回调, createOnWarnOnly 无基准目录且仅覆盖诊断时是否新建字体目录, renderOne 接收共享字体与诊断回调的单页渲染函数, fn 串行安全结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func renderRendererPages[T any](r *Renderer, ctx context.Context, pages []int, workers int, overrideFonts *FontOptions, overrideWarn WarningFunc, createOnWarnOnly bool, renderOne func(context.Context, *Renderer, int, *fontCatalog, WarningFunc) (T, error), fn func(int, T) error) error {
	if fn == nil {
		return fmt.Errorf("%w: nil callback", ErrNilArgument)
	}
	rd, scenes, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	baseOpts, baseWarn := r.baseFontSettings(baseFonts)
	effFonts, effWarn := resolveOverrideFonts(baseFonts, baseOpts, baseWarn, overrideFonts, overrideWarn, createOnWarnOnly)
	var totalPages int
	if rd != nil {
		totalPages, err = rd.provider.pageCount(ctx, effFonts)
		if err != nil {
			return err
		}
	} else {
		totalPages = len(scenes)
	}
	targets := pages
	if len(targets) == 0 {
		targets = make([]int, totalPages)
		for i := range totalPages {
			targets[i] = i
		}
	} else {
		for _, p := range targets {
			if p < 0 || p >= totalPages {
				return fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, p, totalPages)
			}
		}
	}
	if len(targets) == 0 {
		return nil
	}
	if workers <= 0 {
		workers = runtime.GOMAXPROCS(0)
	}
	if workers > len(targets) {
		workers = len(targets)
	}
	if workers <= 1 {
		for _, p := range targets {
			res, err := renderOne(ctx, r, p, effFonts, effWarn)
			if err != nil {
				return err
			}
			if err := fn(p, res); err != nil {
				return err
			}
		}
		return nil
	}
	runCtx, cancel := context.WithCancel(ctx)
	defer cancel()
	var nextIdx atomic.Int64
	var cbMu sync.Mutex
	var errMu sync.Mutex
	var firstErr error
	recordErr := func(e error) {
		if e == nil {
			return
		}
		errMu.Lock()
		if firstErr == nil {
			firstErr = e
			cancel()
		}
		errMu.Unlock()
	}
	invokeCallback := func(page int, res T) error {
		cbMu.Lock()
		defer cbMu.Unlock()
		if err := runCtx.Err(); err != nil {
			return err
		}
		return fn(page, res)
	}
	var wg sync.WaitGroup
	for range workers {
		workerRen, ferr := r.Fork(runCtx)
		if ferr != nil {
			recordErr(ferr)
			break
		}
		workerRen.opts.Workers = 1
		wg.Add(1)
		go func(wr *Renderer) {
			defer wg.Done()
			defer wr.Close()
			for {
				i := int(nextIdx.Add(1) - 1)
				if i >= len(targets) {
					return
				}
				if err := runCtx.Err(); err != nil {
					recordErr(err)
					return
				}
				p := targets[i]
				res, err := renderOne(runCtx, wr, p, effFonts, effWarn)
				if err != nil {
					recordErr(err)
					return
				}
				if cbErr := invokeCallback(p, res); cbErr != nil {
					recordErr(cbErr)
					return
				}
			}
		}(workerRen)
	}
	wg.Wait()
	return firstErr
}

// PageText 提取并返回指定0基页码的结构化页面文本与定位片段并在关闭后返回os.ErrClosed
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *PageText 结构化页面文本, error 关闭、越界、取消或提取错误
func (r *Reader) PageText(ctx context.Context, index int) (*PageText, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	scene, err := r.provider.pageScene(ctx, index, r.fonts)
	if err != nil {
		return nil, err
	}
	return extractPageTextFromScene(scene), nil
}

// Close 释放当前渲染器实例自身编码器状态，不关闭外部传入的只读Reader
// 返回: error 关闭错误（始终为nil）
func (r *Renderer) Close() error {
	if r == nil {
		return nil
	}
	r.mu.Lock()
	defer r.mu.Unlock()
	r.closed = true
	r.pngEncoder = nil
	return nil
}

// Fork 克隆共享只读Reader或场景切片、字体目录与图像解码缓存的并发安全工作渲染器
// 入参: ctx 取消Context
// 返回: *Renderer 克隆后的工作渲染器实例, error 参数、关闭或取消错误
func (r *Renderer) Fork(ctx context.Context) (*Renderer, error) {
	if r == nil {
		return nil, fmt.Errorf("%w: nil renderer", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	r.mu.Lock()
	closed := r.closed
	rd := r.reader
	scenes := r.scenes
	opts := r.opts
	fonts := r.fonts
	imgCache := r.imgCache
	r.mu.Unlock()
	if closed || (rd == nil && scenes == nil) || (rd != nil && rd.isClosed()) {
		return nil, os.ErrClosed
	}
	return &Renderer{
		reader:     rd,
		scenes:     scenes,
		opts:       opts,
		fonts:      fonts,
		imgCache:   imgCache,
		pngEncoder: gfxgo.NewPNGEncoder(),
	}, nil
}

// PageCount 返回当前文档或场景集合总页数
// 入参: ctx 取消Context
// 返回: int 文档总页数, error 关闭、取消或解析错误
func (r *Renderer) PageCount(ctx context.Context) (int, error) {
	rd, scenes, fonts, _, err := r.state()
	if err != nil {
		return 0, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	if rd != nil {
		return rd.provider.pageCount(ctx, fonts)
	}
	return len(scenes), nil
}

// PageSize 返回指定0基页码的逻辑页面宽高（单位pt）
// 入参: ctx 取消Context, index 0基页码索引
// 返回: float64 页面宽度pt, float64 页面高度pt, error 关闭、越界或取消错误
func (r *Renderer) PageSize(ctx context.Context, index int) (float64, float64, error) {
	rd, scenes, fonts, _, err := r.state()
	if err != nil {
		return 0, 0, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, 0, err
	}
	if rd != nil {
		return rd.provider.pageSize(ctx, index, fonts)
	}
	if index < 0 || index >= len(scenes) {
		return 0, 0, fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, index, len(scenes))
	}
	return scenes[index].Width, scenes[index].Height, nil
}

// loadPageScene 从底层Reader或内存场景切片获取指定0基页码的场景对象
// 入参: ctx 取消Context, rd 只读阅读器, scenes 内存场景切片, index 0基页码索引, fonts 生效字体目录
// 返回: *PageScene 页面场景, bool 是否来自共享缓存, error 越界、取消或构建错误
func (r *Renderer) loadPageScene(ctx context.Context, rd *Reader, scenes []*PageScene, index int, fonts *fontCatalog) (*PageScene, bool, error) {
	if rd != nil {
		scene, err := rd.provider.pageScene(ctx, index, fonts)
		if err != nil {
			return nil, false, err
		}
		_, shared := rd.provider.(*docxProvider)
		return scene, shared, nil
	}
	if index < 0 || index >= len(scenes) {
		return nil, false, fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, index, len(scenes))
	}
	return scenes[index], true, nil
}

// pageSceneCore 内部构建指定0基页码的矢量语义场景并按需惰性物化字形轮廓
// 入参: ctx 取消Context, index 0基页码索引, materializeOutlines 是否物化公开SceneGlyph.Outline
// 返回: *PageScene 单页统一矢量语义场景, error 关闭、越界、取消或构建错误
func (r *Renderer) pageSceneCore(ctx context.Context, index int, materializeOutlines bool) (*PageScene, error) {
	rd, scenes, fonts, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	scene, shared, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return nil, err
	}
	if materializeOutlines {
		scene = materializePageSceneOutlines(scene, shared)
	}
	return scene, nil
}

// PageScene 构建并返回指定0基页码的统一矢量语义场景
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *PageScene 单页统一矢量语义场景, error 关闭、越界、取消或构建错误
func (r *Renderer) PageScene(ctx context.Context, index int) (*PageScene, error) {
	return r.pageSceneCore(ctx, index, true)
}

// PageText 提取并返回指定0基页码的结构化页面文本与定位片段
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *PageText 结构化页面文本, error 关闭、越界、取消或提取错误
func (r *Renderer) PageText(ctx context.Context, index int) (*PageText, error) {
	scene, err := r.pageSceneCore(ctx, index, false)
	if err != nil {
		return nil, err
	}
	return extractPageTextFromScene(scene), nil
}

// RenderPage 使用默认渲染选项将指定页码光栅化为*image.RGBA图像
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) RenderPage(ctx context.Context, index int) (*image.RGBA, error) {
	rd, scenes, fonts, imgCache, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACore(ctx, page, r.opts, fonts, r.effectiveWarning(r.opts.Warning, fonts), imgCache)
}

// renderPageWithFonts 使用已解析的共享字体目录与诊断回调光栅化指定页码为*image.RGBA
// 入参: ctx 取消Context, index 0基页码索引, effOpts 合并后的有效渲染选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) renderPageWithFonts(ctx context.Context, index int, effOpts RenderOptions, fonts *fontCatalog, warn WarningFunc) (*image.RGBA, error) {
	rd, scenes, _, imgCache, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACore(ctx, page, effOpts, fonts, warn, imgCache)
}

// RenderPageWithOptions 使用覆盖渲染选项将指定页码光栅化为*image.RGBA图像（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消Context, index 0基页码索引, opts 覆盖渲染选项
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) RenderPageWithOptions(ctx context.Context, index int, opts RenderOptions) (*image.RGBA, error) {
	_, _, baseFonts, _, err := r.state()
	if err != nil {
		return nil, err
	}
	effOpts := r.mergeOptions(opts)
	fonts, warn := r.fontsFor(opts, baseFonts)
	return r.renderPageWithFonts(ctx, index, effOpts, fonts, warn)
}

// RenderPagePNG 将指定页码分带流式渲染并直连无损PNG编码器写入输出流
// 入参: ctx 取消Context, index 0基页码索引, w 目标PNG输出流
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPagePNG(ctx context.Context, index int, w io.Writer) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, scenes, fonts, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return err
	}
	r.mu.Lock()
	enc := r.pngEncoder
	opts := r.opts
	r.mu.Unlock()
	return renderSceneToPNGCore(ctx, page, w, opts, fonts, r.effectiveWarning(opts.Warning, fonts), imgCache, enc)
}

// renderPagePNGWithFonts 使用已解析的共享字体目录与诊断回调分带流式渲染并编码指定页码为PNG
// 入参: ctx 取消Context, index 0基页码索引, w 目标PNG输出流, effOpts 合并后的有效渲染选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) renderPagePNGWithFonts(ctx context.Context, index int, w io.Writer, effOpts RenderOptions, fonts *fontCatalog, warn WarningFunc) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, scenes, _, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return err
	}
	r.mu.Lock()
	enc := r.pngEncoder
	r.mu.Unlock()
	return renderSceneToPNGCore(ctx, page, w, effOpts, fonts, warn, imgCache, enc)
}

// RenderPagePNGWithOptions 使用覆盖渲染选项将指定页码分带流式渲染并编码为无损PNG写入输出流（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消Context, index 0基页码索引, w 目标PNG输出流, opts 覆盖渲染选项
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPagePNGWithOptions(ctx context.Context, index int, w io.Writer, opts RenderOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	_, _, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	effOpts := r.mergeOptions(opts)
	fonts, warn := r.fontsFor(opts, baseFonts)
	return r.renderPagePNGWithFonts(ctx, index, w, effOpts, fonts, warn)
}

// RenderPagesPNG 复用Fork与共享缓存多核并发渲染指定页码（pages为空时渲染全部页）并串行回调输出PNG字节
// 入参: ctx 取消Context, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesPNG(ctx context.Context, pages []int, workers int, fn func(page int, pngData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, nil, nil, false, func(c context.Context, wr *Renderer, p int, _ *fontCatalog, _ WarningFunc) ([]byte, error) {
		var buf bytes.Buffer
		if err := wr.RenderPagePNG(c, p, &buf); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPagesPNGWithOptions 复用Fork与共享缓存按覆盖选项多核并发渲染指定页码并串行回调输出PNG字节
// 入参: ctx 取消Context, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, opts 本次覆盖渲染选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesPNGWithOptions(ctx context.Context, pages []int, workers int, opts RenderOptions, fn func(page int, pngData []byte) error) error {
	effOpts := opts
	if workers > 1 && effOpts.Workers <= 0 {
		effOpts.Workers = 1
	}
	return renderRendererPages(r, ctx, pages, workers, opts.Fonts, opts.Warning, true, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc) ([]byte, error) {
		var buf bytes.Buffer
		if err := wr.renderPagePNGWithFonts(c, p, &buf, wr.mergeOptions(effOpts), fonts, warn); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPages 复用Fork与共享缓存多核并发光栅化指定页码（pages为空时渲染全部页）并串行回调输出*image.RGBA
// 入参: ctx 取消Context, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPages(ctx context.Context, pages []int, workers int, fn func(page int, img *image.RGBA) error) error {
	return renderRendererPages(r, ctx, pages, workers, nil, nil, false, func(c context.Context, wr *Renderer, p int, _ *fontCatalog, _ WarningFunc) (*image.RGBA, error) {
		return wr.RenderPage(c, p)
	}, fn)
}

// RenderPagesWithOptions 复用Fork与共享缓存按覆盖选项多核并发光栅化指定页码并串行回调输出*image.RGBA
// 入参: ctx 取消Context, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, opts 本次覆盖渲染选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesWithOptions(ctx context.Context, pages []int, workers int, opts RenderOptions, fn func(page int, img *image.RGBA) error) error {
	effOpts := opts
	if workers > 1 && effOpts.Workers <= 0 {
		effOpts.Workers = 1
	}
	return renderRendererPages(r, ctx, pages, workers, opts.Fonts, opts.Warning, true, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc) (*image.RGBA, error) {
		return wr.renderPageWithFonts(c, p, wr.mergeOptions(effOpts), fonts, warn)
	}, fn)
}

// RenderPagesSVG 复用Fork与共享缓存多核并发导出指定页码矢量SVG（pages为空时导出全部页）并串行回调输出SVG字节
// 入参: ctx 取消Context, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, opts SVG导出选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个导出/回调错误
func (r *Renderer) RenderPagesSVG(ctx context.Context, pages []int, workers int, opts SVGOptions, fn func(page int, svgData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, opts.Fonts, opts.Warning, false, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc) ([]byte, error) {
		var buf bytes.Buffer
		if err := wr.renderPageSVGWithFonts(c, p, &buf, opts, fonts, warn); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPageJPEG 将指定页码分带流式渲染并直连白底JPEG编码器写入输出流
// 入参: ctx 取消Context, index 0基页码索引, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值采用默认值)
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPageJPEG(ctx context.Context, index int, w io.Writer, quality int) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, scenes, fonts, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return err
	}
	return renderSceneToJPEGCore(ctx, page, w, quality, r.opts, fonts, r.effectiveWarning(r.opts.Warning, fonts), imgCache)
}

// RenderPageJPEGWithOptions 使用覆盖渲染选项将指定页码分带流式渲染并编码为白底JPEG写入输出流（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消Context, index 0基页码索引, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值采用默认值), opts 覆盖渲染选项
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPageJPEGWithOptions(ctx context.Context, index int, w io.Writer, quality int, opts RenderOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, scenes, baseFonts, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	effOpts := r.mergeOptions(opts)
	fonts, warn := r.fontsFor(opts, baseFonts)
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return err
	}
	return renderSceneToJPEGCore(ctx, page, w, quality, effOpts, fonts, warn, imgCache)
}

// renderPageSVGWithFonts 使用已解析的共享字体目录与诊断回调将指定页码导出为高精度标准矢量SVG
// 入参: ctx 取消Context, index 0基页码索引, w 目标SVG输出流, opts SVG导出选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: error 参数、关闭、越界、取消或导出写入错误
func (r *Renderer) renderPageSVGWithFonts(ctx context.Context, index int, w io.Writer, opts SVGOptions, fonts *fontCatalog, warn WarningFunc) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, scenes, _, _, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, err := r.loadPageScene(ctx, rd, scenes, index, fonts)
	if err != nil {
		return err
	}
	r.mu.Lock()
	enc := r.pngEncoder
	r.mu.Unlock()
	return renderSceneToSVGCore(ctx, page, w, opts, fonts, warn, enc)
}

// RenderPageSVG 将指定页码导出为高精度标准矢量SVG写入输出流
// 入参: ctx 取消Context, index 0基页码索引, w 目标SVG输出流, opts SVG导出选项
// 返回: error 参数、关闭、越界、取消或导出写入错误
func (r *Renderer) RenderPageSVG(ctx context.Context, index int, w io.Writer, opts SVGOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	_, _, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	fonts, warn := r.fontsForSVG(opts, baseFonts)
	return r.renderPageSVGWithFonts(ctx, index, w, opts, fonts, warn)
}

// state 校验渲染器与底层阅读器状态并返回共享只读组件
// 返回: *Reader 底层阅读器, []*PageScene 内存场景切片, *fontCatalog 字体目录, *renderImageCache 共享图像缓存, error 空接收者或已关闭错误
func (r *Renderer) state() (*Reader, []*PageScene, *fontCatalog, *renderImageCache, error) {
	if r == nil {
		return nil, nil, nil, nil, fmt.Errorf("%w: nil renderer", ErrNilArgument)
	}
	r.mu.Lock()
	closed := r.closed
	rd := r.reader
	scenes := r.scenes
	fonts := r.fonts
	imgCache := r.imgCache
	r.mu.Unlock()
	if closed || (rd == nil && scenes == nil) || (rd != nil && rd.isClosed()) {
		return nil, nil, nil, nil, os.ErrClosed
	}
	return rd, scenes, fonts, imgCache, nil
}

// mergeOptions 以渲染器默认配置为基准合并单次覆盖选项（非零字段覆盖，零值字段继承默认配置）
// 入参: override 单次渲染覆盖选项
// 返回: RenderOptions 合并后的有效渲染选项
func (r *Renderer) mergeOptions(override RenderOptions) RenderOptions {
	eff := r.opts
	if override.DPI > 0 {
		eff.DPI = override.DPI
	}
	if override.Scale > 0 {
		eff.Scale = override.Scale
	}
	if override.Region != nil {
		eff.Region = override.Region
	}
	if override.Background != nil {
		eff.Background = override.Background
	}
	if override.Workers > 0 {
		eff.Workers = override.Workers
	}
	if override.Limits != nil {
		eff.Limits = override.Limits
	}
	if override.Fonts != nil {
		eff.Fonts = override.Fonts
	}
	if override.Warning != nil {
		eff.Warning = override.Warning
	}
	return eff
}

// effectiveWarning 解析当前渲染调用生效的非致命诊断回调
// 入参: optWarn 调用方显式指定的诊断回调, fonts 当前生效的字体目录
// 返回: WarningFunc 生效的诊断回调函数
func (r *Renderer) effectiveWarning(optWarn WarningFunc, fonts *fontCatalog) WarningFunc {
	if optWarn != nil {
		return optWarn
	}
	if fonts != nil && fonts.warning != nil {
		return fonts.warning
	}
	if r != nil && r.reader != nil {
		return r.reader.warning
	}
	return nil
}

// baseFontSettings 提取渲染器当前的基准字体选项与默认诊断回调
// 入参: base 渲染器默认字体目录
// 返回: FontOptions 基准字体选项, WarningFunc 基准诊断回调
func (r *Renderer) baseFontSettings(base *fontCatalog) (FontOptions, WarningFunc) {
	var baseOpts FontOptions
	var baseWarn WarningFunc
	if base != nil {
		baseOpts = base.opts
		baseWarn = base.warning
	} else if r != nil && r.reader != nil {
		baseOpts = r.reader.fontOpts
		baseWarn = r.reader.warning
	}
	if baseWarn == nil && r != nil {
		baseWarn = r.opts.Warning
	}
	return baseOpts, baseWarn
}

// fontsFor 按本次覆盖渲染选项复用默认字体目录或派生带新字体与诊断配置的字体目录
// 入参: opts 覆盖渲染选项, base 渲染器默认字体目录
// 返回: *fontCatalog 生效字体目录, WarningFunc 生效诊断回调
func (r *Renderer) fontsFor(opts RenderOptions, base *fontCatalog) (*fontCatalog, WarningFunc) {
	baseOpts, baseWarn := r.baseFontSettings(base)
	return resolveRenderFonts(base, baseOpts, baseWarn, opts)
}

// fontsForSVG 按本次SVG导出选项复用默认字体目录或派生带新字体与诊断配置的字体目录
// 入参: opts SVG导出选项, base 渲染器默认字体目录
// 返回: *fontCatalog 生效字体目录, WarningFunc 生效诊断回调
func (r *Renderer) fontsForSVG(opts SVGOptions, base *fontCatalog) (*fontCatalog, WarningFunc) {
	baseOpts, baseWarn := r.baseFontSettings(base)
	return resolveSVGFonts(base, baseOpts, baseWarn, opts)
}

// ensureRGBA 按需并发安全地将gfxgo.Surface转换为预乘*image.RGBA（PixelRGBA8Premul直出零拷贝）
// 返回: *image.RGBA 预乘RGBA图像
func (b *cachedBitmap) ensureRGBA() *image.RGBA {
	if b == nil {
		return nil
	}
	b.rgbaOnce.Do(func() {
		if b.rgba == nil && b.surf != nil {
			b.rgba = surfaceToRGBA(b.surf)
		}
	})
	return b.rgba
}

// loadFaceByKey 按已计算的内容SHA-256摘要键查询或解析并有界缓存字体面
// 入参: data 字体原始字节, hk 字体内容哈希键
// 返回: *basefont.Face 解析后的字体面, error 解析错误
func (c *renderImageCache) loadFaceByKey(data []byte, hk fontBlobKey) (*basefont.Face, error) {
	c.faceMu.RLock()
	if f, ok := c.facesByHash[hk]; ok {
		c.faceMu.RUnlock()
		return f, nil
	}
	c.faceMu.RUnlock()
	f, err := basefont.Parse(data, hk.index)
	if err != nil {
		return nil, err
	}
	c.faceMu.Lock()
	if c.facesByHash == nil {
		c.facesByHash = make(map[fontBlobKey]*basefont.Face, 8)
	}
	if old, ok := c.facesByHash[hk]; ok {
		c.faceMu.Unlock()
		return old, nil
	}
	if len(c.facesByHash) >= renderImageCacheMaxFaces {
		clear(c.facesByHash)
	}
	c.facesByHash[hk] = f
	c.faceMu.Unlock()
	return f, nil
}

// linkHeadLocked 将LRU节点插入链表头部（需在持有c.mu锁时调用）
// 入参: node 目标LRU缓存节点
func (c *renderImageCache) linkHeadLocked(node *bitmapCacheNode) {
	node.prev = nil
	node.next = c.head
	if c.head != nil {
		c.head.prev = node
	} else {
		c.tail = node
	}
	c.head = node
}

// unlinkLocked 将LRU节点从双向链表摘除（需在持有c.mu锁时调用）
// 入参: node 目标LRU缓存节点
func (c *renderImageCache) unlinkLocked(node *bitmapCacheNode) {
	if node.prev != nil {
		node.prev.next = node.next
	} else if c.head == node {
		c.head = node.next
	}
	if node.next != nil {
		node.next.prev = node.prev
	} else if c.tail == node {
		c.tail = node.prev
	}
	node.prev = nil
	node.next = nil
}

// touchLocked 将命中的LRU节点移至链表头部（需在持有c.mu锁时调用）
// 入参: node 命中的LRU缓存节点
func (c *renderImageCache) touchLocked(node *bitmapCacheNode) {
	if node == nil || c.head == node {
		return
	}
	c.unlinkLocked(node)
	c.linkHeadLocked(node)
}

// evictLocked 按字节预算与条目数量上限从链表尾部淘汰最久未使用的位图节点（需在持有c.mu锁时调用）
func (c *renderImageCache) evictLocked() {
	for c.tail != nil && (c.curBytes > c.maxBytes || len(c.bitmaps)+len(c.effectBitmaps) > renderImageCacheMaxBitmaps) {
		victim := c.tail
		c.unlinkLocked(victim)
		c.curBytes -= victim.bytes
		if victim.isEffect {
			delete(c.effectBitmaps, victim.effKey)
		} else {
			delete(c.bitmaps, victim.sum)
		}
	}
	if c.curBytes < 0 {
		c.curBytes = 0
	}
}

// putBitmapLocked 向有界LRU缓存写入基础位图节点（需在持有c.mu锁时调用）
// 入参: sum 内容SHA-256摘要, bm 已解码位图条目
// 返回: *cachedBitmap 生效缓存条目
func (c *renderImageCache) putBitmapLocked(sum [32]byte, bm *cachedBitmap) *cachedBitmap {
	if old, ok := c.bitmaps[sum]; ok {
		c.touchLocked(old)
		return old.bm
	}
	if bm.bytes > c.maxBytes {
		return bm
	}
	node := &bitmapCacheNode{
		sum:   sum,
		bm:    bm,
		bytes: bm.bytes,
	}
	c.bitmaps[sum] = node
	c.curBytes += node.bytes
	c.linkHeadLocked(node)
	c.evictLocked()
	return bm
}

// putEffectBitmapLocked 向有界LRU缓存写入特效位图节点（需在持有c.mu锁时调用）
// 入参: key 特效位图组合键, bm 处理后的位图条目
// 返回: *cachedBitmap 生效缓存条目
func (c *renderImageCache) putEffectBitmapLocked(key effectBitmapKey, bm *cachedBitmap) *cachedBitmap {
	if old, ok := c.effectBitmaps[key]; ok {
		c.touchLocked(old)
		return old.bm
	}
	if bm.bytes > c.maxBytes {
		return bm
	}
	node := &bitmapCacheNode{
		isEffect: true,
		effKey:   key,
		bm:       bm,
		bytes:    bm.bytes,
	}
	c.effectBitmaps[key] = node
	c.curBytes += node.bytes
	c.linkHeadLocked(node)
	c.evictLocked()
	return bm
}

// loadBitmapWithSum 并发安全地经内容SHA-256摘要、有界LRU与singleFlight解码位图并返回其内容摘要
// 入参: ctx 取消Context, data 位图原始编码字节
// 返回: *cachedBitmap 解码并缓存的位图条目, [32]byte 图像内容SHA-256摘要, error 解码或取消错误
func (c *renderImageCache) loadBitmapWithSum(ctx context.Context, data []byte) (*cachedBitmap, [32]byte, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, [32]byte{}, err
	}
	sum := sha256.Sum256(data)
	c.mu.Lock()
	if node, ok := c.bitmaps[sum]; ok {
		c.touchLocked(node)
		bm := node.bm
		c.mu.Unlock()
		return bm, sum, nil
	}
	if call, waiting := c.inflightBitmaps[sum]; waiting {
		c.mu.Unlock()
		select {
		case <-call.done:
			return call.bm, sum, call.err
		case <-ctx.Done():
			return nil, sum, ctx.Err()
		}
	}
	call := &bitmapFlightCall{done: make(chan struct{})}
	c.inflightBitmaps[sum] = call
	c.mu.Unlock()
	var bm *cachedBitmap
	var err error
	completed := false
	func() {
		defer func() {
			c.mu.Lock()
			if completed {
				if err == nil && bm != nil {
					bm = c.putBitmapLocked(sum, bm)
				}
				call.bm = bm
				call.err = err
			} else {
				call.err = errRenderCacheFlightPanicked
			}
			delete(c.inflightBitmaps, sum)
			close(call.done)
			c.mu.Unlock()
		}()
		bm, err = decodeBitmapDirect(context.WithoutCancel(ctx), data)
		completed = true
	}()
	if ctx.Err() != nil {
		return nil, sum, ctx.Err()
	}
	return bm, sum, err
}

// loadBitmapWithEffects 并发安全地加载并缓存施加像素色彩特效后的位图与gfxgo表面，单次调用零重复哈希
// 入参: ctx 取消Context, data 位图原始编码字节, eff 图像色彩特效配置
// 返回: *cachedBitmap 特效处理并缓存的位图条目, error 解码或取消错误
func (c *renderImageCache) loadBitmapWithEffects(ctx context.Context, data []byte, eff *SceneImageEffects) (*cachedBitmap, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	base, sum, err := c.loadBitmapWithSum(ctx, data)
	if err != nil || !hasPixelImageEffects(eff) {
		return base, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	key := effectBitmapKey{sum: sum, eff: hashImageEffects(eff)}
	c.mu.Lock()
	if node, ok := c.effectBitmaps[key]; ok {
		c.touchLocked(node)
		cached := node.bm
		c.mu.Unlock()
		return cached, nil
	}
	if call, waiting := c.inflightEffects[key]; waiting {
		c.mu.Unlock()
		select {
		case <-call.done:
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			return call.bm, call.err
		case <-ctx.Done():
			return nil, ctx.Err()
		}
	}
	call := &bitmapFlightCall{done: make(chan struct{})}
	c.inflightEffects[key] = call
	c.mu.Unlock()
	var entry *cachedBitmap
	var cacheable bool
	completed := false
	func() {
		defer func() {
			c.mu.Lock()
			if completed {
				if cacheable {
					entry = c.putEffectBitmapLocked(key, entry)
				}
				call.bm = entry
				call.err = nil
			} else {
				call.err = errRenderCacheFlightPanicked
			}
			delete(c.inflightEffects, key)
			close(call.done)
			c.mu.Unlock()
		}()
		surf, processed, ferr := applyImageColorEffectsSurface(context.WithoutCancel(ctx), base.surf, eff)
		entry = base
		if ferr == nil && surf != nil {
			entry = &cachedBitmap{
				surf:   surf,
				rgba:   processed,
				format: base.format,
				bytes:  max(int64(len(surf.Data)), 64),
			}
			cacheable = true
		}
		completed = true
	}()
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return entry, nil
}

// loadPatternSurface 并发安全地按图案名称与前背景色构造并缓存8x8标准DrawingML图案表面
// 入参: pattern 预置图案名称, fg 前景色, bg 背景色
// 返回: *gfxgo.Surface 8x8预乘图案表面，创建失败返回nil
func (c *renderImageCache) loadPatternSurface(pattern string, fg, bg gfxgo.Color) *gfxgo.Surface {
	key := patternCacheKey{pattern: pattern, fg: packColorRGBA8(fg), bg: packColorRGBA8(bg)}
	c.mu.Lock()
	if surf, ok := c.patterns[key]; ok {
		c.mu.Unlock()
		return surf
	}
	c.mu.Unlock()
	bits, ok := dmlPatternBits[pattern]
	if !ok {
		bits = dmlPatternBits["pct50"]
	}
	surf, err := gfxgo.NewSurface(8, 8, gfxgo.PixelRGBA8Premul, gfxgo.SRGB())
	if err != nil {
		return nil
	}
	fgPm := fg.Premul()
	bgPm := bg.Premul()
	fgR := uint8(math.Round(clamp01(float64(fgPm.R)) * 255.0))
	fgG := uint8(math.Round(clamp01(float64(fgPm.G)) * 255.0))
	fgB := uint8(math.Round(clamp01(float64(fgPm.B)) * 255.0))
	fgA := uint8(math.Round(clamp01(float64(fgPm.A)) * 255.0))
	bgR := uint8(math.Round(clamp01(float64(bgPm.R)) * 255.0))
	bgG := uint8(math.Round(clamp01(float64(bgPm.G)) * 255.0))
	bgB := uint8(math.Round(clamp01(float64(bgPm.B)) * 255.0))
	bgA := uint8(math.Round(clamp01(float64(bgPm.A)) * 255.0))
	for y := 0; y < 8; y++ {
		row := surf.Data[y*surf.Stride:]
		mask := bits[y]
		for x := 0; x < 8; x++ {
			o := x * 4
			if (mask>>(7-uint(x)))&1 != 0 {
				row[o], row[o+1], row[o+2], row[o+3] = fgR, fgG, fgB, fgA
			} else {
				row[o], row[o+1], row[o+2], row[o+3] = bgR, bgG, bgB, bgA
			}
		}
	}
	c.mu.Lock()
	if old, ok := c.patterns[key]; ok {
		c.mu.Unlock()
		return old
	}
	if len(c.patterns) >= renderImageCacheMaxPatterns {
		clear(c.patterns)
	}
	c.patterns[key] = surf
	c.mu.Unlock()
	return surf
}

// loadSVG 并发安全地按内容摘要、字体目录与singleFlight解析并缓存嵌入式SVG文档与桥接字体轮廓的场景
// 入参: ctx 取消Context, data SVG原始字节, fonts 文本转轮廓采用的字体目录
// 返回: *cachedSVGDoc 解析并缓存的SVG条目, error 解析、取消或构建错误
func (c *renderImageCache) loadSVG(ctx context.Context, data []byte, fonts *fontCatalog) (*cachedSVGDoc, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var fontCatalogID uint64
	if fonts != nil {
		fontCatalogID = fonts.id
	}
	key := svgCacheKey{sum: sha256.Sum256(data), fontCatalogID: fontCatalogID}
	c.mu.Lock()
	if cached, ok := c.svgs[key]; ok {
		c.mu.Unlock()
		return cached, nil
	}
	if call, waiting := c.inflightSVGs[key]; waiting {
		c.mu.Unlock()
		select {
		case <-call.done:
			return call.doc, call.err
		case <-ctx.Done():
			return nil, ctx.Err()
		}
	}
	call := &svgFlightCall{done: make(chan struct{})}
	c.inflightSVGs[key] = call
	c.mu.Unlock()
	var entry *cachedSVGDoc
	var err error
	completed := false
	func() {
		defer func() {
			c.mu.Lock()
			if completed {
				if err == nil && entry != nil {
					if old, ok := c.svgs[key]; ok {
						entry = old
					} else {
						if len(c.svgs) >= renderImageCacheMaxSVGs {
							clear(c.svgs)
						}
						c.svgs[key] = entry
					}
				}
				call.doc = entry
				call.err = err
			} else {
				call.err = errRenderCacheFlightPanicked
			}
			delete(c.inflightSVGs, key)
			close(call.done)
			c.mu.Unlock()
		}()
		workCtx := context.WithoutCancel(ctx)
		decOpts := svg.DecodeOptions{ResolveText: makeSVGTextResolver(fonts)}
		var doc *svg.Document
		doc, err = svg.Parse(workCtx, bytes.NewReader(data), decOpts)
		if err == nil {
			var scene *gfxgo.Scene
			scene, err = doc.BuildScene(workCtx, decOpts)
			if err == nil {
				w, h := doc.Width(), doc.Height()
				if w <= 0 || h <= 0 {
					if vb, ok := doc.ViewBox(); ok {
						if w <= 0 {
							w = vb.Width()
						}
						if h <= 0 {
							h = vb.Height()
						}
					}
				}
				entry = &cachedSVGDoc{scene: scene, w: w, h: h}
			}
		}
		completed = true
	}()
	if ctx.Err() != nil {
		return nil, ctx.Err()
	}
	return entry, err
}

// writeElements 递归序列化SceneElement切片到SVG正文与defs定义区并限制最大组递归深度防止栈溢出
// 入参: ctx 取消Context, elems 场景元素切片
// 返回: error Context取消错误
func (w *svgSceneWriter) writeElements(ctx context.Context, elems []SceneElement) error {
	if w.recursionDepth >= maxSceneGroupRecursionDepth {
		return nil
	}
	w.recursionDepth++
	defer func() {
		w.recursionDepth--
	}()
	clipDepth := 0
	groupDepth := 0
	for i := 0; i < len(elems); i++ {
		if w.ctxErr != nil {
			return w.ctxErr
		}
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		el := elems[i]
		switch el.Kind {
		case SceneElementPath:
			w.writePath(el.Path)
		case SceneElementText:
			w.writeText(el.Text)
		case SceneElementImage:
			w.writeImage(el.Image)
		case SceneElementClipPush:
			if el.Clip != nil && !el.Clip.Path.Empty() {
				cp := el.Clip.Path
				if !el.Clip.Matrix.IsZero() && !el.Clip.Matrix.IsIdentity() {
					cp = cp.Transform(el.Clip.Matrix)
				}
				cid := w.addClipDef(cp, el.Clip.Rule)
				w.body.WriteString(`<g clip-path="url(#`)
				w.body.WriteString(cid)
				w.body.WriteString(`)">`)
				clipDepth++
			}
		case SceneElementClipPop:
			if clipDepth > 0 {
				w.body.WriteString(`</g>`)
				clipDepth--
			}
		case SceneElementGroupPush:
			if el.Group != nil && hasActiveEffects(el.Group.Effects) && (el.Group.Effects.Reflection != nil || hasScaledOuterShadow(el.Group.Effects)) && w.effectDepth < maxEffectGroupRecursionDepth {
				endIdx := findMatchingGroupPop(elems, i)
				subElems := elems[i+1 : endIdx]
				localB := estimateElementsBounds(subElems, w.fonts)
				worldB := transformRectBounds(localB, el.Group.Matrix)
				w.effectDepth++
				w.writeWithSVGEffects(el.Group.Effects, el.Group.Matrix, worldB, 0, func() {
					w.body.WriteString(`<g`)
					if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
						w.body.WriteString(` opacity="`)
						w.writeNum(&w.body, el.Group.Opacity)
						w.body.WriteByte('"')
					}
					w.writeMatrixAttr(&w.body, el.Group.Matrix)
					w.body.WriteByte('>')
					if err := w.writeElements(ctx, subElems); err != nil && w.ctxErr == nil {
						w.ctxErr = err
					}
					w.body.WriteString(`</g>`)
				})
				w.effectDepth--
				i = endIdx
				continue
			}
			w.body.WriteString(`<g`)
			if el.Group != nil {
				if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.writeNum(&w.body, el.Group.Opacity)
					w.body.WriteByte('"')
				}
				if hasActiveEffects(el.Group.Effects) {
					endIdx := findMatchingGroupPop(elems, i)
					localB := estimateElementsBounds(elems[i+1:endIdx], w.fonts)
					if fid := w.addEffectFilterDef(el.Group.Effects, localB, 0); fid != "" {
						w.body.WriteString(` filter="url(#`)
						w.body.WriteString(fid)
						w.body.WriteString(`)"`)
					}
				}
				w.writeMatrixAttr(&w.body, el.Group.Matrix)
			}
			w.body.WriteByte('>')
			groupDepth++
		case SceneElementGroupPop:
			if groupDepth > 0 {
				w.body.WriteString(`</g>`)
				groupDepth--
			}
		}
	}
	for groupDepth > 0 {
		w.body.WriteString(`</g>`)
		groupDepth--
	}
	for clipDepth > 0 {
		w.body.WriteString(`</g>`)
		clipDepth--
	}
	if w.ctxErr != nil {
		return w.ctxErr
	}
	return nil
}

// writeNum 按配置小数精度将浮点数零分配紧凑格式化并直接写入目标缓冲
// 入参: dst 目标字节缓冲区, v 待格式化浮点数值
func (w *svgSceneWriter) writeNum(dst *bytes.Buffer, v float64) {
	if math.IsNaN(v) || math.IsInf(v, 0) || math.Abs(v) < 1e-9 {
		dst.WriteByte('0')
		return
	}
	b := strconv.AppendFloat(w.numBuf[:0], v, 'f', w.prec, 64)
	if dot := bytes.IndexByte(b, '.'); dot >= 0 {
		for len(b) > dot+1 && b[len(b)-1] == '0' {
			b = b[:len(b)-1]
		}
		if b[len(b)-1] == '.' {
			b = b[:len(b)-1]
		}
	}
	if len(b) == 2 && b[0] == '-' && b[1] == '0' {
		dst.WriteByte('0')
		return
	}
	dst.Write(b)
}

// writeHexColor 将非预乘gfxgo.Color零分配格式化为#rrggbb并写入目标缓冲
// 入参: dst 目标字节缓冲区, c 非预乘颜色值
func (w *svgSceneWriter) writeHexColor(dst *bytes.Buffer, c gfxgo.Color) {
	r := uint8(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255.0))
	const hexDigits = "0123456789abcdef"
	var out [7]byte
	out[0] = '#'
	out[1] = hexDigits[r>>4]
	out[2] = hexDigits[r&0x0F]
	out[3] = hexDigits[g>>4]
	out[4] = hexDigits[g&0x0F]
	out[5] = hexDigits[b>>4]
	out[6] = hexDigits[b&0x0F]
	dst.Write(out[:])
}

// ensurePNGEncoder 懒初始化并复用gfxgo无损PNG编码器
// 返回: *gfxgo.PNGEncoder 可复用PNG编码器实例
func (w *svgSceneWriter) ensurePNGEncoder() *gfxgo.PNGEncoder {
	if w.pngEnc == nil {
		w.pngEnc = gfxgo.NewPNGEncoder()
	}
	return w.pngEnc
}

// writeRawBase64 将原始字节切片以流式base64直接写入目标缓冲，避免中间大字符串分配
// 入参: dst 目标字节缓冲区, data 原始字节切片
func (w *svgSceneWriter) writeRawBase64(dst *bytes.Buffer, data []byte) {
	if len(data) == 0 {
		return
	}
	dst.Grow(base64.StdEncoding.EncodedLen(len(data)))
	enc := base64.NewEncoder(base64.StdEncoding, dst)
	_, _ = enc.Write(data)
	_ = enc.Close()
}

// writePNGDataBase64 使用gfxgo.PNGEncoder搭配流式base64.NewEncoder直接向目标缓冲编码PNG数据
// 入参: dst 目标字节缓冲区, img 待编码像素图像
// 返回: error 编码或取消错误
func (w *svgSceneWriter) writePNGDataBase64(dst *bytes.Buffer, img image.Image) error {
	ctx := w.ctx
	if ctx == nil {
		ctx = context.Background()
	}
	mark := dst.Len()
	b64 := base64.NewEncoder(base64.StdEncoding, dst)
	err := w.ensurePNGEncoder().EncodeContext(ctx, b64, img, gfxgo.PNGEncodeOptions{CompressionLevel: 5})
	if cerr := b64.Close(); err == nil {
		err = cerr
	}
	if err != nil {
		dst.Truncate(mark)
		return err
	}
	return nil
}

// writeEscaped 将文本按XML安全转义规则写入目标缓冲
// 入参: dst 目标字节缓冲区, s 原始文本字符串
func (w *svgSceneWriter) writeEscaped(dst *bytes.Buffer, s string) {
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '&':
			dst.WriteString("&amp;")
		case '<':
			dst.WriteString("&lt;")
		case '>':
			dst.WriteString("&gt;")
		case '"':
			dst.WriteString("&quot;")
		case '\'':
			dst.WriteString("&apos;")
		default:
			dst.WriteByte(s[i])
		}
	}
}

// writeMatrixAttr 当矩阵非零且非单位矩阵时写入SVG transform="matrix(...)"属性
// 入参: dst 目标字节缓冲区, m 仿射变换矩阵
func (w *svgSceneWriter) writeMatrixAttr(dst *bytes.Buffer, m gfxgo.Matrix) {
	if m.IsZero() || m.IsIdentity() {
		return
	}
	p := m.AffineParams()
	dst.WriteString(` transform="matrix(`)
	w.writeNum(dst, p[0])
	dst.WriteByte(' ')
	w.writeNum(dst, p[1])
	dst.WriteByte(' ')
	w.writeNum(dst, p[2])
	dst.WriteByte(' ')
	w.writeNum(dst, p[3])
	dst.WriteByte(' ')
	w.writeNum(dst, p[4])
	dst.WriteByte(' ')
	w.writeNum(dst, p[5])
	dst.WriteString(`)"`)
}

// writePathData 将gfxgo.Path转换为仅含M/L/Q/C/Z的标准SVG路径数据串
// 入参: dst 目标字节缓冲区, p 源矢量路径
func (w *svgSceneWriter) writePathData(dst *bytes.Buffer, p gfxgo.Path) {
	tol := math.Pow(10, -float64(w.prec)) * 0.5
	curves := p.ToCurves(tol)
	first := true
	sep := func() {
		if !first {
			dst.WriteByte(' ')
		}
		first = false
	}
	for seg := range curves.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			sep()
			dst.WriteByte('M')
			w.writeNum(dst, seg.P0.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P0.Y)
		case gfxgo.VerbLine:
			sep()
			dst.WriteByte('L')
			w.writeNum(dst, seg.P0.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P0.Y)
		case gfxgo.VerbQuad:
			sep()
			dst.WriteByte('Q')
			w.writeNum(dst, seg.P0.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P0.Y)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P1.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P1.Y)
		case gfxgo.VerbCubic:
			sep()
			dst.WriteByte('C')
			w.writeNum(dst, seg.P0.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P0.Y)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P1.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P1.Y)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P2.X)
			dst.WriteByte(' ')
			w.writeNum(dst, seg.P2.Y)
		case gfxgo.VerbClose:
			sep()
			dst.WriteByte('Z')
		}
	}
}

// allocID 分配单个defs内唯一的SVG元素ID
// 入参: prefix ID字母前缀
// 返回: string 唯一SVG元素ID
func (w *svgSceneWriter) allocID(prefix string) string {
	w.nextID++
	return prefix + strconv.Itoa(w.nextID)
}

// addClipDef 在defs中注册clipPath定义并返回其ID
// 入参: p 裁剪矢量路径, rule 填充绕数规则
// 返回: string 注册的clipPath元素ID
func (w *svgSceneWriter) addClipDef(p gfxgo.Path, rule gfxgo.FillRule) string {
	id := w.allocID("c")
	w.defs.WriteString(`<clipPath id="`)
	w.defs.WriteString(id)
	w.defs.WriteString(`"><path d="`)
	w.writePathData(&w.defs, p)
	w.defs.WriteByte('"')
	if rule == gfxgo.FillEvenOdd {
		w.defs.WriteString(` clip-rule="evenodd"`)
	}
	w.defs.WriteString(`/></clipPath>`)
	return id
}

// writeSVGFilterOpenTag 写入filter起始标签，零宽或零高对象自动采用filterUnits="userSpaceOnUse"防止裁切消失，并在blur/@grow=0时严格收紧滤镜区域
// 入参: id 滤镜唯一ID, eff 视觉效果集合, bounds 目标对象包围盒, strokePad 描边基础边距
func (w *svgSceneWriter) writeSVGFilterOpenTag(id string, eff *SceneEffects, bounds gfxgo.Rect, strokePad float64) {
	w.defs.WriteString(`<filter id="`)
	w.defs.WriteString(id)
	if eff != nil && eff.Blur != nil && eff.Blur.Radius > 0 && eff.Blur.Grow != nil && !*eff.Blur.Grow && eff.OuterShadow == nil && eff.Glow == nil {
		w.defs.WriteString(`" x="0%" y="0%" width="100%" height="100%">`)
		return
	}
	if svgBoundsNeedsUserSpaceFilter(bounds) {
		pad := svgFilterPadding(eff, strokePad)
		x0 := bounds.Min.X - pad
		y0 := bounds.Min.Y - pad
		fw := (bounds.Max.X - bounds.Min.X) + pad*2
		fh := (bounds.Max.Y - bounds.Min.Y) + pad*2
		w.defs.WriteString(`" filterUnits="userSpaceOnUse" x="`)
		w.writeNum(&w.defs, x0)
		w.defs.WriteString(`" y="`)
		w.writeNum(&w.defs, y0)
		w.defs.WriteString(`" width="`)
		w.writeNum(&w.defs, fw)
		w.defs.WriteString(`" height="`)
		w.writeNum(&w.defs, fh)
		w.defs.WriteString(`">`)
		return
	}
	w.defs.WriteString(`" x="-40%" y="-40%" width="180%" height="180%">`)
}

// addOuterShadowOnlyFilterDef 在defs中注册独立纯外阴影滤镜供缩放外阴影use引用
// 入参: sh 外阴影效果参数, bounds 目标对象包围盒, strokePad 描边基础边距
// 返回: string 注册的filter元素ID，空输入返回空串
func (w *svgSceneWriter) addOuterShadowOnlyFilterDef(sh *SceneEffect, bounds gfxgo.Rect, strokePad float64) string {
	if sh == nil {
		return ""
	}
	id := w.allocID("f")
	w.writeSVGFilterOpenTag(id, &SceneEffects{OuterShadow: sh}, bounds, strokePad)
	w.defs.WriteString(`<feGaussianBlur in="SourceAlpha" stdDeviation="`)
	w.writeNum(&w.defs, math.Max(sh.Blur*0.5, 0))
	w.defs.WriteString(`" result="shBlur"/><feFlood flood-color="`)
	w.writeHexColor(&w.defs, sh.Color)
	w.defs.WriteString(`" flood-opacity="`)
	w.writeNum(&w.defs, float64(sh.Color.A))
	w.defs.WriteString(`" result="shCol"/><feComposite in="shCol" in2="shBlur" operator="in"/></filter>`)
	return id
}

// addEffectFilterDef 在defs中注册阴影、发光、真柔化边缘或模糊的SVG filter并返回其ID
// 入参: eff 视觉效果集合, bounds 目标对象包围盒, strokePad 描边基础边距
// 返回: string 注册的filter元素ID，无滤镜效果时返回空串
func (w *svgSceneWriter) addEffectFilterDef(eff *SceneEffects, bounds gfxgo.Rect, strokePad float64) string {
	if eff == nil || (eff.OuterShadow == nil && eff.Glow == nil && eff.SoftEdge == nil && eff.Blur == nil && eff.InnerShadow == nil) {
		return ""
	}
	id := w.allocID("f")
	w.writeSVGFilterOpenTag(id, eff, bounds, strokePad)
	curIn := "SourceGraphic"
	if eff.SoftEdge != nil && eff.SoftEdge.Radius > 0 {
		r := eff.SoftEdge.Radius * 0.5
		w.defs.WriteString(`<feMorphology in="SourceAlpha" operator="erode" radius="`)
		w.writeNum(&w.defs, r)
		w.defs.WriteString(`" result="seErode"/><feGaussianBlur in="seErode" stdDeviation="`)
		w.writeNum(&w.defs, r)
		w.defs.WriteString(`" result="seBlur"/><feComposite in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`" in2="seBlur" operator="in" result="soft"/>`)
		curIn = "soft"
	}
	if eff.Blur != nil && eff.Blur.Radius > 0 {
		w.defs.WriteString(`<feGaussianBlur in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`" stdDeviation="`)
		w.writeNum(&w.defs, eff.Blur.Radius*0.5)
		w.defs.WriteString(`" result="blur"/>`)
		curIn = "blur"
	}
	mergeNodes := make([]string, 0, 3)
	if sh := eff.OuterShadow; sh != nil {
		rad := sh.Dir * math.Pi / 180.0
		dx := sh.Dist * math.Cos(rad)
		dy := sh.Dist * math.Sin(rad)
		w.defs.WriteString(`<feGaussianBlur in="SourceAlpha" stdDeviation="`)
		w.writeNum(&w.defs, math.Max(sh.Blur*0.5, 0))
		w.defs.WriteString(`" result="shBlur"/><feOffset in="shBlur" dx="`)
		w.writeNum(&w.defs, dx)
		w.defs.WriteString(`" dy="`)
		w.writeNum(&w.defs, dy)
		w.defs.WriteString(`" result="shOff"/><feFlood flood-color="`)
		w.writeHexColor(&w.defs, sh.Color)
		w.defs.WriteString(`" flood-opacity="`)
		w.writeNum(&w.defs, float64(sh.Color.A))
		w.defs.WriteString(`" result="shCol"/><feComposite in="shCol" in2="shOff" operator="in" result="shOut"/>`)
		mergeNodes = append(mergeNodes, "shOut")
	}
	if gl := eff.Glow; gl != nil && gl.Radius > 0 {
		w.defs.WriteString(`<feGaussianBlur in="SourceAlpha" stdDeviation="`)
		w.writeNum(&w.defs, gl.Radius*0.5)
		w.defs.WriteString(`" result="glBlur"/><feFlood flood-color="`)
		w.writeHexColor(&w.defs, gl.Color)
		w.defs.WriteString(`" flood-opacity="`)
		w.writeNum(&w.defs, float64(gl.Color.A))
		w.defs.WriteString(`" result="glCol"/><feComposite in="glCol" in2="glBlur" operator="in" result="glOut"/>`)
		mergeNodes = append(mergeNodes, "glOut")
	}
	if is := eff.InnerShadow; is != nil {
		rad := is.Dir * math.Pi / 180.0
		dx := is.Dist * math.Cos(rad)
		dy := is.Dist * math.Sin(rad)
		w.defs.WriteString(`<feOffset in="SourceAlpha" dx="`)
		w.writeNum(&w.defs, dx)
		w.defs.WriteString(`" dy="`)
		w.writeNum(&w.defs, dy)
		w.defs.WriteString(`" result="isOff"/><feGaussianBlur in="isOff" stdDeviation="`)
		w.writeNum(&w.defs, math.Max(is.Blur*0.5, 0.5))
		w.defs.WriteString(`" result="isBlur"/><feComposite in="SourceAlpha" in2="isBlur" operator="out" result="isMask"/><feFlood flood-color="`)
		w.writeHexColor(&w.defs, is.Color)
		w.defs.WriteString(`" flood-opacity="`)
		w.writeNum(&w.defs, float64(is.Color.A))
		w.defs.WriteString(`" result="isCol"/><feComposite in="isCol" in2="isMask" operator="in" result="isOut"/>`)
		mergeNodes = append(mergeNodes, curIn, "isOut")
	} else {
		mergeNodes = append(mergeNodes, curIn)
	}
	w.defs.WriteString(`<feMerge>`)
	for _, node := range mergeNodes {
		w.defs.WriteString(`<feMergeNode in="`)
		w.defs.WriteString(node)
		w.defs.WriteString(`"/>`)
	}
	w.defs.WriteString(`</feMerge></filter>`)
	return id
}

// writeWithSVGEffects 为带Reflection倒影或缩放OuterShadow的对象在defs定义可复用本体并导出阴影、本体与渐变遮罩倒影
// 入参: eff 视觉效果集合, localMat 对象局部变换矩阵, worldBounds 世界空间包围盒, strokePad 描边基础边距, emitBody 输出本体SVG标记的闭包
func (w *svgSceneWriter) writeWithSVGEffects(eff *SceneEffects, localMat gfxgo.Matrix, worldBounds gfxgo.Rect, strokePad float64, emitBody func()) {
	if eff == nil {
		emitBody()
		return
	}
	savedBody := w.body
	w.body = bytes.Buffer{}
	emitBody()
	objMarkup := w.body.Bytes()
	w.body = savedBody
	if len(objMarkup) == 0 {
		return
	}
	objID := w.allocID("o")
	w.defs.WriteString(`<g id="`)
	w.defs.WriteString(objID)
	w.defs.WriteString(`">`)
	w.defs.Write(objMarkup)
	w.defs.WriteString(`</g>`)
	scaledShadow := hasScaledOuterShadow(eff)
	if scaledShadow {
		sh := eff.OuterShadow
		shFID := w.addOuterShadowOnlyFilterDef(sh, worldBounds, strokePad)
		shMat, _ := computeShadowTransformMatrix(sh, worldBounds, localMat, matrixScale(localMat))
		w.body.WriteString(`<use href="#`)
		w.body.WriteString(objID)
		w.body.WriteByte('"')
		w.writeMatrixAttr(&w.body, shMat)
		if shFID != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(shFID)
			w.body.WriteString(`)"`)
		}
		w.body.WriteString(`/>`)
	}
	remEff := stripOuterShadowAndReflection(eff, scaledShadow)
	bodyFID := w.addEffectFilterDef(remEff, worldBounds, strokePad)
	w.body.WriteString(`<use href="#`)
	w.body.WriteString(objID)
	w.body.WriteByte('"')
	if bodyFID != "" {
		w.body.WriteString(` filter="url(#`)
		w.body.WriteString(bodyFID)
		w.body.WriteString(`)"`)
	}
	w.body.WriteString(`/>`)
	if rf := eff.Reflection; rf != nil && !worldBounds.Empty() {
		distScale := matrixScale(localMat)
		reflMat, reflBounds := computeReflectionTransformMatrix(rf, worldBounds, distScale)
		if !reflBounds.Empty() {
			p0, p1, stPos, endPos := computeReflectionGradientLine(reflBounds, rf)
			rgID := w.allocID("rg")
			w.defs.WriteString(`<linearGradient id="`)
			w.defs.WriteString(rgID)
			w.defs.WriteString(`" gradientUnits="userSpaceOnUse" x1="`)
			w.writeNum(&w.defs, p0.X)
			w.defs.WriteString(`" y1="`)
			w.writeNum(&w.defs, p0.Y)
			w.defs.WriteString(`" x2="`)
			w.writeNum(&w.defs, p1.X)
			w.defs.WriteString(`" y2="`)
			w.writeNum(&w.defs, p1.Y)
			w.defs.WriteString(`">`)
			if stPos > 1e-4 {
				w.defs.WriteString(`<stop offset="0%" stop-color="#ffffff" stop-opacity="`)
				w.writeNum(&w.defs, clamp01(rf.StartAlpha))
				w.defs.WriteString(`"/>`)
			}
			w.defs.WriteString(`<stop offset="`)
			w.writeNum(&w.defs, stPos*100.0)
			w.defs.WriteString(`%" stop-color="#ffffff" stop-opacity="`)
			w.writeNum(&w.defs, clamp01(rf.StartAlpha))
			w.defs.WriteString(`"/><stop offset="`)
			w.writeNum(&w.defs, endPos*100.0)
			w.defs.WriteString(`%" stop-color="#ffffff" stop-opacity="`)
			w.writeNum(&w.defs, clamp01(rf.EndAlpha))
			w.defs.WriteString(`"/>`)
			if endPos < 1-1e-4 {
				w.defs.WriteString(`<stop offset="100%" stop-color="#ffffff" stop-opacity="`)
				w.writeNum(&w.defs, clamp01(rf.EndAlpha))
				w.defs.WriteString(`"/>`)
			}
			w.defs.WriteString(`</linearGradient>`)
			rmID := w.allocID("rm")
			w.defs.WriteString(`<mask id="`)
			w.defs.WriteString(rmID)
			w.defs.WriteString(`" maskUnits="userSpaceOnUse" x="`)
			w.writeNum(&w.defs, reflBounds.Min.X-2)
			w.defs.WriteString(`" y="`)
			w.writeNum(&w.defs, reflBounds.Min.Y-2)
			w.defs.WriteString(`" width="`)
			w.writeNum(&w.defs, reflBounds.Width()+4)
			w.defs.WriteString(`" height="`)
			w.writeNum(&w.defs, reflBounds.Height()+4)
			w.defs.WriteString(`"><rect x="`)
			w.writeNum(&w.defs, reflBounds.Min.X-2)
			w.defs.WriteString(`" y="`)
			w.writeNum(&w.defs, reflBounds.Min.Y-2)
			w.defs.WriteString(`" width="`)
			w.writeNum(&w.defs, reflBounds.Width()+4)
			w.defs.WriteString(`" height="`)
			w.writeNum(&w.defs, reflBounds.Height()+4)
			w.defs.WriteString(`" fill="url(#`)
			w.defs.WriteString(rgID)
			w.defs.WriteString(`)"/></mask>`)
			rblID := ""
			if rf.Blur > 0 {
				rblID = w.allocID("rf")
				w.defs.WriteString(`<filter id="`)
				w.defs.WriteString(rblID)
				w.defs.WriteString(`" x="-40%" y="-40%" width="180%" height="180%"><feGaussianBlur in="SourceGraphic" stdDeviation="`)
				w.writeNum(&w.defs, rf.Blur*0.5)
				w.defs.WriteString(`"/></filter>`)
			}
			w.body.WriteString(`<g mask="url(#`)
			w.body.WriteString(rmID)
			w.body.WriteString(`)"`)
			if rblID != "" {
				w.body.WriteString(` filter="url(#`)
				w.body.WriteString(rblID)
				w.body.WriteString(`)"`)
			}
			w.body.WriteString(`><g`)
			w.writeMatrixAttr(&w.body, reflMat)
			w.body.WriteString(`><use href="#`)
			w.body.WriteString(objID)
			w.body.WriteString(`"/></g></g>`)
		}
	}
}

// resolveSVGPaint 将ScenePaint（含纯色、线性、径向、扫描、路径渐变、图案与图片）转换为SVG颜色或url(#id)引用
// 入参: p 场景画刷配置
// 返回: string SVG fill/stroke属性值, float64 关联不透明度[0,1]
func (w *svgSceneWriter) resolveSVGPaint(p ScenePaint) (string, float64) {
	switch p.Kind {
	case ScenePaintSolid:
		return svgHexColor(p.Color), float64(p.Color.A)
	case ScenePaintLinear:
		if len(p.Stops) == 0 {
			return "none", 0
		}
		id := w.allocID("g")
		w.defs.WriteString(`<linearGradient id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" gradientUnits="userSpaceOnUse" x1="`)
		w.writeNum(&w.defs, p.Start.X)
		w.defs.WriteString(`" y1="`)
		w.writeNum(&w.defs, p.Start.Y)
		w.defs.WriteString(`" x2="`)
		w.writeNum(&w.defs, p.End.X)
		w.defs.WriteString(`" y2="`)
		w.writeNum(&w.defs, p.End.Y)
		w.defs.WriteByte('"')
		w.defs.WriteString(svgSpreadMethodAttr(p.Spread))
		w.defs.WriteByte('>')
		for _, s := range p.Stops {
			w.writeGradientStop(s)
		}
		w.defs.WriteString(`</linearGradient>`)
		return "url(#" + id + ")", 1
	case ScenePaintRadial:
		if len(p.Stops) == 0 {
			return "none", 0
		}
		id := w.allocID("g")
		r := p.Radius
		if r <= 0 {
			r = 1
		}
		w.defs.WriteString(`<radialGradient id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" gradientUnits="userSpaceOnUse" cx="`)
		w.writeNum(&w.defs, p.End.X)
		w.defs.WriteString(`" cy="`)
		w.writeNum(&w.defs, p.End.Y)
		w.defs.WriteString(`" fx="`)
		w.writeNum(&w.defs, p.Start.X)
		w.defs.WriteString(`" fy="`)
		w.writeNum(&w.defs, p.Start.Y)
		w.defs.WriteString(`" r="`)
		w.writeNum(&w.defs, r)
		w.defs.WriteByte('"')
		if p.StartRadius > 0 {
			w.defs.WriteString(` fr="`)
			w.writeNum(&w.defs, p.StartRadius)
			w.defs.WriteByte('"')
		}
		w.defs.WriteString(svgSpreadMethodAttr(p.Spread))
		w.defs.WriteByte('>')
		for _, s := range p.Stops {
			w.writeGradientStop(s)
		}
		w.defs.WriteString(`</radialGradient>`)
		return "url(#" + id + ")", 1
	case ScenePaintSweep:
		if len(p.Stops) == 0 {
			return "none", 0
		}
		if w.fallbackDPI > 0 && !w.opts.OmitImages {
			if ref, ok := w.rasterizePaintFallbackPattern(p); ok {
				return ref, 1
			}
		}
		id := w.allocID("g")
		r := 10.0
		if !p.Bounds.Empty() {
			r = math.Max(p.Bounds.Width(), p.Bounds.Height()) * 0.5
		}
		x1 := p.Start.X + math.Cos(p.StartAngle)*r
		y1 := p.Start.Y + math.Sin(p.StartAngle)*r
		x2 := p.Start.X + math.Cos(p.EndAngle)*r
		y2 := p.Start.Y + math.Sin(p.EndAngle)*r
		w.defs.WriteString(`<linearGradient id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" gradientUnits="userSpaceOnUse" x1="`)
		w.writeNum(&w.defs, x1)
		w.defs.WriteString(`" y1="`)
		w.writeNum(&w.defs, y1)
		w.defs.WriteString(`" x2="`)
		w.writeNum(&w.defs, x2)
		w.defs.WriteString(`" y2="`)
		w.writeNum(&w.defs, y2)
		w.defs.WriteByte('"')
		w.defs.WriteString(svgSpreadMethodAttr(p.Spread))
		w.defs.WriteByte('>')
		for _, s := range p.Stops {
			w.writeGradientStop(s)
		}
		w.defs.WriteString(`</linearGradient>`)
		return "url(#" + id + ")", 1
	case ScenePaintPathGradient:
		if len(p.Stops) == 0 {
			return "none", 0
		}
		if w.fallbackDPI > 0 && !w.opts.OmitImages {
			if ref, ok := w.rasterizePaintFallbackPattern(p); ok {
				return ref, 1
			}
		}
		b := p.Bounds
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, 100, 100)
		}
		fx := 0.5 * (p.FillToRect[0] + (1.0 - p.FillToRect[2]))
		fy := 0.5 * (p.FillToRect[1] + (1.0 - p.FillToRect[3]))
		if p.FillToRect == [4]float64{} {
			fx, fy = 0.5, 0.5
		}
		cx := b.Min.X + b.Width()*clamp01(fx)
		cy := b.Min.Y + b.Height()*clamp01(fy)
		center := gfxgo.Pt(cx, cy)
		r := math.Max(
			math.Max(center.Dist(b.Min), center.Dist(b.Max)),
			math.Max(center.Dist(gfxgo.Pt(b.Max.X, b.Min.Y)), center.Dist(gfxgo.Pt(b.Min.X, b.Max.Y))),
		)
		if r <= 1e-6 {
			r = 1
		}
		id := w.allocID("g")
		w.defs.WriteString(`<radialGradient id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" gradientUnits="userSpaceOnUse" cx="`)
		w.writeNum(&w.defs, cx)
		w.defs.WriteString(`" cy="`)
		w.writeNum(&w.defs, cy)
		w.defs.WriteString(`" r="`)
		w.writeNum(&w.defs, r)
		w.defs.WriteString(`">`)
		for _, s := range p.Stops {
			w.writeGradientStop(s)
		}
		w.defs.WriteString(`</radialGradient>`)
		return "url(#" + id + ")", 1
	case ScenePaintPattern:
		bits, ok := dmlPatternBits[p.Pattern]
		if !ok {
			bits = dmlPatternBits["pct50"]
		}
		id := w.allocID("p")
		w.defs.WriteString(`<pattern id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" patternUnits="userSpaceOnUse" width="8" height="8">`)
		if p.BgColor.A > 1e-4 {
			w.defs.WriteString(`<rect width="8" height="8" fill="`)
			w.writeHexColor(&w.defs, p.BgColor)
			w.defs.WriteByte('"')
			if p.BgColor.A < 1-1e-4 {
				w.defs.WriteString(` fill-opacity="`)
				w.writeNum(&w.defs, float64(p.BgColor.A))
				w.defs.WriteByte('"')
			}
			w.defs.WriteString(`/>`)
		}
		var d bytes.Buffer
		for y := 0; y < 8; y++ {
			mask := bits[y]
			for x := 0; x < 8; x++ {
				if (mask>>(7-uint(x)))&1 != 0 {
					d.WriteByte('M')
					d.WriteByte(byte('0' + x))
					d.WriteByte(' ')
					d.WriteByte(byte('0' + y))
					d.WriteString("h1v1h-1z")
				}
			}
		}
		if d.Len() > 0 && p.Color.A > 1e-4 {
			w.defs.WriteString(`<path d="`)
			w.defs.Write(d.Bytes())
			w.defs.WriteString(`" fill="`)
			w.writeHexColor(&w.defs, p.Color)
			w.defs.WriteByte('"')
			if p.Color.A < 1-1e-4 {
				w.defs.WriteString(` fill-opacity="`)
				w.writeNum(&w.defs, float64(p.Color.A))
				w.defs.WriteByte('"')
			}
			w.defs.WriteString(`/>`)
		}
		w.defs.WriteString(`</pattern>`)
		return "url(#" + id + ")", 1
	case ScenePaintImage:
		if w.opts.OmitImages || len(p.ImageData) == 0 {
			return "none", 0
		}
		b := p.Bounds
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, 64, 64)
		}
		if p.Tile {
			if rgbaTile := w.decodeImageToRGBA(p.ImageData, p.ImageFormat, b, p.ImageEffects); rgbaTile != nil {
				if p.TileFlip == "x" || p.TileFlip == "y" || p.TileFlip == "xy" {
					rgbaTile = buildFlippedTileRGBA(rgbaTile, p.TileFlip)
				}
				ox, oy, tw, th, _, _ := computeTilePatternBox(b, rgbaTile.Bounds().Dx(), rgbaTile.Bounds().Dy(), p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
				id := w.allocID("p")
				mark := w.defs.Len()
				w.defs.WriteString(`<pattern id="`)
				w.defs.WriteString(id)
				w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
				w.writeNum(&w.defs, ox)
				w.defs.WriteString(`" y="`)
				w.writeNum(&w.defs, oy)
				w.defs.WriteString(`" width="`)
				w.writeNum(&w.defs, tw)
				w.defs.WriteString(`" height="`)
				w.writeNum(&w.defs, th)
				w.defs.WriteString(`"><image width="`)
				w.writeNum(&w.defs, tw)
				w.defs.WriteString(`" height="`)
				w.writeNum(&w.defs, th)
				w.defs.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
				if err := w.writePNGDataBase64(&w.defs, rgbaTile); err != nil {
					w.defs.Truncate(mark)
					return "none", 0
				}
				w.defs.WriteString(`"/></pattern>`)
				return "url(#" + id + ")", 1
			}
		}
		rawBytes, rgbaImg, mime := w.prepareImagePayload(p.ImageData, p.ImageFormat, b, p.ImageEffects)
		if mime == "" {
			return "none", 0
		}
		drawRect, _ := computeImageCropRect(b, p.Crop)
		id := w.allocID("p")
		mark := w.defs.Len()
		w.defs.WriteString(`<pattern id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
		w.writeNum(&w.defs, b.Min.X)
		w.defs.WriteString(`" y="`)
		w.writeNum(&w.defs, b.Min.Y)
		w.defs.WriteString(`" width="`)
		w.writeNum(&w.defs, b.Width())
		w.defs.WriteString(`" height="`)
		w.writeNum(&w.defs, b.Height())
		w.defs.WriteString(`"><image x="`)
		w.writeNum(&w.defs, drawRect.Min.X-b.Min.X)
		w.defs.WriteString(`" y="`)
		w.writeNum(&w.defs, drawRect.Min.Y-b.Min.Y)
		w.defs.WriteString(`" width="`)
		w.writeNum(&w.defs, drawRect.Width())
		w.defs.WriteString(`" height="`)
		w.writeNum(&w.defs, drawRect.Height())
		w.defs.WriteString(`" preserveAspectRatio="none" href="data:`)
		w.defs.WriteString(mime)
		w.defs.WriteString(`;base64,`)
		if rgbaImg != nil {
			if err := w.writePNGDataBase64(&w.defs, rgbaImg); err != nil {
				w.defs.Truncate(mark)
				return "none", 0
			}
		} else {
			w.writeRawBase64(&w.defs, rawBytes)
		}
		w.defs.WriteString(`"/></pattern>`)
		return "url(#" + id + ")", 1
	default:
		return "none", 0
	}
}

// rasterizePaintFallbackPattern 按FallbackDPI将非原生SVG画刷光栅化并用gfxgo.PNGEncoder流式编码为内嵌PNG图案定义
// 入参: p 待回退光栅化的场景画刷
// 返回: string SVG图案引用url(#id), bool 是否成功光栅化并注册
func (w *svgSceneWriter) rasterizePaintFallbackPattern(p ScenePaint) (string, bool) {
	b := p.Bounds
	if b.Empty() {
		b = gfxgo.RectXYWH(0, 0, 100, 100)
	}
	scale := w.fallbackDPI / 72.0
	if scale <= 0 {
		return "", false
	}
	ctx := w.ctx
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		if w.ctxErr == nil {
			w.ctxErr = err
		}
		return "", false
	}
	pxW := max(1, int(math.Ceil(b.Width()*scale)))
	pxH := max(1, int(math.Ceil(b.Height()*scale)))
	var pb gfxgo.PathBuilder
	pb.AddRect(b)
	rec := gfxgo.NewRecorder()
	rec.Fill(pb.Build(), gfxgo.FillNonZero, scenePaintToGFX(ctx, p, nil))
	transform := gfxgo.Scale(float64(pxW)/b.Width(), float64(pxH)/b.Height()).Mul(gfxgo.Translate(-b.Min.X, -b.Min.Y))
	bg := gfxgo.Transparent
	rgba, err := gfxgo.RenderImage(ctx, rec.Finish(), pxW, pxH, gfxgo.RenderOptions{
		Transform:  transform,
		Background: &bg,
	})
	if err != nil {
		if ctx.Err() != nil {
			if w.ctxErr == nil {
				w.ctxErr = ctx.Err()
			}
			return "", false
		}
		if w.warning != nil {
			w.warning(Diagnostic{Stage: "svg", Code: "fallbackRasterFailed", Message: err.Error()})
		}
		return "", false
	}
	id := w.allocID("p")
	mark := w.defs.Len()
	w.defs.WriteString(`<pattern id="`)
	w.defs.WriteString(id)
	w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
	w.writeNum(&w.defs, b.Min.X)
	w.defs.WriteString(`" y="`)
	w.writeNum(&w.defs, b.Min.Y)
	w.defs.WriteString(`" width="`)
	w.writeNum(&w.defs, b.Width())
	w.defs.WriteString(`" height="`)
	w.writeNum(&w.defs, b.Height())
	w.defs.WriteString(`"><image width="`)
	w.writeNum(&w.defs, b.Width())
	w.defs.WriteString(`" height="`)
	w.writeNum(&w.defs, b.Height())
	w.defs.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
	if err := w.writePNGDataBase64(&w.defs, rgba); err != nil {
		w.defs.Truncate(mark)
		if ctx.Err() != nil {
			if w.ctxErr == nil {
				w.ctxErr = ctx.Err()
			}
			return "", false
		}
		if w.warning != nil {
			w.warning(Diagnostic{Stage: "svg", Code: "fallbackRasterFailed", Message: err.Error()})
		}
		return "", false
	}
	w.defs.WriteString(`"/></pattern>`)
	return "url(#" + id + ")", true
}

// decodeImageToRGBA 将位图或内嵌SVG解码为预乘RGBA像素图像并应用可选图像特效
// 入参: data 图像原始编码字节, format 图像格式标识, bounds 目标逻辑包围盒, eff 可选图像特效配置
// 返回: *image.RGBA 解码并施加特效后的预乘RGBA图像，失败返回nil
func (w *svgSceneWriter) decodeImageToRGBA(data []byte, format string, bounds gfxgo.Rect, eff *SceneImageEffects) *image.RGBA {
	fmtLow := strings.ToLower(strings.TrimSpace(format))
	if fmtLow == "" {
		fmtLow = baseimg.Detect(data)
	}
	if fmtLow == "svg" {
		scale := 2.0
		if w.fallbackDPI > 0 {
			scale = w.fallbackDPI / 72.0
		}
		rgba, err := rasterizeSVGToRGBA(w.ctx, data, bounds.Width(), bounds.Height(), scale, 1024, w.fonts)
		if err != nil || rgba == nil {
			if err != nil && w.warning != nil {
				w.warning(Diagnostic{Stage: "svg", Code: "imageDecodeFailed", Message: err.Error()})
			}
			return nil
		}
		if hasPixelImageEffects(eff) {
			return applyImageColorEffects(rgba, eff)
		}
		return rgba
	}
	bm, err := decodeBitmapDirect(w.ctx, data)
	if err != nil || bm == nil {
		if err != nil && w.warning != nil {
			w.warning(Diagnostic{Stage: "svg", Code: "imageDecodeFailed", Message: err.Error()})
		}
		return nil
	}
	rgba := bm.ensureRGBA()
	if hasPixelImageEffects(eff) {
		return applyImageColorEffects(rgba, eff)
	}
	return rgba
}

// prepareImagePayload 准备待流式嵌入SVG的原始编码字节或需流式PNG编码的RGBA图像及MIME类型（带特效SVG优先光栅合成再回退嵌入）
// 入参: data 图像原始编码字节, format 图像格式标识, bounds 目标逻辑包围盒, eff 可选图像色彩特效
// 返回: []byte 可直接base64输出的原始编码字节, *image.RGBA 需流式PNG编码的像素图像, string 对应的MIME类型（失败时返回空串）
func (w *svgSceneWriter) prepareImagePayload(data []byte, format string, bounds gfxgo.Rect, eff *SceneImageEffects) ([]byte, *image.RGBA, string) {
	fmtLow := strings.ToLower(strings.TrimSpace(format))
	if fmtLow == "" {
		fmtLow = baseimg.Detect(data)
	}
	if hasPixelImageEffects(eff) {
		if rgba := w.decodeImageToRGBA(data, fmtLow, bounds, eff); rgba != nil {
			return nil, rgba, "image/png"
		}
		if fmtLow == "svg" {
			return data, nil, "image/svg+xml"
		}
		return nil, nil, ""
	}
	mime := svgImageMIME(fmtLow)
	if mime != "" {
		return data, nil, mime
	}
	if rgba := w.decodeImageToRGBA(data, fmtLow, bounds, nil); rgba != nil {
		return nil, rgba, "image/png"
	}
	return nil, nil, ""
}

// writeGradientStop 向defs写入单个SVG渐变色标节点
// 入参: s 场景渐变色标
func (w *svgSceneWriter) writeGradientStop(s SceneGradientStop) {
	w.defs.WriteString(`<stop offset="`)
	w.writeNum(&w.defs, clamp01(s.Offset)*100.0)
	w.defs.WriteString(`%" stop-color="`)
	w.writeHexColor(&w.defs, s.Color)
	w.defs.WriteByte('"')
	if s.Color.A < 1-1e-4 {
		w.defs.WriteString(` stop-opacity="`)
		w.writeNum(&w.defs, float64(s.Color.A))
		w.defs.WriteByte('"')
	}
	w.defs.WriteString(`/>`)
}

// writeSVGStrokeAttrs 向path节点写入标准SVG描边属性
// 入参: st 场景描边规格, strokeAttr SVG stroke属性值, strokeOp 描边不透明度, width 实际描边线宽pt
func (w *svgSceneWriter) writeSVGStrokeAttrs(st *SceneStroke, strokeAttr string, strokeOp, width float64) {
	w.body.WriteString(` stroke="`)
	w.body.WriteString(strokeAttr)
	w.body.WriteString(`" stroke-width="`)
	w.writeNum(&w.body, width)
	w.body.WriteByte('"')
	if strokeOp < 1-1e-4 {
		w.body.WriteString(` stroke-opacity="`)
		w.writeNum(&w.body, strokeOp)
		w.body.WriteByte('"')
	}
	switch st.Cap {
	case gfxgo.CapRound:
		w.body.WriteString(` stroke-linecap="round"`)
	case gfxgo.CapSquare:
		w.body.WriteString(` stroke-linecap="square"`)
	}
	switch st.Join {
	case gfxgo.JoinRound:
		w.body.WriteString(` stroke-linejoin="round"`)
	case gfxgo.JoinBevel:
		w.body.WriteString(` stroke-linejoin="bevel"`)
	default:
		if st.MiterLimit > 0 && math.Abs(st.MiterLimit-4.0) > 1e-4 {
			w.body.WriteString(` stroke-miterlimit="`)
			w.writeNum(&w.body, st.MiterLimit)
			w.body.WriteByte('"')
		}
	}
	if len(st.Dash) > 0 {
		w.body.WriteString(` stroke-dasharray="`)
		for i, d := range st.Dash {
			if i > 0 {
				w.body.WriteByte(' ')
			}
			w.writeNum(&w.body, d)
		}
		w.body.WriteByte('"')
		if st.DashOffset != 0 {
			w.body.WriteString(` stroke-dashoffset="`)
			w.writeNum(&w.body, st.DashOffset)
			w.body.WriteByte('"')
		}
	}
}

// writePath 将单个ScenePath元素（含RotWithShape=false、复合线型、倒影、缩放阴影与零宽直线滤镜）序列化为SVG path节点
// 入参: p 矢量路径图元
func (w *svgSceneWriter) writePath(p *ScenePath) {
	if p == nil || p.Path.Empty() {
		return
	}
	hasFill := p.Fill.Kind != ScenePaintNone
	hasStroke := p.Stroke != nil && p.Stroke.Paint.Kind != ScenePaintNone && p.Stroke.Width > 0
	if !hasFill && !hasStroke {
		return
	}
	strokePad := 0.0
	if hasStroke {
		strokePad = p.Stroke.Width * 2.0
	}
	if hasActiveEffects(p.Effects) && (p.Effects.Reflection != nil || hasScaledOuterShadow(p.Effects)) {
		worldB := p.Path.Bounds()
		if !p.Matrix.IsZero() && !p.Matrix.IsIdentity() {
			worldB = p.Path.Transform(p.Matrix).Bounds()
		}
		cp := *p
		cp.Effects = nil
		w.writeWithSVGEffects(p.Effects, p.Matrix, worldB, strokePad, func() {
			w.writePath(&cp)
		})
		return
	}
	worldFill, worldPath, noRotFill := ScenePaint{}, gfxgo.Path{}, false
	if hasFill {
		worldFill, worldPath, noRotFill = paintNoRotateWithShape(p.Fill, p.Path, p.Matrix)
	}
	filterBounds := p.Path.Bounds()
	if noRotFill {
		filterBounds = worldPath.Bounds()
	}
	fid := w.addEffectFilterDef(p.Effects, filterBounds, strokePad)
	isCompound := hasStroke && (p.Stroke.Compound == "dbl" || p.Stroke.Compound == "tri" || p.Stroke.Compound == "thickThin" || p.Stroke.Compound == "thinThick")
	if noRotFill && !isCompound {
		w.body.WriteString(`<g`)
		if p.Opacity > 0 && p.Opacity < 1-1e-4 {
			w.body.WriteString(` opacity="`)
			w.writeNum(&w.body, p.Opacity)
			w.body.WriteByte('"')
		}
		if fid != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(fid)
			w.body.WriteString(`)"`)
		}
		w.body.WriteByte('>')
		fillAttr, fillOp := w.resolveSVGPaint(worldFill)
		w.body.WriteString(`<path d="`)
		w.writePathData(&w.body, worldPath)
		w.body.WriteString(`" fill="`)
		w.body.WriteString(fillAttr)
		w.body.WriteByte('"')
		if fillOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, fillOp)
			w.body.WriteByte('"')
		}
		if p.FillRule == gfxgo.FillEvenOdd {
			w.body.WriteString(` fill-rule="evenodd"`)
		}
		w.body.WriteString(`/>`)
		if hasStroke {
			strokeAttr, strokeOp := w.resolveSVGPaint(p.Stroke.Paint)
			w.body.WriteString(`<path d="`)
			w.writePathData(&w.body, p.Path)
			w.body.WriteString(`" fill="none"`)
			w.writeSVGStrokeAttrs(p.Stroke, strokeAttr, strokeOp, p.Stroke.Width)
			w.writeMatrixAttr(&w.body, p.Matrix)
			w.body.WriteString(`/>`)
		}
		w.body.WriteString(`</g>`)
		return
	}
	if isCompound {
		w.body.WriteString(`<g`)
		if p.Opacity > 0 && p.Opacity < 1-1e-4 {
			w.body.WriteString(` opacity="`)
			w.writeNum(&w.body, p.Opacity)
			w.body.WriteByte('"')
		}
		if fid != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(fid)
			w.body.WriteString(`)"`)
		}
		if !noRotFill {
			w.writeMatrixAttr(&w.body, p.Matrix)
		}
		w.body.WriteByte('>')
		if hasFill {
			fp, fpPath := p.Fill, p.Path
			if noRotFill {
				fp, fpPath = worldFill, worldPath
			}
			fillAttr, fillOp := w.resolveSVGPaint(fp)
			w.body.WriteString(`<path d="`)
			w.writePathData(&w.body, fpPath)
			w.body.WriteString(`" fill="`)
			w.body.WriteString(fillAttr)
			w.body.WriteByte('"')
			if fillOp < 1-1e-4 {
				w.body.WriteString(` fill-opacity="`)
				w.writeNum(&w.body, fillOp)
				w.body.WriteByte('"')
			}
			if p.FillRule == gfxgo.FillEvenOdd {
				w.body.WriteString(` fill-rule="evenodd"`)
			}
			w.body.WriteString(`/>`)
		}
		strokeAttr, strokeOp := w.resolveSVGPaint(p.Stroke.Paint)
		sw := p.Stroke.Width
		emitStroke := func(sp gfxgo.Path, width float64) {
			if sp.Empty() {
				return
			}
			w.body.WriteString(`<path d="`)
			w.writePathData(&w.body, sp)
			w.body.WriteString(`" fill="none"`)
			w.writeSVGStrokeAttrs(p.Stroke, strokeAttr, strokeOp, width)
			if noRotFill {
				w.writeMatrixAttr(&w.body, p.Matrix)
			}
			w.body.WriteString(`/>`)
		}
		switch p.Stroke.Compound {
		case "dbl":
			emitStroke(offsetPathNormal(p.Path, -sw/3.0), sw/3.0)
			emitStroke(offsetPathNormal(p.Path, sw/3.0), sw/3.0)
		case "tri":
			emitStroke(offsetPathNormal(p.Path, -sw*0.42), sw*0.16)
			emitStroke(p.Path, sw*0.36)
			emitStroke(offsetPathNormal(p.Path, sw*0.42), sw*0.16)
		case "thickThin":
			emitStroke(offsetPathNormal(p.Path, -sw*0.225), sw*0.55)
			emitStroke(offsetPathNormal(p.Path, sw*0.39), sw*0.22)
		case "thinThick":
			emitStroke(offsetPathNormal(p.Path, -sw*0.39), sw*0.22)
			emitStroke(offsetPathNormal(p.Path, sw*0.225), sw*0.55)
		}
		w.body.WriteString(`</g>`)
		return
	}
	fillAttr, fillOp := "none", 1.0
	if hasFill {
		fillAttr, fillOp = w.resolveSVGPaint(p.Fill)
	}
	strokeAttr, strokeOp := "none", 1.0
	if hasStroke {
		strokeAttr, strokeOp = w.resolveSVGPaint(p.Stroke.Paint)
	}
	w.body.WriteString(`<path d="`)
	w.writePathData(&w.body, p.Path)
	w.body.WriteString(`" fill="`)
	w.body.WriteString(fillAttr)
	w.body.WriteByte('"')
	if hasFill && fillOp < 1-1e-4 {
		w.body.WriteString(` fill-opacity="`)
		w.writeNum(&w.body, fillOp)
		w.body.WriteByte('"')
	}
	if hasFill && p.FillRule == gfxgo.FillEvenOdd {
		w.body.WriteString(` fill-rule="evenodd"`)
	}
	if hasStroke {
		w.writeSVGStrokeAttrs(p.Stroke, strokeAttr, strokeOp, p.Stroke.Width)
	}
	if p.Opacity > 0 && p.Opacity < 1-1e-4 {
		w.body.WriteString(` opacity="`)
		w.writeNum(&w.body, p.Opacity)
		w.body.WriteByte('"')
	}
	if fid != "" {
		w.body.WriteString(` filter="url(#`)
		w.body.WriteString(fid)
		w.body.WriteString(`)"`)
	}
	w.writeMatrixAttr(&w.body, p.Matrix)
	w.body.WriteString(`/>`)
}

// writeText 将单个SceneText元素（含渐变/图案字、描边字、彩色Emoji、多下划线、着重号、竖排与滤镜）序列化为SVG
// 入参: t 场景文本图元
func (w *svgSceneWriter) writeText(t *SceneText) {
	if t == nil {
		return
	}
	if hasActiveEffects(t.Effects) && (t.Effects.Reflection != nil || hasScaledOuterShadow(t.Effects)) {
		b := estimateTextBounds(t, w.fonts)
		m := t.Matrix
		if t.Vertical && isVerticalRotateMode(t.VerticalMode) {
			rm := verticalRotateMatrix(t)
			if m.IsZero() || m.IsIdentity() {
				m = rm
			} else {
				m = m.Mul(rm)
			}
		}
		worldB := transformRectBounds(b, m)
		cp := *t
		cp.Effects = nil
		w.writeWithSVGEffects(t.Effects, m, worldB, 0, func() {
			w.writeText(&cp)
		})
		return
	}
	href := sanitizeSVGLinkURI(t.LinkURI)
	if href != "" {
		w.body.WriteString(`<a href="`)
		w.writeEscaped(&w.body, href)
		w.body.WriteString(`">`)
	}
	fid := w.addEffectFilterDef(t.Effects, estimateTextBounds(t, w.fonts), 0)
	hasMatrix := !t.Matrix.IsZero() && !t.Matrix.IsIdentity()
	needGroup := hasMatrix || fid != ""
	if needGroup {
		w.body.WriteString(`<g`)
		if fid != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(fid)
			w.body.WriteString(`)"`)
		}
		w.writeMatrixAttr(&w.body, t.Matrix)
		w.body.WriteByte('>')
	}
	if t.Background != nil && t.Background.A > 0 && t.Width > 0 && t.Height > 0 {
		w.body.WriteString(`<rect x="`)
		w.writeNum(&w.body, t.X)
		w.body.WriteString(`" y="`)
		w.writeNum(&w.body, t.Y)
		w.body.WriteString(`" width="`)
		w.writeNum(&w.body, t.Width)
		w.body.WriteString(`" height="`)
		w.writeNum(&w.body, t.Height)
		w.body.WriteString(`" fill="`)
		w.writeHexColor(&w.body, *t.Background)
		w.body.WriteByte('"')
		if t.Background.A < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, float64(t.Background.A))
			w.body.WriteByte('"')
		}
		w.body.WriteString(`/>`)
	}
	size := t.FontSize
	if size <= 0 {
		size = 11
	}
	baseY := t.Baseline
	if baseY == 0 {
		if w.fonts != nil {
			asc, _, _ := w.fonts.lineMetricsWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size)
			baseY = t.Y + asc
		} else {
			baseY = t.Y + size*0.85
		}
	}
	hasColorGlyph := false
	for _, g := range t.Glyphs {
		if len(g.ColorLayers) > 0 || len(g.BitmapData) > 0 {
			hasColorGlyph = true
			break
		}
	}
	if w.opts.TextAsPath || hasColorGlyph || t.Emboss || t.Imprint || (t.Text == "" && len(t.Glyphs) > 0) {
		w.writeTextAsPaths(t, size, baseY)
	} else if t.Text != "" {
		fillAttr, fillOp := svgHexColor(t.Color), float64(t.Color.A)
		if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
			fillAttr, fillOp = w.resolveSVGPaint(*t.Fill)
		}
		uStyle := effectiveUnderlineStyle(t)
		hasCustomDecor := (uStyle != "" && uStyle != "single") || t.UnderlineColor != nil || t.DoubleStrike || (t.EmphasisMark != "" && t.EmphasisMark != "none") || (t.Vertical && (uStyle != "" || t.Strikeout))
		isVertRot := t.Vertical && isVerticalRotateMode(t.VerticalMode)
		if isVertRot {
			w.body.WriteString(`<g`)
			w.writeMatrixAttr(&w.body, verticalRotateMatrix(t))
			w.body.WriteByte('>')
		}
		w.body.WriteString(`<text x="`)
		w.writeNum(&w.body, t.X)
		w.body.WriteString(`" y="`)
		w.writeNum(&w.body, baseY)
		w.body.WriteString(`" font-size="`)
		w.writeNum(&w.body, size)
		w.body.WriteByte('"')
		if t.FontFamily != "" {
			w.body.WriteString(` font-family="`)
			w.writeEscaped(&w.body, svgFontFamilyValue(t.FontFamily, t.Text))
			w.body.WriteByte('"')
		}
		if t.Weight > 0 && t.Weight != 400 {
			w.body.WriteString(` font-weight="`)
			w.body.Write(strconv.AppendInt(w.numBuf[:0], int64(t.Weight), 10))
			w.body.WriteByte('"')
		} else if t.Bold {
			w.body.WriteString(` font-weight="bold"`)
		}
		if t.Italic {
			w.body.WriteString(` font-style="italic"`)
		}
		if t.Vertical && !isVertRot {
			switch t.VerticalMode {
			case "wordArtVert":
				w.body.WriteString(` writing-mode="vertical-lr" text-orientation="upright"`)
			case "wordArtVertRtl":
				w.body.WriteString(` writing-mode="vertical-rl" text-orientation="upright"`)
			case "mongolianVert":
				w.body.WriteString(` writing-mode="vertical-lr"`)
			default:
				w.body.WriteString(` writing-mode="vertical-rl"`)
			}
		}
		if t.CharSpacing != 0 {
			w.body.WriteString(` letter-spacing="`)
			w.writeNum(&w.body, t.CharSpacing)
			w.body.WriteByte('"')
		}
		if !hasCustomDecor {
			if t.Underline && t.Strikeout {
				w.body.WriteString(` text-decoration="underline line-through"`)
			} else if t.Underline {
				w.body.WriteString(` text-decoration="underline"`)
			} else if t.Strikeout {
				w.body.WriteString(` text-decoration="line-through"`)
			}
		}
		w.body.WriteString(` fill="`)
		w.body.WriteString(fillAttr)
		w.body.WriteByte('"')
		if fillOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, fillOp)
			w.body.WriteByte('"')
		}
		if t.Stroke != nil && t.Stroke.Paint.Kind != ScenePaintNone && t.Stroke.Width > 0 {
			stAttr, stOp := w.resolveSVGPaint(t.Stroke.Paint)
			w.writeSVGStrokeAttrs(t.Stroke, stAttr, stOp, t.Stroke.Width)
		}
		w.body.WriteString(` xml:space="preserve">`)
		w.writeEscaped(&w.body, t.Text)
		w.body.WriteString(`</text>`)
		if hasCustomDecor {
			tr := buildTextRenderDataWithDPI(t, w.fonts, w.fallbackDPI)
			if !tr.fillDecor.Empty() {
				w.body.WriteString(`<path d="`)
				w.writePathData(&w.body, tr.fillDecor)
				w.body.WriteString(`" fill="`)
				w.body.WriteString(fillAttr)
				w.body.WriteByte('"')
				if fillOp < 1-1e-4 {
					w.body.WriteString(` fill-opacity="`)
					w.writeNum(&w.body, fillOp)
					w.body.WriteByte('"')
				}
				w.body.WriteString(`/>`)
			}
			for _, sd := range tr.strokeDecors {
				w.writeTextStrokeDecor(sd)
			}
		}
		if isVertRot {
			w.body.WriteString(`</g>`)
		}
	}
	if needGroup {
		w.body.WriteString(`</g>`)
	}
	if href != "" {
		w.body.WriteString(`</a>`)
	}
}

// writeTextStrokeDecor 将单条文本描边装饰线写入SVG正文
// 入参: sd 文本描边装饰线描述
func (w *svgSceneWriter) writeTextStrokeDecor(sd textStrokeDecor) {
	if sd.path.Empty() {
		return
	}
	w.body.WriteString(`<path d="`)
	w.writePathData(&w.body, sd.path)
	w.body.WriteString(`" fill="none" stroke="`)
	w.writeHexColor(&w.body, sd.color)
	w.body.WriteString(`" stroke-width="`)
	w.writeNum(&w.body, sd.width)
	w.body.WriteByte('"')
	if sd.color.A < 1-1e-4 {
		w.body.WriteString(` stroke-opacity="`)
		w.writeNum(&w.body, float64(sd.color.A))
		w.body.WriteByte('"')
	}
	if len(sd.dash) > 0 {
		w.body.WriteString(` stroke-dasharray="`)
		for i, d := range sd.dash {
			if i > 0 {
				w.body.WriteByte(' ')
			}
			w.writeNum(&w.body, d)
		}
		w.body.WriteByte('"')
	}
	w.body.WriteString(`/>`)
}

// writeTextAsPaths 将文本所有单色字形、彩色字形图层、位图Emoji及装饰线展开为SVG矢量与内嵌图像
// 入参: t 场景文本图元, size 生效字号pt, _ 保留基线纵坐标参数
func (w *svgSceneWriter) writeTextAsPaths(t *SceneText, size, _ float64) {
	fillAttr, fillOp := svgHexColor(t.Color), float64(t.Color.A)
	if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		fillAttr, fillOp = w.resolveSVGPaint(*t.Fill)
	}
	rotWrap := t.Vertical && isVerticalRotateMode(t.VerticalMode)
	if rotWrap {
		w.body.WriteString(`<g`)
		w.writeMatrixAttr(&w.body, verticalRotateMatrix(t))
		w.body.WriteByte('>')
	}
	tr := buildTextRenderDataWithDPI(t, w.fonts, w.fallbackDPI)
	if !tr.glyphPath.Empty() {
		if t.Emboss || t.Imprint {
			off := math.Max(size*0.045, 0.45)
			tlCol, tlOp := "#FFFFFF", "0.78"
			brCol, brOp := "#404040", "0.65"
			if t.Imprint && !t.Emboss {
				tlCol, tlOp, brCol, brOp = brCol, brOp, tlCol, tlOp
			}
			w.body.WriteString(`<path d="`)
			w.writePathData(&w.body, tr.glyphPath.Transform(gfxgo.Translate(-off, -off)))
			w.body.WriteString(`" fill="`)
			w.body.WriteString(tlCol)
			w.body.WriteString(`" fill-opacity="`)
			w.body.WriteString(tlOp)
			w.body.WriteString(`"/><path d="`)
			w.writePathData(&w.body, tr.glyphPath.Transform(gfxgo.Translate(off, off)))
			w.body.WriteString(`" fill="`)
			w.body.WriteString(brCol)
			w.body.WriteString(`" fill-opacity="`)
			w.body.WriteString(brOp)
			w.body.WriteString(`"/>`)
		}
		w.body.WriteString(`<path d="`)
		w.writePathData(&w.body, tr.glyphPath)
		w.body.WriteString(`" fill="`)
		w.body.WriteString(fillAttr)
		w.body.WriteByte('"')
		if fillOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, fillOp)
			w.body.WriteByte('"')
		}
		if t.Stroke != nil && t.Stroke.Paint.Kind != ScenePaintNone && t.Stroke.Width > 0 {
			stAttr, stOp := w.resolveSVGPaint(t.Stroke.Paint)
			w.writeSVGStrokeAttrs(t.Stroke, stAttr, stOp, t.Stroke.Width)
		}
		w.body.WriteString(`/>`)
	}
	if !tr.synBoldPath.Empty() {
		w.body.WriteString(`<path d="`)
		w.writePathData(&w.body, tr.synBoldPath)
		w.body.WriteString(`" fill="none" stroke="`)
		w.body.WriteString(fillAttr)
		w.body.WriteString(`" stroke-width="`)
		w.writeNum(&w.body, size*syntheticBoldRatio)
		w.body.WriteString(`" stroke-linejoin="round"`)
		if fillOp < 1-1e-4 {
			w.body.WriteString(` stroke-opacity="`)
			w.writeNum(&w.body, fillOp)
			w.body.WriteByte('"')
		}
		w.body.WriteString(`/>`)
	}
	for _, cl := range tr.colorLayers {
		if cl.path.Empty() {
			continue
		}
		clips := 0
		if !cl.clipBoxPath.Empty() {
			cid := w.addClipDef(cl.clipBoxPath, gfxgo.FillNonZero)
			w.body.WriteString(`<g clip-path="url(#`)
			w.body.WriteString(cid)
			w.body.WriteString(`)">`)
			clips++
		}
		if !cl.clipGlyphPath.Empty() {
			cid := w.addClipDef(cl.clipGlyphPath, gfxgo.FillNonZero)
			w.body.WriteString(`<g clip-path="url(#`)
			w.body.WriteString(cid)
			w.body.WriteString(`)">`)
			clips++
		}
		lAttr, lOp := svgHexColor(cl.color), float64(cl.color.A)
		if cl.paint != nil {
			p := *cl.paint
			p.Bounds = cl.path.Bounds()
			lAttr, lOp = w.resolveSVGPaint(p)
		} else if cl.useForeground {
			lAttr, lOp = fillAttr, fillOp
			if cl.alpha > 0 && cl.alpha < 1-1e-4 {
				lOp *= cl.alpha
			}
		}
		w.body.WriteString(`<path d="`)
		w.writePathData(&w.body, cl.path)
		w.body.WriteString(`" fill="`)
		w.body.WriteString(lAttr)
		w.body.WriteByte('"')
		if lOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, lOp)
			w.body.WriteByte('"')
		}
		w.body.WriteString(`/>`)
		for clips > 0 {
			w.body.WriteString(`</g>`)
			clips--
		}
	}
	for _, bg := range tr.bitmapGlyphs {
		w.writeImage(&SceneImage{
			Data:    bg.data,
			Format:  bg.format,
			Bounds:  bg.bounds,
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		})
	}
	if !tr.fillDecor.Empty() {
		w.body.WriteString(`<path d="`)
		w.writePathData(&w.body, tr.fillDecor)
		w.body.WriteString(`" fill="`)
		w.body.WriteString(fillAttr)
		w.body.WriteByte('"')
		if fillOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, fillOp)
			w.body.WriteByte('"')
		}
		w.body.WriteString(`/>`)
	}
	for _, sd := range tr.strokeDecors {
		w.writeTextStrokeDecor(sd)
	}
	if rotWrap {
		w.body.WriteString(`</g>`)
	}
}

// writeImage 将位图按流式data URI嵌入或将EMF/WMF展开为SVG矢量元素（同步支持裁剪、平铺对齐、三维、倒影、特效与滤镜）
// 入参: img 场景图像图元
func (w *svgSceneWriter) writeImage(img *SceneImage) {
	if img == nil || (len(img.Data) == 0 && (img.bitmap == nil || img.bitmap.surf == nil)) || img.Bounds.Empty() {
		return
	}
	if hasActiveEffects(img.Effects) && (img.Effects.Reflection != nil || hasScaledOuterShadow(img.Effects)) {
		worldB := transformRectBounds(img.Bounds, img.Matrix)
		cp := *img
		cp.Effects = nil
		w.writeWithSVGEffects(img.Effects, img.Matrix, worldB, 0, func() {
			w.writeImage(&cp)
		})
		return
	}
	imgData := img.Data
	if len(imgData) == 0 && img.bitmap != nil && img.bitmap.surf != nil {
		if w.opts.OmitImages {
			return
		}
		imgData = img.bitmap.encodePNG(w.pngEnc)
		if len(imgData) == 0 {
			return
		}
	}
	format := strings.ToLower(strings.TrimSpace(img.Format))
	if format == "" {
		format = baseimg.Detect(imgData)
	}
	fid := w.addEffectFilterDef(img.Effects, img.Bounds, 0)
	if format == "emf" || format == "wmf" {
		drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
		if elems, ok := parseMetafileToSceneElements(img.Data, drawRect.Width(), drawRect.Height(), w.fonts); ok && len(elems) > 0 {
			if needClip {
				var pb gfxgo.PathBuilder
				pb.AddRect(img.Bounds)
				cp := pb.Build()
				if !img.Matrix.IsZero() && !img.Matrix.IsIdentity() {
					cp = cp.Transform(img.Matrix)
				}
				cid := w.addClipDef(cp, gfxgo.FillNonZero)
				w.body.WriteString(`<g clip-path="url(#`)
				w.body.WriteString(cid)
				w.body.WriteString(`)">`)
			}
			w.body.WriteString(`<g`)
			if img.Opacity > 0 && img.Opacity < 1-1e-4 {
				w.body.WriteString(` opacity="`)
				w.writeNum(&w.body, img.Opacity)
				w.body.WriteByte('"')
			}
			if fid != "" {
				w.body.WriteString(` filter="url(#`)
				w.body.WriteString(fid)
				w.body.WriteString(`)"`)
			}
			m := gfxgo.Translate(drawRect.Min.X, drawRect.Min.Y)
			if !img.Matrix.IsZero() && !img.Matrix.IsIdentity() {
				m = img.Matrix.Mul(m)
			}
			w.writeMatrixAttr(&w.body, m)
			w.body.WriteByte('>')
			if err := w.writeElements(w.ctx, elems); err != nil && w.ctxErr == nil {
				w.ctxErr = err
			}
			w.body.WriteString(`</g>`)
			if needClip {
				w.body.WriteString(`</g>`)
			}
		}
		return
	}
	if w.opts.OmitImages {
		return
	}
	sc3 := dmlScene3DFromPublic(img.Scene3D)
	sp3 := dmlShape3DFromPublic(img.Shape3D)
	var back3D, front3D []SceneElement
	if dmlHas3D(sp3) {
		back3D, front3D = dmlBuild3DExtrusionElements(rectToPath(img.Bounds), SolidScenePaint(gfxgo.RGBA8(110, 120, 135, 255)), sp3, sc3, img.Matrix, builtinDefaultTheme, nil, nil)
	}
	if len(back3D) > 0 {
		_ = w.writeElements(w.ctx, back3D)
	}
	quad3DMat, has3DProj := dmlProject3DQuadMatrix(img.Bounds, sc3, sp3.Z)
	if has3DProj && !quad3DMat.IsAffine() {
		projB := transformRectBounds(img.Bounds, quad3DMat)
		wPt, hPt := projB.Width(), projB.Height()
		if !projB.Empty() && !math.IsNaN(wPt) && !math.IsInf(wPt, 0) && !math.IsNaN(hPt) && !math.IsInf(hPt, 0) {
			scale := 2.0
			if w.fallbackDPI > 0 {
				scale = w.fallbackDPI / 72.0
			}
			maxDim := math.Max(wPt, hPt)
			if maxDim > 0 && maxDim*scale > 1024.0 {
				scale = 1024.0 / maxDim
			}
			dpi := 72.0 * scale
			if math.IsNaN(dpi) || math.IsInf(dpi, 0) || dpi <= 0 {
				dpi = 144.0
			}
			tmpScene := &PageScene{Width: wPt, Height: hPt, Background: gfxgo.Transparent}
			cp := *img
			cp.Matrix = gfxgo.Translate(-projB.Min.X, -projB.Min.Y)
			cp.Effects = nil
			if img.Shape3D != nil && img.Shape3D.Z != 0 {
				cp.Shape3D = &Drawing3DShape{Z: img.Shape3D.Z}
			} else {
				cp.Shape3D = nil
			}
			tmpScene.AddImage(&cp)
			if rgba3D, rerr := renderSceneToRGBACore(w.ctx, tmpScene, RenderOptions{DPI: dpi}, w.fonts, w.warning, newRenderImageCache()); rerr == nil && rgba3D != nil {
				bodyMark := w.body.Len()
				w.body.WriteString(`<image x="`)
				w.writeNum(&w.body, projB.Min.X)
				w.body.WriteString(`" y="`)
				w.writeNum(&w.body, projB.Min.Y)
				w.body.WriteString(`" width="`)
				w.writeNum(&w.body, projB.Width())
				w.body.WriteString(`" height="`)
				w.writeNum(&w.body, projB.Height())
				w.body.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
				if err := w.writePNGDataBase64(&w.body, rgba3D); err != nil {
					w.body.Truncate(bodyMark)
				} else {
					w.body.WriteByte('"')
					if fid != "" {
						w.body.WriteString(` filter="url(#`)
						w.body.WriteString(fid)
						w.body.WriteString(`)"`)
					}
					w.writeMatrixAttr(&w.body, img.Matrix)
					w.body.WriteString(`/>`)
					if len(front3D) > 0 {
						_ = w.writeElements(w.ctx, front3D)
					}
					return
				}
			}
		}
	}
	effMat := img.Matrix
	if has3DProj && quad3DMat.IsAffine() {
		if effMat.IsZero() || effMat.IsIdentity() {
			effMat = quad3DMat
		} else {
			effMat = effMat.Mul(quad3DMat)
		}
	}
	if img.ImageEffects != nil && img.ImageEffects.Tile {
		if tileRGBA := w.decodeImageToRGBA(imgData, format, img.Bounds, img.ImageEffects); tileRGBA != nil {
			if img.ImageEffects.TileFlip == "x" || img.ImageEffects.TileFlip == "y" || img.ImageEffects.TileFlip == "xy" {
				tileRGBA = buildFlippedTileRGBA(tileRGBA, img.ImageEffects.TileFlip)
			}
			ox, oy, tw, th, _, _ := computeTilePatternBox(img.Bounds, tileRGBA.Bounds().Dx(), tileRGBA.Bounds().Dy(), img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
			pid := w.allocID("p")
			mark := w.defs.Len()
			w.defs.WriteString(`<pattern id="`)
			w.defs.WriteString(pid)
			w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
			w.writeNum(&w.defs, ox)
			w.defs.WriteString(`" y="`)
			w.writeNum(&w.defs, oy)
			w.defs.WriteString(`" width="`)
			w.writeNum(&w.defs, tw)
			w.defs.WriteString(`" height="`)
			w.writeNum(&w.defs, th)
			w.defs.WriteString(`"><image width="`)
			w.writeNum(&w.defs, tw)
			w.defs.WriteString(`" height="`)
			w.writeNum(&w.defs, th)
			w.defs.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
			if w.writePNGDataBase64(&w.defs, tileRGBA) == nil {
				w.defs.WriteString(`"/></pattern>`)
				w.body.WriteString(`<rect x="`)
				w.writeNum(&w.body, img.Bounds.Min.X)
				w.body.WriteString(`" y="`)
				w.writeNum(&w.body, img.Bounds.Min.Y)
				w.body.WriteString(`" width="`)
				w.writeNum(&w.body, img.Bounds.Width())
				w.body.WriteString(`" height="`)
				w.writeNum(&w.body, img.Bounds.Height())
				w.body.WriteString(`" fill="url(#`)
				w.body.WriteString(pid)
				w.body.WriteString(`)"`)
				if img.Opacity > 0 && img.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.writeNum(&w.body, img.Opacity)
					w.body.WriteByte('"')
				}
				if fid != "" {
					w.body.WriteString(` filter="url(#`)
					w.body.WriteString(fid)
					w.body.WriteString(`)"`)
				}
				w.writeMatrixAttr(&w.body, effMat)
				w.body.WriteString(`/>`)
				if len(front3D) > 0 {
					_ = w.writeElements(w.ctx, front3D)
				}
				return
			}
			w.defs.Truncate(mark)
		}
	}
	rawBytes, rgbaImg, mime := w.prepareImagePayload(imgData, format, img.Bounds, img.ImageEffects)
	if mime == "" {
		return
	}
	drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
	bodyMark := w.body.Len()
	if needClip {
		var pb gfxgo.PathBuilder
		pb.AddRect(img.Bounds)
		cp := pb.Build()
		if !effMat.IsZero() && !effMat.IsIdentity() {
			cp = cp.Transform(effMat)
		}
		cid := w.addClipDef(cp, gfxgo.FillNonZero)
		w.body.WriteString(`<g clip-path="url(#`)
		w.body.WriteString(cid)
		w.body.WriteString(`)">`)
	}
	w.body.WriteString(`<image x="`)
	w.writeNum(&w.body, drawRect.Min.X)
	w.body.WriteString(`" y="`)
	w.writeNum(&w.body, drawRect.Min.Y)
	w.body.WriteString(`" width="`)
	w.writeNum(&w.body, drawRect.Width())
	w.body.WriteString(`" height="`)
	w.writeNum(&w.body, drawRect.Height())
	w.body.WriteString(`" preserveAspectRatio="none" href="data:`)
	w.body.WriteString(mime)
	w.body.WriteString(`;base64,`)
	if rgbaImg != nil {
		if err := w.writePNGDataBase64(&w.body, rgbaImg); err != nil {
			w.body.Truncate(bodyMark)
			return
		}
	} else {
		w.writeRawBase64(&w.body, rawBytes)
	}
	w.body.WriteByte('"')
	if img.Opacity > 0 && img.Opacity < 1-1e-4 {
		w.body.WriteString(` opacity="`)
		w.writeNum(&w.body, img.Opacity)
		w.body.WriteByte('"')
	}
	if fid != "" {
		w.body.WriteString(` filter="url(#`)
		w.body.WriteString(fid)
		w.body.WriteString(`)"`)
	}
	w.writeMatrixAttr(&w.body, effMat)
	w.body.WriteString(`/>`)
	if needClip {
		w.body.WriteString(`</g>`)
	}
	if len(front3D) > 0 {
		_ = w.writeElements(w.ctx, front3D)
	}
}
