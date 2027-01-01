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
	"errors"
	"fmt"
	"image"
	"image/draw"
	"image/png"
	"io"
	"math"
	"math/bits"
	"os"
	"runtime"
	"slices"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"unicode"
	"unicode/utf8"
	"unsafe"

	"github.com/xiaoqidun/gfxgo"
	"github.com/xiaoqidun/gfxgo/svg"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// 默认光栅DPI、SVG浮点精度、JPEG压缩质量、图像特效并行阈值与渲染图像缓存预算常量
const (
	defaultRenderDPI              = 96.0
	defaultSVGPrecision           = 3
	defaultJPEGQuality            = 90
	syntheticItalicSkew           = 0.22
	syntheticBoldRatio            = 0.032
	imageEffectParallelMinPixels  = 32768
	renderImageCacheMaxBytes      = 128 << 20
	renderImageCacheMaxBitmaps    = 512
	renderImageCacheMaxPatterns   = 256
	renderImageCacheMaxSVGs       = 128
	renderImageCacheMaxFaces      = 128
	maxSceneGroupRecursionDepth   = 256
	maxEffectGroupRecursionDepth  = 8
	svgFallbackDefaultMaxDim      = 4096.0
	svgFallbackMaxDim             = 16384.0
	svgFallbackMaxPixels          = 20 << 20
	maxWaveUnderlineSegments      = 4096
	rendererCompiledSceneCacheCap = 4
	renderMaxDecodePixels         = uint64(1) << (25 + (^uint(0)>>63)*3)
	renderMaxDecodeAllocBytes     = uint64(1) << (27 + (^uint(0)>>63)*3)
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
	"horz":       {0x00, 0x00, 0x00, 0xFF, 0x00, 0x00, 0x00, 0x00},
	"ltHorz":     {0xFF, 0x00, 0x00, 0x00, 0xFF, 0x00, 0x00, 0x00},
	"dkHorz":     {0xFF, 0xFF, 0x00, 0x00, 0xFF, 0xFF, 0x00, 0x00},
	"narHorz":    {0xFF, 0x00, 0xFF, 0x00, 0xFF, 0x00, 0xFF, 0x00},
	"dashHorz":   {0xF0, 0x00, 0x00, 0x00, 0x0F, 0x00, 0x00, 0x00},
	"vert":       {0x10, 0x10, 0x10, 0x10, 0x10, 0x10, 0x10, 0x10},
	"ltVert":     {0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88},
	"dkVert":     {0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC},
	"narVert":    {0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0xAA},
	"dashVert":   {0x80, 0x80, 0x80, 0x80, 0x08, 0x08, 0x08, 0x08},
	"dnDiag":     {0x80, 0x40, 0x20, 0x10, 0x08, 0x04, 0x02, 0x01},
	"ltDnDiag":   {0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11},
	"dkDnDiag":   {0xCC, 0x66, 0x33, 0x99, 0xCC, 0x66, 0x33, 0x99},
	"wdDnDiag":   {0xE0, 0x70, 0x38, 0x1C, 0x0E, 0x07, 0x83, 0xC1},
	"dashDnDiag": {0x80, 0x40, 0x20, 0x10, 0x00, 0x00, 0x00, 0x00},
	"upDiag":     {0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80},
	"ltUpDiag":   {0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88},
	"dkUpDiag":   {0x33, 0x66, 0xCC, 0x99, 0x33, 0x66, 0xCC, 0x99},
	"wdUpDiag":   {0x07, 0x0E, 0x1C, 0x38, 0x70, 0xE0, 0xC1, 0x83},
	"dashUpDiag": {0x00, 0x00, 0x00, 0x00, 0x10, 0x20, 0x40, 0x80},
	"cross":      {0x00, 0x10, 0x10, 0x7C, 0x10, 0x10, 0x00, 0x00},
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

// dmlPatternBitsLower 保存DrawingML预置图案名小写映射索引以支持忽略大小写快速查询
var dmlPatternBitsLower = func() map[string][8]uint8 {
	m := make(map[string][8]uint8, len(dmlPatternBits))
	for k, v := range dmlPatternBits {
		m[strings.ToLower(k)] = v
	}
	return m
}()

// errRenderCacheFlightPanicked 表示渲染缓存singleFlight执行者发生panic导致本次并发加载中止
var errRenderCacheFlightPanicked = errors.New("render cache flight panicked")

// renderInvAlpha255LUT 预计算0..255预乘Alpha倒数表以消除逐像素反预乘浮点除法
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

// RenderOptions 配置OOXML页面光栅化渲染参数，Region为可选输出像素坐标系局部视口矩形（单位像素，原点左上角），PNGCompressionLevel为可选PNG压缩级别（0默认采用5，支持1..9及gfxgo.PNGNoCompression），JPEGQuality为可选默认JPEG压缩质量（1..100），CacheMaxBytes为可选图像缓存字节预算上限（<=0采用默认128MB），FontCache为可选跨文档共享字体缓存
type RenderOptions struct {
	DPI                 float64
	Scale               float64
	Region              *image.Rectangle
	Background          *gfxgo.Color
	Workers             int
	PNGCompressionLevel int
	JPEGQuality         int
	CacheMaxBytes       int64
	Limits              *gfxgo.Limits
	Fonts               *FontOptions
	FontCache           *FontCache
	Warning             WarningFunc
	SceneOutlineMode    SceneOutlineMode
}

// SignatureLineSpec 描述跨格式通用可见签名行渲染参数（外框、签名基线、建议签署人/职位与可选手写签名图像）
type SignatureLineSpec struct {
	Bounds               gfxgo.Rect
	Signer               string
	Title                string
	Email                string
	Instructions         string
	Date                 string
	Signed               bool
	SignatureImage       []byte
	SignatureImageFormat string
	Matrix               gfxgo.Matrix
}

// SVGOptions 配置OOXML页面矢量SVG导出参数，零值默认嵌入图像，Precision为nil时采用默认3位小数，指向0时输出整数坐标，Limits为nil采用默认光栅回退与解码安全保护（负值字段表示不限）
type SVGOptions struct {
	TextAsPath  bool
	OmitImages  bool
	Precision   *int
	Background  *gfxgo.Color
	FallbackDPI float64
	Limits      *gfxgo.Limits
	Fonts       *FontOptions
	FontCache   *FontCache
	Warning     WarningFunc
}

// Renderer 提供复用文档阅读器或内存页面场景、字体目录与图像解码缓存的高性能多页渲染器
// 实例需单Goroutine顺序使用，多核并行渲染请调用Fork克隆共享缓存的工作视图
type Renderer struct {
	reader         *Reader
	scenes         []*PageScene
	opts           RenderOptions
	fonts          *fontCatalog
	imgCache       *renderImageCache
	sceneCache     *compiledSceneLRU
	flowCache      *htmlFlowSnapshotCache
	pngEncoder     *gfxgo.PNGEncoder
	sharedPNGEnc   *rendererPNGEncoderBox
	sceneFontBlobs map[sceneBlobRef][]byte
	mu             sync.Mutex
	closed         bool
}

// rendererPNGEncoderBox 为父子Fork渲染器提供按需懒初始化且并发安全的共享PNG编码器容器
type rendererPNGEncoderBox struct {
	enc atomic.Pointer[gfxgo.PNGEncoder]
}

// compiledSceneKey 唯一标识Region瓦片渲染复用的已编译gfxgo.Scene缓存键
type compiledSceneKey struct {
	pageIndex         int
	scaleBits         uint64
	fontCatalogID     uint64
	hasLimits         bool
	maxPixels         int64
	maxMemoryBytes    int64
	maxEdges          int64
	maxLayers         int
	containerMaxDepth int
}

// compiledSceneEntry 保存单条已编译的不可变gfxgo.Scene缓存节点
type compiledSceneEntry struct {
	key   compiledSceneKey
	scene *gfxgo.Scene
}

// compiledSceneLRU 维护面向Region瓦片渲染的有界(4槽)编译后gfxgo.Scene最近最少使用缓存
type compiledSceneLRU struct {
	mu      sync.Mutex
	cap     int
	gen     uint64
	entries []compiledSceneEntry
}

// sceneStrokeArrow 保存开放路径描边自动展开后的单个箭头几何与描边标志
type sceneStrokeArrow struct {
	path       gfxgo.Path
	strokeOnly bool
}

// cachedBitmap 保存已解码的位图零拷贝gfxgo表面、按需延迟转换的RGBA视图与原始格式信息
type cachedBitmap struct {
	surf     *gfxgo.Surface
	rgba     *image.RGBA
	rgbaOnce sync.Once
	format   string
	bytes    int64
	cache    *renderImageCache
	node     *bitmapCacheNode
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

// bitmapFlightKey 唯一标识位图内容摘要与生效渲染限额组合以隔离并发singleFlight解码
type bitmapFlightKey struct {
	sum            [32]byte
	maxPixels      int64
	maxMemoryBytes int64
}

// svgCacheKey 唯一标识SVG内容摘要、字体目录标识与生效解码限额组合
type svgCacheKey struct {
	sum            [32]byte
	fontCatalogID  uint64
	maxPixels      int64
	maxMemoryBytes int64
	maxEdges       int64
	maxLayers      int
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

// bitmapFlightCall 协调并发同键位图或特效位图解码的singleFlight引用计数与取消等待状态
type bitmapFlightCall struct {
	done    chan struct{}
	cancel  context.CancelFunc
	waiters int
	bm      *cachedBitmap
	err     error
}

// svgFlightCall 协调并发同键SVG解析的singleFlight引用计数与取消等待状态
type svgFlightCall struct {
	done    chan struct{}
	cancel  context.CancelFunc
	waiters int
	doc     *cachedSVGDoc
	err     error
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
	inflightBitmaps map[bitmapFlightKey]*bitmapFlightCall
	inflightEffects map[effectBitmapKey]*bitmapFlightCall
	patterns        map[patternCacheKey]*gfxgo.Surface
	svgs            map[svgCacheKey]*cachedSVGDoc
	inflightSVGs    map[svgCacheKey]*svgFlightCall
	faceMu          sync.RWMutex
	facesByHash     map[fontBlobKey]*basefont.Face
}

// fontSliceKey 标识单次渲染周期内零哈希快径的字体原始字节切片视图键
type fontSliceKey struct {
	ptr   *byte
	size  int
	index int
}

// glyphFaceResolver 维护单次文本或场景渲染中的字体切片指针快径与内容哈希解析缓存
type glyphFaceResolver struct {
	fonts         *fontCatalog
	imgCache      *renderImageCache
	lastSliceKey  fontSliceKey
	lastSliceFace *basefont.Face
	hasLastSlice  bool
	sliceCache    map[fontSliceKey]*basefont.Face
	lastKey       fontBlobKey
	lastFace      *basefont.Face
	hasLast       bool
	localHash     map[fontBlobKey]*basefont.Face
}

// renderContext 封装页面场景编译期间的取消上下文、字体目录、缓存、诊断回调、资源上限、错误、DPI缩放倍率、累计变换矩阵、视口范围与组递归深度
type renderContext struct {
	ctx            context.Context
	fonts          *fontCatalog
	imgCache       *renderImageCache
	gfr            *glyphFaceResolver
	warning        WarningFunc
	limits         *gfxgo.Limits
	err            error
	scale          float64
	ctm            gfxgo.Matrix
	viewport       gfxgo.Rect
	hasViewport    bool
	depth          int
	maxDepth       int
	effectDepth    int
	maxEffectDepth int
	disableEffects bool
}

// textStrokeDecor 描述文本单条描边类装饰线（虚线/波浪下划线等）
type textStrokeDecor struct {
	path  gfxgo.Path
	width float64
	dash  []float64
	color gfxgo.Color
}

// textColorLayer 描述COLR v0/v1彩色字形已变换到页面空间的单个填色路径层或离屏复合分组控制指令
type textColorLayer struct {
	glyphIdx      int
	path          gfxgo.Path
	color         gfxgo.Color
	useForeground bool
	alpha         float64
	paint         *ScenePaint
	clipBoxPath   gfxgo.Path
	clipGlyphPath gfxgo.Path
	compositeMode ColorGlyphCompositeMode
	hasComposite  bool
	layerOp       ColorGlyphLayerOp
}

// textBitmapGlyph 描述CBDT/sbix/SVG彩色Emoji在页面空间的绘制方框与原始载荷
type textBitmapGlyph struct {
	bounds gfxgo.Rect
	data   []byte
	format string
}

// textBuildResult 汇总SceneText展开后的字形片段、单色轮廓、彩色图层、位图字形、装饰线与总边界框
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

// svgSharedResourcePool 保存单文件多页HTML导出期间跨页去重的并发安全公共SVG定义区与图像编号表
type svgSharedResourcePool struct {
	mu     sync.Mutex
	defs   bytes.Buffer
	images map[[32]byte]string
	nextID int
}

// svgEmittedLink 记录已由文本或选字层输出的SVG超链接地址与页空间包围盒以防重复热区
type svgEmittedLink struct {
	href   string
	bounds gfxgo.Rect
}

// svgFontFamKey 唯一标识SVG字体回退栈缓存的字族名与CJK包含状态
type svgFontFamKey struct {
	family string
	hasCJK bool
}

// svgFaceColorKey 唯一标识主字体彩色表检测缓存键
type svgFaceColorKey struct {
	family string
	weight int
	bold   bool
	italic bool
}

// svgGlyphColorKey 唯一标识按字体面与字形编号缓存的单字形彩色载荷检测键
type svgGlyphColorKey struct {
	face *basefont.Face
	gid  uint16
}

// svgSceneWriter 维护单页矢量SVG序列化过程中的上下文、定义区、元素正文、共享图像缓存、诊断回调、去重编号、视口裁剪与组递归深度状态
type svgSceneWriter struct {
	ctx              context.Context
	ctxErr           error
	prec             int
	opts             SVGOptions
	fonts            *fontCatalog
	imgCache         *renderImageCache
	gfr              *glyphFaceResolver
	pngEnc           *gfxgo.PNGEncoder
	fallbackDPI      float64
	warning          WarningFunc
	defs             bytes.Buffer
	body             bytes.Buffer
	nextID           int
	numBuf           [64]byte
	recursionDepth   int
	maxDepth         int
	effectDepth      int
	maxEffectDepth   int
	ctm              gfxgo.Matrix
	viewport         gfxgo.Rect
	hasViewport      bool
	idPrefix         string
	sharedPool       *svgSharedResourcePool
	emitAnchors      bool
	skipTextLinks    bool
	htmlTargetBlank  bool
	emittedLinks     []svgEmittedLink
	depthWarned      bool
	lastDecodeWarned bool
	fontFamCache     map[svgFontFamKey]string
	faceColorCache   map[svgFaceColorKey]bool
	glyphColorCache  map[svgGlyphColorKey]bool
}

// PatternBits 查询ECMA-376 DrawingML预置图案的8x8标准像素位掩码（兼容大小写与首尾空白）
// 入参: name DrawingML预置图案名称（如"pct50"、"ltHorz"等）
// 返回: [8]uint8 8x8行优先像素位掩码, bool 是否命中已知图案
func PatternBits(name string) ([8]uint8, bool) {
	if bits, ok := dmlPatternBits[name]; ok {
		return bits, true
	}
	trimmed := strings.TrimSpace(name)
	if trimmed == "" {
		return [8]uint8{}, false
	}
	if bits, ok := dmlPatternBits[trimmed]; ok {
		return bits, true
	}
	if bits, ok := dmlPatternBitsLower[strings.ToLower(trimmed)]; ok {
		return bits, true
	}
	return [8]uint8{}, false
}

// getDefaultSceneFonts 惰性初始化并返回脱离Reader渲染API复用的默认字体目录
// 返回: *fontCatalog 默认字体目录实例
func getDefaultSceneFonts() *fontCatalog {
	defaultSceneFontsOnce.Do(func() {
		defaultSceneFontsInst = newFontCatalogWithOptions(FontOptions{}, nil)
	})
	return defaultSceneFontsInst
}

// resolveStandaloneFontsWithCache 为无Reader直接渲染API解析生效字体目录（FontCache优先且校验未关闭）与诊断回调
// 入参: cache 可选跨文档共享字体缓存, overrideFonts 可选字体配置指针, warn 可选诊断回调
// 返回: *fontCatalog 生效字体目录, WarningFunc 生效诊断回调, error FontCache已关闭时返回os.ErrClosed
func resolveStandaloneFontsWithCache(cache *FontCache, overrideFonts *FontOptions, warn WarningFunc) (*fontCatalog, WarningFunc, error) {
	if cache != nil {
		cat := cache.catalogFor(warn)
		if cat == nil {
			return nil, nil, os.ErrClosed
		}
		return cat, warn, nil
	}
	if overrideFonts != nil {
		return newFontCatalogWithOptions(cloneFontOptions(*overrideFonts), warn), warn, nil
	}
	if warn != nil {
		return newFontCatalogWithOptions(FontOptions{}, warn), warn, nil
	}
	return getDefaultSceneFonts(), nil, nil
}

// isolateEmbeddedFontCatalog 基于给定基准字体目录克隆出独立目录实例以隔离文档私有嵌入字体，防止写入全局单例或共享缓存
// 入参: base 基准字体目录, warn 可选诊断回调
// 返回: *fontCatalog 独立隔离的字体目录实例
func isolateEmbeddedFontCatalog(base *fontCatalog, warn WarningFunc) *fontCatalog {
	if base == nil {
		return newFontCatalogWithOptions(FontOptions{}, warn)
	}
	return base.cloneWithSharedCatalog(base, warn)
}

// NewRenderer 基于已打开的OOXML阅读器构造可复用多页渲染器
// 入参: reader 已打开的OOXML只读阅读器, opts 默认页面渲染选项
// 返回: *Renderer 多页渲染器实例, error 参数或关闭状态错误
func NewRenderer(reader *Reader, opts RenderOptions) (*Renderer, error) {
	if reader == nil {
		return nil, fmt.Errorf("%w: nil reader", ErrNilArgument)
	}
	if reader.isClosed() || (reader.pkg == nil && reader.provider == nil) {
		return nil, os.ErrClosed
	}
	fonts, _, err := resolveRenderFonts(reader.fonts, reader.fontOpts, reader.warning, opts)
	if err != nil {
		return nil, err
	}
	return &Renderer{
		reader:     reader,
		opts:       opts,
		fonts:      fonts,
		imgCache:   newRenderImageCacheWithBudget(opts.CacheMaxBytes),
		sceneCache: newCompiledSceneLRU(rendererCompiledSceneCacheCap),
		flowCache:  &htmlFlowSnapshotCache{},
	}, nil
}

// NewRendererFromScenes 基于内存PageScene切片构造脱离Reader的多页渲染器，复用图像解码与字体缓存并支持并发批量渲染
// 入参: scenes 页面矢量语义场景切片, opts 默认页面渲染选项
// 返回: *Renderer 多页渲染器实例, error 参数无效或字体缓存已关闭错误
func NewRendererFromScenes(scenes []*PageScene, opts RenderOptions) (*Renderer, error) {
	cp := make([]*PageScene, len(scenes))
	for i, s := range scenes {
		if s == nil {
			return nil, fmt.Errorf("%w: nil page scene at index %d", ErrNilArgument, i)
		}
		cp[i] = s
	}
	fonts, _, err := resolveStandaloneFontsWithCache(opts.FontCache, opts.Fonts, opts.Warning)
	if err != nil {
		return nil, err
	}
	return &Renderer{
		scenes:     cp,
		opts:       opts,
		fonts:      fonts,
		imgCache:   newRenderImageCacheWithBudget(opts.CacheMaxBytes),
		sceneCache: newCompiledSceneLRU(rendererCompiledSceneCacheCap),
	}, nil
}

// RenderScene 脱离Reader直接将内存PageScene光栅化为*image.RGBA图像
// 入参: ctx 取消上下文, scene 页面矢量语义场景, opts 渲染选项
// 返回: *image.RGBA 光栅化像素图像, error 参数、取消或渲染错误
func RenderScene(ctx context.Context, scene *PageScene, opts RenderOptions) (*image.RGBA, error) {
	if scene == nil {
		return nil, fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn, err := resolveStandaloneFontsWithCache(opts.FontCache, opts.Fonts, opts.Warning)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACore(ctx, scene, opts, fonts, warn, newRenderImageCacheWithBudget(opts.CacheMaxBytes))
}

// RenderScenePNG 脱离Reader直接将内存PageScene流式分带渲染并编码为无损PNG
// 入参: ctx 取消上下文, scene 页面矢量语义场景, w 目标PNG输出流, opts 渲染选项
// 返回: error 参数、取消、渲染或写入错误
func RenderScenePNG(ctx context.Context, scene *PageScene, w io.Writer, opts RenderOptions) error {
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn, err := resolveStandaloneFontsWithCache(opts.FontCache, opts.Fonts, opts.Warning)
	if err != nil {
		return err
	}
	return renderSceneToPNGCore(ctx, scene, w, opts, fonts, warn, newRenderImageCacheWithBudget(opts.CacheMaxBytes), gfxgo.NewPNGEncoder())
}

// RenderSceneJPEG 脱离Reader直接将内存PageScene流式分带渲染并编码为白底JPEG
// 入参: ctx 取消上下文, scene 页面矢量语义场景, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值优先采用opts.JPEGQuality并回退默认值), opts 渲染选项
// 返回: error 参数、取消、渲染或写入错误
func RenderSceneJPEG(ctx context.Context, scene *PageScene, w io.Writer, quality int, opts RenderOptions) error {
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn, err := resolveStandaloneFontsWithCache(opts.FontCache, opts.Fonts, opts.Warning)
	if err != nil {
		return err
	}
	return renderSceneToJPEGCore(ctx, scene, w, quality, opts, fonts, warn, newRenderImageCacheWithBudget(opts.CacheMaxBytes))
}

// RenderSceneSVG 脱离Reader直接将内存PageScene导出为高精度矢量SVG文档
// 入参: ctx 取消上下文, scene 页面矢量语义场景, w 目标SVG输出流, opts SVG导出选项
// 返回: error 参数、取消或写入错误
func RenderSceneSVG(ctx context.Context, scene *PageScene, w io.Writer, opts SVGOptions) error {
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	fonts, warn, err := resolveStandaloneFontsWithCache(opts.FontCache, opts.Fonts, opts.Warning)
	if err != nil {
		return err
	}
	return renderSceneToSVGCore(ctx, scene, w, opts, fonts, warn, gfxgo.NewPNGEncoder(), nil)
}

// ApplyImageEffects 对预乘*image.RGBA图像施加OOXML位图色彩、空间与艺术特效管道并返回新图像
// 入参: ctx 取消上下文, src 源预乘RGBA图像, eff 场景图像特效规格
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 参数、取消或特效错误
func ApplyImageEffects(ctx context.Context, src *image.RGBA, eff *SceneImageEffects) (*image.RGBA, error) {
	if src == nil {
		return nil, fmt.Errorf("%w: nil source image", ErrNilArgument)
	}
	return applyImageColorEffectsContext(ctx, src, eff)
}

// RenderSubScene 将局部SceneElement切片在指定页面pt边界框内光栅化为预乘*image.RGBA图像（默认透明底）
// 入参: ctx 取消上下文, elems 待光栅化的场景元素切片, boundsPt 局部目标页面边界矩形（单位pt）, opts 渲染选项
// 返回: *image.RGBA 局部光栅化像素图像, error 参数、取消或渲染错误
func RenderSubScene(ctx context.Context, elems []SceneElement, boundsPt gfxgo.Rect, opts RenderOptions) (*image.RGBA, error) {
	if boundsPt.Empty() || !isFiniteFloat(boundsPt.Min.X) || !isFiniteFloat(boundsPt.Min.Y) || !isFiniteFloat(boundsPt.Max.X) || !isFiniteFloat(boundsPt.Max.Y) {
		return nil, fmt.Errorf("%w: empty sub-scene bounds", ErrInvalidArgument)
	}
	w := boundsPt.Width()
	h := boundsPt.Height()
	if !isFiniteFloat(w) || !isFiniteFloat(h) || w <= 0 || h <= 0 {
		return nil, fmt.Errorf("%w: invalid sub-scene bounds", ErrInvalidArgument)
	}
	subElems := make([]SceneElement, 0, len(elems)+2)
	if boundsPt.Min.X != 0 || boundsPt.Min.Y != 0 {
		subElems = append(subElems, SceneElement{
			Kind:  SceneElementGroupPush,
			Group: &SceneGroup{Opacity: 1, Matrix: gfxgo.Translate(-boundsPt.Min.X, -boundsPt.Min.Y)},
		})
		subElems = append(subElems, elems...)
		subElems = append(subElems, SceneElement{Kind: SceneElementGroupPop})
	} else {
		subElems = append(subElems, elems...)
	}
	effOpts := opts
	if effOpts.Background == nil {
		tr := gfxgo.Transparent
		effOpts.Background = &tr
	}
	tmp := &PageScene{
		Width:      w,
		Height:     h,
		Background: gfxgo.Transparent,
		Elements:   subElems,
	}
	fonts, warn, err := resolveStandaloneFontsWithCache(effOpts.FontCache, effOpts.Fonts, effOpts.Warning)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACore(ctx, tmp, effOpts, fonts, warn, newRenderImageCacheWithBudget(effOpts.CacheMaxBytes))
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

// resolveOverrideFontsWithCache 按共享FontCache优先、其次覆盖字体选项与诊断回调决定复用基准目录或派生新的字体目录
// 入参: base 基准字体目录, baseOpts 基准字体选项, baseWarn 基准诊断回调, cache 可选共享字体缓存, overrideFonts 覆盖字体选项指针, overrideWarn 覆盖诊断回调, createOnWarnOnly 无基准目录且仅覆盖诊断时是否新建字体目录
// 返回: *fontCatalog 生效的字体目录, WarningFunc 生效的诊断回调函数, error FontCache已关闭时返回os.ErrClosed
func resolveOverrideFontsWithCache(base *fontCatalog, baseOpts FontOptions, baseWarn WarningFunc, cache *FontCache, overrideFonts *FontOptions, overrideWarn WarningFunc, createOnWarnOnly bool) (*fontCatalog, WarningFunc, error) {
	warn := overrideWarn
	if warn == nil {
		warn = baseWarn
	}
	if cache != nil {
		sharedCat := cache.catalogFor(warn)
		if sharedCat == nil {
			return nil, nil, os.ErrClosed
		}
		if base != nil {
			return base.cloneWithSharedCatalog(sharedCat, warn), warn, nil
		}
		return sharedCat, warn, nil
	}
	if overrideFonts != nil {
		eff := cloneFontOptions(*overrideFonts)
		if base != nil {
			return base.cloneWithOptions(eff, warn), warn, nil
		}
		return newFontCatalogWithOptions(eff, warn), warn, nil
	}
	if overrideWarn != nil {
		if base != nil {
			return base.cloneWithOptions(baseOpts, warn), warn, nil
		}
		if createOnWarnOnly {
			return newFontCatalogWithOptions(cloneFontOptions(baseOpts), warn), warn, nil
		}
	}
	return base, warn, nil
}

// resolveRenderFonts 根据基准字体目录与RenderOptions决定复用或派生新的字体目录与有效诊断回调
// 入参: base 基准字体目录, baseOpts 基准字体选项, baseWarn 基准诊断回调, opts 本次渲染选项
// 返回: *fontCatalog 生效的字体目录, WarningFunc 生效的诊断回调函数, error FontCache已关闭错误
func resolveRenderFonts(base *fontCatalog, baseOpts FontOptions, baseWarn WarningFunc, opts RenderOptions) (*fontCatalog, WarningFunc, error) {
	return resolveOverrideFontsWithCache(base, baseOpts, baseWarn, opts.FontCache, opts.Fonts, opts.Warning, true)
}

// resolveSVGFonts 根据基准字体目录与SVGOptions决定复用或派生新的字体目录与有效诊断回调
// 入参: base 基准字体目录, baseOpts 基准字体选项, baseWarn 基准诊断回调, opts SVG导出选项
// 返回: *fontCatalog 生效的字体目录, WarningFunc 生效的诊断回调函数, error FontCache已关闭错误
func resolveSVGFonts(base *fontCatalog, baseOpts FontOptions, baseWarn WarningFunc, opts SVGOptions) (*fontCatalog, WarningFunc, error) {
	return resolveOverrideFontsWithCache(base, baseOpts, baseWarn, opts.FontCache, opts.Fonts, opts.Warning, false)
}

// newCompiledSceneLRU 创建指定槽位上限的编译后gfxgo.Scene最近最少使用缓存
// 入参: capacity 缓存槽位容量（<=0采用默认4槽）
// 返回: *compiledSceneLRU 场景LRU缓存实例
func newCompiledSceneLRU(capacity int) *compiledSceneLRU {
	if capacity <= 0 {
		capacity = rendererCompiledSceneCacheCap
	}
	return &compiledSceneLRU{
		cap:     capacity,
		entries: make([]compiledSceneEntry, 0, capacity),
	}
}

// newRenderImageCacheWithBudget 创建指定字节预算上限的并发安全LRU渲染图像与图案瓦片缓存
// 入参: maxBytes 位图缓存字节预算上限（<=0采用默认128MB）
// 返回: *renderImageCache 图像与图案解码缓存实例
func newRenderImageCacheWithBudget(maxBytes int64) *renderImageCache {
	if maxBytes <= 0 {
		maxBytes = renderImageCacheMaxBytes
	}
	return &renderImageCache{
		maxBytes:        maxBytes,
		bitmaps:         make(map[[32]byte]*bitmapCacheNode),
		effectBitmaps:   make(map[effectBitmapKey]*bitmapCacheNode),
		inflightBitmaps: make(map[bitmapFlightKey]*bitmapFlightCall),
		inflightEffects: make(map[effectBitmapKey]*bitmapFlightCall),
		patterns:        make(map[patternCacheKey]*gfxgo.Surface),
		svgs:            make(map[svgCacheKey]*cachedSVGDoc),
		inflightSVGs:    make(map[svgCacheKey]*svgFlightCall),
	}
}

// newRenderImageCache 创建采用默认128MB字节预算的并发安全LRU渲染图像与图案瓦片缓存
// 返回: *renderImageCache 图像与图案解码缓存实例
func newRenderImageCache() *renderImageCache {
	return newRenderImageCacheWithBudget(renderImageCacheMaxBytes)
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

// makeBitmapFlightKey 构造绑定图像内容摘要与规范化资源限额的singleFlight隔离键
// 入参: sum 图像内容SHA-256摘要, limits 可选渲染资源上限
// 返回: bitmapFlightKey 限额隔离的并发加载键
func makeBitmapFlightKey(sum [32]byte, limits *gfxgo.Limits) bitmapFlightKey {
	key := bitmapFlightKey{sum: sum}
	if limits == nil || (limits.MaxPixels == 0 && limits.MaxMemoryBytes == 0) {
		return key
	}
	if limits.MaxPixels > 0 {
		key.maxPixels = limits.MaxPixels
	} else {
		key.maxPixels = -1
	}
	if limits.MaxMemoryBytes > 0 {
		key.maxMemoryBytes = limits.MaxMemoryBytes
	} else {
		key.maxMemoryBytes = -1
	}
	return key
}

// resolveRenderPixelLimit 按nil默认、正值指定、负值不限的规则解析光栅与解码像素上限
// 入参: limits 可选渲染资源上限, defaultPixels 默认安全像素上限
// 返回: uint64 生效像素上限, bool 是否启用上限检查
func resolveRenderPixelLimit(limits *gfxgo.Limits, defaultPixels uint64) (uint64, bool) {
	if limits == nil || (limits.MaxPixels == 0 && limits.MaxMemoryBytes == 0) {
		return defaultPixels, true
	}
	hasLim := false
	var lim uint64
	if limits.MaxPixels > 0 {
		lim = uint64(limits.MaxPixels)
		hasLim = true
	}
	if limits.MaxMemoryBytes > 0 {
		memPx := uint64(limits.MaxMemoryBytes / 4)
		if !hasLim || memPx < lim {
			lim = memPx
		}
		hasLim = true
	}
	return lim, hasLim
}

// checkBitmapDecodeLimits 校验位图像素尺寸与RGBA字节数是否超出平台默认防OOM边界或调用方Limits（负值字段或单侧显式配置不启用另一侧默认上限）
// 入参: w 位图宽度, h 位图高度, limits 可选渲染资源上限
// 返回: error 尺寸非法或超限错误
func checkBitmapDecodeLimits(w, h int, limits *gfxgo.Limits) error {
	if w <= 0 || h <= 0 {
		return fmt.Errorf("%w: invalid bitmap dimensions", ErrInvalidArgument)
	}
	hi, pixels := bits.Mul64(uint64(w), uint64(h))
	if hi != 0 || pixels > math.MaxUint64/4 {
		return fmt.Errorf("%w: %w: decoded image %dx%d exceeds pixel or memory limit", ErrLimitExceeded, gfxgo.ErrLimit, w, h)
	}
	var maxPx, maxMem uint64
	var checkPx, checkMem bool
	if limits == nil || (limits.MaxPixels == 0 && limits.MaxMemoryBytes == 0) {
		maxPx = renderMaxDecodePixels
		checkPx = true
		maxMem = renderMaxDecodeAllocBytes
		checkMem = true
	} else {
		if limits.MaxPixels > 0 {
			maxPx = uint64(limits.MaxPixels)
			checkPx = true
		}
		if limits.MaxMemoryBytes > 0 {
			maxMem = uint64(limits.MaxMemoryBytes)
			checkMem = true
		}
	}
	if (checkPx && pixels > maxPx) || (checkMem && pixels*4 > maxMem) {
		return fmt.Errorf("%w: %w: decoded image %dx%d exceeds pixel or memory limit", ErrLimitExceeded, gfxgo.ErrLimit, w, h)
	}
	if limits != nil {
		return checkRenderLimits(w, h, limits, checkMem)
	}
	return nil
}

// extractBaseImageLimits 将gfxgo.Limits转换为透传给底层baseimg解码器的像素与内存限额对（单侧显式配置时另一侧返回-1关闭默认上限）
// 入参: limits 可选渲染资源上限
// 返回: int64 像素上限, int64 内存字节上限
func extractBaseImageLimits(limits *gfxgo.Limits) (int64, int64) {
	if limits == nil || (limits.MaxPixels == 0 && limits.MaxMemoryBytes == 0) {
		return 0, 0
	}
	maxPx := limits.MaxPixels
	if maxPx == 0 {
		maxPx = -1
	}
	maxMem := limits.MaxMemoryBytes
	if maxMem == 0 {
		maxMem = -1
	}
	return maxPx, maxMem
}

// resolveSVGDecodeLimits 将可选gfxgo.Limits逐字段归一化为透传给gfxgo/svg的DecodeOptions.Limits（仅显式正值生效，nil或非正值不限制）
// 入参: limits 可选渲染资源上限
// 返回: gfxgo.Limits 归一化后的SVG解码限额
func resolveSVGDecodeLimits(limits *gfxgo.Limits) gfxgo.Limits {
	var out gfxgo.Limits
	if limits == nil {
		return out
	}
	if limits.MaxPixels > 0 {
		out.MaxPixels = limits.MaxPixels
	}
	if limits.MaxMemoryBytes > 0 {
		out.MaxMemoryBytes = limits.MaxMemoryBytes
	}
	if limits.MaxEdges > 0 {
		out.MaxEdges = limits.MaxEdges
	}
	if limits.MaxLayers > 0 {
		out.MaxLayers = limits.MaxLayers
	}
	return out
}

// decodeBitmapDirect 优先使用gfxgo直解PNG/JPEG至Surface并支持EXIF方向校正，其余格式无缝回退baseimg.DecodeWithLimits
// 入参: ctx 取消上下文, data 位图原始编码字节
// 返回: *cachedBitmap 解码后的缓存位图条目, error 解码、限额或取消错误
func decodeBitmapDirect(ctx context.Context, data []byte) (*cachedBitmap, error) {
	return decodeBitmapDirectWithLimits(ctx, data, nil)
}

// decodeBitmapDirectWithLimits 在解码前预探测尺寸并执行像素与内存上限校验后直解PNG/JPEG或透传限额与取消至baseimg.DecodeWithLimits
// 入参: ctx 取消上下文, data 位图原始编码字节, limits 可选渲染资源上限
// 返回: *cachedBitmap 解码后的缓存位图条目, error 解码、限额或取消错误
func decodeBitmapDirectWithLimits(ctx context.Context, data []byte, limits *gfxgo.Limits) (*cachedBitmap, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	maxPx, maxMem := extractBaseImageLimits(limits)
	format := baseimg.DetectWithLimits(data, maxMem)
	switch format {
	case "png":
		if info, perr := baseimg.ProbeWithLimits(ctx, data, maxPx, maxMem); perr == nil && info.Width > 0 && info.Height > 0 {
			if lerr := checkBitmapDecodeLimits(info.Width, info.Height, limits); lerr != nil {
				return nil, lerr
			}
		} else if perr != nil {
			if isContextCancelErr(perr, ctx) {
				return nil, contextCancelErr(perr, ctx)
			}
			if errors.Is(perr, baseimg.ErrLimitExceeded) {
				return nil, fmt.Errorf("%w: %w: %w", ErrLimitExceeded, gfxgo.ErrLimit, perr)
			}
			var pngUnsupported png.UnsupportedError
			if errors.As(perr, &pngUnsupported) && string(pngUnsupported) == "dimension overflow" {
				return nil, fmt.Errorf("%w: %w: %w", ErrLimitExceeded, gfxgo.ErrLimit, perr)
			}
		}
		if surf, err := gfxgo.DecodePNGToSurfaceContext(ctx, data); err == nil && surf != nil {
			if lerr := checkBitmapDecodeLimits(surf.Width, surf.Height, limits); lerr != nil {
				return nil, lerr
			}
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
		if info, perr := baseimg.ProbeWithLimits(ctx, data, maxPx, maxMem); perr == nil && info.Width > 0 && info.Height > 0 {
			if lerr := checkBitmapDecodeLimits(info.Width, info.Height, limits); lerr != nil {
				return nil, lerr
			}
		} else if perr != nil {
			if isContextCancelErr(perr, ctx) {
				return nil, contextCancelErr(perr, ctx)
			}
			if errors.Is(perr, baseimg.ErrLimitExceeded) {
				return nil, fmt.Errorf("%w: %w: %w", ErrLimitExceeded, gfxgo.ErrLimit, perr)
			}
		}
		orient := baseimg.JPEGOrientation(data)
		if surf, err := gfxgo.DecodeJPEGToSurfaceContext(ctx, data, gfxgo.JPEGDecodeOptions{}); err == nil && surf != nil {
			if lerr := checkBitmapDecodeLimits(surf.Width, surf.Height, limits); lerr != nil {
				return nil, lerr
			}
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
	default:
		if info, perr := baseimg.ProbeWithLimits(ctx, data, maxPx, maxMem); perr == nil && info.Width > 0 && info.Height > 0 {
			if lerr := checkBitmapDecodeLimits(info.Width, info.Height, limits); lerr != nil {
				return nil, lerr
			}
		} else if perr != nil {
			if isContextCancelErr(perr, ctx) {
				return nil, contextCancelErr(perr, ctx)
			}
			if errors.Is(perr, baseimg.ErrLimitExceeded) {
				return nil, fmt.Errorf("%w: %w: %w", ErrLimitExceeded, gfxgo.ErrLimit, perr)
			}
		}
	}
	rgba, info, err := baseimg.DecodeWithLimits(ctx, data, maxPx, maxMem)
	if err != nil {
		if isContextCancelErr(err, ctx) {
			return nil, contextCancelErr(err, ctx)
		}
		if errors.Is(err, baseimg.ErrLimitExceeded) {
			return nil, fmt.Errorf("%w: %w: %w", ErrLimitExceeded, gfxgo.ErrLimit, err)
		}
		return nil, err
	}
	if lerr := checkBitmapDecodeLimits(rgba.Bounds().Dx(), rgba.Bounds().Dy(), limits); lerr != nil {
		return nil, lerr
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
	writeF(eff.AlphaModulateFixed)
	writeB(eff.HasAlphaModulate)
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
	writeF(eff.TintAmount)
	writeB(eff.HasHSL)
	writeF(eff.HSLHue)
	writeF(eff.HSLSaturation)
	writeF(eff.HSLLuminance)
	writeF(eff.BlurRadius)
	writeBPtr(eff.BlurGrow)
	writeS(eff.FillOverlayBlend)
	writeC(eff.FillOverlayColor)
	writeB(eff.HasAlphaBiLevel)
	writeF(eff.AlphaBiLevel)
	writeB(eff.AlphaInvert)
	writeB(eff.HasAlphaReplace)
	writeF(eff.AlphaReplace)
	writeB(eff.AlphaCeiling)
	writeB(eff.AlphaFloor)
	writeB(eff.HasBrightnessContrast)
	writeF(eff.Brightness)
	writeF(eff.BrightnessContrast)
	writeB(eff.HasSaturation)
	writeF(eff.Saturation)
	writeB(eff.HasColorTemperature)
	writeF(eff.ColorTemperature)
	writeB(eff.HasSharpenSoften)
	writeF(eff.SharpenSoften)
	writeB(eff.HasBackgroundRemoval)
	writeF(eff.BackgroundRemovalRect.Min.X)
	writeF(eff.BackgroundRemovalRect.Min.Y)
	writeF(eff.BackgroundRemovalRect.Max.X)
	writeF(eff.BackgroundRemovalRect.Max.Y)
	writeS(eff.ArtisticEffect)
	writeF(eff.ArtisticTransparency)
	writeF(eff.ArtisticRadius)
	writeF(eff.ArtisticAmount)
	writeF(eff.ArtisticScale)
	writeF(eff.ArtisticCrackSpace)
	writeF(float64(len(eff.Ops)))
	for _, op := range eff.Ops {
		writeS(op.Kind)
		writeF(op.Alpha)
		writeF(op.Luminance)
		writeF(op.Contrast)
		writeF(op.Threshold)
		writeC(op.ColorFrom)
		writeC(op.ColorTo)
		writeC(op.ColorKeyHigh)
		c0, c1 := op.Duotone[0], op.Duotone[1]
		writeC(&c0)
		writeC(&c1)
		writeC(op.Color)
		writeB(op.ColorMatrix != nil)
		if op.ColorMatrix != nil {
			for _, v := range op.ColorMatrix {
				writeF(v)
			}
		}
		writeF(op.HSLHue)
		writeF(op.HSLSaturation)
		writeF(op.HSLLuminance)
		writeF(op.Amount)
		writeF(op.Radius)
		writeBPtr(op.Grow)
		writeS(op.Blend)
		writeF(op.Rect.Min.X)
		writeF(op.Rect.Min.Y)
		writeF(op.Rect.Max.X)
		writeF(op.Rect.Max.Y)
		writeS(op.ArtisticEffect)
		writeF(op.ArtisticTransparency)
		writeF(op.ArtisticRadius)
		writeF(op.ArtisticAmount)
		writeF(op.ArtisticScale)
		writeF(op.ArtisticCrackSpace)
	}
	return sha256.Sum256(buf.Bytes())
}

// hasPixelImageEffects 判断SceneImageEffects是否包含需要像素重算或卷积滤波的色彩、透明与艺术特效
// 入参: eff 图像特效配置
// 返回: bool 是否需要执行像素级处理
func hasPixelImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	if len(eff.Ops) > 0 {
		return true
	}
	return eff.HasAlphaModulate || eff.AlphaModulateFixed > 0 || eff.Luminance != 0 || eff.Contrast != 0 || eff.Grayscale || eff.HasBiLevel || (eff.ColorFrom != nil && eff.ColorTo != nil) || eff.HasDuotone || eff.ColorReplace != nil || eff.ColorMatrix != nil || eff.HasTint || eff.HasHSL || eff.BlurRadius > 0 || eff.FillOverlayColor != nil || eff.HasAlphaBiLevel || eff.AlphaInvert || eff.HasAlphaReplace || eff.AlphaCeiling || eff.AlphaFloor || (eff.HasBrightnessContrast && (eff.Brightness != 0 || eff.BrightnessContrast != 0)) || eff.HasSaturation || eff.HasColorTemperature || (eff.HasSharpenSoften && eff.SharpenSoften != 0) || eff.HasBackgroundRemoval || eff.ArtisticEffect != ""
}

// hasAdvancedImageEffects 判断图像特效是否包含现代调色、扩展Alpha或空间卷积艺术滤镜
// 入参: eff 图像特效配置
// 返回: bool 是否包含高级像素或空间特效
func hasAdvancedImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	if len(eff.Ops) > 0 {
		return true
	}
	return eff.ColorKeyHigh != nil || eff.ColorMatrix != nil || eff.HasTint || eff.HasHSL || eff.BlurRadius > 0 || eff.FillOverlayColor != nil || eff.HasAlphaBiLevel || eff.AlphaInvert || eff.HasAlphaReplace || eff.AlphaCeiling || eff.AlphaFloor || (eff.HasBrightnessContrast && (eff.Brightness != 0 || eff.BrightnessContrast != 0)) || eff.HasSaturation || eff.HasColorTemperature || (eff.HasSharpenSoften && eff.SharpenSoften != 0) || eff.HasBackgroundRemoval || eff.ArtisticEffect != ""
}

// hasSpatialImageEffects 判断图像特效是否包含依赖邻域卷积的空间模糊、锐化或艺术滤镜
// 入参: eff 图像特效配置
// 返回: bool 是否包含空间卷积滤镜
func hasSpatialImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	for _, op := range eff.Ops {
		switch op.Kind {
		case "blur", "sharpenSoften", "backgroundRemoval", "artistic":
			return true
		}
	}
	return eff.BlurRadius > 0 || (eff.HasSharpenSoften && eff.SharpenSoften != 0) || eff.HasBackgroundRemoval || eff.ArtisticEffect != ""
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
// 入参: ctx 取消上下文, src 源预乘RGBA图像, eff 图像特效配置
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
					so := cur.PixOffset(b.Min.X, b.Min.Y+y)
					bo := blurred.PixOffset(blurred.Bounds().Min.X, blurred.Bounds().Min.Y+y)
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
	if eff.HasBackgroundRemoval && !eff.BackgroundRemovalRect.Empty() {
		b := cur.Bounds()
		w, h := b.Dx(), b.Dy()
		dst := image.NewRGBA(image.Rect(0, 0, w, h))
		x0 := max(0, int(math.Floor(clamp01(eff.BackgroundRemovalRect.Min.X)*float64(w))))
		y0 := max(0, int(math.Floor(clamp01(eff.BackgroundRemovalRect.Min.Y)*float64(h))))
		x1 := min(w, int(math.Ceil(clamp01(eff.BackgroundRemovalRect.Max.X)*float64(w))))
		y1 := min(h, int(math.Ceil(clamp01(eff.BackgroundRemovalRect.Max.Y)*float64(h))))
		if x1 > x0 && y1 > y0 {
			spanBytes := (x1 - x0) * 4
			for y := y0; y < y1; y++ {
				so := cur.PixOffset(b.Min.X+x0, b.Min.Y+y)
				do := y*dst.Stride + x0*4
				copy(dst.Pix[do:do+spanBytes], cur.Pix[so:so+spanBytes])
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
// 入参: ctx 取消上下文, src 源预乘RGBA图像, eff 图像特效配置, blurRGBA 模糊辅助函数
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 取消或滤镜错误
func applyArtisticEffectRGBA(ctx context.Context, src *image.RGBA, eff *SceneImageEffects, blurRGBA func(*image.RGBA, float64) (*image.RGBA, error)) (*image.RGBA, error) {
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	if w <= 0 || h <= 0 {
		return src, nil
	}
	trans := clamp01(eff.ArtisticTransparency)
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

// sanitizeNonNegFactor 清洗非负浮点乘数因子并将NaN、Inf及负数归零
// 入参: v 原始因子值
// 返回: float64 有限非负浮点因子
func sanitizeNonNegFactor(v float64) float64 {
	if !isFiniteFloat(v) || v < 0 {
		return 0
	}
	return v
}

// isContextCancelErr 判断错误或关联上下文是否属于取消或超时中止
// 入参: err 待判定错误, ctx 关联上下文
// 返回: bool 是否为上下文取消或超时
func isContextCancelErr(err error, ctx context.Context) bool {
	return errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) || (ctx != nil && ctx.Err() != nil)
}

// contextCancelErr 提取最准确的上下文取消或超时错误
// 入参: err 原始错误, ctx 关联上下文
// 返回: error 归一化后的取消或超时错误
func contextCancelErr(err error, ctx context.Context) error {
	if ctx != nil && ctx.Err() != nil {
		return ctx.Err()
	}
	return err
}

// checkRenderLimits 在分配像素缓冲或编译场景前校验像素数量与可选内存字节上限
// 入参: pxW 输出像素宽度, pxH 输出像素高度, limits 可选资源限制配置, checkFullBuffer 是否校验整帧RGBA像素缓冲字节上限
// 返回: error 尺寸非法或触发gfxgo.ErrLimit限制错误
func checkRenderLimits(pxW, pxH int, limits *gfxgo.Limits, checkFullBuffer bool) error {
	if pxW <= 0 || pxH <= 0 {
		return fmt.Errorf("%w: invalid render dimensions", ErrInvalidArgument)
	}
	w64, h64 := int64(pxW), int64(pxH)
	if w64 > math.MaxInt64/h64 {
		return fmt.Errorf("%w: %w: pixel count overflow", ErrLimitExceeded, gfxgo.ErrLimit)
	}
	pixels := w64 * h64
	if limits == nil {
		return nil
	}
	if limits.MaxPixels > 0 && pixels > limits.MaxPixels {
		return fmt.Errorf("%w: %w: pixel count %d exceeds limit %d", ErrLimitExceeded, gfxgo.ErrLimit, pixels, limits.MaxPixels)
	}
	if checkFullBuffer && limits.MaxMemoryBytes > 0 {
		if pixels > math.MaxInt64/4 || pixels*4 > limits.MaxMemoryBytes {
			return fmt.Errorf("%w: %w: pixel buffer exceeds memory limit %d", ErrLimitExceeded, gfxgo.ErrLimit, limits.MaxMemoryBytes)
		}
	}
	return nil
}

// residualTopLevelImageEffects 提取SceneImageEffects中未被Ops列表覆盖的顶层特效字段，避免Ops非空时静默忽略顶层特效且不重复执行同源操作
// 入参: eff 原始图像特效配置
// 返回: *SceneImageEffects 仅含未覆盖顶层特效的新配置，全部已覆盖时返回nil
func residualTopLevelImageEffects(eff *SceneImageEffects) *SceneImageEffects {
	if eff == nil || len(eff.Ops) == 0 {
		return nil
	}
	var hasAlphaMod, hasLum, hasGray, hasBiLevel, hasClrChange, hasDuotone, hasClrRepl, hasColorMatrix, hasTint, hasHSL, hasBlur, hasFillOverlay, hasAlphaBiLevel, hasAlphaInv, hasAlphaRepl, hasAlphaCeiling, hasAlphaFloor, hasBrightContrast, hasSaturation, hasColorTemp, hasSharpenSoften, hasBgRemoval, hasArtistic bool
	for _, op := range eff.Ops {
		switch op.Kind {
		case "alphaModFix":
			hasAlphaMod = true
		case "lum":
			hasLum = true
		case "grayscl":
			hasGray = true
		case "biLevel":
			hasBiLevel = true
		case "clrChange":
			hasClrChange = true
		case "duotone":
			hasDuotone = true
		case "clrRepl":
			hasClrRepl = true
		case "colorMatrix":
			hasColorMatrix = true
		case "tint":
			hasTint = true
		case "hsl":
			hasHSL = true
		case "blur":
			hasBlur = true
		case "fillOverlay":
			hasFillOverlay = true
		case "alphaBiLevel":
			hasAlphaBiLevel = true
		case "alphaInv":
			hasAlphaInv = true
		case "alphaRepl":
			hasAlphaRepl = true
		case "alphaCeiling":
			hasAlphaCeiling = true
		case "alphaFloor":
			hasAlphaFloor = true
		case "brightnessContrast":
			hasBrightContrast = true
		case "saturation":
			hasSaturation = true
		case "colorTemperature":
			hasColorTemp = true
		case "sharpenSoften":
			hasSharpenSoften = true
		case "backgroundRemoval":
			hasBgRemoval = true
		case "artistic":
			hasArtistic = true
		}
	}
	rem := &SceneImageEffects{}
	anyRem := false
	if (eff.HasAlphaModulate || eff.AlphaModulateFixed > 0) && !hasAlphaMod {
		rem.HasAlphaModulate = eff.HasAlphaModulate
		rem.AlphaModulateFixed = eff.AlphaModulateFixed
		anyRem = true
	}
	if (eff.Luminance != 0 || eff.Contrast != 0) && !hasLum {
		rem.Luminance = eff.Luminance
		rem.Contrast = eff.Contrast
		anyRem = true
	}
	if eff.Grayscale && !hasGray {
		rem.Grayscale = true
		anyRem = true
	}
	if eff.HasBiLevel && !hasBiLevel {
		rem.HasBiLevel = true
		rem.BiLevel = eff.BiLevel
		anyRem = true
	}
	if eff.ColorFrom != nil && eff.ColorTo != nil && !hasClrChange {
		rem.ColorFrom = eff.ColorFrom
		rem.ColorTo = eff.ColorTo
		rem.ColorKeyHigh = eff.ColorKeyHigh
		anyRem = true
	}
	if eff.HasDuotone && !hasDuotone {
		rem.HasDuotone = true
		rem.Duotone = eff.Duotone
		anyRem = true
	}
	if eff.ColorReplace != nil && !hasClrRepl {
		rem.ColorReplace = eff.ColorReplace
		anyRem = true
	}
	if eff.ColorMatrix != nil && !hasColorMatrix {
		rem.ColorMatrix = eff.ColorMatrix
		anyRem = true
	}
	if eff.HasTint && !hasTint {
		rem.HasTint = true
		rem.TintHue = eff.TintHue
		rem.TintAmount = eff.TintAmount
		anyRem = true
	}
	if eff.HasHSL && !hasHSL {
		rem.HasHSL = true
		rem.HSLHue = eff.HSLHue
		rem.HSLSaturation = eff.HSLSaturation
		rem.HSLLuminance = eff.HSLLuminance
		anyRem = true
	}
	if eff.BlurRadius > 0 && !hasBlur {
		rem.BlurRadius = eff.BlurRadius
		rem.BlurGrow = eff.BlurGrow
		anyRem = true
	}
	if eff.FillOverlayColor != nil && !hasFillOverlay {
		rem.FillOverlayColor = eff.FillOverlayColor
		rem.FillOverlayBlend = eff.FillOverlayBlend
		anyRem = true
	}
	if eff.HasAlphaBiLevel && !hasAlphaBiLevel {
		rem.HasAlphaBiLevel = true
		rem.AlphaBiLevel = eff.AlphaBiLevel
		anyRem = true
	}
	if eff.AlphaInvert && !hasAlphaInv {
		rem.AlphaInvert = true
		anyRem = true
	}
	if eff.HasAlphaReplace && !hasAlphaRepl {
		rem.HasAlphaReplace = true
		rem.AlphaReplace = eff.AlphaReplace
		anyRem = true
	}
	if eff.AlphaCeiling && !hasAlphaCeiling {
		rem.AlphaCeiling = true
		anyRem = true
	}
	if eff.AlphaFloor && !hasAlphaFloor {
		rem.AlphaFloor = true
		anyRem = true
	}
	if eff.HasBrightnessContrast && (eff.Brightness != 0 || eff.BrightnessContrast != 0) && !hasBrightContrast {
		rem.HasBrightnessContrast = true
		rem.Brightness = eff.Brightness
		rem.BrightnessContrast = eff.BrightnessContrast
		anyRem = true
	}
	if eff.HasSaturation && !hasSaturation {
		rem.HasSaturation = true
		rem.Saturation = eff.Saturation
		anyRem = true
	}
	if eff.HasColorTemperature && !hasColorTemp {
		rem.HasColorTemperature = true
		rem.ColorTemperature = eff.ColorTemperature
		anyRem = true
	}
	if eff.HasSharpenSoften && eff.SharpenSoften != 0 && !hasSharpenSoften {
		rem.HasSharpenSoften = true
		rem.SharpenSoften = eff.SharpenSoften
		anyRem = true
	}
	if eff.HasBackgroundRemoval && !hasBgRemoval {
		rem.HasBackgroundRemoval = true
		rem.BackgroundRemovalRect = eff.BackgroundRemovalRect
		anyRem = true
	}
	if eff.ArtisticEffect != "" && !hasArtistic {
		rem.ArtisticEffect = eff.ArtisticEffect
		rem.ArtisticTransparency = eff.ArtisticTransparency
		rem.ArtisticRadius = eff.ArtisticRadius
		rem.ArtisticAmount = eff.ArtisticAmount
		rem.ArtisticScale = eff.ArtisticScale
		rem.ArtisticCrackSpace = eff.ArtisticCrackSpace
		anyRem = true
	}
	if !anyRem {
		return nil
	}
	return rem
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
	if eff.HasTint || eff.HasHSL || eff.FillOverlayColor != nil || eff.HasAlphaBiLevel || eff.AlphaInvert || eff.HasAlphaReplace || eff.AlphaCeiling || eff.AlphaFloor || eff.HasBrightnessContrast {
		return [20]float64{}, false
	}
	if eff.HasDuotone && (eff.Contrast != 0 || eff.Luminance != 0 || eff.HasSaturation || eff.HasColorTemperature || eff.ColorMatrix != nil) {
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
	if eff.HasColorTemperature {
		rg, gg, bg := colorTempBalanceGains(eff.ColorTemperature)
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
	if eff.HasAlphaModulate || eff.AlphaModulateFixed > 0 {
		am := sanitizeNonNegFactor(eff.AlphaModulateFixed)
		m[15] *= am
		m[16] *= am
		m[17] *= am
		m[18] *= am
		m[19] *= am
	}
	return m, true
}

// runImageEffectRows 按行条带多核并发执行逐像素图像特效处理并响应上下文取消
// 入参: ctx 取消上下文, w 图像宽度, h 图像高度, fn 行区间[y0,y1)处理回调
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
// 入参: ctx 取消上下文, src 源预乘RGBA图像, eff 仅含亮度/对比度/AlphaMod的图像特效配置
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
	useAlphaMod := eff.HasAlphaModulate || eff.AlphaModulateFixed > 0
	alphaMod := 1.0
	if useAlphaMod {
		alphaMod = sanitizeNonNegFactor(eff.AlphaModulateFixed)
	}
	var opaquePremulLUT [256]uint8
	var alphaByteLUT [256]uint8
	var alphaFloatLUT [256]float64
	opaqueAlphaF := 1.0
	if useAlphaMod {
		opaqueAlphaF = clamp01(alphaMod)
	}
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
		opaquePremulLUT[i] = uint8(math.Round(v * opaqueAlphaF * 255.0))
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
// 入参: ctx 取消上下文, src 源预乘RGBA图像, eff 图像色彩特效配置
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
	if eff.HasBrightnessContrast && eff.BrightnessContrast != 0 {
		c := math.Max(-0.99, math.Min(0.99, eff.BrightnessContrast))
		imgContrastFactor = (1.0 + c) / (1.0 - c)
	}
	useAlphaMod := eff.HasAlphaModulate || eff.AlphaModulateFixed > 0
	alphaMod := eff.AlphaModulateFixed
	if useAlphaMod {
		alphaMod = sanitizeNonNegFactor(alphaMod)
	}
	tempRG, tempGG, tempBG := 1.0, 1.0, 1.0
	if eff.HasColorTemperature {
		tempRG, tempGG, tempBG = colorTempBalanceGains(eff.ColorTemperature)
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
							r = clamp01(float64(eff.ColorTo.R))
							g = clamp01(float64(eff.ColorTo.G))
							bl = clamp01(float64(eff.ColorTo.B))
							a = clamp01(a * clamp01(float64(eff.ColorTo.A)))
						}
					} else {
						dr := math.Abs(r - float64(eff.ColorFrom.R))
						dg := math.Abs(g - float64(eff.ColorFrom.G))
						db := math.Abs(bl - float64(eff.ColorFrom.B))
						if dr <= 0.08 && dg <= 0.08 && db <= 0.08 {
							r = clamp01(float64(eff.ColorTo.R))
							g = clamp01(float64(eff.ColorTo.G))
							bl = clamp01(float64(eff.ColorTo.B))
							a = clamp01(a * clamp01(float64(eff.ColorTo.A)))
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
					r = clamp01(float64(eff.ColorReplace.R))
					g = clamp01(float64(eff.ColorReplace.G))
					bl = clamp01(float64(eff.ColorReplace.B))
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
				if eff.HasBrightnessContrast {
					if eff.BrightnessContrast != 0 {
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
					r, g, bl = hslNormToRGB(hh+eff.HSLHue, clamp01(hs+eff.HSLSaturation), clamp01(hl+eff.HSLLuminance))
				}
				if eff.HasTint && eff.TintAmount != 0 {
					t := clamp01(math.Abs(eff.TintAmount))
					if eff.TintAmount > 0 {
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
				if eff.HasColorTemperature {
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
				if eff.AlphaInvert {
					a = clamp01(1.0 - a)
				}
				if eff.HasAlphaReplace {
					a = clamp01(eff.AlphaReplace)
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
				r, g, bl, a = clamp01(r), clamp01(g), clamp01(bl), clamp01(a)
				paByte := uint8(math.Round(a * 255.0))
				aScale := a * 255.0
				dPix[do] = min(paByte, uint8(math.Round(r*aScale)))
				dPix[do+1] = min(paByte, uint8(math.Round(g*aScale)))
				dPix[do+2] = min(paByte, uint8(math.Round(bl*aScale)))
				dPix[do+3] = paByte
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

// applyImageEffectOps 严格按声明顺序执行有序图像色效与空间卷积操作序列（支持多次叠加同类操作如多组clrChange）
// 入参: ctx 取消上下文, src 源预乘RGBA图像, ops 有序图像特效操作切片
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 取消或滤镜错误
func applyImageEffectOps(ctx context.Context, src *image.RGBA, ops []SceneImageEffectOp) (*image.RGBA, error) {
	if src == nil || len(ops) == 0 {
		return src, nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	isSpatialOp := func(kind string) bool {
		return kind == "blur" || kind == "sharpenSoften" || kind == "backgroundRemoval" || kind == "artistic"
	}
	applyPointBatch := func(in *image.RGBA, batch []SceneImageEffectOp) (*image.RGBA, error) {
		b := in.Bounds()
		w, h := b.Dx(), b.Dy()
		dst := image.NewRGBA(image.Rect(0, 0, w, h))
		sPix, dPix := in.Pix, dst.Pix
		err := runImageEffectRows(ctx, w, h, func(y0, y1 int) error {
			for y := y0; y < y1; y++ {
				if (y-y0)&31 == 0 {
					if err := ctx.Err(); err != nil {
						return err
					}
				}
				sOff := in.PixOffset(b.Min.X, b.Min.Y+y)
				dOff := y * dst.Stride
				for x := 0; x < w; x++ {
					so := sOff + x*4
					do := dOff + x*4
					sa := sPix[so+3]
					a := float64(sa) / 255.0
					var r, g, bl float64
					if sa > 0 {
						invA := renderInvAlpha255LUT[sa]
						r = clamp01(float64(sPix[so]) * invA)
						g = clamp01(float64(sPix[so+1]) * invA)
						bl = clamp01(float64(sPix[so+2]) * invA)
					}
					for _, op := range batch {
						switch op.Kind {
						case "clrChange":
							if op.ColorFrom != nil && op.ColorTo != nil {
								if op.ColorKeyHigh != nil {
									loR, hiR := math.Min(float64(op.ColorFrom.R), float64(op.ColorKeyHigh.R)), math.Max(float64(op.ColorFrom.R), float64(op.ColorKeyHigh.R))
									loG, hiG := math.Min(float64(op.ColorFrom.G), float64(op.ColorKeyHigh.G)), math.Max(float64(op.ColorFrom.G), float64(op.ColorKeyHigh.G))
									loB, hiB := math.Min(float64(op.ColorFrom.B), float64(op.ColorKeyHigh.B)), math.Max(float64(op.ColorFrom.B), float64(op.ColorKeyHigh.B))
									if r >= loR-0.01 && r <= hiR+0.01 && g >= loG-0.01 && g <= hiG+0.01 && bl >= loB-0.01 && bl <= hiB+0.01 {
										r = clamp01(float64(op.ColorTo.R))
										g = clamp01(float64(op.ColorTo.G))
										bl = clamp01(float64(op.ColorTo.B))
										a = clamp01(a * clamp01(float64(op.ColorTo.A)))
									}
								} else {
									if math.Abs(r-float64(op.ColorFrom.R)) <= 0.08 && math.Abs(g-float64(op.ColorFrom.G)) <= 0.08 && math.Abs(bl-float64(op.ColorFrom.B)) <= 0.08 {
										r = clamp01(float64(op.ColorTo.R))
										g = clamp01(float64(op.ColorTo.G))
										bl = clamp01(float64(op.ColorTo.B))
										a = clamp01(a * clamp01(float64(op.ColorTo.A)))
									}
								}
							}
						case "colorMatrix":
							if op.ColorMatrix != nil {
								cm := *op.ColorMatrix
								nr := clamp01(cm[0]*r + cm[1]*g + cm[2]*bl + cm[3]*a + cm[4])
								ng := clamp01(cm[5]*r + cm[6]*g + cm[7]*bl + cm[8]*a + cm[9])
								nb := clamp01(cm[10]*r + cm[11]*g + cm[12]*bl + cm[13]*a + cm[14])
								na := clamp01(cm[15]*r + cm[16]*g + cm[17]*bl + cm[18]*a + cm[19])
								r, g, bl, a = nr, ng, nb, na
							}
						case "clrRepl":
							if op.Color != nil && a > 1e-6 {
								r = clamp01(float64(op.Color.R))
								g = clamp01(float64(op.Color.G))
								bl = clamp01(float64(op.Color.B))
							}
						case "grayscl":
							l := clamp01(0.2126*r + 0.7152*g + 0.0722*bl)
							r, g, bl = l, l, l
						case "biLevel":
							l := 0.2126*r + 0.7152*g + 0.0722*bl
							if l >= op.Threshold {
								r, g, bl = 1, 1, 1
							} else {
								r, g, bl = 0, 0, 0
							}
						case "lum", "brightnessContrast":
							if op.Contrast != 0 {
								c := math.Max(-0.99, math.Min(0.99, op.Contrast))
								cf := (1.0 + c) / (1.0 - c)
								r = clamp01((r-0.5)*cf + 0.5)
								g = clamp01((g-0.5)*cf + 0.5)
								bl = clamp01((bl-0.5)*cf + 0.5)
							}
							if op.Luminance != 0 {
								r = clamp01(r + op.Luminance)
								g = clamp01(g + op.Luminance)
								bl = clamp01(bl + op.Luminance)
							}
						case "hsl":
							hh, hs, hl := rgbToHSLNorm(r, g, bl)
							r, g, bl = hslNormToRGB(hh+op.HSLHue, clamp01(hs+op.HSLSaturation), clamp01(hl+op.HSLLuminance))
						case "tint":
							if op.Amount != 0 {
								tr, tg, tb := hslNormToRGB(op.HSLHue, 1.0, 0.5)
								t := clamp01(math.Abs(op.Amount))
								if op.Amount > 0 {
									r = clamp01(r*(1-t) + tr*t)
									g = clamp01(g*(1-t) + tg*t)
									bl = clamp01(bl*(1-t) + tb*t)
								} else {
									r = clamp01(r*(1-t) + (1-tr)*t)
									g = clamp01(g*(1-t) + (1-tg)*t)
									bl = clamp01(bl*(1-t) + (1-tb)*t)
								}
							}
						case "saturation":
							l := 0.2126*r + 0.7152*g + 0.0722*bl
							s := math.Max(0, op.HSLSaturation)
							r = clamp01(l + (r-l)*s)
							g = clamp01(l + (g-l)*s)
							bl = clamp01(l + (bl-l)*s)
						case "colorTemperature":
							if op.Amount > 0 {
								rg, gg, bg := colorTempBalanceGains(op.Amount)
								r = clamp01(r * rg)
								g = clamp01(g * gg)
								bl = clamp01(bl * bg)
							}
						case "duotone":
							l := clamp01(0.2126*r + 0.7152*g + 0.0722*bl)
							c0, c1 := op.Duotone[0], op.Duotone[1]
							r = clamp01(float64(c0.R)*(1-l) + float64(c1.R)*l)
							g = clamp01(float64(c0.G)*(1-l) + float64(c1.G)*l)
							bl = clamp01(float64(c0.B)*(1-l) + float64(c1.B)*l)
						case "fillOverlay":
							if op.Color != nil {
								fc := *op.Color
								fa := clamp01(float64(fc.A))
								mr := blendFillOverlayChannel(r, float64(fc.R), op.Blend)
								mg := blendFillOverlayChannel(g, float64(fc.G), op.Blend)
								mb := blendFillOverlayChannel(bl, float64(fc.B), op.Blend)
								r = clamp01(r*(1-fa) + mr*fa)
								g = clamp01(g*(1-fa) + mg*fa)
								bl = clamp01(bl*(1-fa) + mb*fa)
							}
						case "alphaBiLevel":
							if a >= op.Threshold {
								a = 1
							} else {
								a = 0
							}
						case "alphaInv":
							a = clamp01(1.0 - a)
						case "alphaRepl":
							a = clamp01(op.Alpha)
						case "alphaCeiling":
							if a > 0 {
								a = 1
							}
						case "alphaFloor":
							if a < 1 {
								a = 0
							}
						case "alphaModFix":
							a = clamp01(a * sanitizeNonNegFactor(op.Alpha))
						}
					}
					r, g, bl, a = clamp01(r), clamp01(g), clamp01(bl), clamp01(a)
					paByte := uint8(math.Round(a * 255.0))
					aScale := a * 255.0
					dPix[do] = min(paByte, uint8(math.Round(r*aScale)))
					dPix[do+1] = min(paByte, uint8(math.Round(g*aScale)))
					dPix[do+2] = min(paByte, uint8(math.Round(bl*aScale)))
					dPix[do+3] = paByte
				}
			}
			return nil
		})
		if err != nil {
			return nil, err
		}
		return dst, nil
	}
	cur := src
	for i := 0; i < len(ops); {
		if !isSpatialOp(ops[i].Kind) {
			j := i + 1
			for j < len(ops) && !isSpatialOp(ops[j].Kind) {
				j++
			}
			next, err := applyPointBatch(cur, ops[i:j])
			if err != nil {
				return nil, err
			}
			cur = next
			i = j
			continue
		}
		op := ops[i]
		tmp := &SceneImageEffects{}
		switch op.Kind {
		case "blur":
			tmp.BlurRadius = op.Radius
			tmp.BlurGrow = op.Grow
		case "sharpenSoften":
			tmp.HasSharpenSoften = true
			tmp.SharpenSoften = op.Amount
		case "backgroundRemoval":
			tmp.HasBackgroundRemoval = true
			tmp.BackgroundRemovalRect = op.Rect
		case "artistic":
			tmp.ArtisticEffect = op.ArtisticEffect
			tmp.ArtisticTransparency = op.ArtisticTransparency
			tmp.ArtisticRadius = op.ArtisticRadius
			tmp.ArtisticAmount = op.ArtisticAmount
			tmp.ArtisticScale = op.ArtisticScale
			tmp.ArtisticCrackSpace = op.ArtisticCrackSpace
		}
		next, err := applyImageSpatialEffects(ctx, cur, tmp)
		if err != nil {
			return nil, err
		}
		cur = next
		i++
	}
	return cur, nil
}

// applyImageColorEffectsSurface 对gfxgo.Surface优先经256级查表LUT或gfxgo.ColorMatrixFilter多核并行执行色彩与空间特效
// 入参: ctx 取消上下文, src 源gfxgo像素表面, eff 图像色彩特效配置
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
	if err := ctx.Err(); err != nil {
		return nil, nil, err
	}
	if len(eff.Ops) > 0 {
		rgbaSrc := surfaceToRGBA(src)
		if rgbaSrc == nil {
			return src, nil, nil
		}
		out, err := applyImageEffectOps(ctx, rgbaSrc, eff.Ops)
		if err != nil {
			return nil, nil, err
		}
		if rem := residualTopLevelImageEffects(eff); rem != nil {
			out, err = applyImageColorEffectsContext(ctx, out, rem)
			if err != nil {
				return nil, nil, err
			}
		}
		surf, serr := gfxgo.SurfaceFromRGBA(out, gfxgo.SRGB())
		if serr != nil {
			return src, rgbaSrc, serr
		}
		return surf, out, nil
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
		cmSrc := src
		if cmSrc.Format != gfxgo.PixelRGBA8Premul {
			if rgbaSrc := surfaceToRGBA(cmSrc); rgbaSrc != nil {
				if convSurf, serr := gfxgo.SurfaceFromRGBA(rgbaSrc, gfxgo.SRGB()); serr == nil && convSurf != nil {
					cmSrc = convSurf
				}
			}
		}
		outSurf, err := (gfxgo.ColorMatrixFilter{Matrix: mat}).Apply(ctx, cmSrc)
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

// applyImageColorEffectsContext 响应取消上下文对源*image.RGBA执行反预乘色彩与空间特效处理并保留未覆盖顶层字段
// 入参: ctx 取消上下文, src 源预乘RGBA图像, eff 图像色彩特效配置
// 返回: *image.RGBA 处理后的预乘RGBA图像, error 取消或滤镜错误
func applyImageColorEffectsContext(ctx context.Context, src *image.RGBA, eff *SceneImageEffects) (*image.RGBA, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if src == nil || !hasPixelImageEffects(eff) {
		return src, nil
	}
	if len(eff.Ops) > 0 {
		out, err := applyImageEffectOps(ctx, src, eff.Ops)
		if err != nil {
			return nil, err
		}
		if rem := residualTopLevelImageEffects(eff); rem != nil {
			return applyImageColorEffectsContext(ctx, out, rem)
		}
		return out, nil
	}
	isPureLUT := (eff.ColorFrom == nil || eff.ColorTo == nil) && eff.ColorReplace == nil && !eff.Grayscale && !eff.HasBiLevel && !eff.HasDuotone && !hasAdvancedImageEffects(eff)
	if isPureLUT {
		return applyImageColorEffectsLUT(ctx, src, eff)
	}
	if mat, ok := compileImageEffectsColorMatrix(eff); ok {
		if srcSurf, err := gfxgo.SurfaceFromRGBA(src, gfxgo.SRGB()); err == nil && srcSurf != nil {
			outSurf, ferr := (gfxgo.ColorMatrixFilter{Matrix: mat}).Apply(ctx, srcSurf)
			if ferr != nil {
				return nil, ferr
			}
			if outSurf != nil {
				if rgba := surfaceToRGBA(outSurf); rgba != nil {
					return rgba, nil
				}
			}
		}
	}
	return applyImageColorEffectsGeneral(ctx, src, eff)
}

// buildFlippedTileRGBAWithLimits 在校验镜像放大后目标尺寸与像素内存上限后构造DrawingML单轴或双轴镜像无缝瓦片
// 入参: src 源RGBA瓦片图像, flip 平铺镜像模式（x、y或xy）, limits 可选渲染资源上限
// 返回: *image.RGBA 镜像拼接后的RGBA瓦片图像, error 尺寸溢出或超限错误
func buildFlippedTileRGBAWithLimits(src *image.RGBA, flip string, limits *gfxgo.Limits) (*image.RGBA, error) {
	if src == nil || (flip != "x" && flip != "y" && flip != "xy") {
		return src, nil
	}
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	if w <= 0 || h <= 0 {
		return src, nil
	}
	mw, mh := w, h
	if flip == "x" || flip == "xy" {
		if w > math.MaxInt/2 {
			return nil, fmt.Errorf("%w: %w: flipped tile width overflow", ErrLimitExceeded, gfxgo.ErrLimit)
		}
		mw = w * 2
	}
	if flip == "y" || flip == "xy" {
		if h > math.MaxInt/2 {
			return nil, fmt.Errorf("%w: %w: flipped tile height overflow", ErrLimitExceeded, gfxgo.ErrLimit)
		}
		mh = h * 2
	}
	if err := checkBitmapDecodeLimits(mw, mh, limits); err != nil {
		return nil, err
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
	return dst, nil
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

// applySpreadOffset 按pad/repeat/reflect策略将任意实数距离参数折叠至[0,1]区间
// 入参: t 原始采样距离参数, spread 强类型渐变延展模式
// 返回: float64 折叠至[0,1]的采样参数
func applySpreadOffset(t float64, spread gfxgo.SpreadMode) float64 {
	switch spread {
	case gfxgo.SpreadRepeat:
		v := math.Mod(t, 1.0)
		if v < 0 {
			v += 1.0
		}
		return v
	case gfxgo.SpreadReflect:
		v := math.Mod(t, 2.0)
		if v < 0 {
			v += 2.0
		}
		if v > 1.0 {
			v = 2.0 - v
		}
		return clamp01(v)
	default:
		return clamp01(t)
	}
}

// foldGradientAxis 将单轴坐标按tileRect跨度与repeat/mirror镜像规则折叠回主瓦片区间
// 入参: v 原始坐标, minV 瓦片起点, span 瓦片跨度, repeat 是否平铺重复, mirror 是否镜像翻转
// 返回: float64 折叠后的局部坐标
func foldGradientAxis(v, minV, span float64, repeat, mirror bool) float64 {
	if span <= 1e-9 || (!repeat && !mirror) {
		return v
	}
	u := (v - minV) / span
	if mirror {
		m := math.Mod(u, 2.0)
		if m < 0 {
			m += 2.0
		}
		if m > 1.0 {
			m = 2.0 - m
		}
		return minV + m*span
	}
	m := math.Mod(u, 1.0)
	if m < 0 {
		m += 1.0
	}
	return minV + m*span
}

// foldLinearGradPoint 按TileRect与正交轴GradientFlip镜像规则将采样点折叠回线性渐变主域
// 入参: pt 原始采样点, bounds 渐变区域包围盒, tileRect 可选瓦片矩形, hasTile 是否启用TileRect平铺, mirrorX 是否沿X轴镜像, mirrorY 是否沿Y轴镜像
// 返回: gfxgo.Point 折叠后的采样点
func foldLinearGradPoint(pt gfxgo.Point, bounds, tileRect gfxgo.Rect, hasTile, mirrorX, mirrorY bool) gfxgo.Point {
	if hasTile {
		fx := foldGradientAxis(pt.X, tileRect.Min.X, tileRect.Width(), !mirrorX, mirrorX)
		fy := foldGradientAxis(pt.Y, tileRect.Min.Y, tileRect.Height(), !mirrorY, mirrorY)
		return gfxgo.Pt(fx, fy)
	}
	px, py := pt.X, pt.Y
	if mirrorX && bounds.Width() > 1e-6 {
		halfW := bounds.Width() * 0.5
		fx := foldGradientAxis(pt.X, bounds.Min.X, halfW, false, true)
		px = bounds.Min.X + (fx-bounds.Min.X)*2.0
	}
	if mirrorY && bounds.Height() > 1e-6 {
		halfH := bounds.Height() * 0.5
		fy := foldGradientAxis(pt.Y, bounds.Min.Y, halfH, false, true)
		py = bounds.Min.Y + (fy-bounds.Min.Y)*2.0
	}
	return gfxgo.Pt(px, py)
}

// flattenOutlineSegments 将任意矢量路径展平为用于轮廓距离场采样的闭合或开放折线段切片
// 入参: p 目标矢量路径
// 返回: [][4]float64 展平后的折线段列表(x0,y0,x1,y1)
func flattenOutlineSegments(p gfxgo.Path) [][4]float64 {
	if p.Empty() {
		return nil
	}
	flat := p.Flatten(0.5)
	var segs [][4]float64
	var cur, start gfxgo.Point
	hasCur := false
	addSeg := func(a, b gfxgo.Point) {
		if math.Hypot(b.X-a.X, b.Y-a.Y) > 1e-5 {
			segs = append(segs, [4]float64{a.X, a.Y, b.X, b.Y})
		}
	}
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			if hasCur && cur.Dist(start) > 1e-5 {
				addSeg(cur, start)
			}
			cur = seg.P0
			start = seg.P0
			hasCur = true
		case gfxgo.VerbLine:
			if hasCur {
				addSeg(cur, seg.P0)
			} else {
				start = seg.P0
				hasCur = true
			}
			cur = seg.P0
		case gfxgo.VerbClose:
			if hasCur {
				addSeg(cur, start)
				cur = start
				hasCur = false
			}
		}
	}
	if hasCur && cur.Dist(start) > 1e-5 {
		addSeg(cur, start)
	}
	return segs
}

// buildPathGradientPaint 通过gfxgo.ShaderPaint精确求值矩形、椭圆与基于真实矢量路径轮廓采样距离场的路径渐变（支持TileRect、Spread与GradientFlip镜像平铺）
// 入参: p 路径渐变场景画刷, shapePath 可选真实矢量轮廓路径（用于path="shape"贴合距离场）
// 返回: gfxgo.Paint 着色器画刷
func buildPathGradientPaint(p ScenePaint, shapePath *gfxgo.Path) gfxgo.Paint {
	if len(p.Stops) == 0 {
		return gfxgo.Solid(gfxgo.Transparent)
	}
	stops := make([]SceneGradientStop, len(p.Stops))
	copy(stops, p.Stops)
	sort.SliceStable(stops, func(i, j int) bool {
		return stops[i].Offset < stops[j].Offset
	})
	b := p.Bounds
	if b.Empty() && shapePath != nil && !shapePath.Empty() {
		b = shapePath.Bounds()
	}
	if b.Empty() {
		b = gfxgo.RectXYWH(0, 0, 1, 1)
	}
	tile := b
	hasTile := !p.TileRect.Empty() && p.TileRect.Width() > 1e-6 && p.TileRect.Height() > 1e-6
	if hasTile {
		tile = p.TileRect
	}
	bw, bh := tile.Width(), tile.Height()
	l, t, r, bot := p.FillToRect[0], p.FillToRect[1], p.FillToRect[2], p.FillToRect[3]
	if l == 0 && t == 0 && r == 0 && bot == 0 {
		l, t, r, bot = 0.5, 0.5, 0.5, 0.5
	}
	fx0 := tile.Min.X + bw*l
	fy0 := tile.Min.Y + bh*t
	fx1 := tile.Max.X - bw*r
	fy1 := tile.Max.Y - bh*bot
	if fx0 > fx1 {
		fx0, fx1 = fx1, fx0
	}
	if fy0 > fy1 {
		fy0, fy1 = fy1, fy0
	}
	flipMode := strings.ToLower(strings.TrimSpace(p.GradientFlip))
	mirrorX := flipMode == "x" || flipMode == "xy"
	mirrorY := flipMode == "y" || flipMode == "xy"
	repeatX := hasTile && !mirrorX
	repeatY := hasTile && !mirrorY
	spread := p.Spread
	foldPt := func(pt gfxgo.Point) gfxgo.Point {
		if hasTile || mirrorX || mirrorY {
			spanX, spanY := bw, bh
			minX, minY := tile.Min.X, tile.Min.Y
			if !hasTile {
				if mirrorX {
					spanX = bw * 0.5
				}
				if mirrorY {
					spanY = bh * 0.5
				}
			}
			px := foldGradientAxis(pt.X, minX, spanX, repeatX, mirrorX)
			py := foldGradientAxis(pt.Y, minY, spanY, repeatY, mirrorY)
			if !hasTile {
				if mirrorX && spanX > 1e-9 {
					px = tile.Min.X + (px-minX)*2.0
				}
				if mirrorY && spanY > 1e-9 {
					py = tile.Min.Y + (py-minY)*2.0
				}
			}
			return gfxgo.Pt(px, py)
		}
		return pt
	}
	pathType := strings.ToLower(strings.TrimSpace(p.PathType))
	if pathType == "circle" || (pathType == "" && p.Kind == ScenePaintRadial) {
		cx := 0.5 * (fx0 + fx1)
		cy := 0.5 * (fy0 + fy1)
		irx := 0.5 * (fx1 - fx0)
		iry := 0.5 * (fy1 - fy0)
		orx := math.Max(cx-tile.Min.X, tile.Max.X-cx)
		ory := math.Max(cy-tile.Min.Y, tile.Max.Y-cy)
		if orx <= 1e-6 {
			orx = 1
		}
		if ory <= 1e-6 {
			ory = 1
		}
		hasInner := irx > 1e-4 || iry > 1e-4
		return gfxgo.ShaderPaint(func(rawPt gfxgo.Point) gfxgo.Color {
			pt := foldPt(rawPt)
			vx := pt.X - cx
			vy := pt.Y - cy
			if !hasInner {
				dist := math.Hypot(vx/orx, vy/ory)
				return sampleSceneStops(stops, applySpreadOffset(dist, spread))
			}
			ix := math.Max(irx, 1e-6)
			iy := math.Max(iry, 1e-6)
			if irx <= 1e-4 {
				ix = iy * (orx / ory)
			}
			if iry <= 1e-4 {
				iy = ix * (ory / orx)
			}
			inD := math.Hypot(vx/ix, vy/iy)
			if inD <= 1.0 {
				return sampleSceneStops(stops, 0)
			}
			outD := math.Hypot(vx/orx, vy/ory)
			denom := math.Max(1.0-outD/inD, 1e-6)
			dist := (outD - outD/inD) / denom
			return sampleSceneStops(stops, applySpreadOffset(dist, spread))
		}, gfxgo.Identity())
	}
	if pathType == "shape" && shapePath != nil && !shapePath.Empty() {
		segs := flattenOutlineSegments(*shapePath)
		if len(segs) >= 3 {
			return gfxgo.ShaderPaint(func(rawPt gfxgo.Point) gfxgo.Color {
				pt := foldPt(rawPt)
				qx := math.Max(fx0, math.Min(fx1, pt.X))
				qy := math.Max(fy0, math.Min(fy1, pt.Y))
				dx := pt.X - qx
				dy := pt.Y - qy
				dFocus := math.Hypot(dx, dy)
				if dFocus <= 1e-6 {
					return sampleSceneStops(stops, 0)
				}
				ux, uy := dx/dFocus, dy/dFocus
				bestRay := math.Inf(1)
				minEdgeSq := math.Inf(1)
				for _, s := range segs {
					ax, ay, bx, by := s[0], s[1], s[2], s[3]
					ex, ey := bx-ax, by-ay
					segLenSq := ex*ex + ey*ey
					if segLenSq > 1e-12 {
						proj := ((pt.X-ax)*ex + (pt.Y-ay)*ey) / segLenSq
						if proj < 0 {
							proj = 0
						} else if proj > 1 {
							proj = 1
						}
						px, py := ax+ex*proj, ay+ey*proj
						dsq := (pt.X-px)*(pt.X-px) + (pt.Y-py)*(pt.Y-py)
						if dsq < minEdgeSq {
							minEdgeSq = dsq
						}
					}
					denom := ux*ey - uy*ex
					if math.Abs(denom) > 1e-9 {
						ox, oy := ax-qx, ay-qy
						tRay := (ox*ey - oy*ex) / denom
						uSeg := (ox*uy - oy*ux) / denom
						if tRay > 1e-6 && uSeg >= -1e-5 && uSeg <= 1.0+1e-5 && tRay < bestRay {
							bestRay = tRay
						}
					}
				}
				var dist float64
				if !math.IsInf(bestRay, 1) && bestRay >= dFocus*0.98 {
					dist = dFocus / bestRay
				} else {
					dEdge := math.Sqrt(math.Max(minEdgeSq, 0))
					dist = dFocus / math.Max(dFocus+dEdge, 1e-6)
				}
				return sampleSceneStops(stops, applySpreadOffset(dist, spread))
			}, gfxgo.Identity())
		}
	}
	dLeft := math.Max(fx0-tile.Min.X, 1e-6)
	dRight := math.Max(tile.Max.X-fx1, 1e-6)
	dTop := math.Max(fy0-tile.Min.Y, 1e-6)
	dBot := math.Max(tile.Max.Y-fy1, 1e-6)
	isShape := pathType == "shape"
	return gfxgo.ShaderPaint(func(rawPt gfxgo.Point) gfxgo.Color {
		pt := foldPt(rawPt)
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
		var dist float64
		if isShape {
			cdx := clamp01(dx)
			cdy := clamp01(dy)
			dist = cdx + cdy - cdx*cdy
		} else {
			dist = math.Max(dx, dy)
		}
		return sampleSceneStops(stops, applySpreadOffset(dist, spread))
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

// colrCompositeToGFXBlend 将OpenType COLR v1强类型复合模式映射为gfxgo混合模式
// 入参: mode COLR v1复合模式枚举
// 返回: gfxgo.BlendMode 对应的图形混合模式
func colrCompositeToGFXBlend(mode ColorGlyphCompositeMode) gfxgo.BlendMode {
	switch mode {
	case ColorGlyphCompositeClear:
		return gfxgo.BlendClear
	case ColorGlyphCompositeSrc:
		return gfxgo.BlendSrc
	case ColorGlyphCompositeDest:
		return gfxgo.BlendDst
	case ColorGlyphCompositeSrcOver:
		return gfxgo.BlendNormal
	case ColorGlyphCompositeDestOver:
		return gfxgo.BlendDstOver
	case ColorGlyphCompositeSrcIn:
		return gfxgo.BlendSrcIn
	case ColorGlyphCompositeDestIn:
		return gfxgo.BlendDstIn
	case ColorGlyphCompositeSrcOut:
		return gfxgo.BlendSrcOut
	case ColorGlyphCompositeDestOut:
		return gfxgo.BlendDstOut
	case ColorGlyphCompositeSrcAtop:
		return gfxgo.BlendSrcAtop
	case ColorGlyphCompositeDestAtop:
		return gfxgo.BlendDstAtop
	case ColorGlyphCompositeXOR:
		return gfxgo.BlendXor
	case ColorGlyphCompositePlus:
		return gfxgo.BlendPlus
	case ColorGlyphCompositeScreen:
		return gfxgo.BlendScreen
	case ColorGlyphCompositeOverlay:
		return gfxgo.BlendOverlay
	case ColorGlyphCompositeDarken:
		return gfxgo.BlendDarken
	case ColorGlyphCompositeLighten:
		return gfxgo.BlendLighten
	case ColorGlyphCompositeColorDodge:
		return gfxgo.BlendColorDodge
	case ColorGlyphCompositeColorBurn:
		return gfxgo.BlendColorBurn
	case ColorGlyphCompositeHardLight:
		return gfxgo.BlendHardLight
	case ColorGlyphCompositeSoftLight:
		return gfxgo.BlendSoftLight
	case ColorGlyphCompositeDifference:
		return gfxgo.BlendDifference
	case ColorGlyphCompositeExclusion:
		return gfxgo.BlendExclusion
	case ColorGlyphCompositeMultiply:
		return gfxgo.BlendMultiply
	case ColorGlyphCompositeHue:
		return gfxgo.BlendHue
	case ColorGlyphCompositeSaturation:
		return gfxgo.BlendSaturation
	case ColorGlyphCompositeColor:
		return gfxgo.BlendColor
	case ColorGlyphCompositeLuminosity:
		return gfxgo.BlendLuminosity
	default:
		return gfxgo.BlendNormal
	}
}

// colrCompositeToSVGBlend 将OpenType COLR v1强类型复合模式映射为CSS/SVG mix-blend-mode名称
// 入参: mode COLR v1复合模式枚举
// 返回: string 对应CSS混合模式名，默认返回空串
func colrCompositeToSVGBlend(mode ColorGlyphCompositeMode) string {
	switch mode {
	case ColorGlyphCompositeScreen:
		return "screen"
	case ColorGlyphCompositeOverlay:
		return "overlay"
	case ColorGlyphCompositeDarken:
		return "darken"
	case ColorGlyphCompositeLighten:
		return "lighten"
	case ColorGlyphCompositeColorDodge:
		return "color-dodge"
	case ColorGlyphCompositeColorBurn:
		return "color-burn"
	case ColorGlyphCompositeHardLight:
		return "hard-light"
	case ColorGlyphCompositeSoftLight:
		return "soft-light"
	case ColorGlyphCompositeDifference:
		return "difference"
	case ColorGlyphCompositeExclusion:
		return "exclusion"
	case ColorGlyphCompositeMultiply:
		return "multiply"
	case ColorGlyphCompositeHue:
		return "hue"
	case ColorGlyphCompositeSaturation:
		return "saturation"
	case ColorGlyphCompositeColor:
		return "color"
	case ColorGlyphCompositeLuminosity:
		return "luminosity"
	default:
		return ""
	}
}

// gfxBlendToSVGBlend 将gfxgo.BlendMode映射为CSS/SVG mix-blend-mode名称
// 入参: mode gfxgo图形混合模式
// 返回: string 对应CSS混合模式名，普通混合返回空串
func gfxBlendToSVGBlend(mode gfxgo.BlendMode) string {
	switch mode {
	case gfxgo.BlendMultiply:
		return "multiply"
	case gfxgo.BlendScreen:
		return "screen"
	case gfxgo.BlendOverlay:
		return "overlay"
	case gfxgo.BlendDarken:
		return "darken"
	case gfxgo.BlendLighten:
		return "lighten"
	case gfxgo.BlendColorDodge:
		return "color-dodge"
	case gfxgo.BlendColorBurn:
		return "color-burn"
	case gfxgo.BlendHardLight:
		return "hard-light"
	case gfxgo.BlendSoftLight:
		return "soft-light"
	case gfxgo.BlendDifference:
		return "difference"
	case gfxgo.BlendExclusion:
		return "exclusion"
	case gfxgo.BlendHue:
		return "hue"
	case gfxgo.BlendSaturation:
		return "saturation"
	case gfxgo.BlendColor:
		return "color"
	case gfxgo.BlendLuminosity:
		return "luminosity"
	default:
		return ""
	}
}

// sceneLineEndToDML 将公开SceneLineEnd转换为内部DrawingML线条端点规格
// 入参: e 公开场景线条端点规格指针
// 返回: dmlLineEnd 内部DrawingML端点规格
func sceneLineEndToDML(e *SceneLineEnd) dmlLineEnd {
	if e == nil {
		return dmlLineEnd{}
	}
	return dmlLineEnd{Type: e.Type, Width: e.Width, Length: e.Length}
}

// resolveSceneStrokeArrowSpec 为带HeadEnd或TailEnd的开放路径计算端点回缩后主路径与箭头几何列表
// 入参: p 原始矢量路径, st 场景描边规格
// 返回: gfxgo.Path 端头回缩后主路径, []sceneStrokeArrow 需渲染的起止箭头列表
func resolveSceneStrokeArrowSpec(p gfxgo.Path, st *SceneStroke) (gfxgo.Path, []sceneStrokeArrow) {
	if st == nil || (st.HeadEnd == nil && st.TailEnd == nil) {
		return p, nil
	}
	head := sceneLineEndToDML(st.HeadEnd)
	tail := sceneLineEndToDML(st.TailEnd)
	hasHead := isArrowLineEnd(head)
	hasTail := isArrowLineEnd(tail)
	if (!hasHead && !hasTail) || pathHasClosedSubpath(p) {
		return p, nil
	}
	headTip, headDir, tailTip, tailDir, ok := pathEndTangents(p)
	if !ok {
		return p, nil
	}
	headTrim, tailTrim := 0.0, 0.0
	if hasHead {
		headTrim = arrowShortenLength(head, st.Width)
	}
	if hasTail {
		tailTrim = arrowShortenLength(tail, st.Width)
	}
	trimmed := p
	if headTrim > 0 || tailTrim > 0 {
		trimmed = trimOpenPathEnds(p, headTrim, tailTrim)
	}
	arrows := make([]sceneStrokeArrow, 0, 2)
	if hasHead {
		if ap, strokeOnly := buildLineArrowHeadEx(headTip, headDir, head, st.Width); !ap.Empty() {
			arrows = append(arrows, sceneStrokeArrow{path: ap, strokeOnly: strokeOnly})
		}
	}
	if hasTail {
		if ap, strokeOnly := buildLineArrowHeadEx(tailTip, tailDir, tail, st.Width); !ap.Empty() {
			arrows = append(arrows, sceneStrokeArrow{path: ap, strokeOnly: strokeOnly})
		}
	}
	return trimmed, arrows
}

// scenePaintRepresentativeColor 提取非纯色或纯色ScenePaint用于描边类文本装饰的代表色
// 入参: p 场景画刷指针
// 返回: gfxgo.Color 代表颜色值, bool 是否提取到可见代表色
func scenePaintRepresentativeColor(p *ScenePaint) (gfxgo.Color, bool) {
	if p == nil || p.Kind == ScenePaintNone {
		return gfxgo.Color{}, false
	}
	switch p.Kind {
	case ScenePaintSolid, ScenePaintPattern:
		if p.Color.A > 1e-6 {
			return p.Color, true
		}
	case ScenePaintLinear, ScenePaintRadial, ScenePaintSweep, ScenePaintPathGradient:
		for _, s := range p.Stops {
			if s.Color.A > 1e-6 {
				return s.Color, true
			}
		}
		if p.Color.A > 1e-6 {
			return p.Color, true
		}
	}
	return gfxgo.Color{}, false
}

// svgMatrixHasLinearTransform 判断仿射矩阵是否包含非纯平移的旋转、缩放、错切或翻转线性变换
// 入参: m 仿射变换矩阵
// 返回: bool 是否含非单位线性变换分量
func svgMatrixHasLinearTransform(m gfxgo.Matrix) bool {
	if m.IsZero() || m.IsIdentity() {
		return false
	}
	p := m.AffineParams()
	return math.Abs(p[0]-1) > 1e-4 || math.Abs(p[1]) > 1e-4 || math.Abs(p[2]) > 1e-4 || math.Abs(p[3]-1) > 1e-4
}

// hasOuterShadowGeomTransform 判断外阴影是否启用非单位缩放、错切或透视预设几何变换
// 入参: sh 外阴影效果参数
// 返回: bool 是否含缩放、错切或透视几何变换
func hasOuterShadowGeomTransform(sh *SceneEffect) bool {
	if sh == nil {
		return false
	}
	sx, sy := sh.ScaleX, sh.ScaleY
	return (sx != 0 && math.Abs(sx-1) > 1e-4) || (sy != 0 && math.Abs(sy-1) > 1e-4) || math.Abs(sh.SkewX) > 1e-4 || math.Abs(sh.SkewY) > 1e-4 || sh.Preset != ""
}

// svgNeedsWorldEffects 判断SVG导出时是否需在世界空间包裹元素以使旋转阴影与缩放滤镜与光栅路径严格一致
// 入参: eff 视觉效果集合, localMat 元素局部变换矩阵
// 返回: bool 是否需要通过writeWithSVGEffects在世界空间渲染效果
func svgNeedsWorldEffects(eff *SceneEffects, localMat gfxgo.Matrix) bool {
	if !hasActiveEffects(eff) {
		return false
	}
	return eff.Reflection != nil || hasOuterShadowGeomTransform(eff.OuterShadow) || svgMatrixHasLinearTransform(localMat)
}

// resolvePNGCompressionLevel 将RenderOptions.PNGCompressionLevel规范化为gfxgo可接受的无损PNG压缩级别
// 入参: level 调用方配置的压缩级别（0与-1采用默认级别5，-2表示无压缩Stored块，1..9原样透传）
// 返回: int 规范化后的PNG压缩级别
func resolvePNGCompressionLevel(level int) int {
	if level == gfxgo.PNGNoCompression {
		return gfxgo.PNGNoCompression
	}
	if level <= 0 {
		return 5
	}
	if level > 9 {
		return 9
	}
	return level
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

// computeShadowTransformMatrix 计算带对齐锚点、ScaleX/ScaleY缩放、SkewX/SkewY错切、RotateWithShape旋转与prstShdw透视投影的外阴影变换矩阵
// 入参: sh 外阴影效果参数, bounds 本体世界空间包围盒, localMat 图形局部变换矩阵, distScale 阴影距离缩放倍率
// 返回: gfxgo.Matrix 外阴影变换矩阵, bool 是否存在非单位平移、缩放、错切或透视变换
func computeShadowTransformMatrix(sh *SceneEffect, bounds gfxgo.Rect, localMat gfxgo.Matrix, distScale float64) (gfxgo.Matrix, bool) {
	if sh == nil {
		return gfxgo.Identity(), false
	}
	if distScale <= 0 {
		distScale = 1
	}
	effDir := sh.Direction
	if sh.RotateWithShape == nil || *sh.RotateWithShape {
		effDir += matrixRotationDeg(localMat)
	}
	rad := effDir * math.Pi / 180.0
	dx := sh.Distance * distScale * math.Cos(rad)
	dy := sh.Distance * distScale * math.Sin(rad)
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
		ax, ay := resolveAnchorPoint(bounds, sh.Align, "b")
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

// computeReflectionTransformMatrix 按倒影方向、距离、缩放、错切、随形旋转与对齐锚点计算完整倒影变换矩阵与倒影包围盒
// 入参: rf 倒影效果参数, bounds 本体世界空间包围盒, localMat 对象局部变换矩阵, distScale 距离缩放倍率
// 返回: gfxgo.Matrix 倒影几何变换矩阵, gfxgo.Rect 倒影覆盖包围盒
func computeReflectionTransformMatrix(rf *SceneEffect, bounds gfxgo.Rect, localMat gfxgo.Matrix, distScale float64) (gfxgo.Matrix, gfxgo.Rect) {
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
	rotDeg := 0.0
	if rf.RotateWithShape != nil && *rf.RotateWithShape {
		rotDeg = matrixRotationDeg(localMat)
	}
	dir := rf.Direction
	if dir == 0 && rf.Distance > 0 {
		dir = 90.0
	}
	dir += rotDeg
	rad := dir * math.Pi / 180.0
	dx := rf.Distance * distScale * math.Cos(rad)
	dy := rf.Distance * distScale * math.Sin(rad)
	ax, ay := resolveAnchorPoint(bounds, rf.Align, "b")
	localT := gfxgo.Identity()
	if math.Abs(rf.SkewX) > 1e-4 || math.Abs(rf.SkewY) > 1e-4 {
		kx := math.Tan(math.Max(-80, math.Min(80, rf.SkewX)) * math.Pi / 180.0)
		ky := math.Tan(math.Max(-80, math.Min(80, rf.SkewY)) * math.Pi / 180.0)
		localT = localT.Mul(gfxgo.Skew(kx, ky))
	}
	localT = localT.Mul(gfxgo.Scale(sx, sy))
	if math.Abs(rotDeg) > 1e-4 {
		rotRad := rotDeg * math.Pi / 180.0
		c := bounds.Center()
		hw, hh := bounds.Width()*0.5, bounds.Height()*0.5
		ux, uy := 0.0, 0.0
		if hw > 1e-9 {
			ux = (ax - c.X) / hw
		}
		if hh > 1e-9 {
			uy = (ay - c.Y) / hh
		}
		cs, sn := math.Cos(rotRad), math.Sin(rotRad)
		ax = c.X + (ux*cs-uy*sn)*hw
		ay = c.Y + (ux*sn+uy*cs)*hh
		localT = gfxgo.Rotate(rotRad).Mul(localT).Mul(gfxgo.Rotate(-rotRad))
	}
	mat := gfxgo.Translate(dx, dy).Mul(gfxgo.Translate(ax, ay)).Mul(localT).Mul(gfxgo.Translate(-ax, -ay))
	return mat, transformRectBounds(bounds, mat)
}

// computeReflectionGradientLine 按FadeDirection角度、随形旋转与StartPosition/EndPosition起止位置在倒影包围盒内求解渐变渐隐起止点与色标偏移
// 入参: bounds 倒影覆盖包围盒, rf 倒影效果参数, localMat 对象局部变换矩阵
// 返回: p0 渐变起点, p1 渐变终点, StartPosition 起始色标位置, EndPosition 终止色标位置
func computeReflectionGradientLine(bounds gfxgo.Rect, rf *SceneEffect, localMat gfxgo.Matrix) (gfxgo.Point, gfxgo.Point, float64, float64) {
	fadeDir := rf.FadeDirection
	if !rf.HasFadeDirection && fadeDir == 0 {
		fadeDir = 90.0
	}
	if rf.RotateWithShape != nil && *rf.RotateWithShape {
		fadeDir += matrixRotationDeg(localMat)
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
	stPos := clamp01(rf.StartPosition)
	endPos := rf.EndPosition
	if !rf.HasEndPosition && endPos == 0 {
		endPos = 1.0
	}
	endPos = clamp01(endPos)
	if endPos < stPos {
		endPos = stPos
	}
	return p0, p1, stPos, endPos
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
		if a[0]*a[3]-a[1]*a[2] < 0 {
			cp.StartAngle = rot - src.EndAngle
			cp.EndAngle = rot - src.StartAngle
			for i, j := 0, len(cp.Stops)-1; i <= j; i, j = i+1, j-1 {
				si, sj := cp.Stops[i], cp.Stops[j]
				si.Offset = 1 - si.Offset
				sj.Offset = 1 - sj.Offset
				cp.Stops[i], cp.Stops[j] = sj, si
			}
		} else {
			cp.StartAngle = src.StartAngle + rot
			cp.EndAngle = src.EndAngle + rot
		}
	}
	return &cp
}

// scenePaintToGFX 将场景画刷转换为gfxgo.Paint着色器（支持纯色、线性、径向、扫描、路径渐变、图案与图片纹理）
// 入参: ctx 取消上下文, p 场景画刷配置, imgCache 共享图像与图案解码缓存
// 返回: gfxgo.Paint 对应的gfxgo着色器画刷
func scenePaintToGFX(ctx context.Context, p ScenePaint, imgCache *renderImageCache) gfxgo.Paint {
	return scenePaintToGFXForPath(ctx, p, nil, imgCache)
}

// sampleHomographyPaint 使用gfxgo.ShaderPaint对前表面矢量渐变、图案或图像纹理执行精确逆透视单应映射采样
// 入参: ctx 取消上下文, p 带Homography透视矩阵的场景画刷, shapePath 可选投影后的矢量轮廓路径, imgCache 共享图像缓存
// 返回: gfxgo.Paint 透视映射后的着色器画刷, bool 是否成功构造透视着色器
func sampleHomographyPaint(ctx context.Context, p ScenePaint, shapePath *gfxgo.Path, imgCache *renderImageCache) (gfxgo.Paint, bool) {
	return sampleHomographyPaintCore(ctx, p, shapePath, imgCache, nil, 1.0, nil, nil, nil)
}

// sampleHomographyPaintCore 携带字体目录、缩放倍率、限额、诊断回调与错误回传槽对透视单应画刷执行精确逆映射采样
// 入参: ctx 取消上下文, p 带Homography透视矩阵的场景画刷, shapePath 可选投影后的矢量轮廓路径, imgCache 共享图像缓存, fonts 字体目录, scale 像素缩放倍率, limits 可选资源限额, warn 可选诊断回调, errOut 可选错误回传槽
// 返回: gfxgo.Paint 透视映射后的着色器画刷, bool 是否成功构造透视着色器
func sampleHomographyPaintCore(ctx context.Context, p ScenePaint, shapePath *gfxgo.Path, imgCache *renderImageCache, fonts *fontCatalog, scale float64, limits *gfxgo.Limits, warn WarningFunc, errOut *error) (gfxgo.Paint, bool) {
	if p.Homography == nil || p.Homography.IsZero() || p.Homography.IsIdentity() {
		return gfxgo.Paint{}, false
	}
	invH, ok := p.Homography.Invert()
	if !ok {
		return gfxgo.Paint{}, false
	}
	base := p
	base.Homography = nil
	var unprojPath *gfxgo.Path
	if shapePath != nil && !shapePath.Empty() {
		up := shapePath.Transform(invH)
		unprojPath = &up
	}
	switch base.Kind {
	case ScenePaintLinear:
		if len(base.Stops) == 0 {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		stops := make([]SceneGradientStop, len(base.Stops))
		copy(stops, base.Stops)
		sort.SliceStable(stops, func(i, j int) bool {
			return stops[i].Offset < stops[j].Offset
		})
		vx, vy := base.End.X-base.Start.X, base.End.Y-base.Start.Y
		lenSq := vx*vx + vy*vy
		if lenSq <= 1e-12 {
			return gfxgo.Solid(stops[0].Color), true
		}
		spread := base.Spread
		flipMode := strings.ToLower(strings.TrimSpace(base.GradientFlip))
		hasTile := !base.TileRect.Empty() && base.TileRect.Width() > 1e-6 && base.TileRect.Height() > 1e-6
		tile := base.TileRect
		mirrorX := flipMode == "x" || flipMode == "xy"
		mirrorY := flipMode == "y" || flipMode == "xy"
		foldB := base.Bounds
		if foldB.Empty() && unprojPath != nil && !unprojPath.Empty() {
			foldB = unprojPath.Bounds()
		}
		if foldB.Empty() {
			foldB = normalizeRectBounds(base.Start.X, base.Start.Y, base.End.X, base.End.Y)
		}
		doFold := hasTile || (mirrorX && foldB.Width() > 1e-6) || (mirrorY && foldB.Height() > 1e-6)
		return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
			sp := invH.TransformPoint(pt)
			if doFold {
				sp = foldLinearGradPoint(sp, foldB, tile, hasTile, mirrorX, mirrorY)
				t := ((sp.X-base.Start.X)*vx + (sp.Y-base.Start.Y)*vy) / lenSq
				return sampleSceneStops(stops, clamp01(t))
			}
			t := ((sp.X-base.Start.X)*vx + (sp.Y-base.Start.Y)*vy) / lenSq
			return sampleSceneStops(stops, applySpreadOffset(t, spread))
		}, gfxgo.Identity()), true
	case ScenePaintRadial:
		if strings.EqualFold(base.PathType, "circle") && !base.Bounds.Empty() {
			inner := buildPathGradientPaint(base, unprojPath)
			if inner.Shader != nil && inner.Shader.Sample != nil {
				fn := inner.Shader.Sample
				return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
					return fn(invH.TransformPoint(pt))
				}, gfxgo.Identity()), true
			}
		}
		if len(base.Stops) == 0 {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		stops := make([]SceneGradientStop, len(base.Stops))
		copy(stops, base.Stops)
		sort.SliceStable(stops, func(i, j int) bool {
			return stops[i].Offset < stops[j].Offset
		})
		r := base.Radius
		if r <= 1e-6 {
			r = 1
		}
		spread := base.Spread
		return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
			sp := invH.TransformPoint(pt)
			dist := sp.Dist(base.Start) / r
			return sampleSceneStops(stops, applySpreadOffset(dist, spread))
		}, gfxgo.Identity()), true
	case ScenePaintPathGradient:
		inner := buildPathGradientPaint(base, unprojPath)
		if inner.Shader != nil && inner.Shader.Sample != nil {
			fn := inner.Shader.Sample
			return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
				return fn(invH.TransformPoint(pt))
			}, gfxgo.Identity()), true
		}
		return inner, true
	case ScenePaintSweep:
		if len(base.Stops) == 0 {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		stops := make([]SceneGradientStop, len(base.Stops))
		copy(stops, base.Stops)
		sort.SliceStable(stops, func(i, j int) bool {
			return stops[i].Offset < stops[j].Offset
		})
		span := base.EndAngle - base.StartAngle
		if !isFiniteFloat(base.StartAngle) || !isFiniteFloat(base.EndAngle) || math.Abs(span) <= 1e-12 {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		spread := base.Spread
		return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
			sp := invH.TransformPoint(pt)
			const twoPi = 2 * math.Pi
			ang := math.Atan2(sp.Y-base.Start.Y, sp.X-base.Start.X) - base.StartAngle
			effSpan := span
			if effSpan < 0 {
				ang = -ang
				effSpan = -effSpan
			}
			ang = math.Mod(ang, twoPi)
			if ang < 0 {
				ang += twoPi
				if ang >= twoPi {
					ang = 0
				}
			}
			t := ang / effSpan
			if spread == gfxgo.SpreadNone && (t < 0 || t > 1) {
				return gfxgo.Transparent
			}
			return sampleSceneStops(stops, applySpreadOffset(t, spread))
		}, gfxgo.Identity()), true
	case ScenePaintPattern:
		bits, ok := PatternBits(base.Pattern)
		if !ok {
			bits = dmlPatternBits["pct50"]
		}
		fg, bg := base.Color, base.BackgroundColor
		return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
			sp := invH.TransformPoint(pt)
			ix := int(math.Floor(sp.X/0.75)) & 7
			iy := int(math.Floor(sp.Y/0.75)) & 7
			if (bits[iy]>>(7-uint(ix)))&1 != 0 {
				return fg
			}
			return bg
		}, gfxgo.Identity()), true
	case ScenePaintImage:
		if len(base.ImageData) == 0 {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		if imgCache == nil {
			imgCache = newRenderImageCache()
		}
		bm, natPxW, natPxH, err := loadScenePaintBitmap(ctx, base, unprojPath, imgCache, fonts, scale, limits, warn)
		if err != nil || bm == nil {
			if err != nil && errOut != nil && *errOut == nil && (isContextCancelErr(err, ctx) || errors.Is(err, ErrLimitExceeded) || errors.Is(err, gfxgo.ErrLimit)) {
				*errOut = err
			}
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		rgba := bm.ensureRGBA()
		if rgba == nil {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		b := base.Bounds
		if b.Empty() && unprojPath != nil && !unprojPath.Empty() {
			b = unprojPath.Bounds()
		}
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, float64(rgba.Bounds().Dx()), float64(rgba.Bounds().Dy()))
		}
		drawRect, _ := computeImageCropRect(b, base.Crop)
		iw, ih := rgba.Bounds().Dx(), rgba.Bounds().Dy()
		if iw <= 0 || ih <= 0 || (!base.Tile && (drawRect.Width() <= 1e-6 || drawRect.Height() <= 1e-6)) {
			return gfxgo.Solid(gfxgo.Transparent), true
		}
		pix, minX, minY := rgba.Pix, rgba.Bounds().Min.X, rgba.Bounds().Min.Y
		mirrorX := base.Tile && (base.TileFlip == "x" || base.TileFlip == "xy")
		mirrorY := base.Tile && (base.TileFlip == "y" || base.TileFlip == "xy")
		var tileOX, tileOY, tileW, tileH float64
		if base.Tile {
			tileOX, tileOY, tileW, tileH, _, _ = computeTilePatternBox(b, natPxW, natPxH, base.TileScaleX, base.TileScaleY, base.TileOffsetX, base.TileOffsetY, base.TileAlign)
		}
		wrapIdx := func(idx, limit int, tile, mirror bool) int {
			if limit <= 1 {
				return 0
			}
			if !tile {
				if idx < 0 {
					return 0
				}
				if idx >= limit {
					return limit - 1
				}
				return idx
			}
			if mirror {
				period := limit * 2
				m := idx % period
				if m < 0 {
					m += period
				}
				if m >= limit {
					m = period - 1 - m
				}
				return m
			}
			m := idx % limit
			if m < 0 {
				m += limit
			}
			return m
		}
		samplePremul := func(px, py int) [4]float64 {
			ix := wrapIdx(px, iw, base.Tile, mirrorX)
			iy := wrapIdx(py, ih, base.Tile, mirrorY)
			o := rgba.PixOffset(minX+ix, minY+iy)
			const inv255 = 1.0 / 255.0
			return [4]float64{
				float64(pix[o]) * inv255,
				float64(pix[o+1]) * inv255,
				float64(pix[o+2]) * inv255,
				float64(pix[o+3]) * inv255,
			}
		}
		return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
			sp := invH.TransformPoint(pt)
			var fx, fy float64
			if base.Tile {
				uTile := (sp.X - tileOX) / tileW
				vTile := (sp.Y - tileOY) / tileH
				fx = uTile*float64(iw) - 0.5
				fy = vTile*float64(ih) - 0.5
			} else {
				u := (sp.X - drawRect.Min.X) / drawRect.Width()
				v := (sp.Y - drawRect.Min.Y) / drawRect.Height()
				if u < 0 || u > 1 || v < 0 || v > 1 {
					return gfxgo.Transparent
				}
				fx = u*float64(iw) - 0.5
				fy = v*float64(ih) - 0.5
			}
			x0 := int(math.Floor(fx))
			y0 := int(math.Floor(fy))
			tx := fx - float64(x0)
			ty := fy - float64(y0)
			c00 := samplePremul(x0, y0)
			c10 := samplePremul(x0+1, y0)
			c01 := samplePremul(x0, y0+1)
			c11 := samplePremul(x0+1, y0+1)
			lerp := func(a, b, f float64) float64 { return a*(1-f) + b*f }
			pa := lerp(lerp(c00[3], c10[3], tx), lerp(c01[3], c11[3], tx), ty)
			if pa <= 1e-6 {
				return gfxgo.Transparent
			}
			pr := lerp(lerp(c00[0], c10[0], tx), lerp(c01[0], c11[0], tx), ty)
			pg := lerp(lerp(c00[1], c10[1], tx), lerp(c01[1], c11[1], tx), ty)
			pb := lerp(lerp(c00[2], c10[2], tx), lerp(c01[2], c11[2], tx), ty)
			return gfxgo.Color{
				R: float32(clamp01(pr / pa)),
				G: float32(clamp01(pg / pa)),
				B: float32(clamp01(pb / pa)),
				A: float32(clamp01(pa)),
			}
		}, gfxgo.Identity()), true
	}
	return gfxgo.Paint{}, false
}

// computeRasterSVGDims 按目标逻辑尺寸、等效像素缩放倍率与渲染限额动态计算光栅化像素尺寸并支持负值不限
// 入参: widthPt 目标逻辑宽度pt, heightPt 目标逻辑高度pt, scale 等效像素缩放倍率, limits 可选渲染资源上限
// 返回: int 目标像素宽度, int 目标像素高度, error 尺寸非法或超限错误
func computeRasterSVGDims(widthPt, heightPt, scale float64, limits *gfxgo.Limits) (int, int, error) {
	if !isFiniteFloat(widthPt) || !isFiniteFloat(heightPt) || !isFiniteFloat(scale) || widthPt <= 0 || heightPt <= 0 || scale <= 0 {
		return 0, 0, fmt.Errorf("%w: invalid svg raster dimensions", ErrInvalidArgument)
	}
	wF := widthPt * scale
	hF := heightPt * scale
	if !isFiniteFloat(wF) || !isFiniteFloat(hF) || wF <= 0 || hF <= 0 {
		return 0, 0, fmt.Errorf("%w: %w: svg raster dimensions overflow", ErrLimitExceeded, gfxgo.ErrLimit)
	}
	if limits != nil && (limits.MaxPixels > 0 || limits.MaxMemoryBytes > 0) {
		wF = math.Ceil(wF)
		hF = math.Ceil(hF)
		if !isFiniteFloat(wF) || !isFiniteFloat(hF) || wF > math.MaxInt32 || hF > math.MaxInt32 {
			return 0, 0, fmt.Errorf("%w: %w: svg raster dimensions overflow", ErrLimitExceeded, gfxgo.ErrLimit)
		}
		pxW := max(1, int(wF))
		pxH := max(1, int(hF))
		if err := checkRenderLimits(pxW, pxH, limits, true); err != nil {
			return 0, 0, err
		}
		return pxW, pxH, nil
	}
	limPx, hasLim := resolveRenderPixelLimit(limits, renderMaxDecodePixels)
	if hasLim {
		if limPx == 0 {
			if lerr := checkRenderLimits(1, 1, limits, true); lerr != nil {
				return 0, 0, lerr
			}
			return 0, 0, fmt.Errorf("%w: %w: pixel limit is zero", ErrLimitExceeded, gfxgo.ErrLimit)
		}
		maxPixels := float64(limPx)
		if area := wF * hF; !isFiniteFloat(area) || area > maxPixels {
			if area <= 0 || !isFiniteFloat(area) {
				return 0, 0, fmt.Errorf("%w: svg raster dimensions overflow", ErrLimitExceeded)
			}
			fit := math.Sqrt(maxPixels / area)
			wF = math.Floor(wF * fit)
			hF = math.Floor(hF * fit)
		} else {
			wF = math.Ceil(wF)
			hF = math.Ceil(hF)
		}
	} else {
		wF = math.Ceil(wF)
		hF = math.Ceil(hF)
	}
	if !isFiniteFloat(wF) || !isFiniteFloat(hF) || wF > math.MaxInt32 || hF > math.MaxInt32 {
		return 0, 0, fmt.Errorf("%w: svg raster dimensions overflow", ErrLimitExceeded)
	}
	pxW := max(1, int(wF))
	pxH := max(1, int(hF))
	if hasLim {
		if hi, px := bits.Mul64(uint64(pxW), uint64(pxH)); hi != 0 || px > limPx {
			fit := math.Sqrt(float64(limPx) / math.Max(float64(pxW)*float64(pxH), 1))
			pxW = max(1, int(math.Floor(float64(pxW)*fit)))
			pxH = max(1, int(math.Floor(float64(pxH)*fit)))
			if hi2, px2 := bits.Mul64(uint64(pxW), uint64(pxH)); hi2 != 0 || px2 > limPx {
				if pxW >= pxH && pxW > 1 {
					pxW = max(1, int(limPx/uint64(pxH)))
				} else if pxH > 1 {
					pxH = max(1, int(limPx/uint64(pxW)))
				}
			}
		}
	}
	if err := checkRenderLimits(pxW, pxH, limits, true); err != nil {
		return 0, 0, err
	}
	return pxW, pxH, nil
}

// isMetafileFormat 判断规范化格式标识是否属于EMF/WMF或压缩EMZ/WMZ矢量元文件
// 入参: format 小写图像格式标识
// 返回: bool 是否为受支持的元文件格式
func isMetafileFormat(format string) bool {
	switch format {
	case "emf", "wmf", "emz", "wmz":
		return true
	default:
		return false
	}
}

// detectSceneImageFormat 优先按二进制魔数探测位图、SVG或EMF/WMF/EMZ/WMZ格式并在无法判定时回退声明格式
// 入参: data 图像原始字节切片, declared 声明的图像格式名
// 返回: string 规范化后的小写格式标识
func detectSceneImageFormat(data []byte, declared string) string {
	return detectSceneImageFormatWithLimits(data, declared, nil)
}

// detectSceneImageFormatWithLimits 透传上层资源限额按二进制魔数探测位图、SVG或元文件格式并在无法判定时回退声明格式
// 入参: data 图像原始字节切片, declared 声明的图像格式名, limits 可选渲染资源上限
// 返回: string 规范化后的小写格式标识
func detectSceneImageFormatWithLimits(data []byte, declared string, limits *gfxgo.Limits) string {
	if det := svgDetectImageFormatWithLimits(data, limits); det != "" {
		return det
	}
	return strings.ToLower(strings.TrimSpace(declared))
}

// rasterizeMetafileToRGBAWithLimits 携带资源限额与诊断回调将EMF/WMF/EMZ/WMZ元文件安全光栅化为预乘RGBA像素图像
// 入参: ctx 取消上下文, data 元文件原始或压缩字节切片, widthPt 目标逻辑宽度pt, heightPt 目标逻辑高度pt, scale 像素缩放倍率, fonts 字体目录, imgCache 共享图像缓存, limits 可选资源限额, warn 可选诊断回调
// 返回: *image.RGBA 光栅化后的预乘RGBA图像, error 解析、限额、取消或渲染错误
func rasterizeMetafileToRGBAWithLimits(ctx context.Context, data []byte, widthPt, heightPt, scale float64, fonts *fontCatalog, imgCache *renderImageCache, limits *gfxgo.Limits, warn WarningFunc) (*image.RGBA, error) {
	if len(data) == 0 {
		return nil, fmt.Errorf("%w: empty metafile data", ErrNilArgument)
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
	if !isFiniteFloat(widthPt) || widthPt <= 0 || !isFiniteFloat(heightPt) || heightPt <= 0 {
		if nw, nh, ok := metafileNaturalSizePt(data); ok {
			if !isFiniteFloat(widthPt) || widthPt <= 0 {
				widthPt = nw
			}
			if !isFiniteFloat(heightPt) || heightPt <= 0 {
				heightPt = nh
			}
		} else {
			if !isFiniteFloat(widthPt) || widthPt <= 0 {
				widthPt = 100
			}
			if !isFiniteFloat(heightPt) || heightPt <= 0 {
				heightPt = 100
			}
		}
	}
	if !isFiniteFloat(scale) || scale <= 0 {
		scale = 2.0
	}
	elems, ok := parseMetafileToSceneElementsWithLimits(data, widthPt, heightPt, fonts, limits, warn)
	if !ok || len(elems) == 0 {
		return nil, nil
	}
	pxW, pxH, err := computeRasterSVGDims(widthPt, heightPt, scale, limits)
	if err != nil {
		return nil, err
	}
	tmpScene := &PageScene{
		Width:      widthPt,
		Height:     heightPt,
		Background: gfxgo.Transparent,
		Elements:   elems,
	}
	compiled, err := compilePageSceneToGFXScaledWithLimits(ctx, tmpScene, fonts, imgCache, float64(pxW)/widthPt, warn, limits)
	if err != nil || compiled == nil {
		return nil, err
	}
	bg := gfxgo.Transparent
	var gLimits gfxgo.Limits
	if limits != nil {
		gLimits = *limits
	}
	return gfxgo.RenderImage(ctx, compiled, pxW, pxH, gfxgo.RenderOptions{
		Transform:  gfxgo.Scale(float64(pxW)/widthPt, float64(pxH)/heightPt),
		Background: &bg,
		Limits:     gLimits,
	})
}

// loadScenePaintBitmap 统一解码形状图片或纹理填充中的位图、嵌入式SVG与EMF/WMF/EMZ/WMZ矢量元文件并应用可选图像特效
// 入参: ctx 取消上下文, p 图片画刷配置, shapePath 可选目标矢量轮廓路径, imgCache 共享图像缓存, fonts 字体目录, scale 像素缩放倍率, limits 可选资源限额, warn 可选诊断回调
// 返回: *cachedBitmap 解码或光栅化后的缓存位图, int 自然96DPI瓦片像素宽, int 自然96DPI瓦片像素高, error 取消或限额错误
func loadScenePaintBitmap(ctx context.Context, p ScenePaint, shapePath *gfxgo.Path, imgCache *renderImageCache, fonts *fontCatalog, scale float64, limits *gfxgo.Limits, warn WarningFunc) (*cachedBitmap, int, int, error) {
	if len(p.ImageData) == 0 {
		return nil, 0, 0, nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, 0, 0, err
	}
	if imgCache == nil {
		imgCache = newRenderImageCache()
	}
	fmtLow := detectSceneImageFormatWithLimits(p.ImageData, p.ImageFormat, limits)
	effScale := math.Max(scale, 1.0)
	if !isFiniteFloat(effScale) || effScale <= 0 {
		effScale = 1.0
	}
	b := p.Bounds
	if b.Empty() && shapePath != nil && !shapePath.Empty() {
		b = shapePath.Bounds()
	}
	switch {
	case fmtLow == "svg":
		cached, err := imgCache.loadSVG(ctx, p.ImageData, fonts, limits)
		if err != nil || cached == nil || cached.scene == nil {
			return nil, 0, 0, err
		}
		sw, sh := cached.w, cached.h
		if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
			sb := cached.scene.Bounds()
			sw, sh = sb.Width(), sb.Height()
		}
		if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
			sw, sh = 100, 100
		}
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, sw, sh)
		}
		var wPt, hPt float64
		var natPxW, natPxH int
		if p.Tile {
			natPxW = max(1, int(math.Round(sw)))
			natPxH = max(1, int(math.Round(sh)))
			_, _, tw, th, _, _ := computeTilePatternBox(b, natPxW, natPxH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
			wPt = math.Max(tw, 1)
			hPt = math.Max(th, 1)
		} else {
			drawRect, _ := computeImageCropRect(b, p.Crop)
			wPt = math.Max(drawRect.Width(), 1)
			hPt = math.Max(drawRect.Height(), 1)
		}
		pxW, pxH, err := computeRasterSVGDims(wPt, hPt, effScale, limits)
		if err != nil {
			return nil, 0, 0, err
		}
		if !p.Tile {
			natPxW, natPxH = pxW, pxH
		}
		bg := gfxgo.Transparent
		var gLimits gfxgo.Limits
		if limits != nil {
			gLimits = *limits
		}
		rgba, err := gfxgo.RenderImage(ctx, cached.scene, pxW, pxH, gfxgo.RenderOptions{
			Transform:  gfxgo.Scale(float64(pxW)/sw, float64(pxH)/sh),
			Background: &bg,
			Limits:     gLimits,
		})
		if err != nil || rgba == nil {
			return nil, 0, 0, err
		}
		surf, err := gfxgo.SurfaceFromRGBA(rgba, gfxgo.SRGB())
		if err != nil || surf == nil {
			return nil, 0, 0, err
		}
		if hasPixelImageEffects(p.ImageEffects) {
			effSF, effRGBA, ferr := applyImageColorEffectsSurface(ctx, surf, p.ImageEffects)
			if ferr != nil {
				if isContextCancelErr(ferr, ctx) {
					return nil, 0, 0, contextCancelErr(ferr, ctx)
				}
			} else if effSF != nil {
				surf = effSF
				rgba = effRGBA
			}
		}
		return &cachedBitmap{
			surf:   surf,
			rgba:   rgba,
			format: "svg",
			bytes:  max(int64(len(surf.Data)), 64),
		}, natPxW, natPxH, nil
	case isMetafileFormat(fmtLow):
		var wPt, hPt float64
		var natPxW, natPxH int
		if p.Tile {
			natWPt, natHPt, ok := metafileNaturalSizePt(p.ImageData)
			if !ok {
				if !b.Empty() {
					natWPt, natHPt = b.Width(), b.Height()
				} else {
					natWPt, natHPt = 64, 64
				}
			}
			natPxW = max(1, int(math.Round(natWPt*96.0/72.0)))
			natPxH = max(1, int(math.Round(natHPt*96.0/72.0)))
			if b.Empty() {
				b = gfxgo.RectXYWH(0, 0, natWPt, natHPt)
			}
			_, _, tw, th, _, _ := computeTilePatternBox(b, natPxW, natPxH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
			wPt = math.Max(tw, 1)
			hPt = math.Max(th, 1)
		} else {
			if b.Empty() {
				if nw, nh, ok := metafileNaturalSizePt(p.ImageData); ok {
					b = gfxgo.RectXYWH(0, 0, nw, nh)
				} else {
					b = gfxgo.RectXYWH(0, 0, 100, 100)
				}
			}
			drawRect, _ := computeImageCropRect(b, p.Crop)
			wPt = math.Max(drawRect.Width(), 1)
			hPt = math.Max(drawRect.Height(), 1)
		}
		rgba, err := rasterizeMetafileToRGBAWithLimits(ctx, p.ImageData, wPt, hPt, effScale, fonts, imgCache, limits, warn)
		if err != nil || rgba == nil {
			return nil, 0, 0, err
		}
		if !p.Tile {
			natPxW, natPxH = rgba.Bounds().Dx(), rgba.Bounds().Dy()
		}
		surf, err := gfxgo.SurfaceFromRGBA(rgba, gfxgo.SRGB())
		if err != nil || surf == nil {
			return nil, 0, 0, err
		}
		if hasPixelImageEffects(p.ImageEffects) {
			effSF, effRGBA, ferr := applyImageColorEffectsSurface(ctx, surf, p.ImageEffects)
			if ferr != nil {
				if isContextCancelErr(ferr, ctx) {
					return nil, 0, 0, contextCancelErr(ferr, ctx)
				}
			} else if effSF != nil {
				surf = effSF
				rgba = effRGBA
			}
		}
		return &cachedBitmap{
			surf:   surf,
			rgba:   rgba,
			format: fmtLow,
			bytes:  max(int64(len(surf.Data)), 64),
		}, natPxW, natPxH, nil
	default:
		bm, err := imgCache.loadBitmapWithEffectsLimits(ctx, p.ImageData, p.ImageEffects, limits)
		if err != nil || bm == nil || bm.surf == nil {
			return nil, 0, 0, err
		}
		return bm, bm.surf.Width, bm.surf.Height, nil
	}
}

// scenePaintToGFXForPath 携带可选目标矢量轮廓路径将场景画刷转换为高精度gfxgo.Paint着色器
// 入参: ctx 取消上下文, p 场景画刷配置, shapePath 可选目标矢量轮廓路径, imgCache 共享图像与图案解码缓存
// 返回: gfxgo.Paint 对应的gfxgo着色器画刷
func scenePaintToGFXForPath(ctx context.Context, p ScenePaint, shapePath *gfxgo.Path, imgCache *renderImageCache) gfxgo.Paint {
	return scenePaintToGFXForPathCore(ctx, p, shapePath, imgCache, nil, 1.0, nil, nil, nil)
}

// scenePaintToGFXForPathWithContext 在携带渲染上下文上限与错误槽位时转换ScenePaint为gfxgo.Paint
// 入参: rc 场景编译上下文, p 场景画刷配置, shapePath 可选矢量轮廓路径
// 返回: gfxgo.Paint 转换后的gfxgo画刷
func scenePaintToGFXForPathWithContext(rc *renderContext, p ScenePaint, shapePath *gfxgo.Path) gfxgo.Paint {
	if rc == nil {
		return scenePaintToGFXForPathCore(context.Background(), p, shapePath, nil, nil, 1.0, nil, nil, nil)
	}
	return scenePaintToGFXForPathCore(rc.ctx, p, shapePath, rc.imgCache, rc.fonts, effectiveRenderScale(rc, gfxgo.Identity()), rc.limits, rc.warning, &rc.err)
}

// scenePaintToGFXForPathCore 携带可选矢量轮廓路径、字体目录、缩放倍率、资源上限、诊断回调与错误回传槽将ScenePaint转换为gfxgo.Paint
// 入参: ctx 取消上下文, p 场景画刷配置, shapePath 可选矢量轮廓路径, imgCache 共享图像缓存, fonts 字体目录, scale 等效像素缩放倍率, limits 可选资源上限, warn 可选诊断回调, errOut 可选错误回传槽
// 返回: gfxgo.Paint 转换后的gfxgo画刷
func scenePaintToGFXForPathCore(ctx context.Context, p ScenePaint, shapePath *gfxgo.Path, imgCache *renderImageCache, fonts *fontCatalog, scale float64, limits *gfxgo.Limits, warn WarningFunc, errOut *error) gfxgo.Paint {
	if p.Homography != nil && p.Kind != ScenePaintNone && p.Kind != ScenePaintSolid {
		if hp, ok := sampleHomographyPaintCore(ctx, p, shapePath, imgCache, fonts, scale, limits, warn, errOut); ok {
			return hp
		}
	}
	switch p.Kind {
	case ScenePaintSolid:
		return gfxgo.Solid(p.Color)
	case ScenePaintLinear:
		flipMode := strings.ToLower(strings.TrimSpace(p.GradientFlip))
		hasTile := !p.TileRect.Empty() && p.TileRect.Width() > 1e-6 && p.TileRect.Height() > 1e-6
		mirrorX := flipMode == "x" || flipMode == "xy"
		mirrorY := flipMode == "y" || flipMode == "xy"
		if (hasTile || mirrorX || mirrorY) && len(p.Stops) > 0 {
			foldB := p.Bounds
			if foldB.Empty() && shapePath != nil && !shapePath.Empty() {
				foldB = shapePath.Bounds()
			}
			if foldB.Empty() {
				foldB = normalizeRectBounds(p.Start.X, p.Start.Y, p.End.X, p.End.Y)
			}
			if hasTile || (mirrorX && foldB.Width() > 1e-6) || (mirrorY && foldB.Height() > 1e-6) {
				stops := make([]SceneGradientStop, len(p.Stops))
				copy(stops, p.Stops)
				sort.SliceStable(stops, func(i, j int) bool {
					return stops[i].Offset < stops[j].Offset
				})
				tile := p.TileRect
				vx, vy := p.End.X-p.Start.X, p.End.Y-p.Start.Y
				lenSq := vx*vx + vy*vy
				if lenSq <= 1e-12 {
					return gfxgo.Solid(stops[0].Color)
				}
				return gfxgo.ShaderPaint(func(pt gfxgo.Point) gfxgo.Color {
					fp := foldLinearGradPoint(pt, foldB, tile, hasTile, mirrorX, mirrorY)
					t := ((fp.X-p.Start.X)*vx + (fp.Y-p.Start.Y)*vy) / lenSq
					return sampleSceneStops(stops, clamp01(t))
				}, gfxgo.Identity())
			}
		}
		stops := make([]gfxgo.ColorStop, len(p.Stops))
		for i, s := range p.Stops {
			stops[i] = gfxgo.ColorStop{Offset: s.Offset, Color: s.Color}
		}
		return gfxgo.LinearGradient(p.Start, p.End, stops, p.Spread)
	case ScenePaintRadial:
		radBounds := p.Bounds
		if radBounds.Empty() && shapePath != nil && !shapePath.Empty() {
			radBounds = shapePath.Bounds()
		}
		if (strings.EqualFold(p.PathType, "circle") || p.PathType == "") && !radBounds.Empty() {
			bw, bh := radBounds.Width(), radBounds.Height()
			nonSquare := bw > 1e-4 && bh > 1e-4 && math.Abs(bw-bh) > 1e-3*math.Max(bw, bh)
			hasInnerRect := false
			ft := p.FillToRect
			if ft[0] != 0 || ft[1] != 0 || ft[2] != 0 || ft[3] != 0 {
				if math.Abs(1.0-ft[0]-ft[2]) > 1e-4 || math.Abs(1.0-ft[1]-ft[3]) > 1e-4 {
					hasInnerRect = true
				}
			}
			hasTileOrFlip := !p.TileRect.Empty() || p.GradientFlip != ""
			if nonSquare || hasInnerRect || hasTileOrFlip {
				rp := p
				rp.Bounds = radBounds
				return buildPathGradientPaint(rp, shapePath)
			}
		}
		stops := make([]gfxgo.ColorStop, len(p.Stops))
		for i, s := range p.Stops {
			stops[i] = gfxgo.ColorStop{Offset: s.Offset, Color: s.Color}
		}
		r := p.Radius
		if r <= 0 && p.StartRadius <= 0 {
			r = 1
		}
		return gfxgo.RadialGradient(p.Start, p.StartRadius, p.End, r, stops, p.Spread)
	case ScenePaintSweep:
		if len(p.Stops) == 0 {
			return gfxgo.Solid(gfxgo.Transparent)
		}
		if !isFiniteFloat(p.StartAngle) || !isFiniteFloat(p.EndAngle) {
			return gfxgo.Solid(p.Stops[0].Color)
		}
		stops := make([]gfxgo.ColorStop, len(p.Stops))
		for i, s := range p.Stops {
			stops[i] = gfxgo.ColorStop{Offset: s.Offset, Color: s.Color}
		}
		return gfxgo.SweepGradient(p.Start, p.StartAngle, p.EndAngle, stops, p.Spread)
	case ScenePaintPathGradient:
		return buildPathGradientPaint(p, shapePath)
	case ScenePaintPattern:
		if imgCache == nil {
			imgCache = newRenderImageCache()
		}
		surf := imgCache.loadPatternSurface(p.Pattern, p.Color, p.BackgroundColor)
		if surf == nil {
			return gfxgo.Solid(p.Color)
		}
		return gfxgo.PatternPaint(gfxgo.PatternSpec{
			Surface: surf,
			Bounds:  gfxgo.RectXYWH(0, 0, 8, 8),
			XStep:   8,
			YStep:   8,
			Matrix:  gfxgo.Scale(0.75, 0.75),
			Filter:  gfxgo.FilterNearest,
		})
	case ScenePaintImage:
		if len(p.ImageData) == 0 {
			return gfxgo.Solid(gfxgo.Transparent)
		}
		if imgCache == nil {
			imgCache = newRenderImageCache()
		}
		bm, natPxW, natPxH, err := loadScenePaintBitmap(ctx, p, shapePath, imgCache, fonts, scale, limits, warn)
		if err != nil || bm == nil || bm.surf == nil {
			if err != nil && errOut != nil && *errOut == nil && (isContextCancelErr(err, ctx) || errors.Is(err, ErrLimitExceeded) || errors.Is(err, gfxgo.ErrLimit)) {
				*errOut = err
			}
			return gfxgo.Solid(gfxgo.Transparent)
		}
		surf := bm.surf
		origW, origH := surf.Width, surf.Height
		b := p.Bounds
		if b.Empty() && shapePath != nil && !shapePath.Empty() {
			b = shapePath.Bounds()
		}
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, float64(origW), float64(origH))
		}
		if p.Tile {
			ox, oy, tw, th, _, _ := computeTilePatternBox(b, natPxW, natPxH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
			if p.TileFlip == "x" || p.TileFlip == "y" || p.TileFlip == "xy" {
				flipped, ferr := buildFlippedTileRGBAWithLimits(bm.ensureRGBA(), p.TileFlip, limits)
				if ferr != nil {
					if errOut != nil && *errOut == nil {
						*errOut = ferr
					}
					return gfxgo.Solid(gfxgo.Transparent)
				}
				if flipped != nil {
					if fs, serr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); serr == nil {
						surf = fs
						if p.TileFlip == "x" || p.TileFlip == "xy" {
							tw *= 2
						}
						if p.TileFlip == "y" || p.TileFlip == "xy" {
							th *= 2
						}
					}
				}
			}
			m := gfxgo.Translate(ox, oy).Mul(gfxgo.Scale(tw/math.Max(float64(surf.Width), 1), th/math.Max(float64(surf.Height), 1)))
			paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
			paint.Image.Spread = gfxgo.SpreadRepeat
			return paint
		}
		drawRect, _ := computeImageCropRect(b, p.Crop)
		sx := drawRect.Width() / math.Max(float64(origW), 1)
		sy := drawRect.Height() / math.Max(float64(origH), 1)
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
	return eff.OuterShadow != nil || eff.InnerShadow != nil || eff.Glow != nil || eff.SoftEdge != nil || eff.Reflection != nil || eff.Blur != nil || len(eff.DAGOps) > 0
}

// sceneEffectBlendMode 将DrawingML混合模式名转换为gfxgo.BlendMode
// 入参: mode DrawingML混合模式名称
// 返回: gfxgo.BlendMode 对应的gfxgo混合模式
func sceneEffectBlendMode(mode string) gfxgo.BlendMode {
	switch strings.ToLower(strings.TrimSpace(mode)) {
	case "mult", "multiply":
		return gfxgo.BlendMultiply
	case "screen":
		return gfxgo.BlendScreen
	case "darken":
		return gfxgo.BlendDarken
	case "lighten":
		return gfxgo.BlendLighten
	default:
		return gfxgo.BlendNormal
	}
}

// buildReflectionMaskScene 构造支持任意渐隐方向、随形旋转与起止位置的倒影SoftMask矢量场景
// 入参: bounds 倒影覆盖区域矩形, rf 倒影效果参数, localMat 对象局部变换矩阵
// 返回: *gfxgo.Scene 线性渐隐遮罩矢量场景
func buildReflectionMaskScene(bounds gfxgo.Rect, rf *SceneEffect, localMat gfxgo.Matrix) *gfxgo.Scene {
	rec := gfxgo.NewRecorder()
	var pb gfxgo.PathBuilder
	pb.AddRect(bounds)
	p0, p1, stPos, endPos := computeReflectionGradientLine(bounds, rf, localMat)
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

// buildSceneEffectDAGColorMatrix 将<a:effectDag>中的hsl/lum/tint/fillOverlay色彩节点编译为等价5x4色彩矩阵
// 入参: ops 扩展DAG滤镜操作切片
// 返回: [20]float64 复合5x4色彩变换矩阵, bool 是否存在有效色彩矩阵变换
func buildSceneEffectDAGColorMatrix(ops []SceneEffectOp) ([20]float64, bool) {
	mat := [20]float64{
		1, 0, 0, 0, 0,
		0, 1, 0, 0, 0,
		0, 0, 1, 0, 0,
		0, 0, 0, 1, 0,
	}
	active := false
	for _, op := range ops {
		switch op.Kind {
		case "lum":
			c := math.Max(-0.95, math.Min(0.95, op.Contrast))
			scale := 1.0 + c
			if c > 0 {
				scale = 1.0 / (1.0 - c)
			}
			off := op.Brightness + 0.5*(1.0-scale)
			m := [20]float64{
				scale, 0, 0, 0, off,
				0, scale, 0, 0, off,
				0, 0, scale, 0, off,
				0, 0, 0, 1, 0,
			}
			mat = mulColorMatrix5x4(m, mat)
			active = true
		case "hsl":
			if math.Abs(op.Hue) > 1e-4 {
				rad := op.Hue * math.Pi / 180.0
				cs, sn := math.Cos(rad), math.Sin(rad)
				const lr, lg, lb = 0.2126, 0.7152, 0.0722
				hm := [20]float64{
					lr + cs*(1-lr) + sn*(-lr), lg + cs*(-lg) + sn*(-lg), lb + cs*(-lb) + sn*(1-lb), 0, 0,
					lr + cs*(-lr) + sn*(0.143), lg + cs*(1-lg) + sn*(0.140), lb + cs*(-lb) + sn*(-0.283), 0, 0,
					lr + cs*(-lr) + sn*(-(1 - lr)), lg + cs*(-lg) + sn*(lg), lb + cs*(1-lb) + sn*(lb), 0, 0,
					0, 0, 0, 1, 0,
				}
				mat = mulColorMatrix5x4(hm, mat)
				active = true
			}
			if math.Abs(op.Saturation) > 1e-4 {
				s := math.Max(0, 1.0+op.Saturation)
				sr := (1.0 - s) * 0.2126
				sg := (1.0 - s) * 0.7152
				sb := (1.0 - s) * 0.0722
				sm := [20]float64{
					sr + s, sg, sb, 0, 0,
					sr, sg + s, sb, 0, 0,
					sr, sg, sb + s, 0, 0,
					0, 0, 0, 1, 0,
				}
				mat = mulColorMatrix5x4(sm, mat)
				active = true
			}
			if math.Abs(op.Luminance) > 1e-4 {
				lm := [20]float64{
					1, 0, 0, 0, op.Luminance,
					0, 1, 0, 0, op.Luminance,
					0, 0, 1, 0, op.Luminance,
					0, 0, 0, 1, 0,
				}
				mat = mulColorMatrix5x4(lm, mat)
				active = true
			}
		case "tint":
			amt := clamp01(op.Amount)
			if amt > 1e-4 {
				tr, tg, tb := hslToSRGB(op.Hue, 1.0, 0.5)
				inv := 1.0 - amt
				tm := [20]float64{
					inv, 0, 0, 0, amt * tr,
					0, inv, 0, 0, amt * tg,
					0, 0, inv, 0, amt * tb,
					0, 0, 0, 1, 0,
				}
				mat = mulColorMatrix5x4(tm, mat)
				active = true
			}
		case "fillOverlay":
			if op.Color != nil {
				cr, cg, cb, ca := float64(op.Color.R), float64(op.Color.G), float64(op.Color.B), clamp01(float64(op.Color.A))
				if ca <= 0 {
					continue
				}
				var fm [20]float64
				switch strings.ToLower(strings.TrimSpace(op.Blend)) {
				case "mult", "multiply":
					mr, mg, mb := 1.0-ca*(1.0-cr), 1.0-ca*(1.0-cg), 1.0-ca*(1.0-cb)
					fm = [20]float64{
						mr, 0, 0, 0, 0,
						0, mg, 0, 0, 0,
						0, 0, mb, 0, 0,
						0, 0, 0, 1, 0,
					}
				case "screen":
					fm = [20]float64{
						1.0 - ca*cr, 0, 0, 0, ca * cr,
						0, 1.0 - ca*cg, 0, 0, ca * cg,
						0, 0, 1.0 - ca*cb, 0, ca * cb,
						0, 0, 0, 1, 0,
					}
				default:
					inv := 1.0 - ca
					fm = [20]float64{
						inv, 0, 0, 0, ca * cr,
						0, inv, 0, 0, ca * cg,
						0, 0, inv, 0, ca * cb,
						0, 0, 0, 1, 0,
					}
				}
				mat = mulColorMatrix5x4(fm, mat)
				active = true
			}
		}
	}
	return mat, active
}

// computeInnerShadowOffset 计算内阴影在对象局部旋转/翻转变换矩阵localMat下的世界像素空间偏移量
// 入参: is 内阴影效果参数, localMat 对象局部变换矩阵, filterScale 滤镜像素缩放倍率
// 返回: float64 水平偏移像素, float64 垂直偏移像素
func computeInnerShadowOffset(is *SceneEffect, localMat gfxgo.Matrix, filterScale float64) (float64, float64) {
	rad := is.Direction * math.Pi / 180.0
	vx, vy := math.Cos(rad), math.Sin(rad)
	rotWithShape := is.RotateWithShape != nil && *is.RotateWithShape
	if rotWithShape && !localMat.IsZero() && !localMat.IsIdentity() {
		a := localMat.AffineParams()
		tx := a[0]*vx + a[2]*vy
		ty := a[1]*vx + a[3]*vy
		if norm := math.Hypot(tx, ty); norm > 1e-6 {
			vx, vy = tx/norm, ty/norm
		}
	}
	return is.Distance * vx * filterScale, is.Distance * vy * filterScale
}

// EstimateSceneEffectsBounds 估算对世界包围盒施加SceneEffects后所需的扩展包围盒（单位pt）
// 入参: base 世界空间本体包围盒, eff 视觉效果集合, localMat 对象局部变换矩阵
// 返回: gfxgo.Rect 包含外阴影、发光、模糊与倒影扩展边距的世界包围盒
func EstimateSceneEffectsBounds(base gfxgo.Rect, eff *SceneEffects, localMat gfxgo.Matrix) gfxgo.Rect {
	if base.Empty() || !hasActiveEffects(eff) {
		return base
	}
	out := base
	union := func(r gfxgo.Rect) {
		if r.Empty() {
			return
		}
		if r.Min.X < out.Min.X {
			out.Min.X = r.Min.X
		}
		if r.Min.Y < out.Min.Y {
			out.Min.Y = r.Min.Y
		}
		if r.Max.X > out.Max.X {
			out.Max.X = r.Max.X
		}
		if r.Max.Y > out.Max.Y {
			out.Max.Y = r.Max.Y
		}
	}
	distScale := matrixScale(localMat)
	if distScale <= 0 {
		distScale = 1
	}
	if sh := eff.OuterShadow; sh != nil {
		sb := base
		if shMat, hasMat := computeShadowTransformMatrix(sh, base, localMat, distScale); hasMat {
			sb = transformRectBounds(base, shMat)
		}
		pad := math.Max(sh.Blur*1.5, 2.0)
		union(gfxgo.Rect{Min: gfxgo.Pt(sb.Min.X-pad, sb.Min.Y-pad), Max: gfxgo.Pt(sb.Max.X+pad, sb.Max.Y+pad)})
	}
	if gl := eff.Glow; gl != nil && gl.Radius > 0 {
		pad := gl.Radius*1.5 + 2.0
		union(gfxgo.Rect{Min: gfxgo.Pt(base.Min.X-pad, base.Min.Y-pad), Max: gfxgo.Pt(base.Max.X+pad, base.Max.Y+pad)})
	}
	if bl := eff.Blur; bl != nil && bl.Radius > 0 && (bl.Grow == nil || *bl.Grow) {
		pad := bl.Radius*1.5 + 2.0
		union(gfxgo.Rect{Min: gfxgo.Pt(base.Min.X-pad, base.Min.Y-pad), Max: gfxgo.Pt(base.Max.X+pad, base.Max.Y+pad)})
	}
	if rf := eff.Reflection; rf != nil {
		_, rb := computeReflectionTransformMatrix(rf, base, localMat, distScale)
		if !rb.Empty() {
			pad := math.Max(rf.Blur*1.5, 1.0)
			union(gfxgo.Rect{Min: gfxgo.Pt(rb.Min.X-pad, rb.Min.Y-pad), Max: gfxgo.Pt(rb.Max.X+pad, rb.Max.Y+pad)})
		}
	}
	for _, op := range eff.DAGOps {
		if op.Kind == "alphaOutset" && op.Radius > 0 {
			pad := op.Radius*1.5 + 1.0
			union(gfxgo.Rect{Min: gfxgo.Pt(base.Min.X-pad, base.Min.Y-pad), Max: gfxgo.Pt(base.Max.X+pad, base.Max.Y+pad)})
		}
	}
	return out
}

// RecordSceneEffects 按OOXML视觉合成顺序录制外阴影、发光、倒影、本体滤镜、内阴影与effectDag扩展滤镜，支持通过includeBody控制是否输出本体层
// 入参: rec gfxgo命令录制器, eff 视觉效果集合, worldBounds 世界空间本体包围盒, localMat 对象局部变换矩阵, distScale 效果偏移距离倍率, filterScale 滤镜像素缩放倍率, includeBody 是否绘制本体层（false时仅输出背景特效与倒影层）, draw 本体绘制闭包
func RecordSceneEffects(rec *gfxgo.Recorder, eff *SceneEffects, worldBounds gfxgo.Rect, localMat gfxgo.Matrix, distScale, filterScale float64, includeBody bool, draw func(r *gfxgo.Recorder)) {
	if rec == nil || draw == nil {
		return
	}
	if !hasActiveEffects(eff) {
		if includeBody {
			draw(rec)
		}
		return
	}
	if distScale <= 0 {
		distScale = 1
	}
	if filterScale <= 0 {
		filterScale = 1
	}
	dagBlend := gfxgo.BlendNormal
	var alphaOutsetRad float64
	for _, op := range eff.DAGOps {
		if op.Kind == "blend" && op.Blend != "" {
			dagBlend = sceneEffectBlendMode(op.Blend)
		} else if op.Kind == "alphaOutset" && math.Abs(op.Radius) > 1e-4 {
			alphaOutsetRad += op.Radius
		}
	}
	dagMat, hasDAGColor := buildSceneEffectDAGColorMatrix(eff.DAGOps)
	if dagBlend != gfxgo.BlendNormal {
		rec.PushLayer(gfxgo.LayerSpec{Blend: dagBlend, Isolated: true})
		defer rec.PopLayer()
	}
	clipBlurNoGrow := eff.Blur != nil && eff.Blur.Radius > 0 && eff.Blur.Grow != nil && !*eff.Blur.Grow && !worldBounds.Empty()
	drawFilteredBody := func(r *gfxgo.Recorder, applyColor bool) {
		if clipBlurNoGrow {
			r.PushClip(rectToPath(worldBounds), gfxgo.FillNonZero)
		}
		pushed := 0
		if applyColor && hasDAGColor {
			r.PushLayer(gfxgo.LayerSpec{
				Isolated: true,
				Filter:   gfxgo.ColorMatrixFilter{Matrix: dagMat},
			})
			pushed++
		}
		if alphaOutsetRad < -1e-4 {
			r.PushLayer(gfxgo.LayerSpec{
				Isolated: true,
				Filter:   gfxgo.SoftEdgeFilter{Radius: math.Max(-alphaOutsetRad*filterScale, 0.5)},
			})
			pushed++
		} else if alphaOutsetRad > 1e-4 {
			r.PushLayer(gfxgo.LayerSpec{
				Isolated: true,
				Filter: gfxgo.GlowFilter{
					Radius:   math.Max(alphaOutsetRad*filterScale*0.5, 0.5),
					Color:    gfxgo.White,
					GlowOnly: false,
				},
			})
			pushed++
		}
		if se := eff.SoftEdge; se != nil && se.Radius > 0 {
			radPx := math.Max(se.Radius*filterScale, 0.5)
			r.PushLayer(gfxgo.LayerSpec{
				Isolated: true,
				Filter:   gfxgo.SoftEdgeFilter{Radius: radPx},
			})
			pushed++
		}
		if bl := eff.Blur; bl != nil && bl.Radius > 0 {
			sigma := math.Max(bl.Radius*filterScale*0.5, 0.5)
			r.PushLayer(gfxgo.LayerSpec{
				Isolated: true,
				Filter:   gfxgo.BlurFilter{Radius: sigma},
			})
			pushed++
		}
		draw(r)
		for pushed > 0 {
			r.PopLayer()
			pushed--
		}
		if clipBlurNoGrow {
			r.PopClip()
		}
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
		drawFilteredBody(rec, false)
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
		drawFilteredBody(rec, false)
		rec.PopLayer()
	}
	if rf := eff.Reflection; rf != nil && !worldBounds.Empty() {
		reflMat, reflBounds := computeReflectionTransformMatrix(rf, worldBounds, localMat, distScale)
		if !reflBounds.Empty() {
			maskScene := buildReflectionMaskScene(reflBounds, rf, localMat)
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
			drawFilteredBody(rec, true)
			rec.PopLayer()
			rec.Restore()
		}
	}
	if includeBody {
		if is := eff.InnerShadow; is != nil {
			ox, oy := computeInnerShadowOffset(is, localMat, filterScale)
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
			drawFilteredBody(rec, true)
			rec.PopLayer()
		} else {
			drawFilteredBody(rec, true)
		}
	}
}

// recordWithEffectsMatrix 携带局部变换矩阵按标准视觉合成顺序叠加外阴影、发光、柔边、模糊、内阴影与倒影效果
// 入参: rec gfxgo命令录制器, eff 视觉效果集合, worldBounds 世界空间本体包围盒, localMat 对象局部变换矩阵, distScale 效果偏移距离倍率, filterScale 滤镜像素缩放倍率, draw 本体绘制闭包
func recordWithEffectsMatrix(rec *gfxgo.Recorder, eff *SceneEffects, worldBounds gfxgo.Rect, localMat gfxgo.Matrix, distScale, filterScale float64, draw func(r *gfxgo.Recorder)) {
	RecordSceneEffects(rec, eff, worldBounds, localMat, distScale, filterScale, true, draw)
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

// computePageViewport 按页面逻辑尺寸、DPI、Scale与局部像素Region视口计算输出像素尺寸、有效缩放倍率与视口变换矩阵并拦截非有限与溢出尺寸
// 入参: page 页面场景, opts 渲染选项
// 返回: int 输出像素宽度, int 输出像素高度, float64 有效像素缩放倍率, gfxgo.Matrix 逻辑到像素视口变换矩阵, error 页面或视口尺寸非法错误
func computePageViewport(page *PageScene, opts RenderOptions) (pxW, pxH int, scale float64, transform gfxgo.Matrix, err error) {
	if page == nil || !isFiniteFloat(page.Width) || !isFiniteFloat(page.Height) || page.Width <= 0 || page.Height <= 0 {
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: empty page dimensions", ErrInvalidArgument)
	}
	dpi := opts.DPI
	if !isFiniteFloat(dpi) || dpi < 0 {
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: invalid render DPI", ErrInvalidArgument)
	}
	if dpi == 0 {
		dpi = defaultRenderDPI
	}
	mul := opts.Scale
	if !isFiniteFloat(mul) || mul < 0 {
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: invalid render scale", ErrInvalidArgument)
	}
	if mul == 0 {
		mul = 1.0
	}
	scale = (dpi / 72.0) * mul
	if !isFiniteFloat(scale) || scale <= 0 {
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: invalid render scale", ErrInvalidArgument)
	}
	if opts.Region != nil {
		if opts.Region.Empty() {
			return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: empty render region", ErrInvalidArgument)
		}
		rw := int64(opts.Region.Max.X) - int64(opts.Region.Min.X)
		rh := int64(opts.Region.Max.Y) - int64(opts.Region.Min.Y)
		if rw <= 0 || rh <= 0 || rw > math.MaxInt32 || rh > math.MaxInt32 {
			return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: render region dimensions overflow", ErrLimitExceeded)
		}
		pxW = int(rw)
		pxH = int(rh)
		transform = gfxgo.Translate(-float64(opts.Region.Min.X), -float64(opts.Region.Min.Y)).Mul(gfxgo.Scale(scale, scale))
		return pxW, pxH, scale, transform, nil
	}
	wF := math.Ceil(page.Width * scale)
	hF := math.Ceil(page.Height * scale)
	if !isFiniteFloat(wF) || !isFiniteFloat(hF) || wF < 1 || hF < 1 || wF > float64(math.MaxInt32) || hF > float64(math.MaxInt32) {
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("%w: page viewport dimensions overflow", ErrLimitExceeded)
	}
	pxW = int(wF)
	pxH = int(hF)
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

// resolveSceneRecursionLimits 按gfxgo.Limits与容器最大深度配置解析场景组与效果组递归上限（负值表示不限）
// 入参: limits 可选渲染资源上限, containerMaxDepth 容器最大嵌套深度配置（<0不限，0默认）
// 返回: int 生效场景组最大递归深度, int 生效效果组最大递归深度
func resolveSceneRecursionLimits(limits *gfxgo.Limits, containerMaxDepth int) (int, int) {
	if containerMaxDepth < 0 {
		return -1, -1
	}
	if limits != nil && (limits.MaxPixels < 0 || limits.MaxMemoryBytes < 0 || limits.MaxLayers < 0) {
		return -1, -1
	}
	maxGroup := maxSceneGroupRecursionDepth
	maxEffect := maxEffectGroupRecursionDepth
	if containerMaxDepth > maxGroup {
		maxGroup = containerMaxDepth
	}
	if limits != nil && limits.MaxLayers > maxGroup {
		maxGroup = limits.MaxLayers
	}
	if limits != nil && limits.MaxLayers > maxEffect {
		if scaled := limits.MaxLayers / 8; scaled > maxEffect {
			maxEffect = scaled
		}
	}
	return maxGroup, maxEffect
}

// resolveColorGlyphMaxLayers 根据渲染资源上限解析COLR v1最大展开图层数（0采用默认2048，负值不限）
// 入参: limits 可选渲染资源上限
// 返回: int 生效COLR v1最大图层数
func resolveColorGlyphMaxLayers(limits *gfxgo.Limits) int {
	if limits == nil {
		return 0
	}
	if limits.MaxLayers < 0 || limits.MaxMemoryBytes < 0 || limits.MaxPixels < 0 {
		return -1
	}
	if limits.MaxLayers > 0 {
		return limits.MaxLayers
	}
	return 0
}

// rendererContainerMaxDepth 提取Reader底层OPC容器的MaxDepth配置（未绑定容器时返回0）
// 入参: rd 只读阅读器指针
// 返回: int 容器最大嵌套深度配置
func rendererContainerMaxDepth(rd *Reader) int {
	if rd != nil && rd.pkg != nil {
		return rd.pkg.maxDepth
	}
	return 0
}

// compilePageSceneToGFXScaledWithLimits 携带诊断回调与资源上限将PageScene编译为不可变gfxgo.Scene
// 入参: ctx 取消上下文, page 页面场景, fonts 字体目录, imgCache 共享图像缓存, scale 像素缩放倍率, warn 非致命诊断回调函数, limits 可选资源限制配置
// 返回: *gfxgo.Scene 编译后的不可变gfxgo场景, error 参数、限制或取消错误
func compilePageSceneToGFXScaledWithLimits(ctx context.Context, page *PageScene, fonts *fontCatalog, imgCache *renderImageCache, scale float64, warn WarningFunc, limits *gfxgo.Limits) (*gfxgo.Scene, error) {
	return compilePageSceneToGFXScaledWithDepth(ctx, page, fonts, imgCache, scale, warn, limits, 0)
}

// compilePageSceneToGFXScaledWithDepth 携带诊断回调、资源上限与容器深度配置将PageScene编译为不可变gfxgo.Scene
// 入参: ctx 取消上下文, page 页面场景, fonts 字体目录, imgCache 共享图像缓存, scale 像素缩放倍率, warn 非致命诊断回调函数, limits 可选资源限制配置, containerMaxDepth 容器最大嵌套深度配置
// 返回: *gfxgo.Scene 编译后的不可变gfxgo场景, error 参数、限制或取消错误
func compilePageSceneToGFXScaledWithDepth(ctx context.Context, page *PageScene, fonts *fontCatalog, imgCache *renderImageCache, scale float64, warn WarningFunc, limits *gfxgo.Limits, containerMaxDepth int) (*gfxgo.Scene, error) {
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
	if !isFiniteFloat(scale) || scale <= 0 {
		scale = 1.0
	}
	maxGroup, maxEffect := resolveSceneRecursionLimits(limits, containerMaxDepth)
	var vp gfxgo.Rect
	hasVP := isFiniteFloat(page.Width) && isFiniteFloat(page.Height) && page.Width > 0 && page.Height > 0
	if hasVP {
		vp = gfxgo.RectXYWH(0, 0, page.Width, page.Height)
	}
	gfr := &glyphFaceResolver{fonts: fonts, imgCache: imgCache}
	rc := &renderContext{
		ctx:            ctx,
		fonts:          fonts,
		imgCache:       imgCache,
		gfr:            gfr,
		warning:        warn,
		limits:         limits,
		scale:          scale,
		ctm:            gfxgo.Identity(),
		viewport:       vp,
		hasViewport:    hasVP,
		maxDepth:       maxGroup,
		maxEffectDepth: maxEffect,
	}
	rec := gfxgo.NewRecorder()
	if err := recordSceneElements(rec, page.Elements, rc); err != nil {
		return nil, err
	}
	if rc.err != nil {
		return nil, rc.err
	}
	return rec.Finish(), nil
}

// recordSceneElements 递归将SceneElement序列（含带效果合成组与裁剪栈）录制到gfxgo.Recorder并按Limits与ContainerLimits控制递归深度
// 入参: rec gfxgo命令录制器, elems 场景元素切片, rc 场景编译状态
// 返回: error 上下文取消或资源上限错误
func recordSceneElements(rec *gfxgo.Recorder, elems []SceneElement, rc *renderContext) error {
	maxGroupDepth := rc.effectiveMaxDepth()
	if maxGroupDepth >= 0 && rc.depth >= maxGroupDepth {
		return nil
	}
	maxEffDepth := rc.effectiveMaxEffectDepth()
	type groupFrame struct {
		pushedLayer bool
		prevCTM     gfxgo.Matrix
	}
	groupStack := make([]groupFrame, 0, 8)
	clipStack := make([]bool, 0, 8)
	for i := 0; i < len(elems); i++ {
		if rc.err != nil {
			return rc.err
		}
		if err := rc.ctx.Err(); err != nil {
			return err
		}
		el := elems[i]
		switch el.Kind {
		case SceneElementPath:
			if el.BlendMode != gfxgo.BlendNormal {
				rec.PushLayer(gfxgo.LayerSpec{Blend: el.BlendMode})
				recordScenePath(rec, el.Path, rc)
				rec.PopLayer()
			} else {
				recordScenePath(rec, el.Path, rc)
			}
		case SceneElementText:
			if el.BlendMode != gfxgo.BlendNormal {
				rec.PushLayer(gfxgo.LayerSpec{Blend: el.BlendMode})
				recordSceneText(rec, el.Text, rc)
				rec.PopLayer()
			} else {
				recordSceneText(rec, el.Text, rc)
			}
		case SceneElementImage:
			if el.BlendMode != gfxgo.BlendNormal {
				rec.PushLayer(gfxgo.LayerSpec{Blend: el.BlendMode})
				recordSceneImage(rec, el.Image, rc)
				rec.PopLayer()
			} else {
				recordSceneImage(rec, el.Image, rc)
			}
		case SceneElementClipPush:
			if el.Clip != nil && !el.Clip.Path.Empty() {
				cp := el.Clip.Path
				if !el.Clip.Matrix.IsZero() && !el.Clip.Matrix.IsIdentity() {
					cp = cp.Transform(el.Clip.Matrix)
				}
				rec.PushClip(cp, el.Clip.Rule)
				clipStack = append(clipStack, true)
			} else {
				clipStack = append(clipStack, false)
			}
		case SceneElementClipPop:
			if len(clipStack) > 0 {
				pushed := clipStack[len(clipStack)-1]
				clipStack = clipStack[:len(clipStack)-1]
				if pushed {
					rec.PopClip()
				}
			}
		case SceneElementGroupPush:
			if !rc.disableEffects && el.Group != nil && hasActiveEffects(el.Group.Effects) && (maxEffDepth < 0 || rc.effectDepth < maxEffDepth) {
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
					if rc.err == nil {
						rc.err = err
					}
					return err
				}
				if subRC.err != nil {
					if rc.err == nil {
						rc.err = subRC.err
					}
					return subRC.err
				}
				subScene := subRec.Finish()
				worldBounds := transformRectBounds(subScene.Bounds(), localMat)
				distScale := matrixScale(localMat)
				filterScale := effectiveRenderScale(rc, localMat)
				rec.Save()
				grpBlend := el.Group.BlendMode
				if grpBlend == gfxgo.BlendNormal {
					grpBlend = el.BlendMode
				}
				useOp := el.Group.Opacity > 0 && el.Group.Opacity < 1
				useLayer := useOp || grpBlend != gfxgo.BlendNormal || el.Group.Isolated
				if useLayer {
					spec := gfxgo.LayerSpec{Blend: grpBlend, Isolated: el.Group.Isolated || useOp || grpBlend != gfxgo.BlendNormal}
					if useOp {
						op := float32(el.Group.Opacity)
						spec.Opacity = &op
					}
					rec.PushLayer(spec)
				}
				recordWithEffectsMatrix(rec, el.Group.Effects, worldBounds, localMat, distScale, filterScale, func(r *gfxgo.Recorder) {
					r.Save()
					if !localMat.IsZero() && !localMat.IsIdentity() {
						r.Concat(localMat)
					}
					r.DrawScene(subScene, gfxgo.Identity(), 1)
					r.Restore()
				})
				if useLayer {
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
				grpBlend := el.Group.BlendMode
				if grpBlend == gfxgo.BlendNormal {
					grpBlend = el.BlendMode
				}
				useOp := el.Group.Opacity > 0 && el.Group.Opacity < 1
				if useOp || grpBlend != gfxgo.BlendNormal || el.Group.Isolated {
					spec := gfxgo.LayerSpec{Blend: grpBlend, Isolated: el.Group.Isolated || useOp || grpBlend != gfxgo.BlendNormal}
					if useOp {
						op := float32(el.Group.Opacity)
						spec.Opacity = &op
					}
					rec.PushLayer(spec)
					pushedLayer = true
				}
			} else if el.BlendMode != gfxgo.BlendNormal {
				rec.PushLayer(gfxgo.LayerSpec{Blend: el.BlendMode, Isolated: true})
				pushedLayer = true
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
		if rc.err != nil {
			return rc.err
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
	for len(clipStack) > 0 {
		pushed := clipStack[len(clipStack)-1]
		clipStack = clipStack[:len(clipStack)-1]
		if pushed {
			rec.PopClip()
		}
	}
	if rc.err != nil {
		return rc.err
	}
	return rc.ctx.Err()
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

// paintNoRotateWithShape 当画刷声明RotateWithShape=false且矩阵含旋转或翻转时将填充展开到未旋转世界空间
// 入参: p 源场景画刷, path 局部矢量路径, mat 元素局部变换矩阵
// 返回: ScenePaint 世界空间画刷, gfxgo.Path 变换后的世界空间路径, bool 是否执行了世界空间展开
func paintNoRotateWithShape(p ScenePaint, path gfxgo.Path, mat gfxgo.Matrix) (ScenePaint, gfxgo.Path, bool) {
	if p.RotateWithShape == nil || *p.RotateWithShape {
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
	wp.RotateWithShape = nil
	if !p.TileRect.Empty() {
		lb := p.Bounds
		if lb.Empty() {
			lb = path.Bounds()
		}
		if !lb.Empty() && lb.Width() > 1e-6 && lb.Height() > 1e-6 {
			l := (p.TileRect.Min.X - lb.Min.X) / lb.Width()
			t := (p.TileRect.Min.Y - lb.Min.Y) / lb.Height()
			r := (lb.Max.X - p.TileRect.Max.X) / lb.Width()
			bt := (lb.Max.Y - p.TileRect.Max.Y) / lb.Height()
			x0 := wb.Min.X + wb.Width()*l
			y0 := wb.Min.Y + wb.Height()*t
			x1 := wb.Max.X - wb.Width()*r
			y1 := wb.Max.Y - wb.Height()*bt
			if x1 > x0 && y1 > y0 {
				wp.TileRect = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
			} else {
				wp.TileRect = p.TileRect.Transform(mat)
			}
		} else {
			wp.TileRect = p.TileRect.Transform(mat)
		}
	}
	switch p.Kind {
	case ScenePaintLinear:
		dir := p.End.Sub(p.Start)
		u := gfxgo.Pt(1, 0)
		if dir.LenSq() > 1e-12 {
			u = dir.Norm()
		}
		gb := wb
		if !wp.TileRect.Empty() {
			gb = wp.TileRect
		}
		wc := gb.Center()
		halfLen := 0.5 * (math.Abs(gb.Width()*u.X) + math.Abs(gb.Height()*u.Y))
		if halfLen <= 1e-6 {
			halfLen = 0.5
		}
		wp.Start = gfxgo.Pt(wc.X-u.X*halfLen, wc.Y-u.Y*halfLen)
		wp.End = gfxgo.Pt(wc.X+u.X*halfLen, wc.Y+u.Y*halfLen)
		wp.Bounds = wb
	case ScenePaintRadial:
		gb := wb
		if !wp.TileRect.Empty() {
			gb = wp.TileRect
		}
		wc := gb.Center()
		ft := p.FillToRect
		if ft[0] != 0 || ft[1] != 0 || ft[2] != 0 || ft[3] != 0 {
			fx := clamp01(0.5 * (ft[0] + (1.0 - ft[2])))
			fy := clamp01(0.5 * (ft[1] + (1.0 - ft[3])))
			wc = gfxgo.Pt(gb.Min.X+gb.Width()*fx, gb.Min.Y+gb.Height()*fy)
		}
		r := math.Max(
			math.Max(wc.Dist(gb.Min), wc.Dist(gb.Max)),
			math.Max(wc.Dist(gfxgo.Pt(gb.Max.X, gb.Min.Y)), wc.Dist(gfxgo.Pt(gb.Min.X, gb.Max.Y))),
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

// recordScenePath 将单个ScenePath元素（含图案、路径渐变、RotateWithShape=false、复合线型与视觉效果）录制到gfxgo.Recorder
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
				r.Fill(worldPath, p.FillRule, scenePaintToGFXForPathWithContext(rc, worldFill, &worldPath))
			} else {
				r.Fill(p.Path, p.FillRule, scenePaintToGFXForPathWithContext(rc, p.Fill, &p.Path))
			}
		}
		if hasStroke {
			strokePath, arrows := resolveSceneStrokeArrowSpec(p.Path, p.Stroke)
			emitStrokeAndArrows := func(r *gfxgo.Recorder) {
				sp := scenePaintToGFXForPathWithContext(rc, p.Stroke.Paint, &p.Path)
				if !strokePath.Empty() {
					recordStrokeWithCompound(r, strokePath, p.Stroke, sp)
				}
				for _, ar := range arrows {
					if ar.strokeOnly {
						r.Stroke(ar.path, gfxgo.StrokeStyle{
							Width:      p.Stroke.Width,
							Cap:        gfxgo.CapRound,
							Join:       gfxgo.JoinMiter,
							MiterLimit: new(8.0),
						}, sp)
					} else {
						r.Fill(ar.path, gfxgo.FillNonZero, sp)
					}
				}
			}
			if noRotFill {
				r.Save()
				if hasMat {
					r.Concat(p.Matrix)
				}
				emitStrokeAndArrows(r)
				r.Restore()
			} else {
				emitStrokeAndArrows(r)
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

// invertAffine2D 对二维仿射矩阵求逆以支持将页面视口反算回局部文本坐标系
// 入参: m 源二维仿射矩阵
// 返回: gfxgo.Matrix 逆仿射矩阵, bool 矩阵是否可逆
func invertAffine2D(m gfxgo.Matrix) (gfxgo.Matrix, bool) {
	if m.IsZero() || m.IsIdentity() {
		return gfxgo.Identity(), true
	}
	a := m.AffineParams()
	det := a[0]*a[3] - a[1]*a[2]
	if !isFiniteFloat(det) || math.Abs(det) <= 1e-12 {
		return gfxgo.Matrix{}, false
	}
	invDet := 1.0 / det
	ia := a[3] * invDet
	ib := -a[1] * invDet
	ic := -a[2] * invDet
	id := a[0] * invDet
	ie := (a[2]*a[5] - a[3]*a[4]) * invDet
	ifv := (a[1]*a[4] - a[0]*a[5]) * invDet
	if !isFiniteFloat(ia) || !isFiniteFloat(ib) || !isFiniteFloat(ic) || !isFiniteFloat(id) || !isFiniteFloat(ie) || !isFiniteFloat(ifv) {
		return gfxgo.Matrix{}, false
	}
	return gfxgo.Affine(ia, ib, ic, id, ie, ifv), true
}

// computeLocalWaveClipRange 将页面世界视口经总变换矩阵逆变换至文本局部坐标系并返回对应轴裁剪区间
// 入参: viewport 页面世界视口矩形, hasViewport 是否提供有效视口, worldMat 文本局部到页面世界的总仿射矩阵, vertical 是否为竖排波浪线, pad 局部安全外扩边距pt
// 返回: float64 裁剪轴起点, float64 裁剪轴终点, bool 是否有效启用视口裁剪
func computeLocalWaveClipRange(viewport gfxgo.Rect, hasViewport bool, worldMat gfxgo.Matrix, vertical bool, pad float64) (float64, float64, bool) {
	if !hasViewport || viewport.Empty() {
		return 0, 0, false
	}
	inv, ok := invertAffine2D(worldMat)
	if !ok {
		return 0, 0, false
	}
	localVP := transformRectBounds(viewport, inv)
	if localVP.Empty() || !isFiniteFloat(localVP.Min.X) || !isFiniteFloat(localVP.Max.X) || !isFiniteFloat(localVP.Min.Y) || !isFiniteFloat(localVP.Max.Y) {
		return 0, 0, false
	}
	if !isFiniteFloat(pad) || pad < 0 {
		pad = 0
	}
	if vertical {
		return localVP.Min.Y - pad, localVP.Max.Y + pad, true
	}
	return localVP.Min.X - pad, localVP.Max.X + pad, true
}

// appendUnderlineDecor 按17种ECMA-376标准下划线样式生成横排或竖排矢量描边/填充装饰路径并防范非有限与ULP停滞死循环
// 入参: uStyle 生效下划线样式名, vertical 是否为竖排堆叠模式, x0 起点横坐标, y0 起点纵坐标, length 装饰线总长度, size 字号pt, thick 基础线宽pt, uColor 下划线颜色, hasExplicitColor 是否显式指定独立下划线颜色, fdB 填充装饰路径构建器, decors 描边装饰切片指针
func appendUnderlineDecor(uStyle string, vertical bool, x0, y0, length, size, thick float64, uColor gfxgo.Color, hasExplicitColor bool, fdB *gfxgo.PathBuilder, decors *[]textStrokeDecor) {
	appendUnderlineDecorClipped(uStyle, vertical, x0, y0, length, size, thick, uColor, hasExplicitColor, 0, 0, false, fdB, decors)
}

// appendUnderlineDecorClipped 支持可选局部轴视口裁剪生成17种ECMA-376标准下划线路径并消除长波浪下划线4096段波长变形
// 入参: uStyle 生效下划线样式名, vertical 是否为竖排堆叠模式, x0 起点横坐标, y0 起点纵坐标, length 装饰线总长度, size 字号pt, thick 基础线宽pt, uColor 下划线颜色, hasExplicitColor 是否显式指定独立下划线颜色, clipMin 裁剪轴起点, clipMax 裁剪轴终点, hasClip 是否启用视口裁剪, fdB 填充装饰路径构建器, decors 描边装饰切片指针
func appendUnderlineDecorClipped(uStyle string, vertical bool, x0, y0, length, size, thick float64, uColor gfxgo.Color, hasExplicitColor bool, clipMin, clipMax float64, hasClip bool, fdB *gfxgo.PathBuilder, decors *[]textStrokeDecor) {
	if !isFiniteFloat(x0) || !isFiniteFloat(y0) || !isFiniteFloat(length) || !isFiniteFloat(size) || !isFiniteFloat(thick) || length <= 0 || size <= 0 || thick <= 0 {
		return
	}
	if vertical {
		if !isFiniteFloat(y0 + length) {
			return
		}
	} else if !isFiniteFloat(x0 + length) {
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
		if !isFiniteFloat(step) || step <= 0 || !isFiniteFloat(amp) {
			return
		}
		stepsF := math.Ceil(length / step)
		if !isFiniteFloat(stepsF) || stepsF <= 0 {
			return
		}
		emitWaveRange := func(startCoord, endCoord, stepLen float64, segCount int64, initSign float64) {
			if segCount <= 0 || endCoord <= startCoord {
				return
			}
			sign := initSign
			if vertical {
				cx := x0 + offset + amp
				if !isFiniteFloat(cx) || !isFiniteFloat(endCoord) {
					return
				}
				lp.MoveTo(gfxgo.Pt(cx, startCoord))
				prev := startCoord
				for i := int64(1); i <= segCount; i++ {
					ny := startCoord + stepLen*float64(i)
					if i == segCount {
						ny = endCoord
					}
					if ny <= prev {
						continue
					}
					my := 0.5 * (prev + ny)
					lp.QuadTo(gfxgo.Pt(cx+sign*amp, my), gfxgo.Pt(cx, ny))
					prev = ny
					sign = -sign
				}
			} else {
				cy := y0 + offset + amp
				if !isFiniteFloat(cy) || !isFiniteFloat(endCoord) {
					return
				}
				lp.MoveTo(gfxgo.Pt(startCoord, cy))
				prev := startCoord
				for i := int64(1); i <= segCount; i++ {
					nx := startCoord + stepLen*float64(i)
					if i == segCount {
						nx = endCoord
					}
					if nx <= prev {
						continue
					}
					mx := 0.5 * (prev + nx)
					lp.QuadTo(gfxgo.Pt(mx, cy+sign*amp), gfxgo.Pt(nx, cy))
					prev = nx
					sign = -sign
				}
			}
		}
		if hasClip && isFiniteFloat(clipMin) && isFiniteFloat(clipMax) {
			origin := x0
			if vertical {
				origin = y0
			}
			endCoord := origin + length
			if !isFiniteFloat(endCoord) || endCoord <= origin {
				return
			}
			visStart := math.Max(origin, clipMin-step)
			visEnd := math.Min(endCoord, clipMax+step)
			if visEnd <= visStart {
				return
			}
			realStep := length / stepsF
			if !isFiniteFloat(realStep) || realStep <= 0 {
				return
			}
			if visStart+realStep <= visStart {
				return
			}
			iStartF := math.Floor((visStart-origin)/realStep) + 1
			if iStartF < 1 {
				iStartF = 1
			}
			iEndF := math.Ceil((visEnd - origin) / realStep)
			if iEndF > stepsF {
				iEndF = stepsF
			}
			if iEndF < iStartF {
				return
			}
			segCountF := iEndF - iStartF + 1
			startPos := origin + (iStartF-1)*realStep
			if iStartF <= 1 {
				startPos = origin
			}
			endPos := origin + iEndF*realStep
			if iEndF >= stepsF {
				endPos = endCoord
			}
			if !isFiniteFloat(startPos) || !isFiniteFloat(endPos) || endPos <= startPos {
				return
			}
			initSign := 1.0
			if int64(math.Mod(iStartF-1, 2)) != 0 {
				initSign = -1.0
			}
			const maxClippedWaveSegments = 1 << 20
			if segCountF > maxClippedWaveSegments {
				emitWaveRange(startPos, endPos, (endPos-startPos)/float64(maxClippedWaveSegments), maxClippedWaveSegments, initSign)
			} else {
				emitWaveRange(startPos, endPos, realStep, int64(segCountF), initSign)
			}
		} else {
			steps := int64(maxWaveUnderlineSegments)
			if stepsF < float64(maxWaveUnderlineSegments) {
				steps = int64(max(1, int(stepsF)))
			}
			origin := x0
			if vertical {
				origin = y0
			}
			emitWaveRange(origin, origin+length, length/float64(steps), steps, 1.0)
		}
		if p := lp.Build(); !p.Empty() {
			*decors = append(*decors, textStrokeDecor{path: p, width: width, color: uColor})
		}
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
	case "singleAccounting":
		accDrop := math.Max(size*0.09, thick*1.2)
		addLine(accDrop+thick*0.5, math.Max(thick*0.85, 0.45), nil)
	case "doubleAccounting":
		accDrop := math.Max(size*0.08, thick*1.1)
		gap := math.Max(thick*2.0, 1.3)
		w := math.Max(thick*0.80, 0.45)
		var lp gfxgo.PathBuilder
		if vertical {
			lp.MoveTo(gfxgo.Pt(x0+accDrop, y0))
			lp.LineTo(gfxgo.Pt(x0+accDrop, y0+length))
			lp.MoveTo(gfxgo.Pt(x0+accDrop+gap, y0))
			lp.LineTo(gfxgo.Pt(x0+accDrop+gap, y0+length))
		} else {
			lp.MoveTo(gfxgo.Pt(x0, y0+accDrop))
			lp.LineTo(gfxgo.Pt(x0+length, y0+accDrop))
			lp.MoveTo(gfxgo.Pt(x0, y0+accDrop+gap))
			lp.LineTo(gfxgo.Pt(x0+length, y0+accDrop+gap))
		}
		*decors = append(*decors, textStrokeDecor{path: lp.Build(), width: w, color: uColor})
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

// resolveTextScaleX 统一计算SceneText在CharScaleX与竖排纵中横(Vertical&&Kumimoji)下的有效横向缩放比例
// 入参: t 场景文本图元, size 生效字号pt, rawGlyphSpan 已解析字形序列未缩放跨度(<=0时按需测量回退), fonts 字体目录
// 返回: float64 有效横向缩放比例
func resolveTextScaleX(t *SceneText, size, rawGlyphSpan float64, fonts *fontCatalog) float64 {
	scaleX := t.CharScaleX
	if !isFiniteFloat(scaleX) || scaleX <= 0 {
		scaleX = 1.0
	}
	if t.Vertical && t.Kumimoji {
		rawSpan := rawGlyphSpan
		baseCnt := 0
		if len(t.Glyphs) > 0 {
			var gfr glyphFaceResolver
			if t.CharSpacing != 0 && fonts != nil {
				gfr = glyphFaceResolver{fonts: fonts}
			}
			for i := range t.Glyphs {
				g := &t.Glyphs[i]
				if rawGlyphSpan <= 0 {
					if endX := g.X + g.Advance; endX > rawSpan {
						rawSpan = endX
					}
				}
				face := g.face
				gid := g.GID
				if face == nil && t.CharSpacing != 0 && fonts != nil {
					face, gid = resolveSceneGlyphFaceAndGIDFast(g, t, &gfr)
				}
				if !((face != nil && gid != 0 && face.IsMarkGlyph(gid)) || isCombiningMarkRune(g.Rune)) {
					baseCnt++
				}
			}
		}
		if rawSpan <= 0 && fonts != nil && t.Text != "" {
			posGlyphs, _ := fonts.measureRunesWithOpenType(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text, false, t.OpenType)
			for _, pg := range posGlyphs {
				if endX := pg.X + pg.Advance; endX > rawSpan {
					rawSpan = endX
				}
				if !((pg.Face != nil && pg.GID != 0 && pg.Face.IsMarkGlyph(pg.GID)) || isCombiningMarkRune(pg.Rune)) {
					baseCnt++
				}
			}
			if rawSpan <= 0 {
				rawSpan = fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text)
			}
		}
		if baseCnt == 0 && t.Text != "" {
			for _, r := range t.Text {
				if !isCombiningMarkRune(r) {
					baseCnt++
				}
			}
		}
		if rawSpan <= 0 && t.Width > 0 {
			rawSpan = t.Width
		}
		if rawSpan <= 0 && t.Text != "" {
			rawSpan = size * float64(utf8.RuneCountInString(t.Text)) * 0.6
		}
		totalSpacing := 0.0
		if baseCnt > 1 && isFiniteFloat(t.CharSpacing) {
			totalSpacing = float64(baseCnt-1) * t.CharSpacing
		}
		if rawSpan > 0 && rawSpan*scaleX+totalSpacing > size {
			if size > totalSpacing {
				scaleX = (size - totalSpacing) / rawSpan
			} else if rawSpan+totalSpacing > 0 {
				scaleX = size / (rawSpan + totalSpacing)
			}
		}
	}
	return scaleX
}

// resolveTextDecorLineWidth 统一计算水平文本装饰线在CharScaleX与纵中横下的有效绘制宽度
// 入参: t 场景文本图元, size 生效字号pt, scaleX 有效横向缩放比例, measuredEnd 字形缩放与字距累计后的实际右边界, fonts 字体目录
// 返回: float64 装饰线有效宽度pt
func resolveTextDecorLineWidth(t *SceneText, size, scaleX, measuredEnd float64, fonts *fontCatalog) float64 {
	hasScaleX := math.Abs(scaleX-1.0) > 1e-4
	isKumimojiHorz := t.Vertical && t.Kumimoji
	if hasScaleX || isKumimojiHorz {
		if measuredEnd > 0 {
			return measuredEnd
		}
		if fonts != nil && t.Text != "" {
			if w := fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text); w > 0 {
				baseCnt := 0
				for _, r := range t.Text {
					if !isCombiningMarkRune(r) {
						baseCnt++
					}
				}
				return w*scaleX + float64(max(baseCnt-1, 0))*t.CharSpacing
			}
		}
		if t.Width > 0 {
			if isKumimojiHorz && scaleX < 1.0-1e-4 && t.Width > size {
				return t.Width * scaleX
			}
			return t.Width
		}
		return 0
	}
	lineW := t.Width
	if lineW <= 0 {
		lineW = measuredEnd
	}
	if lineW <= 0 && fonts != nil && t.Text != "" {
		lineW = fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text) * scaleX
	}
	return lineW
}

// resolveTextPaintTarget 汇总文本单色轮廓、GlyphRun、COLR彩色图层与装饰线真实联合包围盒并构造非空画刷目标路径
// 入参: p 原始文本画刷, tr 展开后的文本渲染数据指针
// 返回: ScenePaint 补齐包围盒后的画刷副本, gfxgo.Path 目标轮廓或包围盒路径
func resolveTextPaintTarget(p ScenePaint, tr *textBuildResult) (ScenePaint, gfxgo.Path) {
	var unionB gfxgo.Rect
	addRect := func(r gfxgo.Rect) {
		if r.Empty() {
			return
		}
		if unionB.Empty() {
			unionB = r
		} else {
			unionB = unionB.Union(r)
		}
	}
	if tr != nil {
		if !tr.glyphPath.Empty() {
			addRect(tr.glyphPath.Bounds())
		}
		for i := range tr.glyphRuns {
			addRect(tr.glyphRuns[i].Bounds)
		}
		for i := range tr.colorLayers {
			if !tr.colorLayers[i].path.Empty() {
				addRect(tr.colorLayers[i].path.Bounds())
			}
		}
		if !tr.fillDecor.Empty() {
			addRect(tr.fillDecor.Bounds())
		}
		for i := range tr.strokeDecors {
			if !tr.strokeDecors[i].path.Empty() {
				addRect(tr.strokeDecors[i].path.Bounds())
			}
		}
		if unionB.Empty() {
			addRect(tr.bounds)
		}
	}
	if p.Bounds.Empty() && !unionB.Empty() {
		p.Bounds = unionB
	}
	if tr != nil && !tr.glyphPath.Empty() {
		return p, tr.glyphPath
	}
	if !unionB.Empty() {
		return p, rectToPath(unionB)
	}
	return p, gfxgo.Path{}
}

// buildTextDecorOnly 仅构建SceneText的下划线、删除线、双删除线与着重号装饰路径，不提取字形轮廓、彩色图层或位图
// 入参: t 场景文本图元, fonts 字体目录
// 返回: gfxgo.Path 填充型装饰路径, []textStrokeDecor 描边型装饰线切片
func buildTextDecorOnly(t *SceneText, fonts *fontCatalog) (gfxgo.Path, []textStrokeDecor) {
	return buildTextDecorOnlyWithClip(t, fonts, nil, gfxgo.Rect{}, false, gfxgo.Identity())
}

// buildTextDecorOnlyWithClip 支持共享字形字体解析器与页面视口裁剪仅构建SceneText装饰线路径
// 入参: t 场景文本图元, fonts 字体目录, sharedGFR 可选复用字形字体解析器, viewport 页面世界视口, hasViewport 是否启用视口裁剪, worldMat 文本局部到页面世界的总仿射矩阵
// 返回: gfxgo.Path 填充型装饰路径, []textStrokeDecor 描边型装饰线切片
func buildTextDecorOnlyWithClip(t *SceneText, fonts *fontCatalog, sharedGFR *glyphFaceResolver, viewport gfxgo.Rect, hasViewport bool, worldMat gfxgo.Matrix) (gfxgo.Path, []textStrokeDecor) {
	if t == nil {
		return gfxgo.Path{}, nil
	}
	uStyle := effectiveUnderlineStyle(t)
	hasEmphasis := t.EmphasisMark != "" && !strings.EqualFold(t.EmphasisMark, "none")
	if uStyle == "" && !t.Strikeout && !t.DoubleStrike && !hasEmphasis {
		return gfxgo.Path{}, nil
	}
	size := t.FontSize
	if !isFiniteFloat(size) || size <= 0 {
		size = 11
	}
	ascMetric := size * 0.85
	if fonts != nil {
		if a, _, _ := fonts.lineMetricsWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size); a > 0 {
			ascMetric = a
		}
	}
	baseY := t.Baseline
	if baseY == 0 {
		baseY = t.Y + ascMetric
	}
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	isKumimojiHorz := t.Vertical && t.Kumimoji
	isStackVert := t.Vertical && !isKumimojiHorz && isVerticalStackMode(vMode)
	hasExplicitScaleX := isFiniteFloat(t.CharScaleX) && t.CharScaleX > 0 && math.Abs(t.CharScaleX-1.0) > 1e-4
	needSlots := isStackVert || uStyle == "words" || hasEmphasis
	needMeasure := needSlots || t.Width <= 0 || isKumimojiHorz || hasExplicitScaleX || t.CharSpacing != 0
	type decorGlyph struct {
		r       rune
		gid     uint16
		x       float64
		advance float64
		face    *basefont.Face
	}
	var glyphs []decorGlyph
	if len(t.Glyphs) > 0 && needMeasure {
		glyphs = make([]decorGlyph, len(t.Glyphs))
		needFace := isStackVert || uStyle == "words" || t.CharSpacing != 0 || isKumimojiHorz
		gfr := sharedGFR
		if gfr == nil {
			gfr = &glyphFaceResolver{fonts: fonts}
		}
		for i := range t.Glyphs {
			sg := &t.Glyphs[i]
			face := sg.face
			gid := sg.GID
			if needFace && (face == nil || gid == 0) {
				face, gid = resolveSceneGlyphFaceAndGIDFast(sg, t, gfr)
			}
			glyphs[i] = decorGlyph{r: sg.Rune, gid: gid, x: sg.X, advance: sg.Advance, face: face}
		}
	} else if (needSlots || (t.Width <= 0 && t.CharSpacing != 0) || isKumimojiHorz || hasExplicitScaleX) && t.Text != "" && fonts != nil {
		posGlyphs, _ := fonts.measureRunesWithOpenType(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text, false, t.OpenType)
		glyphs = make([]decorGlyph, len(posGlyphs))
		for i, pg := range posGlyphs {
			glyphs[i] = decorGlyph{r: pg.Rune, gid: pg.GID, x: pg.X, advance: pg.Advance, face: pg.Face}
		}
	}
	rawGlyphSpan := 0.0
	for _, g := range glyphs {
		if endX := g.x + g.advance; endX > rawGlyphSpan {
			rawGlyphSpan = endX
		}
	}
	scaleX := resolveTextScaleX(t, size, rawGlyphSpan, fonts)
	hasScaleX := math.Abs(scaleX-1.0) > 1e-4
	type vertGlyphSlot struct {
		r       rune
		topY    float64
		botY    float64
		centerY float64
	}
	var vertSlots []vertGlyphSlot
	colTop := baseY - ascMetric
	colBot := colTop
	measuredEnd := 0.0
	var isMarkFlags []bool
	var glyphVisualX []float64
	if len(glyphs) > 0 && (needMeasure || hasScaleX) {
		isMarkFlags = make([]bool, len(glyphs))
		glyphVisualX = make([]float64, len(glyphs))
		spacingAcc := 0.0
		seenBase := false
		curY := baseY
		for i, g := range glyphs {
			isMark := (g.face != nil && g.gid != 0 && g.face.IsMarkGlyph(g.gid)) || isCombiningMarkRune(g.r)
			isMarkFlags[i] = isMark
			if !isMark {
				if seenBase {
					spacingAcc += t.CharSpacing
				}
				seenBase = true
			}
			gx := g.x*scaleX + spacingAcc
			glyphVisualX[i] = gx
			adv := g.advance * scaleX
			if !isMark {
				if endX := gx + adv; endX > measuredEnd {
					measuredEnd = endX
				}
				if isStackVert {
					vm := resolveVerticalGlyphMetrics(g.face, g.gid, g.r, size, adv, vMode, t.Lang)
					slotTop := curY - ascMetric
					slotBot := slotTop + vm.Step
					slotCenter := slotTop + vm.Step*0.5
					curY += vm.Step + t.CharSpacing
					if slotBot > colBot {
						colBot = slotBot
					}
					vertSlots = append(vertSlots, vertGlyphSlot{r: g.r, topY: slotTop, botY: slotBot, centerY: slotCenter})
				}
			}
		}
	}
	lineW := resolveTextDecorLineWidth(t, size, scaleX, measuredEnd, fonts)
	var fdB gfxgo.PathBuilder
	var strokeDecors []textStrokeDecor
	baseDecorColor := t.Color
	if baseDecorColor.A <= 1e-6 && t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		if rc, ok := scenePaintRepresentativeColor(t.Fill); ok {
			baseDecorColor = rc
		}
	}
	uColor := baseDecorColor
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
					strokeDecors = append(strokeDecors, textStrokeDecor{path: p, width: thick, color: uColor})
				}
			} else {
				cMin, cMax, hasClip := computeLocalWaveClipRange(viewport, hasViewport, worldMat, true, math.Max(size*2, 16))
				appendUnderlineDecorClipped(uStyle, true, ux, colTop, colH, size, thick, uColor, t.UnderlineColor != nil, cMin, cMax, hasClip, &fdB, &strokeDecors)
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
		if hasEmphasis {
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
				strokeDecors = append(strokeDecors, textStrokeDecor{path: rp, width: math.Max(size*0.04, 0.45), color: baseDecorColor})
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
					adv := g.advance * scaleX
					if g.r == ' ' || g.r == '\t' {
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
					strokeDecors = append(strokeDecors, textStrokeDecor{path: p, width: thick, color: uColor})
				}
			} else {
				cMin, cMax, hasClip := computeLocalWaveClipRange(viewport, hasViewport, worldMat, false, math.Max(size*2, 16))
				appendUnderlineDecorClipped(uStyle, false, t.X, uy, lineW, size, thick, uColor, t.UnderlineColor != nil, cMin, cMax, hasClip, &fdB, &strokeDecors)
			}
		}
		if t.DoubleStrike && lineW > 0 {
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.36, lineW, thick*0.85))
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.21, lineW, thick*0.85))
		} else if t.Strikeout && lineW > 0 {
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.30, lineW, thick))
		}
		if hasEmphasis {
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
				if isCombiningMarkRune(g.r) {
					continue
				}
				if empSeenBase {
					empSpacingAcc += t.CharSpacing
				}
				empSeenBase = true
				if g.r == ' ' || g.r == '\t' || g.r == '\n' {
					continue
				}
				cx := t.X + g.x*scaleX + empSpacingAcc + g.advance*scaleX*0.5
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
				strokeDecors = append(strokeDecors, textStrokeDecor{path: rp, width: math.Max(size*0.04, 0.45), color: baseDecorColor})
			}
		}
	}
	return fdB.Build(), strokeDecors
}

// buildTextRenderData 构建SceneText的合并单色字形轮廓、彩色图层、位图字形、竖排修正与全部装饰线路径
// 入参: t 场景文本图元, fonts 字体目录
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderData(t *SceneText, fonts *fontCatalog) textBuildResult {
	return buildTextRenderDataCore(t, fonts, nil, 0)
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
	return buildTextRenderDataWithContext(context.Background(), t, fonts, imgCache, fallbackDPI, allowGlyphRuns, nil)
}

// buildTextRenderDataWithContext 按上下文、字体目录、渲染缓存与资源限额展开SceneText渲染数据
// 入参: ctx 取消上下文, t 场景文本图元, fonts 字体目录, imgCache 共享渲染缓存, fallbackDPI 回退DPI, allowGlyphRuns 是否启用GlyphRun打包, limits 可选资源限额
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderDataWithContext(ctx context.Context, t *SceneText, fonts *fontCatalog, imgCache *renderImageCache, fallbackDPI float64, allowGlyphRuns bool, limits *gfxgo.Limits) textBuildResult {
	return buildTextRenderDataWithContextClip(ctx, t, fonts, imgCache, nil, fallbackDPI, allowGlyphRuns, limits, gfxgo.Rect{}, false, gfxgo.Identity())
}

// buildTextRenderDataWithContextClip 复用页面级字形解析器并按页面视口裁剪波浪下划线展开SceneText渲染数据
// 入参: ctx 取消上下文, t 场景文本图元, fonts 字体目录, imgCache 共享渲染缓存, sharedGFR 可选复用字形字体解析器, fallbackDPI 回退DPI, allowGlyphRuns 是否启用GlyphRun打包, limits 可选资源限额, viewport 页面世界视口, hasViewport 是否启用视口裁剪, worldMat 文本局部到页面世界的总仿射矩阵
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderDataWithContextClip(ctx context.Context, t *SceneText, fonts *fontCatalog, imgCache *renderImageCache, sharedGFR *glyphFaceResolver, fallbackDPI float64, allowGlyphRuns bool, limits *gfxgo.Limits, viewport gfxgo.Rect, hasViewport bool, worldMat gfxgo.Matrix) textBuildResult {
	var res textBuildResult
	size := t.FontSize
	if !isFiniteFloat(size) || size <= 0 {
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
	rawGlyphSpan := 0.0
	for i := range glyphs {
		if endX := glyphs[i].X + glyphs[i].Advance; endX > rawGlyphSpan {
			rawGlyphSpan = endX
		}
	}
	scaleX := resolveTextScaleX(t, size, rawGlyphSpan, fonts)
	var gpB, sbB gfxgo.PathBuilder
	measuredEnd := 0.0
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	isKumimojiHorz := t.Vertical && t.Kumimoji
	isStackVert := t.Vertical && !isKumimojiHorz && isVerticalStackMode(vMode)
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
	gfr := sharedGFR
	if gfr == nil {
		gfr = &glyphFaceResolver{fonts: fonts, imgCache: imgCache}
	}
	for i := range glyphs {
		g := &glyphs[i]
		face, gid := resolveSceneGlyphFaceAndGIDFast(g, t, gfr)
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
		colorLayers, bmpData, bmpFmt, bmpMetrics := resolveSceneGlyphColorPayloadWithContext(ctx, *g, face, gid, fonts, ppem, limits)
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
		synBold := wantWeight >= 600 && ((face == nil && !g.FontBold) || (face != nil && !face.Info.Bold && basefont.EffectiveWeight(face.Info.Weight, face.Info.Bold) < 600))
		synItalic := wantItalic && ((face == nil && !g.FontItalic) || (face != nil && !face.Info.Italic))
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
		if outline.Empty() && len(colorLayers) == 0 && (len(bmpData) == 0 || bmpMetrics.DrawOutlines) && face != nil {
			if p, ok, err := face.Outline(gid); err == nil && ok {
				outline = p
			}
		}
		var gm gfxgo.Matrix
		var slotTop, slotBot, slotCenter float64
		if isStackVert {
			vm := resolveVerticalGlyphMetrics(face, gid, g.Rune, size, adv, vMode, t.Lang)
			if vm.UsedVertSub && len(colorLayers) == 0 && (len(bmpData) == 0 || bmpMetrics.DrawOutlines) {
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
				if cl.LayerOp != ColorGlyphLayerOpPaint {
					var clipBoxP, clipGlyphP gfxgo.Path
					if cl.LayerOp == ColorGlyphLayerOpPushGroup || cl.LayerOp == ColorGlyphLayerOpPushClip {
						if cl.HasClipBox && !cl.ClipBox.Empty() {
							clipBoxP = rectToPath(cl.ClipBox).Transform(gm)
						}
						if !cl.ClipOutline.Empty() {
							clipGlyphP = cl.ClipOutline.Transform(gm)
						}
					}
					res.colorLayers = append(res.colorLayers, textColorLayer{
						glyphIdx:      i,
						alpha:         cl.Alpha,
						clipBoxPath:   clipBoxP,
						clipGlyphPath: clipGlyphP,
						compositeMode: cl.CompositeMode,
						hasComposite:  cl.HasComposite,
						layerOp:       cl.LayerOp,
					})
					continue
				}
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
					layerPaint = transformScenePaintForGlyph(cl.Paint, cl.StopUseForeground, t.Color, gm)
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
					layerOp:       ColorGlyphLayerOpPaint,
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
			if !bmpMetrics.DrawOutlines {
				continue
			}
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
	lineW := resolveTextDecorLineWidth(t, size, scaleX, measuredEnd, fonts)
	var fdB gfxgo.PathBuilder
	uStyle := effectiveUnderlineStyle(t)
	baseDecorColor := t.Color
	if baseDecorColor.A <= 1e-6 && t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		if rc, ok := scenePaintRepresentativeColor(t.Fill); ok {
			baseDecorColor = rc
		}
	}
	uColor := baseDecorColor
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
				cMin, cMax, hasClip := computeLocalWaveClipRange(viewport, hasViewport, worldMat, true, math.Max(size*2, 16))
				appendUnderlineDecorClipped(uStyle, true, ux, colTop, colH, size, thick, uColor, t.UnderlineColor != nil, cMin, cMax, hasClip, &fdB, &res.strokeDecors)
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
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: rp, width: math.Max(size*0.04, 0.45), color: baseDecorColor})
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
				cMin, cMax, hasClip := computeLocalWaveClipRange(viewport, hasViewport, worldMat, false, math.Max(size*2, 16))
				appendUnderlineDecorClipped(uStyle, false, t.X, uy, lineW, size, thick, uColor, t.UnderlineColor != nil, cMin, cMax, hasClip, &fdB, &res.strokeDecors)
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
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: rp, width: math.Max(size*0.04, 0.45), color: baseDecorColor})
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
	if t.Vertical && !t.Kumimoji && isVerticalRotateMode(t.VerticalMode) {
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
	fillIsOpaqueSolid := t.Color.A >= 1.0-1e-6
	if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		fillIsOpaqueSolid = t.Fill.Kind == ScenePaintSolid && t.Fill.Color.A >= 1.0-1e-6
	}
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	allowGlyphRuns := !t.Emboss && !t.Imprint &&
		!hasActiveEffects(t.Effects) &&
		(t.Stroke == nil || t.Stroke.Paint.Kind == ScenePaintNone || t.Stroke.Width <= 0) &&
		fillIsOpaqueSolid &&
		!(t.Vertical && isVerticalStackMode(vMode))
	worldMat := rc.ctm
	if worldMat.IsZero() {
		worldMat = localMat
	} else if hasMat {
		worldMat = worldMat.Mul(localMat)
	}
	tr := buildTextRenderDataWithContextClip(rc.ctx, t, rc.fonts, rc.imgCache, rc.gfr, 0, allowGlyphRuns, rc.limits, rc.viewport, rc.hasViewport, worldMat)
	effScale := effectiveRenderScale(rc, localMat)
	fillPaint := gfxgo.Solid(t.Color)
	if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		fp, paintPath := resolveTextPaintTarget(*t.Fill, &tr)
		fillPaint = scenePaintToGFXForPathCore(rc.ctx, fp, &paintPath, rc.imgCache, rc.fonts, effScale, rc.limits, rc.warning, &rc.err)
		if rc.err != nil {
			rec.Restore()
			return
		}
	}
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
				needIso := tr.colorLayers[li].layerOp != ColorGlyphLayerOpPaint || (tr.colorLayers[li].hasComposite && tr.colorLayers[li].compositeMode != ColorGlyphCompositeSrcOver)
				for lj < len(tr.colorLayers) && tr.colorLayers[lj].glyphIdx == gIdx {
					if tr.colorLayers[lj].layerOp != ColorGlyphLayerOpPaint || (tr.colorLayers[lj].hasComposite && tr.colorLayers[lj].compositeMode != ColorGlyphCompositeSrcOver) {
						needIso = true
					}
					lj++
				}
				if needIso {
					r.PushLayer(gfxgo.LayerSpec{Isolated: true})
				}
				type colrGroupFrame struct {
					clips int
				}
				var grpStack []colrGroupFrame
				var clipStack []int
				for lk := li; lk < lj; lk++ {
					cl := tr.colorLayers[lk]
					switch cl.layerOp {
					case ColorGlyphLayerOpPushGroup:
						clips := 0
						if !cl.clipBoxPath.Empty() {
							r.PushClip(cl.clipBoxPath, gfxgo.FillNonZero)
							clips++
						}
						if !cl.clipGlyphPath.Empty() {
							r.PushClip(cl.clipGlyphPath, gfxgo.FillNonZero)
							clips++
						}
						spec := gfxgo.LayerSpec{Isolated: true}
						if cl.hasComposite && cl.compositeMode != ColorGlyphCompositeSrcOver {
							spec.Blend = colrCompositeToGFXBlend(cl.compositeMode)
						}
						if cl.alpha > 0 && cl.alpha < 1-1e-4 {
							op := float32(clamp01(cl.alpha))
							spec.Opacity = &op
						}
						r.PushLayer(spec)
						grpStack = append(grpStack, colrGroupFrame{clips: clips})
						continue
					case ColorGlyphLayerOpPopGroup:
						if len(grpStack) > 0 {
							top := grpStack[len(grpStack)-1]
							grpStack = grpStack[:len(grpStack)-1]
							r.PopLayer()
							for c := top.clips; c > 0; c-- {
								r.PopClip()
							}
						}
						continue
					case ColorGlyphLayerOpPushClip:
						clips := 0
						if !cl.clipBoxPath.Empty() {
							r.PushClip(cl.clipBoxPath, gfxgo.FillNonZero)
							clips++
						}
						if !cl.clipGlyphPath.Empty() {
							r.PushClip(cl.clipGlyphPath, gfxgo.FillNonZero)
							clips++
						}
						clipStack = append(clipStack, clips)
						continue
					case ColorGlyphLayerOpPopClip:
						if len(clipStack) > 0 {
							cnt := clipStack[len(clipStack)-1]
							clipStack = clipStack[:len(clipStack)-1]
							for cnt > 0 {
								r.PopClip()
								cnt--
							}
						}
						continue
					}
					if cl.path.Empty() {
						continue
					}
					var lp gfxgo.Paint
					fgLayerOpacity := 1.0
					if cl.paint != nil {
						lp = scenePaintToGFXForPathCore(rc.ctx, *cl.paint, &cl.path, rc.imgCache, rc.fonts, effScale, rc.limits, rc.warning, &rc.err)
						if rc.err != nil {
							break
						}
					} else if cl.useForeground {
						al := clamp01(cl.alpha)
						if al <= 1e-6 {
							continue
						}
						lp = fillPaint
						if al < 1-1e-4 {
							if lp.Kind == gfxgo.PaintSolid {
								lp.Color.A *= float32(al)
							} else {
								fgLayerOpacity = al
							}
						}
					} else {
						lp = gfxgo.Solid(cl.color)
					}
					clips := 0
					if !cl.clipBoxPath.Empty() {
						r.PushClip(cl.clipBoxPath, gfxgo.FillNonZero)
						clips++
					}
					if !cl.clipGlyphPath.Empty() {
						r.PushClip(cl.clipGlyphPath, gfxgo.FillNonZero)
						clips++
					}
					useBlend := cl.hasComposite && cl.compositeMode != ColorGlyphCompositeSrcOver
					useOpLayer := fgLayerOpacity < 1-1e-4
					if useBlend || useOpLayer {
						spec := gfxgo.LayerSpec{}
						if useBlend {
							spec.Blend = colrCompositeToGFXBlend(cl.compositeMode)
						}
						if useOpLayer {
							op := float32(fgLayerOpacity)
							spec.Opacity = &op
						}
						r.PushLayer(spec)
					}
					r.Fill(cl.path, gfxgo.FillNonZero, lp)
					if useBlend || useOpLayer {
						r.PopLayer()
					}
					for clips > 0 {
						r.PopClip()
						clips--
					}
				}
				for len(clipStack) > 0 {
					cnt := clipStack[len(clipStack)-1]
					clipStack = clipStack[:len(clipStack)-1]
					for cnt > 0 {
						r.PopClip()
						cnt--
					}
				}
				for len(grpStack) > 0 {
					top := grpStack[len(grpStack)-1]
					grpStack = grpStack[:len(grpStack)-1]
					r.PopLayer()
					for c := top.clips; c > 0; c-- {
						r.PopClip()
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
			sp := scenePaintToGFXForPathCore(rc.ctx, t.Stroke.Paint, &tr.glyphPath, rc.imgCache, rc.fonts, effScale, rc.limits, rc.warning, &rc.err)
			if rc.err == nil {
				recordStrokeWithCompound(r, tr.glyphPath, t.Stroke, sp)
			}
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

// resolveSceneGlyphFaceAndGIDFast 优先直用SceneGlyph内置Face引用，外部仅填FontData时经切片指针快径与内容SHA-256摘要缓存零重复解析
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
		sk := fontSliceKey{ptr: unsafe.SliceData(g.FontData), size: len(g.FontData), index: g.FontIndex}
		if gfr.hasLastSlice && gfr.lastSliceKey == sk {
			face = gfr.lastSliceFace
		} else if gfr.sliceCache != nil {
			if cached := gfr.sliceCache[sk]; cached != nil {
				face = cached
				gfr.lastSliceKey = sk
				gfr.lastSliceFace = cached
				gfr.hasLastSlice = true
			}
		}
		if face == nil {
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
			if face != nil {
				gfr.lastSliceKey = sk
				gfr.lastSliceFace = face
				gfr.hasLastSlice = true
				if gfr.sliceCache == nil {
					gfr.sliceCache = make(map[fontSliceKey]*basefont.Face, 4)
				} else if len(gfr.sliceCache) >= renderImageCacheMaxFaces {
					clear(gfr.sliceCache)
				}
				gfr.sliceCache[sk] = face
			}
		}
	}
	gid := g.GID
	if face != nil {
		if len(g.VariationCoords) > 0 {
			face = applyVariationCoordsToFace(face, g.VariationCoords)
		}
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
		rf, rgid := gfr.fonts.resolveGlyphWithWeight(fam, w, t.Bold || g.Bold, t.Italic || g.Italic, g.Rune)
		if rf != nil && len(g.VariationCoords) > 0 {
			rf = applyVariationCoordsToFace(rf, g.VariationCoords)
		}
		return rf, rgid
	}
	return nil, gid
}

// resolveSceneGlyphColorPayloadWithContext 在指定上下文与资源限额下提取SceneGlyph的COLR矢量图层或彩色位图载荷及度量
// 入参: ctx 取消上下文, g 场景字形, face 解析出的字体面, gid 有效字形编号, fonts 字体目录, ppem 目标位图字号像素, limits 可选资源限额
// 返回: []SceneColorGlyphLayer COLR矢量图层切片, []byte 彩色位图原始字节, string 彩色位图格式, SceneColorGlyphMetrics 位图定位度量
func resolveSceneGlyphColorPayloadWithContext(ctx context.Context, g SceneGlyph, face *basefont.Face, gid uint16, fonts *fontCatalog, ppem int, limits *gfxgo.Limits) ([]SceneColorGlyphLayer, []byte, string, SceneColorGlyphMetrics) {
	maxLayers := resolveColorGlyphMaxLayers(limits)
	if len(g.ColorLayers) > 0 {
		needExpand := maxLayers != 0 && face != nil && gid != 0 && len(g.ColorLayers) >= 2048 && (maxLayers < 0 || maxLayers > len(g.ColorLayers))
		if !needExpand {
			return g.ColorLayers, nil, "", SceneColorGlyphMetrics{}
		}
	}
	if len(g.BitmapData) > 0 {
		return nil, g.BitmapData, g.BitmapFormat, g.BitmapMetrics
	}
	if face == nil || gid == 0 {
		if len(g.ColorLayers) > 0 {
			return g.ColorLayers, nil, "", SceneColorGlyphMetrics{}
		}
		return nil, nil, "", SceneColorGlyphMetrics{}
	}
	if rawLayers, ok := face.ColorGlyphWithOptions(gid, 0, maxLayers); ok && len(rawLayers) > 0 {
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
	if len(g.ColorLayers) > 0 {
		return g.ColorLayers, nil, "", SceneColorGlyphMetrics{}
	}
	var maxPx, maxMem int64
	if limits != nil && (limits.MaxPixels != 0 || limits.MaxMemoryBytes != 0) {
		if limits.MaxPixels > 0 {
			maxPx = limits.MaxPixels
		} else {
			maxPx = -1
		}
		if limits.MaxMemoryBytes > 0 {
			maxMem = limits.MaxMemoryBytes
		} else {
			maxMem = -1
		}
	}
	if data, format, metrics, ok := face.ColorGlyphBitmapWithMetricsContext(ctx, gid, ppem, maxPx, maxMem); ok && len(data) > 0 {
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

// makeSVGTextResolver 构造将gfxgo/svg文本节点桥接至ooxgo fontCatalog矢量字形轮廓（含合成粗斜体）并响应上下文取消的回调函数
// 入参: fonts 字体目录
// 返回: func(context.Context, svg.TextSpan) (gfxgo.Path, error) SVG文本转矢量路径解析回调
func makeSVGTextResolver(fonts *fontCatalog) func(context.Context, svg.TextSpan) (gfxgo.Path, error) {
	if fonts == nil {
		return nil
	}
	return func(ctx context.Context, span svg.TextSpan) (gfxgo.Path, error) {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return gfxgo.Path{}, err
			}
		}
		if span.Text == "" || !isFiniteFloat(span.X) || !isFiniteFloat(span.Y) {
			return gfxgo.Path{}, nil
		}
		size := span.FontSize
		if !isFiniteFloat(size) || size <= 0 {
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
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return gfxgo.Path{}, err
				}
			}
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
// 入参: ctx 取消上下文, svgData SVG原始字节, widthPt 目标宽度pt, heightPt 目标高度pt, scale 像素倍率, maxDim 单边最大像素上限, fonts 字体目录
// 返回: *image.RGBA 光栅化后的预乘RGBA图像, error 解析、取消或光栅化错误
func rasterizeSVGToRGBA(ctx context.Context, svgData []byte, widthPt, heightPt, scale float64, maxDim int, fonts *fontCatalog) (*image.RGBA, error) {
	return rasterizeSVGToRGBAWithLimits(ctx, svgData, widthPt, heightPt, scale, maxDim, fonts, nil)
}

// rasterizeSVGToRGBAWithLimits 携带可选资源限制将SVG矢量数据安全光栅化为预乘RGBA像素图像并防尺寸溢出
// 入参: ctx 取消上下文, svgData SVG原始字节, widthPt 目标宽度pt, heightPt 目标高度pt, scale 像素倍率, maxDim 单边最大像素上限, fonts 字体目录, limits 可选资源限制配置
// 返回: *image.RGBA 光栅化后的预乘RGBA图像, error 解析、限制、取消或光栅化错误
func rasterizeSVGToRGBAWithLimits(ctx context.Context, svgData []byte, widthPt, heightPt, scale float64, maxDim int, fonts *fontCatalog, limits *gfxgo.Limits) (*image.RGBA, error) {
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
	decOpts := svg.DecodeOptions{ResolveText: makeSVGTextResolver(fonts), Limits: resolveSVGDecodeLimits(limits)}
	doc, err := svg.Parse(ctx, bytes.NewReader(svgData), decOpts)
	if err != nil {
		if errors.Is(err, gfxgo.ErrLimit) {
			return nil, fmt.Errorf("%w: %w", ErrLimitExceeded, err)
		}
		return nil, err
	}
	if doc == nil {
		return nil, nil
	}
	scene, err := doc.BuildScene(ctx, decOpts)
	if err != nil {
		if errors.Is(err, gfxgo.ErrLimit) {
			return nil, fmt.Errorf("%w: %w", ErrLimitExceeded, err)
		}
		return nil, err
	}
	if scene == nil {
		return nil, nil
	}
	sw, sh := doc.Width(), doc.Height()
	if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
		if vb, ok := doc.ViewBox(); ok {
			if (!isFiniteFloat(sw) || sw <= 0) && isFiniteFloat(vb.Width()) && vb.Width() > 0 {
				sw = vb.Width()
			}
			if (!isFiniteFloat(sh) || sh <= 0) && isFiniteFloat(vb.Height()) && vb.Height() > 0 {
				sh = vb.Height()
			}
		}
	}
	if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
		b := scene.Bounds()
		if !isFiniteFloat(sw) || sw <= 0 {
			sw = b.Width()
		}
		if !isFiniteFloat(sh) || sh <= 0 {
			sh = b.Height()
		}
	}
	if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
		sw, sh = 100, 100
	}
	if !isFiniteFloat(widthPt) || widthPt <= 0 {
		widthPt = sw
	}
	if !isFiniteFloat(heightPt) || heightPt <= 0 {
		heightPt = sh
	}
	if !isFiniteFloat(scale) || scale <= 0 {
		scale = 2.0
	}
	wF := math.Max(widthPt, 1) * scale
	hF := math.Max(heightPt, 1) * scale
	if !isFiniteFloat(wF) || !isFiniteFloat(hF) || wF <= 0 || hF <= 0 {
		return nil, fmt.Errorf("%w: invalid svg raster dimensions", ErrInvalidArgument)
	}
	if maxDim > 0 {
		if maxDim > math.MaxInt32 {
			maxDim = math.MaxInt32
		}
		maxDimF := float64(maxDim)
		if wF > maxDimF || hF > maxDimF {
			fit := math.Min(maxDimF/wF, maxDimF/hF)
			wF = math.Round(wF * fit)
			hF = math.Round(hF * fit)
		} else {
			wF = math.Ceil(wF)
			hF = math.Ceil(hF)
		}
	} else {
		if limPx, hasLim := resolveRenderPixelLimit(limits, renderMaxDecodePixels); hasLim {
			maxPixels := float64(limPx)
			if area := wF * hF; !isFiniteFloat(area) || area > maxPixels {
				if area <= 0 || !isFiniteFloat(area) {
					return nil, fmt.Errorf("%w: svg raster dimensions overflow", ErrLimitExceeded)
				}
				fit := math.Sqrt(maxPixels / area)
				wF = math.Floor(wF * fit)
				hF = math.Floor(hF * fit)
				if wF < 1 {
					wF = 1
					hF = math.Min(hF, math.Floor(maxPixels))
				}
				if hF < 1 {
					hF = 1
					wF = math.Min(wF, math.Floor(maxPixels))
				}
			} else {
				wF = math.Ceil(wF)
				hF = math.Ceil(hF)
			}
		} else {
			wF = math.Ceil(wF)
			hF = math.Ceil(hF)
		}
	}
	if !isFiniteFloat(wF) || !isFiniteFloat(hF) || wF > math.MaxInt32 || hF > math.MaxInt32 {
		return nil, fmt.Errorf("%w: svg raster dimensions overflow", ErrLimitExceeded)
	}
	pxW := max(1, int(wF))
	pxH := max(1, int(hF))
	if maxDim > 0 {
		pxW = min(maxDim, pxW)
		pxH = min(maxDim, pxH)
	} else if limPx, hasLim := resolveRenderPixelLimit(limits, renderMaxDecodePixels); hasLim {
		if hi, px := bits.Mul64(uint64(pxW), uint64(pxH)); hi != 0 || px > limPx {
			fit := math.Sqrt(float64(limPx) / math.Max(float64(pxW)*float64(pxH), 1))
			pxW = max(1, int(math.Floor(float64(pxW)*fit)))
			pxH = max(1, int(math.Floor(float64(pxH)*fit)))
			if hi2, px2 := bits.Mul64(uint64(pxW), uint64(pxH)); hi2 != 0 || px2 > limPx {
				if pxW >= pxH && pxW > 1 {
					pxW = max(1, int(limPx/uint64(pxH)))
				} else if pxH > 1 {
					pxH = max(1, int(limPx/uint64(pxW)))
				}
			}
		}
	}
	if err := checkBitmapDecodeLimits(pxW, pxH, limits); err != nil {
		return nil, err
	}
	bg := gfxgo.Transparent
	var gLimits gfxgo.Limits
	if limits != nil {
		gLimits = *limits
	}
	return gfxgo.RenderImage(ctx, scene, pxW, pxH, gfxgo.RenderOptions{
		Transform:  gfxgo.Scale(float64(pxW)/sw, float64(pxH)/sh),
		Background: &bg,
		Limits:     gLimits,
	})
}

// rasterizeSVGToFallbackPNG 统一将内嵌SVG矢量数据光栅化为PNG回退字节供DOCX/XLSX/PPTX三格式共享使用，强制挂载字体文本轮廓解析器
// 入参: svgData SVG原始字节, widthPt 目标宽度pt, heightPt 目标高度pt, fonts 字体目录（为nil时使用默认图元字体目录）
// 返回: []byte PNG编码字节切片, bool 是否光栅化成功
func rasterizeSVGToFallbackPNG(svgData []byte, widthPt, heightPt float64, fonts *fontCatalog) ([]byte, bool) {
	rgba, err := rasterizeSVGToRGBA(context.Background(), svgData, widthPt, heightPt, 2.0, 0, fonts)
	if err != nil || rgba == nil {
		return nil, false
	}
	var out bytes.Buffer
	if err := gfxgo.EncodePNG(&out, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
		return nil, false
	}
	return out.Bytes(), true
}

// buildSVGBlipFallbackPNG 校验SVG有效性并以192DPI自适应分辨率上限光栅化为标准PNG回退字节供DOCX/XLSX/PPTX写入复用
// 入参: svgData 原始SVG字节切片, widthPt 目标宽度pt, heightPt 目标高度pt
// 返回: []byte PNG编码字节切片, int 输出像素宽度, int 输出像素高度, error 校验或光栅化错误
func buildSVGBlipFallbackPNG(svgData []byte, widthPt, heightPt float64) ([]byte, int, int, error) {
	if len(svgData) == 0 {
		return nil, 0, 0, fmt.Errorf("%w: empty svg data", ErrNilArgument)
	}
	if !htmlFlowIsSVGBytes(svgData) {
		return nil, 0, 0, fmt.Errorf("%w: invalid svg document", ErrInvalidArgument)
	}
	rgba, err := rasterizeSVGToRGBA(context.Background(), svgData, widthPt, heightPt, 192.0/72.0, 2048, nil)
	if err != nil {
		return nil, 0, 0, err
	}
	if rgba == nil || rgba.Bounds().Dx() <= 0 || rgba.Bounds().Dy() <= 0 {
		return nil, 0, 0, fmt.Errorf("%w: failed to rasterize svg fallback", ErrInvalidArgument)
	}
	var out bytes.Buffer
	if err := gfxgo.EncodePNG(&out, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
		return nil, 0, 0, err
	}
	b := rgba.Bounds()
	return out.Bytes(), b.Dx(), b.Dy(), nil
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
	format := detectSceneImageFormatWithLimits(img.Data, img.Format, rc.limits)
	hasMat := !img.Matrix.IsZero() && !img.Matrix.IsIdentity()
	sc3 := dmlScene3DFromPublic(img.Scene3D)
	sp3 := dmlShape3DFromPublic(img.Shape3D)
	var back3D, front3D []SceneElement
	if dmlHas3D(sp3) {
		rectP := rectToPath(img.Bounds)
		back3D, front3D = dmlBuild3DExtrusionElements(rectP, SolidScenePaint(gfxgo.RGBA8(110, 120, 135, 255)), sp3, sc3, gfxgo.Identity(), builtinDefaultTheme, nil, nil)
	}
	quad3DMat, has3DProj := dmlProject3DQuadMatrix(img.Bounds, sc3, dmlFrontFaceZ(sp3, img.Bounds))
	rec.Save()
	drawBody := func(r *gfxgo.Recorder) {
		if len(back3D) > 0 {
			if err := recordSceneElements(r, back3D, rc); err != nil {
				if rc.err == nil {
					rc.err = err
				}
				return
			}
		}
		if has3DProj {
			r.Save()
			r.Concat(quad3DMat)
		}
		switch format {
		case "svg":
			if cached, err := rc.imgCache.loadSVG(rc.ctx, img.Data, rc.fonts, rc.limits); err == nil && cached.scene != nil {
				sw, sh := cached.w, cached.h
				if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
					b := cached.scene.Bounds()
					sw, sh = b.Width(), b.Height()
				}
				if isFiniteFloat(sw) && isFiniteFloat(sh) && sw > 0 && sh > 0 {
					drawRect, _ := computeImageCropRect(img.Bounds, img.Crop)
					needRasterFX := hasPixelImageEffects(img.ImageEffects) || (img.ImageEffects != nil && img.ImageEffects.Tile)
					if needRasterFX {
						effScale := math.Max(effectiveRenderScale(rc, img.Matrix), 1.0)
						isTile := img.ImageEffects != nil && img.ImageEffects.Tile
						var targetWPt, targetHPt, tileOX, tileOY, tileW, tileH float64
						if isTile {
							natPxW := max(1, int(math.Round(sw)))
							natPxH := max(1, int(math.Round(sh)))
							tileOX, tileOY, tileW, tileH, _, _ = computeTilePatternBox(img.Bounds, natPxW, natPxH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
							targetWPt = math.Max(tileW, 16)
							targetHPt = math.Max(tileH, 16)
						} else {
							targetWPt = math.Max(drawRect.Width(), 16)
							targetHPt = math.Max(drawRect.Height(), 16)
						}
						pxW, pxH, dimErr := computeRasterSVGDims(targetWPt, targetHPt, effScale, rc.limits)
						if dimErr != nil {
							if rc.err == nil && (errors.Is(dimErr, ErrLimitExceeded) || errors.Is(dimErr, gfxgo.ErrLimit)) {
								rc.err = dimErr
							} else if rc.warning != nil {
								rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: dimErr.Error()})
							}
						} else {
							bg := gfxgo.Transparent
							var gLimits gfxgo.Limits
							if rc.limits != nil {
								gLimits = *rc.limits
							}
							if rgbaSVG, rerr := gfxgo.RenderImage(rc.ctx, cached.scene, pxW, pxH, gfxgo.RenderOptions{
								Transform:  gfxgo.Scale(float64(pxW)/sw, float64(pxH)/sh),
								Background: &bg,
								Limits:     gLimits,
							}); rerr == nil && rgbaSVG != nil {
								if sf, serr := gfxgo.SurfaceFromRGBA(rgbaSVG, gfxgo.SRGB()); serr == nil && sf != nil {
									effOK := true
									if hasPixelImageEffects(img.ImageEffects) {
										if effSF, _, ferr := applyImageColorEffectsSurface(rc.ctx, sf, img.ImageEffects); ferr == nil && effSF != nil {
											sf = effSF
										} else if ferr != nil {
											if isContextCancelErr(ferr, rc.ctx) {
												if rc.err == nil {
													rc.err = contextCancelErr(ferr, rc.ctx)
												}
												effOK = false
											} else if rc.warning != nil {
												rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: ferr.Error()})
											}
										}
									}
									if effOK {
										if isTile {
											flip := img.ImageEffects.TileFlip
											if flip == "x" || flip == "y" || flip == "xy" {
												flipped, ferr := buildFlippedTileRGBAWithLimits(surfaceToRGBA(sf), flip, rc.limits)
												if ferr != nil {
													if rc.err == nil {
														rc.err = ferr
													}
													effOK = false
												} else if flipped != nil {
													if fs, serr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); serr == nil {
														sf = fs
														if flip == "x" || flip == "xy" {
															tileW *= 2
														}
														if flip == "y" || flip == "xy" {
															tileH *= 2
														}
													} else if rc.warning != nil {
														rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: serr.Error()})
													}
												}
											}
											if effOK {
												m := gfxgo.Translate(tileOX, tileOY).Mul(gfxgo.Scale(tileW/math.Max(float64(sf.Width), 1), tileH/math.Max(float64(sf.Height), 1)))
												paint := gfxgo.ImagePaint(sf, m, gfxgo.FilterBilinear)
												paint.Image.Spread = gfxgo.SpreadRepeat
												paint.Image.Opacity = float32(opacity)
												r.Fill(rectToPath(img.Bounds), gfxgo.FillNonZero, paint)
											}
										} else {
											r.PushClip(rectToPath(img.Bounds), gfxgo.FillNonZero)
											r.DrawImage(sf, drawRect, gfxgo.FilterBilinear, float32(opacity))
											r.PopClip()
										}
									}
								} else if serr != nil {
									if errors.Is(serr, ErrLimitExceeded) || errors.Is(serr, gfxgo.ErrLimit) {
										if rc.err == nil {
											rc.err = serr
										}
									} else if rc.warning != nil {
										rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: serr.Error()})
									}
								}
							} else if rerr != nil {
								if isContextCancelErr(rerr, rc.ctx) {
									if rc.err == nil {
										rc.err = contextCancelErr(rerr, rc.ctx)
									}
								} else if errors.Is(rerr, gfxgo.ErrLimit) {
									if rc.err == nil {
										rc.err = rerr
									}
								} else if rc.warning != nil {
									rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: rerr.Error()})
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
			} else if err != nil {
				if isContextCancelErr(err, rc.ctx) {
					if rc.err == nil {
						rc.err = contextCancelErr(err, rc.ctx)
					}
				} else if errors.Is(err, ErrLimitExceeded) || errors.Is(err, gfxgo.ErrLimit) {
					if rc.err == nil {
						rc.err = err
					}
				} else if rc.warning != nil {
					rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: err.Error()})
				}
			}
		case "emf", "wmf", "emz", "wmz":
			drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
			needRasterFX := hasPixelImageEffects(img.ImageEffects) || (img.ImageEffects != nil && img.ImageEffects.Tile)
			if needRasterFX {
				effScale := math.Max(effectiveRenderScale(rc, img.Matrix), 1.0)
				isTile := img.ImageEffects != nil && img.ImageEffects.Tile
				var targetWPt, targetHPt, tileOX, tileOY, tileW, tileH float64
				if isTile {
					natWPt, natHPt, ok := metafileNaturalSizePt(img.Data)
					if !ok {
						if !img.Bounds.Empty() {
							natWPt, natHPt = img.Bounds.Width(), img.Bounds.Height()
						} else {
							natWPt, natHPt = 64, 64
						}
					}
					natPxW := max(1, int(math.Round(natWPt*96.0/72.0)))
					natPxH := max(1, int(math.Round(natHPt*96.0/72.0)))
					tileOX, tileOY, tileW, tileH, _, _ = computeTilePatternBox(img.Bounds, natPxW, natPxH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
					targetWPt = math.Max(tileW, 1)
					targetHPt = math.Max(tileH, 1)
				} else {
					targetWPt = math.Max(drawRect.Width(), 1)
					targetHPt = math.Max(drawRect.Height(), 1)
				}
				if rgbaMF, rerr := rasterizeMetafileToRGBAWithLimits(rc.ctx, img.Data, targetWPt, targetHPt, effScale, rc.fonts, rc.imgCache, rc.limits, rc.warning); rerr == nil && rgbaMF != nil {
					if sf, serr := gfxgo.SurfaceFromRGBA(rgbaMF, gfxgo.SRGB()); serr == nil && sf != nil {
						effOK := true
						if hasPixelImageEffects(img.ImageEffects) {
							if effSF, _, ferr := applyImageColorEffectsSurface(rc.ctx, sf, img.ImageEffects); ferr == nil && effSF != nil {
								sf = effSF
							} else if ferr != nil {
								if isContextCancelErr(ferr, rc.ctx) {
									if rc.err == nil {
										rc.err = contextCancelErr(ferr, rc.ctx)
									}
									effOK = false
								} else if rc.warning != nil {
									rc.warning(Diagnostic{Stage: "render", Code: "metafileDecodeFailed", Message: ferr.Error()})
								}
							}
						}
						if effOK {
							if isTile {
								flip := img.ImageEffects.TileFlip
								if flip == "x" || flip == "y" || flip == "xy" {
									flipped, ferr := buildFlippedTileRGBAWithLimits(surfaceToRGBA(sf), flip, rc.limits)
									if ferr != nil {
										if rc.err == nil {
											rc.err = ferr
										}
										effOK = false
									} else if flipped != nil {
										if fs, serr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); serr == nil {
											sf = fs
											if flip == "x" || flip == "xy" {
												tileW *= 2
											}
											if flip == "y" || flip == "xy" {
												tileH *= 2
											}
										} else if rc.warning != nil {
											rc.warning(Diagnostic{Stage: "render", Code: "metafileDecodeFailed", Message: serr.Error()})
										}
									}
								}
								if effOK {
									m := gfxgo.Translate(tileOX, tileOY).Mul(gfxgo.Scale(tileW/math.Max(float64(sf.Width), 1), tileH/math.Max(float64(sf.Height), 1)))
									paint := gfxgo.ImagePaint(sf, m, gfxgo.FilterBilinear)
									paint.Image.Spread = gfxgo.SpreadRepeat
									paint.Image.Opacity = float32(opacity)
									r.Fill(rectToPath(img.Bounds), gfxgo.FillNonZero, paint)
								}
							} else {
								r.PushClip(rectToPath(img.Bounds), gfxgo.FillNonZero)
								r.DrawImage(sf, drawRect, gfxgo.FilterBilinear, float32(opacity))
								r.PopClip()
							}
						}
					} else if serr != nil {
						if errors.Is(serr, ErrLimitExceeded) || errors.Is(serr, gfxgo.ErrLimit) {
							if rc.err == nil {
								rc.err = serr
							}
						} else if rc.warning != nil {
							rc.warning(Diagnostic{Stage: "render", Code: "metafileDecodeFailed", Message: serr.Error()})
						}
					}
				} else if rerr != nil {
					if isContextCancelErr(rerr, rc.ctx) {
						if rc.err == nil {
							rc.err = contextCancelErr(rerr, rc.ctx)
						}
					} else if errors.Is(rerr, ErrLimitExceeded) || errors.Is(rerr, gfxgo.ErrLimit) {
						if rc.err == nil {
							rc.err = rerr
						}
					} else if rc.warning != nil {
						rc.warning(Diagnostic{Stage: "render", Code: "metafileDecodeFailed", Message: rerr.Error()})
					}
				}
			} else if elems, ok := parseMetafileToSceneElementsWithLimits(img.Data, drawRect.Width(), drawRect.Height(), rc.fonts, rc.limits, rc.warning); ok && len(elems) > 0 {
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
				if err := recordSceneElements(r, elems, rc); err != nil && rc.err == nil {
					rc.err = err
				}
				r.Restore()
				if useLayer {
					r.PopLayer()
				}
				if needClip {
					r.PopClip()
				}
			} else if !ok && rc.warning != nil {
				rc.warning(Diagnostic{Stage: "render", Code: "metafileDecodeFailed", Message: "failed to decode embedded metafile"})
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
				bm, err = rc.imgCache.loadBitmapWithEffectsLimits(rc.ctx, img.Data, img.ImageEffects, rc.limits)
			}
			if err == nil && bm != nil && bm.surf != nil {
				if img.ImageEffects != nil && img.ImageEffects.Tile {
					surf := bm.surf
					origW, origH := surf.Width, surf.Height
					tileOK := true
					flip := img.ImageEffects.TileFlip
					if flip == "x" || flip == "y" || flip == "xy" {
						flipped, ferr := buildFlippedTileRGBAWithLimits(bm.ensureRGBA(), flip, rc.limits)
						if ferr != nil {
							if rc.err == nil {
								rc.err = ferr
							}
							tileOK = false
						} else if flipped != nil {
							if fs, serr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); serr == nil {
								surf = fs
							} else if rc.warning != nil {
								rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: serr.Error()})
							}
						}
					}
					if tileOK {
						m := buildTileImageMatrix(img.Bounds, origW, origH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
						paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
						paint.Image.Spread = gfxgo.SpreadRepeat
						paint.Image.Opacity = float32(opacity)
						var pb gfxgo.PathBuilder
						pb.AddRect(img.Bounds)
						r.Fill(pb.Build(), gfxgo.FillNonZero, paint)
					}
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
			} else if err != nil {
				if isContextCancelErr(err, rc.ctx) {
					if rc.err == nil {
						rc.err = contextCancelErr(err, rc.ctx)
					}
				} else if errors.Is(err, ErrLimitExceeded) || errors.Is(err, gfxgo.ErrLimit) {
					if rc.err == nil {
						rc.err = err
					}
				} else if rc.warning != nil {
					rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: err.Error()})
				}
			}
		}
		if has3DProj {
			r.Restore()
		}
		if rc.err == nil && len(front3D) > 0 {
			if err := recordSceneElements(r, front3D, rc); err != nil && rc.err == nil {
				rc.err = err
			}
		}
	}
	if !hasActiveEffects(img.Effects) {
		if hasMat {
			rec.Concat(img.Matrix)
		}
		drawBody(rec)
	} else {
		effMat := img.Matrix
		if has3DProj && quad3DMat.IsAffine() {
			if effMat.IsZero() || effMat.IsIdentity() {
				effMat = quad3DMat
			} else {
				effMat = effMat.Mul(quad3DMat)
			}
		}
		var worldBounds gfxgo.Rect
		if has3DProj && quad3DMat.IsAffine() {
			worldBounds = transformRectBounds(img.Bounds, effMat)
		} else {
			srcB := img.Bounds
			if has3DProj {
				if pb3D := transformRectBounds(img.Bounds, quad3DMat); !pb3D.Empty() {
					srcB = pb3D
				}
			}
			worldBounds = transformRectBounds(srcB, img.Matrix)
		}
		distScale := matrixScale(effMat)
		filterScale := effectiveRenderScale(rc, effMat)
		recordWithEffectsMatrix(rec, img.Effects, worldBounds, effMat, distScale, filterScale, func(r *gfxgo.Recorder) {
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

// renderSceneToRGBACoreWithCompiled 支持可选预编译gfxgo.Scene复用将PageScene光栅化为*image.RGBA像素图像
// 入参: ctx 取消上下文, page 页面场景, precompiled 可选已编译gfxgo.Scene, opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: *image.RGBA 光栅化像素图像, error 参数、限制、取消或渲染错误
func renderSceneToRGBACoreWithCompiled(ctx context.Context, page *PageScene, precompiled *gfxgo.Scene, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) (*image.RGBA, error) {
	pxW, pxH, scale, transform, err := computePageViewport(page, opts)
	if err != nil {
		return nil, err
	}
	if err := checkRenderLimits(pxW, pxH, opts.Limits, true); err != nil {
		return nil, err
	}
	scene := precompiled
	if scene == nil {
		scene, err = compilePageSceneToGFXScaledWithLimits(ctx, page, fonts, imgCache, scale, warn, opts.Limits)
		if err != nil {
			return nil, err
		}
	}
	bg := resolvePageBackground(page, opts)
	return gfxgo.RenderImage(ctx, scene, pxW, pxH, buildGFXRenderOptions(bg, transform, opts))
}

// renderSceneToRGBACore 使用已解析字体目录与诊断回调将PageScene光栅化为*image.RGBA像素图像
// 入参: ctx 取消上下文, page 页面场景, opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: *image.RGBA 光栅化像素图像, error 参数、限制、取消或渲染错误
func renderSceneToRGBACore(ctx context.Context, page *PageScene, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) (*image.RGBA, error) {
	return renderSceneToRGBACoreWithCompiled(ctx, page, nil, opts, fonts, warn, imgCache)
}

// renderSceneToPNGCoreWithCompiled 支持可选预编译gfxgo.Scene复用将PageScene流式分带渲染并编码为PNG
// 入参: ctx 取消上下文, page 页面场景, precompiled 可选已编译gfxgo.Scene, w 目标PNG输出流, opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存, enc 可复用PNG编码器
// 返回: error 参数、限制、取消、渲染或编码写入错误
func renderSceneToPNGCoreWithCompiled(ctx context.Context, page *PageScene, precompiled *gfxgo.Scene, w io.Writer, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache, enc *gfxgo.PNGEncoder) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	pxW, pxH, scale, transform, err := computePageViewport(page, opts)
	if err != nil {
		return err
	}
	if err := checkRenderLimits(pxW, pxH, opts.Limits, false); err != nil {
		return err
	}
	scene := precompiled
	if scene == nil {
		scene, err = compilePageSceneToGFXScaledWithLimits(ctx, page, fonts, imgCache, scale, warn, opts.Limits)
		if err != nil {
			return err
		}
	}
	bg := resolvePageBackground(page, opts)
	return gfxgo.RenderPNGContext(ctx, w, scene, pxW, pxH, buildGFXRenderOptions(bg, transform, opts), gfxgo.PNGEncodeOptions{
		CompressionLevel: resolvePNGCompressionLevel(opts.PNGCompressionLevel),
		Workers:          opts.Workers,
		Encoder:          enc,
		KnownOpaque:      bg.A >= 1,
	})
}

// renderSceneToPNGCore 使用已解析字体目录与诊断回调将PageScene流式分带渲染并编码为PNG
// 入参: ctx 取消上下文, page 页面场景, w 目标PNG输出流, opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存, enc 可复用PNG编码器
// 返回: error 参数、限制、取消、渲染或编码写入错误
func renderSceneToPNGCore(ctx context.Context, page *PageScene, w io.Writer, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache, enc *gfxgo.PNGEncoder) error {
	return renderSceneToPNGCoreWithCompiled(ctx, page, nil, w, opts, fonts, warn, imgCache, enc)
}

// renderSceneToJPEGCoreWithCompiled 支持可选预编译gfxgo.Scene复用将PageScene流式分带渲染并编码为JPEG
// 入参: ctx 取消上下文, page 页面场景, precompiled 可选已编译gfxgo.Scene, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值优先采用opts.JPEGQuality并回退默认值), opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: error 参数、限制、取消、渲染或编码写入错误
func renderSceneToJPEGCoreWithCompiled(ctx context.Context, page *PageScene, precompiled *gfxgo.Scene, w io.Writer, quality int, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	pxW, pxH, scale, transform, err := computePageViewport(page, opts)
	if err != nil {
		return err
	}
	if err := checkRenderLimits(pxW, pxH, opts.Limits, false); err != nil {
		return err
	}
	scene := precompiled
	if scene == nil {
		scene, err = compilePageSceneToGFXScaledWithLimits(ctx, page, fonts, imgCache, scale, warn, opts.Limits)
		if err != nil {
			return err
		}
	}
	bg := resolvePageBackground(page, opts)
	if quality <= 0 {
		if opts.JPEGQuality > 0 {
			quality = opts.JPEGQuality
		} else {
			quality = defaultJPEGQuality
		}
	}
	if quality > 100 {
		quality = 100
	}
	white := gfxgo.White
	return gfxgo.RenderJPEGContext(ctx, w, scene, pxW, pxH, buildGFXRenderOptions(bg, transform, opts), gfxgo.JPEGEncodeOptions{
		Quality:    quality,
		Workers:    opts.Workers,
		Background: &white,
	})
}

// renderSceneToJPEGCore 使用已解析字体目录与诊断回调将PageScene流式分带渲染并编码为JPEG
// 入参: ctx 取消上下文, page 页面场景, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值优先采用opts.JPEGQuality并回退默认值), opts 渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: error 参数、限制、取消、渲染或编码写入错误
func renderSceneToJPEGCore(ctx context.Context, page *PageScene, w io.Writer, quality int, opts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) error {
	return renderSceneToJPEGCoreWithCompiled(ctx, page, nil, w, quality, opts, fonts, warn, imgCache)
}

// renderSceneToSVGCore 复用可选gfxgo.PNGEncoder与renderImageCache将PageScene序列化为高精度矢量SVG文档
// 入参: ctx 取消上下文, page 页面场景, w 目标SVG输出流, opts SVG导出选项, fonts 生效字体目录, warn 生效诊断回调, enc 可复用PNG编码器, imgCache 可选共享图像缓存
// 返回: error 参数、取消或写入错误
func renderSceneToSVGCore(ctx context.Context, page *PageScene, w io.Writer, opts SVGOptions, fonts *fontCatalog, warn WarningFunc, enc *gfxgo.PNGEncoder, imgCache *renderImageCache) error {
	return renderSceneToSVGCoreWithDepth(ctx, page, w, opts, fonts, warn, enc, imgCache, 0)
}

// renderSceneToSVGCoreWithDepth 携带容器深度配置复用编码器与缓存将PageScene序列化为高精度矢量SVG文档
// 入参: ctx 取消上下文, page 页面场景, w 目标SVG输出流, opts SVG导出选项, fonts 生效字体目录, warn 生效诊断回调, enc 可复用PNG编码器, imgCache 可选共享图像缓存, containerMaxDepth 容器最大嵌套深度配置
// 返回: error 参数、取消或写入错误
func renderSceneToSVGCoreWithDepth(ctx context.Context, page *PageScene, w io.Writer, opts SVGOptions, fonts *fontCatalog, warn WarningFunc, enc *gfxgo.PNGEncoder, imgCache *renderImageCache, containerMaxDepth int) error {
	if page == nil || w == nil {
		return fmt.Errorf("%w: invalid SVG render arguments", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if !isFiniteFloat(page.Width) || !isFiniteFloat(page.Height) || page.Width <= 0 || page.Height <= 0 {
		return fmt.Errorf("%w: invalid SVG page dimensions", ErrInvalidArgument)
	}
	if !isFiniteFloat(opts.FallbackDPI) || opts.FallbackDPI < 0 {
		return fmt.Errorf("%w: invalid SVG fallback DPI", ErrInvalidArgument)
	}
	prec := defaultSVGPrecision
	if opts.Precision != nil {
		if *opts.Precision < 0 || *opts.Precision > 12 {
			return fmt.Errorf("%w: invalid SVG precision %d", ErrInvalidArgument, *opts.Precision)
		}
		prec = *opts.Precision
	}
	if imgCache == nil {
		imgCache = newRenderImageCache()
	}
	maxGroup, maxEffect := resolveSceneRecursionLimits(opts.Limits, containerMaxDepth)
	sw := &svgSceneWriter{
		ctx:            ctx,
		prec:           prec,
		opts:           opts,
		fonts:          fonts,
		imgCache:       imgCache,
		gfr:            &glyphFaceResolver{fonts: fonts, imgCache: imgCache},
		pngEnc:         enc,
		fallbackDPI:    opts.FallbackDPI,
		warning:        warn,
		maxDepth:       maxGroup,
		maxEffectDepth: maxEffect,
		ctm:            gfxgo.Identity(),
		viewport:       gfxgo.RectXYWH(0, 0, page.Width, page.Height),
		hasViewport:    true,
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
	if sw.ctxErr != nil {
		return sw.ctxErr
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	for _, lk := range page.Links {
		if lk.Bounds.Empty() || lk.URI == "" {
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

// sanitizeSVGLinkURI 校验并过滤超链接地址，放行http/https/mailto/tel/页内锚点与安全相对路径，严格拦截伪协议与协议相对外链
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
	if strings.HasPrefix(low, "//") || strings.HasPrefix(low, `\\`) || strings.HasPrefix(low, `/\`) || strings.HasPrefix(low, `\/`) {
		return ""
	}
	if strings.HasPrefix(low, "http://") || strings.HasPrefix(low, "https://") || strings.HasPrefix(low, "mailto:") || strings.HasPrefix(low, "tel:") || strings.HasPrefix(low, "#") {
		return u
	}
	colon := strings.IndexByte(low, ':')
	if colon < 0 {
		return u
	}
	sep := strings.IndexAny(low, "/?#")
	if sep >= 0 && sep < colon {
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

// svgIsGenericFontFamily 判断小写字体名是否为精确匹配的CSS通用字体族关键字
// 入参: low 已去首尾空白并转小写的字体名
// 返回: bool 是否为通用字体族关键字
func svgIsGenericFontFamily(low string) bool {
	switch low {
	case "serif", "sans-serif", "monospace", "cursive", "fantasy", "system-ui", "ui-serif", "ui-sans-serif", "ui-monospace", "ui-rounded", "-apple-system", "blinkmacsystemfont", "math", "emoji":
		return true
	}
	return false
}

// svgIsCSSReservedFontKeyword 判断小写字体名是否为需加引号的CSS全局保留关键字
// 入参: low 已转小写的字体名
// 返回: bool 是否为CSS保留关键字
func svgIsCSSReservedFontKeyword(low string) bool {
	switch low {
	case "inherit", "initial", "unset", "revert", "revert-layer", "default", "none", "normal", "auto":
		return true
	}
	return false
}

// svgCleanFontFamilyToken 清洗单个字体族名中的CSS语法注入字符与控制字符并返回规范化表示
// 入参: raw 原始单个字体族名, forceQuote 是否强制对非通用族名加双引号包裹
// 返回: string 安全格式化后的字体族项, string 清洗后纯族名, bool 是否精确命中通用族关键字
func svgCleanFontFamilyToken(raw string, forceQuote bool) (string, string, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return "", "", false
	}
	if len(s) >= 2 && ((s[0] == '"' && s[len(s)-1] == '"') || (s[0] == '\'' && s[len(s)-1] == '\'')) {
		s = strings.TrimSpace(s[1 : len(s)-1])
	}
	if s == "" {
		return "", "", false
	}
	var sb strings.Builder
	sb.Grow(len(s))
	hadUnsafe := false
	lastSpace := false
	for _, r := range s {
		if r < 0x20 || r == 0x7f || r == '\u2028' || r == '\u2029' {
			hadUnsafe = true
			continue
		}
		switch r {
		case ';', ':', '{', '}', '(', ')', '<', '>', '\\', '"', '\'', '/', '!', '@', '#', '$', '%', '^', '&', '*', '=', '?', '[', ']', '|', '~', '`', ',':
			hadUnsafe = true
			continue
		}
		if r == ' ' || r == '\t' {
			if !lastSpace && sb.Len() > 0 {
				sb.WriteByte(' ')
				lastSpace = true
			}
			continue
		}
		sb.WriteRune(r)
		lastSpace = false
	}
	clean := strings.TrimSpace(sb.String())
	if clean == "" {
		return "", "", false
	}
	low := strings.ToLower(clean)
	if !hadUnsafe && svgIsGenericFontFamily(low) {
		return low, low, true
	}
	needQuote := forceQuote || hadUnsafe || svgIsCSSReservedFontKeyword(low) || strings.HasPrefix(clean, "--")
	if !needQuote {
		for idx, r := range clean {
			if idx == 0 && r >= '0' && r <= '9' {
				needQuote = true
				break
			}
			if (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') || (r >= '0' && r <= '9') || r == ' ' || r == '-' || r >= 0x80 {
				continue
			}
			needQuote = true
			break
		}
	}
	if needQuote {
		return `"` + clean + `"`, clean, false
	}
	return clean, clean, false
}

// buildSafeFontFamilyStack 构建清洗防注入的CSS或SVG字体回退栈（仅对精确匹配的通用族关键字免引号）
// 入参: family 原始字体族名或逗号分隔列表, text 文本内容, forceQuote 是否对所有非通用族名强制双引号包裹
// 返回: string 安全的font-family属性值
func buildSafeFontFamilyStack(family, text string, forceQuote bool) string {
	rawFam := strings.TrimSpace(family)
	if rawFam == "" {
		return ""
	}
	parts := strings.Split(rawFam, ",")
	var primaryTokens []string
	var primaryClean []string
	seen := make(map[string]bool, len(parts)+8)
	hasGeneric := false
	for _, part := range parts {
		formatted, clean, isGen := svgCleanFontFamilyToken(part, forceQuote)
		if formatted == "" {
			continue
		}
		key := strings.ToLower(clean)
		if seen[key] {
			continue
		}
		seen[key] = true
		primaryTokens = append(primaryTokens, formatted)
		primaryClean = append(primaryClean, clean)
		if isGen {
			hasGeneric = true
		}
	}
	if len(primaryTokens) == 0 {
		return ""
	}
	if hasGeneric {
		return strings.Join(primaryTokens, ", ")
	}
	fam := primaryClean[0]
	low := strings.ToLower(fam)
	hasCJK := false
	for _, r := range text {
		if isCJKRune(r) {
			hasCJK = true
			break
		}
	}
	isMono := strings.Contains(low, "mono") || strings.Contains(low, "consolas") || strings.Contains(low, "courier") || strings.Contains(low, "menlo") || strings.Contains(low, "monaco") || strings.Contains(low, "fira code") || strings.Contains(low, "source code") || strings.Contains(low, "lucida console")
	isCJKSerif := strings.Contains(low, "simsun") || strings.Contains(low, "song") || strings.Contains(fam, "宋") || strings.Contains(low, "ming") || strings.Contains(low, "kaiti") || strings.Contains(fam, "楷") || strings.Contains(low, "fangsong") || strings.Contains(fam, "仿宋")
	isCJKSans := strings.Contains(low, "yahei") || strings.Contains(fam, "雅黑") || strings.Contains(low, "simhei") || strings.Contains(fam, "黑体") || strings.Contains(low, "pingfang") || strings.Contains(fam, "苹方") || strings.Contains(low, "dengxian") || strings.Contains(fam, "等线") || strings.Contains(low, "noto sans cjk") || strings.Contains(low, "source han sans") || strings.Contains(low, "hiragino")
	isLatinSerif := strings.Contains(low, "times") || strings.Contains(low, "georgia") || strings.Contains(low, "cambria") || strings.Contains(low, "garamond") || strings.Contains(low, "palatino") || strings.Contains(low, "book antiqua") || strings.Contains(low, "didot") || strings.Contains(low, "bodoni")
	var stack []string
	if isMono {
		stack = []string{"ui-monospace", "Consolas", "Menlo", "Monaco", `"Courier New"`, "monospace"}
	} else if isCJKSerif {
		if strings.Contains(low, "kaiti") || strings.Contains(fam, "楷") {
			stack = []string{`"KaiTi"`, `"Kaiti SC"`, `"STKaiti"`, `"Noto Serif CJK SC"`, "serif"}
		} else if strings.Contains(low, "fangsong") || strings.Contains(fam, "仿宋") {
			stack = []string{`"FangSong"`, `"STFangsong"`, `"Songti SC"`, `"Noto Serif CJK SC"`, "serif"}
		} else {
			stack = []string{`"SimSun"`, `"Songti SC"`, `"Noto Serif CJK SC"`, `"Source Han Serif SC"`, "serif"}
		}
	} else if isLatinSerif {
		if hasCJK {
			if cjk := cjkFamilyForLatinFont(fam); cjk != "" {
				stack = append(stack, cjk)
			}
			stack = append(stack, `"SimSun"`, `"Songti SC"`, `"Noto Serif CJK SC"`, "Georgia", `"Times New Roman"`, "serif")
		} else {
			stack = []string{"Georgia", `"Times New Roman"`, "serif"}
		}
	} else if isCJKSans || hasCJK {
		if cjk := cjkFamilyForLatinFont(fam); cjk != "" {
			stack = append(stack, cjk)
		}
		stack = append(stack, `"PingFang SC"`, `"Microsoft YaHei"`, `"Hiragino Sans GB"`, `"Noto Sans CJK SC"`, `"Source Han Sans SC"`, "sans-serif")
	} else {
		stack = []string{"system-ui", "-apple-system", `"Segoe UI"`, "Roboto", `"Helvetica Neue"`, "Arial", "sans-serif"}
	}
	var sb strings.Builder
	for i, tok := range primaryTokens {
		if i > 0 {
			sb.WriteString(", ")
		}
		sb.WriteString(tok)
	}
	for _, s := range stack {
		formatted, clean, _ := svgCleanFontFamilyToken(s, forceQuote)
		if formatted == "" {
			continue
		}
		norm := strings.ToLower(clean)
		if seen[norm] {
			continue
		}
		seen[norm] = true
		sb.WriteString(", ")
		sb.WriteString(formatted)
	}
	return sb.String()
}

// svgFontFamilyValue 为SVG文本字族按字体风格与中英文语境附加经安全清洗的通用跨平台回退字体栈
// 入参: family 原始字体族名, text 文本内容
// 返回: string SVG font-family属性值
func svgFontFamilyValue(family, text string) string {
	return buildSafeFontFamilyStack(family, text, false)
}

// svgDetectImageFormatWithLimits 透传上层资源限额按真实二进制魔数探测图像或元文件实际格式（解除EMZ/WMZ默认64MiB硬上限）
// 入参: data 图像原始字节切片, limits 可选渲染资源上限
// 返回: string 真实格式标识（如png/jpeg/gif/bmp/tiff/webp/svg/emf/wmf/emz/wmz），无法识别返回空串
func svgDetectImageFormatWithLimits(data []byte, limits *gfxgo.Limits) string {
	if len(data) == 0 {
		return ""
	}
	_, maxMem := extractBaseImageLimits(limits)
	if det := strings.ToLower(strings.TrimSpace(baseimg.DetectWithLimits(data, maxMem))); det != "" {
		return det
	}
	if htmlFlowIsSVGBytes(data) {
		return "svg"
	}
	if mf := probeMetafileFormat(data); mf != "" {
		return mf
	}
	return ""
}

// svgSpreadMethodAttr 将强类型gfxgo.SpreadMode映射为SVG渐变spreadMethod属性
// 入参: spread 强类型渐变延展模式
// 返回: string SVG spreadMethod属性片段，默认pad返回空串
func svgSpreadMethodAttr(spread gfxgo.SpreadMode) string {
	switch spread {
	case gfxgo.SpreadRepeat:
		return ` spreadMethod="repeat"`
	case gfxgo.SpreadReflect:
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
		if v := math.Abs(sh.Distance) + sh.Blur*3.0 + 8.0; v > pad {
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
		if v := math.Abs(is.Distance) + is.Blur*3.0 + 8.0; v > pad {
			pad = v
		}
	}
	for _, op := range eff.DAGOps {
		if op.Kind == "alphaOutset" && op.Radius > 0 {
			if v := op.Radius*2.0 + 4.0; v > pad {
				pad = v
			}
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

// estimateTextBounds 估算SceneText在局部空间中的包围盒（已有有效Width/Height或Glyphs时直接复用边界避免重复测宽）
// 入参: t 场景文本图元, fonts 字体目录
// 返回: gfxgo.Rect 估算局部包围盒
func estimateTextBounds(t *SceneText, fonts *fontCatalog) gfxgo.Rect {
	if t == nil {
		return gfxgo.Rect{}
	}
	if !t.Vertical && t.Width > 0 && t.Height > 0 && (t.CharScaleX <= 0 || math.Abs(t.CharScaleX-1.0) <= 1e-4) && t.CharSpacing == 0 {
		return gfxgo.RectXYWH(t.X, t.Y, t.Width, t.Height)
	}
	size := t.FontSize
	if size <= 0 {
		size = 11
	}
	rawGlyphSpan := 0.0
	if len(t.Glyphs) > 0 && (t.Width <= 0 || (t.Vertical && t.Kumimoji)) {
		for i := range t.Glyphs {
			if endX := t.Glyphs[i].X + t.Glyphs[i].Advance; endX > rawGlyphSpan {
				rawGlyphSpan = endX
			}
		}
	}
	scaleX := resolveTextScaleX(t, size, rawGlyphSpan, fonts)
	if t.Vertical && !t.Kumimoji && isVerticalStackMode(t.VerticalMode) {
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
	isKumimojiHorz := t.Vertical && t.Kumimoji
	hasScaleX := math.Abs(scaleX-1.0) > 1e-4
	measuredW := 0.0
	if len(t.Glyphs) > 0 && (hasScaleX || isKumimojiHorz || t.Width <= 0 || t.CharSpacing != 0) {
		gfr := glyphFaceResolver{fonts: fonts}
		spacingAcc := 0.0
		seenBase := false
		for i := range t.Glyphs {
			g := &t.Glyphs[i]
			face := g.face
			gid := g.GID
			if face == nil && t.CharSpacing != 0 && fonts != nil {
				face, gid = resolveSceneGlyphFaceAndGIDFast(g, t, &gfr)
			}
			isMark := (face != nil && gid != 0 && face.IsMarkGlyph(gid)) || isCombiningMarkRune(g.Rune)
			if !isMark {
				if seenBase {
					spacingAcc += t.CharSpacing
				}
				seenBase = true
				if endX := g.X*scaleX + spacingAcc + g.Advance*scaleX; endX > measuredW {
					measuredW = endX
				}
			}
		}
	}
	w := t.Width
	if hasScaleX || isKumimojiHorz {
		if measuredW > 0 {
			w = measuredW
		} else if fonts != nil && t.Text != "" {
			posGlyphs, _ := fonts.measureRunesWithOpenType(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text, false, t.OpenType)
			if len(posGlyphs) > 0 {
				spacingAcc := 0.0
				seenBase := false
				for _, pg := range posGlyphs {
					isMark := (pg.Face != nil && pg.GID != 0 && pg.Face.IsMarkGlyph(pg.GID)) || isCombiningMarkRune(pg.Rune)
					if !isMark {
						if seenBase {
							spacingAcc += t.CharSpacing
						}
						seenBase = true
						if endX := pg.X*scaleX + spacingAcc + pg.Advance*scaleX; endX > measuredW {
							measuredW = endX
						}
					}
				}
			}
			if measuredW > 0 {
				w = measuredW
			} else if mw := fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text); mw > 0 {
				baseCnt := 0
				for _, r := range t.Text {
					if !isCombiningMarkRune(r) {
						baseCnt++
					}
				}
				w = mw*scaleX + float64(max(baseCnt-1, 0))*t.CharSpacing
			}
		} else if w > 0 && isKumimojiHorz && scaleX < 1.0-1e-4 && w > size {
			w *= scaleX
		}
	} else if w <= 0 {
		if measuredW > 0 {
			w = measuredW
		} else if fonts != nil && t.Text != "" {
			w = fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text) * scaleX
		}
	}
	if w <= 0 {
		w = size * scaleX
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

// estimateElementsBoundsWithLimit 携带可选最大组递归深度估算场景元素切片在当前坐标系中的合并包围盒
// 入参: elems 场景元素切片, fonts 字体目录, maxDepth 最大递归深度（<0表示不限，0采用默认上限）
// 返回: gfxgo.Rect 合并后的外接包围盒
func estimateElementsBoundsWithLimit(elems []SceneElement, fonts *fontCatalog, maxDepth int) gfxgo.Rect {
	if maxDepth == 0 {
		maxDepth = maxSceneGroupRecursionDepth
	}
	return estimateElementsBoundsDepthWithLimit(elems, fonts, 0, maxDepth)
}

// estimateElementsBoundsDepthWithLimit 携带深度上限递归估算场景元素切片的合并包围盒防止恶意深层嵌套栈溢出
// 入参: elems 场景元素切片, fonts 字体目录, depth 当前组递归深度, maxDepth 最大递归深度（<0表示不限）
// 返回: gfxgo.Rect 合并后的外接包围盒
func estimateElementsBoundsDepthWithLimit(elems []SceneElement, fonts *fontCatalog, depth, maxDepth int) gfxgo.Rect {
	if maxDepth >= 0 && depth >= maxDepth {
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
			sub := estimateElementsBoundsDepthWithLimit(elems[i+1:endIdx], fonts, depth+1, maxDepth)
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
// 入参: r 渲染器实例, ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, overrideCache 可选共享字体缓存, overrideFonts 覆盖字体选项指针, overrideWarn 覆盖诊断回调, createOnWarnOnly 无基准目录且仅覆盖诊断时是否新建字体目录, renderOne 接收共享字体、诊断回调与多Worker标志的单页渲染函数, fn 串行安全结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func renderRendererPages[T any](r *Renderer, ctx context.Context, pages []int, workers int, overrideCache *FontCache, overrideFonts *FontOptions, overrideWarn WarningFunc, createOnWarnOnly bool, renderOne func(context.Context, *Renderer, int, *fontCatalog, WarningFunc, bool) (T, error), fn func(int, T) error) error {
	if fn == nil {
		return fmt.Errorf("%w: nil callback", ErrNilArgument)
	}
	rd, sceneCount, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if rd != nil {
		if !rd.acquireRead() {
			return os.ErrClosed
		}
		defer rd.releaseRead()
	}
	baseOpts, baseWarn := r.baseFontSettings(baseFonts)
	effFonts, effWarn, err := resolveOverrideFontsWithCache(baseFonts, baseOpts, baseWarn, overrideCache, overrideFonts, overrideWarn, createOnWarnOnly)
	if err != nil {
		return err
	}
	var totalPages int
	if rd != nil {
		totalPages, err = rd.provider.pageCount(ctx, effFonts)
		if err != nil {
			return err
		}
	} else {
		totalPages = sceneCount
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
			res, err := renderOne(ctx, r, p, effFonts, effWarn, false)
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
				res, err := renderOne(runCtx, wr, p, effFonts, effWarn, true)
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

// buildSignatureLineElements 使用指定字体目录构造可见数字签名行的通用场景元素切片
// 入参: spec 签名行几何与文本/图像配置, fonts 字体目录（为nil时采用默认字体目录）
// 返回: []SceneElement 构造完成的签名行场景元素切片
func buildSignatureLineElements(spec SignatureLineSpec, fonts *fontCatalog) []SceneElement {
	b := spec.Bounds
	if b.Width() <= 4 || b.Height() <= 4 {
		return nil
	}
	if fonts == nil {
		fonts = getDefaultSceneFonts()
	}
	mat := spec.Matrix
	if mat.IsZero() {
		mat = gfxgo.Identity()
	}
	x0, y0, w, h := b.Min.X, b.Min.Y, b.Width(), b.Height()
	padX := math.Max(math.Min(w*0.05, 10.0), 4.0)
	padY := math.Max(math.Min(h*0.08, 8.0), 3.0)
	type sigMetaLine struct {
		text   string
		bold   bool
		italic bool
		color  gfxgo.Color
	}
	metaLines := make([]sigMetaLine, 0, 4)
	if s := strings.TrimSpace(spec.Signer); s != "" {
		metaLines = append(metaLines, sigMetaLine{text: s, bold: true, color: rgb8Color(0x1E, 0x29, 0x3B)})
	}
	if t := strings.TrimSpace(spec.Title); t != "" {
		metaLines = append(metaLines, sigMetaLine{text: t, color: rgb8Color(0x47, 0x55, 0x69)})
	}
	email := strings.TrimSpace(spec.Email)
	date := strings.TrimSpace(spec.Date)
	if email != "" && date != "" {
		metaLines = append(metaLines, sigMetaLine{text: email + " · " + date, color: rgb8Color(0x64, 0x74, 0x8B)})
	} else if email != "" {
		metaLines = append(metaLines, sigMetaLine{text: email, color: rgb8Color(0x64, 0x74, 0x8B)})
	} else if date != "" {
		metaLines = append(metaLines, sigMetaLine{text: date, color: rgb8Color(0x64, 0x74, 0x8B)})
	}
	if inst := strings.TrimSpace(spec.Instructions); inst != "" {
		metaLines = append(metaLines, sigMetaLine{text: inst, italic: true, color: rgb8Color(0x64, 0x74, 0x8B)})
	}
	metaFS := math.Max(6.5, math.Min(10.0, h*0.13))
	minSigAreaH := math.Max(h*0.34, 18.0)
	availMetaH := math.Max(h-padY*2-minSigAreaH-4.0, h*0.35)
	if len(metaLines) > 0 && float64(len(metaLines))*metaFS*1.22 > availMetaH {
		metaFS = math.Max(5.5, availMetaH/(float64(len(metaLines))*1.22))
	}
	metaLineH := metaFS * 1.22
	metaH := float64(len(metaLines)) * metaLineH
	lineY := y0 + h - padY - metaH - 4.0
	if lineY < y0+padY+minSigAreaH {
		lineY = math.Min(y0+h*0.52, y0+padY+minSigAreaH)
	}
	elems := make([]SceneElement, 0, 12)
	var cardPB gfxgo.PathBuilder
	cardPB.AddRect(b)
	elems = append(elems, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     cardPB.Build(),
			Fill:     SolidScenePaint(gfxgo.White),
			FillRule: gfxgo.FillNonZero,
			Stroke: &SceneStroke{
				Paint: SolidScenePaint(rgb8Color(0xCB, 0xD5, 0xE1)),
				Width: 0.75,
				Cap:   gfxgo.CapButt,
				Join:  gfxgo.JoinMiter,
			},
			Matrix:  mat,
			Opacity: 1,
		},
	})
	var linePB gfxgo.PathBuilder
	linePB.MoveTo(gfxgo.Pt(x0+padX, lineY))
	linePB.LineTo(gfxgo.Pt(x0+w-padX, lineY))
	elems = append(elems, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path: linePB.Build(),
			Stroke: &SceneStroke{
				Paint: SolidScenePaint(rgb8Color(0x33, 0x41, 0x55)),
				Width: 0.85,
				Cap:   gfxgo.CapButt,
				Join:  gfxgo.JoinMiter,
			},
			Matrix:  mat,
			Opacity: 1,
		},
	})
	xFS := math.Max(10.0, math.Min(16.0, (lineY-y0)*0.45))
	xMark := buildSceneText(fonts, x0+padX, math.Max(y0+padY, lineY-xFS-2.0), xFS, "Calibri", true, false, rgb8Color(0x33, 0x41, 0x55), "X")
	xMark.Matrix = mat
	elems = append(elems, SceneElement{Kind: SceneElementText, Text: xMark})
	sigLeft := x0 + padX + xFS*1.15
	sigTop := y0 + padY
	sigW := math.Max(w-padX*2-xFS*1.15, 8.0)
	sigH := math.Max(lineY-sigTop-3.0, 8.0)
	if len(spec.SignatureImage) > 0 && sigW > 4 && sigH > 4 {
		imgFmt := strings.ToLower(strings.TrimSpace(spec.SignatureImageFormat))
		if imgFmt == "" {
			imgFmt = baseimg.Detect(spec.SignatureImage)
		}
		drawW, drawH := sigW, sigH
		if info, err := baseimg.Probe(spec.SignatureImage); err == nil && info.Width > 0 && info.Height > 0 {
			sc := math.Min(sigW/float64(info.Width), sigH/float64(info.Height))
			drawW = float64(info.Width) * sc
			drawH = float64(info.Height) * sc
		}
		imgRect := gfxgo.RectXYWH(sigLeft+(sigW-drawW)*0.5, sigTop+(sigH-drawH)*0.5, drawW, drawH)
		elems = append(elems, SceneElement{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Data:    bytes.Clone(spec.SignatureImage),
				Format:  imgFmt,
				Bounds:  imgRect,
				Matrix:  mat,
				Opacity: 1,
			},
		})
	} else if spec.Signed && strings.TrimSpace(spec.Signer) != "" {
		signedFS := math.Max(10.0, math.Min(16.0, sigH*0.6))
		st := buildSceneText(fonts, sigLeft+2.0, math.Max(sigTop, lineY-signedFS-3.0), signedFS, "Calibri", false, true, rgb8Color(0x0F, 0x17, 0x2A), strings.TrimSpace(spec.Signer))
		st.Matrix = mat
		elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
	}
	curY := lineY + 3.0
	for _, ml := range metaLines {
		if curY+metaFS > y0+h-1.0 {
			break
		}
		st := buildSceneText(fonts, x0+padX, curY, metaFS, "Calibri", ml.bold, ml.italic, ml.color, ml.text)
		st.Matrix = mat
		elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
		curY += metaLineH
	}
	return elems
}

// resolveSignatureLineFonts 根据可选FontOptions合并或复用默认字体目录
// 入参: opts 可选外部字体查找配置切片
// 返回: *fontCatalog 生效字体目录
func resolveSignatureLineFonts(opts []FontOptions) *fontCatalog {
	if len(opts) == 0 {
		return getDefaultSceneFonts()
	}
	var merged FontOptions
	hasCustom := false
	for _, o := range opts {
		if len(o.Dirs) > 0 {
			merged.Dirs = append(merged.Dirs, o.Dirs...)
			hasCustom = true
		}
		if len(o.FS) > 0 {
			merged.FS = append(merged.FS, o.FS...)
			hasCustom = true
		}
		if o.Lookup != nil {
			merged.Lookup = o.Lookup
			hasCustom = true
		}
		if o.DisableSystem {
			merged.DisableSystem = true
			hasCustom = true
		}
	}
	if !hasCustom {
		return getDefaultSceneFonts()
	}
	return newFontCatalogWithOptions(merged, nil)
}

// BuildSignatureLineElements 为可见数字签名行构造包含卡片边框、签名基线、X标志、可选签名图像、建议签署人/职位与签署说明的通用场景元素切片
// 入参: spec 签名行几何与文本/图像配置, opts 可选外部字体查找配置（省略时采用默认字体目录）
// 返回: []SceneElement 构造完成的签名行场景元素切片
func BuildSignatureLineElements(spec SignatureLineSpec, opts ...FontOptions) []SceneElement {
	return buildSignatureLineElements(spec, resolveSignatureLineFonts(opts))
}

// svgTextMayContainColorEmoji 快速扫描文本是否包含可能触发彩色Emoji字体回退的码点
// 入参: s 文本内容
// 返回: bool 是否需要执行逐字形彩色表探测
func svgTextMayContainColorEmoji(s string) bool {
	for i := 0; i < len(s); {
		if s[i] < utf8.RuneSelf {
			i++
			continue
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		i += sz
		if (r >= 0x4E00 && r <= 0x9FFF) || (r >= 0x3000 && r <= 0x303F) || (r >= 0xFF00 && r <= 0xFFEF) {
			continue
		}
		return true
	}
	return false
}

// AddSignatureLine 向页面场景追加通用可见数字签名行图元集合
// 入参: spec 签名行几何与文本/图像配置, opts 可选外部字体查找配置（省略时采用默认字体目录）
func (s *PageScene) AddSignatureLine(spec SignatureLineSpec, opts ...FontOptions) {
	if s == nil {
		return
	}
	s.Elements = append(s.Elements, BuildSignatureLineElements(spec, opts...)...)
}

// PageText 提取并返回指定0基页码的结构化页面文本与定位片段并在关闭后返回os.ErrClosed
// 入参: ctx 取消上下文, index 0基页码索引
// 返回: *PageText 结构化页面文本, error 关闭、越界、取消或提取错误
func (r *Reader) PageText(ctx context.Context, index int) (*PageText, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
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

// Close 释放当前渲染器实例自身编码器与流式导出快照缓存，不关闭外部传入的只读Reader
// 返回: error 关闭错误（始终为nil）
func (r *Renderer) Close() error {
	if r == nil {
		return nil
	}
	r.mu.Lock()
	r.closed = true
	r.pngEncoder = nil
	r.sharedPNGEnc = nil
	r.flowCache = nil
	r.sceneFontBlobs = nil
	r.mu.Unlock()
	return nil
}

// ClearCache 清空渲染器内部的位图解码缓存、Region编译场景缓存与流式导出快照缓存
func (r *Renderer) ClearCache() {
	if r == nil {
		return
	}
	r.mu.Lock()
	imgCache := r.imgCache
	flowCache := r.flowCache
	if r.sceneCache != nil {
		r.sceneCache.clear()
	}
	r.sceneFontBlobs = nil
	r.mu.Unlock()
	if imgCache != nil {
		imgCache.clear()
	}
	if flowCache != nil {
		flowCache.clear()
	}
}

// SetPageScene 在内存PageScene模式下替换指定0基页码的场景并局部失效该页编译缓存，同时复用已解码图像缓存
// 入参: index 0基页码索引, scene 新的页面矢量语义场景
// 返回: error 参数、模式、关闭或越界错误
func (r *Renderer) SetPageScene(index int, scene *PageScene) error {
	if r == nil {
		return fmt.Errorf("%w: nil renderer", ErrNilArgument)
	}
	if scene == nil {
		return fmt.Errorf("%w: nil page scene", ErrNilArgument)
	}
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		return os.ErrClosed
	}
	if r.scenes == nil {
		r.mu.Unlock()
		return fmt.Errorf("%w: SetPageScene is only supported in scene mode", ErrInvalidArgument)
	}
	if index < 0 || index >= len(r.scenes) {
		n := len(r.scenes)
		r.mu.Unlock()
		return fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, index, n)
	}
	r.scenes[index] = scene
	if r.sceneCache != nil {
		r.sceneCache.invalidatePage(index)
	}
	r.mu.Unlock()
	return nil
}

// Fork 克隆共享只读Reader或场景切片、字体目录、图像解码缓存与编译场景缓存的并发安全工作渲染器
// 入参: ctx 取消上下文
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
	scenes := slices.Clone(r.scenes)
	opts := r.opts
	fonts := r.fonts
	imgCache := r.imgCache
	sceneCache := r.sceneCache
	flowCache := r.flowCache
	box := r.sharedPNGEnc
	if !closed && box == nil {
		box = &rendererPNGEncoderBox{}
		if r.pngEncoder != nil {
			box.enc.Store(r.pngEncoder)
		}
		r.sharedPNGEnc = box
	}
	r.mu.Unlock()
	if closed || (rd == nil && scenes == nil) || (rd != nil && rd.isClosed()) {
		return nil, os.ErrClosed
	}
	return &Renderer{
		reader:       rd,
		scenes:       scenes,
		opts:         opts,
		fonts:        fonts,
		imgCache:     imgCache,
		sceneCache:   sceneCache,
		flowCache:    flowCache,
		sharedPNGEnc: box,
	}, nil
}

// getOrInit 无锁快速读取或原子懒创建并发安全PNG编码器实例
// 返回: *gfxgo.PNGEncoder 并发安全PNG编码器
func (b *rendererPNGEncoderBox) getOrInit() *gfxgo.PNGEncoder {
	if enc := b.enc.Load(); enc != nil {
		return enc
	}
	cand := gfxgo.NewPNGEncoder()
	if b.enc.CompareAndSwap(nil, cand) {
		return cand
	}
	return b.enc.Load()
}

// ensurePNGEncoder 在首次需要PNG编码时懒初始化或复用父子Fork共享的并发安全PNG编码器
// 返回: *gfxgo.PNGEncoder 可复用PNG编码器实例
func (r *Renderer) ensurePNGEncoder() *gfxgo.PNGEncoder {
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		return nil
	}
	if r.pngEncoder != nil {
		enc := r.pngEncoder
		r.mu.Unlock()
		return enc
	}
	box := r.sharedPNGEnc
	if box == nil {
		enc := gfxgo.NewPNGEncoder()
		r.pngEncoder = enc
		r.mu.Unlock()
		return enc
	}
	r.mu.Unlock()
	enc := box.getOrInit()
	r.mu.Lock()
	if !r.closed && r.pngEncoder == nil {
		r.pngEncoder = enc
	}
	r.mu.Unlock()
	return enc
}

// effectiveMaxDepth 返回当前渲染上下文生效的场景组递归深度上限（<0表示不限）
// 返回: int 生效场景组递归深度上限
func (rc *renderContext) effectiveMaxDepth() int {
	if rc == nil {
		return maxSceneGroupRecursionDepth
	}
	if rc.maxDepth < 0 {
		return -1
	}
	if rc.maxDepth > 0 {
		return rc.maxDepth
	}
	mg, _ := resolveSceneRecursionLimits(rc.limits, 0)
	return mg
}

// effectiveMaxEffectDepth 返回当前渲染上下文生效的效果组递归深度上限（<0表示不限）
// 返回: int 生效效果组递归深度上限
func (rc *renderContext) effectiveMaxEffectDepth() int {
	if rc == nil {
		return maxEffectGroupRecursionDepth
	}
	if rc.maxEffectDepth < 0 {
		return -1
	}
	if rc.maxEffectDepth > 0 {
		return rc.maxEffectDepth
	}
	_, me := resolveSceneRecursionLimits(rc.limits, 0)
	return me
}

// effectiveMaxDepth 返回SVG写入器生效的场景组递归深度上限（<0表示不限）
// 返回: int 生效场景组递归深度上限
func (w *svgSceneWriter) effectiveMaxDepth() int {
	if w == nil {
		return maxSceneGroupRecursionDepth
	}
	if w.maxDepth < 0 {
		return -1
	}
	if w.maxDepth > 0 {
		return w.maxDepth
	}
	mg, _ := resolveSceneRecursionLimits(w.opts.Limits, 0)
	return mg
}

// effectiveMaxEffectDepth 返回SVG写入器生效的效果组递归深度上限（<0表示不限）
// 返回: int 生效效果组递归深度上限
func (w *svgSceneWriter) effectiveMaxEffectDepth() int {
	if w == nil {
		return maxEffectGroupRecursionDepth
	}
	if w.maxEffectDepth < 0 {
		return -1
	}
	if w.maxEffectDepth > 0 {
		return w.maxEffectDepth
	}
	_, me := resolveSceneRecursionLimits(w.opts.Limits, 0)
	return me
}

// PageCount 返回当前文档或场景集合总页数
// 入参: ctx 取消上下文
// 返回: int 文档总页数, error 关闭、取消或解析错误
func (r *Renderer) PageCount(ctx context.Context) (int, error) {
	rd, sceneCount, fonts, _, err := r.state()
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
		if !rd.acquireRead() {
			return 0, os.ErrClosed
		}
		defer rd.releaseRead()
		return rd.provider.pageCount(ctx, fonts)
	}
	return sceneCount, nil
}

// PageSize 返回指定0基页码的逻辑页面宽高（单位pt）
// 入参: ctx 取消上下文, index 0基页码索引
// 返回: float64 页面宽度pt, float64 页面高度pt, error 关闭、越界或取消错误
func (r *Renderer) PageSize(ctx context.Context, index int) (float64, float64, error) {
	rd, _, fonts, _, err := r.state()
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
		if !rd.acquireRead() {
			return 0, 0, os.ErrClosed
		}
		defer rd.releaseRead()
		return rd.provider.pageSize(ctx, index, fonts)
	}
	sc, err := r.sceneAt(index)
	if err != nil {
		return 0, 0, err
	}
	if sc == nil {
		return 0, 0, nil
	}
	return sc.Width, sc.Height, nil
}

// loadPageScene 从底层Reader或内存场景切片安全获取指定0基页码的场景对象
// 入参: ctx 取消上下文, rd 只读阅读器, index 0基页码索引, fonts 生效字体目录
// 返回: *PageScene 页面场景, bool 是否来自共享缓存, error 越界、取消或构建错误
func (r *Renderer) loadPageScene(ctx context.Context, rd *Reader, index int, fonts *fontCatalog) (*PageScene, bool, error) {
	sc, shared, _, err := r.loadPageSceneWithGen(ctx, rd, index, fonts)
	return sc, shared, err
}

// loadPageSceneWithGen 加载页面场景并在读场景时原子捕获编译场景缓存代次以防在途编译覆盖后续SetPageScene/ClearCache
// 入参: ctx 取消上下文, rd 只读阅读器, index 0基页码索引, fonts 生效字体目录
// 返回: *PageScene 页面场景, bool 是否来自共享缓存, uint64 捕获的场景缓存代次, error 越界、取消或构建错误
func (r *Renderer) loadPageSceneWithGen(ctx context.Context, rd *Reader, index int, fonts *fontCatalog) (*PageScene, bool, uint64, error) {
	if rd != nil {
		r.mu.Lock()
		gen := r.sceneCache.generation()
		r.mu.Unlock()
		if !rd.acquireRead() {
			return nil, false, 0, os.ErrClosed
		}
		defer rd.releaseRead()
		if fonts == rd.fonts && rd.zeroCopyReadOnly {
			scene, err := rd.getOrBuildPageScene(ctx, index)
			if err != nil {
				return nil, false, 0, err
			}
			return scene, true, gen, nil
		}
		scene, err := rd.provider.pageScene(ctx, index, fonts)
		if err != nil {
			return nil, false, 0, err
		}
		_, shared := rd.provider.(*docxProvider)
		return scene, shared, gen, nil
	}
	sc, gen, err := r.sceneAtWithGen(index)
	if err != nil {
		return nil, false, 0, err
	}
	return sc, true, gen, nil
}

// effectiveSceneOutlineMode 解析当前Renderer与底层Reader生效的字形轮廓生成模式
// 入参: rd 可选底层只读阅读器
// 返回: SceneOutlineMode 生效的字形轮廓生成模式
func (r *Renderer) effectiveSceneOutlineMode(rd *Reader) SceneOutlineMode {
	r.mu.Lock()
	opts := r.opts
	r.mu.Unlock()
	if opts.SceneOutlineMode != SceneOutlineAuto {
		return opts.SceneOutlineMode
	}
	if rd != nil {
		return rd.sceneOutlineMode
	}
	return SceneOutlineAuto
}

// pageSceneCore 内部构建指定0基页码的矢量语义场景并按需生成字形轮廓
// 入参: ctx 取消上下文, index 0基页码索引, materializeOutlines 是否预生成公开SceneGlyph.Outline
// 返回: *PageScene 单页统一矢量语义场景, error 关闭、越界、取消或构建错误
func (r *Renderer) pageSceneCore(ctx context.Context, index int, materializeOutlines bool) (*PageScene, error) {
	rd, _, fonts, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	scene, _, err := r.loadPageScene(ctx, rd, index, fonts)
	if err != nil {
		return nil, err
	}
	if materializeOutlines {
		scene = materializePageSceneOutlinesWithFontBlobs(scene, true, nil)
	}
	return scene, nil
}

// cloneSceneModeFontData 在外部静态场景渲染模式下为公开PageScene按原始切片去重生成隔离只读字体副本
// 入参: raw 源场景字形字体字节切片
// 返回: []byte 隔离只读字体字节副本
func (r *Renderer) cloneSceneModeFontData(raw []byte) []byte {
	if len(raw) == 0 {
		return nil
	}
	key := sceneBlobRef{ptr: unsafe.SliceData(raw), n: len(raw)}
	r.mu.Lock()
	if r.sceneFontBlobs == nil {
		r.sceneFontBlobs = make(map[sceneBlobRef][]byte, 4)
	}
	if cp, ok := r.sceneFontBlobs[key]; ok {
		r.mu.Unlock()
		return cp
	}
	cp := bytes.Clone(raw)
	r.sceneFontBlobs[key] = cp
	r.mu.Unlock()
	return cp
}

// PageScene 构建并返回指定0基页码的统一矢量语义场景独立深拷贝副本（受RenderOptions.SceneOutlineMode控制轮廓按需生成）
// 入参: ctx 取消上下文, index 0基页码索引
// 返回: *PageScene 单页统一矢量语义场景独立副本, error 关闭、越界、取消或构建错误
func (r *Renderer) PageScene(ctx context.Context, index int) (*PageScene, error) {
	rd, _, fonts, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	scene, _, err := r.loadPageScene(ctx, rd, index, fonts)
	if err != nil {
		return nil, err
	}
	materialize := r.effectiveSceneOutlineMode(rd) != SceneOutlineSkip
	var resolveBlob func([]byte) []byte
	if rd == nil {
		resolveBlob = r.cloneSceneModeFontData
	}
	return clonePageSceneForPublic(scene, true, materialize, resolveBlob), nil
}

// ViewPageScene 以零拷贝只读视图方式将指定0基页码的页面场景安全传递给回调函数并在回调执行期间持有底层Reader读引用计数防并发Close
// 回调中收到的*PageScene及其图元、图像Data与只读字体字节严禁修改，且不得保留引用逃逸到回调之外
// 入参: ctx 取消上下文, pageIndex 0基页码索引, fn 只读场景访问回调函数
// 返回: error 关闭、越界、取消、构建或回调返回的错误
func (r *Renderer) ViewPageScene(ctx context.Context, pageIndex int, fn func(*PageScene) error) error {
	if fn == nil {
		return fmt.Errorf("%w: nil callback", ErrNilArgument)
	}
	rd, _, fonts, _, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	mode := r.effectiveSceneOutlineMode(rd)
	if rd != nil {
		if !rd.acquireRead() {
			return os.ErrClosed
		}
		defer rd.releaseRead()
		if rd.provider == nil {
			return os.ErrClosed
		}
		var scene *PageScene
		var serr error
		if fonts == rd.fonts {
			scene, serr = rd.getOrBuildPageScene(ctx, pageIndex)
		} else {
			scene, serr = rd.provider.pageScene(ctx, pageIndex, fonts)
		}
		if serr != nil {
			return serr
		}
		if mode == SceneOutlineAlways {
			scene = materializePageSceneOutlinesWithFontBlobs(scene, true, nil)
		}
		return fn(scene)
	}
	sc, serr := r.sceneAt(pageIndex)
	if serr != nil {
		return serr
	}
	if mode == SceneOutlineAlways {
		sc = materializePageSceneOutlinesWithFontBlobs(sc, true, nil)
	}
	return fn(sc)
}

// presentationReaderOptions 合并Renderer覆盖的FontCache、Fonts、SceneOutlineMode与Warning配置生成Presentation渲染选项
// 入参: rd 底层只读阅读器
// 返回: []ReaderOption 合并后的渲染配置切片, error FontCache已关闭时返回os.ErrClosed
func (r *Renderer) presentationReaderOptions(rd *Reader) ([]ReaderOption, error) {
	r.mu.Lock()
	rOpts := r.opts
	r.mu.Unlock()
	opts := make([]ReaderOption, 0, 4)
	if rOpts.FontCache != nil {
		if rOpts.FontCache.catalogFor(nil) == nil {
			return nil, os.ErrClosed
		}
		opts = append(opts, WithFontCache(rOpts.FontCache))
	} else if rOpts.Fonts != nil {
		opts = append(opts, WithFonts(cloneFontOptions(*rOpts.Fonts)))
	} else if rd.fontCache != nil {
		if rd.fontCache.catalogFor(nil) == nil {
			return nil, os.ErrClosed
		}
		opts = append(opts, WithFontCache(rd.fontCache))
	} else {
		opts = append(opts, WithFonts(rd.fontOpts))
	}
	warn := rd.warning
	if rOpts.Warning != nil {
		warn = rOpts.Warning
	}
	if warn != nil {
		opts = append(opts, WithWarning(warn))
	}
	if mode := r.effectiveSceneOutlineMode(rd); mode != SceneOutlineAuto {
		opts = append(opts, WithSceneOutlineMode(mode))
	}
	return opts, nil
}

// NotesPageScene 构建并返回PPTX指定0基幻灯片的演讲者备注页统一矢量语义场景
// 入参: ctx 取消上下文, slideIdx 0基幻灯片索引
// 返回: *PageScene 备注页统一矢量语义场景, error 关闭、格式、越界或取消错误
func (r *Renderer) NotesPageScene(ctx context.Context, slideIdx int) (*PageScene, error) {
	rd, _, _, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if rd == nil {
		return nil, ErrUnsupportedFormat
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	presOpts, err := r.presentationReaderOptions(rd)
	if err != nil {
		return nil, err
	}
	pres, err := rd.PresentationContext(ctx)
	if err != nil {
		return nil, err
	}
	scene, err := pres.NotesPageScene(ctx, slideIdx, presOpts...)
	if err != nil {
		return nil, err
	}
	if r.effectiveSceneOutlineMode(rd) == SceneOutlineSkip {
		return scene, nil
	}
	return materializePageSceneOutlines(scene, false), nil
}

// HandoutPageScene 将PPTX指定幻灯片索引列表按1/2/3/4/6/9格拼版构建单张讲义统一矢量语义场景
// 入参: ctx 取消上下文, slideIndices 待拼版的0基幻灯片索引列表, slidesPerPage 每页格数(1/2/3/4/6/9)
// 返回: *PageScene 讲义拼版统一矢量语义场景, error 关闭、格式、格数、越界或取消错误
func (r *Renderer) HandoutPageScene(ctx context.Context, slideIndices []int, slidesPerPage int) (*PageScene, error) {
	rd, _, _, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if rd == nil {
		return nil, ErrUnsupportedFormat
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	presOpts, err := r.presentationReaderOptions(rd)
	if err != nil {
		return nil, err
	}
	pres, err := rd.PresentationContext(ctx)
	if err != nil {
		return nil, err
	}
	scene, err := pres.HandoutPageScene(ctx, slideIndices, slidesPerPage, presOpts...)
	if err != nil {
		return nil, err
	}
	if r.effectiveSceneOutlineMode(rd) == SceneOutlineSkip {
		return scene, nil
	}
	return materializePageSceneOutlines(scene, false), nil
}

// HandoutPageSceneWithOrder 将PPTX指定幻灯片索引列表按指定横向或纵向排布顺序拼版构建单张讲义统一矢量语义场景
// 入参: ctx 取消上下文, slideIndices 待拼版的0基幻灯片索引列表, slidesPerPage 每页格数(1/2/3/4/6/9), order 排布顺序("horizontal"或"vertical")
// 返回: *PageScene 讲义拼版统一矢量语义场景, error 关闭、格式、格数、越界或取消错误
func (r *Renderer) HandoutPageSceneWithOrder(ctx context.Context, slideIndices []int, slidesPerPage int, order string) (*PageScene, error) {
	rd, _, _, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if rd == nil {
		return nil, ErrUnsupportedFormat
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	presOpts, err := r.presentationReaderOptions(rd)
	if err != nil {
		return nil, err
	}
	pres, err := rd.PresentationContext(ctx)
	if err != nil {
		return nil, err
	}
	scene, err := pres.HandoutPageSceneWithOrder(ctx, slideIndices, slidesPerPage, order, presOpts...)
	if err != nil {
		return nil, err
	}
	if r.effectiveSceneOutlineMode(rd) == SceneOutlineSkip {
		return scene, nil
	}
	return materializePageSceneOutlines(scene, false), nil
}

// PageText 提取并返回指定0基页码的结构化页面文本与定位片段
// 入参: ctx 取消上下文, index 0基页码索引
// 返回: *PageText 结构化页面文本, error 关闭、越界、取消或提取错误
func (r *Renderer) PageText(ctx context.Context, index int) (*PageText, error) {
	scene, err := r.pageSceneCore(ctx, index, false)
	if err != nil {
		return nil, err
	}
	return extractPageTextFromScene(scene), nil
}

// compileSceneForPage 在Region局部瓦片渲染模式下按(page,scale,fontCatalog,limits)复用4槽LRU已编译*gfxgo.Scene
// 入参: ctx 取消上下文, index 0基页码索引, page 页面矢量场景, sceneGen 页面场景版本号, effOpts 生效渲染选项, fonts 生效字体目录, warn 生效诊断回调, imgCache 共享图像缓存
// 返回: *gfxgo.Scene 已编译不可变场景（非Region模式返回nil交由常规路径编译）, error 视口、限制、取消或编译错误
func (r *Renderer) compileSceneForPage(ctx context.Context, index int, page *PageScene, sceneGen uint64, effOpts RenderOptions, fonts *fontCatalog, warn WarningFunc, imgCache *renderImageCache) (*gfxgo.Scene, error) {
	if effOpts.Region == nil {
		return nil, nil
	}
	_, _, scale, _, err := computePageViewport(page, effOpts)
	if err != nil {
		return nil, err
	}
	r.mu.Lock()
	sc := r.sceneCache
	r.mu.Unlock()
	if sc == nil {
		return nil, nil
	}
	var fontID uint64
	if fonts != nil {
		fontID = fonts.id
	}
	containerMaxDepth := rendererContainerMaxDepth(r.reader)
	key := compiledSceneKey{
		pageIndex:         index,
		scaleBits:         math.Float64bits(scale),
		fontCatalogID:     fontID,
		containerMaxDepth: containerMaxDepth,
	}
	if effOpts.Limits != nil {
		key.hasLimits = true
		key.maxPixels = effOpts.Limits.MaxPixels
		key.maxMemoryBytes = effOpts.Limits.MaxMemoryBytes
		key.maxEdges = effOpts.Limits.MaxEdges
		key.maxLayers = effOpts.Limits.MaxLayers
	}
	if cached, gen, ok := sc.get(key); ok && gen == sceneGen {
		return cached, nil
	}
	compiled, err := compilePageSceneToGFXScaledWithDepth(ctx, page, fonts, imgCache, scale, warn, effOpts.Limits, containerMaxDepth)
	if err != nil {
		return nil, err
	}
	sc.put(key, compiled, sceneGen)
	return compiled, nil
}

// RenderPage 使用默认渲染选项将指定页码光栅化为*image.RGBA图像
// 入参: ctx 取消上下文, index 0基页码索引
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) RenderPage(ctx context.Context, index int) (*image.RGBA, error) {
	rd, _, fonts, imgCache, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	page, _, sceneGen, err := r.loadPageSceneWithGen(ctx, rd, index, fonts)
	if err != nil {
		return nil, err
	}
	warn := r.effectiveWarning(r.opts.Warning, fonts)
	compiled, err := r.compileSceneForPage(ctx, index, page, sceneGen, r.opts, fonts, warn, imgCache)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACoreWithCompiled(ctx, page, compiled, r.opts, fonts, warn, imgCache)
}

// renderPageWithFonts 使用已解析的共享字体目录与诊断回调光栅化指定页码为*image.RGBA
// 入参: ctx 取消上下文, index 0基页码索引, effOpts 合并后的有效渲染选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) renderPageWithFonts(ctx context.Context, index int, effOpts RenderOptions, fonts *fontCatalog, warn WarningFunc) (*image.RGBA, error) {
	rd, _, _, imgCache, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	page, _, sceneGen, err := r.loadPageSceneWithGen(ctx, rd, index, fonts)
	if err != nil {
		return nil, err
	}
	compiled, err := r.compileSceneForPage(ctx, index, page, sceneGen, effOpts, fonts, warn, imgCache)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACoreWithCompiled(ctx, page, compiled, effOpts, fonts, warn, imgCache)
}

// RenderPageWithOptions 使用覆盖渲染选项将指定页码光栅化为*image.RGBA图像（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消上下文, index 0基页码索引, opts 覆盖渲染选项
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) RenderPageWithOptions(ctx context.Context, index int, opts RenderOptions) (*image.RGBA, error) {
	_, _, baseFonts, _, err := r.state()
	if err != nil {
		return nil, err
	}
	effOpts := r.mergeOptions(opts)
	fonts, warn, err := r.fontsFor(opts, baseFonts)
	if err != nil {
		return nil, err
	}
	return r.renderPageWithFonts(ctx, index, effOpts, fonts, warn)
}

// RenderPagePNG 将指定页码分带流式渲染并直连无损PNG编码器写入输出流
// 入参: ctx 取消上下文, index 0基页码索引, w 目标PNG输出流
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPagePNG(ctx context.Context, index int, w io.Writer) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, _, fonts, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, sceneGen, err := r.loadPageSceneWithGen(ctx, rd, index, fonts)
	if err != nil {
		return err
	}
	r.mu.Lock()
	opts := r.opts
	r.mu.Unlock()
	enc := r.ensurePNGEncoder()
	warn := r.effectiveWarning(opts.Warning, fonts)
	compiled, err := r.compileSceneForPage(ctx, index, page, sceneGen, opts, fonts, warn, imgCache)
	if err != nil {
		return err
	}
	return renderSceneToPNGCoreWithCompiled(ctx, page, compiled, w, opts, fonts, warn, imgCache, enc)
}

// renderPagePNGWithFonts 使用已解析的共享字体目录与诊断回调分带流式渲染并编码指定页码为PNG
// 入参: ctx 取消上下文, index 0基页码索引, w 目标PNG输出流, effOpts 合并后的有效渲染选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) renderPagePNGWithFonts(ctx context.Context, index int, w io.Writer, effOpts RenderOptions, fonts *fontCatalog, warn WarningFunc) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, _, _, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, sceneGen, err := r.loadPageSceneWithGen(ctx, rd, index, fonts)
	if err != nil {
		return err
	}
	enc := r.ensurePNGEncoder()
	compiled, err := r.compileSceneForPage(ctx, index, page, sceneGen, effOpts, fonts, warn, imgCache)
	if err != nil {
		return err
	}
	return renderSceneToPNGCoreWithCompiled(ctx, page, compiled, w, effOpts, fonts, warn, imgCache, enc)
}

// RenderPagePNGWithOptions 使用覆盖渲染选项将指定页码分带流式渲染并编码为无损PNG写入输出流（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消上下文, index 0基页码索引, w 目标PNG输出流, opts 覆盖渲染选项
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
	fonts, warn, err := r.fontsFor(opts, baseFonts)
	if err != nil {
		return err
	}
	return r.renderPagePNGWithFonts(ctx, index, w, effOpts, fonts, warn)
}

// RenderPagesPNG 复用Fork与共享缓存多核并发渲染指定页码（pages为空时渲染全部页）并串行回调输出PNG字节
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesPNG(ctx context.Context, pages []int, workers int, fn func(page int, pngData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, nil, nil, nil, false, func(c context.Context, wr *Renderer, p int, _ *fontCatalog, _ WarningFunc, _ bool) ([]byte, error) {
		var buf bytes.Buffer
		if err := wr.RenderPagePNG(c, p, &buf); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPagesPNGWithOptions 复用Fork与共享缓存按覆盖选项多核并发渲染指定页码并串行回调输出PNG字节
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, opts 本次覆盖渲染选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesPNGWithOptions(ctx context.Context, pages []int, workers int, opts RenderOptions, fn func(page int, pngData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, opts.FontCache, opts.Fonts, opts.Warning, true, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc, multiWorker bool) ([]byte, error) {
		eff := wr.mergeOptions(opts)
		if multiWorker {
			eff.Workers = 1
		}
		var buf bytes.Buffer
		if err := wr.renderPagePNGWithFonts(c, p, &buf, eff, fonts, warn); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPagesJPEG 复用Fork与共享缓存多核并发渲染指定页码（pages为空时渲染全部页）并串行回调输出白底JPEG字节
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, quality JPEG压缩质量(1..100，非正值采用默认值), fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesJPEG(ctx context.Context, pages []int, workers int, quality int, fn func(page int, jpegData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, nil, nil, nil, false, func(c context.Context, wr *Renderer, p int, _ *fontCatalog, _ WarningFunc, _ bool) ([]byte, error) {
		var buf bytes.Buffer
		if err := wr.RenderPageJPEG(c, p, &buf, quality); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPagesJPEGWithOptions 复用Fork与共享缓存按覆盖选项多核并发渲染指定页码并串行回调输出白底JPEG字节
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, quality JPEG压缩质量(1..100，非正值优先采用opts.JPEGQuality并回退默认值), opts 本次覆盖渲染选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesJPEGWithOptions(ctx context.Context, pages []int, workers int, quality int, opts RenderOptions, fn func(page int, jpegData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, opts.FontCache, opts.Fonts, opts.Warning, true, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc, multiWorker bool) ([]byte, error) {
		eff := wr.mergeOptions(opts)
		if multiWorker {
			eff.Workers = 1
		}
		var buf bytes.Buffer
		if err := wr.renderPageJPEGWithFonts(c, p, &buf, quality, eff, fonts, warn); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// RenderPages 复用Fork与共享缓存多核并发光栅化指定页码（pages为空时渲染全部页）并串行回调输出*image.RGBA
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPages(ctx context.Context, pages []int, workers int, fn func(page int, img *image.RGBA) error) error {
	return renderRendererPages(r, ctx, pages, workers, nil, nil, nil, false, func(c context.Context, wr *Renderer, p int, _ *fontCatalog, _ WarningFunc, _ bool) (*image.RGBA, error) {
		return wr.RenderPage(c, p)
	}, fn)
}

// RenderPagesWithOptions 复用Fork与共享缓存按覆盖选项多核并发光栅化指定页码并串行回调输出*image.RGBA
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, opts 本次覆盖渲染选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个渲染/回调错误
func (r *Renderer) RenderPagesWithOptions(ctx context.Context, pages []int, workers int, opts RenderOptions, fn func(page int, img *image.RGBA) error) error {
	return renderRendererPages(r, ctx, pages, workers, opts.FontCache, opts.Fonts, opts.Warning, true, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc, multiWorker bool) (*image.RGBA, error) {
		eff := wr.mergeOptions(opts)
		if multiWorker {
			eff.Workers = 1
		}
		return wr.renderPageWithFonts(c, p, eff, fonts, warn)
	}, fn)
}

// RenderPagesSVG 复用Fork与共享缓存多核并发导出指定页码矢量SVG（pages为空时导出全部页）并串行回调输出SVG字节
// 入参: ctx 取消上下文, pages 目标0基页码列表（空切片表示全部页）, workers 页面并发Worker数（<=0时自动按CPU核数选择）, opts SVG导出选项, fn 串行安全的结果回调函数
// 返回: error 参数、关闭、越界、取消或首个导出/回调错误
func (r *Renderer) RenderPagesSVG(ctx context.Context, pages []int, workers int, opts SVGOptions, fn func(page int, svgData []byte) error) error {
	return renderRendererPages(r, ctx, pages, workers, opts.FontCache, opts.Fonts, opts.Warning, false, func(c context.Context, wr *Renderer, p int, fonts *fontCatalog, warn WarningFunc, _ bool) ([]byte, error) {
		var buf bytes.Buffer
		if err := wr.renderPageSVGWithFonts(c, p, &buf, opts, fonts, warn); err != nil {
			return nil, err
		}
		return buf.Bytes(), nil
	}, fn)
}

// renderPageJPEGWithFonts 使用已解析的共享字体目录与诊断回调分带流式渲染并编码指定页码为白底JPEG
// 入参: ctx 取消上下文, index 0基页码索引, w 目标JPEG输出流, quality JPEG压缩质量(1..100), effOpts 合并后的有效渲染选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) renderPageJPEGWithFonts(ctx context.Context, index int, w io.Writer, quality int, effOpts RenderOptions, fonts *fontCatalog, warn WarningFunc) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, _, _, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, sceneGen, err := r.loadPageSceneWithGen(ctx, rd, index, fonts)
	if err != nil {
		return err
	}
	compiled, err := r.compileSceneForPage(ctx, index, page, sceneGen, effOpts, fonts, warn, imgCache)
	if err != nil {
		return err
	}
	return renderSceneToJPEGCoreWithCompiled(ctx, page, compiled, w, quality, effOpts, fonts, warn, imgCache)
}

// RenderPageJPEG 将指定页码分带流式渲染并直连白底JPEG编码器写入输出流
// 入参: ctx 取消上下文, index 0基页码索引, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值优先采用默认选项JPEGQuality并回退90)
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPageJPEG(ctx context.Context, index int, w io.Writer, quality int) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	_, _, fonts, _, err := r.state()
	if err != nil {
		return err
	}
	return r.renderPageJPEGWithFonts(ctx, index, w, quality, r.opts, fonts, r.effectiveWarning(r.opts.Warning, fonts))
}

// RenderPageJPEGWithOptions 使用覆盖渲染选项将指定页码分带流式渲染并编码为白底JPEG写入输出流（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消上下文, index 0基页码索引, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值优先采用opts.JPEGQuality并回退默认值), opts 覆盖渲染选项
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPageJPEGWithOptions(ctx context.Context, index int, w io.Writer, quality int, opts RenderOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	_, _, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	effOpts := r.mergeOptions(opts)
	fonts, warn, err := r.fontsFor(opts, baseFonts)
	if err != nil {
		return err
	}
	return r.renderPageJPEGWithFonts(ctx, index, w, quality, effOpts, fonts, warn)
}

// renderPageSVGWithFonts 使用已解析的共享字体目录与诊断回调将指定页码导出为高精度标准矢量SVG
// 入参: ctx 取消上下文, index 0基页码索引, w 目标SVG输出流, opts SVG导出选项, fonts 共享字体目录, warn 生效诊断回调
// 返回: error 参数、关闭、越界、取消或导出写入错误
func (r *Renderer) renderPageSVGWithFonts(ctx context.Context, index int, w io.Writer, opts SVGOptions, fonts *fontCatalog, warn WarningFunc) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, _, _, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, _, err := r.loadPageScene(ctx, rd, index, fonts)
	if err != nil {
		return err
	}
	enc := r.ensurePNGEncoder()
	return renderSceneToSVGCoreWithDepth(ctx, page, w, opts, fonts, warn, enc, imgCache, rendererContainerMaxDepth(rd))
}

// RenderPageSVG 将指定页码导出为高精度标准矢量SVG写入输出流
// 入参: ctx 取消上下文, index 0基页码索引, w 目标SVG输出流, opts SVG导出选项
// 返回: error 参数、关闭、越界、取消或导出写入错误
func (r *Renderer) RenderPageSVG(ctx context.Context, index int, w io.Writer, opts SVGOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	_, _, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	fonts, warn, err := r.fontsForSVG(opts, baseFonts)
	if err != nil {
		return err
	}
	return r.renderPageSVGWithFonts(ctx, index, w, opts, fonts, warn)
}

// stateWithEncoder 校验渲染器与底层阅读器状态并在持锁下同时快照PNGEncoder以消除与Close的并发竞争
// 返回: *Reader 底层阅读器, int 内存场景总页数, *fontCatalog 字体目录, *renderImageCache 共享图像缓存, *gfxgo.PNGEncoder 局部PNG编码器副本, error 空接收者或已关闭错误
func (r *Renderer) stateWithEncoder() (*Reader, int, *fontCatalog, *renderImageCache, *gfxgo.PNGEncoder, error) {
	if r == nil {
		return nil, 0, nil, nil, nil, fmt.Errorf("%w: nil renderer", ErrNilArgument)
	}
	r.mu.Lock()
	closed := r.closed
	rd := r.reader
	hasScenes := r.scenes != nil
	sceneCount := len(r.scenes)
	fonts := r.fonts
	imgCache := r.imgCache
	enc := r.pngEncoder
	box := r.sharedPNGEnc
	r.mu.Unlock()
	if closed || (rd == nil && !hasScenes) || (rd != nil && rd.isClosed()) {
		return nil, 0, nil, nil, nil, os.ErrClosed
	}
	if enc == nil {
		if box != nil {
			enc = box.getOrInit()
		} else {
			enc = r.ensurePNGEncoder()
		}
		if enc == nil {
			enc = gfxgo.NewPNGEncoder()
		}
	}
	return rd, sceneCount, fonts, imgCache, enc, nil
}

// state 校验渲染器与底层阅读器状态并返回共享只读组件（不裸暴露内部scenes切片）
// 返回: *Reader 底层阅读器, int 内存场景总页数, *fontCatalog 字体目录, *renderImageCache 共享图像缓存, error 空接收者或已关闭错误
func (r *Renderer) state() (*Reader, int, *fontCatalog, *renderImageCache, error) {
	if r == nil {
		return nil, 0, nil, nil, fmt.Errorf("%w: nil renderer", ErrNilArgument)
	}
	r.mu.Lock()
	closed := r.closed
	rd := r.reader
	hasScenes := r.scenes != nil
	sceneCount := len(r.scenes)
	fonts := r.fonts
	imgCache := r.imgCache
	r.mu.Unlock()
	if closed || (rd == nil && !hasScenes) || (rd != nil && rd.isClosed()) {
		return nil, 0, nil, nil, os.ErrClosed
	}
	return rd, sceneCount, fonts, imgCache, nil
}

// sceneAt 在持锁状态下读取内存模式指定0基页码的页面场景以消除与SetPageScene的并发数据竞争
// 入参: index 0基页码索引
// 返回: *PageScene 页面场景指针, error 关闭或越界错误
func (r *Renderer) sceneAt(index int) (*PageScene, error) {
	sc, _, err := r.sceneAtWithGen(index)
	return sc, err
}

// sceneAtWithGen 在持锁状态下原子读取内存模式页面场景及当前编译场景缓存代次
// 入参: index 0基页码索引
// 返回: *PageScene 页面场景指针, uint64 场景缓存代次, error 关闭或越界错误
func (r *Renderer) sceneAtWithGen(index int) (*PageScene, uint64, error) {
	r.mu.Lock()
	if r.closed || r.scenes == nil {
		r.mu.Unlock()
		return nil, 0, os.ErrClosed
	}
	if index < 0 || index >= len(r.scenes) {
		n := len(r.scenes)
		r.mu.Unlock()
		return nil, 0, fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, index, n)
	}
	sc := r.scenes[index]
	gen := r.sceneCache.generation()
	r.mu.Unlock()
	return sc, gen, nil
}

// mergeOptions 以渲染器默认配置为基准合并单次覆盖选项（非零或非有限字段均覆盖默认配置以避免静默忽略非法DPI/Scale）
// 入参: override 单次渲染覆盖选项
// 返回: RenderOptions 合并后的有效渲染选项
func (r *Renderer) mergeOptions(override RenderOptions) RenderOptions {
	eff := r.opts
	if override.DPI != 0 || math.IsNaN(override.DPI) {
		eff.DPI = override.DPI
	}
	if override.Scale != 0 || math.IsNaN(override.Scale) {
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
	if override.PNGCompressionLevel != 0 {
		eff.PNGCompressionLevel = override.PNGCompressionLevel
	}
	if override.JPEGQuality > 0 {
		eff.JPEGQuality = override.JPEGQuality
	}
	if override.CacheMaxBytes > 0 {
		eff.CacheMaxBytes = override.CacheMaxBytes
	}
	if override.Limits != nil {
		eff.Limits = override.Limits
	}
	if override.Fonts != nil {
		eff.Fonts = override.Fonts
	}
	if override.FontCache != nil {
		eff.FontCache = override.FontCache
	}
	if override.Warning != nil {
		eff.Warning = override.Warning
	}
	if override.SceneOutlineMode != SceneOutlineAuto {
		eff.SceneOutlineMode = override.SceneOutlineMode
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
// 返回: *fontCatalog 生效字体目录, WarningFunc 生效诊断回调, error FontCache已关闭错误
func (r *Renderer) fontsFor(opts RenderOptions, base *fontCatalog) (*fontCatalog, WarningFunc, error) {
	baseOpts, baseWarn := r.baseFontSettings(base)
	return resolveRenderFonts(base, baseOpts, baseWarn, opts)
}

// fontsForSVG 按本次SVG导出选项复用默认字体目录或派生带新字体与诊断配置的字体目录
// 入参: opts SVG导出选项, base 渲染器默认字体目录
// 返回: *fontCatalog 生效字体目录, WarningFunc 生效诊断回调, error FontCache已关闭错误
func (r *Renderer) fontsForSVG(opts SVGOptions, base *fontCatalog) (*fontCatalog, WarningFunc, error) {
	baseOpts, baseWarn := r.baseFontSettings(base)
	return resolveSVGFonts(base, baseOpts, baseWarn, opts)
}

// get 查询已编译gfxgo.Scene并将命中条目提升至最新槽位，同时返回当前缓存代次
// 入参: key 编译场景缓存键
// 返回: *gfxgo.Scene 命中场景指针, uint64 当前缓存单调代次, bool 是否命中缓存
func (c *compiledSceneLRU) get(key compiledSceneKey) (*gfxgo.Scene, uint64, bool) {
	if c == nil {
		return nil, 0, false
	}
	c.mu.Lock()
	defer c.mu.Unlock()
	for i := len(c.entries) - 1; i >= 0; i-- {
		if c.entries[i].key == key {
			ent := c.entries[i]
			if i != len(c.entries)-1 {
				copy(c.entries[i:], c.entries[i+1:])
				c.entries[len(c.entries)-1] = ent
			}
			return ent.scene, c.gen, true
		}
	}
	return nil, c.gen, false
}

// generation 返回当前编译场景缓存的单调代次
// 返回: uint64 当前代次
func (c *compiledSceneLRU) generation() uint64 {
	if c == nil {
		return 0
	}
	c.mu.Lock()
	g := c.gen
	c.mu.Unlock()
	return g
}

// put 在期望代次与当前代次一致时写入或更新已编译gfxgo.Scene并在超出容量时淘汰最久未使用槽位
// 入参: key 编译场景缓存键, scene 编译后的不可变场景, expectGen 编译启动前捕获的缓存代次
func (c *compiledSceneLRU) put(key compiledSceneKey, scene *gfxgo.Scene, expectGen uint64) {
	if c == nil || scene == nil {
		return
	}
	c.mu.Lock()
	defer c.mu.Unlock()
	if expectGen != c.gen {
		return
	}
	for i := range c.entries {
		if c.entries[i].key == key {
			copy(c.entries[i:], c.entries[i+1:])
			c.entries[len(c.entries)-1] = compiledSceneEntry{key: key, scene: scene}
			return
		}
	}
	if len(c.entries) >= c.cap && c.cap > 0 {
		copy(c.entries, c.entries[1:])
		c.entries[len(c.entries)-1] = compiledSceneEntry{key: key, scene: scene}
		return
	}
	c.entries = append(c.entries, compiledSceneEntry{key: key, scene: scene})
}

// invalidatePage 按0基页码失效该页全部缩放与配置组合对应的编译场景缓存并递增单调代次
// 入参: pageIndex 0基页码索引
func (c *compiledSceneLRU) invalidatePage(pageIndex int) {
	if c == nil {
		return
	}
	c.mu.Lock()
	defer c.mu.Unlock()
	c.gen++
	n := 0
	for _, ent := range c.entries {
		if ent.key.pageIndex != pageIndex {
			c.entries[n] = ent
			n++
		}
	}
	for i := n; i < len(c.entries); i++ {
		c.entries[i] = compiledSceneEntry{}
	}
	c.entries = c.entries[:n]
}

// clear 清空全部已编译场景槽位并递增单调代次阻断在途旧编译结果写回
func (c *compiledSceneLRU) clear() {
	if c == nil {
		return
	}
	c.mu.Lock()
	defer c.mu.Unlock()
	c.gen++
	clear(c.entries)
	c.entries = c.entries[:0]
}

// ensureRGBA 按需并发安全地将gfxgo.Surface转换为预乘*image.RGBA（PixelRGBA8Premul直出零拷贝，独立副本补记缓存增量）
// 返回: *image.RGBA 预乘RGBA图像
func (b *cachedBitmap) ensureRGBA() *image.RGBA {
	if b == nil {
		return nil
	}
	b.rgbaOnce.Do(func() {
		if b.rgba == nil && b.surf != nil {
			rgba := surfaceToRGBA(b.surf)
			b.rgba = rgba
			if rgba != nil && len(rgba.Pix) > 0 && (len(b.surf.Data) == 0 || unsafe.SliceData(rgba.Pix) != unsafe.SliceData(b.surf.Data)) {
				extra := int64(len(rgba.Pix))
				b.bytes += extra
				if b.cache != nil && b.node != nil {
					b.cache.addBitmapBytes(b.node, extra)
				}
			}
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
	evictMapBatch(c.facesByHash, renderImageCacheMaxFaces)
	c.facesByHash[hk] = f
	c.faceMu.Unlock()
	return f, nil
}

// addBitmapBytes 为已在LRU中的位图节点补记延迟分配双缓冲增量字节并按预算淘汰最久未用条目
// 入参: node 目标LRU位图节点, delta 新增内存字节数
func (c *renderImageCache) addBitmapBytes(node *bitmapCacheNode, delta int64) {
	if c == nil || node == nil || delta <= 0 {
		return
	}
	c.mu.Lock()
	defer c.mu.Unlock()
	inCache := false
	if node.isEffect {
		inCache = c.effectBitmaps[node.effKey] == node
	} else {
		inCache = c.bitmaps[node.sum] == node
	}
	if !inCache {
		return
	}
	node.bytes += delta
	c.curBytes += delta
	c.evictLocked()
}

// clear 清空缓存内全部位图、特效位图、图案瓦片、SVG文档与解析字体面
func (c *renderImageCache) clear() {
	if c == nil {
		return
	}
	c.mu.Lock()
	c.head = nil
	c.tail = nil
	c.curBytes = 0
	clear(c.bitmaps)
	clear(c.effectBitmaps)
	clear(c.patterns)
	clear(c.svgs)
	c.mu.Unlock()
	c.faceMu.Lock()
	clear(c.facesByHash)
	c.faceMu.Unlock()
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
	bm.cache = c
	bm.node = node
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
	bm.cache = c
	bm.node = node
	c.effectBitmaps[key] = node
	c.curBytes += node.bytes
	c.linkHeadLocked(node)
	c.evictLocked()
	return bm
}

// loadBitmapWithSumLimits 并发安全地按可选资源上限校验并经内容SHA-256摘要与singleFlight解码缓存位图
// 入参: ctx 取消上下文, data 位图原始编码字节, limits 可选渲染资源上限
// 返回: *cachedBitmap 解码并缓存的位图条目, [32]byte 图像内容SHA-256摘要, error 解码、限额或取消错误
func (c *renderImageCache) loadBitmapWithSumLimits(ctx context.Context, data []byte, limits *gfxgo.Limits) (*cachedBitmap, [32]byte, error) {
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
		if limits != nil && bm != nil && bm.surf != nil {
			if lerr := checkBitmapDecodeLimits(bm.surf.Width, bm.surf.Height, limits); lerr != nil {
				return nil, sum, lerr
			}
		}
		return bm, sum, nil
	}
	c.mu.Unlock()
	if limits != nil {
		maxPx, maxMem := extractBaseImageLimits(limits)
		if info, perr := baseimg.ProbeWithLimits(ctx, data, maxPx, maxMem); perr == nil && info.Width > 0 && info.Height > 0 {
			if lerr := checkBitmapDecodeLimits(info.Width, info.Height, limits); lerr != nil {
				return nil, sum, lerr
			}
		} else if perr != nil {
			if isContextCancelErr(perr, ctx) {
				return nil, sum, contextCancelErr(perr, ctx)
			}
			if errors.Is(perr, baseimg.ErrLimitExceeded) {
				return nil, sum, fmt.Errorf("%w: %w: %w", ErrLimitExceeded, gfxgo.ErrLimit, perr)
			}
		}
	}
	c.mu.Lock()
	if node, ok := c.bitmaps[sum]; ok {
		c.touchLocked(node)
		bm := node.bm
		c.mu.Unlock()
		if limits != nil && bm != nil && bm.surf != nil {
			if lerr := checkBitmapDecodeLimits(bm.surf.Width, bm.surf.Height, limits); lerr != nil {
				return nil, sum, lerr
			}
		}
		return bm, sum, nil
	}
	flightKey := makeBitmapFlightKey(sum, limits)
	call, waiting := c.inflightBitmaps[flightKey]
	if waiting {
		call.waiters++
		c.mu.Unlock()
	} else {
		var limCopy *gfxgo.Limits
		if limits != nil {
			lv := *limits
			limCopy = &lv
		}
		workCtx, cancel := context.WithCancel(context.Background())
		call = &bitmapFlightCall{done: make(chan struct{}), cancel: cancel, waiters: 1}
		c.inflightBitmaps[flightKey] = call
		c.mu.Unlock()
		go func() {
			var bm *cachedBitmap
			var err error
			completed := false
			var panicVal any
			defer func() {
				defer cancel()
				c.mu.Lock()
				if completed {
					if err == nil && bm != nil && workCtx.Err() == nil {
						bm = c.putBitmapLocked(sum, bm)
					}
					call.bm = bm
					call.err = err
				} else {
					call.err = fmt.Errorf("%w: %v", errRenderCacheFlightPanicked, panicVal)
				}
				if c.inflightBitmaps[flightKey] == call {
					delete(c.inflightBitmaps, flightKey)
				}
				close(call.done)
				c.mu.Unlock()
			}()
			defer func() {
				if r := recover(); r != nil {
					panicVal = r
				}
			}()
			bm, err = decodeBitmapDirectWithLimits(workCtx, data, limCopy)
			completed = true
		}()
	}
	select {
	case <-call.done:
		if err := ctx.Err(); err != nil {
			return nil, sum, err
		}
		if call.err == nil && limits != nil && call.bm != nil && call.bm.surf != nil {
			if lerr := checkBitmapDecodeLimits(call.bm.surf.Width, call.bm.surf.Height, limits); lerr != nil {
				return nil, sum, lerr
			}
		}
		return call.bm, sum, call.err
	case <-ctx.Done():
		c.mu.Lock()
		call.waiters--
		if call.waiters <= 0 {
			call.cancel()
			if c.inflightBitmaps[flightKey] == call {
				delete(c.inflightBitmaps, flightKey)
			}
		}
		c.mu.Unlock()
		return nil, sum, ctx.Err()
	}
}

// loadBitmapWithEffects 并发安全地加载并缓存施加像素色彩特效后的位图与gfxgo表面，支持全部等待方取消时中止后台执行
// 入参: ctx 取消上下文, data 位图原始编码字节, eff 图像色彩特效配置
// 返回: *cachedBitmap 特效处理并缓存的位图条目, error 解码或取消错误
func (c *renderImageCache) loadBitmapWithEffects(ctx context.Context, data []byte, eff *SceneImageEffects) (*cachedBitmap, error) {
	return c.loadBitmapWithEffectsLimits(ctx, data, eff, nil)
}

// loadBitmapWithEffectsLimits 并发安全地按可选资源上限加载并缓存施加像素色彩特效后的位图与gfxgo表面
// 入参: ctx 取消上下文, data 位图原始编码字节, eff 图像色彩特效配置, limits 可选渲染资源上限
// 返回: *cachedBitmap 特效处理并缓存的位图条目, error 解码、限额或取消错误
func (c *renderImageCache) loadBitmapWithEffectsLimits(ctx context.Context, data []byte, eff *SceneImageEffects, limits *gfxgo.Limits) (*cachedBitmap, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	base, sum, err := c.loadBitmapWithSumLimits(ctx, data, limits)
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
	call, waiting := c.inflightEffects[key]
	if waiting {
		call.waiters++
		c.mu.Unlock()
	} else {
		workCtx, cancel := context.WithCancel(context.Background())
		call = &bitmapFlightCall{done: make(chan struct{}), cancel: cancel, waiters: 1}
		c.inflightEffects[key] = call
		c.mu.Unlock()
		go func() {
			var entry *cachedBitmap
			var ferr error
			var cacheable bool
			completed := false
			var panicVal any
			defer func() {
				defer cancel()
				c.mu.Lock()
				if completed {
					if ferr != nil {
						call.err = ferr
					} else {
						if cacheable && workCtx.Err() == nil {
							entry = c.putEffectBitmapLocked(key, entry)
						}
						call.bm = entry
					}
				} else {
					call.err = fmt.Errorf("%w: %v", errRenderCacheFlightPanicked, panicVal)
				}
				if c.inflightEffects[key] == call {
					delete(c.inflightEffects, key)
				}
				close(call.done)
				c.mu.Unlock()
			}()
			defer func() {
				if r := recover(); r != nil {
					panicVal = r
				}
			}()
			surf, processed, applyErr := applyImageColorEffectsSurface(workCtx, base.surf, eff)
			if applyErr != nil {
				if isContextCancelErr(applyErr, workCtx) {
					ferr = contextCancelErr(applyErr, workCtx)
				} else {
					entry = base
				}
			} else if surf != nil {
				entry = &cachedBitmap{
					surf:   surf,
					rgba:   processed,
					format: base.format,
					bytes:  max(int64(len(surf.Data)), 64),
				}
				cacheable = true
			} else {
				entry = base
			}
			completed = true
		}()
	}
	select {
	case <-call.done:
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		return call.bm, call.err
	case <-ctx.Done():
		c.mu.Lock()
		call.waiters--
		if call.waiters <= 0 {
			call.cancel()
			if c.inflightEffects[key] == call {
				delete(c.inflightEffects, key)
			}
		}
		c.mu.Unlock()
		return nil, ctx.Err()
	}
}

// loadPatternSurface 并发安全地按图案名称与前背景色构造并缓存8x8标准DrawingML图案表面
// 入参: pattern 预置图案名称, fg 前景色, bg 背景色
// 返回: *gfxgo.Surface 8x8预乘图案表面，创建失败返回nil
func (c *renderImageCache) loadPatternSurface(pattern string, fg, bg gfxgo.Color) *gfxgo.Surface {
	normPattern := strings.ToLower(strings.TrimSpace(pattern))
	key := patternCacheKey{pattern: normPattern, fg: packColorRGBA8(fg), bg: packColorRGBA8(bg)}
	c.mu.Lock()
	if surf, ok := c.patterns[key]; ok {
		c.mu.Unlock()
		return surf
	}
	c.mu.Unlock()
	bits, ok := PatternBits(pattern)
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
	evictMapBatch(c.patterns, renderImageCacheMaxPatterns)
	c.patterns[key] = surf
	c.mu.Unlock()
	return surf
}

// loadSVG 并发安全地按内容摘要、字体目录、解码限额与引用计数singleFlight解析并缓存嵌入式SVG文档与桥接字体轮廓的场景
// 入参: ctx 取消上下文, data SVG原始字节, fonts 文本转轮廓采用的字体目录, limits 可选渲染资源上限
// 返回: *cachedSVGDoc 解析并缓存的SVG条目, error 解析、限额、取消或构建错误
func (c *renderImageCache) loadSVG(ctx context.Context, data []byte, fonts *fontCatalog, limits *gfxgo.Limits) (*cachedSVGDoc, error) {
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
	decLimits := resolveSVGDecodeLimits(limits)
	key := svgCacheKey{
		sum:            sha256.Sum256(data),
		fontCatalogID:  fontCatalogID,
		maxPixels:      decLimits.MaxPixels,
		maxMemoryBytes: decLimits.MaxMemoryBytes,
		maxEdges:       decLimits.MaxEdges,
		maxLayers:      decLimits.MaxLayers,
	}
	c.mu.Lock()
	if cached, ok := c.svgs[key]; ok {
		c.mu.Unlock()
		return cached, nil
	}
	call, waiting := c.inflightSVGs[key]
	if waiting {
		call.waiters++
		c.mu.Unlock()
	} else {
		workCtx, cancel := context.WithCancel(context.Background())
		call = &svgFlightCall{done: make(chan struct{}), cancel: cancel, waiters: 1}
		c.inflightSVGs[key] = call
		c.mu.Unlock()
		go func() {
			var entry *cachedSVGDoc
			var err error
			completed := false
			var panicVal any
			defer func() {
				defer cancel()
				c.mu.Lock()
				if completed {
					if err == nil && entry != nil && workCtx.Err() == nil {
						if old, ok := c.svgs[key]; ok {
							entry = old
						} else {
							evictMapBatch(c.svgs, renderImageCacheMaxSVGs)
							c.svgs[key] = entry
						}
					}
					call.doc = entry
					call.err = err
				} else {
					call.err = fmt.Errorf("%w: %v", errRenderCacheFlightPanicked, panicVal)
				}
				if c.inflightSVGs[key] == call {
					delete(c.inflightSVGs, key)
				}
				close(call.done)
				c.mu.Unlock()
			}()
			defer func() {
				if r := recover(); r != nil {
					panicVal = r
				}
			}()
			decOpts := svg.DecodeOptions{ResolveText: makeSVGTextResolver(fonts), Limits: decLimits}
			var doc *svg.Document
			doc, err = svg.Parse(workCtx, bytes.NewReader(data), decOpts)
			if err == nil {
				var scene *gfxgo.Scene
				scene, err = doc.BuildScene(workCtx, decOpts)
				if err == nil {
					w, h := doc.Width(), doc.Height()
					if !isFiniteFloat(w) || w <= 0 || !isFiniteFloat(h) || h <= 0 {
						if vb, ok := doc.ViewBox(); ok {
							if (!isFiniteFloat(w) || w <= 0) && isFiniteFloat(vb.Width()) && vb.Width() > 0 {
								w = vb.Width()
							}
							if (!isFiniteFloat(h) || h <= 0) && isFiniteFloat(vb.Height()) && vb.Height() > 0 {
								h = vb.Height()
							}
						}
					}
					entry = &cachedSVGDoc{scene: scene, w: w, h: h}
				}
			}
			if err != nil && errors.Is(err, gfxgo.ErrLimit) {
				err = fmt.Errorf("%w: %w", ErrLimitExceeded, err)
			}
			completed = true
		}()
	}
	select {
	case <-call.done:
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		return call.doc, call.err
	case <-ctx.Done():
		c.mu.Lock()
		call.waiters--
		if call.waiters <= 0 {
			call.cancel()
			if c.inflightSVGs[key] == call {
				delete(c.inflightSVGs, key)
			}
		}
		c.mu.Unlock()
		return nil, ctx.Err()
	}
}

// warn 统一上报SVG序列化阶段的非致命诊断告警
// 入参: stage 诊断阶段名, code 诊断代码, msg 诊断详情
func (w *svgSceneWriter) warn(stage, code, msg string) {
	if w == nil || w.warning == nil {
		return
	}
	w.warning(Diagnostic{Stage: stage, Code: code, Message: msg})
}

// writeElements 递归序列化SceneElement切片到SVG正文与defs定义区，触及组递归深度上限时上报诊断并继续扁平输出子树绝不静默丢弃
// 入参: ctx 取消上下文, elems 场景元素切片
// 返回: error 上下文取消错误
func (w *svgSceneWriter) writeElements(ctx context.Context, elems []SceneElement) error {
	maxGroupDepth := w.effectiveMaxDepth()
	maxEffDepth := w.effectiveMaxEffectDepth()
	flattenOnly := false
	if maxGroupDepth >= 0 && w.recursionDepth >= maxGroupDepth {
		if !w.depthWarned {
			w.depthWarned = true
			w.warn("svg", "groupDepthExceeded", fmt.Sprintf("SVG group recursion depth exceeded %d; flattening nested elements", maxGroupDepth))
		}
		flattenOnly = true
	} else {
		w.recursionDepth++
		defer func() {
			w.recursionDepth--
		}()
	}
	clipStack := make([]bool, 0, 8)
	ctmStack := make([]gfxgo.Matrix, 0, 8)
	groupDepth := 0
	flatGroupSkips := 0
	anchorOpen := false
	curAnchorKey := ""
	closeAnchor := func() {
		if anchorOpen {
			w.body.WriteString(`</g>`)
			anchorOpen = false
			curAnchorKey = ""
		}
	}
	syncAnchor := func(el SceneElement) {
		if !w.emitAnchors {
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
		w.body.WriteString(`<g class="oox-el"`)
		if el.ShapeID != "" {
			w.body.WriteString(` data-shape-id="`)
			w.writeEscaped(&w.body, el.ShapeID)
			w.body.WriteByte('"')
		}
		if el.BuildTarget != "" {
			w.body.WriteString(` data-build-target="`)
			w.writeEscaped(&w.body, el.BuildTarget)
			w.body.WriteByte('"')
		}
		if el.ObjectName != "" {
			w.body.WriteString(` data-object-name="`)
			w.writeEscaped(&w.body, el.ObjectName)
			w.body.WriteByte('"')
		}
		if hasParaIdx {
			w.body.WriteString(` data-para-idx="`)
			w.body.WriteString(strconv.Itoa(el.ParagraphIndex))
			w.body.WriteByte('"')
		}
		w.body.WriteByte('>')
		anchorOpen = true
		curAnchorKey = key
	}
	for i := 0; i < len(elems); i++ {
		if w.ctxErr != nil {
			closeAnchor()
			return w.ctxErr
		}
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				closeAnchor()
				return err
			}
		}
		el := elems[i]
		switch el.Kind {
		case SceneElementPath:
			syncAnchor(el)
			if bm := gfxBlendToSVGBlend(el.BlendMode); bm != "" {
				w.body.WriteString(`<g style="mix-blend-mode:`)
				w.body.WriteString(bm)
				w.body.WriteString(`">`)
				w.writePath(el.Path)
				w.body.WriteString(`</g>`)
			} else {
				w.writePath(el.Path)
			}
		case SceneElementText:
			syncAnchor(el)
			if bm := gfxBlendToSVGBlend(el.BlendMode); bm != "" {
				w.body.WriteString(`<g style="mix-blend-mode:`)
				w.body.WriteString(bm)
				w.body.WriteString(`">`)
				w.writeText(el.Text)
				w.body.WriteString(`</g>`)
			} else {
				w.writeText(el.Text)
			}
		case SceneElementImage:
			syncAnchor(el)
			if bm := gfxBlendToSVGBlend(el.BlendMode); bm != "" {
				w.body.WriteString(`<g style="mix-blend-mode:`)
				w.body.WriteString(bm)
				w.body.WriteString(`">`)
				w.writeImage(el.Image)
				w.body.WriteString(`</g>`)
			} else {
				w.writeImage(el.Image)
			}
		case SceneElementClipPush:
			closeAnchor()
			if el.Clip != nil && !el.Clip.Path.Empty() {
				cp := el.Clip.Path
				if !el.Clip.Matrix.IsZero() && !el.Clip.Matrix.IsIdentity() {
					cp = cp.Transform(el.Clip.Matrix)
				}
				w.writeClipPush(cp, el.Clip.Rule)
				clipStack = append(clipStack, true)
			} else {
				clipStack = append(clipStack, false)
			}
		case SceneElementClipPop:
			closeAnchor()
			if len(clipStack) > 0 {
				pushed := clipStack[len(clipStack)-1]
				clipStack = clipStack[:len(clipStack)-1]
				if pushed {
					w.body.WriteString(`</g>`)
				}
			}
		case SceneElementGroupPush:
			closeAnchor()
			if flattenOnly || (maxGroupDepth >= 0 && w.recursionDepth+groupDepth >= maxGroupDepth) {
				if !w.depthWarned {
					w.depthWarned = true
					w.warn("svg", "groupDepthExceeded", fmt.Sprintf("SVG group recursion depth exceeded %d; flattening nested elements", maxGroupDepth))
				}
				flatGroupSkips++
				continue
			}
			if el.Group != nil && svgNeedsWorldEffects(el.Group.Effects, el.Group.Matrix) && (maxEffDepth < 0 || w.effectDepth < maxEffDepth) {
				endIdx := findMatchingGroupPop(elems, i)
				subElems := elems[i+1 : endIdx]
				localB := estimateElementsBoundsWithLimit(subElems, w.fonts, maxGroupDepth)
				worldB := transformRectBounds(localB, el.Group.Matrix)
				cpGroup := *el.Group
				cpGroup.Effects = nil
				shadowElems := make([]SceneElement, 0, len(subElems)+2)
				shadowElems = append(shadowElems, SceneElement{Kind: SceneElementGroupPush, Group: &cpGroup, BlendMode: el.BlendMode})
				shadowElems = append(shadowElems, subElems...)
				shadowElems = append(shadowElems, SceneElement{Kind: SceneElementGroupPop})
				w.effectDepth++
				w.writeWithSVGEffects(el.Group.Effects, el.Group.Matrix, worldB, 0, shadowElems, func() {
					w.body.WriteString(`<g`)
					if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
						w.body.WriteString(` opacity="`)
						w.writeNum(&w.body, el.Group.Opacity)
						w.body.WriteByte('"')
					}
					grpBlend := el.Group.BlendMode
					if grpBlend == gfxgo.BlendNormal {
						grpBlend = el.BlendMode
					}
					bm := gfxBlendToSVGBlend(grpBlend)
					if el.Group.Isolated || bm != "" {
						w.body.WriteString(` style="`)
						if el.Group.Isolated {
							w.body.WriteString(`isolation:isolate`)
							if bm != "" {
								w.body.WriteByte(';')
							}
						}
						if bm != "" {
							w.body.WriteString(`mix-blend-mode:`)
							w.body.WriteString(bm)
						}
						w.body.WriteByte('"')
					}
					w.writeMatrixAttr(&w.body, el.Group.Matrix)
					w.body.WriteByte('>')
					savedCTM := w.ctm
					if !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
						if w.ctm.IsZero() {
							w.ctm = el.Group.Matrix
						} else {
							w.ctm = w.ctm.Mul(el.Group.Matrix)
						}
					}
					if err := w.writeElements(ctx, subElems); err != nil && w.ctxErr == nil {
						w.ctxErr = err
					}
					w.ctm = savedCTM
					w.body.WriteString(`</g>`)
				})
				w.effectDepth--
				i = endIdx
				continue
			}
			w.body.WriteString(`<g`)
			ctmStack = append(ctmStack, w.ctm)
			if el.Group != nil {
				if !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
					if w.ctm.IsZero() {
						w.ctm = el.Group.Matrix
					} else {
						w.ctm = w.ctm.Mul(el.Group.Matrix)
					}
				}
				if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.writeNum(&w.body, el.Group.Opacity)
					w.body.WriteByte('"')
				}
				grpBlend := el.Group.BlendMode
				if grpBlend == gfxgo.BlendNormal {
					grpBlend = el.BlendMode
				}
				bm := gfxBlendToSVGBlend(grpBlend)
				if el.Group.Isolated || bm != "" {
					w.body.WriteString(` style="`)
					if el.Group.Isolated {
						w.body.WriteString(`isolation:isolate`)
						if bm != "" {
							w.body.WriteByte(';')
						}
					}
					if bm != "" {
						w.body.WriteString(`mix-blend-mode:`)
						w.body.WriteString(bm)
					}
					w.body.WriteByte('"')
				}
				if hasActiveEffects(el.Group.Effects) {
					endIdx := findMatchingGroupPop(elems, i)
					localB := estimateElementsBoundsWithLimit(elems[i+1:endIdx], w.fonts, maxGroupDepth)
					if fid := w.addEffectFilterDef(el.Group.Effects, localB, 0); fid != "" {
						w.body.WriteString(` filter="url(#`)
						w.body.WriteString(fid)
						w.body.WriteString(`)"`)
					}
				}
				w.writeMatrixAttr(&w.body, el.Group.Matrix)
			} else if bm := gfxBlendToSVGBlend(el.BlendMode); bm != "" {
				w.body.WriteString(` style="mix-blend-mode:`)
				w.body.WriteString(bm)
				w.body.WriteByte('"')
			}
			w.body.WriteByte('>')
			groupDepth++
		case SceneElementGroupPop:
			closeAnchor()
			if flatGroupSkips > 0 {
				flatGroupSkips--
			} else if groupDepth > 0 {
				w.body.WriteString(`</g>`)
				groupDepth--
				if len(ctmStack) > 0 {
					w.ctm = ctmStack[len(ctmStack)-1]
					ctmStack = ctmStack[:len(ctmStack)-1]
				}
			}
		}
	}
	closeAnchor()
	for groupDepth > 0 {
		w.body.WriteString(`</g>`)
		groupDepth--
		if len(ctmStack) > 0 {
			w.ctm = ctmStack[len(ctmStack)-1]
			ctmStack = ctmStack[:len(ctmStack)-1]
		}
	}
	for len(clipStack) > 0 {
		pushed := clipStack[len(clipStack)-1]
		clipStack = clipStack[:len(clipStack)-1]
		if pushed {
			w.body.WriteString(`</g>`)
		}
	}
	if w.ctxErr != nil {
		return w.ctxErr
	}
	return nil
}

// writeNumWithPrec 按指定小数精度将浮点数零分配紧凑格式化并直接写入目标缓冲
// 入参: dst 目标字节缓冲区, v 待格式化浮点数值, prec 保留小数位数
func (w *svgSceneWriter) writeNumWithPrec(dst *bytes.Buffer, v float64, prec int) {
	if math.IsNaN(v) || math.IsInf(v, 0) || math.Abs(v) < 1e-9 {
		dst.WriteByte('0')
		return
	}
	b := strconv.AppendFloat(w.numBuf[:0], v, 'f', prec, 64)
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

// writeNum 按配置小数精度将浮点数零分配紧凑格式化并直接写入目标缓冲
// 入参: dst 目标字节缓冲区, v 待格式化浮点数值
func (w *svgSceneWriter) writeNum(dst *bytes.Buffer, v float64) {
	w.writeNumWithPrec(dst, v, w.prec)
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

// resetForPage 重置SVG写入器的单页状态并保留底层缓冲容量及字体缓存以支持多页HTML导出零扩容复用
// 入参: ctx 新一页上下文, pageSeq 页序号
func (w *svgSceneWriter) resetForPage(ctx context.Context, pageSeq int) {
	w.ctx = ctx
	w.ctxErr = nil
	w.defs.Reset()
	w.body.Reset()
	w.nextID = 0
	w.recursionDepth = 0
	w.effectDepth = 0
	w.idPrefix = "p" + strconv.Itoa(pageSeq) + "_"
	w.emittedLinks = w.emittedLinks[:0]
	w.depthWarned = false
	w.lastDecodeWarned = false
}

// cachedFontFamily 按字体名与文本CJK特征缓存安全SVG字体回退栈以消除逐元素重复构造开销
// 入参: family 原始字体族名, text 文本内容
// 返回: string 安全格式化后的SVG font-family属性值
func (w *svgSceneWriter) cachedFontFamily(family, text string) string {
	hasCJK := false
	for i := 0; i < len(text); {
		if text[i] < utf8.RuneSelf {
			i++
			continue
		}
		r, sz := utf8.DecodeRuneInString(text[i:])
		i += sz
		if isCJKRune(r) {
			hasCJK = true
			break
		}
	}
	k := svgFontFamKey{family: family, hasCJK: hasCJK}
	if w.fontFamCache != nil {
		if v, ok := w.fontFamCache[k]; ok {
			return v
		}
	} else {
		w.fontFamCache = make(map[svgFontFamKey]string, 16)
	}
	sample := ""
	if hasCJK {
		sample = "中"
	}
	v := svgFontFamilyValue(family, sample)
	w.fontFamCache[k] = v
	return v
}

// faceHasColorTable 缓存查询文本主字体是否包含彩色字形表
// 入参: t 场景文本图元
// 返回: bool 主字体是否含COLR/CBDT/sbix/SVG彩色表
func (w *svgSceneWriter) faceHasColorTable(t *SceneText) bool {
	if w.fonts == nil {
		return false
	}
	k := svgFaceColorKey{family: t.FontFamily, weight: t.Weight, bold: t.Bold, italic: t.Italic}
	if w.faceColorCache != nil {
		if v, ok := w.faceColorCache[k]; ok {
			return v
		}
	} else {
		w.faceColorCache = make(map[svgFaceColorKey]bool, 16)
	}
	face := w.fonts.resolveFaceWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic)
	has := face != nil && face.HasColorTable()
	w.faceColorCache[k] = has
	return has
}

// faceHasColorGlyph 逐字形缓存检测指定字体面与字形编号是否真正命中COLR彩色图层或CBDT/sbix/SVG彩色字形载荷
// 入参: face 目标字体面, gid 字形编号, ppem 目标位图字号像素
// 返回: bool 该字形是否真正具备彩色字形载荷
func (w *svgSceneWriter) faceHasColorGlyph(face *basefont.Face, gid uint16, ppem int) bool {
	if face == nil || gid == 0 || !face.HasColorTable() {
		return false
	}
	k := svgGlyphColorKey{face: face, gid: gid}
	if w.glyphColorCache != nil {
		if v, ok := w.glyphColorCache[k]; ok {
			return v
		}
	} else {
		w.glyphColorCache = make(map[svgGlyphColorKey]bool, 32)
	}
	has := false
	if layers, ok := face.ColorGlyphWithOptions(gid, 0, resolveColorGlyphMaxLayers(w.opts.Limits)); ok && len(layers) > 0 {
		has = true
	} else {
		var maxPx, maxMem int64
		if w.opts.Limits != nil && (w.opts.Limits.MaxPixels != 0 || w.opts.Limits.MaxMemoryBytes != 0) {
			if w.opts.Limits.MaxPixels > 0 {
				maxPx = w.opts.Limits.MaxPixels
			} else {
				maxPx = -1
			}
			if w.opts.Limits.MaxMemoryBytes > 0 {
				maxMem = w.opts.Limits.MaxMemoryBytes
			} else {
				maxMem = -1
			}
		}
		if data, _, _, ok := face.ColorGlyphBitmapWithMetricsContext(w.ctx, gid, ppem, maxPx, maxMem); ok && len(data) > 0 {
			has = true
		}
		if w.ctxErr == nil && w.ctx != nil {
			w.ctxErr = w.ctx.Err()
		}
	}
	if w.ctx == nil || w.ctx.Err() == nil {
		w.glyphColorCache[k] = has
	}
	return has
}

// writeEscaped 将文本按XML 1.0安全规则转义并剔除非法控制字符与无效码点后批量写入目标缓冲
// 入参: dst 目标字节缓冲区, s 原始文本字符串
func (w *svgSceneWriter) writeEscaped(dst *bytes.Buffer, s string) {
	segStart := 0
	for i := 0; i < len(s); {
		b := s[i]
		if b < utf8.RuneSelf {
			if b >= 0x20 && b != '&' && b != '<' && b != '>' && b != '"' && b != '\'' {
				i++
				continue
			}
			if b == '\t' || b == '\n' || b == '\r' {
				i++
				continue
			}
			if segStart < i {
				dst.WriteString(s[segStart:i])
			}
			i++
			switch b {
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
			}
			segStart = i
			continue
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		if (r == utf8.RuneError && sz == 1) || !((r >= 0x20 && r <= 0xD7FF) || (r >= 0xE000 && r <= 0xFFFD) || (r >= 0x10000 && r <= 0x10FFFF)) {
			if segStart < i {
				dst.WriteString(s[segStart:i])
			}
			i += sz
			segStart = i
			continue
		}
		i += sz
	}
	if segStart < len(s) {
		dst.WriteString(s[segStart:])
	}
}

// writeNamedMatrixAttr 当仿射矩阵非零且非单位矩阵时写入指定SVG变换属性（如transform/gradientTransform/patternTransform）
// 入参: dst 目标字节缓冲区, attr 属性名称, m 仿射变换矩阵
func (w *svgSceneWriter) writeNamedMatrixAttr(dst *bytes.Buffer, attr string, m gfxgo.Matrix) {
	if m.IsZero() || m.IsIdentity() {
		return
	}
	p := m.AffineParams()
	linPrec := max(w.prec, 6)
	dst.WriteByte(' ')
	dst.WriteString(attr)
	dst.WriteString(`="matrix(`)
	w.writeNumWithPrec(dst, p[0], linPrec)
	dst.WriteByte(' ')
	w.writeNumWithPrec(dst, p[1], linPrec)
	dst.WriteByte(' ')
	w.writeNumWithPrec(dst, p[2], linPrec)
	dst.WriteByte(' ')
	w.writeNumWithPrec(dst, p[3], linPrec)
	dst.WriteByte(' ')
	w.writeNum(dst, p[4])
	dst.WriteByte(' ')
	w.writeNum(dst, p[5])
	dst.WriteString(`)"`)
}

// writeMatrixAttr 当矩阵非零且非单位矩阵时写入SVG transform="matrix(...)"属性
// 入参: dst 目标字节缓冲区, m 仿射变换矩阵
func (w *svgSceneWriter) writeMatrixAttr(dst *bytes.Buffer, m gfxgo.Matrix) {
	w.writeNamedMatrixAttr(dst, "transform", m)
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

// allocID 分配单个defs内唯一的SVG元素ID（配置idPrefix时自动添加页级前缀防多页DOM冲突）
// 入参: prefix ID字母前缀
// 返回: string 唯一SVG元素ID
func (w *svgSceneWriter) allocID(prefix string) string {
	w.nextID++
	b := w.numBuf[:0]
	if w.idPrefix != "" {
		b = append(b, w.idPrefix...)
	}
	b = append(b, prefix...)
	b = strconv.AppendInt(b, int64(w.nextID), 10)
	return string(b)
}

// writeClipPush 零分配在defs中注册clipPath定义并在body中打开对应裁剪分组标签
// 入参: p 裁剪矢量路径, rule 填充绕数规则
func (w *svgSceneWriter) writeClipPush(p gfxgo.Path, rule gfxgo.FillRule) {
	w.nextID++
	var idBuf [40]byte
	id := idBuf[:0]
	if w.idPrefix != "" {
		id = append(id, w.idPrefix...)
	}
	id = append(id, 'c')
	id = strconv.AppendInt(id, int64(w.nextID), 10)
	w.defs.WriteString(`<clipPath id="`)
	w.defs.Write(id)
	w.defs.WriteString(`"><path d="`)
	w.writePathData(&w.defs, p)
	w.defs.WriteByte('"')
	if rule == gfxgo.FillEvenOdd {
		w.defs.WriteString(` clip-rule="evenodd"`)
	}
	w.defs.WriteString(`/></clipPath>`)
	w.body.WriteString(`<g clip-path="url(#`)
	w.body.Write(id)
	w.body.WriteString(`)">`)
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

// writeSVGFilterOpenTag 写入filter起始标签，零宽/零高对象及大模糊半径效果按svgFilterPadding动态使用userSpaceOnUse扩边防裁切，并在blur/@grow=0时严格收紧滤镜区域
// 入参: id 滤镜唯一ID, eff 视觉效果集合, bounds 目标对象包围盒, strokePad 描边基础边距
func (w *svgSceneWriter) writeSVGFilterOpenTag(id string, eff *SceneEffects, bounds gfxgo.Rect, strokePad float64) {
	w.defs.WriteString(`<filter id="`)
	w.defs.WriteString(id)
	if eff != nil && eff.Blur != nil && eff.Blur.Radius > 0 && eff.Blur.Grow != nil && !*eff.Blur.Grow && eff.OuterShadow == nil && eff.Glow == nil {
		w.defs.WriteString(`" x="0%" y="0%" width="100%" height="100%">`)
		return
	}
	pad := svgFilterPadding(eff, strokePad)
	hasBounds := bounds.Min != (gfxgo.Point{}) || bounds.Max != (gfxgo.Point{})
	bw := bounds.Max.X - bounds.Min.X
	bh := bounds.Max.Y - bounds.Min.Y
	needUserSpace := svgBoundsNeedsUserSpaceFilter(bounds) || (hasBounds && bw > 0 && bh > 0 && (pad > bw*0.35 || pad > bh*0.35))
	if needUserSpace {
		x0 := bounds.Min.X - pad
		y0 := bounds.Min.Y - pad
		fw := math.Max(bw, 0) + pad*2
		fh := math.Max(bh, 0) + pad*2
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

// addEffectFilterDef 在defs中注册阴影、发光、真柔化边缘、模糊与DAG扩展滤镜的SVG filter并返回其ID
// 入参: eff 视觉效果集合, bounds 目标对象包围盒, strokePad 描边基础边距
// 返回: string 注册的filter元素ID，无滤镜效果时返回空串
func (w *svgSceneWriter) addEffectFilterDef(eff *SceneEffects, bounds gfxgo.Rect, strokePad float64) string {
	if eff == nil {
		return ""
	}
	dagMat, hasDAGColor := buildSceneEffectDAGColorMatrix(eff.DAGOps)
	var alphaOutsetRad float64
	for _, op := range eff.DAGOps {
		if op.Kind == "alphaOutset" && isFiniteFloat(op.Radius) && math.Abs(op.Radius) > 1e-4 {
			alphaOutsetRad += op.Radius
		}
	}
	hasDAG := hasDAGColor || math.Abs(alphaOutsetRad) > 1e-4
	if eff.OuterShadow == nil && eff.Glow == nil && eff.SoftEdge == nil && eff.Blur == nil && eff.InnerShadow == nil && !hasDAG {
		return ""
	}
	id := w.allocID("f")
	w.writeSVGFilterOpenTag(id, eff, bounds, strokePad)
	curIn := "SourceGraphic"
	if hasDAGColor {
		w.defs.WriteString(`<feColorMatrix in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`" type="matrix" values="`)
		for i, mv := range dagMat {
			if i > 0 {
				w.defs.WriteByte(' ')
			}
			w.writeNum(&w.defs, mv)
		}
		w.defs.WriteString(`" result="dagCol"/>`)
		curIn = "dagCol"
	}
	if alphaOutsetRad < -1e-4 {
		w.defs.WriteString(`<feMorphology in="SourceAlpha" operator="erode" radius="`)
		w.writeNum(&w.defs, -alphaOutsetRad)
		w.defs.WriteString(`" result="aoErode"/><feComposite in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`" in2="aoErode" operator="in" result="dagAo"/>`)
		curIn = "dagAo"
	} else if alphaOutsetRad > 1e-4 {
		w.defs.WriteString(`<feMorphology in="SourceAlpha" operator="dilate" radius="`)
		w.writeNum(&w.defs, alphaOutsetRad)
		w.defs.WriteString(`" result="aoDil"/><feFlood flood-color="#ffffff" flood-opacity="1" result="aoCol"/><feComposite in="aoCol" in2="aoDil" operator="in" result="aoBg"/><feMerge result="dagAo"><feMergeNode in="aoBg"/><feMergeNode in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`"/></feMerge>`)
		curIn = "dagAo"
	}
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
		rad := sh.Direction * math.Pi / 180.0
		dx := sh.Distance * math.Cos(rad)
		dy := sh.Distance * math.Sin(rad)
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
		rad := is.Direction * math.Pi / 180.0
		dx := is.Distance * math.Cos(rad)
		dy := is.Distance * math.Sin(rad)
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

// writePerspectiveShadowRaster 将非仿射单应透视外阴影离屏光栅化并作为透明PNG图像嵌入SVG以避免2D仿射截断畸变
// 入参: sh 外阴影效果参数, shMat 非仿射透视单应矩阵, worldBounds 世界空间本体包围盒, strokePad 描边基础边距, bodyElems 无特效本体场景元素切片
// 返回: bool 是否成功输出光栅透视阴影
func (w *svgSceneWriter) writePerspectiveShadowRaster(sh *SceneEffect, shMat gfxgo.Matrix, worldBounds gfxgo.Rect, strokePad float64, bodyElems []SceneElement) bool {
	if sh == nil || w.opts.OmitImages || len(bodyElems) == 0 || worldBounds.Empty() {
		return false
	}
	srcB := gfxgo.Rect{
		Min: gfxgo.Pt(worldBounds.Min.X-strokePad, worldBounds.Min.Y-strokePad),
		Max: gfxgo.Pt(worldBounds.Max.X+strokePad, worldBounds.Max.Y+strokePad),
	}
	projB := transformRectBounds(srcB, shMat)
	blurPad := math.Max(sh.Blur*2.5, 4.0) + strokePad + 2.0
	dstRect := gfxgo.Rect{
		Min: gfxgo.Pt(projB.Min.X-blurPad, projB.Min.Y-blurPad),
		Max: gfxgo.Pt(projB.Max.X+blurPad, projB.Max.Y+blurPad),
	}
	dw, dh := dstRect.Width(), dstRect.Height()
	if dstRect.Empty() || !isFiniteFloat(dw) || !isFiniteFloat(dh) || dw <= 1e-4 || dh <= 1e-4 {
		return false
	}
	scale := 2.0
	if w.fallbackDPI > 0 && isFiniteFloat(w.fallbackDPI) {
		scale = w.fallbackDPI / 72.0
	}
	if !isFiniteFloat(scale) || scale <= 0 {
		scale = 1.0
	}
	clampedScale := false
	if limPx, hasLim := resolveRenderPixelLimit(w.opts.Limits, renderMaxDecodePixels); hasLim {
		maxPixels := float64(limPx)
		if area := (dw * scale) * (dh * scale); !isFiniteFloat(area) || area > maxPixels {
			if area <= 0 || !isFiniteFloat(area) {
				return false
			}
			scale *= math.Sqrt(maxPixels / area)
			clampedScale = true
		}
	}
	var pxWF, pxHF float64
	if clampedScale {
		pxWF = math.Floor(dw * scale)
		pxHF = math.Floor(dh * scale)
	} else {
		pxWF = math.Ceil(dw * scale)
		pxHF = math.Ceil(dh * scale)
	}
	if !isFiniteFloat(pxWF) || !isFiniteFloat(pxHF) || pxWF > math.MaxInt32 || pxHF > math.MaxInt32 {
		return false
	}
	pxW := max(1, int(pxWF))
	pxH := max(1, int(pxHF))
	if err := checkBitmapDecodeLimits(pxW, pxH, w.opts.Limits); err != nil {
		w.warn("svg", "fallbackRasterFailed", err.Error())
		return false
	}
	ic := w.imgCache
	if ic == nil {
		ic = newRenderImageCache()
	}
	rec := gfxgo.NewRecorder()
	rec.Save()
	rec.Concat(gfxgo.Translate(-dstRect.Min.X, -dstRect.Min.Y))
	rec.Concat(shMat)
	rec.PushLayer(gfxgo.LayerSpec{
		Isolated: true,
		Filter: gfxgo.DropShadowFilter{
			Radius:     math.Max(sh.Blur*scale*0.5, 0),
			Color:      sh.Color,
			ShadowOnly: true,
		},
	})
	rc := &renderContext{
		ctx:            w.ctx,
		fonts:          w.fonts,
		imgCache:       ic,
		gfr:            w.gfr,
		limits:         w.opts.Limits,
		warning:        w.warning,
		scale:          scale,
		ctm:            gfxgo.Identity(),
		viewport:       w.viewport,
		hasViewport:    w.hasViewport,
		maxDepth:       w.effectiveMaxDepth(),
		maxEffectDepth: w.effectiveMaxEffectDepth(),
		disableEffects: true,
	}
	if err := recordSceneElements(rec, bodyElems, rc); err != nil {
		if isContextCancelErr(err, w.ctx) && w.ctxErr == nil {
			w.ctxErr = contextCancelErr(err, w.ctx)
		} else if !isContextCancelErr(err, w.ctx) {
			w.warn("svg", "fallbackRasterFailed", err.Error())
		}
		return false
	}
	rec.PopLayer()
	rec.Restore()
	bg := gfxgo.Transparent
	renderOpts := gfxgo.RenderOptions{
		Transform:  gfxgo.Scale(float64(pxW)/dw, float64(pxH)/dh),
		Background: &bg,
	}
	if w.opts.Limits != nil {
		renderOpts.Limits = *w.opts.Limits
	}
	rgba, rerr := gfxgo.RenderImage(w.ctx, rec.Finish(), pxW, pxH, renderOpts)
	if rerr != nil {
		if isContextCancelErr(rerr, w.ctx) && w.ctxErr == nil {
			w.ctxErr = contextCancelErr(rerr, w.ctx)
		} else if !isContextCancelErr(rerr, w.ctx) {
			w.warn("svg", "fallbackRasterFailed", rerr.Error())
		}
		return false
	}
	if rgba == nil {
		return false
	}
	mark := w.body.Len()
	w.body.WriteString(`<image x="`)
	w.writeNum(&w.body, dstRect.Min.X)
	w.body.WriteString(`" y="`)
	w.writeNum(&w.body, dstRect.Min.Y)
	w.body.WriteString(`" width="`)
	w.writeNum(&w.body, dw)
	w.body.WriteString(`" height="`)
	w.writeNum(&w.body, dh)
	w.body.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
	if err := w.writePNGDataBase64(&w.body, rgba); err != nil {
		w.body.Truncate(mark)
		if isContextCancelErr(err, w.ctx) && w.ctxErr == nil {
			w.ctxErr = contextCancelErr(err, w.ctx)
		}
		return false
	}
	w.body.WriteString(`"/>`)
	return true
}

// writeWithSVGEffects 为带Reflection倒影或缩放/透视OuterShadow的对象在defs定义可复用本体并按阴影、渐变遮罩倒影、本体的视觉顺序导出
// 入参: eff 视觉效果集合, localMat 对象局部变换矩阵, worldBounds 世界空间包围盒, strokePad 描边基础边距, bodyElems 无特效本体场景元素切片, emitBody 输出本体SVG标记的闭包
func (w *svgSceneWriter) writeWithSVGEffects(eff *SceneEffects, localMat gfxgo.Matrix, worldBounds gfxgo.Rect, strokePad float64, bodyElems []SceneElement, emitBody func()) {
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
	worldShadow := eff.OuterShadow != nil && (hasOuterShadowGeomTransform(eff.OuterShadow) || svgMatrixHasLinearTransform(localMat))
	if worldShadow {
		sh := eff.OuterShadow
		shMat, _ := computeShadowTransformMatrix(sh, worldBounds, localMat, matrixScale(localMat))
		if !shMat.IsAffine() {
			if !w.writePerspectiveShadowRaster(sh, shMat, worldBounds, strokePad, bodyElems) {
				projB := transformRectBounds(worldBounds, shMat)
				approxMat := gfxgo.Identity()
				if !worldBounds.Empty() && !projB.Empty() && worldBounds.Width() > 1e-4 && worldBounds.Height() > 1e-4 {
					sx := projB.Width() / worldBounds.Width()
					sy := projB.Height() / worldBounds.Height()
					if isFiniteFloat(sx) && isFiniteFloat(sy) && sx > 0 && sy > 0 {
						approxMat = gfxgo.Translate(projB.Min.X, projB.Min.Y).Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-worldBounds.Min.X, -worldBounds.Min.Y))
					}
				}
				shFID := w.addOuterShadowOnlyFilterDef(sh, worldBounds, strokePad)
				w.body.WriteString(`<use href="#`)
				w.body.WriteString(objID)
				w.body.WriteByte('"')
				w.writeMatrixAttr(&w.body, approxMat)
				if shFID != "" {
					w.body.WriteString(` filter="url(#`)
					w.body.WriteString(shFID)
					w.body.WriteString(`)"`)
				}
				w.body.WriteString(`/>`)
			}
		} else {
			shFID := w.addOuterShadowOnlyFilterDef(sh, worldBounds, strokePad)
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
	}
	if rf := eff.Reflection; rf != nil && !worldBounds.Empty() {
		distScale := matrixScale(localMat)
		reflMat, reflBounds := computeReflectionTransformMatrix(rf, worldBounds, localMat, distScale)
		if !reflBounds.Empty() {
			p0, p1, stPos, endPos := computeReflectionGradientLine(reflBounds, rf, localMat)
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
				rPad := rf.Blur*3.0 + 8.0
				w.defs.WriteString(`<filter id="`)
				w.defs.WriteString(rblID)
				w.defs.WriteString(`" filterUnits="userSpaceOnUse" x="`)
				w.writeNum(&w.defs, reflBounds.Min.X-rPad)
				w.defs.WriteString(`" y="`)
				w.writeNum(&w.defs, reflBounds.Min.Y-rPad)
				w.defs.WriteString(`" width="`)
				w.writeNum(&w.defs, reflBounds.Width()+rPad*2)
				w.defs.WriteString(`" height="`)
				w.writeNum(&w.defs, reflBounds.Height()+rPad*2)
				w.defs.WriteString(`"><feGaussianBlur in="SourceGraphic" stdDeviation="`)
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
	remEff := stripOuterShadowAndReflection(eff, worldShadow)
	if remEff != nil && remEff.InnerShadow != nil && remEff.InnerShadow.RotateWithShape != nil && *remEff.InnerShadow.RotateWithShape && !localMat.IsZero() && !localMat.IsIdentity() {
		ox, oy := computeInnerShadowOffset(remEff.InnerShadow, localMat, 1.0)
		if math.Hypot(ox, oy) > 1e-6 {
			isCopy := *remEff.InnerShadow
			isCopy.Direction = math.Atan2(oy, ox) * 180.0 / math.Pi
			remEff.InnerShadow = &isCopy
		}
	}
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
}

// wrapSVGGradientTilePattern 将内部SVG渐变包装为支持2D TileRect平铺与X/Y正交镜像的纯矢量pattern定义
// 入参: innerID 内部渐变定义ID, tx 瓦片起点X, ty 瓦片起点Y, tw 单瓦片宽, th 单瓦片高, mirrorX 是否沿X轴镜像, mirrorY 是否沿Y轴镜像, patTransform 可选外层仿射变换矩阵
// 返回: string SVG图案引用url(#id)
func (w *svgSceneWriter) wrapSVGGradientTilePattern(innerID string, tx, ty, tw, th float64, mirrorX, mirrorY bool, patTransform *gfxgo.Matrix) string {
	patW := tw
	if mirrorX {
		patW = tw * 2.0
	}
	patH := th
	if mirrorY {
		patH = th * 2.0
	}
	pid := w.allocID("p")
	w.defs.WriteString(`<pattern id="`)
	w.defs.WriteString(pid)
	w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
	w.writeNum(&w.defs, tx)
	w.defs.WriteString(`" y="`)
	w.writeNum(&w.defs, ty)
	w.defs.WriteString(`" width="`)
	w.writeNum(&w.defs, patW)
	w.defs.WriteString(`" height="`)
	w.writeNum(&w.defs, patH)
	w.defs.WriteByte('"')
	if patTransform != nil {
		w.writeNamedMatrixAttr(&w.defs, "patternTransform", *patTransform)
	}
	w.defs.WriteByte('>')
	emitTile := func(txOff, tyOff, sx, sy float64) {
		if sx != 1 || sy != 1 || txOff != 0 || tyOff != 0 {
			w.defs.WriteString(`<g transform="translate(`)
			w.writeNum(&w.defs, txOff)
			w.defs.WriteByte(' ')
			w.writeNum(&w.defs, tyOff)
			w.defs.WriteString(`) scale(`)
			w.writeNum(&w.defs, sx)
			w.defs.WriteByte(' ')
			w.writeNum(&w.defs, sy)
			w.defs.WriteString(`)">`)
		}
		w.defs.WriteString(`<rect width="`)
		w.writeNum(&w.defs, tw)
		w.defs.WriteString(`" height="`)
		w.writeNum(&w.defs, th)
		w.defs.WriteString(`" fill="url(#`)
		w.defs.WriteString(innerID)
		w.defs.WriteString(`)"/>`)
		if sx != 1 || sy != 1 || txOff != 0 || tyOff != 0 {
			w.defs.WriteString(`</g>`)
		}
	}
	emitTile(0, 0, 1, 1)
	if mirrorX {
		emitTile(patW, 0, -1, 1)
	}
	if mirrorY {
		emitTile(0, patH, 1, -1)
	}
	if mirrorX && mirrorY {
		emitTile(patW, patH, -1, -1)
	}
	w.defs.WriteString(`</pattern>`)
	return "url(#" + pid + ")"
}

// resolveSVGPaintForPath 携带可选目标矢量轮廓路径将ScenePaint（完整支持Homography、TileRect与GradientFlip）转换为SVG颜色或url(#id)引用
// 入参: p 场景画刷配置, shapePath 可选目标矢量轮廓路径
// 返回: string SVG fill/stroke属性值, float64 关联不透明度[0,1]
func (w *svgSceneWriter) resolveSVGPaintForPath(p ScenePaint, shapePath *gfxgo.Path) (string, float64) {
	origP := p
	var affineMat *gfxgo.Matrix
	hasHomography := p.Homography != nil && !p.Homography.IsZero() && !p.Homography.IsIdentity()
	computeFallbackBounds := func() gfxgo.Rect {
		if hasHomography {
			if shapePath != nil && !shapePath.Empty() {
				return shapePath.Bounds()
			}
			if !p.Bounds.Empty() {
				return transformRectBounds(p.Bounds, *p.Homography)
			}
			if p.Kind == ScenePaintLinear {
				p0 := p.Homography.TransformPoint(p.Start)
				p1 := p.Homography.TransformPoint(p.End)
				return normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
			}
		}
		if !p.Bounds.Empty() {
			return p.Bounds
		}
		if shapePath != nil && !shapePath.Empty() {
			return shapePath.Bounds()
		}
		if p.Kind == ScenePaintLinear {
			return normalizeRectBounds(p.Start.X, p.Start.Y, p.End.X, p.End.Y)
		}
		return gfxgo.RectXYWH(0, 0, 100, 100)
	}
	if hasHomography && p.Kind != ScenePaintNone && p.Kind != ScenePaintSolid {
		hMat := *p.Homography
		if !hMat.IsAffine() {
			if !w.opts.OmitImages {
				if ref, ok := w.rasterizePaintFallbackPatternForPath(origP, shapePath, computeFallbackBounds(), true); ok {
					return ref, 1
				}
			}
			p.Homography = nil
			p.Start = hMat.TransformPoint(p.Start)
			p.End = hMat.TransformPoint(p.End)
			if !p.Bounds.Empty() {
				p.Bounds = transformRectBounds(p.Bounds, hMat)
			}
			if !p.TileRect.Empty() {
				p.TileRect = transformRectBounds(p.TileRect, hMat)
			}
		} else {
			affineMat = &hMat
			p.Homography = nil
		}
	}
	flipMode := strings.ToLower(strings.TrimSpace(p.GradientFlip))
	mirrorX := flipMode == "x" || flipMode == "xy"
	mirrorY := flipMode == "y" || flipMode == "xy"
	hasTile := !p.TileRect.Empty() && p.TileRect.Width() > 1e-6 && p.TileRect.Height() > 1e-6
	resolveTileBox := func(fallbackRect gfxgo.Rect) (float64, float64, float64, float64, float64, float64, bool) {
		if hasTile {
			return p.TileRect.Min.X, p.TileRect.Min.Y, p.TileRect.Width(), p.TileRect.Height(), 1.0, 1.0, true
		}
		b := p.Bounds
		if b.Empty() && shapePath != nil && !shapePath.Empty() {
			b = shapePath.Bounds()
		}
		if b.Empty() {
			b = fallbackRect
		}
		if b.Width() <= 1e-6 || b.Height() <= 1e-6 {
			return 0, 0, 0, 0, 1, 1, false
		}
		tw, th := b.Width(), b.Height()
		sxScale, syScale := 1.0, 1.0
		if mirrorX {
			tw *= 0.5
			sxScale = 0.5
		}
		if mirrorY {
			th *= 0.5
			syScale = 0.5
		}
		if tw <= 1e-6 || th <= 1e-6 {
			return 0, 0, 0, 0, 1, 1, false
		}
		return b.Min.X, b.Min.Y, tw, th, sxScale, syScale, true
	}
	switch p.Kind {
	case ScenePaintSolid:
		return svgHexColor(p.Color), float64(p.Color.A)
	case ScenePaintLinear:
		if len(p.Stops) == 0 {
			return "none", 0
		}
		if hasTile || mirrorX || mirrorY {
			fb := normalizeRectBounds(p.Start.X, p.Start.Y, p.End.X, p.End.Y)
			if tx, ty, tw, th, sxScale, syScale, ok := resolveTileBox(fb); ok {
				id := w.allocID("g")
				gMat := gfxgo.Scale(sxScale, syScale).Mul(gfxgo.Translate(-tx, -ty))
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
				w.writeNamedMatrixAttr(&w.defs, "gradientTransform", gMat)
				w.defs.WriteByte('>')
				for _, s := range p.Stops {
					w.writeGradientStop(s)
				}
				w.defs.WriteString(`</linearGradient>`)
				return w.wrapSVGGradientTilePattern(id, tx, ty, tw, th, mirrorX, mirrorY, affineMat), 1
			}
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
		if affineMat != nil {
			w.writeNamedMatrixAttr(&w.defs, "gradientTransform", *affineMat)
		}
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
		radBounds := p.Bounds
		if radBounds.Empty() && shapePath != nil && !shapePath.Empty() {
			radBounds = shapePath.Bounds()
		}
		if (strings.EqualFold(p.PathType, "circle") || p.PathType == "") && !radBounds.Empty() && !w.opts.OmitImages {
			bw, bh := radBounds.Width(), radBounds.Height()
			nonSquare := bw > 1e-4 && bh > 1e-4 && math.Abs(bw-bh) > 1e-3*math.Max(bw, bh)
			ft := p.FillToRect
			hasInnerRect := (ft[0] != 0 || ft[1] != 0 || ft[2] != 0 || ft[3] != 0) && (math.Abs(1.0-ft[0]-ft[2]) > 1e-4 || math.Abs(1.0-ft[1]-ft[3]) > 1e-4)
			if (nonSquare || hasInnerRect) && (w.fallbackDPI > 0 || hasTile || mirrorX || mirrorY || affineMat != nil) {
				if ref, ok := w.rasterizePaintFallbackPatternForPath(origP, shapePath, computeFallbackBounds(), true); ok {
					return ref, 1
				}
			}
		}
		r := p.Radius
		if r <= 0 {
			r = 1
		}
		if hasTile || mirrorX || mirrorY {
			fb := gfxgo.RectXYWH(p.End.X-r, p.End.Y-r, r*2, r*2)
			if tx, ty, tw, th, sxScale, syScale, ok := resolveTileBox(fb); ok {
				id := w.allocID("g")
				gMat := gfxgo.Scale(sxScale, syScale).Mul(gfxgo.Translate(-tx, -ty))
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
				w.writeNamedMatrixAttr(&w.defs, "gradientTransform", gMat)
				w.defs.WriteByte('>')
				for _, s := range p.Stops {
					w.writeGradientStop(s)
				}
				w.defs.WriteString(`</radialGradient>`)
				return w.wrapSVGGradientTilePattern(id, tx, ty, tw, th, mirrorX, mirrorY, affineMat), 1
			}
		}
		id := w.allocID("g")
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
		if affineMat != nil {
			w.writeNamedMatrixAttr(&w.defs, "gradientTransform", *affineMat)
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
		if !w.opts.OmitImages {
			if ref, ok := w.rasterizePaintFallbackPatternForPath(origP, shapePath, computeFallbackBounds(), true); ok {
				return ref, 1
			}
		}
		id := w.allocID("g")
		r := 10.0
		if !p.Bounds.Empty() {
			r = math.Max(p.Bounds.Width(), p.Bounds.Height()) * 0.5
		} else if shapePath != nil && !shapePath.Empty() {
			sb := shapePath.Bounds()
			if !sb.Empty() {
				r = math.Max(sb.Width(), sb.Height()) * 0.5
			}
		}
		if r <= 1e-6 {
			r = 10.0
		}
		x1 := p.Start.X + math.Cos(p.StartAngle)*r
		y1 := p.Start.Y + math.Sin(p.StartAngle)*r
		x2 := p.Start.X + math.Cos(p.EndAngle)*r
		y2 := p.Start.Y + math.Sin(p.EndAngle)*r
		if math.Hypot(x2-x1, y2-y1) <= 1e-4*r {
			endAng := p.StartAngle + math.Pi
			x2 = p.Start.X + math.Cos(endAng)*r
			y2 = p.Start.Y + math.Sin(endAng)*r
		}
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
		if affineMat != nil {
			w.writeNamedMatrixAttr(&w.defs, "gradientTransform", *affineMat)
		}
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
		if !w.opts.OmitImages && (w.fallbackDPI > 0 || hasTile || mirrorX || mirrorY || affineMat != nil) {
			if ref, ok := w.rasterizePaintFallbackPatternForPath(origP, shapePath, computeFallbackBounds(), hasTile || mirrorX || mirrorY || affineMat != nil); ok {
				return ref, 1
			}
		}
		b := p.Bounds
		if b.Empty() && shapePath != nil && !shapePath.Empty() {
			b = shapePath.Bounds()
		}
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, 100, 100)
		}
		tile := b
		if hasTile {
			tile = p.TileRect
		}
		fx := 0.5 * (p.FillToRect[0] + (1.0 - p.FillToRect[2]))
		fy := 0.5 * (p.FillToRect[1] + (1.0 - p.FillToRect[3]))
		if p.FillToRect == [4]float64{} {
			fx, fy = 0.5, 0.5
		}
		cx := tile.Min.X + tile.Width()*clamp01(fx)
		cy := tile.Min.Y + tile.Height()*clamp01(fy)
		center := gfxgo.Pt(cx, cy)
		r := math.Max(
			math.Max(center.Dist(tile.Min), center.Dist(tile.Max)),
			math.Max(center.Dist(gfxgo.Pt(tile.Max.X, tile.Min.Y)), center.Dist(gfxgo.Pt(tile.Min.X, tile.Max.Y))),
		)
		if r <= 1e-6 {
			r = 1
		}
		if hasTile || mirrorX || mirrorY {
			if tx, ty, tw, th, sxScale, syScale, ok := resolveTileBox(b); ok {
				id := w.allocID("g")
				gMat := gfxgo.Scale(sxScale, syScale).Mul(gfxgo.Translate(-tx, -ty))
				w.defs.WriteString(`<radialGradient id="`)
				w.defs.WriteString(id)
				w.defs.WriteString(`" gradientUnits="userSpaceOnUse" cx="`)
				w.writeNum(&w.defs, cx)
				w.defs.WriteString(`" cy="`)
				w.writeNum(&w.defs, cy)
				w.defs.WriteString(`" r="`)
				w.writeNum(&w.defs, r)
				w.defs.WriteByte('"')
				w.writeNamedMatrixAttr(&w.defs, "gradientTransform", gMat)
				w.defs.WriteByte('>')
				for _, s := range p.Stops {
					w.writeGradientStop(s)
				}
				w.defs.WriteString(`</radialGradient>`)
				return w.wrapSVGGradientTilePattern(id, tx, ty, tw, th, mirrorX, mirrorY, affineMat), 1
			}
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
		w.defs.WriteByte('"')
		if affineMat != nil {
			w.writeNamedMatrixAttr(&w.defs, "gradientTransform", *affineMat)
		}
		w.defs.WriteString(svgSpreadMethodAttr(p.Spread))
		w.defs.WriteByte('>')
		for _, s := range p.Stops {
			w.writeGradientStop(s)
		}
		w.defs.WriteString(`</radialGradient>`)
		return "url(#" + id + ")", 1
	case ScenePaintPattern:
		bits, ok := PatternBits(p.Pattern)
		if !ok {
			bits = dmlPatternBits["pct50"]
		}
		id := w.allocID("p")
		w.defs.WriteString(`<pattern id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" patternUnits="userSpaceOnUse" width="6" height="6" viewBox="0 0 8 8"`)
		if affineMat != nil {
			w.writeNamedMatrixAttr(&w.defs, "patternTransform", *affineMat)
		}
		w.defs.WriteByte('>')
		if p.BackgroundColor.A > 1e-4 {
			w.defs.WriteString(`<rect width="8" height="8" fill="`)
			w.writeHexColor(&w.defs, p.BackgroundColor)
			w.defs.WriteByte('"')
			if p.BackgroundColor.A < 1-1e-4 {
				w.defs.WriteString(` fill-opacity="`)
				w.writeNum(&w.defs, float64(p.BackgroundColor.A))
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
		if len(p.ImageData) == 0 {
			return "none", 0
		}
		b := p.Bounds
		if b.Empty() && shapePath != nil && !shapePath.Empty() {
			b = shapePath.Bounds()
		}
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, 64, 64)
		}
		fmtLow := detectSceneImageFormatWithLimits(p.ImageData, p.ImageFormat, w.opts.Limits)
		if isMetafileFormat(fmtLow) && !p.Tile && !hasPixelImageEffects(p.ImageEffects) {
			if maxD := w.effectiveMaxDepth(); maxD < 0 || w.recursionDepth < maxD {
				drawRect, _ := computeImageCropRect(b, p.Crop)
				if elems, ok := parseMetafileToSceneElementsWithLimits(p.ImageData, drawRect.Width(), drawRect.Height(), w.fonts, w.opts.Limits, w.warning); ok && len(elems) > 0 {
					savedBody := w.body
					w.body = bytes.Buffer{}
					w.recursionDepth++
					err := w.writeElements(w.ctx, elems)
					w.recursionDepth--
					inner := append([]byte(nil), w.body.Bytes()...)
					w.body = savedBody
					if err != nil {
						if w.ctxErr == nil {
							w.ctxErr = err
						}
						return "none", 0
					}
					if len(inner) > 0 {
						id := w.allocID("p")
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
						w.defs.WriteByte('"')
						if affineMat != nil {
							w.writeNamedMatrixAttr(&w.defs, "patternTransform", *affineMat)
						}
						w.defs.WriteByte('>')
						dx := drawRect.Min.X - b.Min.X
						dy := drawRect.Min.Y - b.Min.Y
						if math.Abs(dx) > 1e-6 || math.Abs(dy) > 1e-6 {
							w.defs.WriteString(`<g`)
							w.writeMatrixAttr(&w.defs, gfxgo.Translate(dx, dy))
							w.defs.WriteByte('>')
							w.defs.Write(inner)
							w.defs.WriteString(`</g>`)
						} else {
							w.defs.Write(inner)
						}
						w.defs.WriteString(`</pattern>`)
						return "url(#" + id + ")", 1
					}
				} else {
					w.warn("svg", "metafileDecodeFailed", "failed to decode embedded metafile")
					return "none", 0
				}
			}
		}
		if w.opts.OmitImages {
			return "none", 0
		}
		if p.Tile {
			tileRef := b
			hasNatPx := false
			natPxW, natPxH := 0, 0
			if fmtLow == "svg" {
				ic := w.imgCache
				if ic == nil {
					ic = newRenderImageCache()
					w.imgCache = ic
				}
				if cached, cerr := ic.loadSVG(w.ctx, p.ImageData, w.fonts, w.opts.Limits); cerr == nil && cached != nil && cached.scene != nil {
					sw, sh := cached.w, cached.h
					if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
						sb := cached.scene.Bounds()
						sw, sh = sb.Width(), sb.Height()
					}
					if isFiniteFloat(sw) && sw > 0 && isFiniteFloat(sh) && sh > 0 {
						natPxW = max(1, int(math.Round(sw)))
						natPxH = max(1, int(math.Round(sh)))
						hasNatPx = true
						_, _, stw, sth, _, _ := computeTilePatternBox(b, natPxW, natPxH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
						tileRef = gfxgo.RectXYWH(0, 0, stw, sth)
					}
				} else if cerr != nil {
					if isContextCancelErr(cerr, w.ctx) {
						if w.ctxErr == nil {
							w.ctxErr = contextCancelErr(cerr, w.ctx)
						}
						return "none", 0
					}
					if errors.Is(cerr, ErrLimitExceeded) || errors.Is(cerr, gfxgo.ErrLimit) {
						w.warn("svg", "imageDecodeFailed", cerr.Error())
						return "none", 0
					}
				}
			} else if isMetafileFormat(fmtLow) {
				if nw, nh, ok := metafileNaturalSizePt(p.ImageData); ok {
					natPxW = max(1, int(math.Round(nw*96.0/72.0)))
					natPxH = max(1, int(math.Round(nh*96.0/72.0)))
					hasNatPx = true
					_, _, stw, sth, _, _ := computeTilePatternBox(b, natPxW, natPxH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
					tileRef = gfxgo.RectXYWH(0, 0, stw, sth)
				}
			}
			if rgbaTile := w.decodeImageToRGBA(p.ImageData, fmtLow, tileRef, p.ImageEffects); rgbaTile != nil {
				origW, origH := rgbaTile.Bounds().Dx(), rgbaTile.Bounds().Dy()
				if hasNatPx {
					origW, origH = natPxW, natPxH
				}
				ox, oy, singleTW, singleTH, _, _ := computeTilePatternBox(b, origW, origH, p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
				tw, th := singleTW, singleTH
				if p.TileFlip == "x" || p.TileFlip == "y" || p.TileFlip == "xy" {
					if flipped, ferr := buildFlippedTileRGBAWithLimits(rgbaTile, p.TileFlip, w.opts.Limits); ferr == nil && flipped != nil {
						rgbaTile = flipped
						if p.TileFlip == "x" || p.TileFlip == "xy" {
							tw = singleTW * 2
						}
						if p.TileFlip == "y" || p.TileFlip == "xy" {
							th = singleTH * 2
						}
					}
				}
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
				w.defs.WriteByte('"')
				if affineMat != nil {
					w.writeNamedMatrixAttr(&w.defs, "patternTransform", *affineMat)
				}
				w.defs.WriteString(`><image width="`)
				w.writeNum(&w.defs, tw)
				w.defs.WriteString(`" height="`)
				w.writeNum(&w.defs, th)
				w.defs.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
				if err := w.writePNGDataBase64(&w.defs, rgbaTile); err != nil {
					w.defs.Truncate(mark)
					if isContextCancelErr(err, w.ctx) && w.ctxErr == nil {
						w.ctxErr = contextCancelErr(err, w.ctx)
					}
					return "none", 0
				}
				w.defs.WriteString(`"/></pattern>`)
				return "url(#" + id + ")", 1
			}
		}
		drawRect, _ := computeImageCropRect(b, p.Crop)
		rawBytes, rgbaImg, mime := w.prepareImagePayload(p.ImageData, fmtLow, drawRect, p.ImageEffects)
		if mime == "" {
			return "none", 0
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
		w.defs.WriteByte('"')
		if affineMat != nil {
			w.writeNamedMatrixAttr(&w.defs, "patternTransform", *affineMat)
		}
		w.defs.WriteString(`><image x="`)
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
				if isContextCancelErr(err, w.ctx) && w.ctxErr == nil {
					w.ctxErr = contextCancelErr(err, w.ctx)
				}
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

// rasterizePaintFallbackPatternForPath 携带可选矢量轮廓与目标包围盒将非原生SVG画刷光栅化为内嵌PNG图案定义
// 入参: p 待回退光栅化的场景画刷, shapePath 可选矢量轮廓路径, targetBounds 目标逻辑包围盒, allowDefaultDPI 未设置FallbackDPI时是否允许采用默认DPI
// 返回: string SVG图案引用url(#id), bool 是否成功光栅化并注册
func (w *svgSceneWriter) rasterizePaintFallbackPatternForPath(p ScenePaint, shapePath *gfxgo.Path, targetBounds gfxgo.Rect, allowDefaultDPI bool) (string, bool) {
	isFiniteRect := func(r gfxgo.Rect) bool {
		return !math.IsNaN(r.Min.X) && !math.IsInf(r.Min.X, 0) &&
			!math.IsNaN(r.Min.Y) && !math.IsInf(r.Min.Y, 0) &&
			!math.IsNaN(r.Max.X) && !math.IsInf(r.Max.X, 0) &&
			!math.IsNaN(r.Max.Y) && !math.IsInf(r.Max.Y, 0)
	}
	if !isFiniteRect(targetBounds) {
		return "", false
	}
	b := targetBounds
	if b.Empty() {
		if !isFiniteRect(p.Bounds) {
			return "", false
		}
		b = p.Bounds
	}
	if b.Empty() && shapePath != nil && !shapePath.Empty() {
		sb := shapePath.Bounds()
		if !isFiniteRect(sb) {
			return "", false
		}
		b = sb
	}
	if b.Empty() || b.Width() <= 1e-6 || b.Height() <= 1e-6 {
		b = gfxgo.RectXYWH(0, 0, 100, 100)
	}
	wPt, hPt := b.Width(), b.Height()
	if !isFiniteRect(b) || math.IsNaN(wPt) || math.IsInf(wPt, 0) || math.IsNaN(hPt) || math.IsInf(hPt, 0) || wPt <= 1e-6 || hPt <= 1e-6 {
		return "", false
	}
	scale := 0.0
	maxDimLimit := svgFallbackDefaultMaxDim
	if w.fallbackDPI > 0 && !math.IsNaN(w.fallbackDPI) && !math.IsInf(w.fallbackDPI, 0) {
		scale = w.fallbackDPI / 72.0
		maxDimLimit = svgFallbackMaxDim
	} else {
		if !allowDefaultDPI {
			return "", false
		}
		scale = 2.0
	}
	limPx, hasLim := resolveRenderPixelLimit(w.opts.Limits, svgFallbackMaxPixels)
	isDefaultLim := w.opts.Limits == nil || (w.opts.Limits.MaxPixels == 0 && w.opts.Limits.MaxMemoryBytes == 0)
	clamped := false
	if hasLim {
		if isDefaultLim {
			maxSide := math.Max(wPt, hPt)
			if maxSide*scale > maxDimLimit {
				scale = maxDimLimit / maxSide
				clamped = true
			}
		}
		maxPixels := float64(limPx)
		if areaPx := (wPt * scale) * (hPt * scale); math.IsNaN(areaPx) || math.IsInf(areaPx, 0) || areaPx > maxPixels {
			if areaPx <= 0 || math.IsNaN(areaPx) || math.IsInf(areaPx, 0) {
				return "", false
			}
			scale *= math.Sqrt(maxPixels / areaPx)
			clamped = true
		}
	}
	if math.IsNaN(scale) || math.IsInf(scale, 0) || scale <= 0 {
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
	pxWF := math.Ceil(wPt * scale)
	pxHF := math.Ceil(hPt * scale)
	if math.IsNaN(pxWF) || math.IsInf(pxWF, 0) || math.IsNaN(pxHF) || math.IsInf(pxHF, 0) || pxWF <= 0 || pxHF <= 0 || pxWF > math.MaxInt32 || pxHF > math.MaxInt32 {
		return "", false
	}
	pxW := max(1, int(pxWF))
	pxH := max(1, int(pxHF))
	if hasLim {
		if isDefaultLim {
			maxDimInt := int(maxDimLimit)
			if pxW > maxDimInt {
				pxW = maxDimInt
				clamped = true
			}
			if pxH > maxDimInt {
				pxH = maxDimInt
				clamped = true
			}
		}
		if uint64(pxW)*uint64(pxH) > limPx {
			fit := math.Sqrt(float64(limPx) / float64(uint64(pxW)*uint64(pxH)))
			pxW = max(1, int(math.Floor(float64(pxW)*fit)))
			pxH = max(1, int(math.Floor(float64(pxH)*fit)))
			clamped = true
		}
	}
	if clamped {
		w.warn("svg", "fallbackRasterClamped", fmt.Sprintf("svg fallback raster clamped to %dx%d", pxW, pxH))
	}
	var pb gfxgo.PathBuilder
	pb.AddRect(b)
	rec := gfxgo.NewRecorder()
	ic := w.imgCache
	if ic == nil {
		ic = newRenderImageCache()
		w.imgCache = ic
	}
	var paintErr error
	rec.Fill(pb.Build(), gfxgo.FillNonZero, scenePaintToGFXForPathCore(ctx, p, shapePath, ic, w.fonts, scale, w.opts.Limits, w.warning, &paintErr))
	if paintErr != nil {
		if isContextCancelErr(paintErr, ctx) && w.ctxErr == nil {
			w.ctxErr = contextCancelErr(paintErr, ctx)
		}
		return "", false
	}
	transform := gfxgo.Scale(float64(pxW)/b.Width(), float64(pxH)/b.Height()).Mul(gfxgo.Translate(-b.Min.X, -b.Min.Y))
	bg := gfxgo.Transparent
	renderOpts := gfxgo.RenderOptions{
		Transform:  transform,
		Background: &bg,
	}
	if w.opts.Limits != nil {
		renderOpts.Limits = *w.opts.Limits
	}
	rgba, err := gfxgo.RenderImage(ctx, rec.Finish(), pxW, pxH, renderOpts)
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

// decodeImageToRGBA 将位图或内嵌SVG解码为预乘RGBA像素图像并应用可选图像特效，响应外层上下文取消且不误记为解码失败
// 入参: data 图像原始编码字节, format 图像格式标识, bounds 目标逻辑包围盒, eff 可选图像特效配置
// 返回: *image.RGBA 解码并施加特效后的预乘RGBA图像，失败或取消返回nil
func (w *svgSceneWriter) decodeImageToRGBA(data []byte, format string, bounds gfxgo.Rect, eff *SceneImageEffects) *image.RGBA {
	if w.ctxErr != nil {
		return nil
	}
	if w.ctx != nil {
		if err := w.ctx.Err(); err != nil {
			w.ctxErr = err
			return nil
		}
	}
	det := svgDetectImageFormatWithLimits(data, w.opts.Limits)
	fmtLow := det
	if fmtLow == "" {
		fmtLow = strings.ToLower(strings.TrimSpace(format))
	}
	if fmtLow == "svg" {
		scale := 2.0
		if w.fallbackDPI > 0 && isFiniteFloat(w.fallbackDPI) {
			scale = w.fallbackDPI / 72.0
		}
		rgba, err := rasterizeSVGToRGBAWithLimits(w.ctx, data, bounds.Width(), bounds.Height(), scale, 0, w.fonts, w.opts.Limits)
		if err != nil || rgba == nil {
			if err != nil {
				if isContextCancelErr(err, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(err, w.ctx)
					}
				} else {
					w.lastDecodeWarned = true
					w.warn("svg", "imageDecodeFailed", err.Error())
				}
			} else {
				w.lastDecodeWarned = true
				w.warn("svg", "imageDecodeFailed", "failed to rasterize embedded SVG")
			}
			return nil
		}
		if hasPixelImageEffects(eff) {
			out, ferr := applyImageColorEffectsContext(w.ctx, rgba, eff)
			if ferr != nil {
				if isContextCancelErr(ferr, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(ferr, w.ctx)
					}
					return nil
				}
				return rgba
			}
			return out
		}
		return rgba
	}
	if isMetafileFormat(fmtLow) {
		scale := 2.0
		if w.fallbackDPI > 0 && isFiniteFloat(w.fallbackDPI) {
			scale = w.fallbackDPI / 72.0
		}
		ic := w.imgCache
		if ic == nil {
			ic = newRenderImageCache()
			w.imgCache = ic
		}
		rgba, err := rasterizeMetafileToRGBAWithLimits(w.ctx, data, bounds.Width(), bounds.Height(), scale, w.fonts, ic, w.opts.Limits, w.warning)
		if err != nil || rgba == nil {
			if err != nil {
				if isContextCancelErr(err, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(err, w.ctx)
					}
				} else {
					w.lastDecodeWarned = true
					w.warn("svg", "metafileDecodeFailed", err.Error())
				}
			} else {
				w.lastDecodeWarned = true
				w.warn("svg", "metafileDecodeFailed", "failed to rasterize embedded metafile")
			}
			return nil
		}
		if hasPixelImageEffects(eff) {
			out, ferr := applyImageColorEffectsContext(w.ctx, rgba, eff)
			if ferr != nil {
				if isContextCancelErr(ferr, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(ferr, w.ctx)
					}
					return nil
				}
				return rgba
			}
			return out
		}
		return rgba
	}
	if w.imgCache != nil {
		bm, err := w.imgCache.loadBitmapWithEffectsLimits(w.ctx, data, eff, w.opts.Limits)
		if err != nil || bm == nil {
			if err != nil {
				if isContextCancelErr(err, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(err, w.ctx)
					}
				} else {
					w.lastDecodeWarned = true
					w.warn("svg", "imageDecodeFailed", err.Error())
				}
			} else {
				w.lastDecodeWarned = true
				w.warn("svg", "imageDecodeFailed", "failed to decode image bitmap")
			}
			return nil
		}
		return bm.ensureRGBA()
	}
	bm, err := decodeBitmapDirectWithLimits(w.ctx, data, w.opts.Limits)
	if err != nil || bm == nil {
		if err != nil {
			if isContextCancelErr(err, w.ctx) {
				if w.ctxErr == nil {
					w.ctxErr = contextCancelErr(err, w.ctx)
				}
			} else {
				w.lastDecodeWarned = true
				w.warn("svg", "imageDecodeFailed", err.Error())
			}
		} else {
			w.lastDecodeWarned = true
			w.warn("svg", "imageDecodeFailed", "failed to decode image bitmap")
		}
		return nil
	}
	rgba := bm.ensureRGBA()
	if hasPixelImageEffects(eff) {
		out, ferr := applyImageColorEffectsContext(w.ctx, rgba, eff)
		if ferr != nil {
			if isContextCancelErr(ferr, w.ctx) {
				if w.ctxErr == nil {
					w.ctxErr = contextCancelErr(ferr, w.ctx)
				}
				return nil
			}
			return rgba
		}
		return out
	}
	return rgba
}

// prepareImagePayload 准备待流式嵌入SVG的原始编码字节或需流式PNG编码的RGBA图像及MIME类型（带特效SVG优先光栅合成再回退嵌入）
// 入参: data 图像原始编码字节, format 图像格式标识, bounds 目标逻辑包围盒, eff 可选图像色彩特效
// 返回: []byte 可直接base64输出的原始编码字节, *image.RGBA 需流式PNG编码的像素图像, string 对应的MIME类型（失败时返回空串）
func (w *svgSceneWriter) prepareImagePayload(data []byte, format string, bounds gfxgo.Rect, eff *SceneImageEffects) ([]byte, *image.RGBA, string) {
	if w.ctxErr != nil {
		return nil, nil, ""
	}
	if w.ctx != nil {
		if err := w.ctx.Err(); err != nil {
			w.ctxErr = err
			return nil, nil, ""
		}
	}
	det := svgDetectImageFormatWithLimits(data, w.opts.Limits)
	fmtLow := det
	if fmtLow == "" {
		fmtLow = strings.ToLower(strings.TrimSpace(format))
	}
	if hasPixelImageEffects(eff) {
		if rgba := w.decodeImageToRGBA(data, fmtLow, bounds, eff); rgba != nil {
			return nil, rgba, "image/png"
		}
		if w.ctxErr != nil || (w.ctx != nil && w.ctx.Err() != nil) {
			if w.ctxErr == nil {
				w.ctxErr = w.ctx.Err()
			}
			return nil, nil, ""
		}
		if det == "svg" {
			return data, nil, "image/svg+xml"
		}
		return nil, nil, ""
	}
	if det != "" {
		if mime := svgImageMIME(det); mime != "" {
			return data, nil, mime
		}
	} else if fmtLow == "svg" {
		return data, nil, "image/svg+xml"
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

// writePath 将单个ScenePath元素（含RotateWithShape=false、复合线型、起止箭头、倒影、旋转阴影、缩放滤镜与零宽直线滤镜）序列化为SVG path节点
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
	if svgNeedsWorldEffects(p.Effects, p.Matrix) {
		worldB := p.Path.Bounds()
		if !p.Matrix.IsZero() && !p.Matrix.IsIdentity() {
			worldB = p.Path.Transform(p.Matrix).Bounds()
		}
		cp := *p
		cp.Effects = nil
		w.writeWithSVGEffects(p.Effects, p.Matrix, worldB, strokePad, []SceneElement{{Kind: SceneElementPath, Path: &cp}}, func() {
			w.writePath(&cp)
		})
		return
	}
	strokePath := p.Path
	var arrows []sceneStrokeArrow
	if hasStroke {
		strokePath, arrows = resolveSceneStrokeArrowSpec(p.Path, p.Stroke)
	}
	emitArrows := func(strokeAttr string, strokeOp float64, withMat bool) {
		for _, ar := range arrows {
			w.body.WriteString(`<path d="`)
			w.writePathData(&w.body, ar.path)
			if ar.strokeOnly {
				w.body.WriteString(`" fill="none" stroke="`)
				w.body.WriteString(strokeAttr)
				w.body.WriteString(`" stroke-width="`)
				w.writeNum(&w.body, p.Stroke.Width)
				w.body.WriteString(`" stroke-linecap="round" stroke-linejoin="miter" stroke-miterlimit="8"`)
				if strokeOp < 1-1e-4 {
					w.body.WriteString(` stroke-opacity="`)
					w.writeNum(&w.body, strokeOp)
					w.body.WriteByte('"')
				}
			} else {
				w.body.WriteString(`" fill="`)
				w.body.WriteString(strokeAttr)
				w.body.WriteByte('"')
				if strokeOp < 1-1e-4 {
					w.body.WriteString(` fill-opacity="`)
					w.writeNum(&w.body, strokeOp)
					w.body.WriteByte('"')
				}
			}
			if withMat {
				w.writeMatrixAttr(&w.body, p.Matrix)
			}
			w.body.WriteString(`/>`)
		}
	}
	worldFill, worldPath, noRotFill := ScenePaint{}, gfxgo.Path{}, false
	if hasFill {
		worldFill, worldPath, noRotFill = paintNoRotateWithShape(p.Fill, p.Path, p.Matrix)
	}
	fid := ""
	if p.Effects != nil {
		filterBounds := p.Path.Bounds()
		if noRotFill {
			filterBounds = worldPath.Bounds()
		}
		fid = w.addEffectFilterDef(p.Effects, filterBounds, strokePad)
	}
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
		fillAttr, fillOp := w.resolveSVGPaintForPath(worldFill, &worldPath)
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
			strokeAttr, strokeOp := w.resolveSVGPaintForPath(p.Stroke.Paint, &p.Path)
			if !strokePath.Empty() {
				w.body.WriteString(`<path d="`)
				w.writePathData(&w.body, strokePath)
				w.body.WriteString(`" fill="none"`)
				w.writeSVGStrokeAttrs(p.Stroke, strokeAttr, strokeOp, p.Stroke.Width)
				w.writeMatrixAttr(&w.body, p.Matrix)
				w.body.WriteString(`/>`)
			}
			emitArrows(strokeAttr, strokeOp, true)
		}
		w.body.WriteString(`</g>`)
		return
	}
	if isCompound || len(arrows) > 0 {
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
			fillAttr, fillOp := w.resolveSVGPaintForPath(fp, &fpPath)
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
		strokeAttr, strokeOp := w.resolveSVGPaintForPath(p.Stroke.Paint, &p.Path)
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
		if isCompound {
			switch p.Stroke.Compound {
			case "dbl":
				emitStroke(offsetPathNormal(strokePath, -sw/3.0), sw/3.0)
				emitStroke(offsetPathNormal(strokePath, sw/3.0), sw/3.0)
			case "tri":
				emitStroke(offsetPathNormal(strokePath, -sw*0.42), sw*0.16)
				emitStroke(strokePath, sw*0.36)
				emitStroke(offsetPathNormal(strokePath, sw*0.42), sw*0.16)
			case "thickThin":
				emitStroke(offsetPathNormal(strokePath, -sw*0.225), sw*0.55)
				emitStroke(offsetPathNormal(strokePath, sw*0.39), sw*0.22)
			case "thinThick":
				emitStroke(offsetPathNormal(strokePath, -sw*0.39), sw*0.22)
				emitStroke(offsetPathNormal(strokePath, sw*0.225), sw*0.55)
			}
		} else {
			emitStroke(strokePath, sw)
		}
		emitArrows(strokeAttr, strokeOp, noRotFill)
		w.body.WriteString(`</g>`)
		return
	}
	fillAttr, fillOp := "none", 1.0
	if hasFill {
		fillAttr, fillOp = w.resolveSVGPaintForPath(p.Fill, &p.Path)
	}
	strokeAttr, strokeOp := "none", 1.0
	if hasStroke {
		strokeAttr, strokeOp = w.resolveSVGPaintForPath(p.Stroke.Paint, &p.Path)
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

// writeText 将单个SceneText元素（含渐变/图案字、描边字、彩色Emoji、多下划线、着重号、竖排、纵中横、字偶距精准定位与旋转阴影滤镜）序列化为SVG
// 入参: t 场景文本图元
func (w *svgSceneWriter) writeText(t *SceneText) {
	if t == nil {
		return
	}
	isVertRot := t.Vertical && !t.Kumimoji && isVerticalRotateMode(t.VerticalMode)
	effMat := t.Matrix
	if isVertRot {
		rm := verticalRotateMatrix(t)
		if effMat.IsZero() || effMat.IsIdentity() {
			effMat = rm
		} else {
			effMat = effMat.Mul(rm)
		}
	}
	var cachedBounds gfxgo.Rect
	hasCachedBounds := false
	getTextBounds := func() gfxgo.Rect {
		if !hasCachedBounds {
			if !t.Vertical && t.Width > 0 && t.Height > 0 && (t.CharScaleX <= 0 || math.Abs(t.CharScaleX-1.0) <= 1e-4) && t.CharSpacing == 0 {
				cachedBounds = gfxgo.RectXYWH(t.X, t.Y, t.Width, t.Height)
			} else {
				cachedBounds = estimateTextBounds(t, w.fonts)
			}
			hasCachedBounds = true
		}
		return cachedBounds
	}
	if t.Effects != nil && svgNeedsWorldEffects(t.Effects, effMat) {
		worldB := transformRectBounds(getTextBounds(), effMat)
		cp := *t
		cp.Effects = nil
		w.writeWithSVGEffects(t.Effects, effMat, worldB, 0, []SceneElement{{Kind: SceneElementText, Text: &cp}}, func() {
			w.writeText(&cp)
		})
		return
	}
	href := ""
	if !w.skipTextLinks && t.LinkURI != "" {
		href = sanitizeSVGLinkURI(t.LinkURI)
	}
	if href != "" {
		w.body.WriteString(`<a href="`)
		w.writeEscaped(&w.body, href)
		w.body.WriteByte('"')
		if w.htmlTargetBlank {
			lowHref := strings.ToLower(href)
			if strings.HasPrefix(lowHref, "http://") || strings.HasPrefix(lowHref, "https://") {
				w.body.WriteString(` target="_blank" rel="noopener noreferrer"`)
			}
		}
		w.body.WriteByte('>')
		w.emittedLinks = append(w.emittedLinks, svgEmittedLink{
			href:   href,
			bounds: transformRectBounds(getTextBounds(), effMat),
		})
	}
	fid := ""
	if t.Effects != nil {
		fid = w.addEffectFilterDef(t.Effects, getTextBounds(), 0)
	}
	hasMatrix := !effMat.IsZero() && !effMat.IsIdentity()
	needGroup := hasMatrix || fid != ""
	if needGroup {
		w.body.WriteString(`<g`)
		if fid != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(fid)
			w.body.WriteString(`)"`)
		}
		w.writeMatrixAttr(&w.body, effMat)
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
	if !isFiniteFloat(size) || size <= 0 {
		size = 11
	}
	isStackVert := t.Vertical && !t.Kumimoji && !isVertRot
	ascMetric := size * 0.85
	baseY := t.Baseline
	if baseY == 0 || (isStackVert && t.Y == 0 && t.Baseline > 0) {
		if w.fonts != nil {
			if asc, _, _ := w.fonts.lineMetricsWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size); asc > 0 {
				ascMetric = asc
			}
		}
		if baseY == 0 {
			baseY = t.Y + ascMetric
		}
	}
	hasColorGlyph := false
	for i := range t.Glyphs {
		if len(t.Glyphs[i].ColorLayers) > 0 || len(t.Glyphs[i].BitmapData) > 0 {
			hasColorGlyph = true
			break
		}
	}
	if !w.opts.TextAsPath && !hasColorGlyph {
		ppem := max(16, int(math.Round(size*2.0)))
		if w.fallbackDPI > 0 {
			ppem = max(16, int(math.Round(size*w.fallbackDPI/72.0)))
		}
		if len(t.Glyphs) > 0 {
			gfr := w.gfr
			for i := range t.Glyphs {
				g := &t.Glyphs[i]
				face := g.face
				gid := g.GID
				if face == nil || gid == 0 || len(g.VariationCoords) > 0 {
					if gfr == nil {
						gfr = &glyphFaceResolver{fonts: w.fonts, imgCache: w.imgCache}
						w.gfr = gfr
					}
					face, gid = resolveSceneGlyphFaceAndGIDFast(g, t, gfr)
				}
				if w.faceHasColorGlyph(face, gid, ppem) {
					hasColorGlyph = true
					break
				}
				if w.ctxErr != nil {
					break
				}
			}
		} else if t.Text != "" && w.fonts != nil && (w.faceHasColorTable(t) || svgTextMayContainColorEmoji(t.Text)) {
			needShapeCheck := false
			for _, r := range t.Text {
				if r == '\u200D' || isVariationSelectorRune(r) || isEmojiRegionalIndicator(r) {
					needShapeCheck = true
					break
				}
			}
			if needShapeCheck {
				pgs, _ := w.fonts.measureRunesWithOpenTypeOpts(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text, false, t.OpenType, t.Lang, false)
				for i := range pgs {
					pg := &pgs[i]
					if (pg.Color != nil && (len(pg.Color.ColorLayers) > 0 || len(pg.Color.BitmapData) > 0)) || w.faceHasColorGlyph(pg.Face, pg.GID, ppem) {
						hasColorGlyph = true
						break
					}
					if w.ctxErr != nil {
						break
					}
				}
			} else {
				for _, r := range t.Text {
					if rf, rgid := w.fonts.resolveGlyphWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, r); w.faceHasColorGlyph(rf, rgid, ppem) {
						hasColorGlyph = true
						break
					}
					if w.ctxErr != nil {
						break
					}
				}
			}
		}
	}
	textWorldMat := w.ctm
	if textWorldMat.IsZero() {
		textWorldMat = effMat
	} else if hasMatrix {
		textWorldMat = textWorldMat.Mul(effMat)
	}
	if w.opts.TextAsPath || hasColorGlyph || t.Emboss || t.Imprint || (t.Text == "" && len(t.Glyphs) > 0) {
		w.writeTextAsPathsWithMat(t, size, baseY, textWorldMat)
	} else if t.Text != "" && w.ctxErr == nil {
		useCustomFill := t.Fill != nil && t.Fill.Kind != ScenePaintNone
		fillAttr := ""
		fillOp := float64(t.Color.A)
		fillColor := t.Color
		var estPath gfxgo.Path
		hasEstPath := false
		getEstPath := func() *gfxgo.Path {
			if !hasEstPath {
				estPath = rectToPath(getTextBounds())
				hasEstPath = true
			}
			return &estPath
		}
		if useCustomFill {
			if t.Fill.Kind == ScenePaintSolid {
				fillColor = t.Fill.Color
				fillOp = float64(t.Fill.Color.A)
				useCustomFill = false
			} else {
				fillAttr, fillOp = w.resolveSVGPaintForPath(*t.Fill, getEstPath())
			}
		}
		uStyle := effectiveUnderlineStyle(t)
		hasTrailingSpaceDecor := (uStyle != "" || t.Strikeout) && (t.Width > 0 || len(t.Glyphs) > 0 || w.fonts != nil) && len(strings.TrimRightFunc(t.Text, unicode.IsSpace)) < len(t.Text)
		hasCustomDecor := (uStyle != "" && uStyle != "single") || t.UnderlineColor != nil || t.DoubleStrike || (t.EmphasisMark != "" && !strings.EqualFold(t.EmphasisMark, "none")) || (t.Vertical && (uStyle != "" || t.Strikeout)) || hasTrailingSpaceDecor
		scaleX := 1.0
		if t.CharScaleX > 0 && math.Abs(t.CharScaleX-1.0) > 1e-4 {
			scaleX = t.CharScaleX
		}
		if t.Vertical && t.Kumimoji {
			scaleX = resolveTextScaleX(t, size, 0, w.fonts)
		}
		hasScaleX := math.Abs(scaleX-1.0) > 1e-4
		var posXs, posYs []float64
		usePrecisePos := false
		if !isStackVert && len(t.Glyphs) > 0 {
			runeCnt := utf8.RuneCountInString(t.Text)
			if len(t.Glyphs) == runeCnt {
				matchRunes := true
				hasValidCoords := false
				hasAdjust := hasScaleX
				hasYOff := false
				ri := 0
				for _, r := range t.Text {
					g := &t.Glyphs[ri]
					if g.Rune != 0 && g.Rune != r {
						matchRunes = false
						break
					}
					if g.X != 0 || g.Advance > 0 {
						hasValidCoords = true
					}
					if math.Abs(g.XOffset) > 1e-3 {
						hasAdjust = true
					}
					if math.Abs(g.YOffset) > 1e-3 {
						hasAdjust = true
						hasYOff = true
					}
					if ri > 0 {
						prev := &t.Glyphs[ri-1]
						if (prev.Advance > 0 || prev.X != 0 || g.X != 0) && math.Abs(g.X-(prev.X+prev.Advance)) > 1e-3 {
							hasAdjust = true
						}
					}
					ri++
				}
				if matchRunes && hasValidCoords && hasAdjust {
					posXs = make([]float64, 0, len(t.Glyphs))
					if hasYOff {
						posYs = make([]float64, 0, len(t.Glyphs))
					}
					spAcc := 0.0
					seenBase := false
					ri = 0
					for _, trRune := range t.Text {
						g := &t.Glyphs[ri]
						ri++
						r := g.Rune
						if r == 0 {
							r = trRune
						}
						if !isCombiningMarkRune(r) {
							if seenBase {
								spAcc += t.CharSpacing
							}
							seenBase = true
						}
						if !isValidXML10Char(r) {
							continue
						}
						if hasScaleX {
							posXs = append(posXs, t.X+g.X+spAcc/scaleX+g.XOffset)
						} else {
							posXs = append(posXs, t.X+g.X+spAcc+g.XOffset)
						}
						if hasYOff {
							posYs = append(posYs, baseY-g.YOffset)
						}
					}
					usePrecisePos = len(posXs) > 0
				}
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
		w.body.WriteString(`<text x="`)
		if usePrecisePos {
			for i, px := range posXs {
				if i > 0 {
					w.body.WriteByte(' ')
				}
				w.writeNum(&w.body, px)
			}
		} else {
			w.writeNum(&w.body, textX)
		}
		w.body.WriteString(`" y="`)
		if usePrecisePos && len(posYs) > 0 {
			for i, py := range posYs {
				if i > 0 {
					w.body.WriteByte(' ')
				}
				w.writeNum(&w.body, py)
			}
		} else {
			w.writeNum(&w.body, textY)
		}
		w.body.WriteString(`" font-size="`)
		w.writeNum(&w.body, size)
		w.body.WriteByte('"')
		if hasScaleX {
			w.writeMatrixAttr(&w.body, gfxgo.Translate(textX, 0).Mul(gfxgo.Scale(scaleX, 1)).Mul(gfxgo.Translate(-textX, 0)))
		}
		if t.FontFamily != "" {
			w.body.WriteString(` font-family="`)
			w.writeEscaped(&w.body, w.cachedFontFamily(t.FontFamily, t.Text))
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
		if isStackVert {
			switch t.VerticalMode {
			case "wordArtVert":
				w.body.WriteString(` writing-mode="vertical-lr" text-orientation="upright" dominant-baseline="central"`)
			case "wordArtVertRtl":
				w.body.WriteString(` writing-mode="vertical-rl" text-orientation="upright" dominant-baseline="central"`)
			case "mongolianVert":
				w.body.WriteString(` writing-mode="vertical-lr" dominant-baseline="central"`)
			default:
				w.body.WriteString(` writing-mode="vertical-rl" dominant-baseline="central"`)
			}
		}
		if t.CharSpacing != 0 && !usePrecisePos {
			ls := t.CharSpacing
			if hasScaleX && !isStackVert {
				ls /= scaleX
			}
			w.body.WriteString(` letter-spacing="`)
			w.writeNum(&w.body, ls)
			w.body.WriteByte('"')
		}
		if !hasCustomDecor {
			hasUnderline := uStyle != ""
			if hasUnderline && t.Strikeout {
				w.body.WriteString(` text-decoration="underline line-through"`)
			} else if hasUnderline {
				w.body.WriteString(` text-decoration="underline"`)
			} else if t.Strikeout {
				w.body.WriteString(` text-decoration="line-through"`)
			}
		}
		w.body.WriteString(` fill="`)
		if useCustomFill {
			w.body.WriteString(fillAttr)
		} else {
			w.writeHexColor(&w.body, fillColor)
		}
		w.body.WriteByte('"')
		if fillOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.writeNum(&w.body, fillOp)
			w.body.WriteByte('"')
		}
		if t.Stroke != nil && t.Stroke.Paint.Kind != ScenePaintNone && t.Stroke.Width > 0 {
			var stAttr string
			var stOp float64
			if t.Stroke.Paint.Kind == ScenePaintSolid {
				stAttr, stOp = svgHexColor(t.Stroke.Paint.Color), float64(t.Stroke.Paint.Color.A)
			} else {
				stAttr, stOp = w.resolveSVGPaintForPath(t.Stroke.Paint, getEstPath())
			}
			w.writeSVGStrokeAttrs(t.Stroke, stAttr, stOp, t.Stroke.Width)
		}
		w.body.WriteString(` xml:space="preserve">`)
		w.writeEscaped(&w.body, t.Text)
		w.body.WriteString(`</text>`)
		if hasCustomDecor {
			fillDecor, strokeDecors := buildTextDecorOnlyWithClip(t, w.fonts, w.gfr, w.viewport, w.hasViewport, textWorldMat)
			if !fillDecor.Empty() {
				w.body.WriteString(`<path d="`)
				w.writePathData(&w.body, fillDecor)
				w.body.WriteString(`" fill="`)
				if useCustomFill {
					w.body.WriteString(fillAttr)
				} else {
					w.writeHexColor(&w.body, fillColor)
				}
				w.body.WriteByte('"')
				if fillOp < 1-1e-4 {
					w.body.WriteString(` fill-opacity="`)
					w.writeNum(&w.body, fillOp)
					w.body.WriteByte('"')
				}
				w.body.WriteString(`/>`)
			}
			for _, sd := range strokeDecors {
				w.writeTextStrokeDecor(sd)
			}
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

// writeTextAsPathsWithMat 按累计世界矩阵裁剪波浪下划线并将文本所有字形与装饰线展开为SVG矢量与内嵌图像
// 入参: t 场景文本图元, size 生效字号pt, _ 保留基线纵坐标参数, worldMat 文本局部到页面世界的总仿射矩阵
func (w *svgSceneWriter) writeTextAsPathsWithMat(t *SceneText, size, _ float64, worldMat gfxgo.Matrix) {
	tr := buildTextRenderDataWithContextClip(w.ctx, t, w.fonts, w.imgCache, w.gfr, w.fallbackDPI, false, w.opts.Limits, w.viewport, w.hasViewport, worldMat)
	if w.ctxErr == nil && w.ctx != nil {
		w.ctxErr = w.ctx.Err()
	}
	if w.ctxErr != nil {
		return
	}
	fillAttr, fillOp := svgHexColor(t.Color), float64(t.Color.A)
	if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
		fp, paintPath := resolveTextPaintTarget(*t.Fill, &tr)
		fillAttr, fillOp = w.resolveSVGPaintForPath(fp, &paintPath)
	}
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
			stAttr, stOp := w.resolveSVGPaintForPath(t.Stroke.Paint, &tr.glyphPath)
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
	svgColorGroupStack := make([]int, 0, 4)
	svgColorClipStack := make([]int, 0, 4)
	for _, cl := range tr.colorLayers {
		switch cl.layerOp {
		case ColorGlyphLayerOpPushGroup:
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
			w.body.WriteString(`<g style="isolation:isolate`)
			if cl.hasComposite && cl.compositeMode != ColorGlyphCompositeSrcOver {
				if bm := colrCompositeToSVGBlend(cl.compositeMode); bm != "" {
					w.body.WriteString(`;mix-blend-mode:`)
					w.body.WriteString(bm)
				}
			}
			w.body.WriteByte('"')
			if cl.alpha > 0 && cl.alpha < 1-1e-4 {
				w.body.WriteString(` opacity="`)
				w.writeNum(&w.body, clamp01(cl.alpha))
				w.body.WriteByte('"')
			}
			w.body.WriteByte('>')
			svgColorGroupStack = append(svgColorGroupStack, clips+1)
			continue
		case ColorGlyphLayerOpPopGroup:
			if len(svgColorGroupStack) > 0 {
				cnt := svgColorGroupStack[len(svgColorGroupStack)-1]
				svgColorGroupStack = svgColorGroupStack[:len(svgColorGroupStack)-1]
				for cnt > 0 {
					w.body.WriteString(`</g>`)
					cnt--
				}
			}
			continue
		case ColorGlyphLayerOpPushClip:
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
			svgColorClipStack = append(svgColorClipStack, clips)
			continue
		case ColorGlyphLayerOpPopClip:
			if len(svgColorClipStack) > 0 {
				cnt := svgColorClipStack[len(svgColorClipStack)-1]
				svgColorClipStack = svgColorClipStack[:len(svgColorClipStack)-1]
				for cnt > 0 {
					w.body.WriteString(`</g>`)
					cnt--
				}
			}
			continue
		}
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
			lAttr, lOp = w.resolveSVGPaintForPath(p, &cl.path)
		} else if cl.useForeground {
			lAttr, lOp = fillAttr, fillOp*clamp01(cl.alpha)
			if lOp <= 1e-6 {
				for clips > 0 {
					w.body.WriteString(`</g>`)
					clips--
				}
				continue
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
		if cl.hasComposite && cl.compositeMode != ColorGlyphCompositeSrcOver {
			if bm := colrCompositeToSVGBlend(cl.compositeMode); bm != "" {
				w.body.WriteString(` style="mix-blend-mode:`)
				w.body.WriteString(bm)
				w.body.WriteByte('"')
			}
		}
		w.body.WriteString(`/>`)
		for clips > 0 {
			w.body.WriteString(`</g>`)
			clips--
		}
	}
	for len(svgColorClipStack) > 0 {
		cnt := svgColorClipStack[len(svgColorClipStack)-1]
		svgColorClipStack = svgColorClipStack[:len(svgColorClipStack)-1]
		for cnt > 0 {
			w.body.WriteString(`</g>`)
			cnt--
		}
	}
	for len(svgColorGroupStack) > 0 {
		cnt := svgColorGroupStack[len(svgColorGroupStack)-1]
		svgColorGroupStack = svgColorGroupStack[:len(svgColorGroupStack)-1]
		for cnt > 0 {
			w.body.WriteString(`</g>`)
			cnt--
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
}

// writeImage 将位图按流式data URI嵌入或将EMF/WMF展开为SVG矢量元素（同步支持裁剪、平铺对齐、三维、倒影、特效与滤镜）
// 入参: img 场景图像图元
func (w *svgSceneWriter) writeImage(img *SceneImage) {
	if w.ctxErr != nil {
		return
	}
	if w.ctx != nil {
		if err := w.ctx.Err(); err != nil {
			w.ctxErr = err
			return
		}
	}
	if img == nil || (len(img.Data) == 0 && (img.bitmap == nil || img.bitmap.surf == nil)) || img.Bounds.Empty() {
		return
	}
	sc3 := dmlScene3DFromPublic(img.Scene3D)
	sp3 := dmlShape3DFromPublic(img.Shape3D)
	frontZ := dmlFrontFaceZ(sp3, img.Bounds)
	quad3DMat, has3DProj := dmlProject3DQuadMatrix(img.Bounds, sc3, frontZ)
	effMat := img.Matrix
	if has3DProj && quad3DMat.IsAffine() {
		if effMat.IsZero() || effMat.IsIdentity() {
			effMat = quad3DMat
		} else {
			effMat = effMat.Mul(quad3DMat)
		}
	}
	if svgNeedsWorldEffects(img.Effects, effMat) {
		var worldB gfxgo.Rect
		if has3DProj && quad3DMat.IsAffine() {
			worldB = transformRectBounds(img.Bounds, effMat)
		} else {
			srcB := img.Bounds
			if has3DProj {
				if pb3D := transformRectBounds(img.Bounds, quad3DMat); !pb3D.Empty() {
					srcB = pb3D
				}
			}
			worldB = transformRectBounds(srcB, img.Matrix)
		}
		cp := *img
		cp.Effects = nil
		w.writeWithSVGEffects(img.Effects, effMat, worldB, 0, []SceneElement{{Kind: SceneElementImage, Image: &cp}}, func() {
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
	format := svgDetectImageFormatWithLimits(imgData, w.opts.Limits)
	if format == "" {
		format = strings.ToLower(strings.TrimSpace(img.Format))
	}
	isVectorMetafile := isMetafileFormat(format) && !hasPixelImageEffects(img.ImageEffects) && (img.ImageEffects == nil || !img.ImageEffects.Tile)
	if w.opts.OmitImages && !isVectorMetafile {
		return
	}
	var back3D, front3D []SceneElement
	if dmlHas3D(sp3) {
		back3D, front3D = dmlBuild3DExtrusionElements(rectToPath(img.Bounds), SolidScenePaint(gfxgo.RGBA8(110, 120, 135, 255)), sp3, sc3, img.Matrix, builtinDefaultTheme, nil, nil)
	}
	if len(back3D) > 0 {
		if err := w.writeElements(w.ctx, back3D); err != nil {
			if w.ctxErr == nil {
				w.ctxErr = err
			}
			return
		}
	}
	if has3DProj && !quad3DMat.IsAffine() && !w.opts.OmitImages {
		projB := transformRectBounds(img.Bounds, quad3DMat)
		wPt, hPt := projB.Width(), projB.Height()
		if projB.Empty() || !isFiniteFloat(wPt) || !isFiniteFloat(hPt) {
			w.warn("svg", "image3DRasterFailed", "invalid projected 3D image bounds")
			return
		}
		scale := 2.0
		if w.fallbackDPI > 0 && isFiniteFloat(w.fallbackDPI) {
			scale = w.fallbackDPI / 72.0
		}
		if limPx, hasLim := resolveRenderPixelLimit(w.opts.Limits, renderMaxDecodePixels); hasLim {
			maxPixels := float64(limPx)
			if area := (wPt * scale) * (hPt * scale); !isFiniteFloat(area) || area > maxPixels {
				if area > 0 && isFiniteFloat(area) {
					scale *= math.Sqrt(maxPixels / area)
				} else {
					scale = 2.0
				}
			}
		}
		dpi := 72.0 * scale
		if !isFiniteFloat(dpi) || dpi <= 0 {
			dpi = 144.0
		}
		tmpScene := &PageScene{Width: wPt, Height: hPt, Background: gfxgo.Transparent}
		cp := *img
		cp.Matrix = gfxgo.Translate(-projB.Min.X, -projB.Min.Y)
		cp.Effects = nil
		if frontZ != 0 {
			cp.Shape3D = &Drawing3DShape{Z: frontZ}
		} else {
			cp.Shape3D = nil
		}
		tmpScene.AddImage(&cp)
		bg3D := gfxgo.Transparent
		ic := w.imgCache
		if ic == nil {
			ic = newRenderImageCache()
		}
		rgba3D, rerr := renderSceneToRGBACore(w.ctx, tmpScene, RenderOptions{DPI: dpi, Background: &bg3D, Limits: w.opts.Limits}, w.fonts, w.warning, ic)
		if rerr != nil {
			if isContextCancelErr(rerr, w.ctx) {
				if w.ctxErr == nil {
					w.ctxErr = contextCancelErr(rerr, w.ctx)
				}
				return
			}
			w.warn("svg", "image3DRasterFailed", rerr.Error())
			return
		}
		if rgba3D == nil {
			w.warn("svg", "image3DRasterFailed", "failed to rasterize perspective 3D image")
			return
		}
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
			if isContextCancelErr(err, w.ctx) {
				if w.ctxErr == nil {
					w.ctxErr = contextCancelErr(err, w.ctx)
				}
				return
			}
			w.warn("svg", "imageEncodeFailed", err.Error())
			return
		}
		w.body.WriteByte('"')
		if fid3D := w.addEffectFilterDef(img.Effects, projB, 0); fid3D != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(fid3D)
			w.body.WriteString(`)"`)
		}
		w.writeMatrixAttr(&w.body, img.Matrix)
		w.body.WriteString(`/>`)
		if len(front3D) > 0 {
			if err := w.writeElements(w.ctx, front3D); err != nil && w.ctxErr == nil {
				w.ctxErr = err
			}
		}
		return
	}
	fid := w.addEffectFilterDef(img.Effects, img.Bounds, 0)
	if isVectorMetafile {
		drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
		if elems, ok := parseMetafileToSceneElementsWithLimits(imgData, drawRect.Width(), drawRect.Height(), w.fonts, w.opts.Limits, w.warning); ok && len(elems) > 0 {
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
			w.writeMatrixAttr(&w.body, effMat)
			w.body.WriteByte('>')
			if needClip {
				var pb gfxgo.PathBuilder
				pb.AddRect(img.Bounds)
				cid := w.addClipDef(pb.Build(), gfxgo.FillNonZero)
				w.body.WriteString(`<g clip-path="url(#`)
				w.body.WriteString(cid)
				w.body.WriteString(`)">`)
			}
			w.body.WriteString(`<g`)
			w.writeMatrixAttr(&w.body, gfxgo.Translate(drawRect.Min.X, drawRect.Min.Y))
			w.body.WriteByte('>')
			if err := w.writeElements(w.ctx, elems); err != nil && w.ctxErr == nil {
				w.ctxErr = err
			}
			w.body.WriteString(`</g>`)
			if needClip {
				w.body.WriteString(`</g>`)
			}
			w.body.WriteString(`</g>`)
		} else {
			w.warn("svg", "metafileDecodeFailed", "failed to decode embedded metafile")
		}
		if len(front3D) > 0 {
			if err := w.writeElements(w.ctx, front3D); err != nil && w.ctxErr == nil {
				w.ctxErr = err
			}
		}
		return
	}
	if img.ImageEffects != nil && img.ImageEffects.Tile {
		tileRef := img.Bounds
		hasNatPx := false
		natPxW, natPxH := 0, 0
		if format == "svg" {
			ic := w.imgCache
			if ic == nil {
				ic = newRenderImageCache()
				w.imgCache = ic
			}
			if cached, cerr := ic.loadSVG(w.ctx, imgData, w.fonts, w.opts.Limits); cerr == nil && cached != nil && cached.scene != nil {
				sw, sh := cached.w, cached.h
				if !isFiniteFloat(sw) || sw <= 0 || !isFiniteFloat(sh) || sh <= 0 {
					sb := cached.scene.Bounds()
					sw, sh = sb.Width(), sb.Height()
				}
				if isFiniteFloat(sw) && sw > 0 && isFiniteFloat(sh) && sh > 0 {
					natPxW = max(1, int(math.Round(sw)))
					natPxH = max(1, int(math.Round(sh)))
					hasNatPx = true
					_, _, stw, sth, _, _ := computeTilePatternBox(img.Bounds, natPxW, natPxH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
					tileRef = gfxgo.RectXYWH(0, 0, stw, sth)
				}
			} else if cerr != nil {
				if isContextCancelErr(cerr, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(cerr, w.ctx)
					}
					return
				}
				if errors.Is(cerr, ErrLimitExceeded) || errors.Is(cerr, gfxgo.ErrLimit) {
					w.warn("svg", "imageDecodeFailed", cerr.Error())
					return
				}
			}
		} else if isMetafileFormat(format) {
			if nw, nh, ok := metafileNaturalSizePt(imgData); ok {
				natPxW = max(1, int(math.Round(nw*96.0/72.0)))
				natPxH = max(1, int(math.Round(nh*96.0/72.0)))
				hasNatPx = true
				_, _, stw, sth, _, _ := computeTilePatternBox(img.Bounds, natPxW, natPxH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
				tileRef = gfxgo.RectXYWH(0, 0, stw, sth)
			}
		}
		tileRGBA := w.decodeImageToRGBA(imgData, format, tileRef, img.ImageEffects)
		if w.ctxErr != nil {
			return
		}
		if tileRGBA != nil {
			origW, origH := tileRGBA.Bounds().Dx(), tileRGBA.Bounds().Dy()
			if hasNatPx {
				origW, origH = natPxW, natPxH
			}
			ox, oy, singleTW, singleTH, _, _ := computeTilePatternBox(img.Bounds, origW, origH, img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
			tw, th := singleTW, singleTH
			tileFlipOK := true
			if img.ImageEffects.TileFlip == "x" || img.ImageEffects.TileFlip == "y" || img.ImageEffects.TileFlip == "xy" {
				if flipped, ferr := buildFlippedTileRGBAWithLimits(tileRGBA, img.ImageEffects.TileFlip, w.opts.Limits); ferr != nil {
					w.warn("svg", "imageDecodeFailed", ferr.Error())
					tileFlipOK = false
				} else if flipped != nil {
					tileRGBA = flipped
					if img.ImageEffects.TileFlip == "x" || img.ImageEffects.TileFlip == "xy" {
						tw = singleTW * 2
					}
					if img.ImageEffects.TileFlip == "y" || img.ImageEffects.TileFlip == "xy" {
						th = singleTH * 2
					}
				}
			}
			if tileFlipOK {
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
				if err := w.writePNGDataBase64(&w.defs, tileRGBA); err == nil {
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
						if err := w.writeElements(w.ctx, front3D); err != nil && w.ctxErr == nil {
							w.ctxErr = err
						}
					}
					return
				} else if isContextCancelErr(err, w.ctx) {
					w.defs.Truncate(mark)
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(err, w.ctx)
					}
					return
				} else {
					w.defs.Truncate(mark)
					w.warn("svg", "imageEncodeFailed", err.Error())
					return
				}
			}
		}
	}
	w.lastDecodeWarned = false
	drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
	rawBytes, rgbaImg, mime := w.prepareImagePayload(imgData, format, drawRect, img.ImageEffects)
	if w.ctxErr != nil {
		return
	}
	if mime == "" {
		if !w.lastDecodeWarned {
			w.warn("svg", "imageDecodeFailed", "unsupported or undecodable image payload")
		}
		return
	}
	bodyMark := w.body.Len()
	wrapFilterOverClip := needClip && fid != ""
	if wrapFilterOverClip {
		w.body.WriteString(`<g`)
		if img.Opacity > 0 && img.Opacity < 1-1e-4 {
			w.body.WriteString(` opacity="`)
			w.writeNum(&w.body, img.Opacity)
			w.body.WriteByte('"')
		}
		w.body.WriteString(` filter="url(#`)
		w.body.WriteString(fid)
		w.body.WriteString(`)"`)
		w.writeMatrixAttr(&w.body, effMat)
		w.body.WriteByte('>')
		var pb gfxgo.PathBuilder
		pb.AddRect(img.Bounds)
		cid := w.addClipDef(pb.Build(), gfxgo.FillNonZero)
		w.body.WriteString(`<g clip-path="url(#`)
		w.body.WriteString(cid)
		w.body.WriteString(`)">`)
	} else if needClip {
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
	if w.sharedPool != nil {
		payload := rawBytes
		effMIME := mime
		if rgbaImg != nil {
			var encBuf bytes.Buffer
			encCtx := w.ctx
			if encCtx == nil {
				encCtx = context.Background()
			}
			if err := w.ensurePNGEncoder().EncodeContext(encCtx, &encBuf, rgbaImg, gfxgo.PNGEncodeOptions{CompressionLevel: 5}); err != nil {
				w.body.Truncate(bodyMark)
				if isContextCancelErr(err, w.ctx) {
					if w.ctxErr == nil {
						w.ctxErr = contextCancelErr(err, w.ctx)
					}
					return
				}
				w.warn("svg", "imageEncodeFailed", err.Error())
				return
			}
			payload = encBuf.Bytes()
			effMIME = "image/png"
		}
		if len(payload) > 0 {
			h := sha256.New()
			_, _ = io.WriteString(h, effMIME)
			h.Write([]byte{0})
			h.Write(payload)
			var key [32]byte
			h.Sum(key[:0])
			w.sharedPool.mu.Lock()
			sharedID, exists := w.sharedPool.images[key]
			w.sharedPool.mu.Unlock()
			if !exists {
				natW, natH := 0.0, 0.0
				if rgbaImg != nil {
					natW = float64(rgbaImg.Bounds().Dx())
					natH = float64(rgbaImg.Bounds().Dy())
				} else {
					maxPx, maxMem := extractBaseImageLimits(w.opts.Limits)
					if info, perr := baseimg.ProbeWithLimits(w.ctx, payload, maxPx, maxMem); perr == nil && info.Width > 0 && info.Height > 0 {
						natW = float64(info.Width)
						natH = float64(info.Height)
					} else if perr != nil && isContextCancelErr(perr, w.ctx) {
						w.body.Truncate(bodyMark)
						if w.ctxErr == nil {
							w.ctxErr = contextCancelErr(perr, w.ctx)
						}
						return
					}
				}
				if !isFiniteFloat(natW) || !isFiniteFloat(natH) || natW <= 0 || natH <= 0 {
					natW = math.Max(drawRect.Width(), 1)
					natH = math.Max(drawRect.Height(), 1)
				}
				var symTail bytes.Buffer
				symTail.Grow(base64.StdEncoding.EncodedLen(len(payload)) + 128)
				symTail.WriteString(`" viewBox="0 0 `)
				w.writeNum(&symTail, natW)
				symTail.WriteByte(' ')
				w.writeNum(&symTail, natH)
				symTail.WriteString(`" preserveAspectRatio="none"><image width="`)
				w.writeNum(&symTail, natW)
				symTail.WriteString(`" height="`)
				w.writeNum(&symTail, natH)
				symTail.WriteString(`" preserveAspectRatio="none" href="data:`)
				symTail.WriteString(effMIME)
				symTail.WriteString(`;base64,`)
				w.writeRawBase64(&symTail, payload)
				symTail.WriteString(`"/></symbol>`)
				w.sharedPool.mu.Lock()
				if w.sharedPool.images == nil {
					w.sharedPool.images = make(map[[32]byte]string)
				}
				if existingID, ok := w.sharedPool.images[key]; ok {
					sharedID = existingID
				} else {
					w.sharedPool.nextID++
					sharedID = "sh_img" + strconv.Itoa(w.sharedPool.nextID)
					w.sharedPool.images[key] = sharedID
					w.sharedPool.defs.WriteString(`<symbol id="`)
					w.sharedPool.defs.WriteString(sharedID)
					w.sharedPool.defs.Write(symTail.Bytes())
				}
				w.sharedPool.mu.Unlock()
			}
			if wrapFilterOverClip {
				w.body.WriteString(`<use href="#`)
				w.body.WriteString(sharedID)
				w.body.WriteString(`" x="`)
				w.writeNum(&w.body, drawRect.Min.X)
				w.body.WriteString(`" y="`)
				w.writeNum(&w.body, drawRect.Min.Y)
				w.body.WriteString(`" width="`)
				w.writeNum(&w.body, drawRect.Width())
				w.body.WriteString(`" height="`)
				w.writeNum(&w.body, drawRect.Height())
				w.body.WriteString(`"/></g></g>`)
			} else if fid != "" {
				w.body.WriteString(`<g`)
				if img.Opacity > 0 && img.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.writeNum(&w.body, img.Opacity)
					w.body.WriteByte('"')
				}
				w.body.WriteString(` filter="url(#`)
				w.body.WriteString(fid)
				w.body.WriteString(`)"`)
				w.writeMatrixAttr(&w.body, effMat)
				w.body.WriteString(`><use href="#`)
				w.body.WriteString(sharedID)
				w.body.WriteString(`" x="`)
				w.writeNum(&w.body, drawRect.Min.X)
				w.body.WriteString(`" y="`)
				w.writeNum(&w.body, drawRect.Min.Y)
				w.body.WriteString(`" width="`)
				w.writeNum(&w.body, drawRect.Width())
				w.body.WriteString(`" height="`)
				w.writeNum(&w.body, drawRect.Height())
				w.body.WriteString(`"/></g>`)
			} else {
				w.body.WriteString(`<use href="#`)
				w.body.WriteString(sharedID)
				w.body.WriteString(`" x="`)
				w.writeNum(&w.body, drawRect.Min.X)
				w.body.WriteString(`" y="`)
				w.writeNum(&w.body, drawRect.Min.Y)
				w.body.WriteString(`" width="`)
				w.writeNum(&w.body, drawRect.Width())
				w.body.WriteString(`" height="`)
				w.writeNum(&w.body, drawRect.Height())
				w.body.WriteByte('"')
				if img.Opacity > 0 && img.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.writeNum(&w.body, img.Opacity)
					w.body.WriteByte('"')
				}
				w.writeMatrixAttr(&w.body, effMat)
				w.body.WriteString(`/>`)
				if needClip {
					w.body.WriteString(`</g>`)
				}
			}
			if len(front3D) > 0 {
				if err := w.writeElements(w.ctx, front3D); err != nil && w.ctxErr == nil {
					w.ctxErr = err
				}
			}
			return
		}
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
			if isContextCancelErr(err, w.ctx) {
				if w.ctxErr == nil {
					w.ctxErr = contextCancelErr(err, w.ctx)
				}
				return
			}
			w.warn("svg", "imageEncodeFailed", err.Error())
			return
		}
	} else {
		w.writeRawBase64(&w.body, rawBytes)
	}
	w.body.WriteByte('"')
	if !wrapFilterOverClip {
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
	}
	w.body.WriteString(`/>`)
	if wrapFilterOverClip {
		w.body.WriteString(`</g></g>`)
	} else if needClip {
		w.body.WriteString(`</g>`)
	}
	if len(front3D) > 0 {
		if err := w.writeElements(w.ctx, front3D); err != nil && w.ctxErr == nil {
			w.ctxErr = err
		}
	}
}
