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
	"fmt"
	"image"
	"image/png"
	"io"
	"math"
	"os"
	"sort"
	"strconv"
	"strings"
	"sync"
	"unicode"

	"github.com/xiaoqidun/gfxgo"
	"github.com/xiaoqidun/gfxgo/svg"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// 默认光栅DPI、SVG浮点精度与JPEG压缩质量常量
const (
	defaultRenderDPI    = 96.0
	defaultSVGPrecision = 3
	defaultJPEGQuality  = 90
	syntheticItalicSkew = 0.22
	syntheticBoldRatio  = 0.032
)

// 视觉效果像素滤镜模式枚举
const (
	effectFilterBlur effectFilterMode = iota
	effectFilterShadow
	effectFilterInnerShadow
	effectFilterGlow
	effectFilterSoftEdge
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

// effectFilterMode 定义视觉效果后处理滤镜模式
type effectFilterMode uint8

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

// SVGOptions 配置OOXML页面矢量SVG导出参数
type SVGOptions struct {
	TextAsPath  bool
	EmbedImages bool
	Precision   int
	Background  *gfxgo.Color
	FallbackDPI float64
	Fonts       *FontOptions
	Warning     WarningFunc
}

// Renderer 提供复用文档阅读器、字体目录与图像解码缓存的高性能多页渲染器
// 实例需单Goroutine顺序使用，多核并行渲染请调用Fork克隆共享缓存的工作视图
type Renderer struct {
	reader     *Reader
	opts       RenderOptions
	fonts      *fontCatalog
	imgCache   *renderImageCache
	pngEncoder *gfxgo.PNGEncoder
	mu         sync.Mutex
	closed     bool
}

// cachedBitmap 保存已解码的位图像素图像、零拷贝gfxgo表面与原始格式信息
type cachedBitmap struct {
	rgba   *image.RGBA
	surf   *gfxgo.Surface
	format string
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

// svgCacheKey 唯一标识SVG内容摘要与字体目录指针组合
type svgCacheKey struct {
	sum   [32]byte
	fonts *fontCatalog
}

// renderImageCache 提供跨Fork并发安全共享的位图、特效位图、图案瓦片与SVG解码缓存
type renderImageCache struct {
	mu            sync.RWMutex
	bitmaps       map[[32]byte]*cachedBitmap
	effectBitmaps map[effectBitmapKey]*cachedBitmap
	patterns      map[patternCacheKey]*gfxgo.Surface
	svgs          map[svgCacheKey]*cachedSVGDoc
}

// renderContext 封装页面场景编译期间的取消Context、字体目录、缓存、诊断回调、DPI缩放倍率与累计变换矩阵
type renderContext struct {
	ctx      context.Context
	fonts    *fontCatalog
	imgCache *renderImageCache
	warning  WarningFunc
	scale    float64
	ctm      gfxgo.Matrix
}

// sceneEffectFilter 实现gfxgo.LocalFilter的高性能3-pass盒式近似高斯模糊与视觉效果滤镜
type sceneEffectFilter struct {
	mode     effectFilterMode
	radiusPx int
	offsetX  int
	offsetY  int
	color    gfxgo.Color
	margin   int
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

// textBuildResult 汇总SceneText展开后的单色轮廓、彩色图层、位图字形、装饰线与总边界框
type textBuildResult struct {
	glyphPath    gfxgo.Path
	synBoldPath  gfxgo.Path
	fillDecor    gfxgo.Path
	strokeDecors []textStrokeDecor
	colorLayers  []textColorLayer
	bitmapGlyphs []textBitmapGlyph
	bounds       gfxgo.Rect
}

// svgSceneWriter 维护单页矢量SVG序列化过程中的上下文、定义区、元素正文、诊断回调与去重编号状态
type svgSceneWriter struct {
	ctx         context.Context
	ctxErr      error
	prec        int
	opts        SVGOptions
	fonts       *fontCatalog
	fallbackDPI float64
	warning     WarningFunc
	defs        bytes.Buffer
	body        bytes.Buffer
	nextID      int
	numBuf      [64]byte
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

// newRenderImageCache 创建并发安全的渲染图像与图案瓦片缓存
// 返回: *renderImageCache 图像与图案解码缓存实例
func newRenderImageCache() *renderImageCache {
	return &renderImageCache{
		bitmaps:       make(map[[32]byte]*cachedBitmap),
		effectBitmaps: make(map[effectBitmapKey]*cachedBitmap),
		patterns:      make(map[patternCacheKey]*gfxgo.Surface),
		svgs:          make(map[svgCacheKey]*cachedSVGDoc),
	}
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
	writeF(eff.AlphaModFix)
	writeB(eff.HasAlphaMod)
	writeF(eff.Luminance)
	writeF(eff.Contrast)
	writeB(eff.Grayscale)
	writeF(eff.BiLevel)
	writeB(eff.HasBiLevel)
	writeC(eff.ColorFrom)
	writeC(eff.ColorTo)
	writeB(eff.HasDuotone)
	if eff.HasDuotone {
		c0, c1 := eff.Duotone[0], eff.Duotone[1]
		writeC(&c0)
		writeC(&c1)
	}
	writeC(eff.ColorReplace)
	return sha256.Sum256(buf.Bytes())
}

// hasPixelImageEffects 判断SceneImageEffects是否包含需要像素重算的色彩或透明调节
// 入参: eff 图像特效配置
// 返回: bool 是否需要执行像素级重算
func hasPixelImageEffects(eff *SceneImageEffects) bool {
	if eff == nil {
		return false
	}
	return eff.HasAlphaMod || eff.AlphaModFix > 0 || eff.Luminance != 0 || eff.Contrast != 0 || eff.Grayscale || eff.HasBiLevel || (eff.ColorFrom != nil && eff.ColorTo != nil) || eff.HasDuotone || eff.ColorReplace != nil
}

// applyImageColorEffects 对源*image.RGBA执行解预乘色彩特效处理并输出新的预乘*image.RGBA
// 入参: src 源预乘RGBA图像, eff 图像色彩特效配置
// 返回: *image.RGBA 处理后的预乘RGBA图像
func applyImageColorEffects(src *image.RGBA, eff *SceneImageEffects) *image.RGBA {
	if src == nil || !hasPixelImageEffects(eff) {
		return src
	}
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	dst := image.NewRGBA(image.Rect(0, 0, w, h))
	contrastFactor := 1.0
	if eff.Contrast != 0 {
		c := math.Max(-0.99, math.Min(0.99, eff.Contrast))
		contrastFactor = (1.0 + c) / (1.0 - c)
	}
	useAlphaMod := eff.HasAlphaMod || eff.AlphaModFix > 0
	alphaMod := eff.AlphaModFix
	if useAlphaMod {
		alphaMod = clamp01(alphaMod)
	}
	for y := 0; y < h; y++ {
		sOff := src.PixOffset(b.Min.X, b.Min.Y+y)
		dOff := y * dst.Stride
		for x := 0; x < w; x++ {
			so := sOff + x*4
			do := dOff + x*4
			pa := float64(src.Pix[so+3]) / 255.0
			var r, g, bl float64
			if pa > 1e-6 {
				invA := 1.0 / (pa * 255.0)
				r = clamp01(float64(src.Pix[so]) * invA)
				g = clamp01(float64(src.Pix[so+1]) * invA)
				bl = clamp01(float64(src.Pix[so+2]) * invA)
			}
			a := pa
			if eff.ColorFrom != nil && eff.ColorTo != nil {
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
			if eff.HasDuotone {
				l := clamp01(0.2126*r + 0.7152*g + 0.0722*bl)
				c0, c1 := eff.Duotone[0], eff.Duotone[1]
				r = clamp01(float64(c0.R)*(1-l) + float64(c1.R)*l)
				g = clamp01(float64(c0.G)*(1-l) + float64(c1.G)*l)
				bl = clamp01(float64(c0.B)*(1-l) + float64(c1.B)*l)
			}
			if useAlphaMod {
				a = clamp01(a * alphaMod)
			}
			dst.Pix[do] = uint8(math.Round(r * a * 255.0))
			dst.Pix[do+1] = uint8(math.Round(g * a * 255.0))
			dst.Pix[do+2] = uint8(math.Round(bl * a * 255.0))
			dst.Pix[do+3] = uint8(math.Round(a * 255.0))
		}
	}
	return dst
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

// buildTileImageMatrix 计算平铺图像画刷从像素空间到目标边界坐标的变换矩阵
// 入参: bounds 目标填充边界, imgW 瓦片像素宽, imgH 瓦片像素高, sx 水平缩放比, sy 垂直缩放比, tx 水平偏移pt, ty 垂直偏移pt, align 平铺对齐锚点
// 返回: gfxgo.Matrix 像素空间到边界坐标的变换矩阵
func buildTileImageMatrix(bounds gfxgo.Rect, imgW, imgH int, sx, sy, tx, ty float64, align string) gfxgo.Matrix {
	if sx <= 0 {
		sx = 1
	}
	if sy <= 0 {
		sy = 1
	}
	scaleX := 0.75 * sx
	scaleY := 0.75 * sy
	tw := float64(imgW) * scaleX
	th := float64(imgH) * scaleY
	ox := bounds.Min.X + tx
	oy := bounds.Min.Y + ty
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

// computeShadowTransformMatrix 计算带对齐锚点与ScaleX/ScaleY缩放的外阴影偏移矩阵
// 入参: sh 外阴影效果参数, bounds 本体世界空间包围盒, distScale 阴影距离缩放倍率
// 返回: gfxgo.Matrix 外阴影变换矩阵, bool 是否存在非单位平移或缩放变换
func computeShadowTransformMatrix(sh *SceneEffect, bounds gfxgo.Rect, distScale float64) (gfxgo.Matrix, bool) {
	if sh == nil {
		return gfxgo.Identity(), false
	}
	if distScale <= 0 {
		distScale = 1
	}
	rad := sh.Dir * math.Pi / 180.0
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
	if (math.Abs(sx-1) > 1e-4 || math.Abs(sy-1) > 1e-4) && !bounds.Empty() {
		ax, ay := bounds.Center().X, bounds.Center().Y
		switch sh.Align {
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
		m = m.Mul(gfxgo.Translate(ax, ay).Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-ax, -ay)))
		changed = true
	}
	return m, changed
}

// hasScaledOuterShadow 判断视觉效果是否启用了非单位比例缩放的外阴影
// 入参: eff 视觉效果集合
// 返回: bool 是否包含缩放外阴影
func hasScaledOuterShadow(eff *SceneEffects) bool {
	if eff == nil || eff.OuterShadow == nil {
		return false
	}
	sx, sy := eff.OuterShadow.ScaleX, eff.OuterShadow.ScaleY
	return (sx != 0 && math.Abs(sx-1) > 1e-4) || (sy != 0 && math.Abs(sy-1) > 1e-4)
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
// 入参: p 场景画刷配置, imgCache 共享图像与图案解码缓存
// 返回: gfxgo.Paint 对应的gfxgo着色器画刷
func scenePaintToGFX(p ScenePaint, imgCache *renderImageCache) gfxgo.Paint {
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
		bm, err := imgCache.loadBitmapWithEffects(p.ImageData, p.ImageEffects)
		if err != nil || bm == nil || bm.surf == nil {
			return gfxgo.Solid(gfxgo.Transparent)
		}
		rgba := bm.rgba
		surf := bm.surf
		b := p.Bounds
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, float64(rgba.Bounds().Dx()), float64(rgba.Bounds().Dy()))
		}
		if p.Tile {
			spread := gfxgo.SpreadRepeat
			if p.TileFlip == "x" || p.TileFlip == "y" {
				if flipped := buildFlippedTileRGBA(rgba, p.TileFlip); flipped != nil {
					if fs, ferr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); ferr == nil {
						surf = fs
						rgba = flipped
					}
				}
			} else if p.TileFlip == "xy" {
				spread = gfxgo.SpreadReflect
			}
			m := buildTileImageMatrix(b, rgba.Bounds().Dx(), rgba.Bounds().Dy(), p.TileScaleX, p.TileScaleY, p.TileOffsetX, p.TileOffsetY, p.TileAlign)
			paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
			paint.Image.Spread = spread
			return paint
		}
		drawRect, _ := computeImageCropRect(b, p.Crop)
		sx := drawRect.Width() / math.Max(float64(surf.Width), 1)
		sy := drawRect.Height() / math.Max(float64(surf.Height), 1)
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

// boxBlurRadii 按高斯标准差sigma计算3-pass盒式模糊的整数半宽序列
// 入参: sigma 高斯模糊标准差像素值
// 返回: [3]int 三趟盒式模糊的整数半径数组
func boxBlurRadii(sigma float64) [3]int {
	if sigma <= 0.1 {
		return [3]int{0, 0, 0}
	}
	wIdeal := math.Sqrt((12.0*sigma*sigma)/3.0 + 1.0)
	wl := int(math.Floor(wIdeal))
	if wl%2 == 0 {
		wl--
	}
	if wl < 1 {
		wl = 1
	}
	wu := wl + 2
	mIdeal := (12.0*sigma*sigma - float64(3*wl*wl+12*wl+9)) / float64(-4*wl-4)
	m := int(math.Round(mIdeal))
	var res [3]int
	for i := 0; i < 3; i++ {
		if i < m {
			res[i] = (wl - 1) / 2
		} else {
			res[i] = (wu - 1) / 2
		}
	}
	return res
}

// boxBlurAlpha1Pass 对单分量Alpha平面执行O(W*H)可分离水平与垂直滑动窗口均值滤波
// 入参: src 输入Alpha平面字节切片, tmp 水平滤波临时缓冲, dst 输出Alpha平面字节切片, w 平面宽度像素, h 平面高度像素, r 滤波半宽像素
func boxBlurAlpha1Pass(src, tmp, dst []uint8, w, h, r int) {
	if r <= 0 {
		copy(dst, src)
		return
	}
	diam := 2*r + 1
	half := diam / 2
	for y := 0; y < h; y++ {
		row := y * w
		fv := int(src[row])
		lv := int(src[row+w-1])
		acc := (r + 1) * fv
		for j := 0; j < r; j++ {
			idx := j
			if idx >= w {
				idx = w - 1
			}
			acc += int(src[row+idx])
		}
		for x := 0; x < w; x++ {
			ri := x + r
			if ri >= w {
				acc += lv
			} else {
				acc += int(src[row+ri])
			}
			li := x - r - 1
			if li < 0 {
				acc -= fv
			} else {
				acc -= int(src[row+li])
			}
			tmp[row+x] = uint8((acc + half) / diam)
		}
	}
	for x := 0; x < w; x++ {
		fv := int(tmp[x])
		lv := int(tmp[(h-1)*w+x])
		acc := (r + 1) * fv
		for j := 0; j < r; j++ {
			idx := j
			if idx >= h {
				idx = h - 1
			}
			acc += int(tmp[idx*w+x])
		}
		for y := 0; y < h; y++ {
			bi := y + r
			if bi >= h {
				acc += lv
			} else {
				acc += int(tmp[bi*w+x])
			}
			ti := y - r - 1
			if ti < 0 {
				acc -= fv
			} else {
				acc -= int(tmp[ti*w+x])
			}
			dst[y*w+x] = uint8((acc + half) / diam)
		}
	}
}

// boxBlurAlpha3Pass 对单分量Alpha平面执行3-pass近似高斯模糊
// 入参: src 输入Alpha平面字节切片, w 平面宽度像素, h 平面高度像素, radius 模糊半径像素
// 返回: []uint8 模糊后的Alpha平面字节切片
func boxBlurAlpha3Pass(src []uint8, w, h, radius int) []uint8 {
	n := w * h
	if n == 0 || radius <= 0 {
		out := make([]uint8, n)
		copy(out, src)
		return out
	}
	cur := make([]uint8, n)
	copy(cur, src)
	tmp := make([]uint8, n)
	dst := make([]uint8, n)
	radii := boxBlurRadii(float64(radius) * 0.5)
	for _, r := range radii {
		if r > 0 {
			boxBlurAlpha1Pass(cur, tmp, dst, w, h, r)
			cur, dst = dst, cur
		}
	}
	return cur
}

// boxBlurRGBA3Pass 对预乘RGBA8像素平面按RGBA四分量独立执行3-pass近似高斯模糊
// 入参: src 源预乘RGBA8表面, radius 模糊半径像素
// 返回: *gfxgo.Surface 模糊后的预乘RGBA8表面, error 表面分配错误
func boxBlurRGBA3Pass(src *gfxgo.Surface, radius int) (*gfxgo.Surface, error) {
	w, h := src.Width, src.Height
	dst, err := gfxgo.NewSurface(w, h, gfxgo.PixelRGBA8Premul, src.Space)
	if err != nil {
		return nil, err
	}
	n := w * h
	ch := make([]uint8, n)
	for c := 0; c < 4; c++ {
		for y := 0; y < h; y++ {
			row := src.Data[y*src.Stride:]
			base := y * w
			for x := 0; x < w; x++ {
				ch[base+x] = row[x*4+c]
			}
		}
		blurred := boxBlurAlpha3Pass(ch, w, h, radius)
		for y := 0; y < h; y++ {
			row := dst.Data[y*dst.Stride:]
			base := y * w
			for x := 0; x < w; x++ {
				row[x*4+c] = blurred[base+x]
			}
		}
	}
	return dst, nil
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

// buildReflectionMaskScene 构造倒影竖直方向平滑渐隐的SoftMask矢量场景
// 入参: bounds 倒影覆盖区域矩形, startA 起始不透明度[0,1], endA 结束不透明度[0,1]
// 返回: *gfxgo.Scene 线性渐隐遮罩矢量场景
func buildReflectionMaskScene(bounds gfxgo.Rect, startA, endA float64) *gfxgo.Scene {
	rec := gfxgo.NewRecorder()
	var pb gfxgo.PathBuilder
	pb.AddRect(bounds)
	stops := []gfxgo.ColorStop{
		{Offset: 0, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: float32(clamp01(startA))}},
		{Offset: 1, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: float32(clamp01(endA))}},
	}
	rec.Fill(pb.Build(), gfxgo.FillNonZero, gfxgo.LinearGradient(
		gfxgo.Pt(bounds.Min.X, bounds.Min.Y),
		gfxgo.Pt(bounds.Min.X, bounds.Max.Y),
		stops,
		gfxgo.SpreadPad,
	))
	return rec.Finish()
}

// recordWithEffects 按标准视觉合成顺序在世界空间为任意绘制闭包叠加外阴影、发光、本体滤镜与倒影效果
// 入参: rec gfxgo命令录制器, eff 视觉效果集合, worldBounds 世界空间本体包围盒, distScale 效果偏移距离倍率, filterScale 滤镜像素缩放倍率, draw 本体绘制闭包
func recordWithEffects(rec *gfxgo.Recorder, eff *SceneEffects, worldBounds gfxgo.Rect, distScale, filterScale float64, draw func(r *gfxgo.Recorder)) {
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
		blurPx := int(math.Round(sh.Blur * filterScale))
		if blurPx < 0 {
			blurPx = 0
		}
		margin := max(blurPx*2, 1)
		rec.Save()
		if shMat, hasMat := computeShadowTransformMatrix(sh, worldBounds, distScale); hasMat {
			rec.Concat(shMat)
		}
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: &sceneEffectFilter{
				mode:     effectFilterShadow,
				radiusPx: blurPx,
				color:    sh.Color,
				margin:   margin,
			},
		})
		draw(rec)
		rec.PopLayer()
		rec.Restore()
	}
	if gl := eff.Glow; gl != nil && gl.Radius > 0 {
		radPx := max(1, int(math.Round(gl.Radius*filterScale)))
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: &sceneEffectFilter{
				mode:     effectFilterGlow,
				radiusPx: radPx,
				color:    gl.Color,
				margin:   radPx * 2,
			},
		})
		draw(rec)
		rec.PopLayer()
	}
	pushedMain := 0
	if se := eff.SoftEdge; se != nil && se.Radius > 0 {
		radPx := max(1, int(math.Round(se.Radius*filterScale)))
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: &sceneEffectFilter{
				mode:     effectFilterSoftEdge,
				radiusPx: radPx,
				margin:   radPx * 2,
			},
		})
		pushedMain++
	}
	if bl := eff.Blur; bl != nil && bl.Radius > 0 {
		radPx := max(1, int(math.Round(bl.Radius*filterScale)))
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: &sceneEffectFilter{
				mode:     effectFilterBlur,
				radiusPx: radPx,
				margin:   radPx * 2,
			},
		})
		pushedMain++
	}
	if is := eff.InnerShadow; is != nil {
		rad := is.Dir * math.Pi / 180.0
		ox := int(math.Round(is.Dist * math.Cos(rad) * filterScale))
		oy := int(math.Round(is.Dist * math.Sin(rad) * filterScale))
		blurPx := max(1, int(math.Round(is.Blur*filterScale)))
		rec.PushLayer(gfxgo.LayerSpec{
			Isolated: true,
			Filter: &sceneEffectFilter{
				mode:     effectFilterInnerShadow,
				radiusPx: blurPx,
				offsetX:  ox,
				offsetY:  oy,
				color:    is.Color,
				margin:   max(blurPx*2, max(absInt(ox), absInt(oy))+1),
			},
		})
		pushedMain++
	}
	draw(rec)
	for pushedMain > 0 {
		rec.PopLayer()
		pushedMain--
	}
	if rf := eff.Reflection; rf != nil && !worldBounds.Empty() {
		sy := math.Abs(rf.ScaleY)
		if sy <= 0 {
			sy = 1
		}
		reflH := worldBounds.Height() * sy
		reflTop := worldBounds.Max.Y + rf.Dist*distScale
		reflBounds := gfxgo.RectXYWH(worldBounds.Min.X, reflTop, worldBounds.Width(), reflH)
		maskScene := buildReflectionMaskScene(reflBounds, rf.StartAlpha, rf.EndAlpha)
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
			bPx := max(1, int(math.Round(rf.Blur*filterScale)))
			layer.Filter = &sceneEffectFilter{mode: effectFilterBlur, radiusPx: bPx, margin: bPx * 2}
		}
		rec.Save()
		rec.PushLayer(layer)
		flipMat := gfxgo.Translate(0, reflTop).Mul(gfxgo.Scale(1, -sy)).Mul(gfxgo.Translate(0, -worldBounds.Max.Y))
		rec.Concat(flipMat)
		draw(rec)
		rec.PopLayer()
		rec.Restore()
	}
}

// absInt 返回整数绝对值
// 入参: v 原始整数值
// 返回: int 绝对值
func absInt(v int) int {
	if v < 0 {
		return -v
	}
	return v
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
		return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("ooxgo: empty page dimensions")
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
			return 0, 0, 0, gfxgo.Matrix{}, fmt.Errorf("ooxgo: empty render region")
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

// recordSceneElements 递归将SceneElement序列（含带效果合成组与裁剪栈）录制到gfxgo.Recorder
// 入参: rec gfxgo命令录制器, elems 场景元素切片, rc 场景编译状态
// 返回: error Context取消错误
func recordSceneElements(rec *gfxgo.Recorder, elems []SceneElement, rc *renderContext) error {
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
			if el.Group != nil && hasActiveEffects(el.Group.Effects) {
				endIdx := findMatchingGroupPop(elems, i)
				subRC := *rc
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
				recordWithEffects(rec, el.Group.Effects, worldBounds, distScale, filterScale, func(r *gfxgo.Recorder) {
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
				r.Fill(worldPath, p.FillRule, scenePaintToGFX(worldFill, rc.imgCache))
			} else {
				r.Fill(p.Path, p.FillRule, scenePaintToGFX(p.Fill, rc.imgCache))
			}
		}
		if hasStroke {
			if noRotFill {
				r.Save()
				if hasMat {
					r.Concat(p.Matrix)
				}
				recordStrokeWithCompound(r, p.Path, p.Stroke, scenePaintToGFX(p.Stroke.Paint, rc.imgCache))
				r.Restore()
			} else {
				recordStrokeWithCompound(r, p.Path, p.Stroke, scenePaintToGFX(p.Stroke.Paint, rc.imgCache))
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
		recordWithEffects(rec, p.Effects, worldBounds, distScale, filterScale, func(r *gfxgo.Recorder) {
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

// buildTextRenderData 构建SceneText的合并单色字形轮廓、彩色图层、位图字形、竖排修正与全部装饰线路径
// 入参: t 场景文本图元, fonts 字体目录
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderData(t *SceneText, fonts *fontCatalog) textBuildResult {
	return buildTextRenderDataWithDPI(t, fonts, 0)
}

// buildTextRenderDataWithDPI 按目标回退DPI构建SceneText的合并单色字形轮廓、彩色图层、位图字形与装饰线路径
// 入参: t 场景文本图元, fonts 字体目录, fallbackDPI 位图字形PPEM计算采用的回退DPI（0采用默认倍率）
// 返回: textBuildResult 展开后的文本渲染数据汇总
func buildTextRenderDataWithDPI(t *SceneText, fonts *fontCatalog, fallbackDPI float64) textBuildResult {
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
		built := buildSceneTextWithWeight(fonts, t.X, t.Y, size, t.FontFamily, t.Weight, t.Bold, t.Italic, t.Color, t.Text)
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
	isStackVert := t.Vertical && (vMode == "eaVert" || vMode == "wordArtVert")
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
	ppem := max(16, int(math.Round(size*2.0)))
	if fallbackDPI > 0 {
		ppem = max(16, int(math.Round(size*fallbackDPI/72.0)))
	}
	spacingAcc := 0.0
	seenBase := false
	lastVertBaseY := curY
	lastVertSlotTop := colTop
	lastVertStep := size * 1.12
	isMarkFlags := make([]bool, len(glyphs))
	glyphVisualX := make([]float64, len(glyphs))
	for i, g := range glyphs {
		face, gid := resolveSceneGlyphFaceAndGID(g, t, fonts)
		isMark := (face != nil && gid != 0 && face.IsMarkGlyph(gid)) || unicode.Is(unicode.Mn, g.Rune) || unicode.Is(unicode.Me, g.Rune)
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
		colorLayers, bmpData, bmpFmt, bmpMetrics := resolveSceneGlyphColorPayload(g, face, gid, fonts, ppem)
		outline := g.Outline
		if outline.Empty() && len(colorLayers) == 0 && len(bmpData) == 0 {
			outline, face = resolveSceneGlyphOutline(g, t, fonts)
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
		var gm gfxgo.Matrix
		var slotTop, slotBot, slotCenter float64
		if isStackVert {
			vm := resolveVerticalGlyphMetrics(face, gid, g.Rune, size, adv, vMode, t.Lang)
			if vm.UsedVertSub && len(colorLayers) == 0 && len(bmpData) == 0 {
				var vp gfxgo.Path
				var vok bool
				if fonts != nil {
					vp, vok = fonts.glyphOutline(face, vm.GID)
				} else if op, ook, verr := face.Outline(vm.GID); verr == nil && ook {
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
			switch uStyle {
			case "single":
				if t.UnderlineColor != nil {
					var lp gfxgo.PathBuilder
					lp.MoveTo(gfxgo.Pt(ux+thick*0.5, colTop))
					lp.LineTo(gfxgo.Pt(ux+thick*0.5, colBot))
					res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, color: uColor})
				} else {
					fdB.AddRect(gfxgo.RectXYWH(ux, colTop, thick, colH))
				}
			case "thick":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(ux+thick, colTop))
				lp.LineTo(gfxgo.Pt(ux+thick, colBot))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick * 2.0, color: uColor})
			case "double":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(ux, colTop))
				lp.LineTo(gfxgo.Pt(ux, colBot))
				lp.MoveTo(gfxgo.Pt(ux+thick*2.2, colTop))
				lp.LineTo(gfxgo.Pt(ux+thick*2.2, colBot))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick * 0.85, color: uColor})
			case "dotted":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(ux+thick*0.5, colTop))
				lp.LineTo(gfxgo.Pt(ux+thick*0.5, colBot))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick, thick * 1.5}, color: uColor})
			case "dashed":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(ux+thick*0.5, colTop))
				lp.LineTo(gfxgo.Pt(ux+thick*0.5, colBot))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick * 4, thick * 2.5}, color: uColor})
			case "dotDash":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(ux+thick*0.5, colTop))
				lp.LineTo(gfxgo.Pt(ux+thick*0.5, colBot))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick * 4, thick * 2, thick, thick * 2}, color: uColor})
			case "dotDotDash":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(ux+thick*0.5, colTop))
				lp.LineTo(gfxgo.Pt(ux+thick*0.5, colBot))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick * 4, thick * 2, thick, thick * 2, thick, thick * 2}, color: uColor})
			case "wave":
				var lp gfxgo.PathBuilder
				step := math.Max(size*0.24, 2.5)
				amp := math.Max(size*0.09, 0.9)
				cx := ux + amp
				lp.MoveTo(gfxgo.Pt(cx, colTop))
				sign := 1.0
				for y := colTop; y < colBot; y += step {
					ny := math.Min(y+step, colBot)
					my := 0.5 * (y + ny)
					lp.QuadTo(gfxgo.Pt(cx+sign*amp, my), gfxgo.Pt(cx, ny))
					sign = -sign
				}
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: math.Max(thick*0.9, 0.5), color: uColor})
			case "words":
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
			default:
				fdB.AddRect(gfxgo.RectXYWH(ux, colTop, thick, colH))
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
		if t.EmphasisMark != "" && t.EmphasisMark != "none" {
			ex := t.X + colW + math.Max(size*0.20, 1.6)
			er := math.Max(size*0.075, 0.7)
			var ringB gfxgo.PathBuilder
			for _, sl := range vertSlots {
				if sl.r == ' ' || sl.r == '\t' || sl.r == '\n' {
					continue
				}
				ey := sl.centerY
				switch t.EmphasisMark {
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
			switch uStyle {
			case "single":
				if t.UnderlineColor != nil {
					var lp gfxgo.PathBuilder
					lp.MoveTo(gfxgo.Pt(t.X, uy+thick*0.5))
					lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick*0.5))
					res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, color: uColor})
				} else {
					fdB.AddRect(gfxgo.RectXYWH(t.X, uy, lineW, thick))
				}
			case "thick":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(t.X, uy+thick))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick * 2.0, color: uColor})
			case "double":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(t.X, uy))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy))
				lp.MoveTo(gfxgo.Pt(t.X, uy+thick*2.2))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick*2.2))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick * 0.85, color: uColor})
			case "dotted":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(t.X, uy+thick*0.5))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick*0.5))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick, thick * 1.5}, color: uColor})
			case "dashed":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(t.X, uy+thick*0.5))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick*0.5))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick * 4, thick * 2.5}, color: uColor})
			case "dotDash":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(t.X, uy+thick*0.5))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick*0.5))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick * 4, thick * 2, thick, thick * 2}, color: uColor})
			case "dotDotDash":
				var lp gfxgo.PathBuilder
				lp.MoveTo(gfxgo.Pt(t.X, uy+thick*0.5))
				lp.LineTo(gfxgo.Pt(t.X+lineW, uy+thick*0.5))
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: thick, dash: []float64{thick * 4, thick * 2, thick, thick * 2, thick, thick * 2}, color: uColor})
			case "wave":
				var lp gfxgo.PathBuilder
				step := math.Max(size*0.24, 2.5)
				amp := math.Max(size*0.09, 0.9)
				cy := uy + amp
				lp.MoveTo(gfxgo.Pt(t.X, cy))
				sign := 1.0
				for x := t.X; x < t.X+lineW; x += step {
					nx := math.Min(x+step, t.X+lineW)
					mx := 0.5 * (x + nx)
					lp.QuadTo(gfxgo.Pt(mx, cy+sign*amp), gfxgo.Pt(nx, cy))
					sign = -sign
				}
				res.strokeDecors = append(res.strokeDecors, textStrokeDecor{path: lp.Build(), width: math.Max(thick*0.9, 0.5), color: uColor})
			case "words":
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
			default:
				fdB.AddRect(gfxgo.RectXYWH(t.X, uy, lineW, thick))
			}
		}
		if t.DoubleStrike && lineW > 0 {
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.36, lineW, thick*0.85))
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.21, lineW, thick*0.85))
		} else if t.Strikeout && lineW > 0 {
			fdB.AddRect(gfxgo.RectXYWH(t.X, baseY-size*0.30, lineW, thick))
		}
		if t.EmphasisMark != "" && t.EmphasisMark != "none" {
			ey := baseY + math.Max(size*0.24, 1.8)
			er := math.Max(size*0.075, 0.7)
			var ringB gfxgo.PathBuilder
			empSpacingAcc := 0.0
			empSeenBase := false
			for _, g := range glyphs {
				if unicode.Is(unicode.Mn, g.Rune) || unicode.Is(unicode.Me, g.Rune) {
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
				switch t.EmphasisMark {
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
	if t.Vertical && (t.VerticalMode == "vert" || t.VerticalMode == "vert270") {
		if t.VerticalMode == "vert" {
			localMat = localMat.Mul(gfxgo.Translate(t.X+t.Height, t.Y).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y)))
		} else {
			localMat = localMat.Mul(gfxgo.Translate(t.X, t.Y+t.Width).Mul(gfxgo.Rotate(-math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y)))
		}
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
		fillPaint = scenePaintToGFX(*t.Fill, rc.imgCache)
	}
	tr := buildTextRenderData(t, rc.fonts)
	drawCore := func(r *gfxgo.Recorder) {
		if !tr.glyphPath.Empty() {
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
						lp = scenePaintToGFX(*cl.paint, rc.imgCache)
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
			recordStrokeWithCompound(r, tr.glyphPath, t.Stroke, scenePaintToGFX(t.Stroke.Paint, rc.imgCache))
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
		recordWithEffects(rec, t.Effects, worldBounds, distScale, filterScale, func(r *gfxgo.Recorder) {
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

// resolveSceneGlyphFaceAndGID 解析SceneGlyph对应的字体面与有效字形编号
// 入参: g 场景字形, t 所属场景文本图元, fonts 字体目录
// 返回: *basefont.Face 解析出的字体面, uint16 有效字形编号
func resolveSceneGlyphFaceAndGID(g SceneGlyph, t *SceneText, fonts *fontCatalog) (*basefont.Face, uint16) {
	var face *basefont.Face
	if len(g.FontData) > 0 {
		if fonts != nil {
			if f, err := fonts.parseAndCache(g.FontData, g.FontIndex); err == nil {
				face = f
			}
		} else if f, err := basefont.Parse(g.FontData, g.FontIndex); err == nil {
			face = f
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
	if fonts != nil && g.Rune != 0 {
		fam := g.FontFamily
		if fam == "" {
			fam = t.FontFamily
		}
		w := g.Weight
		if w <= 0 {
			w = t.Weight
		}
		return fonts.resolveGlyphWithWeight(fam, w, t.Bold || g.Bold, t.Italic || g.Italic, g.Rune)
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

// resolveSceneGlyphOutline 解析SceneGlyph对应的1-EM矢量轮廓及来源字体面
// 入参: g 场景字形, t 所属场景文本图元, fonts 字体目录
// 返回: gfxgo.Path 1-EM矢量轮廓路径, *basefont.Face 来源字体面
func resolveSceneGlyphOutline(g SceneGlyph, t *SceneText, fonts *fontCatalog) (gfxgo.Path, *basefont.Face) {
	var face *basefont.Face
	if len(g.FontData) > 0 {
		if fonts != nil {
			if f, err := fonts.parseAndCache(g.FontData, g.FontIndex); err == nil {
				face = f
			}
		} else if f, err := basefont.Parse(g.FontData, g.FontIndex); err == nil {
			face = f
		}
	}
	if !g.Outline.Empty() {
		return g.Outline, face
	}
	if face != nil {
		gid := g.GID
		if gid == 0 && g.Rune != 0 {
			if mapped, ok := face.GlyphID(g.Rune); ok {
				gid = mapped
			}
		}
		if fonts != nil {
			if p, ok := fonts.glyphOutline(face, gid); ok {
				return p, face
			}
		} else if p, ok, err := face.Outline(gid); err == nil && ok {
			return p, face
		}
	}
	if fonts != nil && g.Rune != 0 {
		fam := g.FontFamily
		if fam == "" {
			fam = t.FontFamily
		}
		w := g.Weight
		if w <= 0 {
			w = t.Weight
		}
		rf, gid := fonts.resolveGlyphWithWeight(fam, w, t.Bold || g.Bold, t.Italic || g.Italic, g.Rune)
		if rf != nil {
			if p, ok := fonts.glyphOutline(rf, gid); ok {
				return p, rf
			}
		}
	}
	return gfxgo.Path{}, face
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

// recordSceneImage 将位图、SVG或EMF/WMF图元（含裁剪、平铺、色彩特效与视觉效果）录制到gfxgo.Recorder
// 入参: rec gfxgo命令录制器, img 场景图像图元, rc 场景编译状态
func recordSceneImage(rec *gfxgo.Recorder, img *SceneImage, rc *renderContext) {
	if img == nil || len(img.Data) == 0 || img.Bounds.Empty() {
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
	if format == "" {
		format = baseimg.Detect(img.Data)
	}
	hasMat := !img.Matrix.IsZero() && !img.Matrix.IsIdentity()
	rec.Save()
	drawBody := func(r *gfxgo.Recorder) {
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
					var clipPB gfxgo.PathBuilder
					clipPB.AddRect(img.Bounds)
					r.PushClip(clipPB.Build(), gfxgo.FillNonZero)
					fit := gfxgo.Translate(drawRect.Min.X, drawRect.Min.Y).Mul(gfxgo.Scale(drawRect.Width()/sw, drawRect.Height()/sh))
					r.DrawScene(cached.scene, fit, float32(opacity))
					r.PopClip()
				}
			} else if err != nil && rc.warning != nil {
				rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: err.Error()})
			}
		case "emf", "wmf":
			drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
			if elems, ok := expandMetafileElements(img.Data, drawRect.Width(), drawRect.Height(), rc.fonts); ok && len(elems) > 0 {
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
			if bm, err := rc.imgCache.loadBitmapWithEffects(img.Data, img.ImageEffects); err == nil && bm.surf != nil {
				if img.ImageEffects != nil && img.ImageEffects.Tile {
					rgba := bm.rgba
					surf := bm.surf
					spread := gfxgo.SpreadRepeat
					flip := img.ImageEffects.TileFlip
					if flip == "x" || flip == "y" {
						if flipped := buildFlippedTileRGBA(rgba, flip); flipped != nil {
							if fs, ferr := gfxgo.SurfaceFromRGBA(flipped, gfxgo.SRGB()); ferr == nil {
								surf = fs
								rgba = flipped
							}
						}
					} else if flip == "xy" {
						spread = gfxgo.SpreadReflect
					}
					m := buildTileImageMatrix(img.Bounds, rgba.Bounds().Dx(), rgba.Bounds().Dy(), img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY, img.ImageEffects.TileOffsetX, img.ImageEffects.TileOffsetY, img.ImageEffects.TileAlign)
					paint := gfxgo.ImagePaint(surf, m, gfxgo.FilterBilinear)
					paint.Image.Spread = spread
					paint.Image.Opacity = float32(opacity)
					var pb gfxgo.PathBuilder
					pb.AddRect(img.Bounds)
					r.Fill(pb.Build(), gfxgo.FillNonZero, paint)
					return
				}
				drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
				if needClip && img.Crop.Min.X >= 0 && img.Crop.Min.Y >= 0 && img.Crop.Max.X <= 1 && img.Crop.Max.Y <= 1 {
					b := bm.rgba.Bounds()
					x0 := int(math.Floor(clamp01(img.Crop.Min.X) * float64(b.Dx())))
					y0 := int(math.Floor(clamp01(img.Crop.Min.Y) * float64(b.Dy())))
					x1 := int(math.Ceil(clamp01(img.Crop.Max.X) * float64(b.Dx())))
					y1 := int(math.Ceil(clamp01(img.Crop.Max.Y) * float64(b.Dy())))
					if x1 > x0 && y1 > y0 {
						sub := bm.rgba.SubImage(image.Rect(x0, y0, x1, y1)).(*image.RGBA)
						if cropped, serr := gfxgo.SurfaceFromRGBA(sub, gfxgo.SRGB()); serr == nil {
							r.DrawImage(cropped, img.Bounds, gfxgo.FilterBilinear, float32(opacity))
							return
						}
					}
				}
				if needClip {
					var clipPB gfxgo.PathBuilder
					clipPB.AddRect(img.Bounds)
					r.PushClip(clipPB.Build(), gfxgo.FillNonZero)
					r.DrawImage(bm.surf, drawRect, gfxgo.FilterBilinear, float32(opacity))
					r.PopClip()
					return
				}
				r.DrawImage(bm.surf, img.Bounds, gfxgo.FilterBilinear, float32(opacity))
			} else if err != nil && rc.warning != nil {
				rc.warning(Diagnostic{Stage: "render", Code: "imageDecodeFailed", Message: err.Error()})
			}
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
		recordWithEffects(rec, img.Effects, worldBounds, distScale, filterScale, func(r *gfxgo.Recorder) {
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

// renderSceneToSVGCore 使用已解析字体目录与诊断回调将PageScene序列化为矢量SVG文档
// 入参: ctx 取消Context, page 页面场景, w 目标SVG输出流, opts SVG导出选项, fonts 生效字体目录, warn 生效诊断回调
// 返回: error 参数、取消或写入错误
func renderSceneToSVGCore(ctx context.Context, page *PageScene, w io.Writer, opts SVGOptions, fonts *fontCatalog, warn WarningFunc) error {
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
		return fmt.Errorf("ooxgo: empty page dimensions")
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
		sw.body.WriteString(sw.fmtNum(page.Width))
		sw.body.WriteString(`" height="`)
		sw.body.WriteString(sw.fmtNum(page.Height))
		sw.body.WriteString(`" fill="`)
		sw.body.WriteString(svgHexColor(bg))
		sw.body.WriteByte('"')
		if bg.A < 1-1e-4 {
			sw.body.WriteString(` fill-opacity="`)
			sw.body.WriteString(sw.fmtNum(float64(bg.A)))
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
		sw.body.WriteString(sw.fmtNum(lk.Bounds.Min.X))
		sw.body.WriteString(`" y="`)
		sw.body.WriteString(sw.fmtNum(lk.Bounds.Min.Y))
		sw.body.WriteString(`" width="`)
		sw.body.WriteString(sw.fmtNum(lk.Bounds.Width()))
		sw.body.WriteString(`" height="`)
		sw.body.WriteString(sw.fmtNum(lk.Bounds.Height()))
		sw.body.WriteString(`" fill="none" pointer-events="all"/></a>`)
	}
	bw := bufio.NewWriterSize(w, 32<<10)
	_, _ = bw.WriteString(`<svg xmlns="http://www.w3.org/2000/svg" width="`)
	_, _ = bw.WriteString(sw.fmtNum(page.Width))
	_, _ = bw.WriteString(`pt" height="`)
	_, _ = bw.WriteString(sw.fmtNum(page.Height))
	_, _ = bw.WriteString(`pt" viewBox="0 0 `)
	_, _ = bw.WriteString(sw.fmtNum(page.Width))
	_ = bw.WriteByte(' ')
	_, _ = bw.WriteString(sw.fmtNum(page.Height))
	_, _ = bw.WriteString(`">`)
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
	w := t.Width
	if w <= 0 {
		if fonts != nil && t.Text != "" {
			w = fonts.measureTextWithWeight(t.FontFamily, t.Weight, t.Bold, t.Italic, size, t.Text)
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
				if el.Text.Vertical && (el.Text.VerticalMode == "vert" || el.Text.VerticalMode == "vert270") {
					var rm gfxgo.Matrix
					if el.Text.VerticalMode == "vert" {
						rm = gfxgo.Translate(el.Text.X+el.Text.Height, el.Text.Y).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-el.Text.X, -el.Text.Y))
					} else {
						rm = gfxgo.Translate(el.Text.X, el.Text.Y+el.Text.Width).Mul(gfxgo.Rotate(-math.Pi * 0.5)).Mul(gfxgo.Translate(-el.Text.X, -el.Text.Y))
					}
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
			sub := estimateElementsBounds(elems[i+1:endIdx], fonts)
			if el.Group != nil {
				sub = transformRectBounds(sub, el.Group.Matrix)
			}
			addRect(sub)
			i = endIdx
		}
	}
	return out
}

// FilterMargin 返回视觉效果滤镜所需邻域像素边距以保证跨瓦片渲染一致性
// 返回: int 邻域扩展边距像素数
func (f *sceneEffectFilter) FilterMargin() int {
	return f.margin
}

// Apply 对离屏预乘RGBA8表面执行高斯模糊、外阴影、内阴影、外发光或柔边后处理
// 入参: ctx 取消Context, src 输入离屏预乘RGBA8表面
// 返回: *gfxgo.Surface 滤镜处理后的输出表面, error 取消或表面分配错误
func (f *sceneEffectFilter) Apply(ctx context.Context, src *gfxgo.Surface) (*gfxgo.Surface, error) {
	if src == nil || src.Width <= 0 || src.Height <= 0 {
		return src, nil
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	w, h := src.Width, src.Height
	n := w * h
	if f.mode == effectFilterBlur {
		if f.radiusPx <= 0 {
			return src, nil
		}
		return boxBlurRGBA3Pass(src, f.radiusPx)
	}
	alpha := make([]uint8, n)
	for y := 0; y < h; y++ {
		row := src.Data[y*src.Stride:]
		base := y * w
		for x := 0; x < w; x++ {
			alpha[base+x] = row[x*4+3]
		}
	}
	dst, err := gfxgo.NewSurface(w, h, gfxgo.PixelRGBA8Premul, src.Space)
	if err != nil {
		return nil, err
	}
	switch f.mode {
	case effectFilterShadow, effectFilterGlow:
		blurred := boxBlurAlpha3Pass(alpha, w, h, f.radiusPx)
		cr := clamp01(float64(f.color.R))
		cg := clamp01(float64(f.color.G))
		cb := clamp01(float64(f.color.B))
		ca := clamp01(float64(f.color.A))
		boost := 1.0
		if f.mode == effectFilterGlow {
			boost = 1.45
		}
		for y := 0; y < h; y++ {
			dRow := dst.Data[y*dst.Stride:]
			base := y * w
			for x := 0; x < w; x++ {
				bv := float64(blurred[base+x]) / 255.0 * boost
				if bv > 1 {
					bv = 1
				}
				oa := bv * ca
				if oa <= 1e-5 {
					continue
				}
				do := x * 4
				dRow[do] = uint8(math.Round(cr * oa * 255.0))
				dRow[do+1] = uint8(math.Round(cg * oa * 255.0))
				dRow[do+2] = uint8(math.Round(cb * oa * 255.0))
				dRow[do+3] = uint8(math.Round(oa * 255.0))
			}
		}
		return dst, nil
	case effectFilterSoftEdge:
		blurred := boxBlurAlpha3Pass(alpha, w, h, f.radiusPx)
		for y := 0; y < h; y++ {
			sRow := src.Data[y*src.Stride:]
			dRow := dst.Data[y*dst.Stride:]
			base := y * w
			for x := 0; x < w; x++ {
				sa := int(alpha[base+x])
				if sa == 0 {
					continue
				}
				ba := int(blurred[base+x])
				soft := ba*2 - 255
				if soft <= 0 {
					continue
				}
				if soft > 255 {
					soft = 255
				}
				oa := (sa*soft + 127) / 255
				if oa <= 0 {
					continue
				}
				do := x * 4
				dRow[do] = uint8((int(sRow[do])*oa + sa/2) / sa)
				dRow[do+1] = uint8((int(sRow[do+1])*oa + sa/2) / sa)
				dRow[do+2] = uint8((int(sRow[do+2])*oa + sa/2) / sa)
				dRow[do+3] = uint8(oa)
			}
		}
		return dst, nil
	case effectFilterInnerShadow:
		invShift := make([]uint8, n)
		for y := 0; y < h; y++ {
			sy := y - f.offsetY
			base := y * w
			for x := 0; x < w; x++ {
				sx := x - f.offsetX
				if sx >= 0 && sx < w && sy >= 0 && sy < h {
					invShift[base+x] = 255 - alpha[sy*w+sx]
				} else {
					invShift[base+x] = 255
				}
			}
		}
		blurredInv := boxBlurAlpha3Pass(invShift, w, h, f.radiusPx)
		cr := clamp01(float64(f.color.R))
		cg := clamp01(float64(f.color.G))
		cb := clamp01(float64(f.color.B))
		ca := clamp01(float64(f.color.A))
		for y := 0; y < h; y++ {
			sRow := src.Data[y*src.Stride:]
			dRow := dst.Data[y*dst.Stride:]
			base := y * w
			for x := 0; x < w; x++ {
				so := x * 4
				sa := float64(alpha[base+x]) / 255.0
				if sa <= 1e-5 {
					continue
				}
				shA := (float64(blurredInv[base+x]) / 255.0) * ca
				invSh := 1.0 - shA
				sr := float64(sRow[so]) / 255.0
				sg := float64(sRow[so+1]) / 255.0
				sb := float64(sRow[so+2]) / 255.0
				or := cr*shA*sa + sr*invSh
				og := cg*shA*sa + sg*invSh
				ob := cb*shA*sa + sb*invSh
				dRow[so] = uint8(math.Round(clamp01(or) * 255.0))
				dRow[so+1] = uint8(math.Round(clamp01(og) * 255.0))
				dRow[so+2] = uint8(math.Round(clamp01(ob) * 255.0))
				dRow[so+3] = sRow[so+3]
			}
		}
		return dst, nil
	}
	return src, nil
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

// Fork 克隆共享只读Reader、字体目录与图像解码缓存的并发安全工作渲染器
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
	opts := r.opts
	fonts := r.fonts
	imgCache := r.imgCache
	r.mu.Unlock()
	if closed || rd == nil || rd.isClosed() {
		return nil, os.ErrClosed
	}
	return &Renderer{
		reader:     rd,
		opts:       opts,
		fonts:      fonts,
		imgCache:   imgCache,
		pngEncoder: gfxgo.NewPNGEncoder(),
	}, nil
}

// PageCount 返回当前文档总页数
// 入参: ctx 取消Context
// 返回: int 文档总页数, error 关闭、取消或解析错误
func (r *Renderer) PageCount(ctx context.Context) (int, error) {
	rd, _, _, err := r.state()
	if err != nil {
		return 0, err
	}
	return rd.PageCount(ctx)
}

// PageSize 返回指定0基页码的逻辑页面宽高（单位pt）
// 入参: ctx 取消Context, index 0基页码索引
// 返回: float64 页面宽度pt, float64 页面高度pt, error 关闭、越界或取消错误
func (r *Renderer) PageSize(ctx context.Context, index int) (float64, float64, error) {
	rd, _, _, err := r.state()
	if err != nil {
		return 0, 0, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, 0, err
	}
	return rd.provider.pageSize(ctx, index)
}

// PageScene 构建并返回指定0基页码的统一矢量语义场景
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *PageScene 单页统一矢量语义场景, error 关闭、越界、取消或构建错误
func (r *Renderer) PageScene(ctx context.Context, index int) (*PageScene, error) {
	rd, fonts, _, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return rd.provider.pageScene(ctx, index, fonts)
}

// PageText 提取并返回指定0基页码的结构化页面文本与定位片段
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *PageText 结构化页面文本, error 关闭、越界、取消或提取错误
func (r *Renderer) PageText(ctx context.Context, index int) (*PageText, error) {
	scene, err := r.PageScene(ctx, index)
	if err != nil {
		return nil, err
	}
	return scene.ExtractPageText(), nil
}

// RenderPage 使用默认渲染选项将指定页码光栅化为*image.RGBA图像
// 入参: ctx 取消Context, index 0基页码索引
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) RenderPage(ctx context.Context, index int) (*image.RGBA, error) {
	rd, fonts, imgCache, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	page, err := rd.provider.pageScene(ctx, index, fonts)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACore(ctx, page, r.opts, fonts, r.effectiveWarning(r.opts.Warning, fonts), imgCache)
}

// RenderPageWithOptions 使用覆盖渲染选项将指定页码光栅化为*image.RGBA图像（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消Context, index 0基页码索引, opts 覆盖渲染选项
// 返回: *image.RGBA 光栅化像素图像, error 关闭、越界、取消或渲染错误
func (r *Renderer) RenderPageWithOptions(ctx context.Context, index int, opts RenderOptions) (*image.RGBA, error) {
	rd, baseFonts, imgCache, err := r.state()
	if err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	effOpts := r.mergeOptions(opts)
	fonts, warn := r.fontsFor(opts, baseFonts)
	page, err := rd.provider.pageScene(ctx, index, fonts)
	if err != nil {
		return nil, err
	}
	return renderSceneToRGBACore(ctx, page, effOpts, fonts, warn, imgCache)
}

// RenderPagePNG 将指定页码分带流式渲染并直连无损PNG编码器写入输出流
// 入参: ctx 取消Context, index 0基页码索引, w 目标PNG输出流
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPagePNG(ctx context.Context, index int, w io.Writer) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, fonts, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, err := rd.provider.pageScene(ctx, index, fonts)
	if err != nil {
		return err
	}
	r.mu.Lock()
	enc := r.pngEncoder
	opts := r.opts
	r.mu.Unlock()
	return renderSceneToPNGCore(ctx, page, w, opts, fonts, r.effectiveWarning(opts.Warning, fonts), imgCache, enc)
}

// RenderPagePNGWithOptions 使用覆盖渲染选项将指定页码分带流式渲染并编码为无损PNG写入输出流（非零字段覆盖默认配置，零值字段继承构造时默认配置）
// 入参: ctx 取消Context, index 0基页码索引, w 目标PNG输出流, opts 覆盖渲染选项
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPagePNGWithOptions(ctx context.Context, index int, w io.Writer, opts RenderOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, baseFonts, imgCache, err := r.state()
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
	page, err := rd.provider.pageScene(ctx, index, fonts)
	if err != nil {
		return err
	}
	r.mu.Lock()
	enc := r.pngEncoder
	r.mu.Unlock()
	return renderSceneToPNGCore(ctx, page, w, effOpts, fonts, warn, imgCache, enc)
}

// RenderPageJPEG 将指定页码分带流式渲染并直连白底JPEG编码器写入输出流
// 入参: ctx 取消Context, index 0基页码索引, w 目标JPEG输出流, quality JPEG压缩质量(1..100，非正值采用默认值)
// 返回: error 参数、关闭、越界、取消、渲染或写入错误
func (r *Renderer) RenderPageJPEG(ctx context.Context, index int, w io.Writer, quality int) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, fonts, imgCache, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	page, err := rd.provider.pageScene(ctx, index, fonts)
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
	rd, baseFonts, imgCache, err := r.state()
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
	page, err := rd.provider.pageScene(ctx, index, fonts)
	if err != nil {
		return err
	}
	return renderSceneToJPEGCore(ctx, page, w, quality, effOpts, fonts, warn, imgCache)
}

// RenderPageSVG 将指定页码导出为高精度标准矢量SVG写入输出流
// 入参: ctx 取消Context, index 0基页码索引, w 目标SVG输出流, opts SVG导出选项
// 返回: error 参数、关闭、越界、取消或导出写入错误
func (r *Renderer) RenderPageSVG(ctx context.Context, index int, w io.Writer, opts SVGOptions) error {
	if w == nil {
		return fmt.Errorf("%w: nil output writer", ErrNilArgument)
	}
	rd, baseFonts, _, err := r.state()
	if err != nil {
		return err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	fonts, warn := r.fontsForSVG(opts, baseFonts)
	page, err := rd.provider.pageScene(ctx, index, fonts)
	if err != nil {
		return err
	}
	return renderSceneToSVGCore(ctx, page, w, opts, fonts, warn)
}

// state 校验渲染器与底层阅读器状态并返回共享只读组件
// 返回: *Reader 底层阅读器, *fontCatalog 字体目录, *renderImageCache 共享图像缓存, error 空接收者或已关闭错误
func (r *Renderer) state() (*Reader, *fontCatalog, *renderImageCache, error) {
	if r == nil {
		return nil, nil, nil, fmt.Errorf("%w: nil renderer", ErrNilArgument)
	}
	r.mu.Lock()
	closed := r.closed
	rd := r.reader
	fonts := r.fonts
	imgCache := r.imgCache
	r.mu.Unlock()
	if closed || rd == nil || rd.isClosed() {
		return nil, nil, nil, os.ErrClosed
	}
	return rd, fonts, imgCache, nil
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

// loadBitmap 并发安全地按内容摘要解码并缓存光栅位图及gfxgo表面
// 入参: data 位图原始编码字节
// 返回: *cachedBitmap 解码并缓存的位图条目, error 解码或表面创建错误
func (c *renderImageCache) loadBitmap(data []byte) (*cachedBitmap, error) {
	sum := sha256.Sum256(data)
	c.mu.RLock()
	if bm, ok := c.bitmaps[sum]; ok {
		c.mu.RUnlock()
		return bm, nil
	}
	c.mu.RUnlock()
	rgba, info, err := baseimg.Decode(data)
	if err != nil {
		return nil, err
	}
	surf, err := gfxgo.SurfaceFromRGBA(rgba, gfxgo.SRGB())
	if err != nil {
		return nil, err
	}
	bm := &cachedBitmap{rgba: rgba, surf: surf, format: info.Format}
	c.mu.Lock()
	if old, ok := c.bitmaps[sum]; ok {
		c.mu.Unlock()
		return old, nil
	}
	c.bitmaps[sum] = bm
	c.mu.Unlock()
	return bm, nil
}

// loadBitmapWithEffects 并发安全地加载并缓存施加像素色彩特效后的位图与gfxgo表面
// 入参: data 位图原始编码字节, eff 图像色彩特效配置
// 返回: *cachedBitmap 特效处理并缓存的位图条目, error 解码错误
func (c *renderImageCache) loadBitmapWithEffects(data []byte, eff *SceneImageEffects) (*cachedBitmap, error) {
	base, err := c.loadBitmap(data)
	if err != nil || !hasPixelImageEffects(eff) {
		return base, err
	}
	key := effectBitmapKey{sum: sha256.Sum256(data), eff: hashImageEffects(eff)}
	c.mu.RLock()
	if cached, ok := c.effectBitmaps[key]; ok {
		c.mu.RUnlock()
		return cached, nil
	}
	c.mu.RUnlock()
	processed := applyImageColorEffects(base.rgba, eff)
	surf, err := gfxgo.SurfaceFromRGBA(processed, gfxgo.SRGB())
	if err != nil {
		return base, nil
	}
	entry := &cachedBitmap{rgba: processed, surf: surf, format: base.format}
	c.mu.Lock()
	if old, ok := c.effectBitmaps[key]; ok {
		c.mu.Unlock()
		return old, nil
	}
	c.effectBitmaps[key] = entry
	c.mu.Unlock()
	return entry, nil
}

// loadPatternSurface 并发安全地按图案名称与前背景色构造并缓存8x8标准DrawingML图案表面
// 入参: pattern 预置图案名称, fg 前景色, bg 背景色
// 返回: *gfxgo.Surface 8x8预乘图案表面，创建失败返回nil
func (c *renderImageCache) loadPatternSurface(pattern string, fg, bg gfxgo.Color) *gfxgo.Surface {
	key := patternCacheKey{pattern: pattern, fg: packColorRGBA8(fg), bg: packColorRGBA8(bg)}
	c.mu.RLock()
	if surf, ok := c.patterns[key]; ok {
		c.mu.RUnlock()
		return surf
	}
	c.mu.RUnlock()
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
	c.patterns[key] = surf
	c.mu.Unlock()
	return surf
}

// loadSVG 并发安全地按内容摘要与字体目录解析并缓存嵌入式SVG文档与桥接字体轮廓的场景
// 入参: ctx 取消Context, data SVG原始字节, fonts 文本转轮廓采用的字体目录
// 返回: *cachedSVGDoc 解析并缓存的SVG条目, error 解析或构建错误
func (c *renderImageCache) loadSVG(ctx context.Context, data []byte, fonts *fontCatalog) (*cachedSVGDoc, error) {
	key := svgCacheKey{sum: sha256.Sum256(data), fonts: fonts}
	c.mu.RLock()
	if cached, ok := c.svgs[key]; ok {
		c.mu.RUnlock()
		return cached, nil
	}
	c.mu.RUnlock()
	decOpts := svg.DecodeOptions{ResolveText: makeSVGTextResolver(fonts)}
	doc, err := svg.Parse(ctx, bytes.NewReader(data), decOpts)
	if err != nil {
		return nil, err
	}
	scene, err := doc.BuildScene(ctx, decOpts)
	if err != nil {
		return nil, err
	}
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
	entry := &cachedSVGDoc{scene: scene, w: w, h: h}
	c.mu.Lock()
	if old, ok := c.svgs[key]; ok {
		c.mu.Unlock()
		return old, nil
	}
	c.svgs[key] = entry
	c.mu.Unlock()
	return entry, nil
}

// writeElements 递归序列化SceneElement切片到SVG正文与defs定义区
// 入参: ctx 取消Context, elems 场景元素切片
// 返回: error Context取消错误
func (w *svgSceneWriter) writeElements(ctx context.Context, elems []SceneElement) error {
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
			if el.Group != nil && hasActiveEffects(el.Group.Effects) && (el.Group.Effects.Reflection != nil || hasScaledOuterShadow(el.Group.Effects)) {
				endIdx := findMatchingGroupPop(elems, i)
				subElems := elems[i+1 : endIdx]
				localB := estimateElementsBounds(subElems, w.fonts)
				worldB := transformRectBounds(localB, el.Group.Matrix)
				w.writeWithSVGEffects(el.Group.Effects, el.Group.Matrix, worldB, 0, func() {
					w.body.WriteString(`<g`)
					if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
						w.body.WriteString(` opacity="`)
						w.body.WriteString(w.fmtNum(el.Group.Opacity))
						w.body.WriteByte('"')
					}
					w.writeMatrixAttr(&w.body, el.Group.Matrix)
					w.body.WriteByte('>')
					if err := w.writeElements(ctx, subElems); err != nil && w.ctxErr == nil {
						w.ctxErr = err
					}
					w.body.WriteString(`</g>`)
				})
				i = endIdx
				continue
			}
			w.body.WriteString(`<g`)
			if el.Group != nil {
				if el.Group.Opacity > 0 && el.Group.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.body.WriteString(w.fmtNum(el.Group.Opacity))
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

// fmtNum 按配置小数精度将浮点数紧凑格式化为无冗余尾零字符串
// 入参: v 待格式化浮点数值
// 返回: string 紧凑十进制数值字符串
func (w *svgSceneWriter) fmtNum(v float64) string {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return "0"
	}
	if math.Abs(v) < 1e-9 {
		return "0"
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
		return "0"
	}
	return string(b)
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
	dst.WriteString(w.fmtNum(p[0]))
	dst.WriteByte(' ')
	dst.WriteString(w.fmtNum(p[1]))
	dst.WriteByte(' ')
	dst.WriteString(w.fmtNum(p[2]))
	dst.WriteByte(' ')
	dst.WriteString(w.fmtNum(p[3]))
	dst.WriteByte(' ')
	dst.WriteString(w.fmtNum(p[4]))
	dst.WriteByte(' ')
	dst.WriteString(w.fmtNum(p[5]))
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
			dst.WriteString(w.fmtNum(seg.P0.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P0.Y))
		case gfxgo.VerbLine:
			sep()
			dst.WriteByte('L')
			dst.WriteString(w.fmtNum(seg.P0.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P0.Y))
		case gfxgo.VerbQuad:
			sep()
			dst.WriteByte('Q')
			dst.WriteString(w.fmtNum(seg.P0.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P0.Y))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P1.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P1.Y))
		case gfxgo.VerbCubic:
			sep()
			dst.WriteByte('C')
			dst.WriteString(w.fmtNum(seg.P0.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P0.Y))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P1.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P1.Y))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P2.X))
			dst.WriteByte(' ')
			dst.WriteString(w.fmtNum(seg.P2.Y))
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

// writeSVGFilterOpenTag 写入filter起始标签，零宽或零高对象自动采用filterUnits="userSpaceOnUse"防止裁切消失
// 入参: id 滤镜唯一ID, eff 视觉效果集合, bounds 目标对象包围盒, strokePad 描边基础边距
func (w *svgSceneWriter) writeSVGFilterOpenTag(id string, eff *SceneEffects, bounds gfxgo.Rect, strokePad float64) {
	w.defs.WriteString(`<filter id="`)
	w.defs.WriteString(id)
	if svgBoundsNeedsUserSpaceFilter(bounds) {
		pad := svgFilterPadding(eff, strokePad)
		x0 := bounds.Min.X - pad
		y0 := bounds.Min.Y - pad
		fw := (bounds.Max.X - bounds.Min.X) + pad*2
		fh := (bounds.Max.Y - bounds.Min.Y) + pad*2
		w.defs.WriteString(`" filterUnits="userSpaceOnUse" x="`)
		w.defs.WriteString(w.fmtNum(x0))
		w.defs.WriteString(`" y="`)
		w.defs.WriteString(w.fmtNum(y0))
		w.defs.WriteString(`" width="`)
		w.defs.WriteString(w.fmtNum(fw))
		w.defs.WriteString(`" height="`)
		w.defs.WriteString(w.fmtNum(fh))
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
	w.defs.WriteString(w.fmtNum(math.Max(sh.Blur*0.5, 0)))
	w.defs.WriteString(`" result="shBlur"/><feFlood flood-color="`)
	w.defs.WriteString(svgHexColor(sh.Color))
	w.defs.WriteString(`" flood-opacity="`)
	w.defs.WriteString(w.fmtNum(float64(sh.Color.A)))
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
		w.defs.WriteString(w.fmtNum(r))
		w.defs.WriteString(`" result="seErode"/><feGaussianBlur in="seErode" stdDeviation="`)
		w.defs.WriteString(w.fmtNum(r))
		w.defs.WriteString(`" result="seBlur"/><feComposite in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`" in2="seBlur" operator="in" result="soft"/>`)
		curIn = "soft"
	}
	if eff.Blur != nil && eff.Blur.Radius > 0 {
		w.defs.WriteString(`<feGaussianBlur in="`)
		w.defs.WriteString(curIn)
		w.defs.WriteString(`" stdDeviation="`)
		w.defs.WriteString(w.fmtNum(eff.Blur.Radius * 0.5))
		w.defs.WriteString(`" result="blur"/>`)
		curIn = "blur"
	}
	mergeNodes := make([]string, 0, 3)
	if sh := eff.OuterShadow; sh != nil {
		rad := sh.Dir * math.Pi / 180.0
		dx := sh.Dist * math.Cos(rad)
		dy := sh.Dist * math.Sin(rad)
		w.defs.WriteString(`<feGaussianBlur in="SourceAlpha" stdDeviation="`)
		w.defs.WriteString(w.fmtNum(math.Max(sh.Blur*0.5, 0)))
		w.defs.WriteString(`" result="shBlur"/><feOffset in="shBlur" dx="`)
		w.defs.WriteString(w.fmtNum(dx))
		w.defs.WriteString(`" dy="`)
		w.defs.WriteString(w.fmtNum(dy))
		w.defs.WriteString(`" result="shOff"/><feFlood flood-color="`)
		w.defs.WriteString(svgHexColor(sh.Color))
		w.defs.WriteString(`" flood-opacity="`)
		w.defs.WriteString(w.fmtNum(float64(sh.Color.A)))
		w.defs.WriteString(`" result="shCol"/><feComposite in="shCol" in2="shOff" operator="in" result="shOut"/>`)
		mergeNodes = append(mergeNodes, "shOut")
	}
	if gl := eff.Glow; gl != nil && gl.Radius > 0 {
		w.defs.WriteString(`<feGaussianBlur in="SourceAlpha" stdDeviation="`)
		w.defs.WriteString(w.fmtNum(gl.Radius * 0.5))
		w.defs.WriteString(`" result="glBlur"/><feFlood flood-color="`)
		w.defs.WriteString(svgHexColor(gl.Color))
		w.defs.WriteString(`" flood-opacity="`)
		w.defs.WriteString(w.fmtNum(float64(gl.Color.A)))
		w.defs.WriteString(`" result="glCol"/><feComposite in="glCol" in2="glBlur" operator="in" result="glOut"/>`)
		mergeNodes = append(mergeNodes, "glOut")
	}
	if is := eff.InnerShadow; is != nil {
		rad := is.Dir * math.Pi / 180.0
		dx := is.Dist * math.Cos(rad)
		dy := is.Dist * math.Sin(rad)
		w.defs.WriteString(`<feOffset in="SourceAlpha" dx="`)
		w.defs.WriteString(w.fmtNum(dx))
		w.defs.WriteString(`" dy="`)
		w.defs.WriteString(w.fmtNum(dy))
		w.defs.WriteString(`" result="isOff"/><feGaussianBlur in="isOff" stdDeviation="`)
		w.defs.WriteString(w.fmtNum(math.Max(is.Blur*0.5, 0.5)))
		w.defs.WriteString(`" result="isBlur"/><feComposite in="SourceAlpha" in2="isBlur" operator="out" result="isMask"/><feFlood flood-color="`)
		w.defs.WriteString(svgHexColor(is.Color))
		w.defs.WriteString(`" flood-opacity="`)
		w.defs.WriteString(w.fmtNum(float64(is.Color.A)))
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
		shMat, _ := computeShadowTransformMatrix(sh, worldBounds, matrixScale(localMat))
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
		sy := math.Abs(rf.ScaleY)
		if sy <= 0 {
			sy = 1
		}
		distScale := matrixScale(localMat)
		reflTop := worldBounds.Max.Y + rf.Dist*distScale
		reflH := worldBounds.Height() * sy
		reflBot := reflTop + reflH
		rgID := w.allocID("rg")
		w.defs.WriteString(`<linearGradient id="`)
		w.defs.WriteString(rgID)
		w.defs.WriteString(`" gradientUnits="userSpaceOnUse" x1="`)
		w.defs.WriteString(w.fmtNum(worldBounds.Min.X))
		w.defs.WriteString(`" y1="`)
		w.defs.WriteString(w.fmtNum(reflTop))
		w.defs.WriteString(`" x2="`)
		w.defs.WriteString(w.fmtNum(worldBounds.Min.X))
		w.defs.WriteString(`" y2="`)
		w.defs.WriteString(w.fmtNum(reflBot))
		w.defs.WriteString(`"><stop offset="0%" stop-color="#ffffff" stop-opacity="`)
		w.defs.WriteString(w.fmtNum(clamp01(rf.StartAlpha)))
		w.defs.WriteString(`"/><stop offset="100%" stop-color="#ffffff" stop-opacity="`)
		w.defs.WriteString(w.fmtNum(clamp01(rf.EndAlpha)))
		w.defs.WriteString(`"/></linearGradient>`)
		rmID := w.allocID("rm")
		w.defs.WriteString(`<mask id="`)
		w.defs.WriteString(rmID)
		w.defs.WriteString(`" maskUnits="userSpaceOnUse" x="`)
		w.defs.WriteString(w.fmtNum(worldBounds.Min.X - 2))
		w.defs.WriteString(`" y="`)
		w.defs.WriteString(w.fmtNum(reflTop - 2))
		w.defs.WriteString(`" width="`)
		w.defs.WriteString(w.fmtNum(worldBounds.Width() + 4))
		w.defs.WriteString(`" height="`)
		w.defs.WriteString(w.fmtNum(reflH + 4))
		w.defs.WriteString(`"><rect x="`)
		w.defs.WriteString(w.fmtNum(worldBounds.Min.X - 2))
		w.defs.WriteString(`" y="`)
		w.defs.WriteString(w.fmtNum(reflTop - 2))
		w.defs.WriteString(`" width="`)
		w.defs.WriteString(w.fmtNum(worldBounds.Width() + 4))
		w.defs.WriteString(`" height="`)
		w.defs.WriteString(w.fmtNum(reflH + 4))
		w.defs.WriteString(`" fill="url(#`)
		w.defs.WriteString(rgID)
		w.defs.WriteString(`)"/></mask>`)
		rblID := ""
		if rf.Blur > 0 {
			rblID = w.allocID("rf")
			w.defs.WriteString(`<filter id="`)
			w.defs.WriteString(rblID)
			w.defs.WriteString(`" x="-40%" y="-40%" width="180%" height="180%"><feGaussianBlur in="SourceGraphic" stdDeviation="`)
			w.defs.WriteString(w.fmtNum(rf.Blur * 0.5))
			w.defs.WriteString(`"/></filter>`)
		}
		flipMat := gfxgo.Translate(0, reflTop).Mul(gfxgo.Scale(1, -sy)).Mul(gfxgo.Translate(0, -worldBounds.Max.Y))
		w.body.WriteString(`<g mask="url(#`)
		w.body.WriteString(rmID)
		w.body.WriteString(`)"`)
		if rblID != "" {
			w.body.WriteString(` filter="url(#`)
			w.body.WriteString(rblID)
			w.body.WriteString(`)"`)
		}
		w.body.WriteString(`><g`)
		w.writeMatrixAttr(&w.body, flipMat)
		w.body.WriteString(`><use href="#`)
		w.body.WriteString(objID)
		w.body.WriteString(`"/></g></g>`)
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
		w.defs.WriteString(w.fmtNum(p.Start.X))
		w.defs.WriteString(`" y1="`)
		w.defs.WriteString(w.fmtNum(p.Start.Y))
		w.defs.WriteString(`" x2="`)
		w.defs.WriteString(w.fmtNum(p.End.X))
		w.defs.WriteString(`" y2="`)
		w.defs.WriteString(w.fmtNum(p.End.Y))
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
		w.defs.WriteString(w.fmtNum(p.End.X))
		w.defs.WriteString(`" cy="`)
		w.defs.WriteString(w.fmtNum(p.End.Y))
		w.defs.WriteString(`" fx="`)
		w.defs.WriteString(w.fmtNum(p.Start.X))
		w.defs.WriteString(`" fy="`)
		w.defs.WriteString(w.fmtNum(p.Start.Y))
		w.defs.WriteString(`" r="`)
		w.defs.WriteString(w.fmtNum(r))
		w.defs.WriteByte('"')
		if p.StartRadius > 0 {
			w.defs.WriteString(` fr="`)
			w.defs.WriteString(w.fmtNum(p.StartRadius))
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
		if w.fallbackDPI > 0 && w.opts.EmbedImages {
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
		w.defs.WriteString(w.fmtNum(x1))
		w.defs.WriteString(`" y1="`)
		w.defs.WriteString(w.fmtNum(y1))
		w.defs.WriteString(`" x2="`)
		w.defs.WriteString(w.fmtNum(x2))
		w.defs.WriteString(`" y2="`)
		w.defs.WriteString(w.fmtNum(y2))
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
		if w.fallbackDPI > 0 && w.opts.EmbedImages {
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
		w.defs.WriteString(w.fmtNum(cx))
		w.defs.WriteString(`" cy="`)
		w.defs.WriteString(w.fmtNum(cy))
		w.defs.WriteString(`" r="`)
		w.defs.WriteString(w.fmtNum(r))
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
			w.defs.WriteString(svgHexColor(p.BgColor))
			w.defs.WriteByte('"')
			if p.BgColor.A < 1-1e-4 {
				w.defs.WriteString(` fill-opacity="`)
				w.defs.WriteString(w.fmtNum(float64(p.BgColor.A)))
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
					d.WriteString(strconv.Itoa(x))
					d.WriteByte(' ')
					d.WriteString(strconv.Itoa(y))
					d.WriteString("h1v1h-1z")
				}
			}
		}
		if d.Len() > 0 && p.Color.A > 1e-4 {
			w.defs.WriteString(`<path d="`)
			w.defs.Write(d.Bytes())
			w.defs.WriteString(`" fill="`)
			w.defs.WriteString(svgHexColor(p.Color))
			w.defs.WriteByte('"')
			if p.Color.A < 1-1e-4 {
				w.defs.WriteString(` fill-opacity="`)
				w.defs.WriteString(w.fmtNum(float64(p.Color.A)))
				w.defs.WriteByte('"')
			}
			w.defs.WriteString(`/>`)
		}
		w.defs.WriteString(`</pattern>`)
		return "url(#" + id + ")", 1
	case ScenePaintImage:
		if !w.opts.EmbedImages || len(p.ImageData) == 0 {
			return "none", 0
		}
		payload, mime := w.encodeImagePayload(p.ImageData, p.ImageFormat, p.ImageEffects)
		if mime == "" {
			return "none", 0
		}
		b := p.Bounds
		if b.Empty() {
			b = gfxgo.RectXYWH(0, 0, 64, 64)
		}
		id := w.allocID("p")
		w.defs.WriteString(`<pattern id="`)
		w.defs.WriteString(id)
		w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
		w.defs.WriteString(w.fmtNum(b.Min.X))
		w.defs.WriteString(`" y="`)
		w.defs.WriteString(w.fmtNum(b.Min.Y))
		w.defs.WriteString(`" width="`)
		w.defs.WriteString(w.fmtNum(b.Width()))
		w.defs.WriteString(`" height="`)
		w.defs.WriteString(w.fmtNum(b.Height()))
		w.defs.WriteString(`"><image width="`)
		w.defs.WriteString(w.fmtNum(b.Width()))
		w.defs.WriteString(`" height="`)
		w.defs.WriteString(w.fmtNum(b.Height()))
		w.defs.WriteString(`" preserveAspectRatio="none" href="data:`)
		w.defs.WriteString(mime)
		w.defs.WriteString(`;base64,`)
		w.defs.WriteString(base64.StdEncoding.EncodeToString(payload))
		w.defs.WriteString(`"/></pattern>`)
		return "url(#" + id + ")", 1
	default:
		return "none", 0
	}
}

// rasterizePaintFallbackPattern 按FallbackDPI将非原生SVG画刷光栅化为内嵌PNG图案定义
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
	rec.Fill(pb.Build(), gfxgo.FillNonZero, scenePaintToGFX(p, nil))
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
	var pngBuf bytes.Buffer
	if err := png.Encode(&pngBuf, rgba); err != nil {
		if w.warning != nil {
			w.warning(Diagnostic{Stage: "svg", Code: "fallbackRasterFailed", Message: err.Error()})
		}
		return "", false
	}
	id := w.allocID("p")
	w.defs.WriteString(`<pattern id="`)
	w.defs.WriteString(id)
	w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
	w.defs.WriteString(w.fmtNum(b.Min.X))
	w.defs.WriteString(`" y="`)
	w.defs.WriteString(w.fmtNum(b.Min.Y))
	w.defs.WriteString(`" width="`)
	w.defs.WriteString(w.fmtNum(b.Width()))
	w.defs.WriteString(`" height="`)
	w.defs.WriteString(w.fmtNum(b.Height()))
	w.defs.WriteString(`"><image width="`)
	w.defs.WriteString(w.fmtNum(b.Width()))
	w.defs.WriteString(`" height="`)
	w.defs.WriteString(w.fmtNum(b.Height()))
	w.defs.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
	w.defs.WriteString(base64.StdEncoding.EncodeToString(pngBuf.Bytes()))
	w.defs.WriteString(`"/></pattern>`)
	return "url(#" + id + ")", true
}

// encodeImagePayload 对图像应用可选色彩特效并输出可直接内嵌至SVG的编码字节与MIME类型
// 入参: data 图像原始编码字节, format 图像格式标识, eff 可选图像色彩特效
// 返回: []byte 编码后的图像字节, string 对应的MIME类型（失败时返回空串）
func (w *svgSceneWriter) encodeImagePayload(data []byte, format string, eff *SceneImageEffects) ([]byte, string) {
	if hasPixelImageEffects(eff) {
		rgba, _, err := baseimg.Decode(data)
		if err != nil {
			if w.warning != nil {
				w.warning(Diagnostic{Stage: "svg", Code: "imageDecodeFailed", Message: err.Error()})
			}
			return nil, ""
		}
		processed := applyImageColorEffects(rgba, eff)
		var pngBuf bytes.Buffer
		if err := png.Encode(&pngBuf, processed); err != nil {
			return nil, ""
		}
		return pngBuf.Bytes(), "image/png"
	}
	mime := svgImageMIME(format)
	if mime != "" {
		return data, mime
	}
	rgba, _, err := baseimg.Decode(data)
	if err != nil {
		if w.warning != nil {
			w.warning(Diagnostic{Stage: "svg", Code: "imageDecodeFailed", Message: err.Error()})
		}
		return nil, ""
	}
	var pngBuf bytes.Buffer
	if err := png.Encode(&pngBuf, rgba); err != nil {
		return nil, ""
	}
	return pngBuf.Bytes(), "image/png"
}

// writeGradientStop 向defs写入单个SVG渐变色标节点
// 入参: s 场景渐变色标
func (w *svgSceneWriter) writeGradientStop(s SceneGradientStop) {
	w.defs.WriteString(`<stop offset="`)
	w.defs.WriteString(w.fmtNum(clamp01(s.Offset) * 100.0))
	w.defs.WriteString(`%" stop-color="`)
	w.defs.WriteString(svgHexColor(s.Color))
	w.defs.WriteByte('"')
	if s.Color.A < 1-1e-4 {
		w.defs.WriteString(` stop-opacity="`)
		w.defs.WriteString(w.fmtNum(float64(s.Color.A)))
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
	w.body.WriteString(w.fmtNum(width))
	w.body.WriteByte('"')
	if strokeOp < 1-1e-4 {
		w.body.WriteString(` stroke-opacity="`)
		w.body.WriteString(w.fmtNum(strokeOp))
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
			w.body.WriteString(w.fmtNum(st.MiterLimit))
			w.body.WriteByte('"')
		}
	}
	if len(st.Dash) > 0 {
		w.body.WriteString(` stroke-dasharray="`)
		for i, d := range st.Dash {
			if i > 0 {
				w.body.WriteByte(' ')
			}
			w.body.WriteString(w.fmtNum(d))
		}
		w.body.WriteByte('"')
		if st.DashOffset != 0 {
			w.body.WriteString(` stroke-dashoffset="`)
			w.body.WriteString(w.fmtNum(st.DashOffset))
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
			w.body.WriteString(w.fmtNum(p.Opacity))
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
			w.body.WriteString(w.fmtNum(fillOp))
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
			w.body.WriteString(w.fmtNum(p.Opacity))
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
				w.body.WriteString(w.fmtNum(fillOp))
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
		w.body.WriteString(w.fmtNum(fillOp))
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
		w.body.WriteString(w.fmtNum(p.Opacity))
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
		if t.Vertical && (t.VerticalMode == "vert" || t.VerticalMode == "vert270") {
			var rm gfxgo.Matrix
			if t.VerticalMode == "vert" {
				rm = gfxgo.Translate(t.X+t.Height, t.Y).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
			} else {
				rm = gfxgo.Translate(t.X, t.Y+t.Width).Mul(gfxgo.Rotate(-math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
			}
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
		w.body.WriteString(w.fmtNum(t.X))
		w.body.WriteString(`" y="`)
		w.body.WriteString(w.fmtNum(t.Y))
		w.body.WriteString(`" width="`)
		w.body.WriteString(w.fmtNum(t.Width))
		w.body.WriteString(`" height="`)
		w.body.WriteString(w.fmtNum(t.Height))
		w.body.WriteString(`" fill="`)
		w.body.WriteString(svgHexColor(*t.Background))
		w.body.WriteByte('"')
		if t.Background.A < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.body.WriteString(w.fmtNum(float64(t.Background.A)))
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
	if w.opts.TextAsPath || hasColorGlyph || (t.Text == "" && len(t.Glyphs) > 0) {
		w.writeTextAsPaths(t, size, baseY)
	} else if t.Text != "" {
		fillAttr, fillOp := svgHexColor(t.Color), float64(t.Color.A)
		if t.Fill != nil && t.Fill.Kind != ScenePaintNone {
			fillAttr, fillOp = w.resolveSVGPaint(*t.Fill)
		}
		uStyle := effectiveUnderlineStyle(t)
		hasCustomDecor := (uStyle != "" && uStyle != "single") || t.UnderlineColor != nil || t.DoubleStrike || (t.EmphasisMark != "" && t.EmphasisMark != "none") || (t.Vertical && (uStyle != "" || t.Strikeout))
		isVertRot := t.Vertical && (t.VerticalMode == "vert" || t.VerticalMode == "vert270")
		if isVertRot {
			var rotMat gfxgo.Matrix
			if t.VerticalMode == "vert" {
				rotMat = gfxgo.Translate(t.X+t.Height, t.Y).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
			} else {
				rotMat = gfxgo.Translate(t.X, t.Y+t.Width).Mul(gfxgo.Rotate(-math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
			}
			w.body.WriteString(`<g`)
			w.writeMatrixAttr(&w.body, rotMat)
			w.body.WriteByte('>')
		}
		w.body.WriteString(`<text x="`)
		w.body.WriteString(w.fmtNum(t.X))
		w.body.WriteString(`" y="`)
		w.body.WriteString(w.fmtNum(baseY))
		w.body.WriteString(`" font-size="`)
		w.body.WriteString(w.fmtNum(size))
		w.body.WriteByte('"')
		if t.FontFamily != "" {
			w.body.WriteString(` font-family="`)
			w.writeEscaped(&w.body, svgFontFamilyValue(t.FontFamily, t.Text))
			w.body.WriteByte('"')
		}
		if t.Weight > 0 && t.Weight != 400 {
			w.body.WriteString(` font-weight="`)
			w.body.WriteString(strconv.Itoa(t.Weight))
			w.body.WriteByte('"')
		} else if t.Bold {
			w.body.WriteString(` font-weight="bold"`)
		}
		if t.Italic {
			w.body.WriteString(` font-style="italic"`)
		}
		if t.Vertical && !isVertRot {
			if t.VerticalMode == "wordArtVert" {
				w.body.WriteString(` writing-mode="vertical-rl" text-orientation="upright"`)
			} else {
				w.body.WriteString(` writing-mode="vertical-rl"`)
			}
		}
		if t.CharSpacing != 0 {
			w.body.WriteString(` letter-spacing="`)
			w.body.WriteString(w.fmtNum(t.CharSpacing))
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
			w.body.WriteString(w.fmtNum(fillOp))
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
					w.body.WriteString(w.fmtNum(fillOp))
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
	w.body.WriteString(svgHexColor(sd.color))
	w.body.WriteString(`" stroke-width="`)
	w.body.WriteString(w.fmtNum(sd.width))
	w.body.WriteByte('"')
	if sd.color.A < 1-1e-4 {
		w.body.WriteString(` stroke-opacity="`)
		w.body.WriteString(w.fmtNum(float64(sd.color.A)))
		w.body.WriteByte('"')
	}
	if len(sd.dash) > 0 {
		w.body.WriteString(` stroke-dasharray="`)
		for i, d := range sd.dash {
			if i > 0 {
				w.body.WriteByte(' ')
			}
			w.body.WriteString(w.fmtNum(d))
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
	rotWrap := t.Vertical && (t.VerticalMode == "vert" || t.VerticalMode == "vert270")
	if rotWrap {
		var rotMat gfxgo.Matrix
		if t.VerticalMode == "vert" {
			rotMat = gfxgo.Translate(t.X+t.Height, t.Y).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
		} else {
			rotMat = gfxgo.Translate(t.X, t.Y+t.Width).Mul(gfxgo.Rotate(-math.Pi * 0.5)).Mul(gfxgo.Translate(-t.X, -t.Y))
		}
		w.body.WriteString(`<g`)
		w.writeMatrixAttr(&w.body, rotMat)
		w.body.WriteByte('>')
	}
	tr := buildTextRenderDataWithDPI(t, w.fonts, w.fallbackDPI)
	if !tr.glyphPath.Empty() {
		w.body.WriteString(`<path d="`)
		w.writePathData(&w.body, tr.glyphPath)
		w.body.WriteString(`" fill="`)
		w.body.WriteString(fillAttr)
		w.body.WriteByte('"')
		if fillOp < 1-1e-4 {
			w.body.WriteString(` fill-opacity="`)
			w.body.WriteString(w.fmtNum(fillOp))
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
		w.body.WriteString(w.fmtNum(size * syntheticBoldRatio))
		w.body.WriteString(`" stroke-linejoin="round"`)
		if fillOp < 1-1e-4 {
			w.body.WriteString(` stroke-opacity="`)
			w.body.WriteString(w.fmtNum(fillOp))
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
			w.body.WriteString(w.fmtNum(lOp))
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
			w.body.WriteString(w.fmtNum(fillOp))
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

// writeImage 将位图按data URI嵌入或将EMF/WMF展开为SVG矢量元素（同步支持裁剪、倒影、特效与滤镜）
// 入参: img 场景图像图元
func (w *svgSceneWriter) writeImage(img *SceneImage) {
	if img == nil || len(img.Data) == 0 || img.Bounds.Empty() {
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
	format := strings.ToLower(strings.TrimSpace(img.Format))
	if format == "" {
		format = baseimg.Detect(img.Data)
	}
	fid := w.addEffectFilterDef(img.Effects, img.Bounds, 0)
	if format == "emf" || format == "wmf" {
		drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
		if elems, ok := expandMetafileElements(img.Data, drawRect.Width(), drawRect.Height(), w.fonts); ok && len(elems) > 0 {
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
				w.body.WriteString(w.fmtNum(img.Opacity))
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
	if !w.opts.EmbedImages {
		return
	}
	if img.ImageEffects != nil && img.ImageEffects.Tile {
		if rgba, _, err := baseimg.Decode(img.Data); err == nil {
			tileRGBA := applyImageColorEffects(rgba, img.ImageEffects)
			if img.ImageEffects.TileFlip == "x" || img.ImageEffects.TileFlip == "y" || img.ImageEffects.TileFlip == "xy" {
				tileRGBA = buildFlippedTileRGBA(tileRGBA, img.ImageEffects.TileFlip)
			}
			var pngBuf bytes.Buffer
			if png.Encode(&pngBuf, tileRGBA) == nil {
				sx, sy := img.ImageEffects.TileScaleX, img.ImageEffects.TileScaleY
				if sx <= 0 {
					sx = 1
				}
				if sy <= 0 {
					sy = 1
				}
				tw := math.Max(float64(tileRGBA.Bounds().Dx())*0.75*sx, 1)
				th := math.Max(float64(tileRGBA.Bounds().Dy())*0.75*sy, 1)
				pid := w.allocID("p")
				w.defs.WriteString(`<pattern id="`)
				w.defs.WriteString(pid)
				w.defs.WriteString(`" patternUnits="userSpaceOnUse" x="`)
				w.defs.WriteString(w.fmtNum(img.Bounds.Min.X + img.ImageEffects.TileOffsetX))
				w.defs.WriteString(`" y="`)
				w.defs.WriteString(w.fmtNum(img.Bounds.Min.Y + img.ImageEffects.TileOffsetY))
				w.defs.WriteString(`" width="`)
				w.defs.WriteString(w.fmtNum(tw))
				w.defs.WriteString(`" height="`)
				w.defs.WriteString(w.fmtNum(th))
				w.defs.WriteString(`"><image width="`)
				w.defs.WriteString(w.fmtNum(tw))
				w.defs.WriteString(`" height="`)
				w.defs.WriteString(w.fmtNum(th))
				w.defs.WriteString(`" preserveAspectRatio="none" href="data:image/png;base64,`)
				w.defs.WriteString(base64.StdEncoding.EncodeToString(pngBuf.Bytes()))
				w.defs.WriteString(`"/></pattern>`)
				w.body.WriteString(`<rect x="`)
				w.body.WriteString(w.fmtNum(img.Bounds.Min.X))
				w.body.WriteString(`" y="`)
				w.body.WriteString(w.fmtNum(img.Bounds.Min.Y))
				w.body.WriteString(`" width="`)
				w.body.WriteString(w.fmtNum(img.Bounds.Width()))
				w.body.WriteString(`" height="`)
				w.body.WriteString(w.fmtNum(img.Bounds.Height()))
				w.body.WriteString(`" fill="url(#`)
				w.body.WriteString(pid)
				w.body.WriteString(`)"`)
				if img.Opacity > 0 && img.Opacity < 1-1e-4 {
					w.body.WriteString(` opacity="`)
					w.body.WriteString(w.fmtNum(img.Opacity))
					w.body.WriteByte('"')
				}
				if fid != "" {
					w.body.WriteString(` filter="url(#`)
					w.body.WriteString(fid)
					w.body.WriteString(`)"`)
				}
				w.writeMatrixAttr(&w.body, img.Matrix)
				w.body.WriteString(`/>`)
				return
			}
		}
	}
	payload, mime := w.encodeImagePayload(img.Data, format, img.ImageEffects)
	if mime == "" {
		return
	}
	drawRect, needClip := computeImageCropRect(img.Bounds, img.Crop)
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
	w.body.WriteString(`<image x="`)
	w.body.WriteString(w.fmtNum(drawRect.Min.X))
	w.body.WriteString(`" y="`)
	w.body.WriteString(w.fmtNum(drawRect.Min.Y))
	w.body.WriteString(`" width="`)
	w.body.WriteString(w.fmtNum(drawRect.Width()))
	w.body.WriteString(`" height="`)
	w.body.WriteString(w.fmtNum(drawRect.Height()))
	w.body.WriteString(`" preserveAspectRatio="none" href="data:`)
	w.body.WriteString(mime)
	w.body.WriteString(`;base64,`)
	w.body.WriteString(base64.StdEncoding.EncodeToString(payload))
	w.body.WriteByte('"')
	if img.Opacity > 0 && img.Opacity < 1-1e-4 {
		w.body.WriteString(` opacity="`)
		w.body.WriteString(w.fmtNum(img.Opacity))
		w.body.WriteByte('"')
	}
	if fid != "" {
		w.body.WriteString(` filter="url(#`)
		w.body.WriteString(fid)
		w.body.WriteString(`)"`)
	}
	w.writeMatrixAttr(&w.body, img.Matrix)
	w.body.WriteString(`/>`)
	if needClip {
		w.body.WriteString(`</g>`)
	}
}
