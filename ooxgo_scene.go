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
	"math"
	"strings"
	"sync"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
)

// ScenePaintNone 等常量表示场景着色画刷类型枚举
const (
	// ScenePaintNone 表示无填充或无描边着色
	ScenePaintNone ScenePaintKind = iota
	// ScenePaintSolid 表示纯色着色
	ScenePaintSolid
	// ScenePaintLinear 表示线性渐变着色
	ScenePaintLinear
	// ScenePaintRadial 表示径向渐变着色
	ScenePaintRadial
	// ScenePaintPathGradient 表示矩形或形状路径渐变着色
	ScenePaintPathGradient
	// ScenePaintPattern 表示预置图案平铺着色
	ScenePaintPattern
	// ScenePaintImage 表示图像纹理着色
	ScenePaintImage
	// ScenePaintSweep 表示扫描渐变着色
	ScenePaintSweep
)

// SceneElementPath 等常量表示页面场景图元与状态栈元素类型枚举
const (
	// SceneElementPath 表示矢量路径图元
	SceneElementPath SceneElementKind = iota
	// SceneElementText 表示语义文本图元
	SceneElementText
	// SceneElementImage 表示位图或嵌入矢量图像图元
	SceneElementImage
	// SceneElementClipPush 表示压入矢量裁剪区域
	SceneElementClipPush
	// SceneElementClipPop 表示弹出最近压入的矢量裁剪区域
	SceneElementClipPop
	// SceneElementGroupPush 表示压入透明合成组
	SceneElementGroupPush
	// SceneElementGroupPop 表示弹出最近压入的透明合成组
	SceneElementGroupPop
)

// ScenePaintKind 定义场景填充或描边画刷类型
type ScenePaintKind uint8

// SceneElementKind 定义页面矢量语义场景元素类型
type SceneElementKind uint8

// SceneGradientStop 描述渐变色标的归一化位置与非预乘颜色
type SceneGradientStop struct {
	Offset float64
	Color  gfxgo.Color
}

// SceneImageEffects 描述图片的颜色调节、透明色替换、双色调、现代调色、艺术滤镜与平铺参数
type SceneImageEffects struct {
	AlphaModFix        float64
	HasAlphaMod        bool
	Luminance          float64
	Contrast           float64
	Grayscale          bool
	BiLevel            float64
	HasBiLevel         bool
	ColorFrom          *gfxgo.Color
	ColorTo            *gfxgo.Color
	ColorKeyHigh       *gfxgo.Color
	Duotone            [2]gfxgo.Color
	HasDuotone         bool
	ColorReplace       *gfxgo.Color
	ColorMatrix        *[20]float64
	HasTint            bool
	TintHue            float64
	TintAmt            float64
	HasHSL             bool
	HSLHue             float64
	HSLSat             float64
	HSLLum             float64
	BlurRadius         float64
	BlurGrow           *bool
	FillOverlayBlend   string
	FillOverlayColor   *gfxgo.Color
	HasAlphaBiLevel    bool
	AlphaBiLevel       float64
	AlphaInv           bool
	HasAlphaRepl       bool
	AlphaRepl          float64
	AlphaCeiling       bool
	AlphaFloor         bool
	Brightness         float64
	ImgContrast        float64
	HasBrightContrast  bool
	HasSaturation      bool
	Saturation         float64
	HasColorTemp       bool
	ColorTemp          float64
	HasSharpenSoften   bool
	SharpenSoften      float64
	HasBgRemoval       bool
	BgRemovalRect      gfxgo.Rect
	ArtisticEffect     string
	ArtisticTrans      float64
	ArtisticRadius     float64
	ArtisticAmount     float64
	ArtisticScale      float64
	ArtisticCrackSpace float64
	Tile               bool
	TileScaleX         float64
	TileScaleY         float64
	TileOffsetX        float64
	TileOffsetY        float64
	TileFlip           string
	TileAlign          string
}

// SceneEffect 描述单个阴影、发光、柔边、倒影或模糊视觉效果参数
type SceneEffect struct {
	Blur         float64
	Dist         float64
	Dir          float64
	Radius       float64
	Color        gfxgo.Color
	ScaleX       float64
	ScaleY       float64
	SkewX        float64
	SkewY        float64
	Align        string
	Preset       string
	StartAlpha   float64
	EndAlpha     float64
	StartPos     float64
	EndPos       float64
	HasEndPos    bool
	FadeDir      float64
	RotWithShape *bool
	Grow         *bool
}

// SceneEffects 描述图元或合成组挂载的视觉效果集合
type SceneEffects struct {
	OuterShadow *SceneEffect
	InnerShadow *SceneEffect
	Glow        *SceneEffect
	SoftEdge    *SceneEffect
	Reflection  *SceneEffect
	Blur        *SceneEffect
}

// ScenePaint 描述纯色、线性渐变、径向渐变、扫描渐变、路径渐变、图案与图片画刷
type ScenePaint struct {
	Kind         ScenePaintKind
	Color        gfxgo.Color
	BgColor      gfxgo.Color
	Start        gfxgo.Point
	End          gfxgo.Point
	StartRadius  float64
	Radius       float64
	StartAngle   float64
	EndAngle     float64
	Spread       uint8
	Stops        []SceneGradientStop
	Bounds       gfxgo.Rect
	FillToRect   [4]float64
	PathType     string
	Pattern      string
	ImageData    []byte
	ImageFormat  string
	Tile         bool
	TileScaleX   float64
	TileScaleY   float64
	TileOffsetX  float64
	TileOffsetY  float64
	TileFlip     string
	TileAlign    string
	Crop         gfxgo.Rect
	ImageEffects *SceneImageEffects
	RotWithShape *bool
}

// SceneLineEnd 描述矢量描边起止端点的箭头类型与宽高档位
type SceneLineEnd struct {
	Type   string
	Width  string
	Length string
}

// SceneStroke 描述矢量路径的描边画刷、线宽、端点、连接、虚线、箭头、复合线型与对齐方式
type SceneStroke struct {
	Paint      ScenePaint
	Width      float64
	Cap        gfxgo.LineCap
	Join       gfxgo.LineJoin
	MiterLimit float64
	Dash       []float64
	DashOffset float64
	HeadEnd    *SceneLineEnd
	TailEnd    *SceneLineEnd
	Compound   string
	Align      string
}

// SceneColorGlyphLayer 描述COLR v0/v1彩色字形的单个矢量图层及其颜色、渐变、裁切与合成信息
type SceneColorGlyphLayer struct {
	Outline       gfxgo.Path
	Color         gfxgo.Color
	UseForeground bool
	Paint         *ScenePaint
	StopUseFg     []bool
	Alpha         float64
	HasClipBox    bool
	ClipBox       gfxgo.Rect
	ClipOutline   gfxgo.Path
	CompositeMode uint8
	HasComposite  bool
}

// SceneColorGlyphMetrics 描述位图彩色字形的定位度量信息
type SceneColorGlyphMetrics struct {
	HasMetrics   bool
	PPEM         uint16
	Width        float64
	Height       float64
	BearingX     float64
	BearingY     float64
	OriginX      float64
	OriginY      float64
	IsOriginOnly bool
}

// SceneGlyph 描述文本片段中单个定位字形的语义码点、字体引用、偏移、彩色图层与1-EM矢量轮廓
type SceneGlyph struct {
	face            *basefont.Face
	FontFamily      string
	FontData        []byte
	Outline         gfxgo.Path
	ColorLayers     []SceneColorGlyphLayer
	BitmapData      []byte
	BitmapFormat    string
	X               float64
	XOffset         float64
	YOffset         float64
	Advance         float64
	FontIndex       int
	Weight          int
	Rune            rune
	GID             uint16
	Bold            bool
	Italic          bool
	RotatedVertical bool
	BitmapMetrics   SceneColorGlyphMetrics
}

// OpenTypeFeatures 描述Run级OpenType高级排版特性与字偶距阈值配置
// 其中KernThreshold单位为pt（字号大于等于该阈值时启用字偶距），Ligatures支持""/"none"/"standard"/"contextual"/"historical"/"discretional"/"all"及其组合，NumForm支持""/"default"/"lining"/"oldStyle"，NumSpacing支持""/"default"/"proportional"/"tabular"，StylisticSetMask位0..19对应ss01..ss20
type OpenTypeFeatures struct {
	KernThreshold    float64
	Ligatures        string
	NumForm          string
	NumSpacing       string
	StylisticSetMask uint32
	ContextualAlts   *bool
	SmallCaps        bool
}

// SceneText 描述兼具高精度轮廓渲染与原生语义编辑能力的文本图元
type SceneText struct {
	X              float64
	Y              float64
	Width          float64
	Height         float64
	FontSize       float64
	Baseline       float64
	FontFamily     string
	Weight         int
	Bold           bool
	Italic         bool
	Underline      bool
	Strikeout      bool
	Color          gfxgo.Color
	Background     *gfxgo.Color
	Text           string
	Lang           string
	Glyphs         []SceneGlyph
	Matrix         gfxgo.Matrix
	LinkURI        string
	TableID        string
	TableRow       int
	TableCol       int
	Fill           *ScenePaint
	Stroke         *SceneStroke
	UnderlineStyle string
	UnderlineColor *gfxgo.Color
	DoubleStrike   bool
	EmphasisMark   string
	Vertical       bool
	VerticalMode   string
	CharSpacing    float64
	CharScaleX     float64
	Effects        *SceneEffects
	OpenType       *OpenTypeFeatures
	Emboss         bool
	Imprint        bool
	Kumimoji       bool
}

// ScenePath 描述填充、描边、局部变换与视觉效果的矢量路径图元
type ScenePath struct {
	Path     gfxgo.Path
	Fill     ScenePaint
	FillRule gfxgo.FillRule
	Stroke   *SceneStroke
	Matrix   gfxgo.Matrix
	Opacity  float64
	Effects  *SceneEffects
}

// scenePredecodedBitmap 持有EMF+原始位图零编解码直通表面并在导出SVG等需要字节流时并发安全惰性编码PNG
type scenePredecodedBitmap struct {
	surf    *gfxgo.Surface
	pngOnce sync.Once
	pngData []byte
}

// SceneImage 描述保留原始编码字节或预解码表面的图像与嵌入式矢量图元（Crop为归一化可见区域）
type SceneImage struct {
	Data         []byte
	Format       string
	Bounds       gfxgo.Rect
	Crop         gfxgo.Rect
	Matrix       gfxgo.Matrix
	Opacity      float64
	Alt          string
	ImageEffects *SceneImageEffects
	Effects      *SceneEffects
	Scene3D      *Drawing3DScene
	Shape3D      *Drawing3DShape
	bitmap       *scenePredecodedBitmap
}

// SceneClip 描述矢量裁剪区域的路径、绕数规则与局部变换
type SceneClip struct {
	Path   gfxgo.Path
	Rule   gfxgo.FillRule
	Matrix gfxgo.Matrix
}

// SceneGroup 描述带统一不透明度、局部矩阵与视觉效果的合成透明组
type SceneGroup struct {
	Opacity float64
	Matrix  gfxgo.Matrix
	Effects *SceneEffects
}

// SceneElement 表示页面场景显示列表中的单个图元或状态栈指令
type SceneElement struct {
	Kind  SceneElementKind
	Path  *ScenePath
	Text  *SceneText
	Image *SceneImage
	Clip  *SceneClip
	Group *SceneGroup
}

// SceneLink 描述页面上的语义超链接热点区域与目标地址或页码
type SceneLink struct {
	Bounds     gfxgo.Rect
	URI        string
	TargetPage int
}

// SceneTableCell 描述语义表格中单个单元格的行列跨度、边界与文本内容
type SceneTableCell struct {
	Row        int
	Col        int
	RowSpan    int
	ColSpan    int
	Bounds     gfxgo.Rect
	Text       string
	Align      string
	VAlign     string
	Background *gfxgo.Color
}

// SceneTable 描述页面上结构化表格的网格尺寸与单元格集合
type SceneTable struct {
	ID         string
	Bounds     gfxgo.Rect
	Rows       int
	Cols       int
	ColWidths  []float64
	RowHeights []float64
	Cells      []SceneTableCell
}

// OutlineItem 描述文档大纲目录树中的单个导航条目
type OutlineItem struct {
	Title string `json:"title"`
	Level int    `json:"level"`
	// Page 表示目标页面的0基页码索引
	Page     int           `json:"page"`
	Top      float64       `json:"top"`
	Children []OutlineItem `json:"children,omitempty"`
}

// PageTextRun 描述页面提取文本中带几何边界与样式信息的单个片段
type PageTextRun struct {
	Text       string     `json:"text"`
	Bounds     gfxgo.Rect `json:"bounds"`
	FontFamily string     `json:"fontFamily,omitempty"`
	FontSize   float64    `json:"fontSize"`
	Bold       bool       `json:"bold,omitempty"`
	Italic     bool       `json:"italic,omitempty"`
	LinkURI    string     `json:"linkUri,omitempty"`
}

// PageText 描述单页结构化文本与定位片段集合
type PageText struct {
	// Page 表示当前页面的0基页码索引
	Page   int           `json:"page"`
	Width  float64       `json:"width"`
	Height float64       `json:"height"`
	Text   string        `json:"text"`
	Runs   []PageTextRun `json:"runs,omitempty"`
}

// PageScene 描述单页统一矢量与语义场景（坐标统一采用标准pt，原点左上角、Y轴向下）
type PageScene struct {
	// Index 表示当前页面的0基页码索引
	Index      int
	Width      float64
	Height     float64
	Background gfxgo.Color
	Elements   []SceneElement
	Links      []SceneLink
	Tables     []SceneTable
}

// SolidScenePaint 构造纯色场景画刷
// 入参: c 非预乘填充或描边颜色
// 返回: ScenePaint 纯色场景画刷
func SolidScenePaint(c gfxgo.Color) ScenePaint {
	return ScenePaint{Kind: ScenePaintSolid, Color: c}
}

// LinearScenePaint 构造线性渐变场景画刷
// 入参: start 渐变起点, end 渐变终点, stops 渐变色标切片
// 返回: ScenePaint 线性渐变场景画刷
func LinearScenePaint(start, end gfxgo.Point, stops []SceneGradientStop) ScenePaint {
	cp := make([]SceneGradientStop, len(stops))
	copy(cp, stops)
	return ScenePaint{
		Kind:  ScenePaintLinear,
		Start: start,
		End:   end,
		Stops: cp,
	}
}

// RadialScenePaint 构造径向渐变场景画刷
// 入参: center 渐变圆心, radius 渐变半径, stops 渐变色标切片
// 返回: ScenePaint 径向渐变场景画刷
func RadialScenePaint(center gfxgo.Point, radius float64, stops []SceneGradientStop) ScenePaint {
	cp := make([]SceneGradientStop, len(stops))
	copy(cp, stops)
	return ScenePaint{
		Kind:   ScenePaintRadial,
		Start:  center,
		End:    center,
		Radius: radius,
		Stops:  cp,
	}
}

// PathGradientScenePaint 构造矩形或形状路径渐变场景画刷
// 入参: bounds 目标填充边界矩形, fillToRect 渐变中心内缩四边比例, pathType 路径渐变类型（rect或shape）, stops 渐变色标切片
// 返回: ScenePaint 路径渐变场景画刷
func PathGradientScenePaint(bounds gfxgo.Rect, fillToRect [4]float64, pathType string, stops []SceneGradientStop) ScenePaint {
	cp := make([]SceneGradientStop, len(stops))
	copy(cp, stops)
	if pathType == "" {
		pathType = "rect"
	}
	return ScenePaint{
		Kind:       ScenePaintPathGradient,
		Bounds:     bounds,
		FillToRect: fillToRect,
		PathType:   pathType,
		Stops:      cp,
	}
}

// SweepScenePaint 构造扫描渐变场景画刷
// 入参: center 渐变中心点, startAngle 起始扫描角度（弧度）, endAngle 终止扫描角度（弧度）, stops 渐变色标切片
// 返回: ScenePaint 扫描渐变场景画刷
func SweepScenePaint(center gfxgo.Point, startAngle, endAngle float64, stops []SceneGradientStop) ScenePaint {
	cp := make([]SceneGradientStop, len(stops))
	copy(cp, stops)
	return ScenePaint{
		Kind:       ScenePaintSweep,
		Start:      center,
		StartAngle: startAngle,
		EndAngle:   endAngle,
		Stops:      cp,
	}
}

// PatternScenePaint 构造预置图案场景画刷
// 入参: pattern 预置图案名称, fg 前景色, bg 背景色
// 返回: ScenePaint 预置图案场景画刷
func PatternScenePaint(pattern string, fg, bg gfxgo.Color) ScenePaint {
	return ScenePaint{
		Kind:    ScenePaintPattern,
		Pattern: pattern,
		Color:   fg,
		BgColor: bg,
	}
}

// ImageScenePaint 构造图像纹理场景画刷
// 入参: data 图像原始编码字节, format 图像格式标识, bounds 图像目标绘制边界
// 返回: ScenePaint 图像纹理场景画刷
func ImageScenePaint(data []byte, format string, bounds gfxgo.Rect) ScenePaint {
	return ScenePaint{
		Kind:        ScenePaintImage,
		ImageData:   data,
		ImageFormat: format,
		Bounds:      bounds,
	}
}

// dmlTransformMatrix 将DrawingML二维变换属性转换为局部[0,W]x[0,H]到父坐标系的仿射矩阵
// 入参: xf DrawingML二维变换属性
// 返回: gfxgo.Matrix 局部到父坐标系的仿射变换矩阵
func dmlTransformMatrix(xf dmlTransform) gfxgo.Matrix {
	cx, cy := xf.W*0.5, xf.H*0.5
	m := gfxgo.Translate(xf.X+cx, xf.Y+cy)
	if xf.Rot != 0 {
		m = m.Mul(gfxgo.Rotate(xf.Rot * math.Pi / 180.0))
	}
	sx, sy := 1.0, 1.0
	if xf.FlipH {
		sx = -1.0
	}
	if xf.FlipV {
		sy = -1.0
	}
	if sx != 1.0 || sy != 1.0 {
		m = m.Mul(gfxgo.Scale(sx, sy))
	}
	return m.Mul(gfxgo.Translate(-cx, -cy))
}

// dmlGroupChildMatrix 将DrawingML组合变换中的子坐标系chOff/chExt映射为子图元仿射矩阵
// 入参: xf 组合图形DrawingML变换属性
// 返回: gfxgo.Matrix 子图元坐标到父坐标系的仿射变换矩阵
func dmlGroupChildMatrix(xf dmlTransform) gfxgo.Matrix {
	m := dmlTransformMatrix(xf)
	if !xf.HasChOff {
		return m
	}
	sx, sy := 1.0, 1.0
	if xf.ChW > 0 && xf.W > 0 {
		sx = xf.W / xf.ChW
	}
	if xf.ChH > 0 && xf.H > 0 {
		sy = xf.H / xf.ChH
	}
	return m.Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-xf.ChX, -xf.ChY))
}

// dmlSrcRectToCrop 将DrawingML四边裁切比例转换为归一化可见区域矩形（保留负值以支持留白扩展）
// 入参: sr DrawingML四边裁切比例
// 返回: gfxgo.Rect 归一化可见裁切矩形
func dmlSrcRectToCrop(sr dmlSrcRect) gfxgo.Rect {
	if sr.L == 0 && sr.T == 0 && sr.R == 0 && sr.B == 0 {
		return gfxgo.Rect{}
	}
	x0 := sr.L
	y0 := sr.T
	x1 := 1.0 - sr.R
	y1 := 1.0 - sr.B
	if x1 <= x0 || y1 <= y0 {
		return gfxgo.Rect{}
	}
	return gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
}

// dmlFillToScenePaint 将DrawingML填充样式求值为统一ScenePaint画刷
// 入参: fill DrawingML填充样式, bounds 图形局部包围盒, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: ScenePaint 求值后的场景画刷
func dmlFillToScenePaint(fill dmlFill, bounds gfxgo.Rect, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) ScenePaint {
	applyRotFlag := func(p ScenePaint) ScenePaint {
		if fill.HasRotWithShape && p.Kind != ScenePaintNone && p.Kind != ScenePaintSolid {
			rw := fill.RotWithShape
			p.RotWithShape = &rw
		}
		return p
	}
	switch fill.Kind {
	case dmlFillNone, dmlFillInherit:
		return ScenePaint{Kind: ScenePaintNone}
	case dmlFillSolid:
		if c, ok := theme.resolveColor(fill.Color, clrMap, phColor); ok {
			return SolidScenePaint(c)
		}
		return ScenePaint{Kind: ScenePaintNone}
	case dmlFillLinearGrad:
		stops := resolveDMLGradStops(fill.GradStops, theme, clrMap, phColor)
		if len(stops) == 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		if len(stops) == 1 {
			return SolidScenePaint(stops[0].Color)
		}
		gb := bounds
		if fill.TileRect.L != 0 || fill.TileRect.T != 0 || fill.TileRect.R != 0 || fill.TileRect.B != 0 {
			bw, bh := bounds.Width(), bounds.Height()
			x0 := bounds.Min.X + bw*fill.TileRect.L
			y0 := bounds.Min.Y + bh*fill.TileRect.T
			x1 := bounds.Max.X - bw*fill.TileRect.R
			y1 := bounds.Max.Y - bh*fill.TileRect.B
			if x1 > x0 && y1 > y0 {
				gb = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
			}
		}
		cx, cy := gb.Center().X, gb.Center().Y
		w, h := gb.Width(), gb.Height()
		if w <= 0 {
			w = 1
		}
		if h <= 0 {
			h = 1
		}
		rad := fill.GradAngle * math.Pi / 180.0
		dx, dy := math.Cos(rad), math.Sin(rad)
		halfLen := 0.5 * (math.Abs(w*dx) + math.Abs(h*dy))
		if halfLen <= 1e-6 {
			halfLen = 0.5
		}
		return applyRotFlag(LinearScenePaint(
			gfxgo.Pt(cx-dx*halfLen, cy-dy*halfLen),
			gfxgo.Pt(cx+dx*halfLen, cy+dy*halfLen),
			stops,
		))
	case dmlFillPathGrad:
		stops := resolveDMLGradStops(fill.GradStops, theme, clrMap, phColor)
		if len(stops) == 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		if len(stops) == 1 {
			return SolidScenePaint(stops[0].Color)
		}
		ft := fill.FillToRect
		if fill.PathType == "rect" || fill.PathType == "shape" {
			return applyRotFlag(PathGradientScenePaint(bounds, [4]float64{ft.L, ft.T, ft.R, ft.B}, fill.PathType, stops))
		}
		w, h := bounds.Width(), bounds.Height()
		cx, cy := bounds.Center().X, bounds.Center().Y
		if ft.L != 0 || ft.T != 0 || ft.R != 0 || ft.B != 0 {
			fx := clamp01(0.5 * (ft.L + (1.0 - ft.R)))
			fy := clamp01(0.5 * (ft.T + (1.0 - ft.B)))
			cx = bounds.Min.X + w*fx
			cy = bounds.Min.Y + h*fy
		}
		center := gfxgo.Pt(cx, cy)
		r := math.Max(
			math.Max(center.Dist(bounds.Min), center.Dist(bounds.Max)),
			math.Max(center.Dist(gfxgo.Pt(bounds.Max.X, bounds.Min.Y)), center.Dist(gfxgo.Pt(bounds.Min.X, bounds.Max.Y))),
		)
		if r <= 1e-6 {
			r = 1
		}
		p := RadialScenePaint(center, r, stops)
		p.Bounds = bounds
		p.FillToRect = [4]float64{ft.L, ft.T, ft.R, ft.B}
		p.PathType = fill.PathType
		return applyRotFlag(p)
	case dmlFillPattern:
		fg, hasFG := theme.resolveColor(fill.Color, clrMap, phColor)
		bg, hasBG := theme.resolveColor(fill.BgColor, clrMap, phColor)
		if !hasFG && !hasBG {
			return ScenePaint{Kind: ScenePaintNone}
		}
		if !hasFG {
			fg = gfxgo.Black
		}
		if !hasBG {
			bg = gfxgo.Transparent
		}
		pat := fill.Pattern
		if pat == "" {
			pat = "pct50"
		}
		return applyRotFlag(PatternScenePaint(pat, fg, bg))
	}
	return ScenePaint{Kind: ScenePaintNone}
}

// resolveDMLGradStops 将DrawingML渐变色标列表解析为SceneGradientStop序列
// 入参: raw 原始DrawingML渐变色标切片, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: []SceneGradientStop 求值后的场景渐变色标切片
func resolveDMLGradStops(raw []dmlGradStop, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) []SceneGradientStop {
	if len(raw) == 0 {
		return nil
	}
	stops := make([]SceneGradientStop, 0, len(raw))
	for _, s := range raw {
		if c, ok := theme.resolveColor(s.Color, clrMap, phColor); ok {
			stops = append(stops, SceneGradientStop{Offset: clamp01(s.Pos), Color: c})
		}
	}
	return stops
}

// dmlStrokeToSceneStroke 将DrawingML描边属性求值为统一SceneStroke结构
// 入参: st DrawingML描边属性, bounds 图形局部包围盒, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: *SceneStroke 求值后的场景描边，无可见描边时返回nil
func dmlStrokeToSceneStroke(st dmlStroke, bounds gfxgo.Rect, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) *SceneStroke {
	if !st.HasLine || st.NoFill {
		return nil
	}
	paint := dmlFillToScenePaint(st.Fill, bounds, theme, clrMap, phColor)
	if paint.Kind == ScenePaintNone && st.Fill.Kind == dmlFillInherit && phColor != nil {
		paint = SolidScenePaint(*phColor)
	}
	if paint.Kind == ScenePaintNone {
		return nil
	}
	w := st.Width
	if w <= 0 {
		w = 0.75
	}
	var dash []float64
	if len(st.CustomDash) > 0 {
		dash = make([]float64, len(st.CustomDash))
		for i, d := range st.CustomDash {
			dash[i] = math.Max(d*w, 0.25)
		}
	} else if st.PrstDash != "" {
		dash = dmlDashPattern(st.PrstDash, w)
	}
	miter := st.MiterLim
	if miter <= 0 {
		miter = 8.0
	}
	out := &SceneStroke{
		Paint:      paint,
		Width:      w,
		Cap:        st.Cap,
		Join:       st.Join,
		MiterLimit: miter,
		Dash:       dash,
		Compound:   st.Compound,
		Align:      st.Align,
	}
	if isArrowLineEnd(st.HeadEnd) {
		out.HeadEnd = &SceneLineEnd{Type: st.HeadEnd.Type, Width: st.HeadEnd.Width, Length: st.HeadEnd.Length}
	}
	if isArrowLineEnd(st.TailEnd) {
		out.TailEnd = &SceneLineEnd{Type: st.TailEnd.Type, Width: st.TailEnd.Width, Length: st.TailEnd.Length}
	}
	return out
}

// dmlBlipEffectsToSceneImageEffects 将DrawingML图像特效与平铺参数转换为SceneImageEffects
// 入参: fill DrawingML图像填充样式, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: *SceneImageEffects 场景图像特效配置，无特效且不平铺时返回nil
func dmlBlipEffectsToSceneImageEffects(fill dmlFill, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) *SceneImageEffects {
	be := fill.BlipEffects
	has := be.HasAlphaMod || be.LumBright != 0 || be.LumContrast != 0 || be.Grayscale || be.HasBiLevel || be.HasClrChange || be.HasDuotone || be.HasClrRepl || be.HasTint || be.HasHSL || be.BlurRad > 0 || be.HasFillOverlay || be.HasAlphaBiLevel || be.AlphaInv || be.HasAlphaRepl || be.AlphaCeiling || be.AlphaFloor || be.HasBrightContrast || be.HasSaturation || be.HasColorTemp || be.HasSharpenSoften || be.HasBgRemoval || be.ArtisticEffect != "" || fill.Tile
	if !has {
		return nil
	}
	eff := &SceneImageEffects{
		AlphaModFix:        be.AlphaModFix,
		HasAlphaMod:        be.HasAlphaMod,
		Luminance:          be.LumBright,
		Contrast:           be.LumContrast,
		Grayscale:          be.Grayscale,
		BiLevel:            be.BiLevel,
		HasBiLevel:         be.HasBiLevel,
		HasTint:            be.HasTint,
		TintHue:            be.TintHue,
		TintAmt:            be.TintAmt,
		HasHSL:             be.HasHSL,
		HSLHue:             be.HSLHue,
		HSLSat:             be.HSLSat,
		HSLLum:             be.HSLLum,
		BlurRadius:         be.BlurRad,
		HasAlphaBiLevel:    be.HasAlphaBiLevel,
		AlphaBiLevel:       be.AlphaBiLevel,
		AlphaInv:           be.AlphaInv,
		HasAlphaRepl:       be.HasAlphaRepl,
		AlphaRepl:          be.AlphaRepl,
		AlphaCeiling:       be.AlphaCeiling,
		AlphaFloor:         be.AlphaFloor,
		Brightness:         be.BrightContrastB,
		ImgContrast:        be.BrightContrastC,
		HasBrightContrast:  be.HasBrightContrast,
		HasSaturation:      be.HasSaturation,
		Saturation:         be.Saturation,
		HasColorTemp:       be.HasColorTemp,
		ColorTemp:          be.ColorTemp,
		HasSharpenSoften:   be.HasSharpenSoften,
		SharpenSoften:      be.SharpenSoften,
		HasBgRemoval:       be.HasBgRemoval,
		BgRemovalRect:      dmlSrcRectToCrop(be.BgRemovalRect),
		ArtisticEffect:     be.ArtisticEffect,
		ArtisticTrans:      be.ArtisticTrans,
		ArtisticRadius:     be.ArtisticRadius,
		ArtisticAmount:     be.ArtisticAmount,
		ArtisticScale:      be.ArtisticScale,
		ArtisticCrackSpace: be.ArtisticCrackSpace,
		Tile:               fill.Tile,
		TileScaleX:         fill.TileSpec.SX,
		TileScaleY:         fill.TileSpec.SY,
		TileOffsetX:        fill.TileSpec.TX,
		TileOffsetY:        fill.TileSpec.TY,
		TileFlip:           fill.TileSpec.Flip,
		TileAlign:          fill.TileSpec.Align,
	}
	if be.HasBlurGrow {
		bg := be.BlurGrow
		eff.BlurGrow = &bg
	}
	if be.HasFillOverlay {
		if fc, ok := theme.resolveColor(be.FillOverlayColor, clrMap, phColor); ok {
			eff.FillOverlayBlend = be.FillOverlayBlend
			eff.FillOverlayColor = &fc
		}
	}
	if be.HasClrChange {
		cf, okF := theme.resolveColor(be.ClrFrom, clrMap, phColor)
		ct, okT := theme.resolveColor(be.ClrTo, clrMap, phColor)
		if okF && okT {
			eff.ColorFrom = &cf
			eff.ColorTo = &ct
		}
	}
	if be.HasDuotone {
		c0, ok0 := theme.resolveColor(be.Duotone[0], clrMap, phColor)
		c1, ok1 := theme.resolveColor(be.Duotone[1], clrMap, phColor)
		if ok0 && ok1 {
			eff.Duotone = [2]gfxgo.Color{c0, c1}
			eff.HasDuotone = true
		}
	}
	if be.HasClrRepl {
		if cr, ok := theme.resolveColor(be.ClrRepl, clrMap, phColor); ok {
			eff.ColorReplace = &cr
		}
	}
	return eff
}

// dmlEffectsToSceneEffects 将DrawingML效果列表求值为统一SceneEffects结构
// 入参: eff DrawingML效果集合, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: *SceneEffects 场景视觉效果集合，无生效效果时返回nil
func dmlEffectsToSceneEffects(eff dmlEffects, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) *SceneEffects {
	if !eff.OuterShadow.Has && !eff.InnerShadow.Has && !eff.Glow.Has && !eff.SoftEdge.Has && !eff.Reflection.Has && !eff.Blur.Has && !eff.PrstShadow.Has {
		return nil
	}
	out := &SceneEffects{}
	if eff.OuterShadow.Has {
		c, ok := theme.resolveColor(eff.OuterShadow.Color, clrMap, phColor)
		if !ok {
			c = gfxgo.Color{R: 0, G: 0, B: 0, A: 0.4}
		}
		sx, sy := eff.OuterShadow.SX, eff.OuterShadow.SY
		if sx == 0 {
			sx = 1
		}
		if sy == 0 {
			sy = 1
		}
		sh := &SceneEffect{
			Blur:   eff.OuterShadow.BlurRad,
			Dist:   eff.OuterShadow.Dist,
			Dir:    eff.OuterShadow.Dir,
			Color:  c,
			ScaleX: sx,
			ScaleY: sy,
			SkewX:  eff.OuterShadow.KX,
			SkewY:  eff.OuterShadow.KY,
			Align:  eff.OuterShadow.Align,
		}
		if eff.OuterShadow.HasRotWithShape {
			rw := eff.OuterShadow.RotWithShape
			sh.RotWithShape = &rw
		}
		out.OuterShadow = sh
	} else if eff.PrstShadow.Has {
		c, ok := theme.resolveColor(eff.PrstShadow.Color, clrMap, phColor)
		if !ok {
			c = gfxgo.Color{R: 0, G: 0, B: 0, A: 0.4}
		}
		blur := eff.PrstShadow.BlurRad
		if blur <= 0 {
			blur = 3.0
		}
		out.OuterShadow = &SceneEffect{
			Blur:   blur,
			Dist:   eff.PrstShadow.Dist,
			Dir:    eff.PrstShadow.Dir,
			Color:  c,
			ScaleX: 1,
			ScaleY: 1,
			Preset: eff.PrstShadow.Prst,
		}
	}
	if eff.InnerShadow.Has {
		c, ok := theme.resolveColor(eff.InnerShadow.Color, clrMap, phColor)
		if !ok {
			c = gfxgo.Color{R: 0, G: 0, B: 0, A: 0.5}
		}
		out.InnerShadow = &SceneEffect{
			Blur:  eff.InnerShadow.BlurRad,
			Dist:  eff.InnerShadow.Dist,
			Dir:   eff.InnerShadow.Dir,
			Color: c,
		}
	}
	if eff.Glow.Has && eff.Glow.Rad > 0 {
		c, ok := theme.resolveColor(eff.Glow.Color, clrMap, phColor)
		if !ok {
			c = gfxgo.Color{R: 1, G: 0.85, B: 0, A: 0.6}
		}
		out.Glow = &SceneEffect{
			Radius: eff.Glow.Rad,
			Color:  c,
		}
	}
	if eff.SoftEdge.Has && eff.SoftEdge.Rad > 0 {
		out.SoftEdge = &SceneEffect{Radius: eff.SoftEdge.Rad}
	}
	if eff.Reflection.Has {
		sx := eff.Reflection.SX
		if sx == 0 {
			sx = 1
		}
		sy := eff.Reflection.SY
		if sy == 0 {
			sy = -1
		}
		endPos := eff.Reflection.EndPos
		if !eff.Reflection.HasEndPos && endPos == 0 {
			endPos = 1
		}
		rf := &SceneEffect{
			Blur:       eff.Reflection.BlurRad,
			Dist:       eff.Reflection.Dist,
			Dir:        eff.Reflection.Dir,
			StartAlpha: eff.Reflection.StA,
			EndAlpha:   eff.Reflection.EndA,
			StartPos:   eff.Reflection.StPos,
			EndPos:     endPos,
			HasEndPos:  eff.Reflection.HasEndPos,
			FadeDir:    eff.Reflection.FadeDir,
			ScaleX:     sx,
			ScaleY:     sy,
			SkewX:      eff.Reflection.KX,
			SkewY:      eff.Reflection.KY,
			Align:      eff.Reflection.Align,
		}
		if eff.Reflection.HasRotWithShape {
			rw := eff.Reflection.RotWithShape
			rf.RotWithShape = &rw
		}
		out.Reflection = rf
	}
	if eff.Blur.Has && eff.Blur.Rad > 0 {
		bl := &SceneEffect{Radius: eff.Blur.Rad}
		if eff.Blur.HasGrow {
			gw := eff.Blur.Grow
			bl.Grow = &gw
		}
		out.Blur = bl
	}
	if out.OuterShadow == nil && out.InnerShadow == nil && out.Glow == nil && out.SoftEdge == nil && out.Reflection == nil && out.Blur == nil {
		return nil
	}
	return out
}

// dmlGroupFillToScenePaint 将父组合图形填充从组坐标空间精准映射到子图形局部坐标空间
// 入参: grpFill 父组合图形填充样式, childLocalBounds 子图形局部包围盒, childToGroupMat 子图形局部到组坐标空间的仿射矩阵, groupBounds 父组坐标空间包围盒, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: ScenePaint 映射至子图形局部坐标空间的场景画刷
func dmlGroupFillToScenePaint(grpFill dmlFill, childLocalBounds gfxgo.Rect, childToGroupMat gfxgo.Matrix, groupBounds gfxgo.Rect, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) ScenePaint {
	if grpFill.Kind == dmlFillNone || grpFill.Kind == dmlFillInherit || grpFill.Kind == dmlFillGroup {
		return ScenePaint{Kind: ScenePaintNone}
	}
	if groupBounds.Empty() {
		return dmlFillToScenePaint(grpFill, childLocalBounds, theme, clrMap, phColor)
	}
	p := dmlFillToScenePaint(grpFill, groupBounds, theme, clrMap, phColor)
	if p.Kind == ScenePaintNone || p.Kind == ScenePaintSolid || p.Kind == ScenePaintPattern {
		return p
	}
	inv, ok := childToGroupMat.Invert()
	if !ok {
		return dmlFillToScenePaint(grpFill, childLocalBounds, theme, clrMap, phColor)
	}
	switch p.Kind {
	case ScenePaintLinear:
		p.Start = inv.TransformPoint(p.Start)
		p.End = inv.TransformPoint(p.End)
	case ScenePaintRadial:
		p.Start = inv.TransformPoint(p.Start)
		p.End = inv.TransformPoint(p.End)
		a := inv.AffineParams()
		sc := 0.5 * (math.Hypot(a[0], a[1]) + math.Hypot(a[2], a[3]))
		if sc > 1e-6 {
			p.Radius *= sc
			p.StartRadius *= sc
		}
		p.Bounds = groupBounds.Transform(inv)
	case ScenePaintPathGradient, ScenePaintImage:
		p.Bounds = groupBounds.Transform(inv)
	}
	return p
}

// adjustColorForGeomFillMode 按DrawingML子路径明暗模式调整单色亮度
// 入参: c 原始颜色, mode 子路径明暗填充模式
// 返回: gfxgo.Color 调整明暗后的颜色
func adjustColorForGeomFillMode(c gfxgo.Color, mode string) gfxgo.Color {
	switch mode {
	case "lighten":
		return gfxgo.Color{
			R: float32(clamp01(float64(c.R) + (1.0-float64(c.R))*0.4)),
			G: float32(clamp01(float64(c.G) + (1.0-float64(c.G))*0.4)),
			B: float32(clamp01(float64(c.B) + (1.0-float64(c.B))*0.4)),
			A: c.A,
		}
	case "lightenLess":
		return gfxgo.Color{
			R: float32(clamp01(float64(c.R) + (1.0-float64(c.R))*0.2)),
			G: float32(clamp01(float64(c.G) + (1.0-float64(c.G))*0.2)),
			B: float32(clamp01(float64(c.B) + (1.0-float64(c.B))*0.2)),
			A: c.A,
		}
	case "darken":
		return gfxgo.Color{
			R: float32(clamp01(float64(c.R) * 0.6)),
			G: float32(clamp01(float64(c.G) * 0.6)),
			B: float32(clamp01(float64(c.B) * 0.6)),
			A: c.A,
		}
	case "darkenLess":
		return gfxgo.Color{
			R: float32(clamp01(float64(c.R) * 0.8)),
			G: float32(clamp01(float64(c.G) * 0.8)),
			B: float32(clamp01(float64(c.B) * 0.8)),
			A: c.A,
		}
	default:
		return c
	}
}

// applyGeomPartFillMode 按DrawingML子路径明暗模式派生调整后的ScenePaint
// 入参: paint 基础场景画刷, mode 子路径明暗填充模式
// 返回: ScenePaint 派生后的场景画刷
func applyGeomPartFillMode(paint ScenePaint, mode string) ScenePaint {
	if mode == "none" || paint.Kind == ScenePaintNone {
		return ScenePaint{Kind: ScenePaintNone}
	}
	if mode == "" || mode == "norm" {
		return paint
	}
	out := paint
	switch paint.Kind {
	case ScenePaintSolid:
		out.Color = adjustColorForGeomFillMode(paint.Color, mode)
	case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient:
		if len(paint.Stops) > 0 {
			stops := make([]SceneGradientStop, len(paint.Stops))
			for i, s := range paint.Stops {
				stops[i] = SceneGradientStop{Offset: s.Offset, Color: adjustColorForGeomFillMode(s.Color, mode)}
			}
			out.Stops = stops
		}
	case ScenePaintPattern:
		out.Color = adjustColorForGeomFillMode(paint.Color, mode)
		out.BgColor = adjustColorForGeomFillMode(paint.BgColor, mode)
	}
	return out
}

// mergeGeomPartsPath 将多子路径片段的轮廓合并为单个gfxgo.Path供裁剪或端点提取使用
// 入参: parts 几何子路径片段切片
// 返回: gfxgo.Path 合并后的矢量路径
func mergeGeomPartsPath(parts []dmlGeomPathPart) gfxgo.Path {
	if len(parts) == 0 {
		return gfxgo.Path{}
	}
	if len(parts) == 1 {
		return parts[0].Path
	}
	var pb gfxgo.PathBuilder
	for _, pt := range parts {
		if !pt.Path.Empty() {
			pb.AddPath(pt.Path, gfxgo.Identity())
		}
	}
	return pb.Build()
}

// dmlShapeToSceneElements 将DrawingML图形属性转换为一个或多个统一场景元素
// 入参: sp DrawingML图形属性, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色, resolveBlip 按关系ID解析图像字节的回调函数
// 返回: []SceneElement 转换得到的场景元素切片
func dmlShapeToSceneElements(sp dmlShapeProps, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color, resolveBlip func(rid string) (data []byte, format string, ok bool)) []SceneElement {
	return dmlShapeToSceneElementsWithGroup(sp, dmlFill{}, gfxgo.Identity(), gfxgo.Rect{}, theme, clrMap, phColor, resolveBlip)
}

// dmlShapeToSceneElementsWithGroup 将DrawingML图形属性按可选父组填充与组坐标空间转换为一个或多个统一场景元素
// 入参: sp DrawingML图形属性, grpFill 父组合图形填充样式, childToGroupMat 子图形局部到组坐标空间的仿射矩阵, groupBounds 父组坐标空间包围盒, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色, resolveBlip 按关系ID解析图像字节的回调函数
// 返回: []SceneElement 转换得到的场景元素切片
func dmlShapeToSceneElementsWithGroup(sp dmlShapeProps, grpFill dmlFill, childToGroupMat gfxgo.Matrix, groupBounds gfxgo.Rect, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color, resolveBlip func(rid string) (data []byte, format string, ok bool)) []SceneElement {
	w, h := sp.Transform.W, sp.Transform.H
	if w <= 0 && h <= 0 {
		return nil
	}
	var parts []dmlGeomPathPart
	if sp.CustomGeom != nil {
		parts = buildCustomGeometryParts(*sp.CustomGeom, w, h)
	} else {
		parts = buildPresetGeometryParts(sp.PresetGeom, w, h, sp.AdjustValues)
	}
	if len(parts) == 0 {
		return nil
	}
	mergedPath := mergeGeomPartsPath(parts)
	if mergedPath.Empty() {
		return nil
	}
	use3DFrontProj := dmlScene3DHasProj(sp.Scene3D)
	mergedBounds := mergedPath.Bounds()
	clipMergedPath := mergedPath
	if use3DFrontProj {
		clipMergedPath = dmlProject3DFrontPathWithZ(mergedPath, sp.Scene3D, sp.Shape3D.Z, mergedBounds)
	}
	localBounds := gfxgo.RectXYWH(0, 0, w, h)
	mat := dmlTransformMatrix(sp.Transform)
	effects := dmlEffectsToSceneEffects(sp.Effects, theme, clrMap, phColor)
	useGroupFill := sp.Fill.Kind == dmlFillGroup
	effFill := dmlResolveGroupFill(sp.Fill, grpFill)
	var out []SceneElement
	if effFill.Kind == dmlFillBlip && resolveBlip != nil {
		var data []byte
		var format string
		var ok bool
		svgRID := effFill.BlipSVGRID
		if svgRID == "" {
			svgRID = sp.BlipSVGRID
		}
		if svgRID != "" {
			data, format, ok = resolveBlip(svgRID)
		}
		if (!ok || len(data) == 0) && effFill.BlipRID != "" {
			data, format, ok = resolveBlip(effFill.BlipRID)
		}
		if ok && len(data) > 0 {
			imgEff := dmlBlipEffectsToSceneImageEffects(effFill, theme, clrMap, phColor)
			noRotImg := effFill.HasRotWithShape && !effFill.RotWithShape && (sp.Transform.Rot != 0 || sp.Transform.FlipH || sp.Transform.FlipV)
			imgBounds := localBounds
			imgMat := mat
			if noRotImg {
				imgBounds = mergedPath.Transform(mat).Bounds()
				imgMat = gfxgo.Identity()
			}
			if effFill.Stretch && (effFill.FillRect.L != 0 || effFill.FillRect.T != 0 || effFill.FillRect.R != 0 || effFill.FillRect.B != 0) {
				bw, bh := imgBounds.Width(), imgBounds.Height()
				x0 := imgBounds.Min.X + bw*effFill.FillRect.L
				y0 := imgBounds.Min.Y + bh*effFill.FillRect.T
				x1 := imgBounds.Max.X - bw*effFill.FillRect.R
				y1 := imgBounds.Max.Y - bh*effFill.FillRect.B
				if x1 > x0 && y1 > y0 {
					imgBounds = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
				}
			}
			needClip := noRotImg || sp.CustomGeom != nil || (sp.PresetGeom != "" && sp.PresetGeom != "rect")
			has3D := dmlHas3DSceneOrShape(sp.Scene3D, sp.Shape3D)
			has3DExtrude := dmlHas3D(sp.Shape3D)
			var imgSc3 *Drawing3DScene
			var imgSp3 *Drawing3DShape
			var back3D, front3D []SceneElement
			if has3D {
				imgSc3 = dmlScene3DToPublic(sp.Scene3D)
				if needClip && has3DExtrude {
					back3D, front3D = dmlBuild3DExtrusionElements(mergedPath, SolidScenePaint(gfxgo.RGBA8(110, 120, 135, 255)), sp.Shape3D, sp.Scene3D, mat, theme, clrMap, phColor)
					if sp.Shape3D.Z != 0 {
						imgSp3 = &Drawing3DShape{Z: sp.Shape3D.Z}
					}
				} else {
					imgSp3 = dmlShape3DToPublic(sp.Shape3D, theme, clrMap)
				}
			}
			if len(back3D) > 0 {
				out = append(out, back3D...)
			}
			if needClip {
				out = append(out, SceneElement{
					Kind: SceneElementClipPush,
					Clip: &SceneClip{Path: clipMergedPath, Rule: gfxgo.FillNonZero, Matrix: mat},
				})
			}
			out = append(out, SceneElement{
				Kind: SceneElementImage,
				Image: &SceneImage{
					Data:         data,
					Format:       format,
					Bounds:       imgBounds,
					Crop:         dmlSrcRectToCrop(effFill.SrcRect),
					Matrix:       imgMat,
					Opacity:      1,
					ImageEffects: imgEff,
					Scene3D:      imgSc3,
					Shape3D:      imgSp3,
				},
			})
			if needClip {
				out = append(out, SceneElement{Kind: SceneElementClipPop})
			}
			if len(front3D) > 0 {
				out = append(out, front3D...)
			}
		}
	}
	baseFill := ScenePaint{Kind: ScenePaintNone}
	if effFill.Kind != dmlFillBlip {
		if useGroupFill {
			baseFill = dmlGroupFillToScenePaint(effFill, localBounds, childToGroupMat, groupBounds, theme, clrMap, phColor)
		} else {
			baseFill = dmlFillToScenePaint(effFill, localBounds, theme, clrMap, phColor)
		}
	}
	effStroke := sp.Stroke
	if effStroke.Fill.Kind == dmlFillGroup {
		effStroke.Fill = dmlResolveGroupFill(effStroke.Fill, grpFill)
	}
	stroke := dmlStrokeToSceneStroke(effStroke, localBounds, theme, clrMap, phColor)
	hasHead := stroke != nil && isArrowLineEnd(sp.Stroke.HeadEnd)
	hasTail := stroke != nil && isArrowLineEnd(sp.Stroke.TailEnd)
	var headTip, headDir, tailTip, tailDir gfxgo.Point
	hasTangents := false
	if hasHead || hasTail {
		headTip, headDir, tailTip, tailDir, hasTangents = pathEndTangents(mergedPath)
	}
	for idx, part := range parts {
		if part.Path.Empty() {
			continue
		}
		partFill := applyGeomPartFillMode(baseFill, part.FillMode)
		var partStroke *SceneStroke
		if part.Stroke && stroke != nil {
			partStroke = stroke
		}
		if partFill.Kind == ScenePaintNone && partStroke == nil {
			continue
		}
		drawPath := part.Path
		if partStroke != nil && len(parts) == 1 && hasTangents && (hasHead || hasTail) {
			headTrim, tailTrim := 0.0, 0.0
			if hasHead {
				headTrim = arrowShortenLength(sp.Stroke.HeadEnd, stroke.Width)
			}
			if hasTail {
				tailTrim = arrowShortenLength(sp.Stroke.TailEnd, stroke.Width)
			}
			if headTrim > 0 || tailTrim > 0 {
				drawPath = trimOpenPathEnds(drawPath, headTrim, tailTrim)
			}
		}
		if use3DFrontProj {
			drawPath = dmlProject3DFrontPathWithZ(drawPath, sp.Scene3D, sp.Shape3D.Z, mergedBounds)
		}
		var partEff *SceneEffects
		if effects != nil && len(parts) == 1 && idx == 0 && len(out) == 0 && !hasHead && !hasTail {
			partEff = effects
		}
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     drawPath,
				Fill:     partFill,
				FillRule: gfxgo.FillNonZero,
				Stroke:   partStroke,
				Matrix:   mat,
				Opacity:  1,
				Effects:  partEff,
			},
		})
	}
	if stroke != nil && hasTangents && (hasHead || hasTail) {
		appendArrow := func(tip, dir gfxgo.Point, endSpec dmlLineEnd) {
			arrow, strokeOnly := buildLineArrowHeadEx(tip, dir, endSpec, stroke.Width)
			if arrow.Empty() {
				return
			}
			if strokeOnly {
				out = append(out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path: arrow,
						Stroke: &SceneStroke{
							Paint:      stroke.Paint,
							Width:      stroke.Width,
							Cap:        gfxgo.CapRound,
							Join:       gfxgo.JoinMiter,
							MiterLimit: 8.0,
						},
						Matrix:  mat,
						Opacity: 1,
					},
				})
				return
			}
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     arrow,
					Fill:     stroke.Paint,
					FillRule: gfxgo.FillNonZero,
					Matrix:   mat,
					Opacity:  1,
				},
			})
		}
		if hasHead {
			appendArrow(headTip, headDir, sp.Stroke.HeadEnd)
		}
		if hasTail {
			appendArrow(tailTip, tailDir, sp.Stroke.TailEnd)
		}
	}
	if effects != nil && len(out) > 0 && !(len(out) == 1 && out[0].Kind == SceneElementPath && out[0].Path != nil && out[0].Path.Effects == effects) {
		wrapped := make([]SceneElement, 0, len(out)+2)
		wrapped = append(wrapped, SceneElement{
			Kind:  SceneElementGroupPush,
			Group: &SceneGroup{Opacity: 1, Matrix: gfxgo.Identity(), Effects: effects},
		})
		wrapped = append(wrapped, out...)
		wrapped = append(wrapped, SceneElement{Kind: SceneElementGroupPop})
		return wrapped
	}
	return out
}

// isArrowLineEnd 判断端点规格是否声明了可见箭头
// 入参: e 线条端点规格
// 返回: bool 是否包含可见箭头
func isArrowLineEnd(e dmlLineEnd) bool {
	return e.Type != "" && e.Type != "none"
}

// pathEndTangents 提取开放路径起止点及其非零朝外切向方向用于箭头生成
// 入参: p 目标矢量路径
// 返回: gfxgo.Point 起点尖端坐标, gfxgo.Point 起点朝外切向向量, gfxgo.Point 终点尖端坐标, gfxgo.Point 终点朝外切向向量, bool 是否成功提取有效起止切向
func pathEndTangents(p gfxgo.Path) (headTip, headDir, tailTip, tailDir gfxgo.Point, ok bool) {
	var pts []gfxgo.Point
	for seg := range p.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove, gfxgo.VerbLine:
			pts = append(pts, seg.P0)
		case gfxgo.VerbQuad, gfxgo.VerbConic:
			pts = append(pts, seg.P0, seg.P1)
		case gfxgo.VerbCubic:
			pts = append(pts, seg.P0, seg.P1, seg.P2)
		}
	}
	if len(pts) < 2 {
		return gfxgo.Point{}, gfxgo.Point{}, gfxgo.Point{}, gfxgo.Point{}, false
	}
	headTip = pts[0]
	for i := 1; i < len(pts); i++ {
		d := headTip.Sub(pts[i])
		if d.LenSq() > 1e-10 {
			headDir = d
			break
		}
	}
	tailTip = pts[len(pts)-1]
	for i := len(pts) - 2; i >= 0; i-- {
		d := tailTip.Sub(pts[i])
		if d.LenSq() > 1e-10 {
			tailDir = d
			break
		}
	}
	if headDir.LenSq() <= 1e-10 || tailDir.LenSq() <= 1e-10 {
		return gfxgo.Point{}, gfxgo.Point{}, gfxgo.Point{}, gfxgo.Point{}, false
	}
	return headTip, headDir, tailTip, tailDir, true
}

// cloneSceneImageEffectsPtr 深拷贝SceneImageEffects指针及其内部指针字段
// 入参: e 源图像特效指针
// 返回: *SceneImageEffects 深拷贝后的图像特效指针
func cloneSceneImageEffectsPtr(e *SceneImageEffects) *SceneImageEffects {
	if e == nil {
		return nil
	}
	cp := *e
	if e.ColorFrom != nil {
		c := *e.ColorFrom
		cp.ColorFrom = &c
	}
	if e.ColorTo != nil {
		c := *e.ColorTo
		cp.ColorTo = &c
	}
	if e.ColorKeyHigh != nil {
		c := *e.ColorKeyHigh
		cp.ColorKeyHigh = &c
	}
	if e.ColorReplace != nil {
		c := *e.ColorReplace
		cp.ColorReplace = &c
	}
	if e.ColorMatrix != nil {
		m := *e.ColorMatrix
		cp.ColorMatrix = &m
	}
	if e.BlurGrow != nil {
		v := *e.BlurGrow
		cp.BlurGrow = &v
	}
	if e.FillOverlayColor != nil {
		c := *e.FillOverlayColor
		cp.FillOverlayColor = &c
	}
	return &cp
}

// cloneSceneLineEndPtr 深拷贝SceneLineEnd端点箭头指针
// 入参: e 源端点箭头指针
// 返回: *SceneLineEnd 深拷贝后的端点箭头指针
func cloneSceneLineEndPtr(e *SceneLineEnd) *SceneLineEnd {
	if e == nil {
		return nil
	}
	cp := *e
	return &cp
}

// cloneSceneEffectPtr 深拷贝单个SceneEffect视觉效果指针
// 入参: e 源视觉效果指针
// 返回: *SceneEffect 深拷贝后的视觉效果指针
func cloneSceneEffectPtr(e *SceneEffect) *SceneEffect {
	if e == nil {
		return nil
	}
	cp := *e
	if e.RotWithShape != nil {
		v := *e.RotWithShape
		cp.RotWithShape = &v
	}
	if e.Grow != nil {
		v := *e.Grow
		cp.Grow = &v
	}
	return &cp
}

// cloneScenePaint 深拷贝ScenePaint及其内含的全部色标、图像字节、图像特效与布尔指针
// 入参: p 源场景画刷
// 返回: ScenePaint 深拷贝后的场景画刷
func cloneScenePaint(p ScenePaint) ScenePaint {
	if p.Stops != nil {
		stops := make([]SceneGradientStop, len(p.Stops))
		copy(stops, p.Stops)
		p.Stops = stops
	}
	if p.ImageData != nil {
		p.ImageData = bytes.Clone(p.ImageData)
	}
	p.ImageEffects = cloneSceneImageEffectsPtr(p.ImageEffects)
	if p.RotWithShape != nil {
		v := *p.RotWithShape
		p.RotWithShape = &v
	}
	return p
}

// cloneScenePaintPtr 深拷贝ScenePaint指针
// 入参: p 源场景画刷指针
// 返回: *ScenePaint 深拷贝后的场景画刷指针
func cloneScenePaintPtr(p *ScenePaint) *ScenePaint {
	if p == nil {
		return nil
	}
	cp := cloneScenePaint(*p)
	return &cp
}

// cloneSceneStrokePtr 深拷贝SceneStroke指针及其画刷、虚线数组与起止箭头配置
// 入参: s 源场景描边指针
// 返回: *SceneStroke 深拷贝后的场景描边指针
func cloneSceneStrokePtr(s *SceneStroke) *SceneStroke {
	if s == nil {
		return nil
	}
	cp := *s
	cp.Paint = cloneScenePaint(s.Paint)
	if s.Dash != nil {
		dash := make([]float64, len(s.Dash))
		copy(dash, s.Dash)
		cp.Dash = dash
	}
	cp.HeadEnd = cloneSceneLineEndPtr(s.HeadEnd)
	cp.TailEnd = cloneSceneLineEndPtr(s.TailEnd)
	return &cp
}

// cloneSceneEffectsPtr 深拷贝SceneEffects指针及其包含的全部阴影、发光、柔边、倒影与模糊效果
// 入参: e 源场景效果集合指针
// 返回: *SceneEffects 深拷贝后的场景效果集合指针
func cloneSceneEffectsPtr(e *SceneEffects) *SceneEffects {
	if e == nil {
		return nil
	}
	return &SceneEffects{
		OuterShadow: cloneSceneEffectPtr(e.OuterShadow),
		InnerShadow: cloneSceneEffectPtr(e.InnerShadow),
		Glow:        cloneSceneEffectPtr(e.Glow),
		SoftEdge:    cloneSceneEffectPtr(e.SoftEdge),
		Reflection:  cloneSceneEffectPtr(e.Reflection),
		Blur:        cloneSceneEffectPtr(e.Blur),
	}
}

// buildSceneGlyph 按定位字形与字体目录构造SceneGlyph并在缺失本地字体时为东亚字符回退匹配字族
// 入参: fonts 字体目录, pg 定位后的字形信息, xOffset 相对文本段起点的水平偏移, family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: SceneGlyph 构造完成的场景字形
func buildSceneGlyph(fonts *fontCatalog, pg positionedGlyph, xOffset float64, family string, bold, italic bool) SceneGlyph {
	return buildSceneGlyphWithWeight(fonts, pg, xOffset, family, 0, bold, italic)
}

// buildSceneGlyphWithWeight 按定位字形、100..900字重与字体目录构造SceneGlyph并按需提取彩色图层
// 入参: fonts 字体目录, pg 定位后的字形信息, xOffset 相对文本段起点的水平偏移, family 目标字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体
// 返回: SceneGlyph 构造完成的场景字形
func buildSceneGlyphWithWeight(fonts *fontCatalog, pg positionedGlyph, xOffset float64, family string, weight int, bold, italic bool) SceneGlyph {
	sg := SceneGlyph{
		Rune:       pg.Rune,
		GID:        pg.GID,
		X:          xOffset + pg.X,
		XOffset:    pg.XOffset,
		YOffset:    pg.YOffset,
		Advance:    pg.Advance,
		FontFamily: family,
		Weight:     weight,
		Bold:       bold,
		Italic:     italic,
	}
	if pg.Color != nil {
		sg.BitmapData = pg.Color.BitmapData
		sg.BitmapFormat = pg.Color.BitmapFormat
		sg.BitmapMetrics = pg.Color.BitmapMetrics
	}
	if pg.Face != nil && (pg.GID != 0 || pg.Rune == ' ') {
		sg.face = pg.Face
		sg.FontData = pg.Face.RawData()
		sg.FontIndex = pg.Face.FaceIndex()
		if pg.Face.Info.Family != "" {
			sg.FontFamily = pg.Face.Info.Family
		}
		if pg.Color != nil && len(pg.Color.ColorLayers) > 0 {
			layers := make([]SceneColorGlyphLayer, 0, len(pg.Color.ColorLayers))
			for _, cl := range pg.Color.ColorLayers {
				if sl, ok := convertBaseColorLayer(fonts, pg.Face, cl); ok {
					layers = append(layers, sl)
				}
			}
			sg.ColorLayers = layers
		}
	} else if isCJKRune(pg.Rune) {
		if cjk := cjkFamilyForLatinFont(family); cjk != "" {
			sg.FontFamily = cjk
		}
	}
	return sg
}

// cloneOpenTypeFeaturesPtr 深拷贝OpenTypeFeatures指针及其布尔指针字段
// 入参: ot 源OpenType排版特性指针
// 返回: *OpenTypeFeatures 深拷贝后的排版特性指针
func cloneOpenTypeFeaturesPtr(ot *OpenTypeFeatures) *OpenTypeFeatures {
	if ot == nil {
		return nil
	}
	cp := *ot
	if ot.ContextualAlts != nil {
		v := *ot.ContextualAlts
		cp.ContextualAlts = &v
	}
	return &cp
}

// equalOpenTypeFeatures 比较两个可选OpenType高级排版特性配置指针内容是否等价
// 入参: a 首个OpenType特性指针, b 第二个OpenType特性指针
// 返回: bool 两者在值语义上是否一致
func equalOpenTypeFeatures(a, b *OpenTypeFeatures) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if (a.ContextualAlts == nil) != (b.ContextualAlts == nil) {
		return false
	}
	if a.ContextualAlts != nil && *a.ContextualAlts != *b.ContextualAlts {
		return false
	}
	return a.KernThreshold == b.KernThreshold && a.Ligatures == b.Ligatures && a.NumForm == b.NumForm && a.NumSpacing == b.NumSpacing && a.StylisticSetMask == b.StylisticSetMask && a.SmallCaps == b.SmallCaps
}

// buildSceneText 使用字体目录完成文本定位、行度量与轮廓提取并构造完整SceneText图元
// 入参: fonts 字体目录, x 左上角横坐标pt, y 左上角纵坐标pt, fontSize 字号pt, family 字体族名, bold 是否粗体, italic 是否斜体, color 文字颜色, text 文本内容
// 返回: *SceneText 构造完成的文本图元
func buildSceneText(fonts *fontCatalog, x, y, fontSize float64, family string, bold, italic bool, color gfxgo.Color, text string) *SceneText {
	return buildSceneTextWithOpenType(fonts, x, y, fontSize, family, 0, bold, italic, color, text, nil)
}

// buildSceneTextWithOpenType 按字重与OpenType高级特性完成文本定位、真实行度量与轮廓提取并构造完整SceneText图元
// 入参: fonts 字体目录, x 左上角横坐标pt, y 左上角纵坐标pt, fontSize 字号pt, family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, color 文字颜色, text 文本内容, ot OpenType高级排版特性配置
// 返回: *SceneText 构造完成的文本图元
func buildSceneTextWithOpenType(fonts *fontCatalog, x, y, fontSize float64, family string, weight int, bold, italic bool, color gfxgo.Color, text string, ot *OpenTypeFeatures) *SceneText {
	asc, desc, _ := fonts.lineMetricsWithWeight(family, weight, bold, italic, fontSize)
	posGlyphs, totalW := fonts.measureRunesWithOpenType(family, weight, bold, italic, fontSize, text, false, ot)
	glyphs := make([]SceneGlyph, 0, len(posGlyphs))
	for _, pg := range posGlyphs {
		glyphs = append(glyphs, buildSceneGlyphWithWeight(fonts, pg, 0, family, weight, bold, italic))
	}
	return &SceneText{
		X:          x,
		Y:          y,
		Width:      totalW,
		Height:     asc + desc,
		FontSize:   fontSize,
		Baseline:   y + asc,
		FontFamily: family,
		Weight:     weight,
		Bold:       bold,
		Italic:     italic,
		Color:      color,
		Text:       text,
		Glyphs:     glyphs,
		Matrix:     gfxgo.Identity(),
		OpenType:   cloneOpenTypeFeaturesPtr(ot),
	}
}

// buildBiDiSceneText 通过统一UAX #9分向与OpenType塑形管线构造含双向与阿拉伯文连写的完整SceneText图元
// 入参: fonts 字体目录, x 左上角横坐标pt, y 左上角纵坐标pt, fontSize 字号pt, family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, color 文字颜色, text 逻辑顺序文本, paraRTL 段落基础方向是否为RTL
// 返回: *SceneText 构造完成的双向文本图元
func buildBiDiSceneText(fonts *fontCatalog, x, y, fontSize float64, family string, weight int, bold, italic bool, color gfxgo.Color, text string, paraRTL bool) *SceneText {
	asc, desc, _ := fonts.lineMetricsWithWeight(family, weight, bold, italic, fontSize)
	runs, totalW := fonts.shapeBiDiTextRuns(family, weight, bold, italic, fontSize, text, paraRTL)
	glyphs := make([]SceneGlyph, 0, len(text))
	curX := 0.0
	for _, r := range runs {
		for _, pg := range r.Glyphs {
			glyphs = append(glyphs, buildSceneGlyphWithWeight(fonts, pg, curX, family, weight, bold, italic))
		}
		curX += r.Width
	}
	return &SceneText{
		X:          x,
		Y:          y,
		Width:      totalW,
		Height:     asc + desc,
		FontSize:   fontSize,
		Baseline:   y + asc,
		FontFamily: family,
		Weight:     weight,
		Bold:       bold,
		Italic:     italic,
		Color:      color,
		Text:       text,
		Glyphs:     glyphs,
		Matrix:     gfxgo.Identity(),
	}
}

// materializeSceneElementsOutlines 原地惰性物化场景元素切片中缺失的字形1-EM矢量轮廓与预解码位图字节
// 入参: elems 待物化的场景元素切片
func materializeSceneElementsOutlines(elems []SceneElement) {
	for i := range elems {
		switch elems[i].Kind {
		case SceneElementText:
			if elems[i].Text == nil {
				continue
			}
			glyphs := elems[i].Text.Glyphs
			for j := range glyphs {
				g := &glyphs[j]
				if !g.Outline.Empty() || g.face == nil || g.GID == 0 {
					continue
				}
				if p, ok, err := g.face.Outline(g.GID); err == nil && ok {
					g.Outline = p
				}
			}
		case SceneElementImage:
			img := elems[i].Image
			if img == nil || len(img.Data) > 0 || img.bitmap == nil || img.bitmap.surf == nil {
				continue
			}
			if data := img.bitmap.encodePNG(nil); len(data) > 0 {
				img.Data = data
				if img.Format == "" {
					img.Format = "png"
				}
			}
		}
	}
}

// materializePageSceneOutlines 为公开返回的PageScene惰性物化全部字形1-EM矢量轮廓与预解码位图字节，并在共享缓存场景下按需写时复制避免并发数据竞争
// 入参: scene 目标页面场景, shared 是否来自共享缓存只读场景
// 返回: *PageScene 字形轮廓与位图数据物化完成的页面场景
func materializePageSceneOutlines(scene *PageScene, shared bool) *PageScene {
	if scene == nil {
		return nil
	}
	if !shared {
		materializeSceneElementsOutlines(scene.Elements)
		return scene
	}
	needClone := false
	for i := range scene.Elements {
		el := &scene.Elements[i]
		switch el.Kind {
		case SceneElementText:
			if el.Text == nil {
				continue
			}
			for j := range el.Text.Glyphs {
				g := &el.Text.Glyphs[j]
				if g.Outline.Empty() && g.face != nil && g.GID != 0 {
					needClone = true
					break
				}
			}
		case SceneElementImage:
			if el.Image != nil && len(el.Image.Data) == 0 && el.Image.bitmap != nil && el.Image.bitmap.surf != nil {
				needClone = true
			}
		}
		if needClone {
			break
		}
	}
	if !needClone {
		return scene
	}
	cp := *scene
	cp.Elements = make([]SceneElement, len(scene.Elements))
	copy(cp.Elements, scene.Elements)
	for i := range cp.Elements {
		el := &cp.Elements[i]
		switch el.Kind {
		case SceneElementText:
			if el.Text == nil {
				continue
			}
			hasMissing := false
			for j := range el.Text.Glyphs {
				g := &el.Text.Glyphs[j]
				if g.Outline.Empty() && g.face != nil && g.GID != 0 {
					hasMissing = true
					break
				}
			}
			if !hasMissing {
				continue
			}
			tCopy := *el.Text
			tCopy.Glyphs = make([]SceneGlyph, len(el.Text.Glyphs))
			copy(tCopy.Glyphs, el.Text.Glyphs)
			for j := range tCopy.Glyphs {
				g := &tCopy.Glyphs[j]
				if !g.Outline.Empty() || g.face == nil || g.GID == 0 {
					continue
				}
				if p, ok, err := g.face.Outline(g.GID); err == nil && ok {
					g.Outline = p
				}
			}
			el.Text = &tCopy
		case SceneElementImage:
			if el.Image == nil || len(el.Image.Data) > 0 || el.Image.bitmap == nil || el.Image.bitmap.surf == nil {
				continue
			}
			imgCopy := *el.Image
			if data := imgCopy.bitmap.encodePNG(nil); len(data) > 0 {
				imgCopy.Data = data
				if imgCopy.Format == "" {
					imgCopy.Format = "png"
				}
			}
			el.Image = &imgCopy
		}
	}
	return &cp
}

// AddPath 向页面场景追加矢量路径元素
// 入参: p 待追加的矢量路径图元
func (s *PageScene) AddPath(p *ScenePath) {
	if s == nil || p == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementPath, Path: p})
}

// AddText 向页面场景追加文本元素
// 入参: t 待追加的文本图元
func (s *PageScene) AddText(t *SceneText) {
	if s == nil || t == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementText, Text: t})
}

// AddImage 向页面场景追加图像元素
// 入参: img 待追加的图像图元
func (s *PageScene) AddImage(img *SceneImage) {
	if s == nil || img == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementImage, Image: img})
}

// PushClip 向页面场景压入矢量裁剪区域
// 入参: clip 待压入的矢量裁剪配置
func (s *PageScene) PushClip(clip *SceneClip) {
	if s == nil || clip == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementClipPush, Clip: clip})
}

// PopClip 向页面场景弹出最近压入的矢量裁剪区域
func (s *PageScene) PopClip() {
	if s == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementClipPop})
}

// PushGroup 向页面场景压入透明合成组
// 入参: group 待压入的透明合成组配置
func (s *PageScene) PushGroup(group *SceneGroup) {
	if s == nil || group == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementGroupPush, Group: group})
}

// PopGroup 向页面场景弹出最近压入的透明合成组
func (s *PageScene) PopGroup() {
	if s == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementGroupPop})
}

// GlyphOutline 返回当前字形的1-EM空间矢量轮廓路径，优先使用已物化轮廓否则按内置字体面或FontData惰性提取
// 返回: gfxgo.Path 1-EM矢量轮廓路径, bool 是否存在有效轮廓
func (g SceneGlyph) GlyphOutline() (gfxgo.Path, bool) {
	if !g.Outline.Empty() {
		return g.Outline, true
	}
	if g.face != nil && g.GID != 0 {
		if p, ok, err := g.face.Outline(g.GID); err == nil && ok {
			return p, true
		}
	}
	if len(g.FontData) > 0 {
		if face, err := basefont.Parse(g.FontData, g.FontIndex); err == nil {
			gid := g.GID
			if gid == 0 && g.Rune != 0 {
				if mapped, ok := face.GlyphID(g.Rune); ok {
					gid = mapped
				}
			}
			if gid != 0 {
				if p, ok, err := face.Outline(gid); err == nil && ok {
					return p, true
				}
			}
		}
	}
	return gfxgo.Path{}, false
}

// ExtractPageText 从页面场景中提取完整文本与复合组变换后的世界坐标定位信息
// 返回: *PageText 页面结构化文本与定位片段集合
func (s *PageScene) ExtractPageText() *PageText {
	if s == nil {
		return &PageText{}
	}
	pt := &PageText{
		Page:   s.Index,
		Width:  s.Width,
		Height: s.Height,
	}
	var sb strings.Builder
	var lastY float64
	hasLast := false
	matStack := make([]gfxgo.Matrix, 0, 8)
	curMat := gfxgo.Identity()
	for _, el := range s.Elements {
		switch el.Kind {
		case SceneElementGroupPush:
			matStack = append(matStack, curMat)
			if el.Group != nil && !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
				curMat = curMat.Mul(el.Group.Matrix)
			}
		case SceneElementGroupPop:
			if len(matStack) > 0 {
				curMat = matStack[len(matStack)-1]
				matStack = matStack[:len(matStack)-1]
			}
		case SceneElementText:
			if el.Text == nil || el.Text.Text == "" {
				continue
			}
			t := el.Text
			effMat := curMat
			if !t.Matrix.IsZero() && !t.Matrix.IsIdentity() {
				effMat = effMat.Mul(t.Matrix)
			}
			if t.Vertical && isVerticalRotateMode(t.VerticalMode) {
				effMat = effMat.Mul(verticalRotateMatrix(t))
			}
			bounds := gfxgo.RectXYWH(t.X, t.Y, t.Width, t.Height)
			if !effMat.IsZero() && !effMat.IsIdentity() {
				bounds = bounds.Transform(effMat)
			}
			pt.Runs = append(pt.Runs, PageTextRun{
				Text:       t.Text,
				Bounds:     bounds,
				FontFamily: t.FontFamily,
				FontSize:   t.FontSize,
				Bold:       t.Bold,
				Italic:     t.Italic,
				LinkURI:    t.LinkURI,
			})
			effSize := t.FontSize
			if !effMat.IsZero() && !effMat.IsIdentity() {
				ap := effMat.AffineParams()
				if sy := math.Hypot(ap[2], ap[3]); sy > 1e-6 {
					effSize *= sy
				}
			}
			if hasLast {
				lineTol := math.Max(effSize*0.5, 4.0)
				if math.Abs(bounds.Min.Y-lastY) > lineTol {
					sb.WriteByte('\n')
				}
			}
			sb.WriteString(t.Text)
			lastY = bounds.Min.Y
			hasLast = true
		}
	}
	pt.Text = sb.String()
	return pt
}

// encodePNG 在需要字节流时并发安全地惰性将预解码表面编码为无损PNG并缓存结果
// 入参: enc 可复用PNG编码器（允许为nil）
// 返回: []byte 编码后的PNG字节切片
func (b *scenePredecodedBitmap) encodePNG(enc *gfxgo.PNGEncoder) []byte {
	if b == nil || b.surf == nil {
		return nil
	}
	b.pngOnce.Do(func() {
		rgba := b.surf.AsRGBA()
		if rgba == nil {
			rgba = surfaceToRGBA(b.surf)
		}
		if rgba == nil {
			return
		}
		var buf bytes.Buffer
		if err := gfxgo.EncodePNG(&buf, rgba, gfxgo.PNGEncodeOptions{CompressionLevel: 5, Encoder: enc}); err == nil {
			b.pngData = buf.Bytes()
		}
	})
	return b.pngData
}
