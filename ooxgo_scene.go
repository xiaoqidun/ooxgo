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
	"math"
	"sort"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"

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

// ColorGlyphCompositeClear 等常量定义OpenType COLR v1彩色字形标准合成与混合模式枚举
const (
	// ColorGlyphCompositeClear 表示清空目标区域
	ColorGlyphCompositeClear ColorGlyphCompositeMode = 0
	// ColorGlyphCompositeSrc 表示源覆盖目标
	ColorGlyphCompositeSrc ColorGlyphCompositeMode = 1
	// ColorGlyphCompositeDest 表示保留目标忽略源
	ColorGlyphCompositeDest ColorGlyphCompositeMode = 2
	// ColorGlyphCompositeSrcOver 表示标准源上叠目标合成
	ColorGlyphCompositeSrcOver ColorGlyphCompositeMode = 3
	// ColorGlyphCompositeDestOver 表示目标上叠源合成
	ColorGlyphCompositeDestOver ColorGlyphCompositeMode = 4
	// ColorGlyphCompositeSrcIn 表示取源在目标内的交集
	ColorGlyphCompositeSrcIn ColorGlyphCompositeMode = 5
	// ColorGlyphCompositeDestIn 表示取目标在源内的交集
	ColorGlyphCompositeDestIn ColorGlyphCompositeMode = 6
	// ColorGlyphCompositeSrcOut 表示取源在目标外的差集
	ColorGlyphCompositeSrcOut ColorGlyphCompositeMode = 7
	// ColorGlyphCompositeDestOut 表示取目标在源外的差集
	ColorGlyphCompositeDestOut ColorGlyphCompositeMode = 8
	// ColorGlyphCompositeSrcAtop 表示源叠加于目标不透明区域
	ColorGlyphCompositeSrcAtop ColorGlyphCompositeMode = 9
	// ColorGlyphCompositeDestAtop 表示目标叠加于源不透明区域
	ColorGlyphCompositeDestAtop ColorGlyphCompositeMode = 10
	// ColorGlyphCompositeXOR 表示源与目标异或合成
	ColorGlyphCompositeXOR ColorGlyphCompositeMode = 11
	// ColorGlyphCompositePlus 表示线性相加合成
	ColorGlyphCompositePlus ColorGlyphCompositeMode = 12
	// ColorGlyphCompositeScreen 表示滤色混合
	ColorGlyphCompositeScreen ColorGlyphCompositeMode = 13
	// ColorGlyphCompositeOverlay 表示叠加混合
	ColorGlyphCompositeOverlay ColorGlyphCompositeMode = 14
	// ColorGlyphCompositeDarken 表示变暗混合
	ColorGlyphCompositeDarken ColorGlyphCompositeMode = 15
	// ColorGlyphCompositeLighten 表示变亮混合
	ColorGlyphCompositeLighten ColorGlyphCompositeMode = 16
	// ColorGlyphCompositeColorDodge 表示颜色减淡混合
	ColorGlyphCompositeColorDodge ColorGlyphCompositeMode = 17
	// ColorGlyphCompositeColorBurn 表示颜色加深混合
	ColorGlyphCompositeColorBurn ColorGlyphCompositeMode = 18
	// ColorGlyphCompositeHardLight 表示强光混合
	ColorGlyphCompositeHardLight ColorGlyphCompositeMode = 19
	// ColorGlyphCompositeSoftLight 表示柔光混合
	ColorGlyphCompositeSoftLight ColorGlyphCompositeMode = 20
	// ColorGlyphCompositeDifference 表示差值混合
	ColorGlyphCompositeDifference ColorGlyphCompositeMode = 21
	// ColorGlyphCompositeExclusion 表示排除混合
	ColorGlyphCompositeExclusion ColorGlyphCompositeMode = 22
	// ColorGlyphCompositeMultiply 表示正片叠底混合
	ColorGlyphCompositeMultiply ColorGlyphCompositeMode = 23
	// ColorGlyphCompositeHue 表示色相混合
	ColorGlyphCompositeHue ColorGlyphCompositeMode = 24
	// ColorGlyphCompositeSaturation 表示饱和度混合
	ColorGlyphCompositeSaturation ColorGlyphCompositeMode = 25
	// ColorGlyphCompositeColor 表示颜色混合
	ColorGlyphCompositeColor ColorGlyphCompositeMode = 26
	// ColorGlyphCompositeLuminosity 表示明度混合
	ColorGlyphCompositeLuminosity ColorGlyphCompositeMode = 27
)

// ColorGlyphLayerOpPaint 等常量表示COLR彩色字形图层绘制、离屏组与裁切栈操作枚举
const (
	// ColorGlyphLayerOpPaint 表示绘制单个彩色矢量图层
	ColorGlyphLayerOpPaint ColorGlyphLayerOp = 0
	// ColorGlyphLayerOpPushGroup 表示压入离屏合成组
	ColorGlyphLayerOpPushGroup ColorGlyphLayerOp = 1
	// ColorGlyphLayerOpPopGroup 表示弹出离屏合成组
	ColorGlyphLayerOpPopGroup ColorGlyphLayerOp = 2
	// ColorGlyphLayerOpPushClip 表示压入彩色字形裁切区域
	ColorGlyphLayerOpPushClip ColorGlyphLayerOp = 3
	// ColorGlyphLayerOpPopClip 表示弹出彩色字形裁切区域
	ColorGlyphLayerOpPopClip ColorGlyphLayerOp = 4
)

// SceneOutlineAuto 等常量控制对外返回PageScene时字形1-EM矢量轮廓与预解码位图的生成策略
const (
	// SceneOutlineAuto 表示默认策略（PageScene自动预生成轮廓，ViewPageScene零拷贝视图按需惰性读取）
	SceneOutlineAuto SceneOutlineMode = iota
	// SceneOutlineSkip 表示跳过全量字形轮廓预生成与预解码位图重编码（需单个轮廓时调用SceneGlyph.GlyphOutline）
	SceneOutlineSkip
	// SceneOutlineAlways 表示始终预生成全部SceneGlyph.Outline与预解码位图字节
	SceneOutlineAlways
)

// 页面场景文本与字形连续Arena分块容量常量
const (
	sceneTextArenaChunk  = 64
	sceneGlyphArenaChunk = 512
)

// ScenePaintKind 定义场景填充或描边画刷类型
type ScenePaintKind uint8

// SceneElementKind 定义页面矢量语义场景元素类型
type SceneElementKind uint8

// SceneOutlineMode 定义页面场景字形轮廓与位图数据的生成策略枚举
type SceneOutlineMode uint8

// ColorGlyphCompositeMode 定义COLR v1彩色字形图层合成与混合模式
type ColorGlyphCompositeMode uint8

// ColorGlyphLayerOp 定义COLR彩色字形图层的绘制或组/裁切状态栈操作类型
type ColorGlyphLayerOp uint8

// SceneGradientStop 描述渐变色标的归一化位置与非预乘颜色
type SceneGradientStop struct {
	Offset float64
	Color  gfxgo.Color
}

// SceneImageEffectOp 表示图片特效管线中按声明顺序执行的单个色彩、透明或艺术滤镜操作
type SceneImageEffectOp struct {
	Kind                 string
	Alpha                float64
	Luminance            float64
	Contrast             float64
	Threshold            float64
	ColorFrom            *gfxgo.Color
	ColorTo              *gfxgo.Color
	ColorKeyHigh         *gfxgo.Color
	Duotone              [2]gfxgo.Color
	Color                *gfxgo.Color
	ColorMatrix          *[20]float64
	HSLHue               float64
	HSLSaturation        float64
	HSLLuminance         float64
	Amount               float64
	Radius               float64
	Grow                 *bool
	Blend                string
	Rect                 gfxgo.Rect
	ArtisticEffect       string
	ArtisticTransparency float64
	ArtisticRadius       float64
	ArtisticAmount       float64
	ArtisticScale        float64
	ArtisticCrackSpace   float64
}

// SceneImageEffects 描述图片的颜色调节、透明色替换、双色调、现代调色、艺术滤镜与平铺参数
type SceneImageEffects struct {
	AlphaModulateFixed    float64
	HasAlphaModulate      bool
	Luminance             float64
	Contrast              float64
	Grayscale             bool
	BiLevel               float64
	HasBiLevel            bool
	ColorFrom             *gfxgo.Color
	ColorTo               *gfxgo.Color
	ColorKeyHigh          *gfxgo.Color
	Duotone               [2]gfxgo.Color
	HasDuotone            bool
	ColorReplace          *gfxgo.Color
	ColorMatrix           *[20]float64
	HasTint               bool
	TintHue               float64
	TintAmount            float64
	HasHSL                bool
	HSLHue                float64
	HSLSaturation         float64
	HSLLuminance          float64
	BlurRadius            float64
	BlurGrow              *bool
	FillOverlayBlend      string
	FillOverlayColor      *gfxgo.Color
	HasAlphaBiLevel       bool
	AlphaBiLevel          float64
	AlphaInvert           bool
	HasAlphaReplace       bool
	AlphaReplace          float64
	AlphaCeiling          bool
	AlphaFloor            bool
	Brightness            float64
	BrightnessContrast    float64
	HasBrightnessContrast bool
	HasSaturation         bool
	Saturation            float64
	HasColorTemperature   bool
	ColorTemperature      float64
	HasSharpenSoften      bool
	SharpenSoften         float64
	HasBackgroundRemoval  bool
	BackgroundRemovalRect gfxgo.Rect
	ArtisticEffect        string
	ArtisticTransparency  float64
	ArtisticRadius        float64
	ArtisticAmount        float64
	ArtisticScale         float64
	ArtisticCrackSpace    float64
	Tile                  bool
	TileScaleX            float64
	TileScaleY            float64
	TileOffsetX           float64
	TileOffsetY           float64
	TileFlip              string
	TileAlign             string
	Ops                   []SceneImageEffectOp
}

// SceneEffect 描述单个阴影、发光、柔边、倒影或模糊视觉效果参数，RotateWithShape缺省时OuterShadow为true而InnerShadow与Reflection为false以匹配Office显示效果
type SceneEffect struct {
	Blur             float64
	Distance         float64
	Direction        float64
	Radius           float64
	Color            gfxgo.Color
	ScaleX           float64
	ScaleY           float64
	SkewX            float64
	SkewY            float64
	Align            string
	Preset           string
	StartAlpha       float64
	EndAlpha         float64
	StartPosition    float64
	EndPosition      float64
	HasEndPosition   bool
	FadeDirection    float64
	HasFadeDirection bool
	RotateWithShape  *bool
	Grow             *bool
}

// SceneEffectOp 描述<a:effectDag>中按声明顺序执行的扩展色彩、混合或轮廓滤镜节点
type SceneEffectOp struct {
	Kind       string
	Blend      string
	Color      *gfxgo.Color
	Radius     float64
	Hue        float64
	Saturation float64
	Luminance  float64
	Brightness float64
	Contrast   float64
	Amount     float64
}

// SceneEffects 描述图元或合成组挂载的视觉效果集合
type SceneEffects struct {
	OuterShadow *SceneEffect
	InnerShadow *SceneEffect
	Glow        *SceneEffect
	SoftEdge    *SceneEffect
	Reflection  *SceneEffect
	Blur        *SceneEffect
	DAGOps      []SceneEffectOp
}

// ScenePaintExtra 描述渐变、图案与图像画刷的扩展配置
type ScenePaintExtra struct {
	BackgroundColor gfxgo.Color
	Start           gfxgo.Point
	End             gfxgo.Point
	StartRadius     float64
	Radius          float64
	StartAngle      float64
	EndAngle        float64
	Spread          gfxgo.SpreadMode
	Stops           []SceneGradientStop
	Bounds          gfxgo.Rect
	FillToRect      [4]float64
	TileRect        gfxgo.Rect
	GradientFlip    string
	PathType        string
	Pattern         string
	ImageData       []byte
	ImageFormat     string
	Tile            bool
	TileScaleX      float64
	TileScaleY      float64
	TileOffsetX     float64
	TileOffsetY     float64
	TileFlip        string
	TileAlign       string
	Crop            gfxgo.Rect
	ImageEffects    *SceneImageEffects
	RotateWithShape *bool
	Homography      *gfxgo.Matrix
}

// ScenePaint 描述纯色、线性渐变、径向渐变、扫描渐变、路径渐变、图案与图片画刷
type ScenePaint struct {
	Kind  ScenePaintKind
	Color gfxgo.Color
	Extra *ScenePaintExtra
}

// SceneLineEnd 描述矢量描边起止端点的箭头类型与宽高档位
type SceneLineEnd struct {
	Type   string
	Width  string
	Length string
}

// SceneStrokeExtra 描述矢量描边的虚线、起止箭头、复合线型与对齐方式扩展配置
type SceneStrokeExtra struct {
	Dash       []float64
	DashOffset float64
	HeadEnd    *SceneLineEnd
	TailEnd    *SceneLineEnd
	Compound   string
	Align      string
}

// SceneStroke 描述矢量路径的描边画刷、线宽、端点、连接、斜接上限与扩展配置
type SceneStroke struct {
	Paint      ScenePaint
	Width      float64
	Cap        gfxgo.LineCap
	Join       gfxgo.LineJoin
	MiterLimit float64
	Extra      *SceneStrokeExtra
}

// SceneColorGlyphLayer 描述COLR v0/v1彩色字形的单个矢量图层及其颜色、渐变、裁切与合成信息
type SceneColorGlyphLayer struct {
	Outline           gfxgo.Path
	Color             gfxgo.Color
	UseForeground     bool
	Paint             *ScenePaint
	StopUseForeground []bool
	Alpha             float64
	HasClipBox        bool
	ClipBox           gfxgo.Rect
	ClipOutline       gfxgo.Path
	CompositeMode     ColorGlyphCompositeMode
	HasComposite      bool
	LayerOp           ColorGlyphLayerOp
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
	DrawOutlines bool
}

// SceneGlyphFont 描述跨字形共享的只读字体引用、物理粗斜体属性与可变字体轴坐标
// Data为只读不可变原始字体字节切片，跨同文档页面共享，调用方不得原地修改
type SceneGlyphFont struct {
	face            *basefont.Face
	Family          string
	Data            []byte
	Index           int
	Weight          int
	Bold            bool
	Italic          bool
	VariationCoords []float32
}

// SceneGlyphExtra 描述字形的1-EM矢量轮廓、彩色图层、位图与多码点簇扩展数据
type SceneGlyphExtra struct {
	Outline       gfxgo.Path
	ColorLayers   []SceneColorGlyphLayer
	BitmapData    []byte
	BitmapFormat  string
	Cluster       string
	BitmapMetrics SceneColorGlyphMetrics
}

// SceneGlyph 描述文本片段中单个定位字形的语义码点、坐标偏移、共享字体引用与按需扩展数据
// Bold/Italic表示Run请求的粗斜体样式，物理粗斜体属性位于共享只读Font字段中
type SceneGlyph struct {
	Font            *SceneGlyphFont
	Extra           *SceneGlyphExtra
	X               float64
	XOffset         float64
	YOffset         float64
	Advance         float64
	Rune            rune
	GID             uint16
	Bold            bool
	Italic          bool
	RotatedVertical bool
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

// sceneBlobRef 按首字节地址与长度唯一标识同页共享的只读字体字节切片
type sceneBlobRef struct {
	ptr *byte
	n   int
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

// SceneGroup 描述带统一不透明度、混合模式、隔离标志、局部矩阵与视觉效果的合成透明组
type SceneGroup struct {
	Opacity   float64
	BlendMode gfxgo.BlendMode
	Isolated  bool
	Matrix    gfxgo.Matrix
	Effects   *SceneEffects
}

// SceneElement 表示页面场景显示列表中的单个图元或状态栈指令
type SceneElement struct {
	Kind           SceneElementKind
	SourceRef      string
	ShapeID        string
	ObjectName     string
	ParagraphIndex int
	BuildTarget    string
	BlendMode      gfxgo.BlendMode
	Path           *ScenePath
	Text           *SceneText
	Image          *SceneImage
	Clip           *SceneClip
	Group          *SceneGroup
}

// SceneLink 描述页面上的语义超链接热点区域与目标地址或页码（URI非空一律视为外部链接，仅URI为空且TargetPage>=0视为0基内部页跳转，TargetY为可选目标页纵坐标pt）
type SceneLink struct {
	Bounds     gfxgo.Rect
	URI        string
	TargetPage int
	TargetY    float64
}

// SceneTableCell 描述语义表格中单个单元格的行列跨度、边界、边框、表头标记与文本内容
type SceneTableCell struct {
	Row           int
	Col           int
	RowSpan       int
	ColSpan       int
	Bounds        gfxgo.Rect
	Text          string
	Align         string
	VerticalAlign string
	Background    *gfxgo.Color
	Borders       [4]*SceneStroke
	IsHeader      bool
}

// SceneTable 描述页面上结构化表格的网格尺寸、工作表溯源与单元格集合
type SceneTable struct {
	ID         string
	SheetName  string
	StartRow   int
	StartCol   int
	Bounds     gfxgo.Rect
	Rows       int
	Cols       int
	ColWidths  []float64
	RowHeights []float64
	Cells      []SceneTableCell
}

// OutlineItem 描述文档大纲目录树中的单个导航条目（Page为0基页码索引）
type OutlineItem struct {
	Title    string
	Level    int
	Page     int
	Top      float64
	Children []OutlineItem
}

// PageTextRun 描述页面提取文本中带几何边界、逐字符簇矩形与样式信息的单个片段
type PageTextRun struct {
	Text       string
	Bounds     gfxgo.Rect
	CharBounds []gfxgo.Rect
	FontFamily string
	FontSize   float64
	Bold       bool
	Italic     bool
	LinkURI    string
}

// PageText 描述单页结构化文本与定位片段集合（Page为0基页码索引）
type PageText struct {
	Page   int
	Width  float64
	Height float64
	Text   string
	Runs   []PageTextRun
}

// PageScene 描述单页统一矢量与语义场景（Index为0基页码索引，坐标统一采用标准pt，原点左上角、Y轴向下）
type PageScene struct {
	Index      int
	Width      float64
	Height     float64
	Background gfxgo.Color
	Elements   []SceneElement
	Links      []SceneLink
	Tables     []SceneTable
	textArena  []SceneText
	glyphArena []SceneGlyph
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
		Kind: ScenePaintLinear,
		Extra: &ScenePaintExtra{
			Start: start,
			End:   end,
			Stops: cp,
		},
	}
}

// RadialScenePaint 构造径向渐变场景画刷
// 入参: center 渐变圆心, radius 渐变半径, stops 渐变色标切片
// 返回: ScenePaint 径向渐变场景画刷
func RadialScenePaint(center gfxgo.Point, radius float64, stops []SceneGradientStop) ScenePaint {
	cp := make([]SceneGradientStop, len(stops))
	copy(cp, stops)
	return ScenePaint{
		Kind: ScenePaintRadial,
		Extra: &ScenePaintExtra{
			Start:  center,
			End:    center,
			Radius: radius,
			Stops:  cp,
		},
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
		Kind: ScenePaintPathGradient,
		Extra: &ScenePaintExtra{
			Bounds:     bounds,
			FillToRect: fillToRect,
			PathType:   pathType,
			Stops:      cp,
		},
	}
}

// SweepScenePaint 构造扫描渐变场景画刷
// 入参: center 渐变中心点, startAngle 起始扫描角度（弧度）, endAngle 终止扫描角度（弧度）, stops 渐变色标切片
// 返回: ScenePaint 扫描渐变场景画刷
func SweepScenePaint(center gfxgo.Point, startAngle, endAngle float64, stops []SceneGradientStop) ScenePaint {
	cp := make([]SceneGradientStop, len(stops))
	copy(cp, stops)
	return ScenePaint{
		Kind: ScenePaintSweep,
		Extra: &ScenePaintExtra{
			Start:      center,
			StartAngle: startAngle,
			EndAngle:   endAngle,
			Stops:      cp,
		},
	}
}

// PatternScenePaint 构造预置图案场景画刷
// 入参: pattern 预置图案名称, fg 前景色, bg 背景色
// 返回: ScenePaint 预置图案场景画刷
func PatternScenePaint(pattern string, fg, bg gfxgo.Color) ScenePaint {
	return ScenePaint{
		Kind:  ScenePaintPattern,
		Color: fg,
		Extra: &ScenePaintExtra{
			Pattern:         pattern,
			BackgroundColor: bg,
		},
	}
}

// ImageScenePaint 构造图像纹理场景画刷
// 入参: data 图像原始编码字节, format 图像格式标识, bounds 图像目标绘制边界
// 返回: ScenePaint 图像纹理场景画刷
func ImageScenePaint(data []byte, format string, bounds gfxgo.Rect) ScenePaint {
	return ScenePaint{
		Kind: ScenePaintImage,
		Extra: &ScenePaintExtra{
			ImageData:   data,
			ImageFormat: format,
			Bounds:      bounds,
		},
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
		if fill.HasRotateWithShape && p.Kind != ScenePaintNone && p.Kind != ScenePaintSolid {
			rw := fill.RotateWithShape
			p.ensureExtra().RotateWithShape = &rw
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
		stops := resolveDMLGradStops(fill.GradientStops, theme, clrMap, phColor)
		if len(stops) == 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		if len(stops) == 1 {
			return SolidScenePaint(stops[0].Color)
		}
		hasTileRect := fill.TileRect.L != 0 || fill.TileRect.T != 0 || fill.TileRect.R != 0 || fill.TileRect.B != 0
		gb := bounds
		if hasTileRect {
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
		rad := fill.GradientAngle * math.Pi / 180.0
		dx, dy := math.Cos(rad), math.Sin(rad)
		if !fill.HasGradientScaled || fill.GradientScaled {
			sx, sy := dx/w, dy/h
			norm := math.Hypot(sx, sy)
			if norm > 1e-9 {
				dx, dy = sx/norm, sy/norm
			}
		}
		halfLen := 0.5 * (math.Abs(w*dx) + math.Abs(h*dy))
		if halfLen <= 1e-6 {
			halfLen = 0.5
		}
		p := LinearScenePaint(
			gfxgo.Pt(cx-dx*halfLen, cy-dy*halfLen),
			gfxgo.Pt(cx+dx*halfLen, cy+dy*halfLen),
			stops,
		)
		pe := p.ensureExtra()
		pe.Bounds = bounds
		if hasTileRect {
			pe.TileRect = gb
		}
		flipMode := strings.ToLower(strings.TrimSpace(fill.GradientFlip))
		if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
			pe.GradientFlip = flipMode
			pe.Spread = gfxgo.SpreadReflect
		} else if hasTileRect {
			pe.Spread = gfxgo.SpreadRepeat
		}
		return applyRotFlag(p)
	case dmlFillPathGrad:
		stops := resolveDMLGradStops(fill.GradientStops, theme, clrMap, phColor)
		if len(stops) == 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		if len(stops) == 1 {
			return SolidScenePaint(stops[0].Color)
		}
		hasTileRect := fill.TileRect.L != 0 || fill.TileRect.T != 0 || fill.TileRect.R != 0 || fill.TileRect.B != 0
		gb := bounds
		if hasTileRect {
			bw, bh := bounds.Width(), bounds.Height()
			x0 := bounds.Min.X + bw*fill.TileRect.L
			y0 := bounds.Min.Y + bh*fill.TileRect.T
			x1 := bounds.Max.X - bw*fill.TileRect.R
			y1 := bounds.Max.Y - bh*fill.TileRect.B
			if x1 > x0 && y1 > y0 {
				gb = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
			}
		}
		flipMode := strings.ToLower(strings.TrimSpace(fill.GradientFlip))
		ft := fill.FillToRect
		if fill.PathType == "rect" || fill.PathType == "shape" {
			p := PathGradientScenePaint(bounds, [4]float64{ft.L, ft.T, ft.R, ft.B}, fill.PathType, stops)
			pe := p.ensureExtra()
			if hasTileRect {
				pe.TileRect = gb
				pe.Spread = gfxgo.SpreadRepeat
			}
			if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
				pe.GradientFlip = flipMode
				pe.Spread = gfxgo.SpreadReflect
			}
			return applyRotFlag(p)
		}
		w, h := gb.Width(), gb.Height()
		cx, cy := gb.Center().X, gb.Center().Y
		if ft.L != 0 || ft.T != 0 || ft.R != 0 || ft.B != 0 {
			fx := clamp01(0.5 * (ft.L + (1.0 - ft.R)))
			fy := clamp01(0.5 * (ft.T + (1.0 - ft.B)))
			cx = gb.Min.X + w*fx
			cy = gb.Min.Y + h*fy
		}
		center := gfxgo.Pt(cx, cy)
		r := math.Max(
			math.Max(center.Dist(gb.Min), center.Dist(gb.Max)),
			math.Max(center.Dist(gfxgo.Pt(gb.Max.X, gb.Min.Y)), center.Dist(gfxgo.Pt(gb.Min.X, gb.Max.Y))),
		)
		if r <= 1e-6 {
			r = 1
		}
		p := RadialScenePaint(center, r, stops)
		pe := p.ensureExtra()
		pe.Bounds = bounds
		pe.FillToRect = [4]float64{ft.L, ft.T, ft.R, ft.B}
		pe.PathType = fill.PathType
		if pe.PathType == "" {
			pe.PathType = "circle"
		}
		if hasTileRect {
			pe.TileRect = gb
			pe.Spread = gfxgo.SpreadRepeat
		}
		if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
			pe.GradientFlip = flipMode
			pe.Spread = gfxgo.SpreadReflect
		}
		return applyRotFlag(p)
	case dmlFillPattern:
		fg, hasFG := theme.resolveColor(fill.Color, clrMap, phColor)
		bg, hasBG := theme.resolveColor(fill.BackgroundColor, clrMap, phColor)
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
	}
	hasHead := isArrowLineEnd(st.HeadEnd)
	hasTail := isArrowLineEnd(st.TailEnd)
	if len(dash) > 0 || st.Compound != "" || st.Align != "" || hasHead || hasTail {
		ext := &SceneStrokeExtra{
			Dash:     dash,
			Compound: st.Compound,
			Align:    st.Align,
		}
		if hasHead {
			ext.HeadEnd = &SceneLineEnd{Type: st.HeadEnd.Type, Width: st.HeadEnd.Width, Length: st.HeadEnd.Length}
		}
		if hasTail {
			ext.TailEnd = &SceneLineEnd{Type: st.TailEnd.Type, Width: st.TailEnd.Width, Length: st.TailEnd.Length}
		}
		out.Extra = ext
	}
	return out
}

// dmlBlipEffectsToSceneImageEffects 将DrawingML图像特效与平铺参数转换为SceneImageEffects
// 入参: fill DrawingML图像填充样式, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: *SceneImageEffects 场景图像特效配置，无特效且不平铺时返回nil
func dmlBlipEffectsToSceneImageEffects(fill dmlFill, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) *SceneImageEffects {
	be := fill.BlipEffects
	has := len(be.Ops) > 0 || be.HasAlphaModulate || be.Luminance != 0 || be.Contrast != 0 || be.Grayscale || be.HasBiLevel || be.HasColorChange || be.HasDuotone || be.HasColorReplace || be.HasTint || be.HasHSL || be.BlurRadius > 0 || be.HasFillOverlay || be.HasAlphaBiLevel || be.AlphaInvert || be.HasAlphaReplace || be.AlphaCeiling || be.AlphaFloor || be.HasBrightnessContrast || be.HasSaturation || be.HasColorTemperature || be.HasSharpenSoften || be.HasBackgroundRemoval || be.ArtisticEffect != "" || fill.Tile
	if !has {
		return nil
	}
	eff := &SceneImageEffects{
		AlphaModulateFixed:    be.AlphaModulateFixed,
		HasAlphaModulate:      be.HasAlphaModulate,
		Luminance:             be.Luminance,
		Contrast:              be.Contrast,
		Grayscale:             be.Grayscale,
		BiLevel:               be.BiLevel,
		HasBiLevel:            be.HasBiLevel,
		HasTint:               be.HasTint,
		TintHue:               be.TintHue,
		TintAmount:            be.TintAmount,
		HasHSL:                be.HasHSL,
		HSLHue:                be.HSLHue,
		HSLSaturation:         be.HSLSaturation,
		HSLLuminance:          be.HSLLuminance,
		BlurRadius:            be.BlurRadius,
		HasAlphaBiLevel:       be.HasAlphaBiLevel,
		AlphaBiLevel:          be.AlphaBiLevel,
		AlphaInvert:           be.AlphaInvert,
		HasAlphaReplace:       be.HasAlphaReplace,
		AlphaReplace:          be.AlphaReplace,
		AlphaCeiling:          be.AlphaCeiling,
		AlphaFloor:            be.AlphaFloor,
		Brightness:            be.Brightness,
		BrightnessContrast:    be.BrightnessContrast,
		HasBrightnessContrast: be.HasBrightnessContrast,
		HasSaturation:         be.HasSaturation,
		Saturation:            be.Saturation,
		HasColorTemperature:   be.HasColorTemperature,
		ColorTemperature:      be.ColorTemperature,
		HasSharpenSoften:      be.HasSharpenSoften,
		SharpenSoften:         be.SharpenSoften,
		HasBackgroundRemoval:  be.HasBackgroundRemoval,
		BackgroundRemovalRect: dmlSrcRectToCrop(be.BackgroundRemovalRect),
		ArtisticEffect:        be.ArtisticEffect,
		ArtisticTransparency:  be.ArtisticTransparency,
		ArtisticRadius:        be.ArtisticRadius,
		ArtisticAmount:        be.ArtisticAmount,
		ArtisticScale:         be.ArtisticScale,
		ArtisticCrackSpace:    be.ArtisticCrackSpace,
		Tile:                  fill.Tile,
		TileScaleX:            fill.TileSpec.SX,
		TileScaleY:            fill.TileSpec.SY,
		TileOffsetX:           fill.TileSpec.TX,
		TileOffsetY:           fill.TileSpec.TY,
		TileFlip:              fill.TileSpec.Flip,
		TileAlign:             fill.TileSpec.Align,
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
	if be.HasColorChange {
		cf, okF := theme.resolveColor(be.ColorFrom, clrMap, phColor)
		ct, okT := theme.resolveColor(be.ColorTo, clrMap, phColor)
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
	if be.HasColorReplace {
		if cr, ok := theme.resolveColor(be.ColorReplace, clrMap, phColor); ok {
			eff.ColorReplace = &cr
		}
	}
	if len(be.Ops) > 0 {
		ops := make([]SceneImageEffectOp, 0, len(be.Ops))
		for _, rawOp := range be.Ops {
			op := SceneImageEffectOp{
				Kind:                 rawOp.Kind,
				Alpha:                rawOp.Alpha,
				Luminance:            rawOp.Luminance,
				Contrast:             rawOp.Contrast,
				Threshold:            rawOp.Threshold,
				HSLHue:               rawOp.HSLHue,
				HSLSaturation:        rawOp.HSLSaturation,
				HSLLuminance:         rawOp.HSLLuminance,
				Amount:               rawOp.Amount,
				Radius:               rawOp.Radius,
				Blend:                rawOp.Blend,
				Rect:                 dmlSrcRectToCrop(rawOp.Rect),
				ArtisticEffect:       rawOp.ArtisticEffect,
				ArtisticTransparency: rawOp.ArtisticTransparency,
				ArtisticRadius:       rawOp.ArtisticRadius,
				ArtisticAmount:       rawOp.ArtisticAmount,
				ArtisticScale:        rawOp.ArtisticScale,
				ArtisticCrackSpace:   rawOp.ArtisticCrackSpace,
			}
			if rawOp.HasGrow {
				gv := rawOp.Grow
				op.Grow = &gv
			}
			switch rawOp.Kind {
			case "clrChange":
				cf, okF := theme.resolveColor(rawOp.ColorFrom, clrMap, phColor)
				ct, okT := theme.resolveColor(rawOp.ColorTo, clrMap, phColor)
				if !okF || !okT {
					continue
				}
				op.ColorFrom = &cf
				op.ColorTo = &ct
			case "duotone":
				c0, ok0 := theme.resolveColor(rawOp.Duotone[0], clrMap, phColor)
				c1, ok1 := theme.resolveColor(rawOp.Duotone[1], clrMap, phColor)
				if !ok0 || !ok1 {
					continue
				}
				op.Duotone = [2]gfxgo.Color{c0, c1}
			case "clrRepl", "fillOverlay":
				c, ok := theme.resolveColor(rawOp.Color, clrMap, phColor)
				if !ok {
					continue
				}
				op.Color = &c
			}
			ops = append(ops, op)
		}
		if len(ops) > 0 {
			eff.Ops = ops
		}
	}
	return eff
}

// dmlEffectsToSceneEffects 将DrawingML效果列表求值为统一SceneEffects结构
// 入参: eff DrawingML效果集合, theme 文档主题数据, clrMap 颜色槽位映射表, phColor 占位符基准色
// 返回: *SceneEffects 场景视觉效果集合，无生效效果时返回nil
func dmlEffectsToSceneEffects(eff dmlEffects, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) *SceneEffects {
	if !eff.OuterShadow.Has && !eff.InnerShadow.Has && !eff.Glow.Has && !eff.SoftEdge.Has && !eff.Reflection.Has && !eff.Blur.Has && !eff.PrstShadow.Has && len(eff.DAGOps) == 0 {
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
			Blur:      eff.OuterShadow.BlurRad,
			Distance:  eff.OuterShadow.Distance,
			Direction: eff.OuterShadow.Direction,
			Color:     c,
			ScaleX:    sx,
			ScaleY:    sy,
			SkewX:     eff.OuterShadow.KX,
			SkewY:     eff.OuterShadow.KY,
			Align:     eff.OuterShadow.Align,
		}
		if eff.OuterShadow.HasRotateWithShape {
			rw := eff.OuterShadow.RotateWithShape
			sh.RotateWithShape = &rw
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
			Blur:      blur,
			Distance:  eff.PrstShadow.Distance,
			Direction: eff.PrstShadow.Direction,
			Color:     c,
			ScaleX:    1,
			ScaleY:    1,
			Preset:    eff.PrstShadow.Prst,
		}
	}
	if eff.InnerShadow.Has {
		c, ok := theme.resolveColor(eff.InnerShadow.Color, clrMap, phColor)
		if !ok {
			c = gfxgo.Color{R: 0, G: 0, B: 0, A: 0.5}
		}
		out.InnerShadow = &SceneEffect{
			Blur:      eff.InnerShadow.BlurRad,
			Distance:  eff.InnerShadow.Distance,
			Direction: eff.InnerShadow.Direction,
			Color:     c,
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
		endPos := eff.Reflection.EndPosition
		if !eff.Reflection.HasEndPosition && endPos == 0 {
			endPos = 1
		}
		rf := &SceneEffect{
			Blur:             eff.Reflection.BlurRad,
			Distance:         eff.Reflection.Distance,
			Direction:        eff.Reflection.Direction,
			StartAlpha:       eff.Reflection.StA,
			EndAlpha:         eff.Reflection.EndA,
			StartPosition:    eff.Reflection.StartPosition,
			EndPosition:      endPos,
			HasEndPosition:   eff.Reflection.HasEndPosition,
			FadeDirection:    eff.Reflection.FadeDirection,
			HasFadeDirection: eff.Reflection.HasFadeDirection,
			ScaleX:           sx,
			ScaleY:           sy,
			SkewX:            eff.Reflection.KX,
			SkewY:            eff.Reflection.KY,
			Align:            eff.Reflection.Align,
		}
		if eff.Reflection.HasRotateWithShape {
			rw := eff.Reflection.RotateWithShape
			rf.RotateWithShape = &rw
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
	if len(eff.DAGOps) > 0 {
		ops := make([]SceneEffectOp, 0, len(eff.DAGOps))
		for _, op := range eff.DAGOps {
			so := SceneEffectOp{
				Kind:       op.Kind,
				Blend:      op.Blend,
				Radius:     op.Radius,
				Hue:        op.Hue,
				Saturation: op.Saturation,
				Luminance:  op.Luminance,
				Brightness: op.Brightness,
				Contrast:   op.Contrast,
				Amount:     op.Amount,
			}
			if op.Color.Kind != dmlColorNone {
				if c, ok := theme.resolveColor(op.Color, clrMap, phColor); ok {
					cc := c
					so.Color = &cc
				}
			}
			ops = append(ops, so)
		}
		out.DAGOps = ops
	}
	if out.OuterShadow == nil && out.InnerShadow == nil && out.Glow == nil && out.SoftEdge == nil && out.Reflection == nil && out.Blur == nil && len(out.DAGOps) == 0 {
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
	pe := p.ensureExtra()
	switch p.Kind {
	case ScenePaintLinear:
		pe.Start = inv.TransformPoint(pe.Start)
		pe.End = inv.TransformPoint(pe.End)
		pe.Bounds = groupBounds.Transform(inv)
	case ScenePaintRadial:
		pe.Start = inv.TransformPoint(pe.Start)
		pe.End = inv.TransformPoint(pe.End)
		a := inv.AffineParams()
		sc := 0.5 * (math.Hypot(a[0], a[1]) + math.Hypot(a[2], a[3]))
		if sc > 1e-6 {
			pe.Radius *= sc
			pe.StartRadius *= sc
		}
		pe.Bounds = groupBounds.Transform(inv)
	case ScenePaintSweep:
		pe.Start = inv.TransformPoint(pe.Start)
		pe.Bounds = groupBounds.Transform(inv)
	case ScenePaintPathGradient, ScenePaintImage:
		pe.Bounds = groupBounds.Transform(inv)
	}
	if !pe.TileRect.Empty() {
		pe.TileRect = pe.TileRect.Transform(inv)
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
		if paint.Extra != nil && len(paint.Extra.Stops) > 0 {
			ext := *paint.Extra
			stops := make([]SceneGradientStop, len(ext.Stops))
			for i, s := range ext.Stops {
				stops[i] = SceneGradientStop{Offset: s.Offset, Color: adjustColorForGeomFillMode(s.Color, mode)}
			}
			ext.Stops = stops
			out.Extra = &ext
		}
	case ScenePaintPattern:
		out.Color = adjustColorForGeomFillMode(paint.Color, mode)
		if paint.Extra != nil {
			ext := *paint.Extra
			ext.BackgroundColor = adjustColorForGeomFillMode(ext.BackgroundColor, mode)
			out.Extra = &ext
		}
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

// mergeGeomPartsPathForExtrusion 仅合并允许3D挤出(extrusionOk!=0)的子路径片段供3D挤出建模使用
// 入参: parts 几何子路径片段切片
// 返回: gfxgo.Path 可参与3D挤出的合并矢量路径
func mergeGeomPartsPathForExtrusion(parts []dmlGeomPathPart) gfxgo.Path {
	if len(parts) == 0 {
		return gfxgo.Path{}
	}
	var pb gfxgo.PathBuilder
	for _, pt := range parts {
		if !pt.NoExtrusion && !pt.Path.Empty() {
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
	if sp.CustomGeometry != nil {
		parts = buildCustomGeometryParts(*sp.CustomGeometry, w, h)
	} else {
		parts = buildPresetGeometryParts(sp.PresetGeometry, w, h, sp.AdjustValues)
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
	frontZ := dmlFrontFaceZ(sp.Shape3D, mergedBounds)
	clipMergedPath := mergedPath
	if use3DFrontProj {
		clipMergedPath = dmlProject3DFrontPathWithZ(mergedPath, sp.Scene3D, frontZ, mergedBounds)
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
			noRotImg := effFill.HasRotateWithShape && !effFill.RotateWithShape && (sp.Transform.Rot != 0 || sp.Transform.FlipH || sp.Transform.FlipV)
			imgBounds := localBounds
			imgMat := mat
			grpBlipClip := false
			if useGroupFill && !groupBounds.Empty() {
				if inv, ok := childToGroupMat.Invert(); ok {
					imgBounds = groupBounds
					imgMat = mat.Mul(inv)
					grpBlipClip = true
				}
			} else if noRotImg {
				imgBounds = mergedPath.Transform(mat).Bounds()
				imgMat = gfxgo.Identity()
			}
			hasOverflowFillRect := false
			if effFill.Stretch && (effFill.FillRect.L != 0 || effFill.FillRect.T != 0 || effFill.FillRect.R != 0 || effFill.FillRect.B != 0) {
				if effFill.FillRect.L < -1e-6 || effFill.FillRect.T < -1e-6 || effFill.FillRect.R < -1e-6 || effFill.FillRect.B < -1e-6 {
					hasOverflowFillRect = true
				}
				bw, bh := imgBounds.Width(), imgBounds.Height()
				x0 := imgBounds.Min.X + bw*effFill.FillRect.L
				y0 := imgBounds.Min.Y + bh*effFill.FillRect.T
				x1 := imgBounds.Max.X - bw*effFill.FillRect.R
				y1 := imgBounds.Max.Y - bh*effFill.FillRect.B
				if x1 > x0 && y1 > y0 {
					imgBounds = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
				}
			}
			needClip := grpBlipClip || noRotImg || hasOverflowFillRect || sp.CustomGeometry != nil || (sp.PresetGeometry != "" && sp.PresetGeometry != "rect")
			has3D := dmlHas3DSceneOrShape(sp.Scene3D, sp.Shape3D)
			has3DExtrude := dmlHas3D(sp.Shape3D)
			var imgSc3 *Drawing3DScene
			var imgSp3 *Drawing3DShape
			var back3D, front3D []SceneElement
			if has3D {
				imgSc3 = dmlScene3DToPublic(sp.Scene3D)
				if needClip && has3DExtrude {
					imgFrontZ := frontZ
					if extrudePath := mergeGeomPartsPathForExtrusion(parts); !extrudePath.Empty() {
						imgFrontZ = dmlFrontFaceZ(sp.Shape3D, extrudePath.Bounds())
						back3D, front3D = dmlBuild3DExtrusionElements(extrudePath, SolidScenePaint(gfxgo.RGBA8(110, 120, 135, 255)), sp.Shape3D, sp.Scene3D, mat, theme, clrMap, phColor)
					}
					if imgFrontZ != 0 {
						imgSp3 = &Drawing3DShape{Z: imgFrontZ}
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
		if hasTangents && stroke != nil && stroke.Extra != nil {
			stroke.Extra.HeadEnd = nil
			stroke.Extra.TailEnd = nil
			if len(stroke.Extra.Dash) == 0 && stroke.Extra.DashOffset == 0 && stroke.Extra.Compound == "" && stroke.Extra.Align == "" {
				stroke.Extra = nil
			}
		}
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
			drawPath = dmlProject3DFrontPathWithZ(drawPath, sp.Scene3D, frontZ, mergedBounds)
			if partFill.Kind != ScenePaintNone && partFill.Kind != ScenePaintSolid {
				if hm, ok := dmlProject3DQuadMatrix(mergedBounds, sp.Scene3D, frontZ); ok && !hm.IsIdentity() {
					hmCopy := hm
					if partFill.Extra != nil {
						ext := *partFill.Extra
						ext.Homography = &hmCopy
						partFill.Extra = &ext
					} else {
						partFill.Extra = &ScenePaintExtra{Homography: &hmCopy}
					}
				}
			}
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
			if use3DFrontProj {
				arrow = dmlProject3DFrontPathWithZ(arrow, sp.Scene3D, frontZ, mergedBounds)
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
		case gfxgo.VerbClose:
			return gfxgo.Point{}, gfxgo.Point{}, gfxgo.Point{}, gfxgo.Point{}, false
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
	if len(e.Ops) > 0 {
		ops := make([]SceneImageEffectOp, len(e.Ops))
		for i, op := range e.Ops {
			cop := op
			if op.ColorFrom != nil {
				c := *op.ColorFrom
				cop.ColorFrom = &c
			}
			if op.ColorTo != nil {
				c := *op.ColorTo
				cop.ColorTo = &c
			}
			if op.ColorKeyHigh != nil {
				c := *op.ColorKeyHigh
				cop.ColorKeyHigh = &c
			}
			if op.Color != nil {
				c := *op.Color
				cop.Color = &c
			}
			if op.ColorMatrix != nil {
				m := *op.ColorMatrix
				cop.ColorMatrix = &m
			}
			if op.Grow != nil {
				v := *op.Grow
				cop.Grow = &v
			}
			ops[i] = cop
		}
		cp.Ops = ops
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
	if e.RotateWithShape != nil {
		v := *e.RotateWithShape
		cp.RotateWithShape = &v
	}
	if e.Grow != nil {
		v := *e.Grow
		cp.Grow = &v
	}
	return &cp
}

// cloneScenePaint 深拷贝ScenePaint及其内含的扩展配置、色标、图像字节、图像特效与布尔指针
// 入参: p 源场景画刷
// 返回: ScenePaint 深拷贝后的场景画刷
func cloneScenePaint(p ScenePaint) ScenePaint {
	if p.Extra == nil {
		return p
	}
	ext := *p.Extra
	if ext.Stops != nil {
		stops := make([]SceneGradientStop, len(ext.Stops))
		copy(stops, ext.Stops)
		ext.Stops = stops
	}
	if ext.ImageData != nil {
		ext.ImageData = bytes.Clone(ext.ImageData)
	}
	ext.ImageEffects = cloneSceneImageEffectsPtr(ext.ImageEffects)
	if ext.RotateWithShape != nil {
		v := *ext.RotateWithShape
		ext.RotateWithShape = &v
	}
	if ext.Homography != nil {
		m := *ext.Homography
		ext.Homography = &m
	}
	p.Extra = &ext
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
	if s.Extra != nil {
		ext := *s.Extra
		if ext.Dash != nil {
			dash := make([]float64, len(ext.Dash))
			copy(dash, ext.Dash)
			ext.Dash = dash
		}
		ext.HeadEnd = cloneSceneLineEndPtr(ext.HeadEnd)
		ext.TailEnd = cloneSceneLineEndPtr(ext.TailEnd)
		cp.Extra = &ext
	}
	return &cp
}

// cloneDrawing3DScenePtr 深拷贝Drawing3DScene指针及其可选Backdrop配置
// 入参: s 源三维场景配置指针
// 返回: *Drawing3DScene 深拷贝后的三维场景配置指针
func cloneDrawing3DScenePtr(s *Drawing3DScene) *Drawing3DScene {
	if s == nil {
		return nil
	}
	cp := *s
	if s.Backdrop != nil {
		bd := *s.Backdrop
		cp.Backdrop = &bd
	}
	return &cp
}

// cloneDrawing3DShapePtr 深拷贝Drawing3DShape指针及其颜色指针字段
// 入参: s 源三维形状配置指针
// 返回: *Drawing3DShape 深拷贝后的三维形状配置指针
func cloneDrawing3DShapePtr(s *Drawing3DShape) *Drawing3DShape {
	if s == nil {
		return nil
	}
	cp := *s
	cp.ExtrusionColor = cloneColorPtr(s.ExtrusionColor)
	cp.ContourColor = cloneColorPtr(s.ContourColor)
	return &cp
}

// cloneSceneColorGlyphLayer 深拷贝单个COLR彩色字形图层及其画刷与前景色标记切片
// 入参: l 源彩色字形图层
// 返回: SceneColorGlyphLayer 深拷贝后的彩色字形图层
func cloneSceneColorGlyphLayer(l SceneColorGlyphLayer) SceneColorGlyphLayer {
	cp := l
	cp.Paint = cloneScenePaintPtr(l.Paint)
	if l.StopUseForeground != nil {
		flags := make([]bool, len(l.StopUseForeground))
		copy(flags, l.StopUseForeground)
		cp.StopUseForeground = flags
	}
	return cp
}

// cloneScenePathPtr 深拷贝ScenePath指针及其画刷、描边与视觉效果
// 入参: p 源矢量路径图元指针
// 返回: *ScenePath 深拷贝后的矢量路径图元指针
func cloneScenePathPtr(p *ScenePath) *ScenePath {
	if p == nil {
		return nil
	}
	cp := *p
	cp.Fill = cloneScenePaint(p.Fill)
	cp.Stroke = cloneSceneStrokePtr(p.Stroke)
	cp.Effects = cloneSceneEffectsPtr(p.Effects)
	return &cp
}

// applyVariationCoordsToFace 将SceneGlyph中记录的[-1,1]归一化可变字体轴坐标应用至基础字体面，坐标未变时零开销直接返回
// 入参: face 源字体面指针, coords [-1,1]归一化轴坐标切片
// 返回: *basefont.Face 应用轴坐标后的字体面指针
func applyVariationCoordsToFace(face *basefont.Face, coords []float32) *basefont.Face {
	if face == nil || len(coords) == 0 || !face.IsVariable() {
		return face
	}
	cur := face.NormalizedCoords()
	if len(cur) == len(coords) {
		same := true
		for i, v := range coords {
			if math.Abs(float64(v)-cur[i]) > 1e-5 {
				same = false
				break
			}
		}
		if same {
			return face
		}
	}
	axes := face.VariationAxes()
	if len(axes) == 0 {
		return face
	}
	n := min(len(axes), len(coords))
	axisMap := make(map[string]float64, n)
	for i := 0; i < n; i++ {
		ax := axes[i]
		c := float64(coords[i])
		if math.IsNaN(c) || math.IsInf(c, 0) {
			c = 0
		}
		if c > 1 {
			c = 1
		} else if c < -1 {
			c = -1
		}
		val := ax.DefaultValue
		if c > 0 {
			val = ax.DefaultValue + c*(ax.MaxValue-ax.DefaultValue)
		} else if c < 0 {
			val = ax.DefaultValue + c*(ax.DefaultValue-ax.MinValue)
		}
		axisMap[ax.Tag] = val
	}
	return face.WithVariation(axisMap)
}

// cloneSceneTextPtrInto 克隆SceneText指针及其字形与附加属性并优先从目标场景Arena批分配内存，只读FontData默认零拷贝共享
// 入参: dst 目标页面场景Arena载体（可为nil）, t 源文本图元指针, resolveFontBlob 可选字体字节解析回调（nil时直接零拷贝共享不可变字体切片）
// 返回: *SceneText 克隆后的文本图元指针
func cloneSceneTextPtrInto(dst *PageScene, t *SceneText, resolveFontBlob func([]byte) []byte) *SceneText {
	if t == nil {
		return nil
	}
	cp := dst.allocText()
	*cp = *t
	cp.Background = cloneColorPtr(t.Background)
	cp.Fill = cloneScenePaintPtr(t.Fill)
	cp.Stroke = cloneSceneStrokePtr(t.Stroke)
	cp.UnderlineColor = cloneColorPtr(t.UnderlineColor)
	cp.Effects = cloneSceneEffectsPtr(t.Effects)
	cp.OpenType = cloneOpenTypeFeaturesPtr(t.OpenType)
	if t.Glyphs != nil {
		var glyphs []SceneGlyph
		if len(t.Glyphs) == 0 {
			glyphs = []SceneGlyph{}
		} else {
			glyphs = dst.allocGlyphs(len(t.Glyphs))
		}
		var clonedFonts map[*SceneGlyphFont]*SceneGlyphFont
		var lastSrcFont, lastDstFont *SceneGlyphFont
		for i, g := range t.Glyphs {
			cg := g
			if g.Font != nil {
				if g.Font == lastSrcFont {
					cg.Font = lastDstFont
				} else if clonedFonts != nil {
					if cf, ok := clonedFonts[g.Font]; ok {
						cg.Font = cf
						lastSrcFont = g.Font
						lastDstFont = cf
					}
				}
				if cg.Font == g.Font {
					cf := *g.Font
					if len(g.Font.Data) > 0 && resolveFontBlob != nil {
						cf.Data = resolveFontBlob(g.Font.Data)
					}
					if g.Font.VariationCoords != nil {
						vc := make([]float32, len(g.Font.VariationCoords))
						copy(vc, g.Font.VariationCoords)
						cf.VariationCoords = vc
					}
					cfPtr := &cf
					if lastSrcFont != nil {
						if clonedFonts == nil {
							clonedFonts = make(map[*SceneGlyphFont]*SceneGlyphFont, 4)
							clonedFonts[lastSrcFont] = lastDstFont
						}
						clonedFonts[g.Font] = cfPtr
					}
					lastSrcFont = g.Font
					lastDstFont = cfPtr
					cg.Font = cfPtr
				}
			}
			if g.Extra != nil {
				ce := *g.Extra
				if g.Extra.ColorLayers != nil {
					layers := make([]SceneColorGlyphLayer, len(g.Extra.ColorLayers))
					for li, cl := range g.Extra.ColorLayers {
						layers[li] = cloneSceneColorGlyphLayer(cl)
					}
					ce.ColorLayers = layers
				}
				if g.Extra.BitmapData != nil {
					ce.BitmapData = bytes.Clone(g.Extra.BitmapData)
				}
				cg.Extra = &ce
			}
			glyphs[i] = cg
		}
		cp.Glyphs = glyphs
	}
	return cp
}

// cloneSceneImagePtr 深拷贝SceneImage指针及其原始字节、特效与三维配置
// 入参: img 源图像图元指针
// 返回: *SceneImage 深拷贝后的图像图元指针
func cloneSceneImagePtr(img *SceneImage) *SceneImage {
	if img == nil {
		return nil
	}
	cp := *img
	if img.Data != nil {
		cp.Data = bytes.Clone(img.Data)
	}
	cp.ImageEffects = cloneSceneImageEffectsPtr(img.ImageEffects)
	cp.Effects = cloneSceneEffectsPtr(img.Effects)
	cp.Scene3D = cloneDrawing3DScenePtr(img.Scene3D)
	cp.Shape3D = cloneDrawing3DShapePtr(img.Shape3D)
	return &cp
}

// cloneSceneClipPtr 深拷贝SceneClip裁剪配置指针
// 入参: c 源裁剪配置指针
// 返回: *SceneClip 深拷贝后的裁剪配置指针
func cloneSceneClipPtr(c *SceneClip) *SceneClip {
	if c == nil {
		return nil
	}
	cp := *c
	return &cp
}

// cloneSceneGroupPtr 深拷贝SceneGroup透明合成组指针及其视觉效果
// 入参: g 源合成组指针
// 返回: *SceneGroup 深拷贝后的合成组指针
func cloneSceneGroupPtr(g *SceneGroup) *SceneGroup {
	if g == nil {
		return nil
	}
	cp := *g
	cp.Effects = cloneSceneEffectsPtr(g.Effects)
	return &cp
}

// clonePageSceneWithFontBlobs 深拷贝PageScene并使用连续Arena批分配文本与字形，只读原始字体字节默认零拷贝共享
// 入参: scene 源页面矢量语义场景, resolveFontBlob 可选字体字节解析回调（nil时直接零拷贝共享不可变字体切片）
// 返回: *PageScene 克隆后的页面场景
func clonePageSceneWithFontBlobs(scene *PageScene, resolveFontBlob func([]byte) []byte) *PageScene {
	if scene == nil {
		return nil
	}
	cp := *scene
	cp.textArena = nil
	cp.glyphArena = nil
	if scene.Elements != nil {
		elems := make([]SceneElement, len(scene.Elements))
		for i, el := range scene.Elements {
			cel := SceneElement{
				Kind:           el.Kind,
				SourceRef:      el.SourceRef,
				ShapeID:        el.ShapeID,
				ObjectName:     el.ObjectName,
				ParagraphIndex: el.ParagraphIndex,
				BuildTarget:    el.BuildTarget,
				BlendMode:      el.BlendMode,
			}
			switch el.Kind {
			case SceneElementPath:
				cel.Path = cloneScenePathPtr(el.Path)
			case SceneElementText:
				cel.Text = cloneSceneTextPtrInto(&cp, el.Text, resolveFontBlob)
			case SceneElementImage:
				cel.Image = cloneSceneImagePtr(el.Image)
			case SceneElementClipPush:
				cel.Clip = cloneSceneClipPtr(el.Clip)
			case SceneElementGroupPush:
				cel.Group = cloneSceneGroupPtr(el.Group)
			}
			elems[i] = cel
		}
		cp.Elements = elems
	}
	if scene.Links != nil {
		links := make([]SceneLink, len(scene.Links))
		copy(links, scene.Links)
		cp.Links = links
	}
	if scene.Tables != nil {
		tables := make([]SceneTable, len(scene.Tables))
		for i, tb := range scene.Tables {
			ctb := tb
			if tb.ColWidths != nil {
				cw := make([]float64, len(tb.ColWidths))
				copy(cw, tb.ColWidths)
				ctb.ColWidths = cw
			}
			if tb.RowHeights != nil {
				rh := make([]float64, len(tb.RowHeights))
				copy(rh, tb.RowHeights)
				ctb.RowHeights = rh
			}
			if tb.Cells != nil {
				cells := make([]SceneTableCell, len(tb.Cells))
				for ci, cell := range tb.Cells {
					cc := cell
					cc.Background = cloneColorPtr(cell.Background)
					for bi := 0; bi < 4; bi++ {
						cc.Borders[bi] = cloneSceneStrokePtr(cell.Borders[bi])
					}
					cells[ci] = cc
				}
				ctb.Cells = cells
			}
			tables[i] = ctb
		}
		cp.Tables = tables
	}
	return &cp
}

// cloneSceneEffectsPtr 深拷贝SceneEffects指针及其包含的全部阴影、发光、柔边、倒影与模糊效果
// 入参: e 源场景效果集合指针
// 返回: *SceneEffects 深拷贝后的场景效果集合指针
func cloneSceneEffectsPtr(e *SceneEffects) *SceneEffects {
	if e == nil {
		return nil
	}
	var dagOps []SceneEffectOp
	if len(e.DAGOps) > 0 {
		dagOps = make([]SceneEffectOp, len(e.DAGOps))
		for i, op := range e.DAGOps {
			cp := op
			cp.Color = cloneColorPtr(op.Color)
			dagOps[i] = cp
		}
	}
	return &SceneEffects{
		OuterShadow: cloneSceneEffectPtr(e.OuterShadow),
		InnerShadow: cloneSceneEffectPtr(e.InnerShadow),
		Glow:        cloneSceneEffectPtr(e.Glow),
		SoftEdge:    cloneSceneEffectPtr(e.SoftEdge),
		Reflection:  cloneSceneEffectPtr(e.Reflection),
		Blur:        cloneSceneEffectPtr(e.Blur),
		DAGOps:      dagOps,
	}
}

// buildSceneGlyph 按定位字形与字体目录构造SceneGlyph并在缺失本地字体时为东亚字符回退匹配字族
// 入参: fonts 字体目录, pg 定位后的字形信息, xOffset 相对文本段起点的水平偏移, family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: SceneGlyph 构造完成的场景字形
func buildSceneGlyph(fonts *fontCatalog, pg positionedGlyph, xOffset float64, family string, bold, italic bool) SceneGlyph {
	return buildSceneGlyphWithWeight(fonts, pg, xOffset, family, 0, bold, italic)
}

// buildSceneGlyphWithWeight 按定位字形、100..900字重与字体目录构造SceneGlyph并共享只读SceneGlyphFont与按需分配扩展数据
// 入参: fonts 字体目录, pg 定位后的字形信息, xOffset 相对文本段起点的水平偏移, family 目标字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体
// 返回: SceneGlyph 构造完成的场景字形
func buildSceneGlyphWithWeight(fonts *fontCatalog, pg positionedGlyph, xOffset float64, family string, weight int, bold, italic bool) SceneGlyph {
	var face *basefont.Face
	effFamily := family
	if pg.Face != nil && (pg.GID != 0 || pg.Rune == ' ') {
		face = pg.Face
	} else if isCJKRune(pg.Rune) {
		if cjk := cjkFamilyForLatinFont(family); cjk != "" {
			effFamily = cjk
		}
	}
	var glyphFont *SceneGlyphFont
	if fonts != nil {
		glyphFont = fonts.internSceneGlyphFont(face, effFamily, weight)
	} else {
		glyphFont = makeSceneGlyphFont(face, effFamily, weight)
	}
	sg := SceneGlyph{
		Font:    glyphFont,
		Rune:    pg.Rune,
		GID:     pg.GID,
		X:       xOffset + pg.X,
		XOffset: pg.XOffset,
		YOffset: pg.YOffset,
		Advance: pg.Advance,
		Bold:    bold,
		Italic:  italic,
	}
	if pg.Cluster != "" || pg.Color != nil {
		ext := &SceneGlyphExtra{Cluster: pg.Cluster}
		if pg.Color != nil {
			ext.BitmapData = pg.Color.BitmapData
			ext.BitmapFormat = pg.Color.BitmapFormat
			ext.BitmapMetrics = pg.Color.BitmapMetrics
			if face != nil && len(pg.Color.ColorLayers) > 0 {
				layers := make([]SceneColorGlyphLayer, 0, len(pg.Color.ColorLayers))
				for _, cl := range pg.Color.ColorLayers {
					if sl, ok := convertBaseColorLayer(fonts, face, cl); ok {
						layers = append(layers, sl)
					}
				}
				ext.ColorLayers = layers
			}
		}
		sg.Extra = ext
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

// buildSceneTextFromPositionedGlyphs 直接基于排版阶段已塑形的positionedGlyph切片与PageScene连续Arena构建SceneText，彻底消除二次塑形
// 入参: scene 目标页面场景Arena载体（可为nil）, fonts 字体目录, x 左上角横坐标pt, y 左上角纵坐标pt, fontSize 字号pt, family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, color 文字颜色, text 文本内容, posGlyphs 已塑形定位字形切片, totalW 文本总排版宽度pt, ot OpenType高级排版特性配置
// 返回: *SceneText 构造完成的文本图元
func buildSceneTextFromPositionedGlyphs(scene *PageScene, fonts *fontCatalog, x, y, fontSize float64, family string, weight int, bold, italic bool, color gfxgo.Color, text string, posGlyphs []positionedGlyph, totalW float64, ot *OpenTypeFeatures) *SceneText {
	asc, desc, _ := fonts.lineMetricsWithWeight(family, weight, bold, italic, fontSize)
	glyphs := scene.allocGlyphs(len(posGlyphs))
	for i, pg := range posGlyphs {
		glyphs[i] = buildSceneGlyphWithWeight(fonts, pg, 0, family, weight, bold, italic)
	}
	st := scene.allocText()
	*st = SceneText{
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
	return st
}

// buildSceneTextWithOpenType 按字重与OpenType高级特性完成文本定位、真实行度量与轮廓提取并构造完整SceneText图元
// 入参: fonts 字体目录, x 左上角横坐标pt, y 左上角纵坐标pt, fontSize 字号pt, family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, color 文字颜色, text 文本内容, ot OpenType高级排版特性配置
// 返回: *SceneText 构造完成的文本图元
func buildSceneTextWithOpenType(fonts *fontCatalog, x, y, fontSize float64, family string, weight int, bold, italic bool, color gfxgo.Color, text string, ot *OpenTypeFeatures) *SceneText {
	posGlyphs, totalW := fonts.measureRunesWithOpenType(family, weight, bold, italic, fontSize, text, false, ot)
	return buildSceneTextFromPositionedGlyphs(nil, fonts, x, y, fontSize, family, weight, bold, italic, color, text, posGlyphs, totalW, ot)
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

// materializeSceneElementsOutlines 原地按需生成场景元素切片中缺失的字形1-EM矢量轮廓与预解码位图字节
// 入参: elems 待处理的场景元素切片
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
				if (g.Extra != nil && !g.Extra.Outline.Empty()) || g.Font == nil || g.Font.face == nil || g.GID == 0 {
					continue
				}
				f := applyVariationCoordsToFace(g.Font.face, g.Font.VariationCoords)
				if p, ok, err := f.Outline(g.GID); err == nil && ok {
					g.ensureExtra().Outline = p
				}
			}
		case SceneElementImage:
			img := elems[i].Image
			if img == nil || len(img.Data) > 0 || img.bitmap == nil || img.bitmap.surf == nil {
				continue
			}
			if data := img.bitmap.encodePNG(nil); len(data) > 0 {
				img.Data = bytes.Clone(data)
				if img.Format == "" {
					img.Format = "png"
				}
				img.bitmap = nil
			}
		}
	}
}

// materializePageSceneOutlines 为公开返回的PageScene按需生成全部字形1-EM矢量轮廓与预解码位图字节，并在共享缓存场景下返回完整深拷贝副本避免变更污染与并发数据竞争
// 入参: scene 目标页面场景, shared 是否来自共享缓存只读场景
// 返回: *PageScene 字形轮廓与位图数据生成完成的安全隔离页面场景
func materializePageSceneOutlines(scene *PageScene, shared bool) *PageScene {
	return materializePageSceneOutlinesWithFontBlobs(scene, shared, nil)
}

// materializePageSceneOutlinesWithFontBlobs 为公开返回的PageScene按需生成字形轮廓与位图并在共享缓存场景下经可选字体回调深拷贝隔离
// 入参: scene 目标页面场景, shared 是否来自共享缓存只读场景, resolveFontBlob 可选只读字体字节解析回调（nil时直接零拷贝共享）
// 返回: *PageScene 字形轮廓与位图数据生成完成的安全隔离页面场景
func materializePageSceneOutlinesWithFontBlobs(scene *PageScene, shared bool, resolveFontBlob func([]byte) []byte) *PageScene {
	if scene == nil {
		return nil
	}
	if shared {
		cp := clonePageSceneWithFontBlobs(scene, resolveFontBlob)
		materializeSceneElementsOutlines(cp.Elements)
		return cp
	}
	materializeSceneElementsOutlines(scene.Elements)
	return scene
}

// clonePageSceneForPublic 按需深拷贝PageScene并按开关决定是否预生成字形1-EM轮廓与预解码位图重编码
// 入参: scene 目标页面场景, shared 是否来自共享缓存只读场景, materializeOutlines 是否预生成字形轮廓与位图字节, resolveFontBlob 可选只读字体字节解析回调（nil时直接零拷贝共享）
// 返回: *PageScene 安全隔离页面场景
func clonePageSceneForPublic(scene *PageScene, shared, materializeOutlines bool, resolveFontBlob func([]byte) []byte) *PageScene {
	if scene == nil {
		return nil
	}
	if shared {
		cp := clonePageSceneWithFontBlobs(scene, resolveFontBlob)
		if materializeOutlines {
			materializeSceneElementsOutlines(cp.Elements)
		}
		return cp
	}
	if materializeOutlines {
		materializeSceneElementsOutlines(scene.Elements)
	}
	return scene
}

// sceneBIDIMirrorRune 返回常用BiDi成对标点的镜像Unicode码点，无镜像映射时返回原码点
// 入参: r Unicode码点
// 返回: rune 镜像后的Unicode码点
func sceneBIDIMirrorRune(r rune) rune {
	switch r {
	case '(':
		return ')'
	case ')':
		return '('
	case '[':
		return ']'
	case ']':
		return '['
	case '{':
		return '}'
	case '}':
		return '{'
	case '<':
		return '>'
	case '>':
		return '<'
	case '«':
		return '»'
	case '»':
		return '«'
	case '‹':
		return '›'
	case '›':
		return '‹'
	case '（':
		return '）'
	case '）':
		return '（'
	case '《':
		return '》'
	case '》':
		return '《'
	case '「':
		return '」'
	case '」':
		return '「'
	case '【':
		return '】'
	case '】':
		return '【'
	default:
		return r
	}
}

// sceneClusterRunesMatch 检查逻辑码点切片从指定位置起是否匹配给定簇码点切片（支持RTL镜像标点容错）
// 入参: runes 完整逻辑码点切片, pos 起始逻辑下标, target 待匹配簇码点切片, allowMirror 是否允许BiDi镜像标点匹配
// 返回: bool 是否匹配
func sceneClusterRunesMatch(runes []rune, pos int, target []rune, allowMirror bool) bool {
	if pos < 0 || pos+len(target) > len(runes) {
		return false
	}
	for i, tr := range target {
		lr := runes[pos+i]
		if lr == tr {
			continue
		}
		if allowMirror && sceneBIDIMirrorRune(lr) == tr {
			continue
		}
		return false
	}
	return true
}

// alignGlyphClustersToLogicalRunes 结合SceneGlyph.Cluster将可能包含合字、组合附标与BiDi视觉重排的字形水平区间精确映射到逻辑码点区间
// 入参: runes 逻辑顺序Unicode码点切片, glyphs 定位后的场景字形切片, gStart 各字形水平起点, gEnd 各字形水平终点, fallbackX 默认起点横坐标, fallbackW 默认总宽度
// 返回: []float64 逐逻辑码点起点横坐标, []float64 逐逻辑码点终点横坐标, bool 是否使用Cluster完成了映射
func alignGlyphClustersToLogicalRunes(runes []rune, glyphs []SceneGlyph, gStart, gEnd []float64, fallbackX, fallbackW float64) ([]float64, []float64, bool) {
	if len(runes) == 0 || len(glyphs) == 0 {
		return nil, nil, false
	}
	hasCluster := false
	for i := range glyphs {
		if glyphs[i].cluster() != "" {
			hasCluster = true
			break
		}
	}
	if !hasCluster {
		return nil, nil, false
	}
	type glyphClusterSpan struct {
		runes []rune
		x0    float64
		x1    float64
	}
	clusters := make([]glyphClusterSpan, 0, len(glyphs))
	for i := range glyphs {
		cl := glyphs[i].cluster()
		if cl == "" {
			if len(clusters) > 0 {
				last := &clusters[len(clusters)-1]
				if gStart[i] < last.x0 {
					last.x0 = gStart[i]
				}
				if gEnd[i] > last.x1 {
					last.x1 = gEnd[i]
				}
			}
			continue
		}
		cr := []rune(cl)
		if len(cr) == 0 {
			continue
		}
		clusters = append(clusters, glyphClusterSpan{
			runes: cr,
			x0:    gStart[i],
			x1:    gEnd[i],
		})
	}
	if len(clusters) == 0 {
		return nil, nil, false
	}
	n := len(runes)
	rStart := make([]float64, n)
	rEnd := make([]float64, n)
	assigned := make([]bool, n)
	assignCluster := func(rPos int, cs glyphClusterSpan) {
		cnt := len(cs.runes)
		if cnt == 1 {
			rStart[rPos] = cs.x0
			rEnd[rPos] = cs.x1
			assigned[rPos] = true
			return
		}
		w := cs.x1 - cs.x0
		step := w / float64(cnt)
		for k := 0; k < cnt; k++ {
			rStart[rPos+k] = cs.x0 + float64(k)*step
			rEnd[rPos+k] = cs.x0 + float64(k+1)*step
			assigned[rPos+k] = true
		}
	}
	allUnassigned := func(pos, cnt int) bool {
		if pos < 0 || pos+cnt > n {
			return false
		}
		for k := 0; k < cnt; k++ {
			if assigned[pos+k] {
				return false
			}
		}
		return true
	}
	ci := 0
	ri := 0
	for ci < len(clusters) && ri < n {
		if assigned[ri] {
			ri++
			continue
		}
		cl := clusters[ci]
		if allUnassigned(ri, len(cl.runes)) && sceneClusterRunesMatch(runes, ri, cl.runes, false) {
			assignCluster(ri, cl)
			ri += len(cl.runes)
			ci++
			continue
		}
		bestEnd := -1
		for end := ci + 1; end <= len(clusters); end++ {
			pos := ri
			ok := true
			for k := end - 1; k >= ci; k-- {
				cr := clusters[k].runes
				if !allUnassigned(pos, len(cr)) || !sceneClusterRunesMatch(runes, pos, cr, true) {
					ok = false
					break
				}
				pos += len(cr)
			}
			if ok {
				bestEnd = end
			}
		}
		if bestEnd > ci {
			pos := ri
			for k := bestEnd - 1; k >= ci; k-- {
				assignCluster(pos, clusters[k])
				pos += len(clusters[k].runes)
			}
			ri = pos
			ci = bestEnd
			continue
		}
		found := -1
		for cand := ri; cand < n; cand++ {
			if allUnassigned(cand, len(cl.runes)) && sceneClusterRunesMatch(runes, cand, cl.runes, true) {
				found = cand
				break
			}
		}
		if found < 0 {
			for cand := 0; cand < ri; cand++ {
				if allUnassigned(cand, len(cl.runes)) && sceneClusterRunesMatch(runes, cand, cl.runes, true) {
					found = cand
					break
				}
			}
		}
		if found >= 0 {
			assignCluster(found, cl)
		}
		ci++
	}
	for ci < len(clusters) {
		cl := clusters[ci]
		for cand := 0; cand < n; cand++ {
			if allUnassigned(cand, len(cl.runes)) && sceneClusterRunesMatch(runes, cand, cl.runes, true) {
				assignCluster(cand, cl)
				break
			}
		}
		ci++
	}
	for pos := 0; pos < n; {
		if assigned[pos] {
			pos++
			continue
		}
		endRun := pos + 1
		for endRun < n && !assigned[endRun] {
			endRun++
		}
		leftX := fallbackX
		if pos > 0 {
			leftX = rEnd[pos-1]
		}
		rightX := fallbackX + fallbackW
		if endRun < n {
			rightX = rStart[endRun]
		}
		if rightX < leftX {
			leftX, rightX = rightX, leftX
		}
		segW := (rightX - leftX) / float64(endRun-pos)
		for k := pos; k < endRun; k++ {
			rStart[k] = leftX + float64(k-pos)*segW
			rEnd[k] = leftX + float64(k-pos+1)*segW
		}
		pos = endRun
	}
	return rStart, rEnd, true
}

// computeSceneTextCharBounds 从SceneText的字形定位精确计算每个字符或字形簇在世界坐标系的边界矩形切片
// 入参: t 场景文本图元, effMat 文本累计世界变换矩阵
// 返回: []gfxgo.Rect 每个字符或簇的页面空间边界矩形切片
func computeSceneTextCharBounds(t *SceneText, effMat gfxgo.Matrix) []gfxgo.Rect {
	if t == nil || t.Text == "" {
		return nil
	}
	hasMat := !effMat.IsZero() && !effMat.IsIdentity()
	size := t.FontSize
	if size <= 0 {
		size = 11
	}
	rawGlyphSpan := 0.0
	for i := range t.Glyphs {
		if endX := t.Glyphs[i].X + t.Glyphs[i].Advance; endX > rawGlyphSpan {
			rawGlyphSpan = endX
		}
	}
	scaleX := resolveTextScaleX(t, size, rawGlyphSpan, nil)
	h := t.Height
	if h <= 0 {
		h = size
	}
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	isStackVert := t.Vertical && isVerticalStackMode(vMode) && !t.Kumimoji
	if len(t.Glyphs) > 0 {
		if isStackVert {
			out := make([]gfxgo.Rect, 0, len(t.Glyphs))
			curY := t.Y
			colW := size * scaleX
			for _, g := range t.Glyphs {
				if isCombiningMarkRune(g.Rune) && len(out) > 0 {
					continue
				}
				adv := g.Advance * scaleX
				vm := resolveVerticalGlyphMetrics(g.glyphFace(), g.GID, g.Rune, size, adv, vMode, t.Lang)
				step := vm.Step
				if g.RotatedVertical && adv > 0 && !vm.RotateLatin && !vm.UsedVertSub {
					step = adv
				}
				gr := gfxgo.RectXYWH(t.X, curY, colW, step)
				if hasMat {
					gr = gr.Transform(effMat)
				}
				out = append(out, gr)
				curY += step + t.CharSpacing
			}
			return out
		}
		runes := []rune(t.Text)
		hasCluster := false
		hasMultiOrReorder := false
		if len(runes) > 0 {
			for i, g := range t.Glyphs {
				if cl := g.cluster(); cl != "" {
					hasCluster = true
					if utf8.RuneCountInString(cl) != 1 || i >= len(runes) || g.Rune != runes[i] {
						hasMultiOrReorder = true
					}
				}
			}
			if hasCluster && len(t.Glyphs) != len(runes) {
				hasMultiOrReorder = true
			}
		}
		if hasCluster && hasMultiOrReorder {
			gStart := make([]float64, len(t.Glyphs))
			gEnd := make([]float64, len(t.Glyphs))
			spacingAcc := 0.0
			seenBase := false
			for i := range t.Glyphs {
				g := &t.Glyphs[i]
				isMark := isCombiningMarkRune(g.Rune)
				if !isMark {
					if seenBase {
						spacingAcc += t.CharSpacing
					}
					seenBase = true
				}
				gx := t.X + g.X*scaleX + spacingAcc + g.XOffset*scaleX
				gw := g.Advance * scaleX
				if gw < 0 {
					gw = 0
				}
				gStart[i] = gx
				gEnd[i] = gx + gw
			}
			totW := 0.0
			for i := range gEnd {
				if w := gEnd[i] - t.X; w > totW {
					totW = w
				}
			}
			if totW <= 0 {
				totW = t.Width
			}
			if totW <= 0 {
				totW = size * 0.5 * float64(len(runes)) * scaleX
			}
			if rStart, rEnd, ok := alignGlyphClustersToLogicalRunes(runes, t.Glyphs, gStart, gEnd, t.X, totW); ok {
				out := make([]gfxgo.Rect, len(runes))
				for i := range runes {
					gw := rEnd[i] - rStart[i]
					if gw <= 0 {
						gw = size * 0.5 * scaleX
					}
					gr := gfxgo.RectXYWH(rStart[i], t.Y, gw, h)
					if hasMat {
						gr = gr.Transform(effMat)
					}
					out[i] = gr
				}
				return out
			}
		}
		out := make([]gfxgo.Rect, 0, len(t.Glyphs))
		spacingAcc := 0.0
		seenBase := false
		for _, g := range t.Glyphs {
			isMark := isCombiningMarkRune(g.Rune)
			if isMark && len(out) > 0 {
				continue
			}
			if !isMark {
				if seenBase {
					spacingAcc += t.CharSpacing
				}
				seenBase = true
			}
			gx := t.X + g.X*scaleX + spacingAcc + g.XOffset*scaleX
			gw := g.Advance * scaleX
			if gw <= 0 {
				gw = size * 0.5 * scaleX
			}
			gr := gfxgo.RectXYWH(gx, t.Y, gw, h)
			if hasMat {
				gr = gr.Transform(effMat)
			}
			out = append(out, gr)
		}
		if len(out) > 0 {
			return out
		}
	}
	runes := []rune(t.Text)
	if len(runes) == 0 {
		return nil
	}
	out := make([]gfxgo.Rect, 0, len(runes))
	if isStackVert {
		colW := t.Width
		if colW <= 0 {
			colW = size * scaleX
		}
		if t.Height > 0 {
			step := t.Height / float64(len(runes))
			for i := range runes {
				gr := gfxgo.RectXYWH(t.X, t.Y+float64(i)*step, colW, step)
				if hasMat {
					gr = gr.Transform(effMat)
				}
				out = append(out, gr)
			}
			return out
		}
		curY := t.Y
		for _, r := range runes {
			vm := resolveVerticalGlyphMetrics(nil, 0, r, size, size*0.5*scaleX, vMode, t.Lang)
			step := vm.Step
			gr := gfxgo.RectXYWH(t.X, curY, colW, step)
			if hasMat {
				gr = gr.Transform(effMat)
			}
			out = append(out, gr)
			curY += step + t.CharSpacing
		}
		return out
	}
	totW := t.Width
	if totW <= 0 {
		totW = size*0.5*float64(len(runes))*scaleX + float64(max(len(runes)-1, 0))*t.CharSpacing
	} else if t.Vertical && t.Kumimoji && scaleX < 1.0-1e-4 && totW > size {
		totW *= scaleX
	}
	step := totW / float64(len(runes))
	for i := range runes {
		gr := gfxgo.RectXYWH(t.X+float64(i)*step, t.Y, step, h)
		if hasMat {
			gr = gr.Transform(effMat)
		}
		out = append(out, gr)
	}
	return out
}

// ensureExtra 确保画刷扩展结构体已分配并返回其指针
// 返回: *ScenePaintExtra 画刷扩展配置指针
func (p *ScenePaint) ensureExtra() *ScenePaintExtra {
	if p.Extra == nil {
		p.Extra = &ScenePaintExtra{}
	}
	return p.Extra
}

// backgroundColor 返回画刷背景色（未设置扩展配置时返回零值）
// 返回: gfxgo.Color 背景颜色
func (p *ScenePaint) backgroundColor() gfxgo.Color {
	if p == nil || p.Extra == nil {
		return gfxgo.Color{}
	}
	return p.Extra.BackgroundColor
}

// stops 返回渐变画刷的色标列表（未设置扩展配置时返回nil）
// 返回: []SceneGradientStop 渐变色标切片
func (p *ScenePaint) stops() []SceneGradientStop {
	if p == nil || p.Extra == nil {
		return nil
	}
	return p.Extra.Stops
}

// pattern 返回图案画刷的预置图案名称（未设置扩展配置时返回空串）
// 返回: string 图案名称
func (p *ScenePaint) pattern() string {
	if p == nil || p.Extra == nil {
		return ""
	}
	return p.Extra.Pattern
}

// bounds 返回图像或渐变画刷的作用范围矩形（未设置扩展配置时返回零值）
// 返回: gfxgo.Rect 画刷边界矩形
func (p *ScenePaint) bounds() gfxgo.Rect {
	if p == nil || p.Extra == nil {
		return gfxgo.Rect{}
	}
	return p.Extra.Bounds
}

// tile 判断图像画刷是否启用平铺模式
// 返回: bool 是否平铺
func (p *ScenePaint) tile() bool {
	return p != nil && p.Extra != nil && p.Extra.Tile
}

// imageData 返回图像画刷携带的原始图像字节（未设置扩展配置时返回nil）
// 返回: []byte 图像原始字节
func (p *ScenePaint) imageData() []byte {
	if p == nil || p.Extra == nil {
		return nil
	}
	return p.Extra.ImageData
}

// imageFormat 返回图像画刷的图像格式标识（未设置扩展配置时返回空串）
// 返回: string 图像格式标识
func (p *ScenePaint) imageFormat() string {
	if p == nil || p.Extra == nil {
		return ""
	}
	return p.Extra.ImageFormat
}

// imageEffects 返回图像画刷的色彩特效配置指针（未设置扩展配置时返回nil）
// 返回: *SceneImageEffects 图像色彩特效配置
func (p *ScenePaint) imageEffects() *SceneImageEffects {
	if p == nil || p.Extra == nil {
		return nil
	}
	return p.Extra.ImageEffects
}

// start 返回渐变画刷起点坐标（未设置扩展配置时返回零值）
// 返回: gfxgo.Point 渐变起点
func (p *ScenePaint) start() gfxgo.Point {
	if p == nil || p.Extra == nil {
		return gfxgo.Point{}
	}
	return p.Extra.Start
}

// end 返回渐变画刷终点坐标（未设置扩展配置时返回零值）
// 返回: gfxgo.Point 渐变终点
func (p *ScenePaint) end() gfxgo.Point {
	if p == nil || p.Extra == nil {
		return gfxgo.Point{}
	}
	return p.Extra.End
}

// startRadius 返回径向渐变起始半径（未设置扩展配置时返回0）
// 返回: float64 起始半径
func (p *ScenePaint) startRadius() float64 {
	if p == nil || p.Extra == nil {
		return 0
	}
	return p.Extra.StartRadius
}

// radius 返回径向渐变终止半径（未设置扩展配置时返回0）
// 返回: float64 终止半径
func (p *ScenePaint) radius() float64 {
	if p == nil || p.Extra == nil {
		return 0
	}
	return p.Extra.Radius
}

// startAngle 返回扫描渐变起始角度（未设置扩展配置时返回0）
// 返回: float64 起始角度
func (p *ScenePaint) startAngle() float64 {
	if p == nil || p.Extra == nil {
		return 0
	}
	return p.Extra.StartAngle
}

// endAngle 返回扫描渐变终止角度（未设置扩展配置时返回0）
// 返回: float64 终止角度
func (p *ScenePaint) endAngle() float64 {
	if p == nil || p.Extra == nil {
		return 0
	}
	return p.Extra.EndAngle
}

// pathType 返回路径渐变类型标识（未设置扩展配置时返回空串）
// 返回: string 路径渐变类型
func (p *ScenePaint) pathType() string {
	if p == nil || p.Extra == nil {
		return ""
	}
	return p.Extra.PathType
}

// gradientFlip 返回渐变平铺翻转模式（未设置扩展配置时返回空串）
// 返回: string 翻转模式标识
func (p *ScenePaint) gradientFlip() string {
	if p == nil || p.Extra == nil {
		return ""
	}
	return p.Extra.GradientFlip
}

// spread 返回渐变越界扩展模式（未设置扩展配置时返回零值）
// 返回: gfxgo.SpreadMode 渐变扩展模式
func (p *ScenePaint) spread() gfxgo.SpreadMode {
	if p == nil || p.Extra == nil {
		return 0
	}
	return p.Extra.Spread
}

// ensureExtra 确保描边扩展结构体已分配并返回其指针
// 返回: *SceneStrokeExtra 描边扩展配置指针
func (s *SceneStroke) ensureExtra() *SceneStrokeExtra {
	if s.Extra == nil {
		s.Extra = &SceneStrokeExtra{}
	}
	return s.Extra
}

// dash 返回描边虚线数组（未设置扩展配置时返回nil）
// 返回: []float64 虚线长度切片
func (s *SceneStroke) dash() []float64 {
	if s == nil || s.Extra == nil {
		return nil
	}
	return s.Extra.Dash
}

// dashOffset 返回描边虚线起始偏移
// 返回: float64 虚线偏移量
func (s *SceneStroke) dashOffset() float64 {
	if s == nil || s.Extra == nil {
		return 0
	}
	return s.Extra.DashOffset
}

// headEnd 返回描边起点箭头配置指针
// 返回: *SceneLineEnd 起点箭头配置
func (s *SceneStroke) headEnd() *SceneLineEnd {
	if s == nil || s.Extra == nil {
		return nil
	}
	return s.Extra.HeadEnd
}

// tailEnd 返回描边终点箭头配置指针
// 返回: *SceneLineEnd 终点箭头配置
func (s *SceneStroke) tailEnd() *SceneLineEnd {
	if s == nil || s.Extra == nil {
		return nil
	}
	return s.Extra.TailEnd
}

// compound 返回描边复合线型名称
// 返回: string 复合线型标识
func (s *SceneStroke) compound() string {
	if s == nil || s.Extra == nil {
		return ""
	}
	return s.Extra.Compound
}

// align 返回描边对齐方式标识
// 返回: string 描边对齐方式
func (s *SceneStroke) align() string {
	if s == nil || s.Extra == nil {
		return ""
	}
	return s.Extra.Align
}

// glyphFace 返回字形绑定的内部字体面指针
// 返回: *basefont.Face 底层字体面指针
func (g SceneGlyph) glyphFace() *basefont.Face {
	if g.Font == nil {
		return nil
	}
	return g.Font.face
}

// fontFamily 返回字形使用的字体族名
// 返回: string 字体族名
func (g SceneGlyph) fontFamily() string {
	if g.Font == nil {
		return ""
	}
	return g.Font.Family
}

// fontData 返回字形绑定的只读原始字体字节切片
// 返回: []byte 原始字体字节
func (g SceneGlyph) fontData() []byte {
	if g.Font == nil {
		return nil
	}
	return g.Font.Data
}

// fontIndex 返回字形在TTC字体集合中的索引
// 返回: int TTC字面索引
func (g SceneGlyph) fontIndex() int {
	if g.Font == nil {
		return 0
	}
	return g.Font.Index
}

// weight 返回字形请求的字重值
// 返回: int 100..900字重值
func (g SceneGlyph) weight() int {
	if g.Font == nil {
		return 0
	}
	return g.Font.Weight
}

// fontBold 返回底层字面自身是否具备物理粗体属性
// 返回: bool 物理粗体标志
func (g SceneGlyph) fontBold() bool {
	if g.Font == nil {
		return false
	}
	return g.Font.Bold
}

// fontItalic 返回底层字面自身是否具备物理斜体属性
// 返回: bool 物理斜体标志
func (g SceneGlyph) fontItalic() bool {
	if g.Font == nil {
		return false
	}
	return g.Font.Italic
}

// variationCoords 返回字形使用的归一化可变字体轴坐标切片
// 返回: []float32 归一化轴坐标
func (g SceneGlyph) variationCoords() []float32 {
	if g.Font == nil {
		return nil
	}
	return g.Font.VariationCoords
}

// outline 返回字形已生成的1-EM矢量轮廓
// 返回: gfxgo.Path 1-EM矢量轮廓
func (g SceneGlyph) outline() gfxgo.Path {
	if g.Extra == nil {
		return gfxgo.Path{}
	}
	return g.Extra.Outline
}

// colorLayers 返回字形的COLR彩色图层切片
// 返回: []SceneColorGlyphLayer 彩色图层切片
func (g SceneGlyph) colorLayers() []SceneColorGlyphLayer {
	if g.Extra == nil {
		return nil
	}
	return g.Extra.ColorLayers
}

// bitmapData 返回字形的彩色位图字节切片
// 返回: []byte 位图原始字节
func (g SceneGlyph) bitmapData() []byte {
	if g.Extra == nil {
		return nil
	}
	return g.Extra.BitmapData
}

// bitmapFormat 返回字形彩色位图格式标识
// 返回: string 位图格式标识
func (g SceneGlyph) bitmapFormat() string {
	if g.Extra == nil {
		return ""
	}
	return g.Extra.BitmapFormat
}

// cluster 返回字形对应的多码点语义簇文本
// 返回: string 簇文本
func (g SceneGlyph) cluster() string {
	if g.Extra == nil {
		return ""
	}
	return g.Extra.Cluster
}

// bitmapMetrics 返回字形彩色位图的定位度量信息
// 返回: SceneColorGlyphMetrics 位图度量
func (g SceneGlyph) bitmapMetrics() SceneColorGlyphMetrics {
	if g.Extra == nil {
		return SceneColorGlyphMetrics{}
	}
	return g.Extra.BitmapMetrics
}

// ensureExtra 确保字形扩展数据结构体已分配并返回其指针
// 返回: *SceneGlyphExtra 字形扩展数据指针
func (g *SceneGlyph) ensureExtra() *SceneGlyphExtra {
	if g.Extra == nil {
		g.Extra = &SceneGlyphExtra{}
	}
	return g.Extra
}

// AddPath 向页面场景追加矢量路径元素
// 入参: p 待追加的矢量路径图元
func (s *PageScene) AddPath(p *ScenePath) {
	if s == nil || p == nil {
		return
	}
	s.Elements = append(s.Elements, SceneElement{Kind: SceneElementPath, Path: p})
}

// allocText 从页面场景连续内存池分配单个SceneText节点以减少零散堆分配
// 返回: *SceneText 指向新分配SceneText槽位的指针
func (s *PageScene) allocText() *SceneText {
	if s == nil {
		return &SceneText{}
	}
	if len(s.textArena) == cap(s.textArena) {
		s.textArena = make([]SceneText, 0, sceneTextArenaChunk)
	}
	i := len(s.textArena)
	s.textArena = s.textArena[:i+1]
	return &s.textArena[i]
}

// allocGlyphs 从页面场景连续内存池批量分配长度为n且容量封顶的SceneGlyph切片
// 入参: n 需要分配的字形数量
// 返回: []SceneGlyph 独立不越界覆盖的字形切片
func (s *PageScene) allocGlyphs(n int) []SceneGlyph {
	if n <= 0 {
		return nil
	}
	if s == nil || n > sceneGlyphArenaChunk {
		return make([]SceneGlyph, n)
	}
	if cap(s.glyphArena)-len(s.glyphArena) < n {
		s.glyphArena = make([]SceneGlyph, 0, sceneGlyphArenaChunk)
	}
	start := len(s.glyphArena)
	end := start + n
	s.glyphArena = s.glyphArena[:end]
	return s.glyphArena[start:end:end]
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

// GlyphOutline 返回当前字形的1-EM空间矢量轮廓路径，优先使用已生成的轮廓否则按内置字体面或FontData与VariationCoords惰性提取
// 返回: gfxgo.Path 1-EM矢量轮廓路径, bool 是否存在有效轮廓
func (g SceneGlyph) GlyphOutline() (gfxgo.Path, bool) {
	if g.Extra != nil && !g.Extra.Outline.Empty() {
		return g.Extra.Outline, true
	}
	if g.Font == nil {
		return gfxgo.Path{}, false
	}
	if g.Font.face != nil && g.GID != 0 {
		f := applyVariationCoordsToFace(g.Font.face, g.Font.VariationCoords)
		if p, ok, err := f.Outline(g.GID); err == nil && ok {
			return p, true
		}
	}
	if len(g.Font.Data) > 0 {
		if face, err := basefont.Parse(g.Font.Data, g.Font.Index); err == nil {
			face = applyVariationCoordsToFace(face, g.Font.VariationCoords)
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

// ExtractPageText 从页面场景按空间阅读顺序提取完整文本、复合组变换后的世界坐标边界与同行合理分隔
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
	type extractedTextItem struct {
		run      PageTextRun
		effSize  float64
		midY     float64
		minY     float64
		minX     float64
		rightX   float64
		hasRight bool
		tableID  string
		tableRow int
		tableCol int
		order    int
	}
	items := make([]extractedTextItem, 0, 16)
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
			charBounds := computeSceneTextCharBounds(t, effMat)
			effSize := t.FontSize
			if !isFiniteFloat(effSize) || effSize <= 0 {
				effSize = 11.0
			}
			if !effMat.IsZero() && !effMat.IsIdentity() {
				ap := effMat.AffineParams()
				if sy := math.Hypot(ap[2], ap[3]); isFiniteFloat(sy) && sy > 1e-6 {
					effSize *= sy
				}
			}
			minY := bounds.Min.Y
			if !isFiniteFloat(minY) {
				minY = 0
			}
			maxY := bounds.Max.Y
			if !isFiniteFloat(maxY) {
				maxY = minY
			}
			minX := bounds.Min.X
			if !isFiniteFloat(minX) {
				minX = 0
			}
			rightX := bounds.Max.X
			hasRight := isFiniteFloat(rightX) && t.Width > 0
			if !hasRight && len(charBounds) > 0 {
				maxCX := math.Inf(-1)
				for _, cb := range charBounds {
					if isFiniteFloat(cb.Max.X) && cb.Max.X > maxCX {
						maxCX = cb.Max.X
					}
				}
				if isFiniteFloat(maxCX) {
					rightX = maxCX
					hasRight = true
				}
			}
			items = append(items, extractedTextItem{
				run: PageTextRun{
					Text:       t.Text,
					Bounds:     bounds,
					CharBounds: charBounds,
					FontFamily: t.FontFamily,
					FontSize:   t.FontSize,
					Bold:       t.Bold,
					Italic:     t.Italic,
					LinkURI:    t.LinkURI,
				},
				effSize:  effSize,
				midY:     minY + 0.5*(maxY-minY),
				minY:     minY,
				minX:     minX,
				rightX:   rightX,
				hasRight: hasRight,
				tableID:  t.TableID,
				tableRow: t.TableRow,
				tableCol: t.TableCol,
				order:    len(items),
			})
		}
	}
	if len(items) == 0 {
		return pt
	}
	sort.SliceStable(items, func(i, j int) bool {
		if items[i].midY != items[j].midY {
			return items[i].midY < items[j].midY
		}
		if items[i].minX != items[j].minX {
			return items[i].minX < items[j].minX
		}
		return items[i].order < items[j].order
	})
	type visualLine struct {
		items   []extractedTextItem
		refMinY float64
		refMidY float64
		refSize float64
	}
	lines := make([]visualLine, 0, len(items))
	for _, it := range items {
		if len(lines) > 0 {
			last := &lines[len(lines)-1]
			lineTol := math.Max(math.Min(last.refSize, it.effSize)*0.5, 4.0)
			if math.Abs(it.minY-last.refMinY) <= lineTol || math.Abs(it.midY-last.refMidY) <= lineTol {
				last.items = append(last.items, it)
				if it.effSize > last.refSize {
					last.refSize = it.effSize
				}
				continue
			}
		}
		lines = append(lines, visualLine{
			items:   []extractedTextItem{it},
			refMinY: it.minY,
			refMidY: it.midY,
			refSize: it.effSize,
		})
	}
	pt.Runs = make([]PageTextRun, 0, len(items))
	var sb strings.Builder
	for li := range lines {
		lineItems := lines[li].items
		if len(lineItems) > 1 {
			sort.SliceStable(lineItems, func(i, j int) bool {
				if lineItems[i].minX != lineItems[j].minX {
					return lineItems[i].minX < lineItems[j].minX
				}
				return lineItems[i].order < lineItems[j].order
			})
		}
		if li > 0 {
			sb.WriteByte('\n')
		}
		for ii, it := range lineItems {
			pt.Runs = append(pt.Runs, it.run)
			if ii > 0 {
				prev := lineItems[ii-1]
				lastRune, _ := utf8.DecodeLastRuneInString(prev.run.Text)
				firstRune, _ := utf8.DecodeRuneInString(it.run.Text)
				if !unicode.IsSpace(lastRune) && !unicode.IsSpace(firstRune) {
					needSpace := false
					if prev.tableID != "" && it.tableID == prev.tableID && (prev.tableRow != it.tableRow || prev.tableCol != it.tableCol) {
						needSpace = true
					} else if prev.hasRight {
						gap := it.minX - prev.rightX
						minSz := math.Min(prev.effSize, it.effSize)
						spaceTol := math.Max(minSz*0.22, 2.0)
						if autoGap := cjkLatinAutoSpace(lastRune, firstRune, minSz, true, true); autoGap > 0 {
							spaceTol = math.Max(spaceTol, autoGap*1.35)
						}
						if gap > spaceTol {
							needSpace = true
						}
					}
					if needSpace {
						sb.WriteByte(' ')
					}
				}
			}
			sb.WriteString(it.run.Text)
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
