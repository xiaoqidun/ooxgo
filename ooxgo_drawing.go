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
	"cmp"
	"encoding/binary"
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
)

// DrawingML填充与自定义路径命令枚举
const (
	dmlFillInherit dmlFillKind = iota
	dmlFillNone
	dmlFillSolid
	dmlFillLinearGrad
	dmlFillPathGrad
	dmlFillBlip
	dmlFillPattern
	dmlFillGroup
)

// DrawingML SVG扩展URI与命名空间常量
const (
	dmlSVGBlipExtURI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
	dmlNSSVGBlip     = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
)

// 自定义几何路径指令类型枚举
const (
	dmlCmdMoveTo dmlGeomCmdKind = iota
	dmlCmdLnTo
	dmlCmdCubicBezTo
	dmlCmdQuadBezTo
	dmlCmdArcTo
	dmlCmdClose
)

// EMF记录类型与GDI预置对象常量
const (
	emrHeader               uint32 = 1
	emrPolyBezier           uint32 = 2
	emrPolygon              uint32 = 3
	emrPolyline             uint32 = 4
	emrPolyBezierTo         uint32 = 5
	emrPolylineTo           uint32 = 6
	emrPolyPolyline         uint32 = 7
	emrPolyPolygon          uint32 = 8
	emrSetWindowExtEx       uint32 = 9
	emrSetWindowOrgEx       uint32 = 10
	emrSetViewportExtEx     uint32 = 11
	emrSetViewportOrgEx     uint32 = 12
	emrEOF                  uint32 = 14
	emrSetPolyFillMode      uint32 = 19
	emrMoveToEx             uint32 = 27
	emrSaveDC               uint32 = 33
	emrRestoreDC            uint32 = 34
	emrSetWorldTransform    uint32 = 35
	emrModifyWorldTransform uint32 = 36
	emrSelectObject         uint32 = 37
	emrCreatePen            uint32 = 38
	emrCreateBrushIndirect  uint32 = 39
	emrDeleteObject         uint32 = 40
	emrEllipse              uint32 = 42
	emrRectangle            uint32 = 43
	emrRoundRect            uint32 = 44
	emrLineTo               uint32 = 54
	emrBeginPath            uint32 = 59
	emrEndPath              uint32 = 60
	emrCloseFigure          uint32 = 61
	emrFillPath             uint32 = 62
	emrStrokeAndFillPath    uint32 = 63
	emrStrokePath           uint32 = 64
	emrPolyBezier16         uint32 = 85
	emrPolygon16            uint32 = 86
	emrPolyline16           uint32 = 87
	emrPolyBezierTo16       uint32 = 88
	emrPolylineTo16         uint32 = 89
	emrPolyPolyline16       uint32 = 90
	emrPolyPolygon16        uint32 = 91
	emrExtCreatePen         uint32 = 95
	emfSignature            uint32 = 0x464D4520
	emfStockMask            uint32 = 0x80000000
	emfPenStyleMask         uint32 = 0x0000000F
	emfPenNull              uint32 = 5
	emfBrushNull            uint32 = 1
	emfMwtIdentity          uint32 = 1
	emfMwtLeftMultiply      uint32 = 2
	emfMwtRightMultiply     uint32 = 3
)

// WMF记录类型与魔数常量
const (
	wmfAldusMagic          uint32 = 0x9AC6CDD7
	wmrEOF                 uint16 = 0x0000
	wmrSaveDC              uint16 = 0x001E
	wmrSetPolyFillMode     uint16 = 0x0106
	wmrRestoreDC           uint16 = 0x0127
	wmrSelectObject        uint16 = 0x012D
	wmrDeleteObject        uint16 = 0x01F0
	wmrSetWindowOrg        uint16 = 0x020B
	wmrSetWindowExt        uint16 = 0x020C
	wmrLineTo              uint16 = 0x0213
	wmrMoveTo              uint16 = 0x0214
	wmrCreatePenIndirect   uint16 = 0x02FA
	wmrCreateBrushIndirect uint16 = 0x02FC
	wmrPolygon             uint16 = 0x0324
	wmrPolyline            uint16 = 0x0325
	wmrEllipse             uint16 = 0x0418
	wmrRectangle           uint16 = 0x041B
	wmrPolyPolygon         uint16 = 0x0538
	wmrRoundRect           uint16 = 0x061C
)

// dmlAllTextWarpPresets 列出ECMA-376全部标准prstTxWarp艺术字变形预设名（含textNoShape及40种变形）
var dmlAllTextWarpPresets = []string{
	"textNoShape", "textPlain", "textStop", "textTriangle", "textTriangleInverted",
	"textChevron", "textChevronInverted", "textRingInside", "textRingOutside",
	"textArchUp", "textArchDown", "textCircle", "textButton",
	"textArchUpPour", "textArchDownPour", "textCirclePour", "textButtonPour",
	"textCurveUp", "textCurveDown", "textCanUp", "textCanDown",
	"textWave1", "textWave2", "textDoubleWave1", "textWave4",
	"textInflate", "textDeflate", "textInflateBottom", "textDeflateBottom",
	"textInflateTop", "textDeflateTop", "textDeflateInflate", "textDeflateInflateDeflate",
	"textFadeRight", "textFadeLeft", "textFadeUp", "textFadeDown",
	"textSlantUp", "textSlantDown", "textCascadeUp", "textCascadeDown",
}

// dmlFillKind 表示DrawingML填充类型枚举
type dmlFillKind uint8

// dmlGeomCmdKind 表示自定义几何路径指令类型枚举
type dmlGeomCmdKind uint8

// dmlGradStop 表示渐变色标位置与颜色规格
type dmlGradStop struct {
	Pos   float64
	Color dmlColorSpec
}

// dmlSrcRect 表示图片裁剪或路径渐变中心偏移的四边百分比
type dmlSrcRect struct {
	L, T, R, B float64
}

// dmlTileSpec 表示图片平铺填充的缩放、偏移、翻转与对齐规格
type dmlTileSpec struct {
	TX, TY float64
	SX, SY float64
	Flip   string
	Align  string
}

// dmlBlipEffectOp 表示<a:blip>或<a14:imgEffect>中按XML声明顺序出现的单个图像色效操作
type dmlBlipEffectOp struct {
	Kind                 string
	Alpha                float64
	Luminance            float64
	Contrast             float64
	Threshold            float64
	ColorFrom            dmlColorSpec
	ColorTo              dmlColorSpec
	Duotone              [2]dmlColorSpec
	Color                dmlColorSpec
	HSLHue               float64
	HSLSaturation        float64
	HSLLuminance         float64
	Amount               float64
	Radius               float64
	HasGrow              bool
	Grow                 bool
	Blend                string
	Rect                 dmlSrcRect
	ArtisticEffect       string
	ArtisticTransparency float64
	ArtisticRadius       float64
	ArtisticAmount       float64
	ArtisticScale        float64
	ArtisticCrackSpace   float64
}

// dmlBlipEffects 表示<a:blip>及<a14:imgProps>内部声明的图像颜色、透明度与艺术特效集合
type dmlBlipEffects struct {
	AlphaModulateFixed    float64
	HasAlphaModulate      bool
	Luminance             float64
	Contrast              float64
	Grayscale             bool
	BiLevel               float64
	HasBiLevel            bool
	ColorFrom             dmlColorSpec
	ColorTo               dmlColorSpec
	HasColorChange        bool
	Duotone               [2]dmlColorSpec
	HasDuotone            bool
	ColorReplace          dmlColorSpec
	HasColorReplace       bool
	HasTint               bool
	TintHue               float64
	TintAmount            float64
	HasHSL                bool
	HSLHue                float64
	HSLSaturation         float64
	HSLLuminance          float64
	BlurRadius            float64
	HasBlurGrow           bool
	BlurGrow              bool
	HasFillOverlay        bool
	FillOverlayBlend      string
	FillOverlayColor      dmlColorSpec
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
	BackgroundRemovalRect dmlSrcRect
	ArtisticEffect        string
	ArtisticTransparency  float64
	ArtisticRadius        float64
	ArtisticAmount        float64
	ArtisticScale         float64
	ArtisticCrackSpace    float64
	Ops                   []dmlBlipEffectOp
}

// dmlEffectSpec 表示单个DrawingML效果（阴影、发光、柔边、倒影或模糊）解析参数
type dmlEffectSpec struct {
	Has                bool
	BlurRad            float64
	Distance           float64
	Direction          float64
	Rad                float64
	Color              dmlColorSpec
	SX                 float64
	SY                 float64
	KX                 float64
	KY                 float64
	Align              string
	StA                float64
	EndA               float64
	StartPosition      float64
	EndPosition        float64
	HasEndPosition     bool
	FadeDirection      float64
	HasFadeDirection   bool
	Prst               string
	HasRotateWithShape bool
	RotateWithShape    bool
	HasGrow            bool
	Grow               bool
}

// dmlDAGFilterOp 表示<a:effectDag>中按声明顺序解析出的扩展滤镜操作
type dmlDAGFilterOp struct {
	Kind       string
	Blend      string
	Color      dmlColorSpec
	Radius     float64
	Hue        float64
	Saturation float64
	Luminance  float64
	Brightness float64
	Contrast   float64
	Amount     float64
}

// dmlEffects 表示<a:effectLst>或<a:effectDag>容器解析得到的全部视觉效果集合
type dmlEffects struct {
	OuterShadow dmlEffectSpec
	InnerShadow dmlEffectSpec
	Glow        dmlEffectSpec
	SoftEdge    dmlEffectSpec
	Reflection  dmlEffectSpec
	Blur        dmlEffectSpec
	PrstShadow  dmlEffectSpec
	DAGOps      []dmlDAGFilterOp
}

// dmlFill 表示DrawingML完整填充样式
type dmlFill struct {
	Kind               dmlFillKind
	Color              dmlColorSpec
	BackgroundColor    dmlColorSpec
	GradientStops      []dmlGradStop
	GradientAngle      float64
	GradientScaled     bool
	HasGradientScaled  bool
	GradientFlip       string
	PathType           string
	FillToRect         dmlSrcRect
	TileRect           dmlSrcRect
	BlipRID            string
	BlipSVGRID         string
	BlipEffects        dmlBlipEffects
	Stretch            bool
	FillRect           dmlSrcRect
	Tile               bool
	TileSpec           dmlTileSpec
	SrcRect            dmlSrcRect
	Pattern            string
	RotateWithShape    bool
	HasRotateWithShape bool
}

// dmlLineEnd 表示线条起止箭头端点规格
type dmlLineEnd struct {
	Type   string
	Width  string
	Length string
	Cap    gfxgo.LineCap
}

// dmlStroke 表示DrawingML完整描边线条样式
type dmlStroke struct {
	HasLine    bool
	NoFill     bool
	HasWidth   bool
	Width      float64
	Fill       dmlFill
	HasCap     bool
	Cap        gfxgo.LineCap
	HasJoin    bool
	Join       gfxgo.LineJoin
	MiterLim   float64
	Compound   string
	Align      string
	PrstDash   string
	CustomDash []float64
	HasHeadEnd bool
	HeadEnd    dmlLineEnd
	HasTailEnd bool
	TailEnd    dmlLineEnd
}

// dmlTransform 表示DrawingML位置尺寸旋转翻转与子坐标系变换
type dmlTransform struct {
	X, Y     float64
	W, H     float64
	Rot      float64
	FlipH    bool
	FlipV    bool
	HasChOff bool
	ChX, ChY float64
	ChW, ChH float64
}

// dmlGeomGuide 表示自定义几何的调整手柄或公式指引项
type dmlGeomGuide struct {
	Name    string
	Formula string
}

// dmlGeomCmd 表示自定义几何路径单条绘图指令
type dmlGeomCmd struct {
	Kind   dmlGeomCmdKind
	Pts    [3][2]string
	WR, HR string
	StAng  string
	SwAng  string
}

// Drawing3DBackdrop 表示DrawingML三维场景背景基准面配置(<a:backdrop>)
type Drawing3DBackdrop struct {
	Anchor [3]float64
	Normal [3]float64
	Up     [3]float64
}

// Drawing3DScene 表示DrawingML三维场景相机与光照配置(<a:scene3d>)
type Drawing3DScene struct {
	Camera         string
	LightRig       string
	LightDirection string
	LightLon       float64
	LightLat       float64
	LightRev       float64
	Lon            float64
	Lat            float64
	Rev            float64
	FOV            float64
	Zoom           float64
	Backdrop       *Drawing3DBackdrop
}

// Drawing3DShape 表示DrawingML三维形状挤出、轮廓与上下倒角配置(<a:sp3d>)
type Drawing3DShape struct {
	Z                 float64
	Material          string
	ExtrusionHeight   float64
	ExtrusionColor    *gfxgo.Color
	ContourWidth      float64
	ContourColor      *gfxgo.Color
	BevelTopPreset    string
	BevelTopWidth     float64
	BevelTopHeight    float64
	BevelBottomPreset string
	BevelBottomWidth  float64
	BevelBottomHeight float64
}

// dmlGeomPath 表示自定义几何中的单条子路径定义
type dmlGeomPath struct {
	W, H        float64
	Fill        string
	Stroke      bool
	ExtrusionOK bool
	Cmds        []dmlGeomCmd
}

// dmlGeomPathPart 表示预设或自定义几何中带独立明暗填充、描边与3D挤出控制的子路径片段
type dmlGeomPathPart struct {
	Path        gfxgo.Path
	FillMode    string
	Stroke      bool
	NoExtrusion bool
}

// dmlGeomRect 表示自定义几何<a:rect>文本框四边坐标或指南公式表达式
type dmlGeomRect struct {
	Has bool
	L   string
	T   string
	R   string
	B   string
}

// dmlGeomAdjustHandle 表示自定义几何<a:ahLst>中的二维直角(ahXY)或极坐标(ahPolar)调整手柄定义
type dmlGeomAdjustHandle struct {
	Kind          string
	PosX          string
	PosY          string
	GuideRefX     string
	MinX          string
	MaxX          string
	GuideRefY     string
	MinY          string
	MaxY          string
	GuideRefR     string
	MinR          string
	MaxR          string
	GuideRefAngle string
	MinAngle      string
	MaxAngle      string
}

// dmlGeomConnectionSite 表示自定义几何<a:cxnLst>中的单个连接点角度与坐标表达式
type dmlGeomConnectionSite struct {
	Angle string
	PosX  string
	PosY  string
}

// dmlCustomGeom 表示ECMA-376<a:custGeom>完整自定义几何定义
type dmlCustomGeom struct {
	AvLst    []dmlGeomGuide
	GdLst    []dmlGeomGuide
	AhLst    []dmlGeomAdjustHandle
	CxnLst   []dmlGeomConnectionSite
	TextRect dmlGeomRect
	Paths    []dmlGeomPath
}

// dmlLightSource3D 表示三维Blinn-Phong多光源模型中的单个定向光源
type dmlLightSource3D struct {
	dir       [3]float64
	color     [3]float64
	intensity float64
}

// dmlCamera3D 保存解析后的统一三维相机旋转矩阵、透视与斜投影参数
type dmlCamera3D struct {
	rot      [9]float64
	isPersp  bool
	focalLen float64
	zoom     float64
	obliqueX float64
	obliqueY float64
	bdOffX   float64
	bdOffY   float64
	bdOffZ   float64
	hasProj  bool
}

// dmlSubPoly3D 保存三维挤出与倒角网格展开后的单条轮廓多边形及内外孔洞属性
type dmlSubPoly3D struct {
	pts    []gfxgo.Point
	closed bool
	area2  float64
	isHole bool
}

// dmlBackdrop3D 表示<a:backdrop>三维基准面锚点与法向定义
type dmlBackdrop3D struct {
	Has    bool
	Anchor [3]float64
	Normal [3]float64
	Up     [3]float64
}

// dmlScene3D 表示<a:scene3d>三维相机视角、旋转角度与光照方向配置
type dmlScene3D struct {
	Has            bool
	Camera         string
	HasRot         bool
	Lat            float64
	Lon            float64
	Rev            float64
	FOV            float64
	Zoom           float64
	LightRig       string
	LightDirection string
	HasLightRot    bool
	LightLat       float64
	LightLon       float64
	LightRev       float64
	Backdrop       dmlBackdrop3D
}

// dmlBevel3D 表示<a:bevelT>或<a:bevelB>三维倒角预设、宽度与高度配置
type dmlBevel3D struct {
	Has    bool
	Preset string
	W      float64
	H      float64
}

// dmlShape3D 表示<a:sp3d>三维挤出深度、倒角、材质与轮廓属性配置
type dmlShape3D struct {
	Has             bool
	Z               float64
	ExtrusionHeight float64
	ContourWidth    float64
	Material        string
	BevelT          dmlBevel3D
	BevelB          dmlBevel3D
	HasExtrusionClr bool
	ExtrusionClr    dmlColorSpec
	HasContourClr   bool
	ContourClr      dmlColorSpec
}

// dmlShapeProps 表示DrawingML完整图形属性集合
type dmlShapeProps struct {
	HasTransform   bool
	Transform      dmlTransform
	PresetGeometry string
	AdjustValues   map[string]float64
	CustomGeometry *dmlCustomGeom
	Fill           dmlFill
	Stroke         dmlStroke
	Effects        dmlEffects
	Scene3D        dmlScene3D
	Shape3D        dmlShape3D
	BlipSVGRID     string
}

// dmlGeomVar 保存自定义几何求值环境中的单个用户导引变量值与形状级EMU标记
type dmlGeomVar struct {
	name     string
	val      float64
	shapeEMU bool
}

// dmlGeomEnv 提供无内置map分配、无strings.Fields的ECMA-376几何变量快速求值环境
type dmlGeomEnv struct {
	w, h, ss, ls float64
	inline       [32]dmlGeomVar
	vars         []dmlGeomVar
	index        map[string]int
}

// isDMLFillTag 判断XML本地标签名是否为DrawingML填充元素
// 入参: local XML标签本地名原始字节
// 返回: bool 是否为DrawingML填充标签
func isDMLFillTag(local []byte) bool {
	switch string(local) {
	case "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill":
		return true
	}
	return false
}

// dmlParseBlipEffects 解析<a:blip>直接子级标准特效与Office2010+扩展<a:extLst>/<a14:imgEffect>/<asvg:svgBlip>特效参数
// 入参: sc 已进入blip起始标签的XML扫描器, fill 目标图像填充结构指针
func dmlParseBlipEffects(sc *xmlScanner, fill *dmlFill) {
	depth := 1
	inExtLst := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("extLst") {
					if sc.kind == xmlStart {
						inExtLst = true
						depth++
					}
					continue
				}
				switch string(sc.local) {
				case "alphaModFix":
					if amt, ok := parseDMLPercentBytes(attrOrEmpty(sc, "amt")); ok {
						v := clamp01(amt)
						fill.BlipEffects.HasAlphaModulate = true
						fill.BlipEffects.AlphaModulateFixed = v
						fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "alphaModFix", Alpha: v})
					}
				case "lum":
					var br, ct float64
					hasLum := false
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "bright")); ok {
						fill.BlipEffects.Luminance = v
						br = v
						hasLum = true
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "contrast")); ok {
						fill.BlipEffects.Contrast = v
						ct = v
						hasLum = true
					}
					if hasLum {
						fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "lum", Luminance: br, Contrast: ct})
					}
				case "grayscl":
					fill.BlipEffects.Grayscale = true
					fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "grayscl"})
				case "biLevel":
					if th, ok := parseDMLPercentBytes(attrOrEmpty(sc, "thresh")); ok {
						v := clamp01(th)
						fill.BlipEffects.HasBiLevel = true
						fill.BlipEffects.BiLevel = v
						fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "biLevel", Threshold: v})
					}
				case "tint":
					var hue, amt float64
					fill.BlipEffects.HasTint = true
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "hue")); ok {
						fill.BlipEffects.TintHue = v
						hue = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "amt")); ok {
						fill.BlipEffects.TintAmount = v
						amt = v
					}
					fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "tint", HSLHue: hue, Amount: amt})
				case "hsl":
					var hue, sat, lum float64
					fill.BlipEffects.HasHSL = true
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "hue")); ok {
						fill.BlipEffects.HSLHue = v
						hue = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sat")); ok {
						fill.BlipEffects.HSLSaturation = v
						sat = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "lum")); ok {
						fill.BlipEffects.HSLLuminance = v
						lum = v
					}
					fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "hsl", HSLHue: hue, HSLSaturation: sat, HSLLuminance: lum})
				case "blur":
					var op dmlBlipEffectOp
					op.Kind = "blur"
					if rad, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok && rad > 0 {
						ptRad := emuToPt(rad)
						fill.BlipEffects.BlurRadius = ptRad
						op.Radius = ptRad
					}
					if gv, ok := sc.attrString("grow"); ok {
						g := parseXMLBoolAttr(gv)
						fill.BlipEffects.HasBlurGrow = true
						fill.BlipEffects.BlurGrow = g
						op.HasGrow = true
						op.Grow = g
					}
					if op.Radius > 0 {
						fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, op)
					}
				case "fillOverlay":
					blend := sc.attrValue("blend")
					if blend == "" {
						blend = "over"
					}
					if sc.kind == xmlStart {
						foDepth := 1
						var overlayClr dmlColorSpec
						for foDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("solidFill") {
									sf := scanDMLFill(sc)
									if sf.Color.Kind != dmlColorNone {
										overlayClr = sf.Color
									}
									continue
								}
								if isDMLColorTag(sc.local) {
									c := scanDMLColorElement(sc)
									if c.Kind != dmlColorNone {
										overlayClr = c
									}
									continue
								}
								if sc.kind == xmlStart {
									foDepth++
								}
							case xmlEnd:
								foDepth--
							}
						}
						if overlayClr.Kind != dmlColorNone {
							fill.BlipEffects.HasFillOverlay = true
							fill.BlipEffects.FillOverlayBlend = blend
							fill.BlipEffects.FillOverlayColor = overlayClr
							fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "fillOverlay", Blend: blend, Color: overlayClr})
						}
						continue
					}
				case "alphaBiLevel":
					if th, ok := parseDMLPercentBytes(attrOrEmpty(sc, "thresh")); ok {
						v := clamp01(th)
						fill.BlipEffects.HasAlphaBiLevel = true
						fill.BlipEffects.AlphaBiLevel = v
						fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "alphaBiLevel", Threshold: v})
					}
				case "alphaInv":
					fill.BlipEffects.AlphaInvert = true
					fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "alphaInv"})
				case "alphaRepl":
					if a, ok := parseDMLPercentBytes(attrOrEmpty(sc, "a")); ok {
						v := clamp01(a)
						fill.BlipEffects.HasAlphaReplace = true
						fill.BlipEffects.AlphaReplace = v
						fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "alphaRepl", Alpha: v})
					}
				case "alphaCeiling":
					fill.BlipEffects.AlphaCeiling = true
					fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "alphaCeiling"})
				case "alphaFloor":
					fill.BlipEffects.AlphaFloor = true
					fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "alphaFloor"})
				case "clrChange":
					if sc.kind == xmlStart {
						ccDepth := 1
						var cf, ct dmlColorSpec
						for ccDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("clrFrom") && sc.kind == xmlStart {
									cf = scanChildDMLColor(sc)
									continue
								}
								if sc.isLocal("clrTo") && sc.kind == xmlStart {
									ct = scanChildDMLColor(sc)
									continue
								}
								if sc.kind == xmlStart {
									ccDepth++
								}
							case xmlEnd:
								ccDepth--
							}
						}
						if cf.Kind != dmlColorNone && ct.Kind != dmlColorNone {
							fill.BlipEffects.ColorFrom = cf
							fill.BlipEffects.ColorTo = ct
							fill.BlipEffects.HasColorChange = true
							fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "clrChange", ColorFrom: cf, ColorTo: ct})
						}
						continue
					}
				case "duotone":
					if sc.kind == xmlStart {
						dtDepth := 1
						var duo [2]dmlColorSpec
						idx := 0
						for dtDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if dtDepth == 1 && isDMLColorTag(sc.local) {
									c := scanDMLColorElement(sc)
									if idx < 2 {
										duo[idx] = c
										idx++
									}
									continue
								}
								if sc.kind == xmlStart {
									dtDepth++
								}
							case xmlEnd:
								dtDepth--
							}
						}
						if idx == 2 {
							fill.BlipEffects.Duotone = duo
							fill.BlipEffects.HasDuotone = true
							fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "duotone", Duotone: duo})
						}
						continue
					}
				case "clrRepl":
					if sc.kind == xmlStart {
						cr := scanChildDMLColor(sc)
						if cr.Kind != dmlColorNone {
							fill.BlipEffects.ColorReplace = cr
							fill.BlipEffects.HasColorReplace = true
							fill.BlipEffects.Ops = append(fill.BlipEffects.Ops, dmlBlipEffectOp{Kind: "clrRepl", Color: cr})
						}
						continue
					}
				case "imgEffect":
					if vis, ok := sc.attrString("visible"); ok && !parseXMLBoolAttr(vis) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if sc.kind == xmlStart {
						dmlScanImgEffectChildren(sc, &fill.BlipEffects)
						continue
					}
				case "svgBlip":
					if rid, ok := sc.attrString("r:embed"); ok && rid != "" {
						fill.BlipSVGRID = rid
					} else if rid, ok := sc.attrString("embed"); ok && rid != "" {
						fill.BlipSVGRID = rid
					}
				}
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			if inExtLst {
				switch string(sc.local) {
				case "imgEffect":
					if vis, ok := sc.attrString("visible"); ok && !parseXMLBoolAttr(vis) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if sc.kind == xmlStart {
						dmlScanImgEffectChildren(sc, &fill.BlipEffects)
						continue
					}
				case "svgBlip":
					if rid, ok := sc.attrString("r:embed"); ok && rid != "" {
						fill.BlipSVGRID = rid
					} else if rid, ok := sc.attrString("embed"); ok && rid != "" {
						fill.BlipSVGRID = rid
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth == 2 && inExtLst {
				inExtLst = false
			}
			depth--
		}
	}
}

// dmlScanImgEffectChildren 解析单个可见<a14:imgEffect>容器内的现代调色、锐化、抠图与艺术滤镜节点
// 入参: sc 已进入imgEffect起始标签的XML扫描器, be 目标图像特效结构指针
func dmlScanImgEffectChildren(sc *xmlScanner, be *dmlBlipEffects) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			name := string(sc.local)
			switch name {
			case "brightnessContrast":
				var br, ct float64
				be.HasBrightnessContrast = true
				if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "bright")); ok {
					be.Brightness = v
					br = v
				}
				if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "contrast")); ok {
					be.BrightnessContrast = v
					ct = v
				}
				be.Ops = append(be.Ops, dmlBlipEffectOp{Kind: "brightnessContrast", Luminance: br, Contrast: ct})
			case "saturation":
				if sat, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sat")); ok {
					v := math.Max(0, sat)
					be.HasSaturation = true
					be.Saturation = v
					be.Ops = append(be.Ops, dmlBlipEffectOp{Kind: "saturation", HSLSaturation: v})
				}
			case "colorTemperature":
				if ct, ok := parseFloatBytes(attrOrEmpty(sc, "colorTemp")); ok && ct > 0 {
					be.HasColorTemperature = true
					be.ColorTemperature = ct
					be.Ops = append(be.Ops, dmlBlipEffectOp{Kind: "colorTemperature", Amount: ct})
				}
			case "sharpenSoften":
				if amt, ok := parseDMLPercentBytes(attrOrEmpty(sc, "amount")); ok {
					be.HasSharpenSoften = true
					be.SharpenSoften = amt
					be.Ops = append(be.Ops, dmlBlipEffectOp{Kind: "sharpenSoften", Amount: amt})
				}
			case "backgroundRemoval":
				rc := scanDMLSrcRectAttrs(sc)
				be.HasBackgroundRemoval = true
				be.BackgroundRemovalRect = rc
				be.Ops = append(be.Ops, dmlBlipEffectOp{Kind: "backgroundRemoval", Rect: rc})
			case "backgroundMark":
				be.HasBackgroundRemoval = true
			default:
				if strings.HasPrefix(name, "artistic") {
					op := dmlBlipEffectOp{Kind: "artistic", ArtisticEffect: name}
					be.ArtisticEffect = name
					if tr, ok := parseDMLPercentBytes(attrOrEmpty(sc, "trans")); ok {
						v := clamp01(tr)
						be.ArtisticTransparency = v
						op.ArtisticTransparency = v
					}
					if rad, ok := parseFloatBytes(attrOrEmpty(sc, "radius")); ok && rad > 0 {
						be.ArtisticRadius = rad
						op.ArtisticRadius = rad
					} else if rad, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok && rad > 0 {
						be.ArtisticRadius = rad
						op.ArtisticRadius = rad
					} else if ps, ok := parseFloatBytes(attrOrEmpty(sc, "pencilSize")); ok && ps > 0 {
						be.ArtisticRadius = ps
						op.ArtisticRadius = ps
					} else if gs, ok := parseFloatBytes(attrOrEmpty(sc, "gridSize")); ok && gs > 0 {
						be.ArtisticRadius = gs
						op.ArtisticRadius = gs
					} else if bs, ok := parseFloatBytes(attrOrEmpty(sc, "brushSize")); ok && bs > 0 {
						be.ArtisticRadius = bs
						op.ArtisticRadius = bs
					}
					if amt, ok := parseFloatBytes(attrOrEmpty(sc, "detail")); ok {
						be.ArtisticAmount = amt
						op.ArtisticAmount = amt
					} else if pr, ok := parseFloatBytes(attrOrEmpty(sc, "pressure")); ok {
						be.ArtisticAmount = pr
						op.ArtisticAmount = pr
					} else if sm, ok := parseFloatBytes(attrOrEmpty(sc, "smoothness")); ok {
						be.ArtisticAmount = sm
						op.ArtisticAmount = sm
					} else if inten, ok := parseFloatBytes(attrOrEmpty(sc, "intensity")); ok {
						be.ArtisticAmount = inten
						op.ArtisticAmount = inten
					}
					if scv, ok := parseFloatBytes(attrOrEmpty(sc, "scaling")); ok && scv > 0 {
						be.ArtisticScale = scv
						op.ArtisticScale = scv
					}
					if cs, ok := parseFloatBytes(attrOrEmpty(sc, "crackSpacing")); ok && cs > 0 {
						be.ArtisticCrackSpace = cs
						op.ArtisticCrackSpace = cs
					}
					be.Ops = append(be.Ops, op)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// scanDMLBlipElement 扫描<a:blip>内部图像特效子元素与svgBlip扩展关系ID
// 入参: sc 处于blip事件的XML扫描器, fill 目标图像填充结构指针
func scanDMLBlipElement(sc *xmlScanner, fill *dmlFill) {
	if rid, ok := sc.attrString("r:embed"); ok && rid != "" {
		fill.BlipRID = rid
	} else if rid, ok := sc.attrString("embed"); ok && rid != "" {
		fill.BlipRID = rid
	} else if rid, ok := sc.attrString("r:link"); ok && rid != "" {
		fill.BlipRID = rid
	}
	if sc.kind != xmlStart {
		return
	}
	dmlParseBlipEffects(sc, fill)
}

// scanDMLFill 从当前填充元素事件扫描完整填充样式
// 入参: sc 处于填充元素事件的XML扫描器
// 返回: dmlFill 扫描得到的填充样式
func scanDMLFill(sc *xmlScanner) dmlFill {
	var fill dmlFill
	switch string(sc.local) {
	case "noFill":
		fill.Kind = dmlFillNone
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return fill
	case "grpFill":
		fill.Kind = dmlFillGroup
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return fill
	case "solidFill":
		fill.Kind = dmlFillSolid
		if sc.kind != xmlStart {
			return fill
		}
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 && isDMLColorTag(sc.local) {
					fill.Color = scanDMLColorElement(sc)
					continue
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		return fill
	case "gradFill":
		fill.Kind = dmlFillLinearGrad
		if rv, ok := sc.attrString("rotWithShape"); ok {
			fill.HasRotateWithShape = true
			fill.RotateWithShape = parseXMLBoolAttr(rv)
		}
		if fv, ok := sc.attrString("flip"); ok {
			fill.GradientFlip = fv
		}
		if sc.kind != xmlStart {
			return fill
		}
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				switch string(sc.local) {
				case "gs":
					pos, _ := parseDMLPercentBytes(attrOrEmpty(sc, "pos"))
					var stopColor dmlColorSpec
					if sc.kind == xmlStart {
						gsDepth := 1
						for gsDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if gsDepth == 1 && isDMLColorTag(sc.local) {
									stopColor = scanDMLColorElement(sc)
									continue
								}
								if sc.kind == xmlStart {
									gsDepth++
								}
							case xmlEnd:
								gsDepth--
							}
						}
					}
					fill.GradientStops = append(fill.GradientStops, dmlGradStop{Pos: clamp01(pos), Color: stopColor})
					continue
				case "lin":
					fill.Kind = dmlFillLinearGrad
					if ang, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "ang")); ok {
						fill.GradientAngle = ang
					}
					if sv, ok := sc.attrString("scaled"); ok {
						fill.HasGradientScaled = true
						fill.GradientScaled = parseXMLBoolAttr(sv)
					}
				case "path":
					fill.Kind = dmlFillPathGrad
					fill.PathType = sc.attrValue("path")
					if fill.PathType == "" {
						fill.PathType = "circle"
					}
				case "fillToRect":
					fill.FillToRect = scanDMLSrcRectAttrs(sc)
				case "tileRect":
					fill.TileRect = scanDMLSrcRectAttrs(sc)
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		if len(fill.GradientStops) > 1 {
			sort.SliceStable(fill.GradientStops, func(i, j int) bool {
				return fill.GradientStops[i].Pos < fill.GradientStops[j].Pos
			})
		}
		return fill
	case "blipFill":
		fill.Kind = dmlFillBlip
		if rv, ok := sc.attrString("rotWithShape"); ok {
			fill.HasRotateWithShape = true
			fill.RotateWithShape = parseXMLBoolAttr(rv)
		}
		if sc.kind != xmlStart {
			return fill
		}
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				switch string(sc.local) {
				case "blip":
					scanDMLBlipElement(sc, &fill)
					continue
				case "srcRect":
					fill.SrcRect = scanDMLSrcRectAttrs(sc)
				case "stretch":
					fill.Stretch = true
				case "fillRect":
					fill.FillRect = scanDMLSrcRectAttrs(sc)
				case "tile":
					fill.Tile = true
					fill.TileSpec = dmlTileSpec{SX: 1, SY: 1, Flip: sc.attrValue("flip"), Align: sc.attrValue("algn")}
					if tx, ok := parseFloatBytes(attrOrEmpty(sc, "tx")); ok {
						fill.TileSpec.TX = emuToPt(tx)
					}
					if ty, ok := parseFloatBytes(attrOrEmpty(sc, "ty")); ok {
						fill.TileSpec.TY = emuToPt(ty)
					}
					if sx, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sx")); ok && sx > 0 {
						fill.TileSpec.SX = sx
					}
					if sy, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sy")); ok && sy > 0 {
						fill.TileSpec.SY = sy
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		return fill
	case "pattFill":
		fill.Kind = dmlFillPattern
		fill.Pattern = sc.attrValue("prst")
		if sc.kind != xmlStart {
			return fill
		}
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if sc.isLocal("fgClr") && sc.kind == xmlStart {
					fill.Color = scanChildDMLColor(sc)
					continue
				}
				if sc.isLocal("bgClr") && sc.kind == xmlStart {
					fill.BackgroundColor = scanChildDMLColor(sc)
					continue
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		return fill
	}
	return fill
}

// dmlScanEffects 从<a:effectLst>或<a:effectDag>事件扫描外阴影、内阴影、发光、柔边、倒影、模糊与预设阴影
// 入参: sc 处于effectLst或effectDag事件的XML扫描器
// 返回: dmlEffects 视觉效果参数集合
func dmlScanEffects(sc *xmlScanner) dmlEffects {
	var eff dmlEffects
	if sc.kind != xmlStart {
		return eff
	}
	isDAG := sc.isLocal("effectDag")
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 || isDAG {
				switch string(sc.local) {
				case "outerShdw":
					spec := dmlEffectSpec{Has: true, SX: 1, SY: 1, Align: sc.attrValue("algn")}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "blurRad")); ok && v > 0 {
						spec.BlurRad = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "dist")); ok && v >= 0 {
						spec.Distance = emuToPt(v)
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "dir")); ok {
						spec.Direction = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sx")); ok && v != 0 {
						spec.SX = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sy")); ok && v != 0 {
						spec.SY = v
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "kx")); ok {
						spec.KX = v
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "ky")); ok {
						spec.KY = v
					}
					if rv, ok := sc.attrString("rotWithShape"); ok {
						spec.HasRotateWithShape = true
						spec.RotateWithShape = parseXMLBoolAttr(rv)
					}
					if sc.kind == xmlStart {
						spec.Color = scanChildDMLColor(sc)
					}
					eff.OuterShadow = spec
					continue
				case "innerShdw":
					spec := dmlEffectSpec{Has: true}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "blurRad")); ok && v > 0 {
						spec.BlurRad = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "dist")); ok && v >= 0 {
						spec.Distance = emuToPt(v)
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "dir")); ok {
						spec.Direction = v
					}
					if sc.kind == xmlStart {
						spec.Color = scanChildDMLColor(sc)
					}
					eff.InnerShadow = spec
					continue
				case "prstShdw":
					spec := dmlEffectSpec{Has: true, Prst: sc.attrValue("prst"), BlurRad: 3.0}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "dist")); ok && v >= 0 {
						spec.Distance = emuToPt(v)
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "dir")); ok {
						spec.Direction = v
					}
					if sc.kind == xmlStart {
						spec.Color = scanChildDMLColor(sc)
					}
					eff.PrstShadow = spec
					continue
				case "glow":
					spec := dmlEffectSpec{Has: true}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok && v > 0 {
						spec.Rad = emuToPt(v)
					}
					if sc.kind == xmlStart {
						spec.Color = scanChildDMLColor(sc)
					}
					eff.Glow = spec
					continue
				case "softEdge":
					spec := dmlEffectSpec{Has: true}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok && v > 0 {
						spec.Rad = emuToPt(v)
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					eff.SoftEdge = spec
					continue
				case "reflection":
					spec := dmlEffectSpec{Has: true, StA: 1.0, EndA: 0.0, StartPosition: 0.0, EndPosition: 1.0, FadeDirection: 90.0, Direction: 90.0, SX: 1.0, SY: -1.0, Align: sc.attrValue("algn")}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "blurRad")); ok && v > 0 {
						spec.BlurRad = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "dist")); ok && v >= 0 {
						spec.Distance = emuToPt(v)
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "dir")); ok {
						spec.Direction = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "stA")); ok {
						spec.StA = clamp01(v)
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "endA")); ok {
						spec.EndA = clamp01(v)
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "stPos")); ok {
						spec.StartPosition = clamp01(v)
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "endPos")); ok {
						spec.EndPosition = clamp01(v)
						spec.HasEndPosition = true
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "fadeDir")); ok {
						spec.FadeDirection = v
						spec.HasFadeDirection = true
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sx")); ok && v != 0 {
						spec.SX = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sy")); ok && v != 0 {
						spec.SY = v
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "kx")); ok {
						spec.KX = v
					}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "ky")); ok {
						spec.KY = v
					}
					if rv, ok := sc.attrString("rotWithShape"); ok {
						spec.HasRotateWithShape = true
						spec.RotateWithShape = parseXMLBoolAttr(rv)
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					eff.Reflection = spec
					continue
				case "blur":
					spec := dmlEffectSpec{Has: true}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok && v > 0 {
						spec.Rad = emuToPt(v)
					}
					if gv, ok := sc.attrString("grow"); ok {
						spec.HasGrow = true
						spec.Grow = parseXMLBoolAttr(gv)
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					eff.Blur = spec
					continue
				case "cont":
					if sc.kind == xmlStart {
						depth++
					}
					continue
				case "blend":
					if isDAG {
						bMode := sc.attrValue("blend")
						if bMode == "" {
							bMode = "over"
						}
						eff.DAGOps = append(eff.DAGOps, dmlDAGFilterOp{Kind: "blend", Blend: bMode})
					}
					if sc.kind == xmlStart {
						depth++
					}
					continue
				case "fillOverlay":
					op := dmlDAGFilterOp{Kind: "fillOverlay", Blend: sc.attrValue("blend")}
					if op.Blend == "" {
						op.Blend = "over"
					}
					if sc.kind == xmlStart {
						foDepth := 1
						for foDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if foDepth == 1 && isDMLFillTag(sc.local) {
									f := scanDMLFill(sc)
									if f.Kind == dmlFillSolid {
										op.Color = f.Color
									} else if len(f.GradientStops) > 0 {
										op.Color = f.GradientStops[0].Color
									}
									continue
								}
								if foDepth == 1 && isDMLColorTag(sc.local) {
									op.Color = scanDMLColorElement(sc)
									continue
								}
								if sc.kind == xmlStart {
									foDepth++
								}
							case xmlEnd:
								foDepth--
							}
						}
					}
					if op.Color.Kind != dmlColorNone {
						eff.DAGOps = append(eff.DAGOps, op)
					}
					continue
				case "alphaOutset":
					op := dmlDAGFilterOp{Kind: "alphaOutset"}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok {
						op.Radius = emuToPt(v)
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					if math.Abs(op.Radius) > 1e-4 {
						eff.DAGOps = append(eff.DAGOps, op)
					}
					continue
				case "hsl":
					op := dmlDAGFilterOp{Kind: "hsl"}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "hue")); ok {
						op.Hue = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sat")); ok {
						op.Saturation = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "lum")); ok {
						op.Luminance = v
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					if op.Hue != 0 || op.Saturation != 0 || op.Luminance != 0 {
						eff.DAGOps = append(eff.DAGOps, op)
					}
					continue
				case "lum":
					op := dmlDAGFilterOp{Kind: "lum"}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "bright")); ok {
						op.Brightness = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "contrast")); ok {
						op.Contrast = v
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					if op.Brightness != 0 || op.Contrast != 0 {
						eff.DAGOps = append(eff.DAGOps, op)
					}
					continue
				case "tint":
					op := dmlDAGFilterOp{Kind: "tint"}
					if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "hue")); ok {
						op.Hue = v
					}
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "amt")); ok {
						op.Amount = v
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					if op.Amount != 0 {
						eff.DAGOps = append(eff.DAGOps, op)
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return eff
}

// scanChildDMLColor 扫描当前已进入容器元素内的首个颜色子元素并消耗至容器结束
// 入参: sc 处于颜色容器起始标签的XML扫描器
// 返回: dmlColorSpec 扫描得到的子颜色规格
func scanChildDMLColor(sc *xmlScanner) dmlColorSpec {
	var spec dmlColorSpec
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && isDMLColorTag(sc.local) {
				spec = scanDMLColorElement(sc)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return spec
}

// scanDMLSrcRectAttrs 提取l/t/r/b四边百分比属性
// 入参: sc 处于目标元素事件的XML扫描器
// 返回: dmlSrcRect 四边百分比矩形
func scanDMLSrcRectAttrs(sc *xmlScanner) dmlSrcRect {
	l, _ := parseDMLPercentBytes(attrOrEmpty(sc, "l"))
	t, _ := parseDMLPercentBytes(attrOrEmpty(sc, "t"))
	r, _ := parseDMLPercentBytes(attrOrEmpty(sc, "r"))
	b, _ := parseDMLPercentBytes(attrOrEmpty(sc, "b"))
	return dmlSrcRect{L: l, T: t, R: r, B: b}
}

// scanDMLStroke 从<a:ln>事件扫描完整描边样式
// 入参: sc 处于ln事件的XML扫描器
// 返回: dmlStroke 扫描得到的描边样式
func scanDMLStroke(sc *xmlScanner) dmlStroke {
	st := dmlStroke{
		HasLine:  true,
		Cap:      gfxgo.CapButt,
		Join:     gfxgo.JoinMiter,
		MiterLim: 8.0,
		Compound: sc.attrValue("cmpd"),
		Align:    sc.attrValue("algn"),
	}
	if w, ok := parseFloatBytes(attrOrEmpty(sc, "w")); ok && w > 0 {
		st.HasWidth = true
		st.Width = emuToPt(w)
	}
	switch sc.attrValue("cap") {
	case "rnd":
		st.HasCap = true
		st.Cap = gfxgo.CapRound
	case "sq":
		st.HasCap = true
		st.Cap = gfxgo.CapSquare
	case "flat":
		st.HasCap = true
		st.Cap = gfxgo.CapButt
	}
	if sc.kind != xmlStart {
		return st
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "noFill":
					st.NoFill = true
					st.Fill = dmlFill{Kind: dmlFillNone}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "solidFill", "gradFill", "pattFill", "grpFill":
					st.Fill = scanDMLFill(sc)
					continue
				case "prstDash":
					st.PrstDash = sc.attrValue("val")
				case "custDash":
					if sc.kind == xmlStart {
						cdDepth := 1
						for cdDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("ds") {
									d, okD := parseDMLPercentBytes(attrOrEmpty(sc, "d"))
									sp, okS := parseDMLPercentBytes(attrOrEmpty(sc, "sp"))
									if okD && okS && d > 0 && sp > 0 {
										st.CustomDash = append(st.CustomDash, d, sp)
									}
								}
								if sc.kind == xmlStart {
									cdDepth++
								}
							case xmlEnd:
								cdDepth--
							}
						}
						continue
					}
				case "round":
					st.HasJoin = true
					st.Join = gfxgo.JoinRound
				case "bevel":
					st.HasJoin = true
					st.Join = gfxgo.JoinBevel
				case "miter":
					st.HasJoin = true
					st.Join = gfxgo.JoinMiter
					if lim, ok := parseDMLPercentBytes(attrOrEmpty(sc, "lim")); ok && lim > 0 {
						st.MiterLim = lim
					}
				case "headEnd":
					st.HasHeadEnd = true
					st.HeadEnd = dmlLineEnd{
						Type:   sc.attrValue("type"),
						Width:  sc.attrValue("w"),
						Length: sc.attrValue("len"),
						Cap:    st.Cap,
					}
				case "tailEnd":
					st.HasTailEnd = true
					st.TailEnd = dmlLineEnd{
						Type:   sc.attrValue("type"),
						Width:  sc.attrValue("w"),
						Length: sc.attrValue("len"),
						Cap:    st.Cap,
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return st
}

// parseXMLBoolAttr 解析XML布尔属性值（1/true为真）
// 入参: v XML属性字符串值
// 返回: bool 解析后的布尔值
func parseXMLBoolAttr(v string) bool {
	return v == "1" || strings.EqualFold(v, "true")
}

// scanDMLTransform 从<a:xfrm>事件扫描位置尺寸旋转与翻转属性
// 入参: sc 处于xfrm事件的XML扫描器
// 返回: dmlTransform 二维变换属性
func scanDMLTransform(sc *xmlScanner) dmlTransform {
	var xf dmlTransform
	if rot, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "rot")); ok {
		xf.Rot = rot
	}
	xf.FlipH = parseXMLBoolAttr(sc.attrValue("flipH"))
	xf.FlipV = parseXMLBoolAttr(sc.attrValue("flipV"))
	if sc.kind != xmlStart {
		return xf
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "off":
					if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
						xf.X = emuToPt(x)
					}
					if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
						xf.Y = emuToPt(y)
					}
				case "ext":
					if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok {
						xf.W = emuToPt(cx)
					}
					if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok {
						xf.H = emuToPt(cy)
					}
				case "chOff":
					xf.HasChOff = true
					if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
						xf.ChX = emuToPt(x)
					}
					if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
						xf.ChY = emuToPt(y)
					}
				case "chExt":
					xf.HasChOff = true
					if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok {
						xf.ChW = emuToPt(cx)
					}
					if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok {
						xf.ChH = emuToPt(cy)
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return xf
}

// scanDMLCustomGeom 从<a:custGeom>事件扫描自定义几何公式、调整手柄、连接点与路径指令
// 入参: sc 处于custGeom事件的XML扫描器
// 返回: *dmlCustomGeom 自定义几何定义
func scanDMLCustomGeom(sc *xmlScanner) *dmlCustomGeom {
	cg := &dmlCustomGeom{}
	if sc.kind != xmlStart {
		return cg
	}
	depth := 1
	section := ""
	activeHandleIdx := -1
	activeCxnIdx := -1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "avLst", "gdLst", "ahLst", "cxnLst", "pathLst":
					section = string(sc.local)
				case "rect":
					cg.TextRect = dmlGeomRect{
						Has: true,
						L:   sc.attrValue("l"),
						T:   sc.attrValue("t"),
						R:   sc.attrValue("r"),
						B:   sc.attrValue("b"),
					}
					section = ""
				default:
					section = ""
				}
			} else if depth == 2 {
				if (section == "avLst" || section == "gdLst") && sc.isLocal("gd") {
					g := dmlGeomGuide{Name: sc.attrValue("name"), Formula: sc.attrValue("fmla")}
					if section == "avLst" {
						cg.AvLst = append(cg.AvLst, g)
					} else {
						cg.GdLst = append(cg.GdLst, g)
					}
				} else if section == "ahLst" && (sc.isLocal("ahXY") || sc.isLocal("ahPolar")) {
					h := dmlGeomAdjustHandle{
						GuideRefX:     sc.attrValue("gdRefX"),
						MinX:          sc.attrValue("minX"),
						MaxX:          sc.attrValue("maxX"),
						GuideRefY:     sc.attrValue("gdRefY"),
						MinY:          sc.attrValue("minY"),
						MaxY:          sc.attrValue("maxY"),
						GuideRefR:     sc.attrValue("gdRefR"),
						MinR:          sc.attrValue("minR"),
						MaxR:          sc.attrValue("maxR"),
						GuideRefAngle: sc.attrValue("gdRefAng"),
						MinAngle:      sc.attrValue("minAng"),
						MaxAngle:      sc.attrValue("maxAng"),
					}
					if sc.isLocal("ahPolar") {
						h.Kind = "polar"
					} else {
						h.Kind = "xy"
					}
					cg.AhLst = append(cg.AhLst, h)
					if sc.kind == xmlStart {
						activeHandleIdx = len(cg.AhLst) - 1
					}
				} else if section == "cxnLst" && sc.isLocal("cxn") {
					c := dmlGeomConnectionSite{Angle: sc.attrValue("ang")}
					cg.CxnLst = append(cg.CxnLst, c)
					if sc.kind == xmlStart {
						activeCxnIdx = len(cg.CxnLst) - 1
					}
				} else if section == "pathLst" && sc.isLocal("path") {
					gp := scanDMLGeomPath(sc)
					cg.Paths = append(cg.Paths, gp)
					continue
				}
			} else if depth == 3 && sc.isLocal("pos") {
				if activeHandleIdx >= 0 && activeHandleIdx < len(cg.AhLst) {
					cg.AhLst[activeHandleIdx].PosX = sc.attrValue("x")
					cg.AhLst[activeHandleIdx].PosY = sc.attrValue("y")
				} else if activeCxnIdx >= 0 && activeCxnIdx < len(cg.CxnLst) {
					cg.CxnLst[activeCxnIdx].PosX = sc.attrValue("x")
					cg.CxnLst[activeCxnIdx].PosY = sc.attrValue("y")
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 2 {
				activeHandleIdx = -1
				activeCxnIdx = -1
			} else if depth == 1 {
				section = ""
			}
		}
	}
	return cg
}

// scanDMLGeomPath 从<a:path>事件扫描单条自定义几何子路径
// 入参: sc 处于path事件的XML扫描器
// 返回: dmlGeomPath 单条自定义几何子路径定义
func scanDMLGeomPath(sc *xmlScanner) dmlGeomPath {
	gp := dmlGeomPath{Stroke: true, ExtrusionOK: true, Fill: sc.attrValue("fill")}
	if w, ok := parseFloatBytes(attrOrEmpty(sc, "w")); ok && w > 0 {
		gp.W = w
	}
	if h, ok := parseFloatBytes(attrOrEmpty(sc, "h")); ok && h > 0 {
		gp.H = h
	}
	if s, ok := sc.attrString("stroke"); ok && (s == "0" || strings.EqualFold(s, "false")) {
		gp.Stroke = false
	}
	if e, ok := sc.attrString("extrusionOk"); ok && (e == "0" || strings.EqualFold(e, "false")) {
		gp.ExtrusionOK = false
	}
	if sc.kind != xmlStart {
		return gp
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "moveTo":
					pts := scanGeomCmdPoints(sc)
					if len(pts) >= 1 {
						gp.Cmds = append(gp.Cmds, dmlGeomCmd{Kind: dmlCmdMoveTo, Pts: [3][2]string{pts[0]}})
					}
					continue
				case "lnTo":
					pts := scanGeomCmdPoints(sc)
					if len(pts) >= 1 {
						gp.Cmds = append(gp.Cmds, dmlGeomCmd{Kind: dmlCmdLnTo, Pts: [3][2]string{pts[0]}})
					}
					continue
				case "quadBezTo":
					pts := scanGeomCmdPoints(sc)
					if len(pts) >= 2 {
						gp.Cmds = append(gp.Cmds, dmlGeomCmd{Kind: dmlCmdQuadBezTo, Pts: [3][2]string{pts[0], pts[1]}})
					}
					continue
				case "cubicBezTo":
					pts := scanGeomCmdPoints(sc)
					if len(pts) >= 3 {
						gp.Cmds = append(gp.Cmds, dmlGeomCmd{Kind: dmlCmdCubicBezTo, Pts: [3][2]string{pts[0], pts[1], pts[2]}})
					}
					continue
				case "arcTo":
					gp.Cmds = append(gp.Cmds, dmlGeomCmd{
						Kind:  dmlCmdArcTo,
						WR:    sc.attrValue("wR"),
						HR:    sc.attrValue("hR"),
						StAng: sc.attrValue("stAng"),
						SwAng: sc.attrValue("swAng"),
					})
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "close":
					gp.Cmds = append(gp.Cmds, dmlGeomCmd{Kind: dmlCmdClose})
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return gp
}

// scanGeomCmdPoints 读取绘图指令子元素内的所有<a:pt x="" y=""/>坐标表达式
// 入参: sc 处于绘图指令起始标签的XML扫描器
// 返回: [][2]string 控制点xy坐标表达式切片
func scanGeomCmdPoints(sc *xmlScanner) [][2]string {
	if sc.kind != xmlStart {
		return nil
	}
	var pts [][2]string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("pt") {
				pts = append(pts, [2]string{sc.attrValue("x"), sc.attrValue("y")})
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return pts
}

// scanDMLShapeProps 从<*:spPr>事件扫描图形变换、几何、填充与描边属性
// 入参: sc 处于spPr事件的XML扫描器
// 返回: dmlShapeProps 图形属性集合
func scanDMLShapeProps(sc *xmlScanner) dmlShapeProps {
	var sp dmlShapeProps
	if sc.kind != xmlStart {
		return sp
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "xfrm":
					sp.HasTransform = true
					sp.Transform = scanDMLTransform(sc)
					continue
				case "prstGeom":
					sp.PresetGeometry = sc.attrValue("prst")
					if sc.kind == xmlStart {
						sp.AdjustValues = scanPresetAdjustValues(sc)
					}
					continue
				case "custGeom":
					sp.CustomGeometry = scanDMLCustomGeom(sc)
					continue
				case "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill":
					sp.Fill = scanDMLFill(sc)
					if sp.Fill.BlipSVGRID != "" {
						sp.BlipSVGRID = sp.Fill.BlipSVGRID
					}
					continue
				case "ln":
					sp.Stroke = scanDMLStroke(sc)
					continue
				case "effectLst", "effectDag":
					sp.Effects = dmlScanEffects(sc)
					continue
				case "scene3d":
					sp.Scene3D = scanDMLScene3D(sc)
					continue
				case "sp3d":
					sp.Shape3D = scanDMLShape3D(sc)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return sp
}

// scanDMLScene3D 从<a:scene3d>事件扫描三维相机预设、视场角、缩放、旋转角、光照（含lightRig/rot）与基准面配置
// 入参: sc 处于scene3d事件的XML扫描器
// 返回: dmlScene3D 三维场景相机与光照配置
func scanDMLScene3D(sc *xmlScanner) dmlScene3D {
	s3 := dmlScene3D{Has: true}
	if sc.kind != xmlStart {
		return s3
	}
	depth := 1
	inCamera := false
	inLightRig := false
	inBackdrop := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "camera":
					s3.Camera = sc.attrValue("prst")
					if fov, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "fov")); ok && fov > 0 {
						s3.FOV = fov
					}
					if zm, ok := parseDMLPercentBytes(attrOrEmpty(sc, "zoom")); ok && zm > 0 {
						s3.Zoom = zm
					}
					if sc.kind == xmlStart {
						inCamera = true
					}
				case "lightRig":
					s3.LightRig = sc.attrValue("rig")
					s3.LightDirection = sc.attrValue("dir")
					if sc.kind == xmlStart {
						inLightRig = true
					}
				case "backdrop":
					s3.Backdrop.Has = true
					if sc.kind == xmlStart {
						inBackdrop = true
					}
				}
			} else if depth == 2 && inCamera && sc.isLocal("rot") {
				s3.HasRot = true
				if lat, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "lat")); ok {
					s3.Lat = lat
				}
				if lon, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "lon")); ok {
					s3.Lon = lon
				}
				if rev, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "rev")); ok {
					s3.Rev = rev
				}
			} else if depth == 2 && inLightRig && sc.isLocal("rot") {
				s3.HasLightRot = true
				if lat, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "lat")); ok {
					s3.LightLat = lat
				}
				if lon, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "lon")); ok {
					s3.LightLon = lon
				}
				if rev, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "rev")); ok {
					s3.LightRev = rev
				}
			} else if depth == 2 && inBackdrop {
				switch string(sc.local) {
				case "anchor":
					x, _ := parseFloatBytes(attrOrEmpty(sc, "x"))
					y, _ := parseFloatBytes(attrOrEmpty(sc, "y"))
					z, _ := parseFloatBytes(attrOrEmpty(sc, "z"))
					s3.Backdrop.Anchor = [3]float64{emuToPt(x), emuToPt(y), emuToPt(z)}
				case "norm":
					dx, _ := parseFloatBytes(attrOrEmpty(sc, "dx"))
					dy, _ := parseFloatBytes(attrOrEmpty(sc, "dy"))
					dz, _ := parseFloatBytes(attrOrEmpty(sc, "dz"))
					s3.Backdrop.Normal = [3]float64{emuToPt(dx), emuToPt(dy), emuToPt(dz)}
				case "up":
					dx, _ := parseFloatBytes(attrOrEmpty(sc, "dx"))
					dy, _ := parseFloatBytes(attrOrEmpty(sc, "dy"))
					dz, _ := parseFloatBytes(attrOrEmpty(sc, "dz"))
					s3.Backdrop.Up = [3]float64{emuToPt(dx), emuToPt(dy), emuToPt(dz)}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth == 2 {
				inCamera = false
				inLightRig = false
				inBackdrop = false
			}
			depth--
		}
	}
	return s3
}

// scanDMLShape3D 从<a:sp3d>事件扫描三维Z抬升、倒角、挤出深度、挤出色与轮廓边属性
// 入参: sc 处于sp3d事件的XML扫描器
// 返回: dmlShape3D 三维形状立体与倒角配置
func scanDMLShape3D(sc *xmlScanner) dmlShape3D {
	sp3 := dmlShape3D{Has: true, Material: sc.attrValue("prstMaterial")}
	if zv, ok := parseFloatBytes(attrOrEmpty(sc, "z")); ok {
		sp3.Z = emuToPt(zv)
	}
	if eh, ok := parseFloatBytes(attrOrEmpty(sc, "extrusionH")); ok && eh > 0 {
		sp3.ExtrusionHeight = emuToPt(eh)
	}
	if cw, ok := parseFloatBytes(attrOrEmpty(sc, "contourW")); ok && cw > 0 {
		sp3.ContourWidth = emuToPt(cw)
	}
	if sc.kind != xmlStart {
		return sp3
	}
	parseBevel := func(s *xmlScanner) dmlBevel3D {
		bv := dmlBevel3D{Has: true, Preset: s.attrValue("prst"), W: 6.0, H: 6.0}
		if w, ok := parseFloatBytes(attrOrEmpty(s, "w")); ok && w >= 0 {
			bv.W = emuToPt(w)
		}
		if h, ok := parseFloatBytes(attrOrEmpty(s, "h")); ok && h >= 0 {
			bv.H = emuToPt(h)
		}
		return bv
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "bevelT":
					sp3.BevelT = parseBevel(sc)
				case "bevelB":
					sp3.BevelB = parseBevel(sc)
				case "extrusionClr":
					if sc.kind == xmlStart {
						spec := scanChildDMLColor(sc)
						if spec.Kind != dmlColorNone {
							sp3.HasExtrusionClr = true
							sp3.ExtrusionClr = spec
						}
						continue
					}
				case "contourClr":
					if sc.kind == xmlStart {
						spec := scanChildDMLColor(sc)
						if spec.Kind != dmlColorNone {
							sp3.HasContourClr = true
							sp3.ContourClr = spec
						}
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return sp3
}

// dmlScene3DFromPublic 将公开Drawing3DScene模型转换为内部dmlScene3D结构
// 入参: sc3 公开三维场景配置指针
// 返回: dmlScene3D 内部三维场景配置
func dmlScene3DFromPublic(sc3 *Drawing3DScene) dmlScene3D {
	if sc3 == nil {
		return dmlScene3D{}
	}
	hasRot := sc3.Lon != 0 || sc3.Lat != 0 || sc3.Rev != 0
	hasLightRot := sc3.LightLon != 0 || sc3.LightLat != 0 || sc3.LightRev != 0
	out := dmlScene3D{
		Has:            true,
		Camera:         sc3.Camera,
		HasRot:         hasRot,
		Lat:            sc3.Lat,
		Lon:            sc3.Lon,
		Rev:            sc3.Rev,
		FOV:            sc3.FOV,
		Zoom:           sc3.Zoom,
		LightRig:       sc3.LightRig,
		LightDirection: sc3.LightDirection,
		HasLightRot:    hasLightRot,
		LightLat:       sc3.LightLat,
		LightLon:       sc3.LightLon,
		LightRev:       sc3.LightRev,
	}
	if sc3.Backdrop != nil {
		out.Backdrop = dmlBackdrop3D{
			Has:    true,
			Anchor: sc3.Backdrop.Anchor,
			Normal: sc3.Backdrop.Normal,
			Up:     sc3.Backdrop.Up,
		}
	}
	return out
}

// dmlScene3DToPublic 将内部dmlScene3D结构转换为公开Drawing3DScene指针
// 入参: s3 内部三维场景配置
// 返回: *Drawing3DScene 公开三维场景配置指针，未配置时返回nil
func dmlScene3DToPublic(s3 dmlScene3D) *Drawing3DScene {
	if !s3.Has {
		return nil
	}
	if s3.Camera == "" && s3.LightRig == "" && s3.LightDirection == "" && !s3.HasRot && !s3.HasLightRot && s3.FOV <= 0 && s3.Zoom <= 0 && !s3.Backdrop.Has {
		return nil
	}
	out := &Drawing3DScene{
		Camera:         s3.Camera,
		LightRig:       s3.LightRig,
		LightDirection: s3.LightDirection,
		LightLon:       s3.LightLon,
		LightLat:       s3.LightLat,
		LightRev:       s3.LightRev,
		Lon:            s3.Lon,
		Lat:            s3.Lat,
		Rev:            s3.Rev,
		FOV:            s3.FOV,
		Zoom:           s3.Zoom,
	}
	if s3.Backdrop.Has {
		out.Backdrop = &Drawing3DBackdrop{
			Anchor: s3.Backdrop.Anchor,
			Normal: s3.Backdrop.Normal,
			Up:     s3.Backdrop.Up,
		}
	}
	return out
}

// dmlShape3DFromPublic 将公开Drawing3DShape模型转换为内部dmlShape3D结构
// 入参: sp3 公开三维形状配置指针
// 返回: dmlShape3D 内部三维形状配置
func dmlShape3DFromPublic(sp3 *Drawing3DShape) dmlShape3D {
	if sp3 == nil {
		return dmlShape3D{}
	}
	out := dmlShape3D{
		Has:             true,
		Z:               sp3.Z,
		Material:        sp3.Material,
		ExtrusionHeight: sp3.ExtrusionHeight,
		ContourWidth:    sp3.ContourWidth,
	}
	if sp3.BevelTopPreset != "" || sp3.BevelTopWidth > 0 || sp3.BevelTopHeight > 0 {
		w, h := sp3.BevelTopWidth, sp3.BevelTopHeight
		if w <= 0 && h <= 0 {
			w, h = 6.0, 6.0
		}
		out.BevelT = dmlBevel3D{Has: true, Preset: sp3.BevelTopPreset, W: w, H: h}
	}
	if sp3.BevelBottomPreset != "" || sp3.BevelBottomWidth > 0 || sp3.BevelBottomHeight > 0 {
		w, h := sp3.BevelBottomWidth, sp3.BevelBottomHeight
		if w <= 0 && h <= 0 {
			w, h = 6.0, 6.0
		}
		out.BevelB = dmlBevel3D{Has: true, Preset: sp3.BevelBottomPreset, W: w, H: h}
	}
	if sp3.ExtrusionColor != nil {
		out.HasExtrusionClr = true
		out.ExtrusionClr = dmlColorSpec{Kind: dmlColorSRGB, RGB: *sp3.ExtrusionColor}
	}
	if sp3.ContourColor != nil {
		out.HasContourClr = true
		out.ContourClr = dmlColorSpec{Kind: dmlColorSRGB, RGB: *sp3.ContourColor}
	}
	return out
}

// dmlShape3DToPublic 将内部dmlShape3D结构按主题配色转换为公开Drawing3DShape指针
// 入参: sp3 内部三维形状配置, theme 文档主题数据, clrMap 颜色映射表
// 返回: *Drawing3DShape 公开三维形状配置指针，未配置时返回nil
func dmlShape3DToPublic(sp3 dmlShape3D, theme *themeData, clrMap map[string]string) *Drawing3DShape {
	if !sp3.Has {
		return nil
	}
	if sp3.Z == 0 && sp3.Material == "" && sp3.ExtrusionHeight <= 0 && sp3.ContourWidth <= 0 && !sp3.BevelT.Has && !sp3.BevelB.Has && !sp3.HasExtrusionClr && !sp3.HasContourClr {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	out := &Drawing3DShape{
		Z:               sp3.Z,
		Material:        sp3.Material,
		ExtrusionHeight: sp3.ExtrusionHeight,
		ContourWidth:    sp3.ContourWidth,
	}
	if sp3.BevelT.Has {
		out.BevelTopPreset = sp3.BevelT.Preset
		out.BevelTopWidth = sp3.BevelT.W
		out.BevelTopHeight = sp3.BevelT.H
	}
	if sp3.BevelB.Has {
		out.BevelBottomPreset = sp3.BevelB.Preset
		out.BevelBottomWidth = sp3.BevelB.W
		out.BevelBottomHeight = sp3.BevelB.H
	}
	if sp3.HasExtrusionClr {
		if c, ok := th.resolveColor(sp3.ExtrusionClr, clrMap, nil); ok {
			out.ExtrusionColor = &c
		}
	}
	if sp3.HasContourClr {
		if c, ok := th.resolveColor(sp3.ContourClr, clrMap, nil); ok {
			out.ContourColor = &c
		}
	}
	return out
}

// scaleFloatToInt64Sat 按比例因子将有限浮点四舍五入并饱和钳制为int64以防非有限值或极大浮点回绕溢出
// 入参: v 原始浮点数值, factor 缩放比例因子
// 返回: int64 饱和钳制后的整数结果
func scaleFloatToInt64Sat(v, factor float64) int64 {
	if math.IsNaN(v) || math.IsInf(v, 0) || math.IsNaN(factor) || math.IsInf(factor, 0) {
		return 0
	}
	scaled := math.Round(v * factor)
	if math.IsNaN(scaled) {
		return 0
	}
	const maxSafeInt64Float = 9223372036854774784.0
	if scaled >= maxSafeInt64Float {
		return math.MaxInt64
	}
	if scaled <= -maxSafeInt64Float {
		return math.MinInt64
	}
	return int64(scaled)
}

// appendDML3DXML 将公开Drawing3DScene与Drawing3DShape序列化为标准<a:scene3d>与<a:sp3d>节点并防范浮点转int64溢出
// 入参: buf 目标XML字节缓冲, sc3 三维场景配置指针, sp3 三维形状配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func appendDML3DXML(buf []byte, sc3 *Drawing3DScene, sp3 *Drawing3DShape) []byte {
	if sc3 != nil {
		cam := strings.TrimSpace(sc3.Camera)
		if cam == "" {
			cam = "orthographicFront"
		}
		rig := strings.TrimSpace(sc3.LightRig)
		if rig == "" {
			rig = "threePt"
		}
		dir := strings.TrimSpace(sc3.LightDirection)
		if dir == "" {
			dir = "t"
		}
		buf = append(buf, `<a:scene3d><a:camera prst="`...)
		buf = appendXMLEscaped(buf, cam)
		if isFiniteFloat(sc3.FOV) && sc3.FOV > 0 {
			buf = append(buf, `" fov="`...)
			buf = strconv.AppendInt(buf, scaleFloatToInt64Sat(sc3.FOV, 60000.0), 10)
		}
		if isFiniteFloat(sc3.Zoom) && sc3.Zoom > 0 {
			buf = append(buf, `" zoom="`...)
			buf = strconv.AppendInt(buf, scaleFloatToInt64Sat(sc3.Zoom, 100000.0), 10)
		}
		latFinite := isFiniteFloat(sc3.Lat)
		lonFinite := isFiniteFloat(sc3.Lon)
		revFinite := isFiniteFloat(sc3.Rev)
		if (latFinite && sc3.Lat != 0) || (lonFinite && sc3.Lon != 0) || (revFinite && sc3.Rev != 0) {
			latVal := int64(0)
			if latFinite {
				latVal = scaleFloatToInt64Sat(mod360(sc3.Lat), 60000.0)
			}
			lonVal := int64(0)
			if lonFinite {
				lonVal = scaleFloatToInt64Sat(mod360(sc3.Lon), 60000.0)
			}
			revVal := int64(0)
			if revFinite {
				revVal = scaleFloatToInt64Sat(mod360(sc3.Rev), 60000.0)
			}
			buf = append(buf, `"><a:rot lat="`...)
			buf = strconv.AppendInt(buf, latVal, 10)
			buf = append(buf, `" lon="`...)
			buf = strconv.AppendInt(buf, lonVal, 10)
			buf = append(buf, `" rev="`...)
			buf = strconv.AppendInt(buf, revVal, 10)
			buf = append(buf, `"/></a:camera>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `<a:lightRig rig="`...)
		buf = appendXMLEscaped(buf, rig)
		buf = append(buf, `" dir="`...)
		buf = appendXMLEscaped(buf, dir)
		lLatFinite := isFiniteFloat(sc3.LightLat)
		lLonFinite := isFiniteFloat(sc3.LightLon)
		lRevFinite := isFiniteFloat(sc3.LightRev)
		if (lLatFinite && sc3.LightLat != 0) || (lLonFinite && sc3.LightLon != 0) || (lRevFinite && sc3.LightRev != 0) {
			lLat := int64(0)
			if lLatFinite {
				lLat = scaleFloatToInt64Sat(mod360(sc3.LightLat), 60000.0)
			}
			lLon := int64(0)
			if lLonFinite {
				lLon = scaleFloatToInt64Sat(mod360(sc3.LightLon), 60000.0)
			}
			lRev := int64(0)
			if lRevFinite {
				lRev = scaleFloatToInt64Sat(mod360(sc3.LightRev), 60000.0)
			}
			buf = append(buf, `"><a:rot lat="`...)
			buf = strconv.AppendInt(buf, lLat, 10)
			buf = append(buf, `" lon="`...)
			buf = strconv.AppendInt(buf, lLon, 10)
			buf = append(buf, `" rev="`...)
			buf = strconv.AppendInt(buf, lRev, 10)
			buf = append(buf, `"/></a:lightRig>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		if sc3.Backdrop != nil {
			buf = append(buf, `<a:backdrop><a:anchor x="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Anchor[0]), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Anchor[1]), 10)
			buf = append(buf, `" z="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Anchor[2]), 10)
			buf = append(buf, `"/><a:norm dx="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Normal[0]), 10)
			buf = append(buf, `" dy="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Normal[1]), 10)
			buf = append(buf, `" dz="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Normal[2]), 10)
			buf = append(buf, `"/><a:up dx="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Up[0]), 10)
			buf = append(buf, `" dy="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Up[1]), 10)
			buf = append(buf, `" dz="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sc3.Backdrop.Up[2]), 10)
			buf = append(buf, `"/></a:backdrop>`...)
		}
		buf = append(buf, `</a:scene3d>`...)
	}
	if sp3 != nil {
		hasTop := sp3.BevelTopPreset != "" || (isFiniteFloat(sp3.BevelTopWidth) && sp3.BevelTopWidth > 0) || (isFiniteFloat(sp3.BevelTopHeight) && sp3.BevelTopHeight > 0)
		hasBot := sp3.BevelBottomPreset != "" || (isFiniteFloat(sp3.BevelBottomWidth) && sp3.BevelBottomWidth > 0) || (isFiniteFloat(sp3.BevelBottomHeight) && sp3.BevelBottomHeight > 0)
		hasExtClr := sp3.ExtrusionColor != nil
		hasCntClr := sp3.ContourColor != nil
		buf = append(buf, `<a:sp3d`...)
		if isFiniteFloat(sp3.Z) && sp3.Z != 0 {
			buf = append(buf, ` z="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sp3.Z), 10)
			buf = append(buf, `"`...)
		}
		if isFiniteFloat(sp3.ExtrusionHeight) && sp3.ExtrusionHeight > 0 {
			buf = append(buf, ` extrusionH="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sp3.ExtrusionHeight), 10)
			buf = append(buf, `"`...)
		}
		if isFiniteFloat(sp3.ContourWidth) && sp3.ContourWidth > 0 {
			buf = append(buf, ` contourW="`...)
			buf = strconv.AppendInt(buf, ptToEMU(sp3.ContourWidth), 10)
			buf = append(buf, `"`...)
		}
		if mat := strings.TrimSpace(sp3.Material); mat != "" {
			buf = append(buf, ` prstMaterial="`...)
			buf = appendXMLEscaped(buf, mat)
			buf = append(buf, `"`...)
		}
		if !hasTop && !hasBot && !hasExtClr && !hasCntClr {
			return append(buf, `/>`...)
		}
		buf = append(buf, `>`...)
		if hasTop {
			buf = append(buf, `<a:bevelT`...)
			if isFiniteFloat(sp3.BevelTopWidth) && sp3.BevelTopWidth > 0 {
				buf = append(buf, ` w="`...)
				buf = strconv.AppendInt(buf, ptToEMU(sp3.BevelTopWidth), 10)
				buf = append(buf, `"`...)
			}
			if isFiniteFloat(sp3.BevelTopHeight) && sp3.BevelTopHeight > 0 {
				buf = append(buf, ` h="`...)
				buf = strconv.AppendInt(buf, ptToEMU(sp3.BevelTopHeight), 10)
				buf = append(buf, `"`...)
			}
			if pr := strings.TrimSpace(sp3.BevelTopPreset); pr != "" {
				buf = append(buf, ` prst="`...)
				buf = appendXMLEscaped(buf, pr)
				buf = append(buf, `"`...)
			}
			buf = append(buf, `/>`...)
		}
		if hasBot {
			buf = append(buf, `<a:bevelB`...)
			if isFiniteFloat(sp3.BevelBottomWidth) && sp3.BevelBottomWidth > 0 {
				buf = append(buf, ` w="`...)
				buf = strconv.AppendInt(buf, ptToEMU(sp3.BevelBottomWidth), 10)
				buf = append(buf, `"`...)
			}
			if isFiniteFloat(sp3.BevelBottomHeight) && sp3.BevelBottomHeight > 0 {
				buf = append(buf, ` h="`...)
				buf = strconv.AppendInt(buf, ptToEMU(sp3.BevelBottomHeight), 10)
				buf = append(buf, `"`...)
			}
			if pr := strings.TrimSpace(sp3.BevelBottomPreset); pr != "" {
				buf = append(buf, ` prst="`...)
				buf = appendXMLEscaped(buf, pr)
				buf = append(buf, `"`...)
			}
			buf = append(buf, `/>`...)
		}
		if hasExtClr {
			buf = append(buf, `<a:extrusionClr>`...)
			buf = pptxAppendColorXML(buf, *sp3.ExtrusionColor)
			buf = append(buf, `</a:extrusionClr>`...)
		}
		if hasCntClr {
			buf = append(buf, `<a:contourClr>`...)
			buf = pptxAppendColorXML(buf, *sp3.ContourColor)
			buf = append(buf, `</a:contourClr>`...)
		}
		buf = append(buf, `</a:sp3d>`...)
	}
	return buf
}

// appendSVGBlipExtXML 向DrawingML图像节点追加符合MS-ODRAWXML规范的asvg:svgBlip扩展XML片段
// 入参: dst 目标字节切片, svgRelID SVG部件关系标识
// 返回: []byte 追加后的字节切片
func appendSVGBlipExtXML(dst []byte, svgRelID string) []byte {
	if svgRelID == "" {
		return dst
	}
	dst = append(dst, `<a:extLst><a:ext uri="`+dmlSVGBlipExtURI+`"><asvg:svgBlip xmlns:asvg="`+dmlNSSVGBlip+`" r:embed="`...)
	dst = appendXMLEscaped(dst, svgRelID)
	dst = append(dst, `"/></a:ext></a:extLst>`...)
	return dst
}

// dmlHas3D 判断图形或文本是否启用了可见的三维挤出、倒角或轮廓效果
// 入参: sp3 三维形状配置
// 返回: bool 是否包含可见三维几何效果
func dmlHas3D(sp3 dmlShape3D) bool {
	if !sp3.Has {
		return false
	}
	return sp3.ExtrusionHeight > 0.1 || sp3.ContourWidth > 0.1 || (sp3.BevelT.Has && (sp3.BevelT.W > 0.1 || sp3.BevelT.H > 0.1)) || (sp3.BevelB.Has && (sp3.BevelB.W > 0.1 || sp3.BevelB.H > 0.1))
}

// dmlHas3DSceneOrShape 判断图形、图片或文本是否启用了三维场景旋转或三维形状效果
// 入参: s3d 三维场景配置, sh3d 三维形状配置
// 返回: bool 是否需要执行三维投影或三维立体合成
func dmlHas3DSceneOrShape(s3d dmlScene3D, sh3d dmlShape3D) bool {
	return dmlHas3D(sh3d) || dmlScene3DHasProj(s3d)
}

// dmlResolveGroupFill 在子图形使用grpFill时递归解析来自父组的有效填充样式
// 入参: fill 子图形自身填充样式, grpFill 父组合图形填充样式
// 返回: dmlFill 解析后的有效填充样式
func dmlResolveGroupFill(fill, grpFill dmlFill) dmlFill {
	if fill.Kind == dmlFillGroup {
		if grpFill.Kind != dmlFillInherit && grpFill.Kind != dmlFillNone && grpFill.Kind != dmlFillGroup {
			return grpFill
		}
		return dmlFill{Kind: dmlFillNone}
	}
	return fill
}

// dmlResolve3DExtrusionOffset 根据三维相机预设与经纬旋角将挤出深度映射为二维投影偏移向量
// 入参: scene3d 三维相机配置, depth 挤出深度pt
// 返回: gfxgo.Point 二维挤出投影偏移向量pt
func dmlResolve3DExtrusionOffset(scene3d dmlScene3D, depth float64) gfxgo.Point {
	if depth <= 0 {
		return gfxgo.Point{}
	}
	dx, dy := 0.38, 0.38
	if scene3d.HasRot {
		lonRad := scene3d.Lon * math.Pi / 180.0
		latRad := scene3d.Lat * math.Pi / 180.0
		rx := -math.Sin(lonRad) * math.Cos(latRad)
		ry := math.Sin(latRad)
		if math.Hypot(rx, ry) >= 0.05 {
			dx, dy = rx, ry
		}
		if scene3d.Rev != 0 {
			revRad := scene3d.Rev * math.Pi / 180.0
			cs, sn := math.Cos(revRad), math.Sin(revRad)
			dx, dy = dx*cs-dy*sn, dx*sn+dy*cs
		}
	} else if scene3d.Camera != "" {
		low := strings.ToLower(scene3d.Camera)
		switch {
		case strings.Contains(low, "topleft"):
			dx, dy = -0.5, -0.5
		case strings.Contains(low, "topright"):
			dx, dy = 0.5, -0.5
		case strings.Contains(low, "bottomleft"):
			dx, dy = -0.5, 0.5
		case strings.Contains(low, "bottomright"):
			dx, dy = 0.5, 0.5
		case strings.Contains(low, "left"):
			dx, dy = -0.52, 0.32
		case strings.Contains(low, "right"):
			dx, dy = 0.52, 0.32
		case strings.Contains(low, "above") || strings.Contains(low, "topup") || strings.HasSuffix(low, "top"):
			dx, dy = 0.32, 0.50
		case strings.Contains(low, "below") || strings.Contains(low, "topdown") || strings.HasSuffix(low, "bottom"):
			dx, dy = 0.32, -0.46
		}
	}
	scale := 0.65
	return gfxgo.Pt(dx*depth*scale, dy*depth*scale)
}

// dmlResolve3DLightDir 根据三维光照方向标识返回归一化平面受光方向向量
// 入参: dir 光照方向标识(tl/t/tr/l/r/bl/b/br)
// 返回: gfxgo.Point 归一化光照来向单位向量
func dmlResolve3DLightDir(dir string) gfxgo.Point {
	switch strings.ToLower(dir) {
	case "t":
		return gfxgo.Pt(0, -1)
	case "tr":
		return gfxgo.Pt(math.Sqrt2*0.5, -math.Sqrt2*0.5)
	case "l":
		return gfxgo.Pt(-1, 0)
	case "r":
		return gfxgo.Pt(1, 0)
	case "bl":
		return gfxgo.Pt(-math.Sqrt2*0.5, math.Sqrt2*0.5)
	case "b":
		return gfxgo.Pt(0, 1)
	case "br":
		return gfxgo.Pt(math.Sqrt2*0.5, math.Sqrt2*0.5)
	default:
		return gfxgo.Pt(-math.Sqrt2*0.5, -math.Sqrt2*0.5)
	}
}

// dmlExtractPaintBaseColor 从ScenePaint中提取用于三维挤出与倒角派生的代表颜色
// 入参: p 场景填充画刷
// 返回: gfxgo.Color 代表色值
func dmlExtractPaintBaseColor(p ScenePaint) gfxgo.Color {
	switch p.Kind {
	case ScenePaintSolid, ScenePaintPattern:
		if p.Color.A > 0 {
			return p.Color
		}
	case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient, ScenePaintSweep:
		if p.Extra != nil && len(p.Extra.Stops) > 0 {
			return p.Extra.Stops[0].Color
		}
	}
	return gfxgo.Color{R: 0.45, G: 0.55, B: 0.72, A: 1}
}

// dmlResolve3DRotAngles 从三维相机旋转角或全部ECMA-376标准预设名推导经纬旋角（单位度）及是否存在三维倾斜
// 入参: scene3d 三维相机配置
// 返回: lat 俯仰角(度), lon 偏航角(度), rev 滚转角(度), hasTilt 是否存在可见三维倾斜
func dmlResolve3DRotAngles(scene3d dmlScene3D) (float64, float64, float64, bool) {
	if scene3d.HasRot {
		normDeg := func(a float64) float64 {
			r := math.Mod(a, 360.0)
			if r < 0 {
				r += 360.0
			}
			if r > 180.0 {
				r -= 360.0
			}
			return r
		}
		lat := normDeg(scene3d.Lat)
		lon := normDeg(scene3d.Lon)
		rev := normDeg(scene3d.Rev)
		return lat, lon, rev, math.Abs(lat) > 0.1 || math.Abs(lon) > 0.1 || math.Abs(rev) > 0.1
	}
	low := strings.ToLower(strings.TrimSpace(scene3d.Camera))
	switch low {
	case "", "orthographicfront", "legacyobliquefront", "legacyperspectivefront":
		return 0, 0, 0, false
	case "isometrictopup":
		return 35.264, 45.0, 0, true
	case "isometrictopdown":
		return 35.264, -45.0, 0, true
	case "isometricbottomup":
		return -35.264, 45.0, 0, true
	case "isometricbottomdown":
		return -35.264, -45.0, 0, true
	case "isometricleftup":
		return -24.0, -35.0, 0, true
	case "isometricleftdown":
		return 24.0, -35.0, 0, true
	case "isometricrightup":
		return -24.0, 35.0, 0, true
	case "isometricrightdown":
		return 24.0, 35.0, 0, true
	case "isometricoffaxis1left":
		return 18.0, -30.0, 0, true
	case "isometricoffaxis1right":
		return 18.0, 30.0, 0, true
	case "isometricoffaxis1top":
		return 38.0, 22.0, 0, true
	case "isometricoffaxis2left":
		return -18.0, -30.0, 0, true
	case "isometricoffaxis2right":
		return -18.0, 30.0, 0, true
	case "isometricoffaxis2top":
		return 38.0, -22.0, 0, true
	case "isometricoffaxis3left":
		return 26.0, -42.0, 0, true
	case "isometricoffaxis3right":
		return 26.0, 42.0, 0, true
	case "isometricoffaxis3bottom":
		return -38.0, 22.0, 0, true
	case "isometricoffaxis4left":
		return -26.0, -42.0, 0, true
	case "isometricoffaxis4right":
		return -26.0, 42.0, 0, true
	case "isometricoffaxis4bottom":
		return -38.0, -22.0, 0, true
	case "obliquetopleft", "legacyobliquetopleft",
		"obliquetop", "legacyobliquetop",
		"obliquetopright", "legacyobliquetopright",
		"obliqueleft", "legacyobliqueleft",
		"obliqueright", "legacyobliqueright",
		"obliquebottomleft", "legacyobliquebottomleft",
		"obliquebottom", "legacyobliquebottom",
		"obliquebottomright", "legacyobliquebottomright":
		return 0, 0, 0, false
	case "perspectivefront":
		return 10.0, 12.0, 0, true
	case "perspectiveleft", "legacyperspectiveleft":
		return 6.0, -26.0, 0, true
	case "perspectiveright", "legacyperspectiveright":
		return 6.0, 26.0, 0, true
	case "perspectiveabove", "legacyperspectivetop":
		return 24.0, 0, 0, true
	case "perspectivebelow", "legacyperspectivebottom":
		return -24.0, 0, 0, true
	case "perspectiveaboveleftfacing", "legacyperspectivetopleft":
		return 22.0, -24.0, 0, true
	case "perspectiveaboverightfacing", "legacyperspectivetopright":
		return 22.0, 24.0, 0, true
	case "perspectivecontrastingleftfacing":
		return 14.0, -34.0, 0, true
	case "perspectivecontrastingrightfacing":
		return 14.0, 34.0, 0, true
	case "perspectiveheroicleftfacing", "legacyperspectivebottomleft":
		return -20.0, -28.0, 0, true
	case "perspectiveheroicrightfacing", "legacyperspectivebottomright":
		return -20.0, 28.0, 0, true
	case "perspectiveheroicextremeleftfacing":
		return -28.0, -40.0, 0, true
	case "perspectiveheroicextremerightfacing":
		return -28.0, 40.0, 0, true
	case "perspectiverelaxed":
		return 30.0, 0, 0, true
	case "perspectiverelaxedmoderately":
		return 18.0, 0, 0, true
	default:
		switch {
		case strings.Contains(low, "isometric"):
			return 28.0, 32.0, 0, true
		case strings.Contains(low, "perspective"):
			return 12.0, 14.0, 0, true
		case strings.Contains(low, "oblique"):
			return 0, 0, 0, false
		default:
			return 0, 0, 0, false
		}
	}
}

// dmlResolve3DObliqueSkew 解析斜投影相机沿Z轴的二维斜切因子
// 入参: camera 三维相机预设名
// 返回: float64 X斜切因子, float64 Y斜切因子
func dmlResolve3DObliqueSkew(camera string) (float64, float64) {
	low := strings.ToLower(strings.TrimSpace(camera))
	if !strings.Contains(low, "oblique") || low == "legacyobliquefront" {
		return 0, 0
	}
	sx, sy := 0.0, 0.0
	if strings.Contains(low, "left") {
		sx = 0.35
	} else if strings.Contains(low, "right") {
		sx = -0.35
	}
	if strings.Contains(low, "top") {
		sy = 0.35
	} else if strings.Contains(low, "bottom") {
		sy = -0.35
	}
	return sx, sy
}

// dmlResolveCamera3D 综合scene3d相机预设、欧拉角、视场角fov、斜投影、缩放与backdrop构建统一三维投影相机
// 入参: scene3d 三维相机配置, refBounds 参考二维包围盒
// 返回: dmlCamera3D 统一三维相机参数
func dmlResolveCamera3D(scene3d dmlScene3D, refBounds gfxgo.Rect) dmlCamera3D {
	latDeg, lonDeg, revDeg, hasTilt := dmlResolve3DRotAngles(scene3d)
	bdOffX, bdOffY, bdOffZ, bdLat, bdLon := dmlResolve3DBackdropAdjust(scene3d.Backdrop)
	rot := dmlBuild3DRotMatrix(latDeg+bdLat, lonDeg+bdLon, revDeg)
	lowCam := strings.ToLower(strings.TrimSpace(scene3d.Camera))
	isPersp := strings.Contains(lowCam, "perspective") || scene3d.FOV > 0
	maxDim := math.Max(refBounds.Width(), refBounds.Height())
	focalLen := dmlResolve3DFocalLen(scene3d, maxDim)
	zoom := dmlResolve3DZoom(scene3d)
	obX, obY := dmlResolve3DObliqueSkew(scene3d.Camera)
	if scene3d.HasRot && hasTilt {
		obX, obY = 0, 0
	}
	return dmlCamera3D{
		rot:      rot,
		isPersp:  isPersp,
		focalLen: focalLen,
		zoom:     zoom,
		obliqueX: obX,
		obliqueY: obY,
		bdOffX:   bdOffX,
		bdOffY:   bdOffY,
		bdOffZ:   bdOffZ,
		hasProj:  dmlScene3DHasProj(scene3d),
	}
}

// dmlProject3DPointCam 使用统一三维相机矩阵（正交/斜投影/透视fov与zoom/backdrop）将三维点投影至二维平面
// 入参: pt 局部平面坐标, z 深度坐标(前表面0，背面为负), center 旋转中心, cam 统一三维相机参数
// 返回: gfxgo.Point 投影后的二维点坐标, float64 视图空间Z深度值
func dmlProject3DPointCam(pt gfxgo.Point, z float64, center gfxgo.Point, cam dmlCamera3D) (gfxgo.Point, float64) {
	ux := pt.X - center.X
	uy := pt.Y - center.Y
	effZ := z + cam.bdOffZ*0.15
	rz := cam.rot[6]*ux + cam.rot[7]*uy + cam.rot[8]*effZ
	rx := cam.rot[0]*ux + cam.rot[1]*uy + cam.rot[2]*effZ + cam.obliqueX*rz
	ry := cam.rot[3]*ux + cam.rot[4]*uy + cam.rot[5]*effZ + cam.obliqueY*rz
	s := 1.0
	if cam.isPersp && cam.focalLen > 1.0 {
		denom := cam.focalLen - rz
		if denom < cam.focalLen*0.25 {
			denom = cam.focalLen * 0.25
		}
		s = cam.focalLen / denom
	}
	if cam.zoom > 0 && math.Abs(cam.zoom-1.0) > 1e-6 {
		s *= cam.zoom
	}
	return gfxgo.Pt(center.X+rx*s+cam.bdOffX*0.1, center.Y+ry*s+cam.bdOffY*0.1), rz
}

// dmlBuild3DRotMatrix 按ECMA-376 lat/lon/rev欧拉角构建3x3行主序三维旋转矩阵
// 入参: latDeg X轴俯仰角(度), lonDeg Y轴偏航角(度), revDeg Z轴滚转角(度)
// 返回: [9]float64 3x3行主序旋转矩阵
func dmlBuild3DRotMatrix(latDeg, lonDeg, revDeg float64) [9]float64 {
	lx := latDeg * math.Pi / 180.0
	ly := lonDeg * math.Pi / 180.0
	lz := revDeg * math.Pi / 180.0
	cx, sx := math.Cos(lx), math.Sin(lx)
	cy, sy := math.Cos(ly), math.Sin(ly)
	cz, sz := math.Cos(lz), math.Sin(lz)
	m00 := cy
	m01 := 0.0
	m02 := sy
	m10 := sx * sy
	m11 := cx
	m12 := -sx * cy
	m20 := -cx * sy
	m21 := sx
	m22 := cx * cy
	return [9]float64{
		cz*m00 - sz*m10, cz*m01 - sz*m11, cz*m02 - sz*m12,
		sz*m00 + cz*m10, sz*m01 + cz*m11, sz*m02 + cz*m12,
		m20, m21, m22,
	}
}

// dmlResolve3DFocalLen 根据三维相机视场角fov与参考尺寸求解透视投影视距
// 入参: scene3d 三维相机配置, maxDim 目标图形最大边长pt
// 返回: float64 透视相机视距pt
func dmlResolve3DFocalLen(scene3d dmlScene3D, maxDim float64) float64 {
	if scene3d.FOV > 0 {
		fovDeg := math.Max(5.0, math.Min(170.0, scene3d.FOV))
		halfTan := math.Tan(fovDeg * 0.5 * math.Pi / 180.0)
		if halfTan > 1e-4 {
			return math.Max(maxDim/(2.0*halfTan), 60.0)
		}
	}
	return math.Max(maxDim*2.4, 240.0)
}

// dmlResolve3DZoom 返回三维相机缩放倍率（未配置时返回1）
// 入参: scene3d 三维相机配置
// 返回: float64 相机缩放倍率
func dmlResolve3DZoom(scene3d dmlScene3D) float64 {
	if scene3d.Zoom > 0 {
		return scene3d.Zoom
	}
	return 1.0
}

// dmlNormalize3DVec 归一化三维向量并在零长退化时返回默认朝前单位向量
// 入参: x X分量, y Y分量, z Z分量
// 返回: [3]float64 单位三维向量
func dmlNormalize3DVec(x, y, z float64) [3]float64 {
	l := math.Sqrt(x*x + y*y + z*z)
	if l <= 1e-9 {
		return [3]float64{0, 0, 1}
	}
	return [3]float64{x / l, y / l, z / l}
}

// dmlResolve3DBackdropAdjust 解析<a:backdrop>三维基准面锚点偏移与法向旋转叠加增量
// 入参: bd 三维基准面配置
// 返回: offX X偏移, offY Y偏移, offZ Z偏移, addLat 附加俯仰角(度), addLon 附加偏航角(度)
func dmlResolve3DBackdropAdjust(bd dmlBackdrop3D) (offX, offY, offZ, addLat, addLon float64) {
	if !bd.Has {
		return 0, 0, 0, 0, 0
	}
	offX, offY, offZ = bd.Anchor[0], bd.Anchor[1], bd.Anchor[2]
	nLen := math.Sqrt(bd.Normal[0]*bd.Normal[0] + bd.Normal[1]*bd.Normal[1] + bd.Normal[2]*bd.Normal[2])
	if nLen > 1e-6 {
		nx, ny, nz := bd.Normal[0]/nLen, bd.Normal[1]/nLen, bd.Normal[2]/nLen
		addLon = math.Atan2(nx, math.Max(math.Abs(nz), 1e-3)) * 180.0 / math.Pi * 0.35
		addLat = math.Atan2(-ny, math.Max(math.Hypot(nx, nz), 1e-3)) * 180.0 / math.Pi * 0.35
	}
	return offX, offY, offZ, addLat, addLon
}

// dmlResolve3DLightRig 根据lightRig预设、光照方位与可选<a:lightRig><a:rot>构造多光源3D光照组与环境光系数
// 入参: rig 光照组预设名, dir 光照方位代码, hasRot 是否声明了lightRig旋转角, lat 俯仰角(度), lon 偏航角(度), rev 滚转角(度)
// 返回: float64 环境光系数, []dmlLightSource3D 定向多光源切片
func dmlResolve3DLightRig(rig, dir string, hasRot bool, lat, lon, rev float64) (float64, []dmlLightSource3D) {
	base2D := dmlResolve3DLightDir(dir)
	keyDir := dmlNormalize3DVec(base2D.X, base2D.Y, 0.72)
	fillDir := dmlNormalize3DVec(-base2D.X*0.75+0.25, -base2D.Y*0.45+0.2, 0.55)
	rimDir := dmlNormalize3DVec(-base2D.X*0.35, base2D.Y*0.65-0.4, -0.45)
	ambient := 0.28
	lights := []dmlLightSource3D{
		{dir: keyDir, color: [3]float64{1.0, 1.0, 1.0}, intensity: 0.85},
		{dir: fillDir, color: [3]float64{0.92, 0.95, 1.0}, intensity: 0.38},
		{dir: rimDir, color: [3]float64{0.96, 0.98, 1.0}, intensity: 0.24},
	}
	switch strings.ToLower(strings.TrimSpace(rig)) {
	case "twopt":
		ambient = 0.26
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 1.0, 1.0}, intensity: 0.92},
			{dir: fillDir, color: [3]float64{0.95, 0.95, 0.98}, intensity: 0.34},
		}
	case "harsh", "contrasting", "legacyharsh1", "legacyharsh2", "legacyharsh3", "legacyharsh4":
		ambient = 0.16
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 1.0, 1.0}, intensity: 1.18},
			{dir: fillDir, color: [3]float64{0.85, 0.88, 0.94}, intensity: 0.22},
		}
	case "brightroom", "flood", "glow":
		ambient = 0.44
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 1.0, 1.0}, intensity: 0.72},
			{dir: fillDir, color: [3]float64{1.0, 0.99, 0.97}, intensity: 0.46},
			{dir: dmlNormalize3DVec(0, 0, 1), color: [3]float64{1.0, 1.0, 1.0}, intensity: 0.32},
		}
	case "soft", "flat", "legacyflat1", "legacyflat2", "legacyflat3", "legacyflat4":
		ambient = 0.48
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 1.0, 1.0}, intensity: 0.56},
			{dir: fillDir, color: [3]float64{0.96, 0.96, 0.98}, intensity: 0.34},
		}
	case "chilly", "freezing":
		ambient = 0.30
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{0.84, 0.94, 1.0}, intensity: 0.95},
			{dir: fillDir, color: [3]float64{0.76, 0.88, 1.0}, intensity: 0.42},
			{dir: rimDir, color: [3]float64{0.90, 0.96, 1.0}, intensity: 0.28},
		}
	case "morning", "sunrise":
		ambient = 0.32
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 0.92, 0.82}, intensity: 0.92},
			{dir: fillDir, color: [3]float64{0.92, 0.94, 1.0}, intensity: 0.36},
		}
	case "sunset":
		ambient = 0.28
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 0.78, 0.64}, intensity: 0.96},
			{dir: fillDir, color: [3]float64{0.82, 0.84, 0.98}, intensity: 0.34},
		}
	case "balanced", "legacynormal1", "legacynormal2", "legacynormal3", "legacynormal4":
		ambient = 0.34
		lights = []dmlLightSource3D{
			{dir: keyDir, color: [3]float64{1.0, 1.0, 1.0}, intensity: 0.80},
			{dir: fillDir, color: [3]float64{0.96, 0.97, 1.0}, intensity: 0.44},
			{dir: rimDir, color: [3]float64{0.95, 0.96, 1.0}, intensity: 0.22},
		}
	}
	if hasRot && (math.Abs(lat) > 1e-3 || math.Abs(lon) > 1e-3 || math.Abs(rev) > 1e-3) {
		lRot := dmlBuild3DRotMatrix(lat, lon, rev)
		for i := range lights {
			d := lights[i].dir
			rx := lRot[0]*d[0] + lRot[1]*d[1] + lRot[2]*d[2]
			ry := lRot[3]*d[0] + lRot[4]*d[1] + lRot[5]*d[2]
			rz := lRot[6]*d[0] + lRot[7]*d[1] + lRot[8]*d[2]
			lights[i].dir = dmlNormalize3DVec(rx, ry, rz)
		}
	}
	return ambient, lights
}

// dmlShade3DBlinnPhong 使用多光源Blinn-Phong光照模型按表面法向、视线方向与材质环境光/漫反射/高光指数参数连续着色
// 入参: base 基准材质色, normal 归一化三维表面法向, viewDir 归一化视线方向, ambient 环境光系数, lights 多光源列表, material 材质预设名
// 返回: gfxgo.Color 连续光照着色后的颜色
func dmlShade3DBlinnPhong(base gfxgo.Color, normal, viewDir [3]float64, ambient float64, lights []dmlLightSource3D, material string) gfxgo.Color {
	ambMul, kd, ks, shininess, metallic := 1.0, 0.82, 0.24, 24.0, 0.0
	tintR, tintG, tintB := 1.0, 1.0, 1.0
	edgeMode := 0
	switch strings.ToLower(strings.TrimSpace(material)) {
	case "metal", "legacymetal":
		ambMul, kd, ks, shininess, metallic = 0.72, 0.52, 0.82, 48.0, 0.80
	case "softmetal":
		ambMul, kd, ks, shininess, metallic = 0.84, 0.66, 0.58, 22.0, 0.55
	case "plastic", "legacyplastic":
		ambMul, kd, ks, shininess, metallic = 0.96, 0.84, 0.46, 38.0, 0.04
	case "matte", "legacymatte":
		ambMul, kd, ks, shininess, metallic = 1.0, 0.92, 0.04, 6.0, 0.0
	case "warmmatte":
		ambMul, kd, ks, shininess, metallic = 1.08, 0.92, 0.05, 8.0, 0.0
		tintR, tintG, tintB = 1.05, 1.01, 0.94
	case "powder":
		ambMul, kd, ks, shininess, metallic = 1.14, 0.88, 0.08, 10.0, 0.0
	case "translucentpowder":
		ambMul, kd, ks, shininess, metallic = 1.24, 0.70, 0.28, 14.0, 0.0
		edgeMode = 2
	case "clear":
		ambMul, kd, ks, shininess, metallic = 0.85, 0.55, 0.75, 72.0, 0.0
	case "dkedge", "darkedge":
		ambMul, kd, ks, shininess, metallic = 0.88, 0.78, 0.20, 18.0, 0.0
		edgeMode = 1
	case "softedge":
		ambMul, kd, ks, shininess, metallic = 1.08, 0.88, 0.14, 10.0, 0.0
		edgeMode = 2
	case "flat":
		return base
	}
	br, bg, bb := clamp01(float64(base.R)*tintR), clamp01(float64(base.G)*tintG), clamp01(float64(base.B)*tintB)
	effAmb := ambient * ambMul
	outR := br * effAmb
	outG := bg * effAmb
	outB := bb * effAmb
	specR := (1.0 - metallic) + metallic*br
	specG := (1.0 - metallic) + metallic*bg
	specB := (1.0 - metallic) + metallic*bb
	for _, l := range lights {
		ndotl := normal[0]*l.dir[0] + normal[1]*l.dir[1] + normal[2]*l.dir[2]
		if ndotl <= 0 {
			continue
		}
		diff := kd * ndotl * l.intensity
		outR += br * l.color[0] * diff
		outG += bg * l.color[1] * diff
		outB += bb * l.color[2] * diff
		if ks > 1e-4 {
			h := dmlNormalize3DVec(l.dir[0]+viewDir[0], l.dir[1]+viewDir[1], l.dir[2]+viewDir[2])
			ndoth := normal[0]*h[0] + normal[1]*h[1] + normal[2]*h[2]
			if ndoth > 0 {
				spec := ks * math.Pow(ndoth, shininess) * l.intensity
				outR += specR * l.color[0] * spec
				outG += specG * l.color[1] * spec
				outB += specB * l.color[2] * spec
			}
		}
	}
	if edgeMode == 1 {
		ndotv := math.Abs(normal[0]*viewDir[0] + normal[1]*viewDir[1] + normal[2]*viewDir[2])
		rim := 0.42 + 0.58*ndotv
		outR *= rim
		outG *= rim
		outB *= rim
	} else if edgeMode == 2 {
		ndotv := math.Abs(normal[0]*viewDir[0] + normal[1]*viewDir[1] + normal[2]*viewDir[2])
		lift := 0.16 * (1.0 - ndotv)
		outR += (1.0 - outR) * lift
		outG += (1.0 - outG) * lift
		outB += (1.0 - outB) * lift
	}
	return gfxgo.Color{
		R: float32(clamp01(outR)),
		G: float32(clamp01(outG)),
		B: float32(clamp01(outB)),
		A: base.A,
	}
}

// dmlBevelProfile 为ECMA-376全部12种bevelT/bevelB倒角预设返回归一化截面高度与法向坡度曲线
// 入参: preset 倒角预设名(circle/relaxedInset/cross/coolSlant/angle/softRound/convex/slope/divot/riblet/hardEdge/artDeco), t 沿倒角宽度的归一化位置[0,1]
// 返回: float64 归一化隆起高度, float64 截面法向斜率(正值朝外隆起，负值朝内凹陷), gfxgo.LineJoin 倒角转角样式
func dmlBevelProfile(preset string, t float64) (float64, float64, gfxgo.LineJoin) {
	u := clamp01(t)
	switch strings.ToLower(strings.TrimSpace(preset)) {
	case "angle":
		return u, 1.0, gfxgo.JoinBevel
	case "slope":
		return 0.78*u + 0.22*u*u, 0.52, gfxgo.JoinBevel
	case "coolslant":
		if u < 0.35 {
			return u * 1.4, 1.45, gfxgo.JoinBevel
		}
		return 0.49 + (u-0.35)*0.78, 0.65, gfxgo.JoinBevel
	case "hardedge":
		if u < 0.25 {
			return u * 4.0, 2.2, gfxgo.JoinMiter
		}
		return 1.0, 0.08, gfxgo.JoinMiter
	case "softround":
		ang := u * math.Pi * 0.5
		return math.Pow(math.Sin(ang), 0.72), math.Cos(ang) * 0.68, gfxgo.JoinRound
	case "convex":
		ang := u * math.Pi * 0.5
		return math.Pow(math.Sin(ang), 1.38), math.Cos(ang) * 1.38, gfxgo.JoinRound
	case "relaxedinset":
		ang := u * math.Pi * 0.5
		return 1.0 - math.Cos(ang), math.Sin(ang) * 1.15, gfxgo.JoinRound
	case "divot":
		if u < 0.2 {
			return u * 3.0, 1.8, gfxgo.JoinRound
		}
		if u < 0.6 {
			return 0.6 - (u-0.2)*1.125, -1.125, gfxgo.JoinRound
		}
		return 0.15 + (u-0.6)*2.125, 1.8, gfxgo.JoinRound
	case "riblet":
		wave := 0.5*u + 0.25*math.Sin(u*math.Pi*3.0)
		slope := 0.5 + 1.15*math.Cos(u*math.Pi*3.0)
		return clamp01(wave), slope, gfxgo.JoinRound
	case "cross":
		if u < 0.25 {
			return u * 2.4, 1.5, gfxgo.JoinBevel
		}
		if u < 0.55 {
			return 0.6 - (u-0.25)*0.6, -0.75, gfxgo.JoinBevel
		}
		return 0.42 + (u-0.55)*1.28, 1.15, gfxgo.JoinBevel
	case "artdeco":
		if u < 0.30 {
			return u * 1.8, 1.65, gfxgo.JoinMiter
		}
		if u < 0.45 {
			return 0.54, 0.05, gfxgo.JoinMiter
		}
		if u < 0.72 {
			return 0.54 + (u-0.45)*1.3, 1.35, gfxgo.JoinMiter
		}
		return 0.89 + (u-0.72)*0.39, 0.25, gfxgo.JoinMiter
	default:
		ang := u * math.Pi * 0.5
		return math.Sin(ang), math.Cos(ang) * 1.0, gfxgo.JoinRound
	}
}

// dmlScene3DHasProj 判断三维相机配置是否包含需执行前表面三维投影的有效旋转倾斜、斜切、透视、缩放或基准面配置
// 入参: scene3d 三维相机配置
// 返回: bool 是否启用三维投影
func dmlScene3DHasProj(scene3d dmlScene3D) bool {
	if !scene3d.Has {
		return false
	}
	latDeg, lonDeg, revDeg, hasTilt := dmlResolve3DRotAngles(scene3d)
	if hasTilt && (math.Abs(latDeg) > 0.5 || math.Abs(lonDeg) > 0.5 || math.Abs(revDeg) > 0.5) {
		return true
	}
	if ox, oy := dmlResolve3DObliqueSkew(scene3d.Camera); math.Abs(ox) > 1e-3 || math.Abs(oy) > 1e-3 {
		return true
	}
	if scene3d.FOV > 0 {
		return true
	}
	if scene3d.Backdrop.Has {
		ox, oy, oz, alat, alon := dmlResolve3DBackdropAdjust(scene3d.Backdrop)
		if math.Abs(ox) > 0.1 || math.Abs(oy) > 0.1 || math.Abs(oz) > 0.1 || math.Abs(alat) > 0.5 || math.Abs(alon) > 0.5 {
			return true
		}
	}
	return scene3d.Zoom > 0 && math.Abs(scene3d.Zoom-1.0) > 1e-3
}

// dmlEffectiveBevelDim 计算按图形最小边长比例限幅后的有效倒角宽度与抬升高度
// 入参: bevel 倒角规格, minDim 图形最小边长
// 返回: float64 有效倒角宽度, float64 有效倒角高度, bool 是否构成有效倒角
func dmlEffectiveBevelDim(bevel dmlBevel3D, minDim float64) (float64, float64, bool) {
	if !bevel.Has || (bevel.W <= 0.1 && bevel.H <= 0.1) || minDim <= 1.0 {
		return 0, 0, false
	}
	bw := bevel.W
	bh := bevel.H
	if bw <= 0.1 {
		bw = bh
	}
	if bh <= 0.1 {
		bh = bw
	}
	maxInset := math.Max(minDim*0.38, 1.0)
	if bw > maxInset {
		scale := maxInset / bw
		bw = maxInset
		bh *= scale
	}
	return bw, bh, true
}

// dmlFrontFaceZ 计算含顶面倒角抬升后的主前表面投影Z高度，确保与bevelT内环齐平
// 入参: sp3 三维形状配置, bounds 目标二维轮廓包围盒
// 返回: float64 主前表面Z高度pt
func dmlFrontFaceZ(sp3 dmlShape3D, bounds gfxgo.Rect) float64 {
	minDim := math.Min(bounds.Width(), bounds.Height())
	_, bh, ok := dmlEffectiveBevelDim(sp3.BevelT, minDim)
	if !ok {
		return sp3.Z
	}
	hEnd, _, _ := dmlBevelProfile(sp3.BevelT.Preset, 1.0)
	return sp3.Z + bh*hEnd
}

// dmlBackFaceZ 计算含底面倒角下沉后的背表面投影Z高度，确保与bevelB内环齐平
// 入参: sp3 三维形状配置, bounds 目标二维轮廓包围盒
// 返回: float64 背表面Z高度pt
func dmlBackFaceZ(sp3 dmlShape3D, bounds gfxgo.Rect) float64 {
	depth := math.Max(sp3.ExtrusionHeight, 0)
	zBack := sp3.Z - depth
	minDim := math.Min(bounds.Width(), bounds.Height())
	_, bh, ok := dmlEffectiveBevelDim(sp3.BevelB, minDim)
	if !ok {
		return zBack
	}
	hEnd, _, _ := dmlBevelProfile(sp3.BevelB.Preset, 1.0)
	return zBack - bh*hEnd
}

// dmlProject3DFrontPathWithZ 按指定前表面Z抬升、统一相机矩阵与backdrop基准面将二维主体前表面路径投影到三维视图平面
// 入参: path 原始二维路径, scene3d 三维相机配置, zFront 前表面Z坐标偏移pt, refBounds 共享旋转中心与视距参考包围盒
// 返回: gfxgo.Path 投影后的前表面路径（无三维投影时原样返回）
func dmlProject3DFrontPathWithZ(path gfxgo.Path, scene3d dmlScene3D, zFront float64, refBounds gfxgo.Rect) gfxgo.Path {
	if path.Empty() || !dmlScene3DHasProj(scene3d) {
		return path
	}
	cam := dmlResolveCamera3D(scene3d, refBounds)
	flat := path.Flatten(0.75)
	center := refBounds.Center()
	var pb gfxgo.PathBuilder
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			p, _ := dmlProject3DPointCam(seg.P0, zFront, center, cam)
			pb.MoveTo(p)
		case gfxgo.VerbLine:
			p, _ := dmlProject3DPointCam(seg.P0, zFront, center, cam)
			pb.LineTo(p)
		case gfxgo.VerbClose:
			pb.Close()
		}
	}
	return pb.Build()
}

// dmlProject3DFrontPath 使用与三维挤出完全一致的相机矩阵与透视参数将二维主体前表面路径投影到三维视图平面
// 入参: path 原始二维路径, scene3d 三维相机配置, refBounds 共享旋转中心与视距参考包围盒
// 返回: gfxgo.Path 投影后的前表面路径（无三维旋转时原样返回）
func dmlProject3DFrontPath(path gfxgo.Path, scene3d dmlScene3D, refBounds gfxgo.Rect) gfxgo.Path {
	return dmlProject3DFrontPathWithZ(path, scene3d, 0, refBounds)
}

// dmlProject3DQuadMatrix 计算矩形经三维场景相机与backdrop基准面投影后的2D透视单应变换矩阵
// 入参: bounds 目标矩形, scene3d 三维相机配置, zFront 前表面Z坐标偏移pt
// 返回: gfxgo.Matrix 矩形空间到投影视图平面的单应变换矩阵, bool 是否存在有效非单位三维投影
func dmlProject3DQuadMatrix(bounds gfxgo.Rect, scene3d dmlScene3D, zFront float64) (gfxgo.Matrix, bool) {
	if bounds.Empty() || !dmlScene3DHasProj(scene3d) {
		return gfxgo.Identity(), false
	}
	cam := dmlResolveCamera3D(scene3d, bounds)
	center := bounds.Center()
	src := [4]gfxgo.Point{
		bounds.Min,
		gfxgo.Pt(bounds.Max.X, bounds.Min.Y),
		bounds.Max,
		gfxgo.Pt(bounds.Min.X, bounds.Max.Y),
	}
	var dst [4]gfxgo.Point
	for i := 0; i < 4; i++ {
		dst[i], _ = dmlProject3DPointCam(src[i], zFront, center, cam)
	}
	return gfxgo.QuadToQuad(src, dst)
}

// dmlPointInPoly2D 使用射线奇偶法判断二维点是否位于闭合多边形内部（用于识别镂空路径孔洞）
// 入参: pt 待测二维点, poly 闭合多边形顶点切片
// 返回: bool 点是否在多边形内部
func dmlPointInPoly2D(pt gfxgo.Point, poly []gfxgo.Point) bool {
	inside := false
	n := len(poly)
	if n < 3 {
		return false
	}
	j := n - 1
	for i := 0; i < n; i++ {
		yi, yj := poly[i].Y, poly[j].Y
		if (yi > pt.Y) != (yj > pt.Y) {
			xInt := poly[i].X + (pt.Y-yi)*(poly[j].X-poly[i].X)/(yj-yi)
			if pt.X < xInt {
				inside = !inside
			}
		}
		j = i
	}
	return inside
}

// dmlFlattenPolysWithHoles 将展平后的二维路径分解为带绕向面积与孔洞标记的子多边形切片
// 入参: flat 已展平的矢量路径
// 返回: []dmlSubPoly3D 子多边形切片
func dmlFlattenPolysWithHoles(flat gfxgo.Path) []dmlSubPoly3D {
	var polys []dmlSubPoly3D
	var curPts []gfxgo.Point
	pushPoly := func(closed bool) {
		if len(curPts) < 2 {
			curPts = curPts[:0]
			return
		}
		if closed && len(curPts) > 2 && curPts[0].Dist(curPts[len(curPts)-1]) <= 1e-4 {
			curPts = curPts[:len(curPts)-1]
		}
		if len(curPts) < 2 {
			curPts = curPts[:0]
			return
		}
		cp := make([]gfxgo.Point, len(curPts))
		copy(cp, curPts)
		area2 := 0.0
		n := len(cp)
		for i := 0; i < n; i++ {
			j := (i + 1) % n
			area2 += cp[i].X*cp[j].Y - cp[j].X*cp[i].Y
		}
		polys = append(polys, dmlSubPoly3D{pts: cp, closed: closed, area2: area2})
		curPts = curPts[:0]
	}
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			pushPoly(false)
			curPts = append(curPts, seg.P0)
		case gfxgo.VerbLine:
			if len(curPts) == 0 || curPts[len(curPts)-1].Dist(seg.P0) > 1e-4 {
				curPts = append(curPts, seg.P0)
			}
		case gfxgo.VerbClose:
			pushPoly(true)
		}
	}
	pushPoly(false)
	for i := range polys {
		if !polys[i].closed || len(polys[i].pts) < 3 {
			continue
		}
		testPt := polys[i].pts[0]
		nest := 0
		for j := range polys {
			if i == j || !polys[j].closed || len(polys[j].pts) < 3 {
				continue
			}
			if math.Abs(polys[j].area2) > math.Abs(polys[i].area2) && dmlPointInPoly2D(testPt, polys[j].pts) {
				nest++
			}
		}
		polys[i].isHole = (nest & 1) == 1
	}
	return polys
}

// dmlComputePolyInwardDirs 计算多边形每个顶点的限幅斜接内缩单位方向向量
// 入参: pts 顶点切片, closed 是否闭合, outSign 外法线方向符号
// 返回: []gfxgo.Point 与顶点一一对应的内缩偏移方向向量
func dmlComputePolyInwardDirs(pts []gfxgo.Point, closed bool, outSign float64) []gfxgo.Point {
	n := len(pts)
	dirs := make([]gfxgo.Point, n)
	if n < 2 {
		return dirs
	}
	edgeInNormal := func(a, b gfxgo.Point) (gfxgo.Point, bool) {
		e := b.Sub(a)
		l := math.Hypot(e.X, e.Y)
		if l <= 1e-6 {
			return gfxgo.Point{}, false
		}
		return gfxgo.Pt(-e.Y*outSign/l, e.X*outSign/l), true
	}
	for i := 0; i < n; i++ {
		var nPrev, nNext gfxgo.Point
		hasPrev, hasNext := false, false
		if i > 0 {
			nPrev, hasPrev = edgeInNormal(pts[i-1], pts[i])
		} else if closed {
			nPrev, hasPrev = edgeInNormal(pts[n-1], pts[0])
		}
		if i+1 < n {
			nNext, hasNext = edgeInNormal(pts[i], pts[i+1])
		} else if closed {
			nNext, hasNext = edgeInNormal(pts[n-1], pts[0])
		}
		if hasPrev && hasNext {
			bx, by := nPrev.X+nNext.X, nPrev.Y+nNext.Y
			bl := math.Hypot(bx, by)
			if bl > 1e-5 {
				ux, uy := bx/bl, by/bl
				denom := ux*nNext.X + uy*nNext.Y
				if denom < 0.45 {
					denom = 0.45
				}
				scale := math.Min(1.0/denom, 2.0)
				dirs[i] = gfxgo.Pt(ux*scale, uy*scale)
			} else {
				dirs[i] = nNext
			}
		} else if hasNext {
			dirs[i] = nNext
		} else if hasPrev {
			dirs[i] = nPrev
		}
	}
	return dirs
}

// dmlBuild3DBevelRings 按bevelT/bevelB剖面曲线分层生成多级内缩三维斜角环带网格并逐面执行Blinn-Phong光照与Z深度排序
// 入参: polys 轮廓多边形切片, bevel 倒角规格, isTop 是否顶面倒角, zBase 基准Z坐标, minDim 图形最小边长, baseCol 基准色, center 旋转中心, cam 统一三维相机, use3DProj 是否启用三维相机投影, backOff 无旋转时的背面平移偏移, perspScale 无旋转透视缩放, viewDir 默认视线方向, ambient 环境光系数, lights 多光源列表, material 材质预设名, mat 目标仿射矩阵
// 返回: []SceneElement 深度排序并按色合批后的倒角环带场景元素切片
func dmlBuild3DBevelRings(polys []dmlSubPoly3D, bevel dmlBevel3D, isTop bool, zBase, minDim float64, baseCol gfxgo.Color, center gfxgo.Point, cam dmlCamera3D, use3DProj bool, backOff gfxgo.Point, perspScale float64, viewDir [3]float64, ambient float64, lights []dmlLightSource3D, material string, mat gfxgo.Matrix) []SceneElement {
	bw, bh, ok := dmlEffectiveBevelDim(bevel, minDim)
	if !ok || len(polys) == 0 {
		return nil
	}
	hRatio := math.Max(0.25, math.Min(3.0, bh/math.Max(bw, 0.1)))
	ringCount := 6
	switch strings.ToLower(strings.TrimSpace(bevel.Preset)) {
	case "riblet", "artdeco", "cross":
		ringCount = 8
	case "divot":
		ringCount = 10
	}
	zSign := 1.0
	if !isTop {
		zSign = -1.0
	}
	projectPt := func(pt gfxgo.Point, z float64) (gfxgo.Point, float64) {
		if use3DProj {
			return dmlProject3DPointCam(pt, z, center, cam)
		}
		if isTop {
			return pt, z
		}
		if perspScale == 1.0 {
			return pt.Add(backOff), z
		}
		return gfxgo.Pt(center.X+(pt.X-center.X)*perspScale+backOff.X, center.Y+(pt.Y-center.Y)*perspScale+backOff.Y), z
	}
	type bevelQuad struct {
		pts   [4]gfxgo.Point
		avgZ  float64
		maxZ  float64
		color gfxgo.Color
		key   uint32
	}
	var quads []bevelQuad
	for _, poly := range polys {
		if !poly.closed || len(poly.pts) < 3 {
			continue
		}
		n := len(poly.pts)
		outSign := 1.0
		if poly.area2 < 0 {
			outSign = -1.0
		}
		if poly.isHole {
			outSign = -outSign
		}
		inDirs := dmlComputePolyInwardDirs(poly.pts, true, outSign)
		polyB := gfxgo.Rect{Min: poly.pts[0], Max: poly.pts[0]}
		for i := 1; i < n; i++ {
			polyB = polyB.Union(gfxgo.Rect{Min: poly.pts[i], Max: poly.pts[i]})
		}
		localInsetCap := math.Min(bw, math.Max(math.Min(polyB.Width(), polyB.Height())*0.36, 0.5))
		for ring := 0; ring < ringCount; ring++ {
			t0 := float64(ring) / float64(ringCount)
			t1 := float64(ring+1) / float64(ringCount)
			tMid := 0.5 * (t0 + t1)
			h0, _, _ := dmlBevelProfile(bevel.Preset, t0)
			h1, _, _ := dmlBevelProfile(bevel.Preset, t1)
			_, slope, _ := dmlBevelProfile(bevel.Preset, tMid)
			effSlope := slope * hRatio
			in0 := t0 * localInsetCap
			in1 := t1 * localInsetCap
			z0 := zBase + zSign*bh*h0
			z1 := zBase + zSign*bh*h1
			for i := 0; i < n; i++ {
				j := (i + 1) % n
				a0 := poly.pts[i]
				b0 := poly.pts[j]
				edge := b0.Sub(a0)
				eLen := math.Hypot(edge.X, edge.Y)
				if eLen <= 1e-4 {
					continue
				}
				n2 := gfxgo.Pt(edge.Y*outSign/eLen, -edge.X*outSign/eLen)
				lnx := n2.X * effSlope
				lny := n2.Y * effSlope
				lnz := zSign
				wnx := cam.rot[0]*lnx + cam.rot[1]*lny + cam.rot[2]*lnz
				wny := cam.rot[3]*lnx + cam.rot[4]*lny + cam.rot[5]*lnz
				wnz := cam.rot[6]*lnx + cam.rot[7]*lny + cam.rot[8]*lnz
				n3 := dmlNormalize3DVec(wnx, wny, wnz)
				pOutA := gfxgo.Pt(a0.X+inDirs[i].X*in0, a0.Y+inDirs[i].Y*in0)
				pOutB := gfxgo.Pt(b0.X+inDirs[j].X*in0, b0.Y+inDirs[j].Y*in0)
				pInB := gfxgo.Pt(b0.X+inDirs[j].X*in1, b0.Y+inDirs[j].Y*in1)
				pInA := gfxgo.Pt(a0.X+inDirs[i].X*in1, a0.Y+inDirs[i].Y*in1)
				q0, qz0 := projectPt(pOutA, z0)
				q1, qz1 := projectPt(pOutB, z0)
				q2, qz2 := projectPt(pInB, z1)
				q3, qz3 := projectPt(pInA, z1)
				vLocal := viewDir
				if cam.isPersp && use3DProj {
					midX := 0.25*(pOutA.X+pOutB.X+pInB.X+pInA.X) - center.X
					midY := 0.25*(pOutA.Y+pOutB.Y+pInB.Y+pInA.Y) - center.Y
					midZ := 0.5*(z0+z1) + cam.bdOffZ*0.15
					rx := cam.rot[0]*midX + cam.rot[1]*midY + cam.rot[2]*midZ
					ry := cam.rot[3]*midX + cam.rot[4]*midY + cam.rot[5]*midZ
					rz := cam.rot[6]*midX + cam.rot[7]*midY + cam.rot[8]*midZ
					vLocal = dmlNormalize3DVec(-rx, -ry, cam.focalLen-rz)
				}
				shadeN := n3
				if !isTop && shadeN[2] < 0 {
					shadeN = dmlNormalize3DVec(shadeN[0], shadeN[1], -shadeN[2]*0.35)
				}
				col := dmlShade3DBlinnPhong(baseCol, shadeN, vLocal, ambient, lights, material)
				maxZ := math.Max(math.Max(qz0, qz1), math.Max(qz2, qz3))
				ckey := uint32(math.Round(float64(col.R)*255)) | uint32(math.Round(float64(col.G)*255))<<8 | uint32(math.Round(float64(col.B)*255))<<16
				quads = append(quads, bevelQuad{
					pts:   [4]gfxgo.Point{q0, q1, q2, q3},
					avgZ:  0.25 * (qz0 + qz1 + qz2 + qz3),
					maxZ:  maxZ,
					color: col,
					key:   ckey,
				})
			}
		}
	}
	if len(quads) == 0 {
		return nil
	}
	sort.SliceStable(quads, func(i, j int) bool {
		if c := cmp.Compare(quads[i].avgZ, quads[j].avgZ); c != 0 {
			return c < 0
		}
		return cmp.Compare(quads[i].maxZ, quads[j].maxZ) < 0
	})
	var elems []SceneElement
	for i := 0; i < len(quads); {
		k := quads[i].key
		col := quads[i].color
		var pb gfxgo.PathBuilder
		for i < len(quads) && quads[i].key == k {
			q := quads[i].pts
			pb.MoveTo(q[0])
			pb.LineTo(q[1])
			pb.LineTo(q[2])
			pb.LineTo(q[3])
			pb.Close()
			i++
		}
		if p := pb.Build(); !p.Empty() {
			elems = append(elems, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: p, Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1}})
		}
	}
	return elems
}

// dmlBuild3DExtrusionElements 为任意形状或艺术字轮廓按scene3d相机投影矩阵、backdrop基准面、多光源Blinn-Phong光照、12种倒角内缩环带网格与凹形镂空深度排序合成三维元素
// 入参: basePath 目标二维矢量轮廓路径, baseFill 主面填充画刷, sp3 三维形状配置, scene3d 三维相机配置, mat 目标仿射变换矩阵, theme 文档主题数据, clrMap 颜色映射表, phColor 占位符基准色
// 返回: []SceneElement 位于主体之前的立体挤出与底面倒角元素, []SceneElement 位于主体之后的顶面倒角环带与轮廓元素
func dmlBuild3DExtrusionElements(basePath gfxgo.Path, baseFill ScenePaint, sp3 dmlShape3D, scene3d dmlScene3D, mat gfxgo.Matrix, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) ([]SceneElement, []SceneElement) {
	if basePath.Empty() || !dmlHas3DSceneOrShape(scene3d, sp3) {
		return nil, nil
	}
	bounds := basePath.Bounds()
	minDim := math.Min(bounds.Width(), bounds.Height())
	center := bounds.Center()
	_, _, revDeg, _ := dmlResolve3DRotAngles(scene3d)
	cam := dmlResolveCamera3D(scene3d, bounds)
	ambient, lights := dmlResolve3DLightRig(scene3d.LightRig, scene3d.LightDirection, scene3d.HasLightRot, scene3d.LightLat, scene3d.LightLon, scene3d.LightRev)
	if scene3d.HasRot && revDeg != 0 && !scene3d.HasLightRot {
		revRad := revDeg * math.Pi / 180.0
		cs, sn := math.Cos(revRad), math.Sin(revRad)
		for i := range lights {
			d := lights[i].dir
			lights[i].dir = dmlNormalize3DVec(d[0]*cs-d[1]*sn, d[0]*sn+d[1]*cs, d[2])
		}
	}
	flat := basePath.Flatten(0.65)
	polys := dmlFlattenPolysWithHoles(flat)
	use3DProj := cam.hasProj
	zFront := sp3.Z
	viewDir := [3]float64{0, 0, 1}
	if math.Abs(cam.obliqueX) > 1e-4 || math.Abs(cam.obliqueY) > 1e-4 {
		viewDir = dmlNormalize3DVec(-cam.obliqueX, -cam.obliqueY, 1.0)
	}
	var backElems, frontElems []SceneElement
	baseCol := dmlExtractPaintBaseColor(baseFill)
	extCol := adjustColorForGeomFillMode(baseCol, "darkenLess")
	if sp3.HasExtrusionClr {
		if c, ok := theme.resolveColor(sp3.ExtrusionClr, clrMap, phColor); ok {
			extCol = c
		}
	}
	depth := math.Max(sp3.ExtrusionHeight, 0)
	off := dmlResolve3DExtrusionOffset(scene3d, depth)
	perspScale := 1.0
	if cam.isPersp {
		perspScale = math.Max(0.86, 1.0-math.Min(depth, 80.0)*0.0014)
	}
	isBackView := use3DProj && cam.rot[8] < -1e-4
	var bElems []SceneElement
	if sp3.BevelB.Has && (sp3.BevelB.W > 0.1 || sp3.BevelB.H > 0.1) {
		bElems = dmlBuild3DBevelRings(polys, sp3.BevelB, false, zFront-depth, minDim, extCol, center, cam, use3DProj, off, perspScale, viewDir, ambient*0.9, lights, sp3.Material, mat)
	}
	var backPathElem SceneElement
	hasBackPathElem := false
	var sideElems []SceneElement
	if sp3.ExtrusionHeight > 0.1 {
		projectFront := func(pt gfxgo.Point) (gfxgo.Point, float64) {
			if use3DProj {
				return dmlProject3DPointCam(pt, zFront, center, cam)
			}
			return pt, zFront
		}
		projectBack := func(pt gfxgo.Point) (gfxgo.Point, float64) {
			if use3DProj {
				return dmlProject3DPointCam(pt, zFront-depth, center, cam)
			}
			if perspScale == 1.0 {
				return pt.Add(off), zFront - depth
			}
			return gfxgo.Pt(center.X+(pt.X-center.X)*perspScale+off.X, center.Y+(pt.Y-center.Y)*perspScale+off.Y), zFront - depth
		}
		backNormal := dmlNormalize3DVec(-cam.rot[2], -cam.rot[5], -cam.rot[8])
		backCol := dmlShade3DBlinnPhong(extCol, backNormal, viewDir, ambient*0.82, lights, sp3.Material)
		var backPath gfxgo.Path
		if use3DProj {
			backPath = dmlProject3DFrontPathWithZ(basePath, scene3d, dmlBackFaceZ(sp3, bounds), bounds)
		} else {
			backMat := gfxgo.Translate(off.X, off.Y)
			if perspScale != 1.0 {
				backMat = gfxgo.Translate(center.X+off.X, center.Y+off.Y).Mul(gfxgo.Scale(perspScale, perspScale)).Mul(gfxgo.Translate(-center.X, -center.Y))
			}
			backPath = basePath.Transform(backMat)
		}
		backPathElem = SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: backPath, Fill: SolidScenePaint(backCol), FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1},
		}
		hasBackPathElem = true
		type sideQuad struct {
			pts   [4]gfxgo.Point
			avgZ  float64
			maxZ  float64
			color gfxgo.Color
			key   uint32
		}
		var quads []sideQuad
		maxSegLen := math.Max(math.Min(minDim*0.25, 24.0), 8.0)
		for _, poly := range polys {
			n := len(poly.pts)
			outSign := 1.0
			if poly.area2 < 0 {
				outSign = -1.0
			}
			if poly.isHole {
				outSign = -outSign
			}
			edgeCount := n - 1
			if poly.closed {
				edgeCount = n
			}
			for i := 0; i < edgeCount; i++ {
				a0 := poly.pts[i]
				b0 := poly.pts[(i+1)%n]
				edge := b0.Sub(a0)
				eLen := math.Hypot(edge.X, edge.Y)
				if eLen <= 1e-4 {
					continue
				}
				n2 := gfxgo.Pt(edge.Y*outSign/eLen, -edge.X*outSign/eLen)
				nx := cam.rot[0]*n2.X + cam.rot[1]*n2.Y
				ny := cam.rot[3]*n2.X + cam.rot[4]*n2.Y
				nz := cam.rot[6]*n2.X + cam.rot[7]*n2.Y
				n3 := dmlNormalize3DVec(nx, ny, nz)
				subSteps := 1
				if eLen > maxSegLen && (len(polys) > 1 || n > 6) {
					rawSub := math.Ceil(eLen / maxSegLen)
					if !isFiniteFloat(rawSub) || rawSub > 8 {
						rawSub = 8
					}
					subSteps = max(1, int(rawSub))
				}
				for s := 0; s < subSteps; s++ {
					t0 := float64(s) / float64(subSteps)
					t1 := float64(s+1) / float64(subSteps)
					a := gfxgo.Pt(a0.X+(b0.X-a0.X)*t0, a0.Y+(b0.Y-a0.Y)*t0)
					b := gfxgo.Pt(a0.X+(b0.X-a0.X)*t1, a0.Y+(b0.Y-a0.Y)*t1)
					pa, za := projectFront(a)
					pb, zb := projectFront(b)
					pbb, zbb := projectBack(b)
					pba, zba := projectBack(a)
					if use3DProj {
						midX := 0.5*(a.X+b.X) - center.X
						midY := 0.5*(a.Y+b.Y) - center.Y
						midZ := zFront - depth*0.5 + cam.bdOffZ*0.15
						rx := cam.rot[0]*midX + cam.rot[1]*midY + cam.rot[2]*midZ
						ry := cam.rot[3]*midX + cam.rot[4]*midY + cam.rot[5]*midZ
						rz := cam.rot[6]*midX + cam.rot[7]*midY + cam.rot[8]*midZ
						var vDot float64
						if cam.isPersp {
							vDot = n3[0]*(-rx) + n3[1]*(-ry) + n3[2]*(cam.focalLen-rz)
						} else if math.Abs(cam.obliqueX) > 1e-4 || math.Abs(cam.obliqueY) > 1e-4 {
							vDot = n3[2] - n3[0]*cam.obliqueX - n3[1]*cam.obliqueY
						} else {
							vDot = n3[2]
						}
						if vDot < -1e-4 && !poly.isHole {
							continue
						}
					} else if !poly.isHole && n2.X*off.X+n2.Y*off.Y < -1e-4 {
						continue
					}
					vLocal := viewDir
					if cam.isPersp && use3DProj {
						midX := 0.5*(a.X+b.X) - center.X
						midY := 0.5*(a.Y+b.Y) - center.Y
						midZ := zFront - depth*0.5 + cam.bdOffZ*0.15
						rx := cam.rot[0]*midX + cam.rot[1]*midY + cam.rot[2]*midZ
						ry := cam.rot[3]*midX + cam.rot[4]*midY + cam.rot[5]*midZ
						rz := cam.rot[6]*midX + cam.rot[7]*midY + cam.rot[8]*midZ
						vLocal = dmlNormalize3DVec(-rx, -ry, cam.focalLen-rz)
					}
					col := dmlShade3DBlinnPhong(extCol, n3, vLocal, ambient, lights, sp3.Material)
					maxZ := math.Max(math.Max(za, zb), math.Max(zbb, zba))
					ckey := uint32(math.Round(float64(col.R)*255)) | uint32(math.Round(float64(col.G)*255))<<8 | uint32(math.Round(float64(col.B)*255))<<16
					quads = append(quads, sideQuad{
						pts:   [4]gfxgo.Point{pa, pb, pbb, pba},
						avgZ:  0.25 * (za + zb + zbb + zba),
						maxZ:  maxZ,
						color: col,
						key:   ckey,
					})
				}
			}
		}
		sort.SliceStable(quads, func(i, j int) bool {
			if c := cmp.Compare(quads[i].avgZ, quads[j].avgZ); c != 0 {
				return c < 0
			}
			return cmp.Compare(quads[i].maxZ, quads[j].maxZ) < 0
		})
		for i := 0; i < len(quads); {
			k := quads[i].key
			col := quads[i].color
			var pb gfxgo.PathBuilder
			for i < len(quads) && quads[i].key == k {
				q := quads[i].pts
				pb.MoveTo(q[0])
				pb.LineTo(q[1])
				pb.LineTo(q[2])
				pb.LineTo(q[3])
				pb.Close()
				i++
			}
			if p := pb.Build(); !p.Empty() {
				sideElems = append(sideElems, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: p, Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1}})
			}
		}
		if !isBackView {
			backElems = append(backElems, backPathElem)
			backElems = append(backElems, bElems...)
			backElems = append(backElems, sideElems...)
		}
	} else if len(bElems) > 0 && !isBackView {
		backElems = append(backElems, bElems...)
	}
	frontBase := basePath
	if use3DProj {
		frontBase = dmlProject3DFrontPathWithZ(basePath, scene3d, dmlFrontFaceZ(sp3, bounds), bounds)
	}
	if sp3.BevelT.Has && (sp3.BevelT.W > 0.1 || sp3.BevelT.H > 0.1) && minDim > 1.0 {
		tElems := dmlBuild3DBevelRings(polys, sp3.BevelT, true, zFront, minDim, baseCol, center, cam, use3DProj, off, perspScale, viewDir, ambient, lights, sp3.Material, mat)
		frontElems = append(frontElems, tElems...)
	}
	if sp3.ContourWidth > 0.1 {
		cCol := adjustColorForGeomFillMode(baseCol, "darkenLess")
		if sp3.HasContourClr {
			if c, ok := theme.resolveColor(sp3.ContourClr, clrMap, phColor); ok {
				cCol = c
			}
		}
		frontElems = append(frontElems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    frontBase,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(cCol), Width: sp3.ContourWidth, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  mat,
				Opacity: 1,
			},
		})
	}
	if isBackView {
		if len(sideElems) > 0 {
			frontElems = append(frontElems, sideElems...)
		}
		if hasBackPathElem {
			frontElems = append(frontElems, backPathElem)
		}
		if len(bElems) > 0 {
			frontElems = append(frontElems, bElems...)
		}
	}
	if !dmlHas3D(sp3) && use3DProj {
		frontNormal := dmlNormalize3DVec(cam.rot[2], cam.rot[5], cam.rot[8])
		if frontNormal[2] < 0 {
			frontNormal = [3]float64{-frontNormal[0], -frontNormal[1], -frontNormal[2]}
		}
		litCol := dmlShade3DBlinnPhong(baseCol, frontNormal, viewDir, ambient, lights, sp3.Material)
		baseLum := 0.2126*float64(baseCol.R) + 0.7152*float64(baseCol.G) + 0.0722*float64(baseCol.B)
		litLum := 0.2126*float64(litCol.R) + 0.7152*float64(litCol.G) + 0.0722*float64(litCol.B)
		diff := litLum - baseLum
		if math.Abs(diff) > 0.02 {
			overlay := gfxgo.Black
			if diff > 0 {
				overlay = gfxgo.White
			}
			overlay.A = float32(clamp01(math.Min(math.Abs(diff)*0.55, 0.35)))
			frontElems = append(frontElems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     frontBase,
					Fill:     SolidScenePaint(overlay),
					FillRule: gfxgo.FillNonZero,
					Matrix:   mat,
					Opacity:  1,
				},
			})
		}
	}
	return backElems, frontElems
}

// dmlShape3DElements 为带<a:scene3d>/<a:sp3d>属性的非图片填充DrawingML形状生成前置与后置三维合成元素（blipFill由dmlShapeToSceneElementsWithGroup与SceneImage统一处理避免重复挤出）
// 入参: sp DrawingML图形属性, theme 文档主题数据, clrMap 颜色映射表, phColor 占位符基准色
// 返回: []SceneElement 主形状前的三维挤出元素, []SceneElement 主形状后的三维倒角轮廓元素
func dmlShape3DElements(sp dmlShapeProps, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) ([]SceneElement, []SceneElement) {
	if !dmlHas3DSceneOrShape(sp.Scene3D, sp.Shape3D) || sp.Fill.Kind == dmlFillBlip {
		return nil, nil
	}
	w, h := sp.Transform.W, sp.Transform.H
	if w <= 0 || h <= 0 {
		return nil, nil
	}
	var parts []dmlGeomPathPart
	if sp.CustomGeometry != nil {
		parts = buildCustomGeometryParts(*sp.CustomGeometry, w, h)
	} else {
		parts = buildPresetGeometryParts(sp.PresetGeometry, w, h, sp.AdjustValues)
	}
	merged := mergeGeomPartsPathForExtrusion(parts)
	if merged.Empty() {
		return nil, nil
	}
	baseFill := dmlFillToScenePaint(sp.Fill, gfxgo.RectXYWH(0, 0, w, h), theme, clrMap, phColor)
	return dmlBuild3DExtrusionElements(merged, baseFill, sp.Shape3D, sp.Scene3D, dmlTransformMatrix(sp.Transform), theme, clrMap, phColor)
}

// scanPresetAdjustValues 解析<a:prstGeom>内<a:avLst>的调整手柄数值表
// 入参: sc 处于prstGeom起始标签的XML扫描器
// 返回: map[string]float64 调整手柄名称到数值的映射表
func scanPresetAdjustValues(sc *xmlScanner) map[string]float64 {
	var avs map[string]float64
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("gd") {
				name := sc.attrValue("name")
				fmla := strings.TrimSpace(sc.attrValue("fmla"))
				if name != "" && fmla != "" {
					fields := strings.Fields(fmla)
					raw := fmla
					if len(fields) >= 2 && fields[0] == "val" {
						raw = fields[1]
					}
					if v, err := strconv.ParseFloat(raw, 64); err == nil && !math.IsNaN(v) && !math.IsInf(v, 0) {
						if avs == nil {
							avs = make(map[string]float64)
						}
						avs[name] = v
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return avs
}

// dmlDashPattern 将DrawingML虚线预设名按线宽转换为实虚段长度序列
// 入参: prstDash 虚线预设名称, strokeW 描边线宽pt
// 返回: []float64 实虚交替段长度切片，实线返回nil
func dmlDashPattern(prstDash string, strokeW float64) []float64 {
	sw := math.Max(strokeW, 0.75)
	switch prstDash {
	case "", "solid":
		return nil
	case "dot":
		return []float64{sw, 3 * sw}
	case "sysDot":
		return []float64{sw, sw}
	case "dash":
		return []float64{4 * sw, 3 * sw}
	case "sysDash":
		return []float64{3 * sw, sw}
	case "lgDash":
		return []float64{8 * sw, 3 * sw}
	case "dashDot":
		return []float64{4 * sw, 3 * sw, sw, 3 * sw}
	case "sysDashDot":
		return []float64{3 * sw, sw, sw, sw}
	case "lgDashDot":
		return []float64{8 * sw, 3 * sw, sw, 3 * sw}
	case "lgDashDotDot":
		return []float64{8 * sw, 3 * sw, sw, 3 * sw, sw, 3 * sw}
	case "sysDashDotDot":
		return []float64{3 * sw, sw, sw, sw, sw, sw}
	}
	return nil
}

// dmlAdj 读取预设几何调节手柄值并按上下限夹紧（默认单位为1/100000）
// 入参: avs 调节手柄数值表, name 手柄名称, def 默认值, lo 下限值, hi 上限值
// 返回: float64 夹紧后的手柄数值
func dmlAdj(avs map[string]float64, name string, def, lo, hi float64) float64 {
	v := def
	if x, ok := avs[name]; ok {
		v = x
	}
	if v < lo {
		return lo
	}
	if v > hi {
		return hi
	}
	return v
}

// dmlMaxAdj 计算ECMA-376预设几何基于短边的动态调节值上限100000*dim/ss
// 入参: dim 目标方向尺寸, ss 图形短边尺寸
// 返回: float64 动态调节值上限
func dmlMaxAdj(dim, ss float64) float64 {
	if ss <= 0 {
		return 100000
	}
	return 100000.0 * dim / ss
}

// isFiniteFloat 判断浮点数是否为有限实数（非NaN且非Inf）
// 入参: v 待检浮点数
// 返回: bool 是否为有限实数
func isFiniteFloat(v float64) bool {
	return !math.IsNaN(v) && !math.IsInf(v, 0)
}

// normalizeEllipseSweepRad 将超出整圆范围的椭圆弧扫角等价归约为[-4π,4π]内保留完整椭圆覆盖与精确终点的有效扫角
// 入参: swRad 原始扫过弧度
// 返回: float64 归约后的有效扫过弧度
func normalizeEllipseSweepRad(swRad float64) float64 {
	const twoPi = 2 * math.Pi
	if math.Abs(swRad) <= twoPi {
		return swRad
	}
	rem := math.Mod(swRad, twoPi)
	if swRad > 0 {
		return twoPi + rem
	}
	return -twoPi + rem
}

// addEllipseArcRad 按圆心半径与弧度起止角追加精确有理二次椭圆弧段（过滤非有限值并归约超大扫角防止段数爆炸）
// 入参: b 目标路径构造器, cx 圆心横坐标, cy 圆心纵坐标, rx 水平半轴, ry 垂直半轴, stRad 起始弧度, swRad 扫过弧度, moveFirst 是否先MoveTo至起点
func addEllipseArcRad(b *gfxgo.PathBuilder, cx, cy, rx, ry, stRad, swRad float64, moveFirst bool) {
	if !isFiniteFloat(cx) || !isFiniteFloat(cy) || !isFiniteFloat(rx) || !isFiniteFloat(ry) || !isFiniteFloat(stRad) || !isFiniteFloat(swRad) {
		return
	}
	if rx <= 0 || ry <= 0 || math.Abs(swRad) <= 1e-9 {
		return
	}
	effSw := normalizeEllipseSweepRad(swRad)
	startPt := gfxgo.Pt(cx+rx*math.Cos(stRad), cy+ry*math.Sin(stRad))
	if moveFirst {
		b.MoveTo(startPt)
	}
	segs := int(math.Ceil(math.Abs(effSw) / (math.Pi * 0.5)))
	if segs < 1 {
		segs = 1
	}
	step := effSw / float64(segs)
	half := step * 0.5
	w := math.Cos(half)
	if w <= 1e-6 {
		w = 1e-6
	}
	for i := 0; i < segs; i++ {
		a0 := stRad + float64(i)*step
		a1 := a0 + step
		am := a0 + half
		ctrl := gfxgo.Pt(cx+rx*math.Cos(am)/w, cy+ry*math.Sin(am)/w)
		end := gfxgo.Pt(cx+rx*math.Cos(a1), cy+ry*math.Sin(a1))
		b.ConicTo(ctrl, end, w)
	}
}

// buildRegularPolygonPath 在[0,w]x[0,h]内构建顶点朝上的正多边形闭合路径
// 入参: b 目标路径构造器, w 边界宽度, h 边界高度, sides 边数
func buildRegularPolygonPath(b *gfxgo.PathBuilder, w, h float64, sides int) {
	cx, cy := w*0.5, h*0.5
	rx, ry := w*0.5, h*0.5
	for i := 0; i < sides; i++ {
		ang := -math.Pi*0.5 + 2*math.Pi*float64(i)/float64(sides)
		pt := gfxgo.Pt(cx+rx*math.Cos(ang), cy+ry*math.Sin(ang))
		if i == 0 {
			b.MoveTo(pt)
		} else {
			b.LineTo(pt)
		}
	}
	b.Close()
}

// buildStarPath 在[0,w]x[0,h]内构建指定角数与内径比的星形闭合路径
// 入参: b 目标路径构造器, w 边界宽度, h 边界高度, points 星角数量, innerRatio 内半径比例
func buildStarPath(b *gfxgo.PathBuilder, w, h float64, points int, innerRatio float64) {
	cx, cy := w*0.5, h*0.5
	rx, ry := w*0.5, h*0.5
	irx, iry := rx*innerRatio, ry*innerRatio
	total := points * 2
	for i := 0; i < total; i++ {
		ang := -math.Pi*0.5 + math.Pi*float64(i)/float64(points)
		rX, rY := rx, ry
		if i%2 == 1 {
			rX, rY = irx, iry
		}
		pt := gfxgo.Pt(cx+rX*math.Cos(ang), cy+rY*math.Sin(ang))
		if i == 0 {
			b.MoveTo(pt)
		} else {
			b.LineTo(pt)
		}
	}
	b.Close()
}

// buildCornerRectPath 构建支持四角独立圆角或切角的闭合矩形路径
// 入参: b 目标路径构造器, w 宽度, h 高度, rTL 左上角半径, rTR 右上角半径, rBR 右下角半径, rBL 左下角半径, snipTL 左上是否切角, snipTR 右上是否切角, snipBR 右下是否切角, snipBL 左下是否切角
func buildCornerRectPath(b *gfxgo.PathBuilder, w, h float64, rTL, rTR, rBR, rBL float64, snipTL, snipTR, snipBR, snipBL bool) {
	k := math.Sqrt2 * 0.5
	b.MoveTo(gfxgo.Pt(rTL, 0))
	b.LineTo(gfxgo.Pt(w-rTR, 0))
	if rTR > 0 {
		if snipTR {
			b.LineTo(gfxgo.Pt(w, rTR))
		} else {
			b.ConicTo(gfxgo.Pt(w, 0), gfxgo.Pt(w, rTR), k)
		}
	}
	b.LineTo(gfxgo.Pt(w, h-rBR))
	if rBR > 0 {
		if snipBR {
			b.LineTo(gfxgo.Pt(w-rBR, h))
		} else {
			b.ConicTo(gfxgo.Pt(w, h), gfxgo.Pt(w-rBR, h), k)
		}
	}
	b.LineTo(gfxgo.Pt(rBL, h))
	if rBL > 0 {
		if snipBL {
			b.LineTo(gfxgo.Pt(0, h-rBL))
		} else {
			b.ConicTo(gfxgo.Pt(0, h), gfxgo.Pt(0, h-rBL), k)
		}
	}
	b.LineTo(gfxgo.Pt(0, rTL))
	if rTL > 0 {
		if snipTL {
			b.LineTo(gfxgo.Pt(rTL, 0))
		} else {
			b.ConicTo(gfxgo.Pt(0, 0), gfxgo.Pt(rTL, 0), k)
		}
	}
	b.Close()
}

// buildWedgeCalloutPath 构建带可调指向尖端的矩形或圆角矩形标注路径
// 入参: b 目标路径构造器, w 宽度, h 高度, rx 圆角半径, tx 尖端横坐标, ty 尖端纵坐标
func buildWedgeCalloutPath(b *gfxgo.PathBuilder, w, h, rx, tx, ty float64) {
	k := math.Sqrt2 * 0.5
	cx, cy := w*0.5, h*0.5
	dx, dy := tx-cx, ty-cy
	side := 2
	if math.Abs(dx)*h > math.Abs(dy)*w {
		if dx < 0 {
			side = 3
		} else {
			side = 1
		}
	} else if dy < 0 {
		side = 0
	}
	bw := math.Min(w, h) * 0.16
	b.MoveTo(gfxgo.Pt(rx, 0))
	if side == 0 {
		mx := math.Max(rx+bw, math.Min(w-rx-bw, tx))
		b.LineTo(gfxgo.Pt(mx-bw*0.5, 0))
		b.LineTo(gfxgo.Pt(tx, ty))
		b.LineTo(gfxgo.Pt(mx+bw*0.5, 0))
	}
	b.LineTo(gfxgo.Pt(w-rx, 0))
	if rx > 0 {
		b.ConicTo(gfxgo.Pt(w, 0), gfxgo.Pt(w, rx), k)
	}
	if side == 1 {
		my := math.Max(rx+bw, math.Min(h-rx-bw, ty))
		b.LineTo(gfxgo.Pt(w, my-bw*0.5))
		b.LineTo(gfxgo.Pt(tx, ty))
		b.LineTo(gfxgo.Pt(w, my+bw*0.5))
	}
	b.LineTo(gfxgo.Pt(w, h-rx))
	if rx > 0 {
		b.ConicTo(gfxgo.Pt(w, h), gfxgo.Pt(w-rx, h), k)
	}
	if side == 2 {
		mx := math.Max(rx+bw, math.Min(w-rx-bw, tx))
		b.LineTo(gfxgo.Pt(mx+bw*0.5, h))
		b.LineTo(gfxgo.Pt(tx, ty))
		b.LineTo(gfxgo.Pt(mx-bw*0.5, h))
	}
	b.LineTo(gfxgo.Pt(rx, h))
	if rx > 0 {
		b.ConicTo(gfxgo.Pt(0, h), gfxgo.Pt(0, h-rx), k)
	}
	if side == 3 {
		my := math.Max(rx+bw, math.Min(h-rx-bw, ty))
		b.LineTo(gfxgo.Pt(0, my+bw*0.5))
		b.LineTo(gfxgo.Pt(tx, ty))
		b.LineTo(gfxgo.Pt(0, my-bw*0.5))
	}
	b.LineTo(gfxgo.Pt(0, rx))
	if rx > 0 {
		b.ConicTo(gfxgo.Pt(0, 0), gfxgo.Pt(rx, 0), k)
	}
	b.Close()
}

// buildCloudOutline 追加由多段平滑贝塞尔构成的标准云朵外轮廓
// 入参: b 目标路径构造器, w 宽度, h 高度
func buildCloudOutline(b *gfxgo.PathBuilder, w, h float64) {
	b.MoveTo(gfxgo.Pt(w*0.20, h*0.76))
	b.CubicTo(gfxgo.Pt(w*0.03, h*0.76), gfxgo.Pt(w*0.00, h*0.48), gfxgo.Pt(w*0.14, h*0.42))
	b.CubicTo(gfxgo.Pt(w*0.10, h*0.18), gfxgo.Pt(w*0.32, h*0.04), gfxgo.Pt(w*0.48, h*0.16))
	b.CubicTo(gfxgo.Pt(w*0.60, h*0.02), gfxgo.Pt(w*0.86, h*0.08), gfxgo.Pt(w*0.85, h*0.32))
	b.CubicTo(gfxgo.Pt(w*1.02, h*0.38), gfxgo.Pt(w*1.02, h*0.72), gfxgo.Pt(w*0.82, h*0.76))
	b.CubicTo(gfxgo.Pt(w*0.76, h*0.92), gfxgo.Pt(w*0.54, h*0.94), gfxgo.Pt(w*0.44, h*0.82))
	b.CubicTo(gfxgo.Pt(w*0.34, h*0.92), gfxgo.Pt(w*0.22, h*0.88), gfxgo.Pt(w*0.20, h*0.76))
	b.Close()
}

// buildLeftBraceSubpath 追加单个左花括号曲线路径
// 入参: b 目标路径构造器, x0 左边界横坐标, x1 右边界横坐标, y0 顶部纵坐标, y1 底部纵坐标, r 圆角半径, midY 尖端纵坐标
func buildLeftBraceSubpath(b *gfxgo.PathBuilder, x0, x1, y0, y1, r, midY float64) {
	k := math.Sqrt2 * 0.5
	xm := 0.5 * (x0 + x1)
	b.MoveTo(gfxgo.Pt(x1, y0))
	b.ConicTo(gfxgo.Pt(xm, y0), gfxgo.Pt(xm, y0+r), k)
	b.LineTo(gfxgo.Pt(xm, midY-r))
	b.ConicTo(gfxgo.Pt(xm, midY), gfxgo.Pt(x0, midY), k)
	b.ConicTo(gfxgo.Pt(xm, midY), gfxgo.Pt(xm, midY+r), k)
	b.LineTo(gfxgo.Pt(xm, y1-r))
	b.ConicTo(gfxgo.Pt(xm, y1), gfxgo.Pt(x1, y1), k)
}

// buildRightBraceSubpath 追加单个右花括号曲线路径
// 入参: b 目标路径构造器, x0 左边界横坐标, x1 右边界横坐标, y0 顶部纵坐标, y1 底部纵坐标, r 圆角半径, midY 尖端纵坐标
func buildRightBraceSubpath(b *gfxgo.PathBuilder, x0, x1, y0, y1, r, midY float64) {
	k := math.Sqrt2 * 0.5
	xm := 0.5 * (x0 + x1)
	b.MoveTo(gfxgo.Pt(x0, y0))
	b.ConicTo(gfxgo.Pt(xm, y0), gfxgo.Pt(xm, y0+r), k)
	b.LineTo(gfxgo.Pt(xm, midY-r))
	b.ConicTo(gfxgo.Pt(xm, midY), gfxgo.Pt(x1, midY), k)
	b.ConicTo(gfxgo.Pt(xm, midY), gfxgo.Pt(xm, midY+r), k)
	b.LineTo(gfxgo.Pt(xm, y1-r))
	b.ConicTo(gfxgo.Pt(xm, y1), gfxgo.Pt(x0, y1), k)
}

// dmlAdjUnclamped 读取预设几何调节手柄值且不做区间截断以支持连接线向外绕行
// 入参: avs 调节手柄数值表, name 手柄名称, def 默认值
// 返回: float64 原始调节手柄数值
func dmlAdjUnclamped(avs map[string]float64, name string, def float64) float64 {
	if x, ok := avs[name]; ok {
		return x
	}
	return def
}

// dmlVisualToParamAngle 将DrawingML视觉极角连续映射为非等比椭圆参数角（保持象限与整圈单调连续）
// 入参: theta 视觉极角(弧度), rx 水平半轴, ry 垂直半轴
// 返回: float64 对应的椭圆参数角(弧度)
func dmlVisualToParamAngle(theta, rx, ry float64) float64 {
	if rx <= 0 || ry <= 0 || math.Abs(rx-ry) <= 1e-12 {
		return theta
	}
	const twoPi = 2 * math.Pi
	turns := math.Floor((theta + math.Pi) / twoPi)
	rem := theta - turns*twoPi
	return math.Atan2(math.Sin(rem)/ry, math.Cos(rem)/rx) + turns*twoPi
}

// dmlAngleRad 读取DrawingML角度调节值（1/60000度）并转换为弧度
// 入参: avs 调节手柄数值表, name 手柄名称, def 默认值（1/60000度）
// 返回: float64 对应的弧度值
func dmlAngleRad(avs map[string]float64, name string, def float64) float64 {
	return dmlAdjUnclamped(avs, name, def) * math.Pi / 10800000.0
}

// dmlSweepRad 计算顺时针正扫过弧度区间(0,2pi]
// 入参: st 起始弧度, en 终止弧度
// 返回: float64 正向扫过弧度
func dmlSweepRad(st, en float64) float64 {
	sw := math.Mod(en-st, 2*math.Pi)
	if sw <= 1e-9 {
		sw += 2 * math.Pi
	}
	return sw
}

// singleGeomPart 将单个路径封装为默认填充描边的几何片段切片
// 入参: p 目标矢量路径, fillMode 子路径明暗填充模式, stroke 是否允许描边
// 返回: []dmlGeomPathPart 单元素几何片段切片，空路径返回nil
func singleGeomPart(p gfxgo.Path, fillMode string, stroke bool) []dmlGeomPathPart {
	if p.Empty() {
		return nil
	}
	return []dmlGeomPathPart{{Path: p, FillMode: fillMode, Stroke: stroke}}
}

// buildGearPath 在[0,w]x[0,h]内构建带镂空中心圆孔的N齿齿轮路径
// 入参: b 目标路径构造器, w 宽度, h 高度, teeth 齿轮齿数, depthRatio 齿深比例, tipRatio 齿顶收窄比例
func buildGearPath(b *gfxgo.PathBuilder, w, h float64, teeth int, depthRatio, tipRatio float64) {
	cx, cy := w*0.5, h*0.5
	rx, ry := w*0.5, h*0.5
	rIn := math.Max(0.2, 1.0-depthRatio)
	step := 2 * math.Pi / float64(teeth)
	halfTooth := step * 0.24
	halfTip := math.Max(step*0.08, halfTooth*(1.0-tipRatio))
	for i := 0; i < teeth; i++ {
		base := -math.Pi*0.5 + float64(i)*step
		p0 := gfxgo.Pt(cx+rx*rIn*math.Cos(base-halfTooth), cy+ry*rIn*math.Sin(base-halfTooth))
		p1 := gfxgo.Pt(cx+rx*math.Cos(base-halfTip), cy+ry*math.Sin(base-halfTip))
		p2 := gfxgo.Pt(cx+rx*math.Cos(base+halfTip), cy+ry*math.Sin(base+halfTip))
		p3 := gfxgo.Pt(cx+rx*rIn*math.Cos(base+halfTooth), cy+ry*rIn*math.Sin(base+halfTooth))
		if i == 0 {
			b.MoveTo(p0)
		} else {
			b.LineTo(p0)
		}
		b.LineTo(p1)
		b.LineTo(p2)
		b.LineTo(p3)
	}
	b.Close()
	rHole := rIn * 0.45
	if rx*rHole > 0.5 && ry*rHole > 0.5 {
		addEllipseArcRad(b, cx, cy, rx*rHole, ry*rHole, 0, -2*math.Pi, true)
		b.Close()
	}
}

// buildWavePath 在[0,w]x[0,h]内构建单周期或双周期波浪带闭合路径
// 入参: b 目标路径构造器, w 宽度, h 高度, amp 波幅, shift 水平错位量, cycles 波浪周期数
func buildWavePath(b *gfxgo.PathBuilder, w, h, amp, shift float64, cycles int) {
	if cycles < 1 {
		cycles = 1
	}
	topL := math.Max(0, shift)
	topR := w + math.Min(0, shift)
	botL := math.Max(0, -shift)
	botR := w - math.Max(0, shift)
	topW := topR - topL
	botW := botR - botL
	segW := topW / float64(cycles)
	b.MoveTo(gfxgo.Pt(topL, amp))
	for i := 0; i < cycles; i++ {
		x0 := topL + float64(i)*segW
		xm := x0 + segW*0.5
		x1 := x0 + segW
		b.QuadTo(gfxgo.Pt(x0+segW*0.25, -amp*0.6), gfxgo.Pt(xm, amp))
		b.QuadTo(gfxgo.Pt(x0+segW*0.75, amp*2.6), gfxgo.Pt(x1, amp))
	}
	b.LineTo(gfxgo.Pt(botR, h-amp))
	segWB := botW / float64(cycles)
	for i := cycles - 1; i >= 0; i-- {
		x0 := botL + float64(i)*segWB
		xm := x0 + segWB*0.5
		b.QuadTo(gfxgo.Pt(x0+segWB*0.75, h+amp*0.6), gfxgo.Pt(xm, h-amp))
		b.QuadTo(gfxgo.Pt(x0+segWB*0.25, h-amp*2.6), gfxgo.Pt(x0, h-amp))
	}
	b.Close()
}

// buildArrowCalloutPath 构建全部7种块箭头标注的一体化闭合路径
// 入参: b 目标路径构造器, w 宽度, h 高度, preset 块箭头标注预设名, avs 调节手柄数值表
func buildArrowCalloutPath(b *gfxgo.PathBuilder, w, h float64, preset string, avs map[string]float64) {
	ss := math.Min(w, h)
	switch preset {
	case "rightArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 25000, 0, 100000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 25000, 0, 100000) / 100000.0
		hl := math.Min(w, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(w, ss))/100000.0)
		bw := math.Min(w-hl, w*dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0)
		cy := h * 0.5
		sh := math.Min(h, sw) * 0.5
		hh := math.Min(h, math.Max(sw, hw*2)) * 0.5
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(bw, 0))
		b.LineTo(gfxgo.Pt(bw, cy-sh))
		b.LineTo(gfxgo.Pt(w-hl, cy-sh))
		b.LineTo(gfxgo.Pt(w-hl, cy-hh))
		b.LineTo(gfxgo.Pt(w, cy))
		b.LineTo(gfxgo.Pt(w-hl, cy+hh))
		b.LineTo(gfxgo.Pt(w-hl, cy+sh))
		b.LineTo(gfxgo.Pt(bw, cy+sh))
		b.LineTo(gfxgo.Pt(bw, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "leftArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 25000, 0, 100000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 25000, 0, 100000) / 100000.0
		hl := math.Min(w, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(w, ss))/100000.0)
		bx := math.Max(hl, w*(1.0-dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0))
		cy := h * 0.5
		sh := math.Min(h, sw) * 0.5
		hh := math.Min(h, math.Max(sw, hw*2)) * 0.5
		b.MoveTo(gfxgo.Pt(bx, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(bx, h))
		b.LineTo(gfxgo.Pt(bx, cy+sh))
		b.LineTo(gfxgo.Pt(hl, cy+sh))
		b.LineTo(gfxgo.Pt(hl, cy+hh))
		b.LineTo(gfxgo.Pt(0, cy))
		b.LineTo(gfxgo.Pt(hl, cy-hh))
		b.LineTo(gfxgo.Pt(hl, cy-sh))
		b.LineTo(gfxgo.Pt(bx, cy-sh))
		b.Close()
	case "upArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 25000, 0, 100000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 25000, 0, 100000) / 100000.0
		hl := math.Min(h, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))/100000.0)
		by := math.Max(hl, h*(1.0-dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0))
		cx := w * 0.5
		sh := math.Min(w, sw) * 0.5
		hh := math.Min(w, math.Max(sw, hw*2)) * 0.5
		b.MoveTo(gfxgo.Pt(cx, 0))
		b.LineTo(gfxgo.Pt(cx+hh, hl))
		b.LineTo(gfxgo.Pt(cx+sh, hl))
		b.LineTo(gfxgo.Pt(cx+sh, by))
		b.LineTo(gfxgo.Pt(w, by))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(0, by))
		b.LineTo(gfxgo.Pt(cx-sh, by))
		b.LineTo(gfxgo.Pt(cx-sh, hl))
		b.LineTo(gfxgo.Pt(cx-hh, hl))
		b.Close()
	case "downArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 25000, 0, 100000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 25000, 0, 100000) / 100000.0
		hl := math.Min(h, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))/100000.0)
		bh := math.Min(h-hl, h*dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0)
		cx := w * 0.5
		sh := math.Min(w, sw) * 0.5
		hh := math.Min(w, math.Max(sw, hw*2)) * 0.5
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, bh))
		b.LineTo(gfxgo.Pt(cx+sh, bh))
		b.LineTo(gfxgo.Pt(cx+sh, h-hl))
		b.LineTo(gfxgo.Pt(cx+hh, h-hl))
		b.LineTo(gfxgo.Pt(cx, h))
		b.LineTo(gfxgo.Pt(cx-hh, h-hl))
		b.LineTo(gfxgo.Pt(cx-sh, h-hl))
		b.LineTo(gfxgo.Pt(cx-sh, bh))
		b.LineTo(gfxgo.Pt(0, bh))
		b.Close()
	case "leftRightArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 25000, 0, 100000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 25000, 0, 100000) / 100000.0
		hl := math.Min(w*0.5, ss*dmlAdj(avs, "adj3", 25000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		bx := math.Max(hl, w*(0.5-dmlAdj(avs, "adj4", 48123, 0, 100000)/200000.0))
		cy := h * 0.5
		sh := math.Min(h, sw) * 0.5
		hh := math.Min(h, math.Max(sw, hw*2)) * 0.5
		b.MoveTo(gfxgo.Pt(bx, 0))
		b.LineTo(gfxgo.Pt(w-bx, 0))
		b.LineTo(gfxgo.Pt(w-bx, cy-sh))
		b.LineTo(gfxgo.Pt(w-hl, cy-sh))
		b.LineTo(gfxgo.Pt(w-hl, cy-hh))
		b.LineTo(gfxgo.Pt(w, cy))
		b.LineTo(gfxgo.Pt(w-hl, cy+hh))
		b.LineTo(gfxgo.Pt(w-hl, cy+sh))
		b.LineTo(gfxgo.Pt(w-bx, cy+sh))
		b.LineTo(gfxgo.Pt(w-bx, h))
		b.LineTo(gfxgo.Pt(bx, h))
		b.LineTo(gfxgo.Pt(bx, cy+sh))
		b.LineTo(gfxgo.Pt(hl, cy+sh))
		b.LineTo(gfxgo.Pt(hl, cy+hh))
		b.LineTo(gfxgo.Pt(0, cy))
		b.LineTo(gfxgo.Pt(hl, cy-hh))
		b.LineTo(gfxgo.Pt(hl, cy-sh))
		b.LineTo(gfxgo.Pt(bx, cy-sh))
		b.Close()
	case "upDownArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 25000, 0, 100000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 25000, 0, 100000) / 100000.0
		hl := math.Min(h*0.5, ss*dmlAdj(avs, "adj3", 25000, 0, 0.5*dmlMaxAdj(h, ss))/100000.0)
		by := math.Max(hl, h*(0.5-dmlAdj(avs, "adj4", 48123, 0, 100000)/200000.0))
		cx := w * 0.5
		sh := math.Min(w, sw) * 0.5
		hh := math.Min(w, math.Max(sw, hw*2)) * 0.5
		b.MoveTo(gfxgo.Pt(cx, 0))
		b.LineTo(gfxgo.Pt(cx+hh, hl))
		b.LineTo(gfxgo.Pt(cx+sh, hl))
		b.LineTo(gfxgo.Pt(cx+sh, by))
		b.LineTo(gfxgo.Pt(w, by))
		b.LineTo(gfxgo.Pt(w, h-by))
		b.LineTo(gfxgo.Pt(cx+sh, h-by))
		b.LineTo(gfxgo.Pt(cx+sh, h-hl))
		b.LineTo(gfxgo.Pt(cx+hh, h-hl))
		b.LineTo(gfxgo.Pt(cx, h))
		b.LineTo(gfxgo.Pt(cx-hh, h-hl))
		b.LineTo(gfxgo.Pt(cx-sh, h-hl))
		b.LineTo(gfxgo.Pt(cx-sh, h-by))
		b.LineTo(gfxgo.Pt(0, h-by))
		b.LineTo(gfxgo.Pt(0, by))
		b.LineTo(gfxgo.Pt(cx-sh, by))
		b.LineTo(gfxgo.Pt(cx-sh, hl))
		b.LineTo(gfxgo.Pt(cx-hh, hl))
		b.Close()
	case "quadArrowCallout":
		sw := ss * dmlAdj(avs, "adj1", 18515, 0, 40000) / 100000.0
		hw := ss * dmlAdj(avs, "adj2", 18515, 0, 40000) / 100000.0
		hl := ss * dmlAdj(avs, "adj3", 18515, 0, 40000) / 100000.0
		box := math.Max(hl, ss*(0.5-dmlAdj(avs, "adj4", 48123, 10000, 90000)/200000.0))
		bx, by := math.Min(w*0.38, box), math.Min(h*0.38, box)
		hlx, hly := math.Min(bx, hl), math.Min(by, hl)
		cx, cy := w*0.5, h*0.5
		sh := sw * 0.5
		hh := math.Max(sh, hw)
		b.MoveTo(gfxgo.Pt(cx, 0))
		b.LineTo(gfxgo.Pt(cx+hh, hly))
		b.LineTo(gfxgo.Pt(cx+sh, hly))
		b.LineTo(gfxgo.Pt(cx+sh, by))
		b.LineTo(gfxgo.Pt(w-bx, by))
		b.LineTo(gfxgo.Pt(w-bx, cy-sh))
		b.LineTo(gfxgo.Pt(w-hlx, cy-sh))
		b.LineTo(gfxgo.Pt(w-hlx, cy-hh))
		b.LineTo(gfxgo.Pt(w, cy))
		b.LineTo(gfxgo.Pt(w-hlx, cy+hh))
		b.LineTo(gfxgo.Pt(w-hlx, cy+sh))
		b.LineTo(gfxgo.Pt(w-bx, cy+sh))
		b.LineTo(gfxgo.Pt(w-bx, h-by))
		b.LineTo(gfxgo.Pt(cx+sh, h-by))
		b.LineTo(gfxgo.Pt(cx+sh, h-hly))
		b.LineTo(gfxgo.Pt(cx+hh, h-hly))
		b.LineTo(gfxgo.Pt(cx, h))
		b.LineTo(gfxgo.Pt(cx-hh, h-hly))
		b.LineTo(gfxgo.Pt(cx-sh, h-hly))
		b.LineTo(gfxgo.Pt(cx-sh, h-by))
		b.LineTo(gfxgo.Pt(bx, h-by))
		b.LineTo(gfxgo.Pt(bx, cy+sh))
		b.LineTo(gfxgo.Pt(hlx, cy+sh))
		b.LineTo(gfxgo.Pt(hlx, cy+hh))
		b.LineTo(gfxgo.Pt(0, cy))
		b.LineTo(gfxgo.Pt(hlx, cy-hh))
		b.LineTo(gfxgo.Pt(hlx, cy-sh))
		b.LineTo(gfxgo.Pt(bx, cy-sh))
		b.LineTo(gfxgo.Pt(bx, by))
		b.LineTo(gfxgo.Pt(cx-sh, by))
		b.LineTo(gfxgo.Pt(cx-sh, hly))
		b.LineTo(gfxgo.Pt(cx-hh, hly))
		b.Close()
	}
}

// buildCircularArrowPath 构建顺时针、逆时针与双向环形弯箭头路径
// 入参: b 目标路径构造器, w 宽度, h 高度, preset 环形箭头预设名, avs 调节手柄数值表
func buildCircularArrowPath(b *gfxgo.PathBuilder, w, h float64, preset string, avs map[string]float64) {
	ss := math.Min(w, h)
	cx, cy := w*0.5, h*0.5
	thick := ss * dmlAdj(avs, "adj1", 12500, 2000, 40000) / 100000.0
	headAng := dmlAngleRad(avs, "adj2", 1142319)
	if headAng <= 0.05 {
		headAng = 0.35
	}
	ext := ss * dmlAdj(avs, "adj5", 12500, 0, 30000) / 100000.0
	orx, ory := math.Max(w*0.5-ext, thick+1), math.Max(h*0.5-ext, thick+1)
	irx, iry := math.Max(orx-thick, 1), math.Max(ory-thick, 1)
	mrx, mry := 0.5*(orx+irx), 0.5*(ory+iry)
	st := dmlAngleRad(avs, "adj3", 10800000)
	en := dmlAngleRad(avs, "adj4", 0)
	if preset == "leftCircularArrow" {
		st = dmlAngleRad(avs, "adj3", 19200000)
		en = dmlAngleRad(avs, "adj4", 10800000)
	}
	sw := dmlSweepRad(st, en)
	if preset == "leftCircularArrow" {
		bodySt := st + math.Min(headAng, sw*0.45)
		bodySw := math.Max(sw-math.Min(headAng, sw*0.45), 0.05)
		b.MoveTo(gfxgo.Pt(cx+mrx*math.Cos(st), cy+mry*math.Sin(st)))
		b.LineTo(gfxgo.Pt(cx+(orx+ext)*math.Cos(bodySt), cy+(ory+ext)*math.Sin(bodySt)))
		b.LineTo(gfxgo.Pt(cx+orx*math.Cos(bodySt), cy+ory*math.Sin(bodySt)))
		addEllipseArcRad(b, cx, cy, orx, ory, bodySt, bodySw, false)
		b.LineTo(gfxgo.Pt(cx+irx*math.Cos(en), cy+iry*math.Sin(en)))
		addEllipseArcRad(b, cx, cy, irx, iry, en, -bodySw, false)
		b.LineTo(gfxgo.Pt(cx+math.Max(irx-ext, 0)*math.Cos(bodySt), cy+math.Max(iry-ext, 0)*math.Sin(bodySt)))
		b.Close()
		return
	}
	if preset == "leftRightCircularArrow" {
		ha := math.Min(headAng, sw*0.35)
		bodySt := st + ha
		bodyEn := st + sw - ha
		bodySw := math.Max(bodyEn-bodySt, 0.05)
		b.MoveTo(gfxgo.Pt(cx+mrx*math.Cos(st), cy+mry*math.Sin(st)))
		b.LineTo(gfxgo.Pt(cx+(orx+ext)*math.Cos(bodySt), cy+(ory+ext)*math.Sin(bodySt)))
		b.LineTo(gfxgo.Pt(cx+orx*math.Cos(bodySt), cy+ory*math.Sin(bodySt)))
		addEllipseArcRad(b, cx, cy, orx, ory, bodySt, bodySw, false)
		b.LineTo(gfxgo.Pt(cx+(orx+ext)*math.Cos(bodyEn), cy+(ory+ext)*math.Sin(bodyEn)))
		b.LineTo(gfxgo.Pt(cx+mrx*math.Cos(st+sw), cy+mry*math.Sin(st+sw)))
		b.LineTo(gfxgo.Pt(cx+math.Max(irx-ext, 0)*math.Cos(bodyEn), cy+math.Max(iry-ext, 0)*math.Sin(bodyEn)))
		b.LineTo(gfxgo.Pt(cx+irx*math.Cos(bodyEn), cy+iry*math.Sin(bodyEn)))
		addEllipseArcRad(b, cx, cy, irx, iry, bodyEn, -bodySw, false)
		b.LineTo(gfxgo.Pt(cx+math.Max(irx-ext, 0)*math.Cos(bodySt), cy+math.Max(iry-ext, 0)*math.Sin(bodySt)))
		b.Close()
		return
	}
	ha := math.Min(headAng, sw*0.45)
	bodyEn := st + sw - ha
	bodySw := math.Max(bodyEn-st, 0.05)
	addEllipseArcRad(b, cx, cy, orx, ory, st, bodySw, true)
	b.LineTo(gfxgo.Pt(cx+(orx+ext)*math.Cos(bodyEn), cy+(ory+ext)*math.Sin(bodyEn)))
	b.LineTo(gfxgo.Pt(cx+mrx*math.Cos(st+sw), cy+mry*math.Sin(st+sw)))
	b.LineTo(gfxgo.Pt(cx+math.Max(irx-ext, 0)*math.Cos(bodyEn), cy+math.Max(iry-ext, 0)*math.Sin(bodyEn)))
	b.LineTo(gfxgo.Pt(cx+irx*math.Cos(bodyEn), cy+iry*math.Sin(bodyEn)))
	addEllipseArcRad(b, cx, cy, irx, iry, bodyEn, -bodySw, false)
	b.Close()
}

// buildCurvedArrowParts 构建4种3D立体卷曲弧形箭头（含背面暗面与正面主箭头）
// 入参: preset 卷曲箭头预设名, w 宽度, h 高度, avs 调节手柄数值表
// 返回: []dmlGeomPathPart 多子路径几何片段切片
func buildCurvedArrowParts(preset string, w, h float64, avs map[string]float64) []dmlGeomPathPart {
	ss := math.Min(w, h)
	t := math.Min(ss*0.4, ss*dmlAdj(avs, "adj1", 25000, 5000, 50000)/100000.0)
	hw := math.Min(ss*0.6, ss*dmlAdj(avs, "adj2", 50000, 10000, 80000)/100000.0)
	hl := math.Min(ss*0.45, ss*dmlAdj(avs, "adj3", 25000, 5000, 50000)/100000.0)
	var backB, frontB gfxgo.PathBuilder
	switch preset {
	case "curvedRightArrow":
		rx := w * 0.85
		ry := (h - t*0.4) * 0.5
		backB.MoveTo(gfxgo.Pt(rx, 0))
		addEllipseArcRad(&backB, rx, ry, rx, ry, -math.Pi*0.5, -math.Pi*0.5, false)
		backB.LineTo(gfxgo.Pt(0, ry+t))
		addEllipseArcRad(&backB, rx, ry+t, rx, math.Max(ry-t*0.2, 1), math.Pi, math.Pi*0.5, false)
		backB.Close()
		ay := h - hw*0.5
		frontB.MoveTo(gfxgo.Pt(0, ry))
		addEllipseArcRad(&frontB, rx-hl, ry, rx-hl, math.Max(ay-ry, 1), math.Pi, -math.Pi*0.5, false)
		frontB.LineTo(gfxgo.Pt(w-hl, ay+hw*0.5))
		frontB.LineTo(gfxgo.Pt(w, ay))
		frontB.LineTo(gfxgo.Pt(w-hl, ay-hw*0.5))
		frontB.LineTo(gfxgo.Pt(w-hl, ay-t*0.5))
		addEllipseArcRad(&frontB, rx-hl, ry, rx-hl, math.Max(ay-t*0.5-ry, 1), math.Pi*0.5, math.Pi*0.5, false)
		frontB.Close()
	case "curvedLeftArrow":
		parts := buildCurvedArrowParts("curvedRightArrow", w, h, avs)
		flip := gfxgo.Translate(w, 0).Mul(gfxgo.Scale(-1, 1))
		for i := range parts {
			parts[i].Path = parts[i].Path.Transform(flip)
		}
		return parts
	case "curvedDownArrow":
		parts := buildCurvedArrowParts("curvedRightArrow", h, w, avs)
		rot := gfxgo.Translate(w, 0).Mul(gfxgo.Rotate(math.Pi * 0.5))
		for i := range parts {
			parts[i].Path = parts[i].Path.Transform(rot)
		}
		return parts
	case "curvedUpArrow":
		parts := buildCurvedArrowParts("curvedRightArrow", h, w, avs)
		rot := gfxgo.Translate(0, h).Mul(gfxgo.Rotate(-math.Pi * 0.5))
		for i := range parts {
			parts[i].Path = parts[i].Path.Transform(rot)
		}
		return parts
	}
	return []dmlGeomPathPart{
		{Path: backB.Build(), FillMode: "darkenLess", Stroke: true},
		{Path: frontB.Build(), FillMode: "norm", Stroke: true},
	}
}

// buildRibbonParts 构建5种带立体折角阴影的丝带横幅多子路径几何
// 入参: preset 丝带横幅预设名, w 宽度, h 高度, avs 调节手柄数值表
// 返回: []dmlGeomPathPart 多子路径几何片段切片
func buildRibbonParts(preset string, w, h float64, avs map[string]float64) []dmlGeomPathPart {
	switch preset {
	case "ribbon", "ribbon2":
		bh := h * dmlAdj(avs, "adj1", 50000, 15000, 85000) / 100000.0
		bw := w * dmlAdj(avs, "adj2", 50000, 20000, 80000) / 100000.0
		xL := 0.5 * (w - bw)
		xR := w - xL
		fold := math.Min(xL*0.4, w*0.08)
		foldY := h - bh
		var wingB, foldB, bodyB gfxgo.PathBuilder
		if preset == "ribbon" {
			wingB.MoveTo(gfxgo.Pt(0, 0))
			wingB.LineTo(gfxgo.Pt(xL+fold, 0))
			wingB.LineTo(gfxgo.Pt(xL+fold, bh))
			wingB.LineTo(gfxgo.Pt(0, bh))
			wingB.LineTo(gfxgo.Pt(xL*0.45, bh*0.5))
			wingB.Close()
			wingB.MoveTo(gfxgo.Pt(w, 0))
			wingB.LineTo(gfxgo.Pt(xR-fold, 0))
			wingB.LineTo(gfxgo.Pt(xR-fold, bh))
			wingB.LineTo(gfxgo.Pt(w, bh))
			wingB.LineTo(gfxgo.Pt(w-xL*0.45, bh*0.5))
			wingB.Close()
			foldB.MoveTo(gfxgo.Pt(xL, foldY))
			foldB.LineTo(gfxgo.Pt(xL+fold, bh))
			foldB.LineTo(gfxgo.Pt(xL+fold, foldY))
			foldB.Close()
			foldB.MoveTo(gfxgo.Pt(xR, foldY))
			foldB.LineTo(gfxgo.Pt(xR-fold, bh))
			foldB.LineTo(gfxgo.Pt(xR-fold, foldY))
			foldB.Close()
			bodyB.AddRect(gfxgo.RectXYWH(xL, foldY, bw, bh))
		} else {
			wingB.MoveTo(gfxgo.Pt(0, foldY))
			wingB.LineTo(gfxgo.Pt(xL+fold, foldY))
			wingB.LineTo(gfxgo.Pt(xL+fold, h))
			wingB.LineTo(gfxgo.Pt(0, h))
			wingB.LineTo(gfxgo.Pt(xL*0.45, foldY+bh*0.5))
			wingB.Close()
			wingB.MoveTo(gfxgo.Pt(w, foldY))
			wingB.LineTo(gfxgo.Pt(xR-fold, foldY))
			wingB.LineTo(gfxgo.Pt(xR-fold, h))
			wingB.LineTo(gfxgo.Pt(w, h))
			wingB.LineTo(gfxgo.Pt(w-xL*0.45, foldY+bh*0.5))
			wingB.Close()
			foldB.MoveTo(gfxgo.Pt(xL, bh))
			foldB.LineTo(gfxgo.Pt(xL+fold, foldY))
			foldB.LineTo(gfxgo.Pt(xL+fold, bh))
			foldB.Close()
			foldB.MoveTo(gfxgo.Pt(xR, bh))
			foldB.LineTo(gfxgo.Pt(xR-fold, foldY))
			foldB.LineTo(gfxgo.Pt(xR-fold, bh))
			foldB.Close()
			bodyB.AddRect(gfxgo.RectXYWH(xL, 0, bw, bh))
		}
		return []dmlGeomPathPart{
			{Path: wingB.Build(), FillMode: "norm", Stroke: true},
			{Path: foldB.Build(), FillMode: "darkenLess", Stroke: true},
			{Path: bodyB.Build(), FillMode: "norm", Stroke: true},
		}
	case "ellipseRibbon", "ellipseRibbon2":
		bw := w * dmlAdj(avs, "adj1", 25000, 10000, 45000) / 100000.0
		bh := h * dmlAdj(avs, "adj2", 50000, 20000, 75000) / 100000.0
		arch := h * dmlAdj(avs, "adj3", 12500, 0, 35000) / 100000.0
		xL, xR := bw, w-bw
		fold := bw * 0.28
		var wingB, foldB, bodyB gfxgo.PathBuilder
		wingB.MoveTo(gfxgo.Pt(0, h*0.18))
		wingB.LineTo(gfxgo.Pt(xL+fold, h*0.24))
		wingB.LineTo(gfxgo.Pt(xL+fold, h*0.24+bh*0.7))
		wingB.LineTo(gfxgo.Pt(0, h*0.18+bh*0.7))
		wingB.LineTo(gfxgo.Pt(bw*0.35, h*0.18+bh*0.35))
		wingB.Close()
		wingB.MoveTo(gfxgo.Pt(w, h*0.18))
		wingB.LineTo(gfxgo.Pt(xR-fold, h*0.24))
		wingB.LineTo(gfxgo.Pt(xR-fold, h*0.24+bh*0.7))
		wingB.LineTo(gfxgo.Pt(w, h*0.18+bh*0.7))
		wingB.LineTo(gfxgo.Pt(w-bw*0.35, h*0.18+bh*0.35))
		wingB.Close()
		foldB.MoveTo(gfxgo.Pt(xL, h*0.32))
		foldB.LineTo(gfxgo.Pt(xL+fold, h*0.24))
		foldB.LineTo(gfxgo.Pt(xL+fold, h*0.38))
		foldB.Close()
		foldB.MoveTo(gfxgo.Pt(xR, h*0.32))
		foldB.LineTo(gfxgo.Pt(xR-fold, h*0.24))
		foldB.LineTo(gfxgo.Pt(xR-fold, h*0.38))
		foldB.Close()
		yTop := h - bh - arch
		bodyB.MoveTo(gfxgo.Pt(xL, yTop+arch))
		bodyB.QuadTo(gfxgo.Pt(w*0.5, yTop-arch), gfxgo.Pt(xR, yTop+arch))
		bodyB.LineTo(gfxgo.Pt(xR, h))
		bodyB.QuadTo(gfxgo.Pt(w*0.5, h-arch*2), gfxgo.Pt(xL, h))
		bodyB.Close()
		parts := []dmlGeomPathPart{
			{Path: wingB.Build(), FillMode: "norm", Stroke: true},
			{Path: foldB.Build(), FillMode: "darkenLess", Stroke: true},
			{Path: bodyB.Build(), FillMode: "norm", Stroke: true},
		}
		if preset == "ellipseRibbon2" {
			flip := gfxgo.Translate(0, h).Mul(gfxgo.Scale(1, -1))
			for i := range parts {
				parts[i].Path = parts[i].Path.Transform(flip)
			}
		}
		return parts
	default:
		bh := h * dmlAdj(avs, "adj1", 50000, 15000, 80000) / 100000.0
		bw := w * dmlAdj(avs, "adj2", 50000, 20000, 80000) / 100000.0
		xL, xR := 0.5*(w-bw), w-0.5*(w-bw)
		var backB, frontB gfxgo.PathBuilder
		backB.MoveTo(gfxgo.Pt(0, h*0.5))
		backB.LineTo(gfxgo.Pt(xL, 0))
		backB.LineTo(gfxgo.Pt(xL, h))
		backB.Close()
		backB.MoveTo(gfxgo.Pt(w, h*0.5))
		backB.LineTo(gfxgo.Pt(xR, 0))
		backB.LineTo(gfxgo.Pt(xR, h))
		backB.Close()
		frontB.AddRect(gfxgo.RectXYWH(xL, 0.5*(h-bh), bw, bh))
		return []dmlGeomPathPart{
			{Path: backB.Build(), FillMode: "darkenLess", Stroke: true},
			{Path: frontB.Build(), FillMode: "norm", Stroke: true},
		}
	}
}

// buildScrollParts 构建竖卷轴与横卷轴带卷筒明暗的多子路径几何
// 入参: vertical 是否为竖卷轴, w 宽度, h 高度, avs 调节手柄数值表
// 返回: []dmlGeomPathPart 多子路径几何片段切片
func buildScrollParts(vertical bool, w, h float64, avs map[string]float64) []dmlGeomPathPart {
	if !vertical {
		parts := buildScrollParts(true, h, w, avs)
		m := gfxgo.Translate(0, h).Mul(gfxgo.Rotate(-math.Pi * 0.5))
		for i := range parts {
			parts[i].Path = parts[i].Path.Transform(m)
		}
		return parts
	}
	ss := math.Min(w, h)
	r := math.Min(math.Min(w*0.2, h*0.2), ss*dmlAdj(avs, "adj", 12500, 2000, 25000)/100000.0)
	var bodyB, darkB, curlB gfxgo.PathBuilder
	bodyB.MoveTo(gfxgo.Pt(r, 0))
	bodyB.LineTo(gfxgo.Pt(w-r, 0))
	addEllipseArcRad(&bodyB, w-r, r, r, r, -math.Pi*0.5, math.Pi*0.5, false)
	bodyB.LineTo(gfxgo.Pt(w-r*2, r*2))
	bodyB.LineTo(gfxgo.Pt(w-r*2, h-r))
	addEllipseArcRad(&bodyB, w-r*3, h-r, r, r, 0, math.Pi*0.5, false)
	bodyB.LineTo(gfxgo.Pt(r, h))
	addEllipseArcRad(&bodyB, r, h-r, r, r, math.Pi*0.5, math.Pi*0.5, false)
	bodyB.LineTo(gfxgo.Pt(r*2, h-r*2))
	bodyB.LineTo(gfxgo.Pt(r*2, r))
	addEllipseArcRad(&bodyB, r, r, r, r, 0, -math.Pi*0.5, false)
	bodyB.Close()
	darkB.AddEllipse(gfxgo.Pt(w-r, r), r, r)
	darkB.AddRect(gfxgo.RectXYWH(r, h-r*2, math.Max(w-r*4, 0), r*2))
	curlB.AddEllipse(gfxgo.Pt(r, h-r), r, r)
	return []dmlGeomPathPart{
		{Path: bodyB.Build(), FillMode: "norm", Stroke: true},
		{Path: darkB.Build(), FillMode: "darkenLess", Stroke: true},
		{Path: curlB.Build(), FillMode: "lightenLess", Stroke: true},
	}
}

// buildLineCalloutParts 构建全部12种线型标注（无框/有框/带重音线×1~3段折引线）
// 入参: w 宽度, h 高度, avs 调节手柄数值表, segs 引线折段数(1..3), accent 是否绘制重音竖线, border 文本框是否描边
// 返回: []dmlGeomPathPart 多子路径几何片段切片
func buildLineCalloutParts(w, h float64, avs map[string]float64, segs int, accent, border bool) []dmlGeomPathPart {
	var boxB gfxgo.PathBuilder
	boxB.AddRect(gfxgo.RectXYWH(0, 0, w, h))
	y1 := h * dmlAdjUnclamped(avs, "adj1", 18750) / 100000.0
	x1 := w * dmlAdjUnclamped(avs, "adj2", -8333) / 100000.0
	y2 := h * dmlAdjUnclamped(avs, "adj3", 112500) / 100000.0
	x2 := w * dmlAdjUnclamped(avs, "adj4", -38333) / 100000.0
	var lineB gfxgo.PathBuilder
	if accent {
		ax := 0.0
		if x1 > w*0.5 {
			ax = w
		}
		lineB.MoveTo(gfxgo.Pt(ax, 0))
		lineB.LineTo(gfxgo.Pt(ax, h))
	}
	lineB.MoveTo(gfxgo.Pt(x1, y1))
	lineB.LineTo(gfxgo.Pt(x2, y2))
	if segs >= 2 {
		y3 := h * dmlAdjUnclamped(avs, "adj5", 112500) / 100000.0
		x3 := w * dmlAdjUnclamped(avs, "adj6", -60000) / 100000.0
		lineB.LineTo(gfxgo.Pt(x3, y3))
	}
	if segs >= 3 {
		y4 := h * dmlAdjUnclamped(avs, "adj7", 125000) / 100000.0
		x4 := w * dmlAdjUnclamped(avs, "adj8", -83333) / 100000.0
		lineB.LineTo(gfxgo.Pt(x4, y4))
	}
	return []dmlGeomPathPart{
		{Path: boxB.Build(), FillMode: "norm", Stroke: border},
		{Path: lineB.Build(), FillMode: "none", Stroke: true},
	}
}

// buildBevelFrameParts 构建五面立体斜面底座多子路径几何供bevel与动作按钮复用
// 入参: w 宽度, h 高度, t 斜面边框厚度
// 返回: []dmlGeomPathPart 五面立体斜面几何片段切片
func buildBevelFrameParts(w, h, t float64) []dmlGeomPathPart {
	if w <= 2*t || h <= 2*t || t <= 0 {
		var fb gfxgo.PathBuilder
		fb.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		return singleGeomPart(fb.Build(), "norm", true)
	}
	var topB, leftB, rightB, botB, centerB gfxgo.PathBuilder
	topB.MoveTo(gfxgo.Pt(0, 0))
	topB.LineTo(gfxgo.Pt(w, 0))
	topB.LineTo(gfxgo.Pt(w-t, t))
	topB.LineTo(gfxgo.Pt(t, t))
	topB.Close()
	leftB.MoveTo(gfxgo.Pt(0, 0))
	leftB.LineTo(gfxgo.Pt(t, t))
	leftB.LineTo(gfxgo.Pt(t, h-t))
	leftB.LineTo(gfxgo.Pt(0, h))
	leftB.Close()
	rightB.MoveTo(gfxgo.Pt(w, 0))
	rightB.LineTo(gfxgo.Pt(w, h))
	rightB.LineTo(gfxgo.Pt(w-t, h-t))
	rightB.LineTo(gfxgo.Pt(w-t, t))
	rightB.Close()
	botB.MoveTo(gfxgo.Pt(t, h-t))
	botB.LineTo(gfxgo.Pt(w-t, h-t))
	botB.LineTo(gfxgo.Pt(w, h))
	botB.LineTo(gfxgo.Pt(0, h))
	botB.Close()
	centerB.AddRect(gfxgo.RectXYWH(t, t, w-2*t, h-2*t))
	return []dmlGeomPathPart{
		{Path: centerB.Build(), FillMode: "norm", Stroke: true},
		{Path: topB.Build(), FillMode: "lighten", Stroke: true},
		{Path: leftB.Build(), FillMode: "lightenLess", Stroke: true},
		{Path: rightB.Build(), FillMode: "darkenLess", Stroke: true},
		{Path: botB.Build(), FillMode: "darken", Stroke: true},
	}
}

// buildActionButtonParts 构建全部12种ECMA-376斜面动作按钮及中央高精度矢量图标
// 入参: preset 动作按钮预设名, w 宽度, h 高度, avs 调节手柄数值表
// 返回: []dmlGeomPathPart 多子路径几何片段切片
func buildActionButtonParts(preset string, w, h float64, avs map[string]float64) []dmlGeomPathPart {
	ss := math.Min(w, h)
	t := ss * dmlAdj(avs, "adj", 12500, 0, 35000) / 100000.0
	parts := buildBevelFrameParts(w, h, t)
	if preset == "actionButtonBlank" {
		return parts
	}
	cx, cy := w*0.5, h*0.5
	s := math.Max(ss-2*t, ss*0.25) * 0.65
	x0, y0 := cx-s*0.5, cy-s*0.5
	var icon gfxgo.PathBuilder
	var extraStroke gfxgo.PathBuilder
	switch preset {
	case "actionButtonHome":
		icon.MoveTo(gfxgo.Pt(cx, y0))
		icon.LineTo(gfxgo.Pt(x0+s, y0+s*0.48))
		icon.LineTo(gfxgo.Pt(x0+s*0.84, y0+s*0.48))
		icon.LineTo(gfxgo.Pt(x0+s*0.84, y0+s))
		icon.LineTo(gfxgo.Pt(x0+s*0.60, y0+s))
		icon.LineTo(gfxgo.Pt(x0+s*0.60, y0+s*0.66))
		icon.LineTo(gfxgo.Pt(x0+s*0.40, y0+s*0.66))
		icon.LineTo(gfxgo.Pt(x0+s*0.40, y0+s))
		icon.LineTo(gfxgo.Pt(x0+s*0.16, y0+s))
		icon.LineTo(gfxgo.Pt(x0+s*0.16, y0+s*0.48))
		icon.LineTo(gfxgo.Pt(x0, y0+s*0.48))
		icon.Close()
	case "actionButtonHelp":
		icon.MoveTo(gfxgo.Pt(x0+s*0.22, y0+s*0.32))
		icon.CubicTo(gfxgo.Pt(x0+s*0.22, y0+s*0.04), gfxgo.Pt(x0+s*0.78, y0+s*0.04), gfxgo.Pt(x0+s*0.78, y0+s*0.30))
		icon.CubicTo(gfxgo.Pt(x0+s*0.78, y0+s*0.48), gfxgo.Pt(x0+s*0.56, y0+s*0.52), gfxgo.Pt(x0+s*0.56, y0+s*0.68))
		icon.LineTo(gfxgo.Pt(x0+s*0.44, y0+s*0.68))
		icon.CubicTo(gfxgo.Pt(x0+s*0.44, y0+s*0.46), gfxgo.Pt(x0+s*0.64, y0+s*0.44), gfxgo.Pt(x0+s*0.64, y0+s*0.30))
		icon.CubicTo(gfxgo.Pt(x0+s*0.64, y0+s*0.18), gfxgo.Pt(x0+s*0.36, y0+s*0.18), gfxgo.Pt(x0+s*0.36, y0+s*0.32))
		icon.Close()
		icon.AddCircle(gfxgo.Pt(cx, y0+s*0.86), s*0.09)
	case "actionButtonInformation":
		icon.AddCircle(gfxgo.Pt(cx, cy), s*0.46)
		addEllipseArcRad(&icon, cx, cy, s*0.36, s*0.36, 0, -2*math.Pi, true)
		icon.Close()
		icon.AddCircle(gfxgo.Pt(cx, y0+s*0.29), s*0.07)
		icon.AddRect(gfxgo.RectXYWH(cx-s*0.06, y0+s*0.42, s*0.12, s*0.32))
	case "actionButtonForwardNext":
		icon.MoveTo(gfxgo.Pt(x0+s*0.22, y0+s*0.10))
		icon.LineTo(gfxgo.Pt(x0+s*0.86, cy))
		icon.LineTo(gfxgo.Pt(x0+s*0.22, y0+s*0.90))
		icon.Close()
	case "actionButtonBackPrevious":
		icon.MoveTo(gfxgo.Pt(x0+s*0.78, y0+s*0.10))
		icon.LineTo(gfxgo.Pt(x0+s*0.78, y0+s*0.90))
		icon.LineTo(gfxgo.Pt(x0+s*0.14, cy))
		icon.Close()
	case "actionButtonEnd":
		icon.MoveTo(gfxgo.Pt(x0+s*0.14, y0+s*0.12))
		icon.LineTo(gfxgo.Pt(x0+s*0.68, cy))
		icon.LineTo(gfxgo.Pt(x0+s*0.14, y0+s*0.88))
		icon.Close()
		icon.AddRect(gfxgo.RectXYWH(x0+s*0.72, y0+s*0.12, s*0.14, s*0.76))
	case "actionButtonBeginning":
		icon.AddRect(gfxgo.RectXYWH(x0+s*0.14, y0+s*0.12, s*0.14, s*0.76))
		icon.MoveTo(gfxgo.Pt(x0+s*0.86, y0+s*0.12))
		icon.LineTo(gfxgo.Pt(x0+s*0.86, y0+s*0.88))
		icon.LineTo(gfxgo.Pt(x0+s*0.32, cy))
		icon.Close()
	case "actionButtonReturn":
		icon.MoveTo(gfxgo.Pt(x0+s*0.72, y0+s*0.14))
		icon.LineTo(gfxgo.Pt(x0+s*0.88, y0+s*0.14))
		icon.LineTo(gfxgo.Pt(x0+s*0.88, y0+s*0.62))
		icon.CubicTo(gfxgo.Pt(x0+s*0.88, y0+s*0.92), gfxgo.Pt(x0+s*0.20, y0+s*0.92), gfxgo.Pt(x0+s*0.20, y0+s*0.62))
		icon.LineTo(gfxgo.Pt(x0+s*0.20, y0+s*0.44))
		icon.LineTo(gfxgo.Pt(x0+s*0.06, y0+s*0.44))
		icon.LineTo(gfxgo.Pt(x0+s*0.28, y0+s*0.16))
		icon.LineTo(gfxgo.Pt(x0+s*0.50, y0+s*0.44))
		icon.LineTo(gfxgo.Pt(x0+s*0.36, y0+s*0.44))
		icon.LineTo(gfxgo.Pt(x0+s*0.36, y0+s*0.62))
		icon.CubicTo(gfxgo.Pt(x0+s*0.36, y0+s*0.74), gfxgo.Pt(x0+s*0.72, y0+s*0.74), gfxgo.Pt(x0+s*0.72, y0+s*0.62))
		icon.Close()
	case "actionButtonDocument":
		d := s * 0.24
		icon.MoveTo(gfxgo.Pt(x0+s*0.18, y0+s*0.08))
		icon.LineTo(gfxgo.Pt(x0+s*0.82-d, y0+s*0.08))
		icon.LineTo(gfxgo.Pt(x0+s*0.82, y0+s*0.08+d))
		icon.LineTo(gfxgo.Pt(x0+s*0.82, y0+s*0.92))
		icon.LineTo(gfxgo.Pt(x0+s*0.18, y0+s*0.92))
		icon.Close()
		extraStroke.MoveTo(gfxgo.Pt(x0+s*0.82-d, y0+s*0.08))
		extraStroke.LineTo(gfxgo.Pt(x0+s*0.82-d, y0+s*0.08+d))
		extraStroke.LineTo(gfxgo.Pt(x0+s*0.82, y0+s*0.08+d))
	case "actionButtonSound":
		icon.MoveTo(gfxgo.Pt(x0+s*0.08, y0+s*0.36))
		icon.LineTo(gfxgo.Pt(x0+s*0.30, y0+s*0.36))
		icon.LineTo(gfxgo.Pt(x0+s*0.58, y0+s*0.12))
		icon.LineTo(gfxgo.Pt(x0+s*0.58, y0+s*0.88))
		icon.LineTo(gfxgo.Pt(x0+s*0.30, y0+s*0.64))
		icon.LineTo(gfxgo.Pt(x0+s*0.08, y0+s*0.64))
		icon.Close()
		extraStroke.MoveTo(gfxgo.Pt(x0+s*0.70, y0+s*0.34))
		extraStroke.LineTo(gfxgo.Pt(x0+s*0.90, y0+s*0.24))
		extraStroke.MoveTo(gfxgo.Pt(x0+s*0.70, cy))
		extraStroke.LineTo(gfxgo.Pt(x0+s*0.94, cy))
		extraStroke.MoveTo(gfxgo.Pt(x0+s*0.70, y0+s*0.66))
		extraStroke.LineTo(gfxgo.Pt(x0+s*0.90, y0+s*0.76))
	case "actionButtonMovie":
		icon.AddRect(gfxgo.RectXYWH(x0+s*0.24, y0+s*0.38, s*0.56, s*0.42))
		icon.AddCircle(gfxgo.Pt(x0+s*0.38, y0+s*0.24), s*0.13)
		icon.AddCircle(gfxgo.Pt(x0+s*0.66, y0+s*0.24), s*0.13)
		icon.MoveTo(gfxgo.Pt(x0+s*0.24, y0+s*0.50))
		icon.LineTo(gfxgo.Pt(x0+s*0.06, y0+s*0.40))
		icon.LineTo(gfxgo.Pt(x0+s*0.06, y0+s*0.78))
		icon.LineTo(gfxgo.Pt(x0+s*0.24, y0+s*0.68))
		icon.Close()
	}
	if p := icon.Build(); !p.Empty() {
		parts = append(parts, dmlGeomPathPart{Path: p, FillMode: "darken", Stroke: true})
	}
	if p := extraStroke.Build(); !p.Empty() {
		parts = append(parts, dmlGeomPathPart{Path: p, FillMode: "none", Stroke: true})
	}
	return parts
}

// buildFlowChartParts 构建全部29种ECMA-376流程图形状的多子路径几何
// 入参: preset 流程图预设名, w 宽度, h 高度
// 返回: []dmlGeomPathPart 多子路径几何片段切片, bool 是否匹配已知流程图预设
func buildFlowChartParts(preset string, w, h float64) ([]dmlGeomPathPart, bool) {
	ss := math.Min(w, h)
	var b gfxgo.PathBuilder
	switch preset {
	case "flowChartProcess":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartAlternateProcess":
		r := ss * 0.16667
		b.AddRoundRect(gfxgo.RectXYWH(0, 0, w, h), r, r)
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartDecision":
		b.MoveTo(gfxgo.Pt(w*0.5, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.LineTo(gfxgo.Pt(0, h*0.5))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartInputOutput":
		dx := w * 0.2
		b.MoveTo(gfxgo.Pt(dx, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartPredefinedProcess":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(w*0.125, 0))
		ln.LineTo(gfxgo.Pt(w*0.125, h))
		ln.MoveTo(gfxgo.Pt(w*0.875, 0))
		ln.LineTo(gfxgo.Pt(w*0.875, h))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartInternalStorage":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(w*0.125, 0))
		ln.LineTo(gfxgo.Pt(w*0.125, h))
		ln.MoveTo(gfxgo.Pt(0, h*0.125))
		ln.LineTo(gfxgo.Pt(w, h*0.125))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartDocument":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h*0.82))
		b.CubicTo(gfxgo.Pt(w*0.72, h*0.66), gfxgo.Pt(w*0.32, h*1.08), gfxgo.Pt(0, h*0.88))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartMultidocument":
		docAt := func(x0, y0, dw, dh float64) gfxgo.Path {
			var db gfxgo.PathBuilder
			db.MoveTo(gfxgo.Pt(x0, y0))
			db.LineTo(gfxgo.Pt(x0+dw, y0))
			db.LineTo(gfxgo.Pt(x0+dw, y0+dh*0.82))
			db.CubicTo(gfxgo.Pt(x0+dw*0.72, y0+dh*0.66), gfxgo.Pt(x0+dw*0.32, y0+dh*1.08), gfxgo.Pt(x0, y0+dh*0.88))
			db.Close()
			return db.Build()
		}
		dw, dh := w*0.84, h*0.84
		return []dmlGeomPathPart{
			{Path: docAt(w*0.16, 0, dw, dh), FillMode: "norm", Stroke: true},
			{Path: docAt(w*0.08, h*0.08, dw, dh), FillMode: "norm", Stroke: true},
			{Path: docAt(0, h*0.16, dw, dh), FillMode: "norm", Stroke: true},
		}, true
	case "flowChartTerminator":
		r := math.Min(w*0.5, h*0.5)
		b.AddRoundRect(gfxgo.RectXYWH(0, 0, w, h), r, r)
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartPreparation":
		dx := w * 0.2
		b.MoveTo(gfxgo.Pt(dx, 0))
		b.LineTo(gfxgo.Pt(w-dx, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.LineTo(gfxgo.Pt(dx, h))
		b.LineTo(gfxgo.Pt(0, h*0.5))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartManualInput":
		b.MoveTo(gfxgo.Pt(0, h*0.2))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartManualOperation":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w*0.8, h))
		b.LineTo(gfxgo.Pt(w*0.2, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartConnector":
		b.AddEllipse(gfxgo.Pt(w*0.5, h*0.5), w*0.5, h*0.5)
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartOffpageConnector":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h*0.8))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.LineTo(gfxgo.Pt(0, h*0.8))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartPunchedCard":
		b.MoveTo(gfxgo.Pt(w*0.2, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(0, h*0.2))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartPunchedTape":
		buildWavePath(&b, w, h, h*0.12, 0, 1)
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartSummingJunction":
		cx, cy, rx, ry := w*0.5, h*0.5, w*0.5, h*0.5
		b.AddEllipse(gfxgo.Pt(cx, cy), rx, ry)
		d := math.Sqrt2 * 0.5
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(cx-rx*d, cy-ry*d))
		ln.LineTo(gfxgo.Pt(cx+rx*d, cy+ry*d))
		ln.MoveTo(gfxgo.Pt(cx+rx*d, cy-ry*d))
		ln.LineTo(gfxgo.Pt(cx-rx*d, cy+ry*d))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartOr":
		cx, cy := w*0.5, h*0.5
		b.AddEllipse(gfxgo.Pt(cx, cy), w*0.5, h*0.5)
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(cx, 0))
		ln.LineTo(gfxgo.Pt(cx, h))
		ln.MoveTo(gfxgo.Pt(0, cy))
		ln.LineTo(gfxgo.Pt(w, cy))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartCollate":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(w, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartSort":
		b.MoveTo(gfxgo.Pt(w*0.5, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.LineTo(gfxgo.Pt(0, h*0.5))
		b.Close()
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(0, h*0.5))
		ln.LineTo(gfxgo.Pt(w, h*0.5))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartExtract":
		b.MoveTo(gfxgo.Pt(w*0.5, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartMerge":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartOfflineStorage":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.Close()
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(w*0.4, h*0.8))
		ln.LineTo(gfxgo.Pt(w*0.6, h*0.8))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartOnlineStorage":
		rx := w * 0.16667
		b.MoveTo(gfxgo.Pt(rx, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		addEllipseArcRad(&b, w, h*0.5, rx, h*0.5, -math.Pi*0.5, -math.Pi, false)
		b.LineTo(gfxgo.Pt(rx, h))
		addEllipseArcRad(&b, rx, h*0.5, rx, h*0.5, math.Pi*0.5, math.Pi, false)
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartDelay":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w*0.5, 0))
		addEllipseArcRad(&b, w*0.5, h*0.5, w*0.5, h*0.5, -math.Pi*0.5, math.Pi, false)
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	case "flowChartMagneticTape":
		cx, cy, rx, ry := w*0.5, h*0.5, w*0.5, h*0.5
		b.AddEllipse(gfxgo.Pt(cx, cy), rx, ry)
		var tail gfxgo.PathBuilder
		tail.MoveTo(gfxgo.Pt(cx, h))
		tail.LineTo(gfxgo.Pt(w, h))
		tail.LineTo(gfxgo.Pt(w, h*0.84))
		tail.LineTo(gfxgo.Pt(w*0.84, h*0.84))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: tail.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartMagneticDisk":
		ry := h * 0.16667
		b.MoveTo(gfxgo.Pt(0, ry))
		addEllipseArcRad(&b, w*0.5, ry, w*0.5, ry, math.Pi, math.Pi, false)
		b.LineTo(gfxgo.Pt(w, h-ry))
		addEllipseArcRad(&b, w*0.5, h-ry, w*0.5, ry, 0, math.Pi, false)
		b.Close()
		var topB, linesB gfxgo.PathBuilder
		topB.AddEllipse(gfxgo.Pt(w*0.5, ry), w*0.5, ry)
		addEllipseArcRad(&linesB, w*0.5, ry*1.6, w*0.5, ry, 0, math.Pi, true)
		addEllipseArcRad(&linesB, w*0.5, ry*2.2, w*0.5, ry, 0, math.Pi, true)
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: topB.Build(), FillMode: "lightenLess", Stroke: true},
			{Path: linesB.Build(), FillMode: "none", Stroke: true},
		}, true
	case "flowChartMagneticDrum":
		rx := w * 0.16667
		b.MoveTo(gfxgo.Pt(rx, 0))
		b.LineTo(gfxgo.Pt(w-rx, 0))
		addEllipseArcRad(&b, w-rx, h*0.5, rx, h*0.5, -math.Pi*0.5, math.Pi, false)
		b.LineTo(gfxgo.Pt(rx, h))
		addEllipseArcRad(&b, rx, h*0.5, rx, h*0.5, math.Pi*0.5, math.Pi, false)
		b.Close()
		var capB gfxgo.PathBuilder
		capB.AddEllipse(gfxgo.Pt(w-rx, h*0.5), rx, h*0.5)
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: capB.Build(), FillMode: "lightenLess", Stroke: true},
		}, true
	case "flowChartDisplay":
		rx := w * 0.16667
		b.MoveTo(gfxgo.Pt(0, h*0.5))
		b.LineTo(gfxgo.Pt(rx, 0))
		b.LineTo(gfxgo.Pt(w-rx, 0))
		addEllipseArcRad(&b, w-rx, h*0.5, rx, h*0.5, -math.Pi*0.5, math.Pi, false)
		b.LineTo(gfxgo.Pt(rx, h))
		b.Close()
		return singleGeomPart(b.Build(), "norm", true), true
	}
	return nil, false
}

// buildMathShapePath 构建全部6种ECMA-376数学运算符号闭合路径
// 入参: preset 数学符号预设名, w 宽度, h 高度, avs 调节手柄数值表
// 返回: gfxgo.Path 数学符号路径, bool 是否匹配已知数学符号预设
func buildMathShapePath(preset string, w, h float64, avs map[string]float64) (gfxgo.Path, bool) {
	ss := math.Min(w, h)
	var b gfxgo.PathBuilder
	switch preset {
	case "mathPlus":
		t := math.Min(ss*0.9, ss*dmlAdj(avs, "adj1", 23520, 5000, 90000)/100000.0)
		cx, cy := w*0.5, h*0.5
		ht := t * 0.5
		lenX, lenY := w*0.36, h*0.36
		b.MoveTo(gfxgo.Pt(cx-ht, cy-lenY))
		b.LineTo(gfxgo.Pt(cx+ht, cy-lenY))
		b.LineTo(gfxgo.Pt(cx+ht, cy-ht))
		b.LineTo(gfxgo.Pt(cx+lenX, cy-ht))
		b.LineTo(gfxgo.Pt(cx+lenX, cy+ht))
		b.LineTo(gfxgo.Pt(cx+ht, cy+ht))
		b.LineTo(gfxgo.Pt(cx+ht, cy+lenY))
		b.LineTo(gfxgo.Pt(cx-ht, cy+lenY))
		b.LineTo(gfxgo.Pt(cx-ht, cy+ht))
		b.LineTo(gfxgo.Pt(cx-lenX, cy+ht))
		b.LineTo(gfxgo.Pt(cx-lenX, cy-ht))
		b.LineTo(gfxgo.Pt(cx-ht, cy-ht))
		b.Close()
		return b.Build(), true
	case "mathMinus":
		t := math.Min(h*0.9, h*dmlAdj(avs, "adj1", 23520, 5000, 90000)/100000.0)
		b.AddRect(gfxgo.RectXYWH(w*0.13, 0.5*(h-t), w*0.74, t))
		return b.Build(), true
	case "mathMultiply":
		t := math.Min(ss*0.5, ss*dmlAdj(avs, "adj1", 23520, 5000, 50000)/100000.0)
		cx, cy := w*0.5, h*0.5
		r := ss * 0.36
		ht := t * 0.5
		var cross gfxgo.PathBuilder
		cross.MoveTo(gfxgo.Pt(-ht, -r))
		cross.LineTo(gfxgo.Pt(ht, -r))
		cross.LineTo(gfxgo.Pt(ht, -ht))
		cross.LineTo(gfxgo.Pt(r, -ht))
		cross.LineTo(gfxgo.Pt(r, ht))
		cross.LineTo(gfxgo.Pt(ht, ht))
		cross.LineTo(gfxgo.Pt(ht, r))
		cross.LineTo(gfxgo.Pt(-ht, r))
		cross.LineTo(gfxgo.Pt(-ht, ht))
		cross.LineTo(gfxgo.Pt(-r, ht))
		cross.LineTo(gfxgo.Pt(-r, -ht))
		cross.LineTo(gfxgo.Pt(-ht, -ht))
		cross.Close()
		m := gfxgo.Translate(cx, cy).Mul(gfxgo.Rotate(math.Pi * 0.25))
		return cross.Build().Transform(m), true
	case "mathDivide":
		t := math.Min(h*0.4, h*dmlAdj(avs, "adj1", 23520, 5000, 40000)/100000.0)
		gap := h * dmlAdj(avs, "adj2", 5880, 0, 25000) / 100000.0
		dr := math.Min(ss*0.2, ss*dmlAdj(avs, "adj3", 11760, 3000, 25000)/100000.0)
		cy := h * 0.5
		b.AddRect(gfxgo.RectXYWH(w*0.13, cy-t*0.5, w*0.74, t))
		b.AddCircle(gfxgo.Pt(w*0.5, cy-t*0.5-gap-dr), dr)
		b.AddCircle(gfxgo.Pt(w*0.5, cy+t*0.5+gap+dr), dr)
		return b.Build(), true
	case "mathEqual":
		t := math.Min(h*0.35, h*dmlAdj(avs, "adj1", 23520, 5000, 35000)/100000.0)
		gap := h * dmlAdj(avs, "adj2", 11760, 2000, 40000) / 100000.0
		cy := h * 0.5
		b.AddRect(gfxgo.RectXYWH(w*0.13, cy-gap*0.5-t, w*0.74, t))
		b.AddRect(gfxgo.RectXYWH(w*0.13, cy+gap*0.5, w*0.74, t))
		return b.Build(), true
	case "mathNotEqual":
		t := math.Min(h*0.35, h*dmlAdj(avs, "adj1", 23520, 5000, 35000)/100000.0)
		gap := h * dmlAdj(avs, "adj3", 11760, 2000, 40000) / 100000.0
		ang := dmlAngleRad(avs, "adj2", 6600000)
		cy := h * 0.5
		b.AddRect(gfxgo.RectXYWH(w*0.13, cy-gap*0.5-t, w*0.74, t))
		b.AddRect(gfxgo.RectXYWH(w*0.13, cy+gap*0.5, w*0.74, t))
		var slash gfxgo.PathBuilder
		slash.AddRect(gfxgo.RectXYWH(-t*0.5, -h*0.42, t, h*0.84))
		m := gfxgo.Translate(w*0.5, cy).Mul(gfxgo.Rotate(math.Pi*0.5 - ang))
		b.AddPath(slash.Build(), m)
		return b.Build(), true
	}
	return gfxgo.Path{}, false
}

// buildPresetGeometryParts 按ECMA-376全部187种预设几何名与调节手柄值构建带明暗与描边控制的子路径切片
// 入参: preset 预设几何名称, w 宽度, h 高度, avs 调节手柄数值表
// 返回: []dmlGeomPathPart 几何子路径片段切片
func buildPresetGeometryParts(preset string, w, h float64, avs map[string]float64) []dmlGeomPathPart {
	if w <= 0 && h <= 0 {
		return nil
	}
	if strings.HasPrefix(preset, "flowChart") {
		if parts, ok := buildFlowChartParts(preset, w, h); ok {
			return parts
		}
	}
	if strings.HasPrefix(preset, "actionButton") {
		return buildActionButtonParts(preset, w, h, avs)
	}
	if strings.HasPrefix(preset, "math") {
		if p, ok := buildMathShapePath(preset, w, h, avs); ok {
			return singleGeomPart(p, "norm", true)
		}
	}
	var b gfxgo.PathBuilder
	ss := math.Min(w, h)
	k := math.Sqrt2 * 0.5
	switch preset {
	case "", "rect":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
	case "roundRect":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		b.AddRoundRect(gfxgo.RectXYWH(0, 0, w, h), r, r)
	case "snip1Rect":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, 0, r, 0, 0, false, true, false, false)
	case "snip2SameRect":
		r1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 0, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, r1, r1, r2, r2, true, true, true, true)
	case "snip2DiagRect":
		r1 := ss * dmlAdj(avs, "adj1", 0, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 16667, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, r1, r2, r1, r2, true, true, true, true)
	case "snipRoundRect":
		r1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 16667, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, r1, r2, 0, 0, false, true, false, false)
	case "round1Rect":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, 0, r, 0, 0, false, false, false, false)
	case "round2SameRect":
		r1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 0, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, r1, r1, r2, r2, false, false, false, false)
	case "round2DiagRect":
		r1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 0, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, r1, r2, r1, r2, false, false, false, false)
	case "plaque":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(r, 0))
		b.LineTo(gfxgo.Pt(w-r, 0))
		addEllipseArcRad(&b, w, 0, r, r, math.Pi, -math.Pi*0.5, false)
		b.LineTo(gfxgo.Pt(w, h-r))
		addEllipseArcRad(&b, w, h, r, r, -math.Pi*0.5, -math.Pi*0.5, false)
		b.LineTo(gfxgo.Pt(r, h))
		addEllipseArcRad(&b, 0, h, r, r, 0, -math.Pi*0.5, false)
		b.LineTo(gfxgo.Pt(0, r))
		addEllipseArcRad(&b, 0, 0, r, r, math.Pi*0.5, -math.Pi*0.5, false)
		b.Close()
	case "teardrop":
		adj := dmlAdj(avs, "adj", 100000, 0, 200000) / 100000.0
		cx, cy := w*0.5, h*0.5
		addEllipseArcRad(&b, cx, cy, cx, cy, 0, 1.5*math.Pi, true)
		b.LineTo(gfxgo.Pt(cx+cx*adj, cy-cy*adj))
		b.Close()
	case "halfFrame":
		dy := math.Min(h, ss*dmlAdj(avs, "adj1", 33333, 0, dmlMaxAdj(h, ss))/100000.0)
		dx := math.Min(w, ss*dmlAdj(avs, "adj2", 33333, 0, dmlMaxAdj(w, ss))/100000.0)
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(math.Max(dx, w-dy), dy))
		b.LineTo(gfxgo.Pt(dx, dy))
		b.LineTo(gfxgo.Pt(dx, math.Max(dy, h-dx)))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "diagStripe":
		d := dmlAdj(avs, "adj", 50000, 0, 100000) / 100000.0
		b.MoveTo(gfxgo.Pt(w*d, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(0, h*d))
		b.Close()
	case "foldedCorner":
		d := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h-d))
		b.LineTo(gfxgo.Pt(w-d, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
		var foldB gfxgo.PathBuilder
		foldB.MoveTo(gfxgo.Pt(w-d, h))
		foldB.LineTo(gfxgo.Pt(w-d*0.8, h-d*0.8))
		foldB.LineTo(gfxgo.Pt(w, h-d))
		foldB.Close()
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: foldB.Build(), FillMode: "darkenLess", Stroke: true},
		}
	case "smileyFace":
		adj := dmlAdj(avs, "adj", 4653, -4653, 4653) / 100000.0
		b.AddEllipse(gfxgo.Pt(w*0.5, h*0.5), w*0.5, h*0.5)
		var eyesB, mouthB gfxgo.PathBuilder
		eyesB.AddEllipse(gfxgo.Pt(w*0.33, h*0.37), w*0.052, h*0.052)
		eyesB.AddEllipse(gfxgo.Pt(w*0.67, h*0.37), w*0.052, h*0.052)
		yBase := h * 0.72
		yCtrl := yBase + h*adj*4.5
		mouthB.MoveTo(gfxgo.Pt(w*0.26, yBase-h*adj))
		mouthB.QuadTo(gfxgo.Pt(w*0.5, yCtrl), gfxgo.Pt(w*0.74, yBase-h*adj))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: eyesB.Build(), FillMode: "darken", Stroke: true},
			{Path: mouthB.Build(), FillMode: "none", Stroke: true},
		}
	case "noSmoking":
		t := ss * dmlAdj(avs, "adj", 18750, 0, 50000) / 100000.0
		cx, cy, rx, ry := w*0.5, h*0.5, w*0.5, h*0.5
		b.AddEllipse(gfxgo.Pt(cx, cy), rx, ry)
		irx, iry := rx-t, ry-t
		ht := t * 0.5
		if irx > ht && iry > ht {
			da := math.Asin(clamp01(ht / math.Min(irx, iry)))
			a1 := math.Pi*0.25 + da
			a2 := math.Pi*1.25 - da
			if a2 > a1 {
				addEllipseArcRad(&b, cx, cy, irx, iry, a2, -(a2 - a1), true)
				b.Close()
			}
			b1 := math.Pi*1.25 + da
			b2 := math.Pi*2.25 - da
			if b2 > b1 {
				addEllipseArcRad(&b, cx, cy, irx, iry, b2, -(b2 - b1), true)
				b.Close()
			}
		}
	case "blockArc":
		st := dmlAngleRad(avs, "adj1", 10800000)
		en := dmlAngleRad(avs, "adj2", 0)
		sw := dmlSweepRad(st, en)
		t := ss * dmlAdj(avs, "adj3", 25000, 0, 50000) / 100000.0
		cx, cy, rx, ry := w*0.5, h*0.5, w*0.5, h*0.5
		irx, iry := math.Max(rx-t, 0), math.Max(ry-t, 0)
		stOut := dmlVisualToParamAngle(st, rx, ry)
		swOut := dmlVisualToParamAngle(st+sw, rx, ry) - stOut
		addEllipseArcRad(&b, cx, cy, rx, ry, stOut, swOut, true)
		if irx > 0 && iry > 0 {
			stIn := dmlVisualToParamAngle(st, irx, iry)
			enIn := dmlVisualToParamAngle(st+sw, irx, iry)
			b.LineTo(gfxgo.Pt(cx+irx*math.Cos(enIn), cy+iry*math.Sin(enIn)))
			addEllipseArcRad(&b, cx, cy, irx, iry, enIn, -(enIn - stIn), false)
		} else {
			b.LineTo(gfxgo.Pt(cx, cy))
		}
		b.Close()
	case "pieWedge":
		b.MoveTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		addEllipseArcRad(&b, w, h, w, h, math.Pi, math.Pi*0.5, false)
		b.Close()
	case "moon":
		adj := dmlAdj(avs, "adj", 50000, 0, 87500) / 100000.0
		addEllipseArcRad(&b, w, h*0.5, w, h*0.5, -math.Pi*0.5, -math.Pi, true)
		irx := w * (1.0 - adj)
		if irx > 1e-6 {
			addEllipseArcRad(&b, w, h*0.5, irx, h*0.5, math.Pi*0.5, math.Pi, false)
		} else {
			b.LineTo(gfxgo.Pt(w, 0))
		}
		b.Close()
	case "sun":
		ray := ss * dmlAdj(avs, "adj", 25000, 12500, 46875) / 100000.0
		cx, cy, rx, ry := w*0.5, h*0.5, w*0.5, h*0.5
		irx, iry := math.Max(rx-ray, 1), math.Max(ry-ray, 1)
		b.AddEllipse(gfxgo.Pt(cx, cy), irx*0.92, iry*0.92)
		for i := 0; i < 8; i++ {
			a := float64(i) * math.Pi * 0.25
			da := 0.22
			b.MoveTo(gfxgo.Pt(cx+rx*math.Cos(a), cy+ry*math.Sin(a)))
			b.LineTo(gfxgo.Pt(cx+irx*math.Cos(a-da), cy+iry*math.Sin(a-da)))
			b.LineTo(gfxgo.Pt(cx+irx*math.Cos(a+da), cy+iry*math.Sin(a+da)))
			b.Close()
		}
	case "funnel":
		ry := h * 0.1
		b.MoveTo(gfxgo.Pt(0, ry))
		addEllipseArcRad(&b, w*0.5, ry, w*0.5, ry, math.Pi, math.Pi, false)
		b.LineTo(gfxgo.Pt(w*0.62, h*0.58))
		b.LineTo(gfxgo.Pt(w*0.62, h*0.92))
		addEllipseArcRad(&b, w*0.5, h*0.92, w*0.12, h*0.08, 0, math.Pi, false)
		b.LineTo(gfxgo.Pt(w*0.38, h*0.58))
		b.Close()
		var mouthB gfxgo.PathBuilder
		mouthB.AddEllipse(gfxgo.Pt(w*0.5, ry), w*0.5, ry)
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: mouthB.Build(), FillMode: "darkenLess", Stroke: true},
		}
	case "gear6":
		depth := dmlAdj(avs, "adj1", 15000, 5000, 35000) / 100000.0
		tip := dmlAdj(avs, "adj2", 3526, 0, 15000) / 20000.0
		buildGearPath(&b, w, h, 6, depth, tip)
	case "gear9":
		depth := dmlAdj(avs, "adj1", 10000, 3000, 30000) / 100000.0
		tip := dmlAdj(avs, "adj2", 1763, 0, 10000) / 15000.0
		buildGearPath(&b, w, h, 9, depth, tip)
	case "cornerTabs":
		dx, dy := w*0.1, h*0.1
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(dx, 0))
		b.LineTo(gfxgo.Pt(0, dy))
		b.Close()
		b.MoveTo(gfxgo.Pt(w-dx, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, dy))
		b.Close()
		b.MoveTo(gfxgo.Pt(w, h-dy))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.Close()
		b.MoveTo(gfxgo.Pt(0, h-dy))
		b.LineTo(gfxgo.Pt(dx, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "squareTabs":
		dx, dy := w*0.1, h*0.1
		b.AddRect(gfxgo.RectXYWH(0, 0, dx, dy))
		b.AddRect(gfxgo.RectXYWH(w-dx, 0, dx, dy))
		b.AddRect(gfxgo.RectXYWH(w-dx, h-dy, dx, dy))
		b.AddRect(gfxgo.RectXYWH(0, h-dy, dx, dy))
	case "plaqueTabs":
		dx, dy := w*0.1, h*0.1
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(dx, 0))
		addEllipseArcRad(&b, 0, 0, dx, dy, 0, math.Pi*0.5, false)
		b.Close()
		b.MoveTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, dy))
		addEllipseArcRad(&b, w, 0, dx, dy, math.Pi*0.5, math.Pi*0.5, false)
		b.Close()
		b.MoveTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(w-dx, h))
		addEllipseArcRad(&b, w, h, dx, dy, math.Pi, math.Pi*0.5, false)
		b.Close()
		b.MoveTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(0, h-dy))
		addEllipseArcRad(&b, 0, h, dx, dy, -math.Pi*0.5, math.Pi*0.5, false)
		b.Close()
	case "chartX":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(0, 0))
		ln.LineTo(gfxgo.Pt(w, h))
		ln.MoveTo(gfxgo.Pt(w, 0))
		ln.LineTo(gfxgo.Pt(0, h))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}
	case "chartPlus":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(w*0.5, 0))
		ln.LineTo(gfxgo.Pt(w*0.5, h))
		ln.MoveTo(gfxgo.Pt(0, h*0.5))
		ln.LineTo(gfxgo.Pt(w, h*0.5))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}
	case "chartStar":
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		var ln gfxgo.PathBuilder
		ln.MoveTo(gfxgo.Pt(0, 0))
		ln.LineTo(gfxgo.Pt(w, h))
		ln.MoveTo(gfxgo.Pt(w, 0))
		ln.LineTo(gfxgo.Pt(0, h))
		ln.MoveTo(gfxgo.Pt(w*0.5, 0))
		ln.LineTo(gfxgo.Pt(w*0.5, h))
		ln.MoveTo(gfxgo.Pt(0, h*0.5))
		ln.LineTo(gfxgo.Pt(w, h*0.5))
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: ln.Build(), FillMode: "none", Stroke: true},
		}
	case "ellipse":
		b.AddEllipse(gfxgo.Pt(w*0.5, h*0.5), w*0.5, h*0.5)
	case "triangle":
		apexX := w * dmlAdj(avs, "adj", 50000, 0, 100000) / 100000.0
		b.MoveTo(gfxgo.Pt(apexX, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "rtTriangle":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "parallelogram":
		dx := math.Min(w, ss*dmlAdj(avs, "adj", 25000, 0, dmlMaxAdj(w, ss))/100000.0)
		b.MoveTo(gfxgo.Pt(dx, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "trapezoid":
		dx := math.Min(w*0.5, ss*dmlAdj(avs, "adj", 25000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		b.MoveTo(gfxgo.Pt(dx, 0))
		b.LineTo(gfxgo.Pt(w-dx, 0))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "nonIsoscelesTrapezoid":
		maxW := dmlMaxAdj(w, ss)
		dx1 := math.Min(w, ss*dmlAdj(avs, "adj1", 25000, 0, maxW)/100000.0)
		dx2 := math.Min(w, ss*dmlAdj(avs, "adj2", 25000, 0, maxW)/100000.0)
		b.MoveTo(gfxgo.Pt(dx1, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w-dx2, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "diamond":
		b.MoveTo(gfxgo.Pt(w*0.5, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.LineTo(gfxgo.Pt(0, h*0.5))
		b.Close()
	case "pentagon":
		buildRegularPolygonPath(&b, w, h, 5)
	case "hexagon":
		dx := math.Min(w*0.5, ss*dmlAdj(avs, "adj", 25000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		b.MoveTo(gfxgo.Pt(dx, 0))
		b.LineTo(gfxgo.Pt(w-dx, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.LineTo(gfxgo.Pt(dx, h))
		b.LineTo(gfxgo.Pt(0, h*0.5))
		b.Close()
	case "heptagon":
		buildRegularPolygonPath(&b, w, h, 7)
	case "octagon":
		d := ss * dmlAdj(avs, "adj", 29289, 0, 50000) / 100000.0
		buildCornerRectPath(&b, w, h, d, d, d, d, true, true, true, true)
	case "decagon":
		buildRegularPolygonPath(&b, w, h, 10)
	case "dodecagon":
		buildRegularPolygonPath(&b, w, h, 12)
	case "plus":
		t := ss * dmlAdj(avs, "adj", 25000, 0, 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(t, 0))
		b.LineTo(gfxgo.Pt(w-t, 0))
		b.LineTo(gfxgo.Pt(w-t, t))
		b.LineTo(gfxgo.Pt(w, t))
		b.LineTo(gfxgo.Pt(w, h-t))
		b.LineTo(gfxgo.Pt(w-t, h-t))
		b.LineTo(gfxgo.Pt(w-t, h))
		b.LineTo(gfxgo.Pt(t, h))
		b.LineTo(gfxgo.Pt(t, h-t))
		b.LineTo(gfxgo.Pt(0, h-t))
		b.LineTo(gfxgo.Pt(0, t))
		b.LineTo(gfxgo.Pt(t, t))
		b.Close()
	case "star4":
		buildStarPath(&b, w, h, 4, 2.0*dmlAdj(avs, "adj", 12500, 0, 50000)/100000.0)
	case "star5":
		buildStarPath(&b, w, h, 5, 2.0*dmlAdj(avs, "adj", 19098, 0, 50000)/100000.0)
	case "star6":
		buildStarPath(&b, w, h, 6, 2.0*dmlAdj(avs, "adj", 25000, 0, 50000)/100000.0)
	case "star7":
		buildStarPath(&b, w, h, 7, 2.0*dmlAdj(avs, "adj", 34601, 0, 50000)/100000.0)
	case "star8":
		buildStarPath(&b, w, h, 8, 2.0*dmlAdj(avs, "adj", 37500, 0, 50000)/100000.0)
	case "star10":
		buildStarPath(&b, w, h, 10, 2.0*dmlAdj(avs, "adj", 42533, 0, 50000)/100000.0)
	case "star12":
		buildStarPath(&b, w, h, 12, 2.0*dmlAdj(avs, "adj", 37500, 0, 50000)/100000.0)
	case "star16":
		buildStarPath(&b, w, h, 16, 2.0*dmlAdj(avs, "adj", 37500, 0, 50000)/100000.0)
	case "star24":
		buildStarPath(&b, w, h, 24, 2.0*dmlAdj(avs, "adj", 37500, 0, 50000)/100000.0)
	case "star32":
		buildStarPath(&b, w, h, 32, 2.0*dmlAdj(avs, "adj", 37500, 0, 50000)/100000.0)
	case "irregularSeal1":
		pts := [][2]float64{
			{0.50, 0.25}, {0.68, 0.00}, {0.66, 0.23}, {0.87, 0.19}, {0.79, 0.32}, {1.00, 0.35},
			{0.83, 0.46}, {0.98, 0.59}, {0.79, 0.57}, {0.85, 0.80}, {0.65, 0.64}, {0.62, 0.88},
			{0.49, 0.66}, {0.39, 1.00}, {0.35, 0.69}, {0.20, 0.79}, {0.25, 0.60}, {0.01, 0.63},
			{0.16, 0.49}, {0.00, 0.32}, {0.20, 0.27}, {0.02, 0.05}, {0.33, 0.22}, {0.38, 0.04},
		}
		for i, pt := range pts {
			p := gfxgo.Pt(w*pt[0], h*pt[1])
			if i == 0 {
				b.MoveTo(p)
			} else {
				b.LineTo(p)
			}
		}
		b.Close()
	case "irregularSeal2":
		pts := [][2]float64{
			{0.50, 0.18}, {0.64, 0.00}, {0.63, 0.22}, {0.82, 0.09}, {0.74, 0.28}, {0.96, 0.24},
			{0.82, 0.39}, {1.00, 0.48}, {0.83, 0.55}, {0.98, 0.72}, {0.76, 0.66}, {0.80, 0.88},
			{0.62, 0.73}, {0.58, 0.96}, {0.48, 0.76}, {0.38, 1.00}, {0.35, 0.75}, {0.16, 0.92},
			{0.23, 0.68}, {0.02, 0.72}, {0.17, 0.54}, {0.00, 0.42}, {0.20, 0.37}, {0.04, 0.19},
			{0.28, 0.25}, {0.22, 0.04}, {0.42, 0.19}, {0.46, 0.02},
		}
		for i, pt := range pts {
			p := gfxgo.Pt(w*pt[0], h*pt[1])
			if i == 0 {
				b.MoveTo(p)
			} else {
				b.LineTo(p)
			}
		}
		b.Close()
	case "ribbon", "ribbon2", "ellipseRibbon", "ellipseRibbon2", "leftRightRibbon":
		return buildRibbonParts(preset, w, h, avs)
	case "verticalScroll":
		return buildScrollParts(true, w, h, avs)
	case "horizontalScroll":
		return buildScrollParts(false, w, h, avs)
	case "wave":
		amp := h * dmlAdj(avs, "adj1", 12500, 0, 20000) / 100000.0
		shift := w * dmlAdj(avs, "adj2", 0, -20000, 20000) / 100000.0
		buildWavePath(&b, w, h, amp, shift, 1)
	case "doubleWave":
		amp := h * dmlAdj(avs, "adj1", 6250, 0, 12500) / 100000.0
		shift := w * dmlAdj(avs, "adj2", 0, -20000, 20000) / 100000.0
		buildWavePath(&b, w, h, amp, shift, 2)
	case "line", "straightConnector1":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, h))
		return singleGeomPart(b.Build(), "none", true)
	case "lineInv":
		b.MoveTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(w, 0))
		return singleGeomPart(b.Build(), "none", true)
	case "bentConnector2":
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w, 0))
		b.LineTo(gfxgo.Pt(w, h))
		return singleGeomPart(b.Build(), "none", true)
	case "bentConnector3":
		mx := w * dmlAdjUnclamped(avs, "adj1", 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(mx, 0))
		b.LineTo(gfxgo.Pt(mx, h))
		b.LineTo(gfxgo.Pt(w, h))
		return singleGeomPart(b.Build(), "none", true)
	case "bentConnector4":
		mx := w * dmlAdjUnclamped(avs, "adj1", 50000) / 100000.0
		my := h * dmlAdjUnclamped(avs, "adj2", 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(mx, 0))
		b.LineTo(gfxgo.Pt(mx, my))
		b.LineTo(gfxgo.Pt(w, my))
		b.LineTo(gfxgo.Pt(w, h))
		return singleGeomPart(b.Build(), "none", true)
	case "bentConnector5":
		mx1 := w * dmlAdjUnclamped(avs, "adj1", 50000) / 100000.0
		my := h * dmlAdjUnclamped(avs, "adj2", 50000) / 100000.0
		mx2 := w * dmlAdjUnclamped(avs, "adj3", 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(mx1, 0))
		b.LineTo(gfxgo.Pt(mx1, my))
		b.LineTo(gfxgo.Pt(mx2, my))
		b.LineTo(gfxgo.Pt(mx2, h))
		b.LineTo(gfxgo.Pt(w, h))
		return singleGeomPart(b.Build(), "none", true)
	case "curvedConnector2":
		cur := gfxgo.Pt(0, 0)
		b.MoveTo(cur)
		appendConnectorQuarterArc(&b, cur, gfxgo.Pt(w, 0), gfxgo.Pt(w, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "curvedConnector3":
		mx := w * dmlAdjUnclamped(avs, "adj1", 50000) / 100000.0
		cur := gfxgo.Pt(0, 0)
		b.MoveTo(cur)
		cur = appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx, 0), gfxgo.Pt(mx, h*0.5), k)
		appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx, h), gfxgo.Pt(w, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "curvedConnector4":
		mx := w * dmlAdjUnclamped(avs, "adj1", 50000) / 100000.0
		my := h * dmlAdjUnclamped(avs, "adj2", 50000) / 100000.0
		cur := gfxgo.Pt(0, 0)
		b.MoveTo(cur)
		cur = appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx, 0), gfxgo.Pt(mx, my*0.5), k)
		cur = appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx, my), gfxgo.Pt((mx+w)*0.5, my), k)
		appendConnectorQuarterArc(&b, cur, gfxgo.Pt(w, my), gfxgo.Pt(w, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "curvedConnector5":
		mx1 := w * dmlAdjUnclamped(avs, "adj1", 50000) / 100000.0
		my := h * dmlAdjUnclamped(avs, "adj2", 50000) / 100000.0
		mx2 := w * dmlAdjUnclamped(avs, "adj3", 50000) / 100000.0
		cur := gfxgo.Pt(0, 0)
		b.MoveTo(cur)
		cur = appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx1, 0), gfxgo.Pt(mx1, my*0.5), k)
		cur = appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx1, my), gfxgo.Pt((mx1+mx2)*0.5, my), k)
		cur = appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx2, my), gfxgo.Pt(mx2, (my+h)*0.5), k)
		appendConnectorQuarterArc(&b, cur, gfxgo.Pt(mx2, h), gfxgo.Pt(w, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "rightArrow":
		shaftH := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headW := math.Min(w, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		yTop := 0.5 * (h - shaftH)
		yBot := h - yTop
		xNeck := w - headW
		b.MoveTo(gfxgo.Pt(0, yTop))
		b.LineTo(gfxgo.Pt(xNeck, yTop))
		b.LineTo(gfxgo.Pt(xNeck, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(xNeck, h))
		b.LineTo(gfxgo.Pt(xNeck, yBot))
		b.LineTo(gfxgo.Pt(0, yBot))
		b.Close()
	case "leftArrow":
		shaftH := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headW := math.Min(w, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		yTop := 0.5 * (h - shaftH)
		yBot := h - yTop
		b.MoveTo(gfxgo.Pt(0, h*0.5))
		b.LineTo(gfxgo.Pt(headW, 0))
		b.LineTo(gfxgo.Pt(headW, yTop))
		b.LineTo(gfxgo.Pt(w, yTop))
		b.LineTo(gfxgo.Pt(w, yBot))
		b.LineTo(gfxgo.Pt(headW, yBot))
		b.LineTo(gfxgo.Pt(headW, h))
		b.Close()
	case "upArrow":
		shaftW := w * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headH := math.Min(h, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(h, ss))/100000.0)
		xL := 0.5 * (w - shaftW)
		xR := w - xL
		b.MoveTo(gfxgo.Pt(w*0.5, 0))
		b.LineTo(gfxgo.Pt(w, headH))
		b.LineTo(gfxgo.Pt(xR, headH))
		b.LineTo(gfxgo.Pt(xR, h))
		b.LineTo(gfxgo.Pt(xL, h))
		b.LineTo(gfxgo.Pt(xL, headH))
		b.LineTo(gfxgo.Pt(0, headH))
		b.Close()
	case "downArrow":
		shaftW := w * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headH := math.Min(h, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(h, ss))/100000.0)
		xL := 0.5 * (w - shaftW)
		xR := w - xL
		yNeck := h - headH
		b.MoveTo(gfxgo.Pt(xL, 0))
		b.LineTo(gfxgo.Pt(xR, 0))
		b.LineTo(gfxgo.Pt(xR, yNeck))
		b.LineTo(gfxgo.Pt(w, yNeck))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.LineTo(gfxgo.Pt(0, yNeck))
		b.LineTo(gfxgo.Pt(xL, yNeck))
		b.Close()
	case "leftRightArrow":
		shaftH := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headW := math.Min(w*0.5, ss*dmlAdj(avs, "adj2", 50000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		yTop := 0.5 * (h - shaftH)
		yBot := h - yTop
		b.MoveTo(gfxgo.Pt(0, h*0.5))
		b.LineTo(gfxgo.Pt(headW, 0))
		b.LineTo(gfxgo.Pt(headW, yTop))
		b.LineTo(gfxgo.Pt(w-headW, yTop))
		b.LineTo(gfxgo.Pt(w-headW, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w-headW, h))
		b.LineTo(gfxgo.Pt(w-headW, yBot))
		b.LineTo(gfxgo.Pt(headW, yBot))
		b.LineTo(gfxgo.Pt(headW, h))
		b.Close()
	case "upDownArrow":
		shaftW := w * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headH := math.Min(h*0.5, ss*dmlAdj(avs, "adj2", 50000, 0, 0.5*dmlMaxAdj(h, ss))/100000.0)
		xL := 0.5 * (w - shaftW)
		xR := w - xL
		b.MoveTo(gfxgo.Pt(w*0.5, 0))
		b.LineTo(gfxgo.Pt(w, headH))
		b.LineTo(gfxgo.Pt(xR, headH))
		b.LineTo(gfxgo.Pt(xR, h-headH))
		b.LineTo(gfxgo.Pt(w, h-headH))
		b.LineTo(gfxgo.Pt(w*0.5, h))
		b.LineTo(gfxgo.Pt(0, h-headH))
		b.LineTo(gfxgo.Pt(xL, h-headH))
		b.LineTo(gfxgo.Pt(xL, headH))
		b.LineTo(gfxgo.Pt(0, headH))
		b.Close()
	case "chevron":
		dx := math.Min(w, ss*dmlAdj(avs, "adj", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w-dx, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(dx, h*0.5))
		b.Close()
	case "homePlate":
		dx := math.Min(w, ss*dmlAdj(avs, "adj", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(w-dx, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(w-dx, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "notchedRightArrow":
		shaftH := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headW := math.Min(w, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		yTop := 0.5 * (h - shaftH)
		yBot := h - yTop
		xNeck := w - headW
		notchX := math.Min(xNeck, headW*0.5)
		b.MoveTo(gfxgo.Pt(0, yTop))
		b.LineTo(gfxgo.Pt(xNeck, yTop))
		b.LineTo(gfxgo.Pt(xNeck, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(xNeck, h))
		b.LineTo(gfxgo.Pt(xNeck, yBot))
		b.LineTo(gfxgo.Pt(0, yBot))
		b.LineTo(gfxgo.Pt(notchX, h*0.5))
		b.Close()
	case "stripedRightArrow":
		shaftH := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		headW := math.Min(w*0.84375, ss*dmlAdj(avs, "adj2", 50000, 0, 0.84375*dmlMaxAdj(w, ss))/100000.0)
		yTop := 0.5 * (h - shaftH)
		yBot := h - yTop
		b.AddRect(gfxgo.RectXYWH(0, yTop, w*0.03125, shaftH))
		b.AddRect(gfxgo.RectXYWH(w*0.0625, yTop, w*0.0625, shaftH))
		xNeck := w - headW
		b.MoveTo(gfxgo.Pt(w*0.15625, yTop))
		b.LineTo(gfxgo.Pt(xNeck, yTop))
		b.LineTo(gfxgo.Pt(xNeck, 0))
		b.LineTo(gfxgo.Pt(w, h*0.5))
		b.LineTo(gfxgo.Pt(xNeck, h))
		b.LineTo(gfxgo.Pt(xNeck, yBot))
		b.LineTo(gfxgo.Pt(w*0.15625, yBot))
		b.Close()
	case "quadArrow":
		a2 := dmlAdj(avs, "adj2", 22500, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 22500, 0, math.Min(2*a2, 100000))
		a3 := dmlAdj(avs, "adj3", 22500, 0, math.Max(0, 50000-a1*0.5))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := ss * a3 / 100000.0
		cx, cy := w*0.5, h*0.5
		b.MoveTo(gfxgo.Pt(cx, 0))
		b.LineTo(gfxgo.Pt(cx+hw, ah))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, ah))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(w-ah, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(w-ah, cy-hw))
		b.LineTo(gfxgo.Pt(w, cy))
		b.LineTo(gfxgo.Pt(w-ah, cy+hw))
		b.LineTo(gfxgo.Pt(w-ah, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, h-ah))
		b.LineTo(gfxgo.Pt(cx+hw, h-ah))
		b.LineTo(gfxgo.Pt(cx, h))
		b.LineTo(gfxgo.Pt(cx-hw, h-ah))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, h-ah))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(ah, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(ah, cy+hw))
		b.LineTo(gfxgo.Pt(0, cy))
		b.LineTo(gfxgo.Pt(ah, cy-hw))
		b.LineTo(gfxgo.Pt(ah, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, ah))
		b.LineTo(gfxgo.Pt(cx-hw, ah))
		b.Close()
	case "leftRightUpArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, 100000))
		maxA3 := math.Min(0.5*dmlMaxAdj(w, ss), math.Max(0, dmlMaxAdj(h, ss)-a2))
		a3 := dmlAdj(avs, "adj3", 25000, 0, maxA3)
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := ss * a3 / 100000.0
		cx := w * 0.5
		cy := h - hw
		b.MoveTo(gfxgo.Pt(cx, 0))
		b.LineTo(gfxgo.Pt(cx+hw, ah))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, ah))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(w-ah, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(w-ah, cy-hw))
		b.LineTo(gfxgo.Pt(w, cy))
		b.LineTo(gfxgo.Pt(w-ah, h))
		b.LineTo(gfxgo.Pt(w-ah, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(ah, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(ah, h))
		b.LineTo(gfxgo.Pt(0, cy))
		b.LineTo(gfxgo.Pt(ah, cy-hw))
		b.LineTo(gfxgo.Pt(ah, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, ah))
		b.LineTo(gfxgo.Pt(cx-hw, ah))
		b.Close()
	case "bentUpArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 0.5*dmlMaxAdj(w, ss))
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, dmlMaxAdj(h, ss)))
		a3 := dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := math.Min(h, ss*a3/100000.0)
		tipX := w - hw
		b.MoveTo(gfxgo.Pt(0, h-sw))
		b.LineTo(gfxgo.Pt(tipX-sw*0.5, h-sw))
		b.LineTo(gfxgo.Pt(tipX-sw*0.5, ah))
		b.LineTo(gfxgo.Pt(tipX-hw, ah))
		b.LineTo(gfxgo.Pt(tipX, 0))
		b.LineTo(gfxgo.Pt(w, ah))
		b.LineTo(gfxgo.Pt(tipX+sw*0.5, ah))
		b.LineTo(gfxgo.Pt(tipX+sw*0.5, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "bentArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, 100000))
		a3 := dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(w, ss))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := math.Min(w, ss*a3/100000.0)
		rMax := math.Max(0, math.Min(w-ah, h-math.Max(hw-sw*0.5, 0)))
		r := math.Min(rMax, ss*dmlAdj(avs, "adj4", 43750, 0, dmlMaxAdj(rMax, ss))/100000.0)
		cy := hw
		b.MoveTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(0, cy-sw*0.5+r))
		b.ConicTo(gfxgo.Pt(0, cy-sw*0.5), gfxgo.Pt(r, cy-sw*0.5), k)
		b.LineTo(gfxgo.Pt(w-ah, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(w-ah, 0))
		b.LineTo(gfxgo.Pt(w, cy))
		b.LineTo(gfxgo.Pt(w-ah, cy+hw))
		b.LineTo(gfxgo.Pt(w-ah, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(sw+math.Max(r-sw, 0), cy+sw*0.5))
		b.ConicTo(gfxgo.Pt(sw, cy+sw*0.5), gfxgo.Pt(sw, cy+sw*0.5+math.Max(r-sw, 0)), k)
		b.LineTo(gfxgo.Pt(sw, h))
		b.Close()
	case "uturnArrow":
		maxWAdj := 0.5 * dmlMaxAdj(w, ss)
		sw := math.Min(w*0.45, ss*dmlAdj(avs, "adj1", 25000, 0, maxWAdj)/100000.0)
		hw := math.Min(w*0.5, ss*dmlAdj(avs, "adj2", 25000, 0, maxWAdj)/100000.0)
		ah := math.Min(h, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))/100000.0)
		ry := math.Max(0, math.Min(h-ah, w*0.42))
		rx := math.Max(sw, (w-hw)*0.5)
		cx := rx
		b.MoveTo(gfxgo.Pt(0, h))
		b.LineTo(gfxgo.Pt(0, ry))
		addEllipseArcRad(&b, cx, ry, rx, ry, math.Pi, math.Pi, false)
		b.LineTo(gfxgo.Pt(cx+rx, h-ah))
		b.LineTo(gfxgo.Pt(w, h-ah))
		b.LineTo(gfxgo.Pt(cx+rx-sw*0.5, h))
		b.LineTo(gfxgo.Pt(cx+rx-sw-hw+sw*0.5, h-ah))
		b.LineTo(gfxgo.Pt(cx+rx-sw, h-ah))
		b.LineTo(gfxgo.Pt(cx+rx-sw, ry))
		irx, iry := math.Max(rx-sw, 1), math.Max(ry-sw, 1)
		addEllipseArcRad(&b, cx, ry, irx, iry, 0, -math.Pi, false)
		b.LineTo(gfxgo.Pt(sw, h))
		b.Close()
	case "leftUpArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, 100000))
		a3 := dmlAdj(avs, "adj3", 25000, 0, math.Max(0, 100000-a2))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := ss * a3 / 100000.0
		cx := w - hw
		cy := h - hw
		b.MoveTo(gfxgo.Pt(cx, 0))
		b.LineTo(gfxgo.Pt(w, ah))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, ah))
		b.LineTo(gfxgo.Pt(cx+sw*0.5, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(ah, cy+sw*0.5))
		b.LineTo(gfxgo.Pt(ah, h))
		b.LineTo(gfxgo.Pt(0, cy))
		b.LineTo(gfxgo.Pt(ah, cy-hw))
		b.LineTo(gfxgo.Pt(ah, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, cy-sw*0.5))
		b.LineTo(gfxgo.Pt(cx-sw*0.5, ah))
		b.LineTo(gfxgo.Pt(cx-hw, ah))
		b.Close()
	case "circularArrow", "leftCircularArrow", "leftRightCircularArrow":
		buildCircularArrowPath(&b, w, h, preset, avs)
	case "swooshArrow":
		ah := ss * dmlAdj(avs, "adj1", 25000, 5000, 50000) / 100000.0
		aw := ss * dmlAdj(avs, "adj2", 16667, 5000, 50000) / 100000.0
		b.MoveTo(gfxgo.Pt(0, h))
		b.QuadTo(gfxgo.Pt(w*0.22, h*0.18), gfxgo.Pt(w-aw, ah*0.6))
		b.LineTo(gfxgo.Pt(w-aw*1.2, 0))
		b.LineTo(gfxgo.Pt(w, ah*0.95))
		b.LineTo(gfxgo.Pt(w-aw*0.8, ah*2.1))
		b.LineTo(gfxgo.Pt(w-aw*0.95, ah*1.45))
		b.QuadTo(gfxgo.Pt(w*0.36, h*0.42), gfxgo.Pt(0, h))
		b.Close()
	case "curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "curvedDownArrow":
		return buildCurvedArrowParts(preset, w, h, avs)
	case "rightArrowCallout", "leftArrowCallout", "upArrowCallout", "downArrowCallout", "leftRightArrowCallout", "upDownArrowCallout", "quadArrowCallout":
		buildArrowCalloutPath(&b, w, h, preset, avs)
	case "callout1":
		return buildLineCalloutParts(w, h, avs, 1, false, false)
	case "callout2":
		return buildLineCalloutParts(w, h, avs, 2, false, false)
	case "callout3":
		return buildLineCalloutParts(w, h, avs, 3, false, false)
	case "accentCallout1":
		return buildLineCalloutParts(w, h, avs, 1, true, false)
	case "accentCallout2":
		return buildLineCalloutParts(w, h, avs, 2, true, false)
	case "accentCallout3":
		return buildLineCalloutParts(w, h, avs, 3, true, false)
	case "borderCallout1":
		return buildLineCalloutParts(w, h, avs, 1, false, true)
	case "borderCallout2":
		return buildLineCalloutParts(w, h, avs, 2, false, true)
	case "borderCallout3":
		return buildLineCalloutParts(w, h, avs, 3, false, true)
	case "accentBorderCallout1":
		return buildLineCalloutParts(w, h, avs, 1, true, true)
	case "accentBorderCallout2":
		return buildLineCalloutParts(w, h, avs, 2, true, true)
	case "accentBorderCallout3":
		return buildLineCalloutParts(w, h, avs, 3, true, true)
	case "wedgeRectCallout":
		tx := w * (0.5 + dmlAdj(avs, "adj1", -20833, -200000, 200000)/100000.0)
		ty := h * (0.5 + dmlAdj(avs, "adj2", 62500, -200000, 200000)/100000.0)
		buildWedgeCalloutPath(&b, w, h, 0, tx, ty)
	case "wedgeRoundRectCallout":
		tx := w * (0.5 + dmlAdj(avs, "adj1", -20833, -200000, 200000)/100000.0)
		ty := h * (0.5 + dmlAdj(avs, "adj2", 62500, -200000, 200000)/100000.0)
		r := ss * dmlAdj(avs, "adj3", 16667, 0, 50000) / 100000.0
		buildWedgeCalloutPath(&b, w, h, r, tx, ty)
	case "wedgeEllipseCallout":
		cx, cy := w*0.5, h*0.5
		rx, ry := w*0.5, h*0.5
		tx := w * (0.5 + dmlAdj(avs, "adj1", -20833, -200000, 200000)/100000.0)
		ty := h * (0.5 + dmlAdj(avs, "adj2", 62500, -200000, 200000)/100000.0)
		ang := math.Atan2((ty-cy)/math.Max(ry, 1e-6), (tx-cx)/math.Max(rx, 1e-6))
		gap := 0.22
		addEllipseArcRad(&b, cx, cy, rx, ry, ang+gap, 2*math.Pi-2*gap, true)
		b.LineTo(gfxgo.Pt(tx, ty))
		b.Close()
	case "cloudCallout":
		buildCloudOutline(&b, w, h)
		tx := w * (0.5 + dmlAdj(avs, "adj1", -20833, -200000, 200000)/100000.0)
		ty := h * (0.5 + dmlAdj(avs, "adj2", 62500, -200000, 200000)/100000.0)
		cx, cy := w*0.5, h*0.5
		b.AddCircle(gfxgo.Pt(cx+(tx-cx)*0.65, cy+(ty-cy)*0.65), ss*0.07)
		b.AddCircle(gfxgo.Pt(cx+(tx-cx)*0.82, cy+(ty-cy)*0.82), ss*0.045)
		b.AddCircle(gfxgo.Pt(tx, ty), ss*0.025)
	case "bracePair":
		r := math.Min(w*0.25, ss*dmlAdj(avs, "adj", 8333, 0, 25000)/100000.0)
		bw := math.Max(r*2, w*0.12)
		buildLeftBraceSubpath(&b, 0, bw, 0, h, r, h*0.5)
		buildRightBraceSubpath(&b, w-bw, w, 0, h, r, h*0.5)
		return singleGeomPart(b.Build(), "none", true)
	case "bracketPair":
		r := math.Min(w*0.5, ss*dmlAdj(avs, "adj", 16667, 0, 50000)/100000.0)
		b.MoveTo(gfxgo.Pt(r, 0))
		b.ConicTo(gfxgo.Pt(0, 0), gfxgo.Pt(0, r), k)
		b.LineTo(gfxgo.Pt(0, h-r))
		b.ConicTo(gfxgo.Pt(0, h), gfxgo.Pt(r, h), k)
		b.MoveTo(gfxgo.Pt(w-r, 0))
		b.ConicTo(gfxgo.Pt(w, 0), gfxgo.Pt(w, r), k)
		b.LineTo(gfxgo.Pt(w, h-r))
		b.ConicTo(gfxgo.Pt(w, h), gfxgo.Pt(w-r, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "leftBrace":
		r := math.Min(h*0.25, ss*dmlAdj(avs, "adj1", 8333, 0, 25000)/100000.0)
		midY := h * dmlAdj(avs, "adj2", 50000, 0, 100000) / 100000.0
		buildLeftBraceSubpath(&b, 0, w, 0, h, r, midY)
		return singleGeomPart(b.Build(), "none", true)
	case "rightBrace":
		r := math.Min(h*0.25, ss*dmlAdj(avs, "adj1", 8333, 0, 25000)/100000.0)
		midY := h * dmlAdj(avs, "adj2", 50000, 0, 100000) / 100000.0
		buildRightBraceSubpath(&b, 0, w, 0, h, r, midY)
		return singleGeomPart(b.Build(), "none", true)
	case "leftBracket":
		r := math.Min(h*0.5, ss*dmlAdj(avs, "adj", 8333, 0, 50000)/100000.0)
		b.MoveTo(gfxgo.Pt(w, 0))
		b.ConicTo(gfxgo.Pt(0, 0), gfxgo.Pt(0, r), k)
		b.LineTo(gfxgo.Pt(0, h-r))
		b.ConicTo(gfxgo.Pt(0, h), gfxgo.Pt(w, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "rightBracket":
		r := math.Min(h*0.5, ss*dmlAdj(avs, "adj", 8333, 0, 50000)/100000.0)
		b.MoveTo(gfxgo.Pt(0, 0))
		b.ConicTo(gfxgo.Pt(w, 0), gfxgo.Pt(w, r), k)
		b.LineTo(gfxgo.Pt(w, h-r))
		b.ConicTo(gfxgo.Pt(w, h), gfxgo.Pt(0, h), k)
		return singleGeomPart(b.Build(), "none", true)
	case "can":
		ry := math.Min(h*0.5, ss*dmlAdj(avs, "adj", 25000, 0, dmlMaxAdj(h, ss))/200000.0)
		b.MoveTo(gfxgo.Pt(0, ry))
		addEllipseArcRad(&b, w*0.5, ry, w*0.5, ry, math.Pi, math.Pi, false)
		b.LineTo(gfxgo.Pt(w, h-ry))
		addEllipseArcRad(&b, w*0.5, h-ry, w*0.5, ry, 0, math.Pi, false)
		b.Close()
		var topB gfxgo.PathBuilder
		topB.AddEllipse(gfxgo.Pt(w*0.5, ry), w*0.5, ry)
		return []dmlGeomPathPart{
			{Path: b.Build(), FillMode: "norm", Stroke: true},
			{Path: topB.Build(), FillMode: "lightenLess", Stroke: true},
		}
	case "cube":
		d := ss * dmlAdj(avs, "adj", 25000, 0, 100000) / 100000.0
		var frontB, topB, sideB gfxgo.PathBuilder
		frontB.AddRect(gfxgo.RectXYWH(0, d, w-d, h-d))
		topB.MoveTo(gfxgo.Pt(0, d))
		topB.LineTo(gfxgo.Pt(d, 0))
		topB.LineTo(gfxgo.Pt(w, 0))
		topB.LineTo(gfxgo.Pt(w-d, d))
		topB.Close()
		sideB.MoveTo(gfxgo.Pt(w-d, d))
		sideB.LineTo(gfxgo.Pt(w, 0))
		sideB.LineTo(gfxgo.Pt(w, h-d))
		sideB.LineTo(gfxgo.Pt(w-d, h))
		sideB.Close()
		return []dmlGeomPathPart{
			{Path: frontB.Build(), FillMode: "norm", Stroke: true},
			{Path: topB.Build(), FillMode: "lightenLess", Stroke: true},
			{Path: sideB.Build(), FillMode: "darkenLess", Stroke: true},
		}
	case "donut":
		t := ss * dmlAdj(avs, "adj", 25000, 0, 50000) / 100000.0
		cx, cy := w*0.5, h*0.5
		b.AddEllipse(gfxgo.Pt(cx, cy), w*0.5, h*0.5)
		irx, iry := w*0.5-t, h*0.5-t
		if irx > 0 && iry > 0 {
			addEllipseArcRad(&b, cx, cy, irx, iry, 0, -2*math.Pi, true)
			b.Close()
		}
	case "arc":
		st := dmlAngleRad(avs, "adj1", 16200000)
		en := dmlAngleRad(avs, "adj2", 0)
		sw := dmlSweepRad(st, en)
		rx, ry := w*0.5, h*0.5
		stP := dmlVisualToParamAngle(st, rx, ry)
		swP := dmlVisualToParamAngle(st+sw, rx, ry) - stP
		addEllipseArcRad(&b, rx, ry, rx, ry, stP, swP, true)
		return singleGeomPart(b.Build(), "none", true)
	case "chord":
		st := dmlAngleRad(avs, "adj1", 2700000)
		en := dmlAngleRad(avs, "adj2", 16200000)
		sw := dmlSweepRad(st, en)
		rx, ry := w*0.5, h*0.5
		stP := dmlVisualToParamAngle(st, rx, ry)
		swP := dmlVisualToParamAngle(st+sw, rx, ry) - stP
		addEllipseArcRad(&b, rx, ry, rx, ry, stP, swP, true)
		b.Close()
	case "pie":
		st := dmlAngleRad(avs, "adj1", 0)
		en := dmlAngleRad(avs, "adj2", 16200000)
		sw := dmlSweepRad(st, en)
		cx, cy, rx, ry := w*0.5, h*0.5, w*0.5, h*0.5
		stP := dmlVisualToParamAngle(st, rx, ry)
		swP := dmlVisualToParamAngle(st+sw, rx, ry) - stP
		b.MoveTo(gfxgo.Pt(cx, cy))
		b.LineTo(gfxgo.Pt(cx+rx*math.Cos(stP), cy+ry*math.Sin(stP)))
		addEllipseArcRad(&b, cx, cy, rx, ry, stP, swP, false)
		b.Close()
	case "heart":
		b.MoveTo(gfxgo.Pt(w*0.5, h*0.24))
		b.CubicTo(gfxgo.Pt(w*0.36, -h*0.04), gfxgo.Pt(0, h*0.06), gfxgo.Pt(0, h*0.34))
		b.CubicTo(gfxgo.Pt(0, h*0.62), gfxgo.Pt(w*0.28, h*0.78), gfxgo.Pt(w*0.5, h))
		b.CubicTo(gfxgo.Pt(w*0.72, h*0.78), gfxgo.Pt(w, h*0.62), gfxgo.Pt(w, h*0.34))
		b.CubicTo(gfxgo.Pt(w, h*0.06), gfxgo.Pt(w*0.64, -h*0.04), gfxgo.Pt(w*0.5, h*0.24))
		b.Close()
	case "lightningBolt":
		b.MoveTo(gfxgo.Pt(w*0.39, 0))
		b.LineTo(gfxgo.Pt(w*0.56, h*0.31))
		b.LineTo(gfxgo.Pt(w*0.49, h*0.35))
		b.LineTo(gfxgo.Pt(w*0.72, h*0.61))
		b.LineTo(gfxgo.Pt(w*0.64, h*0.65))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(w*0.43, h*0.72))
		b.LineTo(gfxgo.Pt(w*0.52, h*0.68))
		b.LineTo(gfxgo.Pt(w*0.24, h*0.45))
		b.LineTo(gfxgo.Pt(w*0.34, h*0.40))
		b.LineTo(gfxgo.Pt(0, h*0.18))
		b.Close()
	case "cloud":
		buildCloudOutline(&b, w, h)
	case "frame":
		t := ss * dmlAdj(avs, "adj1", 12500, 0, 50000) / 100000.0
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
		if w > 2*t && h > 2*t {
			b.MoveTo(gfxgo.Pt(t, t))
			b.LineTo(gfxgo.Pt(t, h-t))
			b.LineTo(gfxgo.Pt(w-t, h-t))
			b.LineTo(gfxgo.Pt(w-t, t))
			b.Close()
		}
	case "corner":
		t1 := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		t2 := w * dmlAdj(avs, "adj2", 50000, 0, 100000) / 100000.0
		b.MoveTo(gfxgo.Pt(0, 0))
		b.LineTo(gfxgo.Pt(t2, 0))
		b.LineTo(gfxgo.Pt(t2, h-t1))
		b.LineTo(gfxgo.Pt(w, h-t1))
		b.LineTo(gfxgo.Pt(w, h))
		b.LineTo(gfxgo.Pt(0, h))
		b.Close()
	case "bevel":
		t := ss * dmlAdj(avs, "adj", 12500, 0, 50000) / 100000.0
		return buildBevelFrameParts(w, h, t)
	default:
		b.AddRect(gfxgo.RectXYWH(0, 0, w, h))
	}
	return singleGeomPart(b.Build(), "norm", true)
}

// buildPresetGeometry 按ECMA-376预设几何名与调节手柄值构建合并后的高精度gfxgo.Path
// 入参: preset 预设几何名称, w 宽度, h 高度, avs 调节手柄数值表
// 返回: gfxgo.Path 合并后的矢量路径
func buildPresetGeometry(preset string, w, h float64, avs map[string]float64) gfxgo.Path {
	return mergeGeomPartsPath(buildPresetGeometryParts(preset, w, h, avs))
}

// dmlSafeTextRect 规范化内切文本矩形并确保宽高非零且处于图形边界内
// 入参: x 左上角横坐标, y 左上角纵坐标, rw 矩形宽度, rh 矩形高度, w 图形总宽度, h 图形总高度
// 返回: gfxgo.Rect 规范化后的安全文本排版矩形
func dmlSafeTextRect(x, y, rw, rh, w, h float64) gfxgo.Rect {
	if x < 0 {
		x = 0
	}
	if y < 0 {
		y = 0
	}
	minW := math.Min(1, w)
	minH := math.Min(1, h)
	if rw < minW {
		rw = minW
	}
	if rh < minH {
		rh = minH
	}
	if x+rw > w {
		if rw >= w {
			x = 0
			rw = w
		} else {
			x = w - rw
		}
	}
	if y+rh > h {
		if rh >= h {
			y = 0
			rh = h
		} else {
			y = h - rh
		}
	}
	return gfxgo.RectXYWH(x, y, rw, rh)
}

// presetStarTextRect 按星形角数默认内径与手柄值计算内切文本矩形
// 入参: w 图形宽度, h 图形高度, avs 调节手柄数值表, defAdj 默认内径调节值
// 返回: gfxgo.Rect 星形内切文本矩形
func presetStarTextRect(w, h float64, avs map[string]float64, defAdj float64) gfxgo.Rect {
	inner := 2.0 * dmlAdj(avs, "adj", defAdj, 0, 50000) / 100000.0
	half := math.Max(0.15, inner*0.5*0.70711)
	return dmlSafeTextRect(w*(0.5-half), h*(0.5-half), w*2*half, h*2*half, w, h)
}

// presetTextRect 返回全部187种ECMA-376预设几何对应的内切文本排版区域矩形
// 入参: preset 预设几何名称, w 图形宽度, h 图形高度, avs 调节手柄数值表
// 返回: gfxgo.Rect 内切文本排版区域矩形
func presetTextRect(preset string, w, h float64, avs map[string]float64) gfxgo.Rect {
	if w <= 0 || h <= 0 {
		return gfxgo.Rect{}
	}
	ss := math.Min(w, h)
	switch preset {
	case "", "rect", "flowChartProcess", "chartX", "chartPlus", "chartStar",
		"wedgeRectCallout", "callout1", "callout2", "callout3",
		"accentCallout1", "accentCallout2", "accentCallout3",
		"borderCallout1", "borderCallout2", "borderCallout3",
		"accentBorderCallout1", "accentBorderCallout2", "accentBorderCallout3",
		"line", "lineInv", "straightConnector1",
		"bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5",
		"curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5":
		return gfxgo.RectXYWH(0, 0, w, h)
	case "roundRect":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		ins := r * 0.29289
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "round1Rect":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		ins := r * 0.29289
		return dmlSafeTextRect(0, 0, w-ins, h, w, h)
	case "round2SameRect":
		ins1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0 * 0.29289
		ins2 := ss * dmlAdj(avs, "adj2", 0, 0, 50000) / 100000.0 * 0.29289
		ins := math.Max(ins1, ins2)
		return dmlSafeTextRect(ins, ins1, w-2*ins, h-ins1-ins2, w, h)
	case "round2DiagRect":
		ins1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0 * 0.29289
		ins2 := ss * dmlAdj(avs, "adj2", 0, 0, 50000) / 100000.0 * 0.29289
		ins := math.Max(ins1, ins2)
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "snip1Rect":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		return dmlSafeTextRect(0, 0, w-r*0.5, h, w, h)
	case "snip2SameRect":
		r1 := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 0, 0, 50000) / 100000.0
		mx := math.Max(r1, r2) * 0.5
		return dmlSafeTextRect(mx, r1*0.5, w-2*mx, h-(r1+r2)*0.5, w, h)
	case "snip2DiagRect":
		r1 := ss * dmlAdj(avs, "adj1", 0, 0, 50000) / 100000.0
		r2 := ss * dmlAdj(avs, "adj2", 16667, 0, 50000) / 100000.0
		mx := math.Max(r1, r2) * 0.5
		return dmlSafeTextRect(mx, mx, w-2*mx, h-2*mx, w, h)
	case "snipRoundRect":
		insL := ss * dmlAdj(avs, "adj1", 16667, 0, 50000) / 100000.0 * 0.29289
		insR := ss * dmlAdj(avs, "adj2", 16667, 0, 50000) / 100000.0 * 0.5
		insT := math.Max(insL, insR)
		return dmlSafeTextRect(insL, insT, w-insL-insR, h-insT, w, h)
	case "plaque":
		r := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		ins := r * 0.70711
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "wedgeRoundRectCallout":
		r := ss * dmlAdj(avs, "adj3", 16667, 0, 50000) / 100000.0
		ins := r * 0.29289
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "ellipse", "teardrop", "pie", "blockArc", "donut", "noSmoking", "chord", "arc",
		"smileyFace", "wedgeEllipseCallout",
		"flowChartConnector", "flowChartSummingJunction", "flowChartOr", "flowChartMagneticTape":
		return gfxgo.RectXYWH(w*0.14645, h*0.14645, w*0.7071, h*0.7071)
	case "pieWedge":
		return gfxgo.RectXYWH(w*0.35, h*0.35, w*0.65, h*0.65)
	case "sun":
		ray := ss * dmlAdj(avs, "adj", 25000, 12500, 46875) / 100000.0
		irx := math.Max(w*0.5-ray, 1) * 0.92 * 0.70711
		iry := math.Max(h*0.5-ray, 1) * 0.92 * 0.70711
		return dmlSafeTextRect(w*0.5-irx, h*0.5-iry, irx*2, iry*2, w, h)
	case "moon":
		adj := dmlAdj(avs, "adj", 50000, 0, 87500) / 100000.0
		return dmlSafeTextRect(w*0.14645*adj, h*0.18, w*adj*0.72, h*0.64, w, h)
	case "diamond", "flowChartDecision", "flowChartSort", "flowChartCollate", "gear6", "gear9":
		return gfxgo.RectXYWH(w*0.25, h*0.25, w*0.5, h*0.5)
	case "triangle":
		apexX := w * dmlAdj(avs, "adj", 50000, 0, 100000) / 100000.0
		return dmlSafeTextRect(apexX*0.5, h*0.5, w*0.5, h*0.5, w, h)
	case "flowChartExtract":
		return gfxgo.RectXYWH(w*0.25, h*0.5, w*0.5, h*0.5)
	case "rtTriangle":
		return gfxgo.RectXYWH(w*0.08333, h*0.5, w*0.41667, h*0.5)
	case "flowChartMerge", "flowChartOfflineStorage":
		return gfxgo.RectXYWH(w*0.25, 0, w*0.5, h*0.5)
	case "parallelogram":
		dx := math.Min(w, ss*dmlAdj(avs, "adj", 25000, 0, dmlMaxAdj(w, ss))/100000.0)
		if dx <= w*0.35 {
			return dmlSafeTextRect(dx, 0, w-2*dx, h, w, h)
		}
		mx := w * 0.35
		y0 := math.Min(h*0.4, h*(1.0-mx/dx))
		return dmlSafeTextRect(mx, y0, w-2*mx, h-2*y0, w, h)
	case "trapezoid":
		dx := math.Min(w*0.5, ss*dmlAdj(avs, "adj", 25000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		if dx <= w*0.35 {
			return dmlSafeTextRect(dx, 0, w-2*dx, h, w, h)
		}
		y0 := math.Min(h*0.5, h*(1.0-(w*0.35)/dx))
		mx := dx * (1.0 - y0/h)
		return dmlSafeTextRect(mx, y0, w-2*mx, h-y0, w, h)
	case "nonIsoscelesTrapezoid":
		maxW := dmlMaxAdj(w, ss)
		dx1 := math.Min(w, ss*dmlAdj(avs, "adj1", 25000, 0, maxW)/100000.0)
		dx2 := math.Min(w, ss*dmlAdj(avs, "adj2", 25000, 0, maxW)/100000.0)
		if dx1+dx2 <= w*0.7 {
			return dmlSafeTextRect(dx1, 0, w-dx1-dx2, h, w, h)
		}
		y0 := math.Min(h*0.4, h*(1.0-(w*0.7)/(dx1+dx2)))
		l := dx1 * (1.0 - y0/h)
		r := w - dx2*(1.0-y0/h)
		return dmlSafeTextRect(l, y0, r-l, h-2*y0, w, h)
	case "pentagon":
		return gfxgo.RectXYWH(w*0.2061, h*0.25, w*0.5878, h*0.6545)
	case "hexagon":
		dx := math.Min(w*0.5, ss*dmlAdj(avs, "adj", 25000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		if dx <= w*0.38 {
			return dmlSafeTextRect(dx, 0, w-2*dx, h, w, h)
		}
		y0 := math.Min(h*0.35, h*0.5*(1.0-(w*0.38)/dx))
		mx := dx * (1.0 - 2*y0/h)
		return dmlSafeTextRect(mx, y0, w-2*mx, h-2*y0, w, h)
	case "heptagon":
		return gfxgo.RectXYWH(w*0.1815, h*0.1815, w*0.637, h*0.637)
	case "octagon":
		ins := ss * dmlAdj(avs, "adj", 29289, 0, 50000) / 100000.0 * 0.5
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "decagon":
		return gfxgo.RectXYWH(w*0.1637, h*0.1637, w*0.6726, h*0.6726)
	case "dodecagon":
		return gfxgo.RectXYWH(w*0.1585, h*0.1585, w*0.683, h*0.683)
	case "plus":
		t := ss * dmlAdj(avs, "adj", 25000, 0, 50000) / 100000.0
		return dmlSafeTextRect(t, t, w-2*t, h-2*t, w, h)
	case "star4":
		return presetStarTextRect(w, h, avs, 12500)
	case "star5":
		return presetStarTextRect(w, h, avs, 19098)
	case "star6":
		return presetStarTextRect(w, h, avs, 25000)
	case "star7":
		return presetStarTextRect(w, h, avs, 34601)
	case "star8":
		return presetStarTextRect(w, h, avs, 37500)
	case "star10":
		return presetStarTextRect(w, h, avs, 42533)
	case "star12", "star16", "star24", "star32":
		return presetStarTextRect(w, h, avs, 37500)
	case "irregularSeal1":
		return gfxgo.RectXYWH(w*0.25, h*0.26, w*0.50, h*0.40)
	case "irregularSeal2":
		return gfxgo.RectXYWH(w*0.24, h*0.25, w*0.52, h*0.48)
	case "cube":
		d := ss * dmlAdj(avs, "adj", 25000, 0, 100000) / 100000.0
		return dmlSafeTextRect(0, d, w-d, h-d, w, h)
	case "can":
		ry := math.Min(h*0.5, ss*dmlAdj(avs, "adj", 25000, 0, dmlMaxAdj(h, ss))/200000.0)
		return dmlSafeTextRect(0, ry*2, w, h-ry*3, w, h)
	case "bevel":
		t := ss * dmlAdj(avs, "adj", 12500, 0, 50000) / 100000.0
		return dmlSafeTextRect(t, t, w-2*t, h-2*t, w, h)
	case "frame":
		t := ss * dmlAdj(avs, "adj1", 12500, 0, 50000) / 100000.0
		return dmlSafeTextRect(t, t, w-2*t, h-2*t, w, h)
	case "halfFrame":
		dy := math.Min(h, ss*dmlAdj(avs, "adj1", 33333, 0, dmlMaxAdj(h, ss))/100000.0)
		dx := math.Min(w, ss*dmlAdj(avs, "adj2", 33333, 0, dmlMaxAdj(w, ss))/100000.0)
		return dmlSafeTextRect(0, 0, math.Max(dx, w-dy), dy, w, h)
	case "corner":
		t1 := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		return dmlSafeTextRect(0, h-t1, w, t1, w, h)
	case "diagStripe":
		d := dmlAdj(avs, "adj", 50000, 0, 100000) / 100000.0
		return dmlSafeTextRect(w*d*0.5, h*d*0.5, w*(1.0-d)*0.5, h*(1.0-d)*0.5, w, h)
	case "foldedCorner":
		d := ss * dmlAdj(avs, "adj", 16667, 0, 50000) / 100000.0
		return dmlSafeTextRect(0, 0, w, h-d, w, h)
	case "actionButtonBlank", "actionButtonHome", "actionButtonHelp", "actionButtonInformation",
		"actionButtonForwardNext", "actionButtonBackPrevious", "actionButtonEnd", "actionButtonBeginning",
		"actionButtonReturn", "actionButtonDocument", "actionButtonSound", "actionButtonMovie":
		t := ss * dmlAdj(avs, "adj", 12500, 0, 35000) / 100000.0
		return dmlSafeTextRect(t, t, w-2*t, h-2*t, w, h)
	case "lightningBolt":
		return gfxgo.RectXYWH(w*0.34, h*0.36, w*0.30, h*0.30)
	case "funnel":
		return gfxgo.RectXYWH(w*0.18, h*0.20, w*0.64, h*0.38)
	case "cornerTabs", "squareTabs", "plaqueTabs":
		return gfxgo.RectXYWH(w*0.1, h*0.1, w*0.8, h*0.8)
	case "rightArrow":
		sh := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hw := math.Min(w, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		return dmlSafeTextRect(0, 0.5*(h-sh), w-hw*(sh/h), sh, w, h)
	case "leftArrow":
		sh := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hw := math.Min(w, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		ins := hw * (sh / h)
		return dmlSafeTextRect(ins, 0.5*(h-sh), w-ins, sh, w, h)
	case "upArrow":
		sw := w * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hh := math.Min(h, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(h, ss))/100000.0)
		ins := hh * (sw / w)
		return dmlSafeTextRect(0.5*(w-sw), ins, sw, h-ins, w, h)
	case "downArrow":
		sw := w * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hh := math.Min(h, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(h, ss))/100000.0)
		return dmlSafeTextRect(0.5*(w-sw), 0, sw, h-hh*(sw/w), w, h)
	case "leftRightArrow":
		sh := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hw := math.Min(w*0.5, ss*dmlAdj(avs, "adj2", 50000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		ins := hw * (sh / h)
		return dmlSafeTextRect(ins, 0.5*(h-sh), w-2*ins, sh, w, h)
	case "upDownArrow":
		sw := w * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hh := math.Min(h*0.5, ss*dmlAdj(avs, "adj2", 50000, 0, 0.5*dmlMaxAdj(h, ss))/100000.0)
		ins := hh * (sw / w)
		return dmlSafeTextRect(0.5*(w-sw), ins, sw, h-2*ins, w, h)
	case "homePlate":
		dx := math.Min(w, ss*dmlAdj(avs, "adj", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		return dmlSafeTextRect(0, 0, w-dx*0.5, h, w, h)
	case "chevron":
		dx := math.Min(w, ss*dmlAdj(avs, "adj", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		return dmlSafeTextRect(dx*0.5, 0, w-dx, h, w, h)
	case "stripedRightArrow":
		sh := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hw := math.Min(w*0.84375, ss*dmlAdj(avs, "adj2", 50000, 0, 0.84375*dmlMaxAdj(w, ss))/100000.0)
		x0 := w * 0.15625
		return dmlSafeTextRect(x0, 0.5*(h-sh), w-x0-hw*(sh/h), sh, w, h)
	case "notchedRightArrow":
		sh := h * dmlAdj(avs, "adj1", 50000, 0, 100000) / 100000.0
		hw := math.Min(w, ss*dmlAdj(avs, "adj2", 50000, 0, dmlMaxAdj(w, ss))/100000.0)
		notchX := math.Min(w-hw, hw*0.5)
		return dmlSafeTextRect(notchX*0.5, 0.5*(h-sh), w-hw*(sh/h)-notchX*0.5, sh, w, h)
	case "bentUpArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 0.5*dmlMaxAdj(w, ss))
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, dmlMaxAdj(h, ss)))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		return dmlSafeTextRect(0, h-sw, w-hw+sw*0.5, sw, w, h)
	case "bentArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, 100000))
		a3 := dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(w, ss))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := math.Min(w, ss*a3/100000.0)
		return dmlSafeTextRect(sw*0.5, hw-sw*0.5, w-ah*0.5-sw*0.5, sw, w, h)
	case "uturnArrow":
		maxWAdj := 0.5 * dmlMaxAdj(w, ss)
		sw := math.Min(w*0.45, ss*dmlAdj(avs, "adj1", 25000, 0, maxWAdj)/100000.0)
		ah := math.Min(h, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))/100000.0)
		ry := math.Max(0, math.Min(h-ah, w*0.42))
		return dmlSafeTextRect(0, ry, sw, h-ry, w, h)
	case "leftUpArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, 100000))
		a3 := dmlAdj(avs, "adj3", 25000, 0, math.Max(0, 100000-a2))
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		ah := ss * a3 / 100000.0
		return dmlSafeTextRect(ah*0.5, h-hw-sw*0.5, w-hw+sw*0.5-ah*0.5, sw, w, h)
	case "leftRightUpArrow":
		a2 := dmlAdj(avs, "adj2", 25000, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 25000, 0, math.Min(2*a2, 100000))
		maxA3 := math.Min(0.5*dmlMaxAdj(w, ss), math.Max(0, dmlMaxAdj(h, ss)-a2))
		ah := ss * dmlAdj(avs, "adj3", 25000, 0, maxA3) / 100000.0
		sw := ss * a1 / 100000.0
		hw := ss * a2 / 100000.0
		return dmlSafeTextRect(ah*0.5, h-hw-sw*0.5, w-ah, sw, w, h)
	case "quadArrow":
		a2 := dmlAdj(avs, "adj2", 22500, 0, 50000)
		a1 := dmlAdj(avs, "adj1", 22500, 0, math.Min(2*a2, 100000))
		ah := ss * dmlAdj(avs, "adj3", 22500, 0, math.Max(0, 50000-a1*0.5)) / 100000.0
		sw := ss * a1 / 100000.0
		return dmlSafeTextRect(ah*0.5, 0.5*(h-sw), w-ah, sw, w, h)
	case "rightArrowCallout":
		hl := math.Min(w, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(w, ss))/100000.0)
		bw := math.Min(w-hl, w*dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0)
		return dmlSafeTextRect(0, 0, bw, h, w, h)
	case "leftArrowCallout":
		hl := math.Min(w, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(w, ss))/100000.0)
		bx := math.Max(hl, w*(1.0-dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0))
		return dmlSafeTextRect(bx, 0, w-bx, h, w, h)
	case "upArrowCallout":
		hl := math.Min(h, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))/100000.0)
		by := math.Max(hl, h*(1.0-dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0))
		return dmlSafeTextRect(0, by, w, h-by, w, h)
	case "downArrowCallout":
		hl := math.Min(h, ss*dmlAdj(avs, "adj3", 25000, 0, dmlMaxAdj(h, ss))/100000.0)
		bh := math.Min(h-hl, h*dmlAdj(avs, "adj4", 64977, 0, 100000)/100000.0)
		return dmlSafeTextRect(0, 0, w, bh, w, h)
	case "leftRightArrowCallout":
		hl := math.Min(w*0.5, ss*dmlAdj(avs, "adj3", 25000, 0, 0.5*dmlMaxAdj(w, ss))/100000.0)
		bx := math.Max(hl, w*(0.5-dmlAdj(avs, "adj4", 48123, 0, 100000)/200000.0))
		return dmlSafeTextRect(bx, 0, w-2*bx, h, w, h)
	case "upDownArrowCallout":
		hl := math.Min(h*0.5, ss*dmlAdj(avs, "adj3", 25000, 0, 0.5*dmlMaxAdj(h, ss))/100000.0)
		by := math.Max(hl, h*(0.5-dmlAdj(avs, "adj4", 48123, 0, 100000)/200000.0))
		return dmlSafeTextRect(0, by, w, h-2*by, w, h)
	case "quadArrowCallout":
		hl := ss * dmlAdj(avs, "adj3", 18515, 0, 40000) / 100000.0
		box := math.Max(hl, ss*(0.5-dmlAdj(avs, "adj4", 48123, 10000, 90000)/200000.0))
		bx, by := math.Min(w*0.38, box), math.Min(h*0.38, box)
		return dmlSafeTextRect(bx, by, w-2*bx, h-2*by, w, h)
	case "circularArrow", "leftCircularArrow", "leftRightCircularArrow":
		return gfxgo.RectXYWH(w*0.20, h*0.20, w*0.60, h*0.60)
	case "curvedRightArrow":
		return gfxgo.RectXYWH(w*0.10, h*0.50, w*0.72, h*0.42)
	case "curvedLeftArrow":
		return gfxgo.RectXYWH(w*0.18, h*0.50, w*0.72, h*0.42)
	case "curvedDownArrow":
		return gfxgo.RectXYWH(w*0.08, h*0.10, w*0.42, h*0.72)
	case "curvedUpArrow":
		return gfxgo.RectXYWH(w*0.50, h*0.18, w*0.42, h*0.72)
	case "swooshArrow":
		return gfxgo.RectXYWH(w*0.18, h*0.18, w*0.64, h*0.44)
	case "leftBracket":
		insY := math.Min(h*0.5, ss*dmlAdj(avs, "adj", 8333, 0, 50000)/100000.0) * 0.29289
		return dmlSafeTextRect(w*0.29289, insY, w*0.70711, h-2*insY, w, h)
	case "rightBracket":
		insY := math.Min(h*0.5, ss*dmlAdj(avs, "adj", 8333, 0, 50000)/100000.0) * 0.29289
		return dmlSafeTextRect(0, insY, w*0.70711, h-2*insY, w, h)
	case "leftBrace":
		insY := math.Min(h*0.25, ss*dmlAdj(avs, "adj1", 8333, 0, 25000)/100000.0) * 0.29289
		return dmlSafeTextRect(w*0.5, insY, w*0.5, h-2*insY, w, h)
	case "rightBrace":
		insY := math.Min(h*0.25, ss*dmlAdj(avs, "adj1", 8333, 0, 25000)/100000.0) * 0.29289
		return dmlSafeTextRect(0, insY, w*0.5, h-2*insY, w, h)
	case "bracketPair":
		ins := math.Min(w*0.5, ss*dmlAdj(avs, "adj", 16667, 0, 50000)/100000.0) * 0.29289
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "bracePair":
		r := math.Min(w*0.25, ss*dmlAdj(avs, "adj", 8333, 0, 25000)/100000.0)
		bw := math.Max(r*2, w*0.12)
		return dmlSafeTextRect(bw*0.65, r*0.29289, w-bw*1.3, h-2*r*0.29289, w, h)
	case "ribbon", "ribbon2":
		bh := h * dmlAdj(avs, "adj1", 50000, 15000, 85000) / 100000.0
		bw := w * dmlAdj(avs, "adj2", 50000, 20000, 80000) / 100000.0
		y0 := h - bh
		if preset == "ribbon2" {
			y0 = 0
		}
		return dmlSafeTextRect(0.5*(w-bw), y0, bw, bh, w, h)
	case "ellipseRibbon":
		bw := w * dmlAdj(avs, "adj1", 25000, 10000, 45000) / 100000.0
		bh := h * dmlAdj(avs, "adj2", 50000, 20000, 75000) / 100000.0
		arch := h * dmlAdj(avs, "adj3", 12500, 0, 35000) / 100000.0
		return dmlSafeTextRect(bw, h-bh, w-2*bw, bh-arch, w, h)
	case "ellipseRibbon2":
		bw := w * dmlAdj(avs, "adj1", 25000, 10000, 45000) / 100000.0
		bh := h * dmlAdj(avs, "adj2", 50000, 20000, 75000) / 100000.0
		arch := h * dmlAdj(avs, "adj3", 12500, 0, 35000) / 100000.0
		return dmlSafeTextRect(bw, arch, w-2*bw, bh-arch, w, h)
	case "leftRightRibbon":
		bh := h * dmlAdj(avs, "adj1", 50000, 15000, 80000) / 100000.0
		bw := w * dmlAdj(avs, "adj2", 50000, 20000, 80000) / 100000.0
		return dmlSafeTextRect(0.5*(w-bw), 0.5*(h-bh), bw, bh, w, h)
	case "verticalScroll":
		r := math.Min(math.Min(w*0.2, h*0.2), ss*dmlAdj(avs, "adj", 12500, 2000, 25000)/100000.0)
		return dmlSafeTextRect(r*2, r, w-r*4, h-r*3, w, h)
	case "horizontalScroll":
		r := math.Min(math.Min(w*0.2, h*0.2), ss*dmlAdj(avs, "adj", 12500, 2000, 25000)/100000.0)
		return dmlSafeTextRect(r, r*2, w-r*3, h-r*4, w, h)
	case "wave":
		amp := h * dmlAdj(avs, "adj1", 12500, 0, 20000) / 100000.0
		shift := math.Abs(w * dmlAdj(avs, "adj2", 0, -20000, 20000) / 100000.0)
		return dmlSafeTextRect(shift, amp*2, w-2*shift, h-amp*4, w, h)
	case "doubleWave":
		amp := h * dmlAdj(avs, "adj1", 6250, 0, 12500) / 100000.0
		shift := math.Abs(w * dmlAdj(avs, "adj2", 0, -20000, 20000) / 100000.0)
		return dmlSafeTextRect(shift, amp*2, w-2*shift, h-amp*4, w, h)
	case "cloud", "cloudCallout":
		return gfxgo.RectXYWH(w*0.16, h*0.22, w*0.68, h*0.54)
	case "heart":
		return gfxgo.RectXYWH(w*0.22, h*0.24, w*0.56, h*0.46)
	case "flowChartAlternateProcess":
		ins := ss * 0.16667 * 0.29289
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "flowChartTerminator":
		ins := math.Min(w*0.5, h*0.5) * 0.29289
		return dmlSafeTextRect(ins, ins, w-2*ins, h-2*ins, w, h)
	case "flowChartInputOutput", "flowChartPreparation", "flowChartManualOperation":
		return gfxgo.RectXYWH(w*0.2, 0, w*0.6, h)
	case "flowChartDocument":
		return gfxgo.RectXYWH(0, 0, w, h*0.78)
	case "flowChartMultidocument":
		return gfxgo.RectXYWH(0, h*0.16, w*0.84, h*0.6552)
	case "flowChartPredefinedProcess":
		return gfxgo.RectXYWH(w*0.125, 0, w*0.75, h)
	case "flowChartInternalStorage":
		return gfxgo.RectXYWH(w*0.125, h*0.125, w*0.875, h*0.875)
	case "flowChartManualInput", "flowChartPunchedCard":
		return gfxgo.RectXYWH(0, h*0.2, w, h*0.8)
	case "flowChartPunchedTape":
		return gfxgo.RectXYWH(0, h*0.22, w, h*0.56)
	case "flowChartOffpageConnector":
		return gfxgo.RectXYWH(0, 0, w, h*0.8)
	case "flowChartMagneticDisk":
		return gfxgo.RectXYWH(0, h*0.33333, w, h*0.5)
	case "flowChartMagneticDrum", "flowChartOnlineStorage", "flowChartDisplay":
		return gfxgo.RectXYWH(w*0.16667, 0, w*0.66667, h)
	case "flowChartDelay":
		return gfxgo.RectXYWH(0, h*0.14645, w*0.85355, h*0.7071)
	case "mathPlus":
		t := math.Min(ss*0.9, ss*dmlAdj(avs, "adj1", 23520, 5000, 90000)/100000.0)
		return dmlSafeTextRect(w*0.14, 0.5*(h-t), w*0.72, t, w, h)
	case "mathMinus":
		t := math.Min(h*0.9, h*dmlAdj(avs, "adj1", 23520, 5000, 90000)/100000.0)
		return dmlSafeTextRect(w*0.13, 0.5*(h-t), w*0.74, t, w, h)
	case "mathMultiply":
		t := math.Min(ss*0.5, ss*dmlAdj(avs, "adj1", 23520, 5000, 50000)/100000.0)
		d := t * 0.70711
		return dmlSafeTextRect(w*0.5-d, h*0.5-d, d*2, d*2, w, h)
	case "mathDivide":
		t := math.Min(h*0.4, h*dmlAdj(avs, "adj1", 23520, 5000, 40000)/100000.0)
		return dmlSafeTextRect(w*0.13, 0.5*(h-t), w*0.74, t, w, h)
	case "mathEqual":
		t := math.Min(h*0.35, h*dmlAdj(avs, "adj1", 23520, 5000, 35000)/100000.0)
		gap := h * dmlAdj(avs, "adj2", 11760, 2000, 40000) / 100000.0
		return dmlSafeTextRect(w*0.13, 0.5*h-gap*0.5-t, w*0.74, 2*t+gap, w, h)
	case "mathNotEqual":
		t := math.Min(h*0.35, h*dmlAdj(avs, "adj1", 23520, 5000, 35000)/100000.0)
		gap := h * dmlAdj(avs, "adj3", 11760, 2000, 40000) / 100000.0
		return dmlSafeTextRect(w*0.13, 0.5*h-gap*0.5-t, w*0.74, 2*t+gap, w, h)
	}
	return gfxgo.RectXYWH(0, 0, w, h)
}

// evalDMLGeomArg 从几何变量环境或数字字面量求值公式操作数并拦截NaN/Inf
// 入参: tok 变量名或数值字面量, env 几何变量求值环境
// 返回: float64 求值后的有限浮点数值
func evalDMLGeomArg(tok string, env map[string]float64) float64 {
	if v, ok := env[tok]; ok {
		if isFiniteFloat(v) {
			return v
		}
		return 0
	}
	if v, err := strconv.ParseFloat(tok, 64); err == nil && isFiniteFloat(v) {
		return v
	}
	return 0
}

// dmlSplitFormulaTokens 零堆分配拆分ECMA-376或VML公式指令的最多4个空白分隔词元
// 入参: fmla 公式字符串
// 返回: [4]string 词元数组, int 实际词元数
func dmlSplitFormulaTokens(fmla string) ([4]string, int) {
	var toks [4]string
	cnt := 0
	n := len(fmla)
	i := 0
	for i < n && cnt < 4 {
		for i < n && (fmla[i] == ' ' || fmla[i] == '\t' || fmla[i] == '\n' || fmla[i] == '\r') {
			i++
		}
		if i >= n {
			break
		}
		st := i
		for i < n && fmla[i] != ' ' && fmla[i] != '\t' && fmla[i] != '\n' && fmla[i] != '\r' {
			i++
		}
		toks[cnt] = fmla[st:i]
		cnt++
	}
	return toks, cnt
}

// dmlLookupBuiltinGeomVar 零分配查询ECMA-376全部内置几何常量与形状尺寸变量
// 入参: tok 变量名, w 图形宽度, h 图形高度, ss 最小边长, ls 最大边长
// 返回: float64 变量值, bool 是否属于形状级EMU单位, bool 是否命中内置变量
func dmlLookupBuiltinGeomVar(tok string, w, h, ss, ls float64) (float64, bool, bool) {
	switch tok {
	case "w":
		return w, true, true
	case "h":
		return h, true, true
	case "l":
		return 0, false, true
	case "t":
		return 0, false, true
	case "r":
		return w, true, true
	case "b":
		return h, true, true
	case "hc":
		return w * 0.5, true, true
	case "vc":
		return h * 0.5, true, true
	case "wd2":
		return w / 2, true, true
	case "wd3":
		return w / 3, true, true
	case "wd4":
		return w / 4, true, true
	case "wd5":
		return w / 5, true, true
	case "wd6":
		return w / 6, true, true
	case "wd8":
		return w / 8, true, true
	case "wd10":
		return w / 10, true, true
	case "wd12":
		return w / 12, true, true
	case "wd32":
		return w / 32, true, true
	case "hd2":
		return h / 2, true, true
	case "hd3":
		return h / 3, true, true
	case "hd4":
		return h / 4, true, true
	case "hd5":
		return h / 5, true, true
	case "hd6":
		return h / 6, true, true
	case "hd8":
		return h / 8, true, true
	case "hd10":
		return h / 10, true, true
	case "hd12":
		return h / 12, true, true
	case "ss":
		return ss, true, true
	case "ls":
		return ls, true, true
	case "ssd2":
		return ss / 2, true, true
	case "ssd4":
		return ss / 4, true, true
	case "ssd6":
		return ss / 6, true, true
	case "ssd8":
		return ss / 8, true, true
	case "ssd16":
		return ss / 16, true, true
	case "ssd32":
		return ss / 32, true, true
	case "cd2":
		return 10800000, false, true
	case "cd4":
		return 5400000, false, true
	case "cd8":
		return 2700000, false, true
	case "3cd4":
		return 16200000, false, true
	case "3cd8":
		return 8100000, false, true
	case "5cd8":
		return 13500000, false, true
	case "7cd8":
		return 18900000, false, true
	}
	return 0, false, false
}

// evalDMLCustomGeomEnvFast 在无map与无strings.Fields的快速环境中求值全部调整手柄与导引公式
// 入参: env 目标几何求值环境指针, geom 自定义几何定义, w 图形宽度(EMU), h 图形高度(EMU)
func evalDMLCustomGeomEnvFast(env *dmlGeomEnv, geom dmlCustomGeom, w, h float64) {
	env.init(w, h)
	for _, g := range geom.AvLst {
		if g.Name != "" {
			val, emu := env.evalFormulaAndUnit(g.Formula)
			env.set(g.Name, val, emu)
		}
	}
	for _, g := range geom.GdLst {
		if g.Name != "" {
			val, emu := env.evalFormulaAndUnit(g.Formula)
			env.set(g.Name, val, emu)
		}
	}
}

// evalDMLGeomFormula 按ECMA-376公式指令求值单个指引表达式并拦截NaN/Inf溢出结果
// 入参: fmla ECMA-376几何公式表达式, env 几何变量求值环境
// 返回: float64 公式计算结果（非有限结果归零）
func evalDMLGeomFormula(fmla string, env map[string]float64) float64 {
	toks, cnt := dmlSplitFormulaTokens(fmla)
	if cnt == 0 {
		return 0
	}
	op := toks[0]
	arg := func(i int) float64 {
		if i < cnt {
			return evalDMLGeomArg(toks[i], env)
		}
		return 0
	}
	const angScale = math.Pi / 10800000.0
	var res float64
	switch op {
	case "val":
		res = arg(1)
	case "*/":
		z := arg(3)
		if z == 0 {
			return 0
		}
		res = (arg(1) * arg(2)) / z
	case "+-":
		res = arg(1) + arg(2) - arg(3)
	case "+/":
		z := arg(3)
		if z == 0 {
			return 0
		}
		res = (arg(1) + arg(2)) / z
	case "?:":
		if arg(1) > 0 {
			res = arg(2)
		} else {
			res = arg(3)
		}
	case "abs":
		res = math.Abs(arg(1))
	case "min":
		res = math.Min(arg(1), arg(2))
	case "max":
		res = math.Max(arg(1), arg(2))
	case "sin":
		res = arg(1) * math.Sin(arg(2)*angScale)
	case "cos":
		res = arg(1) * math.Cos(arg(2)*angScale)
	case "tan":
		res = arg(1) * math.Tan(arg(2)*angScale)
	case "at2":
		res = math.Atan2(arg(2), arg(1)) / angScale
	case "cat2":
		res = arg(1) * math.Cos(math.Atan2(arg(3), arg(2)))
	case "sat2":
		res = arg(1) * math.Sin(math.Atan2(arg(3), arg(2)))
	case "sqrt":
		v := arg(1)
		if v <= 0 {
			return 0
		}
		res = math.Sqrt(v)
	case "mod":
		x, y, z := arg(1), arg(2), arg(3)
		res = math.Sqrt(x*x + y*y + z*z)
	case "pin":
		x, y, z := arg(1), arg(2), arg(3)
		if y < x {
			res = x
		} else if y > z {
			res = z
		} else {
			res = y
		}
	default:
		res = evalDMLGeomArg(op, env)
	}
	if !isFiniteFloat(res) {
		return 0
	}
	return res
}

// initDMLGeomEnv 构建ECMA-376内置几何变量求值环境
// 入参: w 图形宽度, h 图形高度
// 返回: map[string]float64 初始化后的内置几何变量映射表
func initDMLGeomEnv(w, h float64) map[string]float64 {
	ss := math.Min(w, h)
	ls := math.Max(w, h)
	return map[string]float64{
		"w":     w,
		"h":     h,
		"l":     0,
		"t":     0,
		"r":     w,
		"b":     h,
		"hc":    w * 0.5,
		"vc":    h * 0.5,
		"wd2":   w / 2,
		"wd3":   w / 3,
		"wd4":   w / 4,
		"wd5":   w / 5,
		"wd6":   w / 6,
		"wd8":   w / 8,
		"wd10":  w / 10,
		"wd12":  w / 12,
		"wd32":  w / 32,
		"hd2":   h / 2,
		"hd3":   h / 3,
		"hd4":   h / 4,
		"hd5":   h / 5,
		"hd6":   h / 6,
		"hd8":   h / 8,
		"hd10":  h / 10,
		"hd12":  h / 12,
		"ss":    ss,
		"ls":    ls,
		"ssd2":  ss / 2,
		"ssd4":  ss / 4,
		"ssd6":  ss / 6,
		"ssd8":  ss / 8,
		"ssd16": ss / 16,
		"ssd32": ss / 32,
		"cd2":   10800000,
		"cd4":   5400000,
		"cd8":   2700000,
		"3cd4":  16200000,
		"3cd8":  8100000,
		"5cd8":  13500000,
		"7cd8":  18900000,
	}
}

// evalDMLCustomGeomEnv 求值自定义几何全部调整手柄与公式指引并输出变量环境
// 入参: geom 自定义几何定义, w 图形宽度, h 图形高度
// 返回: map[string]float64 求值后的几何变量映射表
func evalDMLCustomGeomEnv(geom dmlCustomGeom, w, h float64) map[string]float64 {
	env, _ := evalDMLCustomGeomEnvWithUnit(geom, w, h)
	return env
}

// evalDMLCustomGeomEnvWithUnit 求值自定义几何导引并追踪各变量是否依赖形状级EMU尺寸坐标
// 入参: geom 自定义几何定义, w 图形宽度(EMU), h 图形高度(EMU)
// 返回: map[string]float64 求值后的几何变量映射表, map[string]bool 形状级EMU导引标识映射表
func evalDMLCustomGeomEnvWithUnit(geom dmlCustomGeom, w, h float64) (map[string]float64, map[string]bool) {
	var fast dmlGeomEnv
	evalDMLCustomGeomEnvFast(&fast, geom, w, h)
	env := initDMLGeomEnv(w, h)
	isShapeEMU := map[string]bool{
		"w": true, "h": true, "r": true, "b": true, "hc": true, "vc": true,
		"wd2": true, "wd3": true, "wd4": true, "wd5": true, "wd6": true, "wd8": true, "wd10": true, "wd12": true, "wd32": true,
		"hd2": true, "hd3": true, "hd4": true, "hd5": true, "hd6": true, "hd8": true, "hd10": true, "hd12": true,
		"ss": true, "ls": true, "ssd2": true, "ssd4": true, "ssd6": true, "ssd8": true, "ssd16": true, "ssd32": true,
	}
	for _, gv := range fast.vars {
		env[gv.name] = gv.val
		isShapeEMU[gv.name] = gv.shapeEMU
	}
	return env, isShapeEMU
}

// buildCustomGeometryParts 求值<a:custGeom>公式与路径命令，分离外框EMU导引求值环境与子<a:path w h>局部缩放坐标
// 入参: geom 自定义几何定义, w 图形宽度(pt), h 图形高度(pt)
// 返回: []dmlGeomPathPart 求值生成的子路径片段切片
func buildCustomGeometryParts(geom dmlCustomGeom, w, h float64) []dmlGeomPathPart {
	if !isFiniteFloat(w) || !isFiniteFloat(h) {
		return nil
	}
	wEMU, hEMU := w*emuPerPt, h*emuPerPt
	var baseEnv dmlGeomEnv
	evalDMLCustomGeomEnvFast(&baseEnv, geom, wEMU, hEMU)
	const angScale = math.Pi / 10800000.0
	const invEMU = 1.0 / emuPerPt
	parts := make([]dmlGeomPathPart, 0, len(geom.Paths))
	for _, gp := range geom.Paths {
		var b gfxgo.PathBuilder
		sx, sy := invEMU, invEMU
		hasLocalW := gp.W > 0
		hasLocalH := gp.H > 0
		if (hasLocalW && !isFiniteFloat(gp.W)) || (hasLocalH && !isFiniteFloat(gp.H)) {
			continue
		}
		if hasLocalW {
			sx = w / gp.W
		}
		if hasLocalH {
			sy = h / gp.H
		}
		if !isFiniteFloat(sx) || !isFiniteFloat(sy) {
			continue
		}
		evalCoord := func(arg string, isX bool) float64 {
			s := strings.TrimSpace(arg)
			if s == "" {
				return 0
			}
			v, isEMU, found := baseEnv.evalArg(s)
			var res float64
			if found && isEMU {
				res = v * invEMU
			} else if isX {
				res = v * sx
			} else {
				res = v * sy
			}
			if !isFiniteFloat(res) {
				return 0
			}
			return res
		}
		var curX, curY float64
		var startX, startY float64
		hasPoint := false
		for _, cmd := range gp.Cmds {
			switch cmd.Kind {
			case dmlCmdMoveTo:
				curX = evalCoord(cmd.Pts[0][0], true)
				curY = evalCoord(cmd.Pts[0][1], false)
				startX, startY = curX, curY
				hasPoint = true
				b.MoveTo(gfxgo.Pt(curX, curY))
			case dmlCmdLnTo:
				curX = evalCoord(cmd.Pts[0][0], true)
				curY = evalCoord(cmd.Pts[0][1], false)
				if !hasPoint {
					startX, startY = curX, curY
					hasPoint = true
					b.MoveTo(gfxgo.Pt(curX, curY))
				} else {
					b.LineTo(gfxgo.Pt(curX, curY))
				}
			case dmlCmdQuadBezTo:
				cX := evalCoord(cmd.Pts[0][0], true)
				cY := evalCoord(cmd.Pts[0][1], false)
				curX = evalCoord(cmd.Pts[1][0], true)
				curY = evalCoord(cmd.Pts[1][1], false)
				if !hasPoint {
					startX, startY = 0, 0
					hasPoint = true
					b.MoveTo(gfxgo.Pt(0, 0))
				}
				b.QuadTo(gfxgo.Pt(cX, cY), gfxgo.Pt(curX, curY))
			case dmlCmdCubicBezTo:
				c1X := evalCoord(cmd.Pts[0][0], true)
				c1Y := evalCoord(cmd.Pts[0][1], false)
				c2X := evalCoord(cmd.Pts[1][0], true)
				c2Y := evalCoord(cmd.Pts[1][1], false)
				curX = evalCoord(cmd.Pts[2][0], true)
				curY = evalCoord(cmd.Pts[2][1], false)
				if !hasPoint {
					startX, startY = 0, 0
					hasPoint = true
					b.MoveTo(gfxgo.Pt(0, 0))
				}
				b.CubicTo(gfxgo.Pt(c1X, c1Y), gfxgo.Pt(c2X, c2Y), gfxgo.Pt(curX, curY))
			case dmlCmdArcTo:
				rx := math.Abs(evalCoord(cmd.WR, true))
				ry := math.Abs(evalCoord(cmd.HR, false))
				stVal, _, _ := baseEnv.evalArg(strings.TrimSpace(cmd.StAng))
				swVal, _, _ := baseEnv.evalArg(strings.TrimSpace(cmd.SwAng))
				stRad := stVal * angScale
				swRad := swVal * angScale
				if isFiniteFloat(rx) && isFiniteFloat(ry) && isFiniteFloat(stRad) && isFiniteFloat(swRad) && rx > 0 && ry > 0 && math.Abs(swRad) > 1e-9 {
					effVisSw := normalizeEllipseSweepRad(swRad)
					stParam := dmlVisualToParamAngle(stRad, rx, ry)
					effSw := dmlVisualToParamAngle(stRad+effVisSw, rx, ry) - stParam
					if !hasPoint {
						startX, startY = curX, curY
						hasPoint = true
						b.MoveTo(gfxgo.Pt(curX, curY))
					}
					cx := curX - rx*math.Cos(stParam)
					cy := curY - ry*math.Sin(stParam)
					addEllipseArcRad(&b, cx, cy, rx, ry, stParam, effSw, false)
					endParam := stParam + effSw
					curX = cx + rx*math.Cos(endParam)
					curY = cy + ry*math.Sin(endParam)
				}
			case dmlCmdClose:
				b.Close()
				curX, curY = startX, startY
			}
		}
		if p := b.Build(); !p.Empty() {
			fillMode := gp.Fill
			if fillMode == "" {
				fillMode = "norm"
			}
			parts = append(parts, dmlGeomPathPart{
				Path:        p,
				FillMode:    fillMode,
				Stroke:      gp.Stroke,
				NoExtrusion: !gp.ExtrusionOK,
			})
		}
	}
	return parts
}

// buildCustomGeometry 求值<a:custGeom>公式与路径命令并构建合并gfxgo.Path
// 入参: geom 自定义几何定义, w 图形宽度, h 图形高度
// 返回: gfxgo.Path 合并后的自定义几何路径
func buildCustomGeometry(geom dmlCustomGeom, w, h float64) gfxgo.Path {
	return mergeGeomPartsPath(buildCustomGeometryParts(geom, w, h))
}

// arrowEndScale 将ECMA-376箭头宽高档位sm/med/lg映射为线宽倍率
// 入参: size 箭头尺寸档位（sm、med或lg）
// 返回: float64 对应的线宽倍率
func arrowEndScale(size string) float64 {
	switch strings.ToLower(strings.TrimSpace(size)) {
	case "sm":
		return 2.0
	case "lg":
		return 5.0
	default:
		return 3.0
	}
}

// appendConnectorQuarterArc 为弯曲连接线追加精确四分之一椭圆弧段并在零半径或共线超界退化时平滑回退直线保持切线连续
// 入参: b 目标路径构造器, cur 当前起点坐标, ctrl 切线交点控制坐标, end 目标终点坐标, k 四分之一椭圆有理权重
// 返回: gfxgo.Point 追加后的新当前点坐标
func appendConnectorQuarterArc(b *gfxgo.PathBuilder, cur, ctrl, end gfxgo.Point, k float64) gfxgo.Point {
	dx1, dy1 := ctrl.X-cur.X, ctrl.Y-cur.Y
	dx2, dy2 := end.X-ctrl.X, end.Y-ctrl.Y
	len1 := math.Hypot(dx1, dy1)
	len2 := math.Hypot(dx2, dy2)
	if len1 <= 1e-6 && len2 <= 1e-6 {
		return cur
	}
	if len1 <= 1e-6 || len2 <= 1e-6 {
		if cur.Dist(end) > 1e-6 {
			b.LineTo(end)
			return end
		}
		return cur
	}
	cross := math.Abs(dx1*dy2 - dy1*dx2)
	if cross <= 1e-6*len1*len2 {
		if cur.Dist(ctrl) > 1e-6 {
			b.LineTo(ctrl)
		}
		if ctrl.Dist(end) > 1e-6 {
			b.LineTo(end)
		}
		return end
	}
	b.ConicTo(ctrl, end, k)
	return end
}

// arrowShortenLength 计算主线端点需要回缩的距离（含方帽与圆帽外延）以防止粗线端点穿出箭头尖端
// 入参: end 线条端点箭头规格, strokeW 主线描边宽度pt
// 返回: float64 端点回缩长度pt
func arrowShortenLength(end dmlLineEnd, strokeW float64) float64 {
	if !isArrowLineEnd(end) {
		return 0
	}
	sw := math.Max(strokeW, 1.0)
	l := sw * arrowEndScale(end.Length)
	base := 0.0
	switch end.Type {
	case "triangle":
		base = l * 0.85
	case "stealth":
		base = l * 0.62
	case "arrow", "open":
		base = sw * 0.75
	case "diamond":
		base = l * 0.45
	case "oval":
		return 0
	default:
		base = l * 0.75
	}
	if end.Cap == gfxgo.CapSquare || end.Cap == gfxgo.CapRound {
		base += 0.5 * math.Max(strokeW, 0)
	}
	return base
}

// trimOpenPathEnds 调用底层精确弧长算法修剪开放子路径首尾并完整保留原生曲线段
// 入参: p 原始矢量路径, headTrim 起点回缩弧长, tailTrim 终点回缩弧长
// 返回: gfxgo.Path 修剪回缩后的路径
func trimOpenPathEnds(p gfxgo.Path, headTrim, tailTrim float64) gfxgo.Path {
	if p.Empty() || (headTrim <= 0 && tailTrim <= 0) {
		return p
	}
	return p.TrimEnds(headTrim, tailTrim)
}

// buildLineArrowHeadEx 按完整端点规格（类型与w/len 9种尺寸组合）生成箭头路径并标识是否采用真折线描边
// 入参: tip 箭头尖端坐标, dir 朝外切向方向向量, end 线条端点规格, strokeW 主线描边宽度pt
// 返回: gfxgo.Path 箭头矢量路径, bool 是否仅以开放折线描边绘制
func buildLineArrowHeadEx(tip, dir gfxgo.Point, end dmlLineEnd, strokeW float64) (gfxgo.Path, bool) {
	if !isArrowLineEnd(end) {
		return gfxgo.Path{}, false
	}
	u := dir.Norm()
	if u.LenSq() <= 1e-12 {
		return gfxgo.Path{}, false
	}
	n := gfxgo.Pt(-u.Y, u.X)
	sw := math.Max(strokeW, 1.0)
	l := sw * arrowEndScale(end.Length)
	hw := sw * arrowEndScale(end.Width) * 0.5
	var b gfxgo.PathBuilder
	switch end.Type {
	case "triangle":
		base := tip.Sub(u.Scale(l))
		b.MoveTo(tip)
		b.LineTo(base.Add(n.Scale(hw)))
		b.LineTo(base.Sub(n.Scale(hw)))
		b.Close()
		return b.Build(), false
	case "stealth":
		back := tip.Sub(u.Scale(l))
		notch := tip.Sub(u.Scale(l * 0.65))
		b.MoveTo(tip)
		b.LineTo(back.Add(n.Scale(hw)))
		b.LineTo(notch)
		b.LineTo(back.Sub(n.Scale(hw)))
		b.Close()
		return b.Build(), false
	case "diamond":
		hl := l * 0.5
		mid := tip
		front := tip.Add(u.Scale(hl))
		tail := tip.Sub(u.Scale(hl))
		b.MoveTo(front)
		b.LineTo(mid.Add(n.Scale(hw)))
		b.LineTo(tail)
		b.LineTo(mid.Sub(n.Scale(hw)))
		b.Close()
		return b.Build(), false
	case "oval":
		var ell gfxgo.PathBuilder
		ell.AddEllipse(gfxgo.Pt(0, 0), l*0.5, hw)
		ang := math.Atan2(u.Y, u.X)
		m := gfxgo.Translate(tip.X, tip.Y).Mul(gfxgo.Rotate(ang))
		return ell.Build().Transform(m), false
	case "arrow", "open":
		back := tip.Sub(u.Scale(l))
		b.MoveTo(back.Add(n.Scale(hw)))
		b.LineTo(tip)
		b.LineTo(back.Sub(n.Scale(hw)))
		return b.Build(), true
	default:
		base := tip.Sub(u.Scale(l))
		b.MoveTo(tip)
		b.LineTo(base.Add(n.Scale(hw)))
		b.LineTo(base.Sub(n.Scale(hw)))
		b.Close()
		return b.Build(), false
	}
}

// gdiColorRef 从Windows COLORREF低三字节构造不透明gfxgo.Color
// 入参: v 32位Windows COLORREF颜色值
// 返回: gfxgo.Color 不透明颜色值
func gdiColorRef(v uint32) gfxgo.Color {
	return rgb8Color(uint8(v&0xFF), uint8((v>>8)&0xFF), uint8((v>>16)&0xFF))
}

// gdiPenDashes 根据Windows画笔样式返回基础虚线模式
// 入参: style GDI画笔样式标志位, width 画笔宽度
// 返回: []float64 虚线交替段长度切片，实线返回nil
func gdiPenDashes(style uint32, width float64) []float64 {
	sw := math.Max(width, 1.0)
	switch style & emfPenStyleMask {
	case 1:
		return []float64{4 * sw, 3 * sw}
	case 2:
		return []float64{sw, 2 * sw}
	case 3:
		return []float64{4 * sw, 2 * sw, sw, 2 * sw}
	case 4:
		return []float64{4 * sw, 2 * sw, sw, 2 * sw, sw, 2 * sw}
	}
	return nil
}

// readEMFXFormChecked 从24字节EMF XFORM结构解码仿射变换矩阵并校验全部分量为有限实数
// 入参: b 24字节EMF XFORM原始字节切片
// 返回: gfxgo.Matrix 解码后的仿射变换矩阵, bool 是否全部为有限实数
func readEMFXFormChecked(b []byte) (gfxgo.Matrix, bool) {
	if len(b) < 24 {
		return gfxgo.Identity(), false
	}
	m11 := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[0:4])))
	m12 := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[4:8])))
	m21 := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[8:12])))
	m22 := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[12:16])))
	dx := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[16:20])))
	dy := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[20:24])))
	if !isFiniteFloat(m11) || !isFiniteFloat(m12) || !isFiniteFloat(m21) || !isFiniteFloat(m22) || !isFiniteFloat(dx) || !isFiniteFloat(dy) {
		return gfxgo.Identity(), false
	}
	return gfxgo.Affine(m11, m12, m21, m22, dx, dy), true
}

// appendPolygonToBuilder 将点列追加为折线或闭合多边形子路径
// 入参: pb 目标路径构造器, pts 顶点坐标切片, closePath 是否闭合为多边形
func appendPolygonToBuilder(pb *gfxgo.PathBuilder, pts []gfxgo.Point, closePath bool) {
	if len(pts) == 0 {
		return
	}
	pb.MoveTo(pts[0])
	for i := 1; i < len(pts); i++ {
		pb.LineTo(pts[i])
	}
	if closePath {
		pb.Close()
	}
}

// appendPolyBezierToBuilder 将三次贝塞尔控制点列追加至路径构造器
// 入参: pb 目标路径构造器, pts 控制点与终点坐标切片, moveFirst 首点是否作为MoveTo起点
func appendPolyBezierToBuilder(pb *gfxgo.PathBuilder, pts []gfxgo.Point, moveFirst bool) {
	idx := 0
	if moveFirst {
		if len(pts) < 4 {
			return
		}
		pb.MoveTo(pts[0])
		idx = 1
	}
	for idx+2 < len(pts) {
		pb.CubicTo(pts[idx], pts[idx+1], pts[idx+2])
		idx += 3
	}
}

// dmlWarpAdj 读取艺术字变形调节手柄值并归一化到[lo,hi]范围（默认单位1/100000）
// 入参: adj 调整手柄参数映射, name 手柄名称, def 默认归一化值, lo 最小下界, hi 最大上界
// 返回: float64 裁剪后的归一化调节值
func dmlWarpAdj(adj map[string]float64, name string, def, lo, hi float64) float64 {
	v := def
	if raw, ok := adj[name]; ok {
		v = raw / 100000.0
	} else if name == "adj" {
		if raw, ok := adj["adj1"]; ok {
			v = raw / 100000.0
		}
	} else if name == "adj1" {
		if raw, ok := adj["adj"]; ok {
			v = raw / 100000.0
		}
	}
	if v < lo {
		return lo
	}
	if v > hi {
		return hi
	}
	return v
}

// dmlWarpAngleDeg 读取艺术字圆弧角度手柄（1/60000度）并返回角度值
// 入参: adj 调整手柄参数映射, name 手柄名称, defDeg 默认角度(度)
// 返回: float64 角度值(度)
func dmlWarpAngleDeg(adj map[string]float64, name string, defDeg float64) float64 {
	if raw, ok := adj[name]; ok {
		return raw / 60000.0
	}
	if name == "adj" {
		if raw, ok := adj["adj1"]; ok {
			return raw / 60000.0
		}
	} else if name == "adj1" {
		if raw, ok := adj["adj"]; ok {
			return raw / 60000.0
		}
	}
	return defDeg
}

// dmlCubicBezierY 计算一维三次贝塞尔导引曲线在参数t处的纵坐标值
// 入参: p0 起点值, p1 第一控制点值, p2 第二控制点值, p3 终点值, t 归一化曲线参数[0,1]
// 返回: float64 曲线求值结果
func dmlCubicBezierY(p0, p1, p2, p3, t float64) float64 {
	u := clamp01(t)
	om := 1.0 - u
	return om*om*om*p0 + 3.0*om*om*u*p1 + 3.0*om*u*u*p2 + u*u*u*p3
}

// dmlWarpRingDepth 返回textRingInside与textRingOutside环形透视艺术字在归一化横向位置u处的深度值（正值前景，负值背侧）
// 入参: preset 艺术字变形预设名, u 归一化横向位置[0,1]
// 返回: float64 归一化深度值[-1,1]
func dmlWarpRingDepth(preset string, u float64) float64 {
	ang := 2.0 * math.Pi * clamp01(u)
	z := -math.Sin(ang)
	if preset == "textRingOutside" {
		z = math.Sin(ang)
	}
	if math.Abs(z) < 1e-12 {
		return 0
	}
	return z
}

// dmlWarpPoint 将归一化局部坐标(u,v)按ECMA-376全部prstTxWarp预设双三次贝塞尔包络与圆弧导引公式非线性映射为归一化目标坐标
// 入参: preset 艺术字变形预设名, u 归一化横向坐标, v 归一化纵向坐标, adjusts 变形调整手柄映射
// 返回: float64 映射后的归一化横坐标, float64 映射后的归一化纵坐标
func dmlWarpPoint(preset string, u, v float64, adjusts map[string]float64) (float64, float64) {
	switch preset {
	case "textArchUp", "textArchUpPour":
		stDeg := mod360(dmlWarpAngleDeg(adjusts, "adj", 180.0))
		var span float64
		if stDeg >= 90.0 && stDeg < 270.0 {
			span = 2.0 * (270.0 - stDeg)
		} else if stDeg >= 270.0 {
			span = 2.0 * (stDeg - 270.0)
		} else {
			span = 180.0 + 2.0*stDeg
		}
		if span < 20.0 {
			span = 20.0
		}
		if span > 340.0 {
			span = 340.0
		}
		startAngDeg := 270.0 - span*0.5
		ang := (startAngDeg + u*span) * math.Pi / 180.0
		thick := 0.45
		if preset == "textArchUpPour" {
			thick = dmlWarpAdj(adjusts, "adj2", 0.5, 0.1, 0.9)
		}
		rx := 0.5 * (1.0 - v*thick)
		if span <= 180.0 {
			ry := 1.0 - v*thick
			return 0.5 + rx*math.Cos(ang), 1.0 + ry*math.Sin(ang)
		}
		maxSin := math.Sin(startAngDeg * math.Pi / 180.0)
		if maxSin < 0 {
			maxSin = 0
		}
		ryBase := 1.0 / (1.0 + maxSin)
		ry := ryBase * (1.0 - v*thick)
		return 0.5 + rx*math.Cos(ang), ryBase + ry*math.Sin(ang)
	case "textArchDown", "textArchDownPour":
		stDeg := dmlWarpAngleDeg(adjusts, "adj", 0.0)
		normDeg := math.Mod(stDeg, 360.0)
		if normDeg > 270.0 {
			normDeg -= 360.0
		}
		if normDeg < -90.0 {
			normDeg += 360.0
		}
		var span float64
		if normDeg <= 90.0 {
			span = 180.0 - 2.0*normDeg
		} else {
			span = 2.0*normDeg - 180.0
		}
		if span < 20.0 {
			span = 20.0
		}
		if span > 340.0 {
			span = 340.0
		}
		leftAngDeg := 90.0 + span*0.5
		ang := (leftAngDeg - u*span) * math.Pi / 180.0
		thick := 0.45
		if preset == "textArchDownPour" {
			thick = dmlWarpAdj(adjusts, "adj2", 0.5, 0.1, 0.9)
		}
		rx := 0.5 * (1.0 - (1.0-v)*thick)
		if span <= 180.0 {
			ry := 1.0 - (1.0-v)*thick
			return 0.5 + rx*math.Cos(ang), ry * math.Sin(ang)
		}
		minSin := math.Sin(leftAngDeg * math.Pi / 180.0)
		if minSin > 0 {
			minSin = 0
		}
		ryBase := 1.0 / (1.0 - minSin)
		centerY := 1.0 - ryBase
		ry := ryBase * (1.0 - (1.0-v)*thick)
		return 0.5 + rx*math.Cos(ang), centerY + ry*math.Sin(ang)
	case "textCircle", "textCirclePour":
		stDeg := dmlWarpAngleDeg(adjusts, "adj", -90.0)
		ang := (stDeg + u*360.0) * math.Pi / 180.0
		thick := 0.45
		if preset == "textCirclePour" {
			thick = dmlWarpAdj(adjusts, "adj2", 0.5, 0.15, 0.85)
		}
		r := 0.5 * (1.0 - v*thick)
		return 0.5 + r*math.Cos(ang), 0.5 + r*math.Sin(ang)
	case "textButton", "textButtonPour":
		stDeg := mod360(dmlWarpAngleDeg(adjusts, "adj", 180.0))
		span := 180.0
		if stDeg >= 90.0 && stDeg < 270.0 {
			span = 2.0 * (270.0 - stDeg)
		} else if stDeg >= 270.0 {
			span = 2.0 * (stDeg - 270.0)
		}
		if span < 30.0 {
			span = 30.0
		}
		if span > 180.0 {
			span = 180.0
		}
		startAngDeg := 270.0 - span*0.5
		ang := (startAngDeg + u*span) * math.Pi / 180.0
		thick := 0.45
		if preset == "textButtonPour" {
			thick = dmlWarpAdj(adjusts, "adj2", 0.5, 0.15, 0.85)
		}
		r := 0.5 * (1.0 - v*thick)
		return 0.5 + r*math.Cos(ang), 0.5 + r*math.Sin(ang)
	case "textWave1":
		amp := dmlWarpAdj(adjusts, "adj1", 0.125, 0.0, 0.25)
		shift := dmlWarpAdj(adjusts, "adj2", 0.0, -0.45, 0.45)
		absShift := math.Abs(shift) * 0.5
		nx := u*(1.0-2.0*absShift) + absShift + shift*(0.5-v)
		yTop := dmlCubicBezierY(amp, -amp*1.4, amp*3.4, amp, u)
		yBot := dmlCubicBezierY(1.0-amp, 1.0-amp*3.4, 1.0+amp*1.4, 1.0-amp, u)
		return nx, yTop + (yBot-yTop)*v
	case "textWave2":
		amp := dmlWarpAdj(adjusts, "adj1", 0.125, 0.0, 0.25)
		shift := dmlWarpAdj(adjusts, "adj2", 0.0, -0.45, 0.45)
		absShift := math.Abs(shift) * 0.5
		nx := u*(1.0-2.0*absShift) + absShift + shift*(0.5-v)
		yTop := dmlCubicBezierY(amp, amp*3.4, -amp*1.4, amp, u)
		yBot := dmlCubicBezierY(1.0-amp, 1.0+amp*1.4, 1.0-amp*3.4, 1.0-amp, u)
		return nx, yTop + (yBot-yTop)*v
	case "textDoubleWave1":
		amp := dmlWarpAdj(adjusts, "adj1", 0.125, 0.0, 0.25)
		shift := dmlWarpAdj(adjusts, "adj2", 0.0, -0.45, 0.45)
		absShift := math.Abs(shift) * 0.5
		nx := u*(1.0-2.0*absShift) + absShift + shift*(0.5-v)
		segU := u * 2.0
		if segU > 1.0 {
			segU -= 1.0
		}
		yTop := dmlCubicBezierY(amp, -amp*1.4, amp*3.4, amp, segU)
		yBot := dmlCubicBezierY(1.0-amp, 1.0-amp*3.4, 1.0+amp*1.4, 1.0-amp, segU)
		return nx, yTop + (yBot-yTop)*v
	case "textWave4":
		amp := dmlWarpAdj(adjusts, "adj1", 0.125, 0.0, 0.25)
		shift := dmlWarpAdj(adjusts, "adj2", 0.0, -0.45, 0.45)
		absShift := math.Abs(shift) * 0.5
		nx := u*(1.0-2.0*absShift) + absShift + shift*(0.5-v)
		segU := u * 2.0
		if segU > 1.0 {
			segU -= 1.0
		}
		yTop := dmlCubicBezierY(amp, amp*3.4, -amp*1.4, amp, segU)
		yBot := dmlCubicBezierY(1.0-amp, 1.0+amp*1.4, 1.0-amp*3.4, 1.0-amp, segU)
		return nx, yTop + (yBot-yTop)*v
	case "textSlantUp":
		a := dmlWarpAdj(adjusts, "adj", 0.55, 0.05, 0.95)
		yTop := (1.0 - a) * (1.0 - u)
		yBot := 1.0 - (1.0-a)*u
		return u, yTop + (yBot-yTop)*v
	case "textSlantDown":
		a := dmlWarpAdj(adjusts, "adj", 0.55, 0.05, 0.95)
		yTop := (1.0 - a) * u
		yBot := a + (1.0-a)*u
		return u, yTop + (yBot-yTop)*v
	case "textFadeUp":
		a := dmlWarpAdj(adjusts, "adj", 0.33333, 0.0, 0.48)
		scale := (1.0 - 2.0*a) + 2.0*a*v
		return 0.5 + (u-0.5)*scale, v
	case "textFadeDown":
		a := dmlWarpAdj(adjusts, "adj", 0.33333, 0.0, 0.48)
		scale := 1.0 - 2.0*a*v
		return 0.5 + (u-0.5)*scale, v
	case "textFadeRight":
		a := dmlWarpAdj(adjusts, "adj", 0.33333, 0.0, 0.48)
		yTop := a * u
		yBot := 1.0 - a*u
		return u, yTop + (yBot-yTop)*v
	case "textFadeLeft":
		a := dmlWarpAdj(adjusts, "adj", 0.33333, 0.0, 0.48)
		yTop := a * (1.0 - u)
		yBot := 1.0 - a*(1.0-u)
		return u, yTop + (yBot-yTop)*v
	case "textInflate":
		a := dmlWarpAdj(adjusts, "adj", 0.1875, 0.0, 0.45)
		yTop := dmlCubicBezierY(a, -a/3.0, -a/3.0, a, u)
		yBot := dmlCubicBezierY(1.0-a, 1.0+a/3.0, 1.0+a/3.0, 1.0-a, u)
		return u, yTop + (yBot-yTop)*v
	case "textInflateBottom":
		a := dmlWarpAdj(adjusts, "adj", 0.65, 0.1, 0.95)
		yBot := dmlCubicBezierY(a, a+(1.0-a)*4.0/3.0, a+(1.0-a)*4.0/3.0, a, u)
		return u, v * yBot
	case "textInflateTop":
		a := dmlWarpAdj(adjusts, "adj", 0.35, 0.05, 0.9)
		yTop := dmlCubicBezierY(a, -a/3.0, -a/3.0, a, u)
		return u, yTop + (1.0-yTop)*v
	case "textDeflate":
		a := dmlWarpAdj(adjusts, "adj", 0.1875, 0.0, 0.45)
		yTop := dmlCubicBezierY(0.0, a*4.0/3.0, a*4.0/3.0, 0.0, u)
		yBot := dmlCubicBezierY(1.0, 1.0-a*4.0/3.0, 1.0-a*4.0/3.0, 1.0, u)
		return u, yTop + (yBot-yTop)*v
	case "textDeflateBottom":
		a := dmlWarpAdj(adjusts, "adj", 0.65, 0.1, 0.95)
		yBot := dmlCubicBezierY(1.0, 1.0-(1.0-a)*4.0/3.0, 1.0-(1.0-a)*4.0/3.0, 1.0, u)
		return u, v * yBot
	case "textDeflateTop":
		a := dmlWarpAdj(adjusts, "adj", 0.35, 0.05, 0.9)
		yTop := dmlCubicBezierY(0.0, a*4.0/3.0, a*4.0/3.0, 0.0, u)
		return u, yTop + (1.0-yTop)*v
	case "textDeflateInflate":
		a := dmlWarpAdj(adjusts, "adj", 0.5, 0.1, 0.9)
		yMid := dmlCubicBezierY(a-0.14, a+0.19, a+0.19, a-0.14, u)
		if v < 0.5 {
			return u, 2.0 * v * yMid
		}
		return u, yMid + 2.0*(v-0.5)*(1.0-yMid)
	case "textDeflateInflateDeflate":
		a := dmlWarpAdj(adjusts, "adj", 0.508, 0.05, 0.95)
		amp := math.Min(a*0.36, 0.24)
		edge1 := math.Min(0.33333+amp*0.55, 0.46)
		mid1 := math.Max(0.33333-amp, 0.08)
		c1 := mid1*4.0/3.0 - edge1/3.0
		y1 := dmlCubicBezierY(edge1, c1, c1, edge1, u)
		edge2 := math.Max(0.66667-amp*0.55, 0.54)
		mid2 := math.Min(0.66667+amp, 0.92)
		c2 := mid2*4.0/3.0 - edge2/3.0
		y2 := dmlCubicBezierY(edge2, c2, c2, edge2, u)
		if v <= 1.0/3.0 {
			return u, (v * 3.0) * y1
		}
		if v <= 2.0/3.0 {
			return u, y1 + ((v-1.0/3.0)*3.0)*(y2-y1)
		}
		return u, y2 + ((v-2.0/3.0)*3.0)*(1.0-y2)
	case "textCascadeUp":
		a := dmlWarpAdj(adjusts, "adj", 0.44444, 0.1, 0.9)
		yTop := (1.0 - a) * (1.0 - u)
		yBot := 1.0 - 0.5*(1.0-a)*u
		return u, yTop + (yBot-yTop)*v
	case "textCascadeDown":
		a := dmlWarpAdj(adjusts, "adj", 0.44444, 0.1, 0.9)
		yTop := (1.0 - a) * u
		yBot := 1.0 - 0.5*(1.0-a)*(1.0-u)
		return u, yTop + (yBot-yTop)*v
	case "textChevron":
		a := dmlWarpAdj(adjusts, "adj", 0.25, 0.05, 0.5)
		tent := 1.0 - 2.0*math.Abs(u-0.5)
		yTop := a * (1.0 - tent)
		yBot := 1.0 - a*tent
		return u, yTop + (yBot-yTop)*v
	case "textChevronInverted":
		a := dmlWarpAdj(adjusts, "adj", 0.25, 0.05, 0.5)
		tent := 1.0 - 2.0*math.Abs(u-0.5)
		yTop := a * tent
		yBot := 1.0 - a*(1.0-tent)
		return u, yTop + (yBot-yTop)*v
	case "textTriangle":
		a := dmlWarpAdj(adjusts, "adj", 0.5, 0.05, 0.95)
		var slope float64
		if u <= a {
			slope = u / math.Max(a, 1e-4)
		} else {
			slope = (1.0 - u) / math.Max(1.0-a, 1e-4)
		}
		yTop := (1.0 - clamp01(slope)) * 0.92
		return u, yTop + (1.0-yTop)*v
	case "textTriangleInverted":
		a := dmlWarpAdj(adjusts, "adj", 0.5, 0.05, 0.95)
		var slope float64
		if u <= a {
			slope = u / math.Max(a, 1e-4)
		} else {
			slope = (1.0 - u) / math.Max(1.0-a, 1e-4)
		}
		yBot := 0.08 + clamp01(slope)*0.92
		return u, v * yBot
	case "textRingInside":
		a := dmlWarpAdj(adjusts, "adj", 0.5, 0.1, 0.9)
		ang := 2.0 * math.Pi * u
		nx := 0.5 - 0.5*math.Cos(ang)
		z := -math.Sin(ang)
		persp := 0.62 + 0.38*(0.5+0.5*z)
		bandH := (1.0 - a*0.45) * persp
		centerY := 0.5 + 0.34*a*z
		return nx, clamp01(centerY + (v-0.5)*bandH)
	case "textRingOutside":
		a := dmlWarpAdj(adjusts, "adj", 0.5, 0.1, 0.9)
		ang := 2.0 * math.Pi * u
		nx := 0.5 - 0.5*math.Cos(ang)
		z := math.Sin(ang)
		persp := 0.62 + 0.38*(0.5+0.5*z)
		bandH := (1.0 - a*0.45) * persp
		centerY := 0.5 - 0.34*a*z
		return nx, clamp01(centerY + (v-0.5)*bandH)
	case "textCanUp":
		a := dmlWarpAdj(adjusts, "adj", 0.25, 0.0, 0.45)
		yTop := dmlCubicBezierY(0.0, a*4.0/3.0, a*4.0/3.0, 0.0, u)
		yBot := dmlCubicBezierY(1.0-a, 1.0+a/3.0, 1.0+a/3.0, 1.0-a, u)
		return u, yTop + (yBot-yTop)*v
	case "textCanDown":
		a := dmlWarpAdj(adjusts, "adj", 0.25, 0.0, 0.45)
		yTop := dmlCubicBezierY(a, -a/3.0, -a/3.0, a, u)
		yBot := dmlCubicBezierY(1.0, 1.0-a*4.0/3.0, 1.0-a*4.0/3.0, 1.0, u)
		return u, yTop + (yBot-yTop)*v
	case "textCurveUp":
		a := dmlWarpAdj(adjusts, "adj", 0.45977, 0.0, 0.9)
		yTop := dmlCubicBezierY(a, a*0.92, a*0.32, 0.0, u)
		yBot := dmlCubicBezierY(1.0-0.18*a, 1.0-0.15*a, 1.0-0.05*a, 1.0, u)
		return u, yTop + (yBot-yTop)*v
	case "textCurveDown":
		a := dmlWarpAdj(adjusts, "adj", 0.45977, 0.0, 0.9)
		yTop := dmlCubicBezierY(0.0, a*0.32, a*0.92, a, u)
		yBot := dmlCubicBezierY(1.0, 1.0-0.05*a, 1.0-0.15*a, 1.0-0.18*a, u)
		return u, yTop + (yBot-yTop)*v
	case "textStop":
		a := dmlWarpAdj(adjusts, "adj", 0.25, 0.0, 0.45)
		edge := 0.0
		if a > 1e-4 {
			if u < a {
				edge = (a - u) / a
			} else if u > 1.0-a {
				edge = (u - (1.0 - a)) / a
			}
		}
		yTop := a * edge
		yBot := 1.0 - a*edge
		return u, yTop + (yBot-yTop)*v
	default:
		return u, v
	}
}

// dmlWarpPathWithBoxes 将矢量路径的MoveTo/LineTo/QuadTo/CubicTo曲线段按步长细分映射为平滑无锯齿非线性变形路径
// 入参: p 原始矢量路径, srcBox 源局部包围盒(pt), dstBox 目标变形包围盒(pt), preset 艺术字变形预设名, adjusts 变形调整手柄映射
// 返回: gfxgo.Path 变形后的矢量路径
func dmlWarpPathWithBoxes(p gfxgo.Path, srcBox, dstBox gfxgo.Rect, preset string, adjusts map[string]float64) gfxgo.Path {
	if p.Empty() {
		return gfxgo.Path{}
	}
	if preset == "" || preset == "textNoShape" || preset == "textPlain" {
		return p
	}
	sw := math.Max(srcBox.Width(), 1e-6)
	sh := math.Max(srcBox.Height(), 1e-6)
	dw := math.Max(dstBox.Width(), 1.0)
	dh := math.Max(dstBox.Height(), 1.0)
	curves := p.ToCurves(0.15)
	maxSeg := math.Min(math.Max(sw/48.0, 2.0), 6.0)
	mapPt := func(pt gfxgo.Point) gfxgo.Point {
		u := (pt.X - srcBox.Min.X) / sw
		v := (pt.Y - srcBox.Min.Y) / sh
		nx, ny := dmlWarpPoint(preset, u, v, adjusts)
		return gfxgo.Pt(dstBox.Min.X+nx*dw, dstBox.Min.Y+ny*dh)
	}
	evalQuad := func(p0, p1, p2 gfxgo.Point, t float64) gfxgo.Point {
		om := 1.0 - t
		return gfxgo.Pt(om*om*p0.X+2*om*t*p1.X+t*t*p2.X, om*om*p0.Y+2*om*t*p1.Y+t*t*p2.Y)
	}
	evalCubic := func(p0, p1, p2, p3 gfxgo.Point, t float64) gfxgo.Point {
		om := 1.0 - t
		om2 := om * om
		t2 := t * t
		return gfxgo.Pt(
			om2*om*p0.X+3*om2*t*p1.X+3*om*t2*p2.X+t2*t*p3.X,
			om2*om*p0.Y+3*om2*t*p1.Y+3*om*t2*p2.Y+t2*t*p3.Y,
		)
	}
	var pb gfxgo.PathBuilder
	var cur, start gfxgo.Point
	hasCur := false
	emitLine := func(a, b gfxgo.Point) {
		dist := a.Dist(b)
		if !isFiniteFloat(dist) || dist <= 1e-6 {
			return
		}
		rawSteps := math.Ceil(dist / maxSeg)
		if !isFiniteFloat(rawSteps) || rawSteps < 1 {
			rawSteps = 1
		}
		if rawSteps > 48 {
			rawSteps = 48
		}
		steps := int(rawSteps)
		prevW := mapPt(a)
		for k := 1; k <= steps; k++ {
			t0 := float64(k-1) / float64(steps)
			t1 := float64(k) / float64(steps)
			tm := 0.5 * (t0 + t1)
			midW := mapPt(gfxgo.Pt(a.X+(b.X-a.X)*tm, a.Y+(b.Y-a.Y)*tm))
			endW := mapPt(gfxgo.Pt(a.X+(b.X-a.X)*t1, a.Y+(b.Y-a.Y)*t1))
			ctrlW := gfxgo.Pt(2.0*midW.X-0.5*(prevW.X+endW.X), 2.0*midW.Y-0.5*(prevW.Y+endW.Y))
			if ctrlW.Dist(midW) <= 1e-3 {
				pb.LineTo(endW)
			} else {
				pb.QuadTo(ctrlW, endW)
			}
			prevW = endW
		}
	}
	emitQuad := func(p0, p1, p2 gfxgo.Point) {
		chord := p0.Dist(p1) + p1.Dist(p2)
		rawSteps := math.Ceil(chord / maxSeg)
		if !isFiniteFloat(rawSteps) || rawSteps < 2 {
			rawSteps = 2
		}
		if rawSteps > 32 {
			rawSteps = 32
		}
		steps := int(rawSteps)
		prevW := mapPt(p0)
		for k := 1; k <= steps; k++ {
			t0 := float64(k-1) / float64(steps)
			t1 := float64(k) / float64(steps)
			tm := 0.5 * (t0 + t1)
			midW := mapPt(evalQuad(p0, p1, p2, tm))
			endW := mapPt(evalQuad(p0, p1, p2, t1))
			ctrlW := gfxgo.Pt(2.0*midW.X-0.5*(prevW.X+endW.X), 2.0*midW.Y-0.5*(prevW.Y+endW.Y))
			pb.QuadTo(ctrlW, endW)
			prevW = endW
		}
	}
	emitCubic := func(p0, p1, p2, p3 gfxgo.Point) {
		chord := p0.Dist(p1) + p1.Dist(p2) + p2.Dist(p3)
		rawSteps := math.Ceil(chord / maxSeg)
		if !isFiniteFloat(rawSteps) || rawSteps < 2 {
			rawSteps = 2
		}
		if rawSteps > 32 {
			rawSteps = 32
		}
		steps := int(rawSteps)
		v0 := mapPt(p0)
		for k := 1; k <= steps; k++ {
			t0 := float64(k-1) / float64(steps)
			t1 := float64(k) / float64(steps)
			dt := t1 - t0
			v1 := mapPt(evalCubic(p0, p1, p2, p3, t0+dt/3.0))
			v2 := mapPt(evalCubic(p0, p1, p2, p3, t0+2.0*dt/3.0))
			v3 := mapPt(evalCubic(p0, p1, p2, p3, t1))
			q1 := gfxgo.Pt((-5.0*v0.X+18.0*v1.X-9.0*v2.X+2.0*v3.X)/6.0, (-5.0*v0.Y+18.0*v1.Y-9.0*v2.Y+2.0*v3.Y)/6.0)
			q2 := gfxgo.Pt((2.0*v0.X-9.0*v1.X+18.0*v2.X-5.0*v3.X)/6.0, (2.0*v0.Y-9.0*v1.Y+18.0*v2.Y-5.0*v3.Y)/6.0)
			pb.CubicTo(q1, q2, v3)
			v0 = v3
		}
	}
	for seg := range curves.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			pb.MoveTo(mapPt(seg.P0))
			cur = seg.P0
			start = seg.P0
			hasCur = true
		case gfxgo.VerbLine:
			if hasCur {
				emitLine(cur, seg.P0)
			} else {
				pb.MoveTo(mapPt(seg.P0))
				start = seg.P0
				hasCur = true
			}
			cur = seg.P0
		case gfxgo.VerbQuad:
			if hasCur {
				emitQuad(cur, seg.P0, seg.P1)
			} else {
				pb.MoveTo(mapPt(seg.P1))
				start = seg.P1
				hasCur = true
			}
			cur = seg.P1
		case gfxgo.VerbCubic:
			if hasCur {
				emitCubic(cur, seg.P0, seg.P1, seg.P2)
			} else {
				pb.MoveTo(mapPt(seg.P2))
				start = seg.P2
				hasCur = true
			}
			cur = seg.P2
		case gfxgo.VerbClose:
			if hasCur && cur.Dist(start) > 1e-5 {
				emitLine(cur, start)
			}
			pb.Close()
			hasCur = false
		}
	}
	return pb.Build()
}

// dmlRemapPaintToRect 将渐变或路径画刷的几何参考坐标重映射到目标矩形区域
// 入参: p 原始场景画刷指针, rect 目标矩形区域(pt)
// 返回: *ScenePaint 重映射后的场景画刷指针
func dmlRemapPaintToRect(p *ScenePaint, rect gfxgo.Rect) *ScenePaint {
	if p == nil {
		return nil
	}
	cp := cloneScenePaint(*p)
	if rect.Width() <= 1e-6 || rect.Height() <= 1e-6 || cp.Extra == nil {
		return &cp
	}
	pe := cp.Extra
	oldB := pe.Bounds
	oldW := oldB.Width()
	oldH := oldB.Height()
	hasOld := oldW > 1e-6 && oldH > 1e-6
	remapPt := func(pt gfxgo.Point) gfxgo.Point {
		if !hasOld {
			return pt
		}
		u := (pt.X - oldB.Min.X) / oldW
		v := (pt.Y - oldB.Min.Y) / oldH
		return gfxgo.Pt(rect.Min.X+u*rect.Width(), rect.Min.Y+v*rect.Height())
	}
	remapRect := func(r gfxgo.Rect) gfxgo.Rect {
		if !hasOld || r.Empty() {
			return r
		}
		p0 := remapPt(r.Min)
		p1 := remapPt(r.Max)
		return gfxgo.Rect{
			Min: gfxgo.Pt(math.Min(p0.X, p1.X), math.Min(p0.Y, p1.Y)),
			Max: gfxgo.Pt(math.Max(p0.X, p1.X), math.Max(p0.Y, p1.Y)),
		}
	}
	switch cp.Kind {
	case ScenePaintLinear:
		if hasOld {
			pe.Start = remapPt(pe.Start)
			pe.End = remapPt(pe.End)
			pe.TileRect = remapRect(pe.TileRect)
		}
		pe.Bounds = rect
	case ScenePaintRadial:
		if hasOld {
			pe.Start = remapPt(pe.Start)
			pe.End = remapPt(pe.End)
			oldDiag := math.Hypot(oldW, oldH)
			newDiag := math.Hypot(rect.Width(), rect.Height())
			if oldDiag > 1e-6 {
				radScale := newDiag / oldDiag
				pe.StartRadius *= radScale
				pe.Radius *= radScale
			}
			pe.TileRect = remapRect(pe.TileRect)
		}
		pe.Bounds = rect
	case ScenePaintSweep:
		if hasOld {
			pe.Start = remapPt(pe.Start)
			pe.TileRect = remapRect(pe.TileRect)
		}
		pe.Bounds = rect
	case ScenePaintPathGradient, ScenePaintImage:
		if hasOld {
			pe.TileRect = remapRect(pe.TileRect)
		}
		pe.Bounds = rect
	}
	return &cp
}

// dmlWarpRectBounds 将源包围盒内的局部矩形采样映射至变形后的目标包围盒
// 入参: r 待映射局部矩形, srcBox 源文本框包围盒, dstBox 目标变形包围盒, preset 艺术字变形预设名, adjusts 变形调整手柄映射
// 返回: gfxgo.Rect 变形后的包围盒矩形
func dmlWarpRectBounds(r, srcBox, dstBox gfxgo.Rect, preset string, adjusts map[string]float64) gfxgo.Rect {
	if r.Empty() || srcBox.Empty() || dstBox.Empty() {
		return dstBox
	}
	sw := math.Max(srcBox.Width(), 1e-6)
	sh := math.Max(srcBox.Height(), 1e-6)
	dw := math.Max(dstBox.Width(), 1.0)
	dh := math.Max(dstBox.Height(), 1.0)
	var out gfxgo.Rect
	const steps = 4
	for ix := 0; ix <= steps; ix++ {
		fx := float64(ix) / float64(steps)
		px := r.Min.X + fx*r.Width()
		u := clamp01((px - srcBox.Min.X) / sw)
		for iy := 0; iy <= steps; iy++ {
			fy := float64(iy) / float64(steps)
			py := r.Min.Y + fy*r.Height()
			v := clamp01((py - srcBox.Min.Y) / sh)
			nx, ny := dmlWarpPoint(preset, u, v, adjusts)
			pt := gfxgo.Pt(dstBox.Min.X+nx*dw, dstBox.Min.Y+ny*dh)
			pr := gfxgo.Rect{Min: pt, Max: pt}
			if out.Empty() && ix == 0 && iy == 0 {
				out = pr
			} else {
				out = out.Union(pr)
			}
		}
	}
	if out.Empty() {
		return dstBox
	}
	return out
}

// dmlBuildSelectableWarpTextElems 为已转为矢量轮廓的艺术字或3D文本构造透明可提取与可选字SceneText叠层
// 入参: st 原始场景文本指针, mappedBox 变形或投影后的局部包围盒, mat 生效变换矩阵, srcMeta 源图元锚点元数据, hasColorGlyph 是否包含彩色字形层
// 返回: []SceneElement 透明可选字场景元素切片
func dmlBuildSelectableWarpTextElems(st *SceneText, mappedBox gfxgo.Rect, mat gfxgo.Matrix, srcMeta SceneElement, hasColorGlyph bool) []SceneElement {
	if st == nil || strings.TrimSpace(st.Text) == "" {
		return nil
	}
	box := mappedBox
	if box.Empty() {
		box = gfxgo.RectXYWH(st.X, st.Y, math.Max(st.Width, 1), math.Max(st.Height, 1))
	}
	w := math.Max(box.Width(), 1)
	h := math.Max(box.Height(), 1)
	fs := st.FontSize
	if !isFiniteFloat(fs) || fs <= 0 {
		fs = 11
	}
	baseY := box.Min.Y + h*0.82
	if st.Height > 1e-6 && st.Baseline > st.Y {
		ratio := clamp01((st.Baseline - st.Y) / st.Height)
		baseY = box.Min.Y + h*ratio
	}
	ht := &SceneText{
		X:            box.Min.X,
		Y:            box.Min.Y,
		Width:        w,
		Height:       h,
		FontSize:     fs,
		Baseline:     baseY,
		FontFamily:   st.FontFamily,
		Weight:       st.Weight,
		Bold:         st.Bold,
		Italic:       st.Italic,
		Color:        gfxgo.Transparent,
		Text:         st.Text,
		Lang:         st.Lang,
		Vertical:     st.Vertical,
		VerticalMode: st.VerticalMode,
		Kumimoji:     st.Kumimoji,
		Matrix:       mat,
		TableID:      st.TableID,
		TableRow:     st.TableRow,
		TableCol:     st.TableCol,
		LinkURI:      st.LinkURI,
	}
	el := SceneElement{
		Kind:           SceneElementText,
		Text:           ht,
		ShapeID:        srcMeta.ShapeID,
		BuildTarget:    srcMeta.BuildTarget,
		ObjectName:     srcMeta.ObjectName,
		ParagraphIndex: srcMeta.ParagraphIndex,
	}
	if hasColorGlyph {
		return []SceneElement{
			{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1e-5, Matrix: gfxgo.Identity()}},
			el,
			{Kind: SceneElementGroupPop},
		}
	}
	return []SceneElement{el}
}

// dmlWarpTextElements 将场景元素列表中的文本图元展开矢量轮廓并按ECMA-376全部prstTxWarp预设执行路径弯曲
// 入参: elems 输入场景元素切片, bounds 目标变形包围盒(pt), preset 艺术字变形预设名, adjusts 变形调整手柄映射, fonts 字体目录
// 返回: []SceneElement 弯曲处理后的场景元素切片
func dmlWarpTextElements(elems []SceneElement, bounds gfxgo.Rect, preset string, adjusts map[string]float64, fonts *fontCatalog) []SceneElement {
	if len(elems) == 0 || preset == "" || preset == "textNoShape" || preset == "textPlain" {
		return elems
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	type warpTextItem struct {
		elemIdx int
		st      *SceneText
		tr      textBuildResult
	}
	items := make([]warpTextItem, 0, len(elems))
	var commonMat gfxgo.Matrix
	hasCommonMat := false
	sameMat := true
	for i, el := range elems {
		if el.Kind != SceneElementText || el.Text == nil {
			continue
		}
		m := el.Text.Matrix
		if m.IsZero() {
			m = gfxgo.Identity()
		}
		if !hasCommonMat {
			commonMat = m
			hasCommonMat = true
		} else if m != commonMat {
			sameMat = false
		}
		items = append(items, warpTextItem{elemIdx: i, st: el.Text})
	}
	if len(items) == 0 {
		return elems
	}
	var srcBox gfxgo.Rect
	hasVectorOrColor := false
	transformRenderData := func(tr *textBuildResult, m gfxgo.Matrix) {
		if !tr.glyphPath.Empty() {
			tr.glyphPath = tr.glyphPath.Transform(m)
		}
		if !tr.synBoldPath.Empty() {
			tr.synBoldPath = tr.synBoldPath.Transform(m)
		}
		if !tr.fillDecor.Empty() {
			tr.fillDecor = tr.fillDecor.Transform(m)
		}
		for j := range tr.strokeDecors {
			if !tr.strokeDecors[j].path.Empty() {
				tr.strokeDecors[j].path = tr.strokeDecors[j].path.Transform(m)
			}
		}
		for j := range tr.colorLayers {
			if !tr.colorLayers[j].path.Empty() {
				tr.colorLayers[j].path = tr.colorLayers[j].path.Transform(m)
			}
		}
		for j := range tr.bitmapGlyphs {
			if !tr.bitmapGlyphs[j].bounds.Empty() {
				tr.bitmapGlyphs[j].bounds = tr.bitmapGlyphs[j].bounds.Transform(m)
			}
		}
	}
	for i := range items {
		st := items[i].st
		tr := buildTextRenderData(st, fonts)
		if !sameMat && !st.Matrix.IsZero() && !st.Matrix.IsIdentity() {
			transformRenderData(&tr, st.Matrix)
		}
		items[i].tr = tr
		b := gfxgo.RectXYWH(st.X, st.Y, math.Max(st.Width, 1), math.Max(st.Height, 1))
		if !sameMat && !st.Matrix.IsZero() && !st.Matrix.IsIdentity() {
			b = b.Transform(st.Matrix)
		}
		if !tr.glyphPath.Empty() {
			hasVectorOrColor = true
			b = b.Union(tr.glyphPath.Bounds())
		}
		if !tr.fillDecor.Empty() {
			b = b.Union(tr.fillDecor.Bounds())
		}
		for _, sd := range tr.strokeDecors {
			if !sd.path.Empty() {
				b = b.Union(sd.path.Bounds())
			}
		}
		for _, cl := range tr.colorLayers {
			if !cl.path.Empty() {
				hasVectorOrColor = true
				b = b.Union(cl.path.Bounds())
			}
		}
		for _, bg := range tr.bitmapGlyphs {
			if !bg.bounds.Empty() {
				hasVectorOrColor = true
				b = b.Union(bg.bounds)
			}
		}
		if srcBox.Empty() {
			srcBox = b
		} else {
			srcBox = srcBox.Union(b)
		}
	}
	if srcBox.Empty() {
		return elems
	}
	dstBox := bounds
	if dstBox.Width() <= 1e-6 || dstBox.Height() <= 1e-6 {
		dstBox = srcBox
	}
	isPathWarp := preset == "textArchUp" || preset == "textArchDown" || preset == "textCircle" || preset == "textButton"
	if isPathWarp && srcBox.Width() < dstBox.Width() {
		if dstBox.Min.X < srcBox.Min.X {
			srcBox.Min.X = dstBox.Min.X
		}
		if dstBox.Max.X > srcBox.Max.X {
			srcBox.Max.X = dstBox.Max.X
		}
	}
	warpMat := gfxgo.Identity()
	if sameMat && hasCommonMat {
		warpMat = commonMat
	}
	sw := math.Max(srcBox.Width(), 1e-6)
	sh := math.Max(srcBox.Height(), 1e-6)
	dw := math.Max(dstBox.Width(), 1.0)
	dh := math.Max(dstBox.Height(), 1.0)
	mapNorm := func(u, v float64) gfxgo.Point {
		nx, ny := dmlWarpPoint(preset, u, v, adjusts)
		return gfxgo.Pt(dstBox.Min.X+nx*dw, dstBox.Min.Y+ny*dh)
	}
	itemByElem := make(map[int]warpTextItem, len(items))
	for _, it := range items {
		itemByElem[it.elemIdx] = it
	}
	out := make([]SceneElement, 0, len(elems))
	type ringSlice struct {
		z    float64
		elem SceneElement
	}
	var ringSlices []ringSlice
	flushRingSlices := func() {
		if len(ringSlices) == 0 {
			return
		}
		sort.SliceStable(ringSlices, func(a, b int) bool {
			return ringSlices[a].z < ringSlices[b].z
		})
		for _, sl := range ringSlices {
			out = append(out, sl.elem)
		}
		ringSlices = ringSlices[:0]
	}
	for i, el := range elems {
		it, ok := itemByElem[i]
		if !ok {
			flushRingSlices()
			out = append(out, el)
			continue
		}
		st := it.st
		fill := SolidScenePaint(st.Color)
		if st.Fill != nil && st.Fill.Kind != ScenePaintNone {
			fill = *dmlRemapPaintToRect(st.Fill, dstBox)
		}
		itHasGlyphs := !it.tr.glyphPath.Empty() || len(it.tr.colorLayers) > 0 || len(it.tr.bitmapGlyphs) > 0
		needItemMat := !sameMat && !st.Matrix.IsZero() && !st.Matrix.IsIdentity()
		if hasVectorOrColor && itHasGlyphs {
			handledRingGlyphs := false
			if (preset == "textRingInside" || preset == "textRingOutside") && len(st.Glyphs) > 0 {
				handledRingGlyphs = true
				scaleX := st.CharScaleX
				if scaleX <= 0 {
					scaleX = 1
				}
				baseY := st.Baseline
				if baseY == 0 {
					baseY = st.Y + st.Height*0.5
				}
				spacingAcc := 0.0
				seenBase := false
				for gi := 0; gi < len(st.Glyphs); {
					gj := gi + 1
					for gj < len(st.Glyphs) && (isCombiningMarkRune(st.Glyphs[gj].Rune) || st.Glyphs[gj].Advance <= 0) {
						gj++
					}
					if seenBase {
						spacingAcc += st.CharSpacing
					}
					seenBase = true
					cGlyphs := make([]SceneGlyph, gj-gi)
					copy(cGlyphs, st.Glyphs[gi:gj])
					cAdv := 0.0
					for k := range cGlyphs {
						if cGlyphs[k].Advance > 0 {
							cAdv += cGlyphs[k].Advance * scaleX
						}
					}
					if cAdv <= 0 {
						cAdv = st.FontSize * 0.5 * scaleX
					}
					cX := st.X + cGlyphs[0].X*scaleX + spacingAcc
					cDecorW := cAdv
					if gj < len(st.Glyphs) {
						nextX := st.X + st.Glyphs[gj].X*scaleX + spacingAcc + st.CharSpacing
						if span := nextX - cX; span > cDecorW && span <= cAdv+math.Max(st.CharSpacing, 0)+st.FontSize {
							cDecorW = span
						}
					}
					cPt := gfxgo.Pt(cX+cAdv*0.5, baseY)
					if needItemMat {
						cPt = st.Matrix.TransformPoint(cPt)
					}
					u := clamp01((cPt.X - srcBox.Min.X) / sw)
					z := dmlWarpRingDepth(preset, u)
					cText := *st
					cText.X = cX
					cText.Width = cDecorW
					cText.Glyphs = cGlyphs
					cText.CharSpacing = 0
					baseGX := cGlyphs[0].X
					for k := range cText.Glyphs {
						cText.Glyphs[k].X = cGlyphs[k].X - baseGX
					}
					ctr := buildTextRenderData(&cText, fonts)
					if needItemMat {
						transformRenderData(&ctr, st.Matrix)
					}
					lf := fill
					if z < 0 {
						lf = applyGeomPartFillMode(fill, "darkenLess")
					}
					if !ctr.glyphPath.Empty() {
						wp := dmlWarpPathWithBoxes(ctr.glyphPath, srcBox, dstBox, preset, adjusts)
						if !wp.Empty() {
							ringSlices = append(ringSlices, ringSlice{
								z: z,
								elem: SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path:     wp,
										Fill:     lf,
										FillRule: gfxgo.FillNonZero,
										Stroke:   cloneSceneStrokePtr(st.Stroke),
										Matrix:   warpMat,
										Opacity:  1,
										Effects:  cloneSceneEffectsPtr(st.Effects),
									},
								},
							})
						}
					}
					if !ctr.synBoldPath.Empty() {
						wb := dmlWarpPathWithBoxes(ctr.synBoldPath, srcBox, dstBox, preset, adjusts)
						if !wb.Empty() {
							bw := math.Max(st.FontSize*0.032, 0.35)
							ringSlices = append(ringSlices, ringSlice{
								z: z,
								elem: SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path:    wb,
										Stroke:  &SceneStroke{Paint: lf, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
										Matrix:  warpMat,
										Opacity: 1,
									},
								},
							})
						}
					}
					if !ctr.fillDecor.Empty() {
						wd := dmlWarpPathWithBoxes(ctr.fillDecor, srcBox, dstBox, preset, adjusts)
						if !wd.Empty() {
							decorFill := fill
							if st.UnderlineColor != nil && st.Underline {
								decorFill = SolidScenePaint(*st.UnderlineColor)
							}
							if z < 0 {
								decorFill = applyGeomPartFillMode(decorFill, "darkenLess")
							}
							ringSlices = append(ringSlices, ringSlice{
								z: z,
								elem: SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path:     wd,
										Fill:     decorFill,
										FillRule: gfxgo.FillNonZero,
										Matrix:   warpMat,
										Opacity:  1,
									},
								},
							})
						}
					}
					for _, sd := range ctr.strokeDecors {
						if sd.path.Empty() {
							continue
						}
						ws := dmlWarpPathWithBoxes(sd.path, srcBox, dstBox, preset, adjusts)
						if ws.Empty() {
							continue
						}
						w := sd.width
						if w <= 0 {
							w = math.Max(st.FontSize*0.065, 0.5)
						}
						sp := SolidScenePaint(sd.color)
						if z < 0 {
							sp = applyGeomPartFillMode(sp, "darkenLess")
						}
						stDecor := &SceneStroke{
							Paint: sp,
							Width: w,
							Cap:   gfxgo.CapRound,
							Join:  gfxgo.JoinRound,
						}
						if len(sd.dash) > 0 {
							stDecor.Extra = &SceneStrokeExtra{Dash: append([]float64(nil), sd.dash...)}
						}
						ringSlices = append(ringSlices, ringSlice{
							z: z,
							elem: SceneElement{
								Kind: SceneElementPath,
								Path: &ScenePath{
									Path:    ws,
									Stroke:  stDecor,
									Matrix:  warpMat,
									Opacity: 1,
								},
							},
						})
					}
					for _, cl := range ctr.colorLayers {
						if cl.path.Empty() {
							continue
						}
						wc := dmlWarpPathWithBoxes(cl.path, srcBox, dstBox, preset, adjusts)
						if wc.Empty() {
							continue
						}
						clf := SolidScenePaint(cl.color)
						if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
							clf = *dmlRemapPaintToRect(cl.paint, dstBox)
						} else if cl.useForeground {
							clf = fill
						}
						if z < 0 {
							clf = applyGeomPartFillMode(clf, "darkenLess")
						}
						op := cl.alpha
						if op <= 0 {
							op = 1
						}
						ringSlices = append(ringSlices, ringSlice{
							z: z,
							elem: SceneElement{
								Kind: SceneElementPath,
								Path: &ScenePath{
									Path:     wc,
									Fill:     clf,
									FillRule: gfxgo.FillNonZero,
									Matrix:   warpMat,
									Opacity:  op,
								},
							},
						})
					}
					for _, bg := range ctr.bitmapGlyphs {
						if len(bg.data) == 0 || bg.bounds.Empty() {
							continue
						}
						bc := bg.bounds.Center()
						bu := clamp01((bc.X - srcBox.Min.X) / sw)
						bv := clamp01((bc.Y - srcBox.Min.Y) / sh)
						uL := math.Max(bu-0.008, 0)
						uR := math.Min(bu+0.008, 1)
						if uR-uL < 1e-5 {
							uL, uR = 0, 0.01
						}
						pMid := mapNorm(bu, bv)
						pL := mapNorm(uL, bv)
						pR := mapNorm(uR, bv)
						ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
						bw := math.Max(bg.bounds.Width()*dw/sw, 1.0)
						bh := math.Max(bg.bounds.Height()*dh/sh, 1.0)
						bMat := warpMat.Mul(gfxgo.Translate(pMid.X, pMid.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
						ringSlices = append(ringSlices, ringSlice{
							z: z,
							elem: SceneElement{
								Kind: SceneElementImage,
								Image: &SceneImage{
									Data:    bg.data,
									Format:  bg.format,
									Bounds:  gfxgo.RectXYWH(0, 0, bw, bh),
									Matrix:  bMat,
									Opacity: 1,
								},
							},
						})
					}
					gi = gj
				}
			}
			var warpedBox gfxgo.Rect
			addWarpedBox := func(b gfxgo.Rect) {
				if b.Empty() {
					return
				}
				if warpedBox.Empty() {
					warpedBox = b
				} else {
					warpedBox = warpedBox.Union(b)
				}
			}
			if handledRingGlyphs {
				itemBox := gfxgo.RectXYWH(st.X, st.Y, math.Max(st.Width, 1), math.Max(st.Height, 1))
				if needItemMat {
					itemBox = itemBox.Transform(st.Matrix)
				}
				addWarpedBox(dmlWarpRectBounds(itemBox, srcBox, dstBox, preset, adjusts))
			}
			if !handledRingGlyphs {
				flushRingSlices()
			}
			if !handledRingGlyphs && !it.tr.glyphPath.Empty() {
				wp := dmlWarpPathWithBoxes(it.tr.glyphPath, srcBox, dstBox, preset, adjusts)
				if !wp.Empty() {
					addWarpedBox(wp.Bounds())
					out = append(out, SceneElement{
						Kind:           SceneElementPath,
						ShapeID:        el.ShapeID,
						BuildTarget:    el.BuildTarget,
						ObjectName:     el.ObjectName,
						ParagraphIndex: el.ParagraphIndex,
						Path: &ScenePath{
							Path:     wp,
							Fill:     fill,
							FillRule: gfxgo.FillNonZero,
							Stroke:   cloneSceneStrokePtr(st.Stroke),
							Matrix:   warpMat,
							Opacity:  1,
							Effects:  cloneSceneEffectsPtr(st.Effects),
						},
					})
				}
			}
			if !handledRingGlyphs && !it.tr.synBoldPath.Empty() {
				wb := dmlWarpPathWithBoxes(it.tr.synBoldPath, srcBox, dstBox, preset, adjusts)
				if !wb.Empty() {
					bw := math.Max(st.FontSize*0.032, 0.35)
					out = append(out, SceneElement{
						Kind:           SceneElementPath,
						ShapeID:        el.ShapeID,
						BuildTarget:    el.BuildTarget,
						ObjectName:     el.ObjectName,
						ParagraphIndex: el.ParagraphIndex,
						Path: &ScenePath{
							Path:    wb,
							Stroke:  &SceneStroke{Paint: fill, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
							Matrix:  warpMat,
							Opacity: 1,
						},
					})
				}
			}
			if !handledRingGlyphs && !it.tr.fillDecor.Empty() {
				wd := dmlWarpPathWithBoxes(it.tr.fillDecor, srcBox, dstBox, preset, adjusts)
				if !wd.Empty() {
					decorFill := fill
					if st.UnderlineColor != nil && st.Underline {
						decorFill = SolidScenePaint(*st.UnderlineColor)
					}
					out = append(out, SceneElement{
						Kind:           SceneElementPath,
						ShapeID:        el.ShapeID,
						BuildTarget:    el.BuildTarget,
						ObjectName:     el.ObjectName,
						ParagraphIndex: el.ParagraphIndex,
						Path: &ScenePath{
							Path:     wd,
							Fill:     decorFill,
							FillRule: gfxgo.FillNonZero,
							Matrix:   warpMat,
							Opacity:  1,
						},
					})
				}
			}
			if !handledRingGlyphs {
				for _, sd := range it.tr.strokeDecors {
					if sd.path.Empty() {
						continue
					}
					ws := dmlWarpPathWithBoxes(sd.path, srcBox, dstBox, preset, adjusts)
					if ws.Empty() {
						continue
					}
					w := sd.width
					if w <= 0 {
						w = math.Max(st.FontSize*0.065, 0.5)
					}
					stDecor := &SceneStroke{
						Paint: SolidScenePaint(sd.color),
						Width: w,
						Cap:   gfxgo.CapRound,
						Join:  gfxgo.JoinRound,
					}
					if len(sd.dash) > 0 {
						stDecor.Extra = &SceneStrokeExtra{Dash: append([]float64(nil), sd.dash...)}
					}
					out = append(out, SceneElement{
						Kind:           SceneElementPath,
						ShapeID:        el.ShapeID,
						BuildTarget:    el.BuildTarget,
						ObjectName:     el.ObjectName,
						ParagraphIndex: el.ParagraphIndex,
						Path: &ScenePath{
							Path:    ws,
							Stroke:  stDecor,
							Matrix:  warpMat,
							Opacity: 1,
						},
					})
				}
				for _, cl := range it.tr.colorLayers {
					if cl.path.Empty() {
						continue
					}
					wc := dmlWarpPathWithBoxes(cl.path, srcBox, dstBox, preset, adjusts)
					if wc.Empty() {
						continue
					}
					addWarpedBox(wc.Bounds())
					lf := SolidScenePaint(cl.color)
					if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
						lf = *dmlRemapPaintToRect(cl.paint, dstBox)
					} else if cl.useForeground {
						lf = fill
					}
					op := cl.alpha
					if op <= 0 {
						op = 1
					}
					out = append(out, SceneElement{
						Kind:           SceneElementPath,
						ShapeID:        el.ShapeID,
						BuildTarget:    el.BuildTarget,
						ObjectName:     el.ObjectName,
						ParagraphIndex: el.ParagraphIndex,
						Path: &ScenePath{
							Path:     wc,
							Fill:     lf,
							FillRule: gfxgo.FillNonZero,
							Matrix:   warpMat,
							Opacity:  op,
						},
					})
				}
				for _, bg := range it.tr.bitmapGlyphs {
					if len(bg.data) == 0 || bg.bounds.Empty() {
						continue
					}
					bc := bg.bounds.Center()
					u := clamp01((bc.X - srcBox.Min.X) / sw)
					v := clamp01((bc.Y - srcBox.Min.Y) / sh)
					uL := math.Max(u-0.008, 0)
					uR := math.Min(u+0.008, 1)
					if uR-uL < 1e-5 {
						uL, uR = 0, 0.01
					}
					pMid := mapNorm(u, v)
					pL := mapNorm(uL, v)
					pR := mapNorm(uR, v)
					ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
					bw := math.Max(bg.bounds.Width()*dw/sw, 1.0)
					bh := math.Max(bg.bounds.Height()*dh/sh, 1.0)
					addWarpedBox(gfxgo.RectXYWH(pMid.X-bw*0.5, pMid.Y-bh*0.5, bw, bh))
					bMat := warpMat.Mul(gfxgo.Translate(pMid.X, pMid.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
					out = append(out, SceneElement{
						Kind:           SceneElementImage,
						ShapeID:        el.ShapeID,
						BuildTarget:    el.BuildTarget,
						ObjectName:     el.ObjectName,
						ParagraphIndex: el.ParagraphIndex,
						Image: &SceneImage{
							Data:    bg.data,
							Format:  bg.format,
							Bounds:  gfxgo.RectXYWH(0, 0, bw, bh),
							Matrix:  bMat,
							Opacity: 1,
						},
					})
				}
			}
			hasColor := len(it.tr.colorLayers) > 0 || len(it.tr.bitmapGlyphs) > 0
			selElems := dmlBuildSelectableWarpTextElems(st, warpedBox, warpMat, el, hasColor)
			if handledRingGlyphs {
				for _, se := range selElems {
					ringSlices = append(ringSlices, ringSlice{z: 1.0, elem: se})
				}
			} else {
				out = append(out, selElems...)
			}
		} else {
			flushRingSlices()
			shaped := st
			if len(shaped.Glyphs) == 0 && st.Text != "" {
				shaped = buildSceneTextWithOpenType(fonts, st.X, st.Y, st.FontSize, st.FontFamily, st.Weight, st.Bold, st.Italic, st.Color, st.Text, st.OpenType)
			}
			scaleX := st.CharScaleX
			if scaleX <= 0 {
				scaleX = shaped.CharScaleX
			}
			if scaleX <= 0 {
				scaleX = 1
			}
			baseY := st.Baseline
			if baseY == 0 {
				baseY = shaped.Baseline
			}
			if baseY == 0 {
				h := st.Height
				if h <= 0 {
					h = st.FontSize
				}
				baseY = st.Y + h*0.5
			}
			spacingAcc := 0.0
			seenBase := false
			for gi := 0; gi < len(shaped.Glyphs); {
				gj := gi + 1
				for gj < len(shaped.Glyphs) && (isCombiningMarkRune(shaped.Glyphs[gj].Rune) || shaped.Glyphs[gj].Advance <= 0) {
					gj++
				}
				if seenBase {
					spacingAcc += st.CharSpacing
				}
				seenBase = true
				baseX := shaped.Glyphs[gi].X
				cGlyphs := make([]SceneGlyph, gj-gi)
				var csBuf strings.Builder
				cw := 0.0
				for k := gi; k < gj; k++ {
					g := shaped.Glyphs[k]
					g.X -= baseX
					cGlyphs[k-gi] = g
					if g.Rune != 0 {
						csBuf.WriteRune(g.Rune)
					}
					if g.Advance > 0 {
						cw += g.Advance * scaleX
					}
				}
				if cw <= 0 {
					cw = st.FontSize * 0.5 * scaleX
				}
				gx := st.X + baseX*scaleX + spacingAcc
				cPt := gfxgo.Pt(gx+cw*0.5, baseY)
				if needItemMat {
					cPt = st.Matrix.TransformPoint(cPt)
				}
				u := clamp01((cPt.X - srcBox.Min.X) / sw)
				v := clamp01((cPt.Y - srcBox.Min.Y) / sh)
				uL := math.Max(u-0.008, 0)
				uR := math.Min(u+0.008, 1)
				if uR-uL < 1e-5 {
					uL, uR = 0, 0.01
				}
				pMid := mapNorm(u, v)
				pL := mapNorm(uL, v)
				pR := mapNorm(uR, v)
				ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
				ct := &SceneText{
					X:              0,
					Y:              0,
					Width:          cw,
					Height:         st.Height,
					FontSize:       st.FontSize,
					Baseline:       baseY - st.Y,
					FontFamily:     st.FontFamily,
					Weight:         st.Weight,
					Bold:           st.Bold,
					Italic:         st.Italic,
					Color:          st.Color,
					Background:     cloneColorPtr(st.Background),
					Text:           csBuf.String(),
					Lang:           st.Lang,
					Glyphs:         cGlyphs,
					CharScaleX:     st.CharScaleX,
					EmphasisMark:   st.EmphasisMark,
					Emboss:         st.Emboss,
					Imprint:        st.Imprint,
					Kumimoji:       st.Kumimoji,
					Underline:      st.Underline,
					UnderlineStyle: st.UnderlineStyle,
					UnderlineColor: cloneColorPtr(st.UnderlineColor),
					Strikeout:      st.Strikeout,
					DoubleStrike:   st.DoubleStrike,
					Fill:           cloneScenePaintPtr(st.Fill),
					Stroke:         cloneSceneStrokePtr(st.Stroke),
					Effects:        cloneSceneEffectsPtr(st.Effects),
					OpenType:       cloneOpenTypeFeaturesPtr(st.OpenType),
					TableID:        st.TableID,
					TableRow:       st.TableRow,
					TableCol:       st.TableCol,
					LinkURI:        st.LinkURI,
				}
				ct.Matrix = warpMat.Mul(gfxgo.Translate(pMid.X, pMid.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-cw*0.5, -ct.Baseline))
				out = append(out, SceneElement{Kind: SceneElementText, Text: ct})
				gi = gj
			}
		}
	}
	flushRingSlices()
	return out
}

// textRect 按ECMA-376<a:rect>与指南公式在EMU坐标系求值自定义几何的局部文本排版矩形并换算回pt
// 入参: w 图形宽度(pt), h 图形高度(pt)
// 返回: gfxgo.Rect 求值后的局部文本矩形(pt), bool 是否定义了有效文本矩形
func (g *dmlCustomGeom) textRect(w, h float64) (gfxgo.Rect, bool) {
	if g == nil || !g.TextRect.Has || w <= 0 || h <= 0 {
		return gfxgo.Rect{}, false
	}
	wEMU, hEMU := w*emuPerPt, h*emuPerPt
	var env dmlGeomEnv
	evalDMLCustomGeomEnvFast(&env, *g, wEMU, hEMU)
	l := 0.0
	if g.TextRect.L != "" {
		l, _, _ = env.evalArg(strings.TrimSpace(g.TextRect.L))
	}
	t := 0.0
	if g.TextRect.T != "" {
		t, _, _ = env.evalArg(strings.TrimSpace(g.TextRect.T))
	}
	r := wEMU
	if g.TextRect.R != "" {
		r, _, _ = env.evalArg(strings.TrimSpace(g.TextRect.R))
	}
	b := hEMU
	if g.TextRect.B != "" {
		b, _, _ = env.evalArg(strings.TrimSpace(g.TextRect.B))
	}
	l = emuToPt(l)
	t = emuToPt(t)
	r = emuToPt(r)
	b = emuToPt(b)
	if r <= l || b <= t {
		return gfxgo.Rect{}, false
	}
	return gfxgo.Rect{Min: gfxgo.Pt(l, t), Max: gfxgo.Pt(r, b)}, true
}

// init 初始化零分配几何变量求值环境基础宽高
// 入参: w 图形宽度, h 图形高度
func (e *dmlGeomEnv) init(w, h float64) {
	e.w = w
	e.h = h
	e.ss = math.Min(w, h)
	e.ls = math.Max(w, h)
	e.vars = e.inline[:0]
	e.index = nil
}

// lookup 查询自定义变量或内置变量的值及形状EMU标记
// 入参: tok 变量名
// 返回: float64 变量值, bool 是否为形状级EMU, bool 是否存在
func (e *dmlGeomEnv) lookup(tok string) (float64, bool, bool) {
	if e.index != nil {
		if i, ok := e.index[tok]; ok {
			v := e.vars[i]
			return v.val, v.shapeEMU, true
		}
	} else {
		for i := len(e.vars) - 1; i >= 0; i-- {
			if e.vars[i].name == tok {
				return e.vars[i].val, e.vars[i].shapeEMU, true
			}
		}
	}
	return dmlLookupBuiltinGeomVar(tok, e.w, e.h, e.ss, e.ls)
}

// set 写入或覆盖自定义导引变量并在变量数较多时惰性启用哈希索引
// 入参: name 变量名, val 变量值, shapeEMU 是否依赖形状级EMU单位
func (e *dmlGeomEnv) set(name string, val float64, shapeEMU bool) {
	if e.index != nil {
		if i, ok := e.index[name]; ok {
			e.vars[i].val = val
			e.vars[i].shapeEMU = shapeEMU
			return
		}
		e.index[name] = len(e.vars)
		e.vars = append(e.vars, dmlGeomVar{name: name, val: val, shapeEMU: shapeEMU})
		return
	}
	for i := range e.vars {
		if e.vars[i].name == name {
			e.vars[i].val = val
			e.vars[i].shapeEMU = shapeEMU
			return
		}
	}
	e.vars = append(e.vars, dmlGeomVar{name: name, val: val, shapeEMU: shapeEMU})
	if len(e.vars) >= 24 {
		e.index = make(map[string]int, len(e.vars)*2)
		for i := range e.vars {
			e.index[e.vars[i].name] = i
		}
	}
}

// evalArg 从快速几何环境或数字字面量求值单个操作数
// 入参: tok 操作数字符串
// 返回: float64 求值结果, bool 是否来自形状级EMU变量, bool 是否命中环境符号
func (e *dmlGeomEnv) evalArg(tok string) (float64, bool, bool) {
	if tok == "" {
		return 0, false, false
	}
	if v, emu, ok := e.lookup(tok); ok {
		if isFiniteFloat(v) {
			return v, emu, true
		}
		return 0, emu, true
	}
	if v, err := strconv.ParseFloat(tok, 64); err == nil && isFiniteFloat(v) {
		return v, false, false
	}
	return 0, false, false
}

// evalFormulaAndUnit 单遍零分配求值单个ECMA-376公式指令并同步返回是否依赖形状级EMU单位
// 入参: fmla 公式字符串
// 返回: float64 公式计算结果, bool 是否为形状级EMU单位
func (e *dmlGeomEnv) evalFormulaAndUnit(fmla string) (float64, bool) {
	toks, cnt := dmlSplitFormulaTokens(fmla)
	if cnt == 0 {
		return 0, false
	}
	var a1, a2, a3 float64
	var e1, e2, e3 bool
	if cnt > 1 {
		a1, e1, _ = e.evalArg(toks[1])
	}
	if cnt > 2 {
		a2, e2, _ = e.evalArg(toks[2])
	}
	if cnt > 3 {
		a3, e3, _ = e.evalArg(toks[3])
	}
	const angScale = math.Pi / 10800000.0
	var res float64
	var isEMU bool
	switch toks[0] {
	case "val":
		res = a1
		isEMU = e1
	case "*/":
		numEMU := 0
		if e1 {
			numEMU++
		}
		if e2 {
			numEMU++
		}
		denEMU := 0
		if e3 {
			denEMU++
		}
		isEMU = numEMU > denEMU
		if a3 == 0 {
			return 0, isEMU
		}
		res = (a1 * a2) / a3
	case "+-":
		res = a1 + a2 - a3
		isEMU = e1 || e2 || e3
	case "+/":
		isEMU = (e1 || e2) && !e3
		if a3 == 0 {
			return 0, isEMU
		}
		res = (a1 + a2) / a3
	case "?:":
		if a1 > 0 {
			res = a2
			isEMU = e2
		} else {
			res = a3
			isEMU = e3
		}
	case "abs":
		res = math.Abs(a1)
		isEMU = e1
	case "min":
		if a1 <= a2 {
			res = a1
			isEMU = e1
		} else {
			res = a2
			isEMU = e2
		}
	case "max":
		if a1 >= a2 {
			res = a1
			isEMU = e1
		} else {
			res = a2
			isEMU = e2
		}
	case "sin":
		res = a1 * math.Sin(a2*angScale)
		isEMU = e1
	case "cos":
		res = a1 * math.Cos(a2*angScale)
		isEMU = e1
	case "tan":
		res = a1 * math.Tan(a2*angScale)
		isEMU = e1
	case "at2":
		res = math.Atan2(a2, a1) / angScale
		isEMU = false
	case "cat2":
		res = a1 * math.Cos(math.Atan2(a3, a2))
		isEMU = e1
	case "sat2":
		res = a1 * math.Sin(math.Atan2(a3, a2))
		isEMU = e1
	case "sqrt":
		isEMU = e1
		if a1 <= 0 {
			return 0, isEMU
		}
		res = math.Sqrt(a1)
	case "mod":
		res = math.Sqrt(a1*a1 + a2*a2 + a3*a3)
		isEMU = e1 || e2 || e3
	case "pin":
		if a2 < a1 {
			res = a1
			isEMU = e1
		} else if a2 > a3 {
			res = a3
			isEMU = e3
		} else {
			res = a2
			isEMU = e2
		}
	default:
		res, isEMU, _ = e.evalArg(toks[0])
	}
	if !isFiniteFloat(res) {
		return 0, isEMU
	}
	return res, isEMU
}
