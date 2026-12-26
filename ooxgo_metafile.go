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
	"compress/gzip"
	"context"
	"encoding/binary"
	"fmt"
	"image"
	"io"
	"math"
	"math/bits"
	"sort"
	"strings"
	"sync"
	"unicode/utf16"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// EMF扩展记录类型、光栅操作码、文本对齐与裁剪模式常量
const (
	emrSetMapMode              uint32 = 17
	emrSetBkMode               uint32 = 18
	emrSetTextAlign            uint32 = 22
	emrSetTextColor            uint32 = 24
	emrSetBkColor              uint32 = 25
	emrOffsetClipRgn           uint32 = 26
	emrExcludeClipRect         uint32 = 29
	emrIntersectClipRect       uint32 = 30
	emrScaleViewportExtEx      uint32 = 31
	emrScaleWindowExtEx        uint32 = 32
	emrAngleArc                uint32 = 41
	emrArc                     uint32 = 45
	emrChord                   uint32 = 46
	emrPie                     uint32 = 47
	emrExtFloodFill            uint32 = 53
	emrArcTo                   uint32 = 55
	emrPolyDraw                uint32 = 56
	emrSetArcDirection         uint32 = 57
	emrSetMiterLimit           uint32 = 58
	emrFlattenPath             uint32 = 65
	emrWidenPath               uint32 = 66
	emrSelectClipPath          uint32 = 67
	emrAbortPath               uint32 = 68
	emrComment                 uint32 = 70
	emrFillRgn                 uint32 = 71
	emrFrameRgn                uint32 = 72
	emrPaintRgn                uint32 = 74
	emrExtSelectClipRgn        uint32 = 75
	emrBitBlt                  uint32 = 76
	emrStretchBlt              uint32 = 77
	emrMaskBlt                 uint32 = 78
	emrPlgBlt                  uint32 = 79
	emrSetDIBitsToDevice       uint32 = 80
	emrStretchDIBits           uint32 = 81
	emrExtCreateFontIndirectW  uint32 = 82
	emrExtTextOutA             uint32 = 83
	emrExtTextOutW             uint32 = 84
	emrPolyDraw16              uint32 = 92
	emrCreateMonoBrush         uint32 = 93
	emrCreateDIBPatternBrushPt uint32 = 94
	emrPolyTextOutA            uint32 = 96
	emrPolyTextOutW            uint32 = 97
	emrSmallTextOut            uint32 = 108
	emrAlphaBlend              uint32 = 114
	emrSetLayout               uint32 = 115
	emrTransparentBlt          uint32 = 116
	emrGradientFill            uint32 = 118
	emfPlusCommentSig          uint32 = 0x2B464D45
	metafileMaxNestDepth              = 4
	emfBrushHatched            uint32 = 2
	emfBkOpaque                uint32 = 2
	emfClipAnd                 uint32 = 1
	emfClipOr                  uint32 = 2
	emfClipXor                 uint32 = 3
	emfClipDiff                uint32 = 4
	emfClipCopy                uint32 = 5
	emfEtoOpaque               uint32 = 0x0002
	emfEtoClipped              uint32 = 0x0004
	emfEtoGlyphIndex           uint32 = 0x0010
	emfEtoSmallChars           uint32 = 0x0100
	emfEtoNoRect               uint32 = 0x0200
	emfLayoutRTL               uint32 = 0x0001
	emfTextAlignRight          uint32 = 0x0002
	emfTextAlignCenter         uint32 = 0x0006
	emfTextAlignBottom         uint32 = 0x0008
	emfTextAlignBaseline       uint32 = 0x0018
	emfTextAlignUpdateCP       uint32 = 0x0001
	emfPtCloseFigure           byte   = 0x01
	emfPtLineTo                byte   = 0x02
	emfPtBezierTo              byte   = 0x04
	emfPtMoveTo                byte   = 0x06
	gdiMapModeText             uint32 = 1
	gdiMapModeLoMetric         uint32 = 2
	gdiMapModeHiMetric         uint32 = 3
	gdiMapModeLoEnglish        uint32 = 4
	gdiMapModeHiEnglish        uint32 = 5
	gdiMapModeTwips            uint32 = 6
	gdiMapModeIsotropic        uint32 = 7
)

// WMF扩展记录类型常量
const (
	wmrCreatePalette         uint16 = 0x00F7
	wmrCreateBrush           uint16 = 0x00F8
	wmrSetBkMode             uint16 = 0x0102
	wmrSetMapMode            uint16 = 0x0103
	wmrInvertRegion          uint16 = 0x012A
	wmrPaintRegion           uint16 = 0x012B
	wmrSelectClipRegion      uint16 = 0x012C
	wmrSetTextAlign          uint16 = 0x012E
	wmrDIBCreatePatternBrush uint16 = 0x0142
	wmrCreatePatternBrush    uint16 = 0x01F9
	wmrSetBkColor            uint16 = 0x0201
	wmrSetTextColor          uint16 = 0x0209
	wmrSetViewportOrg        uint16 = 0x020D
	wmrSetViewportExt        uint16 = 0x020E
	wmrOffsetWindowOrg       uint16 = 0x020F
	wmrOffsetViewportOrg     uint16 = 0x0211
	wmrOffsetClipRgn         uint16 = 0x0220
	wmrFillRegion            uint16 = 0x0228
	wmrCreateFontIndirect    uint16 = 0x02FB
	wmrCreateBitmapIndirect  uint16 = 0x02FD
	wmrScaleWindowExt        uint16 = 0x0410
	wmrScaleViewportExt      uint16 = 0x0412
	wmrExcludeClipRect       uint16 = 0x0415
	wmrIntersectClipRect     uint16 = 0x0416
	wmrFloodFill             uint16 = 0x0419
	wmrFrameRegion           uint16 = 0x0429
	wmrTextOut               uint16 = 0x0521
	wmrExtFloodFill          uint16 = 0x0548
	wmrPatBlt                uint16 = 0x061D
	wmrEscape                uint16 = 0x0626
	wmrCreateBitmap          uint16 = 0x06FE
	wmrCreateRegion          uint16 = 0x06FF
	wmrArc                   uint16 = 0x0817
	wmrPie                   uint16 = 0x081A
	wmrChord                 uint16 = 0x0830
	wmrBitBlt                uint16 = 0x0922
	wmrDIBBitBlt             uint16 = 0x0940
	wmrExtTextOut            uint16 = 0x0A32
	wmrStretchBlt            uint16 = 0x0B23
	wmrDIBStretchBlt         uint16 = 0x0B41
	wmrPlgBlt                uint16 = 0x0C23
	wmrSetDIBToDev           uint16 = 0x0D33
	wmrStretchDIB            uint16 = 0x0F43
	wmfEscapeMFComment       uint16 = 0x000F
	wmfCommentEMFSignature   uint32 = 0x43464D57
)

// EMF+记录类型、对象类型与画刷/像素格式常量
const (
	emfpRecHeader                   uint16 = 0x4001
	emfpRecEndOfFile                uint16 = 0x4002
	emfpRecObject                   uint16 = 0x4008
	emfpRecClear                    uint16 = 0x4009
	emfpRecFillRects                uint16 = 0x400A
	emfpRecDrawRects                uint16 = 0x400B
	emfpRecFillPolygon              uint16 = 0x400C
	emfpRecDrawLines                uint16 = 0x400D
	emfpRecFillEllipse              uint16 = 0x400E
	emfpRecDrawEllipse              uint16 = 0x400F
	emfpRecFillPie                  uint16 = 0x4010
	emfpRecDrawPie                  uint16 = 0x4011
	emfpRecDrawArc                  uint16 = 0x4012
	emfpRecFillRegion               uint16 = 0x4013
	emfpRecFillPath                 uint16 = 0x4014
	emfpRecDrawPath                 uint16 = 0x4015
	emfpRecFillClosedCurve          uint16 = 0x4016
	emfpRecDrawClosedCurve          uint16 = 0x4017
	emfpRecDrawCurve                uint16 = 0x4018
	emfpRecDrawBeziers              uint16 = 0x4019
	emfpRecDrawImage                uint16 = 0x401A
	emfpRecDrawImagePoints          uint16 = 0x401B
	emfpRecDrawString               uint16 = 0x401C
	emfpRecSave                     uint16 = 0x4025
	emfpRecRestore                  uint16 = 0x4026
	emfpRecBeginContainer           uint16 = 0x4027
	emfpRecBeginContainerNoParams   uint16 = 0x4028
	emfpRecEndContainer             uint16 = 0x4029
	emfpRecSetWorldTransform        uint16 = 0x402A
	emfpRecResetWorldTransform      uint16 = 0x402B
	emfpRecMultiplyWorldTransform   uint16 = 0x402C
	emfpRecTranslateWorldTransform  uint16 = 0x402D
	emfpRecScaleWorldTransform      uint16 = 0x402E
	emfpRecRotateWorldTransform     uint16 = 0x402F
	emfpRecSetPageTransform         uint16 = 0x4030
	emfpRecResetClip                uint16 = 0x4031
	emfpRecSetClipRect              uint16 = 0x4032
	emfpRecSetClipPath              uint16 = 0x4033
	emfpRecSetClipRegion            uint16 = 0x4034
	emfpRecOffsetClip               uint16 = 0x4035
	emfpRecDrawDriverString         uint16 = 0x4036
	emfpObjBrush                    uint8  = 1
	emfpObjPen                      uint8  = 2
	emfpObjPath                     uint8  = 3
	emfpObjRegion                   uint8  = 4
	emfpObjImage                    uint8  = 5
	emfpObjFont                     uint8  = 6
	emfpObjStringFormat             uint8  = 7
	emfpObjImageAttributes          uint8  = 8
	emfpBrushSolid                  uint32 = 0
	emfpBrushHatch                  uint32 = 1
	emfpBrushTexture                uint32 = 2
	emfpBrushPathGrad               uint32 = 3
	emfpBrushLinearGrad             uint32 = 4
	emfpUnitWorld                   uint32 = 0
	emfpUnitDisplay                 uint32 = 1
	emfpUnitPoint                   uint32 = 3
	emfpUnitInch                    uint32 = 4
	emfpUnitDocument                uint32 = 5
	emfpUnitMillimeter              uint32 = 6
	emfpDriverStringCmapLookup      uint32 = 0x0001
	emfpDriverStringVertical        uint32 = 0x0002
	emfpDriverStringRealizedAdvance uint32 = 0x0004
	emfpMaxRegionDepth                     = 64
	metafileMaxSurfacePixels               = uint64(1) << (25 + (^uint(0)>>63)*3)
	metafileMaxSurfaceAllocBytes           = uint64(1) << (27 + (^uint(0)>>63)*3)
	metafileMaxTotalSurfaceBytes           = uint64(96<<20) + uint64(^uint(0)>>63)*uint64(416<<20)
	metafileMaxOffscreenOps                = 1024
	metafileMaxOffscreenElemSteps          = 262144
	metafileMinFontSizePt                  = 0.5
	metafileMaxFontSizePt                  = 4096.0
	metafileMaxGzipBytes                   = 64 << 20
	dibCompJPEG                     uint32 = 4
	dibCompPNG                      uint32 = 5
)

// GDI影线、GDI+影线与默认图元字体目录惰性缓存变量
var (
	defaultMetafileFontsOnce       sync.Once
	defaultMetafileFontsInst       *fontCatalog
	defaultExpandMetafileFontsOnce sync.Once
	defaultExpandMetafileFontsInst *fontCatalog
	gdiHatchPatternNames           = map[uint32]string{
		0: "horz",
		1: "vert",
		2: "dnDiag",
		3: "upDiag",
		4: "cross",
		5: "diagCross",
	}
	emfpHatchPatternNames = []string{
		"horz", "vert", "dnDiag", "upDiag", "cross", "diagCross",
		"pct5", "pct10", "pct20", "pct25", "pct30", "pct40", "pct50", "pct60", "pct70", "pct75", "pct80", "pct90",
		"ltDnDiag", "ltUpDiag", "dkDnDiag", "dkUpDiag", "wdDnDiag", "wdUpDiag",
		"ltVert", "ltHorz", "narVert", "narHorz", "dkVert", "dkHorz",
		"dashDnDiag", "dashUpDiag", "dashHorz", "dashVert",
		"smConfetti", "lgConfetti", "zigZag", "wave", "diagBrick", "horzBrick",
		"weave", "plaid", "divot", "dotGrid", "dotDmnd", "shingle", "trellis", "sphere",
		"smGrid", "smCheck", "lgCheck", "openDmnd", "solidDmnd",
	}
)

// mfFont 描述经典EMF/WMF逻辑字体属性
type mfFont struct {
	Family     string
	Height     float64
	Escapement float64
	Bold       bool
	Italic     bool
	Underline  bool
	Strikeout  bool
}

// mfPen 描述经典EMF/WMF增强画笔对象
type mfPen struct {
	Null      bool
	Color     gfxgo.Color
	Width     float64
	Cap       gfxgo.LineCap
	Join      gfxgo.LineJoin
	Dashes    []float64
	Geometric bool
}

// mfBrush 描述经典EMF/WMF增强画刷对象
type mfBrush struct {
	Null        bool
	Color       gfxgo.Color
	Hatched     bool
	Hatch       uint32
	PatternImg  []byte
	PatternFmt  string
	MonoPattern bool
	MonoBMI     []byte
	MonoBits    []byte
}

// mfObject 描述经典EMF/WMF句柄对象槽位
type mfObject struct {
	Kind   uint8
	Pen    mfPen
	Brush  mfBrush
	Font   mfFont
	Region gfxgo.Path
}

// mfClipItem 描述经典EMF/WMF逻辑裁剪栈中的单层裁剪状态
type mfClipItem struct {
	id   uint64
	path gfxgo.Path
	rule gfxgo.FillRule
}

// mfDC 描述增强EMF/WMF可压栈恢复的设备上下文状态
type mfDC struct {
	winOrgX        float64
	winOrgY        float64
	winExtX        float64
	winExtY        float64
	vpOrgX         float64
	vpOrgY         float64
	vpExtX         float64
	vpExtY         float64
	hasWinExt      bool
	hasVpExt       bool
	mapMode        uint32
	layoutRTL      bool
	layoutMirrorX  float64
	world          gfxgo.Matrix
	curX           float64
	curY           float64
	polyFillMode   gfxgo.FillRule
	arcDirCW       bool
	miterLimit     float64
	textColor      gfxgo.Color
	bkColor        gfxgo.Color
	bkMode         uint32
	textAlign      uint32
	pen            mfPen
	brush          mfBrush
	font           mfFont
	clips          []mfClipItem
	clipPath       gfxgo.Path
	hasClip        bool
	clipEmpty      bool
	clipComplement bool
}

// emfpBrush 描述EMF+对象表中的画刷定义
type emfpBrush struct {
	Kind            uint32
	Color           gfxgo.Color
	BackColor       gfxgo.Color
	HatchStyle      uint32
	Rect            gfxgo.Rect
	StartColor      gfxgo.Color
	EndColor        gfxgo.Color
	Stops           []SceneGradientStop
	CenterColor     gfxgo.Color
	CenterPoint     gfxgo.Point
	SurroundColors  []gfxgo.Color
	Boundary        gfxgo.Path
	BoundaryPts     []gfxgo.Point
	HasFocusScales  bool
	FocusScaleX     float64
	FocusScaleY     float64
	HasPresetColors bool
	BlendPositions  []float64
	BlendFactors    []float64
	Matrix          gfxgo.Matrix
	HasMatrix       bool
	WrapMode        uint32
	Image           *emfpImage
}

// emfpCustomCap 描述EMF+画笔自定义箭头或路径端帽
type emfpCustomCap struct {
	IsArrow     bool
	Width       float64
	Height      float64
	MiddleInset float64
	Filled      bool
	WidthScale  float64
	BaseInset   float64
	FillPath    gfxgo.Path
	LinePath    gfxgo.Path
}

// emfpPen 描述EMF+对象表中的画笔定义
type emfpPen struct {
	Brush          emfpBrush
	Width          float64
	Cosmetic       bool
	Unit           uint32
	Transform      gfxgo.Matrix
	HasMat         bool
	Cap            gfxgo.LineCap
	Join           gfxgo.LineJoin
	MiterLimit     float64
	Dashes         []float64
	DashOffset     float64
	Align          string
	Compound       string
	CompoundArray  []float64
	StartCap       uint32
	EndCap         uint32
	CustomStartCap *emfpCustomCap
	CustomEndCap   *emfpCustomCap
}

// emfpPath 描述EMF+对象表中的矢量路径
type emfpPath struct {
	Path     gfxgo.Path
	FillRule gfxgo.FillRule
}

// emfpRegion 描述EMF+对象表中的区域路径与补集代数状态
type emfpRegion struct {
	Path         gfxgo.Path
	IsEmpty      bool
	IsInfinite   bool
	IsComplement bool
}

// emfpImage 描述EMF+对象表中的位图或内嵌图元对象
type emfpImage struct {
	IsMetafile bool
	Data       []byte
	Bitmap     *scenePredecodedBitmap
	Format     string
	Width      int
	Height     int
}

// emfpFont 描述EMF+对象表中的字体对象
type emfpFont struct {
	Family    string
	EmSize    float64
	Unit      uint32
	Bold      bool
	Italic    bool
	Underline bool
	Strikeout bool
}

// emfpStringFormat 描述EMF+对象表中的文本对齐、排版与截断标志
type emfpStringFormat struct {
	Flags     uint32
	Align     uint32
	LineAlign uint32
	Trimming  uint32
}

// emfpColorMapEntry 描述EMF+图像属性中的单条颜色映射替换项
type emfpColorMapEntry struct {
	OldColor gfxgo.Color
	NewColor gfxgo.Color
}

// emfpImageAttributes 描述EMF+对象表中的图像色彩矩阵、透明色键、Gamma、颜色映射与阈值属性
type emfpImageAttributes struct {
	WrapMode       uint32
	ClampColor     gfxgo.Color
	ObjectClamp    int32
	HasColorMatrix bool
	ColorMatrix    [20]float64
	HasColorKey    bool
	ColorKeyLow    gfxgo.Color
	ColorKeyHigh   gfxgo.Color
	HasGamma       bool
	Gamma          float64
	ColorMap       []emfpColorMapEntry
	HasThreshold   bool
	Threshold      float64
}

// emfpObject 描述EMF+的64槽位对象表中的单个对象
type emfpObject struct {
	Kind         uint8
	Brush        emfpBrush
	Pen          emfpPen
	Path         emfpPath
	Region       emfpRegion
	Image        emfpImage
	Font         emfpFont
	StringFormat emfpStringFormat
	ImageAttrs   emfpImageAttributes
}

// emfpState 描述EMF+可保存恢复的图形状态与容器帧
type emfpState struct {
	stackID        uint32
	isContainer    bool
	world          gfxgo.Matrix
	pageUnit       uint32
	pageScale      float64
	container      gfxgo.Matrix
	clipPath       gfxgo.Path
	hasClip        bool
	clipEmpty      bool
	clipComplement bool
}

// emfpContinueBuf 保存跨记录续传的EMF+对象拼装缓冲
type emfpContinueBuf struct {
	active  bool
	objID   uint8
	objType uint8
	data    []byte
}

// mfSurfaceBudget 维护单元文件及其嵌套子图元共享的累计像素表面字节与离屏重绘预算
type mfSurfaceBudget struct {
	usedBytes         uint64
	offscreenOps      int
	offscreenElemStep int
}

// emfpParser 保存EMF+流式解码器的完整运行时状态
type emfpParser struct {
	fonts          *fontCatalog
	budget         *mfSurfaceBudget
	nestDepth      int
	dpiX           float64
	dpiY           float64
	pageUnit       uint32
	pageScale      float64
	world          gfxgo.Matrix
	container      gfxgo.Matrix
	objects        [64]emfpObject
	states         []emfpState
	cont           emfpContinueBuf
	clipDepth      int
	clipPath       gfxgo.Path
	hasClip        bool
	clipEmpty      bool
	clipComplement bool
	elems          []SceneElement
	hasContent     bool
}

// getDefaultMetafileFonts 惰性初始化并返回禁用系统扫描的默认图元与公式字体目录
// 返回: *fontCatalog 默认图元字体目录指针
func getDefaultMetafileFonts() *fontCatalog {
	defaultMetafileFontsOnce.Do(func() {
		defaultMetafileFontsInst = newFontCatalogWithOptions(FontOptions{DisableSystem: true}, nil)
	})
	return defaultMetafileFontsInst
}

// getDefaultExpandMetafileFonts 惰性初始化并返回采用默认系统字体策略的ExpandMetafile共享字体目录
// 返回: *fontCatalog ExpandMetafile默认字体目录指针
func getDefaultExpandMetafileFonts() *fontCatalog {
	defaultExpandMetafileFontsOnce.Do(func() {
		defaultExpandMetafileFontsInst = newFontCatalogWithOptions(FontOptions{}, nil)
	})
	return defaultExpandMetafileFontsInst
}

// decompressMetafileGzip 对0x1F 0x8B开头的EMZ/WMZ压缩元文件执行受安全上限保护的Gzip解压
// 入参: data Gzip压缩字节切片
// 返回: []byte 解压后的原始元文件字节切片, bool 是否解压成功且未超限
func decompressMetafileGzip(data []byte) ([]byte, bool) {
	if len(data) < 10 || data[0] != 0x1F || data[1] != 0x8B {
		return nil, false
	}
	zr, err := gzip.NewReader(bytes.NewReader(data))
	if err != nil {
		return nil, false
	}
	defer zr.Close()
	zr.Multistream(false)
	raw, err := io.ReadAll(io.LimitReader(zr, metafileMaxGzipBytes+1))
	if err != nil || int64(len(raw)) > metafileMaxGzipBytes {
		return nil, false
	}
	return raw, true
}

// expandMetafileCore 使用指定字体目录将EMF+/EMF/WMF矢量字节流展开为指定尺寸的统一SceneElement切片并物化轮廓
// 入参: data 图元原始字节流, width 目标绘制宽度pt, height 目标绘制高度pt, fonts 生效字体目录
// 返回: []SceneElement 展开后的场景元素切片, bool 是否识别并展开成功
func expandMetafileCore(data []byte, width, height float64, fonts *fontCatalog) ([]SceneElement, bool) {
	elems, ok := parseMetafileToSceneElements(data, width, height, fonts)
	if !ok {
		return nil, false
	}
	for i := range elems {
		if elems[i].Image != nil && len(elems[i].Image.Data) == 0 && elems[i].Image.bitmap != nil {
			elems[i].Image.Data = elems[i].Image.bitmap.encodePNG(nil)
			if elems[i].Image.Format == "" {
				elems[i].Image.Format = "png"
			}
		}
	}
	materializeSceneElementsOutlines(elems)
	return elems, true
}

// ExpandMetafile 将EMF+/EMF/WMF及压缩EMZ/WMZ矢量字节流无损展开为指定尺寸的统一SceneElement切片
// 入参: data 图元原始或Gzip压缩字节流, widthPt 目标绘制宽度pt, heightPt 目标绘制高度pt, opts 可选字体查找配置
// 返回: []SceneElement 展开后的场景元素切片, error 格式不支持或展开失败错误
func ExpandMetafile(data []byte, widthPt, heightPt float64, opts ...FontOptions) ([]SceneElement, error) {
	if len(data) == 0 {
		return nil, fmt.Errorf("%w: empty metafile data", ErrUnsupportedFormat)
	}
	fonts := getDefaultExpandMetafileFonts()
	if len(opts) > 0 {
		opt := opts[len(opts)-1]
		if len(opt.Dirs) > 0 || len(opt.FS) > 0 || opt.Lookup != nil || opt.DisableSystem {
			fonts = newFontCatalogWithOptions(opt, nil)
		}
	}
	elems, ok := expandMetafileCore(data, widthPt, heightPt, fonts)
	if !ok {
		return nil, fmt.Errorf("%w: unsupported or invalid metafile", ErrUnsupportedFormat)
	}
	return elems, nil
}

// mfSurfaceAllocBytes 参照统一图像限额防溢出校验单表面宽高并返回预乘RGBA8字节数
// 入参: w 表面像素宽度, h 表面像素高度
// 返回: uint64 表面占用字节数, bool 是否在单表面安全限额内
func mfSurfaceAllocBytes(w, h int) (uint64, bool) {
	if w <= 0 || h <= 0 {
		return 0, false
	}
	hiPx, pixels := bits.Mul64(uint64(w), uint64(h))
	if hiPx != 0 || pixels > metafileMaxSurfacePixels {
		return 0, false
	}
	hiB, totalBytes := bits.Mul64(pixels, 4)
	if hiB != 0 || totalBytes > metafileMaxSurfaceAllocBytes || totalBytes > uint64(math.MaxInt) {
		return 0, false
	}
	return totalBytes, true
}

// mfCanReserveSurface 校验单表面尺寸与元文件级累计表面总预算是否允许新分配
// 入参: w 表面像素宽度, h 表面像素高度, budget 元文件累计表面预算指针
// 返回: uint64 本次表面占用字节数, bool 是否允许分配
func mfCanReserveSurface(w, h int, budget *mfSurfaceBudget) (uint64, bool) {
	need, ok := mfSurfaceAllocBytes(w, h)
	if !ok {
		return 0, false
	}
	if budget != nil && (need > metafileMaxTotalSurfaceBytes || budget.usedBytes > metafileMaxTotalSurfaceBytes-need) {
		return 0, false
	}
	return need, true
}

// mfMatrixFinite 校验变换矩阵全部分量均为有限实数
// 入参: m 待检变换矩阵
// 返回: bool 是否全部分量有限
func mfMatrixFinite(m gfxgo.Matrix) bool {
	for _, v := range m {
		if !isFiniteFloat(v) {
			return false
		}
	}
	return true
}

// mfPointFinite 校验二维坐标点分量均为有限实数
// 入参: pt 待检坐标点
// 返回: bool 是否全部分量有限
func mfPointFinite(pt gfxgo.Point) bool {
	return isFiniteFloat(pt.X) && isFiniteFloat(pt.Y)
}

// mfRectFinite 校验矩形四边界坐标均为有限实数
// 入参: r 待检矩形
// 返回: bool 是否四边界有限
func mfRectFinite(r gfxgo.Rect) bool {
	return isFiniteFloat(r.Min.X) && isFiniteFloat(r.Min.Y) && isFiniteFloat(r.Max.X) && isFiniteFloat(r.Max.Y)
}

// mfScaleOffscreenDims 在float64空间校验有限性与正数并等比缩容至maxDim以内后再安全转为整数像素尺寸
// 入参: w 原始宽度, h 原始高度, minDim 允许最小像素边长, maxDim 允许最大像素边长
// 返回: int 缩容后宽度, int 缩容后高度, bool 是否为有效正有限尺寸
func mfScaleOffscreenDims(w, h float64, minDim, maxDim int) (int, int, bool) {
	if !isFiniteFloat(w) || !isFiniteFloat(h) || w <= 0 || h <= 0 || minDim < 1 || maxDim < minDim {
		return 0, 0, false
	}
	fw := math.Ceil(w)
	fh := math.Ceil(h)
	if !isFiniteFloat(fw) || !isFiniteFloat(fh) {
		return 0, 0, false
	}
	fMin := float64(minDim)
	fMax := float64(maxDim)
	if fw < fMin {
		fw = fMin
	}
	if fh < fMin {
		fh = fMin
	}
	if fw > fMax || fh > fMax {
		maxSide := math.Max(fw, fh)
		fw = math.Round((fw / maxSide) * fMax)
		fh = math.Round((fh / maxSide) * fMax)
		if fw < fMin {
			fw = fMin
		}
		if fh < fMin {
			fh = fMin
		}
		if fw > fMax {
			fw = fMax
		}
		if fh > fMax {
			fh = fMax
		}
	}
	return int(fw), int(fh), true
}

// mfReserveOffscreenOp 按共享预算校验并扣减一次离屏光栅化操作与元素重绘步数预算
// 入参: budget 共享表面预算指针, elemCount 本次拟重绘的历史场景元素数
// 返回: bool 是否在离屏重绘预算内并已完成扣减
func mfReserveOffscreenOp(budget *mfSurfaceBudget, elemCount int) bool {
	if budget == nil {
		return true
	}
	steps := elemCount
	if steps < 1 {
		steps = 1
	}
	if budget.offscreenOps >= metafileMaxOffscreenOps || steps > metafileMaxOffscreenElemSteps || budget.offscreenElemStep > metafileMaxOffscreenElemSteps-steps {
		return false
	}
	budget.offscreenOps++
	budget.offscreenElemStep += steps
	return true
}

// mfNewSurface 按统一单表面限额与元文件总预算分配预乘RGBA8像素表面
// 入参: w 表面像素宽度, h 表面像素高度, budget 元文件累计表面预算指针
// 返回: *gfxgo.Surface 新分配的像素表面, bool 是否分配成功
func mfNewSurface(w, h int, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	need, ok := mfCanReserveSurface(w, h, budget)
	if !ok {
		return nil, false
	}
	surf, err := gfxgo.NewSurface(w, h, gfxgo.PixelRGBA8Premul, gfxgo.SRGB())
	if err != nil || surf == nil {
		return nil, false
	}
	if budget != nil {
		budget.usedBytes += need
	}
	return surf, true
}

// mfSurfaceFromRGBA 按统一单表面限额与元文件总预算将RGBA图像转换为预乘RGBA8像素表面
// 入参: rgba 源RGBA图像指针, budget 元文件累计表面预算指针
// 返回: *gfxgo.Surface 转换后的像素表面, bool 是否转换成功
func mfSurfaceFromRGBA(rgba *image.RGBA, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	if rgba == nil {
		return nil, false
	}
	b := rgba.Bounds()
	need, ok := mfCanReserveSurface(b.Dx(), b.Dy(), budget)
	if !ok {
		return nil, false
	}
	surf, err := gfxgo.SurfaceFromRGBA(rgba, gfxgo.SRGB())
	if err != nil || surf == nil {
		return nil, false
	}
	if budget != nil {
		budget.usedBytes += need
	}
	return surf, true
}

// parseMetafileToSceneElements 统一识别EMF+双流、经典EMF与WMF并展开为高保真SceneElement切片
// 入参: data 图元原始字节流, targetW 目标绘制宽度, targetH 目标绘制高度, fonts 字体目录
// 返回: []SceneElement 展开后的场景元素切片, bool 是否识别并展开成功
func parseMetafileToSceneElements(data []byte, targetW, targetH float64, fonts *fontCatalog) ([]SceneElement, bool) {
	return parseMetafileToSceneElementsBudget(data, targetW, targetH, fonts, 0, &mfSurfaceBudget{})
}

// parseMetafileToSceneElementsBudget 按嵌套深度上限与共享表面预算统一识别并展开EMF+、经典EMF与WMF图元
// 入参: data 图元原始字节流, targetW 目标绘制宽度, targetH 目标绘制高度, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: []SceneElement 展开后的场景元素切片, bool 是否识别并展开成功
func parseMetafileToSceneElementsBudget(data []byte, targetW, targetH float64, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	if depth >= metafileMaxNestDepth {
		return nil, false
	}
	if len(data) >= 10 && data[0] == 0x1F && data[1] == 0x8B {
		raw, ok := decompressMetafileGzip(data)
		if !ok {
			return nil, false
		}
		data = raw
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	if budget == nil {
		budget = &mfSurfaceBudget{}
	}
	if len(data) >= 88 && binary.LittleEndian.Uint32(data[0:4]) == emrHeader && binary.LittleEndian.Uint32(data[40:44]) == emfSignature {
		return parseEMFOrEMFPlusToSceneBudget(data, targetW, targetH, fonts, depth, budget)
	}
	if len(data) >= 22 && binary.LittleEndian.Uint32(data[0:4]) == wmfAldusMagic {
		return parseWMFToSceneBudget(data, targetW, targetH, fonts, depth, budget)
	}
	if len(data) >= 18 {
		ft := binary.LittleEndian.Uint16(data[0:2])
		hs := binary.LittleEndian.Uint16(data[2:4])
		ver := binary.LittleEndian.Uint16(data[4:6])
		if (ft == 1 || ft == 2) && hs == 9 && (ver == 0x0300 || ver == 0x0100) {
			return parseWMFToSceneBudget(data, targetW, targetH, fonts, depth, budget)
		}
	}
	return nil, false
}

// parseEMFOrEMFPlusToSceneBudget 按嵌套深度限制与共享表面预算解析EMF与内嵌EMF+注释流
// 入参: data EMF文件原始字节流, targetW 目标绘制宽度, targetH 目标绘制高度, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: []SceneElement 归一化后的场景元素切片, bool 是否解析成功
func parseEMFOrEMFPlusToSceneBudget(data []byte, targetW, targetH float64, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	if depth >= metafileMaxNestDepth {
		return nil, false
	}
	if budget == nil {
		budget = &mfSurfaceBudget{}
	}
	bLeft := float64(int32(binary.LittleEndian.Uint32(data[8:12])))
	bTop := float64(int32(binary.LittleEndian.Uint32(data[12:16])))
	bRight := float64(int32(binary.LittleEndian.Uint32(data[16:20])))
	bBottom := float64(int32(binary.LittleEndian.Uint32(data[20:24])))
	fLeft := float64(int32(binary.LittleEndian.Uint32(data[24:28])))
	fTop := float64(int32(binary.LittleEndian.Uint32(data[28:32])))
	fRight := float64(int32(binary.LittleEndian.Uint32(data[32:36])))
	fBottom := float64(int32(binary.LittleEndian.Uint32(data[36:40])))
	devW := float64(int32(binary.LittleEndian.Uint32(data[72:76])))
	devH := float64(int32(binary.LittleEndian.Uint32(data[76:80])))
	mmW := float64(int32(binary.LittleEndian.Uint32(data[80:84])))
	mmH := float64(int32(binary.LittleEndian.Uint32(data[84:88])))
	refDPIX, refDPIY := 96.0, 96.0
	if devW > 0 && mmW > 0 {
		refDPIX = devW * 25.4 / mmW
	}
	if devH > 0 && mmH > 0 {
		refDPIY = devH * 25.4 / mmH
	}
	headerBounds := gfxgo.RectXYWH(bLeft, bTop, bRight-bLeft, bBottom-bTop)
	if headerBounds.Empty() && fRight > fLeft && fBottom > fTop {
		headerBounds = gfxgo.RectXYWH(
			fLeft*refDPIX/2540.0,
			fTop*refDPIY/2540.0,
			(fRight-fLeft)*refDPIX/2540.0,
			(fBottom-fTop)*refDPIY/2540.0,
		)
	}
	emfpStream := extractEMFPlusStream(data)
	if len(emfpStream) >= 12 {
		if elems, dpiX, dpiY, ok := parseEMFPlusStreamBudget(emfpStream, fonts, refDPIX, refDPIY, depth, budget); ok && len(elems) > 0 {
			emfpBounds := headerBounds
			if fRight > fLeft && fBottom > fTop && (emfpBounds.Empty() || dpiX != refDPIX || dpiY != refDPIY) {
				frameBounds := gfxgo.RectXYWH(
					fLeft*dpiX/2540.0,
					fTop*dpiY/2540.0,
					(fRight-fLeft)*dpiX/2540.0,
					(fBottom-fTop)*dpiY/2540.0,
				)
				if !frameBounds.Empty() {
					contentB := computeSceneElementsBounds(elems)
					if emfpBounds.Empty() || (!contentB.Empty() && !emfpBounds.Overlaps(contentB) && frameBounds.Overlaps(contentB)) {
						emfpBounds = frameBounds
					}
				}
			}
			return normalizeMetafileSceneElements(elems, emfpBounds, targetW, targetH), true
		}
	}
	return parseClassicEMFToSceneBudget(data, headerBounds, targetW, targetH, fonts, budget)
}

// extractEMFPlusStream 扫描EMF记录流并按顺序拼装全部EMR_COMMENT("EMF+")负载字节
// 入参: data EMF文件原始字节流
// 返回: []byte 拼装后的EMF+记录字节流
func extractEMFPlusStream(data []byte) []byte {
	var out []byte
	pos := 0
	dataLen := uint64(len(data))
	for uint64(pos)+8 <= dataLen {
		recType := binary.LittleEndian.Uint32(data[pos : pos+4])
		recSizeU := uint64(binary.LittleEndian.Uint32(data[pos+4 : pos+8]))
		if recSizeU < 8 || recSizeU > dataLen-uint64(pos) {
			break
		}
		if recType == emrEOF {
			break
		}
		if recType == emrComment && recSizeU >= 16 {
			dataSizeU := uint64(binary.LittleEndian.Uint32(data[pos+8 : pos+12]))
			sig := binary.LittleEndian.Uint32(data[pos+12 : pos+16])
			if sig == emfPlusCommentSig && dataSizeU > 4 && dataSizeU <= recSizeU-12 {
				out = append(out, data[pos+16:pos+12+int(dataSizeU)]...)
			}
		}
		pos += int(recSizeU)
	}
	return out
}

// emfpARGBToColor 将GDI+的32位ARGB整数转换为非预乘gfxgo.Color
// 入参: v 32位ARGB颜色整数
// 返回: gfxgo.Color 转换后的非预乘颜色
func emfpARGBToColor(v uint32) gfxgo.Color {
	a := float32((v>>24)&0xFF) / 255.0
	r := float32((v>>16)&0xFF) / 255.0
	g := float32((v>>8)&0xFF) / 255.0
	b := float32(v&0xFF) / 255.0
	return gfxgo.Color{R: r, G: g, B: b, A: a}
}

// readF32LEChecked 从字节切片读取小端IEEE-754单精度浮点数并校验其为有限实数
// 入参: b 至少4字节的小端数据切片
// 返回: float64 解码后的有限浮点数值, bool 是否长度充足且为有限实数
func readF32LEChecked(b []byte) (float64, bool) {
	if len(b) < 4 {
		return 0, false
	}
	v := float64(math.Float32frombits(binary.LittleEndian.Uint32(b[0:4])))
	if !isFiniteFloat(v) {
		return 0, false
	}
	return v, true
}

// readF32LE 从字节切片读取小端IEEE-754单精度浮点数（非有限值归零）
// 入参: b 至少4字节的小端数据切片
// 返回: float64 解码后的有限浮点数值
func readF32LE(b []byte) float64 {
	v, ok := readF32LEChecked(b)
	if !ok {
		return 0
	}
	return v
}

// decodeUTF16LE 将小端UTF-16字节序列解码为UTF-8字符串并去除尾随空字符
// 入参: b 小端UTF-16字节序列
// 返回: string 解码后的UTF-8字符串
func decodeUTF16LE(b []byte) string {
	n := len(b) / 2
	if n == 0 {
		return ""
	}
	u16 := make([]uint16, 0, n)
	for i := 0; i < n; i++ {
		v := binary.LittleEndian.Uint16(b[i*2 : i*2+2])
		if v == 0 {
			break
		}
		u16 = append(u16, v)
	}
	return string(utf16.Decode(u16))
}

// decodeUTF16LEExact 按精确字符数将小端UTF-16字节序列解码为UTF-8字符串
// 入参: b 小端UTF-16字节序列, count 待解码的UTF-16码元数量
// 返回: string 解码后的UTF-8字符串
func decodeUTF16LEExact(b []byte, count int) string {
	if count <= 0 || len(b) < 2 {
		return ""
	}
	if count > len(b)/2 {
		count = len(b) / 2
	}
	u16 := make([]uint16, 0, count)
	for i := 0; i < count; i++ {
		v := binary.LittleEndian.Uint16(b[i*2 : i*2+2])
		if v != 0 {
			u16 = append(u16, v)
		}
	}
	return string(utf16.Decode(u16))
}

// decodeANSIString 将单字节ANSI字符串转换为UTF-8文本
// 入参: b 单字节ANSI数据切片
// 返回: string 解码后的UTF-8字符串
func decodeANSIString(b []byte) string {
	var sb strings.Builder
	sb.Grow(len(b))
	for _, c := range b {
		if c == 0 {
			break
		}
		sb.WriteRune(rune(c))
	}
	return sb.String()
}

// parseEMFPlusStreamBudget 按嵌套深度与共享表面预算解码EMF+记录流
// 入参: stream EMF+记录流字节, fonts 字体目录, defaultDPIX 默认水平DPI, defaultDPIY 默认垂直DPI, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: []SceneElement 场景元素切片, float64 解析出的水平DPI, float64 解析出的垂直DPI, bool 是否生成有效图形内容
func parseEMFPlusStreamBudget(stream []byte, fonts *fontCatalog, defaultDPIX, defaultDPIY float64, depth int, budget *mfSurfaceBudget) ([]SceneElement, float64, float64, bool) {
	if defaultDPIX <= 0 {
		defaultDPIX = 96.0
	}
	if defaultDPIY <= 0 {
		defaultDPIY = 96.0
	}
	if budget == nil {
		budget = &mfSurfaceBudget{}
	}
	p := &emfpParser{
		fonts:     fonts,
		budget:    budget,
		nestDepth: depth,
		dpiX:      defaultDPIX,
		dpiY:      defaultDPIY,
		pageUnit:  emfpUnitDisplay,
		pageScale: 1.0,
		world:     gfxgo.Identity(),
		container: gfxgo.Identity(),
	}
	pos := 0
	streamLen := uint64(len(stream))
	for uint64(pos)+12 <= streamLen {
		recType := binary.LittleEndian.Uint16(stream[pos : pos+2])
		flags := binary.LittleEndian.Uint16(stream[pos+2 : pos+4])
		recSizeU := uint64(binary.LittleEndian.Uint32(stream[pos+4 : pos+8]))
		dataSizeU := uint64(binary.LittleEndian.Uint32(stream[pos+8 : pos+12]))
		if recSizeU < 12 || recSizeU > streamLen-uint64(pos) {
			break
		}
		availData := recSizeU - 12
		if dataSizeU > availData {
			dataSizeU = availData
		}
		recData := stream[pos+12 : pos+12+int(dataSizeU)]
		pos += int(recSizeU)
		if recType == emfpRecEndOfFile {
			break
		}
		p.execRecord(recType, flags, recData)
	}
	p.popClipsTo(0)
	if !p.hasContent || len(p.elems) == 0 {
		return nil, p.dpiX, p.dpiY, false
	}
	return p.elems, p.dpiX, p.dpiY, true
}

// emfpUnitScaleFactor 按EMF+单位枚举与逻辑DPI返回到设备像素的缩放系数
// 入参: unit EMF+长度单位枚举, dpi 逻辑分辨率DPI
// 返回: float64 换算为设备像素的缩放系数
func emfpUnitScaleFactor(unit uint32, dpi float64) float64 {
	if dpi <= 0 {
		dpi = 96.0
	}
	switch unit {
	case emfpUnitPoint:
		return dpi / 72.0
	case emfpUnitInch:
		return dpi
	case emfpUnitDocument:
		return dpi / 300.0
	case emfpUnitMillimeter:
		return dpi / 25.4
	default:
		return 1.0
	}
}

// mfRangeInBounds 使用uint64无符号算术校验[off,off+size)是否完整落在长度为total的缓冲区内
// 入参: total 缓冲区总字节长度, off 起始字节偏移, size 区间字节长度
// 返回: bool 区间合法且不溢出越界
func mfRangeInBounds(total int, off, size uint64) bool {
	if total < 0 || off > uint64(total) {
		return false
	}
	return size <= uint64(total)-off
}

// mfArrayRangeInBounds 使用uint64无符号算术校验偏移off起count个elemSize字节元素是否落在长度为total的缓冲区内
// 入参: total 缓冲区总字节长度, off 起始字节偏移, count 元素个数, elemSize 单个元素字节长度
// 返回: bool 数组区间合法且不溢出越界
func mfArrayRangeInBounds(total int, off, count, elemSize uint64) bool {
	if total < 0 || off > uint64(total) || elemSize == 0 {
		return false
	}
	return count <= (uint64(total)-off)/elemSize
}

// mfSliceBounds 安全校验[off,off+size)并返回可安全切片的int起止索引
// 入参: total 缓冲区总字节长度, off 起始字节偏移, size 区间字节长度
// 返回: int 起始索引, int 结束索引, bool 区间是否合法
func mfSliceBounds(total int, off, size uint64) (int, int, bool) {
	if !mfRangeInBounds(total, off, size) {
		return 0, 0, false
	}
	return int(off), int(off + size), true
}

// mfSubSliceU32 按uint32偏移与长度安全切取非空记录子切片并防止32位整数溢出
// 入参: rec 原始记录字节, offRaw 无符号起始偏移, cbRaw 无符号字节长度
// 返回: []byte 切取的子切片, bool 偏移与长度是否均大于零且完整落在记录范围内
func mfSubSliceU32(rec []byte, offRaw, cbRaw uint32) ([]byte, bool) {
	if offRaw == 0 || cbRaw == 0 {
		return nil, false
	}
	start, end, ok := mfSliceBounds(len(rec), uint64(offRaw), uint64(cbRaw))
	if !ok {
		return nil, false
	}
	return rec[start:end], true
}

// mfClampCountU32 将记录声明的uint32元素计数按可用物理载荷上限安全钳制为非负int
// 入参: raw 记录内声明的无符号元素数量, availBytes 可用载荷字节数, elemSize 单个元素最小物理字节数
// 返回: int 钳制后的安全元素数量
func mfClampCountU32(raw uint32, availBytes, elemSize int) int {
	if raw == 0 || availBytes <= 0 || elemSize <= 0 {
		return 0
	}
	maxCount := uint64(availBytes / elemSize)
	if uint64(raw) < maxCount {
		return int(raw)
	}
	return int(maxCount)
}

// emfpReadRects 从EMF+数据负载读取Rect16或RectF矩形数组
// 入参: b 记录负载字节切片, count 待读取的矩形数量, is16 是否采用16位有符号整数格式
// 返回: []gfxgo.Rect 读取并规范化后的矩形切片
func emfpReadRects(b []byte, count int, is16 bool) []gfxgo.Rect {
	elemSize := 16
	if is16 {
		elemSize = 8
	}
	maxCount := len(b) / elemSize
	if count <= 0 || maxCount <= 0 {
		return nil
	}
	if count > maxCount {
		count = maxCount
	}
	out := make([]gfxgo.Rect, 0, count)
	if is16 {
		for i := 0; i < count; i++ {
			off := i * 8
			x := float64(int16(binary.LittleEndian.Uint16(b[off : off+2])))
			y := float64(int16(binary.LittleEndian.Uint16(b[off+2 : off+4])))
			w := float64(int16(binary.LittleEndian.Uint16(b[off+4 : off+6])))
			h := float64(int16(binary.LittleEndian.Uint16(b[off+6 : off+8])))
			out = append(out, normalizeRectBounds(x, y, x+w, y+h))
		}
		return out
	}
	for i := 0; i < count; i++ {
		off := i * 16
		x, okX := readF32LEChecked(b[off : off+4])
		y, okY := readF32LEChecked(b[off+4 : off+8])
		w, okW := readF32LEChecked(b[off+8 : off+12])
		h, okH := readF32LEChecked(b[off+12 : off+16])
		if !okX || !okY || !okW || !okH || !isFiniteFloat(x+w) || !isFiniteFloat(y+h) {
			continue
		}
		out = append(out, normalizeRectBounds(x, y, x+w, y+h))
	}
	return out
}

// emfpReadSingleRect 从EMF+数据负载读取单个Rect16或RectF矩形
// 入参: b 记录负载字节切片, is16 是否采用16位有符号整数格式
// 返回: gfxgo.Rect 读取的矩形, bool 是否读取成功
func emfpReadSingleRect(b []byte, is16 bool) (gfxgo.Rect, bool) {
	rs := emfpReadRects(b, 1, is16)
	if len(rs) == 0 {
		return gfxgo.Rect{}, false
	}
	return rs[0], true
}

// emfpReadPointRInt 读取EMF+压缩相对坐标单个7位或15位有符号整数
// 入参: b 记录负载字节切片, off 起始读取偏移
// 返回: int 解码后的有符号整数值, int 下一读取偏移, bool 是否读取成功
func emfpReadPointRInt(b []byte, off int) (int, int, bool) {
	if off >= len(b) {
		return 0, off, false
	}
	first := b[off]
	if first&0x80 == 0 {
		v := int(first)
		if v&0x40 != 0 {
			v -= 0x80
		}
		return v, off + 1, true
	}
	if off+1 >= len(b) {
		return 0, off, false
	}
	raw := (int(first&0x7F) << 8) | int(b[off+1])
	if raw&0x4000 != 0 {
		raw -= 0x8000
	}
	return raw, off + 2, true
}

// emfpReadPoints 从EMF+数据负载读取PointF、Point16或PointR点列并返回已消耗字节偏移
// 入参: b 记录负载字节切片, count 待读取的顶点数量, is16 是否为16位整数格式, isRel 是否为压缩相对坐标格式
// 返回: []gfxgo.Point 读取的顶点坐标切片, int 已消耗的字节长度
func emfpReadPoints(b []byte, count int, is16, isRel bool) ([]gfxgo.Point, int) {
	elemSize := 8
	if isRel {
		elemSize = 2
	} else if is16 {
		elemSize = 4
	}
	maxCount := len(b) / elemSize
	if count <= 0 || maxCount <= 0 {
		return nil, 0
	}
	if count > maxCount {
		count = maxCount
	}
	pts := make([]gfxgo.Point, 0, count)
	if isRel {
		off := 0
		curX, curY := 0, 0
		for i := 0; i < count; i++ {
			dx, nOff, ok1 := emfpReadPointRInt(b, off)
			if !ok1 {
				break
			}
			dy, nOff2, ok2 := emfpReadPointRInt(b, nOff)
			if !ok2 {
				break
			}
			curX += dx
			curY += dy
			pts = append(pts, gfxgo.Pt(float64(curX), float64(curY)))
			off = nOff2
		}
		return pts, off
	}
	if is16 {
		off := 0
		for i := 0; i < count && off+4 <= len(b); i++ {
			x := float64(int16(binary.LittleEndian.Uint16(b[off : off+2])))
			y := float64(int16(binary.LittleEndian.Uint16(b[off+2 : off+4])))
			pts = append(pts, gfxgo.Pt(x, y))
			off += 4
		}
		return pts, off
	}
	off := 0
	for i := 0; i < count && off+8 <= len(b); i++ {
		x, okX := readF32LEChecked(b[off : off+4])
		y, okY := readF32LEChecked(b[off+4 : off+8])
		if !okX || !okY {
			return nil, off
		}
		pts = append(pts, gfxgo.Pt(x, y))
		off += 8
	}
	return pts, off
}

// emfpParsePathObject 解码EmfPlusPath对象（支持PointF/Point16/PointR与RLE类型压缩）
// 入参: b EmfPlusPath对象原始字节
// 返回: emfpPath 解码后的路径对象, bool 是否解码成功
func emfpParsePathObject(b []byte) (emfpPath, bool) {
	if len(b) < 12 {
		return emfpPath{}, false
	}
	countU := uint64(binary.LittleEndian.Uint32(b[4:8]))
	flags := binary.LittleEndian.Uint32(b[8:12])
	if countU == 0 || countU > 1<<20 {
		return emfpPath{}, false
	}
	count := int(countU)
	isRel := (flags & 0x0800) != 0
	isRLE := (flags & 0x1000) != 0
	is16 := (flags & 0x4000) != 0
	pts, consumed := emfpReadPoints(b[12:], count, is16, isRel)
	if len(pts) != count {
		return emfpPath{}, false
	}
	typeOff := 12 + consumed
	var types []byte
	if isRLE {
		types = make([]byte, 0, count)
		for typeOff+1 < len(b) && len(types) < count {
			hdr := b[typeOff]
			val := b[typeOff+1]
			typeOff += 2
			if hdr&0x40 != 0 {
				return emfpPath{}, false
			}
			runLen := int(hdr & 0x3F)
			if runLen == 0 {
				return emfpPath{}, false
			}
			if hdr&0x80 != 0 && (val&0x0F) == 0 {
				val = (val & 0xF0) | 3
			}
			for k := 0; k < runLen && len(types) < count; k++ {
				types = append(types, val)
			}
		}
	} else if mfRangeInBounds(len(b), uint64(typeOff), uint64(count)) {
		types = b[typeOff : typeOff+count]
	}
	if len(types) != count {
		return emfpPath{}, false
	}
	var pb gfxgo.PathBuilder
	i := 0
	for i < count {
		t := types[i]
		kind := t & 0x0F
		switch kind {
		case 0:
			pb.MoveTo(pts[i])
			if t&0x80 != 0 {
				pb.Close()
			}
			i++
		case 1:
			pb.LineTo(pts[i])
			if t&0x80 != 0 {
				pb.Close()
			}
			i++
		case 3:
			if i+2 < count {
				pb.CubicTo(pts[i], pts[i+1], pts[i+2])
				if types[i+2]&0x80 != 0 {
					pb.Close()
				}
				i += 3
			} else {
				pb.LineTo(pts[i])
				i++
			}
		default:
			pb.LineTo(pts[i])
			if t&0x80 != 0 {
				pb.Close()
			}
			i++
		}
	}
	rule := gfxgo.FillEvenOdd
	if flags&0x2000 != 0 {
		rule = gfxgo.FillNonZero
	}
	return emfpPath{Path: pb.Build(), FillRule: rule}, true
}

// emfpParseBrushObjectBudget 按表面预算解码EmfPlusBrush对象
// 入参: b EmfPlusBrush对象原始字节, budget 共享表面预算指针
// 返回: emfpBrush 解码后的画刷对象, int 已消耗的字节长度, bool 是否解码成功
func emfpParseBrushObjectBudget(b []byte, budget *mfSurfaceBudget) (emfpBrush, int, bool) {
	if len(b) < 8 {
		return emfpBrush{}, 0, false
	}
	kind := binary.LittleEndian.Uint32(b[4:8])
	br := emfpBrush{Kind: kind, Matrix: gfxgo.Identity()}
	switch kind {
	case emfpBrushSolid:
		if len(b) < 12 {
			return emfpBrush{}, 0, false
		}
		br.Color = emfpARGBToColor(binary.LittleEndian.Uint32(b[8:12]))
		return br, 12, true
	case emfpBrushHatch:
		if len(b) < 20 {
			return emfpBrush{}, 0, false
		}
		br.HatchStyle = binary.LittleEndian.Uint32(b[8:12])
		br.Color = emfpARGBToColor(binary.LittleEndian.Uint32(b[12:16]))
		br.BackColor = emfpARGBToColor(binary.LittleEndian.Uint32(b[16:20]))
		return br, 20, true
	case emfpBrushTexture:
		if len(b) < 16 {
			return emfpBrush{}, 0, false
		}
		bFlags := binary.LittleEndian.Uint32(b[8:12])
		br.WrapMode = binary.LittleEndian.Uint32(b[12:16])
		off := 16
		if bFlags&0x02 != 0 && off+24 <= len(b) {
			if m, ok := readEMFXFormChecked(b[off : off+24]); ok {
				br.Matrix = m
				br.HasMatrix = true
			}
			off += 24
		}
		if off < len(b) {
			if imgObj, ok := emfpParseImageObjectBudget(b[off:], budget); ok {
				br.Image = &imgObj
			}
		}
		return br, len(b), true
	case emfpBrushLinearGrad:
		if len(b) < 48 {
			return emfpBrush{}, 0, false
		}
		bFlags := binary.LittleEndian.Uint32(b[8:12])
		br.WrapMode = binary.LittleEndian.Uint32(b[12:16])
		x, okX := readF32LEChecked(b[16:20])
		y, okY := readF32LEChecked(b[20:24])
		w, okW := readF32LEChecked(b[24:28])
		h, okH := readF32LEChecked(b[28:32])
		if !okX || !okY || !okW || !okH || !isFiniteFloat(x+w) || !isFiniteFloat(y+h) {
			return emfpBrush{}, 0, false
		}
		br.Rect = normalizeRectBounds(x, y, x+w, y+h)
		br.StartColor = emfpARGBToColor(binary.LittleEndian.Uint32(b[32:36]))
		br.EndColor = emfpARGBToColor(binary.LittleEndian.Uint32(b[36:40]))
		off := 48
		if bFlags&0x02 != 0 && off+24 <= len(b) {
			if m, ok := readEMFXFormChecked(b[off : off+24]); ok {
				br.Matrix = m
				br.HasMatrix = true
			}
			off += 24
		}
		if bFlags&0x04 != 0 && off+4 <= len(b) {
			cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
			off += 4
			if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 8) {
				cnt := int(cntU)
				stops := make([]SceneGradientStop, cnt)
				for i := 0; i < cnt; i++ {
					stops[i].Offset = clamp01(readF32LE(b[off+i*4 : off+i*4+4]))
				}
				cOff := off + cnt*4
				for i := 0; i < cnt; i++ {
					stops[i].Color = emfpARGBToColor(binary.LittleEndian.Uint32(b[cOff+i*4 : cOff+i*4+4]))
				}
				sort.SliceStable(stops, func(i, j int) bool { return stops[i].Offset < stops[j].Offset })
				br.Stops = stops
				off += cnt * 8
			}
		} else if bFlags&0x08 != 0 && off+4 <= len(b) {
			cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
			off += 4
			if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 8) {
				cnt := int(cntU)
				stops := make([]SceneGradientStop, cnt)
				for i := 0; i < cnt; i++ {
					pos := clamp01(readF32LE(b[off+i*4 : off+i*4+4]))
					fac := clamp01(readF32LE(b[off+cnt*4+i*4 : off+cnt*4+i*4+4]))
					stops[i] = SceneGradientStop{Offset: pos, Color: lerpColor(br.StartColor, br.EndColor, fac)}
				}
				sort.SliceStable(stops, func(i, j int) bool { return stops[i].Offset < stops[j].Offset })
				br.Stops = stops
				off += cnt * 8
			}
		}
		if len(br.Stops) == 0 {
			br.Stops = []SceneGradientStop{
				{Offset: 0, Color: br.StartColor},
				{Offset: 1, Color: br.EndColor},
			}
		}
		return br, off, true
	case emfpBrushPathGrad:
		if len(b) < 32 {
			return emfpBrush{}, 0, false
		}
		bFlags := binary.LittleEndian.Uint32(b[8:12])
		br.WrapMode = binary.LittleEndian.Uint32(b[12:16])
		br.CenterColor = emfpARGBToColor(binary.LittleEndian.Uint32(b[16:20]))
		cx, okCX := readF32LEChecked(b[20:24])
		cy, okCY := readF32LEChecked(b[24:28])
		if !okCX || !okCY {
			return emfpBrush{}, 0, false
		}
		br.CenterPoint = gfxgo.Pt(cx, cy)
		surCountU := uint64(binary.LittleEndian.Uint32(b[28:32]))
		off := 32
		if surCountU > 0 && mfArrayRangeInBounds(len(b), uint64(off), surCountU, 4) {
			surCount := int(surCountU)
			br.SurroundColors = make([]gfxgo.Color, surCount)
			for i := 0; i < surCount; i++ {
				br.SurroundColors[i] = emfpARGBToColor(binary.LittleEndian.Uint32(b[off : off+4]))
				off += 4
			}
		}
		if bFlags&0x01 != 0 {
			if off+4 <= len(b) {
				pSizeU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
				off += 4
				if pSizeU > 0 && mfRangeInBounds(len(b), uint64(off), pSizeU) {
					pSize := int(pSizeU)
					if po, ok := emfpParsePathObject(b[off : off+pSize]); ok {
						br.Boundary = po.Path
						br.BoundaryPts = extractPathOuterPolygon(po.Path)
					}
					off += pSize
				}
			}
		} else if off+4 <= len(b) {
			ptCountU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
			off += 4
			if ptCountU > 0 && mfArrayRangeInBounds(len(b), uint64(off), ptCountU, 8) {
				ptCount := int(ptCountU)
				pts, used := emfpReadPoints(b[off:], ptCount, false, false)
				var pb gfxgo.PathBuilder
				appendPolygonToBuilder(&pb, pts, true)
				br.Boundary = pb.Build()
				br.BoundaryPts = pts
				off += used
			}
		}
		if bFlags&0x02 != 0 && off+24 <= len(b) {
			if m, ok := readEMFXFormChecked(b[off : off+24]); ok {
				br.Matrix = m
				br.HasMatrix = true
			}
			off += 24
		}
		if bFlags&0x04 != 0 && off+4 <= len(b) {
			cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
			off += 4
			if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 8) {
				cnt := int(cntU)
				stops := make([]SceneGradientStop, cnt)
				for i := 0; i < cnt; i++ {
					stops[i].Offset = clamp01(1.0 - readF32LE(b[off+i*4:off+i*4+4]))
				}
				cOff := off + cnt*4
				for i := 0; i < cnt; i++ {
					stops[i].Color = emfpARGBToColor(binary.LittleEndian.Uint32(b[cOff+i*4 : cOff+i*4+4]))
				}
				sort.SliceStable(stops, func(i, j int) bool { return stops[i].Offset < stops[j].Offset })
				br.Stops = stops
				br.HasPresetColors = true
				off += cnt * 8
			}
		} else if bFlags&0x08 != 0 && off+4 <= len(b) {
			cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
			off += 4
			if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 8) {
				cnt := int(cntU)
				br.BlendPositions = make([]float64, cnt)
				br.BlendFactors = make([]float64, cnt)
				for i := 0; i < cnt; i++ {
					br.BlendPositions[i] = clamp01(readF32LE(b[off+i*4 : off+i*4+4]))
					br.BlendFactors[i] = clamp01(readF32LE(b[off+cnt*4+i*4 : off+cnt*4+i*4+4]))
				}
				off += cnt * 8
			}
		}
		if bFlags&0x40 != 0 {
			if off+12 <= len(b) {
				fc := binary.LittleEndian.Uint32(b[off : off+4])
				if fc == 2 {
					br.FocusScaleX = clamp01(readF32LE(b[off+4 : off+8]))
					br.FocusScaleY = clamp01(readF32LE(b[off+8 : off+12]))
					br.HasFocusScales = true
					off += 12
				} else {
					br.FocusScaleX = clamp01(readF32LE(b[off : off+4]))
					br.FocusScaleY = clamp01(readF32LE(b[off+4 : off+8]))
					br.HasFocusScales = true
					off += 8
				}
			} else if off+8 <= len(b) {
				br.FocusScaleX = clamp01(readF32LE(b[off : off+4]))
				br.FocusScaleY = clamp01(readF32LE(b[off+4 : off+8]))
				br.HasFocusScales = true
				off += 8
			}
		}
		if len(br.Stops) == 0 {
			edge := gfxgo.Transparent
			if len(br.SurroundColors) > 0 {
				edge = br.SurroundColors[0]
			}
			br.Stops = []SceneGradientStop{
				{Offset: 0, Color: br.CenterColor},
				{Offset: 1, Color: edge},
			}
		}
		return br, off, true
	}
	return emfpBrush{}, 0, false
}

// emfpParsePenObjectBudget 按元文件表面预算解码EmfPlusPen对象及其内嵌纹理画刷
// 入参: b EmfPlusPen对象原始字节, budget 元文件共享表面内存预算指针
// 返回: emfpPen 解码后的画笔对象, bool 是否解码成功
func emfpParsePenObjectBudget(b []byte, budget *mfSurfaceBudget) (emfpPen, bool) {
	if len(b) < 20 {
		return emfpPen{}, false
	}
	pFlags := binary.LittleEndian.Uint32(b[8:12])
	rawW, okW := readF32LEChecked(b[16:20])
	if !okW {
		return emfpPen{}, false
	}
	pen := emfpPen{
		Unit:       binary.LittleEndian.Uint32(b[12:16]),
		Width:      rawW,
		Cosmetic:   rawW <= 0,
		Cap:        gfxgo.CapButt,
		Join:       gfxgo.JoinMiter,
		MiterLimit: 10.0,
	}
	if pen.Width <= 0 {
		pen.Width = 1.0
	}
	off := 20
	if pFlags&0x0001 != 0 && off+24 <= len(b) {
		if m, ok := readEMFXFormChecked(b[off : off+24]); ok {
			pen.Transform = m
			pen.HasMat = true
		}
		off += 24
	}
	if pFlags&0x0002 != 0 && off+4 <= len(b) {
		pen.StartCap = binary.LittleEndian.Uint32(b[off : off+4])
		pen.Cap = emfpLineCapFromGDIPlus(pen.StartCap)
		off += 4
	}
	if pFlags&0x0004 != 0 && off+4 <= len(b) {
		pen.EndCap = binary.LittleEndian.Uint32(b[off : off+4])
		if pFlags&0x0002 == 0 {
			pen.Cap = emfpLineCapFromGDIPlus(pen.EndCap)
		}
		off += 4
	}
	if pFlags&0x0008 != 0 && off+4 <= len(b) {
		switch binary.LittleEndian.Uint32(b[off : off+4]) {
		case 1:
			pen.Join = gfxgo.JoinBevel
		case 2:
			pen.Join = gfxgo.JoinRound
		default:
			pen.Join = gfxgo.JoinMiter
		}
		off += 4
	}
	if pFlags&0x0010 != 0 && off+4 <= len(b) {
		if ml, ok := readF32LEChecked(b[off : off+4]); ok && ml > 0 {
			pen.MiterLimit = ml
		}
		off += 4
	}
	var lineStyle uint32
	if pFlags&0x0020 != 0 && off+4 <= len(b) {
		lineStyle = binary.LittleEndian.Uint32(b[off : off+4])
		off += 4
	}
	if pFlags&0x0040 != 0 && off+4 <= len(b) {
		off += 4
	}
	if pFlags&0x0080 != 0 && off+4 <= len(b) {
		if dOff, ok := readF32LEChecked(b[off : off+4]); ok {
			if scaled := dOff * pen.Width; isFiniteFloat(scaled) {
				pen.DashOffset = scaled
			}
		}
		off += 4
	}
	if pFlags&0x0100 != 0 && off+4 <= len(b) {
		cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 4) {
			cnt := int(cntU)
			pen.Dashes = make([]float64, cnt)
			for i := 0; i < cnt; i++ {
				if d, ok := readF32LEChecked(b[off+i*4 : off+i*4+4]); ok {
					if scaled := d * pen.Width; isFiniteFloat(scaled) && scaled > 0.25 {
						pen.Dashes[i] = scaled
						continue
					}
				}
				pen.Dashes[i] = 0.25
			}
			off += cnt * 4
		}
	}
	if pFlags&0x0200 != 0 && off+4 <= len(b) {
		if binary.LittleEndian.Uint32(b[off:off+4]) == 1 {
			pen.Align = "in"
		}
		off += 4
	}
	if pFlags&0x0400 != 0 && off+4 <= len(b) {
		cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 4) {
			cnt := int(cntU)
			arr := make([]float64, cnt)
			for i := 0; i < cnt; i++ {
				arr[i] = clamp01(readF32LE(b[off+i*4 : off+i*4+4]))
			}
			pen.CompoundArray = arr
			if cnt == 4 {
				pen.Compound = "dbl"
			} else if cnt >= 6 {
				pen.Compound = "tri"
			}
			off += cnt * 4
		}
	}
	if pFlags&0x0800 != 0 && off+4 <= len(b) {
		szU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if szU > 0 && mfRangeInBounds(len(b), uint64(off), szU) {
			sz := int(szU)
			if cc, ok := emfpParseCustomLineCap(b[off : off+sz]); ok {
				pen.CustomStartCap = cc
			}
			off += sz
		}
	}
	if pFlags&0x1000 != 0 && off+4 <= len(b) {
		szU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if szU > 0 && mfRangeInBounds(len(b), uint64(off), szU) {
			sz := int(szU)
			if cc, ok := emfpParseCustomLineCap(b[off : off+sz]); ok {
				pen.CustomEndCap = cc
			}
			off += sz
		}
	}
	if len(pen.Dashes) == 0 && lineStyle >= 1 && lineStyle <= 4 {
		pen.Dashes = gdiPenDashes(lineStyle, pen.Width)
	}
	if off < len(b) {
		if br, _, ok := emfpParseBrushObjectBudget(b[off:], budget); ok {
			pen.Brush = br
		} else {
			pen.Brush = emfpBrush{Kind: emfpBrushSolid, Color: gfxgo.Black}
		}
	} else {
		pen.Brush = emfpBrush{Kind: emfpBrushSolid, Color: gfxgo.Black}
	}
	return pen, true
}

// emfpParseCustomLineCap 解析EmfPlusCustomLineCapData（支持AdjustableArrow可调箭头与自定义路径端帽）
// 入参: b 自定义端帽原始字节
// 返回: *emfpCustomCap 解码后的自定义端帽指针, bool 是否解码成功
func emfpParseCustomLineCap(b []byte) (*emfpCustomCap, bool) {
	if len(b) < 12 {
		return nil, false
	}
	capType := binary.LittleEndian.Uint32(b[4:8])
	if capType == 1 {
		if len(b) < 24 {
			return nil, false
		}
		w, okW := readF32LEChecked(b[8:12])
		h, okH := readF32LEChecked(b[12:16])
		midInset, okM := readF32LEChecked(b[16:20])
		if !okW || !okH || !okM {
			return nil, false
		}
		filled := binary.LittleEndian.Uint32(b[20:24]) != 0
		wScale := 1.0
		if len(b) >= 44 {
			if ws, okWS := readF32LEChecked(b[40:44]); okWS && ws > 0 {
				wScale = ws
			}
		}
		if w <= 0 {
			w = 3.0
		}
		if h <= 0 {
			h = 3.0
		}
		return &emfpCustomCap{
			IsArrow:     true,
			Width:       w,
			Height:      h,
			MiddleInset: midInset,
			Filled:      filled,
			WidthScale:  wScale,
		}, true
	}
	if len(b) < 56 {
		return nil, false
	}
	cFlags := binary.LittleEndian.Uint32(b[8:12])
	baseInset, okB := readF32LEChecked(b[16:20])
	wScale, okWS := readF32LEChecked(b[36:40])
	if !okB || !okWS {
		return nil, false
	}
	if wScale <= 0 {
		wScale = 1.0
	}
	cc := &emfpCustomCap{
		WidthScale: wScale,
		BaseInset:  baseInset,
	}
	off := 56
	if cFlags&0x0001 != 0 && off+4 <= len(b) {
		szU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if szU > 0 && mfRangeInBounds(len(b), uint64(off), szU) {
			sz := int(szU)
			if po, ok := emfpParsePathObject(b[off : off+sz]); ok {
				cc.FillPath = po.Path
				cc.Filled = true
			}
			off += sz
		}
	}
	if cFlags&0x0002 != 0 && off+4 <= len(b) {
		szU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if szU > 0 && mfRangeInBounds(len(b), uint64(off), szU) {
			sz := int(szU)
			if po, ok := emfpParsePathObject(b[off : off+sz]); ok {
				cc.LinePath = po.Path
			}
			off += sz
		}
	}
	if cc.FillPath.Empty() && cc.LinePath.Empty() {
		return nil, false
	}
	return cc, true
}

// emfpLineCapFromGDIPlus 将GDI+线帽常量映射为gfxgo.LineCap
// 入参: v GDI+线帽枚举值
// 返回: gfxgo.LineCap 对应的线帽类型
func emfpLineCapFromGDIPlus(v uint32) gfxgo.LineCap {
	switch v & 0xFF {
	case 1:
		return gfxgo.CapSquare
	case 2:
		return gfxgo.CapRound
	default:
		return gfxgo.CapButt
	}
}

// emfpParseRegionObject 递归解码EmfPlusRegion对象树为合并或布尔组合后的矢量路径
// 入参: b EmfPlusRegion对象原始字节
// 返回: emfpRegion 解码后的区域对象, bool 是否解码成功
func emfpParseRegionObject(b []byte) (emfpRegion, bool) {
	if len(b) < 8 {
		return emfpRegion{}, false
	}
	reg, _, ok := emfpParseRegionNode(b, 8)
	return reg, ok
}

// emfpNormalizeRegion 规范化EMF+区域对象的空集、无限集与补集一致状态
// 入参: r 原始区域对象
// 返回: emfpRegion 规范化后的区域对象
func emfpNormalizeRegion(r emfpRegion) emfpRegion {
	if r.IsInfinite {
		return emfpRegion{IsInfinite: true, IsComplement: true}
	}
	if r.IsEmpty {
		return emfpRegion{IsEmpty: true}
	}
	if r.IsComplement {
		if r.Path.Empty() {
			return emfpRegion{IsInfinite: true, IsComplement: true}
		}
		return emfpRegion{Path: r.Path, IsComplement: true}
	}
	if r.Path.Empty() {
		return emfpRegion{IsEmpty: true}
	}
	return emfpRegion{Path: r.Path}
}

// emfpInvertRegion 对EMF+区域对象执行全平面求补运算
// 入参: r 原始区域对象
// 返回: emfpRegion 求补后的区域对象
func emfpInvertRegion(r emfpRegion) emfpRegion {
	n := emfpNormalizeRegion(r)
	if n.IsInfinite {
		return emfpRegion{IsEmpty: true}
	}
	if n.IsEmpty {
		return emfpRegion{IsInfinite: true, IsComplement: true}
	}
	return emfpNormalizeRegion(emfpRegion{Path: n.Path, IsComplement: !n.IsComplement})
}

// emfpPathBoolOp 对两条有限矢量路径执行布尔运算并处理空路径快捷情况
// 入参: a 左操作数路径, b 右操作数路径, op 布尔运算类型
// 返回: gfxgo.Path 组合结果路径
func emfpPathBoolOp(a, b gfxgo.Path, op gfxgo.BoolOp) gfxgo.Path {
	switch op {
	case gfxgo.BoolIntersect:
		if a.Empty() || b.Empty() {
			return gfxgo.Path{}
		}
	case gfxgo.BoolUnion, gfxgo.BoolXor:
		if a.Empty() {
			return b
		}
		if b.Empty() {
			return a
		}
	case gfxgo.BoolSubtract:
		if a.Empty() {
			return gfxgo.Path{}
		}
		if b.Empty() {
			return a
		}
	}
	if comb, err := gfxgo.Combine(a, b, op, 0.25); err == nil {
		return comb
	}
	var pb gfxgo.PathBuilder
	pb.AddPath(a, gfxgo.Identity())
	if op == gfxgo.BoolUnion || op == gfxgo.BoolXor {
		pb.AddPath(b, gfxgo.Identity())
	}
	return pb.Build()
}

// emfpCombineRegions 按EMF+ RegionNode与CombineMode统一语义对两个区域执行封闭布尔组合（0=Replace,1=Intersect,2=Union,3=Xor,4=Exclude,5=Complement）
// 入参: left 原区域或左子节点, right 新区域或右子节点, mode 组合模式枚举
// 返回: emfpRegion 组合并规范化后的区域对象
func emfpCombineRegions(left, right emfpRegion, mode uint8) emfpRegion {
	l := emfpNormalizeRegion(left)
	r := emfpNormalizeRegion(right)
	switch mode {
	case 0:
		return r
	case 4:
		return emfpCombineRegions(l, emfpInvertRegion(r), 1)
	case 5:
		return emfpCombineRegions(r, emfpInvertRegion(l), 1)
	case 1:
		switch {
		case !l.IsComplement && !r.IsComplement:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolIntersect)})
		case l.IsComplement && !r.IsComplement:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(r.Path, l.Path, gfxgo.BoolSubtract)})
		case !l.IsComplement && r.IsComplement:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolSubtract)})
		default:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolUnion), IsComplement: true})
		}
	case 2:
		switch {
		case !l.IsComplement && !r.IsComplement:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolUnion)})
		case l.IsComplement && !r.IsComplement:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolSubtract), IsComplement: true})
		case !l.IsComplement && r.IsComplement:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(r.Path, l.Path, gfxgo.BoolSubtract), IsComplement: true})
		default:
			return emfpNormalizeRegion(emfpRegion{Path: emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolIntersect), IsComplement: true})
		}
	case 3:
		return emfpNormalizeRegion(emfpRegion{
			Path:         emfpPathBoolOp(l.Path, r.Path, gfxgo.BoolXor),
			IsComplement: l.IsComplement != r.IsComplement,
		})
	default:
		return l
	}
}

// emfpComplementClipPath 将补集区域挖空路径转换为带外框的大包围盒减法矢量路径
// 入参: hole 被排除的有限区域路径
// 返回: gfxgo.Path 外框减去被排除区域后的有效矢量路径
func emfpComplementClipPath(hole gfxgo.Path) gfxgo.Path {
	if hole.Empty() {
		return gfxgo.Path{}
	}
	b := hole.Bounds()
	span := math.Max(math.Abs(b.Min.X), math.Abs(b.Max.X)) + math.Max(math.Abs(b.Min.Y), math.Abs(b.Max.Y))
	pad := math.Max(1e6, span+1e5)
	var outerPB gfxgo.PathBuilder
	outerPB.AddRect(gfxgo.Rect{Min: gfxgo.Pt(-pad, -pad), Max: gfxgo.Pt(pad, pad)})
	return emfpPathBoolOp(outerPB.Build(), hole, gfxgo.BoolSubtract)
}

// emfpParseRegionNode 解码单个EmfPlusRegionNode及其左右子节点
// 入参: b 区域对象字节切片, off 当前节点起始偏移
// 返回: emfpRegion 解码后的区域节点, int 节点结束后的字节偏移, bool 是否解码成功
func emfpParseRegionNode(b []byte, off int) (emfpRegion, int, bool) {
	return emfpParseRegionNodeDepth(b, off, 0)
}

// emfpParseRegionNodeDepth 按递归深度上限解码单个EmfPlusRegionNode及其左右子节点
// 入参: b 区域对象字节切片, off 当前节点起始偏移, depth 当前递归深度
// 返回: emfpRegion 解码后的区域节点, int 节点结束后的字节偏移, bool 是否解码成功
func emfpParseRegionNodeDepth(b []byte, off, depth int) (emfpRegion, int, bool) {
	if depth >= emfpMaxRegionDepth || off < 0 || !mfRangeInBounds(len(b), uint64(off), 4) {
		return emfpRegion{}, off, false
	}
	nodeType := binary.LittleEndian.Uint32(b[off : off+4])
	off += 4
	switch nodeType {
	case 0x10000001:
		if !mfRangeInBounds(len(b), uint64(off), 16) {
			return emfpRegion{}, off, false
		}
		x, okX := readF32LEChecked(b[off : off+4])
		y, okY := readF32LEChecked(b[off+4 : off+8])
		w, okW := readF32LEChecked(b[off+8 : off+12])
		h, okH := readF32LEChecked(b[off+12 : off+16])
		if !okX || !okY || !okW || !okH || !isFiniteFloat(x+w) || !isFiniteFloat(y+h) {
			return emfpRegion{IsEmpty: true}, off + 16, true
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(normalizeRectBounds(x, y, x+w, y+h))
		return emfpNormalizeRegion(emfpRegion{Path: pb.Build()}), off + 16, true
	case 0x10000002:
		if !mfRangeInBounds(len(b), uint64(off), 4) {
			return emfpRegion{}, off, false
		}
		szU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
		off += 4
		if !mfRangeInBounds(len(b), uint64(off), szU) {
			return emfpRegion{}, off, false
		}
		sz := int(szU)
		po, ok := emfpParsePathObject(b[off : off+sz])
		if !ok {
			return emfpRegion{IsEmpty: true}, off + sz, true
		}
		return emfpNormalizeRegion(emfpRegion{Path: po.Path}), off + sz, true
	case 0x10000003:
		return emfpRegion{IsEmpty: true}, off, true
	case 0x10000004:
		return emfpRegion{IsInfinite: true, IsComplement: true}, off, true
	case 1, 2, 3, 4, 5:
		left, nextOff, ok1 := emfpParseRegionNodeDepth(b, off, depth+1)
		if !ok1 {
			return emfpRegion{}, off, false
		}
		right, endOff, ok2 := emfpParseRegionNodeDepth(b, nextOff, depth+1)
		if !ok2 {
			return emfpRegion{}, nextOff, false
		}
		return emfpCombineRegions(left, right, uint8(nodeType)), endOff, true
	}
	return emfpRegion{IsEmpty: true}, off, false
}

// emfpParseImageObjectBudget 按表面预算解码EmfPlusImage对象
// 入参: b EmfPlusImage对象原始字节, budget 共享表面预算指针
// 返回: emfpImage 解码后的图像或图元对象, bool 是否解码成功
func emfpParseImageObjectBudget(b []byte, budget *mfSurfaceBudget) (emfpImage, bool) {
	if len(b) < 8 {
		return emfpImage{}, false
	}
	imgType := binary.LittleEndian.Uint32(b[4:8])
	switch imgType {
	case 1:
		if len(b) < 28 {
			return emfpImage{}, false
		}
		w := int(int32(binary.LittleEndian.Uint32(b[8:12])))
		h := int(int32(binary.LittleEndian.Uint32(b[12:16])))
		stride := int(int32(binary.LittleEndian.Uint32(b[16:20])))
		pixFmt := binary.LittleEndian.Uint32(b[20:24])
		bmType := binary.LittleEndian.Uint32(b[24:28])
		payload := b[28:]
		if bmType == 2 {
			fmtName := baseimg.Detect(payload)
			if fmtName == "" {
				fmtName = "png"
			}
			return emfpImage{Data: bytes.Clone(payload), Format: fmtName, Width: w, Height: h}, true
		}
		if bmType == 1 && w > 0 && h > 0 {
			if surf, ok := emfpRawBitmapToSurfaceBudget(w, h, stride, pixFmt, payload, budget); ok {
				return emfpImage{Bitmap: &scenePredecodedBitmap{surf: surf}, Format: "png", Width: w, Height: h}, true
			}
		}
	case 2:
		if len(b) < 16 {
			return emfpImage{}, false
		}
		mfSizeU := uint64(binary.LittleEndian.Uint32(b[12:16]))
		if mfSizeU == 0 || !mfRangeInBounds(len(b), 16, mfSizeU) {
			mfSizeU = uint64(len(b) - 16)
		}
		if mfSizeU > 0 {
			mfSize := int(mfSizeU)
			return emfpImage{IsMetafile: true, Data: bytes.Clone(b[16 : 16+mfSize]), Format: "emf"}, true
		}
	}
	return emfpImage{}, false
}

// emfpImageHasPayload 判断EMF+图像对象是否持有有效编码字节或预解码位图表面
// 入参: im EMF+图像对象
// 返回: bool 是否持有有效图像载荷
func emfpImageHasPayload(im emfpImage) bool {
	return len(im.Data) > 0 || (im.Bitmap != nil && im.Bitmap.surf != nil)
}

// emfpRawBitmapToSurfaceBudget 按统一单表面限额与共享表面预算将EMF+原始像素位图解码为预乘RGBA8表面
// 入参: w 图像像素宽度, h 图像像素高度, stride 每行扫描字节跨度(负值表示自底向上), pixFmt GDI+像素格式标识, data 原始调色板与像素负载, budget 共享表面预算指针
// 返回: *gfxgo.Surface 解码后的预乘RGBA8表面, bool 是否解码成功
func emfpRawBitmapToSurfaceBudget(w, h, stride int, pixFmt uint32, data []byte, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	if _, ok := mfCanReserveSurface(w, h, budget); !ok {
		return nil, false
	}
	bpp := int((pixFmt >> 8) & 0xFF)
	if bpp == 0 {
		bpp = 32
	}
	off := 0
	var palette [][4]uint8
	if pixFmt&0x00010000 != 0 && len(data) >= 8 {
		cntU := uint64(binary.LittleEndian.Uint32(data[4:8]))
		off = 8
		if cntU > 0 && mfArrayRangeInBounds(len(data), uint64(off), cntU, 4) {
			cnt := int(cntU)
			palette = make([][4]uint8, cnt)
			for i := 0; i < cnt; i++ {
				c := binary.LittleEndian.Uint32(data[off : off+4])
				r := uint8((c >> 16) & 0xFF)
				g := uint8((c >> 8) & 0xFF)
				bl := uint8(c & 0xFF)
				a := uint8((c >> 24) & 0xFF)
				if a < 255 {
					r = uint8((uint32(r)*uint32(a) + 127) / 255)
					g = uint8((uint32(g)*uint32(a) + 127) / 255)
					bl = uint8((uint32(bl)*uint32(a) + 127) / 255)
				}
				palette[i] = [4]uint8{r, g, bl, a}
				off += 4
			}
		}
	}
	pix := data[off:]
	absStride := stride
	topDown := true
	if absStride < 0 {
		if absStride == math.MinInt {
			return nil, false
		}
		absStride = -absStride
		topDown = false
	}
	hiBits, rowBits := bits.Mul64(uint64(w), uint64(bpp))
	if hiBits != 0 || rowBits > math.MaxUint64-31 {
		return nil, false
	}
	if absStride == 0 {
		strideU := ((rowBits + 31) / 32) * 4
		if strideU == 0 || strideU > uint64(math.MaxInt) {
			return nil, false
		}
		absStride = int(strideU)
	}
	minRowBytesU := (rowBits + 7) / 8
	if minRowBytesU == 0 || uint64(absStride) < minRowBytesU {
		return nil, false
	}
	hiNeed, needPix := bits.Mul64(uint64(absStride), uint64(h))
	if hiNeed != 0 || needPix > uint64(len(pix)) {
		return nil, false
	}
	surf, ok := mfNewSurface(w, h, budget)
	if !ok {
		return nil, false
	}
	isPremul := (pixFmt & 0x00080000) != 0
	hasAlpha := (pixFmt & 0x00040000) != 0
	dstPix := surf.Data
	dstStride := surf.Stride
	if bpp == 32 && absStride >= w*4 && !hasAlpha && !isPremul {
		for y := 0; y < h; y++ {
			srcY := y
			if !topDown {
				srcY = h - 1 - y
			}
			row := pix[srcY*absStride : srcY*absStride+absStride]
			dRow := dstPix[y*dstStride : y*dstStride+w*4]
			for x := 0; x < w; x++ {
				so := x * 4
				dRow[so] = row[so+2]
				dRow[so+1] = row[so+1]
				dRow[so+2] = row[so]
				dRow[so+3] = 255
			}
		}
		return surf, true
	}
	if bpp == 32 && absStride >= w*4 && isPremul {
		for y := 0; y < h; y++ {
			srcY := y
			if !topDown {
				srcY = h - 1 - y
			}
			row := pix[srcY*absStride : srcY*absStride+absStride]
			dRow := dstPix[y*dstStride : y*dstStride+w*4]
			for x := 0; x < w; x++ {
				so := x * 4
				bl, g, r, a := row[so], row[so+1], row[so+2], row[so+3]
				if r > a {
					r = a
				}
				if g > a {
					g = a
				}
				if bl > a {
					bl = a
				}
				dRow[so] = r
				dRow[so+1] = g
				dRow[so+2] = bl
				dRow[so+3] = a
			}
		}
		return surf, true
	}
	for y := 0; y < h; y++ {
		srcY := y
		if !topDown {
			srcY = h - 1 - y
		}
		row := pix[srcY*absStride : srcY*absStride+absStride]
		dRow := dstPix[y*dstStride : y*dstStride+w*4]
		for x := 0; x < w; x++ {
			var r, g, bl, a uint8
			a = 255
			switch bpp {
			case 32:
				if x*4+3 < len(row) {
					bl, g, r, a = row[x*4], row[x*4+1], row[x*4+2], row[x*4+3]
					if a < 255 {
						r = uint8((uint32(r)*uint32(a) + 127) / 255)
						g = uint8((uint32(g)*uint32(a) + 127) / 255)
						bl = uint8((uint32(bl)*uint32(a) + 127) / 255)
					}
				}
			case 24:
				if x*3+2 < len(row) {
					bl, g, r = row[x*3], row[x*3+1], row[x*3+2]
				}
			case 16:
				if x*2+1 < len(row) {
					v := binary.LittleEndian.Uint16(row[x*2 : x*2+2])
					if pixFmt == 0x00021006 {
						r = uint8(((v >> 11) & 0x1F) * 255 / 31)
						g = uint8(((v >> 5) & 0x3F) * 255 / 63)
						bl = uint8((v & 0x1F) * 255 / 31)
					} else {
						r = uint8(((v >> 10) & 0x1F) * 255 / 31)
						g = uint8(((v >> 5) & 0x1F) * 255 / 31)
						bl = uint8((v & 0x1F) * 255 / 31)
					}
				}
			case 8:
				if x < len(row) {
					idx := int(row[x])
					if idx < len(palette) {
						r, g, bl, a = palette[idx][0], palette[idx][1], palette[idx][2], palette[idx][3]
					} else {
						r, g, bl = row[x], row[x], row[x]
					}
				}
			case 4:
				if x/2 < len(row) {
					idx := int(row[x/2])
					if x%2 == 0 {
						idx >>= 4
					} else {
						idx &= 0x0F
					}
					if idx < len(palette) {
						r, g, bl, a = palette[idx][0], palette[idx][1], palette[idx][2], palette[idx][3]
					}
				}
			case 1:
				if x/8 < len(row) {
					idx := int((row[x/8] >> uint(7-x%8)) & 1)
					if idx < len(palette) {
						r, g, bl, a = palette[idx][0], palette[idx][1], palette[idx][2], palette[idx][3]
					} else if idx == 1 {
						r, g, bl = 255, 255, 255
					}
				}
			}
			do := x * 4
			dRow[do] = r
			dRow[do+1] = g
			dRow[do+2] = bl
			dRow[do+3] = a
		}
	}
	return surf, true
}

// emfpParseFontObject 解码EmfPlusFont对象
// 入参: b EmfPlusFont对象原始字节
// 返回: emfpFont 解码后的字体对象, bool 是否解码成功
func emfpParseFontObject(b []byte) (emfpFont, bool) {
	if len(b) < 24 {
		return emfpFont{}, false
	}
	emSize, ok := readF32LEChecked(b[4:8])
	if !ok {
		return emfpFont{}, false
	}
	unit := binary.LittleEndian.Uint32(b[8:12])
	styleFlags := binary.LittleEndian.Uint32(b[12:16])
	nameLenU := uint64(binary.LittleEndian.Uint32(b[20:24]))
	fam := ""
	if nameLenU > 0 && mfArrayRangeInBounds(len(b), 24, nameLenU, 2) {
		nameLen := int(nameLenU)
		fam = decodeUTF16LEExact(b[24:24+nameLen*2], nameLen)
	}
	if fam == "" {
		fam = "Arial"
	}
	return emfpFont{
		Family:    fam,
		EmSize:    emSize,
		Unit:      unit,
		Bold:      (styleFlags & 0x01) != 0,
		Italic:    (styleFlags & 0x02) != 0,
		Underline: (styleFlags & 0x04) != 0,
		Strikeout: (styleFlags & 0x08) != 0,
	}, true
}

// emfpParseStringFormatObject 解码EmfPlusStringFormat对象（含对齐与StringTrimming截断模式）
// 入参: b EmfPlusStringFormat对象原始字节
// 返回: emfpStringFormat 解码后的文本格式对象, bool 是否解码成功
func emfpParseStringFormatObject(b []byte) (emfpStringFormat, bool) {
	if len(b) < 20 {
		return emfpStringFormat{}, false
	}
	sf := emfpStringFormat{
		Flags:     binary.LittleEndian.Uint32(b[4:8]),
		Align:     binary.LittleEndian.Uint32(b[12:16]),
		LineAlign: binary.LittleEndian.Uint32(b[16:20]),
	}
	if len(b) >= 52 {
		sf.Trimming = binary.LittleEndian.Uint32(b[48:52])
	}
	return sf, true
}

// emfpParseImageAttributesObject 解码EmfPlusImageAttributes对象（含WrapMode、ColorMatrix、ColorKey、Gamma、ColorMap与Threshold）
// 入参: b EmfPlusImageAttributes对象原始字节
// 返回: emfpImageAttributes 解码后的图像属性对象, bool 是否解码成功
func emfpParseImageAttributesObject(b []byte) (emfpImageAttributes, bool) {
	if len(b) < 24 {
		return emfpImageAttributes{}, false
	}
	ia := emfpImageAttributes{
		WrapMode:    binary.LittleEndian.Uint32(b[8:12]),
		ClampColor:  emfpARGBToColor(binary.LittleEndian.Uint32(b[12:16])),
		ObjectClamp: int32(binary.LittleEndian.Uint32(b[16:20])),
	}
	if len(b) >= 28 {
		extFlags := binary.LittleEndian.Uint32(b[24:28])
		off := 28
		if extFlags&0x01 != 0 && off+100 <= len(b) {
			var gdiMat [5][5]float64
			matOK := true
			for r := 0; r < 5; r++ {
				for c := 0; c < 5; c++ {
					v, ok := readF32LEChecked(b[off : off+4])
					if !ok {
						matOK = false
					}
					gdiMat[r][c] = v
					off += 4
				}
			}
			if matOK {
				for r := 0; r < 4; r++ {
					for c := 0; c < 4; c++ {
						ia.ColorMatrix[r*5+c] = gdiMat[c][r]
					}
					ia.ColorMatrix[r*5+4] = gdiMat[4][r]
				}
				ia.HasColorMatrix = true
			}
		}
		if extFlags&0x02 != 0 && off+8 <= len(b) {
			ia.ColorKeyLow = emfpARGBToColor(binary.LittleEndian.Uint32(b[off : off+4]))
			ia.ColorKeyHigh = emfpARGBToColor(binary.LittleEndian.Uint32(b[off+4 : off+8]))
			ia.HasColorKey = true
			off += 8
		}
		if extFlags&0x04 != 0 && off+4 <= len(b) {
			g := readF32LE(b[off : off+4])
			if g > 0 && !math.IsNaN(g) && !math.IsInf(g, 0) {
				ia.Gamma = g
				ia.HasGamma = true
			}
			off += 4
		}
		if extFlags&0x08 != 0 && off+4 <= len(b) {
			cntU := uint64(binary.LittleEndian.Uint32(b[off : off+4]))
			off += 4
			if cntU > 0 && mfArrayRangeInBounds(len(b), uint64(off), cntU, 8) {
				cnt := int(cntU)
				ia.ColorMap = make([]emfpColorMapEntry, cnt)
				for i := 0; i < cnt; i++ {
					ia.ColorMap[i] = emfpColorMapEntry{
						OldColor: emfpARGBToColor(binary.LittleEndian.Uint32(b[off : off+4])),
						NewColor: emfpARGBToColor(binary.LittleEndian.Uint32(b[off+4 : off+8])),
					}
					off += 8
				}
			}
		}
		if extFlags&0x10 != 0 && off+4 <= len(b) {
			th := readF32LE(b[off : off+4])
			if !math.IsNaN(th) && !math.IsInf(th, 0) {
				ia.Threshold = clamp01(th)
				ia.HasThreshold = true
			}
			off += 4
		}
	}
	return ia, true
}

// emfpImageAttributesToSceneEffects 将EMF+图像属性对象转换为SceneImageEffects配置
// 入参: ia EMF+图像属性对象
// 返回: *SceneImageEffects 转换后的图像特效指针，无有效调色或色键时返回nil
func emfpImageAttributesToSceneEffects(ia emfpImageAttributes) *SceneImageEffects {
	if !ia.HasColorMatrix && !ia.HasColorKey {
		return nil
	}
	eff := &SceneImageEffects{}
	if ia.HasColorMatrix {
		cm := ia.ColorMatrix
		eff.ColorMatrix = &cm
	}
	if ia.HasColorKey {
		lo := ia.ColorKeyLow
		hi := ia.ColorKeyHigh
		trans := gfxgo.Transparent
		eff.ColorFrom = &lo
		eff.ColorKeyHigh = &hi
		eff.ColorTo = &trans
	}
	return eff
}

// parseEMFRgnDataPath 将GDI RGNDATA结构中的矩形列表解码为联合矢量路径
// 入参: rgn RGNDATA原始字节切片
// 返回: gfxgo.Path 区域联合路径
func parseEMFRgnDataPath(rgn []byte) gfxgo.Path {
	if len(rgn) < 32 {
		return gfxgo.Path{}
	}
	rCount := mfClampCountU32(binary.LittleEndian.Uint32(rgn[8:12]), len(rgn)-32, 16)
	var pb gfxgo.PathBuilder
	for i := 0; i < rCount; i++ {
		ro := 32 + i*16
		x0 := float64(int32(binary.LittleEndian.Uint32(rgn[ro : ro+4])))
		y0 := float64(int32(binary.LittleEndian.Uint32(rgn[ro+4 : ro+8])))
		x1 := float64(int32(binary.LittleEndian.Uint32(rgn[ro+8 : ro+12])))
		y1 := float64(int32(binary.LittleEndian.Uint32(rgn[ro+12 : ro+16])))
		pb.AddRect(normalizeRectBounds(x0, y0, x1, y1))
	}
	return pb.Build()
}

// emfpOpenSubpathEnds 提取开放子路径的起止端点及其朝外切向向量供自定义端帽与箭头使用
// 入参: p 设备坐标系下的矢量路径
// 返回: [][4]gfxgo.Point 每个开放子路径的[headTip, headDir, tailTip, tailDir]集合
func emfpOpenSubpathEnds(p gfxgo.Path) [][4]gfxgo.Point {
	var out [][4]gfxgo.Point
	var pts []gfxgo.Point
	flush := func(closed bool) {
		if closed || len(pts) < 2 {
			pts = pts[:0]
			return
		}
		headTip := pts[0]
		var headDir gfxgo.Point
		for i := 1; i < len(pts); i++ {
			d := headTip.Sub(pts[i])
			if d.LenSq() > 1e-10 {
				headDir = d
				break
			}
		}
		tailTip := pts[len(pts)-1]
		var tailDir gfxgo.Point
		for i := len(pts) - 2; i >= 0; i-- {
			d := tailTip.Sub(pts[i])
			if d.LenSq() > 1e-10 {
				tailDir = d
				break
			}
		}
		if headDir.LenSq() > 1e-10 && tailDir.LenSq() > 1e-10 {
			out = append(out, [4]gfxgo.Point{headTip, headDir, tailTip, tailDir})
		}
		pts = pts[:0]
	}
	for seg := range p.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			flush(false)
			pts = append(pts, seg.P0)
		case gfxgo.VerbLine:
			pts = append(pts, seg.P0)
		case gfxgo.VerbQuad, gfxgo.VerbConic:
			pts = append(pts, seg.P0, seg.P1)
		case gfxgo.VerbCubic:
			pts = append(pts, seg.P0, seg.P1, seg.P2)
		case gfxgo.VerbClose:
			flush(true)
		}
	}
	flush(false)
	return out
}

// buildEMFPCapElements 为单条路径端点生成EMF+自定义端帽或标准锚点端帽场景元素
// 入参: tip 端点坐标, dir 朝外切向向量, stdCap 标准线帽常量, custom 可选自定义端帽指针, strokeW 描边线宽, paint 描边画刷
// 返回: []SceneElement 端帽场景元素切片
func buildEMFPCapElements(tip, dir gfxgo.Point, stdCap uint32, custom *emfpCustomCap, strokeW float64, paint ScenePaint) []SceneElement {
	if strokeW <= 0 || dir.LenSq() <= 1e-10 {
		return nil
	}
	u := dir.Norm()
	perp := gfxgo.Pt(-u.Y, u.X)
	if custom != nil {
		sc := math.Max(strokeW*custom.WidthScale, 0.5)
		if custom.IsArrow {
			halfW := custom.Width * sc * 0.5
			h := custom.Height * sc
			inset := math.Max(0, math.Min(custom.MiddleInset*sc, h*0.9))
			back := tip.Sub(u.Scale(h))
			var pb gfxgo.PathBuilder
			pb.MoveTo(tip)
			pb.LineTo(back.Add(perp.Scale(halfW)))
			if inset > 1e-4 {
				pb.LineTo(tip.Sub(u.Scale(h - inset)))
			}
			pb.LineTo(back.Sub(perp.Scale(halfW)))
			pb.Close()
			p := pb.Build()
			if custom.Filled {
				return []SceneElement{{Kind: SceneElementPath, Path: &ScenePath{Path: p, Fill: paint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}}}
			}
			return []SceneElement{{Kind: SceneElementPath, Path: &ScenePath{Path: p, Stroke: &SceneStroke{Paint: paint, Width: math.Max(strokeW*0.75, 0.5), Cap: gfxgo.CapRound, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}}}
		}
		ang := math.Atan2(u.Y, u.X) - math.Pi*0.5
		cm := gfxgo.Translate(tip.X, tip.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Scale(sc, sc))
		var out []SceneElement
		if !custom.FillPath.Empty() {
			out = append(out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: custom.FillPath.Transform(cm), Fill: paint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		if !custom.LinePath.Empty() {
			out = append(out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: custom.LinePath.Transform(cm), Stroke: &SceneStroke{Paint: paint, Width: math.Max(strokeW*0.75, 0.5), Cap: gfxgo.CapRound, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		return out
	}
	var endType string
	switch stdCap & 0xFF {
	case 0x11:
		var pb gfxgo.PathBuilder
		r := strokeW * 1.25
		pb.MoveTo(tip.Add(u.Scale(r)).Add(perp.Scale(r)))
		pb.LineTo(tip.Add(u.Scale(r)).Sub(perp.Scale(r)))
		pb.LineTo(tip.Sub(u.Scale(r)).Sub(perp.Scale(r)))
		pb.LineTo(tip.Sub(u.Scale(r)).Add(perp.Scale(r)))
		pb.Close()
		return []SceneElement{{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: paint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}}}
	case 0x12:
		endType = "oval"
	case 0x13:
		endType = "diamond"
	case 0x14:
		endType = "triangle"
	default:
		return nil
	}
	arrow, strokeOnly := buildLineArrowHeadEx(tip, dir, dmlLineEnd{Type: endType, Width: "med", Length: "med"}, strokeW)
	if arrow.Empty() {
		return nil
	}
	if strokeOnly {
		return []SceneElement{{Kind: SceneElementPath, Path: &ScenePath{Path: arrow, Stroke: &SceneStroke{Paint: paint, Width: strokeW, Cap: gfxgo.CapRound, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}}}
	}
	return []SceneElement{{Kind: SceneElementPath, Path: &ScenePath{Path: arrow, Fill: paint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}}}
}

// wrapEMFPTextLines 在有界宽度内对单段文本执行自动换行
// 入参: fonts 字体目录, fam 字体族名, bold 是否粗体, italic 是否斜体, fontSize 字号pt, para 段落文本, maxW 最大行宽
// 返回: []string 折行后的文本行切片
func wrapEMFPTextLines(fonts *fontCatalog, fam string, bold, italic bool, fontSize float64, para string, maxW float64) []string {
	if para == "" || maxW <= 0 || fonts.measureText(fam, bold, italic, fontSize, para) <= maxW {
		return []string{para}
	}
	runes := []rune(para)
	var out []string
	start := 0
	for start < len(runes) {
		end := start
		lastBreak := -1
		for end < len(runes) {
			cand := string(runes[start : end+1])
			if fonts.measureText(fam, bold, italic, fontSize, cand) > maxW {
				break
			}
			r := runes[end]
			if r == ' ' || r == '\t' || r == '-' || isCJKRune(r) {
				lastBreak = end + 1
			}
			end++
		}
		if end == start {
			end = start + 1
		} else if end < len(runes) && lastBreak > start {
			end = lastBreak
		}
		line := strings.TrimRight(string(runes[start:end]), " \t")
		if line == "" {
			line = string(runes[start:end])
		}
		out = append(out, line)
		start = end
		for start < len(runes) && (runes[start] == ' ' || runes[start] == '\t') {
			start++
		}
	}
	return out
}

// trimEMFPTextLine 按GDI+ StringTrimming模式对超出宽度的单行文本执行字符、词或省略号截断
// 入参: fonts 字体目录, fam 字体族名, bold 是否粗体, italic 是否斜体, fontSize 字号pt, line 原文本行, maxW 最大可用宽度, trimming GDI+截断模式(1..5), forceEllipsis 是否强制追加省略号
// 返回: string 截断后的文本行
func trimEMFPTextLine(fonts *fontCatalog, fam string, bold, italic bool, fontSize float64, line string, maxW float64, trimming uint32, forceEllipsis bool) string {
	if line == "" || maxW <= 0 || trimming == 0 {
		return line
	}
	if !forceEllipsis && fonts.measureText(fam, bold, italic, fontSize, line) <= maxW {
		return line
	}
	runes := []rune(line)
	const ell = "\u2026"
	fitPrefix := func(rs []rune, suffix string) string {
		lo, hi := 0, len(rs)
		for lo < hi {
			mid := (lo + hi + 1) / 2
			if fonts.measureText(fam, bold, italic, fontSize, string(rs[:mid])+suffix) <= maxW {
				lo = mid
			} else {
				hi = mid - 1
			}
		}
		return string(rs[:lo])
	}
	trimWord := func(s string) string {
		s = strings.TrimRight(s, " \t")
		if idx := strings.LastIndexAny(s, " \t"); idx > 0 {
			return strings.TrimRight(s[:idx], " \t")
		}
		return s
	}
	switch trimming {
	case 1:
		return fitPrefix(runes, "")
	case 2:
		pre := fitPrefix(runes, "")
		if len(pre) < len(line) {
			return trimWord(pre)
		}
		return pre
	case 3:
		pre := strings.TrimRight(fitPrefix(runes, ell), " \t")
		return pre + ell
	case 4:
		pre := fitPrefix(runes, ell)
		if len(pre) < len(line) {
			pre = trimWord(pre)
		}
		return pre + ell
	case 5:
		if fonts.measureText(fam, bold, italic, fontSize, ell) > maxW {
			return ell
		}
		head, tail := 0, 0
		for head+tail < len(runes) {
			nh, nt := head, tail
			if head <= tail {
				nh++
			} else {
				nt++
			}
			cand := string(runes[:nh]) + ell + string(runes[len(runes)-nt:])
			if fonts.measureText(fam, bold, italic, fontSize, cand) > maxW {
				break
			}
			head, tail = nh, nt
		}
		return string(runes[:head]) + ell + string(runes[len(runes)-tail:])
	}
	return line
}

// measureEMFPVerticalHeight 计算EMF+竖排模式下单列文本的垂直排版总高度
// 入参: fonts 字体目录, fam 字体族名, bold 是否粗体, italic 是否斜体, fontSize 字号pt, s 待测量竖排文本
// 返回: float64 竖排总高度pt
func measureEMFPVerticalHeight(fonts *fontCatalog, fam string, bold, italic bool, fontSize float64, s string) float64 {
	if s == "" || fontSize <= 0 {
		return 0
	}
	_, totalH := fonts.measureVerticalText(fam, 0, bold, italic, fontSize, 0, 1.0, s, "eaVert", "")
	return totalH
}

// wrapEMFPVerticalTextColumns 在有界竖排可用高度内对单段文本执行自动折列
// 入参: fonts 字体目录, fam 字体族名, bold 是否粗体, italic 是否斜体, fontSize 字号pt, para 段落文本, maxH 竖排最大可用高度pt
// 返回: []string 折列后的文本列切片
func wrapEMFPVerticalTextColumns(fonts *fontCatalog, fam string, bold, italic bool, fontSize float64, para string, maxH float64) []string {
	if para == "" || maxH <= 0 || measureEMFPVerticalHeight(fonts, fam, bold, italic, fontSize, para) <= maxH {
		return []string{para}
	}
	runes := []rune(para)
	var out []string
	start := 0
	for start < len(runes) {
		end := start
		lastBreak := -1
		for end < len(runes) {
			cand := string(runes[start : end+1])
			if measureEMFPVerticalHeight(fonts, fam, bold, italic, fontSize, cand) > maxH {
				break
			}
			r := runes[end]
			if r == ' ' || r == '\t' || r == '-' || isCJKRune(r) {
				lastBreak = end + 1
			}
			end++
		}
		if end == start {
			end = start + 1
		} else if end < len(runes) && lastBreak > start {
			end = lastBreak
		}
		col := strings.TrimRight(string(runes[start:end]), " \t")
		if col == "" {
			col = string(runes[start:end])
		}
		out = append(out, col)
		start = end
		for start < len(runes) && (runes[start] == ' ' || runes[start] == '\t') {
			start++
		}
	}
	return out
}

// trimEMFPVerticalTextColumn 按GDI+ StringTrimming模式对超出竖排高度的单列文本执行字符、词或省略号截断
// 入参: fonts 字体目录, fam 字体族名, bold 是否粗体, italic 是否斜体, fontSize 字号pt, col 原竖排列文本, maxH 最大可用高度pt, trimming GDI+截断模式(1..5), forceEllipsis 是否强制追加省略号
// 返回: string 截断后的竖排列文本
func trimEMFPVerticalTextColumn(fonts *fontCatalog, fam string, bold, italic bool, fontSize float64, col string, maxH float64, trimming uint32, forceEllipsis bool) string {
	if col == "" || maxH <= 0 || trimming == 0 {
		return col
	}
	if !forceEllipsis && measureEMFPVerticalHeight(fonts, fam, bold, italic, fontSize, col) <= maxH {
		return col
	}
	runes := []rune(col)
	const ell = "\u2026"
	fitPrefix := func(rs []rune, suffix string) string {
		lo, hi := 0, len(rs)
		for lo < hi {
			mid := (lo + hi + 1) / 2
			if measureEMFPVerticalHeight(fonts, fam, bold, italic, fontSize, string(rs[:mid])+suffix) <= maxH {
				lo = mid
			} else {
				hi = mid - 1
			}
		}
		return string(rs[:lo])
	}
	trimWord := func(s string) string {
		s = strings.TrimRight(s, " \t")
		if idx := strings.LastIndexAny(s, " \t"); idx > 0 {
			return strings.TrimRight(s[:idx], " \t")
		}
		return s
	}
	switch trimming {
	case 1:
		return fitPrefix(runes, "")
	case 2:
		pre := fitPrefix(runes, "")
		if len(pre) < len(col) {
			return trimWord(pre)
		}
		return pre
	case 3:
		pre := strings.TrimRight(fitPrefix(runes, ell), " \t")
		return pre + ell
	case 4:
		pre := fitPrefix(runes, ell)
		if len(pre) < len(col) {
			pre = trimWord(pre)
		}
		return pre + ell
	case 5:
		if measureEMFPVerticalHeight(fonts, fam, bold, italic, fontSize, ell) > maxH {
			return ell
		}
		head, tail := 0, 0
		for head+tail < len(runes) {
			nh, nt := head, tail
			if head <= tail {
				nh++
			} else {
				nt++
			}
			cand := string(runes[:nh]) + ell + string(runes[len(runes)-nt:])
			if measureEMFPVerticalHeight(fonts, fam, bold, italic, fontSize, cand) > maxH {
				break
			}
			head, tail = nh, nt
		}
		return string(runes[:head]) + ell + string(runes[len(runes)-tail:])
	}
	return col
}

// lerpColor 按归一化插值系数在两个gfxgo.Color之间线性插值
// 入参: a 起始颜色, b 结束颜色, t 归一化插值系数(0至1)
// 返回: gfxgo.Color 插值后的颜色
func lerpColor(a, b gfxgo.Color, t float64) gfxgo.Color {
	t = clamp01(t)
	return gfxgo.Color{
		R: float32(float64(a.R) + (float64(b.R)-float64(a.R))*t),
		G: float32(float64(a.G) + (float64(b.G)-float64(a.G))*t),
		B: float32(float64(a.B) + (float64(b.B)-float64(a.B))*t),
		A: float32(float64(a.A) + (float64(b.A)-float64(a.A))*t),
	}
}

// normalizeRectBounds 构造规范化非负宽高的轴对齐矩形
// 入参: x0 第一角点横坐标, y0 第一角点纵坐标, x1 对角点横坐标, y1 对角点纵坐标
// 返回: gfxgo.Rect 规范化后的矩形
func normalizeRectBounds(x0, y0, x1, y1 float64) gfxgo.Rect {
	if x0 > x1 {
		x0, x1 = x1, x0
	}
	if y0 > y1 {
		y0, y1 = y1, y0
	}
	return gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
}

// appendGDIPlusArcToBuilder 将起止角度（度，3点钟为0顺时针）椭圆弧或饼图追加至PathBuilder（保留整圆起始角与方向）
// 入参: pb 目标路径构建器指针, rect 椭圆外接矩形, startDeg 起始角度(度), sweepDeg 扫掠角度(度), asPie 是否闭合为扇形饼图
func appendGDIPlusArcToBuilder(pb *gfxgo.PathBuilder, rect gfxgo.Rect, startDeg, sweepDeg float64, asPie bool) {
	appendGDIPlusArcToBuilderEx(pb, rect, startDeg, sweepDeg, asPie, true)
}

// appendGDIPlusArcToBuilderEx 按可选MoveTo/LineTo连接模式将起止角度椭圆弧或饼图直接写入目标PathBuilder以保持子路径连续
// 入参: pb 目标路径构建器指针, rect 椭圆外接矩形, startDeg 起始角度(度), sweepDeg 扫掠角度(度), asPie 是否闭合为扇形饼图, moveFirst 起点是否执行MoveTo
func appendGDIPlusArcToBuilderEx(pb *gfxgo.PathBuilder, rect gfxgo.Rect, startDeg, sweepDeg float64, asPie, moveFirst bool) {
	rx := rect.Width() * 0.5
	ry := rect.Height() * 0.5
	if math.IsNaN(rx) || math.IsInf(rx, 0) || math.IsNaN(ry) || math.IsInf(ry, 0) || math.IsNaN(startDeg) || math.IsInf(startDeg, 0) || math.IsNaN(sweepDeg) || math.IsInf(sweepDeg, 0) {
		return
	}
	if rx <= 1e-6 || ry <= 1e-6 || math.Abs(sweepDeg) <= 1e-6 {
		return
	}
	effSweep := sweepDeg
	if effSweep > 360.0 {
		effSweep = 360.0
	} else if effSweep < -360.0 {
		effSweep = -360.0
	}
	cx, cy := rect.Center().X, rect.Center().Y
	steps := max(1, int(math.Ceil(math.Abs(effSweep)/45.0)))
	stepRad := (effSweep * math.Pi / 180.0) / float64(steps)
	curAng := startDeg * math.Pi / 180.0
	startPt := gfxgo.Pt(cx+rx*math.Cos(curAng), cy+ry*math.Sin(curAng))
	if asPie {
		pb.MoveTo(gfxgo.Pt(cx, cy))
		pb.LineTo(startPt)
	} else if moveFirst {
		pb.MoveTo(startPt)
	} else {
		pb.LineTo(startPt)
	}
	for i := 0; i < steps; i++ {
		nextAng := curAng + stepRad
		k := (4.0 / 3.0) * math.Tan(stepRad*0.25)
		c0, s0 := math.Cos(curAng), math.Sin(curAng)
		c1, s1 := math.Cos(nextAng), math.Sin(nextAng)
		cp1 := gfxgo.Pt(cx+rx*(c0-k*s0), cy+ry*(s0+k*c0))
		cp2 := gfxgo.Pt(cx+rx*(c1+k*s1), cy+ry*(s1-k*c1))
		endPt := gfxgo.Pt(cx+rx*c1, cy+ry*s1)
		pb.CubicTo(cp1, cp2, endPt)
		curAng = nextAng
	}
	if asPie {
		pb.Close()
	}
}

// buildCardinalSplinePath 按GDI+张力公式将控制点列构造为开放或闭合三次贝塞尔基数样条路径
// 入参: pts 控制点坐标切片, tension 样条张力系数, closed 是否闭合曲线, offset 起始控制点索引, numSegs 开放样条绘制段数
// 返回: gfxgo.Path 构造后的基数样条路径
func buildCardinalSplinePath(pts []gfxgo.Point, tension float64, closed bool, offset, numSegs int) gfxgo.Path {
	n := len(pts)
	if n < 2 {
		return gfxgo.Path{}
	}
	var pb gfxgo.PathBuilder
	t := tension / 3.0
	if closed {
		pb.MoveTo(pts[0])
		for i := 0; i < n; i++ {
			pPrev := pts[(i-1+n)%n]
			pCur := pts[i]
			pNext := pts[(i+1)%n]
			pNext2 := pts[(i+2)%n]
			c1 := gfxgo.Pt(pCur.X+t*(pNext.X-pPrev.X), pCur.Y+t*(pNext.Y-pPrev.Y))
			c2 := gfxgo.Pt(pNext.X-t*(pNext2.X-pCur.X), pNext.Y-t*(pNext2.Y-pCur.Y))
			pb.CubicTo(c1, c2, pNext)
		}
		pb.Close()
		return pb.Build()
	}
	if offset < 0 {
		offset = 0
	}
	if offset >= n-1 {
		return gfxgo.Path{}
	}
	maxSegs := n - 1 - offset
	if numSegs <= 0 || numSegs > maxSegs {
		numSegs = maxSegs
	}
	pb.MoveTo(pts[offset])
	for i := offset; i < offset+numSegs; i++ {
		pPrev := pts[i]
		if i > 0 {
			pPrev = pts[i-1]
		}
		pCur := pts[i]
		pNext := pts[i+1]
		pNext2 := pNext
		if i+2 < n {
			pNext2 = pts[i+2]
		}
		c1 := gfxgo.Pt(pCur.X+t*(pNext.X-pPrev.X), pCur.Y+t*(pNext.Y-pPrev.Y))
		c2 := gfxgo.Pt(pNext.X-t*(pNext2.X-pCur.X), pNext.Y-t*(pNext2.Y-pCur.Y))
		pb.CubicTo(c1, c2, pNext)
	}
	return pb.Build()
}

// appendGDIArcToBuilder 直接向目标PathBuilder追加Windows GDI弧/弦/饼矢量段而不插入额外MoveTo撕裂连续子路径
// 入参: pb 目标路径构建器指针, rect 椭圆外接矩形, startRay 起始射线参考点, endRay 终止射线参考点, cw 是否顺时针扫掠, mode 闭合模式(0弧/1弦/2饼), moveFirst 首点是否执行MoveTo
// 返回: gfxgo.Point 圆弧终点坐标, bool 是否有效写入
func appendGDIArcToBuilder(pb *gfxgo.PathBuilder, rect gfxgo.Rect, startRay, endRay gfxgo.Point, cw bool, mode uint8, moveFirst bool) (gfxgo.Point, bool) {
	rx := rect.Width() * 0.5
	ry := rect.Height() * 0.5
	if math.IsNaN(rx) || math.IsInf(rx, 0) || math.IsNaN(ry) || math.IsInf(ry, 0) || rx <= 1e-6 || ry <= 1e-6 {
		return gfxgo.Point{}, false
	}
	c := rect.Center()
	if math.IsNaN(c.X) || math.IsInf(c.X, 0) || math.IsNaN(c.Y) || math.IsInf(c.Y, 0) || math.IsNaN(startRay.X) || math.IsInf(startRay.X, 0) || math.IsNaN(startRay.Y) || math.IsInf(startRay.Y, 0) || math.IsNaN(endRay.X) || math.IsInf(endRay.X, 0) || math.IsNaN(endRay.Y) || math.IsInf(endRay.Y, 0) {
		return gfxgo.Point{}, false
	}
	a0 := math.Atan2((startRay.Y-c.Y)/ry, (startRay.X-c.X)/rx)
	a1 := math.Atan2((endRay.Y-c.Y)/ry, (endRay.X-c.X)/rx)
	sweep := a1 - a0
	if cw {
		if sweep <= 0 {
			sweep += 2 * math.Pi
		}
	} else {
		if sweep >= 0 {
			sweep -= 2 * math.Pi
		}
	}
	if math.Abs(sweep) < 1e-6 {
		if cw {
			sweep = 2 * math.Pi
		} else {
			sweep = -2 * math.Pi
		}
	}
	steps := max(1, int(math.Ceil(math.Abs(sweep)/(math.Pi*0.25))))
	step := sweep / float64(steps)
	startPt := gfxgo.Pt(c.X+rx*math.Cos(a0), c.Y+ry*math.Sin(a0))
	endPt := gfxgo.Pt(c.X+rx*math.Cos(a0+sweep), c.Y+ry*math.Sin(a0+sweep))
	if mode == 2 {
		pb.MoveTo(c)
		pb.LineTo(startPt)
	} else if moveFirst {
		pb.MoveTo(startPt)
	} else {
		pb.LineTo(startPt)
	}
	cur := a0
	for i := 0; i < steps; i++ {
		next := cur + step
		k := (4.0 / 3.0) * math.Tan(step*0.25)
		c0, s0 := math.Cos(cur), math.Sin(cur)
		c1, s1 := math.Cos(next), math.Sin(next)
		pb.CubicTo(
			gfxgo.Pt(c.X+rx*(c0-k*s0), c.Y+ry*(s0+k*c0)),
			gfxgo.Pt(c.X+rx*(c1+k*s1), c.Y+ry*(s1-k*c1)),
			gfxgo.Pt(c.X+rx*c1, c.Y+ry*s1),
		)
		cur = next
	}
	if mode == 1 || mode == 2 {
		pb.Close()
	}
	return endPt, true
}

// buildGDIArcPath 按Windows GDI外接矩形、起止射线点与顺逆时针方向构造弧/弦/饼矢量路径
// 入参: rect 椭圆外接矩形, startRay 起始射线参考点, endRay 终止射线参考点, cw 是否顺时针扫掠, mode 闭合模式(0弧/1弦/2饼), moveFirst 首点是否执行MoveTo
// 返回: gfxgo.Path 构造后的圆弧路径, gfxgo.Point 圆弧终点坐标
func buildGDIArcPath(rect gfxgo.Rect, startRay, endRay gfxgo.Point, cw bool, mode uint8, moveFirst bool) (gfxgo.Path, gfxgo.Point) {
	var pb gfxgo.PathBuilder
	endPt, ok := appendGDIArcToBuilder(&pb, rect, startRay, endRay, cw, mode, moveFirst)
	if !ok {
		return gfxgo.Path{}, gfxgo.Point{}
	}
	return pb.Build(), endPt
}

// dibToImageBytes 将EMF/WMF内嵌DIB转换为标准图像字节并透传BI_JPEG与BI_PNG原始载荷及对应格式名
// 入参: bmi BITMAPINFO头及调色板字节, bits 像素或压缩图像数据字节
// 返回: []byte 图像文件字节, string 图像格式名("bmp"/"jpeg"/"png"), bool 是否转换成功
func dibToImageBytes(bmi, bits []byte) ([]byte, string, bool) {
	if len(bmi) < 12 || len(bits) == 0 {
		return nil, "", false
	}
	hdrSizeU := uint64(binary.LittleEndian.Uint32(bmi[0:4]))
	if hdrSizeU < 12 || hdrSizeU > uint64(len(bmi)) {
		return nil, "", false
	}
	hdrSize := int(hdrSizeU)
	var bpp uint16
	var comp uint32
	var clrUsed uint32
	if hdrSize == 12 {
		bpp = binary.LittleEndian.Uint16(bmi[10:12])
	} else if hdrSize >= 40 {
		bpp = binary.LittleEndian.Uint16(bmi[14:16])
		comp = binary.LittleEndian.Uint32(bmi[16:20])
		clrUsed = binary.LittleEndian.Uint32(bmi[32:36])
		if comp == dibCompJPEG {
			return bytes.Clone(bits), "jpeg", true
		}
		if comp == dibCompPNG {
			return bytes.Clone(bits), "png", true
		}
	} else {
		return nil, "", false
	}
	var palBytesU uint64
	if hdrSize == 12 {
		if bpp <= 8 && bpp > 0 {
			palBytesU = (uint64(1) << bpp) * 3
		}
	} else {
		if bpp <= 8 && bpp > 0 {
			entriesU := uint64(clrUsed)
			if entriesU == 0 {
				entriesU = uint64(1) << bpp
			}
			palBytesU = entriesU * 4
		} else if comp == 3 && hdrSize == 40 {
			palBytesU = 12
		}
		availPal := uint64(len(bmi) - hdrSize)
		if palBytesU > availPal {
			palBytesU = availPal
		}
	}
	infoLenU := uint64(len(bmi))
	if palBytesU < infoLenU-hdrSizeU {
		infoLenU = hdrSizeU + palBytesU
	}
	pixelOffU := 14 + infoLenU
	totalLenU := pixelOffU + uint64(len(bits))
	if totalLenU > uint64(math.MaxInt) || totalLenU > math.MaxUint32 {
		return nil, "", false
	}
	infoLen := int(infoLenU)
	pixelOff := int(pixelOffU)
	totalLen := int(totalLenU)
	out := make([]byte, totalLen)
	out[0] = 'B'
	out[1] = 'M'
	binary.LittleEndian.PutUint32(out[2:6], uint32(totalLenU))
	binary.LittleEndian.PutUint32(out[10:14], uint32(pixelOffU))
	copy(out[14:14+infoLen], bmi[:infoLen])
	copy(out[pixelOff:], bits)
	return out, "bmp", true
}

// dibToBMPBytes 将EMF/WMF内嵌DIB头与像素字节拼装为标准BMP文件字节切片，遇到BI_JPEG/BI_PNG时直接透传原始载荷
// 入参: bmi BITMAPINFO头及调色板字节, bits 像素数据字节
// 返回: []byte 图像文件字节, bool 是否拼装或透传成功
func dibToBMPBytes(bmi, bits []byte) ([]byte, bool) {
	data, _, ok := dibToImageBytes(bmi, bits)
	return data, ok
}

// extractDIBCropRect 根据DIB原图尺寸与源采样矩形计算归一化可见裁切区域
// 入参: bmi BITMAPINFO头字节, srcX 源采样左上角横坐标, srcY 源采样左上角纵坐标, srcW 源采样宽度, srcH 源采样高度
// 返回: gfxgo.Rect 归一化裁切矩形，全图采样时返回零矩形
func extractDIBCropRect(bmi []byte, srcX, srcY, srcW, srcH float64) gfxgo.Rect {
	if len(bmi) < 12 || srcW <= 0 || srcH <= 0 {
		return gfxgo.Rect{}
	}
	hdrSize := binary.LittleEndian.Uint32(bmi[0:4])
	var imgW, imgH float64
	if hdrSize == 12 {
		imgW = float64(binary.LittleEndian.Uint16(bmi[4:6]))
		imgH = float64(binary.LittleEndian.Uint16(bmi[6:8]))
	} else if len(bmi) >= 40 {
		imgW = math.Abs(float64(int32(binary.LittleEndian.Uint32(bmi[4:8]))))
		imgH = math.Abs(float64(int32(binary.LittleEndian.Uint32(bmi[8:12]))))
	}
	if imgW <= 0 || imgH <= 0 {
		return gfxgo.Rect{}
	}
	if srcX <= 0 && srcY <= 0 && srcW >= imgW && srcH >= imgH {
		return gfxgo.Rect{}
	}
	x0 := clamp01(srcX / imgW)
	y0 := clamp01(srcY / imgH)
	x1 := clamp01((srcX + srcW) / imgW)
	y1 := clamp01((srcY + srcH) / imgH)
	if x1 <= x0 || y1 <= y0 || (x0 == 0 && y0 == 0 && x1 == 1 && y1 == 1) {
		return gfxgo.Rect{}
	}
	return gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
}

// mfEmptyClipPath 构造用于表示经典EMF/WMF全裁空状态的零面积闭合路径
// 返回: gfxgo.Path 零面积闭合路径
func mfEmptyClipPath() gfxgo.Path {
	var pb gfxgo.PathBuilder
	pb.MoveTo(gfxgo.Pt(0, 0))
	pb.LineTo(gfxgo.Pt(0, 0))
	pb.Close()
	return pb.Build()
}

// mfDefaultDC 创建增强EMF/WMF默认设备上下文状态
// 返回: mfDC 初始化后的默认设备上下文
func mfDefaultDC() mfDC {
	return mfDC{
		mapMode:      gdiMapModeText,
		world:        gfxgo.Identity(),
		polyFillMode: gfxgo.FillEvenOdd,
		miterLimit:   10.0,
		textColor:    gfxgo.Black,
		bkColor:      gfxgo.White,
		bkMode:       emfBkOpaque,
		pen:          mfPen{Color: gfxgo.Black, Width: 1, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
		brush:        mfBrush{Color: gfxgo.White},
		font:         mfFont{Family: "Arial", Height: 12},
	}
}

// mfStockObject 返回EMF预置库存画刷、画笔与字体对象
// 入参: idx GDI库存对象编号
// 返回: mfObject 对应的库存对象, bool 是否为已知库存对象
func mfStockObject(idx uint32) (mfObject, bool) {
	switch idx {
	case 0:
		return mfObject{Kind: 2, Brush: mfBrush{Color: gfxgo.White}}, true
	case 1:
		return mfObject{Kind: 2, Brush: mfBrush{Color: rgb8Color(192, 192, 192)}}, true
	case 2:
		return mfObject{Kind: 2, Brush: mfBrush{Color: rgb8Color(128, 128, 128)}}, true
	case 3:
		return mfObject{Kind: 2, Brush: mfBrush{Color: rgb8Color(64, 64, 64)}}, true
	case 4:
		return mfObject{Kind: 2, Brush: mfBrush{Color: gfxgo.Black}}, true
	case 5:
		return mfObject{Kind: 2, Brush: mfBrush{Null: true}}, true
	case 6:
		return mfObject{Kind: 1, Pen: mfPen{Color: gfxgo.White, Width: 1, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound}}, true
	case 7:
		return mfObject{Kind: 1, Pen: mfPen{Color: gfxgo.Black, Width: 1, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound}}, true
	case 8:
		return mfObject{Kind: 1, Pen: mfPen{Null: true}}, true
	case 10, 11:
		return mfObject{Kind: 3, Font: mfFont{Family: "Courier New", Height: 12}}, true
	case 12, 13, 14, 16, 17:
		return mfObject{Kind: 3, Font: mfFont{Family: "Arial", Height: 12}}, true
	}
	return mfObject{}, false
}

// parseClassicEMFToSceneBudget 按共享表面预算解析增强经典EMF记录流并输出完整SceneElement切片
// 入参: data EMF文件原始字节流, headerBounds 文件头声明的逻辑边界矩形, targetW 目标绘制宽度, targetH 目标绘制高度, fonts 字体目录, budget 共享表面预算指针
// 返回: []SceneElement 归一化后的场景元素切片, bool 是否解析出有效元素
func parseClassicEMFToSceneBudget(data []byte, headerBounds gfxgo.Rect, targetW, targetH float64, fonts *fontCatalog, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	if budget == nil {
		budget = &mfSurfaceBudget{}
	}
	dc := mfDefaultDC()
	if !headerBounds.Empty() {
		dc.layoutMirrorX = headerBounds.Min.X + headerBounds.Max.X
	}
	var dcStack []mfDC
	objects := make(map[uint32]mfObject)
	var elems []SceneElement
	var pathBuilder gfxgo.PathBuilder
	inPath := false
	pathHasPt := false
	resolveEMFBrush := func(ih uint32) (mfBrush, bool) {
		var obj mfObject
		var ok bool
		if (ih & emfStockMask) != 0 {
			obj, ok = mfStockObject(ih & ^emfStockMask)
		} else {
			obj, ok = objects[ih]
		}
		if !ok || obj.Kind != 2 {
			return mfBrush{}, false
		}
		return obj.Brush, true
	}
	var appliedClips []mfClipItem
	var nextClipID uint64
	newClip := func(p gfxgo.Path, rule gfxgo.FillRule) mfClipItem {
		nextClipID++
		return mfClipItem{id: nextClipID, path: p, rule: rule}
	}
	popClipsTo := func(target int) {
		if target < 0 {
			target = 0
		}
		for len(appliedClips) > target {
			elems = append(elems, SceneElement{Kind: SceneElementClipPop})
			appliedClips = appliedClips[:len(appliedClips)-1]
		}
	}
	syncClips := func() {
		common := 0
		for common < len(appliedClips) && common < len(dc.clips) && appliedClips[common].id == dc.clips[common].id {
			common++
		}
		popClipsTo(common)
		for i := common; i < len(dc.clips); i++ {
			c := dc.clips[i]
			elems = append(elems, SceneElement{
				Kind: SceneElementClipPush,
				Clip: &SceneClip{Path: c.path, Rule: c.rule, Matrix: gfxgo.Identity()},
			})
			appliedClips = append(appliedClips, c)
		}
	}
	setClearClip := func() {
		dc.clips = nil
		dc.clipPath = gfxgo.Path{}
		dc.hasClip = false
		dc.clipEmpty = false
		dc.clipComplement = false
		syncClips()
	}
	setEmptyClip := func() {
		dc.clips = []mfClipItem{newClip(mfEmptyClipPath(), gfxgo.FillNonZero)}
		dc.clipPath = gfxgo.Path{}
		dc.hasClip = true
		dc.clipEmpty = true
		dc.clipComplement = false
		syncClips()
	}
	setFiniteClip := func(p gfxgo.Path, rule gfxgo.FillRule) {
		if p.Empty() {
			setEmptyClip()
			return
		}
		dc.clips = []mfClipItem{newClip(p, rule)}
		dc.clipPath = p
		dc.hasClip = true
		dc.clipEmpty = false
		dc.clipComplement = false
		syncClips()
	}
	setComplementClip := func(hole gfxgo.Path) {
		if hole.Empty() {
			setClearClip()
			return
		}
		comp := emfpComplementClipPath(hole)
		if comp.Empty() {
			setEmptyClip()
			return
		}
		dc.clips = []mfClipItem{newClip(comp, gfxgo.FillNonZero)}
		dc.clipPath = hole
		dc.hasClip = true
		dc.clipEmpty = false
		dc.clipComplement = true
		syncClips()
	}
	applyClip := func(clipPath gfxgo.Path, mode uint32) {
		if mode == emfClipCopy {
			if clipPath.Empty() {
				setClearClip()
				return
			}
			setFiniteClip(clipPath, dc.polyFillMode)
			return
		}
		if clipPath.Empty() {
			return
		}
		if !dc.hasClip {
			switch mode {
			case emfClipAnd:
				setFiniteClip(clipPath, dc.polyFillMode)
			case emfClipOr:
				return
			case emfClipDiff, emfClipXor:
				if !headerBounds.Empty() {
					var basePB gfxgo.PathBuilder
					basePB.AddRect(headerBounds)
					basePath := basePB.Build()
					if comb, err := gfxgo.Combine(basePath, clipPath, gfxgo.BoolSubtract, 0.25); err == nil {
						setFiniteClip(comb, gfxgo.FillNonZero)
						return
					}
					if comp := emfpComplementClipPath(clipPath); !comp.Empty() {
						dc.clips = []mfClipItem{newClip(basePath, gfxgo.FillNonZero), newClip(comp, gfxgo.FillNonZero)}
						dc.clipPath = gfxgo.Path{}
						dc.hasClip = true
						dc.clipEmpty = false
						dc.clipComplement = false
						syncClips()
					}
					return
				}
				setComplementClip(clipPath)
			}
			return
		}
		if dc.clipEmpty {
			if mode == emfClipOr || mode == emfClipXor {
				setFiniteClip(clipPath, dc.polyFillMode)
			}
			return
		}
		if dc.clipComplement {
			switch mode {
			case emfClipAnd:
				if comb, err := gfxgo.Combine(clipPath, dc.clipPath, gfxgo.BoolSubtract, 0.25); err == nil {
					setFiniteClip(comb, gfxgo.FillNonZero)
					return
				}
				next := make([]mfClipItem, len(dc.clips)+1)
				copy(next, dc.clips)
				next[len(dc.clips)] = newClip(clipPath, dc.polyFillMode)
				dc.clips = next
				dc.clipPath = gfxgo.Path{}
				dc.clipComplement = false
				syncClips()
			case emfClipOr:
				if comb, err := gfxgo.Combine(dc.clipPath, clipPath, gfxgo.BoolSubtract, 0.25); err == nil {
					setComplementClip(comb)
				}
			case emfClipDiff:
				if comb, err := gfxgo.Combine(dc.clipPath, clipPath, gfxgo.BoolUnion, 0.25); err == nil {
					setComplementClip(comb)
				} else if comp := emfpComplementClipPath(clipPath); !comp.Empty() {
					next := make([]mfClipItem, len(dc.clips)+1)
					copy(next, dc.clips)
					next[len(dc.clips)] = newClip(comp, gfxgo.FillNonZero)
					dc.clips = next
					dc.clipPath = gfxgo.Path{}
					dc.clipComplement = false
					syncClips()
				}
			case emfClipXor:
				if comb, err := gfxgo.Combine(dc.clipPath, clipPath, gfxgo.BoolXor, 0.25); err == nil {
					setComplementClip(comb)
				}
			}
			return
		}
		if mode == emfClipAnd {
			if !dc.clipPath.Empty() {
				if comb, err := gfxgo.Combine(dc.clipPath, clipPath, gfxgo.BoolIntersect, 0.25); err == nil {
					if comb.Empty() {
						setEmptyClip()
						return
					}
					next := make([]mfClipItem, len(dc.clips)+1)
					copy(next, dc.clips)
					next[len(dc.clips)] = newClip(clipPath, dc.polyFillMode)
					dc.clips = next
					dc.clipPath = comb
					syncClips()
					return
				}
			}
			next := make([]mfClipItem, len(dc.clips)+1)
			copy(next, dc.clips)
			next[len(dc.clips)] = newClip(clipPath, dc.polyFillMode)
			dc.clips = next
			dc.clipPath = gfxgo.Path{}
			syncClips()
			return
		}
		var op gfxgo.BoolOp
		switch mode {
		case emfClipOr:
			op = gfxgo.BoolUnion
		case emfClipXor:
			op = gfxgo.BoolXor
		case emfClipDiff:
			op = gfxgo.BoolSubtract
		default:
			return
		}
		baseClip := dc.clipPath
		if baseClip.Empty() && len(dc.clips) > 0 {
			acc := dc.clips[0].path
			okAcc := !acc.Empty()
			for i := 1; i < len(dc.clips) && okAcc; i++ {
				if comb, err := gfxgo.Combine(acc, dc.clips[i].path, gfxgo.BoolIntersect, 0.25); err == nil {
					acc = comb
				} else {
					okAcc = false
				}
			}
			if okAcc {
				if acc.Empty() {
					if mode == emfClipDiff {
						setEmptyClip()
						return
					}
					setFiniteClip(clipPath, dc.polyFillMode)
					return
				}
				baseClip = acc
			}
		}
		if !baseClip.Empty() {
			if comb, err := gfxgo.Combine(baseClip, clipPath, op, 0.25); err == nil {
				setFiniteClip(comb, gfxgo.FillNonZero)
				return
			}
		}
		if mode == emfClipDiff {
			if comp := emfpComplementClipPath(clipPath); !comp.Empty() {
				next := make([]mfClipItem, len(dc.clips)+1)
				copy(next, dc.clips)
				next[len(dc.clips)] = newClip(comp, gfxgo.FillNonZero)
				dc.clips = next
				dc.clipPath = gfxgo.Path{}
				syncClips()
			}
		}
	}
	emitShape := func(p gfxgo.Path, doFill, doStroke bool) {
		if p.Empty() {
			return
		}
		var fill ScenePaint
		if doFill && !dc.brush.Null {
			fill = dc.brushPaint()
		}
		var st *SceneStroke
		if doStroke && !dc.pen.Null {
			st = dc.strokeSpec()
		}
		if fill.Kind == ScenePaintNone && st == nil {
			return
		}
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     p,
				Fill:     fill,
				FillRule: dc.polyFillMode,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	readPts32 := func(rec []byte, off int, countU uint32) []gfxgo.Point {
		if countU == 0 || off < 0 || !mfArrayRangeInBounds(len(rec), uint64(off), uint64(countU), 8) {
			return nil
		}
		count := int(countU)
		pts := make([]gfxgo.Point, count)
		for i := 0; i < count; i++ {
			x := float64(int32(binary.LittleEndian.Uint32(rec[off+i*8 : off+i*8+4])))
			y := float64(int32(binary.LittleEndian.Uint32(rec[off+i*8+4 : off+i*8+8])))
			pts[i] = dc.mapPoint(x, y)
		}
		return pts
	}
	readPts16 := func(rec []byte, off int, countU uint32) []gfxgo.Point {
		if countU == 0 || off < 0 || !mfArrayRangeInBounds(len(rec), uint64(off), uint64(countU), 4) {
			return nil
		}
		count := int(countU)
		pts := make([]gfxgo.Point, count)
		for i := 0; i < count; i++ {
			x := float64(int16(binary.LittleEndian.Uint16(rec[off+i*4 : off+i*4+2])))
			y := float64(int16(binary.LittleEndian.Uint16(rec[off+i*4+2 : off+i*4+4])))
			pts[i] = dc.mapPoint(x, y)
		}
		return pts
	}
	pos := 0
	dataLen := uint64(len(data))
	for uint64(pos)+8 <= dataLen {
		recType := binary.LittleEndian.Uint32(data[pos : pos+4])
		recSizeU := uint64(binary.LittleEndian.Uint32(data[pos+4 : pos+8]))
		if recSizeU < 8 || recSizeU > dataLen-uint64(pos) {
			break
		}
		recSize := int(recSizeU)
		rec := data[pos : pos+recSize]
		pos += recSize
		switch recType {
		case emrEOF:
			pos = len(data)
		case emrSetMapMode:
			if len(rec) >= 12 {
				dc.applyMapMode(binary.LittleEndian.Uint32(rec[8:12]))
			}
		case emrSetLayout:
			if len(rec) >= 12 {
				dc.layoutRTL = (binary.LittleEndian.Uint32(rec[8:12]) & emfLayoutRTL) != 0
			}
		case emrSetBkMode:
			if len(rec) >= 12 {
				dc.bkMode = binary.LittleEndian.Uint32(rec[8:12])
			}
		case emrSetBkColor:
			if len(rec) >= 12 {
				dc.bkColor = gdiColorRef(binary.LittleEndian.Uint32(rec[8:12]))
			}
		case emrSetTextColor:
			if len(rec) >= 12 {
				dc.textColor = gdiColorRef(binary.LittleEndian.Uint32(rec[8:12]))
			}
		case emrSetTextAlign:
			if len(rec) >= 12 {
				dc.textAlign = binary.LittleEndian.Uint32(rec[8:12])
			}
		case emrSetArcDirection:
			if len(rec) >= 12 {
				dc.arcDirCW = binary.LittleEndian.Uint32(rec[8:12]) == 2
			}
		case emrSetMiterLimit:
			if len(rec) >= 12 {
				if ml, ok := readF32LEChecked(rec[8:12]); ok && ml > 0 {
					dc.miterLimit = ml
				}
			}
		case emrSetWindowExtEx:
			if len(rec) >= 16 {
				dc.winExtX = float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				dc.winExtY = float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				dc.hasWinExt = dc.winExtX != 0 && dc.winExtY != 0
			}
		case emrSetWindowOrgEx:
			if len(rec) >= 16 {
				dc.winOrgX = float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				dc.winOrgY = float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
			}
		case emrSetViewportExtEx:
			if len(rec) >= 16 {
				dc.vpExtX = float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				dc.vpExtY = float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				dc.hasVpExt = dc.vpExtX != 0 && dc.vpExtY != 0
			}
		case emrSetViewportOrgEx:
			if len(rec) >= 16 {
				dc.vpOrgX = float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				dc.vpOrgY = float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
			}
		case emrScaleWindowExtEx:
			if len(rec) >= 24 && dc.hasWinExt {
				xn := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				xd := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				yn := float64(int32(binary.LittleEndian.Uint32(rec[16:20])))
				yd := float64(int32(binary.LittleEndian.Uint32(rec[20:24])))
				if xd != 0 && xn != 0 {
					nx := dc.winExtX * xn / xd
					if !math.IsNaN(nx) && !math.IsInf(nx, 0) && math.Abs(nx) >= 1e-12 {
						dc.winExtX = nx
					}
				}
				if yd != 0 && yn != 0 {
					ny := dc.winExtY * yn / yd
					if !math.IsNaN(ny) && !math.IsInf(ny, 0) && math.Abs(ny) >= 1e-12 {
						dc.winExtY = ny
					}
				}
				dc.hasWinExt = math.Abs(dc.winExtX) >= 1e-12 && math.Abs(dc.winExtY) >= 1e-12 && !math.IsNaN(dc.winExtX) && !math.IsInf(dc.winExtX, 0) && !math.IsNaN(dc.winExtY) && !math.IsInf(dc.winExtY, 0)
			}
		case emrScaleViewportExtEx:
			if len(rec) >= 24 && dc.hasVpExt {
				xn := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				xd := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				yn := float64(int32(binary.LittleEndian.Uint32(rec[16:20])))
				yd := float64(int32(binary.LittleEndian.Uint32(rec[20:24])))
				if xd != 0 && xn != 0 {
					nx := dc.vpExtX * xn / xd
					if !math.IsNaN(nx) && !math.IsInf(nx, 0) && math.Abs(nx) >= 1e-12 {
						dc.vpExtX = nx
					}
				}
				if yd != 0 && yn != 0 {
					ny := dc.vpExtY * yn / yd
					if !math.IsNaN(ny) && !math.IsInf(ny, 0) && math.Abs(ny) >= 1e-12 {
						dc.vpExtY = ny
					}
				}
				dc.hasVpExt = math.Abs(dc.vpExtX) >= 1e-12 && math.Abs(dc.vpExtY) >= 1e-12 && !math.IsNaN(dc.vpExtX) && !math.IsInf(dc.vpExtX, 0) && !math.IsNaN(dc.vpExtY) && !math.IsInf(dc.vpExtY, 0)
			}
		case emrSetWorldTransform:
			if len(rec) >= 32 {
				if m, ok := readEMFXFormChecked(rec[8:32]); ok {
					dc.world = m
				}
			}
		case emrModifyWorldTransform:
			if len(rec) >= 36 {
				mode := binary.LittleEndian.Uint32(rec[32:36])
				if mode == emfMwtIdentity {
					dc.world = gfxgo.Identity()
				} else if m, ok := readEMFXFormChecked(rec[8:32]); ok {
					var next gfxgo.Matrix
					switch mode {
					case emfMwtLeftMultiply:
						next = dc.world.Mul(m)
						if mfMatrixFinite(next) {
							dc.world = next
						}
					case emfMwtRightMultiply:
						next = m.Mul(dc.world)
						if mfMatrixFinite(next) {
							dc.world = next
						}
					}
				}
			}
		case emrSetPolyFillMode:
			if len(rec) >= 12 {
				if binary.LittleEndian.Uint32(rec[8:12]) == 2 {
					dc.polyFillMode = gfxgo.FillNonZero
				} else {
					dc.polyFillMode = gfxgo.FillEvenOdd
				}
			}
		case emrSaveDC:
			dcStack = append(dcStack, dc)
		case emrRestoreDC:
			if len(rec) >= 12 && len(dcStack) > 0 {
				rel := int(int32(binary.LittleEndian.Uint32(rec[8:12])))
				idx := -1
				if rel < 0 {
					idx = len(dcStack) + rel
				} else if rel > 0 {
					idx = rel - 1
				}
				if idx >= 0 && idx < len(dcStack) {
					dc = dcStack[idx]
					dcStack = dcStack[:idx]
					syncClips()
				}
			}
		case emrIntersectClipRect:
			if len(rec) >= 24 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[8:12]))), float64(int32(binary.LittleEndian.Uint32(rec[12:16]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))), float64(int32(binary.LittleEndian.Uint32(rec[20:24]))))
				var pb gfxgo.PathBuilder
				pb.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				applyClip(pb.Build(), emfClipAnd)
			}
		case emrExcludeClipRect:
			if len(rec) >= 24 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[8:12]))), float64(int32(binary.LittleEndian.Uint32(rec[12:16]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))), float64(int32(binary.LittleEndian.Uint32(rec[20:24]))))
				var pb gfxgo.PathBuilder
				pb.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				applyClip(pb.Build(), emfClipDiff)
			}
		case emrOffsetClipRgn:
			if len(rec) >= 16 && dc.hasClip && !dc.clipEmpty {
				sx, sy := dc.scaleFactors()
				dx := float64(int32(binary.LittleEndian.Uint32(rec[8:12]))) * sx
				dy := float64(int32(binary.LittleEndian.Uint32(rec[12:16]))) * sy
				tm := gfxgo.Translate(dx, dy)
				if !dc.clipPath.Empty() {
					dc.clipPath = dc.clipPath.Transform(tm)
				}
				if dc.clipComplement {
					setComplementClip(dc.clipPath)
				} else if len(dc.clips) > 0 {
					moved := make([]mfClipItem, len(dc.clips))
					for i, c := range dc.clips {
						moved[i] = newClip(c.path.Transform(tm), c.rule)
					}
					dc.clips = moved
					syncClips()
				}
			}
		case emrSelectClipPath:
			if len(rec) >= 12 {
				mode := binary.LittleEndian.Uint32(rec[8:12])
				applyClip(pathBuilder.BuildAndReset(), mode)
				pathHasPt = false
			}
		case emrExtSelectClipRgn:
			if len(rec) >= 16 {
				rgnSizeU := uint64(binary.LittleEndian.Uint32(rec[8:12]))
				mode := binary.LittleEndian.Uint32(rec[12:16])
				if rgnSizeU == 0 && mode == emfClipCopy {
					applyClip(gfxgo.Path{}, emfClipCopy)
				} else if rgnSizeU >= 32 && mfRangeInBounds(len(rec), 16, rgnSizeU) {
					applyClip(parseEMFRgnDataPath(rec[16:16+int(rgnSizeU)]), mode)
				}
			}
		case emrFillRgn:
			if len(rec) >= 32 {
				rgnSizeU := uint64(binary.LittleEndian.Uint32(rec[24:28]))
				ihBrush := binary.LittleEndian.Uint32(rec[28:32])
				if rgnSizeU >= 32 && mfRangeInBounds(len(rec), 32, rgnSizeU) {
					if rPath := parseEMFRgnDataPath(rec[32 : 32+int(rgnSizeU)]); !rPath.Empty() {
						if br, ok := resolveEMFBrush(ihBrush); ok && !br.Null {
							tmpDC := dc
							tmpDC.brush = br
							if paint := tmpDC.brushPaint(); paint.Kind != ScenePaintNone {
								elems = append(elems, SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{Path: rPath, Fill: paint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
								})
							}
						}
					}
				}
			}
		case emrFrameRgn:
			if len(rec) >= 40 {
				rgnSizeU := uint64(binary.LittleEndian.Uint32(rec[24:28]))
				ihBrush := binary.LittleEndian.Uint32(rec[28:32])
				swX := math.Abs(float64(int32(binary.LittleEndian.Uint32(rec[32:36]))))
				swY := math.Abs(float64(int32(binary.LittleEndian.Uint32(rec[36:40]))))
				if rgnSizeU >= 32 && mfRangeInBounds(len(rec), 40, rgnSizeU) {
					if rPath := parseEMFRgnDataPath(rec[40 : 40+int(rgnSizeU)]); !rPath.Empty() {
						if br, ok := resolveEMFBrush(ihBrush); ok && !br.Null {
							tmpDC := dc
							tmpDC.brush = br
							if paint := tmpDC.brushPaint(); paint.Kind != ScenePaintNone {
								w := math.Max(0.5*(swX+swY), 1.0)
								elems = append(elems, SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path:     rPath,
										FillRule: gfxgo.FillNonZero,
										Stroke:   &SceneStroke{Paint: paint, Width: w, Cap: gfxgo.CapSquare, Join: gfxgo.JoinMiter, MiterLimit: dc.miterLimit},
										Matrix:   gfxgo.Identity(),
										Opacity:  1,
									},
								})
							}
						}
					}
				}
			}
		case emrPaintRgn:
			if len(rec) >= 28 {
				rgnSizeU := uint64(binary.LittleEndian.Uint32(rec[24:28]))
				if rgnSizeU >= 32 && mfRangeInBounds(len(rec), 28, rgnSizeU) {
					if rPath := parseEMFRgnDataPath(rec[28 : 28+int(rgnSizeU)]); !rPath.Empty() {
						emitShape(rPath, true, false)
					}
				}
			}
		case emrCreateMonoBrush:
			if len(rec) >= 32 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				bmiRaw, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[16:20]), binary.LittleEndian.Uint32(rec[20:24]))
				bitsRaw, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[24:28]), binary.LittleEndian.Uint32(rec[28:32]))
				if ok1 && ok2 {
					bmi := bytes.Clone(bmiRaw)
					bits := bytes.Clone(bitsRaw)
					if bmp, ok := buildMonoBrushBMP(bmi, bits, dc.textColor, dc.bkColor); ok {
						objects[ih] = mfObject{
							Kind: 2,
							Brush: mfBrush{
								PatternImg:  bmp,
								PatternFmt:  "bmp",
								MonoPattern: true,
								MonoBMI:     bmi,
								MonoBits:    bits,
							},
						}
					}
				}
			}
		case emrCreateDIBPatternBrushPt:
			if len(rec) >= 32 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				bmiRaw, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[16:20]), binary.LittleEndian.Uint32(rec[20:24]))
				bitsRaw, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[24:28]), binary.LittleEndian.Uint32(rec[28:32]))
				if ok1 && ok2 {
					if imgData, imgFmt, ok := dibToImageBytes(bmiRaw, bitsRaw); ok {
						objects[ih] = mfObject{
							Kind:  2,
							Brush: mfBrush{PatternImg: imgData, PatternFmt: imgFmt},
						}
					}
				}
			}
		case emrCreatePen:
			if len(rec) >= 28 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				style := binary.LittleEndian.Uint32(rec[12:16])
				pw := math.Abs(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))))
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[24:28]))
				objects[ih] = mfObject{
					Kind: 1,
					Pen: mfPen{
						Null:   (style & emfPenStyleMask) == emfPenNull,
						Color:  col,
						Width:  math.Max(pw, 1.0),
						Cap:    gfxgo.CapRound,
						Join:   gfxgo.JoinRound,
						Dashes: gdiPenDashes(style, pw),
					},
				}
			}
		case emrExtCreatePen:
			if len(rec) >= 48 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				style := binary.LittleEndian.Uint32(rec[28:32])
				pw := float64(binary.LittleEndian.Uint32(rec[32:36]))
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[40:44]))
				penCap := gfxgo.CapRound
				switch style & 0x00000F00 {
				case 0x00000100:
					penCap = gfxgo.CapSquare
				case 0x00000200:
					penCap = gfxgo.CapButt
				}
				penJoin := gfxgo.JoinRound
				switch style & 0x0000F000 {
				case 0x00001000:
					penJoin = gfxgo.JoinBevel
				case 0x00002000:
					penJoin = gfxgo.JoinMiter
				}
				var dashes []float64
				if len(rec) >= 52 {
					cStyleU := uint64(binary.LittleEndian.Uint32(rec[48:52]))
					if (style&emfPenStyleMask) == 7 && cStyleU > 0 && mfArrayRangeInBounds(len(rec), 52, cStyleU, 4) {
						cStyle := int(cStyleU)
						dashes = make([]float64, cStyle)
						for i := 0; i < cStyle; i++ {
							dashes[i] = math.Max(float64(binary.LittleEndian.Uint32(rec[52+i*4:56+i*4])), 0.5)
						}
					}
				}
				if len(dashes) == 0 {
					dashes = gdiPenDashes(style, pw)
				}
				objects[ih] = mfObject{
					Kind: 1,
					Pen: mfPen{
						Null:      (style & emfPenStyleMask) == emfPenNull,
						Color:     col,
						Width:     math.Max(pw, 1.0),
						Cap:       penCap,
						Join:      penJoin,
						Dashes:    dashes,
						Geometric: (style & 0x00010000) != 0,
					},
				}
			}
		case emrCreateBrushIndirect:
			if len(rec) >= 24 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				style := binary.LittleEndian.Uint32(rec[12:16])
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[16:20]))
				hatch := binary.LittleEndian.Uint32(rec[20:24])
				objects[ih] = mfObject{
					Kind: 2,
					Brush: mfBrush{
						Null:    style == emfBrushNull,
						Color:   col,
						Hatched: style == emfBrushHatched,
						Hatch:   hatch,
					},
				}
			}
		case emrExtCreateFontIndirectW:
			if len(rec) >= 104 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				lf := rec[12:]
				lfH := math.Abs(float64(int32(binary.LittleEndian.Uint32(lf[0:4]))))
				lfEsc := float64(int32(binary.LittleEndian.Uint32(lf[8:12]))) / 10.0
				lfWeight := int32(binary.LittleEndian.Uint32(lf[16:20]))
				lfItalic := lf[20] != 0
				lfUnderline := lf[21] != 0
				lfStrike := lf[22] != 0
				faceEnd := min(len(lf), 28+64)
				fam := decodeUTF16LE(lf[28:faceEnd])
				if fam == "" {
					fam = "Arial"
				}
				if lfH <= 0 {
					lfH = 12
				}
				objects[ih] = mfObject{
					Kind: 3,
					Font: mfFont{
						Family:     fam,
						Height:     lfH,
						Escapement: lfEsc,
						Bold:       lfWeight >= 700,
						Italic:     lfItalic,
						Underline:  lfUnderline,
						Strikeout:  lfStrike,
					},
				}
			}
		case emrSelectObject:
			if len(rec) >= 12 {
				ih := binary.LittleEndian.Uint32(rec[8:12])
				var obj mfObject
				var ok bool
				if (ih & emfStockMask) != 0 {
					obj, ok = mfStockObject(ih & ^emfStockMask)
				} else {
					obj, ok = objects[ih]
				}
				if ok {
					switch obj.Kind {
					case 1:
						dc.pen = obj.Pen
					case 2:
						dc.brush = obj.Brush
					case 3:
						dc.font = obj.Font
					}
				}
			}
		case emrDeleteObject:
			if len(rec) >= 12 {
				delete(objects, binary.LittleEndian.Uint32(rec[8:12]))
			}
		case emrBeginPath:
			pathBuilder.Reset()
			inPath = true
			pathHasPt = false
		case emrEndPath:
			inPath = false
		case emrCloseFigure:
			if inPath {
				pathBuilder.Close()
			}
		case emrFillPath:
			emitShape(pathBuilder.BuildAndReset(), true, false)
			pathHasPt = false
		case emrStrokePath:
			emitShape(pathBuilder.BuildAndReset(), false, true)
			pathHasPt = false
		case emrStrokeAndFillPath:
			emitShape(pathBuilder.BuildAndReset(), true, true)
			pathHasPt = false
		case emrAbortPath:
			pathBuilder.Reset()
			inPath = false
			pathHasPt = false
		case emrFlattenPath:
			if cur := pathBuilder.BuildAndReset(); !cur.Empty() {
				pathBuilder.AddPath(cur.Flatten(0.5), gfxgo.Identity())
				pathHasPt = true
			}
		case emrWidenPath:
			if cur := pathBuilder.BuildAndReset(); !cur.Empty() {
				if st := dc.strokeSpec(); st != nil {
					ml := st.MiterLimit
					style := gfxgo.StrokeStyle{
						Width:      st.Width,
						MiterLimit: &ml,
						Cap:        st.Cap,
						Join:       st.Join,
						Dashes:     st.Dash,
						Tolerance:  0.25,
					}
					if widened, err := gfxgo.StrokePath(cur, style); err == nil && !widened.Empty() {
						pathBuilder.AddPath(widened, gfxgo.Identity())
						pathHasPt = true
					} else {
						pathBuilder.AddPath(cur, gfxgo.Identity())
						pathHasPt = true
					}
				} else {
					pathBuilder.AddPath(cur, gfxgo.Identity())
					pathHasPt = true
				}
			}
		case emrExtFloodFill:
			if len(rec) >= 24 && !dc.brush.Null {
				sx := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				sy := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[16:20]))
				mode := binary.LittleEndian.Uint32(rec[20:24])
				if fillPaint := dc.brushPaint(); fillPaint.Kind != ScenePaintNone {
					if ffElem, ok := applyMetafileFloodFillBudget(elems, dc.mapPoint(sx, sy), col, mode, fillPaint, headerBounds, dc.bkColor, fonts, budget); ok {
						elems = append(elems, ffElem)
					}
				}
			}
		case emrMoveToEx:
			if len(rec) >= 16 {
				dc.curX = float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				dc.curY = float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				if inPath {
					pathBuilder.MoveTo(dc.mapPoint(dc.curX, dc.curY))
					pathHasPt = true
				}
			}
		case emrLineTo:
			if len(rec) >= 16 {
				nx := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				ny := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				p0 := dc.mapPoint(dc.curX, dc.curY)
				p1 := dc.mapPoint(nx, ny)
				dc.curX, dc.curY = nx, ny
				if inPath {
					if !pathHasPt {
						pathBuilder.MoveTo(p0)
						pathHasPt = true
					}
					pathBuilder.LineTo(p1)
				} else {
					var pb gfxgo.PathBuilder
					pb.MoveTo(p0)
					pb.LineTo(p1)
					emitShape(pb.Build(), false, true)
				}
			}
		case emrRectangle:
			if len(rec) >= 24 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[8:12]))), float64(int32(binary.LittleEndian.Uint32(rec[12:16]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))), float64(int32(binary.LittleEndian.Uint32(rec[20:24]))))
				r := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				if inPath {
					pathBuilder.AddRect(r)
				} else {
					var pb gfxgo.PathBuilder
					pb.AddRect(r)
					emitShape(pb.Build(), true, true)
				}
			}
		case emrEllipse:
			if len(rec) >= 24 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[8:12]))), float64(int32(binary.LittleEndian.Uint32(rec[12:16]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))), float64(int32(binary.LittleEndian.Uint32(rec[20:24]))))
				r := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				if inPath {
					pathBuilder.AddEllipse(r.Center(), r.Width()*0.5, r.Height()*0.5)
				} else {
					var pb gfxgo.PathBuilder
					pb.AddEllipse(r.Center(), r.Width()*0.5, r.Height()*0.5)
					emitShape(pb.Build(), true, true)
				}
			}
		case emrRoundRect:
			if len(rec) >= 32 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[8:12]))), float64(int32(binary.LittleEndian.Uint32(rec[12:16]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))), float64(int32(binary.LittleEndian.Uint32(rec[20:24]))))
				cw := math.Abs(float64(int32(binary.LittleEndian.Uint32(rec[24:28]))))
				ch := math.Abs(float64(int32(binary.LittleEndian.Uint32(rec[28:32]))))
				r := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				sx, sy := dc.scaleFactors()
				rx, ry := cw*sx*0.5, ch*sy*0.5
				if inPath {
					pathBuilder.AddRoundRect(r, rx, ry)
				} else {
					var pb gfxgo.PathBuilder
					pb.AddRoundRect(r, rx, ry)
					emitShape(pb.Build(), true, true)
				}
			}
		case emrArc, emrArcTo, emrChord, emrPie:
			if len(rec) >= 40 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[8:12]))), float64(int32(binary.LittleEndian.Uint32(rec[12:16]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[16:20]))), float64(int32(binary.LittleEndian.Uint32(rec[20:24]))))
				sr := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[24:28]))), float64(int32(binary.LittleEndian.Uint32(rec[28:32]))))
				er := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[32:36]))), float64(int32(binary.LittleEndian.Uint32(rec[36:40]))))
				rect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var mode uint8
				doFill := false
				if recType == emrChord {
					mode = 1
					doFill = true
				} else if recType == emrPie {
					mode = 2
					doFill = true
				}
				if inPath {
					if recType == emrArcTo {
						if !pathHasPt {
							pathBuilder.MoveTo(dc.mapPoint(dc.curX, dc.curY))
						}
						if _, ok := appendGDIArcToBuilder(&pathBuilder, rect, sr, er, dc.arcDirCW, mode, false); ok {
							pathHasPt = true
						}
					} else if _, ok := appendGDIArcToBuilder(&pathBuilder, rect, sr, er, dc.arcDirCW, mode, true); ok {
						pathHasPt = true
					}
				} else {
					var pb gfxgo.PathBuilder
					if recType == emrArcTo {
						pb.MoveTo(dc.mapPoint(dc.curX, dc.curY))
						appendGDIArcToBuilder(&pb, rect, sr, er, dc.arcDirCW, mode, false)
					} else {
						appendGDIArcToBuilder(&pb, rect, sr, er, dc.arcDirCW, mode, true)
					}
					emitShape(pb.Build(), doFill, true)
				}
				if recType == emrArcTo {
					lx0 := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
					ly0 := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
					lx1 := float64(int32(binary.LittleEndian.Uint32(rec[16:20])))
					ly1 := float64(int32(binary.LittleEndian.Uint32(rec[20:24])))
					lex := float64(int32(binary.LittleEndian.Uint32(rec[32:36])))
					ley := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
					lcx, lcy := 0.5*(lx0+lx1), 0.5*(ly0+ly1)
					lrx, lry := 0.5*math.Abs(lx1-lx0), 0.5*math.Abs(ly1-ly0)
					if lrx > 1e-6 && lry > 1e-6 {
						ang := math.Atan2((ley-lcy)/lry, (lex-lcx)/lrx)
						dc.curX = lcx + lrx*math.Cos(ang)
						dc.curY = lcy + lry*math.Sin(ang)
					}
				}
			}
		case emrAngleArc:
			if len(rec) >= 28 {
				cx := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				cy := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				rad := float64(binary.LittleEndian.Uint32(rec[16:20]))
				startDeg, okStart := readF32LEChecked(rec[20:24])
				sweepDeg, okSweep := readF32LEChecked(rec[24:28])
				if !okStart || !okSweep || !isFiniteFloat(startDeg+sweepDeg) {
					continue
				}
				p0 := dc.mapPoint(cx-rad, cy-rad)
				p1 := dc.mapPoint(cx+rad, cy+rad)
				rect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				endRad := -(startDeg + sweepDeg) * math.Pi / 180.0
				if inPath {
					if !pathHasPt {
						pathBuilder.MoveTo(dc.mapPoint(dc.curX, dc.curY))
					}
					appendGDIPlusArcToBuilderEx(&pathBuilder, rect, -startDeg, -sweepDeg, false, false)
					pathHasPt = true
				} else {
					var pb gfxgo.PathBuilder
					pb.MoveTo(dc.mapPoint(dc.curX, dc.curY))
					appendGDIPlusArcToBuilderEx(&pb, rect, -startDeg, -sweepDeg, false, false)
					emitShape(pb.Build(), false, true)
				}
				nx := cx + rad*math.Cos(-endRad)
				ny := cy - rad*math.Sin(-endRad)
				if isFiniteFloat(nx) && isFiniteFloat(ny) {
					dc.curX = nx
					dc.curY = ny
				}
			}
		case emrPolygon, emrPolygon16:
			if len(rec) >= 28 {
				cntU := binary.LittleEndian.Uint32(rec[24:28])
				var pts []gfxgo.Point
				if recType == emrPolygon {
					pts = readPts32(rec, 28, cntU)
				} else {
					pts = readPts16(rec, 28, cntU)
				}
				if len(pts) >= 2 {
					if inPath {
						appendPolygonToBuilder(&pathBuilder, pts, true)
					} else {
						var pb gfxgo.PathBuilder
						appendPolygonToBuilder(&pb, pts, true)
						emitShape(pb.Build(), true, true)
					}
				}
			}
		case emrPolyline, emrPolyline16:
			if len(rec) >= 28 {
				cntU := binary.LittleEndian.Uint32(rec[24:28])
				var pts []gfxgo.Point
				if recType == emrPolyline {
					pts = readPts32(rec, 28, cntU)
				} else {
					pts = readPts16(rec, 28, cntU)
				}
				if len(pts) >= 2 {
					if inPath {
						appendPolygonToBuilder(&pathBuilder, pts, false)
					} else {
						var pb gfxgo.PathBuilder
						appendPolygonToBuilder(&pb, pts, false)
						emitShape(pb.Build(), false, true)
					}
				}
			}
		case emrPolylineTo, emrPolylineTo16:
			if len(rec) >= 28 {
				cntU := binary.LittleEndian.Uint32(rec[24:28])
				var pts []gfxgo.Point
				if recType == emrPolylineTo {
					pts = readPts32(rec, 28, cntU)
				} else {
					pts = readPts16(rec, 28, cntU)
				}
				if len(pts) >= 1 {
					if inPath {
						if !pathHasPt {
							pathBuilder.MoveTo(dc.mapPoint(dc.curX, dc.curY))
							pathHasPt = true
						}
						for _, pt := range pts {
							pathBuilder.LineTo(pt)
						}
					} else {
						var pb gfxgo.PathBuilder
						pb.MoveTo(dc.mapPoint(dc.curX, dc.curY))
						for _, pt := range pts {
							pb.LineTo(pt)
						}
						emitShape(pb.Build(), false, true)
					}
					cnt := len(pts)
					if recType == emrPolylineTo && mfArrayRangeInBounds(len(rec), 28, uint64(cnt), 8) {
						last := 28 + (cnt-1)*8
						dc.curX = float64(int32(binary.LittleEndian.Uint32(rec[last : last+4])))
						dc.curY = float64(int32(binary.LittleEndian.Uint32(rec[last+4 : last+8])))
					} else if recType == emrPolylineTo16 && mfArrayRangeInBounds(len(rec), 28, uint64(cnt), 4) {
						last := 28 + (cnt-1)*4
						dc.curX = float64(int16(binary.LittleEndian.Uint16(rec[last : last+2])))
						dc.curY = float64(int16(binary.LittleEndian.Uint16(rec[last+2 : last+4])))
					}
				}
			}
		case emrPolyBezier, emrPolyBezier16:
			if len(rec) >= 28 {
				cntU := binary.LittleEndian.Uint32(rec[24:28])
				var pts []gfxgo.Point
				if recType == emrPolyBezier {
					pts = readPts32(rec, 28, cntU)
				} else {
					pts = readPts16(rec, 28, cntU)
				}
				if len(pts) >= 4 {
					if inPath {
						appendPolyBezierToBuilder(&pathBuilder, pts, true)
					} else {
						var pb gfxgo.PathBuilder
						appendPolyBezierToBuilder(&pb, pts, true)
						emitShape(pb.Build(), false, true)
					}
				}
			}
		case emrPolyBezierTo, emrPolyBezierTo16:
			if len(rec) >= 28 {
				cntU := binary.LittleEndian.Uint32(rec[24:28])
				var pts []gfxgo.Point
				if recType == emrPolyBezierTo {
					pts = readPts32(rec, 28, cntU)
				} else {
					pts = readPts16(rec, 28, cntU)
				}
				if len(pts) >= 3 {
					if inPath {
						if !pathHasPt {
							pathBuilder.MoveTo(dc.mapPoint(dc.curX, dc.curY))
							pathHasPt = true
						}
						appendPolyBezierToBuilder(&pathBuilder, pts, false)
					} else {
						var pb gfxgo.PathBuilder
						pb.MoveTo(dc.mapPoint(dc.curX, dc.curY))
						appendPolyBezierToBuilder(&pb, pts, false)
						emitShape(pb.Build(), false, true)
					}
					cnt := len(pts)
					if recType == emrPolyBezierTo && mfArrayRangeInBounds(len(rec), 28, uint64(cnt), 8) {
						last := 28 + (cnt-1)*8
						dc.curX = float64(int32(binary.LittleEndian.Uint32(rec[last : last+4])))
						dc.curY = float64(int32(binary.LittleEndian.Uint32(rec[last+4 : last+8])))
					} else if recType == emrPolyBezierTo16 && mfArrayRangeInBounds(len(rec), 28, uint64(cnt), 4) {
						last := 28 + (cnt-1)*4
						dc.curX = float64(int16(binary.LittleEndian.Uint16(rec[last : last+2])))
						dc.curY = float64(int16(binary.LittleEndian.Uint16(rec[last+2 : last+4])))
					}
				}
			}
		case emrPolyDraw, emrPolyDraw16:
			if len(rec) >= 28 {
				cntU := binary.LittleEndian.Uint32(rec[24:28])
				var pts []gfxgo.Point
				var typeOffU uint64
				if recType == emrPolyDraw {
					pts = readPts32(rec, 28, cntU)
					typeOffU = 28 + uint64(len(pts))*8
				} else {
					pts = readPts16(rec, 28, cntU)
					typeOffU = 28 + uint64(len(pts))*4
				}
				if uint64(len(pts)) == uint64(cntU) && len(pts) > 0 && mfRangeInBounds(len(rec), typeOffU, uint64(len(pts))) {
					cnt := len(pts)
					typeOff := int(typeOffU)
					types := rec[typeOff : typeOff+cnt]
					var pb gfxgo.PathBuilder
					target := &pb
					if inPath {
						target = &pathBuilder
					}
					for i := 0; i < cnt; {
						tb := types[i]
						kind := tb & 0x06
						switch kind {
						case emfPtMoveTo:
							target.MoveTo(pts[i])
							i++
						case emfPtLineTo:
							target.LineTo(pts[i])
							if tb&emfPtCloseFigure != 0 {
								target.Close()
							}
							i++
						case emfPtBezierTo:
							if i+2 < cnt {
								target.CubicTo(pts[i], pts[i+1], pts[i+2])
								if types[i+2]&emfPtCloseFigure != 0 {
									target.Close()
								}
								i += 3
							} else {
								i++
							}
						default:
							i++
						}
					}
					if !inPath {
						emitShape(pb.Build(), false, true)
					} else {
						pathHasPt = true
					}
				}
			}
		case emrPolyPolygon, emrPolyPolygon16, emrPolyPolyline, emrPolyPolyline16:
			if len(rec) >= 32 {
				nPolysU := uint64(binary.LittleEndian.Uint32(rec[24:28]))
				totalPtsU := binary.LittleEndian.Uint32(rec[28:32])
				if nPolysU > 0 && mfArrayRangeInBounds(len(rec), 32, nPolysU, 4) {
					nPolys := int(nPolysU)
					ptOff := 32 + nPolys*4
					var allPts []gfxgo.Point
					is16 := recType == emrPolyPolygon16 || recType == emrPolyPolyline16
					isClosed := recType == emrPolyPolygon || recType == emrPolyPolygon16
					if is16 {
						allPts = readPts16(rec, ptOff, totalPtsU)
					} else {
						allPts = readPts32(rec, ptOff, totalPtsU)
					}
					if len(allPts) > 0 {
						var pb gfxgo.PathBuilder
						target := &pb
						if inPath {
							target = &pathBuilder
						}
						idx := 0
						for i := 0; i < nPolys && idx < len(allPts); i++ {
							cU := uint64(binary.LittleEndian.Uint32(rec[32+i*4 : 36+i*4]))
							if cU > uint64(len(allPts)-idx) {
								break
							}
							c := int(cU)
							if c > 0 {
								appendPolygonToBuilder(target, allPts[idx:idx+c], isClosed)
							}
							idx += c
						}
						if !inPath {
							emitShape(pb.Build(), isClosed, true)
						}
					}
				}
			}
		case emrExtTextOutW, emrExtTextOutA:
			if len(rec) >= 76 {
				refX := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
				refY := float64(int32(binary.LittleEndian.Uint32(rec[40:44])))
				nCharsU := uint64(binary.LittleEndian.Uint32(rec[44:48]))
				offStrU := uint64(binary.LittleEndian.Uint32(rec[48:52]))
				fOpts := binary.LittleEndian.Uint32(rec[52:56])
				rclX0 := float64(int32(binary.LittleEndian.Uint32(rec[56:60])))
				rclY0 := float64(int32(binary.LittleEndian.Uint32(rec[60:64])))
				rclX1 := float64(int32(binary.LittleEndian.Uint32(rec[64:68])))
				rclY1 := float64(int32(binary.LittleEndian.Uint32(rec[68:72])))
				offDxU := uint64(binary.LittleEndian.Uint32(rec[72:76]))
				if dc.textAlign&emfTextAlignUpdateCP != 0 {
					refX, refY = dc.curX, dc.curY
				}
				var clipRect gfxgo.Rect
				hasRcl := rclX1 > rclX0 && rclY1 > rclY0
				if hasRcl {
					cp0 := dc.mapPoint(rclX0, rclY0)
					cp1 := dc.mapPoint(rclX1, rclY1)
					clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
				}
				if fOpts&emfEtoOpaque != 0 && hasRcl {
					var pb gfxgo.PathBuilder
					pb.AddRect(clipRect)
					elems = append(elems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(dc.bkColor), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
				var st *SceneText
				sx, sy := dc.scaleFactors()
				var dxArr []float64
				if offDxU > 0 && nCharsU > 0 && mfArrayRangeInBounds(len(rec), offDxU, nCharsU, 4) {
					offDx := int(offDxU)
					nChars := int(nCharsU)
					dxArr = make([]float64, nChars)
					for i := 0; i < nChars; i++ {
						dxArr[i] = float64(int32(binary.LittleEndian.Uint32(rec[offDx+i*4:offDx+i*4+4]))) * sx
					}
				}
				if nCharsU > 0 && offStrU > 0 && offStrU < uint64(len(rec)) {
					offStr := int(offStrU)
					if fOpts&emfEtoGlyphIndex != 0 {
						if recType == emrExtTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
							nChars := int(nCharsU)
							gids := make([]uint16, nChars)
							for i := 0; i < nChars; i++ {
								gids[i] = binary.LittleEndian.Uint16(rec[offStr+i*2 : offStr+i*2+2])
							}
							st = dc.buildGDIGlyphIndexText(fonts, dc.mapPoint(refX, refY), sy, gids, dxArr)
						}
					} else {
						var text string
						if recType == emrExtTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
							nChars := int(nCharsU)
							text = decodeUTF16LEExact(rec[offStr:offStr+nChars*2], nChars)
						} else if recType == emrExtTextOutA && mfRangeInBounds(len(rec), offStrU, nCharsU) {
							nChars := int(nCharsU)
							text = decodeANSIString(rec[offStr : offStr+nChars])
						}
						if text != "" {
							st = dc.buildGDITextElement(fonts, refX, refY, sy, text, dxArr)
						}
					}
				}
				if st != nil {
					if fOpts&emfEtoClipped != 0 && hasRcl {
						var cpb gfxgo.PathBuilder
						cpb.AddRect(clipRect)
						elems = append(elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}})
						elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
						elems = append(elems, SceneElement{Kind: SceneElementClipPop})
					} else {
						elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
					}
				}
			}
		case emrPolyTextOutW, emrPolyTextOutA:
			if len(rec) >= 40 {
				cStrings := mfClampCountU32(binary.LittleEndian.Uint32(rec[36:40]), len(rec)-40, 40)
				sx, sy := dc.scaleFactors()
				for si := 0; si < cStrings; si++ {
					tx := 40 + si*40
					refX := float64(int32(binary.LittleEndian.Uint32(rec[tx : tx+4])))
					refY := float64(int32(binary.LittleEndian.Uint32(rec[tx+4 : tx+8])))
					nCharsU := uint64(binary.LittleEndian.Uint32(rec[tx+8 : tx+12]))
					offStrU := uint64(binary.LittleEndian.Uint32(rec[tx+12 : tx+16]))
					fOpts := binary.LittleEndian.Uint32(rec[tx+16 : tx+20])
					rclX0 := float64(int32(binary.LittleEndian.Uint32(rec[tx+20 : tx+24])))
					rclY0 := float64(int32(binary.LittleEndian.Uint32(rec[tx+24 : tx+28])))
					rclX1 := float64(int32(binary.LittleEndian.Uint32(rec[tx+28 : tx+32])))
					rclY1 := float64(int32(binary.LittleEndian.Uint32(rec[tx+32 : tx+36])))
					offDxU := uint64(binary.LittleEndian.Uint32(rec[tx+36 : tx+40]))
					var clipRect gfxgo.Rect
					hasRcl := rclX1 > rclX0 && rclY1 > rclY0
					if hasRcl {
						cp0, cp1 := dc.mapPoint(rclX0, rclY0), dc.mapPoint(rclX1, rclY1)
						clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
					}
					if fOpts&emfEtoOpaque != 0 && hasRcl {
						var pb gfxgo.PathBuilder
						pb.AddRect(clipRect)
						elems = append(elems, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(dc.bkColor), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
						})
					}
					var dxArr []float64
					if offDxU > 0 && nCharsU > 0 && mfArrayRangeInBounds(len(rec), offDxU, nCharsU, 4) {
						offDx := int(offDxU)
						nChars := int(nCharsU)
						dxArr = make([]float64, nChars)
						for i := 0; i < nChars; i++ {
							dxArr[i] = float64(int32(binary.LittleEndian.Uint32(rec[offDx+i*4:offDx+i*4+4]))) * sx
						}
					}
					var st *SceneText
					if nCharsU > 0 && offStrU > 0 && offStrU < uint64(len(rec)) {
						offStr := int(offStrU)
						if fOpts&emfEtoGlyphIndex != 0 {
							if recType == emrPolyTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
								nChars := int(nCharsU)
								gids := make([]uint16, nChars)
								for i := 0; i < nChars; i++ {
									gids[i] = binary.LittleEndian.Uint16(rec[offStr+i*2 : offStr+i*2+2])
								}
								st = dc.buildGDIGlyphIndexText(fonts, dc.mapPoint(refX, refY), sy, gids, dxArr)
							}
						} else {
							var text string
							if recType == emrPolyTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
								nChars := int(nCharsU)
								text = decodeUTF16LEExact(rec[offStr:offStr+nChars*2], nChars)
							} else if recType == emrPolyTextOutA && mfRangeInBounds(len(rec), offStrU, nCharsU) {
								nChars := int(nCharsU)
								text = decodeANSIString(rec[offStr : offStr+nChars])
							}
							if text != "" {
								st = dc.buildGDITextElement(fonts, refX, refY, sy, text, dxArr)
							}
						}
					}
					if st != nil {
						if fOpts&emfEtoClipped != 0 && hasRcl {
							var cpb gfxgo.PathBuilder
							cpb.AddRect(clipRect)
							elems = append(elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}})
							elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
							elems = append(elems, SceneElement{Kind: SceneElementClipPop})
						} else {
							elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
						}
					}
				}
			}
		case emrSmallTextOut:
			if len(rec) >= 36 {
				refX := float64(int32(binary.LittleEndian.Uint32(rec[8:12])))
				refY := float64(int32(binary.LittleEndian.Uint32(rec[12:16])))
				nCharsU := uint64(binary.LittleEndian.Uint32(rec[16:20]))
				fOpts := binary.LittleEndian.Uint32(rec[20:24])
				if dc.textAlign&emfTextAlignUpdateCP != 0 {
					refX, refY = dc.curX, dc.curY
				}
				strOff := 36
				var clipRect gfxgo.Rect
				hasRcl := false
				if fOpts&emfEtoNoRect == 0 && len(rec) >= 52 {
					rclX0 := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
					rclY0 := float64(int32(binary.LittleEndian.Uint32(rec[40:44])))
					rclX1 := float64(int32(binary.LittleEndian.Uint32(rec[44:48])))
					rclY1 := float64(int32(binary.LittleEndian.Uint32(rec[48:52])))
					if rclX1 > rclX0 && rclY1 > rclY0 {
						cp0, cp1 := dc.mapPoint(rclX0, rclY0), dc.mapPoint(rclX1, rclY1)
						clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
						hasRcl = true
					}
					strOff = 52
				}
				if fOpts&emfEtoOpaque != 0 && hasRcl {
					var pb gfxgo.PathBuilder
					pb.AddRect(clipRect)
					elems = append(elems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(dc.bkColor), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
				_, sy := dc.scaleFactors()
				var st *SceneText
				if nCharsU > 0 && strOff < len(rec) {
					if fOpts&emfEtoSmallChars != 0 && mfRangeInBounds(len(rec), uint64(strOff), nCharsU) {
						nChars := int(nCharsU)
						if fOpts&emfEtoGlyphIndex != 0 {
							gids := make([]uint16, nChars)
							for i := 0; i < nChars; i++ {
								gids[i] = uint16(rec[strOff+i])
							}
							st = dc.buildGDIGlyphIndexText(fonts, dc.mapPoint(refX, refY), sy, gids, nil)
						} else {
							st = dc.buildGDITextElement(fonts, refX, refY, sy, decodeANSIString(rec[strOff:strOff+nChars]), nil)
						}
					} else if fOpts&emfEtoSmallChars == 0 && mfArrayRangeInBounds(len(rec), uint64(strOff), nCharsU, 2) {
						nChars := int(nCharsU)
						if fOpts&emfEtoGlyphIndex != 0 {
							gids := make([]uint16, nChars)
							for i := 0; i < nChars; i++ {
								gids[i] = binary.LittleEndian.Uint16(rec[strOff+i*2 : strOff+i*2+2])
							}
							st = dc.buildGDIGlyphIndexText(fonts, dc.mapPoint(refX, refY), sy, gids, nil)
						} else {
							st = dc.buildGDITextElement(fonts, refX, refY, sy, decodeUTF16LEExact(rec[strOff:strOff+nChars*2], nChars), nil)
						}
					}
				}
				if st != nil {
					if fOpts&emfEtoClipped != 0 && hasRcl {
						var cpb gfxgo.PathBuilder
						cpb.AddRect(clipRect)
						elems = append(elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}})
						elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
						elems = append(elems, SceneElement{Kind: SceneElementClipPop})
					} else {
						elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
					}
				}
			}
		case emrStretchDIBits:
			if len(rec) >= 80 {
				dstX := float64(int32(binary.LittleEndian.Uint32(rec[24:28])))
				dstY := float64(int32(binary.LittleEndian.Uint32(rec[28:32])))
				srcX := float64(int32(binary.LittleEndian.Uint32(rec[32:36])))
				srcY := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
				srcW := float64(int32(binary.LittleEndian.Uint32(rec[40:44])))
				srcH := float64(int32(binary.LittleEndian.Uint32(rec[44:48])))
				rop := binary.LittleEndian.Uint32(rec[68:72])
				dstW := float64(int32(binary.LittleEndian.Uint32(rec[72:76])))
				dstH := float64(int32(binary.LittleEndian.Uint32(rec[76:80])))
				p0 := dc.mapPoint(dstX, dstY)
				p1 := dc.mapPoint(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var bmi, bits []byte
				if b1, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[48:52]), binary.LittleEndian.Uint32(rec[52:56])); ok1 {
					if b2, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[56:60]), binary.LittleEndian.Uint32(rec[60:64])); ok2 {
						bmi, bits = b1, b2
					}
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, bmi, bits, nil, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case emrSetDIBitsToDevice:
			if len(rec) >= 76 {
				dstX := float64(int32(binary.LittleEndian.Uint32(rec[24:28])))
				dstY := float64(int32(binary.LittleEndian.Uint32(rec[28:32])))
				srcX := float64(int32(binary.LittleEndian.Uint32(rec[32:36])))
				srcY := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
				srcW := float64(int32(binary.LittleEndian.Uint32(rec[40:44])))
				srcH := float64(int32(binary.LittleEndian.Uint32(rec[44:48])))
				bmi, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[48:52]), binary.LittleEndian.Uint32(rec[52:56]))
				bits, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[56:60]), binary.LittleEndian.Uint32(rec[60:64]))
				if ok1 && ok2 {
					if imgData, imgFmt, ok := dibToImageBytes(bmi, bits); ok {
						p0 := dc.mapPoint(dstX, dstY)
						p1 := dc.mapPoint(dstX+srcW, dstY+srcH)
						elems = append(elems, SceneElement{
							Kind: SceneElementImage,
							Image: &SceneImage{
								Data:    imgData,
								Format:  imgFmt,
								Bounds:  normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y),
								Crop:    extractDIBCropRect(bmi, srcX, srcY, srcW, srcH),
								Matrix:  gfxgo.Identity(),
								Opacity: 1,
							},
						})
					}
				}
			}
		case emrBitBlt:
			if len(rec) >= 100 {
				dstX := float64(int32(binary.LittleEndian.Uint32(rec[24:28])))
				dstY := float64(int32(binary.LittleEndian.Uint32(rec[28:32])))
				dstW := float64(int32(binary.LittleEndian.Uint32(rec[32:36])))
				dstH := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
				rop := binary.LittleEndian.Uint32(rec[40:44])
				srcX := float64(int32(binary.LittleEndian.Uint32(rec[44:48])))
				srcY := float64(int32(binary.LittleEndian.Uint32(rec[48:52])))
				p0 := dc.mapPoint(dstX, dstY)
				p1 := dc.mapPoint(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var bmi, bits []byte
				if b1, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[84:88]), binary.LittleEndian.Uint32(rec[88:92])); ok1 {
					if b2, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[92:96]), binary.LittleEndian.Uint32(rec[96:100])); ok2 {
						bmi, bits = b1, b2
					}
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, bmi, bits, nil, srcX, srcY, dstW, dstH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case emrMaskBlt:
			if len(rec) >= 128 {
				dstX := float64(int32(binary.LittleEndian.Uint32(rec[24:28])))
				dstY := float64(int32(binary.LittleEndian.Uint32(rec[28:32])))
				dstW := float64(int32(binary.LittleEndian.Uint32(rec[32:36])))
				dstH := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
				rop4 := binary.LittleEndian.Uint32(rec[40:44])
				srcX := float64(int32(binary.LittleEndian.Uint32(rec[44:48])))
				srcY := float64(int32(binary.LittleEndian.Uint32(rec[48:52])))
				xMask := float64(int32(binary.LittleEndian.Uint32(rec[100:104])))
				yMask := float64(int32(binary.LittleEndian.Uint32(rec[104:108])))
				p0 := dc.mapPoint(dstX, dstY)
				p1 := dc.mapPoint(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var srcSurf, maskSurf *gfxgo.Surface
				if b1, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[84:88]), binary.LittleEndian.Uint32(rec[88:92])); ok1 {
					if b2, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[92:96]), binary.LittleEndian.Uint32(rec[96:100])); ok2 {
						srcSurf, _ = decodeDIBToSurfaceBudget(b1, b2, budget)
					}
				}
				if b1, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[112:116]), binary.LittleEndian.Uint32(rec[116:120])); ok1 {
					if b2, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[120:124]), binary.LittleEndian.Uint32(rec[124:128])); ok2 {
						maskSurf, _ = decodeDIBToSurfaceBudget(b1, b2, budget)
					}
				}
				if el, ok := emitMetafileMaskBltBudget(elems, rop4, srcSurf, maskSurf, srcX, srcY, xMask, yMask, dstW, dstH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case emrPlgBlt:
			if len(rec) >= 140 {
				p0 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[24:28]))), float64(int32(binary.LittleEndian.Uint32(rec[28:32]))))
				p1 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[32:36]))), float64(int32(binary.LittleEndian.Uint32(rec[36:40]))))
				p2 := dc.mapPoint(float64(int32(binary.LittleEndian.Uint32(rec[40:44]))), float64(int32(binary.LittleEndian.Uint32(rec[44:48]))))
				srcX := float64(int32(binary.LittleEndian.Uint32(rec[48:52])))
				srcY := float64(int32(binary.LittleEndian.Uint32(rec[52:56])))
				srcW := float64(int32(binary.LittleEndian.Uint32(rec[56:60])))
				srcH := float64(int32(binary.LittleEndian.Uint32(rec[60:64])))
				xMask := float64(int32(binary.LittleEndian.Uint32(rec[112:116])))
				yMask := float64(int32(binary.LittleEndian.Uint32(rec[116:120])))
				bmi, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[96:100]), binary.LittleEndian.Uint32(rec[100:104]))
				bits, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[104:108]), binary.LittleEndian.Uint32(rec[108:112]))
				if ok1 && ok2 {
					ux, uy := p1.X-p0.X, p1.Y-p0.Y
					vx, vy := p2.X-p0.X, p2.Y-p0.Y
					paraMat := gfxgo.Affine(ux, uy, vx, vy, p0.X, p0.Y)
					bmiM, okM1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[124:128]), binary.LittleEndian.Uint32(rec[128:132]))
					bitsM, okM2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[132:136]), binary.LittleEndian.Uint32(rec[136:140]))
					if okM1 && okM2 {
						if srcSurf, sok1 := decodeDIBToSurfaceBudget(bmi, bits, budget); sok1 {
							if maskSurf, sok2 := decodeDIBToSurfaceBudget(bmiM, bitsM, budget); sok2 {
								if masked, sok3 := applyMaskToSurfaceBudget(srcSurf, maskSurf, int(srcX), int(srcY), int(xMask), int(yMask), int(srcW), int(srcH), budget); sok3 {
									elems = append(elems, SceneElement{
										Kind: SceneElementImage,
										Image: &SceneImage{
											Format:  "png",
											Bounds:  gfxgo.RectXYWH(0, 0, 1, 1),
											Matrix:  paraMat,
											Opacity: 1,
											bitmap:  &scenePredecodedBitmap{surf: masked},
										},
									})
								}
							}
						}
					} else if imgData, imgFmt, ok := dibToImageBytes(bmi, bits); ok {
						elems = append(elems, SceneElement{
							Kind: SceneElementImage,
							Image: &SceneImage{
								Data:    imgData,
								Format:  imgFmt,
								Bounds:  gfxgo.RectXYWH(0, 0, 1, 1),
								Crop:    extractDIBCropRect(bmi, srcX, srcY, srcW, srcH),
								Matrix:  paraMat,
								Opacity: 1,
							},
						})
					}
				}
			}
		case emrStretchBlt, emrAlphaBlend, emrTransparentBlt:
			if len(rec) >= 108 {
				dstX := float64(int32(binary.LittleEndian.Uint32(rec[24:28])))
				dstY := float64(int32(binary.LittleEndian.Uint32(rec[28:32])))
				dstW := float64(int32(binary.LittleEndian.Uint32(rec[32:36])))
				dstH := float64(int32(binary.LittleEndian.Uint32(rec[36:40])))
				blendOrKey := binary.LittleEndian.Uint32(rec[40:44])
				srcX := float64(int32(binary.LittleEndian.Uint32(rec[44:48])))
				srcY := float64(int32(binary.LittleEndian.Uint32(rec[48:52])))
				srcW := float64(int32(binary.LittleEndian.Uint32(rec[100:104])))
				srcH := float64(int32(binary.LittleEndian.Uint32(rec[104:108])))
				p0 := dc.mapPoint(dstX, dstY)
				p1 := dc.mapPoint(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var bmi, bits []byte
				if b1, ok1 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[84:88]), binary.LittleEndian.Uint32(rec[88:92])); ok1 {
					if b2, ok2 := mfSubSliceU32(rec, binary.LittleEndian.Uint32(rec[92:96]), binary.LittleEndian.Uint32(rec[96:100])); ok2 {
						bmi, bits = b1, b2
					}
				}
				if recType == emrStretchBlt {
					if el, ok := emitMetafileROPBitmapBudget(elems, blendOrKey, bmi, bits, nil, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
						elems = append(elems, el)
					}
					continue
				}
				opacity := 1.0
				var imgEff *SceneImageEffects
				if recType == emrAlphaBlend {
					constAlpha := float64((blendOrKey>>16)&0xFF) / 255.0
					if constAlpha <= 0 {
						continue
					}
					opacity = constAlpha
				} else if recType == emrTransparentBlt {
					keyCol := gdiColorRef(blendOrKey)
					trans := gfxgo.Transparent
					imgEff = &SceneImageEffects{ColorFrom: &keyCol, ColorTo: &trans}
				}
				if len(bmi) > 0 && len(bits) > 0 {
					if imgData, imgFmt, ok := dibToImageBytes(bmi, bits); ok {
						elems = append(elems, SceneElement{
							Kind: SceneElementImage,
							Image: &SceneImage{
								Data:         imgData,
								Format:       imgFmt,
								Bounds:       dstRect,
								Crop:         extractDIBCropRect(bmi, srcX, srcY, srcW, srcH),
								Matrix:       gfxgo.Identity(),
								Opacity:      opacity,
								ImageEffects: imgEff,
							},
						})
					}
				}
			}
		case emrGradientFill:
			if len(rec) >= 36 {
				nVerU := uint64(binary.LittleEndian.Uint32(rec[24:28]))
				nTriU := uint64(binary.LittleEndian.Uint32(rec[28:32]))
				ulMode := binary.LittleEndian.Uint32(rec[32:36])
				if nVerU >= 2 && nTriU > 0 && mfArrayRangeInBounds(len(rec), 36, nVerU, 16) {
					nVer := int(nVerU)
					verEnd := 36 + nVer*16
					type triVert struct {
						pt  gfxgo.Point
						col gfxgo.Color
					}
					verts := make([]triVert, nVer)
					anyAlpha := false
					for i := 0; i < nVer; i++ {
						vo := 36 + i*16
						vx := float64(int32(binary.LittleEndian.Uint32(rec[vo : vo+4])))
						vy := float64(int32(binary.LittleEndian.Uint32(rec[vo+4 : vo+8])))
						r := uint8(binary.LittleEndian.Uint16(rec[vo+8:vo+10]) >> 8)
						g := uint8(binary.LittleEndian.Uint16(rec[vo+10:vo+12]) >> 8)
						b := uint8(binary.LittleEndian.Uint16(rec[vo+12:vo+14]) >> 8)
						a := uint8(binary.LittleEndian.Uint16(rec[vo+14:vo+16]) >> 8)
						if a > 0 {
							anyAlpha = true
						}
						verts[i] = triVert{pt: dc.mapPoint(vx, vy), col: gfxgo.RGBA8(r, g, b, a)}
					}
					if !anyAlpha {
						for i := range verts {
							verts[i].col.A = 1
						}
					}
					if ulMode == 0 || ulMode == 1 {
						triCnt := mfClampCountU32(uint32(nTriU), len(rec)-verEnd, 8)
						for i := 0; i < triCnt; i++ {
							mo := verEnd + i*8
							i0U := uint64(binary.LittleEndian.Uint32(rec[mo : mo+4]))
							i1U := uint64(binary.LittleEndian.Uint32(rec[mo+4 : mo+8]))
							if i0U < nVerU && i1U < nVerU {
								v0, v1 := verts[int(i0U)], verts[int(i1U)]
								r := normalizeRectBounds(v0.pt.X, v0.pt.Y, v1.pt.X, v1.pt.Y)
								var pStart, pEnd gfxgo.Point
								if ulMode == 0 {
									pStart = gfxgo.Pt(v0.pt.X, r.Center().Y)
									pEnd = gfxgo.Pt(v1.pt.X, r.Center().Y)
								} else {
									pStart = gfxgo.Pt(r.Center().X, v0.pt.Y)
									pEnd = gfxgo.Pt(r.Center().X, v1.pt.Y)
								}
								var pb gfxgo.PathBuilder
								pb.AddRect(r)
								elems = append(elems, SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path: pb.Build(),
										Fill: LinearScenePaint(pStart, pEnd, []SceneGradientStop{
											{Offset: 0, Color: v0.col},
											{Offset: 1, Color: v1.col},
										}),
										FillRule: gfxgo.FillNonZero,
										Matrix:   gfxgo.Identity(),
										Opacity:  1,
									},
								})
							}
						}
					} else if ulMode == 2 {
						triCnt := mfClampCountU32(uint32(nTriU), len(rec)-verEnd, 12)
						tris := make([]gfxgo.MeshTriangle, 0, triCnt)
						for i := 0; i < triCnt; i++ {
							mo := verEnd + i*12
							i0U := uint64(binary.LittleEndian.Uint32(rec[mo : mo+4]))
							i1U := uint64(binary.LittleEndian.Uint32(rec[mo+4 : mo+8]))
							i2U := uint64(binary.LittleEndian.Uint32(rec[mo+8 : mo+12]))
							if i0U < nVerU && i1U < nVerU && i2U < nVerU {
								v0, v1, v2 := verts[int(i0U)], verts[int(i1U)], verts[int(i2U)]
								tris = append(tris, gfxgo.MeshTriangle{
									A: gfxgo.MeshVertex{Pos: v0.pt, Color: v0.col},
									B: gfxgo.MeshVertex{Pos: v1.pt, Color: v1.col},
									C: gfxgo.MeshVertex{Pos: v2.pt, Color: v2.col},
								})
							}
						}
						if meshElems, ok := emitMetafileMeshGradientBudget(tris, budget); ok {
							elems = append(elems, meshElems...)
						}
					}
				}
			}
		}
	}
	popClipsTo(0)
	if len(elems) == 0 {
		return nil, false
	}
	return normalizeMetafileSceneElements(elems, headerBounds, targetW, targetH), true
}

// parseWMFToSceneBudget 按嵌套深度上限与共享表面预算解析标准与Aldus可放置WMF记录流
// 入参: data WMF文件原始字节流, targetW 目标绘制宽度, targetH 目标绘制高度, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: []SceneElement 归一化后的场景元素切片, bool 是否解析出有效元素
func parseWMFToSceneBudget(data []byte, targetW, targetH float64, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	if depth >= metafileMaxNestDepth {
		return nil, false
	}
	if budget == nil {
		budget = &mfSurfaceBudget{}
	}
	pos := 0
	var headerBounds gfxgo.Rect
	hasAldus := false
	if len(data) >= 22 && binary.LittleEndian.Uint32(data[0:4]) == wmfAldusMagic {
		left := float64(int16(binary.LittleEndian.Uint16(data[6:8])))
		top := float64(int16(binary.LittleEndian.Uint16(data[8:10])))
		right := float64(int16(binary.LittleEndian.Uint16(data[10:12])))
		bottom := float64(int16(binary.LittleEndian.Uint16(data[12:14])))
		headerBounds = normalizeRectBounds(left, top, right, bottom)
		hasAldus = !headerBounds.Empty()
		pos = 22
	}
	if pos+18 > len(data) {
		return nil, false
	}
	hdrWords := int(binary.LittleEndian.Uint16(data[pos+2 : pos+4]))
	pos += hdrWords * 2
	dc := mfDefaultDC()
	var dcStack []mfDC
	var objects []mfObject
	var occupied []bool
	allocObj := func(obj mfObject) {
		for i := range occupied {
			if !occupied[i] {
				occupied[i] = true
				objects[i] = obj
				return
			}
		}
		objects = append(objects, obj)
		occupied = append(occupied, true)
	}
	var elems []SceneElement
	var embeddedEMF []byte
	var embeddedEMFTotal uint64
	embeddedEMFInvalid := false
	var appliedClips []mfClipItem
	var nextClipID uint64
	newClip := func(p gfxgo.Path, rule gfxgo.FillRule) mfClipItem {
		nextClipID++
		return mfClipItem{id: nextClipID, path: p, rule: rule}
	}
	popClipsTo := func(target int) {
		if target < 0 {
			target = 0
		}
		for len(appliedClips) > target {
			elems = append(elems, SceneElement{Kind: SceneElementClipPop})
			appliedClips = appliedClips[:len(appliedClips)-1]
		}
	}
	syncClips := func() {
		common := 0
		for common < len(appliedClips) && common < len(dc.clips) && appliedClips[common].id == dc.clips[common].id {
			common++
		}
		popClipsTo(common)
		for i := common; i < len(dc.clips); i++ {
			c := dc.clips[i]
			elems = append(elems, SceneElement{
				Kind: SceneElementClipPush,
				Clip: &SceneClip{Path: c.path, Rule: c.rule, Matrix: gfxgo.Identity()},
			})
			appliedClips = append(appliedClips, c)
		}
	}
	mapWMFPt := func(x, y float64) gfxgo.Point {
		if dc.hasWinExt && dc.hasVpExt && math.Abs(dc.winExtX) >= 1e-12 && math.Abs(dc.winExtY) >= 1e-12 && !math.IsNaN(dc.winExtX) && !math.IsInf(dc.winExtX, 0) && !math.IsNaN(dc.winExtY) && !math.IsInf(dc.winExtY, 0) {
			rx := dc.vpExtX / dc.winExtX
			ry := dc.vpExtY / dc.winExtY
			if !math.IsNaN(rx) && !math.IsInf(rx, 0) && !math.IsNaN(ry) && !math.IsInf(ry, 0) {
				if dc.mapMode == gdiMapModeIsotropic {
					iso := math.Min(math.Abs(rx), math.Abs(ry))
					if rx < 0 {
						rx = -iso
					} else {
						rx = iso
					}
					if ry < 0 {
						ry = -iso
					} else {
						ry = iso
					}
				}
				return gfxgo.Pt(
					(x-dc.winOrgX)*rx+dc.vpOrgX,
					(y-dc.winOrgY)*ry+dc.vpOrgY,
				)
			}
		}
		if dc.hasWinExt && !hasAldus {
			px := x - dc.winOrgX
			py := y - dc.winOrgY
			if dc.winExtX < 0 {
				px = -px
			}
			if dc.winExtY < 0 {
				py = -py
			}
			return gfxgo.Pt(px, py)
		}
		if dc.hasWinExt && (dc.winExtX < 0 || dc.winExtY < 0) {
			px := x
			py := y
			if dc.winExtX < 0 {
				px = headerBounds.Min.X + headerBounds.Max.X - x
			}
			if dc.winExtY < 0 {
				py = headerBounds.Min.Y + headerBounds.Max.Y - y
			}
			return gfxgo.Pt(px, py)
		}
		return gfxgo.Pt(x, y)
	}
	wmfScale := func() (float64, float64) {
		if dc.hasWinExt && dc.hasVpExt && math.Abs(dc.winExtX) >= 1e-12 && math.Abs(dc.winExtY) >= 1e-12 && !math.IsNaN(dc.winExtX) && !math.IsInf(dc.winExtX, 0) && !math.IsNaN(dc.winExtY) && !math.IsInf(dc.winExtY, 0) {
			sx, sy := math.Abs(dc.vpExtX/dc.winExtX), math.Abs(dc.vpExtY/dc.winExtY)
			if !math.IsNaN(sx) && !math.IsInf(sx, 0) && !math.IsNaN(sy) && !math.IsInf(sy, 0) {
				if dc.mapMode == gdiMapModeIsotropic {
					iso := math.Min(sx, sy)
					return iso, iso
				}
				return sx, sy
			}
		}
		return 1, 1
	}
	emitShape := func(p gfxgo.Path, doFill, doStroke bool) {
		if p.Empty() {
			return
		}
		var fill ScenePaint
		if doFill && !dc.brush.Null {
			fill = dc.brushPaint()
		}
		var st *SceneStroke
		if doStroke && !dc.pen.Null {
			sx, sy := wmfScale()
			avg := 0.5 * (sx + sy)
			w := math.Max(dc.pen.Width*avg, 1.0)
			st = &SceneStroke{
				Paint:      SolidScenePaint(dc.pen.Color),
				Width:      w,
				Cap:        dc.pen.Cap,
				Join:       dc.pen.Join,
				MiterLimit: dc.miterLimit,
				Dash:       dc.pen.Dashes,
			}
		}
		if fill.Kind == ScenePaintNone && st == nil {
			return
		}
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     p,
				Fill:     fill,
				FillRule: dc.polyFillMode,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	dataLen := uint64(len(data))
	for uint64(pos)+6 <= dataLen {
		rdWordsU := uint64(binary.LittleEndian.Uint32(data[pos : pos+4]))
		fn := binary.LittleEndian.Uint16(data[pos+4 : pos+6])
		recSizeU := rdWordsU * 2
		if recSizeU < 6 || recSizeU > dataLen-uint64(pos) {
			break
		}
		recSize := int(recSizeU)
		rec := data[pos : pos+recSize]
		pos += recSize
		if fn == wmrEOF {
			break
		}
		switch fn {
		case wmrSetBkMode:
			if len(rec) >= 8 {
				dc.bkMode = uint32(binary.LittleEndian.Uint16(rec[6:8]))
			}
		case wmrSetMapMode:
			if len(rec) >= 8 {
				dc.applyMapMode(uint32(binary.LittleEndian.Uint16(rec[6:8])))
			}
		case wmrSetBkColor:
			if len(rec) >= 10 {
				dc.bkColor = gdiColorRef(binary.LittleEndian.Uint32(rec[6:10]))
			}
		case wmrSetTextColor:
			if len(rec) >= 10 {
				dc.textColor = gdiColorRef(binary.LittleEndian.Uint32(rec[6:10]))
			}
		case wmrSetTextAlign:
			if len(rec) >= 8 {
				dc.textAlign = uint32(binary.LittleEndian.Uint16(rec[6:8]))
			}
		case wmrSetWindowOrg:
			if len(rec) >= 10 {
				dc.winOrgY = float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.winOrgX = float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
			}
		case wmrSetWindowExt:
			if len(rec) >= 10 {
				dc.winExtY = float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.winExtX = float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				dc.hasWinExt = dc.winExtX != 0 && dc.winExtY != 0
			}
		case wmrSetViewportOrg:
			if len(rec) >= 10 {
				dc.vpOrgY = float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.vpOrgX = float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
			}
		case wmrSetViewportExt:
			if len(rec) >= 10 {
				dc.vpExtY = float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.vpExtX = float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				dc.hasVpExt = dc.vpExtX != 0 && dc.vpExtY != 0
			}
		case wmrOffsetWindowOrg:
			if len(rec) >= 10 {
				dc.winOrgY += float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.winOrgX += float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
			}
		case wmrOffsetViewportOrg:
			if len(rec) >= 10 {
				dc.vpOrgY += float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.vpOrgX += float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
			}
		case wmrScaleWindowExt:
			if len(rec) >= 14 && dc.hasWinExt {
				yd := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				yn := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				xd := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				xn := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				if xd != 0 && xn != 0 {
					nx := dc.winExtX * xn / xd
					if !math.IsNaN(nx) && !math.IsInf(nx, 0) && math.Abs(nx) >= 1e-12 {
						dc.winExtX = nx
					}
				}
				if yd != 0 && yn != 0 {
					ny := dc.winExtY * yn / yd
					if !math.IsNaN(ny) && !math.IsInf(ny, 0) && math.Abs(ny) >= 1e-12 {
						dc.winExtY = ny
					}
				}
				dc.hasWinExt = math.Abs(dc.winExtX) >= 1e-12 && math.Abs(dc.winExtY) >= 1e-12 && !math.IsNaN(dc.winExtX) && !math.IsInf(dc.winExtX, 0) && !math.IsNaN(dc.winExtY) && !math.IsInf(dc.winExtY, 0)
			}
		case wmrScaleViewportExt:
			if len(rec) >= 14 && dc.hasVpExt {
				yd := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				yn := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				xd := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				xn := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				if xd != 0 && xn != 0 {
					nx := dc.vpExtX * xn / xd
					if !math.IsNaN(nx) && !math.IsInf(nx, 0) && math.Abs(nx) >= 1e-12 {
						dc.vpExtX = nx
					}
				}
				if yd != 0 && yn != 0 {
					ny := dc.vpExtY * yn / yd
					if !math.IsNaN(ny) && !math.IsInf(ny, 0) && math.Abs(ny) >= 1e-12 {
						dc.vpExtY = ny
					}
				}
				dc.hasVpExt = math.Abs(dc.vpExtX) >= 1e-12 && math.Abs(dc.vpExtY) >= 1e-12 && !math.IsNaN(dc.vpExtX) && !math.IsInf(dc.vpExtX, 0) && !math.IsNaN(dc.vpExtY) && !math.IsInf(dc.vpExtY, 0)
			}
		case wmrSetPolyFillMode:
			if len(rec) >= 8 {
				if binary.LittleEndian.Uint16(rec[6:8]) == 2 {
					dc.polyFillMode = gfxgo.FillNonZero
				} else {
					dc.polyFillMode = gfxgo.FillEvenOdd
				}
			}
		case wmrSaveDC:
			dcStack = append(dcStack, dc)
		case wmrRestoreDC:
			if len(rec) >= 8 && len(dcStack) > 0 {
				rel := int(int16(binary.LittleEndian.Uint16(rec[6:8])))
				idx := -1
				if rel < 0 {
					idx = len(dcStack) + rel
				} else if rel > 0 {
					idx = rel - 1
				}
				if idx >= 0 && idx < len(dcStack) {
					dc = dcStack[idx]
					dcStack = dcStack[:idx]
					syncClips()
				}
			}
		case wmrIntersectClipRect:
			if len(rec) >= 14 {
				bottom := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				right := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				top := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				left := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				p0 := mapWMFPt(left, top)
				p1 := mapWMFPt(right, bottom)
				var pb gfxgo.PathBuilder
				pb.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				cp := pb.Build()
				if dc.clipEmpty {
					continue
				}
				if cp.Empty() {
					dc.clips = []mfClipItem{newClip(mfEmptyClipPath(), gfxgo.FillNonZero)}
					dc.clipPath = gfxgo.Path{}
					dc.hasClip = true
					dc.clipEmpty = true
					dc.clipComplement = false
					syncClips()
					continue
				}
				if dc.clipComplement {
					if comb, err := gfxgo.Combine(cp, dc.clipPath, gfxgo.BoolSubtract, 0.25); err == nil {
						if comb.Empty() {
							dc.clips = []mfClipItem{newClip(mfEmptyClipPath(), gfxgo.FillNonZero)}
							dc.clipPath = gfxgo.Path{}
							dc.hasClip = true
							dc.clipEmpty = true
							dc.clipComplement = false
						} else {
							dc.clips = []mfClipItem{newClip(comb, gfxgo.FillNonZero)}
							dc.clipPath = comb
							dc.hasClip = true
							dc.clipEmpty = false
							dc.clipComplement = false
						}
						syncClips()
						continue
					}
					next := make([]mfClipItem, len(dc.clips)+1)
					copy(next, dc.clips)
					next[len(dc.clips)] = newClip(cp, gfxgo.FillNonZero)
					dc.clips = next
					dc.clipPath = gfxgo.Path{}
					dc.clipComplement = false
					syncClips()
					continue
				}
				if dc.hasClip {
					if !dc.clipPath.Empty() {
						if comb, err := gfxgo.Combine(dc.clipPath, cp, gfxgo.BoolIntersect, 0.25); err == nil {
							if comb.Empty() {
								dc.clips = []mfClipItem{newClip(mfEmptyClipPath(), gfxgo.FillNonZero)}
								dc.clipPath = gfxgo.Path{}
								dc.hasClip = true
								dc.clipEmpty = true
								dc.clipComplement = false
								syncClips()
								continue
							}
							dc.clipPath = comb
						} else {
							dc.clipPath = gfxgo.Path{}
						}
					}
					next := make([]mfClipItem, len(dc.clips)+1)
					copy(next, dc.clips)
					next[len(dc.clips)] = newClip(cp, gfxgo.FillNonZero)
					dc.clips = next
				} else {
					dc.clips = []mfClipItem{newClip(cp, gfxgo.FillNonZero)}
					dc.clipPath = cp
					dc.hasClip = true
					dc.clipEmpty = false
					dc.clipComplement = false
				}
				syncClips()
			}
		case wmrExcludeClipRect:
			if len(rec) >= 14 {
				bottom := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				right := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				top := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				left := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				p0 := mapWMFPt(left, top)
				p1 := mapWMFPt(right, bottom)
				var exPB gfxgo.PathBuilder
				exPB.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				exPath := exPB.Build()
				if exPath.Empty() || dc.clipEmpty {
					continue
				}
				if !dc.hasClip {
					if !headerBounds.Empty() {
						var basePB gfxgo.PathBuilder
						basePB.AddRect(headerBounds)
						basePath := basePB.Build()
						if comb, err := gfxgo.Combine(basePath, exPath, gfxgo.BoolSubtract, 0.25); err == nil {
							if comb.Empty() {
								dc.clips = []mfClipItem{newClip(mfEmptyClipPath(), gfxgo.FillNonZero)}
								dc.clipPath = gfxgo.Path{}
								dc.hasClip = true
								dc.clipEmpty = true
								dc.clipComplement = false
							} else {
								dc.clips = []mfClipItem{newClip(comb, gfxgo.FillNonZero)}
								dc.clipPath = comb
								dc.hasClip = true
								dc.clipEmpty = false
								dc.clipComplement = false
							}
							syncClips()
							continue
						}
						if comp := emfpComplementClipPath(exPath); !comp.Empty() {
							dc.clips = []mfClipItem{newClip(basePath, gfxgo.FillNonZero), newClip(comp, gfxgo.FillNonZero)}
							dc.clipPath = gfxgo.Path{}
							dc.hasClip = true
							dc.clipEmpty = false
							dc.clipComplement = false
							syncClips()
						}
						continue
					}
					if comp := emfpComplementClipPath(exPath); !comp.Empty() {
						dc.clips = []mfClipItem{newClip(comp, gfxgo.FillNonZero)}
						dc.clipPath = exPath
						dc.hasClip = true
						dc.clipEmpty = false
						dc.clipComplement = true
						syncClips()
					}
					continue
				}
				if dc.clipComplement {
					if comb, err := gfxgo.Combine(dc.clipPath, exPath, gfxgo.BoolUnion, 0.25); err == nil {
						if comp := emfpComplementClipPath(comb); !comp.Empty() {
							dc.clips = []mfClipItem{newClip(comp, gfxgo.FillNonZero)}
							dc.clipPath = comb
							dc.hasClip = true
							dc.clipEmpty = false
							dc.clipComplement = true
							syncClips()
						}
					} else if comp := emfpComplementClipPath(exPath); !comp.Empty() {
						next := make([]mfClipItem, len(dc.clips)+1)
						copy(next, dc.clips)
						next[len(dc.clips)] = newClip(comp, gfxgo.FillNonZero)
						dc.clips = next
						dc.clipPath = gfxgo.Path{}
						dc.clipComplement = false
						syncClips()
					}
					continue
				}
				baseClip := dc.clipPath
				if baseClip.Empty() && len(dc.clips) > 0 {
					acc := dc.clips[0].path
					okAcc := !acc.Empty()
					for i := 1; i < len(dc.clips) && okAcc; i++ {
						if comb, err := gfxgo.Combine(acc, dc.clips[i].path, gfxgo.BoolIntersect, 0.25); err == nil {
							acc = comb
						} else {
							okAcc = false
						}
					}
					if okAcc {
						baseClip = acc
					}
				}
				if !baseClip.Empty() {
					if comb, err := gfxgo.Combine(baseClip, exPath, gfxgo.BoolSubtract, 0.25); err == nil {
						if comb.Empty() {
							dc.clips = []mfClipItem{newClip(mfEmptyClipPath(), gfxgo.FillNonZero)}
							dc.clipPath = gfxgo.Path{}
							dc.hasClip = true
							dc.clipEmpty = true
							dc.clipComplement = false
						} else {
							dc.clips = []mfClipItem{newClip(comb, gfxgo.FillNonZero)}
							dc.clipPath = comb
							dc.hasClip = true
							dc.clipEmpty = false
							dc.clipComplement = false
						}
						syncClips()
						continue
					}
				}
				if comp := emfpComplementClipPath(exPath); !comp.Empty() {
					next := make([]mfClipItem, len(dc.clips)+1)
					copy(next, dc.clips)
					next[len(dc.clips)] = newClip(comp, gfxgo.FillNonZero)
					dc.clips = next
					dc.clipPath = gfxgo.Path{}
					syncClips()
				}
			}
		case wmrOffsetClipRgn:
			if len(rec) >= 10 && dc.hasClip && !dc.clipEmpty {
				sx, sy := wmfScale()
				dy := float64(int16(binary.LittleEndian.Uint16(rec[6:8]))) * sy
				dx := float64(int16(binary.LittleEndian.Uint16(rec[8:10]))) * sx
				tm := gfxgo.Translate(dx, dy)
				if !dc.clipPath.Empty() {
					dc.clipPath = dc.clipPath.Transform(tm)
				}
				if dc.clipComplement {
					if comp := emfpComplementClipPath(dc.clipPath); !comp.Empty() {
						dc.clips = []mfClipItem{newClip(comp, gfxgo.FillNonZero)}
						syncClips()
					}
				} else if len(dc.clips) > 0 {
					moved := make([]mfClipItem, len(dc.clips))
					for i, c := range dc.clips {
						moved[i] = newClip(c.path.Transform(tm), c.rule)
					}
					dc.clips = moved
					syncClips()
				}
			}
		case wmrCreatePenIndirect:
			if len(rec) >= 16 {
				style := uint32(binary.LittleEndian.Uint16(rec[6:8]))
				pw := math.Abs(float64(int16(binary.LittleEndian.Uint16(rec[8:10]))))
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[12:16]))
				allocObj(mfObject{
					Kind: 1,
					Pen: mfPen{
						Null:   (style & emfPenStyleMask) == emfPenNull,
						Color:  col,
						Width:  math.Max(pw, 1.0),
						Cap:    gfxgo.CapRound,
						Join:   gfxgo.JoinRound,
						Dashes: gdiPenDashes(style, pw),
					},
				})
			}
		case wmrCreateBrushIndirect:
			if len(rec) >= 14 {
				style := uint32(binary.LittleEndian.Uint16(rec[6:8]))
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[8:12]))
				hatch := uint32(binary.LittleEndian.Uint16(rec[12:14]))
				allocObj(mfObject{
					Kind: 2,
					Brush: mfBrush{
						Null:    style == emfBrushNull,
						Color:   col,
						Hatched: style == emfBrushHatched,
						Hatch:   hatch,
					},
				})
			}
		case wmrDIBCreatePatternBrush:
			br := mfBrush{Null: true}
			if len(rec) >= 10 {
				if imgData, imgFmt, _, ok := splitWMFDIBToImage(rec[10:]); ok {
					br = mfBrush{PatternImg: imgData, PatternFmt: imgFmt}
				}
			}
			allocObj(mfObject{Kind: 2, Brush: br})
		case wmrCreatePatternBrush, wmrCreateBrush:
			allocObj(mfObject{Kind: 2, Brush: mfBrush{Null: true}})
		case wmrCreatePalette, wmrCreateBitmap, wmrCreateBitmapIndirect:
			allocObj(mfObject{Kind: 5})
		case wmrCreateRegion:
			var rgnPB gfxgo.PathBuilder
			if len(rec) >= 28 {
				scanCnt := int(binary.LittleEndian.Uint16(rec[16:18]))
				bx0 := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				by0 := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				bx1 := float64(int16(binary.LittleEndian.Uint16(rec[24:26])))
				by1 := float64(int16(binary.LittleEndian.Uint16(rec[26:28])))
				off := 28
				added := false
				for s := 0; s < scanCnt && off+6 <= len(rec); s++ {
					cnt := int(binary.LittleEndian.Uint16(rec[off : off+2]))
					top := float64(int16(binary.LittleEndian.Uint16(rec[off+2 : off+4])))
					bot := float64(int16(binary.LittleEndian.Uint16(rec[off+4 : off+6])))
					off += 6
					pairs := cnt / 2
					for k := 0; k < pairs && off+4 <= len(rec); k++ {
						xl := float64(int16(binary.LittleEndian.Uint16(rec[off : off+2])))
						xr := float64(int16(binary.LittleEndian.Uint16(rec[off+2 : off+4])))
						off += 4
						p0, p1 := mapWMFPt(xl, top), mapWMFPt(xr, bot)
						rgnPB.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
						added = true
					}
					if off+2 <= len(rec) {
						off += 2
					}
				}
				if !added && bx1 > bx0 && by1 > by0 {
					p0, p1 := mapWMFPt(bx0, by0), mapWMFPt(bx1, by1)
					rgnPB.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				}
			}
			allocObj(mfObject{Kind: 4, Region: rgnPB.Build()})
		case wmrFillRegion:
			if len(rec) >= 10 {
				rgnIdx := int(binary.LittleEndian.Uint16(rec[6:8]))
				brIdx := int(binary.LittleEndian.Uint16(rec[8:10]))
				if rgnIdx >= 0 && rgnIdx < len(objects) && occupied[rgnIdx] && objects[rgnIdx].Kind == 4 && brIdx >= 0 && brIdx < len(objects) && occupied[brIdx] && objects[brIdx].Kind == 2 {
					rPath := objects[rgnIdx].Region
					br := objects[brIdx].Brush
					if !rPath.Empty() && !br.Null {
						tmpDC := dc
						tmpDC.brush = br
						if paint := tmpDC.brushPaint(); paint.Kind != ScenePaintNone {
							elems = append(elems, SceneElement{
								Kind: SceneElementPath,
								Path: &ScenePath{Path: rPath, Fill: paint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
							})
						}
					}
				}
			}
		case wmrPaintRegion:
			if len(rec) >= 8 {
				rgnIdx := int(binary.LittleEndian.Uint16(rec[6:8]))
				if rgnIdx >= 0 && rgnIdx < len(objects) && occupied[rgnIdx] && objects[rgnIdx].Kind == 4 && !objects[rgnIdx].Region.Empty() {
					emitShape(objects[rgnIdx].Region, true, false)
				}
			}
		case wmrFrameRegion:
			if len(rec) >= 14 {
				fh := math.Abs(float64(int16(binary.LittleEndian.Uint16(rec[6:8]))))
				fw := math.Abs(float64(int16(binary.LittleEndian.Uint16(rec[8:10]))))
				brIdx := int(binary.LittleEndian.Uint16(rec[10:12]))
				rgnIdx := int(binary.LittleEndian.Uint16(rec[12:14]))
				if rgnIdx >= 0 && rgnIdx < len(objects) && occupied[rgnIdx] && objects[rgnIdx].Kind == 4 && brIdx >= 0 && brIdx < len(objects) && occupied[brIdx] && objects[brIdx].Kind == 2 {
					rPath := objects[rgnIdx].Region
					br := objects[brIdx].Brush
					if !rPath.Empty() && !br.Null {
						tmpDC := dc
						tmpDC.brush = br
						if paint := tmpDC.brushPaint(); paint.Kind != ScenePaintNone {
							sx, sy := wmfScale()
							w := math.Max(0.5*(fw*sx+fh*sy), 1.0)
							elems = append(elems, SceneElement{
								Kind: SceneElementPath,
								Path: &ScenePath{
									Path:     rPath,
									FillRule: gfxgo.FillNonZero,
									Stroke:   &SceneStroke{Paint: paint, Width: w, Cap: gfxgo.CapSquare, Join: gfxgo.JoinMiter, MiterLimit: dc.miterLimit},
									Matrix:   gfxgo.Identity(),
									Opacity:  1,
								},
							})
						}
					}
				}
			}
		case wmrInvertRegion:
			if len(rec) >= 8 {
				rgnIdx := int(binary.LittleEndian.Uint16(rec[6:8]))
				if rgnIdx >= 0 && rgnIdx < len(objects) && occupied[rgnIdx] && objects[rgnIdx].Kind == 4 && !objects[rgnIdx].Region.Empty() {
					if invElems, ok := invertRegionToSceneImageBudget(elems, objects[rgnIdx].Region, dc.bkColor, fonts, budget); ok {
						elems = append(elems, invElems...)
					}
				}
			}
		case wmrFloodFill:
			if len(rec) >= 14 && !dc.brush.Null {
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[6:10]))
				sy := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				sx := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				if fillPaint := dc.brushPaint(); fillPaint.Kind != ScenePaintNone {
					if ffElem, ok := applyMetafileFloodFillBudget(elems, mapWMFPt(sx, sy), col, 0, fillPaint, headerBounds, dc.bkColor, fonts, budget); ok {
						elems = append(elems, ffElem)
					}
				}
			}
		case wmrExtFloodFill:
			if len(rec) >= 16 && !dc.brush.Null {
				mode := uint32(binary.LittleEndian.Uint16(rec[6:8]))
				col := gdiColorRef(binary.LittleEndian.Uint32(rec[8:12]))
				sy := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				sx := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				if fillPaint := dc.brushPaint(); fillPaint.Kind != ScenePaintNone {
					if ffElem, ok := applyMetafileFloodFillBudget(elems, mapWMFPt(sx, sy), col, mode, fillPaint, headerBounds, dc.bkColor, fonts, budget); ok {
						elems = append(elems, ffElem)
					}
				}
			}
		case wmrEscape:
			if len(rec) >= 10 && !embeddedEMFInvalid {
				escFn := binary.LittleEndian.Uint16(rec[6:8])
				byteCnt := int(binary.LittleEndian.Uint16(rec[8:10]))
				if escFn == wmfEscapeMFComment && byteCnt > 0 && 10+byteCnt <= len(rec) {
					esc := rec[10 : 10+byteCnt]
					maxEmbed := uint64(len(data))
					if len(esc) >= 34 && binary.LittleEndian.Uint32(esc[0:4]) == wmfCommentEMFSignature {
						curSz := uint64(binary.LittleEndian.Uint32(esc[22:26]))
						remSz := uint64(binary.LittleEndian.Uint32(esc[26:30]))
						totalSz := uint64(binary.LittleEndian.Uint32(esc[30:34]))
						if curSz == 0 || curSz > uint64(len(esc)-34) {
							embeddedEMFInvalid = true
						} else if totalSz > 0 {
							if totalSz > maxEmbed || curSz > totalSz || remSz > totalSz || curSz+remSz > totalSz {
								embeddedEMFInvalid = true
							} else if embeddedEMFTotal != 0 && embeddedEMFTotal != totalSz {
								embeddedEMFInvalid = true
							} else {
								embeddedEMFTotal = totalSz
								nextLen := uint64(len(embeddedEMF)) + curSz
								if nextLen > embeddedEMFTotal || nextLen+remSz > embeddedEMFTotal {
									embeddedEMFInvalid = true
								} else {
									embeddedEMF = append(embeddedEMF, esc[34:34+int(curSz)]...)
								}
							}
						} else if uint64(len(embeddedEMF))+curSz <= maxEmbed {
							embeddedEMF = append(embeddedEMF, esc[34:34+int(curSz)]...)
						} else {
							embeddedEMFInvalid = true
						}
					} else if len(esc) >= 88 && binary.LittleEndian.Uint32(esc[0:4]) == emrHeader && binary.LittleEndian.Uint32(esc[40:44]) == emfSignature {
						if uint64(len(embeddedEMF))+uint64(len(esc)) <= maxEmbed {
							embeddedEMF = append(embeddedEMF, esc...)
						} else {
							embeddedEMFInvalid = true
						}
					}
				}
			}
		case wmrSelectClipRegion:
			if len(rec) >= 8 {
				rgnIdx := int(binary.LittleEndian.Uint16(rec[6:8]))
				dc.clips = nil
				dc.hasClip = false
				dc.clipEmpty = false
				dc.clipComplement = false
				dc.clipPath = gfxgo.Path{}
				if rgnIdx >= 0 && rgnIdx < len(objects) && occupied[rgnIdx] && objects[rgnIdx].Kind == 4 && !objects[rgnIdx].Region.Empty() {
					cp := objects[rgnIdx].Region
					dc.clips = []mfClipItem{newClip(cp, gfxgo.FillNonZero)}
					dc.clipPath = cp
					dc.hasClip = true
				}
				syncClips()
			}
		case wmrPatBlt:
			if len(rec) >= 18 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				h := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				w := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				yl := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				xl := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				p0, p1 := mapWMFPt(xl, yl), mapWMFPt(xl+w, yl+h)
				var pb gfxgo.PathBuilder
				pb.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				switch rop {
				case 0x00000042:
					elems = append(elems, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(gfxgo.Black), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
				case 0x00FF0062:
					elems = append(elems, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(gfxgo.White), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
				default:
					emitShape(pb.Build(), true, false)
				}
			}
		case wmrCreateFontIndirect:
			if len(rec) >= 24 {
				lf := rec[6:]
				lfH := math.Abs(float64(int16(binary.LittleEndian.Uint16(lf[0:2]))))
				lfEsc := float64(int16(binary.LittleEndian.Uint16(lf[4:6]))) / 10.0
				lfWeight := int16(binary.LittleEndian.Uint16(lf[8:10]))
				lfItalic := lf[10] != 0
				lfUnderline := lf[11] != 0
				lfStrike := lf[12] != 0
				fam := decodeANSIString(lf[18:])
				if fam == "" {
					fam = "Arial"
				}
				if lfH <= 0 {
					lfH = 12
				}
				allocObj(mfObject{
					Kind: 3,
					Font: mfFont{
						Family:     fam,
						Height:     lfH,
						Escapement: lfEsc,
						Bold:       lfWeight >= 700,
						Italic:     lfItalic,
						Underline:  lfUnderline,
						Strikeout:  lfStrike,
					},
				})
			}
		case wmrSelectObject:
			if len(rec) >= 8 {
				idx := int(binary.LittleEndian.Uint16(rec[6:8]))
				if idx >= 0 && idx < len(objects) && occupied[idx] {
					switch objects[idx].Kind {
					case 1:
						dc.pen = objects[idx].Pen
					case 2:
						dc.brush = objects[idx].Brush
					case 3:
						dc.font = objects[idx].Font
					case 4:
						dc.clips = nil
						dc.hasClip = false
						dc.clipEmpty = false
						dc.clipComplement = false
						dc.clipPath = gfxgo.Path{}
						if !objects[idx].Region.Empty() {
							cp := objects[idx].Region
							dc.clips = []mfClipItem{newClip(cp, gfxgo.FillNonZero)}
							dc.clipPath = cp
							dc.hasClip = true
						}
						syncClips()
					}
				}
			}
		case wmrDeleteObject:
			if len(rec) >= 8 {
				idx := int(binary.LittleEndian.Uint16(rec[6:8]))
				if idx >= 0 && idx < len(occupied) {
					occupied[idx] = false
				}
			}
		case wmrMoveTo:
			if len(rec) >= 10 {
				dc.curY = float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				dc.curX = float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
			}
		case wmrLineTo:
			if len(rec) >= 10 {
				ny := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				nx := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				var pb gfxgo.PathBuilder
				pb.MoveTo(mapWMFPt(dc.curX, dc.curY))
				pb.LineTo(mapWMFPt(nx, ny))
				dc.curX, dc.curY = nx, ny
				emitShape(pb.Build(), false, true)
			}
		case wmrRectangle:
			if len(rec) >= 14 {
				bottom := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				right := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				top := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				left := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				p0, p1 := mapWMFPt(left, top), mapWMFPt(right, bottom)
				var pb gfxgo.PathBuilder
				pb.AddRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y))
				emitShape(pb.Build(), true, true)
			}
		case wmrEllipse:
			if len(rec) >= 14 {
				bottom := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				right := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				top := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				left := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				p0, p1 := mapWMFPt(left, top), mapWMFPt(right, bottom)
				r := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var pb gfxgo.PathBuilder
				pb.AddEllipse(r.Center(), r.Width()*0.5, r.Height()*0.5)
				emitShape(pb.Build(), true, true)
			}
		case wmrRoundRect:
			if len(rec) >= 18 {
				eh := math.Abs(float64(int16(binary.LittleEndian.Uint16(rec[6:8]))))
				ew := math.Abs(float64(int16(binary.LittleEndian.Uint16(rec[8:10]))))
				bottom := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				right := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				top := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				left := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				p0, p1 := mapWMFPt(left, top), mapWMFPt(right, bottom)
				sx, sy := wmfScale()
				var pb gfxgo.PathBuilder
				pb.AddRoundRect(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y), ew*sx*0.5, eh*sy*0.5)
				emitShape(pb.Build(), true, true)
			}
		case wmrArc, wmrChord, wmrPie:
			if len(rec) >= 22 {
				ye := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				xe := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				ys := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				xs := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				bottom := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				right := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				top := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				left := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				p0, p1 := mapWMFPt(left, top), mapWMFPt(right, bottom)
				sr, er := mapWMFPt(xs, ys), mapWMFPt(xe, ye)
				var mode uint8
				doFill := false
				if fn == wmrChord {
					mode = 1
					doFill = true
				} else if fn == wmrPie {
					mode = 2
					doFill = true
				}
				arcPath, _ := buildGDIArcPath(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y), sr, er, false, mode, true)
				emitShape(arcPath, doFill, true)
			}
		case wmrPolygon, wmrPolyline:
			if len(rec) >= 8 {
				cnt := int(binary.LittleEndian.Uint16(rec[6:8]))
				if cnt >= 2 && 8+cnt*4 <= len(rec) {
					pts := make([]gfxgo.Point, cnt)
					for i := 0; i < cnt; i++ {
						x := float64(int16(binary.LittleEndian.Uint16(rec[8+i*4 : 10+i*4])))
						y := float64(int16(binary.LittleEndian.Uint16(rec[10+i*4 : 12+i*4])))
						pts[i] = mapWMFPt(x, y)
					}
					var pb gfxgo.PathBuilder
					closed := fn == wmrPolygon
					appendPolygonToBuilder(&pb, pts, closed)
					emitShape(pb.Build(), closed, true)
				}
			}
		case wmrPolyPolygon:
			if len(rec) >= 8 {
				nPolys := int(binary.LittleEndian.Uint16(rec[6:8]))
				ptOffU := 8 + uint64(nPolys)*2
				if nPolys > 0 && ptOffU <= uint64(len(rec)) {
					var pb gfxgo.PathBuilder
					curU := ptOffU
					for i := 0; i < nPolys; i++ {
						cU := uint64(binary.LittleEndian.Uint16(rec[8+i*2 : 10+i*2]))
						if !mfArrayRangeInBounds(len(rec), curU, cU, 4) {
							break
						}
						c := int(cU)
						cur := int(curU)
						if c > 0 {
							pts := make([]gfxgo.Point, c)
							for j := 0; j < c; j++ {
								x := float64(int16(binary.LittleEndian.Uint16(rec[cur+j*4 : cur+j*4+2])))
								y := float64(int16(binary.LittleEndian.Uint16(rec[cur+j*4+2 : cur+j*4+4])))
								pts[j] = mapWMFPt(x, y)
							}
							appendPolygonToBuilder(&pb, pts, true)
						}
						curU += cU * 4
					}
					emitShape(pb.Build(), true, true)
				}
			}
		case wmrTextOut:
			if len(rec) >= 8 {
				nLen := int(binary.LittleEndian.Uint16(rec[6:8]))
				padded := nLen + (nLen & 1)
				if nLen > 0 && 8+padded+4 <= len(rec) {
					text := decodeANSIString(rec[8 : 8+nLen])
					ry := float64(int16(binary.LittleEndian.Uint16(rec[8+padded : 10+padded])))
					rx := float64(int16(binary.LittleEndian.Uint16(rec[10+padded : 12+padded])))
					if dc.textAlign&emfTextAlignUpdateCP != 0 {
						rx, ry = dc.curX, dc.curY
					}
					pt := mapWMFPt(rx, ry)
					_, sy := wmfScale()
					if st := dc.buildGDITextAtPoint(fonts, pt, sy, text, nil); st != nil {
						elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
					}
				}
			}
		case wmrExtTextOut:
			if len(rec) >= 14 {
				ry := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				rx := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				nLen := int(binary.LittleEndian.Uint16(rec[10:12]))
				fOpts := uint32(binary.LittleEndian.Uint16(rec[12:14]))
				off := 14
				var clipRect gfxgo.Rect
				hasRcl := false
				if fOpts&(emfEtoOpaque|emfEtoClipped) != 0 && off+8 <= len(rec) {
					x0 := float64(int16(binary.LittleEndian.Uint16(rec[off : off+2])))
					y0 := float64(int16(binary.LittleEndian.Uint16(rec[off+2 : off+4])))
					x1 := float64(int16(binary.LittleEndian.Uint16(rec[off+4 : off+6])))
					y1 := float64(int16(binary.LittleEndian.Uint16(rec[off+6 : off+8])))
					cp0, cp1 := mapWMFPt(x0, y0), mapWMFPt(x1, y1)
					clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
					hasRcl = !clipRect.Empty()
					off += 8
				}
				if fOpts&emfEtoOpaque != 0 && hasRcl {
					var pb gfxgo.PathBuilder
					pb.AddRect(clipRect)
					elems = append(elems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(dc.bkColor), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
				if nLen > 0 && off+nLen <= len(rec) {
					text := decodeANSIString(rec[off : off+nLen])
					padded := nLen + (nLen & 1)
					dxOff := off + padded
					sx, sy := wmfScale()
					var dxArr []float64
					if dxOff+nLen*2 <= len(rec) {
						dxArr = make([]float64, nLen)
						for i := 0; i < nLen; i++ {
							dxArr[i] = float64(int16(binary.LittleEndian.Uint16(rec[dxOff+i*2:dxOff+i*2+2]))) * sx
						}
					}
					if dc.textAlign&emfTextAlignUpdateCP != 0 {
						rx, ry = dc.curX, dc.curY
					}
					if st := dc.buildGDITextAtPoint(fonts, mapWMFPt(rx, ry), sy, text, dxArr); st != nil {
						if fOpts&emfEtoClipped != 0 && hasRcl {
							var cpb gfxgo.PathBuilder
							cpb.AddRect(clipRect)
							elems = append(elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}})
							elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
							elems = append(elems, SceneElement{Kind: SceneElementClipPop})
						} else {
							elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
						}
					}
				}
			}
		case wmrStretchDIB:
			if len(rec) >= 28 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcH := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				srcW := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[24:26])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[26:28])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				bmi, bits, hasDIB := splitWMFDIBParts(rec[28:])
				if !hasDIB {
					bmi, bits = nil, nil
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, bmi, bits, nil, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case wmrDIBStretchBlt:
			noBitmap := rdWordsU == uint64(fn>>8)+3
			if noBitmap && len(rec) >= 28 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcH := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcW := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[24:26])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[26:28])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, nil, nil, nil, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			} else if !noBitmap && len(rec) >= 26 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcH := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcW := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[24:26])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				bmi, bits, hasDIB := splitWMFDIBParts(rec[26:])
				if !hasDIB {
					bmi, bits = nil, nil
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, bmi, bits, nil, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case wmrDIBBitBlt:
			noBitmap := rdWordsU == uint64(fn>>8)+3
			if noBitmap && len(rec) >= 24 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, nil, nil, nil, srcX, srcY, dstW, dstH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			} else if !noBitmap && len(rec) >= 22 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				bmi, bits, hasDIB := splitWMFDIBParts(rec[22:])
				if !hasDIB {
					bmi, bits = nil, nil
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, bmi, bits, nil, srcX, srcY, dstW, dstH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case wmrBitBlt:
			noBitmap := rdWordsU == uint64(fn>>8)+3
			if noBitmap && len(rec) >= 24 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, nil, nil, nil, srcX, srcY, dstW, dstH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			} else if !noBitmap && len(rec) >= 22 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var srcSurf *gfxgo.Surface
				if len(rec) > 22 {
					srcSurf, _, _, _ = decodeWMFBitmap16ToSurfaceBudget(rec[22:], dc.textColor, dc.bkColor, budget)
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, nil, nil, srcSurf, srcX, srcY, dstW, dstH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case wmrStretchBlt:
			noBitmap := rdWordsU == uint64(fn>>8)+3
			if noBitmap && len(rec) >= 28 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcH := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcW := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[24:26])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[26:28])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, nil, nil, nil, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			} else if !noBitmap && len(rec) >= 26 {
				rop := binary.LittleEndian.Uint32(rec[6:10])
				srcH := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcW := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				dstH := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstW := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[24:26])))
				p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+dstW, dstY+dstH)
				dstRect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var srcSurf *gfxgo.Surface
				if len(rec) > 26 {
					srcSurf, _, _, _ = decodeWMFBitmap16ToSurfaceBudget(rec[26:], dc.textColor, dc.bkColor, budget)
				}
				if el, ok := emitMetafileROPBitmapBudget(elems, rop, nil, nil, srcSurf, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget); ok {
					elems = append(elems, el)
				}
			}
		case wmrPlgBlt:
			if len(rec) >= 26 {
				srcH := float64(int16(binary.LittleEndian.Uint16(rec[6:8])))
				srcW := float64(int16(binary.LittleEndian.Uint16(rec[8:10])))
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[10:12])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				p2 := mapWMFPt(float64(int16(binary.LittleEndian.Uint16(rec[16:18]))), float64(int16(binary.LittleEndian.Uint16(rec[14:16]))))
				p1 := mapWMFPt(float64(int16(binary.LittleEndian.Uint16(rec[20:22]))), float64(int16(binary.LittleEndian.Uint16(rec[18:20]))))
				p0 := mapWMFPt(float64(int16(binary.LittleEndian.Uint16(rec[24:26]))), float64(int16(binary.LittleEndian.Uint16(rec[22:24]))))
				ux, uy := p1.X-p0.X, p1.Y-p0.Y
				vx, vy := p2.X-p0.X, p2.Y-p0.Y
				paraMat := gfxgo.Affine(ux, uy, vx, vy, p0.X, p0.Y)
				payload := rec[26:]
				if imgData, imgFmt, bmi, ok := splitWMFDIBToImage(payload); ok {
					elems = append(elems, SceneElement{
						Kind: SceneElementImage,
						Image: &SceneImage{
							Data:    imgData,
							Format:  imgFmt,
							Bounds:  gfxgo.RectXYWH(0, 0, 1, 1),
							Crop:    extractDIBCropRect(bmi, srcX, srcY, srcW, srcH),
							Matrix:  paraMat,
							Opacity: 1,
						},
					})
				} else if surf, bw, bh, ok := decodeWMFBitmap16ToSurfaceBudget(payload, dc.textColor, dc.bkColor, budget); ok {
					var crop gfxgo.Rect
					if bw > 0 && bh > 0 && srcW > 0 && srcH > 0 && (srcX > 0 || srcY > 0 || srcW < float64(bw) || srcH < float64(bh)) {
						x0, y0 := clamp01(srcX/float64(bw)), clamp01(srcY/float64(bh))
						x1, y1 := clamp01((srcX+srcW)/float64(bw)), clamp01((srcY+srcH)/float64(bh))
						if x1 > x0 && y1 > y0 {
							crop = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
						}
					}
					elems = append(elems, SceneElement{
						Kind: SceneElementImage,
						Image: &SceneImage{
							Format:  "png",
							Bounds:  gfxgo.RectXYWH(0, 0, 1, 1),
							Crop:    crop,
							Matrix:  paraMat,
							Opacity: 1,
							bitmap:  &scenePredecodedBitmap{surf: surf},
						},
					})
				}
			}
		case wmrSetDIBToDev:
			if len(rec) >= 24 {
				srcY := float64(int16(binary.LittleEndian.Uint16(rec[12:14])))
				srcX := float64(int16(binary.LittleEndian.Uint16(rec[14:16])))
				h := float64(int16(binary.LittleEndian.Uint16(rec[16:18])))
				w := float64(int16(binary.LittleEndian.Uint16(rec[18:20])))
				dstY := float64(int16(binary.LittleEndian.Uint16(rec[20:22])))
				dstX := float64(int16(binary.LittleEndian.Uint16(rec[22:24])))
				if imgData, imgFmt, bmi, ok := splitWMFDIBToImage(rec[24:]); ok {
					p0, p1 := mapWMFPt(dstX, dstY), mapWMFPt(dstX+w, dstY+h)
					elems = append(elems, SceneElement{
						Kind: SceneElementImage,
						Image: &SceneImage{
							Data:    imgData,
							Format:  imgFmt,
							Bounds:  normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y),
							Crop:    extractDIBCropRect(bmi, srcX, srcY, w, h),
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						},
					})
				}
			}
		}
	}
	popClipsTo(0)
	if !embeddedEMFInvalid && len(embeddedEMF) >= 88 && depth+1 < metafileMaxNestDepth {
		if binary.LittleEndian.Uint32(embeddedEMF[0:4]) == emrHeader && binary.LittleEndian.Uint32(embeddedEMF[40:44]) == emfSignature {
			hdrSize := binary.LittleEndian.Uint32(embeddedEMF[4:8])
			nBytes := binary.LittleEndian.Uint32(embeddedEMF[48:52])
			validLen := hdrSize >= 88 && uint64(hdrSize) <= uint64(len(embeddedEMF)) && (nBytes == 0 || uint64(nBytes) <= uint64(len(embeddedEMF)))
			if validLen && (embeddedEMFTotal == 0 || uint64(len(embeddedEMF)) <= embeddedEMFTotal) {
				if sub, ok := parseEMFOrEMFPlusToSceneBudget(embeddedEMF, targetW, targetH, fonts, depth+1, budget); ok && len(sub) > 0 {
					return sub, true
				}
			}
		}
	}
	if len(elems) == 0 {
		return nil, false
	}
	srcBounds := headerBounds
	if srcBounds.Empty() && dc.hasWinExt {
		if dc.hasVpExt {
			srcBounds = normalizeRectBounds(dc.vpOrgX, dc.vpOrgY, dc.vpOrgX+dc.vpExtX, dc.vpOrgY+dc.vpExtY)
		} else {
			srcBounds = gfxgo.RectXYWH(0, 0, math.Abs(dc.winExtX), math.Abs(dc.winExtY))
		}
	}
	return normalizeMetafileSceneElements(elems, srcBounds, targetW, targetH), true
}

// splitWMFDIBToImage 从WMF记录尾部连续DIB数据分离BITMAPINFO与像素并返回图像字节及对应格式名
// 入参: dib 连续DIB原始字节
// 返回: []byte 图像文件字节, string 图像格式名("bmp"/"jpeg"/"png"), []byte 分离出的BITMAPINFO头字节, bool 是否分离并转换成功
func splitWMFDIBToImage(dib []byte) ([]byte, string, []byte, bool) {
	bmi, bits, ok := splitWMFDIBParts(dib)
	if !ok {
		return nil, "", nil, false
	}
	data, fmtName, ok := dibToImageBytes(bmi, bits)
	return data, fmtName, bmi, ok
}

// computeSceneElementsBounds 计算场景元素序列的并集几何边界
// 入参: elems 待测量的场景元素切片
// 返回: gfxgo.Rect 所有可见元素的联合外接矩形
func computeSceneElementsBounds(elems []SceneElement) gfxgo.Rect {
	var b gfxgo.Rect
	for _, el := range elems {
		switch el.Kind {
		case SceneElementPath:
			if el.Path != nil && !el.Path.Path.Empty() {
				pb := el.Path.Path.Bounds()
				if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
					pb = pb.Transform(el.Path.Matrix)
				}
				b = b.Union(pb)
			}
		case SceneElementText:
			if el.Text != nil {
				tb := gfxgo.RectXYWH(el.Text.X, el.Text.Y, math.Max(el.Text.Width, 1), math.Max(el.Text.Height, 1))
				if !el.Text.Matrix.IsZero() && !el.Text.Matrix.IsIdentity() {
					tb = tb.Transform(el.Text.Matrix)
				}
				b = b.Union(tb)
			}
		case SceneElementImage:
			if el.Image != nil && !el.Image.Bounds.Empty() {
				ib := el.Image.Bounds
				if !el.Image.Matrix.IsZero() && !el.Image.Matrix.IsIdentity() {
					ib = ib.Transform(el.Image.Matrix)
				}
				b = b.Union(ib)
			}
		}
	}
	return b
}

// transformScenePaint 对场景画刷中的渐变端点、半径与包围盒应用仿射变换矩阵
// 入参: p 待变换的场景画刷, m 仿射变换矩阵, avgScale 平均缩放系数
// 返回: ScenePaint 变换后的场景画刷
func transformScenePaint(p ScenePaint, m gfxgo.Matrix, avgScale float64) ScenePaint {
	switch p.Kind {
	case ScenePaintLinear:
		p.Start = m.TransformPoint(p.Start)
		p.End = m.TransformPoint(p.End)
	case ScenePaintRadial:
		p.Start = m.TransformPoint(p.Start)
		p.End = m.TransformPoint(p.End)
		p.Radius = math.Max(p.Radius*avgScale, 0.5)
		if !p.Bounds.Empty() {
			p.Bounds = p.Bounds.Transform(m)
		}
	case ScenePaintPathGradient, ScenePaintImage:
		if !p.Bounds.Empty() {
			p.Bounds = p.Bounds.Transform(m)
		}
	}
	return p
}

// translateMetafileElements 对展开后的图元场景元素序列整体平移(dx,dy)以便并入扁平设备坐标流
// 入参: elems 待平移的场景元素切片, dx 横向平移量, dy 纵向平移量
// 返回: []SceneElement 平移后的场景元素切片
func translateMetafileElements(elems []SceneElement, dx, dy float64) []SceneElement {
	if len(elems) == 0 || (dx == 0 && dy == 0) {
		return elems
	}
	m := gfxgo.Translate(dx, dy)
	out := make([]SceneElement, len(elems))
	for i, el := range elems {
		switch el.Kind {
		case SceneElementPath:
			if el.Path == nil {
				out[i] = el
				continue
			}
			cp := *el.Path
			cp.Path = cp.Path.Transform(m)
			cp.Fill = transformScenePaint(cp.Fill, m, 1)
			if cp.Stroke != nil {
				st := *cp.Stroke
				st.Paint = transformScenePaint(st.Paint, m, 1)
				cp.Stroke = &st
			}
			out[i] = SceneElement{Kind: SceneElementPath, Path: &cp}
		case SceneElementClipPush:
			if el.Clip == nil {
				out[i] = el
				continue
			}
			cc := *el.Clip
			cc.Path = cc.Path.Transform(m)
			out[i] = SceneElement{Kind: SceneElementClipPush, Clip: &cc}
		case SceneElementImage:
			if el.Image == nil {
				out[i] = el
				continue
			}
			ci := *el.Image
			if ci.Matrix.IsZero() || ci.Matrix.IsIdentity() {
				ci.Bounds = ci.Bounds.Transform(m)
			} else {
				ci.Matrix = m.Mul(ci.Matrix)
			}
			out[i] = SceneElement{Kind: SceneElementImage, Image: &ci}
		case SceneElementText:
			if el.Text == nil {
				out[i] = el
				continue
			}
			ct := *el.Text
			if ct.Matrix.IsZero() || ct.Matrix.IsIdentity() {
				ct.X += dx
				ct.Y += dy
				ct.Baseline += dy
			} else {
				ct.Matrix = m.Mul(ct.Matrix)
			}
			out[i] = SceneElement{Kind: SceneElementText, Text: &ct}
		default:
			out[i] = el
		}
	}
	return out
}

// normalizeMetafileSceneElements 将图元场景元素序列按源边界平移缩放至[0,targetW]x[0,targetH]
// 入参: elems 原始设备坐标场景元素切片, bounds 源边界矩形(为空时自动计算), targetW 目标宽度, targetH 目标高度
// 返回: []SceneElement 归一化到目标尺寸的场景元素切片
func normalizeMetafileSceneElements(elems []SceneElement, bounds gfxgo.Rect, targetW, targetH float64) []SceneElement {
	if len(elems) == 0 || targetW <= 0 || targetH <= 0 {
		return elems
	}
	src := bounds
	if src.Empty() {
		src = computeSceneElementsBounds(elems)
	}
	if src.Empty() || src.Width() <= 1e-9 || src.Height() <= 1e-9 {
		return elems
	}
	sx := targetW / src.Width()
	sy := targetH / src.Height()
	avgScale := 0.5 * (math.Abs(sx) + math.Abs(sy))
	m := gfxgo.Affine(sx, 0, 0, sy, -src.Min.X*sx, -src.Min.Y*sy)
	uniformScale := sx > 0 && sy > 0 && math.Abs(sx-sy) <= 0.03*avgScale
	out := make([]SceneElement, len(elems))
	for i, el := range elems {
		switch el.Kind {
		case SceneElementPath:
			if el.Path == nil {
				out[i] = el
				continue
			}
			cp := *el.Path
			fullM := m
			if !cp.Matrix.IsZero() && !cp.Matrix.IsIdentity() {
				fullM = m.Mul(cp.Matrix)
			}
			cp.Path = cp.Path.Transform(fullM)
			cp.Matrix = gfxgo.Identity()
			cp.Fill = transformScenePaint(cp.Fill, fullM, avgScale)
			if cp.Stroke != nil {
				st := *cp.Stroke
				st.Paint = transformScenePaint(st.Paint, fullM, avgScale)
				st.Width = math.Max(st.Width*avgScale, 0.25)
				st.DashOffset *= avgScale
				if len(st.Dash) > 0 {
					scaled := make([]float64, len(st.Dash))
					for j, d := range st.Dash {
						scaled[j] = math.Max(d*avgScale, 0.25)
					}
					st.Dash = scaled
				}
				cp.Stroke = &st
			}
			out[i] = SceneElement{Kind: SceneElementPath, Path: &cp}
		case SceneElementClipPush:
			if el.Clip == nil {
				out[i] = el
				continue
			}
			cc := *el.Clip
			fullM := m
			if !cc.Matrix.IsZero() && !cc.Matrix.IsIdentity() {
				fullM = m.Mul(cc.Matrix)
			}
			cc.Path = cc.Path.Transform(fullM)
			cc.Matrix = gfxgo.Identity()
			out[i] = SceneElement{Kind: SceneElementClipPush, Clip: &cc}
		case SceneElementImage:
			if el.Image == nil {
				out[i] = el
				continue
			}
			ci := *el.Image
			if (ci.Matrix.IsZero() || ci.Matrix.IsIdentity()) && sx > 0 && sy > 0 {
				ci.Bounds = ci.Bounds.Transform(m)
				ci.Matrix = gfxgo.Identity()
			} else {
				if ci.Matrix.IsZero() {
					ci.Matrix = gfxgo.Identity()
				}
				ci.Matrix = m.Mul(ci.Matrix)
			}
			out[i] = SceneElement{Kind: SceneElementImage, Image: &ci}
		case SceneElementText:
			if el.Text == nil {
				out[i] = el
				continue
			}
			ct := *el.Text
			if uniformScale && (ct.Matrix.IsZero() || ct.Matrix.IsIdentity()) {
				pt := m.TransformPoint(gfxgo.Pt(ct.X, ct.Y))
				basePt := m.TransformPoint(gfxgo.Pt(ct.X, ct.Baseline))
				ct.X = pt.X
				ct.Y = pt.Y
				ct.Baseline = basePt.Y
				ct.Width *= sx
				ct.Height *= sy
				ct.FontSize *= avgScale
				ct.CharSpacing *= sx
				if len(ct.Glyphs) > 0 {
					gs := make([]SceneGlyph, len(ct.Glyphs))
					copy(gs, ct.Glyphs)
					for j := range gs {
						gs[j].X *= sx
						gs[j].XOffset *= sx
						gs[j].YOffset *= sy
						gs[j].Advance *= sx
					}
					ct.Glyphs = gs
				}
				if ct.Fill != nil {
					fp := transformScenePaint(*ct.Fill, m, avgScale)
					ct.Fill = &fp
				}
				ct.Matrix = gfxgo.Identity()
			} else {
				if ct.Matrix.IsZero() {
					ct.Matrix = gfxgo.Identity()
				}
				ct.Matrix = m.Mul(ct.Matrix)
			}
			out[i] = SceneElement{Kind: SceneElementText, Text: &ct}
		default:
			out[i] = el
		}
	}
	return out
}

// emfpMatrixAvgScale 返回仿射矩阵两正交轴的等效平均缩放比例（单位矩阵返回1）
// 入参: m 仿射变换矩阵
// 返回: float64 等效平均缩放比例
func emfpMatrixAvgScale(m gfxgo.Matrix) float64 {
	if m.IsZero() || m.IsIdentity() {
		return 1.0
	}
	a := m.AffineParams()
	sx := math.Hypot(a[0], a[1])
	sy := math.Hypot(a[2], a[3])
	s := 0.5 * (sx + sy)
	if s <= 1e-6 || math.IsNaN(s) || math.IsInf(s, 0) {
		return 1.0
	}
	return s
}

// splitWMFDIBParts 从WMF连续DIB字节分离BITMAPINFO与像素字节切片
// 入参: dib 连续DIB原始字节
// 返回: []byte BITMAPINFO字节, []byte 像素字节, bool 是否分离成功
func splitWMFDIBParts(dib []byte) ([]byte, []byte, bool) {
	if len(dib) < 16 {
		return nil, nil, false
	}
	hdrSizeU := uint64(binary.LittleEndian.Uint32(dib[0:4]))
	if hdrSizeU < 12 || hdrSizeU > uint64(len(dib)) {
		return nil, nil, false
	}
	var palBytesU uint64
	if hdrSizeU == 12 {
		bpp := binary.LittleEndian.Uint16(dib[10:12])
		if bpp <= 8 && bpp > 0 {
			palBytesU = (uint64(1) << bpp) * 3
		}
	} else if hdrSizeU >= 40 {
		bpp := binary.LittleEndian.Uint16(dib[14:16])
		comp := binary.LittleEndian.Uint32(dib[16:20])
		clrUsed := binary.LittleEndian.Uint32(dib[32:36])
		if comp != dibCompJPEG && comp != dibCompPNG {
			if bpp <= 8 && bpp > 0 {
				entriesU := uint64(clrUsed)
				if entriesU == 0 {
					entriesU = uint64(1) << bpp
				}
				palBytesU = entriesU * 4
			} else if comp == 3 && hdrSizeU == 40 {
				palBytesU = 12
			}
		}
	}
	if !mfRangeInBounds(len(dib), hdrSizeU, palBytesU) {
		return nil, nil, false
	}
	infoLenU := hdrSizeU + palBytesU
	if infoLenU >= uint64(len(dib)) {
		return nil, nil, false
	}
	infoLen := int(infoLenU)
	return dib[:infoLen], dib[infoLen:], true
}

// buildMonoBrushBMP 为EMR_CREATEMONOBRUSH单色DIB构造带前景色与背景色双色调色板的标准BMP字节
// 入参: bmi 单色BITMAPINFO字节, bits 像素数据字节, fgCol 当前文本前景色, bgCol 当前背景色
// 返回: []byte 标准BMP文件字节, bool 是否构造成功
func buildMonoBrushBMP(bmi, bits []byte, fgCol, bgCol gfxgo.Color) ([]byte, bool) {
	if len(bmi) < 40 || len(bits) == 0 {
		return dibToBMPBytes(bmi, bits)
	}
	hdrSize := binary.LittleEndian.Uint32(bmi[0:4])
	bpp := binary.LittleEndian.Uint16(bmi[14:16])
	if hdrSize == 40 && bpp == 1 && len(bmi) < 48 {
		fullBMI := make([]byte, 48)
		copy(fullBMI[:40], bmi[:40])
		binary.LittleEndian.PutUint32(fullBMI[32:36], 2)
		fullBMI[40] = uint8(clamp01(float64(bgCol.B)) * 255)
		fullBMI[41] = uint8(clamp01(float64(bgCol.G)) * 255)
		fullBMI[42] = uint8(clamp01(float64(bgCol.R)) * 255)
		fullBMI[43] = 0
		fullBMI[44] = uint8(clamp01(float64(fgCol.B)) * 255)
		fullBMI[45] = uint8(clamp01(float64(fgCol.G)) * 255)
		fullBMI[46] = uint8(clamp01(float64(fgCol.R)) * 255)
		fullBMI[47] = 0
		return dibToBMPBytes(fullBMI, bits)
	}
	return dibToBMPBytes(bmi, bits)
}

// decodeDIBToSurfaceBudget 按统一限额与共享表面预算将DIB头与像素字节解码为预乘RGBA8像素表面
// 入参: bmi BITMAPINFO头字节, bits 像素字节, budget 共享表面预算指针
// 返回: *gfxgo.Surface 解码后的像素表面, bool 是否解码成功
func decodeDIBToSurfaceBudget(bmi, bits []byte, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	bmp, ok := dibToBMPBytes(bmi, bits)
	if !ok {
		return nil, false
	}
	rgba, _, err := baseimg.Decode(bmp)
	if err != nil || rgba == nil {
		return nil, false
	}
	return mfSurfaceFromRGBA(rgba, budget)
}

// decodeWMFBitmap16ToSurfaceBudget 按统一单表面限额与共享表面预算将WMF Bitmap16结构解码为预乘RGBA8像素表面
// 入参: b Bitmap16原始字节切片, fgCol 1bpp位为0时的前景色, bgCol 1bpp位为1时的背景色, budget 共享表面预算指针
// 返回: *gfxgo.Surface 解码后的像素表面, int 图像宽度, int 图像高度, bool 是否解码成功
func decodeWMFBitmap16ToSurfaceBudget(b []byte, fgCol, bgCol gfxgo.Color, budget *mfSurfaceBudget) (*gfxgo.Surface, int, int, bool) {
	if len(b) < 10 {
		return nil, 0, 0, false
	}
	w := int(int16(binary.LittleEndian.Uint16(b[2:4])))
	h := int(int16(binary.LittleEndian.Uint16(b[4:6])))
	widthBytes := int(int16(binary.LittleEndian.Uint16(b[6:8])))
	bpp := int(b[9])
	if w <= 0 || h <= 0 || widthBytes <= 0 {
		return nil, 0, 0, false
	}
	if _, ok := mfCanReserveSurface(w, h, budget); !ok {
		return nil, 0, 0, false
	}
	pix := b[10:]
	hiNeed, needPix := bits.Mul64(uint64(widthBytes), uint64(h))
	if hiNeed != 0 || uint64(len(pix)) < needPix {
		return nil, 0, 0, false
	}
	surf, ok := mfNewSurface(w, h, budget)
	if !ok {
		return nil, 0, 0, false
	}
	ega16 := [16]gfxgo.Color{
		rgb8Color(0, 0, 0), rgb8Color(128, 0, 0), rgb8Color(0, 128, 0), rgb8Color(128, 128, 0),
		rgb8Color(0, 0, 128), rgb8Color(128, 0, 128), rgb8Color(0, 128, 128), rgb8Color(192, 192, 192),
		rgb8Color(128, 128, 128), rgb8Color(255, 0, 0), rgb8Color(0, 255, 0), rgb8Color(255, 255, 0),
		rgb8Color(0, 0, 255), rgb8Color(255, 0, 255), rgb8Color(0, 255, 255), rgb8Color(255, 255, 255),
	}
	for y := 0; y < h; y++ {
		row := pix[y*widthBytes : (y+1)*widthBytes]
		for x := 0; x < w; x++ {
			col := gfxgo.Black
			switch bpp {
			case 1:
				if x/8 < len(row) && (row[x/8]&(0x80>>uint(x&7))) != 0 {
					col = bgCol
				} else {
					col = fgCol
				}
			case 4:
				if x/2 < len(row) {
					var idx uint8
					if x&1 == 0 {
						idx = row[x/2] >> 4
					} else {
						idx = row[x/2] & 0x0F
					}
					col = ega16[idx&0x0F]
				}
			case 8:
				if x < len(row) {
					v := row[x]
					col = rgb8Color(v, v, v)
				}
			case 16:
				if x*2+1 < len(row) {
					v := binary.LittleEndian.Uint16(row[x*2 : x*2+2])
					r := uint8(((v >> 10) & 0x1F) * 255 / 31)
					g := uint8(((v >> 5) & 0x1F) * 255 / 31)
					bl := uint8((v & 0x1F) * 255 / 31)
					col = rgb8Color(r, g, bl)
				}
			case 24:
				if x*3+2 < len(row) {
					col = rgb8Color(row[x*3+2], row[x*3+1], row[x*3])
				}
			case 32:
				if x*4+3 < len(row) {
					col = rgb8Color(row[x*4+2], row[x*4+1], row[x*4])
				}
			}
			col.A = 1
			surf.SetPixelPremul(x, y, col)
		}
	}
	return surf, w, h, true
}

// evalROP3Byte 按GDI三元光栅操作码高字节真值表逐位计算单通道输出值
// 入参: ropIdx ROP3高字节索引, p 图案通道字节, s 源通道字节, d 目标通道字节
// 返回: uint8 按真值表合成后的字节结果
func evalROP3Byte(ropIdx, p, s, d uint8) uint8 {
	var out uint8
	for bit := uint8(0); bit < 8; bit++ {
		idx := (((p >> bit) & 1) << 2) | (((s >> bit) & 1) << 1) | ((d >> bit) & 1)
		if (ropIdx>>idx)&1 != 0 {
			out |= 1 << bit
		}
	}
	return out
}

// rop3UsesDest 判断ROP3光栅操作码是否依赖目标像素值
// 入参: ropIdx ROP3高字节真值表索引
// 返回: bool 是否依赖目标像素
func rop3UsesDest(ropIdx uint8) bool {
	return ((ropIdx >> 1) & 0x55) != (ropIdx & 0x55)
}

// rop3UsesSrc 判断ROP3光栅操作码是否依赖源像素值
// 入参: ropIdx ROP3高字节真值表索引
// 返回: bool 是否依赖源像素
func rop3UsesSrc(ropIdx uint8) bool {
	return ((ropIdx >> 2) & 0x33) != (ropIdx & 0x33)
}

// rop3UsesPat 判断ROP3光栅操作码是否依赖当前画刷图案像素值
// 入参: ropIdx ROP3高字节真值表索引
// 返回: bool 是否依赖画刷图案
func rop3UsesPat(ropIdx uint8) bool {
	return (ropIdx >> 4) != (ropIdx & 0x0F)
}

// renderSceneElemsToRegionSurface 按共享像素与离屏重绘预算将已有场景元素局部光栅化至指定设备矩形表面
// 入参: elems 已累积的场景元素列表, region 目标采样设备坐标矩形, w 离屏表面宽度, h 离屏表面高度, bg 默认背景色, fonts 字体目录, budget 共享表面预算指针
// 返回: *gfxgo.Surface 离屏光栅化表面, bool 是否生成成功
func renderSceneElemsToRegionSurface(elems []SceneElement, region gfxgo.Rect, w, h int, bg gfxgo.Color, fonts *fontCatalog, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	if w <= 0 || h <= 0 || region.Empty() || !mfRectFinite(region) {
		return nil, false
	}
	if _, ok := mfCanReserveSurface(w, h, budget); !ok {
		return nil, false
	}
	if !mfReserveOffscreenOp(budget, len(elems)) {
		return nil, false
	}
	if len(elems) == 0 {
		surf, ok := mfNewSurface(w, h, budget)
		if !ok || surf == nil {
			return nil, false
		}
		surf.Clear(bg)
		return surf, true
	}
	norm := normalizeMetafileSceneElements(elems, region, float64(w), float64(h))
	ps := &PageScene{
		Width:    float64(w),
		Height:   float64(h),
		Elements: norm,
	}
	rgba, err := renderSceneToRGBACore(context.Background(), ps, RenderOptions{DPI: 72, Background: &bg}, fonts, nil, nil)
	if err != nil || rgba == nil {
		return nil, false
	}
	return mfSurfaceFromRGBA(rgba, budget)
}

// surfacePixelUnpremul8 读取像素表面指定坐标的8位非预乘RGBA通道值
// 入参: surf 像素表面指针, x 像素横坐标, y 像素纵坐标
// 返回: uint8 红色, uint8 绿色, uint8 蓝色, uint8 透明度
func surfacePixelUnpremul8(surf *gfxgo.Surface, x, y int) (uint8, uint8, uint8, uint8) {
	if surf == nil || surf.Width <= 0 || surf.Height <= 0 {
		return 255, 255, 255, 255
	}
	if x < 0 {
		x = 0
	} else if x >= surf.Width {
		x = surf.Width - 1
	}
	if y < 0 {
		y = 0
	} else if y >= surf.Height {
		y = surf.Height - 1
	}
	c := surf.RGBA8At(x, y)
	if c.A == 0 {
		return 0, 0, 0, 0
	}
	if c.A == 255 {
		return c.R, c.G, c.B, 255
	}
	a := uint32(c.A)
	r := min(uint32(255), (uint32(c.R)*255+a/2)/a)
	g := min(uint32(255), (uint32(c.G)*255+a/2)/a)
	b := min(uint32(255), (uint32(c.B)*255+a/2)/a)
	return uint8(r), uint8(g), uint8(b), c.A
}

// emitMetafileROPBitmapBudget 按共享表面预算执行完整GDI ROP3光栅操作渲染
// 入参: elems 已绘制场景元素列表, rop GDI ROP3操作码, bmi 可选BITMAPINFO字节, bits 可选DIB像素字节, srcSurf 可选预解码源表面, srcX 源X, srcY 源Y, srcW 源宽, srcH 源高, dstRect 目标设备坐标矩形, dc 设备上下文, fonts 字体目录, budget 共享表面预算指针
// 返回: SceneElement 生成的场景图元, bool 是否生成有效图元
func emitMetafileROPBitmapBudget(elems []SceneElement, rop uint32, bmi, bits []byte, srcSurf *gfxgo.Surface, srcX, srcY, srcW, srcH float64, dstRect gfxgo.Rect, dc mfDC, fonts *fontCatalog, budget *mfSurfaceBudget) (SceneElement, bool) {
	if dstRect.Empty() {
		return SceneElement{}, false
	}
	ropIdx := uint8((rop >> 16) & 0xFF)
	if rop == 0 {
		ropIdx = 0xCC
	}
	useSrc := rop3UsesSrc(ropIdx)
	useDst := rop3UsesDest(ropIdx)
	usePat := rop3UsesPat(ropIdx)
	if !useSrc && !useDst {
		var pb gfxgo.PathBuilder
		pb.AddRect(dstRect)
		var fill ScenePaint
		switch ropIdx {
		case 0x00:
			fill = SolidScenePaint(gfxgo.Black)
		case 0xFF:
			fill = SolidScenePaint(gfxgo.White)
		case 0xF0:
			fill = dc.brushPaint()
		default:
			c := dc.brush.Color
			if ropIdx == 0x0F {
				c = gfxgo.Color{R: 1 - c.R, G: 1 - c.G, B: 1 - c.B, A: 1}
			}
			fill = SolidScenePaint(c)
		}
		if fill.Kind == ScenePaintNone {
			return SceneElement{}, false
		}
		return SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: fill, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		}, true
	}
	if ropIdx == 0xCC && len(bmi) > 0 && len(bits) > 0 {
		if imgData, imgFmt, ok := dibToImageBytes(bmi, bits); ok {
			return SceneElement{
				Kind: SceneElementImage,
				Image: &SceneImage{
					Data:    imgData,
					Format:  imgFmt,
					Bounds:  dstRect,
					Crop:    extractDIBCropRect(bmi, srcX, srcY, srcW, srcH),
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			}, true
		}
		return SceneElement{}, false
	}
	if useSrc && srcSurf == nil && len(bmi) > 0 && len(bits) > 0 {
		srcSurf, _ = decodeDIBToSurfaceBudget(bmi, bits, budget)
	}
	if useSrc && srcSurf == nil {
		return SceneElement{}, false
	}
	if ropIdx == 0xCC && srcSurf != nil {
		var crop gfxgo.Rect
		if srcW > 0 && srcH > 0 && (srcX > 0 || srcY > 0 || srcW < float64(srcSurf.Width) || srcH < float64(srcSurf.Height)) {
			x0, y0 := clamp01(srcX/float64(srcSurf.Width)), clamp01(srcY/float64(srcSurf.Height))
			x1, y1 := clamp01((srcX+srcW)/float64(srcSurf.Width)), clamp01((srcY+srcH)/float64(srcSurf.Height))
			if x1 > x0 && y1 > y0 {
				crop = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
			}
		}
		return SceneElement{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Format:  "png",
				Bounds:  dstRect,
				Crop:    crop,
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
				bitmap:  &scenePredecodedBitmap{surf: srcSurf},
			},
		}, true
	}
	fw, fh := dstRect.Width(), dstRect.Height()
	if !mfRectFinite(dstRect) || !isFiniteFloat(fw) || !isFiniteFloat(fh) || fw <= 0 || fh <= 0 {
		return SceneElement{}, false
	}
	if srcSurf != nil {
		sw := math.Abs(srcW)
		sh := math.Abs(srcH)
		if !isFiniteFloat(sw) || sw <= 0 {
			sw = float64(srcSurf.Width)
		}
		if !isFiniteFloat(sh) || sh <= 0 {
			sh = float64(srcSurf.Height)
		}
		if sw > fw {
			fw = sw
		}
		if sh > fh {
			fh = sh
		}
	}
	outW, outH, dimOK := mfScaleOffscreenDims(fw, fh, 1, 512)
	if !dimOK {
		return SceneElement{}, false
	}
	var dstSurf *gfxgo.Surface
	if useDst {
		bg := dc.bkColor
		if bg.A <= 0 {
			bg = gfxgo.White
		}
		var dstOK bool
		dstSurf, dstOK = renderSceneElemsToRegionSurface(elems, dstRect, outW, outH, bg, fonts, budget)
		if !dstOK || dstSurf == nil {
			return SceneElement{}, false
		}
	}
	pr, pg, pb := uint8(255), uint8(255), uint8(255)
	if usePat && !dc.brush.Null {
		pr = uint8(clamp01(float64(dc.brush.Color.R))*255 + 0.5)
		pg = uint8(clamp01(float64(dc.brush.Color.G))*255 + 0.5)
		pb = uint8(clamp01(float64(dc.brush.Color.B))*255 + 0.5)
	}
	outSurf, ok := mfNewSurface(outW, outH, budget)
	if !ok {
		return SceneElement{}, false
	}
	if !isFiniteFloat(srcX) {
		srcX = 0
	}
	if !isFiniteFloat(srcY) {
		srcY = 0
	}
	effSW, effSH := srcW, srcH
	if !isFiniteFloat(effSW) {
		effSW = 0
	}
	if !isFiniteFloat(effSH) {
		effSH = 0
	}
	if srcSurf != nil {
		if effSW <= 0 {
			effSW = float64(srcSurf.Width)
		}
		if effSH <= 0 {
			effSH = float64(srcSurf.Height)
		}
	}
	for y := 0; y < outH; y++ {
		for x := 0; x < outW; x++ {
			sr, sg, sb := uint8(0), uint8(0), uint8(0)
			if srcSurf != nil {
				sx := int(math.Floor(srcX + (float64(x)+0.5)*effSW/float64(outW)))
				sy := int(math.Floor(srcY + (float64(y)+0.5)*effSH/float64(outH)))
				sr, sg, sb, _ = surfacePixelUnpremul8(srcSurf, sx, sy)
			}
			dr, dg, db := uint8(255), uint8(255), uint8(255)
			if dstSurf != nil {
				dr, dg, db, _ = surfacePixelUnpremul8(dstSurf, x, y)
			}
			rr := evalROP3Byte(ropIdx, pr, sr, dr)
			gg := evalROP3Byte(ropIdx, pg, sg, dg)
			bb := evalROP3Byte(ropIdx, pb, sb, db)
			outSurf.SetPixelPremul(x, y, rgb8Color(rr, gg, bb))
		}
	}
	return SceneElement{
		Kind: SceneElementImage,
		Image: &SceneImage{
			Format:  "png",
			Bounds:  dstRect,
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
			bitmap:  &scenePredecodedBitmap{surf: outSurf},
		},
	}, true
}

// emitMetafileMaskBltBudget 按共享表面预算执行EMR_MASKBLT双ROP4掩码位图合成
// 入参: elems 已绘制场景元素列表, rop4 前背景双ROP4编码, srcSurf 源表面, maskSurf 掩码表面, srcX 源X, srcY 源Y, xMask 掩码X, yMask 掩码Y, srcW 源宽, srcH 源高, dstRect 目标设备坐标矩形, dc 设备上下文, fonts 字体目录, budget 共享表面预算指针
// 返回: SceneElement 合成后的场景图像元素, bool 是否合成成功
func emitMetafileMaskBltBudget(elems []SceneElement, rop4 uint32, srcSurf, maskSurf *gfxgo.Surface, srcX, srcY, xMask, yMask, srcW, srcH float64, dstRect gfxgo.Rect, dc mfDC, fonts *fontCatalog, budget *mfSurfaceBudget) (SceneElement, bool) {
	if dstRect.Empty() {
		return SceneElement{}, false
	}
	fgIdx := uint8((rop4 >> 16) & 0xFF)
	bgIdx := uint8((rop4 >> 24) & 0xFF)
	if rop4&0xFF000000 == 0 {
		bgIdx = 0xAA
	}
	if maskSurf == nil {
		return emitMetafileROPBitmapBudget(elems, rop4&0x00FFFFFF, nil, nil, srcSurf, srcX, srcY, srcW, srcH, dstRect, dc, fonts, budget)
	}
	fw, fh := dstRect.Width(), dstRect.Height()
	if !mfRectFinite(dstRect) || !isFiniteFloat(fw) || !isFiniteFloat(fh) || fw <= 0 || fh <= 0 {
		return SceneElement{}, false
	}
	if srcSurf != nil {
		if float64(srcSurf.Width) > fw {
			fw = float64(srcSurf.Width)
		}
		if float64(srcSurf.Height) > fh {
			fh = float64(srcSurf.Height)
		}
	}
	outW, outH, dimOK := mfScaleOffscreenDims(fw, fh, 1, 512)
	if !dimOK {
		return SceneElement{}, false
	}
	needDst := (fgIdx != 0xAA && rop3UsesDest(fgIdx)) || (bgIdx != 0xAA && rop3UsesDest(bgIdx))
	var dstSurf *gfxgo.Surface
	if needDst {
		bg := dc.bkColor
		if bg.A <= 0 {
			bg = gfxgo.White
		}
		var dstOK bool
		dstSurf, dstOK = renderSceneElemsToRegionSurface(elems, dstRect, outW, outH, bg, fonts, budget)
		if !dstOK || dstSurf == nil {
			return SceneElement{}, false
		}
	}
	pr := uint8(clamp01(float64(dc.brush.Color.R))*255 + 0.5)
	pg := uint8(clamp01(float64(dc.brush.Color.G))*255 + 0.5)
	pb := uint8(clamp01(float64(dc.brush.Color.B))*255 + 0.5)
	outSurf, ok := mfNewSurface(outW, outH, budget)
	if !ok {
		return SceneElement{}, false
	}
	if !isFiniteFloat(srcX) {
		srcX = 0
	}
	if !isFiniteFloat(srcY) {
		srcY = 0
	}
	if !isFiniteFloat(xMask) {
		xMask = 0
	}
	if !isFiniteFloat(yMask) {
		yMask = 0
	}
	effSW, effSH := srcW, srcH
	if !isFiniteFloat(effSW) {
		effSW = 0
	}
	if !isFiniteFloat(effSH) {
		effSH = 0
	}
	if srcSurf != nil {
		availSW := float64(srcSurf.Width)
		if srcX >= 0 && srcX < float64(srcSurf.Width) {
			availSW = float64(srcSurf.Width) - srcX
		} else if srcX >= float64(srcSurf.Width) {
			availSW = 1
		}
		if effSW <= 0 || effSW > availSW {
			effSW = availSW
		}
		availSH := float64(srcSurf.Height)
		if srcY >= 0 && srcY < float64(srcSurf.Height) {
			availSH = float64(srcSurf.Height) - srcY
		} else if srcY >= float64(srcSurf.Height) {
			availSH = 1
		}
		if effSH <= 0 || effSH > availSH {
			effSH = availSH
		}
	}
	maskW := float64(maskSurf.Width)
	if xMask >= 0 && xMask < float64(maskSurf.Width) {
		maskW = float64(maskSurf.Width) - xMask
	} else if xMask >= float64(maskSurf.Width) {
		maskW = 1
	}
	if srcW > 0 && srcW < maskW && xMask >= 0 {
		maskW = srcW
	}
	maskH := float64(maskSurf.Height)
	if yMask >= 0 && yMask < float64(maskSurf.Height) {
		maskH = float64(maskSurf.Height) - yMask
	} else if yMask >= float64(maskSurf.Height) {
		maskH = 1
	}
	if srcH > 0 && srcH < maskH && yMask >= 0 {
		maskH = srcH
	}
	for y := 0; y < outH; y++ {
		for x := 0; x < outW; x++ {
			mx := int(math.Floor(xMask + (float64(x)+0.5)*maskW/float64(outW)))
			my := int(math.Floor(yMask + (float64(y)+0.5)*maskH/float64(outH)))
			mr, mg, mb, _ := surfacePixelUnpremul8(maskSurf, mx, my)
			activeIdx := bgIdx
			if (uint32(mr) + uint32(mg) + uint32(mb)) >= 384 {
				activeIdx = fgIdx
			}
			if activeIdx == 0xAA {
				outSurf.SetPixelPremul(x, y, gfxgo.Transparent)
				continue
			}
			sr, sg, sb := uint8(0), uint8(0), uint8(0)
			if srcSurf != nil {
				sx := int(math.Floor(srcX + (float64(x)+0.5)*effSW/float64(outW)))
				sy := int(math.Floor(srcY + (float64(y)+0.5)*effSH/float64(outH)))
				sr, sg, sb, _ = surfacePixelUnpremul8(srcSurf, sx, sy)
			}
			dr, dg, db := uint8(255), uint8(255), uint8(255)
			if dstSurf != nil {
				dr, dg, db, _ = surfacePixelUnpremul8(dstSurf, x, y)
			}
			rr := evalROP3Byte(activeIdx, pr, sr, dr)
			gg := evalROP3Byte(activeIdx, pg, sg, dg)
			bb := evalROP3Byte(activeIdx, pb, sb, db)
			outSurf.SetPixelPremul(x, y, rgb8Color(rr, gg, bb))
		}
	}
	return SceneElement{
		Kind: SceneElementImage,
		Image: &SceneImage{
			Format:  "png",
			Bounds:  dstRect,
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
			bitmap:  &scenePredecodedBitmap{surf: outSurf},
		},
	}, true
}

// applyMaskToSurfaceBudget 按统一限额与共享表面预算使用单色掩码表面裁切源位图区域
// 入参: srcSurf 源表面, maskSurf 掩码表面, srcX 源X, srcY 源Y, xMask 掩码X, yMask 掩码Y, srcW 采样宽, srcH 采样高, budget 共享表面预算指针
// 返回: *gfxgo.Surface 带透明掩码的结果表面, bool 是否合成成功
func applyMaskToSurfaceBudget(srcSurf, maskSurf *gfxgo.Surface, srcX, srcY, xMask, yMask, srcW, srcH int, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	if srcSurf == nil || maskSurf == nil || srcSurf.Width <= 0 || srcSurf.Height <= 0 || maskSurf.Width <= 0 || maskSurf.Height <= 0 {
		return nil, false
	}
	if srcX >= srcSurf.Width || srcY >= srcSurf.Height {
		return nil, false
	}
	availW := srcSurf.Width
	if srcX > 0 {
		availW = srcSurf.Width - srcX
	}
	availH := srcSurf.Height
	if srcY > 0 {
		availH = srcSurf.Height - srcY
	}
	if srcW <= 0 {
		srcW = availW
	}
	if srcH <= 0 {
		srcH = availH
	}
	if srcX < 0 && int64(srcX)+int64(srcW) <= 0 {
		return nil, false
	}
	if srcY < 0 && int64(srcY)+int64(srcH) <= 0 {
		return nil, false
	}
	if srcW > srcSurf.Width || srcH > srcSurf.Height {
		return nil, false
	}
	if srcW > availW {
		srcW = availW
	}
	if srcH > availH {
		srcH = availH
	}
	out, ok := mfNewSurface(srcW, srcH, budget)
	if !ok {
		return nil, false
	}
	clampIdx := func(base, delta, limit int) int {
		v := int64(base) + int64(delta)
		if v < 0 {
			return 0
		}
		if v >= int64(limit) {
			return limit - 1
		}
		return int(v)
	}
	for y := 0; y < srcH; y++ {
		sy := clampIdx(srcY, y, srcSurf.Height)
		my := clampIdx(yMask, y, maskSurf.Height)
		for x := 0; x < srcW; x++ {
			mx := clampIdx(xMask, x, maskSurf.Width)
			mr, mg, mb, _ := surfacePixelUnpremul8(maskSurf, mx, my)
			if uint32(mr)+uint32(mg)+uint32(mb) < 384 {
				out.SetPixelPremul(x, y, gfxgo.Transparent)
				continue
			}
			sx := clampIdx(srcX, x, srcSurf.Width)
			sr, sg, sb, sa := surfacePixelUnpremul8(srcSurf, sx, sy)
			c := gfxgo.RGBA8(sr, sg, sb, sa)
			out.SetPixelPremul(x, y, gfxgo.Color{R: c.R * c.A, G: c.G * c.A, B: c.B * c.A, A: c.A})
		}
	}
	return out, true
}

// emitMetafileMeshGradientBudget 按共享表面预算对EMR_GRADIENTFILL三角形列表执行重心Gouraud着色
// 入参: tris 三角高洛德网格列表, budget 共享表面预算指针
// 返回: []SceneElement 含矢量裁剪与预解码着色表面的场景元素切片, bool 是否生成成功
func emitMetafileMeshGradientBudget(tris []gfxgo.MeshTriangle, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	if len(tris) == 0 {
		return nil, false
	}
	var clipPB gfxgo.PathBuilder
	var bounds gfxgo.Rect
	for _, t := range tris {
		clipPB.MoveTo(t.A.Pos)
		clipPB.LineTo(t.B.Pos)
		clipPB.LineTo(t.C.Pos)
		clipPB.Close()
		bounds = bounds.UnionPoint(t.A.Pos).UnionPoint(t.B.Pos).UnionPoint(t.C.Pos)
	}
	clipPath := clipPB.Build()
	if clipPath.Empty() || !mfRectFinite(bounds) || bounds.Width() <= 1e-6 || bounds.Height() <= 1e-6 {
		return nil, false
	}
	pw, ph, dimOK := mfScaleOffscreenDims(bounds.Width(), bounds.Height(), 2, 512)
	if !dimOK {
		return nil, false
	}
	sx := float64(pw) / bounds.Width()
	sy := float64(ph) / bounds.Height()
	toPix := gfxgo.Affine(sx, 0, 0, sy, -bounds.Min.X*sx, -bounds.Min.Y*sy)
	localTris := make([]gfxgo.MeshTriangle, len(tris))
	for i, t := range tris {
		localTris[i] = gfxgo.MeshTriangle{
			A: gfxgo.MeshVertex{Pos: toPix.TransformPoint(t.A.Pos), Color: t.A.Color},
			B: gfxgo.MeshVertex{Pos: toPix.TransformPoint(t.B.Pos), Color: t.B.Color},
			C: gfxgo.MeshVertex{Pos: toPix.TransformPoint(t.C.Pos), Color: t.C.Color},
		}
	}
	surf, ok := mfNewSurface(pw, ph, budget)
	if !ok {
		return nil, false
	}
	rec := gfxgo.NewRecorder()
	var rectPB gfxgo.PathBuilder
	rectPB.AddRect(gfxgo.RectXYWH(0, 0, float64(pw), float64(ph)))
	rec.Fill(rectPB.Build(), gfxgo.FillNonZero, gfxgo.MeshGradient(localTris, nil))
	if err := gfxgo.Render(context.Background(), rec.Finish(), surf, gfxgo.RenderOptions{}); err != nil {
		return nil, false
	}
	return []SceneElement{
		{Kind: SceneElementClipPush, Clip: &SceneClip{Path: clipPath, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}},
		{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Format:  "png",
				Bounds:  bounds,
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
				bitmap:  &scenePredecodedBitmap{surf: surf},
			},
		},
		{Kind: SceneElementClipPop},
	}, true
}

// colorApproxRGBA8 判断两个8位RGB颜色是否在指定每通道容差范围内近似相等
// 入参: r1 颜色1红, g1 颜色1绿, b1 颜色1蓝, r2 颜色2红, g2 颜色2绿, b2 颜色2蓝, tol 允许偏差
// 返回: bool 是否近似相等
func colorApproxRGBA8(r1, g1, b1, r2, g2, b2 uint8, tol int) bool {
	dr := int(r1) - int(r2)
	dg := int(g1) - int(g2)
	db := int(b1) - int(b2)
	if dr < 0 {
		dr = -dr
	}
	if dg < 0 {
		dg = -dg
	}
	if db < 0 {
		db = -db
	}
	return dr <= tol && dg <= tol && db <= tol
}

// applyMetafileFloodFillBudget 按共享表面预算执行4邻域扫描线泛洪填充
// 入参: elems 已累积的场景元素, seed 起点设备坐标, targetCol 目标边界或表面色, mode 0=BORDER 1=SURFACE, fillPaint 当前填充画刷, headerBounds 画布参考边界, bkCol 默认背景色, fonts 字体目录, budget 共享表面预算指针
// 返回: SceneElement 生成的泛洪填充场景图元, bool 是否产生有效填充区域
func applyMetafileFloodFillBudget(elems []SceneElement, seed gfxgo.Point, targetCol gfxgo.Color, mode uint32, fillPaint ScenePaint, headerBounds gfxgo.Rect, bkCol gfxgo.Color, fonts *fontCatalog, budget *mfSurfaceBudget) (SceneElement, bool) {
	if !mfPointFinite(seed) {
		return SceneElement{}, false
	}
	canvasB := headerBounds
	if cb := computeSceneElementsBounds(elems); !cb.Empty() {
		if canvasB.Empty() {
			canvasB = cb
		} else {
			canvasB = canvasB.Union(cb)
		}
	}
	if canvasB.Empty() || !mfRectFinite(canvasB) {
		return SceneElement{}, false
	}
	canvasB = canvasB.UnionPoint(seed)
	if canvasB.Width() <= 1e-6 || canvasB.Height() <= 1e-6 || !mfRectFinite(canvasB) {
		return SceneElement{}, false
	}
	if seed.X >= canvasB.Max.X-1e-9 {
		canvasB.Max.X = seed.X + math.Max(1.0, canvasB.Width()/512.0)
	}
	if seed.Y >= canvasB.Max.Y-1e-9 {
		canvasB.Max.Y = seed.Y + math.Max(1.0, canvasB.Height()/512.0)
	}
	pw, ph, dimOK := mfScaleOffscreenDims(canvasB.Width(), canvasB.Height(), 4, 512)
	if !dimOK {
		return SceneElement{}, false
	}
	bg := bkCol
	if bg.A <= 0 {
		bg = gfxgo.White
	}
	surf, ok := renderSceneElemsToRegionSurface(elems, canvasB, pw, ph, bg, fonts, budget)
	if !ok || surf == nil {
		return SceneElement{}, false
	}
	sx := int(math.Floor((seed.X - canvasB.Min.X) * float64(pw) / canvasB.Width()))
	sy := int(math.Floor((seed.Y - canvasB.Min.Y) * float64(ph) / canvasB.Height()))
	if sx == pw && seed.X < canvasB.Max.X {
		sx = pw - 1
	}
	if sy == ph && seed.Y < canvasB.Max.Y {
		sy = ph - 1
	}
	if sx < 0 || sx >= pw || sy < 0 || sy >= ph {
		return SceneElement{}, false
	}
	tr := uint8(clamp01(float64(targetCol.R))*255 + 0.5)
	tg := uint8(clamp01(float64(targetCol.G))*255 + 0.5)
	tb := uint8(clamp01(float64(targetCol.B))*255 + 0.5)
	match := func(x, y int) bool {
		r, g, b, _ := surfacePixelUnpremul8(surf, x, y)
		if mode == 1 {
			return colorApproxRGBA8(r, g, b, tr, tg, tb, 12)
		}
		return !colorApproxRGBA8(r, g, b, tr, tg, tb, 12)
	}
	if !match(sx, sy) {
		return SceneElement{}, false
	}
	visited := make([]bool, pw*ph)
	queue := make([]int, 0, pw*4)
	queue = append(queue, sy*pw+sx)
	visited[sy*pw+sx] = true
	minX, minY, maxX, maxY := sx, sy, sx, sy
	hitCount := 0
	for len(queue) > 0 {
		cur := queue[len(queue)-1]
		queue = queue[:len(queue)-1]
		cx, cy := cur%pw, cur/pw
		hitCount++
		if cx < minX {
			minX = cx
		}
		if cx > maxX {
			maxX = cx
		}
		if cy < minY {
			minY = cy
		}
		if cy > maxY {
			maxY = cy
		}
		if cx > 0 && !visited[cur-1] && match(cx-1, cy) {
			visited[cur-1] = true
			queue = append(queue, cur-1)
		}
		if cx+1 < pw && !visited[cur+1] && match(cx+1, cy) {
			visited[cur+1] = true
			queue = append(queue, cur+1)
		}
		if cy > 0 && !visited[cur-pw] && match(cx, cy-1) {
			visited[cur-pw] = true
			queue = append(queue, cur-pw)
		}
		if cy+1 < ph && !visited[cur+pw] && match(cx, cy+1) {
			visited[cur+pw] = true
			queue = append(queue, cur+pw)
		}
	}
	if hitCount == 0 {
		return SceneElement{}, false
	}
	cropW := maxX - minX + 1
	cropH := maxY - minY + 1
	outSurf, ok := mfNewSurface(cropW, cropH, budget)
	if !ok {
		return SceneElement{}, false
	}
	var patSurf *gfxgo.Surface
	if fillPaint.Kind != ScenePaintSolid {
		if _, patOK := mfCanReserveSurface(cropW, cropH, budget); !patOK || !mfReserveOffscreenOp(budget, 1) {
			return SceneElement{}, false
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(gfxgo.RectXYWH(0, 0, float64(cropW), float64(cropH)))
		ps := &PageScene{
			Width:  float64(cropW),
			Height: float64(cropH),
			Elements: []SceneElement{
				{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: fillPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}},
			},
		}
		if rgba, rerr := renderSceneToRGBACore(context.Background(), ps, RenderOptions{DPI: 72}, fonts, nil, nil); rerr == nil && rgba != nil {
			var patOK bool
			patSurf, patOK = mfSurfaceFromRGBA(rgba, budget)
			if !patOK {
				return SceneElement{}, false
			}
		}
	}
	solidPremul := gfxgo.Color{
		R: fillPaint.Color.R * fillPaint.Color.A,
		G: fillPaint.Color.G * fillPaint.Color.A,
		B: fillPaint.Color.B * fillPaint.Color.A,
		A: fillPaint.Color.A,
	}
	for y := minY; y <= maxY; y++ {
		for x := minX; x <= maxX; x++ {
			if !visited[y*pw+x] {
				continue
			}
			if patSurf != nil {
				outSurf.SetPixelPremul(x-minX, y-minY, patSurf.PixelPremulAt(x-minX, y-minY))
			} else {
				outSurf.SetPixelPremul(x-minX, y-minY, solidPremul)
			}
		}
	}
	hitRect := gfxgo.Rect{
		Min: gfxgo.Pt(canvasB.Min.X+float64(minX)*canvasB.Width()/float64(pw), canvasB.Min.Y+float64(minY)*canvasB.Height()/float64(ph)),
		Max: gfxgo.Pt(canvasB.Min.X+float64(maxX+1)*canvasB.Width()/float64(pw), canvasB.Min.Y+float64(maxY+1)*canvasB.Height()/float64(ph)),
	}
	return SceneElement{
		Kind: SceneElementImage,
		Image: &SceneImage{
			Format:  "png",
			Bounds:  hitRect,
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
			bitmap:  &scenePredecodedBitmap{surf: outSurf},
		},
	}, true
}

// invertRegionToSceneImageBudget 按共享表面预算将指定区域内像素逐通道反色输出
// 入参: elems 已绘制场景元素列表, rgn 目标反转区域路径, bkCol 默认背景色, fonts 字体目录, budget 共享表面预算指针
// 返回: []SceneElement 裁剪与反色图像元素切片, bool 是否生成成功
func invertRegionToSceneImageBudget(elems []SceneElement, rgn gfxgo.Path, bkCol gfxgo.Color, fonts *fontCatalog, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	b := rgn.Bounds()
	if b.Empty() || !mfRectFinite(b) || b.Width() <= 1e-6 || b.Height() <= 1e-6 {
		return nil, false
	}
	pw, ph, dimOK := mfScaleOffscreenDims(b.Width(), b.Height(), 2, 512)
	if !dimOK {
		return nil, false
	}
	bg := bkCol
	if bg.A <= 0 {
		bg = gfxgo.White
	}
	surf, ok := renderSceneElemsToRegionSurface(elems, b, pw, ph, bg, fonts, budget)
	if !ok || surf == nil {
		return nil, false
	}
	outSurf, ok := mfNewSurface(pw, ph, budget)
	if !ok {
		return nil, false
	}
	for y := 0; y < ph; y++ {
		for x := 0; x < pw; x++ {
			r, g, bl, _ := surfacePixelUnpremul8(surf, x, y)
			outSurf.SetPixelPremul(x, y, rgb8Color(255-r, 255-g, 255-bl))
		}
	}
	return []SceneElement{
		{Kind: SceneElementClipPush, Clip: &SceneClip{Path: rgn, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}},
		{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Format:  "png",
				Bounds:  b,
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
				bitmap:  &scenePredecodedBitmap{surf: outSurf},
			},
		},
		{Kind: SceneElementClipPop},
	}, true
}

// extractPathOuterPolygon 从矢量路径展平提取首个闭合或开放子路径的多边形顶点列表
// 入参: p 输入矢量路径
// 返回: []gfxgo.Point 展平后的有序顶点切片
func extractPathOuterPolygon(p gfxgo.Path) []gfxgo.Point {
	if p.Empty() {
		return nil
	}
	flat := p.Flatten(0.5)
	var pts []gfxgo.Point
	started := false
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			if started && len(pts) >= 3 {
				return pts
			}
			pts = pts[:0]
			pts = append(pts, seg.P0)
			started = true
		case gfxgo.VerbLine:
			if len(pts) == 0 || pts[len(pts)-1].Dist(seg.P0) > 1e-6 {
				pts = append(pts, seg.P0)
			}
		case gfxgo.VerbClose:
			if len(pts) >= 3 {
				if pts[len(pts)-1].Dist(pts[0]) <= 1e-6 {
					pts = pts[:len(pts)-1]
				}
				return pts
			}
		}
	}
	if len(pts) >= 2 && pts[len(pts)-1].Dist(pts[0]) <= 1e-6 {
		pts = pts[:len(pts)-1]
	}
	return pts
}

// emfpOffsetPolylinePoints 将单条折线沿法线方向按指定距离偏置并计算转角斜接交点
// 入参: pts 原始折线顶点切片, closed 是否闭合子路径, offset 法向偏置距离
// 返回: []gfxgo.Point 偏置后的折线顶点切片
func emfpOffsetPolylinePoints(pts []gfxgo.Point, closed bool, offset float64) []gfxgo.Point {
	n := len(pts)
	if n < 2 || math.Abs(offset) <= 1e-6 {
		return pts
	}
	segCount := n - 1
	if closed {
		segCount = n
	}
	norms := make([]gfxgo.Point, segCount)
	for i := 0; i < segCount; i++ {
		p0 := pts[i]
		p1 := pts[(i+1)%n]
		dx, dy := p1.X-p0.X, p1.Y-p0.Y
		l := math.Hypot(dx, dy)
		if l > 1e-9 {
			norms[i] = gfxgo.Pt(-dy/l, dx/l)
		}
	}
	out := make([]gfxgo.Point, n)
	for i := 0; i < n; i++ {
		if !closed && i == 0 {
			out[i] = gfxgo.Pt(pts[i].X+norms[0].X*offset, pts[i].Y+norms[0].Y*offset)
			continue
		}
		if !closed && i == n-1 {
			nl := norms[segCount-1]
			out[i] = gfxgo.Pt(pts[i].X+nl.X*offset, pts[i].Y+nl.Y*offset)
			continue
		}
		nPrev := norms[(i-1+segCount)%segCount]
		nNext := norms[i%segCount]
		bx, by := nPrev.X+nNext.X, nPrev.Y+nNext.Y
		bl := math.Hypot(bx, by)
		if bl < 1e-6 {
			out[i] = gfxgo.Pt(pts[i].X+nNext.X*offset, pts[i].Y+nNext.Y*offset)
			continue
		}
		bx /= bl
		by /= bl
		cosHalf := bx*nNext.X + by*nNext.Y
		scale := offset
		if math.Abs(cosHalf) > 0.25 {
			scale = offset / cosHalf
		}
		if math.Abs(scale) > math.Abs(offset)*4.0 {
			if scale >= 0 {
				scale = math.Abs(offset) * 4.0
			} else {
				scale = -math.Abs(offset) * 4.0
			}
		}
		out[i] = gfxgo.Pt(pts[i].X+bx*scale, pts[i].Y+by*scale)
	}
	return out
}

// emfpOffsetPathNormal 对任意矢量路径的所有子路径沿法线方向生成平行偏置路径以支持任意数组复合线
// 入参: p 原始矢量路径, offset 法向偏置距离
// 返回: gfxgo.Path 偏置后的平行矢量路径
func emfpOffsetPathNormal(p gfxgo.Path, offset float64) gfxgo.Path {
	if p.Empty() || math.Abs(offset) <= 1e-6 {
		return p
	}
	flat := p.Flatten(0.5)
	var pb gfxgo.PathBuilder
	var pts []gfxgo.Point
	flush := func(closed bool) {
		if closed && len(pts) >= 2 && pts[len(pts)-1].Dist(pts[0]) <= 1e-6 {
			pts = pts[:len(pts)-1]
		}
		if len(pts) >= 2 {
			offPts := emfpOffsetPolylinePoints(pts, closed, offset)
			pb.MoveTo(offPts[0])
			for i := 1; i < len(offPts); i++ {
				pb.LineTo(offPts[i])
			}
			if closed {
				pb.Close()
			}
		}
		pts = pts[:0]
	}
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			flush(false)
			pts = append(pts, seg.P0)
		case gfxgo.VerbLine:
			if len(pts) == 0 || pts[len(pts)-1].Dist(seg.P0) > 1e-6 {
				pts = append(pts, seg.P0)
			}
		case gfxgo.VerbClose:
			flush(true)
		}
	}
	flush(false)
	return pb.Build()
}

// evalRayPolygonIntersection 计算从中心点出发沿指定方向的射线与多边形边界的最近正交点参数与插值颜色
// 入参: center 射线起点, dir 射线方向向量, poly 多边形顶点列表, colors 多边形顶点围边色列表
// 返回: float64 射线参数t, gfxgo.Color 交点线性插值颜色, bool 是否命中有效交点
func evalRayPolygonIntersection(center, dir gfxgo.Point, poly []gfxgo.Point, colors []gfxgo.Color) (float64, gfxgo.Color, bool) {
	n := len(poly)
	if n < 3 {
		return 0, gfxgo.Transparent, false
	}
	bestT := math.Inf(1)
	bestCol := gfxgo.Transparent
	found := false
	colorAt := func(idx int) gfxgo.Color {
		if len(colors) == 0 {
			return gfxgo.Transparent
		}
		if idx < len(colors) {
			return colors[idx]
		}
		return colors[len(colors)-1]
	}
	for i := 0; i < n; i++ {
		a := poly[i]
		b := poly[(i+1)%n]
		ex, ey := b.X-a.X, b.Y-a.Y
		denom := dir.X*ey - dir.Y*ex
		if math.Abs(denom) <= 1e-12 {
			continue
		}
		rx, ry := a.X-center.X, a.Y-center.Y
		t := (rx*ey - ry*ex) / denom
		u := (rx*dir.Y - ry*dir.X) / denom
		if t > 1e-9 && u >= -1e-6 && u <= 1.0+1e-6 && t < bestT {
			bestT = t
			bestCol = lerpColor(colorAt(i), colorAt((i+1)%n), clamp01(u))
			found = true
		}
	}
	return bestT, bestCol, found
}

// sampleGradientStopsAt 按归一化位置在有序渐变色标数组中线性插值颜色
// 入参: stops 升序渐变色标切片, pos 归一化采样位置[0,1]
// 返回: gfxgo.Color 插值后的非预乘颜色
func sampleGradientStopsAt(stops []SceneGradientStop, pos float64) gfxgo.Color {
	if len(stops) == 0 {
		return gfxgo.Transparent
	}
	pos = clamp01(pos)
	if pos <= stops[0].Offset {
		return stops[0].Color
	}
	if pos >= stops[len(stops)-1].Offset {
		return stops[len(stops)-1].Color
	}
	for i := 0; i+1 < len(stops); i++ {
		if pos >= stops[i].Offset && pos <= stops[i+1].Offset {
			span := stops[i+1].Offset - stops[i].Offset
			if span <= 1e-9 {
				return stops[i+1].Color
			}
			return lerpColor(stops[i].Color, stops[i+1].Color, (pos-stops[i].Offset)/span)
		}
	}
	return stops[len(stops)-1].Color
}

// sampleBlendFactorAt 按归一化位置在混合位置/因子表中线性插值混合权重
// 入参: positions 混合位置数组, factors 混合因子数组, pos 归一化采样位置[0,1]
// 返回: float64 插值后的混合权重[0,1]
func sampleBlendFactorAt(positions, factors []float64, pos float64) float64 {
	n := min(len(positions), len(factors))
	if n == 0 {
		return clamp01(pos)
	}
	pos = clamp01(pos)
	if pos <= positions[0] {
		return clamp01(factors[0])
	}
	if pos >= positions[n-1] {
		return clamp01(factors[n-1])
	}
	for i := 0; i+1 < n; i++ {
		if pos >= positions[i] && pos <= positions[i+1] {
			span := positions[i+1] - positions[i]
			if span <= 1e-9 {
				return clamp01(factors[i+1])
			}
			t := (pos - positions[i]) / span
			return clamp01(factors[i]*(1-t) + factors[i+1]*t)
		}
	}
	return clamp01(factors[n-1])
}

// isComplexEMFPPathGradient 判断EMF+路径渐变画刷是否需要ShaderPaint精确渲染多色围边或FocusScales核心区
// 入参: br EMF+路径渐变画刷
// 返回: bool 是否需要可编程着色器精确渲染
func isComplexEMFPPathGradient(br emfpBrush) bool {
	if br.Kind != emfpBrushPathGrad {
		return false
	}
	if br.HasFocusScales || len(br.BlendFactors) > 0 || br.HasPresetColors {
		return true
	}
	if len(br.SurroundColors) > 1 {
		first := br.SurroundColors[0]
		for _, c := range br.SurroundColors[1:] {
			if c != first {
				return true
			}
		}
	}
	return false
}

// renderEMFPPathGradientSurfaceBudget 按共享表面预算渲染EMF+路径渐变像素表面
// 入参: br EMF+路径渐变画刷, devPath 设备坐标系下的目标填充路径, mat 当前设备变换矩阵, budget 共享表面预算指针
// 返回: *gfxgo.Surface 渲染后的像素表面, gfxgo.Rect 设备坐标包围盒, bool 是否渲染成功
func renderEMFPPathGradientSurfaceBudget(br emfpBrush, devPath gfxgo.Path, mat gfxgo.Matrix, budget *mfSurfaceBudget) (*gfxgo.Surface, gfxgo.Rect, bool) {
	poly := br.BoundaryPts
	if len(poly) < 3 {
		poly = extractPathOuterPolygon(br.Boundary)
	}
	if len(poly) < 3 {
		return nil, gfxgo.Rect{}, false
	}
	devB := devPath.Bounds()
	if devB.Empty() || !mfRectFinite(devB) || devB.Width() <= 1e-6 || devB.Height() <= 1e-6 {
		return nil, gfxgo.Rect{}, false
	}
	pw, ph, dimOK := mfScaleOffscreenDims(devB.Width(), devB.Height(), 2, 512)
	if !dimOK {
		return nil, gfxgo.Rect{}, false
	}
	fullMat := mat
	if br.HasMatrix {
		fullMat = mat.Mul(br.Matrix)
	}
	devToPix := gfxgo.Affine(float64(pw)/devB.Width(), 0, 0, float64(ph)/devB.Height(), -devB.Min.X*float64(pw)/devB.Width(), -devB.Min.Y*float64(ph)/devB.Height())
	invMat, ok := devToPix.Mul(fullMat).Invert()
	if !ok {
		return nil, gfxgo.Rect{}, false
	}
	var corePoly []gfxgo.Point
	if br.HasFocusScales && (br.FocusScaleX > 0 || br.FocusScaleY > 0) {
		corePoly = make([]gfxgo.Point, len(poly))
		for i, pt := range poly {
			corePoly[i] = gfxgo.Pt(
				br.CenterPoint.X+(pt.X-br.CenterPoint.X)*br.FocusScaleX,
				br.CenterPoint.Y+(pt.Y-br.CenterPoint.Y)*br.FocusScaleY,
			)
		}
	}
	sample := func(pt gfxgo.Point) gfxgo.Color {
		lp := invMat.TransformPoint(pt)
		dir := gfxgo.Pt(lp.X-br.CenterPoint.X, lp.Y-br.CenterPoint.Y)
		if dir.X*dir.X+dir.Y*dir.Y <= 1e-12 {
			if br.HasPresetColors && len(br.Stops) > 0 {
				return sampleGradientStopsAt(br.Stops, 0)
			}
			return br.CenterColor
		}
		tEdge, edgeCol, hit := evalRayPolygonIntersection(br.CenterPoint, dir, poly, br.SurroundColors)
		if !hit || tEdge <= 1e-9 {
			if len(br.SurroundColors) > 0 {
				return br.SurroundColors[0]
			}
			return br.CenterColor
		}
		tCore := 0.0
		if len(corePoly) >= 3 {
			if tc, _, hitC := evalRayPolygonIntersection(br.CenterPoint, dir, corePoly, nil); hitC && tc > 0 {
				tCore = math.Min(tc, tEdge)
			}
		}
		var tFromEdge float64
		if 1.0 <= tCore {
			tFromEdge = 1.0
		} else if 1.0 >= tEdge {
			tFromEdge = 0.0
		} else {
			tFromEdge = clamp01((tEdge - 1.0) / math.Max(tEdge-tCore, 1e-9))
		}
		if br.HasPresetColors && len(br.Stops) > 0 {
			return sampleGradientStopsAt(br.Stops, 1.0-tFromEdge)
		}
		if len(br.BlendFactors) > 0 {
			fac := sampleBlendFactorAt(br.BlendPositions, br.BlendFactors, tFromEdge)
			return lerpColor(edgeCol, br.CenterColor, fac)
		}
		return lerpColor(edgeCol, br.CenterColor, tFromEdge)
	}
	surf, ok := mfNewSurface(pw, ph, budget)
	if !ok {
		return nil, gfxgo.Rect{}, false
	}
	rec := gfxgo.NewRecorder()
	var rectPB gfxgo.PathBuilder
	rectPB.AddRect(gfxgo.RectXYWH(0, 0, float64(pw), float64(ph)))
	rec.Fill(rectPB.Build(), gfxgo.FillNonZero, gfxgo.ShaderPaint(sample, gfxgo.Identity()))
	if err := gfxgo.Render(context.Background(), rec.Finish(), surf, gfxgo.RenderOptions{}); err != nil {
		return nil, gfxgo.Rect{}, false
	}
	return surf, devB, true
}

// wrapTextureCoord 按EMF+ WrapMode将连续纹理坐标折返至有效像素索引范围[0,size)
// 入参: v 连续纹理坐标, size 纹理单维像素长度, wrapMode EMF+包裹模式(0..4)
// 返回: float64 折返后的纹理坐标
func wrapTextureCoord(v float64, size int, wrapMode uint32, flipAxis bool) float64 {
	if size <= 1 {
		return 0
	}
	fs := float64(size)
	if wrapMode == 4 {
		if v < 0 {
			return 0
		}
		if v > fs-1 {
			return fs - 1
		}
		return v
	}
	period := math.Floor(v / fs)
	rem := v - period*fs
	if rem < 0 {
		rem += fs
	}
	if flipAxis && (int(math.Abs(period))&1) != 0 {
		rem = fs - 1 - rem
		if rem < 0 {
			rem = 0
		}
	}
	if rem >= fs {
		rem = fs - 1e-6
	}
	return rem
}

// sampleSurfaceBilinear 在像素表面上按双线性插值采样非预乘颜色
// 入参: surf 源像素表面, x 连续横坐标, y 连续纵坐标
// 返回: gfxgo.Color 双线性插值后的非预乘颜色
func sampleSurfaceBilinear(surf *gfxgo.Surface, x, y float64) gfxgo.Color {
	if surf == nil || surf.Width <= 0 || surf.Height <= 0 {
		return gfxgo.Transparent
	}
	x0 := int(math.Floor(x))
	y0 := int(math.Floor(y))
	fx := x - float64(x0)
	fy := y - float64(y0)
	x1 := min(surf.Width-1, max(0, x0+1))
	y1 := min(surf.Height-1, max(0, y0+1))
	x0 = min(surf.Width-1, max(0, x0))
	y0 = min(surf.Height-1, max(0, y0))
	p00 := surf.PixelPremulAt(x0, y0)
	p10 := surf.PixelPremulAt(x1, y0)
	p01 := surf.PixelPremulAt(x0, y1)
	p11 := surf.PixelPremulAt(x1, y1)
	top := lerpColor(p00, p10, fx)
	bot := lerpColor(p01, p11, fx)
	pre := lerpColor(top, bot, fy)
	if pre.A <= 1e-6 {
		return gfxgo.Transparent
	}
	return gfxgo.Color{
		R: float32(clamp01(float64(pre.R) / float64(pre.A))),
		G: float32(clamp01(float64(pre.G) / float64(pre.A))),
		B: float32(clamp01(float64(pre.B) / float64(pre.A))),
		A: pre.A,
	}
}

// resolveEMFPImageSurfaceBudget 按嵌套深度限制与共享表面预算解码或光栅化EMF+位图与内嵌Metafile对象
// 入参: im EMF+图像对象, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: *gfxgo.Surface 解析得到的像素表面, bool 是否解析成功
func resolveEMFPImageSurfaceBudget(im emfpImage, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	if im.IsMetafile {
		rawW, rawH := 128.0, 128.0
		if im.Width > 0 && im.Height > 0 {
			rawW, rawH = float64(im.Width), float64(im.Height)
		}
		texWI, texHI, dimOK := mfScaleOffscreenDims(rawW, rawH, 16, 512)
		if !dimOK {
			return nil, false
		}
		texW, texH := float64(texWI), float64(texHI)
		sub, ok := parseMetafileToSceneElementsBudget(im.Data, texW, texH, fonts, depth+1, budget)
		if !ok || len(sub) == 0 {
			return nil, false
		}
		if _, capOK := mfCanReserveSurface(texWI, texHI, budget); !capOK || !mfReserveOffscreenOp(budget, len(sub)) {
			return nil, false
		}
		ps := &PageScene{Width: texW, Height: texH, Elements: sub}
		rgba, err := renderSceneToRGBACore(context.Background(), ps, RenderOptions{DPI: 72}, fonts, nil, nil)
		if err != nil || rgba == nil {
			return nil, false
		}
		return mfSurfaceFromRGBA(rgba, budget)
	}
	if im.Bitmap != nil && im.Bitmap.surf != nil {
		return im.Bitmap.surf, true
	}
	if len(im.Data) == 0 {
		return nil, false
	}
	rgba, _, err := baseimg.Decode(im.Data)
	if err != nil || rgba == nil {
		return nil, false
	}
	return mfSurfaceFromRGBA(rgba, budget)
}

// renderEMFPTextureSurfaceBudget 按共享表面预算将EMF+纹理画刷渲染至离屏表面
// 入参: br EMF+纹理画刷, devPath 设备坐标系目标填充路径, mat 当前设备变换矩阵, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: *gfxgo.Surface 渲染结果表面, gfxgo.Rect 设备坐标包围盒, bool 是否渲染成功
func renderEMFPTextureSurfaceBudget(br emfpBrush, devPath gfxgo.Path, mat gfxgo.Matrix, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) (*gfxgo.Surface, gfxgo.Rect, bool) {
	if br.Kind != emfpBrushTexture || br.Image == nil || !emfpImageHasPayload(*br.Image) {
		return nil, gfxgo.Rect{}, false
	}
	srcSurf, ok := resolveEMFPImageSurfaceBudget(*br.Image, fonts, depth, budget)
	if !ok || srcSurf == nil || srcSurf.Width <= 0 || srcSurf.Height <= 0 {
		return nil, gfxgo.Rect{}, false
	}
	devB := devPath.Bounds()
	if devB.Empty() || !mfRectFinite(devB) || devB.Width() <= 1e-6 || devB.Height() <= 1e-6 {
		return nil, gfxgo.Rect{}, false
	}
	pw, ph, dimOK := mfScaleOffscreenDims(devB.Width(), devB.Height(), 2, 512)
	if !dimOK {
		return nil, gfxgo.Rect{}, false
	}
	fullMat := mat
	if br.HasMatrix {
		fullMat = mat.Mul(br.Matrix)
	}
	devToPix := gfxgo.Affine(float64(pw)/devB.Width(), 0, 0, float64(ph)/devB.Height(), -devB.Min.X*float64(pw)/devB.Width(), -devB.Min.Y*float64(ph)/devB.Height())
	invMat, invOK := devToPix.Mul(fullMat).Invert()
	if !invOK {
		return nil, gfxgo.Rect{}, false
	}
	flipX := br.WrapMode == 1 || br.WrapMode == 3
	flipY := br.WrapMode == 2 || br.WrapMode == 3
	sample := func(pt gfxgo.Point) gfxgo.Color {
		tp := invMat.TransformPoint(pt)
		tx := wrapTextureCoord(tp.X, srcSurf.Width, br.WrapMode, flipX)
		ty := wrapTextureCoord(tp.Y, srcSurf.Height, br.WrapMode, flipY)
		return sampleSurfaceBilinear(srcSurf, tx, ty)
	}
	outSurf, ok := mfNewSurface(pw, ph, budget)
	if !ok {
		return nil, gfxgo.Rect{}, false
	}
	rec := gfxgo.NewRecorder()
	var rectPB gfxgo.PathBuilder
	rectPB.AddRect(gfxgo.RectXYWH(0, 0, float64(pw), float64(ph)))
	rec.Fill(rectPB.Build(), gfxgo.FillNonZero, gfxgo.ShaderPaint(sample, gfxgo.Identity()))
	if err := gfxgo.Render(context.Background(), rec.Finish(), outSurf, gfxgo.RenderOptions{}); err != nil {
		return nil, gfxgo.Rect{}, false
	}
	return outSurf, devB, true
}

// applyEMFPImageAttrsToSurfaceBudget 按统一单表面限额与共享表面预算对EMF+位图执行像素级属性变换
// 入参: im EMF+源图像对象, ia EMF+图像属性对象, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: *gfxgo.Surface 像素变换后的新表面, bool 是否执行了像素级变换
func applyEMFPImageAttrsToSurfaceBudget(im emfpImage, ia emfpImageAttributes, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	if !ia.HasGamma && len(ia.ColorMap) == 0 && !ia.HasThreshold {
		return nil, false
	}
	srcSurf, ok := resolveEMFPImageSurfaceBudget(im, fonts, depth, budget)
	if !ok || srcSurf == nil || srcSurf.Width <= 0 || srcSurf.Height <= 0 {
		return nil, false
	}
	out, ok := mfNewSurface(srcSurf.Width, srcSurf.Height, budget)
	if !ok {
		return nil, false
	}
	for y := 0; y < srcSurf.Height; y++ {
		for x := 0; x < srcSurf.Width; x++ {
			r8, g8, b8, a8 := surfacePixelUnpremul8(srcSurf, x, y)
			rf := float64(r8) / 255.0
			gf := float64(g8) / 255.0
			bf := float64(b8) / 255.0
			af := float64(a8) / 255.0
			for _, cm := range ia.ColorMap {
				or8 := uint8(clamp01(float64(cm.OldColor.R))*255 + 0.5)
				og8 := uint8(clamp01(float64(cm.OldColor.G))*255 + 0.5)
				ob8 := uint8(clamp01(float64(cm.OldColor.B))*255 + 0.5)
				oa8 := uint8(clamp01(float64(cm.OldColor.A))*255 + 0.5)
				if colorApproxRGBA8(r8, g8, b8, or8, og8, ob8, 1) && (oa8 == 0 || (int(a8)-int(oa8) >= -1 && int(a8)-int(oa8) <= 1)) {
					rf = float64(cm.NewColor.R)
					gf = float64(cm.NewColor.G)
					bf = float64(cm.NewColor.B)
					af = float64(cm.NewColor.A)
					break
				}
			}
			if ia.HasGamma && ia.Gamma > 0 {
				rf = math.Pow(clamp01(rf), ia.Gamma)
				gf = math.Pow(clamp01(gf), ia.Gamma)
				bf = math.Pow(clamp01(bf), ia.Gamma)
			}
			if ia.HasThreshold {
				if rf >= ia.Threshold {
					rf = 1.0
				} else {
					rf = 0.0
				}
				if gf >= ia.Threshold {
					gf = 1.0
				} else {
					gf = 0.0
				}
				if bf >= ia.Threshold {
					bf = 1.0
				} else {
					bf = 0.0
				}
			}
			out.SetPixelPremul(x, y, gfxgo.Color{
				R: float32(clamp01(rf) * clamp01(af)),
				G: float32(clamp01(gf) * clamp01(af)),
				B: float32(clamp01(bf) * clamp01(af)),
				A: float32(clamp01(af)),
			})
		}
	}
	return out, true
}

// applyMapMode 按GDI映射模式(MM_TEXT..MM_ANISOTROPIC)更新设备上下文窗口与视口比例配置
// 入参: mode GDI映射模式枚举值(1..8)
func (dc *mfDC) applyMapMode(mode uint32) {
	dc.mapMode = mode
	switch mode {
	case gdiMapModeText:
		dc.hasWinExt = false
		dc.hasVpExt = false
	case gdiMapModeLoMetric:
		dc.winExtX, dc.winExtY = 254, -254
		dc.vpExtX, dc.vpExtY = 96, 96
		dc.hasWinExt, dc.hasVpExt = true, true
	case gdiMapModeHiMetric:
		dc.winExtX, dc.winExtY = 2540, -2540
		dc.vpExtX, dc.vpExtY = 96, 96
		dc.hasWinExt, dc.hasVpExt = true, true
	case gdiMapModeLoEnglish:
		dc.winExtX, dc.winExtY = 100, -100
		dc.vpExtX, dc.vpExtY = 96, 96
		dc.hasWinExt, dc.hasVpExt = true, true
	case gdiMapModeHiEnglish:
		dc.winExtX, dc.winExtY = 1000, -1000
		dc.vpExtX, dc.vpExtY = 96, 96
		dc.hasWinExt, dc.hasVpExt = true, true
	case gdiMapModeTwips:
		dc.winExtX, dc.winExtY = 1440, -1440
		dc.vpExtX, dc.vpExtY = 96, 96
		dc.hasWinExt, dc.hasVpExt = true, true
	}
}

// mapPoint 将经典EMF逻辑坐标经世界矩阵、窗口视口映射模式与可选RTL镜像映射为设备坐标
// 入参: x 逻辑横坐标, y 逻辑纵坐标
// 返回: gfxgo.Point 映射后的设备坐标点
func (dc *mfDC) mapPoint(x, y float64) gfxgo.Point {
	pt := dc.world.TransformPoint(gfxgo.Pt(x, y))
	if dc.hasWinExt && dc.hasVpExt && math.Abs(dc.winExtX) >= 1e-12 && math.Abs(dc.winExtY) >= 1e-12 && !math.IsNaN(dc.winExtX) && !math.IsInf(dc.winExtX, 0) && !math.IsNaN(dc.winExtY) && !math.IsInf(dc.winExtY, 0) {
		rx := dc.vpExtX / dc.winExtX
		ry := dc.vpExtY / dc.winExtY
		if !math.IsNaN(rx) && !math.IsInf(rx, 0) && !math.IsNaN(ry) && !math.IsInf(ry, 0) {
			if dc.mapMode == gdiMapModeIsotropic {
				iso := math.Min(math.Abs(rx), math.Abs(ry))
				if rx < 0 {
					rx = -iso
				} else {
					rx = iso
				}
				if ry < 0 {
					ry = -iso
				} else {
					ry = iso
				}
			}
			pt.X = (pt.X-dc.winOrgX)*rx + dc.vpOrgX
			pt.Y = (pt.Y-dc.winOrgY)*ry + dc.vpOrgY
		}
	}
	if dc.layoutRTL {
		mirror := dc.layoutMirrorX
		if mirror == 0 && dc.hasVpExt {
			mirror = 2*dc.vpOrgX + dc.vpExtX
		}
		pt.X = mirror - pt.X
	}
	return pt
}

// scaleFactors 返回当前经典设备上下文的水平与垂直缩放系数
// 返回: float64 水平缩放系数, float64 垂直缩放系数
func (dc *mfDC) scaleFactors() (float64, float64) {
	p0 := dc.mapPoint(0, 0)
	px := dc.mapPoint(1, 0)
	py := dc.mapPoint(0, 1)
	sx := px.Sub(p0).Len()
	sy := py.Sub(p0).Len()
	if sx <= 1e-9 {
		sx = 1
	}
	if sy <= 1e-9 {
		sy = 1
	}
	return sx, sy
}

// brushPaint 将经典GDI画刷转换为纯色、影线图案、单色位图或DIB位图平铺ScenePaint
// 返回: ScenePaint 转换后的场景画刷
func (dc *mfDC) brushPaint() ScenePaint {
	if dc.brush.Null {
		return ScenePaint{Kind: ScenePaintNone}
	}
	if dc.brush.MonoPattern && len(dc.brush.MonoBMI) > 0 && len(dc.brush.MonoBits) > 0 {
		if bmp, ok := buildMonoBrushBMP(dc.brush.MonoBMI, dc.brush.MonoBits, dc.textColor, dc.bkColor); ok {
			p := ImageScenePaint(bmp, "bmp", gfxgo.Rect{})
			p.Tile = true
			p.TileScaleX = 1
			p.TileScaleY = 1
			return p
		}
	}
	if len(dc.brush.PatternImg) > 0 {
		fmtName := dc.brush.PatternFmt
		if fmtName == "" {
			fmtName = "bmp"
		}
		p := ImageScenePaint(dc.brush.PatternImg, fmtName, gfxgo.Rect{})
		p.Tile = true
		p.TileScaleX = 1
		p.TileScaleY = 1
		return p
	}
	if dc.brush.Hatched {
		pat := gdiHatchPatternNames[dc.brush.Hatch]
		if pat == "" {
			pat = "cross"
		}
		bg := gfxgo.Transparent
		if dc.bkMode == emfBkOpaque {
			bg = dc.bkColor
		}
		return PatternScenePaint(pat, dc.brush.Color, bg)
	}
	return SolidScenePaint(dc.brush.Color)
}

// strokeSpec 将经典GDI画笔转换为SceneStroke规格
// 返回: *SceneStroke 场景描边指针，空画笔返回nil
func (dc *mfDC) strokeSpec() *SceneStroke {
	if dc.pen.Null {
		return nil
	}
	sx, sy := dc.scaleFactors()
	avg := 0.5 * (sx + sy)
	w := dc.pen.Width
	if dc.pen.Geometric {
		w *= avg
	}
	w = math.Max(w, 1.0)
	var dashes []float64
	if len(dc.pen.Dashes) > 0 {
		dashes = make([]float64, len(dc.pen.Dashes))
		for i, d := range dc.pen.Dashes {
			if dc.pen.Geometric {
				dashes[i] = math.Max(d*avg, 0.5)
			} else {
				dashes[i] = math.Max(d, 0.5)
			}
		}
	}
	return &SceneStroke{
		Paint:      SolidScenePaint(dc.pen.Color),
		Width:      w,
		Cap:        dc.pen.Cap,
		Join:       dc.pen.Join,
		MiterLimit: dc.miterLimit,
		Dash:       dashes,
	}
}

// buildGDITextElement 从EMF逻辑坐标、字距数组与对齐方式构造高保真SceneText图元
// 入参: fonts 字体目录, refX 参考点逻辑横坐标, refY 参考点逻辑纵坐标, scaleY 垂直缩放系数, text 待绘制文本, dxArr 可选逐字间距数组
// 返回: *SceneText 构造的场景文本元素
func (dc *mfDC) buildGDITextElement(fonts *fontCatalog, refX, refY, scaleY float64, text string, dxArr []float64) *SceneText {
	pt := dc.mapPoint(refX, refY)
	return dc.buildGDITextAtPoint(fonts, pt, scaleY, text, dxArr)
}

// buildGDITextAtPoint 从设备坐标点、字距数组、对齐与旋转角度构造完整SceneText图元
// 入参: fonts 字体目录, pt 参考点设备坐标, scaleY 垂直缩放系数, text 待绘制文本, dxArr 可选逐字间距数组
// 返回: *SceneText 构造的场景文本元素
func (dc *mfDC) buildGDITextAtPoint(fonts *fontCatalog, pt gfxgo.Point, scaleY float64, text string, dxArr []float64) *SceneText {
	if text == "" {
		return nil
	}
	fSize := math.Max(dc.font.Height*scaleY, 1.0)
	st := buildSceneText(fonts, pt.X, pt.Y, fSize, dc.font.Family, dc.font.Bold, dc.font.Italic, dc.textColor, text)
	st.Underline = dc.font.Underline
	st.Strikeout = dc.font.Strikeout
	if dc.bkMode == emfBkOpaque {
		bg := dc.bkColor
		st.Background = &bg
	}
	if len(dxArr) > 0 && len(st.Glyphs) > 0 {
		curX := 0.0
		for i := range st.Glyphs {
			st.Glyphs[i].X = curX
			if i < len(dxArr) && dxArr[i] > 0 {
				st.Glyphs[i].Advance = dxArr[i]
			}
			curX += st.Glyphs[i].Advance
		}
		st.Width = curX
	}
	asc := st.Baseline - st.Y
	dx := 0.0
	switch dc.textAlign & 0x0006 {
	case emfTextAlignCenter:
		dx = -st.Width * 0.5
	case emfTextAlignRight:
		dx = -st.Width
	}
	dy := 0.0
	switch dc.textAlign & 0x0018 {
	case emfTextAlignBaseline:
		dy = -asc
	case emfTextAlignBottom:
		dy = -st.Height
	}
	st.X = pt.X + dx
	st.Y = pt.Y + dy
	st.Baseline = st.Y + asc
	if math.Abs(dc.font.Escapement) > 1e-4 {
		rad := -dc.font.Escapement * math.Pi / 180.0
		st.Matrix = gfxgo.Translate(pt.X, pt.Y).Mul(gfxgo.Rotate(rad)).Mul(gfxgo.Translate(-pt.X, -pt.Y))
	}
	return st
}

// buildGDIGlyphIndexText 按ETO_GLYPH_INDEX字形编号调用底层字体Face提取轮廓与步进构造SceneText图元
// 入参: fonts 字体目录, pt 参考点设备坐标, scaleY 垂直缩放系数, gids 字形索引切片, dxArr 可选逐字间距数组
// 返回: *SceneText 构造的字形索引场景文本元素
func (dc *mfDC) buildGDIGlyphIndexText(fonts *fontCatalog, pt gfxgo.Point, scaleY float64, gids []uint16, dxArr []float64) *SceneText {
	if len(gids) == 0 {
		return nil
	}
	fSize := math.Max(dc.font.Height*scaleY, 1.0)
	asc, desc, _ := fonts.lineMetrics(dc.font.Family, dc.font.Bold, dc.font.Italic, fSize)
	face := fonts.resolveFace(dc.font.Family, dc.font.Bold, dc.font.Italic)
	glyphs := make([]SceneGlyph, 0, len(gids))
	curX := 0.0
	for i, gid := range gids {
		adv := fSize * 0.6
		if i < len(dxArr) && dxArr[i] > 0 {
			adv = dxArr[i]
		} else if face != nil {
			adv = face.Advance(gid) * fSize / 1000.0
		}
		sg := SceneGlyph{
			GID:        gid,
			X:          curX,
			Advance:    adv,
			FontFamily: dc.font.Family,
			Bold:       dc.font.Bold,
			Italic:     dc.font.Italic,
		}
		if face != nil {
			sg.face = face
			sg.FontData = face.RawData()
			sg.FontIndex = face.FaceIndex()
			if face.Info.Family != "" {
				sg.FontFamily = face.Info.Family
			}
			if outline, ok := fonts.glyphOutline(face, gid); ok && !outline.Empty() {
				sg.Outline = outline
			}
		}
		glyphs = append(glyphs, sg)
		curX += adv
	}
	st := &SceneText{
		X:          pt.X,
		Y:          pt.Y,
		Width:      curX,
		Height:     asc + desc,
		FontSize:   fSize,
		Baseline:   pt.Y + asc,
		FontFamily: dc.font.Family,
		Bold:       dc.font.Bold,
		Italic:     dc.font.Italic,
		Underline:  dc.font.Underline,
		Strikeout:  dc.font.Strikeout,
		Color:      dc.textColor,
		Glyphs:     glyphs,
		Matrix:     gfxgo.Identity(),
	}
	if dc.bkMode == emfBkOpaque {
		bg := dc.bkColor
		st.Background = &bg
	}
	dx := 0.0
	switch dc.textAlign & 0x0006 {
	case emfTextAlignCenter:
		dx = -st.Width * 0.5
	case emfTextAlignRight:
		dx = -st.Width
	}
	dy := 0.0
	switch dc.textAlign & 0x0018 {
	case emfTextAlignBaseline:
		dy = -asc
	case emfTextAlignBottom:
		dy = -st.Height
	}
	st.X = pt.X + dx
	st.Y = pt.Y + dy
	st.Baseline = st.Y + asc
	if math.Abs(dc.font.Escapement) > 1e-4 {
		rad := -dc.font.Escapement * math.Pi / 180.0
		st.Matrix = gfxgo.Translate(pt.X, pt.Y).Mul(gfxgo.Rotate(rad)).Mul(gfxgo.Translate(-pt.X, -pt.Y))
	}
	return st
}

// totalTransform 计算EMF+当前容器、页面缩放与世界矩阵合成的最终设备变换矩阵
// 返回: gfxgo.Matrix 合成后的设备仿射变换矩阵
func (p *emfpParser) totalTransform() gfxgo.Matrix {
	sx := p.pageScale * emfpUnitScaleFactor(p.pageUnit, p.dpiX)
	sy := p.pageScale * emfpUnitScaleFactor(p.pageUnit, p.dpiY)
	if !isFiniteFloat(sx) || !isFiniteFloat(sy) {
		return gfxgo.Identity()
	}
	pageMat := gfxgo.Scale(sx, sy)
	m := p.container.Mul(pageMat).Mul(p.world)
	if !mfMatrixFinite(m) {
		return gfxgo.Identity()
	}
	return m
}

// popClipsTo 弹出多余的SceneElementClipPop使裁剪栈回退至指定深度
// 入参: target 目标裁剪栈深度
func (p *emfpParser) popClipsTo(target int) {
	for p.clipDepth > target {
		p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPop})
		p.clipDepth--
	}
}

// currentClipRegion 返回当前逻辑裁剪状态对应的规范化emfpRegion对象
// 返回: emfpRegion 当前逻辑裁剪区域
func (p *emfpParser) currentClipRegion() emfpRegion {
	if !p.hasClip {
		return emfpRegion{IsInfinite: true, IsComplement: true}
	}
	if p.clipEmpty {
		return emfpRegion{IsEmpty: true}
	}
	return emfpNormalizeRegion(emfpRegion{Path: p.clipPath, IsComplement: p.clipComplement})
}

// setClipRegionState 按规范化emfpRegion更新逻辑裁剪状态并同步到场景流
// 入参: reg 目标逻辑裁剪区域
func (p *emfpParser) setClipRegionState(reg emfpRegion) {
	n := emfpNormalizeRegion(reg)
	switch {
	case n.IsInfinite:
		p.hasClip = false
		p.clipEmpty = false
		p.clipComplement = false
		p.clipPath = gfxgo.Path{}
	case n.IsEmpty:
		p.hasClip = true
		p.clipEmpty = true
		p.clipComplement = false
		p.clipPath = gfxgo.Path{}
	default:
		p.hasClip = true
		p.clipEmpty = false
		p.clipComplement = n.IsComplement
		p.clipPath = n.Path
	}
	p.syncClip()
}

// syncClip 将当前逻辑有效裁剪状态原子同步到场景流（始终维持0或1层绝对裁剪确保嵌套Save/Restore无损恢复）
func (p *emfpParser) syncClip() {
	p.popClipsTo(0)
	if p.hasClip && !p.clipEmpty && !p.clipPath.Empty() {
		cp := p.clipPath
		if p.clipComplement {
			cp = emfpComplementClipPath(cp)
		}
		if !cp.Empty() {
			p.elems = append(p.elems, SceneElement{
				Kind: SceneElementClipPush,
				Clip: &SceneClip{Path: cp, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()},
			})
			p.clipDepth = 1
		}
	}
}

// applyClipRegion 按EMF+ CombineMode将局部坐标系区域对象合并到当前逻辑裁剪状态并同步到场景流
// 入参: reg 局部坐标系下的区域对象, mode GDI+裁剪合并模式枚举
func (p *emfpParser) applyClipRegion(reg emfpRegion, mode uint8) {
	devReg := emfpNormalizeRegion(reg)
	if !devReg.IsInfinite && !devReg.IsEmpty {
		devReg = emfpNormalizeRegion(emfpRegion{
			Path:         devReg.Path.Transform(p.totalTransform()),
			IsComplement: devReg.IsComplement,
		})
	}
	p.setClipRegionState(emfpCombineRegions(p.currentClipRegion(), devReg, mode))
}

// applyClipPath 按EMF+ CombineMode更新逻辑有效裁剪路径并同步到场景流
// 入参: raw 局部坐标系下的裁剪路径, mode GDI+裁剪合并模式枚举
func (p *emfpParser) applyClipPath(raw gfxgo.Path, mode uint8) {
	p.applyClipRegion(emfpNormalizeRegion(emfpRegion{Path: raw}), mode)
}

// resolveBrush 按记录Flags与BrushID解析EMF+纯色或对象表画刷
// 入参: flags 记录标志位, brushID 纯色ARGB值或对象表槽位ID
// 返回: emfpBrush 解析出的画刷对象, bool 是否解析成功
func (p *emfpParser) resolveBrush(flags uint16, brushID uint32) (emfpBrush, bool) {
	if flags&0x8000 != 0 {
		return emfpBrush{Kind: emfpBrushSolid, Color: emfpARGBToColor(brushID)}, true
	}
	idx := brushID & 0x3F
	if p.objects[idx].Kind == emfpObjBrush {
		return p.objects[idx].Brush, true
	}
	return emfpBrush{}, false
}

// brushToScenePaint 将EMF+画刷求值为设备坐标系下的统一ScenePaint
// 入参: br EMF+画刷对象, devBounds 设备坐标系下的目标包围盒, mat 当前设备变换矩阵
// 返回: ScenePaint 转换后的场景画刷
func (p *emfpParser) brushToScenePaint(br emfpBrush, devBounds gfxgo.Rect, mat gfxgo.Matrix) ScenePaint {
	switch br.Kind {
	case emfpBrushSolid:
		if br.Color.A <= 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		return SolidScenePaint(br.Color)
	case emfpBrushHatch:
		pat := "cross"
		if int(br.HatchStyle) < len(emfpHatchPatternNames) {
			pat = emfpHatchPatternNames[br.HatchStyle]
		}
		return PatternScenePaint(pat, br.Color, br.BackColor)
	case emfpBrushLinearGrad:
		if len(br.Stops) == 0 {
			return SolidScenePaint(br.StartColor)
		}
		if len(br.Stops) == 1 {
			return SolidScenePaint(br.Stops[0].Color)
		}
		var start, end gfxgo.Point
		if br.Rect.Empty() {
			start = gfxgo.Pt(devBounds.Min.X, devBounds.Center().Y)
			end = gfxgo.Pt(devBounds.Max.X, devBounds.Center().Y)
		} else {
			start = gfxgo.Pt(br.Rect.Min.X, br.Rect.Center().Y)
			end = gfxgo.Pt(br.Rect.Max.X, br.Rect.Center().Y)
			if br.HasMatrix {
				bm := br.Matrix
				start = bm.TransformPoint(start)
				end = bm.TransformPoint(end)
			}
			start = mat.TransformPoint(start)
			end = mat.TransformPoint(end)
		}
		if start.Dist(end) <= 1e-6 {
			start = devBounds.Min
			end = gfxgo.Pt(devBounds.Max.X, devBounds.Min.Y)
		}
		return LinearScenePaint(start, end, br.Stops)
	case emfpBrushPathGrad:
		if len(br.Stops) == 0 {
			return SolidScenePaint(br.CenterColor)
		}
		center := br.CenterPoint
		b := br.Boundary.Bounds()
		if b.Empty() {
			b = devBounds
		} else {
			if br.HasMatrix {
				center = br.Matrix.TransformPoint(center)
				b = b.Transform(br.Matrix)
			}
			center = mat.TransformPoint(center)
			b = b.Transform(mat)
		}
		rad := math.Max(
			math.Max(center.Dist(b.Min), center.Dist(b.Max)),
			math.Max(center.Dist(gfxgo.Pt(b.Max.X, b.Min.Y)), center.Dist(gfxgo.Pt(b.Min.X, b.Max.Y))),
		)
		if rad <= 1e-6 {
			rad = math.Max(devBounds.Width(), devBounds.Height()) * 0.5
		}
		paint := RadialScenePaint(center, math.Max(rad, 1.0), br.Stops)
		paint.Bounds = b
		return paint
	case emfpBrushTexture:
		if br.Image != nil && emfpImageHasPayload(*br.Image) && !br.Image.IsMetafile {
			imgData := br.Image.Data
			if len(imgData) == 0 && br.Image.Bitmap != nil {
				imgData = br.Image.Bitmap.encodePNG(nil)
			}
			if len(imgData) == 0 {
				return ScenePaint{Kind: ScenePaintNone}
			}
			paint := ImageScenePaint(imgData, br.Image.Format, devBounds)
			paint.Tile = br.WrapMode != 4
			paint.TileScaleX = 1
			paint.TileScaleY = 1
			if br.WrapMode == 1 {
				paint.TileFlip = "x"
			} else if br.WrapMode == 2 {
				paint.TileFlip = "y"
			} else if br.WrapMode == 3 {
				paint.TileFlip = "xy"
			}
			return paint
		}
	}
	return ScenePaint{Kind: ScenePaintNone}
}

// penToSceneStroke 将EMF+画笔按World与物理单位规则求值为设备坐标系下的SceneStroke（避免非单位矩阵双重缩放）
// 入参: pen EMF+画笔对象, devBounds 设备坐标系下的目标包围盒, mat 当前设备变换矩阵
// 返回: *SceneStroke 转换后的场景描边指针
func (p *emfpParser) penToSceneStroke(pen emfpPen, devBounds gfxgo.Rect, mat gfxgo.Matrix) *SceneStroke {
	paint := p.brushToScenePaint(pen.Brush, devBounds, mat)
	if paint.Kind == ScenePaintNone {
		return nil
	}
	effScale := 1.0
	if !pen.Cosmetic {
		if pen.Unit == emfpUnitWorld {
			effScale = emfpMatrixAvgScale(mat)
		} else {
			unitScale := emfpUnitScaleFactor(pen.Unit, 0.5*(p.dpiX+p.dpiY))
			effScale = unitScale * emfpMatrixAvgScale(p.container)
		}
		if pen.HasMat {
			effScale *= emfpMatrixAvgScale(pen.Transform)
		}
	}
	w := math.Max(pen.Width*effScale, 0.25)
	if pen.Cosmetic {
		w = 1.0
	}
	var dashes []float64
	if len(pen.Dashes) > 0 {
		dashes = make([]float64, len(pen.Dashes))
		for i, d := range pen.Dashes {
			dashes[i] = math.Max(d*effScale, 0.25)
		}
	}
	return &SceneStroke{
		Paint:      paint,
		Width:      w,
		Cap:        pen.Cap,
		Join:       pen.Join,
		MiterLimit: pen.MiterLimit,
		Dash:       dashes,
		DashOffset: pen.DashOffset * effScale,
		Compound:   pen.Compound,
		Align:      pen.Align,
	}
}

// emitFillPath 将局部坐标系路径经当前总变换填充为ScenePath（复杂路径渐变与仿射/Metafile纹理启用精确着色表面）
// 入参: local 局部坐标系矢量路径, rule 路径填充规则, flags 记录标志位, brushID 纯色值或画刷对象ID
func (p *emfpParser) emitFillPath(local gfxgo.Path, rule gfxgo.FillRule, flags uint16, brushID uint32) {
	if local.Empty() || p.clipEmpty {
		return
	}
	br, ok := p.resolveBrush(flags, brushID)
	if !ok {
		return
	}
	mat := p.totalTransform()
	devPath := local.Transform(mat)
	if isComplexEMFPPathGradient(br) {
		if surf, devB, sok := renderEMFPPathGradientSurfaceBudget(br, devPath, mat, p.budget); sok {
			p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: devPath, Rule: rule, Matrix: gfxgo.Identity()}})
			p.elems = append(p.elems, SceneElement{
				Kind: SceneElementImage,
				Image: &SceneImage{
					Format:  "png",
					Bounds:  devB,
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
					bitmap:  &scenePredecodedBitmap{surf: surf},
				},
			})
			p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPop})
			p.hasContent = true
			return
		}
	}
	if br.Kind == emfpBrushTexture && br.Image != nil && emfpImageHasPayload(*br.Image) && (br.HasMatrix || br.Image.IsMetafile || (!mat.IsZero() && !mat.IsIdentity())) {
		if surf, devB, sok := renderEMFPTextureSurfaceBudget(br, devPath, mat, p.fonts, p.nestDepth, p.budget); sok {
			p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: devPath, Rule: rule, Matrix: gfxgo.Identity()}})
			p.elems = append(p.elems, SceneElement{
				Kind: SceneElementImage,
				Image: &SceneImage{
					Format:  "png",
					Bounds:  devB,
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
					bitmap:  &scenePredecodedBitmap{surf: surf},
				},
			})
			p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPop})
			p.hasContent = true
			return
		}
	}
	paint := p.brushToScenePaint(br, devPath.Bounds(), mat)
	if paint.Kind == ScenePaintNone {
		return
	}
	p.elems = append(p.elems, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     devPath,
			Fill:     paint,
			FillRule: rule,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
	p.hasContent = true
}

// emitStrokePath 将局部坐标系路径经当前总变换描边为ScenePath（支持任意数组EmfPlusCompoundLine及自定义端帽）
// 入参: local 局部坐标系矢量路径, penID 画笔对象表槽位ID
func (p *emfpParser) emitStrokePath(local gfxgo.Path, penID uint8) {
	if local.Empty() || p.clipEmpty {
		return
	}
	obj := p.objects[penID&0x3F]
	if obj.Kind != emfpObjPen {
		return
	}
	mat := p.totalTransform()
	devPath := local.Transform(mat)
	st := p.penToSceneStroke(obj.Pen, devPath.Bounds(), mat)
	if st == nil {
		return
	}
	if len(obj.Pen.CompoundArray) >= 2 && len(obj.Pen.CompoundArray)%2 == 0 {
		emittedBand := false
		for i := 0; i+1 < len(obj.Pen.CompoundArray); i += 2 {
			s0 := obj.Pen.CompoundArray[i]
			e0 := obj.Pen.CompoundArray[i+1]
			if e0 <= s0 {
				continue
			}
			bandW := math.Max((e0-s0)*st.Width, 0.25)
			off := ((s0+e0)*0.5 - 0.5) * st.Width
			bandPath := emfpOffsetPathNormal(devPath, off)
			bandSt := *st
			bandSt.Width = bandW
			bandSt.Compound = ""
			p.elems = append(p.elems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     bandPath,
					FillRule: gfxgo.FillNonZero,
					Stroke:   &bandSt,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			emittedBand = true
		}
		if !emittedBand {
			p.elems = append(p.elems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     devPath,
					FillRule: gfxgo.FillNonZero,
					Stroke:   st,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
		}
	} else {
		p.elems = append(p.elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     devPath,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	hasStartCap := obj.Pen.CustomStartCap != nil || ((obj.Pen.StartCap&0xFF) >= 0x11 && (obj.Pen.StartCap&0xFF) <= 0x14)
	hasEndCap := obj.Pen.CustomEndCap != nil || ((obj.Pen.EndCap&0xFF) >= 0x11 && (obj.Pen.EndCap&0xFF) <= 0x14)
	if hasStartCap || hasEndCap {
		for _, ends := range emfpOpenSubpathEnds(devPath) {
			if hasStartCap {
				p.elems = append(p.elems, buildEMFPCapElements(ends[0], ends[1], obj.Pen.StartCap, obj.Pen.CustomStartCap, st.Width, st.Paint)...)
			}
			if hasEndCap {
				p.elems = append(p.elems, buildEMFPCapElements(ends[2], ends[3], obj.Pen.EndCap, obj.Pen.CustomEndCap, st.Width, st.Paint)...)
			}
		}
	}
	p.hasContent = true
}

// finishObject 将完整对象字节解码并存入EMF+的64槽位对象表
// 入参: objID 对象槽位ID, objType 对象类型枚举, data 完整对象原始字节
func (p *emfpParser) finishObject(objID, objType uint8, data []byte) {
	idx := objID & 0x3F
	switch objType {
	case emfpObjBrush:
		if br, _, ok := emfpParseBrushObjectBudget(data, p.budget); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjBrush, Brush: br}
		}
	case emfpObjPen:
		if pen, ok := emfpParsePenObjectBudget(data, p.budget); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjPen, Pen: pen}
		}
	case emfpObjPath:
		if po, ok := emfpParsePathObject(data); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjPath, Path: po}
		}
	case emfpObjRegion:
		if reg, ok := emfpParseRegionObject(data); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjRegion, Region: reg}
		}
	case emfpObjImage:
		if img, ok := emfpParseImageObjectBudget(data, p.budget); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjImage, Image: img}
		}
	case emfpObjFont:
		if f, ok := emfpParseFontObject(data); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjFont, Font: f}
		}
	case emfpObjStringFormat:
		if sf, ok := emfpParseStringFormatObject(data); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjStringFormat, StringFormat: sf}
		}
	case emfpObjImageAttributes:
		if ia, ok := emfpParseImageAttributesObject(data); ok {
			p.objects[idx] = emfpObject{Kind: emfpObjImageAttributes, ImageAttrs: ia}
		}
	}
}

// execRecord 执行单条EMF+绘制、对象、变换或裁剪指令
// 入参: recType EMF+记录类型编号, flags 记录标志位, data 记录负载字节
func (p *emfpParser) execRecord(recType, flags uint16, data []byte) {
	if p.cont.active && recType != emfpRecObject {
		p.finishObject(p.cont.objID, p.cont.objType, p.cont.data)
		p.cont = emfpContinueBuf{}
	}
	switch recType {
	case emfpRecHeader:
		if len(data) >= 16 {
			dx := float64(binary.LittleEndian.Uint32(data[8:12]))
			dy := float64(binary.LittleEndian.Uint32(data[12:16]))
			if dx > 0 {
				p.dpiX = dx
			}
			if dy > 0 {
				p.dpiY = dy
			}
		}
	case emfpRecObject:
		objID := uint8(flags & 0xFF)
		objType := uint8((flags >> 8) & 0x7F)
		continuable := (flags & 0x8000) != 0
		if continuable {
			if !p.cont.active || p.cont.objID != objID || p.cont.objType != objType {
				if p.cont.active {
					p.finishObject(p.cont.objID, p.cont.objType, p.cont.data)
				}
				if len(data) >= 4 && uint64(len(data)-4) <= metafileMaxTotalSurfaceBytes {
					p.cont = emfpContinueBuf{
						active:  true,
						objID:   objID,
						objType: objType,
						data:    append([]byte(nil), data[4:]...),
					}
				} else {
					p.cont = emfpContinueBuf{}
				}
			} else if len(data) >= 4 && uint64(len(p.cont.data)) <= metafileMaxTotalSurfaceBytes && uint64(len(data)-4) <= metafileMaxTotalSurfaceBytes-uint64(len(p.cont.data)) {
				p.cont.data = append(p.cont.data, data[4:]...)
			} else {
				p.cont = emfpContinueBuf{}
			}
			return
		}
		if p.cont.active && p.cont.objID == objID && p.cont.objType == objType {
			if uint64(len(p.cont.data)) <= metafileMaxTotalSurfaceBytes && uint64(len(data)) <= metafileMaxTotalSurfaceBytes-uint64(len(p.cont.data)) {
				p.cont.data = append(p.cont.data, data...)
				p.finishObject(objID, objType, p.cont.data)
			}
			p.cont = emfpContinueBuf{}
			return
		}
		p.finishObject(objID, objType, data)
	case emfpRecClear:
		if len(data) >= 4 {
			col := emfpARGBToColor(binary.LittleEndian.Uint32(data[0:4]))
			if col.A > 0 && p.hasClip && !p.clipEmpty && !p.clipPath.Empty() {
				clearPath := p.clipPath
				if p.clipComplement {
					clearPath = emfpComplementClipPath(clearPath)
				}
				if !clearPath.Empty() {
					p.elems = append(p.elems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: clearPath, Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
					p.hasContent = true
				}
			}
		}
	case emfpRecFillRects:
		if len(data) >= 8 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			is16 := flags&0x4000 != 0
			elemSize := 16
			if is16 {
				elemSize = 8
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[4:8]), len(data)-8, elemSize)
			rects := emfpReadRects(data[8:], cnt, is16)
			var pb gfxgo.PathBuilder
			for _, r := range rects {
				pb.AddRect(r)
			}
			p.emitFillPath(pb.Build(), gfxgo.FillNonZero, flags, brushID)
		}
	case emfpRecDrawRects:
		if len(data) >= 4 {
			is16 := flags&0x4000 != 0
			elemSize := 16
			if is16 {
				elemSize = 8
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[0:4]), len(data)-4, elemSize)
			rects := emfpReadRects(data[4:], cnt, is16)
			var pb gfxgo.PathBuilder
			for _, r := range rects {
				pb.AddRect(r)
			}
			p.emitStrokePath(pb.Build(), uint8(flags&0xFF))
		}
	case emfpRecFillPolygon:
		if len(data) >= 8 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
			elemSize := 8
			if isRel {
				elemSize = 2
			} else if is16 {
				elemSize = 4
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[4:8]), len(data)-8, elemSize)
			pts, _ := emfpReadPoints(data[8:], cnt, is16, isRel)
			var pb gfxgo.PathBuilder
			appendPolygonToBuilder(&pb, pts, true)
			p.emitFillPath(pb.Build(), gfxgo.FillEvenOdd, flags, brushID)
		}
	case emfpRecDrawLines:
		if len(data) >= 4 {
			is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
			elemSize := 8
			if isRel {
				elemSize = 2
			} else if is16 {
				elemSize = 4
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[0:4]), len(data)-4, elemSize)
			pts, _ := emfpReadPoints(data[4:], cnt, is16, isRel)
			var pb gfxgo.PathBuilder
			appendPolygonToBuilder(&pb, pts, flags&0x2000 != 0)
			p.emitStrokePath(pb.Build(), uint8(flags&0xFF))
		}
	case emfpRecFillEllipse:
		if len(data) >= 12 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			if r, ok := emfpReadSingleRect(data[4:], flags&0x4000 != 0); ok {
				var pb gfxgo.PathBuilder
				pb.AddEllipse(r.Center(), r.Width()*0.5, r.Height()*0.5)
				p.emitFillPath(pb.Build(), gfxgo.FillNonZero, flags, brushID)
			}
		}
	case emfpRecDrawEllipse:
		if r, ok := emfpReadSingleRect(data, flags&0x4000 != 0); ok {
			var pb gfxgo.PathBuilder
			pb.AddEllipse(r.Center(), r.Width()*0.5, r.Height()*0.5)
			p.emitStrokePath(pb.Build(), uint8(flags&0xFF))
		}
	case emfpRecFillPie:
		if len(data) >= 20 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			startDeg, ok1 := readF32LEChecked(data[4:8])
			sweepDeg, ok2 := readF32LEChecked(data[8:12])
			if ok1 && ok2 {
				if r, ok := emfpReadSingleRect(data[12:], flags&0x4000 != 0); ok {
					var pb gfxgo.PathBuilder
					appendGDIPlusArcToBuilder(&pb, r, startDeg, sweepDeg, true)
					p.emitFillPath(pb.Build(), gfxgo.FillNonZero, flags, brushID)
				}
			}
		}
	case emfpRecDrawPie, emfpRecDrawArc:
		if len(data) >= 16 {
			startDeg, ok1 := readF32LEChecked(data[0:4])
			sweepDeg, ok2 := readF32LEChecked(data[4:8])
			if ok1 && ok2 {
				if r, ok := emfpReadSingleRect(data[8:], flags&0x4000 != 0); ok {
					var pb gfxgo.PathBuilder
					appendGDIPlusArcToBuilder(&pb, r, startDeg, sweepDeg, recType == emfpRecDrawPie)
					p.emitStrokePath(pb.Build(), uint8(flags&0xFF))
				}
			}
		}
	case emfpRecFillRegion:
		if len(data) >= 4 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			reg := p.objects[flags&0x3F]
			if reg.Kind == emfpObjRegion && !reg.Region.IsEmpty && !reg.Region.Path.Empty() {
				fillPath := reg.Region.Path
				if reg.Region.IsComplement {
					fillPath = emfpComplementClipPath(fillPath)
				}
				if !fillPath.Empty() {
					p.emitFillPath(fillPath, gfxgo.FillNonZero, flags, brushID)
				}
			}
		}
	case emfpRecFillPath:
		if len(data) >= 4 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			po := p.objects[flags&0x3F]
			if po.Kind == emfpObjPath {
				p.emitFillPath(po.Path.Path, po.Path.FillRule, flags, brushID)
			}
		}
	case emfpRecDrawPath:
		if len(data) >= 4 {
			penID := uint8(binary.LittleEndian.Uint32(data[0:4]) & 0x3F)
			po := p.objects[flags&0x3F]
			if po.Kind == emfpObjPath {
				p.emitStrokePath(po.Path.Path, penID)
			}
		}
	case emfpRecFillClosedCurve:
		if len(data) >= 12 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			tension, okT := readF32LEChecked(data[4:8])
			if !okT {
				return
			}
			is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
			elemSize := 8
			if isRel {
				elemSize = 2
			} else if is16 {
				elemSize = 4
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[8:12]), len(data)-12, elemSize)
			pts, _ := emfpReadPoints(data[12:], cnt, is16, isRel)
			rule := gfxgo.FillEvenOdd
			if flags&0x2000 != 0 {
				rule = gfxgo.FillNonZero
			}
			p.emitFillPath(buildCardinalSplinePath(pts, tension, true, 0, 0), rule, flags, brushID)
		}
	case emfpRecDrawClosedCurve:
		if len(data) >= 8 {
			tension, okT := readF32LEChecked(data[0:4])
			if !okT {
				return
			}
			is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
			elemSize := 8
			if isRel {
				elemSize = 2
			} else if is16 {
				elemSize = 4
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[4:8]), len(data)-8, elemSize)
			pts, _ := emfpReadPoints(data[8:], cnt, is16, isRel)
			p.emitStrokePath(buildCardinalSplinePath(pts, tension, true, 0, 0), uint8(flags&0xFF))
		}
	case emfpRecDrawCurve:
		if len(data) >= 16 {
			tension, okT := readF32LEChecked(data[0:4])
			if !okT {
				return
			}
			offU := uint64(binary.LittleEndian.Uint32(data[4:8]))
			segsU := uint64(binary.LittleEndian.Uint32(data[8:12]))
			is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
			elemSize := 8
			if isRel {
				elemSize = 2
			} else if is16 {
				elemSize = 4
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[12:16]), len(data)-16, elemSize)
			pts, _ := emfpReadPoints(data[16:], cnt, is16, isRel)
			if offU < uint64(len(pts)) {
				off := int(offU)
				segs := len(pts) - 1 - off
				if segsU > 0 && segsU < uint64(segs) {
					segs = int(segsU)
				}
				p.emitStrokePath(buildCardinalSplinePath(pts, tension, false, off, segs), uint8(flags&0xFF))
			}
		}
	case emfpRecDrawBeziers:
		if len(data) >= 4 {
			is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
			elemSize := 8
			if isRel {
				elemSize = 2
			} else if is16 {
				elemSize = 4
			}
			cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[0:4]), len(data)-4, elemSize)
			pts, _ := emfpReadPoints(data[4:], cnt, is16, isRel)
			var pb gfxgo.PathBuilder
			appendPolyBezierToBuilder(&pb, pts, true)
			p.emitStrokePath(pb.Build(), uint8(flags&0xFF))
		}
	case emfpRecDrawImage:
		if len(data) >= 32 {
			imgObj := p.objects[flags&0x3F]
			if imgObj.Kind == emfpObjImage && emfpImageHasPayload(imgObj.Image) {
				attrID := binary.LittleEndian.Uint32(data[0:4])
				var ia *emfpImageAttributes
				if attrID < 64 && p.objects[attrID].Kind == emfpObjImageAttributes {
					cp := p.objects[attrID].ImageAttrs
					ia = &cp
				}
				sx, ok1 := readF32LEChecked(data[8:12])
				sy, ok2 := readF32LEChecked(data[12:16])
				sw, ok3 := readF32LEChecked(data[16:20])
				sh, ok4 := readF32LEChecked(data[20:24])
				if ok1 && ok2 && ok3 && ok4 && isFiniteFloat(sx+sw) && isFiniteFloat(sy+sh) {
					if dst, ok := emfpReadSingleRect(data[24:], flags&0x4000 != 0); ok && !dst.Empty() {
						p.emitImageRect(imgObj.Image, gfxgo.RectXYWH(sx, sy, sw, sh), dst, p.totalTransform(), ia)
					}
				}
			}
		}
	case emfpRecDrawImagePoints:
		if len(data) >= 28 {
			imgObj := p.objects[flags&0x3F]
			if imgObj.Kind == emfpObjImage && emfpImageHasPayload(imgObj.Image) {
				attrID := binary.LittleEndian.Uint32(data[0:4])
				var ia *emfpImageAttributes
				if attrID < 64 && p.objects[attrID].Kind == emfpObjImageAttributes {
					cp := p.objects[attrID].ImageAttrs
					ia = &cp
				}
				sx, ok1 := readF32LEChecked(data[8:12])
				sy, ok2 := readF32LEChecked(data[12:16])
				sw, ok3 := readF32LEChecked(data[16:20])
				sh, ok4 := readF32LEChecked(data[20:24])
				if !ok1 || !ok2 || !ok3 || !ok4 || !isFiniteFloat(sx+sw) || !isFiniteFloat(sy+sh) {
					return
				}
				is16, isRel := flags&0x4000 != 0, flags&0x0800 != 0
				elemSize := 8
				if isRel {
					elemSize = 2
				} else if is16 {
					elemSize = 4
				}
				cnt := mfClampCountU32(binary.LittleEndian.Uint32(data[24:28]), len(data)-28, elemSize)
				pts, _ := emfpReadPoints(data[28:], cnt, is16, isRel)
				if len(pts) >= 3 {
					ux := pts[1].X - pts[0].X
					uy := pts[1].Y - pts[0].Y
					vx := pts[2].X - pts[0].X
					vy := pts[2].Y - pts[0].Y
					paraMat := gfxgo.Affine(ux, uy, vx, vy, pts[0].X, pts[0].Y)
					fullMat := p.totalTransform().Mul(paraMat)
					if mfMatrixFinite(fullMat) {
						p.emitImageRect(imgObj.Image, gfxgo.RectXYWH(sx, sy, sw, sh), gfxgo.RectXYWH(0, 0, 1, 1), fullMat, ia)
					}
				}
			}
		}
	case emfpRecDrawString:
		if len(data) >= 28 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			fmtID := binary.LittleEndian.Uint32(data[4:8])
			nLenU := uint64(binary.LittleEndian.Uint32(data[8:12]))
			lx, ok1 := readF32LEChecked(data[12:16])
			ly, ok2 := readF32LEChecked(data[16:20])
			lw, ok3 := readF32LEChecked(data[20:24])
			lh, ok4 := readF32LEChecked(data[24:28])
			if ok1 && ok2 && ok3 && ok4 && isFiniteFloat(lx+lw) && isFiniteFloat(ly+lh) && nLenU > 0 && mfArrayRangeInBounds(len(data), 28, nLenU, 2) {
				nLen := int(nLenU)
				text := decodeUTF16LEExact(data[28:28+nLen*2], nLen)
				p.emitDrawString(flags, brushID, fmtID, gfxgo.RectXYWH(lx, ly, lw, lh), text)
			}
		}
	case emfpRecDrawDriverString:
		if len(data) >= 16 {
			brushID := binary.LittleEndian.Uint32(data[0:4])
			optFlags := binary.LittleEndian.Uint32(data[4:8])
			matPresent := binary.LittleEndian.Uint32(data[8:12])
			cntU := uint64(binary.LittleEndian.Uint32(data[12:16]))
			glyphBytesU := cntU * 2
			posOffU := 16 + glyphBytesU
			if posOffU%4 != 0 {
				posOffU += 4 - (posOffU % 4)
			}
			posCountU := cntU
			if optFlags&emfpDriverStringRealizedAdvance != 0 {
				posCountU = 1
			}
			if cntU > 0 && posCountU > 0 && mfArrayRangeInBounds(len(data), posOffU, posCountU, 8) {
				cnt := int(cntU)
				posOff := int(posOffU)
				posCount := int(posCountU)
				posEndU := posOffU + posCountU*8
				rawCodes := make([]uint16, cnt)
				for i := 0; i < cnt; i++ {
					rawCodes[i] = binary.LittleEndian.Uint16(data[16+i*2 : 16+i*2+2])
				}
				pts := make([]gfxgo.Point, posCount)
				ptsOK := true
				for i := 0; i < posCount; i++ {
					px, okX := readF32LEChecked(data[posOff+i*8 : posOff+i*8+4])
					py, okY := readF32LEChecked(data[posOff+i*8+4 : posOff+i*8+8])
					if !okX || !okY {
						ptsOK = false
						break
					}
					pts[i] = gfxgo.Pt(px, py)
				}
				if !ptsOK {
					return
				}
				extraMat := gfxgo.Identity()
				if matPresent != 0 && mfRangeInBounds(len(data), posEndU, 24) {
					posEnd := int(posEndU)
					m, okM := readEMFXFormChecked(data[posEnd : posEnd+24])
					if !okM {
						return
					}
					extraMat = m
				}
				p.emitDriverString(flags, brushID, optFlags, rawCodes, pts, extraMat)
			}
		}
	case emfpRecSetWorldTransform:
		if len(data) >= 24 {
			if m, ok := readEMFXFormChecked(data[0:24]); ok {
				p.world = m
			}
		}
	case emfpRecResetWorldTransform:
		p.world = gfxgo.Identity()
	case emfpRecMultiplyWorldTransform:
		if len(data) >= 24 {
			if m, ok := readEMFXFormChecked(data[0:24]); ok {
				var next gfxgo.Matrix
				if flags&0x2000 != 0 {
					next = m.Mul(p.world)
				} else {
					next = p.world.Mul(m)
				}
				if mfMatrixFinite(next) {
					p.world = next
				}
			}
		}
	case emfpRecTranslateWorldTransform:
		if len(data) >= 8 {
			tx, okX := readF32LEChecked(data[0:4])
			ty, okY := readF32LEChecked(data[4:8])
			if okX && okY {
				m := gfxgo.Translate(tx, ty)
				var next gfxgo.Matrix
				if flags&0x2000 != 0 {
					next = m.Mul(p.world)
				} else {
					next = p.world.Mul(m)
				}
				if mfMatrixFinite(next) {
					p.world = next
				}
			}
		}
	case emfpRecScaleWorldTransform:
		if len(data) >= 8 {
			sx, okX := readF32LEChecked(data[0:4])
			sy, okY := readF32LEChecked(data[4:8])
			if okX && okY {
				m := gfxgo.Scale(sx, sy)
				var next gfxgo.Matrix
				if flags&0x2000 != 0 {
					next = m.Mul(p.world)
				} else {
					next = p.world.Mul(m)
				}
				if mfMatrixFinite(next) {
					p.world = next
				}
			}
		}
	case emfpRecRotateWorldTransform:
		if len(data) >= 4 {
			if deg, ok := readF32LEChecked(data[0:4]); ok {
				m := gfxgo.Rotate(deg * math.Pi / 180.0)
				var next gfxgo.Matrix
				if flags&0x2000 != 0 {
					next = m.Mul(p.world)
				} else {
					next = p.world.Mul(m)
				}
				if mfMatrixFinite(next) {
					p.world = next
				}
			}
		}
	case emfpRecSetPageTransform:
		if len(data) >= 4 {
			if sc, ok := readF32LEChecked(data[0:4]); ok && sc > 0 {
				p.pageUnit = uint32(flags & 0xFF)
				p.pageScale = sc
			}
		}
	case emfpRecSave:
		if len(data) >= 4 {
			p.states = append(p.states, emfpState{
				stackID:        binary.LittleEndian.Uint32(data[0:4]),
				world:          p.world,
				pageUnit:       p.pageUnit,
				pageScale:      p.pageScale,
				container:      p.container,
				clipPath:       p.clipPath,
				hasClip:        p.hasClip,
				clipEmpty:      p.clipEmpty,
				clipComplement: p.clipComplement,
			})
		}
	case emfpRecRestore:
		if len(data) >= 4 {
			id := binary.LittleEndian.Uint32(data[0:4])
			p.restoreState(id, false)
		}
	case emfpRecBeginContainer:
		if len(data) >= 36 {
			dx, ok1 := readF32LEChecked(data[0:4])
			dy, ok2 := readF32LEChecked(data[4:8])
			dw, ok3 := readF32LEChecked(data[8:12])
			dh, ok4 := readF32LEChecked(data[12:16])
			sx, ok5 := readF32LEChecked(data[16:20])
			sy, ok6 := readF32LEChecked(data[20:24])
			sw, ok7 := readF32LEChecked(data[24:28])
			sh, ok8 := readF32LEChecked(data[28:32])
			id := binary.LittleEndian.Uint32(data[32:36])
			p.states = append(p.states, emfpState{
				stackID:        id,
				isContainer:    true,
				world:          p.world,
				pageUnit:       p.pageUnit,
				pageScale:      p.pageScale,
				container:      p.container,
				clipPath:       p.clipPath,
				hasClip:        p.hasClip,
				clipEmpty:      p.clipEmpty,
				clipComplement: p.clipComplement,
			})
			curTotal := p.totalTransform()
			if ok1 && ok2 && ok3 && ok4 && ok5 && ok6 && ok7 && ok8 && math.Abs(sw) > 1e-6 && math.Abs(sh) > 1e-6 {
				rx, ry := dw/sw, dh/sh
				mapM := gfxgo.Affine(rx, 0, 0, ry, dx-sx*rx, dy-sy*ry)
				nextC := curTotal.Mul(mapM)
				if mfMatrixFinite(mapM) && mfMatrixFinite(nextC) {
					p.container = nextC
				} else if mfMatrixFinite(curTotal) {
					p.container = curTotal
				}
			} else if mfMatrixFinite(curTotal) {
				p.container = curTotal
			}
			p.world = gfxgo.Identity()
			p.pageUnit = uint32((flags >> 8) & 0xFF)
			p.pageScale = 1.0
		}
	case emfpRecBeginContainerNoParams:
		if len(data) >= 4 {
			id := binary.LittleEndian.Uint32(data[0:4])
			p.states = append(p.states, emfpState{
				stackID:        id,
				isContainer:    true,
				world:          p.world,
				pageUnit:       p.pageUnit,
				pageScale:      p.pageScale,
				container:      p.container,
				clipPath:       p.clipPath,
				hasClip:        p.hasClip,
				clipEmpty:      p.clipEmpty,
				clipComplement: p.clipComplement,
			})
		}
	case emfpRecEndContainer:
		if len(data) >= 4 {
			id := binary.LittleEndian.Uint32(data[0:4])
			p.restoreState(id, true)
		}
	case emfpRecResetClip:
		p.setClipRegionState(emfpRegion{IsInfinite: true, IsComplement: true})
	case emfpRecSetClipRect:
		if len(data) >= 16 {
			x, okX := readF32LEChecked(data[0:4])
			y, okY := readF32LEChecked(data[4:8])
			w, okW := readF32LEChecked(data[8:12])
			h, okH := readF32LEChecked(data[12:16])
			if okX && okY && okW && okH && isFiniteFloat(x+w) && isFiniteFloat(y+h) {
				r := normalizeRectBounds(x, y, x+w, y+h)
				var pb gfxgo.PathBuilder
				pb.AddRect(r)
				p.applyClipPath(pb.Build(), uint8((flags>>8)&0x0F))
			}
		}
	case emfpRecSetClipPath:
		po := p.objects[flags&0x3F]
		if po.Kind == emfpObjPath {
			p.applyClipPath(po.Path.Path, uint8((flags>>8)&0x0F))
		}
	case emfpRecSetClipRegion:
		reg := p.objects[flags&0x3F]
		if reg.Kind == emfpObjRegion {
			p.applyClipRegion(reg.Region, uint8((flags>>8)&0x0F))
		}
	case emfpRecOffsetClip:
		if len(data) >= 8 && p.hasClip && !p.clipEmpty {
			dx, okX := readF32LEChecked(data[0:4])
			dy, okY := readF32LEChecked(data[4:8])
			if okX && okY {
				mat := p.totalTransform()
				v := mat.TransformVector(gfxgo.Pt(dx, dy))
				if mfPointFinite(v) {
					p.clipPath = p.clipPath.Transform(gfxgo.Translate(v.X, v.Y))
					p.syncClip()
				}
			}
		}
	}
}

// restoreState 按StackID回滚EMF+状态栈并精确恢复此前保存的逻辑裁剪状态
// 入参: stackID 待匹配的状态栈ID, container 是否限定仅匹配容器帧
func (p *emfpParser) restoreState(stackID uint32, container bool) {
	idx := -1
	for i := len(p.states) - 1; i >= 0; i-- {
		if p.states[i].stackID == stackID && p.states[i].isContainer == container {
			idx = i
			break
		}
	}
	if idx < 0 {
		return
	}
	st := p.states[idx]
	p.world = st.world
	p.pageUnit = st.pageUnit
	p.pageScale = st.pageScale
	p.container = st.container
	p.clipPath = st.clipPath
	p.hasClip = st.hasClip
	p.clipEmpty = st.clipEmpty
	p.clipComplement = st.clipComplement
	p.states = p.states[:idx]
	p.syncClip()
}

// emitImageRect 将EMF+位图或内嵌Metafile按源裁切、图像属性特效与目标变换输出到场景元素列表
// 入参: img EMF+图像或图元对象, srcRect 源图像采样矩形, dstRect 目标绘制矩形, mat 设备仿射变换矩阵, ia 可选图像属性对象指针
func (p *emfpParser) emitImageRect(img emfpImage, srcRect, dstRect gfxgo.Rect, mat gfxgo.Matrix, ia *emfpImageAttributes) {
	if p.clipEmpty {
		return
	}
	if img.IsMetafile {
		dstB := dstRect.Transform(mat)
		if dstB.Empty() {
			return
		}
		if sub, ok := parseMetafileToSceneElementsBudget(img.Data, dstB.Width(), dstB.Height(), p.fonts, p.nestDepth+1, p.budget); ok && len(sub) > 0 {
			p.elems = append(p.elems, translateMetafileElements(sub, dstB.Min.X, dstB.Min.Y)...)
			p.hasContent = true
		}
		return
	}
	var imgEff *SceneImageEffects
	imgData := img.Data
	imgFmt := img.Format
	imgBmp := img.Bitmap
	if ia != nil {
		imgEff = emfpImageAttributesToSceneEffects(*ia)
		if procSurf, ok := applyEMFPImageAttrsToSurfaceBudget(img, *ia, p.fonts, p.nestDepth, p.budget); ok {
			imgData = nil
			imgFmt = "png"
			imgBmp = &scenePredecodedBitmap{surf: procSurf}
		}
	}
	var crop gfxgo.Rect
	if img.Width > 0 && img.Height > 0 && !srcRect.Empty() {
		iw, ih := float64(img.Width), float64(img.Height)
		if srcRect.Min.X > 0 || srcRect.Min.Y > 0 || srcRect.Max.X < iw || srcRect.Max.Y < ih {
			x0 := clamp01(srcRect.Min.X / iw)
			y0 := clamp01(srcRect.Min.Y / ih)
			x1 := clamp01(srcRect.Max.X / iw)
			y1 := clamp01(srcRect.Max.Y / ih)
			if x1 > x0 && y1 > y0 {
				crop = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
			}
		}
	}
	p.elems = append(p.elems, SceneElement{
		Kind: SceneElementImage,
		Image: &SceneImage{
			Data:         imgData,
			Format:       imgFmt,
			Bounds:       dstRect,
			Crop:         crop,
			Matrix:       mat,
			Opacity:      1,
			ImageEffects: imgEff,
			bitmap:       imgBmp,
		},
	})
	p.hasContent = true
}

// emitDrawString 排版并输出EMF+ DrawString文本图元（支持横排有界宽折行、竖排有界高折列与StringTrimming截断）
// 入参: flags 记录标志位, brushID 纯色值或画刷对象ID, fmtID StringFormat对象ID, layout 文本布局矩形, text 待绘制UTF-8字符串
func (p *emfpParser) emitDrawString(flags uint16, brushID, fmtID uint32, layout gfxgo.Rect, text string) {
	if text == "" || p.clipEmpty || !mfRectFinite(layout) {
		return
	}
	br, ok := p.resolveBrush(flags, brushID)
	if !ok {
		return
	}
	fontObj := p.objects[flags&0x3F]
	f := emfpFont{Family: "Arial", EmSize: 12, Unit: emfpUnitPoint}
	if fontObj.Kind == emfpObjFont {
		f = fontObj.Font
	}
	var sf emfpStringFormat
	if fmtID < 64 && p.objects[fmtID].Kind == emfpObjStringFormat {
		sf = p.objects[fmtID].StringFormat
	}
	mat := p.totalTransform()
	if !mfMatrixFinite(mat) {
		return
	}
	fontSize := f.EmSize
	if f.Unit != emfpUnitWorld {
		fontSize *= emfpUnitScaleFactor(f.Unit, p.dpiY)
		pageY := p.pageScale * emfpUnitScaleFactor(p.pageUnit, p.dpiY)
		if isFiniteFloat(pageY) && pageY > 1e-6 {
			fontSize /= pageY
		}
	}
	if !isFiniteFloat(fontSize) || fontSize <= 0 {
		fontSize = 12
	} else if fontSize < metafileMinFontSizePt {
		fontSize = metafileMinFontSizePt
	} else if fontSize > metafileMaxFontSizePt {
		fontSize = metafileMaxFontSizePt
	}
	rawParas := strings.Split(strings.ReplaceAll(text, "\r\n", "\n"), "\n")
	noWrap := sf.Flags&0x1000 != 0
	isVert := sf.Flags&0x0002 != 0
	asc, desc, gap := p.fonts.lineMetrics(f.Family, f.Bold, f.Italic, fontSize)
	lineH := math.Max(asc+desc+gap, fontSize*1.15)
	col := br.Color
	if br.Kind != emfpBrushSolid && len(br.Stops) > 0 {
		col = br.Stops[0].Color
	}
	if isVert {
		var cols []string
		if layout.Height() > 0 && !noWrap {
			for _, para := range rawParas {
				cols = append(cols, wrapEMFPVerticalTextColumns(p.fonts, f.Family, f.Bold, f.Italic, fontSize, para, layout.Height())...)
			}
		} else {
			cols = rawParas
		}
		clippedCols := false
		if layout.Width() > 0 && len(cols) > 1 {
			maxCols := max(1, int(math.Floor(layout.Width()/lineH)))
			if len(cols) > maxCols {
				cols = cols[:maxCols]
				clippedCols = true
			}
		}
		if layout.Height() > 0 && sf.Trimming > 0 {
			for i := range cols {
				forceEll := clippedCols && i == len(cols)-1 && sf.Trimming >= 3
				cols[i] = trimEMFPVerticalTextColumn(p.fonts, f.Family, f.Bold, f.Italic, fontSize, cols[i], layout.Height(), sf.Trimming, forceEll)
			}
		}
		isRTL := sf.Flags&0x0001 != 0
		totalW := lineH * float64(len(cols))
		startX := layout.Min.X
		rightEdge := layout.Min.X + totalW
		if layout.Width() > 0 {
			if isRTL {
				rightEdge = layout.Max.X
				if sf.LineAlign == 1 {
					rightEdge = layout.Min.X + (layout.Width()+totalW)*0.5
				} else if sf.LineAlign == 2 {
					rightEdge = layout.Min.X + totalW
				}
			} else {
				if sf.LineAlign == 1 {
					startX = layout.Min.X + (layout.Width()-totalW)*0.5
				} else if sf.LineAlign == 2 {
					startX = layout.Max.X - totalW
				}
			}
		}
		for i, colText := range cols {
			if colText == "" {
				continue
			}
			lx := startX + float64(i)*lineH
			if isRTL {
				lx = rightEdge - float64(i+1)*lineH
			}
			colH := measureEMFPVerticalHeight(p.fonts, f.Family, f.Bold, f.Italic, fontSize, colText)
			ly := layout.Min.Y
			if layout.Height() > 0 {
				if sf.Align == 1 {
					ly = layout.Min.Y + (layout.Height()-colH)*0.5
				} else if sf.Align == 2 {
					ly = layout.Max.Y - colH
				}
			}
			st := buildSceneText(p.fonts, lx, ly, fontSize, f.Family, f.Bold, f.Italic, col, colText)
			st.Underline = f.Underline
			st.Strikeout = f.Strikeout
			st.Vertical = true
			st.VerticalMode = "eaVert"
			st.Width = lineH
			st.Height = math.Max(colH, fontSize)
			if br.Kind != emfpBrushSolid {
				fp := p.brushToScenePaint(br, gfxgo.RectXYWH(st.X, st.Y, st.Width, st.Height), gfxgo.Identity())
				if fp.Kind != ScenePaintNone {
					st.Fill = &fp
				}
			}
			st.Matrix = mat
			p.elems = append(p.elems, SceneElement{Kind: SceneElementText, Text: st})
			p.hasContent = true
		}
		return
	}
	var lines []string
	if layout.Width() > 0 && !noWrap {
		for _, para := range rawParas {
			lines = append(lines, wrapEMFPTextLines(p.fonts, f.Family, f.Bold, f.Italic, fontSize, para, layout.Width())...)
		}
	} else {
		lines = rawParas
	}
	clippedVert := false
	if layout.Height() > 0 && len(lines) > 1 {
		maxLines := max(1, int(math.Floor(layout.Height()/lineH)))
		if len(lines) > maxLines {
			lines = lines[:maxLines]
			clippedVert = true
		}
	}
	if layout.Width() > 0 && sf.Trimming > 0 {
		for i := range lines {
			forceEll := clippedVert && i == len(lines)-1 && sf.Trimming >= 3
			lines[i] = trimEMFPTextLine(p.fonts, f.Family, f.Bold, f.Italic, fontSize, lines[i], layout.Width(), sf.Trimming, forceEll)
		}
	}
	totalH := lineH * float64(len(lines))
	startY := layout.Min.Y
	if layout.Height() > 0 {
		if sf.LineAlign == 1 {
			startY = layout.Min.Y + (layout.Height()-totalH)*0.5
		} else if sf.LineAlign == 2 {
			startY = layout.Max.Y - totalH
		}
	}
	for i, ln := range lines {
		if ln == "" {
			continue
		}
		ly := startY + float64(i)*lineH
		st := buildSceneText(p.fonts, layout.Min.X, ly, fontSize, f.Family, f.Bold, f.Italic, col, ln)
		st.Underline = f.Underline
		st.Strikeout = f.Strikeout
		if layout.Width() > 0 {
			if sf.Align == 1 {
				st.X = layout.Min.X + (layout.Width()-st.Width)*0.5
			} else if sf.Align == 2 {
				st.X = layout.Max.X - st.Width
			}
		}
		if br.Kind != emfpBrushSolid {
			fp := p.brushToScenePaint(br, gfxgo.RectXYWH(st.X, st.Y, st.Width, st.Height), gfxgo.Identity())
			if fp.Kind != ScenePaintNone {
				st.Fill = &fp
			}
		}
		st.Matrix = mat
		p.elems = append(p.elems, SceneElement{Kind: SceneElementText, Text: st})
		p.hasContent = true
	}
}

// emitDriverString 按optFlags(CmapLookup/Vertical/RealizedAdvance)输出EMF+ DrawDriverString文本或原始GID字形图元
// 入参: flags 记录标志位, brushID 纯色值或画刷对象ID, optFlags 驱动字符串选项标志, rawCodes UTF-16码元或字形GID切片, pts 字形定位坐标切片, extraMat 附加仿射变换矩阵
func (p *emfpParser) emitDriverString(flags uint16, brushID, optFlags uint32, rawCodes []uint16, pts []gfxgo.Point, extraMat gfxgo.Matrix) {
	if len(rawCodes) == 0 || len(pts) == 0 || p.clipEmpty || !mfMatrixFinite(extraMat) {
		return
	}
	for _, pt := range pts {
		if !mfPointFinite(pt) {
			return
		}
	}
	br, ok := p.resolveBrush(flags, brushID)
	if !ok {
		return
	}
	fontObj := p.objects[flags&0x3F]
	f := emfpFont{Family: "Arial", EmSize: 12, Unit: emfpUnitPoint}
	if fontObj.Kind == emfpObjFont {
		f = fontObj.Font
	}
	mat := p.totalTransform().Mul(extraMat)
	if !mfMatrixFinite(mat) {
		return
	}
	brushMat := gfxgo.Identity()
	if !extraMat.IsZero() && !extraMat.IsIdentity() {
		if inv, invOK := extraMat.Invert(); invOK && mfMatrixFinite(inv) {
			brushMat = inv
		}
	}
	fontSize := f.EmSize
	if f.Unit != emfpUnitWorld {
		fontSize *= emfpUnitScaleFactor(f.Unit, p.dpiY)
		pageY := p.pageScale * emfpUnitScaleFactor(p.pageUnit, p.dpiY)
		if isFiniteFloat(pageY) && pageY > 1e-6 {
			fontSize /= pageY
		}
	}
	if !isFiniteFloat(fontSize) || fontSize <= 0 {
		fontSize = 12
	} else if fontSize < metafileMinFontSizePt {
		fontSize = metafileMinFontSizePt
	} else if fontSize > metafileMaxFontSizePt {
		fontSize = metafileMaxFontSizePt
	}
	col := br.Color
	if br.Kind != emfpBrushSolid && len(br.Stops) > 0 {
		col = br.Stops[0].Color
	}
	asc, desc, _ := p.fonts.lineMetrics(f.Family, f.Bold, f.Italic, fontSize)
	baseX, baseY := pts[0].X, pts[0].Y
	isCmap := optFlags&emfpDriverStringCmapLookup != 0
	isVert := optFlags&emfpDriverStringVertical != 0
	isRealizedAdv := optFlags&emfpDriverStringRealizedAdvance != 0
	if !isCmap {
		face := p.fonts.resolveFace(f.Family, f.Bold, f.Italic)
		ppem := max(16, int(math.Round(fontSize*2.0)))
		glyphs := make([]SceneGlyph, 0, len(rawCodes))
		curX, curY := baseX, baseY
		minX, maxX := baseX, baseX
		minY, maxY := baseY-asc, baseY+desc
		for i, gid := range rawCodes {
			px, py := curX, curY
			if !isRealizedAdv && i < len(pts) {
				px, py = pts[i].X, pts[i].Y
			}
			effGID := gid
			if isVert && face != nil && gid != 0 {
				if vGID, vok := face.VerticalGlyph(gid); vok && vGID != 0 {
					effGID = vGID
				}
			}
			adv := fontSize * 0.6
			if face != nil {
				adv = face.Advance(effGID) * fontSize / 1000.0
			}
			vStep := fontSize * 1.12
			if isVert && face != nil && effGID != 0 {
				if va, vok := face.VerticalAdvance(effGID); vok && va > 0 {
					vStep = va * fontSize / 1000.0
				}
			}
			sg := SceneGlyph{
				GID:        effGID,
				X:          px - baseX,
				YOffset:    baseY - py,
				Advance:    adv,
				FontFamily: f.Family,
				Bold:       f.Bold,
				Italic:     f.Italic,
			}
			if face != nil {
				sg.face = face
				sg.FontData = face.RawData()
				sg.FontIndex = face.FaceIndex()
				if face.Info.Family != "" {
					sg.FontFamily = face.Info.Family
				}
				if rawLayers, lok := face.ColorGlyphLayers(effGID); lok && len(rawLayers) > 0 {
					layers := make([]SceneColorGlyphLayer, 0, len(rawLayers))
					for _, lr := range rawLayers {
						if sl, sok := convertBaseColorLayer(p.fonts, face, lr); sok {
							layers = append(layers, sl)
						}
					}
					sg.ColorLayers = layers
				} else if bData, bFmt, bMetrics, bok := face.ColorGlyphBitmapWithMetrics(effGID, ppem); bok && len(bData) > 0 {
					sg.BitmapData = bData
					sg.BitmapFormat = bFmt
					sg.BitmapMetrics = toSceneColorGlyphMetrics(bMetrics)
				} else if outline, ook := p.fonts.glyphOutline(face, effGID); ook && !outline.Empty() {
					sg.Outline = outline
				}
			}
			glyphs = append(glyphs, sg)
			if px < minX {
				minX = px
			}
			if px+adv > maxX {
				maxX = px + adv
			}
			if py-asc < minY {
				minY = py - asc
			}
			if py+desc > maxY {
				maxY = py + desc
			}
			if isVert {
				curY += vStep
			} else {
				curX += adv
			}
		}
		st := &SceneText{
			X:          baseX,
			Y:          baseY - asc,
			Width:      math.Max(maxX-minX, fontSize),
			Height:     math.Max(maxY-minY, asc+desc),
			FontSize:   fontSize,
			Baseline:   baseY,
			FontFamily: f.Family,
			Bold:       f.Bold,
			Italic:     f.Italic,
			Underline:  f.Underline,
			Strikeout:  f.Strikeout,
			Color:      col,
			Glyphs:     glyphs,
			Matrix:     mat,
		}
		if br.Kind != emfpBrushSolid {
			fp := p.brushToScenePaint(br, gfxgo.RectXYWH(minX, minY, math.Max(maxX-minX, fontSize), math.Max(maxY-minY, fontSize)), brushMat)
			if fp.Kind != ScenePaintNone {
				st.Fill = &fp
			}
		}
		p.elems = append(p.elems, SceneElement{Kind: SceneElementText, Text: st})
		p.hasContent = true
		return
	}
	u16 := make([]uint16, 0, len(rawCodes))
	for _, c := range rawCodes {
		if c != 0 {
			u16 = append(u16, c)
		}
	}
	text := string(utf16.Decode(u16))
	if text == "" {
		return
	}
	st := buildSceneText(p.fonts, baseX, baseY-asc, fontSize, f.Family, f.Bold, f.Italic, col, text)
	st.Baseline = baseY
	st.Underline = f.Underline
	st.Strikeout = f.Strikeout
	if isRealizedAdv {
		if isVert {
			st.Vertical = true
			st.VerticalMode = "eaVert"
			st.Height = math.Max(st.Height, float64(len(st.Glyphs))*fontSize*1.12)
		}
		if br.Kind != emfpBrushSolid {
			fp := p.brushToScenePaint(br, gfxgo.RectXYWH(st.X, st.Y, st.Width, st.Height), brushMat)
			if fp.Kind != ScenePaintNone {
				st.Fill = &fp
			}
		}
		st.Matrix = mat
		p.elems = append(p.elems, SceneElement{Kind: SceneElementText, Text: st})
		p.hasContent = true
		return
	}
	sameLine := !isVert
	if sameLine {
		for i := 1; i < len(pts); i++ {
			if math.Abs(pts[i].Y-baseY) > fontSize*0.15 {
				sameLine = false
				break
			}
		}
	}
	if sameLine && len(st.Glyphs) == len(pts) {
		for i := range st.Glyphs {
			st.Glyphs[i].X = pts[i].X - baseX
			if i+1 < len(pts) {
				st.Glyphs[i].Advance = math.Max(pts[i+1].X-pts[i].X, 0)
			}
		}
		if last := len(st.Glyphs) - 1; last >= 0 {
			st.Width = st.Glyphs[last].X + st.Glyphs[last].Advance
		}
		if br.Kind != emfpBrushSolid {
			fp := p.brushToScenePaint(br, gfxgo.RectXYWH(st.X, st.Y, st.Width, st.Height), brushMat)
			if fp.Kind != ScenePaintNone {
				st.Fill = &fp
			}
		}
		st.Matrix = mat
		p.elems = append(p.elems, SceneElement{Kind: SceneElementText, Text: st})
		p.hasContent = true
		return
	}
	runes := []rune(text)
	for i, r := range runes {
		if i >= len(pts) {
			break
		}
		g := buildSceneText(p.fonts, pts[i].X, pts[i].Y-asc, fontSize, f.Family, f.Bold, f.Italic, col, string(r))
		g.Baseline = pts[i].Y
		g.Underline = f.Underline
		g.Strikeout = f.Strikeout
		if isVert {
			g.Vertical = true
			g.VerticalMode = "eaVert"
		}
		if br.Kind != emfpBrushSolid {
			fp := p.brushToScenePaint(br, gfxgo.RectXYWH(g.X, g.Y, g.Width, g.Height), brushMat)
			if fp.Kind != ScenePaintNone {
				g.Fill = &fp
			}
		}
		g.Matrix = mat
		p.elems = append(p.elems, SceneElement{Kind: SceneElementText, Text: g})
		p.hasContent = true
	}
}
