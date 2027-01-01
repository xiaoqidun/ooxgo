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
	"compress/flate"
	"compress/gzip"
	"context"
	"encoding/base64"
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
	"unicode/utf8"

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
	emfClipXOR                 uint32 = 3
	emfClipDiff                uint32 = 4
	emfClipCopy                uint32 = 5
	emfEtoOpaque               uint32 = 0x0002
	emfEtoClipped              uint32 = 0x0004
	emfEtoGlyphIndex           uint32 = 0x0010
	emfEtoSmallChars           uint32 = 0x0100
	emfEtoNoRect               uint32 = 0x0200
	emfEtoPdy                  uint32 = 0x2000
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
	emfpUnitPixel                   uint32 = 2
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
	dibCompBitfields                uint32 = 3
	dibCompJPEG                     uint32 = 4
	dibCompPNG                      uint32 = 5
	dibCompAlphaBitfields           uint32 = 6
	mfCharSetANSI                   uint8  = 0
	mfCharSetDefault                uint8  = 1
	mfCharSetSymbol                 uint8  = 2
	mfCharSetShiftJIS               uint8  = 128
	mfCharSetHangeul                uint8  = 129
	mfCharSetJohab                  uint8  = 130
	mfCharSetGB2312                 uint8  = 134
	mfCharSetChineseBig5            uint8  = 136
	mfCharSetGreek                  uint8  = 161
	mfCharSetTurkish                uint8  = 162
	mfCharSetVietnamese             uint8  = 163
	mfCharSetHebrew                 uint8  = 177
	mfCharSetArabic                 uint8  = 178
	mfCharSetBaltic                 uint8  = 186
	mfCharSetRussian                uint8  = 204
	mfCharSetThai                   uint8  = 222
	mfCharSetEastEurope             uint8  = 238
	mfCharSetOEM                    uint8  = 255
	mfCP936B64                             = "" +
		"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"
	mfCP950B64 = "" +
		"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"
	mfCP932B64 = "" +
		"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" +
		"AA=="
	mfCP949B64 = "" +
		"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"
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
	mfCP936Once   sync.Once
	mfCP936Table  []uint16
	mfCP950Once   sync.Once
	mfCP950Table  []uint16
	mfCP932Once   sync.Once
	mfCP932Table  []uint16
	mfCP949Once   sync.Once
	mfCP949Table  []uint16
	mfCP1252Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008D, 0x017D, 0x008F,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x009D, 0x017E, 0x0178,
		0x00A0, 0x00A1, 0x00A2, 0x00A3, 0x00A4, 0x00A5, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x00AA, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x00AF,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00B8, 0x00B9, 0x00BA, 0x00BB, 0x00BC, 0x00BD, 0x00BE, 0x00BF,
		0x00C0, 0x00C1, 0x00C2, 0x00C3, 0x00C4, 0x00C5, 0x00C6, 0x00C7, 0x00C8, 0x00C9, 0x00CA, 0x00CB, 0x00CC, 0x00CD, 0x00CE, 0x00CF,
		0x00D0, 0x00D1, 0x00D2, 0x00D3, 0x00D4, 0x00D5, 0x00D6, 0x00D7, 0x00D8, 0x00D9, 0x00DA, 0x00DB, 0x00DC, 0x00DD, 0x00DE, 0x00DF,
		0x00E0, 0x00E1, 0x00E2, 0x00E3, 0x00E4, 0x00E5, 0x00E6, 0x00E7, 0x00E8, 0x00E9, 0x00EA, 0x00EB, 0x00EC, 0x00ED, 0x00EE, 0x00EF,
		0x00F0, 0x00F1, 0x00F2, 0x00F3, 0x00F4, 0x00F5, 0x00F6, 0x00F7, 0x00F8, 0x00F9, 0x00FA, 0x00FB, 0x00FC, 0x00FD, 0x00FE, 0x00FF,
	}
	mfCP1250Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0083, 0x201E, 0x2026, 0x2020, 0x2021, 0x0088, 0x2030, 0x0160, 0x2039, 0x015A, 0x0164, 0x017D, 0x0179,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x0098, 0x2122, 0x0161, 0x203A, 0x015B, 0x0165, 0x017E, 0x017A,
		0x00A0, 0x02C7, 0x02D8, 0x0141, 0x00A4, 0x0104, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x015E, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x017B,
		0x00B0, 0x00B1, 0x02DB, 0x0142, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00B8, 0x0105, 0x015F, 0x00BB, 0x013D, 0x02DD, 0x013E, 0x017C,
		0x0154, 0x00C1, 0x00C2, 0x0102, 0x00C4, 0x0139, 0x0106, 0x00C7, 0x010C, 0x00C9, 0x0118, 0x00CB, 0x011A, 0x00CD, 0x00CE, 0x010E,
		0x0110, 0x0143, 0x0147, 0x00D3, 0x00D4, 0x0150, 0x00D6, 0x00D7, 0x0158, 0x016E, 0x00DA, 0x0170, 0x00DC, 0x00DD, 0x0162, 0x00DF,
		0x0155, 0x00E1, 0x00E2, 0x0103, 0x00E4, 0x013A, 0x0107, 0x00E7, 0x010D, 0x00E9, 0x0119, 0x00EB, 0x011B, 0x00ED, 0x00EE, 0x010F,
		0x0111, 0x0144, 0x0148, 0x00F3, 0x00F4, 0x0151, 0x00F6, 0x00F7, 0x0159, 0x016F, 0x00FA, 0x0171, 0x00FC, 0x00FD, 0x0163, 0x02D9,
	}
	mfCP1251Table = [128]uint16{
		0x0402, 0x0403, 0x201A, 0x0453, 0x201E, 0x2026, 0x2020, 0x2021, 0x20AC, 0x2030, 0x0409, 0x2039, 0x040A, 0x040C, 0x040B, 0x040F,
		0x0452, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x0098, 0x2122, 0x0459, 0x203A, 0x045A, 0x045C, 0x045B, 0x045F,
		0x00A0, 0x040E, 0x045E, 0x0408, 0x00A4, 0x0490, 0x00A6, 0x00A7, 0x0401, 0x00A9, 0x0404, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x0407,
		0x00B0, 0x00B1, 0x0406, 0x0456, 0x0491, 0x00B5, 0x00B6, 0x00B7, 0x0451, 0x2116, 0x0454, 0x00BB, 0x0458, 0x0405, 0x0455, 0x0457,
		0x0410, 0x0411, 0x0412, 0x0413, 0x0414, 0x0415, 0x0416, 0x0417, 0x0418, 0x0419, 0x041A, 0x041B, 0x041C, 0x041D, 0x041E, 0x041F,
		0x0420, 0x0421, 0x0422, 0x0423, 0x0424, 0x0425, 0x0426, 0x0427, 0x0428, 0x0429, 0x042A, 0x042B, 0x042C, 0x042D, 0x042E, 0x042F,
		0x0430, 0x0431, 0x0432, 0x0433, 0x0434, 0x0435, 0x0436, 0x0437, 0x0438, 0x0439, 0x043A, 0x043B, 0x043C, 0x043D, 0x043E, 0x043F,
		0x0440, 0x0441, 0x0442, 0x0443, 0x0444, 0x0445, 0x0446, 0x0447, 0x0448, 0x0449, 0x044A, 0x044B, 0x044C, 0x044D, 0x044E, 0x044F,
	}
	mfCP1253Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x0088, 0x2030, 0x008A, 0x2039, 0x008C, 0x008D, 0x008E, 0x008F,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x0098, 0x2122, 0x009A, 0x203A, 0x009C, 0x009D, 0x009E, 0x009F,
		0x00A0, 0x0385, 0x0386, 0x00A3, 0x00A4, 0x00A5, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x0000, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x2015,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x0384, 0x00B5, 0x00B6, 0x00B7, 0x0388, 0x0389, 0x038A, 0x00BB, 0x038C, 0x00BD, 0x038E, 0x038F,
		0x0390, 0x0391, 0x0392, 0x0393, 0x0394, 0x0395, 0x0396, 0x0397, 0x0398, 0x0399, 0x039A, 0x039B, 0x039C, 0x039D, 0x039E, 0x039F,
		0x03A0, 0x03A1, 0x0000, 0x03A3, 0x03A4, 0x03A5, 0x03A6, 0x03A7, 0x03A8, 0x03A9, 0x03AA, 0x03AB, 0x03AC, 0x03AD, 0x03AE, 0x03AF,
		0x03B0, 0x03B1, 0x03B2, 0x03B3, 0x03B4, 0x03B5, 0x03B6, 0x03B7, 0x03B8, 0x03B9, 0x03BA, 0x03BB, 0x03BC, 0x03BD, 0x03BE, 0x03BF,
		0x03C0, 0x03C1, 0x03C2, 0x03C3, 0x03C4, 0x03C5, 0x03C6, 0x03C7, 0x03C8, 0x03C9, 0x03CA, 0x03CB, 0x03CC, 0x03CD, 0x03CE, 0x0000,
	}
	mfCP1254Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008D, 0x008E, 0x008F,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x009D, 0x009E, 0x0178,
		0x00A0, 0x00A1, 0x00A2, 0x00A3, 0x00A4, 0x00A5, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x00AA, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x00AF,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00B8, 0x00B9, 0x00BA, 0x00BB, 0x00BC, 0x00BD, 0x00BE, 0x00BF,
		0x00C0, 0x00C1, 0x00C2, 0x00C3, 0x00C4, 0x00C5, 0x00C6, 0x00C7, 0x00C8, 0x00C9, 0x00CA, 0x00CB, 0x00CC, 0x00CD, 0x00CE, 0x00CF,
		0x011E, 0x00D1, 0x00D2, 0x00D3, 0x00D4, 0x00D5, 0x00D6, 0x00D7, 0x00D8, 0x00D9, 0x00DA, 0x00DB, 0x00DC, 0x0130, 0x015E, 0x00DF,
		0x00E0, 0x00E1, 0x00E2, 0x00E3, 0x00E4, 0x00E5, 0x00E6, 0x00E7, 0x00E8, 0x00E9, 0x00EA, 0x00EB, 0x00EC, 0x00ED, 0x00EE, 0x00EF,
		0x011F, 0x00F1, 0x00F2, 0x00F3, 0x00F4, 0x00F5, 0x00F6, 0x00F7, 0x00F8, 0x00F9, 0x00FA, 0x00FB, 0x00FC, 0x0131, 0x015F, 0x00FF,
	}
	mfCP1255Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x008A, 0x2039, 0x008C, 0x008D, 0x008E, 0x008F,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x009A, 0x203A, 0x009C, 0x009D, 0x009E, 0x009F,
		0x00A0, 0x00A1, 0x00A2, 0x00A3, 0x20AA, 0x00A5, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x00D7, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x00AF,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00B8, 0x00B9, 0x00F7, 0x00BB, 0x00BC, 0x00BD, 0x00BE, 0x00BF,
		0x05B0, 0x05B1, 0x05B2, 0x05B3, 0x05B4, 0x05B5, 0x05B6, 0x05B7, 0x05B8, 0x05B9, 0x05BA, 0x05BB, 0x05BC, 0x05BD, 0x05BE, 0x05BF,
		0x05C0, 0x05C1, 0x05C2, 0x05C3, 0x05F0, 0x05F1, 0x05F2, 0x05F3, 0x05F4, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
		0x05D0, 0x05D1, 0x05D2, 0x05D3, 0x05D4, 0x05D5, 0x05D6, 0x05D7, 0x05D8, 0x05D9, 0x05DA, 0x05DB, 0x05DC, 0x05DD, 0x05DE, 0x05DF,
		0x05E0, 0x05E1, 0x05E2, 0x05E3, 0x05E4, 0x05E5, 0x05E6, 0x05E7, 0x05E8, 0x05E9, 0x05EA, 0x0000, 0x0000, 0x200E, 0x200F, 0x0000,
	}
	mfCP1256Table = [128]uint16{
		0x20AC, 0x067E, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0679, 0x2039, 0x0152, 0x0686, 0x0698, 0x0688,
		0x06AF, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x06A9, 0x2122, 0x0691, 0x203A, 0x0153, 0x200C, 0x200D, 0x06BA,
		0x00A0, 0x060C, 0x00A2, 0x00A3, 0x00A4, 0x00A5, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x06BE, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x00AF,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00B8, 0x00B9, 0x061B, 0x00BB, 0x00BC, 0x00BD, 0x00BE, 0x061F,
		0x06C1, 0x0621, 0x0622, 0x0623, 0x0624, 0x0625, 0x0626, 0x0627, 0x0628, 0x0629, 0x062A, 0x062B, 0x062C, 0x062D, 0x062E, 0x062F,
		0x0630, 0x0631, 0x0632, 0x0633, 0x0634, 0x0635, 0x0636, 0x00D7, 0x0637, 0x0638, 0x0639, 0x063A, 0x0640, 0x0641, 0x0642, 0x0643,
		0x00E0, 0x0644, 0x00E2, 0x0645, 0x0646, 0x0647, 0x0648, 0x00E7, 0x00E8, 0x00E9, 0x00EA, 0x00EB, 0x0649, 0x064A, 0x00EE, 0x00EF,
		0x064B, 0x064C, 0x064D, 0x064E, 0x00F4, 0x064F, 0x0650, 0x00F7, 0x0651, 0x00F9, 0x0652, 0x00FB, 0x00FC, 0x200E, 0x200F, 0x06D2,
	}
	mfCP1257Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0083, 0x201E, 0x2026, 0x2020, 0x2021, 0x0088, 0x2030, 0x008A, 0x2039, 0x008C, 0x00A8, 0x02C7, 0x00B8,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x0098, 0x2122, 0x009A, 0x203A, 0x009C, 0x00AF, 0x02DB, 0x009F,
		0x00A0, 0x0000, 0x00A2, 0x00A3, 0x00A4, 0x0000, 0x00A6, 0x00A7, 0x00D8, 0x00A9, 0x0156, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x00C6,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00F8, 0x00B9, 0x0157, 0x00BB, 0x00BC, 0x00BD, 0x00BE, 0x00E6,
		0x0104, 0x012E, 0x0100, 0x0106, 0x00C4, 0x00C5, 0x0118, 0x0112, 0x010C, 0x00C9, 0x0179, 0x0116, 0x0122, 0x0136, 0x012A, 0x013B,
		0x0160, 0x0143, 0x0145, 0x00D3, 0x014C, 0x00D5, 0x00D6, 0x00D7, 0x0172, 0x0141, 0x015A, 0x016A, 0x00DC, 0x017B, 0x017D, 0x00DF,
		0x0105, 0x012F, 0x0101, 0x0107, 0x00E4, 0x00E5, 0x0119, 0x0113, 0x010D, 0x00E9, 0x017A, 0x0117, 0x0123, 0x0137, 0x012B, 0x013C,
		0x0161, 0x0144, 0x0146, 0x00F3, 0x014D, 0x00F5, 0x00F6, 0x00F7, 0x0173, 0x0142, 0x015B, 0x016B, 0x00FC, 0x017C, 0x017E, 0x02D9,
	}
	mfCP1258Table = [128]uint16{
		0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x008A, 0x2039, 0x0152, 0x008D, 0x008E, 0x008F,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x009A, 0x203A, 0x0153, 0x009D, 0x009E, 0x0178,
		0x00A0, 0x00A1, 0x00A2, 0x00A3, 0x00A4, 0x00A5, 0x00A6, 0x00A7, 0x00A8, 0x00A9, 0x00AA, 0x00AB, 0x00AC, 0x00AD, 0x00AE, 0x00AF,
		0x00B0, 0x00B1, 0x00B2, 0x00B3, 0x00B4, 0x00B5, 0x00B6, 0x00B7, 0x00B8, 0x00B9, 0x00BA, 0x00BB, 0x00BC, 0x00BD, 0x00BE, 0x00BF,
		0x00C0, 0x00C1, 0x00C2, 0x0102, 0x00C4, 0x00C5, 0x00C6, 0x00C7, 0x00C8, 0x00C9, 0x00CA, 0x00CB, 0x0300, 0x00CD, 0x00CE, 0x00CF,
		0x0110, 0x00D1, 0x0309, 0x00D3, 0x00D4, 0x01A0, 0x00D6, 0x00D7, 0x00D8, 0x00D9, 0x00DA, 0x00DB, 0x00DC, 0x01AF, 0x0303, 0x00DF,
		0x00E0, 0x00E1, 0x00E2, 0x0103, 0x00E4, 0x00E5, 0x00E6, 0x00E7, 0x00E8, 0x00E9, 0x00EA, 0x00EB, 0x0301, 0x00ED, 0x00EE, 0x00EF,
		0x0111, 0x00F1, 0x0323, 0x00F3, 0x00F4, 0x01A1, 0x00F6, 0x00F7, 0x00F8, 0x00F9, 0x00FA, 0x00FB, 0x00FC, 0x01B0, 0x20AB, 0x00FF,
	}
	mfCP874Table = [128]uint16{
		0x20AC, 0x0081, 0x0082, 0x0083, 0x0084, 0x2026, 0x0086, 0x0087, 0x0088, 0x0089, 0x008A, 0x008B, 0x008C, 0x008D, 0x008E, 0x008F,
		0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x0098, 0x0099, 0x009A, 0x009B, 0x009C, 0x009D, 0x009E, 0x009F,
		0x00A0, 0x0E01, 0x0E02, 0x0E03, 0x0E04, 0x0E05, 0x0E06, 0x0E07, 0x0E08, 0x0E09, 0x0E0A, 0x0E0B, 0x0E0C, 0x0E0D, 0x0E0E, 0x0E0F,
		0x0E10, 0x0E11, 0x0E12, 0x0E13, 0x0E14, 0x0E15, 0x0E16, 0x0E17, 0x0E18, 0x0E19, 0x0E1A, 0x0E1B, 0x0E1C, 0x0E1D, 0x0E1E, 0x0E1F,
		0x0E20, 0x0E21, 0x0E22, 0x0E23, 0x0E24, 0x0E25, 0x0E26, 0x0E27, 0x0E28, 0x0E29, 0x0E2A, 0x0E2B, 0x0E2C, 0x0E2D, 0x0E2E, 0x0E2F,
		0x0E30, 0x0E31, 0x0E32, 0x0E33, 0x0E34, 0x0E35, 0x0E36, 0x0E37, 0x0E38, 0x0E39, 0x0E3A, 0x0000, 0x0000, 0x0000, 0x0000, 0x0E3F,
		0x0E40, 0x0E41, 0x0E42, 0x0E43, 0x0E44, 0x0E45, 0x0E46, 0x0E47, 0x0E48, 0x0E49, 0x0E4A, 0x0E4B, 0x0E4C, 0x0E4D, 0x0E4E, 0x0E4F,
		0x0E50, 0x0E51, 0x0E52, 0x0E53, 0x0E54, 0x0E55, 0x0E56, 0x0E57, 0x0E58, 0x0E59, 0x0E5A, 0x0E5B, 0x0000, 0x0000, 0x0000, 0x0000,
	}
	mfUnpremulLUTOnce sync.Once
	mfUnpremulLUT     [256][256]uint8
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
	CharSet    uint8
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

// mfSurfaceBudget 维护单元文件及其嵌套子图元共享的累计像素表面字节、离屏重绘与深度预算、图像缓存与诊断回调
type mfSurfaceBudget struct {
	usedBytes             uint64
	offscreenOps          int
	offscreenElemStep     int
	maxOffscreenOps       int
	maxOffscreenElemSteps int
	maxNestDepth          int
	maxRegionDepth        int
	limits                *gfxgo.Limits
	warn                  WarningFunc
	imgCache              *renderImageCache
	unlimitedGzip         bool
	unlimitedPixels       bool
	unlimitedSurfaceMem   bool
	unlimitedTotalMem     bool
	unlimitedOffscreen    bool
	unlimitedDepth        bool
	maxGzipBytes          int64
	maxSurfacePixels      uint64
	maxSurfaceAllocBytes  uint64
	maxTotalSurfaceBytes  uint64
	gzipWarned            bool
	surfaceWarned         bool
	offscreenWarned       bool
	nestWarned            bool
	regionWarned          bool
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

// emfpRadialEdge 保存星形单调多边形按中心极角排序后的单条边几何与端点色信息
type emfpRadialEdge struct {
	angStart float64
	angEnd   float64
	a        gfxgo.Point
	ex, ey   float64
	rx, ry   float64
	colA     gfxgo.Color
	colB     gfxgo.Color
}

// emfpRadialPolyIndex 为关于中心点极角单调的多边形构建O(log M)极角二分求交索引
type emfpRadialPolyIndex struct {
	monotone bool
	baseAng  float64
	edges    []emfpRadialEdge
	poly     []gfxgo.Point
	colors   []gfxgo.Color
	center   gfxgo.Point
}

// getMetafileUnpremulLUT 惰性初始化并返回精确匹配的8位预乘Alpha反预乘查表指针
// 返回: *[256][256]uint8 反预乘查表数组指针
func getMetafileUnpremulLUT() *[256][256]uint8 {
	mfUnpremulLUTOnce.Do(func() {
		for a := 1; a < 256; a++ {
			au := uint32(a)
			for c := 0; c < 256; c++ {
				v := (uint32(c)*255 + au/2) / au
				if v > 255 {
					v = 255
				}
				mfUnpremulLUT[a][c] = uint8(v)
			}
		}
	})
	return &mfUnpremulLUT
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

// newMetafileSurfaceBudget 按调用方Limits与诊断回调构造元文件预算对象，单侧显式配置正值或负值不启用另一侧默认上限
// 入参: limits 可选资源限额配置, warn 可选非致命诊断回调
// 返回: *mfSurfaceBudget 初始化完成的元文件预算指针
func newMetafileSurfaceBudget(limits *gfxgo.Limits, warn WarningFunc) *mfSurfaceBudget {
	b := &mfSurfaceBudget{
		maxOffscreenOps:       metafileMaxOffscreenOps,
		maxOffscreenElemSteps: metafileMaxOffscreenElemSteps,
		maxNestDepth:          metafileMaxNestDepth,
		maxRegionDepth:        emfpMaxRegionDepth,
		limits:                limits,
		warn:                  warn,
	}
	if limits != nil && (limits.MaxPixels != 0 || limits.MaxMemoryBytes != 0) {
		if limits.MaxMemoryBytes > 0 {
			b.maxGzipBytes = limits.MaxMemoryBytes
			b.maxSurfaceAllocBytes = uint64(limits.MaxMemoryBytes)
			b.maxTotalSurfaceBytes = uint64(limits.MaxMemoryBytes)
		} else {
			b.unlimitedGzip = true
			b.unlimitedSurfaceMem = true
			b.unlimitedTotalMem = true
		}
		if limits.MaxPixels > 0 {
			b.maxSurfacePixels = uint64(limits.MaxPixels)
		} else {
			b.unlimitedPixels = true
		}
		if limits.MaxMemoryBytes < 0 || limits.MaxPixels < 0 {
			b.unlimitedOffscreen = true
			b.unlimitedDepth = true
		} else {
			scale := 1.0
			if limits.MaxMemoryBytes > 0 {
				if r := float64(limits.MaxMemoryBytes) / float64(metafileMaxTotalSurfaceBytes); r > scale {
					scale = r
				}
			}
			if limits.MaxPixels > 0 {
				if r := float64(limits.MaxPixels) / float64(metafileMaxSurfacePixels); r > scale {
					scale = r
				}
			}
			if scale > 1.0 {
				if fOps := math.Ceil(float64(metafileMaxOffscreenOps) * scale); !isFiniteFloat(fOps) || fOps >= float64(math.MaxInt) {
					b.maxOffscreenOps = math.MaxInt
				} else {
					b.maxOffscreenOps = int(fOps)
				}
				if fSteps := math.Ceil(float64(metafileMaxOffscreenElemSteps) * scale); !isFiniteFloat(fSteps) || fSteps >= float64(math.MaxInt) {
					b.maxOffscreenElemSteps = math.MaxInt
				} else {
					b.maxOffscreenElemSteps = int(fSteps)
				}
				if fNest := math.Ceil(float64(metafileMaxNestDepth) * scale); !isFiniteFloat(fNest) || fNest >= float64(math.MaxInt) {
					b.maxNestDepth = math.MaxInt
				} else {
					b.maxNestDepth = int(fNest)
				}
				if fReg := math.Ceil(float64(emfpMaxRegionDepth) * scale); !isFiniteFloat(fReg) || fReg >= float64(math.MaxInt) {
					b.maxRegionDepth = math.MaxInt
				} else {
					b.maxRegionDepth = int(fReg)
				}
			}
		}
	}
	return b
}

// metafileReadHeaderPrefix 提取原始或Gzip压缩元文件的前88字节头部供魔数探测与自然尺寸读取
// 入参: data 元文件原始或压缩字节切片
// 返回: []byte 原始元文件头部字节切片, bool 是否为Gzip压缩封装
func metafileReadHeaderPrefix(data []byte) ([]byte, bool) {
	if len(data) >= 10 && data[0] == 0x1F && data[1] == 0x8B {
		zr, err := gzip.NewReader(bytes.NewReader(data))
		if err != nil {
			return nil, true
		}
		defer zr.Close()
		zr.Multistream(false)
		hdr, err := io.ReadAll(io.LimitReader(zr, 88))
		if err != nil && len(hdr) == 0 {
			return nil, true
		}
		return hdr, true
	}
	if len(data) > 88 {
		return data[:88], false
	}
	return data, false
}

// probeMetafileFormat 仅依据头部魔数快速识别EMF/WMF与Gzip压缩EMZ/WMZ元文件而不受整包解压大小上限阻断
// 入参: data 原始字节切片
// 返回: string 识别到的元文件格式标识(emf/wmf/emz/wmz)，非元文件返回空串
func probeMetafileFormat(data []byte) string {
	hdr, compressed := metafileReadHeaderPrefix(data)
	if len(hdr) >= 88 && binary.LittleEndian.Uint32(hdr[0:4]) == emrHeader && binary.LittleEndian.Uint32(hdr[40:44]) == emfSignature {
		if compressed {
			return "emz"
		}
		return "emf"
	}
	if len(hdr) >= 22 && binary.LittleEndian.Uint32(hdr[0:4]) == wmfAldusMagic {
		if compressed {
			return "wmz"
		}
		return "wmf"
	}
	if len(hdr) >= 18 {
		ft := binary.LittleEndian.Uint16(hdr[0:2])
		hs := binary.LittleEndian.Uint16(hdr[2:4])
		ver := binary.LittleEndian.Uint16(hdr[4:6])
		if (ft == 1 || ft == 2) && hs == 9 && (ver == 0x0300 || ver == 0x0100) {
			if compressed {
				return "wmz"
			}
			return "wmf"
		}
	}
	return ""
}

// metafileNaturalSizePt 从EMF/WMF/EMZ/WMZ文件头读取自然逻辑尺寸（单位pt）供纹理平铺等场景基准换算
// 入参: data 原始或压缩元文件字节切片
// 返回: float64 宽度pt, float64 高度pt, bool 是否读取到有效正尺寸
func metafileNaturalSizePt(data []byte) (float64, float64, bool) {
	hdr, _ := metafileReadHeaderPrefix(data)
	if len(hdr) >= 88 && binary.LittleEndian.Uint32(hdr[0:4]) == emrHeader && binary.LittleEndian.Uint32(hdr[40:44]) == emfSignature {
		fLeft := float64(int32(binary.LittleEndian.Uint32(hdr[24:28])))
		fTop := float64(int32(binary.LittleEndian.Uint32(hdr[28:32])))
		fRight := float64(int32(binary.LittleEndian.Uint32(hdr[32:36])))
		fBottom := float64(int32(binary.LittleEndian.Uint32(hdr[36:40])))
		if fRight > fLeft && fBottom > fTop {
			wPt := (fRight - fLeft) * 72.0 / 2540.0
			hPt := (fBottom - fTop) * 72.0 / 2540.0
			if isFiniteFloat(wPt) && isFiniteFloat(hPt) && wPt > 0 && hPt > 0 {
				return wPt, hPt, true
			}
		}
		bLeft := float64(int32(binary.LittleEndian.Uint32(hdr[8:12])))
		bTop := float64(int32(binary.LittleEndian.Uint32(hdr[12:16])))
		bRight := float64(int32(binary.LittleEndian.Uint32(hdr[16:20])))
		bBottom := float64(int32(binary.LittleEndian.Uint32(hdr[20:24])))
		devW := float64(int32(binary.LittleEndian.Uint32(hdr[72:76])))
		devH := float64(int32(binary.LittleEndian.Uint32(hdr[76:80])))
		mmW := float64(int32(binary.LittleEndian.Uint32(hdr[80:84])))
		mmH := float64(int32(binary.LittleEndian.Uint32(hdr[84:88])))
		dpiX, dpiY := 96.0, 96.0
		if devW > 0 && mmW > 0 {
			dpiX = devW * 25.4 / mmW
		}
		if devH > 0 && mmH > 0 {
			dpiY = devH * 25.4 / mmH
		}
		if bRight > bLeft && bBottom > bTop && dpiX > 0 && dpiY > 0 {
			wPt := (bRight - bLeft) * 72.0 / dpiX
			hPt := (bBottom - bTop) * 72.0 / dpiY
			if isFiniteFloat(wPt) && isFiniteFloat(hPt) && wPt > 0 && hPt > 0 {
				return wPt, hPt, true
			}
		}
		return 0, 0, false
	}
	if len(hdr) >= 22 && binary.LittleEndian.Uint32(hdr[0:4]) == wmfAldusMagic {
		left := float64(int16(binary.LittleEndian.Uint16(hdr[6:8])))
		top := float64(int16(binary.LittleEndian.Uint16(hdr[8:10])))
		right := float64(int16(binary.LittleEndian.Uint16(hdr[10:12])))
		bottom := float64(int16(binary.LittleEndian.Uint16(hdr[12:14])))
		inch := float64(binary.LittleEndian.Uint16(hdr[14:16]))
		if inch <= 0 {
			inch = 1440.0
		}
		wPt := math.Abs(right-left) * 72.0 / inch
		hPt := math.Abs(bottom-top) * 72.0 / inch
		if isFiniteFloat(wPt) && isFiniteFloat(hPt) && wPt > 0 && hPt > 0 {
			return wPt, hPt, true
		}
	}
	return 0, 0, false
}

// decompressMetafileGzipBudget 按元文件预算配置对EMZ/WMZ压缩载荷执行Gzip解压并在超限时发出诊断告警
// 入参: data Gzip压缩字节切片, budget 元文件预算指针
// 返回: []byte 解压后的原始元文件字节切片, bool 是否解压成功且未超限
func decompressMetafileGzipBudget(data []byte, budget *mfSurfaceBudget) ([]byte, bool) {
	if len(data) < 10 || data[0] != 0x1F || data[1] != 0x8B {
		return nil, false
	}
	zr, err := gzip.NewReader(bytes.NewReader(data))
	if err != nil {
		return nil, false
	}
	defer zr.Close()
	zr.Multistream(false)
	if budget != nil && budget.unlimitedGzip {
		raw, rerr := io.ReadAll(zr)
		if rerr != nil {
			return nil, false
		}
		return raw, true
	}
	limit := int64(metafileMaxGzipBytes)
	if budget != nil && budget.maxGzipBytes > 0 {
		limit = budget.maxGzipBytes
	}
	readCap := limit
	if readCap < math.MaxInt64 {
		readCap = limit + 1
	}
	raw, err := io.ReadAll(io.LimitReader(zr, readCap))
	if err != nil {
		return nil, false
	}
	if int64(len(raw)) > limit {
		budget.warnGzipLimit(limit)
		return nil, false
	}
	return raw, true
}

// expandMetafileCore 使用指定字体目录将EMF+/EMF/WMF矢量字节流展开为指定尺寸的统一SceneElement切片并生成字形轮廓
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
	return mfSurfaceAllocBytesBudget(w, h, nil)
}

// mfSurfaceAllocBytesBudget 按元文件预算配置校验单表面宽高与像素字节上限并在超限时发出诊断告警
// 入参: w 表面像素宽度, h 表面像素高度, budget 元文件预算指针
// 返回: uint64 表面占用字节数, bool 是否在单表面限额内
func mfSurfaceAllocBytesBudget(w, h int, budget *mfSurfaceBudget) (uint64, bool) {
	if w <= 0 || h <= 0 {
		return 0, false
	}
	hiPx, pixels := bits.Mul64(uint64(w), uint64(h))
	if hiPx != 0 {
		budget.warnSurfaceLimit(fmt.Sprintf("metafile surface %dx%d pixel count overflow", w, h))
		return 0, false
	}
	if budget == nil || !budget.unlimitedPixels {
		maxPx := metafileMaxSurfacePixels
		if budget != nil && budget.maxSurfacePixels > 0 {
			maxPx = budget.maxSurfacePixels
		}
		if pixels > maxPx {
			budget.warnSurfaceLimit(fmt.Sprintf("metafile surface %dx%d exceeds pixel limit %d", w, h, maxPx))
			return 0, false
		}
	}
	hiB, totalBytes := bits.Mul64(pixels, 4)
	if hiB != 0 || totalBytes > uint64(math.MaxInt) {
		budget.warnSurfaceLimit(fmt.Sprintf("metafile surface %dx%d allocation byte count overflow", w, h))
		return 0, false
	}
	if budget == nil || !budget.unlimitedSurfaceMem {
		maxAlloc := metafileMaxSurfaceAllocBytes
		if budget != nil && budget.maxSurfaceAllocBytes > 0 {
			maxAlloc = budget.maxSurfaceAllocBytes
		}
		if totalBytes > maxAlloc {
			budget.warnSurfaceLimit(fmt.Sprintf("metafile surface %dx%d (%d bytes) exceeds surface memory limit %d", w, h, totalBytes, maxAlloc))
			return 0, false
		}
	}
	return totalBytes, true
}

// mfCanReserveSurface 校验单表面尺寸与元文件级累计表面总预算是否允许新分配
// 入参: w 表面像素宽度, h 表面像素高度, budget 元文件累计表面预算指针
// 返回: uint64 本次表面占用字节数, bool 是否允许分配
func mfCanReserveSurface(w, h int, budget *mfSurfaceBudget) (uint64, bool) {
	need, ok := mfSurfaceAllocBytesBudget(w, h, budget)
	if !ok {
		return 0, false
	}
	if budget != nil && !budget.unlimitedTotalMem {
		maxTotal := metafileMaxTotalSurfaceBytes
		if budget.maxTotalSurfaceBytes > 0 {
			maxTotal = budget.maxTotalSurfaceBytes
		}
		if need > maxTotal || budget.usedBytes > maxTotal-need {
			budget.warnSurfaceLimit(fmt.Sprintf("metafile cumulative surface memory exceeds limit %d bytes", maxTotal))
			return 0, false
		}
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
	if budget.unlimitedOffscreen {
		if budget.offscreenOps < math.MaxInt {
			budget.offscreenOps++
		}
		if budget.offscreenElemStep <= math.MaxInt-steps {
			budget.offscreenElemStep += steps
		} else {
			budget.offscreenElemStep = math.MaxInt
		}
		return true
	}
	maxOps := budget.maxOffscreenOps
	if maxOps <= 0 {
		maxOps = metafileMaxOffscreenOps
	}
	maxSteps := budget.maxOffscreenElemSteps
	if maxSteps <= 0 {
		maxSteps = metafileMaxOffscreenElemSteps
	}
	if budget.offscreenOps >= maxOps || steps > maxSteps || budget.offscreenElemStep > maxSteps-steps {
		budget.warnOffscreenLimit(fmt.Sprintf("metafile offscreen budget exceeded (ops=%d/%d, steps=%d+%d/%d)", budget.offscreenOps, maxOps, budget.offscreenElemStep, steps, maxSteps))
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
	return parseMetafileToSceneElementsBudget(data, targetW, targetH, fonts, 0, newMetafileSurfaceBudget(nil, nil))
}

// parseMetafileToSceneElementsWithLimits 携带可选资源限额与诊断回调统一展开EMF+/EMF/WMF及压缩EMZ/WMZ元文件
// 入参: data 图元原始或压缩字节流, wPt 目标绘制宽度pt, hPt 目标绘制高度pt, fonts 字体目录, limits 可选资源限额配置, warn 可选非致命诊断回调
// 返回: []SceneElement 展开后的场景元素切片, bool 是否识别并展开成功
func parseMetafileToSceneElementsWithLimits(data []byte, wPt, hPt float64, fonts *fontCatalog, limits *gfxgo.Limits, warn WarningFunc) ([]SceneElement, bool) {
	return parseMetafileToSceneElementsBudget(data, wPt, hPt, fonts, 0, newMetafileSurfaceBudget(limits, warn))
}

// parseMetafileToSceneElementsBudget 按嵌套深度上限与共享表面预算统一识别并展开EMF+、经典EMF与WMF图元
// 入参: data 图元原始字节流, targetW 目标绘制宽度, targetH 目标绘制高度, fonts 字体目录, depth 当前递归嵌套深度, budget 共享表面预算指针
// 返回: []SceneElement 展开后的场景元素切片, bool 是否识别并展开成功
func parseMetafileToSceneElementsBudget(data []byte, targetW, targetH float64, fonts *fontCatalog, depth int, budget *mfSurfaceBudget) ([]SceneElement, bool) {
	if budget == nil {
		budget = newMetafileSurfaceBudget(nil, nil)
	}
	if budget.nestDepthExceeded(depth) {
		return nil, false
	}
	if len(data) >= 10 && data[0] == 0x1F && data[1] == 0x8B {
		raw, ok := decompressMetafileGzipBudget(data, budget)
		if !ok {
			return nil, false
		}
		data = raw
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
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
	if budget == nil {
		budget = newMetafileSurfaceBudget(nil, nil)
	}
	if budget.nestDepthExceeded(depth) {
		return nil, false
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

// mfDecodeSparseU16 解压差分游程编码的uint16代码页Unicode映射表
// 入参: b64 Base64编码的raw DEFLATE字节串, total 目标码表槽位总数
// 返回: []uint16 解压后的Unicode BMP映射表
func mfDecodeSparseU16(b64 string, total int) []uint16 {
	comp, err := base64.StdEncoding.DecodeString(b64)
	if err != nil {
		return nil
	}
	fr := flate.NewReader(bytes.NewReader(comp))
	raw, err := io.ReadAll(fr)
	_ = fr.Close()
	if err != nil {
		return nil
	}
	out := make([]uint16, total)
	pos := 0
	idx := 0
	var prev int32
	for pos < len(raw) && idx < total {
		tag, n := binary.Varint(raw[pos:])
		if n <= 0 {
			break
		}
		pos += n
		if tag < 0 {
			idx += int(-tag)
			continue
		}
		for k := 0; k < int(tag) && idx < total; k++ {
			d, m := binary.Varint(raw[pos:])
			if m <= 0 {
				return out
			}
			pos += m
			prev += int32(d)
			out[idx] = uint16(prev)
			idx++
		}
	}
	return out
}

// mfLoadCP936 惰性解压并返回CP936(GBK/GB2312)双字节映射表
// 返回: []uint16 0x81-0xFE乘0x40-0xFE扁平映射表
func mfLoadCP936() []uint16 {
	mfCP936Once.Do(func() {
		mfCP936Table = mfDecodeSparseU16(mfCP936B64, 126*191)
	})
	return mfCP936Table
}

// mfLoadCP950 惰性解压并返回CP950(Big5)双字节映射表
// 返回: []uint16 0x81-0xFE乘0x40-0xFE扁平映射表
func mfLoadCP950() []uint16 {
	mfCP950Once.Do(func() {
		mfCP950Table = mfDecodeSparseU16(mfCP950B64, 126*191)
	})
	return mfCP950Table
}

// mfLoadCP932 惰性解压并返回CP932(Shift-JIS)双字节映射表
// 返回: []uint16 0x81-0x9F与0xE0-0xFC乘0x40-0xFC扁平映射表
func mfLoadCP932() []uint16 {
	mfCP932Once.Do(func() {
		mfCP932Table = mfDecodeSparseU16(mfCP932B64, 60*189)
	})
	return mfCP932Table
}

// mfLoadCP949 惰性解压并返回CP949(UHC/EUC-KR)双字节映射表
// 返回: []uint16 0x81-0xFE乘0x41-0xFE扁平映射表
func mfLoadCP949() []uint16 {
	mfCP949Once.Do(func() {
		mfCP949Table = mfDecodeSparseU16(mfCP949B64, 126*190)
	})
	return mfCP949Table
}

// mfSingleByteTable 返回指定GDI字符集对应的Windows单字节高128位映射表指针
// 入参: charSet Windows GDI lfCharSet值
// 返回: *[128]uint16 0x80-0xFF映射表指针
func mfSingleByteTable(charSet uint8) *[128]uint16 {
	switch charSet {
	case mfCharSetEastEurope:
		return &mfCP1250Table
	case mfCharSetRussian:
		return &mfCP1251Table
	case mfCharSetGreek:
		return &mfCP1253Table
	case mfCharSetTurkish:
		return &mfCP1254Table
	case mfCharSetHebrew:
		return &mfCP1255Table
	case mfCharSetArabic:
		return &mfCP1256Table
	case mfCharSetBaltic:
		return &mfCP1257Table
	case mfCharSetVietnamese:
		return &mfCP1258Table
	case mfCharSetThai:
		return &mfCP874Table
	default:
		return &mfCP1252Table
	}
}

// decodeLatin1String 按MS-EMF零扩展8位字符规范将单字节切片解码为UTF-8文本
// 入参: b 8位字符字节切片
// 返回: string 解码后的UTF-8字符串
func decodeLatin1String(b []byte) string {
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

// decodeANSIString 按默认ANSI(CP1252)字符集将单字节ANSI字符串转换为UTF-8文本
// 入参: b 单字节ANSI数据切片
// 返回: string 解码后的UTF-8字符串
func decodeANSIString(b []byte) string {
	return decodeANSIStringWithCharset(b, mfCharSetANSI)
}

// decodeANSIStringWithCharset 按指定Windows GDI lfCharSet代码页将ANSI/DBCS字节串解码为UTF-8文本
// 入参: b ANSI或多字节数据切片, charSet Windows GDI逻辑字体lfCharSet值
// 返回: string 解码后的UTF-8字符串
func decodeANSIStringWithCharset(b []byte, charSet uint8) string {
	if nul := bytes.IndexByte(b, 0); nul >= 0 {
		b = b[:nul]
	}
	if len(b) == 0 {
		return ""
	}
	if charSet == mfCharSetSymbol {
		return decodeLatin1String(b)
	}
	switch charSet {
	case mfCharSetGB2312:
		tbl := mfLoadCP936()
		var sb strings.Builder
		sb.Grow(len(b) * 2)
		for i := 0; i < len(b); i++ {
			c := b[i]
			if c < 0x80 {
				sb.WriteByte(c)
				continue
			}
			if c == 0x80 {
				sb.WriteRune(0x20AC)
				continue
			}
			if c >= 0x81 && c <= 0xFE && i+1 < len(b) {
				t := b[i+1]
				if t >= 0x40 && t <= 0xFE && len(tbl) == 126*191 {
					if u := tbl[int(c-0x81)*191+int(t-0x40)]; u != 0 {
						sb.WriteRune(rune(u))
						i++
						continue
					}
				}
			}
			sb.WriteRune(rune(c))
		}
		return sb.String()
	case mfCharSetChineseBig5:
		tbl := mfLoadCP950()
		var sb strings.Builder
		sb.Grow(len(b) * 2)
		for i := 0; i < len(b); i++ {
			c := b[i]
			if c < 0x80 {
				sb.WriteByte(c)
				continue
			}
			if c >= 0x81 && c <= 0xFE && i+1 < len(b) {
				t := b[i+1]
				if t >= 0x40 && t <= 0xFE && len(tbl) == 126*191 {
					if u := tbl[int(c-0x81)*191+int(t-0x40)]; u != 0 {
						sb.WriteRune(rune(u))
						i++
						continue
					}
				}
			}
			sb.WriteRune(rune(c))
		}
		return sb.String()
	case mfCharSetShiftJIS:
		tbl := mfLoadCP932()
		var sb strings.Builder
		sb.Grow(len(b) * 2)
		for i := 0; i < len(b); i++ {
			c := b[i]
			if c < 0x80 {
				sb.WriteByte(c)
				continue
			}
			if c >= 0xA1 && c <= 0xDF {
				sb.WriteRune(rune(0xFF61 + int(c-0xA1)))
				continue
			}
			leadIdx := -1
			if c >= 0x81 && c <= 0x9F {
				leadIdx = int(c - 0x81)
			} else if c >= 0xE0 && c <= 0xFC {
				leadIdx = 31 + int(c-0xE0)
			}
			if leadIdx >= 0 && i+1 < len(b) {
				t := b[i+1]
				if t >= 0x40 && t <= 0xFC && len(tbl) == 60*189 {
					if u := tbl[leadIdx*189+int(t-0x40)]; u != 0 {
						sb.WriteRune(rune(u))
						i++
						continue
					}
				}
			}
			sb.WriteRune(rune(c))
		}
		return sb.String()
	case mfCharSetHangeul, mfCharSetJohab:
		tbl := mfLoadCP949()
		var sb strings.Builder
		sb.Grow(len(b) * 2)
		for i := 0; i < len(b); i++ {
			c := b[i]
			if c < 0x80 {
				sb.WriteByte(c)
				continue
			}
			if c >= 0x81 && c <= 0xFE && i+1 < len(b) {
				t := b[i+1]
				if t >= 0x41 && t <= 0xFE && len(tbl) == 126*190 {
					if u := tbl[int(c-0x81)*190+int(t-0x41)]; u != 0 {
						sb.WriteRune(rune(u))
						i++
						continue
					}
				}
			}
			sb.WriteRune(rune(c))
		}
		return sb.String()
	}
	if (charSet == mfCharSetDefault || charSet == mfCharSetOEM) && utf8.Valid(b) {
		hasHigh := false
		for _, c := range b {
			if c >= 0x80 {
				hasHigh = true
				break
			}
		}
		if hasHigh {
			return string(b)
		}
	}
	tbl := mfSingleByteTable(charSet)
	var sb strings.Builder
	sb.Grow(len(b) * 2)
	for _, c := range b {
		if c < 0x80 {
			sb.WriteByte(c)
		} else if u := tbl[c-0x80]; u != 0 {
			sb.WriteRune(rune(u))
		} else {
			sb.WriteRune(rune(c))
		}
	}
	return sb.String()
}

// mfCompactDBCSDx 当DBCS文本按字节槽位提供逐字间距数组时将双字节字符对应的相邻间距合并为单字间距
// 入参: raw 原始ANSI字节切片, charSet 字体字符集, dxArr 原始间距数组
// 返回: []float64 按解码字符对齐后的间距数组
func mfCompactDBCSDx(raw []byte, charSet uint8, dxArr []float64) []float64 {
	if len(dxArr) == 0 || len(dxArr) != len(raw) {
		return dxArr
	}
	if nul := bytes.IndexByte(raw, 0); nul >= 0 {
		raw = raw[:nul]
	}
	if len(raw) == 0 {
		return nil
	}
	var out []float64
	switch charSet {
	case mfCharSetGB2312:
		tbl := mfLoadCP936()
		out = make([]float64, 0, len(raw))
		for i := 0; i < len(raw); i++ {
			c := raw[i]
			if c >= 0x81 && c <= 0xFE && i+1 < len(raw) {
				t := raw[i+1]
				if t >= 0x40 && t <= 0xFE && len(tbl) == 126*191 && tbl[int(c-0x81)*191+int(t-0x40)] != 0 {
					out = append(out, dxArr[i]+dxArr[i+1])
					i++
					continue
				}
			}
			out = append(out, dxArr[i])
		}
		return out
	case mfCharSetChineseBig5:
		tbl := mfLoadCP950()
		out = make([]float64, 0, len(raw))
		for i := 0; i < len(raw); i++ {
			c := raw[i]
			if c >= 0x81 && c <= 0xFE && i+1 < len(raw) {
				t := raw[i+1]
				if t >= 0x40 && t <= 0xFE && len(tbl) == 126*191 && tbl[int(c-0x81)*191+int(t-0x40)] != 0 {
					out = append(out, dxArr[i]+dxArr[i+1])
					i++
					continue
				}
			}
			out = append(out, dxArr[i])
		}
		return out
	case mfCharSetShiftJIS:
		tbl := mfLoadCP932()
		out = make([]float64, 0, len(raw))
		for i := 0; i < len(raw); i++ {
			c := raw[i]
			leadIdx := -1
			if c >= 0x81 && c <= 0x9F {
				leadIdx = int(c - 0x81)
			} else if c >= 0xE0 && c <= 0xFC {
				leadIdx = 31 + int(c-0xE0)
			}
			if leadIdx >= 0 && i+1 < len(raw) {
				t := raw[i+1]
				if t >= 0x40 && t <= 0xFC && len(tbl) == 60*189 && tbl[leadIdx*189+int(t-0x40)] != 0 {
					out = append(out, dxArr[i]+dxArr[i+1])
					i++
					continue
				}
			}
			out = append(out, dxArr[i])
		}
		return out
	case mfCharSetHangeul, mfCharSetJohab:
		tbl := mfLoadCP949()
		out = make([]float64, 0, len(raw))
		for i := 0; i < len(raw); i++ {
			c := raw[i]
			if c >= 0x81 && c <= 0xFE && i+1 < len(raw) {
				t := raw[i+1]
				if t >= 0x41 && t <= 0xFE && len(tbl) == 126*190 && tbl[int(c-0x81)*190+int(t-0x41)] != 0 {
					out = append(out, dxArr[i]+dxArr[i+1])
					i++
					continue
				}
			}
			out = append(out, dxArr[i])
		}
		return out
	default:
		return dxArr
	}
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
	case emfpUnitPixel:
		return 1.0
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
	return emfpParseRegionObjectBudget(b, nil)
}

// emfpParseRegionObjectBudget 按元文件预算深度上限递归解码EmfPlusRegion对象树
// 入参: b EmfPlusRegion对象原始字节, budget 共享表面与深度预算指针
// 返回: emfpRegion 解码后的区域对象, bool 是否解码成功
func emfpParseRegionObjectBudget(b []byte, budget *mfSurfaceBudget) (emfpRegion, bool) {
	if len(b) < 8 {
		return emfpRegion{}, false
	}
	reg, _, ok := emfpParseRegionNodeDepth(b, 8, 0, budget)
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
	return emfpParseRegionNodeDepth(b, off, 0, nil)
}

// emfpParseRegionNodeDepth 按共享预算递归深度上限解码单个EmfPlusRegionNode及其左右子节点
// 入参: b 区域对象字节切片, off 当前节点起始偏移, depth 当前递归深度, budget 共享表面与深度预算指针
// 返回: emfpRegion 解码后的区域节点, int 节点结束后的字节偏移, bool 是否解码成功
func emfpParseRegionNodeDepth(b []byte, off, depth int, budget *mfSurfaceBudget) (emfpRegion, int, bool) {
	if budget.regionDepthExceeded(depth) || off < 0 || !mfRangeInBounds(len(b), uint64(off), 4) {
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
		left, nextOff, ok1 := emfpParseRegionNodeDepth(b, off, depth+1, budget)
		if !ok1 {
			return emfpRegion{}, off, false
		}
		right, endOff, ok2 := emfpParseRegionNodeDepth(b, nextOff, depth+1, budget)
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
			_, maxMem := mfBaseImageLimits(budget)
			fmtName := baseimg.DetectWithLimits(payload, maxMem)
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
		} else if comp == dibCompBitfields && hdrSize == 40 {
			palBytesU = 12
		} else if comp == dibCompAlphaBitfields && hdrSize == 40 {
			palBytesU = 16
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
			case emfClipDiff, emfClipXOR:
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
			if mode == emfClipOr || mode == emfClipXOR {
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
			case emfClipXOR:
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
		case emfClipXOR:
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
				lfCharSet := lf[23]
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
						CharSet:    lfCharSet,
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
				hasRcl := rclX0 != rclX1 && rclY0 != rclY1
				if hasRcl {
					cp0 := dc.mapPoint(rclX0, rclY0)
					cp1 := dc.mapPoint(rclX1, rclY1)
					clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
					hasRcl = !clipRect.Empty()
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
				var advDevX, advDevY float64
				_, sy := dc.scaleFactors()
				dxArr, dyArr, hasPdy := dc.readEMFTextDxDy(rec, offDxU, nCharsU, fOpts)
				if nCharsU > 0 && offStrU > 0 && offStrU < uint64(len(rec)) {
					offStr := int(offStrU)
					if fOpts&emfEtoGlyphIndex != 0 {
						if recType == emrExtTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
							nChars := int(nCharsU)
							gids := make([]uint16, nChars)
							for i := 0; i < nChars; i++ {
								gids[i] = binary.LittleEndian.Uint16(rec[offStr+i*2 : offStr+i*2+2])
							}
							st, advDevX, advDevY = dc.buildGDIGlyphIndexTextWithDy(fonts, dc.mapPoint(refX, refY), sy, gids, dxArr, dyArr, hasPdy)
						}
					} else {
						var text string
						if recType == emrExtTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
							nChars := int(nCharsU)
							text = decodeUTF16LEExact(rec[offStr:offStr+nChars*2], nChars)
						} else if recType == emrExtTextOutA && mfRangeInBounds(len(rec), offStrU, nCharsU) {
							nChars := int(nCharsU)
							raw := rec[offStr : offStr+nChars]
							text = decodeANSIStringWithCharset(raw, dc.font.CharSet)
							dxArr = mfCompactDBCSDx(raw, dc.font.CharSet, dxArr)
							if len(dyArr) > 0 {
								dyArr = mfCompactDBCSDx(raw, dc.font.CharSet, dyArr)
							}
						}
						if text != "" {
							st, advDevX, advDevY = dc.buildGDITextAtPointWithDy(fonts, dc.mapPoint(refX, refY), sy, text, dxArr, dyArr, hasPdy)
						}
					}
				}
				if st != nil {
					if dc.textAlign&emfTextAlignUpdateCP != 0 {
						dc.advanceTextCP(refX, refY, advDevX, advDevY)
					}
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
				_, sy := dc.scaleFactors()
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
					if dc.textAlign&emfTextAlignUpdateCP != 0 {
						refX, refY = dc.curX, dc.curY
					}
					var clipRect gfxgo.Rect
					hasRcl := rclX0 != rclX1 && rclY0 != rclY1
					if hasRcl {
						cp0, cp1 := dc.mapPoint(rclX0, rclY0), dc.mapPoint(rclX1, rclY1)
						clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
						hasRcl = !clipRect.Empty()
					}
					if fOpts&emfEtoOpaque != 0 && hasRcl {
						var pb gfxgo.PathBuilder
						pb.AddRect(clipRect)
						elems = append(elems, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(dc.bkColor), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
						})
					}
					dxArr, dyArr, hasPdy := dc.readEMFTextDxDy(rec, offDxU, nCharsU, fOpts)
					var st *SceneText
					var advDevX, advDevY float64
					if nCharsU > 0 && offStrU > 0 && offStrU < uint64(len(rec)) {
						offStr := int(offStrU)
						if fOpts&emfEtoGlyphIndex != 0 {
							if recType == emrPolyTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
								nChars := int(nCharsU)
								gids := make([]uint16, nChars)
								for i := 0; i < nChars; i++ {
									gids[i] = binary.LittleEndian.Uint16(rec[offStr+i*2 : offStr+i*2+2])
								}
								st, advDevX, advDevY = dc.buildGDIGlyphIndexTextWithDy(fonts, dc.mapPoint(refX, refY), sy, gids, dxArr, dyArr, hasPdy)
							}
						} else {
							var text string
							if recType == emrPolyTextOutW && mfArrayRangeInBounds(len(rec), offStrU, nCharsU, 2) {
								nChars := int(nCharsU)
								text = decodeUTF16LEExact(rec[offStr:offStr+nChars*2], nChars)
							} else if recType == emrPolyTextOutA && mfRangeInBounds(len(rec), offStrU, nCharsU) {
								nChars := int(nCharsU)
								raw := rec[offStr : offStr+nChars]
								text = decodeANSIStringWithCharset(raw, dc.font.CharSet)
								dxArr = mfCompactDBCSDx(raw, dc.font.CharSet, dxArr)
								if len(dyArr) > 0 {
									dyArr = mfCompactDBCSDx(raw, dc.font.CharSet, dyArr)
								}
							}
							if text != "" {
								st, advDevX, advDevY = dc.buildGDITextAtPointWithDy(fonts, dc.mapPoint(refX, refY), sy, text, dxArr, dyArr, hasPdy)
							}
						}
					}
					if st != nil {
						if dc.textAlign&emfTextAlignUpdateCP != 0 {
							dc.advanceTextCP(refX, refY, advDevX, advDevY)
						}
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
					if rclX0 != rclX1 && rclY0 != rclY1 {
						cp0, cp1 := dc.mapPoint(rclX0, rclY0), dc.mapPoint(rclX1, rclY1)
						clipRect = normalizeRectBounds(cp0.X, cp0.Y, cp1.X, cp1.Y)
						hasRcl = !clipRect.Empty()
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
				var advDevX, advDevY float64
				if nCharsU > 0 && strOff < len(rec) {
					if fOpts&emfEtoSmallChars != 0 && mfRangeInBounds(len(rec), uint64(strOff), nCharsU) {
						nChars := int(nCharsU)
						if fOpts&emfEtoGlyphIndex != 0 {
							gids := make([]uint16, nChars)
							for i := 0; i < nChars; i++ {
								gids[i] = uint16(rec[strOff+i])
							}
							st, advDevX, advDevY = dc.buildGDIGlyphIndexTextWithDy(fonts, dc.mapPoint(refX, refY), sy, gids, nil, nil, false)
						} else {
							st, advDevX, advDevY = dc.buildGDITextAtPointWithDy(fonts, dc.mapPoint(refX, refY), sy, decodeLatin1String(rec[strOff:strOff+nChars]), nil, nil, false)
						}
					} else if fOpts&emfEtoSmallChars == 0 && mfArrayRangeInBounds(len(rec), uint64(strOff), nCharsU, 2) {
						nChars := int(nCharsU)
						if fOpts&emfEtoGlyphIndex != 0 {
							gids := make([]uint16, nChars)
							for i := 0; i < nChars; i++ {
								gids[i] = binary.LittleEndian.Uint16(rec[strOff+i*2 : strOff+i*2+2])
							}
							st, advDevX, advDevY = dc.buildGDIGlyphIndexTextWithDy(fonts, dc.mapPoint(refX, refY), sy, gids, nil, nil, false)
						} else {
							st, advDevX, advDevY = dc.buildGDITextAtPointWithDy(fonts, dc.mapPoint(refX, refY), sy, decodeUTF16LEExact(rec[strOff:strOff+nChars*2], nChars), nil, nil, false)
						}
					}
				}
				if st != nil {
					if dc.textAlign&emfTextAlignUpdateCP != 0 {
						dc.advanceTextCP(refX, refY, advDevX, advDevY)
					}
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
	if budget == nil {
		budget = newMetafileSurfaceBudget(nil, nil)
	}
	if budget.nestDepthExceeded(depth) {
		return nil, false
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
				lfCharSet := lf[13]
				fam := decodeANSIStringWithCharset(lf[18:], lfCharSet)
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
						CharSet:    lfCharSet,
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
					text := decodeANSIStringWithCharset(rec[8:8+nLen], dc.font.CharSet)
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
					raw := rec[off : off+nLen]
					text := decodeANSIStringWithCharset(raw, dc.font.CharSet)
					padded := nLen + (nLen & 1)
					dxOff := off + padded
					sx, sy := wmfScale()
					var dxArr []float64
					if dxOff+nLen*2 <= len(rec) {
						dxArr = make([]float64, nLen)
						for i := 0; i < nLen; i++ {
							dxArr[i] = float64(int16(binary.LittleEndian.Uint16(rec[dxOff+i*2:dxOff+i*2+2]))) * sx
						}
						dxArr = mfCompactDBCSDx(raw, dc.font.CharSet, dxArr)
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
	if !embeddedEMFInvalid && len(embeddedEMF) >= 88 && !budget.nestDepthExceeded(depth+1) {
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

// transformMetafileElements 对展开后的图元场景元素序列应用完整仿射变换矩阵（保留旋转、错切、镜像与缩放）
// 入参: elems 待变换的场景元素切片, m 目标仿射变换矩阵
// 返回: []SceneElement 变换后的场景元素切片
func transformMetafileElements(elems []SceneElement, m gfxgo.Matrix) []SceneElement {
	if len(elems) == 0 || m.IsZero() || m.IsIdentity() {
		return elems
	}
	a := m.AffineParams()
	if math.Abs(a[0]-1) <= 1e-9 && math.Abs(a[1]) <= 1e-9 && math.Abs(a[2]) <= 1e-9 && math.Abs(a[3]-1) <= 1e-9 {
		return translateMetafileElements(elems, a[4], a[5])
	}
	avgScale := emfpMatrixAvgScale(m)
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
			if ci.Matrix.IsZero() {
				ci.Matrix = gfxgo.Identity()
			}
			ci.Matrix = m.Mul(ci.Matrix)
			out[i] = SceneElement{Kind: SceneElementImage, Image: &ci}
		case SceneElementText:
			if el.Text == nil {
				out[i] = el
				continue
			}
			ct := *el.Text
			if ct.Matrix.IsZero() {
				ct.Matrix = gfxgo.Identity()
			}
			ct.Matrix = m.Mul(ct.Matrix)
			out[i] = SceneElement{Kind: SceneElementText, Text: &ct}
		default:
			out[i] = el
		}
	}
	return out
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
			} else if comp == dibCompBitfields && hdrSizeU == 40 {
				palBytesU = 12
			} else if comp == dibCompAlphaBitfields && hdrSizeU == 40 {
				palBytesU = 16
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

// mfBaseImageLimits 从元文件预算对象提取透传给底层图像解码器的像素与内存上限（0默认，负值不限，单侧配置时另一侧不启用默认上限）
// 入参: budget 共享表面预算指针
// 返回: int64 像素上限, int64 内存字节上限
func mfBaseImageLimits(budget *mfSurfaceBudget) (int64, int64) {
	if budget == nil {
		return 0, 0
	}
	if budget.limits != nil {
		return extractBaseImageLimits(budget.limits)
	}
	var maxPx, maxMem int64
	if budget.unlimitedPixels {
		maxPx = -1
	} else if budget.maxSurfacePixels > 0 {
		if budget.maxSurfacePixels > math.MaxInt64 {
			maxPx = math.MaxInt64
		} else {
			maxPx = int64(budget.maxSurfacePixels)
		}
	}
	if budget.unlimitedSurfaceMem {
		maxMem = -1
	} else if budget.maxSurfaceAllocBytes > 0 {
		if budget.maxSurfaceAllocBytes > math.MaxInt64 {
			maxMem = math.MaxInt64
		} else {
			maxMem = int64(budget.maxSurfaceAllocBytes)
		}
	}
	if maxPx == 0 && maxMem == 0 {
		return 0, 0
	}
	if maxPx == 0 {
		maxPx = -1
	}
	if maxMem == 0 {
		maxMem = -1
	}
	return maxPx, maxMem
}

// decodeDIBToSurfaceBudget 按统一限额与共享表面预算将DIB头与像素字节解码为预乘RGBA8像素表面
// 入参: bmi BITMAPINFO头字节, bits 像素字节, budget 共享表面预算指针
// 返回: *gfxgo.Surface 解码后的像素表面, bool 是否解码成功
func decodeDIBToSurfaceBudget(bmi, bits []byte, budget *mfSurfaceBudget) (*gfxgo.Surface, bool) {
	bmp, ok := dibToBMPBytes(bmi, bits)
	if !ok {
		return nil, false
	}
	maxPx, maxMem := mfBaseImageLimits(budget)
	rgba, _, err := baseimg.DecodeWithLimits(context.Background(), bmp, maxPx, maxMem)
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

// mfRectsIntersect 判断两个二维矩形是否相交或接触
// 入参: a 矩形A, b 矩形B
// 返回: bool 是否相交
func mfRectsIntersect(a, b gfxgo.Rect) bool {
	return a.Min.X <= b.Max.X && a.Max.X >= b.Min.X && a.Min.Y <= b.Max.Y && a.Max.Y >= b.Min.Y
}

// filterSceneElemsForRegion 对历史场景元素按目标离屏采样区域做无损AABB粗裁剪以跳过完全在视口外的图元
// 入参: elems 已累积的场景元素列表, region 目标采样设备坐标矩形
// 返回: []SceneElement 过滤后仍可能影响目标区域的场景元素切片
func filterSceneElemsForRegion(elems []SceneElement, region gfxgo.Rect) []SceneElement {
	if len(elems) <= 8 || region.Empty() || !mfRectFinite(region) {
		return elems
	}
	pad := math.Max(2.0, math.Max(region.Width(), region.Height())*0.02)
	expanded := gfxgo.Rect{
		Min: gfxgo.Pt(region.Min.X-pad, region.Min.Y-pad),
		Max: gfxgo.Pt(region.Max.X+pad, region.Max.Y+pad),
	}
	out := make([]SceneElement, 0, len(elems))
	nonIdentGroupDepth := 0
	for _, el := range elems {
		switch el.Kind {
		case SceneElementGroupPush:
			if el.Group != nil && !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
				nonIdentGroupDepth++
			}
			out = append(out, el)
		case SceneElementGroupPop:
			if nonIdentGroupDepth > 0 {
				nonIdentGroupDepth--
			}
			out = append(out, el)
		case SceneElementClipPush, SceneElementClipPop:
			out = append(out, el)
		case SceneElementPath:
			if nonIdentGroupDepth == 0 && el.Path != nil {
				b := el.Path.Path.Bounds()
				if !b.Empty() && mfRectFinite(b) {
					if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
						b = transformRectBounds(b, el.Path.Matrix)
					}
					if el.Path.Stroke != nil && el.Path.Stroke.Width > 0 {
						sw := el.Path.Stroke.Width * 2.0
						b.Min.X -= sw
						b.Min.Y -= sw
						b.Max.X += sw
						b.Max.Y += sw
					}
					if !mfRectsIntersect(b, expanded) {
						continue
					}
				}
			}
			out = append(out, el)
		case SceneElementImage:
			if nonIdentGroupDepth == 0 && el.Image != nil {
				b := el.Image.Bounds
				if !b.Empty() && mfRectFinite(b) {
					if !el.Image.Matrix.IsZero() && !el.Image.Matrix.IsIdentity() {
						b = transformRectBounds(b, el.Image.Matrix)
					}
					if !mfRectsIntersect(b, expanded) {
						continue
					}
				}
			}
			out = append(out, el)
		case SceneElementText:
			if nonIdentGroupDepth == 0 && el.Text != nil && el.Text.Width > 0 && el.Text.Height > 0 {
				b := gfxgo.RectXYWH(el.Text.X, el.Text.Y, el.Text.Width, el.Text.Height)
				if !el.Text.Matrix.IsZero() && !el.Text.Matrix.IsIdentity() {
					b = transformRectBounds(b, el.Text.Matrix)
				}
				if !mfRectsIntersect(b, expanded) {
					continue
				}
			}
			out = append(out, el)
		default:
			out = append(out, el)
		}
	}
	return out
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
	filtered := filterSceneElemsForRegion(elems, region)
	if !mfReserveOffscreenOp(budget, len(filtered)) {
		return nil, false
	}
	if len(filtered) == 0 {
		surf, ok := mfNewSurface(w, h, budget)
		if !ok || surf == nil {
			return nil, false
		}
		surf.Clear(bg)
		return surf, true
	}
	norm := normalizeMetafileSceneElements(filtered, region, float64(w), float64(h))
	ps := &PageScene{
		Width:    float64(w),
		Height:   float64(h),
		Elements: norm,
	}
	var rLimits *gfxgo.Limits
	var rWarn WarningFunc
	var imgCache *renderImageCache
	if budget != nil {
		rLimits = budget.limits
		rWarn = budget.warn
		imgCache = budget.ensureImageCache()
	}
	rgba, err := renderSceneToRGBACore(context.Background(), ps, RenderOptions{DPI: 72, Background: &bg, Limits: rLimits}, fonts, rWarn, imgCache)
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
	if surf.Format == gfxgo.PixelRGBA8Premul && len(surf.Data) >= surf.Height*surf.Stride {
		o := y*surf.Stride + x*4
		a := surf.Data[o+3]
		if a == 0 {
			return 0, 0, 0, 0
		}
		if a == 255 {
			return surf.Data[o], surf.Data[o+1], surf.Data[o+2], 255
		}
		lut := &getMetafileUnpremulLUT()[a]
		return lut[surf.Data[o]], lut[surf.Data[o+1]], lut[surf.Data[o+2]], a
	}
	c := surf.RGBA8At(x, y)
	if c.A == 0 {
		return 0, 0, 0, 0
	}
	if c.A == 255 {
		return c.R, c.G, c.B, 255
	}
	lut := &getMetafileUnpremulLUT()[c.A]
	return lut[c.R], lut[c.G], lut[c.B], c.A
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
	lut := getMetafileUnpremulLUT()
	outData := outSurf.Data
	outStride := outSurf.Stride
	srcFast := srcSurf != nil && srcSurf.Format == gfxgo.PixelRGBA8Premul && len(srcSurf.Data) >= srcSurf.Height*srcSurf.Stride
	dstFast := dstSurf != nil && dstSurf.Format == gfxgo.PixelRGBA8Premul && len(dstSurf.Data) >= dstSurf.Height*dstSurf.Stride
	invOutW := effSW / float64(outW)
	invOutH := effSH / float64(outH)
	var srcXMap []int
	if srcSurf != nil {
		srcXMap = make([]int, outW)
		sMaxX := srcSurf.Width - 1
		for x := 0; x < outW; x++ {
			sx := int(math.Floor(srcX + (float64(x)+0.5)*invOutW))
			if sx < 0 {
				sx = 0
			} else if sx > sMaxX {
				sx = sMaxX
			}
			srcXMap[x] = sx
		}
	}
	for y := 0; y < outH; y++ {
		oRow := outData[y*outStride : y*outStride+outW*4]
		var sRow []byte
		var sy int
		if srcSurf != nil {
			sy = int(math.Floor(srcY + (float64(y)+0.5)*invOutH))
			if sy < 0 {
				sy = 0
			} else if sy >= srcSurf.Height {
				sy = srcSurf.Height - 1
			}
			if srcFast {
				sRow = srcSurf.Data[sy*srcSurf.Stride : sy*srcSurf.Stride+srcSurf.Width*4]
			}
		}
		var dRow []byte
		if dstFast {
			dy := y
			if dy >= dstSurf.Height {
				dy = dstSurf.Height - 1
			}
			dRow = dstSurf.Data[dy*dstSurf.Stride : dy*dstSurf.Stride+dstSurf.Width*4]
		}
		for x := 0; x < outW; x++ {
			sr, sg, sb := uint8(0), uint8(0), uint8(0)
			if srcSurf != nil {
				sx := srcXMap[x]
				if srcFast {
					so := sx * 4
					sa := sRow[so+3]
					if sa == 255 {
						sr, sg, sb = sRow[so], sRow[so+1], sRow[so+2]
					} else if sa != 0 {
						rowLUT := &lut[sa]
						sr, sg, sb = rowLUT[sRow[so]], rowLUT[sRow[so+1]], rowLUT[sRow[so+2]]
					}
				} else {
					sr, sg, sb, _ = surfacePixelUnpremul8(srcSurf, sx, sy)
				}
			}
			dr, dg, db := uint8(255), uint8(255), uint8(255)
			if dstSurf != nil {
				if dstFast {
					dx := x
					if dx >= dstSurf.Width {
						dx = dstSurf.Width - 1
					}
					do := dx * 4
					da := dRow[do+3]
					if da == 255 {
						dr, dg, db = dRow[do], dRow[do+1], dRow[do+2]
					} else if da == 0 {
						dr, dg, db = 0, 0, 0
					} else {
						rowLUT := &lut[da]
						dr, dg, db = rowLUT[dRow[do]], rowLUT[dRow[do+1]], rowLUT[dRow[do+2]]
					}
				} else {
					dr, dg, db, _ = surfacePixelUnpremul8(dstSurf, x, y)
				}
			}
			oo := x * 4
			oRow[oo] = evalROP3Byte(ropIdx, pr, sr, dr)
			oRow[oo+1] = evalROP3Byte(ropIdx, pg, sg, dg)
			oRow[oo+2] = evalROP3Byte(ropIdx, pb, sb, db)
			oRow[oo+3] = 255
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
	lut := getMetafileUnpremulLUT()
	outData := outSurf.Data
	outStride := outSurf.Stride
	maskFast := maskSurf.Format == gfxgo.PixelRGBA8Premul && len(maskSurf.Data) >= maskSurf.Height*maskSurf.Stride
	srcFast := srcSurf != nil && srcSurf.Format == gfxgo.PixelRGBA8Premul && len(srcSurf.Data) >= srcSurf.Height*srcSurf.Stride
	dstFast := dstSurf != nil && dstSurf.Format == gfxgo.PixelRGBA8Premul && len(dstSurf.Data) >= dstSurf.Height*dstSurf.Stride
	maskXMap := make([]int, outW)
	mMaxX := maskSurf.Width - 1
	invMaskW := maskW / float64(outW)
	invMaskH := maskH / float64(outH)
	for x := 0; x < outW; x++ {
		mx := int(math.Floor(xMask + (float64(x)+0.5)*invMaskW))
		if mx < 0 {
			mx = 0
		} else if mx > mMaxX {
			mx = mMaxX
		}
		maskXMap[x] = mx
	}
	var srcXMap []int
	invSrcW := effSW / float64(outW)
	invSrcH := effSH / float64(outH)
	if srcSurf != nil {
		srcXMap = make([]int, outW)
		sMaxX := srcSurf.Width - 1
		for x := 0; x < outW; x++ {
			sx := int(math.Floor(srcX + (float64(x)+0.5)*invSrcW))
			if sx < 0 {
				sx = 0
			} else if sx > sMaxX {
				sx = sMaxX
			}
			srcXMap[x] = sx
		}
	}
	for y := 0; y < outH; y++ {
		oRow := outData[y*outStride : y*outStride+outW*4]
		my := int(math.Floor(yMask + (float64(y)+0.5)*invMaskH))
		if my < 0 {
			my = 0
		} else if my >= maskSurf.Height {
			my = maskSurf.Height - 1
		}
		var mRow []byte
		if maskFast {
			mRow = maskSurf.Data[my*maskSurf.Stride : my*maskSurf.Stride+maskSurf.Width*4]
		}
		var sRow []byte
		var sy int
		if srcSurf != nil {
			sy = int(math.Floor(srcY + (float64(y)+0.5)*invSrcH))
			if sy < 0 {
				sy = 0
			} else if sy >= srcSurf.Height {
				sy = srcSurf.Height - 1
			}
			if srcFast {
				sRow = srcSurf.Data[sy*srcSurf.Stride : sy*srcSurf.Stride+srcSurf.Width*4]
			}
		}
		var dRow []byte
		if dstFast {
			dy := y
			if dy >= dstSurf.Height {
				dy = dstSurf.Height - 1
			}
			dRow = dstSurf.Data[dy*dstSurf.Stride : dy*dstSurf.Stride+dstSurf.Width*4]
		}
		for x := 0; x < outW; x++ {
			mx := maskXMap[x]
			var mr, mg, mb uint8
			if maskFast {
				mo := mx * 4
				ma := mRow[mo+3]
				if ma == 255 {
					mr, mg, mb = mRow[mo], mRow[mo+1], mRow[mo+2]
				} else if ma != 0 {
					rowLUT := &lut[ma]
					mr, mg, mb = rowLUT[mRow[mo]], rowLUT[mRow[mo+1]], rowLUT[mRow[mo+2]]
				}
			} else {
				mr, mg, mb, _ = surfacePixelUnpremul8(maskSurf, mx, my)
			}
			activeIdx := bgIdx
			if (uint32(mr) + uint32(mg) + uint32(mb)) >= 384 {
				activeIdx = fgIdx
			}
			oo := x * 4
			if activeIdx == 0xAA {
				oRow[oo], oRow[oo+1], oRow[oo+2], oRow[oo+3] = 0, 0, 0, 0
				continue
			}
			sr, sg, sb := uint8(0), uint8(0), uint8(0)
			if srcSurf != nil {
				sx := srcXMap[x]
				if srcFast {
					so := sx * 4
					sa := sRow[so+3]
					if sa == 255 {
						sr, sg, sb = sRow[so], sRow[so+1], sRow[so+2]
					} else if sa != 0 {
						rowLUT := &lut[sa]
						sr, sg, sb = rowLUT[sRow[so]], rowLUT[sRow[so+1]], rowLUT[sRow[so+2]]
					}
				} else {
					sr, sg, sb, _ = surfacePixelUnpremul8(srcSurf, sx, sy)
				}
			}
			dr, dg, db := uint8(255), uint8(255), uint8(255)
			if dstSurf != nil {
				if dstFast {
					dx := x
					if dx >= dstSurf.Width {
						dx = dstSurf.Width - 1
					}
					do := dx * 4
					da := dRow[do+3]
					if da == 255 {
						dr, dg, db = dRow[do], dRow[do+1], dRow[do+2]
					} else if da == 0 {
						dr, dg, db = 0, 0, 0
					} else {
						rowLUT := &lut[da]
						dr, dg, db = rowLUT[dRow[do]], rowLUT[dRow[do+1]], rowLUT[dRow[do+2]]
					}
				} else {
					dr, dg, db, _ = surfacePixelUnpremul8(dstSurf, x, y)
				}
			}
			oRow[oo] = evalROP3Byte(activeIdx, pr, sr, dr)
			oRow[oo+1] = evalROP3Byte(activeIdx, pg, sg, dg)
			oRow[oo+2] = evalROP3Byte(activeIdx, pb, sb, db)
			oRow[oo+3] = 255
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
		var rLimits *gfxgo.Limits
		var rWarn WarningFunc
		var imgCache *renderImageCache
		if budget != nil {
			rLimits = budget.limits
			rWarn = budget.warn
			imgCache = budget.ensureImageCache()
		}
		if rgba, rerr := renderSceneToRGBACore(context.Background(), ps, RenderOptions{DPI: 72, Limits: rLimits}, fonts, rWarn, imgCache); rerr == nil && rgba != nil {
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
	lut := getMetafileUnpremulLUT()
	outData := outSurf.Data
	outStride := outSurf.Stride
	if surf.Format == gfxgo.PixelRGBA8Premul && len(surf.Data) >= surf.Height*surf.Stride {
		for y := 0; y < ph; y++ {
			sRow := surf.Data[y*surf.Stride : y*surf.Stride+pw*4]
			oRow := outData[y*outStride : y*outStride+pw*4]
			for x := 0; x < pw; x++ {
				o := x * 4
				a := sRow[o+3]
				var r, g, bl uint8
				if a == 255 {
					r, g, bl = sRow[o], sRow[o+1], sRow[o+2]
				} else if a != 0 {
					rowLUT := &lut[a]
					r, g, bl = rowLUT[sRow[o]], rowLUT[sRow[o+1]], rowLUT[sRow[o+2]]
				}
				oRow[o] = 255 - r
				oRow[o+1] = 255 - g
				oRow[o+2] = 255 - bl
				oRow[o+3] = 255
			}
		}
	} else {
		for y := 0; y < ph; y++ {
			oRow := outData[y*outStride : y*outStride+pw*4]
			for x := 0; x < pw; x++ {
				r, g, bl, _ := surfacePixelUnpremul8(surf, x, y)
				o := x * 4
				oRow[o] = 255 - r
				oRow[o+1] = 255 - g
				oRow[o+2] = 255 - bl
				oRow[o+3] = 255
			}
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

// buildEMFPRadialPolyIndex 检测多边形是否关于中心点星形单调并构建升序极角扇区二分索引
// 入参: center 渐变中心点, poly 多边形顶点切片, colors 多边形围边色切片
// 返回: emfpRadialPolyIndex 构建完成的极角索引（非单调时自动标记monotone=false回退全边扫描）
func buildEMFPRadialPolyIndex(center gfxgo.Point, poly []gfxgo.Point, colors []gfxgo.Color) emfpRadialPolyIndex {
	idx := emfpRadialPolyIndex{poly: poly, colors: colors, center: center}
	n := len(poly)
	if n < 3 {
		return idx
	}
	colorAt := func(i int) gfxgo.Color {
		if len(colors) == 0 {
			return gfxgo.Transparent
		}
		if i < len(colors) {
			return colors[i]
		}
		return colors[len(colors)-1]
	}
	angs := make([]float64, n)
	for i, pt := range poly {
		dx, dy := pt.X-center.X, pt.Y-center.Y
		if dx*dx+dy*dy <= 1e-12 {
			return idx
		}
		angs[i] = math.Atan2(dy, dx)
	}
	sign := 0
	totalTurn := 0.0
	deltas := make([]float64, n)
	for i := 0; i < n; i++ {
		d := angs[(i+1)%n] - angs[i]
		for d > math.Pi {
			d -= 2 * math.Pi
		}
		for d < -math.Pi {
			d += 2 * math.Pi
		}
		if math.Abs(d) <= 1e-9 {
			deltas[i] = 0
			continue
		}
		if d > math.Pi-1e-6 || d < -math.Pi+1e-6 {
			return idx
		}
		if d > 0 {
			if sign < 0 {
				return idx
			}
			sign = 1
		} else {
			if sign > 0 {
				return idx
			}
			sign = -1
		}
		deltas[i] = d
		totalTurn += d
	}
	if sign == 0 || math.Abs(math.Abs(totalTurn)-2*math.Pi) > 1e-3 {
		return idx
	}
	edges := make([]emfpRadialEdge, 0, n)
	baseAng := angs[0]
	cur := 0.0
	if sign > 0 {
		for i := 0; i < n; i++ {
			next := cur + deltas[i]
			if deltas[i] > 1e-9 {
				a := poly[i]
				b := poly[(i+1)%n]
				edges = append(edges, emfpRadialEdge{
					angStart: cur,
					angEnd:   next,
					a:        a,
					ex:       b.X - a.X,
					ey:       b.Y - a.Y,
					rx:       a.X - center.X,
					ry:       a.Y - center.Y,
					colA:     colorAt(i),
					colB:     colorAt((i + 1) % n),
				})
			}
			cur = next
		}
	} else {
		for i := n - 1; i >= 0; i-- {
			d := -deltas[i]
			next := cur + d
			if d > 1e-9 {
				b := poly[i]
				a := poly[(i+1)%n]
				edges = append(edges, emfpRadialEdge{
					angStart: cur,
					angEnd:   next,
					a:        a,
					ex:       b.X - a.X,
					ey:       b.Y - a.Y,
					rx:       a.X - center.X,
					ry:       a.Y - center.Y,
					colA:     colorAt((i + 1) % n),
					colB:     colorAt(i),
				})
			}
			cur = next
		}
	}
	if len(edges) == 0 {
		return idx
	}
	idx.monotone = true
	idx.baseAng = baseAng
	idx.edges = edges
	return idx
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
	polyIdx := buildEMFPRadialPolyIndex(br.CenterPoint, poly, br.SurroundColors)
	var coreIdx emfpRadialPolyIndex
	hasCore := false
	if br.HasFocusScales && (br.FocusScaleX > 0 || br.FocusScaleY > 0) {
		corePoly := make([]gfxgo.Point, len(poly))
		for i, pt := range poly {
			corePoly[i] = gfxgo.Pt(
				br.CenterPoint.X+(pt.X-br.CenterPoint.X)*br.FocusScaleX,
				br.CenterPoint.Y+(pt.Y-br.CenterPoint.Y)*br.FocusScaleY,
			)
		}
		coreIdx = buildEMFPRadialPolyIndex(br.CenterPoint, corePoly, nil)
		hasCore = true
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
		tEdge, edgeCol, hit := polyIdx.evalRay(dir)
		if !hit || tEdge <= 1e-9 {
			if len(br.SurroundColors) > 0 {
				return br.SurroundColors[0]
			}
			return br.CenterColor
		}
		tCore := 0.0
		if hasCore {
			if tc, _, hitC := coreIdx.evalRay(dir); hitC && tc > 0 {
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
// 入参: v 连续纹理坐标, size 纹理单维像素长度, wrapMode EMF+包裹模式(0..4), flipAxis 当前坐标轴是否按奇偶瓦片镜像翻转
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
		var rLimits *gfxgo.Limits
		var rWarn WarningFunc
		if budget != nil {
			rLimits = budget.limits
			rWarn = budget.warn
		}
		rgba, err := renderSceneToRGBACore(context.Background(), ps, RenderOptions{DPI: 72, Limits: rLimits}, fonts, rWarn, nil)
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
	maxPx, maxMem := mfBaseImageLimits(budget)
	rgba, _, err := baseimg.DecodeWithLimits(context.Background(), im.Data, maxPx, maxMem)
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

// warnGzipLimit 在触发压缩元文件解压上限时通过回调发出诊断告警
// 入参: limit 生效的解压字节上限
func (b *mfSurfaceBudget) warnGzipLimit(limit int64) {
	if b == nil || b.warn == nil || b.gzipWarned {
		return
	}
	b.gzipWarned = true
	b.warn(Diagnostic{
		Stage:   "metafile",
		Code:    "metafileGzipLimitExceeded",
		Message: fmt.Sprintf("metafile gzip payload exceeded %d bytes limit", limit),
	})
}

// warnSurfaceLimit 在触发元文件离屏表面像素或内存上限时通过回调发出诊断告警
// 入参: msg 详细超限诊断说明
func (b *mfSurfaceBudget) warnSurfaceLimit(msg string) {
	if b == nil || b.warn == nil || b.surfaceWarned {
		return
	}
	b.surfaceWarned = true
	b.warn(Diagnostic{
		Stage:   "metafile",
		Code:    "metafileSurfaceLimitExceeded",
		Message: msg,
	})
}

// warnOffscreenLimit 在触发元文件离屏操作次数或元素步数上限时通过回调发出诊断告警
// 入参: msg 详细超限诊断说明
func (b *mfSurfaceBudget) warnOffscreenLimit(msg string) {
	if b == nil || b.warn == nil || b.offscreenWarned {
		return
	}
	b.offscreenWarned = true
	b.warn(Diagnostic{
		Stage:   "metafile",
		Code:    "metafileOffscreenLimitExceeded",
		Message: msg,
	})
}

// allowContinueBytes 校验EMF+分段连续对象缓冲累计长度是否在预算范围内并在超限时发出告警
// 入参: curLen 当前已累计字节数, addLen 本次待追加字节数
// 返回: bool 是否允许继续追加
func (b *mfSurfaceBudget) allowContinueBytes(curLen, addLen uint64) bool {
	if curLen > uint64(math.MaxInt) || addLen > uint64(math.MaxInt)-curLen {
		b.warnSurfaceLimit("metafile continuable object buffer size overflow")
		return false
	}
	if b != nil && b.unlimitedTotalMem {
		return true
	}
	maxTotal := metafileMaxTotalSurfaceBytes
	if b != nil && b.maxTotalSurfaceBytes > 0 {
		maxTotal = b.maxTotalSurfaceBytes
	}
	if curLen > maxTotal || addLen > maxTotal-curLen {
		b.warnSurfaceLimit(fmt.Sprintf("metafile continuable object buffer exceeds limit %d bytes", maxTotal))
		return false
	}
	return true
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

// readEMFTextDxDy 按是否置位ETO_PDY解析EMF文本记录的逐字水平步进与可选垂直位移数组
// 入参: rec 当前EMF记录字节, offDxU 偏移数组起始位置, nCharsU 字符槽位数, fOpts 文本输出标志位
// 返回: []float64 设备空间逐字水平步进切片, []float64 设备空间逐字垂直位移切片, bool 是否启用ETO_PDY模式
func (dc *mfDC) readEMFTextDxDy(rec []byte, offDxU, nCharsU uint64, fOpts uint32) ([]float64, []float64, bool) {
	if offDxU == 0 || nCharsU == 0 {
		return nil, nil, false
	}
	sx, _ := dc.scaleFactors()
	if fOpts&emfEtoPdy != 0 {
		if !mfArrayRangeInBounds(len(rec), offDxU, nCharsU, 8) {
			return nil, nil, false
		}
		p0 := dc.mapPoint(0, 0)
		py := dc.mapPoint(0, 1)
		vy := py.Y - p0.Y
		if math.Abs(vy) <= 1e-9 {
			_, sy := dc.scaleFactors()
			vy = sy
		}
		offDx := int(offDxU)
		nChars := int(nCharsU)
		dxArr := make([]float64, nChars)
		dyArr := make([]float64, nChars)
		for i := 0; i < nChars; i++ {
			base := offDx + i*8
			dxArr[i] = float64(int32(binary.LittleEndian.Uint32(rec[base:base+4]))) * sx
			dyArr[i] = float64(int32(binary.LittleEndian.Uint32(rec[base+4:base+8]))) * vy
		}
		return dxArr, dyArr, true
	}
	if !mfArrayRangeInBounds(len(rec), offDxU, nCharsU, 4) {
		return nil, nil, false
	}
	offDx := int(offDxU)
	nChars := int(nCharsU)
	dxArr := make([]float64, nChars)
	for i := 0; i < nChars; i++ {
		dxArr[i] = float64(int32(binary.LittleEndian.Uint32(rec[offDx+i*4:offDx+i*4+4]))) * sx
	}
	return dxArr, nil, false
}

// advanceTextCP 在启用TA_UPDATECP时按文本对齐与旋转方向推进经典设备上下文的当前笔位置
// 入参: refX 文本参考点逻辑横坐标, refY 文本参考点逻辑纵坐标, advDevX 文本设备水平步进, advDevY 文本设备垂直步进
func (dc *mfDC) advanceTextCP(refX, refY, advDevX, advDevY float64) {
	dxDev, dyDev := advDevX, advDevY
	switch dc.textAlign & 0x0006 {
	case emfTextAlignCenter:
		dxDev, dyDev = 0, 0
	case emfTextAlignRight:
		dxDev, dyDev = -dxDev, -dyDev
	}
	if math.Abs(dc.font.Escapement) > 1e-4 {
		rad := -dc.font.Escapement * math.Pi / 180.0
		cs, sn := math.Cos(rad), math.Sin(rad)
		dxDev, dyDev = dxDev*cs-dyDev*sn, dxDev*sn+dyDev*cs
	}
	p0 := dc.mapPoint(refX, refY)
	px := dc.mapPoint(refX+1, refY)
	py := dc.mapPoint(refX, refY+1)
	ux, uy := px.X-p0.X, px.Y-p0.Y
	vx, vy := py.X-p0.X, py.Y-p0.Y
	det := ux*vy - uy*vx
	if math.Abs(det) > 1e-12 && isFiniteFloat(det) {
		dLogX := (dxDev*vy - dyDev*vx) / det
		dLogY := (ux*dyDev - uy*dxDev) / det
		if isFiniteFloat(dLogX) && isFiniteFloat(dLogY) {
			dc.curX = refX + dLogX
			dc.curY = refY + dLogY
		}
	}
}

// buildGDITextAtPoint 从设备坐标点、字距数组、对齐与旋转角度构造完整SceneText图元
// 入参: fonts 字体目录, pt 参考点设备坐标, scaleY 垂直缩放系数, text 待绘制文本, dxArr 可选逐字间距数组
// 返回: *SceneText 构造的场景文本元素
func (dc *mfDC) buildGDITextAtPoint(fonts *fontCatalog, pt gfxgo.Point, scaleY float64, text string, dxArr []float64) *SceneText {
	st, _, _ := dc.buildGDITextAtPointWithDy(fonts, pt, scaleY, text, dxArr, nil, false)
	return st
}

// buildGDITextAtPointWithDy 从设备坐标点、水平与可选垂直偏移数组、对齐与旋转角度构造完整SceneText图元并返回总步进向量
// 入参: fonts 字体目录, pt 参考点设备坐标, scaleY 垂直缩放系数, text 待绘制文本, dxArr 可选逐字水平间距数组, dyArr 可选逐字垂直位移数组, hasPdy 是否启用ETO_PDY双偏移模式
// 返回: *SceneText 构造的场景文本元素, float64 设备空间总水平步进, float64 设备空间总垂直步进
func (dc *mfDC) buildGDITextAtPointWithDy(fonts *fontCatalog, pt gfxgo.Point, scaleY float64, text string, dxArr, dyArr []float64, hasPdy bool) (*SceneText, float64, float64) {
	if text == "" {
		return nil, 0, 0
	}
	fSize := math.Max(dc.font.Height*scaleY, 1.0)
	st := buildSceneText(fonts, pt.X, pt.Y, fSize, dc.font.Family, dc.font.Bold, dc.font.Italic, dc.textColor, text)
	st.Underline = dc.font.Underline
	st.Strikeout = dc.font.Strikeout
	if dc.bkMode == emfBkOpaque {
		bg := dc.bkColor
		st.Background = &bg
	}
	advX, advY := st.Width, 0.0
	if (len(dxArr) > 0 || len(dyArr) > 0) && len(st.Glyphs) > 0 {
		curX, curY := 0.0, 0.0
		maxW := 0.0
		for i := range st.Glyphs {
			st.Glyphs[i].X = curX
			if len(dyArr) > 0 {
				st.Glyphs[i].YOffset = -curY
			}
			natAdv := st.Glyphs[i].Advance
			if i < len(dxArr) && (dxArr[i] > 0 || hasPdy) {
				st.Glyphs[i].Advance = dxArr[i]
			}
			if right := curX + math.Max(st.Glyphs[i].Advance, natAdv); right > maxW {
				maxW = right
			}
			curX += st.Glyphs[i].Advance
			if i < len(dyArr) {
				curY += dyArr[i]
			}
		}
		if curX > 0 {
			st.Width = curX
		} else if maxW > 0 {
			st.Width = maxW
		}
		advX, advY = curX, curY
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
	return st, advX, advY
}

// buildGDIGlyphIndexTextWithDy 按ETO_GLYPH_INDEX字形编号与可选垂直位移数组构造SceneText图元并返回总步进向量
// 入参: fonts 字体目录, pt 参考点设备坐标, scaleY 垂直缩放系数, gids 字形索引切片, dxArr 可选逐字水平间距数组, dyArr 可选逐字垂直位移数组, hasPdy 是否启用ETO_PDY双偏移模式
// 返回: *SceneText 构造的字形索引场景文本元素, float64 设备空间总水平步进, float64 设备空间总垂直步进
func (dc *mfDC) buildGDIGlyphIndexTextWithDy(fonts *fontCatalog, pt gfxgo.Point, scaleY float64, gids []uint16, dxArr, dyArr []float64, hasPdy bool) (*SceneText, float64, float64) {
	if len(gids) == 0 {
		return nil, 0, 0
	}
	fSize := math.Max(dc.font.Height*scaleY, 1.0)
	asc, desc, _ := fonts.lineMetrics(dc.font.Family, dc.font.Bold, dc.font.Italic, fSize)
	face := fonts.resolveFace(dc.font.Family, dc.font.Bold, dc.font.Italic)
	glyphs := make([]SceneGlyph, 0, len(gids))
	curX, curY := 0.0, 0.0
	maxW := 0.0
	for i, gid := range gids {
		natAdv := fSize * 0.6
		if face != nil {
			natAdv = face.Advance(gid) * fSize / 1000.0
		}
		adv := natAdv
		if i < len(dxArr) && (dxArr[i] > 0 || hasPdy) {
			adv = dxArr[i]
		}
		sg := SceneGlyph{
			GID:        gid,
			X:          curX,
			Advance:    adv,
			FontFamily: dc.font.Family,
			Bold:       dc.font.Bold,
			Italic:     dc.font.Italic,
		}
		if len(dyArr) > 0 {
			sg.YOffset = -curY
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
		if right := curX + math.Max(adv, natAdv); right > maxW {
			maxW = right
		}
		curX += adv
		if i < len(dyArr) {
			curY += dyArr[i]
		}
	}
	w := curX
	if w <= 0 {
		w = maxW
	}
	st := &SceneText{
		X:          pt.X,
		Y:          pt.Y,
		Width:      w,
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
	return st, curX, curY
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
		if reg, ok := emfpParseRegionObjectBudget(data, p.budget); ok {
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
				if len(data) >= 4 && p.budget.allowContinueBytes(0, uint64(len(data)-4)) {
					p.cont = emfpContinueBuf{
						active:  true,
						objID:   objID,
						objType: objType,
						data:    append([]byte(nil), data[4:]...),
					}
				} else {
					p.cont = emfpContinueBuf{}
				}
			} else if len(data) >= 4 && p.budget.allowContinueBytes(uint64(len(p.cont.data)), uint64(len(data)-4)) {
				p.cont.data = append(p.cont.data, data[4:]...)
			} else {
				p.cont = emfpContinueBuf{}
			}
			return
		}
		if p.cont.active && p.cont.objID == objID && p.cont.objType == objType {
			if p.budget.allowContinueBytes(uint64(len(p.cont.data)), uint64(len(data))) {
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
				srcUnit := binary.LittleEndian.Uint32(data[4:8])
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
						srcRect := p.convertSrcRectToPixels(srcUnit, sx, sy, sw, sh)
						p.emitImageRect(imgObj.Image, srcRect, dst, p.totalTransform(), ia)
					}
				}
			}
		}
	case emfpRecDrawImagePoints:
		if len(data) >= 28 {
			imgObj := p.objects[flags&0x3F]
			if imgObj.Kind == emfpObjImage && emfpImageHasPayload(imgObj.Image) {
				attrID := binary.LittleEndian.Uint32(data[0:4])
				srcUnit := binary.LittleEndian.Uint32(data[4:8])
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
						srcRect := p.convertSrcRectToPixels(srcUnit, sx, sy, sw, sh)
						p.emitImageRect(imgObj.Image, srcRect, gfxgo.RectXYWH(0, 0, 1, 1), fullMat, ia)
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

// convertSrcRectToPixels 按EMF+的SrcUnit枚举与解析器DPI将源图像采样矩形换算为像素坐标
// 入参: srcUnit 源矩形长度单位枚举, sx 源左边界, sy 源顶边界, sw 源宽度, sh 源高度
// 返回: gfxgo.Rect 像素空间源采样矩形
func (p *emfpParser) convertSrcRectToPixels(srcUnit uint32, sx, sy, sw, sh float64) gfxgo.Rect {
	ux := emfpUnitScaleFactor(srcUnit, p.dpiX)
	uy := emfpUnitScaleFactor(srcUnit, p.dpiY)
	return gfxgo.RectXYWH(sx*ux, sy*uy, sw*ux, sh*uy)
}

// emitImageRect 将EMF+位图或内嵌Metafile按源裁切、图像属性特效与目标变换输出到场景元素列表
// 入参: img EMF+图像或图元对象, srcRect 源图像采样矩形, dstRect 目标绘制矩形, mat 设备仿射变换矩阵, ia 可选图像属性对象指针
func (p *emfpParser) emitImageRect(img emfpImage, srcRect, dstRect gfxgo.Rect, mat gfxgo.Matrix, ia *emfpImageAttributes) {
	if p.clipEmpty {
		return
	}
	if img.IsMetafile {
		if dstRect.Empty() || dstRect.Width() <= 1e-6 || dstRect.Height() <= 1e-6 || !mfRectFinite(dstRect) || !mfMatrixFinite(mat) {
			return
		}
		dpiX, dpiY := p.dpiX, p.dpiY
		if dpiX <= 0 {
			dpiX = 96.0
		}
		if dpiY <= 0 {
			dpiY = 96.0
		}
		natW, natH := 0.0, 0.0
		if wPt, hPt, ok := metafileNaturalSizePt(img.Data); ok && wPt > 0 && hPt > 0 {
			natW = wPt * dpiX / 72.0
			natH = hPt * dpiY / 72.0
		}
		if natW <= 1e-6 || natH <= 1e-6 || !isFiniteFloat(natW) || !isFiniteFloat(natH) {
			if !srcRect.Empty() && srcRect.Width() > 1e-6 && srcRect.Height() > 1e-6 && mfRectFinite(srcRect) {
				natW, natH = srcRect.Width(), srcRect.Height()
			} else {
				dstB := dstRect.Transform(mat)
				if dstB.Empty() {
					return
				}
				natW, natH = dstB.Width(), dstB.Height()
			}
		}
		sub, ok := parseMetafileToSceneElementsBudget(img.Data, natW, natH, p.fonts, p.nestDepth+1, p.budget)
		if !ok || len(sub) == 0 {
			return
		}
		effSrc := gfxgo.RectXYWH(0, 0, natW, natH)
		needClip := false
		if !srcRect.Empty() && srcRect.Width() > 1e-6 && srcRect.Height() > 1e-6 && mfRectFinite(srcRect) {
			effSrc = srcRect
			needClip = srcRect.Min.X > 1e-4 || srcRect.Min.Y > 1e-4 || srcRect.Max.X < natW-1e-4 || srcRect.Max.Y < natH-1e-4
		}
		srcToDst := gfxgo.Translate(dstRect.Min.X, dstRect.Min.Y).Mul(gfxgo.Scale(dstRect.Width()/effSrc.Width(), dstRect.Height()/effSrc.Height())).Mul(gfxgo.Translate(-effSrc.Min.X, -effSrc.Min.Y))
		fullMat := mat.Mul(srcToDst)
		if !mfMatrixFinite(fullMat) {
			return
		}
		transformed := transformMetafileElements(sub, fullMat)
		if needClip {
			clipPath := rectToPath(dstRect).Transform(mat)
			p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: clipPath, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}})
			p.elems = append(p.elems, transformed...)
			p.elems = append(p.elems, SceneElement{Kind: SceneElementClipPop})
		} else {
			p.elems = append(p.elems, transformed...)
		}
		p.hasContent = true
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
				maxColorLayers := 0
				if p.fonts != nil {
					maxColorLayers = p.fonts.maxColorLayers
				}
				if rawLayers, lok := face.ColorGlyphWithOptions(effGID, 0, maxColorLayers); lok && len(rawLayers) > 0 {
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

// nestDepthExceeded 判断元文件递归嵌套深度是否超限并在触限时发射去重诊断告警
// 入参: depth 当前递归深度
// 返回: bool 是否超出嵌套深度上限
func (b *mfSurfaceBudget) nestDepthExceeded(depth int) bool {
	if b != nil && b.unlimitedDepth {
		return false
	}
	maxD := metafileMaxNestDepth
	if b != nil && b.maxNestDepth > 0 {
		maxD = b.maxNestDepth
	}
	if depth < maxD {
		return false
	}
	if b != nil && b.warn != nil && !b.nestWarned {
		b.nestWarned = true
		b.warn(Diagnostic{Stage: "render", Code: "metafileNestDepthExceeded", Message: fmt.Sprintf("metafile nesting depth %d reached limit %d", depth, maxD)})
	}
	return true
}

// regionDepthExceeded 判断EMF+区域树递归深度是否超限并在触限时发射去重诊断告警
// 入参: depth 当前区域树递归深度
// 返回: bool 是否超出区域递归深度上限
func (b *mfSurfaceBudget) regionDepthExceeded(depth int) bool {
	if b != nil && b.unlimitedDepth {
		return false
	}
	maxD := emfpMaxRegionDepth
	if b != nil && b.maxRegionDepth > 0 {
		maxD = b.maxRegionDepth
	}
	if depth < maxD {
		return false
	}
	if b != nil && b.warn != nil && !b.regionWarned {
		b.regionWarned = true
		b.warn(Diagnostic{Stage: "render", Code: "metafileRegionDepthExceeded", Message: fmt.Sprintf("emf+ region tree depth %d reached limit %d", depth, maxD)})
	}
	return true
}

// ensureImageCache 返回或惰性创建元文件离屏重绘复用的renderImageCache
// 返回: *renderImageCache 复用的图像解码缓存指针
func (b *mfSurfaceBudget) ensureImageCache() *renderImageCache {
	if b == nil {
		return nil
	}
	if b.imgCache == nil {
		b.imgCache = newRenderImageCache()
	}
	return b.imgCache
}

// evalRay 利用极角二分在O(log M)时间内计算射线与边界交点参数与插值颜色（非单调时自动回退全边扫描）
// 入参: dir 射线方向向量
// 返回: float64 射线参数t, gfxgo.Color 交点插值颜色, bool 是否命中有效交点
func (idx *emfpRadialPolyIndex) evalRay(dir gfxgo.Point) (float64, gfxgo.Color, bool) {
	if !idx.monotone {
		return evalRayPolygonIntersection(idx.center, dir, idx.poly, idx.colors)
	}
	rel := math.Atan2(dir.Y, dir.X) - idx.baseAng
	for rel < 0 {
		rel += 2 * math.Pi
	}
	for rel >= 2*math.Pi {
		rel -= 2 * math.Pi
	}
	n := len(idx.edges)
	pos := sort.Search(n, func(i int) bool { return idx.edges[i].angEnd >= rel })
	if pos >= n {
		pos = n - 1
	}
	bestT := math.Inf(1)
	bestCol := gfxgo.Transparent
	found := false
	tryEdge := func(k int) {
		e := &idx.edges[(k+n)%n]
		denom := dir.X*e.ey - dir.Y*e.ex
		if math.Abs(denom) <= 1e-12 {
			return
		}
		t := (e.rx*e.ey - e.ry*e.ex) / denom
		u := (e.rx*dir.Y - e.ry*dir.X) / denom
		if t > 1e-9 && u >= -1e-6 && u <= 1.0+1e-6 && t < bestT {
			bestT = t
			if len(idx.colors) > 0 {
				bestCol = lerpColor(e.colA, e.colB, clamp01(u))
			}
			found = true
		}
	}
	tryEdge(pos)
	if !found || math.Abs(rel-idx.edges[pos].angStart) < 1e-5 {
		tryEdge(pos - 1)
	}
	if !found || math.Abs(rel-idx.edges[pos].angEnd) < 1e-5 {
		tryEdge(pos + 1)
	}
	if found {
		return bestT, bestCol, true
	}
	return evalRayPolygonIntersection(idx.center, dir, idx.poly, idx.colors)
}
