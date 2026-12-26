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
	"context"
	"crypto/sha256"
	"encoding/base64"
	"fmt"
	"math"
	"os"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// CellEmpty 等常量表示电子表格单元格的原始值语义类型枚举
const (
	// CellEmpty 表示空单元格
	CellEmpty CellValueType = iota
	// CellString 表示文本字符串单元格
	CellString
	// CellNumber 表示数值单元格
	CellNumber
	// CellBool 表示布尔值单元格
	CellBool
	// CellError 表示公式或单元格错误值
	CellError
	// CellDate 表示日期时间单元格
	CellDate
)

// SheetShapeStandard 等常量表示工作表锚定绘图对象的结构种类枚举
const (
	// SheetShapeStandard 表示普通矢量形状
	SheetShapeStandard SheetShapeKind = ""
	// SheetShapeGroup 表示组合形状容器
	SheetShapeGroup SheetShapeKind = "group"
	// SheetShapeSmartArt 表示内嵌SmartArt图示对象
	SheetShapeSmartArt SheetShapeKind = "smartArt"
	// SheetShapeConnector 表示连接线形状
	SheetShapeConnector SheetShapeKind = "connector"
	// SheetShapePicture 表示组合形状内嵌的子图片对象
	SheetShapePicture SheetShapeKind = "picture"
)

// XLSX工作表绘图对象类型枚举常量
const (
	xlsxDrawPic xlsxDrawKind = iota
	xlsxDrawShape
	xlsxDrawCxn
	xlsxDrawGroup
	xlsxDrawChart
	xlsxDrawSmartArt
	xlsxDrawSlicer
	xlsxDrawTimeline
)

// XLSX工作表默认纸张尺寸、边距、列宽行高、关系类型与内容类型常量
const (
	xlsxA4WidthPt                 = 595.28
	xlsxA4HeightPt                = 841.89
	xlsxDefaultMarginLRPt         = 50.4
	xlsxDefaultMarginTBPt         = 54.0
	xlsxDefaultMarginHFPt         = 21.6
	xlsxDefaultColWidthPt         = 48.0
	xlsxDefaultRowHeightPt        = 15.0
	xlsxDefaultFontSizePt         = 11.0
	xlsxMaxAutoRowHeightPt        = 409.5
	xlsxCellPadXPt                = 2.5
	xlsxCellPadYPt                = 2.0
	xlsxHeadingRowWidthPt         = 26.0
	xlsxHeadingColHeightPt        = 15.0
	xlsxRelWorksheet              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
	xlsxRelChartsheet             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet"
	xlsxRelStyles                 = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
	xlsxRelSharedStrings          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
	xlsxRelDrawing                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
	xlsxRelThreadedComments       = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
	xlsxRelPersons                = "http://schemas.microsoft.com/office/2017/10/relationships/person"
	xlsxRelMetadata               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
	xlsxRelRichValue              = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue"
	xlsxRelRichValueStruct        = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure"
	xlsxRelRichValueRel           = "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel"
	xlsxRelRichValueWebImage      = "http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage"
	xlsxRelFeaturePropertyBag     = "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag"
	xlsxRelPivotTable             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"
	xlsxRelPivotCacheDef          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"
	xlsxRelPivotCacheRecords      = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords"
	xlsxRelExternalLink           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
	xlsxRelExternalLinkPath       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
	xlsxRelWPSCellImages          = "http://www.wps.cn/officeDocument/2017/etCustomData"
	xlsxRelSlicer                 = "http://schemas.microsoft.com/office/2007/relationships/slicer"
	xlsxRelSlicerCache            = "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
	xlsxRelTimeline               = "http://schemas.microsoft.com/office/2011/relationships/timeline"
	xlsxRelTimelineCache          = "http://schemas.microsoft.com/office/2011/relationships/timelineCache"
	xlsxRelConnections            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections"
	xlsxRelQueryTable             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable"
	xlsxRelCtrlProp               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp"
	xlsxRelCustomProperty         = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty"
	xlsxRelOLEObject              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
	xlsxRelControl                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/control"
	xlsxRelCalcChain              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"
	xlsxCTWorksheet               = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
	xlsxCTChartsheet              = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
	xlsxCTStyles                  = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
	xlsxCTSharedStrings           = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
	xlsxCTDrawing                 = "application/vnd.openxmlformats-officedocument.drawing+xml"
	xlsxCTTable                   = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
	xlsxCTComments                = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
	xlsxCTThreadedComments        = "application/vnd.ms-excel.threadedcomments+xml"
	xlsxCTPersons                 = "application/vnd.ms-excel.person+xml"
	xlsxCTMetadata                = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
	xlsxCTRichValue               = "application/vnd.ms-excel.rdrichvalue+xml"
	xlsxCTRichValueStruct         = "application/vnd.ms-excel.rdrichvaluestructure+xml"
	xlsxCTRichValueRel            = "application/vnd.ms-excel.richvaluerel+xml"
	xlsxCTFeaturePropertyBag      = "application/vnd.ms-excel.featurepropertybag+xml"
	xlsxCTTheme                   = "application/vnd.openxmlformats-officedocument.theme+xml"
	xlsxCTPivotTable              = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
	xlsxCTPivotCacheDef           = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
	xlsxCTPivotCacheRecords       = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
	xlsxCTExternalLink            = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
	xlsxCTWPSCellImages           = "application/vnd.wps-officedocument.cellimage+xml"
	xlsxCTSlicer                  = "application/vnd.ms-excel.slicer+xml"
	xlsxCTSlicerCache             = "application/vnd.ms-excel.slicerCache+xml"
	xlsxCTTimeline                = "application/vnd.ms-excel.timeline+xml"
	xlsxCTTimelineCache           = "application/vnd.ms-excel.timelineCache+xml"
	xlsxCTCtrlProp                = "application/vnd.ms-excel.controlproperties+xml"
	xlsxCTConnections             = "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"
	xlsxCTQueryTable              = "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"
	xlsxCTCalcChain               = "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
	xlsxCTActiveX                 = "application/vnd.ms-office.activeX+xml"
	xlsxCTActiveXBin              = "application/vnd.ms-office.activeX"
	xlsxCTOLEObject               = "application/vnd.openxmlformats-officedocument.oleObject"
	xlsxNSX14                     = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
	xlsxNSX15                     = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
	xlsxNSXM                      = "http://schemas.microsoft.com/office/excel/2006/main"
	xlsxNSXDA                     = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"
	xlsxNSThreaded                = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
	xlsxNSRichData                = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
	xlsxNSRichData2               = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"
	xlsxNSFeatureBag              = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"
	xlsxNSXFCtrl                  = "http://schemas.microsoft.com/office/spreadsheetml/2022/xfcontrols"
	xlsxNSSVGBlip                 = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
	xlsxNSWPSCellImg              = "http://www.wps.cn/officeDocument/2017/etCustomData"
	xlsxNSSlicerDraw              = "http://schemas.microsoft.com/office/drawing/2010/slicer"
	xlsxNSTimelineDraw            = "http://schemas.microsoft.com/office/drawing/2012/timeline"
	xlsxExtURISparklines          = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
	xlsxExtURIDataValidations     = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
	xlsxExtURIDynamicArray        = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"
	xlsxExtURISVGBlip             = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
	xlsxExtURIXFControls          = "{C7286773-470A-42A8-94C5-96B5CB345126}"
	xlsxExtURISlicerList          = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"
	xlsxExtURISlicerCacheList     = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"
	xlsxExtURITableSlicer         = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}"
	xlsxExtURITimelineList        = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}"
	xlsxExtURITimelineCaches      = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"
	xlsxMaxIterateCount           = 32767
	xlsxMaxSafeAnchorRow          = 2000000
	xlsxMaxSafeAnchorCol          = 100000
	xlsxMaxCFCells                = 2000000
	xlsxMaxRangeHyperlinkExpand   = 256
	xlsxColRangeCompressThreshold = 64
)

// XLSX标准64色索引调色板、主题色槽位、内置数字格式码、完整标准纸张尺寸表与图案映射表
var (
	xlsxIndexedColors = [64][3]uint8{
		{0x00, 0x00, 0x00}, {0xFF, 0xFF, 0xFF}, {0xFF, 0x00, 0x00}, {0x00, 0xFF, 0x00},
		{0x00, 0x00, 0xFF}, {0xFF, 0xFF, 0x00}, {0xFF, 0x00, 0xFF}, {0x00, 0xFF, 0xFF},
		{0x00, 0x00, 0x00}, {0xFF, 0xFF, 0xFF}, {0xFF, 0x00, 0x00}, {0x00, 0xFF, 0x00},
		{0x00, 0x00, 0xFF}, {0xFF, 0xFF, 0x00}, {0xFF, 0x00, 0xFF}, {0x00, 0xFF, 0xFF},
		{0x80, 0x00, 0x00}, {0x00, 0x80, 0x00}, {0x00, 0x00, 0x80}, {0x80, 0x80, 0x00},
		{0x80, 0x00, 0x80}, {0x00, 0x80, 0x80}, {0xC0, 0xC0, 0xC0}, {0x80, 0x80, 0x80},
		{0x99, 0x99, 0xFF}, {0x99, 0x33, 0x66}, {0xFF, 0xFF, 0xCC}, {0xCC, 0xFF, 0xFF},
		{0x66, 0x00, 0x66}, {0xFF, 0x80, 0x80}, {0x00, 0x66, 0xCC}, {0xCC, 0xCC, 0xFF},
		{0x00, 0x00, 0x80}, {0xFF, 0x00, 0xFF}, {0xFF, 0xFF, 0x00}, {0x00, 0xFF, 0xFF},
		{0x80, 0x00, 0x80}, {0x80, 0x00, 0x00}, {0x00, 0x80, 0x80}, {0x00, 0x00, 0xFF},
		{0x00, 0xCC, 0xFF}, {0xCC, 0xFF, 0xFF}, {0xCC, 0xFF, 0xCC}, {0xFF, 0xFF, 0x99},
		{0x99, 0xCC, 0xFF}, {0xFF, 0x99, 0xCC}, {0xCC, 0x99, 0xFF}, {0xFF, 0xCC, 0x99},
		{0x33, 0x66, 0xFF}, {0x33, 0xCC, 0xCC}, {0x99, 0xCC, 0x00}, {0xFF, 0xCC, 0x00},
		{0xFF, 0x99, 0x00}, {0xFF, 0x66, 0x00}, {0x66, 0x66, 0x99}, {0x96, 0x96, 0x96},
		{0x00, 0x33, 0x66}, {0x33, 0x99, 0x66}, {0x00, 0x33, 0x00}, {0x33, 0x33, 0x00},
		{0x99, 0x33, 0x00}, {0x99, 0x33, 0x66}, {0x33, 0x33, 0x99}, {0x33, 0x33, 0x33},
	}
	xlsxThemeSlots = [12]string{
		"lt1", "dk1", "lt2", "dk2",
		"accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
		"hlink", "folHlink",
	}
	xlsxBuiltinNumFmts = map[int]string{
		0:  "General",
		1:  "0",
		2:  "0.00",
		3:  "#,##0",
		4:  "#,##0.00",
		5:  "$#,##0;($#,##0)",
		6:  "$#,##0;[Red]($#,##0)",
		7:  "$#,##0.00;($#,##0.00)",
		8:  "$#,##0.00;[Red]($#,##0.00)",
		9:  "0%",
		10: "0.00%",
		11: "0.00E+00",
		12: "# ?/?",
		13: "# ??/??",
		14: "yyyy-mm-dd",
		15: "d-mmm-yy",
		16: "d-mmm",
		17: "mmm-yy",
		18: "h:mm AM/PM",
		19: "h:mm:ss AM/PM",
		20: "h:mm",
		21: "h:mm:ss",
		22: "yyyy-mm-dd h:mm",
		27: `yyyy"年"m"月"`,
		28: `m"月"d"日"`,
		29: `m"月"d"日"`,
		30: "m-d-yy",
		31: `yyyy"年"m"月"d"日"`,
		32: `h"时"mm"分"`,
		33: `h"时"mm"分"ss"秒"`,
		34: `AM/PM h"时"mm"分"`,
		35: `AM/PM h"时"mm"分"ss"秒"`,
		36: `yyyy"年"m"月"`,
		37: "#,##0 ;(#,##0)",
		38: "#,##0 ;[Red](#,##0)",
		39: "#,##0.00;(#,##0.00)",
		40: "#,##0.00;[Red](#,##0.00)",
		41: "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
		42: "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
		43: "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
		44: "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
		45: "mm:ss",
		46: "[h]:mm:ss",
		47: "mm:ss.0",
		48: "##0.0E+0",
		49: "@",
		50: `yyyy"年"m"月"`,
		51: `m"月"d"日"`,
		52: `yyyy"年"m"月"`,
		53: `m"月"d"日"`,
		54: `m"月"d"日"`,
		55: `AM/PM h"时"mm"分"`,
		56: `AM/PM h"时"mm"分"ss"秒"`,
		57: `yyyy"年"m"月"`,
		58: `m"月"d"日"`,
	}
	xlsxPaperSizes = map[int][2]float64{
		1:   {612.0, 792.0},
		2:   {612.0, 792.0},
		3:   {792.0, 1224.0},
		4:   {1224.0, 792.0},
		5:   {612.0, 1008.0},
		6:   {396.0, 612.0},
		7:   {522.0, 756.0},
		8:   {841.89, 1190.55},
		9:   {595.28, 841.89},
		10:  {595.28, 841.89},
		11:  {419.53, 595.28},
		12:  {728.50, 1031.81},
		13:  {515.91, 728.50},
		14:  {612.0, 936.0},
		15:  {609.45, 779.53},
		16:  {720.0, 1008.0},
		17:  {792.0, 1224.0},
		18:  {612.0, 792.0},
		19:  {279.0, 639.0},
		20:  {297.0, 684.0},
		21:  {324.0, 747.0},
		22:  {342.0, 792.0},
		23:  {360.0, 828.0},
		24:  {1224.0, 1584.0},
		25:  {1584.0, 2448.0},
		26:  {2448.0, 3168.0},
		27:  {311.81, 623.62},
		28:  {459.21, 649.13},
		29:  {918.43, 1298.27},
		30:  {649.13, 918.43},
		31:  {323.15, 459.21},
		32:  {323.15, 649.13},
		33:  {708.66, 1000.63},
		34:  {498.90, 708.66},
		35:  {498.90, 354.33},
		36:  {311.81, 651.97},
		37:  {279.0, 540.0},
		38:  {261.0, 468.0},
		39:  {1071.0, 792.0},
		40:  {612.0, 864.0},
		41:  {612.0, 936.0},
		42:  {708.66, 1000.63},
		43:  {283.46, 419.53},
		44:  {648.0, 792.0},
		45:  {720.0, 792.0},
		46:  {1080.0, 792.0},
		47:  {623.62, 623.62},
		50:  {667.80, 864.0},
		51:  {667.80, 1080.0},
		52:  {841.89, 1296.0},
		53:  {667.80, 914.40},
		54:  {612.0, 792.0},
		55:  {595.28, 841.89},
		56:  {667.80, 864.0},
		57:  {643.46, 912.76},
		58:  {864.57, 1380.47},
		59:  {612.0, 914.40},
		60:  {595.28, 949.61},
		61:  {419.53, 595.28},
		62:  {515.91, 728.50},
		63:  {912.76, 1261.42},
		64:  {493.23, 666.14},
		65:  {623.62, 878.74},
		66:  {1190.55, 1683.78},
		67:  {841.89, 1190.55},
		68:  {912.76, 1261.42},
		69:  {566.93, 419.53},
		70:  {297.64, 419.53},
		71:  {680.31, 941.10},
		72:  {340.16, 666.14},
		73:  {340.16, 666.14},
		74:  {255.12, 581.10},
		75:  {792.0, 612.0},
		76:  {1190.55, 841.89},
		77:  {841.89, 595.28},
		78:  {595.28, 419.53},
		79:  {1031.81, 728.50},
		80:  {728.50, 515.91},
		81:  {419.53, 283.46},
		82:  {419.53, 566.93},
		83:  {419.53, 297.64},
		84:  {941.10, 680.31},
		85:  {666.14, 340.16},
		86:  {666.14, 340.16},
		87:  {581.10, 255.12},
		88:  {362.83, 515.91},
		89:  {515.91, 362.83},
		90:  {864.0, 792.0},
		91:  {297.64, 666.14},
		92:  {666.14, 297.64},
		93:  {413.86, 609.45},
		94:  {274.96, 428.03},
		95:  {274.96, 428.03},
		96:  {289.13, 467.72},
		97:  {289.13, 498.90},
		98:  {354.33, 498.90},
		99:  {311.81, 589.61},
		100: {311.81, 623.62},
		101: {340.16, 651.97},
		102: {453.54, 649.13},
		103: {340.16, 875.91},
		104: {649.13, 918.43},
		105: {918.43, 1298.27},
		106: {609.45, 413.86},
		107: {428.03, 274.96},
		108: {428.03, 274.96},
		109: {467.72, 289.13},
		110: {498.90, 289.13},
		111: {498.90, 354.33},
		112: {589.61, 311.81},
		113: {623.62, 311.81},
		114: {651.97, 340.16},
		115: {649.13, 453.54},
		116: {875.91, 340.16},
		117: {918.43, 649.13},
		118: {1298.27, 918.43},
		119: {311.81, 651.97},
		120: {651.97, 311.81},
		121: {283.46, 425.20},
		122: {360.0, 504.0},
		123: {576.0, 720.0},
		124: {648.0, 864.0},
		125: {864.0, 1296.0},
		126: {1296.0, 1728.0},
		127: {1728.0, 2592.0},
		128: {2592.0, 3456.0},
	}
	xlsxPatternToDML = map[string]string{
		"darkgray":        "pct75",
		"mediumgray":      "pct50",
		"lightgray":       "pct25",
		"gray125":         "pct10",
		"gray0625":        "pct5",
		"darkhorizontal":  "dkHorz",
		"darkvertical":    "dkVert",
		"darkdown":        "dkDnDiag",
		"darkup":          "dkUpDiag",
		"darkgrid":        "smGrid",
		"darktrellis":     "trellis",
		"lighthorizontal": "ltHorz",
		"lightvertical":   "ltVert",
		"lightdown":       "ltDnDiag",
		"lightup":         "ltUpDiag",
		"lightgrid":       "lgGrid",
		"lighttrellis":    "diagCross",
	}
	xlsxNamedColors = map[string]gfxgo.Color{
		"black":   rgb8Color(0x00, 0x00, 0x00),
		"white":   rgb8Color(0xFF, 0xFF, 0xFF),
		"red":     rgb8Color(0xFF, 0x00, 0x00),
		"green":   rgb8Color(0x00, 0x80, 0x00),
		"blue":    rgb8Color(0x00, 0x00, 0xFF),
		"yellow":  rgb8Color(0xFF, 0xFF, 0x00),
		"magenta": rgb8Color(0xFF, 0x00, 0xFF),
		"cyan":    rgb8Color(0x00, 0xFF, 0xFF),
	}
	xlsxMonthShortNames                           = [12]string{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"}
	xlsxMonthLongNames                            = [12]string{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"}
	xlsxMonthCNNames                              = [12]string{"一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"}
	xlsxMonthJANames                              = [12]string{"1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月"}
	xlsxMonthKONames                              = [12]string{"1월", "2월", "3월", "4월", "5월", "6월", "7월", "8월", "9월", "10월", "11월", "12월"}
	xlsxMonthDEShort                              = [12]string{"Jan", "Feb", "Mrz", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"}
	xlsxMonthDELong                               = [12]string{"Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"}
	xlsxMonthFRShort                              = [12]string{"janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."}
	xlsxMonthFRLong                               = [12]string{"janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"}
	xlsxMonthESShort                              = [12]string{"ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"}
	xlsxMonthESLong                               = [12]string{"enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"}
	xlsxMonthRUShort                              = [12]string{"янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"}
	xlsxMonthRULong                               = [12]string{"январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"}
	xlsxMonthARShort                              = [12]string{"يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"}
	xlsxMonthARLong                               = [12]string{"يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"}
	xlsxMonthTHShort                              = [12]string{"ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."}
	xlsxMonthTHLong                               = [12]string{"มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"}
	xlsxMonthITShort                              = [12]string{"gen", "feb", "mar", "apr", "mag", "giu", "lug", "ago", "set", "ott", "nov", "dic"}
	xlsxMonthITLong                               = [12]string{"gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio", "agosto", "settembre", "ottobre", "novembre", "dicembre"}
	xlsxMonthPTShort                              = [12]string{"jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"}
	xlsxMonthPTLong                               = [12]string{"janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"}
	xlsxHijriMonthEN                              = [12]string{"Muharram", "Safar", "Rabi' I", "Rabi' II", "Jumada I", "Jumada II", "Rajab", "Sha'ban", "Ramadan", "Shawwal", "Dhu al-Qi'dah", "Dhu al-Hijjah"}
	xlsxHijriMonthAR                              = [12]string{"محرم", "صفر", "ربيع الأول", "ربيع الآخر", "جمادى الأولى", "جمادى الآخرة", "رجب", "شعبان", "رمضان", "شوال", "ذو القعدة", "ذو الحجة"}
	xlsxWeekdayShort                              = [7]string{"Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"}
	xlsxWeekdayLong                               = [7]string{"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"}
	xlsxWeekdayCNShort                            = [7]string{"周日", "周一", "周二", "周三", "周四", "周五", "周六"}
	xlsxWeekdayCNLong                             = [7]string{"星期日", "星期一", "星期二", "星期三", "星期四", "星期五", "星期六"}
	xlsxWeekdayTWShort                            = [7]string{"週日", "週一", "週二", "週三", "週四", "週五", "週六"}
	xlsxWeekdayJAShort                            = [7]string{"日", "月", "火", "水", "木", "金", "土"}
	xlsxWeekdayJALong                             = [7]string{"日曜日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日"}
	xlsxWeekdayKOShort                            = [7]string{"일", "월", "화", "수", "목", "금", "토"}
	xlsxWeekdayKOLong                             = [7]string{"일요일", "월요일", "화요일", "수요일", "목요일", "금요일", "토요일"}
	xlsxWeekdayDEShort                            = [7]string{"So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"}
	xlsxWeekdayDELong                             = [7]string{"Sonntag", "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag"}
	xlsxWeekdayFRShort                            = [7]string{"dim.", "lun.", "mar.", "mer.", "jeu.", "ven.", "sam."}
	xlsxWeekdayFRLong                             = [7]string{"dimanche", "lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi"}
	xlsxWeekdayESShort                            = [7]string{"dom", "lun", "mar", "mié", "jue", "vie", "sáb"}
	xlsxWeekdayESLong                             = [7]string{"domingo", "lunes", "martes", "miércoles", "jueves", "viernes", "sábado"}
	xlsxWeekdayRUShort                            = [7]string{"вс", "пн", "вт", "ср", "чт", "пт", "сб"}
	xlsxWeekdayRULong                             = [7]string{"воскресенье", "понедельник", "вторник", "среда", "четверг", "пятница", "суббота"}
	xlsxWeekdayARShort                            = [7]string{"أحد", "اثنين", "ثلاثاء", "أربعاء", "خميس", "جمعة", "سبت"}
	xlsxWeekdayARLong                             = [7]string{"الأحد", "الإثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت"}
	xlsxWeekdayTHShort                            = [7]string{"อา.", "จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส."}
	xlsxWeekdayTHLong                             = [7]string{"วันอาทิตย์", "วันจันทร์", "วันอังคาร", "วันพุธ", "วันพฤหัสบดี", "วันศุกร์", "วันเสาร์"}
	xlsxWeekdayITShort                            = [7]string{"dom", "lun", "mar", "mer", "gio", "ven", "sab"}
	xlsxWeekdayITLong                             = [7]string{"domenica", "lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato"}
	xlsxWeekdayPTShort                            = [7]string{"dom", "seg", "ter", "qua", "qui", "sex", "sáb"}
	xlsxWeekdayPTLong                             = [7]string{"domingo", "segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado"}
	xlsxDBNum1Digits                              = [10]rune{'〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'}
	xlsxDBNum2Digits                              = [10]rune{'零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'}
	xlsxDBNum2TWDigits                            = [10]rune{'零', '壹', '貳', '參', '肆', '伍', '陸', '柒', '捌', '玖'}
	xlsxDBNum2JADigits                            = [10]rune{'零', '壱', '弐', '参', '四', '五', '六', '七', '八', '九'}
	xlsxDBNum3Digits                              = [10]rune{'０', '１', '２', '３', '４', '５', '６', '７', '８', '９'}
	xlsxDBNum4Digits                              = [10]rune{'영', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'}
	xlsxGridLineColor                             = rgb8Color(0xD4, 0xD4, 0xD4)
	xlsxHeadingBgColor                            = rgb8Color(0xF2, 0xF2, 0xF2)
	xlsxHeadingBorderClr                          = rgb8Color(0xBF, 0xBF, 0xBF)
	xlsxCommentMarkerClr                          = rgb8Color(0xE0, 0x00, 0x00)
	xlsxCommentNoteBg                             = rgb8Color(0xFF, 0xFF, 0xE1)
	xlsxCommentNoteBorder                         = rgb8Color(0x66, 0x66, 0x66)
	_                     pagesInfoProvider       = (*xlsxProvider)(nil)
	_                     sheetPageRangesProvider = (*xlsxProvider)(nil)
)

// CellValueType 表示电子表格单元格的原始值语义类型
type CellValueType uint8

// xlsxDrawKind 表示工作表DrawingML锚定绘图对象种类
type xlsxDrawKind uint8

// SheetShapeKind 表示工作表DrawingML形状对象的结构种类
type SheetShapeKind string

// SheetShapeConnection 描述连接线形状起止端绑定的目标形状ID与连接点索引
type SheetShapeConnection struct {
	ShapeID   int
	SiteIndex int
}

// CellBorder 描述单元格单侧或对角线边框的线型、颜色与可选主题色引用
type CellBorder struct {
	Style      string
	Color      *gfxgo.Color
	ThemeColor *CellThemeColor
}

// CellRichRun 描述富文本单元格内单个带独立字符样式与可选主题色的文本片段
type CellRichRun struct {
	Text           string
	FontFamily     string
	FontScheme     string
	FontSize       float64
	Bold           bool
	Italic         bool
	Underline      bool
	UnderlineStyle string
	Strikeout      bool
	VertAlign      string
	Color          *gfxgo.Color
	ThemeColor     *CellThemeColor
	hasRPr         bool
	inheritBase    bool
}

// CellRichValue 描述Excel结构化富数据类型实体（支持嵌套字段、数组、类型标签及错误富值元数据）
type CellRichValue struct {
	TypeName     string
	DisplayText  string
	Fields       map[string]any
	Array        []any
	IsError      bool
	ErrorCode    string
	ErrorMessage string
	ErrorSubType string
}

// CellGradientStop 描述单元格渐变填充的单个色标位置与颜色
type CellGradientStop struct {
	Position float64
	Color    gfxgo.Color
}

// CellGradientFill 描述SpreadsheetML线性或路径渐变填充定义
type CellGradientFill struct {
	Type   string
	Degree float64
	Left   float64
	Right  float64
	Top    float64
	Bottom float64
	Stops  []CellGradientStop
}

// CellThemeColor 描述单元格样式颜色所绑定的主题槽位索引与色调偏移量
type CellThemeColor struct {
	Theme int
	Tint  float64
}

// CellStyle 描述电子表格单元格的字体、填充、对齐、旋转、缩进、数字格式与完整边框
type CellStyle struct {
	FontFamily      string
	FontScheme      string
	FontSize        float64
	Bold            bool
	Italic          bool
	Underline       bool
	UnderlineStyle  string
	Strikeout       bool
	VertAlign       string
	FontColor       *gfxgo.Color
	FontThemeColor  *CellThemeColor
	FillColor       *gfxgo.Color
	FillThemeColor  *CellThemeColor
	FillBgColor     *gfxgo.Color
	FillPattern     string
	GradientFill    *CellGradientFill
	HAlign          string
	VAlign          string
	WrapText        bool
	TextRotation    int
	Indent          int
	ShrinkToFit     bool
	JustifyLastLine bool
	ReadingOrder    int
	NumFmt          string
	NumFmtID        int
	Borders         [4]*CellBorder
	Diagonal        *CellBorder
	DiagonalUp      bool
	DiagonalDown    bool
	Locked          *bool
	Hidden          *bool
	StyleName       string
	OpenType        *OpenTypeFeatures
	Lang            string
	hasExplicitFnt  bool
	fontColorAuto   bool
}

// CellImage 描述Office 365(xl/richData或=IMAGE函数)或WPS(xl/cellimages.xml+DISPIMG)单元格内嵌图片媒体数据与元数据
type CellImage struct {
	Data       []byte
	Format     string
	Alt        string
	PartPath   string
	Source     string
	Sizing     int
	Height     float64
	Width      float64
	CalcOrigin int
	WPSMode    bool
	ID         string
}

// Cell 描述电子表格单个单元格的类型、原始值、格式化文本、富文本、公式、溢出、内嵌图片、复选框、超链接与样式
type Cell struct {
	Type                 CellValueType
	Raw                  string
	Text                 string
	Phonetic             string
	RichText             []CellRichRun
	Formula              string
	FormulaType          string
	FormulaRef           string
	FormulaSharedIdx     int
	DataTable2D          bool
	DataTableRow         bool
	DataTableR1          string
	DataTableR2          string
	DataTableDel1        bool
	DataTableDel2        bool
	DynamicArray         bool
	SpillRef             string
	IsSpill              bool
	Image                *CellImage
	IsCheckbox           bool
	LinkURI              string
	LinkLocation         string
	LinkTooltip          string
	Style                *CellStyle
	NumColor             *gfxgo.Color
	RichFields           map[string]string
	RichValue            *CellRichValue
	origVM               int
	origCM               int
	hasCachedValue       bool
	sharedShiftedFormula string
	formulaLink          bool
	origRichImgHash      [32]byte
	origRichImgAlt       string
	hasOrigRichImg       bool
	origRichFields       map[string]string
	origRichValue        *CellRichValue
	daHasProps           bool
	daDynamic            bool
	daCollapsed          bool
	isPython             bool
	origDateISO          bool
}

// CellRange 描述零基行列坐标的单元格矩形范围及可选宿主工作表引用（支持一等Range链式定位与操作）
type CellRange struct {
	StartRow int
	StartCol int
	EndRow   int
	EndCol   int
	sheet    *Sheet
}

// CellTextMatch 表示工作表单元格文本搜索命中的位置与内容，SheetIndex、Row与Col均为0基索引
type CellTextMatch struct {
	SheetIndex int    `json:"sheetIndex"`
	SheetName  string `json:"sheetName"`
	Row        int    `json:"row"`
	Col        int    `json:"col"`
	Ref        string `json:"ref"`
	Text       string `json:"text"`
}

// DefinedName 描述工作簿或工作表级命名常量与命名区域
type DefinedName struct {
	Name            string
	Formula         string
	Comment         string
	Function        bool
	FunctionGroupID int
	LocalSheetID    int
	HasLocalID      bool
	Hidden          bool
}

// SheetHeaderFooter 描述工作表奇偶页与首页的页眉页脚格式文本配置
// ScaleWithDoc与AlignWithMargins为nil表示遵循Office默认true行为
type SheetHeaderFooter struct {
	DifferentOddEven bool
	DifferentFirst   bool
	ScaleWithDoc     *bool
	AlignWithMargins *bool
	OddHeader        string
	OddFooter        string
	EvenHeader       string
	EvenFooter       string
	FirstHeader      string
	FirstFooter      string
}

// SheetHeaderFooterImage 描述页眉页脚VML中通过&G引用的Logo或水印图片资源
type SheetHeaderFooterImage struct {
	ID         string
	Data       []byte
	Format     string
	Width      float64
	Height     float64
	Crop       gfxgo.Rect
	Grayscale  bool
	Gain       float64
	HasGain    bool
	BlackLevel float64
	HasBlack   bool
}

// SheetView 描述工作表视图缩放、行列标头显示、零值/公式显示、大纲符号、活动选区、从右到左布局与分页预览模式
type SheetView struct {
	ZoomScale          int
	ShowRowColHeaders  *bool
	ShowZeros          *bool
	ShowFormulas       bool
	ShowOutlineSymbols *bool
	ActiveCell         string
	Selection          string
	RTL                bool
	ViewMode           string
}

// SheetRenderOptions 配置单页或工作簿电子表格场景渲染的覆盖选项（含冻结/拆分窗格参考线、网格线、视图大纲符号栏、自动筛选求值与下拉箭头、连续页码、区域化日期时间、确定性时钟与文件名）
type SheetRenderOptions struct {
	ShowPaneLines         *bool
	ShowGridLines         *bool
	ShowOutlineSymbols    *bool
	ShowAutoFilterArrows  *bool
	EvaluateAutoFilter    *bool
	ContinuousPageNumbers bool
	Clock                 func() time.Time
	FileName              string
	Locale                string
	DateFormat            string
	TimeFormat            string
}

// WorkbookCalcProperties 描述工作簿<calcPr>公式计算模式、打开全量重算、迭代收敛与引用样式配置
type WorkbookCalcProperties struct {
	CalcMode       string
	FullCalcOnLoad bool
	Iterate        bool
	IterateCount   int
	IterateDelta   float64
	RefMode        string
	CalcID         int
}

// WorkbookView 描述工作簿<workbookView>活动标签、窗口几何、滚动条与标签栏显示开关
type WorkbookView struct {
	ActiveTab            int
	FirstSheet           int
	XWindow              int
	YWindow              int
	WindowWidth          int
	WindowHeight         int
	ShowHorizontalScroll *bool
	ShowVerticalScroll   *bool
	ShowSheetTabs        *bool
	TabRatio             int
	Visibility           string
}

// WorkbookConnection 描述工作簿xl/connections.xml外部数据连接只读元数据模型
type WorkbookConnection struct {
	ID               int
	Name             string
	Description      string
	Type             int
	ConnectionString string
	Command          string
	CommandType      int
	Background       bool
	RefreshOnLoad    bool
	SaveData         bool
	origRawXML       []byte
	origChild        string
	origSnap         *xlsxConnectionOrigSnap
}

// SheetQueryTable 描述工作表xl/queryTables/*.xml外部查询表只读元数据模型
type SheetQueryTable struct {
	Name                    string
	ConnectionID            int
	AutoFormatID            int
	ApplyNumberFormats      bool
	ApplyBorderFormats      bool
	ApplyFontFormats        bool
	ApplyPatternFormats     bool
	ApplyAlignmentFormats   bool
	ApplyWidthHeightFormats bool
	Headers                 bool
}

// WorkbookNamedStyle 描述styles.xml中<cellStyles>命名样式条目与对应基样式定义
type WorkbookNamedStyle struct {
	Name         string
	BuiltinID    int
	HasBuiltinID bool
	OutlineLevel int
	Hidden       bool
	Style        *CellStyle
}

// WorkbookTableStyle 描述styles.xml中自定义<tableStyle>名称、适用范围、各区域差分样式映射与条纹跨度
type WorkbookTableStyle struct {
	Name         string
	Pivot        bool
	Table        bool
	Elements     map[string]ConditionalFormatStyle
	ElementSizes map[string]int
}

// DataValidation 描述工作表单元格数据验证规则、下拉列表、输入提示与错误警告配置
// HideDropDown遵循零值默认语义：false表示显示下拉箭头，true表示隐藏下拉箭头
type DataValidation struct {
	SqRef            string
	Ranges           []CellRange
	Type             string
	Operator         string
	Formula1         string
	Formula2         string
	AllowBlank       bool
	HideDropDown     bool
	ShowInputMessage bool
	PromptTitle      string
	Prompt           string
	ShowErrorMessage bool
	ErrorStyle       string
	ErrorTitle       string
	Error            string
}

// WorkbookProtection 描述工作簿结构与窗口保护配置及口令哈希
type WorkbookProtection struct {
	LockStructure bool
	LockWindows   bool
	Password      []byte
	Hash          ProtectionHash
}

// WorkbookFileSharing 描述工作簿只读推荐与修改保护口令配置
type WorkbookFileSharing struct {
	ReadOnlyRecommended bool
	UserName            string
	Password            []byte
	Hash                ProtectionHash
}

// SheetProtection 描述工作表保护开关、各项编辑权限控制及口令哈希
// Sheet/Objects/Scenarios为true表示启用保护或锁定，SelectLockedCells/SelectUnlockedCells为nil表示遵循Office默认允许选中，显式设为false表示禁止选中，其余权限字段true表示允许对应操作
type SheetProtection struct {
	Sheet               bool
	Objects             bool
	Scenarios           bool
	FormatCells         bool
	FormatColumns       bool
	FormatRows          bool
	InsertColumns       bool
	InsertRows          bool
	InsertHyperlinks    bool
	DeleteColumns       bool
	DeleteRows          bool
	SelectLockedCells   *bool
	Sort                bool
	AutoFilter          bool
	PivotTables         bool
	SelectUnlockedCells *bool
	Password            []byte
	Hash                ProtectionHash
}

// SheetChart 描述工作表中锚定的原生DrawingML图表定位与公开Chart模型
type SheetChart struct {
	Name        string
	FromCol     int
	FromRow     int
	FromColOff  float64
	FromRowOff  float64
	ToCol       int
	ToRow       int
	ToColOff    float64
	ToRowOff    float64
	Width       float64
	Height      float64
	OneCell     bool
	Absolute    bool
	AbsX        float64
	AbsY        float64
	EditAs      string
	Hidden      bool
	PrintObject *bool
	Chart       *Chart
}

// Sparkline 描述单个工作表迷你图的数据源公式与宿主单元格引用
type Sparkline struct {
	Formula  string
	Location string
}

// SparklineGroup 描述一组同类型同样式的工作表迷你图（折线、柱形或盈亏）配置
type SparklineGroup struct {
	Type            string
	LineWeight      float64
	DisplayEmptyAs  string
	Markers         bool
	High            bool
	Low             bool
	First           bool
	Last            bool
	Negative        bool
	DisplayXAxis    bool
	RTL             bool
	DateAxis        bool
	DateAxisFormula string
	DisplayHidden   bool
	MinAxisType     string
	MaxAxisType     string
	ManualMin       *float64
	ManualMax       *float64
	SeriesColor     *gfxgo.Color
	NegativeColor   *gfxgo.Color
	AxisColor       *gfxgo.Color
	MarkersColor    *gfxgo.Color
	FirstColor      *gfxgo.Color
	LastColor       *gfxgo.Color
	HighColor       *gfxgo.Color
	LowColor        *gfxgo.Color
	Sparklines      []Sparkline
}

// SheetPageBreak 描述单个手动、自动或透视表行列分页符及生效跨度
// ID为零基新页起始行/列号，等价于OOXML 1基分页前末行/列号
type SheetPageBreak struct {
	ID     int
	Min    int
	Max    int
	Manual bool
	Pivot  bool
	hasMin bool
	hasMax bool
}

// SheetPageSetup 描述工作表的纸张、方向、页边距、缩放适应、打印选项、页眉页脚、打印区域与重复标题行列
// RepeatRows采用1基行区间字符串（如"1:2"），RepeatCols采用列名区间字符串（如"A:B"），空字符串表示不重复
type SheetPageSetup struct {
	PaperWidth         float64
	PaperHeight        float64
	PaperSize          int
	HasCustomPaperSize bool
	Landscape          bool
	MarginTop          float64
	MarginBottom       float64
	MarginLeft         float64
	MarginRight        float64
	MarginHeader       float64
	MarginFooter       float64
	Scale              int
	FitToPage          bool
	FitToWidth         int
	FitToHeight        int
	ShowGridLines      bool
	PrintGridLines     bool
	GridLinesSet       *bool
	AutoPageBreaks     *bool
	PrintHeadings      bool
	HorizontalCentered bool
	VerticalCentered   bool
	PageOrder          string
	FirstPageNumber    int
	UseFirstPageNumber bool
	BlackAndWhite      bool
	Draft              bool
	Copies             int
	HorizontalDPI      int
	VerticalDPI        int
	Errors             string
	CellComments       string
	HeaderFooter       SheetHeaderFooter
	PrintAreas         []CellRange
	RepeatRows         string
	RepeatCols         string
	hasFitToWidth      bool
	hasFitToHeight     bool
	hasMarginTop       bool
	hasMarginBottom    bool
	hasMarginLeft      bool
	hasMarginRight     bool
	hasMarginHeader    bool
	hasMarginFooter    bool
	hasFirstPageNumber bool
}

// SheetImage 描述工作表中锚定的嵌入式图片数据、裁剪旋转翻转特效与定位边界
type SheetImage struct {
	Data        []byte
	Format      string
	Name        string
	Alt         string
	FromCol     int
	FromRow     int
	FromColOff  float64
	FromRowOff  float64
	ToCol       int
	ToRow       int
	ToColOff    float64
	ToRowOff    float64
	Width       float64
	Height      float64
	OneCell     bool
	Absolute    bool
	AbsX        float64
	AbsY        float64
	EditAs      string
	Hidden      bool
	PrintObject *bool
	Rotation    float64
	FlipH       bool
	FlipV       bool
	Crop        gfxgo.Rect
	PresetGeom  string
	Stroke      *CellBorder
	LinkURI     string
}

// SheetShape 描述工作表中锚定的DrawingML矢量形状、连接线、组合容器、SmartArt图示、完整填充描边特效、富文本段落与超链接
type SheetShape struct {
	ID             int
	Kind           SheetShapeKind
	Name           string
	PresetGeom     string
	FromCol        int
	FromRow        int
	FromColOff     float64
	FromRowOff     float64
	ToCol          int
	ToRow          int
	ToColOff       float64
	ToRowOff       float64
	Width          float64
	Height         float64
	OneCell        bool
	Absolute       bool
	AbsX           float64
	AbsY           float64
	EditAs         string
	Hidden         bool
	PrintObject    *bool
	ChildX         float64
	ChildY         float64
	ChildW         float64
	ChildH         float64
	ChOffX         float64
	ChOffY         float64
	ChExtW         float64
	ChExtH         float64
	Rotation       float64
	FlipH          bool
	FlipV          bool
	FillColor      *gfxgo.Color
	FillPaint      *ScenePaint
	Stroke         *CellBorder
	LineWidthPt    float64
	LineDash       string
	HeadEnd        *SceneLineEnd
	TailEnd        *SceneLineEnd
	Effects        *SceneEffects
	Scene3D        *Drawing3DScene
	Shape3D        *Drawing3DShape
	WordArtPreset  string
	WordArtAdjusts map[string]float64
	MathFormula    *MathFormula
	Text           string
	Paragraphs     []SlideParagraph
	TextColor      *gfxgo.Color
	FontFamily     string
	FontSize       float64
	Bold           bool
	HAlign         string
	VAlign         string
	CustomGeomXML  []byte
	AdjustValues   map[string]int64
	StCxn          *SheetShapeConnection
	EndCxn         *SheetShapeConnection
	LinkURI        string
	Children       []SheetShape
	SmartArt       *SmartArtParts
	ImageData      []byte
	ImageFormat    string
}

// WorkbookCommentPerson 描述Office 365现代线程批注作者档案条目
type WorkbookCommentPerson struct {
	ID          string
	DisplayName string
	UserID      string
	ProviderID  string
}

// SheetCommentMention 描述现代线程批注中的@成员提及区间与关联用户标识
type SheetCommentMention struct {
	PersonID   string
	MentionID  string
	StartIndex int
	Length     int
}

// SheetComment 描述工作表单个单元格传统批注或现代线程批注内容、提及列表、可见性与VML锚点边界
type SheetComment struct {
	Row        int
	Col        int
	Author     string
	Text       string
	RichText   []CellRichRun
	Threaded   bool
	ID         string
	ParentID   string
	PersonID   string
	Done       bool
	Date       string
	Mentions   []SheetCommentMention
	Visible    *bool
	HasAnchor  bool
	FromCol    int
	FromColOff float64
	FromRow    int
	FromRowOff float64
	ToCol      int
	ToColOff   float64
	ToRow      int
	ToRowOff   float64
}

// PivotFieldGrouping 描述数据透视表字段的日期粒度分组或数值区间分组配置
type PivotFieldGrouping struct {
	GroupBy   string
	StartNum  float64
	HasStart  bool
	EndNum    float64
	HasEnd    bool
	StartDate string
	EndDate   string
	Interval  float64
}

// PivotFilter 描述数据透视表字段的TopN、值条件或标签条件筛选规则
type PivotFilter struct {
	Type         string
	Top          bool
	DataFieldIdx int
	Value1       float64
	Value2       float64
	StringValue1 string
	StringValue2 string
}

// PivotCalculatedField 描述数据透视表缓存中的计算字段名称、公式表达式与数字格式
type PivotCalculatedField struct {
	Name    string
	Formula string
	NumFmt  string
}

// PivotCalculatedItem 描述数据透视表缓存中的计算项字段、名称与公式定义
type PivotCalculatedItem struct {
	FieldIdx int
	Field    string
	Name     string
	Formula  string
}

// PivotConditionalFormat 描述数据透视表<conditionalFormats>中的条件格式绑定规则
type PivotConditionalFormat struct {
	Scope    string
	Type     string
	Priority int
	Areas    []PivotFormatRule
}

// PivotAxisItemMeta 描述数据透视表<rowItems>/<colItems>中的单条行列项语义元数据
type PivotAxisItemMeta struct {
	Type      string
	Repeat    int
	DataIndex int
	ItemIDs   []int
	Collapsed bool
}

// PivotFormatRule 描述数据透视表<formats>中的局部格式规则与目标区域
type PivotFormatRule struct {
	DxfID      int
	Action     string
	Type       string
	DataOnly   bool
	LabelOnly  bool
	GrandRow   bool
	GrandCol   bool
	Field      int
	HasField   bool
	ItemValues []int
}

// PivotField 描述数据透视表单个字段名称、所在轴位、排序、筛选隐藏项、分组规则与缓存项列表
type PivotField struct {
	Name            string
	Axis            string
	Items           []string
	ItemTypes       []string
	SortType        string
	SortByDataField *int
	HiddenItems     []string
	CollapsedItems  []string
	Subtotals       []string
	ShowSubtotals   *bool
	SubtotalTop     *bool
	Grouping        *PivotFieldGrouping
	Filters         []PivotFilter
	AutoShow        bool
	itemSharedIdx   []int
}

// PivotDataField 描述数据透视表值汇总字段名称、源字段索引、聚合方式、显示模式与数字格式
type PivotDataField struct {
	Name         string
	FieldIdx     int
	Subtotal     string
	ShowDataAs   string
	BaseField    int
	BaseItem     int
	NumFmt       string
	hasBaseField bool
	hasBaseItem  bool
}

// PivotTable 描述工作表数据透视表的布局区域、数据源、行列筛选值字段、计算字段、总计开关与样式定义
type PivotTable struct {
	Name                  string
	Location              CellRange
	SourceSheet           string
	SourceRef             string
	SourceTable           string
	CacheSourceType       string
	IsOLAP                bool
	ConnectionID          int
	CacheID               int
	FirstHeaderRow        int
	FirstDataRow          int
	FirstDataCol          int
	Fields                []PivotField
	RowFields             []int
	ColFields             []int
	PageFields            []int
	DataFields            []PivotDataField
	CalculatedFields      []PivotCalculatedField
	CalculatedItems       []PivotCalculatedItem
	RowItems              []PivotAxisItemMeta
	ColItems              []PivotAxisItemMeta
	Formats               []PivotFormatRule
	ConditionalFormats    []PivotConditionalFormat
	RowGrandTotals        *bool
	ColGrandTotals        *bool
	ShowRowHeaders        bool
	ShowColHeaders        bool
	ShowRowStripes        bool
	ShowColStripes        bool
	ShowLastColumn        bool
	DataOnRows            bool
	Compact               bool
	Outline               bool
	Layout                string
	PageFilterValues      map[int]string
	PageFilterMultiValues map[int][]string
	StyleName             string
	origPartPath          string
	origCachePath         string
	origCacheRecPath      string
	origModified          bool
}

// WorkbookExternalLinkSheet 描述外部链接工作簿内单张工作表的缓存单元格数据
type WorkbookExternalLinkSheet struct {
	Name  string
	Cells map[int]map[int]Cell
}

// WorkbookExternalLink 描述工作簿引用的单个外部工作簿链接及其缓存工作表集合
type WorkbookExternalLink struct {
	Index  int
	Target string
	Sheets []WorkbookExternalLinkSheet
}

// SheetPane 描述工作表视图冻结或拆分窗格配置
type SheetPane struct {
	XSplit      float64
	YSplit      float64
	TopLeftCell string
	ActivePane  string
	State       string
}

// SheetFilterCustomCriterion 描述自动筛选单条自定义比较条件（operator+val）
type SheetFilterCustomCriterion struct {
	Operator string
	Val      string
}

// SheetFilterDateGroup 描述自动筛选按年月日时分秒分级的日期筛选条目
type SheetFilterDateGroup struct {
	Year             int
	Month            int
	Day              int
	Hour             int
	Minute           int
	Second           int
	DateTimeGrouping string
}

// SheetFilterTop10 描述自动筛选前N项或后N项（支持按百分比）配置
type SheetFilterTop10 struct {
	Top       bool
	Percent   bool
	Val       float64
	FilterVal float64
}

// SheetFilterDynamic 描述自动筛选动态条件（如aboveAverage/thisMonth/today等）
type SheetFilterDynamic struct {
	Type   string
	Val    float64
	HasVal bool
	MaxVal float64
	HasMax bool
	ValISO string
	MaxISO string
}

// SheetFilterColor 描述自动筛选按单元格背景色或字体色筛选的差分样式索引或直接颜色
type SheetFilterColor struct {
	DxfID     int
	HasDxfID  bool
	CellColor bool
	Color     *gfxgo.Color
}

// SheetFilterIcon 描述自动筛选按条件格式图标集与图标索引筛选的条件
type SheetFilterIcon struct {
	IconSet string
	IconID  int
}

// SheetFilterColumn 描述自动筛选单列的筛选按钮显示状态与多类型筛选条件
type SheetFilterColumn struct {
	ColID         int
	HiddenButton  bool
	ShowButton    *bool
	Blank         bool
	Values        []string
	DateGroups    []SheetFilterDateGroup
	CustomAnd     bool
	CustomFilters []SheetFilterCustomCriterion
	Top10         *SheetFilterTop10
	DynamicFilter *SheetFilterDynamic
	ColorFilter   *SheetFilterColor
	IconFilter    *SheetFilterIcon
}

// SheetSortCondition 描述自动筛选或超级表排序状态中的单条排序键配置
type SheetSortCondition struct {
	Ref        string
	Descending bool
	SortBy     string
	CustomList string
	DxfID      int
	HasDxfID   bool
	Color      *gfxgo.Color
	IconSet    string
	IconID     int
}

// SheetSortState 描述自动筛选或超级表的完整排序状态配置
type SheetSortState struct {
	Ref           string
	CaseSensitive bool
	ColumnSort    bool
	SortMethod    string
	Conditions    []SheetSortCondition
}

// SheetAutoFilter 描述工作表或超级表的完整自动筛选区域、列筛选条件与排序状态
type SheetAutoFilter struct {
	Ref           string
	FilterColumns []SheetFilterColumn
	SortState     *SheetSortState
}

// SheetTableColumn 描述Excel超级表单列的名称、汇总行、计算列公式与差分样式索引
type SheetTableColumn struct {
	ID                      int
	Name                    string
	TotalsRowLabel          string
	TotalsRowFunction       string
	TotalsRowFormula        string
	CalculatedColumnFormula string
	HeaderRowDxfID          int
	HasHeaderRowDxfID       bool
	DataDxfID               int
	HasDataDxfID            bool
	TotalsRowDxfID          int
	HasTotalsRowDxfID       bool
	queryTableFieldID       int
}

// SheetTable 描述Excel超级表ListObject的区域、表头汇总标志、列定义、自动筛选、排序与样式配置
type SheetTable struct {
	ID                int
	Name              string
	DisplayName       string
	Ref               CellRange
	HeaderRowCount    int
	TotalsRowCount    int
	TotalsRowShown    bool
	StyleName         string
	ShowFirstColumn   bool
	ShowLastColumn    bool
	ShowRowStripes    bool
	ShowColumnStripes bool
	Columns           []string
	ColumnDefs        []SheetTableColumn
	AutoFilter        *SheetAutoFilter
	SortState         *SheetSortState
	tableType         string
	origPartPath      string
	origSnapshot      *SheetTable
}

// SheetSlicerItem 描述工作表切片器缓存中的单个可选项值、选中状态与无数据标记
type SheetSlicerItem struct {
	Value    string
	Selected bool
	NoData   bool
}

// SheetSlicer 描述工作表切片器（xl/slicers + xl/slicerCaches）布局定位、标题、列数、排序、交叉筛选、锁定与缓存选项
type SheetSlicer struct {
	Name           string
	CacheName      string
	Caption        string
	ColumnCount    int
	StartItem      int
	ShowCaption    *bool
	StyleName      string
	RowHeight      float64
	SortOrder      string
	CrossFilter    string
	LockedPosition *bool
	SourceField    string
	TableName      string
	PivotNames     []string
	Items          []SheetSlicerItem
	FromCol        int
	FromRow        int
	FromColOff     float64
	FromRowOff     float64
	ToCol          int
	ToRow          int
	ToColOff       float64
	ToRowOff       float64
	Width          float64
	Height         float64
	OneCell        bool
	Absolute       bool
	AbsX           float64
	AbsY           float64
	EditAs         string
	Hidden         bool
	PrintObject    *bool
}

// SheetTimeline 描述工作表时间线控件（xl/timelines + xl/timelineCaches）定位、时间粒度、真实日期边界、滚动位置与筛选起止范围
type SheetTimeline struct {
	Name                    string
	CacheName               string
	Caption                 string
	StyleName               string
	SourceName              string
	PivotNames              []string
	Level                   int
	SelectionStart          string
	SelectionEnd            string
	BoundsStart             string
	BoundsEnd               string
	ScrollPosition          string
	ShowHeader              *bool
	ShowSelectionLabel      *bool
	ShowTimeLevel           *bool
	ShowHorizontalScrollbar *bool
	FromCol                 int
	FromRow                 int
	FromColOff              float64
	FromRowOff              float64
	ToCol                   int
	ToRow                   int
	ToColOff                float64
	ToRowOff                float64
	Width                   float64
	Height                  float64
	OneCell                 bool
	Absolute                bool
	AbsX                    float64
	AbsY                    float64
	EditAs                  string
	Hidden                  bool
	PrintObject             *bool
}

// SheetFormControl 描述工作表传统表单控件（ctrlProps + VML ClientData）类型、状态、链接单元格与锚点
type SheetFormControl struct {
	Name          string
	ObjectType    string
	Text          string
	Checked       bool
	Mixed         bool
	LinkedCell    string
	InputRange    string
	Macro         string
	Min           int
	Max           int
	Inc           int
	Page          int
	Val           int
	DropLines     int
	SelectedIndex int
	Disabled      bool
	Locked        bool
	PrintObject   *bool
	FromCol       int
	FromColOff    float64
	FromRow       int
	FromRowOff    float64
	ToCol         int
	ToColOff      float64
	ToRow         int
	ToRowOff      float64
	lastSyncedKey string
}

// SheetIgnoredError 描述工作表<ignoredErrors>单条忽略错误检查规则及作用单元格区域
type SheetIgnoredError struct {
	SqRef              string
	NumberStoredAsText bool
	Formula            bool
	EvalError          bool
	EmptyCellReference bool
	ListDataValidation bool
	TwoDigitTextYear   bool
	UnlockedFormula    bool
	CalculatedColumn   bool
}

// SheetCustomProperty 描述工作表<customProperties>自定义属性条目及可选二进制部件内容
type SheetCustomProperty struct {
	Name  string
	Value string
	RelID string
	Data  []byte
}

// SheetProtectedRange 描述工作表<protectedRanges>允许编辑区域、口令哈希与安全描述符配置
type SheetProtectedRange struct {
	Name               string
	SqRef              string
	Ranges             []CellRange
	SecurityDescriptor string
	Password           []byte
	Hash               ProtectionHash
}

// xlsxPreservedInlineRel 保存透传XML节点附带的预览图或其他OPC关联关系与负载数据
type xlsxPreservedInlineRel struct {
	relID       string
	relType     string
	targetMode  string
	target      string
	contentType string
	data        []byte
}

// SheetOLEObject 描述工作表<oleObjects>嵌入式或链接OLE对象节点及其OPC关系、负载数据与静态预览图定位
type SheetOLEObject struct {
	ProgID        string
	ShapeID       int
	Link          string
	DVASpect      string
	OLEUpdate     string
	AutoLoad      bool
	RelID         string
	Target        string
	TargetMode    string
	RelType       string
	ContentType   string
	Data          []byte
	RawXML        []byte
	PreviewData   []byte
	PreviewFormat string
	HasAnchor     bool
	FromCol       int
	FromRow       int
	FromColOff    float64
	FromRowOff    float64
	ToCol         int
	ToRow         int
	ToColOff      float64
	ToRowOff      float64
	Hidden        bool
	PrintObject   *bool
	extraRels     []xlsxPreservedInlineRel
}

// SheetActiveXControl 描述工作表<controls>中ActiveX控件节点及其关联部件、关系与静态预览图定位
type SheetActiveXControl struct {
	ShapeID       int
	Name          string
	RelID         string
	Target        string
	RelType       string
	ContentType   string
	Data          []byte
	RawXML        []byte
	PreviewData   []byte
	PreviewFormat string
	HasAnchor     bool
	FromCol       int
	FromRow       int
	FromColOff    float64
	FromRowOff    float64
	ToCol         int
	ToRow         int
	ToColOff      float64
	ToRowOff      float64
	Hidden        bool
	PrintObject   *bool
	extraRels     []xlsxPreservedInlineRel
}

// WorkbookCustomView 描述工作簿<customWorkbookViews>中的单个自定义视图配置
type WorkbookCustomView struct {
	Name                 string
	GUID                 string
	AutoUpdate           bool
	MergeInterval        int
	ChangesSavedWin      bool
	OnlySync             bool
	PersonalView         bool
	IncludePrintSettings *bool
	IncludeHiddenRowCol  *bool
	Maximized            bool
	Minimized            bool
	ShowHorizontalScroll *bool
	ShowVerticalScroll   *bool
	ShowSheetTabs        *bool
	XWindow              int
	YWindow              int
	WindowWidth          int
	WindowHeight         int
	TabRatio             int
	ActiveSheetID        int
	ShowFormulaBar       *bool
	ShowStatusbar        *bool
	ShowComments         string
	ShowObjects          string
}

// SheetScenarioInputCell 描述工作表方案<inputCells>中的单个可变单元格引用与取值
type SheetScenarioInputCell struct {
	Ref     string
	Val     string
	NumFmt  string
	Deleted bool
	Undone  bool
}

// SheetScenario 描述工作表<scenarios>中的单个假设分析方案定义
type SheetScenario struct {
	Name       string
	Locked     bool
	Hidden     bool
	User       string
	Comment    string
	InputCells []SheetScenarioInputCell
}

// WorkbookCalcChainEntry 描述xl/calcChain.xml中的单个公式计算链条目
type WorkbookCalcChainEntry struct {
	Ref        string
	SheetID    int
	NewLevel   bool
	Array      bool
	ChildChain bool
	NewDep     bool
}

// ConditionalFormatIcon 描述x14自定义混搭条件格式图标的单个图标集名称与图标索引
type ConditionalFormatIcon struct {
	IconSet string
	IconID  int
}

// ConditionalFormatStyle 描述styles.xml中<dxf>差分格式样式条目
type ConditionalFormatStyle struct {
	FontFamily     string
	FontSize       float64
	Bold           *bool
	Italic         *bool
	Underline      *bool
	UnderlineStyle string
	Strikeout      *bool
	FontColor      *gfxgo.Color
	FillColor      *gfxgo.Color
	FillBgColor    *gfxgo.Color
	FillPattern    string
	GradientFill   *CellGradientFill
	Borders        [4]*CellBorder
	InsideH        *CellBorder
	InsideV        *CellBorder
	Diagonal       *CellBorder
	DiagonalUp     bool
	DiagonalDown   bool
	NumFmt         string
}

// ConditionalFormatValue 描述条件格式色阶、数据条或图标集的阈值对象定义
type ConditionalFormatValue struct {
	Type  string
	Value string
	GTE   *bool
}

// ConditionalFormatRule 描述单条条件格式求值规则与关联样式或可视化参数
type ConditionalFormatRule struct {
	Type                      string
	Priority                  int
	StopIfTrue                bool
	Operator                  string
	Formulas                  []string
	Text                      string
	TimePeriod                string
	Rank                      int
	Percent                   bool
	Bottom                    bool
	AboveAverage              *bool
	EqualAverage              bool
	StdDev                    int
	Style                     *ConditionalFormatStyle
	Values                    []ConditionalFormatValue
	Colors                    []gfxgo.Color
	DataBarMinLen             int
	DataBarMaxLen             int
	DataBarShowValue          *bool
	DataBarGradient           bool
	DataBarBorder             *bool
	DataBarBorderColor        *gfxgo.Color
	DataBarNegColor           *gfxgo.Color
	DataBarNegBorderColor     *gfxgo.Color
	DataBarNegColorSameAsPos  *bool
	DataBarNegBorderSameAsPos *bool
	DataBarAxisColor          *gfxgo.Color
	DataBarAxisPos            string
	DataBarDirection          string
	IconSetName               string
	IconSetShowValue          *bool
	IconSetReverse            bool
	CustomIcons               []ConditionalFormatIcon
	x14ID                     string
	isX14                     bool
	hasDataBarLen             bool
}

// ConditionalFormatting 描述绑定到一组sqref区域的条件格式规则集合
type ConditionalFormatting struct {
	SqRef  string
	Ranges []CellRange
	Rules  []ConditionalFormatRule
	Pivot  bool
}

// Sheet 描述单个电子表格工作表的完整行列尺寸、样式、数据、超级表、数据透视表、条件格式、批注、页面设置、切片器、时间线、表单控件与绘图对象
type Sheet struct {
	Name                   string
	CodeName               string
	TabColor               *gfxgo.Color
	Hidden                 bool
	VeryHidden             bool
	IsChartSheet           bool
	OutlineSummaryBelow    *bool
	OutlineSummaryRight    *bool
	ColWidths              map[int]float64
	RowHeights             map[int]float64
	HiddenCols             map[int]bool
	HiddenRows             map[int]bool
	filterHiddenRows       map[int]bool
	CollapsedCols          map[int]bool
	CollapsedRows          map[int]bool
	CustomRowHeights       map[int]bool
	ColStyles              map[int]*CellStyle
	RowStyles              map[int]*CellStyle
	ColOutlineLevels       map[int]int
	RowOutlineLevels       map[int]int
	DefaultColWidth        float64
	DefaultRowHeight       float64
	DefaultRowHeightCustom bool
	BaseColWidthChars      float64
	ZeroHeight             bool
	ThickTop               bool
	ThickBottom            bool
	Merges                 []CellRange
	PageSetup              SheetPageSetup
	View                   SheetView
	Images                 []SheetImage
	Shapes                 []SheetShape
	Charts                 []SheetChart
	Comments               []SheetComment
	Tables                 []SheetTable
	PivotTables            []PivotTable
	ConditionalFormats     []ConditionalFormatting
	DataValidations        []DataValidation
	SparklineGroups        []SparklineGroup
	Slicers                []SheetSlicer
	Timelines              []SheetTimeline
	FormControls           []SheetFormControl
	OLEObjects             []SheetOLEObject
	ActiveXControls        []SheetActiveXControl
	ProtectedRanges        []SheetProtectedRange
	Scenarios              []SheetScenario
	ScenariosCurrent       int
	ScenariosShow          int
	ScenariosSqRef         string
	IgnoredErrors          []SheetIgnoredError
	CustomProperties       []SheetCustomProperty
	QueryTables            []SheetQueryTable
	HeaderFooterImages     map[string]SheetHeaderFooterImage
	Protection             *SheetProtection
	Pane                   *SheetPane
	AutoFilter             *SheetAutoFilter
	BackgroundImage        []byte
	BackgroundFormat       string
	RowBreaks              []SheetPageBreak
	ColBreaks              []SheetPageBreak
	Rows                   map[int]map[int]Cell
	MaxRow                 int
	MaxCol                 int
	drawings               []xlsxDrawingObject
	vmlShapes              []vmlShape
	vmlPartPath            string
	vmlRaw                 []byte
	vmlRels                []xlsxPreservedInlineRel
	srcPartPath            string
	origSheetID            int
	date1904               bool
	hasExplicitOrientation bool
	wb                     *Workbook
	explicitRowHidden      map[int]bool
	autoRowHeights         map[int]bool
	colStyleRanges         []xlsxColStyleRange
	colRangeMetas          []xlsxColRangeMeta
	rangeHyperlinks        []xlsxSheetHyperlink
	colWidthChars          map[int]float64
	loadedColWidthPt       map[int]float64
	defaultColWidthChars   float64
	loadedDefColWidthPt    float64
	normalFontFamily       string
	normalFontSize         float64
	loadedImgCount         int
	loadedShapeCount       int
	loadedChartCount       int
	origDrawingPath        string
	origQueryTablePaths    []string
	origQueryTables        []SheetQueryTable
	origSlicerPaths        []string
	origTimelinePaths      []string
	origImages             []SheetImage
	origShapes             []SheetShape
	origCharts             []SheetChart
	origSlicers            []SheetSlicer
	origTimelines          []SheetTimeline
}

// Workbook 描述完整XLSX工作簿的元数据属性、主题、计算属性、视图、历法、保护配置、命名定义、外部链接、连接、样式库与全部工作表指针切片
type Workbook struct {
	Properties             DocProperties
	Theme                  *Theme
	CalcProps              *WorkbookCalcProperties
	CodeName               string
	View                   *WorkbookView
	CustomViews            []WorkbookCustomView
	CalcChain              []WorkbookCalcChainEntry
	Sheets                 []*Sheet
	DefinedNames           []DefinedName
	ExternalLinks          []WorkbookExternalLink
	Connections            []WorkbookConnection
	Persons                []WorkbookCommentPerson
	NamedStyles            []WorkbookNamedStyle
	CustomTableStyles      []WorkbookTableStyle
	IndexedColors          *[64][3]uint8
	ActiveSheet            int
	Protection             *WorkbookProtection
	FileSharing            *WorkbookFileSharing
	Date1904               bool
	NormalFontFamily       string
	NormalFontSize         float64
	FileName               string
	normalFontScheme       string
	srcPkg                 *opcPackage
	srcDxfs                []ConditionalFormatStyle
	origExternalLinks      []WorkbookExternalLink
	origConnections        []WorkbookConnection
	origConnectionsOpenTag string
	origThemePath          string
	origThemeRaw           []byte
	origThemeSnapshot      *Theme
	dirtyData              bool
	dirtyFull              bool
	dirtyCells             map[xlsxCellCoord]struct{}
	depGraph               *xlsxFormulaDepGraph
}

// xlsxSharedStringItem 保存sharedStrings.xml单个<si>的纯文本、富文本片段与<rPh>注音读音文本
type xlsxSharedStringItem struct {
	text     string
	runs     []CellRichRun
	phonetic string
}

// xlsxFontDef 保存styles.xml中的单条字体定义
type xlsxFontDef struct {
	name           string
	scheme         string
	size           float64
	bold           bool
	italic         bool
	underline      bool
	underlineStyle string
	strikeout      bool
	vertAlign      string
	color          *gfxgo.Color
	themeColor     *CellThemeColor
	hasAutoColor   bool
}

// xlsxFillDef 保存styles.xml中的单条填充定义（含纯色、17种图案与渐变）
type xlsxFillDef struct {
	pattern    string
	fg         *gfxgo.Color
	fgThemeClr *CellThemeColor
	bg         *gfxgo.Color
	grad       *CellGradientFill
}

// xlsxBorderDef 保存styles.xml中的四边、内部横竖框与对角线边框定义（0上1右2下3左）
type xlsxBorderDef struct {
	sides    [4]*CellBorder
	insideH  *CellBorder
	insideV  *CellBorder
	diagonal *CellBorder
	diagUp   bool
	diagDown bool
}

// xlsxXfDef 保存cellStyleXfs或cellXfs中的样式索引条目与字段级应用标志
type xlsxXfDef struct {
	numFmtID           int
	fontID             int
	fillID             int
	borderID           int
	xfID               int
	hasNumID           bool
	hasFontID          bool
	hasFillID          bool
	hasBdrID           bool
	hasAlignEl         bool
	hasProtEl          bool
	hasApplyNum        bool
	applyNum           bool
	hasApplyFont       bool
	applyFont          bool
	hasApplyFill       bool
	applyFill          bool
	hasApplyBdr        bool
	applyBdr           bool
	hasApplyAln        bool
	applyAln           bool
	hasHAlign          bool
	hAlign             string
	hasVAlign          bool
	vAlign             string
	hasWrapText        bool
	wrapText           bool
	hasTextRot         bool
	textRot            int
	hasIndent          bool
	indent             int
	hasShrinkToFit     bool
	shrinkToFit        bool
	hasJustifyLastLine bool
	justifyLastLine    bool
	hasReadingOrd      bool
	readingOrder       int
	hasApplyProt       bool
	applyProt          bool
	hasLocked          bool
	locked             bool
	hasHidden          bool
	hidden             bool
	hasFeatureBag      bool
	featureBagID       int
}

// xlsxDynamicArrayProp 保存XLDAPR动态数组futureMetadata中的fDynamic与fCollapsed属性
type xlsxDynamicArrayProp struct {
	fDynamic   bool
	fCollapsed bool
}

// xlsxMetadataInfo 保存xl/metadata.xml中解析出的XLDAPR、XLRICHVALUE与XLPYTHON索引映射
type xlsxMetadataInfo struct {
	dynamicArrayCM   map[int]xlsxDynamicArrayProp
	richValueVM      map[int]int
	pythonCM         map[int]bool
	pythonVM         map[int]bool
	futureRichValMap []int
	futureDAPRProps  []xlsxDynamicArrayProp
}

// xlsxTableStyleDef 保存styles.xml中自定义的超级表样式要素到dxfId与条纹跨度映射
type xlsxTableStyleDef struct {
	name     string
	pivot    bool
	table    bool
	elements map[string]int
	sizes    map[string]int
}

// xlsxNamedStyleEntry 保存styles.xml中<cellStyle>条目到cellStyleXfs索引的原始映射
type xlsxNamedStyleEntry struct {
	name         string
	xfID         int
	builtinID    int
	hasBuiltinID bool
	outlineLevel int
	hidden       bool
}

// xlsxStyles 保存解析完成的styles.xml样式表、自定义调色板、命名样式、dxfs、自定义表样式与CellStyle缓存
type xlsxStyles struct {
	palette          [64][3]uint8
	hasIndexedColors bool
	numFmts          map[int]string
	fonts            []xlsxFontDef
	fills            []xlsxFillDef
	borders          []xlsxBorderDef
	cellStyleXfs     []xlsxXfDef
	cellXfs          []xlsxXfDef
	cellStyles       []xlsxNamedStyleEntry
	dxfs             []ConditionalFormatStyle
	tableStyles      map[string]xlsxTableStyleDef
	resolved         []*CellStyle
	resolvedNumID    []int
	checkboxXfIDs    map[int]bool
}

// xlsxThemeStyle 封装工作簿主题配色字体方案与fmtScheme形状线条填充表
type xlsxThemeStyle struct {
	theme        *themeData
	fillStyles   []dmlFill
	lineStyles   []dmlStroke
	bgFillStyles []dmlFill
}

// xlsxShapeStyleRef 保存<xdr:style>中的线条、填充与文字主题样式引用
type xlsxShapeStyleRef struct {
	hasLine   bool
	lineIdx   int
	lineColor dmlColorSpec
	hasFill   bool
	fillIdx   int
	fillColor dmlColorSpec
	hasFont   bool
	fontIdx   string
	fontColor dmlColorSpec
}

// xlsxShapeTextRun 表示DrawingML形状文本框内的单个带样式文本段
type xlsxShapeTextRun struct {
	text       string
	fontFamily string
	fontSize   float64
	bold       bool
	italic     bool
	underline  bool
	strikeout  bool
	hasColor   bool
	color      dmlColorSpec
}

// xlsxShapeTextPara 表示DrawingML形状文本框内的单个段落
type xlsxShapeTextPara struct {
	align string
	runs  []xlsxShapeTextRun
}

// xlsxShapeTextBody 表示DrawingML形状内部<xdr:txBody>的边距、对齐、换行、WordArt弯曲、OMML数学公式与段落列表
type xlsxShapeTextBody struct {
	lIns         float64
	tIns         float64
	rIns         float64
	bIns         float64
	hasIns       bool
	anchor       string
	wrap         bool
	warpPreset   string
	warpAdjusts  map[string]float64
	mathFormulas []*MathFormula
	paras        []xlsxShapeTextPara
}

// xlsxDrawingObject 统一承载DrawingML图片、矢量形状、连接线、组合、图表与SmartArt对象
type xlsxDrawingObject struct {
	kind          xlsxDrawKind
	id            int
	name          string
	alt           string
	linkURI       string
	anchorMode    uint8
	editAs        string
	hidden        bool
	noPrint       bool
	fromCol       int
	fromRow       int
	fromColOff    float64
	fromRowOff    float64
	toCol         int
	toRow         int
	toColOff      float64
	toRowOff      float64
	width         float64
	height        float64
	absX          float64
	absY          float64
	relRect       gfxgo.Rect
	hasRelRect    bool
	props         dmlShapeProps
	customGeomXML []byte
	stCxn         *SheetShapeConnection
	endCxn        *SheetShapeConnection
	styleRef      xlsxShapeStyleRef
	txBody        *xlsxShapeTextBody
	plainText     string
	imgData       []byte
	imgFormat     string
	drawingPart   string
	chartPart     string
	slicerName    string
	timelineName  string
	diagramRelIDs dmlDiagramRelIDs
	children      []xlsxDrawingObject
}

// xlsxNumPad 记录数字格式中_X留白占位符的位置与参照字符
type xlsxNumPad struct {
	pos int
	ch  rune
}

// xlsxNumFillSlot 记录数字格式中单个*X重复填充占位符的插入位置与填充字符
type xlsxNumFillSlot struct {
	pos int
	ch  rune
}

// xlsxFormattedValue 保存数字或文本格式化的最终文本、条件覆写颜色与会计对齐控制信息
type xlsxFormattedValue struct {
	text       string
	color      *gfxgo.Color
	fillChar   rune
	fillPos    int
	fills      []xlsxNumFillSlot
	pads       []xlsxNumPad
	fillHashes bool
}

// xlsxNumSectionCond 保存数字格式分节的条件比较算子与阈值
type xlsxNumSectionCond struct {
	hasCond bool
	op      string
	val     float64
}

// xlsxSharedFormulaMaster 保存工作表共享公式主单元格坐标与原始公式文本
type xlsxSharedFormulaMaster struct {
	row     int
	col     int
	formula string
}

// xlsxColStyleRange 记录不截断宽列区间的列样式映射
type xlsxColStyleRange struct {
	minCol   int
	maxCol   int
	styleIdx int
	style    *CellStyle
}

// xlsxColRangeMeta 记录大跨度<col min="..." max="..."/>列宽、隐藏、折叠与大纲压缩区间以避免展开为上万个独立槽位
type xlsxColRangeMeta struct {
	minCol     int
	maxCol     int
	hasWidth   bool
	widthPt    float64
	widthChars float64
	hidden     bool
	collapsed  bool
	outline    int
}

// xlsxSheetHyperlink 记录大范围工作表超链接区域以避免加载阶段展开为百万单元格
type xlsxSheetHyperlink struct {
	rng      CellRange
	uri      string
	location string
	tooltip  string
}

// xlsxCommentVMLMeta 记录从VML批注框解析出的可见性与单元格锚点边界
type xlsxCommentVMLMeta struct {
	row        int
	col        int
	visible    bool
	hasVis     bool
	hasAnchor  bool
	fromCol    int
	fromColOff float64
	fromRow    int
	fromRowOff float64
	toCol      int
	toColOff   float64
	toRow      int
	toRowOff   float64
}

// xlsxAccountingChunk 记录经会计*X/_X精确像素度量拆分后的文本片段与水平起始偏移
type xlsxAccountingChunk struct {
	text string
	xOff float64
}

// xlsxCFDataBarEval 保存单个单元格求值后的数据条渲染参数
type xlsxCFDataBarEval struct {
	ratio       float64
	zeroRatio   float64
	negative    bool
	hideAxis    bool
	fillColor   gfxgo.Color
	borderColor *gfxgo.Color
	axisColor   *gfxgo.Color
	gradient    bool
	rtl         bool
}

// xlsxCFIconEval 保存单个单元格求值后的条件格式矢量图标参数
type xlsxCFIconEval struct {
	setName string
	index   int
	count   int
}

// xlsxCFCellEffect 汇总单个单元格命中全部条件格式规则后的叠加渲染效果
type xlsxCFCellEffect struct {
	style        *ConditionalFormatStyle
	colorScaleBg *gfxgo.Color
	dataBar      *xlsxCFDataBarEval
	iconSet      *xlsxCFIconEval
	hideValue    bool
}

// xlsxTableOverlay 保存Excel超级表与透视表叠加于单元格基层的完整样式属性
type xlsxTableOverlay struct {
	hasFill        bool
	fillColor      gfxgo.Color
	fillBgColor    *gfxgo.Color
	fillPattern    string
	gradientFill   *CellGradientFill
	hasText        bool
	textColor      gfxgo.Color
	fontFamily     string
	fontSize       float64
	bold           bool
	hasBold        bool
	italic         bool
	hasItalic      bool
	underline      bool
	hasUnderline   bool
	underlineStyle string
	strikeout      bool
	hasStrikeout   bool
	numFmt         string
	borders        [4]*CellBorder
	diagonal       *CellBorder
	diagonalUp     bool
	diagonalDown   bool
	expandIcon     int
}

// xlsxHeaderFooterSpan 保存页眉页脚单段带独立字号字体颜色样式的文本或&G图片占位片段
type xlsxHeaderFooterSpan struct {
	text       string
	fontFamily string
	fontSize   float64
	bold       bool
	italic     bool
	underline  bool
	doubleUnd  bool
	strikeout  bool
	outline    bool
	shadow     bool
	vertAlign  string
	color      *gfxgo.Color
	isImage    bool
}

// xlsxLayoutOptions 保存从ReaderOption与SheetRenderOptions透传的Excel分页渲染全局控制参数
type xlsxLayoutOptions struct {
	fitToWidth            int
	autoLandscape         bool
	showGridLines         *bool
	showPaneLines         *bool
	showComments          *bool
	showOutlineSymbols    *bool
	showAutoFilterArrows  *bool
	evaluateAutoFilter    bool
	continuousPageNumbers bool
	clock                 func() time.Time
	fileName              string
	locale                string
	dateFormat            string
	timeFormat            string
	styles                *xlsxStyles
}

// xlsxAxisPage 保存行或列分页切片的正文起止索引、单格拆片子偏移与应前置补印的重复标题闭区间
type xlsxAxisPage struct {
	start    int
	end      int
	repStart int
	repEnd   int
	subOff   float64
	subLen   float64
}

// xlsxRichSeg 保存单元格单行富文本排版的单个片段与度量
type xlsxRichSeg struct {
	text           string
	latinFamily    string
	eaFamily       string
	csFamily       string
	fontSize       float64
	bold           bool
	italic         bool
	underline      bool
	underlineStyle string
	strikeout      bool
	vertAlign      string
	color          gfxgo.Color
	width          float64
	ascent         float64
	descent        float64
}

// xlsxRichLine 保存单元格多段富文本折行后的单行片段序列与整体行度量
type xlsxRichLine struct {
	segs    []xlsxRichSeg
	width   float64
	ascent  float64
	descent float64
	height  float64
}

// xlsxSheetMeta 保存单个工作表的元数据、部件路径、打印区域与懒加载状态
type xlsxSheetMeta struct {
	name         string
	sheetID      int
	hidden       bool
	veryHidden   bool
	isChartSheet bool
	partPath     string
	printAreas   []CellRange
	repRows      string
	repCols      string
	once         sync.Once
	sheet        atomic.Pointer[Sheet]
	err          error
}

// xlsxAreaMetrics 保存单个打印区域及重复标题区的行列尺寸与累计偏移
type xlsxAreaMetrics struct {
	minRow      int
	maxRow      int
	minCol      int
	maxCol      int
	colWidths   []float64
	rowHeights  []float64
	colOffsets  []float64
	rowOffsets  []float64
	repRowH     map[int]float64
	repColW     map[int]float64
	scale       float64
	headingRowW float64
	headingColH float64
	outlineRowW float64
	outlineColH float64
	maxRowOL    int
	maxColOL    int
}

// xlsxCommentPrintItem 保存atEnd批注末页单行拆页排版项
type xlsxCommentPrintItem struct {
	header    string
	isHeader  bool
	isGap     bool
	indentX   float64
	plainText string
	richLine  *xlsxRichLine
	height    float64
}

// xlsxPageSlice 描述单个工作表分页后的单页行列子集、单格拆片子偏移、所属打印区域与可选批注汇总页信息
type xlsxPageSlice struct {
	areaIdx       int
	rows          []int
	cols          []int
	rowHeights    []float64
	colWidths     []float64
	bodyStartR    int
	bodyEndR      int
	bodyStartC    int
	bodyEndC      int
	repRowCount   int
	repColCount   int
	colSubOff     float64
	colFullW      float64
	rowSubOff     float64
	rowFullH      float64
	isCommentPage bool
	commentStart  int
	commentEnd    int
	isChartPage   bool
}

// xlsxSheetLayout 保存单个工作表的全部打印区域度量、分页切片方案与页面几何参数
type xlsxSheetLayout struct {
	pageW        float64
	pageH        float64
	marginL      float64
	marginT      float64
	marginR      float64
	marginB      float64
	marginHdr    float64
	marginFtr    float64
	scale        float64
	areas        []xlsxAreaMetrics
	slices       []xlsxPageSlice
	cfEffects    map[xlsxMergeKey]*xlsxCFCellEffect
	commentItems []xlsxCommentPrintItem
}

// xlsxPageRef 将全局文档页码映射至所属工作表索引与表内页号
type xlsxPageRef struct {
	sheetIdx int
	sliceIdx int
}

// xlsxMergeKey 唯一标识页内局部网格或工作表单元格坐标
type xlsxMergeKey struct {
	row int
	col int
}

// xlsxLocalMerge 描述合并单元格在当前打印页局部网格中的起止范围、主格位置与原始工作表范围
type xlsxLocalMerge struct {
	masterRow    int
	masterCol    int
	origStartRow int
	origEndRow   int
	origStartCol int
	origEndCol   int
	endLR        int
	endLC        int
	hasMaster    bool
}

// xlsxProvider 实现面向SpreadsheetML的懒加载documentProvider引擎
type xlsxProvider struct {
	pkg                *opcPackage
	wbPath             string
	strict             bool
	tempDir            string
	disableTempFiles   bool
	maxSSTMemBytes     int64
	codeName           string
	date1904           bool
	activeSheet        int
	excelFitToWidth    int
	excelAutoLandscape bool
	excelShowGridLines *bool
	excelEvalFilter    bool
	sourceFileName     string
	showComments       *bool
	sheetFilter        []string
	forceRecalc        bool
	calcProps          *WorkbookCalcProperties
	wbView             *WorkbookView
	customViews        []WorkbookCustomView
	calcChainOnce      sync.Once
	calcChain          []WorkbookCalcChainEntry
	protection         *WorkbookProtection
	fileSharing        *WorkbookFileSharing
	theme              *themeData
	themeStyle         *xlsxThemeStyle
	themePath          string
	origThemeRaw       []byte
	defaultFonts       *fontCatalog
	definedNames       []DefinedName
	externalLinks      []WorkbookExternalLink
	connections        []WorkbookConnection
	connectionsOpenTag string
	persons            map[string]WorkbookCommentPerson
	personList         []WorkbookCommentPerson
	sheets             []*xlsxSheetMeta
	ssOnce             sync.Once
	ss                 []xlsxSharedStringItem
	stylesOnce         sync.Once
	styles             *xlsxStyles
	metadataOnce       sync.Once
	metadata           *xlsxMetadataInfo
	richImagesOnce     sync.Once
	richImages         map[int]CellImage
	richFieldsOnce     sync.Once
	richFields         map[int]map[string]string
	richValuesOnce     sync.Once
	richValues         map[int]*CellRichValue
	wpsImagesOnce      sync.Once
	wpsImages          map[string]CellImage
	featureBagOnce     sync.Once
	checkboxBags       map[int]bool
	evalMu             sync.Mutex
	evalDone           bool
	layoutMu           sync.RWMutex
	layoutBuilt        bool
	layoutFonts        *fontCatalog
	layouts            map[int]*xlsxSheetLayout
	pageRefs           []xlsxPageRef
	sheetStart         map[int]int
}

// xlsxConnectionOrigSnap 保存外部连接解析时的原始公开字段快照以检测是否发生修改
type xlsxConnectionOrigSnap struct {
	id               int
	name             string
	description      string
	connType         int
	connectionString string
	command          string
	commandType      int
	background       bool
	refreshOnLoad    bool
	saveData         bool
}

// newXLSXProvider 基于只读OPC容器构造XLSX文档引擎提供者
// 入参: pkg 只读OPC容器包, cfg 阅读器配置选项
// 返回: documentProvider XLSX文档提供者实例, error 缺失工作簿或解析错误
func newXLSXProvider(pkg *opcPackage, cfg *readerConfig) (documentProvider, error) {
	wbPath := xlsxFindWorkbookPath(pkg)
	wbData, err := pkg.readPart(wbPath)
	if err != nil {
		return nil, fmt.Errorf("%w: missing workbook part: %v", ErrPartNotFound, err)
	}
	ts, themePath, origThemeRaw := xlsxLoadThemeStyleWithRaw(pkg, wbPath)
	var defFonts *fontCatalog
	strict := false
	tempDir := ""
	disableTempFiles := false
	var maxSSTMemBytes int64
	excelFitToWidth := 0
	excelAutoLandscape := false
	var excelShowGridLines *bool
	excelEvalFilter := false
	sourceFileName := ""
	var showComments *bool
	var sheetFilter []string
	if cfg != nil {
		if cfg.sharedFonts != nil {
			defFonts = cfg.sharedFonts
		} else {
			defFonts = newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
		}
		strict = cfg.strict
		tempDir = cfg.tempDir
		disableTempFiles = cfg.disableTempFiles
		if cfg.limits.MaxPartBytes > 0 {
			maxSSTMemBytes = cfg.limits.MaxPartBytes
		}
		excelFitToWidth = cfg.excelFitToWidth
		excelAutoLandscape = cfg.excelAutoLandscape
		excelEvalFilter = cfg.excelEvalFilter
		sourceFileName = cfg.sourceFileName
		if cfg.excelShowGridLines != nil {
			v := *cfg.excelShowGridLines
			excelShowGridLines = &v
		}
		if cfg.showComments != nil {
			v := *cfg.showComments
			showComments = &v
		}
		if len(cfg.sheetFilter) > 0 {
			sheetFilter = append([]string(nil), cfg.sheetFilter...)
		}
	}
	p := &xlsxProvider{
		pkg:                pkg,
		wbPath:             wbPath,
		strict:             strict,
		tempDir:            tempDir,
		disableTempFiles:   disableTempFiles,
		maxSSTMemBytes:     maxSSTMemBytes,
		excelFitToWidth:    excelFitToWidth,
		excelAutoLandscape: excelAutoLandscape,
		excelShowGridLines: excelShowGridLines,
		excelEvalFilter:    excelEvalFilter,
		sourceFileName:     sourceFileName,
		showComments:       showComments,
		sheetFilter:        sheetFilter,
		theme:              ts.theme,
		themeStyle:         ts,
		themePath:          themePath,
		origThemeRaw:       origThemeRaw,
		defaultFonts:       defFonts,
		layouts:            make(map[int]*xlsxSheetLayout),
		sheetStart:         make(map[int]int),
	}
	if err := p.parseWorkbookXML(wbData); err != nil {
		return nil, err
	}
	if strict {
		if len(p.sheets) == 0 {
			return nil, fmt.Errorf("%w: workbook has no sheets", ErrUnsupportedFormat)
		}
		for _, sm := range p.sheets {
			if sm.partPath == "" || !pkg.hasPart(sm.partPath) {
				return nil, fmt.Errorf("%w: missing sheet part %s for %s", ErrPartNotFound, sm.partPath, sm.name)
			}
		}
		if r, ok := pkg.firstRelByType(wbPath, relTypeStyles); ok {
			if target := pkg.resolveTarget(wbPath, r.Target); target != "" && !pkg.hasPart(target) {
				return nil, fmt.Errorf("%w: missing styles part %s", ErrPartNotFound, target)
			}
		}
		if r, ok := pkg.firstRelByType(wbPath, relTypeSharedStrings); ok {
			if target := pkg.resolveTarget(wbPath, r.Target); target != "" && !pkg.hasPart(target) {
				return nil, fmt.Errorf("%w: missing sharedStrings part %s", ErrPartNotFound, target)
			}
		}
	}
	p.loadPersons()
	p.loadConnections()
	return p, nil
}

// xlsxFindWorkbookPath 查找OPC包内SpreadsheetML主工作簿部件路径
// 入参: pkg 只读OPC容器包
// 返回: string 主工作簿部件路径
func xlsxFindWorkbookPath(pkg *opcPackage) string {
	if rels, err := pkg.relsFor(""); err == nil {
		for _, r := range rels {
			if matchRelType(r.Type, relTypeOfficeDocument) {
				target := pkg.resolveTarget("", r.Target)
				if target != "" && pkg.hasPart(target) {
					return target
				}
			}
		}
	}
	return "xl/workbook.xml"
}

// xlsxLoadThemeStyleWithRaw 从工作簿关系加载DrawingML主题配色、字体方案、fmtScheme样式表并返回原始主题部件路径与字节
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径
// 返回: *xlsxThemeStyle 主题配色与样式表对象, string 源主题部件路径, []byte 源主题XML原始字节
func xlsxLoadThemeStyleWithRaw(pkg *opcPackage, wbPath string) (*xlsxThemeStyle, string, []byte) {
	if r, ok := pkg.firstRelByType(wbPath, relTypeTheme); ok {
		target := pkg.resolveTarget(wbPath, r.Target)
		if data, rerr := pkg.readPart(target); rerr == nil && len(data) > 0 {
			return xlsxParseThemeStyle(data), target, bytes.Clone(data)
		}
	}
	if data, err := pkg.readPart("xl/theme/theme1.xml"); err == nil && len(data) > 0 {
		return xlsxParseThemeStyle(data), "xl/theme/theme1.xml", bytes.Clone(data)
	}
	return &xlsxThemeStyle{theme: builtinDefaultTheme}, "", nil
}

// xlsxParseThemeStyle 解析theme.xml为配色字体方案及fmtScheme形状线条填充表
// 入参: data theme.xml原始字节数据
// 返回: *xlsxThemeStyle 解析得到的主题样式对象
func xlsxParseThemeStyle(data []byte) *xlsxThemeStyle {
	td := parseTheme(data)
	if len(data) > 0 && td != nil {
		td.RawXML = bytes.Clone(data)
	}
	ts := &xlsxThemeStyle{theme: td}
	if len(data) == 0 {
		return ts
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("fmtScheme") {
			xlsxScanFmtScheme(sc, ts)
			break
		}
	}
	return ts
}

// xlsxScanFmtScheme 解析<a:fmtScheme>中的fillStyleLst、lnStyleLst与bgFillStyleLst
// 入参: sc XML流式扫描器, ts 目标主题样式对象
func xlsxScanFmtScheme(sc *xmlScanner, ts *xlsxThemeStyle) {
	depth := 1
	section := ""
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "fillStyleLst", "lnStyleLst", "bgFillStyleLst":
					section = string(sc.local)
				default:
					section = ""
				}
			} else if depth == 2 {
				if section == "fillStyleLst" && isDMLFillTag(sc.local) {
					ts.fillStyles = append(ts.fillStyles, scanDMLFill(sc))
					continue
				}
				if section == "bgFillStyleLst" && isDMLFillTag(sc.local) {
					ts.bgFillStyles = append(ts.bgFillStyles, scanDMLFill(sc))
					continue
				}
				if section == "lnStyleLst" && sc.isLocal("ln") {
					ts.lineStyles = append(ts.lineStyles, scanDMLStroke(sc))
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				section = ""
			}
		}
	}
}

// DefaultSheetPageSetup 返回标准A4纸张、竖向、默认页边距与缩放100%的工作表页面设置
// 返回: SheetPageSetup 默认工作表页面设置
func DefaultSheetPageSetup() SheetPageSetup {
	return SheetPageSetup{
		PaperWidth:    xlsxA4WidthPt,
		PaperHeight:   xlsxA4HeightPt,
		PaperSize:     9,
		MarginTop:     xlsxDefaultMarginTBPt,
		MarginBottom:  xlsxDefaultMarginTBPt,
		MarginLeft:    xlsxDefaultMarginLRPt,
		MarginRight:   xlsxDefaultMarginLRPt,
		MarginHeader:  xlsxDefaultMarginHFPt,
		MarginFooter:  xlsxDefaultMarginHFPt,
		Scale:         100,
		ShowGridLines: true,
	}
}

// xlsxHeaderFooterIsZero 判断SheetHeaderFooter是否完全为零值
// 入参: hf 页眉页脚配置
// 返回: bool 是否完全为零值
func xlsxHeaderFooterIsZero(hf SheetHeaderFooter) bool {
	return !hf.DifferentOddEven && !hf.DifferentFirst && hf.ScaleWithDoc == nil && hf.AlignWithMargins == nil && hf.OddHeader == "" && hf.OddFooter == "" && hf.EvenHeader == "" && hf.EvenFooter == "" && hf.FirstHeader == "" && hf.FirstFooter == ""
}

// xlsxParseRepeatRows 将打印重复行区间字符串（如"1:2"或"$1:$1"）解析为零基闭区间[start,end]
// 入参: spec 1基重复行区间字符串
// 返回: int 起始0基行号, int 结束0基行号, bool 是否解析成功
func xlsxParseRepeatRows(spec string) (int, int, bool) {
	s := strings.ReplaceAll(strings.TrimSpace(spec), "$", "")
	if s == "" {
		return -1, -1, false
	}
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		s = strings.TrimSpace(s[bang+1:])
	}
	parts := strings.Split(s, ":")
	if len(parts) == 1 {
		r, err := strconv.Atoi(strings.TrimSpace(parts[0]))
		if err != nil || r < 1 || r > xlsxMaxRowIdx+1 {
			return -1, -1, false
		}
		return r - 1, r - 1, true
	}
	if len(parts) != 2 {
		return -1, -1, false
	}
	r0, err0 := strconv.Atoi(strings.TrimSpace(parts[0]))
	r1, err1 := strconv.Atoi(strings.TrimSpace(parts[1]))
	if err0 != nil || err1 != nil || r0 < 1 || r1 < 1 || r0 > xlsxMaxRowIdx+1 || r1 > xlsxMaxRowIdx+1 {
		return -1, -1, false
	}
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	return r0 - 1, r1 - 1, true
}

// xlsxFormatRepeatRows 将零基重复行闭区间格式化为标准1基行区间字符串（如"1:2"）
// 入参: start 起始0基行号, end 结束0基行号
// 返回: string 1基重复行区间字符串
func xlsxFormatRepeatRows(start, end int) string {
	if start < 0 || end < start {
		return ""
	}
	return strconv.Itoa(start+1) + ":" + strconv.Itoa(end+1)
}

// xlsxParseRepeatCols 将打印重复列区间字符串（如"A:B"或"$A:$A"）解析为零基闭区间[start,end]
// 入参: spec 列名重复区间字符串
// 返回: int 起始0基列号, int 结束0基列号, bool 是否解析成功
func xlsxParseRepeatCols(spec string) (int, int, bool) {
	s := strings.ReplaceAll(strings.TrimSpace(spec), "$", "")
	if s == "" {
		return -1, -1, false
	}
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		s = strings.TrimSpace(s[bang+1:])
	}
	parts := strings.Split(s, ":")
	if len(parts) == 1 {
		c, ok := xlsxColNameToIndex(strings.TrimSpace(parts[0]))
		if !ok || c < 0 || c > xlsxMaxColIdx {
			return -1, -1, false
		}
		return c, c, true
	}
	if len(parts) != 2 {
		return -1, -1, false
	}
	c0, ok0 := xlsxColNameToIndex(strings.TrimSpace(parts[0]))
	c1, ok1 := xlsxColNameToIndex(strings.TrimSpace(parts[1]))
	if !ok0 || !ok1 || c0 < 0 || c1 < 0 || c0 > xlsxMaxColIdx || c1 > xlsxMaxColIdx {
		return -1, -1, false
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	return c0, c1, true
}

// xlsxFormatRepeatCols 将零基重复列闭区间格式化为标准列名区间字符串（如"A:B"）
// 入参: start 起始0基列号, end 结束0基列号
// 返回: string 列名重复区间字符串
func xlsxFormatRepeatCols(start, end int) string {
	if start < 0 || end < start {
		return ""
	}
	return xlsxColIndexToName(start) + ":" + xlsxColIndexToName(end)
}

// xlsxNormalizePageSetup 规范化页面设置中的零值与默认纸张边距参数而不污染重复标题
// 入参: ps 原始工作表页面设置
// 返回: SheetPageSetup 规范化后的页面设置
func xlsxNormalizePageSetup(ps SheetPageSetup) SheetPageSetup {
	hasAnyMarginFlag := ps.hasMarginTop || ps.hasMarginBottom || ps.hasMarginLeft || ps.hasMarginRight || ps.hasMarginHeader || ps.hasMarginFooter
	isZero := ps.PaperWidth == 0 && ps.PaperHeight == 0 && ps.PaperSize == 0 && ps.Scale == 0 && ps.FitToWidth == 0 && ps.FitToHeight == 0 && !ps.FitToPage && ps.MarginTop == 0 && ps.MarginBottom == 0 && ps.MarginLeft == 0 && ps.MarginRight == 0 && !hasAnyMarginFlag && !ps.Landscape && !ps.ShowGridLines && !ps.PrintGridLines && !ps.PrintHeadings && !ps.HorizontalCentered && !ps.VerticalCentered && !ps.BlackAndWhite && !ps.Draft && !ps.UseFirstPageNumber && !ps.hasFirstPageNumber && len(ps.PrintAreas) == 0 && ps.RepeatRows == "" && ps.RepeatCols == "" && ps.PageOrder == "" && ps.CellComments == "" && ps.Errors == "" && xlsxHeaderFooterIsZero(ps.HeaderFooter)
	if isZero {
		return DefaultSheetPageSetup()
	}
	if ps.PaperWidth <= 0 || ps.PaperHeight <= 0 {
		if ps.PaperSize > 0 {
			if dims, ok := xlsxPaperSizes[ps.PaperSize]; ok {
				if ps.PaperWidth <= 0 {
					ps.PaperWidth = dims[0]
				}
				if ps.PaperHeight <= 0 {
					ps.PaperHeight = dims[1]
				}
			}
		}
		if ps.PaperWidth <= 0 {
			ps.PaperWidth = xlsxA4WidthPt
		}
		if ps.PaperHeight <= 0 {
			ps.PaperHeight = xlsxA4HeightPt
		}
	}
	if ps.MarginTop == 0 && ps.MarginBottom == 0 && ps.MarginLeft == 0 && ps.MarginRight == 0 && !ps.hasMarginTop && !ps.hasMarginBottom && !ps.hasMarginLeft && !ps.hasMarginRight {
		ps.MarginTop = xlsxDefaultMarginTBPt
		ps.MarginBottom = xlsxDefaultMarginTBPt
		ps.MarginLeft = xlsxDefaultMarginLRPt
		ps.MarginRight = xlsxDefaultMarginLRPt
	}
	if ps.MarginHeader <= 0 && !ps.hasMarginHeader {
		ps.MarginHeader = xlsxDefaultMarginHFPt
	}
	if ps.MarginFooter <= 0 && !ps.hasMarginFooter {
		ps.MarginFooter = xlsxDefaultMarginHFPt
	}
	if ps.Scale <= 0 && !ps.FitToPage && ps.FitToWidth <= 0 && ps.FitToHeight <= 0 {
		ps.Scale = 100
	}
	return ps
}

// xlsxMeasureMDW 基于Normal基准字体实测0..9最大数字像素宽度（96DPI），无字体时按字号与字族比例估算
// 入参: fonts 字体目录, family Normal基准字体族名, sizePt Normal基准字号磅值
// 返回: float64 96DPI下的最大数字宽度像素值
func xlsxMeasureMDW(fonts *fontCatalog, family string, sizePt float64) float64 {
	if sizePt <= 0 {
		sizePt = xlsxDefaultFontSizePt
	}
	if fonts != nil {
		fam := family
		if fam == "" {
			fam = "Calibri"
		}
		if face := fonts.resolveFaceWithWeight(fam, 0, false, false); face != nil {
			maxPt := 0.0
			for d := '0'; d <= '9'; d++ {
				w := fonts.measureTextWithWeight(fam, 0, false, false, sizePt, string(d))
				if w > maxPt {
					maxPt = w
				}
			}
			normReq := normalizeFontFamily(fam)
			normFace := normalizeFontFamily(face.Info.Family)
			normTypo := normalizeFontFamily(face.Info.TypographicFamily)
			exactFam := normFace == normReq || (normTypo != "" && normTypo == normReq) ||
				(normReq == "calibri" && normFace == "carlito") ||
				(normReq == "arial" && normFace == "liberationsans") ||
				(normReq == "timesnewroman" && normFace == "liberationserif") ||
				(normReq == "couriernew" && normFace == "liberationmono") ||
				(normReq == "simsun" && (normFace == "nsimsun" || normFace == "宋体" || normFace == "新宋体")) ||
				(normReq == "宋体" && (normFace == "simsun" || normFace == "nsimsun")) ||
				(normReq == "aptosnarrow" && normFace == "aptosnarrow") ||
				(normReq == "aptos" && normFace == "aptos")
			if maxPt > 0 && exactFam {
				mdw := math.Round(maxPt * 96.0 / 72.0)
				if mdw >= 1.0 {
					return mdw
				}
				return 1.0
			}
		}
	}
	ratio := 0.48
	low := strings.ToLower(strings.TrimSpace(family))
	switch {
	case strings.Contains(low, "aptos narrow") || strings.ReplaceAll(low, " ", "") == "aptosnarrow":
		ratio = 0.478
	case low == "aptos" || strings.HasPrefix(low, "aptos "):
		ratio = 0.54
	case strings.Contains(low, "simsun") || strings.Contains(low, "宋体") || strings.Contains(low, "songti"):
		ratio = 0.52
	case strings.Contains(low, "consolas") || strings.Contains(low, "courier") || strings.Contains(low, "mono"):
		ratio = 0.55
	case strings.Contains(low, "arial") || strings.Contains(low, "helvetica") || strings.Contains(low, "verdana") || strings.Contains(low, "tahoma") || strings.Contains(low, "yahei") || strings.Contains(low, "simhei"):
		ratio = 0.52
	}
	mdw := math.Round(sizePt * ratio * 96.0 / 72.0)
	if mdw < 1.0 {
		return 1.0
	}
	return mdw
}

// xlsxColWidthCharsToPt 将ECMA-376已含5px内边距的Excel字符列宽按指定MDW换算为PostScript磅值（含窄列chars<1分段公式）
// 入参: chars Excel字符单位列宽（来自<col width>或defaultColWidth）, mdw 96DPI最大数字宽度像素（<=0取默认基准）
// 返回: float64 换算后的列宽磅值
func xlsxColWidthCharsToPt(chars, mdw float64) float64 {
	if chars <= 0 {
		return 0
	}
	if mdw <= 0 {
		mdw = xlsxMeasureMDW(nil, "Calibri", xlsxDefaultFontSizePt)
	}
	var px float64
	if chars < 1.0 {
		pad := 2.0*math.Ceil(mdw/4.0) + 1.0
		px = math.Floor(chars*(mdw+pad) + 0.5)
		if px <= 0 {
			px = chars * (mdw + pad)
		}
	} else {
		px = math.Floor(((256.0*chars + math.Floor(128.0/mdw)) / 256.0) * mdw)
		if px <= 0 {
			px = chars * mdw
		}
	}
	return px * 72.0 / 96.0
}

// xlsxBaseColWidthToPt 将未含5px内边距的<sheetFormatPr baseColWidth>字符数换算为PostScript磅值
// 入参: baseChars 未含内边距的基础字符列宽, mdw 96DPI最大数字宽度像素（<=0取默认基准）
// 返回: float64 含内边距后的列宽磅值
func xlsxBaseColWidthToPt(baseChars, mdw float64) float64 {
	if baseChars <= 0 {
		return 0
	}
	if mdw <= 0 {
		mdw = xlsxMeasureMDW(nil, "Calibri", xlsxDefaultFontSizePt)
	}
	pad := 2.0*math.Ceil(mdw/4.0) + 1.0
	var px float64
	if baseChars < 1.0 {
		px = math.Floor(baseChars*(mdw+pad) + 0.5)
		if px <= 0 {
			px = baseChars * (mdw + pad)
		}
	} else {
		px = math.Floor(baseChars*mdw) + pad
	}
	return px * 72.0 / 96.0
}

// xlsxColWidthPtToChars 将PostScript磅值列宽按指定MDW反向换算为ECMA-376含5px内边距的Excel字符列宽
// 入参: pt 磅值单位列宽, mdw 96DPI最大数字宽度像素（<=0取默认基准）
// 返回: float64 换算后的Excel字符列宽
func xlsxColWidthPtToChars(pt, mdw float64) float64 {
	if pt <= 0 {
		return 0
	}
	if mdw <= 0 {
		mdw = xlsxMeasureMDW(nil, "Calibri", xlsxDefaultFontSizePt)
	}
	px := pt * 96.0 / 72.0
	return math.Trunc((px/mdw)*256.0+0.5) / 256.0
}

// ColumnIndexToName 将0基列索引(0->"A",26->"AA")转换为Excel大写列名
// 入参: col 零基列索引
// 返回: string Excel大写列名
func ColumnIndexToName(col int) string {
	return xlsxColIndexToName(col)
}

// ColumnNameToIndex 将Excel列名("A"->0,"AA"->26,"XFD"->16383)转换为0基列索引，不施加16384标准上限并防整型溢出
// 入参: name Excel列名字符串
// 返回: int 零基列索引, error 列名非法或溢出错误
func ColumnNameToIndex(name string) (int, error) {
	s := strings.TrimSpace(name)
	idx, ok := xlsxColNameToIndex(s)
	if !ok || idx < 0 {
		return 0, fmt.Errorf("%w: invalid column name %q", ErrInvalidReference, name)
	}
	return idx, nil
}

// CoordinatesToCellName 将0基行列坐标(row,col)转换为Excel单元格引用(0,0->"A1")，不施加1048576/16384标准上限，abs支持单参同时控制行列或双参(absRow,absCol)分别控制行与列绝对引用
// 入参: row 零基行号, col 零基列号, abs 可选绝对引用标志（1参同时作用于行列，2参依次为absRow、absCol）
// 返回: string Excel单元格A1引用, error 坐标非法或溢出错误
func CoordinatesToCellName(row, col int, abs ...bool) (string, error) {
	const maxInt = int(^uint(0) >> 1)
	if row < 0 || row >= maxInt {
		return "", fmt.Errorf("%w: row index %d out of range", ErrOutOfRange, row)
	}
	if col < 0 || col >= maxInt {
		return "", fmt.Errorf("%w: column index %d out of range", ErrOutOfRange, col)
	}
	absRow, absCol := false, false
	if len(abs) == 1 {
		absRow = abs[0]
		absCol = abs[0]
	} else if len(abs) >= 2 {
		absRow = abs[0]
		absCol = abs[1]
	}
	var sb strings.Builder
	if absCol {
		sb.WriteByte('$')
	}
	sb.WriteString(xlsxColIndexToName(col))
	if absRow {
		sb.WriteByte('$')
	}
	sb.WriteString(strconv.Itoa(row + 1))
	return sb.String(), nil
}

// CellNameToCoordinates 将Excel单元格引用(如"A1"或"$B$12")解析为0基行列坐标(row,col)，不施加1048576/16384标准上限并校验语法与防整型溢出
// 入参: ref Excel单元格A1引用
// 返回: int 零基行号, int 零基列号, error 引用格式非法或溢出错误
func CellNameToCoordinates(ref string) (int, int, error) {
	r, c, code := xlsxParseCellRefCode(ref)
	switch code {
	case 0:
		return r, c, nil
	case 1:
		return 0, 0, fmt.Errorf("%w: empty cell reference", ErrInvalidReference)
	case 2:
		return 0, 0, fmt.Errorf("%w: column overflow in %q", ErrInvalidReference, ref)
	case 3:
		return 0, 0, fmt.Errorf("%w: row overflow in %q", ErrInvalidReference, ref)
	default:
		return 0, 0, fmt.Errorf("%w: invalid cell reference %q", ErrInvalidReference, ref)
	}
}

// xlsxColNameToIndex 将Excel列名（如A、Z、AA）转换为零基列索引
// 入参: name Excel列名字符串
// 返回: int 零基列索引, bool 是否解析成功
func xlsxColNameToIndex(name string) (int, bool) {
	if name == "" {
		return 0, false
	}
	const maxInt = int(^uint(0) >> 1)
	col := 0
	for i := 0; i < len(name); i++ {
		c := name[i]
		if c >= 'a' && c <= 'z' {
			c -= 'a' - 'A'
		}
		if c < 'A' || c > 'Z' {
			return 0, false
		}
		d := int(c - 'A' + 1)
		if col > (maxInt-d)/26 {
			return 0, false
		}
		col = col*26 + d
	}
	return col - 1, true
}

// xlsxColIndexToName 将零基列索引转换为Excel大写列名
// 入参: col 零基列索引
// 返回: string Excel大写列名
func xlsxColIndexToName(col int) string {
	if col < 0 {
		return "A"
	}
	var buf [16]byte
	pos := len(buf)
	n := uint64(col) + 1
	for n > 0 {
		n--
		pos--
		buf[pos] = byte('A' + n%26)
		n /= 26
	}
	return string(buf[pos:])
}

// xlsxFormatCellRef 将零基行列索引格式化为Excel单元格坐标引用（如A1）
// 入参: row 零基行号, col 零基列号
// 返回: string Excel单元格A1引用
func xlsxFormatCellRef(row, col int) string {
	return xlsxColIndexToName(col) + strconv.Itoa(row+1)
}

// xlsxFormatRangeRef 将零基CellRange格式化为A1或A1:C5区域字符串
// 入参: m 零基矩形区域
// 返回: string 区域A1引用字符串
func xlsxFormatRangeRef(m CellRange) string {
	sr, sc := max(0, m.StartRow), max(0, m.StartCol)
	er, ec := max(sr, m.EndRow), max(sc, m.EndCol)
	if sr == er && sc == ec {
		return xlsxFormatCellRef(sr, sc)
	}
	return xlsxFormatCellRef(sr, sc) + ":" + xlsxFormatCellRef(er, ec)
}

// ParseRangeRef 将Excel单元格区域引用（如"A1"、"A1:C5"或"Sheet1!$B$2:$D$10"）解析为规范化零基起止行列坐标，不施加1048576/16384标准上限
// 入参: ref 区域或单格引用字符串
// 返回: int 起始零基行号, int 起始零基列号, int 结束零基行号, int 结束零基列号, error 非法引用错误
func ParseRangeRef(ref string) (startRow, startCol, endRow, endCol int, err error) {
	s := strings.TrimSpace(ref)
	if s == "" {
		return 0, 0, 0, 0, fmt.Errorf("%w: empty range reference", ErrInvalidReference)
	}
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		s = strings.TrimSpace(s[bang+1:])
	}
	parts := strings.Split(s, ":")
	if len(parts) == 1 {
		r, c, perr := CellNameToCoordinates(parts[0])
		if perr != nil {
			return 0, 0, 0, 0, perr
		}
		return r, c, r, c, nil
	}
	if len(parts) != 2 {
		return 0, 0, 0, 0, fmt.Errorf("%w: %q", ErrInvalidReference, ref)
	}
	if c0, ok0 := xlsxParseColOnlyRef(parts[0]); ok0 {
		if c1, ok1 := xlsxParseColOnlyRef(parts[1]); ok1 {
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			return 0, c0, xlsxMaxRowIdx, c1, nil
		}
	}
	if r0, ok0 := xlsxParseRowOnlyRef(parts[0]); ok0 {
		if r1, ok1 := xlsxParseRowOnlyRef(parts[1]); ok1 {
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			return r0, 0, r1, xlsxMaxColIdx, nil
		}
	}
	r0, c0, err0 := CellNameToCoordinates(parts[0])
	if err0 != nil {
		return 0, 0, 0, 0, err0
	}
	r1, c1, err1 := CellNameToCoordinates(parts[1])
	if err1 != nil {
		return 0, 0, 0, 0, err1
	}
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	return r0, c0, r1, c1, nil
}

// xlsxParseColOnlyRef 解析纯列引用（如A或$F）为零基列号
// 入参: ref 纯列引用字符串
// 返回: int 零基列号, bool 是否解析成功
func xlsxParseColOnlyRef(ref string) (int, bool) {
	s := strings.TrimSpace(ref)
	if strings.HasPrefix(s, "$") {
		s = s[1:]
	}
	if s == "" {
		return 0, false
	}
	return xlsxColNameToIndex(s)
}

// xlsxParseRowOnlyRef 解析纯行引用（如1或$50）为零基行号
// 入参: ref 纯行引用字符串
// 返回: int 零基行号, bool 是否解析成功
func xlsxParseRowOnlyRef(ref string) (int, bool) {
	s := strings.TrimSpace(ref)
	if strings.HasPrefix(s, "$") {
		s = s[1:]
	}
	if s == "" || s[0] == '0' {
		return 0, false
	}
	const maxInt = int(^uint(0) >> 1)
	rowVal := 0
	for i := 0; i < len(s); i++ {
		c := s[i]
		if c < '0' || c > '9' {
			return 0, false
		}
		d := int(c - '0')
		if rowVal > (maxInt-d)/10 {
			return 0, false
		}
		rowVal = rowVal*10 + d
	}
	if rowVal <= 0 {
		return 0, false
	}
	return rowVal - 1, true
}

// xlsxParseCellRefCode 零分配解析Excel单元格A1引用并返回错误码（0成功、1空引用、2列溢出、3行溢出、4语法错误）
// 入参: ref Excel单元格A1引用
// 返回: int 零基行号, int 零基列号, uint8 错误码
func xlsxParseCellRefCode(ref string) (int, int, uint8) {
	s := strings.TrimSpace(ref)
	if s == "" {
		return 0, 0, 1
	}
	const maxInt = int(^uint(0) >> 1)
	i := 0
	if s[i] == '$' {
		i++
	}
	colStart := i
	colVal := 0
	for i < len(s) {
		c := s[i]
		if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') {
			if c >= 'a' && c <= 'z' {
				c -= 'a' - 'A'
			}
			d := int(c - 'A' + 1)
			if colVal > (maxInt-d)/26 {
				return 0, 0, 2
			}
			colVal = colVal*26 + d
			i++
			continue
		}
		break
	}
	if i == colStart || i >= len(s) {
		return 0, 0, 4
	}
	if s[i] == '$' {
		i++
	}
	rowStart := i
	if i >= len(s) || s[i] == '0' {
		return 0, 0, 4
	}
	rowVal := 0
	for i < len(s) {
		c := s[i]
		if c >= '0' && c <= '9' {
			d := int(c - '0')
			if rowVal > (maxInt-d)/10 {
				return 0, 0, 3
			}
			rowVal = rowVal*10 + d
			i++
			continue
		}
		return 0, 0, 4
	}
	if i == rowStart || rowVal <= 0 || colVal <= 0 {
		return 0, 0, 4
	}
	return rowVal - 1, colVal - 1, 0
}

// xlsxParseCellRef 将Excel单元格引用（如$B$12或A1）零分配解析为零基行列坐标
// 入参: ref Excel单元格A1引用
// 返回: int 零基行号, int 零基列号, bool 是否解析成功
func xlsxParseCellRef(ref string) (int, int, bool) {
	r, c, code := xlsxParseCellRefCode(ref)
	if code != 0 {
		return 0, 0, false
	}
	return r, c, true
}

// xlsxParseRangeRef 解析单个A1:C5或单格A1区域引用为零基CellRange
// 入参: ref 区域或单格引用字符串
// 返回: CellRange 零基矩形区域, bool 是否解析成功
func xlsxParseRangeRef(ref string) (CellRange, bool) {
	s := strings.TrimSpace(ref)
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		s = s[bang+1:]
	}
	parts := strings.Split(s, ":")
	if len(parts) == 1 {
		r, c, ok := xlsxParseCellRef(parts[0])
		if !ok {
			return CellRange{}, false
		}
		return CellRange{StartRow: r, StartCol: c, EndRow: r, EndCol: c}, true
	}
	if len(parts) != 2 {
		return CellRange{}, false
	}
	if c0, ok0 := xlsxParseColOnlyRef(parts[0]); ok0 {
		if c1, ok1 := xlsxParseColOnlyRef(parts[1]); ok1 {
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			return CellRange{StartRow: 0, StartCol: c0, EndRow: xlsxMaxRowIdx, EndCol: c1}, true
		}
	}
	if r0, ok0 := xlsxParseRowOnlyRef(parts[0]); ok0 {
		if r1, ok1 := xlsxParseRowOnlyRef(parts[1]); ok1 {
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			return CellRange{StartRow: r0, StartCol: 0, EndRow: r1, EndCol: xlsxMaxColIdx}, true
		}
	}
	r0, c0, ok0 := xlsxParseCellRef(parts[0])
	r1, c1, ok1 := xlsxParseCellRef(parts[1])
	if !ok0 || !ok1 {
		return CellRange{}, false
	}
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	return CellRange{StartRow: r0, StartCol: c0, EndRow: r1, EndCol: c1}, true
}

// xlsxParseSqRef 解析空白分隔的多个区域引用字符串为CellRange切片
// 入参: sqref 空白分隔的区域引用列表
// 返回: []CellRange 解析得到的零基区域切片
func xlsxParseSqRef(sqref string) []CellRange {
	var out []CellRange
	for _, field := range strings.Fields(sqref) {
		if m, ok := xlsxParseRangeRef(field); ok {
			out = append(out, m)
		}
	}
	return out
}

// xlsxSplitFormulaList 按顶层逗号分割工作簿定义名称公式并保留带引号表名内逗号
// 入参: s 逗号分隔的公式列表字符串
// 返回: []string 切分后的子项字符串切片
func xlsxSplitFormulaList(s string) []string {
	var out []string
	inQuote := false
	start := 0
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '\'':
			inQuote = !inQuote
		case ',':
			if !inQuote {
				part := strings.TrimSpace(s[start:i])
				if part != "" {
					out = append(out, part)
				}
				start = i + 1
			}
		}
	}
	if tail := strings.TrimSpace(s[start:]); tail != "" {
		out = append(out, tail)
	}
	return out
}

// xlsxUnquoteSheetName 去除工作表引用前缀单引号并还原双单引号转义
// 入参: s 原始工作表名引用
// 返回: string 去除引号并反转义后的工作表名
func xlsxUnquoteSheetName(s string) string {
	s = strings.TrimSpace(s)
	if len(s) >= 2 && s[0] == '\'' && s[len(s)-1] == '\'' {
		s = strings.ReplaceAll(s[1:len(s)-1], "''", "'")
	}
	return s
}

// xlsxQuoteSheetName 在工作表名含空白或特殊符号时按Excel规则加单引号转义
// 入参: name 原始工作表名称
// 返回: string 必要时带单引号转义的工作表名
func xlsxQuoteSheetName(name string) string {
	escaped := strings.ReplaceAll(name, "'", "''")
	return "'" + escaped + "'"
}

// xlsxParsePrintTitles 从_xlnm.Print_Titles公式提取1基重复行区间与列名重复列区间字符串
// 入参: formula 打印标题定义名称公式
// 返回: string 1基重复行区间字符串, string 列名重复列区间字符串
func xlsxParsePrintTitles(formula string) (repRows, repCols string) {
	for _, seg := range xlsxSplitFormulaList(formula) {
		body := seg
		if bang := strings.LastIndexByte(body, '!'); bang >= 0 {
			body = body[bang+1:]
		}
		if r0, r1, ok := xlsxParseRepeatRows(body); ok {
			repRows = xlsxFormatRepeatRows(r0, r1)
			continue
		}
		if c0, c1, ok := xlsxParseRepeatCols(body); ok {
			repCols = xlsxFormatRepeatCols(c0, c1)
		}
	}
	return repRows, repCols
}

// xlsxApplyTint 按ECMA-376第18.8.19节规范对颜色亮度施加Excel tint深浅修饰
// 入参: c 原始RGBA颜色, tint 明暗修饰系数(-1..1)
// 返回: gfxgo.Color 施加tint修饰后的颜色
func xlsxApplyTint(c gfxgo.Color, tint float64) gfxgo.Color {
	if !isFiniteFloat(tint) || math.Abs(tint) < 1e-9 {
		return c
	}
	if tint < -1 {
		tint = -1
	} else if tint > 1 {
		tint = 1
	}
	h, s, l := srgbToHSL(float64(c.R), float64(c.G), float64(c.B))
	if tint < 0 {
		l = l * (1.0 + tint)
	} else {
		l = l*(1.0-tint) + tint
	}
	r, g, b := hslToSRGB(h, s, clamp01(l))
	return gfxgo.Color{R: float32(r), G: float32(g), B: float32(b), A: c.A}
}

// xlsxScanColorAttrWithTheme 解析SpreadsheetML颜色元素并同时返回可选主题槽位引用信息
// 入参: sc XML扫描器, theme 主题配色数据, defaultAuto 自动颜色回退值, pal 64色索引调色板
// 返回: *gfxgo.Color 解析得到的颜色指针, *CellThemeColor 原始主题槽位与色调偏移指针
func xlsxScanColorAttrWithTheme(sc *xmlScanner, theme *themeData, defaultAuto *gfxgo.Color, pal *[64][3]uint8) (*gfxgo.Color, *CellThemeColor) {
	clr := xlsxScanColorAttrWithPalette(sc, theme, defaultAuto, pal)
	if themeIdx, ok := parseIntBytes(attrOrEmpty(sc, "theme")); ok && themeIdx >= 0 && int(themeIdx) < len(xlsxThemeSlots) {
		tint := 0.0
		if tv, tok := parseFloatBytes(attrOrEmpty(sc, "tint")); tok && isFiniteFloat(tv) {
			tint = tv
		}
		return clr, &CellThemeColor{Theme: int(themeIdx), Tint: tint}
	}
	return clr, nil
}

// xlsxScanColorAttrWithPalette 解析SpreadsheetML颜色元素（支持rgb、theme、自定义indexed与tint修饰）
// 入参: sc XML扫描器, theme 主题配色数据, defaultAuto 自动颜色回退值, pal 64色索引调色板
// 返回: *gfxgo.Color 解析得到的颜色指针
func xlsxScanColorAttrWithPalette(sc *xmlScanner, theme *themeData, defaultAuto *gfxgo.Color, pal *[64][3]uint8) *gfxgo.Color {
	if pal == nil {
		pal = &xlsxIndexedColors
	}
	if rgbStr, ok := sc.attrString("rgb"); ok && rgbStr != "" {
		if c, cok := parseHexRGB(rgbStr); cok {
			if c.A == 0 && len(strings.TrimSpace(rgbStr)) == 8 && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(rgbStr)), "00") {
				c.A = 1
			}
			if tint, tok := parseFloatBytes(attrOrEmpty(sc, "tint")); tok {
				c = xlsxApplyTint(c, tint)
			}
			return &c
		}
	}
	if themeIdx, ok := parseIntBytes(attrOrEmpty(sc, "theme")); ok && themeIdx >= 0 && int(themeIdx) < len(xlsxThemeSlots) {
		th := theme
		if th == nil {
			th = builtinDefaultTheme
		}
		slot := xlsxThemeSlots[themeIdx]
		if c, cok := th.Colors[slot]; cok {
			if tint, tok := parseFloatBytes(attrOrEmpty(sc, "tint")); tok {
				c = xlsxApplyTint(c, tint)
			}
			return &c
		}
	}
	if idxVal, ok := parseIntBytes(attrOrEmpty(sc, "indexed")); ok {
		var c gfxgo.Color
		has := false
		if idxVal >= 0 && int(idxVal) < len(*pal) {
			rgb := (*pal)[idxVal]
			c = rgb8Color(rgb[0], rgb[1], rgb[2])
			has = true
		} else if idxVal == 64 {
			c = gfxgo.Black
			has = true
		} else if idxVal == 65 {
			c = gfxgo.White
			has = true
		}
		if has {
			if tint, tok := parseFloatBytes(attrOrEmpty(sc, "tint")); tok {
				c = xlsxApplyTint(c, tint)
			}
			return &c
		}
	}
	if autoStr, ok := sc.attrString("auto"); ok && parseXMLBoolAttr(autoStr) && defaultAuto != nil {
		cp := *defaultAuto
		return &cp
	}
	return nil
}

// xlsxScanRichRunPr 扫描<rPr>富文本片段样式属性并返回CellRichRun模板
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: CellRichRun 富文本片段样式模板
func xlsxScanRichRunPr(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) CellRichRun {
	run := CellRichRun{hasRPr: true}
	if sc.kind != xmlStart {
		return run
	}
	black := gfxgo.Black
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "rFont", "name":
					run.FontFamily = sc.attrValue("val")
				case "scheme":
					run.FontScheme = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "sz":
					if sz, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && sz > 0 {
						run.FontSize = sz
					}
				case "b":
					v, has := sc.attrString("val")
					run.Bold = !has || parseXMLBoolAttr(v)
				case "i":
					v, has := sc.attrString("val")
					run.Italic = !has || parseXMLBoolAttr(v)
				case "u":
					v, has := sc.attrString("val")
					if !has {
						run.Underline = true
						run.UnderlineStyle = "single"
					} else if !strings.EqualFold(v, "none") {
						run.Underline = true
						run.UnderlineStyle = v
					}
				case "strike":
					v, has := sc.attrString("val")
					run.Strikeout = !has || parseXMLBoolAttr(v)
				case "vertAlign":
					run.VertAlign = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "color":
					run.Color, run.ThemeColor = xlsxScanColorAttrWithTheme(sc, theme, &black, pal)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return run
}

// xlsxScanRichStringBlock 扫描<si>、<is>或<text>容器内的纯文本、多段富文本片段与<rPh>注音读音文本并解码ST_Xstring
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: string 拼接后的纯文本, []CellRichRun 富文本片段切片, string 拼接后的拼音读音文本
func xlsxScanRichStringBlock(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) (string, []CellRichRun, string) {
	if sc.kind != xmlStart {
		return "", nil, ""
	}
	var sb strings.Builder
	var runText strings.Builder
	var phText strings.Builder
	var runs []CellRichRun
	var curRun CellRichRun
	inRun := false
	inRPh := false
	hasRunTag := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "rPh":
				if depth == 1 && sc.kind == xmlStart {
					inRPh = true
					depth++
				}
				continue
			case "r":
				if depth == 1 {
					hasRunTag = true
					curRun = CellRichRun{inheritBase: true}
					runText.Reset()
					if sc.kind == xmlStart {
						inRun = true
						depth++
					}
					continue
				}
			case "rPr":
				if inRun && depth == 2 {
					if sc.kind == xmlStart {
						curRun = xlsxScanRichRunPr(sc, theme, pal)
					} else {
						curRun = CellRichRun{hasRPr: true}
					}
					continue
				}
			case "t":
				if sc.kind == xmlStart {
					txt := decodeXString(sc.readElementText())
					if inRPh {
						phText.WriteString(txt)
					} else {
						sb.WriteString(txt)
						if inRun {
							runText.WriteString(txt)
						}
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 && inRun {
				curRun.Text = runText.String()
				runs = append(runs, curRun)
				inRun = false
			}
			if depth == 1 && inRPh {
				inRPh = false
			}
		}
	}
	if !hasRunTag {
		runs = nil
	}
	return sb.String(), runs, phText.String()
}

// xlsxParseSharedStrings 高速流式解析xl/sharedStrings.xml支持多段富文本片段、ST_Xstring解码与rPh注音读音提取
// 入参: data sharedStrings.xml原始字节, theme 主题配色数据, pal 64色索引调色板
// 返回: []xlsxSharedStringItem 共享字符串条目切片
func xlsxParseSharedStrings(data []byte, theme *themeData, pal *[64][3]uint8) []xlsxSharedStringItem {
	if len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	var out []xlsxSharedStringItem
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "sst":
			if capHint, ok := parseIntBytes(attrOrEmpty(sc, "uniqueCount")); ok && capHint > 0 {
				if capHint > 65536 {
					capHint = 65536
				}
				out = make([]xlsxSharedStringItem, 0, int(capHint))
			}
		case "si":
			if sc.kind == xmlSelfClose {
				out = append(out, xlsxSharedStringItem{})
			} else {
				txt, runs, ph := xlsxScanRichStringBlock(sc, theme, pal)
				out = append(out, xlsxSharedStringItem{text: txt, runs: runs, phonetic: ph})
			}
		}
	}
	return out
}

// xlsxParseStyles 解析xl/styles.xml中的自定义调色板、数字格式、字体、渐变/图案填充、边框、dxfs、表样式与cellXfs
// 入参: data styles.xml原始字节, theme 主题配色数据
// 返回: *xlsxStyles 解析完成的样式表对象
func xlsxParseStyles(data []byte, theme *themeData) *xlsxStyles {
	st := &xlsxStyles{
		palette:     xlsxIndexedColors,
		numFmts:     make(map[int]string, len(xlsxBuiltinNumFmts)),
		tableStyles: make(map[string]xlsxTableStyleDef),
	}
	for k, v := range xlsxBuiltinNumFmts {
		st.numFmts[k] = v
	}
	if len(data) == 0 {
		return st
	}
	preSc := newXMLScanner(data)
	inIndexed := false
	palIdx := 0
	for preSc.next() {
		switch preSc.kind {
		case xmlStart, xmlSelfClose:
			if preSc.isLocal("indexedColors") && preSc.kind == xmlStart {
				inIndexed = true
				palIdx = 0
			} else if inIndexed && preSc.isLocal("rgbColor") && palIdx < 64 {
				st.hasIndexedColors = true
				if c, ok := parseHexRGB(preSc.attrValue("rgb")); ok {
					st.palette[palIdx] = [3]uint8{
						uint8(math.Round(clamp01(float64(c.R)) * 255)),
						uint8(math.Round(clamp01(float64(c.G)) * 255)),
						uint8(math.Round(clamp01(float64(c.B)) * 255)),
					}
				}
				palIdx++
			}
		case xmlEnd:
			if preSc.isLocal("indexedColors") {
				inIndexed = false
			}
		}
	}
	sc := newXMLScanner(data)
	section := ""
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles":
				if sc.kind == xmlStart {
					section = string(sc.local)
				}
			case "numFmt":
				if section == "numFmts" {
					if id, ok := parseIntBytes(attrOrEmpty(sc, "numFmtId")); ok {
						st.numFmts[int(id)] = decodeXString(sc.attrValue("formatCode"))
					}
				}
			case "font":
				if section == "fonts" {
					st.fonts = append(st.fonts, xlsxScanFont(sc, theme, &st.palette))
				}
			case "fill":
				if section == "fills" {
					st.fills = append(st.fills, xlsxScanFill(sc, theme, &st.palette))
				}
			case "border":
				if section == "borders" {
					st.borders = append(st.borders, xlsxScanBorder(sc, theme, &st.palette))
				}
			case "xf":
				if section == "cellStyleXfs" {
					st.cellStyleXfs = append(st.cellStyleXfs, xlsxScanXf(sc))
				} else if section == "cellXfs" {
					st.cellXfs = append(st.cellXfs, xlsxScanXf(sc))
				}
			case "cellStyle":
				if section == "cellStyles" {
					ns := xlsxNamedStyleEntry{
						name:   decodeXString(sc.attrValue("name")),
						hidden: parseXMLBoolAttr(sc.attrValue("hidden")),
					}
					if xfID, ok := parseIntBytes(attrOrEmpty(sc, "xfId")); ok && xfID >= 0 {
						ns.xfID = int(xfID)
					}
					if bid, ok := parseIntBytes(attrOrEmpty(sc, "builtinId")); ok && bid >= 0 {
						ns.builtinID = int(bid)
						ns.hasBuiltinID = true
					}
					if ol, ok := parseIntBytes(attrOrEmpty(sc, "iLevel")); ok && ol > 0 {
						ns.outlineLevel = int(ol)
					}
					if ns.name != "" {
						st.cellStyles = append(st.cellStyles, ns)
					}
				}
			case "dxf":
				if section == "dxfs" {
					st.dxfs = append(st.dxfs, xlsxScanDxf(sc, theme, &st.palette))
				}
			case "tableStyle":
				if section == "tableStyles" {
					tsd := xlsxScanTableStyleDef(sc)
					if tsd.name != "" {
						st.tableStyles[strings.ToLower(tsd.name)] = tsd
					}
				}
			}
		case xmlEnd:
			if string(sc.local) == section {
				section = ""
			}
		}
	}
	st.resolved = make([]*CellStyle, len(st.cellXfs))
	st.resolvedNumID = make([]int, len(st.cellXfs))
	for i := range st.cellXfs {
		cs, numID := st.materializeXf(i, theme)
		st.resolved[i] = cs
		st.resolvedNumID[i] = numID
	}
	return st
}

// xlsxScanFont 从<font>节点扫描字体名、主题方案、字号、粗斜体、下划线样式、删除线、上下标与颜色
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: xlsxFontDef 字体定义条目
func xlsxScanFont(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) xlsxFontDef {
	var f xlsxFontDef
	if sc.kind != xmlStart {
		return f
	}
	black := gfxgo.Black
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "name":
					f.name = sc.attrValue("val")
				case "scheme":
					f.scheme = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "sz":
					if sz, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && sz > 0 {
						f.size = sz
					}
				case "b":
					v, has := sc.attrString("val")
					f.bold = !has || parseXMLBoolAttr(v)
				case "i":
					v, has := sc.attrString("val")
					f.italic = !has || parseXMLBoolAttr(v)
				case "u":
					v, has := sc.attrString("val")
					if !has {
						f.underline = true
						f.underlineStyle = "single"
					} else if !strings.EqualFold(v, "none") {
						f.underline = true
						f.underlineStyle = v
					}
				case "strike":
					v, has := sc.attrString("val")
					f.strikeout = !has || parseXMLBoolAttr(v)
				case "vertAlign":
					f.vertAlign = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "color":
					if autoStr, hasAuto := sc.attrString("auto"); hasAuto && parseXMLBoolAttr(autoStr) && attrOrEmpty(sc, "rgb") == nil && attrOrEmpty(sc, "theme") == nil && attrOrEmpty(sc, "indexed") == nil {
						f.hasAutoColor = true
					}
					f.color, f.themeColor = xlsxScanColorAttrWithTheme(sc, theme, &black, pal)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if f.name == "" && f.scheme != "" && theme != nil {
		if f.scheme == "major" {
			f.name = theme.resolveThemeFontForLang("+mj-lt", "latin")
		} else if f.scheme == "minor" {
			f.name = theme.resolveThemeFontForLang("+mn-lt", "latin")
		}
	}
	return f
}

// xlsxScanFill 从<fill>节点完整扫描纯色、17种图案填充与线性/路径渐变填充
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: xlsxFillDef 填充定义条目
func xlsxScanFill(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) xlsxFillDef {
	var f xlsxFillDef
	if sc.kind != xmlStart {
		return f
	}
	var grad *CellGradientFill
	curStopPos := 0.0
	inStop := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "patternFill":
				f.pattern = sc.attrValue("patternType")
			case "fgColor":
				f.fg, f.fgThemeClr = xlsxScanColorAttrWithTheme(sc, theme, nil, pal)
			case "bgColor":
				f.bg = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
			case "gradientFill":
				g := &CellGradientFill{Type: "linear"}
				if gt := strings.ToLower(strings.TrimSpace(sc.attrValue("type"))); gt != "" {
					g.Type = gt
				}
				if deg, ok := parseFloatBytes(attrOrEmpty(sc, "degree")); ok {
					g.Degree = deg
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "left")); ok {
					g.Left = v
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "right")); ok {
					g.Right = v
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "top")); ok {
					g.Top = v
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "bottom")); ok {
					g.Bottom = v
				}
				grad = g
			case "stop":
				curStopPos = 0
				if p, ok := parseFloatBytes(attrOrEmpty(sc, "position")); ok {
					curStopPos = clamp01(p)
				}
				inStop = sc.kind == xmlStart
			case "color":
				if grad != nil && inStop {
					if c := xlsxScanColorAttrWithPalette(sc, theme, nil, pal); c != nil {
						grad.Stops = append(grad.Stops, CellGradientStop{Position: curStopPos, Color: *c})
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if sc.isLocal("stop") {
				inStop = false
			}
			depth--
		}
	}
	if grad != nil && len(grad.Stops) > 0 {
		sort.SliceStable(grad.Stops, func(i, j int) bool {
			return grad.Stops[i].Position < grad.Stops[j].Position
		})
		f.grad = grad
	}
	return f
}

// xlsxScanBorder 从<border>节点扫描上右下左四边与对角斜线边框
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: xlsxBorderDef 边框定义条目
func xlsxScanBorder(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) xlsxBorderDef {
	var b xlsxBorderDef
	b.diagUp = parseXMLBoolAttr(sc.attrValue("diagonalUp"))
	b.diagDown = parseXMLBoolAttr(sc.attrValue("diagonalDown"))
	if sc.kind != xmlStart {
		return b
	}
	black := gfxgo.Black
	depth := 1
	curSide := -1
	inDiag := false
	inInsideH := false
	inInsideV := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				loc := string(sc.local)
				if loc == "diagonal" {
					style := sc.attrValue("style")
					if style != "" && !strings.EqualFold(style, "none") {
						c := gfxgo.Black
						b.diagonal = &CellBorder{Style: style, Color: &c}
						if sc.kind == xmlStart {
							inDiag = true
						}
					}
				} else if loc == "horizontal" {
					style := sc.attrValue("style")
					if style != "" && !strings.EqualFold(style, "none") {
						c := gfxgo.Black
						b.insideH = &CellBorder{Style: style, Color: &c}
						if sc.kind == xmlStart {
							inInsideH = true
						}
					}
				} else if loc == "vertical" {
					style := sc.attrValue("style")
					if style != "" && !strings.EqualFold(style, "none") {
						c := gfxgo.Black
						b.insideV = &CellBorder{Style: style, Color: &c}
						if sc.kind == xmlStart {
							inInsideV = true
						}
					}
				} else {
					sideIdx := -1
					switch loc {
					case "top":
						sideIdx = 0
					case "right":
						sideIdx = 1
					case "bottom":
						sideIdx = 2
					case "left":
						sideIdx = 3
					}
					if sideIdx >= 0 {
						style := sc.attrValue("style")
						if style != "" && !strings.EqualFold(style, "none") {
							c := gfxgo.Black
							b.sides[sideIdx] = &CellBorder{Style: style, Color: &c}
							if sc.kind == xmlStart {
								curSide = sideIdx
							}
						}
					}
				}
			} else if depth == 2 && sc.isLocal("color") {
				if curSide >= 0 {
					c, tc := xlsxScanColorAttrWithTheme(sc, theme, &black, pal)
					if c != nil {
						b.sides[curSide].Color = c
					}
					if tc != nil {
						b.sides[curSide].ThemeColor = tc
					}
				} else if inDiag && b.diagonal != nil {
					c, tc := xlsxScanColorAttrWithTheme(sc, theme, &black, pal)
					if c != nil {
						b.diagonal.Color = c
					}
					if tc != nil {
						b.diagonal.ThemeColor = tc
					}
				} else if inInsideH && b.insideH != nil {
					c, tc := xlsxScanColorAttrWithTheme(sc, theme, &black, pal)
					if c != nil {
						b.insideH.Color = c
					}
					if tc != nil {
						b.insideH.ThemeColor = tc
					}
				} else if inInsideV && b.insideV != nil {
					c, tc := xlsxScanColorAttrWithTheme(sc, theme, &black, pal)
					if c != nil {
						b.insideV.Color = c
					}
					if tc != nil {
						b.insideV.ThemeColor = tc
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth == 2 {
				curSide = -1
				inDiag = false
				inInsideH = false
				inInsideV = false
			}
			depth--
		}
	}
	return b
}

// xlsxScanXf 从<xf>节点扫描格式、字体、填充、边框索引、显式应用标志与完整对齐旋转缩进属性
// 入参: sc XML扫描器
// 返回: xlsxXfDef 单元格格式组合条目
func xlsxScanXf(sc *xmlScanner) xlsxXfDef {
	x := xlsxXfDef{
		applyNum:  true,
		applyFont: true,
		applyFill: true,
		applyBdr:  true,
		applyAln:  true,
		applyProt: true,
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "numFmtId")); ok {
		x.numFmtID = int(v)
		x.hasNumID = true
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "fontId")); ok {
		x.fontID = int(v)
		x.hasFontID = true
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "fillId")); ok {
		x.fillID = int(v)
		x.hasFillID = true
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "borderId")); ok {
		x.borderID = int(v)
		x.hasBdrID = true
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "xfId")); ok {
		x.xfID = int(v)
	}
	if s, ok := sc.attrString("applyNumberFormat"); ok {
		x.hasApplyNum = true
		x.applyNum = parseXMLBoolAttr(s)
	}
	if s, ok := sc.attrString("applyFont"); ok {
		x.hasApplyFont = true
		x.applyFont = parseXMLBoolAttr(s)
	}
	if s, ok := sc.attrString("applyFill"); ok {
		x.hasApplyFill = true
		x.applyFill = parseXMLBoolAttr(s)
	}
	if s, ok := sc.attrString("applyBorder"); ok {
		x.hasApplyBdr = true
		x.applyBdr = parseXMLBoolAttr(s)
	}
	if s, ok := sc.attrString("applyAlignment"); ok {
		x.hasApplyAln = true
		x.applyAln = parseXMLBoolAttr(s)
	}
	if s, ok := sc.attrString("applyProtection"); ok {
		x.hasApplyProt = true
		x.applyProt = parseXMLBoolAttr(s)
	}
	if sc.kind != xmlStart {
		return x
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("alignment") {
				x.hasAlignEl = true
				if v, ok := sc.attrString("horizontal"); ok {
					x.hasHAlign = true
					x.hAlign = v
				}
				if v, ok := sc.attrString("vertical"); ok {
					x.hasVAlign = true
					x.vAlign = v
				}
				if v, ok := sc.attrString("wrapText"); ok {
					x.hasWrapText = true
					x.wrapText = parseXMLBoolAttr(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "textRotation")); ok {
					x.hasTextRot = true
					x.textRot = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "indent")); ok && v >= 0 {
					x.hasIndent = true
					x.indent = int(v)
				}
				if v, ok := sc.attrString("shrinkToFit"); ok {
					x.hasShrinkToFit = true
					x.shrinkToFit = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("justifyLastLine"); ok {
					x.hasJustifyLastLine = true
					x.justifyLastLine = parseXMLBoolAttr(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "readingOrder")); ok {
					x.hasReadingOrd = true
					x.readingOrder = int(v)
				}
			} else if depth == 1 && sc.isLocal("protection") {
				x.hasProtEl = true
				if v, ok := sc.attrString("locked"); ok {
					x.hasLocked = true
					x.locked = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("hidden"); ok {
					x.hasHidden = true
					x.hidden = parseXMLBoolAttr(v)
				}
			} else if sc.isLocal("xfControls") || sc.isLocal("cellControl") || sc.isLocal("featurePropertyBag") {
				if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && v >= 0 {
					x.hasFeatureBag = true
					x.featureBagID = int(v)
				} else if v, ok := parseIntBytes(attrOrEmpty(sc, "bagId")); ok && v >= 0 {
					x.hasFeatureBag = true
					x.featureBagID = int(v)
				} else if v, ok := parseIntBytes(attrOrEmpty(sc, "featurePropertyBagId")); ok && v >= 0 {
					x.hasFeatureBag = true
					x.featureBagID = int(v)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return x
}

// xlsxScanDxf 从<dxf>节点扫描差分样式（字体、填充、边框与数字格式）
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: ConditionalFormatStyle 差分格式样式
func xlsxScanDxf(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) ConditionalFormatStyle {
	var dxf ConditionalFormatStyle
	if sc.kind != xmlStart {
		return dxf
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "font":
					if sc.kind == xmlStart {
						xlsxScanDxfFont(sc, theme, pal, &dxf)
						continue
					}
				case "fill":
					if sc.kind == xmlStart {
						fl := xlsxScanFill(sc, theme, pal)
						if fl.grad != nil {
							dxf.GradientFill = fl.grad
						} else if strings.EqualFold(fl.pattern, "solid") {
							if fl.fg != nil {
								c := *fl.fg
								dxf.FillColor = &c
							} else if fl.bg != nil {
								c := *fl.bg
								dxf.FillColor = &c
							}
						} else if fl.pattern == "" {
							if fl.bg != nil {
								c := *fl.bg
								dxf.FillColor = &c
							} else if fl.fg != nil {
								c := *fl.fg
								dxf.FillColor = &c
							}
						} else if !strings.EqualFold(fl.pattern, "none") {
							dxf.FillPattern = fl.pattern
							if fl.fg != nil {
								c := *fl.fg
								dxf.FillColor = &c
							}
							if fl.bg != nil {
								c := *fl.bg
								dxf.FillBgColor = &c
							}
						}
						continue
					}
				case "border":
					if sc.kind == xmlStart {
						bd := xlsxScanBorder(sc, theme, pal)
						dxf.Borders = bd.sides
						dxf.InsideH = bd.insideH
						dxf.InsideV = bd.insideV
						dxf.Diagonal = bd.diagonal
						dxf.DiagonalUp = bd.diagUp
						dxf.DiagonalDown = bd.diagDown
						continue
					}
				case "numFmt":
					if fc := sc.attrValue("formatCode"); fc != "" {
						dxf.NumFmt = decodeXString(fc)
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
	return dxf
}

// xlsxScanDxfFont 扫描<dxf>内部的<font>差分覆写属性并保持未显式声明字段为nil
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板, dxf 目标差分格式样式指针
func xlsxScanDxfFont(sc *xmlScanner, theme *themeData, pal *[64][3]uint8, dxf *ConditionalFormatStyle) {
	black := gfxgo.Black
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "name":
					dxf.FontFamily = sc.attrValue("val")
				case "sz":
					if sz, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && sz > 0 {
						dxf.FontSize = sz
					}
				case "b":
					v, has := sc.attrString("val")
					bv := !has || parseXMLBoolAttr(v)
					dxf.Bold = &bv
				case "i":
					v, has := sc.attrString("val")
					iv := !has || parseXMLBoolAttr(v)
					dxf.Italic = &iv
				case "u":
					v, has := sc.attrString("val")
					uv := !has || !strings.EqualFold(v, "none")
					dxf.Underline = &uv
					if uv {
						if !has {
							dxf.UnderlineStyle = "single"
						} else {
							dxf.UnderlineStyle = v
						}
					}
				case "strike":
					v, has := sc.attrString("val")
					sv := !has || parseXMLBoolAttr(v)
					dxf.Strikeout = &sv
				case "color":
					dxf.FontColor = xlsxScanColorAttrWithPalette(sc, theme, &black, pal)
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

// xlsxScanTableStyleDef 扫描styles.xml内自定义<tableStyle>各分区元素对应的dxfId映射
// 入参: sc XML扫描器
// 返回: xlsxTableStyleDef 自定义超级表样式定义
func xlsxScanTableStyleDef(sc *xmlScanner) xlsxTableStyleDef {
	def := xlsxTableStyleDef{
		name:     sc.attrValue("name"),
		pivot:    true,
		table:    true,
		elements: make(map[string]int),
		sizes:    make(map[string]int),
	}
	if pv, ok := sc.attrString("pivot"); ok {
		def.pivot = parseXMLBoolAttr(pv)
	}
	if tv, ok := sc.attrString("table"); ok {
		def.table = parseXMLBoolAttr(tv)
	}
	if sc.kind != xmlStart {
		return def
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("tableStyleElement") {
				tp := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
				if tp != "" {
					if id, ok := parseIntBytes(attrOrEmpty(sc, "dxfId")); ok {
						def.elements[tp] = int(id)
					}
					if sz, ok := parseIntBytes(attrOrEmpty(sc, "size")); ok && sz > 0 {
						def.sizes[tp] = int(sz)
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
	return def
}

// xlsxCanonicalTableStyleType 将表样式元素类型名规范化为ECMA-376标准ST_TableStyleType驼峰枚举值
// 入参: tp 原始元素类型字符串
// 返回: string 规范化后的标准元素类型名
func xlsxCanonicalTableStyleType(tp string) string {
	switch strings.ToLower(strings.TrimSpace(tp)) {
	case "wholetable":
		return "wholeTable"
	case "headerrow":
		return "headerRow"
	case "totalrow":
		return "totalRow"
	case "firstcolumn":
		return "firstColumn"
	case "lastcolumn":
		return "lastColumn"
	case "firstrowstripe":
		return "firstRowStripe"
	case "secondrowstripe":
		return "secondRowStripe"
	case "firstcolumnstripe":
		return "firstColumnStripe"
	case "secondcolumnstripe":
		return "secondColumnStripe"
	case "firstheadercell":
		return "firstHeaderCell"
	case "lastheadercell":
		return "lastHeaderCell"
	case "firsttotalcell":
		return "firstTotalCell"
	case "lasttotalcell":
		return "lastTotalCell"
	case "firstsubtotalcolumn":
		return "firstSubtotalColumn"
	case "secondsubtotalcolumn":
		return "secondSubtotalColumn"
	case "thirdsubtotalcolumn":
		return "thirdSubtotalColumn"
	case "firstsubtotalrow":
		return "firstSubtotalRow"
	case "secondsubtotalrow":
		return "secondSubtotalRow"
	case "thirdsubtotalrow":
		return "thirdSubtotalRow"
	case "blankrow":
		return "blankRow"
	case "firstcolumnsubheading":
		return "firstColumnSubheading"
	case "secondcolumnsubheading":
		return "secondColumnSubheading"
	case "thirdcolumnsubheading":
		return "thirdColumnSubheading"
	case "firstrowsubheading":
		return "firstRowSubheading"
	case "secondrowsubheading":
		return "secondRowSubheading"
	case "thirdrowsubheading":
		return "thirdRowSubheading"
	case "pagefieldlabels":
		return "pageFieldLabels"
	case "pagefieldvalues":
		return "pageFieldValues"
	default:
		return strings.TrimSpace(tp)
	}
}

// xlsxParseISODate 解析Strict OOXML t="d"单元格中的ISO 8601日期时间串为Excel日期序列号
// 入参: raw ISO 8601日期时间字符串, date1904 是否启用1904日期历法
// 返回: float64 Excel日期序列号, bool 是否解析成功
func xlsxParseISODate(raw string, date1904 bool) (float64, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return 0, false
	}
	layouts := []string{
		time.RFC3339Nano,
		time.RFC3339,
		"2006-01-02T15:04:05.999999999",
		"2006-01-02T15:04:05",
		"2006-01-02 15:04:05",
		"2006-01-02T15:04",
		"2006-01-02",
	}
	for _, lay := range layouts {
		if t, err := time.Parse(lay, s); err == nil {
			u := t.UTC()
			frac := (float64(u.Hour()*3600+u.Minute()*60+u.Second()) + float64(u.Nanosecond())/1e9) / 86400.0
			daySerial := xlsxTimeToSerial(time.Date(u.Year(), u.Month(), u.Day(), 0, 0, 0, 0, time.UTC), date1904)
			return daySerial + frac, true
		}
	}
	for _, lay := range []string{"15:04:05.999999999", "15:04:05", "15:04"} {
		if t, err := time.Parse(lay, s); err == nil {
			frac := (float64(t.Hour()*3600+t.Minute()*60+t.Second()) + float64(t.Nanosecond())/1e9) / 86400.0
			return frac, true
		}
	}
	return 0, false
}

// xlsxIsDateFormat 判断给定数字格式编号与格式码是否表示Excel日期或时间格式并严格跳过引号与转义字面量
// 入参: numFmtID 数字格式编号, code 数字格式码字符串
// 返回: bool 是否为日期或时间格式
func xlsxIsDateFormat(numFmtID int, code string) bool {
	if code == "" {
		return (numFmtID >= 14 && numFmtID <= 22) || (numFmtID >= 27 && numFmtID <= 36) || (numFmtID >= 45 && numFmtID <= 47) || (numFmtID >= 50 && numFmtID <= 58)
	}
	if code == "General" || code == "@" || code == "G/通用格式" {
		return false
	}
	sec := code
	if strings.IndexByte(code, ';') >= 0 {
		inQ := false
		for i := 0; i < len(code); {
			c := code[i]
			if (c == '\\' || c == '!' || c == '_' || c == '*') && !inQ {
				if i+1 < len(code) {
					_, sz := utf8.DecodeRuneInString(code[i+1:])
					i += 1 + sz
				} else {
					i++
				}
				continue
			}
			if c == '"' {
				inQ = !inQ
				i++
				continue
			}
			if c == ';' && !inQ {
				sec = code[:i]
				break
			}
			i++
		}
	}
	trimmed := strings.TrimSpace(sec)
	if strings.EqualFold(trimmed, "General") || strings.EqualFold(trimmed, "G/通用格式") || trimmed == "@" || trimmed == "" {
		return false
	}
	inQuote := false
	inBracket := false
	var bracketBuf strings.Builder
	hasDateToken := false
	hasNumToken := false
	for i := 0; i < len(sec); {
		c := sec[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			}
			i++
			continue
		}
		if c == '\\' || c == '!' || c == '_' || c == '*' {
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '"' {
			inQuote = true
			i++
			continue
		}
		if c == '[' {
			inBracket = true
			bracketBuf.Reset()
			i++
			continue
		}
		if inBracket {
			if c == ']' {
				inBracket = false
				b := strings.ToLower(bracketBuf.String())
				if b == "h" || b == "hh" || b == "m" || b == "mm" || b == "s" || b == "ss" {
					return true
				}
				if strings.HasPrefix(b, "$") {
					if dash := strings.IndexByte(b, '-'); dash >= 0 {
						loc := strings.TrimSpace(b[dash+1:])
						locTrim := strings.TrimLeft(loc, "0")
						if locTrim == "f800" || locTrim == "f400" || loc == "x-sysdate" || loc == "x-systime" {
							hasDateToken = true
						}
					}
				}
			} else {
				bracketBuf.WriteByte(c)
			}
			i++
			continue
		}
		if (c == 'g' || c == 'G') && i+7 <= len(sec) && strings.EqualFold(sec[i:i+7], "general") {
			prevAlpha := i > 0 && ((sec[i-1] >= 'A' && sec[i-1] <= 'Z') || (sec[i-1] >= 'a' && sec[i-1] <= 'z'))
			nextAlpha := i+7 < len(sec) && ((sec[i+7] >= 'A' && sec[i+7] <= 'Z') || (sec[i+7] >= 'a' && sec[i+7] <= 'z'))
			if !prevAlpha && !nextAlpha {
				hasNumToken = true
				i += 7
				continue
			}
		}
		if (c == 'g' || c == 'G') && i+len("G/通用格式") <= len(sec) && strings.EqualFold(sec[i:i+len("G/通用格式")], "G/通用格式") {
			hasNumToken = true
			i += len("G/通用格式")
			continue
		}
		switch c {
		case '#', '?':
			hasNumToken = true
		case '0':
			if !(i > 0 && sec[i-1] == '.') && !hasDateToken {
				hasNumToken = true
			}
		case 'y', 'Y', 'm', 'M', 'd', 'D', 'h', 'H', 's', 'S', 'g', 'G':
			hasDateToken = true
		case 'b', 'B':
			if i+1 < len(sec) && (sec[i+1] == '1' || sec[i+1] == '2' || sec[i+1] == 'b' || sec[i+1] == 'B') {
				hasDateToken = true
			}
		case 'a', 'A':
			if i+2 < len(sec) && strings.EqualFold(sec[i:i+3], "aaa") {
				hasDateToken = true
			}
			if i+4 < len(sec) && strings.EqualFold(sec[i:i+5], "am/pm") {
				hasDateToken = true
			}
			if i+2 < len(sec) && strings.EqualFold(sec[i:i+3], "a/p") {
				hasDateToken = true
			}
		case 'e', 'E':
			if hasNumToken && i+2 < len(sec) && (sec[i+1] == '+' || sec[i+1] == '-') && (sec[i+2] == '0' || sec[i+2] == '#' || sec[i+2] == '?') {
				hasNumToken = true
				i++
				continue
			}
			hasDateToken = true
		}
		i++
	}
	if hasDateToken && !hasNumToken {
		return true
	}
	if hasDateToken && hasNumToken {
		return false
	}
	return false
}

// xlsxSerialDatePartsWithFrac 将Excel日期序列号转换为精确年月日、Excel历法星期(0=日..6=六)、时分秒与小数秒，精确支持1900虚拟闰日60
// 入参: serial Excel日期序列号, fracDigits 小数秒保留位数, date1904 是否启用1904日期历法
// 返回: int 年份, int 月份(1..12), int 日(1..31), int 星期(0=日..6=六), int 时(0..23), int 分(0..59), int 秒(0..59), int 舍入后的小数秒整数
func xlsxSerialDatePartsWithFrac(serial float64, fracDigits int, date1904 bool) (year, month, day, weekday, hour, minute, second, fracInt int) {
	if fracDigits < 0 {
		fracDigits = 0
	}
	if fracDigits > 3 {
		fracDigits = 3
	}
	if math.IsNaN(serial) || math.IsInf(serial, 0) {
		if date1904 {
			return 1904, 1, 1, 5, 0, 0, 0, 0
		}
		return 1900, 1, 0, 6, 0, 0, 0, 0
	}
	const maxSafeDays = 100000000.0
	if serial > maxSafeDays {
		serial = maxSafeDays
	} else if serial < -maxSafeDays {
		serial = -maxSafeDays
	}
	scale := 1.0
	for i := 0; i < fracDigits; i++ {
		scale *= 10.0
	}
	days := math.Floor(serial)
	frac := serial - days
	if frac < 0 || frac >= 1 || math.IsNaN(frac) {
		frac = 0
	}
	unitsPerDay := int64(86400) * int64(scale)
	totalUnits := int64(math.Round(frac * float64(unitsPerDay)))
	if totalUnits >= unitsPerDay {
		days += float64(totalUnits / unitsPerDay)
		totalUnits %= unitsPerDay
	} else if totalUnits < 0 {
		totalUnits = 0
	}
	if days > maxSafeDays {
		days = maxSafeDays
	} else if days < -maxSafeDays {
		days = -maxSafeDays
	}
	secTotal := int(totalUnits / int64(scale))
	fracInt = int(totalUnits % int64(scale))
	hour = secTotal / 3600
	minute = (secTotal % 3600) / 60
	second = secTotal % 60
	dayInt := int(days)
	if date1904 {
		base := time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC).AddDate(0, 0, dayInt)
		return base.Year(), int(base.Month()), base.Day(), int(base.Weekday()), hour, minute, second, fracInt
	}
	if dayInt < 1 {
		return 1900, 1, 0, ((dayInt+6)%7 + 7) % 7, hour, minute, second, fracInt
	}
	wd := ((dayInt+6)%7 + 7) % 7
	if dayInt == 60 {
		return 1900, 2, 29, 3, hour, minute, second, fracInt
	}
	if dayInt < 60 {
		base := time.Date(1899, 12, 31, 0, 0, 0, 0, time.UTC).AddDate(0, 0, dayInt)
		return base.Year(), int(base.Month()), base.Day(), wd, hour, minute, second, fracInt
	}
	base := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC).AddDate(0, 0, dayInt)
	return base.Year(), int(base.Month()), base.Day(), int(base.Weekday()), hour, minute, second, fracInt
}

// xlsxSerialDateParts 将Excel日期序列号转换为精确年月日、Excel历法星期(0=日..6=六)与时分秒
// 入参: serial Excel日期序列号, date1904 是否启用1904日期历法
// 返回: int 年份, int 月份(1..12), int 日(1..31), int 星期(0=日..6=六), int 时(0..23), int 分(0..59), int 秒(0..59)
func xlsxSerialDateParts(serial float64, date1904 bool) (year, month, day, weekday, hour, minute, second int) {
	y, mo, d, wd, h, mi, s, _ := xlsxSerialDatePartsWithFrac(serial, 0, date1904)
	return y, mo, d, wd, h, mi, s
}

// xlsxSerialToTime 将Excel序列号转换为UTC时间表示
// 入参: serial Excel日期序列号, date1904 是否启用1904日期历法
// 返回: time.Time 对应的UTC时间
func xlsxSerialToTime(serial float64, date1904 bool) time.Time {
	t, _ := xlsxSerialToTimeWithFrac(serial, 0, date1904)
	return t
}

// xlsxSerialToTimeWithFrac 按指定小数秒位数对Excel序列号精确舍入进位并返回UTC时间与小数秒整数
// 入参: serial Excel日期序列号, fracDigits 小数秒保留位数, date1904 是否启用1904日期历法
// 返回: time.Time 舍入后的UTC时间, int 小数秒整数
func xlsxSerialToTimeWithFrac(serial float64, fracDigits int, date1904 bool) (time.Time, int) {
	y, mo, d, _, h, mi, s, fracInt := xlsxSerialDatePartsWithFrac(serial, fracDigits, date1904)
	if !date1904 && y == 1900 && mo == 2 && d == 29 {
		return time.Date(1900, 2, 28, h, mi, s, 0, time.UTC), fracInt
	}
	if !date1904 && y == 1900 && mo == 1 && d == 0 {
		return time.Date(1899, 12, 31, h, mi, s, 0, time.UTC), fracInt
	}
	return time.Date(y, time.Month(mo), d, h, mi, s, 0, time.UTC), fracInt
}

// xlsxTimeBeforeEpoch 判断给定时间墙钟日期是否早于Excel目标历法起点（1900历法为1900-01-01，1904历法为1904-01-01）
// 入参: t 目标时间值, date1904 是否启用1904日期历法
// 返回: bool 是否早于目标历法起点
func xlsxTimeBeforeEpoch(t time.Time, date1904 bool) bool {
	dayOnly := time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)
	if date1904 {
		return dayOnly.Before(time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC))
	}
	return dayOnly.Before(time.Date(1900, 1, 1, 0, 0, 0, 0, time.UTC))
}

// xlsxTimeToSerial 按墙钟年月日与亚秒时间分量将时间转换为Excel 1900或1904历法日期序列号
// 入参: t 目标时间值, date1904 是否启用1904日期历法
// 返回: float64 Excel日期序列号
func xlsxTimeToSerial(t time.Time, date1904 bool) float64 {
	dayOnly := time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)
	frac := (float64(t.Hour()*3600+t.Minute()*60+t.Second()) + float64(t.Nanosecond())/1e9) / 86400.0
	if date1904 {
		base := time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
		days := float64((dayOnly.Unix() - base.Unix()) / 86400)
		return days + frac
	}
	base := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	days := float64((dayOnly.Unix() - base.Unix()) / 86400)
	if dayOnly.Before(time.Date(1900, 3, 1, 0, 0, 0, 0, time.UTC)) {
		days -= 1
	}
	return days + frac
}

// xlsxSplitFormatSections 按未加引号未转义的分号切分Excel最多四段条件格式串
// 入参: code 完整数字格式码字符串
// 返回: []string 切分后的格式分节切片
func xlsxSplitFormatSections(code string) []string {
	var sections []string
	inQuote := false
	start := 0
	for i := 0; i < len(code); {
		c := code[i]
		if (c == '\\' || c == '!' || c == '_' || c == '*') && !inQuote {
			if i+1 < len(code) {
				_, sz := utf8.DecodeRuneInString(code[i+1:])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '"' {
			inQuote = !inQuote
			i++
			continue
		}
		if c == ';' && !inQuote {
			sections = append(sections, code[start:i])
			start = i + 1
		}
		i++
	}
	sections = append(sections, code[start:])
	return sections
}

// xlsxExtractSectionMeta 解析格式节方括号标记中的颜色、条件比较、DBNum模式、中文/东亚区域与系统日期时间标识并返回清洗后的格式体
// 入参: sec 单个格式分节字符串, pal 64色索引调色板（nil采用内置标准调色板）
// 返回: string 清洗后的格式体, *gfxgo.Color 条件颜色指针, xlsxNumSectionCond 条件比较约束, int DBNum转换模式, bool 是否为中文区域格式, string 东亚纪年区域标识, string 系统日期时间标识
func xlsxExtractSectionMeta(sec string, pal *[64][3]uint8) (cleaned string, clr *gfxgo.Color, cond xlsxNumSectionCond, dbNum int, isCNLocale bool, eraLocale string, sysDateFmt string) {
	cleaned, clr, cond, dbNum, isCNLocale, eraLocale, sysDateFmt, _ = xlsxExtractSectionMetaEx(sec, pal)
	return
}

// xlsxExtractSectionMetaEx 解析格式节方括号标记中的颜色、条件比较、DBNum/NatNum模式、多语言LCID、佛历/伊斯兰历与系统日期时间标识
// 入参: sec 单个格式分节字符串, pal 64色索引调色板（nil采用内置标准调色板）
// 返回: string 清洗后的格式体, *gfxgo.Color 条件颜色指针, xlsxNumSectionCond 条件比较约束, int DBNum转换模式, bool 是否为中文区域格式, string 区域语言标识, string 系统日期时间标识, string 历法标识
func xlsxExtractSectionMetaEx(sec string, pal *[64][3]uint8) (cleaned string, clr *gfxgo.Color, cond xlsxNumSectionCond, dbNum int, isCNLocale bool, eraLocale string, sysDateFmt string, calMode string) {
	if pal == nil {
		pal = &xlsxIndexedColors
	}
	var sb strings.Builder
	inQuote := false
	for i := 0; i < len(sec); {
		c := sec[i]
		if inQuote {
			sb.WriteByte(c)
			if c == '"' {
				inQuote = false
			}
			i++
			continue
		}
		if c == '\\' || c == '!' || c == '_' || c == '*' {
			sb.WriteByte(c)
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				sb.WriteString(sec[i+1 : i+1+sz])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '"' {
			inQuote = true
			sb.WriteByte(c)
			i++
			continue
		}
		if c == '[' {
			end := strings.IndexByte(sec[i+1:], ']')
			if end < 0 {
				sb.WriteByte(c)
				i++
				continue
			}
			tag := sec[i+1 : i+1+end]
			low := strings.ToLower(strings.TrimSpace(tag))
			switch {
			case low == "h" || low == "hh" || low == "m" || low == "mm" || low == "s" || low == "ss":
				sb.WriteByte('[')
				sb.WriteString(tag)
				sb.WriteByte(']')
			case strings.HasPrefix(tag, "$"):
				body := tag[1:]
				sym := body
				if dash := strings.IndexByte(body, '-'); dash >= 0 {
					sym = body[:dash]
					loc := strings.ToLower(strings.TrimSpace(body[dash+1:]))
					locTrim := strings.TrimLeft(loc, "0")
					if hexVal, herr := strconv.ParseUint(loc, 16, 64); herr == nil {
						calID := (hexVal >> 16) & 0xFF
						switch calID {
						case 0x06, 0x17:
							calMode = "hijri"
						case 0x07:
							calMode = "buddhist"
						}
					}
					locLow4 := locTrim
					if len(locLow4) > 4 {
						locLow4 = locLow4[len(locLow4)-4:]
					}
					locLow4 = strings.TrimLeft(locLow4, "0")
					if locTrim == "f800" || loc == "x-sysdate" {
						sysDateFmt = "date"
					} else if locTrim == "f400" || loc == "x-systime" {
						sysDateFmt = "time"
					} else if locLow4 == "411" || strings.HasPrefix(loc, "ja") {
						eraLocale = "ja"
					} else if locLow4 == "412" || strings.HasPrefix(loc, "ko") {
						eraLocale = "ko"
					} else if locLow4 == "404" || locLow4 == "c04" || locLow4 == "1404" || strings.HasPrefix(loc, "zh-tw") || strings.HasPrefix(loc, "zh-hk") {
						isCNLocale = true
						eraLocale = "tw"
					} else if locLow4 == "804" || locLow4 == "1004" || strings.HasPrefix(loc, "zh") {
						isCNLocale = true
						eraLocale = "cn"
					} else if locLow4 == "407" || locLow4 == "807" || locLow4 == "c07" || strings.HasPrefix(loc, "de") {
						eraLocale = "de"
					} else if locLow4 == "40c" || locLow4 == "80c" || locLow4 == "c0c" || strings.HasPrefix(loc, "fr") {
						eraLocale = "fr"
					} else if locLow4 == "40a" || locLow4 == "c0a" || locLow4 == "80a" || strings.HasPrefix(loc, "es") {
						eraLocale = "es"
					} else if locLow4 == "419" || strings.HasPrefix(loc, "ru") {
						eraLocale = "ru"
					} else if locLow4 == "401" || locLow4 == "801" || locLow4 == "c01" || locLow4 == "1001" || locLow4 == "1401" || locLow4 == "1801" || locLow4 == "1c01" || locLow4 == "2001" || locLow4 == "2401" || locLow4 == "2801" || locLow4 == "2c01" || locLow4 == "3001" || locLow4 == "3401" || locLow4 == "3801" || locLow4 == "3c01" || locLow4 == "4001" || strings.HasPrefix(loc, "ar") {
						eraLocale = "ar"
					} else if locLow4 == "41e" || strings.HasPrefix(loc, "th") {
						eraLocale = "th"
					} else if locLow4 == "410" || locLow4 == "810" || strings.HasPrefix(loc, "it") {
						eraLocale = "it"
					} else if locLow4 == "416" || locLow4 == "816" || strings.HasPrefix(loc, "pt") {
						eraLocale = "pt"
					} else if locLow4 == "409" || locLow4 == "809" || strings.HasPrefix(loc, "en") {
						eraLocale = "en"
					}
				}
				if sym != "" {
					sb.WriteByte('"')
					sb.WriteString(sym)
					sb.WriteByte('"')
				}
			case low == "dbnum1":
				dbNum = 1
			case low == "dbnum2":
				dbNum = 2
			case low == "dbnum3":
				dbNum = 3
			case low == "dbnum4":
				dbNum = 4
				if eraLocale == "" {
					eraLocale = "ko"
				}
			case strings.HasPrefix(low, "natnum"):
				rest := strings.TrimSpace(low[6:])
				numEnd := 0
				for numEnd < len(rest) && rest[numEnd] >= '0' && rest[numEnd] <= '9' {
					numEnd++
				}
				if n, err := strconv.Atoi(rest[:numEnd]); err == nil && n >= 1 && n <= 12 {
					switch n {
					case 1:
						dbNum = 1
					case 2:
						dbNum = 2
					case 3, 6:
						dbNum = 3
					case 4:
						dbNum = 1
						if eraLocale == "" {
							eraLocale = "cn"
						}
					case 5:
						dbNum = 2
						eraLocale = "cn"
					case 7:
						dbNum = 1
						eraLocale = "tw"
					case 8:
						dbNum = 2
						eraLocale = "tw"
					case 9, 10, 11:
						dbNum = 4
						if eraLocale == "" {
							eraLocale = "ko"
						}
					case 12:
						if strings.Contains(rest, "upper") || strings.Contains(rest, "finance") {
							dbNum = 2
						} else {
							dbNum = 1
						}
					}
				}
			case strings.HasPrefix(low, "color"):
				if n, err := strconv.Atoi(strings.TrimSpace(low[5:])); err == nil && n >= 1 && n <= 56 {
					rgb := (*pal)[n+7]
					col := rgb8Color(rgb[0], rgb[1], rgb[2])
					clr = &col
				}
			default:
				if nc, ok := xlsxNamedColors[low]; ok {
					col := nc
					clr = &col
				} else if strings.HasPrefix(low, ">=") || strings.HasPrefix(low, "<=") || strings.HasPrefix(low, "<>") {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(low[2:]), 64); err == nil {
						cond = xlsxNumSectionCond{hasCond: true, op: low[:2], val: fv}
					}
				} else if strings.HasPrefix(low, ">") || strings.HasPrefix(low, "<") || strings.HasPrefix(low, "=") {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(low[1:]), 64); err == nil {
						cond = xlsxNumSectionCond{hasCond: true, op: low[:1], val: fv}
					}
				}
			}
			i += end + 2
			continue
		}
		sb.WriteByte(c)
		i++
	}
	return sb.String(), clr, cond, dbNum, isCNLocale, eraLocale, sysDateFmt, calMode
}

// xlsxTestSectionCond 判断数值v是否满足格式节上的条件比较约束
// 入参: v 待检测浮点数值, cond 格式节条件约束
// 返回: bool 是否满足条件
func xlsxTestSectionCond(v float64, cond xlsxNumSectionCond) bool {
	if !cond.hasCond {
		return true
	}
	switch cond.op {
	case "=":
		return math.Abs(v-cond.val) <= 1e-12
	case "<>":
		return math.Abs(v-cond.val) > 1e-12
	case ">":
		return v > cond.val
	case ">=":
		return v >= cond.val-1e-12
	case "<":
		return v < cond.val
	case "<=":
		return v <= cond.val+1e-12
	}
	return false
}

// xlsxSectionHasExplicitNegSign 判断清洗后的数字格式节是否已自带负号或会计括号等负值符号表现
// 入参: sec 清洗后的格式节字符串
// 返回: bool 是否已包含显式负值符号表现
func xlsxSectionHasExplicitNegSign(sec string) bool {
	inQuote := false
	for i := 0; i < len(sec); {
		c := sec[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			} else if c == '-' || c == '(' {
				return true
			}
			i++
			continue
		}
		if c == '"' {
			inQuote = true
			i++
			continue
		}
		if c == '_' || c == '*' {
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '\\' || c == '!' {
			if i+1 < len(sec) {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				if r == '-' || r == '(' {
					return true
				}
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '-' || c == '(' {
			return true
		}
		i++
	}
	return false
}

// xlsxRoundDecimalHalfUp 以Excel 15位有效数字十进制精度执行无二进制浮点误差的四舍五入
// 入参: v 非负浮点数值, fracDigits 需要保留的小数位数
// 返回: string 舍入后的整数数字串, string 舍入后的小数数字串
func xlsxRoundDecimalHalfUp(v float64, fracDigits int) (string, string) {
	if fracDigits < 0 {
		fracDigits = 0
	}
	if math.IsNaN(v) || math.IsInf(v, 0) || v == 0 {
		if fracDigits == 0 {
			return "0", ""
		}
		return "0", strings.Repeat("0", fracDigits)
	}
	if v < 0 {
		v = -v
	}
	sci := strconv.FormatFloat(v, 'e', 14, 64)
	eIdx := strings.IndexByte(sci, 'e')
	mant := sci[:eIdx]
	exp, _ := strconv.Atoi(sci[eIdx+1:])
	var digBuf [32]byte
	nDig := 0
	for i := 0; i < len(mant); i++ {
		if mant[i] >= '0' && mant[i] <= '9' {
			digBuf[nDig] = mant[i]
			nDig++
		}
	}
	keepTotal := exp + 1 + fracDigits
	if keepTotal < 0 {
		if fracDigits == 0 {
			return "0", ""
		}
		return "0", strings.Repeat("0", fracDigits)
	}
	if keepTotal == 0 {
		carry := nDig > 0 && digBuf[0] >= '5'
		if !carry {
			if fracDigits == 0 {
				return "0", ""
			}
			return "0", strings.Repeat("0", fracDigits)
		}
		if fracDigits == 0 {
			return "1", ""
		}
		return "0", strings.Repeat("0", fracDigits-1) + "1"
	}
	out := make([]byte, keepTotal)
	for i := 0; i < keepTotal; i++ {
		if i < nDig {
			out[i] = digBuf[i]
		} else {
			out[i] = '0'
		}
	}
	if keepTotal < nDig && digBuf[keepTotal] >= '5' {
		carry := byte(1)
		for i := keepTotal - 1; i >= 0 && carry > 0; i-- {
			d := out[i] - '0' + carry
			if d >= 10 {
				out[i] = '0'
				carry = 1
			} else {
				out[i] = '0' + d
				carry = 0
			}
		}
		if carry > 0 {
			grown := make([]byte, keepTotal+1)
			grown[0] = '1'
			copy(grown[1:], out)
			out = grown
		}
	}
	if fracDigits == 0 {
		return string(out), ""
	}
	if len(out) <= fracDigits {
		return "0", strings.Repeat("0", fracDigits-len(out)) + string(out)
	}
	split := len(out) - fracDigits
	return string(out[:split]), string(out[split:])
}

// xlsxFormatGeneralNumber 按Excel 15位有效数字规则紧凑格式化浮点数
// 入参: v 浮点数值
// 返回: string 紧凑格式化后的数字文本
func xlsxFormatGeneralNumber(v float64) string {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return ""
	}
	if v == 0 {
		return "0"
	}
	neg := v < 0
	abs := math.Abs(v)
	sci := strconv.FormatFloat(abs, 'e', 14, 64)
	eIdx := strings.IndexByte(sci, 'e')
	mant := sci[:eIdx]
	exp, _ := strconv.Atoi(sci[eIdx+1:])
	var digBuf [32]byte
	nDig := 0
	for i := 0; i < len(mant); i++ {
		if mant[i] >= '0' && mant[i] <= '9' {
			digBuf[nDig] = mant[i]
			nDig++
		}
	}
	for nDig > 1 && digBuf[nDig-1] == '0' {
		nDig--
	}
	if abs >= 1e11 || (abs > 0 && abs < 1e-9) {
		var sb strings.Builder
		if neg {
			sb.WriteByte('-')
		}
		sb.WriteByte(digBuf[0])
		if nDig > 1 {
			sb.WriteByte('.')
			sb.Write(digBuf[1:nDig])
		}
		sb.WriteByte('E')
		if exp >= 0 {
			sb.WriteByte('+')
		} else {
			sb.WriteByte('-')
			exp = -exp
		}
		if exp < 10 {
			sb.WriteByte('0')
		}
		sb.WriteString(strconv.Itoa(exp))
		return sb.String()
	}
	var sb strings.Builder
	if neg {
		sb.WriteByte('-')
	}
	if exp < 0 {
		sb.WriteString("0.")
		for i := 0; i < -exp-1; i++ {
			sb.WriteByte('0')
		}
		sb.Write(digBuf[:nDig])
	} else if exp+1 >= nDig {
		sb.Write(digBuf[:nDig])
		for i := nDig; i < exp+1; i++ {
			sb.WriteByte('0')
		}
	} else {
		sb.Write(digBuf[:exp+1])
		sb.WriteByte('.')
		sb.Write(digBuf[exp+1 : nDig])
	}
	out := sb.String()
	if out == "-0" {
		return "0"
	}
	return out
}

// xlsxFormatTextValue 对文本单元格应用格式码第4节或含@占位符的格式并返回文本、颜色与完整rune会计对齐信息
// 入参: text 原始单元格文本, code 完整数字格式码, pal 64色索引调色板（nil采用内置标准调色板）
// 返回: xlsxFormattedValue 包含显示文本、条件色与会计对齐信息的格式化结果
func xlsxFormatTextValue(text string, code string, pal *[64][3]uint8) xlsxFormattedValue {
	trimmed := strings.TrimSpace(code)
	if code == "" || strings.EqualFold(trimmed, "General") || strings.EqualFold(trimmed, "G/通用格式") {
		return xlsxFormattedValue{text: text}
	}
	sections := xlsxSplitFormatSections(code)
	var sec string
	hasTextSec := false
	if len(sections) >= 4 {
		sec = sections[3]
		hasTextSec = true
	} else if len(sections) == 1 && strings.Contains(sections[0], "@") {
		sec = sections[0]
		hasTextSec = true
	}
	if !hasTextSec {
		return xlsxFormattedValue{text: text}
	}
	cleaned, clr, _, _, _, _, _ := xlsxExtractSectionMeta(sec, pal)
	if strings.TrimSpace(cleaned) == "" {
		return xlsxFormattedValue{text: "", color: clr}
	}
	var sb strings.Builder
	var fillChar rune
	fillPos := -1
	var fills []xlsxNumFillSlot
	var pads []xlsxNumPad
	inQuote := false
	for i := 0; i < len(cleaned); {
		c := cleaned[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			} else {
				sb.WriteByte(c)
			}
			i++
			continue
		}
		switch c {
		case '"':
			inQuote = true
			i++
		case '\\', '!':
			if i+1 < len(cleaned) {
				r, sz := utf8.DecodeRuneInString(cleaned[i+1:])
				sb.WriteRune(r)
				i += 1 + sz
			} else {
				i++
			}
		case '_':
			if i+1 < len(cleaned) {
				r, sz := utf8.DecodeRuneInString(cleaned[i+1:])
				pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: r})
				sb.WriteByte(' ')
				i += 1 + sz
			} else {
				i++
			}
		case '*':
			if i+1 < len(cleaned) {
				r, sz := utf8.DecodeRuneInString(cleaned[i+1:])
				fillChar = r
				fillPos = sb.Len()
				fills = append(fills, xlsxNumFillSlot{pos: sb.Len(), ch: r})
				i += 1 + sz
			} else {
				i++
			}
		case '@':
			sb.WriteString(text)
			i++
		default:
			sb.WriteByte(c)
			i++
		}
	}
	return xlsxFormattedValue{text: sb.String(), color: clr, fillChar: fillChar, fillPos: fillPos, fills: fills, pads: pads}
}

// xlsxTryFormatGeneralWithLiterals 识别含General占位符并可附带前后字面量及DBNum进位语义的格式节
// 入参: v 非负浮点数值, sec 清洗后的格式节, dbNum DBNum转换模式
// 返回: xlsxFormattedValue 格式化结果, bool 是否命中General格式节
func xlsxTryFormatGeneralWithLiterals(v float64, sec string, dbNum int) (xlsxFormattedValue, bool) {
	return xlsxTryFormatGeneralWithLiteralsLocale(v, sec, dbNum, "")
}

// xlsxTryFormatGeneralWithLiteralsLocale 识别含General占位符并按指定区域应用DBNum进位语义的格式节
// 入参: v 非负浮点数值, sec 清洗后的格式节, dbNum DBNum转换模式, locale 区域语言代码
// 返回: xlsxFormattedValue 格式化结果, bool 是否命中General格式节
func xlsxTryFormatGeneralWithLiteralsLocale(v float64, sec string, dbNum int, locale string) (xlsxFormattedValue, bool) {
	inQuote := false
	genStart := -1
	genLen := 0
	for i := 0; i < len(sec); {
		c := sec[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			}
			i++
			continue
		}
		if c == '"' {
			inQuote = true
			i++
			continue
		}
		if c == '\\' || c == '!' || c == '_' || c == '*' {
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if i+7 <= len(sec) && strings.EqualFold(sec[i:i+7], "General") {
			prevAlpha := i > 0 && ((sec[i-1] >= 'A' && sec[i-1] <= 'Z') || (sec[i-1] >= 'a' && sec[i-1] <= 'z'))
			nextAlpha := i+7 < len(sec) && ((sec[i+7] >= 'A' && sec[i+7] <= 'Z') || (sec[i+7] >= 'a' && sec[i+7] <= 'z'))
			if !prevAlpha && !nextAlpha {
				genStart = i
				genLen = 7
				break
			}
		}
		if i+len("G/通用格式") <= len(sec) && strings.EqualFold(sec[i:i+len("G/通用格式")], "G/通用格式") {
			genStart = i
			genLen = len("G/通用格式")
			break
		}
		i++
	}
	if genStart < 0 {
		return xlsxFormattedValue{}, false
	}
	numTxt := xlsxFormatGeneralNumber(v)
	if dbNum > 0 {
		numTxt = xlsxApplyDBNumNumberLocale(numTxt, dbNum, locale)
	}
	var sb strings.Builder
	var fillChar rune
	fillPos := -1
	var pads []xlsxNumPad
	inQuote = false
	for i := 0; i < len(sec); {
		if !inQuote && i == genStart {
			sb.WriteString(numTxt)
			i += genLen
			continue
		}
		c := sec[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			} else {
				sb.WriteByte(c)
			}
			i++
			continue
		}
		switch c {
		case '"':
			inQuote = true
			i++
		case '\\', '!':
			if i+1 < len(sec) {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				sb.WriteRune(r)
				i += 1 + sz
			} else {
				i++
			}
		case '_':
			if i+1 < len(sec) {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: r})
				sb.WriteByte(' ')
				i += 1 + sz
			} else {
				i++
			}
		case '*':
			if i+1 < len(sec) {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				fillChar = r
				fillPos = sb.Len()
				i += 1 + sz
			} else {
				i++
			}
		default:
			sb.WriteByte(c)
			i++
		}
	}
	return xlsxFormattedValue{text: sb.String(), fillChar: fillChar, fillPos: fillPos, pads: pads}, true
}

// FormatNumber 按Excel数字与日期格式代码将浮点数值格式化为展示文本
// 入参: val 待格式化数值, numFmt Excel数字格式码(空串按General处理), date1904 是否启用1904日期历法
// 返回: string 格式化后的文本字符串
func FormatNumber(val float64, numFmt string, date1904 bool) string {
	return xlsxFormatNumberFull(val, 0, numFmt, date1904, nil).text
}

// FormatCellValue 按单元格语义类型与附带样式的数字格式代码返回单元格最终展示文本
// 入参: cell 目标单元格结构, date1904 是否启用1904日期历法
// 返回: string 格式化后的展示文本
func FormatCellValue(cell Cell, date1904 bool) string {
	numFmt := ""
	numFmtID := 0
	if cell.Style != nil {
		numFmt = cell.Style.NumFmt
		numFmtID = cell.Style.NumFmtID
	}
	switch cell.Type {
	case CellEmpty:
		if cell.Text != "" {
			return cell.Text
		}
		return ""
	case CellBool:
		if strings.EqualFold(strings.TrimSpace(cell.Raw), "1") || strings.EqualFold(strings.TrimSpace(cell.Raw), "true") || strings.EqualFold(strings.TrimSpace(cell.Text), "true") {
			return "TRUE"
		}
		return "FALSE"
	case CellError:
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	case CellNumber, CellDate:
		raw := strings.TrimSpace(cell.Raw)
		if raw == "" {
			raw = strings.TrimSpace(cell.Text)
		}
		if fv, err := strconv.ParseFloat(raw, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return xlsxFormatNumberFull(fv, numFmtID, numFmt, date1904, nil).text
		}
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	default:
		txt := cell.Text
		if txt == "" {
			txt = cell.Raw
		}
		if numFmt != "" && strings.Contains(numFmt, "@") {
			if formatted := xlsxFormatTextValue(txt, numFmt, nil).text; formatted != "" {
				return formatted
			}
		}
		return txt
	}
}

// xlsxFormatNumberFull 按Excel完整数字/日期格式规范格式化数值并返回文本、条件颜色与会计对齐信息
// 入参: v 浮点数值, numFmtID 数字格式编号, code 自定义数字格式码, date1904 是否启用1904日期历法, pal 64色索引调色板（nil采用内置标准调色板）
// 返回: xlsxFormattedValue 完整格式化结果
func xlsxFormatNumberFull(v float64, numFmtID int, code string, date1904 bool, pal *[64][3]uint8) xlsxFormattedValue {
	if code == "" {
		if bc, ok := xlsxBuiltinNumFmts[numFmtID]; ok {
			code = bc
		}
	}
	trimmed := strings.TrimSpace(code)
	if code == "" || strings.EqualFold(trimmed, "General") || strings.EqualFold(trimmed, "G/通用格式") {
		return xlsxFormattedValue{text: xlsxFormatGeneralNumber(v)}
	}
	builtinCN := (numFmtID >= 27 && numFmtID <= 36) || (numFmtID >= 50 && numFmtID <= 58)
	if !builtinCN && strings.IndexByte(code, ';') < 0 && strings.IndexByte(code, '[') < 0 {
		if trimmed == "" {
			return xlsxFormattedValue{text: ""}
		}
		if xlsxIsDateFormat(numFmtID, code) {
			return xlsxFormatDateFull(v, code, date1904, false, 0, "")
		}
		valForFmt := v
		addMinus := false
		if v < 0 {
			valForFmt = -v
			addMinus = true
		}
		if strings.IndexByte(code, 'G') >= 0 || strings.IndexByte(code, 'g') >= 0 {
			if fv, ok := xlsxTryFormatGeneralWithLiterals(valForFmt, code, 0); ok {
				if addMinus && fv.text != "" && !strings.HasPrefix(fv.text, "-") {
					fv.text = "-" + fv.text
					if fv.fillPos >= 0 {
						fv.fillPos++
					}
					for i := range fv.fills {
						fv.fills[i].pos++
					}
					for i := range fv.pads {
						fv.pads[i].pos++
					}
				}
				return fv
			}
		}
		fv := xlsxFormatNumberSectionLocale(valForFmt, code, 0, "")
		if addMinus && fv.text != "" && !strings.HasPrefix(fv.text, "-") {
			fv.text = "-" + fv.text
			if fv.fillPos >= 0 {
				fv.fillPos++
			}
			for i := range fv.fills {
				fv.fills[i].pos++
			}
			for i := range fv.pads {
				fv.pads[i].pos++
			}
		}
		return fv
	}
	sections := xlsxSplitFormatSections(code)
	type parsedSec struct {
		raw        string
		cleaned    string
		clr        *gfxgo.Color
		cond       xlsxNumSectionCond
		dbNum      int
		isCNLocale bool
		eraLocale  string
		sysDateFmt string
		calMode    string
	}
	parsed := make([]parsedSec, len(sections))
	hasAnyCond := false
	for i, s := range sections {
		cl, clr, cond, db, cn, era, sysF, cal := xlsxExtractSectionMetaEx(s, pal)
		if builtinCN {
			cn = true
			if era == "" {
				era = "cn"
			}
		}
		parsed[i] = parsedSec{raw: s, cleaned: cl, clr: clr, cond: cond, dbNum: db, isCNLocale: cn, eraLocale: era, sysDateFmt: sysF, calMode: cal}
		if cond.hasCond && i < 3 {
			hasAnyCond = true
		}
	}
	selIdx := 0
	addMinus := false
	valForFmt := v
	if hasAnyCond {
		matched := false
		for i := 0; i < len(parsed) && i < 3; i++ {
			if parsed[i].cond.hasCond {
				if xlsxTestSectionCond(v, parsed[i].cond) {
					selIdx = i
					matched = true
					if v < 0 {
						valForFmt = -v
						explicitNegCond := (parsed[i].cond.op == "<" || parsed[i].cond.op == "<=") && parsed[i].cond.val <= 0
						if !(explicitNegCond && xlsxSectionHasExplicitNegSign(parsed[i].cleaned)) {
							addMinus = true
						}
					}
					break
				}
			} else {
				selIdx = i
				matched = true
				if v < 0 {
					valForFmt = -v
					if !xlsxSectionHasExplicitNegSign(parsed[i].cleaned) {
						addMinus = true
					}
				}
				break
			}
		}
		if !matched {
			return xlsxFormattedValue{text: strings.Repeat("#", 8)}
		}
	} else {
		if v < 0 {
			if len(parsed) >= 2 {
				selIdx = 1
				valForFmt = -v
			} else {
				selIdx = 0
				addMinus = true
				valForFmt = -v
			}
		} else if v == 0 {
			if len(parsed) >= 3 {
				selIdx = 2
			}
		}
	}
	ps := parsed[selIdx]
	if strings.TrimSpace(ps.cleaned) == "" && ps.sysDateFmt != "" {
		if ps.sysDateFmt == "date" {
			if ps.isCNLocale {
				ps.cleaned = `yyyy"年"m"月"d"日"`
			} else {
				ps.cleaned = "dddd, mmmm dd, yyyy"
			}
		} else {
			ps.cleaned = "h:mm:ss AM/PM"
		}
	}
	if strings.TrimSpace(ps.cleaned) == "" {
		return xlsxFormattedValue{text: "", color: ps.clr}
	}
	if ps.sysDateFmt != "" || xlsxIsDateFormat(numFmtID, ps.raw) {
		fv := xlsxFormatDateFullCal(v, ps.cleaned, date1904, ps.isCNLocale, ps.dbNum, ps.eraLocale, ps.calMode)
		fv.color = ps.clr
		return fv
	}
	if fv, ok := xlsxTryFormatGeneralWithLiteralsLocale(valForFmt, ps.cleaned, ps.dbNum, ps.eraLocale); ok {
		fv.color = ps.clr
		if addMinus && fv.text != "" && !strings.HasPrefix(fv.text, "-") {
			fv.text = "-" + fv.text
			if fv.fillPos >= 0 {
				fv.fillPos++
			}
			for i := range fv.fills {
				fv.fills[i].pos++
			}
			for i := range fv.pads {
				fv.pads[i].pos++
			}
		}
		return fv
	}
	fv := xlsxFormatNumberSectionLocale(valForFmt, ps.cleaned, ps.dbNum, ps.eraLocale)
	fv.color = ps.clr
	if addMinus && fv.text != "" && !strings.HasPrefix(fv.text, "-") {
		fv.text = "-" + fv.text
		if fv.fillPos >= 0 {
			fv.fillPos++
		}
		for i := range fv.fills {
			fv.fills[i].pos++
		}
		for i := range fv.pads {
			fv.pads[i].pos++
		}
	}
	return fv
}

// xlsxGregorianToHijri 使用标准科威特表算法将公历年月日换算为伊斯兰历(Hijri)年月日
// 入参: y 公历年份, m 公历1基月份, d 公历1基日期
// 返回: int 伊斯兰历年份, int 伊斯兰历1基月份, int 伊斯兰历1基日期
func xlsxGregorianToHijri(y, m, d int) (int, int, int) {
	if m <= 2 {
		y--
		m += 12
	}
	a := y / 100
	b := 2 - a + a/4
	jd := int(math.Floor(365.25*float64(y+4716))) + int(math.Floor(30.6001*float64(m+1))) + d + b - 1524
	l := jd - 1948440 + 10632
	n := (l - 1) / 10631
	l = l - 10631*n + 354
	j := ((10985-l)/5316)*((50*l)/17719) + (l/5670)*((43*l)/15238)
	l = l - ((30-j)/15)*((17719*j)/50) - (j/16)*((15238*j)/43) + 29
	hm := (24 * l) / 709
	hd := l - (709*hm)/24
	hy := 30*n + j - 30
	if hm < 1 {
		hm = 1
	} else if hm > 12 {
		hm = 12
	}
	if hd < 1 {
		hd = 1
	}
	return hy, hm, hd
}

// xlsxFormatDateFull 按Excel日期时间格式码格式化日期并支持1900负数返回###、小数秒进位、累计时间、中文星期、东亚纪年ggg/ggge、会计对齐与DBNum中文进位
// 入参: serial Excel日期序列号, sec 清洗后的日期格式节, date1904 是否启用1904日期历法, isCNLocale 是否采用中文区域显示, dbNum DBNum转换模式, eraLocale 东亚纪年区域标识
// 返回: xlsxFormattedValue 格式化后的日期时间文本与会计对齐信息
func xlsxFormatDateFull(serial float64, sec string, date1904 bool, isCNLocale bool, dbNum int, eraLocale string) xlsxFormattedValue {
	return xlsxFormatDateFullCal(serial, sec, date1904, isCNLocale, dbNum, eraLocale, "")
}

// xlsxFormatDateFullCal 按Excel日期时间格式码与可选佛历/伊斯兰历历法模式格式化日期时间
// 入参: serial Excel日期序列号, sec 清洗后的日期格式节, date1904 是否启用1904日期历法, isCNLocale 是否采用中文区域显示, dbNum DBNum转换模式, eraLocale 区域语言标识, calMode 历法模式(buddhist/hijri或空)
// 返回: xlsxFormattedValue 格式化后的日期时间文本与会计对齐信息
func xlsxFormatDateFullCal(serial float64, sec string, date1904 bool, isCNLocale bool, dbNum int, eraLocale string, calMode string) xlsxFormattedValue {
	hasAMPM := false
	fracDigits := 0
	hasElapsed := false
	hasEraToken := false
	inQuote := false
	n := len(sec)
	for i := 0; i < n; {
		c := sec[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			}
			i++
			continue
		}
		if c == '"' {
			inQuote = true
			i++
			continue
		}
		if c == '\\' || c == '!' || c == '_' || c == '*' {
			if i+1 < n {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '[' {
			if end := strings.IndexByte(sec[i+1:], ']'); end > 0 {
				tok := strings.ToLower(sec[i+1 : i+1+end])
				if tok == "h" || tok == "hh" || tok == "m" || tok == "mm" || tok == "s" || tok == "ss" {
					hasElapsed = true
				}
				i += end + 2
				continue
			}
		}
		if i+2 <= n && (c == 'b' || c == 'B') && (sec[i+1] == '1' || sec[i+1] == '2') {
			if sec[i+1] == '2' {
				calMode = "hijri"
			} else {
				calMode = "gregorian"
			}
			i += 2
			continue
		}
		if i+5 <= n && strings.EqualFold(sec[i:i+5], "AM/PM") {
			hasAMPM = true
			i += 5
			continue
		}
		if i+3 <= n && strings.EqualFold(sec[i:i+3], "A/P") {
			hasAMPM = true
			i += 3
			continue
		}
		if c == 'g' || c == 'G' {
			hasEraToken = true
			i++
			continue
		}
		if c == '.' && i+1 < n && sec[i+1] == '0' {
			j := i + 1
			for j < n && sec[j] == '0' {
				j++
			}
			if j-i-1 > fracDigits {
				fracDigits = j - i - 1
			}
			i = j
			continue
		}
		i++
	}
	if !date1904 && serial < 0 {
		return xlsxFormattedValue{text: "###", fillHashes: true}
	}
	negPrefix := false
	workSerial := serial
	if workSerial < 0 {
		negPrefix = true
		workSerial = -workSerial
	}
	tYear, tMonth, tDay, tWeekday, tHour, tMin, tSec, fracSec := xlsxSerialDatePartsWithFrac(workSerial, fracDigits, date1904)
	isHijri := calMode == "hijri"
	isBuddhist := calMode == "buddhist"
	if isHijri {
		tYear, tMonth, tDay = xlsxGregorianToHijri(tYear, tMonth, tDay)
	} else if isBuddhist {
		tYear += 543
	}
	elapsedScale := 1.0
	for i := 0; i < fracDigits; i++ {
		elapsedScale *= 10.0
	}
	elapsedUnits := int64(math.Round(workSerial * 86400.0 * elapsedScale))
	elapsedSecTotal := elapsedUnits / int64(elapsedScale)
	elapsedFrac := int(elapsedUnits % int64(elapsedScale))
	var sb strings.Builder
	var fillChar rune
	fillPos := -1
	var fills []xlsxNumFillSlot
	var pads []xlsxNumPad
	if negPrefix {
		sb.WriteByte('-')
	}
	seenHour := false
	for i := 0; i < n; {
		c := sec[i]
		if c == '\\' || c == '!' {
			if i+1 < n {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				sb.WriteRune(r)
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '"' {
			i++
			for i < n && sec[i] != '"' {
				sb.WriteByte(sec[i])
				i++
			}
			if i < n {
				i++
			}
			continue
		}
		if c == '_' {
			if i+1 < n {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: r})
				sb.WriteByte(' ')
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '*' {
			if i+1 < n {
				r, sz := utf8.DecodeRuneInString(sec[i+1:])
				fillChar = r
				fillPos = sb.Len()
				fills = append(fills, xlsxNumFillSlot{pos: sb.Len(), ch: r})
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '[' {
			end := strings.IndexByte(sec[i+1:], ']')
			if end > 0 {
				tok := strings.ToLower(sec[i+1 : i+1+end])
				switch tok {
				case "h", "hh":
					val := elapsedSecTotal / 3600
					w := 1
					if len(tok) == 2 {
						w = 2
					}
					sb.WriteString(xlsxFormatDatePartDBNum(int(val), w, dbNum, false))
					seenHour = true
				case "m", "mm":
					val := elapsedSecTotal / 60
					w := 1
					if len(tok) == 2 {
						w = 2
					}
					sb.WriteString(xlsxFormatDatePartDBNum(int(val), w, dbNum, false))
				case "s", "ss":
					w := 1
					if len(tok) == 2 {
						w = 2
					}
					sb.WriteString(xlsxFormatDatePartDBNum(int(elapsedSecTotal), w, dbNum, false))
				}
				i += end + 2
				continue
			}
		}
		if i+2 <= n && (c == 'b' || c == 'B') && (sec[i+1] == '1' || sec[i+1] == '2') {
			i += 2
			continue
		}
		if i+5 <= n && strings.EqualFold(sec[i:i+5], "AM/PM") {
			switch eraLocale {
			case "ja":
				if tHour < 12 {
					sb.WriteString("午前")
				} else {
					sb.WriteString("午後")
				}
			case "ko":
				if tHour < 12 {
					sb.WriteString("오전")
				} else {
					sb.WriteString("오후")
				}
			case "ar":
				if tHour < 12 {
					sb.WriteString("ص")
				} else {
					sb.WriteString("م")
				}
			default:
				if isCNLocale || eraLocale == "cn" || eraLocale == "tw" {
					if tHour < 12 {
						sb.WriteString("上午")
					} else {
						sb.WriteString("下午")
					}
				} else if tHour < 12 {
					sb.WriteString("AM")
				} else {
					sb.WriteString("PM")
				}
			}
			i += 5
			continue
		}
		if i+3 <= n && strings.EqualFold(sec[i:i+3], "A/P") {
			if tHour < 12 {
				sb.WriteByte('A')
			} else {
				sb.WriteByte('P')
			}
			i += 3
			continue
		}
		if c == '.' && i+1 < n && sec[i+1] == '0' {
			j := i + 1
			for j < n && sec[j] == '0' {
				j++
			}
			cnt := j - (i + 1)
			fv := fracSec
			if hasElapsed {
				fv = elapsedFrac
			}
			var numBuf [24]byte
			fBytes := strconv.AppendInt(numBuf[:0], int64(fv), 10)
			var fPart strings.Builder
			fPart.WriteByte('.')
			padLead := fracDigits - len(fBytes)
			if padLead < 0 {
				padLead = 0
			}
			written := 0
			for written < padLead && written < cnt {
				fPart.WriteByte('0')
				written++
			}
			rem := cnt - written
			if rem > 0 {
				take := len(fBytes)
				if take > rem {
					take = rem
				}
				fPart.Write(fBytes[:take])
				written += take
			}
			for written < cnt {
				fPart.WriteByte('0')
				written++
			}
			fs := fPart.String()
			if dbNum > 0 {
				fs = xlsxReplaceDigitsDBNum(fs, dbNum)
			}
			sb.WriteString(fs)
			i = j
			continue
		}
		lc := c
		if lc >= 'A' && lc <= 'Z' {
			lc += 'a' - 'A'
		}
		if lc == 'a' {
			j := i
			for j < n && (sec[j] == 'a' || sec[j] == 'A') {
				j++
			}
			cnt := j - i
			if cnt == 3 {
				sb.WriteString(xlsxLocalizedWeekday(tWeekday, eraLocale, true, false))
				i = j
				continue
			}
			if cnt >= 4 {
				sb.WriteString(xlsxLocalizedWeekday(tWeekday, eraLocale, true, true))
				i = j
				continue
			}
		}
		if lc == 'y' || lc == 'm' || lc == 'd' || lc == 'h' || lc == 's' || lc == 'e' || lc == 'g' || lc == 'b' {
			j := i
			for j < n {
				cj := sec[j]
				if cj >= 'A' && cj <= 'Z' {
					cj += 'a' - 'A'
				}
				if cj != lc {
					break
				}
				j++
			}
			cnt := j - i
			switch lc {
			case 'b':
				bYear := tYear
				if !isBuddhist && !isHijri {
					bYear = tYear + 543
				}
				if cnt <= 2 {
					sb.WriteString(xlsxFormatDatePartDBNum(bYear%100, 2, dbNum, true))
				} else {
					sb.WriteString(xlsxFormatDatePartDBNum(bYear, 4, dbNum, true))
				}
				seenHour = false
			case 'g':
				g1, g2, g3, _, ok := xlsxResolveEastAsiaEra(tYear, tMonth, tDay, eraLocale)
				if ok {
					switch {
					case cnt == 1:
						sb.WriteString(g1)
					case cnt == 2:
						sb.WriteString(g2)
					default:
						sb.WriteString(g3)
					}
				}
				seenHour = false
			case 'y':
				if cnt <= 2 {
					sb.WriteString(xlsxFormatDatePartDBNum(tYear%100, 2, dbNum, true))
				} else {
					sb.WriteString(xlsxFormatDatePartDBNum(tYear, 4, dbNum, true))
				}
				seenHour = false
			case 'e':
				if hasEraToken {
					_, _, _, eraYr, ok := xlsxResolveEastAsiaEra(tYear, tMonth, tDay, eraLocale)
					if ok && eraLocale != "cn" {
						w := 1
						if cnt >= 2 {
							w = 2
						}
						sb.WriteString(xlsxFormatDatePartDBNum(eraYr, w, dbNum, false))
					} else {
						sb.WriteString(xlsxFormatDatePartDBNum(tYear, 4, dbNum, true))
					}
				} else {
					sb.WriteString(xlsxFormatDatePartDBNum(tYear, 4, dbNum, true))
				}
				seenHour = false
			case 'd':
				switch {
				case cnt == 1:
					sb.WriteString(xlsxFormatDatePartDBNum(tDay, 1, dbNum, false))
				case cnt == 2:
					sb.WriteString(xlsxFormatDatePartDBNum(tDay, 2, dbNum, false))
				case cnt == 3:
					loc := eraLocale
					if loc == "" && isCNLocale {
						loc = "cn"
					}
					sb.WriteString(xlsxLocalizedWeekday(tWeekday, loc, false, false))
				default:
					loc := eraLocale
					if loc == "" && isCNLocale {
						loc = "cn"
					}
					sb.WriteString(xlsxLocalizedWeekday(tWeekday, loc, false, true))
				}
				seenHour = false
			case 'h':
				hr := tHour
				if hasAMPM {
					hr %= 12
					if hr == 0 {
						hr = 12
					}
				}
				if cnt >= 2 {
					sb.WriteString(xlsxFormatDatePartDBNum(hr, 2, dbNum, false))
				} else {
					sb.WriteString(xlsxFormatDatePartDBNum(hr, 1, dbNum, false))
				}
				seenHour = true
			case 's':
				secVal := tSec
				if hasElapsed {
					secVal = int(elapsedSecTotal % 60)
				}
				if cnt >= 2 {
					sb.WriteString(xlsxFormatDatePartDBNum(secVal, 2, dbNum, false))
				} else {
					sb.WriteString(xlsxFormatDatePartDBNum(secVal, 1, dbNum, false))
				}
				seenHour = false
			case 'm':
				isMin := seenHour
				if !isMin {
					k := j
					q := false
					for k < n {
						ck := sec[k]
						if q {
							if ck == '"' {
								q = false
							}
							k++
							continue
						}
						if ck == '"' {
							q = true
							k++
							continue
						}
						if ck == '\\' || ck == '!' || ck == '_' || ck == '*' {
							if k+1 < n {
								_, sz := utf8.DecodeRuneInString(sec[k+1:])
								k += 1 + sz
							} else {
								k++
							}
							continue
						}
						if ck == '[' {
							if end := strings.IndexByte(sec[k+1:], ']'); end > 0 {
								bt := strings.ToLower(sec[k+1 : k+1+end])
								if bt == "s" || bt == "ss" {
									isMin = true
									break
								}
								k += end + 2
								continue
							}
						}
						if ck == 's' || ck == 'S' {
							isMin = true
							break
						}
						if ck == 'y' || ck == 'Y' || ck == 'd' || ck == 'D' || ck == 'h' || ck == 'H' || ck == 'm' || ck == 'M' || ck == 'e' || ck == 'E' || ck == 'g' || ck == 'G' {
							break
						}
						k++
					}
				}
				if isMin {
					minVal := tMin
					if hasElapsed {
						minVal = int((elapsedSecTotal / 60) % 60)
					}
					if cnt >= 2 {
						sb.WriteString(xlsxFormatDatePartDBNum(minVal, 2, dbNum, false))
					} else {
						sb.WriteString(xlsxFormatDatePartDBNum(minVal, 1, dbNum, false))
					}
					seenHour = false
				} else {
					mo := tMonth
					if mo < 1 || mo > 12 {
						mo = 1
					}
					switch {
					case cnt == 1:
						sb.WriteString(xlsxFormatDatePartDBNum(mo, 1, dbNum, false))
					case cnt == 2:
						sb.WriteString(xlsxFormatDatePartDBNum(mo, 2, dbNum, false))
					case cnt == 3:
						if isHijri {
							if eraLocale == "ar" {
								sb.WriteString(xlsxHijriMonthAR[mo-1])
							} else {
								sb.WriteString(xlsxHijriMonthEN[mo-1])
							}
						} else {
							loc := eraLocale
							if loc == "" && isCNLocale {
								loc = "cn"
							}
							sb.WriteString(xlsxLocalizedMonth(mo, loc, false))
						}
					case cnt == 4:
						if isHijri {
							if eraLocale == "ar" {
								sb.WriteString(xlsxHijriMonthAR[mo-1])
							} else {
								sb.WriteString(xlsxHijriMonthEN[mo-1])
							}
						} else {
							loc := eraLocale
							if loc == "" && isCNLocale {
								loc = "cn"
							}
							sb.WriteString(xlsxLocalizedMonth(mo, loc, true))
						}
					default:
						sb.WriteByte(xlsxMonthLongNames[mo-1][0])
					}
				}
			}
			i = j
			continue
		}
		sb.WriteByte(c)
		i++
	}
	out := sb.String()
	if dbNum == 3 {
		out = xlsxReplaceDigitsDBNum(out, 3)
	}
	return xlsxFormattedValue{text: out, fillChar: fillChar, fillPos: fillPos, fills: fills, pads: pads}
}

// xlsxLocalizedWeekday 按区域代码返回短格式或长格式星期名称（forAAA为true时默认使用中文星期，否则默认英文）
// 入参: wd 星期索引(0=周日..6=周六), locale 区域代码, forAAA 是否为aaa/aaaa标记, long 是否为长格式
// 返回: string 本地化星期名称
func xlsxLocalizedWeekday(wd int, locale string, forAAA, long bool) string {
	if wd < 0 || wd > 6 {
		wd = 0
	}
	switch locale {
	case "ja":
		if long {
			return xlsxWeekdayJALong[wd]
		}
		return xlsxWeekdayJAShort[wd]
	case "ko":
		if long {
			return xlsxWeekdayKOLong[wd]
		}
		return xlsxWeekdayKOShort[wd]
	case "tw":
		if long {
			return xlsxWeekdayCNLong[wd]
		}
		return xlsxWeekdayTWShort[wd]
	case "cn":
		if long {
			return xlsxWeekdayCNLong[wd]
		}
		return xlsxWeekdayCNShort[wd]
	case "de":
		if long {
			return xlsxWeekdayDELong[wd]
		}
		return xlsxWeekdayDEShort[wd]
	case "fr":
		if long {
			return xlsxWeekdayFRLong[wd]
		}
		return xlsxWeekdayFRShort[wd]
	case "es":
		if long {
			return xlsxWeekdayESLong[wd]
		}
		return xlsxWeekdayESShort[wd]
	case "ru":
		if long {
			return xlsxWeekdayRULong[wd]
		}
		return xlsxWeekdayRUShort[wd]
	case "ar":
		if long {
			return xlsxWeekdayARLong[wd]
		}
		return xlsxWeekdayARShort[wd]
	case "th":
		if long {
			return xlsxWeekdayTHLong[wd]
		}
		return xlsxWeekdayTHShort[wd]
	case "it":
		if long {
			return xlsxWeekdayITLong[wd]
		}
		return xlsxWeekdayITShort[wd]
	case "pt":
		if long {
			return xlsxWeekdayPTLong[wd]
		}
		return xlsxWeekdayPTShort[wd]
	case "en":
		if long {
			return xlsxWeekdayLong[wd]
		}
		return xlsxWeekdayShort[wd]
	default:
		if forAAA {
			if long {
				return xlsxWeekdayCNLong[wd]
			}
			return xlsxWeekdayCNShort[wd]
		}
		if long {
			return xlsxWeekdayLong[wd]
		}
		return xlsxWeekdayShort[wd]
	}
}

// xlsxLocalizedMonth 按区域代码返回短格式或长格式月份名称
// 入参: month 1基月份(1..12), locale 区域代码, long 是否为长格式
// 返回: string 本地化月份名称
func xlsxLocalizedMonth(month int, locale string, long bool) string {
	if month < 1 || month > 12 {
		month = 1
	}
	idx := month - 1
	switch locale {
	case "ja":
		return xlsxMonthJANames[idx]
	case "ko":
		return xlsxMonthKONames[idx]
	case "cn", "tw":
		return xlsxMonthCNNames[idx]
	case "de":
		if long {
			return xlsxMonthDELong[idx]
		}
		return xlsxMonthDEShort[idx]
	case "fr":
		if long {
			return xlsxMonthFRLong[idx]
		}
		return xlsxMonthFRShort[idx]
	case "es":
		if long {
			return xlsxMonthESLong[idx]
		}
		return xlsxMonthESShort[idx]
	case "ru":
		if long {
			return xlsxMonthRULong[idx]
		}
		return xlsxMonthRUShort[idx]
	case "ar":
		if long {
			return xlsxMonthARLong[idx]
		}
		return xlsxMonthARShort[idx]
	case "th":
		if long {
			return xlsxMonthTHLong[idx]
		}
		return xlsxMonthTHShort[idx]
	case "it":
		if long {
			return xlsxMonthITLong[idx]
		}
		return xlsxMonthITShort[idx]
	case "pt":
		if long {
			return xlsxMonthPTLong[idx]
		}
		return xlsxMonthPTShort[idx]
	default:
		if long {
			return xlsxMonthLongNames[idx]
		}
		return xlsxMonthShortNames[idx]
	}
}

// xlsxFormatNumberSectionLocale 将非负浮点数按单个清洗后的Excel数字格式节与区域规则渲染为完整格式化结果
// 入参: v 非负浮点数值, sec 清洗后的数字格式节, dbNum DBNum转换模式, locale 区域代码
// 返回: xlsxFormattedValue 含会计对齐信息的格式化结果
func xlsxFormatNumberSectionLocale(v float64, sec string, dbNum int, locale string) xlsxFormattedValue {
	if fracRes, ok := xlsxTryFormatFraction(v, sec); ok {
		if dbNum > 0 {
			fracRes.text = xlsxReplaceDigitsDBNumLocale(fracRes.text, dbNum, locale)
		}
		return fracRes
	}
	type fmtToken struct {
		kind byte
		text string
	}
	var tokens []fmtToken
	inQuote := false
	pctCount := 0
	hasSci := false
	sciPlus := false
	sciLower := false
	sciIdx := -1
	dotIdx := -1
	hasNumPlaceholder := false
	for i := 0; i < len(sec); {
		c := sec[i]
		if inQuote {
			start := i
			for i < len(sec) && sec[i] != '"' {
				i++
			}
			tokens = append(tokens, fmtToken{kind: 'L', text: sec[start:i]})
			if i < len(sec) {
				i++
			}
			inQuote = false
			continue
		}
		switch c {
		case '"':
			inQuote = true
			i++
		case '\\', '!':
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				tokens = append(tokens, fmtToken{kind: 'L', text: sec[i+1 : i+1+sz]})
				i += 1 + sz
			} else {
				i++
			}
		case '_':
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				tokens = append(tokens, fmtToken{kind: '_', text: sec[i+1 : i+1+sz]})
				i += 1 + sz
			} else {
				i++
			}
		case '*':
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				tokens = append(tokens, fmtToken{kind: '*', text: sec[i+1 : i+1+sz]})
				i += 1 + sz
			} else {
				i++
			}
		case '0', '#', '?':
			hasNumPlaceholder = true
			tokens = append(tokens, fmtToken{kind: c})
			i++
		case '.':
			if dotIdx < 0 && !hasSci {
				dotIdx = len(tokens)
				tokens = append(tokens, fmtToken{kind: '.'})
			} else {
				tokens = append(tokens, fmtToken{kind: 'L', text: "."})
			}
			i++
		case ',':
			tokens = append(tokens, fmtToken{kind: ','})
			i++
		case '%':
			pctCount++
			tokens = append(tokens, fmtToken{kind: 'L', text: "%"})
			i++
		case 'E', 'e':
			if !hasSci && i+1 < len(sec) && (sec[i+1] == '+' || sec[i+1] == '-') {
				hasSci = true
				sciPlus = sec[i+1] == '+'
				sciLower = c == 'e'
				sciIdx = len(tokens)
				tokens = append(tokens, fmtToken{kind: 'E'})
				i += 2
			} else {
				tokens = append(tokens, fmtToken{kind: 'L', text: sec[i : i+1]})
				i++
			}
		case '/':
			j := i + 1
			for j < len(sec) && sec[j] >= '0' && sec[j] <= '9' {
				j++
			}
			if j > i+1 && j < len(sec) && ((sec[j] >= 'A' && sec[j] <= 'Z') || (sec[j] >= 'a' && sec[j] <= 'z')) {
				for j < len(sec) && ((sec[j] >= 'A' && sec[j] <= 'Z') || (sec[j] >= 'a' && sec[j] <= 'z') || (sec[j] >= '0' && sec[j] <= '9')) {
					j++
				}
				tokens = append(tokens, fmtToken{kind: 'L', text: sec[i:j]})
				i = j
			} else {
				tokens = append(tokens, fmtToken{kind: 'L', text: "/"})
				i++
			}
		default:
			_, sz := utf8.DecodeRuneInString(sec[i:])
			tokens = append(tokens, fmtToken{kind: 'L', text: sec[i : i+sz]})
			i += sz
		}
	}
	if !hasNumPlaceholder {
		var sb strings.Builder
		var fillChar rune
		fillPos := -1
		var fills []xlsxNumFillSlot
		var pads []xlsxNumPad
		for _, tk := range tokens {
			switch tk.kind {
			case 'L':
				sb.WriteString(tk.text)
			case '_':
				if tk.text != "" {
					r, _ := utf8.DecodeRuneInString(tk.text)
					pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: r})
				}
				sb.WriteByte(' ')
			case '*':
				if tk.text != "" {
					r, _ := utf8.DecodeRuneInString(tk.text)
					fillChar = r
					fillPos = sb.Len()
					fills = append(fills, xlsxNumFillSlot{pos: sb.Len(), ch: r})
				}
			}
		}
		return xlsxFormattedValue{text: sb.String(), fillChar: fillChar, fillPos: fillPos, fills: fills, pads: pads}
	}
	for i := 0; i < pctCount; i++ {
		v *= 100.0
	}
	intEnd := len(tokens)
	if dotIdx >= 0 {
		intEnd = dotIdx
	} else if sciIdx >= 0 {
		intEnd = sciIdx
	}
	firstIntPh := -1
	lastIntPh := -1
	var intPhIndices []int
	for i := 0; i < intEnd; i++ {
		if tokens[i].kind == '0' || tokens[i].kind == '#' || tokens[i].kind == '?' {
			if firstIntPh < 0 {
				firstIntPh = i
			}
			lastIntPh = i
			intPhIndices = append(intPhIndices, i)
		}
	}
	fracEnd := len(tokens)
	if sciIdx >= 0 {
		fracEnd = sciIdx
	}
	lastFracPh := -1
	var fracPhIndices []int
	if dotIdx >= 0 {
		for i := dotIdx + 1; i < fracEnd; i++ {
			if tokens[i].kind == '0' || tokens[i].kind == '#' || tokens[i].kind == '?' {
				lastFracPh = i
				fracPhIndices = append(fracPhIndices, i)
			}
		}
	}
	useGrouping := false
	scaleCommas := 0
	for i := 0; i < intEnd; i++ {
		if tokens[i].kind == ',' {
			if lastIntPh >= 0 && i > lastIntPh {
				scaleCommas++
			} else if firstIntPh >= 0 && i > firstIntPh && i < lastIntPh {
				useGrouping = true
			}
		}
	}
	if dotIdx >= 0 {
		tailStart := dotIdx
		if lastFracPh >= 0 {
			tailStart = lastFracPh
		}
		for i := tailStart + 1; i < fracEnd; i++ {
			if tokens[i].kind == ',' {
				scaleCommas++
			}
		}
	}
	for i := 0; i < scaleCommas; i++ {
		v /= 1000.0
	}
	hasInterleavedLit := false
	if firstIntPh >= 0 && lastIntPh > firstIntPh {
		for i := firstIntPh + 1; i < lastIntPh; i++ {
			if tokens[i].kind == 'L' {
				hasInterleavedLit = true
				break
			}
		}
	}
	var expPhIndices []int
	if sciIdx >= 0 {
		for i := sciIdx + 1; i < len(tokens); i++ {
			if tokens[i].kind == '0' || tokens[i].kind == '#' || tokens[i].kind == '?' {
				expPhIndices = append(expPhIndices, i)
			}
		}
	}
	expVal := 0
	mantissa := v
	intDigits := max(1, len(intPhIndices))
	if hasSci && mantissa != 0 {
		expVal = int(math.Floor(math.Log10(mantissa)))
		if intDigits > 1 {
			adj := expVal % intDigits
			if adj < 0 {
				adj += intDigits
			}
			expVal -= adj
		}
		mantissa = mantissa / math.Pow(10, float64(expVal))
	}
	fracCount := len(fracPhIndices)
	intStr, fracStr := xlsxRoundDecimalHalfUp(mantissa, fracCount)
	if hasSci && mantissa != 0 && len(intStr) > intDigits {
		expVal += intDigits
		mantissa = v / math.Pow(10, float64(expVal))
		intStr, fracStr = xlsxRoundDecimalHalfUp(mantissa, fracCount)
	}
	intSlots := make(map[int]string, len(intPhIndices))
	intQPadCount := 0
	if hasInterleavedLit && len(intPhIndices) > 0 {
		numPh := len(intPhIndices)
		digs := intStr
		if digs == "0" {
			allHash := true
			for _, idx := range intPhIndices {
				if tokens[idx].kind == '0' {
					allHash = false
					break
				}
			}
			if allHash {
				digs = ""
			}
		}
		dPos := len(digs) - 1
		for k := numPh - 1; k >= 0; k-- {
			tkIdx := intPhIndices[k]
			if k == 0 {
				if dPos >= 0 {
					intSlots[tkIdx] = digs[:dPos+1]
				} else if tokens[tkIdx].kind == '0' {
					intSlots[tkIdx] = "0"
				} else if tokens[tkIdx].kind == '?' {
					intSlots[tkIdx] = " "
				}
			} else if dPos >= 0 {
				intSlots[tkIdx] = digs[dPos : dPos+1]
				dPos--
			} else if tokens[tkIdx].kind == '0' {
				intSlots[tkIdx] = "0"
			} else if tokens[tkIdx].kind == '?' {
				intSlots[tkIdx] = " "
			}
		}
	} else {
		minIntZeros := 0
		minIntNonHash := 0
		for _, idx := range intPhIndices {
			if tokens[idx].kind == '0' {
				minIntZeros++
				minIntNonHash++
			} else if tokens[idx].kind == '?' {
				minIntNonHash++
			}
		}
		if intStr == "0" && minIntZeros == 0 && len(intPhIndices) > 0 {
			intStr = ""
		} else {
			for len(intStr) < minIntZeros {
				intStr = "0" + intStr
			}
		}
		if minIntNonHash > len(intStr) {
			intQPadCount = minIntNonHash - len(intStr)
		}
		if (dbNum == 1 || dbNum == 2 || dbNum == 4) && !hasSci && intStr != "" {
			intStr = xlsxConvertIntegerDBNumLocale(intStr, dbNum, locale)
		} else {
			if useGrouping && len(intStr) > 3 {
				intStr = xlsxInsertCommas(intStr)
				if locale == "de" || locale == "es" || locale == "it" || locale == "pt" {
					intStr = strings.ReplaceAll(intStr, ",", ".")
				} else if locale == "fr" || locale == "ru" {
					intStr = strings.ReplaceAll(intStr, ",", " ")
				}
			}
			if dbNum > 0 && intStr != "" {
				intStr = xlsxReplaceDigitsDBNumLocale(intStr, dbNum, locale)
			}
		}
	}
	var fracOut strings.Builder
	var fracQPadRel []int
	lastNonZero := len(fracStr) - 1
	for lastNonZero >= 0 && fracStr[lastNonZero] == '0' {
		lastNonZero--
	}
	for i, idx := range fracPhIndices {
		ch := byte('0')
		if i < len(fracStr) {
			ch = fracStr[i]
		}
		switch tokens[idx].kind {
		case '0':
			fracOut.WriteByte(ch)
		case '#':
			if i <= lastNonZero {
				fracOut.WriteByte(ch)
			}
		case '?':
			if i <= lastNonZero {
				fracOut.WriteByte(ch)
			} else {
				fracQPadRel = append(fracQPadRel, fracOut.Len())
				fracOut.WriteByte(' ')
			}
		}
	}
	fracRendered := fracOut.String()
	if dbNum > 0 && fracRendered != "" {
		fracRendered = xlsxReplaceDigitsDBNumLocale(fracRendered, dbNum, locale)
		fracQPadRel = fracQPadRel[:0]
		for pi := 0; pi < len(fracRendered); pi++ {
			if fracRendered[pi] == ' ' {
				fracQPadRel = append(fracQPadRel, pi)
			}
		}
	}
	var sb strings.Builder
	var fillChar rune
	fillPos := -1
	var fills []xlsxNumFillSlot
	var pads []xlsxNumPad
	wroteInt := false
	fracPos := 0
	expWritten := false
	decSep := byte('.')
	if locale == "de" || locale == "fr" || locale == "es" {
		decSep = ','
	}
	for i, tk := range tokens {
		switch tk.kind {
		case 'L':
			sb.WriteString(tk.text)
		case '_':
			if tk.text != "" {
				r, _ := utf8.DecodeRuneInString(tk.text)
				pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: r})
			}
			sb.WriteByte(' ')
		case '*':
			if tk.text != "" {
				r, _ := utf8.DecodeRuneInString(tk.text)
				fillChar = r
				fillPos = sb.Len()
				fills = append(fills, xlsxNumFillSlot{pos: sb.Len(), ch: r})
			}
		case ',':
		case '.':
			if len(fracRendered) > 0 || len(fracPhIndices) > 0 {
				sb.WriteByte(decSep)
			}
		case '0', '#', '?':
			if i < intEnd {
				if hasInterleavedLit {
					if seg, ok := intSlots[i]; ok {
						if seg == " " && tk.kind == '?' {
							pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: '0'})
						} else if dbNum > 0 {
							seg = xlsxReplaceDigitsDBNum(seg, dbNum)
						}
						sb.WriteString(seg)
					}
				} else if !wroteInt {
					for qp := 0; qp < intQPadCount; qp++ {
						pads = append(pads, xlsxNumPad{pos: sb.Len(), ch: '0'})
						sb.WriteByte(' ')
					}
					sb.WriteString(intStr)
					wroteInt = true
				}
			} else if dotIdx >= 0 && i > dotIdx && i < fracEnd {
				if fracPos < len(fracRendered) {
					basePos := sb.Len()
					for _, rel := range fracQPadRel {
						if rel >= fracPos {
							pads = append(pads, xlsxNumPad{pos: basePos + rel - fracPos, ch: '0'})
						}
					}
					sb.WriteString(fracRendered[fracPos:])
					fracPos = len(fracRendered)
				}
			} else if sciIdx >= 0 && i > sciIdx {
				if !expWritten {
					minExp := 0
					for _, ei := range expPhIndices {
						if tokens[ei].kind == '0' {
							minExp++
						}
					}
					ea := expVal
					if ea < 0 {
						ea = -ea
					}
					es := strconv.Itoa(ea)
					for len(es) < minExp {
						es = "0" + es
					}
					sb.WriteString(es)
					expWritten = true
				}
			}
		case 'E':
			if sciLower {
				sb.WriteByte('e')
			} else {
				sb.WriteByte('E')
			}
			if expVal < 0 {
				sb.WriteByte('-')
			} else if sciPlus {
				sb.WriteByte('+')
			}
		}
	}
	return xlsxFormattedValue{text: sb.String(), fillChar: fillChar, fillPos: fillPos, fills: fills, pads: pads}
}

// xlsxTryFormatFraction 检测并按Excel分数格式（如# ?/?、# ??/??、# ?/10、# ??/100）逼近输出最简分数，保留前缀字面量与?等宽对齐并排除单位斜杠误判
// 入参: v 非负浮点数值, sec 清洗后的格式节
// 返回: xlsxFormattedValue 分数格式化结果, bool 是否命中分数格式
func xlsxTryFormatFraction(v float64, sec string) (xlsxFormattedValue, bool) {
	slashIdx := -1
	inQuote := false
	for i := 0; i < len(sec); {
		c := sec[i]
		if !inQuote && (c == '\\' || c == '!' || c == '_' || c == '*') {
			if i+1 < len(sec) {
				_, sz := utf8.DecodeRuneInString(sec[i+1:])
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '"' {
			inQuote = !inQuote
			i++
			continue
		}
		if !inQuote && c == '/' {
			slashIdx = i
			break
		}
		i++
	}
	if slashIdx < 0 {
		return xlsxFormattedValue{}, false
	}
	rawLeft := sec[:slashIdx]
	rightPart := strings.TrimSpace(sec[slashIdx+1:])
	var prefixBuf strings.Builder
	var fills []xlsxNumFillSlot
	var pads []xlsxNumPad
	var fillChar rune
	fillPos := -1
	coreStart := -1
	inQuote = false
	for i := 0; i < len(rawLeft); {
		c := rawLeft[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			} else {
				prefixBuf.WriteByte(c)
			}
			i++
			continue
		}
		if c == '"' {
			inQuote = true
			i++
			continue
		}
		if c == '\\' || c == '!' {
			if i+1 < len(rawLeft) {
				r, sz := utf8.DecodeRuneInString(rawLeft[i+1:])
				prefixBuf.WriteRune(r)
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '_' {
			if i+1 < len(rawLeft) {
				r, sz := utf8.DecodeRuneInString(rawLeft[i+1:])
				pads = append(pads, xlsxNumPad{pos: prefixBuf.Len(), ch: r})
				prefixBuf.WriteByte(' ')
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '*' {
			if i+1 < len(rawLeft) {
				r, sz := utf8.DecodeRuneInString(rawLeft[i+1:])
				fillChar = r
				fillPos = prefixBuf.Len()
				fills = append(fills, xlsxNumFillSlot{pos: prefixBuf.Len(), ch: r})
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '0' || c == '#' || c == '?' {
			coreStart = i
			break
		}
		_, sz := utf8.DecodeRuneInString(rawLeft[i:])
		prefixBuf.WriteString(rawLeft[i : i+sz])
		i += sz
	}
	if coreStart < 0 {
		return xlsxFormattedValue{}, false
	}
	leftPart := strings.TrimSpace(rawLeft[coreStart:])
	if !strings.ContainsAny(leftPart, "0#?") {
		return xlsxFormattedValue{}, false
	}
	var denCore strings.Builder
	var suffixBuf strings.Builder
	var suffixFills []xlsxNumFillSlot
	var suffixPads []xlsxNumPad
	seenDenToken := false
	endedDenToken := false
	inQuote = false
	for i := 0; i < len(rightPart); {
		c := rightPart[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			} else {
				suffixBuf.WriteByte(c)
			}
			i++
			continue
		}
		if c == '"' {
			inQuote = true
			if seenDenToken {
				endedDenToken = true
			}
			i++
			continue
		}
		if c == '\\' || c == '!' {
			if i+1 < len(rightPart) {
				r, sz := utf8.DecodeRuneInString(rightPart[i+1:])
				if seenDenToken {
					endedDenToken = true
					suffixBuf.WriteRune(r)
				} else {
					return xlsxFormattedValue{}, false
				}
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '_' {
			if i+1 < len(rightPart) {
				r, sz := utf8.DecodeRuneInString(rightPart[i+1:])
				if seenDenToken {
					endedDenToken = true
					suffixPads = append(suffixPads, xlsxNumPad{pos: suffixBuf.Len(), ch: r})
					suffixBuf.WriteByte(' ')
				}
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == '*' {
			if i+1 < len(rightPart) {
				r, sz := utf8.DecodeRuneInString(rightPart[i+1:])
				if seenDenToken {
					endedDenToken = true
					suffixFills = append(suffixFills, xlsxNumFillSlot{pos: suffixBuf.Len(), ch: r})
				}
				i += 1 + sz
			} else {
				i++
			}
			continue
		}
		if c == ' ' {
			if seenDenToken {
				endedDenToken = true
			}
			i++
			continue
		}
		if !endedDenToken && ((c >= '0' && c <= '9') || c == '?' || c == '#') {
			seenDenToken = true
			denCore.WriteByte(c)
			i++
			continue
		}
		return xlsxFormattedValue{}, false
	}
	denStr := denCore.String()
	if denStr == "" {
		return xlsxFormattedValue{}, false
	}
	hasPlaceholder := strings.ContainsAny(denStr, "?#")
	hasNonZeroDigit := false
	allDigits := true
	for i := 0; i < len(denStr); i++ {
		ch := denStr[i]
		if ch >= '1' && ch <= '9' {
			hasNonZeroDigit = true
		} else if ch != '0' {
			allDigits = false
		}
	}
	fixedDen := 0
	denDigits := 0
	if allDigits && hasNonZeroDigit && !hasPlaceholder {
		dv, err := strconv.Atoi(denStr)
		if err != nil || dv <= 0 {
			return xlsxFormattedValue{}, false
		}
		fixedDen = dv
	} else if !hasNonZeroDigit {
		denDigits = len(denStr)
	} else {
		return xlsxFormattedValue{}, false
	}
	wholePart := ""
	numPart := leftPart
	if sp := strings.LastIndexByte(leftPart, ' '); sp >= 0 {
		wholePart = strings.TrimSpace(leftPart[:sp])
		numPart = strings.TrimSpace(leftPart[sp+1:])
	}
	hasWhole := wholePart != "" && strings.ContainsAny(wholePart, "0#?")
	whole := 0
	rem := v
	if hasWhole {
		whole = int(math.Floor(v))
		rem = v - float64(whole)
	}
	var num, den int
	if fixedDen > 0 {
		den = fixedDen
		num = int(math.Round(rem * float64(den)))
		if hasWhole && num >= den {
			whole += num / den
			num %= den
		}
	} else {
		maxDen := 1
		limDigits := denDigits
		if limDigits < 1 {
			limDigits = 1
		}
		if limDigits > 7 {
			limDigits = 7
		}
		for i := 0; i < limDigits; i++ {
			maxDen *= 10
		}
		maxDen--
		num, den = xlsxBestFraction(rem, maxDen)
		if hasWhole && num >= den {
			whole += num / den
			num %= den
		}
	}
	prefix := prefixBuf.String()
	suf := suffixBuf.String()
	numQ := strings.Count(numPart, "?")
	denQ := strings.Count(denStr, "?")
	padNum := func(n int) string {
		s := strconv.Itoa(n)
		if numQ > len(s) {
			return strings.Repeat(" ", numQ-len(s)) + s
		}
		return s
	}
	padDen := func(d int) string {
		s := strconv.Itoa(d)
		if denQ > len(s) {
			return s + strings.Repeat(" ", denQ-len(s))
		}
		return s
	}
	makeRes := func(body string) xlsxFormattedValue {
		baseOff := len(prefix) + len(body)
		allFills := append([]xlsxNumFillSlot(nil), fills...)
		fc, fp := fillChar, fillPos
		for _, sf := range suffixFills {
			pos := baseOff + sf.pos
			fc = sf.ch
			fp = pos
			allFills = append(allFills, xlsxNumFillSlot{pos: pos, ch: sf.ch})
		}
		allPads := append([]xlsxNumPad(nil), pads...)
		for _, sp := range suffixPads {
			allPads = append(allPads, xlsxNumPad{pos: baseOff + sp.pos, ch: sp.ch})
		}
		return xlsxFormattedValue{text: prefix + body + suf, fillChar: fc, fillPos: fp, fills: allFills, pads: allPads}
	}
	if hasWhole {
		if num == 0 {
			if whole == 0 && !strings.Contains(wholePart, "0") {
				return makeRes("0"), true
			}
			if numQ > 0 || denQ > 0 {
				padTotal := 1 + max(numQ, 1) + 1 + max(denQ, 1)
				return makeRes(strconv.Itoa(whole) + strings.Repeat(" ", padTotal)), true
			}
			return makeRes(strconv.Itoa(whole)), true
		}
		if whole == 0 && !strings.Contains(wholePart, "0") {
			return makeRes(padNum(num) + "/" + padDen(den)), true
		}
		return makeRes(strconv.Itoa(whole) + " " + padNum(num) + "/" + padDen(den)), true
	}
	if num == 0 && strings.Contains(numPart, "#") && !strings.Contains(numPart, "0") {
		return makeRes("0"), true
	}
	return makeRes(padNum(num) + "/" + padDen(den)), true
}

// xlsxBestFraction 使用连分数与半收敛法在1..maxDen范围内对数时间求解非负浮点数的最简有理近似
// 入参: x 非负小数部分, maxDen 允许的最大分母
// 返回: int 近似分子, int 近似分母
func xlsxBestFraction(x float64, maxDen int) (int, int) {
	if x <= 0 || maxDen < 1 {
		return 0, 1
	}
	if x >= 1 {
		intP := math.Floor(x)
		frac := x - intP
		fn, fd := xlsxBestFraction(frac, maxDen)
		return int(intP)*fd + fn, fd
	}
	p0, q0 := 0, 1
	p1, q1 := 1, 0
	rem := x
	for iter := 0; iter < 64; iter++ {
		a := int(math.Floor(rem))
		p2 := a*p1 + p0
		q2 := a*q1 + q0
		if q2 > maxDen {
			bestP, bestQ := p1, q1
			bestE := math.Abs(x - float64(p1)/float64(q1))
			k := (maxDen - q0) / q1
			for _, ck := range []int{k, k - 1} {
				if ck >= 0 {
					sp := ck*p1 + p0
					sq := ck*q1 + q0
					if sq > 0 && sq <= maxDen {
						se := math.Abs(x - float64(sp)/float64(sq))
						if se < bestE-1e-12 {
							bestE = se
							bestP = sp
							bestQ = sq
						}
					}
				}
			}
			return bestP, bestQ
		}
		if math.Abs(x-float64(p2)/float64(q2)) < 1e-12 {
			return p2, q2
		}
		diff := rem - float64(a)
		if diff < 1e-12 {
			return p2, q2
		}
		p0, q0 = p1, q1
		p1, q1 = p2, q2
		rem = 1.0 / diff
	}
	return p1, q1
}

// xlsxApplyDBNumNumberLocale 按指定区域对数字文本应用DBNum1..4进位与逐位数字转换
// 入参: s 数字格式文本, dbNum DBNum转换模式(1..4), locale 区域语言代码
// 返回: string 转换后的东亚数字文本
func xlsxApplyDBNumNumberLocale(s string, dbNum int, locale string) string {
	if dbNum == 3 {
		return xlsxReplaceDigitsDBNumLocale(s, 3, locale)
	}
	if strings.ContainsAny(s, "Ee/") {
		return xlsxReplaceDigitsDBNumLocale(s, dbNum, locale)
	}
	prefix := ""
	work := s
	if strings.HasPrefix(work, "-") {
		prefix = "-"
		work = work[1:]
	}
	if dot := strings.IndexByte(work, '.'); dot >= 0 {
		return prefix + xlsxConvertIntegerDBNumLocale(work[:dot], dbNum, locale) + "." + xlsxReplaceDigitsDBNumLocale(work[dot+1:], dbNum, locale)
	}
	return prefix + xlsxConvertIntegerDBNumLocale(work, dbNum, locale)
}

// xlsxReplaceDigitsDBNum 将字符串中所有ASCII数字逐位替换为DBNum1..4对应字符
// 入参: s 原始字符串, dbNum DBNum转换模式(1..4)
// 返回: string 逐位替换数字后的字符串
func xlsxReplaceDigitsDBNum(s string, dbNum int) string {
	return xlsxReplaceDigitsDBNumLocale(s, dbNum, "")
}

// xlsxReplaceDigitsDBNumLocale 按区域将字符串中所有ASCII数字逐位替换为DBNum1..4对应字符（区分简/繁/日/韩）
// 入参: s 原始字符串, dbNum DBNum转换模式(1..4), locale 区域语言代码
// 返回: string 逐位替换数字后的字符串
func xlsxReplaceDigitsDBNumLocale(s string, dbNum int, locale string) string {
	var table *[10]rune
	switch dbNum {
	case 1:
		if locale == "ko" {
			table = &xlsxDBNum4Digits
		} else {
			table = &xlsxDBNum1Digits
		}
	case 2:
		switch locale {
		case "tw":
			table = &xlsxDBNum2TWDigits
		case "ja":
			table = &xlsxDBNum2JADigits
		default:
			table = &xlsxDBNum2Digits
		}
	case 3:
		table = &xlsxDBNum3Digits
	case 4:
		table = &xlsxDBNum4Digits
	default:
		return s
	}
	var sb strings.Builder
	for _, r := range s {
		if r >= '0' && r <= '9' {
			sb.WriteRune(table[r-'0'])
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// xlsxConvertIntegerDBNum 将十进制非负整数字符串安全转换为中文一二三(DBNum1)、财务壹贰叁(DBNum2)、全角(DBNum3)或韩语(DBNum4)
// 入参: digits 十进制数字字符串（遇非数字字符安全降级不越界）, dbNum DBNum转换模式(1..4)
// 返回: string 转换后的东亚或全角整数文本
func xlsxConvertIntegerDBNum(digits string, dbNum int) string {
	return xlsxConvertIntegerDBNumLocale(digits, dbNum, "")
}

// xlsxConvertIntegerDBNumLocale 按区域语言将十进制非负整数安全转换为简/繁/日/韩大小写数字文本
// 入参: digits 十进制数字字符串, dbNum DBNum转换模式(1..4), locale 区域语言代码(cn/tw/ja/ko)
// 返回: string 转换后的整数文本
func xlsxConvertIntegerDBNumLocale(digits string, dbNum int, locale string) string {
	if dbNum == 3 {
		return xlsxReplaceDigitsDBNumLocale(digits, 3, locale)
	}
	prefix := ""
	work := digits
	if strings.HasPrefix(work, "-") {
		prefix = "-"
		work = work[1:]
	}
	for i := 0; i < len(work); i++ {
		if work[i] < '0' || work[i] > '9' {
			return prefix + xlsxReplaceDigitsDBNumLocale(work, dbNum, locale)
		}
	}
	s := strings.TrimLeft(work, "0")
	if s == "" {
		if dbNum == 4 || locale == "ko" {
			return prefix + "영"
		}
		if dbNum == 2 {
			return prefix + "零"
		}
		return prefix + "〇"
	}
	if len(s) > 16 {
		return prefix + xlsxReplaceDigitsDBNumLocale(s, dbNum, locale)
	}
	var nums [10]rune
	var units [4]string
	var bigUnits [4]string
	isKorean := dbNum == 4 || (dbNum == 1 && locale == "ko")
	if isKorean {
		nums = xlsxDBNum4Digits
		units = [4]string{"", "십", "백", "천"}
		bigUnits = [4]string{"", "만", "억", "조"}
	} else if dbNum == 2 {
		switch locale {
		case "tw":
			nums = xlsxDBNum2TWDigits
			units = [4]string{"", "拾", "佰", "仟"}
			bigUnits = [4]string{"", "萬", "億", "兆"}
		case "ja":
			nums = xlsxDBNum2JADigits
			units = [4]string{"", "拾", "百", "阡"}
			bigUnits = [4]string{"", "萬", "億", "兆"}
		default:
			nums = xlsxDBNum2Digits
			units = [4]string{"", "拾", "佰", "仟"}
			bigUnits = [4]string{"", "万", "亿", "兆"}
		}
	} else {
		nums = xlsxDBNum1Digits
		units = [4]string{"", "十", "百", "千"}
		if locale == "tw" {
			bigUnits = [4]string{"", "萬", "億", "兆"}
		} else if locale == "ja" {
			bigUnits = [4]string{"", "万", "億", "兆"}
		} else {
			bigUnits = [4]string{"", "万", "亿", "兆"}
		}
	}
	zeroStr := string(nums[0])
	if dbNum == 1 && !isKorean {
		zeroStr = "〇"
	}
	n := len(s)
	nGroups := (n + 3) / 4
	var out strings.Builder
	out.WriteString(prefix)
	needZero := false
	for g := 0; g < nGroups; g++ {
		end := n - (nGroups-1-g)*4
		start := end - 4
		if start < 0 {
			start = 0
		}
		part := s[start:end]
		groupHasNonZero := false
		leadingZero := false
		var gBuf strings.Builder
		gZero := false
		for i := 0; i < len(part); i++ {
			if part[i] < '0' || part[i] > '9' {
				continue
			}
			d := part[i] - '0'
			pos := len(part) - 1 - i
			if d == 0 {
				if groupHasNonZero {
					gZero = true
				} else {
					leadingZero = true
				}
				continue
			}
			if gZero && !isKorean {
				gBuf.WriteString(zeroStr)
				gZero = false
			}
			omitOne := (dbNum == 1 && !isKorean && d == 1 && pos == 1 && g == 0 && len(part) == 2 && !groupHasNonZero) || (isKorean && d == 1 && pos > 0)
			if !omitOne {
				gBuf.WriteRune(nums[d])
			}
			gBuf.WriteString(units[pos])
			groupHasNonZero = true
		}
		if groupHasNonZero {
			if !isKorean && (needZero || (out.Len() > len(prefix) && leadingZero)) {
				out.WriteString(zeroStr)
				needZero = false
			}
			out.WriteString(gBuf.String())
			bIdx := nGroups - 1 - g
			if bIdx < len(bigUnits) {
				out.WriteString(bigUnits[bIdx])
			}
		} else if out.Len() > len(prefix) {
			needZero = true
		}
	}
	return out.String()
}

// xlsxInsertCommas 仅对十进制整数数字本体每三位插入千分位逗号并安全保留可选正负号前缀
// 入参: digits 十进制整数字符串
// 返回: string 插入千分位逗号后的字符串
func xlsxInsertCommas(digits string) string {
	prefix := ""
	body := digits
	if strings.HasPrefix(body, "-") || strings.HasPrefix(body, "+") {
		prefix = body[:1]
		body = body[1:]
	}
	n := len(body)
	if n <= 3 {
		return prefix + body
	}
	var sb strings.Builder
	sb.WriteString(prefix)
	rem := n % 3
	if rem > 0 {
		sb.WriteString(body[:rem])
	}
	for i := rem; i < n; i += 3 {
		if i > 0 {
			sb.WriteByte(',')
		}
		sb.WriteString(body[i : i+3])
	}
	return sb.String()
}

// xlsxScanSortState 扫描<sortState>及其<sortCondition>子元素为完整排序状态模型
// 入参: sc XML扫描器
// 返回: *SheetSortState 解析得到的排序状态指针
func xlsxScanSortState(sc *xmlScanner) *SheetSortState {
	ss := &SheetSortState{
		Ref:           sc.attrValue("ref"),
		CaseSensitive: parseXMLBoolAttr(sc.attrValue("caseSensitive")),
		ColumnSort:    parseXMLBoolAttr(sc.attrValue("columnSort")),
		SortMethod:    sc.attrValue("sortMethod"),
	}
	if sc.kind != xmlStart {
		return ss
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("sortCondition") {
				cond := SheetSortCondition{
					Ref:        sc.attrValue("ref"),
					Descending: parseXMLBoolAttr(sc.attrValue("descending")),
					SortBy:     sc.attrValue("sortBy"),
					CustomList: decodeXString(sc.attrValue("customList")),
					IconSet:    sc.attrValue("iconSet"),
				}
				if dxfID, ok := parseIntBytes(attrOrEmpty(sc, "dxfId")); ok {
					cond.DxfID = int(dxfID)
					cond.HasDxfID = true
				}
				if iconID, ok := parseIntBytes(attrOrEmpty(sc, "iconId")); ok {
					cond.IconID = int(iconID)
				}
				ss.Conditions = append(ss.Conditions, cond)
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ss
}

// xlsxScanAutoFilter 扫描<autoFilter>中的ref、全部filterColumn子条件与sortState排序状态
// 入参: sc XML扫描器
// 返回: *SheetAutoFilter 完整自动筛选模型指针
func xlsxScanAutoFilter(sc *xmlScanner) *SheetAutoFilter {
	af := &SheetAutoFilter{Ref: sc.attrValue("ref")}
	if sc.kind != xmlStart {
		return af
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if depth == 1 && loc == "filterColumn" {
				fc := xlsxScanFilterColumn(sc)
				af.FilterColumns = append(af.FilterColumns, fc)
				continue
			}
			if depth == 1 && loc == "sortState" {
				af.SortState = xlsxScanSortState(sc)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return af
}

// xlsxScanFilterColumn 扫描单个<filterColumn>中的值筛选、日期分组、自定义条件、Top10、动态、颜色与图标筛选
// 入参: sc XML扫描器
// 返回: SheetFilterColumn 单列筛选条件模型
func xlsxScanFilterColumn(sc *xmlScanner) SheetFilterColumn {
	fc := SheetFilterColumn{
		HiddenButton: parseXMLBoolAttr(sc.attrValue("hiddenButton")),
	}
	if cid, ok := parseIntBytes(attrOrEmpty(sc, "colId")); ok {
		fc.ColID = int(cid)
	}
	if sb, ok := sc.attrString("showButton"); ok {
		v := parseXMLBoolAttr(sb)
		fc.ShowButton = &v
	}
	if sc.kind != xmlStart {
		return fc
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "filters":
				if parseXMLBoolAttr(sc.attrValue("blank")) {
					fc.Blank = true
				}
			case "filter":
				fc.Values = append(fc.Values, decodeXString(sc.attrValue("val")))
			case "dateGroupItem":
				dg := SheetFilterDateGroup{
					DateTimeGrouping: sc.attrValue("dateTimeGrouping"),
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "year")); ok {
					dg.Year = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "month")); ok {
					dg.Month = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "day")); ok {
					dg.Day = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "hour")); ok {
					dg.Hour = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "minute")); ok {
					dg.Minute = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "second")); ok {
					dg.Second = int(v)
				}
				fc.DateGroups = append(fc.DateGroups, dg)
			case "customFilters":
				fc.CustomAnd = parseXMLBoolAttr(sc.attrValue("and"))
			case "customFilter":
				op := sc.attrValue("operator")
				if op == "" {
					op = "equal"
				}
				fc.CustomFilters = append(fc.CustomFilters, SheetFilterCustomCriterion{
					Operator: op,
					Val:      decodeXString(sc.attrValue("val")),
				})
			case "top10":
				t10 := &SheetFilterTop10{Top: true, Val: 10}
				if ts, ok := sc.attrString("top"); ok {
					t10.Top = parseXMLBoolAttr(ts)
				}
				if ps, ok := sc.attrString("percent"); ok {
					t10.Percent = parseXMLBoolAttr(ps)
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
					t10.Val = v
				}
				if fv, ok := parseFloatBytes(attrOrEmpty(sc, "filterVal")); ok && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
					t10.FilterVal = fv
				}
				fc.Top10 = t10
			case "dynamicFilter":
				df := &SheetFilterDynamic{
					Type:   sc.attrValue("type"),
					ValISO: sc.attrValue("valIso"),
					MaxISO: sc.attrValue("maxValIso"),
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
					df.Val = v
					df.HasVal = true
				}
				if mv, ok := parseFloatBytes(attrOrEmpty(sc, "maxVal")); ok && !math.IsNaN(mv) && !math.IsInf(mv, 0) {
					df.MaxVal = mv
					df.HasMax = true
				}
				fc.DynamicFilter = df
			case "colorFilter":
				cf := &SheetFilterColor{CellColor: true}
				if id, ok := parseIntBytes(attrOrEmpty(sc, "dxfId")); ok {
					cf.DxfID = int(id)
					cf.HasDxfID = true
				}
				if cc, ok := sc.attrString("cellColor"); ok {
					cf.CellColor = parseXMLBoolAttr(cc)
				}
				fc.ColorFilter = cf
			case "iconFilter":
				icf := &SheetFilterIcon{IconSet: sc.attrValue("iconSet")}
				if id, ok := parseIntBytes(attrOrEmpty(sc, "iconId")); ok {
					icf.IconID = int(id)
				}
				fc.IconFilter = icf
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return fc
}

// xlsxParseTableXML 解析xl/tables/tableN.xml中的超级表范围、完整列定义、表内筛选排序、表头汇总与样式开关
// 入参: data tableN.xml原始字节
// 返回: SheetTable 超级表定义, bool 是否解析成功
func xlsxParseTableXML(data []byte) (SheetTable, bool) {
	if len(data) == 0 {
		return SheetTable{}, false
	}
	sc := newXMLScanner(data)
	tbl := SheetTable{
		HeaderRowCount: 1,
		TotalsRowShown: true,
	}
	found := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "table":
			found = true
			if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
				tbl.ID = int(id)
			}
			tbl.Name = decodeXString(sc.attrValue("name"))
			tbl.DisplayName = decodeXString(sc.attrValue("displayName"))
			tbl.tableType = strings.TrimSpace(sc.attrValue("tableType"))
			if m, ok := xlsxParseRangeRef(sc.attrValue("ref")); ok {
				tbl.Ref = m
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "headerRowCount")); ok && v >= 0 {
				tbl.HeaderRowCount = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "totalsRowCount")); ok && v >= 0 {
				tbl.TotalsRowCount = int(v)
			}
			if s, ok := sc.attrString("totalsRowShown"); ok {
				tbl.TotalsRowShown = parseXMLBoolAttr(s)
			}
		case "autoFilter":
			tbl.AutoFilter = xlsxScanAutoFilter(sc)
		case "sortState":
			tbl.SortState = xlsxScanSortState(sc)
		case "tableColumn":
			colDef := SheetTableColumn{
				Name:              decodeXString(sc.attrValue("name")),
				TotalsRowLabel:    decodeXString(sc.attrValue("totalsRowLabel")),
				TotalsRowFunction: sc.attrValue("totalsRowFunction"),
			}
			if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
				colDef.ID = int(id)
			} else {
				colDef.ID = len(tbl.ColumnDefs) + 1
			}
			if id, ok := parseIntBytes(attrOrEmpty(sc, "headerRowDxfId")); ok {
				colDef.HeaderRowDxfID = int(id)
				colDef.HasHeaderRowDxfID = true
			}
			if id, ok := parseIntBytes(attrOrEmpty(sc, "dataDxfId")); ok {
				colDef.DataDxfID = int(id)
				colDef.HasDataDxfID = true
			}
			if id, ok := parseIntBytes(attrOrEmpty(sc, "totalsRowDxfId")); ok {
				colDef.TotalsRowDxfID = int(id)
				colDef.HasTotalsRowDxfID = true
			}
			if qfid, ok := parseIntBytes(attrOrEmpty(sc, "queryTableFieldId")); ok && qfid > 0 {
				colDef.queryTableFieldID = int(qfid)
			}
			if sc.kind == xmlStart {
				cDepth := 1
				for cDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if cDepth == 1 && sc.kind == xmlStart {
							switch string(sc.local) {
							case "calculatedColumnFormula":
								colDef.CalculatedColumnFormula = strings.TrimSpace(decodeXString(sc.readElementText()))
								continue
							case "totalsRowFormula":
								colDef.TotalsRowFormula = strings.TrimSpace(decodeXString(sc.readElementText()))
								continue
							}
						}
						if sc.kind == xmlStart {
							cDepth++
						}
					case xmlEnd:
						cDepth--
					}
				}
			}
			tbl.Columns = append(tbl.Columns, colDef.Name)
			tbl.ColumnDefs = append(tbl.ColumnDefs, colDef)
		case "tableStyleInfo":
			tbl.StyleName = sc.attrValue("name")
			if s, ok := sc.attrString("showFirstColumn"); ok {
				tbl.ShowFirstColumn = parseXMLBoolAttr(s)
			}
			if s, ok := sc.attrString("showLastColumn"); ok {
				tbl.ShowLastColumn = parseXMLBoolAttr(s)
			}
			if s, ok := sc.attrString("showRowStripes"); ok {
				tbl.ShowRowStripes = parseXMLBoolAttr(s)
			}
			if s, ok := sc.attrString("showColumnStripes"); ok {
				tbl.ShowColumnStripes = parseXMLBoolAttr(s)
			}
		}
	}
	return tbl, found
}

// xlsxParseCommentVMLMeta 解析传统批注VML中的单元格坐标、显示状态与Anchor精确锚点位置尺寸
// 入参: data vmlDrawingN.vml原始XML字节
// 返回: map[xlsxMergeKey]xlsxCommentVMLMeta 按0基行列索引的批注VML元数据表
func xlsxParseCommentVMLMeta(data []byte) map[xlsxMergeKey]xlsxCommentVMLMeta {
	if len(data) == 0 {
		return nil
	}
	out := make(map[xlsxMergeKey]xlsxCommentVMLMeta)
	sc := newXMLScanner(data)
	inShape := false
	inClient := false
	isNote := false
	var cur xlsxCommentVMLMeta
	cur.row = -1
	cur.col = -1
	shapeDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if !inShape && loc == "shape" {
				cur = xlsxCommentVMLMeta{row: -1, col: -1}
				isNote = false
				inClient = false
				styleAttr := strings.ToLower(sc.attrValue("style"))
				if strings.Contains(styleAttr, "visibility:visible") {
					cur.visible = true
					cur.hasVis = true
				} else if strings.Contains(styleAttr, "visibility:hidden") {
					cur.visible = false
					cur.hasVis = true
				}
				if sc.kind == xmlStart {
					inShape = true
					shapeDepth = 1
				}
				continue
			}
			if inShape {
				if loc == "ClientData" {
					if strings.EqualFold(sc.attrValue("ObjectType"), "Note") {
						isNote = true
						inClient = sc.kind == xmlStart
					}
				} else if inClient && isNote {
					switch loc {
					case "Row":
						if sc.kind == xmlStart {
							if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil && v >= 0 {
								cur.row = v
							}
							continue
						}
					case "Column":
						if sc.kind == xmlStart {
							if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil && v >= 0 {
								cur.col = v
							}
							continue
						}
					case "Visible":
						cur.visible = true
						cur.hasVis = true
						if sc.kind == xmlStart {
							txt := strings.TrimSpace(sc.readElementText())
							if txt != "" && !parseXMLBoolAttr(txt) {
								cur.visible = false
							}
							continue
						}
					case "Anchor":
						if sc.kind == xmlStart {
							parts := strings.Split(sc.readElementText(), ",")
							if len(parts) >= 8 {
								var vals [8]int
								okAll := true
								for pi := 0; pi < 8; pi++ {
									v, err := strconv.Atoi(strings.TrimSpace(parts[pi]))
									if err != nil {
										okAll = false
										break
									}
									vals[pi] = v
								}
								if okAll {
									cur.hasAnchor = true
									cur.fromCol = vals[0]
									cur.fromColOff = float64(vals[1]) * 72.0 / 96.0
									cur.fromRow = vals[2]
									cur.fromRowOff = float64(vals[3]) * 72.0 / 96.0
									cur.toCol = vals[4]
									cur.toColOff = float64(vals[5]) * 72.0 / 96.0
									cur.toRow = vals[6]
									cur.toRowOff = float64(vals[7]) * 72.0 / 96.0
								}
							}
							continue
						}
					}
				}
				if sc.kind == xmlStart {
					shapeDepth++
				}
			}
		case xmlEnd:
			if inShape {
				if string(sc.local) == "ClientData" {
					inClient = false
				}
				shapeDepth--
				if shapeDepth <= 0 {
					if isNote && cur.row >= 0 && cur.col >= 0 {
						if !cur.hasVis {
							cur.visible = false
							cur.hasVis = true
						}
						out[xlsxMergeKey{row: cur.row, col: cur.col}] = cur
					}
					inShape = false
					inClient = false
					isNote = false
				}
			}
		}
	}
	return out
}

// xlsxParseCommentsXML 解析xl/commentsN.xml中的作者列表与富文本批注集合
// 入参: data commentsN.xml原始字节, theme 主题配色数据, pal 64色索引调色板
// 返回: []SheetComment 传统单元格批注切片
func xlsxParseCommentsXML(data []byte, theme *themeData, pal *[64][3]uint8) []SheetComment {
	if len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	var authors []string
	var out []SheetComment
	var cur SheetComment
	inComment := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "author":
				if sc.kind == xmlStart {
					authors = append(authors, decodeXString(sc.readElementText()))
				}
			case "comment":
				ref := sc.attrValue("ref")
				r, c, ok := xlsxParseCellRef(ref)
				if !ok {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				author := ""
				if aid, aok := parseIntBytes(attrOrEmpty(sc, "authorId")); aok && aid >= 0 && int(aid) < len(authors) {
					author = authors[aid]
				}
				cur = SheetComment{Row: r, Col: c, Author: author}
				if sc.kind == xmlStart {
					inComment = true
				} else {
					out = append(out, cur)
				}
			case "text":
				if inComment && sc.kind == xmlStart {
					txt, runs, _ := xlsxScanRichStringBlock(sc, theme, pal)
					cur.Text = txt
					cur.RichText = runs
				}
			}
		case xmlEnd:
			if inComment && sc.isLocal("comment") {
				out = append(out, cur)
				inComment = false
			}
		}
	}
	return out
}

// xlsxParsePersonsXML 解析Office 365作者目录部件xl/persons/person.xml
// 入参: data person.xml原始字节
// 返回: []WorkbookCommentPerson 作者档案列表, map[string]WorkbookCommentPerson 按作者ID索引的档案映射
func xlsxParsePersonsXML(data []byte) ([]WorkbookCommentPerson, map[string]WorkbookCommentPerson) {
	if len(data) == 0 {
		return nil, nil
	}
	sc := newXMLScanner(data)
	var list []WorkbookCommentPerson
	byID := make(map[string]WorkbookCommentPerson)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("person") {
			cp := WorkbookCommentPerson{
				ID:          sc.attrValue("id"),
				DisplayName: decodeXString(sc.attrValue("displayName")),
				UserID:      decodeXString(sc.attrValue("userId")),
				ProviderID:  sc.attrValue("providerId"),
			}
			if cp.ID != "" {
				list = append(list, cp)
				byID[cp.ID] = cp
				byID[strings.ToLower(cp.ID)] = cp
			}
		}
	}
	return list, byID
}

// xlsxParseThreadedCommentsXML 解析Office 365线程批注部件xl/threadedComments/*.xml并映射作者显示名
// 入参: data 线程批注XML原始字节, persons 作者ID到档案的映射
// 返回: []SheetComment 现代线程批注切片
func xlsxParseThreadedCommentsXML(data []byte, persons map[string]WorkbookCommentPerson) []SheetComment {
	if len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	var out []SheetComment
	var cur SheetComment
	inTC := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "threadedComment":
				ref := sc.attrValue("ref")
				r, c, ok := xlsxParseCellRef(ref)
				if !ok {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				pid := sc.attrValue("personId")
				author := pid
				if p, pok := persons[pid]; pok && p.DisplayName != "" {
					author = p.DisplayName
				} else if p, pok := persons[strings.ToLower(pid)]; pok && p.DisplayName != "" {
					author = p.DisplayName
				}
				cur = SheetComment{
					Row:      r,
					Col:      c,
					Author:   author,
					Threaded: true,
					ID:       sc.attrValue("id"),
					ParentID: sc.attrValue("parentId"),
					PersonID: pid,
					Done:     parseXMLBoolAttr(sc.attrValue("done")),
					Date:     sc.attrValue("dT"),
				}
				if sc.kind == xmlStart {
					inTC = true
				} else {
					out = append(out, cur)
				}
			case "text":
				if inTC && sc.kind == xmlStart {
					cur.Text = decodeXString(sc.readElementText())
				}
			case "mention":
				if inTC {
					m := SheetCommentMention{
						PersonID:  sc.attrValue("mentionpersonId"),
						MentionID: sc.attrValue("mentionId"),
					}
					if si, ok := parseIntBytes(attrOrEmpty(sc, "startIndex")); ok {
						m.StartIndex = int(si)
					}
					if ln, ok := parseIntBytes(attrOrEmpty(sc, "length")); ok {
						m.Length = int(ln)
					}
					cur.Mentions = append(cur.Mentions, m)
				}
			}
		case xmlEnd:
			if inTC && sc.isLocal("threadedComment") {
				out = append(out, cur)
				inTC = false
			}
		}
	}
	return out
}

// xlsxIsThreadedCommentFallback 判断传统批注文本是否为Excel 365线程批注自动生成的多语言向下兼容回退占位文本
// 入参: text 传统批注纯文本
// 返回: bool 是否为线程批注回退占位文本
func xlsxIsThreadedCommentFallback(text string) bool {
	if text == "" {
		return false
	}
	low := strings.ToLower(text)
	if strings.Contains(low, "go.microsoft.com/fwlink/?linkid=870924") {
		return true
	}
	markers := []string{
		"[threaded comment]",
		"[线程批注]",
		"[執行緒註解]",
		"[スレッド形式のコメント]",
		"[스레드된 메모]",
		"[kommentar mit thread",
		"[commentaire thread",
		"[comentario con hilo]",
		"[commento con thread]",
		"[комментарий с цепочкой]",
		"[comentário encadeado]",
		"[wątek komentarza]",
		"[trådad kommentar]",
		"[trådet kommentar]",
		"[gespreksopmerking]",
	}
	for _, m := range markers {
		if strings.Contains(low, m) {
			return true
		}
	}
	return false
}

// xlsxParseMetadataXML 解析xl/metadata.xml中的XLDAPR动态数组属性、XLRICHVALUE二级间接寻址映射与XLPYTHON元数据索引
// 入参: data metadata.xml原始字节
// 返回: *xlsxMetadataInfo 元数据索引映射对象
func xlsxParseMetadataXML(data []byte) *xlsxMetadataInfo {
	info := &xlsxMetadataInfo{
		dynamicArrayCM: make(map[int]xlsxDynamicArrayProp),
		richValueVM:    make(map[int]int),
		pythonCM:       make(map[int]bool),
		pythonVM:       make(map[int]bool),
	}
	if len(data) == 0 {
		return info
	}
	sc := newXMLScanner(data)
	var types []string
	inSection := ""
	futureName := ""
	inFutureBK := false
	curFutureRV := -1
	curDAPR := xlsxDynamicArrayProp{fDynamic: true}
	cmIdx := 0
	vmIdx := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "metadataTypes", "cellMetadata", "valueMetadata":
				if sc.kind == xmlStart {
					inSection = loc
				}
			case "futureMetadata":
				if sc.kind == xmlStart {
					inSection = "futureMetadata"
					futureName = strings.ToUpper(strings.TrimSpace(sc.attrValue("name")))
				}
			case "metadataType":
				if inSection == "metadataTypes" {
					types = append(types, strings.ToUpper(strings.TrimSpace(sc.attrValue("name"))))
				}
			case "bk":
				switch inSection {
				case "cellMetadata":
					cmIdx++
				case "valueMetadata":
					vmIdx++
				case "futureMetadata":
					curFutureRV = -1
					curDAPR = xlsxDynamicArrayProp{fDynamic: true}
					if sc.kind == xmlStart {
						inFutureBK = true
					} else {
						if futureName == "XLRICHVALUE" {
							info.futureRichValMap = append(info.futureRichValMap, -1)
						} else if futureName == "XLDAPR" {
							info.futureDAPRProps = append(info.futureDAPRProps, curDAPR)
						}
					}
				}
			case "rvb":
				if inSection == "futureMetadata" && inFutureBK && futureName == "XLRICHVALUE" {
					if rvI, ok := parseIntBytes(attrOrEmpty(sc, "i")); ok && rvI >= 0 {
						curFutureRV = int(rvI)
					}
				}
			case "dynamicArrayProperties":
				if inSection == "futureMetadata" && inFutureBK && futureName == "XLDAPR" {
					if s, ok := sc.attrString("fDynamic"); ok {
						curDAPR.fDynamic = parseXMLBoolAttr(s)
					}
					if s, ok := sc.attrString("fCollapsed"); ok {
						curDAPR.fCollapsed = parseXMLBoolAttr(s)
					}
				}
			case "rc":
				tVal, okT := parseIntBytes(attrOrEmpty(sc, "t"))
				vVal, okV := parseIntBytes(attrOrEmpty(sc, "v"))
				if !okT || tVal < 1 || int(tVal) > len(types) {
					continue
				}
				tName := types[tVal-1]
				if inSection == "cellMetadata" && cmIdx > 0 {
					switch tName {
					case "XLDAPR":
						prop := xlsxDynamicArrayProp{fDynamic: true}
						if okV && vVal >= 0 && int(vVal) < len(info.futureDAPRProps) {
							prop = info.futureDAPRProps[int(vVal)]
						}
						info.dynamicArrayCM[cmIdx] = prop
					case "XLPYTHON":
						info.pythonCM[cmIdx] = true
					}
				} else if inSection == "valueMetadata" && vmIdx > 0 {
					switch tName {
					case "XLRICHVALUE":
						if okV && vVal >= 0 {
							rvIdx := int(vVal)
							if rvIdx < len(info.futureRichValMap) && info.futureRichValMap[rvIdx] >= 0 {
								rvIdx = info.futureRichValMap[rvIdx]
							}
							info.richValueVM[vmIdx] = rvIdx
						}
					case "XLPYTHON":
						info.pythonVM[vmIdx] = true
					}
				}
			}
		case xmlEnd:
			loc := string(sc.local)
			if inSection == "futureMetadata" && inFutureBK && loc == "bk" {
				if futureName == "XLRICHVALUE" {
					info.futureRichValMap = append(info.futureRichValMap, curFutureRV)
				} else if futureName == "XLDAPR" {
					info.futureDAPRProps = append(info.futureDAPRProps, curDAPR)
				}
				inFutureBK = false
			} else if loc == inSection {
				inSection = ""
				futureName = ""
			}
		}
	}
	return info
}

// xlsxParseRichDataImages 解析xl/richData/下的结构定义、富值条目、媒体关系与WebImage部件并返回0基richValueIdx到CellImage的映射
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径
// 返回: map[int]CellImage 按0基富值索引映射的单元格内嵌图片表
func xlsxParseRichDataImages(pkg *opcPackage, wbPath string) map[int]CellImage {
	if pkg == nil {
		return nil
	}
	findPart := func(relType, fallback string) string {
		if r, ok := pkg.firstRelByType(wbPath, relType); ok {
			if p := pkg.resolveTarget(wbPath, r.Target); p != "" && pkg.hasPart(p) {
				return p
			}
		}
		if fallback != "" && pkg.hasPart(fallback) {
			return fallback
		}
		return ""
	}
	rvPath := findPart(xlsxRelRichValue, "xl/richData/rdrichvalue.xml")
	if rvPath == "" {
		return nil
	}
	rvData, err := pkg.readPart(rvPath)
	if err != nil || len(rvData) == 0 {
		return nil
	}
	structPath := findPart(xlsxRelRichValueStruct, "xl/richData/rdrichvaluestructure.xml")
	relPath := findPart(xlsxRelRichValueRel, "xl/richData/richValueRel.xml")
	webImgPath := findPart(xlsxRelRichValueWebImage, "xl/richData/richValueWebImage.xml")
	if webImgPath == "" {
		for _, pn := range pkg.listParts() {
			low := normalizeOPCPartName(pn)
			if strings.HasPrefix(low, "xl/richdata/") && strings.Contains(low, "webimage") && strings.HasSuffix(low, ".xml") {
				webImgPath = pn
				break
			}
		}
	}
	type rvStructKeys struct {
		typeName       string
		imgSlot        int
		webImgSlot     int
		altSlot        int
		sourceSlot     int
		sizingSlot     int
		heightSlot     int
		widthSlot      int
		calcOriginSlot int
	}
	var structs []rvStructKeys
	if structPath != "" {
		if sData, serr := pkg.readPart(structPath); serr == nil && len(sData) > 0 {
			ssc := newXMLScanner(sData)
			inS := false
			cur := rvStructKeys{imgSlot: -1, webImgSlot: -1, altSlot: -1, sourceSlot: -1, sizingSlot: -1, heightSlot: -1, widthSlot: -1, calcOriginSlot: -1}
			keyIdx := 0
			for ssc.next() {
				switch ssc.kind {
				case xmlStart, xmlSelfClose:
					if ssc.isLocal("s") {
						cur = rvStructKeys{
							typeName:       strings.TrimSpace(ssc.attrValue("t")),
							imgSlot:        -1,
							webImgSlot:     -1,
							altSlot:        -1,
							sourceSlot:     -1,
							sizingSlot:     -1,
							heightSlot:     -1,
							widthSlot:      -1,
							calcOriginSlot: -1,
						}
						keyIdx = 0
						if ssc.kind == xmlStart {
							inS = true
						} else {
							structs = append(structs, cur)
						}
					} else if inS && ssc.isLocal("k") {
						kn := strings.TrimSpace(ssc.attrValue("n"))
						lowK := strings.ToLower(kn)
						switch {
						case kn == "_rvRel:LocalImageIdentifier":
							cur.imgSlot = keyIdx
						case strings.HasSuffix(lowK, "webimageidentifier") || lowK == "webimage":
							cur.webImgSlot = keyIdx
						case lowK == "alttext" || lowK == "text":
							cur.altSlot = keyIdx
						case lowK == "source" || lowK == "address" || lowK == "url":
							cur.sourceSlot = keyIdx
						case lowK == "sizing":
							cur.sizingSlot = keyIdx
						case lowK == "height":
							cur.heightSlot = keyIdx
						case lowK == "width":
							cur.widthSlot = keyIdx
						case lowK == "calcorigin":
							cur.calcOriginSlot = keyIdx
						}
						keyIdx++
					}
				case xmlEnd:
					if inS && ssc.isLocal("s") {
						structs = append(structs, cur)
						inS = false
					}
				}
			}
		}
	}
	var relTargets []string
	if relPath != "" {
		if rData, rerr := pkg.readPart(relPath); rerr == nil && len(rData) > 0 {
			rsc := newXMLScanner(rData)
			for rsc.next() {
				if (rsc.kind == xmlStart || rsc.kind == xmlSelfClose) && rsc.isLocal("rel") {
					rid := xlsxAttrRelID(rsc, "id")
					target := ""
					if rid != "" {
						if t, ok := pkg.resolveRel(relPath, rid); ok {
							target = t
						}
					}
					relTargets = append(relTargets, target)
				}
			}
		}
	}
	type webImgEntry struct {
		source   string
		alt      string
		partPath string
		data     []byte
		format   string
	}
	var webImgs []webImgEntry
	if webImgPath != "" {
		if wData, werr := pkg.readPart(webImgPath); werr == nil && len(wData) > 0 {
			wsc := newXMLScanner(wData)
			var cur webImgEntry
			inItem := false
			for wsc.next() {
				switch wsc.kind {
				case xmlStart, xmlSelfClose:
					loc := string(wsc.local)
					if loc == "webImage" || loc == "webImageSupportingRichData" {
						cur = webImgEntry{
							source: decodeXString(wsc.attrValue("address")),
							alt:    decodeXString(wsc.attrValue("altText")),
						}
						if cur.source == "" {
							cur.source = decodeXString(wsc.attrValue("source"))
						}
						if rid := xlsxAttrRelID(wsc, "embed"); rid != "" {
							if t, ok := pkg.resolveRel(webImgPath, rid); ok {
								cur.partPath = t
								if raw, rerr := pkg.readPart(t); rerr == nil && len(raw) > 0 {
									cur.data = raw
									cur.format, _ = detectMediaExtAndMIME(raw, "")
								}
							}
						}
						if wsc.kind == xmlStart {
							inItem = true
						} else {
							webImgs = append(webImgs, cur)
						}
					} else if inItem && (loc == "blip" || loc == "webImageBlip") {
						if addr := decodeXString(wsc.attrValue("address")); addr != "" && cur.source == "" {
							cur.source = addr
						}
						if rid := xlsxAttrRelID(wsc, "embed"); rid != "" {
							if t, ok := pkg.resolveRel(webImgPath, rid); ok {
								cur.partPath = t
								if raw, rerr := pkg.readPart(t); rerr == nil && len(raw) > 0 {
									cur.data = raw
									cur.format, _ = detectMediaExtAndMIME(raw, "")
								}
							}
						} else if rid := xlsxAttrRelID(wsc, "id"); rid != "" {
							if t, ok := pkg.resolveRel(webImgPath, rid); ok {
								cur.partPath = t
								if raw, rerr := pkg.readPart(t); rerr == nil && len(raw) > 0 {
									cur.data = raw
									cur.format, _ = detectMediaExtAndMIME(raw, "")
								}
							}
						}
					}
				case xmlEnd:
					if inItem && (wsc.isLocal("webImage") || wsc.isLocal("webImageSupportingRichData")) {
						webImgs = append(webImgs, cur)
						inItem = false
					}
				}
			}
		}
	}
	out := make(map[int]CellImage)
	rvSc := newXMLScanner(rvData)
	rvIdx := 0
	inRV := false
	curStruct := 0
	var curVals []string
	for rvSc.next() {
		switch rvSc.kind {
		case xmlStart, xmlSelfClose:
			if rvSc.isLocal("rv") {
				curStruct = 0
				if sv, ok := parseIntBytes(attrOrEmpty(rvSc, "s")); ok && sv >= 0 {
					curStruct = int(sv)
				}
				curVals = curVals[:0]
				if rvSc.kind == xmlStart {
					inRV = true
				} else {
					rvIdx++
				}
			} else if inRV && rvSc.isLocal("v") {
				if rvSc.kind == xmlStart {
					curVals = append(curVals, decodeXString(rvSc.readElementText()))
				} else {
					curVals = append(curVals, "")
				}
			}
		case xmlEnd:
			if inRV && rvSc.isLocal("rv") {
				sk := rvStructKeys{imgSlot: 0, webImgSlot: -1, altSlot: -1, sourceSlot: -1, sizingSlot: -1, heightSlot: -1, widthSlot: -1, calcOriginSlot: -1}
				if curStruct >= 0 && curStruct < len(structs) {
					sk = structs[curStruct]
				}
				isWebImage := strings.EqualFold(sk.typeName, "_webimage") || sk.webImgSlot >= 0
				var ci CellImage
				matched := false
				if sk.imgSlot >= 0 && sk.imgSlot < len(curVals) {
					if relIdx, aerr := strconv.Atoi(strings.TrimSpace(curVals[sk.imgSlot])); aerr == nil && relIdx >= 0 && relIdx < len(relTargets) && relTargets[relIdx] != "" {
						if raw, rerr := pkg.readPart(relTargets[relIdx]); rerr == nil && len(raw) > 0 {
							ext, _ := detectMediaExtAndMIME(raw, "")
							ci.Data = raw
							ci.Format = ext
							ci.PartPath = relTargets[relIdx]
							matched = true
						}
					}
				}
				if isWebImage {
					if sk.webImgSlot >= 0 && sk.webImgSlot < len(curVals) {
						if wi, aerr := strconv.Atoi(strings.TrimSpace(curVals[sk.webImgSlot])); aerr == nil && wi >= 0 {
							if wi < len(webImgs) {
								we := webImgs[wi]
								if len(ci.Data) == 0 && len(we.data) > 0 {
									ci.Data = we.data
									ci.Format = we.format
									ci.PartPath = we.partPath
								}
								if ci.Source == "" {
									ci.Source = we.source
								}
								if ci.Alt == "" {
									ci.Alt = we.alt
								}
								matched = true
							} else if wi < len(relTargets) && relTargets[wi] != "" {
								if raw, rerr := pkg.readPart(relTargets[wi]); rerr == nil && len(raw) > 0 {
									ext, _ := detectMediaExtAndMIME(raw, "")
									ci.Data = raw
									ci.Format = ext
									ci.PartPath = relTargets[wi]
									matched = true
								}
							}
						}
					}
					if sk.sourceSlot >= 0 && sk.sourceSlot < len(curVals) && curVals[sk.sourceSlot] != "" {
						ci.Source = curVals[sk.sourceSlot]
						matched = true
					}
				}
				if matched {
					if sk.altSlot >= 0 && sk.altSlot < len(curVals) && curVals[sk.altSlot] != "" {
						ci.Alt = curVals[sk.altSlot]
					}
					if sk.sizingSlot >= 0 && sk.sizingSlot < len(curVals) {
						if v, aerr := strconv.Atoi(strings.TrimSpace(curVals[sk.sizingSlot])); aerr == nil {
							ci.Sizing = v
						}
					}
					if sk.heightSlot >= 0 && sk.heightSlot < len(curVals) {
						if v, perr := strconv.ParseFloat(strings.TrimSpace(curVals[sk.heightSlot]), 64); perr == nil {
							ci.Height = v
						}
					}
					if sk.widthSlot >= 0 && sk.widthSlot < len(curVals) {
						if v, perr := strconv.ParseFloat(strings.TrimSpace(curVals[sk.widthSlot]), 64); perr == nil {
							ci.Width = v
						}
					}
					if sk.calcOriginSlot >= 0 && sk.calcOriginSlot < len(curVals) {
						if v, aerr := strconv.Atoi(strings.TrimSpace(curVals[sk.calcOriginSlot])); aerr == nil {
							ci.CalcOrigin = v
						}
					}
					out[rvIdx] = ci
				}
				rvIdx++
				inRV = false
			}
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxParseRichDataFields 解析xl/richData/下的结构定义与富值条目，返回0基richValueIdx到字段名-值映射表（支持Stocks/Geography等非图片富数据）
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径
// 返回: map[int]map[string]string 按0基富值索引映射的富数据字段属性表
func xlsxParseRichDataFields(pkg *opcPackage, wbPath string) map[int]map[string]string {
	if pkg == nil {
		return nil
	}
	findPart := func(relType, fallback string) string {
		if r, ok := pkg.firstRelByType(wbPath, relType); ok {
			if p := pkg.resolveTarget(wbPath, r.Target); p != "" && pkg.hasPart(p) {
				return p
			}
		}
		if pkg.hasPart(fallback) {
			return fallback
		}
		return ""
	}
	rvPath := findPart(xlsxRelRichValue, "xl/richData/rdrichvalue.xml")
	structPath := findPart(xlsxRelRichValueStruct, "xl/richData/rdrichvaluestructure.xml")
	if rvPath == "" || structPath == "" {
		return nil
	}
	rvData, err := pkg.readPart(rvPath)
	sData, serr := pkg.readPart(structPath)
	if err != nil || serr != nil || len(rvData) == 0 || len(sData) == 0 {
		return nil
	}
	type rvStructDef struct {
		typeName string
		keys     []string
	}
	var structs []rvStructDef
	ssc := newXMLScanner(sData)
	inS := false
	var curS rvStructDef
	for ssc.next() {
		switch ssc.kind {
		case xmlStart, xmlSelfClose:
			if ssc.isLocal("s") {
				curS = rvStructDef{typeName: strings.TrimSpace(ssc.attrValue("t"))}
				if ssc.kind == xmlStart {
					inS = true
				} else {
					structs = append(structs, curS)
				}
			} else if inS && ssc.isLocal("k") {
				curS.keys = append(curS.keys, strings.TrimSpace(ssc.attrValue("n")))
			}
		case xmlEnd:
			if inS && ssc.isLocal("s") {
				structs = append(structs, curS)
				inS = false
			}
		}
	}
	if len(structs) == 0 {
		return nil
	}
	out := make(map[int]map[string]string)
	rvSc := newXMLScanner(rvData)
	rvIdx := 0
	inRV := false
	curStruct := 0
	var curVals []string
	for rvSc.next() {
		switch rvSc.kind {
		case xmlStart, xmlSelfClose:
			if rvSc.isLocal("rv") {
				curStruct = 0
				if sv, ok := parseIntBytes(attrOrEmpty(rvSc, "s")); ok && sv >= 0 {
					curStruct = int(sv)
				}
				curVals = curVals[:0]
				if rvSc.kind == xmlStart {
					inRV = true
				} else {
					rvIdx++
				}
			} else if inRV && rvSc.isLocal("v") {
				if rvSc.kind == xmlStart {
					curVals = append(curVals, decodeXString(rvSc.readElementText()))
				} else {
					curVals = append(curVals, "")
				}
			}
		case xmlEnd:
			if inRV && rvSc.isLocal("rv") {
				if curStruct >= 0 && curStruct < len(structs) && !strings.EqualFold(structs[curStruct].typeName, "_localImage") && !strings.EqualFold(structs[curStruct].typeName, "_webimage") {
					keys := structs[curStruct].keys
					fields := make(map[string]string, len(keys))
					for ki, kn := range keys {
						if ki < len(curVals) && kn != "" && !strings.HasPrefix(kn, "_rvRel:") {
							fields[kn] = curVals[ki]
						}
					}
					if len(fields) > 0 {
						out[rvIdx] = fields
					}
				}
				rvIdx++
				inRV = false
			}
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxParseRichDataValues 解析xl/richData/下的结构化富值树，完整支持类型标签、嵌套富值引用、数组与错误富值元数据
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径
// 返回: map[int]*CellRichValue 按0基富值索引映射的结构化富值对象表
func xlsxParseRichDataValues(pkg *opcPackage, wbPath string) map[int]*CellRichValue {
	if pkg == nil {
		return nil
	}
	findPart := func(relType, fallback string) string {
		if r, ok := pkg.firstRelByType(wbPath, relType); ok {
			if p := pkg.resolveTarget(wbPath, r.Target); p != "" && pkg.hasPart(p) {
				return p
			}
		}
		if pkg.hasPart(fallback) {
			return fallback
		}
		return ""
	}
	rvPath := findPart(xlsxRelRichValue, "xl/richData/rdrichvalue.xml")
	structPath := findPart(xlsxRelRichValueStruct, "xl/richData/rdrichvaluestructure.xml")
	if rvPath == "" || structPath == "" {
		return nil
	}
	rvData, err := pkg.readPart(rvPath)
	sData, serr := pkg.readPart(structPath)
	if err != nil || serr != nil || len(rvData) == 0 || len(sData) == 0 {
		return nil
	}
	type rvKeyDef struct {
		name string
		typ  string
	}
	type rvStructDef struct {
		typeName string
		keys     []rvKeyDef
	}
	var structs []rvStructDef
	ssc := newXMLScanner(sData)
	inS := false
	var curS rvStructDef
	for ssc.next() {
		switch ssc.kind {
		case xmlStart, xmlSelfClose:
			if ssc.isLocal("s") {
				curS = rvStructDef{typeName: strings.TrimSpace(ssc.attrValue("t"))}
				if ssc.kind == xmlStart {
					inS = true
				} else {
					structs = append(structs, curS)
				}
			} else if inS && ssc.isLocal("k") {
				curS.keys = append(curS.keys, rvKeyDef{
					name: strings.TrimSpace(ssc.attrValue("n")),
					typ:  strings.ToLower(strings.TrimSpace(ssc.attrValue("t"))),
				})
			}
		case xmlEnd:
			if inS && ssc.isLocal("s") {
				structs = append(structs, curS)
				inS = false
			}
		}
	}
	if len(structs) == 0 {
		return nil
	}
	type rawRV struct {
		sIdx int
		vals []string
	}
	var rawList []rawRV
	rvSc := newXMLScanner(rvData)
	inRV := false
	curStruct := 0
	var curVals []string
	for rvSc.next() {
		switch rvSc.kind {
		case xmlStart, xmlSelfClose:
			if rvSc.isLocal("rv") {
				curStruct = 0
				if sv, ok := parseIntBytes(attrOrEmpty(rvSc, "s")); ok && sv >= 0 {
					curStruct = int(sv)
				}
				curVals = nil
				if rvSc.kind == xmlStart {
					inRV = true
				} else {
					rawList = append(rawList, rawRV{sIdx: curStruct})
				}
			} else if inRV && rvSc.isLocal("v") {
				if rvSc.kind == xmlStart {
					curVals = append(curVals, decodeXString(rvSc.readElementText()))
				} else {
					curVals = append(curVals, "")
				}
			}
		case xmlEnd:
			if inRV && rvSc.isLocal("rv") {
				rawList = append(rawList, rawRV{sIdx: curStruct, vals: curVals})
				inRV = false
			}
		}
	}
	if len(rawList) == 0 {
		return nil
	}
	var buildRV func(idx int, depth int) *CellRichValue
	buildRV = func(idx int, depth int) *CellRichValue {
		if idx < 0 || idx >= len(rawList) || depth > 16 {
			return nil
		}
		raw := rawList[idx]
		if raw.sIdx < 0 || raw.sIdx >= len(structs) {
			return nil
		}
		st := structs[raw.sIdx]
		if strings.EqualFold(st.typeName, "_localImage") || strings.EqualFold(st.typeName, "_webimage") {
			return nil
		}
		rv := &CellRichValue{
			TypeName: st.typeName,
		}
		if strings.EqualFold(st.typeName, "_error") {
			rv.IsError = true
		}
		isArr := strings.EqualFold(st.typeName, "_array")
		for ki, kd := range st.keys {
			if ki >= len(raw.vals) || kd.name == "" || strings.HasPrefix(kd.name, "_rvRel:") {
				continue
			}
			vs := raw.vals[ki]
			var parsed any = vs
			switch kd.typ {
			case "i":
				if iv, ierr := strconv.ParseInt(strings.TrimSpace(vs), 10, 64); ierr == nil {
					parsed = int(iv)
				}
			case "d":
				if fv, ferr := strconv.ParseFloat(strings.TrimSpace(vs), 64); ferr == nil {
					parsed = fv
				}
			case "b":
				parsed = parseXMLBoolAttr(vs)
			case "r":
				if refIdx, rerr := strconv.Atoi(strings.TrimSpace(vs)); rerr == nil && refIdx != idx {
					if child := buildRV(refIdx, depth+1); child != nil {
						if strings.EqualFold(child.TypeName, "_array") && len(child.Array) > 0 {
							parsed = child.Array
						} else {
							parsed = child
						}
					}
				}
			case "a":
				if refIdx, rerr := strconv.Atoi(strings.TrimSpace(vs)); rerr == nil && refIdx != idx {
					if child := buildRV(refIdx, depth+1); child != nil && len(child.Array) > 0 {
						parsed = child.Array
					}
				}
			}
			if isArr {
				rv.Array = append(rv.Array, parsed)
				continue
			}
			if rv.Fields == nil {
				rv.Fields = make(map[string]any, len(st.keys))
			}
			rv.Fields[kd.name] = parsed
			switch strings.ToLower(kd.name) {
			case "_displaystring", "displaytext", "name":
				if rv.DisplayText == "" && vs != "" {
					rv.DisplayText = vs
				}
			case "_errorcode", "errorcode":
				rv.IsError = true
				rv.ErrorCode = vs
			case "_errormessage", "errormessage", "message":
				if rv.IsError {
					rv.ErrorMessage = vs
				}
			case "_errorsubtype", "errorsubtype", "subtype":
				if rv.IsError {
					rv.ErrorSubType = vs
				}
			}
		}
		return rv
	}
	out := make(map[int]*CellRichValue, len(rawList))
	for i := range rawList {
		if rv := buildRV(i, 0); rv != nil {
			out[i] = rv
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxParseFeaturePropertyBagXML 解析xl/featurePropertyBag/featurePropertyBag.xml识别原生复选框属性袋索引
// 入参: data featurePropertyBag.xml原始字节
// 返回: map[int]bool 原生复选框属性袋索引集合
func xlsxParseFeaturePropertyBagXML(data []byte) map[int]bool {
	if len(data) == 0 {
		return nil
	}
	out := make(map[int]bool)
	sc := newXMLScanner(data)
	bagIdx := -1
	inBag := false
	isCheckbox := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "bag" {
				bagIdx++
				isCheckbox = false
				t := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
				if strings.Contains(t, "checkbox") || strings.Contains(t, "xfcontrols") {
					isCheckbox = true
				}
				if sc.kind == xmlStart {
					inBag = true
				} else if isCheckbox {
					out[bagIdx] = true
				}
			} else if inBag {
				k := strings.ToLower(strings.TrimSpace(sc.attrValue("k")))
				if strings.Contains(k, "checkbox") || strings.Contains(k, "cellcontrol") {
					isCheckbox = true
				}
				if sc.kind == xmlStart {
					txt := strings.ToLower(strings.TrimSpace(sc.readElementText()))
					if strings.Contains(txt, "checkbox") {
						isCheckbox = true
					}
				}
			}
		case xmlEnd:
			if inBag && sc.isLocal("bag") {
				if isCheckbox {
					out[bagIdx] = true
				}
				inBag = false
			}
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxExtractDispImgID 解析WPS单元格内嵌图片公式（=DISPIMG("ID_xxx", 1)或=@_xlfn.DISPIMG("ID_xxx", 1)）并提取图片ID
// 入参: formula 单元格公式字符串（允许带前导等号、@隐式交集运算符与空白）
// 返回: string 图片唯一ID, bool 是否为合法DISPIMG公式
func xlsxExtractDispImgID(formula string) (string, bool) {
	s := strings.TrimSpace(formula)
	if strings.HasPrefix(s, "=") {
		s = strings.TrimSpace(s[1:])
	}
	if strings.HasPrefix(s, "@") {
		s = strings.TrimSpace(s[1:])
	}
	up := strings.ToUpper(s)
	rest := ""
	if strings.HasPrefix(up, "_XLFN.DISPIMG(") {
		rest = s[len("_XLFN.DISPIMG("):]
	} else if strings.HasPrefix(up, "DISPIMG(") {
		rest = s[len("DISPIMG("):]
	} else {
		return "", false
	}
	rest = strings.TrimSpace(rest)
	if len(rest) < 2 || rest[0] != '"' {
		return "", false
	}
	var sb strings.Builder
	closed := false
	pos := 1
	for pos < len(rest) {
		if rest[pos] == '"' {
			if pos+1 < len(rest) && rest[pos+1] == '"' {
				sb.WriteByte('"')
				pos += 2
				continue
			}
			closed = true
			pos++
			break
		}
		sb.WriteByte(rest[pos])
		pos++
	}
	if !closed {
		return "", false
	}
	after := strings.TrimSpace(rest[pos:])
	if after != "" && after[0] != ',' && after[0] != ')' {
		return "", false
	}
	id := strings.TrimSpace(sb.String())
	if id == "" {
		return "", false
	}
	return id, true
}

// xlsxParseWPSCellImages 解析WPS单元格内嵌图片部件xl/cellimages.xml及其关系文件，返回按ID索引的CellImage映射
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径
// 返回: map[string]CellImage 按图片ID索引的内嵌图片表
func xlsxParseWPSCellImages(pkg *opcPackage, wbPath string) map[string]CellImage {
	if pkg == nil {
		return nil
	}
	ciPath := ""
	if rels, err := pkg.relsFor(wbPath); err == nil {
		for _, r := range rels {
			if matchRelType(r.Type, xlsxRelWPSCellImages) || strings.Contains(strings.ToLower(r.Target), "cellimages") {
				if p := pkg.resolveTarget(wbPath, r.Target); p != "" && pkg.hasPart(p) {
					ciPath = p
					break
				}
			}
		}
	}
	if ciPath == "" {
		for _, cand := range []string{"xl/cellimages.xml", "xl/cellImages.xml"} {
			if pkg.hasPart(cand) {
				ciPath = cand
				break
			}
		}
	}
	if ciPath == "" {
		return nil
	}
	data, err := pkg.readPart(ciPath)
	if err != nil || len(data) == 0 {
		return nil
	}
	out := make(map[string]CellImage)
	sc := newXMLScanner(data)
	inCellImg := false
	curID := ""
	curAlt := ""
	curRID := ""
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if !inCellImg && (loc == "cellImage" || loc == "pic") {
				curID = ""
				curAlt = ""
				curRID = ""
				if sc.kind == xmlStart {
					inCellImg = true
					depth = 1
				}
				continue
			}
			if inCellImg {
				switch loc {
				case "cNvPr":
					if name := decodeXString(sc.attrValue("name")); name != "" {
						curID = name
					}
					if descr := decodeXString(sc.attrValue("descr")); descr != "" {
						curAlt = descr
					}
				case "blip":
					if rid := xlsxAttrRelID(sc, "embed"); rid != "" {
						curRID = rid
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
			}
		case xmlEnd:
			if inCellImg {
				depth--
				if depth <= 0 {
					if curID != "" && curRID != "" {
						if target, ok := pkg.resolveRel(ciPath, curRID); ok {
							if raw, rerr := pkg.readPart(target); rerr == nil && len(raw) > 0 {
								ext, _ := detectMediaExtAndMIME(raw, "")
								out[curID] = CellImage{
									Data:    raw,
									Format:  ext,
									Alt:     curAlt,
									WPSMode: true,
									ID:      curID,
								}
							}
						}
					}
					inCellImg = false
				}
			}
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxParseConnectionsXMLWithRoot 解析工作簿xl/connections.xml连接条目及根<connections>开始标签以保真命名空间与扩展节点
// 入参: data connections.xml原始字节
// 返回: []WorkbookConnection 外部数据连接切片, string 原始根开始标签
func xlsxParseConnectionsXMLWithRoot(data []byte) ([]WorkbookConnection, string) {
	if len(data) == 0 {
		return nil, ""
	}
	var out []WorkbookConnection
	var rootOpenTag string
	sc := newXMLScanner(data)
	var cur WorkbookConnection
	inConn := false
	connStart := -1
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if !inConn && loc == "connections" && rootOpenTag == "" && sc.kind == xmlStart && sc.tagStart >= 0 && sc.pos <= len(data) {
				rootOpenTag = string(data[sc.tagStart:sc.pos])
				continue
			}
			if !inConn && loc == "connection" {
				cur = WorkbookConnection{
					Name:          decodeXString(sc.attrValue("name")),
					Description:   decodeXString(sc.attrValue("description")),
					Background:    parseXMLBoolAttr(sc.attrValue("background")),
					RefreshOnLoad: parseXMLBoolAttr(sc.attrValue("refreshOnLoad")),
					SaveData:      parseXMLBoolAttr(sc.attrValue("saveData")),
				}
				if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
					cur.ID = int(id)
				}
				if tp, ok := parseIntBytes(attrOrEmpty(sc, "type")); ok {
					cur.Type = int(tp)
				}
				if sc.kind == xmlStart {
					inConn = true
					connStart = sc.tagStart
					depth = 1
				} else {
					if sc.tagStart >= 0 && sc.pos <= len(data) {
						cur.origRawXML = bytes.Clone(data[sc.tagStart:sc.pos])
					}
					cur.origSnap = xlsxMakeConnSnap(cur)
					out = append(out, cur)
				}
				continue
			}
			if inConn {
				if loc == "dbPr" || loc == "olapPr" || loc == "webPr" || loc == "textPr" {
					if cur.origChild == "" {
						cur.origChild = loc
					}
					if cs := decodeXString(sc.attrValue("connection")); cs != "" {
						cur.ConnectionString = cs
					} else if u := decodeXString(sc.attrValue("url")); u != "" {
						cur.ConnectionString = u
					} else if sf := decodeXString(sc.attrValue("sourceFile")); sf != "" {
						cur.ConnectionString = sf
					}
					if cmd := decodeXString(sc.attrValue("command")); cmd != "" {
						cur.Command = cmd
					}
					if ct, ok := parseIntBytes(attrOrEmpty(sc, "commandType")); ok {
						cur.CommandType = int(ct)
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
			}
		case xmlEnd:
			if inConn {
				depth--
				if depth <= 0 {
					if connStart >= 0 && sc.pos <= len(data) && sc.pos > connStart {
						cur.origRawXML = bytes.Clone(data[connStart:sc.pos])
					}
					cur.origSnap = xlsxMakeConnSnap(cur)
					out = append(out, cur)
					inConn = false
					connStart = -1
				}
			}
		}
	}
	return out, rootOpenTag
}

// xlsxMakeConnSnap 生成外部数据连接的原始公开字段快照
// 入参: cn 外部数据连接对象
// 返回: *xlsxConnectionOrigSnap 字段快照指针
func xlsxMakeConnSnap(cn WorkbookConnection) *xlsxConnectionOrigSnap {
	return &xlsxConnectionOrigSnap{
		id:               cn.ID,
		name:             cn.Name,
		description:      cn.Description,
		connType:         cn.Type,
		connectionString: cn.ConnectionString,
		command:          cn.Command,
		commandType:      cn.CommandType,
		background:       cn.Background,
		refreshOnLoad:    cn.RefreshOnLoad,
		saveData:         cn.SaveData,
	}
}

// xlsxParseQueryTableXML 解析工作表关联的xl/queryTables/queryTableN.xml只读元数据模型
// 入参: data queryTableN.xml原始字节
// 返回: SheetQueryTable 查询表模型, bool 是否解析成功
func xlsxParseQueryTableXML(data []byte) (SheetQueryTable, bool) {
	if len(data) == 0 {
		return SheetQueryTable{}, false
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("queryTable") {
			qt := SheetQueryTable{
				Name:                    decodeXString(sc.attrValue("name")),
				Headers:                 true,
				ApplyNumberFormats:      parseXMLBoolAttr(sc.attrValue("applyNumberFormats")),
				ApplyBorderFormats:      parseXMLBoolAttr(sc.attrValue("applyBorderFormats")),
				ApplyFontFormats:        parseXMLBoolAttr(sc.attrValue("applyFontFormats")),
				ApplyPatternFormats:     parseXMLBoolAttr(sc.attrValue("applyPatternFormats")),
				ApplyAlignmentFormats:   parseXMLBoolAttr(sc.attrValue("applyAlignmentFormats")),
				ApplyWidthHeightFormats: parseXMLBoolAttr(sc.attrValue("applyWidthHeightFormats")),
			}
			if cid, ok := parseIntBytes(attrOrEmpty(sc, "connectionId")); ok {
				qt.ConnectionID = int(cid)
			}
			if afid, ok := parseIntBytes(attrOrEmpty(sc, "autoFormatId")); ok {
				qt.AutoFormatID = int(afid)
			}
			if hs, ok := sc.attrString("headers"); ok {
				qt.Headers = parseXMLBoolAttr(hs)
			}
			return qt, true
		}
	}
	return SheetQueryTable{}, false
}

// xlsxParseSlicersForSheet 解析工作表关联的xl/slicers/*.xml与工作簿xl/slicerCaches/*.xml切片器集合
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径, sheetPath 工作表部件路径
// 返回: []SheetSlicer 解析得到的切片器切片
func xlsxParseSlicersForSheet(pkg *opcPackage, wbPath, sheetPath string) []SheetSlicer {
	if pkg == nil || sheetPath == "" {
		return nil
	}
	sRels, err := pkg.relsByType(sheetPath, xlsxRelSlicer)
	if err != nil || len(sRels) == 0 {
		return nil
	}
	pivotCacheItems := make(map[int]map[string][]string)
	if wbPath != "" {
		if wbRaw, werr := pkg.readPart(wbPath); werr == nil && len(wbRaw) > 0 {
			wbRels, _ := pkg.relsFor(wbPath)
			wsc := newXMLScanner(wbRaw)
			for wsc.next() {
				if (wsc.kind == xmlStart || wsc.kind == xmlSelfClose) && wsc.isLocal("pivotCache") {
					cid, okCID := parseIntBytes(attrOrEmpty(wsc, "cacheId"))
					rid := xlsxAttrRelID(wsc, "id")
					if !okCID || cid <= 0 || rid == "" {
						continue
					}
					rel, okRel := wbRels[rid]
					if !okRel || rel.Target == "" {
						continue
					}
					cp := pkg.resolveTarget(wbPath, rel.Target)
					cRaw, cerr := pkg.readPart(cp)
					if cerr != nil || len(cRaw) == 0 {
						continue
					}
					fMap := make(map[string][]string)
					csc := newXMLScanner(cRaw)
					curField := ""
					inShared := false
					for csc.next() {
						switch csc.kind {
						case xmlStart, xmlSelfClose:
							switch string(csc.local) {
							case "cacheField":
								curField = strings.ToLower(decodeXString(csc.attrValue("name")))
								inShared = false
							case "sharedItems":
								if csc.kind == xmlStart {
									inShared = true
								}
							case "s", "n", "b", "d", "e":
								if inShared && curField != "" {
									fMap[curField] = append(fMap[curField], decodeXString(csc.attrValue("v")))
								}
							case "m":
								if inShared && curField != "" {
									fMap[curField] = append(fMap[curField], "")
								}
							}
						case xmlEnd:
							if csc.isLocal("sharedItems") {
								inShared = false
							}
						}
					}
					pivotCacheItems[int(cid)] = fMap
				}
			}
		}
	}
	tableIDToName := make(map[int]string)
	for _, part := range pkg.listParts() {
		low := normalizeOPCPartName(part)
		if !strings.HasPrefix(low, "xl/tables/") || !strings.HasSuffix(low, ".xml") {
			continue
		}
		raw, rerr := pkg.readPart(part)
		if rerr != nil || len(raw) == 0 {
			continue
		}
		tsc := newXMLScanner(raw)
		for tsc.next() {
			if (tsc.kind == xmlStart || tsc.kind == xmlSelfClose) && tsc.isLocal("table") {
				if tid, ok := parseIntBytes(attrOrEmpty(tsc, "id")); ok && tid > 0 {
					tn := decodeXString(tsc.attrValue("name"))
					if tn == "" {
						tn = decodeXString(tsc.attrValue("displayName"))
					}
					if tn != "" {
						tableIDToName[int(tid)] = tn
					}
				}
				break
			}
		}
	}
	type rawSlicerItem struct {
		x        int
		hasX     bool
		val      string
		selected bool
		noData   bool
	}
	type slicerCacheData struct {
		name         string
		sourceField  string
		tableName    string
		pivotCacheID int
		sortOrder    string
		crossFilter  string
		pivotNames   []string
		rawItems     []rawSlicerItem
	}
	caches := make(map[string]slicerCacheData)
	if cRels, cerr := pkg.relsByType(wbPath, xlsxRelSlicerCache); cerr == nil {
		for _, r := range cRels {
			cp := pkg.resolveTarget(wbPath, r.Target)
			raw, rerr := pkg.readPart(cp)
			if rerr != nil || len(raw) == 0 {
				continue
			}
			var cd slicerCacheData
			csc := newXMLScanner(raw)
			for csc.next() {
				if csc.kind != xmlStart && csc.kind != xmlSelfClose {
					continue
				}
				switch string(csc.local) {
				case "slicerCacheDefinition":
					cd.name = decodeXString(csc.attrValue("name"))
					cd.sourceField = decodeXString(csc.attrValue("sourceName"))
				case "tableSlicerCache":
					if tn := decodeXString(csc.attrValue("name")); tn != "" {
						cd.tableName = tn
					} else if tid, ok := parseIntBytes(attrOrEmpty(csc, "tableId")); ok && tid > 0 {
						if mapped, mok := tableIDToName[int(tid)]; mok {
							cd.tableName = mapped
						}
					}
				case "tabular":
					if cid, ok := parseIntBytes(attrOrEmpty(csc, "pivotCacheId")); ok && cid > 0 {
						cd.pivotCacheID = int(cid)
					}
					if so := strings.TrimSpace(csc.attrValue("sortOrder")); so != "" {
						cd.sortOrder = so
					}
					if cf := strings.TrimSpace(csc.attrValue("crossFilter")); cf != "" {
						cd.crossFilter = cf
					}
				case "pivotTable":
					if pn := decodeXString(csc.attrValue("name")); pn != "" {
						cd.pivotNames = append(cd.pivotNames, pn)
					}
				case "s", "n", "b", "d", "i":
					val := decodeXString(csc.attrValue("v"))
					if val == "" {
						val = decodeXString(csc.attrValue("n"))
					}
					xVal := -1
					hasX := false
					if xv, okX := parseIntBytes(attrOrEmpty(csc, "x")); okX && xv >= 0 {
						xVal = int(xv)
						hasX = true
					}
					sel := false
					if sv, ok := csc.attrString("s"); ok {
						sel = parseXMLBoolAttr(sv)
					}
					noData := false
					if ndv, ok := csc.attrString("nd"); ok {
						noData = parseXMLBoolAttr(ndv)
					}
					if hasX || val != "" {
						cd.rawItems = append(cd.rawItems, rawSlicerItem{x: xVal, hasX: hasX, val: val, selected: sel, noData: noData})
					}
				}
			}
			if cd.name != "" {
				caches[cd.name] = cd
			}
		}
	}
	var out []SheetSlicer
	for _, r := range sRels {
		sp := pkg.resolveTarget(sheetPath, r.Target)
		raw, rerr := pkg.readPart(sp)
		if rerr != nil || len(raw) == 0 {
			continue
		}
		sc := newXMLScanner(raw)
		for sc.next() {
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("slicer") {
				sl := SheetSlicer{
					Name:        decodeXString(sc.attrValue("name")),
					CacheName:   decodeXString(sc.attrValue("cache")),
					Caption:     decodeXString(sc.attrValue("caption")),
					StyleName:   sc.attrValue("style"),
					ColumnCount: 1,
				}
				if cc, ok := parseIntBytes(attrOrEmpty(sc, "columnCount")); ok && cc > 0 {
					sl.ColumnCount = int(cc)
				}
				if si, ok := parseIntBytes(attrOrEmpty(sc, "startItem")); ok && si >= 0 {
					sl.StartItem = int(si)
				}
				if scs, ok := sc.attrString("showCaption"); ok {
					v := parseXMLBoolAttr(scs)
					sl.ShowCaption = &v
				}
				if rh, ok := parseFloatBytes(attrOrEmpty(sc, "rowHeight")); ok && rh > 0 {
					sl.RowHeight = emuToPt(rh)
				}
				if lp, ok := sc.attrString("lockedPosition"); ok {
					v := parseXMLBoolAttr(lp)
					sl.LockedPosition = &v
				}
				if cd, ok := caches[sl.CacheName]; ok {
					sl.SourceField = cd.sourceField
					sl.TableName = cd.tableName
					sl.SortOrder = cd.sortOrder
					sl.CrossFilter = cd.crossFilter
					sl.PivotNames = append([]string(nil), cd.pivotNames...)
					var shared []string
					if cd.pivotCacheID > 0 {
						if fm, fok := pivotCacheItems[cd.pivotCacheID]; fok {
							shared = fm[strings.ToLower(cd.sourceField)]
						}
					}
					for _, ri := range cd.rawItems {
						val := ri.val
						if ri.hasX && ri.x >= 0 && ri.x < len(shared) {
							val = shared[ri.x]
						}
						if val != "" || ri.hasX {
							sl.Items = append(sl.Items, SheetSlicerItem{Value: val, Selected: ri.selected, NoData: ri.noData})
						}
					}
				}
				out = append(out, sl)
			}
		}
	}
	return out
}

// xlsxParseTimelinesForSheet 解析工作表关联的xl/timelines/*.xml与工作簿xl/timelineCaches/*.xml时间线控件集合
// 入参: pkg 只读OPC容器包, wbPath 主工作簿部件路径, sheetPath 工作表部件路径
// 返回: []SheetTimeline 解析得到的时间线控件切片
func xlsxParseTimelinesForSheet(pkg *opcPackage, wbPath, sheetPath string) []SheetTimeline {
	if pkg == nil || sheetPath == "" {
		return nil
	}
	tRels, err := pkg.relsByType(sheetPath, xlsxRelTimeline)
	if err != nil || len(tRels) == 0 {
		return nil
	}
	type tlCacheData struct {
		name        string
		sourceName  string
		startDate   string
		endDate     string
		boundsStart string
		boundsEnd   string
		pivotNames  []string
	}
	caches := make(map[string]tlCacheData)
	if cRels, cerr := pkg.relsByType(wbPath, xlsxRelTimelineCache); cerr == nil {
		for _, r := range cRels {
			cp := pkg.resolveTarget(wbPath, r.Target)
			raw, rerr := pkg.readPart(cp)
			if rerr != nil || len(raw) == 0 {
				continue
			}
			var cd tlCacheData
			csc := newXMLScanner(raw)
			for csc.next() {
				if csc.kind != xmlStart && csc.kind != xmlSelfClose {
					continue
				}
				switch string(csc.local) {
				case "timelineCacheDefinition":
					cd.name = decodeXString(csc.attrValue("name"))
					cd.sourceName = decodeXString(csc.attrValue("sourceName"))
				case "pivotTable":
					if pn := decodeXString(csc.attrValue("name")); pn != "" {
						cd.pivotNames = append(cd.pivotNames, pn)
					}
				case "selection":
					cd.startDate = csc.attrValue("startDate")
					cd.endDate = csc.attrValue("endDate")
				case "bounds":
					cd.boundsStart = csc.attrValue("startDate")
					cd.boundsEnd = csc.attrValue("endDate")
				}
			}
			if cd.name != "" {
				caches[cd.name] = cd
			}
		}
	}
	var out []SheetTimeline
	for _, r := range tRels {
		tp := pkg.resolveTarget(sheetPath, r.Target)
		raw, rerr := pkg.readPart(tp)
		if rerr != nil || len(raw) == 0 {
			continue
		}
		sc := newXMLScanner(raw)
		for sc.next() {
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("timeline") {
				tl := SheetTimeline{
					Name:           decodeXString(sc.attrValue("name")),
					CacheName:      decodeXString(sc.attrValue("cache")),
					Caption:        decodeXString(sc.attrValue("caption")),
					StyleName:      sc.attrValue("style"),
					ScrollPosition: sc.attrValue("scrollPosition"),
				}
				if lv, ok := parseIntBytes(attrOrEmpty(sc, "level")); ok {
					tl.Level = int(lv)
				}
				if s, ok := sc.attrString("showHeader"); ok {
					v := parseXMLBoolAttr(s)
					tl.ShowHeader = &v
				}
				if s, ok := sc.attrString("showSelectionLabel"); ok {
					v := parseXMLBoolAttr(s)
					tl.ShowSelectionLabel = &v
				}
				if s, ok := sc.attrString("showTimeLevel"); ok {
					v := parseXMLBoolAttr(s)
					tl.ShowTimeLevel = &v
				}
				if s, ok := sc.attrString("showHorizontalScrollbar"); ok {
					v := parseXMLBoolAttr(s)
					tl.ShowHorizontalScrollbar = &v
				}
				if cd, ok := caches[tl.CacheName]; ok {
					tl.SourceName = cd.sourceName
					tl.SelectionStart = cd.startDate
					tl.SelectionEnd = cd.endDate
					tl.BoundsStart = cd.boundsStart
					tl.BoundsEnd = cd.boundsEnd
					tl.PivotNames = append([]string(nil), cd.pivotNames...)
				}
				out = append(out, tl)
			}
		}
	}
	return out
}

// xlsxParseFormControlsFromVML 解析VML部件中的传统Excel表单控件并结合ctrlProps补齐状态属性
// 入参: raw VML部件XML原始字节, pkg 只读OPC容器包, sheetPath 工作表部件路径, ctrlRIDs 按shapeId索引的ctrlProps关系ID表
// 返回: []SheetFormControl 解析得到的表单控件切片
func xlsxParseFormControlsFromVML(raw []byte, pkg *opcPackage, sheetPath string, ctrlRIDs map[int]string) []SheetFormControl {
	if len(raw) == 0 {
		return nil
	}
	isFormControlObj := func(objType string) bool {
		switch strings.ToLower(strings.TrimSpace(objType)) {
		case "checkbox", "button", "drop", "gbox", "radio", "scroll", "spin", "edit", "label", "list":
			return true
		}
		return false
	}
	var out []SheetFormControl
	sc := newXMLScanner(raw)
	inShape := false
	inClient := false
	shapeDepth := 0
	var cur SheetFormControl
	curObjType := ""
	curShapeNum := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if !inShape && loc == "shape" {
				cur = SheetFormControl{Name: decodeXString(sc.attrValue("id")), SelectedIndex: -1}
				curObjType = ""
				curShapeNum = 0
				idStr := sc.attrValue("o:spid")
				if idStr == "" {
					idStr = sc.attrValue("id")
				}
				if idx := strings.LastIndexByte(idStr, 's'); idx >= 0 && idx+1 < len(idStr) {
					if v, err := strconv.Atoi(idStr[idx+1:]); err == nil {
						curShapeNum = v
					}
				}
				inClient = false
				if sc.kind == xmlStart {
					inShape = true
					shapeDepth = 1
				}
				continue
			}
			if inShape {
				switch loc {
				case "div", "font", "b", "i", "span":
					if !inClient && sc.kind == xmlStart {
						txt := strings.TrimSpace(sc.readElementText())
						if txt != "" {
							if cur.Text != "" {
								cur.Text += " "
							}
							cur.Text += txt
						}
						continue
					}
				case "ClientData":
					curObjType = sc.attrValue("ObjectType")
					if sc.kind == xmlStart {
						inClient = true
					}
				default:
					if inClient && isFormControlObj(curObjType) {
						switch loc {
						case "Anchor":
							if sc.kind == xmlStart {
								parts := strings.Split(sc.readElementText(), ",")
								if len(parts) >= 8 {
									var vals [8]int
									okAll := true
									for pi := 0; pi < 8; pi++ {
										v, err := strconv.Atoi(strings.TrimSpace(parts[pi]))
										if err != nil {
											okAll = false
											break
										}
										vals[pi] = v
									}
									if okAll {
										cur.FromCol = vals[0]
										cur.FromColOff = float64(vals[1]) * 72.0 / 96.0
										cur.FromRow = vals[2]
										cur.FromRowOff = float64(vals[3]) * 72.0 / 96.0
										cur.ToCol = vals[4]
										cur.ToColOff = float64(vals[5]) * 72.0 / 96.0
										cur.ToRow = vals[6]
										cur.ToRowOff = float64(vals[7]) * 72.0 / 96.0
									}
								}
								continue
							}
						case "Checked":
							if sc.kind == xmlStart {
								v := strings.TrimSpace(sc.readElementText())
								cur.Checked = v == "1" || strings.EqualFold(v, "true")
								cur.Mixed = v == "2"
								continue
							}
							cur.Checked = true
						case "FmlaLink":
							if sc.kind == xmlStart {
								cur.LinkedCell = strings.TrimSpace(sc.readElementText())
								continue
							}
						case "FmlaRange":
							if sc.kind == xmlStart {
								cur.InputRange = strings.TrimSpace(sc.readElementText())
								continue
							}
						case "FmlaMacro":
							if sc.kind == xmlStart {
								cur.Macro = strings.TrimSpace(sc.readElementText())
								continue
							}
						case "Min":
							if sc.kind == xmlStart {
								cur.Min, _ = strconv.Atoi(strings.TrimSpace(sc.readElementText()))
								continue
							}
						case "Max":
							if sc.kind == xmlStart {
								cur.Max, _ = strconv.Atoi(strings.TrimSpace(sc.readElementText()))
								continue
							}
						case "Inc":
							if sc.kind == xmlStart {
								cur.Inc, _ = strconv.Atoi(strings.TrimSpace(sc.readElementText()))
								continue
							}
						case "Page":
							if sc.kind == xmlStart {
								cur.Page, _ = strconv.Atoi(strings.TrimSpace(sc.readElementText()))
								continue
							}
						case "Val":
							if sc.kind == xmlStart {
								cur.Val, _ = strconv.Atoi(strings.TrimSpace(sc.readElementText()))
								continue
							}
						case "DropLines":
							if sc.kind == xmlStart {
								cur.DropLines, _ = strconv.Atoi(strings.TrimSpace(sc.readElementText()))
								continue
							}
						case "Sel":
							if sc.kind == xmlStart {
								if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil && v > 0 {
									cur.SelectedIndex = v - 1
								} else {
									cur.SelectedIndex = -1
								}
								continue
							}
						case "Disabled":
							cur.Disabled = true
							if sc.kind == xmlStart {
								txt := strings.TrimSpace(sc.readElementText())
								if txt != "" {
									cur.Disabled = parseXMLBoolAttr(txt)
								}
								continue
							}
						case "Locked":
							cur.Locked = true
							if sc.kind == xmlStart {
								txt := strings.TrimSpace(sc.readElementText())
								if txt != "" {
									cur.Locked = parseXMLBoolAttr(txt)
								}
								continue
							}
						case "PrintObject":
							v := true
							if sc.kind == xmlStart {
								txt := strings.TrimSpace(sc.readElementText())
								if txt != "" {
									v = parseXMLBoolAttr(txt)
								}
								cur.PrintObject = &v
								continue
							}
							cur.PrintObject = &v
						}
					}
				}
				if sc.kind == xmlStart {
					shapeDepth++
				}
			}
		case xmlEnd:
			if inShape {
				if string(sc.local) == "ClientData" {
					inClient = false
				}
				shapeDepth--
				if shapeDepth <= 0 {
					if isFormControlObj(curObjType) {
						cur.ObjectType = curObjType
						if pkg != nil && sheetPath != "" && curShapeNum > 0 && ctrlRIDs != nil {
							if rid, ok := ctrlRIDs[curShapeNum]; ok && rid != "" {
								if target, rok := pkg.resolveRel(sheetPath, rid); rok {
									if cRaw, rerr := pkg.readPart(target); rerr == nil && len(cRaw) > 0 {
										xlsxApplyCtrlPropXML(&cur, cRaw)
									}
								}
							}
						}
						out = append(out, cur)
					}
					inShape = false
					inClient = false
				}
			}
		}
	}
	return out
}

// xlsxApplyCtrlPropXML 将xl/ctrlProps/ctrlPropN.xml中的表单控件属性合并至SheetFormControl
// 入参: fc 目标表单控件指针, data ctrlProp XML原始字节
func xlsxApplyCtrlPropXML(fc *SheetFormControl, data []byte) {
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("formControlPr") {
			if ot := sc.attrValue("objectType"); ot != "" && fc.ObjectType == "" {
				fc.ObjectType = ot
			}
			if ch := sc.attrValue("checked"); ch != "" {
				fc.Checked = strings.EqualFold(ch, "Checked")
				fc.Mixed = strings.EqualFold(ch, "Mixed")
			}
			if fl := decodeXString(sc.attrValue("fmlaLink")); fl != "" {
				fc.LinkedCell = fl
			}
			if fr := decodeXString(sc.attrValue("fmlaRange")); fr != "" {
				fc.InputRange = fr
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "min")); ok {
				fc.Min = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "max")); ok {
				fc.Max = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "inc")); ok {
				fc.Inc = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "page")); ok {
				fc.Page = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
				fc.Val = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "dropLines")); ok {
				fc.DropLines = int(v)
			}
			if v, ok := parseIntBytes(attrOrEmpty(sc, "sel")); ok {
				if v > 0 {
					fc.SelectedIndex = int(v) - 1
				} else {
					fc.SelectedIndex = -1
				}
			}
			if d, ok := sc.attrString("disabled"); ok {
				fc.Disabled = parseXMLBoolAttr(d)
			}
			if l, ok := sc.attrString("lockText"); ok {
				fc.Locked = parseXMLBoolAttr(l)
			}
			if p, ok := sc.attrString("print"); ok {
				v := parseXMLBoolAttr(p)
				fc.PrintObject = &v
			}
			break
		}
	}
}

// xlsxFilterVMLNonNoteShapes 从混合VML部件字节中剔除Note批注与表单控件v:shape片段，仅保留普通绘图形状供VML引擎渲染
// 入参: raw 原始VML XML字节切片
// 返回: []byte 过滤后的普通VML形状字节切片（无普通形状时返回nil）
func xlsxFilterVMLNonNoteShapes(raw []byte) []byte {
	s := string(raw)
	if !strings.Contains(s, "ClientData") {
		return raw
	}
	var out strings.Builder
	out.Grow(len(s))
	pos := 0
	keptShape := false
	for {
		idx := strings.Index(s[pos:], "<v:shape")
		if idx < 0 {
			out.WriteString(s[pos:])
			break
		}
		start := pos + idx
		nextPos := start + len("<v:shape")
		if nextPos < len(s) {
			nb := s[nextPos]
			if nb != ' ' && nb != '\t' && nb != '\r' && nb != '\n' && nb != '>' && nb != '/' {
				out.WriteString(s[pos:nextPos])
				pos = nextPos
				continue
			}
		}
		out.WriteString(s[pos:start])
		endRel := strings.Index(s[start:], "</v:shape>")
		if endRel < 0 {
			out.WriteString(s[start:])
			break
		}
		end := start + endRel + len("</v:shape>")
		seg := s[start:end]
		lowSeg := strings.ToLower(seg)
		isNoteOrCtrl := strings.Contains(lowSeg, `objecttype="note"`) ||
			strings.Contains(lowSeg, `objecttype="checkbox"`) ||
			strings.Contains(lowSeg, `objecttype="button"`) ||
			strings.Contains(lowSeg, `objecttype="drop"`) ||
			strings.Contains(lowSeg, `objecttype="gbox"`) ||
			strings.Contains(lowSeg, `objecttype="radio"`) ||
			strings.Contains(lowSeg, `objecttype="scroll"`) ||
			strings.Contains(lowSeg, `objecttype="spin"`) ||
			strings.Contains(lowSeg, `objecttype="edit"`) ||
			strings.Contains(lowSeg, `objecttype="label"`) ||
			strings.Contains(lowSeg, `objecttype="list"`)
		if !isNoteOrCtrl {
			out.WriteString(seg)
			keptShape = true
		}
		pos = end
	}
	if !keptShape {
		return nil
	}
	return []byte(out.String())
}

// xlsxScanIgnoredErrors 扫描工作表<ignoredErrors>中的所有忽略错误规则条目
// 入参: sc XML扫描器
// 返回: []SheetIgnoredError 忽略错误规则切片
func xlsxScanIgnoredErrors(sc *xmlScanner) []SheetIgnoredError {
	if sc.kind != xmlStart {
		return nil
	}
	var out []SheetIgnoredError
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("ignoredError") {
				ie := SheetIgnoredError{
					SqRef:              strings.TrimSpace(sc.attrValue("sqref")),
					NumberStoredAsText: parseXMLBoolAttr(sc.attrValue("numberStoredAsText")),
					Formula:            parseXMLBoolAttr(sc.attrValue("formula")),
					EvalError:          parseXMLBoolAttr(sc.attrValue("evalError")),
					EmptyCellReference: parseXMLBoolAttr(sc.attrValue("emptyCellReference")),
					ListDataValidation: parseXMLBoolAttr(sc.attrValue("listDataValidation")),
					TwoDigitTextYear:   parseXMLBoolAttr(sc.attrValue("twoDigitTextYear")),
					UnlockedFormula:    parseXMLBoolAttr(sc.attrValue("unlockedFormula")),
					CalculatedColumn:   parseXMLBoolAttr(sc.attrValue("calculatedColumn")),
				}
				if ie.SqRef != "" {
					out = append(out, ie)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxScanProtectedRanges 扫描工作表<protectedRanges>允许编辑区域、口令哈希与安全描述符列表
// 入参: sc XML扫描器
// 返回: []SheetProtectedRange 允许编辑区域切片
func xlsxScanProtectedRanges(sc *xmlScanner) []SheetProtectedRange {
	if sc.kind != xmlStart {
		return nil
	}
	var out []SheetProtectedRange
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("protectedRange") {
				pr := SheetProtectedRange{
					Name:               decodeXString(sc.attrValue("name")),
					SqRef:              strings.TrimSpace(sc.attrValue("sqref")),
					SecurityDescriptor: sc.attrValue("securityDescriptor"),
					Hash:               xlsxParseProtectionHashAttrs(sc, "algorithmName", "hashValue", "saltValue", "spinCount", "password"),
				}
				if pr.SqRef != "" {
					pr.Ranges = xlsxParseSqRef(pr.SqRef)
				}
				if pr.Name != "" || pr.SqRef != "" {
					out = append(out, pr)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxScanScenarios 扫描工作表<scenarios>假设分析方案集合及其当前与显示方案索引
// 入参: sc XML扫描器
// 返回: []SheetScenario 方案切片, int 当前方案索引, int 显示方案索引, string 方案作用区域sqref
func xlsxScanScenarios(sc *xmlScanner) ([]SheetScenario, int, int, string) {
	curIdx, showIdx := 0, 0
	if v, ok := parseIntBytes(attrOrEmpty(sc, "current")); ok {
		curIdx = int(v)
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "show")); ok {
		showIdx = int(v)
	}
	sqref := strings.TrimSpace(sc.attrValue("sqref"))
	if sc.kind != xmlStart {
		return nil, curIdx, showIdx, sqref
	}
	var out []SheetScenario
	var cur *SheetScenario
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("scenario") {
				item := SheetScenario{
					Name:    decodeXString(sc.attrValue("name")),
					Locked:  parseXMLBoolAttr(sc.attrValue("locked")),
					Hidden:  parseXMLBoolAttr(sc.attrValue("hidden")),
					User:    decodeXString(sc.attrValue("user")),
					Comment: decodeXString(sc.attrValue("comment")),
				}
				out = append(out, item)
				if sc.kind == xmlStart {
					cur = &out[len(out)-1]
				}
			} else if depth == 2 && cur != nil && sc.isLocal("inputCells") {
				ic := SheetScenarioInputCell{
					Ref:     strings.TrimSpace(sc.attrValue("r")),
					Val:     decodeXString(sc.attrValue("val")),
					NumFmt:  sc.attrValue("numFmtId"),
					Deleted: parseXMLBoolAttr(sc.attrValue("deleted")),
					Undone:  parseXMLBoolAttr(sc.attrValue("undone")),
				}
				cur.InputCells = append(cur.InputCells, ic)
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth == 2 {
				cur = nil
			}
			depth--
		}
	}
	return out, curIdx, showIdx, sqref
}

// xlsxScanCustomWorkbookViews 扫描工作簿<customWorkbookViews>自定义视图列表
// 入参: sc XML扫描器
// 返回: []WorkbookCustomView 自定义视图切片
func xlsxScanCustomWorkbookViews(sc *xmlScanner) []WorkbookCustomView {
	if sc.kind != xmlStart {
		return nil
	}
	var out []WorkbookCustomView
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("customWorkbookView") {
				cv := WorkbookCustomView{
					Name:            decodeXString(sc.attrValue("name")),
					GUID:            sc.attrValue("guid"),
					AutoUpdate:      parseXMLBoolAttr(sc.attrValue("autoUpdate")),
					ChangesSavedWin: parseXMLBoolAttr(sc.attrValue("changesSavedWin")),
					OnlySync:        parseXMLBoolAttr(sc.attrValue("onlySync")),
					PersonalView:    parseXMLBoolAttr(sc.attrValue("personalView")),
					Maximized:       parseXMLBoolAttr(sc.attrValue("maximized")),
					Minimized:       parseXMLBoolAttr(sc.attrValue("minimized")),
					ShowComments:    sc.attrValue("showComments"),
					ShowObjects:     sc.attrValue("showObjects"),
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "mergeInterval")); ok {
					cv.MergeInterval = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "xWindow")); ok {
					cv.XWindow = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "yWindow")); ok {
					cv.YWindow = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "windowWidth")); ok {
					cv.WindowWidth = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "windowHeight")); ok {
					cv.WindowHeight = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "tabRatio")); ok {
					cv.TabRatio = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "activeSheetId")); ok {
					cv.ActiveSheetID = int(v)
				}
				if s, ok := sc.attrString("includePrintSettings"); ok {
					b := parseXMLBoolAttr(s)
					cv.IncludePrintSettings = &b
				}
				if s, ok := sc.attrString("includeHiddenRowCol"); ok {
					b := parseXMLBoolAttr(s)
					cv.IncludeHiddenRowCol = &b
				}
				if s, ok := sc.attrString("showHorizontalScroll"); ok {
					b := parseXMLBoolAttr(s)
					cv.ShowHorizontalScroll = &b
				}
				if s, ok := sc.attrString("showVerticalScroll"); ok {
					b := parseXMLBoolAttr(s)
					cv.ShowVerticalScroll = &b
				}
				if s, ok := sc.attrString("showSheetTabs"); ok {
					b := parseXMLBoolAttr(s)
					cv.ShowSheetTabs = &b
				}
				if s, ok := sc.attrString("showFormulaBar"); ok {
					b := parseXMLBoolAttr(s)
					cv.ShowFormulaBar = &b
				}
				if s, ok := sc.attrString("showStatusbar"); ok {
					b := parseXMLBoolAttr(s)
					cv.ShowStatusbar = &b
				}
				out = append(out, cv)
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxParseCalcChainXML 解析xl/calcChain.xml公式计算链条目列表
// 入参: data calcChain.xml原始字节
// 返回: []WorkbookCalcChainEntry 计算链条目切片
func xlsxParseCalcChainXML(data []byte) []WorkbookCalcChainEntry {
	if len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	var out []WorkbookCalcChainEntry
	lastSheetID := 0
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("c") {
			ref := strings.TrimSpace(sc.attrValue("r"))
			if ref == "" {
				continue
			}
			sid := lastSheetID
			if v, ok := parseIntBytes(attrOrEmpty(sc, "i")); ok && v > 0 {
				sid = int(v)
				lastSheetID = sid
			}
			out = append(out, WorkbookCalcChainEntry{
				Ref:        ref,
				SheetID:    sid,
				NewLevel:   parseXMLBoolAttr(sc.attrValue("l")),
				Array:      parseXMLBoolAttr(sc.attrValue("a")),
				ChildChain: parseXMLBoolAttr(sc.attrValue("s")),
				NewDep:     parseXMLBoolAttr(sc.attrValue("t")),
			})
		}
	}
	return out
}

// xlsxExtractExtraRelsFromRawXML 提取透传XML节点中除主关系ID外的附加关系及其负载数据
// 入参: raw 原始XML片段, mainRID 主关系ID, pkg 只读OPC容器包, sheetPath 所属工作表路径, relMap 所属工作表关系表
// 返回: []xlsxPreservedInlineRel 附加关联关系切片
func xlsxExtractExtraRelsFromRawXML(raw []byte, mainRID string, pkg *opcPackage, sheetPath string, relMap map[string]opcRel) []xlsxPreservedInlineRel {
	if len(raw) == 0 || len(relMap) == 0 {
		return nil
	}
	seen := make(map[string]bool)
	if mainRID != "" {
		seen[mainRID] = true
	}
	var out []xlsxPreservedInlineRel
	sc := newXMLScanner(raw)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		for _, a := range sc.attrs {
			loc := string(a.name)
			if ci := strings.LastIndexByte(loc, ':'); ci >= 0 {
				loc = loc[ci+1:]
			}
			if loc != "id" && loc != "embed" && loc != "link" && loc != "pict" && loc != "relid" {
				continue
			}
			rid := strings.TrimSpace(string(a.value))
			if rid == "" || seen[rid] {
				continue
			}
			rel, ok := relMap[rid]
			if !ok {
				continue
			}
			seen[rid] = true
			item := xlsxPreservedInlineRel{
				relID:      rid,
				relType:    rel.Type,
				targetMode: rel.TargetMode,
			}
			if strings.EqualFold(rel.TargetMode, "External") {
				item.target = rel.Target
			} else if pkg != nil {
				target := pkg.resolveTarget(sheetPath, rel.Target)
				item.target = target
				item.contentType = pkg.contentType(target)
				if data, rerr := pkg.readPart(target); rerr == nil && len(data) > 0 {
					item.data = bytes.Clone(data)
				}
			}
			out = append(out, item)
		}
	}
	return out
}

// xlsxScanObjectPrMeta 扫描OLE对象或ActiveX控件的objectPr/controlPr原始XML并提取预览图、双点锚点坐标及隐藏/打印标记
// 入参: raw objectPr或controlPr节点原始XML字节, extraRels 附带的内联关系数据切片
// 返回: 预览图字节、预览图格式、是否有锚点、起始行列与偏移(pt)、结束行列与偏移(pt)、是否隐藏及打印控制指针
func xlsxScanObjectPrMeta(raw []byte, extraRels []xlsxPreservedInlineRel) (previewData []byte, previewFormat string, hasAnchor bool, fCol, fRow int, fColOff, fRowOff float64, tCol, tRow int, tColOff, tRowOff float64, hidden bool, printObj *bool) {
	if len(raw) == 0 {
		return
	}
	tCol, tRow = -1, -1
	inFrom, inTo := false, false
	pictRID := ""
	sc := newXMLScanner(raw)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "objectPr", "controlPr":
				if pv, ok := sc.attrString("print"); ok {
					b := parseXMLBoolAttr(pv)
					printObj = &b
				}
				if pv, ok := sc.attrString("fPrintsWithSheet"); ok {
					b := parseXMLBoolAttr(pv)
					printObj = &b
				}
				if hv, ok := sc.attrString("hidden"); ok && parseXMLBoolAttr(hv) {
					hidden = true
				}
				if rid := xlsxAttrRelID(sc, "id"); rid != "" {
					pictRID = rid
				}
			case "from":
				inFrom = sc.kind == xmlStart
			case "to":
				inTo = sc.kind == xmlStart
			case "col":
				if (inFrom || inTo) && sc.kind == xmlStart {
					v, _ := strconv.Atoi(strings.TrimSpace(sc.readElementText()))
					if inFrom {
						fCol = v
						hasAnchor = true
					} else {
						tCol = v
					}
					continue
				}
			case "row":
				if (inFrom || inTo) && sc.kind == xmlStart {
					v, _ := strconv.Atoi(strings.TrimSpace(sc.readElementText()))
					if inFrom {
						fRow = v
						hasAnchor = true
					} else {
						tRow = v
					}
					continue
				}
			case "colOff":
				if (inFrom || inTo) && sc.kind == xmlStart {
					if v, err := strconv.ParseFloat(strings.TrimSpace(sc.readElementText()), 64); err == nil {
						if inFrom {
							fColOff = emuToPt(v)
						} else {
							tColOff = emuToPt(v)
						}
					}
					continue
				}
			case "rowOff":
				if (inFrom || inTo) && sc.kind == xmlStart {
					if v, err := strconv.ParseFloat(strings.TrimSpace(sc.readElementText()), 64); err == nil {
						if inFrom {
							fRowOff = emuToPt(v)
						} else {
							tRowOff = emuToPt(v)
						}
					}
					continue
				}
			}
		case xmlEnd:
			if sc.isLocal("from") {
				inFrom = false
			} else if sc.isLocal("to") {
				inTo = false
			}
		}
	}
	detectPreviewFmt := func(target, ct string, data []byte) string {
		if fn := baseimg.Detect(data); fn != "" {
			return fn
		}
		lowT := strings.ToLower(target)
		lowCT := strings.ToLower(ct)
		switch {
		case strings.HasSuffix(lowT, ".emf") || strings.Contains(lowCT, "emf"):
			return "emf"
		case strings.HasSuffix(lowT, ".wmf") || strings.Contains(lowCT, "wmf"):
			return "wmf"
		case strings.HasSuffix(lowT, ".png") || strings.Contains(lowCT, "png"):
			return "png"
		case strings.HasSuffix(lowT, ".jpg") || strings.HasSuffix(lowT, ".jpeg") || strings.Contains(lowCT, "jpeg"):
			return "jpeg"
		}
		return ""
	}
	for _, er := range extraRels {
		if len(er.data) == 0 {
			continue
		}
		if pictRID != "" && er.relID == pictRID {
			if fm := detectPreviewFmt(er.target, er.contentType, er.data); fm != "" {
				previewData = bytes.Clone(er.data)
				previewFormat = fm
				return
			}
		}
	}
	for _, er := range extraRels {
		if len(er.data) == 0 {
			continue
		}
		if strings.Contains(strings.ToLower(er.relType), "/image") || strings.Contains(strings.ToLower(er.target), "/media/") {
			if fm := detectPreviewFmt(er.target, er.contentType, er.data); fm != "" {
				previewData = bytes.Clone(er.data)
				previewFormat = fm
				return
			}
		}
	}
	return
}

// xlsxScanOLEObjects 扫描工作表<oleObjects>并捕获每个OLE对象元数据、原始XML节点与关联OPC关系负载
// 入参: sc XML扫描器, pkg 只读OPC容器包, sheetPath 当前工作表部件路径
// 返回: []SheetOLEObject 解析得到的OLE对象切片
func xlsxScanOLEObjects(sc *xmlScanner, pkg *opcPackage, sheetPath string) []SheetOLEObject {
	if sc.kind != xmlStart {
		return nil
	}
	relMap := make(map[string]opcRel)
	if pkg != nil && sheetPath != "" {
		if rels, err := pkg.relsFor(sheetPath); err == nil {
			for _, r := range rels {
				relMap[r.ID] = r
			}
		}
	}
	var out []SheetOLEObject
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("AlternateContent") && sc.kind == xmlStart {
				start := sc.tagStart
				sc.skipElement()
				raw := bytes.Clone(sc.data[start:sc.pos])
				inner := newXMLScanner(raw)
				for inner.next() {
					if (inner.kind == xmlStart || inner.kind == xmlSelfClose) && inner.isLocal("oleObject") {
						item := xlsxBuildOLEObjectMeta(inner, raw, pkg, sheetPath, relMap)
						item.extraRels = xlsxExtractExtraRelsFromRawXML(raw, item.RelID, pkg, sheetPath, relMap)
						item.PreviewData, item.PreviewFormat, item.HasAnchor, item.FromCol, item.FromRow, item.FromColOff, item.FromRowOff, item.ToCol, item.ToRow, item.ToColOff, item.ToRowOff, item.Hidden, item.PrintObject = xlsxScanObjectPrMeta(raw, item.extraRels)
						out = append(out, item)
						break
					}
				}
				continue
			}
			if sc.isLocal("oleObject") {
				start := sc.tagStart
				item := xlsxBuildOLEObjectMeta(sc, nil, pkg, sheetPath, relMap)
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				item.RawXML = bytes.Clone(sc.data[start:sc.pos])
				item.extraRels = xlsxExtractExtraRelsFromRawXML(item.RawXML, item.RelID, pkg, sheetPath, relMap)
				item.PreviewData, item.PreviewFormat, item.HasAnchor, item.FromCol, item.FromRow, item.FromColOff, item.FromRowOff, item.ToCol, item.ToRow, item.ToColOff, item.ToRowOff, item.Hidden, item.PrintObject = xlsxScanObjectPrMeta(item.RawXML, item.extraRels)
				out = append(out, item)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxBuildOLEObjectMeta 从当前<oleObject>节点属性组装SheetOLEObject元数据并读取内嵌部件数据
// 入参: sc 停留在oleObject节点的XML扫描器, raw 原始节点字节, pkg 只读OPC容器包, sheetPath 当前工作表路径, relMap 工作表关系映射
// 返回: SheetOLEObject 填充完成的OLE对象模型
func xlsxBuildOLEObjectMeta(sc *xmlScanner, raw []byte, pkg *opcPackage, sheetPath string, relMap map[string]opcRel) SheetOLEObject {
	item := SheetOLEObject{
		ProgID:    decodeXString(sc.attrValue("progId")),
		Link:      decodeXString(sc.attrValue("link")),
		DVASpect:  sc.attrValue("dvAspect"),
		OLEUpdate: sc.attrValue("oleUpdate"),
		AutoLoad:  parseXMLBoolAttr(sc.attrValue("autoLoad")),
		RelID:     xlsxAttrRelID(sc, "id"),
		RawXML:    raw,
	}
	if sid, ok := parseIntBytes(attrOrEmpty(sc, "shapeId")); ok && sid > 0 {
		item.ShapeID = int(sid)
	}
	if item.RelID != "" {
		if rel, ok := relMap[item.RelID]; ok {
			item.RelType = rel.Type
			item.TargetMode = rel.TargetMode
			if strings.EqualFold(rel.TargetMode, "External") {
				item.Target = rel.Target
			} else if pkg != nil {
				target := pkg.resolveTarget(sheetPath, rel.Target)
				item.Target = target
				item.ContentType = pkg.contentType(target)
				if data, rerr := pkg.readPart(target); rerr == nil && len(data) > 0 {
					item.Data = bytes.Clone(data)
				}
			}
		}
	}
	return item
}

// xlsxScanControls 扫描工作表<controls>区分传统表单控件关系与ActiveX控件节点并无损捕获ActiveX原始XML与关联部件
// 入参: sc XML扫描器, pkg 只读OPC容器包, sheetPath 当前工作表部件路径, ctrlRIDs 输出传统表单控件shapeId到rId映射
// 返回: []SheetActiveXControl 解析得到的ActiveX控件切片
func xlsxScanControls(sc *xmlScanner, pkg *opcPackage, sheetPath string, ctrlRIDs map[int]string) []SheetActiveXControl {
	if sc.kind != xmlStart {
		return nil
	}
	relMap := make(map[string]opcRel)
	if pkg != nil && sheetPath != "" {
		if rels, err := pkg.relsFor(sheetPath); err == nil {
			for _, r := range rels {
				relMap[r.ID] = r
			}
		}
	}
	recordControl := func(ctrlSc *xmlScanner, raw []byte, out *[]SheetActiveXControl) {
		sid, _ := parseIntBytes(attrOrEmpty(ctrlSc, "shapeId"))
		rid := xlsxAttrRelID(ctrlSc, "id")
		name := decodeXString(ctrlSc.attrValue("name"))
		rel, hasRel := relMap[rid]
		isActiveX := hasRel && matchRelType(rel.Type, xlsxRelControl)
		if !isActiveX && hasRel && strings.Contains(strings.ToLower(rel.Target), "activex") {
			isActiveX = true
		}
		if isActiveX {
			ax := SheetActiveXControl{
				ShapeID:   int(sid),
				Name:      name,
				RelID:     rid,
				RelType:   rel.Type,
				RawXML:    raw,
				extraRels: xlsxExtractExtraRelsFromRawXML(raw, rid, pkg, sheetPath, relMap),
			}
			if pkg != nil {
				target := pkg.resolveTarget(sheetPath, rel.Target)
				ax.Target = target
				ax.ContentType = pkg.contentType(target)
				if data, rerr := pkg.readPart(target); rerr == nil && len(data) > 0 {
					ax.Data = bytes.Clone(data)
				}
			}
			ax.PreviewData, ax.PreviewFormat, ax.HasAnchor, ax.FromCol, ax.FromRow, ax.FromColOff, ax.FromRowOff, ax.ToCol, ax.ToRow, ax.ToColOff, ax.ToRowOff, ax.Hidden, ax.PrintObject = xlsxScanObjectPrMeta(raw, ax.extraRels)
			*out = append(*out, ax)
		} else if sid > 0 && rid != "" {
			ctrlRIDs[int(sid)] = rid
		}
	}
	var out []SheetActiveXControl
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("AlternateContent") && sc.kind == xmlStart {
				start := sc.tagStart
				sc.skipElement()
				raw := bytes.Clone(sc.data[start:sc.pos])
				inner := newXMLScanner(raw)
				for inner.next() {
					if (inner.kind == xmlStart || inner.kind == xmlSelfClose) && inner.isLocal("control") {
						recordControl(inner, raw, &out)
						break
					}
				}
				continue
			}
			if sc.isLocal("control") {
				start := sc.tagStart
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				raw := bytes.Clone(sc.data[start:sc.pos])
				inner := newXMLScanner(raw)
				for inner.next() {
					if (inner.kind == xmlStart || inner.kind == xmlSelfClose) && inner.isLocal("control") {
						recordControl(inner, raw, &out)
						break
					}
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxParsePivotTableXML 解析xl/pivotTables/*.xml及关联pivotCacheDefinition.xml为公开PivotTable模型
// 入参: pkg 只读OPC容器包, ptPath 数据透视表部件路径, styles 工作簿样式表（可选，用于解析自定义数字格式）
// 返回: PivotTable 数据透视表模型, bool 是否解析成功
func xlsxParsePivotTableXML(pkg *opcPackage, ptPath string, styles *xlsxStyles) (PivotTable, bool) {
	if pkg == nil || ptPath == "" {
		return PivotTable{}, false
	}
	data, err := pkg.readPart(ptPath)
	if err != nil || len(data) == 0 {
		return PivotTable{}, false
	}
	pt := PivotTable{origPartPath: ptPath}
	sc := newXMLScanner(data)
	found := false
	section := ""
	curFieldIdx := -1
	inFieldItems := false
	inAutoSortScope := false
	inSortDataRef := false
	inFilter := false
	inAxisItem := false
	inFormat := false
	inFormatArea := false
	inFormatRef := false
	inCondFmt := false
	curFilterFld := -1
	var curFilter PivotFilter
	var curAxisItem PivotAxisItemMeta
	var curFormat PivotFormatRule
	var curCondFmt PivotConditionalFormat
	curCustomIdx := 0
	var fieldHiddenIdx [][]int
	var fieldCollapsedIdx [][]int
	var fieldItemSharedIdx [][]int
	var pendingFilters map[int][]PivotFilter
	recordFilter := func(fld int, flt PivotFilter) {
		if fld < 0 {
			return
		}
		if fld < len(pt.Fields) {
			pt.Fields[fld].Filters = append(pt.Fields[fld].Filters, flt)
			return
		}
		if pendingFilters == nil {
			pendingFilters = make(map[int][]PivotFilter)
		}
		pendingFilters[fld] = append(pendingFilters[fld], flt)
	}
	subtotalAttrs := [][2]string{
		{"sumSubtotal", "sum"},
		{"countASubtotal", "countA"},
		{"avgSubtotal", "avg"},
		{"maxSubtotal", "max"},
		{"minSubtotal", "min"},
		{"productSubtotal", "product"},
		{"countSubtotal", "count"},
		{"stdDevSubtotal", "stdDev"},
		{"stdDevPSubtotal", "stdDevP"},
		{"varSubtotal", "var"},
		{"varPSubtotal", "varP"},
	}
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "pivotTableDefinition":
				found = true
				pt.Name = decodeXString(sc.attrValue("name"))
				if cid, ok := parseIntBytes(attrOrEmpty(sc, "cacheId")); ok {
					pt.CacheID = int(cid)
				}
				if s, ok := sc.attrString("rowGrandTotals"); ok {
					v := parseXMLBoolAttr(s)
					pt.RowGrandTotals = &v
				}
				if s, ok := sc.attrString("colGrandTotals"); ok {
					v := parseXMLBoolAttr(s)
					pt.ColGrandTotals = &v
				}
				if s, ok := sc.attrString("compact"); ok {
					pt.Compact = parseXMLBoolAttr(s)
				}
				if s, ok := sc.attrString("outline"); ok {
					pt.Outline = parseXMLBoolAttr(s)
				}
			case "location":
				if m, ok := xlsxParseRangeRef(sc.attrValue("ref")); ok {
					pt.Location = m
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "firstHeaderRow")); ok && v >= 0 {
					pt.FirstHeaderRow = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "firstDataRow")); ok && v >= 0 {
					pt.FirstDataRow = int(v)
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "firstDataCol")); ok && v >= 0 {
					pt.FirstDataCol = int(v)
				}
			case "pivotFields", "rowFields", "colFields", "pageFields", "dataFields", "filters", "rowItems", "colItems", "formats", "conditionalFormats":
				if sc.kind == xmlStart {
					section = loc
				}
			case "conditionalFormat":
				if section == "conditionalFormats" {
					curCondFmt = PivotConditionalFormat{
						Scope: sc.attrValue("scope"),
						Type:  sc.attrValue("type"),
					}
					if pv, ok := parseIntBytes(attrOrEmpty(sc, "priority")); ok {
						curCondFmt.Priority = int(pv)
					}
					if sc.kind == xmlStart {
						inCondFmt = true
					} else {
						pt.ConditionalFormats = append(pt.ConditionalFormats, curCondFmt)
					}
				}
			case "i":
				if section == "rowItems" || section == "colItems" {
					curAxisItem = PivotAxisItemMeta{Type: sc.attrValue("t")}
					if rv, ok := parseIntBytes(attrOrEmpty(sc, "r")); ok && rv > 0 {
						curAxisItem.Repeat = int(rv)
					}
					if iv, ok := parseIntBytes(attrOrEmpty(sc, "i")); ok && iv >= 0 {
						curAxisItem.DataIndex = int(iv)
					}
					if sc.kind == xmlStart {
						inAxisItem = true
					} else if section == "rowItems" {
						pt.RowItems = append(pt.RowItems, curAxisItem)
					} else {
						pt.ColItems = append(pt.ColItems, curAxisItem)
					}
				}
			case "format":
				if section == "formats" {
					curFormat = PivotFormatRule{
						DxfID:    -1,
						Action:   sc.attrValue("action"),
						DataOnly: true,
					}
					if did, ok := parseIntBytes(attrOrEmpty(sc, "dxfId")); ok && did >= 0 {
						curFormat.DxfID = int(did)
					}
					if sc.kind == xmlStart {
						inFormat = true
						inFormatArea = false
						inFormatRef = false
					} else if curFormat.DxfID >= 0 {
						pt.Formats = append(pt.Formats, curFormat)
					}
				}
			case "pivotArea":
				if (section == "formats" && inFormat) || (section == "conditionalFormats" && inCondFmt) {
					if section == "conditionalFormats" && inCondFmt {
						curFormat = PivotFormatRule{DxfID: -1, DataOnly: true}
					}
					curFormat.Type = sc.attrValue("type")
					sData, hasDataOnly := sc.attrString("dataOnly")
					if hasDataOnly {
						curFormat.DataOnly = parseXMLBoolAttr(sData)
					}
					curFormat.LabelOnly = parseXMLBoolAttr(sc.attrValue("labelOnly"))
					if curFormat.LabelOnly && !hasDataOnly {
						curFormat.DataOnly = false
					}
					curFormat.GrandRow = parseXMLBoolAttr(sc.attrValue("grandRow"))
					curFormat.GrandCol = parseXMLBoolAttr(sc.attrValue("grandCol"))
					if fv, ok := parseIntBytes(attrOrEmpty(sc, "field")); ok {
						curFormat.Field = int(fv)
						curFormat.HasField = true
					}
					inFormatArea = sc.kind == xmlStart
					if !inFormatArea && section == "conditionalFormats" && inCondFmt {
						curCondFmt.Areas = append(curCondFmt.Areas, curFormat)
					}
				}
			case "pivotField":
				if section == "pivotFields" {
					axis := ""
					switch strings.ToLower(sc.attrValue("axis")) {
					case "axisrow":
						axis = "row"
					case "axiscol":
						axis = "col"
					case "axispage":
						axis = "page"
					case "axisvalues":
						axis = "data"
					}
					if parseXMLBoolAttr(sc.attrValue("dataField")) && axis == "" {
						axis = "data"
					}
					pf := PivotField{
						Name:     decodeXString(sc.attrValue("name")),
						Axis:     axis,
						SortType: sc.attrValue("sortType"),
						AutoShow: parseXMLBoolAttr(sc.attrValue("autoShow")),
					}
					for _, sa := range subtotalAttrs {
						if parseXMLBoolAttr(sc.attrValue(sa[0])) {
							pf.Subtotals = append(pf.Subtotals, sa[1])
						}
					}
					if rb, ok := parseIntBytes(attrOrEmpty(sc, "rankBy")); ok && rb >= 0 {
						idx := int(rb)
						pf.SortByDataField = &idx
					}
					if s, ok := sc.attrString("subtotalTop"); ok {
						v := parseXMLBoolAttr(s)
						pf.SubtotalTop = &v
					}
					if s, ok := sc.attrString("defaultSubtotal"); ok {
						v := parseXMLBoolAttr(s)
						pf.ShowSubtotals = &v
					}
					pt.Fields = append(pt.Fields, pf)
					fieldHiddenIdx = append(fieldHiddenIdx, nil)
					fieldCollapsedIdx = append(fieldCollapsedIdx, nil)
					fieldItemSharedIdx = append(fieldItemSharedIdx, nil)
					curFieldIdx = len(pt.Fields) - 1
					inFieldItems = false
					inAutoSortScope = false
					inSortDataRef = false
				}
			case "items":
				if section == "pivotFields" && curFieldIdx >= 0 {
					inFieldItems = sc.kind == xmlStart
				}
			case "item":
				if section == "pivotFields" && inFieldItems && curFieldIdx >= 0 {
					if x, ok := parseIntBytes(attrOrEmpty(sc, "x")); ok && x >= 0 {
						fieldItemSharedIdx[curFieldIdx] = append(fieldItemSharedIdx[curFieldIdx], int(x))
						if parseXMLBoolAttr(sc.attrValue("h")) {
							fieldHiddenIdx[curFieldIdx] = append(fieldHiddenIdx[curFieldIdx], int(x))
						}
						if sd, hasSD := sc.attrString("sd"); hasSD && !parseXMLBoolAttr(sd) {
							fieldCollapsedIdx[curFieldIdx] = append(fieldCollapsedIdx[curFieldIdx], int(x))
						}
					} else {
						fieldItemSharedIdx[curFieldIdx] = append(fieldItemSharedIdx[curFieldIdx], -1)
					}
				}
			case "autoSortScope":
				if section == "pivotFields" && curFieldIdx >= 0 && sc.kind == xmlStart {
					inAutoSortScope = true
					inSortDataRef = false
				}
			case "reference":
				if section == "pivotFields" && inAutoSortScope && curFieldIdx >= 0 {
					if fVal, ok := parseIntBytes(attrOrEmpty(sc, "field")); ok && (fVal == 4294967294 || fVal == -2) {
						inSortDataRef = sc.kind == xmlStart
					}
				} else if ((section == "formats" && inFormat) || (section == "conditionalFormats" && inCondFmt)) && inFormatArea {
					if fVal, ok := parseIntBytes(attrOrEmpty(sc, "field")); ok {
						if fVal == 4294967294 {
							curFormat.Field = -2
						} else {
							curFormat.Field = int(fVal)
						}
						curFormat.HasField = true
					}
					inFormatRef = sc.kind == xmlStart
				}
			case "x":
				if (section == "rowItems" || section == "colItems") && inAxisItem {
					v := 0
					if iv, ok := parseIntBytes(attrOrEmpty(sc, "v")); ok {
						v = int(iv)
					}
					curAxisItem.ItemIDs = append(curAxisItem.ItemIDs, v)
				} else if ((section == "formats" && inFormat) || (section == "conditionalFormats" && inCondFmt)) && inFormatRef {
					if v, ok := parseIntBytes(attrOrEmpty(sc, "v")); ok {
						curFormat.ItemValues = append(curFormat.ItemValues, int(v))
					}
				} else if section == "pivotFields" && inAutoSortScope && inSortDataRef && curFieldIdx >= 0 && curFieldIdx < len(pt.Fields) {
					if v, ok := parseIntBytes(attrOrEmpty(sc, "v")); ok && v >= 0 {
						idx := int(v)
						pt.Fields[curFieldIdx].SortByDataField = &idx
					}
				}
			case "filter":
				if section == "filters" {
					fldVal, okFld := parseIntBytes(attrOrEmpty(sc, "fld"))
					if okFld && fldVal >= 0 {
						curFilterFld = int(fldVal)
						curFilter = PivotFilter{
							Type:         sc.attrValue("type"),
							Top:          true,
							StringValue1: decodeXString(sc.attrValue("stringValue1")),
							StringValue2: decodeXString(sc.attrValue("stringValue2")),
						}
						if mf, okM := parseIntBytes(attrOrEmpty(sc, "iMeasureFld")); okM && mf >= 0 {
							curFilter.DataFieldIdx = int(mf)
						}
						curCustomIdx = 0
						if sc.kind == xmlStart {
							inFilter = true
						} else {
							recordFilter(curFilterFld, curFilter)
							curFilterFld = -1
						}
					}
				}
			case "top10":
				if section == "filters" && inFilter {
					if topAttr, okT := sc.attrString("top"); okT {
						curFilter.Top = parseXMLBoolAttr(topAttr)
					}
					if vStr := strings.TrimSpace(sc.attrValue("val")); vStr != "" {
						if fv, err := strconv.ParseFloat(vStr, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
							curFilter.Value1 = fv
						}
					}
				}
			case "customFilter":
				if section == "filters" && inFilter {
					valStr := decodeXString(sc.attrValue("val"))
					if curCustomIdx == 0 {
						if fv, err := strconv.ParseFloat(strings.TrimSpace(valStr), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
							curFilter.Value1 = fv
						}
						if curFilter.StringValue1 == "" {
							curFilter.StringValue1 = valStr
						}
					} else if curCustomIdx == 1 {
						if fv, err := strconv.ParseFloat(strings.TrimSpace(valStr), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
							curFilter.Value2 = fv
						}
						if curFilter.StringValue2 == "" {
							curFilter.StringValue2 = valStr
						}
					}
					curCustomIdx++
				}
			case "field":
				if x, ok := parseIntBytes(attrOrEmpty(sc, "x")); ok {
					switch section {
					case "rowFields":
						pt.RowFields = append(pt.RowFields, int(x))
						if int(x) == -2 {
							pt.DataOnRows = true
						}
					case "colFields":
						pt.ColFields = append(pt.ColFields, int(x))
					}
				}
			case "pageField":
				if section == "pageFields" {
					if fld, ok := parseIntBytes(attrOrEmpty(sc, "fld")); ok {
						pt.PageFields = append(pt.PageFields, int(fld))
						if it, iok := parseIntBytes(attrOrEmpty(sc, "item")); iok && it >= 0 {
							if pt.PageFilterValues == nil {
								pt.PageFilterValues = make(map[int]string)
							}
							pt.PageFilterValues[int(fld)] = strconv.Itoa(int(it))
						}
					}
				}
			case "dataField":
				if section == "dataFields" {
					df := PivotDataField{
						Name:       decodeXString(sc.attrValue("name")),
						Subtotal:   sc.attrValue("subtotal"),
						ShowDataAs: sc.attrValue("showDataAs"),
					}
					if df.Subtotal == "" {
						df.Subtotal = "sum"
					}
					if fld, ok := parseIntBytes(attrOrEmpty(sc, "fld")); ok {
						df.FieldIdx = int(fld)
					}
					if bfRaw := attrOrEmpty(sc, "baseField"); len(bfRaw) > 0 {
						if bf, ok := parseIntBytes(bfRaw); ok {
							df.BaseField = int(bf)
							df.hasBaseField = true
						}
					}
					if biRaw := attrOrEmpty(sc, "baseItem"); len(biRaw) > 0 {
						if bi, ok := parseIntBytes(biRaw); ok {
							df.BaseItem = int(bi)
							df.hasBaseItem = true
						}
					}
					if nfid, ok := parseIntBytes(attrOrEmpty(sc, "numFmtId")); ok {
						if code, cok := xlsxBuiltinNumFmts[int(nfid)]; cok {
							df.NumFmt = code
						} else if styles != nil {
							if code, cok2 := styles.numFmts[int(nfid)]; cok2 {
								df.NumFmt = code
							}
						}
					}
					pt.DataFields = append(pt.DataFields, df)
				}
			case "pivotTableStyleInfo":
				pt.StyleName = sc.attrValue("name")
				pt.ShowRowHeaders = parseXMLBoolAttr(sc.attrValue("showRowHeaders"))
				pt.ShowColHeaders = parseXMLBoolAttr(sc.attrValue("showColHeaders"))
				pt.ShowRowStripes = parseXMLBoolAttr(sc.attrValue("showRowStripes"))
				pt.ShowColStripes = parseXMLBoolAttr(sc.attrValue("showColStripes"))
				pt.ShowLastColumn = parseXMLBoolAttr(sc.attrValue("showLastColumn"))
			}
		case xmlEnd:
			loc := string(sc.local)
			if loc == "i" && inAxisItem {
				if section == "rowItems" {
					pt.RowItems = append(pt.RowItems, curAxisItem)
				} else if section == "colItems" {
					pt.ColItems = append(pt.ColItems, curAxisItem)
				}
				inAxisItem = false
			} else if loc == "reference" {
				inSortDataRef = false
				inFormatRef = false
			} else if loc == "pivotArea" {
				if section == "conditionalFormats" && inCondFmt && inFormatArea {
					curCondFmt.Areas = append(curCondFmt.Areas, curFormat)
				}
				inFormatArea = false
				inFormatRef = false
			} else if loc == "conditionalFormat" && inCondFmt {
				pt.ConditionalFormats = append(pt.ConditionalFormats, curCondFmt)
				inCondFmt = false
				inFormatArea = false
				inFormatRef = false
			} else if loc == "format" && inFormat {
				if curFormat.DxfID >= 0 {
					pt.Formats = append(pt.Formats, curFormat)
				}
				inFormat = false
				inFormatArea = false
				inFormatRef = false
			} else if loc == "items" {
				inFieldItems = false
			} else if loc == "autoSortScope" {
				inAutoSortScope = false
				inSortDataRef = false
			} else if loc == "filter" && inFilter {
				if curFilterFld >= 0 {
					recordFilter(curFilterFld, curFilter)
				}
				inFilter = false
				curFilterFld = -1
			} else if loc == "pivotField" {
				curFieldIdx = -1
				inFieldItems = false
				inAutoSortScope = false
				inSortDataRef = false
			} else if loc == section {
				section = ""
			}
		}
	}
	if !found {
		return PivotTable{}, false
	}
	if r, ok := pkg.firstRelByType(ptPath, xlsxRelPivotCacheDef); ok {
		cachePath := pkg.resolveTarget(ptPath, r.Target)
		pt.origCachePath = cachePath
		if rr, rok := pkg.firstRelByType(cachePath, xlsxRelPivotCacheRecords); rok {
			pt.origCacheRecPath = pkg.resolveTarget(cachePath, rr.Target)
		}
		if cData, cerr := pkg.readPart(cachePath); cerr == nil && len(cData) > 0 {
			csc := newXMLScanner(cData)
			fieldIdx := -1
			inShared := false
			inCalcItems := false
			inCalcItem := false
			inCalcItemRef := false
			calcItemRefField := -1
			var curCalcItem PivotCalculatedItem
			finalizeCalcItem := func() {
				if curCalcItem.Formula == "" {
					return
				}
				if curCalcItem.FieldIdx >= 0 && curCalcItem.FieldIdx < len(pt.Fields) && curCalcItem.Field == "" {
					curCalcItem.Field = pt.Fields[curCalcItem.FieldIdx].Name
				}
				if curCalcItem.Name == "" {
					name, _ := xlsxSplitCalcItemFormula("", curCalcItem.Formula)
					curCalcItem.Name = name
				}
				pt.CalculatedItems = append(pt.CalculatedItems, curCalcItem)
			}
			for csc.next() {
				switch csc.kind {
				case xmlStart, xmlSelfClose:
					loc := string(csc.local)
					switch loc {
					case "pivotCacheDefinition":
						if parseXMLBoolAttr(csc.attrValue("supportSubquery")) || parseXMLBoolAttr(csc.attrValue("supportAdvancedDrill")) {
							pt.IsOLAP = true
						}
					case "cacheSource":
						srcType := strings.TrimSpace(csc.attrValue("type"))
						pt.CacheSourceType = srcType
						if cid, ok := parseIntBytes(attrOrEmpty(csc, "connectionId")); ok && cid > 0 {
							pt.ConnectionID = int(cid)
						}
						if !strings.EqualFold(srcType, "worksheet") && srcType != "" {
							pt.IsOLAP = true
						}
					case "cacheHierarchies", "kpis", "tupleCache", "olap":
						pt.IsOLAP = true
					case "worksheetSource":
						pt.SourceSheet = decodeXString(csc.attrValue("sheet"))
						pt.SourceRef = csc.attrValue("ref")
						pt.SourceTable = decodeXString(csc.attrValue("name"))
					case "cacheField":
						fieldIdx++
						fname := decodeXString(csc.attrValue("name"))
						formula := decodeXString(csc.attrValue("formula"))
						for len(pt.Fields) <= fieldIdx {
							pt.Fields = append(pt.Fields, PivotField{})
						}
						if pt.Fields[fieldIdx].Name == "" {
							pt.Fields[fieldIdx].Name = fname
						}
						if formula != "" {
							cf := PivotCalculatedField{Name: fname, Formula: formula}
							if nfid, ok := parseIntBytes(attrOrEmpty(csc, "numFmtId")); ok {
								if code, cok := xlsxBuiltinNumFmts[int(nfid)]; cok {
									cf.NumFmt = code
								} else if styles != nil {
									if code, cok2 := styles.numFmts[int(nfid)]; cok2 {
										cf.NumFmt = code
									}
								}
							}
							pt.CalculatedFields = append(pt.CalculatedFields, cf)
						}
					case "rangePr":
						if fieldIdx >= 0 && fieldIdx < len(pt.Fields) {
							g := &PivotFieldGrouping{
								GroupBy:   csc.attrValue("groupBy"),
								StartDate: csc.attrValue("startDate"),
								EndDate:   csc.attrValue("endDate"),
							}
							if g.GroupBy == "" {
								g.GroupBy = "range"
							}
							if s := csc.attrValue("startNum"); s != "" {
								if fv, err := strconv.ParseFloat(s, 64); err == nil {
									g.StartNum = fv
									g.HasStart = true
								}
							}
							if s := csc.attrValue("endNum"); s != "" {
								if fv, err := strconv.ParseFloat(s, 64); err == nil {
									g.EndNum = fv
									g.HasEnd = true
								}
							}
							if s := csc.attrValue("groupInterval"); s != "" {
								if fv, err := strconv.ParseFloat(s, 64); err == nil {
									g.Interval = fv
								}
							}
							pt.Fields[fieldIdx].Grouping = g
						}
					case "sharedItems":
						if csc.kind == xmlStart {
							inShared = true
						}
					case "s", "n", "b", "d", "e":
						if inShared && fieldIdx >= 0 && fieldIdx < len(pt.Fields) {
							val := decodeXString(csc.attrValue("v"))
							if loc == "b" {
								if parseXMLBoolAttr(val) {
									val = "TRUE"
								} else {
									val = "FALSE"
								}
							}
							pt.Fields[fieldIdx].Items = append(pt.Fields[fieldIdx].Items, val)
							pt.Fields[fieldIdx].ItemTypes = append(pt.Fields[fieldIdx].ItemTypes, loc)
						}
					case "m":
						if inShared && fieldIdx >= 0 && fieldIdx < len(pt.Fields) {
							pt.Fields[fieldIdx].Items = append(pt.Fields[fieldIdx].Items, "")
							pt.Fields[fieldIdx].ItemTypes = append(pt.Fields[fieldIdx].ItemTypes, "m")
						}
					case "calculatedItems":
						if csc.kind == xmlStart {
							inCalcItems = true
						}
					case "calculatedItem":
						if inCalcItems {
							curCalcItem = PivotCalculatedItem{
								FieldIdx: -1,
								Name:     decodeXString(csc.attrValue("name")),
								Formula:  decodeXString(csc.attrValue("formula")),
							}
							if fv, ok := parseIntBytes(attrOrEmpty(csc, "field")); ok && fv >= 0 {
								curCalcItem.FieldIdx = int(fv)
							}
							if csc.kind == xmlStart {
								inCalcItem = true
								inCalcItemRef = false
								calcItemRefField = curCalcItem.FieldIdx
							} else {
								finalizeCalcItem()
							}
						}
					case "reference":
						if inCalcItem {
							refFld := curCalcItem.FieldIdx
							if fv, ok := parseIntBytes(attrOrEmpty(csc, "field")); ok && fv >= 0 {
								refFld = int(fv)
								if curCalcItem.FieldIdx < 0 {
									curCalcItem.FieldIdx = refFld
								}
							}
							if csc.kind == xmlStart {
								inCalcItemRef = true
								calcItemRefField = refFld
							}
						}
					case "x":
						if inCalcItem && inCalcItemRef && curCalcItem.Name == "" {
							if xv, ok := parseIntBytes(attrOrEmpty(csc, "v")); ok && xv >= 0 {
								fIdx := calcItemRefField
								if fIdx < 0 {
									fIdx = curCalcItem.FieldIdx
								}
								if fIdx >= 0 && fIdx < len(pt.Fields) && int(xv) < len(pt.Fields[fIdx].Items) {
									curCalcItem.Name = pt.Fields[fIdx].Items[int(xv)]
								}
							}
						}
					}
				case xmlEnd:
					loc := string(csc.local)
					if loc == "sharedItems" {
						inShared = false
					} else if loc == "reference" && inCalcItemRef {
						inCalcItemRef = false
					} else if loc == "calculatedItem" && inCalcItem {
						finalizeCalcItem()
						inCalcItem = false
						inCalcItemRef = false
					} else if loc == "calculatedItems" {
						inCalcItems = false
					}
				}
			}
		}
	}
	for fi, flts := range pendingFilters {
		if fi >= 0 && fi < len(pt.Fields) {
			pt.Fields[fi].Filters = append(pt.Fields[fi].Filters, flts...)
		}
	}
	for fi, sMap := range fieldItemSharedIdx {
		if fi < len(pt.Fields) && len(sMap) > 0 {
			pt.Fields[fi].itemSharedIdx = sMap
		}
	}
	for fi, hiddenList := range fieldHiddenIdx {
		if fi < len(pt.Fields) && len(hiddenList) > 0 {
			for _, xi := range hiddenList {
				if xi >= 0 && xi < len(pt.Fields[fi].Items) {
					pt.Fields[fi].HiddenItems = append(pt.Fields[fi].HiddenItems, pt.Fields[fi].Items[xi])
				}
			}
		}
	}
	for fi, collapsedList := range fieldCollapsedIdx {
		if fi < len(pt.Fields) && len(collapsedList) > 0 {
			for _, xi := range collapsedList {
				if xi >= 0 && xi < len(pt.Fields[fi].Items) {
					pt.Fields[fi].CollapsedItems = append(pt.Fields[fi].CollapsedItems, pt.Fields[fi].Items[xi])
				}
			}
		}
	}
	if len(pt.RowItems) > 0 && len(pt.RowFields) > 0 {
		collapsedByField := make(map[int]map[int]bool)
		for fi, cl := range fieldCollapsedIdx {
			if len(cl) > 0 {
				m := make(map[int]bool, len(cl))
				for _, xi := range cl {
					m[xi] = true
				}
				collapsedByField[fi] = m
			}
		}
		if len(collapsedByField) > 0 {
			for ri := range pt.RowItems {
				item := &pt.RowItems[ri]
				for pos, xi := range item.ItemIDs {
					rfPos := item.Repeat + pos
					if rfPos >= 0 && rfPos < len(pt.RowFields) {
						fIdx := pt.RowFields[rfPos]
						realIdx := xi
						if fIdx >= 0 && fIdx < len(fieldItemSharedIdx) && len(fieldItemSharedIdx[fIdx]) > 0 {
							if xi >= 0 && xi < len(fieldItemSharedIdx[fIdx]) {
								realIdx = fieldItemSharedIdx[fIdx][xi]
							} else {
								realIdx = -1
							}
						}
						if realIdx >= 0 && collapsedByField[fIdx][realIdx] {
							item.Collapsed = true
							break
						}
					}
				}
			}
		}
	}
	for fldIdx, rawIdx := range pt.PageFilterValues {
		if fldIdx >= 0 && fldIdx < len(pt.Fields) {
			if xi, err := strconv.Atoi(rawIdx); err == nil && xi >= 0 && xi < len(pt.Fields[fldIdx].Items) {
				pt.PageFilterValues[fldIdx] = pt.Fields[fldIdx].Items[xi]
			}
		}
	}
	for _, pfIdx := range pt.PageFields {
		if pfIdx < 0 || pfIdx >= len(pt.Fields) {
			continue
		}
		if _, hasSingle := pt.PageFilterValues[pfIdx]; hasSingle {
			continue
		}
		pf := pt.Fields[pfIdx]
		if len(pf.HiddenItems) == 0 || len(pf.Items) == 0 {
			continue
		}
		hiddenSet := make(map[string]bool, len(pf.HiddenItems))
		for _, h := range pf.HiddenItems {
			hiddenSet[strings.ToLower(h)] = true
		}
		var selected []string
		for _, it := range pf.Items {
			if !hiddenSet[strings.ToLower(it)] {
				selected = append(selected, it)
			}
		}
		if len(selected) > 0 {
			if pt.PageFilterMultiValues == nil {
				pt.PageFilterMultiValues = make(map[int][]string)
			}
			pt.PageFilterMultiValues[pfIdx] = selected
		}
	}
	return pt, true
}

// xlsxParseExternalLinkXML 解析xl/externalLinks/externalLinkN.xml的目标路径与缓存单元格数据
// 入参: pkg 只读OPC容器包, linkPath 外部链接部件路径, index 1基外部链接序号
// 返回: WorkbookExternalLink 外部链接及缓存工作表模型, bool 是否解析成功
func xlsxParseExternalLinkXML(pkg *opcPackage, linkPath string, index int) (WorkbookExternalLink, bool) {
	if pkg == nil || linkPath == "" {
		return WorkbookExternalLink{}, false
	}
	data, err := pkg.readPart(linkPath)
	if err != nil || len(data) == 0 {
		return WorkbookExternalLink{}, false
	}
	el := WorkbookExternalLink{Index: index}
	if r, ok := pkg.firstRelByType(linkPath, xlsxRelExternalLinkPath); ok {
		el.Target = r.Target
	}
	sc := newXMLScanner(data)
	var sheetNames []string
	sheetDataByID := make(map[int]map[int]map[int]Cell)
	var sheetDataOrder []int
	inSheetData := false
	curSheetID := -1
	var curCells map[int]map[int]Cell
	inCell := false
	curCellRow, curCellCol := -1, -1
	curCellType := ""
	curVal := ""
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "sheetName":
				sheetNames = append(sheetNames, decodeXString(sc.attrValue("val")))
			case "sheetData":
				if sid, ok := parseIntBytes(attrOrEmpty(sc, "sheetId")); ok && sid >= 0 {
					curSheetID = int(sid)
					if cm, exists := sheetDataByID[curSheetID]; exists {
						curCells = cm
					} else {
						curCells = make(map[int]map[int]Cell)
						sheetDataByID[curSheetID] = curCells
						sheetDataOrder = append(sheetDataOrder, curSheetID)
					}
					if sc.kind == xmlStart {
						inSheetData = true
					}
				}
			case "cell":
				if inSheetData && curSheetID >= 0 && curCells != nil {
					if r, c, ok := xlsxParseCellRef(sc.attrValue("r")); ok {
						curCellRow, curCellCol = r, c
						curCellType = sc.attrValue("t")
						curVal = ""
						if sc.kind == xmlStart {
							inCell = true
						}
					}
				}
			case "v":
				if inCell && sc.kind == xmlStart {
					curVal = decodeXString(sc.readElementText())
				}
			}
		case xmlEnd:
			switch string(sc.local) {
			case "cell":
				if inCell && curSheetID >= 0 && curCells != nil && curCellRow >= 0 && curCellCol >= 0 {
					var cell Cell
					switch curCellType {
					case "str":
						cell = Cell{Type: CellString, Raw: curVal, Text: curVal}
					case "b":
						b := parseXMLBoolAttr(curVal)
						if b {
							cell = Cell{Type: CellBool, Raw: "1", Text: "TRUE"}
						} else {
							cell = Cell{Type: CellBool, Raw: "0", Text: "FALSE"}
						}
					case "e":
						cell = Cell{Type: CellError, Raw: curVal, Text: curVal}
					default:
						if fv, perr := strconv.ParseFloat(strings.TrimSpace(curVal), 64); perr == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
							cell = Cell{Type: CellNumber, Raw: curVal, Text: curVal}
						} else if curVal != "" {
							cell = Cell{Type: CellString, Raw: curVal, Text: curVal}
						}
					}
					if curCells[curCellRow] == nil {
						curCells[curCellRow] = make(map[int]Cell)
					}
					curCells[curCellRow][curCellCol] = cell
				}
				inCell = false
			case "sheetData":
				inSheetData = false
				curSheetID = -1
				curCells = nil
			}
		}
	}
	el.Sheets = make([]WorkbookExternalLinkSheet, len(sheetNames))
	for i, name := range sheetNames {
		cells := sheetDataByID[i]
		if cells == nil {
			cells = make(map[int]map[int]Cell)
		}
		el.Sheets[i] = WorkbookExternalLinkSheet{Name: name, Cells: cells}
	}
	const maxExtSheetPad = 256
	for _, sid := range sheetDataOrder {
		if sid < len(sheetNames) {
			continue
		}
		if sid < len(sheetNames)+maxExtSheetPad {
			for len(el.Sheets) <= sid {
				el.Sheets = append(el.Sheets, WorkbookExternalLinkSheet{Cells: make(map[int]map[int]Cell)})
			}
			el.Sheets[sid].Cells = sheetDataByID[sid]
		} else {
			el.Sheets = append(el.Sheets, WorkbookExternalLinkSheet{Cells: sheetDataByID[sid]})
		}
	}
	return el, el.Target != "" || len(el.Sheets) > 0
}

// xlsxScanConditionalFormatting 扫描工作表<conditionalFormatting>块内的全部条件格式规则
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板, dxfs 样式表差分格式切片
// 返回: ConditionalFormatting 条件格式规则集合
func xlsxScanConditionalFormatting(sc *xmlScanner, theme *themeData, pal *[64][3]uint8, dxfs []ConditionalFormatStyle) ConditionalFormatting {
	sq := strings.TrimSpace(sc.attrValue("sqref"))
	cf := ConditionalFormatting{
		SqRef:  sq,
		Ranges: xlsxParseSqRef(sq),
		Pivot:  parseXMLBoolAttr(sc.attrValue("pivot")),
	}
	if sc.kind != xmlStart {
		return cf
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("cfRule") {
				rule := xlsxScanCFRule(sc, theme, pal, dxfs)
				cf.Rules = append(cf.Rules, rule)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return cf
}

// xlsxScanCFRule 扫描单条<cfRule>及其色阶、数据条、图标集、公式与x14扩展标识
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板, dxfs 样式表差分格式切片
// 返回: ConditionalFormatRule 单条条件格式规则
func xlsxScanCFRule(sc *xmlScanner, theme *themeData, pal *[64][3]uint8, dxfs []ConditionalFormatStyle) ConditionalFormatRule {
	rule := ConditionalFormatRule{
		Type:          sc.attrValue("type"),
		Operator:      sc.attrValue("operator"),
		Text:          decodeXString(sc.attrValue("text")),
		TimePeriod:    sc.attrValue("timePeriod"),
		Percent:       parseXMLBoolAttr(sc.attrValue("percent")),
		Bottom:        parseXMLBoolAttr(sc.attrValue("bottom")),
		EqualAverage:  parseXMLBoolAttr(sc.attrValue("equalAverage")),
		StopIfTrue:    parseXMLBoolAttr(sc.attrValue("stopIfTrue")),
		DataBarMinLen: 10,
		DataBarMaxLen: 90,
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "priority")); ok {
		rule.Priority = int(v)
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "rank")); ok {
		rule.Rank = int(v)
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "stdDev")); ok {
		rule.StdDev = int(v)
	}
	if s, ok := sc.attrString("aboveAverage"); ok {
		bv := parseXMLBoolAttr(s)
		rule.AboveAverage = &bv
	}
	if id, ok := parseIntBytes(attrOrEmpty(sc, "dxfId")); ok && id >= 0 && int(id) < len(dxfs) {
		cp := dxfs[id]
		rule.Style = &cp
	}
	if sc.kind != xmlStart {
		return rule
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "formula":
				if sc.kind == xmlStart {
					rule.Formulas = append(rule.Formulas, decodeXString(sc.readElementText()))
					continue
				}
			case "dataBar":
				if v, ok := parseIntBytes(attrOrEmpty(sc, "minLength")); ok {
					rule.DataBarMinLen = int(v)
					rule.hasDataBarLen = true
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "maxLength")); ok {
					rule.DataBarMaxLen = int(v)
					rule.hasDataBarLen = true
				}
				if s, ok := sc.attrString("showValue"); ok {
					bv := parseXMLBoolAttr(s)
					rule.DataBarShowValue = &bv
				}
			case "iconSet":
				rule.IconSetName = sc.attrValue("iconSet")
				if rule.IconSetName == "" {
					rule.IconSetName = "3TrafficLights1"
				}
				if s, ok := sc.attrString("showValue"); ok {
					bv := parseXMLBoolAttr(s)
					rule.IconSetShowValue = &bv
				}
				rule.IconSetReverse = parseXMLBoolAttr(sc.attrValue("reverse"))
			case "cfvo":
				vo := ConditionalFormatValue{
					Type:  sc.attrValue("type"),
					Value: sc.attrValue("val"),
				}
				if s, ok := sc.attrString("gte"); ok {
					bv := parseXMLBoolAttr(s)
					vo.GTE = &bv
				}
				rule.Values = append(rule.Values, vo)
			case "color":
				if c := xlsxScanColorAttrWithPalette(sc, theme, nil, pal); c != nil {
					rule.Colors = append(rule.Colors, *c)
				}
			case "id":
				if sc.kind == xmlStart {
					rule.x14ID = strings.TrimSpace(sc.readElementText())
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
	return rule
}

// xlsxScanX14ConditionalFormattings 扫描工作表<extLst>中的<x14:conditionalFormattings>扩展条件格式
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: []ConditionalFormatting 扩展条件格式规则集合切片
func xlsxScanX14ConditionalFormattings(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) []ConditionalFormatting {
	if sc.kind != xmlStart {
		return nil
	}
	var out []ConditionalFormatting
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("conditionalFormatting") && sc.kind == xmlStart {
				cf := xlsxScanX14CFBlock(sc, theme, pal)
				if len(cf.Rules) > 0 {
					out = append(out, cf)
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxScanX14CFBlock 扫描单个<x14:conditionalFormatting>块（含渐变数据条、负值条、坐标轴与扩展图标集）
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: ConditionalFormatting 单个扩展条件格式块
func xlsxScanX14CFBlock(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) ConditionalFormatting {
	var cf ConditionalFormatting
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if depth == 1 && loc == "sqref" && sc.kind == xmlStart {
				cf.SqRef = strings.TrimSpace(sc.readElementText())
				cf.Ranges = xlsxParseSqRef(cf.SqRef)
				continue
			}
			if depth == 1 && loc == "cfRule" {
				rule := xlsxScanX14CFRule(sc, theme, pal)
				cf.Rules = append(cf.Rules, rule)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return cf
}

// xlsxScanX14CFRule 扫描单条<x14:cfRule>扩展条件格式定义
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: ConditionalFormatRule 扩展条件格式规则
func xlsxScanX14CFRule(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) ConditionalFormatRule {
	rule := ConditionalFormatRule{
		Type:          sc.attrValue("type"),
		Operator:      sc.attrValue("operator"),
		Text:          decodeXString(sc.attrValue("text")),
		TimePeriod:    sc.attrValue("timePeriod"),
		Percent:       parseXMLBoolAttr(sc.attrValue("percent")),
		Bottom:        parseXMLBoolAttr(sc.attrValue("bottom")),
		EqualAverage:  parseXMLBoolAttr(sc.attrValue("equalAverage")),
		StopIfTrue:    parseXMLBoolAttr(sc.attrValue("stopIfTrue")),
		x14ID:         sc.attrValue("id"),
		isX14:         true,
		DataBarMinLen: 0,
		DataBarMaxLen: 100,
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "priority")); ok {
		rule.Priority = int(v)
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "rank")); ok {
		rule.Rank = int(v)
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "stdDev")); ok {
		rule.StdDev = int(v)
	}
	if s, ok := sc.attrString("aboveAverage"); ok {
		bv := parseXMLBoolAttr(s)
		rule.AboveAverage = &bv
	}
	if sc.kind != xmlStart {
		return rule
	}
	depth := 1
	inCFVO := false
	inDataBar := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "f":
				if sc.kind == xmlStart {
					fTxt := decodeXString(sc.readElementText())
					if inCFVO && len(rule.Values) > 0 {
						rule.Values[len(rule.Values)-1].Value = fTxt
					} else {
						rule.Formulas = append(rule.Formulas, fTxt)
					}
					continue
				}
			case "dxf":
				if sc.kind == xmlStart {
					d := xlsxScanDxf(sc, theme, pal)
					rule.Style = &d
					continue
				}
			case "dataBar":
				inDataBar = sc.kind == xmlStart
				if v, ok := parseIntBytes(attrOrEmpty(sc, "minLength")); ok {
					rule.DataBarMinLen = int(v)
					rule.hasDataBarLen = true
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "maxLength")); ok {
					rule.DataBarMaxLen = int(v)
					rule.hasDataBarLen = true
				}
				if s, ok := sc.attrString("gradient"); ok {
					rule.DataBarGradient = parseXMLBoolAttr(s)
				} else {
					rule.DataBarGradient = true
				}
				if s, ok := sc.attrString("showValue"); ok {
					bv := parseXMLBoolAttr(s)
					rule.DataBarShowValue = &bv
				}
				if s, ok := sc.attrString("border"); ok {
					bv := parseXMLBoolAttr(s)
					rule.DataBarBorder = &bv
				}
				if s, ok := sc.attrString("negativeBarColorSameAsPositive"); ok {
					bv := parseXMLBoolAttr(s)
					rule.DataBarNegColorSameAsPos = &bv
				}
				if s, ok := sc.attrString("negativeBarBorderColorSameAsPositive"); ok {
					bv := parseXMLBoolAttr(s)
					rule.DataBarNegBorderSameAsPos = &bv
				}
				rule.DataBarAxisPos = sc.attrValue("axisPosition")
				rule.DataBarDirection = sc.attrValue("direction")
			case "iconSet":
				rule.IconSetName = sc.attrValue("iconSet")
				if s, ok := sc.attrString("showValue"); ok {
					bv := parseXMLBoolAttr(s)
					rule.IconSetShowValue = &bv
				}
				rule.IconSetReverse = parseXMLBoolAttr(sc.attrValue("reverse"))
			case "cfIcon":
				ic := ConditionalFormatIcon{IconSet: sc.attrValue("iconSet")}
				if id, ok := parseIntBytes(attrOrEmpty(sc, "iconId")); ok {
					ic.IconID = int(id)
				}
				rule.CustomIcons = append(rule.CustomIcons, ic)
			case "cfvo":
				vo := ConditionalFormatValue{
					Type:  sc.attrValue("type"),
					Value: sc.attrValue("val"),
				}
				if s, ok := sc.attrString("gte"); ok {
					bv := parseXMLBoolAttr(s)
					vo.GTE = &bv
				}
				rule.Values = append(rule.Values, vo)
				if sc.kind == xmlStart {
					inCFVO = true
				}
			case "fillColor":
				if c := xlsxScanColorAttrWithPalette(sc, theme, nil, pal); c != nil {
					rule.Colors = append(rule.Colors, *c)
				}
			case "borderColor":
				if inDataBar {
					rule.DataBarBorderColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				}
			case "negativeFillColor":
				if inDataBar {
					rule.DataBarNegColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				}
			case "negativeBorderColor":
				if inDataBar {
					rule.DataBarNegBorderColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				}
			case "axisColor":
				if inDataBar {
					rule.DataBarAxisColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				}
			case "color":
				if c := xlsxScanColorAttrWithPalette(sc, theme, nil, pal); c != nil {
					rule.Colors = append(rule.Colors, *c)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if sc.isLocal("cfvo") {
				inCFVO = false
			} else if sc.isLocal("dataBar") {
				inDataBar = false
			}
			depth--
		}
	}
	return rule
}

// xlsxMergeX14ConditionalFormats 将x14扩展条件格式按ID合并回主规则或作为独立规则追加
// 入参: base 基础条件格式集合切片, x14 x14扩展条件格式集合切片
// 返回: []ConditionalFormatting 合并后的条件格式集合切片
func xlsxMergeX14ConditionalFormats(base []ConditionalFormatting, x14 []ConditionalFormatting) []ConditionalFormatting {
	for _, xcf := range x14 {
		var unmatched []ConditionalFormatRule
		for _, xr := range xcf.Rules {
			merged := false
			if xr.x14ID != "" {
				for bi := range base {
					for ri := range base[bi].Rules {
						br := &base[bi].Rules[ri]
						if br.x14ID != "" && strings.EqualFold(br.x14ID, xr.x14ID) {
							if xr.Type == "dataBar" && br.Type == "dataBar" {
								br.isX14 = true
								br.DataBarMinLen = xr.DataBarMinLen
								br.DataBarMaxLen = xr.DataBarMaxLen
								br.hasDataBarLen = br.hasDataBarLen || xr.hasDataBarLen
								br.DataBarGradient = xr.DataBarGradient
								if xr.DataBarShowValue != nil {
									br.DataBarShowValue = xr.DataBarShowValue
								}
								if xr.DataBarBorderColor != nil {
									br.DataBarBorderColor = xr.DataBarBorderColor
								}
								if xr.DataBarBorder != nil {
									br.DataBarBorder = xr.DataBarBorder
								}
								if xr.DataBarNegColor != nil {
									br.DataBarNegColor = xr.DataBarNegColor
								}
								if xr.DataBarNegBorderColor != nil {
									br.DataBarNegBorderColor = xr.DataBarNegBorderColor
								}
								if xr.DataBarNegColorSameAsPos != nil {
									br.DataBarNegColorSameAsPos = xr.DataBarNegColorSameAsPos
								}
								if xr.DataBarNegBorderSameAsPos != nil {
									br.DataBarNegBorderSameAsPos = xr.DataBarNegBorderSameAsPos
								}
								if xr.DataBarAxisColor != nil {
									br.DataBarAxisColor = xr.DataBarAxisColor
								}
								if xr.DataBarAxisPos != "" {
									br.DataBarAxisPos = xr.DataBarAxisPos
								}
								if xr.DataBarDirection != "" {
									br.DataBarDirection = xr.DataBarDirection
								}
								if len(xr.Values) > 0 {
									br.Values = xr.Values
								}
								if len(xr.Colors) > 0 {
									br.Colors = xr.Colors
								}
								merged = true
								break
							}
							if xr.Type == "iconSet" && br.Type == "iconSet" {
								if xr.IconSetName != "" {
									br.IconSetName = xr.IconSetName
								}
								if xr.IconSetShowValue != nil {
									br.IconSetShowValue = xr.IconSetShowValue
								}
								if xr.IconSetReverse {
									br.IconSetReverse = true
								}
								if len(xr.CustomIcons) > 0 {
									br.CustomIcons = xr.CustomIcons
								}
								if len(xr.Values) > 0 {
									br.Values = xr.Values
								}
								merged = true
								break
							}
						}
					}
					if merged {
						break
					}
				}
			}
			if !merged {
				if xr.Priority == 0 {
					xr.Priority = 1
				}
				unmatched = append(unmatched, xr)
			}
		}
		if len(unmatched) > 0 {
			xcf.Rules = unmatched
			base = append(base, xcf)
		}
	}
	return base
}

// xlsxApplyDxfToOverlay 将单条DXF差分样式的完整字体、填充、边框与数字格式叠加至表格样式覆盖层
// 入参: ov 目标样式覆盖层指针, d 差分格式样式定义
func xlsxApplyDxfToOverlay(ov *xlsxTableOverlay, d ConditionalFormatStyle) {
	if ov == nil {
		return
	}
	if d.GradientFill != nil {
		g := *d.GradientFill
		g.Stops = append([]CellGradientStop(nil), d.GradientFill.Stops...)
		ov.gradientFill = &g
		ov.hasFill = true
	}
	if d.FillPattern != "" {
		ov.fillPattern = d.FillPattern
		ov.hasFill = true
	}
	if d.FillColor != nil {
		ov.hasFill = true
		ov.fillColor = *d.FillColor
	}
	if d.FillBgColor != nil {
		c := *d.FillBgColor
		ov.fillBgColor = &c
		ov.hasFill = true
	}
	if d.FontFamily != "" {
		ov.fontFamily = d.FontFamily
	}
	if d.FontSize > 0 {
		ov.fontSize = d.FontSize
	}
	if d.FontColor != nil {
		ov.hasText = true
		ov.textColor = *d.FontColor
	}
	if d.Bold != nil {
		ov.bold = *d.Bold
		ov.hasBold = true
	}
	if d.Italic != nil {
		ov.italic = *d.Italic
		ov.hasItalic = true
	}
	if d.Underline != nil {
		ov.underline = *d.Underline
		ov.hasUnderline = true
		if d.UnderlineStyle != "" {
			ov.underlineStyle = d.UnderlineStyle
		}
	}
	if d.Strikeout != nil {
		ov.strikeout = *d.Strikeout
		ov.hasStrikeout = true
	}
	if d.NumFmt != "" {
		ov.numFmt = d.NumFmt
	}
	for side := 0; side < 4; side++ {
		if d.Borders[side] != nil {
			ov.borders[side] = d.Borders[side]
		}
	}
	if d.Diagonal != nil {
		ov.diagonal = d.Diagonal
		ov.diagonalUp = d.DiagonalUp
		ov.diagonalDown = d.DiagonalDown
	}
}

// xlsxApplyDxfToOverlayRegion 按区域边界将单条DXF差分样式叠加至表格样式覆盖层（支持外框与水平/垂直内框）
// 入参: ov 目标样式覆盖层指针, d 差分格式样式定义, onTop 是否位于区域顶边, onRight 是否位于区域右边, onBottom 是否位于区域底边, onLeft 是否位于区域左边
func xlsxApplyDxfToOverlayRegion(ov *xlsxTableOverlay, d ConditionalFormatStyle, onTop, onRight, onBottom, onLeft bool) {
	if ov == nil {
		return
	}
	if d.GradientFill != nil {
		g := *d.GradientFill
		g.Stops = append([]CellGradientStop(nil), d.GradientFill.Stops...)
		ov.gradientFill = &g
		ov.hasFill = true
	}
	if d.FillPattern != "" {
		ov.fillPattern = d.FillPattern
		ov.hasFill = true
	}
	if d.FillColor != nil {
		ov.hasFill = true
		ov.fillColor = *d.FillColor
	}
	if d.FillBgColor != nil {
		c := *d.FillBgColor
		ov.fillBgColor = &c
		ov.hasFill = true
	}
	if d.FontFamily != "" {
		ov.fontFamily = d.FontFamily
	}
	if d.FontSize > 0 {
		ov.fontSize = d.FontSize
	}
	if d.FontColor != nil {
		ov.hasText = true
		ov.textColor = *d.FontColor
	}
	if d.Bold != nil {
		ov.bold = *d.Bold
		ov.hasBold = true
	}
	if d.Italic != nil {
		ov.italic = *d.Italic
		ov.hasItalic = true
	}
	if d.Underline != nil {
		ov.underline = *d.Underline
		ov.hasUnderline = true
		if d.UnderlineStyle != "" {
			ov.underlineStyle = d.UnderlineStyle
		}
	}
	if d.Strikeout != nil {
		ov.strikeout = *d.Strikeout
		ov.hasStrikeout = true
	}
	if d.NumFmt != "" {
		ov.numFmt = d.NumFmt
	}
	if d.Borders[0] != nil && onTop {
		ov.borders[0] = d.Borders[0]
	}
	if d.Borders[1] != nil && onRight {
		ov.borders[1] = d.Borders[1]
	}
	if d.Borders[2] != nil && onBottom {
		ov.borders[2] = d.Borders[2]
	}
	if d.Borders[3] != nil && onLeft {
		ov.borders[3] = d.Borders[3]
	}
	if d.InsideH != nil {
		if !onTop {
			ov.borders[0] = d.InsideH
		}
		if !onBottom {
			ov.borders[2] = d.InsideH
		}
	}
	if d.InsideV != nil {
		if !onLeft {
			ov.borders[3] = d.InsideV
		}
		if !onRight {
			ov.borders[1] = d.InsideV
		}
	}
	if d.Diagonal != nil {
		ov.diagonal = d.Diagonal
		ov.diagonalUp = d.DiagonalUp
		ov.diagonalDown = d.DiagonalDown
	}
}

// xlsxResolveTableOverlay 计算坐标(row,col)在工作表超级表中应叠加的完整表级与列级样式
// 入参: s 目标工作表, row 零基行号, col 零基列号, theme 主题配色数据, styles 工作簿样式表
// 返回: *xlsxTableOverlay 超级表叠加样式指针
func xlsxResolveTableOverlay(s *Sheet, row, col int, theme *themeData, styles *xlsxStyles) *xlsxTableOverlay {
	if s == nil || len(s.Tables) == 0 {
		return nil
	}
	for ti := range s.Tables {
		tbl := &s.Tables[ti]
		r0, c0, r1, c1 := tbl.Ref.StartRow, tbl.Ref.StartCol, tbl.Ref.EndRow, tbl.Ref.EndCol
		if row < r0 || row > r1 || col < c0 || col > c1 {
			continue
		}
		isHeader := tbl.HeaderRowCount > 0 && row < r0+tbl.HeaderRowCount
		isTotal := tbl.TotalsRowCount > 0 && row > r1-tbl.TotalsRowCount
		isFirstCol := tbl.ShowFirstColumn && col == c0
		isLastCol := tbl.ShowLastColumn && col == c1
		dataStartR := r0 + tbl.HeaderRowCount
		dataEndR := r1 - tbl.TotalsRowCount
		visDataRowIdx := 0
		if !isHeader && !isTotal {
			for rr := dataStartR; rr < row; rr++ {
				if !s.HiddenRows[rr] && !xlsxIsRowOutlineHidden(s, rr) {
					visDataRowIdx++
				}
			}
		}
		colIdx := col - c0
		visColIdx := 0
		for cc := c0; cc < col; cc++ {
			if !s.colHiddenAt(cc) && !xlsxIsColOutlineHidden(s, cc) {
				visColIdx++
			}
		}
		var ov *xlsxTableOverlay
		ensureOv := func() *xlsxTableOverlay {
			if ov == nil {
				ov = &xlsxTableOverlay{}
			}
			return ov
		}
		if tbl.StyleName != "" {
			matchedCustom := false
			var applyDxfRegion func(elem string, onTop, onRight, onBottom, onLeft bool)
			var stripeSize func(elem string) int
			styleLow := strings.ToLower(tbl.StyleName)
			if styles != nil {
				if custom, ok := styles.tableStyles[styleLow]; ok {
					matchedCustom = true
					o := ensureOv()
					applyDxfRegion = func(elem string, onTop, onRight, onBottom, onLeft bool) {
						if id, eok := custom.elements[elem]; eok && id >= 0 && id < len(styles.dxfs) {
							xlsxApplyDxfToOverlayRegion(o, styles.dxfs[id], onTop, onRight, onBottom, onLeft)
						}
					}
					stripeSize = func(elem string) int {
						if custom.sizes != nil {
							if sz := custom.sizes[elem]; sz > 0 {
								return sz
							}
						}
						return 1
					}
				}
			}
			if !matchedCustom && s.wb != nil {
				for ci := range s.wb.CustomTableStyles {
					cts := &s.wb.CustomTableStyles[ci]
					if strings.EqualFold(cts.Name, tbl.StyleName) {
						matchedCustom = true
						o := ensureOv()
						elemMap := make(map[string]ConditionalFormatStyle, len(cts.Elements))
						for ek, ev := range cts.Elements {
							elemMap[strings.ToLower(ek)] = ev
						}
						sizeMap := make(map[string]int, len(cts.ElementSizes))
						for sk, sv := range cts.ElementSizes {
							sizeMap[strings.ToLower(sk)] = sv
						}
						applyDxfRegion = func(elem string, onTop, onRight, onBottom, onLeft bool) {
							if d, eok := elemMap[elem]; eok {
								xlsxApplyDxfToOverlayRegion(o, d, onTop, onRight, onBottom, onLeft)
							}
						}
						stripeSize = func(elem string) int {
							if sz := sizeMap[elem]; sz > 0 {
								return sz
							}
							return 1
						}
						break
					}
				}
			}
			if matchedCustom {
				applyDxfRegion("wholetable", row == r0, col == c1, row == r1, col == c0)
				if tbl.ShowColumnStripes && !isHeader && !isTotal {
					cs1 := stripeSize("firstcolumnstripe")
					cs2 := stripeSize("secondcolumnstripe")
					period := cs1 + cs2
					pos := visColIdx % period
					if pos < cs1 {
						applyDxfRegion("firstcolumnstripe", row == dataStartR, pos == cs1-1 || col == c1, row == dataEndR, pos == 0 || col == c0)
					} else {
						applyDxfRegion("secondcolumnstripe", row == dataStartR, pos == period-1 || col == c1, row == dataEndR, pos == cs1 || col == c0)
					}
				}
				if tbl.ShowRowStripes && !isHeader && !isTotal {
					rs1 := stripeSize("firstrowstripe")
					rs2 := stripeSize("secondrowstripe")
					period := rs1 + rs2
					pos := visDataRowIdx % period
					if pos < rs1 {
						applyDxfRegion("firstrowstripe", pos == 0 || row == dataStartR, col == c1, pos == rs1-1 || row == dataEndR, col == c0)
					} else {
						applyDxfRegion("secondrowstripe", pos == rs1 || row == dataStartR, col == c1, pos == period-1 || row == dataEndR, col == c0)
					}
				}
				if isFirstCol {
					applyDxfRegion("firstcolumn", row == r0, true, row == r1, true)
				}
				if isLastCol {
					applyDxfRegion("lastcolumn", row == r0, true, row == r1, true)
				}
				if isHeader {
					applyDxfRegion("headerrow", row == r0, col == c1, row == dataStartR-1, col == c0)
				}
				if isTotal {
					applyDxfRegion("totalrow", row == dataEndR+1, col == c1, row == r1, col == c0)
				}
				if isHeader && col == c0 {
					applyDxfRegion("firstheadercell", row == r0, true, row == dataStartR-1, true)
				}
				if isHeader && col == c1 {
					applyDxfRegion("lastheadercell", row == r0, true, row == dataStartR-1, true)
				}
				if isTotal && col == c0 {
					applyDxfRegion("firsttotalcell", row == dataEndR+1, true, row == r1, true)
				}
				if isTotal && col == c1 {
					applyDxfRegion("lasttotalcell", row == dataEndR+1, true, row == r1, true)
				}
			}
			if !matchedCustom {
				if bs := lookupXLSXTableStyle(tbl.StyleName, theme); bs != nil {
					o := ensureOv()
					if bs.HasWholeFill {
						o.hasFill = true
						o.fillColor = bs.WholeFill
					}
					if bs.WholeText.A > 0 {
						o.hasText = true
						o.textColor = bs.WholeText
					}
					if !isHeader && !isTotal {
						if tbl.ShowColumnStripes && visColIdx%2 == 0 && bs.HasStripeColFill {
							o.hasFill = true
							o.fillColor = bs.StripeColFill
						}
						if tbl.ShowRowStripes {
							if visDataRowIdx%2 == 0 && bs.HasStripeRowFill {
								o.hasFill = true
								o.fillColor = bs.StripeRowFill
							} else if visDataRowIdx%2 == 1 && bs.HasStripeRow2Fill {
								o.hasFill = true
								o.fillColor = bs.StripeRow2Fill
							}
						}
						if isFirstCol {
							if bs.HasFirstColFill {
								o.hasFill = true
								o.fillColor = bs.FirstColFill
							}
							if bs.FirstColText.A > 0 {
								o.hasText = true
								o.textColor = bs.FirstColText
							}
							if bs.FirstColBold {
								o.bold = true
								o.hasBold = true
							}
						}
						if isLastCol {
							if bs.HasLastColFill {
								o.hasFill = true
								o.fillColor = bs.LastColFill
							}
							if bs.LastColText.A > 0 {
								o.hasText = true
								o.textColor = bs.LastColText
							}
							if bs.LastColBold {
								o.bold = true
								o.hasBold = true
							}
						}
					}
					if isHeader {
						if bs.HasHeaderFill {
							o.hasFill = true
							o.fillColor = bs.HeaderFill
						}
						if bs.HeaderText.A > 0 {
							o.hasText = true
							o.textColor = bs.HeaderText
						}
						if bs.HeaderBold {
							o.bold = true
							o.hasBold = true
						}
					}
					if isTotal {
						if bs.HasTotalFill {
							o.hasFill = true
							o.fillColor = bs.TotalFill
						}
						if bs.TotalText.A > 0 {
							o.hasText = true
							o.textColor = bs.TotalText
						}
						if bs.TotalBold {
							o.bold = true
							o.hasBold = true
						}
					}
					mkBdr := func(c gfxgo.Color, w float64) *CellBorder {
						st := "thin"
						if w >= 1.25 {
							st = "medium"
						}
						cp := c
						return &CellBorder{Style: st, Color: &cp}
					}
					if bs.HasOuterBorder {
						b := mkBdr(bs.OuterBorder, bs.OuterWidth)
						if row == r0 {
							o.borders[0] = b
						}
						if col == c1 {
							o.borders[1] = b
						}
						if row == r1 {
							o.borders[2] = b
						}
						if col == c0 {
							o.borders[3] = b
						}
					}
					if bs.HasInnerHBorder {
						b := mkBdr(bs.InnerHBorder, bs.InnerHWidth)
						if row > r0 && o.borders[0] == nil {
							o.borders[0] = b
						}
						if row < r1 && o.borders[2] == nil {
							o.borders[2] = b
						}
					}
					if bs.HasInnerVBorder {
						b := mkBdr(bs.InnerVBorder, bs.InnerVWidth)
						if col > c0 && o.borders[3] == nil {
							o.borders[3] = b
						}
						if col < c1 && o.borders[1] == nil {
							o.borders[1] = b
						}
					}
					if isHeader && bs.HasHeaderBottomBorder {
						o.borders[2] = mkBdr(bs.HeaderBottomBorder, bs.HeaderBottomWidth)
					}
					if isTotal && bs.HasTotalTopBorder {
						o.borders[0] = mkBdr(bs.TotalTopBorder, bs.TotalTopWidth)
					}
					if isTotal && bs.TotalBottomDouble {
						cp := bs.TotalBottomBorder
						o.borders[2] = &CellBorder{Style: "double", Color: &cp}
					}
				}
			}
		}
		if styles != nil && colIdx >= 0 && colIdx < len(tbl.ColumnDefs) {
			cd := tbl.ColumnDefs[colIdx]
			if isHeader && cd.HasHeaderRowDxfID && cd.HeaderRowDxfID >= 0 && cd.HeaderRowDxfID < len(styles.dxfs) {
				xlsxApplyDxfToOverlay(ensureOv(), styles.dxfs[cd.HeaderRowDxfID])
			} else if isTotal && cd.HasTotalsRowDxfID && cd.TotalsRowDxfID >= 0 && cd.TotalsRowDxfID < len(styles.dxfs) {
				xlsxApplyDxfToOverlay(ensureOv(), styles.dxfs[cd.TotalsRowDxfID])
			} else if !isHeader && !isTotal && cd.HasDataDxfID && cd.DataDxfID >= 0 && cd.DataDxfID < len(styles.dxfs) {
				xlsxApplyDxfToOverlay(ensureOv(), styles.dxfs[cd.DataDxfID])
			}
		}
		if ov != nil {
			return ov
		}
	}
	return nil
}

// xlsxPivotAreaCells 按数据透视表PivotFormatRule区域规则与作用域收集透视表位置内的命中单元格坐标集合
// 入参: pt 目标数据透视表指针, areas 透视表条件格式区域规则切片, scope 规则作用域
// 返回: []xlsxMergeKey 命中的零基单元格坐标切片
func xlsxPivotAreaCells(pt *PivotTable, areas []PivotFormatRule, scope string) []xlsxMergeKey {
	if pt == nil {
		return nil
	}
	r0, c0, r1, c1 := pt.Location.StartRow, pt.Location.StartCol, pt.Location.EndRow, pt.Location.EndCol
	if r1 < r0 || c1 < c0 {
		return nil
	}
	firstDataRow := pt.FirstDataRow
	if firstDataRow <= 0 {
		if len(pt.ColFields) > 0 {
			firstDataRow = 2
		} else {
			firstDataRow = 1
		}
	}
	firstDataCol := pt.FirstDataCol
	if firstDataCol <= 0 {
		if len(pt.RowFields) > 0 {
			if pt.Compact || strings.EqualFold(pt.Layout, "compact") {
				firstDataCol = 1
			} else {
				firstDataCol = len(pt.RowFields)
			}
		} else if firstDataCol < 0 {
			firstDataCol = 1
		}
	}
	firstHdrRow := pt.FirstHeaderRow
	if firstHdrRow < 0 {
		firstHdrRow = 0
	}
	resolveAxisItemIdx := func(items []PivotAxisItemMeta, fields []int, idx, fPos int) (int, int, bool) {
		if idx < 0 || idx >= len(items) || fPos < 0 || fPos >= len(fields) {
			return -1, -1, false
		}
		for k := idx; k >= 0; k-- {
			it := items[k]
			if fPos >= it.Repeat && fPos < it.Repeat+len(it.ItemIDs) {
				disp := it.ItemIDs[fPos-it.Repeat]
				realIdx := disp
				fIdx := fields[fPos]
				if fIdx >= 0 && fIdx < len(pt.Fields) && len(pt.Fields[fIdx].itemSharedIdx) > 0 {
					if disp >= 0 && disp < len(pt.Fields[fIdx].itemSharedIdx) {
						realIdx = pt.Fields[fIdx].itemSharedIdx[disp]
					} else {
						realIdx = -1
					}
				}
				return realIdx, disp, true
			}
		}
		return -1, -1, false
	}
	inIntSlice := func(vals []int, target int) bool {
		for _, v := range vals {
			if v == target {
				return true
			}
		}
		return false
	}
	seen := make(map[xlsxMergeKey]bool)
	var out []xlsxMergeKey
	scopeLow := strings.ToLower(strings.TrimSpace(scope))
	for r := r0; r <= r1; r++ {
		relR := r - r0
		isHeader := relR < firstDataRow || relR < firstHdrRow
		dataRowIdx := relR - firstDataRow
		isGrandRow := false
		if dataRowIdx >= 0 && dataRowIdx < len(pt.RowItems) {
			isGrandRow = strings.EqualFold(strings.TrimSpace(pt.RowItems[dataRowIdx].Type), "grand")
		} else if len(pt.RowItems) == 0 && (pt.ColGrandTotals == nil || *pt.ColGrandTotals) && r1 > r0 && r == r1 {
			isGrandRow = true
		}
		for c := c0; c <= c1; c++ {
			relC := c - c0
			isRowLabelCol := relC < firstDataCol
			dataColIdx := relC - firstDataCol
			isGrandCol := false
			if dataColIdx >= 0 && dataColIdx < len(pt.ColItems) {
				isGrandCol = strings.EqualFold(strings.TrimSpace(pt.ColItems[dataColIdx].Type), "grand")
			} else if len(pt.ColItems) == 0 && (pt.RowGrandTotals == nil || *pt.RowGrandTotals) && c1 > c0+firstDataCol && c == c1 {
				isGrandCol = true
			}
			isDataCell := !isHeader && !isRowLabelCol
			isLabelCell := isHeader || isRowLabelCol
			matched := false
			if len(areas) == 0 {
				if scopeLow == "data" {
					matched = isDataCell && !isGrandRow && !isGrandCol
				} else {
					matched = isDataCell
				}
			} else {
				for _, fr := range areas {
					if fr.GrandRow && !isGrandRow {
						continue
					}
					if fr.GrandCol && !isGrandCol {
						continue
					}
					if !fr.GrandRow && !fr.GrandCol && scopeLow == "data" && (isGrandRow || isGrandCol) {
						continue
					}
					if fr.LabelOnly && !fr.DataOnly && !isLabelCell {
						continue
					}
					if fr.DataOnly && !fr.LabelOnly && !isDataCell {
						continue
					}
					if fr.HasField {
						fieldMatched := false
						if int64(fr.Field) == 4294967294 || fr.Field == -2 {
							if len(fr.ItemValues) == 0 {
								fieldMatched = true
							} else if dataColIdx >= 0 && dataColIdx < len(pt.ColItems) && inIntSlice(fr.ItemValues, pt.ColItems[dataColIdx].DataIndex) {
								fieldMatched = true
							} else if dataRowIdx >= 0 && dataRowIdx < len(pt.RowItems) && inIntSlice(fr.ItemValues, pt.RowItems[dataRowIdx].DataIndex) {
								fieldMatched = true
							}
						} else {
							for rfPos, rf := range pt.RowFields {
								if rf != fr.Field {
									continue
								}
								if len(fr.ItemValues) == 0 {
									if dataRowIdx >= 0 && dataRowIdx < len(pt.RowItems) {
										fieldMatched = true
									}
								} else if realIdx, dispIdx, ok := resolveAxisItemIdx(pt.RowItems, pt.RowFields, dataRowIdx, rfPos); ok {
									if (realIdx >= 0 && inIntSlice(fr.ItemValues, realIdx)) || inIntSlice(fr.ItemValues, dispIdx) {
										fieldMatched = true
									}
								}
								break
							}
							if !fieldMatched {
								for cfPos, cf := range pt.ColFields {
									if cf != fr.Field {
										continue
									}
									if len(fr.ItemValues) == 0 {
										if dataColIdx >= 0 && dataColIdx < len(pt.ColItems) {
											fieldMatched = true
										}
									} else if realIdx, dispIdx, ok := resolveAxisItemIdx(pt.ColItems, pt.ColFields, dataColIdx, cfPos); ok {
										if (realIdx >= 0 && inIntSlice(fr.ItemValues, realIdx)) || inIntSlice(fr.ItemValues, dispIdx) {
											fieldMatched = true
										}
									}
									break
								}
							}
						}
						if !fieldMatched {
							continue
						}
					}
					matched = true
					break
				}
			}
			if matched {
				k := xlsxMergeKey{row: r, col: c}
				if !seen[k] {
					seen[k] = true
					out = append(out, k)
				}
			}
		}
	}
	return out
}

// xlsxCFDuplicateKey 按Excel重复值规则将单元格规约为文本化同值比较键（数值与同值数字文本一致）
// 入参: cell 待归约单元格
// 返回: string 归一化去重键
func xlsxCFDuplicateKey(cell Cell) string {
	if cell.Type == CellNumber || cell.Type == CellDate {
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return strconv.FormatFloat(fv, 'g', 15, 64)
		}
	}
	txt := strings.ToLower(strings.TrimSpace(cell.Text))
	if txt != "" {
		if fv, err := strconv.ParseFloat(txt, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return strconv.FormatFloat(fv, 'g', 15, 64)
		}
	}
	return txt
}

// xlsxEvaluateConditionalFormats 针对工作表与透视表条件格式在可选确定性时钟下执行求值并生成叠加渲染效果表
// 入参: s 当前工作表, sheetIdx 当前工作表0基索引, allSheets 工作簿全部工作表切片, definedNames 命名定义切片, externalLinks 外部链接切片, date1904 是否启用1904日期历法, clock 确定性时钟函数
// 返回: map[xlsxMergeKey]*xlsxCFCellEffect 按单元格坐标索引的条件格式叠加效果表
func xlsxEvaluateConditionalFormats(s *Sheet, sheetIdx int, allSheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool, clock func() time.Time) map[xlsxMergeKey]*xlsxCFCellEffect {
	if s == nil {
		return nil
	}
	pivotCoordsByPrio := make(map[int][]xlsxMergeKey)
	for pi := range s.PivotTables {
		pt := &s.PivotTables[pi]
		for _, pcf := range pt.ConditionalFormats {
			if pcf.Priority <= 0 {
				continue
			}
			pcs := xlsxPivotAreaCells(pt, pcf.Areas, pcf.Scope)
			if len(pcs) > 0 {
				pivotCoordsByPrio[pcf.Priority] = append(pivotCoordsByPrio[pcf.Priority], pcs...)
			}
		}
	}
	if len(s.ConditionalFormats) == 0 {
		return nil
	}
	type ruleEntry struct {
		ranges      []CellRange
		pivotCoords []xlsxMergeKey
		baseRow     int
		baseCol     int
		rule        ConditionalFormatRule
		order       int
	}
	var entries []ruleEntry
	ord := 0
	for _, cf := range s.ConditionalFormats {
		rngs := cf.Ranges
		if len(rngs) == 0 && cf.SqRef != "" {
			rngs = xlsxParseSqRef(cf.SqRef)
		}
		for _, r := range cf.Rules {
			pCoords := pivotCoordsByPrio[r.Priority]
			if len(rngs) == 0 && len(pCoords) == 0 {
				continue
			}
			var baseR, baseC int
			if cf.Pivot && len(pCoords) > 0 {
				baseR, baseC = pCoords[0].row, pCoords[0].col
				entries = append(entries, ruleEntry{pivotCoords: pCoords, baseRow: baseR, baseCol: baseC, rule: r, order: ord})
			} else if len(rngs) > 0 {
				baseR, baseC = rngs[0].StartRow, rngs[0].StartCol
				entries = append(entries, ruleEntry{ranges: rngs, pivotCoords: pCoords, baseRow: baseR, baseCol: baseC, rule: r, order: ord})
			} else {
				baseR, baseC = pCoords[0].row, pCoords[0].col
				entries = append(entries, ruleEntry{pivotCoords: pCoords, baseRow: baseR, baseCol: baseC, rule: r, order: ord})
			}
			ord++
		}
	}
	if len(entries) == 0 {
		return nil
	}
	sort.SliceStable(entries, func(i, j int) bool {
		pi, pj := entries[i].rule.Priority, entries[j].rule.Priority
		if pi == 0 {
			pi = 1 << 20
		}
		if pj == 0 {
			pj = 1 << 20
		}
		if pi != pj {
			return pi < pj
		}
		return entries[i].order < entries[j].order
	})
	sheetsForEval := allSheets
	if len(sheetsForEval) == 0 {
		sheetsForEval = []*Sheet{s}
		sheetIdx = 0
	}
	ev := xlsxNewFormulaEvalWithLinks(sheetsForEval, definedNames, externalLinks, date1904)
	ev.readOnly = true
	ev.clock = clock
	out := make(map[xlsxMergeKey]*xlsxCFCellEffect)
	stopped := make(map[xlsxMergeKey]bool)
	getEff := func(k xlsxMergeKey) *xlsxCFCellEffect {
		ef := out[k]
		if ef == nil {
			ef = &xlsxCFCellEffect{}
			out[k] = ef
		}
		return ef
	}
	cellNum := func(c Cell) (float64, bool) {
		if c.Type == CellNumber || c.Type == CellDate {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Raw), 64); err == nil {
				return fv, true
			}
		}
		return 0, false
	}
	resolveValue := func(vo ConditionalFormatValue, nums []float64, minV, maxV float64, r, c, baseR, baseC int) float64 {
		switch strings.ToLower(vo.Type) {
		case "min":
			return minV
		case "automin":
			if minV > 0 {
				return 0
			}
			return minV
		case "max":
			return maxV
		case "automax":
			if maxV < 0 {
				return 0
			}
			return maxV
		case "num":
			if fv, err := strconv.ParseFloat(strings.TrimSpace(vo.Value), 64); err == nil {
				return fv
			}
			return 0
		case "percent":
			p, _ := strconv.ParseFloat(strings.TrimSpace(vo.Value), 64)
			return minV + (maxV-minV)*(p/100.0)
		case "percentile":
			p, _ := strconv.ParseFloat(strings.TrimSpace(vo.Value), 64)
			if len(nums) == 0 {
				return 0
			}
			idxF := clamp01(p/100.0) * float64(len(nums)-1)
			lo := int(math.Floor(idxF))
			hi := int(math.Ceil(idxF))
			if lo == hi {
				return nums[lo]
			}
			return nums[lo] + (nums[hi]-nums[lo])*(idxF-float64(lo))
		case "formula":
			if vo.Value != "" {
				fExpr := strings.TrimPrefix(strings.TrimSpace(vo.Value), "=")
				if r != baseR || c != baseC {
					fExpr = xlsxShiftFormula(fExpr, r-baseR, c-baseC)
				}
				v := ev.derefScalar(ev.evalExpr(ev.parseCached(fExpr), sheetIdx, r, c))
				if n, ec := xlsxValToNumber(v); ec == "" {
					return n
				}
			}
			return 0
		}
		return 0
	}
	nowLocal := time.Now()
	if clock != nil {
		nowLocal = clock()
	}
	todaySerial := xlsxTimeToSerial(time.Date(nowLocal.Year(), nowLocal.Month(), nowLocal.Day(), 0, 0, 0, 0, time.UTC), date1904)
	effMaxR, effMaxC := s.MaxRow, s.MaxCol
	for r, cols := range s.Rows {
		if r > effMaxR {
			effMaxR = r
		}
		for c := range cols {
			if c > effMaxC {
				effMaxC = c
			}
		}
	}
	for _, m := range s.Merges {
		if m.EndRow > effMaxR {
			effMaxR = m.EndRow
		}
		if m.EndCol > effMaxC {
			effMaxC = m.EndCol
		}
	}
	for _, ent := range entries {
		rl := ent.rule
		needFreq := rl.Type == "duplicateValues" || rl.Type == "uniqueValues"
		needNums := rl.Type == "colorScale" || rl.Type == "dataBar" || rl.Type == "iconSet" || rl.Type == "top10" || rl.Type == "aboveAverage"
		var coords []xlsxMergeKey
		var allNums []float64
		var freqMap map[string]int
		if needFreq {
			freqMap = make(map[string]int)
		}
		totalBudget := xlsxMaxCFCells
		if len(ent.pivotCoords) > 0 && len(ent.ranges) == 0 {
			for _, k := range ent.pivotCoords {
				if totalBudget <= 0 {
					break
				}
				totalBudget--
				coords = append(coords, k)
				if !needNums && !needFreq {
					continue
				}
				cell := s.Cell(k.row, k.col)
				if needNums {
					if n, ok := cellNum(cell); ok {
						allNums = append(allNums, n)
					}
				}
				if needFreq && cell.Type != CellEmpty {
					freqMap[xlsxCFDuplicateKey(cell)]++
				}
			}
		} else {
			seenCoord := make(map[xlsxMergeKey]bool)
			for _, m := range ent.ranges {
				maxR := m.EndRow
				maxC := m.EndCol
				if effMaxR >= 0 && maxR > effMaxR && maxR-m.StartRow > 1000 {
					maxR = max(m.StartRow, effMaxR)
				}
				if effMaxC >= 0 && maxC > effMaxC && maxC-m.StartCol > 256 {
					maxC = max(m.StartCol, effMaxC)
				}
				spanR := int64(maxR - m.StartRow + 1)
				spanC := int64(maxC - m.StartCol + 1)
				if spanR <= 0 || spanC <= 0 {
					continue
				}
				if spanR*spanC > int64(totalBudget) {
					rowKeys := make([]int, 0, len(s.Rows))
					for r := range s.Rows {
						if r >= m.StartRow && r <= maxR {
							rowKeys = append(rowKeys, r)
						}
					}
					sort.Ints(rowKeys)
					for _, r := range rowKeys {
						cols := s.Rows[r]
						colKeys := make([]int, 0, len(cols))
						for c := range cols {
							if c >= m.StartCol && c <= maxC {
								colKeys = append(colKeys, c)
							}
						}
						sort.Ints(colKeys)
						for _, c := range colKeys {
							if totalBudget <= 0 {
								break
							}
							k := xlsxMergeKey{row: r, col: c}
							if seenCoord[k] {
								continue
							}
							seenCoord[k] = true
							totalBudget--
							coords = append(coords, k)
							if !needNums && !needFreq {
								continue
							}
							cell := cols[c]
							if needNums {
								if n, ok := cellNum(cell); ok {
									allNums = append(allNums, n)
								}
							}
							if needFreq && cell.Type != CellEmpty {
								freqMap[xlsxCFDuplicateKey(cell)]++
							}
						}
						if totalBudget <= 0 {
							break
						}
					}
					continue
				}
				for r := m.StartRow; r <= maxR && totalBudget > 0; r++ {
					for c := m.StartCol; c <= maxC && totalBudget > 0; c++ {
						k := xlsxMergeKey{row: r, col: c}
						if seenCoord[k] {
							continue
						}
						seenCoord[k] = true
						totalBudget--
						coords = append(coords, k)
						if !needNums && !needFreq {
							continue
						}
						cell := s.Cell(r, c)
						if needNums {
							if n, ok := cellNum(cell); ok {
								allNums = append(allNums, n)
							}
						}
						if needFreq && cell.Type != CellEmpty {
							freqMap[xlsxCFDuplicateKey(cell)]++
						}
					}
				}
			}
			for _, k := range ent.pivotCoords {
				if totalBudget <= 0 {
					break
				}
				if seenCoord[k] {
					continue
				}
				seenCoord[k] = true
				totalBudget--
				coords = append(coords, k)
				if !needNums && !needFreq {
					continue
				}
				cell := s.Cell(k.row, k.col)
				if needNums {
					if n, ok := cellNum(cell); ok {
						allNums = append(allNums, n)
					}
				}
				if needFreq && cell.Type != CellEmpty {
					freqMap[xlsxCFDuplicateKey(cell)]++
				}
			}
		}
		minV, maxV, meanV, stdDevV := 0.0, 0.0, 0.0, 0.0
		if needNums && len(allNums) > 0 {
			sort.Float64s(allNums)
			minV = allNums[0]
			maxV = allNums[len(allNums)-1]
			if rl.Type == "aboveAverage" {
				sum := 0.0
				for _, n := range allNums {
					sum += n
				}
				meanV = sum / float64(len(allNums))
				if rl.StdDev > 0 && len(allNums) > 0 {
					ss := 0.0
					for _, n := range allNums {
						d := n - meanV
						ss += d * d
					}
					stdDevV = math.Sqrt(ss / float64(len(allNums)))
				}
			}
		}
		sortedNums := allNums
		for _, k := range coords {
			if stopped[k] {
				continue
			}
			cell := s.Cell(k.row, k.col)
			switch rl.Type {
			case "colorScale":
				v, ok := cellNum(cell)
				if !ok || len(rl.Colors) < 2 || len(sortedNums) == 0 {
					continue
				}
				var t0, t1, t2 float64
				if len(rl.Values) >= 2 {
					t0 = resolveValue(rl.Values[0], sortedNums, minV, maxV, k.row, k.col, ent.baseRow, ent.baseCol)
					t1 = resolveValue(rl.Values[1], sortedNums, minV, maxV, k.row, k.col, ent.baseRow, ent.baseCol)
				} else {
					t0, t1 = minV, maxV
				}
				var col gfxgo.Color
				if len(rl.Colors) >= 3 {
					if len(rl.Values) >= 3 {
						t2 = resolveValue(rl.Values[2], sortedNums, minV, maxV, k.row, k.col, ent.baseRow, ent.baseCol)
					} else {
						t2 = maxV
					}
					if v <= t1 {
						frac := 0.0
						if t1 > t0 {
							frac = clamp01((v - t0) / (t1 - t0))
						}
						col = lerpColor(rl.Colors[0], rl.Colors[1], frac)
					} else {
						frac := 1.0
						if t2 > t1 {
							frac = clamp01((v - t1) / (t2 - t1))
						}
						col = lerpColor(rl.Colors[1], rl.Colors[2], frac)
					}
				} else {
					frac := 0.0
					if t1 > t0 {
						frac = clamp01((v - t0) / (t1 - t0))
					}
					col = lerpColor(rl.Colors[0], rl.Colors[1], frac)
				}
				ef := getEff(k)
				hasDXFFill := ef.style != nil && (ef.style.FillColor != nil || ef.style.GradientFill != nil || ef.style.FillPattern != "")
				if ef.colorScaleBg == nil && !hasDXFFill {
					ef.colorScaleBg = &col
				}
				if rl.StopIfTrue {
					stopped[k] = true
				}
			case "dataBar":
				v, ok := cellNum(cell)
				if !ok || len(sortedNums) == 0 {
					continue
				}
				lo, hi := minV, maxV
				if len(rl.Values) >= 2 {
					lo = resolveValue(rl.Values[0], sortedNums, minV, maxV, k.row, k.col, ent.baseRow, ent.baseCol)
					hi = resolveValue(rl.Values[1], sortedNums, minV, maxV, k.row, k.col, ent.baseRow, ent.baseCol)
				}
				fillClr := rgb8Color(0x63, 0x8E, 0xC6)
				if len(rl.Colors) > 0 {
					fillClr = rl.Colors[0]
				}
				negClr := rgb8Color(0xFF, 0x55, 0x5A)
				if rl.DataBarNegColorSameAsPos != nil && *rl.DataBarNegColorSameAsPos {
					negClr = fillClr
				} else if rl.DataBarNegColor != nil {
					negClr = *rl.DataBarNegColor
				}
				minLenPct := float64(rl.DataBarMinLen)
				maxLenPct := float64(rl.DataBarMaxLen)
				if !rl.hasDataBarLen && rl.DataBarMinLen == 0 && rl.DataBarMaxLen == 0 {
					isX14Bar := rl.isX14 || rl.DataBarGradient || rl.DataBarBorder != nil || rl.DataBarBorderColor != nil || rl.DataBarNegColor != nil || rl.DataBarNegBorderColor != nil || rl.DataBarNegColorSameAsPos != nil || rl.DataBarNegBorderSameAsPos != nil || rl.DataBarAxisColor != nil || rl.DataBarAxisPos != "" || rl.DataBarDirection != ""
					if !isX14Bar {
						for _, vo := range rl.Values {
							vt := strings.ToLower(strings.TrimSpace(vo.Type))
							if vt == "automin" || vt == "automax" {
								isX14Bar = true
								break
							}
						}
					}
					if isX14Bar || (lo < 0 && hi > 0) {
						minLenPct = 0
						maxLenPct = 100
					} else {
						minLenPct = 10
						maxLenPct = 90
					}
				} else if maxLenPct <= 0 {
					if rl.isX14 {
						maxLenPct = 100
					} else {
						maxLenPct = 90
					}
				}
				if minLenPct < 0 {
					minLenPct = 0
				}
				if maxLenPct > 100 {
					maxLenPct = 100
				}
				if minLenPct > maxLenPct {
					minLenPct = maxLenPct
				}
				scaleRatio := func(raw float64) float64 {
					raw = clamp01(raw)
					if raw == 0 && minLenPct == 0 {
						return 0
					}
					return (minLenPct + raw*(maxLenPct-minLenPct)) / 100.0
				}
				axisPos := strings.ToLower(strings.TrimSpace(rl.DataBarAxisPos))
				hideAxis := axisPos == "none"
				var zeroRatio, ratio float64
				isNeg := false
				if axisPos == "midpoint" {
					zeroRatio = 0.5
					if v < 0 {
						isNeg = true
						denom := math.Abs(lo)
						if denom <= 0 {
							denom = math.Max(math.Abs(hi), math.Abs(v))
						}
						if denom > 0 {
							ratio = scaleRatio(-v / denom)
						}
						fillClr = negClr
					} else {
						denom := math.Max(hi, 0)
						if denom <= 0 {
							denom = math.Max(math.Abs(lo), v)
						}
						if denom > 0 {
							ratio = scaleRatio(v / denom)
						}
					}
				} else if hideAxis {
					zeroRatio = 0.0
					if hi > lo {
						ratio = scaleRatio((v - lo) / (hi - lo))
					} else if v != 0 {
						ratio = scaleRatio(1.0)
					}
					if v < 0 {
						isNeg = true
						fillClr = negClr
					}
				} else if lo < 0 && hi > 0 {
					span := hi - lo
					zeroRatio = -lo / span
					if v < 0 {
						isNeg = true
						ratio = scaleRatio(-v / (-lo))
						fillClr = negClr
					} else if v > 0 {
						ratio = scaleRatio(v / hi)
					} else {
						ratio = 0
					}
				} else if hi <= 0 && lo < 0 {
					zeroRatio = 1.0
					isNeg = true
					if v == 0 {
						ratio = 0
					} else {
						ratio = scaleRatio(v / lo)
					}
					fillClr = negClr
				} else {
					zeroRatio = 0.0
					if hi > lo {
						ratio = scaleRatio((v - lo) / (hi - lo))
					} else if v > 0 {
						ratio = scaleRatio(1.0)
					}
				}
				barRTL := strings.EqualFold(rl.DataBarDirection, "rightToLeft")
				if (rl.DataBarDirection == "" || strings.EqualFold(rl.DataBarDirection, "context")) && s.View.RTL {
					barRTL = true
				}
				effBorderClr := rl.DataBarBorderColor
				if rl.DataBarBorder != nil && !*rl.DataBarBorder {
					effBorderClr = nil
				} else if isNeg {
					if rl.DataBarNegBorderSameAsPos != nil && *rl.DataBarNegBorderSameAsPos {
						effBorderClr = rl.DataBarBorderColor
					} else if rl.DataBarNegBorderColor != nil {
						effBorderClr = rl.DataBarNegBorderColor
					}
				}
				ef := getEff(k)
				if ef.dataBar == nil {
					ef.dataBar = &xlsxCFDataBarEval{
						ratio:       ratio,
						zeroRatio:   zeroRatio,
						negative:    isNeg,
						hideAxis:    hideAxis,
						fillColor:   fillClr,
						borderColor: effBorderClr,
						axisColor:   rl.DataBarAxisColor,
						gradient:    rl.DataBarGradient,
						rtl:         barRTL,
					}
					if rl.DataBarShowValue != nil && !*rl.DataBarShowValue {
						ef.hideValue = true
					}
				}
				if rl.StopIfTrue {
					stopped[k] = true
				}
			case "iconSet":
				v, ok := cellNum(cell)
				if !ok || len(sortedNums) == 0 {
					continue
				}
				cnt := 3
				if strings.HasPrefix(rl.IconSetName, "4") {
					cnt = 4
				} else if strings.HasPrefix(rl.IconSetName, "5") {
					cnt = 5
				}
				iconVals := rl.Values
				if len(iconVals) == 0 {
					switch cnt {
					case 4:
						iconVals = []ConditionalFormatValue{
							{Type: "percent", Value: "0"},
							{Type: "percent", Value: "25"},
							{Type: "percent", Value: "50"},
							{Type: "percent", Value: "75"},
						}
					case 5:
						iconVals = []ConditionalFormatValue{
							{Type: "percent", Value: "0"},
							{Type: "percent", Value: "20"},
							{Type: "percent", Value: "40"},
							{Type: "percent", Value: "60"},
							{Type: "percent", Value: "80"},
						}
					default:
						iconVals = []ConditionalFormatValue{
							{Type: "percent", Value: "0"},
							{Type: "percent", Value: "33"},
							{Type: "percent", Value: "67"},
						}
					}
				}
				rawIdx := 0
				for ti := 1; ti < len(iconVals) && ti < cnt; ti++ {
					th := resolveValue(iconVals[ti], sortedNums, minV, maxV, k.row, k.col, ent.baseRow, ent.baseCol)
					gte := true
					if iconVals[ti].GTE != nil {
						gte = *iconVals[ti].GTE
					}
					if (gte && v >= th-1e-12) || (!gte && v > th+1e-12) {
						rawIdx = ti
					}
				}
				setName := rl.IconSetName
				slotIdx := rawIdx
				if rl.IconSetReverse {
					slotIdx = cnt - 1 - rawIdx
				}
				iconIdx := slotIdx
				if len(rl.CustomIcons) > 0 {
					if slotIdx >= 0 && slotIdx < len(rl.CustomIcons) {
						ci := rl.CustomIcons[slotIdx]
						if strings.EqualFold(ci.IconSet, "NoIcons") {
							setName = "NoIcons"
						} else if ci.IconSet != "" {
							setName = ci.IconSet
							iconIdx = ci.IconID
							if strings.HasPrefix(setName, "4") {
								cnt = 4
							} else if strings.HasPrefix(setName, "5") {
								cnt = 5
							} else if strings.HasPrefix(setName, "3") {
								cnt = 3
							}
						}
					}
				}
				ef := getEff(k)
				if ef.iconSet == nil {
					ef.iconSet = &xlsxCFIconEval{setName: setName, index: iconIdx, count: cnt}
					if rl.IconSetShowValue != nil && !*rl.IconSetShowValue {
						ef.hideValue = true
					}
				}
				if rl.StopIfTrue {
					stopped[k] = true
				}
			default:
				matched := xlsxEvalCFPredicate(rl, cell, k.row, k.col, ent.baseRow, ent.baseCol, sheetIdx, ev, sortedNums, meanV, stdDevV, freqMap, todaySerial, date1904)
				if matched {
					if rl.Style != nil {
						ef := getEff(k)
						ef.style = xlsxMergeCFStyles(ef.style, rl.Style)
					}
					if rl.StopIfTrue {
						stopped[k] = true
					}
				}
			}
		}
	}
	return out
}

// xlsxEvalCFPredicate 判断单个单元格是否命中条件格式谓词规则
// 入参: rl 条件格式规则, cell 当前单元格, row 当前0基行号, col 当前0基列号, baseRow 规则基准0基行号, baseCol 规则基准0基列号, sheetIdx 当前工作表0基索引, ev 公式求值器, sortedNums 区域升序数值切片, meanV 区域均值, stdDevV 区域标准差, freqMap 区域文本频次映射, todaySerial 当日日期序列号, date1904 是否启用1904日期历法
// 返回: bool 单元格是否命中该规则
func xlsxEvalCFPredicate(rl ConditionalFormatRule, cell Cell, row, col, baseRow, baseCol, sheetIdx int, ev *xlsxFormulaEval, sortedNums []float64, meanV, stdDevV float64, freqMap map[string]int, todaySerial float64, date1904 bool) bool {
	cellNum := func() (float64, bool) {
		if cell.Type == CellNumber || cell.Type == CellDate {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
				return fv, true
			}
		}
		return 0, false
	}
	evalArgVal := func(f string) xlsxFormulaValue {
		if ev == nil {
			s := strings.TrimSpace(f)
			if fv, err := strconv.ParseFloat(s, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				return xlsxFormulaValue{kind: xlsxValNum, num: fv}
			}
			return xlsxFormulaValue{kind: xlsxValStr, str: strings.Trim(s, `"`)}
		}
		shifted := xlsxShiftFormula(f, row-baseRow, col-baseCol)
		return ev.derefScalar(ev.evalExpr(ev.parseCached(shifted), sheetIdx, row, col))
	}
	switch rl.Type {
	case "cellIs":
		if len(rl.Formulas) == 0 {
			return false
		}
		if cell.Type == CellEmpty && rl.Operator != "equal" {
			return false
		}
		var cv xlsxFormulaValue
		if ev != nil {
			cv = ev.cellToValue(cell)
		} else if cell.Type == CellEmpty {
			cv = xlsxFormulaValue{kind: xlsxValEmpty}
		} else if fv, ok := cellNum(); ok {
			cv = xlsxFormulaValue{kind: xlsxValNum, num: fv}
		} else {
			cv = xlsxFormulaValue{kind: xlsxValStr, str: cell.Text}
		}
		v1 := evalArgVal(rl.Formulas[0])
		if cv.kind == xlsxValErr || v1.kind == xlsxValErr {
			return false
		}
		if cell.Type == CellEmpty || cv.kind == xlsxValEmpty {
			if rl.Operator == "equal" && (v1.kind == xlsxValEmpty || (v1.kind == xlsxValStr && v1.str == "")) {
				return true
			}
			return false
		}
		cmp1, ec1 := xlsxCompareScalar(cv, v1)
		if ec1 != "" {
			return false
		}
		switch rl.Operator {
		case "equal":
			return cmp1 == 0
		case "notEqual":
			return cmp1 != 0
		case "greaterThan":
			return cmp1 > 0
		case "greaterThanOrEqual":
			return cmp1 >= 0
		case "lessThan":
			return cmp1 < 0
		case "lessThanOrEqual":
			return cmp1 <= 0
		case "between", "notBetween":
			if len(rl.Formulas) < 2 {
				return false
			}
			v2 := evalArgVal(rl.Formulas[1])
			if v2.kind == xlsxValErr {
				return false
			}
			cmp2, ec2 := xlsxCompareScalar(cv, v2)
			if ec2 != "" {
				return false
			}
			inRange := (cmp1 >= 0 && cmp2 <= 0) || (cmp1 <= 0 && cmp2 >= 0)
			if rl.Operator == "notBetween" {
				return !inRange
			}
			return inRange
		}
	case "expression":
		if len(rl.Formulas) == 0 {
			return false
		}
		v := evalArgVal(rl.Formulas[0])
		b, ec := xlsxValToBool(v)
		return ec == "" && b
	case "top10":
		v, ok := cellNum()
		if !ok || len(sortedNums) == 0 {
			return false
		}
		k := rl.Rank
		if k <= 0 {
			k = 10
		}
		if rl.Percent {
			k = max(1, int(math.Floor(float64(len(sortedNums))*float64(k)/100.0)))
		}
		if k > len(sortedNums) {
			k = len(sortedNums)
		}
		if rl.Bottom {
			return v <= sortedNums[k-1]+1e-12
		}
		return v >= sortedNums[len(sortedNums)-k]-1e-12
	case "aboveAverage":
		v, ok := cellNum()
		if !ok || len(sortedNums) == 0 {
			return false
		}
		above := rl.AboveAverage == nil || *rl.AboveAverage
		th := meanV
		if rl.StdDev > 0 {
			if above {
				th = meanV + float64(rl.StdDev)*stdDevV
			} else {
				th = meanV - float64(rl.StdDev)*stdDevV
			}
		}
		if above {
			if rl.EqualAverage {
				return v >= th-1e-12
			}
			return v > th+1e-12
		}
		if rl.EqualAverage {
			return v <= th+1e-12
		}
		return v < th-1e-12
	case "containsText":
		if rl.Text != "" {
			return strings.Contains(strings.ToLower(cell.Text), strings.ToLower(rl.Text))
		}
		if len(rl.Formulas) > 0 {
			v := evalArgVal(rl.Formulas[0])
			b, ec := xlsxValToBool(v)
			return ec == "" && b
		}
		return false
	case "notContainsText":
		if rl.Text != "" {
			return !strings.Contains(strings.ToLower(cell.Text), strings.ToLower(rl.Text))
		}
		if len(rl.Formulas) > 0 {
			v := evalArgVal(rl.Formulas[0])
			b, ec := xlsxValToBool(v)
			return ec == "" && b
		}
		return false
	case "beginsWith":
		if rl.Text != "" {
			return strings.HasPrefix(strings.ToLower(cell.Text), strings.ToLower(rl.Text))
		}
		if len(rl.Formulas) > 0 {
			v := evalArgVal(rl.Formulas[0])
			b, ec := xlsxValToBool(v)
			return ec == "" && b
		}
		return false
	case "endsWith":
		if rl.Text != "" {
			return strings.HasSuffix(strings.ToLower(cell.Text), strings.ToLower(rl.Text))
		}
		if len(rl.Formulas) > 0 {
			v := evalArgVal(rl.Formulas[0])
			b, ec := xlsxValToBool(v)
			return ec == "" && b
		}
		return false
	case "containsBlanks":
		return cell.Type == CellEmpty || strings.TrimSpace(cell.Text) == ""
	case "notContainsBlanks":
		return cell.Type != CellEmpty && strings.TrimSpace(cell.Text) != ""
	case "containsErrors":
		return cell.Type == CellError
	case "notContainsErrors":
		return cell.Type != CellError
	case "duplicateValues", "uniqueValues":
		if cell.Type == CellEmpty {
			return false
		}
		cnt := freqMap[xlsxCFDuplicateKey(cell)]
		if rl.Type == "duplicateValues" {
			return cnt > 1
		}
		return cnt == 1
	case "timePeriod":
		v, ok := cellNum()
		if !ok {
			return false
		}
		dayV := math.Floor(v)
		tCell := xlsxSerialToTime(dayV, date1904)
		tNow := xlsxSerialToTime(todaySerial, date1904)
		switch rl.TimePeriod {
		case "today":
			return dayV == todaySerial
		case "yesterday":
			return dayV == todaySerial-1
		case "tomorrow":
			return dayV == todaySerial+1
		case "last7Days":
			return dayV >= todaySerial-6 && dayV <= todaySerial
		case "thisWeek":
			ws := todaySerial - float64(tNow.Weekday())
			return dayV >= ws && dayV < ws+7
		case "lastWeek":
			ws := todaySerial - float64(tNow.Weekday()) - 7
			return dayV >= ws && dayV < ws+7
		case "nextWeek":
			ws := todaySerial - float64(tNow.Weekday()) + 7
			return dayV >= ws && dayV < ws+7
		case "thisMonth":
			return tCell.Year() == tNow.Year() && tCell.Month() == tNow.Month()
		case "lastMonth":
			prev := time.Date(tNow.Year(), tNow.Month(), 1, 0, 0, 0, 0, time.UTC).AddDate(0, -1, 0)
			return tCell.Year() == prev.Year() && tCell.Month() == prev.Month()
		case "nextMonth":
			next := time.Date(tNow.Year(), tNow.Month(), 1, 0, 0, 0, 0, time.UTC).AddDate(0, 1, 0)
			return tCell.Year() == next.Year() && tCell.Month() == next.Month()
		}
	}
	return false
}

// xlsxMergeCFStyles 按优先级自高向低合并两条条件格式差分样式（先命中者优先）
// 入参: base 高优先级基础差分样式, next 次优先级差分样式
// 返回: *ConditionalFormatStyle 合并后的差分样式指针
func xlsxMergeCFStyles(base, next *ConditionalFormatStyle) *ConditionalFormatStyle {
	if base == nil {
		cp := *next
		return &cp
	}
	cp := *base
	if cp.FontFamily == "" {
		cp.FontFamily = next.FontFamily
	}
	if cp.FontSize == 0 {
		cp.FontSize = next.FontSize
	}
	if cp.Bold == nil {
		cp.Bold = next.Bold
	}
	if cp.Italic == nil {
		cp.Italic = next.Italic
	}
	if cp.Underline == nil {
		cp.Underline = next.Underline
		if cp.UnderlineStyle == "" {
			cp.UnderlineStyle = next.UnderlineStyle
		}
	}
	if cp.Strikeout == nil {
		cp.Strikeout = next.Strikeout
	}
	if cp.FontColor == nil {
		cp.FontColor = next.FontColor
	}
	if cp.FillColor == nil && cp.GradientFill == nil && cp.FillPattern == "" {
		cp.FillColor = next.FillColor
		cp.FillBgColor = next.FillBgColor
		cp.FillPattern = next.FillPattern
		cp.GradientFill = next.GradientFill
	}
	for i := 0; i < 4; i++ {
		if cp.Borders[i] == nil {
			cp.Borders[i] = next.Borders[i]
		}
	}
	if cp.InsideH == nil {
		cp.InsideH = next.InsideH
	}
	if cp.InsideV == nil {
		cp.InsideV = next.InsideV
	}
	if cp.Diagonal == nil && next.Diagonal != nil {
		cp.Diagonal = next.Diagonal
		cp.DiagonalUp = next.DiagonalUp
		cp.DiagonalDown = next.DiagonalDown
	}
	if cp.NumFmt == "" {
		cp.NumFmt = next.NumFmt
	}
	return &cp
}

// xlsxMatchExcelWildcard 按Excel通配符规则（*匹配任意字符、?匹配单字符、~转义、大小写不敏感）匹配文本
// 入参: pattern 通配符模式串, text 待匹配目标文本
// 返回: bool 是否完全匹配
func xlsxMatchExcelWildcard(pattern, text string) bool {
	pr := []rune(strings.ToLower(pattern))
	tr := []rune(strings.ToLower(text))
	type tok struct {
		kind byte
		ch   rune
	}
	toks := make([]tok, 0, len(pr))
	for i := 0; i < len(pr); i++ {
		switch pr[i] {
		case '~':
			if i+1 < len(pr) {
				i++
				toks = append(toks, tok{kind: 'c', ch: pr[i]})
			} else {
				toks = append(toks, tok{kind: 'c', ch: '~'})
			}
		case '*':
			if len(toks) == 0 || toks[len(toks)-1].kind != '*' {
				toks = append(toks, tok{kind: '*'})
			}
		case '?':
			toks = append(toks, tok{kind: '?'})
		default:
			toks = append(toks, tok{kind: 'c', ch: pr[i]})
		}
	}
	ti, pi := 0, 0
	starP, starT := -1, 0
	for ti < len(tr) {
		if pi < len(toks) && (toks[pi].kind == '?' || (toks[pi].kind == 'c' && toks[pi].ch == tr[ti])) {
			ti++
			pi++
		} else if pi < len(toks) && toks[pi].kind == '*' {
			starP = pi
			starT = ti
			pi++
		} else if starP != -1 {
			pi = starP + 1
			starT++
			ti = starT
		} else {
			return false
		}
	}
	for pi < len(toks) && toks[pi].kind == '*' {
		pi++
	}
	return pi == len(toks)
}

// xlsxEvaluateAutoFilterRows 对工作表及全部超级表的自动筛选条件实时求值并返回应隐藏的数据行集合
// 入参: s 目标工作表, styles 工作簿样式表, cfEffects 条件格式求值结果映射, clock 确定性时钟函数
// 返回: map[int]bool 应因筛选条件隐藏的零基行号集合
func xlsxEvaluateAutoFilterRows(s *Sheet, styles *xlsxStyles, cfEffects map[xlsxMergeKey]*xlsxCFCellEffect, clock func() time.Time) map[int]bool {
	if s == nil {
		return nil
	}
	type afJob struct {
		af       *SheetAutoFilter
		rng      CellRange
		dataMinR int
		dataMaxR int
	}
	var jobs []afJob
	addJob := func(af *SheetAutoFilter, fallbackRng CellRange, hdrRows, totRows int) {
		if af == nil || len(af.FilterColumns) == 0 {
			return
		}
		rng := fallbackRng
		if strings.TrimSpace(af.Ref) != "" {
			if parsed, ok := xlsxParseRangeRef(af.Ref); ok {
				rng = parsed
			}
		}
		if rng.EndRow <= rng.StartRow || rng.EndCol < rng.StartCol {
			return
		}
		if hdrRows <= 0 {
			hdrRows = 1
		}
		dMin := rng.StartRow + hdrRows
		dMax := rng.EndRow - totRows
		if dMax < dMin {
			return
		}
		jobs = append(jobs, afJob{af: af, rng: rng, dataMinR: dMin, dataMaxR: dMax})
	}
	if s.AutoFilter != nil {
		addJob(s.AutoFilter, CellRange{}, 1, 0)
	}
	for ti := range s.Tables {
		tbl := &s.Tables[ti]
		if tbl.AutoFilter != nil {
			hdr := tbl.HeaderRowCount
			if hdr <= 0 {
				hdr = 1
			}
			addJob(tbl.AutoFilter, tbl.Ref, hdr, tbl.TotalsRowCount)
		}
	}
	if len(jobs) == 0 {
		return nil
	}
	nowT := time.Now()
	if clock != nil {
		nowT = clock()
	}
	todayUTC := time.Date(nowT.Year(), nowT.Month(), nowT.Day(), 0, 0, 0, 0, time.UTC)
	todaySerial := xlsxTimeToSerial(todayUTC, s.date1904)
	cellNum := func(c Cell) (float64, bool) {
		if c.Type == CellNumber || c.Type == CellDate {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				return fv, true
			}
		}
		return 0, false
	}
	cellTime := func(c Cell) (time.Time, bool) {
		if v, ok := cellNum(c); ok && v >= 0 {
			return xlsxSerialToTime(v, s.date1904), true
		}
		txt := strings.TrimSpace(c.Text)
		if txt == "" {
			return time.Time{}, false
		}
		for _, layout := range []string{"2006-01-02T15:04:05", "2006-01-02 15:04:05", "2006-01-02", "2006/1/2", "1/2/2006"} {
			if t, err := time.Parse(layout, txt); err == nil {
				return t, true
			}
		}
		return time.Time{}, false
	}
	colorEq := func(a, b gfxgo.Color) bool {
		return a.R == b.R && a.G == b.G && a.B == b.B && a.A == b.A
	}
	matchCustom := func(c Cell, cr SheetFilterCustomCriterion) bool {
		op := strings.ToLower(strings.TrimSpace(cr.Operator))
		if op == "" {
			op = "equal"
		}
		wantStr := cr.Val
		cNum, cIsNum := cellNum(c)
		wNum, wErr := strconv.ParseFloat(strings.TrimSpace(wantStr), 64)
		wIsNum := wErr == nil && !math.IsNaN(wNum) && !math.IsInf(wNum, 0)
		if cIsNum && wIsNum {
			switch op {
			case "equal":
				return math.Abs(cNum-wNum) <= 1e-12
			case "notequal":
				return math.Abs(cNum-wNum) > 1e-12
			case "greaterthan":
				return cNum > wNum+1e-12
			case "greaterthanorequal":
				return cNum >= wNum-1e-12
			case "lessthan":
				return cNum < wNum-1e-12
			case "lessthanorequal":
				return cNum <= wNum+1e-12
			}
		}
		cTxt := c.Text
		if c.Type == CellEmpty {
			cTxt = ""
		}
		if op == "equal" {
			return xlsxMatchExcelWildcard(wantStr, cTxt)
		}
		if op == "notequal" {
			return !xlsxMatchExcelWildcard(wantStr, cTxt)
		}
		if c.Type == CellEmpty {
			return false
		}
		if cIsNum != wIsNum {
			return false
		}
		cmp := strings.Compare(strings.ToLower(cTxt), strings.ToLower(wantStr))
		switch op {
		case "greaterthan":
			return cmp > 0
		case "greaterthanorequal":
			return cmp >= 0
		case "lessthan":
			return cmp < 0
		case "lessthanorequal":
			return cmp <= 0
		}
		return false
	}
	matchDateGroup := func(c Cell, dg SheetFilterDateGroup) bool {
		t, ok := cellTime(c)
		if !ok {
			return false
		}
		grp := strings.ToLower(strings.TrimSpace(dg.DateTimeGrouping))
		if dg.Year > 0 && t.Year() != dg.Year {
			return false
		}
		if grp == "year" {
			return true
		}
		if dg.Month > 0 && int(t.Month()) != dg.Month {
			return false
		}
		if grp == "month" {
			return true
		}
		if dg.Day > 0 && t.Day() != dg.Day {
			return false
		}
		if grp == "day" {
			return true
		}
		if t.Hour() != dg.Hour {
			return false
		}
		if grp == "hour" {
			return true
		}
		if t.Minute() != dg.Minute {
			return false
		}
		if grp == "minute" {
			return true
		}
		return t.Second() == dg.Second
	}
	hidden := make(map[int]bool)
	for _, job := range jobs {
		for _, fc := range job.af.FilterColumns {
			col := job.rng.StartCol + fc.ColID
			if col < job.rng.StartCol || col > job.rng.EndCol {
				continue
			}
			hasValFilter := len(fc.Values) > 0 || fc.Blank || len(fc.DateGroups) > 0
			hasCustom := len(fc.CustomFilters) > 0
			hasTop10 := fc.Top10 != nil
			hasDyn := fc.DynamicFilter != nil && strings.TrimSpace(fc.DynamicFilter.Type) != ""
			hasColor := fc.ColorFilter != nil
			hasIcon := fc.IconFilter != nil
			if !hasValFilter && !hasCustom && !hasTop10 && !hasDyn && !hasColor && !hasIcon {
				continue
			}
			var colNums []float64
			if hasTop10 || (hasDyn && (strings.EqualFold(fc.DynamicFilter.Type, "aboveAverage") || strings.EqualFold(fc.DynamicFilter.Type, "belowAverage"))) {
				for r := job.dataMinR; r <= job.dataMaxR; r++ {
					if v, ok := cellNum(s.Cell(r, col)); ok {
						colNums = append(colNums, v)
					}
				}
				sort.Float64s(colNums)
			}
			avgVal := 0.0
			if len(colNums) > 0 {
				sum := 0.0
				for _, v := range colNums {
					sum += v
				}
				avgVal = sum / float64(len(colNums))
			}
			if hasDyn && fc.DynamicFilter.HasVal && (strings.EqualFold(fc.DynamicFilter.Type, "aboveAverage") || strings.EqualFold(fc.DynamicFilter.Type, "belowAverage")) {
				avgVal = fc.DynamicFilter.Val
			}
			topThreshold := 0.0
			if hasTop10 && len(colNums) > 0 {
				if fc.Top10.FilterVal != 0 {
					topThreshold = fc.Top10.FilterVal
				} else {
					k := int(math.Floor(fc.Top10.Val))
					if fc.Top10.Percent {
						k = max(1, int(math.Floor(float64(len(colNums))*fc.Top10.Val/100.0)))
					}
					if k <= 0 {
						k = 1
					}
					if k > len(colNums) {
						k = len(colNums)
					}
					if fc.Top10.Top {
						topThreshold = colNums[len(colNums)-k]
					} else {
						topThreshold = colNums[k-1]
					}
				}
			}
			var targetColor *gfxgo.Color
			if hasColor {
				if fc.ColorFilter.Color != nil {
					cp := *fc.ColorFilter.Color
					targetColor = &cp
				} else if fc.ColorFilter.HasDxfID && styles != nil && fc.ColorFilter.DxfID >= 0 && fc.ColorFilter.DxfID < len(styles.dxfs) {
					dxf := styles.dxfs[fc.ColorFilter.DxfID]
					if fc.ColorFilter.CellColor {
						if dxf.FillColor != nil {
							cp := *dxf.FillColor
							targetColor = &cp
						}
					} else if dxf.FontColor != nil {
						cp := *dxf.FontColor
						targetColor = &cp
					}
				}
			}
			valSet := make(map[string]bool, len(fc.Values))
			for _, v := range fc.Values {
				valSet[strings.ToLower(strings.TrimSpace(v))] = true
			}
			for r := job.dataMinR; r <= job.dataMaxR; r++ {
				if hidden[r] {
					continue
				}
				cell := s.Cell(r, col)
				pass := true
				if hasValFilter {
					matched := false
					isBlank := cell.Type == CellEmpty || (strings.TrimSpace(cell.Text) == "" && strings.TrimSpace(cell.Raw) == "")
					if fc.Blank && isBlank {
						matched = true
					}
					if !matched && len(valSet) > 0 {
						if valSet[strings.ToLower(strings.TrimSpace(cell.Text))] || (cell.Raw != "" && valSet[strings.ToLower(strings.TrimSpace(cell.Raw))]) {
							matched = true
						}
					}
					if !matched && len(fc.DateGroups) > 0 {
						for _, dg := range fc.DateGroups {
							if matchDateGroup(cell, dg) {
								matched = true
								break
							}
						}
					}
					if !matched {
						pass = false
					}
				}
				if pass && hasCustom {
					if fc.CustomAnd {
						for _, cr := range fc.CustomFilters {
							if !matchCustom(cell, cr) {
								pass = false
								break
							}
						}
					} else {
						anyHit := false
						for _, cr := range fc.CustomFilters {
							if matchCustom(cell, cr) {
								anyHit = true
								break
							}
						}
						if !anyHit {
							pass = false
						}
					}
				}
				if pass && hasTop10 {
					v, ok := cellNum(cell)
					if !ok || len(colNums) == 0 {
						pass = false
					} else if fc.Top10.Top {
						pass = v >= topThreshold-1e-12
					} else {
						pass = v <= topThreshold+1e-12
					}
				}
				if pass && hasDyn {
					dt := strings.ToLower(strings.TrimSpace(fc.DynamicFilter.Type))
					switch dt {
					case "aboveaverage":
						v, ok := cellNum(cell)
						pass = ok && v > avgVal+1e-12
					case "belowaverage":
						v, ok := cellNum(cell)
						pass = ok && v < avgVal-1e-12
					case "today", "yesterday", "tomorrow", "thisweek", "lastweek", "nextweek", "thismonth", "lastmonth", "nextmonth", "thisquarter", "lastquarter", "nextquarter", "thisyear", "lastyear", "nextyear", "yeartodate", "q1", "q2", "q3", "q4", "m1", "m2", "m3", "m4", "m5", "m6", "m7", "m8", "m9", "m10", "m11", "m12":
						tCell, ok := cellTime(cell)
						if !ok {
							pass = false
						} else {
							dayV := math.Floor(xlsxTimeToSerial(time.Date(tCell.Year(), tCell.Month(), tCell.Day(), 0, 0, 0, 0, time.UTC), s.date1904))
							curQ := (int(todayUTC.Month())-1)/3 + 1
							cellQ := (int(tCell.Month())-1)/3 + 1
							switch dt {
							case "today":
								pass = dayV == todaySerial
							case "yesterday":
								pass = dayV == todaySerial-1
							case "tomorrow":
								pass = dayV == todaySerial+1
							case "thisweek":
								ws := todaySerial - float64(todayUTC.Weekday())
								pass = dayV >= ws && dayV < ws+7
							case "lastweek":
								ws := todaySerial - float64(todayUTC.Weekday()) - 7
								pass = dayV >= ws && dayV < ws+7
							case "nextweek":
								ws := todaySerial - float64(todayUTC.Weekday()) + 7
								pass = dayV >= ws && dayV < ws+7
							case "thismonth":
								pass = tCell.Year() == todayUTC.Year() && tCell.Month() == todayUTC.Month()
							case "lastmonth":
								prev := time.Date(todayUTC.Year(), todayUTC.Month(), 1, 0, 0, 0, 0, time.UTC).AddDate(0, -1, 0)
								pass = tCell.Year() == prev.Year() && tCell.Month() == prev.Month()
							case "nextmonth":
								next := time.Date(todayUTC.Year(), todayUTC.Month(), 1, 0, 0, 0, 0, time.UTC).AddDate(0, 1, 0)
								pass = tCell.Year() == next.Year() && tCell.Month() == next.Month()
							case "thisquarter":
								pass = tCell.Year() == todayUTC.Year() && cellQ == curQ
							case "lastquarter":
								ly, lq := todayUTC.Year(), curQ-1
								if lq <= 0 {
									ly--
									lq = 4
								}
								pass = tCell.Year() == ly && cellQ == lq
							case "nextquarter":
								ny, nq := todayUTC.Year(), curQ+1
								if nq > 4 {
									ny++
									nq = 1
								}
								pass = tCell.Year() == ny && cellQ == nq
							case "thisyear":
								pass = tCell.Year() == todayUTC.Year()
							case "lastyear":
								pass = tCell.Year() == todayUTC.Year()-1
							case "nextyear":
								pass = tCell.Year() == todayUTC.Year()+1
							case "yeartodate":
								pass = tCell.Year() == todayUTC.Year() && dayV <= todaySerial
							case "q1", "q2", "q3", "q4":
								pass = cellQ == int(dt[1]-'0')
							default:
								if mNum, merr := strconv.Atoi(dt[1:]); merr == nil {
									pass = int(tCell.Month()) == mNum
								}
							}
						}
					}
				}
				if pass && hasColor {
					st := s.effectiveCellStyle(r, col)
					var actual *gfxgo.Color
					if fc.ColorFilter.CellColor {
						if ef := cfEffects[xlsxMergeKey{row: r, col: col}]; ef != nil {
							if ef.style != nil && ef.style.FillColor != nil {
								actual = ef.style.FillColor
							} else if ef.colorScaleBg != nil {
								actual = ef.colorScaleBg
							}
						}
						if actual == nil && st != nil && st.FillColor != nil {
							actual = st.FillColor
						}
					} else {
						if ef := cfEffects[xlsxMergeKey{row: r, col: col}]; ef != nil && ef.style != nil && ef.style.FontColor != nil {
							actual = ef.style.FontColor
						}
						if actual == nil && st != nil && st.FontColor != nil {
							actual = st.FontColor
						}
					}
					if targetColor == nil {
						pass = actual == nil
					} else {
						pass = actual != nil && colorEq(*actual, *targetColor)
					}
				}
				if pass && hasIcon {
					ef := cfEffects[xlsxMergeKey{row: r, col: col}]
					if strings.EqualFold(fc.IconFilter.IconSet, "NoIcons") || fc.IconFilter.IconSet == "" {
						pass = ef == nil || ef.iconSet == nil || strings.EqualFold(ef.iconSet.setName, "NoIcons")
					} else {
						pass = ef != nil && ef.iconSet != nil && strings.EqualFold(ef.iconSet.setName, fc.IconFilter.IconSet) && ef.iconSet.index == fc.IconFilter.IconID
					}
				}
				if !pass {
					hidden[r] = true
				}
			}
		}
	}
	return hidden
}

// xlsxDrawCFDataBar 在单元格区域内绘制条件格式柱状数据条、渐变、边框与零轴线
// 入参: scene 目标页面场景, rect 单元格绘制矩形, db 数据条求值参数, scale 页面缩放因子, bw 是否黑白打印模式
func xlsxDrawCFDataBar(scene *PageScene, rect gfxgo.Rect, db *xlsxCFDataBarEval, scale float64, bw bool) {
	if db == nil {
		return
	}
	padX := 1.5 * scale
	padY := 1.5 * scale
	inner := gfxgo.Rect{
		Min: gfxgo.Pt(rect.Min.X+padX, rect.Min.Y+padY),
		Max: gfxgo.Pt(rect.Max.X-padX, rect.Max.Y-padY),
	}
	if inner.Width() <= 1 || inner.Height() <= 1 {
		return
	}
	fillClr := db.fillColor
	if bw {
		fillClr = xlsxToGrayscaleColor(fillClr, false)
	}
	var x0, x1 float64
	growsLeft := db.rtl
	if !db.hideAxis && ((db.zeroRatio > 0 && db.zeroRatio < 1) || (db.negative && db.zeroRatio >= 1)) {
		zr := clamp01(db.zeroRatio)
		axisX := inner.Min.X + inner.Width()*zr
		if db.rtl {
			axisX = inner.Max.X - inner.Width()*zr
		}
		growsLeft = db.negative != db.rtl
		if growsLeft {
			w := (axisX - inner.Min.X) * db.ratio
			x0, x1 = axisX-w, axisX
		} else {
			w := (inner.Max.X - axisX) * db.ratio
			x0, x1 = axisX, axisX+w
		}
		axisClr := gfxgo.Black
		if db.axisColor != nil {
			axisClr = *db.axisColor
		}
		if bw {
			axisClr = gfxgo.Black
		}
		var apb gfxgo.PathBuilder
		apb.MoveTo(gfxgo.Pt(axisX, inner.Min.Y))
		apb.LineTo(gfxgo.Pt(axisX, inner.Max.Y))
		scene.AddPath(&ScenePath{
			Path: apb.Build(),
			Stroke: &SceneStroke{
				Paint: SolidScenePaint(axisClr),
				Width: max(0.5*scale, 0.35),
				Dash:  []float64{1.5 * scale, 1.5 * scale},
			},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		})
	} else if db.rtl {
		w := inner.Width() * db.ratio
		x0, x1 = inner.Max.X-w, inner.Max.X
	} else {
		w := inner.Width() * db.ratio
		x0, x1 = inner.Min.X, inner.Min.X+w
	}
	if x1 <= x0+0.2 {
		return
	}
	barRect := gfxgo.Rect{Min: gfxgo.Pt(x0, inner.Min.Y), Max: gfxgo.Pt(x1, inner.Max.Y)}
	var pb gfxgo.PathBuilder
	pb.AddRect(barRect)
	paint := SolidScenePaint(fillClr)
	if db.gradient {
		endClr := lerpColor(fillClr, gfxgo.White, 0.72)
		if growsLeft {
			paint = LinearScenePaint(gfxgo.Pt(x1, inner.Min.Y), gfxgo.Pt(x0, inner.Min.Y), []SceneGradientStop{{Offset: 0, Color: fillClr}, {Offset: 1, Color: endClr}})
		} else {
			paint = LinearScenePaint(gfxgo.Pt(x0, inner.Min.Y), gfxgo.Pt(x1, inner.Min.Y), []SceneGradientStop{{Offset: 0, Color: fillClr}, {Offset: 1, Color: endClr}})
		}
	}
	var stroke *SceneStroke
	if db.borderColor != nil {
		bc := *db.borderColor
		if bw {
			bc = gfxgo.Black
		}
		stroke = &SceneStroke{Paint: SolidScenePaint(bc), Width: max(0.5*scale, 0.35)}
	}
	scene.AddPath(&ScenePath{
		Path:     pb.Build(),
		Fill:     paint,
		FillRule: gfxgo.FillNonZero,
		Stroke:   stroke,
		Matrix:   gfxgo.Identity(),
		Opacity:  1,
	})
}

// xlsxDrawCFIcon 在单元格左侧绘制全量3/4/5级条件格式矢量图标（箭头、交通灯、星标、旗帜、三角、符号、圆饼、评分与方块）
// 入参: scene 目标页面场景, iconBox 图标绘制包围盒, ic 图标集求值参数, bw 是否黑白打印模式
func xlsxDrawCFIcon(scene *PageScene, iconBox gfxgo.Rect, ic *xlsxCFIconEval, bw bool) {
	if ic == nil || strings.EqualFold(ic.setName, "NoIcons") || iconBox.Width() <= 1 || iconBox.Height() <= 1 {
		return
	}
	low := strings.ToLower(ic.setName)
	cx := (iconBox.Min.X + iconBox.Max.X) * 0.5
	cy := (iconBox.Min.Y + iconBox.Max.Y) * 0.5
	r := math.Min(iconBox.Width(), iconBox.Height()) * 0.42
	green := rgb8Color(0x63, 0xBE, 0x7B)
	yellow := rgb8Color(0xFF, 0xC0, 0x00)
	red := rgb8Color(0xF8, 0x69, 0x6B)
	gray := rgb8Color(0x80, 0x80, 0x80)
	lightGray := rgb8Color(0xD9, 0xD9, 0xD9)
	darkGray := rgb8Color(0x40, 0x40, 0x40)
	pickColor := func() gfxgo.Color {
		if strings.Contains(low, "gray") {
			return gray
		}
		if strings.Contains(low, "redtoblack") {
			switch ic.index {
			case 0:
				return rgb8Color(0x26, 0x26, 0x26)
			case 1:
				return gray
			case 2:
				return rgb8Color(0xFF, 0x99, 0x99)
			default:
				return red
			}
		}
		if ic.count == 4 && strings.Contains(low, "traffic") {
			switch ic.index {
			case 0:
				return rgb8Color(0x26, 0x26, 0x26)
			case 1:
				return red
			case 2:
				return yellow
			default:
				return green
			}
		}
		if ic.index >= ic.count-1 {
			return green
		}
		if ic.index == 0 {
			return red
		}
		return yellow
	}
	clr := pickColor()
	if bw {
		clr = xlsxToGrayscaleColor(clr, false)
	}
	var pb gfxgo.PathBuilder
	switch {
	case strings.Contains(low, "arrow"):
		angle := 0.0
		if ic.count == 5 {
			switch ic.index {
			case 0:
				angle = math.Pi / 2
			case 1:
				angle = math.Pi / 4
			case 2:
				angle = 0
			case 3:
				angle = -math.Pi / 4
			default:
				angle = -math.Pi / 2
			}
		} else if ic.count == 4 {
			switch ic.index {
			case 0:
				angle = math.Pi / 2
			case 1:
				angle = math.Pi / 4
			case 2:
				angle = -math.Pi / 4
			default:
				angle = -math.Pi / 2
			}
		} else {
			if ic.index >= ic.count-1 {
				angle = -math.Pi / 2
			} else if ic.index == 0 {
				angle = math.Pi / 2
			}
		}
		pts := [7][2]float64{
			{r, 0}, {0, -r * 0.85}, {0, -r * 0.35}, {-r, -r * 0.35},
			{-r, r * 0.35}, {0, r * 0.35}, {0, r * 0.85},
		}
		ca, sa := math.Cos(angle), math.Sin(angle)
		for i, pt := range pts {
			px := cx + pt[0]*ca - pt[1]*sa
			py := cy + pt[0]*sa + pt[1]*ca
			if i == 0 {
				pb.MoveTo(gfxgo.Pt(px, py))
			} else {
				pb.LineTo(gfxgo.Pt(px, py))
			}
		}
		pb.Close()
	case strings.Contains(low, "quarter"):
		var bgPB gfxgo.PathBuilder
		bgPB.AddCircle(gfxgo.Pt(cx, cy), r)
		fillBg := gfxgo.White
		strokeClr := darkGray
		fillFg := rgb8Color(0x26, 0x26, 0x26)
		if bw {
			fillFg = gfxgo.Black
			strokeClr = gfxgo.Black
		}
		scene.AddPath(&ScenePath{
			Path:     bgPB.Build(),
			Fill:     SolidScenePaint(fillBg),
			FillRule: gfxgo.FillNonZero,
			Stroke:   &SceneStroke{Paint: SolidScenePaint(strokeClr), Width: max(r*0.14, 0.4)},
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		})
		if ic.index > 0 {
			var qpb gfxgo.PathBuilder
			if ic.index >= 4 {
				qpb.AddCircle(gfxgo.Pt(cx, cy), r)
			} else {
				qpb.MoveTo(gfxgo.Pt(cx, cy))
				steps := ic.index * 8
				totalAng := float64(ic.index) * math.Pi * 0.5
				for si := 0; si <= steps; si++ {
					ang := -math.Pi*0.5 + totalAng*float64(si)/float64(steps)
					qpb.LineTo(gfxgo.Pt(cx+r*math.Cos(ang), cy+r*math.Sin(ang)))
				}
				qpb.Close()
			}
			scene.AddPath(&ScenePath{Path: qpb.Build(), Fill: SolidScenePaint(fillFg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
		}
		return
	case strings.Contains(low, "triangle"):
		if ic.index >= ic.count-1 {
			pb.MoveTo(gfxgo.Pt(cx, cy-r*0.85))
			pb.LineTo(gfxgo.Pt(cx+r*0.9, cy+r*0.75))
			pb.LineTo(gfxgo.Pt(cx-r*0.9, cy+r*0.75))
			pb.Close()
		} else if ic.index == 0 {
			pb.MoveTo(gfxgo.Pt(cx, cy+r*0.85))
			pb.LineTo(gfxgo.Pt(cx+r*0.9, cy-r*0.75))
			pb.LineTo(gfxgo.Pt(cx-r*0.9, cy-r*0.75))
			pb.Close()
		} else {
			pb.AddRect(gfxgo.RectXYWH(cx-r*0.85, cy-r*0.28, r*1.7, r*0.56))
		}
	case strings.Contains(low, "sign"):
		if ic.index >= ic.count-1 {
			pb.AddCircle(gfxgo.Pt(cx, cy), r)
		} else if ic.index == 0 {
			pb.MoveTo(gfxgo.Pt(cx, cy-r))
			pb.LineTo(gfxgo.Pt(cx+r, cy))
			pb.LineTo(gfxgo.Pt(cx, cy+r))
			pb.LineTo(gfxgo.Pt(cx-r, cy))
			pb.Close()
		} else {
			pb.MoveTo(gfxgo.Pt(cx, cy-r*0.9))
			pb.LineTo(gfxgo.Pt(cx+r*0.95, cy+r*0.8))
			pb.LineTo(gfxgo.Pt(cx-r*0.95, cy+r*0.8))
			pb.Close()
		}
	case strings.Contains(low, "star"):
		for i := 0; i < 10; i++ {
			rad := r
			if i%2 == 1 {
				rad = r * 0.45
			}
			a := -math.Pi/2 + float64(i)*math.Pi/5.0
			px, py := cx+rad*math.Cos(a), cy+rad*math.Sin(a)
			if i == 0 {
				pb.MoveTo(gfxgo.Pt(px, py))
			} else {
				pb.LineTo(gfxgo.Pt(px, py))
			}
		}
		pb.Close()
		starPath := pb.Build()
		if ic.index == 1 && ic.count == 3 {
			bgClr := lightGray
			fgClr := yellow
			if bw {
				bgClr = gfxgo.White
				fgClr = gfxgo.Black
			}
			scene.AddPath(&ScenePath{
				Path:     starPath,
				Fill:     SolidScenePaint(bgClr),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x55, 0x55, 0x55)), Width: max(r*0.12, 0.35)},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			var hcp gfxgo.PathBuilder
			hcp.AddRect(gfxgo.Rect{Min: gfxgo.Pt(cx-r-1, cy-r-1), Max: gfxgo.Pt(cx, cy+r+1)})
			scene.PushClip(&SceneClip{Path: hcp.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			scene.AddPath(&ScenePath{Path: starPath, Fill: SolidScenePaint(fgClr), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			scene.PopClip()
			return
		}
		if ic.index == 0 {
			clr = lightGray
		} else {
			clr = yellow
		}
		if bw {
			clr = xlsxToGrayscaleColor(clr, false)
		}
		scene.AddPath(&ScenePath{
			Path:     starPath,
			Fill:     SolidScenePaint(clr),
			FillRule: gfxgo.FillNonZero,
			Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x55, 0x55, 0x55)), Width: max(r*0.12, 0.35)},
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		})
		return
	case strings.Contains(low, "flag"):
		pb.MoveTo(gfxgo.Pt(cx-r*0.55, cy+r))
		pb.LineTo(gfxgo.Pt(cx-r*0.55, cy-r))
		pb.LineTo(gfxgo.Pt(cx+r*0.85, cy-r*0.45))
		pb.LineTo(gfxgo.Pt(cx-r*0.55, cy+r*0.1))
		pb.Close()
	case strings.Contains(low, "box"):
		filledBoxes := ic.index
		if filledBoxes > 4 {
			filledBoxes = 4
		}
		boxH := (r * 2.0) / 4.0
		frameClr := rgb8Color(0x59, 0x59, 0x59)
		if bw {
			frameClr = gfxgo.Black
		}
		strokeW := max(r*0.12, 0.35)
		for bi := 0; bi < 4; bi++ {
			by := cy + r - float64(bi+1)*boxH
			bClr := gfxgo.White
			if bi < filledBoxes {
				bClr = rgb8Color(0x3B, 0x82, 0xC4)
			}
			if bw {
				bClr = xlsxToGrayscaleColor(bClr, bi >= filledBoxes)
			}
			var bpb gfxgo.PathBuilder
			bpb.AddRect(gfxgo.RectXYWH(cx-r*0.75, by+boxH*0.1, r*1.5, boxH*0.8))
			scene.AddPath(&ScenePath{
				Path:     bpb.Build(),
				Fill:     SolidScenePaint(bClr),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(frameClr), Width: strokeW},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
		}
		var outerPB gfxgo.PathBuilder
		outerPB.AddRect(gfxgo.RectXYWH(cx-r*0.88, cy-r, r*1.76, r*2.0))
		scene.AddPath(&ScenePath{
			Path:    outerPB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(frameClr), Width: strokeW},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		})
		return
	case strings.Contains(low, "rating"):
		bars := 4
		bwBar := (r * 2.0) / float64(bars)
		activeBars := ic.index + 1
		if ic.count == 5 {
			activeBars = ic.index
		}
		if activeBars < 0 {
			activeBars = 0
		}
		if activeBars > bars {
			activeBars = bars
		}
		for bi := 0; bi < bars; bi++ {
			bh := r * 2.0 * float64(bi+1) / float64(bars)
			bx := cx - r + float64(bi)*bwBar
			by := cy + r - bh
			bClr := lightGray
			if bi < activeBars {
				bClr = rgb8Color(0x3B, 0x82, 0xC4)
			}
			if bw {
				bClr = xlsxToGrayscaleColor(bClr, false)
			}
			var bpb gfxgo.PathBuilder
			bpb.AddRect(gfxgo.RectXYWH(bx, by, bwBar*0.75, bh))
			scene.AddPath(&ScenePath{Path: bpb.Build(), Fill: SolidScenePaint(bClr), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
		}
		return
	case strings.Contains(low, "trafficlights2"):
		var fpb gfxgo.PathBuilder
		fpb.AddRect(gfxgo.RectXYWH(cx-r, cy-r, r*2, r*2))
		frameClr := rgb8Color(0x1F, 0x1F, 0x1F)
		if bw {
			frameClr = gfxgo.Black
		}
		scene.AddPath(&ScenePath{
			Path:     fpb.Build(),
			Fill:     SolidScenePaint(frameClr),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		})
		pb.AddCircle(gfxgo.Pt(cx, cy), r*0.72)
	case strings.Contains(low, "symbol"):
		uncircled := strings.Contains(low, "symbols2")
		strokeClr := gfxgo.White
		if uncircled {
			strokeClr = clr
		} else {
			pb.AddCircle(gfxgo.Pt(cx, cy), r)
			scene.AddPath(&ScenePath{Path: pb.Build(), Fill: SolidScenePaint(clr), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
		}
		var spb gfxgo.PathBuilder
		if ic.index >= ic.count-1 {
			spb.MoveTo(gfxgo.Pt(cx-r*0.48, cy))
			spb.LineTo(gfxgo.Pt(cx-r*0.1, cy+r*0.42))
			spb.LineTo(gfxgo.Pt(cx+r*0.52, cy-r*0.42))
		} else if ic.index == 0 {
			spb.MoveTo(gfxgo.Pt(cx-r*0.42, cy-r*0.42))
			spb.LineTo(gfxgo.Pt(cx+r*0.42, cy+r*0.42))
			spb.MoveTo(gfxgo.Pt(cx+r*0.42, cy-r*0.42))
			spb.LineTo(gfxgo.Pt(cx-r*0.42, cy+r*0.42))
		} else {
			spb.MoveTo(gfxgo.Pt(cx, cy-r*0.48))
			spb.LineTo(gfxgo.Pt(cx, cy+r*0.15))
			spb.MoveTo(gfxgo.Pt(cx, cy+r*0.36))
			spb.LineTo(gfxgo.Pt(cx, cy+r*0.5))
		}
		scene.AddPath(&ScenePath{
			Path:   spb.Build(),
			Stroke: &SceneStroke{Paint: SolidScenePaint(strokeClr), Width: max(r*0.3, 0.75), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
			Matrix: gfxgo.Identity(), Opacity: 1,
		})
		return
	default:
		pb.AddCircle(gfxgo.Pt(cx, cy), r)
	}
	scene.AddPath(&ScenePath{
		Path:     pb.Build(),
		Fill:     SolidScenePaint(clr),
		FillRule: gfxgo.FillNonZero,
		Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x55, 0x55, 0x55)), Width: max(r*0.12, 0.35)},
		Matrix:   gfxgo.Identity(),
		Opacity:  1,
	})
}

// xlsxParseDrawingXML 解析xl/drawings/drawing*.xml中的三类锚点、图表页相对锚点、图片、形状、连接线、组合、图表与SmartArt
// 入参: pkg 只读OPC容器包, drawingPath 绘图部件路径, theme 主题配色数据
// 返回: []SheetImage 锚定图片切片, []xlsxDrawingObject 统一绘图对象切片
func xlsxParseDrawingXML(pkg *opcPackage, drawingPath string, theme *themeData) ([]SheetImage, []xlsxDrawingObject) {
	data, err := pkg.readPart(drawingPath)
	if err != nil || len(data) == 0 {
		return nil, nil
	}
	sc := newXMLScanner(data)
	var images []SheetImage
	var objs []xlsxDrawingObject
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		loc := string(sc.local)
		if loc == "AlternateContent" {
			sc.scanAlternateContent(nil, func(inner *xmlScanner) {
				for inner.next() {
					if inner.kind != xmlStart {
						continue
					}
					il := string(inner.local)
					if il == "twoCellAnchor" || il == "oneCellAnchor" || il == "absoluteAnchor" || il == "relSizeAnchor" || il == "absSizeAnchor" {
						img, obj, hasImg, hasObj := xlsxScanDrawingAnchor(inner, pkg, drawingPath, il)
						if hasImg {
							images = append(images, img)
						}
						if hasObj {
							objs = append(objs, obj)
						}
					}
				}
			})
			continue
		}
		if loc == "twoCellAnchor" || loc == "oneCellAnchor" || loc == "absoluteAnchor" || loc == "relSizeAnchor" || loc == "absSizeAnchor" {
			img, obj, hasImg, hasObj := xlsxScanDrawingAnchor(sc, pkg, drawingPath, loc)
			if hasImg {
				images = append(images, img)
			}
			if hasObj {
				objs = append(objs, obj)
			}
		}
	}
	return images, objs
}

// xlsxScanDrawingAnchor 扫描twoCellAnchor、oneCellAnchor、absoluteAnchor、relSizeAnchor或absSizeAnchor及内部绘图对象
// 入参: sc XML扫描器, pkg 只读OPC容器包, drawingPath 绘图部件路径, anchorTag 锚点标签名
// 返回: SheetImage 提取的图片结构, xlsxDrawingObject 统一绘图对象, bool 是否包含有效图片, bool 是否解析到有效绘图对象
func xlsxScanDrawingAnchor(sc *xmlScanner, pkg *opcPackage, drawingPath string, anchorTag string) (SheetImage, xlsxDrawingObject, bool, bool) {
	var mode uint8
	editAs := ""
	switch anchorTag {
	case "twoCellAnchor":
		switch strings.ToLower(strings.TrimSpace(sc.attrValue("editAs"))) {
		case "onecell":
			editAs = "oneCell"
		case "absolute":
			editAs = "absolute"
		case "twocell":
			editAs = "twoCell"
		}
	case "oneCellAnchor":
		mode = 1
	case "absoluteAnchor":
		mode = 2
	case "relSizeAnchor":
		mode = 3
	case "absSizeAnchor":
		mode = 4
	}
	var fromCol, fromRow int
	var fromColOff, fromRowOff float64
	toCol, toRow := -1, -1
	var toColOff, toRowOff float64
	var extW, extH float64
	var absX, absY float64
	var relX0, relY0, relX1, relY1 float64
	hasRelTo := false
	noPrint := false
	var obj xlsxDrawingObject
	hasObj := false
	depth := 1
	inFrom := false
	inTo := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if depth == 1 {
				switch loc {
				case "clientData":
					if fp, ok := sc.attrString("fPrintsWithSheet"); ok && !parseXMLBoolAttr(fp) {
						noPrint = true
					}
				case "from":
					inFrom = sc.kind == xmlStart
				case "to":
					inTo = sc.kind == xmlStart
				case "pos":
					if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
						absX = emuToPt(x)
					}
					if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
						absY = emuToPt(y)
					}
				case "ext":
					if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
						extW = emuToPt(cx)
					}
					if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
						extH = emuToPt(cy)
					}
				case "pic", "sp", "cxnSp", "grpSp", "graphicFrame":
					if parsed, ok := xlsxScanDrawingNode(sc, pkg, drawingPath, loc); ok {
						obj = parsed
						hasObj = true
					}
					continue
				case "AlternateContent":
					if sc.kind == xmlStart {
						sc.scanAlternateContent(func(prefix, uri string) bool {
							lowP := strings.ToLower(prefix)
							lowU := strings.ToLower(uri)
							return strings.HasPrefix(lowP, "cx") || strings.Contains(lowU, "chartex") || strings.HasPrefix(lowP, "sle") || strings.Contains(lowU, "slicer") || strings.HasPrefix(lowP, "tle") || strings.Contains(lowU, "timeline") || mcKnownSupportedURIs[uri]
						}, func(inner *xmlScanner) {
							for inner.next() {
								if inner.kind != xmlStart {
									continue
								}
								il := string(inner.local)
								if il == "pic" || il == "sp" || il == "cxnSp" || il == "grpSp" || il == "graphicFrame" {
									if parsed, ok := xlsxScanDrawingNode(inner, pkg, drawingPath, il); ok {
										obj = parsed
										hasObj = true
									}
									return
								}
							}
						})
						continue
					}
				}
			} else if inFrom && depth == 2 && sc.kind == xmlStart {
				txt := strings.TrimSpace(sc.readElementText())
				switch loc {
				case "col":
					fromCol, _ = strconv.Atoi(txt)
				case "row":
					fromRow, _ = strconv.Atoi(txt)
				case "colOff":
					if v, err := strconv.ParseFloat(txt, 64); err == nil {
						fromColOff = emuToPt(v)
					}
				case "rowOff":
					if v, err := strconv.ParseFloat(txt, 64); err == nil {
						fromRowOff = emuToPt(v)
					}
				case "x":
					relX0, _ = strconv.ParseFloat(txt, 64)
				case "y":
					relY0, _ = strconv.ParseFloat(txt, 64)
				}
				continue
			} else if inTo && depth == 2 && sc.kind == xmlStart {
				txt := strings.TrimSpace(sc.readElementText())
				switch loc {
				case "col":
					toCol, _ = strconv.Atoi(txt)
				case "row":
					toRow, _ = strconv.Atoi(txt)
				case "colOff":
					if v, err := strconv.ParseFloat(txt, 64); err == nil {
						toColOff = emuToPt(v)
					}
				case "rowOff":
					if v, err := strconv.ParseFloat(txt, 64); err == nil {
						toRowOff = emuToPt(v)
					}
				case "x":
					relX1, _ = strconv.ParseFloat(txt, 64)
					hasRelTo = true
				case "y":
					relY1, _ = strconv.ParseFloat(txt, 64)
					hasRelTo = true
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				inFrom = false
				inTo = false
			}
		}
	}
	if !hasObj {
		return SheetImage{}, xlsxDrawingObject{}, false, false
	}
	clampAnchorIdx := func(v, limit int) int {
		if v < 0 {
			return 0
		}
		if v > limit {
			return limit
		}
		return v
	}
	sanitizeAnchorPt := func(v, maxPt float64) float64 {
		if math.IsNaN(v) || math.IsInf(v, 0) || v < 0 {
			return 0
		}
		if v > maxPt {
			return maxPt
		}
		return v
	}
	fromCol = clampAnchorIdx(fromCol, xlsxMaxSafeAnchorCol)
	fromRow = clampAnchorIdx(fromRow, xlsxMaxSafeAnchorRow)
	if toCol >= 0 {
		toCol = clampAnchorIdx(toCol, xlsxMaxSafeAnchorCol)
	}
	if toRow >= 0 {
		toRow = clampAnchorIdx(toRow, xlsxMaxSafeAnchorRow)
	}
	fromColOff = sanitizeAnchorPt(fromColOff, 100000)
	fromRowOff = sanitizeAnchorPt(fromRowOff, 100000)
	toColOff = sanitizeAnchorPt(toColOff, 100000)
	toRowOff = sanitizeAnchorPt(toRowOff, 100000)
	extW = sanitizeAnchorPt(extW, 100000)
	extH = sanitizeAnchorPt(extH, 100000)
	absX = sanitizeAnchorPt(absX, 1000000)
	absY = sanitizeAnchorPt(absY, 1000000)
	obj.anchorMode = mode
	obj.editAs = editAs
	if noPrint {
		obj.noPrint = true
	}
	obj.fromCol = fromCol
	obj.fromRow = fromRow
	obj.fromColOff = fromColOff
	obj.fromRowOff = fromRowOff
	obj.toCol = toCol
	obj.toRow = toRow
	obj.toColOff = toColOff
	obj.toRowOff = toRowOff
	obj.width = extW
	obj.height = extH
	obj.absX = absX
	obj.absY = absY
	if mode == 3 {
		if !hasRelTo {
			relX0, relY0, relX1, relY1 = 0, 0, 1, 1
		}
		obj.relRect = gfxgo.Rect{Min: gfxgo.Pt(relX0, relY0), Max: gfxgo.Pt(relX1, relY1)}
		obj.hasRelRect = true
	} else if mode == 4 {
		obj.relRect = gfxgo.Rect{Min: gfxgo.Pt(relX0, relY0), Max: gfxgo.Pt(relX0, relY0)}
		obj.hasRelRect = true
	}
	if obj.kind == xlsxDrawPic && len(obj.imgData) > 0 {
		var printObj *bool
		if obj.noPrint {
			f := false
			printObj = &f
		}
		img := SheetImage{
			Data:        obj.imgData,
			Format:      obj.imgFormat,
			Name:        obj.name,
			Alt:         obj.alt,
			FromCol:     fromCol,
			FromRow:     fromRow,
			FromColOff:  fromColOff,
			FromRowOff:  fromRowOff,
			ToCol:       toCol,
			ToRow:       toRow,
			ToColOff:    toColOff,
			ToRowOff:    toRowOff,
			Width:       extW,
			Height:      extH,
			OneCell:     mode == 1,
			Absolute:    mode == 2,
			AbsX:        absX,
			AbsY:        absY,
			EditAs:      editAs,
			Hidden:      obj.hidden,
			PrintObject: printObj,
			Rotation:    obj.props.Transform.Rot,
			FlipH:       obj.props.Transform.FlipH,
			FlipV:       obj.props.Transform.FlipV,
			Crop:        dmlSrcRectToCrop(obj.props.Fill.SrcRect),
			PresetGeom:  obj.props.PresetGeom,
			LinkURI:     obj.linkURI,
		}
		return img, obj, true, true
	}
	return SheetImage{}, obj, false, true
}

// xlsxScanDrawingNode 递归扫描pic、sp、cxnSp、grpSp或graphicFrame绘图节点
// 入参: sc XML扫描器, pkg 只读OPC容器包, drawingPath 绘图部件路径, tag 节点本地标签名
// 返回: xlsxDrawingObject 解析得到的绘图对象, bool 是否解析成功
func xlsxScanDrawingNode(sc *xmlScanner, pkg *opcPackage, drawingPath string, tag string) (xlsxDrawingObject, bool) {
	obj := xlsxDrawingObject{drawingPart: drawingPath}
	switch tag {
	case "pic":
		obj.kind = xlsxDrawPic
	case "sp":
		obj.kind = xlsxDrawShape
	case "cxnSp":
		obj.kind = xlsxDrawCxn
	case "grpSp":
		obj.kind = xlsxDrawGroup
	case "graphicFrame":
		obj.kind = xlsxDrawChart
	}
	if sc.kind != xmlStart {
		return obj, false
	}
	depth := 1
	var blipFill dmlFill
	hasBlipFill := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if obj.kind == xlsxDrawGroup && depth == 1 && (loc == "pic" || loc == "sp" || loc == "cxnSp" || loc == "grpSp" || loc == "graphicFrame") {
				if child, ok := xlsxScanDrawingNode(sc, pkg, drawingPath, loc); ok {
					obj.children = append(obj.children, child)
				}
				continue
			}
			switch loc {
			case "cNvPr":
				if obj.id == 0 {
					if idVal, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && idVal > 0 {
						obj.id = int(idVal)
					}
				}
				if obj.name == "" {
					obj.name = sc.attrValue("name")
				}
				if obj.alt == "" {
					obj.alt = sc.attrValue("descr")
				}
				if hv, ok := sc.attrString("hidden"); ok && parseXMLBoolAttr(hv) {
					obj.hidden = true
				}
			case "hlinkClick":
				if obj.linkURI == "" && pkg != nil && drawingPath != "" {
					if rid := xlsxAttrRelID(sc, "id"); rid != "" {
						if rel, ok := pkg.relByID(drawingPath, rid); ok && rel.Target != "" {
							obj.linkURI = rel.Target
						}
					}
				}
			case "stCxn":
				if obj.kind == xlsxDrawCxn {
					cxn := &SheetShapeConnection{}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
						cxn.ShapeID = int(v)
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						cxn.SiteIndex = int(v)
					}
					obj.stCxn = cxn
				}
			case "endCxn":
				if obj.kind == xlsxDrawCxn {
					cxn := &SheetShapeConnection{}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
						cxn.ShapeID = int(v)
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						cxn.SiteIndex = int(v)
					}
					obj.endCxn = cxn
				}
			case "blipFill":
				if depth == 1 && (sc.kind == xmlStart || sc.kind == xmlSelfClose) {
					blipFill = scanDMLFill(sc)
					hasBlipFill = true
					continue
				}
			case "spPr", "grpSpPr":
				if depth == 1 && sc.kind == xmlStart {
					rawSP := sc.captureElementXML()
					if len(rawSP) > 0 {
						subSc := newXMLScanner(rawSP)
						for subSc.next() {
							if subSc.kind == xmlStart && (subSc.isLocal("spPr") || subSc.isLocal("grpSpPr")) {
								obj.props = scanDMLShapeProps(subSc)
								break
							}
						}
						if obj.props.CustomGeom != nil {
							cgSc := newXMLScanner(rawSP)
							for cgSc.next() {
								if cgSc.kind == xmlStart && cgSc.isLocal("custGeom") {
									obj.customGeomXML = cgSc.captureElementXML()
									break
								}
							}
						}
					}
					continue
				}
			case "xfrm":
				if obj.kind == xlsxDrawChart && depth == 1 && sc.kind == xmlStart {
					obj.props.Transform = scanDMLTransform(sc)
					obj.props.HasTransform = true
					continue
				}
			case "style":
				if depth == 1 && sc.kind == xmlStart {
					obj.styleRef = xlsxScanShapeStyleRef(sc)
					continue
				}
			case "txBody":
				if depth == 1 && sc.kind == xmlStart {
					tb := xlsxScanShapeTextBody(sc)
					obj.txBody = tb
					obj.plainText = xlsxShapeTextBodyPlain(tb)
					continue
				}
			case "AlternateContent":
				if obj.kind == xlsxDrawChart && sc.kind == xmlStart {
					sc.scanAlternateContent(func(prefix, uri string) bool {
						return strings.HasPrefix(strings.ToLower(prefix), "cx") || strings.Contains(strings.ToLower(uri), "chartex")
					}, func(inner *xmlScanner) {
						for inner.next() {
							if (inner.kind == xmlStart || inner.kind == xmlSelfClose) && inner.isLocal("chart") {
								rid := xlsxAttrRelID(inner, "id")
								if rid != "" {
									if target, ok := pkg.resolveRel(drawingPath, rid); ok {
										obj.chartPart = target
									}
								}
							}
						}
					})
					continue
				}
			case "chart":
				if obj.kind == xlsxDrawChart {
					rid := xlsxAttrRelID(sc, "id")
					if rid != "" {
						if target, ok := pkg.resolveRel(drawingPath, rid); ok {
							obj.chartPart = target
						}
					}
				}
			case "relIds":
				if obj.kind == xlsxDrawChart {
					obj.kind = xlsxDrawSmartArt
					obj.diagramRelIDs = dmlDiagramRelIDs{
						DataRID:       xlsxAttrRelID(sc, "dm"),
						LayoutRID:     xlsxAttrRelID(sc, "lo"),
						QuickStyleRID: xlsxAttrRelID(sc, "qs"),
						ColorRID:      xlsxAttrRelID(sc, "cs"),
					}
				}
			case "slicer":
				if obj.kind == xlsxDrawChart {
					obj.kind = xlsxDrawSlicer
					obj.slicerName = decodeXString(sc.attrValue("name"))
				}
			case "timeline":
				if obj.kind == xlsxDrawChart {
					obj.kind = xlsxDrawTimeline
					obj.timelineName = decodeXString(sc.attrValue("name"))
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if obj.kind == xlsxDrawPic {
		if hasBlipFill {
			obj.props.Fill = blipFill
		}
		if obj.props.PresetGeom == "" {
			obj.props.PresetGeom = "rect"
		}
		rid := obj.props.Fill.BlipSVGRID
		if rid == "" {
			rid = obj.props.BlipSVGRID
		}
		if rid != "" {
			if target, ok := pkg.resolveRel(drawingPath, rid); ok {
				if raw, rerr := pkg.readPart(target); rerr == nil && len(raw) > 0 {
					obj.imgData = raw
					obj.imgFormat = "svg"
				}
			}
		}
		if len(obj.imgData) == 0 && obj.props.Fill.BlipRID != "" {
			if target, ok := pkg.resolveRel(drawingPath, obj.props.Fill.BlipRID); ok {
				if raw, rerr := pkg.readPart(target); rerr == nil && len(raw) > 0 {
					obj.imgData = raw
					obj.imgFormat = baseimg.Detect(raw)
					if obj.imgFormat == "" {
						obj.imgFormat = "png"
					}
				}
			}
		}
		return obj, len(obj.imgData) > 0
	}
	if obj.kind == xlsxDrawSlicer && obj.slicerName == "" && obj.name == "" {
		return obj, false
	}
	if obj.kind == xlsxDrawTimeline && obj.timelineName == "" && obj.name == "" {
		return obj, false
	}
	if obj.kind == xlsxDrawChart && obj.chartPart == "" {
		return obj, false
	}
	if obj.kind == xlsxDrawSmartArt && obj.diagramRelIDs.DataRID == "" && obj.diagramRelIDs.DrawingRID == "" {
		return obj, false
	}
	return obj, true
}

// xlsxAttrRelID 按本地属性名提取带r:前缀或无前缀的OPC关系标识
// 入参: sc XML扫描器, local 属性本地名称
// 返回: string 关系ID字符串
func xlsxAttrRelID(sc *xmlScanner, local string) string {
	if v, ok := sc.attrString("r:" + local); ok && v != "" {
		return v
	}
	if v, ok := sc.attrByLocal(local); ok && len(v) > 0 {
		return string(v)
	}
	return ""
}

// xlsxScanShapeStyleRef 扫描<xdr:style>中的lnRef、fillRef与fontRef主题引用
// 入参: sc XML扫描器
// 返回: xlsxShapeStyleRef 形状主题样式引用
func xlsxScanShapeStyleRef(sc *xmlScanner) xlsxShapeStyleRef {
	var ref xlsxShapeStyleRef
	if sc.kind != xmlStart {
		return ref
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "lnRef":
					ref.hasLine = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.lineIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.lineColor = scanChildDMLColor(sc)
						continue
					}
				case "fillRef":
					ref.hasFill = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.fillIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.fillColor = scanChildDMLColor(sc)
						continue
					}
				case "fontRef":
					ref.hasFont = true
					ref.fontIdx = sc.attrValue("idx")
					if sc.kind == xmlStart {
						ref.fontColor = scanChildDMLColor(sc)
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
	return ref
}

// xlsxApplyShapeStyleRef 按theme fmtScheme与<xdr:style>补全形状未显式覆写的填充与线条属性
// 入参: sp 目标形状属性指针, ref 形状主题样式引用, ts 主题样式表
// 返回: *gfxgo.Color 解析得到的默认文字颜色指针
func xlsxApplyShapeStyleRef(sp *dmlShapeProps, ref xlsxShapeStyleRef, ts *xlsxThemeStyle) *gfxgo.Color {
	var phClr *gfxgo.Color
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	if sp.Fill.Kind == dmlFillInherit && ref.hasFill && ref.fillIdx > 0 {
		if c, ok := th.resolveColor(ref.fillColor, nil, nil); ok {
			phClr = &c
		}
		if ts != nil {
			if ref.fillIdx >= 1001 && ref.fillIdx-1001 < len(ts.bgFillStyles) {
				sp.Fill = ts.bgFillStyles[ref.fillIdx-1001]
			} else if ref.fillIdx-1 < len(ts.fillStyles) {
				sp.Fill = ts.fillStyles[ref.fillIdx-1]
			}
		}
		if sp.Fill.Kind == dmlFillInherit && ref.fillColor.Kind != dmlColorNone {
			sp.Fill = dmlFill{Kind: dmlFillSolid, Color: ref.fillColor}
		}
	}
	if !sp.Stroke.HasLine && ref.hasLine && ref.lineIdx > 0 {
		if ts != nil && ref.lineIdx-1 < len(ts.lineStyles) {
			st := ts.lineStyles[ref.lineIdx-1]
			if ref.lineColor.Kind != dmlColorNone && st.Fill.Kind == dmlFillSolid && st.Fill.Color.Kind == dmlColorScheme && strings.EqualFold(st.Fill.Color.Scheme, "phClr") {
				st.Fill.Color = ref.lineColor
			}
			sp.Stroke = st
		} else if ref.lineColor.Kind != dmlColorNone {
			sp.Stroke = dmlStroke{
				HasLine: true,
				Width:   0.75,
				Fill:    dmlFill{Kind: dmlFillSolid, Color: ref.lineColor},
			}
		}
	}
	return phClr
}

// xlsxScanShapeTextBody 扫描<xdr:txBody>中的bodyPr边距垂直对齐换行旋转及多段富文本片段
// 入参: sc XML扫描器
// 返回: *xlsxShapeTextBody 解析得到的形状文本框结构
func xlsxScanShapeTextBody(sc *xmlScanner) *xlsxShapeTextBody {
	tb := &xlsxShapeTextBody{
		lIns:   7.2,
		tIns:   3.6,
		rIns:   7.2,
		bIns:   3.6,
		anchor: "t",
		wrap:   true,
	}
	depth := 1
	inP := false
	inR := false
	inRPr := false
	inWarp := false
	var curP xlsxShapeTextPara
	var curR xlsxShapeTextRun
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch {
			case depth == 1 && loc == "bodyPr":
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "lIns")); ok {
					tb.lIns = emuToPt(v)
					tb.hasIns = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "tIns")); ok {
					tb.tIns = emuToPt(v)
					tb.hasIns = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "rIns")); ok {
					tb.rIns = emuToPt(v)
					tb.hasIns = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "bIns")); ok {
					tb.bIns = emuToPt(v)
					tb.hasIns = true
				}
				if a := sc.attrValue("anchor"); a != "" {
					tb.anchor = a
				}
				if w := sc.attrValue("wrap"); w != "" {
					tb.wrap = !strings.EqualFold(w, "none")
				}
			case depth == 2 && loc == "prstTxWarp":
				if prst := sc.attrValue("prst"); prst != "" && prst != "textNoShape" && prst != "textPlain" {
					tb.warpPreset = prst
				}
				if sc.kind == xmlStart {
					inWarp = true
				}
			case inWarp && loc == "gd":
				gn := sc.attrValue("name")
				fmla := strings.TrimSpace(sc.attrValue("fmla"))
				if gn != "" && strings.HasPrefix(fmla, "val ") {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(fmla[4:]), 64); err == nil {
						if tb.warpAdjusts == nil {
							tb.warpAdjusts = make(map[string]float64)
						}
						tb.warpAdjusts[gn] = fv
					}
				}
			case loc == "oMathPara" || loc == "oMath":
				if sc.kind == xmlStart {
					rawMath := sc.captureElementXML()
					if mf, err := ParseOMML(rawMath); err == nil && mf != nil {
						tb.mathFormulas = append(tb.mathFormulas, mf)
					}
					continue
				}
			case depth == 1 && loc == "p":
				curP = xlsxShapeTextPara{}
				if sc.kind == xmlStart {
					inP = true
				} else {
					tb.paras = append(tb.paras, curP)
				}
			case inP && depth == 2 && loc == "pPr":
				if al := sc.attrValue("algn"); al != "" {
					curP.align = al
				}
			case inP && depth == 2 && (loc == "r" || loc == "fld"):
				curR = xlsxShapeTextRun{}
				if sc.kind == xmlStart {
					inR = true
				}
			case inP && depth == 2 && loc == "br":
				curP.runs = append(curP.runs, xlsxShapeTextRun{text: "\n"})
			case inR && depth == 3 && loc == "rPr":
				if sz, ok := parseFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
					curR.fontSize = sz / 100.0
				}
				if b, ok := sc.attrString("b"); ok {
					curR.bold = parseXMLBoolAttr(b)
				}
				if it, ok := sc.attrString("i"); ok {
					curR.italic = parseXMLBoolAttr(it)
				}
				if u, ok := sc.attrString("u"); ok {
					curR.underline = !strings.EqualFold(u, "none")
				}
				if st, ok := sc.attrString("strike"); ok {
					curR.strikeout = !strings.EqualFold(st, "noStrike")
				}
				if sc.kind == xmlStart {
					inRPr = true
				}
			case inRPr && loc == "solidFill":
				if sc.kind == xmlStart {
					c := scanChildDMLColor(sc)
					if c.Kind != dmlColorNone {
						curR.hasColor = true
						curR.color = c
					}
					continue
				}
			case inRPr && loc == "latin":
				if tf := sc.attrValue("typeface"); tf != "" {
					curR.fontFamily = tf
				}
			case inR && loc == "t" && sc.kind == xmlStart:
				curR.text += sc.readElementText()
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 2 && inWarp {
				inWarp = false
			}
			if depth == 3 && inRPr {
				inRPr = false
			} else if depth == 2 && inR {
				if curR.text != "" {
					curP.runs = append(curP.runs, curR)
				}
				inR = false
			} else if depth == 1 && inP {
				tb.paras = append(tb.paras, curP)
				inP = false
			}
		}
	}
	return tb
}

// xlsxShapeTextBodyPlain 拼接DrawingML文本框内全部段落的纯文本内容
// 入参: tb 形状文本框结构
// 返回: string 拼接后的纯文本字符串
func xlsxShapeTextBodyPlain(tb *xlsxShapeTextBody) string {
	if tb == nil || len(tb.paras) == 0 {
		return ""
	}
	var sb strings.Builder
	for pi, p := range tb.paras {
		if pi > 0 {
			sb.WriteByte('\n')
		}
		for _, r := range p.runs {
			sb.WriteString(r.text)
		}
	}
	return strings.TrimSpace(sb.String())
}

// xlsxRenderDrawingObject 将单个DrawingML图片、形状、连接线、组合、图表或SmartArt渲染至场景元素切片并透传支持plotVisOnly的图表公式回查函数
// 入参: obj 绘图对象, dst 目标绘制矩形, parentMat 父级变换矩阵, pkg 只读OPC容器包, ts 主题样式表, fonts 字体目录, scale 页面缩放因子, chartLookup 基础图表公式回查函数, chartLookupVis 支持plotVisOnly的图表公式回查函数
// 返回: []SceneElement 渲染生成的场景元素切片
func xlsxRenderDrawingObject(obj xlsxDrawingObject, dst gfxgo.Rect, parentMat gfxgo.Matrix, pkg *opcPackage, ts *xlsxThemeStyle, fonts *fontCatalog, scale float64, chartLookup chartFormulaLookup, chartLookupVis chartFormulaLookupVis) []SceneElement {
	if dst.Width() <= 0.2 && dst.Height() <= 0.2 {
		return nil
	}
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	resolveBlip := func(rid string) ([]byte, string, bool) {
		if pkg == nil || obj.drawingPart == "" || rid == "" {
			return nil, "", false
		}
		target, ok := pkg.resolveRel(obj.drawingPart, rid)
		if !ok {
			return nil, "", false
		}
		raw, err := pkg.readPart(target)
		if err != nil || len(raw) == 0 {
			return nil, "", false
		}
		fmtName := baseimg.Detect(raw)
		if fmtName == "" && strings.HasSuffix(strings.ToLower(target), ".svg") {
			fmtName = "svg"
		}
		if fmtName == "" {
			fmtName = "png"
		}
		return raw, fmtName, true
	}
	wrapMat := func(elems []SceneElement) []SceneElement {
		if len(elems) == 0 || parentMat.IsZero() || parentMat.IsIdentity() {
			return elems
		}
		wrapped := make([]SceneElement, 0, len(elems)+2)
		wrapped = append(wrapped, SceneElement{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1, Matrix: parentMat}})
		wrapped = append(wrapped, elems...)
		wrapped = append(wrapped, SceneElement{Kind: SceneElementGroupPop})
		return wrapped
	}
	switch obj.kind {
	case xlsxDrawSlicer, xlsxDrawTimeline:
		return nil
	case xlsxDrawChart:
		if pkg == nil || obj.chartPart == "" {
			return nil
		}
		return wrapMat(renderChartPartToSceneElements(pkg, obj.chartPart, th, nil, fonts, dst, chartLookup, chartLookupVis))
	case xlsxDrawSmartArt:
		if pkg == nil {
			return nil
		}
		return wrapMat(renderSmartArtToSceneElements(pkg, obj.drawingPart, obj.diagramRelIDs, th, nil, fonts, dst))
	case xlsxDrawGroup:
		grpXF := obj.props.Transform
		grpXF.X = dst.Min.X
		grpXF.Y = dst.Min.Y
		grpXF.W = dst.Width()
		grpXF.H = dst.Height()
		childMat := dmlGroupChildMatrix(grpXF)
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			childMat = parentMat.Mul(childMat)
		}
		var out []SceneElement
		for _, ch := range obj.children {
			chDst := gfxgo.RectXYWH(ch.props.Transform.X, ch.props.Transform.Y, ch.props.Transform.W, ch.props.Transform.H)
			out = append(out, xlsxRenderDrawingObject(ch, chDst, childMat, pkg, ts, fonts, scale, chartLookup, chartLookupVis)...)
		}
		return out
	case xlsxDrawPic:
		sp := obj.props
		sp.Transform.X = dst.Min.X
		sp.Transform.Y = dst.Min.Y
		sp.Transform.W = dst.Width()
		sp.Transform.H = dst.Height()
		if sp.PresetGeom == "" {
			sp.PresetGeom = "rect"
		}
		if sp.Fill.Kind == dmlFillBlip && pkg != nil && obj.drawingPart != "" {
			phClr := xlsxApplyShapeStyleRef(&sp, obj.styleRef, ts)
			elems := dmlShapeToSceneElements(sp, th, nil, phClr, resolveBlip)
			if len(elems) > 0 {
				return wrapMat(elems)
			}
		}
		if len(obj.imgData) > 0 {
			mat := dmlTransformMatrix(sp.Transform)
			imgElem := SceneElement{
				Kind: SceneElementImage,
				Image: &SceneImage{
					Data:    obj.imgData,
					Format:  obj.imgFormat,
					Bounds:  gfxgo.RectXYWH(0, 0, dst.Width(), dst.Height()),
					Crop:    dmlSrcRectToCrop(sp.Fill.SrcRect),
					Matrix:  mat,
					Opacity: 1,
					Alt:     obj.alt,
				},
			}
			return wrapMat([]SceneElement{imgElem})
		}
		return nil
	case xlsxDrawShape, xlsxDrawCxn:
		sp := obj.props
		sp.Transform.X = dst.Min.X
		sp.Transform.Y = dst.Min.Y
		sp.Transform.W = dst.Width()
		sp.Transform.H = dst.Height()
		if sp.PresetGeom == "" && sp.CustomGeom == nil {
			if obj.kind == xlsxDrawCxn {
				sp.PresetGeom = "line"
			} else {
				sp.PresetGeom = "rect"
			}
		}
		phClr := xlsxApplyShapeStyleRef(&sp, obj.styleRef, ts)
		elems := dmlShapeToSceneElements(sp, th, nil, phClr, resolveBlip)
		if obj.txBody != nil && (len(obj.txBody.paras) > 0 || len(obj.txBody.mathFormulas) > 0) {
			txElems := xlsxRenderShapeTextBody(obj.txBody, sp.Transform, obj.styleRef, th, fonts, scale)
			elems = append(elems, txElems...)
		} else if obj.plainText != "" {
			fs := xlsxDefaultFontSizePt * scale
			defFont := "Calibri"
			if th != nil {
				if f := th.resolveThemeFontForLang("+mn-lt", "latin"); f != "" {
					defFont = f
				}
			}
			st := buildSceneText(fonts, dst.Min.X+4*scale, dst.Min.Y+4*scale, fs, defFont, false, false, gfxgo.Black, obj.plainText)
			elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
		}
		return wrapMat(elems)
	}
	return nil
}

// xlsxRenderShapeTextBody 将DrawingML形状富文本<xdr:txBody>按内边距、对齐、换行与多段样式排版为场景文本元素
// 入参: tb 形状文本框结构, xf 形状变换参数, styleRef 形状主题样式引用, theme 主题配色数据, fonts 字体目录, scale 页面缩放因子
// 返回: []SceneElement 排版生成的场景文本元素切片
func xlsxRenderShapeTextBody(tb *xlsxShapeTextBody, xf dmlTransform, styleRef xlsxShapeStyleRef, theme *themeData, fonts *fontCatalog, scale float64) []SceneElement {
	if tb == nil || (len(tb.paras) == 0 && len(tb.mathFormulas) == 0) || xf.W <= 2 || xf.H <= 2 {
		return nil
	}
	defLatin := "Calibri"
	defEA := "等线"
	if theme != nil {
		if styleRef.fontIdx == "major" {
			defLatin = theme.resolveThemeFontForLang("+mj-lt", "latin")
			defEA = theme.resolveThemeFontForLang("+mj-ea", "Hans")
		} else {
			defLatin = theme.resolveThemeFontForLang("+mn-lt", "latin")
			defEA = theme.resolveThemeFontForLang("+mn-ea", "Hans")
		}
	}
	defColor := gfxgo.Black
	if styleRef.hasFont && styleRef.fontColor.Kind != dmlColorNone {
		if c, ok := theme.resolveColor(styleRef.fontColor, nil, nil); ok {
			defColor = c
		}
	}
	lIns := tb.lIns * scale
	rIns := tb.rIns * scale
	tIns := tb.tIns * scale
	bIns := tb.bIns * scale
	if !tb.hasIns {
		lIns = math.Min(lIns, xf.W*0.05)
		rIns = math.Min(rIns, xf.W*0.05)
		tIns = math.Min(tIns, xf.H*0.1)
		bIns = math.Min(bIns, xf.H*0.1)
	}
	innerW := math.Max(xf.W-lIns-rIns, 4)
	type shapeLine struct {
		align string
		line  xlsxRichLine
	}
	var allLines []shapeLine
	totalH := 0.0
	for _, p := range tb.paras {
		var runs []CellRichRun
		for _, r := range p.runs {
			clr := defColor
			if r.hasColor {
				if c, ok := theme.resolveColor(r.color, nil, nil); ok {
					clr = c
				}
			}
			fam := r.fontFamily
			if fam == "" {
				fam = defLatin
			} else if theme != nil && strings.HasPrefix(fam, "+") {
				fam = theme.resolveThemeFontForLang(fam, "latin")
			}
			fs := r.fontSize
			if fs <= 0 {
				fs = xlsxDefaultFontSizePt
			}
			cCopy := clr
			runs = append(runs, CellRichRun{
				Text:       r.text,
				FontFamily: fam,
				FontSize:   fs * scale,
				Bold:       r.bold,
				Italic:     r.italic,
				Underline:  r.underline,
				Strikeout:  r.strikeout,
				Color:      &cCopy,
			})
		}
		if len(runs) == 0 {
			lh := xlsxDefaultFontSizePt * scale * 1.2
			allLines = append(allLines, shapeLine{align: p.align, line: xlsxRichLine{height: lh}})
			totalH += lh
			continue
		}
		lines := xlsxLayoutRichRuns(fonts, theme, runs, nil, defLatin, defEA, defLatin, xlsxDefaultFontSizePt*scale, defColor, innerW, tb.wrap)
		for _, ln := range lines {
			allLines = append(allLines, shapeLine{align: p.align, line: ln})
			totalH += ln.height
		}
	}
	startY := tIns
	switch tb.anchor {
	case "ctr":
		startY = tIns + math.Max(0, (xf.H-tIns-bIns-totalH)*0.5)
	case "b":
		startY = math.Max(tIns, xf.H-bIns-totalH)
	}
	mat := dmlTransformMatrix(xf)
	var clipPB gfxgo.PathBuilder
	clipPB.AddRect(gfxgo.RectXYWH(0, 0, xf.W, xf.H))
	var textElems []SceneElement
	curY := startY
	for _, sl := range allLines {
		tx := lIns
		switch sl.align {
		case "ctr":
			tx = lIns + (innerW-sl.line.width)*0.5
		case "r":
			tx = xf.W - rIns - sl.line.width
		}
		for _, seg := range sl.line.segs {
			if seg.text == "" {
				continue
			}
			segY := curY + (sl.line.ascent - seg.ascent)
			if seg.vertAlign == "superscript" {
				segY -= seg.fontSize * 0.45
			} else if seg.vertAlign == "subscript" {
				segY += seg.fontSize * 0.28
			}
			texts := xlsxBuildScriptTexts(fonts, tx, segY, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.color, seg.text)
			for _, st := range texts {
				st.Underline = seg.underline
				st.UnderlineStyle = seg.underlineStyle
				st.Strikeout = seg.strikeout
				st.Matrix = mat
				textElems = append(textElems, SceneElement{Kind: SceneElementText, Text: st})
			}
			tx += seg.width
		}
		curY += sl.line.height
	}
	if tb.warpPreset != "" && len(textElems) > 0 {
		textBounds := gfxgo.RectXYWH(lIns, tIns, math.Max(xf.W-lIns-rIns, 1), math.Max(xf.H-tIns-bIns, 1))
		textElems = dmlWarpTextElements(textElems, textBounds, tb.warpPreset, tb.warpAdjusts, fonts)
	}
	var mathElems []SceneElement
	if len(tb.mathFormulas) > 0 {
		mathFS := xlsxDefaultFontSizePt * scale
		for _, mf := range tb.mathFormulas {
			if mf == nil {
				continue
			}
			mElems, _, asc, desc := renderMathFormulaToScene(mf, fonts, lIns, curY+mathFS*0.85, mathFS, defColor, innerW)
			if len(mElems) > 0 {
				mathElems = append(mathElems, SceneElement{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1, Matrix: mat}})
				mathElems = append(mathElems, mElems...)
				mathElems = append(mathElems, SceneElement{Kind: SceneElementGroupPop})
				curY += math.Max(asc+desc, mathFS*1.2) + 2*scale
			}
		}
	}
	out := make([]SceneElement, 0, len(textElems)+len(mathElems)+2)
	out = append(out, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: mat}})
	out = append(out, textElems...)
	out = append(out, mathElems...)
	out = append(out, SceneElement{Kind: SceneElementClipPop})
	return out
}

// xlsxBorderPriority 返回Excel边框合并仲裁优先级（粗线压细线、双线压单线、实线压虚线）
// 入参: b 单元格边框指针
// 返回: int 边框仲裁优先级分值
func xlsxBorderPriority(b *CellBorder) int {
	if b == nil {
		return 0
	}
	switch strings.ToLower(b.Style) {
	case "", "none":
		return 0
	case "hair":
		return 10
	case "dotted":
		return 20
	case "dashdotdot":
		return 25
	case "dashdot":
		return 30
	case "dashed":
		return 35
	case "thin":
		return 40
	case "mediumdashdotdot":
		return 50
	case "mediumdashdot":
		return 55
	case "mediumdashed":
		return 60
	case "slantdashdot":
		return 62
	case "medium":
		return 70
	case "double":
		return 80
	case "thick":
		return 90
	default:
		return 40
	}
}

// xlsxPickBorder 按Excel边框优先级规则从相邻两侧候选边框中裁定胜出边框（粗线压细线、thick>double、同级优先显式着色、均着色或均默认时右/下胜出）
// 入参: a 左侧或上侧候选边框, b 右侧或下侧候选边框
// 返回: *CellBorder 仲裁胜出的边框指针
func xlsxPickBorder(a, b *CellBorder) *CellBorder {
	pa := xlsxBorderPriority(a)
	pb := xlsxBorderPriority(b)
	if pa == 0 && pb == 0 {
		return nil
	}
	if pb > pa {
		return b
	}
	if pa > pb {
		return a
	}
	aHasClr := a != nil && a.Color != nil && a.Color.A > 0
	bHasClr := b != nil && b.Color != nil && b.Color.A > 0
	if aHasClr && !bHasClr {
		return a
	}
	return b
}

// xlsxBorderStrokeSpec 根据Excel边框样式名称计算线宽（pt）、虚线模式与是否双线
// 入参: style Excel边框线型名称, scale 页面缩放因子
// 返回: float64 缩放后线宽磅值, []float64 虚线间隔模式, bool 是否为双线边框
func xlsxBorderStrokeSpec(style string, scale float64) (width float64, dash []float64, isDouble bool) {
	switch strings.ToLower(style) {
	case "hair":
		width = 0.45 * scale
	case "dotted":
		width = 0.75 * scale
		dash = []float64{width, width}
	case "dashdotdot":
		width = 0.75 * scale
		dash = []float64{3 * width, 1.5 * width, width, 1.5 * width, width, 1.5 * width}
	case "dashdot":
		width = 0.75 * scale
		dash = []float64{3 * width, 1.5 * width, width, 1.5 * width}
	case "dashed":
		width = 0.75 * scale
		dash = []float64{3 * width, 2 * width}
	case "thin":
		width = 0.75 * scale
	case "mediumdashdotdot":
		width = 1.5 * scale
		dash = []float64{3 * width, 1.5 * width, width, 1.5 * width, width, 1.5 * width}
	case "mediumdashdot":
		width = 1.5 * scale
		dash = []float64{3 * width, 1.5 * width, width, 1.5 * width}
	case "slantdashdot":
		width = 1.35 * scale
		dash = []float64{4.5 * width, 1.5 * width, 1.2 * width, 1.5 * width}
	case "mediumdashed":
		width = 1.5 * scale
		dash = []float64{3 * width, 2 * width}
	case "medium":
		width = 1.5 * scale
	case "thick":
		width = 2.25 * scale
	case "double":
		width = 0.55 * scale
		isDouble = true
	default:
		width = 0.75 * scale
	}
	if width < 0.3 {
		width = 0.3
	}
	return width, dash, isDouble
}

// xlsxHasAnyBorder 判断样式是否设置了任意一条可见四边或对角线边框
// 入参: st 单元格样式指针
// 返回: bool 是否存在可见边框
func xlsxHasAnyBorder(st *CellStyle) bool {
	if st == nil {
		return false
	}
	for i := 0; i < 4; i++ {
		if xlsxBorderPriority(st.Borders[i]) > 0 {
			return true
		}
	}
	if (st.DiagonalUp || st.DiagonalDown) && xlsxBorderPriority(st.Diagonal) > 0 {
		return true
	}
	return false
}

// xlsxHasAnyFill 判断样式是否设置了可见纯色、图案或渐变填充
// 入参: st 单元格样式指针
// 返回: bool 是否存在可见填充
func xlsxHasAnyFill(st *CellStyle) bool {
	if st == nil {
		return false
	}
	if st.GradientFill != nil && len(st.GradientFill.Stops) > 0 {
		return true
	}
	if st.FillPattern != "" && !strings.EqualFold(st.FillPattern, "none") {
		if strings.EqualFold(st.FillPattern, "solid") {
			return st.FillColor != nil && st.FillColor.A > 0
		}
		return true
	}
	return st.FillColor != nil && st.FillColor.A > 0
}

// xlsxToGrayscaleColor 将彩色颜色转换为黑白打印灰度颜色（背景去底为白或极浅灰，前景统一纯黑以确保深底白字可读）
// 入参: c 原始RGBA颜色, isBg 是否作为背景填充处理
// 返回: gfxgo.Color 转换后的灰度颜色
func xlsxToGrayscaleColor(c gfxgo.Color, isBg bool) gfxgo.Color {
	lum := 0.299*float64(c.R) + 0.587*float64(c.G) + 0.114*float64(c.B)
	if isBg {
		if lum > 0.35 {
			return gfxgo.Color{R: 1, G: 1, B: 1, A: c.A}
		}
		return gfxgo.Color{R: 0.90, G: 0.90, B: 0.90, A: c.A}
	}
	if c.A == 0 {
		return c
	}
	return gfxgo.Color{R: 0, G: 0, B: 0, A: c.A}
}

// xlsxWrapScaledElements 当页面缩放非1.0时将按未缩放原尺寸生成的元素包裹在平移+缩放SceneGroup内实现等比联动缩放
// 入参: elems 原尺寸坐标下生成的场景元素切片, dst 页面目标缩放后矩形, scale 页面缩放因子
// 返回: []SceneElement 包裹缩放变换组后的场景元素切片
func xlsxWrapScaledElements(elems []SceneElement, dst gfxgo.Rect, scale float64) []SceneElement {
	if len(elems) == 0 || scale <= 0 || math.Abs(scale-1.0) <= 1e-6 {
		return elems
	}
	mat := gfxgo.Translate(dst.Min.X, dst.Min.Y).Mul(gfxgo.Scale(scale, scale))
	out := make([]SceneElement, 0, len(elems)+2)
	out = append(out, SceneElement{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1, Matrix: mat}})
	out = append(out, elems...)
	out = append(out, SceneElement{Kind: SceneElementGroupPop})
	return out
}

// xlsxRoundHalfAway 按远离零的标准四舍五入规则将浮点数舍入至指定小数位
// 入参: v 原始浮点数值, dec 保留小数位数
// 返回: float64 舍入后的浮点数值
func xlsxRoundHalfAway(v float64, dec int) float64 {
	if dec < 0 || math.IsNaN(v) || math.IsInf(v, 0) {
		return v
	}
	pow := math.Pow10(dec)
	if math.IsInf(pow, 0) || pow == 0 {
		return v
	}
	return math.Round(v*pow) / pow
}

// xlsxIsVertRotatePunct 判断竖排文本下是否需要对指定标点或连接符执行顺时针90度旋转绘制
// 入参: r 待判断Unicode字符
// 返回: bool 是否需要顺时针90度旋转
func xlsxIsVertRotatePunct(r rune) bool {
	switch r {
	case '(', ')', '[', ']', '{', '}', '<', '>', '-', '_', '=', '~', ':', ';',
		'（', '）', '【', '】', '《', '》', '〈', '〉', '「', '」', '『', '』', '〔', '〕',
		'—', '–', '―', '…', '～', '：', '；':
		return true
	}
	return false
}

// xlsxMakeCellFillPaint 按单元格渐变、17种图案或纯色定义构造ScenePaint画刷
// 入参: rect 单元格填充矩形, grad 渐变填充定义, pattern 图案填充类型, fg 前景色指针, bg 背景色指针, bw 是否黑白打印模式
// 返回: ScenePaint 构造完成的场景画刷, bool 是否存在有效填充
func xlsxMakeCellFillPaint(rect gfxgo.Rect, grad *CellGradientFill, pattern string, fg, bg *gfxgo.Color, bw bool) (ScenePaint, bool) {
	if grad != nil && len(grad.Stops) > 0 {
		stops := make([]SceneGradientStop, len(grad.Stops))
		for i, st := range grad.Stops {
			c := st.Color
			if bw {
				c = xlsxToGrayscaleColor(c, true)
			}
			stops[i] = SceneGradientStop{Offset: clamp01(st.Position), Color: c}
		}
		if strings.EqualFold(grad.Type, "path") {
			f2r := [4]float64{clamp01(grad.Left), clamp01(grad.Top), clamp01(1.0 - grad.Right), clamp01(1.0 - grad.Bottom)}
			return PathGradientScenePaint(rect, f2r, "rect", stops), true
		}
		rad := grad.Degree * math.Pi / 180.0
		dx, dy := math.Cos(rad), math.Sin(rad)
		cx := (rect.Min.X + rect.Max.X) * 0.5
		cy := (rect.Min.Y + rect.Max.Y) * 0.5
		half := (math.Abs(dx)*rect.Width() + math.Abs(dy)*rect.Height()) * 0.5
		if half < 1e-6 {
			half = 1
		}
		start := gfxgo.Pt(cx-dx*half, cy-dy*half)
		end := gfxgo.Pt(cx+dx*half, cy+dy*half)
		return LinearScenePaint(start, end, stops), true
	}
	lowPat := strings.ToLower(strings.TrimSpace(pattern))
	if dmlPat, ok := xlsxPatternToDML[lowPat]; ok {
		fgClr := gfxgo.Black
		if fg != nil {
			fgClr = *fg
		}
		bgClr := gfxgo.White
		if bg != nil {
			bgClr = *bg
		}
		if bw {
			fgClr = xlsxToGrayscaleColor(fgClr, false)
			bgClr = gfxgo.White
		}
		return PatternScenePaint(dmlPat, fgClr, bgClr), true
	}
	if fg != nil && fg.A > 0 {
		c := *fg
		if bw {
			c = xlsxToGrayscaleColor(c, true)
		}
		return SolidScenePaint(c), true
	}
	return ScenePaint{Kind: ScenePaintNone}, false
}

// xlsxResolveCellFont 按单元格字体族与主题方案解析拉丁、东亚与复杂脚本三套字体族名
// 入参: family 显式字体族名, scheme 主题字体方案名, theme 主题配色与字体数据
// 返回: string 拉丁字体族名, string 东亚字体族名, string 复杂脚本字体族名
func xlsxResolveCellFont(family, scheme string, theme *themeData) (latin, ea, cs string) {
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	sch := strings.ToLower(strings.TrimSpace(scheme))
	if sch == "major" {
		latin = th.resolveThemeFontForLang("+mj-lt", "latin")
		ea = th.resolveThemeFontForLang("+mj-ea", "Hans")
		cs = th.resolveThemeFontForLang("+mj-cs", "cs")
	} else {
		latin = th.resolveThemeFontForLang("+mn-lt", "latin")
		ea = th.resolveThemeFontForLang("+mn-ea", "Hans")
		cs = th.resolveThemeFontForLang("+mn-cs", "cs")
	}
	if family != "" {
		if strings.HasPrefix(family, "+") {
			latin = th.resolveThemeFontForLang(family, "latin")
			ea = th.resolveThemeFontForLang(family, "Hans")
			cs = th.resolveThemeFontForLang(family, "cs")
		} else {
			latin = family
			if cjk := cjkFamilyForLatinFont(family); cjk != "" && ea == "" {
				ea = cjk
			} else if isCJKRune([]rune(family)[0]) || strings.Contains(strings.ToLower(family), "yahei") || strings.Contains(strings.ToLower(family), "simsun") || strings.Contains(strings.ToLower(family), "simhei") || strings.Contains(strings.ToLower(family), "fangsong") || strings.Contains(strings.ToLower(family), "kaiti") || strings.Contains(strings.ToLower(family), "dengxian") || strings.Contains(strings.ToLower(family), "noto sans sc") || strings.Contains(strings.ToLower(family), "pingfang") {
				ea = family
			}
		}
	}
	if latin == "" {
		latin = "Calibri"
	}
	if ea == "" {
		ea = latin
	}
	if cs == "" {
		cs = latin
	}
	return latin, ea, cs
}

// xlsxMapSymbolText 对Symbol/Wingdings/Webdings字族的码点应用标准Unicode映射
// 入参: family 字体族名称, text 原始文本内容
// 返回: string 映射后的Unicode文本
func xlsxMapSymbolText(family, text string) string {
	if !isSymbolFontFamily(family) {
		return text
	}
	var sb strings.Builder
	sb.Grow(len(text))
	for _, r := range text {
		sb.WriteRune(mapSymbolFontRune(family, r))
	}
	return sb.String()
}

// xlsxMakeImageEffects 根据黑白打印、灰度与VML亮度对比度参数构造SceneImageEffects（无任何特效时返回nil）
// 入参: bw 是否黑白打印, grayscale 是否灰度, gain 增益系数, hasGain 是否指定增益, blackLevel 黑电平亮度偏移, hasBlack 是否指定黑电平
// 返回: *SceneImageEffects 构造的图像色彩特效指针
func xlsxMakeImageEffects(bw, grayscale bool, gain float64, hasGain bool, blackLevel float64, hasBlack bool) *SceneImageEffects {
	if !bw && !grayscale && !hasGain && !hasBlack {
		return nil
	}
	eff := &SceneImageEffects{
		Grayscale: bw || grayscale,
	}
	if hasGain {
		eff.Contrast = gain - 1.0
	}
	if hasBlack {
		eff.Luminance = blackLevel
	}
	return eff
}

// xlsxApplyBWToSceneElements 递归为绘图与图表生成的场景元素施加黑白打印灰度化与图像Grayscale特效
// 入参: elems 待处理场景元素切片, bw 是否启用黑白打印模式
// 返回: []SceneElement 处理后的场景元素切片
func xlsxApplyBWToSceneElements(elems []SceneElement, bw bool) []SceneElement {
	if !bw || len(elems) == 0 {
		return elems
	}
	grayPaint := func(p ScenePaint, isBg bool) ScenePaint {
		switch p.Kind {
		case ScenePaintSolid:
			p.Color = xlsxToGrayscaleColor(p.Color, isBg)
		case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient, ScenePaintSweep:
			if len(p.Stops) > 0 {
				stops := make([]SceneGradientStop, len(p.Stops))
				for i, st := range p.Stops {
					st.Color = xlsxToGrayscaleColor(st.Color, isBg)
					stops[i] = st
				}
				p.Stops = stops
			}
		case ScenePaintPattern:
			p.Color = xlsxToGrayscaleColor(p.Color, false)
			p.BgColor = xlsxToGrayscaleColor(p.BgColor, true)
		}
		return p
	}
	for i := range elems {
		el := &elems[i]
		switch el.Kind {
		case SceneElementImage:
			if el.Image != nil {
				if el.Image.ImageEffects == nil {
					el.Image.ImageEffects = &SceneImageEffects{Grayscale: true}
				} else {
					cp := *el.Image.ImageEffects
					cp.Grayscale = true
					el.Image.ImageEffects = &cp
				}
			}
		case SceneElementPath:
			if el.Path != nil {
				el.Path.Fill = grayPaint(el.Path.Fill, true)
				if el.Path.Stroke != nil {
					stCp := *el.Path.Stroke
					stCp.Paint = grayPaint(stCp.Paint, false)
					el.Path.Stroke = &stCp
				}
			}
		case SceneElementText:
			if el.Text != nil {
				el.Text.Color = xlsxToGrayscaleColor(el.Text.Color, false)
				if el.Text.Fill != nil {
					fp := grayPaint(*el.Text.Fill, false)
					el.Text.Fill = &fp
				}
				if el.Text.Stroke != nil {
					stCp := *el.Text.Stroke
					stCp.Paint = grayPaint(stCp.Paint, false)
					el.Text.Stroke = &stCp
				}
			}
		}
	}
	return elems
}

// xlsxMeasureScriptText 按脚本切分并合并同字族运行后累计计算混排文本总宽度
// 入参: fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, text 待测量文本
// 返回: float64 混排文本总宽度（单位pt）
func xlsxMeasureScriptText(fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize float64, text string) float64 {
	return xlsxMeasureScriptTextOT(fonts, latin, ea, cs, bold, italic, fontSize, text, nil, "")
}

// xlsxMeasureScriptTextOT 支持OpenType特性与语言locl标签的多脚本混排文本总宽度测量
// 入参: fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, text 待测量文本, ot OpenType高级排版特性, lang 语言标签
// 返回: float64 混排文本总宽度（单位pt）
func xlsxMeasureScriptTextOT(fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize float64, text string, ot *OpenTypeFeatures, lang string) float64 {
	if text == "" {
		return 0
	}
	useOT := ot != nil || strings.TrimSpace(lang) != ""
	measureRun := func(fam, seg string) float64 {
		mapped := xlsxMapSymbolText(fam, seg)
		if useOT {
			return fonts.measureTextWidthWithOpenTypeOpts(fam, 0, bold, italic, fontSize, mapped, ot, lang, false)
		}
		return fonts.measureText(fam, bold, italic, fontSize, mapped)
	}
	if latin == ea && ea == cs {
		return measureRun(latin, text)
	}
	runs := splitTextByScript(text, latin, ea, cs)
	total := 0.0
	for i := 0; i < len(runs); {
		fam := runs[i].Family
		j := i + 1
		if j < len(runs) && runs[j].Family == fam {
			var sb strings.Builder
			sb.WriteString(runs[i].Text)
			for j < len(runs) && runs[j].Family == fam {
				sb.WriteString(runs[j].Text)
				j++
			}
			total += measureRun(fam, sb.String())
		} else {
			total += measureRun(fam, runs[i].Text)
		}
		i = j
	}
	return total
}

// xlsxBuildSceneTextOT 构造支持OpenType特性与语言locl塑形的单个SceneText图元
// 入参: fonts 字体目录, x 起始横坐标, y 顶边纵坐标, fontSize 字号磅值, fam 字体族名, bold 是否加粗, italic 是否斜体, color 文本颜色, text 映射后文本, rtl 是否从右向左, ot OpenType特性, lang 语言标签
// 返回: *SceneText 构造完成的场景文本图元
func xlsxBuildSceneTextOT(fonts *fontCatalog, x, y, fontSize float64, fam string, bold, italic bool, color gfxgo.Color, text string, rtl bool, ot *OpenTypeFeatures, lang string) *SceneText {
	if ot == nil && strings.TrimSpace(lang) == "" && !rtl {
		return buildSceneText(fonts, x, y, fontSize, fam, bold, italic, color, text)
	}
	asc, desc, _ := fonts.lineMetricsWithWeight(fam, 0, bold, italic, fontSize)
	pgs, totalW := fonts.measureRunesWithOpenTypeOpts(fam, 0, bold, italic, fontSize, text, rtl, ot, lang, false)
	glyphs := make([]SceneGlyph, len(pgs))
	for i, pg := range pgs {
		glyphs[i] = buildSceneGlyphWithWeight(fonts, pg, 0, fam, 0, bold, italic)
	}
	return &SceneText{
		X:          x,
		Y:          y,
		Width:      totalW,
		Height:     asc + desc,
		FontSize:   fontSize,
		Baseline:   y + asc,
		FontFamily: fam,
		Bold:       bold,
		Italic:     italic,
		Color:      color,
		Text:       text,
		Lang:       lang,
		Glyphs:     glyphs,
		Matrix:     gfxgo.Identity(),
		OpenType:   cloneOpenTypeFeaturesPtr(ot),
	}
}

// xlsxBuildScriptTexts 按脚本切分并合并相邻同字族运行后构造连续水平推进的SceneText列表
// 入参: fonts 字体目录, x 起始横坐标, y 基线纵坐标, fontSize 字号磅值, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, color 文本颜色, text 原始文本
// 返回: []*SceneText 按水平推进排列的场景文本切片
func xlsxBuildScriptTexts(fonts *fontCatalog, x, y, fontSize float64, latin, ea, cs string, bold, italic bool, color gfxgo.Color, text string) []*SceneText {
	return xlsxBuildScriptTextsOT(fonts, x, y, fontSize, latin, ea, cs, bold, italic, color, text, nil, "")
}

// xlsxBuildScriptTextsOT 支持OpenType特性与语言locl的多脚本混排SceneText列表构造
// 入参: fonts 字体目录, x 起始横坐标, y 顶边纵坐标, fontSize 字号磅值, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, color 文本颜色, text 原始文本, ot OpenType特性, lang 语言标签
// 返回: []*SceneText 按水平推进排列的场景文本切片
func xlsxBuildScriptTextsOT(fonts *fontCatalog, x, y, fontSize float64, latin, ea, cs string, bold, italic bool, color gfxgo.Color, text string, ot *OpenTypeFeatures, lang string) []*SceneText {
	if text == "" {
		return nil
	}
	if latin == ea && ea == cs {
		st := xlsxBuildSceneTextOT(fonts, x, y, fontSize, latin, bold, italic, color, xlsxMapSymbolText(latin, text), false, ot, lang)
		return []*SceneText{st}
	}
	runs := splitTextByScript(text, latin, ea, cs)
	out := make([]*SceneText, 0, len(runs))
	curX := x
	for i := 0; i < len(runs); {
		fam := runs[i].Family
		segTxt := runs[i].Text
		j := i + 1
		if j < len(runs) && runs[j].Family == fam {
			var sb strings.Builder
			sb.WriteString(segTxt)
			for j < len(runs) && runs[j].Family == fam {
				sb.WriteString(runs[j].Text)
				j++
			}
			segTxt = sb.String()
		}
		mapped := xlsxMapSymbolText(fam, segTxt)
		st := xlsxBuildSceneTextOT(fonts, curX, y, fontSize, fam, bold, italic, color, mapped, false, ot, lang)
		out = append(out, st)
		curX += st.Width
		i = j
	}
	return out
}

// xlsxDetectFirstStrongRTL 按UAX #9首强字符规则检测文本自然段落方向是否为RTL
// 入参: text 待检测逻辑顺序文本
// 返回: bool 首强字符是否为RTL, bool 是否检测到强方向字符
func xlsxDetectFirstStrongRTL(text string) (bool, bool) {
	for _, r := range text {
		bt := classifyBiDiRune(r)
		if bt == bidiR || bt == bidiAL {
			return true, true
		}
		if bt == bidiL {
			return false, true
		}
	}
	return false, false
}

// xlsxMeasureBiDiScriptText 经统一UAX #9分向与OpenType GSUB/GPOS塑形管线计算双向混排文本总宽度
// 入参: fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, text 待测量文本, paragraphRTL 段落是否从右向左排版
// 返回: float64 双向塑形后的文本总宽度（单位pt）
func xlsxMeasureBiDiScriptText(fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize float64, text string, paragraphRTL bool) float64 {
	return xlsxMeasureBiDiScriptTextOT(fonts, latin, ea, cs, bold, italic, fontSize, text, paragraphRTL, nil, "")
}

// xlsxMeasureBiDiScriptTextOT 支持OpenType特性与语言locl标签的双向混排文本总宽度测量
// 入参: fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, text 待测量文本, paragraphRTL 段落是否从右向左排版, ot OpenType特性, lang 语言标签
// 返回: float64 双向塑形后的文本总宽度（单位pt）
func xlsxMeasureBiDiScriptTextOT(fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize float64, text string, paragraphRTL bool, ot *OpenTypeFeatures, lang string) float64 {
	if text == "" {
		return 0
	}
	if !paragraphRTL && !containsRTLRune(text) {
		return xlsxMeasureScriptTextOT(fonts, latin, ea, cs, bold, italic, fontSize, text, ot, lang)
	}
	useOT := ot != nil || strings.TrimSpace(lang) != ""
	if latin == ea && ea == cs && !useOT {
		_, totalW := fonts.shapeBiDiTextRuns(latin, 0, bold, italic, fontSize, xlsxMapSymbolText(latin, text), paragraphRTL)
		return totalW
	}
	spans := reorderBidiRuns([]string{text}, []bool{paragraphRTL}, paragraphRTL)
	total := 0.0
	for _, sp := range spans {
		sub := text[sp.start:sp.end]
		if sub == "" {
			continue
		}
		if sp.rtl {
			_, w := fonts.measureRunesWithOpenTypeOpts(cs, 0, bold, italic, fontSize, sub, true, ot, lang, false)
			total += w
		} else {
			total += xlsxMeasureScriptTextOT(fonts, latin, ea, cs, bold, italic, fontSize, sub, ot, lang)
		}
	}
	return total
}

// xlsxBuildBiDiScriptTexts 经统一UAX #9分向与OpenType GSUB/GPOS塑形管线构造视觉顺序SceneText列表
// 入参: fonts 字体目录, x 起始横坐标, y 基线纵坐标, fontSize 字号磅值, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, color 文本颜色, text 原始逻辑顺序文本, paragraphRTL 段落是否从右向左排版
// 返回: []*SceneText 视觉顺序排列的场景文本切片
func xlsxBuildBiDiScriptTexts(fonts *fontCatalog, x, y, fontSize float64, latin, ea, cs string, bold, italic bool, color gfxgo.Color, text string, paragraphRTL bool) []*SceneText {
	return xlsxBuildBiDiScriptTextsOT(fonts, x, y, fontSize, latin, ea, cs, bold, italic, color, text, paragraphRTL, nil, "")
}

// xlsxBuildBiDiScriptTextsOT 支持OpenType特性与语言locl标签的双向混排视觉顺序SceneText列表构造
// 入参: fonts 字体目录, x 起始横坐标, y 顶边纵坐标, fontSize 字号磅值, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, color 文本颜色, text 原始逻辑顺序文本, paragraphRTL 段落是否从右向左排版, ot OpenType特性, lang 语言标签
// 返回: []*SceneText 视觉顺序排列的场景文本切片
func xlsxBuildBiDiScriptTextsOT(fonts *fontCatalog, x, y, fontSize float64, latin, ea, cs string, bold, italic bool, color gfxgo.Color, text string, paragraphRTL bool, ot *OpenTypeFeatures, lang string) []*SceneText {
	if text == "" {
		return nil
	}
	if !paragraphRTL && !containsRTLRune(text) {
		return xlsxBuildScriptTextsOT(fonts, x, y, fontSize, latin, ea, cs, bold, italic, color, text, ot, lang)
	}
	useOT := ot != nil || strings.TrimSpace(lang) != ""
	if latin == ea && ea == cs && !useOT {
		st := buildBiDiSceneText(fonts, x, y, fontSize, latin, 0, bold, italic, color, xlsxMapSymbolText(latin, text), paragraphRTL)
		return []*SceneText{st}
	}
	spans := reorderBidiRuns([]string{text}, []bool{paragraphRTL}, paragraphRTL)
	out := make([]*SceneText, 0, len(spans))
	curX := x
	for _, sp := range spans {
		sub := text[sp.start:sp.end]
		if sub == "" {
			continue
		}
		if sp.rtl {
			st := xlsxBuildSceneTextOT(fonts, curX, y, fontSize, cs, bold, italic, color, sub, true, ot, lang)
			out = append(out, st)
			curX += st.Width
		} else {
			segs := xlsxBuildScriptTextsOT(fonts, curX, y, fontSize, latin, ea, cs, bold, italic, color, sub, ot, lang)
			for _, st := range segs {
				out = append(out, st)
				curX += st.Width
			}
		}
	}
	return out
}

// xlsxApplyAccountingChunks 按数字或文本格式中的多个*X重复填充与_X参照字符真实宽度计算精确像素对齐文本片段与总宽度
// 入参: fv 完整格式化结果, fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, availW 单元格可用排版宽度
// 返回: []xlsxAccountingChunk 带精确水平偏移的文本片段切片, float64 排布后的总宽度pt
func xlsxApplyAccountingChunks(fv xlsxFormattedValue, fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize, availW float64) ([]xlsxAccountingChunk, float64) {
	return xlsxApplyAccountingChunksOT(fv, fonts, latin, ea, cs, bold, italic, fontSize, availW, false, nil, "")
}

// xlsxApplyAccountingChunksOT 按OpenType特性与BiDi塑形真实宽度计算*X重复填充与_X参照字符对齐片段与总宽度
// 入参: fv 完整格式化结果, fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, availW 单元格可用排版宽度, paraRTL 段落是否RTL, ot OpenType特性, lang 语言标签
// 返回: []xlsxAccountingChunk 带精确水平偏移的文本片段切片, float64 排布后的总宽度pt
func xlsxApplyAccountingChunksOT(fv xlsxFormattedValue, fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize, availW float64, paraRTL bool, ot *OpenTypeFeatures, lang string) ([]xlsxAccountingChunk, float64) {
	measurePiece := func(s string) float64 {
		return xlsxMeasureBiDiScriptTextOT(fonts, latin, ea, cs, bold, italic, fontSize, s, paraRTL, ot, lang)
	}
	txt := fv.text
	fills := fv.fills
	if len(fills) == 0 && fv.fillPos >= 0 && fv.fillChar != 0 {
		fills = []xlsxNumFillSlot{{pos: fv.fillPos, ch: fv.fillChar}}
	}
	if len(fv.pads) == 0 && len(fills) == 0 {
		w := measurePiece(txt)
		return []xlsxAccountingChunk{{text: txt, xOff: 0}}, w
	}
	padByPos := make(map[int]rune, len(fv.pads))
	for _, pd := range fv.pads {
		if pd.pos >= 0 && pd.pos < len(txt) && txt[pd.pos] == ' ' {
			padByPos[pd.pos] = pd.ch
		}
	}
	fillsByPos := make(map[int][]rune, len(fills))
	for _, fl := range fills {
		if fl.pos >= 0 && fl.pos <= len(txt) && fl.ch != 0 {
			fillsByPos[fl.pos] = append(fillsByPos[fl.pos], fl.ch)
		}
	}
	type piece struct {
		isFill   bool
		fillChar rune
		isPad    bool
		text     string
		padW     float64
	}
	var pieces []piece
	start := 0
	nFillSlots := 0
	flushLit := func(end int) {
		if end > start {
			pieces = append(pieces, piece{text: txt[start:end]})
		}
	}
	for i := 0; i <= len(txt); i++ {
		if fls, ok := fillsByPos[i]; ok {
			flushLit(i)
			for _, ch := range fls {
				pieces = append(pieces, piece{isFill: true, fillChar: ch})
				nFillSlots++
			}
			start = i
		}
		if i < len(txt) {
			if ch, ok := padByPos[i]; ok {
				flushLit(i)
				pw := measurePiece(string(ch))
				pieces = append(pieces, piece{isPad: true, padW: pw})
				start = i + 1
			}
		}
	}
	flushLit(len(txt))
	baseW := 0.0
	pieceW := make([]float64, len(pieces))
	for i, pc := range pieces {
		if pc.isPad {
			pieceW[i] = pc.padW
			baseW += pc.padW
		} else if !pc.isFill && pc.text != "" {
			w := measurePiece(pc.text)
			pieceW[i] = w
			baseW += w
		}
	}
	remPerFill := 0.0
	if availW > baseW && nFillSlots > 0 {
		remPerFill = (availW - baseW) / float64(nFillSlots)
	}
	var out []xlsxAccountingChunk
	curX := 0.0
	for i, pc := range pieces {
		if pc.isPad {
			curX += pc.padW
			continue
		}
		if pc.isFill {
			if remPerFill > 0 {
				if pc.fillChar != ' ' {
					chStr := string(pc.fillChar)
					chW := measurePiece(chStr)
					if chW > 0.1 {
						rep := int(math.Floor(remPerFill / chW))
						if rep > 256 {
							rep = 256
						}
						if rep > 0 {
							repStr := strings.Repeat(chStr, rep)
							fillW := float64(rep) * chW
							out = append(out, xlsxAccountingChunk{text: repStr, xOff: curX + (remPerFill-fillW)*0.5})
						}
					}
				}
				curX += remPerFill
			}
			continue
		}
		if pc.text != "" {
			out = append(out, xlsxAccountingChunk{text: pc.text, xOff: curX})
			curX += pieceW[i]
		}
	}
	return out, curX
}

// xlsxWrapScriptText 按多脚本字族度量、UAX #14分词、CJK避头尾禁则与单元格可用宽度执行精准中英文自动折行
// 入参: fonts 字体目录, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值, text 待折行文本, maxWidth 行最大可用宽度, wrap 是否启用自动折行
// 返回: []string 折行后的文本行切片
func xlsxWrapScriptText(fonts *fontCatalog, latin, ea, cs string, bold, italic bool, fontSize float64, text string, maxWidth float64, wrap bool) []string {
	if text == "" {
		return nil
	}
	rawLines := strings.Split(strings.ReplaceAll(strings.ReplaceAll(text, "\r\n", "\n"), "\r", "\n"), "\n")
	if !wrap || maxWidth <= 0 {
		return rawLines
	}
	var out []string
	for _, line := range rawLines {
		if line == "" {
			out = append(out, "")
			continue
		}
		if xlsxMeasureScriptText(fonts, latin, ea, cs, bold, italic, fontSize, line) <= maxWidth {
			out = append(out, line)
			continue
		}
		tokens := splitLineBreakTokens(line)
		var curTokens []string
		curW := 0.0
		flushCur := func() {
			seg := strings.TrimRight(strings.Join(curTokens, ""), " ")
			out = append(out, seg)
			curTokens = curTokens[:0]
			curW = 0
		}
		i := 0
		for i < len(tokens) {
			tok := tokens[i]
			if len(curTokens) == 0 && tok == " " && i < len(tokens)-1 {
				i++
				continue
			}
			tw := xlsxMeasureScriptText(fonts, latin, ea, cs, bold, italic, fontSize, tok)
			if len(curTokens) > 0 && curW+tw > maxWidth+0.01 {
				firstR, _ := utf8.DecodeRuneInString(tok)
				if isKinsokuLineStartForbidden(firstR) {
					if len(curTokens) > 1 {
						lastTok := curTokens[len(curTokens)-1]
						lastR, _ := utf8.DecodeLastRuneInString(lastTok)
						if !unicode.IsSpace(lastR) {
							curTokens = curTokens[:len(curTokens)-1]
							flushCur()
							curTokens = append(curTokens, lastTok)
							curW = xlsxMeasureScriptText(fonts, latin, ea, cs, bold, italic, fontSize, lastTok)
							if curW+tw <= maxWidth+0.01 {
								curTokens = append(curTokens, tok)
								curW += tw
								i++
								continue
							}
						}
					} else {
						curTokens = append(curTokens, tok)
						flushCur()
						i++
						continue
					}
				}
				if len(curTokens) > 1 {
					lastTok := curTokens[len(curTokens)-1]
					lastR, _ := utf8.DecodeLastRuneInString(lastTok)
					if isKinsokuLineEndForbidden(lastR) {
						curTokens = curTokens[:len(curTokens)-1]
						flushCur()
						curTokens = append(curTokens, lastTok)
						curW = xlsxMeasureScriptText(fonts, latin, ea, cs, bold, italic, fontSize, lastTok)
						continue
					}
				}
				flushCur()
				continue
			}
			if len(curTokens) == 0 && tw > maxWidth+0.01 {
				clusters := splitGraphemeClusters(tok)
				if len(clusters) > 1 {
					var part strings.Builder
					partW := 0.0
					for _, cl := range clusters {
						cw := xlsxMeasureScriptText(fonts, latin, ea, cs, bold, italic, fontSize, cl)
						if part.Len() > 0 && partW+cw > maxWidth+0.01 {
							out = append(out, strings.TrimRight(part.String(), " "))
							part.Reset()
							partW = 0
						}
						part.WriteString(cl)
						partW += cw
					}
					if part.Len() > 0 {
						curTokens = append(curTokens, part.String())
						curW = partW
					}
					i++
					continue
				}
			}
			curTokens = append(curTokens, tok)
			curW += tw
			i++
		}
		if len(curTokens) > 0 {
			flushCur()
		}
	}
	return out
}

// xlsxLayoutRichRuns 将多段富文本CellRichRun按单元格宽度、分词与避头尾禁则折行并计算每行几何与基线度量
// 入参: fonts 字体目录, theme 文档主题数据, runs 富文本片段切片, baseStyle 单元格基础样式, defLatin 默认拉丁字体, defEA 默认东亚字体, defCS 默认复杂脚本字体, baseFontSize 基础字号磅值, baseColor 基础文本颜色, maxWidth 行最大可用宽度, wrap 是否启用自动折行
// 返回: []xlsxRichLine 折行与度量完成的富文本行切片
func xlsxLayoutRichRuns(fonts *fontCatalog, theme *themeData, runs []CellRichRun, baseStyle *CellStyle, defLatin, defEA, defCS string, baseFontSize float64, baseColor gfxgo.Color, maxWidth float64, wrap bool) []xlsxRichLine {
	if len(runs) == 0 {
		return nil
	}
	var lines []xlsxRichLine
	curLine := xlsxRichLine{}
	flushLine := func() {
		if curLine.height <= 0 {
			curLine.height = baseFontSize * 1.2
			curLine.ascent = baseFontSize * 0.85
			curLine.descent = baseFontSize * 0.25
		}
		lines = append(lines, curLine)
		curLine = xlsxRichLine{}
	}
	appendSeg := func(seg xlsxRichSeg) {
		if len(curLine.segs) > 0 {
			last := &curLine.segs[len(curLine.segs)-1]
			if last.latinFamily == seg.latinFamily && last.eaFamily == seg.eaFamily && last.fontSize == seg.fontSize && last.bold == seg.bold && last.italic == seg.italic && last.underline == seg.underline && last.underlineStyle == seg.underlineStyle && last.strikeout == seg.strikeout && last.vertAlign == seg.vertAlign && last.color == seg.color {
				last.text += seg.text
				last.width += seg.width
				curLine.width += seg.width
				return
			}
		}
		curLine.segs = append(curLine.segs, seg)
		curLine.width += seg.width
		effAsc := seg.ascent
		effDesc := seg.descent
		if seg.vertAlign == "superscript" {
			effAsc += seg.fontSize * 0.45
		} else if seg.vertAlign == "subscript" {
			effDesc += seg.fontSize * 0.28
		}
		if effAsc > curLine.ascent {
			curLine.ascent = effAsc
		}
		if effDesc > curLine.descent {
			curLine.descent = effDesc
		}
		lh := math.Max(curLine.ascent+curLine.descent+seg.fontSize*0.15, seg.fontSize*1.2)
		if lh > curLine.height {
			curLine.height = lh
		}
	}
	for _, r := range runs {
		txt := strings.ReplaceAll(strings.ReplaceAll(r.Text, "\r\n", "\n"), "\r", "\n")
		lat, ea, cs := defLatin, defEA, defCS
		if r.FontFamily != "" || r.FontScheme != "" {
			lat, ea, cs = xlsxResolveCellFont(r.FontFamily, r.FontScheme, theme)
		}
		fs := r.FontSize
		if fs <= 0 {
			fs = baseFontSize
		}
		va := strings.ToLower(strings.TrimSpace(r.VertAlign))
		if va == "" && baseStyle != nil {
			va = strings.ToLower(strings.TrimSpace(baseStyle.VertAlign))
		}
		drawFS := fs
		if va == "superscript" || va == "subscript" {
			drawFS = fs * 0.65
		}
		bold := r.Bold
		italic := r.Italic
		und := r.Underline
		undStyle := r.UnderlineStyle
		strike := r.Strikeout
		if r.inheritBase && baseStyle != nil {
			bold = baseStyle.Bold
			italic = baseStyle.Italic
			und = baseStyle.Underline
			undStyle = baseStyle.UnderlineStyle
			strike = baseStyle.Strikeout
		}
		clr := baseColor
		if r.Color != nil {
			clr = *r.Color
		}
		asc, desc, _ := xlsxCellLineMetrics(fonts, lat, ea, bold, italic, drawFS)
		parts := strings.Split(txt, "\n")
		for pi, part := range parts {
			if pi > 0 {
				flushLine()
			}
			if part == "" {
				continue
			}
			if !wrap || maxWidth <= 0 {
				w := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, drawFS, part)
				appendSeg(xlsxRichSeg{
					text: part, latinFamily: lat, eaFamily: ea, csFamily: cs, fontSize: drawFS,
					bold: bold, italic: italic, underline: und, underlineStyle: undStyle,
					strikeout: strike, vertAlign: va, color: clr, width: w, ascent: asc, descent: desc,
				})
				continue
			}
			tokens := splitLineBreakTokens(part)
			for ti := 0; ti < len(tokens); {
				tok := tokens[ti]
				if curLine.width == 0 && tok == " " && ti < len(tokens)-1 {
					ti++
					continue
				}
				tw := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, drawFS, tok)
				if curLine.width > 0 && curLine.width+tw > maxWidth+0.01 {
					firstR, _ := utf8.DecodeRuneInString(tok)
					if isKinsokuLineStartForbidden(firstR) && curLine.width+tw <= maxWidth+drawFS*0.6 {
						appendSeg(xlsxRichSeg{
							text: tok, latinFamily: lat, eaFamily: ea, csFamily: cs, fontSize: drawFS,
							bold: bold, italic: italic, underline: und, underlineStyle: undStyle,
							strikeout: strike, vertAlign: va, color: clr, width: tw, ascent: asc, descent: desc,
						})
						flushLine()
						ti++
						continue
					}
					flushLine()
					continue
				}
				if curLine.width == 0 && tw > maxWidth+0.01 {
					clusters := splitGraphemeClusters(tok)
					if len(clusters) > 1 {
						var segBuf strings.Builder
						segW := 0.0
						for _, cl := range clusters {
							cw := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, drawFS, cl)
							if segBuf.Len() > 0 && segW+cw > maxWidth+0.01 {
								appendSeg(xlsxRichSeg{
									text: segBuf.String(), latinFamily: lat, eaFamily: ea, csFamily: cs, fontSize: drawFS,
									bold: bold, italic: italic, underline: und, underlineStyle: undStyle,
									strikeout: strike, vertAlign: va, color: clr, width: segW, ascent: asc, descent: desc,
								})
								flushLine()
								segBuf.Reset()
								segW = 0
							}
							segBuf.WriteString(cl)
							segW += cw
						}
						if segBuf.Len() > 0 {
							appendSeg(xlsxRichSeg{
								text: segBuf.String(), latinFamily: lat, eaFamily: ea, csFamily: cs, fontSize: drawFS,
								bold: bold, italic: italic, underline: und, underlineStyle: undStyle,
								strikeout: strike, vertAlign: va, color: clr, width: segW, ascent: asc, descent: desc,
							})
						}
						ti++
						continue
					}
				}
				appendSeg(xlsxRichSeg{
					text: tok, latinFamily: lat, eaFamily: ea, csFamily: cs, fontSize: drawFS,
					bold: bold, italic: italic, underline: und, underlineStyle: undStyle,
					strikeout: strike, vertAlign: va, color: clr, width: tw, ascent: asc, descent: desc,
				})
				ti++
			}
		}
	}
	if len(curLine.segs) > 0 || len(lines) == 0 {
		flushLine()
	}
	return lines
}

// xlsxNormalizeHFSlotID 将VML页眉页脚图形ID规范化为大写标准槽位标识（如LH、CHFIRST、RFEVEN）
// 入参: id 原始VML图形标识
// 返回: string 规范化大写槽位键
func xlsxNormalizeHFSlotID(id string) string {
	s := strings.ToUpper(strings.TrimSpace(id))
	s = strings.ReplaceAll(s, "_", "")
	s = strings.ReplaceAll(s, "-", "")
	return s
}

// xlsxHFSlotKey 根据页眉/页脚、页型（空/EVEN/FIRST）与区段（0左1中2右）生成标准&G图片槽位键
// 入参: isHeader 是否为页眉, pageKind 页型标识（空/EVEN/FIRST）, zone 水平区段索引（0左1中2右）
// 返回: string 标准&G图片槽位键
func xlsxHFSlotKey(isHeader bool, pageKind string, zone int) string {
	zPrefix := "C"
	switch zone {
	case 0:
		zPrefix = "L"
	case 2:
		zPrefix = "R"
	}
	hfMark := "F"
	if isHeader {
		hfMark = "H"
	}
	return zPrefix + hfMark + pageKind
}

// xlsxParseLegacyDrawingHF 解析<legacyDrawingHF>关联的VML部件及其引用的页眉页脚&G图片媒体
// 入参: pkg 只读OPC容器包, vmlPath 页眉页脚VML部件路径
// 返回: map[string]SheetHeaderFooterImage 按槽位键映射的页眉页脚图片表
func xlsxParseLegacyDrawingHF(pkg *opcPackage, vmlPath string) map[string]SheetHeaderFooterImage {
	if pkg == nil || vmlPath == "" {
		return nil
	}
	raw, err := pkg.readPart(vmlPath)
	if err != nil || len(raw) == 0 {
		return nil
	}
	node := parseVMLDocument(raw)
	if node == nil || len(node.Shapes) == 0 {
		return nil
	}
	out := make(map[string]SheetHeaderFooterImage)
	for _, sh := range node.Shapes {
		slot := xlsxNormalizeHFSlotID(sh.ID)
		if slot == "" {
			slot = xlsxNormalizeHFSlotID(sh.Name)
		}
		if slot == "" {
			continue
		}
		rid := ""
		if sh.ImageData != nil {
			rid = sh.ImageData.RID
		}
		if rid == "" {
			rid = sh.Fill.RID
		}
		if rid == "" {
			continue
		}
		target, ok := pkg.resolveRel(vmlPath, rid)
		if !ok {
			continue
		}
		imgBytes, rerr := pkg.readPart(target)
		if rerr != nil || len(imgBytes) == 0 {
			continue
		}
		fmtName := baseimg.Detect(imgBytes)
		if fmtName == "" {
			fmtName = "png"
		}
		w, h := sh.Style.Width, sh.Style.Height
		if w <= 0 || h <= 0 {
			if cfg, _, cerr := baseimg.DecodeConfig(imgBytes); cerr == nil && cfg.Width > 0 && cfg.Height > 0 {
				if w <= 0 {
					w = float64(cfg.Width) * 72.0 / 96.0
				}
				if h <= 0 {
					h = float64(cfg.Height) * 72.0 / 96.0
				}
			}
		}
		if w <= 0 {
			w = 48.0
		}
		if h <= 0 {
			h = 24.0
		}
		hfImg := SheetHeaderFooterImage{
			ID:     slot,
			Data:   imgBytes,
			Format: fmtName,
			Width:  w,
			Height: h,
		}
		if sh.ImageData != nil {
			if sh.ImageData.CropLeft != 0 || sh.ImageData.CropTop != 0 || sh.ImageData.CropRight != 0 || sh.ImageData.CropBottom != 0 {
				x0, y0 := sh.ImageData.CropLeft, sh.ImageData.CropTop
				x1, y1 := 1.0-sh.ImageData.CropRight, 1.0-sh.ImageData.CropBottom
				if x1 > x0 && y1 > y0 {
					hfImg.Crop = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
				}
			}
			hfImg.Grayscale = sh.ImageData.Grayscale
			hfImg.Gain = sh.ImageData.Gain
			hfImg.HasGain = sh.ImageData.HasGain
			hfImg.BlackLevel = sh.ImageData.BlackLevel
			hfImg.HasBlack = sh.ImageData.HasBlack
		}
		out[slot] = hfImg
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// xlsxParseHeaderFooterThemeColor 解析页眉页脚&KTT+NNN或&KTT-NNN主题色编码并施加tint明暗修饰
// 入参: spec 主题色编码串, theme 主题配色数据
// 返回: gfxgo.Color 解析后的颜色值, bool 是否解析成功
func xlsxParseHeaderFooterThemeColor(spec string, theme *themeData) (gfxgo.Color, bool) {
	if len(spec) != 6 || (spec[2] != '+' && spec[2] != '-') {
		return gfxgo.Color{}, false
	}
	tIdx, err1 := strconv.Atoi(spec[0:2])
	tintVal, err2 := strconv.Atoi(spec[3:6])
	if err1 != nil || err2 != nil || tIdx < 0 || tIdx >= len(xlsxThemeSlots) {
		return gfxgo.Color{}, false
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	base, ok := th.Colors[xlsxThemeSlots[tIdx]]
	if !ok {
		return gfxgo.Color{}, false
	}
	tint := float64(tintVal) / 100.0
	if spec[2] == '-' {
		tint = -tint
	}
	return xlsxApplyTint(base, tint), true
}

// xlsxFormatHFDateTime 按显式格式或区域标识格式化页眉页脚&D日期与&T时间文本
// 入参: now 当前时间, isDate 是否为日期（false为时间）, locale 区域标识, explicitFmt 显式Go时间格式串
// 返回: string 格式化后的日期或时间字符串
func xlsxFormatHFDateTime(now time.Time, isDate bool, locale, explicitFmt string) string {
	if explicitFmt != "" {
		return now.Format(explicitFmt)
	}
	low := strings.ToLower(strings.TrimSpace(strings.ReplaceAll(locale, "_", "-")))
	if isDate {
		switch {
		case low == "":
			return now.Format("2006-01-02")
		case strings.HasPrefix(low, "zh"):
			return now.Format("2006/1/2")
		case strings.HasPrefix(low, "ja"):
			return now.Format("2006/01/02")
		case low == "en-us":
			return now.Format("1/2/2006")
		case strings.HasPrefix(low, "de") || strings.HasPrefix(low, "ru"):
			return now.Format("02.01.2006")
		case strings.HasPrefix(low, "en-") || strings.HasPrefix(low, "fr") || strings.HasPrefix(low, "es") || strings.HasPrefix(low, "it"):
			return now.Format("02/01/2006")
		default:
			return now.Format("2006-01-02")
		}
	}
	if low == "en-us" {
		return now.Format("3:04:05 PM")
	}
	return now.Format("15:04:05")
}

// xlsxParseHeaderFooter 解析Excel页眉页脚格式化字符串（含&L/&C/&R分区、区域化&D/&T、&P/&N含空格偏移、防吞数字字号及&K颜色主题字）
// 入参: raw 原始页眉页脚格式串, pageNum 当前1基页码, totalPages 文档总页数, sheetName 工作表名称, docTitle 文档文件名路径, defFont 默认字体族名, defFontSize 默认字号磅值, theme 主题配色数据, clock 确定性时钟函数, locale 区域标识, dateFmt 日期格式, timeFmt 时间格式
// 返回: [3][]xlsxHeaderFooterSpan 左中右三区的富文本与图片片段数组
func xlsxParseHeaderFooter(raw string, pageNum, totalPages int, sheetName, docTitle, defFont string, defFontSize float64, theme *themeData, clock func() time.Time, locale, dateFmt, timeFmt string) [3][]xlsxHeaderFooterSpan {
	var zones [3][]xlsxHeaderFooterSpan
	if raw == "" {
		return zones
	}
	if defFontSize <= 0 {
		defFontSize = xlsxDefaultFontSizePt
	}
	curZone := 1
	curStyle := xlsxHeaderFooterSpan{fontFamily: defFont, fontSize: defFontSize}
	var buf strings.Builder
	flush := func() {
		if buf.Len() > 0 {
			sp := curStyle
			sp.text = buf.String()
			zones[curZone] = append(zones[curZone], sp)
			buf.Reset()
		}
	}
	now := time.Now()
	if clock != nil {
		now = clock()
	}
	parseOffset := func(start int) (int, int) {
		n := len(raw)
		j := start
		for j < n && raw[j] == ' ' {
			j++
		}
		if j >= n || (raw[j] != '+' && raw[j] != '-') {
			return 0, start
		}
		sign := 1
		if raw[j] == '-' {
			sign = -1
		}
		k := j + 1
		for k < n && raw[k] == ' ' {
			k++
		}
		numStart := k
		for k < n && raw[k] >= '0' && raw[k] <= '9' {
			k++
		}
		if k > numStart {
			if off, err := strconv.Atoi(raw[numStart:k]); err == nil {
				return sign * off, k
			}
		}
		return 0, start
	}
	n := len(raw)
	for i := 0; i < n; {
		if raw[i] != '&' {
			buf.WriteByte(raw[i])
			i++
			continue
		}
		if i+1 >= n {
			buf.WriteByte('&')
			break
		}
		code := raw[i+1]
		switch code {
		case '&':
			buf.WriteByte('&')
			i += 2
		case 'L', 'l':
			flush()
			curZone = 0
			curStyle = xlsxHeaderFooterSpan{fontFamily: defFont, fontSize: defFontSize}
			i += 2
		case 'C', 'c':
			flush()
			curZone = 1
			curStyle = xlsxHeaderFooterSpan{fontFamily: defFont, fontSize: defFontSize}
			i += 2
		case 'R', 'r':
			flush()
			curZone = 2
			curStyle = xlsxHeaderFooterSpan{fontFamily: defFont, fontSize: defFontSize}
			i += 2
		case 'P', 'p':
			off, nextI := parseOffset(i + 2)
			buf.WriteString(strconv.Itoa(pageNum + off))
			i = nextI
		case 'N', 'n':
			off, nextI := parseOffset(i + 2)
			buf.WriteString(strconv.Itoa(totalPages + off))
			i = nextI
		case 'D', 'd':
			buf.WriteString(xlsxFormatHFDateTime(now, true, locale, dateFmt))
			i += 2
		case 'T', 't':
			buf.WriteString(xlsxFormatHFDateTime(now, false, locale, timeFmt))
			i += 2
		case 'A', 'a':
			buf.WriteString(sheetName)
			i += 2
		case 'F', 'f':
			if docTitle != "" {
				if idx := strings.LastIndexAny(docTitle, `/\`); idx >= 0 {
					buf.WriteString(docTitle[idx+1:])
				} else {
					buf.WriteString(docTitle)
				}
			}
			i += 2
		case 'G', 'g':
			flush()
			zones[curZone] = append(zones[curZone], xlsxHeaderFooterSpan{isImage: true})
			i += 2
		case 'Z', 'z':
			if idx := strings.LastIndexAny(docTitle, `/\`); idx >= 0 {
				buf.WriteString(docTitle[:idx+1])
			}
			i += 2
		case 'B', 'b':
			flush()
			curStyle.bold = !curStyle.bold
			i += 2
		case 'I', 'i':
			flush()
			curStyle.italic = !curStyle.italic
			i += 2
		case 'U', 'u':
			flush()
			curStyle.underline = !curStyle.underline
			curStyle.doubleUnd = false
			i += 2
		case 'E', 'e':
			flush()
			curStyle.doubleUnd = !curStyle.doubleUnd
			curStyle.underline = curStyle.doubleUnd
			i += 2
		case 'S', 's':
			flush()
			curStyle.strikeout = !curStyle.strikeout
			i += 2
		case 'O', 'o':
			flush()
			curStyle.outline = !curStyle.outline
			i += 2
		case 'H', 'h':
			flush()
			curStyle.shadow = !curStyle.shadow
			i += 2
		case 'X', 'x':
			flush()
			if curStyle.vertAlign == "superscript" {
				curStyle.vertAlign = ""
			} else {
				curStyle.vertAlign = "superscript"
			}
			i += 2
		case 'Y', 'y':
			flush()
			if curStyle.vertAlign == "subscript" {
				curStyle.vertAlign = ""
			} else {
				curStyle.vertAlign = "subscript"
			}
			i += 2
		case '"':
			flush()
			end := strings.IndexByte(raw[i+2:], '"')
			if end >= 0 {
				spec := raw[i+2 : i+2+end]
				parts := strings.Split(spec, ",")
				if len(parts) > 0 {
					fn := strings.TrimSpace(parts[0])
					if fn != "" && fn != "-" {
						lowFn := strings.ToLower(fn)
						if lowFn == "+mn-lt" || lowFn == "+mj-lt" || lowFn == "+mn-ea" || lowFn == "+mj-ea" || lowFn == "+mn-cs" || lowFn == "+mj-cs" {
							th := theme
							if th == nil {
								th = builtinDefaultTheme
							}
							langHint := "latin"
							if strings.HasSuffix(lowFn, "-ea") {
								langHint = "Hans"
							} else if strings.HasSuffix(lowFn, "-cs") {
								langHint = "cs"
							}
							if resolved := th.resolveThemeFontForLang(lowFn, langHint); resolved != "" {
								curStyle.fontFamily = resolved
							} else {
								curStyle.fontFamily = fn
							}
						} else {
							curStyle.fontFamily = fn
						}
					}
				}
				if len(parts) > 1 {
					st := strings.ToLower(strings.TrimSpace(parts[1]))
					if st != "" {
						if strings.Contains(st, "regular") || strings.Contains(st, "常规") || strings.Contains(st, "标准") {
							curStyle.bold = false
							curStyle.italic = false
						} else {
							curStyle.bold = strings.Contains(st, "bold") || strings.Contains(st, "粗")
							curStyle.italic = strings.Contains(st, "italic") || strings.Contains(st, "oblique") || strings.Contains(st, "斜")
						}
					}
				}
				i += end + 3
			} else {
				i += 2
			}
		case 'K', 'k':
			flush()
			if i+8 <= n {
				spec := raw[i+2 : i+8]
				if c, ok := xlsxParseHeaderFooterThemeColor(spec, theme); ok {
					curStyle.color = &c
					i += 8
					continue
				}
				if c, ok := parseHexRGB(spec); ok {
					curStyle.color = &c
					i += 8
					continue
				}
			}
			i += 2
		default:
			if code >= '0' && code <= '9' {
				flush()
				j := i + 1
				for j < n && raw[j] >= '0' && raw[j] <= '9' {
					j++
				}
				dlen := j - (i + 1)
				take := dlen
				if dlen == 3 {
					if v3, err := strconv.Atoi(raw[i+1 : i+4]); err != nil || v3 > 409 {
						take = 2
					}
				} else if dlen >= 4 {
					take = 2
					if v2, err := strconv.Atoi(raw[i+1 : i+3]); err == nil && dlen == 5 && raw[i+1] != '0' && v2 > 72 && (raw[i+2:i+4] == "19" || raw[i+2:i+4] == "20" || raw[i+2:i+4] == "21") {
						take = 1
					}
				}
				if sz, err := strconv.Atoi(raw[i+1 : i+1+take]); err == nil && sz > 0 && sz <= 409 {
					curStyle.fontSize = float64(sz)
				}
				i = i + 1 + take
				continue
			}
			i += 2
		}
	}
	flush()
	return zones
}

// xlsxIsHFWatermarkImage 判断页眉页脚&G图片是否属于全页冲蚀或超大覆盖背景水印
// 入参: img 页眉页脚图片定义, hfScale 页眉页脚缩放因子, pageW 逻辑页面总宽度, pageH 逻辑页面总高度
// 返回: bool 是否按底层背景水印绘制
func xlsxIsHFWatermarkImage(img SheetHeaderFooterImage, hfScale, pageW, pageH float64) bool {
	if img.HasGain && img.Gain <= 0.35 && img.HasBlack && img.BlackLevel >= 0.35 {
		return true
	}
	if img.Height*hfScale > pageH*0.45 && (pageW <= 0 || img.Width*hfScale > pageW*0.35) {
		return true
	}
	return false
}

// xlsxHFEffectiveBounds 计算受AlignWithMargins约束的页眉页脚左右边界与ScaleWithDoc缩放因子
// 入参: pageW 页面宽度, marginL 左页边距, marginR 右页边距, docScale 正文缩放比例, hf 页眉页脚配置
// 返回: float64 左边界横坐标, float64 右边界横坐标, float64 页眉页脚有效缩放因子
func xlsxHFEffectiveBounds(pageW, marginL, marginR, docScale float64, hf SheetHeaderFooter) (float64, float64, float64) {
	hfScale := 1.0
	if (hf.ScaleWithDoc == nil || *hf.ScaleWithDoc) && docScale > 0 {
		hfScale = math.Max(docScale, 0.10)
	}
	if hf.AlignWithMargins == nil || *hf.AlignWithMargins {
		return marginL, pageW - marginR, hfScale
	}
	pad := math.Min(54.0, pageW*0.1)
	return pad, pageW - pad, hfScale
}

// xlsxWrapHeaderFooterSpans 将单个页眉页脚分区的单行片段按可用宽度自动折行并返回测算完成的多行序列
// 入参: spans 单个分区的单行片段切片, maxW 该分区允许的最大宽度pt, slotKey 页眉页脚图片槽位键, hfImages 页眉页脚图片映射, hfScale 缩放因子, pageW 页面宽度, pageH 页面高度, defFontSize 默认字号磅值, defLatin 默认拉丁字体, defEA 默认东亚字体, defCS 默认复杂脚本字体, fonts 字体目录, theme 主题数据, sheetRTL 工作表是否从右到左
// 返回: [][]xlsxHeaderFooterSpan 折行后的片段行切片, [][]float64 各片段对应宽度, []float64 各行总宽度, []float64 各行高度
func xlsxWrapHeaderFooterSpans(spans []xlsxHeaderFooterSpan, maxW float64, slotKey string, hfImages map[string]SheetHeaderFooterImage, hfScale, pageW, pageH, defFontSize float64, defLatin, defEA, defCS string, fonts *fontCatalog, theme *themeData, sheetRTL bool) ([][]xlsxHeaderFooterSpan, [][]float64, []float64, []float64) {
	if defFontSize <= 0 {
		defFontSize = xlsxDefaultFontSizePt
	}
	var outLines [][]xlsxHeaderFooterSpan
	var outWidths [][]float64
	var outTotalW []float64
	var outH []float64
	var curSpans []xlsxHeaderFooterSpan
	var curWs []float64
	curW := 0.0
	curH := 0.0
	flushLine := func() {
		if curH <= 0 {
			curH = math.Max(defFontSize*hfScale*1.2, 6.0)
		}
		outLines = append(outLines, curSpans)
		outWidths = append(outWidths, curWs)
		outTotalW = append(outTotalW, curW)
		outH = append(outH, curH)
		curSpans = nil
		curWs = nil
		curW = 0
		curH = 0
	}
	for _, sp := range spans {
		if sp.isImage {
			iw, ih := 0.0, 0.0
			if img, ok := hfImages[slotKey]; ok && len(img.Data) > 0 && !xlsxIsHFWatermarkImage(img, hfScale, pageW, pageH) {
				iw = img.Width * hfScale
				ih = img.Height * hfScale
			}
			if maxW > 0 && curW > 0 && curW+iw > maxW+0.5 {
				flushLine()
			}
			curSpans = append(curSpans, sp)
			curWs = append(curWs, iw)
			curW += iw
			if ih > curH {
				curH = ih
			}
			continue
		}
		lat, ea, cs := xlsxResolveCellFont(sp.fontFamily, "", theme)
		if sp.fontFamily == "" {
			lat, ea, cs = defLatin, defEA, defCS
		}
		fs := sp.fontSize
		if fs <= 0 {
			fs = defFontSize
		}
		fs *= hfScale
		if sp.vertAlign == "superscript" || sp.vertAlign == "subscript" {
			fs *= 0.65
		}
		lh := math.Max(fs*1.2, 6.0)
		measureTxt := func(t string) float64 {
			if fonts != nil {
				return xlsxMeasureBiDiScriptText(fonts, lat, ea, cs, sp.bold, sp.italic, fs, t, sheetRTL)
			}
			return xlsxEstimateTextLineWidthPt(t, fs, sp.bold)
		}
		fullW := measureTxt(sp.text)
		if maxW <= 0 || curW+fullW <= maxW+0.5 {
			curSpans = append(curSpans, sp)
			curWs = append(curWs, fullW)
			curW += fullW
			if lh > curH {
				curH = lh
			}
			continue
		}
		tokens := splitLineBreakTokens(sp.text)
		var segBuf strings.Builder
		segW := 0.0
		flushSeg := func() {
			if segBuf.Len() > 0 {
				cp := sp
				cp.text = segBuf.String()
				curSpans = append(curSpans, cp)
				curWs = append(curWs, segW)
				curW += segW
				if lh > curH {
					curH = lh
				}
				segBuf.Reset()
				segW = 0
			}
		}
		for _, tok := range tokens {
			tw := measureTxt(tok)
			if (curW+segW) > 0 && curW+segW+tw > maxW+0.5 {
				flushSeg()
				flushLine()
				if tok == " " {
					continue
				}
			}
			if curW+segW == 0 && tw > maxW+0.5 {
				for _, cl := range splitGraphemeClusters(tok) {
					cw := measureTxt(cl)
					if segBuf.Len() > 0 && segW+cw > maxW+0.5 {
						flushSeg()
						flushLine()
					}
					segBuf.WriteString(cl)
					segW += cw
				}
				continue
			}
			segBuf.WriteString(tok)
			segW += tw
		}
		flushSeg()
	}
	if len(curSpans) > 0 || len(outLines) == 0 {
		flushLine()
	}
	return outLines, outWidths, outTotalW, outH
}

// xlsxLayoutHeaderFooterZones 统一按有效边界、三区防撞宽度、RTL镜像与自动折行完成页眉或页脚排版测算
// 入参: raw 原始页眉页脚格式串, isHeader 是否为页眉, pageKind 页型标识, s 当前工作表, ps 页面设置, pageW 页面宽, pageH 页面高, marginL 左边距, marginR 右边距, docScale 正文缩放, pageNum 当前页码, totalPages 总页数, docTitle 文档文件名路径, fonts 字体目录, theme 主题数据, clock 确定性时钟函数, locale 区域标识, dateFmt 日期格式, timeFmt 时间格式
// 返回: [3][][]xlsxHeaderFooterSpan 三区折行片段, [3][][]float64 各片段宽, [3][]float64 各行总宽, [3][]float64 各行高, [3]float64 三区总高, [3]float64 三区左裁剪, [3]float64 三区右裁剪, float64 有效左界, float64 有效右界, float64 页眉页脚缩放, float64 默认字号
func xlsxLayoutHeaderFooterZones(raw string, isHeader bool, pageKind string, s *Sheet, ps SheetPageSetup, pageW, pageH, marginL, marginR, docScale float64, pageNum, totalPages int, docTitle string, fonts *fontCatalog, theme *themeData, clock func() time.Time, locale, dateFmt, timeFmt string) (
	outLines [3][][]xlsxHeaderFooterSpan, outWidths [3][][]float64, outTotalW [3][]float64, outLineH [3][]float64,
	zoneTotalH [3]float64, clipL [3]float64, clipR [3]float64, leftX, rightX, hfScale, defFontSize float64,
) {
	defFontSize = xlsxDefaultFontSizePt
	defFamily := ""
	sheetRTL := false
	if s != nil {
		if s.normalFontSize > 0 {
			defFontSize = s.normalFontSize
		}
		defFamily = s.normalFontFamily
		sheetRTL = s.View.RTL
	}
	defLatin, defEA, defCS := xlsxResolveCellFont(defFamily, "minor", theme)
	sheetName := ""
	var hfImages map[string]SheetHeaderFooterImage
	if s != nil {
		sheetName = s.Name
		hfImages = s.HeaderFooterImages
	}
	zones := xlsxParseHeaderFooter(raw, pageNum, totalPages, sheetName, docTitle, defLatin, defFontSize, theme, clock, locale, dateFmt, timeFmt)
	if sheetRTL {
		zones[0], zones[2] = zones[2], zones[0]
	}
	slotZoneFor := func(z int) int {
		if sheetRTL {
			return 2 - z
		}
		return z
	}
	leftX, rightX, hfScale = xlsxHFEffectiveBounds(pageW, marginL, marginR, docScale, ps.HeaderFooter)
	centerX := (leftX + rightX) * 0.5
	availW := math.Max(rightX-leftX, 12.0)
	var zoneMaxW [3]float64
	for z := 0; z < 3; z++ {
		if len(zones[z]) == 0 {
			continue
		}
		var rawLines [][]xlsxHeaderFooterSpan
		var cur []xlsxHeaderFooterSpan
		for _, sp := range zones[z] {
			if sp.isImage {
				cur = append(cur, sp)
				continue
			}
			parts := strings.Split(strings.ReplaceAll(strings.ReplaceAll(sp.text, "\r\n", "\n"), "\r", "\n"), "\n")
			for pi, pt := range parts {
				if pi > 0 {
					rawLines = append(rawLines, cur)
					cur = nil
				}
				if pt != "" {
					cp := sp
					cp.text = pt
					cur = append(cur, cp)
				}
			}
		}
		if len(cur) > 0 {
			rawLines = append(rawLines, cur)
		}
		slotKey := xlsxHFSlotKey(isHeader, pageKind, slotZoneFor(z))
		for _, ln := range rawLines {
			ws := make([]float64, len(ln))
			totW := 0.0
			lh := 0.0
			for i, sp := range ln {
				if sp.isImage {
					if img, ok := hfImages[slotKey]; ok && len(img.Data) > 0 && !xlsxIsHFWatermarkImage(img, hfScale, pageW, pageH) {
						iw := img.Width * hfScale
						ih := img.Height * hfScale
						ws[i] = iw
						totW += iw
						if ih > lh {
							lh = ih
						}
					}
					continue
				}
				lat, ea, cs := xlsxResolveCellFont(sp.fontFamily, "", theme)
				if sp.fontFamily == "" {
					lat, ea, cs = defLatin, defEA, defCS
				}
				fs := sp.fontSize
				if fs <= 0 {
					fs = defFontSize
				}
				fs *= hfScale
				if sp.vertAlign == "superscript" || sp.vertAlign == "subscript" {
					fs *= 0.65
				}
				var w float64
				if fonts != nil {
					w = xlsxMeasureBiDiScriptText(fonts, lat, ea, cs, sp.bold, sp.italic, fs, sp.text, sheetRTL)
				} else {
					w = xlsxEstimateTextLineWidthPt(sp.text, fs, sp.bold)
				}
				ws[i] = w
				totW += w
				if fs*1.2 > lh {
					lh = fs * 1.2
				}
			}
			if lh <= 0 {
				lh = math.Max(defFontSize*hfScale*1.2, 6.0)
			}
			if totW > zoneMaxW[z] {
				zoneMaxW[z] = totW
			}
			outLines[z] = append(outLines[z], ln)
			outWidths[z] = append(outWidths[z], ws)
			outTotalW[z] = append(outTotalW[z], totW)
			outLineH[z] = append(outLineH[z], lh)
			zoneTotalH[z] += lh
		}
	}
	clipL = [3]float64{leftX, leftX, leftX}
	clipR = [3]float64{rightX, rightX, rightX}
	hasL, hasC, hasR := len(outLines[0]) > 0, len(outLines[1]) > 0, len(outLines[2]) > 0
	const zoneGap = 4.0
	if hasC {
		idealCMin := centerX - zoneMaxW[1]*0.5
		idealCMax := centerX + zoneMaxW[1]*0.5
		if hasL && leftX+zoneMaxW[0]+zoneGap > idealCMin {
			minLShare := leftX + math.Min(zoneMaxW[0], availW/3.0)
			maxLShare := centerX - math.Min(zoneMaxW[1]*0.5, availW/6.0)
			split := (leftX + zoneMaxW[0] + idealCMin) * 0.5
			if split < minLShare {
				split = minLShare
			}
			if maxLShare > minLShare && split > maxLShare {
				split = maxLShare
			}
			clipR[0] = math.Max(leftX+1, split-zoneGap*0.5)
			clipL[1] = math.Min(rightX-1, split+zoneGap*0.5)
		}
		if hasR && idealCMax+zoneGap > rightX-zoneMaxW[2] {
			minRShare := rightX - math.Min(zoneMaxW[2], availW/3.0)
			maxRShare := centerX + math.Min(zoneMaxW[1]*0.5, availW/6.0)
			split := (idealCMax + rightX - zoneMaxW[2]) * 0.5
			if split > minRShare {
				split = minRShare
			}
			if maxRShare < minRShare && split < maxRShare {
				split = maxRShare
			}
			clipR[1] = math.Max(clipL[1]+1, split-zoneGap*0.5)
			clipL[2] = math.Min(rightX-1, split+zoneGap*0.5)
		}
	} else if hasL && hasR && leftX+zoneMaxW[0]+zoneGap > rightX-zoneMaxW[2] {
		sumW := zoneMaxW[0] + zoneMaxW[2]
		ratio := 0.5
		if sumW > 0 {
			ratio = math.Max(0.25, math.Min(0.75, zoneMaxW[0]/sumW))
		}
		split := leftX + availW*ratio
		clipR[0] = math.Max(leftX+1, split-zoneGap*0.5)
		clipL[2] = math.Min(rightX-1, split+zoneGap*0.5)
	}
	for z := 0; z < 3; z++ {
		if len(outLines[z]) == 0 {
			continue
		}
		slotKey := xlsxHFSlotKey(isHeader, pageKind, slotZoneFor(z))
		zoneW := math.Max(clipR[z]-clipL[z], 16.0)
		var wrappedSpans [][]xlsxHeaderFooterSpan
		var wrappedWs [][]float64
		var wrappedTotW []float64
		var wrappedH []float64
		newTotalH := 0.0
		for li := range outLines[z] {
			if outTotalW[z][li] <= zoneW+0.5 {
				wrappedSpans = append(wrappedSpans, outLines[z][li])
				wrappedWs = append(wrappedWs, outWidths[z][li])
				wrappedTotW = append(wrappedTotW, outTotalW[z][li])
				wrappedH = append(wrappedH, outLineH[z][li])
				newTotalH += outLineH[z][li]
				continue
			}
			wLines, wWidths, wTotW, wH := xlsxWrapHeaderFooterSpans(outLines[z][li], zoneW, slotKey, hfImages, hfScale, pageW, pageH, defFontSize, defLatin, defEA, defCS, fonts, theme, sheetRTL)
			for wi := range wLines {
				wrappedSpans = append(wrappedSpans, wLines[wi])
				wrappedWs = append(wrappedWs, wWidths[wi])
				wrappedTotW = append(wrappedTotW, wTotW[wi])
				wrappedH = append(wrappedH, wH[wi])
				newTotalH += wH[wi]
			}
		}
		outLines[z] = wrappedSpans
		outWidths[z] = wrappedWs
		outTotalW[z] = wrappedTotW
		outLineH[z] = wrappedH
		zoneTotalH[z] = newTotalH
	}
	return
}

// xlsxMeasureSheetMaxHFHeights 使用与渲染完全一致的三区防撞排版测算工作表奇偶首页所有页眉与页脚的最大真实高度
// 入参: s 目标工作表, ps 工作表页面设置, docScale 正文缩放比例, pageW 逻辑页面宽度, pageH 逻辑页面高度, fonts 字体目录, theme 主题配色数据, locale 区域标识, dateFmt 日期格式, timeFmt 时间格式
// 返回: float64 页眉最大高度（单位pt）, float64 页脚最大高度（单位pt）
func xlsxMeasureSheetMaxHFHeights(s *Sheet, ps SheetPageSetup, docScale, pageW, pageH float64, fonts *fontCatalog, theme *themeData, locale, dateFmt, timeFmt string) (float64, float64) {
	hf := ps.HeaderFooter
	measureOne := func(raw string, isHeader bool, kind string) float64 {
		if strings.TrimSpace(raw) == "" {
			return 0
		}
		_, _, _, _, zoneTotalH, _, _, _, _, _, _ := xlsxLayoutHeaderFooterZones(raw, isHeader, kind, s, ps, pageW, pageH, ps.MarginLeft, ps.MarginRight, docScale, 1, 1, s.Name, fonts, theme, nil, locale, dateFmt, timeFmt)
		mx := 0.0
		for z := 0; z < 3; z++ {
			if zoneTotalH[z] > mx {
				mx = zoneTotalH[z]
			}
		}
		return mx
	}
	maxHdr := measureOne(hf.OddHeader, true, "")
	maxFtr := measureOne(hf.OddFooter, false, "")
	if hf.DifferentOddEven {
		if h := measureOne(hf.EvenHeader, true, "EVEN"); h > maxHdr {
			maxHdr = h
		}
		if h := measureOne(hf.EvenFooter, false, "EVEN"); h > maxFtr {
			maxFtr = h
		}
	}
	if hf.DifferentFirst {
		if h := measureOne(hf.FirstHeader, true, "FIRST"); h > maxHdr {
			maxHdr = h
		}
		if h := measureOne(hf.FirstFooter, false, "FIRST"); h > maxFtr {
			maxFtr = h
		}
	}
	return maxHdr, maxFtr
}

// xlsxRenderHeaderFooter 在页面页眉与页脚区域内按左中右三区互相裁剪防撞排版绘制文本与&G图片
// 入参: scene 目标页面场景, raw 原始页眉页脚格式串, isHeader 是否为页眉, pageKind 页型标识, s 当前工作表, ps 工作表页面设置, layout 工作表排版布局, pageNum 当前1基页码, totalPages 文档总页数, docTitle 文档文件名路径, fonts 字体目录, theme 主题配色数据, bw 是否黑白打印模式, watermarkOnly 是否仅绘制全页水印图, clock 确定性时钟函数, locale 区域标识, dateFmt 日期格式, timeFmt 时间格式
func xlsxRenderHeaderFooter(scene *PageScene, raw string, isHeader bool, pageKind string, s *Sheet, ps SheetPageSetup, layout *xlsxSheetLayout, pageNum, totalPages int, docTitle string, fonts *fontCatalog, theme *themeData, bw bool, watermarkOnly bool, clock func() time.Time, locale, dateFmt, timeFmt string) {
	if strings.TrimSpace(raw) == "" {
		return
	}
	defFamily := ""
	sheetRTL := false
	if s != nil {
		defFamily = s.normalFontFamily
		sheetRTL = s.View.RTL
	}
	defLatin, defEA, defCS := xlsxResolveCellFont(defFamily, "minor", theme)
	outLines, outWidths, outTotalW, outLineH, zoneTotalH, clipL, clipR, leftX, rightX, hfScale, defFontSize := xlsxLayoutHeaderFooterZones(raw, isHeader, pageKind, s, ps, layout.pageW, layout.pageH, layout.marginL, layout.marginR, layout.scale, pageNum, totalPages, docTitle, fonts, theme, clock, locale, dateFmt, timeFmt)
	centerX := (leftX + rightX) * 0.5
	for z := 0; z < 3; z++ {
		if len(outLines[z]) == 0 {
			continue
		}
		slotZ := z
		if sheetRTL {
			slotZ = 2 - z
		}
		slotKey := xlsxHFSlotKey(isHeader, pageKind, slotZ)
		curY := math.Max(layout.marginHdr, 2.0)
		if !isHeader {
			curY = layout.pageH - math.Max(layout.marginFtr, 2.0) - zoneTotalH[z]
			if curY < 2.0 {
				curY = 2.0
			}
		}
		bandTop := math.Max(curY-1.0, 0.0)
		bandBot := math.Min(curY+zoneTotalH[z]+2.0, layout.pageH-1.0)
		if watermarkOnly {
			for li := range outLines[z] {
				for _, sp := range outLines[z][li] {
					if !sp.isImage {
						continue
					}
					img, ok := s.HeaderFooterImages[slotKey]
					if !ok || len(img.Data) == 0 || !xlsxIsHFWatermarkImage(img, hfScale, layout.pageW, layout.pageH) {
						continue
					}
					iw, ih := img.Width*hfScale, img.Height*hfScale
					ix := leftX
					if z == 1 {
						ix = centerX - iw*0.5
					} else if z == 2 {
						ix = rightX - iw
					}
					iy := curY
					if !isHeader {
						iy = layout.pageH - math.Max(layout.marginFtr, 2.0) - ih
					}
					scene.AddImage(&SceneImage{
						Data:         img.Data,
						Format:       img.Format,
						Bounds:       gfxgo.RectXYWH(ix, iy, iw, ih),
						Crop:         img.Crop,
						Matrix:       gfxgo.Identity(),
						Opacity:      1,
						ImageEffects: xlsxMakeImageEffects(bw, img.Grayscale, img.Gain, img.HasGain, img.BlackLevel, img.HasBlack),
					})
				}
			}
			continue
		}
		var clipPB gfxgo.PathBuilder
		clipPB.AddRect(gfxgo.Rect{Min: gfxgo.Pt(clipL[z], bandTop), Max: gfxgo.Pt(clipR[z], bandBot)})
		scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		for li := range outLines[z] {
			mlSpans := outLines[z][li]
			mlWs := outWidths[z][li]
			mlTotW := outTotalW[z][li]
			mlH := outLineH[z][li]
			tx := clipL[z]
			if z == 1 {
				tx = (clipL[z]+clipR[z])*0.5 - mlTotW*0.5
			} else if z == 2 {
				tx = clipR[z] - mlTotW
			}
			for i, sp := range mlSpans {
				if sp.isImage {
					if img, ok := s.HeaderFooterImages[slotKey]; ok && len(img.Data) > 0 && !xlsxIsHFWatermarkImage(img, hfScale, layout.pageW, layout.pageH) {
						iw, ih := img.Width*hfScale, img.Height*hfScale
						iy := curY + (mlH-ih)*0.5
						scene.AddImage(&SceneImage{
							Data:         img.Data,
							Format:       img.Format,
							Bounds:       gfxgo.RectXYWH(tx, iy, iw, ih),
							Crop:         img.Crop,
							Matrix:       gfxgo.Identity(),
							Opacity:      1,
							ImageEffects: xlsxMakeImageEffects(bw, img.Grayscale, img.Gain, img.HasGain, img.BlackLevel, img.HasBlack),
						})
						tx += mlWs[i]
					}
					continue
				}
				lat, ea, cs := xlsxResolveCellFont(sp.fontFamily, "", theme)
				if sp.fontFamily == "" {
					lat, ea, cs = defLatin, defEA, defCS
				}
				fs := sp.fontSize
				if fs <= 0 {
					fs = defFontSize
				}
				fs *= hfScale
				dy := (mlH - fs*1.2) * 0.5
				if sp.vertAlign == "superscript" {
					fs *= 0.65
					dy -= fs * 0.35
				} else if sp.vertAlign == "subscript" {
					fs *= 0.65
					dy += fs * 0.25
				}
				clr := gfxgo.Black
				if sp.color != nil {
					clr = *sp.color
				}
				if bw {
					clr = xlsxToGrayscaleColor(clr, false)
				}
				texts := xlsxBuildBiDiScriptTexts(fonts, tx, curY+dy, fs, lat, ea, cs, sp.bold, sp.italic, clr, sp.text, sheetRTL)
				for _, st := range texts {
					st.Underline = sp.underline
					if sp.doubleUnd {
						st.UnderlineStyle = "double"
					}
					st.Strikeout = sp.strikeout
					if sp.outline {
						fillWhite := SolidScenePaint(gfxgo.White)
						st.Fill = &fillWhite
						st.Stroke = &SceneStroke{Paint: SolidScenePaint(clr), Width: math.Max(0.45*hfScale, 0.3)}
					}
					if sp.shadow {
						st.Effects = &SceneEffects{
							OuterShadow: &SceneEffect{
								Dist:  math.Max(0.8*hfScale, 0.5),
								Dir:   45,
								Blur:  0.5,
								Color: rgb8Color(0x88, 0x88, 0x88),
							},
						}
					}
					scene.AddText(st)
				}
				tx += mlWs[i]
			}
			curY += mlH
		}
		scene.PopClip()
	}
}

// xlsxAnchorRect 计算图片、形状或批注在原始工作表坐标系（pt）下的边界矩形（PrintArea外按真实行列尺寸累计偏移）
// 入参: fromCol 起始列, fromRow 起始行, fromColOff 起始列偏移pt, fromRowOff 起始行偏移pt, toCol 结束列, toRow 结束行, toColOff 结束列偏移pt, toRowOff 结束行偏移pt, width 单格锚点宽度pt, height 单格锚点高度pt, oneCell 是否为单格锚点, colOff 各列累计横坐标切片, rowOff 各行累计纵坐标切片, minCol 区域起始0基列号, minRow 区域起始0基行号, colWFn 真实列宽查询函数, rowHFn 真实行高查询函数
// 返回: gfxgo.Rect 工作表坐标系下的包围矩形
func xlsxAnchorRect(fromCol, fromRow int, fromColOff, fromRowOff float64, toCol, toRow int, toColOff, toRowOff, width, height float64, oneCell bool, colOff, rowOff []float64, minCol, minRow int, colWFn, rowHFn func(int) float64) gfxgo.Rect {
	lookupX := func(col int, off float64) float64 {
		idx := col - minCol
		if idx < 0 {
			sum := 0.0
			for cc := col; cc < minCol; cc++ {
				if colWFn != nil {
					sum += colWFn(cc)
				} else {
					sum += xlsxDefaultColWidthPt
				}
			}
			return -sum + off
		}
		if idx < len(colOff) {
			return colOff[idx] + off
		}
		if len(colOff) > 0 {
			sum := colOff[len(colOff)-1]
			startC := minCol + len(colOff) - 1
			for cc := startC; cc < col; cc++ {
				if colWFn != nil {
					sum += colWFn(cc)
				} else {
					sum += xlsxDefaultColWidthPt
				}
			}
			return sum + off
		}
		sum := 0.0
		for cc := 0; cc < col; cc++ {
			if colWFn != nil {
				sum += colWFn(cc)
			} else {
				sum += xlsxDefaultColWidthPt
			}
		}
		return sum + off
	}
	lookupY := func(row int, off float64) float64 {
		idx := row - minRow
		if idx < 0 {
			sum := 0.0
			for rr := row; rr < minRow; rr++ {
				if rowHFn != nil {
					sum += rowHFn(rr)
				} else {
					sum += xlsxDefaultRowHeightPt
				}
			}
			return -sum + off
		}
		if idx < len(rowOff) {
			return rowOff[idx] + off
		}
		if len(rowOff) > 0 {
			sum := rowOff[len(rowOff)-1]
			startR := minRow + len(rowOff) - 1
			for rr := startR; rr < row; rr++ {
				if rowHFn != nil {
					sum += rowHFn(rr)
				} else {
					sum += xlsxDefaultRowHeightPt
				}
			}
			return sum + off
		}
		sum := 0.0
		for rr := 0; rr < row; rr++ {
			if rowHFn != nil {
				sum += rowHFn(rr)
			} else {
				sum += xlsxDefaultRowHeightPt
			}
		}
		return sum + off
	}
	x0 := lookupX(fromCol, fromColOff)
	y0 := lookupY(fromRow, fromRowOff)
	useSize := oneCell || (width > 0 && height > 0 && toCol < 0 && toRow < 0) || (width > 0 && height > 0 && toCol == 0 && toRow == 0 && toColOff == 0 && toRowOff == 0 && (fromCol > 0 || fromRow > 0))
	if useSize {
		w := width
		h := height
		if w <= 0 {
			w = xlsxDefaultColWidthPt
		}
		if h <= 0 {
			h = xlsxDefaultRowHeightPt * 4
		}
		return gfxgo.RectXYWH(x0, y0, w, h)
	}
	x1 := lookupX(toCol, toColOff)
	y1 := lookupY(toRow, toRowOff)
	if x1 <= x0 && width > 0 {
		x1 = x0 + width
	}
	if y1 <= y0 && height > 0 {
		y1 = y0 + height
	}
	if x1 < x0 {
		x0, x1 = x1, x0
	}
	if y1 < y0 {
		y0, y1 = y1, y0
	}
	return gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
}

// xlsxFilterBreaksForSpan 筛选覆盖正交跨度闭区间[spanStart,spanEnd]的手动或透视表分页符索引集合
// 入参: brks 原始分页符切片, spanStart 正交轴起始0基索引, spanEnd 正交轴结束0基索引
// 返回: map[int]bool 生效的分页符位置集合
func xlsxFilterBreaksForSpan(brks []SheetPageBreak, spanStart, spanEnd int) map[int]bool {
	if len(brks) == 0 {
		return nil
	}
	var out map[int]bool
	for _, b := range brks {
		if (!b.Manual && !b.Pivot) || b.ID <= 0 {
			continue
		}
		if b.Min > spanEnd {
			continue
		}
		if (b.hasMax || b.Max > 0) && b.Max < spanStart {
			continue
		}
		if out == nil {
			out = make(map[int]bool)
		}
		out[b.ID] = true
	}
	return out
}

// xlsxBuildAxisPages 按可用打印长度、手动与透视表分页符、重复标题区间及单格超限拆片切分行或列分页切片
// 入参: minIdx 起始0基索引, maxIdx 结束0基索引, sizes 各行或各列尺寸切片, scale 页面缩放比例, avail 单页可用排版长度, breaks 手动分页符位置集合, rep 重复标题闭区间（无重复时为-1）, repSizes 重复标题行列尺寸映射, fitCount 强制适应的页数上限（0不限）, disableAutoBreaks 是否禁用自动分页
// 返回: []xlsxAxisPage 切分后的单轴分页切片
func xlsxBuildAxisPages(minIdx, maxIdx int, sizes []float64, scale, avail float64, breaks map[int]bool, rep [2]int, repSizes map[int]float64, fitCount int, disableAutoBreaks bool) []xlsxAxisPage {
	if maxIdx < minIdx {
		return []xlsxAxisPage{{start: minIdx, end: minIdx - 1, repStart: 0, repEnd: -1}}
	}
	calcRep := func(curStart int) (int, int, float64) {
		if rep[0] < 0 || rep[1] < rep[0] || curStart <= rep[0] {
			return 0, -1, 0
		}
		rs := rep[0]
		re := rep[1]
		if curStart-1 < re {
			re = curStart - 1
		}
		fullSum := 0.0
		for idx := rs; idx <= re; idx++ {
			fullSum += repSizes[idx]
		}
		if fullSum > 0 && fullSum*scale < avail-1.0 {
			return rs, re, fullSum
		}
		sum := 0.0
		fitEnd := rs - 1
		for idx := rs; idx <= re; idx++ {
			sz := repSizes[idx]
			if (sum+sz)*scale < avail-1.0 {
				sum += sz
				fitEnd = idx
			} else {
				break
			}
		}
		if fitEnd < rs || sum <= 0 {
			return 0, -1, 0
		}
		return rs, fitEnd, sum
	}
	if fitCount == 1 {
		rs, re, repSum := calcRep(minIdx)
		limit := avail - repSum*scale
		totalScaled := 0.0
		for i := minIdx; i <= maxIdx; i++ {
			totalScaled += sizes[i-minIdx] * scale
		}
		if totalScaled <= limit+0.5 {
			return []xlsxAxisPage{{start: minIdx, end: maxIdx, repStart: rs, repEnd: re}}
		}
	}
	var pages []xlsxAxisPage
	curStart := minIdx
	for curStart <= maxIdx {
		rs, re, repSum := calcRep(curStart)
		limit := math.Max(avail-repSum*scale, 12.0)
		firstOrig := sizes[curStart-minIdx]
		if !disableAutoBreaks && scale > 0 && firstOrig*scale > limit+0.5 {
			chunkPt := math.Max(limit/scale, 1.0)
			for off := 0.0; off < firstOrig-1e-6; {
				seg := math.Min(chunkPt, firstOrig-off)
				pages = append(pages, xlsxAxisPage{start: curStart, end: curStart, repStart: rs, repEnd: re, subOff: off, subLen: seg})
				off += seg
			}
			curStart++
			continue
		}
		acc := 0.0
		curEnd := curStart
		for curEnd <= maxIdx {
			if curEnd > curStart && breaks[curEnd] {
				break
			}
			itemSz := sizes[curEnd-minIdx] * scale
			if curEnd > curStart && !disableAutoBreaks && acc+itemSz > limit+0.5 {
				break
			}
			acc += itemSz
			curEnd++
		}
		if curEnd <= curStart {
			curEnd = curStart + 1
		}
		pages = append(pages, xlsxAxisPage{start: curStart, end: curEnd - 1, repStart: rs, repEnd: re})
		curStart = curEnd
	}
	return pages
}

// xlsxOutlineHiddenAxis 根据Collapsed标记与OutlineLevel自动推导应折叠隐藏的子行或子列集合
// 入参: collapsed 折叠汇总行/列标记表, levels 大纲层级表, summaryAfter 汇总行/列是否在子项之后(默认true), maxIdx 最大合法索引
// 返回: map[int]bool 推导出的折叠隐藏索引集合
func xlsxOutlineHiddenAxis(collapsed map[int]bool, levels map[int]int, summaryAfter bool, maxIdx int) map[int]bool {
	if len(collapsed) == 0 || len(levels) == 0 {
		return nil
	}
	var out map[int]bool
	step := -1
	if !summaryAfter {
		step = 1
	}
	for anchor, isCol := range collapsed {
		if !isCol {
			continue
		}
		baseLvl := levels[anchor]
		cur := anchor + step
		for cur >= 0 && cur <= maxIdx {
			lvl := levels[cur]
			if lvl <= baseLvl {
				break
			}
			if out == nil {
				out = make(map[int]bool)
			}
			out[cur] = true
			cur += step
		}
	}
	return out
}

// xlsxIsRowOutlineHidden 判断指定行是否因大纲折叠标记而被隐式折叠隐藏（按真实折叠范围边界剪枝并遵守显式hidden="0"）
// 入参: s 目标工作表, row 零基行号
// 返回: bool 该行是否被折叠隐藏
func xlsxIsRowOutlineHidden(s *Sheet, row int) bool {
	if s == nil || len(s.CollapsedRows) == 0 || len(s.RowOutlineLevels) == 0 {
		return false
	}
	if s.explicitRowHidden != nil && s.explicitRowHidden[row] {
		return false
	}
	lvl := s.RowOutlineLevels[row]
	if lvl <= 0 {
		return false
	}
	summaryBelow := s.OutlineSummaryBelow == nil || *s.OutlineSummaryBelow
	hasAnchor := false
	minAnchor, maxAnchor := xlsxMaxRowIdx, -1
	for r, collapsed := range s.CollapsedRows {
		if !collapsed {
			continue
		}
		if !hasAnchor {
			minAnchor, maxAnchor = r, r
			hasAnchor = true
		} else {
			if r < minAnchor {
				minAnchor = r
			}
			if r > maxAnchor {
				maxAnchor = r
			}
		}
	}
	if !hasAnchor {
		return false
	}
	if summaryBelow {
		if row >= maxAnchor {
			return false
		}
		minSeen := lvl
		for cur := row + 1; cur <= maxAnchor; cur++ {
			cLvl := s.RowOutlineLevels[cur]
			if cLvl < minSeen {
				if s.CollapsedRows[cur] {
					return true
				}
				minSeen = cLvl
				if cLvl == 0 {
					break
				}
			}
		}
		return false
	}
	if row <= minAnchor {
		return false
	}
	minSeen := lvl
	for cur := row - 1; cur >= minAnchor; cur-- {
		cLvl := s.RowOutlineLevels[cur]
		if cLvl < minSeen {
			if s.CollapsedRows[cur] {
				return true
			}
			minSeen = cLvl
			if cLvl == 0 {
				break
			}
		}
	}
	return false
}

// xlsxIsColOutlineHidden 判断指定列是否因大纲折叠标记而被隐式折叠隐藏（按真实折叠范围边界剪枝）
// 入参: s 目标工作表, col 零基列号
// 返回: bool 该列是否被折叠隐藏
func xlsxIsColOutlineHidden(s *Sheet, col int) bool {
	if s == nil || (len(s.CollapsedCols) == 0 && len(s.colRangeMetas) == 0) || (len(s.ColOutlineLevels) == 0 && len(s.colRangeMetas) == 0) {
		return false
	}
	lvl := s.colOutlineLevelAt(col)
	if lvl <= 0 {
		return false
	}
	summaryRight := s.OutlineSummaryRight == nil || *s.OutlineSummaryRight
	hasAnchor := false
	minAnchor, maxAnchor := xlsxMaxColIdx, -1
	for c, collapsed := range s.CollapsedCols {
		if !collapsed {
			continue
		}
		if !hasAnchor {
			minAnchor, maxAnchor = c, c
			hasAnchor = true
		} else {
			if c < minAnchor {
				minAnchor = c
			}
			if c > maxAnchor {
				maxAnchor = c
			}
		}
	}
	for _, rm := range s.colRangeMetas {
		if !rm.collapsed {
			continue
		}
		if !hasAnchor {
			minAnchor, maxAnchor = rm.minCol, rm.maxCol
			hasAnchor = true
		} else {
			if rm.minCol < minAnchor {
				minAnchor = rm.minCol
			}
			if rm.maxCol > maxAnchor {
				maxAnchor = rm.maxCol
			}
		}
	}
	if !hasAnchor {
		return false
	}
	if summaryRight {
		if col >= maxAnchor {
			return false
		}
		minSeen := lvl
		for cur := col + 1; cur <= maxAnchor; cur++ {
			cLvl := s.colOutlineLevelAt(cur)
			if cLvl < minSeen {
				if s.colCollapsedAt(cur) {
					return true
				}
				minSeen = cLvl
				if cLvl == 0 {
					break
				}
			}
		}
		return false
	}
	if col <= minAnchor {
		return false
	}
	minSeen := lvl
	for cur := col - 1; cur >= minAnchor; cur-- {
		cLvl := s.colOutlineLevelAt(cur)
		if cLvl < minSeen {
			if s.colCollapsedAt(cur) {
				return true
			}
			minSeen = cLvl
			if cLvl == 0 {
				break
			}
		}
	}
	return false
}

// xlsxEffectiveColWidthPt 返回指定列的有效排版宽度（隐藏列或折叠大纲子列返回0，未设置返回工作表默认列宽）
// 入参: s 目标工作表, col 零基列号, defColW 默认列宽磅值
// 返回: float64 列有效排版宽度（单位pt）
func xlsxEffectiveColWidthPt(s *Sheet, col int, defColW float64) float64 {
	if s.colHiddenAt(col) || xlsxIsColOutlineHidden(s, col) {
		return 0
	}
	if w, _, _, ok := s.colWidthAt(col); ok {
		if w <= 0 {
			return 0
		}
		return w
	}
	return defColW
}

// xlsxEffectiveRowHeightPt 返回指定行的有效排版高度（隐藏行、折叠大纲子行或zeroHeight未显式设高返回0）
// 入参: s 目标工作表, row 零基行号, defRowH 默认行高磅值
// 返回: float64 行有效排版高度（单位pt）
func xlsxEffectiveRowHeightPt(s *Sheet, row int, defRowH float64) float64 {
	if s.HiddenRows[row] || xlsxIsRowOutlineHidden(s, row) {
		return 0
	}
	if h, ok := s.RowHeights[row]; ok {
		if h <= 0 {
			return 0
		}
		return h
	}
	if s.ZeroHeight && (s.explicitRowHidden == nil || !s.explicitRowHidden[row]) {
		return 0
	}
	return defRowH
}

// xlsxComputeSheetLayout 计算工作表的单/多打印区域、页眉页脚动态安全边距、多区统一一致缩放与多页分页方案
// 入参: s 目标工作表, fonts 字体目录, theme 主题配色数据, sheetIdx 工作表0基索引, allSheets 工作簿全部工作表切片, definedNames 命名定义切片, externalLinks 外部链接切片, date1904 是否启用1904日期历法, pal 64色索引调色板, layOpts 全局分页渲染覆盖选项
// 返回: *xlsxSheetLayout 工作表完整分页排版布局
func xlsxComputeSheetLayout(s *Sheet, fonts *fontCatalog, theme *themeData, sheetIdx int, allSheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool, pal *[64][3]uint8, layOpts xlsxLayoutOptions) *xlsxSheetLayout {
	ps := xlsxNormalizePageSetup(s.PageSetup)
	if layOpts.showGridLines != nil {
		ps.PrintGridLines = *layOpts.showGridLines
	} else if ps.GridLinesSet != nil && !*ps.GridLinesSet {
		ps.PrintGridLines = false
	}
	if layOpts.showComments != nil {
		if !*layOpts.showComments {
			ps.CellComments = "none"
		} else if ps.CellComments == "" || strings.EqualFold(ps.CellComments, "none") {
			ps.CellComments = "asDisplayed"
		}
	}
	if layOpts.fitToWidth > 0 && !ps.FitToPage && !ps.hasFitToWidth && (ps.Scale == 0 || ps.Scale == 100) {
		ps.FitToPage = true
		ps.FitToWidth = layOpts.fitToWidth
		ps.hasFitToWidth = true
		if !ps.hasFitToHeight {
			ps.FitToHeight = 0
			ps.hasFitToHeight = true
		}
	}
	pageW, pageH := ps.PaperWidth, ps.PaperHeight
	naturallyLandscape := false
	if !ps.HasCustomPaperSize {
		if dims, ok := xlsxPaperSizes[ps.PaperSize]; ok && dims[0] > dims[1] {
			naturallyLandscape = true
		}
	}
	if ps.Landscape && pageW < pageH {
		pageW, pageH = pageH, pageW
	} else if !ps.Landscape && pageW > pageH && !ps.HasCustomPaperSize && !naturallyLandscape {
		pageW, pageH = pageH, pageW
	}
	computeEffMargins := func(sc float64) (float64, float64) {
		mT, mB := ps.MarginTop, ps.MarginBottom
		hdrH, ftrH := xlsxMeasureSheetMaxHFHeights(s, ps, sc, pageW, pageH, fonts, theme, layOpts.locale, layOpts.dateFormat, layOpts.timeFormat)
		if hdrH > 0 {
			needT := math.Max(ps.MarginHeader, 2.0) + hdrH + 4.0
			if needT > mT {
				mT = math.Min(needT, pageH*0.4)
			}
		}
		if ftrH > 0 {
			needB := math.Max(ps.MarginFooter, 2.0) + ftrH + 4.0
			if needB > mB {
				mB = math.Min(needB, pageH*0.4)
			}
		}
		return mT, mB
	}
	effMarginT, effMarginB := computeEffMargins(1.0)
	if s.IsChartSheet {
		chartScale := 1.0
		if ps.Scale > 0 {
			pct := ps.Scale
			if pct < 10 {
				pct = 10
			} else if pct > 400 {
				pct = 400
			}
			chartScale = float64(pct) / 100.0
		}
		effMarginT, effMarginB = computeEffMargins(chartScale)
		return &xlsxSheetLayout{
			pageW:     pageW,
			pageH:     pageH,
			marginL:   ps.MarginLeft,
			marginT:   effMarginT,
			marginR:   ps.MarginRight,
			marginB:   effMarginB,
			marginHdr: ps.MarginHeader,
			marginFtr: ps.MarginFooter,
			scale:     chartScale,
			slices:    []xlsxPageSlice{{isChartPage: true}},
		}
	}
	var cfEffects map[xlsxMergeKey]*xlsxCFCellEffect
	if len(s.ConditionalFormats) > 0 {
		cfEffects = xlsxEvaluateConditionalFormats(s, sheetIdx, allSheets, definedNames, externalLinks, date1904, layOpts.clock)
	}
	var afHiddenRows map[int]bool
	if layOpts.evaluateAutoFilter {
		afHiddenRows = xlsxEvaluateAutoFilterRows(s, layOpts.styles, cfEffects, layOpts.clock)
	}
	isRowHiddenEff := func(r int) bool {
		if layOpts.evaluateAutoFilter {
			if afHiddenRows[r] {
				return true
			}
			if s.HiddenRows[r] && !s.filterHiddenRows[r] {
				return true
			}
			return xlsxIsRowOutlineHidden(s, r)
		}
		return s.HiddenRows[r] || xlsxIsRowOutlineHidden(s, r)
	}
	mdw := xlsxMeasureMDW(fonts, s.normalFontFamily, s.normalFontSize)
	defColW := s.DefaultColWidth
	if s.defaultColWidthChars > 0 && math.Abs(s.DefaultColWidth-s.loadedDefColWidthPt) < 1e-6 {
		defColW = xlsxColWidthCharsToPt(s.defaultColWidthChars, mdw)
	} else if s.BaseColWidthChars > 0 && math.Abs(s.DefaultColWidth-s.loadedDefColWidthPt) < 1e-6 {
		defColW = xlsxBaseColWidthToPt(s.BaseColWidthChars, mdw)
	}
	if defColW <= 0 {
		defColW = xlsxDefaultColWidthPt
	}
	defRowH := s.DefaultRowHeight
	if defRowH <= 0 {
		defRowH = xlsxDefaultRowHeightPt
	}
	if !s.DefaultRowHeightCustom {
		if s.ThickTop {
			defRowH += 0.75
		}
		if s.ThickBottom {
			defRowH += 0.75
		}
	}
	outlineHiddenCols := xlsxOutlineHiddenAxis(s.CollapsedCols, s.ColOutlineLevels, s.OutlineSummaryRight == nil || *s.OutlineSummaryRight, xlsxMaxColIdx)
	effColW := func(c int) float64 {
		if s.colHiddenAt(c) || outlineHiddenCols[c] || (len(s.colRangeMetas) > 0 && xlsxIsColOutlineHidden(s, c)) {
			return 0
		}
		if w, cw, lp, ok := s.colWidthAt(c); ok {
			if w <= 0 {
				return 0
			}
			if cw > 0 && math.Abs(w-lp) < 1e-6 {
				return xlsxColWidthCharsToPt(cw, mdw)
			}
			return w
		}
		return defColW
	}
	unhiddenColW := func(c int) float64 {
		if w, cw, lp, ok := s.colWidthAt(c); ok && w > 0 {
			if cw > 0 && math.Abs(w-lp) < 1e-6 {
				return xlsxColWidthCharsToPt(cw, mdw)
			}
			return w
		}
		return defColW
	}
	effRowH := func(r int) float64 {
		if isRowHiddenEff(r) {
			return 0
		}
		if h, ok := s.RowHeights[r]; ok {
			if h <= 0 {
				return 0
			}
			return h
		}
		if s.ZeroHeight && (s.explicitRowHidden == nil || !s.explicitRowHidden[r]) {
			return 0
		}
		return defRowH
	}
	unhiddenRowH := func(r int) float64 {
		if h, ok := s.RowHeights[r]; ok && h > 0 {
			return h
		}
		return defRowH
	}
	availW := pageW - ps.MarginLeft - ps.MarginRight
	availH := pageH - effMarginT - effMarginB
	if availW < 36 {
		availW = 36
	}
	if availH < 36 {
		availH = 36
	}
	minRow, maxRow, minCol, maxCol := 0, -1, 0, -1
	found := false
	expand := func(r, c int) {
		if r < 0 || c < 0 {
			return
		}
		if !found {
			minRow, maxRow, minCol, maxCol = r, r, c, c
			found = true
			return
		}
		if r < minRow {
			minRow = r
		}
		if r > maxRow {
			maxRow = r
		}
		if c < minCol {
			minCol = c
		}
		if c > maxCol {
			maxCol = c
		}
	}
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if cell.Text != "" || cell.Raw != "" || len(cell.RichText) > 0 || (cell.Image != nil && (len(cell.Image.Data) > 0 || cell.Image.Source != "")) || cell.IsCheckbox || xlsxHasAnyFill(cell.Style) || xlsxHasAnyBorder(cell.Style) || (cell.Style != nil && strings.EqualFold(cell.Style.HAlign, "centerContinuous")) {
				expand(r, c)
			}
		}
	}
	for _, m := range s.Merges {
		expand(m.StartRow, m.StartCol)
		expand(m.EndRow, m.EndCol)
	}
	for _, tbl := range s.Tables {
		expand(tbl.Ref.StartRow, tbl.Ref.StartCol)
		expand(tbl.Ref.EndRow, tbl.Ref.EndCol)
	}
	for _, pt := range s.PivotTables {
		if pt.Location.EndRow >= pt.Location.StartRow && pt.Location.EndCol >= pt.Location.StartCol {
			expand(pt.Location.StartRow, pt.Location.StartCol)
			expand(pt.Location.EndRow, pt.Location.EndCol)
		}
	}
	for _, grp := range s.SparklineGroups {
		for _, sp := range grp.Sparklines {
			if r, c, ok := xlsxParseCellRef(sp.Location); ok {
				expand(r, c)
			}
		}
	}
	safeAnchorMaxR := max(maxRow+1000, 100000)
	safeAnchorMaxC := max(maxCol+256, 16384)
	expandAnchorCoord := func(r, c int) {
		if r < 0 || c < 0 || r > safeAnchorMaxR || c > safeAnchorMaxC {
			return
		}
		expand(r, c)
	}
	expandOneCell := func(fRow, fCol int, fRowOff, fColOff, w, h float64) {
		if fRow < 0 || fCol < 0 || fRow > safeAnchorMaxR || fCol > safeAnchorMaxC {
			return
		}
		expandAnchorCoord(fRow, fCol)
		ec := fCol
		if w > 0 {
			remW := w + fColOff
			visSteps := 0
			for ec < safeAnchorMaxC && visSteps < 256 {
				cw := effColW(ec)
				if cw <= 0 {
					ec++
					continue
				}
				visSteps++
				if remW <= cw+0.5 {
					break
				}
				remW -= cw
				ec++
			}
		}
		er := fRow
		if h > 0 {
			remH := h + fRowOff
			visSteps := 0
			for er < safeAnchorMaxR && visSteps < 1024 {
				rh := effRowH(er)
				if rh <= 0 {
					er++
					continue
				}
				visSteps++
				if remH <= rh+0.5 {
					break
				}
				remH -= rh
				er++
			}
		}
		expandAnchorCoord(er, ec)
	}
	maxCustomCol := s.MaxCol
	for c := range s.ColWidths {
		if c > maxCustomCol {
			maxCustomCol = c
		}
	}
	for c := range s.HiddenCols {
		if c > maxCustomCol {
			maxCustomCol = c
		}
	}
	maxCustomRow := s.MaxRow
	for r := range s.RowHeights {
		if r > maxCustomRow {
			maxCustomRow = r
		}
	}
	for r := range s.HiddenRows {
		if r > maxCustomRow {
			maxCustomRow = r
		}
	}
	findColAtX := func(targetX float64) int {
		if targetX <= 0 {
			return 0
		}
		acc := 0.0
		for c := 0; c <= maxCustomCol && c < xlsxMaxColIdx; c++ {
			cw := effColW(c)
			if cw <= 0 {
				continue
			}
			if acc+cw >= targetX-0.5 {
				return c
			}
			acc += cw
		}
		rem := targetX - acc - 0.5
		if rem <= 0 {
			return min(maxCustomCol+1, xlsxMaxColIdx)
		}
		step := int(math.Floor(rem / math.Max(defColW, 1)))
		return min(maxCustomCol+1+step, xlsxMaxColIdx)
	}
	findRowAtY := func(targetY float64) int {
		if targetY <= 0 {
			return 0
		}
		acc := 0.0
		for r := 0; r <= maxCustomRow && r < xlsxMaxRowIdx; r++ {
			rh := effRowH(r)
			if rh <= 0 {
				continue
			}
			if acc+rh >= targetY-0.5 {
				return r
			}
			acc += rh
		}
		rem := targetY - acc - 0.5
		if rem <= 0 {
			return min(maxCustomRow+1, xlsxMaxRowIdx)
		}
		step := int(math.Floor(rem / math.Max(defRowH, 1)))
		return min(maxCustomRow+1+step, xlsxMaxRowIdx)
	}
	expandAbsolute := func(absX, absY, w, h float64) {
		x0 := math.Max(0, absX)
		y0 := math.Max(0, absY)
		x1 := x0 + math.Max(w, 1)
		y1 := y0 + math.Max(h, 1)
		sc := findColAtX(x0)
		ec := findColAtX(x1)
		sr := findRowAtY(y0)
		er := findRowAtY(y1)
		expandAnchorCoord(sr, sc)
		expandAnchorCoord(er, ec)
	}
	expandTwoCellWithEditAs := func(fRow, fCol int, fRowOff, fColOff float64, tRow, tCol int, tRowOff, tColOff float64, editAs string) {
		eaLow := strings.ToLower(strings.TrimSpace(editAs))
		if eaLow == "onecell" || eaLow == "absolute" {
			origX0 := fColOff
			for c := 0; c < fCol; c++ {
				origX0 += unhiddenColW(c)
			}
			origX1 := tColOff
			for c := 0; c < tCol; c++ {
				origX1 += unhiddenColW(c)
			}
			origY0 := fRowOff
			for r := 0; r < fRow; r++ {
				origY0 += unhiddenRowH(r)
			}
			origY1 := tRowOff
			for r := 0; r < tRow; r++ {
				origY1 += unhiddenRowH(r)
			}
			w := math.Max(origX1-origX0, 1)
			h := math.Max(origY1-origY0, 1)
			if eaLow == "absolute" {
				expandAbsolute(origX0, origY0, w, h)
				return
			}
			expandOneCell(fRow, fCol, fRowOff, fColOff, w, h)
			return
		}
		expandAnchorCoord(fRow, fCol)
		if tRow >= fRow && tCol >= fCol {
			expandAnchorCoord(tRow, tCol)
		}
	}
	for _, sl := range s.Slicers {
		if sl.Hidden || (sl.PrintObject != nil && !*sl.PrintObject) {
			continue
		}
		w, h := sl.Width, sl.Height
		if w <= 0 {
			w = 144
		}
		if h <= 0 {
			h = 160
		}
		if sl.Absolute {
			expandAbsolute(sl.AbsX, sl.AbsY, w, h)
		} else if sl.OneCell || (sl.ToCol <= sl.FromCol && sl.ToRow <= sl.FromRow) {
			expandOneCell(sl.FromRow, sl.FromCol, sl.FromRowOff, sl.FromColOff, w, h)
		} else {
			expandTwoCellWithEditAs(sl.FromRow, sl.FromCol, sl.FromRowOff, sl.FromColOff, sl.ToRow, sl.ToCol, sl.ToRowOff, sl.ToColOff, sl.EditAs)
		}
	}
	for _, tl := range s.Timelines {
		if tl.Hidden || (tl.PrintObject != nil && !*tl.PrintObject) {
			continue
		}
		w, h := tl.Width, tl.Height
		if w <= 0 {
			w = 240
		}
		if h <= 0 {
			h = 96
		}
		if tl.Absolute {
			expandAbsolute(tl.AbsX, tl.AbsY, w, h)
		} else if tl.OneCell || (tl.ToCol <= tl.FromCol && tl.ToRow <= tl.FromRow) {
			expandOneCell(tl.FromRow, tl.FromCol, tl.FromRowOff, tl.FromColOff, w, h)
		} else {
			expandTwoCellWithEditAs(tl.FromRow, tl.FromCol, tl.FromRowOff, tl.FromColOff, tl.ToRow, tl.ToCol, tl.ToRowOff, tl.ToColOff, tl.EditAs)
		}
	}
	for _, fc := range s.FormControls {
		if fc.PrintObject != nil && !*fc.PrintObject {
			continue
		}
		expandAnchorCoord(fc.FromRow, fc.FromCol)
		if fc.ToRow >= fc.FromRow && fc.ToCol >= fc.FromCol {
			expandAnchorCoord(fc.ToRow, fc.ToCol)
		}
	}
	for _, ole := range s.OLEObjects {
		if ole.Hidden || (ole.PrintObject != nil && !*ole.PrintObject) || !ole.HasAnchor || len(ole.PreviewData) == 0 {
			continue
		}
		expandAnchorCoord(ole.FromRow, ole.FromCol)
		if ole.ToRow >= ole.FromRow && ole.ToCol >= ole.FromCol {
			expandAnchorCoord(ole.ToRow, ole.ToCol)
		}
	}
	for _, ac := range s.ActiveXControls {
		if ac.Hidden || (ac.PrintObject != nil && !*ac.PrintObject) || !ac.HasAnchor || len(ac.PreviewData) == 0 {
			continue
		}
		expandAnchorCoord(ac.FromRow, ac.FromCol)
		if ac.ToRow >= ac.FromRow && ac.ToCol >= ac.FromCol {
			expandAnchorCoord(ac.ToRow, ac.ToCol)
		}
	}
	forceShowComments := layOpts.showComments != nil && *layOpts.showComments
	if strings.EqualFold(ps.CellComments, "asDisplayed") && !ps.Draft {
		for _, cm := range s.Comments {
			if cm.Threaded {
				continue
			}
			if !forceShowComments && cm.Visible != nil && !*cm.Visible {
				continue
			}
			if cm.HasAnchor {
				expandAnchorCoord(cm.FromRow, cm.FromCol)
				if cm.ToRow >= cm.FromRow && cm.ToCol >= cm.FromCol {
					expandAnchorCoord(cm.ToRow, cm.ToCol)
				}
			} else {
				expandAnchorCoord(cm.Row, cm.Col)
				expandOneCell(cm.Row, cm.Col+1, 0, 8, 96, 42)
			}
		}
	}
	for _, img := range s.Images {
		if img.Hidden || (img.PrintObject != nil && !*img.PrintObject) {
			continue
		}
		if img.Absolute {
			expandAbsolute(img.AbsX, img.AbsY, img.Width, img.Height)
		} else if img.OneCell {
			expandOneCell(img.FromRow, img.FromCol, img.FromRowOff, img.FromColOff, img.Width, img.Height)
		} else {
			expandTwoCellWithEditAs(img.FromRow, img.FromCol, img.FromRowOff, img.FromColOff, img.ToRow, img.ToCol, img.ToRowOff, img.ToColOff, img.EditAs)
		}
	}
	for _, sh := range s.Shapes {
		if sh.Hidden || (sh.PrintObject != nil && !*sh.PrintObject) {
			continue
		}
		if sh.Absolute {
			expandAbsolute(sh.AbsX, sh.AbsY, sh.Width, sh.Height)
		} else if sh.OneCell {
			expandOneCell(sh.FromRow, sh.FromCol, sh.FromRowOff, sh.FromColOff, sh.Width, sh.Height)
		} else {
			expandTwoCellWithEditAs(sh.FromRow, sh.FromCol, sh.FromRowOff, sh.FromColOff, sh.ToRow, sh.ToCol, sh.ToRowOff, sh.ToColOff, sh.EditAs)
		}
	}
	for _, sc := range s.Charts {
		if sc.Hidden || (sc.PrintObject != nil && !*sc.PrintObject) {
			continue
		}
		if sc.Absolute {
			expandAbsolute(sc.AbsX, sc.AbsY, sc.Width, sc.Height)
		} else if sc.OneCell {
			expandOneCell(sc.FromRow, sc.FromCol, sc.FromRowOff, sc.FromColOff, sc.Width, sc.Height)
		} else {
			expandTwoCellWithEditAs(sc.FromRow, sc.FromCol, sc.FromRowOff, sc.FromColOff, sc.ToRow, sc.ToCol, sc.ToRowOff, sc.ToColOff, sc.EditAs)
		}
	}
	for _, dr := range s.drawings {
		if dr.hidden || dr.noPrint {
			continue
		}
		if dr.anchorMode == 2 {
			expandAbsolute(dr.absX, dr.absY, dr.width, dr.height)
		} else if dr.anchorMode == 1 {
			expandOneCell(dr.fromRow, dr.fromCol, dr.fromRowOff, dr.fromColOff, dr.width, dr.height)
		} else if dr.anchorMode == 0 {
			expandTwoCellWithEditAs(dr.fromRow, dr.fromCol, dr.fromRowOff, dr.fromColOff, dr.toRow, dr.toCol, dr.toRowOff, dr.toColOff, dr.editAs)
		}
	}
	var printAreas []CellRange
	if len(ps.PrintAreas) > 0 {
		printAreas = make([]CellRange, 0, len(ps.PrintAreas))
		for _, pa := range ps.PrintAreas {
			sr := max(0, pa.StartRow)
			er := max(sr, pa.EndRow)
			sc := max(0, pa.StartCol)
			ec := max(sc, pa.EndCol)
			if er-sr > 1000 {
				if !found {
					er = sr
				} else if er > maxRow {
					er = max(sr, maxRow)
				}
			}
			if ec-sc > 256 {
				if !found {
					ec = sc
				} else if ec > maxCol {
					ec = max(sc, maxCol)
				}
			}
			printAreas = append(printAreas, CellRange{StartRow: sr, StartCol: sc, EndRow: er, EndCol: ec})
		}
	} else if found {
		if minRow > 0 {
			minRow = 0
		}
		if minCol > 0 {
			minCol = 0
		}
		printAreas = []CellRange{{StartRow: minRow, StartCol: minCol, EndRow: maxRow, EndCol: maxCol}}
	}
	mergeMap := make(map[xlsxMergeKey]CellRange, len(s.Merges))
	mergeCoverMap := make(map[xlsxMergeKey]bool, len(s.Merges)*2)
	for _, m := range s.Merges {
		mergeMap[xlsxMergeKey{row: m.StartRow, col: m.StartCol}] = m
		span := (m.EndRow - m.StartRow + 1) * (m.EndCol - m.StartCol + 1)
		if span <= 4096 {
			for mr := m.StartRow; mr <= m.EndRow; mr++ {
				for mc := m.StartCol; mc <= m.EndCol; mc++ {
					mergeCoverMap[xlsxMergeKey{row: mr, col: mc}] = true
				}
			}
		}
	}
	defLatin, defEA, defCS := xlsxResolveCellFont(s.normalFontFamily, "minor", theme)
	showZeros := s.View.ShowZeros == nil || *s.View.ShowZeros
	showFormulas := s.View.ShowFormulas
	errDisplayMode := strings.ToLower(strings.TrimSpace(ps.Errors))
	isRowCustom := func(r int) bool {
		if s.CustomRowHeights[r] {
			return true
		}
		if s.autoRowHeights[r] {
			return false
		}
		if s.DefaultRowHeightCustom {
			if _, hasH := s.RowHeights[r]; !hasH {
				return true
			}
		}
		if s.CustomRowHeights != nil {
			return false
		}
		_, explicit := s.RowHeights[r]
		return explicit
	}
	computeCellNeededHeight := func(r, c int, cellW float64, minC, maxC int, colWFn func(int) float64, isMerged bool) float64 {
		cell := s.Cell(r, c)
		st := s.effectiveCellStyle(r, c)
		cf := cfEffects[xlsxMergeKey{row: r, col: c}]
		var ov *xlsxTableOverlay
		if len(s.Tables) > 0 {
			ov = xlsxResolveTableOverlay(s, r, c, theme, layOpts.styles)
		}
		if ov == nil && len(s.PivotTables) > 0 {
			ov = xlsxResolvePivotOverlay(s, r, c, theme, layOpts.styles)
		}
		displayText := cell.Text
		useRich := len(cell.RichText) > 0
		if showFormulas && cell.Formula != "" {
			displayText = "=" + strings.TrimPrefix(cell.Formula, "=")
			useRich = false
		} else if cell.Type == CellError {
			switch errDisplayMode {
			case "blank":
				displayText = ""
				useRich = false
			case "dash":
				displayText = "--"
				useRich = false
			case "na":
				displayText = "#N/A"
				useRich = false
			}
		} else if !showZeros && cell.Type == CellNumber {
			if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && rawF == 0 {
				displayText = ""
				useRich = false
			}
		} else if !useRich {
			ovFmt := ""
			if ov != nil && ov.numFmt != "" {
				ovFmt = ov.numFmt
			}
			if cf != nil && cf.style != nil && cf.style.NumFmt != "" {
				ovFmt = cf.style.NumFmt
			}
			if ovFmt != "" {
				if cell.Type == CellNumber || cell.Type == CellDate {
					if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
						displayText = xlsxFormatNumberFull(rawF, 0, ovFmt, date1904, pal).text
					}
				} else if cell.Type == CellString {
					displayText = xlsxFormatTextValue(cell.Raw, ovFmt, pal).text
				}
			}
		}
		if cell.Image != nil && len(cell.Image.Data) > 0 {
			imgH := 0.0
			switch cell.Image.Sizing {
			case 3:
				if cell.Image.Height > 0 {
					imgH = cell.Image.Height*72.0/96.0 + 2*xlsxCellPadYPt
				}
			case 2:
				if icfg, _, derr := baseimg.DecodeConfig(cell.Image.Data); derr == nil && icfg.Height > 0 {
					imgH = float64(icfg.Height)*72.0/96.0 + 2*xlsxCellPadYPt
				}
			}
			if displayText == "" && !useRich {
				return imgH
			}
			if imgH > 0 && displayText == "" {
				return imgH
			}
		}
		if displayText == "" && !useRich {
			return 0
		}
		lat, ea, cs := defLatin, defEA, defCS
		sz := xlsxDefaultFontSizePt
		if s.normalFontSize > 0 {
			sz = s.normalFontSize
		}
		bold, italic, wrap := false, false, false
		rot, indent := 0, 0
		hAlign := ""
		effNumFmt := ""
		if st != nil {
			lat, ea, cs = xlsxResolveCellFont(st.FontFamily, st.FontScheme, theme)
			if st.FontSize > 0 {
				sz = st.FontSize
			}
			bold = st.Bold
			italic = st.Italic
			wrap = st.WrapText
			rot = st.TextRotation
			indent = st.Indent
			hAlign = strings.ToLower(st.HAlign)
			effNumFmt = st.NumFmt
			if effNumFmt == "" && st.NumFmtID > 0 {
				effNumFmt = xlsxBuiltinNumFmts[st.NumFmtID]
			}
		}
		if ov != nil {
			if ov.numFmt != "" {
				effNumFmt = ov.numFmt
			}
			if ov.fontFamily != "" && (st == nil || !st.hasExplicitFnt || st.FontFamily == "") {
				lat, ea, cs = xlsxResolveCellFont(ov.fontFamily, "", theme)
			}
			if ov.fontSize > 0 && (st == nil || !st.hasExplicitFnt || st.FontSize <= 0) {
				sz = ov.fontSize
			}
			if ov.hasBold && (st == nil || !st.hasExplicitFnt) {
				bold = ov.bold
			}
			if ov.hasItalic && (st == nil || !st.hasExplicitFnt) {
				italic = ov.italic
			}
		}
		if cf != nil && cf.style != nil {
			if cf.style.NumFmt != "" {
				effNumFmt = cf.style.NumFmt
			}
			if cf.style.FontFamily != "" {
				lat, ea, cs = xlsxResolveCellFont(cf.style.FontFamily, "", theme)
			}
			if cf.style.FontSize > 0 {
				sz = cf.style.FontSize
			}
			if cf.style.Bold != nil {
				bold = *cf.style.Bold
			}
			if cf.style.Italic != nil {
				italic = *cf.style.Italic
			}
		}
		if hAlign == "justify" || hAlign == "distributed" {
			wrap = true
		}
		if !isMerged && hAlign == "centercontinuous" {
			for nc := c + 1; nc <= maxC; nc++ {
				if mergeCoverMap[xlsxMergeKey{row: r, col: nc}] {
					break
				}
				ncell := s.Cell(r, nc)
				if ncell.Text != "" || len(ncell.RichText) > 0 {
					break
				}
				nst := s.effectiveCellStyle(r, nc)
				if nst == nil || !strings.EqualFold(nst.HAlign, "centerContinuous") {
					break
				}
				cellW += colWFn(nc)
			}
		}
		iconOff := 0.0
		if cf != nil && cf.iconSet != nil {
			iconOff = math.Min(math.Max(sz, 8.0), 11.0) + 2.0
		}
		indentPt := 0.0
		if indent > 0 && hAlign != "center" && hAlign != "centercontinuous" {
			indentUnit := math.Max(sz*0.85, fonts.measureText(lat, bold, italic, sz, "   "))
			indentPt = float64(indent) * indentUnit
		}
		totalIndent := indentPt
		if hAlign == "distributed" {
			totalIndent = 2 * indentPt
		}
		availW := math.Max(cellW-2*xlsxCellPadXPt-iconOff-totalIndent, sz)
		if rot == 255 {
			maxColH := 0.0
			if useRich {
				curH := 0.0
				for _, rr := range cell.RichText {
					rFS := rr.FontSize
					if rFS <= 0 {
						rFS = sz
					}
					rLat, rEA, rCS := lat, ea, cs
					if rr.FontFamily != "" || rr.FontScheme != "" {
						rLat, rEA, rCS = xlsxResolveCellFont(rr.FontFamily, rr.FontScheme, theme)
					}
					rBold, rItalic := rr.Bold, rr.Italic
					if rr.inheritBase && st != nil {
						rBold, rItalic = st.Bold, st.Italic
					}
					for _, rn := range strings.ReplaceAll(strings.ReplaceAll(rr.Text, "\r\n", "\n"), "\r", "\n") {
						if rn == '\n' {
							if curH > maxColH {
								maxColH = curH
							}
							curH = 0
							continue
						}
						fam := rLat
						if isCJKRune(rn) {
							fam = rEA
						} else if bt := classifyBiDiRune(rn); bt == bidiR || bt == bidiAL {
							fam = rCS
						}
						vm := fonts.measureVerticalRune(fam, 0, rBold, rItalic, rFS, rn, "vert", "")
						step := math.Max(vm.Step, rFS*1.15)
						curH += step
					}
				}
				if curH > maxColH {
					maxColH = curH
				}
			} else {
				cols := strings.Split(strings.ReplaceAll(strings.ReplaceAll(displayText, "\r\n", "\n"), "\r", "\n"), "\n")
				for _, colStr := range cols {
					curH := 0.0
					for _, rn := range colStr {
						fam := lat
						if isCJKRune(rn) {
							fam = ea
						} else if bt := classifyBiDiRune(rn); bt == bidiR || bt == bidiAL {
							fam = cs
						}
						vm := fonts.measureVerticalRune(fam, 0, bold, italic, sz, rn, "vert", "")
						curH += math.Max(vm.Step, sz*1.15)
					}
					if curH > maxColH {
						maxColH = curH
					}
				}
			}
			return maxColH + 2*xlsxCellPadYPt
		}
		if rot > 0 && rot <= 180 {
			deg := float64(rot)
			if rot > 90 {
				deg = float64(rot - 90)
			}
			rad := deg * math.Pi / 180.0
			tw := 0.0
			th := 0.0
			rotWrapW := 0.0
			if wrap && rot != 90 && rot != 180 && math.Cos(rad) > 0.15 {
				rotWrapW = math.Max(availW/math.Cos(rad), sz*2)
			}
			if useRich {
				rlines := xlsxLayoutRichRuns(fonts, theme, cell.RichText, st, lat, ea, cs, sz, gfxgo.Black, rotWrapW, rotWrapW > 0)
				for _, rl := range rlines {
					if rl.width > tw {
						tw = rl.width
					}
					th += rl.height
				}
			} else {
				var rawLines []string
				if rotWrapW > 0 {
					rawLines = xlsxWrapScriptText(fonts, lat, ea, cs, bold, italic, sz, displayText, rotWrapW, true)
				} else if wrap {
					rawLines = strings.Split(strings.ReplaceAll(strings.ReplaceAll(displayText, "\r\n", "\n"), "\r", "\n"), "\n")
				} else {
					rawLines = []string{strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(displayText, "\r\n", " "), "\r", " "), "\n", " ")}
				}
				for _, rl := range rawLines {
					w := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, sz, rl)
					if w > tw {
						tw = w
					}
				}
				th = float64(max(1, len(rawLines))) * sz * 1.25
			}
			return tw*math.Sin(rad) + th*math.Cos(rad) + 2*xlsxCellPadYPt
		}
		rubyExtra := 0.0
		if rot == 0 && strings.TrimSpace(cell.Phonetic) != "" {
			rubyFS := math.Max(sz*0.48, 3.0)
			rubyExtra = rubyFS * 1.15
		}
		imgExtra := 0.0
		if cell.Image != nil && len(cell.Image.Data) > 0 {
			switch cell.Image.Sizing {
			case 3:
				if cell.Image.Height > 0 {
					imgExtra = cell.Image.Height*72.0/96.0 + 2*xlsxCellPadYPt
				}
			case 2:
				if icfg, _, derr := baseimg.DecodeConfig(cell.Image.Data); derr == nil && icfg.Height > 0 {
					imgExtra = float64(icfg.Height)*72.0/96.0 + 2*xlsxCellPadYPt
				}
			}
		}
		if useRich {
			richRuns := cell.RichText
			if !wrap {
				flat := make([]CellRichRun, len(richRuns))
				for ri, rr := range richRuns {
					cp := rr
					cp.Text = strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(cp.Text, "\r\n", " "), "\r", " "), "\n", " ")
					flat[ri] = cp
				}
				richRuns = flat
			}
			rlines := xlsxLayoutRichRuns(fonts, theme, richRuns, st, lat, ea, cs, sz, gfxgo.Black, availW, wrap)
			needed := 2*xlsxCellPadYPt + rubyExtra
			for _, rl := range rlines {
				needed += rl.height
			}
			return math.Max(needed, imgExtra)
		}
		_, _, lh := xlsxCellLineMetrics(fonts, lat, ea, bold, italic, sz)
		lineH := math.Max(lh, sz*1.2)
		nLines := 1
		if wrap && (cell.Type != CellNumber && cell.Type != CellDate || xlsxCanWrapFormattedNumber(displayText, effNumFmt)) {
			lines := xlsxWrapScriptText(fonts, lat, ea, cs, bold, italic, sz, displayText, availW, true)
			if len(lines) > 1 {
				nLines = len(lines)
			}
		}
		return math.Max(float64(nLines)*lineH+2*xlsxCellPadYPt+rubyExtra, imgExtra)
	}
	computeRowNeededHeight := func(r, minC, maxC int, colWFn func(int) float64) float64 {
		baseH := effRowH(r)
		if baseH <= 0 {
			return 0
		}
		if isRowCustom(r) {
			return baseH
		}
		rowCells := s.Rows[r]
		if len(rowCells) == 0 {
			return baseH
		}
		bestH := baseH
		for c, cell := range rowCells {
			if c < minC || c > maxC || (cell.Text == "" && len(cell.RichText) == 0 && (cell.Image == nil || len(cell.Image.Data) == 0) && !(showFormulas && cell.Formula != "")) {
				continue
			}
			if mergeCoverMap[xlsxMergeKey{row: r, col: c}] {
				continue
			}
			cellW := colWFn(c)
			if needed := computeCellNeededHeight(r, c, cellW, minC, maxC, colWFn, false); needed > bestH {
				bestH = needed
			}
		}
		if bestH > xlsxMaxAutoRowHeightPt {
			bestH = xlsxMaxAutoRowHeightPt
		}
		return bestH
	}
	useFit := ps.FitToPage
	fitW := ps.FitToWidth
	fitH := ps.FitToHeight
	if useFit && !ps.hasFitToWidth && fitW == 0 && !ps.hasFitToHeight && fitH == 0 {
		fitW, fitH = 1, 1
	}
	disableAutoBreaks := ps.AutoPageBreaks != nil && !*ps.AutoPageBreaks && !useFit
	repRowsBounds := [2]int{-1, -1}
	if rr0, rr1, ok := xlsxParseRepeatRows(ps.RepeatRows); ok {
		repRowsBounds = [2]int{rr0, rr1}
	}
	repColsBounds := [2]int{-1, -1}
	if rc0, rc1, ok := xlsxParseRepeatCols(ps.RepeatCols); ok {
		repColsBounds = [2]int{rc0, rc1}
	}
	type preparedArea struct {
		minRow     int
		maxRow     int
		minCol     int
		maxCol     int
		colWidths  []float64
		rowHeights []float64
		colOff     []float64
		rowOff     []float64
		repRowH    map[int]float64
		repColW    map[int]float64
		rowBrkMap  map[int]bool
		colBrkMap  map[int]bool
		rowBreaks  []SheetPageBreak
		colBreaks  []SheetPageBreak
	}
	prepared := make([]preparedArea, 0, len(printAreas))
	for _, area := range printAreas {
		minRow := max(0, area.StartRow)
		maxRow := max(minRow, area.EndRow)
		minCol := max(0, area.StartCol)
		maxCol := max(minCol, area.EndCol)
		numCols := maxCol - minCol + 1
		numRows := maxRow - minRow + 1
		colWidths := make([]float64, numCols)
		for i := 0; i < numCols; i++ {
			colWidths[i] = effColW(minCol + i)
		}
		colWLookup := func(c int) float64 {
			if c >= minCol && c <= maxCol {
				return colWidths[c-minCol]
			}
			return effColW(c)
		}
		rowHeights := make([]float64, numRows)
		for i := 0; i < numRows; i++ {
			rowHeights[i] = computeRowNeededHeight(minRow+i, minCol, maxCol, colWLookup)
		}
		repRowH := make(map[int]float64)
		if repRowsBounds[0] >= 0 && repRowsBounds[1] >= repRowsBounds[0] {
			for r := repRowsBounds[0]; r <= repRowsBounds[1]; r++ {
				if r >= minRow && r <= maxRow {
					repRowH[r] = rowHeights[r-minRow]
				} else {
					repRowH[r] = computeRowNeededHeight(r, minCol, maxCol, colWLookup)
				}
			}
		}
		repColW := make(map[int]float64)
		if repColsBounds[0] >= 0 && repColsBounds[1] >= repColsBounds[0] {
			for c := repColsBounds[0]; c <= repColsBounds[1]; c++ {
				if c >= minCol && c <= maxCol {
					repColW[c] = colWidths[c-minCol]
				} else {
					repColW[c] = effColW(c)
				}
			}
		}
		colOff := make([]float64, numCols+1)
		for i := 0; i < numCols; i++ {
			colOff[i+1] = colOff[i] + colWidths[i]
		}
		rowOff := make([]float64, numRows+1)
		for i := 0; i < numRows; i++ {
			rowOff[i+1] = rowOff[i] + rowHeights[i]
		}
		rowBrkMap := xlsxFilterBreaksForSpan(s.RowBreaks, minCol, maxCol)
		colBrkMap := xlsxFilterBreaksForSpan(s.ColBreaks, minRow, maxRow)
		prepared = append(prepared, preparedArea{
			minRow:     minRow,
			maxRow:     maxRow,
			minCol:     minCol,
			maxCol:     maxCol,
			colWidths:  colWidths,
			rowHeights: rowHeights,
			colOff:     colOff,
			rowOff:     rowOff,
			repRowH:    repRowH,
			repColW:    repColW,
			rowBrkMap:  rowBrkMap,
			colBrkMap:  colBrkMap,
			rowBreaks:  s.RowBreaks,
			colBreaks:  s.ColBreaks,
		})
	}
	if layOpts.autoLandscape && !ps.Landscape && !s.hasExplicitOrientation && pageW < pageH && len(prepared) > 0 {
		maxContentW := 0.0
		for _, pa := range prepared {
			if len(pa.colOff) > 0 && pa.colOff[len(pa.colOff)-1] > maxContentW {
				maxContentW = pa.colOff[len(pa.colOff)-1]
			}
		}
		portraitAvailW := math.Max(36, pageW-ps.MarginLeft-ps.MarginRight)
		if maxContentW > portraitAvailW+0.5 {
			pageW, pageH = pageH, pageW
			effMarginT, effMarginB = computeEffMargins(1.0)
			availW = math.Max(36, pageW-ps.MarginLeft-ps.MarginRight)
			availH = math.Max(36, pageH-effMarginT-effMarginB)
		}
	}
	baseHeadingRowW := xlsxHeadingRowWidthPt
	if ps.PrintHeadings {
		maxRowNum := 1
		for _, pa := range prepared {
			if pa.maxRow+1 > maxRowNum {
				maxRowNum = pa.maxRow + 1
			}
		}
		lbl := strconv.Itoa(maxRowNum)
		lblW := 0.0
		if fonts != nil {
			lblW = fonts.measureText(defLatin, false, false, 9.0, lbl)
		} else {
			lblW = xlsxEstimateTextLineWidthPt(lbl, 9.0, false)
		}
		if lblW+8.0 > baseHeadingRowW {
			baseHeadingRowW = math.Ceil(lblW + 8.0)
		}
	}
	showOutline := layOpts.showOutlineSymbols != nil && *layOpts.showOutlineSymbols && (s.View.ShowOutlineSymbols == nil || *s.View.ShowOutlineSymbols)
	maxRowOL, maxColOL := 0, 0
	if showOutline {
		for _, lv := range s.RowOutlineLevels {
			if lv > maxRowOL {
				maxRowOL = lv
			}
		}
		for _, lv := range s.ColOutlineLevels {
			if lv > maxColOL {
				maxColOL = lv
			}
		}
		for _, rm := range s.colRangeMetas {
			if rm.outline > maxColOL {
				maxColOL = rm.outline
			}
		}
		if maxRowOL > 8 {
			maxRowOL = 8
		}
		if maxColOL > 8 {
			maxColOL = 8
		}
	}
	baseOutlineRowW := 0.0
	baseOutlineColH := 0.0
	if maxRowOL > 0 {
		baseOutlineRowW = float64(maxRowOL+1) * 10.0
	}
	if maxColOL > 0 {
		baseOutlineColH = float64(maxColOL+1) * 10.0
	}
	effAvailForScale := func(sc float64) (float64, float64) {
		mT, mB := computeEffMargins(sc)
		aw := math.Max(36, pageW-ps.MarginLeft-ps.MarginRight)
		ah := math.Max(36, pageH-mT-mB)
		if ps.PrintHeadings {
			aw = math.Max(24, aw-baseHeadingRowW*sc)
			ah = math.Max(24, ah-xlsxHeadingColHeightPt*sc)
		}
		if baseOutlineRowW > 0 {
			aw = math.Max(24, aw-baseOutlineRowW*sc)
		}
		if baseOutlineColH > 0 {
			ah = math.Max(24, ah-baseOutlineColH*sc)
		}
		return aw, ah
	}
	commonScale := 1.0
	areaKeepRowBrk := make([]bool, len(prepared))
	areaKeepColBrk := make([]bool, len(prepared))
	if useFit {
		if len(prepared) > 0 {
			commonPct := 100
			for aIdx, pa := range prepared {
				useColBrk := fitW > 1 && len(pa.colBrkMap) > 0
				if useColBrk {
					awMin, _ := effAvailForScale(0.1)
					if len(xlsxBuildAxisPages(pa.minCol, pa.maxCol, pa.colWidths, 0.1, awMin, pa.colBrkMap, repColsBounds, pa.repColW, 0, false)) > fitW {
						useColBrk = false
					}
				}
				useRowBrk := fitH > 1 && len(pa.rowBrkMap) > 0
				if useRowBrk {
					_, ahMin := effAvailForScale(0.1)
					if len(xlsxBuildAxisPages(pa.minRow, pa.maxRow, pa.rowHeights, 0.1, ahMin, pa.rowBrkMap, repRowsBounds, pa.repRowH, 0, false)) > fitH {
						useRowBrk = false
					}
				}
				areaKeepColBrk[aIdx] = useColBrk
				areaKeepRowBrk[aIdx] = useRowBrk
				fitsAt := func(sc float64) bool {
					aw, ah := effAvailForScale(sc)
					if fitW > 0 {
						var cBrk map[int]bool
						cFitPass := 0
						if fitW == 1 {
							cFitPass = 1
						} else if useColBrk {
							cBrk = pa.colBrkMap
						}
						cp := xlsxBuildAxisPages(pa.minCol, pa.maxCol, pa.colWidths, sc, aw, cBrk, repColsBounds, pa.repColW, cFitPass, false)
						if len(cp) > fitW {
							return false
						}
					}
					if fitH > 0 {
						var rBrk map[int]bool
						rFitPass := 0
						if fitH == 1 {
							rFitPass = 1
						} else if useRowBrk {
							rBrk = pa.rowBrkMap
						}
						rp := xlsxBuildAxisPages(pa.minRow, pa.maxRow, pa.rowHeights, sc, ah, rBrk, repRowsBounds, pa.repRowH, rFitPass, false)
						if len(rp) > fitH {
							return false
						}
					}
					return true
				}
				areaPct := 100
				if fitsAt(1.0) {
					areaPct = 100
				} else if !fitsAt(0.1) {
					areaPct = 10
				} else {
					lo, hi := 10, 100
					for lo < hi {
						mid := (lo + hi + 1) / 2
						if fitsAt(float64(mid) / 100.0) {
							lo = mid
						} else {
							hi = mid - 1
						}
					}
					areaPct = lo
				}
				if areaPct < commonPct {
					commonPct = areaPct
				}
			}
			commonScale = float64(commonPct) / 100.0
		}
	} else if ps.Scale > 0 {
		pct := ps.Scale
		if pct < 10 {
			pct = 10
		} else if pct > 400 {
			pct = 400
		}
		commonScale = float64(pct) / 100.0
	}
	effMarginT, effMarginB = computeEffMargins(commonScale)
	availH = math.Max(36, pageH-effMarginT-effMarginB)
	aw, ah := effAvailForScale(commonScale)
	rowFitPass := 0
	colFitPass := 0
	if useFit && fitH == 1 {
		rowFitPass = 1
	}
	if useFit && fitW == 1 {
		colFitPass = 1
	}
	headingW, headingH := 0.0, 0.0
	if ps.PrintHeadings {
		headingW = baseHeadingRowW * commonScale
		headingH = xlsxHeadingColHeightPt * commonScale
	}
	outlineRowW := baseOutlineRowW * commonScale
	outlineColH := baseOutlineColH * commonScale
	var areas []xlsxAreaMetrics
	var slices []xlsxPageSlice
	for aIdx, pa := range prepared {
		keepRowBrk := !(useFit && fitH > 0) || areaKeepRowBrk[aIdx]
		keepColBrk := !(useFit && fitW > 0) || areaKeepColBrk[aIdx]
		areas = append(areas, xlsxAreaMetrics{
			minRow:      pa.minRow,
			maxRow:      pa.maxRow,
			minCol:      pa.minCol,
			maxCol:      pa.maxCol,
			colWidths:   pa.colWidths,
			rowHeights:  pa.rowHeights,
			colOffsets:  pa.colOff,
			rowOffsets:  pa.rowOff,
			repRowH:     pa.repRowH,
			repColW:     pa.repColW,
			scale:       commonScale,
			headingRowW: headingW,
			headingColH: headingH,
			outlineRowW: outlineRowW,
			outlineColH: outlineColH,
			maxRowOL:    maxRowOL,
			maxColOL:    maxColOL,
		})
		appendSlice := func(cp, rp xlsxAxisPage) {
			var cols []int
			var cws []float64
			repCC := 0
			if cp.repEnd >= cp.repStart {
				for c := cp.repStart; c <= cp.repEnd; c++ {
					if w := pa.repColW[c]; w > 0 {
						cols = append(cols, c)
						cws = append(cws, w*commonScale)
						repCC++
					}
				}
			}
			colSubOff := 0.0
			colFullW := 0.0
			if cp.subLen > 0 && cp.start == cp.end && cp.start >= pa.minCol && cp.start <= pa.maxCol && pa.colWidths[cp.start-pa.minCol] > 0 {
				cols = append(cols, cp.start)
				cws = append(cws, cp.subLen*commonScale)
				colSubOff = cp.subOff * commonScale
				colFullW = pa.colWidths[cp.start-pa.minCol] * commonScale
			} else {
				for c := cp.start; c <= cp.end; c++ {
					if c >= pa.minCol && c <= pa.maxCol && pa.colWidths[c-pa.minCol] > 0 {
						cols = append(cols, c)
						cws = append(cws, pa.colWidths[c-pa.minCol]*commonScale)
					}
				}
			}
			var rows []int
			var rhs []float64
			repRC := 0
			if rp.repEnd >= rp.repStart {
				for r := rp.repStart; r <= rp.repEnd; r++ {
					if h := pa.repRowH[r]; h > 0 {
						rows = append(rows, r)
						rhs = append(rhs, h*commonScale)
						repRC++
					}
				}
			}
			rowSubOff := 0.0
			rowFullH := 0.0
			if rp.subLen > 0 && rp.start == rp.end && rp.start >= pa.minRow && rp.start <= pa.maxRow && pa.rowHeights[rp.start-pa.minRow] > 0 {
				rows = append(rows, rp.start)
				rhs = append(rhs, rp.subLen*commonScale)
				rowSubOff = rp.subOff * commonScale
				rowFullH = pa.rowHeights[rp.start-pa.minRow] * commonScale
			} else {
				for r := rp.start; r <= rp.end; r++ {
					if r >= pa.minRow && r <= pa.maxRow && pa.rowHeights[r-pa.minRow] > 0 {
						rows = append(rows, r)
						rhs = append(rhs, pa.rowHeights[r-pa.minRow]*commonScale)
					}
				}
			}
			slices = append(slices, xlsxPageSlice{
				areaIdx:     aIdx,
				rows:        rows,
				cols:        cols,
				rowHeights:  rhs,
				colWidths:   cws,
				bodyStartR:  rp.start,
				bodyEndR:    rp.end,
				bodyStartC:  cp.start,
				bodyEndC:    cp.end,
				repRowCount: repRC,
				repColCount: repCC,
				colSubOff:   colSubOff,
				colFullW:    colFullW,
				rowSubOff:   rowSubOff,
				rowFullH:    rowFullH,
			})
		}
		if strings.EqualFold(ps.PageOrder, "overThenDown") {
			var effRowBrk map[int]bool
			if keepRowBrk {
				effRowBrk = pa.rowBrkMap
			}
			rowPages := xlsxBuildAxisPages(pa.minRow, pa.maxRow, pa.rowHeights, commonScale, ah, effRowBrk, repRowsBounds, pa.repRowH, rowFitPass, disableAutoBreaks)
			for _, rp := range rowPages {
				var sliceColBrk map[int]bool
				if keepColBrk {
					sliceColBrk = xlsxFilterBreaksForSpan(pa.colBreaks, rp.start, rp.end)
				}
				colPages := xlsxBuildAxisPages(pa.minCol, pa.maxCol, pa.colWidths, commonScale, aw, sliceColBrk, repColsBounds, pa.repColW, colFitPass, disableAutoBreaks)
				for _, cp := range colPages {
					appendSlice(cp, rp)
				}
			}
		} else {
			var effColBrk map[int]bool
			if keepColBrk {
				effColBrk = pa.colBrkMap
			}
			colPages := xlsxBuildAxisPages(pa.minCol, pa.maxCol, pa.colWidths, commonScale, aw, effColBrk, repColsBounds, pa.repColW, colFitPass, disableAutoBreaks)
			for _, cp := range colPages {
				var sliceRowBrk map[int]bool
				if keepRowBrk {
					sliceRowBrk = xlsxFilterBreaksForSpan(pa.rowBreaks, cp.start, cp.end)
				}
				rowPages := xlsxBuildAxisPages(pa.minRow, pa.maxRow, pa.rowHeights, commonScale, ah, sliceRowBrk, repRowsBounds, pa.repRowH, rowFitPass, disableAutoBreaks)
				for _, rp := range rowPages {
					appendSlice(cp, rp)
				}
			}
		}
	}
	var commentItems []xlsxCommentPrintItem
	if strings.EqualFold(ps.CellComments, "atEnd") && !ps.Draft && len(s.Comments) > 0 {
		inPrintAreas := func(r, c int) bool {
			if len(printAreas) == 0 {
				return true
			}
			for _, pa := range printAreas {
				if r >= pa.StartRow && r <= pa.EndRow && c >= pa.StartCol && c <= pa.EndCol {
					return true
				}
			}
			return false
		}
		type commentCellGroup struct {
			row      int
			col      int
			comments []SheetComment
		}
		groupMap := make(map[xlsxMergeKey]*commentCellGroup)
		var groups []*commentCellGroup
		for _, cm := range s.Comments {
			if isRowHiddenEff(cm.Row) || s.colHiddenAt(cm.Col) || outlineHiddenCols[cm.Col] {
				continue
			}
			if !inPrintAreas(cm.Row, cm.Col) {
				continue
			}
			k := xlsxMergeKey{row: cm.Row, col: cm.Col}
			g := groupMap[k]
			if g == nil {
				g = &commentCellGroup{row: cm.Row, col: cm.Col}
				groupMap[k] = g
				groups = append(groups, g)
			}
			g.comments = append(g.comments, cm)
		}
		overThenDown := strings.EqualFold(ps.PageOrder, "overThenDown")
		sort.SliceStable(groups, func(i, j int) bool {
			if overThenDown {
				if groups[i].row != groups[j].row {
					return groups[i].row < groups[j].row
				}
				return groups[i].col < groups[j].col
			}
			if groups[i].col != groups[j].col {
				return groups[i].col < groups[j].col
			}
			return groups[i].row < groups[j].row
		})
		cAvailW := math.Max(pageW-ps.MarginLeft-ps.MarginRight-12.0, 48.0)
		cMaxH := math.Max(availH-22.0, 32.0)
		for _, g := range groups {
			ordered := make([]SheetComment, 0, len(g.comments))
			for _, cm := range g.comments {
				if cm.ParentID == "" {
					ordered = append(ordered, cm)
				}
			}
			for _, cm := range g.comments {
				if cm.ParentID != "" {
					ordered = append(ordered, cm)
				}
			}
			for ci, cm := range ordered {
				indent := 0.0
				hdr := "Cell: " + xlsxFormatCellRef(cm.Row, cm.Col)
				if ci > 0 && cm.ParentID != "" {
					indent = 12.0
					hdr = "[Reply]"
				} else if cm.ParentID != "" {
					hdr += " [Reply]"
				}
				if cm.Done {
					hdr += " [Resolved]"
				}
				if cm.Author != "" {
					hdr += " (" + cm.Author + ")"
				}
				if cm.Date != "" {
					hdr += " " + cm.Date
				}
				commentItems = append(commentItems, xlsxCommentPrintItem{
					header:   hdr,
					isHeader: true,
					indentX:  indent,
					height:   14.0,
				})
				bodyIndent := indent + 12.0
				bodyAvailW := math.Max(cAvailW-indent, 36.0)
				if len(cm.RichText) > 0 {
					rlines := xlsxLayoutRichRuns(fonts, theme, cm.RichText, nil, defLatin, defEA, defCS, 9.5, gfxgo.Black, bodyAvailW, true)
					if len(rlines) == 0 {
						commentItems = append(commentItems, xlsxCommentPrintItem{indentX: bodyIndent, height: 13.0})
					} else {
						for ri := range rlines {
							rlCopy := rlines[ri]
							commentItems = append(commentItems, xlsxCommentPrintItem{
								indentX:  bodyIndent,
								richLine: &rlCopy,
								height:   math.Max(rlCopy.height, 11.0),
							})
						}
					}
				} else {
					lines := xlsxWrapScriptText(fonts, defLatin, defEA, defCS, false, false, 9.5, strings.TrimSpace(cm.Text), bodyAvailW, true)
					if len(lines) == 0 {
						commentItems = append(commentItems, xlsxCommentPrintItem{indentX: bodyIndent, height: 13.0})
					} else {
						for _, ln := range lines {
							commentItems = append(commentItems, xlsxCommentPrintItem{
								indentX:   bodyIndent,
								plainText: ln,
								height:    13.0,
							})
						}
					}
				}
			}
			commentItems = append(commentItems, xlsxCommentPrintItem{isGap: true, height: 6.0})
		}
		start := 0
		for start < len(commentItems) {
			for start < len(commentItems) && commentItems[start].isGap {
				start++
			}
			if start >= len(commentItems) {
				break
			}
			accH := 0.0
			end := start
			for end < len(commentItems) {
				ih := commentItems[end].height
				if end > start && accH+ih > cMaxH+0.5 {
					break
				}
				accH += ih
				end++
			}
			if end <= start {
				end = start + 1
			}
			slices = append(slices, xlsxPageSlice{
				areaIdx:       -1,
				isCommentPage: true,
				commentStart:  start,
				commentEnd:    end,
			})
			start = end
		}
	}
	if len(slices) == 0 {
		slices = append(slices, xlsxPageSlice{areaIdx: -1})
	}
	return &xlsxSheetLayout{
		pageW:        pageW,
		pageH:        pageH,
		marginL:      ps.MarginLeft,
		marginT:      effMarginT,
		marginR:      ps.MarginRight,
		marginB:      effMarginB,
		marginHdr:    ps.MarginHeader,
		marginFtr:    ps.MarginFooter,
		scale:        commonScale,
		areas:        areas,
		slices:       slices,
		cfEffects:    cfEffects,
		commentItems: commentItems,
	}
}

// xlsxSlantedQuadRTL 根据单元格斜角旋转度与工作表RTL镜像开关计算Excel平行四边形四个顶点(左上/右上/右下/左下)
// 入参: rect 原始单元格矩形, rot Excel旋转角度值, maxDX 允许的最大水平切变偏移, sheetRTL 是否右至左工作表
// 返回: [4]gfxgo.Point 平行四边形四个顶点数组, float64 实际水平切变偏移量（RTL为负值）, bool 是否为有效斜角旋转
func xlsxSlantedQuadRTL(rect gfxgo.Rect, rot int, maxDX float64, sheetRTL bool) ([4]gfxgo.Point, float64, bool) {
	if !((rot >= 1 && rot <= 89) || (rot >= 91 && rot <= 179)) {
		return [4]gfxgo.Point{}, 0, false
	}
	h := rect.Height()
	if h <= 0 {
		return [4]gfxgo.Point{}, 0, false
	}
	deg := float64(rot)
	upward := true
	if rot > 90 {
		deg = float64(rot - 90)
		upward = false
	}
	rad := deg * math.Pi / 180.0
	tanV := math.Tan(rad)
	dx := maxDX
	if tanV > 1e-4 {
		dx = h / tanV
	}
	if maxDX > 0 && dx > maxDX {
		dx = maxDX
	}
	shift := dx
	if sheetRTL {
		shift = -dx
	}
	x0, y0, x1, y1 := rect.Min.X, rect.Min.Y, rect.Max.X, rect.Max.Y
	if upward {
		return [4]gfxgo.Point{
			gfxgo.Pt(x0+shift, y0),
			gfxgo.Pt(x1+shift, y0),
			gfxgo.Pt(x1, y1),
			gfxgo.Pt(x0, y1),
		}, shift, true
	}
	return [4]gfxgo.Point{
		gfxgo.Pt(x0, y0),
		gfxgo.Pt(x1, y0),
		gfxgo.Pt(x1+shift, y1),
		gfxgo.Pt(x0+shift, y1),
	}, shift, true
}

// xlsxCFIconOffset 计算条件格式图标集的图标边长与左侧预留水平避让宽度
// 入参: cellRect 单元格绘制矩形, hasIcon 是否存在条件格式图标, scale 页面缩放因子
// 返回: float64 图标边长（单位pt）, float64 左侧水平避让宽度（单位pt）
func xlsxCFIconOffset(cellRect gfxgo.Rect, hasIcon bool, scale float64) (float64, float64) {
	if !hasIcon {
		return 0, 0
	}
	iconSz := math.Min(cellRect.Height()-2*scale, 11.0*scale)
	if iconSz < 4 {
		iconSz = 4
	}
	return iconSz, iconSz + 2.0*scale
}

// xlsxAdjustTextXForCF 按对齐方式、RTL图标避让与双向正负数据条零轴智能计算文本安全横坐标
// 入参: layoutRect 单元格排版矩形, hAlign 水平对齐方式, lineW 文本行宽度, padX 水平内边距, iconOffset 图标避让宽度, indentPt 缩进宽度pt, scale 页面缩放因子, db 数据条求值参数, sheetRTL 是否右至左工作表
// 返回: float64 文本起始绘制横坐标
func xlsxAdjustTextXForCF(layoutRect gfxgo.Rect, hAlign string, lineW, padX, iconOffset, indentPt, scale float64, db *xlsxCFDataBarEval, sheetRTL bool) float64 {
	leftIcon, rightIcon := iconOffset, 0.0
	if sheetRTL {
		leftIcon, rightIcon = 0, iconOffset
	}
	textMinX := layoutRect.Min.X + padX + leftIcon + indentPt
	textMaxX := layoutRect.Max.X - padX - rightIcon - indentPt
	tx := textMinX
	switch hAlign {
	case "right":
		tx = textMaxX - lineW
		if leftIcon > 0 && tx < textMinX {
			tx = textMinX
		}
	case "center", "centercontinuous":
		availCenterW := textMaxX - textMinX
		tx = textMinX + (availCenterW-lineW)*0.5
		if leftIcon > 0 && tx < textMinX {
			tx = textMinX
		}
	}
	if db != nil && !db.hideAxis && db.zeroRatio > 0 && db.zeroRatio < 1 {
		barMinX := layoutRect.Min.X + leftIcon + 1.5*scale
		barMaxX := layoutRect.Max.X - rightIcon - 1.5*scale
		barW := math.Max(barMaxX-barMinX, 1)
		axisX := barMinX + barW*db.zeroRatio
		if db.rtl {
			axisX = barMaxX - barW*db.zeroRatio
		}
		gap := 2.0 * scale
		if db.negative {
			if !db.rtl {
				if tx < axisX+gap {
					if textMaxX-(axisX+gap) >= lineW {
						tx = math.Max(axisX+gap, textMaxX-lineW)
					} else if axisX-gap-textMinX >= lineW {
						tx = axisX - gap - lineW
					} else if tx < textMinX {
						tx = textMinX
					}
				}
			} else {
				if tx+lineW > axisX-gap {
					if axisX-gap-textMinX >= lineW {
						if hAlign == "right" {
							tx = axisX - gap - lineW
						} else {
							tx = math.Min(tx, axisX-gap-lineW)
						}
					} else if textMaxX-(axisX+gap) >= lineW {
						tx = axisX + gap
					}
				}
			}
		} else {
			if !db.rtl && hAlign == "left" && tx < axisX+gap && textMaxX-(axisX+gap) >= lineW {
				tx = axisX + gap
			} else if db.rtl && hAlign == "right" && tx+lineW > axisX-gap && axisX-gap-textMinX >= lineW {
				tx = axisX - gap - lineW
			}
		}
	}
	if rightIcon > 0 && tx+lineW > textMaxX && textMaxX-textMinX >= lineW {
		tx = textMaxX - lineW
	}
	if leftIcon > 0 && tx < textMinX && textMaxX-textMinX >= lineW {
		tx = textMinX
	}
	return tx
}

// xlsxCollectSparklineValuesOpts 按迷你图数据源公式提取数值序列并支持过滤隐藏行列单元格
// 入参: formula 迷你图数据源区域公式, curSheet 当前工作表, allSheets 工作簿全部工作表切片, includeHidden 是否包含隐藏行列数据
// 返回: []float64 数值序列切片, []bool 对应位置有效数值标志切片
func xlsxCollectSparklineValuesOpts(formula string, curSheet *Sheet, allSheets []*Sheet, sheetIdx int, definedNames []DefinedName, includeHidden bool) ([]float64, []bool) {
	ref := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(formula), "="))
	if ref == "" {
		return nil, nil
	}
	collectFromRange := func(targetSheet *Sheet, rng CellRange) ([]float64, []bool) {
		if targetSheet == nil {
			return nil, nil
		}
		var vals []float64
		var valid []bool
		for r := rng.StartRow; r <= rng.EndRow; r++ {
			if !includeHidden && (targetSheet.HiddenRows[r] || xlsxIsRowOutlineHidden(targetSheet, r)) {
				continue
			}
			for c := rng.StartCol; c <= rng.EndCol; c++ {
				if !includeHidden && (targetSheet.colHiddenAt(c) || xlsxIsColOutlineHidden(targetSheet, c)) {
					continue
				}
				cell := targetSheet.Cell(r, c)
				if cell.Type != CellNumber && cell.Type != CellDate {
					vals = append(vals, 0)
					valid = append(valid, false)
					continue
				}
				raw := strings.TrimSpace(cell.Raw)
				if fv, err := strconv.ParseFloat(raw, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
					vals = append(vals, fv)
					valid = append(valid, true)
				} else {
					vals = append(vals, 0)
					valid = append(valid, false)
				}
			}
		}
		return vals, valid
	}
	resolveNamed := func(name string) string {
		clean := strings.TrimSpace(name)
		var fallback string
		for _, dn := range definedNames {
			if strings.EqualFold(strings.TrimSpace(dn.Name), clean) && strings.TrimSpace(dn.Formula) != "" {
				if dn.HasLocalID && dn.LocalSheetID == sheetIdx {
					return strings.TrimPrefix(strings.TrimSpace(dn.Formula), "=")
				}
				if !dn.HasLocalID && fallback == "" {
					fallback = strings.TrimPrefix(strings.TrimSpace(dn.Formula), "=")
				}
			}
		}
		return fallback
	}
	parseRefStr := func(expr string) (*Sheet, CellRange, bool) {
		ts := curSheet
		rPart := expr
		if bang := strings.LastIndexByte(expr, '!'); bang > 0 {
			sName := xlsxUnquoteSheetName(expr[:bang])
			rPart = expr[bang+1:]
			ts = nil
			for _, ash := range allSheets {
				if ash != nil && strings.EqualFold(ash.Name, sName) {
					ts = ash
					break
				}
			}
			if ts == nil {
				return nil, CellRange{}, false
			}
		}
		if rng, ok := xlsxParseRangeRef(rPart); ok {
			return ts, rng, true
		}
		return nil, CellRange{}, false
	}
	ts, rng, ok := parseRefStr(ref)
	if !ok {
		if expanded := resolveNamed(ref); expanded != "" {
			ts, rng, ok = parseRefStr(expanded)
			if !ok {
				ref = expanded
			}
		}
	}
	if ok {
		return collectFromRange(ts, rng)
	}
	sheetsForEval := allSheets
	evalSI := sheetIdx
	if len(sheetsForEval) == 0 && curSheet != nil {
		sheetsForEval = []*Sheet{curSheet}
		evalSI = 0
	}
	if len(sheetsForEval) == 0 || evalSI < 0 || evalSI >= len(sheetsForEval) {
		return nil, nil
	}
	ev := xlsxNewFormulaEvalWithLinks(sheetsForEval, definedNames, nil, curSheet != nil && curSheet.date1904)
	ev.readOnly = true
	ast := ev.parseCached(ref)
	if ast == nil {
		return nil, nil
	}
	val := ev.evalExpr(ast, evalSI, 0, 0)
	if val.kind == xlsxValRef && val.ref.extLinkIdx == 0 {
		si := val.ref.sheet
		if si >= 0 && si < len(sheetsForEval) && sheetsForEval[si] != nil {
			r0, c0, r1, c1 := ev.clampRange(sheetsForEval[si], val.ref)
			return collectFromRange(sheetsForEval[si], CellRange{StartRow: r0, StartCol: c0, EndRow: r1, EndCol: c1})
		}
		return nil, nil
	}
	if val.kind == xlsxValArray && len(val.items) > 0 {
		vals := make([]float64, len(val.items))
		valid := make([]bool, len(val.items))
		for i, item := range val.items {
			if item.kind == xlsxValNum && isFiniteFloat(item.num) {
				vals[i] = item.num
				valid[i] = true
			}
		}
		return vals, valid
	}
	if val.kind == xlsxValNum && isFiniteFloat(val.num) {
		return []float64{val.num}, []bool{true}
	}
	return nil, nil
}

// xlsxRenderSparklines 在当前打印页网格单元格内渲染折线、柱形与盈亏工作表迷你图（支持命名区域、跨页合并格完整坐标系映射裁剪、日期轴排序、同组统一Y轴刻度与负柱显示开关）
// 入参: scene 目标页面场景, s 当前工作表, sheetIdx 当前工作表0基索引, allSheets 工作簿全部工作表切片, definedNames 工作簿命名定义切片, sl 当前分页切片, colX 页内各列坐标边界切片, rowY 页内各行坐标边界切片, colWLookup 列宽查询回调, rowHLookup 行高查询回调, sheetRTL 工作表是否从右到左, scale 页面缩放因子, bw 是否黑白打印模式
func xlsxRenderSparklines(scene *PageScene, s *Sheet, sheetIdx int, allSheets []*Sheet, definedNames []DefinedName, sl xlsxPageSlice, colX, rowY []float64, colWLookup, rowHLookup func(int) float64, sheetRTL bool, scale float64, bw bool) {
	if len(s.SparklineGroups) == 0 {
		return
	}
	rowIdx := make(map[int]int, len(sl.rows))
	for lr, r := range sl.rows {
		rowIdx[r] = lr
	}
	colIdx := make(map[int]int, len(sl.cols))
	for lc, c := range sl.cols {
		colIdx[c] = lc
	}
	rowBands := [][2]int{{0, sl.repRowCount}, {sl.repRowCount, len(sl.rows)}}
	colBands := [][2]int{{0, sl.repColCount}, {sl.repColCount, len(sl.cols)}}
	mergeRectsFor := func(r, c int) ([][2]gfxgo.Rect, bool) {
		for _, m := range s.Merges {
			if r >= m.StartRow && r <= m.EndRow && c >= m.StartCol && c <= m.EndCol {
				var out [][2]gfxgo.Rect
				for _, rb := range rowBands {
					if rb[1] <= rb[0] {
						continue
					}
					minLR, maxLR := rb[1], rb[0]-1
					for lr := rb[0]; lr < rb[1]; lr++ {
						if sr := sl.rows[lr]; sr >= m.StartRow && sr <= m.EndRow {
							if lr < minLR {
								minLR = lr
							}
							if lr > maxLR {
								maxLR = lr
							}
						}
					}
					if maxLR < minLR {
						continue
					}
					for _, cb := range colBands {
						if cb[1] <= cb[0] {
							continue
						}
						minLC, maxLC := cb[1], cb[0]-1
						for lc := cb[0]; lc < cb[1]; lc++ {
							if sc := sl.cols[lc]; sc >= m.StartCol && sc <= m.EndCol {
								if lc < minLC {
									minLC = lc
								}
								if lc > maxLC {
									maxLC = lc
								}
							}
						}
						if maxLC < minLC {
							continue
						}
						x0 := math.Min(colX[minLC], colX[maxLC+1])
						x1 := math.Max(colX[minLC], colX[maxLC+1])
						visRect := gfxgo.Rect{Min: gfxgo.Pt(x0, rowY[minLR]), Max: gfxgo.Pt(x1, rowY[maxLR+1])}
						fullRect := visRect
						if colWLookup != nil {
							var beforeW, afterW float64
							for sc := m.StartCol; sc < sl.cols[minLC]; sc++ {
								beforeW += colWLookup(sc) * scale
							}
							for sc := sl.cols[maxLC] + 1; sc <= m.EndCol; sc++ {
								afterW += colWLookup(sc) * scale
							}
							if !sheetRTL {
								fullRect.Min.X -= beforeW
								fullRect.Max.X += afterW
							} else {
								fullRect.Min.X -= afterW
								fullRect.Max.X += beforeW
							}
						}
						if rowHLookup != nil {
							var beforeH, afterH float64
							for sr := m.StartRow; sr < sl.rows[minLR]; sr++ {
								beforeH += rowHLookup(sr) * scale
							}
							for sr := sl.rows[maxLR] + 1; sr <= m.EndRow; sr++ {
								afterH += rowHLookup(sr) * scale
							}
							fullRect.Min.Y -= beforeH
							fullRect.Max.Y += afterH
						}
						out = append(out, [2]gfxgo.Rect{visRect, fullRect})
					}
				}
				return out, len(out) > 0
			}
		}
		lr, rok := rowIdx[r]
		lc, cok := colIdx[c]
		if !rok || !cok {
			return nil, false
		}
		minX, maxX := math.Min(colX[lc], colX[lc+1]), math.Max(colX[lc], colX[lc+1])
		rc := gfxgo.Rect{Min: gfxgo.Pt(minX, rowY[lr]), Max: gfxgo.Pt(maxX, rowY[lr+1])}
		return [][2]gfxgo.Rect{{rc, rc}}, true
	}
	pickClr := func(c *gfxgo.Color, fallback gfxgo.Color) gfxgo.Color {
		out := fallback
		if c != nil {
			out = *c
		}
		if bw {
			out = xlsxToGrayscaleColor(out, false)
		}
		return out
	}
	defaultSeries := rgb8Color(0x37, 0x60, 0x92)
	defaultNeg := rgb8Color(0xC0, 0x50, 0x4D)
	defaultAxis := rgb8Color(0x59, 0x59, 0x59)
	defaultMark := rgb8Color(0xD0, 0x00, 0x00)
	for _, grp := range s.SparklineGroups {
		kind := strings.ToLower(strings.TrimSpace(grp.Type))
		if kind == "" {
			kind = "line"
		}
		serClr := pickClr(grp.SeriesColor, defaultSeries)
		negClr := pickClr(grp.NegativeColor, defaultNeg)
		axClr := pickClr(grp.AxisColor, defaultAxis)
		mkClr := pickClr(grp.MarkersColor, defaultMark)
		hiClr := pickClr(grp.HighColor, mkClr)
		loClr := pickClr(grp.LowColor, mkClr)
		fstClr := pickClr(grp.FirstColor, mkClr)
		lstClr := pickClr(grp.LastColor, mkClr)
		lw := grp.LineWeight
		if lw <= 0 {
			lw = 0.75
		}
		lw *= scale
		emptyMode := strings.ToLower(strings.TrimSpace(grp.DisplayEmptyAs))
		var dateVals []float64
		var dateValid []bool
		if grp.DateAxis && grp.DateAxisFormula != "" {
			dateVals, dateValid = xlsxCollectSparklineValuesOpts(grp.DateAxisFormula, s, allSheets, sheetIdx, definedNames, grp.DisplayHidden)
		}
		groupMin, groupMax := 0.0, 0.0
		hasGroupRange := false
		needGroupMin := strings.EqualFold(grp.MinAxisType, "group")
		needGroupMax := strings.EqualFold(grp.MaxAxisType, "group")
		if needGroupMin || needGroupMax {
			for _, sp := range grp.Sparklines {
				vs, vl := xlsxCollectSparklineValuesOpts(sp.Formula, s, allSheets, sheetIdx, definedNames, grp.DisplayHidden)
				for i, v := range vs {
					if !vl[i] {
						if emptyMode == "zero" {
							v = 0
						} else {
							continue
						}
					}
					if !hasGroupRange {
						groupMin, groupMax = v, v
						hasGroupRange = true
					} else {
						if v < groupMin {
							groupMin = v
						}
						if v > groupMax {
							groupMax = v
						}
					}
				}
			}
		}
		for _, sp := range grp.Sparklines {
			r, c, ok := xlsxParseCellRef(sp.Location)
			if !ok {
				continue
			}
			rectPairs, rok := mergeRectsFor(r, c)
			if !rok {
				continue
			}
			for _, pair := range rectPairs {
				visRect, rect := pair[0], pair[1]
				padX := math.Min(2.0*scale, rect.Width()*0.1)
				padY := math.Min(2.0*scale, rect.Height()*0.15)
				box := gfxgo.Rect{
					Min: gfxgo.Pt(rect.Min.X+padX, rect.Min.Y+padY),
					Max: gfxgo.Pt(rect.Max.X-padX, rect.Max.Y-padY),
				}
				if box.Width() <= 2 || box.Height() <= 2 {
					continue
				}
				vals, valid := xlsxCollectSparklineValuesOpts(sp.Formula, s, allSheets, sheetIdx, definedNames, grp.DisplayHidden)
				n := len(vals)
				if n == 0 {
					continue
				}
				var xCoords []float64
				hasDateX := false
				if grp.DateAxis && len(dateVals) >= n {
					type datePoint struct {
						dVal  float64
						dOK   bool
						val   float64
						valid bool
						orig  int
					}
					pts := make([]datePoint, n)
					dMin, dMax := 0.0, 0.0
					dAny := false
					for i := 0; i < n; i++ {
						pts[i] = datePoint{dVal: dateVals[i], dOK: dateValid[i], val: vals[i], valid: valid[i], orig: i}
						if dateValid[i] {
							if !dAny {
								dMin, dMax = dateVals[i], dateVals[i]
								dAny = true
							} else {
								if dateVals[i] < dMin {
									dMin = dateVals[i]
								}
								if dateVals[i] > dMax {
									dMax = dateVals[i]
								}
							}
						}
					}
					if dAny && dMax > dMin {
						sort.SliceStable(pts, func(i, j int) bool {
							if pts[i].dOK != pts[j].dOK {
								return pts[i].dOK
							}
							if pts[i].dOK && pts[i].dVal != pts[j].dVal {
								return pts[i].dVal < pts[j].dVal
							}
							return pts[i].orig < pts[j].orig
						})
						hasDateX = true
						xCoords = make([]float64, n)
						for i := 0; i < n; i++ {
							vals[i] = pts[i].val
							valid[i] = pts[i].valid
							frac := float64(i) / float64(max(1, n-1))
							if pts[i].dOK {
								frac = (pts[i].dVal - dMin) / (dMax - dMin)
							}
							if grp.RTL {
								frac = 1.0 - frac
							}
							xCoords[i] = box.Min.X + box.Width()*frac
						}
					}
				}
				if emptyMode == "zero" {
					for i := range valid {
						if !valid[i] {
							valid[i] = true
							vals[i] = 0
						}
					}
				}
				minV, maxV := 0.0, 0.0
				hasAny := false
				firstIdx, lastIdx := -1, -1
				for i, v := range vals {
					if !valid[i] {
						continue
					}
					if !hasAny {
						minV, maxV = v, v
						hasAny = true
						firstIdx = i
					} else {
						if v < minV {
							minV = v
						}
						if v > maxV {
							maxV = v
						}
					}
					lastIdx = i
				}
				if !hasAny {
					continue
				}
				dataMinV, dataMaxV := minV, maxV
				if needGroupMin && hasGroupRange {
					minV = groupMin
				}
				if needGroupMax && hasGroupRange {
					maxV = groupMax
				}
				if strings.EqualFold(grp.MinAxisType, "custom") && grp.ManualMin != nil {
					minV = *grp.ManualMin
				}
				if strings.EqualFold(grp.MaxAxisType, "custom") && grp.ManualMax != nil {
					maxV = *grp.ManualMax
				}
				isHighPt := func(v float64) bool {
					return math.Abs(v-dataMaxV) <= 1e-12
				}
				isLowPt := func(v float64) bool {
					return math.Abs(v-dataMinV) <= 1e-12
				}
				pointColor := func(idx int, v float64, base gfxgo.Color) (gfxgo.Color, bool) {
					if grp.High && isHighPt(v) {
						return hiClr, true
					}
					if grp.Low && isLowPt(v) {
						return loClr, true
					}
					if grp.First && idx == firstIdx {
						return fstClr, true
					}
					if grp.Last && idx == lastIdx {
						return lstClr, true
					}
					if grp.Negative && v < 0 {
						return negClr, true
					}
					if grp.Markers {
						return mkClr, true
					}
					return base, false
				}
				var spClipPB gfxgo.PathBuilder
				spClipPB.AddRect(visRect)
				scene.PushClip(&SceneClip{Path: spClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				switch kind {
				case "column", "stacked":
					loBound, hiBound := minV, maxV
					if kind == "column" {
						if loBound > 0 && !strings.EqualFold(grp.MinAxisType, "custom") {
							loBound = 0
						}
						if hiBound < 0 && !strings.EqualFold(grp.MaxAxisType, "custom") {
							hiBound = 0
						}
					} else {
						loBound, hiBound = -1, 1
					}
					span := hiBound - loBound
					if span < 1e-9 {
						span = 1
					}
					zeroY := box.Max.Y - ((0-loBound)/span)*box.Height()
					zeroYClamped := math.Min(math.Max(zeroY, box.Min.Y), box.Max.Y)
					if grp.DisplayXAxis && loBound <= 0 && hiBound >= 0 {
						var apb gfxgo.PathBuilder
						apb.MoveTo(gfxgo.Pt(box.Min.X, zeroYClamped))
						apb.LineTo(gfxgo.Pt(box.Max.X, zeroYClamped))
						scene.AddPath(&ScenePath{
							Path:    apb.Build(),
							Stroke:  &SceneStroke{Paint: SolidScenePaint(axClr), Width: max(0.45*scale, 0.3)},
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						})
					}
					stepW := box.Width() / float64(n)
					barW := math.Max(stepW*0.72, 0.8)
					if hasDateX && n > 1 {
						minGap := box.Width()
						for di := 0; di+1 < n; di++ {
							g := math.Abs(xCoords[di+1] - xCoords[di])
							if g > 1e-6 && g < minGap {
								minGap = g
							}
						}
						if minGap < box.Width() {
							barW = math.Min(barW, math.Max(minGap*0.75, 0.8))
						}
					}
					barOff := (stepW - barW) * 0.5
					for i, v := range vals {
						if !valid[i] || (kind == "stacked" && v == 0) {
							continue
						}
						valPlot := v
						if kind == "stacked" {
							if v > 0 {
								valPlot = 1
							} else {
								valPlot = -1
							}
						}
						yVal := box.Max.Y - ((valPlot-loBound)/span)*box.Height()
						if (yVal < box.Min.Y && zeroY < box.Min.Y) || (yVal > box.Max.Y && zeroY > box.Max.Y) {
							continue
						}
						yValClamped := math.Min(math.Max(yVal, box.Min.Y), box.Max.Y)
						y0, y1 := math.Min(yValClamped, zeroYClamped), math.Max(yValClamped, zeroYClamped)
						if y1-y0 < 0.6 {
							if valPlot >= 0 {
								y0 = math.Max(box.Min.Y, zeroYClamped-0.6)
								y1 = zeroYClamped
							} else {
								y0 = zeroYClamped
								y1 = math.Min(box.Max.Y, zeroYClamped+0.6)
							}
						}
						if y1 <= y0 {
							continue
						}
						barClr := serClr
						if v < 0 && (grp.Negative || kind == "stacked") {
							barClr = negClr
						}
						if cOver, hit := pointColor(i, v, barClr); hit && ((grp.High && isHighPt(v)) || (grp.Low && isLowPt(v)) || (grp.First && i == firstIdx) || (grp.Last && i == lastIdx) || (grp.Negative && v < 0)) {
							barClr = cOver
						}
						bx0 := box.Min.X + float64(i)*stepW + barOff
						if hasDateX {
							bx0 = math.Min(math.Max(xCoords[i]-barW*0.5, box.Min.X), box.Max.X-barW)
						} else if grp.RTL {
							bx0 = box.Max.X - float64(i+1)*stepW + barOff
						}
						var bpb gfxgo.PathBuilder
						bpb.AddRect(gfxgo.Rect{Min: gfxgo.Pt(bx0, y0), Max: gfxgo.Pt(bx0+barW, y1)})
						scene.AddPath(&ScenePath{
							Path:     bpb.Build(),
							Fill:     SolidScenePaint(barClr),
							FillRule: gfxgo.FillNonZero,
							Matrix:   gfxgo.Identity(),
							Opacity:  1,
						})
					}
				default:
					span := maxV - minV
					if span < 1e-9 {
						span = 1
					}
					if grp.DisplayXAxis && minV <= 0 && maxV >= 0 {
						zeroY := box.Max.Y - ((0-minV)/span)*box.Height()
						var apb gfxgo.PathBuilder
						apb.MoveTo(gfxgo.Pt(box.Min.X, zeroY))
						apb.LineTo(gfxgo.Pt(box.Max.X, zeroY))
						scene.AddPath(&ScenePath{
							Path:    apb.Build(),
							Stroke:  &SceneStroke{Paint: SolidScenePaint(axClr), Width: max(0.45*scale, 0.3)},
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						})
					}
					ptAt := func(i int, v float64) gfxgo.Point {
						px := box.Min.X + box.Width()*0.5
						if hasDateX {
							px = xCoords[i]
						} else if n > 1 {
							frac := float64(i) / float64(n-1)
							if grp.RTL {
								frac = 1.0 - frac
							}
							px = box.Min.X + box.Width()*frac
						}
						py := box.Min.Y + box.Height()*0.5
						if maxV > minV {
							py = box.Max.Y - ((v-minV)/span)*box.Height()
						}
						return gfxgo.Pt(px, py)
					}
					var lpb gfxgo.PathBuilder
					penDown := false
					connected := make([]bool, n)
					lastValidIdx := -1
					for i, v := range vals {
						if !valid[i] {
							if emptyMode != "span" {
								penDown = false
								lastValidIdx = -1
							}
							continue
						}
						pt := ptAt(i, v)
						if !penDown {
							lpb.MoveTo(pt)
							penDown = true
						} else {
							lpb.LineTo(pt)
							if lastValidIdx >= 0 {
								connected[lastValidIdx] = true
							}
							connected[i] = true
						}
						lastValidIdx = i
					}
					if p := lpb.Build(); !p.Empty() {
						var lineClipPB gfxgo.PathBuilder
						lineClipPB.AddRect(box)
						scene.PushClip(&SceneClip{Path: lineClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
						scene.AddPath(&ScenePath{
							Path:    p,
							Stroke:  &SceneStroke{Paint: SolidScenePaint(serClr), Width: max(lw, 0.45), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						})
						scene.PopClip()
					}
					dotR := math.Max(1.3*scale, 0.9)
					soloR := math.Max(lw*1.2, 1.2*scale)
					for i, v := range vals {
						if !valid[i] {
							continue
						}
						mClr, show := pointColor(i, v, serClr)
						rUse := dotR
						if !show && !connected[i] {
							show = true
							mClr = serClr
							rUse = soloR
						}
						if show {
							pt := ptAt(i, v)
							if pt.Y < box.Min.Y-0.5 || pt.Y > box.Max.Y+0.5 {
								continue
							}
							var mpb gfxgo.PathBuilder
							mpb.AddCircle(pt, rUse)
							scene.AddPath(&ScenePath{
								Path:     mpb.Build(),
								Fill:     SolidScenePaint(mClr),
								FillRule: gfxgo.FillNonZero,
								Matrix:   gfxgo.Identity(),
								Opacity:  1,
							})
						}
					}
				}
				scene.PopClip()
			}
		}
	}
}

// xlsxResolvePivotOverlay 计算坐标(row,col)在工作表数据透视表中应叠加的自定义/内置PivotStyle样式与展开折叠元数据
// 入参: s 目标工作表, row 零基行号, col 零基列号, theme 主题配色数据, styles 工作簿样式表
// 返回: *xlsxTableOverlay 透视表叠加样式指针
func xlsxResolvePivotOverlay(s *Sheet, row, col int, theme *themeData, styles *xlsxStyles) *xlsxTableOverlay {
	if s == nil || len(s.PivotTables) == 0 {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	isSubtotalItemType := func(t string) bool {
		switch strings.ToLower(strings.TrimSpace(t)) {
		case "default", "sum", "counta", "avg", "max", "min", "product", "count", "stddev", "stddevp", "var", "varp":
			return true
		}
		return false
	}
	for pi := range s.PivotTables {
		pt := &s.PivotTables[pi]
		r0, c0, r1, c1 := pt.Location.StartRow, pt.Location.StartCol, pt.Location.EndRow, pt.Location.EndCol
		if r1 < r0 || c1 < c0 || row < r0 || row > r1 || col < c0 || col > c1 {
			continue
		}
		firstDataRow := pt.FirstDataRow
		if firstDataRow <= 0 {
			if len(pt.ColFields) > 0 {
				firstDataRow = 2
			} else {
				firstDataRow = 1
			}
		}
		firstDataCol := pt.FirstDataCol
		if firstDataCol <= 0 {
			if len(pt.RowFields) > 0 {
				if pt.Compact || strings.EqualFold(pt.Layout, "compact") {
					firstDataCol = 1
				} else {
					firstDataCol = len(pt.RowFields)
				}
			} else {
				firstDataCol = 1
			}
		}
		firstHdrRow := pt.FirstHeaderRow
		if firstHdrRow < 0 {
			firstHdrRow = 0
		}
		relR := row - r0
		relC := col - c0
		isHeader := relR >= firstHdrRow && relR < firstDataRow
		if relR < firstHdrRow {
			isHeader = true
		}
		dataRowIdx := relR - firstDataRow
		dataColIdx := relC - firstDataCol
		isRowLabelCol := relC < firstDataCol
		isGrandRow := false
		isSubtotalRow := false
		expandIcon := 0
		if dataRowIdx >= 0 && dataRowIdx < len(pt.RowItems) {
			ri := pt.RowItems[dataRowIdx]
			tLow := strings.ToLower(strings.TrimSpace(ri.Type))
			if tLow == "grand" {
				isGrandRow = true
			} else if isSubtotalItemType(tLow) {
				isSubtotalRow = true
			}
			if isRowLabelCol && !isGrandRow && !isSubtotalRow && tLow != "blank" && len(pt.RowFields) > 1 && len(ri.ItemIDs) > 0 {
				isCompact := (pt.Compact || strings.EqualFold(pt.Layout, "compact") || firstDataCol == 1) && firstDataCol < len(pt.RowFields)
				if isCompact {
					if relC == 0 && ri.Repeat >= 0 && ri.Repeat < len(pt.RowFields)-1 {
						if ri.Collapsed {
							expandIcon = 2
						} else {
							expandIcon = 1
						}
					}
				} else if ri.Repeat == relC && relC < len(pt.RowFields)-1 {
					if ri.Collapsed {
						expandIcon = 2
					} else {
						expandIcon = 1
					}
				}
			}
		} else if len(pt.RowItems) == 0 {
			hasColGrand := pt.ColGrandTotals == nil || *pt.ColGrandTotals
			if hasColGrand && r1 > r0 && row == r1 {
				isGrandRow = true
			}
		}
		isGrandCol := false
		isSubtotalCol := false
		if dataColIdx >= 0 && dataColIdx < len(pt.ColItems) {
			ci := pt.ColItems[dataColIdx]
			tLow := strings.ToLower(strings.TrimSpace(ci.Type))
			if tLow == "grand" {
				isGrandCol = true
			} else if isSubtotalItemType(tLow) {
				isSubtotalCol = true
			}
		} else if len(pt.ColItems) == 0 {
			hasRowGrand := pt.RowGrandTotals == nil || *pt.RowGrandTotals
			if hasRowGrand && c1 > c0+firstDataCol && col == c1 {
				isGrandCol = true
			}
		}
		styleName := strings.TrimSpace(pt.StyleName)
		if styleName == "" {
			styleName = "PivotStyleLight16"
		}
		ov := &xlsxTableOverlay{expandIcon: expandIcon}
		matchedCustom := false
		if styles != nil {
			if custom, ok := styles.tableStyles[strings.ToLower(styleName)]; ok {
				matchedCustom = true
				applyElem := func(elem string) {
					if id, eok := custom.elements[elem]; eok && id >= 0 && id < len(styles.dxfs) {
						xlsxApplyDxfToOverlay(ov, styles.dxfs[id])
					}
				}
				applyElem("wholetable")
				if pt.ShowColStripes && !isHeader && !isGrandRow && dataColIdx >= 0 {
					if dataColIdx%2 == 0 {
						applyElem("firstcolumnstripe")
					} else {
						applyElem("secondcolumnstripe")
					}
				}
				if pt.ShowRowStripes && !isHeader && !isGrandRow && dataRowIdx >= 0 {
					if dataRowIdx%2 == 0 {
						applyElem("firstrowstripe")
					} else {
						applyElem("secondrowstripe")
					}
				}
				if pt.ShowRowHeaders && isRowLabelCol && !isHeader {
					applyElem("firstcolumn")
				}
				if isGrandCol && !isHeader {
					applyElem("lastcolumn")
				}
				if isSubtotalCol && !isHeader {
					applyElem("firstsubtotalcolumn")
				}
				if isSubtotalRow {
					applyElem("firstsubtotalrow")
				}
				if isHeader {
					if pt.ShowColHeaders || len(pt.ColFields) > 0 || relR == firstHdrRow {
						applyElem("headerrow")
					}
				}
				if isGrandRow {
					applyElem("totalrow")
				}
			}
		}
		if !matchedCustom {
			low := strings.ToLower(styleName)
			tier := "light"
			num := 1
			if strings.HasPrefix(low, "pivotstylemedium") {
				tier = "medium"
				num, _ = strconv.Atoi(strings.TrimPrefix(low, "pivotstylemedium"))
			} else if strings.HasPrefix(low, "pivotstyledark") {
				tier = "dark"
				num, _ = strconv.Atoi(strings.TrimPrefix(low, "pivotstyledark"))
			} else if strings.HasPrefix(low, "pivotstylelight") {
				tier = "light"
				num, _ = strconv.Atoi(strings.TrimPrefix(low, "pivotstylelight"))
			}
			accentIdx := (max(1, num) - 1) % 7
			accent := rgb8Color(0x44, 0x72, 0xC4)
			if accentIdx == 0 && (num == 1 || num == 8 || num == 15 || num == 22) {
				if c, ok := th.Colors["dk1"]; ok {
					accent = c
				}
			} else {
				slot := "accent" + strconv.Itoa((max(1, num)-1)%6+1)
				if c, ok := th.Colors[slot]; ok {
					accent = c
				}
			}
			lightBand := xlsxApplyTint(accent, 0.80)
			colBand := xlsxApplyTint(accent, 0.86)
			midHeader := xlsxApplyTint(accent, 0.60)
			darkHeader := xlsxApplyTint(accent, -0.25)
			bdrClr := xlsxApplyTint(accent, 0.40)
			mkBdr := func(c gfxgo.Color, st string) *CellBorder {
				cp := c
				return &CellBorder{Style: st, Color: &cp}
			}
			switch tier {
			case "dark":
				if isHeader {
					ov.hasFill = true
					ov.fillColor = darkHeader
					ov.hasText = true
					ov.textColor = gfxgo.White
					ov.bold = true
					ov.hasBold = true
					ov.borders[2] = mkBdr(darkHeader, "medium")
				} else if isGrandRow {
					ov.hasFill = true
					ov.fillColor = accent
					ov.hasText = true
					ov.textColor = gfxgo.White
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(darkHeader, "thin")
					ov.borders[2] = mkBdr(darkHeader, "double")
				} else if isSubtotalRow {
					ov.hasFill = true
					ov.fillColor = midHeader
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(accent, "thin")
				} else {
					if pt.ShowColStripes && dataColIdx >= 0 && dataColIdx%2 == 1 {
						ov.hasFill = true
						ov.fillColor = colBand
					}
					if pt.ShowRowStripes && dataRowIdx >= 0 && dataRowIdx%2 == 1 {
						ov.hasFill = true
						ov.fillColor = lightBand
					}
				}
				if isGrandCol && !isHeader {
					ov.bold = true
					ov.hasBold = true
					if !ov.hasFill {
						ov.hasFill = true
						ov.fillColor = midHeader
					}
					ov.borders[3] = mkBdr(accent, "thin")
				} else if isSubtotalCol && !isHeader {
					ov.bold = true
					ov.hasBold = true
					ov.borders[3] = mkBdr(bdrClr, "thin")
				}
			case "medium":
				if isHeader {
					ov.hasFill = true
					ov.fillColor = accent
					ov.hasText = true
					ov.textColor = gfxgo.White
					ov.bold = true
					ov.hasBold = true
					ov.borders[2] = mkBdr(accent, "medium")
				} else if isGrandRow {
					ov.hasFill = true
					ov.fillColor = midHeader
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(accent, "thin")
					ov.borders[2] = mkBdr(accent, "double")
				} else if isSubtotalRow {
					ov.hasFill = true
					ov.fillColor = lightBand
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(bdrClr, "thin")
				} else {
					if pt.ShowColStripes && dataColIdx >= 0 && dataColIdx%2 == 1 {
						ov.hasFill = true
						ov.fillColor = colBand
					}
					if pt.ShowRowStripes && dataRowIdx >= 0 && dataRowIdx%2 == 1 {
						ov.hasFill = true
						ov.fillColor = lightBand
					}
				}
				if isGrandCol && !isHeader {
					ov.bold = true
					ov.hasBold = true
					if !ov.hasFill {
						ov.hasFill = true
						ov.fillColor = lightBand
					}
					ov.borders[3] = mkBdr(bdrClr, "thin")
				} else if isSubtotalCol && !isHeader {
					ov.bold = true
					ov.hasBold = true
					ov.borders[3] = mkBdr(bdrClr, "thin")
				}
			default:
				if isHeader {
					ov.hasFill = true
					ov.fillColor = lightBand
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(accent, "thin")
					ov.borders[2] = mkBdr(accent, "medium")
				} else if isGrandRow {
					ov.hasFill = true
					ov.fillColor = lightBand
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(accent, "thin")
					ov.borders[2] = mkBdr(accent, "double")
				} else if isSubtotalRow {
					ov.bold = true
					ov.hasBold = true
					ov.borders[0] = mkBdr(bdrClr, "thin")
				} else {
					if pt.ShowColStripes && dataColIdx >= 0 && dataColIdx%2 == 1 {
						ov.hasFill = true
						ov.fillColor = xlsxApplyTint(accent, 0.92)
					}
					if pt.ShowRowStripes && dataRowIdx >= 0 && dataRowIdx%2 == 1 {
						ov.hasFill = true
						ov.fillColor = xlsxApplyTint(accent, 0.90)
					}
				}
				if isGrandCol && !isHeader {
					ov.bold = true
					ov.hasBold = true
					ov.borders[3] = mkBdr(bdrClr, "thin")
				} else if isSubtotalCol && !isHeader {
					ov.bold = true
					ov.hasBold = true
					ov.borders[3] = mkBdr(bdrClr, "thin")
				}
			}
			if pt.ShowRowHeaders && isRowLabelCol && !isHeader {
				ov.bold = true
				ov.hasBold = true
			}
			if pt.ShowColHeaders && isHeader {
				ov.bold = true
				ov.hasBold = true
			}
		}
		if styles != nil && len(pt.Formats) > 0 {
			resolveAxisItemIdx := func(items []PivotAxisItemMeta, fields []int, idx, fPos int) (int, int, bool) {
				if idx < 0 || idx >= len(items) || fPos < 0 || fPos >= len(fields) {
					return -1, -1, false
				}
				for k := idx; k >= 0; k-- {
					it := items[k]
					if fPos >= it.Repeat && fPos < it.Repeat+len(it.ItemIDs) {
						disp := it.ItemIDs[fPos-it.Repeat]
						realIdx := disp
						fIdx := fields[fPos]
						if fIdx >= 0 && fIdx < len(pt.Fields) && len(pt.Fields[fIdx].itemSharedIdx) > 0 {
							if disp >= 0 && disp < len(pt.Fields[fIdx].itemSharedIdx) {
								realIdx = pt.Fields[fIdx].itemSharedIdx[disp]
							} else {
								realIdx = -1
							}
						}
						return realIdx, disp, true
					}
				}
				return -1, -1, false
			}
			inIntSlice := func(vals []int, target int) bool {
				for _, v := range vals {
					if v == target {
						return true
					}
				}
				return false
			}
			isDataCell := !isHeader && !isRowLabelCol
			isLabelCell := isHeader || isRowLabelCol
			for _, fr := range pt.Formats {
				if fr.DxfID < 0 || fr.DxfID >= len(styles.dxfs) {
					continue
				}
				if fr.GrandRow && !isGrandRow {
					continue
				}
				if fr.GrandCol && !isGrandCol {
					continue
				}
				if fr.LabelOnly && !fr.DataOnly && !isLabelCell {
					continue
				}
				if fr.DataOnly && !fr.LabelOnly && !isDataCell {
					continue
				}
				if fr.HasField {
					fieldMatched := false
					if int64(fr.Field) == 4294967294 || fr.Field == -2 {
						if len(fr.ItemValues) == 0 {
							fieldMatched = true
						} else {
							if dataColIdx >= 0 && dataColIdx < len(pt.ColItems) && inIntSlice(fr.ItemValues, pt.ColItems[dataColIdx].DataIndex) {
								fieldMatched = true
							} else if dataRowIdx >= 0 && dataRowIdx < len(pt.RowItems) && inIntSlice(fr.ItemValues, pt.RowItems[dataRowIdx].DataIndex) {
								fieldMatched = true
							}
						}
					} else {
						for rfPos, rf := range pt.RowFields {
							if rf != fr.Field {
								continue
							}
							if len(fr.ItemValues) == 0 {
								if dataRowIdx >= 0 && dataRowIdx < len(pt.RowItems) {
									fieldMatched = true
								}
							} else if realIdx, dispIdx, ok := resolveAxisItemIdx(pt.RowItems, pt.RowFields, dataRowIdx, rfPos); ok {
								if (realIdx >= 0 && inIntSlice(fr.ItemValues, realIdx)) || inIntSlice(fr.ItemValues, dispIdx) {
									fieldMatched = true
								}
							}
							break
						}
						if !fieldMatched {
							for cfPos, cf := range pt.ColFields {
								if cf != fr.Field {
									continue
								}
								if len(fr.ItemValues) == 0 {
									if dataColIdx >= 0 && dataColIdx < len(pt.ColItems) {
										fieldMatched = true
									}
								} else if realIdx, dispIdx, ok := resolveAxisItemIdx(pt.ColItems, pt.ColFields, dataColIdx, cfPos); ok {
									if (realIdx >= 0 && inIntSlice(fr.ItemValues, realIdx)) || inIntSlice(fr.ItemValues, dispIdx) {
										fieldMatched = true
									}
								}
								break
							}
						}
					}
					if !fieldMatched {
						continue
					}
				}
				xlsxApplyDxfToOverlay(ov, styles.dxfs[fr.DxfID])
			}
		}
		return ov
	}
	return nil
}

// xlsxMixColor 将两种颜色按比例t线性混合（t=0返回a，t=1返回b）
// 入参: a 起始颜色, b 目标颜色, t 混合比例[0,1]
// 返回: gfxgo.Color 混合结果颜色
func xlsxMixColor(a, b gfxgo.Color, t float64) gfxgo.Color {
	if t < 0 {
		t = 0
	} else if t > 1 {
		t = 1
	}
	return gfxgo.Color{
		R: float32(float64(a.R)*(1-t) + float64(b.R)*t),
		G: float32(float64(a.G)*(1-t) + float64(b.G)*t),
		B: float32(float64(a.B)*(1-t) + float64(b.B)*t),
		A: 1,
	}
}

// xlsxResolveSlicerPalette 根据SlicerStyle或TimeSlicerStyle名称与工作簿主题解析控件配色板
// 入参: styleName 样式名, theme 文档主题数据, bw 是否黑白打印模式
// 返回: accent 强调色, panelBg 面板底色, selBg 选中项底色, unselBg 未选中项底色, bdrClr 边框色, txtClr 文本色, selTxtClr 选中项文本色
func xlsxResolveSlicerPalette(styleName string, theme *themeData, bw bool) (accent, panelBg, selBg, unselBg, bdrClr, txtClr, selTxtClr gfxgo.Color) {
	if bw {
		return gfxgo.Black, gfxgo.White, rgb8Color(0xD0, 0xD0, 0xD0), gfxgo.White, gfxgo.Black, gfxgo.Black, gfxgo.Black
	}
	low := strings.ToLower(strings.TrimSpace(styleName))
	isDark := strings.Contains(low, "dark")
	accentIdx := 1
	for i := len(low) - 1; i >= 0; i-- {
		if low[i] >= '1' && low[i] <= '6' {
			accentIdx = int(low[i] - '0')
			break
		}
	}
	fallbackAccents := [6]gfxgo.Color{
		rgb8Color(0x44, 0x72, 0xC4),
		rgb8Color(0xED, 0x7D, 0x31),
		rgb8Color(0xA5, 0xA5, 0xA5),
		rgb8Color(0xFF, 0xC0, 0x00),
		rgb8Color(0x5B, 0x9B, 0xD5),
		rgb8Color(0x70, 0xAD, 0x47),
	}
	accent = fallbackAccents[accentIdx-1]
	slot := "accent" + strconv.Itoa(accentIdx)
	if theme != nil && len(theme.Colors) > 0 {
		if c, ok := theme.Colors[slot]; ok {
			accent = c
		}
	}
	if isDark {
		panelBg = rgb8Color(0x26, 0x26, 0x26)
		selBg = accent
		unselBg = rgb8Color(0x40, 0x40, 0x40)
		bdrClr = xlsxMixColor(accent, gfxgo.White, 0.2)
		txtClr = gfxgo.White
		selTxtClr = gfxgo.White
		return
	}
	panelBg = gfxgo.White
	selBg = xlsxMixColor(accent, gfxgo.White, 0.72)
	unselBg = rgb8Color(0xF2, 0xF2, 0xF2)
	bdrClr = xlsxMixColor(accent, gfxgo.White, 0.45)
	txtClr = gfxgo.Black
	selTxtClr = gfxgo.Black
	return
}

// xlsxDrawClearFilterIcon 在切片器或时间线标题栏右侧绘制清除筛选漏斗与红叉图标
// 入参: scene 目标页面场景, x 图标左上X坐标, y 图标左上Y坐标, sz 图标边长, active 是否存在生效筛选, strokeClr 漏斗描边色, scale 页面缩放因子, bw 是否黑白打印模式
func xlsxDrawClearFilterIcon(scene *PageScene, x, y, sz float64, active bool, strokeClr gfxgo.Color, scale float64, bw bool) {
	if sz <= 2 {
		return
	}
	clr := strokeClr
	if !active {
		clr = xlsxMixColor(strokeClr, gfxgo.White, 0.55)
	}
	var pb gfxgo.PathBuilder
	pb.MoveTo(gfxgo.Pt(x+sz*0.08, y+sz*0.14))
	pb.LineTo(gfxgo.Pt(x+sz*0.78, y+sz*0.14))
	pb.LineTo(gfxgo.Pt(x+sz*0.52, y+sz*0.48))
	pb.LineTo(gfxgo.Pt(x+sz*0.52, y+sz*0.86))
	pb.LineTo(gfxgo.Pt(x+sz*0.34, y+sz*0.74))
	pb.LineTo(gfxgo.Pt(x+sz*0.34, y+sz*0.48))
	pb.Close()
	scene.AddPath(&ScenePath{
		Path:     pb.Build(),
		Fill:     SolidScenePaint(xlsxMixColor(clr, gfxgo.White, 0.75)),
		Stroke:   &SceneStroke{Paint: SolidScenePaint(clr), Width: max(0.6*scale, 0.4)},
		FillRule: gfxgo.FillNonZero,
		Matrix:   gfxgo.Identity(),
		Opacity:  1,
	})
	if active {
		crossClr := rgb8Color(0xC0, 0x00, 0x00)
		if bw {
			crossClr = gfxgo.Black
		}
		var xpb gfxgo.PathBuilder
		xpb.MoveTo(gfxgo.Pt(x+sz*0.58, y+sz*0.54))
		xpb.LineTo(gfxgo.Pt(x+sz*0.92, y+sz*0.88))
		xpb.MoveTo(gfxgo.Pt(x+sz*0.92, y+sz*0.54))
		xpb.LineTo(gfxgo.Pt(x+sz*0.58, y+sz*0.88))
		scene.AddPath(&ScenePath{
			Path:    xpb.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(crossClr), Width: max(0.95*scale, 0.55)},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		})
	}
}

// xlsxParseTimelineDateStr 解析时间线起止日期字符串（支持ISO日期时间与常见日期格式）
// 入参: raw 原始日期字符串
// 返回: time.Time 解析日期, bool 是否解析成功
func xlsxParseTimelineDateStr(raw string) (time.Time, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return time.Time{}, false
	}
	layouts := []string{
		time.RFC3339,
		"2006-01-02T15:04:05",
		"2006-01-02 15:04:05",
		"2006-01-02",
		"2006/01/02",
		"2006/1/2",
		"2006-1-2",
		"2006-01",
		"2006",
	}
	for _, layout := range layouts {
		if t, err := time.Parse(layout, s); err == nil {
			return t, true
		}
	}
	return time.Time{}, false
}

// xlsxRenderSlicers 在页面场景上渲染工作表切片器面板、主题着色、标题栏清除筛选图标、RTL镜像与网格选项按钮
// 入参: scene 目标页面场景, slicers 切片器切片, theme 文档主题数据, resolveRect 锚点矩形映射函数, pageOrigRect 当前页源区域矩形, mapBodyRect 页内坐标映射函数, fonts 字体目录, defLatin 默认拉丁字体, defEA 默认东亚字体, defCS 默认复杂脚本字体, scale 页面缩放因子, bw 是否黑白打印模式, sheetRTL 工作表是否从右到左
func xlsxRenderSlicers(scene *PageScene, slicers []SheetSlicer, theme *themeData, resolveRect func(uint8, int, int, float64, float64, int, int, float64, float64, float64, float64, float64, float64, string) gfxgo.Rect, pageOrigRect gfxgo.Rect, mapBodyRect func(gfxgo.Rect) gfxgo.Rect, fonts *fontCatalog, defLatin, defEA, defCS string, scale float64, bw bool, sheetRTL bool) {
	if len(slicers) == 0 {
		return
	}
	for _, sl := range slicers {
		if sl.Hidden || (sl.PrintObject != nil && !*sl.PrintObject) {
			continue
		}
		accent, panelBg, selBg, unselBg, bdrClr, txtClr, selTxtClr := xlsxResolveSlicerPalette(sl.StyleName, theme, bw)
		mode := uint8(0)
		if sl.Absolute {
			mode = 2
		} else if sl.OneCell || (sl.Width > 0 && sl.Height > 0 && sl.ToCol <= sl.FromCol && sl.ToRow <= sl.FromRow) {
			mode = 1
		}
		w, h := sl.Width, sl.Height
		if w <= 0 && mode != 0 {
			w = 144
		}
		if h <= 0 && mode != 0 {
			h = 160
		}
		rOrig := resolveRect(mode, sl.FromCol, sl.FromRow, sl.FromColOff, sl.FromRowOff, sl.ToCol, sl.ToRow, sl.ToColOff, sl.ToRowOff, w, h, sl.AbsX, sl.AbsY, sl.EditAs)
		if rOrig.Width() <= 4 || rOrig.Height() <= 4 {
			continue
		}
		if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
			continue
		}
		dst := mapBodyRect(rOrig)
		var cpb gfxgo.PathBuilder
		cpb.AddRect(dst)
		scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		var bgPB gfxgo.PathBuilder
		bgPB.AddRect(dst)
		scene.AddPath(&ScenePath{
			Path:     bgPB.Build(),
			Fill:     SolidScenePaint(panelBg),
			Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.75*scale, 0.5)},
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		})
		curY := dst.Min.Y + 4*scale
		showCap := sl.ShowCaption == nil || *sl.ShowCaption
		capTxt := sl.Caption
		if capTxt == "" {
			capTxt = sl.Name
		}
		fs := math.Max(8.5*scale, 5.0)
		hasFilter := false
		for _, it := range sl.Items {
			if !it.Selected {
				hasFilter = true
				break
			}
		}
		if showCap {
			iconSz := fs * 1.15
			clearX := dst.Max.X - iconSz - 5*scale
			multiX := clearX - iconSz - 3*scale
			capClipX := dst.Min.X + 4*scale
			capClipW := math.Max(multiX-dst.Min.X-6*scale, 2)
			if sheetRTL {
				clearX = dst.Min.X + 5*scale
				multiX = clearX + iconSz + 3*scale
				capClipX = multiX + iconSz + 2*scale
				capClipW = math.Max(dst.Max.X-4*scale-capClipX, 2)
			}
			if capTxt != "" {
				var capClip gfxgo.PathBuilder
				capClip.AddRect(gfxgo.RectXYWH(capClipX, curY-scale, capClipW, fs*1.5))
				scene.PushClip(&SceneClip{Path: capClip.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				capX := dst.Min.X + 5*scale
				if sheetRTL {
					cw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, true, false, fs, capTxt, true)
					capX = dst.Max.X - 5*scale - cw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, capX, curY, fs, defLatin, defEA, defCS, true, false, txtClr, capTxt, sheetRTL) {
					scene.AddText(stx)
				}
				scene.PopClip()
			}
			msStroke := bdrClr
			if bw {
				msStroke = gfxgo.Black
			}
			var mpb gfxgo.PathBuilder
			for li := 0; li < 3; li++ {
				ly := curY + iconSz*(0.2+0.3*float64(li))
				mpb.MoveTo(gfxgo.Pt(multiX+iconSz*0.08, ly))
				mpb.LineTo(gfxgo.Pt(multiX+iconSz*0.2, ly+iconSz*0.12))
				mpb.LineTo(gfxgo.Pt(multiX+iconSz*0.36, ly-iconSz*0.08))
				mpb.MoveTo(gfxgo.Pt(multiX+iconSz*0.46, ly+iconSz*0.02))
				mpb.LineTo(gfxgo.Pt(multiX+iconSz*0.95, ly+iconSz*0.02))
			}
			scene.AddPath(&ScenePath{
				Path:    mpb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(msStroke), Width: math.Max(0.7*scale, 0.45), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			})
			xlsxDrawClearFilterIcon(scene, clearX, curY, iconSz, hasFilter, accent, scale, bw)
			curY += fs*1.4 + 4*scale
		}
		cols := max(1, sl.ColumnCount)
		gap := 3.0 * scale
		pad := 5.0 * scale
		btnH := sl.RowHeight * scale
		if btnH <= 4 {
			btnH = 16 * scale
		}
		availItemsH := dst.Max.Y - 2*scale - curY
		visItemsCnt := max(0, len(sl.Items)-sl.StartItem)
		totalRows := (visItemsCnt + cols - 1) / cols
		totalContentH := float64(totalRows)*(btnH+gap) - gap
		needScroll := totalRows > 0 && totalContentH > availItemsH+0.5 && dst.Width() > 2*pad+14*scale
		scrollW := 0.0
		if needScroll {
			scrollW = 8.0 * scale
		}
		btnW := (dst.Width() - 2*pad - scrollW - float64(cols-1)*gap) / float64(cols)
		if btnW > 4 {
			for idx, it := range sl.Items {
				if idx < sl.StartItem {
					continue
				}
				visIdx := idx - sl.StartItem
				rr := visIdx / cols
				cc := visIdx % cols
				bx := dst.Min.X + pad + float64(cc)*(btnW+gap)
				if sheetRTL {
					bx = dst.Max.X - pad - btnW - float64(cc)*(btnW+gap)
				}
				by := curY + float64(rr)*(btnH+gap)
				if by+btnH > dst.Max.Y-2*scale {
					break
				}
				fillC := unselBg
				strokeC := bdrClr
				itemTxtClr := txtClr
				itemOpacity := 1.0
				var strokeDash []float64
				if it.Selected {
					fillC = selBg
					strokeC = accent
					itemTxtClr = selTxtClr
				}
				if it.NoData {
					fillC = xlsxMixColor(fillC, panelBg, 0.55)
					itemTxtClr = xlsxMixColor(itemTxtClr, panelBg, 0.5)
					itemOpacity = 0.55
					strokeDash = []float64{2.0 * scale, 1.5 * scale}
				}
				btnRect := gfxgo.RectXYWH(bx, by, btnW, btnH)
				var bpb gfxgo.PathBuilder
				bpb.AddRect(btnRect)
				scene.AddPath(&ScenePath{
					Path:     bpb.Build(),
					Fill:     SolidScenePaint(fillC),
					Stroke:   &SceneStroke{Paint: SolidScenePaint(strokeC), Width: max(0.5*scale, 0.35), Dash: strokeDash},
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  itemOpacity,
				})
				var txtClipPB gfxgo.PathBuilder
				txtClipPB.AddRect(gfxgo.RectXYWH(bx+1.5*scale, by, math.Max(btnW-3*scale, 1), btnH))
				scene.PushClip(&SceneClip{Path: txtClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				tx := bx + 3*scale
				if sheetRTL {
					iw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs*0.92, it.Value, true)
					tx = bx + btnW - 3*scale - iw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, by+(btnH-fs*1.1)*0.5, fs*0.92, defLatin, defEA, defCS, false, false, itemTxtClr, it.Value, sheetRTL) {
					scene.AddText(stx)
				}
				scene.PopClip()
			}
		}
		if needScroll && availItemsH > 10*scale {
			sbX := dst.Max.X - pad - scrollW + 1.5*scale
			if sheetRTL {
				sbX = dst.Min.X + pad
			}
			sbW := scrollW - 1.5*scale
			var trackPB gfxgo.PathBuilder
			trackPB.AddRect(gfxgo.RectXYWH(sbX, curY, sbW, availItemsH))
			scene.AddPath(&ScenePath{
				Path:     trackPB.Build(),
				Fill:     SolidScenePaint(xlsxMixColor(unselBg, panelBg, 0.4)),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.4*scale, 0.25)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			thumbRatio := clamp01(availItemsH / math.Max(totalContentH, 1))
			thumbH := math.Max(availItemsH*thumbRatio, 10*scale)
			if thumbH > availItemsH {
				thumbH = availItemsH
			}
			scrollFrac := 0.0
			if len(sl.Items) > 0 && sl.StartItem > 0 {
				scrollFrac = clamp01(float64(sl.StartItem) / float64(len(sl.Items)))
			}
			thumbY := curY + (availItemsH-thumbH)*scrollFrac
			var thumbPB gfxgo.PathBuilder
			thumbPB.AddRect(gfxgo.RectXYWH(sbX+0.8*scale, thumbY+0.8*scale, math.Max(sbW-1.6*scale, 1), math.Max(thumbH-1.6*scale, 2)))
			scene.AddPath(&ScenePath{
				Path:     thumbPB.Build(),
				Fill:     SolidScenePaint(bdrClr),
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
		}
		scene.PopClip()
	}
}

// xlsxRenderTimelines 在页面场景上渲染工作表时间线控件（标题栏、时间粒度指示、RTL镜像、时间块滑块与当前选中区间高亮）
// 入参: scene 目标页面场景, timelines 时间线切片, theme 文档主题数据, resolveRect 锚点矩形映射函数, pageOrigRect 当前页源区域矩形, mapBodyRect 页内坐标映射函数, fonts 字体目录, defLatin 默认拉丁字体, defEA 默认东亚字体, defCS 默认复杂脚本字体, scale 页面缩放因子, bw 是否黑白打印模式, sheetRTL 工作表是否从右到左
func xlsxRenderTimelines(scene *PageScene, timelines []SheetTimeline, theme *themeData, resolveRect func(uint8, int, int, float64, float64, int, int, float64, float64, float64, float64, float64, float64, string) gfxgo.Rect, pageOrigRect gfxgo.Rect, mapBodyRect func(gfxgo.Rect) gfxgo.Rect, fonts *fontCatalog, defLatin, defEA, defCS string, scale float64, bw bool, sheetRTL bool) {
	if len(timelines) == 0 {
		return
	}
	for _, tl := range timelines {
		if tl.Hidden || (tl.PrintObject != nil && !*tl.PrintObject) {
			continue
		}
		accent, panelBg, selBg, unselBg, bdrClr, txtClr, _ := xlsxResolveSlicerPalette(tl.StyleName, theme, bw)
		mode := uint8(0)
		if tl.Absolute {
			mode = 2
		} else if tl.OneCell || (tl.Width > 0 && tl.Height > 0 && tl.ToCol <= tl.FromCol && tl.ToRow <= tl.FromRow) {
			mode = 1
		}
		w, h := tl.Width, tl.Height
		if mode == 0 && tl.ToCol <= tl.FromCol && tl.ToRow <= tl.FromRow {
			mode = 1
			if w <= 0 {
				w = 240
			}
			if h <= 0 {
				h = 96
			}
		} else if mode != 0 {
			if w <= 0 {
				w = 240
			}
			if h <= 0 {
				h = 96
			}
		}
		rOrig := resolveRect(mode, tl.FromCol, tl.FromRow, tl.FromColOff, tl.FromRowOff, tl.ToCol, tl.ToRow, tl.ToColOff, tl.ToRowOff, w, h, tl.AbsX, tl.AbsY, tl.EditAs)
		if rOrig.Width() <= 8 || rOrig.Height() <= 8 {
			continue
		}
		if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
			continue
		}
		dst := mapBodyRect(rOrig)
		var cpb gfxgo.PathBuilder
		cpb.AddRect(dst)
		scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		var bgPB gfxgo.PathBuilder
		bgPB.AddRect(dst)
		scene.AddPath(&ScenePath{
			Path:     bgPB.Build(),
			Fill:     SolidScenePaint(panelBg),
			Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.75*scale, 0.5)},
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		})
		pad := 6.0 * scale
		curY := dst.Min.Y + 4*scale
		fs := math.Max(8.5*scale, 5.0)
		showHdr := tl.ShowHeader == nil || *tl.ShowHeader
		capTxt := tl.Caption
		if capTxt == "" {
			capTxt = tl.SourceName
		}
		if capTxt == "" {
			capTxt = tl.Name
		}
		hasSel := strings.TrimSpace(tl.SelectionStart) != "" || strings.TrimSpace(tl.SelectionEnd) != ""
		if showHdr {
			iconSz := fs * 1.15
			clearX := dst.Max.X - iconSz - pad
			if sheetRTL {
				clearX = dst.Min.X + pad
			}
			if capTxt != "" {
				capX := dst.Min.X + pad
				if sheetRTL {
					cw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, true, false, fs, capTxt, true)
					capX = dst.Max.X - pad - cw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, capX, curY, fs, defLatin, defEA, defCS, true, false, txtClr, capTxt, sheetRTL) {
					scene.AddText(stx)
				}
			}
			xlsxDrawClearFilterIcon(scene, clearX, curY, iconSz, hasSel, accent, scale, bw)
			curY += fs*1.35 + 2*scale
		}
		showSelLbl := tl.ShowSelectionLabel == nil || *tl.ShowSelectionLabel
		showLevel := tl.ShowTimeLevel == nil || *tl.ShowTimeLevel
		levelLabel := "MONTHS"
		switch tl.Level {
		case 0:
			levelLabel = "YEARS"
		case 1:
			levelLabel = "QUARTERS"
		case 2:
			levelLabel = "MONTHS"
		case 3:
			levelLabel = "DAYS"
		}
		if showSelLbl || showLevel {
			if showSelLbl {
				selText := "All Periods"
				s1 := strings.TrimSpace(tl.SelectionStart)
				s2 := strings.TrimSpace(tl.SelectionEnd)
				if s1 != "" && s2 != "" {
					if len(s1) > 10 {
						s1 = s1[:10]
					}
					if len(s2) > 10 {
						s2 = s2[:10]
					}
					selText = s1 + " - " + s2
				} else if s1 != "" {
					selText = s1
				} else if s2 != "" {
					selText = s2
				}
				selX := dst.Min.X + pad
				if sheetRTL {
					sw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs*0.86, selText, true)
					selX = dst.Max.X - pad - sw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, selX, curY, fs*0.86, defLatin, defEA, defCS, false, false, txtClr, selText, sheetRTL) {
					scene.AddText(stx)
				}
			}
			if showLevel {
				lvlTxt := levelLabel + " v"
				lvlW := float64(len(lvlTxt)) * fs * 0.48
				lvlX := math.Max(dst.Min.X+pad, dst.Max.X-pad-lvlW)
				if sheetRTL {
					lvlX = dst.Min.X + pad
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, lvlX, curY, fs*0.82, defLatin, defEA, defCS, true, false, accent, lvlTxt, sheetRTL) {
					scene.AddText(stx)
				}
			}
			curY += fs*1.25 + 3*scale
		}
		showScroll := tl.ShowHorizontalScrollbar == nil || *tl.ShowHorizontalScrollbar
		scrollH := 0.0
		if showScroll {
			scrollH = 7.0 * scale
		}
		trackY := curY + fs*1.15
		trackH := dst.Max.Y - trackY - scrollH - 5*scale
		if trackH > 6*scale && dst.Width() > 2*pad+12*scale {
			tStart, okS := xlsxParseTimelineDateStr(tl.SelectionStart)
			tEnd, okE := xlsxParseTimelineDateStr(tl.SelectionEnd)
			if !okS && okE {
				tStart, okS = tEnd, true
			}
			if !okE && okS {
				tEnd, okE = tStart, true
			}
			if okS && okE && tEnd.Before(tStart) {
				tStart, tEnd = tEnd, tStart
			}
			bStart, okBS := xlsxParseTimelineDateStr(tl.BoundsStart)
			bEnd, okBE := xlsxParseTimelineDateStr(tl.BoundsEnd)
			if okBS && !okBE {
				bEnd, okBE = bStart, true
			}
			if !okBS && okBE {
				bStart, okBS = bEnd, true
			}
			if okBS && okBE && bEnd.Before(bStart) {
				bStart, bEnd = bEnd, bStart
			}
			scrollPos, okScroll := xlsxParseTimelineDateStr(tl.ScrollPosition)
			anchorDate := time.Now().UTC()
			if okScroll {
				anchorDate = scrollPos
			} else if okBS {
				anchorDate = bStart
			} else if okS {
				anchorDate = tStart
			}
			rangeStart, rangeEnd := bStart, bEnd
			hasRange := okBS && okBE
			if !hasRange && okS && okE {
				rangeStart, rangeEnd, hasRange = tStart, tEnd, true
			}
			type tlBlock struct {
				label    string
				selected bool
			}
			var blocks []tlBlock
			switch tl.Level {
			case 0:
				y0 := anchorDate.Year()
				y1 := y0 + 4
				if hasRange {
					y0 = rangeStart.Year()
					y1 = rangeEnd.Year()
					if okScroll && scrollPos.Year() >= y0 && scrollPos.Year() <= y1 {
						y0 = scrollPos.Year()
					}
					if y1-y0 > 9 {
						y1 = y0 + 9
					}
					if y1 < y0 {
						y1 = y0
					}
				}
				for yy := y0; yy <= y1; yy++ {
					sel := !hasSel
					if okS && okE {
						sel = yy >= tStart.Year() && yy <= tEnd.Year()
					}
					blocks = append(blocks, tlBlock{label: strconv.Itoa(yy), selected: sel})
				}
			case 1:
				qStartDate := time.Date(anchorDate.Year(), time.Month(((int(anchorDate.Month())-1)/3)*3+1), 1, 0, 0, 0, 0, time.UTC)
				maxQ := 4
				if hasRange {
					rs := time.Date(rangeStart.Year(), time.Month(((int(rangeStart.Month())-1)/3)*3+1), 1, 0, 0, 0, 0, time.UTC)
					if okScroll && !scrollPos.Before(rs) && !scrollPos.After(rangeEnd) {
						qStartDate = time.Date(scrollPos.Year(), time.Month(((int(scrollPos.Month())-1)/3)*3+1), 1, 0, 0, 0, 0, time.UTC)
					} else {
						qStartDate = rs
					}
					totalQ := (rangeEnd.Year()-qStartDate.Year())*4 + (int(rangeEnd.Month())-int(qStartDate.Month()))/3 + 1
					if totalQ < 1 {
						totalQ = 1
					}
					if totalQ > 12 {
						totalQ = 12
					}
					maxQ = totalQ
				} else {
					qStartDate = time.Date(anchorDate.Year(), time.January, 1, 0, 0, 0, 0, time.UTC)
				}
				for qi := 0; qi < maxQ; qi++ {
					qs := qStartDate.AddDate(0, qi*3, 0)
					qe := qs.AddDate(0, 3, -1)
					sel := !hasSel
					if okS && okE {
						sel = !qe.Before(tStart) && !qs.After(tEnd)
					}
					qNum := (int(qs.Month())-1)/3 + 1
					lbl := "Q" + strconv.Itoa(qNum)
					if qi == 0 || qNum == 1 {
						lbl = strconv.Itoa(qs.Year()) + " " + lbl
					}
					blocks = append(blocks, tlBlock{label: lbl, selected: sel})
				}
			case 3:
				baseDay := time.Date(anchorDate.Year(), anchorDate.Month(), anchorDate.Day(), 0, 0, 0, 0, time.UTC)
				maxDays := 7
				if hasRange {
					rs := time.Date(rangeStart.Year(), rangeStart.Month(), rangeStart.Day(), 0, 0, 0, 0, time.UTC)
					re := time.Date(rangeEnd.Year(), rangeEnd.Month(), rangeEnd.Day(), 0, 0, 0, 0, time.UTC)
					if okScroll && !scrollPos.Before(rs) && !scrollPos.After(re) {
						baseDay = time.Date(scrollPos.Year(), scrollPos.Month(), scrollPos.Day(), 0, 0, 0, 0, time.UTC)
					} else {
						baseDay = rs
					}
					span := int(re.Sub(baseDay).Hours()/24) + 1
					if span < 1 {
						span = 1
					}
					if span > 14 {
						span = 14
					}
					maxDays = span
				}
				for i := 0; i < maxDays; i++ {
					d := baseDay.AddDate(0, 0, i)
					sel := !hasSel
					if okS && okE {
						sel = !d.Before(time.Date(tStart.Year(), tStart.Month(), tStart.Day(), 0, 0, 0, 0, time.UTC)) && !d.After(time.Date(tEnd.Year(), tEnd.Month(), tEnd.Day(), 0, 0, 0, 0, time.UTC))
					}
					blocks = append(blocks, tlBlock{label: d.Format("01/02"), selected: sel})
				}
			default:
				monthNames := [12]string{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"}
				mStartDate := time.Date(anchorDate.Year(), time.January, 1, 0, 0, 0, 0, time.UTC)
				maxM := 12
				if hasRange {
					rs := time.Date(rangeStart.Year(), rangeStart.Month(), 1, 0, 0, 0, 0, time.UTC)
					if okScroll && !scrollPos.Before(rs) && !scrollPos.After(rangeEnd) {
						mStartDate = time.Date(scrollPos.Year(), scrollPos.Month(), 1, 0, 0, 0, 0, time.UTC)
					} else {
						mStartDate = rs
					}
					totalM := (rangeEnd.Year()-mStartDate.Year())*12 + int(rangeEnd.Month()) - int(mStartDate.Month()) + 1
					if totalM < 1 {
						totalM = 1
					}
					if totalM > 12 {
						totalM = 12
					}
					maxM = totalM
				}
				for mi := 0; mi < maxM; mi++ {
					ms := mStartDate.AddDate(0, mi, 0)
					me := ms.AddDate(0, 1, -1)
					sel := !hasSel
					if okS && okE {
						sel = !me.Before(tStart) && !ms.After(tEnd)
					}
					lbl := monthNames[int(ms.Month())-1]
					if mi == 0 || ms.Month() == time.January {
						lbl = strconv.Itoa(ms.Year()) + " " + lbl
					}
					blocks = append(blocks, tlBlock{label: lbl, selected: sel})
				}
			}
			trackW := dst.Width() - 2*pad
			blkW := trackW / float64(len(blocks))
			firstSel, lastSel := -1, -1
			for bi, blk := range blocks {
				bx := dst.Min.X + pad + float64(bi)*blkW
				if sheetRTL {
					bx = dst.Max.X - pad - float64(bi+1)*blkW
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, bx+1.5*scale, curY, fs*0.72, defLatin, defEA, defCS, false, false, txtClr, blk.label, sheetRTL) {
					scene.AddText(stx)
				}
				fillC := unselBg
				if blk.selected {
					fillC = selBg
					if firstSel < 0 {
						firstSel = bi
					}
					lastSel = bi
				}
				var bpb gfxgo.PathBuilder
				bpb.AddRect(gfxgo.RectXYWH(bx, trackY, blkW, trackH))
				scene.AddPath(&ScenePath{
					Path:     bpb.Build(),
					Fill:     SolidScenePaint(fillC),
					Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.45*scale, 0.3)},
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
			}
			if firstSel >= 0 && lastSel >= firstSel {
				sx := dst.Min.X + pad + float64(firstSel)*blkW
				sw := float64(lastSel-firstSel+1) * blkW
				if sheetRTL {
					sx = dst.Max.X - pad - float64(lastSel+1)*blkW
				}
				var spb gfxgo.PathBuilder
				spb.AddRect(gfxgo.RectXYWH(sx, trackY, sw, trackH))
				scene.AddPath(&ScenePath{
					Path:     spb.Build(),
					Fill:     SolidScenePaint(xlsxMixColor(accent, gfxgo.White, 0.35)),
					Stroke:   &SceneStroke{Paint: SolidScenePaint(accent), Width: max(1.1*scale, 0.6)},
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  0.85,
				})
				handleW := math.Min(3.2*scale, blkW*0.3)
				var hpb gfxgo.PathBuilder
				hpb.AddRect(gfxgo.RectXYWH(sx-handleW*0.5, trackY+trackH*0.18, handleW, trackH*0.64))
				hpb.AddRect(gfxgo.RectXYWH(sx+sw-handleW*0.5, trackY+trackH*0.18, handleW, trackH*0.64))
				scene.AddPath(&ScenePath{
					Path:     hpb.Build(),
					Fill:     SolidScenePaint(accent),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
			}
			if showScroll {
				scY := dst.Max.Y - scrollH - 2*scale
				var scPB gfxgo.PathBuilder
				scPB.AddRect(gfxgo.RectXYWH(dst.Min.X+pad, scY, trackW, scrollH*0.65))
				scene.AddPath(&ScenePath{
					Path:     scPB.Build(),
					Fill:     SolidScenePaint(unselBg),
					Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.4*scale, 0.25)},
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
			}
		}
		scene.PopClip()
	}
}

// xlsxResolveFormControlItems 解析表单控件InputRange列表项与SelectedIndex/LinkedCell对应选中索引
// 入参: fc 表单控件定义, s 当前工作表, allSheets 工作簿全部工作表切片, definedNames 工作簿命名定义切片
// 返回: []string 选项文本切片, int 0基选中索引（无选中返回-1）
func xlsxResolveFormControlItems(fc SheetFormControl, s *Sheet, allSheets []*Sheet, definedNames []DefinedName) ([]string, int) {
	resolveRef := func(expr string) (*Sheet, CellRange, bool) {
		raw := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(expr), "="))
		if raw == "" {
			return nil, CellRange{}, false
		}
		for _, dn := range definedNames {
			if strings.EqualFold(strings.TrimSpace(dn.Name), raw) && strings.TrimSpace(dn.Formula) != "" {
				raw = strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(dn.Formula), "="))
				break
			}
		}
		target := s
		part := raw
		if bang := strings.LastIndexByte(raw, '!'); bang > 0 {
			sName := xlsxUnquoteSheetName(raw[:bang])
			part = raw[bang+1:]
			target = nil
			for _, ash := range allSheets {
				if ash != nil && strings.EqualFold(ash.Name, sName) {
					target = ash
					break
				}
			}
		}
		if target == nil {
			return nil, CellRange{}, false
		}
		if rng, ok := xlsxParseRangeRef(part); ok {
			return target, rng, true
		}
		if r, c, ok := xlsxParseCellRef(part); ok {
			return target, CellRange{StartRow: r, StartCol: c, EndRow: r, EndCol: c}, true
		}
		return nil, CellRange{}, false
	}
	var items []string
	if ts, rng, ok := resolveRef(fc.InputRange); ok {
		for r := rng.StartRow; r <= rng.EndRow && len(items) < 256; r++ {
			for c := rng.StartCol; c <= rng.EndCol && len(items) < 256; c++ {
				cell := ts.Cell(r, c)
				items = append(items, cell.Text)
			}
		}
	}
	selIdx := fc.SelectedIndex - 1
	if selIdx < 0 && fc.LinkedCell != "" {
		if ts, rng, ok := resolveRef(fc.LinkedCell); ok {
			cell := ts.Cell(rng.StartRow, rng.StartCol)
			if v, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && v >= 1 {
				selIdx = int(math.Round(v)) - 1
			} else if v, err := strconv.Atoi(strings.TrimSpace(cell.Text)); err == nil && v >= 1 {
				selIdx = v - 1
			}
		}
	}
	if selIdx < 0 || selIdx >= len(items) {
		selIdx = -1
	}
	return items, selIdx
}

// xlsxRenderFormControls 在页面场景上渲染完整传统表单控件（按钮、三态复选框、单选框、分组框、下拉框、列表框、滚动条、微调框、编辑框与标签并适配RTL）
// 入参: scene 目标页面场景, controls 表单控件切片, s 当前工作表, allSheets 工作簿全部工作表切片, definedNames 工作簿命名定义切片, resolveRect 锚点矩形映射函数, pageOrigRect 当前页源区域矩形, mapBodyRect 页内坐标映射函数, fonts 字体目录, defLatin 默认拉丁字体, defEA 默认东亚字体, defCS 默认复杂脚本字体, scale 页面缩放因子, bw 是否黑白打印模式, sheetRTL 工作表是否从右到左
func xlsxRenderFormControls(scene *PageScene, controls []SheetFormControl, s *Sheet, allSheets []*Sheet, definedNames []DefinedName, resolveRect func(uint8, int, int, float64, float64, int, int, float64, float64, float64, float64, float64, float64, string) gfxgo.Rect, pageOrigRect gfxgo.Rect, mapBodyRect func(gfxgo.Rect) gfxgo.Rect, fonts *fontCatalog, defLatin, defEA, defCS string, scale float64, bw bool, sheetRTL bool) {
	if len(controls) == 0 {
		return
	}
	bdrClr := rgb8Color(0x66, 0x66, 0x66)
	btnBg := rgb8Color(0xE8, 0xE8, 0xE8)
	selBg := rgb8Color(0xD9, 0xE8, 0xFB)
	if bw {
		bdrClr = gfxgo.Black
		btnBg = gfxgo.White
		selBg = rgb8Color(0xE6, 0xE6, 0xE6)
	}
	fs := math.Max(8.5*scale, 5.0)
	drawTriArrow := func(cx, cy, sz float64, dir int) {
		var pb gfxgo.PathBuilder
		switch dir {
		case 0:
			pb.MoveTo(gfxgo.Pt(cx, cy-sz))
			pb.LineTo(gfxgo.Pt(cx-sz, cy+sz))
			pb.LineTo(gfxgo.Pt(cx+sz, cy+sz))
		case 1:
			pb.MoveTo(gfxgo.Pt(cx, cy+sz))
			pb.LineTo(gfxgo.Pt(cx-sz, cy-sz))
			pb.LineTo(gfxgo.Pt(cx+sz, cy-sz))
		case 2:
			pb.MoveTo(gfxgo.Pt(cx-sz, cy))
			pb.LineTo(gfxgo.Pt(cx+sz, cy-sz))
			pb.LineTo(gfxgo.Pt(cx+sz, cy+sz))
		default:
			pb.MoveTo(gfxgo.Pt(cx+sz, cy))
			pb.LineTo(gfxgo.Pt(cx-sz, cy-sz))
			pb.LineTo(gfxgo.Pt(cx-sz, cy+sz))
		}
		pb.Close()
		scene.AddPath(&ScenePath{Path: pb.Build(), Fill: SolidScenePaint(gfxgo.Black), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
	}
	for _, fc := range controls {
		if fc.PrintObject != nil && !*fc.PrintObject {
			continue
		}
		rOrig := resolveRect(0, fc.FromCol, fc.FromRow, fc.FromColOff, fc.FromRowOff, fc.ToCol, fc.ToRow, fc.ToColOff, fc.ToRowOff, 0, 0, 0, 0, "")
		if rOrig.Width() <= 4 || rOrig.Height() <= 4 {
			continue
		}
		if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
			continue
		}
		dst := mapBodyRect(rOrig)
		var cpb gfxgo.PathBuilder
		cpb.AddRect(dst)
		scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		kind := strings.ToLower(strings.TrimSpace(fc.ObjectType))
		switch kind {
		case "checkbox":
			boxSz := math.Min(9*scale, math.Max(dst.Height()-4*scale, 4))
			bx := dst.Min.X + 2*scale
			if sheetRTL {
				bx = dst.Max.X - 2*scale - boxSz
			}
			by := dst.Min.Y + (dst.Height()-boxSz)*0.5
			var bpb gfxgo.PathBuilder
			bpb.AddRect(gfxgo.RectXYWH(bx, by, boxSz, boxSz))
			scene.AddPath(&ScenePath{
				Path:     bpb.Build(),
				Fill:     SolidScenePaint(gfxgo.White),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.7*scale, 0.45)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			if fc.Mixed {
				var mpb gfxgo.PathBuilder
				mpb.AddRect(gfxgo.RectXYWH(bx+boxSz*0.22, by+boxSz*0.22, boxSz*0.56, boxSz*0.56))
				mixClr := rgb8Color(0x66, 0x66, 0x66)
				if bw {
					mixClr = gfxgo.Black
				}
				scene.AddPath(&ScenePath{Path: mpb.Build(), Fill: SolidScenePaint(mixClr), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			} else if fc.Checked {
				var ck gfxgo.PathBuilder
				ck.MoveTo(gfxgo.Pt(bx+boxSz*0.2, by+boxSz*0.52))
				ck.LineTo(gfxgo.Pt(bx+boxSz*0.44, by+boxSz*0.76))
				ck.LineTo(gfxgo.Pt(bx+boxSz*0.82, by+boxSz*0.24))
				scene.AddPath(&ScenePath{
					Path:    ck.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: max(1.1*scale, 0.65)},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				})
			}
			if fc.Text != "" {
				tx := bx + boxSz + 4*scale
				if sheetRTL {
					tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, fc.Text, true)
					tx = bx - 4*scale - tw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, dst.Min.Y+(dst.Height()-fs*1.1)*0.5, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, fc.Text, sheetRTL) {
					scene.AddText(stx)
				}
			}
		case "radio":
			rad := math.Min(4.5*scale, math.Max(dst.Height()*0.3, 2.5))
			cx := dst.Min.X + 2*scale + rad
			if sheetRTL {
				cx = dst.Max.X - 2*scale - rad
			}
			cy := dst.Min.Y + dst.Height()*0.5
			var rpb gfxgo.PathBuilder
			rpb.AddCircle(gfxgo.Pt(cx, cy), rad)
			scene.AddPath(&ScenePath{
				Path:     rpb.Build(),
				Fill:     SolidScenePaint(gfxgo.White),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.7*scale, 0.45)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			if fc.Checked {
				var ipb gfxgo.PathBuilder
				ipb.AddCircle(gfxgo.Pt(cx, cy), rad*0.5)
				scene.AddPath(&ScenePath{
					Path:     ipb.Build(),
					Fill:     SolidScenePaint(gfxgo.Black),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
			}
			if fc.Text != "" {
				tx := cx + rad + 4*scale
				if sheetRTL {
					tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, fc.Text, true)
					tx = cx - rad - 4*scale - tw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, dst.Min.Y+(dst.Height()-fs*1.1)*0.5, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, fc.Text, sheetRTL) {
					scene.AddText(stx)
				}
			}
		case "gbox":
			var gpb gfxgo.PathBuilder
			gpb.AddRect(gfxgo.Rect{Min: gfxgo.Pt(dst.Min.X+1*scale, dst.Min.Y+fs*0.6), Max: gfxgo.Pt(dst.Max.X-1*scale, dst.Max.Y-1*scale)})
			scene.AddPath(&ScenePath{
				Path:    gpb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.6*scale, 0.4)},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			})
			if fc.Text != "" {
				tx := dst.Min.X + 6*scale
				if sheetRTL {
					tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, fc.Text, true)
					tx = dst.Max.X - 6*scale - tw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, dst.Min.Y, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, fc.Text, sheetRTL) {
					scene.AddText(stx)
				}
			}
		case "drop":
			var dpb gfxgo.PathBuilder
			dpb.AddRect(dst)
			scene.AddPath(&ScenePath{
				Path:     dpb.Build(),
				Fill:     SolidScenePaint(gfxgo.White),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.7*scale, 0.45)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			arrW := math.Min(12*scale, dst.Width()*0.3)
			arrRect := gfxgo.Rect{Min: gfxgo.Pt(dst.Max.X-arrW, dst.Min.Y), Max: dst.Max}
			if sheetRTL {
				arrRect = gfxgo.Rect{Min: dst.Min, Max: gfxgo.Pt(dst.Min.X+arrW, dst.Max.Y)}
			}
			var apb gfxgo.PathBuilder
			apb.AddRect(arrRect)
			scene.AddPath(&ScenePath{
				Path:     apb.Build(),
				Fill:     SolidScenePaint(btnBg),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			drawTriArrow((arrRect.Min.X+arrRect.Max.X)*0.5, (arrRect.Min.Y+arrRect.Max.Y)*0.5, math.Min(arrW*0.26, dst.Height()*0.22), 1)
			disp := fc.Text
			if items, selIdx := xlsxResolveFormControlItems(fc, s, allSheets, definedNames); selIdx >= 0 && selIdx < len(items) && items[selIdx] != "" {
				disp = items[selIdx]
			}
			if disp != "" {
				tx := dst.Min.X + 3*scale
				if sheetRTL {
					tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, disp, true)
					tx = dst.Max.X - 3*scale - tw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, dst.Min.Y+(dst.Height()-fs*1.1)*0.5, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, disp, sheetRTL) {
					scene.AddText(stx)
				}
			}
		case "list":
			var lpb gfxgo.PathBuilder
			lpb.AddRect(dst)
			scene.AddPath(&ScenePath{
				Path:     lpb.Build(),
				Fill:     SolidScenePaint(gfxgo.White),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.7*scale, 0.45)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			sbW := math.Min(10*scale, dst.Width()*0.25)
			sbRect := gfxgo.Rect{Min: gfxgo.Pt(dst.Max.X-sbW, dst.Min.Y), Max: dst.Max}
			listMinX, listMaxX := dst.Min.X, dst.Max.X-sbW
			if sheetRTL {
				sbRect = gfxgo.Rect{Min: dst.Min, Max: gfxgo.Pt(dst.Min.X+sbW, dst.Max.Y)}
				listMinX, listMaxX = dst.Min.X+sbW, dst.Max.X
			}
			var sbPB gfxgo.PathBuilder
			sbPB.AddRect(sbRect)
			scene.AddPath(&ScenePath{
				Path:     sbPB.Build(),
				Fill:     SolidScenePaint(btnBg),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.45*scale, 0.3)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			items, selIdx := xlsxResolveFormControlItems(fc, s, allSheets, definedNames)
			rowH := fs * 1.35
			curY := dst.Min.Y + 1.5*scale
			for idx, item := range items {
				if curY+rowH > dst.Max.Y-1*scale {
					break
				}
				if idx == selIdx {
					var hlPB gfxgo.PathBuilder
					hlPB.AddRect(gfxgo.RectXYWH(listMinX+0.5*scale, curY, math.Max(listMaxX-listMinX-1*scale, 1), rowH))
					scene.AddPath(&ScenePath{Path: hlPB.Build(), Fill: SolidScenePaint(selBg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				}
				if item != "" {
					tx := listMinX + 3*scale
					if sheetRTL {
						tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, item, true)
						tx = listMaxX - 3*scale - tw
					}
					for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, curY+(rowH-fs*1.05)*0.5, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, item, sheetRTL) {
						scene.AddText(stx)
					}
				}
				curY += rowH
			}
		case "scroll":
			var trPB gfxgo.PathBuilder
			trPB.AddRect(dst)
			scene.AddPath(&ScenePath{
				Path:     trPB.Build(),
				Fill:     SolidScenePaint(rgb8Color(0xF2, 0xF2, 0xF2)),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.6*scale, 0.4)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			frac := 0.0
			if fc.Max > fc.Min {
				frac = clamp01(float64(fc.Val-fc.Min) / float64(fc.Max-fc.Min))
			}
			horiz := dst.Width() >= dst.Height()
			if horiz {
				btnSz := math.Min(dst.Height(), dst.Width()*0.28)
				var b1, b2 gfxgo.PathBuilder
				b1.AddRect(gfxgo.RectXYWH(dst.Min.X, dst.Min.Y, btnSz, dst.Height()))
				b2.AddRect(gfxgo.RectXYWH(dst.Max.X-btnSz, dst.Min.Y, btnSz, dst.Height()))
				scene.AddPath(&ScenePath{Path: b1.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				scene.AddPath(&ScenePath{Path: b2.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				drawTriArrow(dst.Min.X+btnSz*0.5, dst.Min.Y+dst.Height()*0.5, btnSz*0.25, 2)
				drawTriArrow(dst.Max.X-btnSz*0.5, dst.Min.Y+dst.Height()*0.5, btnSz*0.25, 3)
				trackL := dst.Width() - 2*btnSz
				if trackL > 4 {
					thumbW := math.Max(math.Min(trackL*0.25, dst.Height()*1.5), 4*scale)
					if thumbW > trackL {
						thumbW = trackL
					}
					thumbX := dst.Min.X + btnSz + (trackL-thumbW)*frac
					if sheetRTL {
						thumbX = dst.Max.X - btnSz - thumbW - (trackL-thumbW)*frac
					}
					var thPB gfxgo.PathBuilder
					thPB.AddRect(gfxgo.RectXYWH(thumbX, dst.Min.Y+0.5*scale, thumbW, math.Max(dst.Height()-1*scale, 1)))
					scene.AddPath(&ScenePath{Path: thPB.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				}
			} else {
				btnSz := math.Min(dst.Width(), dst.Height()*0.28)
				var b1, b2 gfxgo.PathBuilder
				b1.AddRect(gfxgo.RectXYWH(dst.Min.X, dst.Min.Y, dst.Width(), btnSz))
				b2.AddRect(gfxgo.RectXYWH(dst.Min.X, dst.Max.Y-btnSz, dst.Width(), btnSz))
				scene.AddPath(&ScenePath{Path: b1.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				scene.AddPath(&ScenePath{Path: b2.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				drawTriArrow(dst.Min.X+dst.Width()*0.5, dst.Min.Y+btnSz*0.5, btnSz*0.25, 0)
				drawTriArrow(dst.Min.X+dst.Width()*0.5, dst.Max.Y-btnSz*0.5, btnSz*0.25, 1)
				trackL := dst.Height() - 2*btnSz
				if trackL > 4 {
					thumbH := math.Max(math.Min(trackL*0.25, dst.Width()*1.5), 4*scale)
					if thumbH > trackL {
						thumbH = trackL
					}
					thumbY := dst.Min.Y + btnSz + (trackL-thumbH)*frac
					var thPB gfxgo.PathBuilder
					thPB.AddRect(gfxgo.RectXYWH(dst.Min.X+0.5*scale, thumbY, math.Max(dst.Width()-1*scale, 1), thumbH))
					scene.AddPath(&ScenePath{Path: thPB.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.5*scale, 0.35)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				}
			}
		case "spin":
			halfH := dst.Height() * 0.5
			var uPB, dPB gfxgo.PathBuilder
			uPB.AddRect(gfxgo.RectXYWH(dst.Min.X, dst.Min.Y, dst.Width(), halfH))
			dPB.AddRect(gfxgo.RectXYWH(dst.Min.X, dst.Min.Y+halfH, dst.Width(), halfH))
			scene.AddPath(&ScenePath{Path: uPB.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.6*scale, 0.4)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			scene.AddPath(&ScenePath{Path: dPB.Build(), Fill: SolidScenePaint(btnBg), Stroke: &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.6*scale, 0.4)}, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			asz := math.Min(dst.Width()*0.24, halfH*0.32)
			drawTriArrow(dst.Min.X+dst.Width()*0.5, dst.Min.Y+halfH*0.5, asz, 0)
			drawTriArrow(dst.Min.X+dst.Width()*0.5, dst.Min.Y+halfH*1.5, asz, 1)
		case "edit":
			var epb gfxgo.PathBuilder
			epb.AddRect(dst)
			scene.AddPath(&ScenePath{
				Path:     epb.Build(),
				Fill:     SolidScenePaint(gfxgo.White),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.7*scale, 0.45)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			if fc.Text != "" {
				tx := dst.Min.X + 3*scale
				if sheetRTL {
					tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, fc.Text, true)
					tx = dst.Max.X - 3*scale - tw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, dst.Min.Y+(dst.Height()-fs*1.1)*0.5, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, fc.Text, sheetRTL) {
					scene.AddText(stx)
				}
			}
		case "label":
			if fc.Text != "" {
				tx := dst.Min.X + 2*scale
				if sheetRTL {
					tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, fc.Text, true)
					tx = dst.Max.X - 2*scale - tw
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, dst.Min.Y+(dst.Height()-fs*1.1)*0.5, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, fc.Text, sheetRTL) {
					scene.AddText(stx)
				}
			}
		default:
			var bpb gfxgo.PathBuilder
			bpb.AddRect(dst)
			scene.AddPath(&ScenePath{
				Path:     bpb.Build(),
				Fill:     SolidScenePaint(btnBg),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: max(0.75*scale, 0.5)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			if fc.Text != "" {
				tw := xlsxMeasureBiDiScriptText(fonts, defLatin, defEA, defCS, false, false, fs, fc.Text, sheetRTL)
				tx := dst.Min.X + math.Max(2*scale, (dst.Width()-tw)*0.5)
				ty := dst.Min.Y + (dst.Height()-fs*1.1)*0.5
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, ty, fs, defLatin, defEA, defCS, false, false, gfxgo.Black, fc.Text, sheetRTL) {
					scene.AddText(stx)
				}
			}
		}
		scene.PopClip()
	}
}

// xlsxRenderOLEAndActiveXPreviews 仅渲染OLE嵌入对象与ActiveX控件在包内自带的静态预览图（EMF/WMF/PNG/JPEG等）并遵守Hidden与PrintObject开关
// 入参: scene 目标页面场景, oles OLE嵌入对象切片, controls ActiveX控件切片, resolveRect 锚点矩形映射函数, pageOrigRect 当前页源区域矩形, mapBodyRect 页内坐标映射函数, fonts 字体目录, bw 是否黑白打印模式
// 返回: map[string]bool 已通过静态预览图绘制的关联VML图形ID集合（供后续VML去重）
func xlsxRenderOLEAndActiveXPreviews(scene *PageScene, oles []SheetOLEObject, controls []SheetActiveXControl, resolveRect func(uint8, int, int, float64, float64, int, int, float64, float64, float64, float64, float64, float64, string) gfxgo.Rect, pageOrigRect gfxgo.Rect, mapBodyRect func(gfxgo.Rect) gfxgo.Rect, fonts *fontCatalog, bw bool) map[string]bool {
	var drawnShapeIDs map[string]bool
	renderOne := func(hasAnchor, hidden bool, printObj *bool, fCol, fRow int, fColOff, fRowOff float64, tCol, tRow int, tColOff, tRowOff float64, data []byte, format string, shapeID int) {
		if hidden || (printObj != nil && !*printObj) || !hasAnchor || len(data) == 0 {
			return
		}
		rOrig := resolveRect(0, fCol, fRow, fColOff, fRowOff, tCol, tRow, tColOff, tRowOff, 0, 0, 0, 0, "")
		if rOrig.Width() <= 1 || rOrig.Height() <= 1 {
			return
		}
		if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
			return
		}
		dst := mapBodyRect(rOrig)
		fmtLow := strings.ToLower(strings.TrimSpace(format))
		if fmtLow == "emf" || fmtLow == "wmf" {
			if elems, ok := parseMetafileToSceneElements(data, dst.Width(), dst.Height(), fonts); ok && len(elems) > 0 {
				var cpb gfxgo.PathBuilder
				cpb.AddRect(dst)
				scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				mat := gfxgo.Translate(dst.Min.X, dst.Min.Y)
				scene.Elements = append(scene.Elements, SceneElement{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1, Matrix: mat}})
				scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(elems, bw)...)
				scene.Elements = append(scene.Elements, SceneElement{Kind: SceneElementGroupPop})
				scene.PopClip()
				if shapeID > 0 {
					if drawnShapeIDs == nil {
						drawnShapeIDs = make(map[string]bool)
					}
					drawnShapeIDs[strconv.Itoa(shapeID)] = true
				}
			}
			return
		}
		if fmtLow == "" {
			fmtLow = baseimg.Detect(data)
		}
		if fmtLow == "" {
			return
		}
		scene.AddImage(&SceneImage{
			Data:         data,
			Format:       fmtLow,
			Bounds:       dst,
			Matrix:       gfxgo.Identity(),
			Opacity:      1,
			ImageEffects: xlsxMakeImageEffects(bw, false, 0, false, 0, false),
		})
		if shapeID > 0 {
			if drawnShapeIDs == nil {
				drawnShapeIDs = make(map[string]bool)
			}
			drawnShapeIDs[strconv.Itoa(shapeID)] = true
		}
	}
	for _, ole := range oles {
		renderOne(ole.HasAnchor, ole.Hidden, ole.PrintObject, ole.FromCol, ole.FromRow, ole.FromColOff, ole.FromRowOff, ole.ToCol, ole.ToRow, ole.ToColOff, ole.ToRowOff, ole.PreviewData, ole.PreviewFormat, ole.ShapeID)
	}
	for _, ac := range controls {
		renderOne(ac.HasAnchor, ac.Hidden, ac.PrintObject, ac.FromCol, ac.FromRow, ac.FromColOff, ac.FromRowOff, ac.ToCol, ac.ToRow, ac.ToColOff, ac.ToRowOff, ac.PreviewData, ac.PreviewFormat, ac.ShapeID)
	}
	return drawnShapeIDs
}

// xlsxDrawAutoFilterArrows 在视图模式下为工作表及超级表自动筛选表头单元格绘制下拉箭头与激活漏斗按钮
// 入参: scene 目标页面场景, s 当前工作表, sl 当前分页切片, colX 页内列边界数组, rowY 页内行边界数组, sheetRTL 工作表是否从右到左, scale 页面缩放因子, bw 是否黑白打印模式
func xlsxDrawAutoFilterArrows(scene *PageScene, s *Sheet, sl xlsxPageSlice, colX, rowY []float64, sheetRTL bool, scale float64, bw bool) {
	if s == nil {
		return
	}
	type afSpec struct {
		af  *SheetAutoFilter
		rng CellRange
	}
	var specs []afSpec
	if s.AutoFilter != nil && strings.TrimSpace(s.AutoFilter.Ref) != "" {
		if rng, ok := xlsxParseRangeRef(s.AutoFilter.Ref); ok {
			specs = append(specs, afSpec{af: s.AutoFilter, rng: rng})
		}
	}
	for ti := range s.Tables {
		tbl := &s.Tables[ti]
		if tbl.AutoFilter != nil && tbl.HeaderRowCount > 0 {
			rng := tbl.Ref
			if strings.TrimSpace(tbl.AutoFilter.Ref) != "" {
				if parsed, ok := xlsxParseRangeRef(tbl.AutoFilter.Ref); ok {
					rng = parsed
				}
			}
			specs = append(specs, afSpec{af: tbl.AutoFilter, rng: rng})
		}
	}
	if len(specs) == 0 {
		return
	}
	rowIdx := make(map[int][]int, len(sl.rows))
	for lr, r := range sl.rows {
		rowIdx[r] = append(rowIdx[r], lr)
	}
	colIdx := make(map[int][]int, len(sl.cols))
	for lc, c := range sl.cols {
		colIdx[c] = append(colIdx[c], lc)
	}
	bgClr := rgb8Color(0xF2, 0xF2, 0xF2)
	bdrClr := rgb8Color(0x8C, 0x8C, 0x8C)
	iconClr := rgb8Color(0x33, 0x33, 0x33)
	if bw {
		bgClr = gfxgo.White
		bdrClr = gfxgo.Black
		iconClr = gfxgo.Black
	}
	for _, sp := range specs {
		lrs := rowIdx[sp.rng.StartRow]
		if len(lrs) == 0 {
			continue
		}
		fcByCol := make(map[int]SheetFilterColumn, len(sp.af.FilterColumns))
		for _, fc := range sp.af.FilterColumns {
			fcByCol[fc.ColID] = fc
		}
		for c := sp.rng.StartCol; c <= sp.rng.EndCol; c++ {
			colID := c - sp.rng.StartCol
			fc, hasFC := fcByCol[colID]
			if hasFC && (fc.HiddenButton || (fc.ShowButton != nil && !*fc.ShowButton)) {
				continue
			}
			active := hasFC && (len(fc.Values) > 0 || fc.Blank || len(fc.DateGroups) > 0 || len(fc.CustomFilters) > 0 || fc.Top10 != nil || fc.DynamicFilter != nil || fc.ColorFilter != nil || fc.IconFilter != nil)
			lcs := colIdx[c]
			for _, lr := range lrs {
				for _, lc := range lcs {
					cx0, cx1 := math.Min(colX[lc], colX[lc+1]), math.Max(colX[lc], colX[lc+1])
					cy0, cy1 := rowY[lr], rowY[lr+1]
					cw, ch := cx1-cx0, cy1-cy0
					btnSz := math.Min(math.Min(10.0*scale, ch-2*scale), cw*0.45)
					if btnSz < 3.5 {
						continue
					}
					bx := cx1 - btnSz - 1.5*scale
					if sheetRTL {
						bx = cx0 + 1.5*scale
					}
					by := cy1 - btnSz - 1.5*scale
					var bpb gfxgo.PathBuilder
					bpb.AddRect(gfxgo.RectXYWH(bx, by, btnSz, btnSz))
					scene.AddPath(&ScenePath{
						Path:     bpb.Build(),
						Fill:     SolidScenePaint(bgClr),
						Stroke:   &SceneStroke{Paint: SolidScenePaint(bdrClr), Width: math.Max(0.45*scale, 0.3)},
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					})
					var ipb gfxgo.PathBuilder
					if active {
						ipb.MoveTo(gfxgo.Pt(bx+btnSz*0.18, by+btnSz*0.24))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.82, by+btnSz*0.24))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.58, by+btnSz*0.54))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.58, by+btnSz*0.80))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.42, by+btnSz*0.72))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.42, by+btnSz*0.54))
						ipb.Close()
					} else {
						ipb.MoveTo(gfxgo.Pt(bx+btnSz*0.24, by+btnSz*0.38))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.76, by+btnSz*0.38))
						ipb.LineTo(gfxgo.Pt(bx+btnSz*0.50, by+btnSz*0.68))
						ipb.Close()
					}
					scene.AddPath(&ScenePath{
						Path:     ipb.Build(),
						Fill:     SolidScenePaint(iconClr),
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					})
				}
			}
		}
	}
}

// xlsxBuildPageScene 将工作表单个分页切片排版为矢量、样式、条件格式、迷你图、绘图与语义完整的PageScene
// 入参: pageIdx 全局0基页码, sheetIdx 工作表0基索引, sliceIdx 表内分页0基索引, s 当前工作表, layout 工作表排版布局, allLayouts 工作簿全部工作表布局映射, fonts 字体目录, ts 主题样式表, pkg 只读OPC容器包, styles 工作簿样式表, allSheets 全部工作表切片, definedNames 命名定义切片, externalLinks 外部链接切片, date1904 是否启用1904日期历法, sheetStart 各工作表首页全局页码映射, docTitle 文档标题, layOpts 全局分页渲染覆盖选项
// 返回: *PageScene 排版完成的页面场景
func xlsxBuildPageScene(pageIdx, sheetIdx, sliceIdx int, s *Sheet, layout *xlsxSheetLayout, allLayouts map[int]*xlsxSheetLayout, fonts *fontCatalog, ts *xlsxThemeStyle, pkg *opcPackage, styles *xlsxStyles, allSheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool, sheetStart map[int]int, docTitle string, layOpts xlsxLayoutOptions) *PageScene {
	scene := &PageScene{
		Index:      pageIdx,
		Width:      layout.pageW,
		Height:     layout.pageH,
		Background: gfxgo.White,
	}
	var theme *themeData
	if ts != nil {
		theme = ts.theme
	}
	ps := xlsxNormalizePageSetup(s.PageSetup)
	if layOpts.showGridLines != nil {
		ps.PrintGridLines = *layOpts.showGridLines
	} else if ps.GridLinesSet != nil && !*ps.GridLinesSet {
		ps.PrintGridLines = false
	}
	if layOpts.showComments != nil {
		if !*layOpts.showComments {
			ps.CellComments = "none"
		} else if ps.CellComments == "" || strings.EqualFold(ps.CellComments, "none") {
			ps.CellComments = "asDisplayed"
		}
	}
	bw := ps.BlackAndWhite
	draft := ps.Draft
	showZeros := s.View.ShowZeros == nil || *s.View.ShowZeros
	showFormulas := s.View.ShowFormulas
	errDisplayMode := strings.ToLower(strings.TrimSpace(ps.Errors))
	sl := layout.slices[sliceIdx]
	totalSheetPages := len(layout.slices)
	pageNum := sliceIdx + 1
	if ps.UseFirstPageNumber && (ps.FirstPageNumber > 0 || ps.hasFirstPageNumber) {
		pageNum = ps.FirstPageNumber + sliceIdx
	} else if layOpts.continuousPageNumbers {
		pageNum = pageIdx + 1
		if len(allLayouts) > 0 {
			wbTotal := 0
			for _, lay := range allLayouts {
				if lay != nil {
					wbTotal += len(lay.slices)
				}
			}
			if wbTotal > 0 {
				totalSheetPages = wbTotal
			}
		}
	}
	if docTitle == "" && layOpts.fileName != "" {
		docTitle = layOpts.fileName
	}
	pickHF := func(isHeader bool) (string, string) {
		hf := ps.HeaderFooter
		if sliceIdx == 0 && hf.DifferentFirst {
			if isHeader {
				return hf.FirstHeader, "FIRST"
			}
			return hf.FirstFooter, "FIRST"
		}
		if pageNum%2 == 0 && hf.DifferentOddEven {
			if isHeader {
				return hf.EvenHeader, "EVEN"
			}
			return hf.EvenFooter, "EVEN"
		}
		if isHeader {
			return hf.OddHeader, ""
		}
		return hf.OddFooter, ""
	}
	if len(s.HeaderFooterImages) > 0 {
		hRaw, hKind := pickHF(true)
		fRaw, fKind := pickHF(false)
		xlsxRenderHeaderFooter(scene, hRaw, true, hKind, s, ps, layout, pageNum, totalSheetPages, docTitle, fonts, theme, bw, true, layOpts.clock, layOpts.locale, layOpts.dateFormat, layOpts.timeFormat)
		xlsxRenderHeaderFooter(scene, fRaw, false, fKind, s, ps, layout, pageNum, totalSheetPages, docTitle, fonts, theme, bw, true, layOpts.clock, layOpts.locale, layOpts.dateFormat, layOpts.timeFormat)
	}
	defer func() {
		hRaw, hKind := pickHF(true)
		fRaw, fKind := pickHF(false)
		xlsxRenderHeaderFooter(scene, hRaw, true, hKind, s, ps, layout, pageNum, totalSheetPages, docTitle, fonts, theme, bw, false, layOpts.clock, layOpts.locale, layOpts.dateFormat, layOpts.timeFormat)
		xlsxRenderHeaderFooter(scene, fRaw, false, fKind, s, ps, layout, pageNum, totalSheetPages, docTitle, fonts, theme, bw, false, layOpts.clock, layOpts.locale, layOpts.dateFormat, layOpts.timeFormat)
	}()
	if sl.isChartPage {
		availRect := gfxgo.Rect{
			Min: gfxgo.Pt(layout.marginL, layout.marginT),
			Max: gfxgo.Pt(layout.pageW-layout.marginR, layout.pageH-layout.marginB),
		}
		chartLookupVis := xlsxMakeChartFormulaLookup(allSheets, definedNames, externalLinks, date1904, sheetIdx)
		chartLookup := func(ref string) ([]string, []float64, bool) {
			cats, vals, _, ok := chartLookupVis(ref, true)
			return cats, vals, ok
		}
		chartsModified := s.loadedChartCount > 0 && (len(s.Charts) < s.loadedChartCount || len(s.origCharts) != s.loadedChartCount || !xlsxSheetChartsEqual(s.Charts[:s.loadedChartCount], s.origCharts))
		skipDrawChart := pkg == nil || chartsModified
		for _, dr := range s.drawings {
			if dr.kind == xlsxDrawChart && skipDrawChart {
				continue
			}
			dst := availRect
			if dr.hasRelRect {
				if dr.anchorMode == 4 {
					dst = gfxgo.RectXYWH(availRect.Min.X+dr.relRect.Min.X*availRect.Width(), availRect.Min.Y+dr.relRect.Min.Y*availRect.Height(), max(dr.width, 1), max(dr.height, 1))
				} else {
					dst = gfxgo.Rect{
						Min: gfxgo.Pt(availRect.Min.X+dr.relRect.Min.X*availRect.Width(), availRect.Min.Y+dr.relRect.Min.Y*availRect.Height()),
						Max: gfxgo.Pt(availRect.Min.X+dr.relRect.Max.X*availRect.Width(), availRect.Min.Y+dr.relRect.Max.Y*availRect.Height()),
					}
				}
			}
			elems := xlsxRenderDrawingObject(dr, dst, gfxgo.Identity(), pkg, ts, fonts, 1.0, chartLookup, chartLookupVis)
			scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(elems, bw)...)
		}
		chartStart := 0
		if len(s.drawings) > 0 && !skipDrawChart {
			chartStart = min(s.loadedChartCount, len(s.Charts))
		}
		for _, sc := range s.Charts[chartStart:] {
			if sc.Chart == nil {
				continue
			}
			xmlBytes := buildChartSpaceXML(sc.Chart)
			_, _, _, isEx := chartPartMeta(sc.Chart)
			stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx)
			elems := renderChartXMLWithStylesToSceneElements(xmlBytes, stXML, csXML, theme, nil, fonts, availRect, chartLookup, chartLookupVis)
			scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(elems, bw)...)
		}
		return scene
	}
	if sl.isCommentPage {
		defLatin, defEA, defCS := xlsxResolveCellFont("", "minor", theme)
		curY := layout.marginT
		titleTxt := s.Name + " - Comments"
		for _, st := range xlsxBuildScriptTexts(fonts, layout.marginL, curY, 12, defLatin, defEA, defCS, true, false, gfxgo.Black, titleTxt) {
			scene.AddText(st)
		}
		curY += 22
		for ci := sl.commentStart; ci < sl.commentEnd && ci < len(layout.commentItems); ci++ {
			it := layout.commentItems[ci]
			if it.isGap {
				curY += it.height
				continue
			}
			if it.isHeader {
				for _, st := range xlsxBuildScriptTexts(fonts, layout.marginL+it.indentX, curY, 10, defLatin, defEA, defCS, true, false, gfxgo.Black, it.header) {
					scene.AddText(st)
				}
				curY += it.height
				continue
			}
			if it.richLine != nil {
				tx := layout.marginL + it.indentX
				rl := it.richLine
				for _, seg := range rl.segs {
					dy := rl.ascent - seg.ascent
					if seg.vertAlign == "superscript" {
						dy -= seg.fontSize * 0.45
					} else if seg.vertAlign == "subscript" {
						dy += seg.fontSize * 0.28
					}
					clr := seg.color
					if bw {
						clr = xlsxToGrayscaleColor(clr, false)
					}
					for _, stx := range xlsxBuildScriptTexts(fonts, tx, curY+dy, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, clr, seg.text) {
						stx.Underline = seg.underline
						stx.UnderlineStyle = seg.underlineStyle
						stx.Strikeout = seg.strikeout
						scene.AddText(stx)
					}
					tx += seg.width
				}
			} else if it.plainText != "" {
				for _, st := range xlsxBuildScriptTexts(fonts, layout.marginL+it.indentX, curY, 9.5, defLatin, defEA, defCS, false, false, gfxgo.Black, it.plainText) {
					scene.AddText(st)
				}
			}
			curY += it.height
		}
		return scene
	}
	nR := len(sl.rows)
	nC := len(sl.cols)
	if nR == 0 || nC == 0 || sl.areaIdx < 0 || sl.areaIdx >= len(layout.areas) {
		return scene
	}
	am := layout.areas[sl.areaIdx]
	scale := am.scale
	sheetRTL := s.View.RTL
	var pal *[64][3]uint8
	if styles != nil {
		pal = &styles.palette
	}
	totalGridW := 0.0
	for _, w := range sl.colWidths {
		totalGridW += w
	}
	totalGridH := 0.0
	for _, h := range sl.rowHeights {
		totalGridH += h
	}
	originX := layout.marginL
	originY := layout.marginT
	if ps.HorizontalCentered {
		availW := layout.pageW - layout.marginL - layout.marginR
		extra := availW - (totalGridW + am.headingRowW + am.outlineRowW)
		if extra > 0 {
			originX += extra * 0.5
		}
	}
	if ps.VerticalCentered {
		availH := layout.pageH - layout.marginT - layout.marginB
		extra := availH - (totalGridH + am.headingColH + am.outlineColH)
		if extra > 0 {
			originY += extra * 0.5
		}
	}
	outlineRowX0 := originX
	gridX0 := originX + am.outlineRowW + am.headingRowW
	headingRowX0 := originX + am.outlineRowW
	if sheetRTL {
		gridX0 = originX
		headingRowX0 = originX + totalGridW
		outlineRowX0 = originX + totalGridW + am.headingRowW
	}
	outlineColY0 := originY
	headingColY0 := originY + am.outlineColH
	gridY0 := headingColY0 + am.headingColH
	colX := make([]float64, nC+1)
	if !sheetRTL {
		colX[0] = gridX0
		for c := 0; c < nC; c++ {
			colX[c+1] = colX[c] + sl.colWidths[c]
		}
	} else {
		colX[0] = gridX0 + totalGridW
		for c := 0; c < nC; c++ {
			colX[c+1] = colX[c] - sl.colWidths[c]
		}
	}
	colBoundsX := func(lc0, lc1 int) (float64, float64) {
		if !sheetRTL {
			return colX[lc0], colX[lc1+1]
		}
		return colX[lc1+1], colX[lc0]
	}
	gridMinX, gridMaxX := gridX0, gridX0+totalGridW
	rowY := make([]float64, nR+1)
	rowY[0] = gridY0
	for r := 0; r < nR; r++ {
		rowY[r+1] = rowY[r] + sl.rowHeights[r]
	}
	defColW := s.DefaultColWidth
	if defColW <= 0 {
		defColW = xlsxDefaultColWidthPt
	}
	defRowH := s.DefaultRowHeight
	if defRowH <= 0 {
		defRowH = xlsxDefaultRowHeightPt
	}
	colWLookup := func(c int) float64 {
		if c >= am.minCol && c <= am.maxCol {
			return am.colWidths[c-am.minCol]
		}
		if w, ok := am.repColW[c]; ok {
			return w
		}
		return xlsxEffectiveColWidthPt(s, c, defColW)
	}
	rowHLookup := func(r int) float64 {
		if r >= am.minRow && r <= am.maxRow {
			return am.rowHeights[r-am.minRow]
		}
		if h, ok := am.repRowH[r]; ok {
			return h
		}
		return xlsxEffectiveRowHeightPt(s, r, defRowH)
	}
	if len(s.BackgroundImage) > 0 && !bw && !draft {
		bgRect := gfxgo.Rect{Min: gfxgo.Pt(gridMinX, rowY[0]), Max: gfxgo.Pt(gridMaxX, rowY[nR])}
		var bgPB gfxgo.PathBuilder
		bgPB.AddRect(bgRect)
		scene.AddPath(&ScenePath{
			Path: bgPB.Build(),
			Fill: ScenePaint{
				Kind:        ScenePaintImage,
				ImageData:   s.BackgroundImage,
				ImageFormat: s.BackgroundFormat,
				Bounds:      bgRect,
				Tile:        true,
			},
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		})
	}
	covered := make([]bool, nR*nC)
	localMerges := make(map[xlsxMergeKey]*xlsxLocalMerge)
	cellOwner := make([]*xlsxLocalMerge, nR*nC)
	rowBands := [][2]int{{0, sl.repRowCount}, {sl.repRowCount, nR}}
	colBands := [][2]int{{0, sl.repColCount}, {sl.repColCount, nC}}
	for _, m := range s.Merges {
		for _, rb := range rowBands {
			if rb[1] <= rb[0] {
				continue
			}
			sLR, eLR := rb[1], rb[0]-1
			for lr := rb[0]; lr < rb[1]; lr++ {
				if r := sl.rows[lr]; r >= m.StartRow && r <= m.EndRow {
					if lr < sLR {
						sLR = lr
					}
					if lr > eLR {
						eLR = lr
					}
				}
			}
			if eLR < sLR {
				continue
			}
			for _, cb := range colBands {
				if cb[1] <= cb[0] {
					continue
				}
				sLC, eLC := cb[1], cb[0]-1
				for lc := cb[0]; lc < cb[1]; lc++ {
					if c := sl.cols[lc]; c >= m.StartCol && c <= m.EndCol {
						if lc < sLC {
							sLC = lc
						}
						if lc > eLC {
							eLC = lc
						}
					}
				}
				if eLC < sLC {
					continue
				}
				lm := &xlsxLocalMerge{
					masterRow:    m.StartRow,
					masterCol:    m.StartCol,
					origStartRow: m.StartRow,
					origEndRow:   m.EndRow,
					origStartCol: m.StartCol,
					origEndCol:   m.EndCol,
					endLR:        eLR,
					endLC:        eLC,
					hasMaster:    sl.rows[sLR] == m.StartRow && sl.cols[sLC] == m.StartCol,
				}
				localMerges[xlsxMergeKey{row: sLR, col: sLC}] = lm
				for lr := sLR; lr <= eLR; lr++ {
					for lc := sLC; lc <= eLC; lc++ {
						cellOwner[lr*nC+lc] = lm
						if lr != sLR || lc != sLC {
							covered[lr*nC+lc] = true
						}
					}
				}
			}
		}
	}
	fullMergeRect := func(lr, lc int, lm *xlsxLocalMerge, cellRect gfxgo.Rect) gfxgo.Rect {
		if lm == nil {
			return cellRect
		}
		if sl.rows[lr] == lm.origStartRow && sl.rows[lm.endLR] == lm.origEndRow && sl.cols[lc] == lm.origStartCol && sl.cols[lm.endLC] == lm.origEndCol {
			return cellRect
		}
		topExtra, botExtra := 0.0, 0.0
		for rr := lm.origStartRow; rr < sl.rows[lr]; rr++ {
			topExtra += rowHLookup(rr) * scale
		}
		for rr := sl.rows[lm.endLR] + 1; rr <= lm.origEndRow; rr++ {
			botExtra += rowHLookup(rr) * scale
		}
		startExtra, endExtra := 0.0, 0.0
		for cc := lm.origStartCol; cc < sl.cols[lc]; cc++ {
			startExtra += colWLookup(cc) * scale
		}
		for cc := sl.cols[lm.endLC] + 1; cc <= lm.origEndCol; cc++ {
			endExtra += colWLookup(cc) * scale
		}
		out := cellRect
		out.Min.Y -= topExtra
		out.Max.Y += botExtra
		if !sheetRTL {
			out.Min.X -= startExtra
			out.Max.X += endExtra
		} else {
			out.Min.X -= endExtra
			out.Max.X += startExtra
		}
		return out
	}
	cfEffects := layout.cfEffects
	if cfEffects == nil && len(s.ConditionalFormats) > 0 {
		cfEffects = xlsxEvaluateConditionalFormats(s, sheetIdx, allSheets, definedNames, externalLinks, date1904, layOpts.clock)
	}
	tblCache := make(map[xlsxMergeKey]*xlsxTableOverlay)
	tableOverlayAt := func(r, c int) *xlsxTableOverlay {
		if len(s.Tables) == 0 && len(s.PivotTables) == 0 {
			return nil
		}
		k := xlsxMergeKey{row: r, col: c}
		if ov, ok := tblCache[k]; ok {
			return ov
		}
		ov := xlsxResolveTableOverlay(s, r, c, theme, styles)
		if ov == nil && len(s.PivotTables) > 0 {
			ov = xlsxResolvePivotOverlay(s, r, c, theme, styles)
		}
		tblCache[k] = ov
		return ov
	}
	type slantedCellInfo struct {
		lr    int
		lc    int
		endLR int
		endLC int
		rot   int
		quad  [4]gfxgo.Point
	}
	cellFilled := make([]bool, nR*nC)
	cellSlantRot := make([]int, nR*nC)
	var slantedCells []slantedCellInfo
	maxSlantDX := math.Max(totalGridW, layout.pageW*0.5)
	slantPageRect := gfxgo.Rect{
		Min: gfxgo.Pt(layout.marginL, layout.marginT),
		Max: gfxgo.Pt(layout.pageW-layout.marginR, layout.pageH-layout.marginB),
	}
	slantMaxDXForRect := func(r gfxgo.Rect, rot int) float64 {
		upward := rot >= 1 && rot <= 89
		shiftRight := (upward && !sheetRTL) || (!upward && sheetRTL)
		if shiftRight {
			room := slantPageRect.Max.X - r.Max.X
			if room <= 0 {
				return 0
			}
			return math.Min(maxSlantDX, room)
		}
		room := r.Min.X - slantPageRect.Min.X
		if room <= 0 {
			return 0
		}
		return math.Min(maxSlantDX, room)
	}
	adjustSplitRect := func(lr, lc int, r gfxgo.Rect) gfxgo.Rect {
		out := r
		if sl.colFullW > 0 && lc == sl.repColCount {
			if !sheetRTL {
				out.Min.X -= sl.colSubOff
				out.Max.X = out.Min.X + sl.colFullW
			} else {
				out.Max.X += sl.colSubOff
				out.Min.X = out.Max.X - sl.colFullW
			}
		}
		if sl.rowFullH > 0 && lr == sl.repRowCount {
			out.Min.Y -= sl.rowSubOff
			out.Max.Y = out.Min.Y + sl.rowFullH
		}
		return out
	}
	for lr := 0; lr < nR; lr++ {
		for lc := 0; lc < nC; lc++ {
			if covered[lr*nC+lc] {
				continue
			}
			r, c := sl.rows[lr], sl.cols[lc]
			endLR, endLC := lr, lc
			lm := localMerges[xlsxMergeKey{row: lr, col: lc}]
			if lm != nil {
				r, c = lm.masterRow, lm.masterCol
				endLR, endLC = lm.endLR, lm.endLC
			}
			rx0, rx1 := colBoundsX(lc, endLC)
			rect := gfxgo.Rect{Min: gfxgo.Pt(rx0, rowY[lr]), Max: gfxgo.Pt(rx1, rowY[endLR+1])}
			fullRect := adjustSplitRect(lr, lc, fullMergeRect(lr, lc, lm, rect))
			st := s.effectiveCellStyle(r, c)
			ov := tableOverlayAt(r, c)
			cf := cfEffects[xlsxMergeKey{row: r, col: c}]
			rot := 0
			if st != nil {
				rot = st.TextRotation
			}
			quad, _, isSlanted := xlsxSlantedQuadRTL(rect, rot, slantMaxDXForRect(rect, rot), sheetRTL)
			if isSlanted {
				slantedCells = append(slantedCells, slantedCellInfo{lr: lr, lc: lc, endLR: endLR, endLC: endLC, rot: rot, quad: quad})
				for fr := lr; fr <= endLR; fr++ {
					for fc := lc; fc <= endLC; fc++ {
						cellSlantRot[fr*nC+fc] = rot
					}
				}
			}
			var fillPaint ScenePaint
			hasFill := false
			if cf != nil && cf.colorScaleBg != nil {
				cc := *cf.colorScaleBg
				if bw {
					cc = xlsxToGrayscaleColor(cc, true)
				}
				fillPaint = SolidScenePaint(cc)
				hasFill = true
			} else if cf != nil && cf.style != nil && (cf.style.GradientFill != nil || cf.style.FillPattern != "" || cf.style.FillColor != nil) {
				fillPaint, hasFill = xlsxMakeCellFillPaint(fullRect, cf.style.GradientFill, cf.style.FillPattern, cf.style.FillColor, cf.style.FillBgColor, bw)
			} else if st != nil && xlsxHasAnyFill(st) {
				fillPaint, hasFill = xlsxMakeCellFillPaint(fullRect, st.GradientFill, st.FillPattern, st.FillColor, st.FillBgColor, bw)
			} else if ov != nil && ov.hasFill {
				if ov.gradientFill != nil || ov.fillPattern != "" || ov.fillBgColor != nil {
					fg := ov.fillColor
					fillPaint, hasFill = xlsxMakeCellFillPaint(fullRect, ov.gradientFill, ov.fillPattern, &fg, ov.fillBgColor, bw)
				} else {
					cc := ov.fillColor
					if bw {
						cc = xlsxToGrayscaleColor(cc, true)
					}
					fillPaint = SolidScenePaint(cc)
					hasFill = true
				}
			}
			if hasFill && !draft {
				if isSlanted {
					var scClip gfxgo.PathBuilder
					scClip.AddRect(slantPageRect)
					scene.PushClip(&SceneClip{Path: scClip.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				}
				var pb gfxgo.PathBuilder
				if isSlanted {
					pb.MoveTo(quad[0])
					pb.LineTo(quad[1])
					pb.LineTo(quad[2])
					pb.LineTo(quad[3])
					pb.Close()
				} else {
					pb.AddRect(rect)
				}
				scene.AddPath(&ScenePath{
					Path:     pb.Build(),
					Fill:     fillPaint,
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
				if isSlanted {
					scene.PopClip()
				}
				for fr := lr; fr <= endLR; fr++ {
					for fc := lc; fc <= endLC; fc++ {
						cellFilled[fr*nC+fc] = true
					}
				}
			}
			if cf != nil && cf.dataBar != nil && !draft {
				barRect := fullRect
				if cf.iconSet != nil {
					_, icOff := xlsxCFIconOffset(fullRect, true, scale)
					if sheetRTL {
						barRect.Max.X -= icOff
					} else {
						barRect.Min.X += icOff
					}
				}
				dbUse := *cf.dataBar
				if !bw && !dbUse.gradient && !cf.hideValue {
					fcLum := 0.299*float64(dbUse.fillColor.R) + 0.587*float64(dbUse.fillColor.G) + 0.114*float64(dbUse.fillColor.B)
					if fcLum < 0.35 {
						dbUse.fillColor = lerpColor(dbUse.fillColor, gfxgo.White, 0.32)
					}
				}
				needBarClip := fullRect != rect
				if needBarClip {
					var bcpb gfxgo.PathBuilder
					bcpb.AddRect(rect)
					scene.PushClip(&SceneClip{Path: bcpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				}
				xlsxDrawCFDataBar(scene, barRect, &dbUse, scale, bw)
				if needBarClip {
					scene.PopClip()
				}
			}
		}
	}
	defLatin, defEA, defCS := xlsxResolveCellFont(s.normalFontFamily, "minor", theme)
	mergeCoverMap := make(map[xlsxMergeKey]CellRange, len(s.Merges)*2)
	for _, m := range s.Merges {
		span := (m.EndRow - m.StartRow + 1) * (m.EndCol - m.StartCol + 1)
		if span <= 4096 {
			for mr := m.StartRow; mr <= m.EndRow; mr++ {
				for mc := m.StartCol; mc <= m.EndCol; mc++ {
					mergeCoverMap[xlsxMergeKey{row: mr, col: mc}] = m
				}
			}
		}
	}
	gridSkipV := make([]bool, nR*(nC+1))
	overflowSkipV := make([]bool, nR*(nC+1))
	markSkipBetween := func(lr int, minX, maxX float64, skipBorder bool) {
		for gCol := 1; gCol < nC; gCol++ {
			gx := colX[gCol]
			if gx > minX+0.5 && gx < maxX-0.5 {
				gridSkipV[lr*(nC+1)+gCol] = true
				if skipBorder {
					overflowSkipV[lr*(nC+1)+gCol] = true
				}
			}
		}
	}
	isBlankGridCell := func(lr, nc int) bool {
		if covered[lr*nC+nc] || cellOwner[lr*nC+nc] != nil {
			return false
		}
		ncell := s.Cell(sl.rows[lr], sl.cols[nc])
		return ncell.Type == CellEmpty && ncell.Text == "" && len(ncell.RichText) == 0 && ncell.Formula == "" && ncell.Image == nil && !ncell.IsCheckbox
	}
	for lr := 0; lr < nR; lr++ {
		r := sl.rows[lr]
		for lc := 0; lc < nC; lc++ {
			if covered[lr*nC+lc] {
				continue
			}
			c := sl.cols[lc]
			endLC := lc
			if lm, ok := localMerges[xlsxMergeKey{row: lr, col: lc}]; ok {
				r = lm.masterRow
				c = lm.masterCol
				endLC = lm.endLC
			}
			cell := s.Cell(r, c)
			showingFormula := showFormulas && cell.Formula != ""
			if cell.Text == "" && len(cell.RichText) == 0 && !showingFormula {
				continue
			}
			if cell.Image != nil || cell.IsCheckbox {
				continue
			}
			st := s.effectiveCellStyle(r, c)
			ov := tableOverlayAt(r, c)
			cf := cfEffects[xlsxMergeKey{row: r, col: c}]
			if cf != nil && cf.hideValue {
				continue
			}
			rot := 0
			wrap, shrink := false, false
			hAlign := ""
			indent := 0
			readOrder := 0
			lat, ea, cs := defLatin, defEA, defCS
			fs := xlsxDefaultFontSizePt * scale
			if s.normalFontSize > 0 {
				fs = s.normalFontSize * scale
			}
			bold, italic := false, false
			var cellOT *OpenTypeFeatures
			cellLang := ""
			if ov != nil {
				if ov.fontFamily != "" {
					lat, ea, cs = xlsxResolveCellFont(ov.fontFamily, "", theme)
				}
				if ov.fontSize > 0 {
					fs = ov.fontSize * scale
				}
				if ov.bold || ov.hasBold {
					bold = ov.bold
				}
				if ov.hasItalic {
					italic = ov.italic
				}
			}
			if st != nil {
				if st.FontFamily != "" {
					lat, ea, cs = xlsxResolveCellFont(st.FontFamily, st.FontScheme, theme)
				}
				if st.FontSize > 0 {
					fs = st.FontSize * scale
				}
				if st.hasExplicitFnt {
					bold = st.Bold
					italic = st.Italic
				} else {
					if st.Bold {
						bold = true
					}
					if st.Italic {
						italic = true
					}
				}
				wrap = st.WrapText
				shrink = st.ShrinkToFit
				rot = st.TextRotation
				indent = st.Indent
				readOrder = st.ReadingOrder
				hAlign = strings.ToLower(st.HAlign)
				cellOT = st.OpenType
				cellLang = st.Lang
			}
			if cf != nil && cf.style != nil {
				if cf.style.FontFamily != "" {
					lat, ea, cs = xlsxResolveCellFont(cf.style.FontFamily, "", theme)
				}
				if cf.style.FontSize > 0 {
					fs = cf.style.FontSize * scale
				}
				if cf.style.Bold != nil {
					bold = *cf.style.Bold
				}
				if cf.style.Italic != nil {
					italic = *cf.style.Italic
				}
			}
			if (hAlign == "centercontinuous" || hAlign == "fill") && localMerges[xlsxMergeKey{row: lr, col: lc}] == nil {
				visEndLC := lc
				for nc := lc + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1; nc++ {
					if !isBlankGridCell(lr, nc) {
						break
					}
					nst := s.effectiveCellStyle(r, sl.cols[nc])
					if nst == nil || !strings.EqualFold(nst.HAlign, hAlign) {
						break
					}
					visEndLC = nc
				}
				if visEndLC > lc {
					x0, x1 := colBoundsX(lc, visEndLC)
					markSkipBetween(lr, x0, x1, hAlign == "fill")
				}
				continue
			}
			if rot != 0 || wrap || shrink || hAlign == "justify" || hAlign == "distributed" {
				continue
			}
			useRich := len(cell.RichText) > 0 && !showingFormula
			if !useRich && !showingFormula && (cell.Type == CellNumber || cell.Type == CellDate || cell.Type == CellBool || cell.Type == CellError) {
				continue
			}
			disp := cell.Text
			if showingFormula {
				disp = "=" + cell.Formula
			}
			cellRTL := sheetRTL
			if readOrder == 2 {
				cellRTL = true
			} else if readOrder == 1 {
				cellRTL = false
			} else if isRTL, hasStrong := xlsxDetectFirstStrongRTL(disp); hasStrong {
				cellRTL = isRTL
			}
			if hAlign == "" || hAlign == "general" {
				if cellRTL {
					hAlign = "right"
				} else {
					hAlign = "left"
				}
			}
			cx0, cx1 := colBoundsX(lc, endLC)
			padX := xlsxCellPadXPt * scale
			indentPt := 0.0
			if indent > 0 && hAlign != "center" {
				indentUnit := math.Max(fs*0.85, fonts.measureText(lat, bold, italic, fs, "   "))
				indentPt = float64(indent) * indentUnit
			}
			innerW := math.Max((cx1-cx0)-2*padX-indentPt, 1)
			textW := 0.0
			if useRich {
				tmpRuns := make([]CellRichRun, len(cell.RichText))
				for ri, rr := range cell.RichText {
					cp := rr
					cp.Text = strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(cp.Text, "\r\n", " "), "\r", " "), "\n", " ")
					if cp.FontSize > 0 {
						cp.FontSize *= scale
					}
					tmpRuns[ri] = cp
				}
				for _, tl := range xlsxLayoutRichRuns(fonts, theme, tmpRuns, st, lat, ea, cs, fs, gfxgo.Black, 0, false) {
					if tl.width > textW {
						textW = tl.width
					}
				}
			} else {
				flatDisp := strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(disp, "\r\n", " "), "\r", " "), "\n", " ")
				textW = xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fs, flatDisp, cellRTL, cellOT, cellLang)
			}
			if textW <= innerW+0.5 {
				continue
			}
			effMinX, effMaxX := cx0, cx1
			expRight := func(targetMaxX float64) {
				if !sheetRTL {
					for nc := endLC + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1 && isBlankGridCell(lr, nc); nc++ {
						_, nx1 := colBoundsX(nc, nc)
						effMaxX = nx1
						if effMaxX >= targetMaxX {
							break
						}
					}
				} else {
					for nc := lc - 1; nc >= 0 && sl.cols[nc] == sl.cols[nc+1]-1 && isBlankGridCell(lr, nc); nc-- {
						_, nx1 := colBoundsX(nc, nc)
						effMaxX = nx1
						if effMaxX >= targetMaxX {
							break
						}
					}
				}
			}
			expLeft := func(targetMinX float64) {
				if !sheetRTL {
					for nc := lc - 1; nc >= 0 && sl.cols[nc] == sl.cols[nc+1]-1 && isBlankGridCell(lr, nc); nc-- {
						nx0, _ := colBoundsX(nc, nc)
						effMinX = nx0
						if effMinX <= targetMinX {
							break
						}
					}
				} else {
					for nc := endLC + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1 && isBlankGridCell(lr, nc); nc++ {
						nx0, _ := colBoundsX(nc, nc)
						effMinX = nx0
						if effMinX <= targetMinX {
							break
						}
					}
				}
			}
			switch hAlign {
			case "left":
				expRight(cx0 + padX + indentPt + textW + padX)
			case "right":
				expLeft(cx1 - padX - indentPt - textW - padX)
			case "center":
				needEach := (textW - innerW) * 0.5
				if needEach > 0 {
					expRight(cx1 + needEach)
					expLeft(cx0 - needEach)
				}
			}
			if effMinX < cx0-0.5 || effMaxX > cx1+0.5 {
				markSkipBetween(lr, effMinX, effMaxX, true)
			}
		}
	}
	if sl.bodyStartC > am.minCol && sl.repColCount < nC {
		for lr := 0; lr < nR; lr++ {
			r := sl.rows[lr]
			endBlankLC := sl.repColCount - 1
			for nc := sl.repColCount; nc < nC && isBlankGridCell(lr, nc); nc++ {
				endBlankLC = nc
			}
			if endBlankLC < sl.repColCount {
				continue
			}
			distToPage := 0.0
			for sc := sl.bodyStartC - 1; sc >= am.minCol; sc-- {
				cw := colWLookup(sc) * scale
				distToPage += cw
				if m, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM && (m.StartRow != r || m.StartCol != sc) {
					if m.StartRow != r {
						break
					}
					continue
				}
				scell := s.Cell(r, sc)
				if scell.Image != nil || scell.IsCheckbox {
					break
				}
				scShowFormula := showFormulas && scell.Formula != ""
				if scell.Text == "" && len(scell.RichText) == 0 && !scShowFormula {
					if scell.Formula != "" {
						break
					}
					continue
				}
				sst := s.effectiveCellStyle(r, sc)
				if (sst != nil && (sst.WrapText || sst.ShrinkToFit || sst.TextRotation != 0)) || (!scShowFormula && (scell.Type == CellNumber || scell.Type == CellDate || scell.Type == CellBool || scell.Type == CellError)) {
					break
				}
				disp := scell.Text
				if scShowFormula {
					disp = "=" + scell.Formula
				}
				scRTL := sheetRTL
				if sst != nil && sst.ReadingOrder == 2 {
					scRTL = true
				} else if sst != nil && sst.ReadingOrder == 1 {
					scRTL = false
				} else if isRTL, hasStrong := xlsxDetectFirstStrongRTL(disp); hasStrong {
					scRTL = isRTL
				}
				shAlign := "left"
				if sst != nil && sst.HAlign != "" && !strings.EqualFold(sst.HAlign, "general") {
					shAlign = strings.ToLower(sst.HAlign)
				} else if scRTL {
					shAlign = "right"
				}
				wantAlign := "left"
				if sheetRTL {
					wantAlign = "right"
				}
				if shAlign != wantAlign && shAlign != "center" {
					break
				}
				sLat, sEA, sCS := defLatin, defEA, defCS
				sFS := xlsxDefaultFontSizePt * scale
				if s.normalFontSize > 0 {
					sFS = s.normalFontSize * scale
				}
				sBold, sItalic := false, false
				if sst != nil {
					if sst.FontFamily != "" {
						sLat, sEA, sCS = xlsxResolveCellFont(sst.FontFamily, sst.FontScheme, theme)
					}
					if sst.FontSize > 0 {
						sFS = sst.FontSize * scale
					}
					sBold, sItalic = sst.Bold, sst.Italic
				}
				flatDisp := strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(disp, "\r\n", " "), "\r", " "), "\n", " ")
				tw := xlsxMeasureBiDiScriptText(fonts, sLat, sEA, sCS, sBold, sItalic, sFS, flatDisp, scRTL)
				srcW := cw
				if m, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM && m.StartRow == r && m.StartCol == sc {
					srcW = 0
					for mc := m.StartCol; mc <= m.EndCol && mc <= am.maxCol; mc++ {
						if mc >= am.minCol {
							srcW += colWLookup(mc) * scale
						}
					}
				}
				padX := xlsxCellPadXPt * scale
				overLen := 0.0
				if shAlign == "center" {
					overLen = (tw-(srcW-2*padX))*0.5 - (distToPage - srcW)
				} else {
					overLen = (padX + tw + padX) - distToPage
				}
				if overLen > 0.5 {
					vc0, vc1 := colBoundsX(sl.repColCount, endBlankLC)
					if !sheetRTL {
						markSkipBetween(lr, vc0-1, math.Min(vc1, vc0+overLen), true)
					} else {
						markSkipBetween(lr, math.Max(vc0, vc1-overLen), vc1+1, true)
					}
				}
				break
			}
		}
	}
	if ps.PrintGridLines {
		var gridPB gfxgo.PathBuilder
		for lr := 0; lr <= nR; lr++ {
			y := rowY[lr]
			for lc := 0; lc < nC; lc++ {
				if lr > 0 && lr < nR {
					up := cellOwner[(lr-1)*nC+lc]
					dn := cellOwner[lr*nC+lc]
					if up != nil && up == dn {
						continue
					}
				}
				if (lr > 0 && cellFilled[(lr-1)*nC+lc]) || (lr < nR && cellFilled[lr*nC+lc]) {
					continue
				}
				upSlantDn := lr > 0 && cellSlantRot[(lr-1)*nC+lc] >= 91 && cellSlantRot[(lr-1)*nC+lc] <= 179
				dnSlantUp := lr < nR && cellSlantRot[lr*nC+lc] >= 1 && cellSlantRot[lr*nC+lc] <= 89
				upNormal := lr > 0 && cellSlantRot[(lr-1)*nC+lc] == 0
				dnNormal := lr < nR && cellSlantRot[lr*nC+lc] == 0
				if (upSlantDn || dnSlantUp) && !upNormal && !dnNormal {
					continue
				}
				gx0, gx1 := colBoundsX(lc, lc)
				gridPB.MoveTo(gfxgo.Pt(gx0, y))
				gridPB.LineTo(gfxgo.Pt(gx1, y))
			}
		}
		for lc := 0; lc <= nC; lc++ {
			x := colX[lc]
			for lr := 0; lr < nR; lr++ {
				if lc > 0 && lc < nC {
					lf := cellOwner[lr*nC+lc-1]
					rt := cellOwner[lr*nC+lc]
					if lf != nil && lf == rt {
						continue
					}
				}
				if (lc > 0 && cellFilled[lr*nC+lc-1]) || (lc < nC && cellFilled[lr*nC+lc]) {
					continue
				}
				if gridSkipV[lr*(nC+1)+lc] {
					continue
				}
				leftSlant := lc > 0 && cellSlantRot[lr*nC+lc-1] != 0
				rightSlant := lc < nC && cellSlantRot[lr*nC+lc] != 0
				if leftSlant || rightSlant {
					continue
				}
				gridPB.MoveTo(gfxgo.Pt(x, rowY[lr]))
				gridPB.LineTo(gfxgo.Pt(x, rowY[lr+1]))
			}
		}
		for _, scInfo := range slantedCells {
			q := scInfo.quad
			gridPB.MoveTo(q[0])
			gridPB.LineTo(q[3])
			gridPB.MoveTo(q[1])
			gridPB.LineTo(q[2])
		}
		gridPath := gridPB.Build()
		if !gridPath.Empty() {
			gw := math.Max(0.4*scale, 0.25)
			gClr := xlsxGridLineColor
			if bw {
				gClr = rgb8Color(0x80, 0x80, 0x80)
			}
			scene.AddPath(&ScenePath{
				Path: gridPath,
				Stroke: &SceneStroke{
					Paint:      SolidScenePaint(gClr),
					Width:      gw,
					Cap:        gfxgo.CapButt,
					Join:       gfxgo.JoinMiter,
					MiterLimit: 4,
				},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			})
		}
	}
	cellBorderAt := func(lr, lc, side int) *CellBorder {
		r, c := sl.rows[lr], sl.cols[lc]
		if sl.colFullW > 0 && lc == sl.repColCount {
			if side == 3 && sl.colSubOff > 0.5 {
				return nil
			}
			if side == 1 && sl.colSubOff+sl.colWidths[lc] < sl.colFullW-0.5 {
				return nil
			}
		}
		if sl.rowFullH > 0 && lr == sl.repRowCount {
			if side == 0 && sl.rowSubOff > 0.5 {
				return nil
			}
			if side == 2 && sl.rowSubOff+sl.rowHeights[lr] < sl.rowFullH-0.5 {
				return nil
			}
		}
		owner := cellOwner[lr*nC+lc]
		if owner != nil {
			switch side {
			case 0:
				if r != owner.origStartRow {
					return nil
				}
			case 1:
				if c != owner.origEndCol {
					return nil
				}
			case 2:
				if r != owner.origEndRow {
					return nil
				}
			case 3:
				if c != owner.origStartCol {
					return nil
				}
			}
		}
		if cf := cfEffects[xlsxMergeKey{row: r, col: c}]; cf != nil && cf.style != nil && cf.style.Borders[side] != nil {
			return cf.style.Borders[side]
		}
		if st := s.effectiveCellStyle(r, c); st != nil && st.Borders[side] != nil {
			return st.Borders[side]
		}
		if ov := tableOverlayAt(r, c); ov != nil && ov.borders[side] != nil {
			return ov.borders[side]
		}
		if owner != nil && (r != owner.masterRow || c != owner.masterCol) {
			if mcf := cfEffects[xlsxMergeKey{row: owner.masterRow, col: owner.masterCol}]; mcf != nil && mcf.style != nil && mcf.style.Borders[side] != nil {
				return mcf.style.Borders[side]
			}
			if side == 0 || side == 3 {
				if mst := s.effectiveCellStyle(owner.masterRow, owner.masterCol); mst != nil && mst.Borders[side] != nil {
					return mst.Borders[side]
				}
			}
		}
		return nil
	}
	hBorders := make([]*CellBorder, (nR+1)*nC)
	for lr := 0; lr <= nR; lr++ {
		for lc := 0; lc < nC; lc++ {
			if lr > 0 && lr < nR {
				up := cellOwner[(lr-1)*nC+lc]
				dn := cellOwner[lr*nC+lc]
				if up != nil && up == dn {
					continue
				}
			}
			upSlantDn := lr > 0 && cellSlantRot[(lr-1)*nC+lc] >= 91 && cellSlantRot[(lr-1)*nC+lc] <= 179
			dnSlantUp := lr < nR && cellSlantRot[lr*nC+lc] >= 1 && cellSlantRot[lr*nC+lc] <= 89
			var topCand, botCand *CellBorder
			if lr > 0 && !upSlantDn {
				topCand = cellBorderAt(lr-1, lc, 2)
			}
			if lr < nR && !dnSlantUp {
				botCand = cellBorderAt(lr, lc, 0)
			}
			hBorders[lr*nC+lc] = xlsxPickBorder(topCand, botCand)
		}
	}
	vBorders := make([]*CellBorder, nR*(nC+1))
	for lc := 0; lc <= nC; lc++ {
		for lr := 0; lr < nR; lr++ {
			if lc > 0 && lc < nC {
				lf := cellOwner[lr*nC+lc-1]
				rt := cellOwner[lr*nC+lc]
				if lf != nil && lf == rt {
					continue
				}
				if overflowSkipV[lr*(nC+1)+lc] {
					continue
				}
			}
			leftSlant := lc > 0 && cellSlantRot[lr*nC+lc-1] != 0
			rightSlant := lc < nC && cellSlantRot[lr*nC+lc] != 0
			if leftSlant || rightSlant {
				continue
			}
			var prevCand, nextCand *CellBorder
			if lc > 0 {
				prevCand = cellBorderAt(lr, lc-1, 1)
			}
			if lc < nC {
				nextCand = cellBorderAt(lr, lc, 3)
			}
			vBorders[lr*(nC+1)+lc] = xlsxPickBorder(prevCand, nextCand)
		}
	}
	isDoubleAt := func(b *CellBorder) bool {
		return b != nil && strings.EqualFold(b.Style, "double")
	}
	borderColorKey := func(b *CellBorder) gfxgo.Color {
		col := gfxgo.Black
		if b != nil && b.Color != nil {
			col = *b.Color
		}
		if bw {
			col = xlsxToGrayscaleColor(col, false)
		}
		return col
	}
	sameBorderVisual := func(a, b *CellBorder) bool {
		if a == nil || b == nil {
			return false
		}
		return strings.EqualFold(a.Style, b.Style) && borderColorKey(a) == borderColorKey(b)
	}
	doubleOff := math.Max(0.75*scale, 0.5)
	drawBorderLine := func(x0, y0, x1, y1 float64, b *CellBorder, horiz bool, extMinusS, extMinusE, extPlusS, extPlusE float64) {
		col := borderColorKey(b)
		w, dash, isDouble := xlsxBorderStrokeSpec(b.Style, scale)
		if isDouble {
			var pb gfxgo.PathBuilder
			dx := x1 - x0
			dy := y1 - y0
			isAxisAligned := math.Abs(dx) < 1e-6 || math.Abs(dy) < 1e-6
			if isAxisAligned && horiz {
				pb.MoveTo(gfxgo.Pt(x0-extMinusS, y0-doubleOff))
				pb.LineTo(gfxgo.Pt(x1+extMinusE, y1-doubleOff))
				pb.MoveTo(gfxgo.Pt(x0-extPlusS, y0+doubleOff))
				pb.LineTo(gfxgo.Pt(x1+extPlusE, y1+doubleOff))
			} else if isAxisAligned {
				pb.MoveTo(gfxgo.Pt(x0-doubleOff, y0-extMinusS))
				pb.LineTo(gfxgo.Pt(x1-doubleOff, y1+extMinusE))
				pb.MoveTo(gfxgo.Pt(x0+doubleOff, y0-extPlusS))
				pb.LineTo(gfxgo.Pt(x1+doubleOff, y1+extPlusE))
			} else {
				segLen := math.Hypot(dx, dy)
				if segLen > 1e-6 {
					nx := -dy / segLen * doubleOff
					ny := dx / segLen * doubleOff
					pb.MoveTo(gfxgo.Pt(x0-nx, y0-ny))
					pb.LineTo(gfxgo.Pt(x1-nx, y1-ny))
					pb.MoveTo(gfxgo.Pt(x0+nx, y0+ny))
					pb.LineTo(gfxgo.Pt(x1+nx, y1+ny))
				}
			}
			scene.AddPath(&ScenePath{
				Path: pb.Build(),
				Stroke: &SceneStroke{
					Paint:      SolidScenePaint(col),
					Width:      w,
					Cap:        gfxgo.CapButt,
					Join:       gfxgo.JoinMiter,
					MiterLimit: 4,
				},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			})
			return
		}
		if strings.EqualFold(b.Style, "slantDashDot") {
			dx, dy := x1-x0, y1-y0
			segLen := math.Hypot(dx, dy)
			if segLen > 0.5 {
				ux, uy := dx/segLen, dy/segLen
				nx, ny := -uy*w*0.5, ux*w*0.5
				slant := w * 0.5
				dashL := math.Max(4.5*scale, 2.5)
				dotL := math.Max(1.6*scale, 1.0)
				gapL := math.Max(1.8*scale, 1.0)
				var spb gfxgo.PathBuilder
				pos := 0.0
				isDash := true
				for pos < segLen-0.2 {
					curL := dashL
					if !isDash {
						curL = dotL
					}
					endP := math.Min(pos+curL, segLen)
					px0, py0 := x0+ux*pos, y0+uy*pos
					px1, py1 := x0+ux*endP, y0+uy*endP
					spb.MoveTo(gfxgo.Pt(px0+nx+ux*slant, py0+ny+uy*slant))
					spb.LineTo(gfxgo.Pt(px1+nx+ux*slant, py1+ny+uy*slant))
					spb.LineTo(gfxgo.Pt(px1-nx-ux*slant, py1-ny-uy*slant))
					spb.LineTo(gfxgo.Pt(px0-nx-ux*slant, py0-ny-uy*slant))
					spb.Close()
					pos = endP + gapL
					isDash = !isDash
				}
				scene.AddPath(&ScenePath{Path: spb.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				return
			}
		}
		sx0, sy0, sx1, sy1 := x0, y0, x1, y1
		capStyle := gfxgo.CapButt
		if len(dash) == 0 && (extMinusS != 0 || extMinusE != 0) {
			if horiz {
				sx0 -= extMinusS
				sx1 += extMinusE
			} else {
				sy0 -= extMinusS
				sy1 += extMinusE
			}
		} else if len(dash) == 0 {
			capStyle = gfxgo.CapSquare
		}
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(sx0, sy0))
		pb.LineTo(gfxgo.Pt(sx1, sy1))
		scene.AddPath(&ScenePath{
			Path: pb.Build(),
			Stroke: &SceneStroke{
				Paint:      SolidScenePaint(col),
				Width:      w,
				Cap:        capStyle,
				Join:       gfxgo.JoinMiter,
				MiterLimit: 4,
				Dash:       dash,
			},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		})
	}
	borderHalfWidth := func(b *CellBorder) float64 {
		if b == nil {
			return 0
		}
		w, _, isDbl := xlsxBorderStrokeSpec(b.Style, scale)
		if isDbl {
			return doubleOff + w*0.5
		}
		return w * 0.5
	}
	calcDoubleJoint := func(minusSide, plusSide bool) (float64, float64) {
		switch {
		case minusSide && plusSide:
			return -doubleOff, -doubleOff
		case plusSide:
			return doubleOff, -doubleOff
		case minusSide:
			return -doubleOff, doubleOff
		default:
			return 0, 0
		}
	}
	type borderDrawSeg struct {
		x0, y0, x1, y1 float64
		b              *CellBorder
		prio           int
		horiz          bool
		emS, emE       float64
		epS, epE       float64
	}
	var borderSegs []borderDrawSeg
	if !draft {
		for lr := 0; lr <= nR; lr++ {
			y := rowY[lr]
			for lc := 0; lc < nC; {
				win := hBorders[lr*nC+lc]
				if win == nil {
					lc++
					continue
				}
				endLC := lc
				isDbl := isDoubleAt(win)
				for endLC+1 < nC && sameBorderVisual(win, hBorders[lr*nC+endLC+1]) {
					if isDbl {
						midV := endLC + 1
						if (lr > 0 && isDoubleAt(vBorders[(lr-1)*(nC+1)+midV])) || (lr < nR && isDoubleAt(vBorders[lr*(nC+1)+midV])) {
							break
						}
					}
					endLC++
				}
				emS, epS, emE, epE := 0.0, 0.0, 0.0, 0.0
				vIdxS, vIdxE := lc, endLC+1
				if sheetRTL {
					vIdxS, vIdxE = endLC+1, lc
				}
				if isDbl {
					upS := lr > 0 && isDoubleAt(vBorders[(lr-1)*(nC+1)+vIdxS])
					dnS := lr < nR && isDoubleAt(vBorders[lr*(nC+1)+vIdxS])
					upE := lr > 0 && isDoubleAt(vBorders[(lr-1)*(nC+1)+vIdxE])
					dnE := lr < nR && isDoubleAt(vBorders[lr*(nC+1)+vIdxE])
					emS, epS = calcDoubleJoint(upS, dnS)
					emE, epE = calcDoubleJoint(upE, dnE)
				} else {
					var sMax, eMax float64
					if lr > 0 {
						sMax = math.Max(sMax, borderHalfWidth(vBorders[(lr-1)*(nC+1)+vIdxS]))
						eMax = math.Max(eMax, borderHalfWidth(vBorders[(lr-1)*(nC+1)+vIdxE]))
					}
					if lr < nR {
						sMax = math.Max(sMax, borderHalfWidth(vBorders[lr*(nC+1)+vIdxS]))
						eMax = math.Max(eMax, borderHalfWidth(vBorders[lr*(nC+1)+vIdxE]))
					}
					emS, emE = sMax, eMax
				}
				bx0, bx1 := colBoundsX(lc, endLC)
				borderSegs = append(borderSegs, borderDrawSeg{
					x0: bx0, y0: y, x1: bx1, y1: y, b: win, prio: xlsxBorderPriority(win),
					horiz: true, emS: emS, emE: emE, epS: epS, epE: epE,
				})
				lc = endLC + 1
			}
		}
		for lc := 0; lc <= nC; lc++ {
			x := colX[lc]
			for lr := 0; lr < nR; {
				win := vBorders[lr*(nC+1)+lc]
				if win == nil {
					lr++
					continue
				}
				endLR := lr
				isDbl := isDoubleAt(win)
				for endLR+1 < nR && sameBorderVisual(win, vBorders[(endLR+1)*(nC+1)+lc]) {
					if isDbl {
						midH := endLR + 1
						if (lc > 0 && isDoubleAt(hBorders[midH*nC+lc-1])) || (lc < nC && isDoubleAt(hBorders[midH*nC+lc])) {
							break
						}
					}
					endLR++
				}
				emS, epS, emE, epE := 0.0, 0.0, 0.0, 0.0
				if isDbl {
					var lfS, rtS, lfE, rtE bool
					if !sheetRTL {
						lfS = lc > 0 && isDoubleAt(hBorders[lr*nC+lc-1])
						rtS = lc < nC && isDoubleAt(hBorders[lr*nC+lc])
						lfE = lc > 0 && isDoubleAt(hBorders[(endLR+1)*nC+lc-1])
						rtE = lc < nC && isDoubleAt(hBorders[(endLR+1)*nC+lc])
					} else {
						lfS = lc < nC && isDoubleAt(hBorders[lr*nC+lc])
						rtS = lc > 0 && isDoubleAt(hBorders[lr*nC+lc-1])
						lfE = lc < nC && isDoubleAt(hBorders[(endLR+1)*nC+lc])
						rtE = lc > 0 && isDoubleAt(hBorders[(endLR+1)*nC+lc-1])
					}
					emS, epS = calcDoubleJoint(lfS, rtS)
					emE, epE = calcDoubleJoint(lfE, rtE)
				} else {
					var sMax, eMax float64
					if lc > 0 {
						sMax = math.Max(sMax, borderHalfWidth(hBorders[lr*nC+lc-1]))
						eMax = math.Max(eMax, borderHalfWidth(hBorders[(endLR+1)*nC+lc-1]))
					}
					if lc < nC {
						sMax = math.Max(sMax, borderHalfWidth(hBorders[lr*nC+lc]))
						eMax = math.Max(eMax, borderHalfWidth(hBorders[(endLR+1)*nC+lc]))
					}
					emS, emE = sMax, eMax
				}
				borderSegs = append(borderSegs, borderDrawSeg{
					x0: x, y0: rowY[lr], x1: x, y1: rowY[endLR+1], b: win, prio: xlsxBorderPriority(win),
					horiz: false, emS: emS, emE: emE, epS: epS, epE: epE,
				})
				lr = endLR + 1
			}
		}
		sort.SliceStable(borderSegs, func(i, j int) bool {
			if borderSegs[i].prio != borderSegs[j].prio {
				return borderSegs[i].prio < borderSegs[j].prio
			}
			return borderSegs[i].horiz && !borderSegs[j].horiz
		})
		for _, seg := range borderSegs {
			drawBorderLine(seg.x0, seg.y0, seg.x1, seg.y1, seg.b, seg.horiz, seg.emS, seg.emE, seg.epS, seg.epE)
		}
		if len(slantedCells) > 0 {
			var slClipPB gfxgo.PathBuilder
			slClipPB.AddRect(slantPageRect)
			scene.PushClip(&SceneClip{Path: slClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			for _, scInfo := range slantedCells {
				q := scInfo.quad
				dxTop := q[0].X - math.Min(colX[scInfo.lc], colX[scInfo.endLC+1])
				dxBot := q[3].X - math.Min(colX[scInfo.lc], colX[scInfo.endLC+1])
				if scInfo.rot >= 1 && scInfo.rot <= 89 {
					for mc := scInfo.lc; mc <= scInfo.endLC; mc++ {
						if b := cellBorderAt(scInfo.lr, mc, 0); b != nil {
							sx0, sx1 := colBoundsX(mc, mc)
							drawBorderLine(sx0+dxTop, q[0].Y, sx1+dxTop, q[1].Y, b, true, 0, 0, 0, 0)
						}
					}
				}
				if scInfo.rot >= 91 && scInfo.rot <= 179 {
					for mc := scInfo.lc; mc <= scInfo.endLC; mc++ {
						if b := cellBorderAt(scInfo.endLR, mc, 2); b != nil {
							sx0, sx1 := colBoundsX(mc, mc)
							drawBorderLine(sx0+dxBot, q[3].Y, sx1+dxBot, q[2].Y, b, true, 0, 0, 0, 0)
						}
					}
				}
				leftSide, rightSide := 3, 1
				leftCol, rightCol := scInfo.lc, scInfo.endLC
				if sheetRTL {
					leftSide, rightSide = 1, 3
					leftCol, rightCol = scInfo.endLC, scInfo.lc
				}
				var leftBorder, rightBorder *CellBorder
				for mr := scInfo.lr; mr <= scInfo.endLR; mr++ {
					leftBorder = xlsxPickBorder(leftBorder, cellBorderAt(mr, leftCol, leftSide))
					rightBorder = xlsxPickBorder(rightBorder, cellBorderAt(mr, rightCol, rightSide))
					if !sheetRTL {
						if scInfo.lc > 0 && (cellSlantRot[mr*nC+scInfo.lc-1] == scInfo.rot || cellSlantRot[mr*nC+scInfo.lc-1] == 0) {
							leftBorder = xlsxPickBorder(cellBorderAt(mr, scInfo.lc-1, 1), leftBorder)
						}
						if scInfo.endLC+1 < nC && cellSlantRot[mr*nC+scInfo.endLC+1] == 0 {
							rightBorder = xlsxPickBorder(rightBorder, cellBorderAt(mr, scInfo.endLC+1, 3))
						}
					} else {
						if scInfo.endLC+1 < nC && (cellSlantRot[mr*nC+scInfo.endLC+1] == scInfo.rot || cellSlantRot[mr*nC+scInfo.endLC+1] == 0) {
							leftBorder = xlsxPickBorder(cellBorderAt(mr, scInfo.endLC+1, 3), leftBorder)
						}
						if scInfo.lc > 0 && cellSlantRot[mr*nC+scInfo.lc-1] == 0 {
							rightBorder = xlsxPickBorder(rightBorder, cellBorderAt(mr, scInfo.lc-1, 1))
						}
					}
				}
				if leftBorder != nil {
					drawBorderLine(q[0].X, q[0].Y, q[3].X, q[3].Y, leftBorder, false, 0, 0, 0, 0)
				}
				rightHasSameNext := false
				if !sheetRTL {
					rightHasSameNext = scInfo.endLC+1 < nC && cellSlantRot[scInfo.lr*nC+scInfo.endLC+1] == scInfo.rot
				} else {
					rightHasSameNext = scInfo.lc > 0 && cellSlantRot[scInfo.lr*nC+scInfo.lc-1] == scInfo.rot
				}
				if !rightHasSameNext && rightBorder != nil {
					drawBorderLine(q[1].X, q[1].Y, q[2].X, q[2].Y, rightBorder, false, 0, 0, 0, 0)
				}
			}
			scene.PopClip()
		}
		for lr := 0; lr < nR; lr++ {
			for lc := 0; lc < nC; lc++ {
				if covered[lr*nC+lc] {
					continue
				}
				r, c := sl.rows[lr], sl.cols[lc]
				endLR, endLC := lr, lc
				lm := localMerges[xlsxMergeKey{row: lr, col: lc}]
				if lm != nil {
					r, c = lm.masterRow, lm.masterCol
					endLR, endLC = lm.endLR, lm.endLC
				}
				st := s.effectiveCellStyle(r, c)
				ov := tableOverlayAt(r, c)
				cf := cfEffects[xlsxMergeKey{row: r, col: c}]
				var diagBdr *CellBorder
				diagUp, diagDown := false, false
				if cf != nil && cf.style != nil && cf.style.Diagonal != nil && xlsxBorderPriority(cf.style.Diagonal) > 0 && (cf.style.DiagonalUp || cf.style.DiagonalDown) {
					diagBdr = cf.style.Diagonal
					diagUp = cf.style.DiagonalUp
					diagDown = cf.style.DiagonalDown
				} else if st != nil && st.Diagonal != nil && xlsxBorderPriority(st.Diagonal) > 0 && (st.DiagonalUp || st.DiagonalDown) {
					diagBdr = st.Diagonal
					diagUp = st.DiagonalUp
					diagDown = st.DiagonalDown
				} else if ov != nil && ov.diagonal != nil && xlsxBorderPriority(ov.diagonal) > 0 && (ov.diagonalUp || ov.diagonalDown) {
					diagBdr = ov.diagonal
					diagUp = ov.diagonalUp
					diagDown = ov.diagonalDown
				}
				if diagBdr == nil {
					continue
				}
				cx0, cx1 := colBoundsX(lc, endLC)
				cellRect := gfxgo.Rect{Min: gfxgo.Pt(cx0, rowY[lr]), Max: gfxgo.Pt(cx1, rowY[endLR+1])}
				diagRect := adjustSplitRect(lr, lc, fullMergeRect(lr, lc, lm, cellRect))
				rot := 0
				if st != nil {
					rot = st.TextRotation
				}
				if q, _, isSlanted := xlsxSlantedQuadRTL(diagRect, rot, slantMaxDXForRect(diagRect, rot), sheetRTL); isSlanted {
					if diagUp {
						drawBorderLine(q[3].X, q[3].Y, q[1].X, q[1].Y, diagBdr, false, 0, 0, 0, 0)
					}
					if diagDown {
						drawBorderLine(q[0].X, q[0].Y, q[2].X, q[2].Y, diagBdr, false, 0, 0, 0, 0)
					}
					continue
				}
				needClip := diagRect != cellRect
				if needClip {
					var cpb gfxgo.PathBuilder
					cpb.AddRect(cellRect)
					scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				}
				if diagUp {
					drawBorderLine(diagRect.Min.X, diagRect.Max.Y, diagRect.Max.X, diagRect.Min.Y, diagBdr, false, 0, 0, 0, 0)
				}
				if diagDown {
					drawBorderLine(diagRect.Min.X, diagRect.Min.Y, diagRect.Max.X, diagRect.Max.Y, diagBdr, false, 0, 0, 0, 0)
				}
				if needClip {
					scene.PopClip()
				}
			}
		}
	}
	if !draft {
		xlsxRenderSparklines(scene, s, sheetIdx, allSheets, definedNames, sl, colX, rowY, colWLookup, rowHLookup, sheetRTL, scale, bw)
	}
	if ps.PrintHeadings {
		hdrFill := xlsxHeadingBgColor
		hdrBdr := xlsxHeadingBorderClr
		if bw {
			hdrFill = gfxgo.White
			hdrBdr = gfxgo.Black
		}
		hdrBarX0 := headingRowX0
		if sheetRTL {
			hdrBarX0 = gridX0
		}
		var hpb gfxgo.PathBuilder
		hpb.AddRect(gfxgo.RectXYWH(hdrBarX0, headingColY0, am.headingRowW+totalGridW, am.headingColH))
		hpb.AddRect(gfxgo.RectXYWH(headingRowX0, gridY0, am.headingRowW, totalGridH))
		scene.AddPath(&ScenePath{Path: hpb.Build(), Fill: SolidScenePaint(hdrFill), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
		var hbPB gfxgo.PathBuilder
		hbPB.AddRect(gfxgo.RectXYWH(headingRowX0, headingColY0, am.headingRowW, am.headingColH))
		for lc := 0; lc < nC; lc++ {
			cx0, cx1 := colBoundsX(lc, lc)
			hbPB.AddRect(gfxgo.Rect{Min: gfxgo.Pt(cx0, headingColY0), Max: gfxgo.Pt(cx1, gridY0)})
		}
		for lr := 0; lr < nR; lr++ {
			hbPB.AddRect(gfxgo.Rect{Min: gfxgo.Pt(headingRowX0, rowY[lr]), Max: gfxgo.Pt(headingRowX0+am.headingRowW, rowY[lr+1])})
		}
		scene.AddPath(&ScenePath{Path: hbPB.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(hdrBdr), Width: max(0.5*scale, 0.35)}, Matrix: gfxgo.Identity(), Opacity: 1})
		hfs := math.Max(9.0*scale, 5.0)
		for lc, c := range sl.cols {
			lbl := xlsxColIndexToName(c)
			lw := fonts.measureText(defLatin, false, false, hfs, lbl)
			cx0, cx1 := colBoundsX(lc, lc)
			tx := cx0 + (sl.colWidths[lc]-lw)*0.5
			ty := headingColY0 + (am.headingColH-hfs*1.1)*0.5
			var hcp gfxgo.PathBuilder
			hcp.AddRect(gfxgo.Rect{Min: gfxgo.Pt(cx0, headingColY0), Max: gfxgo.Pt(cx1, gridY0)})
			scene.PushClip(&SceneClip{Path: hcp.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			scene.AddText(buildSceneText(fonts, tx, ty, hfs, defLatin, false, false, gfxgo.Black, lbl))
			scene.PopClip()
		}
		for lr, r := range sl.rows {
			lbl := strconv.Itoa(r + 1)
			lw := fonts.measureText(defLatin, false, false, hfs, lbl)
			tx := headingRowX0 + (am.headingRowW-lw)*0.5
			ty := rowY[lr] + (sl.rowHeights[lr]-hfs*1.1)*0.5
			var hcp gfxgo.PathBuilder
			hcp.AddRect(gfxgo.Rect{Min: gfxgo.Pt(headingRowX0, rowY[lr]), Max: gfxgo.Pt(headingRowX0+am.headingRowW, rowY[lr+1])})
			scene.PushClip(&SceneClip{Path: hcp.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			scene.AddText(buildSceneText(fonts, tx, ty, hfs, defLatin, false, false, gfxgo.Black, lbl))
			scene.PopClip()
		}
	}
	if (am.outlineRowW > 0 || am.outlineColH > 0) && !draft {
		olBg := rgb8Color(0xF5, 0xF5, 0xF5)
		olLine := rgb8Color(0x59, 0x59, 0x59)
		olBdr := rgb8Color(0xA6, 0xA6, 0xA6)
		if bw {
			olBg = gfxgo.White
			olLine = gfxgo.Black
			olBdr = gfxgo.Black
		}
		stepPt := 10.0 * scale
		btnSz := math.Max(6.5*scale, 4.0)
		olFS := math.Max(6.5*scale, 4.0)
		drawOutlineToggle := func(cx, cy float64, collapsed bool) {
			bx, by := cx-btnSz*0.5, cy-btnSz*0.5
			var bpb gfxgo.PathBuilder
			bpb.AddRect(gfxgo.RectXYWH(bx, by, btnSz, btnSz))
			scene.AddPath(&ScenePath{
				Path:     bpb.Build(),
				Fill:     SolidScenePaint(gfxgo.White),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(olLine), Width: math.Max(0.55*scale, 0.35)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			var spb gfxgo.PathBuilder
			spb.MoveTo(gfxgo.Pt(bx+btnSz*0.2, cy))
			spb.LineTo(gfxgo.Pt(bx+btnSz*0.8, cy))
			if collapsed {
				spb.MoveTo(gfxgo.Pt(cx, by+btnSz*0.2))
				spb.LineTo(gfxgo.Pt(cx, by+btnSz*0.8))
			}
			scene.AddPath(&ScenePath{
				Path:    spb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: math.Max(0.7*scale, 0.45)},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			})
		}
		if am.outlineRowW > 0 {
			var bgPB gfxgo.PathBuilder
			bgPB.AddRect(gfxgo.RectXYWH(outlineRowX0, outlineColY0, am.outlineRowW, am.outlineColH+am.headingColH+totalGridH))
			scene.AddPath(&ScenePath{
				Path:     bgPB.Build(),
				Fill:     SolidScenePaint(olBg),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(olBdr), Width: math.Max(0.45*scale, 0.3)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			for lv := 1; lv <= am.maxRowOL+1; lv++ {
				lx := outlineRowX0 + (float64(lv)-0.5)*stepPt
				if sheetRTL {
					lx = outlineRowX0 + am.outlineRowW - (float64(lv)-0.5)*stepPt
				}
				by := outlineColY0 + math.Max((am.outlineColH+am.headingColH-btnSz)*0.5, 1.5*scale)
				var lpb gfxgo.PathBuilder
				lpb.AddRect(gfxgo.RectXYWH(lx-btnSz*0.5, by, btnSz, btnSz))
				scene.AddPath(&ScenePath{
					Path:     lpb.Build(),
					Fill:     SolidScenePaint(gfxgo.White),
					Stroke:   &SceneStroke{Paint: SolidScenePaint(olBdr), Width: math.Max(0.45*scale, 0.3)},
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
				lbl := strconv.Itoa(lv)
				lw := fonts.measureText(defLatin, false, false, olFS, lbl)
				scene.AddText(buildSceneText(fonts, lx-lw*0.5, by+(btnSz-olFS*1.05)*0.5, olFS, defLatin, false, false, gfxgo.Black, lbl))
			}
			sumBelow := s.OutlineSummaryBelow == nil || *s.OutlineSummaryBelow
			for lv := 1; lv <= am.maxRowOL; lv++ {
				lx := outlineRowX0 + (float64(lv)-0.5)*stepPt
				if sheetRTL {
					lx = outlineRowX0 + am.outlineRowW - (float64(lv)-0.5)*stepPt
				}
				tickDir := 1.0
				if sheetRTL {
					tickDir = -1.0
				}
				lr := 0
				for lr < nR {
					r := sl.rows[lr]
					if s.RowOutlineLevels[r] < lv {
						lr++
						continue
					}
					runStart := lr
					for lr+1 < nR && lr+1 != sl.repRowCount && sl.rows[lr+1] == sl.rows[lr]+1 && s.RowOutlineLevels[sl.rows[lr+1]] >= lv {
						lr++
					}
					runEnd := lr
					yTop := (rowY[runStart] + rowY[runStart+1]) * 0.5
					yBot := (rowY[runEnd] + rowY[runEnd+1]) * 0.5
					var lpb gfxgo.PathBuilder
					lpb.MoveTo(gfxgo.Pt(lx, yTop))
					lpb.LineTo(gfxgo.Pt(lx, yBot))
					if sumBelow {
						lpb.MoveTo(gfxgo.Pt(lx, yTop))
						lpb.LineTo(gfxgo.Pt(lx+tickDir*3.0*scale, yTop))
					} else {
						lpb.MoveTo(gfxgo.Pt(lx, yBot))
						lpb.LineTo(gfxgo.Pt(lx+tickDir*3.0*scale, yBot))
					}
					scene.AddPath(&ScenePath{
						Path:    lpb.Build(),
						Stroke:  &SceneStroke{Paint: SolidScenePaint(olLine), Width: math.Max(0.6*scale, 0.4)},
						Matrix:  gfxgo.Identity(),
						Opacity: 1,
					})
					sumLR := -1
					if sumBelow && runEnd+1 < nR && runEnd+1 != sl.repRowCount && sl.rows[runEnd+1] == sl.rows[runEnd]+1 && s.RowOutlineLevels[sl.rows[runEnd+1]] < lv {
						sumLR = runEnd + 1
					} else if !sumBelow && runStart-1 >= 0 && runStart != sl.repRowCount && sl.rows[runStart-1] == sl.rows[runStart]-1 && s.RowOutlineLevels[sl.rows[runStart-1]] < lv {
						sumLR = runStart - 1
					}
					if sumLR >= 0 {
						sumY := (rowY[sumLR] + rowY[sumLR+1]) * 0.5
						var cpb gfxgo.PathBuilder
						if sumBelow {
							cpb.MoveTo(gfxgo.Pt(lx, yBot))
							cpb.LineTo(gfxgo.Pt(lx, sumY))
						} else {
							cpb.MoveTo(gfxgo.Pt(lx, yTop))
							cpb.LineTo(gfxgo.Pt(lx, sumY))
						}
						scene.AddPath(&ScenePath{
							Path:    cpb.Build(),
							Stroke:  &SceneStroke{Paint: SolidScenePaint(olLine), Width: math.Max(0.6*scale, 0.4)},
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						})
						drawOutlineToggle(lx, sumY, s.CollapsedRows[sl.rows[sumLR]])
					}
					lr++
				}
			}
			for lr, r := range sl.rows {
				if s.CollapsedRows[r] {
					baseLv := s.RowOutlineLevels[r]
					lv := baseLv + 1
					if lv > am.maxRowOL {
						lv = am.maxRowOL
					}
					if lv >= 1 {
						lx := outlineRowX0 + (float64(lv)-0.5)*stepPt
						if sheetRTL {
							lx = outlineRowX0 + am.outlineRowW - (float64(lv)-0.5)*stepPt
						}
						drawOutlineToggle(lx, (rowY[lr]+rowY[lr+1])*0.5, true)
					}
				}
			}
		}
		if am.outlineColH > 0 {
			var bgPB gfxgo.PathBuilder
			bgPB.AddRect(gfxgo.RectXYWH(gridMinX, outlineColY0, totalGridW, am.outlineColH))
			scene.AddPath(&ScenePath{
				Path:     bgPB.Build(),
				Fill:     SolidScenePaint(olBg),
				Stroke:   &SceneStroke{Paint: SolidScenePaint(olBdr), Width: math.Max(0.45*scale, 0.3)},
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			for lv := 1; lv <= am.maxColOL+1; lv++ {
				ly := outlineColY0 + (float64(lv)-0.5)*stepPt
				bx := originX + math.Max((am.outlineRowW+am.headingRowW-btnSz)*0.5, 1.5*scale)
				if sheetRTL {
					bx = headingRowX0 + math.Max((am.headingRowW+am.outlineRowW-btnSz)*0.5, 1.5*scale)
				}
				var lpb gfxgo.PathBuilder
				lpb.AddRect(gfxgo.RectXYWH(bx, ly-btnSz*0.5, btnSz, btnSz))
				scene.AddPath(&ScenePath{
					Path:     lpb.Build(),
					Fill:     SolidScenePaint(gfxgo.White),
					Stroke:   &SceneStroke{Paint: SolidScenePaint(olBdr), Width: math.Max(0.45*scale, 0.3)},
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				})
				lbl := strconv.Itoa(lv)
				lw := fonts.measureText(defLatin, false, false, olFS, lbl)
				scene.AddText(buildSceneText(fonts, bx+(btnSz-lw)*0.5, ly-olFS*0.52, olFS, defLatin, false, false, gfxgo.Black, lbl))
			}
			sumRight := s.OutlineSummaryRight == nil || *s.OutlineSummaryRight
			for lv := 1; lv <= am.maxColOL; lv++ {
				ly := outlineColY0 + (float64(lv)-0.5)*stepPt
				lc := 0
				for lc < nC {
					c := sl.cols[lc]
					if s.colOutlineLevelAt(c) < lv {
						lc++
						continue
					}
					runStart := lc
					for lc+1 < nC && lc+1 != sl.repColCount && sl.cols[lc+1] == sl.cols[lc]+1 && s.colOutlineLevelAt(sl.cols[lc+1]) >= lv {
						lc++
					}
					runEnd := lc
					s0, s1 := colBoundsX(runStart, runStart)
					e0, e1 := colBoundsX(runEnd, runEnd)
					xStart := (s0 + s1) * 0.5
					xEnd := (e0 + e1) * 0.5
					var lpb gfxgo.PathBuilder
					lpb.MoveTo(gfxgo.Pt(xStart, ly))
					lpb.LineTo(gfxgo.Pt(xEnd, ly))
					if sumRight {
						lpb.MoveTo(gfxgo.Pt(xStart, ly))
						lpb.LineTo(gfxgo.Pt(xStart, ly+3.0*scale))
					} else {
						lpb.MoveTo(gfxgo.Pt(xEnd, ly))
						lpb.LineTo(gfxgo.Pt(xEnd, ly+3.0*scale))
					}
					scene.AddPath(&ScenePath{
						Path:    lpb.Build(),
						Stroke:  &SceneStroke{Paint: SolidScenePaint(olLine), Width: math.Max(0.6*scale, 0.4)},
						Matrix:  gfxgo.Identity(),
						Opacity: 1,
					})
					sumLC := -1
					if sumRight && runEnd+1 < nC && runEnd+1 != sl.repColCount && sl.cols[runEnd+1] == sl.cols[runEnd]+1 && s.colOutlineLevelAt(sl.cols[runEnd+1]) < lv {
						sumLC = runEnd + 1
					} else if !sumRight && runStart-1 >= 0 && runStart != sl.repColCount && sl.cols[runStart-1] == sl.cols[runStart]-1 && s.colOutlineLevelAt(sl.cols[runStart-1]) < lv {
						sumLC = runStart - 1
					}
					if sumLC >= 0 {
						m0, m1 := colBoundsX(sumLC, sumLC)
						sumX := (m0 + m1) * 0.5
						var cpb gfxgo.PathBuilder
						if sumRight {
							cpb.MoveTo(gfxgo.Pt(xEnd, ly))
							cpb.LineTo(gfxgo.Pt(sumX, ly))
						} else {
							cpb.MoveTo(gfxgo.Pt(xStart, ly))
							cpb.LineTo(gfxgo.Pt(sumX, ly))
						}
						scene.AddPath(&ScenePath{
							Path:    cpb.Build(),
							Stroke:  &SceneStroke{Paint: SolidScenePaint(olLine), Width: math.Max(0.6*scale, 0.4)},
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						})
						drawOutlineToggle(sumX, ly, s.colCollapsedAt(sl.cols[sumLC]))
					}
					lc++
				}
			}
			for lc, c := range sl.cols {
				if s.colCollapsedAt(c) {
					baseLv := s.colOutlineLevelAt(c)
					lv := baseLv + 1
					if lv > am.maxColOL {
						lv = am.maxColOL
					}
					if lv >= 1 {
						ly := outlineColY0 + (float64(lv)-0.5)*stepPt
						m0, m1 := colBoundsX(lc, lc)
						drawOutlineToggle((m0+m1)*0.5, ly, true)
					}
				}
			}
		}
	}
	commentMap := make(map[xlsxMergeKey]SheetComment, len(s.Comments))
	commentsByCell := make(map[xlsxMergeKey][]SheetComment, len(s.Comments))
	for _, cm := range s.Comments {
		k := xlsxMergeKey{row: cm.Row, col: cm.Col}
		if _, exists := commentMap[k]; !exists {
			commentMap[k] = cm
		}
		commentsByCell[k] = append(commentsByCell[k], cm)
	}
	tableID := fmt.Sprintf("xlsx-s%d-p%d", sheetIdx, sliceIdx)
	tableCells := make([]SceneTableCell, 0, nR*nC)
	renderCellTextAt := func(r, c, lr, lc int, layoutRect, clipRect gfxgo.Rect, cell Cell, st *CellStyle, ov *xlsxTableOverlay, cf *xlsxCFCellEffect, lm *xlsxLocalMerge, iconOffset float64, recordSemantic bool) {
		lat, ea, cs := defLatin, defEA, defCS
		fontSize := xlsxDefaultFontSizePt * scale
		if s.normalFontSize > 0 {
			fontSize = s.normalFontSize * scale
		}
		bold, italic, underline, strikeout, wrap, shrink, justifyLastLine := false, false, false, false, false, false, false
		undStyle := ""
		vertAlign := ""
		rot := 0
		indent := 0
		readOrder := 0
		txtColor := gfxgo.Black
		hAlign := ""
		vAlign := ""
		effNumFmt := ""
		effNumFmtID := 0
		var cellOT *OpenTypeFeatures
		cellLang := ""
		if ov != nil {
			if ov.fontFamily != "" {
				lat, ea, cs = xlsxResolveCellFont(ov.fontFamily, "", theme)
			}
			if ov.fontSize > 0 {
				fontSize = ov.fontSize * scale
			}
			if ov.hasText {
				txtColor = ov.textColor
			}
			if ov.bold || ov.hasBold {
				bold = ov.bold
			}
			if ov.hasItalic {
				italic = ov.italic
			}
			if ov.hasUnderline {
				underline = ov.underline
				if ov.underlineStyle != "" {
					undStyle = ov.underlineStyle
				}
			}
			if ov.hasStrikeout {
				strikeout = ov.strikeout
			}
			if ov.numFmt != "" {
				effNumFmt = ov.numFmt
			}
		}
		if st != nil {
			hasExpFont := st.hasExplicitFnt
			stFamOverride := hasExpFont || (st.FontFamily != "" && s.normalFontFamily != "" && !strings.EqualFold(st.FontFamily, s.normalFontFamily))
			stSizeOverride := hasExpFont || (st.FontSize > 0 && math.Abs(st.FontSize-s.normalFontSize) > 1e-6 && math.Abs(st.FontSize-xlsxDefaultFontSizePt) > 1e-6)
			if ov == nil || ov.fontFamily == "" || stFamOverride {
				lat, ea, cs = xlsxResolveCellFont(st.FontFamily, st.FontScheme, theme)
			}
			if st.FontSize > 0 && (ov == nil || ov.fontSize <= 0 || stSizeOverride) {
				fontSize = st.FontSize * scale
			}
			if hasExpFont {
				bold = st.Bold
				italic = st.Italic
				underline = st.Underline
				undStyle = st.UnderlineStyle
				strikeout = st.Strikeout
			} else {
				if st.Bold {
					bold = true
				}
				if st.Italic {
					italic = true
				}
				if st.Underline {
					underline = true
					undStyle = st.UnderlineStyle
				}
				if st.Strikeout {
					strikeout = true
				}
			}
			vertAlign = st.VertAlign
			wrap = st.WrapText
			shrink = st.ShrinkToFit
			justifyLastLine = st.JustifyLastLine
			rot = st.TextRotation
			indent = st.Indent
			readOrder = st.ReadingOrder
			hAlign = strings.ToLower(st.HAlign)
			vAlign = strings.ToLower(st.VAlign)
			hasCellNumFmt := (st.NumFmt != "" && !strings.EqualFold(strings.TrimSpace(st.NumFmt), "general")) || st.NumFmtID > 0
			if hasCellNumFmt || effNumFmt == "" {
				effNumFmt = st.NumFmt
				effNumFmtID = st.NumFmtID
			}
			cellOT = st.OpenType
			cellLang = st.Lang
			if st.FontColor != nil && !(st.fontColorAuto && ov != nil && ov.hasText) && (ov == nil || !ov.hasText || st.hasExplicitFnt || *st.FontColor != gfxgo.Black) {
				txtColor = *st.FontColor
			}
		}
		showingFormula := showFormulas && cell.Formula != ""
		hidingZero := false
		displayText := cell.Text
		if showingFormula {
			displayText = "=" + cell.Formula
		} else if cell.Type == CellError {
			switch errDisplayMode {
			case "blank":
				displayText = ""
			case "dash":
				displayText = "--"
			case "na":
				displayText = "#N/A"
			}
		} else if !showZeros && cell.Type == CellNumber {
			if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && rawF == 0 {
				displayText = ""
				hidingZero = true
			}
		}
		if cell.NumColor != nil && !showingFormula && !hidingZero {
			txtColor = *cell.NumColor
		}
		useRich := len(cell.RichText) > 0 && !showingFormula && !hidingZero
		if !showingFormula && !hidingZero && !useRich && ov != nil && ov.numFmt != "" && effNumFmt == ov.numFmt && effNumFmtID == 0 {
			if cell.Type == CellNumber || cell.Type == CellDate {
				if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
					fv := xlsxFormatNumberFull(rawF, 0, effNumFmt, date1904, pal)
					displayText = fv.text
					if fv.color != nil {
						txtColor = *fv.color
					}
				}
			} else if cell.Type == CellString {
				fv := xlsxFormatTextValue(cell.Raw, effNumFmt, pal)
				displayText = fv.text
				if fv.color != nil {
					txtColor = *fv.color
				}
			}
		}
		if cf != nil && cf.style != nil {
			if cf.style.NumFmt != "" && !showingFormula && !hidingZero {
				effNumFmt = cf.style.NumFmt
				effNumFmtID = 0
				if !useRich {
					if cell.Type == CellNumber || cell.Type == CellDate {
						if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
							fv := xlsxFormatNumberFull(rawF, 0, effNumFmt, date1904, pal)
							displayText = fv.text
							if fv.color != nil {
								txtColor = *fv.color
							}
						}
					} else if cell.Type == CellString {
						fv := xlsxFormatTextValue(cell.Raw, effNumFmt, pal)
						displayText = fv.text
						if fv.color != nil {
							txtColor = *fv.color
						}
					}
				}
			}
			if cf.style.FontFamily != "" {
				lat, ea, cs = xlsxResolveCellFont(cf.style.FontFamily, "", theme)
			}
			if cf.style.FontSize > 0 {
				fontSize = cf.style.FontSize * scale
			}
			if cf.style.Bold != nil {
				bold = *cf.style.Bold
			}
			if cf.style.Italic != nil {
				italic = *cf.style.Italic
			}
			if cf.style.Underline != nil {
				underline = *cf.style.Underline
				if cf.style.UnderlineStyle != "" {
					undStyle = cf.style.UnderlineStyle
				}
			}
			if cf.style.Strikeout != nil {
				strikeout = *cf.style.Strikeout
			}
			if cf.style.FontColor != nil {
				txtColor = *cf.style.FontColor
			}
		}
		if hidingZero {
			return
		}
		cellRTL := false
		switch readOrder {
		case 2:
			cellRTL = true
		case 1:
			cellRTL = false
		default:
			if isRTL, hasStrong := xlsxDetectFirstStrongRTL(displayText); hasStrong {
				cellRTL = isRTL
			} else {
				cellRTL = sheetRTL
			}
		}
		if hAlign == "" || hAlign == "general" {
			if showingFormula {
				if cellRTL {
					hAlign = "right"
				} else {
					hAlign = "left"
				}
			} else {
				switch cell.Type {
				case CellNumber, CellDate:
					if sheetRTL {
						hAlign = "left"
					} else {
						hAlign = "right"
					}
				case CellBool, CellError:
					hAlign = "center"
				default:
					if cellRTL {
						hAlign = "right"
					} else {
						hAlign = "left"
					}
				}
			}
		}
		if hAlign == "justify" || hAlign == "distributed" {
			wrap = true
		}
		if wrap {
			shrink = false
		}
		if vAlign == "" {
			vAlign = "bottom"
		}
		if bw {
			txtColor = xlsxToGrayscaleColor(txtColor, false)
		}
		padX := xlsxCellPadXPt * scale
		padY := xlsxCellPadYPt * scale
		leftIconOff, rightIconOff := iconOffset, 0.0
		if sheetRTL {
			leftIconOff, rightIconOff = 0, iconOffset
		}
		indentPt := 0.0
		if indent > 0 && hAlign != "center" && hAlign != "centercontinuous" {
			indentUnit := math.Max(fontSize*0.85, fonts.measureText(lat, bold, italic, fontSize, "   "))
			indentPt = float64(indent) * indentUnit
		}
		totalIndent := indentPt
		if hAlign == "distributed" {
			totalIndent = 2 * indentPt
		}
		innerW := math.Max(layoutRect.Width()-2*padX-iconOffset-totalIndent, 1)
		if effNumFmt == "" && effNumFmtID > 0 {
			if bc, ok := xlsxBuiltinNumFmts[effNumFmtID]; ok {
				effNumFmt = bc
			}
		}
		var accChunks []xlsxAccountingChunk
		var accFV xlsxFormattedValue
		hasAcc := false
		accTotalW := 0.0
		isNegDate1900 := false
		if !showingFormula && !hidingZero && !useRich && !date1904 && (cell.Type == CellNumber || cell.Type == CellDate) && xlsxIsDateFormat(effNumFmtID, effNumFmt) {
			if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && rawF < 0 {
				isNegDate1900 = true
			}
		}
		if !showingFormula && !hidingZero && !isNegDate1900 && (effNumFmt != "" && strings.ContainsAny(effNumFmt, "*_?") || (effNumFmtID >= 41 && effNumFmtID <= 44)) && !useRich && rot == 0 {
			if cell.Type == CellNumber || cell.Type == CellDate {
				if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
					accFV = xlsxFormatNumberFull(rawF, effNumFmtID, effNumFmt, date1904, pal)
					if accFV.fillHashes {
						isNegDate1900 = true
					} else {
						hasAcc = len(accFV.pads) > 0 || (accFV.fillPos >= 0 && accFV.fillChar != 0) || len(accFV.fills) > 0
					}
				}
			} else if cell.Type == CellString {
				accFV = xlsxFormatTextValue(cell.Raw, effNumFmt, pal)
				hasAcc = len(accFV.pads) > 0 || (accFV.fillPos >= 0 && accFV.fillChar != 0) || len(accFV.fills) > 0
			}
			if hasAcc {
				accChunks, accTotalW = xlsxApplyAccountingChunksOT(accFV, fonts, lat, ea, cs, bold, italic, fontSize, innerW, cellRTL, cellOT, cellLang)
				displayText = accFV.text
			}
		}
		if isNegDate1900 {
			hashW := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, fontSize, "#")
			cnt := max(1, int(math.Floor(innerW/math.Max(hashW, 1))))
			displayText = strings.Repeat("#", cnt)
			accChunks = nil
			hasAcc = false
			shrink = false
			wrap = false
		}
		if hAlign == "fill" && displayText != "" && !isNegDate1900 {
			accChunks = nil
			unitW := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, fontSize, displayText)
			if unitW > 0.1 {
				rep := int(math.Floor(innerW / unitW))
				if rep > 1 {
					if rep > 256 {
						rep = 256
					}
					displayText = strings.Repeat(displayText, rep)
				}
			}
		}
		var db *xlsxCFDataBarEval
		if cf != nil {
			db = cf.dataBar
		}
		isSlanted := (rot >= 1 && rot <= 89) || (rot >= 91 && rot <= 179)
		effectiveClip := clipRect
		var slantClipPath gfxgo.Path
		if isSlanted {
			isBlankSlantNeighbor := func(nc int) bool {
				if covered[lr*nC+nc] || cellOwner[lr*nC+nc] != nil {
					return false
				}
				ncell := s.Cell(r, sl.cols[nc])
				return ncell.Type == CellEmpty && ncell.Text == "" && len(ncell.RichText) == 0 && ncell.Formula == "" && ncell.Image == nil && !ncell.IsCheckbox
			}
			endLC := lc
			if lm != nil {
				endLC = lm.endLC
			}
			extMinX, extMaxX := clipRect.Min.X, clipRect.Max.X
			hasNonEmptyRight, hasNonEmptyLeft := false, false
			sameRight, sameLeft := false, false
			if lc >= 0 && lc < nC && sl.cols[lc] == c {
				if !sheetRTL {
					sameRight = endLC+1 < nC && cellSlantRot[lr*nC+endLC+1] == rot
					sameLeft = lc > 0 && cellSlantRot[lr*nC+lc-1] == rot
					if endLC+1 < nC && sl.cols[endLC+1] == sl.cols[endLC]+1 && !sameRight && !isBlankSlantNeighbor(endLC+1) {
						hasNonEmptyRight = true
					}
					if lc > 0 && sl.cols[lc-1] == sl.cols[lc]-1 && !sameLeft && !isBlankSlantNeighbor(lc-1) {
						hasNonEmptyLeft = true
					}
					for nc := endLC + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1 && isBlankSlantNeighbor(nc); nc++ {
						_, nx1 := colBoundsX(nc, nc)
						extMaxX = nx1
					}
					for nc := lc - 1; nc >= 0 && sl.cols[nc] == sl.cols[nc+1]-1 && isBlankSlantNeighbor(nc); nc-- {
						nx0, _ := colBoundsX(nc, nc)
						extMinX = nx0
					}
				} else {
					sameRight = lc > 0 && cellSlantRot[lr*nC+lc-1] == rot
					sameLeft = endLC+1 < nC && cellSlantRot[lr*nC+endLC+1] == rot
					if lc > 0 && sl.cols[lc-1] == sl.cols[lc]-1 && !sameRight && !isBlankSlantNeighbor(lc-1) {
						hasNonEmptyRight = true
					}
					if endLC+1 < nC && sl.cols[endLC+1] == sl.cols[endLC]+1 && !sameLeft && !isBlankSlantNeighbor(endLC+1) {
						hasNonEmptyLeft = true
					}
					for nc := lc - 1; nc >= 0 && sl.cols[nc] == sl.cols[nc+1]-1 && isBlankSlantNeighbor(nc); nc-- {
						_, nx1 := colBoundsX(nc, nc)
						extMaxX = nx1
					}
					for nc := endLC + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1 && isBlankSlantNeighbor(nc); nc++ {
						nx0, _ := colBoundsX(nc, nc)
						extMinX = nx0
					}
				}
			}
			effectiveClip = gfxgo.Rect{Min: gfxgo.Pt(extMinX, clipRect.Min.Y), Max: gfxgo.Pt(extMaxX, clipRect.Max.Y)}
			if q, shift, okQ := xlsxSlantedQuadRTL(layoutRect, rot, slantMaxDXForRect(layoutRect, rot), sheetRTL); okQ {
				blockedByNonEmpty := (shift >= 0 && hasNonEmptyRight && extMaxX < q[1].X-0.5) || (shift < 0 && hasNonEmptyLeft && extMinX > q[0].X+0.5)
				if !blockedByNonEmpty {
					var qpb gfxgo.PathBuilder
					minTopX := math.Max(slantPageRect.Min.X, q[0].X)
					maxTopX := math.Min(slantPageRect.Max.X, q[1].X)
					minBotX := math.Max(slantPageRect.Min.X, q[3].X)
					maxBotX := math.Min(slantPageRect.Max.X, q[2].X)
					if extMinX < clipRect.Min.X-0.5 {
						minTopX = math.Max(slantPageRect.Min.X, math.Min(minTopX, extMinX))
						minBotX = math.Max(slantPageRect.Min.X, math.Min(minBotX, extMinX))
					}
					if extMaxX > clipRect.Max.X+0.5 {
						maxTopX = math.Min(slantPageRect.Max.X, math.Max(maxTopX, extMaxX))
						maxBotX = math.Min(slantPageRect.Max.X, math.Max(maxBotX, extMaxX))
					}
					if maxTopX > minTopX+0.5 && maxBotX > minBotX+0.5 {
						qpb.MoveTo(gfxgo.Pt(minTopX, q[0].Y))
						qpb.LineTo(gfxgo.Pt(maxTopX, q[1].Y))
						qpb.LineTo(gfxgo.Pt(maxBotX, q[2].Y))
						qpb.LineTo(gfxgo.Pt(minBotX, q[3].Y))
						qpb.Close()
						slantClipPath = qpb.Build()
					}
				}
			}
		}
		tagText := func(stx *SceneText) {
			if stx == nil {
				return
			}
			if (rot == 0 || rot == 255) && layoutRect != clipRect {
				txtW := math.Max(stx.Width, 0.5)
				txtH := math.Max(stx.Height, stx.FontSize)
				if stx.X+txtW <= effectiveClip.Min.X+0.5 || stx.X >= effectiveClip.Max.X-0.5 || stx.Y+txtH <= effectiveClip.Min.Y+0.5 || stx.Y >= effectiveClip.Max.Y-0.5 {
					return
				}
			}
			stx.LinkURI = cell.LinkURI
			if recordSemantic {
				stx.TableID = tableID
				stx.TableRow = lr
				stx.TableCol = lc
			}
			scene.AddText(stx)
		}
		allowNumWrap := wrap && xlsxCanWrapFormattedNumber(displayText, effNumFmt)
		if !showingFormula && !hidingZero && !isNegDate1900 && rot == 0 && !useRich && (cell.Type == CellNumber || cell.Type == CellDate || cell.Type == CellBool) && hAlign != "fill" && !allowNumWrap {
			numW := xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fontSize, displayText, cellRTL, cellOT, cellLang)
			if len(accChunks) > 0 {
				numW = accTotalW
			}
			if shrink && numW > innerW && numW > 0 {
				minFS := math.Max(1.0*scale, 0.5)
				fontSize = math.Max(minFS, fontSize*(innerW/numW))
				if hasAcc {
					accChunks, accTotalW = xlsxApplyAccountingChunksOT(accFV, fonts, lat, ea, cs, bold, italic, fontSize, innerW, cellRTL, cellOT, cellLang)
					numW = accTotalW
				} else {
					accChunks = nil
					numW = xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fontSize, displayText, cellRTL, cellOT, cellLang)
				}
			}
			if numW > innerW+0.5 {
				fittedGeneral := false
				isGeneralNum := cell.Type == CellNumber && (effNumFmt == "" || strings.EqualFold(strings.TrimSpace(effNumFmt), "general")) && effNumFmtID == 0
				if isGeneralNum {
					if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && !math.IsNaN(rawF) && !math.IsInf(rawF, 0) {
						absV := math.Abs(rawF)
						if absV >= 1e-4 && absV < 1e11 {
							for dec := 10; dec >= 0; dec-- {
								rv := xlsxRoundHalfAway(rawF, dec)
								cand := strconv.FormatFloat(rv, 'f', dec, 64)
								if dec > 0 {
									cand = strings.TrimRight(strings.TrimRight(cand, "0"), ".")
								}
								if cand == "-0" {
									cand = "0"
								}
								if xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fontSize, cand, cellRTL, cellOT, cellLang) <= innerW+0.5 {
									displayText = cand
									accChunks = nil
									fittedGeneral = true
									break
								}
							}
						}
						if !fittedGeneral {
							for dec := 5; dec >= 0; dec-- {
								cand := strconv.FormatFloat(rawF, 'E', dec, 64)
								if xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fontSize, cand, cellRTL, cellOT, cellLang) <= innerW+0.5 {
									displayText = cand
									accChunks = nil
									fittedGeneral = true
									break
								}
							}
						}
					}
				}
				if !fittedGeneral {
					hashW := xlsxMeasureScriptText(fonts, lat, ea, cs, bold, italic, fontSize, "#")
					cnt := max(1, int(math.Floor(innerW/math.Max(hashW, 1))))
					displayText = strings.Repeat("#", cnt)
					accChunks = nil
				}
			}
			wrap = false
		}
		if !wrap && rot == 0 && !useRich && strings.ContainsRune(displayText, '\n') {
			displayText = strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(displayText, "\r\n", " "), "\r", " "), "\n", " ")
		}
		if !wrap && rot == 0 && hAlign != "fill" {
			textW := 0.0
			if useRich {
				tmpRuns := make([]CellRichRun, len(cell.RichText))
				for ri, rr := range cell.RichText {
					cp := rr
					cp.Text = strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(cp.Text, "\r\n", " "), "\r", " "), "\n", " ")
					if cp.FontSize > 0 {
						cp.FontSize *= scale
					}
					tmpRuns[ri] = cp
				}
				tmpLines := xlsxLayoutRichRuns(fonts, theme, tmpRuns, st, lat, ea, cs, fontSize, txtColor, 0, false)
				for _, tl := range tmpLines {
					if tl.width > textW {
						textW = tl.width
					}
				}
			} else {
				textW = xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fontSize, displayText, cellRTL, cellOT, cellLang)
				if len(accChunks) > 0 {
					textW = accTotalW
				}
				if shrink && textW > innerW && textW > 0 {
					minFS := math.Max(1.0*scale, 0.5)
					fontSize = math.Max(minFS, fontSize*(innerW/textW))
					if hasAcc {
						accChunks, accTotalW = xlsxApplyAccountingChunksOT(accFV, fonts, lat, ea, cs, bold, italic, fontSize, innerW, cellRTL, cellOT, cellLang)
						textW = accTotalW
					} else {
						accChunks = nil
						textW = xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, fontSize, displayText, cellRTL, cellOT, cellLang)
					}
				}
			}
			if !shrink && lc >= 0 && lc < nC && sl.cols[lc] == c && hAlign != "centercontinuous" && textW > innerW+0.5 && !(!useRich && !showingFormula && (cell.Type == CellNumber || cell.Type == CellDate || cell.Type == CellBool || cell.Type == CellError)) {
				endLC := lc
				if lm != nil {
					endLC = lm.endLC
				}
				isBlankAt := func(nc int) bool {
					if covered[lr*nC+nc] || cellOwner[lr*nC+nc] != nil {
						return false
					}
					ncell := s.Cell(r, sl.cols[nc])
					return ncell.Type == CellEmpty && ncell.Text == "" && len(ncell.RichText) == 0 && ncell.Formula == "" && ncell.Image == nil && !ncell.IsCheckbox
				}
				expandVisualRight := func(targetMaxX float64) {
					if !sheetRTL {
						for nc := endLC + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1 && isBlankAt(nc); nc++ {
							_, nx1 := colBoundsX(nc, nc)
							effectiveClip.Max.X = nx1
							if effectiveClip.Max.X >= targetMaxX {
								break
							}
						}
					} else {
						for nc := lc - 1; nc >= 0 && sl.cols[nc] == sl.cols[nc+1]-1 && isBlankAt(nc); nc-- {
							_, nx1 := colBoundsX(nc, nc)
							effectiveClip.Max.X = nx1
							if effectiveClip.Max.X >= targetMaxX {
								break
							}
						}
					}
				}
				expandVisualLeft := func(targetMinX float64) {
					if !sheetRTL {
						for nc := lc - 1; nc >= 0 && sl.cols[nc] == sl.cols[nc+1]-1 && isBlankAt(nc); nc-- {
							nx0, _ := colBoundsX(nc, nc)
							effectiveClip.Min.X = nx0
							if effectiveClip.Min.X <= targetMinX {
								break
							}
						}
					} else {
						for nc := endLC + 1; nc < nC && sl.cols[nc] == sl.cols[nc-1]+1 && isBlankAt(nc); nc++ {
							nx0, _ := colBoundsX(nc, nc)
							effectiveClip.Min.X = nx0
							if effectiveClip.Min.X <= targetMinX {
								break
							}
						}
					}
				}
				switch hAlign {
				case "left":
					expandVisualRight(layoutRect.Min.X + padX + leftIconOff + indentPt + textW + padX)
				case "right":
					expandVisualLeft(layoutRect.Max.X - padX - rightIconOff - indentPt - textW - padX)
				case "center":
					needEach := (textW - innerW) * 0.5
					if needEach > 0 {
						expandVisualRight(layoutRect.Max.X + needEach)
						expandVisualLeft(layoutRect.Min.X - needEach)
					}
				}
			}
		}
		isSplitV := lm != nil && (sl.rows[lr] > lm.origStartRow || sl.rows[lm.endLR] < lm.origEndRow)
		isSplitH := lm != nil && (sl.cols[lc] > lm.origStartCol || sl.cols[lm.endLC] < lm.origEndCol)
		if isSplitH && sl.repColCount > 0 && lc < sl.repColCount && lm.origEndCol > sl.cols[lm.endLC] && sl.bodyStartC > lm.origStartCol {
			return
		}
		if isSplitV && sl.repRowCount > 0 && lr < sl.repRowCount && lm.origEndRow > sl.rows[lm.endLR] && sl.bodyStartR > lm.origStartRow {
			return
		}
		splitTopOff, splitBotOff, splitFullH := 0.0, 0.0, layoutRect.Height()
		if isSplitV {
			for rr := lm.origStartRow; rr < sl.rows[lr]; rr++ {
				splitTopOff += rowHLookup(rr) * scale
			}
			splitBotOff = splitTopOff
			for rr := sl.rows[lr]; rr <= sl.rows[lm.endLR]; rr++ {
				splitBotOff += rowHLookup(rr) * scale
			}
			splitFullH = splitBotOff
			for rr := sl.rows[lm.endLR] + 1; rr <= lm.origEndRow; rr++ {
				splitFullH += rowHLookup(rr) * scale
			}
		}
		if !slantClipPath.Empty() {
			scene.PushClip(&SceneClip{Path: slantClipPath, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		} else {
			var clipPB gfxgo.PathBuilder
			clipPB.AddRect(effectiveClip)
			scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		}
		if rot == 255 {
			type vertGlyph struct {
				rn       rune
				lat      string
				ea       string
				cs       string
				fs       float64
				bold     bool
				italic   bool
				und      bool
				undStyle string
				strike   bool
				clr      gfxgo.Color
			}
			vertPadY := math.Max(padY, fontSize*0.22)
			glyphStep := func(g vertGlyph) float64 {
				fam := g.lat
				if isCJKRune(g.rn) {
					fam = g.ea
				} else if bt := classifyBiDiRune(g.rn); bt == bidiR || bt == bidiAL {
					fam = g.cs
				}
				vm := fonts.measureVerticalRune(fam, 0, g.bold, g.italic, g.fs, g.rn, "vert", cellLang)
				return math.Max(vm.Step, g.fs*1.15)
			}
			availVertH := math.Max(layoutRect.Height()-2*vertPadY, fontSize*1.15)
			buildVertCols := func(fsScale float64) ([][]vertGlyph, []float64, []float64, float64, float64) {
				var rawCols [][]vertGlyph
				var cur []vertGlyph
				if useRich {
					for _, rr := range cell.RichText {
						rFS := fontSize * fsScale
						if rr.FontSize > 0 {
							rFS = rr.FontSize * scale * fsScale
						}
						rLat, rEA, rCS := lat, ea, cs
						if rr.FontFamily != "" || rr.FontScheme != "" {
							rLat, rEA, rCS = xlsxResolveCellFont(rr.FontFamily, rr.FontScheme, theme)
						}
						rBold, rItalic, rUnd, rUndStyle, rStrike := rr.Bold, rr.Italic, rr.Underline, rr.UnderlineStyle, rr.Strikeout
						if rr.inheritBase && st != nil {
							rBold, rItalic, rUnd, rUndStyle, rStrike = st.Bold, st.Italic, st.Underline, st.UnderlineStyle, st.Strikeout
						}
						rClr := txtColor
						if rr.Color != nil {
							rClr = *rr.Color
							if bw {
								rClr = xlsxToGrayscaleColor(rClr, false)
							}
						}
						for _, rn := range strings.ReplaceAll(strings.ReplaceAll(rr.Text, "\r\n", "\n"), "\r", "\n") {
							if rn == '\n' {
								rawCols = append(rawCols, cur)
								cur = nil
								continue
							}
							cur = append(cur, vertGlyph{
								rn: rn, lat: rLat, ea: rEA, cs: rCS, fs: rFS,
								bold: rBold, italic: rItalic, und: rUnd, undStyle: rUndStyle,
								strike: rStrike, clr: rClr,
							})
						}
					}
					rawCols = append(rawCols, cur)
				} else {
					linesStr := strings.Split(strings.ReplaceAll(strings.ReplaceAll(displayText, "\r\n", "\n"), "\r", "\n"), "\n")
					for _, csTxt := range linesStr {
						var col []vertGlyph
						for _, rn := range csTxt {
							col = append(col, vertGlyph{
								rn: rn, lat: lat, ea: ea, cs: cs, fs: fontSize * fsScale,
								bold: bold, italic: italic, und: underline, undStyle: undStyle,
								strike: strikeout, clr: txtColor,
							})
						}
						rawCols = append(rawCols, col)
					}
				}
				var cols [][]vertGlyph
				if wrap && availVertH > 0 {
					for _, rc := range rawCols {
						if len(rc) == 0 {
							cols = append(cols, nil)
							continue
						}
						var sub []vertGlyph
						curH := 0.0
						for _, g := range rc {
							stH := glyphStep(g)
							if len(sub) > 0 && curH+stH > availVertH+0.5 {
								cols = append(cols, sub)
								sub = nil
								curH = 0
							}
							sub = append(sub, g)
							curH += stH
						}
						if len(sub) > 0 {
							cols = append(cols, sub)
						}
					}
				} else {
					cols = rawCols
				}
				colWs := make([]float64, len(cols))
				colHs := make([]float64, len(cols))
				totW, maxH := 0.0, 0.0
				for ci, col := range cols {
					cw, ch := fontSize*fsScale*0.8, 0.0
					for _, g := range col {
						rw := xlsxMeasureBiDiScriptTextOT(fonts, g.lat, g.ea, g.cs, g.bold, g.italic, g.fs, string(g.rn), cellRTL, cellOT, cellLang)
						if rw > cw {
							cw = rw
						}
						ch += glyphStep(g)
					}
					colWs[ci] = cw + 2*scale
					colHs[ci] = ch
					totW += colWs[ci]
					if ch > maxH {
						maxH = ch
					}
				}
				return cols, colWs, colHs, totW, maxH
			}
			vCols, colWs, colHs, totW, maxH := buildVertCols(1.0)
			if shrink {
				availH := math.Max(layoutRect.Height()-2*vertPadY, 2)
				availW := math.Max(layoutRect.Width()-2*padX, 2)
				ratio := 1.0
				if maxH > availH {
					ratio = math.Min(ratio, availH/maxH)
				}
				if totW > availW {
					ratio = math.Min(ratio, availW/totW)
				}
				if ratio < 1.0 {
					minRatio := math.Max(1.0*scale/math.Max(fontSize, 1), 0.05)
					vCols, colWs, colHs, totW, maxH = buildVertCols(math.Max(ratio, minRatio))
				}
			}
			startX := layoutRect.Min.X + (layoutRect.Width()-totW)*0.5
			switch hAlign {
			case "left":
				startX = layoutRect.Min.X + padX + leftIconOff + indentPt
			case "right":
				startX = layoutRect.Max.X - padX - rightIconOff - indentPt - totW
			}
			curX := startX
			for ci, col := range vCols {
				colH := colHs[ci]
				sy := layoutRect.Min.Y + (layoutRect.Height()-colH)*0.5
				if vAlign == "top" {
					sy = layoutRect.Min.Y + vertPadY
				} else if vAlign == "bottom" {
					sy = layoutRect.Max.Y - vertPadY - colH
				}
				if sy < layoutRect.Min.Y+vertPadY*0.6 {
					sy = layoutRect.Min.Y + vertPadY*0.6
				}
				cy := sy
				for _, g := range col {
					rs := string(g.rn)
					stepH := glyphStep(g)
					rw := xlsxMeasureBiDiScriptTextOT(fonts, g.lat, g.ea, g.cs, g.bold, g.italic, g.fs, rs, cellRTL, cellOT, cellLang)
					rx := curX + (colWs[ci]-rw)*0.5
					rotPunct := xlsxIsVertRotatePunct(g.rn)
					for _, stx := range xlsxBuildBiDiScriptTextsOT(fonts, rx, cy, g.fs, g.lat, g.ea, g.cs, g.bold, g.italic, g.clr, rs, cellRTL, cellOT, cellLang) {
						stx.Underline = g.und
						stx.UnderlineStyle = g.undStyle
						stx.Strikeout = g.strike
						if rotPunct {
							cxPt := rx + rw*0.5
							cyPt := cy + stepH*0.5
							stx.Matrix = gfxgo.Translate(cxPt, cyPt).Mul(gfxgo.Rotate(math.Pi * 0.5)).Mul(gfxgo.Translate(-cxPt, -cyPt))
						}
						tagText(stx)
					}
					cy += stepH
				}
				curX += colWs[ci]
			}
			scene.PopClip()
			return
		}
		if rot > 0 && rot <= 180 {
			angleDeg := -float64(rot)
			degAbs := float64(rot)
			if rot > 90 {
				angleDeg = float64(rot - 90)
				degAbs = float64(rot - 90)
			}
			rad := degAbs * math.Pi / 180.0
			availAlong := math.Max(layoutRect.Height()-2*padY, fontSize)
			var slantQ [4]gfxgo.Point
			hasSlantQ := false
			if isSlanted {
				if q, _, okQ := xlsxSlantedQuadRTL(layoutRect, rot, slantMaxDXForRect(layoutRect, rot), sheetRTL); okQ {
					slantQ = q
					hasSlantQ = true
					topMid := gfxgo.Pt((q[0].X+q[1].X)*0.5, q[0].Y)
					botMid := gfxgo.Pt((q[3].X+q[2].X)*0.5, q[3].Y)
					axisL := math.Hypot(topMid.X-botMid.X, topMid.Y-botMid.Y)
					if axisL > fontSize {
						availAlong = math.Max(axisL-2*padY, fontSize)
					}
				}
			}
			wrapMaxW := 0.0
			if wrap {
				if rot == 90 || rot == 180 {
					wrapMaxW = math.Max(layoutRect.Height()-2*padY, fontSize)
				} else if math.Cos(rad) > 0.15 {
					wrapMaxW = math.Max(innerW/math.Cos(rad), fontSize*2)
				} else {
					wrapMaxW = math.Max(availAlong, fontSize*2)
				}
			}
			anchorRotBlock := func(blockW, blockH float64) (float64, float64) {
				bboxW := blockW*math.Cos(rad) + blockH*math.Sin(rad)
				bboxH := blockW*math.Sin(rad) + blockH*math.Cos(rad)
				ax, ay := (layoutRect.Min.X+layoutRect.Max.X)*0.5, (layoutRect.Min.Y+layoutRect.Max.Y)*0.5
				if hasSlantQ {
					q := slantQ
					topMid := gfxgo.Pt((q[0].X+q[1].X)*0.5, q[0].Y)
					botMid := gfxgo.Pt((q[3].X+q[2].X)*0.5, q[3].Y)
					axisX, axisY := topMid.X-botMid.X, topMid.Y-botMid.Y
					axisLen := math.Hypot(axisX, axisY)
					ax = (topMid.X + botMid.X) * 0.5
					ay = (topMid.Y + botMid.Y) * 0.5
					if axisLen > 1e-3 {
						ux, uy := axisX/axisLen, axisY/axisLen
						halfAlong := math.Min(blockW*0.5+padY, axisLen*0.5)
						if vAlign == "bottom" {
							ax = botMid.X + ux*halfAlong
							ay = botMid.Y + uy*halfAlong
						} else if vAlign == "top" {
							ax = topMid.X - ux*halfAlong
							ay = topMid.Y - uy*halfAlong
						}
					}
					if hAlign == "left" || hAlign == "right" {
						t := 0.5
						if layoutRect.Height() > 1 {
							t = clamp01((ay - layoutRect.Min.Y) / layoutRect.Height())
						}
						leftEdgeX := q[0].X*(1-t) + q[3].X*t
						rightEdgeX := q[1].X*(1-t) + q[2].X*t
						halfSpanX := math.Min((rightEdgeX-leftEdgeX)*0.5, blockH*0.5/math.Max(math.Sin(rad), 0.25)+padX)
						if hAlign == "left" {
							ax = math.Min((leftEdgeX+rightEdgeX)*0.5, leftEdgeX+halfSpanX)
						} else {
							ax = math.Max((leftEdgeX+rightEdgeX)*0.5, rightEdgeX-halfSpanX)
						}
					}
				} else {
					if vAlign == "top" {
						ay = layoutRect.Min.Y + padY + bboxH*0.5
					} else if vAlign == "bottom" {
						ay = layoutRect.Max.Y - padY - bboxH*0.5
					}
					if hAlign == "left" {
						ax = layoutRect.Min.X + padX + leftIconOff + indentPt + bboxW*0.5
					} else if hAlign == "right" {
						ax = layoutRect.Max.X - padX - rightIconOff - indentPt - bboxW*0.5
					}
				}
				return ax, ay
			}
			if useRich {
				buildRotRich := func(fsScale float64) ([]xlsxRichLine, float64, float64) {
					scaledRuns := make([]CellRichRun, len(cell.RichText))
					for ri, rr := range cell.RichText {
						cp := rr
						if cp.FontSize > 0 {
							cp.FontSize *= scale * fsScale
						}
						if bw && cp.Color != nil {
							gc := xlsxToGrayscaleColor(*cp.Color, false)
							cp.Color = &gc
						}
						scaledRuns[ri] = cp
					}
					rlines := xlsxLayoutRichRuns(fonts, theme, scaledRuns, st, lat, ea, cs, fontSize*fsScale, txtColor, wrapMaxW, wrap && wrapMaxW > 0)
					maxW, totH := 0.0, 0.0
					for _, rl := range rlines {
						if rl.width > maxW {
							maxW = rl.width
						}
						totH += rl.height
					}
					return rlines, maxW, totH
				}
				rlines, blockW, blockH := buildRotRich(1.0)
				if shrink && !wrap && availAlong > 2 && blockW > availAlong {
					ratio := math.Max(availAlong/blockW, 1.0*scale/math.Max(fontSize, 1))
					rlines, blockW, blockH = buildRotRich(ratio)
				}
				ax, ay := anchorRotBlock(blockW, blockH)
				rotMat := gfxgo.Translate(ax, ay).Mul(gfxgo.Rotate(angleDeg * math.Pi / 180.0)).Mul(gfxgo.Translate(-blockW*0.5, -blockH*0.5))
				curY := 0.0
				for _, rl := range rlines {
					lx := 0.0
					if hAlign == "center" || hAlign == "centercontinuous" {
						lx = (blockW - rl.width) * 0.5
					} else if hAlign == "right" {
						lx = blockW - rl.width
					}
					for _, seg := range rl.segs {
						dy := rl.ascent - seg.ascent
						if seg.vertAlign == "superscript" {
							dy -= seg.fontSize * 0.45
						} else if seg.vertAlign == "subscript" {
							dy += seg.fontSize * 0.28
						}
						for _, stx := range xlsxBuildBiDiScriptTexts(fonts, lx, curY+dy, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.color, seg.text, cellRTL) {
							stx.Matrix = rotMat
							stx.Underline = seg.underline
							stx.UnderlineStyle = seg.underlineStyle
							stx.Strikeout = seg.strikeout
							tagText(stx)
						}
						lx += seg.width
					}
					curY += rl.height
				}
				scene.PopClip()
				return
			}
			curFS := fontSize
			measureRotBlock := func(fs float64) ([]string, []float64, float64, float64, float64) {
				var rLines []string
				if wrap && wrapMaxW > 0 {
					rLines = xlsxWrapScriptText(fonts, lat, ea, cs, bold, italic, fs, displayText, wrapMaxW, true)
				} else {
					rLines = strings.Split(strings.ReplaceAll(strings.ReplaceAll(displayText, "\r\n", "\n"), "\r", "\n"), "\n")
				}
				ws := make([]float64, len(rLines))
				mw := 0.0
				for i, rl := range rLines {
					ws[i] = xlsxMeasureBiDiScriptText(fonts, lat, ea, cs, bold, italic, fs, rl, cellRTL)
					if ws[i] > mw {
						mw = ws[i]
					}
				}
				_, _, lh := xlsxCellLineMetrics(fonts, lat, ea, bold, italic, fs)
				lh = math.Max(lh, fs*1.15)
				return rLines, ws, mw, lh, float64(len(rLines)) * lh
			}
			rawLines, lineWs, blockW, lineH, blockH := measureRotBlock(curFS)
			if shrink && !wrap && availAlong > 2 && blockW > availAlong {
				minFS := math.Max(1.0*scale, 0.5)
				curFS = math.Max(minFS, curFS*(availAlong/blockW))
				rawLines, lineWs, blockW, lineH, blockH = measureRotBlock(curFS)
			}
			ax, ay := anchorRotBlock(blockW, blockH)
			rotMat := gfxgo.Translate(ax, ay).Mul(gfxgo.Rotate(angleDeg * math.Pi / 180.0)).Mul(gfxgo.Translate(-blockW*0.5, -blockH*0.5))
			for li, ln := range rawLines {
				if ln == "" {
					continue
				}
				lx := 0.0
				if hAlign == "center" || hAlign == "centercontinuous" {
					lx = (blockW - lineWs[li]) * 0.5
				} else if hAlign == "right" {
					lx = blockW - lineWs[li]
				}
				for _, stx := range xlsxBuildBiDiScriptTexts(fonts, lx, float64(li)*lineH, curFS, lat, ea, cs, bold, italic, txtColor, ln, cellRTL) {
					stx.Matrix = rotMat
					stx.Underline = underline
					stx.UnderlineStyle = undStyle
					stx.Strikeout = strikeout
					tagText(stx)
				}
			}
			scene.PopClip()
			return
		}
		if useRich {
			buildRichLines := func(fsScale float64) []xlsxRichLine {
				scaledRuns := make([]CellRichRun, len(cell.RichText))
				for ri, rr := range cell.RichText {
					cp := rr
					if !wrap {
						cp.Text = strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(cp.Text, "\r\n", " "), "\r", " "), "\n", " ")
					}
					if cp.FontSize > 0 {
						cp.FontSize *= scale * fsScale
					}
					if bw && cp.Color != nil {
						gc := xlsxToGrayscaleColor(*cp.Color, false)
						cp.Color = &gc
					}
					scaledRuns[ri] = cp
				}
				richWrap := wrap && hAlign != "fill"
				return xlsxLayoutRichRuns(fonts, theme, scaledRuns, st, lat, ea, cs, fontSize*fsScale, txtColor, innerW, richWrap)
			}
			rlines := buildRichLines(1.0)
			if hAlign == "fill" {
				for li := range rlines {
					if rlines[li].width > 0.1 && len(rlines[li].segs) > 0 {
						rep := int(math.Floor(innerW / rlines[li].width))
						if rep > 1 {
							if rep > 256 {
								rep = 256
							}
							origSegs := rlines[li].segs
							expanded := make([]xlsxRichSeg, 0, len(origSegs)*rep)
							for rIdx := 0; rIdx < rep; rIdx++ {
								expanded = append(expanded, origSegs...)
							}
							rlines[li].segs = expanded
							rlines[li].width *= float64(rep)
						}
					}
				}
			}
			if shrink && !wrap && hAlign != "fill" && len(rlines) > 0 {
				maxRichW, totRichH := 0.0, 0.0
				for _, rl := range rlines {
					if rl.width > maxRichW {
						maxRichW = rl.width
					}
					totRichH += rl.height
				}
				ratio := 1.0
				if maxRichW > innerW && maxRichW > 0 {
					ratio = math.Min(ratio, innerW/maxRichW)
				}
				availHChk := math.Max(layoutRect.Height()-2*padY, 1)
				if len(rlines) > 1 && totRichH > availHChk && totRichH > 0 {
					ratio = math.Min(ratio, availHChk/totRichH)
				}
				if ratio < 1.0 {
					minRatio := math.Max(1.0*scale/math.Max(fontSize, 1), 0.05)
					rlines = buildRichLines(math.Max(ratio, minRatio))
				}
			}
			totalTextH := 0.0
			for _, rl := range rlines {
				totalTextH += rl.height
			}
			effLayoutH := layoutRect.Height()
			if isSplitV && splitFullH > 0 {
				effLayoutH = splitFullH
			}
			startRelY := effLayoutH - padY - totalTextH
			extraLineGap := 0.0
			availH := effLayoutH - 2*padY
			switch vAlign {
			case "top":
				startRelY = padY
			case "center":
				startRelY = (effLayoutH - totalTextH) * 0.5
			case "justify", "distributed":
				if len(rlines) > 1 && availH > totalTextH {
					startRelY = padY
					extraLineGap = (availH - totalTextH) / float64(len(rlines)-1)
				} else if vAlign == "distributed" {
					startRelY = (effLayoutH - totalTextH) * 0.5
				} else {
					startRelY = padY
				}
			}
			if startRelY < padY*0.5 {
				startRelY = padY * 0.5
			}
			curRelY := startRelY
			for li, rl := range rlines {
				curY := layoutRect.Min.Y + curRelY
				if isSplitV {
					relMidY := curRelY + rl.height*0.5
					inTop := sl.rows[lr] == lm.origStartRow || relMidY >= splitTopOff
					inBot := sl.rows[lm.endLR] == lm.origEndRow || relMidY < splitBotOff
					if !inTop || !inBot {
						curRelY += rl.height + extraLineGap
						continue
					}
					if curY < clipRect.Min.Y+0.5 && sl.rows[lr] > lm.origStartRow {
						curY = clipRect.Min.Y + 0.5
					}
					if curY+rl.height > clipRect.Max.Y-0.5 && sl.rows[lm.endLR] < lm.origEndRow && clipRect.Height() >= rl.height+1 {
						curY = clipRect.Max.Y - rl.height - 0.5
					}
				}
				tx := xlsxAdjustTextXForCF(layoutRect, hAlign, rl.width, padX, iconOffset, indentPt, scale, db, sheetRTL)
				doStretch := (hAlign == "distributed" || (hAlign == "justify" && (li < len(rlines)-1 || justifyLastLine))) && innerW > rl.width+0.5
				spaceCount := 0
				runeCount := 0
				if doStretch {
					for _, seg := range rl.segs {
						spaceCount += strings.Count(seg.text, " ")
						runeCount += len([]rune(seg.text))
					}
				}
				extraPerSpace := 0.0
				charSpacing := 0.0
				if doStretch {
					if spaceCount > 0 {
						extraPerSpace = (innerW - rl.width) / float64(spaceCount)
					} else if runeCount > 1 {
						charSpacing = (innerW - rl.width) / float64(runeCount-1)
					} else if hAlign == "distributed" {
						tx = layoutRect.Min.X + padX + leftIconOff + indentPt + (innerW-rl.width)*0.5
					}
				}
				for si, seg := range rl.segs {
					dy := rl.ascent - seg.ascent
					if seg.vertAlign == "superscript" {
						dy -= seg.fontSize * 0.45
					} else if seg.vertAlign == "subscript" {
						dy += seg.fontSize * 0.28
					}
					if extraPerSpace > 0 && strings.ContainsRune(seg.text, ' ') {
						parts := strings.Split(seg.text, " ")
						spW := xlsxMeasureScriptText(fonts, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.fontSize, " ")
						if cellRTL {
							segRightX := tx + seg.width + extraPerSpace*float64(len(parts)-1)
							rx := segRightX
							for pi, part := range parts {
								if part != "" {
									pw := xlsxMeasureBiDiScriptText(fonts, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.fontSize, part, cellRTL)
									rx -= pw
									for _, stx := range xlsxBuildBiDiScriptTexts(fonts, rx, curY+dy, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.color, part, cellRTL) {
										stx.Underline = seg.underline
										stx.UnderlineStyle = seg.underlineStyle
										stx.Strikeout = seg.strikeout
										tagText(stx)
									}
								}
								if pi < len(parts)-1 {
									rx -= spW + extraPerSpace
								}
							}
							tx = segRightX
						} else {
							for pi, part := range parts {
								if part != "" {
									for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, curY+dy, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.color, part, cellRTL) {
										stx.Underline = seg.underline
										stx.UnderlineStyle = seg.underlineStyle
										stx.Strikeout = seg.strikeout
										tagText(stx)
									}
									tx += xlsxMeasureBiDiScriptText(fonts, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.fontSize, part, cellRTL)
								}
								if pi < len(parts)-1 {
									tx += spW + extraPerSpace
								}
							}
						}
					} else {
						segRunes := len([]rune(seg.text))
						for _, stx := range xlsxBuildBiDiScriptTexts(fonts, tx, curY+dy, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.color, seg.text, cellRTL) {
							stx.Underline = seg.underline
							stx.UnderlineStyle = seg.underlineStyle
							stx.Strikeout = seg.strikeout
							stx.CharSpacing = charSpacing
							tagText(stx)
						}
						if segRunes > 0 {
							tx += seg.width + charSpacing*float64(segRunes-1)
							if si < len(rl.segs)-1 {
								tx += charSpacing
							}
						}
					}
				}
				curRelY += rl.height + extraLineGap
			}
			scene.PopClip()
			return
		}
		drawFS := fontSize
		vaDy := 0.0
		if vertAlign == "superscript" {
			drawFS *= 0.65
			vaDy = -drawFS * 0.4
		} else if vertAlign == "subscript" {
			drawFS *= 0.65
			vaDy = drawFS * 0.25
		}
		if len(accChunks) > 0 && !wrap && !strings.ContainsRune(displayText, '\n') {
			_, _, lh := xlsxCellLineMetrics(fonts, lat, ea, bold, italic, drawFS)
			lineH := math.Max(lh, drawFS*1.15)
			effLayoutH := layoutRect.Height()
			if isSplitV && splitFullH > 0 {
				effLayoutH = splitFullH
			}
			startRelY := effLayoutH - padY - lineH
			switch vAlign {
			case "top", "justify":
				startRelY = padY
			case "center", "distributed":
				startRelY = (effLayoutH - lineH) * 0.5
			}
			if startRelY < padY*0.5 {
				startRelY = padY * 0.5
			}
			if isSplitV {
				relMidY := startRelY + lineH*0.5
				inTop := sl.rows[lr] == lm.origStartRow || relMidY >= splitTopOff
				inBot := sl.rows[lm.endLR] == lm.origEndRow || relMidY < splitBotOff
				if !inTop || !inBot {
					scene.PopClip()
					return
				}
			}
			startY := layoutRect.Min.Y + startRelY
			if isSplitV {
				if startY < clipRect.Min.Y+0.5 && sl.rows[lr] > lm.origStartRow {
					startY = clipRect.Min.Y + 0.5
				}
				if startY+lineH > clipRect.Max.Y-0.5 && sl.rows[lm.endLR] < lm.origEndRow && clipRect.Height() >= lineH+1 {
					startY = clipRect.Max.Y - lineH - 0.5
				}
			}
			textMinX := layoutRect.Min.X + padX + leftIconOff + indentPt
			textMaxX := layoutRect.Max.X - padX - rightIconOff - indentPt
			drawChunks := accChunks
			drawAccW := accTotalW
			hasFillSlot := len(accFV.fills) > 0 || (accFV.fillPos >= 0 && accFV.fillChar != 0)
			baseX := xlsxAdjustTextXForCF(layoutRect, hAlign, drawAccW, padX, iconOffset, indentPt, scale, db, sheetRTL)
			if db != nil && (baseX < textMinX-0.5 || baseX+drawAccW > textMaxX+0.5) {
				if hasFillSlot {
					fitW := textMaxX - baseX
					if baseX < textMinX {
						baseX = textMinX
						fitW = textMaxX - textMinX
					}
					reChunks, reW := xlsxApplyAccountingChunksOT(accFV, fonts, lat, ea, cs, bold, italic, drawFS, math.Max(fitW, 1), cellRTL, cellOT, cellLang)
					if baseX+reW <= textMaxX+0.5 {
						drawChunks, drawAccW = reChunks, reW
					} else {
						baseX = textMinX
						drawChunks, drawAccW = xlsxApplyAccountingChunksOT(accFV, fonts, lat, ea, cs, bold, italic, drawFS, math.Max(textMaxX-textMinX, 1), cellRTL, cellOT, cellLang)
					}
				} else {
					if baseX+drawAccW > textMaxX {
						baseX = math.Max(textMinX, textMaxX-drawAccW)
					}
					if baseX < textMinX {
						baseX = textMinX
					}
				}
			}
			for _, ck := range drawChunks {
				for _, stx := range xlsxBuildBiDiScriptTextsOT(fonts, baseX+ck.xOff, startY+vaDy, drawFS, lat, ea, cs, bold, italic, txtColor, ck.text, cellRTL, cellOT, cellLang) {
					stx.Underline = underline
					stx.UnderlineStyle = undStyle
					stx.Strikeout = strikeout
					tagText(stx)
				}
			}
			scene.PopClip()
			return
		}
		lines := xlsxWrapScriptText(fonts, lat, ea, cs, bold, italic, drawFS, displayText, innerW, wrap)
		if len(lines) == 0 {
			scene.PopClip()
			return
		}
		_, _, lh := xlsxCellLineMetrics(fonts, lat, ea, bold, italic, drawFS)
		lineH := math.Max(lh, drawFS*1.15)
		if shrink && !wrap && len(lines) > 1 {
			availHChk := math.Max(layoutRect.Height()-2*padY, 1)
			totHChk := float64(len(lines)) * lineH
			if totHChk > availHChk {
				minFS := math.Max(1.0*scale, 0.5)
				drawFS = math.Max(minFS, drawFS*(availHChk/totHChk))
				_, _, lh = xlsxCellLineMetrics(fonts, lat, ea, bold, italic, drawFS)
				lineH = math.Max(lh, drawFS*1.15)
			}
		}
		hasPhonetic := !showingFormula && !hidingZero && strings.TrimSpace(cell.Phonetic) != "" && rot == 0
		rubyFS := 0.0
		rubyH := 0.0
		if hasPhonetic {
			rubyFS = math.Max(drawFS*0.48, 3.0*scale)
			rubyH = rubyFS * 1.15
			availCellH := math.Max(layoutRect.Height()-padY, 2.0)
			if float64(len(lines))*lineH+rubyH > availCellH && float64(len(lines))*lineH+rubyH > 0 {
				fitScale := math.Max(availCellH/(float64(len(lines))*lineH+rubyH), 0.55)
				drawFS = math.Max(drawFS*fitScale, 3.5*scale)
				rubyFS = math.Max(drawFS*0.48, 2.8*scale)
				_, _, lh = xlsxCellLineMetrics(fonts, lat, ea, bold, italic, drawFS)
				lineH = math.Max(lh, drawFS*1.15)
				rubyH = rubyFS * 1.15
			}
		}
		totalTextH := float64(len(lines))*lineH + rubyH
		effLayoutH := layoutRect.Height()
		if isSplitV && splitFullH > 0 {
			effLayoutH = splitFullH
		}
		startRelY := effLayoutH - padY - totalTextH
		extraLineGap := 0.0
		availH := effLayoutH - 2*padY
		switch vAlign {
		case "top":
			startRelY = padY
		case "center":
			startRelY = (effLayoutH - totalTextH) * 0.5
		case "justify", "distributed":
			if len(lines) > 1 && availH > totalTextH {
				startRelY = padY
				extraLineGap = (availH - totalTextH) / float64(len(lines)-1)
			} else if vAlign == "distributed" {
				startRelY = (effLayoutH - totalTextH) * 0.5
			} else {
				startRelY = padY
			}
		}
		if startRelY < padY*0.5 {
			startRelY = padY * 0.5
		}
		if hasPhonetic {
			showRuby := true
			if isSplitV {
				relMidY := startRelY + rubyH*0.5
				inTop := sl.rows[lr] == lm.origStartRow || relMidY >= splitTopOff
				inBot := sl.rows[lm.endLR] == lm.origEndRow || relMidY < splitBotOff
				showRuby = inTop && inBot
			}
			if showRuby {
				firstLineW := xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, drawFS, lines[0], cellRTL, cellOT, cellLang)
				baseTX := xlsxAdjustTextXForCF(layoutRect, hAlign, firstLineW, padX, iconOffset, indentPt, scale, db, sheetRTL)
				rubyText := strings.TrimSpace(cell.Phonetic)
				rubyW := xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, false, false, rubyFS, rubyText, cellRTL, cellOT, cellLang)
				if rubyW > innerW && rubyW > 0 {
					rubyFS = math.Max(2.5*scale, rubyFS*(innerW/rubyW))
					rubyW = xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, false, false, rubyFS, rubyText, cellRTL, cellOT, cellLang)
				}
				rubyX := baseTX + (firstLineW-rubyW)*0.5
				if rubyX < layoutRect.Min.X+padX*0.5 {
					rubyX = layoutRect.Min.X + padX*0.5
				}
				rubyY := layoutRect.Min.Y + startRelY
				for _, stx := range xlsxBuildBiDiScriptTextsOT(fonts, rubyX, rubyY, rubyFS, lat, ea, cs, false, false, txtColor, rubyText, cellRTL, cellOT, cellLang) {
					tagText(stx)
				}
			}
			startRelY += rubyH
		}
		for li, ln := range lines {
			if ln == "" {
				continue
			}
			lineRelY := startRelY + float64(li)*(lineH+extraLineGap)
			ty := layoutRect.Min.Y + lineRelY + vaDy
			if isSplitV {
				relMidY := lineRelY + lineH*0.5
				inTop := sl.rows[lr] == lm.origStartRow || relMidY >= splitTopOff
				inBot := sl.rows[lm.endLR] == lm.origEndRow || relMidY < splitBotOff
				if !inTop || !inBot {
					continue
				}
				if ty < clipRect.Min.Y+0.5 && sl.rows[lr] > lm.origStartRow {
					ty = clipRect.Min.Y + 0.5
				}
				if ty+lineH > clipRect.Max.Y-0.5 && sl.rows[lm.endLR] < lm.origEndRow && clipRect.Height() >= lineH+1 {
					ty = clipRect.Max.Y - lineH - 0.5
				}
			}
			lineW := xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, drawFS, ln, cellRTL, cellOT, cellLang)
			tx := xlsxAdjustTextXForCF(layoutRect, hAlign, lineW, padX, iconOffset, indentPt, scale, db, sheetRTL)
			doStretch := (hAlign == "distributed" || (hAlign == "justify" && (li < len(lines)-1 || justifyLastLine))) && innerW > lineW+0.5
			if doStretch && strings.ContainsRune(strings.TrimSpace(ln), ' ') {
				words := strings.Fields(ln)
				if len(words) > 1 {
					wordWs := make([]float64, len(words))
					sumW := 0.0
					for wi, wd := range words {
						wordWs[wi] = xlsxMeasureBiDiScriptTextOT(fonts, lat, ea, cs, bold, italic, drawFS, wd, cellRTL, cellOT, cellLang)
						sumW += wordWs[wi]
					}
					if innerW > sumW {
						gapW := (innerW - sumW) / float64(len(words)-1)
						if cellRTL {
							wx := layoutRect.Max.X - padX - rightIconOff - indentPt
							for wi, wd := range words {
								wx -= wordWs[wi]
								for _, stx := range xlsxBuildBiDiScriptTextsOT(fonts, wx, ty, drawFS, lat, ea, cs, bold, italic, txtColor, wd, cellRTL, cellOT, cellLang) {
									stx.Underline = underline
									stx.UnderlineStyle = undStyle
									stx.Strikeout = strikeout
									tagText(stx)
								}
								wx -= gapW
							}
						} else {
							wx := layoutRect.Min.X + padX + leftIconOff + indentPt
							for wi, wd := range words {
								for _, stx := range xlsxBuildBiDiScriptTextsOT(fonts, wx, ty, drawFS, lat, ea, cs, bold, italic, txtColor, wd, cellRTL, cellOT, cellLang) {
									stx.Underline = underline
									stx.UnderlineStyle = undStyle
									stx.Strikeout = strikeout
									tagText(stx)
								}
								wx += wordWs[wi] + gapW
							}
						}
						continue
					}
				}
			}
			charSpacing := 0.0
			if doStretch {
				nRunes := len([]rune(ln))
				if nRunes > 1 {
					charSpacing = (innerW - lineW) / float64(nRunes-1)
				} else if hAlign == "distributed" {
					tx = layoutRect.Min.X + padX + leftIconOff + indentPt + (innerW-lineW)*0.5
				}
			}
			for _, stx := range xlsxBuildBiDiScriptTextsOT(fonts, tx, ty, drawFS, lat, ea, cs, bold, italic, txtColor, ln, cellRTL, cellOT, cellLang) {
				stx.Underline = underline
				stx.UnderlineStyle = undStyle
				stx.Strikeout = strikeout
				stx.CharSpacing = charSpacing
				tagText(stx)
			}
		}
		scene.PopClip()
	}
	for lr := 0; lr < nR; lr++ {
		for lc := 0; lc < nC; lc++ {
			if covered[lr*nC+lc] {
				continue
			}
			r, c := sl.rows[lr], sl.cols[lc]
			endLR, endLC := lr, lc
			isMergeContinuation := false
			lm := localMerges[xlsxMergeKey{row: lr, col: lc}]
			if lm != nil {
				r, c = lm.masterRow, lm.masterCol
				endLR, endLC = lm.endLR, lm.endLC
				isMergeContinuation = !lm.hasMaster
			}
			cell := s.Cell(r, c)
			st := s.effectiveCellStyle(r, c)
			ov := tableOverlayAt(r, c)
			cf := cfEffects[xlsxMergeKey{row: r, col: c}]
			cx0, cx1 := colBoundsX(lc, endLC)
			cellRect := gfxgo.Rect{
				Min: gfxgo.Pt(cx0, rowY[lr]),
				Max: gfxgo.Pt(cx1, rowY[endLR+1]),
			}
			hAlign := ""
			vAlign := ""
			var bgCopy *gfxgo.Color
			if cf != nil && cf.colorScaleBg != nil {
				cp := *cf.colorScaleBg
				bgCopy = &cp
			} else if cf != nil && cf.style != nil && cf.style.FillColor != nil && cf.style.FillColor.A > 0 {
				cp := *cf.style.FillColor
				bgCopy = &cp
			}
			if st != nil {
				hAlign = strings.ToLower(st.HAlign)
				vAlign = strings.ToLower(st.VAlign)
				if bgCopy == nil && st.FillColor != nil && st.FillColor.A > 0 {
					cp := *st.FillColor
					bgCopy = &cp
				}
			}
			if bgCopy == nil && ov != nil && ov.hasFill {
				cp := ov.fillColor
				bgCopy = &cp
			}
			if hAlign == "" || hAlign == "general" {
				switch cell.Type {
				case CellNumber, CellDate:
					if sheetRTL {
						hAlign = "left"
					} else {
						hAlign = "right"
					}
				case CellBool, CellError:
					hAlign = "center"
				default:
					if st != nil && st.ReadingOrder == 2 {
						hAlign = "right"
					} else if st != nil && st.ReadingOrder == 1 {
						hAlign = "left"
					} else if isRTL, hasStrong := xlsxDetectFirstStrongRTL(cell.Text); hasStrong && isRTL {
						hAlign = "right"
					} else if sheetRTL {
						hAlign = "right"
					} else {
						hAlign = "left"
					}
				}
			}
			if vAlign == "" {
				vAlign = "bottom"
			}
			semText := cell.Text
			if showFormulas && cell.Formula != "" {
				semText = "=" + cell.Formula
			} else if cell.Type == CellError {
				switch errDisplayMode {
				case "blank":
					semText = ""
				case "dash":
					semText = "--"
				case "na":
					semText = "#N/A"
				}
			} else if !showZeros && cell.Type == CellNumber {
				if rawF, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil && rawF == 0 {
					semText = ""
				}
			}
			if isMergeContinuation {
				semText = ""
			}
			var cellBorders [4]*SceneStroke
			var sideCands [4]*CellBorder
			for mc := lc; mc <= endLC; mc++ {
				sideCands[0] = xlsxPickBorder(sideCands[0], cellBorderAt(lr, mc, 0))
				sideCands[2] = xlsxPickBorder(sideCands[2], cellBorderAt(endLR, mc, 2))
			}
			for mr := lr; mr <= endLR; mr++ {
				sideCands[3] = xlsxPickBorder(sideCands[3], cellBorderAt(mr, lc, 3))
				sideCands[1] = xlsxPickBorder(sideCands[1], cellBorderAt(mr, endLC, 1))
			}
			for bi := 0; bi < 4; bi++ {
				cb := sideCands[bi]
				if cb != nil && cb.Style != "" && !strings.EqualFold(cb.Style, "none") {
					wPt, dash, _ := xlsxBorderStrokeSpec(cb.Style, scale)
					if wPt > 0 {
						clr := gfxgo.Black
						if cb.Color != nil {
							clr = *cb.Color
						}
						if bw {
							clr = gfxgo.Black
						}
						cellBorders[bi] = &SceneStroke{
							Paint: SolidScenePaint(clr),
							Width: wPt,
							Dash:  dash,
						}
					}
				}
			}
			isHdr := lr < sl.repRowCount
			if !isHdr {
				for ti := range s.Tables {
					tbl := &s.Tables[ti]
					if tbl.HeaderRowCount > 0 && r >= tbl.Ref.StartRow && r < tbl.Ref.StartRow+tbl.HeaderRowCount && c >= tbl.Ref.StartCol && c <= tbl.Ref.EndCol {
						isHdr = true
						break
					}
				}
			}
			tableCells = append(tableCells, SceneTableCell{
				Row:        lr,
				Col:        lc,
				RowSpan:    endLR - lr + 1,
				ColSpan:    endLC - lc + 1,
				Bounds:     cellRect,
				Text:       semText,
				Align:      hAlign,
				VAlign:     vAlign,
				Background: bgCopy,
				Borders:    cellBorders,
				IsHeader:   isHdr,
			})
			if cell.LinkURI != "" || cell.LinkLocation != "" {
				slk := SceneLink{Bounds: cellRect, URI: cell.LinkURI, TargetPage: -1}
				if cell.LinkLocation != "" {
					locStr := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(cell.LinkLocation), "#"))
					targetSI := sheetIdx
					cellRefPart := locStr
					if bang := strings.LastIndexByte(locStr, '!'); bang > 0 {
						targetName := xlsxUnquoteSheetName(locStr[:bang])
						cellRefPart = locStr[bang+1:]
						targetSI = -1
						for si, ash := range allSheets {
							if ash != nil && strings.EqualFold(ash.Name, targetName) {
								targetSI = si
								break
							}
						}
					} else if _, _, okC := xlsxParseCellRef(locStr); !okC {
						if _, okR := xlsxParseRangeRef(locStr); !okR {
							for _, dn := range definedNames {
								if strings.EqualFold(strings.TrimSpace(dn.Name), locStr) && dn.Formula != "" {
									df := strings.TrimPrefix(strings.TrimSpace(dn.Formula), "=")
									if b := strings.LastIndexByte(df, '!'); b > 0 {
										tn := xlsxUnquoteSheetName(df[:b])
										cellRefPart = df[b+1:]
										for si, ash := range allSheets {
											if ash != nil && strings.EqualFold(ash.Name, tn) {
												targetSI = si
												break
											}
										}
									}
									break
								}
							}
						}
					}
					if targetSI >= 0 {
						if spg, ok := sheetStart[targetSI]; ok {
							slk.TargetPage = spg
							tr, tc, hasCoord := xlsxParseCellRef(cellRefPart)
							if !hasCoord {
								if rng, rok := xlsxParseRangeRef(cellRefPart); rok {
									tr, tc, hasCoord = rng.StartRow, rng.StartCol, true
								}
							}
							if hasCoord && allLayouts != nil {
								if tLay := allLayouts[targetSI]; tLay != nil {
									for sIdx, tsl := range tLay.slices {
										if tsl.isChartPage || tsl.isCommentPage {
											continue
										}
										if tr >= tsl.bodyStartR && tr <= tsl.bodyEndR && tc >= tsl.bodyStartC && tc <= tsl.bodyEndC {
											slk.TargetPage = spg + sIdx
											break
										}
									}
								}
							}
						}
					}
				}
				scene.Links = append(scene.Links, slk)
			}
			if _, hasComment := commentMap[xlsxMergeKey{row: r, col: c}]; hasComment && !isMergeContinuation && !draft && (strings.EqualFold(ps.CellComments, "asDisplayed") || strings.EqualFold(ps.CellComments, "atEnd")) {
				tri := math.Min(4.5*scale, math.Min(cellRect.Width()*0.35, cellRect.Height()*0.4))
				var tpb gfxgo.PathBuilder
				if sheetRTL {
					tpb.MoveTo(gfxgo.Pt(cellRect.Min.X, cellRect.Min.Y))
					tpb.LineTo(gfxgo.Pt(cellRect.Min.X+tri, cellRect.Min.Y))
					tpb.LineTo(gfxgo.Pt(cellRect.Min.X, cellRect.Min.Y+tri))
				} else {
					tpb.MoveTo(gfxgo.Pt(cellRect.Max.X-tri, cellRect.Min.Y))
					tpb.LineTo(gfxgo.Pt(cellRect.Max.X, cellRect.Min.Y))
					tpb.LineTo(gfxgo.Pt(cellRect.Max.X, cellRect.Min.Y+tri))
				}
				tpb.Close()
				mClr := xlsxCommentMarkerClr
				if bw {
					mClr = gfxgo.Black
				}
				scene.AddPath(&ScenePath{Path: tpb.Build(), Fill: SolidScenePaint(mClr), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			}
			iconOffset := 0.0
			expandIndentPt := 0.0
			if ov != nil && ov.expandIcon != 0 && !isMergeContinuation && !draft {
				if st != nil && st.Indent > 0 && hAlign != "center" && hAlign != "centercontinuous" {
					eLat, _, _ := xlsxResolveCellFont(st.FontFamily, st.FontScheme, theme)
					eFS := xlsxDefaultFontSizePt * scale
					if st.FontSize > 0 {
						eFS = st.FontSize * scale
					}
					eUnit := math.Max(eFS*0.85, fonts.measureText(eLat, st.Bold, st.Italic, eFS, "   "))
					expandIndentPt = float64(st.Indent) * eUnit
				}
				boxSz := math.Min(math.Max(6.5*scale, 4.5), math.Min(cellRect.Height()-3*scale, 8.5*scale))
				if boxSz >= 3.5 {
					bx := cellRect.Min.X + xlsxCellPadXPt*scale + expandIndentPt
					if sheetRTL {
						bx = cellRect.Max.X - xlsxCellPadXPt*scale - expandIndentPt - boxSz
					}
					by := cellRect.Min.Y + (cellRect.Height()-boxSz)*0.5
					var epb gfxgo.PathBuilder
					epb.AddRect(gfxgo.RectXYWH(bx, by, boxSz, boxSz))
					scene.AddPath(&ScenePath{
						Path:     epb.Build(),
						Fill:     SolidScenePaint(gfxgo.White),
						Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x59, 0x59, 0x59)), Width: math.Max(0.55*scale, 0.35)},
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					})
					var spb gfxgo.PathBuilder
					spb.MoveTo(gfxgo.Pt(bx+boxSz*0.22, by+boxSz*0.5))
					spb.LineTo(gfxgo.Pt(bx+boxSz*0.78, by+boxSz*0.5))
					if ov.expandIcon == 2 {
						spb.MoveTo(gfxgo.Pt(bx+boxSz*0.5, by+boxSz*0.22))
						spb.LineTo(gfxgo.Pt(bx+boxSz*0.5, by+boxSz*0.78))
					}
					scene.AddPath(&ScenePath{
						Path:    spb.Build(),
						Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: math.Max(0.75*scale, 0.45)},
						Matrix:  gfxgo.Identity(),
						Opacity: 1,
					})
					iconOffset += boxSz + 3.0*scale
				}
			}
			if cf != nil && cf.iconSet != nil && !isMergeContinuation && !draft {
				iconSz, icOff := xlsxCFIconOffset(cellRect, true, scale)
				iconX := cellRect.Min.X + xlsxCellPadXPt*scale + expandIndentPt + iconOffset
				if sheetRTL {
					iconX = cellRect.Max.X - xlsxCellPadXPt*scale - expandIndentPt - iconOffset - iconSz
				}
				iconRect := gfxgo.RectXYWH(iconX, cellRect.Min.Y+(cellRect.Height()-iconSz)*0.5, iconSz, iconSz)
				xlsxDrawCFIcon(scene, iconRect, cf.iconSet, bw)
				iconOffset += icOff
			}
			if cf != nil && cf.hideValue {
				continue
			}
			if cell.Image != nil && len(cell.Image.Data) > 0 {
				if draft {
					continue
				}
				imgFullRect := adjustSplitRect(lr, lc, fullMergeRect(lr, lc, lm, cellRect))
				imgPad := 2.0 * scale
				availBox := gfxgo.Rect{
					Min: gfxgo.Pt(imgFullRect.Min.X+imgPad, imgFullRect.Min.Y+imgPad),
					Max: gfxgo.Pt(imgFullRect.Max.X-imgPad, imgFullRect.Max.Y-imgPad),
				}
				if availBox.Width() > 1 && availBox.Height() > 1 {
					dst := availBox
					switch cell.Image.Sizing {
					case 1:
						dst = availBox
					case 2:
						if icfg, _, derr := baseimg.DecodeConfig(cell.Image.Data); derr == nil && icfg.Width > 0 && icfg.Height > 0 {
							dw := float64(icfg.Width) * 72.0 / 96.0 * scale
							dh := float64(icfg.Height) * 72.0 / 96.0 * scale
							dst = gfxgo.RectXYWH(availBox.Min.X, availBox.Min.Y, dw, dh)
						}
					case 3:
						dw, dh := availBox.Width(), availBox.Height()
						if cell.Image.Width > 0 {
							dw = cell.Image.Width * 72.0 / 96.0 * scale
						}
						if cell.Image.Height > 0 {
							dh = cell.Image.Height * 72.0 / 96.0 * scale
						}
						dst = gfxgo.RectXYWH(availBox.Min.X, availBox.Min.Y, dw, dh)
					default:
						if icfg, _, derr := baseimg.DecodeConfig(cell.Image.Data); derr == nil && icfg.Width > 0 && icfg.Height > 0 {
							sRatio := math.Min(availBox.Width()/float64(icfg.Width), availBox.Height()/float64(icfg.Height))
							dw := float64(icfg.Width) * sRatio
							dh := float64(icfg.Height) * sRatio
							dst = gfxgo.RectXYWH(availBox.Min.X+(availBox.Width()-dw)*0.5, availBox.Min.Y+(availBox.Height()-dh)*0.5, dw, dh)
						}
					}
					if dst.Max.X > cellRect.Min.X && dst.Min.X < cellRect.Max.X && dst.Max.Y > cellRect.Min.Y && dst.Min.Y < cellRect.Max.Y {
						var cpb gfxgo.PathBuilder
						cpb.AddRect(cellRect)
						scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
						scene.AddImage(&SceneImage{
							Data:         cell.Image.Data,
							Format:       cell.Image.Format,
							Bounds:       dst,
							Matrix:       gfxgo.Identity(),
							Opacity:      1,
							ImageEffects: xlsxMakeImageEffects(bw, false, 0, false, 0, false),
						})
						scene.PopClip()
					}
				}
				continue
			}
			if cell.IsCheckbox {
				if draft {
					continue
				}
				cbFullRect := adjustSplitRect(lr, lc, fullMergeRect(lr, lc, lm, cellRect))
				boxSz := math.Min(math.Min(cbFullRect.Width(), cbFullRect.Height())-4*scale, 10*scale)
				if boxSz >= 3 {
					bx := cbFullRect.Min.X + (cbFullRect.Width()-boxSz)*0.5
					by := cbFullRect.Min.Y + (cbFullRect.Height()-boxSz)*0.5
					if bx+boxSz > cellRect.Min.X && bx < cellRect.Max.X && by+boxSz > cellRect.Min.Y && by < cellRect.Max.Y {
						var cbClipPB gfxgo.PathBuilder
						cbClipPB.AddRect(cellRect)
						scene.PushClip(&SceneClip{Path: cbClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
						checked := parseXMLBoolAttr(strings.TrimSpace(cell.Raw)) || strings.EqualFold(strings.TrimSpace(cell.Text), "true")
						boxClr := rgb8Color(0x44, 0x72, 0xC4)
						if bw {
							boxClr = gfxgo.Black
						}
						var bpb gfxgo.PathBuilder
						bpb.AddRect(gfxgo.RectXYWH(bx, by, boxSz, boxSz))
						if checked {
							scene.AddPath(&ScenePath{
								Path:     bpb.Build(),
								Fill:     SolidScenePaint(boxClr),
								FillRule: gfxgo.FillNonZero,
								Stroke:   &SceneStroke{Paint: SolidScenePaint(boxClr), Width: math.Max(0.75*scale, 0.5)},
								Matrix:   gfxgo.Identity(),
								Opacity:  1,
							})
							var cpb gfxgo.PathBuilder
							cpb.MoveTo(gfxgo.Pt(bx+boxSz*0.2, by+boxSz*0.52))
							cpb.LineTo(gfxgo.Pt(bx+boxSz*0.42, by+boxSz*0.76))
							cpb.LineTo(gfxgo.Pt(bx+boxSz*0.82, by+boxSz*0.24))
							scene.AddPath(&ScenePath{
								Path:    cpb.Build(),
								Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: math.Max(1.2*scale, 0.7), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
								Matrix:  gfxgo.Identity(),
								Opacity: 1,
							})
						} else {
							scene.AddPath(&ScenePath{
								Path:    bpb.Build(),
								Fill:    SolidScenePaint(gfxgo.White),
								Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x66, 0x66, 0x66)), Width: math.Max(0.75*scale, 0.5)},
								Matrix:  gfxgo.Identity(),
								Opacity: 1,
							})
						}
						scene.PopClip()
					}
				}
				continue
			}
			if cell.Text == "" && len(cell.RichText) == 0 && !(showFormulas && cell.Formula != "") {
				continue
			}
			layoutRect := adjustSplitRect(lr, lc, fullMergeRect(lr, lc, lm, cellRect))
			clipRect := cellRect
			if (hAlign == "centercontinuous" || hAlign == "fill") && lm == nil {
				ccEndCol := c
				extraAfterPage := 0.0
				visEndLC := lc
				for nc := c + 1; nc <= am.maxCol; nc++ {
					if _, inM := mergeCoverMap[xlsxMergeKey{row: r, col: nc}]; inM {
						break
					}
					nextCell := s.Cell(r, nc)
					if nextCell.Text != "" || len(nextCell.RichText) > 0 {
						break
					}
					nst := s.effectiveCellStyle(r, nc)
					if nst == nil || !strings.EqualFold(nst.HAlign, hAlign) {
						break
					}
					ccEndCol = nc
					if nc <= sl.bodyEndC && visEndLC+1 < nC && sl.cols[visEndLC+1] == nc {
						visEndLC++
					} else if nc > sl.bodyEndC {
						extraAfterPage += colWLookup(nc) * scale
					}
				}
				if ccEndCol > c {
					vc0, vc1 := colBoundsX(lc, visEndLC)
					clipRect = gfxgo.Rect{Min: gfxgo.Pt(vc0, rowY[lr]), Max: gfxgo.Pt(vc1, rowY[lr+1])}
					layoutRect = clipRect
					if extraAfterPage > 0 {
						if !sheetRTL {
							layoutRect.Max.X += extraAfterPage
						} else {
							layoutRect.Min.X -= extraAfterPage
						}
					}
				}
			}
			renderCellTextAt(r, c, lr, lc, layoutRect, clipRect, cell, st, ov, cf, lm, iconOffset, !isMergeContinuation)
		}
	}
	if sl.bodyStartC > am.minCol && sl.repColCount < nC {
		for lr := 0; lr < nR; lr++ {
			r := sl.rows[lr]
			firstBodyLC := sl.repColCount
			firstCell := s.Cell(r, sl.cols[firstBodyLC])
			firstSt := s.effectiveCellStyle(r, sl.cols[firstBodyLC])
			if firstCell.Text == "" && len(firstCell.RichText) == 0 && firstSt != nil && (strings.EqualFold(firstSt.HAlign, "centerContinuous") || strings.EqualFold(firstSt.HAlign, "fill")) && cellOwner[lr*nC+firstBodyLC] == nil {
				matchAlign := strings.ToLower(firstSt.HAlign)
				visEndLC := firstBodyLC
				extraAfterPage := 0.0
				for nc := sl.bodyStartC + 1; nc <= am.maxCol; nc++ {
					if _, inM := mergeCoverMap[xlsxMergeKey{row: r, col: nc}]; inM {
						break
					}
					ncell := s.Cell(r, nc)
					if ncell.Text != "" || len(ncell.RichText) > 0 {
						break
					}
					nst := s.effectiveCellStyle(r, nc)
					if nst == nil || !strings.EqualFold(nst.HAlign, matchAlign) {
						break
					}
					if nc <= sl.bodyEndC && visEndLC+1 < nC && sl.cols[visEndLC+1] == nc {
						visEndLC++
					} else if nc > sl.bodyEndC {
						extraAfterPage += colWLookup(nc) * scale
					}
				}
				distBefore := 0.0
				for sc := sl.bodyStartC - 1; sc >= am.minCol; sc-- {
					if _, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM {
						break
					}
					sst := s.effectiveCellStyle(r, sc)
					if sst == nil || !strings.EqualFold(sst.HAlign, matchAlign) {
						break
					}
					distBefore += colWLookup(sc) * scale
					scell := s.Cell(r, sc)
					if scell.Text != "" || len(scell.RichText) > 0 {
						vc0, vc1 := colBoundsX(firstBodyLC, visEndLC)
						contClip := gfxgo.Rect{Min: gfxgo.Pt(vc0, rowY[lr]), Max: gfxgo.Pt(vc1, rowY[lr+1])}
						fullLayout := contClip
						if !sheetRTL {
							fullLayout.Min.X -= distBefore
							fullLayout.Max.X += extraAfterPage
						} else {
							fullLayout.Max.X += distBefore
							fullLayout.Min.X -= extraAfterPage
						}
						renderCellTextAt(r, sc, lr, firstBodyLC, fullLayout, contClip, scell, sst, tableOverlayAt(r, sc), cfEffects[xlsxMergeKey{row: r, col: sc}], nil, 0, false)
						break
					}
				}
			}
			endBlankLC := sl.repColCount - 1
			for nc := sl.repColCount; nc < nC; nc++ {
				if covered[lr*nC+nc] || cellOwner[lr*nC+nc] != nil {
					break
				}
				ncell := s.Cell(r, sl.cols[nc])
				if ncell.Type != CellEmpty || ncell.Text != "" || len(ncell.RichText) > 0 || ncell.Formula != "" || ncell.Image != nil || ncell.IsCheckbox {
					break
				}
				endBlankLC = nc
			}
			if endBlankLC < sl.repColCount {
				continue
			}
			distToPage := 0.0
			for sc := sl.bodyStartC - 1; sc >= am.minCol; sc-- {
				cw := colWLookup(sc) * scale
				distToPage += cw
				if m, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM && (m.StartRow != r || m.StartCol != sc) {
					if m.StartRow != r {
						break
					}
					continue
				}
				scell := s.Cell(r, sc)
				if scell.Image != nil || scell.IsCheckbox {
					break
				}
				scShowFormula := showFormulas && scell.Formula != ""
				if scell.Text == "" && len(scell.RichText) == 0 && !scShowFormula {
					if scell.Formula != "" {
						break
					}
					continue
				}
				sst := s.effectiveCellStyle(r, sc)
				if (sst != nil && (sst.WrapText || sst.ShrinkToFit || sst.TextRotation != 0)) || (!scShowFormula && (scell.Type == CellNumber || scell.Type == CellDate || scell.Type == CellBool || scell.Type == CellError)) {
					break
				}
				disp := scell.Text
				if scShowFormula {
					disp = "=" + scell.Formula
				}
				scRTL := sheetRTL
				if sst != nil && sst.ReadingOrder == 2 {
					scRTL = true
				} else if sst != nil && sst.ReadingOrder == 1 {
					scRTL = false
				} else if isRTL, hasStrong := xlsxDetectFirstStrongRTL(disp); hasStrong {
					scRTL = isRTL
				}
				shAlign := "left"
				if sst != nil && sst.HAlign != "" && !strings.EqualFold(sst.HAlign, "general") {
					shAlign = strings.ToLower(sst.HAlign)
				} else if scRTL {
					shAlign = "right"
				}
				wantAlign := "left"
				if sheetRTL {
					wantAlign = "right"
				}
				if shAlign != wantAlign && shAlign != "center" {
					break
				}
				srcW := cw
				if m, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM && m.StartRow == r && m.StartCol == sc {
					srcW = 0
					for mc := m.StartCol; mc <= m.EndCol && mc <= am.maxCol; mc++ {
						if mc >= am.minCol {
							srcW += colWLookup(mc) * scale
						}
					}
				}
				vc0, vc1 := colBoundsX(sl.repColCount, endBlankLC)
				contClip := gfxgo.Rect{Min: gfxgo.Pt(vc0, rowY[lr]), Max: gfxgo.Pt(vc1, rowY[lr+1])}
				var srcRect gfxgo.Rect
				if !sheetRTL {
					bodyColX0 := colX[sl.repColCount]
					srcRect = gfxgo.Rect{Min: gfxgo.Pt(bodyColX0-distToPage, rowY[lr]), Max: gfxgo.Pt(bodyColX0-distToPage+srcW, rowY[lr+1])}
				} else {
					bodyColRight := colX[sl.repColCount]
					srcRect = gfxgo.Rect{Min: gfxgo.Pt(bodyColRight+distToPage-srcW, rowY[lr]), Max: gfxgo.Pt(bodyColRight+distToPage, rowY[lr+1])}
				}
				renderCellTextAt(r, sc, lr, sl.repColCount, srcRect, contClip, scell, sst, tableOverlayAt(r, sc), cfEffects[xlsxMergeKey{row: r, col: sc}], nil, 0, false)
				break
			}
		}
	}
	if sl.bodyEndC < am.maxCol && sl.repColCount < nC {
		for lr := 0; lr < nR; lr++ {
			r := sl.rows[lr]
			startBlankLC := nC
			for nc := nC - 1; nc >= sl.repColCount; nc-- {
				if covered[lr*nC+nc] || cellOwner[lr*nC+nc] != nil {
					break
				}
				ncell := s.Cell(r, sl.cols[nc])
				if ncell.Type != CellEmpty || ncell.Text != "" || len(ncell.RichText) > 0 || ncell.Formula != "" || ncell.Image != nil || ncell.IsCheckbox {
					break
				}
				startBlankLC = nc
			}
			if startBlankLC >= nC {
				continue
			}
			distFromPage := 0.0
			for sc := sl.bodyEndC + 1; sc <= am.maxCol; sc++ {
				cw := colWLookup(sc) * scale
				if m, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM && (m.StartRow != r || m.StartCol != sc) {
					break
				}
				scell := s.Cell(r, sc)
				if scell.Image != nil || scell.IsCheckbox {
					break
				}
				scShowFormula := showFormulas && scell.Formula != ""
				if scell.Text == "" && len(scell.RichText) == 0 && !scShowFormula {
					if scell.Formula != "" {
						break
					}
					distFromPage += cw
					continue
				}
				sst := s.effectiveCellStyle(r, sc)
				if (sst != nil && (sst.WrapText || sst.ShrinkToFit || sst.TextRotation != 0)) || (!scShowFormula && (scell.Type == CellNumber || scell.Type == CellDate || scell.Type == CellBool || scell.Type == CellError)) {
					break
				}
				disp := scell.Text
				if scShowFormula {
					disp = "=" + scell.Formula
				}
				scRTL := sheetRTL
				if sst != nil && sst.ReadingOrder == 2 {
					scRTL = true
				} else if sst != nil && sst.ReadingOrder == 1 {
					scRTL = false
				} else if isRTL, hasStrong := xlsxDetectFirstStrongRTL(disp); hasStrong {
					scRTL = isRTL
				}
				shAlign := "left"
				if sst != nil && sst.HAlign != "" && !strings.EqualFold(sst.HAlign, "general") {
					shAlign = strings.ToLower(sst.HAlign)
				} else if scRTL {
					shAlign = "right"
				}
				wantAlign := "right"
				if sheetRTL {
					wantAlign = "left"
				}
				if shAlign != wantAlign && shAlign != "center" {
					break
				}
				srcW := cw
				if m, inM := mergeCoverMap[xlsxMergeKey{row: r, col: sc}]; inM && m.StartRow == r && m.StartCol == sc {
					srcW = 0
					for mc := m.StartCol; mc <= m.EndCol && mc <= am.maxCol; mc++ {
						if mc >= am.minCol {
							srcW += colWLookup(mc) * scale
						}
					}
				}
				vc0, vc1 := colBoundsX(startBlankLC, nC-1)
				contClip := gfxgo.Rect{Min: gfxgo.Pt(vc0, rowY[lr]), Max: gfxgo.Pt(vc1, rowY[lr+1])}
				var srcRect gfxgo.Rect
				if !sheetRTL {
					bodyColX1 := colX[nC]
					srcRect = gfxgo.Rect{Min: gfxgo.Pt(bodyColX1+distFromPage, rowY[lr]), Max: gfxgo.Pt(bodyColX1+distFromPage+srcW, rowY[lr+1])}
				} else {
					bodyColLeft := colX[nC]
					srcRect = gfxgo.Rect{Min: gfxgo.Pt(bodyColLeft-distFromPage-srcW, rowY[lr]), Max: gfxgo.Pt(bodyColLeft-distFromPage, rowY[lr+1])}
				}
				renderCellTextAt(r, sc, lr, nC-1, srcRect, contClip, scell, sst, tableOverlayAt(r, sc), cfEffects[xlsxMergeKey{row: r, col: sc}], nil, 0, false)
				break
			}
		}
	}
	if layOpts.showAutoFilterArrows != nil && *layOpts.showAutoFilterArrows && !draft {
		xlsxDrawAutoFilterArrows(scene, s, sl, colX, rowY, sheetRTL, scale, bw)
	}
	bodyColOffX := 0.0
	if sl.repColCount > 0 {
		bodyColOffX = math.Abs(colX[sl.repColCount] - colX[0])
	}
	bodyRowOffY := 0.0
	if sl.repRowCount > 0 {
		bodyRowOffY = rowY[sl.repRowCount] - rowY[0]
	}
	origX0 := am.colOffsets[sl.bodyStartC-am.minCol]
	origX1 := am.colOffsets[sl.bodyEndC-am.minCol+1]
	if sl.colFullW > 0 && sl.repColCount < len(sl.colWidths) && scale > 0 {
		origX0 += sl.colSubOff / scale
		origX1 = origX0 + sl.colWidths[sl.repColCount]/scale
	}
	origY0 := am.rowOffsets[sl.bodyStartR-am.minRow]
	origY1 := am.rowOffsets[sl.bodyEndR-am.minRow+1]
	if sl.rowFullH > 0 && sl.repRowCount < len(sl.rowHeights) && scale > 0 {
		origY0 += sl.rowSubOff / scale
		origY1 = origY0 + sl.rowHeights[sl.repRowCount]/scale
	}
	areaOriginX := 0.0
	for cc := 0; cc < am.minCol; cc++ {
		areaOriginX += colWLookup(cc)
	}
	areaOriginY := 0.0
	for rr := 0; rr < am.minRow; rr++ {
		areaOriginY += rowHLookup(rr)
	}
	showPaneLines := false
	if layOpts.showPaneLines != nil {
		showPaneLines = *layOpts.showPaneLines
	}
	if showPaneLines && s.Pane != nil && !draft {
		paneState := strings.ToLower(strings.TrimSpace(s.Pane.State))
		isFrozen := paneState == "frozen" || paneState == "frozensplit"
		paneClr := rgb8Color(0x59, 0x59, 0x59)
		if bw {
			paneClr = gfxgo.Black
		}
		if isFrozen {
			var pPB gfxgo.PathBuilder
			freezeRow := int(math.Round(s.Pane.YSplit))
			freezeCol := int(math.Round(s.Pane.XSplit))
			if s.Pane.TopLeftCell != "" {
				if tr, tc, ok := xlsxParseCellRef(s.Pane.TopLeftCell); ok {
					if freezeRow > 0 && tr > freezeRow {
						freezeRow = tr
					}
					if freezeCol > 0 && tc > freezeCol {
						freezeCol = tc
					}
				}
			}
			if freezeRow > 0 {
				drawn := false
				for lr := 0; lr < nR; lr++ {
					if sl.rows[lr] >= freezeRow {
						if lr > 0 || sl.rows[0] == freezeRow {
							pPB.MoveTo(gfxgo.Pt(gridMinX, rowY[lr]))
							pPB.LineTo(gfxgo.Pt(gridMaxX, rowY[lr]))
							drawn = true
						}
						break
					}
				}
				if !drawn {
					for lr := nR - 1; lr >= 0; lr-- {
						if sl.rows[lr] < freezeRow && sl.rows[lr] == freezeRow-1 {
							pPB.MoveTo(gfxgo.Pt(gridMinX, rowY[lr+1]))
							pPB.LineTo(gfxgo.Pt(gridMaxX, rowY[lr+1]))
							break
						}
					}
				}
			}
			if freezeCol > 0 {
				drawn := false
				for lc := 0; lc < nC; lc++ {
					if sl.cols[lc] >= freezeCol {
						if lc > 0 || sl.cols[0] == freezeCol {
							lx := colX[lc]
							pPB.MoveTo(gfxgo.Pt(lx, rowY[0]))
							pPB.LineTo(gfxgo.Pt(lx, rowY[nR]))
							drawn = true
						}
						break
					}
				}
				if !drawn {
					for lc := nC - 1; lc >= 0; lc-- {
						if sl.cols[lc] < freezeCol && sl.cols[lc] == freezeCol-1 {
							lx := colX[lc+1]
							pPB.MoveTo(gfxgo.Pt(lx, rowY[0]))
							pPB.LineTo(gfxgo.Pt(lx, rowY[nR]))
							break
						}
					}
				}
			}
			if pp := pPB.Build(); !pp.Empty() {
				scene.AddPath(&ScenePath{
					Path:    pp,
					Stroke:  &SceneStroke{Paint: SolidScenePaint(paneClr), Width: math.Max(1.0*scale, 0.7)},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				})
			}
		} else {
			barW := math.Max(3.0*scale, 1.8)
			barFill := rgb8Color(0xD9, 0xD9, 0xD9)
			if bw {
				barFill = gfxgo.White
			}
			if s.Pane.YSplit > 0 {
				absY := s.Pane.YSplit / twipsPerPt
				relY := absY - areaOriginY - origY0
				if relY > 0 && relY < origY1-origY0 {
					sy := gridY0 + bodyRowOffY + relY*scale
					var spPB gfxgo.PathBuilder
					spPB.AddRect(gfxgo.RectXYWH(gridMinX, sy-barW*0.5, totalGridW, barW))
					scene.AddPath(&ScenePath{
						Path:     spPB.Build(),
						Fill:     SolidScenePaint(barFill),
						Stroke:   &SceneStroke{Paint: SolidScenePaint(paneClr), Width: math.Max(0.5*scale, 0.35)},
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					})
				}
			}
			if s.Pane.XSplit > 0 {
				absX := s.Pane.XSplit / twipsPerPt
				relX := absX - areaOriginX - origX0
				if relX > 0 && relX < origX1-origX0 {
					sx := gridX0 + bodyColOffX + relX*scale
					if sheetRTL {
						sx = colX[sl.repColCount] - relX*scale
					}
					var spPB gfxgo.PathBuilder
					spPB.AddRect(gfxgo.RectXYWH(sx-barW*0.5, rowY[0], barW, totalGridH))
					scene.AddPath(&ScenePath{
						Path:     spPB.Build(),
						Fill:     SolidScenePaint(barFill),
						Stroke:   &SceneStroke{Paint: SolidScenePaint(paneClr), Width: math.Max(0.5*scale, 0.35)},
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					})
				}
			}
		}
	}
	tblStartR, tblStartC := sl.bodyStartR, sl.bodyStartC
	if len(sl.rows) > 0 {
		tblStartR = sl.rows[0]
	}
	if len(sl.cols) > 0 {
		tblStartC = sl.cols[0]
	}
	scene.Tables = append(scene.Tables, SceneTable{
		ID:         tableID,
		SheetName:  s.Name,
		StartRow:   tblStartR,
		StartCol:   tblStartC,
		Bounds:     gfxgo.Rect{Min: gfxgo.Pt(gridMinX, rowY[0]), Max: gfxgo.Pt(gridMaxX, rowY[nR])},
		Rows:       nR,
		Cols:       nC,
		ColWidths:  append([]float64(nil), sl.colWidths...),
		RowHeights: append([]float64(nil), sl.rowHeights...),
		Cells:      tableCells,
	})
	pageOrigRect := gfxgo.Rect{Min: gfxgo.Pt(origX0, origY0), Max: gfxgo.Pt(origX1, origY1)}
	var bodyPageRect gfxgo.Rect
	if !sheetRTL {
		bodyPageRect = gfxgo.Rect{Min: gfxgo.Pt(gridX0+bodyColOffX, gridY0+bodyRowOffY), Max: gfxgo.Pt(colX[nC], rowY[nR])}
	} else {
		bodyPageRect = gfxgo.Rect{Min: gfxgo.Pt(colX[nC], gridY0+bodyRowOffY), Max: gfxgo.Pt(colX[sl.repColCount], rowY[nR])}
	}
	mapBodyRect := func(r gfxgo.Rect) gfxgo.Rect {
		y0 := gridY0 + bodyRowOffY + (r.Min.Y-origY0)*scale
		y1 := gridY0 + bodyRowOffY + (r.Max.Y-origY0)*scale
		if !sheetRTL {
			x0 := gridX0 + bodyColOffX + (r.Min.X-origX0)*scale
			x1 := gridX0 + bodyColOffX + (r.Max.X-origX0)*scale
			return gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
		}
		bodyRight := colX[sl.repColCount]
		x1 := bodyRight - (r.Min.X-origX0)*scale
		x0 := bodyRight - (r.Max.X-origX0)*scale
		return gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
	}
	forceShowComments := layOpts.showComments != nil && *layOpts.showComments
	if !draft && strings.EqualFold(ps.CellComments, "asDisplayed") && len(s.Comments) > 0 {
		rowToLocal := make(map[int]int, nR)
		for lr, r := range sl.rows {
			rowToLocal[r] = lr
		}
		colToLocal := make(map[int]int, nC)
		for lc, c := range sl.cols {
			colToLocal[c] = lc
		}
		var commentKeys []xlsxMergeKey
		seenKey := make(map[xlsxMergeKey]bool, len(commentsByCell))
		for _, cm := range s.Comments {
			if cm.Threaded {
				continue
			}
			k := xlsxMergeKey{row: cm.Row, col: cm.Col}
			if !seenKey[k] {
				seenKey[k] = true
				commentKeys = append(commentKeys, k)
			}
		}
		for _, k := range commentKeys {
			var list []SheetComment
			for _, item := range commentsByCell[k] {
				if !item.Threaded {
					list = append(list, item)
				}
			}
			if len(list) == 0 {
				continue
			}
			cm := list[0]
			if !forceShowComments && cm.Visible != nil && !*cm.Visible {
				continue
			}
			hasContent := cm.Text != "" || len(cm.RichText) > 0 || len(list) > 1
			if !hasContent {
				continue
			}
			lr, hasLR := rowToLocal[cm.Row]
			lc, hasLC := colToLocal[cm.Col]
			var noteRect gfxgo.Rect
			needSliceClip := false
			if cm.HasAnchor {
				cOrig := xlsxAnchorRect(cm.FromCol, cm.FromRow, cm.FromColOff, cm.FromRowOff, cm.ToCol, cm.ToRow, cm.ToColOff, cm.ToRowOff, 0, 0, false, am.colOffsets, am.rowOffsets, am.minCol, am.minRow, colWLookup, rowHLookup)
				if cOrig.Max.X <= pageOrigRect.Min.X || cOrig.Min.X >= pageOrigRect.Max.X || cOrig.Max.Y <= pageOrigRect.Min.Y || cOrig.Min.Y >= pageOrigRect.Max.Y {
					continue
				}
				noteRect = mapBodyRect(cOrig)
				if noteRect.Width() < 24*scale {
					noteRect.Max.X = noteRect.Min.X + 96*scale
				}
				if noteRect.Height() < 16*scale {
					noteRect.Max.Y = noteRect.Min.Y + 42*scale
				}
				needSliceClip = cOrig.Min.X < pageOrigRect.Min.X || cOrig.Max.X > pageOrigRect.Max.X || cOrig.Min.Y < pageOrigRect.Min.Y || cOrig.Max.Y > pageOrigRect.Max.Y
			} else {
				if !hasLR || !hasLC {
					continue
				}
				cx0, cx1 := colBoundsX(lc, lc)
				var bx float64
				if sheetRTL {
					bx = math.Max(layout.marginL, cx0-104*scale)
				} else {
					bx = math.Min(cx1+8*scale, layout.pageW-layout.marginR-96*scale)
				}
				by := math.Max(layout.marginT, rowY[lr]-6*scale)
				noteH := math.Max(42*scale, float64(len(list))*24*scale)
				noteRect = gfxgo.RectXYWH(bx, by, 96*scale, noteH)
			}
			if needSliceClip {
				var sClipPB gfxgo.PathBuilder
				sClipPB.AddRect(bodyPageRect)
				scene.PushClip(&SceneClip{Path: sClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			}
			var npb gfxgo.PathBuilder
			npb.AddRect(noteRect)
			bgC, bdC := xlsxCommentNoteBg, xlsxCommentNoteBorder
			if bw {
				bgC, bdC = gfxgo.White, gfxgo.Black
			}
			scene.AddPath(&ScenePath{
				Path:     npb.Build(),
				Fill:     SolidScenePaint(bgC),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(bdC), Width: max(0.6*scale, 0.4)},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			})
			if hasLR && hasLC {
				cx0, cx1 := colBoundsX(lc, lc)
				tipPt := gfxgo.Pt(cx1, rowY[lr])
				if sheetRTL {
					tipPt = gfxgo.Pt(cx0, rowY[lr])
				}
				cands := [4]gfxgo.Point{
					gfxgo.Pt(noteRect.Min.X, (noteRect.Min.Y+noteRect.Max.Y)*0.5),
					gfxgo.Pt(noteRect.Max.X, (noteRect.Min.Y+noteRect.Max.Y)*0.5),
					gfxgo.Pt((noteRect.Min.X+noteRect.Max.X)*0.5, noteRect.Min.Y),
					gfxgo.Pt((noteRect.Min.X+noteRect.Max.X)*0.5, noteRect.Max.Y),
				}
				bestPt := cands[0]
				bestD := math.Hypot(bestPt.X-tipPt.X, bestPt.Y-tipPt.Y)
				for _, cand := range cands[1:] {
					if d := math.Hypot(cand.X-tipPt.X, cand.Y-tipPt.Y); d < bestD {
						bestD = d
						bestPt = cand
					}
				}
				var lpb gfxgo.PathBuilder
				lpb.MoveTo(tipPt)
				lpb.LineTo(bestPt)
				scene.AddPath(&ScenePath{Path: lpb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(bdC), Width: max(0.5*scale, 0.35)}, Matrix: gfxgo.Identity(), Opacity: 1})
				if bestD > 2*scale {
					ux := (bestPt.X - tipPt.X) / bestD
					uy := (bestPt.Y - tipPt.Y) / bestD
					arrL := math.Max(4.2*scale, 2.5)
					arrW := math.Max(2.0*scale, 1.2)
					bx := tipPt.X + ux*arrL
					by := tipPt.Y + uy*arrL
					var apb gfxgo.PathBuilder
					apb.MoveTo(tipPt)
					apb.LineTo(gfxgo.Pt(bx-uy*arrW, by+ux*arrW))
					apb.LineTo(gfxgo.Pt(bx+uy*arrW, by-ux*arrW))
					apb.Close()
					scene.AddPath(&ScenePath{Path: apb.Build(), Fill: SolidScenePaint(bdC), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
				}
			}
			cfs := math.Max(8.0*scale, 5.0)
			noteInnerW := math.Max(noteRect.Width()-6*scale, cfs)
			var cClipPB gfxgo.PathBuilder
			cClipPB.AddRect(noteRect)
			scene.PushClip(&SceneClip{Path: cClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			if len(list) == 1 && len(cm.RichText) > 0 {
				scaledRuns := make([]CellRichRun, len(cm.RichText))
				for ri, rr := range cm.RichText {
					cp := rr
					if cp.FontSize > 0 {
						cp.FontSize *= scale
					}
					if bw && cp.Color != nil {
						gc := xlsxToGrayscaleColor(*cp.Color, false)
						cp.Color = &gc
					}
					scaledRuns[ri] = cp
				}
				rlines := xlsxLayoutRichRuns(fonts, theme, scaledRuns, nil, defLatin, defEA, defCS, cfs, gfxgo.Black, noteInnerW, true)
				curY := noteRect.Min.Y + 3*scale
				for _, rl := range rlines {
					if curY > noteRect.Max.Y {
						break
					}
					tx := noteRect.Min.X + 3*scale
					for _, seg := range rl.segs {
						dy := rl.ascent - seg.ascent
						if seg.vertAlign == "superscript" {
							dy -= seg.fontSize * 0.45
						} else if seg.vertAlign == "subscript" {
							dy += seg.fontSize * 0.28
						}
						for _, stx := range xlsxBuildScriptTexts(fonts, tx, curY+dy, seg.fontSize, seg.latinFamily, seg.eaFamily, seg.csFamily, seg.bold, seg.italic, seg.color, seg.text) {
							stx.Underline = seg.underline
							stx.UnderlineStyle = seg.underlineStyle
							stx.Strikeout = seg.strikeout
							scene.AddText(stx)
						}
						tx += seg.width
					}
					curY += rl.height
				}
			} else {
				var combined strings.Builder
				if len(list) == 1 {
					combined.WriteString(cm.Text)
				} else {
					for li, item := range list {
						if li > 0 {
							combined.WriteByte('\n')
						}
						if item.Author != "" {
							combined.WriteString(item.Author)
							combined.WriteString(": ")
						}
						combined.WriteString(item.Text)
					}
				}
				clines := xlsxWrapScriptText(fonts, defLatin, defEA, defCS, false, false, cfs, combined.String(), noteInnerW, true)
				for cli, cln := range clines {
					if cln == "" {
						continue
					}
					lineY := noteRect.Min.Y + 3*scale + float64(cli)*cfs*1.2
					if lineY > noteRect.Max.Y {
						break
					}
					for _, stx := range xlsxBuildScriptTexts(fonts, noteRect.Min.X+3*scale, lineY, cfs, defLatin, defEA, defCS, false, false, gfxgo.Black, cln) {
						scene.AddText(stx)
					}
				}
			}
			scene.PopClip()
			if needSliceClip {
				scene.PopClip()
			}
		}
	}
	if !draft && (len(s.drawings) > 0 || len(s.Images) > 0 || len(s.Shapes) > 0 || len(s.Charts) > 0 || len(s.vmlShapes) > 0 || len(s.Slicers) > 0 || len(s.Timelines) > 0 || len(s.FormControls) > 0 || len(s.OLEObjects) > 0 || len(s.ActiveXControls) > 0) {
		chartLookupVis := xlsxMakeChartFormulaLookup(allSheets, definedNames, externalLinks, date1904, sheetIdx)
		chartLookup := func(ref string) ([]string, []float64, bool) {
			cats, vals, _, ok := chartLookupVis(ref, true)
			return cats, vals, ok
		}
		imgsModified := s.loadedImgCount > 0 && (len(s.Images) < s.loadedImgCount || len(s.origImages) != s.loadedImgCount || !xlsxSheetImagesEqual(s.Images[:s.loadedImgCount], s.origImages))
		shapesModified := s.loadedShapeCount > 0 && (len(s.Shapes) < s.loadedShapeCount || len(s.origShapes) != s.loadedShapeCount || !xlsxSheetShapesEqual(s.Shapes[:s.loadedShapeCount], s.origShapes))
		chartsModified := s.loadedChartCount > 0 && (len(s.Charts) < s.loadedChartCount || len(s.origCharts) != s.loadedChartCount || !xlsxSheetChartsEqual(s.Charts[:s.loadedChartCount], s.origCharts))
		skipDrawPic := imgsModified
		skipDrawShape := shapesModified
		skipDrawChart := pkg == nil || chartsModified
		unhiddenColWAt := func(c int) float64 {
			if w, _, _, ok := s.colWidthAt(c); ok && w > 0 {
				return w
			}
			return defColW
		}
		unhiddenRowHAt := func(r int) float64 {
			if h, ok := s.RowHeights[r]; ok && h > 0 {
				return h
			}
			return defRowH
		}
		resolveObjRect := func(anchorMode uint8, fCol, fRow int, fColOff, fRowOff float64, tCol, tRow int, tColOff, tRowOff, w, h, absX, absY float64, editAs string) gfxgo.Rect {
			if anchorMode == 2 {
				return gfxgo.RectXYWH(absX-areaOriginX, absY-areaOriginY, max(w, 1), max(h, 1))
			}
			eaLow := strings.ToLower(strings.TrimSpace(editAs))
			if anchorMode == 0 && (eaLow == "onecell" || eaLow == "absolute") {
				origX0 := fColOff
				for cc := 0; cc < fCol; cc++ {
					origX0 += unhiddenColWAt(cc)
				}
				origX1 := tColOff
				for cc := 0; cc < tCol; cc++ {
					origX1 += unhiddenColWAt(cc)
				}
				origY0 := fRowOff
				for rr := 0; rr < fRow; rr++ {
					origY0 += unhiddenRowHAt(rr)
				}
				origY1 := tRowOff
				for rr := 0; rr < tRow; rr++ {
					origY1 += unhiddenRowHAt(rr)
				}
				fixedW := math.Max(origX1-origX0, 1)
				fixedH := math.Max(origY1-origY0, 1)
				if eaLow == "absolute" {
					return gfxgo.RectXYWH(origX0-areaOriginX, origY0-areaOriginY, fixedW, fixedH)
				}
				return xlsxAnchorRect(fCol, fRow, fColOff, fRowOff, fCol, fRow, 0, 0, fixedW, fixedH, true, am.colOffsets, am.rowOffsets, am.minCol, am.minRow, colWLookup, rowHLookup)
			}
			return xlsxAnchorRect(fCol, fRow, fColOff, fRowOff, tCol, tRow, tColOff, tRowOff, w, h, anchorMode == 1, am.colOffsets, am.rowOffsets, am.minCol, am.minRow, colWLookup, rowHLookup)
		}
		repRowLocalY := make(map[int]float64, sl.repRowCount)
		repRowMaxOrig := -1
		for lr := 0; lr < sl.repRowCount; lr++ {
			repRowLocalY[sl.rows[lr]] = rowY[lr]
			if sl.rows[lr] > repRowMaxOrig {
				repRowMaxOrig = sl.rows[lr]
			}
		}
		repColLocalX := make(map[int]float64, sl.repColCount)
		repColMaxOrig := -1
		for lc := 0; lc < sl.repColCount; lc++ {
			repColLocalX[sl.cols[lc]] = colX[lc]
			if sl.cols[lc] > repColMaxOrig {
				repColMaxOrig = sl.cols[lc]
			}
		}
		spanColWidthPt := func(c0 int, off0 float64, c1 int, off1 float64) float64 {
			if c1 < c0 {
				return 0
			}
			if c1 == c0 {
				return off1 - off0
			}
			sum := 0.0
			for cc := c0; cc < c1; cc++ {
				sum += colWLookup(cc)
			}
			return sum - off0 + off1
		}
		spanRowHeightPt := func(r0 int, off0 float64, r1 int, off1 float64) float64 {
			if r1 < r0 {
				return 0
			}
			if r1 == r0 {
				return off1 - off0
			}
			sum := 0.0
			for rr := r0; rr < r1; rr++ {
				sum += rowHLookup(rr)
			}
			return sum - off0 + off1
		}
		tryRepeatHeaderRect := func(anchorMode uint8, fCol, fRow int, fColOff, fRowOff float64, tCol, tRow int, tColOff, tRowOff, w, h float64) (gfxgo.Rect, gfxgo.Rect, bool) {
			if anchorMode == 2 || (sl.repRowCount == 0 && sl.repColCount == 0) {
				return gfxgo.Rect{}, gfxgo.Rect{}, false
			}
			repY, inRepRow := repRowLocalY[fRow]
			repX, inRepCol := repColLocalX[fCol]
			if !inRepRow && !inRepCol {
				return gfxgo.Rect{}, gfxgo.Rect{}, false
			}
			var y0 float64
			if inRepRow {
				y0 = repY + fRowOff*scale
			} else if fRow >= sl.bodyStartR && fRow <= sl.bodyEndR {
				y0 = gridY0 + bodyRowOffY + (am.rowOffsets[fRow-am.minRow]-origY0+fRowOff)*scale
			} else {
				return gfxgo.Rect{}, gfxgo.Rect{}, false
			}
			var rw, rh float64
			if anchorMode == 1 || (w > 0 && h > 0 && tCol < 0 && tRow < 0) || (w > 0 && h > 0 && tCol == 0 && tRow == 0 && tColOff == 0 && tRowOff == 0 && (fCol > 0 || fRow > 0)) {
				rw, rh = w*scale, h*scale
			} else {
				sw := spanColWidthPt(fCol, fColOff, tCol, tColOff)
				sh := spanRowHeightPt(fRow, fRowOff, tRow, tRowOff)
				if sw <= 0 && w > 0 {
					sw = w
				}
				if sh <= 0 && h > 0 {
					sh = h
				}
				rw, rh = sw*scale, sh*scale
			}
			if rw <= 0 || rh <= 0 {
				return gfxgo.Rect{}, gfxgo.Rect{}, false
			}
			var x0 float64
			if !sheetRTL {
				if inRepCol {
					x0 = repX + fColOff*scale
				} else if fCol >= sl.bodyStartC && fCol <= sl.bodyEndC {
					x0 = gridX0 + bodyColOffX + (am.colOffsets[fCol-am.minCol]-origX0+fColOff)*scale
				} else {
					return gfxgo.Rect{}, gfxgo.Rect{}, false
				}
			} else {
				if inRepCol {
					x0 = repX - fColOff*scale - rw
				} else if fCol >= sl.bodyStartC && fCol <= sl.bodyEndC {
					x0 = colX[sl.repColCount] - (am.colOffsets[fCol-am.minCol]-origX0+fColOff)*scale - rw
				} else {
					return gfxgo.Rect{}, gfxgo.Rect{}, false
				}
			}
			clipMinX, clipMaxX := gridMinX, gridMaxX
			clipMinY, clipMaxY := gridY0, rowY[nR]
			if inRepRow {
				clipMaxY = rowY[sl.repRowCount]
				if anchorMode == 0 && tRow > repRowMaxOrig && y0 >= clipMaxY {
					return gfxgo.Rect{}, gfxgo.Rect{}, false
				}
			}
			if inRepCol {
				rcx0, rcx1 := colBoundsX(0, sl.repColCount-1)
				clipMinX, clipMaxX = rcx0, rcx1
				if anchorMode == 0 && tCol > repColMaxOrig && ((x0 >= clipMaxX && !sheetRTL) || (x0+rw <= clipMinX && sheetRTL)) {
					return gfxgo.Rect{}, gfxgo.Rect{}, false
				}
			}
			repClip := gfxgo.Rect{Min: gfxgo.Pt(clipMinX, clipMinY), Max: gfxgo.Pt(clipMaxX, clipMaxY)}
			return gfxgo.RectXYWH(x0, y0, rw, rh), repClip, true
		}
		renderDrawingScaled := func(dr xlsxDrawingObject, dst gfxgo.Rect) []SceneElement {
			if scale > 0 && math.Abs(scale-1.0) > 1e-6 && (dr.kind == xlsxDrawChart || dr.kind == xlsxDrawSmartArt || dr.kind == xlsxDrawShape || dr.kind == xlsxDrawCxn || dr.kind == xlsxDrawGroup) {
				unscaledDst := gfxgo.RectXYWH(0, 0, dst.Width()/scale, dst.Height()/scale)
				sMat := gfxgo.Translate(dst.Min.X, dst.Min.Y).Mul(gfxgo.Scale(scale, scale))
				return xlsxRenderDrawingObject(dr, unscaledDst, sMat, pkg, ts, fonts, 1.0, chartLookup, chartLookupVis)
			}
			return xlsxRenderDrawingObject(dr, dst, gfxgo.Identity(), pkg, ts, fonts, scale, chartLookup, chartLookupVis)
		}
		for _, dr := range s.drawings {
			if dr.hidden || dr.noPrint {
				continue
			}
			if (dr.kind == xlsxDrawPic && skipDrawPic) || ((dr.kind == xlsxDrawShape || dr.kind == xlsxDrawCxn || dr.kind == xlsxDrawGroup || dr.kind == xlsxDrawSmartArt) && skipDrawShape) || (dr.kind == xlsxDrawChart && skipDrawChart) {
				continue
			}
			if repDst, repClip, ok := tryRepeatHeaderRect(dr.anchorMode, dr.fromCol, dr.fromRow, dr.fromColOff, dr.fromRowOff, dr.toCol, dr.toRow, dr.toColOff, dr.toRowOff, dr.width, dr.height); ok {
				var clipPB gfxgo.PathBuilder
				clipPB.AddRect(repClip)
				scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				elems := renderDrawingScaled(dr, repDst)
				scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(elems, bw)...)
				scene.PopClip()
				continue
			}
			rOrig := resolveObjRect(dr.anchorMode, dr.fromCol, dr.fromRow, dr.fromColOff, dr.fromRowOff, dr.toCol, dr.toRow, dr.toColOff, dr.toRowOff, dr.width, dr.height, dr.absX, dr.absY, dr.editAs)
			if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
				continue
			}
			dst := mapBodyRect(rOrig)
			var clipPB gfxgo.PathBuilder
			clipPB.AddRect(bodyPageRect)
			scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			elems := renderDrawingScaled(dr, dst)
			scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(elems, bw)...)
			scene.PopClip()
		}
		renderSheetImg := func(img SheetImage, dst, clipBounds gfxgo.Rect, needClip bool) {
			if needClip {
				var clipPB gfxgo.PathBuilder
				clipPB.AddRect(clipBounds)
				scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			}
			xf := dmlTransform{X: dst.Min.X, Y: dst.Min.Y, W: dst.Width(), H: dst.Height(), Rot: img.Rotation, FlipH: img.FlipH, FlipV: img.FlipV}
			mat := dmlTransformMatrix(xf)
			localRect := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
			geomClip := false
			if img.PresetGeom != "" && !strings.EqualFold(img.PresetGeom, "rect") {
				if gp := buildPresetGeometry(img.PresetGeom, xf.W, xf.H, nil); !gp.Empty() {
					scene.PushClip(&SceneClip{Path: gp, Rule: gfxgo.FillNonZero, Matrix: mat})
					geomClip = true
				}
			}
			scene.AddImage(&SceneImage{
				Data:         img.Data,
				Format:       img.Format,
				Bounds:       localRect,
				Crop:         img.Crop,
				Matrix:       mat,
				Opacity:      1,
				ImageEffects: xlsxMakeImageEffects(bw, false, 0, false, 0, false),
			})
			if geomClip {
				scene.PopClip()
			}
			if img.Stroke != nil && img.Stroke.Style != "" {
				sc := gfxgo.Black
				if img.Stroke.Color != nil {
					sc = *img.Stroke.Color
				}
				if bw {
					sc = xlsxToGrayscaleColor(sc, false)
				}
				w, _, _ := xlsxBorderStrokeSpec(img.Stroke.Style, scale)
				pg := img.PresetGeom
				if pg == "" {
					pg = "rect"
				}
				sp := dmlShapeProps{
					HasTransform: true,
					Transform:    xf,
					PresetGeom:   pg,
					Fill:         dmlFill{Kind: dmlFillNone},
					Stroke:       dmlStroke{HasLine: true, Width: w, Fill: dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: sc}}},
				}
				scene.Elements = append(scene.Elements, dmlShapeToSceneElements(sp, theme, nil, nil, nil)...)
			}
			if needClip {
				scene.PopClip()
			}
		}
		imgStart, shapeStart, chartStart := 0, 0, 0
		if len(s.drawings) > 0 {
			if !skipDrawPic {
				imgStart = min(s.loadedImgCount, len(s.Images))
			}
			if !skipDrawShape {
				shapeStart = min(s.loadedShapeCount, len(s.Shapes))
			}
			if !skipDrawChart {
				chartStart = min(s.loadedChartCount, len(s.Charts))
			}
		}
		for _, img := range s.Images[imgStart:] {
			if len(img.Data) == 0 || img.Hidden || (img.PrintObject != nil && !*img.PrintObject) {
				continue
			}
			mode := uint8(0)
			if img.Absolute {
				mode = 2
			} else if img.OneCell {
				mode = 1
			}
			if repDst, repClip, ok := tryRepeatHeaderRect(mode, img.FromCol, img.FromRow, img.FromColOff, img.FromRowOff, img.ToCol, img.ToRow, img.ToColOff, img.ToRowOff, img.Width, img.Height); ok {
				renderSheetImg(img, repDst, repClip, true)
				continue
			}
			rOrig := resolveObjRect(mode, img.FromCol, img.FromRow, img.FromColOff, img.FromRowOff, img.ToCol, img.ToRow, img.ToColOff, img.ToRowOff, img.Width, img.Height, img.AbsX, img.AbsY, img.EditAs)
			if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
				continue
			}
			renderSheetImg(img, mapBodyRect(rOrig), bodyPageRect, true)
		}
		for _, sh := range s.Shapes[shapeStart:] {
			if sh.Hidden || (sh.PrintObject != nil && !*sh.PrintObject) {
				continue
			}
			mode := uint8(0)
			if sh.Absolute {
				mode = 2
			} else if sh.OneCell {
				mode = 1
			}
			var dst gfxgo.Rect
			clipBounds := bodyPageRect
			needClip := true
			if repDst, repClip, ok := tryRepeatHeaderRect(mode, sh.FromCol, sh.FromRow, sh.FromColOff, sh.FromRowOff, sh.ToCol, sh.ToRow, sh.ToColOff, sh.ToRowOff, sh.Width, sh.Height); ok {
				dst = repDst
				clipBounds = repClip
			} else {
				rOrig := resolveObjRect(mode, sh.FromCol, sh.FromRow, sh.FromColOff, sh.FromRowOff, sh.ToCol, sh.ToRow, sh.ToColOff, sh.ToRowOff, sh.Width, sh.Height, sh.AbsX, sh.AbsY, sh.EditAs)
				if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
					continue
				}
				dst = mapBodyRect(rOrig)
			}
			if needClip {
				var clipPB gfxgo.PathBuilder
				clipPB.AddRect(clipBounds)
				scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			}
			var elems []SceneElement
			if scale > 0 && math.Abs(scale-1.0) > 1e-6 {
				unscaledDst := gfxgo.RectXYWH(0, 0, dst.Width()/scale, dst.Height()/scale)
				elems = xlsxWrapScaledElements(xlsxRenderPublicSheetShape(sh, unscaledDst, gfxgo.Identity(), theme, fonts, defLatin, 1.0, bw), dst, scale)
			} else {
				elems = xlsxRenderPublicSheetShape(sh, dst, gfxgo.Identity(), theme, fonts, defLatin, scale, bw)
			}
			scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(elems, bw)...)
			if needClip {
				scene.PopClip()
			}
		}
		for _, sc := range s.Charts[chartStart:] {
			if sc.Chart == nil || sc.Hidden || (sc.PrintObject != nil && !*sc.PrintObject) {
				continue
			}
			mode := uint8(0)
			if sc.Absolute {
				mode = 2
			} else if sc.OneCell {
				mode = 1
			}
			var dst gfxgo.Rect
			clipBounds := bodyPageRect
			if repDst, repClip, ok := tryRepeatHeaderRect(mode, sc.FromCol, sc.FromRow, sc.FromColOff, sc.FromRowOff, sc.ToCol, sc.ToRow, sc.ToColOff, sc.ToRowOff, sc.Width, sc.Height); ok {
				dst = repDst
				clipBounds = repClip
			} else {
				rOrig := resolveObjRect(mode, sc.FromCol, sc.FromRow, sc.FromColOff, sc.FromRowOff, sc.ToCol, sc.ToRow, sc.ToColOff, sc.ToRowOff, sc.Width, sc.Height, sc.AbsX, sc.AbsY, sc.EditAs)
				if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
					continue
				}
				dst = mapBodyRect(rOrig)
			}
			xmlBytes := buildChartSpaceXML(sc.Chart)
			_, _, _, isEx := chartPartMeta(sc.Chart)
			stXML, csXML := chartResolveAuxStyleParts(sc.Chart, isEx)
			var clipPB gfxgo.PathBuilder
			clipPB.AddRect(clipBounds)
			scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			var chartElems []SceneElement
			if scale > 0 && math.Abs(scale-1.0) > 1e-6 {
				unscaledDst := gfxgo.RectXYWH(0, 0, dst.Width()/scale, dst.Height()/scale)
				chartElems = xlsxWrapScaledElements(renderChartXMLWithStylesToSceneElements(xmlBytes, stXML, csXML, theme, nil, fonts, unscaledDst, chartLookup, chartLookupVis), dst, scale)
			} else {
				chartElems = renderChartXMLWithStylesToSceneElements(xmlBytes, stXML, csXML, theme, nil, fonts, dst, chartLookup, chartLookupVis)
			}
			scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(chartElems, bw)...)
			scene.PopClip()
		}
		var drawnPreviewVML map[string]bool
		if len(s.Slicers) > 0 || len(s.Timelines) > 0 || len(s.FormControls) > 0 || len(s.OLEObjects) > 0 || len(s.ActiveXControls) > 0 {
			var ctlClipPB gfxgo.PathBuilder
			ctlClipPB.AddRect(bodyPageRect)
			scene.PushClip(&SceneClip{Path: ctlClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
			if len(s.Slicers) > 0 {
				xlsxRenderSlicers(scene, s.Slicers, theme, resolveObjRect, pageOrigRect, mapBodyRect, fonts, defLatin, defEA, defCS, scale, bw, sheetRTL)
			}
			if len(s.Timelines) > 0 {
				xlsxRenderTimelines(scene, s.Timelines, theme, resolveObjRect, pageOrigRect, mapBodyRect, fonts, defLatin, defEA, defCS, scale, bw, sheetRTL)
			}
			if len(s.FormControls) > 0 {
				xlsxRenderFormControls(scene, s.FormControls, s, allSheets, definedNames, resolveObjRect, pageOrigRect, mapBodyRect, fonts, defLatin, defEA, defCS, scale, bw, sheetRTL)
			}
			if len(s.OLEObjects) > 0 || len(s.ActiveXControls) > 0 {
				drawnPreviewVML = xlsxRenderOLEAndActiveXPreviews(scene, s.OLEObjects, s.ActiveXControls, resolveObjRect, pageOrigRect, mapBodyRect, fonts, bw)
			}
			scene.PopClip()
		}
		if len(s.vmlShapes) > 0 {
			vctx := vmlRenderContext{
				fonts: fonts,
				pageW: layout.pageW,
				pageH: layout.pageH,
				resolveRel: func(rid string) (string, []byte, string) {
					if rid == "" {
						return "", nil, ""
					}
					if pkg != nil && s.vmlPartPath != "" {
						if target, ok := pkg.resolveRel(s.vmlPartPath, rid); ok {
							if raw, err := pkg.readPart(target); err == nil && len(raw) > 0 {
								return target, raw, baseimg.Detect(raw)
							}
						}
					}
					for _, vr := range s.vmlRels {
						if vr.relID == rid && len(vr.data) > 0 {
							return vr.target, vr.data, baseimg.Detect(vr.data)
						}
					}
					return "", nil, ""
				},
			}
			mapBodyPt := func(x, y float64) (float64, float64) {
				py := gridY0 + bodyRowOffY + (y-areaOriginY-origY0)*scale
				if !sheetRTL {
					px := gridX0 + bodyColOffX + (x-areaOriginX-origX0)*scale
					return px, py
				}
				px := colX[sl.repColCount] - (x-areaOriginX-origX0)*scale
				return px, py
			}
			fmtVMLPt := func(x, y float64) string {
				return fmt.Sprintf("%.2fpt,%.2fpt", x, y)
			}
			var sliceVML []vmlShape
			for _, vs := range s.vmlShapes {
				if len(drawnPreviewVML) > 0 && vs.ID != "" {
					skipVML := drawnPreviewVML[vs.ID]
					if !skipVML {
						if idxS := strings.LastIndex(vs.ID, "_s"); idxS >= 0 && drawnPreviewVML[vs.ID[idxS+2:]] {
							skipVML = true
						}
					}
					if skipVML {
						continue
					}
				}
				isLineKind := vs.Kind == vmlKindLine || vs.Kind == vmlKindCurve || vs.Kind == vmlKindPolyline
				var rOrig gfxgo.Rect
				hasGeomBounds := false
				if isLineKind {
					var pts []gfxgo.Point
					mOffX, mOffY := 0.0, 0.0
					if vs.Kind == vmlKindLine {
						if vs.Style.HasMarginLeft {
							mOffX = vs.Style.MarginLeft
						}
						if vs.Style.HasMarginTop {
							mOffY = vs.Style.MarginTop
						}
					}
					if x, y, ok := parseVMLPair(vs.From); ok {
						pts = append(pts, gfxgo.Pt(x+mOffX, y+mOffY))
					}
					if x, y, ok := parseVMLPair(vs.To); ok {
						pts = append(pts, gfxgo.Pt(x+mOffX, y+mOffY))
					}
					if x, y, ok := parseVMLPair(vs.Control1); ok {
						pts = append(pts, gfxgo.Pt(x, y))
					}
					if x, y, ok := parseVMLPair(vs.Control2); ok {
						pts = append(pts, gfxgo.Pt(x, y))
					}
					if pl := parseVMLPointsList(vs.Points); len(pl) > 0 {
						pts = append(pts, pl...)
					}
					if len(pts) > 0 {
						r := gfxgo.Rect{Min: pts[0], Max: pts[0]}
						for _, pt := range pts[1:] {
							r = r.UnionPoint(pt)
						}
						rOrig = gfxgo.Rect{
							Min: gfxgo.Pt(r.Min.X-areaOriginX, r.Min.Y-areaOriginY),
							Max: gfxgo.Pt(r.Max.X-areaOriginX, r.Max.Y-areaOriginY),
						}
						hasGeomBounds = true
					}
				}
				if !hasGeomBounds {
					vx := 0.0
					if vs.Style.HasLeft {
						vx = vs.Style.Left
					} else if vs.Style.HasMarginLeft {
						vx = vs.Style.MarginLeft
					}
					vy := 0.0
					if vs.Style.HasTop {
						vy = vs.Style.Top
					} else if vs.Style.HasMarginTop {
						vy = vs.Style.MarginTop
					}
					vw := vs.Style.Width
					if vw <= 0 {
						vw = 72
					}
					vh := vs.Style.Height
					if vh <= 0 {
						vh = 36
					}
					rOrig = gfxgo.RectXYWH(vx-areaOriginX, vy-areaOriginY, vw, vh)
				}
				if hasGeomBounds {
					if rOrig.Max.X < pageOrigRect.Min.X || rOrig.Min.X > pageOrigRect.Max.X || rOrig.Max.Y < pageOrigRect.Min.Y || rOrig.Min.Y > pageOrigRect.Max.Y {
						continue
					}
				} else if rOrig.Max.X <= pageOrigRect.Min.X || rOrig.Min.X >= pageOrigRect.Max.X || rOrig.Max.Y <= pageOrigRect.Min.Y || rOrig.Min.Y >= pageOrigRect.Max.Y {
					continue
				}
				dst := mapBodyRect(rOrig)
				cp := vs
				mOffX, mOffY := 0.0, 0.0
				if vs.Kind == vmlKindLine {
					if vs.Style.HasMarginLeft {
						mOffX = vs.Style.MarginLeft
					}
					if vs.Style.HasMarginTop {
						mOffY = vs.Style.MarginTop
					}
				}
				if cp.From != "" {
					if x, y, ok := parseVMLPair(cp.From); ok {
						nx, ny := mapBodyPt(x+mOffX, y+mOffY)
						cp.From = fmtVMLPt(nx, ny)
					}
				}
				if cp.To != "" {
					if x, y, ok := parseVMLPair(cp.To); ok {
						nx, ny := mapBodyPt(x+mOffX, y+mOffY)
						cp.To = fmtVMLPt(nx, ny)
					}
				}
				if cp.Control1 != "" {
					if x, y, ok := parseVMLPair(cp.Control1); ok {
						nx, ny := mapBodyPt(x, y)
						cp.Control1 = fmtVMLPt(nx, ny)
					}
				}
				if cp.Control2 != "" {
					if x, y, ok := parseVMLPair(cp.Control2); ok {
						nx, ny := mapBodyPt(x, y)
						cp.Control2 = fmtVMLPt(nx, ny)
					}
				}
				if cp.Points != "" {
					if pl := parseVMLPointsList(cp.Points); len(pl) > 0 {
						var psb strings.Builder
						for pi, pt := range pl {
							if pi > 0 {
								psb.WriteByte(',')
							}
							nx, ny := mapBodyPt(pt.X, pt.Y)
							psb.WriteString(fmtVMLPt(nx, ny))
						}
						cp.Points = psb.String()
					}
				}
				cp.Style.HasMarginLeft = false
				cp.Style.HasMarginTop = false
				if !hasGeomBounds || vs.Style.HasWidth || vs.Style.HasHeight {
					cp.Style.HasLeft = true
					cp.Style.Left = dst.Min.X
					cp.Style.HasTop = true
					cp.Style.Top = dst.Min.Y
					cp.Style.HasWidth = true
					cp.Style.Width = dst.Width()
					cp.Style.HasHeight = true
					cp.Style.Height = dst.Height()
				}
				sliceVML = append(sliceVML, cp)
			}
			if len(sliceVML) > 0 {
				var vClipPB gfxgo.PathBuilder
				vClipPB.AddRect(bodyPageRect)
				scene.PushClip(&SceneClip{Path: vClipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
				vElems, _ := renderVMLShapesToScene(sliceVML, vctx)
				scene.Elements = append(scene.Elements, xlsxApplyBWToSceneElements(vElems, bw)...)
				scene.PopClip()
			}
		}
	}
	return scene
}

// xlsxParseLengthUnitPt 解析带mm/cm/in/pt后缀的纸张长度属性为磅值
// 入参: raw 带长度单位的字符串
// 返回: float64 换算后的磅值, bool 是否解析成功
func xlsxParseLengthUnitPt(raw string) (float64, bool) {
	s := strings.TrimSpace(strings.ToLower(raw))
	if s == "" {
		return 0, false
	}
	mult := 1.0
	switch {
	case strings.HasSuffix(s, "mm"):
		mult = 72.0 / 25.4
		s = strings.TrimSuffix(s, "mm")
	case strings.HasSuffix(s, "cm"):
		mult = 72.0 / 2.54
		s = strings.TrimSuffix(s, "cm")
	case strings.HasSuffix(s, "in"):
		mult = 72.0
		s = strings.TrimSuffix(s, "in")
	case strings.HasSuffix(s, "pt"):
		s = strings.TrimSuffix(s, "pt")
	}
	v, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
	if err != nil {
		return 0, false
	}
	return v * mult, true
}

// xlsxCloneProtectionHash 深拷贝保护口令哈希及盐值字节切片
// 入参: ph 源保护哈希配置
// 返回: ProtectionHash 深拷贝后的保护哈希配置
func xlsxCloneProtectionHash(ph ProtectionHash) ProtectionHash {
	out := ph
	if len(ph.Salt) > 0 {
		out.Salt = append([]byte(nil), ph.Salt...)
	}
	if len(ph.Hash) > 0 {
		out.Hash = append([]byte(nil), ph.Hash...)
	}
	return out
}

// xlsxCloneSheetImage 深拷贝工作表锚定图片及其字节数据与边框指针
// 入参: img 源锚定图片对象
// 返回: SheetImage 深拷贝后的锚定图片对象
func xlsxCloneSheetImage(img SheetImage) SheetImage {
	cp := img
	cp.Data = append([]byte(nil), img.Data...)
	if img.Stroke != nil {
		b := *img.Stroke
		if b.Color != nil {
			c := *b.Color
			b.Color = &c
		}
		cp.Stroke = &b
	}
	return cp
}

// xlsxRenderPublicSheetShape 将公开SheetShape（含组合形状、SmartArt、连接线、子图片、渐变画刷、特效与富文本段落）渲染为场景元素
// 入参: sh 公开形状对象, dst 目标绘制矩形, parentMat 父级变换矩阵, theme 文档主题数据, fonts 字体目录, defLatin 默认西文字体名, scale 页面缩放因子, bw 是否黑白打印
// 返回: []SceneElement 渲染生成的场景元素切片
func xlsxRenderPublicSheetShape(sh SheetShape, dst gfxgo.Rect, parentMat gfxgo.Matrix, theme *themeData, fonts *fontCatalog, defLatin string, scale float64, bw bool) []SceneElement {
	if dst.Width() <= 0.2 && dst.Height() <= 0.2 {
		return nil
	}
	wrapMat := func(elems []SceneElement) []SceneElement {
		if len(elems) == 0 || parentMat.IsZero() || parentMat.IsIdentity() {
			return elems
		}
		wrapped := make([]SceneElement, 0, len(elems)+2)
		wrapped = append(wrapped, SceneElement{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1, Matrix: parentMat}})
		wrapped = append(wrapped, elems...)
		wrapped = append(wrapped, SceneElement{Kind: SceneElementGroupPop})
		return wrapped
	}
	switch sh.Kind {
	case SheetShapeSmartArt:
		if sh.SmartArt == nil {
			return nil
		}
		return wrapMat(renderSmartArtPartsToSceneElements(sh.SmartArt, theme, nil, fonts, dst))
	case SheetShapeGroup:
		grpXF := dmlTransform{
			X:        dst.Min.X,
			Y:        dst.Min.Y,
			W:        dst.Width(),
			H:        dst.Height(),
			Rot:      sh.Rotation,
			FlipH:    sh.FlipH,
			FlipV:    sh.FlipV,
			HasChOff: sh.ChExtW > 0 && sh.ChExtH > 0,
			ChX:      sh.ChOffX,
			ChY:      sh.ChOffY,
			ChW:      sh.ChExtW,
			ChH:      sh.ChExtH,
		}
		childMat := dmlGroupChildMatrix(grpXF)
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			childMat = parentMat.Mul(childMat)
		}
		var out []SceneElement
		for _, ch := range sh.Children {
			chDst := gfxgo.RectXYWH(ch.ChildX, ch.ChildY, ch.ChildW, ch.ChildH)
			if chDst.Width() <= 0 && ch.Width > 0 {
				chDst = gfxgo.RectXYWH(ch.ChildX, ch.ChildY, ch.Width, ch.Height)
			}
			out = append(out, xlsxRenderPublicSheetShape(ch, chDst, childMat, theme, fonts, defLatin, scale, bw)...)
		}
		return out
	case SheetShapePicture:
		if len(sh.ImageData) == 0 {
			return nil
		}
		xf := dmlTransform{X: dst.Min.X, Y: dst.Min.Y, W: dst.Width(), H: dst.Height(), Rot: sh.Rotation, FlipH: sh.FlipH, FlipV: sh.FlipV}
		mat := dmlTransformMatrix(xf)
		return wrapMat([]SceneElement{{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Data:    sh.ImageData,
				Format:  sh.ImageFormat,
				Bounds:  gfxgo.RectXYWH(0, 0, xf.W, xf.H),
				Matrix:  mat,
				Opacity: 1,
			},
		}})
	}
	xf := dmlTransform{X: dst.Min.X, Y: dst.Min.Y, W: dst.Width(), H: dst.Height(), Rot: sh.Rotation, FlipH: sh.FlipH, FlipV: sh.FlipV}
	sp := dmlShapeProps{
		HasTransform: true,
		Transform:    xf,
		PresetGeom:   sh.PresetGeom,
		Scene3D:      dmlScene3DFromPublic(sh.Scene3D),
		Shape3D:      dmlShape3DFromPublic(sh.Shape3D),
	}
	if len(sh.AdjustValues) > 0 {
		sp.AdjustValues = make(map[string]float64, len(sh.AdjustValues))
		for k, v := range sh.AdjustValues {
			sp.AdjustValues[k] = float64(v)
		}
	}
	if len(sh.CustomGeomXML) > 0 {
		cgSc := newXMLScanner(sh.CustomGeomXML)
		for cgSc.next() {
			if cgSc.kind == xmlStart && cgSc.isLocal("custGeom") {
				sp.CustomGeom = scanDMLCustomGeom(cgSc)
				break
			}
		}
	}
	if sp.PresetGeom == "" && sp.CustomGeom == nil {
		if sh.Kind == SheetShapeConnector {
			sp.PresetGeom = "line"
		} else {
			sp.PresetGeom = "rect"
		}
	}
	var elems []SceneElement
	if sh.FillPaint != nil && sh.FillPaint.Kind != ScenePaintNone {
		mat := dmlTransformMatrix(xf)
		var gp gfxgo.Path
		if sp.CustomGeom != nil {
			gp = buildCustomGeometry(*sp.CustomGeom, xf.W, xf.H)
		} else {
			gp = buildPresetGeometry(sp.PresetGeom, xf.W, xf.H, sp.AdjustValues)
		}
		if !gp.Empty() {
			paint := *sh.FillPaint
			if paint.Kind == ScenePaintLinear || paint.Kind == ScenePaintRadial {
				paint.Bounds = gfxgo.RectXYWH(0, 0, xf.W, xf.H)
			}
			var st *SceneStroke
			if sh.LineWidthPt > 0 || (sh.Stroke != nil && sh.Stroke.Style != "") {
				st = xlsxSheetShapeToSceneStroke(sh, scale, bw)
			}
			elems = append(elems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     gp,
					Fill:     paint,
					FillRule: gfxgo.FillNonZero,
					Stroke:   st,
					Matrix:   mat,
					Opacity:  1,
					Effects:  sh.Effects,
				},
			})
		}
	} else {
		if sh.FillColor != nil {
			fc := *sh.FillColor
			if bw {
				fc = xlsxToGrayscaleColor(fc, true)
			}
			sp.Fill = dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: fc}}
		}
		if sh.LineWidthPt > 0 || (sh.Stroke != nil && sh.Stroke.Style != "") {
			sc := gfxgo.Black
			if sh.Stroke != nil && sh.Stroke.Color != nil {
				sc = *sh.Stroke.Color
			}
			if bw {
				sc = xlsxToGrayscaleColor(sc, false)
			}
			w := sh.LineWidthPt * scale
			if w <= 0 && sh.Stroke != nil {
				w, _, _ = xlsxBorderStrokeSpec(sh.Stroke.Style, scale)
			}
			st := dmlStroke{
				HasLine:  true,
				Width:    w,
				PrstDash: sh.LineDash,
				Fill:     dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: sc}},
			}
			if sh.HeadEnd != nil {
				st.HeadEnd = dmlLineEnd{Type: sh.HeadEnd.Type, Width: sh.HeadEnd.Width, Length: sh.HeadEnd.Length}
			}
			if sh.TailEnd != nil {
				st.TailEnd = dmlLineEnd{Type: sh.TailEnd.Type, Width: sh.TailEnd.Width, Length: sh.TailEnd.Length}
			}
			sp.Stroke = st
		}
		elems = append(elems, dmlShapeToSceneElements(sp, theme, nil, nil, nil)...)
		if sh.Effects != nil && len(elems) > 0 && elems[0].Path != nil {
			elems[0].Path.Effects = sh.Effects
		}
	}
	if len(sh.Paragraphs) > 0 || sh.Text != "" || sh.MathFormula != nil {
		anchor := "t"
		switch strings.ToLower(sh.VAlign) {
		case "center", "middle":
			anchor = "ctr"
		case "bottom":
			anchor = "b"
		}
		tb := &xlsxShapeTextBody{lIns: 4.0, tIns: 3.0, rIns: 4.0, bIns: 3.0, anchor: anchor, wrap: true, warpPreset: sh.WordArtPreset, warpAdjusts: sh.WordArtAdjusts}
		if len(sh.Paragraphs) > 0 {
			for _, p := range sh.Paragraphs {
				algn := "l"
				switch strings.ToLower(p.Align) {
				case "ctr", "center":
					algn = "ctr"
				case "r", "right":
					algn = "r"
				}
				var runs []xlsxShapeTextRun
				for _, r := range p.Runs {
					rf := r.FontFamily
					if rf == "" {
						rf = sh.FontFamily
					}
					if rf == "" {
						rf = defLatin
					}
					rsz := r.FontSize
					if rsz <= 0 {
						rsz = sh.FontSize
					}
					if rsz <= 0 {
						rsz = xlsxDefaultFontSizePt
					}
					rc := gfxgo.Black
					if r.Color.A > 0 {
						rc = r.Color
					} else if sh.TextColor != nil {
						rc = *sh.TextColor
					}
					if bw {
						rc = xlsxToGrayscaleColor(rc, false)
					}
					runs = append(runs, xlsxShapeTextRun{
						text:       r.Text,
						fontFamily: rf,
						fontSize:   rsz,
						bold:       r.Bold,
						italic:     r.Italic,
						underline:  r.Underline,
						strikeout:  r.Strikeout,
						hasColor:   true,
						color:      dmlColorSpec{Kind: dmlColorSRGB, RGB: rc},
					})
				}
				tb.paras = append(tb.paras, xlsxShapeTextPara{align: algn, runs: runs})
			}
		} else if sh.Text != "" {
			fs := sh.FontSize
			if fs <= 0 {
				fs = xlsxDefaultFontSizePt
			}
			tc := gfxgo.Black
			if sh.TextColor != nil {
				tc = *sh.TextColor
			}
			if bw {
				tc = xlsxToGrayscaleColor(tc, false)
			}
			fam := sh.FontFamily
			if fam == "" {
				fam = defLatin
			}
			algn := "l"
			switch strings.ToLower(sh.HAlign) {
			case "center":
				algn = "ctr"
			case "right":
				algn = "r"
			}
			for _, line := range strings.Split(strings.ReplaceAll(strings.ReplaceAll(sh.Text, "\r\n", "\n"), "\r", "\n"), "\n") {
				tb.paras = append(tb.paras, xlsxShapeTextPara{
					align: algn,
					runs: []xlsxShapeTextRun{{
						text:       line,
						fontFamily: fam,
						fontSize:   fs,
						bold:       sh.Bold,
						hasColor:   true,
						color:      dmlColorSpec{Kind: dmlColorSRGB, RGB: tc},
					}},
				})
			}
		}
		if sh.MathFormula != nil {
			tb.mathFormulas = []*MathFormula{sh.MathFormula}
		}
		elems = append(elems, xlsxRenderShapeTextBody(tb, sp.Transform, xlsxShapeStyleRef{}, theme, fonts, scale)...)
	}
	return wrapMat(elems)
}

// xlsxSheetShapeToSceneStroke 将SheetShape描边参数构造为SceneStroke指针
// 入参: sh 形状对象, scale 页面缩放因子, bw 是否黑白打印
// 返回: *SceneStroke 场景描边对象
func xlsxSheetShapeToSceneStroke(sh SheetShape, scale float64, bw bool) *SceneStroke {
	sc := gfxgo.Black
	if sh.Stroke != nil && sh.Stroke.Color != nil {
		sc = *sh.Stroke.Color
	}
	if bw {
		sc = xlsxToGrayscaleColor(sc, false)
	}
	w := sh.LineWidthPt * scale
	if w <= 0 && sh.Stroke != nil {
		w, _, _ = xlsxBorderStrokeSpec(sh.Stroke.Style, scale)
	}
	if w <= 0 {
		w = 0.75 * scale
	}
	st := &SceneStroke{
		Paint:   SolidScenePaint(sc),
		Width:   w,
		HeadEnd: sh.HeadEnd,
		TailEnd: sh.TailEnd,
	}
	if sh.LineDash != "" && !strings.EqualFold(sh.LineDash, "solid") {
		st.Dash = dmlDashPattern(sh.LineDash, w)
	}
	return st
}

// xlsxCloneCellRichValue 递归深拷贝结构化富值实体
// 入参: rv 源结构化富值指针
// 返回: *CellRichValue 深拷贝后的结构化富值指针
func xlsxCloneCellRichValue(rv *CellRichValue) *CellRichValue {
	if rv == nil {
		return nil
	}
	var cloneVal func(v any) any
	cloneVal = func(v any) any {
		switch x := v.(type) {
		case *CellRichValue:
			return xlsxCloneCellRichValue(x)
		case []any:
			arr := make([]any, len(x))
			for i, el := range x {
				arr[i] = cloneVal(el)
			}
			return arr
		default:
			return v
		}
	}
	cp := &CellRichValue{
		TypeName:     rv.TypeName,
		DisplayText:  rv.DisplayText,
		IsError:      rv.IsError,
		ErrorCode:    rv.ErrorCode,
		ErrorMessage: rv.ErrorMessage,
		ErrorSubType: rv.ErrorSubType,
	}
	if len(rv.Fields) > 0 {
		cp.Fields = make(map[string]any, len(rv.Fields))
		for k, v := range rv.Fields {
			cp.Fields[k] = cloneVal(v)
		}
	}
	if len(rv.Array) > 0 {
		cp.Array = make([]any, len(rv.Array))
		for i, el := range rv.Array {
			cp.Array[i] = cloneVal(el)
		}
	}
	return cp
}

// xlsxCellRichValueEqual 深度比对两个结构化CellRichValue对象是否完全等价
// 入参: a 首个结构化富值指针, b 次个结构化富值指针
// 返回: bool 两富值树是否相等
func xlsxCellRichValueEqual(a, b *CellRichValue) bool {
	if a == nil || b == nil {
		return a == b
	}
	if a.TypeName != b.TypeName || a.DisplayText != b.DisplayText || a.IsError != b.IsError || a.ErrorCode != b.ErrorCode || a.ErrorMessage != b.ErrorMessage || a.ErrorSubType != b.ErrorSubType {
		return false
	}
	if len(a.Fields) != len(b.Fields) || len(a.Array) != len(b.Array) {
		return false
	}
	var valEqual func(x, y any) bool
	valEqual = func(x, y any) bool {
		switch vx := x.(type) {
		case *CellRichValue:
			vy, ok := y.(*CellRichValue)
			return ok && xlsxCellRichValueEqual(vx, vy)
		case []any:
			vy, ok := y.([]any)
			if !ok || len(vx) != len(vy) {
				return false
			}
			for i := range vx {
				if !valEqual(vx[i], vy[i]) {
					return false
				}
			}
			return true
		default:
			return x == y
		}
	}
	for k, va := range a.Fields {
		vb, ok := b.Fields[k]
		if !ok || !valEqual(va, vb) {
			return false
		}
	}
	for i := range a.Array {
		if !valEqual(a.Array[i], b.Array[i]) {
			return false
		}
	}
	return true
}

// xlsxCloneSheetShape 深拷贝工作表锚定形状及其组合子形状、SmartArt、填充特效、段落与全部指针属性
// 入参: sh 源锚定形状对象
// 返回: SheetShape 深拷贝后的锚定形状对象
func xlsxCloneSheetShape(sh SheetShape) SheetShape {
	cp := sh
	if sh.FillColor != nil {
		c := *sh.FillColor
		cp.FillColor = &c
	}
	if sh.FillPaint != nil {
		p := *sh.FillPaint
		p.Stops = append([]SceneGradientStop(nil), sh.FillPaint.Stops...)
		p.ImageData = bytes.Clone(sh.FillPaint.ImageData)
		cp.FillPaint = &p
	}
	if sh.TextColor != nil {
		c := *sh.TextColor
		cp.TextColor = &c
	}
	if sh.Stroke != nil {
		b := *sh.Stroke
		if b.Color != nil {
			c := *b.Color
			b.Color = &c
		}
		if b.ThemeColor != nil {
			tc := *b.ThemeColor
			b.ThemeColor = &tc
		}
		cp.Stroke = &b
	}
	if sh.HeadEnd != nil {
		he := *sh.HeadEnd
		cp.HeadEnd = &he
	}
	if sh.TailEnd != nil {
		te := *sh.TailEnd
		cp.TailEnd = &te
	}
	cp.Effects = cloneSceneEffectsPtr(sh.Effects)
	if sh.Scene3D != nil {
		s3 := *sh.Scene3D
		if sh.Scene3D.Backdrop != nil {
			bd := *sh.Scene3D.Backdrop
			s3.Backdrop = &bd
		}
		cp.Scene3D = &s3
	}
	if sh.Shape3D != nil {
		sp3 := *sh.Shape3D
		if sp3.ExtrusionColor != nil {
			c := *sp3.ExtrusionColor
			sp3.ExtrusionColor = &c
		}
		if sp3.ContourColor != nil {
			c := *sp3.ContourColor
			sp3.ContourColor = &c
		}
		cp.Shape3D = &sp3
	}
	if len(sh.WordArtAdjusts) > 0 {
		cp.WordArtAdjusts = make(map[string]float64, len(sh.WordArtAdjusts))
		for k, v := range sh.WordArtAdjusts {
			cp.WordArtAdjusts[k] = v
		}
	}
	if sh.MathFormula != nil {
		mf := MathFormula{RawXML: bytes.Clone(sh.MathFormula.RawXML)}
		cp.MathFormula = &mf
	}
	cp.Paragraphs = pptxCloneParagraphs(sh.Paragraphs)
	cp.CustomGeomXML = bytes.Clone(sh.CustomGeomXML)
	if len(sh.AdjustValues) > 0 {
		cp.AdjustValues = make(map[string]int64, len(sh.AdjustValues))
		for k, v := range sh.AdjustValues {
			cp.AdjustValues[k] = v
		}
	}
	if sh.StCxn != nil {
		cx := *sh.StCxn
		cp.StCxn = &cx
	}
	if sh.EndCxn != nil {
		cx := *sh.EndCxn
		cp.EndCxn = &cx
	}
	if len(sh.Children) > 0 {
		cp.Children = make([]SheetShape, len(sh.Children))
		for i, ch := range sh.Children {
			cp.Children[i] = xlsxCloneSheetShape(ch)
		}
	}
	cp.SmartArt = cloneSmartArtParts(sh.SmartArt)
	cp.ImageData = bytes.Clone(sh.ImageData)
	return cp
}

// xlsxCloneSheetTable 深拷贝超级表定义并按preserveOrig决定是否保留源部件路径与原始快照
// 入参: tbl 源超级表定义, preserveOrig 是否保留源部件保真元数据
// 返回: SheetTable 深拷贝后的超级表定义
func xlsxCloneSheetTable(tbl SheetTable, preserveOrig bool) SheetTable {
	cp := tbl
	cp.Columns = append([]string(nil), tbl.Columns...)
	cp.ColumnDefs = append([]SheetTableColumn(nil), tbl.ColumnDefs...)
	cp.AutoFilter = xlsxCloneAutoFilter(tbl.AutoFilter)
	cp.SortState = xlsxCloneSortState(tbl.SortState)
	if preserveOrig {
		if tbl.origSnapshot != nil {
			snap := xlsxCloneSheetTable(*tbl.origSnapshot, false)
			cp.origSnapshot = &snap
		}
	} else {
		cp.origPartPath = ""
		cp.origSnapshot = nil
	}
	return cp
}

// xlsxCloneWorkbookConnections 深拷贝外部数据连接切片及其原始XML保真片段
// 入参: conns 源外部连接切片
// 返回: []WorkbookConnection 深拷贝后的外部连接切片
func xlsxCloneWorkbookConnections(conns []WorkbookConnection) []WorkbookConnection {
	if len(conns) == 0 {
		return nil
	}
	out := make([]WorkbookConnection, len(conns))
	for i, cn := range conns {
		cp := cn
		cp.origRawXML = bytes.Clone(cn.origRawXML)
		if cn.origSnap != nil {
			s := *cn.origSnap
			cp.origSnap = &s
		}
		out[i] = cp
	}
	return out
}

// xlsxCloneSheetSlicer 深拷贝工作表切片器及其布尔指针、透视表名切片与选项列表
// 入参: sl 源切片器对象
// 返回: SheetSlicer 深拷贝后的切片器对象
func xlsxCloneSheetSlicer(sl SheetSlicer) SheetSlicer {
	cp := sl
	if sl.ShowCaption != nil {
		v := *sl.ShowCaption
		cp.ShowCaption = &v
	}
	if sl.LockedPosition != nil {
		v := *sl.LockedPosition
		cp.LockedPosition = &v
	}
	cp.PivotNames = append([]string(nil), sl.PivotNames...)
	cp.Items = append([]SheetSlicerItem(nil), sl.Items...)
	return cp
}

// xlsxCloneSheetTimeline 深拷贝工作表时间线及其显示开关指针与关联透视表名切片
// 入参: tl 源时间线对象
// 返回: SheetTimeline 深拷贝后的时间线对象
func xlsxCloneSheetTimeline(tl SheetTimeline) SheetTimeline {
	cp := tl
	if tl.ShowHeader != nil {
		v := *tl.ShowHeader
		cp.ShowHeader = &v
	}
	if tl.ShowSelectionLabel != nil {
		v := *tl.ShowSelectionLabel
		cp.ShowSelectionLabel = &v
	}
	if tl.ShowTimeLevel != nil {
		v := *tl.ShowTimeLevel
		cp.ShowTimeLevel = &v
	}
	if tl.ShowHorizontalScrollbar != nil {
		v := *tl.ShowHorizontalScrollbar
		cp.ShowHorizontalScrollbar = &v
	}
	cp.PivotNames = append([]string(nil), tl.PivotNames...)
	return cp
}

// xlsxCloneSheetChart 深拷贝工作表锚定图表对象及其内部Chart模型
// 入参: sc 源锚定图表对象
// 返回: SheetChart 深拷贝后的锚定图表对象
func xlsxCloneSheetChart(sc SheetChart) SheetChart {
	sc.Chart = cloneChartPtr(sc.Chart)
	return sc
}

// xlsxCloneDataValidation 深拷贝工作表数据验证规则及其区域列表
// 入参: dv 源数据验证规则
// 返回: DataValidation 深拷贝后的数据验证规则
func xlsxCloneDataValidation(dv DataValidation) DataValidation {
	dv.Ranges = append([]CellRange(nil), dv.Ranges...)
	return dv
}

// xlsxCloneSparklineGroup 深拷贝工作表迷你图分组及其颜色指针与成员列表
// 入参: sg 源迷你图分组配置
// 返回: SparklineGroup 深拷贝后的迷你图分组配置
func xlsxCloneSparklineGroup(sg SparklineGroup) SparklineGroup {
	cloneClr := func(c *gfxgo.Color) *gfxgo.Color {
		if c == nil {
			return nil
		}
		v := *c
		return &v
	}
	if sg.ManualMin != nil {
		v := *sg.ManualMin
		sg.ManualMin = &v
	}
	if sg.ManualMax != nil {
		v := *sg.ManualMax
		sg.ManualMax = &v
	}
	sg.SeriesColor = cloneClr(sg.SeriesColor)
	sg.NegativeColor = cloneClr(sg.NegativeColor)
	sg.AxisColor = cloneClr(sg.AxisColor)
	sg.MarkersColor = cloneClr(sg.MarkersColor)
	sg.FirstColor = cloneClr(sg.FirstColor)
	sg.LastColor = cloneClr(sg.LastColor)
	sg.HighColor = cloneClr(sg.HighColor)
	sg.LowColor = cloneClr(sg.LowColor)
	sg.Sparklines = append([]Sparkline(nil), sg.Sparklines...)
	return sg
}

// xlsxSplitCalcItemFormula 区分透视表计算项的"ItemName = expr"命名赋值语法与包含比较符"="的纯公式表达式
// 入参: explicitName 已显式提供的计算项名称, rawFormula 原始计算项公式文本
// 返回: string 计算项名称, string 规范化后的右侧纯表达式
func xlsxSplitCalcItemFormula(explicitName, rawFormula string) (string, string) {
	name := strings.TrimSpace(explicitName)
	s := strings.TrimSpace(rawFormula)
	if s == "" {
		return name, ""
	}
	if strings.HasPrefix(s, "=") {
		return name, strings.TrimSpace(s[1:])
	}
	depth := 0
	var quote byte
	eqPos := -1
	for i := 0; i < len(s); i++ {
		ch := s[i]
		if quote != 0 {
			if ch == quote {
				if quote == '\'' && i+1 < len(s) && s[i+1] == '\'' {
					i++
					continue
				}
				quote = 0
			}
			continue
		}
		if ch == '\'' || ch == '"' {
			quote = ch
			continue
		}
		if ch == '[' {
			quote = ']'
			continue
		}
		if ch == '(' {
			depth++
			continue
		}
		if ch == ')' {
			if depth > 0 {
				depth--
			}
			continue
		}
		if depth == 0 && ch == '=' {
			if i > 0 && (s[i-1] == '<' || s[i-1] == '>' || s[i-1] == '!') {
				continue
			}
			eqPos = i
			break
		}
	}
	if eqPos > 0 {
		lhs := strings.TrimSpace(s[:eqPos])
		rhs := strings.TrimSpace(s[eqPos+1:])
		if lhs != "" && rhs != "" {
			isAssignLHS := false
			if (strings.HasPrefix(lhs, "'") && strings.HasSuffix(lhs, "'") && len(lhs) >= 2) || (strings.HasPrefix(lhs, `"`) && strings.HasSuffix(lhs, `"`) && len(lhs) >= 2) {
				isAssignLHS = true
			} else if !strings.ContainsAny(lhs, "()+-*/^,<>&!") {
				isAssignLHS = true
			}
			if isAssignLHS {
				unquoted := strings.TrimSpace(strings.Trim(lhs, "'\""))
				if name == "" {
					return unquoted, rhs
				}
				if strings.EqualFold(name, unquoted) {
					return name, rhs
				}
			}
		}
	}
	return name, s
}

// xlsxParseProtectionHashAttrs 从XML保护元素属性中解析Agile迭代哈希与经典16位XOR口令摘要
// 入参: sc XML扫描器, algAttr 算法名属性名, hashAttr 哈希值属性名, saltAttr 盐值属性名, spinAttr 迭代次数属性名, legacyAttr 经典XOR口令属性名
// 返回: ProtectionHash 解析得到的保护哈希配置
func xlsxParseProtectionHashAttrs(sc *xmlScanner, algAttr, hashAttr, saltAttr, spinAttr, legacyAttr string) ProtectionHash {
	var ph ProtectionHash
	if alg := sc.attrValue(algAttr); alg != "" {
		ph.Algorithm = alg
	} else if algAttr != "algorithmName" {
		ph.Algorithm = sc.attrValue("algorithmName")
	}
	if hv := sc.attrValue(hashAttr); hv != "" {
		if b, err := base64.StdEncoding.DecodeString(strings.TrimSpace(hv)); err == nil {
			ph.Hash = b
		}
	} else if hashAttr != "hashValue" {
		if hv2 := sc.attrValue("hashValue"); hv2 != "" {
			if b, err := base64.StdEncoding.DecodeString(strings.TrimSpace(hv2)); err == nil {
				ph.Hash = b
			}
		}
	}
	if sv := sc.attrValue(saltAttr); sv != "" {
		if b, err := base64.StdEncoding.DecodeString(strings.TrimSpace(sv)); err == nil {
			ph.Salt = b
		}
	} else if saltAttr != "saltValue" {
		if sv2 := sc.attrValue("saltValue"); sv2 != "" {
			if b, err := base64.StdEncoding.DecodeString(strings.TrimSpace(sv2)); err == nil {
				ph.Salt = b
			}
		}
	}
	rawSpin := strings.TrimSpace(sc.attrValue(spinAttr))
	if rawSpin == "" && spinAttr != "spinCount" {
		rawSpin = strings.TrimSpace(sc.attrValue("spinCount"))
	}
	if rawSpin != "" {
		if sp, err := strconv.ParseInt(rawSpin, 10, 64); err != nil || sp < 0 || sp > int64(offCryptoMaxSpinCount) {
			ph.SpinCount = -1
		} else {
			ph.SpinCount = int(sp)
		}
	}
	if lv := strings.TrimSpace(sc.attrValue(legacyAttr)); lv != "" {
		if u, err := strconv.ParseUint(lv, 16, 16); err == nil {
			ph.LegacyXOR = uint16(u)
		}
	}
	return ph
}

// xlsxScanDataValidations 扫描标准<dataValidations>与跨表扩展<x14:dataValidations>节点列表
// 入参: sc XML扫描器
// 返回: []DataValidation 数据验证规则切片
func xlsxScanDataValidations(sc *xmlScanner) []DataValidation {
	if sc.kind != xmlStart {
		return nil
	}
	var out []DataValidation
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("dataValidation") {
				dv := xlsxScanDataValidationItem(sc)
				if dv.SqRef != "" || len(dv.Ranges) > 0 || dv.Type != "" {
					out = append(out, dv)
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxScanDataValidationItem 扫描单个<dataValidation>或<x14:dataValidation>节点属性与公式子元素
// 入参: sc XML扫描器
// 返回: DataValidation 单条数据验证规则
func xlsxScanDataValidationItem(sc *xmlScanner) DataValidation {
	dv := DataValidation{
		SqRef:            strings.TrimSpace(sc.attrValue("sqref")),
		Type:             sc.attrValue("type"),
		Operator:         sc.attrValue("operator"),
		AllowBlank:       parseXMLBoolAttr(sc.attrValue("allowBlank")),
		ShowInputMessage: parseXMLBoolAttr(sc.attrValue("showInputMessage")),
		PromptTitle:      decodeXString(sc.attrValue("promptTitle")),
		Prompt:           decodeXString(sc.attrValue("prompt")),
		ShowErrorMessage: parseXMLBoolAttr(sc.attrValue("showErrorMessage")),
		ErrorStyle:       sc.attrValue("errorStyle"),
		ErrorTitle:       decodeXString(sc.attrValue("errorTitle")),
		Error:            decodeXString(sc.attrValue("error")),
	}
	if sdd, hasSDD := sc.attrString("showDropDown"); hasSDD {
		dv.HideDropDown = parseXMLBoolAttr(sdd)
	}
	if sc.kind == xmlStart {
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					switch string(sc.local) {
					case "formula1":
						if sc.kind == xmlStart {
							dv.Formula1 = strings.TrimSpace(decodeXString(sc.readElementText()))
						}
						continue
					case "formula2":
						if sc.kind == xmlStart {
							dv.Formula2 = strings.TrimSpace(decodeXString(sc.readElementText()))
						}
						continue
					case "sqref":
						if sc.kind == xmlStart {
							sq := strings.TrimSpace(sc.readElementText())
							if dv.SqRef == "" {
								dv.SqRef = sq
							}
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
	}
	if dv.SqRef != "" {
		dv.Ranges = xlsxParseSqRef(dv.SqRef)
	}
	return dv
}

// xlsxScanSparklineGroups 扫描<x14:sparklineGroups>中的全部迷你图分组配置与成员列表
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: []SparklineGroup 迷你图分组配置切片
func xlsxScanSparklineGroups(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) []SparklineGroup {
	if sc.kind != xmlStart {
		return nil
	}
	var out []SparklineGroup
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("sparklineGroup") {
				sg := xlsxScanSparklineGroup(sc, theme, pal)
				if len(sg.Sparklines) > 0 {
					out = append(out, sg)
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// xlsxScanSparklineGroup 扫描单个<x14:sparklineGroup>节点属性、配色子节点与<x14:sparkline>列表
// 入参: sc XML扫描器, theme 主题配色数据, pal 64色索引调色板
// 返回: SparklineGroup 单个迷你图分组配置
func xlsxScanSparklineGroup(sc *xmlScanner, theme *themeData, pal *[64][3]uint8) SparklineGroup {
	sg := SparklineGroup{
		Type:           sc.attrValue("type"),
		DisplayEmptyAs: sc.attrValue("displayEmptyCellsAs"),
		Markers:        parseXMLBoolAttr(sc.attrValue("markers")),
		High:           parseXMLBoolAttr(sc.attrValue("high")),
		Low:            parseXMLBoolAttr(sc.attrValue("low")),
		First:          parseXMLBoolAttr(sc.attrValue("first")),
		Last:           parseXMLBoolAttr(sc.attrValue("last")),
		Negative:       parseXMLBoolAttr(sc.attrValue("negative")),
		DisplayXAxis:   parseXMLBoolAttr(sc.attrValue("displayXAxis")),
		RTL:            parseXMLBoolAttr(sc.attrValue("rightToLeft")),
		DateAxis:       parseXMLBoolAttr(sc.attrValue("dateAxis")),
		DisplayHidden:  parseXMLBoolAttr(sc.attrValue("displayHidden")),
		MinAxisType:    sc.attrValue("minAxisType"),
		MaxAxisType:    sc.attrValue("maxAxisType"),
	}
	if sg.Type == "" {
		sg.Type = "line"
	}
	if lw, ok := parseFloatBytes(attrOrEmpty(sc, "lineWeight")); ok && lw > 0 {
		sg.LineWeight = lw
	}
	if mn, ok := parseFloatBytes(attrOrEmpty(sc, "manualMin")); ok {
		v := mn
		sg.ManualMin = &v
	}
	if mx, ok := parseFloatBytes(attrOrEmpty(sc, "manualMax")); ok {
		v := mx
		sg.ManualMax = &v
	}
	if sc.kind != xmlStart {
		return sg
	}
	depth := 1
	inSparkline := false
	var curSP Sparkline
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if depth == 1 {
				switch loc {
				case "colorSeries":
					sg.SeriesColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorNegative":
					sg.NegativeColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorAxis":
					sg.AxisColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorMarkers":
					sg.MarkersColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorFirst":
					sg.FirstColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorLast":
					sg.LastColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorHigh":
					sg.HighColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "colorLow":
					sg.LowColor = xlsxScanColorAttrWithPalette(sc, theme, nil, pal)
				case "f":
					if sc.kind == xmlStart {
						sg.DateAxisFormula = strings.TrimSpace(decodeXString(sc.readElementText()))
						continue
					}
				}
			} else if loc == "sparkline" {
				curSP = Sparkline{}
				if sc.kind == xmlStart {
					inSparkline = true
				}
			} else if inSparkline && sc.kind == xmlStart {
				switch loc {
				case "f":
					curSP.Formula = strings.TrimSpace(decodeXString(sc.readElementText()))
					continue
				case "sqref":
					curSP.Location = strings.TrimSpace(sc.readElementText())
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if inSparkline && sc.isLocal("sparkline") {
				if curSP.Location != "" || curSP.Formula != "" {
					sg.Sparklines = append(sg.Sparklines, curSP)
				}
				inSparkline = false
			}
			depth--
		}
	}
	return sg
}

// xlsxExtractSheetShapesFromDrawings 结合OPC包从已解析绘图对象无损提取普通形状、连接线、组合容器与SmartArt部件
// 入参: pkg 可选源OPC容器包, objs 统一绘图对象切片, ts 主题样式表
// 返回: []SheetShape 公开锚定形状切片
func xlsxExtractSheetShapesFromDrawings(pkg *opcPackage, objs []xlsxDrawingObject, ts *xlsxThemeStyle) []SheetShape {
	if len(objs) == 0 {
		return nil
	}
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	var extractOne func(obj xlsxDrawingObject, isChild bool) (SheetShape, bool)
	extractOne = func(obj xlsxDrawingObject, isChild bool) (SheetShape, bool) {
		resolveBlip := func(rid string) ([]byte, string, bool) {
			if pkg == nil || obj.drawingPart == "" || rid == "" {
				return nil, "", false
			}
			target, ok := pkg.resolveRel(obj.drawingPart, rid)
			if !ok {
				return nil, "", false
			}
			raw, err := pkg.readPart(target)
			if err != nil || len(raw) == 0 {
				return nil, "", false
			}
			fmtName := baseimg.Detect(raw)
			if fmtName == "" {
				fmtName = "png"
			}
			return raw, fmtName, true
		}
		var shapePrintObj *bool
		if obj.noPrint {
			f := false
			shapePrintObj = &f
		}
		baseShape := SheetShape{
			ID:          obj.id,
			Name:        obj.name,
			FromCol:     obj.fromCol,
			FromRow:     obj.fromRow,
			FromColOff:  obj.fromColOff,
			FromRowOff:  obj.fromRowOff,
			ToCol:       obj.toCol,
			ToRow:       obj.toRow,
			ToColOff:    obj.toColOff,
			ToRowOff:    obj.toRowOff,
			Width:       obj.width,
			Height:      obj.height,
			OneCell:     obj.anchorMode == 1,
			Absolute:    obj.anchorMode == 2,
			AbsX:        obj.absX,
			AbsY:        obj.absY,
			EditAs:      obj.editAs,
			Hidden:      obj.hidden,
			PrintObject: shapePrintObj,
			LinkURI:     obj.linkURI,
		}
		if isChild {
			baseShape.ChildX = obj.props.Transform.X
			baseShape.ChildY = obj.props.Transform.Y
			baseShape.ChildW = obj.props.Transform.W
			baseShape.ChildH = obj.props.Transform.H
		}
		switch obj.kind {
		case xlsxDrawSmartArt:
			baseShape.Kind = SheetShapeSmartArt
			if pkg != nil && obj.drawingPart != "" {
				baseShape.SmartArt = extractSmartArtParts(pkg, obj.drawingPart, obj.diagramRelIDs)
			}
			return baseShape, baseShape.SmartArt != nil
		case xlsxDrawGroup:
			baseShape.Kind = SheetShapeGroup
			baseShape.Rotation = obj.props.Transform.Rot
			baseShape.FlipH = obj.props.Transform.FlipH
			baseShape.FlipV = obj.props.Transform.FlipV
			if obj.props.Transform.HasChOff {
				baseShape.ChOffX = obj.props.Transform.ChX
				baseShape.ChOffY = obj.props.Transform.ChY
				baseShape.ChExtW = obj.props.Transform.ChW
				baseShape.ChExtH = obj.props.Transform.ChH
			}
			for _, ch := range obj.children {
				if sub, ok := extractOne(ch, true); ok {
					baseShape.Children = append(baseShape.Children, sub)
				}
			}
			return baseShape, true
		case xlsxDrawPic:
			if !isChild {
				return SheetShape{}, false
			}
			baseShape.Kind = SheetShapePicture
			baseShape.Rotation = obj.props.Transform.Rot
			baseShape.FlipH = obj.props.Transform.FlipH
			baseShape.FlipV = obj.props.Transform.FlipV
			baseShape.ImageData = bytes.Clone(obj.imgData)
			baseShape.ImageFormat = obj.imgFormat
			return baseShape, len(baseShape.ImageData) > 0
		case xlsxDrawShape, xlsxDrawCxn:
		default:
			return SheetShape{}, false
		}
		sp := obj.props
		phClr := xlsxApplyShapeStyleRef(&sp, obj.styleRef, ts)
		sh := baseShape
		if obj.kind == xlsxDrawCxn {
			sh.Kind = SheetShapeConnector
		} else {
			sh.Kind = SheetShapeStandard
		}
		sh.PresetGeom = sp.PresetGeom
		sh.Rotation = sp.Transform.Rot
		sh.FlipH = sp.Transform.FlipH
		sh.FlipV = sp.Transform.FlipV
		sh.Scene3D = dmlScene3DToPublic(sp.Scene3D)
		sh.Shape3D = dmlShape3DToPublic(sp.Shape3D, th, nil)
		sh.Text = obj.plainText
		sh.CustomGeomXML = bytes.Clone(obj.customGeomXML)
		if obj.stCxn != nil {
			cx := *obj.stCxn
			sh.StCxn = &cx
		}
		if obj.endCxn != nil {
			cx := *obj.endCxn
			sh.EndCxn = &cx
		}
		if len(sp.AdjustValues) > 0 {
			sh.AdjustValues = make(map[string]int64, len(sp.AdjustValues))
			for k, v := range sp.AdjustValues {
				sh.AdjustValues[k] = int64(math.Round(v))
			}
		}
		sh.Effects = dmlEffectsToSceneEffects(sp.Effects, th, nil, phClr)
		if sh.PresetGeom == "" && len(sh.CustomGeomXML) == 0 {
			if obj.kind == xlsxDrawCxn {
				sh.PresetGeom = "line"
			} else {
				sh.PresetGeom = "rect"
			}
		}
		if sp.Fill.Kind == dmlFillSolid {
			if c, ok := th.resolveColor(sp.Fill.Color, nil, phClr); ok {
				sh.FillColor = &c
				fp := SolidScenePaint(c)
				sh.FillPaint = &fp
			}
		} else if sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern {
			fp := dmlFillToScenePaint(sp.Fill, gfxgo.RectXYWH(0, 0, max(obj.width, 100), max(obj.height, 100)), th, nil, phClr)
			if fp.Kind != ScenePaintNone {
				sh.FillPaint = &fp
			}
		} else if sp.Fill.Kind == dmlFillBlip && sp.Fill.BlipRID != "" {
			if rawImg, fmtName, ok := resolveBlip(sp.Fill.BlipRID); ok && len(rawImg) > 0 {
				sh.FillPaint = &ScenePaint{
					Kind:        ScenePaintImage,
					ImageData:   rawImg,
					ImageFormat: fmtName,
				}
			}
		}
		if sp.Stroke.HasLine && !sp.Stroke.NoFill {
			sh.LineWidthPt = sp.Stroke.Width
			sh.LineDash = sp.Stroke.PrstDash
			if sp.Stroke.HeadEnd.Type != "" && !strings.EqualFold(sp.Stroke.HeadEnd.Type, "none") {
				sh.HeadEnd = &SceneLineEnd{Type: sp.Stroke.HeadEnd.Type, Width: sp.Stroke.HeadEnd.Width, Length: sp.Stroke.HeadEnd.Length}
			}
			if sp.Stroke.TailEnd.Type != "" && !strings.EqualFold(sp.Stroke.TailEnd.Type, "none") {
				sh.TailEnd = &SceneLineEnd{Type: sp.Stroke.TailEnd.Type, Width: sp.Stroke.TailEnd.Width, Length: sp.Stroke.TailEnd.Length}
			}
			if sp.Stroke.Fill.Kind == dmlFillSolid {
				if c, ok := th.resolveColor(sp.Stroke.Fill.Color, nil, phClr); ok {
					style := "thin"
					if sp.Stroke.Width >= 2.0 {
						style = "thick"
					} else if sp.Stroke.Width >= 1.2 {
						style = "medium"
					}
					sh.Stroke = &CellBorder{Style: style, Color: &c}
				}
			}
		}
		if obj.txBody != nil {
			sh.WordArtPreset = obj.txBody.warpPreset
			if len(obj.txBody.warpAdjusts) > 0 {
				sh.WordArtAdjusts = make(map[string]float64, len(obj.txBody.warpAdjusts))
				for k, v := range obj.txBody.warpAdjusts {
					sh.WordArtAdjusts[k] = v
				}
			}
			if len(obj.txBody.mathFormulas) > 0 {
				sh.MathFormula = obj.txBody.mathFormulas[0]
			}
			switch strings.ToLower(obj.txBody.anchor) {
			case "ctr":
				sh.VAlign = "center"
			case "b":
				sh.VAlign = "bottom"
			case "t":
				sh.VAlign = "top"
			}
			for _, p := range obj.txBody.paras {
				spPara := SlideParagraph{Align: p.align}
				if sh.HAlign == "" && p.align != "" {
					switch strings.ToLower(p.align) {
					case "ctr":
						sh.HAlign = "center"
					case "r":
						sh.HAlign = "right"
					default:
						sh.HAlign = "left"
					}
				}
				for _, r := range p.runs {
					sr := SlideRun{
						Text:       r.text,
						FontFamily: r.fontFamily,
						FontSize:   r.fontSize,
						Bold:       r.bold,
						Italic:     r.italic,
						Underline:  r.underline,
						Strikeout:  r.strikeout,
					}
					if r.hasColor {
						if c, ok := th.resolveColor(r.color, nil, phClr); ok {
							sr.Color = c
							if sh.TextColor == nil {
								c2 := c
								sh.TextColor = &c2
							}
						}
					}
					if r.fontFamily != "" && sh.FontFamily == "" {
						sh.FontFamily = r.fontFamily
					}
					if r.fontSize > 0 && sh.FontSize == 0 {
						sh.FontSize = r.fontSize
					}
					if r.bold {
						sh.Bold = true
					}
					spPara.Runs = append(spPara.Runs, sr)
				}
				sh.Paragraphs = append(sh.Paragraphs, spPara)
			}
		}
		return sh, true
	}
	var out []SheetShape
	for _, obj := range objs {
		if sh, ok := extractOne(obj, false); ok {
			out = append(out, sh)
		}
	}
	return out
}

// xlsxExtractSheetChartsFromDrawings 从已解析绘图对象中提取图表部件并按主题反序列化为公开SheetChart切片
// 入参: pkg 只读OPC容器包, objs 统一绘图对象切片, theme 主题配色数据
// 返回: []SheetChart 公开锚定图表切片
func xlsxExtractSheetChartsFromDrawings(pkg *opcPackage, objs []xlsxDrawingObject, theme *themeData) []SheetChart {
	if pkg == nil || len(objs) == 0 {
		return nil
	}
	var out []SheetChart
	for _, obj := range objs {
		if obj.kind != xlsxDrawChart || obj.chartPart == "" {
			continue
		}
		raw, err := pkg.readPart(obj.chartPart)
		if err != nil || len(raw) == 0 {
			continue
		}
		ch, err := parsePublicChartXMLWithTheme(raw, theme)
		if err != nil || ch == nil {
			continue
		}
		if usPart := chartResolveUserShapesPart(pkg, obj.chartPart, raw); usPart != "" {
			if usRaw, uerr := pkg.readPart(usPart); uerr == nil && len(usRaw) > 0 {
				ch.UserShapesXML = bytes.Clone(usRaw)
				chartRecordOrigFingerprints(ch)
			}
		}
		var chPrintObj *bool
		if obj.noPrint {
			f := false
			chPrintObj = &f
		}
		out = append(out, SheetChart{
			Name:        obj.name,
			FromCol:     obj.fromCol,
			FromRow:     obj.fromRow,
			FromColOff:  obj.fromColOff,
			FromRowOff:  obj.fromRowOff,
			ToCol:       obj.toCol,
			ToRow:       obj.toRow,
			ToColOff:    obj.toColOff,
			ToRowOff:    obj.toRowOff,
			Width:       obj.width,
			Height:      obj.height,
			OneCell:     obj.anchorMode == 1,
			Absolute:    obj.anchorMode == 2,
			AbsX:        obj.absX,
			AbsY:        obj.absY,
			EditAs:      obj.editAs,
			Hidden:      obj.hidden,
			PrintObject: chPrintObj,
			Chart:       ch,
		})
	}
	return out
}

// xlsxCloneRichRuns 深拷贝富文本片段切片及其颜色与主题色指针
// 入参: runs 源富文本片段切片
// 返回: []CellRichRun 深拷贝后的富文本片段切片
func xlsxCloneRichRuns(runs []CellRichRun) []CellRichRun {
	if len(runs) == 0 {
		return nil
	}
	out := make([]CellRichRun, len(runs))
	for i, r := range runs {
		if r.Color != nil {
			c := *r.Color
			r.Color = &c
		}
		if r.ThemeColor != nil {
			tc := *r.ThemeColor
			r.ThemeColor = &tc
		}
		out[i] = r
	}
	return out
}

// xlsxCloneConditionalFormatStyle 深拷贝条件格式差分样式及其全部指针字段
// 入参: st 源差分样式指针
// 返回: *ConditionalFormatStyle 深拷贝后的差分样式指针
func xlsxCloneConditionalFormatStyle(st *ConditionalFormatStyle) *ConditionalFormatStyle {
	if st == nil {
		return nil
	}
	cp := *st
	if st.Bold != nil {
		v := *st.Bold
		cp.Bold = &v
	}
	if st.Italic != nil {
		v := *st.Italic
		cp.Italic = &v
	}
	if st.Underline != nil {
		v := *st.Underline
		cp.Underline = &v
	}
	if st.Strikeout != nil {
		v := *st.Strikeout
		cp.Strikeout = &v
	}
	if st.FontColor != nil {
		c := *st.FontColor
		cp.FontColor = &c
	}
	if st.FillColor != nil {
		c := *st.FillColor
		cp.FillColor = &c
	}
	if st.FillBgColor != nil {
		c := *st.FillBgColor
		cp.FillBgColor = &c
	}
	if st.GradientFill != nil {
		g := *st.GradientFill
		g.Stops = append([]CellGradientStop(nil), st.GradientFill.Stops...)
		cp.GradientFill = &g
	}
	for i := 0; i < 4; i++ {
		if st.Borders[i] != nil {
			b := *st.Borders[i]
			if b.Color != nil {
				c := *b.Color
				b.Color = &c
			}
			cp.Borders[i] = &b
		}
	}
	if st.InsideH != nil {
		b := *st.InsideH
		if b.Color != nil {
			c := *b.Color
			b.Color = &c
		}
		cp.InsideH = &b
	}
	if st.InsideV != nil {
		b := *st.InsideV
		if b.Color != nil {
			c := *b.Color
			b.Color = &c
		}
		cp.InsideV = &b
	}
	if st.Diagonal != nil {
		b := *st.Diagonal
		if b.Color != nil {
			c := *b.Color
			b.Color = &c
		}
		cp.Diagonal = &b
	}
	return &cp
}

// xlsxCloneSortState 深拷贝排序状态及其排序条件列表
// 入参: ss 源排序状态指针
// 返回: *SheetSortState 深拷贝后的排序状态指针
func xlsxCloneSortState(ss *SheetSortState) *SheetSortState {
	if ss == nil {
		return nil
	}
	cp := *ss
	if len(ss.Conditions) > 0 {
		cp.Conditions = make([]SheetSortCondition, len(ss.Conditions))
		for i, c := range ss.Conditions {
			if c.Color != nil {
				clr := *c.Color
				c.Color = &clr
			}
			cp.Conditions[i] = c
		}
	}
	return &cp
}

// xlsxCloneAutoFilter 深拷贝工作表或超级表的完整自动筛选模型
// 入参: af 源自动筛选指针
// 返回: *SheetAutoFilter 深拷贝后的自动筛选指针
func xlsxCloneAutoFilter(af *SheetAutoFilter) *SheetAutoFilter {
	if af == nil {
		return nil
	}
	cp := SheetAutoFilter{
		Ref:       af.Ref,
		SortState: xlsxCloneSortState(af.SortState),
	}
	if len(af.FilterColumns) > 0 {
		cp.FilterColumns = make([]SheetFilterColumn, len(af.FilterColumns))
		for i, fc := range af.FilterColumns {
			fcCopy := fc
			if fc.ShowButton != nil {
				v := *fc.ShowButton
				fcCopy.ShowButton = &v
			}
			fcCopy.Values = append([]string(nil), fc.Values...)
			fcCopy.DateGroups = append([]SheetFilterDateGroup(nil), fc.DateGroups...)
			fcCopy.CustomFilters = append([]SheetFilterCustomCriterion(nil), fc.CustomFilters...)
			if fc.Top10 != nil {
				t := *fc.Top10
				fcCopy.Top10 = &t
			}
			if fc.DynamicFilter != nil {
				d := *fc.DynamicFilter
				fcCopy.DynamicFilter = &d
			}
			if fc.ColorFilter != nil {
				c := *fc.ColorFilter
				if fc.ColorFilter.Color != nil {
					clr := *fc.ColorFilter.Color
					c.Color = &clr
				}
				fcCopy.ColorFilter = &c
			}
			if fc.IconFilter != nil {
				ic := *fc.IconFilter
				fcCopy.IconFilter = &ic
			}
			cp.FilterColumns[i] = fcCopy
		}
	}
	return &cp
}

// xlsxCloneSheet 深拷贝Sheet完整结构并隔离源绘图与查询表透传路径，防止克隆表与原表共享同一drawingN.xml
// 入参: s 源工作表指针
// 返回: *Sheet 深拷贝后的工作表指针
func xlsxCloneSheet(s *Sheet) *Sheet {
	return xlsxCloneSheetWithOrigin(s, false)
}

// xlsxCloneSheetWithOrigin 深拷贝Sheet完整结构并按preserveOrig决定是否保留源包绘图与查询表快照
// 入参: s 源工作表指针, preserveOrig 是否保留源包透传路径与只读快照
// 返回: *Sheet 深拷贝后的工作表指针
func xlsxCloneSheetWithOrigin(s *Sheet, preserveOrig bool) *Sheet {
	if s == nil {
		return nil
	}
	out := &Sheet{
		Name:                   s.Name,
		CodeName:               s.CodeName,
		Hidden:                 s.Hidden,
		VeryHidden:             s.VeryHidden,
		IsChartSheet:           s.IsChartSheet,
		ColWidths:              make(map[int]float64, len(s.ColWidths)),
		RowHeights:             make(map[int]float64, len(s.RowHeights)),
		HiddenCols:             make(map[int]bool, len(s.HiddenCols)),
		HiddenRows:             make(map[int]bool, len(s.HiddenRows)),
		CollapsedCols:          make(map[int]bool, len(s.CollapsedCols)),
		CollapsedRows:          make(map[int]bool, len(s.CollapsedRows)),
		CustomRowHeights:       make(map[int]bool, len(s.CustomRowHeights)),
		ColStyles:              make(map[int]*CellStyle, len(s.ColStyles)),
		RowStyles:              make(map[int]*CellStyle, len(s.RowStyles)),
		ColOutlineLevels:       make(map[int]int, len(s.ColOutlineLevels)),
		RowOutlineLevels:       make(map[int]int, len(s.RowOutlineLevels)),
		DefaultColWidth:        s.DefaultColWidth,
		BaseColWidthChars:      s.BaseColWidthChars,
		DefaultRowHeight:       s.DefaultRowHeight,
		DefaultRowHeightCustom: s.DefaultRowHeightCustom,
		ZeroHeight:             s.ZeroHeight,
		ThickTop:               s.ThickTop,
		ThickBottom:            s.ThickBottom,
		Merges:                 append([]CellRange(nil), s.Merges...),
		PageSetup:              s.PageSetup,
		View:                   s.View,
		Images:                 make([]SheetImage, len(s.Images)),
		Shapes:                 make([]SheetShape, len(s.Shapes)),
		Charts:                 make([]SheetChart, len(s.Charts)),
		Comments:               make([]SheetComment, len(s.Comments)),
		Tables:                 make([]SheetTable, len(s.Tables)),
		PivotTables:            make([]PivotTable, len(s.PivotTables)),
		ConditionalFormats:     make([]ConditionalFormatting, len(s.ConditionalFormats)),
		DataValidations:        make([]DataValidation, len(s.DataValidations)),
		SparklineGroups:        make([]SparklineGroup, len(s.SparklineGroups)),
		Slicers:                make([]SheetSlicer, len(s.Slicers)),
		Timelines:              make([]SheetTimeline, len(s.Timelines)),
		FormControls:           make([]SheetFormControl, len(s.FormControls)),
		OLEObjects:             make([]SheetOLEObject, len(s.OLEObjects)),
		ActiveXControls:        make([]SheetActiveXControl, len(s.ActiveXControls)),
		ProtectedRanges:        make([]SheetProtectedRange, len(s.ProtectedRanges)),
		Scenarios:              make([]SheetScenario, len(s.Scenarios)),
		ScenariosCurrent:       s.ScenariosCurrent,
		ScenariosShow:          s.ScenariosShow,
		ScenariosSqRef:         s.ScenariosSqRef,
		IgnoredErrors:          append([]SheetIgnoredError(nil), s.IgnoredErrors...),
		CustomProperties:       make([]SheetCustomProperty, len(s.CustomProperties)),
		QueryTables:            append([]SheetQueryTable(nil), s.QueryTables...),
		BackgroundImage:        append([]byte(nil), s.BackgroundImage...),
		BackgroundFormat:       s.BackgroundFormat,
		RowBreaks:              append([]SheetPageBreak(nil), s.RowBreaks...),
		ColBreaks:              append([]SheetPageBreak(nil), s.ColBreaks...),
		Rows:                   make(map[int]map[int]Cell, len(s.Rows)),
		MaxRow:                 s.MaxRow,
		MaxCol:                 s.MaxCol,
		drawings:               append([]xlsxDrawingObject(nil), s.drawings...),
		vmlShapes:              append([]vmlShape(nil), s.vmlShapes...),
		vmlPartPath:            s.vmlPartPath,
		vmlRaw:                 bytes.Clone(s.vmlRaw),
		srcPartPath:            s.srcPartPath,
		date1904:               s.date1904,
		hasExplicitOrientation: s.hasExplicitOrientation,
		explicitRowHidden:      make(map[int]bool, len(s.explicitRowHidden)),
		autoRowHeights:         make(map[int]bool, len(s.autoRowHeights)),
		colWidthChars:          make(map[int]float64, len(s.colWidthChars)),
		loadedColWidthPt:       make(map[int]float64, len(s.loadedColWidthPt)),
		defaultColWidthChars:   s.defaultColWidthChars,
		loadedDefColWidthPt:    s.loadedDefColWidthPt,
		normalFontFamily:       s.normalFontFamily,
		normalFontSize:         s.normalFontSize,
		loadedImgCount:         s.loadedImgCount,
		loadedShapeCount:       s.loadedShapeCount,
		loadedChartCount:       s.loadedChartCount,
	}
	if preserveOrig {
		out.origSheetID = s.origSheetID
		out.origDrawingPath = s.origDrawingPath
		out.origQueryTablePaths = append([]string(nil), s.origQueryTablePaths...)
		out.origQueryTables = append([]SheetQueryTable(nil), s.origQueryTables...)
		out.origSlicerPaths = append([]string(nil), s.origSlicerPaths...)
		out.origTimelinePaths = append([]string(nil), s.origTimelinePaths...)
	} else {
		out.drawings = nil
		out.loadedImgCount = 0
		out.loadedShapeCount = 0
		out.loadedChartCount = 0
	}
	if len(s.colRangeMetas) > 0 {
		out.colRangeMetas = append([]xlsxColRangeMeta(nil), s.colRangeMetas...)
	}
	if len(s.rangeHyperlinks) > 0 {
		out.rangeHyperlinks = append([]xlsxSheetHyperlink(nil), s.rangeHyperlinks...)
	}
	if s.PageSetup.HeaderFooter.ScaleWithDoc != nil {
		v := *s.PageSetup.HeaderFooter.ScaleWithDoc
		out.PageSetup.HeaderFooter.ScaleWithDoc = &v
	}
	if s.PageSetup.HeaderFooter.AlignWithMargins != nil {
		v := *s.PageSetup.HeaderFooter.AlignWithMargins
		out.PageSetup.HeaderFooter.AlignWithMargins = &v
	}
	if s.PageSetup.AutoPageBreaks != nil {
		v := *s.PageSetup.AutoPageBreaks
		out.PageSetup.AutoPageBreaks = &v
	}
	if s.PageSetup.GridLinesSet != nil {
		v := *s.PageSetup.GridLinesSet
		out.PageSetup.GridLinesSet = &v
	}
	if s.filterHiddenRows != nil {
		out.filterHiddenRows = make(map[int]bool, len(s.filterHiddenRows))
		for k, v := range s.filterHiddenRows {
			out.filterHiddenRows[k] = v
		}
	}
	if s.TabColor != nil {
		tc := *s.TabColor
		out.TabColor = &tc
	}
	if s.OutlineSummaryBelow != nil {
		v := *s.OutlineSummaryBelow
		out.OutlineSummaryBelow = &v
	}
	if s.OutlineSummaryRight != nil {
		v := *s.OutlineSummaryRight
		out.OutlineSummaryRight = &v
	}
	if len(s.colStyleRanges) > 0 {
		out.colStyleRanges = make([]xlsxColStyleRange, len(s.colStyleRanges))
		for i, rng := range s.colStyleRanges {
			rng.style = rng.style.Clone()
			out.colStyleRanges[i] = rng
		}
	}
	if len(s.PageSetup.PrintAreas) > 0 {
		out.PageSetup.PrintAreas = append([]CellRange(nil), s.PageSetup.PrintAreas...)
	}
	if s.View.ShowRowColHeaders != nil {
		v := *s.View.ShowRowColHeaders
		out.View.ShowRowColHeaders = &v
	}
	if s.View.ShowZeros != nil {
		v := *s.View.ShowZeros
		out.View.ShowZeros = &v
	}
	if s.View.ShowOutlineSymbols != nil {
		v := *s.View.ShowOutlineSymbols
		out.View.ShowOutlineSymbols = &v
	}
	if s.Protection != nil {
		pr := *s.Protection
		if s.Protection.SelectLockedCells != nil {
			v := *s.Protection.SelectLockedCells
			pr.SelectLockedCells = &v
		}
		if s.Protection.SelectUnlockedCells != nil {
			v := *s.Protection.SelectUnlockedCells
			pr.SelectUnlockedCells = &v
		}
		pr.Password = bytes.Clone(s.Protection.Password)
		pr.Hash = xlsxCloneProtectionHash(s.Protection.Hash)
		out.Protection = &pr
	}
	if len(s.HeaderFooterImages) > 0 {
		out.HeaderFooterImages = make(map[string]SheetHeaderFooterImage, len(s.HeaderFooterImages))
		for k, img := range s.HeaderFooterImages {
			cp := img
			cp.Data = append([]byte(nil), img.Data...)
			out.HeaderFooterImages[k] = cp
		}
	}
	for i, sh := range s.Shapes {
		out.Shapes[i] = xlsxCloneSheetShape(sh)
	}
	for i, sc := range s.Charts {
		out.Charts[i] = xlsxCloneSheetChart(sc)
	}
	for i, cf := range s.ConditionalFormats {
		cp := ConditionalFormatting{
			SqRef:  cf.SqRef,
			Ranges: append([]CellRange(nil), cf.Ranges...),
			Rules:  make([]ConditionalFormatRule, len(cf.Rules)),
			Pivot:  cf.Pivot,
		}
		for ri, rl := range cf.Rules {
			rc := rl
			rc.Formulas = append([]string(nil), rl.Formulas...)
			rc.Values = make([]ConditionalFormatValue, len(rl.Values))
			for vi, vo := range rl.Values {
				vc := vo
				if vo.GTE != nil {
					v := *vo.GTE
					vc.GTE = &v
				}
				rc.Values[vi] = vc
			}
			rc.Colors = append([]gfxgo.Color(nil), rl.Colors...)
			rc.CustomIcons = append([]ConditionalFormatIcon(nil), rl.CustomIcons...)
			rc.Style = xlsxCloneConditionalFormatStyle(rl.Style)
			if rl.AboveAverage != nil {
				v := *rl.AboveAverage
				rc.AboveAverage = &v
			}
			if rl.DataBarShowValue != nil {
				v := *rl.DataBarShowValue
				rc.DataBarShowValue = &v
			}
			if rl.DataBarBorderColor != nil {
				c := *rl.DataBarBorderColor
				rc.DataBarBorderColor = &c
			}
			if rl.DataBarBorder != nil {
				v := *rl.DataBarBorder
				rc.DataBarBorder = &v
			}
			if rl.DataBarNegColor != nil {
				c := *rl.DataBarNegColor
				rc.DataBarNegColor = &c
			}
			if rl.DataBarNegBorderColor != nil {
				c := *rl.DataBarNegBorderColor
				rc.DataBarNegBorderColor = &c
			}
			if rl.DataBarNegColorSameAsPos != nil {
				v := *rl.DataBarNegColorSameAsPos
				rc.DataBarNegColorSameAsPos = &v
			}
			if rl.DataBarNegBorderSameAsPos != nil {
				v := *rl.DataBarNegBorderSameAsPos
				rc.DataBarNegBorderSameAsPos = &v
			}
			if rl.DataBarAxisColor != nil {
				c := *rl.DataBarAxisColor
				rc.DataBarAxisColor = &c
			}
			if rl.IconSetShowValue != nil {
				v := *rl.IconSetShowValue
				rc.IconSetShowValue = &v
			}
			cp.Rules[ri] = rc
		}
		out.ConditionalFormats[i] = cp
	}
	for i, dv := range s.DataValidations {
		out.DataValidations[i] = xlsxCloneDataValidation(dv)
	}
	for i, sg := range s.SparklineGroups {
		sgc := xlsxCloneSparklineGroup(sg)
		if sg.ManualMin != nil {
			v := *sg.ManualMin
			sgc.ManualMin = &v
		}
		if sg.ManualMax != nil {
			v := *sg.ManualMax
			sgc.ManualMax = &v
		}
		out.SparklineGroups[i] = sgc
	}
	for i, sl := range s.Slicers {
		out.Slicers[i] = xlsxCloneSheetSlicer(sl)
	}
	for i, tl := range s.Timelines {
		out.Timelines[i] = xlsxCloneSheetTimeline(tl)
	}
	for i, fc := range s.FormControls {
		cp := fc
		if fc.PrintObject != nil {
			v := *fc.PrintObject
			cp.PrintObject = &v
		}
		out.FormControls[i] = cp
	}
	for i, ole := range s.OLEObjects {
		cp := ole
		cp.Data = bytes.Clone(ole.Data)
		cp.RawXML = bytes.Clone(ole.RawXML)
		cp.PreviewData = bytes.Clone(ole.PreviewData)
		if ole.PrintObject != nil {
			v := *ole.PrintObject
			cp.PrintObject = &v
		}
		if len(ole.extraRels) > 0 {
			cp.extraRels = make([]xlsxPreservedInlineRel, len(ole.extraRels))
			for j, er := range ole.extraRels {
				er.data = bytes.Clone(er.data)
				cp.extraRels[j] = er
			}
		}
		out.OLEObjects[i] = cp
	}
	for i, ax := range s.ActiveXControls {
		cp := ax
		cp.Data = bytes.Clone(ax.Data)
		cp.RawXML = bytes.Clone(ax.RawXML)
		cp.PreviewData = bytes.Clone(ax.PreviewData)
		if ax.PrintObject != nil {
			v := *ax.PrintObject
			cp.PrintObject = &v
		}
		if len(ax.extraRels) > 0 {
			cp.extraRels = make([]xlsxPreservedInlineRel, len(ax.extraRels))
			for j, er := range ax.extraRels {
				er.data = bytes.Clone(er.data)
				cp.extraRels[j] = er
			}
		}
		out.ActiveXControls[i] = cp
	}
	if len(s.vmlRels) > 0 {
		out.vmlRels = make([]xlsxPreservedInlineRel, len(s.vmlRels))
		for i, vr := range s.vmlRels {
			vr.data = bytes.Clone(vr.data)
			out.vmlRels[i] = vr
		}
	}
	for i, pr := range s.ProtectedRanges {
		cp := pr
		cp.Ranges = append([]CellRange(nil), pr.Ranges...)
		cp.Password = bytes.Clone(pr.Password)
		cp.Hash = xlsxCloneProtectionHash(pr.Hash)
		out.ProtectedRanges[i] = cp
	}
	for i, scItem := range s.Scenarios {
		cp := scItem
		cp.InputCells = append([]SheetScenarioInputCell(nil), scItem.InputCells...)
		out.Scenarios[i] = cp
	}
	for i, cpProp := range s.CustomProperties {
		cp := cpProp
		cp.Data = bytes.Clone(cpProp.Data)
		out.CustomProperties[i] = cp
	}
	for i, pt := range s.PivotTables {
		cp := pt
		cp.Fields = make([]PivotField, len(pt.Fields))
		for fi, f := range pt.Fields {
			fc := f
			fc.Items = append([]string(nil), f.Items...)
			fc.ItemTypes = append([]string(nil), f.ItemTypes...)
			fc.HiddenItems = append([]string(nil), f.HiddenItems...)
			fc.Subtotals = append([]string(nil), f.Subtotals...)
			if f.SortByDataField != nil {
				v := *f.SortByDataField
				fc.SortByDataField = &v
			}
			if f.ShowSubtotals != nil {
				v := *f.ShowSubtotals
				fc.ShowSubtotals = &v
			}
			if f.SubtotalTop != nil {
				v := *f.SubtotalTop
				fc.SubtotalTop = &v
			}
			if f.Grouping != nil {
				g := *f.Grouping
				fc.Grouping = &g
			}
			fc.Filters = append([]PivotFilter(nil), f.Filters...)
			fc.itemSharedIdx = append([]int(nil), f.itemSharedIdx...)
			cp.Fields[fi] = fc
		}
		cp.CalculatedFields = append([]PivotCalculatedField(nil), pt.CalculatedFields...)
		cp.CalculatedItems = append([]PivotCalculatedItem(nil), pt.CalculatedItems...)
		if len(pt.RowItems) > 0 {
			cp.RowItems = make([]PivotAxisItemMeta, len(pt.RowItems))
			for ri, item := range pt.RowItems {
				ic := item
				ic.ItemIDs = append([]int(nil), item.ItemIDs...)
				cp.RowItems[ri] = ic
			}
		}
		if len(pt.ColItems) > 0 {
			cp.ColItems = make([]PivotAxisItemMeta, len(pt.ColItems))
			for ci, item := range pt.ColItems {
				ic := item
				ic.ItemIDs = append([]int(nil), item.ItemIDs...)
				cp.ColItems[ci] = ic
			}
		}
		if len(pt.Formats) > 0 {
			cp.Formats = make([]PivotFormatRule, len(pt.Formats))
			for fi, fr := range pt.Formats {
				fc := fr
				fc.ItemValues = append([]int(nil), fr.ItemValues...)
				cp.Formats[fi] = fc
			}
		}
		if len(pt.ConditionalFormats) > 0 {
			cp.ConditionalFormats = make([]PivotConditionalFormat, len(pt.ConditionalFormats))
			for fi, cf := range pt.ConditionalFormats {
				cfc := cf
				if len(cf.Areas) > 0 {
					cfc.Areas = make([]PivotFormatRule, len(cf.Areas))
					for ai, ar := range cf.Areas {
						arc := ar
						arc.ItemValues = append([]int(nil), ar.ItemValues...)
						cfc.Areas[ai] = arc
					}
				}
				cp.ConditionalFormats[fi] = cfc
			}
		}
		cp.RowFields = append([]int(nil), pt.RowFields...)
		cp.ColFields = append([]int(nil), pt.ColFields...)
		cp.PageFields = append([]int(nil), pt.PageFields...)
		cp.DataFields = append([]PivotDataField(nil), pt.DataFields...)
		if pt.RowGrandTotals != nil {
			v := *pt.RowGrandTotals
			cp.RowGrandTotals = &v
		}
		if pt.ColGrandTotals != nil {
			v := *pt.ColGrandTotals
			cp.ColGrandTotals = &v
		}
		if len(pt.PageFilterValues) > 0 {
			cp.PageFilterValues = make(map[int]string, len(pt.PageFilterValues))
			for k, v := range pt.PageFilterValues {
				cp.PageFilterValues[k] = v
			}
		}
		if len(pt.PageFilterMultiValues) > 0 {
			cp.PageFilterMultiValues = make(map[int][]string, len(pt.PageFilterMultiValues))
			for k, v := range pt.PageFilterMultiValues {
				cp.PageFilterMultiValues[k] = append([]string(nil), v...)
			}
		}
		if !preserveOrig {
			cp.origPartPath = ""
			cp.origCachePath = ""
			cp.origCacheRecPath = ""
			cp.origModified = true
		}
		out.PivotTables[i] = cp
	}
	if s.Pane != nil {
		p := *s.Pane
		out.Pane = &p
	}
	if s.AutoFilter != nil {
		out.AutoFilter = xlsxCloneAutoFilter(s.AutoFilter)
	}
	for k, v := range s.ColWidths {
		out.ColWidths[k] = v
	}
	for k, v := range s.RowHeights {
		out.RowHeights[k] = v
	}
	for k, v := range s.HiddenCols {
		out.HiddenCols[k] = v
	}
	for k, v := range s.HiddenRows {
		out.HiddenRows[k] = v
	}
	for k, v := range s.CollapsedCols {
		out.CollapsedCols[k] = v
	}
	for k, v := range s.CollapsedRows {
		out.CollapsedRows[k] = v
	}
	for k, v := range s.CustomRowHeights {
		out.CustomRowHeights[k] = v
	}
	for k, v := range s.ColStyles {
		out.ColStyles[k] = v.Clone()
	}
	for k, v := range s.RowStyles {
		out.RowStyles[k] = v.Clone()
	}
	for k, v := range s.ColOutlineLevels {
		out.ColOutlineLevels[k] = v
	}
	for k, v := range s.RowOutlineLevels {
		out.RowOutlineLevels[k] = v
	}
	for k, v := range s.explicitRowHidden {
		out.explicitRowHidden[k] = v
	}
	for k, v := range s.autoRowHeights {
		out.autoRowHeights[k] = v
	}
	for k, v := range s.colWidthChars {
		out.colWidthChars[k] = v
	}
	for k, v := range s.loadedColWidthPt {
		out.loadedColWidthPt[k] = v
	}
	for i, img := range s.Images {
		out.Images[i] = xlsxCloneSheetImage(img)
	}
	for i, cm := range s.Comments {
		cm.RichText = xlsxCloneRichRuns(cm.RichText)
		cm.Mentions = append([]SheetCommentMention(nil), cm.Mentions...)
		if cm.Visible != nil {
			v := *cm.Visible
			cm.Visible = &v
		}
		out.Comments[i] = cm
	}
	for i, tbl := range s.Tables {
		out.Tables[i] = xlsxCloneSheetTable(tbl, preserveOrig)
	}
	for r, cols := range s.Rows {
		rowCopy := make(map[int]Cell, len(cols))
		for c, cell := range cols {
			cell.Style = cell.Style.Clone()
			cell.RichText = xlsxCloneRichRuns(cell.RichText)
			if cell.NumColor != nil {
				nc := *cell.NumColor
				cell.NumColor = &nc
			}
			if cell.Image != nil {
				ci := *cell.Image
				ci.Data = append([]byte(nil), cell.Image.Data...)
				cell.Image = &ci
			}
			if len(cell.RichFields) > 0 {
				rf := make(map[string]string, len(cell.RichFields))
				for rk, rv := range cell.RichFields {
					rf[rk] = rv
				}
				cell.RichFields = rf
			}
			cell.RichValue = xlsxCloneCellRichValue(cell.RichValue)
			if preserveOrig {
				cell.origRichValue = xlsxCloneCellRichValue(cell.origRichValue)
			} else {
				cell.origRichValue = nil
			}
			if preserveOrig && len(cell.origRichFields) > 0 {
				orf := make(map[string]string, len(cell.origRichFields))
				for rk, rv := range cell.origRichFields {
					orf[rk] = rv
				}
				cell.origRichFields = orf
			} else if !preserveOrig {
				cell.origRichFields = nil
			}
			rowCopy[c] = cell
		}
		out.Rows[r] = rowCopy
	}
	if preserveOrig {
		if len(s.origImages) > 0 {
			out.origImages = make([]SheetImage, len(s.origImages))
			for i, img := range s.origImages {
				out.origImages[i] = xlsxCloneSheetImage(img)
			}
		}
		if len(s.origShapes) > 0 {
			out.origShapes = make([]SheetShape, len(s.origShapes))
			for i, sh := range s.origShapes {
				out.origShapes[i] = xlsxCloneSheetShape(sh)
			}
		}
		if len(s.origCharts) > 0 {
			out.origCharts = make([]SheetChart, len(s.origCharts))
			for i, sc := range s.origCharts {
				out.origCharts[i] = xlsxCloneSheetChart(sc)
			}
		}
		if len(s.origSlicers) > 0 {
			out.origSlicers = make([]SheetSlicer, len(s.origSlicers))
			for i, sl := range s.origSlicers {
				out.origSlicers[i] = xlsxCloneSheetSlicer(sl)
			}
		}
		if len(s.origTimelines) > 0 {
			out.origTimelines = make([]SheetTimeline, len(s.origTimelines))
			for i, tl := range s.origTimelines {
				out.origTimelines[i] = xlsxCloneSheetTimeline(tl)
			}
		}
	}
	return out
}

// xlsxCellLineMetrics 同时计算拉丁与东亚字体行度量并取两者最大ascent、descent与lineHeight
// 入参: fonts 字体目录, lat 拉丁字体族名, ea 东亚字体族名, bold 是否加粗, italic 是否斜体, fontSize 字号磅值
// 返回: float64 上行高度ascent, float64 下行深度descent, float64 综合行高lineHeight
func xlsxCellLineMetrics(fonts *fontCatalog, lat, ea string, bold, italic bool, fontSize float64) (float64, float64, float64) {
	asc, desc, gap := fonts.lineMetrics(lat, bold, italic, fontSize)
	if ea != "" && ea != lat {
		eAsc, eDesc, eGap := fonts.lineMetrics(ea, bold, italic, fontSize)
		if eAsc > asc {
			asc = eAsc
		}
		if eDesc > desc {
			desc = eDesc
		}
		if eGap > gap {
			gap = eGap
		}
	}
	lineH := asc + desc + gap
	return asc, desc, lineH
}

// xlsxCanWrapFormattedNumber 判断数值或日期单元格格式化结果是否含显式换行符以允许折行（窄列默认显示###）
// 入参: displayText 格式化后显示文本, numFmt 生效的数字格式码
// 返回: bool 是否允许自动折行
func xlsxCanWrapFormattedNumber(displayText, numFmt string) bool {
	if strings.ContainsRune(displayText, '\n') {
		return true
	}
	if strings.ContainsRune(numFmt, '\n') {
		return true
	}
	return false
}

// xlsxFormatDatePartDBNum 将日期时间数值分量按宽度与DBNum模式格式化，DBNum1/2区分年份逐位与月日时分秒中文进位
// 入参: val 数值分量, width 最小数字宽度, dbNum DBNum转换模式, isYear 是否为公历年份分量
// 返回: string 格式化后的日期时间分量文本
func xlsxFormatDatePartDBNum(val, width, dbNum int, isYear bool) string {
	var raw string
	switch width {
	case 4:
		raw = fmt.Sprintf("%04d", val)
	case 2:
		raw = fmt.Sprintf("%02d", val)
	default:
		raw = strconv.Itoa(val)
	}
	if dbNum <= 0 {
		return raw
	}
	if dbNum == 3 || isYear {
		return xlsxReplaceDigitsDBNum(raw, dbNum)
	}
	return xlsxConvertIntegerDBNum(strconv.Itoa(val), dbNum)
}

// xlsxResolveEastAsiaEra 按年月日与东亚区域标识解析和历、民国历或公元纪年名称及纪年年数
// 入参: year 公历年, month 月份(1..12), day 日(1..31), eraLocale 东亚纪年区域标识
// 返回: string 单字/首字母简称g, string 中等简称gg, string 完整年号ggg, int 纪年年数, bool 是否命中有效纪年
func xlsxResolveEastAsiaEra(year, month, day int, eraLocale string) (string, string, string, int, bool) {
	if eraLocale == "cn" {
		if year <= 0 {
			return "公元前", "公元前", "公元前", 1 - year, true
		}
		return "公元", "公元", "公元", year, true
	}
	if eraLocale == "tw" {
		if year >= 1912 {
			return "民", "民", "中華民國", year - 1911, true
		}
		return "民前", "民前", "民國前", 1912 - year, true
	}
	ymd := year*10000 + month*100 + day
	switch {
	case ymd >= 20190501:
		return "R", "令", "令和", year - 2018, true
	case ymd >= 19890108:
		return "H", "平", "平成", year - 1988, true
	case ymd >= 19261225:
		return "S", "昭", "昭和", year - 1925, true
	case ymd >= 19120730:
		return "T", "大", "大正", year - 1911, true
	case ymd >= 18680125:
		return "M", "明", "明治", year - 1867, true
	}
	return "", "", "", year, false
}

// Clone 深拷贝CellStyle及其所有颜色、渐变、边框、对角线与保护标志指针子字段
// 返回: *CellStyle 深拷贝后的独立单元格样式指针
func (st *CellStyle) Clone() *CellStyle {
	if st == nil {
		return nil
	}
	cp := *st
	if st.FontColor != nil {
		c := *st.FontColor
		cp.FontColor = &c
	}
	if st.FontThemeColor != nil {
		tc := *st.FontThemeColor
		cp.FontThemeColor = &tc
	}
	if st.FillColor != nil {
		c := *st.FillColor
		cp.FillColor = &c
	}
	if st.FillThemeColor != nil {
		tc := *st.FillThemeColor
		cp.FillThemeColor = &tc
	}
	if st.FillBgColor != nil {
		c := *st.FillBgColor
		cp.FillBgColor = &c
	}
	if st.GradientFill != nil {
		g := *st.GradientFill
		g.Stops = append([]CellGradientStop(nil), st.GradientFill.Stops...)
		cp.GradientFill = &g
	}
	for i := 0; i < 4; i++ {
		cp.Borders[i] = xlsxCloneBorder(st.Borders[i])
	}
	cp.Diagonal = xlsxCloneBorder(st.Diagonal)
	if st.Locked != nil {
		v := *st.Locked
		cp.Locked = &v
	}
	if st.Hidden != nil {
		v := *st.Hidden
		cp.Hidden = &v
	}
	cp.OpenType = cloneOpenTypeFeaturesPtr(st.OpenType)
	return &cp
}

// Merge 返回当前样式的深拷贝并将override中非零与非nil属性深拷贝叠加覆盖
// 入参: override 覆盖叠加样式指针
// 返回: *CellStyle 合并后的新单元格样式指针
func (st *CellStyle) Merge(override *CellStyle) *CellStyle {
	if st == nil {
		return override.Clone()
	}
	out := st.Clone()
	if override == nil {
		return out
	}
	if override.FontFamily != "" {
		out.FontFamily = override.FontFamily
		out.hasExplicitFnt = true
	}
	if override.FontScheme != "" {
		out.FontScheme = override.FontScheme
	}
	if override.FontSize > 0 {
		out.FontSize = override.FontSize
		out.hasExplicitFnt = true
	}
	if override.Bold {
		out.Bold = true
		out.hasExplicitFnt = true
	}
	if override.Italic {
		out.Italic = true
		out.hasExplicitFnt = true
	}
	if override.Underline {
		out.Underline = true
		out.hasExplicitFnt = true
	}
	if override.UnderlineStyle != "" {
		out.UnderlineStyle = override.UnderlineStyle
	}
	if override.Strikeout {
		out.Strikeout = true
		out.hasExplicitFnt = true
	}
	if override.VertAlign != "" {
		out.VertAlign = override.VertAlign
	}
	if override.FontColor != nil {
		c := *override.FontColor
		out.FontColor = &c
		out.FontThemeColor = nil
		out.hasExplicitFnt = true
	}
	if override.FontThemeColor != nil {
		tc := *override.FontThemeColor
		out.FontThemeColor = &tc
	}
	if override.FillColor != nil {
		c := *override.FillColor
		out.FillColor = &c
		out.FillThemeColor = nil
	}
	if override.FillThemeColor != nil {
		tc := *override.FillThemeColor
		out.FillThemeColor = &tc
	}
	if override.FillBgColor != nil {
		c := *override.FillBgColor
		out.FillBgColor = &c
	}
	if override.FillPattern != "" {
		out.FillPattern = override.FillPattern
	}
	if override.GradientFill != nil {
		g := *override.GradientFill
		g.Stops = append([]CellGradientStop(nil), override.GradientFill.Stops...)
		out.GradientFill = &g
	}
	if override.HAlign != "" {
		out.HAlign = override.HAlign
	}
	if override.VAlign != "" {
		out.VAlign = override.VAlign
	}
	if override.WrapText {
		out.WrapText = true
	}
	if override.TextRotation != 0 {
		out.TextRotation = override.TextRotation
	}
	if override.Indent != 0 {
		out.Indent = override.Indent
	}
	if override.ShrinkToFit {
		out.ShrinkToFit = true
	}
	if override.JustifyLastLine {
		out.JustifyLastLine = true
	}
	if override.ReadingOrder != 0 {
		out.ReadingOrder = override.ReadingOrder
	}
	if override.NumFmt != "" {
		out.NumFmt = override.NumFmt
		out.NumFmtID = override.NumFmtID
	} else if override.NumFmtID != 0 {
		out.NumFmtID = override.NumFmtID
		out.NumFmt = ""
	}
	for i := 0; i < 4; i++ {
		if override.Borders[i] != nil {
			out.Borders[i] = xlsxCloneBorder(override.Borders[i])
		}
	}
	if override.Diagonal != nil {
		out.Diagonal = xlsxCloneBorder(override.Diagonal)
	}
	if override.DiagonalUp {
		out.DiagonalUp = true
	}
	if override.DiagonalDown {
		out.DiagonalDown = true
	}
	if override.Locked != nil {
		v := *override.Locked
		out.Locked = &v
	}
	if override.Hidden != nil {
		v := *override.Hidden
		out.Hidden = &v
	}
	if override.OpenType != nil {
		out.OpenType = cloneOpenTypeFeaturesPtr(override.OpenType)
	}
	if override.Lang != "" {
		out.Lang = override.Lang
	}
	if override.hasExplicitFnt {
		out.hasExplicitFnt = true
	}
	return out
}

// VerifyPassword 校验给定口令是否匹配工作簿结构保护哈希
// 入参: password 待校验明文口令字节
// 返回: bool 口令是否匹配
func (p *WorkbookProtection) VerifyPassword(password []byte) bool {
	ok, err := p.VerifyPasswordContext(context.Background(), password)
	return err == nil && ok
}

// VerifyPasswordContext 携带上下文校验给定口令是否匹配工作簿结构保护哈希
// 入参: ctx 取消上下文，nil采用Background, password 待校验明文口令字节
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (p *WorkbookProtection) VerifyPasswordContext(ctx context.Context, password []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if p == nil {
		return false, nil
	}
	return verifyProtectionPasswordContext(ctx, password, p.Hash)
}

// VerifyPassword 校验给定口令是否匹配工作簿修改保护哈希
// 入参: password 待校验明文口令字节
// 返回: bool 口令是否匹配
func (f *WorkbookFileSharing) VerifyPassword(password []byte) bool {
	ok, err := f.VerifyPasswordContext(context.Background(), password)
	return err == nil && ok
}

// VerifyPasswordContext 携带上下文校验给定口令是否匹配工作簿修改保护哈希
// 入参: ctx 取消上下文，nil采用Background, password 待校验明文口令字节
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (f *WorkbookFileSharing) VerifyPasswordContext(ctx context.Context, password []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if f == nil {
		return false, nil
	}
	return verifyProtectionPasswordContext(ctx, password, f.Hash)
}

// VerifyPassword 校验给定口令是否匹配工作表保护哈希
// 入参: password 待校验明文口令字节
// 返回: bool 口令是否匹配
func (p *SheetProtection) VerifyPassword(password []byte) bool {
	ok, err := p.VerifyPasswordContext(context.Background(), password)
	return err == nil && ok
}

// VerifyPasswordContext 携带上下文校验给定口令是否匹配工作表保护哈希
// 入参: ctx 取消上下文，nil采用Background, password 待校验明文口令字节
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (p *SheetProtection) VerifyPasswordContext(ctx context.Context, password []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if p == nil {
		return false, nil
	}
	return verifyProtectionPasswordContext(ctx, password, p.Hash)
}

// String 返回单元格原始值语义类型的规范小写名称
// 返回: string 单元格类型名称
func (t CellValueType) String() string {
	switch t {
	case CellEmpty:
		return "empty"
	case CellString:
		return "string"
	case CellNumber:
		return "number"
	case CellBool:
		return "bool"
	case CellError:
		return "error"
	case CellDate:
		return "date"
	default:
		return fmt.Sprintf("CellValueType(%d)", t)
	}
}

// Workbook 解析并返回XLSX工作簿的完整结构化数据模型
// 返回: *Workbook 完整工作簿模型, error 关闭、格式错误或解析错误
func (r *Reader) Workbook() (*Workbook, error) {
	return r.WorkbookContext(context.Background())
}

// WorkbookContext 携带上下文解析并返回XLSX工作簿的完整结构化数据模型
// 入参: ctx 取消上下文
// 返回: *Workbook 完整工作簿模型, error 取消、关闭、格式错误或解析错误
func (r *Reader) WorkbookContext(ctx context.Context) (*Workbook, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	return r.workbookLocked(ctx)
}

// workbookLocked 在调用方已持有Reader活跃读锁的前提下解析并返回XLSX工作簿模型以防嵌套acquireRead
// 入参: ctx 取消上下文
// 返回: *Workbook 完整工作簿模型, error 取消、格式错误或解析错误
func (r *Reader) workbookLocked(ctx context.Context) (*Workbook, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	xp, ok := r.provider.(*xlsxProvider)
	if !ok || xp == nil {
		return nil, ErrUnsupportedFormat
	}
	wb, err := xp.buildWorkbookContext(ctx, r.pkg.properties())
	if err == nil && wb != nil {
		if xp.sourceFileName != "" {
			wb.FileName = xp.sourceFileName
		} else if r.file != nil {
			wb.FileName = r.file.Name()
		}
	}
	return wb, err
}

// Clone 返回Workbook的独立全量深拷贝副本，与原工作簿互不共享可变切片、映射或指针
// 返回: *Workbook 独立深拷贝的工作簿副本，wb为nil时返回nil
func (wb *Workbook) Clone() *Workbook {
	if wb == nil {
		return nil
	}
	out := &Workbook{
		Properties:             cloneDocProperties(wb.Properties),
		FileName:               wb.FileName,
		CodeName:               wb.CodeName,
		DefinedNames:           append([]DefinedName(nil), wb.DefinedNames...),
		Connections:            xlsxCloneWorkbookConnections(wb.Connections),
		origConnectionsOpenTag: wb.origConnectionsOpenTag,
		Persons:                append([]WorkbookCommentPerson(nil), wb.Persons...),
		CalcChain:              append([]WorkbookCalcChainEntry(nil), wb.CalcChain...),
		ActiveSheet:            wb.ActiveSheet,
		Date1904:               wb.Date1904,
		NormalFontFamily:       wb.NormalFontFamily,
		NormalFontSize:         wb.NormalFontSize,
		normalFontScheme:       wb.normalFontScheme,
		dirtyData:              wb.dirtyData,
	}
	if wb.Theme != nil {
		td := themeDataFromPublic(wb.Theme)
		cpTheme := publicThemeFromData(td)
		cpTheme.RawXML = bytes.Clone(wb.Theme.RawXML)
		out.Theme = cpTheme
	}
	if wb.CalcProps != nil {
		cp := *wb.CalcProps
		out.CalcProps = &cp
	}
	if wb.View != nil {
		wv := *wb.View
		if wb.View.ShowHorizontalScroll != nil {
			v := *wb.View.ShowHorizontalScroll
			wv.ShowHorizontalScroll = &v
		}
		if wb.View.ShowVerticalScroll != nil {
			v := *wb.View.ShowVerticalScroll
			wv.ShowVerticalScroll = &v
		}
		if wb.View.ShowSheetTabs != nil {
			v := *wb.View.ShowSheetTabs
			wv.ShowSheetTabs = &v
		}
		out.View = &wv
	}
	if len(wb.CustomViews) > 0 {
		out.CustomViews = make([]WorkbookCustomView, len(wb.CustomViews))
		for i, cv := range wb.CustomViews {
			cp := cv
			if cv.IncludePrintSettings != nil {
				v := *cv.IncludePrintSettings
				cp.IncludePrintSettings = &v
			}
			if cv.IncludeHiddenRowCol != nil {
				v := *cv.IncludeHiddenRowCol
				cp.IncludeHiddenRowCol = &v
			}
			if cv.ShowHorizontalScroll != nil {
				v := *cv.ShowHorizontalScroll
				cp.ShowHorizontalScroll = &v
			}
			if cv.ShowVerticalScroll != nil {
				v := *cv.ShowVerticalScroll
				cp.ShowVerticalScroll = &v
			}
			if cv.ShowSheetTabs != nil {
				v := *cv.ShowSheetTabs
				cp.ShowSheetTabs = &v
			}
			if cv.ShowFormulaBar != nil {
				v := *cv.ShowFormulaBar
				cp.ShowFormulaBar = &v
			}
			if cv.ShowStatusbar != nil {
				v := *cv.ShowStatusbar
				cp.ShowStatusbar = &v
			}
			out.CustomViews[i] = cp
		}
	}
	if len(wb.ExternalLinks) > 0 {
		out.ExternalLinks = make([]WorkbookExternalLink, len(wb.ExternalLinks))
		for i, el := range wb.ExternalLinks {
			cp := WorkbookExternalLink{
				Index:  el.Index,
				Target: el.Target,
				Sheets: make([]WorkbookExternalLinkSheet, len(el.Sheets)),
			}
			for si, es := range el.Sheets {
				esCopy := WorkbookExternalLinkSheet{
					Name:  es.Name,
					Cells: make(map[int]map[int]Cell, len(es.Cells)),
				}
				for r, cols := range es.Cells {
					rc := make(map[int]Cell, len(cols))
					for c, cell := range cols {
						cell.Style = cell.Style.Clone()
						cell.RichText = xlsxCloneRichRuns(cell.RichText)
						if cell.NumColor != nil {
							nc := *cell.NumColor
							cell.NumColor = &nc
						}
						if cell.Image != nil {
							ci := *cell.Image
							ci.Data = bytes.Clone(cell.Image.Data)
							cell.Image = &ci
						}
						if len(cell.RichFields) > 0 {
							rf := make(map[string]string, len(cell.RichFields))
							for k, v := range cell.RichFields {
								rf[k] = v
							}
							cell.RichFields = rf
						}
						rc[c] = cell
					}
					esCopy.Cells[r] = rc
				}
				cp.Sheets[si] = esCopy
			}
			out.ExternalLinks[i] = cp
		}
	}
	if len(wb.NamedStyles) > 0 {
		out.NamedStyles = make([]WorkbookNamedStyle, len(wb.NamedStyles))
		for i, ns := range wb.NamedStyles {
			cp := ns
			cp.Style = ns.Style.Clone()
			out.NamedStyles[i] = cp
		}
	}
	if len(wb.CustomTableStyles) > 0 {
		out.CustomTableStyles = make([]WorkbookTableStyle, len(wb.CustomTableStyles))
		for i, ts := range wb.CustomTableStyles {
			cp := WorkbookTableStyle{
				Name:     ts.Name,
				Pivot:    ts.Pivot,
				Table:    ts.Table,
				Elements: make(map[string]ConditionalFormatStyle, len(ts.Elements)),
			}
			for k, v := range ts.Elements {
				if cloned := xlsxCloneConditionalFormatStyle(&v); cloned != nil {
					cp.Elements[k] = *cloned
				}
			}
			if len(ts.ElementSizes) > 0 {
				cp.ElementSizes = make(map[string]int, len(ts.ElementSizes))
				for k, v := range ts.ElementSizes {
					cp.ElementSizes[k] = v
				}
			}
			out.CustomTableStyles[i] = cp
		}
	}
	if wb.IndexedColors != nil {
		pal := *wb.IndexedColors
		out.IndexedColors = &pal
	}
	if wb.Protection != nil {
		wp := *wb.Protection
		wp.Password = bytes.Clone(wb.Protection.Password)
		wp.Hash = xlsxCloneProtectionHash(wb.Protection.Hash)
		out.Protection = &wp
	}
	if wb.FileSharing != nil {
		fs := *wb.FileSharing
		fs.Password = bytes.Clone(wb.FileSharing.Password)
		fs.Hash = xlsxCloneProtectionHash(wb.FileSharing.Hash)
		out.FileSharing = &fs
	}
	if len(wb.srcDxfs) > 0 {
		out.srcDxfs = make([]ConditionalFormatStyle, len(wb.srcDxfs))
		for i := range wb.srcDxfs {
			if cloned := xlsxCloneConditionalFormatStyle(&wb.srcDxfs[i]); cloned != nil {
				out.srcDxfs[i] = *cloned
			}
		}
	}
	if len(wb.Sheets) > 0 {
		out.Sheets = make([]*Sheet, len(wb.Sheets))
		for i, sh := range wb.Sheets {
			if sh != nil {
				cp := sh.Clone()
				cp.wb = out
				out.Sheets[i] = cp
			}
		}
	}
	return out
}

// Layout 直接基于内存Workbook执行完整打印分页排版并返回所有可见工作表的PageScene（零ZIP往返，支持源包与内存编辑对象精准渲染）
// 入参: ctx 取消上下文，nil采用Background, opts 字体、分页与诊断相关阅读选项
// 返回: []*PageScene 全部可见工作表分页场景切片, error 参数、取消或排版错误
func (wb *Workbook) Layout(ctx context.Context, opts ...ReaderOption) ([]*PageScene, error) {
	return wb.LayoutWithOptions(ctx, SheetRenderOptions{}, opts...)
}

// LayoutWithOptions 使用显式SheetRenderOptions直接基于内存Workbook执行完整分页排版（支持视图大纲、连续页码、确定性时钟与文件名回退）
// 入参: ctx 取消上下文，nil采用Background, renderOpts 电子表格场景渲染覆盖选项, opts 字体、分页与诊断相关阅读选项
// 返回: []*PageScene 全部可见工作表分页场景切片, error 参数、取消或排版错误
func (wb *Workbook) LayoutWithOptions(ctx context.Context, renderOpts SheetRenderOptions, opts ...ReaderOption) ([]*PageScene, error) {
	if wb == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	fonts := cfg.sharedFonts
	if fonts == nil && cfg.fontCache != nil {
		fonts = cfg.fontCache.catalogFor(cfg.warning)
	}
	if fonts == nil {
		fonts = newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
	}
	var td *themeData
	var ts *xlsxThemeStyle
	if wb.Theme != nil {
		if len(wb.Theme.RawXML) > 0 {
			ts = xlsxParseThemeStyle(wb.Theme.RawXML)
		}
		td = themeDataFromPublic(wb.Theme)
		if ts == nil {
			ts = &xlsxThemeStyle{theme: td}
		} else {
			ts.theme = td
		}
	} else if len(wb.origThemeRaw) > 0 {
		ts = xlsxParseThemeStyle(wb.origThemeRaw)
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
	forceAll := wb.dirtyData || (wb.CalcProps != nil && wb.CalcProps.FullCalcOnLoad)
	if err := xlsxEvalWorkbookContextWithConfig(ctx, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProps, forceAll, wb.IndexedColors, evalConfig{clock: renderOpts.Clock}); err != nil {
		return nil, err
	}
	sheetAllowed := func(name string) bool {
		if len(cfg.sheetFilter) == 0 {
			return true
		}
		for _, want := range cfg.sheetFilter {
			if MatchSheetName(name, want) {
				return true
			}
		}
		return false
	}
	var visibleIndices []int
	for i, sh := range workSheets {
		if sh == nil || !sheetAllowed(sh.Name) {
			continue
		}
		if !sh.Hidden && !sh.VeryHidden {
			visibleIndices = append(visibleIndices, i)
		}
	}
	if len(visibleIndices) == 0 && len(workSheets) > 0 && len(cfg.sheetFilter) == 0 {
		for i, sh := range workSheets {
			if sh != nil {
				visibleIndices = append(visibleIndices, i)
				break
			}
		}
	}
	evalAutoFilter := cfg.excelEvalFilter
	if renderOpts.EvaluateAutoFilter != nil {
		evalAutoFilter = *renderOpts.EvaluateAutoFilter
	}
	fileName := cfg.sourceFileName
	if strings.TrimSpace(renderOpts.FileName) != "" {
		fileName = renderOpts.FileName
	}
	layOpts := xlsxLayoutOptions{
		fitToWidth:            cfg.excelFitToWidth,
		autoLandscape:         cfg.excelAutoLandscape,
		evaluateAutoFilter:    evalAutoFilter,
		continuousPageNumbers: renderOpts.ContinuousPageNumbers,
		clock:                 renderOpts.Clock,
		fileName:              fileName,
		locale:                renderOpts.Locale,
		dateFormat:            renderOpts.DateFormat,
		timeFormat:            renderOpts.TimeFormat,
	}
	if cfg.excelShowGridLines != nil {
		v := *cfg.excelShowGridLines
		layOpts.showGridLines = &v
	}
	if renderOpts.ShowGridLines != nil {
		v := *renderOpts.ShowGridLines
		layOpts.showGridLines = &v
	}
	if renderOpts.ShowPaneLines != nil {
		v := *renderOpts.ShowPaneLines
		layOpts.showPaneLines = &v
	}
	if renderOpts.ShowOutlineSymbols != nil {
		v := *renderOpts.ShowOutlineSymbols
		layOpts.showOutlineSymbols = &v
	}
	if renderOpts.ShowAutoFilterArrows != nil {
		v := *renderOpts.ShowAutoFilterArrows
		layOpts.showAutoFilterArrows = &v
	}
	if cfg.showComments != nil {
		v := *cfg.showComments
		layOpts.showComments = &v
	}
	pal := wb.IndexedColors
	var memStyles *xlsxStyles
	if len(wb.CustomTableStyles) > 0 || len(wb.srcDxfs) > 0 || wb.IndexedColors != nil {
		memStyles = &xlsxStyles{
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
	}
	layOpts.styles = memStyles
	layouts := make(map[int]*xlsxSheetLayout, len(visibleIndices))
	sheetStart := make(map[int]int, len(visibleIndices))
	var pageRefs []xlsxPageRef
	for _, si := range visibleIndices {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		sh := workSheets[si]
		lay := xlsxComputeSheetLayout(sh, fonts, td, si, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, pal, layOpts)
		layouts[si] = lay
		sheetStart[si] = len(pageRefs)
		for pi := range lay.slices {
			pageRefs = append(pageRefs, xlsxPageRef{sheetIdx: si, sliceIdx: pi})
		}
	}
	docTitle := layOpts.fileName
	if docTitle == "" {
		docTitle = wb.FileName
	}
	materialize := cfg.sceneOutlineMode != SceneOutlineSkip
	scenes := make([]*PageScene, 0, len(pageRefs))
	for i, ref := range pageRefs {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		sh := workSheets[ref.sheetIdx]
		sc := xlsxBuildPageScene(i, ref.sheetIdx, ref.sliceIdx, sh, layouts[ref.sheetIdx], layouts, fonts, ts, wb.srcPkg, memStyles, workSheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, sheetStart, docTitle, layOpts)
		if materialize {
			materializePageSceneOutlines(sc, false)
		}
		scenes = append(scenes, sc)
	}
	return scenes, nil
}

// Clone 返回Sheet的独立全量深拷贝副本，与原工作表互不共享可变切片、映射或指针
// 返回: *Sheet 独立深拷贝的工作表副本，s为nil时返回nil
func (s *Sheet) Clone() *Sheet {
	if s == nil {
		return nil
	}
	return xlsxCloneSheetWithOrigin(s, false)
}

// CommentsAt 返回指定零基行列单元格上的全部批注深拷贝切片
// 入参: row 零基行号, col 零基列号
// 返回: []SheetComment 命中的单元格批注副本切片
func (s *Sheet) CommentsAt(row, col int) []SheetComment {
	if s == nil || row < 0 || col < 0 || len(s.Comments) == 0 {
		return nil
	}
	var out []SheetComment
	for _, cm := range s.Comments {
		if cm.Row == row && cm.Col == col {
			out = append(out, xlsxCloneSheetComment(cm))
		}
	}
	return out
}

// DeleteCommentByID 按批注唯一ID（大小写不敏感）删除匹配批注并返回是否命中删除
// 入参: id 待删除批注ID
// 返回: bool 是否命中并删除批注
func (s *Sheet) DeleteCommentByID(id string) bool {
	if s == nil {
		return false
	}
	want := strings.TrimSpace(id)
	if want == "" {
		return false
	}
	removed := false
	kept := s.Comments[:0]
	for _, cm := range s.Comments {
		if strings.EqualFold(strings.TrimSpace(cm.ID), want) {
			removed = true
			continue
		}
		kept = append(kept, cm)
	}
	s.Comments = kept
	return removed
}

// colWidthAt 查询指定列的宽度（优先查显式逐列映射，未命中再回退压缩列区间）
// 入参: col 零基列号
// 返回: float64 磅值宽度, float64 字符数宽度, float64 加载时磅值基准, bool 是否存在显式列宽
func (s *Sheet) colWidthAt(col int) (float64, float64, float64, bool) {
	if s == nil || col < 0 {
		return 0, 0, 0, false
	}
	if w, ok := s.ColWidths[col]; ok {
		return w, s.colWidthChars[col], s.loadedColWidthPt[col], true
	}
	for i := len(s.colRangeMetas) - 1; i >= 0; i-- {
		rm := s.colRangeMetas[i]
		if col >= rm.minCol && col <= rm.maxCol && rm.hasWidth {
			return rm.widthPt, rm.widthChars, rm.widthPt, true
		}
	}
	return 0, 0, 0, false
}

// colHiddenAt 查询指定列是否隐藏（优先查显式逐列映射，未命中再查压缩列区间）
// 入参: col 零基列号
// 返回: bool 是否隐藏
func (s *Sheet) colHiddenAt(col int) bool {
	if s == nil || col < 0 {
		return false
	}
	if h, ok := s.HiddenCols[col]; ok {
		return h
	}
	for i := len(s.colRangeMetas) - 1; i >= 0; i-- {
		rm := s.colRangeMetas[i]
		if col >= rm.minCol && col <= rm.maxCol {
			return rm.hidden
		}
	}
	return false
}

// colCollapsedAt 查询指定列是否处于大纲折叠状态（优先查显式逐列映射，未命中再查压缩列区间）
// 入参: col 零基列号
// 返回: bool 是否折叠
func (s *Sheet) colCollapsedAt(col int) bool {
	if s == nil || col < 0 {
		return false
	}
	if c, ok := s.CollapsedCols[col]; ok {
		return c
	}
	for i := len(s.colRangeMetas) - 1; i >= 0; i-- {
		rm := s.colRangeMetas[i]
		if col >= rm.minCol && col <= rm.maxCol {
			return rm.collapsed
		}
	}
	return false
}

// colOutlineLevelAt 查询指定列的大纲分组层级（优先查显式逐列映射，未命中再查压缩列区间）
// 入参: col 零基列号
// 返回: int 列大纲层级
func (s *Sheet) colOutlineLevelAt(col int) int {
	if s == nil || col < 0 {
		return 0
	}
	if lv, ok := s.ColOutlineLevels[col]; ok {
		return lv
	}
	for i := len(s.colRangeMetas) - 1; i >= 0; i-- {
		rm := s.colRangeMetas[i]
		if col >= rm.minCol && col <= rm.maxCol {
			return rm.outline
		}
	}
	return 0
}

// Cell 按零基行列坐标安全读取工作表单元格，未命中返回空Cell（自动命中范围超链接表）
// 入参: row 零基行号, col 零基列号
// 返回: Cell 对应坐标的单元格值
func (s *Sheet) Cell(row, col int) Cell {
	if s == nil {
		return Cell{}
	}
	var cell Cell
	if cols, ok := s.Rows[row]; ok {
		cell = cols[col]
	}
	if cell.LinkURI == "" && cell.LinkLocation == "" && len(s.rangeHyperlinks) > 0 {
		for i := len(s.rangeHyperlinks) - 1; i >= 0; i-- {
			hl := s.rangeHyperlinks[i]
			if row >= hl.rng.StartRow && row <= hl.rng.EndRow && col >= hl.rng.StartCol && col <= hl.rng.EndCol {
				cell.LinkURI = hl.uri
				cell.LinkLocation = hl.location
				cell.LinkTooltip = hl.tooltip
				break
			}
		}
	}
	return cell
}

// effectiveCellStyle 按单元格、行、列及列范围优先级解析指定坐标生效的单元格样式
// 入参: r 零基行号, c 零基列号
// 返回: *CellStyle 生效的单元格样式指针，未定义返回nil
func (s *Sheet) effectiveCellStyle(r, c int) *CellStyle {
	cell := s.Cell(r, c)
	if cell.Style != nil {
		return cell.Style
	}
	if rs := s.RowStyles[r]; rs != nil {
		return rs
	}
	if cs := s.ColStyles[c]; cs != nil {
		return cs
	}
	for i := len(s.colStyleRanges) - 1; i >= 0; i-- {
		rng := s.colStyleRanges[i]
		if c >= rng.minCol && c <= rng.maxCol && rng.style != nil {
			return rng.style
		}
	}
	return nil
}

// materializeXf 按字段级继承合并cellStyleXfs基样式与cellXfs增量覆盖生成完整CellStyle
// 入参: idx cellXfs零基样式索引, theme 主题配色数据
// 返回: *CellStyle 解析后的单元格样式指针, int 关联的数字格式编号
func (st *xlsxStyles) materializeXf(idx int, theme *themeData) (*CellStyle, int) {
	if idx < 0 || idx >= len(st.cellXfs) {
		return nil, 0
	}
	xf := st.cellXfs[idx]
	var base xlsxXfDef
	hasBase := xf.xfID >= 0 && xf.xfID < len(st.cellStyleXfs)
	if hasBase {
		base = st.cellStyleXfs[xf.xfID]
	}
	numID := xf.numFmtID
	if hasBase && ((xf.hasApplyNum && !xf.applyNum) || !xf.hasNumID) {
		numID = base.numFmtID
	}
	fontID := xf.fontID
	if hasBase && ((xf.hasApplyFont && !xf.applyFont) || !xf.hasFontID) {
		fontID = base.fontID
	}
	fillID := xf.fillID
	if hasBase && ((xf.hasApplyFill && !xf.applyFill) || !xf.hasFillID) {
		fillID = base.fillID
	}
	borderID := xf.borderID
	if hasBase && ((xf.hasApplyBdr && !xf.applyBdr) || !xf.hasBdrID) {
		borderID = base.borderID
	}
	cs := &CellStyle{
		NumFmt:         st.numFmts[numID],
		NumFmtID:       numID,
		hasExplicitFnt: fontID > 0,
	}
	if xf.xfID > 0 {
		for _, ns := range st.cellStyles {
			if ns.xfID == xf.xfID && ns.name != "" {
				cs.StyleName = ns.name
				break
			}
		}
	}
	if fontID >= 0 && fontID < len(st.fonts) {
		f := st.fonts[fontID]
		cs.FontFamily = f.name
		cs.FontScheme = f.scheme
		cs.FontSize = f.size
		cs.Bold = f.bold
		cs.Italic = f.italic
		cs.Underline = f.underline
		cs.UnderlineStyle = f.underlineStyle
		cs.Strikeout = f.strikeout
		cs.VertAlign = f.vertAlign
		cs.fontColorAuto = f.hasAutoColor
		if f.color != nil {
			c := *f.color
			cs.FontColor = &c
		}
		if f.themeColor != nil {
			tc := *f.themeColor
			cs.FontThemeColor = &tc
		}
	}
	if cs.FontFamily == "" && theme != nil {
		cs.FontFamily = theme.resolveThemeFontForLang("+mn-lt", "latin")
	}
	if cs.FontSize <= 0 {
		cs.FontSize = xlsxDefaultFontSizePt
	}
	if fillID >= 0 && fillID < len(st.fills) {
		fl := st.fills[fillID]
		if fl.grad != nil && len(fl.grad.Stops) > 0 {
			g := *fl.grad
			g.Stops = append([]CellGradientStop(nil), fl.grad.Stops...)
			cs.GradientFill = &g
			c0 := g.Stops[0].Color
			cs.FillColor = &c0
		} else {
			pat := strings.TrimSpace(fl.pattern)
			lowPat := strings.ToLower(pat)
			switch lowPat {
			case "", "none":
			case "solid":
				cs.FillPattern = "solid"
				if fl.fg != nil {
					c := *fl.fg
					cs.FillColor = &c
					if fl.fgThemeClr != nil {
						tc := *fl.fgThemeClr
						cs.FillThemeColor = &tc
					}
				} else if fl.bg != nil {
					c := *fl.bg
					cs.FillColor = &c
				}
			default:
				if !(fillID == 1 && lowPat == "gray125" && fl.fg == nil && fl.bg == nil) {
					cs.FillPattern = pat
					if fl.fg != nil {
						c := *fl.fg
						cs.FillColor = &c
					}
					if fl.bg != nil {
						c := *fl.bg
						cs.FillBgColor = &c
					}
				}
			}
		}
	}
	if borderID >= 0 && borderID < len(st.borders) {
		bd := st.borders[borderID]
		for i := 0; i < 4; i++ {
			if bd.sides[i] != nil {
				b := *bd.sides[i]
				if b.Color != nil {
					c := *b.Color
					b.Color = &c
				}
				if b.ThemeColor != nil {
					tc := *b.ThemeColor
					b.ThemeColor = &tc
				}
				cs.Borders[i] = &b
			}
		}
		if bd.diagonal != nil {
			d := *bd.diagonal
			if d.Color != nil {
				c := *d.Color
				d.Color = &c
			}
			if d.ThemeColor != nil {
				tc := *d.ThemeColor
				d.ThemeColor = &tc
			}
			cs.Diagonal = &d
		}
		cs.DiagonalUp = bd.diagUp
		cs.DiagonalDown = bd.diagDown
	}
	if hasBase && (!base.hasApplyAln || base.applyAln) {
		cs.HAlign = base.hAlign
		cs.VAlign = base.vAlign
		cs.WrapText = base.wrapText
		cs.TextRotation = base.textRot
		cs.Indent = base.indent
		cs.ShrinkToFit = base.shrinkToFit
		cs.JustifyLastLine = base.justifyLastLine
		cs.ReadingOrder = base.readingOrder
	}
	if hasBase && (!base.hasApplyProt || base.applyProt) {
		if base.hasLocked {
			v := base.locked
			cs.Locked = &v
		}
		if base.hasHidden {
			v := base.hidden
			cs.Hidden = &v
		}
	}
	if (!xf.hasApplyAln || xf.applyAln) && xf.hasAlignEl {
		if xf.hasHAlign {
			cs.HAlign = xf.hAlign
		}
		if xf.hasVAlign {
			cs.VAlign = xf.vAlign
		}
		if xf.hasWrapText {
			cs.WrapText = xf.wrapText
		}
		if xf.hasTextRot {
			cs.TextRotation = xf.textRot
		}
		if xf.hasIndent {
			cs.Indent = xf.indent
		}
		if xf.hasShrinkToFit {
			cs.ShrinkToFit = xf.shrinkToFit
		}
		if xf.hasJustifyLastLine {
			cs.JustifyLastLine = xf.justifyLastLine
		}
		if xf.hasReadingOrd {
			cs.ReadingOrder = xf.readingOrder
		}
	}
	if (!xf.hasApplyProt || xf.applyProt) && xf.hasProtEl {
		if xf.hasLocked {
			v := xf.locked
			cs.Locked = &v
		}
		if xf.hasHidden {
			v := xf.hidden
			cs.Hidden = &v
		}
	}
	return cs, numID
}

// materializeStyleXf 将cellStyleXfs中的基样式索引物化为公开CellStyle
// 入参: xfIdx cellStyleXfs零基索引, theme 主题配色数据
// 返回: *CellStyle 物化后的单元格基样式指针
func (st *xlsxStyles) materializeStyleXf(xfIdx int, theme *themeData) *CellStyle {
	if st == nil || xfIdx < 0 || xfIdx >= len(st.cellStyleXfs) {
		return nil
	}
	xf := st.cellStyleXfs[xfIdx]
	cs := &CellStyle{
		NumFmt:   st.numFmts[xf.numFmtID],
		NumFmtID: xf.numFmtID,
	}
	if xf.fontID >= 0 && xf.fontID < len(st.fonts) {
		f := st.fonts[xf.fontID]
		cs.FontFamily = f.name
		cs.FontScheme = f.scheme
		cs.FontSize = f.size
		cs.Bold = f.bold
		cs.Italic = f.italic
		cs.Underline = f.underline
		cs.UnderlineStyle = f.underlineStyle
		cs.Strikeout = f.strikeout
		cs.VertAlign = f.vertAlign
		cs.fontColorAuto = f.hasAutoColor
		if f.color != nil {
			c := *f.color
			cs.FontColor = &c
		}
		if f.themeColor != nil {
			tc := *f.themeColor
			cs.FontThemeColor = &tc
		}
	}
	if xf.fillID >= 0 && xf.fillID < len(st.fills) {
		fl := st.fills[xf.fillID]
		if fl.grad != nil {
			g := *fl.grad
			g.Stops = append([]CellGradientStop(nil), fl.grad.Stops...)
			cs.GradientFill = &g
		} else if !strings.EqualFold(fl.pattern, "none") && fl.pattern != "" {
			cs.FillPattern = fl.pattern
			if fl.fg != nil {
				c := *fl.fg
				cs.FillColor = &c
			}
			if fl.fgThemeClr != nil {
				tc := *fl.fgThemeClr
				cs.FillThemeColor = &tc
			}
			if fl.bg != nil {
				c := *fl.bg
				cs.FillBgColor = &c
			}
		}
	}
	if xf.borderID >= 0 && xf.borderID < len(st.borders) {
		bd := st.borders[xf.borderID]
		for i := 0; i < 4; i++ {
			cs.Borders[i] = xlsxCloneBorder(bd.sides[i])
		}
		cs.Diagonal = xlsxCloneBorder(bd.diagonal)
		cs.DiagonalUp = bd.diagUp
		cs.DiagonalDown = bd.diagDown
	}
	if xf.hasAlignEl {
		cs.HAlign = xf.hAlign
		cs.VAlign = xf.vAlign
		cs.WrapText = xf.wrapText
		cs.TextRotation = xf.textRot
		cs.Indent = xf.indent
		cs.ShrinkToFit = xf.shrinkToFit
		cs.JustifyLastLine = xf.justifyLastLine
		cs.ReadingOrder = xf.readingOrder
	}
	if xf.hasProtEl {
		if xf.hasLocked {
			v := xf.locked
			cs.Locked = &v
		}
		if xf.hasHidden {
			v := xf.hidden
			cs.Hidden = &v
		}
	}
	return cs
}

// styleAt 返回指定cellXfs索引对应的CellStyle及数字格式编号
// 入参: idx cellXfs零基样式索引
// 返回: *CellStyle 缓存的单元格样式指针, int 关联的数字格式编号
func (st *xlsxStyles) styleAt(idx int) (*CellStyle, int) {
	if st == nil || idx < 0 || idx >= len(st.resolved) {
		return nil, 0
	}
	return st.resolved[idx], st.resolvedNumID[idx]
}

// parseWorkbookXML 流式解析xl/workbook.xml的工作表清单、图表页、历法标记与全部定义名称
// 入参: data workbook.xml原始字节
// 返回: error 工作簿XML解析错误
func (p *xlsxProvider) parseWorkbookXML(data []byte) error {
	sc := newXMLScanner(data)
	relMap := make(map[string]opcRel)
	if rels, err := p.pkg.relsFor(p.wbPath); err == nil {
		for _, r := range rels {
			relMap[r.ID] = r
		}
	}
	var defNames []DefinedName
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "workbookPr":
			p.date1904 = parseXMLBoolAttr(sc.attrValue("date1904"))
			if cn := decodeXString(sc.attrValue("codeName")); cn != "" {
				p.codeName = cn
			}
		case "workbookView":
			wv := &WorkbookView{
				Visibility: sc.attrValue("visibility"),
			}
			if tab, ok := parseIntBytes(attrOrEmpty(sc, "activeTab")); ok && tab >= 0 {
				p.activeSheet = int(tab)
				wv.ActiveTab = int(tab)
			}
			if fs, ok := parseIntBytes(attrOrEmpty(sc, "firstSheet")); ok && fs >= 0 {
				wv.FirstSheet = int(fs)
			}
			if xw, ok := parseIntBytes(attrOrEmpty(sc, "xWindow")); ok {
				wv.XWindow = int(xw)
			}
			if yw, ok := parseIntBytes(attrOrEmpty(sc, "yWindow")); ok {
				wv.YWindow = int(yw)
			}
			if ww, ok := parseIntBytes(attrOrEmpty(sc, "windowWidth")); ok {
				wv.WindowWidth = int(ww)
			}
			if wh, ok := parseIntBytes(attrOrEmpty(sc, "windowHeight")); ok {
				wv.WindowHeight = int(wh)
			}
			if tr, ok := parseIntBytes(attrOrEmpty(sc, "tabRatio")); ok {
				wv.TabRatio = int(tr)
			}
			if s, ok := sc.attrString("showHorizontalScroll"); ok {
				v := parseXMLBoolAttr(s)
				wv.ShowHorizontalScroll = &v
			}
			if s, ok := sc.attrString("showVerticalScroll"); ok {
				v := parseXMLBoolAttr(s)
				wv.ShowVerticalScroll = &v
			}
			if s, ok := sc.attrString("showSheetTabs"); ok {
				v := parseXMLBoolAttr(s)
				wv.ShowSheetTabs = &v
			}
			p.wbView = wv
		case "calcPr":
			cp := &WorkbookCalcProperties{
				CalcMode:       sc.attrValue("calcMode"),
				FullCalcOnLoad: parseXMLBoolAttr(sc.attrValue("fullCalcOnLoad")),
				Iterate:        parseXMLBoolAttr(sc.attrValue("iterate")),
				RefMode:        sc.attrValue("refMode"),
			}
			if ic, ok := parseIntBytes(attrOrEmpty(sc, "iterateCount")); ok && ic > 0 {
				if ic > xlsxMaxIterateCount {
					ic = xlsxMaxIterateCount
				}
				cp.IterateCount = int(ic)
			}
			if id, ok := parseFloatBytes(attrOrEmpty(sc, "iterateDelta")); ok && id > 0 {
				cp.IterateDelta = id
			}
			if cid, ok := parseIntBytes(attrOrEmpty(sc, "calcId")); ok && cid > 0 {
				cp.CalcID = int(cid)
			}
			p.calcProps = cp
		case "workbookProtection":
			wp := &WorkbookProtection{
				LockStructure: parseXMLBoolAttr(sc.attrValue("lockStructure")),
				LockWindows:   parseXMLBoolAttr(sc.attrValue("lockWindows")),
				Hash:          xlsxParseProtectionHashAttrs(sc, "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount", "workbookPassword"),
			}
			p.protection = wp
		case "fileSharing":
			fs := &WorkbookFileSharing{
				ReadOnlyRecommended: parseXMLBoolAttr(sc.attrValue("readOnlyRecommended")),
				UserName:            decodeXString(sc.attrValue("userName")),
				Hash:                xlsxParseProtectionHashAttrs(sc, "algorithmName", "hashValue", "saltValue", "spinCount", "reservationPassword"),
			}
			p.fileSharing = fs
		case "customWorkbookViews":
			if sc.kind == xmlStart {
				p.customViews = append(p.customViews, xlsxScanCustomWorkbookViews(sc)...)
			}
		case "sheet":
			name := decodeXString(sc.attrValue("name"))
			sheetID := 0
			if sid, ok := parseIntBytes(attrOrEmpty(sc, "sheetId")); ok && sid > 0 {
				sheetID = int(sid)
			}
			state := sc.attrValue("state")
			rid := xlsxAttrRelID(sc, "id")
			target := ""
			isChart := false
			if rid != "" {
				if r, ok := relMap[rid]; ok {
					target = p.pkg.resolveTarget(p.wbPath, r.Target)
					if matchRelType(r.Type, xlsxRelChartsheet) || strings.Contains(strings.ToLower(target), "/chartsheets/") {
						isChart = true
					}
				} else if resolved, rok := p.pkg.resolveRel(p.wbPath, rid); rok {
					target = resolved
					if strings.Contains(strings.ToLower(target), "/chartsheets/") {
						isChart = true
					}
				}
			}
			p.sheets = append(p.sheets, &xlsxSheetMeta{
				name:         name,
				sheetID:      sheetID,
				hidden:       state == "hidden" || state == "veryHidden",
				veryHidden:   state == "veryHidden",
				isChartSheet: isChart,
				partPath:     target,
			})
		case "externalReference":
			if rid := xlsxAttrRelID(sc, "id"); rid != "" {
				if target, ok := p.pkg.resolveRel(p.wbPath, rid); ok {
					idx := len(p.externalLinks) + 1
					if el, eok := xlsxParseExternalLinkXML(p.pkg, target, idx); eok {
						p.externalLinks = append(p.externalLinks, el)
					}
				}
			}
		case "definedName":
			dn := DefinedName{
				Name:     decodeXString(sc.attrValue("name")),
				Comment:  decodeXString(sc.attrValue("comment")),
				Function: parseXMLBoolAttr(sc.attrValue("function")),
				Hidden:   parseXMLBoolAttr(sc.attrValue("hidden")),
			}
			if fgid, ok := parseIntBytes(attrOrEmpty(sc, "functionGroupId")); ok && fgid > 0 {
				dn.FunctionGroupID = int(fgid)
			}
			if lid, ok := parseIntBytes(attrOrEmpty(sc, "localSheetId")); ok {
				dn.LocalSheetID = int(lid)
				dn.HasLocalID = true
			}
			if sc.kind == xmlStart {
				dn.Formula = strings.TrimSpace(decodeXString(sc.readElementText()))
			}
			defNames = append(defNames, dn)
		}
	}
	p.definedNames = defNames
	for _, dn := range defNames {
		if dn.Formula == "" {
			continue
		}
		lowName := strings.ToLower(dn.Name)
		if lowName != "_xlnm.print_area" && lowName != "_xlnm.print_titles" {
			continue
		}
		sheetIdx := -1
		if dn.HasLocalID && dn.LocalSheetID >= 0 && dn.LocalSheetID < len(p.sheets) {
			sheetIdx = dn.LocalSheetID
		} else {
			firstSeg := dn.Formula
			if segs := xlsxSplitFormulaList(dn.Formula); len(segs) > 0 {
				firstSeg = segs[0]
			}
			if bang := strings.LastIndexByte(firstSeg, '!'); bang > 0 {
				sn := xlsxUnquoteSheetName(firstSeg[:bang])
				for i, sm := range p.sheets {
					if strings.EqualFold(sm.name, sn) {
						sheetIdx = i
						break
					}
				}
			}
		}
		if sheetIdx < 0 {
			continue
		}
		if lowName == "_xlnm.print_area" {
			var areas []CellRange
			for _, seg := range xlsxSplitFormulaList(dn.Formula) {
				if m, ok := xlsxParseRangeRef(seg); ok {
					areas = append(areas, m)
				}
			}
			if len(areas) > 0 {
				p.sheets[sheetIdx].printAreas = areas
			}
		} else {
			rr, rc := xlsxParsePrintTitles(dn.Formula)
			p.sheets[sheetIdx].repRows = rr
			p.sheets[sheetIdx].repCols = rc
		}
	}
	return nil
}

// loadSharedStrings 按需懒加载并缓存xl/sharedStrings.xml共享字符串表（含多段富文本）
// 返回: []xlsxSharedStringItem 共享字符串条目切片
func (p *xlsxProvider) loadSharedStrings() []xlsxSharedStringItem {
	p.ssOnce.Do(func() {
		ssPath := "xl/sharedStrings.xml"
		if r, ok := p.pkg.firstRelByType(p.wbPath, relTypeSharedStrings); ok {
			ssPath = p.pkg.resolveTarget(p.wbPath, r.Target)
		}
		if data, err := p.pkg.readPart(ssPath); err == nil && len(data) > 0 {
			st := p.loadStyles()
			var pal *[64][3]uint8
			if st != nil {
				pal = &st.palette
			}
			p.ss = xlsxParseSharedStrings(data, p.theme, pal)
		}
	})
	return p.ss
}

// loadPersons 解析工作簿内Office 365线程批注作者目录xl/persons/person.xml
func (p *xlsxProvider) loadPersons() {
	personPath := "xl/persons/person.xml"
	if r, ok := p.pkg.firstRelByType(p.wbPath, xlsxRelPersons); ok {
		personPath = p.pkg.resolveTarget(p.wbPath, r.Target)
	}
	if data, err := p.pkg.readPart(personPath); err == nil && len(data) > 0 {
		p.personList, p.persons = xlsxParsePersonsXML(data)
	}
}

// loadConnections 解析工作簿外部数据连接部件xl/connections.xml
func (p *xlsxProvider) loadConnections() {
	connPath := "xl/connections.xml"
	if r, ok := p.pkg.firstRelByType(p.wbPath, xlsxRelConnections); ok {
		connPath = p.pkg.resolveTarget(p.wbPath, r.Target)
	}
	if data, err := p.pkg.readPart(connPath); err == nil && len(data) > 0 {
		p.connections, p.connectionsOpenTag = xlsxParseConnectionsXMLWithRoot(data)
	}
}

// loadCalcChain 按需惰性解析工作簿级xl/calcChain.xml公式计算链元数据
func (p *xlsxProvider) loadCalcChain() {
	p.calcChainOnce.Do(func() {
		ccPath := "xl/calcChain.xml"
		if r, ok := p.pkg.firstRelByType(p.wbPath, xlsxRelCalcChain); ok {
			ccPath = p.pkg.resolveTarget(p.wbPath, r.Target)
		}
		if data, err := p.pkg.readPart(ccPath); err == nil && len(data) > 0 {
			p.calcChain = xlsxParseCalcChainXML(data)
		}
	})
}

// loadWPSCellImages 按需懒加载并缓存WPS单元格内嵌图片部件xl/cellimages.xml映射表
// 返回: map[string]CellImage 按图片ID索引的WPS内嵌图片表
func (p *xlsxProvider) loadWPSCellImages() map[string]CellImage {
	p.wpsImagesOnce.Do(func() {
		p.wpsImages = xlsxParseWPSCellImages(p.pkg, p.wbPath)
	})
	return p.wpsImages
}

// loadMetadata 按需懒加载并缓存xl/metadata.xml中的动态数组与内嵌图片索引映射
// 返回: *xlsxMetadataInfo 元数据索引映射对象
func (p *xlsxProvider) loadMetadata() *xlsxMetadataInfo {
	p.metadataOnce.Do(func() {
		metaPath := "xl/metadata.xml"
		if r, ok := p.pkg.firstRelByType(p.wbPath, xlsxRelMetadata); ok {
			metaPath = p.pkg.resolveTarget(p.wbPath, r.Target)
		}
		if data, err := p.pkg.readPart(metaPath); err == nil && len(data) > 0 {
			p.metadata = xlsxParseMetadataXML(data)
		}
	})
	return p.metadata
}

// loadRichImages 按需懒加载并缓存xl/richData/中的单元格内嵌图片媒体映射
// 返回: map[int]CellImage 按0基富值索引映射的单元格内嵌图片表
func (p *xlsxProvider) loadRichImages() map[int]CellImage {
	p.richImagesOnce.Do(func() {
		p.richImages = xlsxParseRichDataImages(p.pkg, p.wbPath)
	})
	return p.richImages
}

// loadRichFields 按需懒加载并缓存xl/richData/下的非图片富数据字段属性表
// 返回: map[int]map[string]string 按0基富值索引映射的富数据字段属性表
func (p *xlsxProvider) loadRichFields() map[int]map[string]string {
	p.richFieldsOnce.Do(func() {
		p.richFields = xlsxParseRichDataFields(p.pkg, p.wbPath)
	})
	return p.richFields
}

// loadRichValues 按需懒加载并缓存xl/richData/下的结构化富值对象树
// 返回: map[int]*CellRichValue 按0基富值索引映射的结构化富值对象表
func (p *xlsxProvider) loadRichValues() map[int]*CellRichValue {
	p.richValuesOnce.Do(func() {
		p.richValues = xlsxParseRichDataValues(p.pkg, p.wbPath)
	})
	return p.richValues
}

// loadCheckboxBags 按需懒加载并缓存xl/featurePropertyBag/featurePropertyBag.xml中的原生复选框袋索引
// 返回: map[int]bool 原生复选框属性袋索引集合
func (p *xlsxProvider) loadCheckboxBags() map[int]bool {
	p.featureBagOnce.Do(func() {
		bagPath := "xl/featurePropertyBag/featurePropertyBag.xml"
		if r, ok := p.pkg.firstRelByType(p.wbPath, xlsxRelFeaturePropertyBag); ok {
			bagPath = p.pkg.resolveTarget(p.wbPath, r.Target)
		}
		if data, err := p.pkg.readPart(bagPath); err == nil && len(data) > 0 {
			p.checkboxBags = xlsxParseFeaturePropertyBagXML(data)
		}
	})
	return p.checkboxBags
}

// loadStyles 按需懒加载并缓存xl/styles.xml完整样式定义表与原生复选框样式集合
// 返回: *xlsxStyles 工作簿样式表对象
func (p *xlsxProvider) loadStyles() *xlsxStyles {
	p.stylesOnce.Do(func() {
		stPath := "xl/styles.xml"
		if r, ok := p.pkg.firstRelByType(p.wbPath, relTypeStyles); ok {
			stPath = p.pkg.resolveTarget(p.wbPath, r.Target)
		}
		data, _ := p.pkg.readPart(stPath)
		st := xlsxParseStyles(data, p.theme)
		if bags := p.loadCheckboxBags(); len(bags) > 0 && st != nil {
			cbMap := make(map[int]bool)
			for i, xf := range st.cellXfs {
				if xf.hasFeatureBag && bags[xf.featureBagID] {
					cbMap[i] = true
				}
			}
			if len(cbMap) > 0 {
				st.checkboxXfIDs = cbMap
			}
		}
		p.styles = st
	})
	return p.styles
}

// loadChartSheet 解析xl/chartsheets/sheetN.xml独立图表工作表的页面设置、页眉页脚与关联图表绘图部件
// 入参: sm 工作表元数据条目, data chartsheet XML原始字节
// 返回: *Sheet 解析得到的图表工作表对象
func (p *xlsxProvider) loadChartSheet(sm *xlsxSheetMeta, data []byte) *Sheet {
	ps := DefaultSheetPageSetup()
	ps.Landscape = true
	sh := &Sheet{
		Name:             sm.name,
		Hidden:           sm.hidden,
		VeryHidden:       sm.veryHidden,
		IsChartSheet:     true,
		ColWidths:        make(map[int]float64),
		RowHeights:       make(map[int]float64),
		HiddenCols:       make(map[int]bool),
		HiddenRows:       make(map[int]bool),
		CustomRowHeights: make(map[int]bool),
		DefaultColWidth:  xlsxDefaultColWidthPt,
		DefaultRowHeight: xlsxDefaultRowHeightPt,
		PageSetup:        ps,
		Rows:             make(map[int]map[int]Cell),
		MaxRow:           -1,
		MaxCol:           -1,
		srcPartPath:      sm.partPath,
		origSheetID:      sm.sheetID,
		date1904:         p.date1904,
	}
	sc := newXMLScanner(data)
	var drawingRIDs []string
	var legacyHFRIDs []string
	inHF := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "sheetProtection":
				sh.Protection = &SheetProtection{
					Sheet:   parseXMLBoolAttr(sc.attrValue("content")) || parseXMLBoolAttr(sc.attrValue("sheet")),
					Objects: parseXMLBoolAttr(sc.attrValue("objects")),
					Hash:    xlsxParseProtectionHashAttrs(sc, "algorithmName", "hashValue", "saltValue", "spinCount", "password"),
				}
			case "pageMargins":
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "left")); ok && v >= 0 {
					sh.PageSetup.MarginLeft = v * 72.0
					sh.PageSetup.hasMarginLeft = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "right")); ok && v >= 0 {
					sh.PageSetup.MarginRight = v * 72.0
					sh.PageSetup.hasMarginRight = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "top")); ok && v >= 0 {
					sh.PageSetup.MarginTop = v * 72.0
					sh.PageSetup.hasMarginTop = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "bottom")); ok && v >= 0 {
					sh.PageSetup.MarginBottom = v * 72.0
					sh.PageSetup.hasMarginBottom = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "header")); ok && v >= 0 {
					sh.PageSetup.MarginHeader = v * 72.0
					sh.PageSetup.hasMarginHeader = true
				}
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "footer")); ok && v >= 0 {
					sh.PageSetup.MarginFooter = v * 72.0
					sh.PageSetup.hasMarginFooter = true
				}
			case "pageSetup":
				if pid, ok := parseIntBytes(attrOrEmpty(sc, "paperSize")); ok {
					sh.PageSetup.PaperSize = int(pid)
					if dims, dok := xlsxPaperSizes[int(pid)]; dok {
						sh.PageSetup.PaperWidth = dims[0]
						sh.PageSetup.PaperHeight = dims[1]
					}
				}
				if pw, ok := xlsxParseLengthUnitPt(sc.attrValue("paperWidth")); ok && pw > 0 {
					sh.PageSetup.PaperWidth = pw
					sh.PageSetup.HasCustomPaperSize = true
				}
				if ph, ok := xlsxParseLengthUnitPt(sc.attrValue("paperHeight")); ok && ph > 0 {
					sh.PageSetup.PaperHeight = ph
					sh.PageSetup.HasCustomPaperSize = true
				}
				if ori := sc.attrValue("orientation"); ori != "" {
					if strings.EqualFold(ori, "portrait") {
						sh.PageSetup.Landscape = false
						sh.hasExplicitOrientation = true
					} else if strings.EqualFold(ori, "landscape") {
						sh.PageSetup.Landscape = true
						sh.hasExplicitOrientation = true
					}
				}
				if v, ok := parseIntBytes(attrOrEmpty(sc, "scale")); ok && v > 0 {
					sh.PageSetup.Scale = int(v)
				}
				if fpn, ok := parseIntBytes(attrOrEmpty(sc, "firstPageNumber")); ok && fpn >= 0 {
					sh.PageSetup.FirstPageNumber = int(fpn)
					sh.PageSetup.hasFirstPageNumber = true
				}
				if ufpn, ok := sc.attrString("useFirstPageNumber"); ok {
					sh.PageSetup.UseFirstPageNumber = parseXMLBoolAttr(ufpn)
				}
				if s, ok := sc.attrString("blackAndWhite"); ok {
					sh.PageSetup.BlackAndWhite = parseXMLBoolAttr(s)
				}
				if dr, ok := sc.attrString("draft"); ok {
					sh.PageSetup.Draft = parseXMLBoolAttr(dr)
				}
				if cp, ok := parseIntBytes(attrOrEmpty(sc, "copies")); ok && cp > 0 {
					sh.PageSetup.Copies = int(cp)
				}
				if hd, ok := parseIntBytes(attrOrEmpty(sc, "horizontalDpi")); ok && hd > 0 {
					sh.PageSetup.HorizontalDPI = int(hd)
				}
				if vd, ok := parseIntBytes(attrOrEmpty(sc, "verticalDpi")); ok && vd > 0 {
					sh.PageSetup.VerticalDPI = int(vd)
				}
			case "headerFooter":
				sh.PageSetup.HeaderFooter.DifferentOddEven = parseXMLBoolAttr(sc.attrValue("differentOddEven"))
				sh.PageSetup.HeaderFooter.DifferentFirst = parseXMLBoolAttr(sc.attrValue("differentFirst"))
				if sv, ok := sc.attrString("scaleWithDoc"); ok {
					v := parseXMLBoolAttr(sv)
					sh.PageSetup.HeaderFooter.ScaleWithDoc = &v
				}
				if sv, ok := sc.attrString("alignWithMargins"); ok {
					v := parseXMLBoolAttr(sv)
					sh.PageSetup.HeaderFooter.AlignWithMargins = &v
				}
				inHF = sc.kind == xmlStart
			case "oddHeader":
				if inHF && sc.kind == xmlStart {
					sh.PageSetup.HeaderFooter.OddHeader = decodeXString(sc.readElementText())
				}
			case "oddFooter":
				if inHF && sc.kind == xmlStart {
					sh.PageSetup.HeaderFooter.OddFooter = decodeXString(sc.readElementText())
				}
			case "evenHeader":
				if inHF && sc.kind == xmlStart {
					sh.PageSetup.HeaderFooter.EvenHeader = decodeXString(sc.readElementText())
				}
			case "evenFooter":
				if inHF && sc.kind == xmlStart {
					sh.PageSetup.HeaderFooter.EvenFooter = decodeXString(sc.readElementText())
				}
			case "firstHeader":
				if inHF && sc.kind == xmlStart {
					sh.PageSetup.HeaderFooter.FirstHeader = decodeXString(sc.readElementText())
				}
			case "firstFooter":
				if inHF && sc.kind == xmlStart {
					sh.PageSetup.HeaderFooter.FirstFooter = decodeXString(sc.readElementText())
				}
			case "drawing":
				if rid := xlsxAttrRelID(sc, "id"); rid != "" {
					drawingRIDs = append(drawingRIDs, rid)
				}
			case "legacyDrawingHF":
				if rid := xlsxAttrRelID(sc, "id"); rid != "" {
					legacyHFRIDs = append(legacyHFRIDs, rid)
				}
			}
		case xmlEnd:
			if sc.isLocal("headerFooter") {
				inHF = false
			}
		}
	}
	for _, rid := range drawingRIDs {
		if target, ok := p.pkg.resolveRel(sm.partPath, rid); ok {
			imgs, objs := xlsxParseDrawingXML(p.pkg, target, p.theme)
			sh.Images = append(sh.Images, imgs...)
			sh.drawings = append(sh.drawings, objs...)
			sh.Shapes = append(sh.Shapes, xlsxExtractSheetShapesFromDrawings(p.pkg, objs, p.themeStyle)...)
			sh.Charts = append(sh.Charts, xlsxExtractSheetChartsFromDrawings(p.pkg, objs, p.theme)...)
		}
	}
	if len(sh.drawings) == 0 {
		if dRels, derr := p.pkg.relsByType(sm.partPath, relTypeDrawing); derr == nil {
			for _, r := range dRels {
				target := p.pkg.resolveTarget(sm.partPath, r.Target)
				imgs, objs := xlsxParseDrawingXML(p.pkg, target, p.theme)
				sh.Images = append(sh.Images, imgs...)
				sh.drawings = append(sh.drawings, objs...)
				sh.Shapes = append(sh.Shapes, xlsxExtractSheetShapesFromDrawings(p.pkg, objs, p.themeStyle)...)
				sh.Charts = append(sh.Charts, xlsxExtractSheetChartsFromDrawings(p.pkg, objs, p.theme)...)
			}
		}
	}
	for _, rid := range legacyHFRIDs {
		if target, ok := p.pkg.resolveRel(sm.partPath, rid); ok {
			if hfImgs := xlsxParseLegacyDrawingHF(p.pkg, target); len(hfImgs) > 0 {
				if sh.HeaderFooterImages == nil {
					sh.HeaderFooterImages = make(map[string]SheetHeaderFooterImage, len(hfImgs))
				}
				for k, v := range hfImgs {
					sh.HeaderFooterImages[k] = v
				}
			}
		}
	}
	sh.loadedImgCount = len(sh.Images)
	sh.loadedShapeCount = len(sh.Shapes)
	sh.loadedChartCount = len(sh.Charts)
	if len(sh.drawings) > 0 {
		if len(sh.Images) > 0 {
			sh.origImages = make([]SheetImage, len(sh.Images))
			for idx, img := range sh.Images {
				sh.origImages[idx] = xlsxCloneSheetImage(img)
			}
		}
		if len(sh.Shapes) > 0 {
			sh.origShapes = make([]SheetShape, len(sh.Shapes))
			for idx, shp := range sh.Shapes {
				sh.origShapes[idx] = xlsxCloneSheetShape(shp)
			}
		}
		if len(sh.Charts) > 0 {
			sh.origCharts = make([]SheetChart, len(sh.Charts))
			for idx, sc := range sh.Charts {
				sh.origCharts[idx] = xlsxCloneSheetChart(sc)
			}
		}
	}
	return sh
}

// loadSheet 并发安全地按需懒加载并全量解析单个工作表XML、共享公式、超级表、透视表、条件格式、批注、超链接、富数据图片、复选框与绘图部件
// 入参: idx 工作表0基索引
// 返回: *Sheet 加载完成的工作表对象, error 索引越界或读取解析错误
func (p *xlsxProvider) loadSheet(idx int) (*Sheet, error) {
	if idx < 0 || idx >= len(p.sheets) {
		return nil, fmt.Errorf("%w: sheet index %d", ErrOutOfRange, idx)
	}
	sm := p.sheets[idx]
	sm.once.Do(func() {
		ps := DefaultSheetPageSetup()
		if len(sm.printAreas) > 0 {
			ps.PrintAreas = append([]CellRange(nil), sm.printAreas...)
		}
		ps.RepeatRows = sm.repRows
		ps.RepeatCols = sm.repCols
		sh := &Sheet{
			Name:              sm.name,
			Hidden:            sm.hidden,
			VeryHidden:        sm.veryHidden,
			IsChartSheet:      sm.isChartSheet,
			ColWidths:         make(map[int]float64),
			RowHeights:        make(map[int]float64),
			HiddenCols:        make(map[int]bool),
			HiddenRows:        make(map[int]bool),
			CollapsedCols:     make(map[int]bool),
			CollapsedRows:     make(map[int]bool),
			CustomRowHeights:  make(map[int]bool),
			ColStyles:         make(map[int]*CellStyle),
			RowStyles:         make(map[int]*CellStyle),
			ColOutlineLevels:  make(map[int]int),
			RowOutlineLevels:  make(map[int]int),
			DefaultColWidth:   xlsxDefaultColWidthPt,
			DefaultRowHeight:  xlsxDefaultRowHeightPt,
			PageSetup:         ps,
			Rows:              make(map[int]map[int]Cell),
			MaxRow:            -1,
			MaxCol:            -1,
			srcPartPath:       sm.partPath,
			origSheetID:       sm.sheetID,
			date1904:          p.date1904,
			explicitRowHidden: make(map[int]bool),
			autoRowHeights:    make(map[int]bool),
			colWidthChars:     make(map[int]float64),
			loadedColWidthPt:  make(map[int]float64),
		}
		if sm.partPath == "" {
			if len(sh.HiddenRows) > 0 {
				markFilterHidden := func(af *SheetAutoFilter) {
					if af == nil || len(af.FilterColumns) == 0 || strings.TrimSpace(af.Ref) == "" {
						return
					}
					rng, ok := xlsxParseRangeRef(af.Ref)
					if !ok || rng.EndRow <= rng.StartRow {
						return
					}
					for r, h := range sh.HiddenRows {
						if h && r > rng.StartRow && r <= rng.EndRow {
							if sh.filterHiddenRows == nil {
								sh.filterHiddenRows = make(map[int]bool)
							}
							sh.filterHiddenRows[r] = true
						}
					}
				}
				markFilterHidden(sh.AutoFilter)
				for ti := range sh.Tables {
					markFilterHidden(sh.Tables[ti].AutoFilter)
				}
			}
			sm.sheet.Store(sh)
			return
		}
		data, err := p.pkg.readPart(sm.partPath)
		if err != nil {
			sm.err = err
			return
		}
		if sm.isChartSheet {
			sm.sheet.Store(p.loadChartSheet(sm, data))
			return
		}
		styles := p.loadStyles()
		ss := p.loadSharedStrings()
		metaInfo := p.loadMetadata()
		var pal *[64][3]uint8
		if styles != nil {
			pal = &styles.palette
			if len(styles.fonts) > 0 {
				sh.normalFontFamily = styles.fonts[0].name
				sh.normalFontSize = styles.fonts[0].size
			}
		}
		mdw := xlsxMeasureMDW(p.defaultFonts, sh.normalFontFamily, sh.normalFontSize)
		colStyleIdx := make(map[int]int)
		rowStyleIdx := make(map[int]int)
		sharedMasters := make(map[int]xlsxSharedFormulaMaster)
		type pendingShared struct {
			row int
			col int
			si  int
		}
		var pendingSharedList []pendingShared
		type rawHyperlink struct {
			ref      string
			rid      string
			location string
			tooltip  string
		}
		var hyperlinks []rawHyperlink
		var drawingRIDs []string
		var legacyDrawRIDs []string
		var legacyHFRIDs []string
		var tableRIDs []string
		var bgPicRID string
		var x14CFs []ConditionalFormatting
		ctrlRIDs := make(map[int]string)
		sc := newXMLScanner(data)
		curRow := -1
		curCol := -1
		inRowBreaks := false
		inColBreaks := false
		inHF := false
		inSheetView := false
		seenMainSheetView := false
		inSheetPr := false
		for sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				switch string(sc.local) {
				case "chartsheet":
					sm.isChartSheet = true
					sm.sheet.Store(p.loadChartSheet(sm, data))
					return
				case "sheetPr":
					if cn := decodeXString(sc.attrValue("codeName")); cn != "" {
						sh.CodeName = cn
					}
					inSheetPr = sc.kind == xmlStart
				case "tabColor":
					if inSheetPr {
						sh.TabColor = xlsxScanColorAttrWithPalette(sc, p.theme, nil, pal)
					}
				case "outlinePr":
					if inSheetPr {
						if s, ok := sc.attrString("summaryBelow"); ok {
							v := parseXMLBoolAttr(s)
							sh.OutlineSummaryBelow = &v
						}
						if s, ok := sc.attrString("summaryRight"); ok {
							v := parseXMLBoolAttr(s)
							sh.OutlineSummaryRight = &v
						}
					}
				case "pageSetUpPr":
					if s, ok := sc.attrString("fitToPage"); ok {
						sh.PageSetup.FitToPage = parseXMLBoolAttr(s)
					}
					if s, ok := sc.attrString("autoPageBreaks"); ok {
						v := parseXMLBoolAttr(s)
						sh.PageSetup.AutoPageBreaks = &v
					}
				case "sheetView":
					wbViewID, hasWBViewID := parseIntBytes(attrOrEmpty(sc, "workbookViewId"))
					useView := !seenMainSheetView || (hasWBViewID && wbViewID == 0)
					if useView {
						seenMainSheetView = true
						if s, ok := sc.attrString("showGridLines"); ok {
							sh.PageSetup.ShowGridLines = parseXMLBoolAttr(s)
						}
						if zs, ok := parseIntBytes(attrOrEmpty(sc, "zoomScale")); ok && zs > 0 {
							sh.View.ZoomScale = int(zs)
						}
						if srh, ok := sc.attrString("showRowColHeaders"); ok {
							v := parseXMLBoolAttr(srh)
							sh.View.ShowRowColHeaders = &v
						}
						if sz, ok := sc.attrString("showZeros"); ok {
							v := parseXMLBoolAttr(sz)
							sh.View.ShowZeros = &v
						}
						if sf, ok := sc.attrString("showFormulas"); ok {
							sh.View.ShowFormulas = parseXMLBoolAttr(sf)
						}
						if sos, ok := sc.attrString("showOutlineSymbols"); ok {
							v := parseXMLBoolAttr(sos)
							sh.View.ShowOutlineSymbols = &v
						}
						if rtl, ok := sc.attrString("rightToLeft"); ok {
							sh.View.RTL = parseXMLBoolAttr(rtl)
						}
						if vm := sc.attrValue("view"); vm != "" {
							sh.View.ViewMode = vm
						}
						inSheetView = sc.kind == xmlStart
					} else {
						inSheetView = false
					}
				case "selection":
					if inSheetView {
						if ac := sc.attrValue("activeCell"); ac != "" && sh.View.ActiveCell == "" {
							sh.View.ActiveCell = ac
						}
						if sq := sc.attrValue("sqref"); sq != "" && sh.View.Selection == "" {
							sh.View.Selection = sq
						}
					}
				case "pane":
					if inSheetView {
						pane := &SheetPane{
							TopLeftCell: sc.attrValue("topLeftCell"),
							ActivePane:  sc.attrValue("activePane"),
							State:       sc.attrValue("state"),
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "xSplit")); ok {
							pane.XSplit = v
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "ySplit")); ok {
							pane.YSplit = v
						}
						sh.Pane = pane
					}
				case "sheetFormatPr":
					if bcw, ok := parseFloatBytes(attrOrEmpty(sc, "baseColWidth")); ok && bcw > 0 {
						sh.BaseColWidthChars = bcw
					}
					if dcw, ok := parseFloatBytes(attrOrEmpty(sc, "defaultColWidth")); ok && dcw > 0 {
						sh.defaultColWidthChars = dcw
						sh.DefaultColWidth = xlsxColWidthCharsToPt(dcw, mdw)
						sh.loadedDefColWidthPt = sh.DefaultColWidth
					} else if sh.BaseColWidthChars > 0 {
						sh.DefaultColWidth = xlsxBaseColWidthToPt(sh.BaseColWidthChars, mdw)
						sh.loadedDefColWidthPt = sh.DefaultColWidth
					}
					if drh, ok := parseFloatBytes(attrOrEmpty(sc, "defaultRowHeight")); ok && drh > 0 {
						sh.DefaultRowHeight = drh
					}
					if ch, ok := sc.attrString("customHeight"); ok {
						sh.DefaultRowHeightCustom = parseXMLBoolAttr(ch)
					}
					if zh, ok := sc.attrString("zeroHeight"); ok {
						sh.ZeroHeight = parseXMLBoolAttr(zh)
					}
					if tt, ok := sc.attrString("thickTop"); ok {
						sh.ThickTop = parseXMLBoolAttr(tt)
					}
					if tb, ok := sc.attrString("thickBottom"); ok {
						sh.ThickBottom = parseXMLBoolAttr(tb)
					}
				case "col":
					minC, ok1 := parseIntBytes(attrOrEmpty(sc, "min"))
					maxC, ok2 := parseIntBytes(attrOrEmpty(sc, "max"))
					if ok1 && ok2 && minC > 0 && maxC >= minC {
						if maxC > 16384 {
							maxC = 16384
						}
						hidden := parseXMLBoolAttr(sc.attrValue("hidden"))
						collapsed := parseXMLBoolAttr(sc.attrValue("collapsed"))
						wChars, hasW := parseFloatBytes(attrOrEmpty(sc, "width"))
						cStyle, hasCStyle := parseIntBytes(attrOrEmpty(sc, "style"))
						ol, hasOL := parseIntBytes(attrOrEmpty(sc, "outlineLevel"))
						if hasCStyle && cStyle > 0 {
							cs, _ := styles.styleAt(int(cStyle))
							sh.colStyleRanges = append(sh.colStyleRanges, xlsxColStyleRange{
								minCol:   int(minC) - 1,
								maxCol:   int(maxC) - 1,
								styleIdx: int(cStyle),
								style:    cs,
							})
							if int(maxC)-int(minC) <= 1024 {
								for c := int(minC) - 1; c < int(maxC); c++ {
									colStyleIdx[c] = int(cStyle)
									if cs != nil {
										sh.ColStyles[c] = cs
									}
								}
							}
						}
						if hasW || hidden || collapsed || (hasOL && ol > 0) {
							wPt := 0.0
							if hasW && wChars >= 0 {
								wPt = xlsxColWidthCharsToPt(wChars, mdw)
							}
							if int(maxC)-int(minC) > xlsxColRangeCompressThreshold {
								sh.colRangeMetas = append(sh.colRangeMetas, xlsxColRangeMeta{
									minCol:     int(minC) - 1,
									maxCol:     int(maxC) - 1,
									hasWidth:   hasW && wChars >= 0,
									widthPt:    wPt,
									widthChars: wChars,
									hidden:     hidden,
									collapsed:  collapsed,
									outline:    int(ol),
								})
							} else {
								for c := int(minC) - 1; c < int(maxC); c++ {
									if hasW && wChars >= 0 {
										sh.ColWidths[c] = wPt
										sh.colWidthChars[c] = wChars
										sh.loadedColWidthPt[c] = wPt
									}
									if hidden {
										sh.HiddenCols[c] = true
									}
									if collapsed {
										sh.CollapsedCols[c] = true
									}
									if hasOL && ol > 0 {
										sh.ColOutlineLevels[c] = int(ol)
									}
								}
							}
						}
					}
				case "row":
					if rv, ok := parseIntBytes(attrOrEmpty(sc, "r")); ok && rv > 0 {
						curRow = int(rv) - 1
					} else {
						curRow++
					}
					curCol = -1
					if hStr, hasH := sc.attrString("hidden"); hasH {
						if parseXMLBoolAttr(hStr) {
							sh.HiddenRows[curRow] = true
						} else {
							sh.explicitRowHidden[curRow] = true
						}
					}
					if ht, ok := parseFloatBytes(attrOrEmpty(sc, "ht")); ok && ht >= 0 {
						sh.RowHeights[curRow] = ht
					}
					if ch, ok := sc.attrString("customHeight"); ok {
						if parseXMLBoolAttr(ch) {
							sh.CustomRowHeights[curRow] = true
						} else {
							sh.autoRowHeights[curRow] = true
						}
					}
					cfStr, hasCF := sc.attrString("customFormat")
					if !hasCF || parseXMLBoolAttr(cfStr) {
						if rs, ok := parseIntBytes(attrOrEmpty(sc, "s")); ok && rs > 0 {
							rowStyleIdx[curRow] = int(rs)
							if st, _ := styles.styleAt(int(rs)); st != nil {
								sh.RowStyles[curRow] = st
							}
						}
					}
					if ol, ok := parseIntBytes(attrOrEmpty(sc, "outlineLevel")); ok && ol > 0 {
						sh.RowOutlineLevels[curRow] = int(ol)
					}
					if parseXMLBoolAttr(sc.attrValue("collapsed")) {
						sh.CollapsedRows[curRow] = true
					}
				case "c":
					cellRow, cellCol := curRow, curCol+1
					if ref, ok := sc.attrString("r"); ok && ref != "" {
						if pr, pc, pok := xlsxParseCellRef(ref); pok {
							cellRow, cellCol = pr, pc
						}
					}
					curRow = cellRow
					curCol = cellCol
					cType := sc.attrValue("t")
					vmIdx := 0
					if vmv, ok := parseIntBytes(attrOrEmpty(sc, "vm")); ok && vmv > 0 {
						vmIdx = int(vmv)
					}
					cmIdx := 0
					if cmv, ok := parseIntBytes(attrOrEmpty(sc, "cm")); ok && cmv > 0 {
						cmIdx = int(cmv)
					}
					styleIdx := 0
					if sv, ok := parseIntBytes(attrOrEmpty(sc, "s")); ok && sv >= 0 {
						styleIdx = int(sv)
					} else if rs, ok := rowStyleIdx[cellRow]; ok && rs > 0 {
						styleIdx = rs
					} else if cs, ok := colStyleIdx[cellCol]; ok && cs > 0 {
						styleIdx = cs
					} else {
						for ri := len(sh.colStyleRanges) - 1; ri >= 0; ri-- {
							rng := sh.colStyleRanges[ri]
							if cellCol >= rng.minCol && cellCol <= rng.maxCol && rng.styleIdx > 0 {
								styleIdx = rng.styleIdx
								break
							}
						}
					}
					var rawVal, formula, fType, fRef, fR1, fR2, inlineStr, inlinePhonetic string
					var inlineRuns []CellRichRun
					fSI := -1
					hasFormulaTag := false
					hasVTag := false
					fDT2D, fDTR, fDel1, fDel2 := false, false, false, false
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "v":
									if cDepth == 1 {
										hasVTag = true
										if sc.kind == xmlStart {
											rawVal = sc.readElementText()
										}
										continue
									}
								case "f":
									if cDepth == 1 {
										hasFormulaTag = true
										fType = sc.attrValue("t")
										fRef = sc.attrValue("ref")
										if siV, ok := parseIntBytes(attrOrEmpty(sc, "si")); ok && siV >= 0 {
											fSI = int(siV)
										}
										if strings.EqualFold(fType, "dataTable") {
											fDT2D = parseXMLBoolAttr(sc.attrValue("dt2D"))
											fDTR = parseXMLBoolAttr(sc.attrValue("dtr"))
											fDel1 = parseXMLBoolAttr(sc.attrValue("del1"))
											fDel2 = parseXMLBoolAttr(sc.attrValue("del2"))
											fR1 = strings.TrimSpace(sc.attrValue("r1"))
											fR2 = strings.TrimSpace(sc.attrValue("r2"))
										}
										if sc.kind == xmlStart {
											formula = decodeXString(sc.readElementText())
										}
										continue
									}
								case "is":
									if cDepth == 1 && sc.kind == xmlStart {
										inlineStr, inlineRuns, inlinePhonetic = xlsxScanRichStringBlock(sc, p.theme, pal)
										continue
									}
								case "rPh":
									if sc.kind == xmlStart {
										rphDepth := 1
										for rphDepth > 0 && sc.next() {
											if sc.kind == xmlStart {
												if sc.isLocal("t") {
													inlinePhonetic += decodeXString(sc.readElementText())
													continue
												}
												rphDepth++
											} else if sc.kind == xmlEnd {
												rphDepth--
											}
										}
									}
									continue
								case "t":
									if sc.kind == xmlStart {
										inlineStr += decodeXString(sc.readElementText())
										continue
									}
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
					}
					if hasFormulaTag && strings.EqualFold(fType, "shared") && fSI >= 0 {
						if formula != "" {
							sharedMasters[fSI] = xlsxSharedFormulaMaster{row: cellRow, col: cellCol, formula: formula}
						} else if master, ok := sharedMasters[fSI]; ok {
							formula = xlsxShiftFormula(master.formula, cellRow-master.row, cellCol-master.col)
						} else {
							pendingSharedList = append(pendingSharedList, pendingShared{row: cellRow, col: cellCol, si: fSI})
						}
					}
					st, numFmtID := styles.styleAt(styleIdx)
					var cell Cell
					cell.Formula = formula
					cell.FormulaType = fType
					cell.FormulaRef = fRef
					cell.FormulaSharedIdx = fSI
					cell.DataTable2D = fDT2D
					cell.DataTableRow = fDTR
					cell.DataTableR1 = fR1
					cell.DataTableR2 = fR2
					cell.DataTableDel1 = fDel1
					cell.DataTableDel2 = fDel2
					cell.origVM = vmIdx
					cell.origCM = cmIdx
					cell.hasCachedValue = hasVTag
					if hasFormulaTag && strings.EqualFold(fType, "shared") && fSI >= 0 && formula != "" {
						if master, ok := sharedMasters[fSI]; ok && (cellRow != master.row || cellCol != master.col) {
							cell.sharedShiftedFormula = formula
						}
					}
					if cmIdx > 0 && metaInfo != nil {
						if daProp, okDA := metaInfo.dynamicArrayCM[cmIdx]; okDA {
							cell.DynamicArray = true
							cell.daHasProps = true
							cell.daDynamic = daProp.fDynamic
							cell.daCollapsed = daProp.fCollapsed
							if fRef != "" {
								cell.SpillRef = fRef
							}
						}
						if metaInfo.pythonCM[cmIdx] {
							cell.isPython = true
						}
					}
					if vmIdx > 0 && metaInfo != nil {
						if metaInfo.pythonVM[vmIdx] {
							cell.isPython = true
						}
						if rvIdx, ok := metaInfo.richValueVM[vmIdx]; ok {
							if ci, cok := p.loadRichImages()[rvIdx]; cok {
								cp := ci
								cp.Data = append([]byte(nil), ci.Data...)
								cell.Image = &cp
								cell.origRichImgHash = sha256.Sum256(ci.Data)
								cell.origRichImgAlt = ci.Alt
								cell.hasOrigRichImg = true
							}
							if rfMap := p.loadRichFields(); rfMap != nil {
								if fields, fok := rfMap[rvIdx]; fok && len(fields) > 0 {
									cpFields := make(map[string]string, len(fields))
									origFields := make(map[string]string, len(fields))
									for fk, fv := range fields {
										cpFields[fk] = fv
										origFields[fk] = fv
									}
									cell.RichFields = cpFields
									cell.origRichFields = origFields
								}
							}
							if rvMap := p.loadRichValues(); rvMap != nil {
								if rv, rvok := rvMap[rvIdx]; rvok && rv != nil {
									cell.RichValue = xlsxCloneCellRichValue(rv)
									cell.origRichValue = xlsxCloneCellRichValue(rv)
								}
							}
						}
					}
					if cell.Image == nil && cell.Formula != "" {
						if dispID, ok := xlsxExtractDispImgID(cell.Formula); ok {
							if wpsImgs := p.loadWPSCellImages(); wpsImgs != nil {
								if ci, cok := wpsImgs[dispID]; cok {
									cp := ci
									cp.Data = append([]byte(nil), ci.Data...)
									cell.Image = &cp
								}
							}
						}
					}
					if styles != nil && styles.checkboxXfIDs[styleIdx] {
						cell.IsCheckbox = true
					}
					if st != nil {
						cell.Style = st
					}
					numFmtCode := ""
					if st != nil {
						numFmtCode = st.NumFmt
					}
					switch cType {
					case "s":
						cell.Type = CellString
						if si, err := strconv.Atoi(strings.TrimSpace(rawVal)); err == nil && si >= 0 && si < len(ss) {
							item := ss[si]
							cell.Raw = item.text
							cell.Text = item.text
							cell.Phonetic = item.phonetic
							if len(item.runs) > 0 {
								cell.RichText = xlsxCloneRichRuns(item.runs)
							} else if numFmtCode != "" {
								fv := xlsxFormatTextValue(item.text, numFmtCode, pal)
								cell.Text = fv.text
								cell.NumColor = fv.color
							}
						} else {
							cell.Raw = rawVal
						}
					case "inlineStr":
						cell.Type = CellString
						cell.Raw = inlineStr
						cell.Text = inlineStr
						cell.Phonetic = inlinePhonetic
						if len(inlineRuns) > 0 {
							cell.RichText = inlineRuns
						} else if numFmtCode != "" {
							fv := xlsxFormatTextValue(inlineStr, numFmtCode, pal)
							cell.Text = fv.text
							cell.NumColor = fv.color
						}
					case "str":
						decoded := decodeXString(rawVal)
						cell.Type = CellString
						cell.Raw = decoded
						if numFmtCode != "" {
							fv := xlsxFormatTextValue(decoded, numFmtCode, pal)
							cell.Text = fv.text
							cell.NumColor = fv.color
						} else {
							cell.Text = decoded
						}
					case "b":
						cell.Type = CellBool
						cell.Raw = rawVal
						if parseXMLBoolAttr(strings.TrimSpace(rawVal)) {
							cell.Text = "TRUE"
						} else {
							cell.Text = "FALSE"
						}
					case "e":
						cell.Type = CellError
						cell.Raw = rawVal
						cell.Text = rawVal
					case "d":
						cell.Type = CellDate
						cell.origDateISO = true
						if ser, ok := xlsxParseISODate(rawVal, p.date1904); ok {
							cell.Raw = strconv.FormatFloat(ser, 'g', 15, 64)
							useFmt := numFmtCode
							useID := numFmtID
							if useFmt == "" || strings.EqualFold(strings.TrimSpace(useFmt), "General") {
								if strings.ContainsAny(rawVal, "T:") {
									useFmt = "yyyy-mm-dd hh:mm:ss"
								} else {
									useFmt = "yyyy-mm-dd"
								}
								useID = 0
							}
							fv := xlsxFormatNumberFull(ser, useID, useFmt, p.date1904, pal)
							cell.Text = fv.text
							cell.NumColor = fv.color
						} else {
							cell.Raw = rawVal
							cell.Text = rawVal
						}
					default:
						if rawVal != "" {
							cell.Raw = rawVal
							if fv, err := strconv.ParseFloat(strings.TrimSpace(rawVal), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
								if xlsxIsDateFormat(numFmtID, numFmtCode) {
									cell.Type = CellDate
								} else {
									cell.Type = CellNumber
								}
								res := xlsxFormatNumberFull(fv, numFmtID, numFmtCode, p.date1904, pal)
								cell.Text = res.text
								cell.NumColor = res.color
							} else {
								decoded := decodeXString(rawVal)
								cell.Type = CellString
								cell.Text = decoded
							}
						} else if inlineStr != "" {
							cell.Type = CellString
							cell.Raw = inlineStr
							cell.Text = inlineStr
							cell.RichText = inlineRuns
						}
					}
					if cell.Type != CellEmpty || cell.Formula != "" || hasFormulaTag || hasVTag || cell.Image != nil || cell.IsCheckbox || (cell.Style != nil && (xlsxHasAnyFill(cell.Style) || xlsxHasAnyBorder(cell.Style) || strings.EqualFold(cell.Style.HAlign, "centerContinuous"))) {
						if cellRow >= 0 && cellCol >= 0 {
							rowMap := sh.Rows[cellRow]
							if rowMap == nil {
								rowMap = make(map[int]Cell)
								sh.Rows[cellRow] = rowMap
							}
							rowMap[cellCol] = cell
							if cellRow > sh.MaxRow {
								sh.MaxRow = cellRow
							}
							if cellCol > sh.MaxCol {
								sh.MaxCol = cellCol
							}
						}
					}
				case "mergeCell":
					if m, ok := xlsxParseRangeRef(sc.attrValue("ref")); ok {
						sh.Merges = append(sh.Merges, m)
						if m.EndRow > sh.MaxRow {
							sh.MaxRow = m.EndRow
						}
						if m.EndCol > sh.MaxCol {
							sh.MaxCol = m.EndCol
						}
					}
				case "autoFilter":
					if sh.AutoFilter == nil {
						af := xlsxScanAutoFilter(sc)
						if af.Ref != "" {
							sh.AutoFilter = af
						}
					}
				case "sortState":
					ssParsed := xlsxScanSortState(sc)
					if sh.AutoFilter != nil && sh.AutoFilter.SortState == nil {
						sh.AutoFilter.SortState = ssParsed
					}
				case "ignoredErrors":
					if sc.kind == xmlStart {
						sh.IgnoredErrors = append(sh.IgnoredErrors, xlsxScanIgnoredErrors(sc)...)
					}
				case "customPr", "customProperty":
					cp := SheetCustomProperty{
						Name:  decodeXString(sc.attrValue("name")),
						RelID: xlsxAttrRelID(sc, "id"),
					}
					if cp.RelID != "" {
						if target, ok := p.pkg.resolveRel(sm.partPath, cp.RelID); ok {
							if raw, rerr := p.pkg.readPart(target); rerr == nil {
								cp.Data = raw
								cp.Value = string(raw)
							}
						}
					}
					if cp.Name != "" {
						sh.CustomProperties = append(sh.CustomProperties, cp)
					}
				case "protectedRanges":
					if sc.kind == xmlStart {
						sh.ProtectedRanges = append(sh.ProtectedRanges, xlsxScanProtectedRanges(sc)...)
					}
				case "scenarios":
					scList, curIdx, showIdx, sqref := xlsxScanScenarios(sc)
					if len(scList) > 0 {
						sh.Scenarios = append(sh.Scenarios, scList...)
						sh.ScenariosCurrent = curIdx
						sh.ScenariosShow = showIdx
						sh.ScenariosSqRef = sqref
					}
				case "oleObjects":
					if sc.kind == xmlStart {
						sh.OLEObjects = append(sh.OLEObjects, xlsxScanOLEObjects(sc, p.pkg, sm.partPath)...)
					}
				case "controls":
					if sc.kind == xmlStart {
						sh.ActiveXControls = append(sh.ActiveXControls, xlsxScanControls(sc, p.pkg, sm.partPath, ctrlRIDs)...)
					}
				case "control":
					if sid, ok := parseIntBytes(attrOrEmpty(sc, "shapeId")); ok && sid > 0 {
						if rid := xlsxAttrRelID(sc, "id"); rid != "" {
							ctrlRIDs[int(sid)] = rid
						}
					}
				case "sheetProtection":
					allowWhenZero := func(attr string) bool {
						v, ok := sc.attrString(attr)
						return ok && !parseXMLBoolAttr(v)
					}
					optAllowWhenNotOne := func(attr string) *bool {
						v, ok := sc.attrString(attr)
						if !ok {
							return nil
						}
						allow := !parseXMLBoolAttr(v)
						return &allow
					}
					sp := &SheetProtection{
						Sheet:               parseXMLBoolAttr(sc.attrValue("sheet")),
						Objects:             parseXMLBoolAttr(sc.attrValue("objects")),
						Scenarios:           parseXMLBoolAttr(sc.attrValue("scenarios")),
						FormatCells:         allowWhenZero("formatCells"),
						FormatColumns:       allowWhenZero("formatColumns"),
						FormatRows:          allowWhenZero("formatRows"),
						InsertColumns:       allowWhenZero("insertColumns"),
						InsertRows:          allowWhenZero("insertRows"),
						InsertHyperlinks:    allowWhenZero("insertHyperlinks"),
						DeleteColumns:       allowWhenZero("deleteColumns"),
						DeleteRows:          allowWhenZero("deleteRows"),
						SelectLockedCells:   optAllowWhenNotOne("selectLockedCells"),
						Sort:                allowWhenZero("sort"),
						AutoFilter:          allowWhenZero("autoFilter"),
						PivotTables:         allowWhenZero("pivotTables"),
						SelectUnlockedCells: optAllowWhenNotOne("selectUnlockedCells"),
						Hash:                xlsxParseProtectionHashAttrs(sc, "algorithmName", "hashValue", "saltValue", "spinCount", "password"),
					}
					sh.Protection = sp
				case "dataValidations":
					if sc.kind == xmlStart {
						for _, dv := range xlsxScanDataValidations(sc) {
							dup := false
							for _, ex := range sh.DataValidations {
								if ex.SqRef == dv.SqRef && ex.Type == dv.Type && ex.Operator == dv.Operator && ex.Formula1 == dv.Formula1 && ex.Formula2 == dv.Formula2 {
									dup = true
									break
								}
							}
							if !dup {
								sh.DataValidations = append(sh.DataValidations, dv)
							}
						}
					}
				case "sparklineGroups":
					if sc.kind == xmlStart {
						sh.SparklineGroups = append(sh.SparklineGroups, xlsxScanSparklineGroups(sc, p.theme, pal)...)
					}
				case "conditionalFormatting":
					var dxfs []ConditionalFormatStyle
					if styles != nil {
						dxfs = styles.dxfs
					}
					cf := xlsxScanConditionalFormatting(sc, p.theme, pal, dxfs)
					if len(cf.Rules) > 0 {
						sh.ConditionalFormats = append(sh.ConditionalFormats, cf)
					}
				case "conditionalFormattings":
					if sc.kind == xmlStart {
						x14CFs = append(x14CFs, xlsxScanX14ConditionalFormattings(sc, p.theme, pal)...)
					}
				case "hyperlink":
					hyperlinks = append(hyperlinks, rawHyperlink{
						ref:      sc.attrValue("ref"),
						rid:      xlsxAttrRelID(sc, "id"),
						location: decodeXString(sc.attrValue("location")),
						tooltip:  decodeXString(sc.attrValue("tooltip")),
					})
				case "printOptions":
					if s, ok := sc.attrString("gridLines"); ok {
						sh.PageSetup.PrintGridLines = parseXMLBoolAttr(s)
					}
					if s, ok := sc.attrString("gridLinesSet"); ok {
						v := parseXMLBoolAttr(s)
						sh.PageSetup.GridLinesSet = &v
					}
					if s, ok := sc.attrString("headings"); ok {
						sh.PageSetup.PrintHeadings = parseXMLBoolAttr(s)
					}
					if s, ok := sc.attrString("horizontalCentered"); ok {
						sh.PageSetup.HorizontalCentered = parseXMLBoolAttr(s)
					}
					if s, ok := sc.attrString("verticalCentered"); ok {
						sh.PageSetup.VerticalCentered = parseXMLBoolAttr(s)
					}
				case "pageMargins":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "left")); ok && v >= 0 {
						sh.PageSetup.MarginLeft = v * 72.0
						sh.PageSetup.hasMarginLeft = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "right")); ok && v >= 0 {
						sh.PageSetup.MarginRight = v * 72.0
						sh.PageSetup.hasMarginRight = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "top")); ok && v >= 0 {
						sh.PageSetup.MarginTop = v * 72.0
						sh.PageSetup.hasMarginTop = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "bottom")); ok && v >= 0 {
						sh.PageSetup.MarginBottom = v * 72.0
						sh.PageSetup.hasMarginBottom = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "header")); ok && v >= 0 {
						sh.PageSetup.MarginHeader = v * 72.0
						sh.PageSetup.hasMarginHeader = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "footer")); ok && v >= 0 {
						sh.PageSetup.MarginFooter = v * 72.0
						sh.PageSetup.hasMarginFooter = true
					}
				case "pageSetup":
					if pid, ok := parseIntBytes(attrOrEmpty(sc, "paperSize")); ok {
						sh.PageSetup.PaperSize = int(pid)
						if dims, dok := xlsxPaperSizes[int(pid)]; dok {
							sh.PageSetup.PaperWidth = dims[0]
							sh.PageSetup.PaperHeight = dims[1]
						}
					}
					if pw, ok := xlsxParseLengthUnitPt(sc.attrValue("paperWidth")); ok && pw > 0 {
						sh.PageSetup.PaperWidth = pw
						sh.PageSetup.HasCustomPaperSize = true
					}
					if ph, ok := xlsxParseLengthUnitPt(sc.attrValue("paperHeight")); ok && ph > 0 {
						sh.PageSetup.PaperHeight = ph
						sh.PageSetup.HasCustomPaperSize = true
					}
					if ori := sc.attrValue("orientation"); ori != "" {
						sh.PageSetup.Landscape = strings.EqualFold(ori, "landscape")
						if !strings.EqualFold(ori, "default") {
							sh.hasExplicitOrientation = true
						}
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "scale")); ok && v > 0 {
						sh.PageSetup.Scale = int(v)
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "fitToWidth")); ok && v >= 0 {
						sh.PageSetup.FitToWidth = int(v)
						sh.PageSetup.hasFitToWidth = true
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "fitToHeight")); ok && v >= 0 {
						sh.PageSetup.FitToHeight = int(v)
						sh.PageSetup.hasFitToHeight = true
					}
					if po := sc.attrValue("pageOrder"); po != "" {
						sh.PageSetup.PageOrder = po
					}
					if fpn, ok := parseIntBytes(attrOrEmpty(sc, "firstPageNumber")); ok && fpn >= 0 {
						sh.PageSetup.FirstPageNumber = int(fpn)
						sh.PageSetup.hasFirstPageNumber = true
					}
					if ufpn, ok := sc.attrString("useFirstPageNumber"); ok {
						sh.PageSetup.UseFirstPageNumber = parseXMLBoolAttr(ufpn)
					}
					if bws, ok := sc.attrString("blackAndWhite"); ok {
						sh.PageSetup.BlackAndWhite = parseXMLBoolAttr(bws)
					}
					if dr, ok := sc.attrString("draft"); ok {
						sh.PageSetup.Draft = parseXMLBoolAttr(dr)
					}
					if cp, ok := parseIntBytes(attrOrEmpty(sc, "copies")); ok && cp > 0 {
						sh.PageSetup.Copies = int(cp)
					}
					if hd, ok := parseIntBytes(attrOrEmpty(sc, "horizontalDpi")); ok && hd > 0 {
						sh.PageSetup.HorizontalDPI = int(hd)
					}
					if vd, ok := parseIntBytes(attrOrEmpty(sc, "verticalDpi")); ok && vd > 0 {
						sh.PageSetup.VerticalDPI = int(vd)
					}
					if errs := sc.attrValue("errors"); errs != "" {
						sh.PageSetup.Errors = errs
					}
					if cc := sc.attrValue("cellComments"); cc != "" {
						sh.PageSetup.CellComments = cc
					}
				case "headerFooter":
					sh.PageSetup.HeaderFooter.DifferentOddEven = parseXMLBoolAttr(sc.attrValue("differentOddEven"))
					sh.PageSetup.HeaderFooter.DifferentFirst = parseXMLBoolAttr(sc.attrValue("differentFirst"))
					if s, ok := sc.attrString("scaleWithDoc"); ok {
						v := parseXMLBoolAttr(s)
						sh.PageSetup.HeaderFooter.ScaleWithDoc = &v
					}
					if s, ok := sc.attrString("alignWithMargins"); ok {
						v := parseXMLBoolAttr(s)
						sh.PageSetup.HeaderFooter.AlignWithMargins = &v
					}
					inHF = sc.kind == xmlStart
				case "oddHeader":
					if inHF && sc.kind == xmlStart {
						sh.PageSetup.HeaderFooter.OddHeader = decodeXString(sc.readElementText())
					}
				case "oddFooter":
					if inHF && sc.kind == xmlStart {
						sh.PageSetup.HeaderFooter.OddFooter = decodeXString(sc.readElementText())
					}
				case "evenHeader":
					if inHF && sc.kind == xmlStart {
						sh.PageSetup.HeaderFooter.EvenHeader = decodeXString(sc.readElementText())
					}
				case "evenFooter":
					if inHF && sc.kind == xmlStart {
						sh.PageSetup.HeaderFooter.EvenFooter = decodeXString(sc.readElementText())
					}
				case "firstHeader":
					if inHF && sc.kind == xmlStart {
						sh.PageSetup.HeaderFooter.FirstHeader = decodeXString(sc.readElementText())
					}
				case "firstFooter":
					if inHF && sc.kind == xmlStart {
						sh.PageSetup.HeaderFooter.FirstFooter = decodeXString(sc.readElementText())
					}
				case "rowBreaks":
					if sc.kind == xmlStart {
						inRowBreaks = true
					}
				case "colBreaks":
					if sc.kind == xmlStart {
						inColBreaks = true
					}
				case "brk":
					if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && id > 0 {
						pb := SheetPageBreak{
							ID:     int(id),
							Manual: parseXMLBoolAttr(sc.attrValue("man")),
							Pivot:  parseXMLBoolAttr(sc.attrValue("pt")),
						}
						if mv, mok := parseIntBytes(attrOrEmpty(sc, "min")); mok {
							pb.Min = int(mv)
							pb.hasMin = true
						}
						if mv, mok := parseIntBytes(attrOrEmpty(sc, "max")); mok {
							pb.Max = int(mv)
							pb.hasMax = true
						}
						if inRowBreaks {
							sh.RowBreaks = append(sh.RowBreaks, pb)
						} else if inColBreaks {
							sh.ColBreaks = append(sh.ColBreaks, pb)
						}
					}
				case "drawing":
					if rid := xlsxAttrRelID(sc, "id"); rid != "" {
						drawingRIDs = append(drawingRIDs, rid)
					}
				case "legacyDrawing":
					if rid := xlsxAttrRelID(sc, "id"); rid != "" {
						legacyDrawRIDs = append(legacyDrawRIDs, rid)
					}
				case "legacyDrawingHF":
					if rid := xlsxAttrRelID(sc, "id"); rid != "" {
						legacyHFRIDs = append(legacyHFRIDs, rid)
					}
				case "picture":
					if rid := xlsxAttrRelID(sc, "id"); rid != "" {
						bgPicRID = rid
					}
				case "tablePart":
					if rid := xlsxAttrRelID(sc, "id"); rid != "" {
						tableRIDs = append(tableRIDs, rid)
					}
				}
			case xmlEnd:
				switch string(sc.local) {
				case "rowBreaks":
					inRowBreaks = false
				case "colBreaks":
					inColBreaks = false
				case "headerFooter":
					inHF = false
				case "sheetView":
					inSheetView = false
				case "sheetPr":
					inSheetPr = false
				}
			}
		}
		if sh.PageSetup.FitToPage {
			if !sh.PageSetup.hasFitToWidth {
				sh.PageSetup.FitToWidth = 1
			}
			if !sh.PageSetup.hasFitToHeight {
				sh.PageSetup.FitToHeight = 1
			}
		}
		for _, psItem := range pendingSharedList {
			if master, ok := sharedMasters[psItem.si]; ok {
				if rowMap := sh.Rows[psItem.row]; rowMap != nil {
					if c, exists := rowMap[psItem.col]; exists {
						shifted := xlsxShiftFormula(master.formula, psItem.row-master.row, psItem.col-master.col)
						c.Formula = shifted
						c.sharedShiftedFormula = shifted
						rowMap[psItem.col] = c
					}
				}
			}
		}
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				if !cell.DynamicArray || cell.SpillRef == "" {
					continue
				}
				rng, ok := xlsxParseRangeRef(cell.SpillRef)
				if !ok {
					continue
				}
				for sr := rng.StartRow; sr <= rng.EndRow; sr++ {
					rowMap := sh.Rows[sr]
					if rowMap == nil {
						continue
					}
					for scCol := rng.StartCol; scCol <= rng.EndCol; scCol++ {
						if sr == r && scCol == c {
							continue
						}
						if scCell, exists := rowMap[scCol]; exists && scCell.Formula == "" {
							scCell.IsSpill = true
							rowMap[scCol] = scCell
						}
					}
				}
			}
		}
		if len(x14CFs) > 0 {
			sh.ConditionalFormats = xlsxMergeX14ConditionalFormats(sh.ConditionalFormats, x14CFs)
		}
		if len(hyperlinks) > 0 {
			sheetRelMap := make(map[string]opcRel)
			if rels, rerr := p.pkg.relsFor(sm.partPath); rerr == nil {
				for _, r := range rels {
					sheetRelMap[r.ID] = r
				}
			}
			for _, hl := range hyperlinks {
				uri := ""
				if hl.rid != "" {
					if r, ok := sheetRelMap[hl.rid]; ok {
						uri = r.Target
					}
				}
				if uri != "" && hl.location != "" && !strings.Contains(uri, "#") {
					uri = uri + "#" + hl.location
				}
				loc := hl.location
				if uri != "" && loc != "" {
					loc = ""
				}
				rng, ok := xlsxParseRangeRef(hl.ref)
				if !ok {
					continue
				}
				spanR := int64(rng.EndRow - rng.StartRow + 1)
				spanC := int64(rng.EndCol - rng.StartCol + 1)
				if spanR <= 0 || spanC <= 0 {
					continue
				}
				if spanR > xlsxMaxRangeHyperlinkExpand || spanC > xlsxMaxRangeHyperlinkExpand || spanR*spanC > xlsxMaxRangeHyperlinkExpand {
					sh.rangeHyperlinks = append(sh.rangeHyperlinks, xlsxSheetHyperlink{
						rng:      rng,
						uri:      uri,
						location: loc,
						tooltip:  hl.tooltip,
					})
					for r, rowMap := range sh.Rows {
						if r < rng.StartRow || r > rng.EndRow {
							continue
						}
						for c, cell := range rowMap {
							if c < rng.StartCol || c > rng.EndCol {
								continue
							}
							cell.LinkURI = uri
							cell.LinkLocation = loc
							cell.LinkTooltip = hl.tooltip
							rowMap[c] = cell
						}
					}
					continue
				}
				for r := rng.StartRow; r <= rng.EndRow; r++ {
					for c := rng.StartCol; c <= rng.EndCol; c++ {
						rowMap := sh.Rows[r]
						if rowMap == nil {
							rowMap = make(map[int]Cell)
							sh.Rows[r] = rowMap
						}
						cell := rowMap[c]
						cell.LinkURI = uri
						cell.LinkLocation = loc
						cell.LinkTooltip = hl.tooltip
						rowMap[c] = cell
					}
				}
			}
		}
		if bgPicRID != "" {
			if target, ok := p.pkg.resolveRel(sm.partPath, bgPicRID); ok {
				if raw, rerr := p.pkg.readPart(target); rerr == nil && len(raw) > 0 {
					sh.BackgroundImage = raw
					sh.BackgroundFormat = baseimg.Detect(raw)
					if sh.BackgroundFormat == "" {
						sh.BackgroundFormat = "png"
					}
				}
			}
		}
		for _, rid := range tableRIDs {
			if target, ok := p.pkg.resolveRel(sm.partPath, rid); ok {
				if raw, rerr := p.pkg.readPart(target); rerr == nil && len(raw) > 0 {
					if tbl, tok := xlsxParseTableXML(raw); tok {
						tbl.origPartPath = target
						snap := xlsxCloneSheetTable(tbl, false)
						tbl.origSnapshot = &snap
						sh.Tables = append(sh.Tables, tbl)
						if tbl.Ref.EndRow > sh.MaxRow {
							sh.MaxRow = tbl.Ref.EndRow
						}
						if tbl.Ref.EndCol > sh.MaxCol {
							sh.MaxCol = tbl.Ref.EndCol
						}
					}
				}
			}
		}
		if ptRels, pterr := p.pkg.relsByType(sm.partPath, xlsxRelPivotTable); pterr == nil {
			ptStyles := p.loadStyles()
			for _, r := range ptRels {
				target := p.pkg.resolveTarget(sm.partPath, r.Target)
				if pt, ok := xlsxParsePivotTableXML(p.pkg, target, ptStyles); ok {
					sh.PivotTables = append(sh.PivotTables, pt)
					if pt.Location.EndRow > sh.MaxRow {
						sh.MaxRow = pt.Location.EndRow
					}
					if pt.Location.EndCol > sh.MaxCol {
						sh.MaxCol = pt.Location.EndCol
					}
				}
			}
		}
		var threadedComments []SheetComment
		threadedCells := make(map[xlsxMergeKey]bool)
		if tcRels, tcerr := p.pkg.relsByType(sm.partPath, xlsxRelThreadedComments); tcerr == nil {
			for _, r := range tcRels {
				target := p.pkg.resolveTarget(sm.partPath, r.Target)
				if raw, rerr := p.pkg.readPart(target); rerr == nil && len(raw) > 0 {
					for _, tc := range xlsxParseThreadedCommentsXML(raw, p.persons) {
						threadedComments = append(threadedComments, tc)
						threadedCells[xlsxMergeKey{row: tc.Row, col: tc.Col}] = true
					}
				}
			}
		}
		if cRels, cerr := p.pkg.relsByType(sm.partPath, relTypeComments); cerr == nil {
			for _, r := range cRels {
				target := p.pkg.resolveTarget(sm.partPath, r.Target)
				if raw, rerr := p.pkg.readPart(target); rerr == nil && len(raw) > 0 {
					for _, cm := range xlsxParseCommentsXML(raw, p.theme, pal) {
						if threadedCells[xlsxMergeKey{row: cm.Row, col: cm.Col}] && xlsxIsThreadedCommentFallback(cm.Text) {
							continue
						}
						sh.Comments = append(sh.Comments, cm)
					}
				}
			}
		}
		sh.Comments = append(sh.Comments, threadedComments...)
		for _, rid := range drawingRIDs {
			if target, ok := p.pkg.resolveRel(sm.partPath, rid); ok {
				if len(drawingRIDs) == 1 && sh.origDrawingPath == "" {
					sh.origDrawingPath = target
				}
				imgs, objs := xlsxParseDrawingXML(p.pkg, target, p.theme)
				sh.Images = append(sh.Images, imgs...)
				sh.drawings = append(sh.drawings, objs...)
				sh.Shapes = append(sh.Shapes, xlsxExtractSheetShapesFromDrawings(p.pkg, objs, p.themeStyle)...)
				sh.Charts = append(sh.Charts, xlsxExtractSheetChartsFromDrawings(p.pkg, objs, p.theme)...)
			}
		}
		for _, rid := range legacyDrawRIDs {
			if target, ok := p.pkg.resolveRel(sm.partPath, rid); ok {
				if raw, rerr := p.pkg.readPart(target); rerr == nil && len(raw) > 0 {
					if metaMap := xlsxParseCommentVMLMeta(raw); len(metaMap) > 0 && len(sh.Comments) > 0 {
						for ci := range sh.Comments {
							k := xlsxMergeKey{row: sh.Comments[ci].Row, col: sh.Comments[ci].Col}
							if m, mok := metaMap[k]; mok {
								v := m.visible
								sh.Comments[ci].Visible = &v
								if m.hasAnchor {
									sh.Comments[ci].HasAnchor = true
									sh.Comments[ci].FromCol = m.fromCol
									sh.Comments[ci].FromColOff = m.fromColOff
									sh.Comments[ci].FromRow = m.fromRow
									sh.Comments[ci].FromRowOff = m.fromRowOff
									sh.Comments[ci].ToCol = m.toCol
									sh.Comments[ci].ToColOff = m.toColOff
									sh.Comments[ci].ToRow = m.toRow
									sh.Comments[ci].ToRowOff = m.toRowOff
								}
							}
						}
					}
					if ctrls := xlsxParseFormControlsFromVML(raw, p.pkg, sm.partPath, ctrlRIDs); len(ctrls) > 0 {
						sh.FormControls = append(sh.FormControls, ctrls...)
					}
					if filteredVML := xlsxFilterVMLNonNoteShapes(raw); len(filteredVML) > 0 {
						if len(sh.vmlRaw) == 0 {
							sh.vmlRaw = bytes.Clone(filteredVML)
							if vRels, vrErr := p.pkg.partRelsList(target); vrErr == nil && len(vRels) > 0 {
								vRelMap := make(map[string]opcRel, len(vRels))
								for _, vr := range vRels {
									if !isOPCSignatureRel(p.pkg, target, vr) {
										vRelMap[vr.ID] = vr
									}
								}
								sh.vmlRels = xlsxExtractExtraRelsFromRawXML(filteredVML, "", p.pkg, target, vRelMap)
							}
						}
						if node := parseVMLDocument(filteredVML); node != nil && len(node.Shapes) > 0 {
							sh.vmlShapes = append(sh.vmlShapes, node.Shapes...)
							sh.vmlPartPath = target
						}
					}
				}
			}
		}
		if qtRels, qterr := p.pkg.relsByType(sm.partPath, xlsxRelQueryTable); qterr == nil {
			for _, r := range qtRels {
				target := p.pkg.resolveTarget(sm.partPath, r.Target)
				if raw, rerr := p.pkg.readPart(target); rerr == nil && len(raw) > 0 {
					if qt, qok := xlsxParseQueryTableXML(raw); qok {
						sh.QueryTables = append(sh.QueryTables, qt)
						sh.origQueryTablePaths = append(sh.origQueryTablePaths, target)
					}
				}
			}
			if len(sh.QueryTables) > 0 {
				sh.origQueryTables = append([]SheetQueryTable(nil), sh.QueryTables...)
			}
		}
		if slicers := xlsxParseSlicersForSheet(p.pkg, p.wbPath, sm.partPath); len(slicers) > 0 {
			if sRels, serr := p.pkg.relsByType(sm.partPath, xlsxRelSlicer); serr == nil {
				for _, r := range sRels {
					if tgt := p.pkg.resolveTarget(sm.partPath, r.Target); tgt != "" {
						sh.origSlicerPaths = append(sh.origSlicerPaths, tgt)
					}
				}
			}
			for si := range slicers {
				for _, dobj := range sh.drawings {
					if dobj.kind != xlsxDrawSlicer {
						continue
					}
					if strings.EqualFold(dobj.slicerName, slicers[si].Name) || (dobj.slicerName == "" && strings.EqualFold(dobj.name, slicers[si].Name)) {
						slicers[si].FromCol = dobj.fromCol
						slicers[si].FromRow = dobj.fromRow
						slicers[si].FromColOff = dobj.fromColOff
						slicers[si].FromRowOff = dobj.fromRowOff
						slicers[si].ToCol = dobj.toCol
						slicers[si].ToRow = dobj.toRow
						slicers[si].ToColOff = dobj.toColOff
						slicers[si].ToRowOff = dobj.toRowOff
						slicers[si].Width = dobj.width
						slicers[si].Height = dobj.height
						slicers[si].OneCell = dobj.anchorMode == 1
						slicers[si].Absolute = dobj.anchorMode == 2
						slicers[si].AbsX = dobj.absX
						slicers[si].AbsY = dobj.absY
						slicers[si].EditAs = dobj.editAs
						slicers[si].Hidden = dobj.hidden
						if dobj.noPrint {
							f := false
							slicers[si].PrintObject = &f
						}
						break
					}
				}
			}
			sh.Slicers = append(sh.Slicers, slicers...)
		}
		if timelines := xlsxParseTimelinesForSheet(p.pkg, p.wbPath, sm.partPath); len(timelines) > 0 {
			if tRels, terr := p.pkg.relsByType(sm.partPath, xlsxRelTimeline); terr == nil {
				for _, r := range tRels {
					if tgt := p.pkg.resolveTarget(sm.partPath, r.Target); tgt != "" {
						sh.origTimelinePaths = append(sh.origTimelinePaths, tgt)
					}
				}
			}
			for ti := range timelines {
				for _, dobj := range sh.drawings {
					if dobj.kind != xlsxDrawTimeline {
						continue
					}
					if strings.EqualFold(dobj.timelineName, timelines[ti].Name) || (dobj.timelineName == "" && strings.EqualFold(dobj.name, timelines[ti].Name)) {
						timelines[ti].FromCol = dobj.fromCol
						timelines[ti].FromRow = dobj.fromRow
						timelines[ti].FromColOff = dobj.fromColOff
						timelines[ti].FromRowOff = dobj.fromRowOff
						timelines[ti].ToCol = dobj.toCol
						timelines[ti].ToRow = dobj.toRow
						timelines[ti].ToColOff = dobj.toColOff
						timelines[ti].ToRowOff = dobj.toRowOff
						timelines[ti].Width = dobj.width
						timelines[ti].Height = dobj.height
						timelines[ti].OneCell = dobj.anchorMode == 1
						timelines[ti].Absolute = dobj.anchorMode == 2
						timelines[ti].AbsX = dobj.absX
						timelines[ti].AbsY = dobj.absY
						timelines[ti].EditAs = dobj.editAs
						timelines[ti].Hidden = dobj.hidden
						if dobj.noPrint {
							f := false
							timelines[ti].PrintObject = &f
						}
						break
					}
				}
			}
			sh.Timelines = append(sh.Timelines, timelines...)
		}
		for _, rid := range legacyHFRIDs {
			if target, ok := p.pkg.resolveRel(sm.partPath, rid); ok {
				if hfImgs := xlsxParseLegacyDrawingHF(p.pkg, target); len(hfImgs) > 0 {
					if sh.HeaderFooterImages == nil {
						sh.HeaderFooterImages = make(map[string]SheetHeaderFooterImage, len(hfImgs))
					}
					for k, v := range hfImgs {
						sh.HeaderFooterImages[k] = v
					}
				}
			}
		}
		sh.loadedImgCount = len(sh.Images)
		sh.loadedShapeCount = len(sh.Shapes)
		sh.loadedChartCount = len(sh.Charts)
		if sh.origDrawingPath != "" || len(sh.drawings) > 0 || len(sh.origSlicerPaths) > 0 || len(sh.origTimelinePaths) > 0 {
			if len(sh.Images) > 0 {
				sh.origImages = make([]SheetImage, len(sh.Images))
				for idx, img := range sh.Images {
					sh.origImages[idx] = xlsxCloneSheetImage(img)
				}
			}
			if len(sh.Shapes) > 0 {
				sh.origShapes = make([]SheetShape, len(sh.Shapes))
				for idx, shp := range sh.Shapes {
					sh.origShapes[idx] = xlsxCloneSheetShape(shp)
				}
			}
			if len(sh.Charts) > 0 {
				sh.origCharts = make([]SheetChart, len(sh.Charts))
				for idx, sc := range sh.Charts {
					sh.origCharts[idx] = xlsxCloneSheetChart(sc)
				}
			}
			if len(sh.Slicers) > 0 {
				sh.origSlicers = make([]SheetSlicer, len(sh.Slicers))
				for idx, sl := range sh.Slicers {
					sh.origSlicers[idx] = xlsxCloneSheetSlicer(sl)
				}
			}
			if len(sh.Timelines) > 0 {
				sh.origTimelines = make([]SheetTimeline, len(sh.Timelines))
				for idx, tl := range sh.Timelines {
					sh.origTimelines[idx] = xlsxCloneSheetTimeline(tl)
				}
			}
		}
		if len(sh.HiddenRows) > 0 {
			markFilterHidden := func(af *SheetAutoFilter) {
				if af == nil || len(af.FilterColumns) == 0 || strings.TrimSpace(af.Ref) == "" {
					return
				}
				rng, ok := xlsxParseRangeRef(af.Ref)
				if !ok || rng.EndRow <= rng.StartRow {
					return
				}
				for r, h := range sh.HiddenRows {
					if h && r > rng.StartRow && r <= rng.EndRow {
						if sh.filterHiddenRows == nil {
							sh.filterHiddenRows = make(map[int]bool)
						}
						sh.filterHiddenRows[r] = true
					}
				}
			}
			markFilterHidden(sh.AutoFilter)
			for ti := range sh.Tables {
				markFilterHidden(sh.Tables[ti].AutoFilter)
			}
		}
		sm.sheet.Store(sh)
	})
	if sm.err != nil {
		return nil, sm.err
	}
	return sm.sheet.Load(), nil
}

// sheetAllowed 判断指定工作表名称是否满足ReaderOption配置的sheetFilter过滤条件
// 入参: name 工作表名称
// 返回: bool 是否纳入解析、渲染与提取
func (p *xlsxProvider) sheetAllowed(name string) bool {
	if len(p.sheetFilter) == 0 {
		return true
	}
	for _, want := range p.sheetFilter {
		if MatchSheetName(name, want) {
			return true
		}
	}
	return false
}

// layoutOptions 返回当前提供者生效的全局Excel分页渲染覆盖选项
// 返回: xlsxLayoutOptions 全局分页渲染覆盖选项
func (p *xlsxProvider) layoutOptions() xlsxLayoutOptions {
	return xlsxLayoutOptions{
		fitToWidth:         p.excelFitToWidth,
		autoLandscape:      p.excelAutoLandscape,
		showGridLines:      p.excelShowGridLines,
		showComments:       p.showComments,
		evaluateAutoFilter: p.excelEvalFilter,
		fileName:           p.sourceFileName,
	}
}

// ensureFormulasEvaluated 加载全部工作表并在隔离副本上事务性执行公式求值，遇上下文取消或超时绝不污染缓存或标记已求值
// 入参: ctx 取消上下文，nil采用Background
// 返回: []*Sheet 已加载的全部工作表指针切片, error 取消错误
func (p *xlsxProvider) ensureFormulasEvaluated(ctx context.Context) ([]*Sheet, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	all := make([]*Sheet, len(p.sheets))
	for i := range p.sheets {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		sh, err := p.loadSheet(i)
		if err == nil {
			all[i] = sh
		}
	}
	p.evalMu.Lock()
	defer p.evalMu.Unlock()
	if p.evalDone {
		for i, sm := range p.sheets {
			all[i] = sm.sheet.Load()
		}
		return all, nil
	}
	forceAll := p.forceRecalc || (p.calcProps != nil && p.calcProps.FullCalcOnLoad)
	var pal *[64][3]uint8
	if st := p.loadStyles(); st != nil {
		pal = &st.palette
	}
	staged := make([]*Sheet, len(all))
	for i, sh := range all {
		if sh != nil {
			staged[i] = xlsxCloneSheetWithOrigin(sh, true)
		}
	}
	if err := xlsxEvalWorkbookContextWithCalcPal(ctx, staged, p.definedNames, p.externalLinks, p.date1904, p.calcProps, forceAll, pal); err != nil {
		return nil, err
	}
	for i, sh := range staged {
		if sh != nil {
			p.sheets[i].sheet.Store(sh)
			all[i] = sh
		}
	}
	p.evalDone = true
	return all, nil
}

// buildWorkbookContext 携带上下文组装包含匹配工作表深拷贝、定义名称、外部链接、自定义视图、计算链、作者档案与源包引用的导出Workbook结构
// 入参: ctx 取消上下文, props 文档核心与扩展属性
// 返回: *Workbook 导出工作簿实例, error 取消或加载工作表错误
func (p *xlsxProvider) buildWorkbookContext(ctx context.Context, props DocProperties) (*Workbook, error) {
	if _, err := p.ensureFormulasEvaluated(ctx); err != nil {
		return nil, err
	}
	p.loadCalcChain()
	pubTheme := publicThemeFromData(p.theme)
	var snapTheme *Theme
	if pubTheme != nil {
		snapTheme = publicThemeFromData(p.theme)
		snapTheme.RawXML = bytes.Clone(pubTheme.RawXML)
	}
	wb := &Workbook{
		Properties:             props,
		Theme:                  pubTheme,
		CodeName:               p.codeName,
		Sheets:                 make([]*Sheet, 0, len(p.sheets)),
		DefinedNames:           append([]DefinedName(nil), p.definedNames...),
		Connections:            xlsxCloneWorkbookConnections(p.connections),
		origConnections:        xlsxCloneWorkbookConnections(p.connections),
		origConnectionsOpenTag: p.connectionsOpenTag,
		CustomViews:            make([]WorkbookCustomView, len(p.customViews)),
		CalcChain:              append([]WorkbookCalcChainEntry(nil), p.calcChain...),
		Persons:                append([]WorkbookCommentPerson(nil), p.personList...),
		ActiveSheet:            p.activeSheet,
		Date1904:               p.date1904,
		srcPkg:                 p.pkg,
		origThemePath:          p.themePath,
		origThemeRaw:           bytes.Clone(p.origThemeRaw),
		origThemeSnapshot:      snapTheme,
	}
	for i, cv := range p.customViews {
		cp := cv
		if cv.IncludePrintSettings != nil {
			v := *cv.IncludePrintSettings
			cp.IncludePrintSettings = &v
		}
		if cv.IncludeHiddenRowCol != nil {
			v := *cv.IncludeHiddenRowCol
			cp.IncludeHiddenRowCol = &v
		}
		if cv.ShowHorizontalScroll != nil {
			v := *cv.ShowHorizontalScroll
			cp.ShowHorizontalScroll = &v
		}
		if cv.ShowVerticalScroll != nil {
			v := *cv.ShowVerticalScroll
			cp.ShowVerticalScroll = &v
		}
		if cv.ShowSheetTabs != nil {
			v := *cv.ShowSheetTabs
			cp.ShowSheetTabs = &v
		}
		if cv.ShowFormulaBar != nil {
			v := *cv.ShowFormulaBar
			cp.ShowFormulaBar = &v
		}
		if cv.ShowStatusbar != nil {
			v := *cv.ShowStatusbar
			cp.ShowStatusbar = &v
		}
		wb.CustomViews[i] = cp
	}
	if p.calcProps != nil {
		cp := *p.calcProps
		wb.CalcProps = &cp
	}
	if p.wbView != nil {
		wv := *p.wbView
		if p.wbView.ShowHorizontalScroll != nil {
			v := *p.wbView.ShowHorizontalScroll
			wv.ShowHorizontalScroll = &v
		}
		if p.wbView.ShowVerticalScroll != nil {
			v := *p.wbView.ShowVerticalScroll
			wv.ShowVerticalScroll = &v
		}
		if p.wbView.ShowSheetTabs != nil {
			v := *p.wbView.ShowSheetTabs
			wv.ShowSheetTabs = &v
		}
		wb.View = &wv
	}
	if st := p.loadStyles(); st != nil {
		if len(st.fonts) > 0 {
			wb.NormalFontFamily = st.fonts[0].name
			wb.NormalFontSize = st.fonts[0].size
			wb.normalFontScheme = st.fonts[0].scheme
		}
		if st.hasIndexedColors {
			palCopy := st.palette
			wb.IndexedColors = &palCopy
		}
		if len(st.cellStyles) > 0 {
			wb.NamedStyles = make([]WorkbookNamedStyle, 0, len(st.cellStyles))
			for _, ns := range st.cellStyles {
				wb.NamedStyles = append(wb.NamedStyles, WorkbookNamedStyle{
					Name:         ns.name,
					BuiltinID:    ns.builtinID,
					HasBuiltinID: ns.hasBuiltinID,
					OutlineLevel: ns.outlineLevel,
					Hidden:       ns.hidden,
					Style:        st.materializeStyleXf(ns.xfID, p.theme),
				})
			}
		}
		if len(st.dxfs) > 0 {
			wb.srcDxfs = make([]ConditionalFormatStyle, len(st.dxfs))
			for i := range st.dxfs {
				wb.srcDxfs[i] = *xlsxCloneConditionalFormatStyle(&st.dxfs[i])
			}
		}
		if len(st.tableStyles) > 0 {
			names := make([]string, 0, len(st.tableStyles))
			for k := range st.tableStyles {
				names = append(names, k)
			}
			sort.Strings(names)
			for _, k := range names {
				tsd := st.tableStyles[k]
				wts := WorkbookTableStyle{
					Name:     tsd.name,
					Pivot:    tsd.pivot,
					Table:    tsd.table,
					Elements: make(map[string]ConditionalFormatStyle, len(tsd.elements)),
				}
				for elemType, dxfID := range tsd.elements {
					if dxfID >= 0 && dxfID < len(st.dxfs) {
						wts.Elements[xlsxCanonicalTableStyleType(elemType)] = *xlsxCloneConditionalFormatStyle(&st.dxfs[dxfID])
					}
				}
				if len(tsd.sizes) > 0 {
					wts.ElementSizes = make(map[string]int, len(tsd.sizes))
					for elemType, sz := range tsd.sizes {
						wts.ElementSizes[xlsxCanonicalTableStyleType(elemType)] = sz
					}
				}
				wb.CustomTableStyles = append(wb.CustomTableStyles, wts)
			}
		}
	}
	if len(p.externalLinks) > 0 {
		cloneLinks := func(src []WorkbookExternalLink) []WorkbookExternalLink {
			dst := make([]WorkbookExternalLink, len(src))
			for i, el := range src {
				cp := WorkbookExternalLink{Index: el.Index, Target: el.Target, Sheets: make([]WorkbookExternalLinkSheet, len(el.Sheets))}
				for si, es := range el.Sheets {
					esCopy := WorkbookExternalLinkSheet{Name: es.Name, Cells: make(map[int]map[int]Cell, len(es.Cells))}
					for r, cols := range es.Cells {
						rc := make(map[int]Cell, len(cols))
						for c, cell := range cols {
							rc[c] = cell
						}
						esCopy.Cells[r] = rc
					}
					cp.Sheets[si] = esCopy
				}
				dst[i] = cp
			}
			return dst
		}
		wb.ExternalLinks = cloneLinks(p.externalLinks)
		wb.origExternalLinks = cloneLinks(p.externalLinks)
	}
	if p.protection != nil {
		wp := *p.protection
		wp.Password = bytes.Clone(p.protection.Password)
		wp.Hash = xlsxCloneProtectionHash(p.protection.Hash)
		wb.Protection = &wp
	}
	if p.fileSharing != nil {
		fs := *p.fileSharing
		fs.Password = bytes.Clone(p.fileSharing.Password)
		fs.Hash = xlsxCloneProtectionHash(p.fileSharing.Hash)
		wb.FileSharing = &fs
	}
	origToNew := make(map[int]int, len(p.sheets))
	for i, sm := range p.sheets {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if !p.sheetAllowed(sm.name) {
			continue
		}
		sh, err := p.loadSheet(i)
		if err != nil {
			return nil, err
		}
		cloned := xlsxCloneSheetWithOrigin(sh, true)
		cloned.wb = wb
		origToNew[i] = len(wb.Sheets)
		wb.Sheets = append(wb.Sheets, cloned)
	}
	if len(p.sheetFilter) > 0 {
		if mapped, ok := origToNew[p.activeSheet]; ok {
			wb.ActiveSheet = mapped
		} else {
			wb.ActiveSheet = 0
		}
		if wb.View != nil {
			if mapped, ok := origToNew[wb.View.ActiveTab]; ok {
				wb.View.ActiveTab = mapped
			} else {
				wb.View.ActiveTab = wb.ActiveSheet
			}
			if wb.View.FirstSheet > 0 {
				if mapped, ok := origToNew[wb.View.FirstSheet]; ok {
					wb.View.FirstSheet = mapped
				} else {
					newFirst := 0
					for origIdx := wb.View.FirstSheet; origIdx < len(p.sheets); origIdx++ {
						if mapped, ok := origToNew[origIdx]; ok {
							newFirst = mapped
							break
						}
					}
					wb.View.FirstSheet = newFirst
				}
			}
		}
		if len(wb.DefinedNames) > 0 {
			filteredNames := make([]DefinedName, 0, len(wb.DefinedNames))
			for _, dn := range wb.DefinedNames {
				if dn.HasLocalID {
					mapped, ok := origToNew[dn.LocalSheetID]
					if !ok {
						continue
					}
					dn.LocalSheetID = mapped
				}
				filteredNames = append(filteredNames, dn)
			}
			wb.DefinedNames = filteredNames
		}
	} else {
		if wb.ActiveSheet < 0 || wb.ActiveSheet >= len(wb.Sheets) {
			wb.ActiveSheet = 0
		}
		if wb.View != nil {
			wb.View.ActiveTab = wb.ActiveSheet
		}
	}
	return wb, nil
}

// ensureLayout 并发安全且事务性地计算并缓存所有可见工作表的串联打印分页映射
// 入参: ctx 取消上下文，nil不检查取消, fonts 字体目录
// 返回: error 取消或加载工作表错误
func (p *xlsxProvider) ensureLayout(ctx context.Context, fonts *fontCatalog) error {
	p.layoutMu.RLock()
	if p.layoutBuilt && (fonts == nil || p.layoutFonts == fonts) {
		p.layoutMu.RUnlock()
		return nil
	}
	p.layoutMu.RUnlock()
	p.layoutMu.Lock()
	defer p.layoutMu.Unlock()
	if p.layoutBuilt && (fonts == nil || p.layoutFonts == fonts) {
		return nil
	}
	useFonts := fonts
	layoutFonts := fonts
	if useFonts == nil {
		if p.defaultFonts != nil {
			useFonts = p.defaultFonts
			layoutFonts = p.defaultFonts
		} else {
			useFonts = newFontCatalogWithOptions(FontOptions{DisableSystem: true}, nil)
		}
	}
	allSheets, err := p.ensureFormulasEvaluated(ctx)
	if err != nil {
		return err
	}
	st := p.loadStyles()
	var pal *[64][3]uint8
	if st != nil {
		pal = &st.palette
	}
	var visibleIndices []int
	for i, sm := range p.sheets {
		if !p.sheetAllowed(sm.name) {
			continue
		}
		if !sm.hidden {
			visibleIndices = append(visibleIndices, i)
		}
	}
	if len(visibleIndices) == 0 && len(p.sheets) > 0 && len(p.sheetFilter) == 0 {
		visibleIndices = append(visibleIndices, 0)
	}
	layOpts := p.layoutOptions()
	layOpts.styles = st
	newLayouts := make(map[int]*xlsxSheetLayout, len(visibleIndices))
	newSheetStart := make(map[int]int, len(visibleIndices))
	var newPageRefs []xlsxPageRef
	for _, si := range visibleIndices {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		sh, err := p.loadSheet(si)
		if err != nil {
			return err
		}
		layout := xlsxComputeSheetLayout(sh, useFonts, p.theme, si, allSheets, p.definedNames, p.externalLinks, p.date1904, pal, layOpts)
		newLayouts[si] = layout
		newSheetStart[si] = len(newPageRefs)
		for pi := range layout.slices {
			newPageRefs = append(newPageRefs, xlsxPageRef{sheetIdx: si, sliceIdx: pi})
		}
	}
	p.layouts = newLayouts
	p.sheetStart = newSheetStart
	p.pageRefs = newPageRefs
	p.layoutBuilt = true
	p.layoutFonts = layoutFonts
	return nil
}

// pageCount 返回全部可见工作表串联分页后的逻辑总页数
// 入参: ctx 取消上下文，nil不检查取消, fonts 字体目录
// 返回: int 逻辑总页数, error 取消或排版错误
func (p *xlsxProvider) pageCount(ctx context.Context, fonts *fontCatalog) (int, error) {
	if err := p.ensureLayout(ctx, fonts); err != nil {
		return 0, err
	}
	p.layoutMu.RLock()
	n := len(p.pageRefs)
	p.layoutMu.RUnlock()
	return n, nil
}

// pageSize 返回指定全局页码对应的逻辑页面宽高（单位pt）
// 入参: ctx 取消上下文，nil不检查取消, index 全局0基页码, fonts 字体目录
// 返回: float64 页面宽度pt, float64 页面高度pt, error 取消、越界或排版错误
func (p *xlsxProvider) pageSize(ctx context.Context, index int, fonts *fontCatalog) (float64, float64, error) {
	if err := p.ensureLayout(ctx, fonts); err != nil {
		return 0, 0, err
	}
	p.layoutMu.RLock()
	defer p.layoutMu.RUnlock()
	if index < 0 || index >= len(p.pageRefs) {
		return 0, 0, fmt.Errorf("%w: page index %d", ErrOutOfRange, index)
	}
	ref := p.pageRefs[index]
	lay := p.layouts[ref.sheetIdx]
	return lay.pageW, lay.pageH, nil
}

// pagesInfo 返回全部串联分页后的逻辑页面元信息切片
// 入参: ctx 取消上下文，nil不检查取消, fonts 字体目录
// 返回: []PageInfo 逻辑页元信息切片, error 取消或排版错误
func (p *xlsxProvider) pagesInfo(ctx context.Context, fonts *fontCatalog) ([]PageInfo, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if err := p.ensureLayout(ctx, fonts); err != nil {
		return nil, err
	}
	p.layoutMu.RLock()
	defer p.layoutMu.RUnlock()
	out := make([]PageInfo, len(p.pageRefs))
	for i, ref := range p.pageRefs {
		var w, h float64
		var sheetPages int
		if lay := p.layouts[ref.sheetIdx]; lay != nil {
			w = lay.pageW
			h = lay.pageH
			sheetPages = len(lay.slices)
		}
		var sheetName, partPath string
		var hidden bool
		if ref.sheetIdx >= 0 && ref.sheetIdx < len(p.sheets) {
			sm := p.sheets[ref.sheetIdx]
			sheetName = sm.name
			partPath = sm.partPath
			hidden = sm.hidden
		}
		out[i] = PageInfo{
			PageIndex:      i,
			Width:          w,
			Height:         h,
			SlideIndex:     -1,
			SectionIndex:   -1,
			SheetIndex:     ref.sheetIdx,
			SheetName:      sheetName,
			PartPath:       partPath,
			SheetPageIndex: ref.sliceIdx,
			SheetPageCount: sheetPages,
			Hidden:         hidden,
		}
	}
	return out, nil
}

// sheetPageRanges 按物理工作表顺序返回每张工作表的全局分页起始页码、页数与可见性元数据
// 入参: ctx 取消上下文，nil不检查取消, fonts 字体目录
// 返回: []SheetPageRange 物理工作表分页区间切片, error 取消或排版错误
func (p *xlsxProvider) sheetPageRanges(ctx context.Context, fonts *fontCatalog) ([]SheetPageRange, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if err := p.ensureLayout(ctx, fonts); err != nil {
		return nil, err
	}
	p.layoutMu.RLock()
	defer p.layoutMu.RUnlock()
	out := make([]SheetPageRange, len(p.sheets))
	for i, sm := range p.sheets {
		startPage := -1
		pageCount := 0
		if sp, ok := p.sheetStart[i]; ok {
			if lay := p.layouts[i]; lay != nil && len(lay.slices) > 0 {
				startPage = sp
				pageCount = len(lay.slices)
			}
		}
		out[i] = SheetPageRange{
			SheetIndex: i,
			SheetName:  sm.name,
			PartPath:   sm.partPath,
			StartPage:  startPage,
			PageCount:  pageCount,
			Hidden:     sm.hidden,
			VeryHidden: sm.veryHidden,
		}
	}
	return out, nil
}

// pageScene 构建并返回指定全局页码的统一矢量与语义PageScene
// 入参: ctx 取消上下文，nil不检查取消, index 全局0基页码, fonts 字体目录
// 返回: *PageScene 构建完成的页面场景, error 取消、越界或加载错误
func (p *xlsxProvider) pageScene(ctx context.Context, index int, fonts *fontCatalog) (*PageScene, error) {
	if err := p.ensureLayout(ctx, fonts); err != nil {
		return nil, err
	}
	p.layoutMu.RLock()
	if index < 0 || index >= len(p.pageRefs) {
		p.layoutMu.RUnlock()
		return nil, fmt.Errorf("%w: page index %d", ErrOutOfRange, index)
	}
	ref := p.pageRefs[index]
	lay := p.layouts[ref.sheetIdx]
	layoutsCopy := make(map[int]*xlsxSheetLayout, len(p.layouts))
	for k, v := range p.layouts {
		layoutsCopy[k] = v
	}
	sheetStartCopy := make(map[int]int, len(p.sheetStart))
	for k, v := range p.sheetStart {
		sheetStartCopy[k] = v
	}
	p.layoutMu.RUnlock()
	allSheets, err := p.ensureFormulasEvaluated(ctx)
	if err != nil {
		return nil, err
	}
	sh, err := p.loadSheet(ref.sheetIdx)
	if err != nil {
		return nil, err
	}
	if fonts == nil {
		if p.defaultFonts != nil {
			fonts = p.defaultFonts
		} else {
			fonts = newFontCatalogWithOptions(FontOptions{DisableSystem: true}, nil)
		}
	}
	docTitle := p.sourceFileName
	return xlsxBuildPageScene(index, ref.sheetIdx, ref.sliceIdx, sh, lay, layoutsCopy, fonts, p.themeStyle, p.pkg, p.loadStyles(), allSheets, p.definedNames, p.externalLinks, p.date1904, sheetStartCopy, docTitle, p.layoutOptions()), nil
}

// extractTables 提取工作簿全部结构化表格（提取工作表超级表及同表内超级表范围之外的非空有效数据矩形）
// 入参: ctx 取消上下文，nil采用Background
// 返回: []ExtractedTable 提取的结构化表格列表, error 取消或加载错误
func (p *xlsxProvider) extractTables(ctx context.Context) ([]ExtractedTable, error) {
	if _, err := p.ensureFormulasEvaluated(ctx); err != nil {
		return nil, err
	}
	hasCellData := func(cell Cell) bool {
		return !(cell.Type == CellEmpty && cell.Text == "" && cell.Raw == "" && len(cell.RichText) == 0)
	}
	var out []ExtractedTable
	for si, sm := range p.sheets {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if !p.sheetAllowed(sm.name) {
			continue
		}
		sh, err := p.loadSheet(si)
		if err != nil {
			return nil, err
		}
		if sh == nil || sh.IsChartSheet {
			continue
		}
		inAnyTable := func(r, c int) bool {
			for _, tbl := range sh.Tables {
				if r >= tbl.Ref.StartRow && r <= tbl.Ref.EndRow && c >= tbl.Ref.StartCol && c <= tbl.Ref.EndCol {
					return true
				}
			}
			return false
		}
		if len(sh.Tables) > 0 {
			for _, tbl := range sh.Tables {
				if ctx != nil {
					if err := ctx.Err(); err != nil {
						return nil, err
					}
				}
				r0, c0, r1, c1 := tbl.Ref.StartRow, tbl.Ref.StartCol, tbl.Ref.EndRow, tbl.Ref.EndCol
				if r1 < r0 || c1 < c0 {
					continue
				}
				loc := tbl.Name
				if loc == "" {
					loc = tbl.DisplayName
				}
				if loc == "" {
					loc = xlsxFormatRangeRef(tbl.Ref)
				}
				et := ExtractedTable{
					Location:    loc,
					SheetOrPage: sh.Name,
				}
				dataStart := r0
				if tbl.HeaderRowCount > 0 {
					dataStart = r0 + tbl.HeaderRowCount
				}
				var dataRows []int
				usedColSet := make(map[int]bool)
				maxDataCol := c0
				for r, cols := range sh.Rows {
					if r < r0 || r > r1 {
						continue
					}
					rowNonEmpty := false
					for c, cell := range cols {
						if c < c0 || c > c1 || !hasCellData(cell) {
							continue
						}
						rowNonEmpty = true
						usedColSet[c] = true
						if c > maxDataCol {
							maxDataCol = c
						}
					}
					if rowNonEmpty && r >= dataStart {
						dataRows = append(dataRows, r)
					}
				}
				sort.Ints(dataRows)
				var colList []int
				if c1-c0+1 <= 256 {
					colList = make([]int, c1-c0+1)
					for i := range colList {
						colList[i] = c0 + i
					}
				} else if len(usedColSet) > 0 {
					if maxDataCol-c0+1 <= 256 {
						colList = make([]int, maxDataCol-c0+1)
						for i := range colList {
							colList[i] = c0 + i
						}
					} else {
						colList = make([]int, 0, len(usedColSet))
						for c := range usedColSet {
							colList = append(colList, c)
						}
						sort.Ints(colList)
					}
				} else {
					colCnt := min(256, max(1, min(c1-c0+1, max(len(tbl.Columns), len(tbl.ColumnDefs)))))
					colList = make([]int, colCnt)
					for i := range colList {
						colList[i] = c0 + i
					}
				}
				if tbl.HeaderRowCount > 0 {
					hdrs := make([]string, len(colList))
					for i, c := range colList {
						txt := sh.Cell(r0, c).Text
						if txt == "" && c-c0 < len(tbl.Columns) {
							txt = tbl.Columns[c-c0]
						}
						hdrs[i] = txt
					}
					et.Headers = hdrs
				} else if len(tbl.Columns) > 0 {
					hdrs := make([]string, len(colList))
					for i, c := range colList {
						if c-c0 < len(tbl.Columns) {
							hdrs[i] = tbl.Columns[c-c0]
						}
					}
					et.Headers = hdrs
				}
				for idx, r := range dataRows {
					if idx&255 == 0 && ctx != nil {
						if err := ctx.Err(); err != nil {
							return nil, err
						}
					}
					rowVals := make([]string, len(colList))
					rowMap := sh.Rows[r]
					for i, c := range colList {
						rowVals[i] = rowMap[c].Text
					}
					et.Rows = append(et.Rows, rowVals)
				}
				out = append(out, et)
			}
		}
		minR, maxR, minC, maxC := -1, -1, -1, -1
		var usedRows []int
		usedColSet := make(map[int]bool)
		for r, cols := range sh.Rows {
			rowHas := false
			for c, cell := range cols {
				if !hasCellData(cell) || (len(sh.Tables) > 0 && inAnyTable(r, c)) {
					continue
				}
				rowHas = true
				usedColSet[c] = true
				if minR < 0 || r < minR {
					minR = r
				}
				if r > maxR {
					maxR = r
				}
				if minC < 0 || c < minC {
					minC = c
				}
				if c > maxC {
					maxC = c
				}
			}
			if rowHas {
				usedRows = append(usedRows, r)
			}
		}
		if len(usedRows) == 0 || minR < 0 || maxR < minR || minC < 0 || maxC < minC {
			continue
		}
		sort.Ints(usedRows)
		var colList []int
		if maxC-minC+1 <= 256 {
			colList = make([]int, maxC-minC+1)
			for i := range colList {
				colList[i] = minC + i
			}
		} else {
			colList = make([]int, 0, len(usedColSet))
			for c := range usedColSet {
				colList = append(colList, c)
			}
			sort.Ints(colList)
		}
		locRef := xlsxFormatRangeRef(CellRange{StartRow: minR, StartCol: minC, EndRow: maxR, EndCol: maxC})
		if sh.Hidden || sh.VeryHidden {
			locRef += " [hidden]"
		}
		et := ExtractedTable{
			Location:    locRef,
			SheetOrPage: sh.Name,
		}
		cellOrMergeText := func(r, c int) string {
			if len(sh.Tables) > 0 && inAnyTable(r, c) {
				return ""
			}
			if txt := sh.Cell(r, c).Text; txt != "" {
				return txt
			}
			for _, m := range sh.Merges {
				if r >= m.StartRow && r <= m.EndRow && c >= m.StartCol && c <= m.EndCol {
					if len(sh.Tables) > 0 && inAnyTable(m.StartRow, m.StartCol) {
						return ""
					}
					return sh.Cell(m.StartRow, m.StartCol).Text
				}
			}
			return ""
		}
		hdrs := make([]string, len(colList))
		for i, c := range colList {
			hdrs[i] = cellOrMergeText(usedRows[0], c)
		}
		et.Headers = hdrs
		for idx, r := range usedRows[1:] {
			if idx&255 == 0 && ctx != nil {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			rowVals := make([]string, len(colList))
			for i, c := range colList {
				rowVals[i] = cellOrMergeText(r, c)
			}
			et.Rows = append(et.Rows, rowVals)
		}
		out = append(out, et)
	}
	return out, nil
}

// extractText 按工作表及行列顺序提取工作簿全部格式化纯文本
// 入参: ctx 取消上下文，nil不检查取消
// 返回: string 提取的完整纯文本, error 取消或加载错误
func (p *xlsxProvider) extractText(ctx context.Context) (string, error) {
	if _, err := p.ensureFormulasEvaluated(ctx); err != nil {
		return "", err
	}
	var sb strings.Builder
	wroteSheet := false
	for si, sm := range p.sheets {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return "", err
			}
		}
		if !p.sheetAllowed(sm.name) {
			continue
		}
		sh, err := p.loadSheet(si)
		if err != nil {
			return "", err
		}
		if wroteSheet {
			sb.WriteByte('\n')
		}
		wroteSheet = true
		sb.WriteString(sh.Name)
		if sh.Hidden || sh.VeryHidden {
			sb.WriteString(" [hidden]")
		}
		sb.WriteByte('\n')
		rowKeys := make([]int, 0, len(sh.Rows))
		for r := range sh.Rows {
			rowKeys = append(rowKeys, r)
		}
		sort.Ints(rowKeys)
		for _, r := range rowKeys {
			cols := sh.Rows[r]
			colKeys := make([]int, 0, len(cols))
			for c := range cols {
				colKeys = append(colKeys, c)
			}
			sort.Ints(colKeys)
			wrote := false
			for _, c := range colKeys {
				txt := cols[c].Text
				if txt == "" {
					continue
				}
				if wrote {
					sb.WriteByte('\t')
				}
				sb.WriteString(txt)
				wrote = true
			}
			if wrote {
				sb.WriteByte('\n')
			}
		}
	}
	return sb.String(), nil
}

// outlines 将每个可见工作表的首页作为一级大纲导航条目返回
// 入参: ctx 取消上下文，nil不检查取消
// 返回: []OutlineItem 大纲导航条目切片, error 取消或排版错误
func (p *xlsxProvider) outlines(ctx context.Context) ([]OutlineItem, error) {
	if err := p.ensureLayout(ctx, nil); err != nil {
		return nil, err
	}
	p.layoutMu.RLock()
	defer p.layoutMu.RUnlock()
	var items []OutlineItem
	for si, sm := range p.sheets {
		if startPage, ok := p.sheetStart[si]; ok {
			items = append(items, OutlineItem{
				Title: sm.name,
				Level: 0,
				Page:  startPage,
				Top:   0,
			})
		}
	}
	return items, nil
}

// close 释放XLSX文档提供者持有的内部缓存引用
// 返回: error 关闭错误
func (p *xlsxProvider) close() error {
	p.layoutMu.Lock()
	p.layouts = nil
	p.pageRefs = nil
	p.sheetStart = nil
	p.layoutBuilt = false
	p.layoutFonts = nil
	p.layoutMu.Unlock()
	return nil
}

// SheetPageScene 使用显式SheetRenderOptions构建指定页的XLSX矢量页面场景（支持按需绘制冻结/拆分窗格参考线）
// 入参: ctx 取消上下文, index 全局0基页码, opts 单页渲染覆盖选项
// 返回: *PageScene 构建完成的页面场景, error 关闭、格式错误、越界或加载错误
func (r *Reader) SheetPageScene(ctx context.Context, index int, opts SheetRenderOptions) (*PageScene, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	xp, ok := r.provider.(*xlsxProvider)
	if !ok || xp == nil {
		return nil, ErrUnsupportedFormat
	}
	if err := xp.ensureLayout(ctx, r.fonts); err != nil {
		return nil, err
	}
	xp.layoutMu.RLock()
	if index < 0 || index >= len(xp.pageRefs) {
		xp.layoutMu.RUnlock()
		return nil, fmt.Errorf("%w: page index %d", ErrOutOfRange, index)
	}
	ref := xp.pageRefs[index]
	lay := xp.layouts[ref.sheetIdx]
	layoutsCopy := make(map[int]*xlsxSheetLayout, len(xp.layouts))
	for k, v := range xp.layouts {
		layoutsCopy[k] = v
	}
	sheetStartCopy := make(map[int]int, len(xp.sheetStart))
	for k, v := range xp.sheetStart {
		sheetStartCopy[k] = v
	}
	layOpts := xp.layoutOptions()
	xp.layoutMu.RUnlock()
	if opts.ShowPaneLines != nil {
		v := *opts.ShowPaneLines
		layOpts.showPaneLines = &v
	}
	if opts.ShowGridLines != nil {
		v := *opts.ShowGridLines
		layOpts.showGridLines = &v
	}
	if opts.ShowOutlineSymbols != nil {
		v := *opts.ShowOutlineSymbols
		layOpts.showOutlineSymbols = &v
	}
	if opts.ShowAutoFilterArrows != nil {
		v := *opts.ShowAutoFilterArrows
		layOpts.showAutoFilterArrows = &v
	}
	evalFilterChanged := false
	if opts.EvaluateAutoFilter != nil {
		evalFilterChanged = *opts.EvaluateAutoFilter != layOpts.evaluateAutoFilter
		layOpts.evaluateAutoFilter = *opts.EvaluateAutoFilter
	}
	layOpts.continuousPageNumbers = opts.ContinuousPageNumbers
	layOpts.clock = opts.Clock
	if strings.TrimSpace(opts.FileName) != "" {
		layOpts.fileName = opts.FileName
	}
	layOpts.locale = opts.Locale
	layOpts.dateFormat = opts.DateFormat
	layOpts.timeFormat = opts.TimeFormat
	layOpts.styles = xp.loadStyles()
	allSheets, err := xp.ensureFormulasEvaluated(ctx)
	if err != nil {
		return nil, err
	}
	sh, err := xp.loadSheet(ref.sheetIdx)
	if err != nil {
		return nil, err
	}
	fonts := r.fonts
	if fonts == nil {
		if xp.defaultFonts != nil {
			fonts = xp.defaultFonts
		} else {
			fonts = newFontCatalogWithOptions(FontOptions{DisableSystem: true}, nil)
		}
	}
	sliceIdx := ref.sliceIdx
	if (opts.ShowOutlineSymbols != nil && *opts.ShowOutlineSymbols) || opts.Clock != nil || evalFilterChanged || opts.Locale != "" || opts.DateFormat != "" || opts.TimeFormat != "" {
		var pal *[64][3]uint8
		if st := xp.loadStyles(); st != nil {
			pal = &st.palette
		}
		lay = xlsxComputeSheetLayout(sh, fonts, xp.theme, ref.sheetIdx, allSheets, xp.definedNames, xp.externalLinks, xp.date1904, pal, layOpts)
		if sliceIdx >= len(lay.slices) {
			sliceIdx = len(lay.slices) - 1
		}
	}
	docTitle := layOpts.fileName
	if docTitle == "" && r.file != nil {
		docTitle = r.file.Name()
	}
	scene := xlsxBuildPageScene(index, ref.sheetIdx, sliceIdx, sh, lay, layoutsCopy, fonts, xp.themeStyle, xp.pkg, xp.loadStyles(), allSheets, xp.definedNames, xp.externalLinks, xp.date1904, sheetStartCopy, docTitle, layOpts)
	if r.sceneOutlineMode != SceneOutlineSkip {
		return materializePageSceneOutlines(scene, false), nil
	}
	return scene, nil
}
