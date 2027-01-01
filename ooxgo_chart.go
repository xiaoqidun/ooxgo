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
	"archive/zip"
	"bytes"
	"compress/flate"
	"compress/gzip"
	"compress/zlib"
	"encoding/base64"
	"errors"
	"fmt"
	"io"
	"math"
	"math/bits"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/xiaoqidun/gfxgo"
)

// 图表布局、绘制基准与数据解析安全预算常量
const (
	chartRelTypeUserShapes      = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes"
	chartOuterPadPt             = 8.0
	chartDefaultTitlePt         = 13.0
	chartDefaultAxisPt          = 8.5
	chartDefaultLegendPt        = 8.5
	chartDefaultLabelPt         = 8.0
	chartDefaultGapWidth        = 150.0
	chartDefaultHoleSize        = 50.0
	chartDefaultMarkerPt        = 5.0
	chartDefaultLineWidth       = 1.8
	chartDefaultAxisWidth       = 0.75
	chartDefaultGridWidth       = 0.5
	chartMaxPointIndex          = 2000000
	chartMaxTotalPoints         = 4000000
	chartMaxSurfaceCells        = 2000000
	chartDenseSparseThreshold   = 65536
	chartMaxCategoryLevels      = 64
	chartMaxCategoryMatrixCells = 1 << 20
)

// 图表默认主题调色板槽位与自动数据点标记序列
var (
	chartAccentSlots = [6]string{"accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}
	chartAutoMarkers = [9]string{"circle", "square", "diamond", "triangle", "x", "star", "plus", "dash", "dot"}
)

// cxWorldGeoRegions 内置低多边形世界主要国家与大洲矢量轮廓表（经度[-180,180]、纬度[-60,85]）
var cxWorldGeoRegions = []cxGeoRegion{
	{aliases: []string{"canada", "ca", "can", "加拿大"}, center: [2]float64{-106, 58}, rings: [][][2]float64{{{-141, 69}, {-125, 70}, {-95, 70}, {-79, 63}, {-64, 60}, {-56, 51}, {-66, 45}, {-75, 45}, {-83, 42}, {-95, 49}, {-123, 49}, {-133, 55}, {-141, 60}}}},
	{aliases: []string{"usa", "us", "united states", "united states of america", "america", "美国"}, center: [2]float64{-98, 39}, rings: [][][2]float64{{{-124, 48}, {-95, 49}, {-83, 42}, {-75, 45}, {-67, 45}, {-75, 35}, {-81, 25}, {-97, 26}, {-105, 31}, {-117, 32}, {-124, 40}}, {{-166, 68}, {-141, 69}, {-141, 60}, {-152, 59}, {-162, 55}}}},
	{aliases: []string{"mexico", "mx", "mex", "墨西哥"}, center: [2]float64{-102, 23}, rings: [][][2]float64{{{-117, 32}, {-105, 31}, {-97, 26}, {-97, 20}, {-87, 21}, {-92, 15}, {-105, 19}, {-110, 24}}}},
	{aliases: []string{"greenland", "gl", "grl", "格陵兰"}, center: [2]float64{-42, 72}, rings: [][][2]float64{{{-60, 81}, {-22, 82}, {-18, 70}, {-43, 60}, {-53, 68}}}},
	{aliases: []string{"brazil", "br", "bra", "巴西"}, center: [2]float64{-52, -10}, rings: [][][2]float64{{{-73, -7}, {-68, 2}, {-50, 1}, {-35, -6}, {-40, -18}, {-48, -28}, {-54, -33}, {-58, -22}, {-65, -12}}}},
	{aliases: []string{"argentina", "ar", "arg", "阿根廷"}, center: [2]float64{-64, -36}, rings: [][][2]float64{{{-66, -22}, {-54, -27}, {-58, -38}, {-65, -43}, {-68, -55}, {-73, -48}, {-70, -32}}}},
	{aliases: []string{"uk", "gb", "gbr", "united kingdom", "britain", "england", "英国"}, center: [2]float64{-2, 54}, rings: [][][2]float64{{{-6, 58}, {-1, 58}, {1, 52}, {-5, 50}, {-5, 54}}}},
	{aliases: []string{"france", "fr", "fra", "法国"}, center: [2]float64{2, 46}, rings: [][][2]float64{{{-4, 48}, {2, 51}, {8, 49}, {7, 44}, {3, 42}, {-2, 43}}}},
	{aliases: []string{"spain", "es", "esp", "西班牙"}, center: [2]float64{-4, 40}, rings: [][][2]float64{{{-9, 43}, {3, 42}, {0, 38}, {-6, 36}, {-9, 39}}}},
	{aliases: []string{"germany", "de", "deu", "德国"}, center: [2]float64{10, 51}, rings: [][][2]float64{{{6, 51}, {9, 55}, {14, 54}, {15, 51}, {13, 47}, {8, 47}}}},
	{aliases: []string{"italy", "it", "ita", "意大利"}, center: [2]float64{12, 42}, rings: [][][2]float64{{{7, 46}, {13, 46}, {18, 40}, {16, 38}, {12, 41}, {9, 44}}}},
	{aliases: []string{"russia", "ru", "rus", "俄罗斯"}, center: [2]float64{95, 62}, rings: [][][2]float64{{{28, 60}, {42, 68}, {72, 72}, {108, 76}, {148, 71}, {176, 66}, {162, 58}, {140, 54}, {131, 43}, {116, 50}, {88, 50}, {68, 54}, {48, 46}, {38, 45}, {32, 52}}}},
	{aliases: []string{"turkey", "tr", "tur", "土耳其"}, center: [2]float64{35, 39}, rings: [][][2]float64{{{26, 41}, {44, 41}, {44, 37}, {36, 36}, {27, 37}}}},
	{aliases: []string{"egypt", "eg", "egy", "埃及"}, center: [2]float64{30, 27}, rings: [][][2]float64{{{25, 31}, {34, 31}, {36, 22}, {25, 22}}}},
	{aliases: []string{"south africa", "za", "zaf", "南非"}, center: [2]float64{24, -29}, rings: [][][2]float64{{{17, -28}, {22, -25}, {31, -22}, {33, -27}, {28, -33}, {18, -34}}}},
	{aliases: []string{"saudi arabia", "sa", "sau", "沙特", "沙特阿拉伯"}, center: [2]float64{45, 24}, rings: [][][2]float64{{{35, 29}, {48, 29}, {55, 22}, {52, 16}, {43, 16}, {38, 22}}}},
	{aliases: []string{"kazakhstan", "kz", "kaz", "哈萨克斯坦"}, center: [2]float64{67, 48}, rings: [][][2]float64{{{48, 46}, {68, 54}, {86, 50}, {80, 42}, {62, 41}, {51, 44}}}},
	{aliases: []string{"india", "in", "ind", "印度"}, center: [2]float64{79, 22}, rings: [][][2]float64{{{68, 24}, {74, 34}, {88, 28}, {96, 28}, {88, 21}, {77, 8}, {72, 20}}}},
	{aliases: []string{"china", "cn", "chn", "prc", "中国", "中华人民共和国"}, center: [2]float64{104, 35}, rings: [][][2]float64{{{74, 39}, {87, 48}, {116, 49}, {134, 48}, {124, 40}, {122, 31}, {119, 24}, {108, 21}, {98, 24}, {88, 28}, {78, 34}}}},
	{aliases: []string{"japan", "jp", "jpn", "日本"}, center: [2]float64{138, 36}, rings: [][][2]float64{{{130, 32}, {135, 34}, {140, 36}, {142, 41}, {145, 44}, {141, 45}, {137, 37}, {131, 34}}}},
	{aliases: []string{"south korea", "korea", "kr", "kor", "韩国"}, center: [2]float64{128, 36}, rings: [][][2]float64{{{126, 38}, {129, 38}, {129, 35}, {126, 35}}}},
	{aliases: []string{"indonesia", "id", "idn", "印度尼西亚", "印尼"}, center: [2]float64{114, -2}, rings: [][][2]float64{{{96, 5}, {105, -6}, {114, -8}, {104, -2}}, {{109, 2}, {118, 4}, {117, -3}, {110, -3}}, {{132, -2}, {141, -3}, {141, -8}, {134, -5}}}},
	{aliases: []string{"australia", "au", "aus", "澳大利亚", "澳洲"}, center: [2]float64{134, -25}, rings: [][][2]float64{{{114, -22}, {130, -12}, {142, -11}, {153, -27}, {147, -38}, {136, -35}, {115, -34}}}},
	{aliases: []string{"africa", "非洲"}, center: [2]float64{20, 6}, rings: [][][2]float64{{{-17, 15}, {-6, 35}, {10, 37}, {25, 31}, {35, 22}, {51, 11}, {40, -10}, {32, -26}, {18, -34}, {12, -16}, {8, 4}, {-8, 5}}}},
	{aliases: []string{"europe", "欧洲"}, center: [2]float64{15, 50}, rings: [][][2]float64{{{-9, 43}, {-4, 48}, {6, 54}, {18, 68}, {30, 66}, {32, 52}, {28, 42}, {16, 38}, {3, 42}}}},
	{aliases: []string{"asia", "亚洲"}, center: [2]float64{92, 42}, rings: [][][2]float64{{{36, 36}, {48, 46}, {72, 70}, {135, 68}, {142, 42}, {120, 22}, {100, 12}, {77, 8}, {52, 16}}}},
	{aliases: []string{"north america", "北美", "北美洲"}, center: [2]float64{-102, 44}, rings: [][][2]float64{{{-164, 66}, {-95, 70}, {-56, 51}, {-81, 25}, {-92, 15}, {-117, 32}, {-133, 55}}}},
	{aliases: []string{"south america", "南美", "南美洲"}, center: [2]float64{-60, -18}, rings: [][][2]float64{{{-78, 9}, {-60, 8}, {-35, -6}, {-48, -28}, {-68, -55}, {-74, -40}, {-80, -4}}}},
	{aliases: []string{"oceania", "大洋洲"}, center: [2]float64{136, -24}, rings: [][][2]float64{{{114, -22}, {136, -11}, {153, -27}, {147, -38}, {115, -34}}}},
}

// cxRobinsonTable 定义Robinson伪圆柱地图投影每5度纬度的水平宽度因子(PLEN)与纵轴距离因子(PDFE)
var cxRobinsonTable = [19][2]float64{
	{1.0000, 0.0000}, {0.9986, 0.0620}, {0.9954, 0.1240}, {0.9900, 0.1860}, {0.9822, 0.2480},
	{0.9730, 0.3100}, {0.9600, 0.3720}, {0.9427, 0.4340}, {0.9216, 0.4958}, {0.8962, 0.5571},
	{0.8679, 0.6176}, {0.8350, 0.6769}, {0.7986, 0.7346}, {0.7597, 0.7903}, {0.7186, 0.8435},
	{0.6732, 0.8936}, {0.6213, 0.9394}, {0.5722, 0.9761}, {0.5322, 1.0000},
}

// chartFormulaLookup 定义图表缓存缺失时按公式引用实时拉取分类与数值的回调函数签名
type chartFormulaLookup func(ref string) (cats []string, vals []float64, ok bool)

// chartFormulaLookupVis 定义支持plotVisOnly隐藏行列过滤与隐藏状态反馈的图表公式回查回调签名
type chartFormulaLookupVis func(ref string, plotVisOnly bool) (cats []string, vals []float64, hasHidden bool, ok bool)

// chartLegendEntryCfg 表示<c:legendEntry>对单条图例项的隐藏或字体样式覆写配置
type chartLegendEntryCfg struct {
	idx     int
	deleted bool
	hasTxPr bool
	txPr    chartTextStyle
}

// chartFontTriple 保存图表文本解析后的拉丁、东亚与复杂脚本三槽字体族名
type chartFontTriple struct {
	latin string
	ea    string
	cs    string
}

// chartLabelPlacer 维护直角坐标系密集数据标签的二维包围盒集合及32pt空间网格以执行高效碰撞避让
type chartLabelPlacer struct {
	bounds gfxgo.Rect
	placed []gfxgo.Rect
	grid   map[uint64][]int
}

// chartPieOutLabel 保存饼图外部标签两列防碰撞重排所需的待绘制项信息
type chartPieOutLabel struct {
	resolved   chartResolvedDataLabel
	keyColor   gfxgo.Color
	edgePt     gfxgo.Point
	kneePt     gfxgo.Point
	anchorY    float64
	height     float64
	width      float64
	rightSide  bool
	showLeader bool
}

// chartBarGroupSlot 描述共享同一分类轴的多个柱状图之间的错位槽位分配
type chartBarGroupSlot struct {
	slotOffset int
	totalSlots int
}

// chartTextStyle 表示图表标题、图例、坐标轴或数据标签的文本样式属性
type chartTextStyle struct {
	fontFamily string
	fontEA     string
	fontCS     string
	lang       string
	fontSize   float64
	hasBold    bool
	bold       bool
	italic     bool
	hasColor   bool
	color      dmlColorSpec
	rotDeg     float64
}

// chartRichRun 表示图表标题或数据标签富文本中的单个样式文本片段
type chartRichRun struct {
	text  string
	style chartTextStyle
}

// chartPivotSource 表示透视图<c:pivotSource>关联的数据透视表源与字段按钮可见性配置
type chartPivotSource struct {
	name                string
	fmtID               int
	hasShowFieldButtons bool
	showFieldButtons    bool
}

// chartTitle 表示图表主标题或坐标轴标题配置
type chartTitle struct {
	text     string
	formula  string
	richRuns []chartRichRun
	overlay  bool
	layout   chartManualLayout
	hasSP    bool
	spPr     dmlShapeProps
	txPr     chartTextStyle
}

// chartLegend 表示图表图例位置、叠加模式、逐项覆写与样式属性
type chartLegend struct {
	pos       string
	overlay   bool
	layout    chartManualLayout
	hasSP     bool
	spPr      dmlShapeProps
	txPr      chartTextStyle
	entryCfgs map[int]*chartLegendEntryCfg
}

// chartManualLayout 表示DrawingML图表的手动归一化布局矩形
type chartManualLayout struct {
	has  bool
	hasX bool
	hasY bool
	x    float64
	y    float64
	w    float64
	h    float64
}

// chartView3D 表示三维图表的旋转视角、透视与轴正交配置
type chartView3D struct {
	hasRotX      bool
	rotX         int
	hasRotY      bool
	rotY         int
	perspective  int
	depthPercent int
	hPercent     int
	rightAngleAx bool
	hasRAngAx    bool
}

// chartDataLabelItem 表示单个数据点的数据标签覆写配置
type chartDataLabelItem struct {
	idx            int
	deleted        bool
	hasShowVal     bool
	showVal        bool
	hasShowCat     bool
	showCatName    bool
	hasShowSer     bool
	showSerName    bool
	hasShowPct     bool
	showPercent    bool
	hasShowKey     bool
	showLegendKey  bool
	hasShowBubble  bool
	showBubbleSize bool
	separator      string
	pos            string
	numFmt         string
	customText     string
	richRuns       []chartRichRun
	hasSP          bool
	spPr           dmlShapeProps
	layout         chartManualLayout
	txPr           chartTextStyle
}

// chartDataLabels 表示图表级或系列级的数据标签显示配置
type chartDataLabels struct {
	deleted         bool
	hasShowVal      bool
	showVal         bool
	hasShowCat      bool
	showCatName     bool
	hasShowSer      bool
	showSerName     bool
	hasShowPct      bool
	showPercent     bool
	hasShowKey      bool
	showLegendKey   bool
	hasShowBubble   bool
	showBubbleSize  bool
	showLeaderLines bool
	hasLeaderLines  bool
	hasLeaderLineSP bool
	leaderLineSP    dmlShapeProps
	hasSP           bool
	spPr            dmlShapeProps
	extRangeFormula string
	extRangeVals    []string
	rawExtRange     chartRawStrPts
	showCellRange   bool
	separator       string
	pos             string
	numFmt          string
	txPr            chartTextStyle
	points          map[int]*chartDataLabelItem
}

// chartMarker 表示折线图、散点图或雷达图的数据点标记符号与样式
type chartMarker struct {
	symbol string
	size   float64
	hasSP  bool
	spPr   dmlShapeProps
}

// chartDataPoint 表示单个数据点的独立配色、分离度与标记覆写
type chartDataPoint struct {
	idx              int
	hasExplosion     bool
	explosion        float64
	hasInvertIfNeg   bool
	invertIfNegative bool
	hasInvertFill    bool
	invertFill       dmlFill
	hasSP            bool
	spPr             dmlShapeProps
	marker           *chartMarker
}

// chartErrBars 表示系列的误差线方向、类型、数值与描边样式
type chartErrBars struct {
	dir          string
	barType      string
	valType      string
	val          float64
	noEndCap     bool
	plusVals     []float64
	minusVals    []float64
	rawPlus      chartRawNumPts
	rawMinus     chartRawNumPts
	plusFormula  string
	minusFormula string
	hasSP        bool
	spPr         dmlShapeProps
}

// chartSurface 表示三维图表floor、sideWall或backWall的厚度与图形样式配置
type chartSurface struct {
	thickness int
	hasSP     bool
	spPr      dmlShapeProps
}

// chartTrendlineLabel 表示趋势线公式与R²标签的位置、数字格式、填充边框与文本样式
type chartTrendlineLabel struct {
	layout chartManualLayout
	numFmt string
	hasSP  bool
	spPr   dmlShapeProps
	txPr   chartTextStyle
}

// chartTrendline 表示系列的趋势线拟合模型与显示选项
type chartTrendline struct {
	kind         string
	order        int
	period       int
	forward      float64
	backward     float64
	hasIntercept bool
	intercept    float64
	dispEq       bool
	dispRSqr     bool
	hasSP        bool
	spPr         dmlShapeProps
	label        *chartTrendlineLabel
}

// chartUpDownBars 表示折线图的涨跌柱样式与间隙宽度
type chartUpDownBars struct {
	gapWidth  float64
	hasUpSP   bool
	upSP      dmlShapeProps
	hasDownSP bool
	downSP    dmlShapeProps
}

// chartSeries 表示图表中的单个数据系列及其数据缓存、格式与分析组件
type chartSeries struct {
	idx                  int
	order                int
	hasOrder             bool
	name                 string
	nameFormula          string
	hasSP                bool
	spPr                 dmlShapeProps
	hasInvertIfNeg       bool
	invertIfNegative     bool
	hasInvertFill        bool
	invertFill           dmlFill
	hasSmooth            bool
	smooth               bool
	hasExplosion         bool
	explosion            float64
	marker               *chartMarker
	dPts                 map[int]*chartDataPoint
	dLbls                *chartDataLabels
	extLabelRangeFormula string
	extLabelRangeVals    []string
	errBars              []chartErrBars
	trendlines           []chartTrendline
	cats                 []string
	catLevels            [][]string
	catFormula           string
	catVals              []float64
	catValValid          []bool
	catNumFmt            string
	vals                 []float64
	valValid             []bool
	valFormula           string
	valNumFmt            string
	xVals                []float64
	xValid               []bool
	xFormula             string
	bubbleSizes          []float64
	bubbleFormula        string
	rawCats              chartRawStrPts
	rawCatLevels         []chartRawStrPts
	rawCatNum            chartRawNumPts
	rawVals              chartRawNumPts
	rawX                 chartRawNumPts
	rawBubble            chartRawNumPts
	rawExtLabels         chartRawStrPts
}

// chartBandFmt 表示曲面图单个高度色带的自定义图形填充与描边样式
type chartBandFmt struct {
	idx   int
	hasSP bool
	spPr  dmlShapeProps
}

// chartColorStyle 表示chartColorStyle部件(cs:colorStyle)的配色方法、基础色表与亮度变体链
type chartColorStyle struct {
	method     string
	colors     []dmlColorSpec
	variations [][]dmlColorMod
}

// chartStyleEntry 表示chartStyle部件(cs:chartStyle)中单个图表组件的默认形状与文字样式
type chartStyleEntry struct {
	hasSP       bool
	spPr        dmlShapeProps
	fontRefIdx  string
	hasFontClr  bool
	fontColor   dmlColorSpec
	defFontSize float64
	hasDefBold  bool
	defBold     bool
	defItalic   bool
	hasDefColor bool
	defColor    dmlColorSpec
}

// chartStyle 表示chartStyle部件(cs:chartStyle)的完整图表组件样式表
type chartStyle struct {
	id            int
	chartArea     *chartStyleEntry
	plotArea      *chartStyleEntry
	title         *chartStyleEntry
	axisTitle     *chartStyleEntry
	categoryAxis  *chartStyleEntry
	valueAxis     *chartStyleEntry
	seriesAxis    *chartStyleEntry
	gridlineMajor *chartStyleEntry
	gridlineMinor *chartStyleEntry
	legend        *chartStyleEntry
	dataLabel     *chartStyleEntry
	dataTable     *chartStyleEntry
	dataPointLine *chartStyleEntry
}

// chartPlot 表示plotArea内的单个图表类型定义及其绑定的系列与坐标轴ID
type chartPlot struct {
	kind           string
	barDir         string
	grouping       string
	shape3D        string
	scatterStyle   string
	radarStyle     string
	ofPieType      string
	splitType      string
	hasSplitPos    bool
	splitPos       float64
	custSplit      []int
	secondPieSize  float64
	hasSerLines    bool
	hasSerLinesSP  bool
	serLinesSP     dmlShapeProps
	hasDropLines   bool
	dropLinesSP    dmlShapeProps
	sizeRepresents string
	hasBubbleScale bool
	bubbleScale    float64
	showNegBubbles bool
	bubble3D       bool
	wireframe      bool
	bandFmts       []chartBandFmt
	varyColors     bool
	hasVaryColors  bool
	hasGapWidth    bool
	gapWidth       float64
	hasOverlap     bool
	overlap        float64
	firstSliceAng  float64
	hasHoleSize    bool
	holeSize       float64
	smooth         bool
	markerDefault  bool
	dLbls          *chartDataLabels
	hasHiLow       bool
	hiLowSP        dmlShapeProps
	upDownBars     *chartUpDownBars
	axIDs          []int64
	series         []chartSeries
}

// chartAxis 表示catAx、valAx、dateAx或serAx四类坐标轴完整配置
type chartAxis struct {
	id                 int64
	kind               string
	pos                string
	deleted            bool
	orientation        string
	logBase            float64
	hasMin             bool
	min                float64
	hasMax             bool
	max                float64
	hasMajorUnit       bool
	majorUnit          float64
	hasMinorUnit       bool
	minorUnit          float64
	baseTimeUnit       string
	majorTimeUnit      string
	minorTimeUnit      string
	crossAx            int64
	crosses            string
	crossBetween       string
	hasCrossesAt       bool
	crossesAt          float64
	numFmt             string
	dispUnit           string
	custDispUnit       float64
	hasShowDispUnitLbl bool
	showDispUnitLbl    bool
	dispUnitTitle      *chartTitle
	majorTickMark      string
	minorTickMark      string
	tickLblPos         string
	tickLblSkip        int
	tickMarkSkip       int
	hasMajorGrid       bool
	majorGridSP        dmlShapeProps
	hasMinorGrid       bool
	minorGridSP        dmlShapeProps
	hasSP              bool
	spPr               dmlShapeProps
	txPr               chartTextStyle
	title              *chartTitle
}

// chartDataTable 表示置于图表底部的数据表配置
type chartDataTable struct {
	showHorzBorder bool
	showVertBorder bool
	showOutline    bool
	showKeys       bool
	hasSP          bool
	spPr           dmlShapeProps
	txPr           chartTextStyle
}

// chartSpace 表示完整的DrawingML标准图表模型
type chartSpace struct {
	styleID          int
	date1904         bool
	roundedCorners   bool
	hasPlotVisOnly   bool
	plotVisOnly      bool
	dispBlanksAs     string
	hasSP            bool
	spPr             dmlShapeProps
	txPr             chartTextStyle
	autoTitleDeleted bool
	hasAutoTitleDel  bool
	title            *chartTitle
	view3D           *chartView3D
	floor            *chartSurface
	sideWall         *chartSurface
	backWall         *chartSurface
	legend           *chartLegend
	plotHasSP        bool
	plotSP           dmlShapeProps
	plotLayout       chartManualLayout
	charts           []chartPlot
	axes             map[int64]*chartAxis
	axisOrder        []int64
	dTable           *chartDataTable
	style            *chartStyle
	colorStyle       *chartColorStyle
	userShapesRID    string
	pivotSource      *chartPivotSource
	limits           *chartLimits
}

// chartAxisScale 保存单个坐标轴完成自动刻度求解后的数值区间与刻度序列
type chartAxisScale struct {
	min          float64
	max          float64
	minorStep    float64
	minorTicks   []float64
	logBase      float64
	reversed     bool
	ticks        []float64
	isCategory   bool
	midCat       bool
	isDate       bool
	date1904     bool
	baseTimeUnit string
	dateFmt      string
	categories   []string
	catLevels    [][]string
}

// chartLegendEntry 描述渲染到图例中的单条色块或折线图例项
type chartLegendEntry struct {
	label        string
	color        gfxgo.Color
	isLine       bool
	markerSymbol string
	hasTxPr      bool
	txPr         chartTextStyle
}

// cxDataTable 表示Office 2016+扩展图表cx:chartData中的单个数据表
type cxDataTable struct {
	id           string
	isGeo        bool
	catFormula   string
	cats         []string
	catLevels    [][]string
	valFormula   string
	vals         []float64
	valValid     []bool
	rawCatLevels []chartRawStrPts
	rawVals      chartRawNumPts
}

// cxAxis 表示Office 2016+扩展图表cx:plotArea内的坐标轴配置
type cxAxis struct {
	id           int64
	hasID        bool
	isVal        bool
	isDate       bool
	baseTimeUnit string
	hidden       bool
	title        string
	titleTxPr    chartTextStyle
	logBase      float64
	hasMin       bool
	min          float64
	hasMax       bool
	max          float64
	hasMajorUnit bool
	majorUnit    float64
	numFmt       string
	hasMajorGrid bool
	majorGridSP  dmlShapeProps
	hasMinorGrid bool
	minorGridSP  dmlShapeProps
	hasSP        bool
	spPr         dmlShapeProps
	txPr         chartTextStyle
}

// cxDataPoint 表示ChartEx系列中单个数据点的图形属性覆写
type cxDataPoint struct {
	idx   int
	hasSP bool
	spPr  dmlShapeProps
}

// cxSeries 表示Office 2016+扩展图表cx:plotAreaRegion中的单个系列定义
type cxSeries struct {
	layoutID           string
	dataID             string
	axisIDs            []int64
	name               string
	hasSP              bool
	spPr               dmlShapeProps
	dataPoints         map[int]*cxDataPoint
	subtotals          map[int]bool
	hasConnectorLines  bool
	showConnectorLines bool
	hasConnectorSP     bool
	connectorSP        dmlShapeProps
	hasDataLabels      bool
	dataLabelPos       string
	showVal            bool
	showCat            bool
	showSer            bool
	showPercent        bool
	showLeaderLines    bool
	dataLabelNumFmt    string
	dataLabelSeparator string
	hasDataLabelSP     bool
	dataLabelSP        dmlShapeProps
	dataLabelTxPr      chartTextStyle
	binCount           int
	binWidth           float64
	hasOverflowBin     bool
	overflowBin        float64
	hasUnderflowBin    bool
	underflowBin       float64
	binByCategory      bool
	quartileMethod     string
	hasShowMeanLine    bool
	showMeanLine       bool
	hasShowMeanMarker  bool
	showMeanMarker     bool
	hasShowInnerPoints bool
	showInnerPoints    bool
	hasShowOutliers    bool
	showOutliers       bool
	parentLabelLayout  string
	geoProjection      string
	geoViewedRegion    string
	geoCultureLang     string
	geoCultureRegion   string
	hasGeoCache        bool
	geoCacheRaw        string
	colorMapMode       string
	hasMinColor        bool
	minColor           dmlColorSpec
	hasMidColor        bool
	midColor           dmlColorSpec
	hasMaxColor        bool
	maxColor           dmlColorSpec
}

// cxChartSpace 表示Office 2016+扩展图表cx:chartSpace解析模型
type cxChartSpace struct {
	hasSP      bool
	spPr       dmlShapeProps
	title      *chartTitle
	legend     *chartLegend
	plotHasSP  bool
	plotSP     dmlShapeProps
	data       map[string]*cxDataTable
	dataOrder  []string
	series     []cxSeries
	axes       []*cxAxis
	catAxis    *cxAxis
	valAxis    *cxAxis
	secValAxis *cxAxis
	style      *chartStyle
	colorStyle *chartColorStyle
	limits     *chartLimits
}

// chartPoint2D 表示趋势线拟合与散点计算使用的二维数据点
type chartPoint2D struct {
	x float64
	y float64
}

// chartResolvedDataLabel 保存合并图表级、系列级与单点覆写后的完整数据标签渲染参数
type chartResolvedDataLabel struct {
	text            string
	showKey         bool
	pos             string
	tx              chartTextStyle
	hasSP           bool
	spPr            dmlShapeProps
	layout          chartManualLayout
	showLeaderLines bool
	hasLeaderLineSP bool
	leaderLineSP    dmlShapeProps
}

// chart3DProjector 保存基于view3D(rotX/rotY/perspective/rAngAx/depthPercent/hPercent)构造的三维透视投影变换器
type chart3DProjector struct {
	sinX     float64
	cosX     float64
	sinY     float64
	cosY     float64
	persp    float64
	hRatio   float64
	dRatio   float64
	fitScale float64
	origX    float64
	origY    float64
	depthVec gfxgo.Point
}

// cxTreemapNode 表示树状图递归层级节点（分支分组或叶节点）
type cxTreemapNode struct {
	label     string
	val       float64
	ptIdx     int
	branchIdx int
	children  []*cxTreemapNode
}

// cxGeoRegion 保存低多边形世界/国家级轮廓边界的别名集、经纬度多边形列表与标注中心点
type cxGeoRegion struct {
	aliases []string
	center  [2]float64
	rings   [][][2]float64
}

// chartStrPt 表示带原始索引的图表稀疏字符串数据点
type chartStrPt struct {
	idx int64
	val string
}

// chartNumPt 表示带原始索引与有效掩码的图表稀疏数值数据点
type chartNumPt struct {
	idx   int64
	val   float64
	valid bool
}

// chartRawStrPts 保存尚未展开对齐的原始索引字符串数据点集合与声明总数
type chartRawStrPts struct {
	entries []chartStrPt
	ptCount int64
	present bool
}

// chartRawNumPts 保存尚未展开对齐的原始索引数值数据点集合与声明总数
type chartRawNumPts struct {
	entries []chartNumPt
	ptCount int64
	present bool
}

// chartLimits 管理单张图表解析与渲染期间的数据点预算、点索引、分类层级与曲面格数上限及触限诊断告警
type chartLimits struct {
	budget           int
	unlimitedPoints  bool
	unlimitedSurface bool
	maxPointIndex    int64
	maxTotalPoints   int
	maxSurfaceCells  uint64
	maxCatLevels     int
	maxCatMatCells   uint64
	maxGeoUnzip      int64
	maxGeoZipEntries int
	maxGeoDepth      int
	warn             WarningFunc
	part             string
	warnedPointIdx   bool
	warnedTotalPts   bool
	warnedSurface    bool
	warnedCatLevels  bool
	warnedGeoLimit   bool
}

// chartEmitWarning 向OPC包或字体目录注册的诊断回调发射非致命图表告警
// 入参: pkg OPC文档包（可为nil）, fonts 字体目录（可为nil）, stage 阶段名, code 诊断码, part 部件路径, msg 告警详情
func chartEmitWarning(pkg *opcPackage, fonts *fontCatalog, stage, code, part, msg string) {
	if pkg != nil && pkg.warning != nil {
		pkg.warning(Diagnostic{Stage: stage, Code: code, Part: part, Message: msg})
		return
	}
	if fonts != nil && fonts.warning != nil {
		fonts.warning(Diagnostic{Stage: stage, Code: code, Part: part, Message: msg})
	}
}

// chartPreprocessMCE 结合可选OPC包深度与流式缓冲限额对图表XML字节执行ECMA-376 Part 3 MCE预处理
// 入参: data 原始XML字节, pkg 可选OPC文档包
// 返回: []byte 预处理后XML字节, error MCE校验或深度超限错误
func chartPreprocessMCE(data []byte, pkg *opcPackage) ([]byte, error) {
	if pkg == nil {
		return preprocessMCEXML(data, mceWithMaxDepth(mceDefaultMaxDepth))
	}
	var opts []mceOption
	if pkg.maxDepth != 0 {
		opts = append(opts, mceWithMaxDepth(pkg.maxDepth))
	}
	if effBufLim := resolveStreamXMLBufferLimit(pkg.rawMaxPartBytes, pkg.maxStreamBytes); effBufLim < 0 {
		opts = append(opts, mceWithMaxTokenBuf(-1))
	} else if effBufLim > 0 {
		opts = append(opts, mceWithMaxTokenBuf(effBufLim))
	}
	return preprocessMCEXML(data, opts...)
}

// resolveChartLimits 根据OPC包ContainerLimits与诊断回调构造图表限额上下文（MaxDepth<0或MaxPartBytes<0时放开节点与曲面保护）
// 入参: pkg OPC文档包（可为nil）, fonts 字体目录（可为nil）, part 图表部件路径
// 返回: *chartLimits 图表限额控制对象
func resolveChartLimits(pkg *opcPackage, fonts *fontCatalog, part string) *chartLimits {
	lim := &chartLimits{
		budget:           chartMaxTotalPoints,
		maxPointIndex:    chartMaxPointIndex,
		maxTotalPoints:   chartMaxTotalPoints,
		maxSurfaceCells:  chartMaxSurfaceCells,
		maxCatLevels:     chartMaxCategoryLevels,
		maxCatMatCells:   chartMaxCategoryMatrixCells,
		maxGeoUnzip:      16 << 20,
		maxGeoZipEntries: 64,
		maxGeoDepth:      4,
		part:             part,
	}
	if pkg != nil && pkg.warning != nil {
		lim.warn = pkg.warning
	} else if fonts != nil && fonts.warning != nil {
		lim.warn = fonts.warning
	}
	if pkg != nil {
		if pkg.rawMaxPartBytes < 0 || pkg.maxTotalBytes < 0 {
			lim.maxGeoUnzip = -1
		} else if pkg.rawMaxPartBytes > 0 {
			lim.maxGeoUnzip = pkg.rawMaxPartBytes
		}
		if pkg.rawMaxEntries < 0 {
			lim.maxGeoZipEntries = -1
		} else if pkg.rawMaxEntries > 0 {
			lim.maxGeoZipEntries = pkg.rawMaxEntries
		}
		if pkg.maxDepth < 0 {
			lim.maxGeoDepth = -1
		} else if pkg.maxDepth > 0 {
			lim.maxGeoDepth = pkg.maxDepth
		}
	}
	if pkg != nil && (pkg.rawMaxPartBytes < 0 || pkg.maxDepth < 0) {
		lim.unlimitedPoints = true
		lim.unlimitedSurface = true
		lim.budget = math.MaxInt
		lim.maxPointIndex = math.MaxInt
		lim.maxTotalPoints = math.MaxInt
		lim.maxSurfaceCells = uint64(math.MaxInt)
		lim.maxCatLevels = math.MaxInt
		lim.maxCatMatCells = uint64(math.MaxInt)
	}
	return lim
}

// chartLimitsMaxPointIndex 返回当前生效的单图最大点索引上限
// 入参: lim 图表限额控制对象（可为nil）
// 返回: int64 点索引上限
func chartLimitsMaxPointIndex(lim *chartLimits) int64 {
	if lim == nil {
		return chartMaxPointIndex
	}
	return lim.maxPointIndex
}

// chartLimitsMaxTotalPoints 返回当前生效的单图总点数上限
// 入参: lim 图表限额控制对象（可为nil）
// 返回: int 总点数上限
func chartLimitsMaxTotalPoints(lim *chartLimits) int {
	if lim == nil {
		return chartMaxTotalPoints
	}
	return lim.maxTotalPoints
}

// chartLimitsMaxSurfaceCells 返回当前生效的曲面图最大格数上限
// 入参: lim 图表限额控制对象（可为nil）
// 返回: uint64 曲面格数上限
func chartLimitsMaxSurfaceCells(lim *chartLimits) uint64 {
	if lim == nil {
		return chartMaxSurfaceCells
	}
	return lim.maxSurfaceCells
}

// chartLimitsMaxCatLevels 返回当前生效的多级分类最大层数上限
// 入参: lim 图表限额控制对象（可为nil）
// 返回: int 分类层数上限
func chartLimitsMaxCatLevels(lim *chartLimits) int {
	if lim == nil {
		return chartMaxCategoryLevels
	}
	return lim.maxCatLevels
}

// chartLimitsMaxCatMatCells 返回当前生效的多级分类矩阵最大格数上限
// 入参: lim 图表限额控制对象（可为nil）
// 返回: uint64 分类矩阵格数上限
func chartLimitsMaxCatMatCells(lim *chartLimits) uint64 {
	if lim == nil {
		return chartMaxCategoryMatrixCells
	}
	return lim.maxCatMatCells
}

// chartLimitsWarnPointIndex 在点索引触及安全上限时发出单次去重诊断告警
// 入参: lim 图表限额控制对象, val 触发上限的点索引或稠密长度
func chartLimitsWarnPointIndex(lim *chartLimits, val int64) {
	if lim == nil || lim.warn == nil || lim.warnedPointIdx {
		return
	}
	lim.warnedPointIdx = true
	lim.warn(Diagnostic{Stage: "parse", Code: "chartPointIndexLimit", Part: lim.part, Message: fmt.Sprintf("chart point index %d exceeds limit %d", val, lim.maxPointIndex)})
}

// chartLimitsWarnTotalPoints 在总点数预算耗尽时发出单次去重诊断告警
// 入参: lim 图表限额控制对象, msg 告警详情
func chartLimitsWarnTotalPoints(lim *chartLimits, msg string) {
	if lim == nil || lim.warn == nil || lim.warnedTotalPts {
		return
	}
	lim.warnedTotalPts = true
	lim.warn(Diagnostic{Stage: "parse", Code: "chartPointBudgetExceeded", Part: lim.part, Message: msg})
}

// chartLimitsWarnSurface 在曲面图网格规模触及安全上限时发出单次去重诊断告警
// 入参: lim 图表限额控制对象, nSer 系列数, nCat 分类数
func chartLimitsWarnSurface(lim *chartLimits, nSer, nCat int) {
	if lim == nil || lim.warn == nil || lim.warnedSurface {
		return
	}
	lim.warnedSurface = true
	lim.warn(Diagnostic{Stage: "render", Code: "chartSurfaceCellLimit", Part: lim.part, Message: fmt.Sprintf("surface chart grid %dx%d exceeds cell limit %d", nSer, nCat, lim.maxSurfaceCells)})
}

// chartLimitsWarnCatLevels 在多级分类层级或矩阵规模触及安全上限时发出单次去重诊断告警
// 入参: lim 图表限额控制对象, msg 告警详情
func chartLimitsWarnCatLevels(lim *chartLimits, msg string) {
	if lim == nil || lim.warn == nil || lim.warnedCatLevels {
		return
	}
	lim.warnedCatLevels = true
	lim.warn(Diagnostic{Stage: "parse", Code: "chartCategoryLimitExceeded", Part: lim.part, Message: msg})
}

// renderChartPartToSceneElementsChecked 读取OPC容器中的图表部件并渲染为场景元素序列，上报主图表与样式部件MCE/读取致命错误并隔离userShapes非致命故障
// 入参: pkg OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片, error 主图表或样式部件读取与MCE预处理错误
func renderChartPartToSceneElementsChecked(pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) ([]SceneElement, error) {
	if pkg == nil || chartPart == "" {
		return nil, nil
	}
	data, err := pkg.readXMLPartMCE(chartPart)
	if err != nil {
		chartEmitWarning(pkg, fonts, "parse", "chartMCEFailed", chartPart, err.Error())
		return nil, err
	}
	if len(data) == 0 {
		return nil, nil
	}
	return renderChartXMLToSceneElementsChecked(data, pkg, chartPart, theme, clrMap, fonts, bounds, lookup, lookupVis)
}

// renderChartPartToSceneElements 读取OPC容器中的图表部件并结合支持plotVisOnly的回查回调渲染为场景元素序列
// 入参: pkg OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartPartToSceneElements(pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) []SceneElement {
	elems, _ := renderChartPartToSceneElementsChecked(pkg, chartPart, theme, clrMap, fonts, bounds, lookup, lookupVis)
	return elems
}

// chartFindEmbeddedWorkbookPart 按图表externalData关系、图表级package/oleObject关系及包内embeddings/*.xlsx顺序定位内嵌工作簿部件路径
// 入参: pkg OPC文档包, chartPart 图表部件路径, chartXML 图表原始XML字节
// 返回: string 内嵌工作簿部件路径（未找到返回空串）
func chartFindEmbeddedWorkbookPart(pkg *opcPackage, chartPart string, chartXML []byte) string {
	if pkg == nil || chartPart == "" {
		return ""
	}
	isXLSXPath := func(p string) bool {
		low := strings.ToLower(p)
		return strings.HasSuffix(low, ".xlsx") || strings.HasSuffix(low, ".xlsm") || strings.HasSuffix(low, ".xltx") || strings.HasSuffix(low, ".xltm")
	}
	sc := newXMLScanner(chartXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("externalData") {
			if rid := strings.TrimSpace(sc.attrValue("id")); rid != "" {
				if target, ok := pkg.resolveRel(chartPart, rid); ok && target != "" && pkg.hasPart(target) {
					return target
				}
			}
		}
	}
	if rels, err := pkg.partRelsList(chartPart); err == nil {
		for _, rel := range rels {
			if strings.EqualFold(rel.TargetMode, "External") {
				continue
			}
			if matchRelType(rel.Type, chartRelTypePackage) || matchRelType(rel.Type, relTypeOLEObject) || isXLSXPath(rel.Target) {
				if target := pkg.resolveTarget(chartPart, rel.Target); target != "" && pkg.hasPart(target) {
					return target
				}
			}
		}
	}
	var candidates []string
	for _, name := range pkg.partNames() {
		low := strings.ToLower(name)
		if strings.Contains(low, "embeddings/") && isXLSXPath(low) {
			candidates = append(candidates, name)
		}
	}
	if len(candidates) == 1 {
		return candidates[0]
	}
	return ""
}

// chartParseA1CellCoord 将单格A1坐标（如$B$2）解析为零基行列索引
// 入参: ref 单格A1引用字符串
// 返回: int 零基行号, int 零基列号, bool 是否解析成功
func chartParseA1CellCoord(ref string) (int, int, bool) {
	s := strings.TrimSpace(strings.ReplaceAll(ref, "$", ""))
	if s == "" {
		return 0, 0, false
	}
	const maxInt = int(^uint(0) >> 1)
	i := 0
	col := 0
	for i < len(s) {
		ch := s[i]
		if ch >= 'a' && ch <= 'z' {
			ch -= 'a' - 'A'
		}
		if ch < 'A' || ch > 'Z' {
			break
		}
		d := int(ch - 'A' + 1)
		if col > (maxInt-d)/26 {
			return 0, 0, false
		}
		col = col*26 + d
		i++
	}
	if i == 0 || i >= len(s) {
		return 0, 0, false
	}
	row, err := strconv.Atoi(s[i:])
	if err != nil || row <= 0 {
		return 0, 0, false
	}
	return row - 1, col - 1, true
}

// chartParseFormulaCellRef 解析图表公式单元格区域引用（支持Sheet1!$A$2:$A$5、'My Sheet'!$B$1与单格引用）
// 入参: ref 图表公式引用字符串
// 返回: string 工作表名称, int 起始零基行, int 起始零基列, int 结束零基行, int 结束零基列, bool 是否解析成功
func chartParseFormulaCellRef(ref string) (sheetName string, r0, c0, r1, c1 int, ok bool) {
	s := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(ref), "="))
	if s == "" {
		return "", 0, 0, 0, 0, false
	}
	if idx := strings.LastIndexByte(s, '!'); idx >= 0 {
		rawSheet := strings.TrimSpace(s[:idx])
		if len(rawSheet) >= 2 && rawSheet[0] == '\'' && rawSheet[len(rawSheet)-1] == '\'' {
			rawSheet = strings.ReplaceAll(rawSheet[1:len(rawSheet)-1], "''", "'")
		}
		sheetName = rawSheet
		s = strings.TrimSpace(s[idx+1:])
	}
	if s == "" {
		return "", 0, 0, 0, 0, false
	}
	parts := strings.Split(s, ":")
	if len(parts) > 2 {
		return "", 0, 0, 0, 0, false
	}
	sr, sc, sok := chartParseA1CellCoord(parts[0])
	if !sok {
		return "", 0, 0, 0, 0, false
	}
	er, ec := sr, sc
	if len(parts) == 2 {
		var eok bool
		er, ec, eok = chartParseA1CellCoord(parts[1])
		if !eok {
			return "", 0, 0, 0, 0, false
		}
	}
	if sr > er {
		sr, er = er, sr
	}
	if sc > ec {
		sc, ec = ec, sc
	}
	return sheetName, sr, sc, er, ec, true
}

// buildChartEmbeddedWorkbookLookup 为缺失预缓存numCache或strCache的图表构造惰性读取内嵌.xlsx工作簿的公式回退查询回调
// 入参: pkg OPC文档包, chartPart 图表部件路径, chartXML 图表原始XML字节
// 返回: chartFormulaLookup 惰性公式回退查询回调（无内嵌工作簿时返回nil）
func buildChartEmbeddedWorkbookLookup(pkg *opcPackage, chartPart string, chartXML []byte) chartFormulaLookup {
	embPart := chartFindEmbeddedWorkbookPart(pkg, chartPart, chartXML)
	if embPart == "" {
		return nil
	}
	loaded := false
	var wb *Workbook
	ensureLoaded := func() *Workbook {
		if loaded {
			return wb
		}
		loaded = true
		raw, err := pkg.readPart(embPart)
		if err != nil || len(raw) == 0 {
			return nil
		}
		var openOpts []ReaderOption
		if pkg != nil {
			lim := ContainerLimits{
				MaxEntries:         pkg.rawMaxEntries,
				MaxPartBytes:       pkg.rawMaxPartBytes,
				MaxStreamPartBytes: pkg.maxStreamBytes,
				MaxRelsBytes:       pkg.maxRelsBytes,
				MaxDepth:           pkg.maxDepth,
			}
			if pkg.hasExplicitMaxTotal {
				lim.MaxTotalBytes = pkg.maxTotalBytes
			}
			openOpts = append(openOpts, WithContainerLimits(lim))
			if pkg.strict {
				openOpts = append(openOpts, WithStrictValidation(true))
			}
			if pkg.warning != nil {
				openOpts = append(openOpts, WithWarning(pkg.warning))
			}
		}
		rd, err := OpenBytes(raw, openOpts...)
		if err != nil {
			return nil
		}
		defer rd.Close()
		w, err := rd.Workbook()
		if err != nil {
			return nil
		}
		wb = w
		return wb
	}
	return func(ref string) ([]string, []float64, bool) {
		sheetName, r0, c0, r1, c1, ok := chartParseFormulaCellRef(ref)
		if !ok {
			return nil, nil, false
		}
		w := ensureLoaded()
		if w == nil || len(w.Sheets) == 0 {
			return nil, nil, false
		}
		var sheet *Sheet
		if sheetName != "" {
			for _, s := range w.Sheets {
				if s != nil && strings.EqualFold(s.Name, sheetName) {
					sheet = s
					break
				}
			}
			if sheet == nil {
				return nil, nil, false
			}
		} else {
			sheet = w.Sheets[0]
		}
		if sheet == nil || len(sheet.Rows) == 0 {
			return nil, nil, false
		}
		maxR, maxC := sheet.MaxRow, sheet.MaxCol
		for r, cols := range sheet.Rows {
			if r > maxR {
				maxR = r
			}
			for c := range cols {
				if c > maxC {
					maxC = c
				}
			}
		}
		if r0 > maxR || c0 > maxC {
			return nil, nil, false
		}
		if r1 > maxR {
			r1 = maxR
		}
		if c1 > maxC {
			c1 = maxC
		}
		nRows := uint64(r1-r0) + 1
		nCols := uint64(c1-c0) + 1
		hi, total64 := bits.Mul64(nRows, nCols)
		unlimited := pkg != nil && (pkg.rawMaxPartBytes < 0 || pkg.maxDepth < 0)
		if hi != 0 || total64 == 0 || total64 > uint64(math.MaxInt) {
			return nil, nil, false
		}
		if !unlimited && total64 > uint64(chartMaxTotalPoints) {
			if pkg != nil {
				pkg.warn("parse", "chartPointBudgetExceeded", chartPart, fmt.Sprintf("embedded workbook range %dx%d exceeds chart point limit %d", nRows, nCols, chartMaxTotalPoints))
			}
			return nil, nil, false
		}
		total := int(total64)
		cats := make([]string, 0, total)
		vals := make([]float64, 0, total)
		hasNum := false
		hasStr := false
		for r := r0; r <= r1; r++ {
			for c := c0; c <= c1; c++ {
				cell := sheet.Cell(r, c)
				txt := cell.Text
				if txt == "" {
					txt = cell.Raw
				}
				cats = append(cats, txt)
				if txt != "" {
					hasStr = true
				}
				numStr := strings.TrimSpace(cell.Raw)
				if numStr == "" {
					numStr = strings.TrimSpace(cell.Text)
				}
				if numStr != "" && (cell.Type == CellNumber || cell.Type == CellDate || cell.Type == CellEmpty || cell.Formula != "") {
					if v, err := strconv.ParseFloat(numStr, 64); err == nil && isFiniteFloat(v) {
						vals = append(vals, v)
						hasNum = true
						continue
					}
				}
				vals = append(vals, math.NaN())
			}
		}
		if !hasNum && !hasStr {
			return nil, nil, false
		}
		if !hasNum {
			return cats, nil, true
		}
		return cats, vals, true
	}
}

// renderChartXMLToSceneElementsChecked 从原始Chart或ChartEx XML字节渲染场景元素序列并上报主图与样式MCE错误，隔离损坏的userShapes仅发诊断告警不丢弃主图
// 入参: data 图表XML原始字节, pkg OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片, error 主图表或样式部件MCE预处理与读取致命错误
func renderChartXMLToSceneElementsChecked(data []byte, pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) ([]SceneElement, error) {
	processed, err := chartPreprocessMCE(data, pkg)
	if err != nil {
		chartEmitWarning(pkg, fonts, "parse", "chartMCEFailed", chartPart, err.Error())
		return nil, err
	}
	data = processed
	var styleXML, colorStyleXML []byte
	if pkg != nil && chartPart != "" {
		if rel, ok := pkg.firstRelByType(chartPart, chartRelTypeStyle); ok {
			if target := pkg.resolveTarget(chartPart, rel.Target); target != "" {
				var serr error
				styleXML, serr = pkg.readXMLPartMCE(target)
				if serr != nil && !errors.Is(serr, ErrPartNotFound) {
					chartEmitWarning(pkg, fonts, "parse", "chartStyleMCEFailed", target, serr.Error())
					if errors.Is(serr, ErrUnsupportedFormat) || errors.Is(serr, ErrLimitExceeded) {
						return nil, serr
					}
				}
			}
		}
		if rel, ok := pkg.firstRelByType(chartPart, chartRelTypeColorStyle); ok {
			if target := pkg.resolveTarget(chartPart, rel.Target); target != "" {
				var cerr error
				colorStyleXML, cerr = pkg.readXMLPartMCE(target)
				if cerr != nil && !errors.Is(cerr, ErrPartNotFound) {
					chartEmitWarning(pkg, fonts, "parse", "chartColorStyleMCEFailed", target, cerr.Error())
					if errors.Is(cerr, ErrUnsupportedFormat) || errors.Is(cerr, ErrLimitExceeded) {
						return nil, cerr
					}
				}
			}
		}
		if lookup == nil && lookupVis == nil {
			lookup = buildChartEmbeddedWorkbookLookup(pkg, chartPart, data)
		}
	}
	effClrMap := parseChartClrMapOvr(data, clrMap)
	elems, err := renderChartXMLWithStylesInternal(data, styleXML, colorStyleXML, pkg, chartPart, theme, effClrMap, fonts, bounds, lookup, lookupVis)
	if err != nil {
		return nil, err
	}
	if pkg != nil && chartPart != "" && len(data) > 0 {
		usPart := chartResolveUserShapesPart(pkg, chartPart, data)
		if usPart != "" {
			usElems, usErr := renderChartUserShapesChecked(pkg, chartPart, usPart, theme, effClrMap, fonts, bounds, lookup)
			if usErr != nil {
				chartEmitWarning(pkg, fonts, "render", "chartUserShapesFailed", usPart, usErr.Error())
			} else if len(usElems) > 0 {
				elems = append(elems, usElems...)
			}
		}
	}
	return elems, nil
}

// renderChartXMLToSceneElements 从原始Chart或ChartEx XML字节渲染场景元素序列，支持plotVisOnly与图表内嵌userShapes渲染
// 入参: data 图表XML原始字节, pkg OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartXMLToSceneElements(data []byte, pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) []SceneElement {
	elems, _ := renderChartXMLToSceneElementsChecked(data, pkg, chartPart, theme, clrMap, fonts, bounds, lookup, lookupVis)
	return elems
}

// chartResolveUserShapesPart 解析图表XML中<c:userShapes r:id="..."/>或其chartUserShapes关系定位内嵌绘图部件路径
// 入参: pkg OPC文档包, chartPart 图表部件路径, chartXML 图表原始XML字节
// 返回: string 内嵌绘图部件路径（不存在返回空串）
func chartResolveUserShapesPart(pkg *opcPackage, chartPart string, chartXML []byte) string {
	if pkg == nil || chartPart == "" {
		return ""
	}
	sc := newXMLScanner(chartXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("userShapes") {
			if rid := strings.TrimSpace(sc.attrValue("id")); rid != "" {
				if target, ok := pkg.resolveRel(chartPart, rid); ok && target != "" && pkg.hasPart(target) {
					return target
				}
			}
		}
	}
	if rel, ok := pkg.firstRelByType(chartPart, chartRelTypeUserShapes); ok {
		if target := pkg.resolveTarget(chartPart, rel.Target); target != "" && pkg.hasPart(target) {
			return target
		}
	}
	return ""
}

// parseChartClrMapOvr 解析图表<c:clrMapOvr>或<cx:clrMapOvr>覆写映射并与父级颜色映射表合并
// 入参: data 图表原始XML字节, base 父级颜色映射表
// 返回: map[string]string 合并后的有效颜色映射表
func parseChartClrMapOvr(data []byte, base map[string]string) map[string]string {
	if len(data) == 0 {
		return base
	}
	sc := newXMLScanner(data)
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("clrMapOvr") {
				if sc.kind != xmlStart {
					return base
				}
				ovrDepth := 1
				for ovrDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if ovrDepth == 1 {
							if sc.isLocal("overrideClrMapping") {
								out := make(map[string]string, len(pptxDefaultClrMap))
								for k, v := range pptxDefaultClrMap {
									out[k] = v
								}
								for k, v := range base {
									if v != "" {
										out[k] = v
									}
								}
								for k, v := range pptxScanClrMap(sc) {
									if v != "" {
										out[k] = v
									}
								}
								return out
							}
							if sc.isLocal("masterClrMapping") {
								return base
							}
						}
						if sc.kind == xmlStart {
							ovrDepth++
						}
					case xmlEnd:
						ovrDepth--
					}
				}
				return base
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return base
}

// chartRemapColorSpecByClrMap 按颜色映射表将DrawingML主题槽位解析为目标主题色名
// 入参: spec 原始颜色规格, clrMap 有效颜色映射表
// 返回: dmlColorSpec 重映射后的颜色规格
func chartRemapColorSpecByClrMap(spec dmlColorSpec, clrMap map[string]string) dmlColorSpec {
	if spec.Kind == dmlColorScheme && spec.Scheme != "" && spec.Scheme != "phClr" {
		if mapped := clrMap[spec.Scheme]; mapped != "" {
			spec.Scheme = mapped
		}
	}
	return spec
}

// chartRemapFillByClrMap 递归按颜色映射表重映射DrawingML填充中的全部主题色槽位
// 入参: fill 原始填充样式, clrMap 有效颜色映射表
// 返回: dmlFill 重映射后的填充样式
func chartRemapFillByClrMap(fill dmlFill, clrMap map[string]string) dmlFill {
	fill.Color = chartRemapColorSpecByClrMap(fill.Color, clrMap)
	fill.BackgroundColor = chartRemapColorSpecByClrMap(fill.BackgroundColor, clrMap)
	if len(fill.GradientStops) > 0 {
		stops := append([]dmlGradStop(nil), fill.GradientStops...)
		for i := range stops {
			stops[i].Color = chartRemapColorSpecByClrMap(stops[i].Color, clrMap)
		}
		fill.GradientStops = stops
	}
	fill.BlipEffects.Duotone[0] = chartRemapColorSpecByClrMap(fill.BlipEffects.Duotone[0], clrMap)
	fill.BlipEffects.Duotone[1] = chartRemapColorSpecByClrMap(fill.BlipEffects.Duotone[1], clrMap)
	fill.BlipEffects.ColorFrom = chartRemapColorSpecByClrMap(fill.BlipEffects.ColorFrom, clrMap)
	fill.BlipEffects.ColorTo = chartRemapColorSpecByClrMap(fill.BlipEffects.ColorTo, clrMap)
	fill.BlipEffects.ColorReplace = chartRemapColorSpecByClrMap(fill.BlipEffects.ColorReplace, clrMap)
	fill.BlipEffects.FillOverlayColor = chartRemapColorSpecByClrMap(fill.BlipEffects.FillOverlayColor, clrMap)
	return fill
}

// chartRemapDrawingObjectClrMap 递归按有效颜色映射表重映射图表内嵌userShapes绘图对象中的主题色槽位
// 入参: obj 绘图对象指针, clrMap 有效颜色映射表
func chartRemapDrawingObjectClrMap(obj *xlsxDrawingObject, clrMap map[string]string) {
	if obj == nil || len(clrMap) == 0 {
		return
	}
	obj.props.Fill = chartRemapFillByClrMap(obj.props.Fill, clrMap)
	obj.props.Stroke.Fill = chartRemapFillByClrMap(obj.props.Stroke.Fill, clrMap)
	if obj.props.Effects.OuterShadow.Has {
		obj.props.Effects.OuterShadow.Color = chartRemapColorSpecByClrMap(obj.props.Effects.OuterShadow.Color, clrMap)
	}
	if obj.props.Effects.InnerShadow.Has {
		obj.props.Effects.InnerShadow.Color = chartRemapColorSpecByClrMap(obj.props.Effects.InnerShadow.Color, clrMap)
	}
	if obj.props.Effects.Glow.Has {
		obj.props.Effects.Glow.Color = chartRemapColorSpecByClrMap(obj.props.Effects.Glow.Color, clrMap)
	}
	if obj.props.Effects.PrstShadow.Has {
		obj.props.Effects.PrstShadow.Color = chartRemapColorSpecByClrMap(obj.props.Effects.PrstShadow.Color, clrMap)
	}
	obj.styleRef.lineColor = chartRemapColorSpecByClrMap(obj.styleRef.lineColor, clrMap)
	obj.styleRef.fillColor = chartRemapColorSpecByClrMap(obj.styleRef.fillColor, clrMap)
	obj.styleRef.fontColor = chartRemapColorSpecByClrMap(obj.styleRef.fontColor, clrMap)
	if obj.txBody != nil {
		for pi := range obj.txBody.paras {
			for ri := range obj.txBody.paras[pi].runs {
				obj.txBody.paras[pi].runs[ri].color = chartRemapColorSpecByClrMap(obj.txBody.paras[pi].runs[ri].color, clrMap)
			}
		}
	}
	for i := range obj.children {
		chartRemapDrawingObjectClrMap(&obj.children[i], clrMap)
	}
}

// renderChartUserShapesChecked 复用DrawingML绘图管线渲染图表内嵌userShapes部件并向上传播MCE致命错误
// 入参: pkg OPC文档包, chartPart 当前图表部件路径, userShapesPart 内嵌绘图部件路径, theme 文档主题数据, clrMap 有效颜色映射表, fonts 字体目录, bounds 图表外框矩形, lookup 图表公式回查回调
// 返回: []SceneElement 渲染后的内嵌绘图场景元素切片, error MCE校验或超限错误
func renderChartUserShapesChecked(pkg *opcPackage, chartPart, userShapesPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup) ([]SceneElement, error) {
	if pkg == nil || userShapesPart == "" || bounds.Width() <= 2 || bounds.Height() <= 2 {
		return nil, nil
	}
	_, objs, err := xlsxParseDrawingXMLChecked(pkg, userShapesPart, theme)
	if err != nil {
		return nil, err
	}
	if len(objs) == 0 {
		return nil, nil
	}
	ts := &xlsxThemeStyle{theme: theme}
	if theme != nil {
		ts.fillStyles = theme.FmtScheme.FillStyles
		ts.lineStyles = theme.FmtScheme.LineStyles
		ts.bgFillStyles = theme.FmtScheme.BgFillStyles
	}
	var out []SceneElement
	normSelf := normalizeOPCPartName(chartPart)
	for i := range objs {
		dr := objs[i]
		if dr.kind == xlsxDrawChart && normalizeOPCPartName(dr.chartPart) == normSelf {
			continue
		}
		if len(clrMap) > 0 {
			chartRemapDrawingObjectClrMap(&dr, clrMap)
		}
		dst := bounds
		if dr.hasRelRect {
			if dr.anchorMode == 4 {
				x0 := bounds.Min.X + dr.relRect.Min.X*bounds.Width()
				y0 := bounds.Min.Y + dr.relRect.Min.Y*bounds.Height()
				dst = gfxgo.RectXYWH(x0, y0, math.Max(dr.width, 1), math.Max(dr.height, 1))
			} else {
				x0 := bounds.Min.X + dr.relRect.Min.X*bounds.Width()
				y0 := bounds.Min.Y + dr.relRect.Min.Y*bounds.Height()
				x1 := bounds.Min.X + dr.relRect.Max.X*bounds.Width()
				y1 := bounds.Min.Y + dr.relRect.Max.Y*bounds.Height()
				dst = gfxgo.Rect{Min: gfxgo.Pt(math.Min(x0, x1), math.Min(y0, y1)), Max: gfxgo.Pt(math.Max(x0, x1), math.Max(y0, y1))}
			}
		}
		if dst.Width() <= 0.2 && dst.Height() <= 0.2 {
			continue
		}
		elems := xlsxRenderDrawingObject(dr, dst, gfxgo.Identity(), pkg, ts, fonts, 1.0, lookup, nil)
		if len(elems) > 0 {
			out = append(out, elems...)
		}
	}
	return out, nil
}

// renderChartXMLWithStylesInternal 结合可选OPC包限额与诊断回调消费原始图表、样式与配色XML并向上返回MCE预处理错误
// 入参: data 图表XML原始字节, styleXML 图表样式部件XML字节, colorStyleXML 图表配色部件XML字节, pkg 可选OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片, error MCE预处理错误
func renderChartXMLWithStylesInternal(data, styleXML, colorStyleXML []byte, pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) ([]SceneElement, error) {
	if len(data) == 0 || bounds.Width() <= 4 || bounds.Height() <= 4 {
		return nil, nil
	}
	processed, err := chartPreprocessMCE(data, pkg)
	if err != nil {
		chartEmitWarning(pkg, fonts, "parse", "chartMCEFailed", chartPart, err.Error())
		return nil, err
	}
	data = processed
	if len(styleXML) > 0 {
		ps, serr := chartPreprocessMCE(styleXML, pkg)
		if serr != nil {
			chartEmitWarning(pkg, fonts, "parse", "chartStyleMCEFailed", chartPart, serr.Error())
			return nil, serr
		}
		styleXML = ps
	}
	if len(colorStyleXML) > 0 {
		pc, cerr := chartPreprocessMCE(colorStyleXML, pkg)
		if cerr != nil {
			chartEmitWarning(pkg, fonts, "parse", "chartColorStyleMCEFailed", chartPart, cerr.Error())
			return nil, cerr
		}
		colorStyleXML = pc
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	effClrMap := parseChartClrMapOvr(data, clrMap)
	st := parseChartStyleXMLPreprocessed(styleXML)
	cst := parseChartColorStyleXMLPreprocessed(colorStyleXML)
	lim := resolveChartLimits(pkg, fonts, chartPart)
	if isChartExXMLPreprocessed(data) {
		cxLookup := lookup
		if cxLookup == nil && lookupVis != nil {
			cxLookup = func(ref string) ([]string, []float64, bool) {
				cats, vals, _, ok := lookupVis(ref, true)
				return cats, vals, ok
			}
		}
		cx := parseCXChartSpacePreprocessed(data, cxLookup, lim)
		if cx == nil {
			return nil, nil
		}
		cx.style = st
		cx.colorStyle = cst
		applyChartStyleToCXSpace(cx, st)
		return renderCXChartSpace(cx, th, effClrMap, fonts, bounds), nil
	}
	cs := parseChartSpacePreprocessed(data, lookup, lookupVis, lim)
	if cs == nil {
		return nil, nil
	}
	cs.style = st
	cs.colorStyle = cst
	applyChartStyleToSpace(cs, st)
	return renderChartSpace(cs, th, effClrMap, fonts, bounds), nil
}

// renderChartXMLWithStylesToSceneElementsChecked 消费原始图表XML、样式与配色部件并向上传播MCE预处理错误
// 入参: data 图表XML原始字节, styleXML 图表样式部件XML字节, colorStyleXML 图表配色部件XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片, error MCE预处理错误
func renderChartXMLWithStylesToSceneElementsChecked(data, styleXML, colorStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) ([]SceneElement, error) {
	return renderChartXMLWithStylesInternal(data, styleXML, colorStyleXML, nil, "", theme, clrMap, fonts, bounds, lookup, lookupVis)
}

// renderChartXMLWithStylesToSceneElements 消费原始图表XML、样式与配色部件并结合支持plotVisOnly的回查回调渲染场景元素序列
// 入参: data 图表XML原始字节, styleXML 图表样式部件XML字节, colorStyleXML 图表配色部件XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartXMLWithStylesToSceneElements(data, styleXML, colorStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) []SceneElement {
	elems, _ := renderChartXMLWithStylesInternal(data, styleXML, colorStyleXML, nil, "", theme, clrMap, fonts, bounds, lookup, lookupVis)
	return elems
}

// parseChartColorStyleXML 解析Office 2013+ chartColorStyle部件(cs:colorStyle)的颜色循环表与亮度变体链
// 入参: data chartColorStyle部件XML原始字节
// 返回: *chartColorStyle 解析后的图表配色模型，空输入或无效XML返回nil
func parseChartColorStyleXML(data []byte) *chartColorStyle {
	if len(data) == 0 {
		return nil
	}
	processed, err := chartPreprocessMCE(data, nil)
	if err != nil {
		return nil
	}
	return parseChartColorStyleXMLPreprocessed(processed)
}

// parseChartColorStyleXMLPreprocessed 解析已完成MCE预处理的chartColorStyle XML字节
// 入参: data 已预处理的chartColorStyle XML字节
// 返回: *chartColorStyle 解析后的图表配色模型
func parseChartColorStyleXMLPreprocessed(data []byte) *chartColorStyle {
	if len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	var cst *chartColorStyle
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("colorStyle") {
			cst = &chartColorStyle{method: strings.TrimSpace(sc.attrValue("meth"))}
			if cst.method == "" {
				cst.method = "cycle"
			}
			if sc.kind != xmlStart {
				return cst
			}
			depth := 1
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if depth == 1 {
						if isDMLColorTag(sc.local) {
							c := scanDMLColorElement(sc)
							if c.Kind != dmlColorNone {
								cst.colors = append(cst.colors, c)
							}
							continue
						}
						if sc.isLocal("variation") {
							var mods []dmlColorMod
							if sc.kind == xmlStart {
								vDepth := 1
								for vDepth > 0 && sc.next() {
									switch sc.kind {
									case xmlStart, xmlSelfClose:
										if vDepth == 1 {
											if mod, ok := parseDMLColorMod(sc); ok {
												mods = append(mods, mod)
											}
										}
										if sc.kind == xmlStart {
											vDepth++
										}
									case xmlEnd:
										vDepth--
									}
								}
							}
							cst.variations = append(cst.variations, mods)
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
			return cst
		}
	}
	return nil
}

// chartParseFiniteFloatBytes 解析字节切片为有限浮点数并过滤NaN与正负无穷
// 入参: b 浮点数字节切片
// 返回: float64 有限浮点数值, bool 是否解析成功且有限
func chartParseFiniteFloatBytes(b []byte) (float64, bool) {
	v, ok := parseFloatBytes(b)
	if !ok || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

// parseChartStyleXML 解析Office 2013+ chartStyle部件(cs:chartStyle)中各图表组件的背景、线条、字号与文字配色默认值
// 入参: data chartStyle部件XML原始字节
// 返回: *chartStyle 解析后的图表样式表，空输入或无效XML返回nil
func parseChartStyleXML(data []byte) *chartStyle {
	if len(data) == 0 {
		return nil
	}
	processed, err := chartPreprocessMCE(data, nil)
	if err != nil {
		return nil
	}
	return parseChartStyleXMLPreprocessed(processed)
}

// parseChartStyleXMLPreprocessed 解析已完成MCE预处理的chartStyle XML字节
// 入参: data 已预处理的chartStyle XML字节
// 返回: *chartStyle 解析后的图表样式表
func parseChartStyleXMLPreprocessed(data []byte) *chartStyle {
	if len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("chartStyle") {
			cs := &chartStyle{}
			if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
				cs.id = int(id)
			}
			if sc.kind != xmlStart {
				return cs
			}
			depth := 1
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if depth == 1 {
						switch string(sc.local) {
						case "chartArea":
							cs.chartArea = scanChartStyleEntry(sc)
							continue
						case "plotArea":
							cs.plotArea = scanChartStyleEntry(sc)
							continue
						case "title":
							cs.title = scanChartStyleEntry(sc)
							continue
						case "axisTitle":
							cs.axisTitle = scanChartStyleEntry(sc)
							continue
						case "categoryAxis":
							cs.categoryAxis = scanChartStyleEntry(sc)
							continue
						case "valueAxis":
							cs.valueAxis = scanChartStyleEntry(sc)
							continue
						case "seriesAxis":
							cs.seriesAxis = scanChartStyleEntry(sc)
							continue
						case "gridlineMajor":
							cs.gridlineMajor = scanChartStyleEntry(sc)
							continue
						case "gridlineMinor":
							cs.gridlineMinor = scanChartStyleEntry(sc)
							continue
						case "legend":
							cs.legend = scanChartStyleEntry(sc)
							continue
						case "dataLabel":
							cs.dataLabel = scanChartStyleEntry(sc)
							continue
						case "dataTable":
							cs.dataTable = scanChartStyleEntry(sc)
							continue
						case "dataPointLine":
							cs.dataPointLine = scanChartStyleEntry(sc)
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
			return cs
		}
	}
	return nil
}

// scanChartStyleEntry 扫描cs:chartStyle中单个组件样式条目的引用颜色、形状属性与默认文字属性
// 入参: sc 处于组件样式起始标签的XML扫描器
// 返回: *chartStyleEntry 解析后的组件样式条目
func scanChartStyleEntry(sc *xmlScanner) *chartStyleEntry {
	ent := &chartStyleEntry{}
	if sc.kind != xmlStart {
		return ent
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "spPr":
					ent.hasSP = true
					ent.spPr = scanDMLShapeProps(sc)
					continue
				case "fontRef":
					ent.fontRefIdx = sc.attrValue("idx")
					if sc.kind == xmlStart {
						c := scanChildDMLColor(sc)
						if c.Kind != dmlColorNone {
							ent.hasFontClr = true
							ent.fontColor = c
						}
					}
					continue
				case "defRPr":
					if sz, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
						ent.defFontSize = sz / 100.0
					}
					if b, ok := sc.attrString("b"); ok {
						ent.hasDefBold = true
						ent.defBold = parseXMLBoolAttr(b)
					}
					if it, ok := sc.attrString("i"); ok {
						ent.defItalic = parseXMLBoolAttr(it)
					}
					if sc.kind == xmlStart {
						rDepth := 1
						for rDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if rDepth == 1 && sc.isLocal("solidFill") {
									fill := scanDMLFill(sc)
									if fill.Kind == dmlFillSolid && fill.Color.Kind != dmlColorNone {
										ent.hasDefColor = true
										ent.defColor = fill.Color
									}
									continue
								}
								if sc.kind == xmlStart {
									rDepth++
								}
							case xmlEnd:
								rDepth--
							}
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
	return ent
}

// chartStyleEntryTextDefaults 将单个chartStyleEntry转换为可合并的chartTextStyle默认值
// 入参: ent 组件样式条目指针
// 返回: chartTextStyle 解析得到的文本样式默认值
func chartStyleEntryTextDefaults(ent *chartStyleEntry) chartTextStyle {
	var st chartTextStyle
	if ent == nil {
		return st
	}
	switch strings.ToLower(strings.TrimSpace(ent.fontRefIdx)) {
	case "major":
		st.fontFamily = "+mj-lt"
	case "minor":
		st.fontFamily = "+mn-lt"
	}
	if ent.defFontSize > 0 {
		st.fontSize = ent.defFontSize
	}
	if ent.hasDefBold {
		st.hasBold = true
		st.bold = ent.defBold
	}
	if ent.defItalic {
		st.italic = true
	}
	if ent.hasDefColor && !(ent.defColor.Kind == dmlColorScheme && ent.defColor.Scheme == "phClr") {
		st.hasColor = true
		st.color = ent.defColor
	} else if ent.hasFontClr && !(ent.fontColor.Kind == dmlColorScheme && ent.fontColor.Scheme == "phClr") {
		st.hasColor = true
		st.color = ent.fontColor
	}
	return st
}

// chartStyleSPHasPlaceholder 判断样式形状属性的填充或描边是否引用phClr占位色
// 入参: sp 形状属性结构
// 返回: bool 是否含phClr占位色
func chartStyleSPHasPlaceholder(sp dmlShapeProps) bool {
	if sp.Fill.Kind == dmlFillSolid && sp.Fill.Color.Kind == dmlColorScheme && sp.Fill.Color.Scheme == "phClr" {
		return true
	}
	if sp.Stroke.HasLine && sp.Stroke.Fill.Kind == dmlFillSolid && sp.Stroke.Fill.Color.Kind == dmlColorScheme && sp.Stroke.Fill.Color.Scheme == "phClr" {
		return true
	}
	return false
}

// applyChartStyleToSpace 将chartStyle样式表默认值柔和合入标准chartSpace未显式指定的组件属性
// 入参: cs 标准图表空间模型指针, st 图表样式表指针
func applyChartStyleToSpace(cs *chartSpace, st *chartStyle) {
	if cs == nil || st == nil {
		return
	}
	if st.chartArea != nil {
		if !cs.hasSP && st.chartArea.hasSP && !chartStyleSPHasPlaceholder(st.chartArea.spPr) {
			cs.hasSP = true
			cs.spPr = st.chartArea.spPr
		}
		cs.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.chartArea), cs.txPr)
	}
	if st.plotArea != nil && !cs.plotHasSP && st.plotArea.hasSP && !chartStyleSPHasPlaceholder(st.plotArea.spPr) {
		cs.plotHasSP = true
		cs.plotSP = st.plotArea.spPr
	}
	if cs.title != nil && st.title != nil {
		cs.title.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.title), cs.title.txPr)
		if !cs.title.hasSP && st.title.hasSP && !chartStyleSPHasPlaceholder(st.title.spPr) {
			cs.title.hasSP = true
			cs.title.spPr = st.title.spPr
		}
	}
	if cs.legend != nil && st.legend != nil {
		cs.legend.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.legend), cs.legend.txPr)
		if !cs.legend.hasSP && st.legend.hasSP && !chartStyleSPHasPlaceholder(st.legend.spPr) {
			cs.legend.hasSP = true
			cs.legend.spPr = st.legend.spPr
		}
	}
	if cs.dTable != nil && st.dataTable != nil {
		cs.dTable.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.dataTable), cs.dTable.txPr)
		if !cs.dTable.hasSP && st.dataTable.hasSP && !chartStyleSPHasPlaceholder(st.dataTable.spPr) {
			cs.dTable.hasSP = true
			cs.dTable.spPr = st.dataTable.spPr
		}
	}
	for _, ax := range cs.axes {
		var axEnt *chartStyleEntry
		switch ax.kind {
		case "valAx":
			axEnt = st.valueAxis
		case "serAx":
			axEnt = st.seriesAxis
		default:
			axEnt = st.categoryAxis
		}
		if axEnt != nil {
			ax.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(axEnt), ax.txPr)
			if !ax.hasSP && axEnt.hasSP && !chartStyleSPHasPlaceholder(axEnt.spPr) {
				ax.hasSP = true
				ax.spPr = axEnt.spPr
			}
		}
		if ax.title != nil && st.axisTitle != nil {
			ax.title.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.axisTitle), ax.title.txPr)
		}
		if ax.hasMajorGrid && !ax.majorGridSP.Stroke.HasLine && st.gridlineMajor != nil && st.gridlineMajor.hasSP && !chartStyleSPHasPlaceholder(st.gridlineMajor.spPr) {
			ax.majorGridSP = st.gridlineMajor.spPr
		}
		if ax.hasMinorGrid && !ax.minorGridSP.Stroke.HasLine && st.gridlineMinor != nil && st.gridlineMinor.hasSP && !chartStyleSPHasPlaceholder(st.gridlineMinor.spPr) {
			ax.minorGridSP = st.gridlineMinor.spPr
		}
	}
	if st.dataLabel != nil {
		dlDef := chartStyleEntryTextDefaults(st.dataLabel)
		for pi := range cs.charts {
			if cs.charts[pi].dLbls != nil {
				cs.charts[pi].dLbls.txPr = mergeChartTextStyle(dlDef, cs.charts[pi].dLbls.txPr)
			}
			for si := range cs.charts[pi].series {
				if cs.charts[pi].series[si].dLbls != nil {
					cs.charts[pi].series[si].dLbls.txPr = mergeChartTextStyle(dlDef, cs.charts[pi].series[si].dLbls.txPr)
				}
			}
		}
	}
}

// applyChartStyleToCXSpace 将chartStyle样式表默认值合入ChartEx扩展图表模型
// 入参: cx 扩展图表空间模型指针, st 图表样式表指针
func applyChartStyleToCXSpace(cx *cxChartSpace, st *chartStyle) {
	if cx == nil || st == nil {
		return
	}
	if st.chartArea != nil && !cx.hasSP && st.chartArea.hasSP && !chartStyleSPHasPlaceholder(st.chartArea.spPr) {
		cx.hasSP = true
		cx.spPr = st.chartArea.spPr
	}
	if st.plotArea != nil && !cx.plotHasSP && st.plotArea.hasSP && !chartStyleSPHasPlaceholder(st.plotArea.spPr) {
		cx.plotHasSP = true
		cx.plotSP = st.plotArea.spPr
	}
	if cx.title != nil && st.title != nil {
		cx.title.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.title), cx.title.txPr)
	}
	if cx.legend != nil && st.legend != nil {
		cx.legend.txPr = mergeChartTextStyle(chartStyleEntryTextDefaults(st.legend), cx.legend.txPr)
	}
}

// isChartExXML 检测XML是否为Office 2016+扩展图表命名空间cx:chartSpace
// 入参: data 图表XML原始字节
// 返回: bool 是否为ChartEx扩展图表XML
func isChartExXML(data []byte) bool {
	processed, err := chartPreprocessMCE(data, nil)
	if err != nil {
		return false
	}
	return isChartExXMLPreprocessed(processed)
}

// isChartExXMLPreprocessed 检测已完成MCE预处理的XML是否为Office 2016+扩展图表命名空间cx:chartSpace
// 入参: data 已预处理的图表XML字节
// 返回: bool 是否为ChartEx扩展图表XML
func isChartExXMLPreprocessed(data []byte) bool {
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			if sc.isLocal("chartSpace") {
				ns := sc.namespaceURI()
				if strings.Contains(strings.ToLower(ns), "chartex") {
					return true
				}
				if pfx := string(sc.prefix()); pfx == "cx" {
					return true
				}
			}
			return false
		}
	}
	return false
}

// chartBoolAttr 按ECMA-376 CT_Boolean规范解析val属性（缺省val视为true）
// 入参: sc XML流式扫描器
// 返回: bool 解析后的布尔值
func chartBoolAttr(sc *xmlScanner) bool {
	v, ok := sc.attrString("val")
	if !ok {
		return true
	}
	return parseXMLBoolAttr(v)
}

// parseChartSpace 解析标准DrawingML<c:chartSpace>并按plotVisOnly策略消费支持可见性过滤的工作簿回查回调
// 入参: data 图表XML原始字节, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
// 返回: *chartSpace 解析后的图表空间模型
func parseChartSpace(data []byte, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) *chartSpace {
	processed, err := chartPreprocessMCE(data, nil)
	if err != nil {
		return nil
	}
	return parseChartSpacePreprocessed(processed, lookup, lookupVis, resolveChartLimits(nil, nil, ""))
}

// parseChartSpacePreprocessed 在给定图表限额上下文下解析已完成MCE预处理的DrawingML<c:chartSpace>
// 入参: data 已预处理的图表XML字节, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调, lim 图表限额控制对象
// 返回: *chartSpace 解析后的图表空间模型
func parseChartSpacePreprocessed(data []byte, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis, lim *chartLimits) *chartSpace {
	if lim == nil {
		lim = resolveChartLimits(nil, nil, "")
	}
	cs := &chartSpace{
		styleID: 2,
		axes:    make(map[int64]*chartAxis),
		limits:  lim,
	}
	pointBudget := lim
	hasPivotOpts := false
	pivotShowBtns := false
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "AlternateContent":
			if sc.kind == xmlStart {
				sc.scanAlternateContent(nil, func(bsc *xmlScanner) {
					bDepth := bsc.depth
					for bsc.next() {
						if bsc.kind == xmlEnd && bsc.depth == bDepth {
							return
						}
						if (bsc.kind == xmlStart || bsc.kind == xmlSelfClose) && bsc.isLocal("style") {
							if v, ok := parseIntBytes(attrOrEmpty(bsc, "val")); ok {
								cs.styleID = int(v)
							}
						}
					}
				})
			}
		case "style":
			if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
				cs.styleID = int(v)
			}
		case "date1904":
			cs.date1904 = chartBoolAttr(sc)
		case "roundedCorners":
			cs.roundedCorners = chartBoolAttr(sc)
		case "pivotSource":
			if sc.kind == xmlStart {
				cs.pivotSource = scanChartPivotSource(sc)
			}
		case "pivotOptions":
			df, hasDF := sc.attrString("dropZoneFilter")
			dc, hasDC := sc.attrString("dropZoneCategories")
			dd, hasDD := sc.attrString("dropZoneData")
			ds, hasDS := sc.attrString("dropZoneSeries")
			hasAny := hasDF || hasDC || hasDD || hasDS
			show := (hasDF && parseXMLBoolAttr(df)) || (hasDC && parseXMLBoolAttr(dc)) || (hasDD && parseXMLBoolAttr(dd)) || (hasDS && parseXMLBoolAttr(ds))
			if sc.kind == xmlStart {
				poDepth := sc.depth
				for sc.next() {
					if sc.kind == xmlEnd && sc.depth == poDepth {
						break
					}
					if sc.kind != xmlStart && sc.kind != xmlSelfClose {
						continue
					}
					switch string(sc.local) {
					case "dropZoneFilter", "dropZoneCategories", "dropZoneData", "dropZoneSeries":
						hasAny = true
						if chartBoolAttr(sc) {
							show = true
						}
					}
				}
			}
			if hasAny {
				hasPivotOpts = true
				pivotShowBtns = show
			}
		case "userShapes":
			if rid := strings.TrimSpace(sc.attrValue("id")); rid != "" {
				cs.userShapesRID = rid
			}
		case "spPr":
			if sc.depth <= 2 {
				cs.hasSP = true
				cs.spPr = scanDMLShapeProps(sc)
			}
		case "txPr":
			if sc.depth <= 2 {
				cs.txPr = scanChartTextProps(sc)
			}
		case "chart":
			if sc.kind == xmlStart {
				scanChartElement(sc, cs, pointBudget)
			}
		}
	}
	if hasPivotOpts && cs.pivotSource != nil {
		cs.pivotSource.hasShowFieldButtons = true
		cs.pivotSource.showFieldButtons = pivotShowBtns
	}
	chartMaterializeChartSpace(cs, pointBudget)
	resolveChartSpaceLookups(cs, lookup, lookupVis)
	if cs.date1904 {
		for pi := range cs.charts {
			for si := range cs.charts[pi].series {
				ser := &cs.charts[pi].series[si]
				if len(ser.catVals) > 0 && ser.catNumFmt != "" {
					for i, v := range ser.catVals {
						if i < len(ser.cats) && (i >= len(ser.catValValid) || ser.catValValid[i]) {
							ser.cats[i] = formatChartNumberWithDate1904(v, ser.catNumFmt, true)
						}
					}
				}
			}
		}
	}
	return cs
}

// scanChartElement 扫描<c:chart>内的标题、绘图区、图例及自动标题设置
// 入参: sc XML流式扫描器, cs 目标图表空间模型指针, budget 单图剩余数据点预算指针
func scanChartElement(sc *xmlScanner, cs *chartSpace, budget *chartLimits) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "title":
					cs.title = scanChartTitle(sc, budget)
					continue
				case "autoTitleDeleted":
					cs.hasAutoTitleDel = true
					cs.autoTitleDeleted = chartBoolAttr(sc)
				case "view3D":
					cs.view3D = scanChartView3D(sc)
					continue
				case "floor":
					cs.floor = scanChartSurface(sc)
					continue
				case "sideWall":
					cs.sideWall = scanChartSurface(sc)
					continue
				case "backWall":
					cs.backWall = scanChartSurface(sc)
					continue
				case "plotArea":
					if sc.kind == xmlStart {
						scanChartPlotArea(sc, cs, budget)
					}
					continue
				case "legend":
					cs.legend = scanChartLegend(sc)
					continue
				case "plotVisOnly":
					cs.hasPlotVisOnly = true
					cs.plotVisOnly = chartBoolAttr(sc)
				case "dispBlanksAs":
					if v := sc.attrValue("val"); v != "" {
						cs.dispBlanksAs = v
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
}

// scanChartView3D 扫描<c:view3D>三维旋转角、透视、纵深与正交轴配置
// 入参: sc XML流式扫描器
// 返回: *chartView3D 解析出的三维视角配置
func scanChartView3D(sc *xmlScanner) *chartView3D {
	v3 := &chartView3D{}
	if sc.kind != xmlStart {
		return v3
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "rotX":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						v3.hasRotX = true
						v3.rotX = int(v)
					}
				case "rotY":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						v3.hasRotY = true
						v3.rotY = int(v)
					}
				case "perspective":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						v3.perspective = int(v)
					}
				case "depthPercent":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						v3.depthPercent = int(v)
					}
				case "hPercent":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						v3.hPercent = int(v)
					}
				case "rAngAx":
					v3.rightAngleAx = chartBoolAttr(sc)
					v3.hasRAngAx = true
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return v3
}

// scanChartSurface 扫描<c:floor>、<c:sideWall>或<c:backWall>三维墙面厚度与图形样式配置
// 入参: sc XML流式扫描器
// 返回: *chartSurface 解析出的三维表面样式配置
func scanChartSurface(sc *xmlScanner) *chartSurface {
	sf := &chartSurface{}
	if sc.kind != xmlStart {
		return sf
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "thickness":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						sf.thickness = int(v)
					}
				case "spPr":
					sf.hasSP = true
					sf.spPr = scanDMLShapeProps(sc)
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
	return sf
}

// scanChartPivotSource 扫描<c:pivotSource>内的透视表源名称与格式编号
// 入参: sc XML流式扫描器
// 返回: *chartPivotSource 解析出的透视图数据源指针
func scanChartPivotSource(sc *xmlScanner) *chartPivotSource {
	ps := &chartPivotSource{}
	if sc.kind != xmlStart {
		return ps
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "name":
					if sc.kind == xmlStart {
						ps.name = strings.TrimSpace(sc.readElementText())
						continue
					}
				case "fmtId":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						ps.fmtID = int(v)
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
	return ps
}

// scanChartTitle 扫描<c:title>内的富文本、字符串引用、手动布局、覆盖标志及图形与文字样式
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: *chartTitle 解析出的图表标题结构
func scanChartTitle(sc *xmlScanner, budget *chartLimits) *chartTitle {
	t := &chartTitle{}
	if sc.kind != xmlStart {
		return t
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tx":
					if sc.kind == xmlStart {
						t.text, t.formula, t.txPr, t.richRuns = scanChartTxWithRuns(sc, t.txPr, budget)
					}
					continue
				case "layout":
					t.layout = scanChartManualLayout(sc)
					continue
				case "overlay":
					t.overlay = chartBoolAttr(sc)
				case "spPr":
					t.hasSP = true
					t.spPr = scanDMLShapeProps(sc)
					continue
				case "txPr":
					t.txPr = mergeChartTextStyle(t.txPr, scanChartTextProps(sc))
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
	return t
}

// scanChartTx 扫描<c:tx>内的<c:rich>富文本、<c:strRef>或<c:v>文本内容
// 入参: sc XML流式扫描器, base 基础图表文本样式, budget 单图剩余数据点预算指针
// 返回: string 提取出的文本内容, string 关联公式引用, chartTextStyle 合并后的文本样式
func scanChartTx(sc *xmlScanner, base chartTextStyle, budget *chartLimits) (string, string, chartTextStyle) {
	txt, f, st, _ := scanChartTxWithRuns(sc, base, budget)
	return txt, f, st
}

// scanChartTxWithRuns 扫描<c:tx>并返回文本内容、公式引用、合并样式及多Run富文本切片
// 入参: sc XML流式扫描器, base 基础图表文本样式, budget 单图剩余数据点预算指针
// 返回: string 提取出的文本内容, string 关联公式引用, chartTextStyle 合并后的文本样式, []chartRichRun 富文本片段切片
func scanChartTxWithRuns(sc *xmlScanner, base chartTextStyle, budget *chartLimits) (string, string, chartTextStyle, []chartRichRun) {
	var text, formula string
	var runs []chartRichRun
	st := base
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "rich":
				if sc.kind == xmlStart {
					rt, rst, rr := scanChartRichTextRuns(sc)
					if rt != "" {
						text = rt
					}
					st = mergeChartTextStyle(st, rst)
					if len(rr) > 0 {
						runs = rr
					}
					continue
				}
			case "strRef":
				if sc.kind == xmlStart {
					f, vals := scanChartStrRef(sc, budget)
					formula = f
					if len(vals) > 0 {
						text = strings.Join(vals, " ")
					}
					continue
				}
			case "v":
				if sc.kind == xmlStart {
					text = strings.TrimSpace(sc.readElementText())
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
	return text, formula, st, runs
}

// scanChartRichText 扫描<c:rich>内的段落文字以及字体、字号、粗斜体与旋转角度
// 入参: sc XML流式扫描器
// 返回: string 拼接后的多行文本, chartTextStyle 解析出的文本样式
func scanChartRichText(sc *xmlScanner) (string, chartTextStyle) {
	txt, st, _ := scanChartRichTextRuns(sc)
	return txt, st
}

// scanChartRichTextRuns 扫描<c:rich>内的多段落多Run富文本及其各自文本样式
// 入参: sc XML流式扫描器
// 返回: string 拼接后的多行文本, chartTextStyle 汇总文本样式, []chartRichRun 逐Run富文本切片
func scanChartRichTextRuns(sc *xmlScanner) (string, chartTextStyle, []chartRichRun) {
	var st chartTextStyle
	var lines []string
	var runs []chartRichRun
	var cur strings.Builder
	var curRun chartRichRun
	inPara := false
	inRun := false
	paraIdx := 0
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "bodyPr":
				if rot, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "rot")); ok {
					st.rotDeg = rot
				}
			case "p":
				if sc.kind == xmlStart {
					if paraIdx > 0 && len(runs) > 0 {
						runs = append(runs, chartRichRun{text: "\n"})
					}
					inPara = true
					cur.Reset()
				}
			case "r":
				if sc.kind == xmlStart {
					inRun = true
					curRun = chartRichRun{}
				}
			case "defRPr":
				var u, sk bool
				applySmartArtRunProps(sc, &st.fontSize, &st.fontFamily, &st.fontEA, &st.fontCS, &st.lang, &st.bold, &st.italic, &u, &sk, &st.hasColor, &st.color)
				continue
			case "rPr":
				var u, sk bool
				var rst chartTextStyle
				applySmartArtRunProps(sc, &rst.fontSize, &rst.fontFamily, &rst.fontEA, &rst.fontCS, &rst.lang, &rst.bold, &rst.italic, &u, &sk, &rst.hasColor, &rst.color)
				st = mergeChartTextStyle(st, rst)
				if inRun {
					curRun.style = mergeChartTextStyle(curRun.style, rst)
				}
				continue
			case "t":
				if sc.kind == xmlStart {
					txt := sc.readElementText()
					if inPara {
						cur.WriteString(txt)
					} else {
						lines = append(lines, txt)
					}
					if inRun {
						curRun.text += txt
					} else if txt != "" {
						runs = append(runs, chartRichRun{text: txt, style: st})
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if sc.isLocal("r") && inRun {
				if curRun.text != "" {
					runs = append(runs, curRun)
				}
				inRun = false
			}
			if sc.isLocal("p") && inPara {
				lines = append(lines, cur.String())
				inPara = false
				paraIdx++
			}
			depth--
		}
	}
	return strings.TrimSpace(strings.Join(lines, "\n")), st, runs
}

// scanChartTextProps 扫描<c:txPr>内的旋转角及默认文本格式属性
// 入参: sc XML流式扫描器
// 返回: chartTextStyle 解析出的文本样式
func scanChartTextProps(sc *xmlScanner) chartTextStyle {
	if sc.kind != xmlStart {
		return chartTextStyle{}
	}
	_, st := scanChartRichText(sc)
	return st
}

// mergeChartTextStyle 合并两个图表文本样式并由override覆盖非零字段
// 入参: base 基础文本样式, override 覆写文本样式
// 返回: chartTextStyle 合并后的文本样式
func mergeChartTextStyle(base, override chartTextStyle) chartTextStyle {
	out := base
	if override.fontFamily != "" {
		out.fontFamily = override.fontFamily
	}
	if override.fontEA != "" {
		out.fontEA = override.fontEA
	}
	if override.fontCS != "" {
		out.fontCS = override.fontCS
	}
	if override.lang != "" {
		out.lang = override.lang
	}
	if override.fontSize > 0 {
		out.fontSize = override.fontSize
	}
	if override.hasBold {
		out.hasBold = true
		out.bold = override.bold
	} else if override.bold {
		out.hasBold = true
		out.bold = true
	}
	if override.italic {
		out.italic = true
	}
	if override.hasColor {
		out.hasColor = true
		out.color = override.color
	}
	if override.rotDeg != 0 {
		out.rotDeg = override.rotDeg
	}
	return out
}

// scanChartLegend 扫描<c:legend>图例位置、手动布局、叠加模式与边框文字属性
// 入参: sc XML流式扫描器
// 返回: *chartLegend 解析出的图例结构
func scanChartLegend(sc *xmlScanner) *chartLegend {
	lg := &chartLegend{pos: "r"}
	if sc.kind != xmlStart {
		return lg
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "legendPos":
					if v := sc.attrValue("val"); v != "" {
						lg.pos = v
					}
				case "layout":
					lg.layout = scanChartManualLayout(sc)
					continue
				case "overlay":
					lg.overlay = chartBoolAttr(sc)
				case "spPr":
					lg.hasSP = true
					lg.spPr = scanDMLShapeProps(sc)
					continue
				case "txPr":
					lg.txPr = scanChartTextProps(sc)
					continue
				case "legendEntry":
					if sc.kind == xmlStart {
						ent := &chartLegendEntryCfg{idx: -1}
						eDepth := 1
						for eDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if eDepth == 1 {
									switch string(sc.local) {
									case "idx":
										if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
											ent.idx = int(v)
										}
									case "delete":
										ent.deleted = chartBoolAttr(sc)
									case "txPr":
										ent.hasTxPr = true
										ent.txPr = scanChartTextProps(sc)
										continue
									}
								}
								if sc.kind == xmlStart {
									eDepth++
								}
							case xmlEnd:
								eDepth--
							}
						}
						if ent.idx >= 0 {
							if lg.entryCfgs == nil {
								lg.entryCfgs = make(map[int]*chartLegendEntryCfg)
							}
							lg.entryCfgs[ent.idx] = ent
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
	return lg
}

// scanChartManualLayout 扫描<c:layout><c:manualLayout>中的归一化边界坐标
// 入参: sc XML流式扫描器
// 返回: chartManualLayout 解析出的手动布局结构
func scanChartManualLayout(sc *xmlScanner) chartManualLayout {
	var ly chartManualLayout
	if sc.kind != xmlStart {
		return ly
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "x":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.x = v
					ly.hasX = true
					ly.has = true
				}
			case "y":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.y = v
					ly.hasY = true
					ly.has = true
				}
			case "w":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.w = v
					ly.has = true
				}
			case "h":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.h = v
					ly.has = true
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ly
}

// scanChartPlotArea 扫描<c:plotArea>内全部子图表、四类坐标轴、数据表及区域样式
// 入参: sc XML流式扫描器, cs 目标图表空间模型指针, budget 单图剩余数据点预算指针
func scanChartPlotArea(sc *xmlScanner, cs *chartSpace, budget *chartLimits) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				loc := string(sc.local)
				switch loc {
				case "layout":
					cs.plotLayout = scanChartManualLayout(sc)
					continue
				case "spPr":
					cs.plotHasSP = true
					cs.plotSP = scanDMLShapeProps(sc)
					continue
				case "dTable":
					cs.dTable = scanChartDataTable(sc)
					continue
				case "catAx", "valAx", "dateAx", "serAx":
					ax := scanChartAxis(sc, loc, budget)
					if ax != nil {
						cs.axes[ax.id] = ax
						cs.axisOrder = append(cs.axisOrder, ax.id)
					}
					continue
				case "barChart", "bar3DChart", "lineChart", "line3DChart",
					"areaChart", "area3DChart", "pieChart", "pie3DChart",
					"doughnutChart", "ofPieChart", "scatterChart", "bubbleChart",
					"radarChart", "stockChart", "surfaceChart", "surface3DChart":
					plot := scanChartPlot(sc, loc, budget)
					cs.charts = append(cs.charts, plot)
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

// scanChartPlot 扫描单个图表类型节点内的属性、系列集合、数据标签与绑定坐标轴ID
// 入参: sc XML流式扫描器, kind 子图表XML标签名, budget 单图剩余数据点预算指针
// 返回: chartPlot 解析出的子图表结构
func scanChartPlot(sc *xmlScanner, kind string, budget *chartLimits) chartPlot {
	pl := chartPlot{
		kind:          kind,
		barDir:        "col",
		grouping:      "clustered",
		scatterStyle:  "lineMarker",
		radarStyle:    "standard",
		ofPieType:     "pie",
		splitPos:      2,
		secondPieSize: 75,
		gapWidth:      chartDefaultGapWidth,
		holeSize:      chartDefaultHoleSize,
	}
	if kind == "lineChart" || kind == "line3DChart" || kind == "areaChart" || kind == "area3DChart" {
		pl.grouping = "standard"
	}
	if kind == "pieChart" || kind == "pie3DChart" || kind == "doughnutChart" || kind == "ofPieChart" {
		pl.varyColors = true
	}
	if sc.kind != xmlStart {
		return pl
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "barDir":
					if v := sc.attrValue("val"); v != "" {
						pl.barDir = v
					}
				case "grouping":
					if v := sc.attrValue("val"); v != "" {
						pl.grouping = v
					}
				case "shape":
					if v := sc.attrValue("val"); v != "" {
						pl.shape3D = v
					}
				case "scatterStyle":
					if v := sc.attrValue("val"); v != "" {
						pl.scatterStyle = v
					}
				case "radarStyle":
					if v := sc.attrValue("val"); v != "" {
						pl.radarStyle = v
					}
				case "ofPieType":
					if v := sc.attrValue("val"); v != "" {
						pl.ofPieType = v
					}
				case "splitType":
					if v := sc.attrValue("val"); v != "" {
						pl.splitType = v
					}
				case "splitPos":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						pl.hasSplitPos = true
						pl.splitPos = v
					}
				case "custSplit":
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("secondPiePt") {
									if idx, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && idx >= 0 {
										pl.custSplit = append(pl.custSplit, int(idx))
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
					continue
				case "serLines":
					pl.hasSerLines = true
					if sc.kind == xmlStart {
						pl.hasSerLinesSP = true
						pl.serLinesSP = scanChartContainerSP(sc)
					}
					continue
				case "dropLines":
					pl.hasDropLines = true
					if sc.kind == xmlStart {
						pl.dropLinesSP = scanChartContainerSP(sc)
					}
					continue
				case "sizeRepresents":
					if v := sc.attrValue("val"); v != "" {
						pl.sizeRepresents = v
					}
				case "bubbleScale":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						pl.hasBubbleScale = true
						pl.bubbleScale = v
					}
				case "showNegBubbles":
					pl.showNegBubbles = chartBoolAttr(sc)
				case "bubble3D":
					pl.bubble3D = chartBoolAttr(sc)
				case "secondPieSize":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						pl.secondPieSize = v
					}
				case "wireframe":
					pl.wireframe = chartBoolAttr(sc)
				case "bandFmts":
					if sc.kind == xmlStart {
						pl.bandFmts = scanChartBandFmts(sc)
					}
					continue
				case "varyColors":
					pl.hasVaryColors = true
					pl.varyColors = chartBoolAttr(sc)
				case "gapWidth":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						pl.hasGapWidth = true
						pl.gapWidth = v
					}
				case "overlap":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						pl.hasOverlap = true
						pl.overlap = v
					}
				case "firstSliceAng":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						pl.firstSliceAng = v
					}
				case "holeSize":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						pl.hasHoleSize = true
						pl.holeSize = v
					}
				case "smooth":
					pl.smooth = chartBoolAttr(sc)
				case "marker":
					pl.markerDefault = chartBoolAttr(sc)
				case "dLbls":
					pl.dLbls = scanChartDataLabels(sc, budget)
					continue
				case "hiLowLines":
					pl.hasHiLow = true
					if sc.kind == xmlStart {
						pl.hiLowSP = scanChartContainerSP(sc)
					}
					continue
				case "upDownBars":
					pl.upDownBars = scanChartUpDownBars(sc)
					continue
				case "axId":
					if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						pl.axIDs = append(pl.axIDs, id)
					}
				case "ser":
					pl.series = append(pl.series, scanChartSeries(sc, budget))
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
	return pl
}

// scanChartBandFmts 扫描曲面图<c:bandFmts>内全部<c:bandFmt>自定义高度色带样式
// 入参: sc 处于bandFmts起始标签的XML扫描器
// 返回: []chartBandFmt 解析出的曲面色带格式切片
func scanChartBandFmts(sc *xmlScanner) []chartBandFmt {
	var out []chartBandFmt
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("bandFmt") {
				bf := chartBandFmt{}
				if sc.kind == xmlStart {
					bDepth := 1
					for bDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if bDepth == 1 {
								switch string(sc.local) {
								case "idx":
									if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
										bf.idx = int(v)
									}
								case "spPr":
									bf.hasSP = true
									bf.spPr = scanDMLShapeProps(sc)
									continue
								}
							}
							if sc.kind == xmlStart {
								bDepth++
							}
						case xmlEnd:
							bDepth--
						}
					}
				}
				out = append(out, bf)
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

// scanChartContainerSP 扫描容器元素内部的单个<c:spPr>图形样式
// 入参: sc XML流式扫描器
// 返回: dmlShapeProps 解析出的形状属性
func scanChartContainerSP(sc *xmlScanner) dmlShapeProps {
	var sp dmlShapeProps
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("spPr") {
				sp = scanDMLShapeProps(sc)
				continue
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

// scanChartUpDownBars 扫描<c:upDownBars>涨跌柱间隙与涨跌柱样式
// 入参: sc XML流式扫描器
// 返回: *chartUpDownBars 解析出的涨跌柱配置
func scanChartUpDownBars(sc *xmlScanner) *chartUpDownBars {
	ud := &chartUpDownBars{gapWidth: 150}
	if sc.kind != xmlStart {
		return ud
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "gapWidth":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						ud.gapWidth = v
					}
				case "upBars":
					ud.hasUpSP = true
					if sc.kind == xmlStart {
						ud.upSP = scanChartContainerSP(sc)
					}
					continue
				case "downBars":
					ud.hasDownSP = true
					if sc.kind == xmlStart {
						ud.downSP = scanChartContainerSP(sc)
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
	return ud
}

// scanChartSeries 扫描单个<c:ser>系列的名称、数据缓存、单点样式、标记、误差线与趋势线
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: chartSeries 解析出的数据系列结构
func scanChartSeries(sc *xmlScanner, budget *chartLimits) chartSeries {
	ser := chartSeries{
		dPts: make(map[int]*chartDataPoint),
	}
	if sc.kind != xmlStart {
		return ser
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "idx":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						ser.idx = int(v)
					}
				case "order":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						ser.order = int(v)
						ser.hasOrder = true
					}
				case "tx":
					if sc.kind == xmlStart {
						ser.name, ser.nameFormula, _ = scanChartTx(sc, chartTextStyle{}, budget)
					}
					continue
				case "spPr":
					ser.hasSP = true
					ser.spPr = scanDMLShapeProps(sc)
					continue
				case "invertIfNegative":
					ser.hasInvertIfNeg = true
					ser.invertIfNegative = chartBoolAttr(sc)
				case "extLst":
					if sc.kind == xmlStart {
						scanChartSeriesExtLst(sc, &ser, budget)
					}
					continue
				case "smooth":
					ser.hasSmooth = true
					ser.smooth = chartBoolAttr(sc)
				case "explosion":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						ser.hasExplosion = true
						ser.explosion = v
					}
				case "marker":
					ser.marker = scanChartMarker(sc)
					continue
				case "dPt":
					dp := scanChartDataPoint(sc)
					if dp != nil {
						ser.dPts[dp.idx] = dp
					}
					continue
				case "dLbls":
					ser.dLbls = scanChartDataLabels(sc, budget)
					continue
				case "errBars":
					ser.errBars = append(ser.errBars, scanChartErrBars(sc, budget))
					continue
				case "trendline":
					ser.trendlines = append(ser.trendlines, scanChartTrendline(sc))
					continue
				case "cat":
					if sc.kind == xmlStart {
						ser.catFormula, ser.rawCats, ser.rawCatLevels, ser.rawCatNum, ser.catNumFmt = scanChartCategoryDataRaw(sc, budget)
					}
					continue
				case "val", "yVal":
					if sc.kind == xmlStart {
						ser.valFormula, ser.rawVals, ser.valNumFmt = scanChartNumericDataRawWithFmt(sc, budget)
					}
					continue
				case "xVal":
					if sc.kind == xmlStart {
						ser.xFormula, ser.rawX = scanChartNumericDataRaw(sc, budget)
					}
					continue
				case "bubbleSize":
					if sc.kind == xmlStart {
						ser.bubbleFormula, ser.rawBubble = scanChartNumericDataRaw(sc, budget)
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
	return ser
}

// scanChartSeriesExtLst 扫描系列<c:extLst>中的c14负值反转填充与c15外部数据标签范围
// 入参: sc XML流式扫描器, ser 目标系列结构指针, budget 单图剩余数据点预算指针
func scanChartSeriesExtLst(sc *xmlScanner, ser *chartSeries, budget *chartLimits) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "invertSolidFillFmt":
				if sc.kind == xmlStart {
					sp := scanChartContainerSP(sc)
					if sp.Fill.Kind != dmlFillInherit {
						ser.hasInvertFill = true
						ser.invertFill = sp.Fill
					}
				}
				continue
			case "datalabelsRange":
				if sc.kind == xmlStart {
					f, raw := scanChartDataLabelsRangeRaw(sc, budget)
					ser.extLabelRangeFormula = f
					ser.rawExtLabels = raw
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
}

// scanChartDataLabelsRangeRaw 扫描<c15:datalabelsRange>内的单元格公式与原始索引标签缓存
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 外部标签公式, chartRawStrPts 原始索引字符串点集
func scanChartDataLabelsRangeRaw(sc *xmlScanner, budget *chartLimits) (string, chartRawStrPts) {
	var formula string
	var raw chartRawStrPts
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "f":
					if sc.kind == xmlStart {
						formula = strings.TrimSpace(sc.readElementText())
					}
					continue
				case "dlblRangeCache", "strCache":
					if sc.kind == xmlStart {
						raw = scanChartStrPtsRaw(sc, budget)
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
	return formula, raw
}

// scanChartMarker 扫描<c:marker>符号类型、尺寸与图形样式
// 入参: sc XML流式扫描器
// 返回: *chartMarker 解析出的标记样式结构
func scanChartMarker(sc *xmlScanner) *chartMarker {
	mk := &chartMarker{symbol: "auto", size: chartDefaultMarkerPt}
	if sc.kind != xmlStart {
		return mk
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "symbol":
					if v := sc.attrValue("val"); v != "" {
						mk.symbol = v
					}
				case "size":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						mk.size = v
					}
				case "spPr":
					mk.hasSP = true
					mk.spPr = scanDMLShapeProps(sc)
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
	return mk
}

// scanChartDataPoint 扫描单个<c:dPt>的数据点索引、扇区分离度、标记与图形样式
// 入参: sc XML流式扫描器
// 返回: *chartDataPoint 解析出的单点覆写结构
func scanChartDataPoint(sc *xmlScanner) *chartDataPoint {
	dp := &chartDataPoint{}
	if sc.kind != xmlStart {
		return dp
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "idx":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						dp.idx = int(v)
					}
				case "explosion":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						dp.hasExplosion = true
						dp.explosion = v
					}
				case "invertIfNegative":
					dp.hasInvertIfNeg = true
					dp.invertIfNegative = chartBoolAttr(sc)
				case "spPr":
					dp.hasSP = true
					dp.spPr = scanDMLShapeProps(sc)
					continue
				case "marker":
					dp.marker = scanChartMarker(sc)
					continue
				case "extLst":
					if sc.kind == xmlStart {
						eDepth := 1
						for eDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("invertSolidFillFmt") && sc.kind == xmlStart {
									sp := scanChartContainerSP(sc)
									if sp.Fill.Kind != dmlFillInherit {
										dp.hasInvertFill = true
										dp.invertFill = sp.Fill
									}
									continue
								}
								if sc.kind == xmlStart {
									eDepth++
								}
							case xmlEnd:
								eDepth--
							}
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
	return dp
}

// scanChartDataLabels 扫描<c:dLbls>数据标签开关、分隔符、定位与单点<c:dLbl>覆写
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: *chartDataLabels 解析出的数据标签配置
func scanChartDataLabels(sc *xmlScanner, budget *chartLimits) *chartDataLabels {
	dl := &chartDataLabels{
		points: make(map[int]*chartDataLabelItem),
	}
	if sc.kind != xmlStart {
		return dl
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "delete":
					dl.deleted = chartBoolAttr(sc)
				case "showVal":
					dl.hasShowVal = true
					dl.showVal = chartBoolAttr(sc)
				case "showCatName":
					dl.hasShowCat = true
					dl.showCatName = chartBoolAttr(sc)
				case "showSerName":
					dl.hasShowSer = true
					dl.showSerName = chartBoolAttr(sc)
				case "showPercent":
					dl.hasShowPct = true
					dl.showPercent = chartBoolAttr(sc)
				case "showLegendKey":
					dl.hasShowKey = true
					dl.showLegendKey = chartBoolAttr(sc)
				case "showBubbleSize":
					dl.hasShowBubble = true
					dl.showBubbleSize = chartBoolAttr(sc)
				case "showLeaderLines":
					dl.hasLeaderLines = true
					dl.showLeaderLines = chartBoolAttr(sc)
				case "leaderLines":
					if sc.kind == xmlStart {
						dl.hasLeaderLineSP = true
						dl.leaderLineSP = scanChartContainerSP(sc)
					}
					continue
				case "spPr":
					dl.hasSP = true
					dl.spPr = scanDMLShapeProps(sc)
					continue
				case "dLblPos":
					dl.pos = sc.attrValue("val")
				case "numFmt":
					dl.numFmt = sc.attrValue("formatCode")
				case "separator":
					if sc.kind == xmlStart {
						dl.separator = sc.readElementText()
						continue
					}
				case "txPr":
					dl.txPr = scanChartTextProps(sc)
					continue
				case "dLbl":
					item := scanChartDataLabelItem(sc, budget)
					if item != nil {
						dl.points[item.idx] = item
					}
					continue
				case "extLst":
					if sc.kind == xmlStart {
						eDepth := 1
						for eDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "showDataLabelsRange":
									dl.showCellRange = chartBoolAttr(sc)
								case "datalabelsRange":
									if sc.kind == xmlStart {
										dl.extRangeFormula, dl.rawExtRange = scanChartDataLabelsRangeRaw(sc, budget)
										continue
									}
								case "leaderLines":
									if sc.kind == xmlStart {
										dl.hasLeaderLineSP = true
										dl.leaderLineSP = scanChartContainerSP(sc)
										continue
									}
								case "spPr":
									if !dl.hasSP {
										dl.hasSP = true
										dl.spPr = scanDMLShapeProps(sc)
										continue
									}
								}
								if sc.kind == xmlStart {
									eDepth++
								}
							case xmlEnd:
								eDepth--
							}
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
	return dl
}

// scanChartDataLabelItem 扫描单个<c:dLbl>单点数据标签覆写定义
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: *chartDataLabelItem 解析出的单点标签覆写结构
func scanChartDataLabelItem(sc *xmlScanner, budget *chartLimits) *chartDataLabelItem {
	it := &chartDataLabelItem{}
	if sc.kind != xmlStart {
		return it
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "idx":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						it.idx = int(v)
					}
				case "delete":
					it.deleted = chartBoolAttr(sc)
				case "showVal":
					it.hasShowVal = true
					it.showVal = chartBoolAttr(sc)
				case "showCatName":
					it.hasShowCat = true
					it.showCatName = chartBoolAttr(sc)
				case "showSerName":
					it.hasShowSer = true
					it.showSerName = chartBoolAttr(sc)
				case "showPercent":
					it.hasShowPct = true
					it.showPercent = chartBoolAttr(sc)
				case "showLegendKey":
					it.hasShowKey = true
					it.showLegendKey = chartBoolAttr(sc)
				case "showBubbleSize":
					it.hasShowBubble = true
					it.showBubbleSize = chartBoolAttr(sc)
				case "layout":
					it.layout = scanChartManualLayout(sc)
					continue
				case "spPr":
					it.hasSP = true
					it.spPr = scanDMLShapeProps(sc)
					continue
				case "dLblPos":
					it.pos = sc.attrValue("val")
				case "numFmt":
					it.numFmt = sc.attrValue("formatCode")
				case "separator":
					if sc.kind == xmlStart {
						it.separator = sc.readElementText()
						continue
					}
				case "tx":
					if sc.kind == xmlStart {
						txt, _, st, rr := scanChartTxWithRuns(sc, it.txPr, budget)
						it.customText = txt
						it.txPr = st
						it.richRuns = rr
					}
					continue
				case "txPr":
					it.txPr = mergeChartTextStyle(it.txPr, scanChartTextProps(sc))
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
	return it
}

// scanChartErrBars 扫描<c:errBars>误差线方向、计算方式、自定义数组与样式
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: chartErrBars 解析出的误差线配置
func scanChartErrBars(sc *xmlScanner, budget *chartLimits) chartErrBars {
	eb := chartErrBars{dir: "y", barType: "both", valType: "fixedVal"}
	if sc.kind != xmlStart {
		return eb
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "errDir":
					if v := sc.attrValue("val"); v != "" {
						eb.dir = v
					}
				case "errBarType":
					if v := sc.attrValue("val"); v != "" {
						eb.barType = v
					}
				case "errValType":
					if v := sc.attrValue("val"); v != "" {
						eb.valType = v
					}
				case "noEndCap":
					eb.noEndCap = chartBoolAttr(sc)
				case "val":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						eb.val = v
					}
				case "plus":
					if sc.kind == xmlStart {
						eb.plusFormula, eb.rawPlus = scanChartNumericDataRaw(sc, budget)
					}
					continue
				case "minus":
					if sc.kind == xmlStart {
						eb.minusFormula, eb.rawMinus = scanChartNumericDataRaw(sc, budget)
					}
					continue
				case "spPr":
					eb.hasSP = true
					eb.spPr = scanDMLShapeProps(sc)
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
	return eb
}

// scanChartTrendline 扫描<c:trendline>趋势线拟合模型、阶数、周期与样式
// 入参: sc XML流式扫描器
// 返回: chartTrendline 解析出的趋势线配置
func scanChartTrendline(sc *xmlScanner) chartTrendline {
	tr := chartTrendline{kind: "linear", order: 2, period: 2}
	if sc.kind != xmlStart {
		return tr
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "trendlineType":
					if v := sc.attrValue("val"); v != "" {
						tr.kind = v
					}
				case "order":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 2 {
						tr.order = int(v)
					}
				case "period":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 2 {
						tr.period = int(v)
					}
				case "forward":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						tr.forward = v
					}
				case "backward":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						tr.backward = v
					}
				case "intercept":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						tr.hasIntercept = true
						tr.intercept = v
					}
				case "dispEq":
					tr.dispEq = chartBoolAttr(sc)
				case "dispRSqr":
					tr.dispRSqr = chartBoolAttr(sc)
				case "spPr":
					tr.hasSP = true
					tr.spPr = scanDMLShapeProps(sc)
					continue
				case "trendlineLbl":
					tr.label = scanChartTrendlineLabel(sc)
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
	return tr
}

// scanChartTrendlineLabel 扫描<c:trendlineLbl>趋势线公式标签布局、数字格式、框体与文字样式
// 入参: sc XML流式扫描器
// 返回: *chartTrendlineLabel 解析出的趋势线标签配置
func scanChartTrendlineLabel(sc *xmlScanner) *chartTrendlineLabel {
	lbl := &chartTrendlineLabel{}
	if sc.kind != xmlStart {
		return lbl
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "layout":
					lbl.layout = scanChartManualLayout(sc)
					continue
				case "numFmt":
					if fc := sc.attrValue("formatCode"); fc != "" {
						lbl.numFmt = fc
					}
				case "spPr":
					lbl.hasSP = true
					lbl.spPr = scanDMLShapeProps(sc)
					continue
				case "txPr":
					lbl.txPr = scanChartTextProps(sc)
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
	return lbl
}

// scanChartCategoryDataRaw 扫描<c:cat>中的原始索引分类点集并延后与系列数值统一对齐展开
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 分类单元格公式, chartRawStrPts 单级分类原始点集, []chartRawStrPts 多级分类原始点集切片, chartRawNumPts 数值型分类原始点集, string 数字格式代码
func scanChartCategoryDataRaw(sc *xmlScanner, budget *chartLimits) (string, chartRawStrPts, []chartRawStrPts, chartRawNumPts, string) {
	var formula string
	var rawCats chartRawStrPts
	var rawLevels []chartRawStrPts
	var rawNum chartRawNumPts
	var numFmt string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "strRef":
					if sc.kind == xmlStart {
						formula, rawCats = scanChartStrRefRaw(sc, budget)
					}
					continue
				case "multiLvlStrRef":
					if sc.kind == xmlStart {
						formula, rawLevels = scanChartMultiLvlStrRefRaw(sc, budget)
					}
					continue
				case "numRef":
					if sc.kind == xmlStart {
						formula, rawNum, numFmt = scanChartNumRefRawWithFmt(sc, budget)
					}
					continue
				case "strLit":
					if sc.kind == xmlStart {
						rawCats = scanChartStrPtsRaw(sc, budget)
					}
					continue
				case "numLit":
					if sc.kind == xmlStart {
						rawNum, numFmt = scanChartNumPtsRawWithFmt(sc, budget)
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
	return formula, rawCats, rawLevels, rawNum, numFmt
}

// scanChartNumericDataRaw 扫描<c:val>/<c:xVal>/<c:yVal>/<c:bubbleSize>中的原始索引数值点集
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 数值单元格公式, chartRawNumPts 原始索引数值点集
func scanChartNumericDataRaw(sc *xmlScanner, budget *chartLimits) (string, chartRawNumPts) {
	f, raw, _ := scanChartNumericDataRawWithFmt(sc, budget)
	return f, raw
}

// chartRawStrToNum 将原始索引字符串点集按原索引无损转换为数值点集
// 入参: raw 原始索引字符串点集
// 返回: chartRawNumPts 保留原索引的数值点集
func chartRawStrToNum(raw chartRawStrPts) chartRawNumPts {
	out := chartRawNumPts{ptCount: raw.ptCount, present: raw.present}
	if len(raw.entries) == 0 {
		return out
	}
	out.entries = make([]chartNumPt, len(raw.entries))
	for i, e := range raw.entries {
		fv, err := strconv.ParseFloat(strings.TrimSpace(e.val), 64)
		isOK := err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0)
		if !isOK {
			fv = 0
		}
		out.entries[i] = chartNumPt{idx: e.idx, val: fv, valid: isOK}
	}
	return out
}

// scanChartNumericDataRawWithFmt 扫描数值引用或字面量的原始索引数值点集与formatCode格式串
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 数值单元格公式, chartRawNumPts 原始索引数值点集, string 数字格式代码
func scanChartNumericDataRawWithFmt(sc *xmlScanner, budget *chartLimits) (string, chartRawNumPts, string) {
	var formula string
	var raw chartRawNumPts
	var numFmt string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "numRef":
					if sc.kind == xmlStart {
						formula, raw, numFmt = scanChartNumRefRawWithFmt(sc, budget)
					}
					continue
				case "numLit":
					if sc.kind == xmlStart {
						raw, numFmt = scanChartNumPtsRawWithFmt(sc, budget)
					}
					continue
				case "strRef":
					if sc.kind == xmlStart {
						f, rawStr := scanChartStrRefRaw(sc, budget)
						formula = f
						raw = chartRawStrToNum(rawStr)
					}
					continue
				case "strLit":
					if sc.kind == xmlStart {
						raw = chartRawStrToNum(scanChartStrPtsRaw(sc, budget))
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
	return formula, raw, numFmt
}

// scanChartStrRefRaw 扫描<c:strRef>内的公式<c:f>与<c:strCache>原始索引字符串点集
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 单元格公式, chartRawStrPts 原始索引字符串点集
func scanChartStrRefRaw(sc *xmlScanner, budget *chartLimits) (string, chartRawStrPts) {
	var formula string
	var raw chartRawStrPts
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "f":
					if sc.kind == xmlStart {
						formula = strings.TrimSpace(sc.readElementText())
					}
					continue
				case "strCache":
					if sc.kind == xmlStart {
						raw = scanChartStrPtsRaw(sc, budget)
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
	return formula, raw
}

// scanChartMultiLvlStrRefRaw 扫描<c:multiLvlStrRef>内的公式与各层级原始索引字符串点集
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 单元格公式, []chartRawStrPts 各层级原始索引字符串点集切片
func scanChartMultiLvlStrRefRaw(sc *xmlScanner, budget *chartLimits) (string, []chartRawStrPts) {
	var formula string
	var levels []chartRawStrPts
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "f":
				if depth == 1 && sc.kind == xmlStart {
					formula = strings.TrimSpace(sc.readElementText())
					continue
				}
			case "lvl":
				if sc.kind == xmlStart {
					levels = append(levels, scanChartStrPtsRaw(sc, budget))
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
	return formula, levels
}

// scanChartNumRefRawWithFmt 扫描<c:numRef>内的公式、原始索引数值缓存及formatCode格式串
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 单元格公式, chartRawNumPts 原始索引数值点集, string 数字格式代码
func scanChartNumRefRawWithFmt(sc *xmlScanner, budget *chartLimits) (string, chartRawNumPts, string) {
	var formula string
	var raw chartRawNumPts
	var numFmt string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "f":
					if sc.kind == xmlStart {
						formula = strings.TrimSpace(sc.readElementText())
					}
					continue
				case "numCache":
					if sc.kind == xmlStart {
						raw, numFmt = scanChartNumPtsRawWithFmt(sc, budget)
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
	return formula, raw, numFmt
}

// scanChartStrRef 扫描<c:strRef>内的公式<c:f>与<c:strCache>字符串缓存
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 单元格公式, []string 字符串缓存切片
func scanChartStrRef(sc *xmlScanner, budget *chartLimits) (string, []string) {
	var formula string
	var out []string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "f":
					if sc.kind == xmlStart {
						formula = strings.TrimSpace(sc.readElementText())
					}
					continue
				case "strCache":
					if sc.kind == xmlStart {
						out = scanChartStrPoints(sc, budget)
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
	return formula, out
}

// chartReservePointBudget 校验并扣减单图累计数据点预算，触限时发出诊断告警并在不限模式下放开
// 入参: budget 图表限额与预算控制指针, add 本次待增数据点槽位数
// 返回: bool 是否在预算允许范围内
func chartReservePointBudget(budget *chartLimits, add int) bool {
	if add <= 0 || budget == nil || budget.unlimitedPoints {
		return true
	}
	if add > budget.budget {
		chartLimitsWarnTotalPoints(budget, fmt.Sprintf("chart total point budget exceeded (limit %d)", budget.maxTotalPoints))
		return false
	}
	budget.budget -= add
	return true
}

// chartCalcDenseLen 计算稠密展开模式下单个点集应分配的目标槽位长度
// 入参: maxIdx 点集最大原始索引, ptCount 声明的点总数提示, maxPointIdx 当前生效点索引上限
// 返回: int64 稠密展开长度
func chartCalcDenseLen(maxIdx, ptCount, maxPointIdx int64) int64 {
	denseLen := maxIdx + 1
	if ptCount > denseLen && ptCount <= maxPointIdx && (ptCount <= chartDenseSparseThreshold || ptCount <= denseLen*2) {
		denseLen = ptCount
	}
	return denseLen
}

// chartBuildAlignPlan 为共享同一索引空间的整组字符串与数值点集统一决定稠密或按原idx并集紧凑对齐策略
// 入参: strSets 原始字符串点集列表, numSets 原始数值点集列表, budget 图表限额与预算控制指针
// 返回: bool true表示全组统一按原idx稠密展开，false表示全组按unionIdxs统一紧凑对齐, map[int64]int 紧凑模式下原idx到目标下标映射, int 紧凑模式统一槽位数
func chartBuildAlignPlan(strSets []chartRawStrPts, numSets []chartRawNumPts, budget *chartLimits) (bool, map[int64]int, int) {
	var maxIdx int64
	hasAny := false
	idxSet := make(map[int64]struct{})
	for _, s := range strSets {
		for _, e := range s.entries {
			if !hasAny || e.idx > maxIdx {
				maxIdx = e.idx
				hasAny = true
			}
			idxSet[e.idx] = struct{}{}
		}
	}
	for _, ns := range numSets {
		for _, e := range ns.entries {
			if !hasAny || e.idx > maxIdx {
				maxIdx = e.idx
				hasAny = true
			}
			idxSet[e.idx] = struct{}{}
		}
	}
	if !hasAny {
		return true, nil, 0
	}
	maxPointIdx := chartLimitsMaxPointIndex(budget)
	if maxIdx >= maxPointIdx {
		chartLimitsWarnPointIndex(budget, maxIdx)
	}
	canDense := maxIdx < maxPointIdx && (maxIdx+1 <= chartDenseSparseThreshold || maxIdx+1 <= int64(len(idxSet))*4)
	if canDense {
		var totalExtra int64
		for _, s := range strSets {
			if len(s.entries) == 0 {
				if s.present && s.ptCount > 0 && s.ptCount <= chartDenseSparseThreshold {
					totalExtra += s.ptCount
				}
				continue
			}
			sMax := s.entries[0].idx
			for i := 1; i < len(s.entries); i++ {
				if s.entries[i].idx > sMax {
					sMax = s.entries[i].idx
				}
			}
			dLen := chartCalcDenseLen(sMax, s.ptCount, maxPointIdx)
			if dLen > maxPointIdx {
				chartLimitsWarnPointIndex(budget, dLen)
				canDense = false
				break
			}
			if extra := dLen - int64(len(s.entries)); extra > 0 {
				totalExtra += extra
			}
		}
		if canDense {
			for _, ns := range numSets {
				if len(ns.entries) == 0 {
					if ns.present && ns.ptCount > 0 && ns.ptCount <= chartDenseSparseThreshold {
						totalExtra += ns.ptCount
					}
					continue
				}
				nMax := ns.entries[0].idx
				for i := 1; i < len(ns.entries); i++ {
					if ns.entries[i].idx > nMax {
						nMax = ns.entries[i].idx
					}
				}
				dLen := chartCalcDenseLen(nMax, ns.ptCount, maxPointIdx)
				if dLen > maxPointIdx {
					chartLimitsWarnPointIndex(budget, dLen)
					canDense = false
					break
				}
				if extra := dLen - int64(len(ns.entries)); extra > 0 {
					totalExtra += extra
				}
			}
		}
		if canDense && (totalExtra <= 0 || (totalExtra <= int64(math.MaxInt) && chartReservePointBudget(budget, int(totalExtra)))) {
			return true, nil, 0
		}
	}
	unionIdxs := make([]int64, 0, len(idxSet))
	for idx := range idxSet {
		unionIdxs = append(unionIdxs, idx)
	}
	sort.Slice(unionIdxs, func(i, j int) bool { return unionIdxs[i] < unionIdxs[j] })
	idxToPos := make(map[int64]int, len(unionIdxs))
	for pos, idx := range unionIdxs {
		idxToPos[idx] = pos
	}
	return false, idxToPos, len(unionIdxs)
}

// chartApplyStrPlan 按统一对齐计划将单个原始索引字符串点集展开为对齐切片
// 入参: raw 原始索引字符串点集, dense 是否采用稠密模式, idxToPos 紧凑模式索引映射, compactLen 紧凑模式总长度, budget 图表限额与预算控制指针
// 返回: []string 展开后的字符串切片
func chartApplyStrPlan(raw chartRawStrPts, dense bool, idxToPos map[int64]int, compactLen int, budget *chartLimits) []string {
	if !raw.present {
		return nil
	}
	n := len(raw.entries)
	if n == 0 {
		if dense && raw.ptCount > 0 && raw.ptCount <= chartDenseSparseThreshold {
			return make([]string, int(raw.ptCount))
		}
		return nil
	}
	if dense {
		maxIdx := raw.entries[0].idx
		for i := 1; i < n; i++ {
			if raw.entries[i].idx > maxIdx {
				maxIdx = raw.entries[i].idx
			}
		}
		denseLen := chartCalcDenseLen(maxIdx, raw.ptCount, chartLimitsMaxPointIndex(budget))
		out := make([]string, int(denseLen))
		for _, e := range raw.entries {
			out[int(e.idx)] = e.val
		}
		return out
	}
	maxPos := 0
	for _, e := range raw.entries {
		if pos, ok := idxToPos[e.idx]; ok && pos > maxPos {
			maxPos = pos
		}
	}
	outLen := compactLen
	if extra := outLen - n; extra > 0 && !chartReservePointBudget(budget, extra) {
		outLen = maxPos + 1
		if extra2 := outLen - n; extra2 > 0 && !chartReservePointBudget(budget, extra2) {
			if budget != nil && !budget.unlimitedPoints && budget.budget > 0 {
				outLen = n + budget.budget
				budget.budget = 0
			} else {
				outLen = n
			}
		}
	}
	out := make([]string, outLen)
	for _, e := range raw.entries {
		if pos, ok := idxToPos[e.idx]; ok && pos < outLen {
			out[pos] = e.val
		}
	}
	return out
}

// chartApplyNumPlan 按统一对齐计划将单个原始索引数值点集展开为对齐浮点与有效掩码切片
// 入参: raw 原始索引数值点集, dense 是否采用稠密模式, idxToPos 紧凑模式索引映射, compactLen 紧凑模式总长度, budget 图表限额与预算控制指针
// 返回: []float64 展开后的数值切片, []bool 展开后的有效掩码切片
func chartApplyNumPlan(raw chartRawNumPts, dense bool, idxToPos map[int64]int, compactLen int, budget *chartLimits) ([]float64, []bool) {
	if !raw.present {
		return nil, nil
	}
	n := len(raw.entries)
	if n == 0 {
		if dense && raw.ptCount > 0 && raw.ptCount <= chartDenseSparseThreshold {
			return make([]float64, int(raw.ptCount)), make([]bool, int(raw.ptCount))
		}
		return nil, nil
	}
	if dense {
		maxIdx := raw.entries[0].idx
		for i := 1; i < n; i++ {
			if raw.entries[i].idx > maxIdx {
				maxIdx = raw.entries[i].idx
			}
		}
		denseLen := chartCalcDenseLen(maxIdx, raw.ptCount, chartLimitsMaxPointIndex(budget))
		vals := make([]float64, int(denseLen))
		valid := make([]bool, int(denseLen))
		for _, e := range raw.entries {
			vals[int(e.idx)] = e.val
			valid[int(e.idx)] = e.valid
		}
		return vals, valid
	}
	maxPos := 0
	for _, e := range raw.entries {
		if pos, ok := idxToPos[e.idx]; ok && pos > maxPos {
			maxPos = pos
		}
	}
	outLen := compactLen
	if extra := outLen - n; extra > 0 && !chartReservePointBudget(budget, extra) {
		outLen = maxPos + 1
		if extra2 := outLen - n; extra2 > 0 && !chartReservePointBudget(budget, extra2) {
			if budget != nil && !budget.unlimitedPoints && budget.budget > 0 {
				outLen = n + budget.budget
				budget.budget = 0
			} else {
				outLen = n
			}
		}
	}
	vals := make([]float64, outLen)
	valid := make([]bool, outLen)
	for _, e := range raw.entries {
		if pos, ok := idxToPos[e.idx]; ok && pos < outLen {
			vals[pos] = e.val
			valid[pos] = e.valid
		}
	}
	return vals, valid
}

// chartBuildMultiLvlCategories 将已按同一索引空间对齐展开的多级分类切片规整为等长层级与展平展示标签
// 入参: levels 各层级已对齐展开的字符串切片, budget 单图剩余数据点预算指针
// 返回: []string 展平拼接后的单级分类切片, [][]string 归一化后的多级分类切片
func chartBuildMultiLvlCategories(levels [][]string, budget *chartLimits) ([]string, [][]string) {
	maxLen := 0
	for _, lv := range levels {
		if len(lv) > maxLen {
			maxLen = len(lv)
		}
	}
	if maxLen == 0 {
		return nil, nil
	}
	extra := 0
	for _, lv := range levels {
		if maxLen > len(lv) {
			extra += maxLen - len(lv)
		}
	}
	if !chartReservePointBudget(budget, extra) {
		return nil, nil
	}
	normLevels := make([][]string, len(levels))
	for l, lv := range levels {
		row := make([]string, maxLen)
		copy(row, lv)
		normLevels[l] = row
	}
	out := make([]string, maxLen)
	for i := 0; i < maxLen; i++ {
		var parts []string
		for l := len(normLevels) - 1; l >= 0; l-- {
			if s := strings.TrimSpace(normLevels[l][i]); s != "" {
				parts = append(parts, s)
			}
		}
		out[i] = strings.Join(parts, " ")
	}
	return out, normLevels
}

// chartMaterializeSeriesGroup 对共享同一索引空间的系列切片与可选图级数据标签执行基于原始idx的统一对齐展开
// 入参: series 共享索引空间的系列指针切片, plotDLbls 关联的绘图级数据标签指针切片, budget 单图剩余数据点预算指针
func chartMaterializeSeriesGroup(series []*chartSeries, plotDLbls []*chartDataLabels, budget *chartLimits) {
	var strSets []chartRawStrPts
	var numSets []chartRawNumPts
	for _, ser := range series {
		if ser.rawCats.present {
			strSets = append(strSets, ser.rawCats)
		}
		for _, lv := range ser.rawCatLevels {
			if lv.present {
				strSets = append(strSets, lv)
			}
		}
		if ser.rawCatNum.present {
			numSets = append(numSets, ser.rawCatNum)
		}
		if ser.rawVals.present {
			numSets = append(numSets, ser.rawVals)
		}
		if ser.rawX.present {
			numSets = append(numSets, ser.rawX)
		}
		if ser.rawBubble.present {
			numSets = append(numSets, ser.rawBubble)
		}
		if ser.rawExtLabels.present {
			strSets = append(strSets, ser.rawExtLabels)
		}
		if ser.dLbls != nil && ser.dLbls.rawExtRange.present {
			strSets = append(strSets, ser.dLbls.rawExtRange)
		}
		for i := range ser.errBars {
			if ser.errBars[i].rawPlus.present {
				numSets = append(numSets, ser.errBars[i].rawPlus)
			}
			if ser.errBars[i].rawMinus.present {
				numSets = append(numSets, ser.errBars[i].rawMinus)
			}
		}
	}
	for _, dl := range plotDLbls {
		if dl != nil && dl.rawExtRange.present {
			strSets = append(strSets, dl.rawExtRange)
		}
	}
	dense, idxToPos, compactLen := chartBuildAlignPlan(strSets, numSets, budget)
	for _, ser := range series {
		if ser.rawCatNum.present {
			ser.catVals, ser.catValValid = chartApplyNumPlan(ser.rawCatNum, dense, idxToPos, compactLen, budget)
			ser.cats = make([]string, len(ser.catVals))
			for i, v := range ser.catVals {
				if i < len(ser.catValValid) && ser.catValValid[i] {
					ser.cats[i] = formatChartNumber(v, ser.catNumFmt)
				}
			}
		} else if len(ser.rawCatLevels) > 0 {
			matLvls := make([][]string, len(ser.rawCatLevels))
			for i, lv := range ser.rawCatLevels {
				matLvls[i] = chartApplyStrPlan(lv, dense, idxToPos, compactLen, budget)
			}
			ser.cats, ser.catLevels = chartBuildMultiLvlCategories(matLvls, budget)
		} else if ser.rawCats.present {
			ser.cats = chartApplyStrPlan(ser.rawCats, dense, idxToPos, compactLen, budget)
		}
		if ser.rawVals.present {
			ser.vals, ser.valValid = chartApplyNumPlan(ser.rawVals, dense, idxToPos, compactLen, budget)
		}
		if ser.rawX.present {
			ser.xVals, ser.xValid = chartApplyNumPlan(ser.rawX, dense, idxToPos, compactLen, budget)
		}
		if ser.rawBubble.present {
			ser.bubbleSizes, _ = chartApplyNumPlan(ser.rawBubble, dense, idxToPos, compactLen, budget)
		}
		if ser.rawExtLabels.present {
			ser.extLabelRangeVals = chartApplyStrPlan(ser.rawExtLabels, dense, idxToPos, compactLen, budget)
		}
		if ser.dLbls != nil && ser.dLbls.rawExtRange.present {
			ser.dLbls.extRangeVals = chartApplyStrPlan(ser.dLbls.rawExtRange, dense, idxToPos, compactLen, budget)
			ser.dLbls.rawExtRange = chartRawStrPts{}
		}
		for i := range ser.errBars {
			if ser.errBars[i].rawPlus.present {
				ser.errBars[i].plusVals, _ = chartApplyNumPlan(ser.errBars[i].rawPlus, dense, idxToPos, compactLen, budget)
				ser.errBars[i].rawPlus = chartRawNumPts{}
			}
			if ser.errBars[i].rawMinus.present {
				ser.errBars[i].minusVals, _ = chartApplyNumPlan(ser.errBars[i].rawMinus, dense, idxToPos, compactLen, budget)
				ser.errBars[i].rawMinus = chartRawNumPts{}
			}
		}
		if !dense && len(idxToPos) > 0 {
			if len(ser.dPts) > 0 {
				remapped := make(map[int]*chartDataPoint, len(ser.dPts))
				for oldIdx, dp := range ser.dPts {
					if pos, ok := idxToPos[int64(oldIdx)]; ok {
						dp.idx = pos
						remapped[pos] = dp
					}
				}
				ser.dPts = remapped
			}
			if ser.dLbls != nil && len(ser.dLbls.points) > 0 {
				remapped := make(map[int]*chartDataLabelItem, len(ser.dLbls.points))
				for oldIdx, it := range ser.dLbls.points {
					if pos, ok := idxToPos[int64(oldIdx)]; ok {
						it.idx = pos
						remapped[pos] = it
					}
				}
				ser.dLbls.points = remapped
			}
		}
		ser.rawCats = chartRawStrPts{}
		ser.rawCatLevels = nil
		ser.rawCatNum = chartRawNumPts{}
		ser.rawVals = chartRawNumPts{}
		ser.rawX = chartRawNumPts{}
		ser.rawBubble = chartRawNumPts{}
		ser.rawExtLabels = chartRawStrPts{}
	}
	for _, dl := range plotDLbls {
		if dl != nil && dl.rawExtRange.present {
			dl.extRangeVals = chartApplyStrPlan(dl.rawExtRange, dense, idxToPos, compactLen, budget)
			dl.rawExtRange = chartRawStrPts{}
		}
	}
}

// chartMaterializeChartSpace 对整个标准图表空间内共享分类轴的系列与各散点气泡系列执行基于原idx的统一对齐展开
// 入参: cs 图表空间模型指针, budget 单图剩余数据点预算指针
func chartMaterializeChartSpace(cs *chartSpace, budget *chartLimits) {
	if cs == nil || len(cs.charts) == 0 {
		return
	}
	var sharedSeries []*chartSeries
	var sharedDLbls []*chartDataLabels
	for pi := range cs.charts {
		pl := &cs.charts[pi]
		if pl.kind == "scatterChart" || pl.kind == "bubbleChart" {
			for si := range pl.series {
				var dls []*chartDataLabels
				if si == 0 && pl.dLbls != nil {
					dls = []*chartDataLabels{pl.dLbls}
				}
				chartMaterializeSeriesGroup([]*chartSeries{&pl.series[si]}, dls, budget)
			}
			if len(pl.series) == 0 && pl.dLbls != nil && pl.dLbls.rawExtRange.present {
				pl.dLbls.extRangeVals = chartMaterializeStrPoints(pl.dLbls.rawExtRange.entries, pl.dLbls.rawExtRange.ptCount, budget)
				pl.dLbls.rawExtRange = chartRawStrPts{}
			}
			continue
		}
		if pl.dLbls != nil {
			sharedDLbls = append(sharedDLbls, pl.dLbls)
		}
		for si := range pl.series {
			sharedSeries = append(sharedSeries, &pl.series[si])
		}
	}
	if len(sharedSeries) > 0 || len(sharedDLbls) > 0 {
		chartMaterializeSeriesGroup(sharedSeries, sharedDLbls, budget)
	}
}

// chartMaterializeStrPoints 将稀疏字符串点集按密度策略转换为按索引对齐或紧凑有序切片并严格受单图预算约束
// 入参: entries 稀疏字符串数据点切片, ptCount 声明的点总数提示, budget 图表限额与预算控制指针
// 返回: []string 最终字符串数据点切片
func chartMaterializeStrPoints(entries []chartStrPt, ptCount int64, budget *chartLimits) []string {
	n := len(entries)
	if n == 0 {
		if ptCount > 0 && ptCount <= chartDenseSparseThreshold && chartReservePointBudget(budget, int(ptCount)) {
			return make([]string, int(ptCount))
		}
		return nil
	}
	maxIdx := entries[0].idx
	for i := 1; i < n; i++ {
		if entries[i].idx > maxIdx {
			maxIdx = entries[i].idx
		}
	}
	maxPointIdx := chartLimitsMaxPointIndex(budget)
	if maxIdx >= maxPointIdx {
		chartLimitsWarnPointIndex(budget, maxIdx)
	}
	if maxIdx < maxPointIdx {
		denseLen := maxIdx + 1
		if ptCount > denseLen && ptCount <= maxPointIdx && (ptCount <= chartDenseSparseThreshold || ptCount <= denseLen*2) {
			denseLen = ptCount
		}
		if denseLen <= maxPointIdx && (denseLen <= chartDenseSparseThreshold || denseLen <= int64(n)*4) {
			extra := int(denseLen) - n
			if extra <= 0 || chartReservePointBudget(budget, extra) {
				out := make([]string, int(denseLen))
				for _, e := range entries {
					out[int(e.idx)] = e.val
				}
				return out
			}
		}
	}
	sort.Slice(entries, func(i, j int) bool { return entries[i].idx < entries[j].idx })
	out := make([]string, n)
	for i, e := range entries {
		out[i] = e.val
	}
	return out
}

// scanChartStrPtsRaw 扫描strCache/strLit/lvl中按idx索引的原始<c:pt><c:v>点集与ptCount声明
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: chartRawStrPts 原始索引字符串点集
func scanChartStrPtsRaw(sc *xmlScanner, budget *chartLimits) chartRawStrPts {
	var entries []chartStrPt
	var posByIdx map[int64]int
	var ptCount int64
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("ptCount") {
					if cnt, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && cnt > ptCount {
						ptCount = cnt
					}
				} else if sc.isLocal("pt") {
					idx, okIdx := parseIntBytes(attrOrEmpty(sc, "idx"))
					val := ""
					if sc.kind == xmlStart {
						pDepth := 1
						for pDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart:
								if pDepth == 1 && sc.isLocal("v") {
									val = sc.readElementText()
									continue
								}
								pDepth++
							case xmlEnd:
								pDepth--
							}
						}
					}
					if okIdx && idx >= 0 {
						if posByIdx != nil {
							if pos, exists := posByIdx[idx]; exists {
								entries[pos].val = val
								continue
							}
						}
						if chartReservePointBudget(budget, 1) {
							if posByIdx == nil {
								posByIdx = make(map[int64]int)
							}
							posByIdx[idx] = len(entries)
							entries = append(entries, chartStrPt{idx: idx, val: val})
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
	return chartRawStrPts{entries: entries, ptCount: ptCount, present: true}
}

// scanChartStrPoints 扫描strCache/strLit/lvl中按idx索引的<c:pt><c:v>字符串数组（大索引稀疏数据自动紧凑保点不丢点）
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: []string 字符串数据点切片
func scanChartStrPoints(sc *xmlScanner, budget *chartLimits) []string {
	raw := scanChartStrPtsRaw(sc, budget)
	return chartMaterializeStrPoints(raw.entries, raw.ptCount, budget)
}

// scanChartNumPtsRawWithFmt 扫描numCache/numLit中的原始索引浮点数组、ptCount声明与formatCode格式串
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: chartRawNumPts 原始索引数值点集, string 数字格式代码
func scanChartNumPtsRawWithFmt(sc *xmlScanner, budget *chartLimits) (chartRawNumPts, string) {
	var entries []chartNumPt
	var posByIdx map[int64]int
	var ptCount int64
	var numFmt string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("formatCode") && sc.kind == xmlStart {
					numFmt = strings.TrimSpace(sc.readElementText())
					continue
				} else if sc.isLocal("ptCount") {
					if cnt, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && cnt > ptCount {
						ptCount = cnt
					}
				} else if sc.isLocal("pt") {
					idx, okIdx := parseIntBytes(attrOrEmpty(sc, "idx"))
					raw := ""
					if sc.kind == xmlStart {
						pDepth := 1
						for pDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart:
								if pDepth == 1 && sc.isLocal("v") {
									raw = sc.readElementText()
									continue
								}
								pDepth++
							case xmlEnd:
								pDepth--
							}
						}
					}
					if okIdx && idx >= 0 {
						fv, err := strconv.ParseFloat(strings.TrimSpace(raw), 64)
						isOK := err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0)
						if !isOK {
							fv = 0
						}
						if posByIdx != nil {
							if pos, exists := posByIdx[idx]; exists {
								entries[pos].val = fv
								entries[pos].valid = isOK
								continue
							}
						}
						if chartReservePointBudget(budget, 1) {
							if posByIdx == nil {
								posByIdx = make(map[int64]int)
							}
							posByIdx[idx] = len(entries)
							entries = append(entries, chartNumPt{idx: idx, val: fv, valid: isOK})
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
	return chartRawNumPts{entries: entries, ptCount: ptCount, present: true}, numFmt
}

// scanChartAxis 扫描catAx、valAx、dateAx或serAx的刻度、位置、格式、网格线与标题
// 入参: sc XML流式扫描器, kind 坐标轴XML标签名, budget 单图剩余数据点预算指针
// 返回: *chartAxis 解析出的坐标轴配置
func scanChartAxis(sc *xmlScanner, kind string, budget *chartLimits) *chartAxis {
	ax := &chartAxis{
		kind:          kind,
		pos:           "b",
		orientation:   "minMax",
		crosses:       "autoZero",
		majorTickMark: "out",
		minorTickMark: "none",
		tickLblPos:    "nextTo",
	}
	if kind == "valAx" {
		ax.pos = "l"
	}
	if sc.kind != xmlStart {
		return ax
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "axId":
					if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						ax.id = id
					}
				case "scaling":
					if sc.kind == xmlStart {
						sDepth := 1
						for sDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sDepth == 1 {
									switch string(sc.local) {
									case "orientation":
										if v := sc.attrValue("val"); v != "" {
											ax.orientation = v
										}
									case "logBase":
										if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 2 {
											ax.logBase = v
										}
									case "min":
										if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
											ax.hasMin = true
											ax.min = v
										}
									case "max":
										if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
											ax.hasMax = true
											ax.max = v
										}
									}
								}
								if sc.kind == xmlStart {
									sDepth++
								}
							case xmlEnd:
								sDepth--
							}
						}
					}
					continue
				case "delete":
					ax.deleted = chartBoolAttr(sc)
				case "axPos":
					if v := sc.attrValue("val"); v != "" {
						ax.pos = v
					}
				case "majorGridlines":
					ax.hasMajorGrid = true
					if sc.kind == xmlStart {
						ax.majorGridSP = scanChartContainerSP(sc)
					}
					continue
				case "minorGridlines":
					ax.hasMinorGrid = true
					if sc.kind == xmlStart {
						ax.minorGridSP = scanChartContainerSP(sc)
					}
					continue
				case "title":
					ax.title = scanChartTitle(sc, budget)
					continue
				case "numFmt":
					ax.numFmt = sc.attrValue("formatCode")
				case "majorTickMark":
					if v := sc.attrValue("val"); v != "" {
						ax.majorTickMark = v
					}
				case "minorTickMark":
					if v := sc.attrValue("val"); v != "" {
						ax.minorTickMark = v
					}
				case "tickLblPos":
					if v := sc.attrValue("val"); v != "" {
						ax.tickLblPos = v
					}
				case "tickLblSkip":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 1 {
						ax.tickLblSkip = int(v)
					}
				case "tickMarkSkip":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 1 {
						ax.tickMarkSkip = int(v)
					}
				case "spPr":
					ax.hasSP = true
					ax.spPr = scanDMLShapeProps(sc)
					continue
				case "txPr":
					ax.txPr = scanChartTextProps(sc)
					continue
				case "crossAx":
					if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						ax.crossAx = id
					}
				case "crosses":
					if v := sc.attrValue("val"); v != "" {
						ax.crosses = v
					}
				case "crossBetween":
					if v := sc.attrValue("val"); v != "" {
						ax.crossBetween = v
					}
				case "crossesAt":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
						ax.hasCrossesAt = true
						ax.crossesAt = v
					}
				case "majorUnit":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						ax.hasMajorUnit = true
						ax.majorUnit = v
					}
				case "minorUnit":
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						ax.hasMinorUnit = true
						ax.minorUnit = v
					}
				case "baseTimeUnit":
					if v := sc.attrValue("val"); v != "" {
						ax.baseTimeUnit = v
					}
				case "majorTimeUnit":
					if v := sc.attrValue("val"); v != "" {
						ax.majorTimeUnit = v
					}
				case "minorTimeUnit":
					if v := sc.attrValue("val"); v != "" {
						ax.minorTimeUnit = v
					}
				case "dispUnits":
					if sc.kind == xmlStart {
						uDepth := 1
						for uDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if uDepth == 1 {
									switch string(sc.local) {
									case "builtInUnit":
										if v := sc.attrValue("val"); v != "" {
											ax.dispUnit = v
										}
									case "custUnit":
										if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
											ax.custDispUnit = v
										}
									case "dispUnitsLbl":
										ax.hasShowDispUnitLbl = true
										ax.showDispUnitLbl = true
										if sc.kind == xmlStart {
											ax.dispUnitTitle = scanChartTitle(sc, budget)
											continue
										}
									}
								}
								if sc.kind == xmlStart {
									uDepth++
								}
							case xmlEnd:
								uDepth--
							}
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
	return ax
}

// scanChartDataTable 扫描<c:dTable>数据表边框开关、图例项标示开关与样式
// 入参: sc XML流式扫描器
// 返回: *chartDataTable 解析出的数据表配置
func scanChartDataTable(sc *xmlScanner) *chartDataTable {
	dt := &chartDataTable{
		showHorzBorder: true,
		showVertBorder: true,
		showOutline:    true,
		showKeys:       true,
	}
	if sc.kind != xmlStart {
		return dt
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "showHorzBorder":
					dt.showHorzBorder = chartBoolAttr(sc)
				case "showVertBorder":
					dt.showVertBorder = chartBoolAttr(sc)
				case "showOutline":
					dt.showOutline = chartBoolAttr(sc)
				case "showKeys":
					dt.showKeys = chartBoolAttr(sc)
				case "spPr":
					dt.hasSP = true
					dt.spPr = scanDMLShapeProps(sc)
					continue
				case "txPr":
					dt.txPr = scanChartTextProps(sc)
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
	return dt
}

// resolveChartSpaceLookups 结合plotVisOnly策略消费支持可见性过滤的工作簿回查回调以填充缺失缓存或过滤隐藏行列数据
// 入参: cs 图表空间模型指针, lookup 基础公式回查回调, lookupVis 支持plotVisOnly的公式回查回调
func resolveChartSpaceLookups(cs *chartSpace, lookup chartFormulaLookup, lookupVis chartFormulaLookupVis) {
	if cs == nil || (lookup == nil && lookupVis == nil) {
		return
	}
	effVisOnly := !cs.hasPlotVisOnly || cs.plotVisOnly
	doLookup := func(ref string) ([]string, []float64, bool, bool) {
		if lookupVis != nil {
			return lookupVis(ref, effVisOnly)
		}
		cats, vals, ok := lookup(ref)
		return cats, vals, false, ok
	}
	if cs.title != nil && cs.title.text == "" && cs.title.formula != "" {
		if cats, vals, _, ok := doLookup(cs.title.formula); ok {
			if len(cats) > 0 && cats[0] != "" {
				cs.title.text = cats[0]
			} else if len(vals) > 0 {
				cs.title.text = formatChartNumber(vals[0], "General")
			}
		}
	}
	for pi := range cs.charts {
		for si := range cs.charts[pi].series {
			ser := &cs.charts[pi].series[si]
			if ser.name == "" && ser.nameFormula != "" {
				if cats, vals, _, ok := doLookup(ser.nameFormula); ok {
					if len(cats) > 0 && cats[0] != "" {
						ser.name = cats[0]
					} else if len(vals) > 0 {
						ser.name = formatChartNumber(vals[0], "General")
					}
				}
			}
			if ser.catFormula != "" && (len(ser.cats) == 0 || lookupVis != nil) {
				if cats, vals, hasHidden, ok := doLookup(ser.catFormula); ok && (len(ser.cats) == 0 || hasHidden) {
					if len(cats) > 0 {
						ser.cats = cats
					} else if len(vals) > 0 {
						ser.cats = make([]string, len(vals))
						for i, v := range vals {
							ser.cats[i] = formatChartNumber(v, "General")
						}
					}
				}
			}
			if ser.valFormula != "" && (len(ser.vals) == 0 || lookupVis != nil) {
				if _, vals, hasHidden, ok := doLookup(ser.valFormula); ok && len(vals) > 0 && (len(ser.vals) == 0 || hasHidden) {
					ser.vals = vals
					ser.valValid = make([]bool, len(vals))
					for i, v := range vals {
						ser.valValid[i] = !math.IsNaN(v) && !math.IsInf(v, 0)
					}
				}
			}
			if ser.xFormula != "" && (len(ser.xVals) == 0 || lookupVis != nil) {
				if _, vals, hasHidden, ok := doLookup(ser.xFormula); ok && len(vals) > 0 && (len(ser.xVals) == 0 || hasHidden) {
					ser.xVals = vals
					ser.xValid = make([]bool, len(vals))
					for i, v := range vals {
						ser.xValid[i] = !math.IsNaN(v) && !math.IsInf(v, 0)
					}
				}
			}
			if ser.bubbleFormula != "" && (len(ser.bubbleSizes) == 0 || lookupVis != nil) {
				if _, vals, hasHidden, ok := doLookup(ser.bubbleFormula); ok && len(vals) > 0 && (len(ser.bubbleSizes) == 0 || hasHidden) {
					ser.bubbleSizes = vals
				}
			}
			if ser.extLabelRangeFormula != "" && (len(ser.extLabelRangeVals) == 0 || lookupVis != nil) {
				if cats, vals, hasHidden, ok := doLookup(ser.extLabelRangeFormula); ok && (len(ser.extLabelRangeVals) == 0 || hasHidden) {
					if len(cats) > 0 {
						ser.extLabelRangeVals = cats
					} else if len(vals) > 0 {
						ser.extLabelRangeVals = make([]string, len(vals))
						for i, v := range vals {
							ser.extLabelRangeVals[i] = formatChartNumber(v, "General")
						}
					}
				}
			}
			if ser.dLbls != nil && ser.dLbls.extRangeFormula != "" && (len(ser.dLbls.extRangeVals) == 0 || lookupVis != nil) {
				if cats, vals, hasHidden, ok := doLookup(ser.dLbls.extRangeFormula); ok && (len(ser.dLbls.extRangeVals) == 0 || hasHidden) {
					if len(cats) > 0 {
						ser.dLbls.extRangeVals = cats
					} else if len(vals) > 0 {
						ser.dLbls.extRangeVals = make([]string, len(vals))
						for i, v := range vals {
							ser.dLbls.extRangeVals[i] = formatChartNumber(v, "General")
						}
					}
				}
			}
			for ei := range ser.errBars {
				eb := &ser.errBars[ei]
				if len(eb.plusVals) == 0 && eb.plusFormula != "" {
					if _, vals, _, ok := doLookup(eb.plusFormula); ok {
						eb.plusVals = vals
					}
				}
				if len(eb.minusVals) == 0 && eb.minusFormula != "" {
					if _, vals, _, ok := doLookup(eb.minusFormula); ok {
						eb.minusVals = vals
					}
				}
			}
		}
	}
}

// chartPaletteColor 基于文档主题accent1..6与明暗派生算法生成循环调色板颜色
// 入参: index 系列或分片序号, theme 文档主题数据, clrMap 颜色映射表, styleID 图表预设样式编号
// 返回: gfxgo.Color 解析出的调色板颜色
func chartPaletteColor(index int, theme *themeData, clrMap map[string]string, styleID int) gfxgo.Color {
	if index < 0 {
		index = 0
	}
	slot := chartAccentSlots[index%6]
	cycle := index / 6
	var mods []dmlColorMod
	switch cycle % 4 {
	case 1:
		mods = []dmlColorMod{{Kind: dmlModShade, Value: 0.65}}
	case 2:
		mods = []dmlColorMod{{Kind: dmlModTint, Value: 0.55}}
	case 3:
		mods = []dmlColorMod{{Kind: dmlModShade, Value: 0.45}}
	}
	if styleID >= 3 && styleID <= 8 {
		monoSlot := chartAccentSlots[(styleID-3)%6]
		tints := [6]float64{1.0, 0.78, 0.58, 0.40, 0.85, 0.65}
		shades := [6]bool{false, false, false, false, true, true}
		m := dmlColorMod{Kind: dmlModTint, Value: tints[index%6]}
		if shades[index%6] {
			m = dmlColorMod{Kind: dmlModShade, Value: tints[index%6]}
		}
		if c, ok := theme.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: monoSlot, Mods: []dmlColorMod{m}}, clrMap, nil); ok {
			return c
		}
	}
	if c, ok := theme.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: slot, Mods: mods}, clrMap, nil); ok {
		return c
	}
	return rgb8Color(0x44, 0x72, 0xC4)
}

// chartPaletteColorStyled 优先消费cs:colorStyle颜色循环与亮度变体表，缺省回退chartPaletteColor
// 入参: index 系列或分片序号, csColor 图表配色样式指针, theme 文档主题数据, clrMap 颜色映射表, styleID 图表预设样式编号
// 返回: gfxgo.Color 解析后的调色板颜色
func chartPaletteColorStyled(index int, csColor *chartColorStyle, theme *themeData, clrMap map[string]string, styleID int) gfxgo.Color {
	if csColor != nil && len(csColor.colors) > 0 {
		if index < 0 {
			index = 0
		}
		n := len(csColor.colors)
		meth := strings.ToLower(strings.TrimSpace(csColor.method))
		if strings.HasPrefix(meth, "withinlinear") || strings.HasPrefix(meth, "acrosslinear") {
			reversed := strings.HasSuffix(meth, "reversed")
			pos := float64(index % max(n*2, 6))
			denom := float64(max(n*2-1, 5))
			t := clamp01(pos / denom)
			if reversed {
				t = 1.0 - t
			}
			if n == 1 {
				if c, ok := theme.resolveColor(csColor.colors[0], clrMap, nil); ok {
					return applyDMLColorMods(c, []dmlColorMod{{Kind: dmlModLumMod, Value: 0.45 + 0.55*t}, {Kind: dmlModLumOff, Value: 0.45 * (1.0 - t)}})
				}
			} else {
				segF := t * float64(n-1)
				i0 := int(math.Floor(segF))
				if i0 >= n-1 {
					i0 = n - 2
				}
				frac := segF - float64(i0)
				c0, ok0 := theme.resolveColor(csColor.colors[i0], clrMap, nil)
				c1, ok1 := theme.resolveColor(csColor.colors[i0+1], clrMap, nil)
				if ok0 && ok1 {
					return gfxgo.Color{
						R: float32(float64(c0.R)*(1-frac) + float64(c1.R)*frac),
						G: float32(float64(c0.G)*(1-frac) + float64(c1.G)*frac),
						B: float32(float64(c0.B)*(1-frac) + float64(c1.B)*frac),
						A: float32(float64(c0.A)*(1-frac) + float64(c1.A)*frac),
					}
				}
			}
		}
		spec := csColor.colors[index%n]
		cycle := index / n
		if len(csColor.variations) > 0 {
			varMods := csColor.variations[cycle%len(csColor.variations)]
			if len(varMods) > 0 {
				merged := make([]dmlColorMod, 0, len(spec.Mods)+len(varMods))
				merged = append(merged, spec.Mods...)
				merged = append(merged, varMods...)
				spec.Mods = merged
			}
		} else if cycle > 0 {
			var extra []dmlColorMod
			switch cycle % 4 {
			case 1:
				extra = []dmlColorMod{{Kind: dmlModShade, Value: 0.65}}
			case 2:
				extra = []dmlColorMod{{Kind: dmlModTint, Value: 0.55}}
			case 3:
				extra = []dmlColorMod{{Kind: dmlModShade, Value: 0.45}}
			}
			merged := make([]dmlColorMod, 0, len(spec.Mods)+len(extra))
			merged = append(merged, spec.Mods...)
			merged = append(merged, extra...)
			spec.Mods = merged
		}
		if c, ok := theme.resolveColor(spec, clrMap, nil); ok {
			return c
		}
	}
	return chartPaletteColor(index, theme, clrMap, styleID)
}

// chartResolveFillColor 从图形属性提取纯色或渐变首色，缺失时返回回退色
// 入参: hasSP 是否存在显式形状属性, sp 形状属性结构, fallback 回退默认颜色, theme 文档主题数据, clrMap 颜色映射表
// 返回: gfxgo.Color 最终填充颜色, bool 是否需要填充
func chartResolveFillColor(hasSP bool, sp dmlShapeProps, fallback gfxgo.Color, theme *themeData, clrMap map[string]string) (gfxgo.Color, bool) {
	if !hasSP {
		return fallback, true
	}
	switch sp.Fill.Kind {
	case dmlFillNone:
		return gfxgo.Transparent, false
	case dmlFillSolid:
		if c, ok := theme.resolveColor(sp.Fill.Color, clrMap, nil); ok {
			return c, true
		}
	case dmlFillLinearGrad, dmlFillPathGrad:
		if len(sp.Fill.GradientStops) > 0 {
			if c, ok := theme.resolveColor(sp.Fill.GradientStops[0].Color, clrMap, nil); ok {
				return c, true
			}
		}
	}
	return fallback, true
}

// chartResolveStroke 从图形属性解析描边样式，缺失时按fallback色与宽度构造默认描边
// 入参: hasSP 是否存在显式形状属性, sp 形状属性结构, fallbackColor 回退描边颜色, fallbackW 回退线宽, theme 文档主题数据, clrMap 颜色映射表
// 返回: *SceneStroke 解析出的描边样式，无描边返回nil
func chartResolveStroke(hasSP bool, sp dmlShapeProps, fallbackColor gfxgo.Color, fallbackW float64, theme *themeData, clrMap map[string]string) *SceneStroke {
	if hasSP && sp.Stroke.HasLine {
		if sp.Stroke.NoFill {
			return nil
		}
		st := dmlStrokeToSceneStroke(sp.Stroke, gfxgo.RectXYWH(0, 0, 100, 100), theme, clrMap, nil)
		if st != nil {
			if sp.Stroke.Width <= 0 && fallbackW > 0 {
				st.Width = fallbackW
			}
			return st
		}
		if fallbackW > 0 {
			w := sp.Stroke.Width
			if w <= 0 {
				w = fallbackW
			}
			return &SceneStroke{
				Paint:      SolidScenePaint(fallbackColor),
				Width:      w,
				Cap:        sp.Stroke.Cap,
				Join:       sp.Stroke.Join,
				MiterLimit: 8.0,
				Dash:       dmlDashPattern(sp.Stroke.PrstDash, w),
			}
		}
		return nil
	}
	if fallbackW <= 0 || fallbackColor.A <= 0 {
		return nil
	}
	return &SceneStroke{
		Paint:      SolidScenePaint(fallbackColor),
		Width:      fallbackW,
		Cap:        gfxgo.CapRound,
		Join:       gfxgo.JoinRound,
		MiterLimit: 8.0,
	}
}

// chartResolveDefaultFonts 解析文档主题默认的正文字体三槽(拉丁/东亚/复杂脚本)
// 入参: theme 文档主题数据
// 返回: chartFontTriple 解析后的三槽字体族名
func chartResolveDefaultFonts(theme *themeData) chartFontTriple {
	latin := theme.resolveThemeFontForLang("+mn-lt", "latin")
	if latin == "" {
		latin = "Calibri"
	}
	ea := theme.resolveThemeFontForLang("+mn-ea", "ea")
	if ea == "" {
		ea = latin
	}
	cs := theme.resolveThemeFontForLang("+mn-cs", "cs")
	if cs == "" {
		cs = latin
	}
	return chartFontTriple{latin: latin, ea: ea, cs: cs}
}

// chartIsWeakPunctRun 判断文本片段是否仅由非字母数字的弱ASCII标点或空白组成
// 入参: s 待检查文本片段
// 返回: bool 是否为纯弱标点片段
func chartIsWeakPunctRun(s string) bool {
	if s == "" {
		return false
	}
	for _, r := range s {
		if r > 0x7F || (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') || (r >= '0' && r <= '9') {
			return false
		}
	}
	return true
}

// chartSplitMergedScriptRuns 按三槽字体拆分脚本片段并合并同字体及夹在东亚文字间的弱ASCII标点
// 入参: line 单行文本, fams 三槽字体族名
// 返回: []scriptRun 规范合并后的同字族脚本片段切片
func chartSplitMergedScriptRuns(line string, fams chartFontTriple) []scriptRun {
	raw := splitTextByScript(line, fams.latin, fams.ea, fams.cs)
	if len(raw) == 0 {
		return nil
	}
	for i := range raw {
		if raw[i].Family == "" {
			raw[i].Family = fams.latin
		}
	}
	mergeSame := func(in []scriptRun) []scriptRun {
		var out []scriptRun
		for _, seg := range in {
			if len(out) > 0 && out[len(out)-1].Family == seg.Family {
				out[len(out)-1].Text += seg.Text
				continue
			}
			out = append(out, seg)
		}
		return out
	}
	runs := mergeSame(raw)
	if len(runs) <= 1 {
		return runs
	}
	for i := range runs {
		if runs[i].Script == "ea" || !chartIsWeakPunctRun(runs[i].Text) {
			continue
		}
		prevEA := i > 0 && runs[i-1].Script == "ea"
		nextEA := i+1 < len(runs) && runs[i+1].Script == "ea"
		if prevEA && (nextEA || i == len(runs)-1) {
			runs[i].Script = "ea"
			runs[i].Family = runs[i-1].Family
		} else if nextEA && i == 0 {
			runs[i].Script = "ea"
			runs[i].Family = runs[i+1].Family
		}
	}
	return mergeSame(runs)
}

// chartMeasureLine 按多脚本拆Run精准测量单行文本的实际排版宽度
// 入参: fonts 字体目录, fams 三槽字体族名, bold 是否加粗, italic 是否斜体, size 字号(pt), line 单行文本
// 返回: float64 文本总宽度(pt)
func chartMeasureLine(fonts *fontCatalog, fams chartFontTriple, bold, italic bool, size float64, line string) float64 {
	if line == "" || size <= 0 {
		return 0
	}
	segs := chartSplitMergedScriptRuns(line, fams)
	if len(segs) == 0 {
		return fonts.measureText(fams.latin, bold, italic, size, line)
	}
	total := 0.0
	for _, seg := range segs {
		total += fonts.measureText(seg.Family, bold, italic, size, seg.Text)
	}
	return total
}

// chartMeasureTextBox 测量可能含换行符的多行文本经多脚本拆Run后的最大行宽与总高度
// 入参: fonts 字体目录, fams 三槽字体族名, bold 是否加粗, italic 是否斜体, size 字号(pt), text 文本内容
// 返回: float64 最大行宽(pt), float64 总高度(pt)
func chartMeasureTextBox(fonts *fontCatalog, fams chartFontTriple, bold, italic bool, size float64, text string) (float64, float64) {
	if text == "" || size <= 0 {
		return 0, 0
	}
	lines := strings.Split(text, "\n")
	maxW := 0.0
	for _, ln := range lines {
		w := chartMeasureLine(fonts, fams, bold, italic, size, ln)
		if w > maxW {
			maxW = w
		}
	}
	return maxW, float64(len(lines)) * size * 1.2
}

// chartTruncateTextToWidth 将超出最大宽度的单行文本安全截断并追加省略号以防止溢出数据列
// 入参: text 待裁切文本, maxW 可用最大宽度(pt), fams 三槽字体族名, bold 是否加粗, italic 是否斜体, size 字号(pt), fonts 字体目录
// 返回: string 裁切后的单行文本
func chartTruncateTextToWidth(text string, maxW float64, fams chartFontTriple, bold, italic bool, size float64, fonts *fontCatalog) string {
	if text == "" || maxW <= 4 {
		return ""
	}
	if chartMeasureLine(fonts, fams, bold, italic, size, text) <= maxW {
		return text
	}
	ell := "…"
	ellW := chartMeasureLine(fonts, fams, bold, italic, size, ell)
	if ellW >= maxW {
		return ell
	}
	runes := []rune(text)
	lo, hi := 0, len(runes)
	best := 0
	for lo <= hi {
		mid := (lo + hi) / 2
		cand := string(runes[:mid])
		if chartMeasureLine(fonts, fams, bold, italic, size, cand)+ellW <= maxW {
			best = mid
			lo = mid + 1
		} else {
			hi = mid - 1
		}
	}
	if best <= 0 {
		return ell
	}
	return strings.TrimRight(string(runes[:best]), " ") + ell
}

// chartSplitCategoryTokens 将分类标签拆分为西文词、空格及东亚单字切片以便安全折行
// 入参: text 待分词的分类标签文本
// 返回: []string 切分后的词法片段切片
func chartSplitCategoryTokens(text string) []string {
	var toks []string
	var cur strings.Builder
	flush := func() {
		if cur.Len() > 0 {
			toks = append(toks, cur.String())
			cur.Reset()
		}
	}
	for _, r := range text {
		switch {
		case r == ' ' || r == '\t':
			flush()
			toks = append(toks, string(r))
		case r == '-' || r == '/' || r == '、' || r == '，' || r == ',':
			cur.WriteRune(r)
			flush()
		case isCJKRune(r):
			flush()
			toks = append(toks, string(r))
		default:
			cur.WriteRune(r)
		}
	}
	flush()
	return toks
}

// chartWrapCategoryLabel 尝试按词边界或东亚字符将超宽分类标签折成不超过maxLines行
// 入参: text 原始分类标签, maxW 单行可用最大宽度(pt), maxLines 允许最大行数, fams 三槽字体族名, bold 是否加粗, italic 是否斜体, size 字号(pt), fonts 字体目录
// 返回: string 折行后的文本, bool 是否全部行宽均满足约束
func chartWrapCategoryLabel(text string, maxW float64, maxLines int, fams chartFontTriple, bold, italic bool, size float64, fonts *fontCatalog) (string, bool) {
	if maxW <= size*0.8 || maxLines < 2 {
		return text, false
	}
	if chartMeasureLine(fonts, fams, bold, italic, size, text) <= maxW {
		return text, true
	}
	tokens := chartSplitCategoryTokens(text)
	var lines []string
	var cur strings.Builder
	curW := 0.0
	for _, tok := range tokens {
		tw := chartMeasureLine(fonts, fams, bold, italic, size, tok)
		if cur.Len() > 0 && curW+tw > maxW {
			lines = append(lines, strings.TrimSpace(cur.String()))
			cur.Reset()
			curW = 0
			tok = strings.TrimLeft(tok, " ")
			if tok == "" {
				continue
			}
			tw = chartMeasureLine(fonts, fams, bold, italic, size, tok)
		}
		if tw > maxW {
			return text, false
		}
		cur.WriteString(tok)
		curW += tw
	}
	if s := strings.TrimSpace(cur.String()); s != "" {
		lines = append(lines, s)
	}
	if len(lines) == 0 || len(lines) > maxLines {
		return text, false
	}
	for _, ln := range lines {
		if chartMeasureLine(fonts, fams, bold, italic, size, ln) > maxW+0.5 {
			return text, false
		}
	}
	return strings.Join(lines, "\n"), true
}

// chartLabelBBox 根据锚点、文本宽高与对齐方式计算二维碰撞包围盒
// 入参: x 锚点横坐标, y 锚点纵坐标, w 标签宽度, h 标签高度, hAlign 水平对齐方式, vAlign 垂直对齐方式
// 返回: gfxgo.Rect 标签碰撞包围盒矩形
func chartLabelBBox(x, y, w, h float64, hAlign, vAlign string) gfxgo.Rect {
	x0 := x
	switch hAlign {
	case "ctr":
		x0 = x - w*0.5
	case "r":
		x0 = x - w
	}
	y0 := y
	switch vAlign {
	case "mid":
		y0 = y - h*0.5
	case "bot":
		y0 = y - h
	}
	pad := 1.0
	return gfxgo.Rect{
		Min: gfxgo.Pt(x0-pad, y0-pad),
		Max: gfxgo.Pt(x0+w+pad, y0+h+pad),
	}
}

// chartRectsOverlap 判断两个二维矩形包围盒是否存在重叠区域
// 入参: a 矩形A, b 矩形B
// 返回: bool 是否相交重叠
func chartRectsOverlap(a, b gfxgo.Rect) bool {
	return a.Min.X < b.Max.X && a.Max.X > b.Min.X && a.Min.Y < b.Max.Y && a.Max.Y > b.Min.Y
}

// chartLabelGridKey 将32pt空间网格二维单元坐标打包为64位哈希键
// 入参: cx 网格列号, cy 网格行号
// 返回: uint64 打包后的网格键
func chartLabelGridKey(cx, cy int32) uint64 {
	return uint64(uint32(cx))<<32 | uint64(uint32(cy))
}

// chartLabelGridRange 计算包围盒覆盖的32pt空间网格单元索引范围
// 入参: r 标签碰撞包围盒
// 返回: int32 最小列, int32 最大列, int32 最小行, int32 最大行
func chartLabelGridRange(r gfxgo.Rect) (int32, int32, int32, int32) {
	const invCell = 1.0 / 32.0
	x0 := int32(math.Floor(r.Min.X * invCell))
	x1 := int32(math.Floor(r.Max.X * invCell))
	y0 := int32(math.Floor(r.Min.Y * invCell))
	y1 := int32(math.Floor(r.Max.Y * invCell))
	return x0, x1, y0, y1
}

// chartLabelPlacerAdd 向放置器登记已确定标签包围盒并按需维护32pt空间网格索引
// 入参: p 标签放置器指针, r 标签碰撞包围盒
func chartLabelPlacerAdd(p *chartLabelPlacer, r gfxgo.Rect) {
	idx := len(p.placed)
	p.placed = append(p.placed, r)
	if p.grid == nil {
		if len(p.placed) < 16 {
			return
		}
		p.grid = make(map[uint64][]int, len(p.placed)*2)
		for i, ex := range p.placed {
			x0, x1, y0, y1 := chartLabelGridRange(ex)
			for cy := y0; cy <= y1; cy++ {
				for cx := x0; cx <= x1; cx++ {
					k := chartLabelGridKey(cx, cy)
					p.grid[k] = append(p.grid[k], i)
				}
			}
		}
		return
	}
	x0, x1, y0, y1 := chartLabelGridRange(r)
	for cy := y0; cy <= y1; cy++ {
		for cx := x0; cx <= x1; cx++ {
			k := chartLabelGridKey(cx, cy)
			p.grid[k] = append(p.grid[k], idx)
		}
	}
}

// chartLabelPlacerPlace 为密集数据标签寻找无重叠的二维放置坐标并登记其包围盒
// 入参: p 标签放置器指针, x 首选横坐标, y 首选纵坐标, w 标签宽度, h 标签高度, hAlign 首选水平对齐, vAlign 首选垂直对齐
// 返回: float64 最终横坐标, float64 最终纵坐标, string 最终水平对齐, string 最终垂直对齐
func chartLabelPlacerPlace(p *chartLabelPlacer, x, y, w, h float64, hAlign, vAlign string) (float64, float64, string, string) {
	if p == nil || w <= 0 || h <= 0 {
		return x, y, hAlign, vAlign
	}
	hasOverlap := func(r gfxgo.Rect) bool {
		if p.grid == nil {
			for _, ex := range p.placed {
				if chartRectsOverlap(r, ex) {
					return true
				}
			}
			return false
		}
		x0, x1, y0, y1 := chartLabelGridRange(r)
		for cy := y0; cy <= y1; cy++ {
			for cx := x0; cx <= x1; cx++ {
				for _, idx := range p.grid[chartLabelGridKey(cx, cy)] {
					if chartRectsOverlap(r, p.placed[idx]) {
						return true
					}
				}
			}
		}
		return false
	}
	inBounds := func(r gfxgo.Rect) bool {
		if p.bounds.Width() <= 0 || p.bounds.Height() <= 0 {
			return true
		}
		return r.Min.X >= p.bounds.Min.X-2 && r.Max.X <= p.bounds.Max.X+2 && r.Min.Y >= p.bounds.Min.Y-2 && r.Max.Y <= p.bounds.Max.Y+2
	}
	r0 := chartLabelBBox(x, y, w, h, hAlign, vAlign)
	if !hasOverlap(r0) {
		chartLabelPlacerAdd(p, r0)
		return x, y, hAlign, vAlign
	}
	stepY := h + 3.0
	stepX := w*0.5 + 4.0
	type cand struct {
		dx, dy   float64
		hAl, vAl string
	}
	cands := [14]cand{
		{0, -stepY, hAlign, vAlign},
		{0, stepY, hAlign, vAlign},
		{stepX, 0, "l", "mid"},
		{-stepX, 0, "r", "mid"},
		{0, -2 * stepY, hAlign, vAlign},
		{0, 2 * stepY, hAlign, vAlign},
		{stepX, -stepY, "l", "bot"},
		{-stepX, -stepY, "r", "bot"},
		{stepX, stepY, "l", "top"},
		{-stepX, stepY, "r", "top"},
		{0, -3 * stepY, hAlign, vAlign},
		{0, 3 * stepY, hAlign, vAlign},
		{0, -4 * stepY, hAlign, vAlign},
		{0, 4 * stepY, hAlign, vAlign},
	}
	var fallback *cand
	for i := range cands {
		c := &cands[i]
		r := chartLabelBBox(x+c.dx, y+c.dy, w, h, c.hAl, c.vAl)
		if !hasOverlap(r) {
			if inBounds(r) {
				chartLabelPlacerAdd(p, r)
				return x + c.dx, y + c.dy, c.hAl, c.vAl
			}
			if fallback == nil {
				fallback = c
			}
		}
	}
	if fallback != nil {
		r := chartLabelBBox(x+fallback.dx, y+fallback.dy, w, h, fallback.hAl, fallback.vAl)
		chartLabelPlacerAdd(p, r)
		return x + fallback.dx, y + fallback.dy, fallback.hAl, fallback.vAl
	}
	chartLabelPlacerAdd(p, r0)
	return x, y, hAlign, vAlign
}

// chartResolveTextStyle 解析图表文本样式的拉丁/东亚/复杂脚本三槽字体、字号、粗斜体、颜色与旋转角
// 入参: base 继承文本样式, local 局部文本样式, defSize 默认字号(pt), defBold 默认是否加粗, defColor 默认文字颜色, theme 文档主题数据, clrMap 颜色映射表
// 返回: chartFontTriple 三槽字体族名, float64 字号(pt), bool 是否加粗, bool 是否斜体, gfxgo.Color 文字颜色, float64 旋转角度(度)
func chartResolveTextStyle(base, local chartTextStyle, defSize float64, defBold bool, defColor gfxgo.Color, theme *themeData, clrMap map[string]string) (chartFontTriple, float64, bool, bool, gfxgo.Color, float64) {
	st := mergeChartTextStyle(base, local)
	isMajor := strings.HasPrefix(st.fontFamily, "+mj")
	latin := st.fontFamily
	if latin == "" {
		latin = theme.resolveThemeFontForLang("+mn-lt", "latin")
	} else {
		latin = theme.resolveThemeFontForLang(latin, "latin")
	}
	if latin == "" {
		latin = "Calibri"
	}
	ea := st.fontEA
	if ea == "" {
		if isMajor {
			ea = theme.resolveThemeFontForLang("+mj-ea", "ea")
		} else {
			ea = theme.resolveThemeFontForLang("+mn-ea", "ea")
		}
	} else {
		ea = theme.resolveThemeFontForLang(ea, "ea")
	}
	if ea == "" {
		ea = latin
	}
	cs := st.fontCS
	if cs == "" {
		if isMajor {
			cs = theme.resolveThemeFontForLang("+mj-cs", "cs")
		} else {
			cs = theme.resolveThemeFontForLang("+mn-cs", "cs")
		}
	} else {
		cs = theme.resolveThemeFontForLang(cs, "cs")
	}
	if cs == "" {
		cs = latin
	}
	sz := st.fontSize
	if sz <= 0 {
		sz = defSize
	}
	bold := defBold
	if st.hasBold {
		bold = st.bold
	} else if st.bold {
		bold = true
	}
	col := defColor
	if st.hasColor {
		if c, ok := theme.resolveColor(st.color, clrMap, nil); ok {
			col = c
		}
	}
	return chartFontTriple{latin: latin, ea: ea, cs: cs}, sz, bold, st.italic, col, st.rotDeg
}

// chartDrawRectBox 绘制矩形或圆角矩形区域并优先应用DrawingML形状属性
// 入参: rect 目标矩形区域, rounded 圆角半径(0为直角), hasSP 是否存在形状属性, sp 形状属性结构, defFill 默认填充色指针, defStroke 默认描边色指针, defStrokeW 默认描边线宽, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func chartDrawRectBox(rect gfxgo.Rect, rounded float64, hasSP bool, sp dmlShapeProps, defFill *gfxgo.Color, defStroke *gfxgo.Color, defStrokeW float64, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	if rect.Width() <= 0 || rect.Height() <= 0 {
		return
	}
	var p gfxgo.Path
	if rounded > 0 {
		p = smartArtRoundRectPath(rect, rounded)
	} else {
		var pb gfxgo.PathBuilder
		pb.AddRect(rect)
		p = pb.Build()
	}
	fillPaint := ScenePaint{Kind: ScenePaintNone}
	if hasSP && sp.Fill.Kind != dmlFillInherit {
		fillPaint = dmlFillToScenePaint(sp.Fill, rect, theme, clrMap, nil)
	} else if defFill != nil && defFill.A > 0 {
		fillPaint = SolidScenePaint(*defFill)
	}
	var st *SceneStroke
	if hasSP && sp.Stroke.HasLine {
		st = dmlStrokeToSceneStroke(sp.Stroke, rect, theme, clrMap, nil)
	} else if defStroke != nil && defStrokeW > 0 && defStroke.A > 0 {
		st = &SceneStroke{
			Paint:      SolidScenePaint(*defStroke),
			Width:      defStrokeW,
			Cap:        gfxgo.CapButt,
			Join:       gfxgo.JoinMiter,
			MiterLimit: 8.0,
		}
	}
	if fillPaint.Kind == ScenePaintNone && st == nil {
		return
	}
	var eff *SceneEffects
	if hasSP {
		eff = dmlEffectsToSceneEffects(sp.Effects, theme, clrMap, nil)
	}
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     p,
			Fill:     fillPaint,
			FillRule: gfxgo.FillNonZero,
			Stroke:   st,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
			Effects:  eff,
		},
	})
}

// chartDrawTextAligned 在锚点处按多脚本三槽拆Run、水平与垂直对齐及可选旋转角度绘制单行或多行文本
// 入参: text 待绘制文本, ax 锚点横坐标, ay 锚点纵坐标, hAlign 水平对齐方式, vAlign 垂直对齐方式, rotDeg 旋转角度(度), fams 三槽字体族名, size 字号(pt), bold 是否加粗, italic 是否斜体, col 文字颜色, fonts 字体目录, out 场景元素输出切片指针
func chartDrawTextAligned(text string, ax, ay float64, hAlign, vAlign string, rotDeg float64, fams chartFontTriple, size float64, bold, italic bool, col gfxgo.Color, fonts *fontCatalog, out *[]SceneElement) {
	if strings.TrimSpace(text) == "" || size <= 0 {
		return
	}
	lines := strings.Split(text, "\n")
	lineH := size * 1.2
	totalH := lineH * float64(len(lines))
	yStart := ay
	switch vAlign {
	case "mid":
		yStart = ay - totalH*0.5
	case "bot":
		yStart = ay - totalH
	}
	rotMat := gfxgo.Identity()
	if rotDeg != 0 {
		rad := rotDeg * math.Pi / 180.0
		rotMat = gfxgo.Translate(ax, ay).Mul(gfxgo.Rotate(rad)).Mul(gfxgo.Translate(-ax, -ay))
	}
	for i, line := range lines {
		if line == "" {
			continue
		}
		w := chartMeasureLine(fonts, fams, bold, italic, size, line)
		x := ax
		switch hAlign {
		case "ctr":
			x = ax - w*0.5
		case "r":
			x = ax - w
		}
		y := yStart + float64(i)*lineH
		segs := chartSplitMergedScriptRuns(line, fams)
		if len(segs) == 0 {
			st := buildSceneText(fonts, x, y, size, fams.latin, bold, italic, col, line)
			if rotDeg != 0 {
				st.Matrix = rotMat
			}
			*out = append(*out, SceneElement{Kind: SceneElementText, Text: st})
			continue
		}
		curX := x
		for _, seg := range segs {
			st := buildSceneText(fonts, curX, y, size, seg.Family, bold, italic, col, seg.Text)
			if rotDeg != 0 {
				st.Matrix = rotMat
			}
			*out = append(*out, SceneElement{Kind: SceneElementText, Text: st})
			curX += fonts.measureText(seg.Family, bold, italic, size, seg.Text)
		}
	}
}

// resolveChartManualRect 将归一化manualLayout转换为相对图表外框的实际渲染矩形
// 入参: ml 归一化手动布局配置, bounds 图表外框矩形
// 返回: gfxgo.Rect 实际渲染矩形, bool 手动布局是否有效
func resolveChartManualRect(ml chartManualLayout, bounds gfxgo.Rect) (gfxgo.Rect, bool) {
	if !ml.has || ml.w <= 0 || ml.h <= 0 || bounds.Width() <= 4 || bounds.Height() <= 4 {
		return gfxgo.Rect{}, false
	}
	x := clamp01(ml.x)
	y := clamp01(ml.y)
	w := clamp01(ml.w)
	h := clamp01(ml.h)
	if x+w > 1 {
		w = 1 - x
	}
	if y+h > 1 {
		h = 1 - y
	}
	r := gfxgo.RectXYWH(
		bounds.Min.X+bounds.Width()*x,
		bounds.Min.Y+bounds.Height()*y,
		bounds.Width()*w,
		bounds.Height()*h,
	)
	if r.Width() <= 4 || r.Height() <= 4 {
		return gfxgo.Rect{}, false
	}
	return r, true
}

// renderChartSpace 将标准DrawingML图表模型完整布局并渲染为SceneElement列表
// 入参: cs 标准图表空间模型, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 图表外框矩形
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartSpace(cs *chartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if cs == nil || len(cs.charts) == 0 {
		return nil
	}
	var out []SceneElement
	defBg := gfxgo.White
	defBorder := rgb8Color(0xD9, 0xD9, 0xD9)
	rad := 0.0
	if cs.roundedCorners {
		rad = 6.0
	}
	chartDrawRectBox(bounds, rad, cs.hasSP, cs.spPr, &defBg, &defBorder, 0.75, theme, clrMap, &out)
	avail := gfxgo.RectXYWH(
		bounds.Min.X+chartOuterPadPt,
		bounds.Min.Y+chartOuterPadPt,
		math.Max(bounds.Width()-2*chartOuterPadPt, 1),
		math.Max(bounds.Height()-2*chartOuterPadPt, 1),
	)
	defTextCol := rgb8Color(0x40, 0x40, 0x40)
	titleText := ""
	if cs.title != nil && strings.TrimSpace(cs.title.text) != "" {
		titleText = strings.TrimSpace(cs.title.text)
	} else if cs.hasAutoTitleDel && !cs.autoTitleDeleted && len(cs.charts) == 1 && len(cs.charts[0].series) == 1 && cs.charts[0].series[0].name != "" {
		titleText = cs.charts[0].series[0].name
	}
	if cs.pivotSource != nil && (!cs.pivotSource.hasShowFieldButtons || cs.pivotSource.showFieldButtons) {
		btnH := 14.0
		btnX := avail.Min.X
		btnY := avail.Min.Y
		lbl := cs.pivotSource.name
		if bang := strings.LastIndexByte(lbl, '!'); bang >= 0 && bang+1 < len(lbl) {
			lbl = lbl[bang+1:]
		}
		if strings.TrimSpace(lbl) == "" {
			lbl = "PivotChart"
		}
		btnText := lbl + " ▾"
		btnW := math.Min(avail.Width()*0.45, math.Max(46.0, float64(len([]rune(btnText)))*6.2+12.0))
		btnRect := gfxgo.RectXYWH(btnX, btnY, btnW, btnH)
		var pb gfxgo.PathBuilder
		pb.AddRoundRect(btnRect, 2.5, 2.5)
		btnPath := pb.Build()
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     btnPath,
				Fill:     SolidScenePaint(rgb8Color(0xEB, 0xEF, 0xF5)),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x9C, 0xA8, 0xB8)), Width: 0.75},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		chartDrawTextAligned(btnText, btnRect.Min.X+5.0, btnRect.Center().Y, "l", "mid", 0, chartFontTriple{latin: "Calibri", ea: "Calibri", cs: "Calibri"}, 7.5, false, false, rgb8Color(0x30, 0x3A, 0x46), fonts, &out)
		avail.Min.Y += btnH + 3.0
	}
	if titleText != "" {
		var localStyle chartTextStyle
		overlay := false
		var titleLayout chartManualLayout
		hasTitleSP := false
		var titleSP dmlShapeProps
		var titleRuns []chartRichRun
		if cs.title != nil {
			localStyle = cs.title.txPr
			overlay = cs.title.overlay
			titleLayout = cs.title.layout
			hasTitleSP = cs.title.hasSP
			titleSP = cs.title.spPr
			titleRuns = cs.title.richRuns
		}
		fam, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, localStyle, chartDefaultTitlePt, true, defTextCol, theme, clrMap)
		if tr, ok := resolveChartManualRect(titleLayout, bounds); ok {
			chartDrawRectBox(tr, 0, hasTitleSP, titleSP, nil, nil, 0, theme, clrMap, &out)
			chartDrawTextAligned(titleText, tr.Center().X, tr.Center().Y, "ctr", "mid", rot, fam, sz, bold, italic, col, fonts, &out)
		} else if titleLayout.has && (titleLayout.hasX || titleLayout.hasY) {
			tx := bounds.Min.X + bounds.Width()*clamp01(titleLayout.x)
			ty := bounds.Min.Y + bounds.Height()*clamp01(titleLayout.y)
			chartDrawTextAligned(titleText, tx, ty, "l", "top", rot, fam, sz, bold, italic, col, fonts, &out)
		} else if len(titleRuns) > 1 && rot == 0 && !strings.Contains(titleText, "\n") {
			totalW := 0.0
			maxSz := sz
			type runSpan struct {
				text   string
				fam    chartFontTriple
				sz     float64
				bold   bool
				italic bool
				col    gfxgo.Color
				w      float64
			}
			spans := make([]runSpan, 0, len(titleRuns))
			for _, rr := range titleRuns {
				if rr.text == "" || rr.text == "\n" {
					continue
				}
				rf, rsz, rb, ri, rc, _ := chartResolveTextStyle(mergeChartTextStyle(cs.txPr, localStyle), rr.style, sz, bold, col, theme, clrMap)
				rw := fonts.measureText(rf.latin, rb, ri, rsz, rr.text)
				if rw <= 0 {
					rw = float64(len([]rune(rr.text))) * rsz * 0.6
				}
				if rsz > maxSz {
					maxSz = rsz
				}
				spans = append(spans, runSpan{text: rr.text, fam: rf, sz: rsz, bold: rb, italic: ri, col: rc, w: rw})
				totalW += rw
			}
			titleH := maxSz*1.25 + 6.0
			curX := avail.Center().X - totalW*0.5
			midY := avail.Min.Y + titleH*0.5
			for _, sp := range spans {
				chartDrawTextAligned(sp.text, curX, midY, "l", "mid", 0, sp.fam, sp.sz, sp.bold, sp.italic, sp.col, fonts, &out)
				curX += sp.w
			}
			if !overlay {
				avail.Min.Y += titleH + 2.0
			}
		} else {
			lineCnt := float64(strings.Count(titleText, "\n") + 1)
			titleH := lineCnt*sz*1.25 + 6.0
			chartDrawTextAligned(titleText, avail.Center().X, avail.Min.Y+titleH*0.5, "ctr", "mid", rot, fam, sz, bold, italic, col, fonts, &out)
			if !overlay {
				avail.Min.Y += titleH + 2.0
			}
		}
	}
	if cs.legend != nil {
		entries := collectChartLegendEntries(cs, theme, clrMap)
		if len(entries) > 0 {
			avail = layoutAndDrawChartLegend(cs.legend, cs.txPr, entries, bounds, avail, theme, clrMap, fonts, &out)
		}
	}
	if avail.Width() <= 8 || avail.Height() <= 8 {
		return out
	}
	plotAvail := avail
	if mr, ok := resolveChartManualRect(cs.plotLayout, bounds); ok {
		plotAvail = mr
	}
	firstKind := cs.charts[0].kind
	switch firstKind {
	case "pieChart", "pie3DChart", "doughnutChart", "ofPieChart":
		renderPieFamilyChart(cs, &cs.charts[0], theme, clrMap, fonts, plotAvail, &out)
		return out
	case "radarChart":
		renderRadarChart(cs, &cs.charts[0], theme, clrMap, fonts, plotAvail, &out)
		return out
	case "surfaceChart", "surface3DChart":
		renderSurfaceChart(cs, &cs.charts[0], theme, clrMap, fonts, plotAvail, &out)
		return out
	}
	renderCartesianCharts(cs, theme, clrMap, fonts, bounds, avail, &out)
	return out
}

// collectChartLegendEntries 收集标准图表全部系列或单系列饼图分片及曲面图高度色带的图例条目
// 入参: cs 标准图表空间模型, theme 文档主题数据, clrMap 颜色映射表
// 返回: []chartLegendEntry 图例条目切片
func collectChartLegendEntries(cs *chartSpace, theme *themeData, clrMap map[string]string) []chartLegendEntry {
	var rawEntries []chartLegendEntry
	if len(cs.charts) == 1 {
		pl := &cs.charts[0]
		if pl.kind == "surfaceChart" || pl.kind == "surface3DChart" {
			_, _, edges, colors := chartSurfaceBands(cs, pl, theme, clrMap)
			numFmt := ""
			for _, ax := range cs.axes {
				if ax.kind == "valAx" && ax.numFmt != "" {
					numFmt = ax.numFmt
					break
				}
			}
			for i := 0; i < len(colors) && i+1 < len(edges); i++ {
				lbl := formatChartNumberWithDate1904(edges[i], numFmt, cs.date1904) + "-" + formatChartNumberWithDate1904(edges[i+1], numFmt, cs.date1904)
				rawEntries = append(rawEntries, chartLegendEntry{label: lbl, color: colors[i]})
			}
		} else {
			isPie := pl.kind == "pieChart" || pl.kind == "pie3DChart" || pl.kind == "doughnutChart" || pl.kind == "ofPieChart"
			if isPie && len(pl.series) > 0 {
				ser := &pl.series[0]
				n := len(ser.vals)
				if len(ser.cats) > n {
					n = len(ser.cats)
				}
				for i := 0; i < n; i++ {
					lbl := strconv.Itoa(i + 1)
					if i < len(ser.cats) && ser.cats[i] != "" {
						lbl = ser.cats[i]
					}
					col := chartPaletteColorStyled(i, cs.colorStyle, theme, clrMap, cs.styleID)
					if dp, ok := ser.dPts[i]; ok && dp.hasSP {
						if c, has := chartResolveFillColor(true, dp.spPr, col, theme, clrMap); has {
							col = c
						}
					}
					rawEntries = append(rawEntries, chartLegendEntry{label: lbl, color: col})
				}
			}
		}
	}
	if len(rawEntries) == 0 {
		globalIdx := 0
		for pi := range cs.charts {
			pl := &cs.charts[pi]
			isLine := pl.kind == "lineChart" || pl.kind == "line3DChart" || pl.kind == "scatterChart" || (pl.kind == "radarChart" && pl.radarStyle != "filled")
			for si := range pl.series {
				ser := &pl.series[si]
				col := chartPaletteColorStyled(globalIdx, cs.colorStyle, theme, clrMap, cs.styleID)
				if isLine {
					if st := chartResolveStroke(ser.hasSP, ser.spPr, col, 1.5, theme, clrMap); st != nil && st.Paint.Kind == ScenePaintSolid {
						col = st.Paint.Color
					}
				} else if c, has := chartResolveFillColor(ser.hasSP, ser.spPr, col, theme, clrMap); has {
					col = c
				}
				lbl := ser.name
				if lbl == "" {
					lbl = fmt.Sprintf("Series %d", globalIdx+1)
				}
				mkSym := ""
				if isLine {
					if ser.marker != nil {
						mkSym = ser.marker.symbol
					} else if pl.markerDefault || pl.kind == "scatterChart" {
						mkSym = chartAutoMarkers[globalIdx%len(chartAutoMarkers)]
					}
				}
				rawEntries = append(rawEntries, chartLegendEntry{label: lbl, color: col, isLine: isLine, markerSymbol: mkSym})
				globalIdx++
			}
		}
	}
	if cs.legend == nil || len(cs.legend.entryCfgs) == 0 {
		return rawEntries
	}
	entries := make([]chartLegendEntry, 0, len(rawEntries))
	for i, e := range rawEntries {
		if cfg, ok := cs.legend.entryCfgs[i]; ok && cfg != nil {
			if cfg.deleted {
				continue
			}
			if cfg.hasTxPr {
				e.hasTxPr = true
				e.txPr = cfg.txPr
			}
		}
		entries = append(entries, e)
	}
	return entries
}

// layoutAndDrawChartLegend 按手动布局或t/b/l/r/tr五方位排版并绘制图例，同时返回扣减图例占位后的剩余矩形
// 入参: lg 图例配置指针, baseTx 继承文本样式, entries 图例条目切片, chartBounds 图表外框矩形, avail 当前剩余可用区域, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
// 返回: gfxgo.Rect 扣减图例占位后的剩余可用矩形
func layoutAndDrawChartLegend(lg *chartLegend, baseTx chartTextStyle, entries []chartLegendEntry, chartBounds, avail gfxgo.Rect, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) gfxgo.Rect {
	if lg == nil || len(entries) == 0 {
		return avail
	}
	fam, sz, bold, italic, col, _ := chartResolveTextStyle(baseTx, lg.txPr, chartDefaultLegendPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
	swatchW := 10.0
	itemGapX := 10.0
	itemH := sz * 1.45
	pad := 4.0
	type itemStyle struct {
		fam    chartFontTriple
		sz     float64
		bold   bool
		italic bool
		col    gfxgo.Color
	}
	styles := make([]itemStyle, len(entries))
	widths := make([]float64, len(entries))
	maxItemW := 0.0
	for i, e := range entries {
		st := itemStyle{fam: fam, sz: sz, bold: bold, italic: italic, col: col}
		if e.hasTxPr {
			ef, esz, eb, ei, ec, _ := chartResolveTextStyle(lg.txPr, e.txPr, sz, bold, col, theme, clrMap)
			st = itemStyle{fam: ef, sz: esz, bold: eb, italic: ei, col: ec}
			if esz*1.45 > itemH {
				itemH = esz * 1.45
			}
		}
		styles[i] = st
		w := swatchW + 4.0 + chartMeasureLine(fonts, st.fam, st.bold, st.italic, st.sz, e.label)
		widths[i] = w
		if w > maxItemW {
			maxItemW = w
		}
	}
	drawHorizontal := func(lgRect gfxgo.Rect) {
		chartDrawRectBox(lgRect, 0, lg.hasSP, lg.spPr, nil, nil, 0, theme, clrMap, out)
		maxW := math.Max(lgRect.Width()-2*pad, 20)
		type rowSpan struct {
			start int
			end   int
			width float64
		}
		var rSpans []rowSpan
		rs := rowSpan{start: 0}
		for i, w := range widths {
			if i > rs.start && rs.width+itemGapX+w > maxW {
				rs.end = i
				rSpans = append(rSpans, rs)
				rs = rowSpan{start: i, width: w}
			} else if i > rs.start {
				rs.width += itemGapX + w
			} else {
				rs.width = w
			}
		}
		rs.end = len(widths)
		rSpans = append(rSpans, rs)
		for ri, sp := range rSpans {
			ry := lgRect.Min.Y + pad + float64(ri)*itemH + itemH*0.5
			if ry > lgRect.Max.Y {
				break
			}
			rx := lgRect.Min.X + math.Max(pad, (lgRect.Width()-sp.width)*0.5)
			for i := sp.start; i < sp.end; i++ {
				st := styles[i]
				drawChartLegendSwatch(entries[i], rx, ry, swatchW, out)
				chartDrawTextAligned(entries[i].label, rx+swatchW+4.0, ry, "l", "mid", 0, st.fam, st.sz, st.bold, st.italic, st.col, fonts, out)
				rx += widths[i] + itemGapX
			}
		}
	}
	drawVertical := func(lgRect gfxgo.Rect) {
		chartDrawRectBox(lgRect, 0, lg.hasSP, lg.spPr, nil, nil, 0, theme, clrMap, out)
		for i, e := range entries {
			ry := lgRect.Min.Y + pad + float64(i)*itemH + itemH*0.5
			if ry > lgRect.Max.Y {
				break
			}
			rx := lgRect.Min.X + pad
			st := styles[i]
			drawChartLegendSwatch(e, rx, ry, swatchW, out)
			chartDrawTextAligned(e.label, rx+swatchW+4.0, ry, "l", "mid", 0, st.fam, st.sz, st.bold, st.italic, st.col, fonts, out)
		}
	}
	if mr, ok := resolveChartManualRect(lg.layout, chartBounds); ok {
		if mr.Width() >= mr.Height()*1.4 {
			drawHorizontal(mr)
		} else {
			drawVertical(mr)
		}
		return avail
	}
	if lg.layout.has && (lg.layout.hasX || lg.layout.hasY) {
		mx := chartBounds.Min.X + chartBounds.Width()*clamp01(lg.layout.x)
		my := chartBounds.Min.Y + chartBounds.Height()*clamp01(lg.layout.y)
		mw := math.Min(maxItemW+2*pad+4.0, math.Max(chartBounds.Max.X-mx, 20))
		mh := math.Min(float64(len(entries))*itemH+2*pad, math.Max(chartBounds.Max.Y-my, itemH))
		drawVertical(gfxgo.RectXYWH(mx, my, mw, mh))
		return avail
	}
	pos := lg.pos
	if pos == "" {
		pos = "r"
	}
	var lgRect gfxgo.Rect
	horizontal := pos == "t" || pos == "b"
	if horizontal {
		maxW := math.Max(avail.Width()-2*pad, 20)
		rows := 1
		curW := 0.0
		for _, w := range widths {
			if curW > 0 && curW+itemGapX+w > maxW {
				rows++
				curW = w
			} else if curW > 0 {
				curW += itemGapX + w
			} else {
				curW = w
			}
		}
		lgH := math.Min(float64(rows)*itemH+2*pad, avail.Height()*0.32)
		if pos == "t" {
			lgRect = gfxgo.RectXYWH(avail.Min.X, avail.Min.Y, avail.Width(), lgH)
			if !lg.overlay {
				avail.Min.Y += lgH + 4.0
			}
		} else {
			lgRect = gfxgo.RectXYWH(avail.Min.X, avail.Max.Y-lgH, avail.Width(), lgH)
			if !lg.overlay {
				avail.Max.Y -= lgH + 4.0
			}
		}
		drawHorizontal(lgRect)
		return avail
	}
	lgW := math.Min(maxItemW+2*pad+4.0, avail.Width()*0.30)
	lgH := math.Min(float64(len(entries))*itemH+2*pad, avail.Height())
	switch pos {
	case "l":
		lgRect = gfxgo.RectXYWH(avail.Min.X, avail.Center().Y-lgH*0.5, lgW, lgH)
		if !lg.overlay {
			avail.Min.X += lgW + 6.0
		}
	case "tr":
		lgRect = gfxgo.RectXYWH(avail.Max.X-lgW, avail.Min.Y, lgW, lgH)
		if !lg.overlay {
			avail.Max.X -= lgW + 6.0
		}
	default:
		lgRect = gfxgo.RectXYWH(avail.Max.X-lgW, avail.Center().Y-lgH*0.5, lgW, lgH)
		if !lg.overlay {
			avail.Max.X -= lgW + 6.0
		}
	}
	drawVertical(lgRect)
	return avail
}

// drawChartLegendSwatch 绘制图例项前置色块或带标记符号的线条示例图标
// 入参: e 图例条目结构, x 左侧起始横坐标, cy 垂直中心纵坐标, w 图标宽度, out 场景元素输出切片指针
func drawChartLegendSwatch(e chartLegendEntry, x, cy, w float64, out *[]SceneElement) {
	if e.isLine {
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(x, cy))
		pb.LineTo(gfxgo.Pt(x+w, cy))
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    pb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(e.color), Width: 1.6, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		if e.markerSymbol != "" && e.markerSymbol != "none" {
			drawChartMarker(e.markerSymbol, gfxgo.Pt(x+w*0.5, cy), 4.0, e.color, gfxgo.White, 0.5, out)
		}
		return
	}
	var pb gfxgo.PathBuilder
	pb.AddRect(gfxgo.RectXYWH(x+1, cy-3.5, math.Max(w-2, 5), 7.0))
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     pb.Build(),
			Fill:     SolidScenePaint(e.color),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
}

// computeNiceAxisScale 使用1/2/2.5/5×10^k规整刻度与对数刻度算法求解坐标轴刻度区间
// 入参: dataMin 数据最小值, dataMax 数据最大值, includeZero 是否强制包含零点, ax 坐标轴配置指针
// 返回: chartAxisScale 求解后的坐标轴刻度结构
func computeNiceAxisScale(dataMin, dataMax float64, includeZero bool, ax *chartAxis) chartAxisScale {
	sc := chartAxisScale{reversed: ax != nil && ax.orientation == "maxMin"}
	if ax != nil && ax.logBase >= 2 && !math.IsNaN(ax.logBase) && !math.IsInf(ax.logBase, 0) {
		base := ax.logBase
		sc.logBase = base
		lo := dataMin
		hi := dataMax
		if !isFiniteFloat(hi) || hi <= 0 {
			hi = 0
		}
		if !isFiniteFloat(lo) || lo <= 0 {
			if hi > 0 && hi < 1.0 {
				lo = hi / base
				if !isFiniteFloat(lo) || lo <= 0 {
					lo = hi
				}
			} else {
				lo = 1.0
			}
		}
		if hi <= lo {
			candHi := lo * base
			if isFiniteFloat(candHi) && candHi > lo {
				hi = candHi
			} else if math.MaxFloat64 > lo {
				hi = math.MaxFloat64
			} else {
				lo = math.MaxFloat64 / base
				hi = math.MaxFloat64
			}
		}
		if ax.hasMin && ax.min > 0 && isFiniteFloat(ax.min) {
			sc.min = ax.min
		} else {
			candMin := math.Pow(base, math.Floor(math.Log(lo)/math.Log(base)))
			if !isFiniteFloat(candMin) || candMin <= 0 {
				candMin = lo
			}
			sc.min = candMin
		}
		if !isFiniteFloat(sc.min) || sc.min <= 0 {
			sc.min = 1.0
		}
		if ax.hasMax && ax.max > sc.min && isFiniteFloat(ax.max) {
			sc.max = ax.max
		} else {
			eMax := math.Ceil(math.Log(hi) / math.Log(base))
			candMax := math.Pow(base, eMax)
			if !isFiniteFloat(candMax) || candMax <= sc.min {
				if isFiniteFloat(hi) && hi > sc.min {
					candMax = hi
				} else if mulMax := sc.min * base; isFiniteFloat(mulMax) && mulMax > sc.min {
					candMax = mulMax
				} else if math.MaxFloat64 > sc.min {
					candMax = math.MaxFloat64
				} else {
					sc.min = math.MaxFloat64 / base
					candMax = math.MaxFloat64
				}
			}
			sc.max = candMax
		}
		expStep := 1.0
		if ax.hasMajorUnit && ax.majorUnit >= 1 && isFiniteFloat(ax.majorUnit) {
			expStep = math.Round(ax.majorUnit)
		}
		for k := 0; k < 64; k++ {
			mul := math.Pow(base, float64(k)*expStep)
			if !isFiniteFloat(mul) {
				break
			}
			tv := sc.min * mul
			if !isFiniteFloat(tv) || tv > sc.max && tv-sc.max > sc.max*1e-9 {
				break
			}
			sc.ticks = append(sc.ticks, tv)
		}
		if len(sc.ticks) < 2 {
			sc.ticks = []float64{sc.min, sc.max}
		}
		return sc
	}
	if !isFiniteFloat(dataMin) {
		dataMin = 0
	}
	if !isFiniteFloat(dataMax) {
		dataMax = 1
	}
	if includeZero {
		if dataMin > 0 {
			dataMin = 0
		}
		if dataMax < 0 {
			dataMax = 0
		}
	}
	if dataMax <= dataMin {
		if dataMin == 0 {
			dataMax = 1
		} else {
			d := math.Abs(dataMin) * 0.2
			loCand, hiCand := dataMin-d, dataMax+d
			if isFiniteFloat(loCand) && isFiniteFloat(hiCand) && hiCand > loCand {
				dataMin, dataMax = loCand, hiCand
			} else if dataMin > 0 {
				dataMin = dataMax * 0.8
			} else {
				dataMax = dataMin * 0.8
			}
		}
	}
	hasAxMin := ax != nil && ax.hasMin && isFiniteFloat(ax.min)
	hasAxMax := ax != nil && ax.hasMax && isFiniteFloat(ax.max)
	if hasAxMin {
		dataMin = ax.min
	}
	if hasAxMax {
		dataMax = ax.max
	}
	if dataMax <= dataMin {
		if cand := dataMin + 1; isFiniteFloat(cand) && cand > dataMin {
			dataMax = cand
		} else {
			dataMin, dataMax = 0, 1
		}
	}
	halfSpan := dataMax*0.5 - dataMin*0.5
	var step float64
	if ax != nil && ax.hasMajorUnit && ax.majorUnit > 0 && isFiniteFloat(ax.majorUnit) {
		step = ax.majorUnit
	} else {
		rawStep := halfSpan * 0.4
		if !isFiniteFloat(rawStep) || rawStep <= 0 {
			rawStep = 1
		}
		mag := math.Pow(10, math.Floor(math.Log10(rawStep)))
		norm := rawStep / mag
		switch {
		case norm <= 1.0:
			step = 1.0 * mag
		case norm <= 2.0:
			step = 2.0 * mag
		case norm <= 2.5:
			step = 2.5 * mag
		case norm <= 5.0:
			step = 5.0 * mag
		default:
			step = 10.0 * mag
		}
	}
	if step <= 1e-12 || !isFiniteFloat(step) {
		step = 1
	}
	minVal := math.Floor(dataMin/step+1e-9) * step
	if !isFiniteFloat(minVal) {
		minVal = dataMin
	}
	maxVal := math.Ceil(dataMax/step-1e-9) * step
	if !isFiniteFloat(maxVal) {
		maxVal = dataMax
	}
	if hasAxMin {
		minVal = ax.min
	}
	if hasAxMax {
		maxVal = ax.max
	}
	if maxVal <= minVal {
		if cand := minVal + step; isFiniteFloat(cand) && cand > minVal {
			maxVal = cand
		} else {
			minVal, maxVal, step = 0, 1, 0.2
		}
	}
	sc.min = minVal
	sc.max = maxVal
	if ax != nil && ax.hasMinorUnit && ax.minorUnit > 0 && isFiniteFloat(ax.minorUnit) {
		sc.minorStep = ax.minorUnit
	} else {
		sc.minorStep = step * 0.5
	}
	valHalfSpan := maxVal*0.5 - minVal*0.5
	cntF := math.Floor(valHalfSpan/(step*0.5)+1e-7) + 1
	var count int
	if !isFiniteFloat(cntF) || cntF > 40 || cntF < 1 {
		step = valHalfSpan / 4.0
		if !isFiniteFloat(step) || step <= 0 {
			step = 1
		}
		if ax == nil || !ax.hasMinorUnit {
			sc.minorStep = step * 0.5
		}
		count = 9
	} else {
		count = int(cntF)
	}
	halfStep := step * 0.5
	for i := 0; i < count; i++ {
		inc := float64(i) * halfStep
		tv := minVal + inc + inc
		if !isFiniteFloat(tv) {
			if i == count-1 {
				tv = maxVal
			} else {
				continue
			}
		}
		if math.Abs(tv) < step*1e-9 {
			tv = 0
		}
		if tv <= maxVal || tv-maxVal <= step*1e-6 {
			if tv > maxVal {
				tv = maxVal
			}
			sc.ticks = append(sc.ticks, tv)
		}
	}
	if len(sc.ticks) == 0 {
		sc.ticks = []float64{minVal, maxVal}
	}
	return sc
}

// mapChartAxisNorm 将数值按线性/对数与反转方向映射到[0,1]归一化位置
// 入参: v 待映射数据值, sc 坐标轴刻度结构
// 返回: float64 归一化坐标比例
func mapChartAxisNorm(v float64, sc chartAxisScale) float64 {
	if !isFiniteFloat(v) || !isFiniteFloat(sc.min) || !isFiniteFloat(sc.max) {
		return 0
	}
	var t float64
	if sc.logBase >= 2 {
		if v <= 0 || sc.min <= 0 || sc.max <= sc.min {
			t = 0
		} else {
			denom := math.Log(sc.max) - math.Log(sc.min)
			if !isFiniteFloat(denom) || math.Abs(denom) <= 1e-12 {
				t = 0
			} else {
				t = (math.Log(v) - math.Log(sc.min)) / denom
			}
		}
	} else {
		span := sc.max - sc.min
		if !isFiniteFloat(span) {
			halfSpan := sc.max*0.5 - sc.min*0.5
			if !isFiniteFloat(halfSpan) || math.Abs(halfSpan) <= 1e-12 {
				t = 0
			} else {
				t = (v*0.5 - sc.min*0.5) / halfSpan
			}
		} else if math.Abs(span) <= 1e-12 {
			t = 0
		} else {
			t = (v - sc.min) / span
		}
	}
	if !isFiniteFloat(t) {
		return 0
	}
	if sc.reversed {
		t = 1.0 - t
	}
	return t
}

// formatChartNumber 按完整Excel数字/日期格式代码格式化数值（默认1900日期系统）
// 入参: v 待格式化数值, numFmt Excel格式代码
// 返回: string 格式化后的展示字符串
func formatChartNumber(v float64, numFmt string) string {
	return formatChartNumberWithDate1904(v, numFmt, false)
}

// formatChartNumberWithDate1904 复用完整Excel数字与日期格式化引擎将图表数值按1900或1904历法格式化为展示文本
// 入参: v 待格式化数值, numFmt Excel格式代码, date1904 是否使用1904日期系统
// 返回: string 格式化后的展示字符串
func formatChartNumberWithDate1904(v float64, numFmt string, date1904 bool) string {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return ""
	}
	if math.Abs(v) < 1e-12 {
		v = 0
	}
	nf := strings.TrimSpace(numFmt)
	if nf == "" || strings.EqualFold(nf, "general") || strings.EqualFold(nf, "G/通用格式") {
		return xlsxFormatGeneralNumber(v)
	}
	res := xlsxFormatNumberFull(v, 0, nf, date1904, nil).text
	if strings.HasSuffix(res, ".") && strings.Contains(nf, ".#") && !strings.Contains(nf, `\.`) && !strings.Contains(nf, `"."`) {
		res = strings.TrimSuffix(res, ".")
	}
	return res
}

// chartCivilToDays 将公历年月日按纯整数儒略日公式转换为相对1970-01-01的天数差
// 入参: year 公历年份, month 公历月份(支持越界自动进退位), day 公历日(支持越界自动进退位)
// 返回: int64 相对1970-01-01的天数差
func chartCivilToDays(year, month, day int) int64 {
	y := int64(year)
	tm := int64(month) - 1
	q := tm / 12
	rem := tm % 12
	if rem < 0 {
		rem += 12
		q--
	}
	y += q
	m := rem + 1
	yy := y
	if m <= 2 {
		yy--
	}
	era := yy / 400
	if yy < 0 && yy%400 != 0 {
		era--
	}
	yoe := yy - era*400
	mp := m
	if mp > 2 {
		mp -= 3
	} else {
		mp += 9
	}
	doy := (153*mp + 2) / 5
	doe := yoe*365 + yoe/4 - yoe/100 + doy
	return era*146097 + doe - 719468 + int64(day) - 1
}

// chartDaysToCivil 将相对1970-01-01的天数差按纯整数公式逆向还原为公历年月日与星期
// 入参: z 相对1970-01-01的天数差
// 返回: int 年, int 月, int 日, time.Weekday 星期
func chartDaysToCivil(z int64) (int, int, int, time.Weekday) {
	zz := z + 719468
	era := zz / 146097
	if zz < 0 && zz%146097 != 0 {
		era--
	}
	doe := zz - era*146097
	yoe := (doe - doe/1460 + doe/36524 - doe/146096) / 365
	y := yoe + era*400
	doy := doe - (365*yoe + yoe/4 - yoe/100)
	mp := (5*doy + 2) / 153
	d := doy - (153*mp+2)/5 + 1
	m := mp + 3
	if mp >= 10 {
		m = mp - 9
	}
	if m <= 2 {
		y++
	}
	wd := (z + 4) % 7
	if wd < 0 {
		wd += 7
	}
	return int(y), int(m), int(d), time.Weekday(wd)
}

// chartExcelSerialToDateTime 将Excel序列日期数值转换为年月日时分秒及星期并兼容1900历史闰年与1904系统
// 入参: serial Excel日期时间序列号, date1904 是否使用1904日期系统
// 返回: int 年, int 月, int 日, int 时, int 分, int 秒, time.Weekday 星期
func chartExcelSerialToDateTime(serial float64, date1904 bool) (int, int, int, int, int, int, time.Weekday) {
	if math.IsNaN(serial) || math.IsInf(serial, 0) {
		serial = 0
	}
	if serial > 1e8 {
		serial = 1e8
	} else if serial < -1e8 {
		serial = -1e8
	}
	days := int64(math.Floor(serial))
	frac := serial - math.Floor(serial)
	totalSec := int(math.Round(frac * 86400.0))
	if totalSec >= 86400 {
		days += int64(totalSec / 86400)
		totalSec %= 86400
	}
	hour := totalSec / 3600
	min := (totalSec % 3600) / 60
	sec := totalSec % 60
	if date1904 {
		y, m, d, wd := chartDaysToCivil(chartCivilToDays(1904, 1, 1) + days)
		return y, m, d, hour, min, sec, wd
	}
	if days == 60 {
		return 1900, 2, 29, hour, min, sec, time.Wednesday
	}
	var z int64
	if days < 60 {
		z = chartCivilToDays(1899, 12, 31) + days
	} else {
		z = chartCivilToDays(1899, 12, 30) + days
	}
	y, m, d, wd := chartDaysToCivil(z)
	return y, m, d, hour, min, sec, wd
}

// chartDateTimeToExcelSerial 将公历年月日按纯日期天数差转换为Excel日期序列号并支持1904系统切换
// 入参: year 公历年份, month 公历月份, day 公历日, date1904 是否使用1904日期系统
// 返回: float64 对应的Excel日期序列号
func chartDateTimeToExcelSerial(year, month, day int, date1904 bool) float64 {
	if !date1904 && year == 1900 && month == 2 && day == 29 {
		return 60
	}
	z := chartCivilToDays(year, month, day)
	if date1904 {
		return float64(z - chartCivilToDays(1904, 1, 1))
	}
	days := z - chartCivilToDays(1899, 12, 30)
	if z < chartCivilToDays(1900, 3, 1) {
		days--
	}
	return float64(days)
}

// chartFormatNumericSection 复用Excel数字格式化内核格式化单个非日期数值格式段
// 入参: v 待格式化数值, autoNeg 负数时是否自动补前置负号, cleaned 清理后的数值格式段
// 返回: string 格式化后的数值字符串
func chartFormatNumericSection(v float64, autoNeg bool, cleaned string) string {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return strconv.FormatFloat(v, 'g', -1, 64)
	}
	res := xlsxFormatNumberSectionLocale(math.Abs(v), cleaned, 0, "").text
	if strings.HasSuffix(res, ".") && strings.Contains(cleaned, ".#") && !strings.Contains(cleaned, `\.`) && !strings.Contains(cleaned, `"."`) {
		res = strings.TrimSuffix(res, ".")
	}
	if autoNeg && v < 0 && res != "" && !strings.HasPrefix(res, "-") {
		return "-" + res
	}
	return res
}

// isChartHorizontalBar 判断子图表是否为水平条形图
// 入参: pl 子图表结构指针
// 返回: bool 是否为水平条形图
func isChartHorizontalBar(pl *chartPlot) bool {
	return (pl.kind == "barChart" || pl.kind == "bar3DChart") && pl.barDir == "bar"
}

// chartPlotCategoryCount 返回子图表全部系列中最大的分类或数据点数量
// 入参: pl 子图表结构指针
// 返回: int 最大分类或数据点数量
func chartPlotCategoryCount(pl *chartPlot) int {
	n := 0
	for i := range pl.series {
		if len(pl.series[i].vals) > n {
			n = len(pl.series[i].vals)
		}
		if len(pl.series[i].cats) > n {
			n = len(pl.series[i].cats)
		}
		if len(pl.series[i].xVals) > n {
			n = len(pl.series[i].xVals)
		}
	}
	return n
}

// chartPlotCategories 提取子图表的分类标签序列并补足缺失项序号
// 入参: pl 子图表结构指针
// 返回: []string 补齐后的分类标签切片
func chartPlotCategories(pl *chartPlot) []string {
	n := chartPlotCategoryCount(pl)
	if n == 0 {
		return nil
	}
	cats := make([]string, n)
	for i := range pl.series {
		for j, c := range pl.series[i].cats {
			if j < n && cats[j] == "" && c != "" {
				cats[j] = c
			}
		}
	}
	for i := range cats {
		if cats[i] == "" {
			cats[i] = strconv.Itoa(i + 1)
		}
	}
	return cats
}

// chartPlotCategoryLevels 提取子图表中首个包含多级分类数据的原始层级数组
// 入参: pl 子图表结构指针
// 返回: [][]string 多级分类标签层级切片，不存在多级分类时返回nil
func chartPlotCategoryLevels(pl *chartPlot) [][]string {
	for i := range pl.series {
		if len(pl.series[i].catLevels) > 1 {
			return pl.series[i].catLevels
		}
	}
	return nil
}

// findPlotAxisPair 按axId绑定关系定位子图表的X轴与Y轴（缺失时自动合成默认轴）
// 入参: cs 图表空间模型指针, pl 子图表结构指针
// 返回: *chartAxis 水平X轴配置指针, *chartAxis 垂直Y轴配置指针
func findPlotAxisPair(cs *chartSpace, pl *chartPlot) (*chartAxis, *chartAxis) {
	isHBar := isChartHorizontalBar(pl)
	isXY := pl.kind == "scatterChart" || pl.kind == "bubbleChart"
	var matched []*chartAxis
	for _, id := range pl.axIDs {
		if ax, ok := cs.axes[id]; ok {
			matched = append(matched, ax)
		}
	}
	if len(matched) == 0 {
		for _, id := range cs.axisOrder {
			matched = append(matched, cs.axes[id])
		}
	}
	var xAx, yAx *chartAxis
	for _, ax := range matched {
		if ax.pos == "b" || ax.pos == "t" {
			if xAx == nil {
				xAx = ax
			}
		} else if ax.pos == "l" || ax.pos == "r" {
			if yAx == nil {
				yAx = ax
			}
		}
	}
	for _, ax := range matched {
		if ax == xAx || ax == yAx {
			continue
		}
		if isXY {
			if xAx == nil {
				xAx = ax
			} else if yAx == nil {
				yAx = ax
			}
		} else if isHBar {
			if ax.kind == "valAx" && xAx == nil {
				xAx = ax
			} else if yAx == nil {
				yAx = ax
			}
		} else {
			if ax.kind == "valAx" && yAx == nil {
				yAx = ax
			} else if xAx == nil {
				xAx = ax
			}
		}
	}
	if xAx == nil {
		if isHBar || isXY {
			xAx = &chartAxis{id: -1, kind: "valAx", pos: "b", orientation: "minMax", crosses: "autoZero", tickLblPos: "nextTo"}
		} else {
			xAx = &chartAxis{id: -1, kind: "catAx", pos: "b", orientation: "minMax", crosses: "autoZero", tickLblPos: "nextTo"}
		}
	}
	if yAx == nil {
		if isHBar {
			yAx = &chartAxis{id: -2, kind: "catAx", pos: "l", orientation: "minMax", crosses: "autoZero", tickLblPos: "nextTo"}
		} else {
			yAx = &chartAxis{id: -2, kind: "valAx", pos: "l", orientation: "minMax", crosses: "autoZero", tickLblPos: "nextTo", hasMajorGrid: true}
		}
	}
	return xAx, yAx
}

// chartAggregateDatePlot 当日期轴显式设置months或years基本时间单位时按同一周期自动聚合多条数据记录并同步映射点样式、数据标签与误差线
// 入参: pl 原始子图表结构指针, ax 日期坐标轴指针, date1904 是否使用1904日期系统
// 返回: *chartPlot 聚合后的子图副本（无需聚合时直接返回原指针）
func chartAggregateDatePlot(pl *chartPlot, ax *chartAxis, date1904 bool) *chartPlot {
	if pl == nil || ax == nil || ax.kind != "dateAx" {
		return pl
	}
	unit := strings.ToLower(strings.TrimSpace(ax.baseTimeUnit))
	if unit != "months" && unit != "years" {
		return pl
	}
	nCat := chartPlotCategoryCount(pl)
	if nCat <= 1 {
		return pl
	}
	type bucketEntry struct {
		ci     int
		serial float64
	}
	type bucket struct {
		key     int64
		serial  float64
		label   string
		entries []bucketEntry
	}
	byKey := make(map[int64]*bucket)
	var list []*bucket
	hasDup := false
	for ci := 0; ci < nCat; ci++ {
		dv, ok := chartSeriesDateSerialAt(nil, pl, ci, date1904)
		if !ok {
			return pl
		}
		y, m, _, _, _, _, _ := chartExcelSerialToDateTime(dv, date1904)
		var key int64
		var bSerial float64
		var bLbl string
		if unit == "years" {
			key = int64(y)
			bSerial = chartDateTimeToExcelSerial(y, 1, 1, date1904)
			bLbl = strconv.Itoa(y)
		} else {
			key = int64(y)*12 + int64(m-1)
			bSerial = chartDateTimeToExcelSerial(y, m, 1, date1904)
			bLbl = fmt.Sprintf("%04d-%02d", y, m)
		}
		b := byKey[key]
		if b == nil {
			b = &bucket{key: key, serial: bSerial, label: bLbl}
			byKey[key] = b
			list = append(list, b)
		} else {
			hasDup = true
		}
		b.entries = append(b.entries, bucketEntry{ci: ci, serial: dv})
	}
	if !hasDup {
		return pl
	}
	sort.Slice(list, func(i, j int) bool { return list[i].key < list[j].key })
	for _, b := range list {
		sort.SliceStable(b.entries, func(i, j int) bool { return b.entries[i].serial < b.entries[j].serial })
	}
	cp := *pl
	cp.series = make([]chartSeries, len(pl.series))
	newCats := make([]string, len(list))
	newCatVals := make([]float64, len(list))
	newCatValid := make([]bool, len(list))
	defaultRep := make([]int, len(list))
	for bi, b := range list {
		newCats[bi] = b.label
		newCatVals[bi] = b.serial
		newCatValid[bi] = true
		defaultRep[bi] = b.entries[0].ci
	}
	remapDataLabels := func(src *chartDataLabels, repIdxs []int) *chartDataLabels {
		if src == nil {
			return nil
		}
		dst := *src
		if len(src.points) > 0 {
			dst.points = make(map[int]*chartDataLabelItem)
			for bi, b := range list {
				var picked *chartDataLabelItem
				if bi < len(repIdxs) {
					if it, ok := src.points[repIdxs[bi]]; ok && it != nil {
						picked = it
					}
				}
				if picked == nil {
					for _, ent := range b.entries {
						if it, ok := src.points[ent.ci]; ok && it != nil {
							picked = it
							break
						}
					}
				}
				if picked != nil {
					itemCopy := *picked
					itemCopy.idx = bi
					dst.points[bi] = &itemCopy
				}
			}
		}
		if len(src.extRangeVals) > 0 {
			vals := make([]string, len(list))
			for bi, b := range list {
				if bi < len(repIdxs) && repIdxs[bi] >= 0 && repIdxs[bi] < len(src.extRangeVals) && src.extRangeVals[repIdxs[bi]] != "" {
					vals[bi] = src.extRangeVals[repIdxs[bi]]
					continue
				}
				for _, ent := range b.entries {
					if ent.ci >= 0 && ent.ci < len(src.extRangeVals) && src.extRangeVals[ent.ci] != "" {
						vals[bi] = src.extRangeVals[ent.ci]
						break
					}
				}
			}
			dst.extRangeVals = vals
		}
		return &dst
	}
	cp.dLbls = remapDataLabels(pl.dLbls, defaultRep)
	isStock := pl.kind == "stockChart"
	volIdx := chartStockVolumeIndex(pl)
	priceStart := 0
	if volIdx == 0 {
		priceStart = 1
	}
	priceCount := len(pl.series) - priceStart
	for si, ser := range pl.series {
		aggMode := "sum"
		if isStock && si != volIdx {
			off := si - priceStart
			if priceCount >= 4 {
				switch off {
				case 0:
					aggMode = "first"
				case 1:
					aggMode = "max"
				case 2:
					aggMode = "min"
				default:
					if off == priceCount-1 {
						aggMode = "last"
					}
				}
			} else if priceCount == 3 {
				switch off {
				case 0:
					aggMode = "max"
				case 1:
					aggMode = "min"
				case 2:
					aggMode = "last"
				}
			} else if priceCount == 2 {
				nm := strings.ToLower(strings.TrimSpace(ser.name))
				if off == 0 {
					if strings.Contains(nm, "open") || strings.Contains(nm, "开") {
						aggMode = "first"
					} else {
						aggMode = "max"
					}
				} else {
					if strings.Contains(nm, "close") || strings.Contains(nm, "收") {
						aggMode = "last"
					} else {
						aggMode = "min"
					}
				}
			}
		}
		ns := ser
		ns.cats = append([]string(nil), newCats...)
		ns.catLevels = nil
		ns.catVals = append([]float64(nil), newCatVals...)
		ns.catValValid = append([]bool(nil), newCatValid...)
		ns.vals = make([]float64, len(list))
		ns.valValid = make([]bool, len(list))
		repIdxs := make([]int, len(list))
		for bi, b := range list {
			aggVal := 0.0
			anyValid := false
			repCI := b.entries[0].ci
			for _, ent := range b.entries {
				ci := ent.ci
				if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
					v := ser.vals[ci]
					if math.IsNaN(v) || math.IsInf(v, 0) {
						continue
					}
					if !anyValid {
						aggVal = v
						repCI = ci
						anyValid = true
						continue
					}
					switch aggMode {
					case "first":
					case "last":
						aggVal = v
						repCI = ci
					case "max":
						if v > aggVal {
							aggVal = v
							repCI = ci
						}
					case "min":
						if v < aggVal {
							aggVal = v
							repCI = ci
						}
					default:
						aggVal += v
					}
				}
			}
			ns.vals[bi] = aggVal
			ns.valValid[bi] = anyValid
			repIdxs[bi] = repCI
		}
		if len(ser.dPts) > 0 {
			newDPts := make(map[int]*chartDataPoint)
			for bi, b := range list {
				var picked *chartDataPoint
				if dp, ok := ser.dPts[repIdxs[bi]]; ok && dp != nil {
					picked = dp
				}
				if picked == nil {
					for _, ent := range b.entries {
						if dp, ok := ser.dPts[ent.ci]; ok && dp != nil {
							picked = dp
							break
						}
					}
				}
				if picked != nil {
					dpCopy := *picked
					dpCopy.idx = bi
					newDPts[bi] = &dpCopy
				}
			}
			ns.dPts = newDPts
		}
		ns.dLbls = remapDataLabels(ser.dLbls, repIdxs)
		if len(ser.extLabelRangeVals) > 0 {
			newExt := make([]string, len(list))
			for bi, b := range list {
				if repIdxs[bi] >= 0 && repIdxs[bi] < len(ser.extLabelRangeVals) && ser.extLabelRangeVals[repIdxs[bi]] != "" {
					newExt[bi] = ser.extLabelRangeVals[repIdxs[bi]]
					continue
				}
				for _, ent := range b.entries {
					if ent.ci >= 0 && ent.ci < len(ser.extLabelRangeVals) && ser.extLabelRangeVals[ent.ci] != "" {
						newExt[bi] = ser.extLabelRangeVals[ent.ci]
						break
					}
				}
			}
			ns.extLabelRangeVals = newExt
		}
		if len(ser.errBars) > 0 {
			ns.errBars = make([]chartErrBars, len(ser.errBars))
			for ei, eb := range ser.errBars {
				ebCopy := eb
				if len(eb.plusVals) > 0 {
					np := make([]float64, len(list))
					for bi, b := range list {
						if aggMode == "sum" {
							sVal := 0.0
							for _, ent := range b.entries {
								if ent.ci >= 0 && ent.ci < len(eb.plusVals) {
									sVal += eb.plusVals[ent.ci]
								}
							}
							np[bi] = sVal
						} else if repIdxs[bi] >= 0 && repIdxs[bi] < len(eb.plusVals) {
							np[bi] = eb.plusVals[repIdxs[bi]]
						}
					}
					ebCopy.plusVals = np
				}
				if len(eb.minusVals) > 0 {
					nm := make([]float64, len(list))
					for bi, b := range list {
						if aggMode == "sum" {
							sVal := 0.0
							for _, ent := range b.entries {
								if ent.ci >= 0 && ent.ci < len(eb.minusVals) {
									sVal += eb.minusVals[ent.ci]
								}
							}
							nm[bi] = sVal
						} else if repIdxs[bi] >= 0 && repIdxs[bi] < len(eb.minusVals) {
							nm[bi] = eb.minusVals[repIdxs[bi]]
						}
					}
					ebCopy.minusVals = nm
				}
				ns.errBars[ei] = ebCopy
			}
		}
		cp.series[si] = ns
	}
	return &cp
}

// chartPushRectClip 向场景元素切片压入指定矩形的矢量裁剪区
// 入参: out 场景元素输出切片指针, r 目标裁剪矩形
func chartPushRectClip(out *[]SceneElement, r gfxgo.Rect) {
	var pb gfxgo.PathBuilder
	pb.AddRect(r)
	*out = append(*out, SceneElement{
		Kind: SceneElementClipPush,
		Clip: &SceneClip{Path: pb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()},
	})
}

// chartPopClip 向场景元素切片弹出最近一次压入的矢量裁剪区
// 入参: out 场景元素输出切片指针
func chartPopClip(out *[]SceneElement) {
	*out = append(*out, SceneElement{Kind: SceneElementClipPop})
}

// chartSafeAxisNorm 将数值按坐标轴刻度映射为未强行夹紧到0至1的真实归一化坐标（仅防护极端无穷值）
// 入参: v 原始数值, sc 坐标轴刻度结构
// 返回: float64 归一化比例坐标
func chartSafeAxisNorm(v float64, sc chartAxisScale) float64 {
	t := mapChartAxisNorm(v, sc)
	if !isFiniteFloat(t) {
		return 0
	}
	if t < -1e4 {
		return -1e4
	}
	if t > 1e4 {
		return 1e4
	}
	return t
}

// chartPointInPlotRect 判断屏幕坐标点是否落在带容差的绘图区域内部
// 入参: p 屏幕坐标点, plotRect 绘图区矩形, pad 边界容差(pt)
// 返回: bool 是否位于绘图区范围内
func chartPointInPlotRect(p gfxgo.Point, plotRect gfxgo.Rect, pad float64) bool {
	return p.X >= plotRect.Min.X-pad && p.X <= plotRect.Max.X+pad && p.Y >= plotRect.Min.Y-pad && p.Y <= plotRect.Max.Y+pad
}

// chartPlotUsesMidCat 判断子图分类点是否应按刻度点对齐(midCat)而非分类区间居中(between)
// 入参: pl 子图结构指针, valAx 对应数值轴指针
// 返回: bool true表示midCat对齐，false表示between居中
func chartPlotUsesMidCat(pl *chartPlot, valAx *chartAxis) bool {
	if pl == nil {
		return false
	}
	if pl.kind == "barChart" || pl.kind == "bar3DChart" {
		return false
	}
	if pl.kind == "areaChart" || pl.kind == "area3DChart" {
		if valAx != nil && strings.EqualFold(valAx.crossBetween, "between") {
			return false
		}
		return true
	}
	if valAx != nil && strings.EqualFold(valAx.crossBetween, "midCat") {
		return true
	}
	return false
}

// chartCrossAxisBaseY 计算垂直垂线(dropLines)落向水平分类轴的屏幕基线纵坐标
// 入参: valAx 数值轴配置指针, valSc 数值轴刻度结构, plotRect 绘图区矩形
// 返回: float64 分类轴基线Y坐标
func chartCrossAxisBaseY(valAx *chartAxis, valSc chartAxisScale, plotRect gfxgo.Rect) float64 {
	if valAx != nil {
		if valAx.hasCrossesAt {
			t := clamp01(mapChartAxisNorm(valAx.crossesAt, valSc))
			return plotRect.Max.Y - plotRect.Height()*t
		}
		if valAx.crosses == "max" {
			return plotRect.Min.Y
		}
		if valAx.crosses == "autoZero" && valSc.min < 0 && valSc.max > 0 {
			t := clamp01(mapChartAxisNorm(0, valSc))
			return plotRect.Max.Y - plotRect.Height()*t
		}
	}
	return plotRect.Max.Y
}

// chartFillHasExplicitAlpha 检查DrawingML填充是否显式指定了透明度修饰
// 入参: f 填充样式结构
// 返回: bool 是否显式配置了透明通道
func chartFillHasExplicitAlpha(f dmlFill) bool {
	for _, m := range f.Color.Mods {
		if m.Kind == dmlModAlpha || m.Kind == dmlModAlphaMod || m.Kind == dmlModAlphaOff {
			return true
		}
	}
	return false
}

// renderCartesianCharts 统一排布并渲染笛卡尔坐标轴组下的二维与三维图表及坐标轴元素
// 入参: cs 图表空间定义, theme 主题数据, clrMap 颜色映射, fonts 字体目录, chartBounds 图表整体边界, avail 绘图可用区域, out 场景元素输出切片指针
func renderCartesianCharts(cs *chartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, chartBounds, avail gfxgo.Rect, out *[]SceneElement) {
	workPlots := make([]*chartPlot, len(cs.charts))
	plotPairs := make([][2]*chartAxis, len(cs.charts))
	axisPlots := make(map[*chartAxis][]*chartPlot)
	var allAxes []*chartAxis
	seenAx := make(map[*chartAxis]bool)
	all3D := len(cs.charts) > 0
	has3D := false
	first3DIdx := -1
	for i := range cs.charts {
		xAx, yAx := findPlotAxisPair(cs, &cs.charts[i])
		plotPairs[i] = [2]*chartAxis{xAx, yAx}
		catAx := xAx
		if isChartHorizontalBar(&cs.charts[i]) {
			catAx = yAx
		}
		wp := chartAggregateDatePlot(&cs.charts[i], catAx, cs.date1904)
		workPlots[i] = wp
		if wp.kind == "bar3DChart" || wp.kind == "line3DChart" || wp.kind == "area3DChart" {
			has3D = true
			if first3DIdx < 0 {
				first3DIdx = i
			}
		} else {
			all3D = false
		}
		axisPlots[xAx] = append(axisPlots[xAx], wp)
		axisPlots[yAx] = append(axisPlots[yAx], wp)
		if !seenAx[xAx] {
			seenAx[xAx] = true
			allAxes = append(allAxes, xAx)
		}
		if !seenAx[yAx] {
			seenAx[yAx] = true
			allAxes = append(allAxes, yAx)
		}
	}
	scales := make(map[*chartAxis]chartAxisScale, len(allAxes))
	for _, ax := range allAxes {
		sc := computeAxisScaleForPlots(ax, axisPlots[ax], cs.date1904)
		if sc.isCategory {
			boundCount := 0
			allMid := true
			for i, wp := range workPlots {
				pCatAx, pValAx := plotPairs[i][0], plotPairs[i][1]
				if isChartHorizontalBar(wp) {
					pCatAx, pValAx = plotPairs[i][1], plotPairs[i][0]
				}
				if pCatAx != ax {
					continue
				}
				boundCount++
				if !chartPlotUsesMidCat(wp, pValAx) {
					allMid = false
				}
			}
			sc.midCat = boundCount > 0 && allMid
		}
		scales[ax] = sc
	}
	leftPad, rightPad, topPad, bottomPad := 6.0, 10.0, 8.0, 6.0
	for _, ax := range allAxes {
		if ax.deleted || ax.tickLblPos == "none" || (ax.pos != "l" && ax.pos != "r") {
			continue
		}
		sc := scales[ax]
		fams, sz, bold, italic, _, rot := chartResolveTextStyle(cs.txPr, ax.txPr, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
		maxLblW, _ := measureAxisTickLabels(ax, sc, fams, sz, bold, italic, rot, 0, fonts)
		titleExtra := 0.0
		if ax.title != nil && strings.TrimSpace(ax.title.text) != "" {
			_, tsz, _, _, _, _ := chartResolveTextStyle(cs.txPr, ax.title.txPr, chartDefaultAxisPt+1, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			titleExtra = tsz*1.35 + 4.0
		}
		if ax.pos == "l" {
			leftPad = math.Max(leftPad, maxLblW+8.0+titleExtra)
		} else {
			rightPad = math.Max(rightPad, maxLblW+8.0+titleExtra)
		}
	}
	if all3D {
		var serAx *chartAxis
		for _, id := range cs.axisOrder {
			if ax := cs.axes[id]; ax != nil && ax.kind == "serAx" {
				serAx = ax
				break
			}
		}
		if serAx == nil || (!serAx.deleted && serAx.tickLblPos != "none") {
			rightPad = math.Max(rightPad, 34.0)
		}
	}
	dTableH := 0.0
	var dtCats []string
	var dtSeries []chartSeries
	var dtColors []gfxgo.Color
	var dtValFmts []string
	if cs.dTable != nil {
		gIdx := 0
		for pi, wp := range workPlots {
			if len(dtCats) == 0 {
				dtCats = chartPlotCategories(wp)
			}
			valAx := plotPairs[pi][1]
			if isChartHorizontalBar(wp) {
				valAx = plotPairs[pi][0]
			}
			valFmt := ""
			if valAx != nil {
				valFmt = valAx.numFmt
			}
			for si := range wp.series {
				ser := wp.series[si]
				col := chartPaletteColorStyled(gIdx, cs.colorStyle, theme, clrMap, cs.styleID)
				if c, has := chartResolveFillColor(ser.hasSP, ser.spPr, col, theme, clrMap); has {
					col = c
				}
				dtSeries = append(dtSeries, ser)
				dtColors = append(dtColors, col)
				dtValFmts = append(dtValFmts, valFmt)
				gIdx++
			}
		}
		if len(dtSeries) > 0 && len(dtCats) > 0 {
			dfams, dsz, dbold, ditalic, _, _ := chartResolveTextStyle(cs.txPr, cs.dTable.txPr, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			rowH := dsz*1.6 + 2.0
			dTableH = float64(len(dtSeries)+1)*rowH + 4.0
			maxSerNameW := 44.0
			for si, ser := range dtSeries {
				nm := ser.name
				if nm == "" {
					nm = fmt.Sprintf("S%d", si+1)
				}
				w := chartMeasureLine(fonts, dfams, dbold, ditalic, dsz, nm) + 12.0
				if cs.dTable.showKeys {
					w += 8.0
				}
				if w > maxSerNameW {
					maxSerNameW = w
				}
			}
			leftPad = math.Max(leftPad, math.Min(maxSerNameW+6.0, avail.Width()*0.32))
		}
	}
	maxSidePad := avail.Width() * 0.35
	if leftPad > maxSidePad {
		leftPad = maxSidePad
	}
	if rightPad > maxSidePad {
		rightPad = maxSidePad
	}
	estPlotW := math.Max(avail.Width()-leftPad-rightPad, 40.0)
	for _, ax := range allAxes {
		if ax.deleted || ax.tickLblPos == "none" || (ax.pos != "t" && ax.pos != "b") {
			continue
		}
		sc := scales[ax]
		fams, sz, bold, italic, _, rot := chartResolveTextStyle(cs.txPr, ax.txPr, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
		_, maxLblH := measureAxisTickLabels(ax, sc, fams, sz, bold, italic, rot, estPlotW, fonts)
		titleExtra := 0.0
		if ax.title != nil && strings.TrimSpace(ax.title.text) != "" {
			_, tsz, _, _, _, _ := chartResolveTextStyle(cs.txPr, ax.title.txPr, chartDefaultAxisPt+1, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			titleExtra = tsz*1.35 + 4.0
		}
		if ax.pos == "t" {
			topPad = math.Max(topPad, maxLblH+8.0+titleExtra)
		} else {
			if cs.dTable != nil && sc.isCategory {
				bottomPad = math.Max(bottomPad, 4.0+titleExtra)
			} else {
				bottomPad = math.Max(bottomPad, maxLblH+8.0+titleExtra)
			}
		}
	}
	maxVertPad := avail.Height() * 0.42
	if topPad > maxVertPad {
		topPad = maxVertPad
	}
	if dTableH > 0 {
		maxDTableH := math.Max(avail.Height()-topPad-28.0, 12.0)
		if dTableH > avail.Height()*0.55 {
			dTableH = avail.Height() * 0.55
		}
		if dTableH > maxDTableH {
			dTableH = maxDTableH
		}
		bottomPad = math.Max(bottomPad, 4.0) + dTableH
		maxAllowedBottom := math.Max(avail.Height()-topPad-22.0, dTableH+4.0)
		if bottomPad > maxAllowedBottom {
			bottomPad = maxAllowedBottom
		}
	} else if bottomPad > maxVertPad {
		bottomPad = maxVertPad
	}
	plotRect := gfxgo.RectXYWH(
		avail.Min.X+leftPad,
		avail.Min.Y+topPad,
		math.Max(avail.Width()-leftPad-rightPad, 20),
		math.Max(avail.Height()-topPad-bottomPad, 20),
	)
	if mr, ok := resolveChartManualRect(cs.plotLayout, chartBounds); ok {
		plotRect = mr
	}
	if cs.dTable != nil && dTableH > 0 {
		maxPlotBottom := avail.Max.Y - dTableH - 2.0
		if plotRect.Max.Y > maxPlotBottom {
			plotRect.Max.Y = math.Max(plotRect.Min.Y+20.0, maxPlotBottom)
		}
	}
	chartDrawRectBox(plotRect, 0, cs.plotHasSP, cs.plotSP, nil, nil, 0, theme, clrMap, out)
	if !all3D {
		for _, ax := range allAxes {
			drawChartAxisGridlines(ax, scales[ax], plotRect, theme, clrMap, out)
		}
	}
	var proj3D chart3DProjector
	if has3D && first3DIdx >= 0 {
		proj3D = newChart3DProjector(cs.view3D, plotRect)
		wallPlot := workPlots[first3DIdx]
		wallIsHBar := wallPlot.kind == "bar3DChart" && isChartHorizontalBar(wallPlot)
		wallValSc := scales[plotPairs[first3DIdx][1]]
		if wallIsHBar {
			wallValSc = scales[plotPairs[first3DIdx][0]]
		}
		proj3D.drawWallsForAxis(cs, wallValSc, wallIsHBar, theme, clrMap, out)
	}
	seriesOffset := 0
	type drawPass struct {
		plotIdx      int
		seriesOffset int
		order        int
	}
	var passes []drawPass
	for i, wp := range workPlots {
		ord := 1
		switch wp.kind {
		case "areaChart", "area3DChart":
			ord = 0
		case "barChart", "bar3DChart":
			ord = 1
		case "lineChart", "line3DChart", "stockChart":
			ord = 2
		case "scatterChart", "bubbleChart":
			ord = 3
		}
		passes = append(passes, drawPass{plotIdx: i, seriesOffset: seriesOffset, order: ord})
		seriesOffset += len(wp.series)
	}
	sort.SliceStable(passes, func(i, j int) bool { return passes[i].order < passes[j].order })
	type barGroupKey struct {
		catAx  *chartAxis
		isHBar bool
	}
	barGroupTotals := make(map[barGroupKey]int)
	barGroupPlots := make(map[barGroupKey]int)
	barSlots := make([]chartBarGroupSlot, len(workPlots))
	for _, ps := range passes {
		pl := workPlots[ps.plotIdx]
		if pl.kind != "barChart" && pl.kind != "bar3DChart" {
			continue
		}
		isHBar := isChartHorizontalBar(pl)
		catAx := plotPairs[ps.plotIdx][0]
		if isHBar {
			catAx = plotPairs[ps.plotIdx][1]
		}
		key := barGroupKey{catAx: catAx, isHBar: isHBar}
		own := len(pl.series)
		if pl.grouping == "stacked" || pl.grouping == "percentStacked" {
			own = 1
		}
		barSlots[ps.plotIdx].slotOffset = barGroupTotals[key]
		barGroupTotals[key] += own
		barGroupPlots[key]++
	}
	for _, ps := range passes {
		pl := workPlots[ps.plotIdx]
		if pl.kind != "barChart" && pl.kind != "bar3DChart" {
			continue
		}
		isHBar := isChartHorizontalBar(pl)
		catAx := plotPairs[ps.plotIdx][0]
		if isHBar {
			catAx = plotPairs[ps.plotIdx][1]
		}
		key := barGroupKey{catAx: catAx, isHBar: isHBar}
		if barGroupPlots[key] > 1 {
			barSlots[ps.plotIdx].totalSlots = barGroupTotals[key]
		}
	}
	labelPlacer := &chartLabelPlacer{bounds: chartBounds}
	var labelOut []SceneElement
	hasDepthSeries3D := false
	for _, ps := range passes {
		pl := workPlots[ps.plotIdx]
		xAx, yAx := plotPairs[ps.plotIdx][0], plotPairs[ps.plotIdx][1]
		xSc, ySc := scales[xAx], scales[yAx]
		switch pl.kind {
		case "barChart":
			chartPushRectClip(out, plotRect)
			renderBarPlot(cs, pl, ps.seriesOffset, barSlots[ps.plotIdx], xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out, &labelOut)
			chartPopClip(out)
		case "bar3DChart":
			if pl.grouping == "standard" {
				hasDepthSeries3D = true
			}
			renderBar3DPlotEx(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, false, false, theme, clrMap, fonts, out)
		case "areaChart":
			chartPushRectClip(out, plotRect)
			renderAreaPlot(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out, &labelOut)
			chartPopClip(out)
		case "area3DChart":
			if pl.grouping != "stacked" && pl.grouping != "percentStacked" {
				hasDepthSeries3D = true
			}
			renderArea3DPlotEx(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, false, false, theme, clrMap, fonts, out)
		case "lineChart", "stockChart":
			chartPushRectClip(out, plotRect)
			renderLinePlot(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out, &labelOut)
			chartPopClip(out)
		case "line3DChart":
			hasDepthSeries3D = true
			renderLine3DPlotEx(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, false, false, theme, clrMap, fonts, out)
		case "scatterChart", "bubbleChart":
			chartPushRectClip(out, plotRect)
			renderScatterBubblePlot(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out, &labelOut)
			chartPopClip(out)
		}
	}
	if all3D && first3DIdx >= 0 {
		wp0 := workPlots[first3DIdx]
		xAx0, yAx0 := plotPairs[first3DIdx][0], plotPairs[first3DIdx][1]
		isH0 := wp0.kind == "bar3DChart" && isChartHorizontalBar(wp0)
		drawChart3DAxisLabels(cs, proj3D, wp0, xAx0, yAx0, scales[xAx0], scales[yAx0], isH0, hasDepthSeries3D, theme, clrMap, fonts, out)
	}
	if !all3D {
		for _, ax := range allAxes {
			drawChartAxis(cs, ax, scales, plotRect, theme, clrMap, fonts, out)
		}
	}
	if len(labelOut) > 0 {
		*out = append(*out, labelOut...)
	}
	if cs.dTable != nil && dTableH > 0 {
		dtTop := math.Max(plotRect.Max.Y+2.0, avail.Max.Y-dTableH)
		dtRect := gfxgo.RectXYWH(plotRect.Min.X, dtTop, plotRect.Width(), math.Max(avail.Max.Y-dtTop, 10.0))
		drawChartDataTable(cs, cs.dTable, dtCats, dtSeries, dtColors, dtValFmts, dtRect, leftPad, theme, clrMap, fonts, out)
	}
}

// parseChartDateSerial 尝试将日期字符串或Excel日期序列文本解析为Excel序列数值
// 入参: raw 原始日期文本或数值字符串, date1904 是否使用1904日期系统
// 返回: float64 Excel日期序列号, bool 是否解析成功
func parseChartDateSerial(raw string, date1904 bool) (float64, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return 0, false
	}
	if fv, err := strconv.ParseFloat(s, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
		return fv, true
	}
	if strings.Contains(s, "年") && strings.Contains(s, "月") {
		norm := strings.ReplaceAll(s, "年", "-")
		norm = strings.ReplaceAll(norm, "月", "-")
		norm = strings.ReplaceAll(norm, "日", "")
		norm = strings.TrimSuffix(norm, "-")
		if t, err := time.Parse("2006-1-2", norm); err == nil {
			return chartDateTimeToExcelSerial(t.Year(), int(t.Month()), t.Day(), date1904), true
		}
		if t, err := time.Parse("2006-1", norm); err == nil {
			return chartDateTimeToExcelSerial(t.Year(), int(t.Month()), 1, date1904), true
		}
	}
	layouts := []string{
		"2006-01-02",
		"2006-1-2",
		"2006/01/02",
		"2006/1/2",
		"2006-01-02 15:04:05",
		"2006/01/02 15:04:05",
		"01/02/2006",
		"1/2/2006",
		"2006-01",
		"2006/01",
		"Jan 2, 2006",
		"2-Jan-2006",
		"02-Jan-2006",
	}
	for _, ly := range layouts {
		if t, err := time.Parse(ly, s); err == nil {
			ser := chartDateTimeToExcelSerial(t.Year(), int(t.Month()), t.Day(), date1904)
			frac := float64(t.Hour()*3600+t.Minute()*60+t.Second()) / 86400.0
			return ser + frac, true
		}
	}
	return 0, false
}

// chartSeriesDateSerialAt 获取系列或所在子图指定索引处的真实日期序列数值
// 入参: ser 优先查询的系列指针, pl 回退查询的子图指针, ci 分类数据点索引, date1904 是否使用1904日期系统
// 返回: float64 日期序列数值, bool 是否存在有效日期
func chartSeriesDateSerialAt(ser *chartSeries, pl *chartPlot, ci int, date1904 bool) (float64, bool) {
	if ser != nil {
		if ci < len(ser.catVals) && (ci >= len(ser.catValValid) || ser.catValValid[ci]) {
			return ser.catVals[ci], true
		}
		if ci < len(ser.cats) && ser.cats[ci] != "" {
			if dv, ok := parseChartDateSerial(ser.cats[ci], date1904); ok {
				return dv, true
			}
		}
	}
	if pl != nil {
		for si := range pl.series {
			s := &pl.series[si]
			if ci < len(s.catVals) && (ci >= len(s.catValValid) || s.catValValid[ci]) {
				return s.catVals[ci], true
			}
			if ci < len(s.cats) && s.cats[ci] != "" {
				if dv, ok := parseChartDateSerial(s.cats[ci], date1904); ok {
					return dv, true
				}
			}
		}
	}
	return 0, false
}

// computeDateAxisScale 针对c:dateAx按真实时间跨度与天/月/年基单位计算线性日期刻度
// 入参: ax 日期坐标轴配置指针, plots 绑定该轴的子图表切片, date1904 是否使用1904日期系统
// 返回: chartAxisScale 计算出的日期轴刻度, bool 是否成功按日期刻度求解
func computeDateAxisScale(ax *chartAxis, plots []*chartPlot, date1904 bool) (chartAxisScale, bool) {
	dMin := math.Inf(1)
	dMax := math.Inf(-1)
	count := 0
	var fallbackFmt string
	for _, pl := range plots {
		nCat := chartPlotCategoryCount(pl)
		for si := range pl.series {
			if fallbackFmt == "" && pl.series[si].catNumFmt != "" {
				fallbackFmt = pl.series[si].catNumFmt
			}
		}
		for ci := 0; ci < nCat; ci++ {
			if dv, ok := chartSeriesDateSerialAt(nil, pl, ci, date1904); ok {
				if dv < dMin {
					dMin = dv
				}
				if dv > dMax {
					dMax = dv
				}
				count++
			}
		}
	}
	hasAxMin := ax.hasMin && !math.IsNaN(ax.min) && !math.IsInf(ax.min, 0)
	hasAxMax := ax.hasMax && !math.IsNaN(ax.max) && !math.IsInf(ax.max, 0)
	if count == 0 && !(hasAxMin && hasAxMax) {
		return chartAxisScale{}, false
	}
	if count == 0 {
		dMin, dMax = ax.min, ax.max
	}
	if hasAxMin {
		dMin = ax.min
	}
	if hasAxMax {
		dMax = ax.max
	}
	if math.IsNaN(dMin) || math.IsInf(dMin, 0) || math.IsNaN(dMax) || math.IsInf(dMax, 0) {
		return chartAxisScale{}, false
	}
	if dMax <= dMin {
		dMin -= 1
		dMax += 1
	}
	unit := strings.ToLower(strings.TrimSpace(ax.majorTimeUnit))
	if unit == "" {
		unit = strings.ToLower(strings.TrimSpace(ax.baseTimeUnit))
	}
	spanDays := dMax - dMin
	if math.IsNaN(spanDays) || math.IsInf(spanDays, 0) {
		return chartAxisScale{}, false
	}
	if unit == "" {
		switch {
		case spanDays > 730:
			unit = "years"
		case spanDays > 90:
			unit = "months"
		default:
			unit = "days"
		}
	}
	dateFmt := strings.TrimSpace(ax.numFmt)
	if dateFmt == "" || strings.EqualFold(dateFmt, "general") {
		if fallbackFmt != "" && !strings.EqualFold(fallbackFmt, "general") {
			dateFmt = fallbackFmt
		} else {
			switch unit {
			case "years":
				dateFmt = "yyyy"
			case "months":
				dateFmt = "yyyy-mm"
			default:
				dateFmt = "yyyy-mm-dd"
			}
		}
	}
	sc := chartAxisScale{
		min:          dMin,
		max:          dMax,
		reversed:     ax.orientation == "maxMin",
		isCategory:   false,
		isDate:       true,
		date1904:     date1904,
		baseTimeUnit: unit,
		dateFmt:      dateFmt,
	}
	hasMajor := ax.hasMajorUnit && ax.majorUnit >= 1 && !math.IsNaN(ax.majorUnit) && !math.IsInf(ax.majorUnit, 0)
	hasMinor := ax.hasMinorUnit && ax.minorUnit >= 1 && !math.IsNaN(ax.minorUnit) && !math.IsInf(ax.minorUnit, 0)
	mUnit := strings.ToLower(strings.TrimSpace(ax.minorTimeUnit))
	appendMinorMonths := func(startY, startM, stepMM int) {
		if stepMM < 1 {
			stepMM = 1
		}
		cy, cm := startY, startM
		prev := math.Inf(-1)
		for iter := 0; len(sc.minorTicks) < 96 && iter < 128; iter++ {
			sv := chartDateTimeToExcelSerial(cy, cm, 1, date1904)
			if sv > sc.max+1e-6 || sv <= prev {
				break
			}
			prev = sv
			if sv > sc.min+1e-6 && sv < sc.max-1e-6 {
				sc.minorTicks = append(sc.minorTicks, sv)
			}
			tot := (cm - 1) + stepMM
			cy += tot / 12
			cm = tot%12 + 1
		}
	}
	appendMinorYears := func(startY, endY, stepMY int) {
		if stepMY < 1 {
			stepMY = 1
		}
		prev := math.Inf(-1)
		for y, iter := startY, 0; y <= endY && len(sc.minorTicks) < 96 && iter < 128; iter++ {
			sv := chartDateTimeToExcelSerial(y, 1, 1, date1904)
			if sv <= prev {
				break
			}
			prev = sv
			if sv > sc.min+1e-6 && sv < sc.max-1e-6 {
				sc.minorTicks = append(sc.minorTicks, sv)
			}
			if y > endY-stepMY {
				break
			}
			y += stepMY
		}
	}
	appendMinorDays := func(stepMD float64) {
		if stepMD < 1 {
			stepMD = 1
		}
		for tv, iter := sc.min+stepMD, 0; tv < sc.max-1e-6 && len(sc.minorTicks) < 96 && iter < 128; iter++ {
			sc.minorTicks = append(sc.minorTicks, tv)
			nextTV := tv + stepMD
			if nextTV <= tv {
				break
			}
			tv = nextTV
		}
	}
	switch unit {
	case "years":
		y0, _, _, _, _, _, _ := chartExcelSerialToDateTime(dMin, date1904)
		y1, m1, d1, _, _, _, _ := chartExcelSerialToDateTime(dMax, date1904)
		if !hasAxMin {
			sc.min = chartDateTimeToExcelSerial(y0, 1, 1, date1904)
		}
		if !hasAxMax && (m1 > 1 || d1 > 1) {
			y1++
			sc.max = chartDateTimeToExcelSerial(y1, 1, 1, date1904)
		}
		spanY := y1 - y0
		stepY := 1
		if hasMajor {
			if ax.majorUnit > float64(max(spanY, 100000)) {
				stepY = max(spanY+1, 1)
			} else {
				stepY = int(math.Round(ax.majorUnit))
			}
		} else if spanY > 8 {
			stepY = int(math.Ceil(float64(spanY) / 6.0))
		}
		if stepY < 1 {
			stepY = 1
		}
		prevSV := math.Inf(-1)
		for y, iter := y0, 0; y <= y1 && len(sc.ticks) < 32 && iter < 64; iter++ {
			sv := chartDateTimeToExcelSerial(y, 1, 1, date1904)
			if sv <= prevSV {
				break
			}
			prevSV = sv
			if sv >= sc.min-1e-6 && sv <= sc.max+1e-6 {
				sc.ticks = append(sc.ticks, sv)
			}
			if y > y1-stepY {
				break
			}
			y += stepY
		}
		effMUnit := mUnit
		if effMUnit == "" {
			if stepY > 1 {
				effMUnit = "years"
			} else {
				effMUnit = "months"
			}
		}
		switch effMUnit {
		case "days":
			stepMD := math.Max(1, math.Round(float64(stepY)*365.0/4.0))
			if hasMinor {
				stepMD = math.Round(ax.minorUnit)
			}
			sc.minorStep = stepMD
			appendMinorDays(stepMD)
		case "years":
			stepMY := max(1, stepY/2)
			if hasMinor {
				stepMY = max(1, int(math.Round(ax.minorUnit)))
			}
			sc.minorStep = float64(stepMY) * 365.0
			appendMinorYears(y0, y1, stepMY)
		default:
			stepMM := 3
			if stepY > 1 {
				stepMM = 6
			}
			if hasMinor {
				stepMM = max(1, int(math.Round(ax.minorUnit)))
			}
			sc.minorStep = float64(stepMM) * 30.0
			appendMinorMonths(y0, 1, stepMM)
		}
	case "months":
		y0, m0, _, _, _, _, _ := chartExcelSerialToDateTime(dMin, date1904)
		y1, m1, d1, _, _, _, _ := chartExcelSerialToDateTime(dMax, date1904)
		if !hasAxMin {
			sc.min = chartDateTimeToExcelSerial(y0, m0, 1, date1904)
		}
		endY, endM := y1, m1
		if !hasAxMax && d1 > 1 {
			endM++
			if endM > 12 {
				endM = 1
				endY++
			}
			sc.max = chartDateTimeToExcelSerial(endY, endM, 1, date1904)
		}
		totalM := (endY-y0)*12 + (endM - m0)
		stepM := 1
		if hasMajor {
			maxStepM := max(totalM+1, 120000)
			if ax.majorUnit > float64(maxStepM) {
				stepM = maxStepM
			} else {
				stepM = int(math.Round(ax.majorUnit))
			}
		} else {
			for _, cand := range []int{1, 2, 3, 6, 12, 24} {
				if totalM/cand <= 8 {
					stepM = cand
					break
				}
				stepM = cand
			}
			if totalM/stepM > 16 {
				stepM = int(math.Ceil(float64(totalM) / 8.0))
			}
		}
		if stepM < 1 {
			stepM = 1
		}
		cy, cm := y0, m0
		prevSV := math.Inf(-1)
		for iter := 0; len(sc.ticks) < 32 && iter < 64; iter++ {
			sv := chartDateTimeToExcelSerial(cy, cm, 1, date1904)
			if sv > sc.max+1e-6 || sv <= prevSV {
				break
			}
			prevSV = sv
			if sv >= sc.min-1e-6 {
				sc.ticks = append(sc.ticks, sv)
			}
			totalMonths := (cm - 1) + stepM
			cy += totalMonths / 12
			cm = totalMonths%12 + 1
		}
		effMUnit := mUnit
		if effMUnit == "" {
			if stepM > 1 {
				effMUnit = "months"
			} else {
				effMUnit = "days"
			}
		}
		switch effMUnit {
		case "years":
			stepMY := 1
			if hasMinor {
				stepMY = max(1, int(math.Round(ax.minorUnit)))
			}
			sc.minorStep = float64(stepMY) * 365.0
			appendMinorYears(y0, endY, stepMY)
		case "months":
			stepMM := max(1, stepM/2)
			if hasMinor {
				stepMM = max(1, int(math.Round(ax.minorUnit)))
			}
			sc.minorStep = float64(stepMM) * 30.0
			appendMinorMonths(y0, m0, stepMM)
		default:
			stepMD := 15.0
			if hasMinor {
				stepMD = math.Max(1, math.Round(ax.minorUnit))
			}
			sc.minorStep = stepMD
			appendMinorDays(stepMD)
		}
	default:
		stepD := 1.0
		if hasMajor {
			stepD = math.Round(ax.majorUnit)
		} else {
			for _, cand := range []float64{1, 2, 5, 7, 10, 14, 15, 30, 60, 90, 180, 365} {
				if spanDays/cand <= 8 {
					stepD = cand
					break
				}
				stepD = cand
			}
			if spanDays/stepD > 16 {
				stepD = math.Ceil(spanDays / 8.0)
			}
		}
		if stepD < 1 || math.IsNaN(stepD) || math.IsInf(stepD, 0) {
			stepD = math.Max(1, math.Ceil(spanDays/8.0))
		}
		if hasMinor {
			sc.minorStep = math.Max(1, math.Round(ax.minorUnit))
		} else {
			sc.minorStep = math.Max(1, math.Floor(stepD*0.5))
		}
		if mUnit == "months" {
			y0, m0, _, _, _, _, _ := chartExcelSerialToDateTime(sc.min, date1904)
			stepMM := 1
			if hasMinor {
				stepMM = max(1, int(math.Round(ax.minorUnit)))
			}
			sc.minorStep = float64(stepMM) * 30.0
			appendMinorMonths(y0, m0, stepMM)
		} else if mUnit == "years" {
			y0, _, _, _, _, _, _ := chartExcelSerialToDateTime(sc.min, date1904)
			y1, _, _, _, _, _, _ := chartExcelSerialToDateTime(sc.max, date1904)
			stepMY := 1
			if hasMinor {
				stepMY = max(1, int(math.Round(ax.minorUnit)))
			}
			sc.minorStep = float64(stepMY) * 365.0
			appendMinorYears(y0, y1, stepMY)
		}
		for tv, iter := sc.min, 0; tv <= sc.max+1e-6 && len(sc.ticks) < 32 && iter < 64; iter++ {
			sc.ticks = append(sc.ticks, tv)
			nextTV := tv + stepD
			if nextTV <= tv {
				break
			}
			tv = nextTV
		}
		if len(sc.ticks) > 0 && sc.max-sc.ticks[len(sc.ticks)-1] > stepD*0.35 && len(sc.ticks) < 32 {
			sc.ticks = append(sc.ticks, sc.max)
		}
	}
	if len(sc.ticks) < 2 {
		sc.ticks = []float64{sc.min, sc.max}
	}
	return sc, true
}

// chartCategoryPointNorm 计算分类轴或真日期轴上第ci个数据点的归一化坐标
// 入参: ser 当前系列指针, pl 所属子图指针, ci 数据点索引, nCat 总分类数, sc 坐标轴刻度结构, isArea 是否按面积图边界对齐
// 返回: float64 归一化坐标比例
func chartCategoryPointNorm(ser *chartSeries, pl *chartPlot, ci, nCat int, sc chartAxisScale, isArea bool) float64 {
	if sc.isDate {
		if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, sc.date1904); ok {
			return chartSafeAxisNorm(dv, sc)
		}
	}
	if nCat <= 0 {
		return 0.5
	}
	var t float64
	if isArea {
		if nCat <= 1 {
			t = 0.5
		} else {
			t = float64(ci) / float64(nCat-1)
		}
	} else {
		t = (float64(ci) + 0.5) / float64(nCat)
	}
	if sc.reversed {
		t = 1.0 - t
	}
	return t
}

// chartStockVolumeIndex 判断股价图是否包含成交量(Volume)子序列并返回其索引(-1表示无成交量)
// 入参: pl 子图表结构指针
// 返回: int 成交量序列索引，不含成交量返回-1
func chartStockVolumeIndex(pl *chartPlot) int {
	if pl == nil || pl.kind != "stockChart" {
		return -1
	}
	if len(pl.series) >= 5 {
		return 0
	}
	if len(pl.series) == 4 && pl.upDownBars == nil {
		nm := strings.ToLower(strings.TrimSpace(pl.series[0].name))
		if strings.Contains(nm, "vol") || strings.Contains(nm, "成交") || strings.Contains(nm, "量") {
			return 0
		}
		max0, maxRest := 0.0, 0.0
		for _, v := range pl.series[0].vals {
			if math.Abs(v) > max0 {
				max0 = math.Abs(v)
			}
		}
		for si := 1; si < 4; si++ {
			for _, v := range pl.series[si].vals {
				if math.Abs(v) > maxRest {
					maxRest = math.Abs(v)
				}
			}
		}
		if maxRest > 0 && max0 > maxRest*5.0 {
			return 0
		}
	}
	return -1
}

// chartAxisDispUnitDivisorAndLabel 计算坐标轴显示单位的缩放除数与展示标签文本
// 入参: ax 坐标轴配置指针
// 返回: float64 缩放除数(默认为1), string 显示单位标题文本
func chartAxisDispUnitDivisorAndLabel(ax *chartAxis) (float64, string) {
	if ax == nil {
		return 1.0, ""
	}
	if ax.custDispUnit > 0 {
		lbl := formatChartNumber(ax.custDispUnit, "#,##0")
		if ax.dispUnitTitle != nil && strings.TrimSpace(ax.dispUnitTitle.text) != "" {
			lbl = strings.TrimSpace(ax.dispUnitTitle.text)
		}
		if ax.hasShowDispUnitLbl && !ax.showDispUnitLbl {
			lbl = ""
		}
		return ax.custDispUnit, lbl
	}
	div := 1.0
	lbl := ""
	switch strings.TrimSpace(ax.dispUnit) {
	case "hundreds":
		div, lbl = 1e2, "Hundreds"
	case "thousands":
		div, lbl = 1e3, "Thousands"
	case "tenThousands":
		div, lbl = 1e4, "10,000s"
	case "hundredThousands":
		div, lbl = 1e5, "100,000s"
	case "millions":
		div, lbl = 1e6, "Millions"
	case "tenMillions":
		div, lbl = 1e7, "10 Millions"
	case "hundredMillions":
		div, lbl = 1e8, "100 Millions"
	case "billions":
		div, lbl = 1e9, "Billions"
	case "trillions":
		div, lbl = 1e12, "Trillions"
	default:
		return 1.0, ""
	}
	if ax.dispUnitTitle != nil && strings.TrimSpace(ax.dispUnitTitle.text) != "" {
		lbl = strings.TrimSpace(ax.dispUnitTitle.text)
	}
	if ax.hasShowDispUnitLbl && !ax.showDispUnitLbl {
		lbl = ""
	}
	return div, lbl
}

// computeAxisScaleForPlots 统计绑定到该坐标轴的全部子图数据极值并求解坐标轴尺度
// 入参: ax 坐标轴配置指针, plots 绑定该轴的子图表切片, date1904 是否使用1904日期系统
// 返回: chartAxisScale 求解后的坐标轴刻度结构
func computeAxisScaleForPlots(ax *chartAxis, plots []*chartPlot, date1904 bool) chartAxisScale {
	if ax.kind == "dateAx" && len(plots) > 0 && plots[0].kind != "scatterChart" && plots[0].kind != "bubbleChart" {
		if sc, ok := computeDateAxisScale(ax, plots, date1904); ok {
			return sc
		}
	}
	if ax.kind == "catAx" || ax.kind == "serAx" || (ax.kind == "dateAx" && len(plots) > 0 && plots[0].kind != "scatterChart" && plots[0].kind != "bubbleChart") {
		var cats []string
		var catLevels [][]string
		for _, pl := range plots {
			c := chartPlotCategories(pl)
			if len(c) > len(cats) {
				cats = c
			}
			if len(catLevels) == 0 {
				if lv := chartPlotCategoryLevels(pl); len(lv) > 1 {
					catLevels = lv
				}
			}
		}
		if len(cats) == 0 {
			cats = []string{"1"}
		}
		return chartAxisScale{
			min:        0,
			max:        float64(len(cats)),
			reversed:   ax.orientation == "maxMin",
			isCategory: true,
			categories: cats,
			catLevels:  catLevels,
		}
	}
	dMin := math.Inf(1)
	dMax := math.Inf(-1)
	includeZero := false
	isPercent := false
	isLog := ax != nil && ax.logBase >= 2 && !math.IsNaN(ax.logBase) && !math.IsInf(ax.logBase, 0)
	recordVal := func(v float64) {
		if math.IsNaN(v) || math.IsInf(v, 0) {
			return
		}
		if isLog && v <= 0 {
			return
		}
		if v < dMin {
			dMin = v
		}
		if v > dMax {
			dMax = v
		}
	}
	for _, pl := range plots {
		isXY := pl.kind == "scatterChart" || pl.kind == "bubbleChart"
		isXAxis := ax.pos == "b" || ax.pos == "t"
		isHBar := isChartHorizontalBar(pl)
		if isXY && isXAxis {
			for si := range pl.series {
				ser := &pl.series[si]
				for i, v := range ser.xVals {
					if i < len(ser.xValid) && !ser.xValid[i] {
						continue
					}
					if i < len(ser.valValid) && !ser.valValid[i] {
						continue
					}
					recordVal(v)
				}
				for _, eb := range ser.errBars {
					if eb.dir != "x" {
						continue
					}
					plus, minus := computeChartErrValues(ser, eb)
					for i, v := range ser.xVals {
						if i < len(ser.xValid) && !ser.xValid[i] {
							continue
						}
						if i < len(ser.valValid) && !ser.valValid[i] {
							continue
						}
						if eb.barType != "minus" && i < len(plus) {
							recordVal(v + plus[i])
						}
						if eb.barType != "plus" && i < len(minus) {
							recordVal(v - minus[i])
						}
					}
				}
			}
			continue
		}
		if pl.kind == "barChart" || pl.kind == "bar3DChart" || pl.kind == "areaChart" || pl.kind == "area3DChart" {
			includeZero = true
		}
		if pl.grouping == "percentStacked" {
			isPercent = true
			if isLog {
				nCat := chartPlotCategoryCount(pl)
				for ci := 0; ci < nCat; ci++ {
					tot := 0.0
					for si := range pl.series {
						if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
							v := pl.series[si].vals[ci]
							if !math.IsNaN(v) && !math.IsInf(v, 0) {
								tot += math.Abs(v)
							}
						}
					}
					if tot > 0 {
						acc := 0.0
						for si := range pl.series {
							if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
								v := pl.series[si].vals[ci]
								if !math.IsNaN(v) && !math.IsInf(v, 0) {
									acc += v / tot
									recordVal(acc)
								}
							}
						}
					}
				}
			} else {
				hasNeg := false
				for si := range pl.series {
					for i, v := range pl.series[si].vals {
						if i < len(pl.series[si].valValid) && !pl.series[si].valValid[i] {
							continue
						}
						if !math.IsNaN(v) && !math.IsInf(v, 0) && v < 0 {
							hasNeg = true
						}
					}
				}
				if hasNeg {
					dMin = math.Min(dMin, -1.0)
				} else {
					dMin = math.Min(dMin, 0.0)
				}
				dMax = math.Max(dMax, 1.0)
			}
			continue
		}
		if pl.grouping == "stacked" {
			nCat := chartPlotCategoryCount(pl)
			posBase := make([]float64, nCat)
			negBase := make([]float64, nCat)
			for si := range pl.series {
				ser := &pl.series[si]
				serBase := make([]float64, nCat)
				serValid := make([]bool, nCat)
				for ci := 0; ci < nCat; ci++ {
					if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
						v := ser.vals[ci]
						if math.IsNaN(v) || math.IsInf(v, 0) {
							continue
						}
						if v >= 0 {
							posBase[ci] += v
							serBase[ci] = posBase[ci]
						} else {
							negBase[ci] += v
							serBase[ci] = negBase[ci]
						}
						serValid[ci] = true
						recordVal(serBase[ci])
					}
				}
				for _, eb := range ser.errBars {
					if isHBar || (eb.dir == "y" && !isXAxis) || (eb.dir == "x" && isXAxis) {
						plus, minus := computeChartErrValues(ser, eb)
						for ci := 0; ci < nCat; ci++ {
							if !serValid[ci] {
								continue
							}
							if eb.barType != "minus" && ci < len(plus) {
								recordVal(serBase[ci] + plus[ci])
							}
							if eb.barType != "plus" && ci < len(minus) {
								recordVal(serBase[ci] - minus[ci])
							}
						}
					}
				}
			}
			if !isLog {
				for ci := 0; ci < nCat; ci++ {
					recordVal(posBase[ci])
					recordVal(negBase[ci])
				}
			}
			continue
		}
		volIdx := chartStockVolumeIndex(pl)
		for si := range pl.series {
			if si == volIdx {
				continue
			}
			ser := &pl.series[si]
			for i, v := range ser.vals {
				if i < len(ser.valValid) && !ser.valValid[i] {
					continue
				}
				if isXY && i < len(ser.xValid) && !ser.xValid[i] {
					continue
				}
				recordVal(v)
			}
			for _, eb := range ser.errBars {
				if isHBar || (eb.dir == "y" && !isXAxis) || (eb.dir == "x" && isXAxis) {
					plus, minus := computeChartErrValues(ser, eb)
					for i, v := range ser.vals {
						if i < len(ser.valValid) && !ser.valValid[i] {
							continue
						}
						if isXY && i < len(ser.xValid) && !ser.xValid[i] {
							continue
						}
						if eb.barType != "minus" && i < len(plus) {
							recordVal(v + plus[i])
						}
						if eb.barType != "plus" && i < len(minus) {
							recordVal(v - minus[i])
						}
					}
				}
			}
		}
	}
	if math.IsInf(dMin, 1) || math.IsInf(dMax, -1) {
		if isLog {
			dMin, dMax = 1, ax.logBase
		} else {
			dMin, dMax = 0, 1
		}
	}
	if isPercent && !ax.hasMax {
		if dMax > 1 {
			dMax = 1
		}
	}
	sc := computeNiceAxisScale(dMin, dMax, includeZero, ax)
	sc.date1904 = date1904
	return sc
}

// planCategoryAxisLabels 根据真实字宽、槽宽与tickLblSkip规划水平分类轴标签的自动换行、45/90度倾斜与步进抽稀策略
// 入参: ax 坐标轴配置指针, sc 坐标轴刻度结构, plotW 绘图区水平宽度(pt), fams 三槽字体族名, sz 字号(pt), bold 是否加粗, italic 是否斜体, userRot 用户显式旋转角(度), fonts 字体目录
// 返回: float64 生效旋转角度(度), []string 规划后的标签文本切片, int 标签抽稀步长
func planCategoryAxisLabels(ax *chartAxis, sc chartAxisScale, plotW float64, fams chartFontTriple, sz float64, bold, italic bool, userRot float64, fonts *fontCatalog) (float64, []string, int) {
	n := len(sc.categories)
	if n == 0 {
		return userRot, nil, 1
	}
	stepIdx := 1
	if ax.tickLblSkip > 1 {
		stepIdx = ax.tickLblSkip
	}
	labels := make([]string, n)
	copy(labels, sc.categories)
	if plotW <= 10 || n <= 1 {
		return userRot, labels, stepIdx
	}
	slotW := plotW / float64(n) * float64(stepIdx)
	if userRot != 0 {
		rad := math.Abs(userRot) * math.Pi / 180.0
		effMinGap := sz * 1.15
		if ax.tickLblSkip <= 0 && math.Sin(rad) > 0.25 && slotW*math.Sin(rad) < effMinGap {
			stepIdx = int(math.Ceil(effMinGap / math.Max((plotW/float64(n))*math.Sin(rad), 1.0)))
		}
		return userRot, labels, stepIdx
	}
	maxW := 0.0
	for i := 0; i < n; i += stepIdx {
		w := chartMeasureLine(fonts, fams, bold, italic, sz, labels[i])
		if w > maxW {
			maxW = w
		}
	}
	if maxW <= slotW-2.0 {
		return 0, labels, stepIdx
	}
	if slotW >= sz*2.2 {
		wrapped := make([]string, n)
		copy(wrapped, labels)
		allWrapOK := true
		for i := 0; i < n; i += stepIdx {
			wl, ok := chartWrapCategoryLabel(labels[i], slotW-3.0, 2, fams, bold, italic, sz, fonts)
			if !ok {
				allWrapOK = false
				break
			}
			wrapped[i] = wl
		}
		if allWrapOK {
			return 0, wrapped, stepIdx
		}
	}
	if slotW*0.7071 >= sz*1.05 {
		return -45.0, labels, stepIdx
	}
	if ax.tickLblSkip <= 0 && slotW < sz*1.05 {
		stepIdx = int(math.Ceil((sz * 1.15) / math.Max(plotW/float64(n), 1.0)))
	}
	return -90.0, labels, stepIdx
}

// measureAxisTickLabels 估算坐标轴全部刻度标签经自动折行或旋转后的最大占据宽度与高度
// 入参: ax 坐标轴配置指针, sc 坐标轴刻度结构, fams 三槽字体族名, sz 字号(pt), bold 是否加粗, italic 是否斜体, rotDeg 旋转角度(度), estPlotW 预估水平绘图区宽度(pt), fonts 字体目录
// 返回: float64 最大标签宽度, float64 最大标签高度
func measureAxisTickLabels(ax *chartAxis, sc chartAxisScale, fams chartFontTriple, sz float64, bold, italic bool, rotDeg float64, estPlotW float64, fonts *fontCatalog) (float64, float64) {
	if sc.isCategory && len(sc.catLevels) > 1 {
		lvlH := sz*1.45 + 4.0
		if ax.pos == "b" || ax.pos == "t" {
			maxW := 0.0
			for _, lv := range sc.catLevels {
				for _, s := range lv {
					w := chartMeasureLine(fonts, fams, bold, italic, sz, strings.TrimSpace(s))
					if w > maxW {
						maxW = w
					}
				}
			}
			return maxW, float64(len(sc.catLevels))*lvlH + 4.0
		}
		totalW := 0.0
		for _, lv := range sc.catLevels {
			lw := 0.0
			for _, s := range lv {
				w := chartMeasureLine(fonts, fams, bold, italic, sz, strings.TrimSpace(s))
				if w > lw {
					lw = w
				}
			}
			totalW += lw + 8.0
		}
		return totalW, sz * 1.25
	}
	maxW, maxH := 0.0, sz*1.25
	effRot := rotDeg
	var catLabels []string
	stepIdx := 1
	if sc.isCategory {
		if (ax.pos == "b" || ax.pos == "t") && estPlotW > 10 {
			effRot, catLabels, stepIdx = planCategoryAxisLabels(ax, sc, estPlotW, fams, sz, bold, italic, rotDeg, fonts)
		} else {
			catLabels = sc.categories
		}
	}
	rad := math.Abs(effRot) * math.Pi / 180.0
	cosA, sinA := math.Cos(rad), math.Sin(rad)
	measureOne := func(lbl string) {
		w, h := chartMeasureTextBox(fonts, fams, bold, italic, sz, lbl)
		if h <= 0 {
			h = sz * 1.25
		}
		rw := w*cosA + h*sinA
		rh := w*sinA + h*cosA
		if rw > maxW {
			maxW = rw
		}
		if rh > maxH {
			maxH = rh
		}
	}
	if sc.isCategory {
		for i := 0; i < len(catLabels); i += stepIdx {
			measureOne(catLabels[i])
		}
		return maxW, maxH
	}
	fmtCode := ax.numFmt
	if sc.isDate && sc.dateFmt != "" {
		fmtCode = sc.dateFmt
	}
	dispDiv, dispLbl := chartAxisDispUnitDivisorAndLabel(ax)
	for _, tv := range sc.ticks {
		measureOne(formatChartNumberWithDate1904(tv/dispDiv, fmtCode, sc.date1904))
	}
	if dispLbl != "" {
		dw, dh := chartMeasureTextBox(fonts, fams, false, false, sz*0.92, dispLbl)
		if ax.pos == "l" || ax.pos == "r" {
			maxW = math.Max(maxW, dw)
		} else {
			maxH += dh + 2.0
		}
	}
	return maxW, maxH
}

// drawChartAxisGridlines 绘制单个坐标轴的主网格线与次网格线（含对数次网格线细分）
// 入参: ax 坐标轴配置指针, sc 坐标轴刻度结构, plotRect 绘图区矩形, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func drawChartAxisGridlines(ax *chartAxis, sc chartAxisScale, plotRect gfxgo.Rect, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	if ax == nil || (!ax.hasMajorGrid && !ax.hasMinorGrid) {
		return
	}
	isHorizontalAx := ax.pos == "b" || ax.pos == "t"
	defMajorCol := rgb8Color(0xD9, 0xD9, 0xD9)
	defMinorCol := rgb8Color(0xEE, 0xEE, 0xEE)
	if ax.hasMajorGrid {
		st := chartResolveStroke(ax.majorGridSP.Stroke.HasLine, ax.majorGridSP, defMajorCol, chartDefaultGridWidth, theme, clrMap)
		if st != nil {
			var pb gfxgo.PathBuilder
			if sc.isCategory {
				n := len(sc.categories)
				if sc.midCat {
					for i := 0; i < n; i++ {
						t := 0.5
						if n > 1 {
							t = float64(i) / float64(n-1)
						}
						if sc.reversed {
							t = 1.0 - t
						}
						if isHorizontalAx {
							x := plotRect.Min.X + plotRect.Width()*t
							pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
							pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
						} else {
							y := plotRect.Max.Y - plotRect.Height()*t
							pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
							pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
						}
					}
				} else {
					for i := 0; i <= n; i++ {
						t := float64(i) / float64(n)
						if sc.reversed {
							t = 1.0 - t
						}
						if isHorizontalAx {
							x := plotRect.Min.X + plotRect.Width()*t
							pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
							pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
						} else {
							y := plotRect.Max.Y - plotRect.Height()*t
							pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
							pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
						}
					}
				}
			} else {
				for _, tv := range sc.ticks {
					if !isFiniteFloat(tv) {
						continue
					}
					t := mapChartAxisNorm(tv, sc)
					if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
						continue
					}
					if isHorizontalAx {
						x := plotRect.Min.X + plotRect.Width()*t
						pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
						pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
					} else {
						y := plotRect.Max.Y - plotRect.Height()*t
						pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
						pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
					}
				}
			}
			if gp := pb.Build(); !gp.Empty() {
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: gp, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
	}
	if ax.hasMinorGrid && !sc.isCategory {
		st := chartResolveStroke(ax.minorGridSP.Stroke.HasLine, ax.minorGridSP, defMinorCol, 0.35, theme, clrMap)
		if st != nil {
			var pb gfxgo.PathBuilder
			if sc.logBase >= 2 && sc.min > 0 && sc.max > sc.min {
				base := sc.logBase
				eStart := math.Floor(math.Log(sc.min) / math.Log(base))
				eEnd := math.Ceil(math.Log(sc.max) / math.Log(base))
				subMax := int(math.Round(base))
				for e := eStart; e <= eEnd && e-eStart < 32; e += 1.0 {
					decade := math.Pow(base, e)
					if subMax >= 3 {
						limit := subMax
						if limit > 12 {
							limit = 12
						}
						for m := 2; m < limit; m++ {
							t := mapChartAxisNorm(decade*float64(m), sc)
							if t <= 1e-6 || t >= 1-1e-6 {
								continue
							}
							if isHorizontalAx {
								x := plotRect.Min.X + plotRect.Width()*t
								pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
								pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
							} else {
								y := plotRect.Max.Y - plotRect.Height()*t
								pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
								pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
							}
						}
					} else {
						t := mapChartAxisNorm(decade*(1.0+(base-1.0)*0.5), sc)
						if t > 1e-6 && t < 1-1e-6 {
							if isHorizontalAx {
								x := plotRect.Min.X + plotRect.Width()*t
								pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
								pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
							} else {
								y := plotRect.Max.Y - plotRect.Height()*t
								pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
								pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
							}
						}
					}
				}
			} else if len(sc.minorTicks) > 0 {
				for _, tv := range sc.minorTicks {
					if !isFiniteFloat(tv) {
						continue
					}
					t := mapChartAxisNorm(tv, sc)
					if !isFiniteFloat(t) || t <= 1e-6 || t >= 1-1e-6 {
						continue
					}
					if isHorizontalAx {
						x := plotRect.Min.X + plotRect.Width()*t
						pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
						pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
					} else {
						y := plotRect.Max.Y - plotRect.Height()*t
						pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
						pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
					}
				}
			} else if isFiniteFloat(sc.minorStep) && sc.minorStep > 0 && isFiniteFloat(sc.min) && isFiniteFloat(sc.max) {
				stepsF := math.Floor((sc.max*0.5 - sc.min*0.5) / (sc.minorStep * 0.5))
				steps := 0
				if isFiniteFloat(stepsF) && stepsF > 1 {
					if stepsF > 100 {
						steps = 100
					} else {
						steps = int(stepsF)
					}
				}
				halfStep := sc.minorStep * 0.5
				for i := 1; i < steps; i++ {
					inc := float64(i) * halfStep
					tv := sc.min + inc + inc
					if !isFiniteFloat(tv) {
						continue
					}
					t := mapChartAxisNorm(tv, sc)
					if !isFiniteFloat(t) || t <= 0 || t >= 1 {
						continue
					}
					if isHorizontalAx {
						x := plotRect.Min.X + plotRect.Width()*t
						pb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
						pb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
					} else {
						y := plotRect.Max.Y - plotRect.Height()*t
						pb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
						pb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
					}
				}
			}
			if gp := pb.Build(); !gp.Empty() {
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: gp, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
	}
}

// drawChartAxis 绘制单个坐标轴线、主次刻度线、刻度标签与轴标题
// 入参: cs 图表空间模型指针, ax 坐标轴配置指针, scales 全图坐标轴刻度映射表, plotRect 绘图区矩形, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartAxis(cs *chartSpace, ax *chartAxis, scales map[*chartAxis]chartAxisScale, plotRect gfxgo.Rect, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	if ax == nil || ax.deleted {
		return
	}
	sc := scales[ax]
	defAxisCol := rgb8Color(0x89, 0x89, 0x89)
	axStroke := chartResolveStroke(ax.hasSP, ax.spPr, defAxisCol, chartDefaultAxisWidth, theme, clrMap)
	linePos := 0.0
	isHoriz := ax.pos == "b" || ax.pos == "t"
	switch ax.pos {
	case "b":
		linePos = plotRect.Max.Y
	case "t":
		linePos = plotRect.Min.Y
	case "l":
		linePos = plotRect.Min.X
	case "r":
		linePos = plotRect.Max.X
	}
	if crossAx, ok := cs.axes[ax.crossAx]; ok {
		if crossSc, okSc := scales[crossAx]; okSc && !crossSc.isCategory {
			if crossAx.hasCrossesAt {
				t := clamp01(mapChartAxisNorm(crossAx.crossesAt, crossSc))
				if isHoriz {
					linePos = plotRect.Max.Y - plotRect.Height()*t
				} else {
					linePos = plotRect.Min.X + plotRect.Width()*t
				}
			} else if crossAx.crosses == "autoZero" && crossSc.min < 0 && crossSc.max > 0 {
				t := clamp01(mapChartAxisNorm(0, crossSc))
				if isHoriz {
					linePos = plotRect.Max.Y - plotRect.Height()*t
				} else {
					linePos = plotRect.Min.X + plotRect.Width()*t
				}
			} else if crossAx.crosses == "max" {
				if isHoriz {
					linePos = plotRect.Min.Y
				} else {
					linePos = plotRect.Max.X
				}
			}
		}
	}
	if axStroke != nil {
		var pb gfxgo.PathBuilder
		if isHoriz {
			pb.MoveTo(gfxgo.Pt(plotRect.Min.X, linePos))
			pb.LineTo(gfxgo.Pt(plotRect.Max.X, linePos))
		} else {
			pb.MoveTo(gfxgo.Pt(linePos, plotRect.Min.Y))
			pb.LineTo(gfxgo.Pt(linePos, plotRect.Max.Y))
		}
		tickLen := 3.5
		addTick := func(coord float64, mark string, tl float64) {
			if mark == "" || mark == "none" {
				return
			}
			d0, d1 := 0.0, 0.0
			switch mark {
			case "out":
				if ax.pos == "b" || ax.pos == "r" {
					d1 = tl
				} else {
					d0 = -tl
				}
			case "in":
				if ax.pos == "b" || ax.pos == "r" {
					d0 = -tl
				} else {
					d1 = tl
				}
			case "cross":
				d0 = -tl * 0.6
				d1 = tl * 0.6
			}
			if isHoriz {
				pb.MoveTo(gfxgo.Pt(coord, linePos+d0))
				pb.LineTo(gfxgo.Pt(coord, linePos+d1))
			} else {
				pb.MoveTo(gfxgo.Pt(linePos+d0, coord))
				pb.LineTo(gfxgo.Pt(linePos+d1, coord))
			}
		}
		if sc.isCategory {
			n := len(sc.categories)
			markStep := 1
			if ax.tickMarkSkip > 1 {
				markStep = ax.tickMarkSkip
			}
			if sc.midCat {
				for i := 0; i < n; i += markStep {
					t := 0.5
					if n > 1 {
						t = float64(i) / float64(n-1)
					}
					if sc.reversed {
						t = 1.0 - t
					}
					if isHoriz {
						addTick(plotRect.Min.X+plotRect.Width()*t, ax.majorTickMark, tickLen)
					} else {
						addTick(plotRect.Max.Y-plotRect.Height()*t, ax.majorTickMark, tickLen)
					}
				}
			} else {
				for i := 0; i <= n; i += markStep {
					t := float64(i) / float64(n)
					if sc.reversed {
						t = 1.0 - t
					}
					if isHoriz {
						addTick(plotRect.Min.X+plotRect.Width()*t, ax.majorTickMark, tickLen)
					} else {
						addTick(plotRect.Max.Y-plotRect.Height()*t, ax.majorTickMark, tickLen)
					}
				}
				if markStep > 1 && n%markStep != 0 {
					t := 1.0
					if sc.reversed {
						t = 0.0
					}
					if isHoriz {
						addTick(plotRect.Min.X+plotRect.Width()*t, ax.majorTickMark, tickLen)
					} else {
						addTick(plotRect.Max.Y-plotRect.Height()*t, ax.majorTickMark, tickLen)
					}
				}
			}
		} else {
			for _, tv := range sc.ticks {
				if !isFiniteFloat(tv) {
					continue
				}
				t := mapChartAxisNorm(tv, sc)
				if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
					continue
				}
				if isHoriz {
					addTick(plotRect.Min.X+plotRect.Width()*t, ax.majorTickMark, tickLen)
				} else {
					addTick(plotRect.Max.Y-plotRect.Height()*t, ax.majorTickMark, tickLen)
				}
			}
			if ax.minorTickMark != "" && ax.minorTickMark != "none" {
				if sc.logBase >= 2 && sc.min > 0 && sc.max > sc.min {
					base := sc.logBase
					eStart := math.Floor(math.Log(sc.min) / math.Log(base))
					eEnd := math.Ceil(math.Log(sc.max) / math.Log(base))
					subMax := int(math.Round(base))
					for e := eStart; e <= eEnd && e-eStart < 32; e += 1.0 {
						decade := math.Pow(base, e)
						for m := 2; m < subMax && m < 12; m++ {
							t := mapChartAxisNorm(decade*float64(m), sc)
							if !isFiniteFloat(t) || t <= 1e-6 || t >= 1-1e-6 {
								continue
							}
							if isHoriz {
								addTick(plotRect.Min.X+plotRect.Width()*t, ax.minorTickMark, tickLen*0.6)
							} else {
								addTick(plotRect.Max.Y-plotRect.Height()*t, ax.minorTickMark, tickLen*0.6)
							}
						}
					}
				} else if len(sc.minorTicks) > 0 {
					for _, tv := range sc.minorTicks {
						if !isFiniteFloat(tv) {
							continue
						}
						t := mapChartAxisNorm(tv, sc)
						if !isFiniteFloat(t) || t <= 1e-6 || t >= 1-1e-6 {
							continue
						}
						if isHoriz {
							addTick(plotRect.Min.X+plotRect.Width()*t, ax.minorTickMark, tickLen*0.6)
						} else {
							addTick(plotRect.Max.Y-plotRect.Height()*t, ax.minorTickMark, tickLen*0.6)
						}
					}
				} else if isFiniteFloat(sc.minorStep) && sc.minorStep > 0 && isFiniteFloat(sc.min) && isFiniteFloat(sc.max) {
					stepsF := math.Floor((sc.max*0.5 - sc.min*0.5) / (sc.minorStep * 0.5))
					steps := 0
					if isFiniteFloat(stepsF) && stepsF > 1 {
						if stepsF > 100 {
							steps = 100
						} else {
							steps = int(stepsF)
						}
					}
					halfStep := sc.minorStep * 0.5
					for i := 1; i < steps; i++ {
						inc := float64(i) * halfStep
						tv := sc.min + inc + inc
						if !isFiniteFloat(tv) {
							continue
						}
						t := mapChartAxisNorm(tv, sc)
						if !isFiniteFloat(t) || t <= 1e-6 || t >= 1-1e-6 {
							continue
						}
						if isHoriz {
							addTick(plotRect.Min.X+plotRect.Width()*t, ax.minorTickMark, tickLen*0.6)
						} else {
							addTick(plotRect.Max.Y-plotRect.Height()*t, ax.minorTickMark, tickLen*0.6)
						}
					}
				}
			}
		}
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Stroke: axStroke, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
	fams, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, ax.txPr, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
	if ax.tickLblPos != "none" && !(cs.dTable != nil && ax.pos == "b" && sc.isCategory) {
		lblAnchor := linePos
		lblSide := ax.pos
		if ax.tickLblPos == "low" {
			if isHoriz {
				lblAnchor = plotRect.Max.Y
				lblSide = "b"
			} else {
				lblAnchor = plotRect.Min.X
				lblSide = "l"
			}
		} else if ax.tickLblPos == "high" {
			if isHoriz {
				lblAnchor = plotRect.Min.Y
				lblSide = "t"
			} else {
				lblAnchor = plotRect.Max.X
				lblSide = "r"
			}
		}
		if sc.isCategory && len(sc.catLevels) > 1 {
			n := len(sc.categories)
			type catGroup struct {
				label string
				start int
				end   int
			}
			buildGroups := func(lv int) []catGroup {
				row := sc.catLevels[lv]
				var groups []catGroup
				for i := 0; i < n; i++ {
					val := ""
					if i < len(row) {
						val = strings.TrimSpace(row[i])
					}
					if lv == 0 {
						groups = append(groups, catGroup{label: val, start: i, end: i + 1})
						continue
					}
					if len(groups) == 0 {
						groups = append(groups, catGroup{label: val, start: i, end: i + 1})
					} else if val == "" || val == groups[len(groups)-1].label {
						groups[len(groups)-1].end = i + 1
					} else {
						groups = append(groups, catGroup{label: val, start: i, end: i + 1})
					}
				}
				return groups
			}
			var divPB gfxgo.PathBuilder
			if isHoriz {
				lvlH := sz*1.45 + 4.0
				dir := 1.0
				if lblSide == "t" {
					dir = -1.0
				}
				for lv := 0; lv < len(sc.catLevels); lv++ {
					groups := buildGroups(lv)
					cy := lblAnchor + dir*(float64(lv)*lvlH+lvlH*0.5+2.0)
					edgeY := lblAnchor + dir*(float64(lv+1)*lvlH+2.0)
					for gi, g := range groups {
						t0 := float64(g.start) / float64(n)
						t1 := float64(g.end) / float64(n)
						if sc.reversed {
							t0, t1 = 1.0-t1, 1.0-t0
						}
						x0 := plotRect.Min.X + plotRect.Width()*t0
						x1 := plotRect.Min.X + plotRect.Width()*t1
						if lv > 0 {
							if gi == 0 {
								divPB.MoveTo(gfxgo.Pt(x0, lblAnchor))
								divPB.LineTo(gfxgo.Pt(x0, edgeY))
							}
							divPB.MoveTo(gfxgo.Pt(x1, lblAnchor))
							divPB.LineTo(gfxgo.Pt(x1, edgeY))
						}
						if g.label != "" {
							txt := chartTruncateTextToWidth(g.label, math.Max(math.Abs(x1-x0)-4.0, sz), fams, bold, italic, sz, fonts)
							chartDrawTextAligned(txt, (x0+x1)*0.5, cy, "ctr", "mid", 0, fams, sz, bold, italic, col, fonts, out)
						}
					}
				}
			} else {
				dir := -1.0
				if lblSide == "r" {
					dir = 1.0
				}
				offX := 4.0
				for lv := 0; lv < len(sc.catLevels); lv++ {
					groups := buildGroups(lv)
					colW := sz * 2.0
					for _, g := range groups {
						if w := chartMeasureLine(fonts, fams, bold, italic, sz, g.label); w+6.0 > colW {
							colW = w + 6.0
						}
					}
					cx := lblAnchor + dir*(offX+colW*0.5)
					edgeX := lblAnchor + dir*(offX+colW)
					for gi, g := range groups {
						t0 := float64(g.start) / float64(n)
						t1 := float64(g.end) / float64(n)
						if sc.reversed {
							t0, t1 = 1.0-t1, 1.0-t0
						}
						y0 := plotRect.Max.Y - plotRect.Height()*t0
						y1 := plotRect.Max.Y - plotRect.Height()*t1
						if lv > 0 {
							if gi == 0 {
								divPB.MoveTo(gfxgo.Pt(lblAnchor, y0))
								divPB.LineTo(gfxgo.Pt(edgeX, y0))
							}
							divPB.MoveTo(gfxgo.Pt(lblAnchor, y1))
							divPB.LineTo(gfxgo.Pt(edgeX, y1))
						}
						if g.label != "" {
							chartDrawTextAligned(g.label, cx, (y0+y1)*0.5, "ctr", "mid", 0, fams, sz, bold, italic, col, fonts, out)
						}
					}
					offX += colW + 4.0
				}
			}
			if gp := divPB.Build(); !gp.Empty() && axStroke != nil {
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: gp, Stroke: axStroke, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		} else if sc.isCategory {
			n := len(sc.categories)
			effRot := rot
			labels := sc.categories
			stepIdx := 1
			if ax.tickLblSkip > 1 {
				stepIdx = ax.tickLblSkip
			}
			if isHoriz {
				effRot, labels, stepIdx = planCategoryAxisLabels(ax, sc, plotRect.Width(), fams, sz, bold, italic, rot, fonts)
			}
			for i := 0; i < n; i += stepIdx {
				var t float64
				if sc.midCat {
					if n <= 1 {
						t = 0.5
					} else {
						t = float64(i) / float64(n-1)
					}
				} else {
					t = (float64(i) + 0.5) / float64(n)
				}
				if sc.reversed {
					t = 1.0 - t
				}
				lbl := labels[i]
				if isHoriz {
					x := plotRect.Min.X + plotRect.Width()*t
					if lblSide == "t" {
						hAl, vAl := "ctr", "bot"
						if effRot < -5 && effRot > -85 {
							hAl, vAl = "l", "bot"
						} else if effRot <= -85 {
							hAl, vAl = "l", "mid"
						}
						chartDrawTextAligned(lbl, x, lblAnchor-5.0, hAl, vAl, effRot, fams, sz, bold, italic, col, fonts, out)
					} else {
						hAl, vAl := "ctr", "top"
						if effRot < -5 && effRot > -85 {
							hAl, vAl = "r", "top"
						} else if effRot <= -85 {
							hAl, vAl = "r", "mid"
						}
						chartDrawTextAligned(lbl, x, lblAnchor+5.0, hAl, vAl, effRot, fams, sz, bold, italic, col, fonts, out)
					}
				} else {
					y := plotRect.Max.Y - plotRect.Height()*t
					if lblSide == "r" {
						chartDrawTextAligned(lbl, lblAnchor+5.0, y, "l", "mid", rot, fams, sz, bold, italic, col, fonts, out)
					} else {
						chartDrawTextAligned(lbl, lblAnchor-5.0, y, "r", "mid", rot, fams, sz, bold, italic, col, fonts, out)
					}
				}
			}
		} else {
			fmtCode := ax.numFmt
			if sc.isDate && sc.dateFmt != "" {
				fmtCode = sc.dateFmt
			}
			dispDiv, dispLbl := chartAxisDispUnitDivisorAndLabel(ax)
			for _, tv := range sc.ticks {
				if !isFiniteFloat(tv) {
					continue
				}
				t := mapChartAxisNorm(tv, sc)
				if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
					continue
				}
				lbl := formatChartNumberWithDate1904(tv/dispDiv, fmtCode, sc.date1904)
				if isHoriz {
					x := plotRect.Min.X + plotRect.Width()*t
					if lblSide == "t" {
						chartDrawTextAligned(lbl, x, lblAnchor-5.0, "ctr", "bot", rot, fams, sz, bold, italic, col, fonts, out)
					} else {
						chartDrawTextAligned(lbl, x, lblAnchor+5.0, "ctr", "top", rot, fams, sz, bold, italic, col, fonts, out)
					}
				} else {
					y := plotRect.Max.Y - plotRect.Height()*t
					if lblSide == "r" {
						chartDrawTextAligned(lbl, lblAnchor+5.0, y, "l", "mid", rot, fams, sz, bold, italic, col, fonts, out)
					} else {
						chartDrawTextAligned(lbl, lblAnchor-5.0, y, "r", "mid", rot, fams, sz, bold, italic, col, fonts, out)
					}
				}
			}
			if dispLbl != "" {
				duFams, duSz, duBold, duItalic, duCol, _ := chartResolveTextStyle(cs.txPr, ax.txPr, sz*0.92, false, col, theme, clrMap)
				if ax.dispUnitTitle != nil {
					duFams, duSz, duBold, duItalic, duCol, _ = chartResolveTextStyle(cs.txPr, ax.dispUnitTitle.txPr, sz*0.92, false, col, theme, clrMap)
				}
				if isHoriz {
					if lblSide == "t" {
						chartDrawTextAligned(dispLbl, plotRect.Max.X, lblAnchor-sz*1.6-4.0, "r", "bot", 0, duFams, duSz, duBold, duItalic, duCol, fonts, out)
					} else {
						chartDrawTextAligned(dispLbl, plotRect.Max.X, lblAnchor+sz*1.6+4.0, "r", "top", 0, duFams, duSz, duBold, duItalic, duCol, fonts, out)
					}
				} else if lblSide == "r" {
					chartDrawTextAligned(dispLbl, lblAnchor+5.0, plotRect.Min.Y-2.0, "l", "bot", 0, duFams, duSz, duBold, duItalic, duCol, fonts, out)
				} else {
					chartDrawTextAligned(dispLbl, lblAnchor-5.0, plotRect.Min.Y-2.0, "r", "bot", 0, duFams, duSz, duBold, duItalic, duCol, fonts, out)
				}
			}
		}
	}
	if ax.title != nil && strings.TrimSpace(ax.title.text) != "" {
		tfams, tsz, tbold, titalic, tcol, trot := chartResolveTextStyle(cs.txPr, ax.title.txPr, chartDefaultAxisPt+1, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
		maxW, maxH := measureAxisTickLabels(ax, sc, fams, sz, bold, italic, rot, plotRect.Width(), fonts)
		switch ax.pos {
		case "b":
			chartDrawTextAligned(ax.title.text, plotRect.Center().X, plotRect.Max.Y+maxH+10.0, "ctr", "top", trot, tfams, tsz, tbold, titalic, tcol, fonts, out)
		case "t":
			chartDrawTextAligned(ax.title.text, plotRect.Center().X, plotRect.Min.Y-maxH-10.0, "ctr", "bot", trot, tfams, tsz, tbold, titalic, tcol, fonts, out)
		case "l":
			if trot == 0 {
				trot = -90
			}
			chartDrawTextAligned(ax.title.text, plotRect.Min.X-maxW-12.0, plotRect.Center().Y, "ctr", "mid", trot, tfams, tsz, tbold, titalic, tcol, fonts, out)
		case "r":
			if trot == 0 {
				trot = 90
			}
			chartDrawTextAligned(ax.title.text, plotRect.Max.X+maxW+12.0, plotRect.Center().Y, "ctr", "mid", trot, tfams, tsz, tbold, titalic, tcol, fonts, out)
		}
	}
}

// chartResolveDataLabel 综合图表级、系列级、单点覆写、外部标签范围与气泡大小组装完整数据标签配置
// 入参: plotDL 子图级数据标签配置, serDL 系列级数据标签配置, ser 当前系列指针, ptIdx 数据点索引, cat 分类名称, val 数据点数值, pct 数据点占比(0至1), bubbleSize 气泡大小值, hasBubble 是否为气泡图, numFmt 回退数字格式代码, date1904 是否使用1904日期系统
// 返回: chartResolvedDataLabel 解析后的完整数据标签配置
func chartResolveDataLabel(plotDL, serDL *chartDataLabels, ser *chartSeries, ptIdx int, cat string, val, pct, bubbleSize float64, hasBubble bool, numFmt string, date1904 bool) chartResolvedDataLabel {
	var res chartResolvedDataLabel
	if plotDL == nil && serDL == nil {
		return res
	}
	var showVal, showCat, showSer, showPct, showKey, showBubble, showCellRange, deleted bool
	var sep, pos, nf, custom string
	var tx chartTextStyle
	var extVals []string
	if ser != nil && len(ser.extLabelRangeVals) > 0 {
		extVals = ser.extLabelRangeVals
	}
	apply := func(dl *chartDataLabels) {
		if dl == nil {
			return
		}
		if dl.deleted {
			deleted = true
			return
		}
		deleted = false
		if dl.hasShowVal {
			showVal = dl.showVal
		} else if dl.showVal {
			showVal = true
		}
		if dl.hasShowCat {
			showCat = dl.showCatName
		} else if dl.showCatName {
			showCat = true
		}
		if dl.hasShowSer {
			showSer = dl.showSerName
		} else if dl.showSerName {
			showSer = true
		}
		if dl.hasShowPct {
			showPct = dl.showPercent
		} else if dl.showPercent {
			showPct = true
		}
		if dl.hasShowKey {
			showKey = dl.showLegendKey
		} else if dl.showLegendKey {
			showKey = true
		}
		if dl.hasShowBubble {
			showBubble = dl.showBubbleSize
		} else if dl.showBubbleSize {
			showBubble = true
		}
		if dl.showCellRange {
			showCellRange = true
		}
		if len(dl.extRangeVals) > 0 {
			extVals = dl.extRangeVals
		}
		if dl.hasLeaderLines {
			res.showLeaderLines = dl.showLeaderLines
		} else if dl.showLeaderLines {
			res.showLeaderLines = true
		}
		if dl.hasLeaderLineSP {
			res.hasLeaderLineSP = true
			res.leaderLineSP = dl.leaderLineSP
		}
		if dl.hasSP {
			res.hasSP = true
			res.spPr = dl.spPr
		}
		if dl.separator != "" {
			sep = dl.separator
		}
		if dl.pos != "" {
			pos = dl.pos
		}
		if dl.numFmt != "" {
			nf = dl.numFmt
		}
		tx = mergeChartTextStyle(tx, dl.txPr)
		if it, ok := dl.points[ptIdx]; ok && it != nil {
			if it.deleted {
				deleted = true
				return
			}
			if it.hasShowVal {
				showVal = it.showVal
			}
			if it.hasShowCat {
				showCat = it.showCatName
			}
			if it.hasShowSer {
				showSer = it.showSerName
			}
			if it.hasShowPct {
				showPct = it.showPercent
			}
			if it.hasShowKey {
				showKey = it.showLegendKey
			}
			if it.hasShowBubble {
				showBubble = it.showBubbleSize
			}
			if it.hasSP {
				res.hasSP = true
				res.spPr = it.spPr
			}
			if it.layout.has {
				res.layout = it.layout
			}
			if it.separator != "" {
				sep = it.separator
			}
			if it.pos != "" {
				pos = it.pos
			}
			if it.numFmt != "" {
				nf = it.numFmt
			}
			if it.customText != "" {
				custom = it.customText
			}
			tx = mergeChartTextStyle(tx, it.txPr)
		}
	}
	apply(plotDL)
	apply(serDL)
	res.showKey = showKey
	res.pos = pos
	res.tx = tx
	if deleted {
		return res
	}
	if custom != "" {
		res.text = custom
		return res
	}
	hasExtCell := (showCellRange || len(extVals) > 0) && ptIdx >= 0 && ptIdx < len(extVals) && strings.TrimSpace(extVals[ptIdx]) != ""
	if !showVal && !showCat && !showSer && !showPct && !(showBubble && hasBubble) && !hasExtCell {
		return res
	}
	if sep == "" {
		sep = ", "
	}
	if nf == "" {
		nf = numFmt
	}
	var parts []string
	if hasExtCell {
		parts = append(parts, strings.TrimSpace(extVals[ptIdx]))
	}
	if showSer && ser != nil && ser.name != "" {
		parts = append(parts, ser.name)
	}
	if showCat && cat != "" {
		parts = append(parts, cat)
	}
	if showVal {
		parts = append(parts, formatChartNumberWithDate1904(val, nf, date1904))
	}
	if showPct {
		parts = append(parts, formatChartNumber(pct, "0%"))
	}
	if showBubble && hasBubble {
		parts = append(parts, formatChartNumberWithDate1904(bubbleSize, nf, date1904))
	}
	res.text = strings.Join(parts, sep)
	return res
}

// drawChartPointDataLabelResolved 绘制支持框体背景、手动偏移、引导线、图例色块与二维防碰撞避让的数据标签
// 入参: cs 图表空间模型指针, placer 二维碰撞放置器指针, lbl 解析后的完整数据标签配置, keyColor 图例色块颜色, dataPt 数据点原始屏幕坐标, x 首选横坐标, y 首选纵坐标, hAlign 水平对齐方式, vAlign 垂直对齐方式, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartPointDataLabelResolved(cs *chartSpace, placer *chartLabelPlacer, lbl chartResolvedDataLabel, keyColor gfxgo.Color, dataPt gfxgo.Point, x, y float64, hAlign, vAlign string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	if lbl.text == "" {
		return
	}
	fams, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, lbl.tx, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
	w, h := chartMeasureTextBox(fonts, fams, bold, italic, sz, lbl.text)
	totalW := w
	if lbl.showKey {
		totalW += 8.0
	}
	padX, padY := 0.0, 0.0
	if lbl.hasSP {
		padX, padY = 3.0, 2.0
	}
	boxW, boxH := totalW+2*padX, h+2*padY
	manualMoved := false
	if lbl.layout.has && (lbl.layout.hasX || lbl.layout.hasY) {
		if placer != nil && placer.bounds.Width() > 4 && placer.bounds.Height() > 4 {
			x += lbl.layout.x * placer.bounds.Width()
			y += lbl.layout.y * placer.bounds.Height()
			manualMoved = true
		} else {
			x += lbl.layout.x * 100.0
			y += lbl.layout.y * 100.0
			manualMoved = true
		}
	}
	if placer != nil && !manualMoved {
		x, y, hAlign, vAlign = chartLabelPlacerPlace(placer, x, y, boxW, boxH, hAlign, vAlign)
	}
	boxRect := chartLabelBBox(x, y, boxW, boxH, hAlign, vAlign)
	dist := math.Hypot(boxRect.Center().X-dataPt.X, boxRect.Center().Y-dataPt.Y)
	if (lbl.showLeaderLines || lbl.hasLeaderLineSP) && dist > math.Max(boxH, 14.0) {
		lStroke := chartResolveStroke(lbl.hasLeaderLineSP, lbl.leaderLineSP, rgb8Color(0xA6, 0xA6, 0xA6), 0.65, theme, clrMap)
		if lStroke != nil {
			var lpb gfxgo.PathBuilder
			lpb.MoveTo(dataPt)
			lpb.LineTo(boxRect.Center())
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: lpb.Build(), Stroke: lStroke, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
	}
	if lbl.hasSP {
		chartDrawRectBox(boxRect, 2.0, true, lbl.spPr, nil, nil, 0, theme, clrMap, out)
	}
	textX, textY := x, y
	if lbl.showKey {
		kx := textX
		switch hAlign {
		case "ctr":
			kx = textX - (w+8.0)*0.5
			textX += 4.0
		case "r":
			kx = textX - w - 8.0
		default:
			textX += 8.0
		}
		ky := textY - 2.5
		switch vAlign {
		case "top":
			ky = textY + h*0.5 - 2.5
		case "bot":
			ky = textY - h*0.5 - 2.5
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(gfxgo.RectXYWH(kx, ky, 5.0, 5.0))
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     pb.Build(),
				Fill:     SolidScenePaint(keyColor),
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	chartDrawTextAligned(lbl.text, textX, textY, hAlign, vAlign, rot, fams, sz, bold, italic, col, fonts, out)
}

// newChart3DProjector 基于chartView3D配置与目标绘图矩形初始化三维正交或透视投影器
// 入参: v3 三维视角配置指针, target 目标绘图矩形
// 返回: chart3DProjector 初始化后的三维投影器
func newChart3DProjector(v3 *chartView3D, target gfxgo.Rect) chart3DProjector {
	rotXDeg := 15.0
	rotYDeg := 20.0
	persp := 0.0
	hRatio := 1.0
	dRatio := 1.0
	if v3 != nil {
		if v3.hasRotX {
			rotXDeg = float64(v3.rotX)
		}
		if v3.hasRotY {
			rotYDeg = float64(v3.rotY)
		}
		if v3.hPercent > 0 {
			hRatio = clamp01(float64(v3.hPercent)/200.0)*1.6 + 0.3
		}
		if v3.depthPercent > 0 {
			dRatio = clamp01(float64(v3.depthPercent)/200.0)*1.5 + 0.35
		}
		if (!v3.hasRAngAx || !v3.rightAngleAx) && v3.perspective > 0 {
			persp = math.Min(float64(v3.perspective), 100.0) / 100.0
		}
	}
	rx := rotXDeg * math.Pi / 180.0
	ry := rotYDeg * math.Pi / 180.0
	p := chart3DProjector{
		sinX:   math.Sin(rx),
		cosX:   math.Cos(rx),
		sinY:   math.Sin(ry),
		cosY:   math.Cos(ry),
		persp:  persp,
		hRatio: hRatio,
		dRatio: dRatio,
	}
	minPX, maxPX := math.Inf(1), math.Inf(-1)
	minPY, maxPY := math.Inf(1), math.Inf(-1)
	for _, cx := range []float64{0, 1} {
		for _, cy := range []float64{0, 1} {
			for _, cz := range []float64{0, 1} {
				px, py, _ := p.projectRaw(cx, cy, cz)
				if px < minPX {
					minPX = px
				}
				if px > maxPX {
					maxPX = px
				}
				if py < minPY {
					minPY = py
				}
				if py > maxPY {
					maxPY = py
				}
			}
		}
	}
	spanPX := math.Max(maxPX-minPX, 1e-6)
	spanPY := math.Max(maxPY-minPY, 1e-6)
	p.fitScale = math.Min(target.Width()/spanPX, target.Height()/spanPY)
	p.origX = target.Min.X + (target.Width()-spanPX*p.fitScale)*0.5 - minPX*p.fitScale
	p.origY = target.Min.Y + (target.Height()-spanPY*p.fitScale)*0.5 - minPY*p.fitScale
	p0, _ := p.project(0, 0, 0)
	p1, _ := p.project(0, 0, 1)
	p.depthVec = gfxgo.Pt(p1.X-p0.X, p1.Y-p0.Y)
	return p
}

// chartResolveNegativeInvertSP 在invertIfNegative生效且数据为负值时返回专用负值形状属性，避免被系列原填充覆盖
// 入参: ser 数据系列指针, ptIdx 数据点索引, rawVal 数据原始值, hasSP 是否存在常规形状属性, sp 常规形状属性, baseCol 主配色
// 返回: bool 是否使用形状属性, dmlShapeProps 最终生效形状属性, gfxgo.Color 最终回退主色, bool 是否发生负值反转
func chartResolveNegativeInvertSP(ser *chartSeries, ptIdx int, rawVal float64, hasSP bool, sp dmlShapeProps, baseCol gfxgo.Color) (bool, dmlShapeProps, gfxgo.Color, bool) {
	inv := ser.invertIfNegative
	var invFill dmlFill
	hasInvFill := ser.hasInvertFill
	if hasInvFill {
		invFill = ser.invertFill
	}
	if dp, ok := ser.dPts[ptIdx]; ok && dp != nil {
		if dp.hasInvertIfNeg {
			inv = dp.invertIfNegative
		}
		if dp.hasInvertFill {
			hasInvFill = true
			invFill = dp.invertFill
		}
	}
	if !inv || rawVal >= 0 {
		return hasSP, sp, baseCol, false
	}
	outSP := sp
	if hasInvFill {
		outSP.Fill = invFill
		return true, outSP, baseCol, true
	}
	outSP.Fill = dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}}
	if !outSP.Stroke.HasLine {
		outSP.Stroke = dmlStroke{
			HasLine: true,
			Width:   0.85,
			Fill:    dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: baseCol}},
			Cap:     gfxgo.CapButt,
			Join:    gfxgo.JoinMiter,
		}
	}
	return true, outSP, gfxgo.White, true
}

// renderBarPlot 渲染垂直柱状图、水平条形图与3D柱图并将数据标签分离输出至独立切片
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, barSlot 同分类轴多柱图错位槽位, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 几何场景元素输出切片指针, labelOut 独立数据标签输出切片指针
func renderBarPlot(cs *chartSpace, pl *chartPlot, serOffset int, barSlot chartBarGroupSlot, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out, labelOut *[]SceneElement) {
	if labelOut == nil {
		labelOut = out
	}
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
	}
	isHBar := isChartHorizontalBar(pl)
	if pl.kind == "bar3DChart" {
		renderBar3DPlot(cs, pl, serOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		return
	}
	isStacked := pl.grouping == "stacked" || pl.grouping == "percentStacked"
	isPct := pl.grouping == "percentStacked"
	catSc := xSc
	valSc := ySc
	valAx := yAx
	if isHBar {
		catSc = ySc
		valSc = xSc
		valAx = xAx
	}
	cats := chartPlotCategories(pl)
	gapRatio := pl.gapWidth / 100.0
	if gapRatio < 0 {
		gapRatio = 0
	}
	overlapRatio := 0.0
	if pl.hasOverlap {
		overlapRatio = pl.overlap / 100.0
	} else if isStacked {
		overlapRatio = 1.0
	}
	if overlapRatio > 1 {
		overlapRatio = 1
	}
	if overlapRatio < -1 {
		overlapRatio = -1
	}
	catSpan := plotRect.Width() / float64(nCat)
	if isHBar {
		catSpan = plotRect.Height() / float64(nCat)
	}
	if catSc.isDate && nCat > 1 {
		var dts []float64
		for ci := 0; ci < nCat; ci++ {
			if dv, ok := chartSeriesDateSerialAt(nil, pl, ci, catSc.date1904); ok {
				dts = append(dts, dv)
			}
		}
		sort.Float64s(dts)
		minGap := math.Inf(1)
		for i := 1; i < len(dts); i++ {
			if g := dts[i] - dts[i-1]; g > 1e-6 && g < minGap {
				minGap = g
			}
		}
		if !math.IsInf(minGap, 1) && catSc.max > catSc.min {
			axisPixels := plotRect.Width()
			if isHBar {
				axisPixels = plotRect.Height()
			}
			dateSpan := axisPixels * (minGap / (catSc.max - catSc.min))
			if dateSpan > 4.0 && dateSpan < catSpan {
				catSpan = dateSpan
			}
		}
	}
	var barThick, stepOff float64
	ownSlots := nSer
	if isStacked {
		ownSlots = 1
	}
	multiBarGroup := barSlot.totalSlots > ownSlots
	if multiBarGroup {
		barThick = catSpan / (float64(barSlot.totalSlots) + gapRatio)
		stepOff = barThick
	} else if isStacked {
		barThick = catSpan / (1.0 + gapRatio)
	} else {
		effCount := float64(nSer) - overlapRatio*float64(nSer-1)
		if effCount <= 0.1 {
			effCount = 1
		}
		barThick = catSpan / (effCount + gapRatio)
		stepOff = barThick * (1.0 - overlapRatio)
	}
	posBase := make([]float64, nCat)
	negBase := make([]float64, nCat)
	catTotals := make([]float64, nCat)
	if isPct {
		for ci := 0; ci < nCat; ci++ {
			sum := 0.0
			for si := range pl.series {
				if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
					sum += math.Abs(pl.series[si].vals[ci])
				}
			}
			catTotals[ci] = sum
		}
	}
	var errDivs []float64
	if isPct {
		errDivs = catTotals
	}
	var serRects [][]gfxgo.Rect
	var serValid [][]bool
	var serNeg [][]bool
	if isStacked && pl.hasSerLines {
		serRects = make([][]gfxgo.Rect, nSer)
		serValid = make([][]bool, nSer)
		serNeg = make([][]bool, nSer)
		for si := 0; si < nSer; si++ {
			serRects[si] = make([]gfxgo.Rect, nCat)
			serValid[si] = make([]bool, nCat)
			serNeg[si] = make([]bool, nCat)
		}
	}
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		var trendPts []chartPoint2D
		errAnchors := make([]gfxgo.Point, nCat)
		errValid := make([]bool, nCat)
		errBaseVals := make([]float64, nCat)
		for ci := 0; ci < nCat; ci++ {
			if ci >= len(ser.vals) || (ci < len(ser.valValid) && !ser.valValid[ci]) {
				continue
			}
			rawVal := ser.vals[ci]
			v := rawVal
			if isPct {
				if catTotals[ci] > 0 {
					v = rawVal / catTotals[ci]
				} else {
					v = 0
				}
			}
			v0 := 0.0
			v1 := v
			if isStacked {
				if v >= 0 {
					v0 = posBase[ci]
					v1 = v0 + v
					posBase[ci] = v1
				} else {
					v0 = negBase[ci]
					v1 = v0 + v
					negBase[ci] = v1
				}
			}
			if valSc.logBase >= 2 {
				if v1 <= 0 {
					continue
				}
				if v0 <= 0 {
					v0 = valSc.min
				}
			}
			catT := chartCategoryPointNorm(ser, pl, ci, nCat, catSc, false)
			clusterSpan := barThick
			if multiBarGroup {
				clusterSpan = barThick * float64(barSlot.totalSlots)
			} else if !isStacked && nSer > 1 {
				clusterSpan = barThick + stepOff*float64(nSer-1)
			}
			slotPos := si
			if isStacked {
				slotPos = 0
			}
			var barRect gfxgo.Rect
			if isHBar {
				cy := plotRect.Max.Y - plotRect.Height()*catT
				y0 := cy - clusterSpan*0.5
				if multiBarGroup {
					y0 += float64(barSlot.slotOffset+slotPos) * stepOff
				} else if !isStacked {
					y0 += float64(si) * stepOff
				}
				x0 := plotRect.Min.X + plotRect.Width()*chartSafeAxisNorm(v0, valSc)
				x1 := plotRect.Min.X + plotRect.Width()*chartSafeAxisNorm(v1, valSc)
				barRect = gfxgo.Rect{
					Min: gfxgo.Pt(math.Min(x0, x1), y0),
					Max: gfxgo.Pt(math.Max(x0, x1), y0+barThick),
				}
				errAnchors[ci] = gfxgo.Pt(x1, y0+barThick*0.5)
			} else {
				cx := plotRect.Min.X + plotRect.Width()*catT
				x0 := cx - clusterSpan*0.5
				if multiBarGroup {
					x0 += float64(barSlot.slotOffset+slotPos) * stepOff
				} else if !isStacked {
					x0 += float64(si) * stepOff
				}
				y0 := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(v0, valSc)
				y1 := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(v1, valSc)
				barRect = gfxgo.Rect{
					Min: gfxgo.Pt(x0, math.Min(y0, y1)),
					Max: gfxgo.Pt(x0+barThick, math.Max(y0, y1)),
				}
				errAnchors[ci] = gfxgo.Pt(x0+barThick*0.5, y1)
			}
			if serRects != nil {
				serRects[si][ci] = barRect
				serValid[si][ci] = true
				serNeg[si][ci] = (rawVal < 0) != valSc.reversed
			}
			errValid[ci] = true
			errBaseVals[ci] = v1
			ptCol := baseCol
			if pl.varyColors && nSer == 1 {
				ptCol = chartPaletteColorStyled(ci, cs.colorStyle, theme, clrMap, cs.styleID)
			}
			hasSP := ser.hasSP
			sp := ser.spPr
			if dp, ok := ser.dPts[ci]; ok && dp.hasSP {
				hasSP = true
				sp = dp.spPr
			}
			hasSP, sp, ptCol, _ = chartResolveNegativeInvertSP(ser, ci, rawVal, hasSP, sp, ptCol)
			fillCol, hasFill := chartResolveFillColor(hasSP, sp, ptCol, theme, clrMap)
			var defF *gfxgo.Color
			if hasFill {
				defF = &fillCol
			}
			chartDrawRectBox(barRect, 0, hasSP, sp, defF, nil, 0, theme, clrMap, out)
			txVal := float64(ci + 1)
			if catSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, catSc.date1904); ok {
					txVal = dv
				}
			}
			trendPts = append(trendPts, chartPoint2D{x: txVal, y: v1})
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, cats[ci], rawVal, pct, 0, false, valAx.numFmt, cs.date1904)
			barVis := barRect.Max.X >= plotRect.Min.X-1.0 && barRect.Min.X <= plotRect.Max.X+1.0 && barRect.Max.Y >= plotRect.Min.Y-1.0 && barRect.Min.Y <= plotRect.Max.Y+1.0
			if rlbl.text != "" && barVis {
				visRect := gfxgo.Rect{
					Min: gfxgo.Pt(math.Max(barRect.Min.X, plotRect.Min.X), math.Max(barRect.Min.Y, plotRect.Min.Y)),
					Max: gfxgo.Pt(math.Min(barRect.Max.X, plotRect.Max.X), math.Min(barRect.Max.Y, plotRect.Max.Y)),
				}
				var lx, ly float64
				hAl, vAl := "ctr", "mid"
				if isHBar {
					ly = visRect.Center().Y
					switch rlbl.pos {
					case "ctr":
						lx = visRect.Center().X
					case "inBase":
						lx = visRect.Min.X + 4.0
						hAl = "l"
					case "inEnd":
						lx = visRect.Max.X - 4.0
						hAl = "r"
					default:
						if (rawVal >= 0) != valSc.reversed {
							lx = visRect.Max.X + 4.0
							hAl = "l"
						} else {
							lx = visRect.Min.X - 4.0
							hAl = "r"
						}
					}
				} else {
					lx = visRect.Center().X
					switch rlbl.pos {
					case "ctr":
						ly = visRect.Center().Y
					case "inBase":
						ly = visRect.Max.Y - 4.0
						vAl = "bot"
					case "inEnd":
						ly = visRect.Min.Y + 4.0
						vAl = "top"
					default:
						if (rawVal >= 0) != valSc.reversed {
							ly = visRect.Min.Y - 3.0
							vAl = "bot"
						} else {
							ly = visRect.Max.Y + 3.0
							vAl = "top"
						}
					}
				}
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, fillCol, visRect.Center(), lx, ly, hAl, vAl, theme, clrMap, fonts, labelOut)
			}
		}
		for _, eb := range ser.errBars {
			drawChartSeriesErrBars(ser, eb, errAnchors, errValid, errBaseVals, errDivs, valSc, plotRect, isHBar, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline(cs, tr, trendPts, nCat, catSc, valSc, !catSc.isDate, isHBar, false, plotRect, baseCol, theme, clrMap, fonts, out, labelOut)
		}
	}
	if serRects != nil {
		slStroke := chartResolveStroke(pl.hasSerLinesSP, pl.serLinesSP, rgb8Color(0x89, 0x89, 0x89), 0.75, theme, clrMap)
		if slStroke != nil {
			var slPB gfxgo.PathBuilder
			for si := 0; si < nSer; si++ {
				type barOrderItem struct {
					ci int
					r  gfxgo.Rect
				}
				var items []barOrderItem
				for ci := 0; ci < nCat; ci++ {
					if serValid[si][ci] {
						items = append(items, barOrderItem{ci: ci, r: serRects[si][ci]})
					}
				}
				if len(items) < 2 {
					continue
				}
				sort.SliceStable(items, func(a, b int) bool {
					if isHBar {
						return items[a].r.Min.Y < items[b].r.Min.Y
					}
					return items[a].r.Min.X < items[b].r.Min.X
				})
				for k := 0; k+1 < len(items); k++ {
					a, b := items[k], items[k+1]
					negA, negB := serNeg[si][a.ci], serNeg[si][b.ci]
					if isHBar {
						xa := a.r.Max.X
						if negA {
							xa = a.r.Min.X
						}
						xb := b.r.Max.X
						if negB {
							xb = b.r.Min.X
						}
						slPB.MoveTo(gfxgo.Pt(xa, a.r.Max.Y))
						slPB.LineTo(gfxgo.Pt(xb, b.r.Min.Y))
					} else {
						ya := a.r.Min.Y
						if negA {
							ya = a.r.Max.Y
						}
						yb := b.r.Min.Y
						if negB {
							yb = b.r.Max.Y
						}
						slPB.MoveTo(gfxgo.Pt(a.r.Max.X, ya))
						slPB.LineTo(gfxgo.Pt(b.r.Min.X, yb))
					}
				}
			}
			if sp := slPB.Build(); !sp.Empty() {
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: sp, Stroke: slStroke, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
	}
}

// drawChart3DQuadProjection 绘制三维空间四个归一化顶点构成的投影四边形
// 入参: proj 三维投影器, p0,p1,p2,p3 四个归一化三维坐标点, fillP 填充画刷, stroke 描边样式, out 场景元素输出切片指针
func drawChart3DQuadProjection(proj chart3DProjector, p0, p1, p2, p3 [3]float64, fillP ScenePaint, stroke *SceneStroke, out *[]SceneElement) {
	q0, _ := proj.project(p0[0], p0[1], p0[2])
	q1, _ := proj.project(p1[0], p1[1], p1[2])
	q2, _ := proj.project(p2[0], p2[1], p2[2])
	q3, _ := proj.project(p3[0], p3[1], p3[2])
	var pb gfxgo.PathBuilder
	pb.MoveTo(q0)
	pb.LineTo(q1)
	pb.LineTo(q2)
	pb.LineTo(q3)
	pb.Close()
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: stroke, Matrix: gfxgo.Identity(), Opacity: 1},
	})
}

// drawProjectedBar3D 在chart3DProjector真实三维透视空间中绘制box/cylinder/cone/pyramid立方或锥柱体
// 入参: proj 三维投影器, nx0,nx1,ny0,ny1,nz0,nz1 归一化三维包围盒区间, baseCol 主填充色, hasFill 是否绘制面填充, hasSP 是否存在形状属性, sp 形状属性, shape3D 柱体形状类型, isHBar 是否水平条形, isNeg 是否负值方向, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func drawProjectedBar3D(proj chart3DProjector, nx0, nx1, ny0, ny1, nz0, nz1 float64, baseCol gfxgo.Color, hasFill, hasSP bool, sp dmlShapeProps, shape3D string, isHBar, isNeg bool, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	topCol := adjustColorForGeomFillMode(baseCol, "lightenLess")
	sideCol := adjustColorForGeomFillMode(baseCol, "darkenLess")
	botCol := adjustColorForGeomFillMode(baseCol, "darken")
	var edgeStroke *SceneStroke
	if hasSP && sp.Stroke.HasLine {
		edgeStroke = chartResolveStroke(true, sp, sideCol, 0.5, theme, clrMap)
	} else if hasFill {
		edgeStroke = &SceneStroke{Paint: SolidScenePaint(adjustColorForGeomFillMode(sideCol, "darkenLess")), Width: 0.35, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
	}
	if !hasFill && edgeStroke == nil {
		return
	}
	facePaint := func(fp ScenePaint) ScenePaint {
		if !hasFill {
			return ScenePaint{}
		}
		return fp
	}
	quadFrontFacing := func(a, b, c, d gfxgo.Point) bool {
		area := (b.X-a.X)*(c.Y-a.Y) - (b.Y-a.Y)*(c.X-a.X) + (c.X-a.X)*(d.Y-a.Y) - (c.Y-a.Y)*(d.X-a.X)
		return area < -1e-5
	}
	p000, _ := proj.project(nx0, ny0, nz0)
	p100, _ := proj.project(nx1, ny0, nz0)
	p110, _ := proj.project(nx1, ny1, nz0)
	p010, _ := proj.project(nx0, ny1, nz0)
	p001, _ := proj.project(nx0, ny0, nz1)
	p101, _ := proj.project(nx1, ny0, nz1)
	p111, _ := proj.project(nx1, ny1, nz1)
	p011, _ := proj.project(nx0, ny1, nz1)
	topVis := quadFrontFacing(p010, p110, p111, p011)
	botVis := quadFrontFacing(p001, p101, p100, p000)
	rightVis := quadFrontFacing(p100, p101, p111, p110)
	leftVis := quadFrontFacing(p001, p000, p010, p011)
	frontVis := quadFrontFacing(p000, p100, p110, p010)
	backVis := quadFrontFacing(p101, p001, p011, p111)
	sh := strings.TrimSpace(shape3D)
	if sh == "" || sh == "box" {
		frontBounds := gfxgo.Rect{
			Min: gfxgo.Pt(math.Min(math.Min(p000.X, p100.X), math.Min(p110.X, p010.X)), math.Min(math.Min(p000.Y, p100.Y), math.Min(p110.Y, p010.Y))),
			Max: gfxgo.Pt(math.Max(math.Max(p000.X, p100.X), math.Max(p110.X, p010.X)), math.Max(math.Max(p000.Y, p100.Y), math.Max(p110.Y, p010.Y))),
		}
		frontFill := SolidScenePaint(baseCol)
		if hasFill && hasSP && (sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern) {
			frontFill = dmlFillToScenePaint(sp.Fill, frontBounds, theme, clrMap, nil)
		}
		emitFace := func(a, b, c, d gfxgo.Point, fp ScenePaint) {
			var pb gfxgo.PathBuilder
			pb.MoveTo(a)
			pb.LineTo(b)
			pb.LineTo(c)
			pb.LineTo(d)
			pb.Close()
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: fp, FillRule: gfxgo.FillNonZero, Stroke: edgeStroke, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
		if backVis {
			emitFace(p101, p001, p011, p111, facePaint(frontFill))
		}
		if leftVis {
			emitFace(p001, p000, p010, p011, facePaint(SolidScenePaint(sideCol)))
		}
		if rightVis {
			emitFace(p100, p101, p111, p110, facePaint(SolidScenePaint(sideCol)))
		}
		if botVis {
			emitFace(p001, p101, p100, p000, facePaint(SolidScenePaint(botCol)))
		}
		if topVis {
			emitFace(p010, p110, p111, p011, facePaint(SolidScenePaint(topCol)))
		}
		if frontVis {
			emitFace(p000, p100, p110, p010, facePaint(frontFill))
		}
		return
	}
	if sh == "cylinder" {
		const segs = 14
		baseRing := make([]gfxgo.Point, segs)
		topRing := make([]gfxgo.Point, segs)
		baseDepth := make([]float64, segs)
		topDepth := make([]float64, segs)
		if isHBar {
			cy := (ny0 + ny1) * 0.5
			cz := (nz0 + nz1) * 0.5
			ry := (ny1 - ny0) * 0.5
			rz := (nz1 - nz0) * 0.5
			bx0, bx1 := nx0, nx1
			if isNeg {
				bx0, bx1 = nx1, nx0
			}
			for k := 0; k < segs; k++ {
				ang := 2 * math.Pi * float64(k) / float64(segs)
				y := cy + ry*math.Cos(ang)
				z := cz + rz*math.Sin(ang)
				baseRing[k], baseDepth[k] = proj.project(bx0, y, z)
				topRing[k], topDepth[k] = proj.project(bx1, y, z)
			}
		} else {
			cx := (nx0 + nx1) * 0.5
			cz := (nz0 + nz1) * 0.5
			rx := (nx1 - nx0) * 0.5
			rz := (nz1 - nz0) * 0.5
			by0, by1 := ny0, ny1
			if isNeg {
				by0, by1 = ny1, ny0
			}
			for k := 0; k < segs; k++ {
				ang := 2 * math.Pi * float64(k) / float64(segs)
				x := cx + rx*math.Cos(ang)
				z := cz + rz*math.Sin(ang)
				baseRing[k], baseDepth[k] = proj.project(x, by0, z)
				topRing[k], topDepth[k] = proj.project(x, by1, z)
			}
		}
		type cylStrip struct {
			k     int
			depth float64
		}
		strips := make([]cylStrip, segs)
		for k := 0; k < segs; k++ {
			nk := (k + 1) % segs
			strips[k] = cylStrip{k: k, depth: (baseDepth[k] + baseDepth[nk] + topDepth[k] + topDepth[nk]) * 0.25}
		}
		sort.SliceStable(strips, func(i, j int) bool { return strips[i].depth > strips[j].depth })
		for _, stp := range strips {
			k := stp.k
			nk := (k + 1) % segs
			var pb gfxgo.PathBuilder
			pb.MoveTo(baseRing[k])
			pb.LineTo(baseRing[nk])
			pb.LineTo(topRing[nk])
			pb.LineTo(topRing[k])
			pb.Close()
			col := baseCol
			if k < segs/3 {
				col = topCol
			} else if k > segs*2/3 {
				col = sideCol
			}
			var stripStroke *SceneStroke
			if !hasFill {
				stripStroke = edgeStroke
			}
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: facePaint(SolidScenePaint(col)), FillRule: gfxgo.FillNonZero, Stroke: stripStroke, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		var topCapVis, baseCapVis bool
		if isHBar {
			if isNeg {
				topCapVis = leftVis
				baseCapVis = rightVis
			} else {
				topCapVis = rightVis
				baseCapVis = leftVis
			}
		} else {
			if isNeg {
				topCapVis = botVis
				baseCapVis = topVis
			} else {
				topCapVis = topVis
				baseCapVis = botVis
			}
		}
		emitRing := func(ring []gfxgo.Point, col gfxgo.Color) {
			var capPB gfxgo.PathBuilder
			capPB.MoveTo(ring[0])
			for k := 1; k < segs; k++ {
				capPB.LineTo(ring[k])
			}
			capPB.Close()
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: capPB.Build(), Fill: facePaint(SolidScenePaint(col)), FillRule: gfxgo.FillNonZero, Stroke: edgeStroke, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		if baseCapVis {
			emitRing(baseRing, botCol)
		}
		if topCapVis {
			emitRing(topRing, topCol)
		}
		return
	}
	isTrunc := sh == "coneToMax" || sh == "pyramidToMax"
	truncRatio := 0.0
	if isTrunc {
		truncRatio = 0.32
	}
	if isHBar {
		bx0, bx1 := nx0, nx1
		if isNeg {
			bx0, bx1 = nx1, nx0
		}
		cy, cz := (ny0+ny1)*0.5, (nz0+nz1)*0.5
		hy, hz := (ny1-ny0)*0.5*truncRatio, (nz1-nz0)*0.5*truncRatio
		b0 := [3]float64{bx0, ny0, nz0}
		b1 := [3]float64{bx0, ny1, nz0}
		b2 := [3]float64{bx0, ny1, nz1}
		b3 := [3]float64{bx0, ny0, nz1}
		t0 := [3]float64{bx1, cy - hy, cz - hz}
		t1 := [3]float64{bx1, cy + hy, cz - hz}
		t2 := [3]float64{bx1, cy + hy, cz + hz}
		t3 := [3]float64{bx1, cy - hy, cz + hz}
		drawChart3DQuadProjection(proj, b3, b0, t0, t3, facePaint(SolidScenePaint(sideCol)), edgeStroke, out)
		drawChart3DQuadProjection(proj, b1, b2, t2, t1, facePaint(SolidScenePaint(topCol)), edgeStroke, out)
		drawChart3DQuadProjection(proj, b0, b1, t1, t0, facePaint(SolidScenePaint(baseCol)), edgeStroke, out)
		if isTrunc && ((!isNeg && rightVis) || (isNeg && leftVis)) {
			drawChart3DQuadProjection(proj, t0, t1, t2, t3, facePaint(SolidScenePaint(sideCol)), edgeStroke, out)
		}
		return
	}
	by0, by1 := ny0, ny1
	if isNeg {
		by0, by1 = ny1, ny0
	}
	cx, cz := (nx0+nx1)*0.5, (nz0+nz1)*0.5
	hx, hz := (nx1-nx0)*0.5*truncRatio, (nz1-nz0)*0.5*truncRatio
	b0 := [3]float64{nx0, by0, nz0}
	b1 := [3]float64{nx1, by0, nz0}
	b2 := [3]float64{nx1, by0, nz1}
	b3 := [3]float64{nx0, by0, nz1}
	t0 := [3]float64{cx - hx, by1, cz - hz}
	t1 := [3]float64{cx + hx, by1, cz - hz}
	t2 := [3]float64{cx + hx, by1, cz + hz}
	t3 := [3]float64{cx - hx, by1, cz + hz}
	if rightVis {
		drawChart3DQuadProjection(proj, b1, b2, t2, t1, facePaint(SolidScenePaint(sideCol)), edgeStroke, out)
	} else if leftVis {
		drawChart3DQuadProjection(proj, b3, b0, t0, t3, facePaint(SolidScenePaint(sideCol)), edgeStroke, out)
	}
	drawChart3DQuadProjection(proj, b0, b1, t1, t0, facePaint(SolidScenePaint(baseCol)), edgeStroke, out)
	if isTrunc && ((!isNeg && topVis) || (isNeg && botVis)) {
		drawChart3DQuadProjection(proj, t0, t1, t2, t3, facePaint(SolidScenePaint(topCol)), edgeStroke, out)
	}
}

// findChartSeriesAxis 查找图表空间中绑定的深度系列轴(serAx)
// 入参: cs 图表空间模型指针, pl 当前子图指针
// 返回: *chartAxis 找到的serAx指针，未找到返回nil
func findChartSeriesAxis(cs *chartSpace, pl *chartPlot) *chartAxis {
	if cs == nil {
		return nil
	}
	if pl != nil {
		for _, id := range pl.axIDs {
			if ax := cs.axes[id]; ax != nil && ax.kind == "serAx" {
				return ax
			}
		}
	}
	for _, id := range cs.axisOrder {
		if ax := cs.axes[id]; ax != nil && ax.kind == "serAx" {
			return ax
		}
	}
	return nil
}

// drawChart3DAxisLabels 沿三维透视墙体边缘绘制数值轴、分类轴及深度系列轴(serAx)的刻度线、刻度标签与轴标题
// 入参: cs 图表空间模型指针, proj 三维投影器, pl 子图结构指针, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度, ySc Y轴刻度, isHBar 是否水平条形图, hasDepthSeries 是否按Z深度分排系列, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChart3DAxisLabels(cs *chartSpace, proj chart3DProjector, pl *chartPlot, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, isHBar, hasDepthSeries bool, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	if xAx == nil && yAx == nil {
		return
	}
	valAx := yAx
	valSc := ySc
	catAx := xAx
	catSc := xSc
	if isHBar {
		valAx = xAx
		valSc = xSc
		catAx = yAx
		catSc = ySc
	}
	cats := chartPlotCategories(pl)
	nCat := len(cats)
	defCol := rgb8Color(0x59, 0x59, 0x59)
	sideX, frontX, _, backZ, frontZ, _ := proj.wallSides()
	fl00, _ := proj.project(sideX, 0, frontZ)
	fl10, _ := proj.project(frontX, 0, frontZ)
	fl01, _ := proj.project(sideX, 0, backZ)
	vertRight := fl00.X > fl10.X+1e-6 || (math.Abs(fl00.X-fl10.X) <= 1e-6 && fl00.X > fl01.X)
	vertHAl := "r"
	vertOffX := -5.0
	vertTitleOffX := -24.0
	vertTitleRot := -90.0
	if vertRight {
		vertHAl = "l"
		vertOffX = 5.0
		vertTitleOffX = 24.0
		vertTitleRot = 90.0
	}
	if valAx != nil && !valAx.deleted && valAx.tickLblPos != "none" {
		fams, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, valAx.txPr, chartDefaultAxisPt, false, defCol, theme, clrMap)
		dispDiv, dispLbl := chartAxisDispUnitDivisorAndLabel(valAx)
		for _, tv := range valSc.ticks {
			if !isFiniteFloat(tv) {
				continue
			}
			t := mapChartAxisNorm(tv, valSc)
			if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
				continue
			}
			lbl := formatChartNumberWithDate1904(tv/dispDiv, valAx.numFmt, cs.date1904)
			if isHBar {
				p, _ := proj.project(t, 0, frontZ)
				chartDrawTextAligned(lbl, p.X, p.Y+5.0, "ctr", "top", rot, fams, sz, bold, italic, col, fonts, out)
			} else {
				p, _ := proj.project(sideX, t, frontZ)
				chartDrawTextAligned(lbl, p.X+vertOffX, p.Y, vertHAl, "mid", rot, fams, sz, bold, italic, col, fonts, out)
			}
		}
		if dispLbl != "" && !isHBar {
			pTop, _ := proj.project(sideX, 1, frontZ)
			chartDrawTextAligned(dispLbl, pTop.X+vertOffX, pTop.Y-4.0, vertHAl, "bot", 0, fams, sz*0.9, bold, italic, col, fonts, out)
		}
		if valAx.title != nil && strings.TrimSpace(valAx.title.text) != "" {
			tf, tsz, tb, ti, tc, _ := chartResolveTextStyle(cs.txPr, valAx.title.txPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			if isHBar {
				pMid, _ := proj.project(0.5, 0, frontZ)
				chartDrawTextAligned(valAx.title.text, pMid.X, pMid.Y+sz*1.8+8.0, "ctr", "top", 0, tf, tsz, tb, ti, tc, fonts, out)
			} else {
				pMid, _ := proj.project(sideX, 0.5, frontZ)
				chartDrawTextAligned(valAx.title.text, pMid.X+vertTitleOffX, pMid.Y, "ctr", "mid", vertTitleRot, tf, tsz, tb, ti, tc, fonts, out)
			}
		}
	}
	if catAx != nil && !catAx.deleted && catAx.tickLblPos != "none" {
		fams, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, catAx.txPr, chartDefaultAxisPt, false, defCol, theme, clrMap)
		if catSc.isDate {
			fmtCode := catAx.numFmt
			if catSc.dateFmt != "" {
				fmtCode = catSc.dateFmt
			}
			for _, tv := range catSc.ticks {
				if !isFiniteFloat(tv) {
					continue
				}
				t := mapChartAxisNorm(tv, catSc)
				if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
					continue
				}
				lbl := formatChartNumberWithDate1904(tv, fmtCode, catSc.date1904)
				if isHBar {
					p, _ := proj.project(sideX, t, frontZ)
					chartDrawTextAligned(lbl, p.X+vertOffX, p.Y, vertHAl, "mid", rot, fams, sz, bold, italic, col, fonts, out)
				} else {
					p, _ := proj.project(t, 0, frontZ)
					chartDrawTextAligned(lbl, p.X, p.Y+5.0, "ctr", "top", rot, fams, sz, bold, italic, col, fonts, out)
				}
			}
		} else if nCat > 0 {
			step := 1
			if catAx.tickLblSkip > 1 {
				step = catAx.tickLblSkip
			}
			for ci := 0; ci < nCat; ci += step {
				t := (float64(ci) + 0.5) / float64(nCat)
				if pl.kind == "area3DChart" && nCat > 1 {
					t = float64(ci) / float64(nCat-1)
				}
				if catSc.reversed {
					t = 1.0 - t
				}
				lbl := cats[ci]
				if isHBar {
					p, _ := proj.project(sideX, t, frontZ)
					chartDrawTextAligned(lbl, p.X+vertOffX, p.Y, vertHAl, "mid", rot, fams, sz, bold, italic, col, fonts, out)
				} else {
					p, _ := proj.project(t, 0, frontZ)
					chartDrawTextAligned(lbl, p.X, p.Y+5.0, "ctr", "top", rot, fams, sz, bold, italic, col, fonts, out)
				}
			}
		}
		if catAx.title != nil && strings.TrimSpace(catAx.title.text) != "" {
			tf, tsz, tb, ti, tc, _ := chartResolveTextStyle(cs.txPr, catAx.title.txPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			if isHBar {
				pMid, _ := proj.project(sideX, 0.5, frontZ)
				chartDrawTextAligned(catAx.title.text, pMid.X+vertTitleOffX, pMid.Y, "ctr", "mid", vertTitleRot, tf, tsz, tb, ti, tc, fonts, out)
			} else {
				pMid, _ := proj.project(0.5, 0, frontZ)
				chartDrawTextAligned(catAx.title.text, pMid.X, pMid.Y+sz*1.8+8.0, "ctr", "top", 0, tf, tsz, tb, ti, tc, fonts, out)
			}
		}
	}
	serAx := findChartSeriesAxis(cs, pl)
	if hasDepthSeries && len(pl.series) > 0 && (serAx == nil || (!serAx.deleted && serAx.tickLblPos != "none")) {
		var sTx chartTextStyle
		step := 1
		if serAx != nil {
			sTx = serAx.txPr
			if serAx.tickLblSkip > 1 {
				step = serAx.tickLblSkip
			}
		}
		fams, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, sTx, chartDefaultAxisPt*0.92, false, defCol, theme, clrMap)
		nSer := len(pl.series)
		edgeX := frontX
		hAl := "l"
		offX := 5.0
		if fl10.X < fl00.X-1e-6 || (math.Abs(fl10.X-fl00.X) <= 1e-6 && proj.sinY < 0) {
			hAl = "r"
			offX = -5.0
		}
		for si := 0; si < nSer; si += step {
			lbl := pl.series[si].name
			if lbl == "" {
				lbl = fmt.Sprintf("S%d", si+1)
			}
			nz := (float64(si) + 0.5) / float64(nSer)
			if serAx != nil && serAx.orientation == "maxMin" {
				nz = 1.0 - nz
			}
			p, _ := proj.project(edgeX, 0, nz)
			chartDrawTextAligned(lbl, p.X+offX, p.Y+2.0, hAl, "mid", rot, fams, sz, bold, italic, col, fonts, out)
		}
		if serAx != nil && serAx.title != nil && strings.TrimSpace(serAx.title.text) != "" {
			tf, tsz, tb, ti, tc, _ := chartResolveTextStyle(cs.txPr, serAx.title.txPr, chartDefaultAxisPt+0.5, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			pMid, _ := proj.project(edgeX, 0, 0.5)
			chartDrawTextAligned(serAx.title.text, pMid.X+offX*3.0, pMid.Y+sz*1.6, hAl, "top", 0, tf, tsz, tb, ti, tc, fonts, out)
		}
	}
}

// drawChart3DErrBars 在三维投影空间沿指定Z深度平面绘制系列的误差线与端帽
// 入参: proj 三维投影器, ser 数据系列指针, eb 误差线配置, nxVals 归一化X数组, validMask 有效掩码, baseVals 基准数值数组, errDivisors 百分比堆叠除数, valSc 数值轴刻度, nz 深度平面坐标, isHBar 是否水平条形图, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func drawChart3DErrBars(proj chart3DProjector, ser *chartSeries, eb chartErrBars, nxVals []float64, validMask []bool, baseVals []float64, errDivisors []float64, valSc chartAxisScale, nz float64, isHBar bool, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	st := chartResolveStroke(eb.hasSP, eb.spPr, rgb8Color(0x40, 0x40, 0x40), 0.85, theme, clrMap)
	if st == nil {
		return
	}
	plus, minus := computeChartErrValues(ser, eb)
	stdMean, useStdMean := chartSeriesErrMean(ser, eb)
	srcVals := ser.vals
	if eb.dir == "x" && len(ser.xVals) > 0 {
		srcVals = ser.xVals
	}
	const capLen = 3.0
	var pb gfxgo.PathBuilder
	for i := 0; i < len(nxVals) && i < len(baseVals); i++ {
		if i < len(validMask) && !validMask[i] {
			continue
		}
		bv := baseVals[i]
		if useStdMean {
			center := stdMean
			if i < len(srcVals) {
				center = bv - srcVals[i] + stdMean
			}
			if len(errDivisors) > i && errDivisors[i] > 1e-12 {
				center = stdMean / errDivisors[i]
			}
			bv = center
		}
		pDelta, mDelta := 0.0, 0.0
		if i < len(plus) {
			pDelta = plus[i]
		}
		if i < len(minus) {
			mDelta = minus[i]
		}
		if len(errDivisors) > i && errDivisors[i] > 1e-12 {
			pDelta /= errDivisors[i]
			mDelta /= errDivisors[i]
		}
		vLo := bv
		vHi := bv
		if eb.barType != "plus" {
			vLo = bv - mDelta
		}
		if eb.barType != "minus" {
			vHi = bv + pDelta
		}
		tLo := clamp01(mapChartAxisNorm(vLo, valSc))
		tHi := clamp01(mapChartAxisNorm(vHi, valSc))
		var pt0, pt1 gfxgo.Point
		if isHBar {
			pt0, _ = proj.project(tLo, nxVals[i], nz)
			pt1, _ = proj.project(tHi, nxVals[i], nz)
		} else {
			pt0, _ = proj.project(nxVals[i], tLo, nz)
			pt1, _ = proj.project(nxVals[i], tHi, nz)
		}
		pb.MoveTo(pt0)
		pb.LineTo(pt1)
		if !eb.noEndCap {
			dx, dy := pt1.X-pt0.X, pt1.Y-pt0.Y
			dist := math.Hypot(dx, dy)
			if dist > 1e-4 {
				px, py := -dy/dist*capLen, dx/dist*capLen
				if eb.barType != "plus" {
					pb.MoveTo(gfxgo.Pt(pt0.X-px, pt0.Y-py))
					pb.LineTo(gfxgo.Pt(pt0.X+px, pt0.Y+py))
				}
				if eb.barType != "minus" {
					pb.MoveTo(gfxgo.Pt(pt1.X-px, pt1.Y-py))
					pb.LineTo(gfxgo.Pt(pt1.X+px, pt1.Y+py))
				}
			}
		}
	}
	if gp := pb.Build(); !gp.Empty() {
		*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: gp, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1}})
	}
}

// drawChartTrendline3D 在三维投影空间沿指定Z深度平面拟合绘制趋势线曲线与自定义标签
// 入参: cs 图表空间模型指针, proj 三维投影器, tr 趋势线配置, pts 样本点切片, nCat 分类总数, catSc 分类轴刻度, valSc 数值轴刻度, nz 深度平面坐标, isCatX 自变量轴是否为离散分类轴, isHBar 是否水平条形图, isArea 是否按面积图边界对齐, plotRect 绘图区矩形, baseCol 默认线条颜色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartTrendline3D(cs *chartSpace, proj chart3DProjector, tr chartTrendline, pts []chartPoint2D, nCat int, catSc, valSc chartAxisScale, nz float64, isCatX, isHBar, isArea bool, plotRect gfxgo.Rect, baseCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	mapPt := func(xv, yv float64) gfxgo.Point {
		var tx float64
		if isCatX {
			if isArea {
				if nCat <= 1 {
					tx = 0.5
				} else {
					tx = (xv - 1.0) / float64(nCat-1)
				}
			} else {
				tx = (xv - 0.5) / float64(nCat)
			}
			if catSc.reversed {
				tx = 1.0 - tx
			}
			tx = clamp01(tx)
		} else {
			tx = clamp01(mapChartAxisNorm(xv, catSc))
		}
		ty := clamp01(mapChartAxisNorm(yv, valSc))
		if isHBar {
			p, _ := proj.project(ty, tx, nz)
			return p
		}
		p, _ := proj.project(tx, ty, nz)
		return p
	}
	drawChartTrendlineMapped(cs, tr, pts, mapPt, plotRect, baseCol, theme, clrMap, fonts, out, out)
}

// renderBar3DPlot 接入chart3DProjector以真实三维透视投影与画家算法排序渲染3D柱形/条形图并支持standard沿Z轴分排模式
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderBar3DPlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	renderBar3DPlotEx(cs, pl, serOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, true, true, theme, clrMap, fonts, out)
}

// renderBar3DPlotEx 按需控制墙体与轴标签绘制开关以真实三维透视投影渲染3D柱形/条形图
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, drawWalls 是否绘制墙体, drawAxisLabels 是否绘制三维轴标签, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderBar3DPlotEx(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, drawWalls, drawAxisLabels bool, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
	}
	isHBar := isChartHorizontalBar(pl)
	isStandard := pl.grouping == "standard"
	isStacked := pl.grouping == "stacked" || pl.grouping == "percentStacked"
	isPct := pl.grouping == "percentStacked"
	catSc := xSc
	valSc := ySc
	valAx := yAx
	if isHBar {
		catSc = ySc
		valSc = xSc
		valAx = xAx
	}
	cats := chartPlotCategories(pl)
	proj := newChart3DProjector(cs.view3D, plotRect)
	if drawWalls {
		proj.drawWallsForAxis(cs, valSc, isHBar, theme, clrMap, out)
	}
	serAx := findChartSeriesAxis(cs, pl)
	serReversed := serAx != nil && serAx.orientation == "maxMin"
	gapRatio := pl.gapWidth / 100.0
	if gapRatio < 0 {
		gapRatio = 0
	}
	catTotals := make([]float64, nCat)
	if isPct {
		for ci := 0; ci < nCat; ci++ {
			sum := 0.0
			for si := range pl.series {
				if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
					sum += math.Abs(pl.series[si].vals[ci])
				}
			}
			catTotals[ci] = sum
		}
	}
	type bar3DCell struct {
		si, ci                       int
		nx0, nx1, ny0, ny1, nz0, nz1 float64
		depth                        float64
		rawVal, v1                   float64
		fillCol                      gfxgo.Color
		hasFill                      bool
		hasSP                        bool
		sp                           dmlShapeProps
		rlbl                         chartResolvedDataLabel
	}
	posBase := make([]float64, nCat)
	negBase := make([]float64, nCat)
	cells := make([]bar3DCell, 0, nSer*nCat)
	trendPtsBySer := make([][]chartPoint2D, nSer)
	errNXBySer := make([][]float64, nSer)
	errValidBySer := make([][]bool, nSer)
	errBaseBySer := make([][]float64, nSer)
	serZMid := make([]float64, nSer)
	catSlot := 1.0 / float64(nCat)
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		errNXBySer[si] = make([]float64, nCat)
		errValidBySer[si] = make([]bool, nCat)
		errBaseBySer[si] = make([]float64, nCat)
		z0, z1 := 0.22, 0.78
		if isStandard {
			zStep := 1.0 / float64(nSer)
			zW := zStep * 0.62
			zMid := (float64(si) + 0.5) * zStep
			if serReversed {
				zMid = 1.0 - zMid
			}
			z0 = math.Max(0.02, zMid-zW*0.5)
			z1 = math.Min(0.98, zMid+zW*0.5)
		}
		serZMid[si] = (z0 + z1) * 0.5
		for ci := 0; ci < nCat; ci++ {
			if ci >= len(ser.vals) || (ci < len(ser.valValid) && !ser.valValid[ci]) {
				continue
			}
			rawVal := ser.vals[ci]
			v := rawVal
			if isPct {
				if catTotals[ci] > 0 {
					v = rawVal / catTotals[ci]
				} else {
					v = 0
				}
			}
			v0, v1 := 0.0, v
			if isStacked {
				if v >= 0 {
					v0 = posBase[ci]
					v1 = v0 + v
					posBase[ci] = v1
				} else {
					v0 = negBase[ci]
					v1 = v0 + v
					negBase[ci] = v1
				}
			}
			if valSc.logBase >= 2 {
				if v1 <= 0 {
					continue
				}
				if v0 <= 0 {
					v0 = valSc.min
				}
			}
			catT := clamp01(chartCategoryPointNorm(ser, pl, ci, nCat, catSc, false))
			var c0, c1 float64
			if isStandard || isStacked {
				bw := catSlot / (1.0 + gapRatio)
				c0 = clamp01(catT - bw*0.5)
				c1 = clamp01(catT + bw*0.5)
			} else {
				bw := catSlot / (float64(nSer) + gapRatio)
				span := bw * float64(nSer)
				start := catT - span*0.5 + float64(si)*bw
				c0 = clamp01(start)
				c1 = clamp01(start + bw)
			}
			t0Raw := mapChartAxisNorm(v0, valSc)
			t1Raw := mapChartAxisNorm(v1, valSc)
			if (t0Raw < 0 && t1Raw < 0) || (t0Raw > 1 && t1Raw > 1) {
				continue
			}
			t0 := clamp01(t0Raw)
			t1 := clamp01(t1Raw)
			var nx0, nx1, ny0, ny1 float64
			if isHBar {
				nx0, nx1 = math.Min(t0, t1), math.Max(t0, t1)
				ny0, ny1 = c0, c1
			} else {
				nx0, nx1 = c0, c1
				ny0, ny1 = math.Min(t0, t1), math.Max(t0, t1)
			}
			errNXBySer[si][ci] = (c0 + c1) * 0.5
			errValidBySer[si][ci] = true
			errBaseBySer[si][ci] = v1
			ptCol := baseCol
			if pl.varyColors && nSer == 1 {
				ptCol = chartPaletteColorStyled(ci, cs.colorStyle, theme, clrMap, cs.styleID)
			}
			hasSP := ser.hasSP
			sp := ser.spPr
			if dp, ok := ser.dPts[ci]; ok && dp.hasSP {
				hasSP = true
				sp = dp.spPr
			}
			hasSP, sp, ptCol, _ = chartResolveNegativeInvertSP(ser, ci, rawVal, hasSP, sp, ptCol)
			fillCol, hasFill := chartResolveFillColor(hasSP, sp, ptCol, theme, clrMap)
			_, depth := proj.project((nx0+nx1)*0.5, (ny0+ny1)*0.5, (z0+z1)*0.5)
			txVal := float64(ci + 1)
			if catSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, catSc.date1904); ok {
					txVal = dv
				}
			}
			trendPtsBySer[si] = append(trendPtsBySer[si], chartPoint2D{x: txVal, y: v1})
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			valFmt := ""
			if valAx != nil {
				valFmt = valAx.numFmt
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, cats[ci], rawVal, pct, 0, false, valFmt, cs.date1904)
			cells = append(cells, bar3DCell{
				si: si, ci: ci,
				nx0: nx0, nx1: nx1, ny0: ny0, ny1: ny1, nz0: z0, nz1: z1,
				depth: depth, rawVal: rawVal, v1: v1,
				fillCol: fillCol, hasFill: hasFill, hasSP: hasSP, sp: sp, rlbl: rlbl,
			})
		}
	}
	sort.SliceStable(cells, func(i, j int) bool {
		if math.Abs(cells[i].depth-cells[j].depth) > 1e-6 {
			return cells[i].depth > cells[j].depth
		}
		if cells[i].si != cells[j].si {
			if serReversed {
				return cells[i].si < cells[j].si
			}
			return cells[i].si > cells[j].si
		}
		if catSc.reversed {
			return cells[i].ci > cells[j].ci
		}
		return cells[i].ci < cells[j].ci
	})
	for _, cell := range cells {
		hasStroke := cell.hasSP && cell.sp.Stroke.HasLine && !cell.sp.Stroke.NoFill
		if cell.hasFill || hasStroke {
			drawProjectedBar3D(proj, cell.nx0, cell.nx1, cell.ny0, cell.ny1, cell.nz0, cell.nz1, cell.fillCol, cell.hasFill, cell.hasSP, cell.sp, pl.shape3D, isHBar, (cell.rawVal < 0) != valSc.reversed, theme, clrMap, out)
		}
		if cell.rlbl.text != "" {
			var anc gfxgo.Point
			hAl, vAl := "ctr", "bot"
			if isHBar {
				isLeft := (cell.rawVal < 0) != valSc.reversed
				tx := cell.nx1
				if isLeft {
					tx = cell.nx0
				}
				pFront, _ := proj.project(tx, (cell.ny0+cell.ny1)*0.5, cell.nz0)
				pBack, _ := proj.project(tx, (cell.ny0+cell.ny1)*0.5, cell.nz1)
				vAl = "mid"
				if isLeft {
					anc = pFront
					if pBack.X < anc.X {
						anc = pBack
					}
					hAl = "r"
					anc.X -= 4.0
				} else {
					anc = pFront
					if pBack.X > anc.X {
						anc = pBack
					}
					hAl = "l"
					anc.X += 4.0
				}
			} else {
				isDown := (cell.rawVal < 0) != valSc.reversed
				ty := cell.ny1
				if isDown {
					ty = cell.ny0
					vAl = "top"
				}
				pFront, _ := proj.project((cell.nx0+cell.nx1)*0.5, ty, cell.nz0)
				pBack, _ := proj.project((cell.nx0+cell.nx1)*0.5, ty, cell.nz1)
				if !isDown {
					anc = pFront
					if pBack.Y < anc.Y {
						anc = pBack
					}
					anc.Y -= 3.0
				} else {
					anc = pFront
					if pBack.Y > anc.Y {
						anc = pBack
					}
					anc.Y += 3.0
				}
			}
			drawChartPointDataLabelResolved(cs, labelPlacer, cell.rlbl, cell.fillCol, anc, anc.X, anc.Y, hAl, vAl, theme, clrMap, fonts, out)
		}
	}
	var errDivs []float64
	if isPct {
		errDivs = catTotals
	}
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		for _, eb := range ser.errBars {
			drawChart3DErrBars(proj, ser, eb, errNXBySer[si], errValidBySer[si], errBaseBySer[si], errDivs, valSc, serZMid[si], isHBar, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline3D(cs, proj, tr, trendPtsBySer[si], nCat, catSc, valSc, serZMid[si], !catSc.isDate, isHBar, false, plotRect, baseCol, theme, clrMap, fonts, out)
		}
	}
	if drawAxisLabels {
		drawChart3DAxisLabels(cs, proj, pl, xAx, yAx, xSc, ySc, isHBar, isStandard, theme, clrMap, fonts, out)
	}
}

// renderLine3DPlot 完整渲染line3DChart立体折线彩带、Marker、数据标签、误差线、趋势线及三维墙体透视坐标轴与深度系列轴
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderLine3DPlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	renderLine3DPlotEx(cs, pl, serOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, true, true, theme, clrMap, fonts, out)
}

// renderLine3DPlotEx 按需控制墙体与轴标签绘制开关完整渲染line3DChart立体折线彩带与分析元素
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, drawWalls 是否绘制墙体, drawAxisLabels 是否绘制三维轴标签, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderLine3DPlotEx(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, drawWalls, drawAxisLabels bool, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
	}
	proj := newChart3DProjector(cs.view3D, plotRect)
	if drawWalls {
		proj.drawWalls(cs, ySc, theme, clrMap, out)
	}
	serAx := findChartSeriesAxis(cs, pl)
	serReversed := serAx != nil && serAx.orientation == "maxMin"
	blanks := strings.TrimSpace(cs.dispBlanksAs)
	if blanks == "" {
		blanks = "gap"
	}
	isStacked := pl.grouping == "stacked" || pl.grouping == "percentStacked"
	isPct := pl.grouping == "percentStacked"
	cats := chartPlotCategories(pl)
	catTotals := make([]float64, nCat)
	if isPct {
		for ci := 0; ci < nCat; ci++ {
			sum := 0.0
			for si := range pl.series {
				if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
					sum += math.Abs(pl.series[si].vals[ci])
				}
			}
			catTotals[ci] = sum
		}
	}
	plotVals := make([][]float64, nSer)
	plotValid := make([][]bool, nSer)
	acc := make([]float64, nCat)
	for si := range pl.series {
		ser := &pl.series[si]
		plotVals[si] = make([]float64, nCat)
		plotValid[si] = make([]bool, nCat)
		for ci := 0; ci < nCat; ci++ {
			valid := ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci])
			v := 0.0
			if valid {
				v = ser.vals[ci]
			} else if blanks == "zero" {
				valid = true
			} else {
				continue
			}
			if isPct {
				if catTotals[ci] > 0 {
					v /= catTotals[ci]
				} else {
					v = 0
				}
			}
			if isStacked {
				acc[ci] += v
				v = acc[ci]
			}
			plotVals[si][ci] = v
			plotValid[si][ci] = true
		}
	}
	var errDivs []float64
	if isPct {
		errDivs = catTotals
	}
	valFmt := ""
	if yAx != nil {
		valFmt = yAx.numFmt
	}
	zStep := 1.0 / float64(nSer)
	ribbonDepth := zStep * 0.42
	for zSlot := nSer - 1; zSlot >= 0; zSlot-- {
		si := zSlot
		if serReversed {
			si = nSer - 1 - zSlot
		}
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		fillCol := baseCol
		hasExplicitFill := ser.hasSP && ser.spPr.Fill.Kind != dmlFillInherit && ser.spPr.Fill.Kind != dmlFillNone
		if hasExplicitFill {
			fillCol, _ = chartResolveFillColor(true, ser.spPr, baseCol, theme, clrMap)
		}
		var serStroke *SceneStroke
		if ser.hasSP && ser.spPr.Stroke.HasLine && !ser.spPr.Stroke.NoFill {
			serStroke = chartResolveStroke(true, ser.spPr, fillCol, 0.75, theme, clrMap)
			if !hasExplicitFill && serStroke != nil && serStroke.Paint.Kind == ScenePaintSolid {
				fillCol = serStroke.Paint.Color
			}
		}
		topCol := adjustColorForGeomFillMode(fillCol, "lightenLess")
		edgeStroke := &SceneStroke{Paint: SolidScenePaint(fillCol), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
		if serStroke != nil {
			edgeStroke = serStroke
		}
		z0 := float64(zSlot)*zStep + zStep*0.25
		z1 := math.Min(z0+ribbonDepth, 1.0)
		zMid := (z0 + z1) * 0.5
		type ptPair struct {
			front gfxgo.Point
			back  gfxgo.Point
			depth float64
		}
		var seg []ptPair
		flush := func() {
			if len(seg) < 2 {
				seg = seg[:0]
				return
			}
			type ribbonQuad struct {
				i     int
				depth float64
			}
			quads := make([]ribbonQuad, len(seg)-1)
			for i := 0; i+1 < len(seg); i++ {
				quads[i] = ribbonQuad{i: i, depth: (seg[i].depth + seg[i+1].depth) * 0.5}
			}
			sort.SliceStable(quads, func(a, b int) bool { return quads[a].depth > quads[b].depth })
			for _, q := range quads {
				i := q.i
				var qpb gfxgo.PathBuilder
				qpb.MoveTo(seg[i].front)
				qpb.LineTo(seg[i+1].front)
				qpb.LineTo(seg[i+1].back)
				qpb.LineTo(seg[i].back)
				qpb.Close()
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     qpb.Build(),
						Fill:     SolidScenePaint(topCol),
						FillRule: gfxgo.FillNonZero,
						Stroke:   edgeStroke,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
			}
			seg = seg[:0]
		}
		nxArr := make([]float64, nCat)
		frontPts := make([]gfxgo.Point, nCat)
		var trendPts []chartPoint2D
		var dropPB gfxgo.PathBuilder
		for ci := 0; ci < nCat; ci++ {
			if !plotValid[si][ci] {
				if blanks != "span" {
					flush()
				}
				continue
			}
			nx := clamp01(chartCategoryPointNorm(ser, pl, ci, nCat, xSc, chartPlotUsesMidCat(pl, yAx)))
			nxArr[ci] = nx
			ny := clamp01(mapChartAxisNorm(plotVals[si][ci], ySc))
			pf, df := proj.project(nx, ny, z0)
			pb, db := proj.project(nx, ny, z1)
			frontPts[ci] = pf
			if pl.hasDropLines {
				pBase, _ := proj.project(nx, 0, z0)
				dropPB.MoveTo(pf)
				dropPB.LineTo(pBase)
			}
			seg = append(seg, ptPair{front: pf, back: pb, depth: (df + db) * 0.5})
			txVal := float64(ci + 1)
			if xSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, xSc.date1904); ok {
					txVal = dv
				}
			}
			trendPts = append(trendPts, chartPoint2D{x: txVal, y: plotVals[si][ci]})
		}
		if pl.hasDropLines {
			if dp := dropPB.Build(); !dp.Empty() {
				if dlSt := chartResolveStroke(pl.dropLinesSP.Stroke.HasLine, pl.dropLinesSP, rgb8Color(0x59, 0x59, 0x59), 0.75, theme, clrMap); dlSt != nil {
					*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: dp, Stroke: dlSt, Matrix: gfxgo.Identity(), Opacity: 1}})
				}
			}
		}
		flush()
		mkSym := "none"
		mkSize := chartDefaultMarkerPt
		if ser.marker != nil {
			mkSym = ser.marker.symbol
			if ser.marker.size > 0 {
				mkSize = ser.marker.size
			}
		} else if pl.markerDefault {
			mkSym = "auto"
		}
		if mkSym == "auto" {
			mkSym = chartAutoMarkers[(serOffset+si)%len(chartAutoMarkers)]
		}
		for ci := 0; ci < nCat; ci++ {
			if !plotValid[si][ci] {
				continue
			}
			pt := frontPts[ci]
			ptSym := mkSym
			ptSize := mkSize
			mkCol := fillCol
			mkStroke := gfxgo.White
			mkStrokeW := 0.6
			if ser.marker != nil && ser.marker.hasSP {
				if c, has := chartResolveFillColor(true, ser.marker.spPr, mkCol, theme, clrMap); has {
					mkCol = c
				}
				if mst := chartResolveStroke(true, ser.marker.spPr, mkStroke, 0, theme, clrMap); mst != nil && mst.Paint.Kind == ScenePaintSolid {
					mkStroke = mst.Paint.Color
					mkStrokeW = mst.Width
				}
			}
			if dp, ok := ser.dPts[ci]; ok {
				if dp.marker != nil {
					ptSym = dp.marker.symbol
					if dp.marker.size > 0 {
						ptSize = dp.marker.size
					}
				}
				if dp.hasSP {
					if c, has := chartResolveFillColor(true, dp.spPr, mkCol, theme, clrMap); has {
						mkCol = c
					}
				}
			}
			if ptSym != "" && ptSym != "none" {
				drawChartMarker(ptSym, pt, ptSize, mkCol, mkStroke, mkStrokeW, out)
			}
			rawVal := 0.0
			if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
				rawVal = ser.vals[ci]
			}
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			catName := ""
			if ci < len(cats) {
				catName = cats[ci]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, catName, rawVal, pct, 0, false, valFmt, cs.date1904)
			if rlbl.text != "" {
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, mkCol, pt, pt.X, pt.Y-ptSize*0.6-3.0, "ctr", "bot", theme, clrMap, fonts, out)
			}
		}
		for _, eb := range ser.errBars {
			drawChart3DErrBars(proj, ser, eb, nxArr, plotValid[si], plotVals[si], errDivs, ySc, zMid, false, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline3D(cs, proj, tr, trendPts, nCat, xSc, ySc, zMid, !xSc.isDate, false, false, plotRect, baseCol, theme, clrMap, fonts, out)
		}
	}
	if drawAxisLabels {
		drawChart3DAxisLabels(cs, proj, pl, xAx, yAx, xSc, ySc, false, true, theme, clrMap, fonts, out)
	}
}

// renderArea3DPlot 完整渲染area3DChart立体面积块、数据标签、Marker、误差线、趋势线及三维墙体透视坐标轴与深度系列轴
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderArea3DPlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	renderArea3DPlotEx(cs, pl, serOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, true, true, theme, clrMap, fonts, out)
}

// renderArea3DPlotEx 按需控制墙体与轴标签绘制开关完整渲染area3DChart立体面积块与分析元素
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, drawWalls 是否绘制墙体, drawAxisLabels 是否绘制三维轴标签, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderArea3DPlotEx(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, drawWalls, drawAxisLabels bool, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat < 2 {
		return
	}
	proj := newChart3DProjector(cs.view3D, plotRect)
	if drawWalls {
		proj.drawWalls(cs, ySc, theme, clrMap, out)
	}
	serAx := findChartSeriesAxis(cs, pl)
	serReversed := serAx != nil && serAx.orientation == "maxMin"
	isStacked := pl.grouping == "stacked" || pl.grouping == "percentStacked"
	isPct := pl.grouping == "percentStacked"
	cats := chartPlotCategories(pl)
	catTotals := make([]float64, nCat)
	if isPct {
		for ci := 0; ci < nCat; ci++ {
			sum := 0.0
			for si := range pl.series {
				if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
					sum += math.Abs(pl.series[si].vals[ci])
				}
			}
			catTotals[ci] = sum
		}
	}
	topVals := make([][]float64, nSer)
	botVals := make([][]float64, nSer)
	validMask := make([][]bool, nSer)
	prevTop := make([]float64, nCat)
	for si := range pl.series {
		ser := &pl.series[si]
		topVals[si] = make([]float64, nCat)
		botVals[si] = make([]float64, nCat)
		validMask[si] = make([]bool, nCat)
		for ci := 0; ci < nCat; ci++ {
			v := 0.0
			if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
				v = ser.vals[ci]
				validMask[si][ci] = true
			}
			if isPct {
				if catTotals[ci] > 0 {
					v /= catTotals[ci]
				} else {
					v = 0
				}
			}
			if isStacked {
				botVals[si][ci] = prevTop[ci]
				prevTop[ci] += v
				topVals[si][ci] = prevTop[ci]
			} else {
				botVals[si][ci] = 0
				topVals[si][ci] = v
			}
		}
	}
	var errDivs []float64
	if isPct {
		errDivs = catTotals
	}
	valFmt := ""
	if yAx != nil {
		valFmt = yAx.numFmt
	}
	zStep := 1.0 / float64(nSer)
	depth := zStep * 0.6
	drawSeries := func(si int, z0, z1 float64) {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		fillCol, hasFill := chartResolveFillColor(ser.hasSP, ser.spPr, baseCol, theme, clrMap)
		if !hasFill {
			return
		}
		topCol := adjustColorForGeomFillMode(fillCol, "lightenLess")
		sideCol := adjustColorForGeomFillMode(fillCol, "darkenLess")
		frontTop := make([]gfxgo.Point, nCat)
		backTop := make([]gfxgo.Point, nCat)
		frontBot := make([]gfxgo.Point, nCat)
		backBot := make([]gfxgo.Point, nCat)
		topDepths := make([]float64, nCat)
		nxArr := make([]float64, nCat)
		var trendPts []chartPoint2D
		for ci := 0; ci < nCat; ci++ {
			nx := clamp01(chartCategoryPointNorm(ser, pl, ci, nCat, xSc, chartPlotUsesMidCat(pl, yAx)))
			nxArr[ci] = nx
			nyTop := clamp01(mapChartAxisNorm(topVals[si][ci], ySc))
			nyBot := clamp01(mapChartAxisNorm(botVals[si][ci], ySc))
			var df, db float64
			frontTop[ci], df = proj.project(nx, nyTop, z0)
			backTop[ci], db = proj.project(nx, nyTop, z1)
			topDepths[ci] = (df + db) * 0.5
			frontBot[ci], _ = proj.project(nx, nyBot, z0)
			backBot[ci], _ = proj.project(nx, nyBot, z1)
			if validMask[si][ci] {
				txVal := float64(ci + 1)
				if xSc.isDate {
					if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, xSc.date1904); ok {
						txVal = dv
					}
				}
				trendPts = append(trendPts, chartPoint2D{x: txVal, y: topVals[si][ci]})
			}
		}
		type topStrip struct {
			i     int
			depth float64
		}
		strips := make([]topStrip, nCat-1)
		for i := 0; i+1 < nCat; i++ {
			strips[i] = topStrip{i: i, depth: (topDepths[i] + topDepths[i+1]) * 0.5}
		}
		sort.SliceStable(strips, func(a, b int) bool { return strips[a].depth > strips[b].depth })
		for _, stp := range strips {
			i := stp.i
			var tpb gfxgo.PathBuilder
			tpb.MoveTo(frontTop[i])
			tpb.LineTo(frontTop[i+1])
			tpb.LineTo(backTop[i+1])
			tpb.LineTo(backTop[i])
			tpb.Close()
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: tpb.Build(), Fill: SolidScenePaint(topCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		sideIdx := nCat - 1
		if (proj.sinY >= 0 && xSc.reversed) || (proj.sinY < 0 && !xSc.reversed) {
			sideIdx = 0
		}
		var spb gfxgo.PathBuilder
		spb.MoveTo(frontTop[sideIdx])
		spb.LineTo(backTop[sideIdx])
		spb.LineTo(backBot[sideIdx])
		spb.LineTo(frontBot[sideIdx])
		spb.Close()
		*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: spb.Build(), Fill: SolidScenePaint(sideCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
		var fpb gfxgo.PathBuilder
		fpb.MoveTo(frontTop[0])
		for i := 1; i < nCat; i++ {
			fpb.LineTo(frontTop[i])
		}
		for i := nCat - 1; i >= 0; i-- {
			fpb.LineTo(frontBot[i])
		}
		fpb.Close()
		frontPaint := SolidScenePaint(fillCol)
		if ser.hasSP && (ser.spPr.Fill.Kind == dmlFillLinearGrad || ser.spPr.Fill.Kind == dmlFillPathGrad || ser.spPr.Fill.Kind == dmlFillPattern) {
			frontPaint = dmlFillToScenePaint(ser.spPr.Fill, plotRect, theme, clrMap, nil)
		}
		*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: fpb.Build(), Fill: frontPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
		if pl.hasDropLines {
			var dropPB gfxgo.PathBuilder
			for ci := 0; ci < nCat; ci++ {
				if validMask[si][ci] {
					pBase, _ := proj.project(nxArr[ci], 0, z0)
					dropPB.MoveTo(frontTop[ci])
					dropPB.LineTo(pBase)
				}
			}
			if dp := dropPB.Build(); !dp.Empty() {
				if dlSt := chartResolveStroke(pl.dropLinesSP.Stroke.HasLine, pl.dropLinesSP, rgb8Color(0x59, 0x59, 0x59), 0.75, theme, clrMap); dlSt != nil {
					*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: dp, Stroke: dlSt, Matrix: gfxgo.Identity(), Opacity: 1}})
				}
			}
		}
		mkSym := "none"
		mkSize := chartDefaultMarkerPt
		if ser.marker != nil && ser.marker.symbol != "" && ser.marker.symbol != "none" {
			mkSym = ser.marker.symbol
			if ser.marker.size > 0 {
				mkSize = ser.marker.size
			}
			if mkSym == "auto" {
				mkSym = chartAutoMarkers[(serOffset+si)%len(chartAutoMarkers)]
			}
		}
		for ci := 0; ci < nCat; ci++ {
			if !validMask[si][ci] {
				continue
			}
			pt := frontTop[ci]
			if mkSym != "none" {
				drawChartMarker(mkSym, pt, mkSize, fillCol, gfxgo.White, 0.6, out)
			}
			rawVal := ser.vals[ci]
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			catName := ""
			if ci < len(cats) {
				catName = cats[ci]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, catName, rawVal, pct, 0, false, valFmt, cs.date1904)
			if rlbl.text != "" {
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, fillCol, pt, pt.X, pt.Y-4.0, "ctr", "bot", theme, clrMap, fonts, out)
			}
		}
		zMid := (z0 + z1) * 0.5
		for _, eb := range ser.errBars {
			drawChart3DErrBars(proj, ser, eb, nxArr, validMask[si], topVals[si], errDivs, ySc, zMid, false, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline3D(cs, proj, tr, trendPts, nCat, xSc, ySc, zMid, !xSc.isDate, false, true, plotRect, baseCol, theme, clrMap, fonts, out)
		}
	}
	if isStacked {
		for si := 0; si < nSer; si++ {
			drawSeries(si, 0.22, 0.78)
		}
	} else {
		for zSlot := nSer - 1; zSlot >= 0; zSlot-- {
			si := zSlot
			if serReversed {
				si = nSer - 1 - zSlot
			}
			z0 := float64(zSlot)*zStep + zStep*0.18
			z1 := math.Min(z0+depth, 1.0)
			drawSeries(si, z0, z1)
		}
	}
	if drawAxisLabels {
		drawChart3DAxisLabels(cs, proj, pl, xAx, yAx, xSc, ySc, false, !isStacked, theme, clrMap, fonts, out)
	}
}

// renderLinePlot 渲染标准/堆叠/百分比折线图、3D折线图与股价图并将数据标签分离输出至独立切片
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 几何场景元素输出切片指针, labelOut 独立数据标签输出切片指针
func renderLinePlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out, labelOut *[]SceneElement) {
	if labelOut == nil {
		labelOut = out
	}
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
	}
	if pl.kind == "line3DChart" {
		renderLine3DPlot(cs, pl, serOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		return
	}
	useMidCat := chartPlotUsesMidCat(pl, yAx)
	isStacked := pl.grouping == "stacked" || pl.grouping == "percentStacked"
	isPct := pl.grouping == "percentStacked"
	blanks := strings.TrimSpace(cs.dispBlanksAs)
	if blanks == "" {
		blanks = "gap"
	}
	cats := chartPlotCategories(pl)
	catTotals := make([]float64, nCat)
	if isPct {
		for ci := 0; ci < nCat; ci++ {
			sum := 0.0
			for si := range pl.series {
				if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
					sum += math.Abs(pl.series[si].vals[ci])
				}
			}
			catTotals[ci] = sum
		}
	}
	isStock := pl.kind == "stockChart"
	volIdx := chartStockVolumeIndex(pl)
	priceStart := 0
	if volIdx == 0 {
		priceStart = 1
	}
	priceCount := nSer - priceStart
	if isStock && volIdx == 0 {
		volSer := &pl.series[0]
		maxVol := 0.0
		for ci := 0; ci < nCat && ci < len(volSer.vals); ci++ {
			if ci < len(volSer.valValid) && !volSer.valValid[ci] {
				continue
			}
			if math.Abs(volSer.vals[ci]) > maxVol {
				maxVol = math.Abs(volSer.vals[ci])
			}
		}
		if maxVol > 1e-12 {
			volCol := chartPaletteColorStyled(serOffset, cs.colorStyle, theme, clrMap, cs.styleID)
			fillCol, hasFill := chartResolveFillColor(volSer.hasSP, volSer.spPr, volCol, theme, clrMap)
			if fillCol.A > 0.45 {
				fillCol.A = 0.45
			}
			barW := math.Max(3.0, (plotRect.Width()/float64(nCat))*0.52)
			volMaxH := plotRect.Height() * 0.30
			for ci := 0; ci < nCat && ci < len(volSer.vals); ci++ {
				if ci < len(volSer.valValid) && !volSer.valValid[ci] {
					continue
				}
				tx := chartCategoryPointNorm(volSer, pl, ci, nCat, xSc, useMidCat)
				cx := plotRect.Min.X + plotRect.Width()*tx
				h := volMaxH * clamp01(math.Abs(volSer.vals[ci])/maxVol)
				if hasFill && h > 0.5 {
					r := gfxgo.RectXYWH(cx-barW*0.5, plotRect.Max.Y-h, barW, h)
					var vpb gfxgo.PathBuilder
					vpb.AddRect(r)
					*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: vpb.Build(), Fill: SolidScenePaint(fillCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
				}
			}
		}
	}
	plotPts := make([][]gfxgo.Point, nSer)
	plotValid := make([][]bool, nSer)
	plotLogInvalid := make([][]bool, nSer)
	plotAxisVals := make([][]float64, nSer)
	acc := make([]float64, nCat)
	for si := range pl.series {
		ser := &pl.series[si]
		plotPts[si] = make([]gfxgo.Point, nCat)
		plotValid[si] = make([]bool, nCat)
		plotLogInvalid[si] = make([]bool, nCat)
		plotAxisVals[si] = make([]float64, nCat)
		if si == volIdx {
			continue
		}
		for ci := 0; ci < nCat; ci++ {
			valid := ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci])
			v := 0.0
			if valid {
				v = ser.vals[ci]
			} else if blanks == "zero" && !isStock {
				valid = true
			} else {
				continue
			}
			if isPct {
				if catTotals[ci] > 0 {
					v /= catTotals[ci]
				} else {
					v = 0
				}
			}
			if isStacked {
				acc[ci] += v
				v = acc[ci]
			}
			if ySc.logBase >= 2 && v <= 0 {
				plotLogInvalid[si][ci] = true
				continue
			}
			tx := chartCategoryPointNorm(ser, pl, ci, nCat, xSc, useMidCat)
			ty := chartSafeAxisNorm(v, ySc)
			plotPts[si][ci] = gfxgo.Pt(plotRect.Min.X+plotRect.Width()*tx, plotRect.Max.Y-plotRect.Height()*ty)
			plotValid[si][ci] = true
			plotAxisVals[si][ci] = v
		}
	}
	if pl.hasDropLines {
		dlStroke := chartResolveStroke(pl.dropLinesSP.Stroke.HasLine, pl.dropLinesSP, rgb8Color(0x59, 0x59, 0x59), 0.75, theme, clrMap)
		if dlStroke != nil {
			baseY := chartCrossAxisBaseY(yAx, ySc, plotRect)
			var dlPB gfxgo.PathBuilder
			for si := priceStart; si < nSer; si++ {
				for ci := 0; ci < nCat; ci++ {
					if plotValid[si][ci] {
						p := plotPts[si][ci]
						dlPB.MoveTo(p)
						dlPB.LineTo(gfxgo.Pt(p.X, baseY))
					}
				}
			}
			if dp := dlPB.Build(); !dp.Empty() {
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: dp, Stroke: dlStroke, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
	}
	hasHiLow := pl.hasHiLow || isStock
	if hasHiLow && priceCount >= 2 {
		hlStroke := chartResolveStroke(pl.hiLowSP.Stroke.HasLine, pl.hiLowSP, rgb8Color(0x59, 0x59, 0x59), 0.75, theme, clrMap)
		if hlStroke != nil {
			var pb gfxgo.PathBuilder
			for ci := 0; ci < nCat; ci++ {
				minY, maxY := math.Inf(1), math.Inf(-1)
				x := 0.0
				cnt := 0
				for si := priceStart; si < nSer; si++ {
					if plotValid[si][ci] {
						p := plotPts[si][ci]
						x = p.X
						if p.Y < minY {
							minY = p.Y
						}
						if p.Y > maxY {
							maxY = p.Y
						}
						cnt++
					}
				}
				if cnt >= 2 {
					pb.MoveTo(gfxgo.Pt(x, minY))
					pb.LineTo(gfxgo.Pt(x, maxY))
				}
			}
			if hlp := pb.Build(); !hlp.Empty() {
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: hlp, Stroke: hlStroke, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
	}
	udBars := pl.upDownBars
	if udBars == nil && isStock && priceCount >= 4 {
		udBars = &chartUpDownBars{gapWidth: 150}
	}
	if udBars != nil && priceCount >= 2 {
		ud := udBars
		barW := math.Max(4.0, (plotRect.Width()/float64(nCat))/(1.0+ud.gapWidth/100.0))
		upDefFill := gfxgo.White
		upDefStroke := rgb8Color(0x40, 0x40, 0x40)
		dnDefFill := rgb8Color(0x40, 0x40, 0x40)
		openIdx := priceStart
		closeIdx := nSer - 1
		for ci := 0; ci < nCat; ci++ {
			if !plotValid[openIdx][ci] || !plotValid[closeIdx][ci] {
				continue
			}
			pFirst := plotPts[openIdx][ci]
			pLast := plotPts[closeIdx][ci]
			r := gfxgo.Rect{
				Min: gfxgo.Pt(pFirst.X-barW*0.5, math.Min(pFirst.Y, pLast.Y)),
				Max: gfxgo.Pt(pFirst.X+barW*0.5, math.Max(pFirst.Y, pLast.Y)),
			}
			if pLast.Y <= pFirst.Y {
				chartDrawRectBox(r, 0, ud.hasUpSP, ud.upSP, &upDefFill, &upDefStroke, 0.75, theme, clrMap, out)
			} else {
				chartDrawRectBox(r, 0, ud.hasDownSP, ud.downSP, &dnDefFill, &upDefStroke, 0.75, theme, clrMap, out)
			}
		}
	}
	defLineW := chartDefaultLineWidth
	if cs.style != nil && cs.style.dataPointLine != nil && cs.style.dataPointLine.hasSP && cs.style.dataPointLine.spPr.Stroke.Width > 0 {
		defLineW = cs.style.dataPointLine.spPr.Stroke.Width
	}
	for si := range pl.series {
		if si == volIdx {
			continue
		}
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		var lineStroke *SceneStroke
		if isStock && (!ser.hasSP || !ser.spPr.Stroke.HasLine) {
			lineStroke = nil
		} else {
			lineStroke = chartResolveStroke(ser.hasSP, ser.spPr, baseCol, defLineW, theme, clrMap)
		}
		smooth := pl.smooth
		if ser.hasSmooth {
			smooth = ser.smooth
		}
		if lineStroke != nil {
			var seg []gfxgo.Point
			flushSeg := func() {
				if len(seg) < 2 {
					seg = seg[:0]
					return
				}
				var pb gfxgo.PathBuilder
				if smooth && len(seg) >= 3 {
					addSmoothPolylinePath(&pb, seg)
				} else {
					pb.MoveTo(seg[0])
					for i := 1; i < len(seg); i++ {
						pb.LineTo(seg[i])
					}
				}
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: pb.Build(), Stroke: lineStroke, Matrix: gfxgo.Identity(), Opacity: 1},
				})
				seg = seg[:0]
			}
			for ci := 0; ci < nCat; ci++ {
				if plotValid[si][ci] {
					seg = append(seg, plotPts[si][ci])
				} else if plotLogInvalid[si][ci] || blanks != "span" {
					flushSeg()
				}
			}
			flushSeg()
		}
		mkSym := "none"
		mkSize := chartDefaultMarkerPt
		if ser.marker != nil {
			mkSym = ser.marker.symbol
			if ser.marker.size > 0 {
				mkSize = ser.marker.size
			}
		} else if pl.markerDefault {
			mkSym = "auto"
		} else if isStock && si == nSer-1 {
			mkSym = "dash"
		}
		if mkSym == "auto" {
			mkSym = chartAutoMarkers[(serOffset+si)%len(chartAutoMarkers)]
		}
		var trendPts []chartPoint2D
		for ci := 0; ci < nCat; ci++ {
			if !plotValid[si][ci] {
				continue
			}
			pt := plotPts[si][ci]
			ptSym := mkSym
			ptSize := mkSize
			mkCol := baseCol
			mkStroke := gfxgo.White
			mkStrokeW := 0.6
			if ser.marker != nil && ser.marker.hasSP {
				if c, has := chartResolveFillColor(true, ser.marker.spPr, mkCol, theme, clrMap); has {
					mkCol = c
				}
				if mst := chartResolveStroke(true, ser.marker.spPr, mkStroke, 0, theme, clrMap); mst != nil && mst.Paint.Kind == ScenePaintSolid {
					mkStroke = mst.Paint.Color
					mkStrokeW = mst.Width
				}
			}
			if dp, ok := ser.dPts[ci]; ok {
				if dp.marker != nil {
					ptSym = dp.marker.symbol
					if dp.marker.size > 0 {
						ptSize = dp.marker.size
					}
				}
				if dp.hasSP {
					if c, has := chartResolveFillColor(true, dp.spPr, mkCol, theme, clrMap); has {
						mkCol = c
					}
				}
			}
			if ptSym != "" && ptSym != "none" {
				drawChartMarker(ptSym, pt, ptSize, mkCol, mkStroke, mkStrokeW, out)
			}
			rawVal := 0.0
			if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
				rawVal = ser.vals[ci]
			}
			txVal := float64(ci + 1)
			if xSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, xSc.date1904); ok {
					txVal = dv
				}
			}
			trendPts = append(trendPts, chartPoint2D{x: txVal, y: plotAxisVals[si][ci]})
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, cats[ci], rawVal, pct, 0, false, yAx.numFmt, cs.date1904)
			if rlbl.text != "" && chartPointInPlotRect(pt, plotRect, 2.0) {
				lx, ly := pt.X, pt.Y-ptSize*0.6-3.0
				hAl, vAl := "ctr", "bot"
				switch rlbl.pos {
				case "b":
					ly = pt.Y + ptSize*0.6 + 3.0
					vAl = "top"
				case "l":
					lx = pt.X - ptSize*0.6 - 4.0
					ly = pt.Y
					hAl, vAl = "r", "mid"
				case "r":
					lx = pt.X + ptSize*0.6 + 4.0
					ly = pt.Y
					hAl, vAl = "l", "mid"
				case "ctr":
					ly = pt.Y
					vAl = "mid"
				}
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, mkCol, pt, lx, ly, hAl, vAl, theme, clrMap, fonts, labelOut)
			}
		}
		var errDivs []float64
		if isPct {
			errDivs = catTotals
		}
		for _, eb := range ser.errBars {
			drawChartSeriesErrBars(ser, eb, plotPts[si], plotValid[si], plotAxisVals[si], errDivs, ySc, plotRect, false, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline(cs, tr, trendPts, nCat, xSc, ySc, !xSc.isDate, false, useMidCat, plotRect, baseCol, theme, clrMap, fonts, out, labelOut)
		}
	}
}

// renderAreaPlot 渲染标准、堆叠、百分比堆叠与3D面积图并将数据标签分离输出至独立切片
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 几何场景元素输出切片指针, labelOut 独立数据标签输出切片指针
func renderAreaPlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out, labelOut *[]SceneElement) {
	if labelOut == nil {
		labelOut = out
	}
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
	}
	if pl.kind == "area3DChart" {
		renderArea3DPlot(cs, pl, serOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		return
	}
	useMidCat := chartPlotUsesMidCat(pl, yAx)
	isStacked := pl.grouping == "stacked" || pl.grouping == "percentStacked"
	isPct := pl.grouping == "percentStacked"
	blanks := strings.TrimSpace(cs.dispBlanksAs)
	if blanks == "" {
		blanks = "gap"
	}
	cats := chartPlotCategories(pl)
	catTotals := make([]float64, nCat)
	if isPct {
		for ci := 0; ci < nCat; ci++ {
			sum := 0.0
			for si := range pl.series {
				if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
					sum += math.Abs(pl.series[si].vals[ci])
				}
			}
			catTotals[ci] = sum
		}
	}
	baseYVal := 0.0
	if ySc.logBase >= 2 {
		baseYVal = ySc.min
	}
	zeroY := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(baseYVal, ySc)
	prevTop := make([]float64, nCat)
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		fillCol, hasFill := chartResolveFillColor(ser.hasSP, ser.spPr, baseCol, theme, clrMap)
		if !isStacked && nSer > 1 && fillCol.A > 0.78 {
			fillCol.A = 0.75
		}
		topPts := make([]gfxgo.Point, nCat)
		botPts := make([]gfxgo.Point, nCat)
		ptValid := make([]bool, nCat)
		ptLogInvalid := make([]bool, nCat)
		errBaseVals := make([]float64, nCat)
		var trendPts []chartPoint2D
		for ci := 0; ci < nCat; ci++ {
			valid := ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci])
			rawVal := 0.0
			if valid {
				rawVal = ser.vals[ci]
			} else if blanks == "zero" || isStacked {
				valid = true
			}
			if !valid {
				continue
			}
			v := rawVal
			if isPct {
				if catTotals[ci] > 0 {
					v /= catTotals[ci]
				} else {
					v = 0
				}
			}
			tx := chartCategoryPointNorm(ser, pl, ci, nCat, xSc, useMidCat)
			x := plotRect.Min.X + plotRect.Width()*tx
			axisY := v
			if isStacked {
				botVal := prevTop[ci]
				prevTop[ci] += v
				axisY = prevTop[ci]
				if ySc.logBase >= 2 {
					if axisY <= 0 {
						ptLogInvalid[ci] = true
						continue
					}
					if botVal <= 0 {
						botVal = ySc.min
					}
				}
				botY := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(botVal, ySc)
				topY := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(axisY, ySc)
				topPts[ci] = gfxgo.Pt(x, topY)
				botPts[ci] = gfxgo.Pt(x, botY)
			} else {
				if ySc.logBase >= 2 && v <= 0 {
					ptLogInvalid[ci] = true
					continue
				}
				topY := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(v, ySc)
				topPts[ci] = gfxgo.Pt(x, topY)
				botPts[ci] = gfxgo.Pt(x, zeroY)
			}
			ptValid[ci] = true
			errBaseVals[ci] = axisY
			txVal := float64(ci + 1)
			if xSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, xSc.date1904); ok {
					txVal = dv
				}
			}
			trendPts = append(trendPts, chartPoint2D{x: txVal, y: axisY})
		}
		if hasFill && nCat >= 2 {
			fillPaint := SolidScenePaint(fillCol)
			if ser.hasSP && (ser.spPr.Fill.Kind == dmlFillLinearGrad || ser.spPr.Fill.Kind == dmlFillPathGrad || ser.spPr.Fill.Kind == dmlFillPattern) {
				fillPaint = dmlFillToScenePaint(ser.spPr.Fill, plotRect, theme, clrMap, nil)
			}
			var st *SceneStroke
			if ser.hasSP && ser.spPr.Stroke.HasLine {
				st = dmlStrokeToSceneStroke(ser.spPr.Stroke, plotRect, theme, clrMap, nil)
			}
			opacity := 1.0
			if !isStacked && nSer > 1 && fillPaint.Kind != ScenePaintSolid {
				opacity = 0.78
			}
			emitAreaSeg := func(idxs []int) {
				if len(idxs) < 2 {
					return
				}
				var pb gfxgo.PathBuilder
				pb.MoveTo(topPts[idxs[0]])
				for i := 1; i < len(idxs); i++ {
					pb.LineTo(topPts[idxs[i]])
				}
				for i := len(idxs) - 1; i >= 0; i-- {
					pb.LineTo(botPts[idxs[i]])
				}
				pb.Close()
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     pb.Build(),
						Fill:     fillPaint,
						FillRule: gfxgo.FillNonZero,
						Stroke:   st,
						Matrix:   gfxgo.Identity(),
						Opacity:  opacity,
					},
				})
			}
			var seg []int
			for ci := 0; ci < nCat; ci++ {
				if ptValid[ci] {
					seg = append(seg, ci)
				} else if ptLogInvalid[ci] || blanks != "span" {
					emitAreaSeg(seg)
					seg = seg[:0]
				}
			}
			emitAreaSeg(seg)
		}
		if pl.hasDropLines {
			dlStroke := chartResolveStroke(pl.dropLinesSP.Stroke.HasLine, pl.dropLinesSP, rgb8Color(0x59, 0x59, 0x59), 0.75, theme, clrMap)
			if dlStroke != nil {
				baseY := chartCrossAxisBaseY(yAx, ySc, plotRect)
				var dlPB gfxgo.PathBuilder
				for ci := 0; ci < nCat; ci++ {
					if ptValid[ci] {
						dlPB.MoveTo(topPts[ci])
						dlPB.LineTo(gfxgo.Pt(topPts[ci].X, baseY))
					}
				}
				if dp := dlPB.Build(); !dp.Empty() {
					*out = append(*out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: dp, Stroke: dlStroke, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
			}
		}
		for ci := 0; ci < nCat; ci++ {
			if !ptValid[ci] || ci >= len(ser.vals) || (ci < len(ser.valValid) && !ser.valValid[ci]) {
				continue
			}
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(ser.vals[ci]) / catTotals[ci]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, cats[ci], ser.vals[ci], pct, 0, false, yAx.numFmt, cs.date1904)
			yLo := math.Min(topPts[ci].Y, botPts[ci].Y)
			yHi := math.Max(topPts[ci].Y, botPts[ci].Y)
			visSeg := topPts[ci].X >= plotRect.Min.X-1.0 && topPts[ci].X <= plotRect.Max.X+1.0 && yHi >= plotRect.Min.Y-1.0 && yLo <= plotRect.Max.Y+1.0
			if rlbl.text != "" && visSeg {
				cy := (math.Max(yLo, plotRect.Min.Y) + math.Min(yHi, plotRect.Max.Y)) * 0.5
				midPt := gfxgo.Pt(topPts[ci].X, cy)
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, baseCol, midPt, midPt.X, midPt.Y, "ctr", "mid", theme, clrMap, fonts, labelOut)
			}
		}
		var errDivs []float64
		if isPct {
			errDivs = catTotals
		}
		for _, eb := range ser.errBars {
			drawChartSeriesErrBars(ser, eb, topPts, ptValid, errBaseVals, errDivs, ySc, plotRect, false, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline(cs, tr, trendPts, nCat, xSc, ySc, !xSc.isDate, false, useMidCat, plotRect, baseCol, theme, clrMap, fonts, out, labelOut)
		}
	}
}

// renderScatterBubblePlot 渲染散点图与支持面积/宽度映射、缩放比例与负气泡策略的气泡图并将标签分离输出
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 几何场景元素输出切片指针, labelOut 独立数据标签输出切片指针
func renderScatterBubblePlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out, labelOut *[]SceneElement) {
	if labelOut == nil {
		labelOut = out
	}
	isBubble := pl.kind == "bubbleChart"
	blanks := strings.TrimSpace(cs.dispBlanksAs)
	if blanks == "" {
		blanks = "gap"
	}
	maxBubble := 0.0
	if isBubble {
		for si := range pl.series {
			for _, sz := range pl.series[si].bubbleSizes {
				if !isFiniteFloat(sz) || sz == 0 {
					continue
				}
				if sz < 0 && !pl.showNegBubbles {
					continue
				}
				if math.Abs(sz) > maxBubble {
					maxBubble = math.Abs(sz)
				}
			}
		}
	}
	maxBubbleR := math.Min(plotRect.Width(), plotRect.Height()) * 0.11
	if maxBubbleR < 6 {
		maxBubbleR = 6
	}
	bubbleScalePct := 100.0
	if pl.hasBubbleScale {
		bubbleScalePct = pl.bubbleScale
	}
	effMaxBubbleR := maxBubbleR * (bubbleScalePct / 100.0)
	sizeByWidth := strings.EqualFold(pl.sizeRepresents, "w")
	showLine := !isBubble && (pl.scatterStyle == "line" || pl.scatterStyle == "lineMarker" || pl.scatterStyle == "smooth" || pl.scatterStyle == "smoothMarker")
	isSmooth := !isBubble && (pl.scatterStyle == "smooth" || pl.scatterStyle == "smoothMarker")
	showMarker := !isBubble && (pl.scatterStyle == "" || pl.scatterStyle == "marker" || pl.scatterStyle == "markers" || pl.scatterStyle == "lineMarker" || pl.scatterStyle == "smoothMarker")
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		n := len(ser.vals)
		if len(ser.xVals) > 0 && len(ser.xVals) < n {
			n = len(ser.xVals)
		}
		var trendPts []chartPoint2D
		allAnchors := make([]gfxgo.Point, n)
		allValid := make([]bool, n)
		allLogInvalid := make([]bool, n)
		for i := 0; i < n; i++ {
			yOk := i < len(ser.vals) && (i >= len(ser.valValid) || ser.valValid[i]) && isFiniteFloat(ser.vals[i])
			xOk := true
			xv := float64(i + 1)
			if i < len(ser.xVals) {
				if (i < len(ser.xValid) && !ser.xValid[i]) || !isFiniteFloat(ser.xVals[i]) {
					xOk = false
				} else {
					xv = ser.xVals[i]
				}
			}
			yv := 0.0
			if yOk {
				yv = ser.vals[i]
			} else if blanks == "zero" && xOk {
				yOk = true
			}
			if !xOk || !yOk {
				continue
			}
			if (xSc.logBase >= 2 && xv <= 0) || (ySc.logBase >= 2 && yv <= 0) {
				allLogInvalid[i] = true
				continue
			}
			if isBubble && i < len(ser.bubbleSizes) && !isFiniteFloat(ser.bubbleSizes[i]) {
				continue
			}
			px := plotRect.Min.X + plotRect.Width()*chartSafeAxisNorm(xv, xSc)
			py := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(yv, ySc)
			pt := gfxgo.Pt(px, py)
			allAnchors[i] = pt
			allValid[i] = true
			trendPts = append(trendPts, chartPoint2D{x: xv, y: yv})
		}
		if showLine {
			st := chartResolveStroke(ser.hasSP, ser.spPr, baseCol, chartDefaultLineWidth, theme, clrMap)
			if st != nil {
				smooth := isSmooth
				if ser.hasSmooth {
					smooth = ser.smooth
				}
				var seg []gfxgo.Point
				flush := func() {
					if len(seg) < 2 {
						seg = seg[:0]
						return
					}
					var pb gfxgo.PathBuilder
					if smooth && len(seg) >= 3 {
						addSmoothPolylinePath(&pb, seg)
					} else {
						pb.MoveTo(seg[0])
						for i := 1; i < len(seg); i++ {
							pb.LineTo(seg[i])
						}
					}
					*out = append(*out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: pb.Build(), Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
					})
					seg = seg[:0]
				}
				for i := 0; i < n; i++ {
					if allValid[i] {
						seg = append(seg, allAnchors[i])
					} else if allLogInvalid[i] || blanks != "span" {
						flush()
					}
				}
				flush()
			}
		}
		mkSym := chartAutoMarkers[(serOffset+si)%len(chartAutoMarkers)]
		mkSize := chartDefaultMarkerPt
		if ser.marker != nil {
			if ser.marker.symbol != "" && ser.marker.symbol != "auto" {
				mkSym = ser.marker.symbol
			}
			if ser.marker.size > 0 {
				mkSize = ser.marker.size
			}
		}
		for i := 0; i < n; i++ {
			if !allValid[i] {
				continue
			}
			pt := allAnchors[i]
			col := baseCol
			hasSP := ser.hasSP
			sp := ser.spPr
			hasPtCustomFill := false
			if dp, ok := ser.dPts[i]; ok && dp.hasSP {
				hasSP = true
				sp = dp.spPr
				if dp.spPr.Fill.Kind != dmlFillInherit {
					hasPtCustomFill = true
				}
			}
			bSize := 0.0
			hasBSize := false
			if isBubble && i < len(ser.bubbleSizes) {
				bSize = ser.bubbleSizes[i]
				hasBSize = true
			}
			bubbleR := mkSize * 0.6
			bubbleFillC := col
			bubbleHasFill := true
			if isBubble {
				if hasBSize && (bSize == 0 || (bSize < 0 && !pl.showNegBubbles)) {
					continue
				}
				if bubbleScalePct <= 0 {
					continue
				}
				isNegBubble := hasBSize && bSize < 0 && pl.showNegBubbles
				hasSP, sp, col, _ = chartResolveNegativeInvertSP(ser, i, bSize, hasSP, sp, col)
				r := effMaxBubbleR * 0.45
				if maxBubble > 0 && hasBSize {
					ratio := math.Abs(bSize) / maxBubble
					if sizeByWidth {
						r = math.Max(2.0, effMaxBubbleR*ratio)
					} else {
						r = math.Max(2.0, effMaxBubbleR*math.Sqrt(ratio))
					}
				}
				bubbleR = r
				fillC, hasFill := chartResolveFillColor(hasSP, sp, col, theme, clrMap)
				if isNegBubble && !hasPtCustomFill && !ser.invertIfNegative {
					fillC = gfxgo.White
					hasFill = true
				}
				explicitAlpha := hasSP && chartFillHasExplicitAlpha(sp.Fill)
				if hasFill && !isNegBubble && !explicitAlpha && (!hasSP || sp.Fill.Kind == dmlFillInherit || sp.Fill.Kind == dmlFillSolid) && fillC.A >= 0.99 {
					fillC.A = 0.75
				}
				bubbleFillC = fillC
				bubbleHasFill = hasFill
				var pb gfxgo.PathBuilder
				pb.AddCircle(pt, r)
				bRect := gfxgo.RectXYWH(pt.X-r, pt.Y-r, 2*r, 2*r)
				var fillP ScenePaint
				if hasFill {
					fillP = SolidScenePaint(fillC)
					if hasSP && !isNegBubble && (sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern) {
						fillP = dmlFillToScenePaint(sp.Fill, bRect, theme, clrMap, nil)
					}
				}
				st := chartResolveStroke(hasSP, sp, col, 1.0, theme, clrMap)
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     pb.Build(),
						Fill:     fillP,
						FillRule: gfxgo.FillNonZero,
						Stroke:   st,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
			} else if showMarker && mkSym != "none" {
				if c, has := chartResolveFillColor(hasSP, sp, col, theme, clrMap); has {
					col = c
				}
				mkStroke := gfxgo.White
				mkStrokeW := 0.5
				if ser.marker != nil && ser.marker.hasSP {
					if c, has := chartResolveFillColor(true, ser.marker.spPr, col, theme, clrMap); has {
						col = c
					}
					if mst := chartResolveStroke(true, ser.marker.spPr, mkStroke, 0, theme, clrMap); mst != nil && mst.Paint.Kind == ScenePaintSolid {
						mkStroke = mst.Paint.Color
						mkStrokeW = mst.Width
					}
				}
				drawChartMarker(mkSym, pt, mkSize, col, mkStroke, mkStrokeW, out)
			}
			catStr := formatChartNumberWithDate1904(float64(i+1), xAx.numFmt, cs.date1904)
			if i < len(ser.xVals) {
				catStr = formatChartNumberWithDate1904(ser.xVals[i], xAx.numFmt, cs.date1904)
			}
			yVal := 0.0
			if i < len(ser.vals) {
				yVal = ser.vals[i]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, i, catStr, yVal, 0, bSize, isBubble, yAx.numFmt, cs.date1904)
			if rlbl.text != "" && chartPointInPlotRect(pt, plotRect, 2.0) {
				pos := rlbl.pos
				if pos == "" && isBubble {
					pos = "ctr"
				}
				offR := mkSize + 2.0
				if isBubble {
					offR = bubbleR + 3.0
				}
				lx, ly := pt.X, pt.Y-offR
				hAl, vAl := "ctr", "bot"
				switch pos {
				case "ctr":
					lx, ly = pt.X, pt.Y
					hAl, vAl = "ctr", "mid"
					if isBubble && bubbleHasFill && !rlbl.tx.hasColor && !cs.txPr.hasColor && colorLuminance(bubbleFillC) < 0.55 {
						rlbl.tx.hasColor = true
						rlbl.tx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
					}
				case "b":
					lx, ly = pt.X, pt.Y+offR
					hAl, vAl = "ctr", "top"
				case "l":
					lx, ly = pt.X-offR, pt.Y
					hAl, vAl = "r", "mid"
				case "r":
					lx, ly = pt.X+offR, pt.Y
					hAl, vAl = "l", "mid"
				}
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, col, pt, lx, ly, hAl, vAl, theme, clrMap, fonts, labelOut)
			}
		}
		for _, eb := range ser.errBars {
			useHoriz := eb.dir == "x"
			sc := ySc
			if useHoriz {
				sc = xSc
			}
			drawChartSeriesErrBars(ser, eb, allAnchors, allValid, nil, nil, sc, plotRect, useHoriz, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline(cs, tr, trendPts, n, xSc, ySc, false, false, false, plotRect, baseCol, theme, clrMap, fonts, out, labelOut)
		}
	}
}

// renderPieFamilyChart 渲染饼图、3D饼图、单/多系列同心圆环图与复合饼图/复合条饼图，并对外部标签执行两列防碰撞重排
// 入参: cs 图表空间模型指针, pl 子图表结构指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderPieFamilyChart(cs *chartSpace, pl *chartPlot, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(pl.series) == 0 {
		return
	}
	cats := chartPlotCategories(pl)
	is3D := pl.kind == "pie3DChart"
	isDoughnut := pl.kind == "doughnutChart"
	isOfPie := pl.kind == "ofPieChart"
	if isOfPie && len(pl.series[0].vals) > 2 {
		renderOfPieChart(cs, pl, &pl.series[0], cats, theme, clrMap, fonts, avail, out)
		return
	}
	type pieRing struct {
		ser   *chartSeries
		total float64
	}
	var rings []pieRing
	ringLimit := 1
	if isDoughnut {
		ringLimit = len(pl.series)
	}
	for si := 0; si < ringLimit; si++ {
		s := &pl.series[si]
		tot := 0.0
		for i, v := range s.vals {
			if i < len(s.valValid) && !s.valValid[i] {
				continue
			}
			tot += math.Abs(v)
		}
		if tot > 1e-12 {
			rings = append(rings, pieRing{ser: s, total: tot})
		}
	}
	if len(rings) == 0 {
		return
	}
	hasLabels := false
	for _, rg := range rings {
		if hasAnyChartDataLabels(pl.dLbls, rg.ser.dLbls, rg.ser) {
			hasLabels = true
			break
		}
	}
	marginX := 10.0
	marginY := 10.0
	if hasLabels {
		marginY = math.Max(18.0, math.Min(avail.Width(), avail.Height())*0.12)
		marginX = math.Max(marginY, avail.Width()*0.18)
		if isDoughnut && len(rings) > 1 {
			marginX = math.Max(18.0, math.Min(avail.Width(), avail.Height())*0.14)
		}
	}
	cx, cy := avail.Center().X, avail.Center().Y
	rx := math.Max((avail.Width()-2*marginX)*0.5, 16)
	ry := math.Max((avail.Height()-2*marginY)*0.5, 16)
	r := math.Min(rx, ry)
	outerRX, outerRY := r, r
	depth3D := 0.0
	rotYOffset := 0.0
	if is3D {
		rotXDeg := 30.0
		if cs.view3D != nil {
			if cs.view3D.hasRotX {
				rotXDeg = float64(cs.view3D.rotX)
			}
			if cs.view3D.hasRotY {
				rotYOffset = float64(cs.view3D.rotY)
			}
		}
		if rotXDeg < 5 {
			rotXDeg = 5
		}
		if rotXDeg > 85 {
			rotXDeg = 85
		}
		rotXRad := rotXDeg * math.Pi / 180.0
		outerRY = r * math.Max(0.32, math.Sin(rotXRad)+0.28*(1.0-math.Sin(rotXRad)))
		depthScale := math.Cos(rotXRad) * 0.28
		if cs.view3D != nil && cs.view3D.hPercent > 0 {
			depthScale *= clamp01(float64(cs.view3D.hPercent)/100.0)*1.6 + 0.2
		}
		if cs.view3D != nil && cs.view3D.perspective > 0 {
			depthScale *= 1.0 + math.Min(float64(cs.view3D.perspective), 100.0)*0.003
		}
		depth3D = math.Max(6.0, r*depthScale)
		cy -= depth3D * 0.3
	}
	baseInnerRatio := 0.0
	if isDoughnut {
		hs := pl.holeSize
		if !pl.hasHoleSize {
			hs = chartDefaultHoleSize
		}
		baseInnerRatio = clamp01(hs / 100.0)
		if len(rings) > 1 && baseInnerRatio < 0.16 {
			baseInnerRatio = 0.16
		}
	}
	var outLabels []chartPieOutLabel
	nRings := len(rings)
	for ri, rg := range rings {
		ser := rg.ser
		total := rg.total
		ringOuterRX, ringOuterRY := outerRX, outerRY
		ringInnerRatio := baseInnerRatio
		if isDoughnut && nRings > 1 {
			holeR := r * baseInnerRatio
			ringW := (r - holeR) / float64(nRings)
			rIn := holeR + float64(ri)*ringW
			rOut := rIn + ringW
			ringOuterRX, ringOuterRY = rOut, rOut
			ringInnerRatio = clamp01(rIn / math.Max(rOut, 1e-6))
		}
		curAng := (pl.firstSliceAng + rotYOffset - 90.0) * math.Pi / 180.0
		for i, v := range ser.vals {
			if i < len(ser.valValid) && !ser.valValid[i] {
				continue
			}
			av := math.Abs(v)
			if av <= 1e-12 {
				continue
			}
			sweep := 2 * math.Pi * (av / total)
			midAng := curAng + sweep*0.5
			expl := 0.0
			if nRings == 1 || ri == nRings-1 {
				if ser.hasExplosion {
					expl = ser.explosion / 100.0
				}
				if dp, ok := ser.dPts[i]; ok && dp.hasExplosion {
					expl = dp.explosion / 100.0
				}
			}
			scx := cx + math.Cos(midAng)*ringOuterRX*expl*0.35
			scy := cy + math.Sin(midAng)*ringOuterRY*expl*0.35
			col := chartPaletteColorStyled(i, cs.colorStyle, theme, clrMap, cs.styleID)
			hasSP := ser.hasSP
			sp := ser.spPr
			if dp, ok := ser.dPts[i]; ok && dp.hasSP {
				hasSP = true
				sp = dp.spPr
			}
			fillCol, hasFill := chartResolveFillColor(hasSP, sp, col, theme, clrMap)
			if is3D && hasFill && depth3D > 0 {
				drawPie3DSkirt(scx, scy, ringOuterRX, ringOuterRY, depth3D, curAng, sweep, adjustColorForGeomFillMode(fillCol, "darkenLess"), out)
			}
			slicePath := buildPieSlicePath(scx, scy, ringOuterRX, ringOuterRY, ringInnerRatio, curAng, sweep)
			var fillP ScenePaint
			if hasFill {
				if hasSP && (sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern) {
					sliceRect := gfxgo.RectXYWH(scx-ringOuterRX, scy-ringOuterRY, 2*ringOuterRX, 2*ringOuterRY)
					fillP = dmlFillToScenePaint(sp.Fill, sliceRect, theme, clrMap, nil)
				} else {
					fillP = SolidScenePaint(fillCol)
				}
			}
			st := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
			if hasSP && sp.Stroke.HasLine {
				st = dmlStrokeToSceneStroke(sp.Stroke, avail, theme, clrMap, nil)
			}
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: slicePath, Fill: fillP, FillRule: gfxgo.FillEvenOdd, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			catName := ""
			if i < len(ser.cats) && ser.cats[i] != "" {
				catName = ser.cats[i]
			} else if i < len(cats) {
				catName = cats[i]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, i, catName, v, av/total, 0, false, ser.valNumFmt, cs.date1904)
			if rlbl.text != "" {
				inside := rlbl.pos == "ctr" || rlbl.pos == "inEnd" || (isDoughnut && rlbl.pos != "outEnd") || (nRings > 1 && ri < nRings-1)
				if inside {
					lr := 0.62
					if ringInnerRatio > 0 {
						lr = (1.0 + ringInnerRatio) * 0.5
					}
					lx := scx + ringOuterRX*lr*math.Cos(midAng)
					ly := scy + ringOuterRY*lr*math.Sin(midAng)
					if !rlbl.tx.hasColor && !rlbl.hasSP && colorLuminance(fillCol) < 0.52 {
						rlbl.tx.hasColor = true
						rlbl.tx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
					}
					drawChartPointDataLabelResolved(cs, nil, rlbl, fillCol, gfxgo.Pt(lx, ly), lx, ly, "ctr", "mid", theme, clrMap, fonts, out)
				} else {
					pEdge := gfxgo.Pt(scx+ringOuterRX*math.Cos(midAng), scy+ringOuterRY*math.Sin(midAng))
					pKnee := gfxgo.Pt(scx+(ringOuterRX+10.0)*math.Cos(midAng), scy+(ringOuterRY+10.0)*math.Sin(midAng))
					showLeader := true
					if pl.dLbls != nil && pl.dLbls.hasLeaderLines && !pl.dLbls.showLeaderLines {
						showLeader = false
					}
					if ser.dLbls != nil && ser.dLbls.hasLeaderLines {
						showLeader = ser.dLbls.showLeaderLines
					}
					lfams, lsz, lbold, litalic, _, _ := chartResolveTextStyle(cs.txPr, rlbl.tx, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
					lw, lh := chartMeasureTextBox(fonts, lfams, lbold, litalic, lsz, rlbl.text)
					if rlbl.showKey {
						lw += 8.0
					}
					if rlbl.hasSP {
						lw += 6.0
						lh += 4.0
					}
					outLabels = append(outLabels, chartPieOutLabel{
						resolved:   rlbl,
						keyColor:   fillCol,
						edgePt:     pEdge,
						kneePt:     pKnee,
						anchorY:    pKnee.Y,
						height:     math.Max(lh, lsz*1.2),
						width:      lw,
						rightSide:  math.Cos(midAng) >= 0,
						showLeader: showLeader,
					})
				}
			}
			curAng += sweep
		}
	}
	if len(outLabels) > 0 {
		layoutAndDrawPieOutLabels(cs, outLabels, cx, cy, outerRX, outerRY, avail, theme, clrMap, fonts, out)
	}
}

// layoutAndDrawPieOutLabels 将饼图外部标签按左右半圆分组执行垂直防碰撞重排并绘制折线引导线与文本
// 入参: cs 图表空间模型指针, items 待排布的外部标签列表, cx 圆心横坐标, cy 圆心纵坐标, outerRX 水平外半径, outerRY 垂直外半径, avail 可用绘图矩形, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func layoutAndDrawPieOutLabels(cs *chartSpace, items []chartPieOutLabel, cx, cy, outerRX, outerRY float64, avail gfxgo.Rect, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	var leftCols []chartPieOutLabel
	var rightCols []chartPieOutLabel
	for _, it := range items {
		if it.rightSide {
			rightCols = append(rightCols, it)
		} else {
			leftCols = append(leftCols, it)
		}
	}
	resolveSide := func(col []chartPieOutLabel, right bool) {
		if len(col) == 0 {
			return
		}
		sort.SliceStable(col, func(i, j int) bool { return col[i].anchorY < col[j].anchorY })
		gap := 2.5
		minY := avail.Min.Y + 4.0
		maxY := avail.Max.Y - 4.0
		for i := range col {
			halfH := col[i].height * 0.5
			if col[i].anchorY < minY+halfH {
				col[i].anchorY = minY + halfH
			}
			if i > 0 {
				minAllowed := col[i-1].anchorY + (col[i-1].height+col[i].height)*0.5 + gap
				if col[i].anchorY < minAllowed {
					col[i].anchorY = minAllowed
				}
			}
		}
		last := len(col) - 1
		if col[last].anchorY+col[last].height*0.5 > maxY {
			col[last].anchorY = maxY - col[last].height*0.5
			for i := last - 1; i >= 0; i-- {
				maxAllowed := col[i+1].anchorY - (col[i+1].height+col[i].height)*0.5 - gap
				if col[i].anchorY > maxAllowed {
					col[i].anchorY = maxAllowed
				}
			}
		}
		if col[0].anchorY-col[0].height*0.5 < minY {
			col[0].anchorY = minY + col[0].height*0.5
			for i := 1; i < len(col); i++ {
				minAllowed := col[i-1].anchorY + (col[i-1].height+col[i].height)*0.5 + gap
				if col[i].anchorY < minAllowed {
					col[i].anchorY = minAllowed
				}
			}
		}
		maxW := 0.0
		for _, it := range col {
			if it.width > maxW {
				maxW = it.width
			}
		}
		var colX float64
		hAl := "l"
		if right {
			colX = cx + outerRX + 16.0
			if avail.Max.X-maxW-2.0 > cx+outerRX+10.0 && colX > avail.Max.X-maxW-2.0 {
				colX = avail.Max.X - maxW - 2.0
			}
		} else {
			hAl = "r"
			colX = cx - outerRX - 16.0
			if avail.Min.X+maxW+2.0 < cx-outerRX-10.0 && colX < avail.Min.X+maxW+2.0 {
				colX = avail.Min.X + maxW + 2.0
			}
		}
		for _, it := range col {
			fy := it.anchorY
			knee := gfxgo.Pt(it.kneePt.X, fy)
			if right {
				minKneeX := math.Max(it.edgePt.X+4.0, cx+outerRX+6.0)
				if knee.X < minKneeX {
					knee.X = minKneeX
				}
				if knee.X > colX-4.0 {
					knee.X = math.Max(it.edgePt.X+2.0, colX-4.0)
				}
			} else {
				maxKneeX := math.Min(it.edgePt.X-4.0, cx-outerRX-6.0)
				if knee.X > maxKneeX {
					knee.X = maxKneeX
				}
				if knee.X < colX+4.0 {
					knee.X = math.Min(it.edgePt.X-2.0, colX+4.0)
				}
			}
			endPt := gfxgo.Pt(colX, fy)
			if it.showLeader {
				lStroke := chartResolveStroke(it.resolved.hasLeaderLineSP, it.resolved.leaderLineSP, rgb8Color(0xA6, 0xA6, 0xA6), 0.65, theme, clrMap)
				if lStroke != nil {
					var lpb gfxgo.PathBuilder
					lpb.MoveTo(it.edgePt)
					lpb.LineTo(knee)
					lpb.LineTo(endPt)
					*out = append(*out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: lpb.Build(), Stroke: lStroke, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
			}
			textX := colX + 2.0
			if !right {
				textX = colX - 2.0
			}
			rl := it.resolved
			rl.showLeaderLines = false
			rl.hasLeaderLineSP = false
			drawChartPointDataLabelResolved(cs, nil, rl, it.keyColor, it.edgePt, textX, fy, hAl, "mid", theme, clrMap, fonts, out)
		}
	}
	resolveSide(leftCols, false)
	resolveSide(rightCols, true)
}

// renderOfPieChart 渲染复合饼图与复合条饼图（支持全部splitType、firstSliceAng、dPts自定义样式与主副区全部数据标签）
// 入参: cs 图表空间模型指针, pl 子图表结构指针, ser 主数据系列指针, cats 分类标签列表, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderOfPieChart(cs *chartSpace, pl *chartPlot, ser *chartSeries, cats []string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	n := len(ser.vals)
	if n == 0 {
		return
	}
	total := 0.0
	for i, v := range ser.vals {
		if i < len(ser.valValid) && !ser.valValid[i] {
			continue
		}
		total += math.Abs(v)
	}
	if total <= 1e-12 {
		return
	}
	inSecond := make([]bool, n)
	st := strings.TrimSpace(pl.splitType)
	if st == "" {
		if len(pl.custSplit) > 0 {
			st = "cust"
		} else if pl.hasSplitPos {
			st = "pos"
		} else {
			st = "auto"
		}
	}
	switch st {
	case "cust":
		for _, idx := range pl.custSplit {
			if idx >= 0 && idx < n {
				inSecond[idx] = true
			}
		}
	case "val":
		for i, v := range ser.vals {
			if math.Abs(v) < pl.splitPos {
				inSecond[i] = true
			}
		}
	case "percent":
		thresh := pl.splitPos / 100.0
		for i, v := range ser.vals {
			if math.Abs(v)/total < thresh {
				inSecond[i] = true
			}
		}
	case "pos":
		cnt := int(math.Round(pl.splitPos))
		if cnt < 1 {
			cnt = 1
		}
		if cnt >= n {
			cnt = n - 1
		}
		for i := n - cnt; i < n; i++ {
			inSecond[i] = true
		}
	default:
		cnt := n / 3
		if cnt < 1 {
			cnt = 1
		}
		if cnt >= n {
			cnt = n - 1
		}
		for i := n - cnt; i < n; i++ {
			inSecond[i] = true
		}
	}
	var mainIdxs, secIdxs []int
	for i := 0; i < n; i++ {
		if i < len(ser.valValid) && !ser.valValid[i] {
			continue
		}
		if inSecond[i] {
			secIdxs = append(secIdxs, i)
		} else {
			mainIdxs = append(mainIdxs, i)
		}
	}
	if len(secIdxs) == 0 && len(mainIdxs) > 1 {
		secIdxs = append(secIdxs, mainIdxs[len(mainIdxs)-1])
		mainIdxs = mainIdxs[:len(mainIdxs)-1]
	}
	if len(mainIdxs) == 0 && len(secIdxs) > 1 {
		mainIdxs = append(mainIdxs, secIdxs[0])
		secIdxs = secIdxs[1:]
	}
	subSum := 0.0
	for _, i := range secIdxs {
		subSum += math.Abs(ser.vals[i])
	}
	hasLabels := hasAnyChartDataLabels(pl.dLbls, ser.dLbls, ser)
	r1 := math.Min(avail.Width()*0.25, avail.Height()*0.38)
	if hasLabels {
		r1 = math.Min(avail.Width()*0.22, avail.Height()*0.34)
	}
	c1 := gfxgo.Pt(avail.Min.X+avail.Width()*0.29, avail.Center().Y)
	r2 := r1 * clamp01(pl.secondPieSize/100.0)
	if r2 < r1*0.35 {
		r2 = r1 * 0.55
	}
	c2 := gfxgo.Pt(avail.Min.X+avail.Width()*0.76, avail.Center().Y)
	resolvePtPaintStroke := func(ptIdx int, rect gfxgo.Rect) (ScenePaint, gfxgo.Color, *SceneStroke, float64) {
		col := chartPaletteColorStyled(ptIdx, cs.colorStyle, theme, clrMap, cs.styleID)
		hasSP := ser.hasSP
		sp := ser.spPr
		expl := 0.0
		if ser.hasExplosion {
			expl = ser.explosion / 100.0
		}
		if dp, ok := ser.dPts[ptIdx]; ok && dp != nil {
			if dp.hasSP {
				hasSP = true
				sp = dp.spPr
			}
			if dp.hasExplosion {
				expl = dp.explosion / 100.0
			}
		}
		fillCol, hasFill := chartResolveFillColor(hasSP, sp, col, theme, clrMap)
		var fillP ScenePaint
		if hasFill {
			if hasSP && (sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern) {
				fillP = dmlFillToScenePaint(sp.Fill, rect, theme, clrMap, nil)
			} else {
				fillP = SolidScenePaint(fillCol)
			}
		}
		stSlice := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.9, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
		if hasSP && sp.Stroke.HasLine {
			stSlice = dmlStrokeToSceneStroke(sp.Stroke, rect, theme, clrMap, nil)
		}
		return fillP, fillCol, stSlice, expl
	}
	otherSweep := 2 * math.Pi * (subSum / total)
	startAng := -otherSweep*0.5 + pl.firstSliceAng*math.Pi/180.0
	otherCol := chartPaletteColorStyled(len(mainIdxs), cs.colorStyle, theme, clrMap, cs.styleID)
	otherPath := buildPieSlicePath(c1.X, c1.Y, r1, r1, 0, startAng, otherSweep)
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     otherPath,
			Fill:     SolidScenePaint(otherCol),
			FillRule: gfxgo.FillNonZero,
			Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
	labelPlacer := &chartLabelPlacer{bounds: avail}
	if hasLabels {
		midOther := startAng + otherSweep*0.5
		olbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, n, "Other", subSum, subSum/total, 0, false, ser.valNumFmt, cs.date1904)
		if olbl.text != "" {
			ox := c1.X + r1*0.58*math.Cos(midOther)
			oy := c1.Y + r1*0.58*math.Sin(midOther)
			if !olbl.tx.hasColor && !olbl.hasSP && colorLuminance(otherCol) < 0.52 {
				olbl.tx.hasColor = true
				olbl.tx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
			}
			drawChartPointDataLabelResolved(cs, labelPlacer, olbl, otherCol, gfxgo.Pt(ox, oy), ox, oy, "ctr", "mid", theme, clrMap, fonts, out)
		}
	}
	cur := startAng + otherSweep
	for _, i := range mainIdxs {
		av := math.Abs(ser.vals[i])
		sw := 2 * math.Pi * (av / total)
		midAng := cur + sw*0.5
		sliceBox := gfxgo.RectXYWH(c1.X-r1, c1.Y-r1, 2*r1, 2*r1)
		fillP, fillCol, sliceSt, expl := resolvePtPaintStroke(i, sliceBox)
		scx := c1.X + math.Cos(midAng)*r1*expl*0.35
		scy := c1.Y + math.Sin(midAng)*r1*expl*0.35
		p := buildPieSlicePath(scx, scy, r1, r1, 0, cur, sw)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: p, Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: sliceSt, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		if hasLabels {
			catName := strconv.Itoa(i + 1)
			if i < len(ser.cats) && ser.cats[i] != "" {
				catName = ser.cats[i]
			} else if i < len(cats) && cats[i] != "" {
				catName = cats[i]
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, i, catName, ser.vals[i], av/total, 0, false, ser.valNumFmt, cs.date1904)
			if rlbl.text != "" {
				inside := rlbl.pos == "ctr" || rlbl.pos == "inEnd"
				lr := 0.62
				if !inside {
					lr = 1.18
				}
				lx := scx + r1*lr*math.Cos(midAng)
				ly := scy + r1*lr*math.Sin(midAng)
				if inside && !rlbl.tx.hasColor && !rlbl.hasSP && colorLuminance(fillCol) < 0.52 {
					rlbl.tx.hasColor = true
					rlbl.tx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
				}
				hAl := "ctr"
				if !inside {
					if math.Cos(midAng) > 0.25 {
						hAl = "l"
					} else if math.Cos(midAng) < -0.25 {
						hAl = "r"
					}
				}
				edge := gfxgo.Pt(scx+r1*math.Cos(midAng), scy+r1*math.Sin(midAng))
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, fillCol, edge, lx, ly, hAl, "mid", theme, clrMap, fonts, out)
			}
		}
		cur += sw
	}
	var connPB gfxgo.PathBuilder
	pTop1 := gfxgo.Pt(c1.X+r1*math.Cos(startAng), c1.Y+r1*math.Sin(startAng))
	pBot1 := gfxgo.Pt(c1.X+r1*math.Cos(startAng+otherSweep), c1.Y+r1*math.Sin(startAng+otherSweep))
	if pl.ofPieType == "bar" {
		barW := r2 * 1.1
		barH := r2 * 2.0
		bx := c2.X - barW*0.5
		by := c2.Y - barH*0.5
		connPB.MoveTo(pTop1)
		connPB.LineTo(gfxgo.Pt(bx, by))
		connPB.MoveTo(pBot1)
		connPB.LineTo(gfxgo.Pt(bx, by+barH))
		curY := by
		for _, i := range secIdxs {
			av := math.Abs(ser.vals[i])
			h := barH * (av / math.Max(subSum, 1e-12))
			barRect := gfxgo.RectXYWH(bx, curY, barW, h)
			fillP, fillCol, sliceSt, _ := resolvePtPaintStroke(i, barRect)
			var bpb gfxgo.PathBuilder
			bpb.AddRect(barRect)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: bpb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: sliceSt, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			if hasLabels {
				catName := strconv.Itoa(i + 1)
				if i < len(ser.cats) && ser.cats[i] != "" {
					catName = ser.cats[i]
				} else if i < len(cats) && cats[i] != "" {
					catName = cats[i]
				}
				rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, i, catName, ser.vals[i], av/total, 0, false, ser.valNumFmt, cs.date1904)
				if rlbl.text != "" {
					lx := bx + barW + 4.0
					ly := curY + h*0.5
					hAl := "l"
					if rlbl.pos == "ctr" && h >= 10 {
						lx = bx + barW*0.5
						hAl = "ctr"
						if !rlbl.tx.hasColor && !rlbl.hasSP && colorLuminance(fillCol) < 0.52 {
							rlbl.tx.hasColor = true
							rlbl.tx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
						}
					}
					drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, fillCol, gfxgo.Pt(bx+barW, ly), lx, ly, hAl, "mid", theme, clrMap, fonts, out)
				}
			}
			curY += h
		}
	} else {
		connPB.MoveTo(pTop1)
		connPB.LineTo(gfxgo.Pt(c2.X, c2.Y-r2))
		connPB.MoveTo(pBot1)
		connPB.LineTo(gfxgo.Pt(c2.X, c2.Y+r2))
		cur2 := (pl.firstSliceAng - 90.0) * math.Pi / 180.0
		for _, i := range secIdxs {
			av := math.Abs(ser.vals[i])
			sw := 2 * math.Pi * (av / math.Max(subSum, 1e-12))
			midAng := cur2 + sw*0.5
			sliceBox := gfxgo.RectXYWH(c2.X-r2, c2.Y-r2, 2*r2, 2*r2)
			fillP, fillCol, sliceSt, expl := resolvePtPaintStroke(i, sliceBox)
			scx := c2.X + math.Cos(midAng)*r2*expl*0.35
			scy := c2.Y + math.Sin(midAng)*r2*expl*0.35
			p := buildPieSlicePath(scx, scy, r2, r2, 0, cur2, sw)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: p, Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: sliceSt, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			if hasLabels {
				catName := strconv.Itoa(i + 1)
				if i < len(ser.cats) && ser.cats[i] != "" {
					catName = ser.cats[i]
				} else if i < len(cats) && cats[i] != "" {
					catName = cats[i]
				}
				rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, i, catName, ser.vals[i], av/total, 0, false, ser.valNumFmt, cs.date1904)
				if rlbl.text != "" {
					inside := rlbl.pos == "ctr" || rlbl.pos == "inEnd"
					lr := 0.60
					if !inside {
						lr = 1.24
					}
					lx := scx + r2*lr*math.Cos(midAng)
					ly := scy + r2*lr*math.Sin(midAng)
					if inside && !rlbl.tx.hasColor && !rlbl.hasSP && colorLuminance(fillCol) < 0.52 {
						rlbl.tx.hasColor = true
						rlbl.tx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
					}
					hAl := "ctr"
					if !inside {
						if math.Cos(midAng) > 0.25 {
							hAl = "l"
						} else if math.Cos(midAng) < -0.25 {
							hAl = "r"
						}
					}
					edge := gfxgo.Pt(scx+r2*math.Cos(midAng), scy+r2*math.Sin(midAng))
					drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, fillCol, edge, lx, ly, hAl, "mid", theme, clrMap, fonts, out)
				}
			}
			cur2 += sw
		}
	}
	connStroke := chartResolveStroke(pl.hasSerLinesSP, pl.serLinesSP, rgb8Color(0x89, 0x89, 0x89), 0.75, theme, clrMap)
	if connStroke != nil {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: connPB.Build(), Stroke: connStroke, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
}

// buildPieSlicePath 构建实心扇区或环形扇区闭合路径（支持整圆360度与内孔挖洞）
// 入参: cx 圆心横坐标, cy 圆心纵坐标, rx 水平外半径, ry 垂直外半径, innerRatio 内孔半径比例(0至1), stRad 起始弧度, swRad 扫掠弧度
// 返回: gfxgo.Path 构建后的扇区闭合路径
func buildPieSlicePath(cx, cy, rx, ry, innerRatio, stRad, swRad float64) gfxgo.Path {
	var pb gfxgo.PathBuilder
	full := math.Abs(swRad) >= 2*math.Pi-1e-4
	if full {
		addEllipseArcRad(&pb, cx, cy, rx, ry, 0, 2*math.Pi, true)
		pb.Close()
		if innerRatio > 1e-4 {
			addEllipseArcRad(&pb, cx, cy, rx*innerRatio, ry*innerRatio, 0, -2*math.Pi, true)
			pb.Close()
		}
		return pb.Build()
	}
	if innerRatio > 1e-4 {
		irx, iry := rx*innerRatio, ry*innerRatio
		addEllipseArcRad(&pb, cx, cy, rx, ry, stRad, swRad, true)
		pb.LineTo(gfxgo.Pt(cx+irx*math.Cos(stRad+swRad), cy+iry*math.Sin(stRad+swRad)))
		addEllipseArcRad(&pb, cx, cy, irx, iry, stRad+swRad, -swRad, false)
		pb.Close()
		return pb.Build()
	}
	pb.MoveTo(gfxgo.Pt(cx, cy))
	pb.LineTo(gfxgo.Pt(cx+rx*math.Cos(stRad), cy+ry*math.Sin(stRad)))
	addEllipseArcRad(&pb, cx, cy, rx, ry, stRad, swRad, false)
	pb.Close()
	return pb.Build()
}

// drawPie3DSkirt 为3D饼图朝向前方的扇区绘制立体暗色底边厚度裙边并将跨越背面的不连续前景弧分段独立绘制
// 入参: cx 圆心横坐标, cy 圆心纵坐标, rx 水平外半径, ry 垂直外半径, depth 3D厚度高度, stRad 起始弧度, swRad 扫掠弧度, col 裙边填充色, out 场景元素输出切片指针
func drawPie3DSkirt(cx, cy, rx, ry, depth, stRad, swRad float64, col gfxgo.Color, out *[]SceneElement) {
	if !isFiniteFloat(cx) || !isFiniteFloat(cy) || !isFiniteFloat(rx) || !isFiniteFloat(ry) || !isFiniteFloat(depth) || !isFiniteFloat(stRad) || !isFiniteFloat(swRad) {
		return
	}
	twoPi := 2 * math.Pi
	if swRad > twoPi {
		swRad = twoPi
	} else if swRad < -twoPi {
		swRad = -twoPi
	}
	span := math.Abs(swRad)
	if !isFiniteFloat(span) || span <= 1e-4 {
		return
	}
	aStart := math.Mod(stRad, twoPi)
	if swRad < 0 {
		aStart += swRad
	}
	aStart = math.Mod(aStart, twoPi)
	if aStart < 0 {
		aStart += twoPi
	}
	aEnd := aStart + span
	kMin := int(math.Floor(aStart / twoPi))
	kMax := int(math.Floor(aEnd / twoPi))
	for k := kMin; k <= kMax; k++ {
		segLo := math.Max(aStart, float64(2*k)*math.Pi)
		segHi := math.Min(aEnd, float64(2*k+1)*math.Pi)
		if segHi-segLo <= 1e-4 {
			continue
		}
		steps := int(math.Max(4, math.Ceil((segHi-segLo)/(math.Pi/12.0))))
		var pb gfxgo.PathBuilder
		for i := 0; i <= steps; i++ {
			a := segLo + (segHi-segLo)*float64(i)/float64(steps)
			pt := gfxgo.Pt(cx+rx*math.Cos(a), cy+ry*math.Sin(a))
			if i == 0 {
				pb.MoveTo(pt)
			} else {
				pb.LineTo(pt)
			}
		}
		for i := steps; i >= 0; i-- {
			a := segLo + (segHi-segLo)*float64(i)/float64(steps)
			pb.LineTo(gfxgo.Pt(cx+rx*math.Cos(a), cy+ry*math.Sin(a)+depth))
		}
		pb.Close()
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
}

// hasAnyChartDataLabels 综合图表级、系列级、单点覆写、气泡大小与外部标签范围判断是否存在可见标签
// 入参: plotDL 子图级数据标签配置, serDL 系列级数据标签配置, ser 当前系列指针(可为nil)
// 返回: bool 是否存在可见数据标签
func hasAnyChartDataLabels(plotDL, serDL *chartDataLabels, ser *chartSeries) bool {
	if plotDL == nil && serDL == nil {
		return false
	}
	var showVal, showCat, showSer, showPct, showBubble, showCellRange, deleted bool
	hasExtVals := ser != nil && len(ser.extLabelRangeVals) > 0
	hasPts := false
	apply := func(dl *chartDataLabels) {
		if dl == nil {
			return
		}
		if dl.deleted {
			deleted = true
			return
		}
		deleted = false
		if dl.hasShowVal {
			showVal = dl.showVal
		} else if dl.showVal {
			showVal = true
		}
		if dl.hasShowCat {
			showCat = dl.showCatName
		} else if dl.showCatName {
			showCat = true
		}
		if dl.hasShowSer {
			showSer = dl.showSerName
		} else if dl.showSerName {
			showSer = true
		}
		if dl.hasShowPct {
			showPct = dl.showPercent
		} else if dl.showPercent {
			showPct = true
		}
		if dl.hasShowBubble {
			showBubble = dl.showBubbleSize
		} else if dl.showBubbleSize {
			showBubble = true
		}
		if dl.showCellRange {
			showCellRange = true
		}
		if len(dl.extRangeVals) > 0 {
			hasExtVals = true
		}
		for _, pt := range dl.points {
			if pt != nil && !pt.deleted {
				if pt.customText != "" || pt.showVal || pt.showCatName || pt.showSerName || pt.showPercent || pt.showBubbleSize {
					hasPts = true
				}
			}
		}
	}
	apply(plotDL)
	apply(serDL)
	if deleted {
		return false
	}
	return showVal || showCat || showSer || showPct || showBubble || showCellRange || hasExtVals || hasPts
}

// renderRadarChart 渲染极坐标蛛网网格雷达图（standard/marker/filled）
// 入参: cs 图表空间模型指针, pl 子图表结构指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderRadarChart(cs *chartSpace, pl *chartPlot, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	nCat := chartPlotCategoryCount(pl)
	if nCat < 3 || len(pl.series) == 0 {
		return
	}
	cats := chartPlotCategories(pl)
	var valAx *chartAxis
	for _, id := range pl.axIDs {
		if ax, ok := cs.axes[id]; ok && ax.kind == "valAx" {
			valAx = ax
			break
		}
	}
	dMin, dMax := 0.0, math.Inf(-1)
	for si := range pl.series {
		for i, v := range pl.series[si].vals {
			if i < len(pl.series[si].valValid) && !pl.series[si].valValid[i] {
				continue
			}
			if v < dMin {
				dMin = v
			}
			if v > dMax {
				dMax = v
			}
		}
	}
	if math.IsInf(dMax, -1) {
		dMax = 1
	}
	sc := computeNiceAxisScale(dMin, dMax, true, valAx)
	cx, cy := avail.Center().X, avail.Center().Y
	r := math.Max(math.Min(avail.Width(), avail.Height())*0.5-24.0, 18.0)
	gridCol := rgb8Color(0xD9, 0xD9, 0xD9)
	var webPB gfxgo.PathBuilder
	for _, tv := range sc.ticks {
		if !isFiniteFloat(tv) {
			continue
		}
		t := clamp01(mapChartAxisNorm(tv, sc))
		if !isFiniteFloat(t) || t <= 1e-4 {
			continue
		}
		rr := r * t
		for ci := 0; ci < nCat; ci++ {
			ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
			pt := gfxgo.Pt(cx+rr*math.Cos(ang), cy+rr*math.Sin(ang))
			if ci == 0 {
				webPB.MoveTo(pt)
			} else {
				webPB.LineTo(pt)
			}
		}
		webPB.Close()
	}
	for ci := 0; ci < nCat; ci++ {
		ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
		webPB.MoveTo(gfxgo.Pt(cx, cy))
		webPB.LineTo(gfxgo.Pt(cx+r*math.Cos(ang), cy+r*math.Sin(ang)))
	}
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    webPB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(gridCol), Width: 0.6, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	fam, sz, bold, italic, col, _ := chartResolveTextStyle(cs.txPr, chartTextStyle{}, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
	for ci := 0; ci < nCat; ci++ {
		ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
		lx := cx + (r+10.0)*math.Cos(ang)
		ly := cy + (r+10.0)*math.Sin(ang)
		hAl := "ctr"
		if math.Cos(ang) > 0.25 {
			hAl = "l"
		} else if math.Cos(ang) < -0.25 {
			hAl = "r"
		}
		chartDrawTextAligned(cats[ci], lx, ly, hAl, "mid", 0, fam, sz, bold, italic, col, fonts, out)
	}
	for _, tv := range sc.ticks {
		if !isFiniteFloat(tv) {
			continue
		}
		t := clamp01(mapChartAxisNorm(tv, sc))
		if !isFiniteFloat(t) {
			continue
		}
		nf := ""
		if valAx != nil {
			nf = valAx.numFmt
		}
		chartDrawTextAligned(formatChartNumberWithDate1904(tv, nf, cs.date1904), cx-3.0, cy-r*t, "r", "mid", 0, fam, sz*0.9, false, false, col, fonts, out)
	}
	blanks := strings.TrimSpace(cs.dispBlanksAs)
	if blanks == "" {
		blanks = "gap"
	}
	valFmt := ""
	if valAx != nil {
		valFmt = valAx.numFmt
	}
	labelPlacer := &chartLabelPlacer{bounds: avail}
	radarBox := gfxgo.RectXYWH(cx-r, cy-r, 2*r, 2*r)
	var clipPB gfxgo.PathBuilder
	for ci := 0; ci < nCat; ci++ {
		ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
		pt := gfxgo.Pt(cx+r*math.Cos(ang), cy+r*math.Sin(ang))
		if ci == 0 {
			clipPB.MoveTo(pt)
		} else {
			clipPB.LineTo(pt)
		}
	}
	clipPB.Close()
	radarClipPath := clipPB.Build()
	var labelOut []SceneElement
	*out = append(*out, SceneElement{
		Kind: SceneElementClipPush,
		Clip: &SceneClip{Path: radarClipPath, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()},
	})
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(si, cs.colorStyle, theme, clrMap, cs.styleID)
		pts := make([]gfxgo.Point, nCat)
		tVals := make([]float64, nCat)
		valid := make([]bool, nCat)
		rawVals := make([]float64, nCat)
		validCount := 0
		for ci := 0; ci < nCat; ci++ {
			ok := ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci])
			v := 0.0
			if ok {
				v = ser.vals[ci]
			} else if blanks == "zero" || pl.radarStyle == "filled" {
				ok = true
				v = sc.min
				if sc.min <= 0 && sc.max >= 0 {
					v = 0
				}
			}
			valid[ci] = ok
			rawVals[ci] = v
			if ok {
				validCount++
				t := math.Max(0, chartSafeAxisNorm(v, sc))
				tVals[ci] = t
				ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
				pts[ci] = gfxgo.Pt(cx+r*t*math.Cos(ang), cy+r*t*math.Sin(ang))
			}
		}
		if validCount == 0 {
			continue
		}
		st := chartResolveStroke(ser.hasSP, ser.spPr, baseCol, chartDefaultLineWidth, theme, clrMap)
		if pl.radarStyle == "filled" || blanks != "gap" || validCount == nCat {
			var pb gfxgo.PathBuilder
			first := true
			for ci := 0; ci < nCat; ci++ {
				if !valid[ci] {
					continue
				}
				if first {
					pb.MoveTo(pts[ci])
					first = false
				} else {
					pb.LineTo(pts[ci])
				}
			}
			pb.Close()
			var fillP ScenePaint
			opacity := 1.0
			if pl.radarStyle == "filled" {
				if ser.hasSP && (ser.spPr.Fill.Kind == dmlFillLinearGrad || ser.spPr.Fill.Kind == dmlFillPathGrad || ser.spPr.Fill.Kind == dmlFillPattern) {
					fillP = dmlFillToScenePaint(ser.spPr.Fill, radarBox, theme, clrMap, nil)
					opacity = 0.52
				} else {
					fc, hasF := chartResolveFillColor(ser.hasSP, ser.spPr, baseCol, theme, clrMap)
					if hasF {
						fc.A = 0.45
						fillP = SolidScenePaint(fc)
					}
				}
			}
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: opacity},
			})
		} else if st != nil {
			var pb gfxgo.PathBuilder
			for ci := 0; ci < nCat; ci++ {
				next := (ci + 1) % nCat
				if valid[ci] && valid[next] {
					pb.MoveTo(pts[ci])
					pb.LineTo(pts[next])
				}
			}
			if gp := pb.Build(); !gp.Empty() {
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: gp, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1}})
			}
		}
		if pl.radarStyle == "marker" || (ser.marker != nil && ser.marker.symbol != "none") {
			sym := chartAutoMarkers[si%len(chartAutoMarkers)]
			mkSize := chartDefaultMarkerPt
			if ser.marker != nil {
				if ser.marker.symbol != "" && ser.marker.symbol != "auto" {
					sym = ser.marker.symbol
				}
				if ser.marker.size > 0 {
					mkSize = ser.marker.size
				}
			}
			for ci := 0; ci < nCat; ci++ {
				if valid[ci] {
					drawChartMarker(sym, pts[ci], mkSize, baseCol, gfxgo.White, 0.5, out)
				}
			}
		}
		for ci := 0; ci < nCat; ci++ {
			if !valid[ci] || tVals[ci] > 1.0+1e-6 {
				continue
			}
			rlbl := chartResolveDataLabel(pl.dLbls, ser.dLbls, ser, ci, cats[ci], rawVals[ci], 0, 0, false, valFmt, cs.date1904)
			if rlbl.text != "" {
				ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
				lx := pts[ci].X + 6.0*math.Cos(ang)
				ly := pts[ci].Y + 6.0*math.Sin(ang)
				drawChartPointDataLabelResolved(cs, labelPlacer, rlbl, baseCol, pts[ci], lx, ly, "ctr", "mid", theme, clrMap, fonts, &labelOut)
			}
		}
	}
	chartPopClip(out)
	if len(labelOut) > 0 {
		*out = append(*out, labelOut...)
	}
}

// addSmoothPolylinePath 使用Catmull-Rom切线推导三次贝塞尔曲线平滑连接有序点列
// 入参: pb 目标路径构建器指针, pts 有序控制点切片
func addSmoothPolylinePath(pb *gfxgo.PathBuilder, pts []gfxgo.Point) {
	n := len(pts)
	if n == 0 {
		return
	}
	pb.MoveTo(pts[0])
	if n == 1 {
		return
	}
	if n == 2 {
		pb.LineTo(pts[1])
		return
	}
	for i := 0; i < n-1; i++ {
		p0 := pts[i]
		if i > 0 {
			p0 = pts[i-1]
		}
		p1 := pts[i]
		p2 := pts[i+1]
		p3 := pts[i+1]
		if i+2 < n {
			p3 = pts[i+2]
		}
		c1 := gfxgo.Pt(p1.X+(p2.X-p0.X)/6.0, p1.Y+(p2.Y-p0.Y)/6.0)
		c2 := gfxgo.Pt(p2.X-(p3.X-p1.X)/6.0, p2.Y-(p3.Y-p1.Y)/6.0)
		pb.CubicTo(c1, c2, p2)
	}
}

// drawChartMarker 绘制circle/square/diamond/triangle/star/x/plus/dash/dot九种数据点标记
// 入参: symbol 标记符号名称, c 标记中心点坐标, sizePt 标记尺寸(pt), fill 填充色, stroke 边框描边色, strokeW 边框线宽, out 场景元素输出切片指针
func drawChartMarker(symbol string, c gfxgo.Point, sizePt float64, fill, stroke gfxgo.Color, strokeW float64, out *[]SceneElement) {
	if symbol == "" || symbol == "none" {
		return
	}
	r := math.Max(sizePt*0.55, 2.0)
	var pb gfxgo.PathBuilder
	strokeOnly := false
	switch symbol {
	case "square":
		pb.AddRect(gfxgo.RectXYWH(c.X-r, c.Y-r, 2*r, 2*r))
	case "diamond":
		pb.MoveTo(gfxgo.Pt(c.X, c.Y-r*1.2))
		pb.LineTo(gfxgo.Pt(c.X+r*1.2, c.Y))
		pb.LineTo(gfxgo.Pt(c.X, c.Y+r*1.2))
		pb.LineTo(gfxgo.Pt(c.X-r*1.2, c.Y))
		pb.Close()
	case "triangle":
		pb.MoveTo(gfxgo.Pt(c.X, c.Y-r*1.2))
		pb.LineTo(gfxgo.Pt(c.X+r*1.1, c.Y+r*0.9))
		pb.LineTo(gfxgo.Pt(c.X-r*1.1, c.Y+r*0.9))
		pb.Close()
	case "star":
		strokeOnly = true
		pb.MoveTo(gfxgo.Pt(c.X-r, c.Y-r))
		pb.LineTo(gfxgo.Pt(c.X+r, c.Y+r))
		pb.MoveTo(gfxgo.Pt(c.X+r, c.Y-r))
		pb.LineTo(gfxgo.Pt(c.X-r, c.Y+r))
		pb.MoveTo(gfxgo.Pt(c.X, c.Y-r*1.1))
		pb.LineTo(gfxgo.Pt(c.X, c.Y+r*1.1))
	case "x":
		strokeOnly = true
		pb.MoveTo(gfxgo.Pt(c.X-r, c.Y-r))
		pb.LineTo(gfxgo.Pt(c.X+r, c.Y+r))
		pb.MoveTo(gfxgo.Pt(c.X+r, c.Y-r))
		pb.LineTo(gfxgo.Pt(c.X-r, c.Y+r))
	case "plus":
		strokeOnly = true
		pb.MoveTo(gfxgo.Pt(c.X-r, c.Y))
		pb.LineTo(gfxgo.Pt(c.X+r, c.Y))
		pb.MoveTo(gfxgo.Pt(c.X, c.Y-r))
		pb.LineTo(gfxgo.Pt(c.X, c.Y+r))
	case "dash":
		pb.AddRect(gfxgo.RectXYWH(c.X-r*1.2, c.Y-r*0.3, 2.4*r, 0.6*r))
	case "dot":
		pb.AddRect(gfxgo.RectXYWH(c.X, c.Y-r*0.3, r*1.2, 0.6*r))
	default:
		pb.AddCircle(c, r)
	}
	if strokeOnly {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    pb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(fill), Width: math.Max(1.2, r*0.4), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		return
	}
	var st *SceneStroke
	if strokeW > 0 && stroke.A > 0 {
		st = &SceneStroke{Paint: SolidScenePaint(stroke), Width: strokeW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
	}
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     pb.Build(),
			Fill:     SolidScenePaint(fill),
			FillRule: gfxgo.FillNonZero,
			Stroke:   st,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
}

// computeChartErrValues 计算固定值、百分比、标准差、标准误或自定义数组的正负误差幅度
// 入参: ser 数据系列指针, eb 误差线配置结构
// 返回: []float64 正向误差幅度切片, []float64 负向误差幅度切片
func computeChartErrValues(ser *chartSeries, eb chartErrBars) ([]float64, []float64) {
	srcVals := ser.vals
	srcValid := ser.valValid
	if eb.dir == "x" && len(ser.xVals) > 0 {
		srcVals = ser.xVals
		srcValid = ser.xValid
	}
	n := len(srcVals)
	plus := make([]float64, n)
	minus := make([]float64, n)
	if n == 0 {
		return plus, minus
	}
	switch eb.valType {
	case "percentage":
		for i, v := range srcVals {
			d := math.Abs(v) * eb.val / 100.0
			plus[i], minus[i] = d, d
		}
	case "stdDev", "stdErr":
		var validVals []float64
		sum := 0.0
		for i, v := range srcVals {
			if i < len(srcValid) && !srcValid[i] {
				continue
			}
			validVals = append(validVals, v)
			sum += v
		}
		sd := 0.0
		if len(validVals) >= 2 {
			mean := sum / float64(len(validVals))
			sq := 0.0
			for _, v := range validVals {
				diff := v - mean
				sq += diff * diff
			}
			sd = math.Sqrt(sq / float64(len(validVals)-1))
			if eb.valType == "stdErr" {
				sd /= math.Sqrt(float64(len(validVals)))
			} else if eb.val > 0 {
				sd *= eb.val
			}
		}
		for i := range plus {
			plus[i], minus[i] = sd, sd
		}
	case "cust":
		for i := 0; i < n; i++ {
			if i < len(eb.plusVals) {
				plus[i] = math.Abs(eb.plusVals[i])
			}
			if i < len(eb.minusVals) {
				minus[i] = math.Abs(eb.minusVals[i])
			}
		}
	default:
		d := math.Abs(eb.val)
		for i := range plus {
			plus[i], minus[i] = d, d
		}
	}
	return plus, minus
}

// chartSeriesErrMean 计算标准差误差线(stdDev)所对应的系列有效样本算术均值
// 入参: ser 数据系列指针, eb 误差线配置结构
// 返回: float64 样本算术均值, bool 是否应以样本均值作为误差线中心
func chartSeriesErrMean(ser *chartSeries, eb chartErrBars) (float64, bool) {
	if ser == nil || eb.valType != "stdDev" {
		return 0, false
	}
	srcVals := ser.vals
	srcValid := ser.valValid
	if eb.dir == "x" && len(ser.xVals) > 0 {
		srcVals = ser.xVals
		srcValid = ser.xValid
	}
	sum := 0.0
	cnt := 0
	for i, v := range srcVals {
		if (i < len(srcValid) && !srcValid[i]) || !isFiniteFloat(v) {
			continue
		}
		sum += v
		cnt++
	}
	if cnt == 0 {
		return 0, false
	}
	return sum / float64(cnt), true
}

// drawChartSeriesErrBars 按误差类型与方向绘制系列所有有效点的误差线与端帽（完整支持线性轴、对数轴、反向轴、堆叠基准与stdDev均值中心定位）
// 入参: ser 数据系列指针, eb 误差线配置结构, anchors 数据点屏幕锚点坐标切片, validMask 数据点双维有效掩码(可为nil), baseVals 堆叠后基准数值切片(可为nil), errDivisors 百分比堆叠缩放除数切片(可为nil), valSc 对应数值轴刻度结构, plotRect 绘图区矩形, horiz 是否为水平方向误差线, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func drawChartSeriesErrBars(ser *chartSeries, eb chartErrBars, anchors []gfxgo.Point, validMask []bool, baseVals []float64, errDivisors []float64, valSc chartAxisScale, plotRect gfxgo.Rect, horiz bool, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	if len(anchors) == 0 || valSc.isCategory {
		return
	}
	if valSc.logBase < 2 && math.Abs(valSc.max-valSc.min) <= 1e-12 {
		return
	}
	plus, minus := computeChartErrValues(ser, eb)
	stdMean, useStdMean := chartSeriesErrMean(ser, eb)
	st := chartResolveStroke(eb.hasSP, eb.spPr, rgb8Color(0x59, 0x59, 0x59), 0.85, theme, clrMap)
	if st == nil {
		return
	}
	srcVals := ser.vals
	srcValid := ser.valValid
	if eb.dir == "x" && len(ser.xVals) > 0 {
		srcVals = ser.xVals
		srcValid = ser.xValid
	}
	mapCoord := func(v float64) float64 {
		if valSc.logBase >= 2 && v <= 0 {
			v = valSc.min
		}
		t := chartSafeAxisNorm(v, valSc)
		if horiz {
			return plotRect.Min.X + plotRect.Width()*t
		}
		return plotRect.Max.Y - plotRect.Height()*t
	}
	capHalf := 3.0
	var pb gfxgo.PathBuilder
	for i := 0; i < len(anchors) && i < len(plus) && i < len(srcVals); i++ {
		if validMask != nil && (i >= len(validMask) || !validMask[i]) {
			continue
		}
		if i < len(srcValid) && !srcValid[i] {
			continue
		}
		if eb.dir == "y" && i < len(ser.valValid) && !ser.valValid[i] {
			continue
		}
		a := anchors[i]
		baseV := srcVals[i]
		if baseVals != nil && i < len(baseVals) {
			baseV = baseVals[i]
		}
		if useStdMean {
			if errDivisors != nil && i < len(errDivisors) && errDivisors[i] > 0 {
				baseV = stdMean / errDivisors[i]
			} else if baseVals != nil && i < len(baseVals) {
				baseV = baseVals[i] - srcVals[i] + stdMean
			} else {
				baseV = stdMean
			}
		}
		pVal := plus[i]
		mVal := minus[i]
		if errDivisors != nil && i < len(errDivisors) {
			if errDivisors[i] > 0 {
				pVal /= errDivisors[i]
				mVal /= errDivisors[i]
			} else {
				pVal, mVal = 0, 0
			}
		}
		if eb.barType == "minus" {
			pVal = 0
		} else if eb.barType == "plus" {
			mVal = 0
		}
		if pVal <= 0 && mVal <= 0 {
			continue
		}
		hiVal := baseV + pVal
		loVal := baseV - mVal
		if valSc.logBase >= 2 {
			if baseV <= 0 {
				continue
			}
			if loVal <= 0 {
				loVal = math.Max(valSc.min, baseV*1e-4)
			}
		}
		if horiz {
			cBase := a.X
			if useStdMean {
				cBase = mapCoord(baseV)
			}
			cPlus := cBase
			cMinus := cBase
			if pVal > 0 {
				cPlus = mapCoord(hiVal)
			}
			if mVal > 0 {
				cMinus = mapCoord(loVal)
			}
			pb.MoveTo(gfxgo.Pt(cMinus, a.Y))
			pb.LineTo(gfxgo.Pt(cPlus, a.Y))
			if !eb.noEndCap {
				if mVal > 0 {
					pb.MoveTo(gfxgo.Pt(cMinus, a.Y-capHalf))
					pb.LineTo(gfxgo.Pt(cMinus, a.Y+capHalf))
				}
				if pVal > 0 {
					pb.MoveTo(gfxgo.Pt(cPlus, a.Y-capHalf))
					pb.LineTo(gfxgo.Pt(cPlus, a.Y+capHalf))
				}
			}
		} else {
			cBase := a.Y
			if useStdMean {
				cBase = mapCoord(baseV)
			}
			cPlus := cBase
			cMinus := cBase
			if pVal > 0 {
				cPlus = mapCoord(hiVal)
			}
			if mVal > 0 {
				cMinus = mapCoord(loVal)
			}
			pb.MoveTo(gfxgo.Pt(a.X, cPlus))
			pb.LineTo(gfxgo.Pt(a.X, cMinus))
			if !eb.noEndCap {
				if pVal > 0 {
					pb.MoveTo(gfxgo.Pt(a.X-capHalf, cPlus))
					pb.LineTo(gfxgo.Pt(a.X+capHalf, cPlus))
				}
				if mVal > 0 {
					pb.MoveTo(gfxgo.Pt(a.X-capHalf, cMinus))
					pb.LineTo(gfxgo.Pt(a.X+capHalf, cMinus))
				}
			}
		}
	}
	if ep := pb.Build(); !ep.Empty() {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: ep, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
}

// solveLinearSystem 通过部分选主元高斯消元法求解线性方程组Ax=b
// 入参: a 系数方阵, b 右端常数向量
// 返回: []float64 求解出的未知数向量, bool 方程组是否可解
func solveLinearSystem(a [][]float64, b []float64) ([]float64, bool) {
	n := len(b)
	if n == 0 || len(a) != n {
		return nil, false
	}
	mat := make([][]float64, n)
	rhs := make([]float64, n)
	for i := 0; i < n; i++ {
		if len(a[i]) != n || !isFiniteFloat(b[i]) {
			return nil, false
		}
		mat[i] = make([]float64, n)
		for j := 0; j < n; j++ {
			if !isFiniteFloat(a[i][j]) {
				return nil, false
			}
			mat[i][j] = a[i][j]
		}
		rhs[i] = b[i]
	}
	for col := 0; col < n; col++ {
		pivot := col
		maxAbs := math.Abs(mat[col][col])
		if !isFiniteFloat(maxAbs) {
			return nil, false
		}
		for row := col + 1; row < n; row++ {
			v := math.Abs(mat[row][col])
			if !isFiniteFloat(v) {
				return nil, false
			}
			if v > maxAbs {
				maxAbs = v
				pivot = row
			}
		}
		if !isFiniteFloat(maxAbs) || maxAbs < 1e-12 {
			return nil, false
		}
		if pivot != col {
			mat[col], mat[pivot] = mat[pivot], mat[col]
			rhs[col], rhs[pivot] = rhs[pivot], rhs[col]
		}
		for row := col + 1; row < n; row++ {
			f := mat[row][col] / mat[col][col]
			if !isFiniteFloat(f) {
				return nil, false
			}
			for k := col; k < n; k++ {
				mat[row][k] -= f * mat[col][k]
				if !isFiniteFloat(mat[row][k]) {
					return nil, false
				}
			}
			rhs[row] -= f * rhs[col]
			if !isFiniteFloat(rhs[row]) {
				return nil, false
			}
		}
	}
	x := make([]float64, n)
	for i := n - 1; i >= 0; i-- {
		sum := rhs[i]
		for k := i + 1; k < n; k++ {
			sum -= mat[i][k] * x[k]
		}
		xi := sum / mat[i][i]
		if !isFiniteFloat(xi) {
			return nil, false
		}
		x[i] = xi
	}
	return x, true
}

// fitChartPolynomial 对二维样本点执行指定阶数最小二乘多项式拟合
// 入参: pts 二维样本点切片, deg 多项式拟合阶数(1至6)
// 返回: []float64 按升幂排列的多项式系数切片, bool 是否拟合成功
func fitChartPolynomial(pts []chartPoint2D, deg int) ([]float64, bool) {
	m := deg + 1
	if len(pts) < m || deg < 1 || deg > 6 {
		return nil, false
	}
	a := make([][]float64, m)
	b := make([]float64, m)
	for i := 0; i < m; i++ {
		a[i] = make([]float64, m)
	}
	for _, p := range pts {
		xp := make([]float64, 2*deg+1)
		xp[0] = 1
		for k := 1; k <= 2*deg; k++ {
			xp[k] = xp[k-1] * p.x
		}
		for r := 0; r < m; r++ {
			for c := 0; c < m; c++ {
				a[r][c] += xp[r+c]
			}
			b[r] += xp[r] * p.y
		}
	}
	return solveLinearSystem(a, b)
}

// fitChartPolynomialWithIntercept 对二维样本点执行带固定截距c0的最小二乘多项式拟合
// 入参: pts 二维样本点切片, deg 多项式阶数(1至6), intercept 固定常数截距c0
// 返回: []float64 按升幂排列的多项式系数切片, bool 是否拟合成功
func fitChartPolynomialWithIntercept(pts []chartPoint2D, deg int, intercept float64) ([]float64, bool) {
	if len(pts) < deg || deg < 1 || deg > 6 {
		return nil, false
	}
	a := make([][]float64, deg)
	b := make([]float64, deg)
	for i := 0; i < deg; i++ {
		a[i] = make([]float64, deg)
	}
	for _, p := range pts {
		xp := make([]float64, 2*deg+1)
		xp[0] = 1
		for k := 1; k <= 2*deg; k++ {
			xp[k] = xp[k-1] * p.x
		}
		dy := p.y - intercept
		for r := 0; r < deg; r++ {
			for c := 0; c < deg; c++ {
				a[r][c] += xp[r+c+2]
			}
			b[r] += xp[r+1] * dy
		}
	}
	high, ok := solveLinearSystem(a, b)
	if !ok {
		return nil, false
	}
	out := make([]float64, deg+1)
	out[0] = intercept
	copy(out[1:], high)
	return out, true
}

// formatChartPolyEquation 按指定数字格式代码降幂拼接线性或2至6次多项式拟合方程展示文本
// 入参: coeff 按升幂排列的多项式系数切片, numFmt 可选趋势线标签数字格式代码
// 返回: string 格式化后的方程字符串
func formatChartPolyEquation(coeff []float64, numFmt string) string {
	var sb strings.Builder
	sb.WriteString("y = ")
	first := true
	fmtNum := func(v float64) string {
		if strings.TrimSpace(numFmt) != "" && !strings.EqualFold(strings.TrimSpace(numFmt), "general") {
			return formatChartNumber(v, numFmt)
		}
		return fmt.Sprintf("%.4g", v)
	}
	for p := len(coeff) - 1; p >= 0; p-- {
		c := coeff[p]
		if math.Abs(c) < 1e-12 && !(first && p == 0) {
			continue
		}
		if first {
			if c < 0 {
				sb.WriteString("-")
			}
		} else {
			if c < 0 {
				sb.WriteString(" - ")
			} else {
				sb.WriteString(" + ")
			}
		}
		sb.WriteString(fmtNum(math.Abs(c)))
		if p == 1 {
			sb.WriteString("x")
		} else if p > 1 {
			sb.WriteString("x^")
			sb.WriteString(strconv.Itoa(p))
		}
		first = false
	}
	return sb.String()
}

// drawChartTrendline 拟合线性、对数、指数、幂、2至6次多项式或移动平均趋势线并分离绘制曲线与方程标签
// 入参: cs 图表空间模型指针, tr 趋势线配置结构, pts 二维样本点切片, nCat 分类总数, catSc 分类/自变量轴刻度, valSc 数值/因变量轴刻度, isCatX 自变量轴是否为离散分类轴, isHBar 是否为水平条形图坐标系, isArea 是否按面积图分类边缘对齐, plotRect 绘图区矩形, baseCol 默认线条颜色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 曲线场景元素输出切片指针, labelOut 独立方程标签输出切片指针
func drawChartTrendline(cs *chartSpace, tr chartTrendline, pts []chartPoint2D, nCat int, catSc, valSc chartAxisScale, isCatX, isHBar, isArea bool, plotRect gfxgo.Rect, baseCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out, labelOut *[]SceneElement) {
	if isCatX && nCat <= 0 {
		return
	}
	mapPt := func(xv, yv float64) gfxgo.Point {
		var tx float64
		if isCatX {
			if nCat <= 0 {
				tx = 0.5
			} else if isArea {
				if nCat <= 1 {
					tx = 0.5
				} else {
					tx = (xv - 1.0) / float64(nCat-1)
				}
			} else {
				tx = (xv - 0.5) / float64(nCat)
			}
			if catSc.reversed {
				tx = 1.0 - tx
			}
		} else {
			tx = chartSafeAxisNorm(xv, catSc)
		}
		ty := chartSafeAxisNorm(yv, valSc)
		if isHBar {
			return gfxgo.Pt(plotRect.Min.X+plotRect.Width()*ty, plotRect.Max.Y-plotRect.Height()*tx)
		}
		return gfxgo.Pt(plotRect.Min.X+plotRect.Width()*tx, plotRect.Max.Y-plotRect.Height()*ty)
	}
	drawChartTrendlineMapped(cs, tr, pts, mapPt, plotRect, baseCol, theme, clrMap, fonts, out, labelOut)
}

// drawChartTrendlineMapped 使用自定义坐标映射回调执行趋势线拟合、曲线绘制与trendlineLbl样式化渲染
// 入参: cs 图表空间模型指针, tr 趋势线配置结构, pts 二维样本点切片, mapPt 数据坐标到画布坐标映射回调, plotRect 绘图区矩形, baseCol 默认线条颜色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 曲线场景元素输出切片指针, labelOut 独立方程标签输出切片指针
func drawChartTrendlineMapped(cs *chartSpace, tr chartTrendline, pts []chartPoint2D, mapPt func(xv, yv float64) gfxgo.Point, plotRect gfxgo.Rect, baseCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out, labelOut *[]SceneElement) {
	if labelOut == nil {
		labelOut = out
	}
	if len(pts) < 2 {
		return
	}
	st := chartResolveStroke(tr.hasSP, tr.spPr, baseCol, 1.25, theme, clrMap)
	if st == nil {
		return
	}
	if !tr.hasSP || !tr.spPr.Stroke.HasLine || tr.spPr.Stroke.PrstDash == "" {
		st.Dash = []float64{3.0, 2.0}
	}
	if tr.kind == "movingAvg" {
		period := tr.period
		if period < 2 {
			period = 2
		}
		if period > len(pts) {
			return
		}
		var pb gfxgo.PathBuilder
		first := true
		for i := period - 1; i < len(pts); i++ {
			sum := 0.0
			for j := i - period + 1; j <= i; j++ {
				sum += pts[j].y
			}
			pt := mapPt(pts[i].x, sum/float64(period))
			if first {
				pb.MoveTo(pt)
				first = false
			} else {
				pb.LineTo(pt)
			}
		}
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		return
	}
	lblNumFmt := ""
	if tr.label != nil {
		lblNumFmt = strings.TrimSpace(tr.label.numFmt)
	}
	fmtCoeff := func(v float64) string {
		if lblNumFmt != "" && !strings.EqualFold(lblNumFmt, "general") {
			return formatChartNumber(v, lblNumFmt)
		}
		return fmt.Sprintf("%.4g", v)
	}
	var eval func(x float64) (float64, bool)
	var r2Eval func(x float64) (float64, bool)
	var r2Pts []chartPoint2D
	var r2EvalPts []chartPoint2D
	eqLabel := ""
	switch tr.kind {
	case "log":
		var tPts []chartPoint2D
		for _, p := range pts {
			if p.x > 0 {
				tPts = append(tPts, chartPoint2D{x: math.Log(p.x), y: p.y})
				r2Pts = append(r2Pts, p)
			}
		}
		coeff, ok := fitChartPolynomial(tPts, 1)
		if !ok {
			return
		}
		eval = func(x float64) (float64, bool) {
			if x <= 0 {
				return 0, false
			}
			return coeff[0] + coeff[1]*math.Log(x), true
		}
		eqLabel = "y = " + fmtCoeff(coeff[1]) + "ln(x) + " + fmtCoeff(coeff[0])
	case "exp":
		var tPts []chartPoint2D
		for _, p := range pts {
			if p.y > 0 {
				tPts = append(tPts, chartPoint2D{x: p.x, y: math.Log(p.y)})
				r2Pts = append(r2Pts, p)
			}
		}
		var coeff []float64
		var ok bool
		if tr.hasIntercept && tr.intercept > 0 {
			coeff, ok = fitChartPolynomialWithIntercept(tPts, 1, math.Log(tr.intercept))
		} else {
			coeff, ok = fitChartPolynomial(tPts, 1)
		}
		if !ok {
			return
		}
		a := math.Exp(coeff[0])
		b := coeff[1]
		eval = func(x float64) (float64, bool) {
			return a * math.Exp(b*x), true
		}
		r2EvalPts = tPts
		r2Eval = func(x float64) (float64, bool) {
			return coeff[0] + coeff[1]*x, true
		}
		eqLabel = "y = " + fmtCoeff(a) + "e^(" + fmtCoeff(b) + "x)"
	case "power":
		var tPts []chartPoint2D
		for _, p := range pts {
			if p.x > 0 && p.y > 0 {
				tPts = append(tPts, chartPoint2D{x: math.Log(p.x), y: math.Log(p.y)})
				r2Pts = append(r2Pts, p)
			}
		}
		coeff, ok := fitChartPolynomial(tPts, 1)
		if !ok {
			return
		}
		a := math.Exp(coeff[0])
		b := coeff[1]
		eval = func(x float64) (float64, bool) {
			if x <= 0 {
				return 0, false
			}
			return a * math.Pow(x, b), true
		}
		r2EvalPts = tPts
		r2Eval = func(x float64) (float64, bool) {
			return coeff[0] + coeff[1]*x, true
		}
		eqLabel = "y = " + fmtCoeff(a) + "x^" + fmtCoeff(b)
	case "poly":
		r2Pts = pts
		deg := tr.order
		if deg < 2 {
			deg = 2
		}
		maxDeg := len(pts) - 1
		if tr.hasIntercept {
			maxDeg = len(pts)
		}
		if deg > maxDeg {
			deg = maxDeg
		}
		if deg > 64 {
			deg = 64
		}
		if deg < 1 {
			return
		}
		var coeff []float64
		var ok bool
		if tr.hasIntercept {
			coeff, ok = fitChartPolynomialWithIntercept(pts, deg, tr.intercept)
		} else {
			coeff, ok = fitChartPolynomial(pts, deg)
		}
		if !ok {
			return
		}
		eval = func(x float64) (float64, bool) {
			y := 0.0
			xp := 1.0
			for _, c := range coeff {
				y += c * xp
				xp *= x
			}
			return y, true
		}
		eqLabel = formatChartPolyEquation(coeff, lblNumFmt)
	default:
		r2Pts = pts
		var coeff []float64
		var ok bool
		if tr.hasIntercept {
			coeff, ok = fitChartPolynomialWithIntercept(pts, 1, tr.intercept)
		} else {
			coeff, ok = fitChartPolynomial(pts, 1)
		}
		if !ok {
			return
		}
		eval = func(x float64) (float64, bool) {
			return coeff[0] + coeff[1]*x, true
		}
		eqLabel = formatChartPolyEquation(coeff, lblNumFmt)
	}
	if len(r2Pts) == 0 {
		return
	}
	rangePts := pts
	if tr.kind == "log" || tr.kind == "power" {
		rangePts = r2Pts
	}
	xMin, xMax := rangePts[0].x, rangePts[0].x
	for _, p := range rangePts[1:] {
		if p.x < xMin {
			xMin = p.x
		}
		if p.x > xMax {
			xMax = p.x
		}
	}
	xMin -= tr.backward
	xMax += tr.forward
	if (tr.kind == "log" || tr.kind == "power") && xMin <= 0 {
		xMin = rangePts[0].x
		for _, p := range rangePts[1:] {
			if p.x < xMin {
				xMin = p.x
			}
		}
	}
	if xMax <= xMin {
		return
	}
	const samples = 48
	var pb gfxgo.PathBuilder
	var lastPt gfxgo.Point
	started := false
	for i := 0; i <= samples; i++ {
		xv := xMin + (xMax-xMin)*float64(i)/float64(samples)
		yv, ok := eval(xv)
		if !ok || math.IsNaN(yv) || math.IsInf(yv, 0) {
			continue
		}
		pt := mapPt(xv, yv)
		if !started {
			pb.MoveTo(pt)
			started = true
		} else {
			pb.LineTo(pt)
		}
		lastPt = pt
	}
	if !started {
		return
	}
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: pb.Build(), Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
	})
	if tr.dispEq || tr.dispRSqr {
		var labelParts []string
		if tr.dispEq && eqLabel != "" {
			labelParts = append(labelParts, eqLabel)
		}
		if tr.dispRSqr {
			r2Src := r2EvalPts
			if len(r2Src) == 0 {
				r2Src = r2Pts
			}
			r2Fn := r2Eval
			if r2Fn == nil {
				r2Fn = eval
			}
			meanY := 0.0
			for _, p := range r2Src {
				meanY += p.y
			}
			meanY /= float64(len(r2Src))
			ssTot, ssRes := 0.0, 0.0
			for _, p := range r2Src {
				if py, ok := r2Fn(p.x); ok {
					ssRes += (p.y - py) * (p.y - py)
				}
				ssTot += (p.y - meanY) * (p.y - meanY)
			}
			r2 := 1.0
			if ssTot > 1e-12 {
				r2 = math.Max(0, 1.0-ssRes/ssTot)
			}
			r2Text := fmt.Sprintf("%.4f", r2)
			if lblNumFmt != "" && !strings.EqualFold(lblNumFmt, "general") {
				r2Text = formatChartNumber(r2, lblNumFmt)
			}
			labelParts = append(labelParts, "R² = "+r2Text)
		}
		fullText := strings.Join(labelParts, "\n")
		var localTx chartTextStyle
		if tr.label != nil {
			localTx = tr.label.txPr
		}
		fam, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, localTx, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
		tw, th := chartMeasureTextBox(fonts, fam, bold, italic, sz, fullText)
		lx := math.Max(plotRect.Min.X+tw+4.0, math.Min(plotRect.Max.X-4.0, lastPt.X-4.0))
		ly := math.Max(plotRect.Min.Y+8.0, math.Min(plotRect.Max.Y-4.0, lastPt.Y-10.0))
		hAl, vAl := "r", "bot"
		var boxRect gfxgo.Rect
		hasManualBox := false
		if tr.label != nil && tr.label.layout.has {
			if mr, ok := resolveChartManualRect(tr.label.layout, plotRect); ok {
				boxRect = mr
				lx, ly = mr.Center().X, mr.Center().Y
				hAl, vAl = "ctr", "mid"
				hasManualBox = true
			} else if tr.label.layout.hasX || tr.label.layout.hasY {
				lx = plotRect.Min.X + plotRect.Width()*clamp01(tr.label.layout.x)
				ly = plotRect.Min.Y + plotRect.Height()*clamp01(tr.label.layout.y)
				hAl, vAl = "l", "top"
			}
		}
		if tr.label != nil && tr.label.hasSP {
			if !hasManualBox {
				bb := chartLabelBBox(lx, ly, tw, th, hAl, vAl)
				boxRect = gfxgo.RectXYWH(bb.Min.X-3.0, bb.Min.Y-2.0, bb.Width()+6.0, bb.Height()+4.0)
			}
			chartDrawRectBox(boxRect, 2.0, true, tr.label.spPr, nil, nil, 0, theme, clrMap, labelOut)
		}
		chartDrawTextAligned(fullText, lx, ly, hAl, vAl, rot, fam, sz, bold, italic, col, fonts, labelOut)
	}
}

// drawChartDataTable 在绘图区底部绘制与分类列精准对齐的数据表、遵循系列数字格式并防止系列名溢出数据列
// 入参: cs 图表空间模型指针, dt 数据表配置指针, cats 分类标签切片, series 数据系列切片, colors 系列配色切片, valNumFmts 系列回退轴数字格式切片, dtRect 数据表主体矩形, leftPad 左侧系列名列可用留白, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartDataTable(cs *chartSpace, dt *chartDataTable, cats []string, series []chartSeries, colors []gfxgo.Color, valNumFmts []string, dtRect gfxgo.Rect, leftPad float64, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nCat := len(cats)
	nSer := len(series)
	if nCat == 0 || nSer == 0 {
		return
	}
	fams, sz, bold, italic, col, _ := chartResolveTextStyle(cs.txPr, dt.txPr, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
	rowH := dtRect.Height() / float64(nSer+1)
	colW := dtRect.Width() / float64(nCat)
	labelW := math.Max(leftPad-4.0, 44.0)
	labelX := dtRect.Min.X - labelW
	if dt.hasSP && dt.spPr.Fill.Kind != dmlFillInherit && dt.spPr.Fill.Kind != dmlFillNone {
		bgSP := dmlShapeProps{Fill: dt.spPr.Fill}
		chartDrawRectBox(dtRect, 0, true, bgSP, nil, nil, 0, theme, clrMap, out)
		chartDrawRectBox(gfxgo.RectXYWH(labelX, dtRect.Min.Y+rowH, labelW, dtRect.Height()-rowH), 0, true, bgSP, nil, nil, 0, theme, clrMap, out)
	}
	borderCol := rgb8Color(0xBF, 0xBF, 0xBF)
	bStroke := chartResolveStroke(dt.hasSP, dt.spPr, borderCol, 0.5, theme, clrMap)
	var gridPB gfxgo.PathBuilder
	if dt.showOutline {
		gridPB.AddRect(dtRect)
		gridPB.AddRect(gfxgo.RectXYWH(labelX, dtRect.Min.Y+rowH, labelW, dtRect.Height()-rowH))
	}
	if dt.showHorzBorder {
		for r := 1; r <= nSer; r++ {
			y := dtRect.Min.Y + float64(r)*rowH
			gridPB.MoveTo(gfxgo.Pt(labelX, y))
			gridPB.LineTo(gfxgo.Pt(dtRect.Max.X, y))
		}
	}
	if dt.showVertBorder {
		for c := 1; c < nCat; c++ {
			x := dtRect.Min.X + float64(c)*colW
			gridPB.MoveTo(gfxgo.Pt(x, dtRect.Min.Y))
			gridPB.LineTo(gfxgo.Pt(x, dtRect.Max.Y))
		}
	}
	if bStroke != nil {
		if gp := gridPB.Build(); !gp.Empty() {
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: gp, Stroke: bStroke, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
	}
	for c, cat := range cats {
		headTxt := chartTruncateTextToWidth(cat, math.Max(colW-4.0, sz), fams, true, italic, sz, fonts)
		chartDrawTextAligned(headTxt, dtRect.Min.X+(float64(c)+0.5)*colW, dtRect.Min.Y+rowH*0.5, "ctr", "mid", 0, fams, sz, true, italic, col, fonts, out)
	}
	for si, ser := range series {
		ry := dtRect.Min.Y + (float64(si)+1.5)*rowH
		tx := labelX + 3.0
		if dt.showKeys && si < len(colors) {
			var kpb gfxgo.PathBuilder
			kpb.AddRect(gfxgo.RectXYWH(tx, ry-2.5, 5.0, 5.0))
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: kpb.Build(), Fill: SolidScenePaint(colors[si]), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			tx += 8.0
		}
		name := ser.name
		if name == "" {
			name = fmt.Sprintf("S%d", si+1)
		}
		maxNameW := dtRect.Min.X - tx - 3.0
		if maxNameW > 4 {
			name = chartTruncateTextToWidth(name, maxNameW, fams, bold, italic, sz, fonts)
			chartDrawTextAligned(name, tx, ry, "l", "mid", 0, fams, sz, bold, italic, col, fonts, out)
		}
		nf := strings.TrimSpace(ser.valNumFmt)
		if nf == "" && si < len(valNumFmts) {
			nf = strings.TrimSpace(valNumFmts[si])
		}
		if nf == "" {
			nf = "General"
		}
		for ci := 0; ci < nCat; ci++ {
			if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
				txt := formatChartNumberWithDate1904(ser.vals[ci], nf, cs.date1904)
				txt = chartTruncateTextToWidth(txt, math.Max(colW-3.0, sz), fams, bold, italic, sz, fonts)
				chartDrawTextAligned(txt, dtRect.Min.X+(float64(ci)+0.5)*colW, ry, "ctr", "mid", 0, fams, sz, bold, italic, col, fonts, out)
			}
		}
	}
}

// parseCXChartSpace 解析Office 2016+扩展图表<cx:chartSpace>数据维度、系列类型与标题图例
// 入参: data ChartEx XML原始字节, lookup 公式回退查询回调
// 返回: *cxChartSpace 解析出的扩展图表空间模型
func parseCXChartSpace(data []byte, lookup chartFormulaLookup) *cxChartSpace {
	processed, err := chartPreprocessMCE(data, nil)
	if err != nil {
		return nil
	}
	return parseCXChartSpacePreprocessed(processed, lookup, resolveChartLimits(nil, nil, ""))
}

// parseCXChartSpacePreprocessed 在给定图表限额上下文下解析已完成MCE预处理的扩展图表<cx:chartSpace>
// 入参: data 已预处理的ChartEx XML字节, lookup 公式回退查询回调, lim 图表限额控制对象
// 返回: *cxChartSpace 解析出的扩展图表空间模型
func parseCXChartSpacePreprocessed(data []byte, lookup chartFormulaLookup, lim *chartLimits) *cxChartSpace {
	if lim == nil {
		lim = resolveChartLimits(nil, nil, "")
	}
	cx := &cxChartSpace{
		data:   make(map[string]*cxDataTable),
		limits: lim,
	}
	pointBudget := lim
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "spPr":
			if sc.depth <= 2 {
				cx.hasSP = true
				cx.spPr = scanDMLShapeProps(sc)
			}
		case "data":
			if sc.kind == xmlStart {
				dt := scanCXDataTable(sc, pointBudget)
				if dt != nil {
					cx.data[dt.id] = dt
					cx.dataOrder = append(cx.dataOrder, dt.id)
				}
			}
		case "chart":
			if sc.kind == xmlStart {
				scanCXChartBody(sc, cx, pointBudget)
			}
		}
	}
	chartMaterializeCXTables(cx, lookup, pointBudget)
	return cx
}

// chartMaterializeCXTables 对扩展图表空间内全部数据表按原始idx统一对齐展开分类层级与数值维度
// 入参: cx 扩展图表空间模型指针, lookup 公式回退查询回调, budget 单图剩余数据点预算指针
func chartMaterializeCXTables(cx *cxChartSpace, lookup chartFormulaLookup, budget *chartLimits) {
	if cx == nil || len(cx.dataOrder) == 0 {
		return
	}
	var strSets []chartRawStrPts
	var numSets []chartRawNumPts
	for _, id := range cx.dataOrder {
		dt := cx.data[id]
		if dt == nil {
			continue
		}
		for _, lv := range dt.rawCatLevels {
			if lv.present {
				strSets = append(strSets, lv)
			}
		}
		if dt.rawVals.present {
			numSets = append(numSets, dt.rawVals)
		}
	}
	dense, idxToPos, compactLen := chartBuildAlignPlan(strSets, numSets, budget)
	for _, id := range cx.dataOrder {
		dt := cx.data[id]
		if dt == nil {
			continue
		}
		if len(dt.rawCatLevels) > 0 {
			levels := make([][]string, len(dt.rawCatLevels))
			hasAny := false
			for i, lv := range dt.rawCatLevels {
				levels[i] = chartApplyStrPlan(lv, dense, idxToPos, compactLen, budget)
				if len(levels[i]) > 0 {
					hasAny = true
				}
			}
			if hasAny {
				dt.catLevels = levels
				dt.cats = levels[0]
			}
		}
		if len(dt.catLevels) == 0 && dt.catFormula != "" && lookup != nil {
			if cats, _, ok := lookup(dt.catFormula); ok && len(cats) > 0 {
				dt.catLevels = [][]string{cats}
				dt.cats = cats
			}
		}
		if dt.rawVals.present {
			dt.vals, dt.valValid = chartApplyNumPlan(dt.rawVals, dense, idxToPos, compactLen, budget)
		}
		if len(dt.vals) == 0 && dt.valFormula != "" && lookup != nil {
			if _, lv, ok := lookup(dt.valFormula); ok && len(lv) > 0 {
				dt.vals = lv
				dt.valValid = make([]bool, len(lv))
				for i, v := range lv {
					dt.valValid[i] = !math.IsNaN(v) && !math.IsInf(v, 0)
				}
			}
		}
		dt.rawCatLevels = nil
		dt.rawVals = chartRawNumPts{}
	}
}

// scanCXDataTable 扫描<cx:data>内的分类字符串维度与数值维度缓存
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: *cxDataTable 解析出的扩展数据表指针
func scanCXDataTable(sc *xmlScanner, budget *chartLimits) *cxDataTable {
	dt := &cxDataTable{id: sc.attrValue("id")}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "strDim":
					dimType := sc.attrValue("type")
					if sc.kind == xmlStart {
						f, rawLevels := scanCXStrDimRaw(sc, budget)
						if dimType == "" || dimType == "cat" || dimType == "geo" {
							if dimType == "geo" {
								dt.isGeo = true
							}
							dt.catFormula = f
							dt.rawCatLevels = rawLevels
						}
					}
					continue
				case "numDim":
					dimType := sc.attrValue("type")
					if sc.kind == xmlStart {
						if dimType == "size" {
							sc.skipElement()
							continue
						}
						f, rawVals := scanCXNumDimRaw(sc, budget)
						dt.valFormula = f
						dt.rawVals = rawVals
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
	return dt
}

// scanCXStrDimRaw 扫描<cx:strDim>公式与全部<cx:lvl>原始索引分类字符串层级
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 分类单元格公式, []chartRawStrPts 多层级原始索引字符串点集切片
func scanCXStrDimRaw(sc *xmlScanner, budget *chartLimits) (string, []chartRawStrPts) {
	var formula string
	var levels []chartRawStrPts
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "f":
				if sc.kind == xmlStart {
					formula = strings.TrimSpace(sc.readElementText())
					continue
				}
			case "lvl":
				maxLv := chartLimitsMaxCatLevels(budget)
				if len(levels) >= maxLv {
					chartLimitsWarnCatLevels(budget, fmt.Sprintf("chart category levels exceeded limit %d", maxLv))
				} else if chartReservePointBudget(budget, 1) {
					if sc.kind == xmlStart {
						levels = append(levels, scanCXLevelStrPtsRaw(sc, budget))
						continue
					}
					levels = append(levels, chartRawStrPts{})
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return formula, levels
}

// scanCXLevelStrPtsRaw 扫描<cx:lvl>中按idx索引的原始<cx:pt>文本点集
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: chartRawStrPts 原始索引字符串点集
func scanCXLevelStrPtsRaw(sc *xmlScanner, budget *chartLimits) chartRawStrPts {
	var entries []chartStrPt
	var posByIdx map[int64]int
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("pt") {
				idx, okIdx := parseIntBytes(attrOrEmpty(sc, "idx"))
				txt := ""
				if sc.kind == xmlStart {
					txt = sc.readElementText()
				}
				if okIdx && idx >= 0 {
					val := strings.TrimSpace(txt)
					if posByIdx != nil {
						if pos, exists := posByIdx[idx]; exists {
							entries[pos].val = val
							continue
						}
					}
					if chartReservePointBudget(budget, 1) {
						if posByIdx == nil {
							posByIdx = make(map[int64]int)
						}
						posByIdx[idx] = len(entries)
						entries = append(entries, chartStrPt{idx: idx, val: val})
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
	return chartRawStrPts{entries: entries, present: true}
}

// scanCXNumDimRaw 扫描<cx:numDim>公式与<cx:pt>原始索引浮点数值点集
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: string 数值单元格公式, chartRawNumPts 原始索引数值点集
func scanCXNumDimRaw(sc *xmlScanner, budget *chartLimits) (string, chartRawNumPts) {
	var formula string
	var entries []chartNumPt
	var posByIdx map[int64]int
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "f":
				if sc.kind == xmlStart {
					formula = strings.TrimSpace(sc.readElementText())
					continue
				}
			case "pt":
				idx, okIdx := parseIntBytes(attrOrEmpty(sc, "idx"))
				raw := ""
				if sc.kind == xmlStart {
					raw = sc.readElementText()
				}
				if okIdx && idx >= 0 {
					fv, err := strconv.ParseFloat(strings.TrimSpace(raw), 64)
					isOK := err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0)
					if !isOK {
						fv = 0
					}
					if posByIdx != nil {
						if pos, exists := posByIdx[idx]; exists {
							entries[pos].val = fv
							entries[pos].valid = isOK
							continue
						}
					}
					if chartReservePointBudget(budget, 1) {
						if posByIdx == nil {
							posByIdx = make(map[int64]int)
						}
						posByIdx[idx] = len(entries)
						entries = append(entries, chartNumPt{idx: idx, val: fv, valid: isOK})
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
	return formula, chartRawNumPts{entries: entries, present: true}
}

// scanCXChartBody 扫描<cx:chart>标题、图例与<cx:plotArea>系列和坐标轴集合
// 入参: sc XML流式扫描器, cx 目标扩展图表空间模型指针, budget 单图剩余数据点预算指针
func scanCXChartBody(sc *xmlScanner, cx *cxChartSpace, budget *chartLimits) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "title":
				if depth == 1 {
					cx.title = scanCXTitle(sc)
					continue
				}
			case "legend":
				if depth == 1 {
					lg := &chartLegend{pos: sc.attrValue("pos")}
					if lg.pos == "" {
						lg.pos = "t"
					}
					if ov, ok := sc.attrString("overlay"); ok {
						lg.overlay = parseXMLBoolAttr(ov)
					}
					if sc.kind == xmlStart {
						lDepth := 1
						for lDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if lDepth == 1 {
									switch string(sc.local) {
									case "spPr":
										lg.hasSP = true
										lg.spPr = scanDMLShapeProps(sc)
										continue
									case "txPr":
										lg.txPr = scanChartTextProps(sc)
										continue
									}
								}
								if sc.kind == xmlStart {
									lDepth++
								}
							case xmlEnd:
								lDepth--
							}
						}
					}
					cx.legend = lg
					continue
				}
			case "series":
				cx.series = append(cx.series, scanCXSeries(sc, budget))
				continue
			case "axis":
				if ax := scanCXAxis(sc); ax != nil {
					cx.axes = append(cx.axes, ax)
				}
				continue
			case "spPr":
				if depth == 2 {
					cx.plotHasSP = true
					cx.plotSP = scanDMLShapeProps(sc)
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
	cxBindAxes(cx)
}

// cxBindAxes 依据各系列cx:axisId绑定关系精确分配主分类轴、主数值轴与次数值轴并在缺省时按轴列表顺序回退
// 入参: cx 扩展图表空间模型指针
func cxBindAxes(cx *cxChartSpace) {
	if cx == nil || len(cx.axes) == 0 {
		return
	}
	axByID := make(map[int64]*cxAxis, len(cx.axes))
	for _, ax := range cx.axes {
		if ax != nil && ax.hasID {
			axByID[ax.id] = ax
		}
	}
	for _, s := range cx.series {
		if strings.EqualFold(s.layoutID, "paretoLine") {
			continue
		}
		for _, id := range s.axisIDs {
			ax := axByID[id]
			if ax == nil {
				continue
			}
			if ax.isVal {
				if cx.valAxis == nil {
					cx.valAxis = ax
				}
			} else if cx.catAxis == nil {
				cx.catAxis = ax
			}
		}
	}
	for _, s := range cx.series {
		isSec := strings.EqualFold(s.layoutID, "paretoLine")
		for _, id := range s.axisIDs {
			ax := axByID[id]
			if ax == nil {
				continue
			}
			if !ax.isVal {
				if cx.catAxis == nil {
					cx.catAxis = ax
				}
				continue
			}
			if isSec {
				if cx.secValAxis == nil && ax != cx.valAxis {
					cx.secValAxis = ax
				}
			} else if cx.valAxis != nil && ax != cx.valAxis && cx.secValAxis == nil {
				cx.secValAxis = ax
			}
		}
	}
	for _, ax := range cx.axes {
		if ax == nil {
			continue
		}
		if !ax.isVal {
			if cx.catAxis == nil {
				cx.catAxis = ax
			}
		} else {
			if cx.valAxis == nil && ax != cx.secValAxis {
				cx.valAxis = ax
			} else if cx.secValAxis == nil && ax != cx.valAxis {
				cx.secValAxis = ax
			}
		}
	}
}

// scanCXAxis 扫描<cx:axis>扩展图表坐标轴的类型、标题、刻度极值、格式、线条样式与网格线配置
// 入参: sc XML流式扫描器
// 返回: *cxAxis 解析出的扩展坐标轴结构
func scanCXAxis(sc *xmlScanner) *cxAxis {
	ax := &cxAxis{}
	if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
		ax.id = id
		ax.hasID = true
	}
	if h, ok := sc.attrString("hidden"); ok {
		ax.hidden = parseXMLBoolAttr(h)
	}
	if sc.kind != xmlStart {
		return ax
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "valScaling":
					ax.isVal = true
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "min")); ok {
						ax.hasMin = true
						ax.min = v
					}
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "max")); ok {
						ax.hasMax = true
						ax.max = v
					}
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "majorUnit")); ok && v > 0 {
						ax.hasMajorUnit = true
						ax.majorUnit = v
					}
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "logBase")); ok && v >= 2 {
						ax.logBase = v
					}
				case "catScaling":
					ax.isVal = false
					if d, ok := sc.attrString("date"); ok && parseXMLBoolAttr(d) {
						ax.isDate = true
					}
					if u := sc.attrValue("baseTimeUnit"); u != "" {
						ax.isDate = true
						ax.baseTimeUnit = u
					}
				case "dateScaling":
					ax.isVal = false
					ax.isDate = true
					if u := sc.attrValue("baseTimeUnit"); u != "" {
						ax.baseTimeUnit = u
					}
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "min")); ok {
						ax.hasMin = true
						ax.min = v
					}
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "max")); ok {
						ax.hasMax = true
						ax.max = v
					}
					if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "majorUnit")); ok && v > 0 {
						ax.hasMajorUnit = true
						ax.majorUnit = v
					}
				case "title":
					if t := scanCXTitle(sc); t != nil {
						ax.title = t.text
						ax.titleTxPr = t.txPr
					}
					continue
				case "majorGridlines":
					ax.hasMajorGrid = true
					if sc.kind == xmlStart {
						ax.majorGridSP = scanChartContainerSP(sc)
					}
					continue
				case "minorGridlines":
					ax.hasMinorGrid = true
					if sc.kind == xmlStart {
						ax.minorGridSP = scanChartContainerSP(sc)
					}
					continue
				case "spPr":
					ax.hasSP = true
					ax.spPr = scanDMLShapeProps(sc)
					continue
				case "txPr":
					ax.txPr = scanChartTextProps(sc)
					continue
				case "numFmt":
					if fc := sc.attrValue("formatCode"); fc != "" {
						ax.numFmt = fc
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
	return ax
}

// scanCXTitle 扫描<cx:title>扩展图表标题文本、图形属性与文字样式
// 入参: sc XML流式扫描器
// 返回: *chartTitle 解析出的图表标题结构
func scanCXTitle(sc *xmlScanner) *chartTitle {
	t := &chartTitle{}
	if ov, ok := sc.attrString("overlay"); ok {
		t.overlay = parseXMLBoolAttr(ov)
	}
	if sc.kind != xmlStart {
		return t
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "rich":
				if sc.kind == xmlStart {
					txt, st := scanChartRichText(sc)
					t.text = txt
					t.txPr = mergeChartTextStyle(t.txPr, st)
					continue
				}
			case "v":
				if sc.kind == xmlStart {
					t.text = strings.TrimSpace(sc.readElementText())
					continue
				}
			case "spPr":
				if depth == 1 {
					t.hasSP = true
					t.spPr = scanDMLShapeProps(sc)
					continue
				}
			case "txPr":
				if depth == 1 {
					t.txPr = mergeChartTextStyle(t.txPr, scanChartTextProps(sc))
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
	return t
}

// scanCXDataPoint 扫描单个<cx:dataPt>的数据点索引与图形属性覆写
// 入参: sc XML流式扫描器
// 返回: *cxDataPoint 解析出的扩展数据点结构
func scanCXDataPoint(sc *xmlScanner) *cxDataPoint {
	dp := &cxDataPoint{}
	if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
		dp.idx = int(idx)
	}
	if sc.kind != xmlStart {
		return dp
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("spPr") {
				dp.hasSP = true
				dp.spPr = scanDMLShapeProps(sc)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return dp
}

// scanCXSeries 扫描单个<cx:series>的全部布局属性、数据点样式、瀑布连接线、直方溢箱、箱线可见性与标签配置
// 入参: sc XML流式扫描器, budget 单图剩余数据点预算指针
// 返回: cxSeries 解析出的扩展图表系列结构
func scanCXSeries(sc *xmlScanner, budget *chartLimits) cxSeries {
	ser := cxSeries{
		layoutID:   sc.attrValue("layoutId"),
		dataPoints: make(map[int]*cxDataPoint),
		subtotals:  make(map[int]bool),
		showVal:    true,
	}
	if sc.kind != xmlStart {
		return ser
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "tx":
				if sc.kind == xmlStart {
					ser.name, _, _ = scanChartTx(sc, chartTextStyle{}, budget)
					continue
				}
			case "spPr":
				if depth == 1 {
					ser.hasSP = true
					ser.spPr = scanDMLShapeProps(sc)
					continue
				}
			case "dataPt":
				if depth == 1 {
					dp := scanCXDataPoint(sc)
					if dp != nil {
						ser.dataPoints[dp.idx] = dp
					}
					continue
				}
			case "dataLabels":
				ser.hasDataLabels = true
				ser.dataLabelPos = sc.attrValue("pos")
				if sc.kind == xmlStart {
					dlDepth := 1
					for dlDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if dlDepth == 1 {
								switch string(sc.local) {
								case "numFmt":
									if fc := sc.attrValue("formatCode"); fc != "" {
										ser.dataLabelNumFmt = fc
									}
								case "spPr":
									ser.hasDataLabelSP = true
									ser.dataLabelSP = scanDMLShapeProps(sc)
									continue
								case "txPr":
									ser.dataLabelTxPr = scanChartTextProps(sc)
									continue
								case "separator":
									if sc.kind == xmlStart {
										ser.dataLabelSeparator = sc.readElementText()
										continue
									}
								case "visibility":
									if v, ok := sc.attrString("value"); ok {
										ser.showVal = parseXMLBoolAttr(v)
									}
									if v, ok := sc.attrString("categoryName"); ok {
										ser.showCat = parseXMLBoolAttr(v)
									}
									if v, ok := sc.attrString("seriesName"); ok {
										ser.showSer = parseXMLBoolAttr(v)
									}
									if v, ok := sc.attrString("percentage"); ok {
										ser.showPercent = parseXMLBoolAttr(v)
									}
									if v, ok := sc.attrString("leaderLines"); ok {
										ser.showLeaderLines = parseXMLBoolAttr(v)
									}
								}
							}
							if sc.kind == xmlStart {
								dlDepth++
							}
						case xmlEnd:
							dlDepth--
						}
					}
					continue
				}
			case "geography":
				if v := sc.attrValue("projectionType"); v != "" {
					ser.geoProjection = v
				}
				if v := sc.attrValue("viewedRegionType"); v != "" {
					ser.geoViewedRegion = v
				}
				if v := sc.attrValue("cultureLanguage"); v != "" {
					ser.geoCultureLang = v
				}
				if v := sc.attrValue("cultureRegion"); v != "" {
					ser.geoCultureRegion = v
				}
			case "geoCache":
				ser.hasGeoCache = true
				if sc.kind == xmlStart {
					ser.geoCacheRaw = strings.TrimSpace(chartReadInnerXML(sc))
					continue
				}
			case "colorMappingType":
				if v := sc.attrValue("val"); v != "" {
					ser.colorMapMode = v
				} else if v := sc.attrValue("type"); v != "" {
					ser.colorMapMode = v
				}
			case "valueColorPositions":
				if c, ok := parseIntBytes(attrOrEmpty(sc, "count")); ok {
					if c == 3 && ser.colorMapMode == "" {
						ser.colorMapMode = "diverging"
					} else if c == 2 && ser.colorMapMode == "" {
						ser.colorMapMode = "sequential"
					}
				}
			case "valueColors":
				if sc.kind == xmlStart {
					vcDepth := 1
					for vcDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if vcDepth == 1 {
								var targetClr *dmlColorSpec
								var targetHas *bool
								switch string(sc.local) {
								case "minColor":
									targetClr = &ser.minColor
									targetHas = &ser.hasMinColor
								case "midColor":
									targetClr = &ser.midColor
									targetHas = &ser.hasMidColor
								case "maxColor":
									targetClr = &ser.maxColor
									targetHas = &ser.hasMaxColor
								}
								if targetClr != nil && sc.kind == xmlStart {
									cDepth := 1
									for cDepth > 0 && sc.next() {
										switch sc.kind {
										case xmlStart, xmlSelfClose:
											if cDepth == 1 && isDMLColorTag(sc.local) {
												*targetClr = scanDMLColorElement(sc)
												if targetClr.Kind != dmlColorNone {
													*targetHas = true
												}
												continue
											}
											if sc.kind == xmlStart {
												cDepth++
											}
										case xmlEnd:
											cDepth--
										}
									}
									continue
								}
							}
							if sc.kind == xmlStart {
								vcDepth++
							}
						case xmlEnd:
							vcDepth--
						}
					}
					continue
				}
			case "dataId":
				ser.dataID = sc.attrValue("val")
			case "axisId":
				if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
					ser.axisIDs = append(ser.axisIDs, id)
				} else if sc.kind == xmlStart {
					if id, err := strconv.ParseInt(strings.TrimSpace(sc.readElementText()), 10, 64); err == nil {
						ser.axisIDs = append(ser.axisIDs, id)
					}
					continue
				}
			case "aggregation":
				ser.binByCategory = true
			case "connectorLines":
				if !ser.hasConnectorLines {
					ser.hasConnectorLines = true
					ser.showConnectorLines = true
				}
				if sc.kind == xmlStart {
					ser.hasConnectorSP = true
					ser.connectorSP = scanChartContainerSP(sc)
					continue
				}
			case "parentLabelLayout":
				if v := sc.attrValue("val"); v != "" {
					ser.parentLabelLayout = v
				}
			case "binning":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "overflow")); ok {
					ser.hasOverflowBin = true
					ser.overflowBin = v
				}
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "underflow")); ok {
					ser.hasUnderflowBin = true
					ser.underflowBin = v
				}
				if v, ok := sc.attrString("binByCategory"); ok {
					ser.binByCategory = parseXMLBoolAttr(v)
				}
			case "overflow":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
					ser.hasOverflowBin = true
					ser.overflowBin = v
				} else if sc.kind == xmlStart {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(sc.readElementText()), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
						ser.hasOverflowBin = true
						ser.overflowBin = fv
					}
					continue
				}
			case "underflow":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok {
					ser.hasUnderflowBin = true
					ser.underflowBin = v
				} else if sc.kind == xmlStart {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(sc.readElementText()), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
						ser.hasUnderflowBin = true
						ser.underflowBin = fv
					}
					continue
				}
			case "binByCategory":
				if v, ok := sc.attrString("val"); ok {
					ser.binByCategory = parseXMLBoolAttr(v)
				} else {
					ser.binByCategory = true
				}
			case "idx":
				if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
					ser.subtotals[int(v)] = true
				}
			case "binCount":
				if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
					ser.binCount = int(v)
				} else if sc.kind == xmlStart {
					if tv, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil && tv > 0 {
						ser.binCount = tv
					}
					continue
				}
			case "binSize":
				if v, ok := chartParseFiniteFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
					ser.binWidth = v
				} else if sc.kind == xmlStart {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(sc.readElementText()), 64); err == nil && fv > 0 && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
						ser.binWidth = fv
					}
					continue
				}
			case "statistics":
				if qm := sc.attrValue("quartileMethod"); qm != "" {
					ser.quartileMethod = qm
				}
			case "visibility":
				if v, ok := sc.attrString("value"); ok {
					ser.hasDataLabels = true
					ser.showVal = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("categoryName"); ok {
					ser.hasDataLabels = true
					ser.showCat = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("seriesName"); ok {
					ser.hasDataLabels = true
					ser.showSer = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("connectorLines"); ok {
					ser.hasConnectorLines = true
					ser.showConnectorLines = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("meanLine"); ok {
					ser.hasShowMeanLine = true
					ser.showMeanLine = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("meanMarker"); ok {
					ser.hasShowMeanMarker = true
					ser.showMeanMarker = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("nonoutliers"); ok {
					ser.hasShowInnerPoints = true
					ser.showInnerPoints = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("outliers"); ok {
					ser.hasShowOutliers = true
					ser.showOutliers = parseXMLBoolAttr(v)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ser
}

// cxResolveSeriesData 按series.dataID解析对应cxDataTable，缺失时按dataOrder回退
// 入参: cx 扩展图表空间模型指针, serIdx 系列序号
// 返回: *cxDataTable 关联数据表指针
func cxResolveSeriesData(cx *cxChartSpace, serIdx int) *cxDataTable {
	if cx == nil || serIdx < 0 || serIdx >= len(cx.series) {
		return nil
	}
	ser := cx.series[serIdx]
	if dt := cx.data[ser.dataID]; dt != nil {
		return dt
	}
	if serIdx < len(cx.dataOrder) {
		return cx.data[cx.dataOrder[serIdx]]
	}
	if len(cx.dataOrder) > 0 {
		return cx.data[cx.dataOrder[0]]
	}
	return nil
}

// cxResolvePointStyle 结合数据点级与系列级spPr解析最终填充画刷、主色、描边与视觉特效
// 入参: ser 扩展系列结构, ptIdx 数据点索引, fallbackCol 回退颜色, rect 图形外包矩形, defStroke 默认描边, theme 文档主题数据, clrMap 颜色映射表
// 返回: ScenePaint 填充画刷, gfxgo.Color 代表主色, *SceneStroke 描边样式, *SceneEffects 视觉特效指针
func cxResolvePointStyle(ser cxSeries, ptIdx int, fallbackCol gfxgo.Color, rect gfxgo.Rect, defStroke *SceneStroke, theme *themeData, clrMap map[string]string) (ScenePaint, gfxgo.Color, *SceneStroke, *SceneEffects) {
	hasSP := ser.hasSP
	sp := ser.spPr
	if dp, ok := ser.dataPoints[ptIdx]; ok && dp != nil && dp.hasSP {
		if !hasSP {
			hasSP = true
			sp = dp.spPr
		} else {
			if dp.spPr.Fill.Kind != dmlFillInherit {
				sp.Fill = dp.spPr.Fill
			}
			if dp.spPr.Stroke.HasLine {
				sp.Stroke = dp.spPr.Stroke
			}
			if dmlEffectsToSceneEffects(dp.spPr.Effects, theme, clrMap, nil) != nil {
				sp.Effects = dp.spPr.Effects
			}
		}
	}
	fillCol, hasFill := chartResolveFillColor(hasSP, sp, fallbackCol, theme, clrMap)
	var fillP ScenePaint
	if hasFill {
		if hasSP && (sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern) {
			fillP = dmlFillToScenePaint(sp.Fill, rect, theme, clrMap, nil)
		} else {
			fillP = SolidScenePaint(fillCol)
		}
	}
	st := defStroke
	if hasSP && sp.Stroke.HasLine {
		st = dmlStrokeToSceneStroke(sp.Stroke, rect, theme, clrMap, nil)
	}
	var eff *SceneEffects
	if hasSP {
		eff = dmlEffectsToSceneEffects(sp.Effects, theme, clrMap, nil)
	}
	return fillP, fillCol, st, eff
}

// cxFormatDataLabel 按系列数据标签可见性开关、数字格式、占比与分隔符拼接展示文本
// 入参: ser 扩展系列结构, cat 分类名称, val 数值, pct 占比(0至1), hasPct 是否存在有效占比, numFmt 回退数字格式代码
// 返回: string 拼装后的数据标签文本
func cxFormatDataLabel(ser cxSeries, cat string, val, pct float64, hasPct bool, numFmt string) string {
	if !ser.hasDataLabels || (!ser.showVal && !ser.showCat && !ser.showSer && !ser.showPercent) {
		return ""
	}
	effFmt := strings.TrimSpace(ser.dataLabelNumFmt)
	if effFmt == "" {
		effFmt = numFmt
	}
	if effFmt == "" {
		effFmt = "General"
	}
	sep := ser.dataLabelSeparator
	if sep == "" {
		sep = ", "
	}
	var parts []string
	if ser.showSer && ser.name != "" {
		parts = append(parts, ser.name)
	}
	if ser.showCat && cat != "" {
		parts = append(parts, cat)
	}
	if ser.showVal {
		parts = append(parts, formatChartNumber(val, effFmt))
	}
	if ser.showPercent && hasPct {
		pctFmt := "0%"
		if strings.Contains(effFmt, "%") {
			pctFmt = effFmt
		}
		parts = append(parts, formatChartNumber(pct, pctFmt))
	}
	return strings.Join(parts, sep)
}

// cxDrawStyledDataLabel 按系列cx:dataLabels的txPr、spPr与引线配置绘制单个ChartEx数据标签
// 入参: ser 扩展系列结构, lbl 文本内容, anchorPt 数据点锚点, lx,ly 标签坐标, hAl,vAl 对齐方式, defCol 默认文字色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func cxDrawStyledDataLabel(ser cxSeries, lbl string, anchorPt gfxgo.Point, lx, ly float64, hAl, vAl string, defCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	if lbl == "" {
		return
	}
	fam, sz, bold, italic, col, rot := chartResolveTextStyle(chartTextStyle{}, ser.dataLabelTxPr, chartDefaultLabelPt, false, defCol, theme, clrMap)
	if ser.showLeaderLines && math.Hypot(lx-anchorPt.X, ly-anchorPt.Y) > 6.0 {
		var lpb gfxgo.PathBuilder
		lpb.MoveTo(anchorPt)
		lpb.LineTo(gfxgo.Pt(lx, ly))
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    lpb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xA6, 0xA6, 0xA6)), Width: 0.65, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
	if ser.hasDataLabelSP {
		tw, th := chartMeasureTextBox(fonts, fam, bold, italic, sz, lbl)
		bb := chartLabelBBox(lx, ly, tw, th, hAl, vAl)
		box := gfxgo.RectXYWH(bb.Min.X-2.5, bb.Min.Y-1.5, bb.Width()+5.0, bb.Height()+3.0)
		chartDrawRectBox(box, 2.0, true, ser.dataLabelSP, nil, nil, 0, theme, clrMap, out)
	}
	chartDrawTextAligned(lbl, lx, ly, hAl, vAl, rot, fam, sz, bold, italic, col, fonts, out)
}

// cxBuildScaleFromAxis 使用cx.valAxis的min/max/majorUnit/logBase求解数值轴刻度结构
// 入参: dMin 数据最小值, dMax 数据最大值, includeZero 是否强制包含零点, valAx 扩展数值轴配置指针
// 返回: chartAxisScale 求解后的数值轴刻度结构
func cxBuildScaleFromAxis(dMin, dMax float64, includeZero bool, valAx *cxAxis) chartAxisScale {
	if valAx == nil {
		return computeNiceAxisScale(dMin, dMax, includeZero, nil)
	}
	ax := &chartAxis{
		hasMin:       valAx.hasMin,
		min:          valAx.min,
		hasMax:       valAx.hasMax,
		max:          valAx.max,
		hasMajorUnit: valAx.hasMajorUnit,
		majorUnit:    valAx.majorUnit,
		logBase:      valAx.logBase,
		numFmt:       valAx.numFmt,
	}
	if ax.logBase >= 2 && isFiniteFloat(ax.logBase) {
		includeZero = false
		if !isFiniteFloat(dMax) || dMax <= 0 {
			dMin, dMax = 1, ax.logBase
		}
	}
	return computeNiceAxisScale(dMin, dMax, includeZero, ax)
}

// chartReadInnerXML 读取当前已进入开始标签内的原始内部XML字符串并消耗至对应结束标签
// 入参: sc XML流式扫描器
// 返回: string 原始内部XML内容
func chartReadInnerXML(sc *xmlScanner) string {
	if sc.kind != xmlStart {
		return ""
	}
	start := sc.pos
	end := start
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
			if depth == 0 {
				end = sc.tagStart
			}
		}
	}
	if start < 0 || end < start || end > len(sc.data) {
		return ""
	}
	return string(sc.data[start:end])
}

// cxComputePlotRect 根据valAxis与catAxis显隐、字体样式、标题样式与刻度标签宽度计算精确绘图矩形
// 入参: avail 可用矩形区域, ySc Y轴刻度结构, valAx 扩展数值轴指针, catAx 扩展分类轴指针, rightExtra 右侧额外留白(如帕累托副轴), theme 文档主题数据, fonts 字体目录
// 返回: gfxgo.Rect 计算后的内部绘图区矩形
func cxComputePlotRect(avail gfxgo.Rect, ySc chartAxisScale, valAx, catAx *cxAxis, rightExtra float64, theme *themeData, fonts *fontCatalog) gfxgo.Rect {
	defCol := rgb8Color(0x59, 0x59, 0x59)
	leftPad := 12.0
	if valAx == nil || !valAx.hidden {
		nf := "General"
		var valTx chartTextStyle
		if valAx != nil {
			if valAx.numFmt != "" {
				nf = valAx.numFmt
			}
			valTx = valAx.txPr
		}
		vFam, vSz, vBold, vItalic, _, _ := chartResolveTextStyle(chartTextStyle{}, valTx, chartDefaultAxisPt, false, defCol, theme, nil)
		maxLblW := 24.0
		for _, tv := range ySc.ticks {
			w := chartMeasureLine(fonts, vFam, vBold, vItalic, vSz, formatChartNumber(tv, nf))
			if w > maxLblW {
				maxLblW = w
			}
		}
		leftPad = maxLblW + 10.0
		if valAx != nil && strings.TrimSpace(valAx.title) != "" {
			_, vtSz, _, _, _, _ := chartResolveTextStyle(chartTextStyle{}, valAx.titleTxPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, nil)
			leftPad += vtSz*1.4 + 8.0
		}
	}
	if leftPad > avail.Width()*0.40 {
		leftPad = avail.Width() * 0.40
	}
	botPad := 8.0
	if catAx == nil || !catAx.hidden {
		var catTx chartTextStyle
		if catAx != nil {
			catTx = catAx.txPr
		}
		_, cSz, _, _, _, _ := chartResolveTextStyle(chartTextStyle{}, catTx, chartDefaultAxisPt, false, defCol, theme, nil)
		botPad = math.Max(24.0, cSz*1.6+8.0)
		if catAx != nil && strings.TrimSpace(catAx.title) != "" {
			_, ctSz, _, _, _, _ := chartResolveTextStyle(chartTextStyle{}, catAx.titleTxPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, nil)
			botPad += ctSz*1.4 + 6.0
		}
	}
	if botPad > avail.Height()*0.42 {
		botPad = avail.Height() * 0.42
	}
	rightPad := math.Max(10.0, rightExtra)
	if rightPad > avail.Width()*0.38 {
		rightPad = avail.Width() * 0.38
	}
	topPad := 10.0
	return gfxgo.RectXYWH(
		avail.Min.X+leftPad,
		avail.Min.Y+topPad,
		math.Max(avail.Width()-leftPad-rightPad, 20),
		math.Max(avail.Height()-topPad-botPad, 20),
	)
}

// renderCXChartSpace 渲染Office 2016+扩展图表（完整多系列、混合layoutID共享坐标系、真实坐标轴及系列/点级spPr与特效）
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 图表外框矩形
// 返回: []SceneElement 渲染后的场景元素切片
func renderCXChartSpace(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if cx == nil || len(cx.series) == 0 {
		return nil
	}
	var out []SceneElement
	defBg := gfxgo.White
	defBorder := rgb8Color(0xD9, 0xD9, 0xD9)
	chartDrawRectBox(bounds, 0, cx.hasSP, cx.spPr, &defBg, &defBorder, 0.75, theme, clrMap, &out)
	avail := gfxgo.RectXYWH(
		bounds.Min.X+chartOuterPadPt,
		bounds.Min.Y+chartOuterPadPt,
		math.Max(bounds.Width()-2*chartOuterPadPt, 1),
		math.Max(bounds.Height()-2*chartOuterPadPt, 1),
	)
	if cx.title != nil && strings.TrimSpace(cx.title.text) != "" {
		fam, sz, bold, italic, col, rot := chartResolveTextStyle(chartTextStyle{}, cx.title.txPr, chartDefaultTitlePt, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
		th := sz*1.3 + 6.0
		if cx.title.hasSP {
			tw, thBox := chartMeasureTextBox(fonts, fam, bold, italic, sz, cx.title.text)
			box := gfxgo.RectXYWH(avail.Center().X-tw*0.5-6.0, avail.Min.Y+(th-thBox)*0.5-2.0, tw+12.0, thBox+4.0)
			chartDrawRectBox(box, 2.0, true, cx.title.spPr, nil, nil, 0, theme, clrMap, &out)
		}
		chartDrawTextAligned(cx.title.text, avail.Center().X, avail.Min.Y+th*0.5, "ctr", "mid", rot, fam, sz, bold, italic, col, fonts, &out)
		if !cx.title.overlay {
			avail.Min.Y += th + 2.0
		}
	}
	if cx.legend != nil {
		var entries []chartLegendEntry
		firstLayout := strings.ToLower(cx.series[0].layoutID)
		if firstLayout == "waterfall" && len(cx.series) == 1 {
			entries = []chartLegendEntry{
				{label: "Increase", color: chartPaletteColorStyled(0, cx.colorStyle, theme, clrMap, 2)},
				{label: "Decrease", color: chartPaletteColorStyled(1, cx.colorStyle, theme, clrMap, 2)},
				{label: "Total", color: chartPaletteColorStyled(2, cx.colorStyle, theme, clrMap, 2)},
			}
		} else {
			for i, s := range cx.series {
				lbl := s.name
				if lbl == "" {
					lbl = fmt.Sprintf("Series %d", i+1)
				}
				col := chartPaletteColorStyled(i, cx.colorStyle, theme, clrMap, 2)
				if c, has := chartResolveFillColor(s.hasSP, s.spPr, col, theme, clrMap); has {
					col = c
				}
				entries = append(entries, chartLegendEntry{label: lbl, color: col, isLine: strings.EqualFold(s.layoutID, "paretoLine")})
			}
		}
		if len(entries) > 0 {
			avail = layoutAndDrawChartLegend(cx.legend, chartTextStyle{}, entries, bounds, avail, theme, clrMap, fonts, &out)
		}
	}
	if cx.plotHasSP {
		chartDrawRectBox(avail, 0, true, cx.plotSP, nil, nil, 0, theme, clrMap, &out)
	}
	hasAnyData := false
	layoutKinds := make(map[string]bool)
	allCartesian := true
	allHistPareto := true
	for i, s := range cx.series {
		if dt := cxResolveSeriesData(cx, i); dt != nil && (len(dt.vals) > 0 || len(dt.cats) > 0) {
			hasAnyData = true
		}
		lid := strings.ToLower(strings.TrimSpace(s.layoutID))
		if lid == "" {
			lid = "clusteredcolumn"
		}
		layoutKinds[lid] = true
		switch lid {
		case "clusteredcolumn", "histogram", "paretoline":
		case "waterfall", "boxwhisker":
			allHistPareto = false
		default:
			allCartesian = false
			allHistPareto = false
		}
	}
	if !hasAnyData {
		return out
	}
	if len(layoutKinds) > 1 {
		if allHistPareto {
			renderCXHistogramPareto(cx, theme, clrMap, fonts, avail, &out)
			return out
		}
		if allCartesian {
			renderCXMixedCartesian(cx, theme, clrMap, fonts, avail, &out)
			return out
		}
		nSer := len(cx.series)
		subW := avail.Width() / float64(nSer)
		for i, s := range cx.series {
			subCX := *cx
			subCX.series = []cxSeries{s}
			subAvail := gfxgo.RectXYWH(avail.Min.X+float64(i)*subW, avail.Min.Y, subW, avail.Height())
			renderCXSingleLayout(&subCX, strings.ToLower(strings.TrimSpace(s.layoutID)), theme, clrMap, fonts, subAvail, &out)
		}
		return out
	}
	renderCXSingleLayout(cx, strings.ToLower(strings.TrimSpace(cx.series[0].layoutID)), theme, clrMap, fonts, avail, &out)
	return out
}

// renderCXSingleLayout 按单一layoutID分发渲染ChartEx子图
// 入参: cx 扩展图表空间模型指针, lid 小写layoutID名称, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXSingleLayout(cx *cxChartSpace, lid string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	switch lid {
	case "waterfall":
		renderCXWaterfall(cx, theme, clrMap, fonts, avail, out)
	case "funnel":
		renderCXFunnel(cx, theme, clrMap, fonts, avail, out)
	case "boxwhisker":
		renderCXBoxWhisker(cx, theme, clrMap, fonts, avail, out)
	case "treemap":
		renderCXTreemap(cx, theme, clrMap, fonts, avail, out)
	case "sunburst":
		renderCXSunburst(cx, theme, clrMap, fonts, avail, out)
	case "paretoline", "clusteredcolumn", "histogram":
		renderCXHistogramPareto(cx, theme, clrMap, fonts, avail, out)
	case "regionmap":
		renderCXRegionMap(cx, theme, clrMap, fonts, avail, out)
	default:
		renderCXHistogramPareto(cx, theme, clrMap, fonts, avail, out)
	}
}

// renderCXMixedCartesian 在统一共享笛卡尔坐标系下混合渲染瀑布图、箱须图、柱图、直方图与帕累托折线多系列组合
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXMixedCartesian(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	type mixedSeries struct {
		serIdx     int
		ser        cxSeries
		lid        string
		slotIdx    int
		dt         *cxDataTable
		cats       []string
		vals       []float64
		wfStarts   []float64
		wfEnds     []float64
		boxGroups  map[string][]float64
		lineCatVal map[string]float64
	}
	var items []mixedSeries
	var catOrder []string
	catIndex := make(map[string]int)
	addCat := func(c string) int {
		if idx, ok := catIndex[c]; ok {
			return idx
		}
		idx := len(catOrder)
		catIndex[c] = idx
		catOrder = append(catOrder, c)
		return idx
	}
	dMin, dMax := math.Inf(1), math.Inf(-1)
	isLogVal := cx.valAxis != nil && cx.valAxis.logBase >= 2 && isFiniteFloat(cx.valAxis.logBase)
	recordPrimary := func(v float64) {
		if !isFiniteFloat(v) {
			return
		}
		if isLogVal && v <= 0 {
			return
		}
		if v < dMin {
			dMin = v
		}
		if v > dMax {
			dMax = v
		}
	}
	slotCount := 0
	hasPareto := false
	for si, ser := range cx.series {
		dt := cxResolveSeriesData(cx, si)
		if dt == nil || len(dt.vals) == 0 {
			continue
		}
		lid := strings.ToLower(strings.TrimSpace(ser.layoutID))
		if lid == "" {
			lid = "clusteredcolumn"
		}
		ms := mixedSeries{serIdx: si, ser: ser, lid: lid, slotIdx: -1, dt: dt}
		switch lid {
		case "waterfall":
			ms.slotIdx = slotCount
			slotCount++
			n := len(dt.vals)
			ms.wfStarts = make([]float64, n)
			ms.wfEnds = make([]float64, n)
			ms.cats = make([]string, n)
			ms.vals = make([]float64, n)
			running := 0.0
			for i, v := range dt.vals {
				cat := strconv.Itoa(i + 1)
				if i < len(dt.cats) && dt.cats[i] != "" {
					cat = dt.cats[i]
				}
				ms.cats[i] = cat
				addCat(cat)
				if i < len(dt.valValid) && !dt.valValid[i] {
					ms.wfStarts[i], ms.wfEnds[i] = running, running
					continue
				}
				ms.vals[i] = v
				if ser.subtotals[i] {
					ms.wfStarts[i] = 0
					ms.wfEnds[i] = v
					running = v
				} else {
					ms.wfStarts[i] = running
					running += v
					ms.wfEnds[i] = running
				}
				recordPrimary(ms.wfStarts[i])
				recordPrimary(ms.wfEnds[i])
			}
		case "boxwhisker":
			ms.slotIdx = slotCount
			slotCount++
			ms.boxGroups = make(map[string][]float64)
			for i, v := range dt.vals {
				if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) || (isLogVal && v <= 0) {
					continue
				}
				cat := "1"
				if i < len(dt.cats) && dt.cats[i] != "" {
					cat = dt.cats[i]
				}
				addCat(cat)
				ms.boxGroups[cat] = append(ms.boxGroups[cat], v)
				recordPrimary(v)
			}
		case "histogram":
			ms.slotIdx = slotCount
			slotCount++
			ms.vals, ms.cats = cxComputeHistogramBins(ser, dt, cx.limits)
			for i, v := range ms.vals {
				addCat(ms.cats[i])
				recordPrimary(v)
			}
		case "paretoline":
			hasPareto = true
			ms.lineCatVal = make(map[string]float64)
			tot := 0.0
			for i, v := range dt.vals {
				if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) {
					continue
				}
				tot += math.Abs(v)
			}
			cum := 0.0
			for i, v := range dt.vals {
				if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) {
					continue
				}
				cat := strconv.Itoa(i + 1)
				if i < len(dt.cats) && dt.cats[i] != "" {
					cat = dt.cats[i]
				}
				addCat(cat)
				cum += math.Abs(v)
				if tot > 1e-12 {
					ms.lineCatVal[cat] = cum / tot
				}
			}
		default:
			ms.slotIdx = slotCount
			slotCount++
			for i, v := range dt.vals {
				if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) {
					continue
				}
				cat := strconv.Itoa(i + 1)
				if i < len(dt.cats) && dt.cats[i] != "" {
					cat = dt.cats[i]
				}
				addCat(cat)
				ms.cats = append(ms.cats, cat)
				ms.vals = append(ms.vals, v)
				recordPrimary(v)
			}
		}
		items = append(items, ms)
	}
	if len(items) == 0 || len(catOrder) == 0 {
		return
	}
	if slotCount < 1 {
		slotCount = 1
	}
	if math.IsInf(dMin, 1) || math.IsInf(dMax, -1) {
		if isLogVal {
			dMin, dMax = 1, cx.valAxis.logBase
		} else {
			dMin, dMax = 0, 1
		}
	}
	sc := cxBuildScaleFromAxis(dMin, dMax, !isLogVal, cx.valAxis)
	secMin, secMax := 0.0, 1.0
	if hasPareto && cx.secValAxis != nil {
		if cx.secValAxis.hasMin && isFiniteFloat(cx.secValAxis.min) {
			secMin = cx.secValAxis.min
		}
		if cx.secValAxis.hasMax && isFiniteFloat(cx.secValAxis.max) {
			secMax = cx.secValAxis.max
		}
		if secMax <= secMin {
			secMax = secMin + 1.0
		}
	}
	rightPad := 12.0
	if hasPareto && (cx.secValAxis == nil || !cx.secValAxis.hidden) {
		rightPad = 42.0
	}
	plotRect := cxComputePlotRect(avail, sc, cx.valAxis, cx.catAxis, rightPad, theme, fonts)
	drawCXAxisFrame(plotRect, sc, catOrder, len(catOrder), cx.valAxis, cx.catAxis, theme, clrMap, fonts, out)
	colW := plotRect.Width() / float64(len(catOrder))
	groupW := colW * 0.78
	slotW := groupW / float64(slotCount)
	barW := math.Max(2.0, slotW*0.84)
	baseYVal := 0.0
	if sc.logBase >= 2 {
		baseYVal = sc.min
	}
	zeroY := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(baseYVal, sc)
	mapY := func(v float64) float64 {
		return plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(v, sc)
	}
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	var labelOut []SceneElement
	chartPushRectClip(out, plotRect)
	for _, ms := range items {
		ser := ms.ser
		baseCol := chartPaletteColorStyled(ms.serIdx, cx.colorStyle, theme, clrMap, 2)
		switch ms.lid {
		case "waterfall":
			incCol := chartPaletteColorStyled(ms.serIdx*3+0, cx.colorStyle, theme, clrMap, 2)
			decCol := chartPaletteColorStyled(ms.serIdx*3+1, cx.colorStyle, theme, clrMap, 2)
			totCol := chartPaletteColorStyled(ms.serIdx*3+2, cx.colorStyle, theme, clrMap, 2)
			showConn := !ser.hasConnectorLines || ser.showConnectorLines
			var connPB gfxgo.PathBuilder
			var prevEndX, prevEndY float64
			hasPrev := false
			for i, v := range ms.vals {
				if i < len(ms.dt.valValid) && !ms.dt.valValid[i] {
					continue
				}
				sVal, eVal := ms.wfStarts[i], ms.wfEnds[i]
				if sc.logBase >= 2 {
					if eVal <= 0 {
						hasPrev = false
						continue
					}
					if sVal <= 0 {
						sVal = sc.min
					}
				}
				ci := catIndex[ms.cats[i]]
				groupLeft := plotRect.Min.X + (float64(ci)+0.5)*colW - groupW*0.5
				cxPos := groupLeft + (float64(ms.slotIdx)+0.5)*slotW
				y0 := mapY(sVal)
				y1 := mapY(eVal)
				rect := gfxgo.Rect{Min: gfxgo.Pt(cxPos-barW*0.5, math.Min(y0, y1)), Max: gfxgo.Pt(cxPos+barW*0.5, math.Max(y0, y1))}
				col := incCol
				if ser.subtotals[i] {
					col = totCol
				} else if v < 0 {
					col = decCol
				}
				fillP, _, st, eff := cxResolvePointStyle(ser, i, col, rect, nil, theme, clrMap)
				var pb gfxgo.PathBuilder
				pb.AddRect(rect)
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff}})
				if showConn && hasPrev {
					connTargetY := y0
					if ser.subtotals[i] {
						connTargetY = y1
					}
					connPB.MoveTo(gfxgo.Pt(prevEndX, prevEndY))
					connPB.LineTo(gfxgo.Pt(rect.Min.X, connTargetY))
				}
				prevEndX, prevEndY, hasPrev = rect.Max.X, y1, true
				if ser.hasDataLabels && rect.Max.Y >= plotRect.Min.Y-1 && rect.Min.Y <= plotRect.Max.Y+1 {
					if lbl := cxFormatDataLabel(ser, ms.cats[i], v, 0, false, numFmt); lbl != "" {
						visTop := math.Max(rect.Min.Y, plotRect.Min.Y)
						cxDrawStyledDataLabel(ser, lbl, gfxgo.Pt(cxPos, visTop), cxPos, visTop-2.0, "ctr", "bot", rgb8Color(0x40, 0x40, 0x40), theme, clrMap, fonts, &labelOut)
					}
				}
			}
			if showConn {
				if cp := connPB.Build(); !cp.Empty() {
					connSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Dash: []float64{2.5, 2.0}, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
					*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: cp, Stroke: connSt, Matrix: gfxgo.Identity(), Opacity: 1}})
				}
			}
		case "boxwhisker":
			useExclusive := !strings.EqualFold(strings.TrimSpace(ser.quartileMethod), "inclusive")
			showMeanLine := ser.hasShowMeanLine && ser.showMeanLine
			showMeanMarker := !ser.hasShowMeanMarker || ser.showMeanMarker
			showOutliers := !ser.hasShowOutliers || ser.showOutliers
			boxW := math.Min(barW*0.82, 34.0)
			var meanPts []gfxgo.Point
			for ci, cat := range catOrder {
				raw := ms.boxGroups[cat]
				if len(raw) == 0 {
					continue
				}
				vals := append([]float64(nil), raw...)
				sort.Float64s(vals)
				q1 := chartPercentileWithMode(vals, 0.25, useExclusive)
				med := chartPercentileWithMode(vals, 0.50, useExclusive)
				q3 := chartPercentileWithMode(vals, 0.75, useExclusive)
				iqr := q3 - q1
				lowFence, highFence := q1-1.5*iqr, q3+1.5*iqr
				wMin, wMax := vals[0], vals[len(vals)-1]
				var outliers []float64
				mean := 0.0
				for _, v := range vals {
					mean += v
					if v < lowFence || v > highFence {
						outliers = append(outliers, v)
					}
				}
				mean /= float64(len(vals))
				for _, v := range vals {
					if v >= lowFence {
						wMin = v
						break
					}
				}
				for k := len(vals) - 1; k >= 0; k-- {
					if vals[k] <= highFence {
						wMax = vals[k]
						break
					}
				}
				groupLeft := plotRect.Min.X + (float64(ci)+0.5)*colW - groupW*0.5
				cxPos := groupLeft + (float64(ms.slotIdx)+0.5)*slotW
				yMin, yQ1, yMed, yQ3, yMax := mapY(wMin), mapY(q1), mapY(med), mapY(q3), mapY(wMax)
				boxRect := gfxgo.Rect{Min: gfxgo.Pt(cxPos-boxW*0.5, math.Min(yQ3, yQ1)), Max: gfxgo.Pt(cxPos+boxW*0.5, math.Max(yQ3, yQ1))}
				defStrokeCol := adjustColorForGeomFillMode(baseCol, "darkenLess")
				defStroke := &SceneStroke{Paint: SolidScenePaint(defStrokeCol), Width: 1.0, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
				fillP, fillCol, boxSt, eff := cxResolvePointStyle(ser, ci, baseCol, boxRect, defStroke, theme, clrMap)
				strokeCol := adjustColorForGeomFillMode(fillCol, "darkenLess")
				var whiskPB gfxgo.PathBuilder
				whiskPB.MoveTo(gfxgo.Pt(cxPos, yMax))
				whiskPB.LineTo(gfxgo.Pt(cxPos, yQ3))
				whiskPB.MoveTo(gfxgo.Pt(cxPos-boxW*0.3, yMax))
				whiskPB.LineTo(gfxgo.Pt(cxPos+boxW*0.3, yMax))
				whiskPB.MoveTo(gfxgo.Pt(cxPos, yQ1))
				whiskPB.LineTo(gfxgo.Pt(cxPos, yMin))
				whiskPB.MoveTo(gfxgo.Pt(cxPos-boxW*0.3, yMin))
				whiskPB.LineTo(gfxgo.Pt(cxPos+boxW*0.3, yMin))
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: whiskPB.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(strokeCol), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}})
				var boxPB gfxgo.PathBuilder
				boxPB.AddRect(boxRect)
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: boxPB.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: boxSt, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff}})
				var medPB gfxgo.PathBuilder
				medPB.MoveTo(gfxgo.Pt(boxRect.Min.X, yMed))
				medPB.LineTo(gfxgo.Pt(boxRect.Max.X, yMed))
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: medPB.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.25, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}})
				meanPt := gfxgo.Pt(cxPos, mapY(mean))
				meanPts = append(meanPts, meanPt)
				if showMeanMarker {
					drawChartMarker("x", meanPt, 4.0, strokeCol, gfxgo.White, 0, out)
				}
				if showOutliers {
					for _, ov := range outliers {
						drawChartMarker("circle", gfxgo.Pt(cxPos, mapY(ov)), 3.5, fillCol, strokeCol, 0.6, out)
					}
				}
				if ser.hasDataLabels {
					cxEmitBoxWhiskerDataLabels(ser, cat, boxRect.Max.X+3.0, []float64{wMax, q3, med, q1, wMin}, showMeanMarker, mean, showOutliers, outliers, mapY, plotRect, numFmt, theme, clrMap, fonts, &labelOut)
				}
			}
			if showMeanLine && len(meanPts) >= 2 {
				var mlPB gfxgo.PathBuilder
				mlPB.MoveTo(meanPts[0])
				for k := 1; k < len(meanPts); k++ {
					mlPB.LineTo(meanPts[k])
				}
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: mlPB.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(adjustColorForGeomFillMode(baseCol, "darkenLess")), Width: 1.2, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}})
			}
		case "paretoline":
			var pts []gfxgo.Point
			var pcts []float64
			var pCats []string
			for ci, cat := range catOrder {
				frac, ok := ms.lineCatVal[cat]
				if !ok {
					continue
				}
				cxPos := plotRect.Min.X + (float64(ci)+0.5)*colW
				normP := (frac - secMin) / math.Max(secMax-secMin, 1e-9)
				py := plotRect.Max.Y - plotRect.Height()*normP
				pts = append(pts, gfxgo.Pt(cxPos, py))
				pcts = append(pcts, frac)
				pCats = append(pCats, cat)
			}
			lineCol := baseCol
			lineStroke := &SceneStroke{Paint: SolidScenePaint(lineCol), Width: 1.8, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
			if st := chartResolveStroke(ser.hasSP, ser.spPr, lineCol, 1.8, theme, clrMap); st != nil {
				lineStroke = st
				if st.Paint.Kind == ScenePaintSolid {
					lineCol = st.Paint.Color
				}
			}
			if len(pts) >= 2 {
				var lpb gfxgo.PathBuilder
				lpb.MoveTo(pts[0])
				for k := 1; k < len(pts); k++ {
					lpb.LineTo(pts[k])
				}
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: lpb.Build(), Stroke: lineStroke, Matrix: gfxgo.Identity(), Opacity: 1}})
			}
			secFmt := "0%"
			if cx.secValAxis != nil && cx.secValAxis.numFmt != "" {
				secFmt = cx.secValAxis.numFmt
			}
			for k, pt := range pts {
				drawChartMarker("circle", pt, 4.0, lineCol, gfxgo.White, 0.5, out)
				if ser.hasDataLabels && chartPointInPlotRect(pt, plotRect, 2.0) {
					lbl := cxFormatDataLabel(ser, pCats[k], pcts[k], pcts[k], true, secFmt)
					cxDrawStyledDataLabel(ser, lbl, pt, pt.X, pt.Y-6.0, "ctr", "bot", lineCol, theme, clrMap, fonts, &labelOut)
				}
			}
		default:
			defSt := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.6, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
			for i, v := range ms.vals {
				if sc.logBase >= 2 && v <= 0 {
					continue
				}
				ci := catIndex[ms.cats[i]]
				groupLeft := plotRect.Min.X + (float64(ci)+0.5)*colW - groupW*0.5
				cxPos := groupLeft + (float64(ms.slotIdx)+0.5)*slotW
				y1 := mapY(v)
				r := gfxgo.Rect{Min: gfxgo.Pt(cxPos-barW*0.5, math.Min(zeroY, y1)), Max: gfxgo.Pt(cxPos+barW*0.5, math.Max(zeroY, y1))}
				fillP, _, st, eff := cxResolvePointStyle(ser, i, baseCol, r, defSt, theme, clrMap)
				var pb gfxgo.PathBuilder
				pb.AddRect(r)
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff}})
				if ser.hasDataLabels && r.Max.Y >= plotRect.Min.Y-1 && r.Min.Y <= plotRect.Max.Y+1 {
					if lbl := cxFormatDataLabel(ser, ms.cats[i], v, 0, false, numFmt); lbl != "" {
						visTop := math.Max(r.Min.Y, plotRect.Min.Y)
						cxDrawStyledDataLabel(ser, lbl, gfxgo.Pt(cxPos, visTop), cxPos, visTop-2.0, "ctr", "bot", rgb8Color(0x40, 0x40, 0x40), theme, clrMap, fonts, &labelOut)
					}
				}
			}
		}
	}
	chartPopClip(out)
	if hasPareto && (cx.secValAxis == nil || !cx.secValAxis.hidden) {
		secFmt := "0%"
		var secTx chartTextStyle
		if cx.secValAxis != nil {
			if cx.secValAxis.numFmt != "" {
				secFmt = cx.secValAxis.numFmt
			}
			secTx = cx.secValAxis.txPr
		}
		var rAxPB gfxgo.PathBuilder
		rAxPB.MoveTo(gfxgo.Pt(plotRect.Max.X, plotRect.Min.Y))
		rAxPB.LineTo(gfxgo.Pt(plotRect.Max.X, plotRect.Max.Y))
		*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: rAxPB.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1}})
		sFam, sSz, sBold, sItalic, sCol, _ := chartResolveTextStyle(chartTextStyle{}, secTx, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
		for i := 0; i <= 4; i++ {
			t := float64(i) * 0.25
			pv := secMin + (secMax-secMin)*t
			y := plotRect.Max.Y - plotRect.Height()*t
			chartDrawTextAligned(formatChartNumber(pv, secFmt), plotRect.Max.X+5.0, y, "l", "mid", 0, sFam, sSz, sBold, sItalic, sCol, fonts, out)
		}
	}
	if len(labelOut) > 0 {
		*out = append(*out, labelOut...)
	}
}

// renderCXWaterfall 渲染支持多系列、真实坐标轴、汇总柱、可配置连接线与spPr特效的瀑布图
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXWaterfall(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	type wfSeriesData struct {
		ser    cxSeries
		dt     *cxDataTable
		starts []float64
		ends   []float64
	}
	var list []wfSeriesData
	maxN := 0
	var cats []string
	isLogVal := cx.valAxis != nil && cx.valAxis.logBase >= 2 && isFiniteFloat(cx.valAxis.logBase)
	dMin, dMax := math.Inf(1), math.Inf(-1)
	if !isLogVal {
		dMin, dMax = 0.0, 0.0
	}
	for si := range cx.series {
		dt := cxResolveSeriesData(cx, si)
		if dt == nil || len(dt.vals) == 0 {
			continue
		}
		ser := cx.series[si]
		n := len(dt.vals)
		if n > maxN {
			maxN = n
		}
		if len(dt.cats) > len(cats) {
			cats = dt.cats
		}
		starts := make([]float64, n)
		ends := make([]float64, n)
		running := 0.0
		for i, v := range dt.vals {
			if i < len(dt.valValid) && !dt.valValid[i] {
				starts[i], ends[i] = running, running
				continue
			}
			if ser.subtotals[i] {
				starts[i] = 0
				ends[i] = v
				running = v
			} else {
				starts[i] = running
				running += v
				ends[i] = running
			}
			for _, ev := range [2]float64{starts[i], ends[i]} {
				if !isFiniteFloat(ev) || (isLogVal && ev <= 0) {
					continue
				}
				if ev < dMin {
					dMin = ev
				}
				if ev > dMax {
					dMax = ev
				}
			}
		}
		list = append(list, wfSeriesData{ser: ser, dt: dt, starts: starts, ends: ends})
	}
	if len(list) == 0 || maxN == 0 {
		return
	}
	if math.IsInf(dMin, 1) || math.IsInf(dMax, -1) {
		if isLogVal {
			dMin, dMax = 1, cx.valAxis.logBase
		} else {
			dMin, dMax = 0, 1
		}
	}
	sc := cxBuildScaleFromAxis(dMin, dMax, !isLogVal, cx.valAxis)
	plotRect := cxComputePlotRect(avail, sc, cx.valAxis, cx.catAxis, 10.0, theme, fonts)
	drawCXAxisFrame(plotRect, sc, cats, maxN, cx.valAxis, cx.catAxis, theme, clrMap, fonts, out)
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	colW := plotRect.Width() / float64(maxN)
	nSer := len(list)
	slotW := (colW * 0.72) / float64(nSer)
	barW := slotW * 0.86
	var labelOut []SceneElement
	chartPushRectClip(out, plotRect)
	for si, item := range list {
		ser := item.ser
		dt := item.dt
		incCol := chartPaletteColorStyled(si*3+0, cx.colorStyle, theme, clrMap, 2)
		decCol := chartPaletteColorStyled(si*3+1, cx.colorStyle, theme, clrMap, 2)
		totCol := chartPaletteColorStyled(si*3+2, cx.colorStyle, theme, clrMap, 2)
		showConn := !ser.hasConnectorLines || ser.showConnectorLines
		var connPB gfxgo.PathBuilder
		var prevEndX, prevEndY float64
		hasPrev := false
		for i, v := range dt.vals {
			if i < len(dt.valValid) && !dt.valValid[i] {
				continue
			}
			sVal, eVal := item.starts[i], item.ends[i]
			if sc.logBase >= 2 {
				if eVal <= 0 {
					hasPrev = false
					continue
				}
				if sVal <= 0 {
					sVal = sc.min
				}
			}
			groupLeft := plotRect.Min.X + float64(i)*colW + colW*0.14
			cxPos := groupLeft + (float64(si)+0.5)*slotW
			y0 := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(sVal, sc)
			y1 := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(eVal, sc)
			rect := gfxgo.Rect{Min: gfxgo.Pt(cxPos-barW*0.5, math.Min(y0, y1)), Max: gfxgo.Pt(cxPos+barW*0.5, math.Max(y0, y1))}
			col := incCol
			if ser.subtotals[i] {
				col = totCol
			} else if v < 0 {
				col = decCol
			}
			fillP, _, st, eff := cxResolvePointStyle(ser, i, col, rect, nil, theme, clrMap)
			var pb gfxgo.PathBuilder
			pb.AddRect(rect)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
			if showConn && hasPrev {
				connTargetY := y0
				if ser.subtotals[i] {
					connTargetY = y1
				}
				connPB.MoveTo(gfxgo.Pt(prevEndX, prevEndY))
				connPB.LineTo(gfxgo.Pt(rect.Min.X, connTargetY))
			}
			prevEndX = rect.Max.X
			prevEndY = y1
			hasPrev = true
			catName := ""
			if i < len(dt.cats) {
				catName = dt.cats[i]
			}
			wfTot := 0.0
			for _, wv := range dt.vals {
				wfTot += math.Abs(wv)
			}
			pct := 0.0
			if wfTot > 1e-12 {
				pct = math.Abs(v) / wfTot
			}
			if ser.hasDataLabels && rect.Max.Y >= plotRect.Min.Y-1 && rect.Min.Y <= plotRect.Max.Y+1 {
				if lbl := cxFormatDataLabel(ser, catName, v, pct, wfTot > 1e-12, numFmt); lbl != "" {
					visTop := math.Max(rect.Min.Y, plotRect.Min.Y)
					ly := visTop - 2.0
					if ser.showLeaderLines {
						ly = visTop - 10.0
					}
					cxDrawStyledDataLabel(ser, lbl, gfxgo.Pt(cxPos, visTop), cxPos, ly, "ctr", "bot", rgb8Color(0x40, 0x40, 0x40), theme, clrMap, fonts, &labelOut)
				}
			}
		}
		if showConn {
			if cp := connPB.Build(); !cp.Empty() {
				connSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Dash: []float64{2.5, 2.0}, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
				if ser.hasConnectorSP && ser.connectorSP.Stroke.HasLine {
					if cst := dmlStrokeToSceneStroke(ser.connectorSP.Stroke, plotRect, theme, clrMap, nil); cst != nil {
						connSt = cst
					}
				}
				*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: cp, Stroke: connSt, Matrix: gfxgo.Identity(), Opacity: 1}})
			}
		}
	}
	chartPopClip(out)
	if len(labelOut) > 0 {
		*out = append(*out, labelOut...)
	}
}

// renderCXFunnel 渲染支持多系列、系列/点级spPr特效与坐标轴显隐的漏斗图
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXFunnel(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	nSer := len(cx.series)
	if nSer == 0 {
		return
	}
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	fam := chartResolveDefaultFonts(theme)
	showCatAxis := cx.catAxis == nil || !cx.catAxis.hidden
	subW := avail.Width() / float64(nSer)
	for si, ser := range cx.series {
		dt := cxResolveSeriesData(cx, si)
		if dt == nil || len(dt.vals) == 0 {
			continue
		}
		type funnelItem struct {
			origIdx int
			val     float64
			cat     string
		}
		items := make([]funnelItem, 0, len(dt.vals))
		maxVal := 0.0
		funnelTot := 0.0
		for i, v := range dt.vals {
			if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) {
				continue
			}
			catName := ""
			if i < len(dt.cats) {
				catName = dt.cats[i]
			}
			items = append(items, funnelItem{origIdx: i, val: v, cat: catName})
			if v > 0 {
				if v > maxVal {
					maxVal = v
				}
				funnelTot += v
			}
		}
		n := len(items)
		if n == 0 || !isFiniteFloat(maxVal) {
			continue
		}
		segAvail := gfxgo.RectXYWH(avail.Min.X+float64(si)*subW, avail.Min.Y, subW, avail.Height())
		labelAreaW := 0.0
		if showCatAxis {
			labelAreaW = math.Min(80.0, segAvail.Width()*0.28)
		}
		barArea := gfxgo.RectXYWH(segAvail.Min.X+labelAreaW, segAvail.Min.Y+6, math.Max(segAvail.Width()-labelAreaW-8, 24), math.Max(segAvail.Height()-12, 20))
		gap := 3.0
		if n > 1 {
			maxGap := barArea.Height() * 0.25 / float64(n-1)
			if gap > maxGap {
				gap = maxGap
			}
		}
		rowH := (barArea.Height() - gap*float64(n-1)) / float64(n)
		if rowH < 0 {
			rowH = 0
		}
		cxPos := barArea.Center().X
		for i, item := range items {
			v := item.val
			barW := 0.0
			if v > 0 && maxVal > 1e-12 {
				barW = barArea.Width() * (v / maxVal)
			}
			y0 := barArea.Min.Y + float64(i)*(rowH+gap)
			y1 := y0 + rowH
			fillCol := gfxgo.White
			hasBar := barW > 0.25 && rowH > 0.25
			if hasBar {
				barRect := gfxgo.RectXYWH(cxPos-barW*0.5, y0, barW, rowH)
				var pb gfxgo.PathBuilder
				pb.AddRect(barRect)
				col := chartPaletteColorStyled(si*n+item.origIdx, cx.colorStyle, theme, clrMap, 2)
				fillP, resolvedCol, st, eff := cxResolvePointStyle(ser, item.origIdx, col, barRect, nil, theme, clrMap)
				fillCol = resolvedCol
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
				})
			}
			catName := item.cat
			if showCatAxis && catName != "" {
				chartDrawTextAligned(catName, barArea.Min.X-6.0, (y0+y1)*0.5, "r", "mid", 0, fam, chartDefaultAxisPt, false, false, rgb8Color(0x40, 0x40, 0x40), fonts, out)
			}
			pct := 0.0
			if v > 0 && isFiniteFloat(funnelTot) && funnelTot > 1e-12 {
				pct = v / funnelTot
			}
			if ser.hasDataLabels {
				if lbl := cxFormatDataLabel(ser, catName, v, pct, isFiniteFloat(funnelTot) && funnelTot > 1e-12, numFmt); lbl != "" {
					tc := rgb8Color(0x1F, 0x1F, 0x1F)
					if hasBar && colorLuminance(fillCol) < 0.62 {
						tc = gfxgo.White
					}
					midPt := gfxgo.Pt(cxPos, (y0+y1)*0.5)
					cxDrawStyledDataLabel(ser, lbl, midPt, midPt.X, midPt.Y, "ctr", "mid", tc, theme, clrMap, fonts, out)
				}
			}
		}
	}
}

// renderCXBoxWhisker 渲染多系列箱须图（完整支持均值连线、均值标记、内部散点、离群点开关、四分位模式、真实坐标轴与spPr特效）
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXBoxWhisker(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	var catOrder []string
	catSeen := make(map[string]bool)
	serGroups := make([]map[string][]float64, len(cx.series))
	isLogVal := cx.valAxis != nil && cx.valAxis.logBase >= 2 && isFiniteFloat(cx.valAxis.logBase)
	dMin, dMax := math.Inf(1), math.Inf(-1)
	for si := range cx.series {
		dt := cxResolveSeriesData(cx, si)
		serGroups[si] = make(map[string][]float64)
		if dt == nil || len(dt.vals) == 0 {
			continue
		}
		for i, v := range dt.vals {
			if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) || (isLogVal && v <= 0) {
				continue
			}
			cat := "1"
			if i < len(dt.cats) && dt.cats[i] != "" {
				cat = dt.cats[i]
			}
			if !catSeen[cat] {
				catSeen[cat] = true
				catOrder = append(catOrder, cat)
			}
			serGroups[si][cat] = append(serGroups[si][cat], v)
			if v < dMin {
				dMin = v
			}
			if v > dMax {
				dMax = v
			}
		}
	}
	if len(catOrder) == 0 || math.IsInf(dMin, 1) {
		return
	}
	sc := cxBuildScaleFromAxis(dMin, dMax, false, cx.valAxis)
	plotRect := cxComputePlotRect(avail, sc, cx.valAxis, cx.catAxis, 10.0, theme, fonts)
	drawCXAxisFrame(plotRect, sc, catOrder, len(catOrder), cx.valAxis, cx.catAxis, theme, clrMap, fonts, out)
	nSer := len(cx.series)
	colW := plotRect.Width() / float64(len(catOrder))
	slotW := (colW * 0.78) / float64(nSer)
	boxW := math.Min(slotW*0.66, 38.0)
	mapY := func(v float64) float64 {
		return plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(v, sc)
	}
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	var labelOut []SceneElement
	chartPushRectClip(out, plotRect)
	for si, ser := range cx.series {
		useExclusive := !strings.EqualFold(strings.TrimSpace(ser.quartileMethod), "inclusive")
		showMeanLine := ser.hasShowMeanLine && ser.showMeanLine
		showMeanMarker := !ser.hasShowMeanMarker || ser.showMeanMarker
		showInner := ser.hasShowInnerPoints && ser.showInnerPoints
		showOutliers := !ser.hasShowOutliers || ser.showOutliers
		var meanPts []gfxgo.Point
		serBaseCol := chartPaletteColorStyled(si, cx.colorStyle, theme, clrMap, 2)
		for ci, cat := range catOrder {
			raw := serGroups[si][cat]
			if len(raw) == 0 {
				continue
			}
			vals := append([]float64(nil), raw...)
			sort.Float64s(vals)
			q1 := chartPercentileWithMode(vals, 0.25, useExclusive)
			med := chartPercentileWithMode(vals, 0.50, useExclusive)
			q3 := chartPercentileWithMode(vals, 0.75, useExclusive)
			iqr := q3 - q1
			lowFence := q1 - 1.5*iqr
			highFence := q3 + 1.5*iqr
			wMin, wMax := vals[0], vals[len(vals)-1]
			var outliers []float64
			var inners []float64
			mean := 0.0
			for _, v := range vals {
				mean += v
				if v < lowFence || v > highFence {
					outliers = append(outliers, v)
				} else {
					inners = append(inners, v)
				}
			}
			mean /= float64(len(vals))
			for _, v := range vals {
				if v >= lowFence {
					wMin = v
					break
				}
			}
			for k := len(vals) - 1; k >= 0; k-- {
				if vals[k] <= highFence {
					wMax = vals[k]
					break
				}
			}
			defCol := serBaseCol
			if nSer == 1 {
				defCol = chartPaletteColorStyled(ci, cx.colorStyle, theme, clrMap, 2)
			}
			groupLeft := plotRect.Min.X + float64(ci)*colW + colW*0.11
			cxPos := groupLeft + (float64(si)+0.5)*slotW
			yMin, yQ1, yMed, yQ3, yMax := mapY(wMin), mapY(q1), mapY(med), mapY(q3), mapY(wMax)
			boxRect := gfxgo.Rect{Min: gfxgo.Pt(cxPos-boxW*0.5, math.Min(yQ3, yQ1)), Max: gfxgo.Pt(cxPos+boxW*0.5, math.Max(yQ3, yQ1))}
			defStrokeCol := adjustColorForGeomFillMode(defCol, "darkenLess")
			defStroke := &SceneStroke{Paint: SolidScenePaint(defStrokeCol), Width: 1.0, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
			fillP, fillCol, boxSt, eff := cxResolvePointStyle(ser, ci, defCol, boxRect, defStroke, theme, clrMap)
			strokeCol := adjustColorForGeomFillMode(fillCol, "darkenLess")
			if boxSt != nil && boxSt.Paint.Kind == ScenePaintSolid {
				strokeCol = boxSt.Paint.Color
			}
			var whiskPB gfxgo.PathBuilder
			whiskPB.MoveTo(gfxgo.Pt(cxPos, yMax))
			whiskPB.LineTo(gfxgo.Pt(cxPos, yQ3))
			whiskPB.MoveTo(gfxgo.Pt(cxPos-boxW*0.3, yMax))
			whiskPB.LineTo(gfxgo.Pt(cxPos+boxW*0.3, yMax))
			whiskPB.MoveTo(gfxgo.Pt(cxPos, yQ1))
			whiskPB.LineTo(gfxgo.Pt(cxPos, yMin))
			whiskPB.MoveTo(gfxgo.Pt(cxPos-boxW*0.3, yMin))
			whiskPB.LineTo(gfxgo.Pt(cxPos+boxW*0.3, yMin))
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    whiskPB.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(strokeCol), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
			var boxPB gfxgo.PathBuilder
			boxPB.AddRect(boxRect)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: boxPB.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: boxSt, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
			var medPB gfxgo.PathBuilder
			medPB.MoveTo(gfxgo.Pt(boxRect.Min.X, yMed))
			medPB.LineTo(gfxgo.Pt(boxRect.Max.X, yMed))
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    medPB.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.25, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
			meanPt := gfxgo.Pt(cxPos, mapY(mean))
			meanPts = append(meanPts, meanPt)
			if showInner {
				for _, iv := range inners {
					drawChartMarker("circle", gfxgo.Pt(cxPos, mapY(iv)), 2.8, fillCol, strokeCol, 0.5, out)
				}
			}
			if showMeanMarker {
				drawChartMarker("x", meanPt, 4.0, strokeCol, gfxgo.White, 0, out)
			}
			if showOutliers {
				for _, ov := range outliers {
					drawChartMarker("circle", gfxgo.Pt(cxPos, mapY(ov)), 3.5, fillCol, strokeCol, 0.6, out)
				}
			}
			if ser.hasDataLabels {
				cxEmitBoxWhiskerDataLabels(ser, cat, boxRect.Max.X+3.0, []float64{wMax, q3, med, q1, wMin}, showMeanMarker, mean, showOutliers, outliers, mapY, plotRect, numFmt, theme, clrMap, fonts, &labelOut)
			}
		}
		if showMeanLine && len(meanPts) >= 2 {
			var mlPB gfxgo.PathBuilder
			mlPB.MoveTo(meanPts[0])
			for k := 1; k < len(meanPts); k++ {
				mlPB.LineTo(meanPts[k])
			}
			lineCol := adjustColorForGeomFillMode(serBaseCol, "darkenLess")
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    mlPB.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(lineCol), Width: 1.2, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
		}
	}
	chartPopClip(out)
	if len(labelOut) > 0 {
		*out = append(*out, labelOut...)
	}
}

// cxEmitBoxWhiskerDataLabels 为单个箱须图箱体的统计特征点与离群点绘制带纵向避让的数据标签
// 入参: ser 扩展系列配置, cat 分类标签名, lx 标签左边界X坐标, stats 须顶/上四分位/中位/下四分位/须底统计值切片, showMean 是否包含均值, mean 均值数值, showOutliers 是否包含离群点, outliers 离群点切片, mapY 数值到Y坐标映射函数, plotRect 绘图区矩形, numFmt 默认数字格式, theme 主题数据, clrMap 颜色映射表, fonts 字体目录, labelOut 标签场景元素输出切片指针
func cxEmitBoxWhiskerDataLabels(ser cxSeries, cat string, lx float64, stats []float64, showMean bool, mean float64, showOutliers bool, outliers []float64, mapY func(float64) float64, plotRect gfxgo.Rect, numFmt string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, labelOut *[]SceneElement) {
	cands := make([]float64, 0, len(stats)+1+len(outliers))
	cands = append(cands, stats...)
	if showMean {
		cands = append(cands, mean)
	}
	if showOutliers {
		cands = append(cands, outliers...)
	}
	var drawnY []float64
	const minGapY = 8.0
	for _, v := range cands {
		if !isFiniteFloat(v) {
			continue
		}
		py := mapY(v)
		if py < plotRect.Min.Y-2 || py > plotRect.Max.Y+2 {
			continue
		}
		overlap := false
		for _, prevY := range drawnY {
			if math.Abs(py-prevY) < minGapY {
				overlap = true
				break
			}
		}
		if overlap {
			continue
		}
		lbl := cxFormatDataLabel(ser, cat, v, 0, false, numFmt)
		if lbl == "" {
			continue
		}
		drawnY = append(drawnY, py)
		cxDrawStyledDataLabel(ser, lbl, gfxgo.Pt(lx-3.0, py), lx, py, "l", "mid", rgb8Color(0x40, 0x40, 0x40), theme, clrMap, fonts, labelOut)
	}
}

// chartPercentileWithMode 按包含式(inclusive)或排除式(exclusive)计算已排序样本的百分位数值
// 入参: sorted 升序排列的样本切片, p 目标分位比例(0至1), exclusive 是否采用排除式四分位算法
// 返回: float64 对应的百分位数值
func chartPercentileWithMode(sorted []float64, p float64, exclusive bool) float64 {
	n := len(sorted)
	if n == 0 {
		return 0
	}
	if n == 1 {
		return sorted[0]
	}
	idx := p * float64(n-1)
	if exclusive && n >= 3 {
		idx = p*float64(n+1) - 1
		if idx < 0 {
			idx = 0
		}
		if idx > float64(n-1) {
			idx = float64(n - 1)
		}
	}
	lo := int(math.Floor(idx))
	hi := int(math.Ceil(idx))
	if lo == hi {
		return sorted[lo]
	}
	return sorted[lo] + (sorted[hi]-sorted[lo])*(idx-float64(lo))
}

// cxSquarifyLayout 对按值降序的同级节点集合执行标准Squarified矩形划分并返回对应矩形切片
// 入参: vals 同级节点权重切片(需非负), rect 可用目标矩形
// 返回: []gfxgo.Rect 与输入切片一一对应的子矩形切片
func cxSquarifyLayout(vals []float64, rect gfxgo.Rect) []gfxgo.Rect {
	n := len(vals)
	out := make([]gfxgo.Rect, n)
	if n == 0 || rect.Width() <= 0.5 || rect.Height() <= 0.5 {
		return out
	}
	total := 0.0
	for _, v := range vals {
		if v > 0 {
			total += v
		}
	}
	if total <= 1e-12 {
		return out
	}
	areaTotal := rect.Width() * rect.Height()
	areas := make([]float64, n)
	for i, v := range vals {
		if v > 0 {
			areas[i] = areaTotal * (v / total)
		}
	}
	worst := func(row []float64, side float64) float64 {
		if len(row) == 0 || side <= 1e-9 {
			return math.Inf(1)
		}
		sum := 0.0
		minA, maxA := math.Inf(1), 0.0
		for _, a := range row {
			sum += a
			if a < minA {
				minA = a
			}
			if a > maxA {
				maxA = a
			}
		}
		if minA <= 1e-12 || sum <= 1e-12 {
			return math.Inf(1)
		}
		s2 := side * side
		sum2 := sum * sum
		r1 := (s2 * maxA) / sum2
		r2 := sum2 / (s2 * minA)
		if r1 > r2 {
			return r1
		}
		return r2
	}
	curRect := rect
	i := 0
	for i < n {
		if curRect.Width() <= 0.5 || curRect.Height() <= 0.5 {
			break
		}
		shortSide := math.Min(curRect.Width(), curRect.Height())
		rowIdxs := []int{i}
		rowAreas := []float64{areas[i]}
		i++
		for i < n {
			nextAreas := append(append([]float64(nil), rowAreas...), areas[i])
			if worst(nextAreas, shortSide) <= worst(rowAreas, shortSide) {
				rowIdxs = append(rowIdxs, i)
				rowAreas = nextAreas
				i++
			} else {
				break
			}
		}
		rowSum := 0.0
		for _, a := range rowAreas {
			rowSum += a
		}
		if curRect.Width() >= curRect.Height() {
			stripW := rowSum / math.Max(curRect.Height(), 1e-6)
			if stripW > curRect.Width() {
				stripW = curRect.Width()
			}
			y := curRect.Min.Y
			for k, idx := range rowIdxs {
				h := curRect.Height() * (rowAreas[k] / math.Max(rowSum, 1e-12))
				out[idx] = gfxgo.RectXYWH(curRect.Min.X, y, stripW, h)
				y += h
			}
			curRect.Min.X += stripW
		} else {
			stripH := rowSum / math.Max(curRect.Width(), 1e-6)
			if stripH > curRect.Height() {
				stripH = curRect.Height()
			}
			x := curRect.Min.X
			for k, idx := range rowIdxs {
				w := curRect.Width() * (rowAreas[k] / math.Max(rowSum, 1e-12))
				out[idx] = gfxgo.RectXYWH(x, curRect.Min.Y, w, stripH)
				x += w
			}
			curRect.Min.Y += stripH
		}
	}
	return out
}

// cxNormalizeCategoryLevels 对ChartEx多级分类的上层稀疏<cx:lvl>执行防OOM预算约束与O(numLv*n)线性同父分组向前继承补齐
// 入参: rawLevels 原始多级分类切片(0为最底层,末层为最顶层), n 数据点总数
// 返回: [][]string 补齐后的多级分类切片副本
func cxNormalizeCategoryLevels(rawLevels [][]string, n int) [][]string {
	return cxNormalizeCategoryLevelsWithLimits(rawLevels, n, nil)
}

// cxNormalizeCategoryLevelsWithLimits 结合图表限额对ChartEx多级分类执行防OOM预算约束与同父分组向前继承补齐
// 入参: rawLevels 原始多级分类切片(0为最底层,末层为最顶层), n 数据点总数, lim 图表限额控制对象
// 返回: [][]string 补齐后的多级分类切片副本
func cxNormalizeCategoryLevelsWithLimits(rawLevels [][]string, n int, lim *chartLimits) [][]string {
	numLv := len(rawLevels)
	if numLv == 0 || n <= 0 {
		return nil
	}
	maxCatLv := chartLimitsMaxCatLevels(lim)
	maxMatCells := chartLimitsMaxCatMatCells(lim)
	if numLv > maxCatLv {
		chartLimitsWarnCatLevels(lim, fmt.Sprintf("chart category levels %d clamped to %d", numLv, maxCatLv))
		numLv = maxCatLv
	}
	if uint64(n) > maxMatCells {
		chartLimitsWarnCatLevels(lim, fmt.Sprintf("chart category matrix width %d exceeds cell limit %d", n, maxMatCells))
		return nil
	}
	if maxLv := int(maxMatCells / uint64(n)); numLv > maxLv {
		chartLimitsWarnCatLevels(lim, fmt.Sprintf("chart category matrix %dx%d clamped to %d levels", numLv, n, maxLv))
		numLv = maxLv
	}
	if numLv <= 0 {
		return nil
	}
	norm := make([][]string, numLv)
	for lv := 0; lv < numLv; lv++ {
		row := make([]string, n)
		for i := 0; i < n && i < len(rawLevels[lv]); i++ {
			row[i] = strings.TrimSpace(rawLevels[lv][i])
		}
		norm[lv] = row
	}
	if numLv <= 1 || n <= 1 {
		return norm
	}
	sameParent := make([]bool, n)
	for i := 1; i < n; i++ {
		sameParent[i] = true
	}
	for lv := numLv - 1; lv >= 1; lv-- {
		row := norm[lv]
		for i := 1; i < n; i++ {
			if row[i] == "" && row[i-1] != "" && sameParent[i] {
				row[i] = row[i-1]
			}
			if sameParent[i] && row[i] != row[i-1] {
				sameParent[i] = false
			}
		}
	}
	return norm
}

// renderCXTreemap 使用标准Squarified矩形划分算法渲染支持多级分组标题栏(banner/overlapping)与spPr特效的树状图
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXTreemap(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	ser := cx.series[0]
	dt := cxResolveSeriesData(cx, 0)
	if dt == nil || len(dt.vals) == 0 {
		return
	}
	levels := dt.catLevels
	if len(levels) == 0 {
		levels = [][]string{dt.cats}
	}
	levels = cxNormalizeCategoryLevelsWithLimits(levels, len(dt.vals), cx.limits)
	numLv := len(levels)
	root := &cxTreemapNode{ptIdx: -1}
	topBranchMap := make(map[string]int)
	nextBranch := 0
	for i, v := range dt.vals {
		if v <= 0 || (i < len(dt.valValid) && !dt.valValid[i]) {
			continue
		}
		pathLabels := make([]string, 0, numLv)
		for lv := numLv - 1; lv >= 0; lv-- {
			lbl := ""
			if i < len(levels[lv]) {
				lbl = strings.TrimSpace(levels[lv][i])
			}
			if lbl == "" && lv == 0 {
				lbl = strconv.Itoa(i + 1)
			}
			if lbl != "" {
				pathLabels = append(pathLabels, lbl)
			}
		}
		if len(pathLabels) == 0 {
			pathLabels = []string{strconv.Itoa(i + 1)}
		}
		topKey := pathLabels[0]
		bIdx, exists := topBranchMap[topKey]
		if !exists {
			bIdx = nextBranch
			topBranchMap[topKey] = bIdx
			nextBranch++
		}
		cur := root
		for li, seg := range pathLabels {
			isLeaf := li == len(pathLabels)-1
			if isLeaf {
				cur.children = append(cur.children, &cxTreemapNode{label: seg, val: v, ptIdx: i, branchIdx: bIdx})
				continue
			}
			var found *cxTreemapNode
			for _, ch := range cur.children {
				if ch.ptIdx < 0 && ch.label == seg {
					found = ch
					break
				}
			}
			if found == nil {
				found = &cxTreemapNode{label: seg, ptIdx: -1, branchIdx: bIdx}
				cur.children = append(cur.children, found)
			}
			cur = found
		}
	}
	var sumTree func(nd *cxTreemapNode) float64
	sumTree = func(nd *cxTreemapNode) float64 {
		if len(nd.children) == 0 {
			return nd.val
		}
		s := 0.0
		for _, ch := range nd.children {
			s += sumTree(ch)
		}
		nd.val = s
		sort.SliceStable(nd.children, func(i, j int) bool { return nd.children[i].val > nd.children[j].val })
		return s
	}
	if sumTree(root) <= 1e-12 {
		return
	}
	layoutMode := strings.ToLower(strings.TrimSpace(ser.parentLabelLayout))
	if layoutMode == "" {
		layoutMode = "banner"
	}
	fam := chartResolveDefaultFonts(theme)
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	var drawChildren func(nodes []*cxTreemapNode, r gfxgo.Rect, depth int)
	drawChildren = func(nodes []*cxTreemapNode, r gfxgo.Rect, depth int) {
		if len(nodes) == 0 || r.Width() <= 1 || r.Height() <= 1 {
			return
		}
		vals := make([]float64, len(nodes))
		for i, nd := range nodes {
			vals[i] = nd.val
		}
		rects := cxSquarifyLayout(vals, r)
		for i, nd := range nodes {
			nr := rects[i]
			if nr.Width() <= 0.8 || nr.Height() <= 0.8 {
				continue
			}
			baseCol := chartPaletteColorStyled(nd.branchIdx, cx.colorStyle, theme, clrMap, 2)
			if len(nd.children) > 0 {
				pad := 1.5
				inner := gfxgo.RectXYWH(nr.Min.X+pad, nr.Min.Y+pad, math.Max(nr.Width()-2*pad, 1), math.Max(nr.Height()-2*pad, 1))
				headerCol := adjustColorForGeomFillMode(baseCol, "darkenLess")
				var gpb gfxgo.PathBuilder
				gpb.AddRect(nr)
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     gpb.Build(),
						Fill:     SolidScenePaint(headerCol),
						FillRule: gfxgo.FillNonZero,
						Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.4, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
				if layoutMode == "banner" && inner.Height() > 16 && inner.Width() > 20 {
					bannerH := math.Min(14.0, inner.Height()*0.28)
					var bpb gfxgo.PathBuilder
					bpb.AddRect(gfxgo.RectXYWH(inner.Min.X, inner.Min.Y, inner.Width(), bannerH))
					*out = append(*out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: bpb.Build(), Fill: SolidScenePaint(headerCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
					tc := gfxgo.White
					if colorLuminance(headerCol) >= 0.62 {
						tc = rgb8Color(0x1F, 0x1F, 0x1F)
					}
					hdrTxt := chartTruncateTextToWidth(nd.label, math.Max(inner.Width()-6.0, 8.0), fam, true, false, math.Min(chartDefaultLabelPt, bannerH*0.72), fonts)
					chartDrawTextAligned(hdrTxt, inner.Min.X+3.0, inner.Min.Y+bannerH*0.5, "l", "mid", 0, fam, math.Min(chartDefaultLabelPt, bannerH*0.72), true, false, tc, fonts, out)
					childArea := gfxgo.RectXYWH(inner.Min.X, inner.Min.Y+bannerH, inner.Width(), math.Max(inner.Height()-bannerH, 1))
					drawChildren(nd.children, childArea, depth+1)
				} else {
					drawChildren(nd.children, inner, depth+1)
					if layoutMode == "overlapping" && inner.Width() > 22 && inner.Height() > 14 {
						sz := math.Min(chartDefaultLabelPt+0.5, inner.Height()*0.25)
						hdrTxt := chartTruncateTextToWidth(nd.label, math.Max(inner.Width()-8.0, 8.0), fam, true, false, sz, fonts)
						tw := chartMeasureLine(fonts, fam, true, false, sz, hdrTxt)
						tagRect := gfxgo.RectXYWH(inner.Min.X+2.0, inner.Min.Y+2.0, tw+6.0, sz*1.35)
						bgCol := headerCol
						bgCol.A = 0.84
						var tpb gfxgo.PathBuilder
						tpb.AddRect(tagRect)
						*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: tpb.Build(), Fill: SolidScenePaint(bgCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
						tc := gfxgo.White
						if colorLuminance(headerCol) >= 0.62 {
							tc = rgb8Color(0x1F, 0x1F, 0x1F)
						}
						chartDrawTextAligned(hdrTxt, tagRect.Min.X+3.0, tagRect.Center().Y, "l", "mid", 0, fam, sz, true, false, tc, fonts, out)
					}
				}
				continue
			}
			leafCol := baseCol
			if depth > 0 {
				leafCol = applyDMLColorMods(baseCol, []dmlColorMod{{Kind: dmlModTint, Value: math.Max(0.45, 1.0-float64(depth)*0.12)}})
			}
			defSt := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
			fillP, fillCol, st, eff := cxResolvePointStyle(ser, nd.ptIdx, leafCol, nr, defSt, theme, clrMap)
			var pb gfxgo.PathBuilder
			pb.AddRect(nr)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
			if nr.Width() > 16 && nr.Height() > 11 {
				tc := gfxgo.White
				if colorLuminance(fillCol) >= 0.62 {
					tc = rgb8Color(0x1F, 0x1F, 0x1F)
				}
				lbl := nd.label
				if ser.hasDataLabels && ser.showVal {
					lbl = nd.label + "\n" + formatChartNumber(nd.val, numFmt)
				}
				sz := math.Min(chartDefaultLabelPt+0.5, nr.Height()*0.30)
				if strings.Contains(lbl, "\n") && nr.Height() < sz*2.7 {
					lbl = nd.label
				}
				maxW := math.Max(nr.Width()-4.0, sz)
				if strings.Contains(lbl, "\n") {
					lblLines := strings.Split(lbl, "\n")
					for li, line := range lblLines {
						lblLines[li] = chartTruncateTextToWidth(line, maxW, fam, false, false, sz, fonts)
					}
					lbl = strings.Join(lblLines, "\n")
				} else {
					lbl = chartTruncateTextToWidth(lbl, maxW, fam, false, false, sz, fonts)
				}
				chartDrawTextAligned(lbl, nr.Center().X, nr.Center().Y, "ctr", "mid", 0, fam, sz, false, false, tc, fonts, out)
			}
		}
	}
	drawChildren(root.children, avail, 0)
}

// renderCXSunburst 渲染支持任意层级、父色系亮度梯度继承、按扇区角度自动旋转径向/切向标签及spPr特效的旭日图
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXSunburst(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	ser := cx.series[0]
	dt := cxResolveSeriesData(cx, 0)
	if dt == nil || len(dt.vals) == 0 {
		return
	}
	n := len(dt.vals)
	total := 0.0
	for i, v := range dt.vals {
		if i < len(dt.valValid) && !dt.valValid[i] {
			continue
		}
		total += math.Abs(v)
	}
	if total <= 1e-12 {
		return
	}
	cxPos, cyPos := avail.Center().X, avail.Center().Y
	maxR := math.Max(math.Min(avail.Width(), avail.Height())*0.47, 18)
	levels := dt.catLevels
	if len(levels) == 0 {
		levels = [][]string{dt.cats}
	}
	levels = cxNormalizeCategoryLevelsWithLimits(levels, n, cx.limits)
	numRings := len(levels)
	if numRings == 0 {
		return
	}
	ringStart := maxR * 0.20
	if numRings > 5 {
		ringStart = maxR * 0.14
	}
	ringW := (maxR - ringStart) / float64(numRings)
	fam := chartResolveDefaultFonts(theme)
	topLabels := levels[numRings-1]
	rootBranchIdx := make([]int, n)
	branchColorMap := make(map[string]int)
	nextBranch := 0
	for i := 0; i < n; i++ {
		lbl := ""
		if i < len(topLabels) {
			lbl = strings.TrimSpace(topLabels[i])
		}
		if lbl == "" {
			lbl = strconv.Itoa(i)
		}
		bIdx, ok := branchColorMap[lbl]
		if !ok {
			bIdx = nextBranch
			branchColorMap[lbl] = bIdx
			nextBranch++
		}
		rootBranchIdx[i] = bIdx
	}
	sameAncestors := func(lv, a, b int) bool {
		for k := 0; k <= lv; k++ {
			arr := levels[numRings-1-k]
			va, vb := "", ""
			if a < len(arr) {
				va = strings.TrimSpace(arr[a])
			}
			if b < len(arr) {
				vb = strings.TrimSpace(arr[b])
			}
			if va == "" || va != vb {
				return false
			}
		}
		return true
	}
	for lv := 0; lv < numRings; lv++ {
		rIn := ringStart + float64(lv)*ringW
		rOut := rIn + ringW
		innerRatio := rIn / rOut
		curAng := -math.Pi * 0.5
		labels := levels[numRings-1-lv]
		i := 0
		for i < n {
			lbl := ""
			if i < len(labels) {
				lbl = strings.TrimSpace(labels[i])
			}
			j := i + 1
			if lv < numRings-1 && lbl != "" {
				for j < n && sameAncestors(lv, i, j) {
					j++
				}
			}
			segSum := 0.0
			for k := i; k < j; k++ {
				if k < len(dt.valValid) && !dt.valValid[k] {
					continue
				}
				segSum += math.Abs(dt.vals[k])
			}
			sw := 2 * math.Pi * (segSum / total)
			if sw <= 1e-6 {
				i = j
				continue
			}
			rootCol := chartPaletteColorStyled(rootBranchIdx[i], cx.colorStyle, theme, clrMap, 2)
			col := rootCol
			if lv > 0 {
				frac := float64(lv) / float64(max(numRings, 2))
				tintVal := math.Max(0.32, 1.0-frac*0.58)
				col = applyDMLColorMods(rootCol, []dmlColorMod{{Kind: dmlModTint, Value: tintVal}})
			}
			if lbl != "" || lv == 0 {
				sliceBox := gfxgo.RectXYWH(cxPos-rOut, cyPos-rOut, 2*rOut, 2*rOut)
				defSt := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.9, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
				ptRef := -1
				if lv == numRings-1 {
					ptRef = i
				}
				fillP, fillCol, st, eff := cxResolvePointStyle(ser, ptRef, col, sliceBox, defSt, theme, clrMap)
				p := buildPieSlicePath(cxPos, cyPos, rOut, rOut, innerRatio, curAng, sw)
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: p, Fill: fillP, FillRule: gfxgo.FillEvenOdd, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
				})
				if lbl != "" {
					midA := curAng + sw*0.5
					mr := (rIn + rOut) * 0.5
					arcLen := mr * sw
					sz := math.Min(chartDefaultLabelPt*0.92, math.Max(5.5, ringW*0.42))
					tw := chartMeasureLine(fonts, fam, false, false, sz, lbl)
					midDeg := midA * 180.0 / math.Pi
					rotDeg := 0.0
					maxFitW := 0.0
					if arcLen >= tw+3.0 || arcLen >= ringW {
						rotDeg = midDeg + 90.0
						for rotDeg > 90.0 {
							rotDeg -= 180.0
						}
						for rotDeg < -90.0 {
							rotDeg += 180.0
						}
						maxFitW = arcLen - 3.0
					} else {
						rotDeg = midDeg
						for rotDeg > 90.0 {
							rotDeg -= 180.0
						}
						for rotDeg < -90.0 {
							rotDeg += 180.0
						}
						maxFitW = ringW - 3.0
					}
					if maxFitW >= sz*1.1 && (arcLen >= sz*0.95 || ringW >= sz*1.1) {
						tc := gfxgo.White
						if colorLuminance(fillCol) >= 0.62 {
							tc = rgb8Color(0x1F, 0x1F, 0x1F)
						}
						fitLbl := chartTruncateTextToWidth(lbl, maxFitW, fam, false, false, sz, fonts)
						chartDrawTextAligned(fitLbl, cxPos+mr*math.Cos(midA), cyPos+mr*math.Sin(midA), "ctr", "mid", rotDeg, fam, sz, false, false, tc, fonts, out)
					}
				}
			}
			curAng += sw
			i = j
		}
	}
}

// cxComputeHistogramBins 执行支持overflowBin、underflowBin、binByCategory、binWidth、binCount与自动分箱的直方图统计
// 入参: ser 扩展系列配置, dt 关联数据表指针, limits 图表限额控制对象
// 返回: []float64 各分箱统计频数或聚合值, []string 各分箱展示区间标签
func cxComputeHistogramBins(ser cxSeries, dt *cxDataTable, limits *chartLimits) ([]float64, []string) {
	if dt == nil || len(dt.vals) == 0 {
		return nil, nil
	}
	var validVals []float64
	var validCats []string
	for i, v := range dt.vals {
		if (i < len(dt.valValid) && !dt.valValid[i]) || !isFiniteFloat(v) {
			continue
		}
		validVals = append(validVals, v)
		if i < len(dt.cats) {
			validCats = append(validCats, dt.cats[i])
		} else {
			validCats = append(validCats, "")
		}
	}
	if len(validVals) == 0 {
		return nil, nil
	}
	if ser.binByCategory {
		var order []string
		sums := make(map[string]float64)
		for i, v := range validVals {
			c := strings.TrimSpace(validCats[i])
			if c == "" {
				c = strconv.Itoa(i + 1)
			}
			if _, ok := sums[c]; !ok {
				order = append(order, c)
			}
			sums[c] += v
		}
		outV := make([]float64, len(order))
		for i, c := range order {
			outV[i] = sums[c]
		}
		return outV, order
	}
	hasUnder := ser.hasUnderflowBin && isFiniteFloat(ser.underflowBin)
	hasOver := ser.hasOverflowBin && isFiniteFloat(ser.overflowBin)
	bw := ser.binWidth
	if !isFiniteFloat(bw) || bw <= 0 {
		bw = 0
	}
	minV, maxV := validVals[0], validVals[0]
	for _, v := range validVals[1:] {
		if v < minV {
			minV = v
		}
		if v > maxV {
			maxV = v
		}
	}
	loBound, hiBound := minV, maxV
	if hasUnder {
		loBound = ser.underflowBin
	}
	if hasOver {
		hiBound = ser.overflowBin
	}
	degenerateMid := hasUnder && hasOver && ser.overflowBin <= ser.underflowBin
	if !degenerateMid {
		halfDiff := hiBound*0.5 - loBound*0.5
		if halfDiff <= 0.5e-12 {
			step := 1.0
			if bw > 0 {
				step = bw
			}
			if hasOver && !hasUnder {
				if cand := hiBound - step; isFiniteFloat(cand) && cand < hiBound {
					loBound = cand
				}
			} else if cand := loBound + step; isFiniteFloat(cand) && cand > loBound {
				hiBound = cand
			} else if cand := hiBound - step; isFiniteFloat(cand) && cand < hiBound {
				loBound = cand
			}
		}
	}
	halfSpan := hiBound*0.5 - loBound*0.5
	if !isFiniteFloat(halfSpan) || halfSpan <= 0.5e-12 {
		halfSpan = 0.5
	}
	midBins := ser.binCount
	if hasUnder && midBins > 1 {
		midBins--
	}
	if hasOver && midBins > 1 {
		midBins--
	}
	var halfBW float64
	if degenerateMid {
		midBins = 0
	} else if bw > 0 {
		if hiBound*0.5-loBound*0.5 <= 0.5e-12 {
			midBins = 1
			halfBW = bw * 0.5
		} else {
			rawBins := math.Ceil(halfSpan/(bw*0.5) - 1e-12)
			if !isFiniteFloat(rawBins) || rawBins > 10000 {
				midBins = 10000
				halfBW = halfSpan / float64(midBins)
			} else if rawBins < 1 {
				midBins = 1
				halfBW = bw * 0.5
			} else {
				midBins = int(rawBins)
				halfBW = bw * 0.5
			}
		}
	} else if midBins > 0 {
		maxBins := chartLimitsMaxTotalPoints(limits)
		if midBins > maxBins {
			chartLimitsWarnTotalPoints(limits, fmt.Sprintf("histogram bin count %d clamped to %d", midBins, maxBins))
			midBins = maxBins
		}
		halfBW = halfSpan / float64(midBins)
	} else {
		nVals := len(validVals)
		scottHalfBW := 0.0
		if nVals >= 2 {
			mean := 0.0
			for _, v := range validVals {
				mean += v
			}
			mean /= float64(nVals)
			sq := 0.0
			for _, v := range validVals {
				d := v - mean
				sq += d * d
			}
			sd := math.Sqrt(sq / float64(nVals-1))
			if isFiniteFloat(sd) && sd > 1e-12 {
				scottHalfBW = (3.5 * sd / math.Cbrt(float64(nVals))) * 0.5
			}
		}
		if scottHalfBW > 0 && isFiniteFloat(scottHalfBW) {
			rawBins := math.Ceil(halfSpan/scottHalfBW - 1e-12)
			if !isFiniteFloat(rawBins) || rawBins > 10000 {
				midBins = 10000
			} else if rawBins < 1 {
				midBins = 1
			} else {
				midBins = int(rawBins)
			}
		} else {
			midBins = 1
		}
		halfBW = halfSpan / float64(midBins)
	}
	if midBins > 0 && (!isFiniteFloat(halfBW) || halfBW <= 0) {
		halfBW = 0.5
	}
	var outCounts []float64
	var outCats []string
	underIdx := -1
	if hasUnder {
		underIdx = len(outCounts)
		outCounts = append(outCounts, 0)
		outCats = append(outCats, "<="+formatChartNumber(ser.underflowBin, "General"))
	}
	midStart := len(outCounts)
	binLo := make([]float64, midBins)
	binHi := make([]float64, midBins)
	for b := 0; b < midBins; b++ {
		inc0 := float64(b) * halfBW
		lo := loBound + inc0 + inc0
		if !isFiniteFloat(lo) {
			lo = hiBound
		}
		inc1 := float64(b+1) * halfBW
		hi := loBound + inc1 + inc1
		if !isFiniteFloat(hi) || (hasOver && b == midBins-1 && hi > hiBound) || (b == midBins-1 && hi > hiBound && bw <= 0) {
			hi = hiBound
		}
		binLo[b] = lo
		binHi[b] = hi
		leftBr := "("
		if b == 0 && !hasUnder {
			leftBr = "["
		}
		outCounts = append(outCounts, 0)
		outCats = append(outCats, fmt.Sprintf("%s%s, %s]", leftBr, formatChartNumber(lo, "General"), formatChartNumber(hi, "General")))
	}
	overIdx := -1
	if hasOver {
		overIdx = len(outCounts)
		outCounts = append(outCounts, 0)
		outCats = append(outCats, ">"+formatChartNumber(ser.overflowBin, "General"))
	}
	for _, v := range validVals {
		if underIdx >= 0 && v <= ser.underflowBin {
			outCounts[underIdx]++
			continue
		}
		if overIdx >= 0 && v > ser.overflowBin {
			outCounts[overIdx]++
			continue
		}
		if midBins == 0 {
			continue
		}
		biF := math.Floor((v*0.5 - loBound*0.5) / halfBW)
		var bi int
		if !isFiniteFloat(biF) || biF <= 0 {
			bi = 0
		} else if biF >= float64(midBins-1) {
			bi = midBins - 1
		} else {
			bi = int(biF)
		}
		for bi > 0 && v <= binLo[bi]+1e-12 {
			bi--
		}
		for bi < midBins-1 && v > binHi[bi]+1e-12 {
			bi++
		}
		outCounts[midStart+bi]++
	}
	return outCounts, outCats
}

// renderCXHistogramPareto 渲染多系列直方图、簇状扩展柱图与帕累托图（支持溢箱分箱、数据标签、真实坐标轴与spPr特效）
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXHistogramPareto(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	paretoSerIdx := -1
	for i, s := range cx.series {
		if strings.EqualFold(s.layoutID, "paretoLine") {
			paretoSerIdx = i
			break
		}
	}
	isPareto := paretoSerIdx >= 0
	type barSeriesRec struct {
		serIdx int
		ser    cxSeries
		vals   []float64
		cats   []string
	}
	var barSeries []barSeriesRec
	for i, s := range cx.series {
		if isPareto && i == paretoSerIdx && len(cx.series) > 1 {
			continue
		}
		dt := cxResolveSeriesData(cx, i)
		if dt == nil || len(dt.vals) == 0 {
			continue
		}
		isHist := strings.EqualFold(s.layoutID, "histogram") || (isPareto && strings.EqualFold(s.layoutID, "paretoLine"))
		hasBinCfg := s.binCount > 0 || s.binWidth > 0 || s.hasOverflowBin || s.hasUnderflowBin || s.binByCategory
		var vals []float64
		var cats []string
		if (isHist && !isPareto) || (isPareto && hasBinCfg) {
			vals, cats = cxComputeHistogramBins(s, dt, cx.limits)
		} else {
			vals = make([]float64, 0, len(dt.vals))
			cats = make([]string, 0, len(dt.vals))
			var origIdxMap []int
			for k, v := range dt.vals {
				if (k < len(dt.valValid) && !dt.valValid[k]) || !isFiniteFloat(v) {
					continue
				}
				vals = append(vals, v)
				if k < len(dt.cats) && dt.cats[k] != "" {
					cats = append(cats, dt.cats[k])
				} else {
					cats = append(cats, strconv.Itoa(k+1))
				}
				origIdxMap = append(origIdxMap, k)
			}
			if len(s.dataPoints) > 0 && len(origIdxMap) != len(dt.vals) {
				remapped := make(map[int]*cxDataPoint, len(s.dataPoints))
				for newIdx, origIdx := range origIdxMap {
					if dp, ok := s.dataPoints[origIdx]; ok && dp != nil {
						dpCopy := *dp
						dpCopy.idx = newIdx
						remapped[newIdx] = &dpCopy
					}
				}
				s.dataPoints = remapped
			}
		}
		if len(vals) > 0 {
			barSeries = append(barSeries, barSeriesRec{serIdx: i, ser: s, vals: vals, cats: cats})
		}
	}
	if len(barSeries) == 0 {
		return
	}
	if isPareto && len(barSeries) > 0 {
		primary := &barSeries[0]
		n := len(primary.vals)
		order := make([]int, n)
		for i := range order {
			order[i] = i
		}
		sort.SliceStable(order, func(i, j int) bool { return primary.vals[order[i]] > primary.vals[order[j]] })
		sv := make([]float64, n)
		sc := make([]string, n)
		for i, idx := range order {
			sv[i] = primary.vals[idx]
			sc[i] = primary.cats[idx]
		}
		primary.vals, primary.cats = sv, sc
		if len(primary.ser.dataPoints) > 0 {
			remapped := make(map[int]*cxDataPoint, len(primary.ser.dataPoints))
			for newIdx, origIdx := range order {
				if dp, ok := primary.ser.dataPoints[origIdx]; ok && dp != nil {
					dpCopy := *dp
					dpCopy.idx = newIdx
					remapped[newIdx] = &dpCopy
				}
			}
			primary.ser.dataPoints = remapped
		}
	}
	maxN := 0
	var cats []string
	isLogVal := cx.valAxis != nil && cx.valAxis.logBase >= 2 && isFiniteFloat(cx.valAxis.logBase)
	dMin, dMax := math.Inf(1), math.Inf(-1)
	if !isLogVal {
		dMin, dMax = 0.0, 0.0
	}
	for _, bs := range barSeries {
		if len(bs.vals) > maxN {
			maxN = len(bs.vals)
		}
		if len(bs.cats) > len(cats) {
			cats = bs.cats
		}
		for _, v := range bs.vals {
			if !isFiniteFloat(v) || (isLogVal && v <= 0) {
				continue
			}
			if v < dMin {
				dMin = v
			}
			if v > dMax {
				dMax = v
			}
		}
	}
	if math.IsInf(dMin, 1) || math.IsInf(dMax, -1) {
		if isLogVal {
			dMin, dMax = 1, cx.valAxis.logBase
		} else {
			dMin, dMax = 0, 1
		}
	}
	sc := cxBuildScaleFromAxis(dMin, dMax, !isLogVal, cx.valAxis)
	secMin, secMax := 0.0, 1.0
	if isPareto && cx.secValAxis != nil {
		if cx.secValAxis.hasMin && !math.IsNaN(cx.secValAxis.min) && !math.IsInf(cx.secValAxis.min, 0) {
			secMin = cx.secValAxis.min
		}
		if cx.secValAxis.hasMax && !math.IsNaN(cx.secValAxis.max) && !math.IsInf(cx.secValAxis.max, 0) {
			secMax = cx.secValAxis.max
		}
		if secMax <= secMin {
			if !cx.secValAxis.hasMin && cx.secValAxis.hasMax {
				secMin = secMax - 1.0
			} else {
				secMax = secMin + 1.0
			}
		}
	}
	rightPad := 12.0
	if isPareto && (cx.secValAxis == nil || !cx.secValAxis.hidden) {
		secFmt := "0%"
		var secTx chartTextStyle
		if cx.secValAxis != nil {
			if cx.secValAxis.numFmt != "" {
				secFmt = cx.secValAxis.numFmt
			}
			secTx = cx.secValAxis.txPr
		}
		sFam, sSz, sBold, sItalic, _, _ := chartResolveTextStyle(chartTextStyle{}, secTx, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
		maxSecW := 28.0
		for i := 0; i <= 4; i++ {
			pv := secMin + (secMax-secMin)*float64(i)*0.25
			if w := chartMeasureLine(fonts, sFam, sBold, sItalic, sSz, formatChartNumber(pv, secFmt)); w > maxSecW {
				maxSecW = w
			}
		}
		rightPad = math.Max(40.0, maxSecW+12.0)
		if cx.secValAxis != nil && strings.TrimSpace(cx.secValAxis.title) != "" {
			_, stSz, _, _, _, _ := chartResolveTextStyle(chartTextStyle{}, cx.secValAxis.titleTxPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			rightPad = math.Max(rightPad, maxSecW+stSz*1.4+18.0)
		}
	}
	plotRect := cxComputePlotRect(avail, sc, cx.valAxis, cx.catAxis, rightPad, theme, fonts)
	drawCXAxisFrame(plotRect, sc, cats, maxN, cx.valAxis, cx.catAxis, theme, clrMap, fonts, out)
	colW := plotRect.Width() / float64(maxN)
	nBarSer := len(barSeries)
	isSingleHist := nBarSer == 1 && (strings.EqualFold(barSeries[0].ser.layoutID, "histogram") || isPareto)
	groupW := colW * 0.72
	if isSingleHist {
		groupW = colW * 0.94
	}
	slotW := groupW / float64(nBarSer)
	barW := slotW * 0.90
	if isSingleHist {
		barW = slotW
	}
	baseYVal := 0.0
	if sc.logBase >= 2 {
		baseYVal = sc.min
	}
	zeroY := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(baseYVal, sc)
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	var paretoPts []gfxgo.Point
	var paretoPcts []float64
	paretoTotal := 0.0
	if isPareto {
		for _, v := range barSeries[0].vals {
			paretoTotal += math.Abs(v)
		}
	}
	cum := 0.0
	var labelOut []SceneElement
	chartPushRectClip(out, plotRect)
	for bsi, bs := range barSeries {
		defCol := chartPaletteColorStyled(bs.serIdx, cx.colorStyle, theme, clrMap, 2)
		defSt := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.6, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
		serTot := 0.0
		for _, bv := range bs.vals {
			serTot += math.Abs(bv)
		}
		for i, v := range bs.vals {
			if sc.logBase >= 2 && v <= 0 {
				continue
			}
			groupLeft := plotRect.Min.X + (float64(i)+0.5)*colW - groupW*0.5
			cxPos := groupLeft + (float64(bsi)+0.5)*slotW
			y1 := plotRect.Max.Y - plotRect.Height()*chartSafeAxisNorm(v, sc)
			r := gfxgo.Rect{Min: gfxgo.Pt(cxPos-barW*0.5, math.Min(zeroY, y1)), Max: gfxgo.Pt(cxPos+barW*0.5, math.Max(zeroY, y1))}
			fillP, _, st, eff := cxResolvePointStyle(bs.ser, i, defCol, r, defSt, theme, clrMap)
			var pb gfxgo.PathBuilder
			pb.AddRect(r)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
			catName := ""
			if i < len(bs.cats) {
				catName = bs.cats[i]
			}
			if bs.ser.hasDataLabels && r.Max.Y >= plotRect.Min.Y-1 && r.Min.Y <= plotRect.Max.Y+1 {
				pct := 0.0
				if serTot > 1e-12 {
					pct = math.Abs(v) / serTot
				}
				if lbl := cxFormatDataLabel(bs.ser, catName, v, pct, serTot > 1e-12, numFmt); lbl != "" {
					visTop := math.Max(r.Min.Y, plotRect.Min.Y)
					visBot := math.Min(r.Max.Y, plotRect.Max.Y)
					ly := visTop - 2.0
					vAl := "bot"
					if bs.ser.dataLabelPos == "ctr" {
						ly = (visTop + visBot) * 0.5
						vAl = "mid"
					} else if v < 0 {
						ly = visBot + 2.0
						vAl = "top"
					} else if bs.ser.showLeaderLines {
						ly = visTop - 10.0
					}
					cxDrawStyledDataLabel(bs.ser, lbl, gfxgo.Pt(cxPos, visTop), cxPos, ly, "ctr", vAl, rgb8Color(0x40, 0x40, 0x40), theme, clrMap, fonts, &labelOut)
				}
			}
			if isPareto && bsi == 0 && paretoTotal > 1e-12 {
				cum += math.Abs(v)
				frac := cum / paretoTotal
				normP := (frac - secMin) / math.Max(secMax-secMin, 1e-9)
				if normP < -1e4 {
					normP = -1e4
				} else if normP > 1e4 {
					normP = 1e4
				}
				py := plotRect.Max.Y - plotRect.Height()*normP
				paretoPts = append(paretoPts, gfxgo.Pt(cxPos, py))
				paretoPcts = append(paretoPcts, frac)
			}
		}
	}
	if isPareto && len(paretoPts) >= 1 {
		lineCol := chartPaletteColorStyled(max(paretoSerIdx, 1), cx.colorStyle, theme, clrMap, 2)
		lineStroke := &SceneStroke{Paint: SolidScenePaint(lineCol), Width: 1.8, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
		var pSer cxSeries
		if paretoSerIdx >= 0 && paretoSerIdx < len(cx.series) {
			pSer = cx.series[paretoSerIdx]
			if st := chartResolveStroke(pSer.hasSP, pSer.spPr, lineCol, 1.8, theme, clrMap); st != nil {
				lineStroke = st
				if st.Paint.Kind == ScenePaintSolid {
					lineCol = st.Paint.Color
				}
			}
		}
		if len(paretoPts) >= 2 {
			var lpb gfxgo.PathBuilder
			lpb.MoveTo(paretoPts[0])
			for i := 1; i < len(paretoPts); i++ {
				lpb.LineTo(paretoPts[i])
			}
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: lpb.Build(), Stroke: lineStroke, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		secFmt := "0%"
		if cx.secValAxis != nil && cx.secValAxis.numFmt != "" {
			secFmt = cx.secValAxis.numFmt
		}
		for idx, pt := range paretoPts {
			drawChartMarker("circle", pt, 4.0, lineCol, gfxgo.White, 0.5, out)
			if pSer.hasDataLabels && idx < len(paretoPcts) && chartPointInPlotRect(pt, plotRect, 2.0) {
				catName := ""
				if idx < len(cats) {
					catName = cats[idx]
				}
				lbl := cxFormatDataLabel(pSer, catName, paretoPcts[idx], paretoPcts[idx], true, secFmt)
				cxDrawStyledDataLabel(pSer, lbl, pt, pt.X, pt.Y-6.0, "ctr", "bot", lineCol, theme, clrMap, fonts, &labelOut)
			}
		}
	}
	chartPopClip(out)
	if isPareto && len(paretoPts) >= 1 && (cx.secValAxis == nil || !cx.secValAxis.hidden) {
		secFmt := "0%"
		if cx.secValAxis != nil && cx.secValAxis.numFmt != "" {
			secFmt = cx.secValAxis.numFmt
		}
		var rAxPB gfxgo.PathBuilder
		rAxPB.MoveTo(gfxgo.Pt(plotRect.Max.X, plotRect.Min.Y))
		rAxPB.LineTo(gfxgo.Pt(plotRect.Max.X, plotRect.Max.Y))
		rSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
		if cx.secValAxis != nil && cx.secValAxis.hasSP && cx.secValAxis.spPr.Stroke.HasLine {
			rSt = dmlStrokeToSceneStroke(cx.secValAxis.spPr.Stroke, plotRect, theme, clrMap, nil)
		}
		if rSt != nil {
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: rAxPB.Build(), Stroke: rSt, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		var secTx chartTextStyle
		if cx.secValAxis != nil {
			secTx = cx.secValAxis.txPr
		}
		sFam, sSz, sBold, sItalic, sCol, _ := chartResolveTextStyle(chartTextStyle{}, secTx, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
		maxSecW := 0.0
		for i := 0; i <= 4; i++ {
			t := float64(i) * 0.25
			pv := secMin + (secMax-secMin)*t
			y := plotRect.Max.Y - plotRect.Height()*t
			lbl := formatChartNumber(pv, secFmt)
			if w := chartMeasureLine(fonts, sFam, sBold, sItalic, sSz, lbl); w > maxSecW {
				maxSecW = w
			}
			chartDrawTextAligned(lbl, plotRect.Max.X+5.0, y, "l", "mid", 0, sFam, sSz, sBold, sItalic, sCol, fonts, out)
		}
		if cx.secValAxis != nil && strings.TrimSpace(cx.secValAxis.title) != "" {
			tf, tsz, tb, ti, tc, _ := chartResolveTextStyle(chartTextStyle{}, cx.secValAxis.titleTxPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			chartDrawTextAligned(cx.secValAxis.title, plotRect.Max.X+maxSecW+14.0, plotRect.Center().Y, "ctr", "mid", 90, tf, tsz, tb, ti, tc, fonts, out)
		}
	}
	if len(labelOut) > 0 {
		*out = append(*out, labelOut...)
	}
}

// cxProjectGeoRaw 按Mercator、Miller、Albers或Robinson投影将经纬度转换为投影平面归一化坐标
// 入参: lon 经度(-180..180), lat 纬度(-90..90), projType 投影名称, centerLon 中心经线(Albers用)
// 返回: float64 投影横坐标, float64 投影纵坐标(向上为正)
func cxProjectGeoRaw(lon, lat float64, projType string, centerLon float64) (float64, float64) {
	p := strings.ToLower(strings.TrimSpace(projType))
	switch p {
	case "mercator":
		clLat := math.Max(-80.0, math.Min(82.0, lat))
		rad := clLat * math.Pi / 180.0
		return lon * math.Pi / 180.0, math.Log(math.Tan(math.Pi/4.0 + rad*0.5))
	case "miller":
		clLat := math.Max(-85.0, math.Min(85.0, lat))
		rad := clLat * math.Pi / 180.0
		return lon * math.Pi / 180.0, 1.25 * math.Log(math.Tan(math.Pi/4.0+0.4*rad))
	case "albers":
		phi1 := 20.0 * math.Pi / 180.0
		phi2 := 50.0 * math.Pi / 180.0
		phi0 := 35.0 * math.Pi / 180.0
		n := 0.5 * (math.Sin(phi1) + math.Sin(phi2))
		c := math.Cos(phi1)*math.Cos(phi1) + 2.0*n*math.Sin(phi1)
		rho0 := math.Sqrt(math.Max(c-2.0*n*math.Sin(phi0), 1e-9)) / n
		phi := math.Max(-82.0, math.Min(85.0, lat)) * math.Pi / 180.0
		rho := math.Sqrt(math.Max(c-2.0*n*math.Sin(phi), 1e-9)) / n
		theta := n * (lon - centerLon) * math.Pi / 180.0
		return rho * math.Sin(theta), rho0 - rho*math.Cos(theta)
	default:
		absLat := math.Min(90.0, math.Abs(lat))
		idxF := absLat / 5.0
		i0 := int(math.Floor(idxF))
		if i0 >= 18 {
			i0 = 17
		}
		frac := idxF - float64(i0)
		plen := cxRobinsonTable[i0][0]*(1.0-frac) + cxRobinsonTable[i0+1][0]*frac
		pdfe := cxRobinsonTable[i0][1]*(1.0-frac) + cxRobinsonTable[i0+1][1]*frac
		sign := 1.0
		if lat < 0 {
			sign = -1.0
		}
		return 0.8487 * (lon * math.Pi / 180.0) * plen, 1.3523 * sign * pdfe
	}
}

// decodeCXPcaRings 解码Bing Maps Point Compression算法编码或明文经纬度多边形环串
// 入参: raw pcaRings原始属性值
// 返回: [][][2]float64 经纬度多边形环集合([lon,lat])
func decodeCXPcaRings(raw string) [][][2]float64 {
	s := strings.TrimSpace(raw)
	if s == "" {
		return nil
	}
	const (
		alphabet      = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-"
		cxPcaMaxShift = uint(50)
		cxPcaMaxAcc   = uint64(1) << 50
	)
	var rings [][][2]float64
	if strings.Contains(s, ",") {
		for _, part := range strings.Split(s, ";") {
			part = strings.TrimSpace(part)
			if part == "" {
				continue
			}
			var ring [][2]float64
			for _, pair := range strings.Fields(part) {
				kv := strings.Split(pair, ",")
				if len(kv) != 2 {
					continue
				}
				lon, err1 := strconv.ParseFloat(strings.TrimSpace(kv[0]), 64)
				lat, err2 := strconv.ParseFloat(strings.TrimSpace(kv[1]), 64)
				if err1 == nil && err2 == nil && math.Abs(lon) <= 180.5 && math.Abs(lat) <= 90.5 {
					ring = append(ring, [2]float64{lon, lat})
				}
			}
			if len(ring) >= 3 {
				rings = append(rings, ring)
			}
		}
		if len(rings) > 0 {
			return rings
		}
	}
	tokens := strings.FieldsFunc(s, func(r rune) bool {
		return r == ' ' || r == '\t' || r == '\n' || r == '\r' || r == ';' || r == ','
	})
	for _, tok := range tokens {
		if len(tok) < 2 {
			continue
		}
		var ring [][2]float64
		var lat, lon int64
		pos := 0
		valid := true
		for pos < len(tok) {
			var acc uint64
			var shift uint
			done := false
			for pos < len(tok) {
				idx := strings.IndexByte(alphabet, tok[pos])
				pos++
				if idx < 0 || shift > cxPcaMaxShift {
					valid = false
					break
				}
				acc |= uint64(idx&31) << shift
				if acc > cxPcaMaxAcc {
					valid = false
					break
				}
				if idx < 32 {
					done = true
					break
				}
				shift += 5
				if shift > cxPcaMaxShift {
					valid = false
					break
				}
			}
			if !valid || !done || acc > cxPcaMaxAcc {
				valid = false
				break
			}
			n := int64(acc)
			if n < 0 {
				valid = false
				break
			}
			diag := int64((math.Sqrt(8*float64(n)+5) - 1) / 2)
			if diag < 0 {
				diag = 0
			}
			for step := 0; step < 8 && (diag+1)*(diag+2)/2 <= n; step++ {
				diag++
			}
			for step := 0; step < 8 && diag > 0 && diag*(diag+1)/2 > n; step++ {
				diag--
			}
			if diag*(diag+1)/2 > n || (diag+1)*(diag+2)/2 <= n {
				valid = false
				break
			}
			dy := n - diag*(diag+1)/2
			dx := diag - dy
			if dy&1 != 0 {
				dy = -(dy + 1) >> 1
			} else {
				dy = dy >> 1
			}
			if dx&1 != 0 {
				dx = -(dx + 1) >> 1
			} else {
				dx = dx >> 1
			}
			lat += dy
			lon += dx
			latDeg := float64(lat) / 1e5
			lonDeg := float64(lon) / 1e5
			if math.Abs(latDeg) > 90.5 || math.Abs(lonDeg) > 180.5 {
				valid = false
				break
			}
			ring = append(ring, [2]float64{lonDeg, latDeg})
		}
		if valid && len(ring) >= 3 {
			rings = append(rings, ring)
		}
	}
	return rings
}

// chartLimitsWarnGeoLimit 向图表诊断回调发射去重的ChartEx地理缓存解压超限告警
// 入参: lim 图表限额控制对象, msg 告警详情
func chartLimitsWarnGeoLimit(lim *chartLimits, msg string) {
	if lim == nil || lim.warn == nil || lim.warnedGeoLimit {
		return
	}
	lim.warnedGeoLimit = true
	lim.warn(Diagnostic{Stage: "layout", Code: "chartGeoCacheLimitExceeded", Part: lim.part, Message: msg})
}

// cxGeoResolveLimits 从chartLimits解析ChartEx地理二进制解压字节、ZIP条目数与嵌套深度上限（<=0表示放开不限）
// 入参: lim 图表限额控制对象
// 返回: int64 最大解压字节数, int 最大ZIP条目数, int 最大递归深度
func cxGeoResolveLimits(lim *chartLimits) (int64, int, int) {
	maxUnzip := int64(16 << 20)
	maxZipEntries := 64
	maxDepth := 4
	if lim != nil {
		if lim.maxGeoUnzip < 0 {
			maxUnzip = 0
		} else if lim.maxGeoUnzip > 0 {
			maxUnzip = lim.maxGeoUnzip
		}
		if lim.maxGeoZipEntries < 0 {
			maxZipEntries = 0
		} else if lim.maxGeoZipEntries > 0 {
			maxZipEntries = lim.maxGeoZipEntries
		}
		if lim.maxGeoDepth < 0 {
			maxDepth = 0
		} else if lim.maxGeoDepth > 0 {
			maxDepth = lim.maxGeoDepth
		}
	}
	return maxUnzip, maxZipEntries, maxDepth
}

// cxGeoReadBounded 从压缩流按指定字节上限读取数据并在超限时明确返回ErrLimitExceeded而非静默截断
// 入参: r 压缩数据读取流, maxUnzip 最大允许解压字节数（<=0表示不限）, lim 图表限额控制对象
// 返回: []byte 完整解压字节切片, error 读取或超限错误
func cxGeoReadBounded(r io.Reader, maxUnzip int64, lim *chartLimits) ([]byte, error) {
	if maxUnzip <= 0 {
		return io.ReadAll(r)
	}
	readLim := maxUnzip
	if readLim < math.MaxInt64 {
		readLim = maxUnzip + 1
	}
	out, err := io.ReadAll(io.LimitReader(r, readLim))
	if err != nil {
		return nil, err
	}
	if int64(len(out)) > maxUnzip {
		msg := fmt.Sprintf("chartex geoCache decompressed payload exceeds limit %d bytes", maxUnzip)
		chartLimitsWarnGeoLimit(lim, msg)
		return nil, fmt.Errorf("%w: %s", ErrLimitExceeded, msg)
	}
	return out, nil
}

// cxGeoDecompressBinary 将cx:binary的Base64负载解码并解压为可能包含geoData的XML片段切片
// 入参: b64Text Base64文本
// 返回: [][]byte 解压得到的XML字节切片列表
func cxGeoDecompressBinary(b64Text string) [][]byte {
	parts, _ := cxGeoDecompressBinaryWithLimits(b64Text, nil)
	return parts
}

// cxGeoDecompressBinaryWithLimits 按图表容器限额将cx:binary的Base64负载解码并解压，超限时明确报错而非静默截断
// 入参: b64Text Base64文本, lim 图表限额控制对象
// 返回: [][]byte 解压得到的XML字节切片列表, error 超限错误
func cxGeoDecompressBinaryWithLimits(b64Text string, lim *chartLimits) ([][]byte, error) {
	cleaned := strings.Map(func(r rune) rune {
		if r == ' ' || r == '\t' || r == '\n' || r == '\r' {
			return -1
		}
		return r
	}, b64Text)
	if cleaned == "" {
		return nil, nil
	}
	raw, err := base64.StdEncoding.DecodeString(cleaned)
	if err != nil {
		raw, err = base64.RawStdEncoding.DecodeString(cleaned)
		if err != nil {
			return nil, nil
		}
	}
	if len(raw) == 0 {
		return nil, nil
	}
	maxUnzip, maxZipEntries, _ := cxGeoResolveLimits(lim)
	if len(raw) >= 2 && raw[0] == 0x1f && raw[1] == 0x8b {
		if gr, err := gzip.NewReader(bytes.NewReader(raw)); err == nil {
			defer gr.Close()
			out, rerr := cxGeoReadBounded(gr, maxUnzip, lim)
			if errors.Is(rerr, ErrLimitExceeded) {
				return nil, rerr
			}
			if rerr == nil && len(out) > 0 {
				return [][]byte{out}, nil
			}
		}
	}
	if len(raw) >= 2 && raw[0] == 0x78 {
		if zr, err := zlib.NewReader(bytes.NewReader(raw)); err == nil {
			defer zr.Close()
			out, rerr := cxGeoReadBounded(zr, maxUnzip, lim)
			if errors.Is(rerr, ErrLimitExceeded) {
				return nil, rerr
			}
			if rerr == nil && len(out) > 0 {
				return [][]byte{out}, nil
			}
		}
	}
	if len(raw) >= 4 && raw[0] == 'P' && raw[1] == 'K' && raw[2] == 0x03 && raw[3] == 0x04 {
		if zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw))); err == nil {
			if maxZipEntries > 0 && len(zr.File) > maxZipEntries {
				msg := fmt.Sprintf("chartex geoCache zip entry count %d exceeds limit %d", len(zr.File), maxZipEntries)
				chartLimitsWarnGeoLimit(lim, msg)
				return nil, fmt.Errorf("%w: %s", ErrLimitExceeded, msg)
			}
			var parts [][]byte
			var totalBytes int64
			for _, f := range zr.File {
				rc, oerr := f.Open()
				if oerr != nil {
					continue
				}
				var remain int64
				if maxUnzip > 0 {
					remain = maxUnzip - totalBytes
					if remain < 0 {
						rc.Close()
						msg := fmt.Sprintf("chartex geoCache zip decompressed size exceeds limit %d bytes", maxUnzip)
						chartLimitsWarnGeoLimit(lim, msg)
						return nil, fmt.Errorf("%w: %s", ErrLimitExceeded, msg)
					}
				}
				b, rerr := cxGeoReadBounded(rc, remain, lim)
				rc.Close()
				if errors.Is(rerr, ErrLimitExceeded) {
					return nil, rerr
				}
				if rerr != nil {
					continue
				}
				totalBytes += int64(len(b))
				if bytes.Contains(b, []byte("geoPolygon")) || bytes.Contains(b, []byte("geoData")) {
					parts = append(parts, b)
				}
			}
			if len(parts) > 0 {
				return parts, nil
			}
		}
	}
	if bytes.Contains(raw, []byte("geoPolygon")) || bytes.Contains(raw, []byte("geoData")) {
		return [][]byte{raw}, nil
	}
	fr := flate.NewReader(bytes.NewReader(raw))
	defer fr.Close()
	out, rerr := cxGeoReadBounded(fr, maxUnzip, lim)
	if errors.Is(rerr, ErrLimitExceeded) {
		return nil, rerr
	}
	if rerr == nil && (bytes.Contains(out, []byte("geoPolygon")) || bytes.Contains(out, []byte("geoData"))) {
		return [][]byte{out}, nil
	}
	return nil, nil
}

// parseCXGeoCacheXML 扫描单份geoCache XML文档并按深度上限递归提取geoData实体多边形与查询别名映射
// 入参: data XML字节切片, regs 累计收集的区域列表指针, aliasByEntity 按entityName/entityId索引的附加查询别名表, depth 当前嵌套binary递归深度
func parseCXGeoCacheXML(data []byte, regs *[]cxGeoRegion, aliasByEntity map[string][]string, depth int) {
	_ = parseCXGeoCacheXMLWithLimits(data, regs, aliasByEntity, depth, nil)
}

// parseCXGeoCacheXMLWithLimits 按图表限额扫描单份geoCache XML文档并递归提取geoData多边形，超限时明确报告错误与诊断
// 入参: data XML字节切片, regs 累计收集的区域列表指针, aliasByEntity 实体查询别名表, depth 当前递归深度, lim 图表限额控制对象
// 返回: error 深度或解压超限错误
func parseCXGeoCacheXMLWithLimits(data []byte, regs *[]cxGeoRegion, aliasByEntity map[string][]string, depth int, lim *chartLimits) error {
	_, _, maxDepth := cxGeoResolveLimits(lim)
	if len(data) == 0 {
		return nil
	}
	if maxDepth > 0 && depth > maxDepth {
		msg := fmt.Sprintf("chartex geoCache binary nesting depth %d exceeds limit %d", depth, maxDepth)
		chartLimitsWarnGeoLimit(lim, msg)
		return fmt.Errorf("%w: %s", ErrLimitExceeded, msg)
	}
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
	inGeoData := false
	geoDepth := 0
	var curReg cxGeoRegion
	var curEntityKeys []string
	inLocResult := false
	locDepth := 0
	var locQueries []string
	var locTargets []string
	addAlias := func(dst *[]string, s string) {
		k := strings.ToLower(strings.TrimSpace(s))
		if k == "" {
			return
		}
		for _, old := range *dst {
			if old == k {
				return
			}
		}
		*dst = append(*dst, k)
	}
	for sc.next() {
		loc := string(sc.local)
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if loc == "binary" && sc.kind == xmlStart {
				b64 := strings.TrimSpace(chartReadInnerXML(sc))
				if maxDepth > 0 && depth >= maxDepth {
					msg := fmt.Sprintf("chartex geoCache binary nesting depth exceeds limit %d", maxDepth)
					chartLimitsWarnGeoLimit(lim, msg)
					return fmt.Errorf("%w: %s", ErrLimitExceeded, msg)
				}
				payloads, derr := cxGeoDecompressBinaryWithLimits(b64, lim)
				if derr != nil {
					return derr
				}
				for _, payload := range payloads {
					if rerr := parseCXGeoCacheXMLWithLimits(payload, regs, aliasByEntity, depth+1, lim); rerr != nil {
						return rerr
					}
				}
				continue
			}
			if loc == "geoLocationQueryResult" && sc.kind == xmlStart {
				inLocResult = true
				locDepth = 1
				locQueries = nil
				locTargets = nil
				continue
			}
			if inLocResult {
				if sc.kind == xmlStart {
					locDepth++
				}
				switch loc {
				case "geoLocationQuery":
					for _, k := range []string{"countryRegion", "adminDistrict1", "adminDistrict2", "locality", "postalCode", "entityName"} {
						if v, ok := sc.attrString(k); ok {
							addAlias(&locQueries, v)
						}
					}
				case "geoLocation":
					if v, ok := sc.attrString("entityName"); ok {
						addAlias(&locTargets, v)
					}
					if v, ok := sc.attrString("entityId"); ok {
						addAlias(&locTargets, v)
					}
				}
				continue
			}
			if loc == "geoData" {
				curReg = cxGeoRegion{}
				curEntityKeys = nil
				if v, ok := sc.attrString("entityName"); ok {
					addAlias(&curReg.aliases, v)
					addAlias(&curEntityKeys, v)
				}
				if v, ok := sc.attrString("entityId"); ok {
					addAlias(&curReg.aliases, v)
					addAlias(&curEntityKeys, v)
				}
				if sc.kind == xmlStart {
					inGeoData = true
					geoDepth = 1
				}
				continue
			}
			if inGeoData {
				if sc.kind == xmlStart {
					geoDepth++
				}
				if loc == "geoPolygon" {
					if pca, ok := sc.attrString("pcaRings"); ok {
						if rs := decodeCXPcaRings(pca); len(rs) > 0 {
							curReg.rings = append(curReg.rings, rs...)
						}
					}
				}
			}
		case xmlEnd:
			if inLocResult {
				locDepth--
				if locDepth <= 0 {
					inLocResult = false
					for _, t := range locTargets {
						list := aliasByEntity[t]
						for _, q := range locQueries {
							addAlias(&list, q)
						}
						aliasByEntity[t] = list
					}
				}
				continue
			}
			if inGeoData {
				geoDepth--
				if geoDepth <= 0 {
					inGeoData = false
					if len(curReg.rings) > 0 {
						lonSum, latSum, ptCnt := 0.0, 0.0, 0
						for _, ring := range curReg.rings {
							for _, pt := range ring {
								lonSum += pt[0]
								latSum += pt[1]
								ptCnt++
							}
						}
						if ptCnt > 0 {
							curReg.center = [2]float64{lonSum / float64(ptCnt), latSum / float64(ptCnt)}
						}
						for _, k := range curEntityKeys {
							for _, al := range aliasByEntity[k] {
								addAlias(&curReg.aliases, al)
							}
						}
						*regs = append(*regs, curReg)
					}
				}
			}
		}
	}
	return nil
}

// parseCXGeoCacheRegions 解析cx:geoCache内嵌地理缓存（兼容cx:clear与cx:binary压缩负载）并生成区域多边形列表
// 入参: raw ser.geoCacheRaw原始内部XML字符串
// 返回: []cxGeoRegion 解析得到的地理区域多边形集合
func parseCXGeoCacheRegions(raw string) []cxGeoRegion {
	regs, _ := parseCXGeoCacheRegionsWithLimits(raw, nil)
	return regs
}

// parseCXGeoCacheRegionsWithLimits 按图表容器限额解析cx:geoCache内嵌地理缓存并在解压或深度超限时返回明确错误
// 入参: raw ser.geoCacheRaw原始内部XML字符串, lim 图表限额控制对象
// 返回: []cxGeoRegion 解析得到的地理区域多边形集合, error 超限错误
func parseCXGeoCacheRegionsWithLimits(raw string, lim *chartLimits) ([]cxGeoRegion, error) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return nil, nil
	}
	var regs []cxGeoRegion
	aliasByEntity := make(map[string][]string)
	wrapped := []byte("<geoCache>" + s + "</geoCache>")
	if err := parseCXGeoCacheXMLWithLimits(wrapped, &regs, aliasByEntity, 0, lim); err != nil {
		return nil, err
	}
	for i := range regs {
		for _, k := range append([]string(nil), regs[i].aliases...) {
			for _, extra := range aliasByEntity[k] {
				exists := false
				for _, old := range regs[i].aliases {
					if old == extra {
						exists = true
						break
					}
				}
				if !exists {
					regs[i].aliases = append(regs[i].aliases, extra)
				}
			}
		}
	}
	return regs, nil
}

// cxMatchGeoRegionInList 在指定地理轮廓切片中按地名大小写无关匹配索引（未匹配返回-1）
// 入参: list 地理轮廓列表, name 分类区域名称
// 返回: int 匹配索引，未匹配返回-1
func cxMatchGeoRegionInList(list []cxGeoRegion, name string) int {
	key := strings.ToLower(strings.TrimSpace(name))
	if key == "" {
		return -1
	}
	for i, reg := range list {
		for _, al := range reg.aliases {
			if key == al {
				return i
			}
		}
	}
	return -1
}

// cxMatchGeoRegionIndex 将分类地名匹配到内置低多边形地理轮廓表索引（未匹配返回-1）
// 入参: name 分类区域名称
// 返回: int 匹配到的地理轮廓索引，未匹配返回-1
func cxMatchGeoRegionIndex(name string) int {
	return cxMatchGeoRegionInList(cxWorldGeoRegions, name)
}

// renderCXRegionMap 渲染支持cx:geoCache精细多边形缓存、Mercator/Miller/Albers/Robinson投影、2色/3色发散色带与分类离散着色的矢量区域地图
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXRegionMap(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	ser := cx.series[0]
	dt := cxResolveSeriesData(cx, 0)
	if dt == nil || (len(dt.vals) == 0 && len(dt.cats) == 0) {
		return
	}
	n := len(dt.vals)
	if len(dt.cats) > n {
		n = len(dt.cats)
	}
	cachedRegions, _ := parseCXGeoCacheRegionsWithLimits(ser.geoCacheRaw, cx.limits)
	dMin, dMax := math.Inf(1), math.Inf(-1)
	matchedCache := make(map[int]int)
	matchedBuiltin := make(map[int]int)
	for i := 0; i < n; i++ {
		if i < len(dt.vals) && (i >= len(dt.valValid) || dt.valValid[i]) {
			v := dt.vals[i]
			if v < dMin {
				dMin = v
			}
			if v > dMax {
				dMax = v
			}
		}
		if i < len(dt.cats) {
			if gi := cxMatchGeoRegionInList(cachedRegions, dt.cats[i]); gi >= 0 {
				matchedCache[gi] = i
			} else if gi := cxMatchGeoRegionIndex(dt.cats[i]); gi >= 0 {
				matchedBuiltin[gi] = i
			}
		}
	}
	hasDataPtFill := false
	for _, dp := range ser.dataPoints {
		if dp != nil && dp.hasSP && dp.spPr.Fill.Kind != dmlFillInherit && dp.spPr.Fill.Kind != dmlFillNone {
			hasDataPtFill = true
			break
		}
	}
	hasContinuousCfg := strings.EqualFold(ser.colorMapMode, "sequential") || strings.EqualFold(ser.colorMapMode, "diverging") || ser.hasMinColor || ser.hasMidColor || ser.hasMaxColor
	isCategorical := strings.EqualFold(ser.colorMapMode, "category") || strings.EqualFold(ser.colorMapMode, "categorical") || math.IsInf(dMin, 1) || (!hasContinuousCfg && hasDataPtFill)
	if math.IsInf(dMin, 1) {
		dMin, dMax = 0, 1
	}
	span := dMax - dMin
	if span <= 1e-12 {
		span = 1
	}
	baseCol := chartPaletteColorStyled(0, cx.colorStyle, theme, clrMap, 2)
	if ser.hasSP {
		if c, has := chartResolveFillColor(true, ser.spPr, baseCol, theme, clrMap); has {
			baseCol = c
		}
	}
	minCol := applyDMLColorMods(baseCol, []dmlColorMod{{Kind: dmlModTint, Value: 0.22}})
	maxCol := baseCol
	var midCol gfxgo.Color
	isDiverging := ser.hasMidColor || strings.EqualFold(ser.colorMapMode, "diverging")
	if ser.hasMinColor {
		if c, ok := theme.resolveColor(ser.minColor, clrMap, nil); ok {
			minCol = c
		}
	}
	if ser.hasMaxColor {
		if c, ok := theme.resolveColor(ser.maxColor, clrMap, nil); ok {
			maxCol = c
		}
	}
	if isDiverging {
		midCol = rgb8Color(0xF7, 0xF7, 0xF7)
		if ser.hasMidColor {
			if c, ok := theme.resolveColor(ser.midColor, clrMap, nil); ok {
				midCol = c
			}
		}
	}
	lerpColor := func(a, b gfxgo.Color, t float64) gfxgo.Color {
		t = clamp01(t)
		return gfxgo.Color{
			R: float32(float64(a.R)*(1-t) + float64(b.R)*t),
			G: float32(float64(a.G)*(1-t) + float64(b.G)*t),
			B: float32(float64(a.B)*(1-t) + float64(b.B)*t),
			A: 1,
		}
	}
	resolvePointColor := func(ptIdx int, v float64) gfxgo.Color {
		if isCategorical {
			return chartPaletteColorStyled(ptIdx, cx.colorStyle, theme, clrMap, 2)
		}
		t := clamp01((v - dMin) / span)
		if isDiverging {
			if t <= 0.5 {
				return lerpColor(minCol, midCol, t*2.0)
			}
			return lerpColor(midCol, maxCol, (t-0.5)*2.0)
		}
		return lerpColor(minCol, maxCol, t)
	}
	fam := chartResolveDefaultFonts(theme)
	numFmt := "General"
	if cx.valAxis != nil && cx.valAxis.numFmt != "" {
		numFmt = cx.valAxis.numFmt
	}
	rightLegendW := 46.0
	if isCategorical {
		rightLegendW = math.Min(92.0, avail.Width()*0.26)
	}
	mapArea := gfxgo.RectXYWH(avail.Min.X+4, avail.Min.Y+4, math.Max(avail.Width()-rightLegendW, 30), math.Max(avail.Height()-8, 20))
	if len(matchedCache) > 0 || len(matchedBuiltin) > 0 {
		projType := strings.ToLower(strings.TrimSpace(ser.geoProjection))
		centerLon := 0.0
		if projType == "albers" {
			lonSum, cnt := 0.0, 0
			for gi := range matchedCache {
				lonSum += cachedRegions[gi].center[0]
				cnt++
			}
			for gi := range matchedBuiltin {
				lonSum += cxWorldGeoRegions[gi].center[0]
				cnt++
			}
			if cnt > 0 {
				centerLon = lonSum / float64(cnt)
			}
		}
		minX, maxX := math.Inf(1), math.Inf(-1)
		minY, maxY := math.Inf(1), math.Inf(-1)
		dataOnly := strings.EqualFold(ser.geoViewedRegion, "dataOnly")
		expandBounds := func(reg cxGeoRegion) {
			for _, ring := range reg.rings {
				for _, pt := range ring {
					px, py := cxProjectGeoRaw(pt[0], pt[1], projType, centerLon)
					if px < minX {
						minX = px
					}
					if px > maxX {
						maxX = px
					}
					if py < minY {
						minY = py
					}
					if py > maxY {
						maxY = py
					}
				}
			}
		}
		useCacheOnlyBase := len(matchedCache) > 0 && len(matchedBuiltin) == 0
		if dataOnly {
			for gi := range matchedCache {
				expandBounds(cachedRegions[gi])
			}
			for gi := range matchedBuiltin {
				expandBounds(cxWorldGeoRegions[gi])
			}
		} else if useCacheOnlyBase {
			for gi := range cachedRegions {
				expandBounds(cachedRegions[gi])
			}
		} else {
			for gi := 0; gi < 23 && gi < len(cxWorldGeoRegions); gi++ {
				expandBounds(cxWorldGeoRegions[gi])
			}
			for gi := range cachedRegions {
				expandBounds(cachedRegions[gi])
			}
			for gi := range matchedBuiltin {
				expandBounds(cxWorldGeoRegions[gi])
			}
		}
		spanX := math.Max(maxX-minX, 1e-6)
		spanY := math.Max(maxY-minY, 1e-6)
		scale := math.Min(mapArea.Width()/spanX, mapArea.Height()/spanY)
		projW, projH := spanX*scale, spanY*scale
		projRect := gfxgo.RectXYWH(mapArea.Min.X+(mapArea.Width()-projW)*0.5, mapArea.Min.Y+(mapArea.Height()-projH)*0.5, projW, projH)
		projGeo := func(lon, lat float64) gfxgo.Point {
			px, py := cxProjectGeoRaw(lon, lat, projType, centerLon)
			return gfxgo.Pt(projRect.Min.X+(px-minX)*scale, projRect.Max.Y-(py-minY)*scale)
		}
		var oceanPB gfxgo.PathBuilder
		oceanPB.AddRect(projRect)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     oceanPB.Build(),
				Fill:     SolidScenePaint(rgb8Color(0xF5, 0xF8, 0xFC)),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xE0, 0xE6, 0xEE)), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		drawGeoPoly := func(reg cxGeoRegion, fillP ScenePaint, st *SceneStroke, eff *SceneEffects) {
			var pb gfxgo.PathBuilder
			for _, ring := range reg.rings {
				for k, pt := range ring {
					p := projGeo(pt[0], pt[1])
					if k == 0 {
						pb.MoveTo(p)
					} else {
						pb.LineTo(p)
					}
				}
				pb.Close()
			}
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
		}
		baseBorder := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.6, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
		if !dataOnly {
			if !useCacheOnlyBase {
				for gi := 0; gi < 23 && gi < len(cxWorldGeoRegions); gi++ {
					if _, ok := matchedBuiltin[gi]; ok {
						continue
					}
					drawGeoPoly(cxWorldGeoRegions[gi], SolidScenePaint(rgb8Color(0xE4, 0xE4, 0xE4)), baseBorder, nil)
				}
			}
			for gi := range cachedRegions {
				if _, ok := matchedCache[gi]; ok {
					continue
				}
				drawGeoPoly(cachedRegions[gi], SolidScenePaint(rgb8Color(0xE4, 0xE4, 0xE4)), baseBorder, nil)
			}
		}
		drawMatched := func(reg cxGeoRegion, ptIdx int) {
			v := 0.0
			if ptIdx < len(dt.vals) {
				v = dt.vals[ptIdx]
			}
			col := resolvePointColor(ptIdx, v)
			fillP := SolidScenePaint(col)
			st := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
			var eff *SceneEffects
			if dp, ok := ser.dataPoints[ptIdx]; ok && dp != nil && dp.hasSP {
				fillP, col, st, eff = cxResolvePointStyle(ser, ptIdx, col, projRect, st, theme, clrMap)
			} else if ser.hasSP {
				eff = dmlEffectsToSceneEffects(ser.spPr.Effects, theme, clrMap, nil)
			}
			drawGeoPoly(reg, fillP, st, eff)
			if ser.hasDataLabels {
				catName := ""
				if ptIdx < len(dt.cats) {
					catName = dt.cats[ptIdx]
				}
				if lbl := cxFormatDataLabel(ser, catName, v, 0, false, numFmt); lbl != "" {
					cp := projGeo(reg.center[0], reg.center[1])
					tc := gfxgo.White
					if colorLuminance(col) >= 0.62 {
						tc = rgb8Color(0x1F, 0x1F, 0x1F)
					}
					cxDrawStyledDataLabel(ser, lbl, cp, cp.X, cp.Y, "ctr", "mid", tc, theme, clrMap, fonts, out)
				}
			}
		}
		builtinOrder := make([]int, 0, len(matchedBuiltin))
		for gi := range matchedBuiltin {
			builtinOrder = append(builtinOrder, gi)
		}
		sort.Ints(builtinOrder)
		for _, gi := range builtinOrder {
			drawMatched(cxWorldGeoRegions[gi], matchedBuiltin[gi])
		}
		cacheOrder := make([]int, 0, len(matchedCache))
		for gi := range matchedCache {
			cacheOrder = append(cacheOrder, gi)
		}
		sort.Ints(cacheOrder)
		for _, gi := range cacheOrder {
			drawMatched(cachedRegions[gi], matchedCache[gi])
		}
	} else {
		cols := int(math.Ceil(math.Sqrt(float64(n))))
		rows := int(math.Ceil(float64(n) / float64(cols)))
		gap := 4.0
		cw := (mapArea.Width() - gap*float64(cols-1)) / float64(cols)
		ch := (mapArea.Height() - gap*float64(rows-1)) / float64(rows)
		for i := 0; i < n; i++ {
			v := 0.0
			if i < len(dt.vals) {
				v = dt.vals[i]
			}
			col := resolvePointColor(i, v)
			r := i / cols
			c := i % cols
			rect := gfxgo.RectXYWH(mapArea.Min.X+float64(c)*(cw+gap), mapArea.Min.Y+float64(r)*(ch+gap), cw, ch)
			defSt := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
			fillP := SolidScenePaint(col)
			st := defSt
			var eff *SceneEffects
			if dp, ok := ser.dataPoints[i]; ok && dp != nil && dp.hasSP {
				fillP, col, st, eff = cxResolvePointStyle(ser, i, col, rect, defSt, theme, clrMap)
			}
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: smartArtRoundRectPath(rect, 3.0), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
			tc := gfxgo.White
			if colorLuminance(col) >= 0.62 {
				tc = rgb8Color(0x1F, 0x1F, 0x1F)
			}
			lbl := strconv.Itoa(i + 1)
			if i < len(dt.cats) && dt.cats[i] != "" {
				lbl = dt.cats[i]
			}
			disp := lbl
			if !isCategorical && i < len(dt.vals) {
				disp = lbl + "\n" + formatChartNumber(v, numFmt)
			}
			chartDrawTextAligned(disp, rect.Center().X, rect.Center().Y, "ctr", "mid", 0, fam, chartDefaultLabelPt, false, false, tc, fonts, out)
		}
	}
	if isCategorical {
		legX := mapArea.Max.X + 8.0
		legY := avail.Min.Y + 12.0
		rowStep := chartDefaultLabelPt*1.5 + 3.0
		maxItems := int(math.Max(1, math.Floor((avail.Height()-20.0)/rowStep)))
		for i := 0; i < n && i < maxItems; i++ {
			col := resolvePointColor(i, 0)
			if dp, ok := ser.dataPoints[i]; ok && dp != nil && dp.hasSP {
				if c, has := chartResolveFillColor(true, dp.spPr, col, theme, clrMap); has {
					col = c
				}
			}
			sw := gfxgo.RectXYWH(legX, legY+float64(i)*rowStep-3.0, 6.0, 6.0)
			var spb gfxgo.PathBuilder
			spb.AddRect(sw)
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: spb.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1}})
			name := strconv.Itoa(i + 1)
			if i < len(dt.cats) && dt.cats[i] != "" {
				name = dt.cats[i]
			}
			name = chartTruncateTextToWidth(name, math.Max(avail.Max.X-legX-12.0, chartDefaultLabelPt), fam, false, false, chartDefaultLabelPt*0.85, fonts)
			chartDrawTextAligned(name, legX+9.0, legY+float64(i)*rowStep, "l", "mid", 0, fam, chartDefaultLabelPt*0.85, false, false, rgb8Color(0x40, 0x40, 0x40), fonts, out)
		}
		return
	}
	barRect := gfxgo.RectXYWH(avail.Max.X-24, avail.Min.Y+14, 10, math.Max(avail.Height()-28, 20))
	var bpb gfxgo.PathBuilder
	bpb.AddRect(barRect)
	stops := []SceneGradientStop{{Offset: 0, Color: minCol}, {Offset: 1, Color: maxCol}}
	if isDiverging {
		stops = []SceneGradientStop{{Offset: 0, Color: minCol}, {Offset: 0.5, Color: midCol}, {Offset: 1, Color: maxCol}}
	}
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     bpb.Build(),
			Fill:     LinearScenePaint(gfxgo.Pt(barRect.Min.X, barRect.Max.Y), gfxgo.Pt(barRect.Min.X, barRect.Min.Y), stops),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
	chartDrawTextAligned(formatChartNumber(dMax, numFmt), barRect.Center().X, barRect.Min.Y-2.0, "ctr", "bot", 0, fam, chartDefaultLabelPt*0.85, false, false, rgb8Color(0x59, 0x59, 0x59), fonts, out)
	if isDiverging {
		chartDrawTextAligned(formatChartNumber((dMin+dMax)*0.5, numFmt), barRect.Min.X-2.0, barRect.Center().Y, "r", "mid", 0, fam, chartDefaultLabelPt*0.8, false, false, rgb8Color(0x59, 0x59, 0x59), fonts, out)
	}
	chartDrawTextAligned(formatChartNumber(dMin, numFmt), barRect.Center().X, barRect.Max.Y+2.0, "ctr", "top", 0, fam, chartDefaultLabelPt*0.85, false, false, rgb8Color(0x59, 0x59, 0x59), fonts, out)
}

// drawCXAxisFrame 消费cx.valAxis与cx.catAxis绘制ChartEx坐标轴、主次网格线、格式化刻度标签与轴标题
// 入参: plotRect 绘图区矩形, ySc Y轴刻度结构, cats 分类标签列表, nCat 分类总数, valAx 扩展数值轴配置, catAx 扩展分类轴配置, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawCXAxisFrame(plotRect gfxgo.Rect, ySc chartAxisScale, cats []string, nCat int, valAx, catAx *cxAxis, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	txtCol := rgb8Color(0x59, 0x59, 0x59)
	valVisible := valAx == nil || !valAx.hidden
	catVisible := catAx == nil || !catAx.hidden
	valFmt := "General"
	if valAx != nil && valAx.numFmt != "" {
		valFmt = valAx.numFmt
	}
	var valTx, catTx chartTextStyle
	if valAx != nil {
		valTx = valAx.txPr
	}
	if catAx != nil {
		catTx = catAx.txPr
	}
	vFam, vSz, vBold, vItalic, vCol, _ := chartResolveTextStyle(chartTextStyle{}, valTx, chartDefaultAxisPt, false, txtCol, theme, clrMap)
	cFam, cSz, cBold, cItalic, cCol, cRot := chartResolveTextStyle(chartTextStyle{}, catTx, chartDefaultAxisPt, false, txtCol, theme, clrMap)
	showMajorGrid := valAx == nil || valAx.hasMajorGrid || (!valAx.hidden && !valAx.hasMinorGrid)
	if showMajorGrid {
		var gridPB gfxgo.PathBuilder
		for _, tv := range ySc.ticks {
			if !isFiniteFloat(tv) {
				continue
			}
			t := mapChartAxisNorm(tv, ySc)
			if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
				continue
			}
			y := plotRect.Max.Y - plotRect.Height()*t
			gridPB.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
			gridPB.LineTo(gfxgo.Pt(plotRect.Max.X, y))
		}
		if gp := gridPB.Build(); !gp.Empty() {
			gSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xE0, 0xE0, 0xE0)), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
			if valAx != nil && valAx.majorGridSP.Stroke.HasLine {
				if st := dmlStrokeToSceneStroke(valAx.majorGridSP.Stroke, plotRect, theme, clrMap, nil); st != nil {
					gSt = st
				}
			}
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: gp, Stroke: gSt, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
	}
	if valAx != nil && valAx.hasMinorGrid && (ySc.minorStep > 0 || (ySc.logBase >= 2 && ySc.min > 0 && ySc.max > ySc.min)) {
		var mpb gfxgo.PathBuilder
		if ySc.logBase >= 2 && ySc.min > 0 && ySc.max > ySc.min {
			base := ySc.logBase
			eStart := math.Floor(math.Log(ySc.min) / math.Log(base))
			eEnd := math.Ceil(math.Log(ySc.max) / math.Log(base))
			subMax := int(math.Round(base))
			for e := eStart; e <= eEnd && e-eStart < 32; e += 1.0 {
				decade := math.Pow(base, e)
				if subMax >= 3 {
					limit := subMax
					if limit > 12 {
						limit = 12
					}
					for m := 2; m < limit; m++ {
						t := mapChartAxisNorm(decade*float64(m), ySc)
						if t <= 1e-6 || t >= 1-1e-6 {
							continue
						}
						y := plotRect.Max.Y - plotRect.Height()*t
						mpb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
						mpb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
					}
				} else {
					t := mapChartAxisNorm(decade*(1.0+(base-1.0)*0.5), ySc)
					if t > 1e-6 && t < 1-1e-6 {
						y := plotRect.Max.Y - plotRect.Height()*t
						mpb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
						mpb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
					}
				}
			}
		} else if isFiniteFloat(ySc.minorStep) && ySc.minorStep > 0 && isFiniteFloat(ySc.min) && isFiniteFloat(ySc.max) {
			stepsF := math.Floor((ySc.max*0.5 - ySc.min*0.5) / (ySc.minorStep * 0.5))
			steps := 0
			if isFiniteFloat(stepsF) && stepsF > 1 {
				if stepsF > 80 {
					steps = 80
				} else {
					steps = int(stepsF)
				}
			}
			halfStep := ySc.minorStep * 0.5
			for i := 1; i < steps; i++ {
				inc := float64(i) * halfStep
				tv := ySc.min + inc + inc
				if !isFiniteFloat(tv) {
					continue
				}
				t := mapChartAxisNorm(tv, ySc)
				if !isFiniteFloat(t) || t <= 1e-6 || t >= 1-1e-6 {
					continue
				}
				y := plotRect.Max.Y - plotRect.Height()*t
				mpb.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
				mpb.LineTo(gfxgo.Pt(plotRect.Max.X, y))
			}
		}
		if mp := mpb.Build(); !mp.Empty() {
			mSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xEE, 0xEE, 0xEE)), Width: 0.35, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
			if valAx.minorGridSP.Stroke.HasLine {
				if st := dmlStrokeToSceneStroke(valAx.minorGridSP.Stroke, plotRect, theme, clrMap, nil); st != nil {
					mSt = st
				}
			}
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: mp, Stroke: mSt, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
	}
	if catAx != nil && catAx.hasMajorGrid && nCat > 0 {
		var vpb gfxgo.PathBuilder
		for i := 0; i <= nCat; i++ {
			x := plotRect.Min.X + plotRect.Width()*float64(i)/float64(nCat)
			vpb.MoveTo(gfxgo.Pt(x, plotRect.Min.Y))
			vpb.LineTo(gfxgo.Pt(x, plotRect.Max.Y))
		}
		if vp := vpb.Build(); !vp.Empty() {
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: vp, Stroke: &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xE0, 0xE0, 0xE0)), Width: 0.45, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
	}
	if valVisible {
		maxValW := 0.0
		for _, tv := range ySc.ticks {
			if !isFiniteFloat(tv) {
				continue
			}
			t := mapChartAxisNorm(tv, ySc)
			if !isFiniteFloat(t) || t < -1e-6 || t > 1+1e-6 {
				continue
			}
			y := plotRect.Max.Y - plotRect.Height()*t
			lbl := formatChartNumber(tv, valFmt)
			if w := chartMeasureLine(fonts, vFam, vBold, vItalic, vSz, lbl); w > maxValW {
				maxValW = w
			}
			chartDrawTextAligned(lbl, plotRect.Min.X-4.0, y, "r", "mid", 0, vFam, vSz, vBold, vItalic, vCol, fonts, out)
		}
		var vAxPB gfxgo.PathBuilder
		vAxPB.MoveTo(gfxgo.Pt(plotRect.Min.X, plotRect.Min.Y))
		vAxPB.LineTo(gfxgo.Pt(plotRect.Min.X, plotRect.Max.Y))
		vSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
		if valAx != nil && valAx.hasSP && valAx.spPr.Stroke.HasLine {
			vSt = dmlStrokeToSceneStroke(valAx.spPr.Stroke, plotRect, theme, clrMap, nil)
		}
		if vSt != nil {
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: vAxPB.Build(), Stroke: vSt, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		if valAx != nil && strings.TrimSpace(valAx.title) != "" {
			tf, tsz, tb, ti, tc, _ := chartResolveTextStyle(chartTextStyle{}, valAx.titleTxPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			chartDrawTextAligned(valAx.title, plotRect.Min.X-maxValW-12.0, plotRect.Center().Y, "ctr", "mid", -90, tf, tsz, tb, ti, tc, fonts, out)
		}
	}
	if catVisible {
		var cAxPB gfxgo.PathBuilder
		cAxPB.MoveTo(gfxgo.Pt(plotRect.Min.X, plotRect.Max.Y))
		cAxPB.LineTo(gfxgo.Pt(plotRect.Max.X, plotRect.Max.Y))
		cSt := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
		if catAx != nil && catAx.hasSP && catAx.spPr.Stroke.HasLine {
			cSt = dmlStrokeToSceneStroke(catAx.spPr.Stroke, plotRect, theme, clrMap, nil)
		}
		if cSt != nil {
			*out = append(*out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: cAxPB.Build(), Stroke: cSt, Matrix: gfxgo.Identity(), Opacity: 1}})
		}
		if nCat > 0 {
			colW := plotRect.Width() / float64(nCat)
			dateFmt := ""
			if catAx != nil && catAx.isDate {
				dateFmt = strings.TrimSpace(catAx.numFmt)
				if dateFmt == "" {
					switch strings.ToLower(strings.TrimSpace(catAx.baseTimeUnit)) {
					case "years":
						dateFmt = "yyyy"
					case "months":
						dateFmt = "yyyy-mm"
					default:
						dateFmt = "yyyy-mm-dd"
					}
				}
			}
			for i := 0; i < nCat; i++ {
				lbl := strconv.Itoa(i + 1)
				if i < len(cats) && cats[i] != "" {
					lbl = cats[i]
				}
				if dateFmt != "" {
					if dv, ok := parseChartDateSerial(lbl, false); ok {
						lbl = formatChartNumberWithDate1904(dv, dateFmt, false)
					}
				}
				lbl = chartTruncateTextToWidth(lbl, math.Max(colW-3.0, cSz), cFam, cBold, cItalic, cSz, fonts)
				chartDrawTextAligned(lbl, plotRect.Min.X+(float64(i)+0.5)*colW, plotRect.Max.Y+4.0, "ctr", "top", cRot, cFam, cSz, cBold, cItalic, cCol, fonts, out)
			}
		}
		if catAx != nil && strings.TrimSpace(catAx.title) != "" {
			tf, tsz, tb, ti, tc, _ := chartResolveTextStyle(chartTextStyle{}, catAx.titleTxPr, chartDefaultAxisPt+0.8, true, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
			chartDrawTextAligned(catAx.title, plotRect.Center().X, plotRect.Max.Y+cSz*1.5+6.0, "ctr", "top", 0, tf, tsz, tb, ti, tc, fonts, out)
		}
	}
}

// chartSurfaceBands 计算曲面图高度值域、色带区间边界及各等高色带颜色（优先消费bandFmts覆写）
// 入参: cs 标准图表空间模型指针, pl 曲面子图结构指针, theme 文档主题数据, clrMap 颜色映射表
// 返回: float64 最小高度值, float64 最大高度值, []float64 区间边界数组, []gfxgo.Color 色带颜色数组
func chartSurfaceBands(cs *chartSpace, pl *chartPlot, theme *themeData, clrMap map[string]string) (float64, float64, []float64, []gfxgo.Color) {
	dMin, dMax := math.Inf(1), math.Inf(-1)
	for _, ser := range pl.series {
		for i, v := range ser.vals {
			if i < len(ser.valValid) && !ser.valValid[i] {
				continue
			}
			if v < dMin {
				dMin = v
			}
			if v > dMax {
				dMax = v
			}
		}
	}
	if math.IsInf(dMin, 1) || math.IsInf(dMax, -1) {
		dMin, dMax = 0, 100
	}
	var valAx *chartAxis
	for _, ax := range cs.axes {
		if ax.kind == "valAx" {
			valAx = ax
			break
		}
	}
	sc := computeNiceAxisScale(dMin, dMax, false, valAx)
	edges := sc.ticks
	if len(edges) < 2 {
		vMin, vMax := sc.min, sc.max
		if vMax <= vMin {
			vMax = vMin + 1
		}
		edges = make([]float64, 6)
		for i := 0; i < 6; i++ {
			edges[i] = vMin + (vMax-vMin)*float64(i)/5.0
		}
	}
	nBands := len(edges) - 1
	if nBands > 8 {
		vMin, vMax := edges[0], edges[len(edges)-1]
		edges = make([]float64, 7)
		for i := 0; i < 7; i++ {
			edges[i] = vMin + (vMax-vMin)*float64(i)/6.0
		}
		nBands = 6
	}
	bandOverride := make(map[int]dmlShapeProps, len(pl.bandFmts))
	for _, bf := range pl.bandFmts {
		if bf.hasSP {
			bandOverride[bf.idx] = bf.spPr
		}
	}
	colors := make([]gfxgo.Color, nBands)
	for i := 0; i < nBands; i++ {
		col := chartPaletteColorStyled(i, cs.colorStyle, theme, clrMap, cs.styleID)
		if sp, ok := bandOverride[i]; ok {
			if c, has := chartResolveFillColor(true, sp, col, theme, clrMap); has {
				col = c
			}
		}
		colors[i] = col
	}
	return edges[0], edges[len(edges)-1], edges, colors
}

// chartSurfaceBandIndex 根据高度数值定位所属的等高色带索引
// 入参: v 高度数值, edges 色带区间边界切片
// 返回: int 色带索引
func chartSurfaceBandIndex(v float64, edges []float64) int {
	nBands := len(edges) - 1
	if nBands <= 1 {
		return 0
	}
	for i := 0; i < nBands; i++ {
		if v <= edges[i+1] || i == nBands-1 {
			return i
		}
	}
	return nBands - 1
}

// renderSurfaceChart 渲染surfaceChart(2D等高线着色曲面图)与surface3DChart(3D正交/透视投影立体曲面图)
// 入参: cs 图表空间模型指针, pl 曲面子图结构指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderSurfaceChart(cs *chartSpace, pl *chartPlot, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer <= 0 || nCat <= 0 {
		return
	}
	hiPts, totalPts := bits.Mul64(uint64(nSer), uint64(nCat))
	nxCells := max(nCat-1, 1)
	nyCells := max(nSer-1, 1)
	hiCells, totalCells := bits.Mul64(uint64(nxCells), uint64(nyCells))
	maxSurf := chartLimitsMaxSurfaceCells(cs.limits)
	if hiPts != 0 || hiCells != 0 || totalPts > maxSurf || totalCells > maxSurf || totalCells > uint64(math.MaxInt) {
		chartLimitsWarnSurface(cs.limits, nSer, nCat)
		return
	}
	cats := chartPlotCategories(pl)
	grid := make([][]float64, nSer)
	for si := 0; si < nSer; si++ {
		row := make([]float64, nCat)
		for ci := 0; ci < nCat; ci++ {
			if ci < len(pl.series[si].vals) && (ci >= len(pl.series[si].valValid) || pl.series[si].valValid[ci]) {
				row[ci] = pl.series[si].vals[ci]
			}
		}
		grid[si] = row
	}
	vMin, vMax, edges, colors := chartSurfaceBands(cs, pl, theme, clrMap)
	if vMax <= vMin {
		vMax = vMin + 1
	}
	var valAx *chartAxis
	for _, ax := range cs.axes {
		if ax.kind == "valAx" {
			valAx = ax
			break
		}
	}
	numFmt := ""
	if valAx != nil {
		numFmt = valAx.numFmt
	}
	fam, axSz, axBold, axItalic, axCol, _ := chartResolveTextStyle(cs.txPr, chartTextStyle{}, chartDefaultAxisPt, false, rgb8Color(0x59, 0x59, 0x59), theme, clrMap)
	workAvail := avail
	if cs.legend == nil && len(colors) > 0 && avail.Width() > 140 {
		legendW := 62.0
		barRect := gfxgo.RectXYWH(avail.Max.X-legendW+6.0, avail.Min.Y+14.0, 10.0, math.Max(avail.Height()-28.0, 24.0))
		segH := barRect.Height() / float64(len(colors))
		for bi := 0; bi < len(colors); bi++ {
			ry := barRect.Max.Y - float64(bi+1)*segH
			var bpb gfxgo.PathBuilder
			bpb.AddRect(gfxgo.RectXYWH(barRect.Min.X, ry, barRect.Width(), segH))
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     bpb.Build(),
					Fill:     SolidScenePaint(colors[bi]),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.4, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			lbl := formatChartNumberWithDate1904(edges[bi], numFmt, cs.date1904) + "-" + formatChartNumberWithDate1904(edges[bi+1], numFmt, cs.date1904)
			chartDrawTextAligned(lbl, barRect.Max.X+3.0, ry+segH*0.5, "l", "mid", 0, fam, axSz*0.85, false, false, axCol, fonts, out)
		}
		workAvail.Max.X -= legendW
	}
	if pl.kind == "surfaceChart" {
		renderSurface2DContour(cs, pl, grid, cats, vMin, vMax, edges, colors, fam, axSz, axBold, axItalic, axCol, theme, clrMap, fonts, workAvail, out)
		return
	}
	renderSurface3DMesh(cs, pl, grid, cats, vMin, vMax, edges, colors, numFmt, fam, axSz, axBold, axItalic, axCol, theme, clrMap, fonts, workAvail, out)
}

// renderSurface2DContour 渲染二维俯视曲面等高线色带图与线框图
// 入参: cs 图表空间模型指针, pl 曲面子图指针, grid 二维高度矩阵, cats 分类标签列表, vMin 最小值, vMax 最大值, edges 色带区间边界, colors 色带颜色列表, fam 字体三槽, axSz 轴字号, axBold 轴加粗, axItalic 轴斜体, axCol 轴颜色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用矩形, out 场景元素输出切片指针
func renderSurface2DContour(cs *chartSpace, pl *chartPlot, grid [][]float64, cats []string, vMin, vMax float64, edges []float64, colors []gfxgo.Color, fam chartFontTriple, axSz float64, axBold, axItalic bool, axCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	nSer := len(grid)
	nCat := len(grid[0])
	leftPad := 42.0
	botPad := 22.0
	topPad := 8.0
	rightPad := 8.0
	plotRect := gfxgo.RectXYWH(
		avail.Min.X+leftPad,
		avail.Min.Y+topPad,
		math.Max(avail.Width()-leftPad-rightPad, 24.0),
		math.Max(avail.Height()-topPad-botPad, 24.0),
	)
	chartDrawRectBox(plotRect, 0, cs.plotHasSP, cs.plotSP, nil, nil, 0, theme, clrMap, out)
	nxCells := max(nCat-1, 1)
	nyCells := max(nSer-1, 1)
	hiCells, totalCells := bits.Mul64(uint64(nxCells), uint64(nyCells))
	maxSurf := chartLimitsMaxSurfaceCells(cs.limits)
	if hiCells != 0 || totalCells > maxSurf || totalCells > uint64(math.MaxInt) {
		chartLimitsWarnSurface(cs.limits, nSer, nCat)
		return
	}
	subDiv := 4
	if totalCells > 4096 {
		subDiv = 1
	} else if totalCells > 64 {
		subDiv = 2
	}
	cellW := plotRect.Width() / float64(nxCells)
	cellH := plotRect.Height() / float64(nyCells)
	sampleVal := func(u, v float64) float64 {
		fx := clamp01(u) * float64(max(nCat-1, 0))
		fy := clamp01(v) * float64(max(nSer-1, 0))
		x0 := int(math.Floor(fx))
		y0 := int(math.Floor(fy))
		x1 := min(x0+1, nCat-1)
		y1 := min(y0+1, nSer-1)
		tx := fx - float64(x0)
		ty := fy - float64(y0)
		v00 := grid[y0][x0]
		v10 := grid[y0][x1]
		v01 := grid[y1][x0]
		v11 := grid[y1][x1]
		return (1-tx)*(1-ty)*v00 + tx*(1-ty)*v10 + (1-tx)*ty*v01 + tx*ty*v11
	}
	var gridPB gfxgo.PathBuilder
	var contourPB gfxgo.PathBuilder
	for sy := 0; sy < nyCells; sy++ {
		for sx := 0; sx < nxCells; sx++ {
			xBase := plotRect.Min.X + float64(sx)*cellW
			yBase := plotRect.Max.Y - float64(sy+1)*cellH
			if !pl.wireframe {
				sw := cellW / float64(subDiv)
				sh := cellH / float64(subDiv)
				for j := 0; j < subDiv; j++ {
					for i := 0; i < subDiv; i++ {
						u := (float64(sx) + (float64(i)+0.5)/float64(subDiv)) / float64(nxCells)
						v := (float64(sy) + (float64(j)+0.5)/float64(subDiv)) / float64(nyCells)
						val := sampleVal(u, v)
						bi := chartSurfaceBandIndex(val, edges)
						rx := xBase + float64(i)*sw
						ry := plotRect.Max.Y - float64(sy)*cellH - float64(j+1)*sh
						var rpb gfxgo.PathBuilder
						rpb.AddRect(gfxgo.RectXYWH(rx, ry, sw+0.35, sh+0.35))
						*out = append(*out, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{Path: rpb.Build(), Fill: SolidScenePaint(colors[bi]), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
						})
					}
				}
			}
			gridPB.MoveTo(gfxgo.Pt(xBase, yBase))
			gridPB.LineTo(gfxgo.Pt(xBase+cellW, yBase))
			gridPB.LineTo(gfxgo.Pt(xBase+cellW, yBase+cellH))
			gridPB.LineTo(gfxgo.Pt(xBase, yBase+cellH))
			gridPB.Close()
			u0, u1 := float64(sx)/float64(nxCells), float64(sx+1)/float64(nxCells)
			v0, v1 := float64(sy)/float64(nyCells), float64(sy+1)/float64(nyCells)
			zBL := sampleVal(u0, v0)
			zBR := sampleVal(u1, v0)
			zTR := sampleVal(u1, v1)
			zTL := sampleVal(u0, v1)
			pBL := gfxgo.Pt(xBase, yBase+cellH)
			pBR := gfxgo.Pt(xBase+cellW, yBase+cellH)
			pTR := gfxgo.Pt(xBase+cellW, yBase)
			pTL := gfxgo.Pt(xBase, yBase)
			for ei := 1; ei < len(edges)-1; ei++ {
				lvl := edges[ei]
				var hits []gfxgo.Point
				interpEdge := func(pa, pb gfxgo.Point, za, zb float64) {
					if (za < lvl && zb >= lvl) || (zb < lvl && za >= lvl) {
						denom := zb - za
						if math.Abs(denom) > 1e-12 {
							t := (lvl - za) / denom
							hits = append(hits, gfxgo.Pt(pa.X+(pb.X-pa.X)*t, pa.Y+(pb.Y-pa.Y)*t))
						}
					}
				}
				interpEdge(pBL, pBR, zBL, zBR)
				interpEdge(pBR, pTR, zBR, zTR)
				interpEdge(pTR, pTL, zTR, zTL)
				interpEdge(pTL, pBL, zTL, zBL)
				if len(hits) >= 2 {
					if pl.wireframe {
						var lpb gfxgo.PathBuilder
						lpb.MoveTo(hits[0])
						lpb.LineTo(hits[1])
						if len(hits) >= 4 {
							lpb.MoveTo(hits[2])
							lpb.LineTo(hits[3])
						}
						*out = append(*out, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{
								Path:    lpb.Build(),
								Stroke:  &SceneStroke{Paint: SolidScenePaint(colors[min(ei, len(colors)-1)]), Width: 1.1, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
								Matrix:  gfxgo.Identity(),
								Opacity: 1,
							},
						})
					} else {
						contourPB.MoveTo(hits[0])
						contourPB.LineTo(hits[1])
						if len(hits) >= 4 {
							contourPB.MoveTo(hits[2])
							contourPB.LineTo(hits[3])
						}
					}
				}
			}
		}
	}
	if gp := gridPB.Build(); !gp.Empty() {
		col := rgb8Color(0xD0, 0xD0, 0xD0)
		w := 0.4
		if pl.wireframe {
			col = rgb8Color(0x90, 0x90, 0x90)
			w = 0.65
		}
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    gp,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(col), Width: w, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 0.75,
			},
		})
	}
	if cp := contourPB.Build(); !cp.Empty() {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    cp,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x30, 0x30, 0x30)), Width: 0.7, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 0.72,
			},
		})
	}
	var borderPB gfxgo.PathBuilder
	borderPB.AddRect(plotRect)
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    borderPB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	for ci := 0; ci < nCat; ci++ {
		lbl := strconv.Itoa(ci + 1)
		if ci < len(cats) && cats[ci] != "" {
			lbl = cats[ci]
		}
		x := plotRect.Min.X + plotRect.Width()*0.5
		if nCat > 1 {
			x = plotRect.Min.X + plotRect.Width()*float64(ci)/float64(nCat-1)
		}
		chartDrawTextAligned(lbl, x, plotRect.Max.Y+4.0, "ctr", "top", 0, fam, axSz, axBold, axItalic, axCol, fonts, out)
	}
	for si := 0; si < nSer; si++ {
		lbl := pl.series[si].name
		if lbl == "" {
			lbl = fmt.Sprintf("S%d", si+1)
		}
		y := plotRect.Center().Y
		if nSer > 1 {
			y = plotRect.Max.Y - plotRect.Height()*float64(si)/float64(nSer-1)
		}
		chartDrawTextAligned(lbl, plotRect.Min.X-4.0, y, "r", "mid", 0, fam, axSz, axBold, axItalic, axCol, fonts, out)
	}
}

// renderSurface3DMesh 渲染三维立体曲面图（支持正交与透视投影、三墙网格、法向光照着色及线框模式）
// 入参: cs 图表空间模型指针, pl 曲面子图指针, grid 二维高度矩阵, cats 分类标签列表, vMin 最小值, vMax 最大值, edges 色带区间边界, colors 色带颜色列表, numFmt 数值格式, fam 字体三槽, axSz 轴字号, axBold 轴加粗, axItalic 轴斜体, axCol 轴颜色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用矩形, out 场景元素输出切片指针
func renderSurface3DMesh(cs *chartSpace, pl *chartPlot, grid [][]float64, cats []string, vMin, vMax float64, edges []float64, colors []gfxgo.Color, numFmt string, fam chartFontTriple, axSz float64, axBold, axItalic bool, axCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	nSer := len(grid)
	nCat := len(grid[0])
	rotXDeg := 18.0
	rotYDeg := 24.0
	persp := 0.0
	hRatio := 1.0
	dRatio := 1.0
	if cs.view3D != nil {
		if cs.view3D.hasRotX {
			rotXDeg = float64(cs.view3D.rotX)
		}
		if cs.view3D.hasRotY {
			rotYDeg = float64(cs.view3D.rotY)
		}
		if cs.view3D.hPercent > 0 {
			hRatio = clamp01(float64(cs.view3D.hPercent)/200.0)*1.6 + 0.3
		}
		if cs.view3D.depthPercent > 0 {
			dRatio = clamp01(float64(cs.view3D.depthPercent)/200.0)*1.5 + 0.35
		}
		if (!cs.view3D.hasRAngAx || !cs.view3D.rightAngleAx) && cs.view3D.perspective > 0 {
			persp = math.Min(float64(cs.view3D.perspective), 100.0) / 100.0
		}
	}
	rx := rotXDeg * math.Pi / 180.0
	ry := rotYDeg * math.Pi / 180.0
	sinX, cosX := math.Sin(rx), math.Cos(rx)
	sinY, cosY := math.Sin(ry), math.Cos(ry)
	projRaw := func(nx, ny, nz float64) (float64, float64, float64) {
		x := nx - 0.5
		y := (ny - 0.5) * hRatio
		z := (nz - 0.5) * dRatio
		x1 := x*cosY + z*sinY
		z1 := -x*sinY + z*cosY
		y2 := y*cosX + z1*sinX
		z2 := -y*sinX + z1*cosX
		scale := 1.0
		if persp > 0.01 {
			camDist := 3.6 - persp*1.4
			if camDist+z2 > 0.4 {
				scale = camDist / (camDist + z2)
			}
		}
		return x1 * scale, -y2 * scale, z2
	}
	minPX, maxPX := math.Inf(1), math.Inf(-1)
	minPY, maxPY := math.Inf(1), math.Inf(-1)
	for _, cx := range []float64{0, 1} {
		for _, cy := range []float64{0, 1} {
			for _, cz := range []float64{0, 1} {
				px, py, _ := projRaw(cx, cy, cz)
				minPX = math.Min(minPX, px)
				maxPX = math.Max(maxPX, px)
				minPY = math.Min(minPY, py)
				maxPY = math.Max(maxPY, py)
			}
		}
	}
	padL, padR, padT, padB := 34.0, 26.0, 10.0, 22.0
	fitW := math.Max(avail.Width()-padL-padR, 24.0)
	fitH := math.Max(avail.Height()-padT-padB, 24.0)
	spanPX := math.Max(maxPX-minPX, 1e-6)
	spanPY := math.Max(maxPY-minPY, 1e-6)
	fitScale := math.Min(fitW/spanPX, fitH/spanPY)
	origX := avail.Min.X + padL + (fitW-spanPX*fitScale)*0.5 - minPX*fitScale
	origY := avail.Min.Y + padT + (fitH-spanPY*fitScale)*0.5 - minPY*fitScale
	project := func(nx, ny, nz float64) (gfxgo.Point, float64) {
		px, py, pz := projRaw(nx, ny, nz)
		return gfxgo.Pt(origX+px*fitScale, origY+py*fitScale), pz
	}
	drawWallQuad := func(p0, p1, p2, p3 gfxgo.Point, fillCol gfxgo.Color) {
		var pb gfxgo.PathBuilder
		pb.MoveTo(p0)
		pb.LineTo(p1)
		pb.LineTo(p2)
		pb.LineTo(p3)
		pb.Close()
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     pb.Build(),
				Fill:     SolidScenePaint(fillCol),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xC8, 0xC8, 0xC8)), Width: 0.6, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	surfProj := chart3DProjector{
		sinX:     sinX,
		cosX:     cosX,
		sinY:     sinY,
		cosY:     cosY,
		persp:    persp,
		hRatio:   hRatio,
		dRatio:   dRatio,
		fitScale: fitScale,
		origX:    origX,
		origY:    origY,
	}
	sideX, frontX, _, backZ, frontZ, _ := surfProj.wallSides()
	fl00, _ := project(sideX, 0, frontZ)
	fl10, _ := project(frontX, 0, frontZ)
	fl11, _ := project(frontX, 0, backZ)
	fl01, _ := project(sideX, 0, backZ)
	sd10, _ := project(sideX, 1, frontZ)
	sd11, _ := project(sideX, 1, backZ)
	bk11, _ := project(frontX, 1, backZ)
	valLblAlign, valLblOff := "r", -4.0
	if fl00.X > fl10.X {
		valLblAlign, valLblOff = "l", 4.0
	}
	if cs.floor != nil || cs.sideWall != nil || cs.backWall != nil {
		surfProj.drawWalls(cs, chartAxisScale{min: vMin, max: vMax, ticks: edges}, theme, clrMap, out)
		for _, tv := range edges {
			ny := clamp01((tv - vMin) / (vMax - vMin))
			pL0, _ := project(sideX, ny, frontZ)
			chartDrawTextAligned(formatChartNumberWithDate1904(tv, numFmt, cs.date1904), pL0.X+valLblOff, pL0.Y, valLblAlign, "mid", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
		}
	} else {
		drawWallQuad(fl00, fl10, fl11, fl01, rgb8Color(0xF5, 0xF5, 0xF5))
		drawWallQuad(fl01, fl11, bk11, sd11, rgb8Color(0xFA, 0xFA, 0xFA))
		drawWallQuad(fl00, fl01, sd11, sd10, rgb8Color(0xF0, 0xF0, 0xF0))
		var wallGridPB gfxgo.PathBuilder
		for _, tv := range edges {
			ny := clamp01((tv - vMin) / (vMax - vMin))
			pL0, _ := project(sideX, ny, frontZ)
			pL1, _ := project(sideX, ny, backZ)
			pR1, _ := project(frontX, ny, backZ)
			wallGridPB.MoveTo(pL0)
			wallGridPB.LineTo(pL1)
			wallGridPB.LineTo(pR1)
			chartDrawTextAligned(formatChartNumberWithDate1904(tv, numFmt, cs.date1904), pL0.X+valLblOff, pL0.Y, valLblAlign, "mid", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
		}
		if wgp := wallGridPB.Build(); !wgp.Empty() {
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    wgp,
					Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xD9, 0xD9, 0xD9)), Width: 0.45, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
		}
	}
	type surfQuad struct {
		pts   [4]gfxgo.Point
		depth float64
		col   gfxgo.Color
	}
	nxCells := max(nCat-1, 1)
	nyCells := max(nSer-1, 1)
	hiCells, totalCells := bits.Mul64(uint64(nxCells), uint64(nyCells))
	maxSurf := chartLimitsMaxSurfaceCells(cs.limits)
	if hiCells != 0 || totalCells > maxSurf || totalCells > uint64(math.MaxInt) {
		chartLimitsWarnSurface(cs.limits, nSer, nCat)
		return
	}
	quads := make([]surfQuad, 0, int(totalCells))
	for sy := 0; sy < nyCells; sy++ {
		for sx := 0; sx < nxCells; sx++ {
			c0 := min(sx, nCat-1)
			c1 := min(sx+1, nCat-1)
			r0 := min(sy, nSer-1)
			r1 := min(sy+1, nSer-1)
			u0, u1 := float64(sx)/float64(nxCells), float64(sx+1)/float64(nxCells)
			w0, w1 := float64(sy)/float64(nyCells), float64(sy+1)/float64(nyCells)
			h00 := clamp01((grid[r0][c0] - vMin) / (vMax - vMin))
			h10 := clamp01((grid[r0][c1] - vMin) / (vMax - vMin))
			h11 := clamp01((grid[r1][c1] - vMin) / (vMax - vMin))
			h01 := clamp01((grid[r1][c0] - vMin) / (vMax - vMin))
			p00, d00 := project(u0, h00, w0)
			p10, d10 := project(u1, h10, w0)
			p11, d11 := project(u1, h11, w1)
			p01, d01 := project(u0, h01, w1)
			avgVal := (grid[r0][c0] + grid[r0][c1] + grid[r1][c1] + grid[r1][c0]) * 0.25
			bi := chartSurfaceBandIndex(avgVal, edges)
			col := colors[bi]
			slopeX := (h10 + h11 - h00 - h01) * 0.5
			slopeZ := (h01 + h11 - h00 - h10) * 0.5
			shade := clamp01(0.86 + (-slopeX*0.28 + slopeZ*0.18))
			if shade < 0.72 {
				col = adjustColorForGeomFillMode(col, "darkenLess")
			} else if shade > 0.96 {
				col = adjustColorForGeomFillMode(col, "lightenLess")
			}
			quads = append(quads, surfQuad{
				pts:   [4]gfxgo.Point{p00, p10, p11, p01},
				depth: (d00 + d10 + d11 + d01) * 0.25,
				col:   col,
			})
		}
	}
	sort.SliceStable(quads, func(i, j int) bool { return quads[i].depth > quads[j].depth })
	for _, q := range quads {
		var pb gfxgo.PathBuilder
		pb.MoveTo(q.pts[0])
		pb.LineTo(q.pts[1])
		pb.LineTo(q.pts[2])
		pb.LineTo(q.pts[3])
		pb.Close()
		var fillP ScenePaint
		strokeCol := adjustColorForGeomFillMode(q.col, "darkenLess")
		strokeW := 0.55
		if !pl.wireframe {
			fillP = SolidScenePaint(q.col)
		} else {
			strokeCol = q.col
			strokeW = 0.95
		}
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     pb.Build(),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(strokeCol), Width: strokeW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	for ci := 0; ci < nCat; ci++ {
		lbl := strconv.Itoa(ci + 1)
		if ci < len(cats) && cats[ci] != "" {
			lbl = cats[ci]
		}
		u := 0.5
		if nCat > 1 {
			u = float64(ci) / float64(nCat-1)
		}
		p, _ := project(u, 0, frontZ)
		chartDrawTextAligned(lbl, p.X, p.Y+5.0, "ctr", "top", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
	}
	serLblAlign, serLblOff := "l", 5.0
	if fl10.X < fl00.X {
		serLblAlign, serLblOff = "r", -5.0
	}
	for si := 0; si < nSer; si++ {
		lbl := pl.series[si].name
		if lbl == "" {
			lbl = fmt.Sprintf("S%d", si+1)
		}
		w := 0.5
		if nSer > 1 {
			w = float64(si) / float64(nSer-1)
		}
		p, _ := project(frontX, 0, w)
		chartDrawTextAligned(lbl, p.X+serLblOff, p.Y+2.0, serLblAlign, "mid", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
	}
}

// projectRaw 将[0,1]^3归一化三维坐标旋转并按perspective投影到归一化平面坐标与深度
// 入参: nx 归一化X坐标, ny 归一化Y坐标(向上为正), nz 归一化Z深度(向后为正)
// 返回: float64 平面横坐标, float64 平面纵坐标, float64 深度值
func (p chart3DProjector) projectRaw(nx, ny, nz float64) (float64, float64, float64) {
	x := nx - 0.5
	y := (ny - 0.5) * p.hRatio
	z := (nz - 0.5) * p.dRatio
	x1 := x*p.cosY + z*p.sinY
	z1 := -x*p.sinY + z*p.cosY
	y2 := y*p.cosX + z1*p.sinX
	z2 := -y*p.sinX + z1*p.cosX
	scale := 1.0
	if p.persp > 0.01 {
		camDist := 3.6 - p.persp*1.4
		if camDist+z2 > 0.4 {
			scale = camDist / (camDist + z2)
		}
	}
	return x1 * scale, -y2 * scale, z2
}

// project 将[0,1]^3归一化三维坐标投影到页面二维屏幕坐标及深度值
// 入参: nx 归一化X坐标, ny 归一化Y坐标, nz 归一化Z深度
// 返回: gfxgo.Point 页面二维坐标, float64 视角深度值
func (p chart3DProjector) project(nx, ny, nz float64) (gfxgo.Point, float64) {
	px, py, pz := p.projectRaw(nx, ny, nz)
	return gfxgo.Pt(p.origX+px*p.fitScale, p.origY+py*p.fitScale), pz
}

// wallSides 根据当前三维旋转视角深度动态确定远离观察者的侧墙与背墙平面坐标及厚度外扩方向
// 返回: float64 侧墙X坐标, float64 前景侧X坐标, float64 侧墙外扩符号, float64 背墙Z坐标, float64 前景Z坐标, float64 背墙外扩符号
func (p chart3DProjector) wallSides() (float64, float64, float64, float64, float64, float64) {
	_, _, dX0 := p.projectRaw(0, 0.5, 0.5)
	_, _, dX1 := p.projectRaw(1, 0.5, 0.5)
	sideX, frontX, sideOut := 0.0, 1.0, -1.0
	if dX1 > dX0+1e-9 || (math.Abs(dX1-dX0) <= 1e-9 && p.sinY < 0) {
		sideX, frontX, sideOut = 1.0, 0.0, 1.0
	}
	_, _, dZ0 := p.projectRaw(0.5, 0.5, 0)
	_, _, dZ1 := p.projectRaw(0.5, 0.5, 1)
	backZ, frontZ, backOut := 1.0, 0.0, 1.0
	if dZ0 > dZ1+1e-9 || (math.Abs(dZ0-dZ1) <= 1e-9 && p.cosY < 0) {
		backZ, frontZ, backOut = 0.0, 1.0, -1.0
	}
	return sideX, frontX, sideOut, backZ, frontZ, backOut
}

// drawWalls 按floor、sideWall与backWall的真实厚度与填充描边样式绘制三维墙体与垂直数值轴网格线
// 入参: cs 图表空间模型指针, ySc Y轴刻度结构, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func (p chart3DProjector) drawWalls(cs *chartSpace, ySc chartAxisScale, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	p.drawWallsForAxis(cs, ySc, false, theme, clrMap, out)
}

// drawWallsForAxis 按floor、sideWall与backWall的真实厚度与填充描边样式绘制三维墙体并按数值轴方向绘制网格线
// 入参: cs 图表空间模型指针, valSc 数值轴刻度结构, horizVal 数值轴是否为水平X方向(用于水平3D条形图), theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func (p chart3DProjector) drawWallsForAxis(cs *chartSpace, valSc chartAxisScale, horizVal bool, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	if theme == nil {
		theme = builtinDefaultTheme
	}
	resolveSurface := func(sf *chartSurface, defFill gfxgo.Color) (ScenePaint, gfxgo.Color, bool, *SceneStroke, float64) {
		defStroke := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xC8, 0xC8, 0xC8)), Width: 0.55, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
		if sf == nil {
			return SolidScenePaint(defFill), defFill, true, defStroke, 0
		}
		th := 0.0
		if sf.thickness > 0 {
			th = clamp01(float64(sf.thickness)/100.0)*0.18 + 0.02
		}
		fillCol, hasFill := chartResolveFillColor(sf.hasSP, sf.spPr, defFill, theme, clrMap)
		fillP := SolidScenePaint(fillCol)
		st := defStroke
		if sf.hasSP {
			if sf.spPr.Stroke.HasLine {
				st = chartResolveStroke(true, sf.spPr, rgb8Color(0xC8, 0xC8, 0xC8), 0.55, theme, clrMap)
			}
		}
		return fillP, fillCol, hasFill, st, th
	}
	emitQuad := func(p0, p1, p2, p3 gfxgo.Point, hasFill bool, fillP ScenePaint, sp *dmlShapeProps, st *SceneStroke) {
		var pb gfxgo.PathBuilder
		pb.MoveTo(p0)
		pb.LineTo(p1)
		pb.LineTo(p2)
		pb.LineTo(p3)
		pb.Close()
		gp := pb.Build()
		var fp ScenePaint
		if hasFill {
			fp = fillP
			if sp != nil && (sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad || sp.Fill.Kind == dmlFillPattern) {
				fp = dmlFillToScenePaint(sp.Fill, gp.Bounds(), theme, clrMap, nil)
			}
		}
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     gp,
				Fill:     fp,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
	}
	var floorSF, sideSF, backSF *chartSurface
	if cs != nil {
		floorSF = cs.floor
		sideSF = cs.sideWall
		backSF = cs.backWall
	}
	sideX, frontX, sideOut, backZ, frontZ, backOut := p.wallSides()
	fl00, _ := p.project(sideX, 0, frontZ)
	fl10, _ := p.project(frontX, 0, frontZ)
	fl11, _ := p.project(frontX, 0, backZ)
	fl01, _ := p.project(sideX, 0, backZ)
	sd10, _ := p.project(sideX, 1, frontZ)
	sd11, _ := p.project(sideX, 1, backZ)
	bk11, _ := p.project(frontX, 1, backZ)
	backFP, backCol, backHasFill, backSt, backTh := resolveSurface(backSF, rgb8Color(0xFA, 0xFA, 0xFA))
	var backSP *dmlShapeProps
	if backSF != nil && backSF.hasSP {
		backSP = &backSF.spPr
	}
	if backTh > 0 && backHasFill {
		bt01, _ := p.project(sideX, 1, backZ+backOut*backTh)
		bt11, _ := p.project(frontX, 1, backZ+backOut*backTh)
		bt10, _ := p.project(frontX, 0, backZ+backOut*backTh)
		topShade := SolidScenePaint(adjustColorForGeomFillMode(backCol, "lightenLess"))
		sideShade := SolidScenePaint(adjustColorForGeomFillMode(backCol, "darkenLess"))
		emitQuad(sd11, bk11, bt11, bt01, true, topShade, nil, backSt)
		emitQuad(fl11, bt10, bt11, bk11, true, sideShade, nil, backSt)
	}
	emitQuad(fl01, fl11, bk11, sd11, backHasFill, backFP, backSP, backSt)
	sideFP, sideCol, sideHasFill, sideSt, sideTh := resolveSurface(sideSF, rgb8Color(0xEE, 0xEE, 0xEE))
	var sideSP *dmlShapeProps
	if sideSF != nil && sideSF.hasSP {
		sideSP = &sideSF.spPr
	}
	if sideTh > 0 && sideHasFill {
		st00, _ := p.project(sideX+sideOut*sideTh, 0, frontZ)
		st10, _ := p.project(sideX+sideOut*sideTh, 1, frontZ)
		st11, _ := p.project(sideX+sideOut*sideTh, 1, backZ)
		topShade := SolidScenePaint(adjustColorForGeomFillMode(sideCol, "lightenLess"))
		frontShade := SolidScenePaint(adjustColorForGeomFillMode(sideCol, "darkenLess"))
		emitQuad(st10, sd10, sd11, st11, true, topShade, nil, sideSt)
		emitQuad(st00, fl00, sd10, st10, true, frontShade, nil, sideSt)
	}
	emitQuad(fl00, fl01, sd11, sd10, sideHasFill, sideFP, sideSP, sideSt)
	floorFP, floorCol, floorHasFill, floorSt, floorTh := resolveSurface(floorSF, rgb8Color(0xF3, 0xF3, 0xF3))
	var floorSP *dmlShapeProps
	if floorSF != nil && floorSF.hasSP {
		floorSP = &floorSF.spPr
	}
	if floorTh > 0 && floorHasFill {
		fb00, _ := p.project(sideX, -floorTh, frontZ)
		fb10, _ := p.project(frontX, -floorTh, frontZ)
		fb11, _ := p.project(frontX, -floorTh, backZ)
		frontShade := SolidScenePaint(adjustColorForGeomFillMode(floorCol, "darkenLess"))
		sideShade := SolidScenePaint(adjustColorForGeomFillMode(floorCol, "darken"))
		emitQuad(fl00, fl10, fb10, fb00, true, frontShade, nil, floorSt)
		emitQuad(fl10, fl11, fb11, fb10, true, sideShade, nil, floorSt)
	}
	emitQuad(fl00, fl10, fl11, fl01, floorHasFill, floorFP, floorSP, floorSt)
	var gpb gfxgo.PathBuilder
	for _, tv := range valSc.ticks {
		if !isFiniteFloat(tv) {
			continue
		}
		t := clamp01(mapChartAxisNorm(tv, valSc))
		if !isFiniteFloat(t) {
			continue
		}
		if horizVal {
			q0, _ := p.project(t, 0, frontZ)
			q1, _ := p.project(t, 0, backZ)
			q2, _ := p.project(t, 1, backZ)
			gpb.MoveTo(q0)
			gpb.LineTo(q1)
			gpb.LineTo(q2)
		} else {
			q0, _ := p.project(sideX, t, frontZ)
			q1, _ := p.project(sideX, t, backZ)
			q2, _ := p.project(frontX, t, backZ)
			gpb.MoveTo(q0)
			gpb.LineTo(q1)
			gpb.LineTo(q2)
		}
	}
	if gp := gpb.Build(); !gp.Empty() {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    gp,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xDC, 0xDC, 0xDC)), Width: 0.45, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
}
