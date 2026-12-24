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
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
)

// ChartBar 等常量定义DOCX/XLSX/PPTX三格式通用的原生DrawingML与ChartEx图表类型
const (
	// ChartBar 表示纵向柱形图
	ChartBar ChartType = "bar"
	// ChartBarHorizontal 表示横向条形图
	ChartBarHorizontal ChartType = "barHorizontal"
	// ChartBar3D 表示三维柱形图
	ChartBar3D ChartType = "bar3D"
	// ChartBar3DHorizontal 表示三维横向条形图
	ChartBar3DHorizontal ChartType = "bar3DHorizontal"
	// ChartLine 表示折线图
	ChartLine ChartType = "line"
	// ChartLine3D 表示三维折线图
	ChartLine3D ChartType = "line3D"
	// ChartArea 表示面积图
	ChartArea ChartType = "area"
	// ChartArea3D 表示三维面积图
	ChartArea3D ChartType = "area3D"
	// ChartPie 表示饼图
	ChartPie ChartType = "pie"
	// ChartPie3D 表示三维饼图
	ChartPie3D ChartType = "pie3D"
	// ChartDoughnut 表示环形图
	ChartDoughnut ChartType = "doughnut"
	// ChartOfPie 表示复合饼图或复合条饼图
	ChartOfPie ChartType = "ofPie"
	// ChartScatter 表示散点图
	ChartScatter ChartType = "scatter"
	// ChartBubble 表示气泡图
	ChartBubble ChartType = "bubble"
	// ChartRadar 表示雷达图
	ChartRadar ChartType = "radar"
	// ChartStock 表示股价图
	ChartStock ChartType = "stock"
	// ChartSurface 表示二维曲面等高线图
	ChartSurface ChartType = "surface"
	// ChartSurface3D 表示三维曲面图
	ChartSurface3D ChartType = "surface3D"
	// ChartCombo 表示多图表类型组合图
	ChartCombo ChartType = "combo"
	// ChartWaterfall 表示ChartEx瀑布图
	ChartWaterfall ChartType = "waterfall"
	// ChartFunnel 表示ChartEx漏斗图
	ChartFunnel ChartType = "funnel"
	// ChartBoxWhisker 表示ChartEx箱形图
	ChartBoxWhisker ChartType = "boxWhisker"
	// ChartHistogram 表示ChartEx直方图
	ChartHistogram ChartType = "histogram"
	// ChartTreemap 表示ChartEx树状图
	ChartTreemap ChartType = "treemap"
	// ChartSunburst 表示ChartEx旭日图
	ChartSunburst ChartType = "sunburst"
	// ChartRegionMap 表示ChartEx区域地图
	ChartRegionMap ChartType = "regionMap"
)

// DrawingML与ChartEx图表部件内容类型、命名空间、坐标轴基准ID及默认样式常量
const (
	chartContentType                 = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
	chartExContentType               = "application/vnd.ms-office.chartex+xml"
	chartStyleContentType            = "application/vnd.ms-office.chartstyle+xml"
	chartColorStyleContentType       = "application/vnd.ms-office.chartcolorstyle+xml"
	chartEmbeddedWorkbookCT          = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
	chartRelTypeStyle                = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
	chartRelTypeColorStyle           = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
	chartRelTypePackage              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
	chartNSChart                     = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	chartExNS                        = "http://schemas.microsoft.com/office/drawing/2014/chartex"
	chartNSDrawing                   = "http://schemas.openxmlformats.org/drawingml/2006/main"
	chartNSRels                      = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	chartPrimaryCatAxID        int64 = 1001
	chartPrimaryValAxID        int64 = 1002
	chartSecondCatAxID         int64 = 1003
	chartSecondValAxID         int64 = 1004
	chartPrimarySerAxID        int64 = 1005
	chartExDefaultStyleXML           = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" id="395">` +
		`<cs:axisTitle><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1000"/></cs:axisTitle>` +
		`<cs:categoryAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:categoryAxis>` +
		`<cs:chartArea mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln></cs:spPr><cs:defRPr sz="1000"/></cs:chartArea>` +
		`<cs:dataLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:dataLabel>` +
		`<cs:dataLabelCallout><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="dk1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:dataLabelCallout>` +
		`<cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"><a:schemeClr val="phClr"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></cs:spPr></cs:dataPoint>` +
		`<cs:dataPoint3D><cs:lnRef idx="0"/><cs:fillRef idx="0"><a:schemeClr val="phClr"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></cs:spPr></cs:dataPoint3D>` +
		`<cs:dataPointLine><cs:lnRef idx="0"><a:schemeClr val="phClr"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln></cs:spPr></cs:dataPointLine>` +
		`<cs:dataPointMarker><cs:lnRef idx="0"><a:schemeClr val="phClr"/></cs:lnRef><cs:fillRef idx="0"><a:schemeClr val="phClr"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPointMarker>` +
		`<cs:dataPointWireframe><cs:lnRef idx="0"><a:schemeClr val="phClr"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPointWireframe>` +
		`<cs:dataTable><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:dataTable>` +
		`<cs:downBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:downBar>` +
		`<cs:dropLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dropLine>` +
		`<cs:errorBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:errorBar>` +
		`<cs:floor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:floor>` +
		`<cs:gridlineMajor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln></cs:spPr></cs:gridlineMajor>` +
		`<cs:gridlineMinor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:gridlineMinor>` +
		`<cs:hiLoLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:hiLoLine>` +
		`<cs:leaderLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:leaderLine>` +
		`<cs:legend><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:legend>` +
		`<cs:plotArea mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:plotArea>` +
		`<cs:plotArea3D mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:plotArea3D>` +
		`<cs:seriesAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:seriesAxis>` +
		`<cs:seriesLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:seriesLine>` +
		`<cs:title><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1400" b="0"/></cs:title>` +
		`<cs:trendline><cs:lnRef idx="0"><a:schemeClr val="phClr"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:trendline>` +
		`<cs:trendlineLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:trendlineLabel>` +
		`<cs:upBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:upBar>` +
		`<cs:valueAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="900"/></cs:valueAxis>` +
		`<cs:wall><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:wall>` +
		`</cs:chartStyle>`
	chartExDefaultColorStyleXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10">` +
		`<a:schemeClr val="accent1"/><a:schemeClr val="accent2"/><a:schemeClr val="accent3"/><a:schemeClr val="accent4"/><a:schemeClr val="accent5"/><a:schemeClr val="accent6"/>` +
		`<cs:variation/><cs:variation><a:lumMod val="60000"/></cs:variation><cs:variation><a:lumMod val="80000"/><a:lumOff val="20000"/></cs:variation><cs:variation><a:lumMod val="80000"/></cs:variation>` +
		`<cs:variation><a:lumMod val="60000"/><a:lumOff val="40000"/></cs:variation><cs:variation><a:lumMod val="50000"/></cs:variation><cs:variation><a:lumMod val="70000"/><a:lumOff val="30000"/></cs:variation>` +
		`<cs:variation><a:lumMod val="70000"/></cs:variation><cs:variation><a:lumMod val="50000"/><a:lumOff val="50000"/></cs:variation></cs:colorStyle>`
)

// ChartType 定义DOCX/XLSX/PPTX三格式通用的原生图表类型枚举
type ChartType string

// ChartManualLayout 表示绘图区、标题或图例的归一化手动布局矩形
// X与Y为相对图表左上角的归一化偏移比例，W与H为归一化宽高比例
type ChartManualLayout struct {
	X float64
	Y float64
	W float64
	H float64
}

// ChartView3D 表示三维图表的旋转视角、透视与正交轴配置
// RotX范围为-90至90度，RotY范围为0至359度，Perspective范围为0至240，DepthPercent为20至2000，HPercent为5至500
type ChartView3D struct {
	RotX         int
	RotY         int
	Perspective  int
	DepthPercent int
	HPercent     int
	RightAngleAx *bool
}

// ChartUpDownBars 表示折线图的涨跌柱间隙宽度与涨跌柱填充描边样式
// GapWidth表示分类间隙宽度百分比(1至500)，缺省采用150
type ChartUpDownBars struct {
	GapWidth   int
	UpFill     *ScenePaint
	UpStroke   *SceneStroke
	DownFill   *ScenePaint
	DownStroke *SceneStroke
}

// ChartErrorBars 表示数据系列的误差线方向、正负模式、取值方式与描边样式
// Dir取"x"/"y"，BarType取"both"/"plus"/"minus"，ValType取"cust"/"fixedVal"/"percentage"/"stdDev"/"stdErr"
type ChartErrorBars struct {
	Dir          string
	BarType      string
	ValType      string
	Val          float64
	NoEndCap     bool
	Plus         []float64
	Minus        []float64
	PlusFormula  string
	MinusFormula string
	Stroke       *SceneStroke
}

// ChartDataPoint 表示单个数据点的独立填充、描边、负值反转、标记符号与饼图扇区分离度覆写
// Index为从0开始的数据点序号，Explosion表示扇区向外分离百分比
type ChartDataPoint struct {
	Index            int
	Explosion        int
	InvertIfNegative bool
	InvertFill       *ScenePaint
	Marker           string
	MarkerSize       float64
	MarkerFill       *ScenePaint
	MarkerStroke     *SceneStroke
	Fill             *ScenePaint
	Stroke           *SceneStroke
}

// ChartTrendline 表示数据系列的趋势线拟合模型、多项式阶数、移动平均周期、外推长度、强制截距与公式显示选项
// Type支持"linear"/"exp"/"log"/"poly"/"power"/"movingAvg"，Order范围2至6，Period最小为2
type ChartTrendline struct {
	Type      string
	Order     int
	Period    int
	Forward   float64
	Backward  float64
	Intercept *float64
	DispEq    bool
	DispRSqr  bool
	Stroke    *SceneStroke
}

// ChartLegend 表示图表图例方位、叠加模式与可选手动定位配置
// Position支持"t"/"b"/"l"/"r"/"tr"/"none"，缺省回退底部"b"
type ChartLegend struct {
	Position     string
	Overlay      bool
	ManualLayout *ChartManualLayout
}

// ChartAxis 表示分类轴、日期轴、主次数值轴或深度轴的刻度、格式、对数底数、显示单位与网格线配置
// Crosses支持"autoZero"/"min"/"max"，日期轴BaseTimeUnit支持"days"/"months"/"years"
type ChartAxis struct {
	Title                 string
	Hidden                bool
	Min                   *float64
	Max                   *float64
	MajorUnit             *float64
	NumFmt                string
	LogBase               float64
	Reverse               bool
	ShowMajorGridlines    *bool
	ShowMinorGridlines    bool
	Crosses               string
	CrossesAt             *float64
	MajorTickMark         string
	MinorTickMark         string
	TickLabelPos          string
	DisplayUnits          string
	CustomDisplayUnit     float64
	ShowDisplayUnitsLabel *bool
	IsDateAxis            bool
	BaseTimeUnit          string
}

// ChartDataLabels 表示图表级或系列级数据标签的可见字段、位置、数字格式、框体样式、引导线与分隔符配置
// Position随图表类型遵循ECMA-376约束(如"ctr"/"outEnd"/"inEnd"/"inBase"/"bestFit"/"t"/"b"/"l"/"r")
type ChartDataLabels struct {
	ShowValue        bool
	ShowCategory     bool
	ShowSeries       bool
	ShowPercent      bool
	ShowBubbleSize   bool
	ShowLeaderLines  bool
	Position         string
	NumFmt           string
	Separator        string
	Fill             *ScenePaint
	Stroke           *SceneStroke
	LeaderLineStroke *SceneStroke
}

// ChartSeries 表示图表中的单个数据系列及其分类、数值、单元格公式、样式、统计分析与ChartEx扩展配置
// Type为空时继承所属Chart主类型，SecondaryAxis为true时将该系列挂载到次坐标轴
type ChartSeries struct {
	Name               string
	NameFormula        string
	Type               ChartType
	Grouping           string
	VaryColors         *bool
	SecondaryAxis      bool
	Categories         []string
	CategoryLevels     [][]string
	CategoryFormula    string
	Values             []float64
	ValueFormula       string
	XValues            []float64
	XFormula           string
	BubbleSizes        []float64
	BubbleFormula      string
	Smooth             bool
	InvertIfNegative   bool
	InvertFill         *ScenePaint
	Marker             string
	MarkerSize         float64
	MarkerFill         *ScenePaint
	MarkerStroke       *SceneStroke
	Explosion          int
	Fill               *ScenePaint
	Stroke             *SceneStroke
	DataLabels         *ChartDataLabels
	DataLabelsRange    string
	CustomDataLabels   []string
	Trendline          *ChartTrendline
	Trendlines         []ChartTrendline
	ErrorBars          *ChartErrorBars
	ErrorBarsList      []ChartErrorBars
	DataPoints         []ChartDataPoint
	Subtotals          []int
	ShowConnectorLines *bool
	ConnectorStroke    *SceneStroke
	BinCount           int
	BinWidth           float64
	OverflowBin        *float64
	UnderflowBin       *float64
	BinByCategory      bool
	QuartileMethod     string
	ShowMeanLine       *bool
	ShowMeanMarker     *bool
	ShowInnerPoints    *bool
	ShowOutliers       *bool
	ParentLabelLayout  string
}

// Chart 表示DOCX/XLSX/PPTX三格式通用的原生DrawingML与ChartEx图表模型
// 支持结构化构建序列化以及从原始图表XML无损反序列化往返读写
type Chart struct {
	Type                  ChartType
	IsChartEx             bool
	Date1904              bool
	DispBlanksAs          string
	PlotVisOnly           *bool
	RoundedCorners        *bool
	Title                 string
	Grouping              string
	StyleID               int
	Legend                ChartLegend
	CategoryAxis          ChartAxis
	ValueAxis             ChartAxis
	SecondaryCategoryAxis *ChartAxis
	SecondaryValueAxis    *ChartAxis
	DepthAxis             *ChartAxis
	Series                []ChartSeries
	DataLabels            *ChartDataLabels
	ShowDataTable         bool
	VaryColors            *bool
	GapWidth              int
	Overlap               int
	Bar3DShape            string
	HoleSize              int
	FirstSliceAngle       int
	OfPieType             string
	SplitType             string
	SplitPos              float64
	SecondPiePoints       []int
	SecondPieSize         int
	Wireframe             bool
	Background            *ScenePaint
	Border                *SceneStroke
	PlotBackground        *ScenePaint
	PlotBorder            *SceneStroke
	View3D                *ChartView3D
	UpDownBars            *ChartUpDownBars
	ManualLayout          *ChartManualLayout
	TitleLayout           *ChartManualLayout
	// StyleXML 保存配套chartStyle样式部件XML；非空时写出直接透传，ChartEx缺省时自动补齐Office默认样式
	StyleXML []byte
	// ColorStyleXML 保存配套chartColorStyle配色部件XML；非空时写出直接透传，ChartEx缺省时自动补齐Office默认配色
	ColorStyleXML []byte
	// ExternalWorkbook 保存自定义嵌入Excel工作簿字节；非空时优先直接嵌入作为图表数据源
	ExternalWorkbook []byte
	// EmbedWorkbook 控制DOCX/PPTX写出时是否自动生成标准内嵌工作簿(nil默认开启)
	EmbedWorkbook *bool
	// RawXML 保存原始c:chartSpace或cx:chartSpace XML；仅Series为空且RawXML非空时原样透传，非空Series将按模型重建XML
	RawXML []byte
}

// chartWriteSeriesItem 保存序列化期间携带原始索引的单个图表系列
type chartWriteSeriesItem struct {
	idx int
	ser ChartSeries
}

// chartWritePlotGroup 保存按图表类型与主次轴归并后的子图表系列集合
type chartWritePlotGroup struct {
	chartType ChartType
	secondary bool
	series    []chartWriteSeriesItem
}

// chartReadSeriesItem 保存反序列化期间按顺序重排的系列条目
type chartReadSeriesItem struct {
	order int
	idx   int
	ser   ChartSeries
}

// chartWBColSpec 描述内嵌工作簿中的单个数据列定义
type chartWBColSpec struct {
	header  string
	isText  bool
	strVals []string
	numVals []float64
}

// chartIsExType 判断图表类型枚举是否属于Office 365 ChartEx扩展图表家族
// 入参: t 图表类型枚举
// 返回: bool 是否为ChartEx扩展图表类型
func chartIsExType(t ChartType) bool {
	switch t {
	case ChartWaterfall, ChartFunnel, ChartBoxWhisker, ChartHistogram, ChartTreemap, ChartSunburst, ChartRegionMap:
		return true
	default:
		return false
	}
}

// chartPartMeta 返回图表部件的ContentType、关系类型、文件名前缀及是否为ChartEx标志
// 入参: c 图表模型指针
// 返回: string 部件内容类型, string OPC关系类型, string 部件文件名前缀, bool 是否为ChartEx图表
func chartPartMeta(c *Chart) (string, string, string, bool) {
	if c != nil && c.isChartEx() {
		return chartExContentType, relTypeChartEx, "chartEx", true
	}
	return chartContentType, relTypeChart, "chart", false
}

// chartResolveAuxStyleParts 解析图表配套style与colors样式部件并在ChartEx缺省时提供标准Office默认样式
// 入参: c 图表模型指针, isEx 是否为ChartEx图表
// 返回: []byte 图表样式XML字节, []byte 图表配色XML字节
func chartResolveAuxStyleParts(c *Chart, isEx bool) (styleXML, colorXML []byte) {
	if c != nil {
		styleXML = c.StyleXML
		colorXML = c.ColorStyleXML
	}
	if isEx {
		if len(styleXML) == 0 {
			styleXML = []byte(chartExDefaultStyleXML)
		}
		if len(colorXML) == 0 {
			colorXML = []byte(chartExDefaultColorStyleXML)
		}
	}
	return styleXML, colorXML
}

// chartExLayoutID 将公开ChartType映射为MS-ODRAWXML规范的cx:series layoutId属性值
// 入参: t 图表类型枚举
// 返回: string ChartEx布局标识字符串
func chartExLayoutID(t ChartType) string {
	switch t {
	case ChartWaterfall:
		return "waterfall"
	case ChartFunnel:
		return "funnel"
	case ChartBoxWhisker:
		return "boxWhisker"
	case ChartHistogram:
		return "histogram"
	case ChartTreemap:
		return "treemap"
	case ChartSunburst:
		return "sunburst"
	case ChartRegionMap:
		return "regionMap"
	default:
		return "waterfall"
	}
}

// chartExLayoutIDToPublicType 将ChartEx layoutId映射为公开ChartType枚举
// 入参: layoutID ChartEx布局标识字符串
// 返回: ChartType 对应的公开图表类型枚举
func chartExLayoutIDToPublicType(layoutID string) ChartType {
	switch strings.ToLower(strings.TrimSpace(layoutID)) {
	case "waterfall":
		return ChartWaterfall
	case "funnel":
		return ChartFunnel
	case "boxwhisker":
		return ChartBoxWhisker
	case "histogram", "clusteredcolumn", "paretoline":
		return ChartHistogram
	case "treemap":
		return ChartTreemap
	case "sunburst":
		return ChartSunburst
	case "regionmap":
		return ChartRegionMap
	default:
		return ChartWaterfall
	}
}

// ParseChartXML 从DrawingML c:chartSpace或ChartEx cx:chartSpace XML字节反序列化为可编辑的公开Chart模型
// 入参: data 图表XML原始字节
// 返回: *Chart 反序列化后的图表模型, error 解析失败错误
func ParseChartXML(data []byte) (*Chart, error) {
	return parsePublicChartXMLWithTheme(data, nil)
}

// chartShouldEmbedWorkbook 判断图表是否应在DOCX/PPTX写出时嵌入Excel工作簿
// 入参: c 图表模型指针
// 返回: bool 是否应生成并嵌入Excel工作簿
func chartShouldEmbedWorkbook(c *Chart) bool {
	if c == nil {
		return false
	}
	if c.EmbedWorkbook != nil {
		return *c.EmbedWorkbook
	}
	return len(c.Series) > 0 || len(c.ExternalWorkbook) > 0
}

// chartColLetters 将1基列号转换为Excel列字母标识(1->A, 27->AA)
// 入参: col 1基列索引
// 返回: string Excel列字母
func chartColLetters(col int) string {
	if col <= 0 {
		return "A"
	}
	var buf [8]byte
	pos := len(buf)
	for col > 0 {
		col--
		pos--
		buf[pos] = byte('A' + col%26)
		col /= 26
	}
	return string(buf[pos:])
}

// chartEmbeddedRef 构造指定Sheet1单列单元格区间的标准绝对引用公式
// 入参: col 1基列号, rowStart 起始行号, rowEnd 结束行号
// 返回: string 标准绝对引用公式
func chartEmbeddedRef(col, rowStart, rowEnd int) string {
	c := chartColLetters(col)
	return "Sheet1!$" + c + "$" + strconv.Itoa(rowStart) + ":$" + c + "$" + strconv.Itoa(rowEnd)
}

// chartSeriesUsesXYColumns 判断图表系列是否使用XY散点或气泡独立X轴列布局
// 入参: chartType 图表主类型, serType 系列类型
// 返回: bool 是否采用独立X数值列
func chartSeriesUsesXYColumns(chartType, serType ChartType) bool {
	if chartIsExType(chartType) || chartIsExType(serType) {
		return false
	}
	st := chartResolveSeriesType(chartType, serType)
	return st == ChartScatter || st == ChartBubble
}

// chartSeriesOwnCats 提取系列自身显式定义的分类标签切片（无Categories时回退CategoryLevels[0]）
// 入参: s 图表系列配置
// 返回: []string 分类标签切片
func chartSeriesOwnCats(s ChartSeries) []string {
	if len(s.Categories) > 0 {
		return s.Categories
	}
	if len(s.CategoryLevels) > 0 && len(s.CategoryLevels[0]) > 0 {
		return s.CategoryLevels[0]
	}
	return nil
}

// chartStringsEqual 判断两个字符串切片长度及逐项元素是否完全一致
// 入参: a 切片A, b 切片B
// 返回: bool 是否完全相等
func chartStringsEqual(a, b []string) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}

// chartBuildEmbeddedPlan 统一规划内嵌工作簿的共享/独立分类列、数值列、公式引用与总行数
// 入参: c 图表模型指针
// 返回: []ChartSeries 补齐公式后的系列副本, []chartWBColSpec 工作簿列定义切片, int 总数据行数
func chartBuildEmbeddedPlan(c *Chart) ([]ChartSeries, []chartWBColSpec, int) {
	if c == nil || len(c.Series) == 0 {
		return nil, nil, 0
	}
	series := append([]ChartSeries(nil), c.Series...)
	hasCatSeries := false
	maxRows := 0
	var sharedCats []string
	for i := range series {
		s := &series[i]
		isXY := chartSeriesUsesXYColumns(c.Type, s.Type)
		ownCats := chartSeriesOwnCats(*s)
		if !isXY {
			hasCatSeries = true
			if len(sharedCats) == 0 && len(ownCats) > 0 {
				sharedCats = append([]string(nil), ownCats...)
			}
		}
		if len(s.Values) > maxRows {
			maxRows = len(s.Values)
		}
		if len(s.XValues) > maxRows {
			maxRows = len(s.XValues)
		}
		if len(s.BubbleSizes) > maxRows {
			maxRows = len(s.BubbleSizes)
		}
		if len(s.Categories) > maxRows {
			maxRows = len(s.Categories)
		}
		for _, lv := range s.CategoryLevels {
			if len(lv) > maxRows {
				maxRows = len(lv)
			}
		}
	}
	sharedRows := len(sharedCats)
	for i := range series {
		s := &series[i]
		if chartSeriesUsesXYColumns(c.Type, s.Type) {
			continue
		}
		ownCats := chartSeriesOwnCats(*s)
		if len(ownCats) == 0 || chartStringsEqual(ownCats, sharedCats) {
			if len(s.Values) > sharedRows {
				sharedRows = len(s.Values)
			}
		}
	}
	if hasCatSeries && len(sharedCats) < sharedRows {
		for idx := len(sharedCats); idx < sharedRows; idx++ {
			sharedCats = append(sharedCats, strconv.Itoa(idx+1))
		}
	}
	var cols []chartWBColSpec
	nextCol := 1
	if hasCatSeries {
		catHeader := strings.TrimSpace(c.CategoryAxis.Title)
		if catHeader == "" {
			catHeader = "Category"
		}
		cols = append(cols, chartWBColSpec{header: catHeader, isText: true, strVals: sharedCats})
		nextCol = 2
	}
	for i := range series {
		s := &series[i]
		serName := strings.TrimSpace(s.Name)
		if serName == "" {
			serName = "Series " + strconv.Itoa(i+1)
		}
		st := s.Type
		if !chartIsExType(st) && !chartIsExType(c.Type) {
			st = chartResolveSeriesType(c.Type, s.Type)
		}
		if st == ChartScatter || st == ChartBubble {
			xCol := nextCol
			yCol := nextCol + 1
			nextCol += 2
			nPts := max(len(s.Values), len(s.XValues))
			if st == ChartBubble && len(s.BubbleSizes) > nPts {
				nPts = len(s.BubbleSizes)
			}
			if nPts > 0 {
				if s.XFormula == "" {
					s.XFormula = chartEmbeddedRef(xCol, 2, nPts+1)
				}
				if s.ValueFormula == "" {
					s.ValueFormula = chartEmbeddedRef(yCol, 2, nPts+1)
				}
			}
			xVals := s.XValues
			if len(xVals) == 0 && len(s.Values) > 0 {
				xVals = make([]float64, len(s.Values))
				for k := range xVals {
					xVals[k] = float64(k + 1)
				}
			}
			cols = append(cols, chartWBColSpec{header: serName + " X", numVals: xVals})
			cols = append(cols, chartWBColSpec{header: serName, numVals: s.Values})
			if st == ChartBubble {
				bCol := nextCol
				nextCol++
				if nPts > 0 && s.BubbleFormula == "" {
					s.BubbleFormula = chartEmbeddedRef(bCol, 2, nPts+1)
				}
				bSizes := s.BubbleSizes
				if len(bSizes) == 0 && len(s.Values) > 0 {
					bSizes = make([]float64, len(s.Values))
					for k := range bSizes {
						bSizes[k] = 1
					}
				}
				cols = append(cols, chartWBColSpec{header: serName + " Size", numVals: bSizes})
			}
			continue
		}
		ownCats := chartSeriesOwnCats(*s)
		catCol := 1
		nCats := len(sharedCats)
		if len(ownCats) > 0 && !chartStringsEqual(ownCats, sharedCats) {
			catCol = nextCol
			nextCol++
			nCats = len(ownCats)
			cols = append(cols, chartWBColSpec{header: serName + " Category", isText: true, strVals: append([]string(nil), ownCats...)})
		}
		vCol := nextCol
		nextCol++
		if nCats > 0 && s.CategoryFormula == "" {
			s.CategoryFormula = chartEmbeddedRef(catCol, 2, nCats+1)
		}
		if len(s.Values) > 0 && s.ValueFormula == "" {
			s.ValueFormula = chartEmbeddedRef(vCol, 2, len(s.Values)+1)
		}
		cols = append(cols, chartWBColSpec{header: serName, numVals: s.Values})
	}
	return series, cols, maxRows
}

// chartPrepareEmbeddedFormulas 复制系列切片并为缺省公式的系列补齐与内嵌工作簿一致的Sheet1绝对引用公式
// 入参: c 图表模型指针
// 返回: []ChartSeries 补齐公式后的系列切片副本, []string 共享分类列数据, int 总数据行数
func chartPrepareEmbeddedFormulas(c *Chart) ([]ChartSeries, []string, int) {
	series, cols, maxRows := chartBuildEmbeddedPlan(c)
	var sharedCats []string
	if len(cols) > 0 && cols[0].isText {
		sharedCats = cols[0].strVals
	}
	return series, sharedCats, maxRows
}

// buildChartEmbeddedWorkbook 基于标准库archive/zip构建最小合法内嵌Excel工作簿(.xlsx)而不修改调用方Chart模型
// 入参: c 图表模型指针
// 返回: []byte 生成的.xlsx字节切片, error 构建错误
func buildChartEmbeddedWorkbook(c *Chart) ([]byte, error) {
	if c == nil {
		return nil, ErrNilArgument
	}
	if len(c.ExternalWorkbook) > 0 {
		return bytes.Clone(c.ExternalWorkbook), nil
	}
	_, cols, maxRows := chartBuildEmbeddedPlan(c)
	if len(cols) == 0 {
		cols = append(cols, chartWBColSpec{header: "Category", isText: true}, chartWBColSpec{header: "Series 1"})
	}
	totalRows := maxRows + 1
	if totalRows < 1 {
		totalRows = 1
	}
	lastRef := chartColLetters(len(cols)) + strconv.Itoa(totalRows)
	sheetBuf := make([]byte, 0, 1024+len(cols)*totalRows*48)
	sheetBuf = append(sheetBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	sheetBuf = append(sheetBuf, `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:`...)
	sheetBuf = append(sheetBuf, lastRef...)
	sheetBuf = append(sheetBuf, `"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>`...)
	sheetBuf = append(sheetBuf, `<row r="1">`...)
	for ci, col := range cols {
		ref := chartColLetters(ci+1) + "1"
		sheetBuf = append(sheetBuf, `<c r="`...)
		sheetBuf = append(sheetBuf, ref...)
		sheetBuf = append(sheetBuf, `" t="inlineStr"><is><t>`...)
		sheetBuf = appendXMLEscaped(sheetBuf, col.header)
		sheetBuf = append(sheetBuf, `</t></is></c>`...)
	}
	sheetBuf = append(sheetBuf, `</row>`...)
	for r := 0; r < maxRows; r++ {
		rowNum := strconv.Itoa(r + 2)
		sheetBuf = append(sheetBuf, `<row r="`...)
		sheetBuf = append(sheetBuf, rowNum...)
		sheetBuf = append(sheetBuf, `">`...)
		for ci, col := range cols {
			ref := chartColLetters(ci+1) + rowNum
			if col.isText {
				if r < len(col.strVals) {
					sheetBuf = append(sheetBuf, `<c r="`...)
					sheetBuf = append(sheetBuf, ref...)
					sheetBuf = append(sheetBuf, `" t="inlineStr"><is><t>`...)
					sheetBuf = appendXMLEscaped(sheetBuf, col.strVals[r])
					sheetBuf = append(sheetBuf, `</t></is></c>`...)
				}
			} else if r < len(col.numVals) {
				v := col.numVals[r]
				if !math.IsNaN(v) && !math.IsInf(v, 0) {
					sheetBuf = append(sheetBuf, `<c r="`...)
					sheetBuf = append(sheetBuf, ref...)
					sheetBuf = append(sheetBuf, `"><v>`...)
					sheetBuf = chartAppendFloat(sheetBuf, v)
					sheetBuf = append(sheetBuf, `</v></c>`...)
				}
			}
		}
		sheetBuf = append(sheetBuf, `</row>`...)
	}
	sheetBuf = append(sheetBuf, `</sheetData></worksheet>`...)
	wbPr := ""
	if c.Date1904 {
		wbPr = `<workbookPr date1904="1"/>`
	}
	wbXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
		wbPr + `<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`
	ctXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
		`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
		`<Default Extension="xml" ContentType="application/xml"/>` +
		`<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
		`<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
		`<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
		`</Types>`
	rootRelsXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
		`</Relationships>`
	wbRelsXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
		`<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
		`</Relationships>`
	stylesXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
		`<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
		`<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
		`<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
		`<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
		`<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
		`</styleSheet>`
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	parts := []struct {
		name string
		data []byte
	}{
		{"[Content_Types].xml", []byte(ctXML)},
		{"_rels/.rels", []byte(rootRelsXML)},
		{"xl/workbook.xml", []byte(wbXML)},
		{"xl/_rels/workbook.xml.rels", []byte(wbRelsXML)},
		{"xl/styles.xml", []byte(stylesXML)},
		{"xl/worksheets/sheet1.xml", sheetBuf},
	}
	for _, p := range parts {
		w, err := zw.Create(p.name)
		if err != nil {
			_ = zw.Close()
			return nil, err
		}
		if _, err := w.Write(p.data); err != nil {
			_ = zw.Close()
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// buildChartSpaceXML 将公开Chart模型序列化为标准c:chartSpace或cx:chartSpace XML字节
// 入参: c 图表模型指针
// 返回: []byte 序列化后的XML字节切片
func buildChartSpaceXML(c *Chart) []byte {
	return buildChartSpaceXMLWithExternalRel(c, "")
}

// buildChartSpaceXMLWithExternalRel 将公开Chart模型序列化为标准或ChartEx XML并在提供externalRelID时关联内嵌工作簿
// 入参: c 图表模型指针, externalRelID 指向嵌入Excel工作簿的关系ID(空串则不输出externalData)
// 返回: []byte 序列化后的XML字节切片
func buildChartSpaceXMLWithExternalRel(c *Chart, externalRelID string) []byte {
	if c == nil {
		c = &Chart{}
	}
	if len(c.RawXML) > 0 && len(c.Series) == 0 {
		raw := bytes.Clone(c.RawXML)
		if externalRelID != "" && !bytes.Contains(raw, []byte("externalData")) {
			if isChartExXML(raw) {
				if idx := bytes.Index(raw, []byte("<cx:chartData>")); idx >= 0 {
					ins := idx + len("<cx:chartData>")
					var b []byte
					b = append(b, raw[:ins]...)
					b = append(b, `<cx:externalData r:id="`...)
					b = appendXMLEscaped(b, externalRelID)
					b = append(b, `" autoUpdate="0"/>`...)
					b = append(b, raw[ins:]...)
					return b
				}
			} else if idx := bytes.LastIndex(raw, []byte("</c:chartSpace>")); idx >= 0 {
				var b []byte
				b = append(b, raw[:idx]...)
				b = append(b, `<c:externalData r:id="`...)
				b = appendXMLEscaped(b, externalRelID)
				b = append(b, `"><c:autoUpdate val="0"/></c:externalData>`...)
				b = append(b, raw[idx:]...)
				return b
			}
		}
		return raw
	}
	work := c
	if externalRelID != "" && len(c.Series) > 0 {
		cp := *c
		cp.Series, _, _ = chartPrepareEmbeddedFormulas(c)
		work = &cp
	}
	if work.isChartEx() {
		return buildChartExSpaceXMLWithExternalRel(work, externalRelID)
	}
	styleID := work.StyleID
	if styleID <= 0 {
		styleID = 2
	}
	if styleID > 48 {
		styleID = 48
	}
	groups, isPieOnly := chartGroupSeriesForWrite(work)
	defCats, defCatLevels, defCatFormula := chartDefaultSeriesCategories(work)
	hasPrimary := false
	hasSecondary := false
	hasSerAxis := false
	hasPrimarySerAxis := false
	hasSecondarySerAxis := false
	has3DPlot := false
	primaryIsXY := true
	primaryIsHBar := true
	secondaryIsXY := true
	secondaryIsHBar := true
	allowDataTable := !isPieOnly
	for _, g := range groups {
		if chartIs3DType(g.chartType) {
			has3DPlot = true
		}
		if chartNeedsSeriesAxis(g.chartType) {
			hasSerAxis = true
			if g.secondary {
				hasSecondarySerAxis = true
			} else {
				hasPrimarySerAxis = true
			}
			allowDataTable = false
		}
		if chartIsPieFamily(g.chartType) {
			allowDataTable = false
			continue
		}
		if g.chartType == ChartScatter || g.chartType == ChartBubble || g.chartType == ChartRadar {
			allowDataTable = false
		}
		if g.secondary {
			hasSecondary = true
			if !chartIsXYType(g.chartType) {
				secondaryIsXY = false
			}
			if g.chartType != ChartBarHorizontal && g.chartType != ChartBar3DHorizontal {
				secondaryIsHBar = false
			}
		} else {
			hasPrimary = true
			if !chartIsXYType(g.chartType) {
				primaryIsXY = false
			}
			if g.chartType != ChartBarHorizontal && g.chartType != ChartBar3DHorizontal {
				primaryIsHBar = false
			}
		}
	}
	buf := make([]byte, 0, 2048+len(work.Series)*512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<c:chartSpace xmlns:c="`+chartNSChart+`" xmlns:a="`+chartNSDrawing+`" xmlns:r="`+chartNSRels+`">`...)
	buf = chartAppendBoolTag(buf, "c:date1904", work.Date1904)
	buf = append(buf, `<c:lang val="zh-CN"/>`...)
	rounded := false
	if work.RoundedCorners != nil {
		rounded = *work.RoundedCorners
	}
	buf = chartAppendBoolTag(buf, "c:roundedCorners", rounded)
	buf = append(buf, `<c:style val="`...)
	buf = strconv.AppendInt(buf, int64(styleID), 10)
	buf = append(buf, `"/><c:chart>`...)
	if strings.TrimSpace(work.Title) != "" {
		buf = chartAppendTitleWithLayoutXML(buf, work.Title, work.TitleLayout)
		buf = append(buf, `<c:autoTitleDeleted val="0"/>`...)
	} else {
		buf = append(buf, `<c:autoTitleDeleted val="1"/>`...)
	}
	v3 := work.View3D
	if v3 == nil && has3DPlot {
		if isPieOnly {
			v3 = &ChartView3D{RotX: 30, RotY: 0}
		} else {
			v3 = &ChartView3D{RotX: 15, RotY: 20, Perspective: 30}
		}
	}
	if v3 != nil {
		buf = chartAppendView3DXML(buf, v3)
	}
	buf = append(buf, `<c:plotArea>`...)
	buf = chartAppendLayoutXML(buf, work.ManualLayout, true)
	for _, g := range groups {
		catAxID := chartPrimaryCatAxID
		valAxID := chartPrimaryValAxID
		valNumFmt := work.ValueAxis.NumFmt
		if g.secondary {
			catAxID = chartSecondCatAxID
			valAxID = chartSecondValAxID
			if work.SecondaryValueAxis != nil {
				valNumFmt = work.SecondaryValueAxis.NumFmt
			} else {
				valNumFmt = ""
			}
		}
		buf = chartAppendPlotGroupXML(buf, work, g, catAxID, valAxID, defCats, defCatLevels, defCatFormula, valNumFmt)
	}
	if !isPieOnly {
		catKind := "catAx"
		if work.CategoryAxis.IsDateAxis {
			catKind = "dateAx"
		}
		if hasPrimary {
			if primaryIsHBar {
				buf = chartAppendAxisXML(buf, catKind, chartPrimaryCatAxID, chartPrimaryValAxID, "l", work.CategoryAxis, false, false, "autoZero")
				buf = chartAppendAxisXML(buf, "valAx", chartPrimaryValAxID, chartPrimaryCatAxID, "b", work.ValueAxis, true, false, "autoZero")
			} else if primaryIsXY {
				buf = chartAppendAxisXML(buf, "valAx", chartPrimaryCatAxID, chartPrimaryValAxID, "b", work.CategoryAxis, false, false, "autoZero")
				buf = chartAppendAxisXML(buf, "valAx", chartPrimaryValAxID, chartPrimaryCatAxID, "l", work.ValueAxis, true, false, "autoZero")
			} else {
				buf = chartAppendAxisXML(buf, catKind, chartPrimaryCatAxID, chartPrimaryValAxID, "b", work.CategoryAxis, false, false, "autoZero")
				buf = chartAppendAxisXML(buf, "valAx", chartPrimaryValAxID, chartPrimaryCatAxID, "l", work.ValueAxis, true, false, "autoZero")
			}
		}
		if hasSerAxis {
			depthAx := ChartAxis{}
			if work.DepthAxis != nil {
				depthAx = *work.DepthAxis
			}
			serCrossAx := chartPrimaryValAxID
			if (!hasPrimary || !hasPrimarySerAxis) && hasSecondary && hasSecondarySerAxis {
				serCrossAx = chartSecondValAxID
			}
			buf = chartAppendAxisXML(buf, "serAx", chartPrimarySerAxID, serCrossAx, "b", depthAx, false, false, "autoZero")
		}
		if hasSecondary {
			secValAx := ChartAxis{}
			if work.SecondaryValueAxis != nil {
				secValAx = *work.SecondaryValueAxis
			}
			secCatAx := ChartAxis{Hidden: true, Crosses: "max"}
			forceHideSecCat := true
			if work.SecondaryCategoryAxis != nil {
				secCatAx = *work.SecondaryCategoryAxis
				forceHideSecCat = false
			}
			secCatKind := "catAx"
			if secCatAx.IsDateAxis {
				secCatKind = "dateAx"
			}
			if secondaryIsHBar {
				buf = chartAppendAxisXML(buf, secCatKind, chartSecondCatAxID, chartSecondValAxID, "r", secCatAx, false, forceHideSecCat, "max")
				buf = chartAppendAxisXML(buf, "valAx", chartSecondValAxID, chartSecondCatAxID, "t", secValAx, false, false, "max")
			} else if secondaryIsXY {
				buf = chartAppendAxisXML(buf, "valAx", chartSecondCatAxID, chartSecondValAxID, "t", secCatAx, false, forceHideSecCat, "max")
				buf = chartAppendAxisXML(buf, "valAx", chartSecondValAxID, chartSecondCatAxID, "r", secValAx, false, false, "max")
			} else {
				buf = chartAppendAxisXML(buf, secCatKind, chartSecondCatAxID, chartSecondValAxID, "t", secCatAx, false, forceHideSecCat, "max")
				buf = chartAppendAxisXML(buf, "valAx", chartSecondValAxID, chartSecondCatAxID, "r", secValAx, false, false, "max")
			}
		}
	}
	if work.ShowDataTable && allowDataTable {
		buf = append(buf, `<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>`...)
	}
	buf = chartAppendSPPrXML(buf, work.PlotBackground, work.PlotBorder)
	buf = append(buf, `</c:plotArea>`...)
	if !strings.EqualFold(strings.TrimSpace(work.Legend.Position), "none") {
		lgPos := chartNormalizeLegendPos(work.Legend.Position)
		buf = append(buf, `<c:legend><c:legendPos val="`...)
		buf = append(buf, lgPos...)
		buf = append(buf, `"/>`...)
		if work.Legend.ManualLayout != nil && work.Legend.ManualLayout.W > 0 && work.Legend.ManualLayout.H > 0 {
			buf = chartAppendLayoutXML(buf, work.Legend.ManualLayout, false)
		}
		buf = chartAppendBoolTag(buf, "c:overlay", work.Legend.Overlay)
		buf = append(buf, `</c:legend>`...)
	}
	plotVisOnly := true
	if work.PlotVisOnly != nil {
		plotVisOnly = *work.PlotVisOnly
	}
	buf = chartAppendBoolTag(buf, "c:plotVisOnly", plotVisOnly)
	dispBlanks := strings.TrimSpace(work.DispBlanksAs)
	if dispBlanks != "gap" && dispBlanks != "zero" && dispBlanks != "span" {
		dispBlanks = "gap"
	}
	buf = append(buf, `<c:dispBlanksAs val="`...)
	buf = append(buf, dispBlanks...)
	buf = append(buf, `"/></c:chart>`...)
	buf = chartAppendSPPrXML(buf, work.Background, work.Border)
	if externalRelID != "" {
		buf = append(buf, `<c:externalData r:id="`...)
		buf = appendXMLEscaped(buf, externalRelID)
		buf = append(buf, `"><c:autoUpdate val="0"/></c:externalData>`...)
	}
	return append(buf, `</c:chartSpace>`...)
}

// buildChartExSpaceXMLWithExternalRel 将ChartEx扩展图表模型序列化并在提供externalRelID时输出cx:externalData关联内嵌工作簿
// 入参: c 图表模型指针, externalRelID 指向嵌入Excel工作簿的关系ID
// 返回: []byte 序列化后的ChartEx XML字节切片
func buildChartExSpaceXMLWithExternalRel(c *Chart, externalRelID string) []byte {
	if c == nil {
		c = &Chart{Type: ChartWaterfall, IsChartEx: true}
	}
	baseType := c.Type
	if !chartIsExType(baseType) {
		for _, s := range c.Series {
			if chartIsExType(s.Type) {
				baseType = s.Type
				break
			}
		}
	}
	if !chartIsExType(baseType) {
		baseType = ChartWaterfall
	}
	seriesList := c.Series
	if len(seriesList) == 0 {
		seriesList = []ChartSeries{{Type: baseType}}
	}
	valNumFmt := c.ValueAxis.NumFmt
	if valNumFmt == "" {
		valNumFmt = "General"
	}
	buf := make([]byte, 0, 2048+len(seriesList)*512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<cx:chartSpace xmlns:a="`+chartNSDrawing+`" xmlns:r="`+chartNSRels+`" xmlns:cx="`+chartExNS+`">`...)
	buf = append(buf, `<cx:chartData>`...)
	if externalRelID != "" {
		buf = append(buf, `<cx:externalData r:id="`...)
		buf = appendXMLEscaped(buf, externalRelID)
		buf = append(buf, `" autoUpdate="0"/>`...)
	}
	for i, s := range seriesList {
		buf = append(buf, `<cx:data id="`...)
		buf = strconv.AppendInt(buf, int64(i), 10)
		buf = append(buf, `">`...)
		levels := s.CategoryLevels
		if len(levels) == 0 && len(s.Categories) > 0 {
			levels = [][]string{s.Categories}
		}
		if s.CategoryFormula != "" || len(levels) > 0 {
			buf = append(buf, `<cx:strDim type="cat">`...)
			if s.CategoryFormula != "" {
				buf = append(buf, `<cx:f>`...)
				buf = appendXMLEscaped(buf, s.CategoryFormula)
				buf = append(buf, `</cx:f>`...)
			}
			for _, lv := range levels {
				buf = append(buf, `<cx:lvl ptCount="`...)
				buf = strconv.AppendInt(buf, int64(len(lv)), 10)
				buf = append(buf, `">`...)
				for idx, cat := range lv {
					buf = append(buf, `<cx:pt idx="`...)
					buf = strconv.AppendInt(buf, int64(idx), 10)
					buf = append(buf, `">`...)
					buf = appendXMLEscaped(buf, cat)
					buf = append(buf, `</cx:pt>`...)
				}
				buf = append(buf, `</cx:lvl>`...)
			}
			buf = append(buf, `</cx:strDim>`...)
		}
		if s.ValueFormula != "" || len(s.Values) > 0 {
			buf = append(buf, `<cx:numDim type="val">`...)
			if s.ValueFormula != "" {
				buf = append(buf, `<cx:f>`...)
				buf = appendXMLEscaped(buf, s.ValueFormula)
				buf = append(buf, `</cx:f>`...)
			}
			if len(s.Values) > 0 {
				buf = append(buf, `<cx:lvl ptCount="`...)
				buf = strconv.AppendInt(buf, int64(len(s.Values)), 10)
				buf = append(buf, `" formatCode="`...)
				buf = appendXMLEscaped(buf, valNumFmt)
				buf = append(buf, `">`...)
				for idx, v := range s.Values {
					if math.IsNaN(v) || math.IsInf(v, 0) {
						continue
					}
					buf = append(buf, `<cx:pt idx="`...)
					buf = strconv.AppendInt(buf, int64(idx), 10)
					buf = append(buf, `">`...)
					buf = chartAppendFloat(buf, v)
					buf = append(buf, `</cx:pt>`...)
				}
				buf = append(buf, `</cx:lvl>`...)
			}
			buf = append(buf, `</cx:numDim>`...)
		}
		buf = append(buf, `</cx:data>`...)
	}
	buf = append(buf, `</cx:chartData><cx:chart>`...)
	if strings.TrimSpace(c.Title) != "" {
		buf = append(buf, `<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>`...)
		buf = appendXMLEscaped(buf, c.Title)
		buf = append(buf, `</cx:v></cx:txData></cx:tx></cx:title>`...)
	}
	buf = append(buf, `<cx:plotArea><cx:plotAreaRegion>`...)
	for i, s := range seriesList {
		st := baseType
		if chartIsExType(s.Type) {
			st = s.Type
		}
		layoutID := chartExLayoutID(st)
		uidSuffix := strings.ToUpper(strconv.FormatInt(int64(i+1), 16))
		for len(uidSuffix) < 4 {
			uidSuffix = "0" + uidSuffix
		}
		buf = append(buf, `<cx:series layoutId="`...)
		buf = append(buf, layoutID...)
		buf = append(buf, `" uniqueId="{00000001-6342-4262-9DC0-A3B3B1DB`...)
		buf = append(buf, uidSuffix...)
		buf = append(buf, `}">`...)
		if s.Name != "" {
			buf = append(buf, `<cx:tx><cx:txData><cx:v>`...)
			buf = appendXMLEscaped(buf, s.Name)
			buf = append(buf, `</cx:v></cx:txData></cx:tx>`...)
		}
		buf = chartAppendSPPrTagXML(buf, "cx:spPr", s.Fill, s.Stroke)
		if len(s.DataPoints) > 0 {
			ordered := append([]ChartDataPoint(nil), s.DataPoints...)
			sort.SliceStable(ordered, func(a, b int) bool { return ordered[a].Index < ordered[b].Index })
			for _, dp := range ordered {
				if dp.Index < 0 || (dp.Fill == nil && dp.Stroke == nil) {
					continue
				}
				buf = append(buf, `<cx:dataPt idx="`...)
				buf = strconv.AppendInt(buf, int64(dp.Index), 10)
				buf = append(buf, `">`...)
				buf = chartAppendSPPrTagXML(buf, "cx:spPr", dp.Fill, dp.Stroke)
				buf = append(buf, `</cx:dataPt>`...)
			}
		}
		dl := s.DataLabels
		if dl == nil {
			dl = c.DataLabels
		}
		if dl != nil {
			buf = append(buf, `<cx:dataLabels`...)
			if dl.Position != "" {
				buf = append(buf, ` pos="`...)
				buf = appendXMLEscaped(buf, dl.Position)
				buf = append(buf, `"`...)
			}
			buf = append(buf, `><cx:visibility seriesName="`...)
			buf = append(buf, chartBoolDigit(dl.ShowSeries)...)
			buf = append(buf, `" categoryName="`...)
			buf = append(buf, chartBoolDigit(dl.ShowCategory)...)
			buf = append(buf, `" value="`...)
			buf = append(buf, chartBoolDigit(dl.ShowValue)...)
			buf = append(buf, `"/></cx:dataLabels>`...)
		}
		buf = append(buf, `<cx:dataId val="`...)
		buf = strconv.AppendInt(buf, int64(i), 10)
		buf = append(buf, `"/>`...)
		buf = chartAppendExLayoutPrXML(buf, st, s)
		buf = append(buf, `</cx:series>`...)
	}
	buf = append(buf, `</cx:plotAreaRegion>`...)
	if baseType == ChartWaterfall || baseType == ChartBoxWhisker || baseType == ChartHistogram || baseType == ChartFunnel {
		buf = chartAppendExAxisXML(buf, chartPrimaryCatAxID, false, c.CategoryAxis)
		buf = chartAppendExAxisXML(buf, chartPrimaryValAxID, true, c.ValueAxis)
	}
	buf = chartAppendSPPrTagXML(buf, "cx:spPr", c.PlotBackground, c.PlotBorder)
	buf = append(buf, `</cx:plotArea>`...)
	if !strings.EqualFold(strings.TrimSpace(c.Legend.Position), "none") {
		lgPos := chartNormalizeLegendPos(c.Legend.Position)
		buf = append(buf, `<cx:legend pos="`...)
		buf = append(buf, lgPos...)
		buf = append(buf, `" align="ctr" overlay="`...)
		buf = append(buf, chartBoolDigit(c.Legend.Overlay)...)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</cx:chart>`...)
	buf = chartAppendSPPrTagXML(buf, "cx:spPr", c.Background, c.Border)
	return append(buf, `</cx:chartSpace>`...)
}

// chartBoolDigit 将布尔值编码为XML常用0或1属性文本
// 入参: v 布尔开关值
// 返回: string 编码后的"1"或"0"字符串
func chartBoolDigit(v bool) string {
	if v {
		return "1"
	}
	return "0"
}

// chartAppendExLayoutPrXML 按ChartEx图表类型写出瀑布小计与连接线、直方溢箱分箱、箱线统计开关与树状图分组标签布局
// 入参: buf 目标XML字节缓冲, st ChartEx图表类型, s 当前图表系列
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendExLayoutPrXML(buf []byte, st ChartType, s ChartSeries) []byte {
	var body []byte
	switch st {
	case ChartWaterfall:
		if s.ShowConnectorLines != nil {
			body = append(body, `<cx:visibility connectorLines="`...)
			body = append(body, chartBoolDigit(*s.ShowConnectorLines)...)
			body = append(body, `"/>`...)
		}
		if s.ConnectorStroke != nil {
			body = append(body, `<cx:connectorLines>`...)
			body = chartAppendSPPrTagXML(body, "cx:spPr", nil, s.ConnectorStroke)
			body = append(body, `</cx:connectorLines>`...)
		}
		if len(s.Subtotals) > 0 {
			body = append(body, `<cx:subtotals>`...)
			for _, idx := range s.Subtotals {
				if idx >= 0 {
					body = append(body, `<cx:idx val="`...)
					body = strconv.AppendInt(body, int64(idx), 10)
					body = append(body, `"/>`...)
				}
			}
			body = append(body, `</cx:subtotals>`...)
		}
	case ChartHistogram:
		hasBinWidth := s.BinWidth > 0 && !math.IsNaN(s.BinWidth) && !math.IsInf(s.BinWidth, 0)
		hasBinCount := s.BinCount > 0
		hasOver := s.OverflowBin != nil && !math.IsNaN(*s.OverflowBin) && !math.IsInf(*s.OverflowBin, 0)
		hasUnder := s.UnderflowBin != nil && !math.IsNaN(*s.UnderflowBin) && !math.IsInf(*s.UnderflowBin, 0)
		if hasBinWidth || hasBinCount || hasOver || hasUnder || s.BinByCategory {
			body = append(body, `<cx:binning intervalClosed="r"`...)
			if hasUnder {
				body = append(body, ` underflow="`...)
				body = chartAppendFloat(body, *s.UnderflowBin)
				body = append(body, `"`...)
			}
			if hasOver {
				body = append(body, ` overflow="`...)
				body = chartAppendFloat(body, *s.OverflowBin)
				body = append(body, `"`...)
			}
			body = append(body, `>`...)
			if s.BinByCategory {
				body = append(body, `<cx:binByCategory/>`...)
			} else if hasBinWidth {
				body = append(body, `<cx:binSize val="`...)
				body = chartAppendFloat(body, s.BinWidth)
				body = append(body, `"/>`...)
			} else if hasBinCount {
				body = append(body, `<cx:binCount val="`...)
				body = strconv.AppendInt(body, int64(s.BinCount), 10)
				body = append(body, `"/>`...)
			}
			body = append(body, `</cx:binning>`...)
		}
	case ChartBoxWhisker:
		if s.ShowMeanLine != nil || s.ShowMeanMarker != nil || s.ShowInnerPoints != nil || s.ShowOutliers != nil {
			body = append(body, `<cx:visibility`...)
			if s.ShowMeanLine != nil {
				body = append(body, ` meanLine="`...)
				body = append(body, chartBoolDigit(*s.ShowMeanLine)...)
				body = append(body, `"`...)
			}
			if s.ShowMeanMarker != nil {
				body = append(body, ` meanMarker="`...)
				body = append(body, chartBoolDigit(*s.ShowMeanMarker)...)
				body = append(body, `"`...)
			}
			if s.ShowInnerPoints != nil {
				body = append(body, ` nonoutliers="`...)
				body = append(body, chartBoolDigit(*s.ShowInnerPoints)...)
				body = append(body, `"`...)
			}
			if s.ShowOutliers != nil {
				body = append(body, ` outliers="`...)
				body = append(body, chartBoolDigit(*s.ShowOutliers)...)
				body = append(body, `"`...)
			}
			body = append(body, `/>`...)
		}
		qm := strings.TrimSpace(s.QuartileMethod)
		if qm == "inclusive" || qm == "exclusive" {
			body = append(body, `<cx:statistics quartileMethod="`...)
			body = append(body, qm...)
			body = append(body, `"/>`...)
		}
	case ChartTreemap:
		pl := strings.TrimSpace(s.ParentLabelLayout)
		if pl == "banner" || pl == "overlapping" || pl == "none" {
			body = append(body, `<cx:parentLabelLayout val="`...)
			body = append(body, pl...)
			body = append(body, `"/>`...)
		}
	}
	if len(body) == 0 {
		return buf
	}
	buf = append(buf, `<cx:layoutPr>`...)
	buf = append(buf, body...)
	return append(buf, `</cx:layoutPr>`...)
}

// chartAppendExAxisXML 写出ChartEx扩展图表的分类轴或数值轴定义
// 入参: buf 目标XML字节缓冲, id 坐标轴标识, isVal 是否为数值轴, ax 坐标轴配置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendExAxisXML(buf []byte, id int64, isVal bool, ax ChartAxis) []byte {
	buf = append(buf, `<cx:axis id="`...)
	buf = strconv.AppendInt(buf, id, 10)
	buf = append(buf, `"`...)
	if ax.Hidden {
		buf = append(buf, ` hidden="1"`...)
	}
	buf = append(buf, `>`...)
	if isVal {
		buf = append(buf, `<cx:valScaling`...)
		if ax.Min != nil && !math.IsNaN(*ax.Min) && !math.IsInf(*ax.Min, 0) {
			buf = append(buf, ` min="`...)
			buf = chartAppendFloat(buf, *ax.Min)
			buf = append(buf, `"`...)
		}
		if ax.Max != nil && !math.IsNaN(*ax.Max) && !math.IsInf(*ax.Max, 0) {
			buf = append(buf, ` max="`...)
			buf = chartAppendFloat(buf, *ax.Max)
			buf = append(buf, `"`...)
		}
		if ax.MajorUnit != nil && *ax.MajorUnit > 0 && !math.IsNaN(*ax.MajorUnit) && !math.IsInf(*ax.MajorUnit, 0) {
			buf = append(buf, ` majorUnit="`...)
			buf = chartAppendFloat(buf, *ax.MajorUnit)
			buf = append(buf, `"`...)
		}
		buf = append(buf, `/>`...)
	} else {
		buf = append(buf, `<cx:catScaling gapWidth="0.5"/>`...)
	}
	if strings.TrimSpace(ax.Title) != "" && !ax.Hidden {
		buf = append(buf, `<cx:title><cx:tx><cx:txData><cx:v>`...)
		buf = appendXMLEscaped(buf, ax.Title)
		buf = append(buf, `</cx:v></cx:txData></cx:tx></cx:title>`...)
	}
	showMajor := isVal
	if ax.ShowMajorGridlines != nil {
		showMajor = *ax.ShowMajorGridlines
	}
	if showMajor && !ax.Hidden {
		buf = append(buf, `<cx:majorGridlines/>`...)
	}
	if ax.ShowMinorGridlines && !ax.Hidden {
		buf = append(buf, `<cx:minorGridlines/>`...)
	}
	if !ax.Hidden {
		buf = append(buf, `<cx:tickLabels/>`...)
	}
	if ax.NumFmt != "" {
		buf = append(buf, `<cx:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, ax.NumFmt)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</cx:axis>`...)
}

// parsePublicChartXMLWithTheme 使用指定文档主题配色从c:chartSpace或cx:chartSpace反序列化公开Chart模型
// 入参: data 图表XML原始字节, theme 文档主题数据
// 返回: *Chart 反序列化后的图表模型, error 解析失败错误
func parsePublicChartXMLWithTheme(data []byte, theme *themeData) (*Chart, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty chart xml", ErrUnsupportedFormat)
	}
	dec := xml.NewDecoder(bytes.NewReader(data))
	rootFound := false
	rootIsEx := false
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
		}
		if se, ok := tok.(xml.StartElement); ok && !rootFound {
			rootFound = true
			if se.Name.Local != "chartSpace" {
				return nil, fmt.Errorf("%w: unexpected chart root element", ErrUnsupportedFormat)
			}
			if strings.Contains(strings.ToLower(se.Name.Space), "chartex") {
				rootIsEx = true
			}
		}
	}
	if !rootFound {
		return nil, fmt.Errorf("%w: missing chartSpace root element", ErrUnsupportedFormat)
	}
	if rootIsEx || isChartExXML(data) {
		return parsePublicChartExXML(data, theme)
	}
	cs := parseChartSpace(data, nil)
	if cs == nil {
		return nil, fmt.Errorf("%w: failed to parse chartSpace", ErrUnsupportedFormat)
	}
	out := &Chart{
		Date1904:      cs.date1904,
		DispBlanksAs:  cs.dispBlanksAs,
		StyleID:       cs.styleID,
		ShowDataTable: cs.dTable != nil,
		RawXML:        bytes.Clone(data),
	}
	if cs.hasPlotVisOnly {
		pv := cs.plotVisOnly
		out.PlotVisOnly = &pv
	}
	if cs.roundedCorners {
		rc := true
		out.RoundedCorners = &rc
	}
	if cs.title != nil {
		out.Title = cs.title.text
		out.TitleLayout = chartManualLayoutToPublic(cs.title.layout)
	}
	if cs.view3D != nil {
		out.View3D = chartView3DToPublic(cs.view3D)
	}
	out.ManualLayout = chartManualLayoutToPublic(cs.plotLayout)
	if cs.legend == nil {
		out.Legend = ChartLegend{Position: "none"}
	} else {
		out.Legend = ChartLegend{
			Position:     cs.legend.pos,
			Overlay:      cs.legend.overlay,
			ManualLayout: chartManualLayoutToPublic(cs.legend.layout),
		}
	}
	if cs.hasSP {
		out.Background, out.Border = chartDMLSPToPublic(cs.spPr, theme)
	}
	if cs.plotHasSP {
		out.PlotBackground, out.PlotBorder = chartDMLSPToPublic(cs.plotSP, theme)
	}
	if len(cs.charts) == 0 {
		out.Type = ChartBar
		return out, nil
	}
	primaryPlotIdx := 0
	for i := range cs.charts {
		xAx, yAx := findPlotAxisPair(cs, &cs.charts[i])
		valAx := yAx
		if isChartHorizontalBar(&cs.charts[i]) {
			valAx = xAx
		}
		if valAx != nil && (valAx.pos == "l" || (isChartHorizontalBar(&cs.charts[i]) && valAx.pos == "b")) {
			primaryPlotIdx = i
			break
		}
	}
	firstType := chartPlotKindToPublicType(&cs.charts[0])
	allSameType := true
	for i := 1; i < len(cs.charts); i++ {
		if chartPlotKindToPublicType(&cs.charts[i]) != firstType {
			allSameType = false
			break
		}
	}
	if allSameType {
		out.Type = firstType
	} else {
		out.Type = ChartCombo
	}
	var primaryCatAx, primaryValAx, secondaryValAx *chartAxis
	if !chartIsPieFamily(chartPlotKindToPublicType(&cs.charts[primaryPlotIdx])) {
		px, py := findPlotAxisPair(cs, &cs.charts[primaryPlotIdx])
		if isChartHorizontalBar(&cs.charts[primaryPlotIdx]) {
			primaryCatAx = py
			primaryValAx = px
		} else {
			primaryCatAx = px
			primaryValAx = py
		}
		if primaryCatAx != nil && primaryCatAx.id >= 0 {
			out.CategoryAxis = chartAxisToPublic(primaryCatAx)
		}
		if primaryValAx != nil && primaryValAx.id >= 0 {
			out.ValueAxis = chartAxisToPublic(primaryValAx)
		}
	}
	for _, id := range cs.axisOrder {
		if ax := cs.axes[id]; ax != nil && ax.kind == "serAx" {
			dax := chartAxisToPublic(ax)
			out.DepthAxis = &dax
			break
		}
	}
	for i := range cs.charts {
		pl := &cs.charts[i]
		pType := chartPlotKindToPublicType(pl)
		if chartIsPieFamily(pType) {
			continue
		}
		px, py := findPlotAxisPair(cs, pl)
		catAx, valAx := px, py
		if isChartHorizontalBar(pl) {
			catAx, valAx = py, px
		}
		if valAx != nil && valAx.id >= 0 && (primaryValAx == nil || valAx.id != primaryValAx.id) {
			secondaryValAx = valAx
			axPub := chartAxisToPublic(valAx)
			out.SecondaryValueAxis = &axPub
			if catAx != nil && catAx.id >= 0 && (primaryCatAx == nil || catAx.id != primaryCatAx.id) {
				scPub := chartAxisToPublic(catAx)
				out.SecondaryCategoryAxis = &scPub
			}
			break
		}
	}
	isMultiPlot := len(cs.charts) > 1
	allSameVary := isMultiPlot && cs.charts[0].hasVaryColors
	firstVary := false
	if len(cs.charts) > 0 {
		firstVary = cs.charts[0].varyColors
	}
	if allSameVary {
		for i := 1; i < len(cs.charts); i++ {
			if !cs.charts[i].hasVaryColors || cs.charts[i].varyColors != firstVary {
				allSameVary = false
				break
			}
		}
	}
	if !isMultiPlot && len(cs.charts) == 1 && cs.charts[0].hasVaryColors {
		vc := cs.charts[0].varyColors
		out.VaryColors = &vc
	} else if allSameVary {
		vc := firstVary
		out.VaryColors = &vc
	}
	allSameGrouping := true
	commonGrouping := ""
	hasGroupingPlot := false
	for i := range cs.charts {
		pType := chartPlotKindToPublicType(&cs.charts[i])
		if pType == ChartBar || pType == ChartBarHorizontal || pType == ChartBar3D || pType == ChartBar3DHorizontal || pType == ChartLine || pType == ChartLine3D || pType == ChartArea || pType == ChartArea3D {
			if !hasGroupingPlot {
				commonGrouping = cs.charts[i].grouping
				hasGroupingPlot = true
			} else if cs.charts[i].grouping != commonGrouping {
				allSameGrouping = false
			}
		}
	}
	if hasGroupingPlot && (!isMultiPlot || allSameGrouping) {
		out.Grouping = commonGrouping
	}
	hasBarProps := false
	hasPieProps := false
	var items []chartReadSeriesItem
	seq := 0
	for i := range cs.charts {
		pl := &cs.charts[i]
		pType := chartPlotKindToPublicType(pl)
		if !isMultiPlot && out.DataLabels == nil && pl.dLbls != nil {
			out.DataLabels = chartDataLabelsToPublic(pl.dLbls, theme)
		}
		if out.UpDownBars == nil && pl.upDownBars != nil {
			out.UpDownBars = chartUpDownBarsToPublic(pl.upDownBars, theme)
		}
		if !hasBarProps && (pType == ChartBar || pType == ChartBarHorizontal || pType == ChartBar3D || pType == ChartBar3DHorizontal) {
			out.GapWidth = int(math.Round(pl.gapWidth))
			if pl.hasOverlap {
				out.Overlap = int(math.Round(pl.overlap))
			}
			if pl.shape3D != "" {
				out.Bar3DShape = pl.shape3D
			}
			hasBarProps = true
		}
		if !hasPieProps && (pType == ChartPie || pType == ChartPie3D || pType == ChartDoughnut || pType == ChartOfPie) {
			out.FirstSliceAngle = int(math.Round(pl.firstSliceAng))
			if pl.hasHoleSize {
				out.HoleSize = int(math.Round(pl.holeSize))
			}
			if pType == ChartOfPie {
				out.OfPieType = pl.ofPieType
				out.SplitType = pl.splitType
				out.SplitPos = pl.splitPos
				if len(pl.custSplit) > 0 {
					out.SecondPiePoints = append([]int(nil), pl.custSplit...)
				}
				out.SecondPieSize = int(math.Round(pl.secondPieSize))
			}
			hasPieProps = true
		}
		if pType == ChartSurface || pType == ChartSurface3D {
			out.Wireframe = pl.wireframe
		}
		isSecondaryPlot := false
		if secondaryValAx != nil && !chartIsPieFamily(pType) {
			px, py := findPlotAxisPair(cs, pl)
			valAx := py
			if isChartHorizontalBar(pl) {
				valAx = px
			}
			if valAx != nil && valAx.id == secondaryValAx.id {
				isSecondaryPlot = true
			}
		}
		supportsGrouping := pType == ChartBar || pType == ChartBarHorizontal || pType == ChartBar3D || pType == ChartBar3DHorizontal || pType == ChartLine || pType == ChartLine3D || pType == ChartArea || pType == ChartArea3D
		for si := range pl.series {
			s := &pl.series[si]
			ps := ChartSeries{
				Name:            s.name,
				NameFormula:     s.nameFormula,
				Type:            pType,
				SecondaryAxis:   isSecondaryPlot,
				CategoryFormula: s.catFormula,
				ValueFormula:    s.valFormula,
				XFormula:        s.xFormula,
				BubbleFormula:   s.bubbleFormula,
			}
			if isMultiPlot && supportsGrouping && pl.grouping != "" {
				ps.Grouping = pl.grouping
			}
			if isMultiPlot && pl.hasVaryColors {
				vc := pl.varyColors
				ps.VaryColors = &vc
			}
			if len(s.cats) > 0 {
				ps.Categories = append([]string(nil), s.cats...)
			}
			if len(s.catLevels) > 1 {
				ps.CategoryLevels = make([][]string, len(s.catLevels))
				for li, lv := range s.catLevels {
					ps.CategoryLevels[li] = append([]string(nil), lv...)
				}
			}
			if len(s.vals) > 0 {
				ps.Values = append([]float64(nil), s.vals...)
			}
			if len(s.xVals) > 0 {
				ps.XValues = append([]float64(nil), s.xVals...)
			}
			if len(s.bubbleSizes) > 0 {
				ps.BubbleSizes = append([]float64(nil), s.bubbleSizes...)
			}
			if s.hasSmooth {
				ps.Smooth = s.smooth
			} else if pl.smooth || pl.scatterStyle == "smooth" || pl.scatterStyle == "smoothMarker" {
				ps.Smooth = true
			}
			if s.marker != nil {
				ps.Marker = s.marker.symbol
				if s.marker.size > 0 && s.marker.size != chartDefaultMarkerPt {
					ps.MarkerSize = s.marker.size
				}
				if s.marker.hasSP {
					ps.MarkerFill, ps.MarkerStroke = chartDMLSPToPublic(s.marker.spPr, theme)
				}
			}
			if s.invertIfNegative {
				ps.InvertIfNegative = true
			}
			if s.hasInvertFill {
				f, _ := chartDMLSPToPublic(dmlShapeProps{Fill: s.invertFill}, theme)
				ps.InvertFill = f
			}
			if s.hasExplosion {
				ps.Explosion = int(math.Round(s.explosion))
			}
			if s.hasSP {
				ps.Fill, ps.Stroke = chartDMLSPToPublic(s.spPr, theme)
			}
			if isMultiPlot && pl.dLbls != nil {
				mergedDL := chartMergeInternalDataLabels(pl.dLbls, s.dLbls)
				ps.DataLabels = chartDataLabelsToPublic(mergedDL, theme)
				if s.dLbls != nil && s.dLbls.extRangeFormula != "" {
					ps.DataLabelsRange = s.dLbls.extRangeFormula
				} else if pl.dLbls.extRangeFormula != "" {
					ps.DataLabelsRange = pl.dLbls.extRangeFormula
				}
				if s.dLbls != nil && len(s.dLbls.extRangeVals) > 0 {
					ps.CustomDataLabels = append([]string(nil), s.dLbls.extRangeVals...)
				} else if len(pl.dLbls.extRangeVals) > 0 {
					ps.CustomDataLabels = append([]string(nil), pl.dLbls.extRangeVals...)
				}
			} else if s.dLbls != nil {
				ps.DataLabels = chartDataLabelsToPublic(s.dLbls, theme)
				if s.dLbls.extRangeFormula != "" {
					ps.DataLabelsRange = s.dLbls.extRangeFormula
				}
				if len(s.dLbls.extRangeVals) > 0 {
					ps.CustomDataLabels = append([]string(nil), s.dLbls.extRangeVals...)
				}
			}
			if s.extLabelRangeFormula != "" {
				ps.DataLabelsRange = s.extLabelRangeFormula
			}
			if len(s.extLabelRangeVals) > 0 {
				ps.CustomDataLabels = append([]string(nil), s.extLabelRangeVals...)
			}
			if len(s.trendlines) > 0 {
				ps.Trendlines = make([]ChartTrendline, 0, len(s.trendlines))
				for ti := range s.trendlines {
					if pt := chartTrendlineToPublic(&s.trendlines[ti], theme); pt != nil {
						ps.Trendlines = append(ps.Trendlines, *pt)
					}
				}
				if len(ps.Trendlines) > 0 {
					ps.Trendline = &ps.Trendlines[0]
				}
			}
			if len(s.errBars) > 0 {
				ps.ErrorBarsList = make([]ChartErrorBars, 0, len(s.errBars))
				for ei := range s.errBars {
					if pe := chartErrBarsToPublic(&s.errBars[ei], theme); pe != nil {
						ps.ErrorBarsList = append(ps.ErrorBarsList, *pe)
					}
				}
				if len(ps.ErrorBarsList) > 0 {
					ps.ErrorBars = &ps.ErrorBarsList[0]
				}
			}
			if len(s.dPts) > 0 {
				ps.DataPoints = chartDataPointsToPublic(s.dPts, theme)
			}
			ord := s.order
			if !s.hasOrder {
				if s.idx > 0 {
					ord = s.idx
				} else {
					ord = seq
				}
			}
			items = append(items, chartReadSeriesItem{order: ord, idx: seq, ser: ps})
			seq++
		}
	}
	sort.SliceStable(items, func(i, j int) bool {
		if items[i].order != items[j].order {
			return items[i].order < items[j].order
		}
		return items[i].idx < items[j].idx
	})
	if len(items) > 0 {
		out.Series = make([]ChartSeries, len(items))
		for i, it := range items {
			out.Series[i] = it.ser
		}
	}
	return out, nil
}

// parsePublicChartExXML 从Office 365 cx:chartSpace XML字节反序列化为公开Chart模型
// 入参: data ChartEx XML原始字节, theme 文档主题数据
// 返回: *Chart 反序列化后的图表模型, error 解析失败错误
func parsePublicChartExXML(data []byte, theme *themeData) (*Chart, error) {
	cx := parseCXChartSpace(data, nil)
	if cx == nil {
		return nil, fmt.Errorf("%w: failed to parse cx:chartSpace", ErrUnsupportedFormat)
	}
	out := &Chart{
		IsChartEx: true,
		RawXML:    bytes.Clone(data),
	}
	if cx.title != nil {
		out.Title = cx.title.text
	}
	if cx.legend == nil {
		out.Legend = ChartLegend{Position: "none"}
	} else {
		out.Legend = ChartLegend{
			Position: cx.legend.pos,
			Overlay:  cx.legend.overlay,
		}
	}
	if cx.hasSP {
		out.Background, out.Border = chartDMLSPToPublic(cx.spPr, theme)
	}
	if cx.plotHasSP {
		out.PlotBackground, out.PlotBorder = chartDMLSPToPublic(cx.plotSP, theme)
	}
	if cx.catAxis != nil {
		out.CategoryAxis = cxAxisToPublic(cx.catAxis)
	}
	if cx.valAxis != nil {
		out.ValueAxis = cxAxisToPublic(cx.valAxis)
	}
	if len(cx.series) == 0 {
		out.Type = ChartWaterfall
		return out, nil
	}
	out.Type = chartExLayoutIDToPublicType(cx.series[0].layoutID)
	out.Series = make([]ChartSeries, 0, len(cx.series))
	for i, s := range cx.series {
		st := chartExLayoutIDToPublicType(s.layoutID)
		dt := cx.data[s.dataID]
		if dt == nil && i < len(cx.dataOrder) {
			dt = cx.data[cx.dataOrder[i]]
		}
		ps := ChartSeries{
			Name:              s.name,
			Type:              st,
			BinCount:          s.binCount,
			BinWidth:          s.binWidth,
			BinByCategory:     s.binByCategory,
			QuartileMethod:    s.quartileMethod,
			ParentLabelLayout: s.parentLabelLayout,
		}
		if s.hasConnectorLines {
			v := s.showConnectorLines
			ps.ShowConnectorLines = &v
		}
		if s.hasConnectorSP {
			_, ps.ConnectorStroke = chartDMLSPToPublic(s.connectorSP, theme)
		}
		if s.hasOverflowBin {
			v := s.overflowBin
			ps.OverflowBin = &v
		}
		if s.hasUnderflowBin {
			v := s.underflowBin
			ps.UnderflowBin = &v
		}
		if s.hasShowMeanLine {
			v := s.showMeanLine
			ps.ShowMeanLine = &v
		}
		if s.hasShowMeanMarker {
			v := s.showMeanMarker
			ps.ShowMeanMarker = &v
		}
		if s.hasShowInnerPoints {
			v := s.showInnerPoints
			ps.ShowInnerPoints = &v
		}
		if s.hasShowOutliers {
			v := s.showOutliers
			ps.ShowOutliers = &v
		}
		if len(s.dataPoints) > 0 {
			keys := make([]int, 0, len(s.dataPoints))
			for k := range s.dataPoints {
				keys = append(keys, k)
			}
			sort.Ints(keys)
			for _, k := range keys {
				dp := s.dataPoints[k]
				if dp == nil || !dp.hasSP {
					continue
				}
				f, stDP := chartDMLSPToPublic(dp.spPr, theme)
				ps.DataPoints = append(ps.DataPoints, ChartDataPoint{Index: dp.idx, Fill: f, Stroke: stDP})
			}
		}
		if dt != nil {
			ps.CategoryFormula = dt.catFormula
			ps.ValueFormula = dt.valFormula
			if len(dt.cats) > 0 {
				ps.Categories = append([]string(nil), dt.cats...)
			}
			if len(dt.catLevels) > 1 {
				ps.CategoryLevels = make([][]string, len(dt.catLevels))
				for li, lv := range dt.catLevels {
					ps.CategoryLevels[li] = append([]string(nil), lv...)
				}
			}
			if len(dt.vals) > 0 {
				ps.Values = append([]float64(nil), dt.vals...)
			}
		}
		if s.hasSP {
			ps.Fill, ps.Stroke = chartDMLSPToPublic(s.spPr, theme)
		}
		if s.hasDataLabels {
			ps.DataLabels = &ChartDataLabels{
				ShowValue:    s.showVal,
				ShowCategory: s.showCat,
				ShowSeries:   s.showSer,
				Position:     s.dataLabelPos,
			}
		}
		if len(s.subtotals) > 0 {
			subs := make([]int, 0, len(s.subtotals))
			for idx := range s.subtotals {
				subs = append(subs, idx)
			}
			sort.Ints(subs)
			ps.Subtotals = subs
		}
		out.Series = append(out.Series, ps)
	}
	return out, nil
}

// chartNormalizePlotType 将图表类型归一化为具体支持的非组合基础图表类型
// 入参: t 待归一化的图表类型枚举
// 返回: ChartType 归一化后的基础图表类型
func chartNormalizePlotType(t ChartType) ChartType {
	switch t {
	case ChartBar, ChartBarHorizontal, ChartBar3D, ChartBar3DHorizontal, ChartLine, ChartLine3D, ChartArea, ChartArea3D, ChartPie, ChartPie3D, ChartDoughnut, ChartOfPie, ChartScatter, ChartBubble, ChartRadar, ChartStock, ChartSurface, ChartSurface3D:
		return t
	default:
		return ChartBar
	}
}

// chartResolveSeriesType 结合图表主类型与系列覆写类型求解单个系列的最终图表类型
// 入参: chartType 图表主类型, serType 系列覆写类型
// 返回: ChartType 最终生效的基础图表类型
func chartResolveSeriesType(chartType, serType ChartType) ChartType {
	if serType != "" && serType != ChartCombo {
		return chartNormalizePlotType(serType)
	}
	if chartType == ChartCombo || chartType == "" {
		return ChartBar
	}
	return chartNormalizePlotType(chartType)
}

// chartIsPieFamily 判断图表类型是否属于无坐标轴的饼图、环形图或复合饼图家族
// 入参: t 图表类型枚举
// 返回: bool 是否为饼图家族
func chartIsPieFamily(t ChartType) bool {
	return t == ChartPie || t == ChartPie3D || t == ChartDoughnut || t == ChartOfPie
}

// chartIs3DType 判断图表类型是否为三维立体图表变体
// 入参: t 图表类型枚举
// 返回: bool 是否为三维图表
func chartIs3DType(t ChartType) bool {
	return t == ChartBar3D || t == ChartBar3DHorizontal || t == ChartLine3D || t == ChartArea3D || t == ChartPie3D || t == ChartSurface3D
}

// chartNeedsSeriesAxis 判断图表类型是否需要第三条系列深度轴(serAx)
// 入参: t 图表类型枚举
// 返回: bool 是否需要serAx
func chartNeedsSeriesAxis(t ChartType) bool {
	return t == ChartSurface || t == ChartSurface3D || t == ChartLine3D || t == ChartArea3D
}

// chartIsXYType 判断图表类型是否为双数值坐标轴的散点图或气泡图
// 入参: t 图表类型枚举
// 返回: bool 是否为XY双数值轴图表
func chartIsXYType(t ChartType) bool {
	return t == ChartScatter || t == ChartBubble
}

// chartGroupSeriesForWrite 将全部系列按最终图表类型与主次轴归并为一个或多个有序子图组
// 入参: c 图表模型指针
// 返回: []chartWritePlotGroup 归并后的子图组切片, bool 是否全部为饼图家族
func chartGroupSeriesForWrite(c *Chart) ([]chartWritePlotGroup, bool) {
	if len(c.Series) == 0 {
		baseType := chartNormalizePlotType(c.Type)
		return []chartWritePlotGroup{{chartType: baseType}}, chartIsPieFamily(baseType)
	}
	type groupKey struct {
		t   ChartType
		sec bool
	}
	idxMap := make(map[groupKey]int, 4)
	groups := make([]chartWritePlotGroup, 0, 4)
	allPie := true
	for i, ser := range c.Series {
		st := chartResolveSeriesType(c.Type, ser.Type)
		sec := ser.SecondaryAxis && !chartIsPieFamily(st)
		if !chartIsPieFamily(st) {
			allPie = false
		}
		k := groupKey{t: st, sec: sec}
		gi, ok := idxMap[k]
		if !ok {
			gi = len(groups)
			idxMap[k] = gi
			groups = append(groups, chartWritePlotGroup{chartType: st, secondary: sec})
		}
		groups[gi].series = append(groups[gi].series, chartWriteSeriesItem{idx: i, ser: ser})
	}
	return groups, allPie
}

// chartDefaultSeriesCategories 从系列集合中提取首个非空分类标签、多级分类与公式供次轴共享回退
// 入参: c 图表模型指针
// 返回: []string 默认分类标签列表, [][]string 默认多级分类列表, string 默认分类单元格公式
func chartDefaultSeriesCategories(c *Chart) ([]string, [][]string, string) {
	for _, s := range c.Series {
		if len(s.Categories) > 0 || len(s.CategoryLevels) > 0 || s.CategoryFormula != "" {
			return s.Categories, s.CategoryLevels, s.CategoryFormula
		}
	}
	return nil, nil, ""
}

// chartAppendBoolTag 写出ECMA-376标准CT_Boolean自闭合标签
// 入参: buf 目标XML字节缓冲, tag 标签名称, v 布尔值
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendBoolTag(buf []byte, tag string, v bool) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if v {
		return append(buf, ` val="1"/>`...)
	}
	return append(buf, ` val="0"/>`...)
}

// chartAppendFloat 将有限浮点数按高精度无冗余格式追加到缓冲
// 入参: buf 目标XML字节缓冲, v 待格式化浮点数
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendFloat(buf []byte, v float64) []byte {
	if math.IsNaN(v) || math.IsInf(v, 0) || v == 0 {
		return append(buf, '0')
	}
	return strconv.AppendFloat(buf, v, 'g', 15, 64)
}

// chartAppendTitleXML 写出标准DrawingML富文本<c:title>节点并支持多行换行分段
// 入参: buf 目标XML字节缓冲, text 标题文本内容
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendTitleXML(buf []byte, text string) []byte {
	return chartAppendTitleWithLayoutXML(buf, text, nil)
}

// chartAppendTitleWithLayoutXML 写出带可选手动布局的<c:title>富文本节点
// 入参: buf 目标XML字节缓冲, text 标题文本内容, layout 可选手动布局配置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendTitleWithLayoutXML(buf []byte, text string, layout *ChartManualLayout) []byte {
	buf = append(buf, `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>`...)
	lines := strings.Split(text, "\n")
	for _, line := range lines {
		buf = append(buf, `<a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang="zh-CN"/><a:t>`...)
		buf = appendXMLEscaped(buf, line)
		buf = append(buf, `</a:t></a:r></a:p>`...)
	}
	buf = append(buf, `</c:rich></c:tx>`...)
	buf = chartAppendLayoutXML(buf, layout, false)
	return append(buf, `<c:overlay val="0"/></c:title>`...)
}

// chartAppendLayoutXML 写出标准<c:layout>及可选<c:manualLayout>归一化定位节点
// 入参: buf 目标XML字节缓冲, ml 手动布局配置, isPlotArea 是否用于绘图区
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendLayoutXML(buf []byte, ml *ChartManualLayout, isPlotArea bool) []byte {
	if ml == nil || ml.W <= 0 || ml.H <= 0 {
		return append(buf, `<c:layout/>`...)
	}
	buf = append(buf, `<c:layout><c:manualLayout>`...)
	if isPlotArea {
		buf = append(buf, `<c:layoutTarget val="inner"/>`...)
	}
	buf = append(buf, `<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="`...)
	buf = chartAppendFloat(buf, ml.X)
	buf = append(buf, `"/><c:y val="`...)
	buf = chartAppendFloat(buf, ml.Y)
	buf = append(buf, `"/><c:w val="`...)
	buf = chartAppendFloat(buf, ml.W)
	buf = append(buf, `"/><c:h val="`...)
	buf = chartAppendFloat(buf, ml.H)
	return append(buf, `"/></c:manualLayout></c:layout>`...)
}

// chartAppendView3DXML 按ECMA-376 CT_View3D严格子元素顺序写出<c:view3D>节点
// 入参: buf 目标XML字节缓冲, v3 三维视角配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendView3DXML(buf []byte, v3 *ChartView3D) []byte {
	if v3 == nil {
		return buf
	}
	buf = append(buf, `<c:view3D>`...)
	rotX := v3.RotX
	if rotX < -90 {
		rotX = -90
	}
	if rotX > 90 {
		rotX = 90
	}
	buf = append(buf, `<c:rotX val="`...)
	buf = strconv.AppendInt(buf, int64(rotX), 10)
	buf = append(buf, `"/>`...)
	if v3.HPercent > 0 {
		hp := v3.HPercent
		if hp < 5 {
			hp = 5
		}
		if hp > 500 {
			hp = 500
		}
		buf = append(buf, `<c:hPercent val="`...)
		buf = strconv.AppendInt(buf, int64(hp), 10)
		buf = append(buf, `"/>`...)
	}
	rotY := v3.RotY % 360
	if rotY < 0 {
		rotY += 360
	}
	buf = append(buf, `<c:rotY val="`...)
	buf = strconv.AppendInt(buf, int64(rotY), 10)
	buf = append(buf, `"/>`...)
	if v3.DepthPercent > 0 {
		dp := v3.DepthPercent
		if dp < 20 {
			dp = 20
		}
		if dp > 2000 {
			dp = 2000
		}
		buf = append(buf, `<c:depthPercent val="`...)
		buf = strconv.AppendInt(buf, int64(dp), 10)
		buf = append(buf, `"/>`...)
	}
	if v3.RightAngleAx != nil {
		buf = chartAppendBoolTag(buf, "c:rAngAx", *v3.RightAngleAx)
	}
	if v3.Perspective > 0 {
		ps := v3.Perspective
		if ps > 240 {
			ps = 240
		}
		buf = append(buf, `<c:perspective val="`...)
		buf = strconv.AppendInt(buf, int64(ps), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</c:view3D>`...)
}

// chartAppendUpDownBarsXML 按ECMA-376 CT_UpDownBars严格子元素顺序写出<c:upDownBars>节点
// 入参: buf 目标XML字节缓冲, ud 涨跌柱配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendUpDownBarsXML(buf []byte, ud *ChartUpDownBars) []byte {
	if ud == nil {
		return buf
	}
	buf = append(buf, `<c:upDownBars>`...)
	gap := ud.GapWidth
	if gap <= 0 {
		gap = 150
	}
	if gap > 500 {
		gap = 500
	}
	buf = append(buf, `<c:gapWidth val="`...)
	buf = strconv.AppendInt(buf, int64(gap), 10)
	buf = append(buf, `"/>`...)
	if ud.UpFill != nil || ud.UpStroke != nil {
		buf = append(buf, `<c:upBars>`...)
		buf = chartAppendSPPrXML(buf, ud.UpFill, ud.UpStroke)
		buf = append(buf, `</c:upBars>`...)
	} else {
		buf = append(buf, `<c:upBars/>`...)
	}
	if ud.DownFill != nil || ud.DownStroke != nil {
		buf = append(buf, `<c:downBars>`...)
		buf = chartAppendSPPrXML(buf, ud.DownFill, ud.DownStroke)
		buf = append(buf, `</c:downBars>`...)
	} else {
		buf = append(buf, `<c:downBars/>`...)
	}
	return append(buf, `</c:upDownBars>`...)
}

// chartAppendSPPrXML 将可选填充与描边样式序列化为标准DrawingML<c:spPr>节点
// 入参: buf 目标XML字节缓冲, fill 填充画刷指针, stroke 描边样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSPPrXML(buf []byte, fill *ScenePaint, stroke *SceneStroke) []byte {
	return chartAppendSPPrTagXML(buf, "c:spPr", fill, stroke)
}

// chartAppendSPPrTagXML 使用指定标签名将可选填充与描边序列化为形状属性节点
// 入参: buf 目标XML字节缓冲, tag 外层属性标签名, fill 填充画刷指针, stroke 描边样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSPPrTagXML(buf []byte, tag string, fill *ScenePaint, stroke *SceneStroke) []byte {
	if fill == nil && stroke == nil {
		return buf
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
	if fill != nil {
		buf = pptxAppendPaintXML(buf, fill, gfxgo.Rect{})
	}
	if stroke != nil {
		buf = pptxAppendStrokeXML(buf, "a:ln", stroke, gfxgo.Rect{})
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// chartDataLabelPosAllowed 判断指定数据标签位置枚举在目标图表类型下是否符合ECMA-376规范
// 入参: plotType 子图基础类型, pos 数据标签位置枚举
// 返回: bool 该位置枚举是否合法
func chartDataLabelPosAllowed(plotType ChartType, pos string) bool {
	switch plotType {
	case ChartBar, ChartBarHorizontal, ChartBar3D, ChartBar3DHorizontal:
		return pos == "ctr" || pos == "inBase" || pos == "inEnd" || pos == "outEnd"
	case ChartLine, ChartLine3D, ChartStock, ChartScatter, ChartBubble:
		return pos == "b" || pos == "ctr" || pos == "l" || pos == "r" || pos == "t"
	case ChartPie, ChartPie3D, ChartDoughnut, ChartOfPie:
		return pos == "bestFit" || pos == "ctr" || pos == "inEnd" || pos == "outEnd"
	default:
		return false
	}
}

// chartAppendDataLabelsXML 按ECMA-376严格子元素顺序写出<c:dLbls>数据标签节点（含数字格式、框体样式、气泡大小、引导线样式及外部范围扩展）
// 入参: buf 目标XML字节缓冲, dl 数据标签配置指针, plotType 子图基础类型
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendDataLabelsXML(buf []byte, dl *ChartDataLabels, plotType ChartType) []byte {
	return chartAppendDataLabelsExtXML(buf, dl, plotType, false)
}

// chartAppendDataLabelsExtXML 写出<c:dLbls>并在hasExtRange为true时追加c15:showDataLabelsRange扩展标记
// 入参: buf 目标XML字节缓冲, dl 数据标签配置指针, plotType 子图基础类型, hasExtRange 是否启用外部单元格标签范围
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendDataLabelsExtXML(buf []byte, dl *ChartDataLabels, plotType ChartType, hasExtRange bool) []byte {
	if dl == nil && !hasExtRange {
		return buf
	}
	if dl == nil {
		dl = &ChartDataLabels{}
	}
	buf = append(buf, `<c:dLbls>`...)
	if dl.NumFmt != "" {
		buf = append(buf, `<c:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, dl.NumFmt)
		buf = append(buf, `" sourceLinked="0"/>`...)
	}
	buf = chartAppendSPPrXML(buf, dl.Fill, dl.Stroke)
	if dl.Position != "" && chartDataLabelPosAllowed(plotType, dl.Position) {
		buf = append(buf, `<c:dLblPos val="`...)
		buf = appendXMLEscaped(buf, dl.Position)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `<c:showLegendKey val="0"/>`...)
	buf = chartAppendBoolTag(buf, "c:showVal", dl.ShowValue)
	buf = chartAppendBoolTag(buf, "c:showCatName", dl.ShowCategory)
	buf = chartAppendBoolTag(buf, "c:showSerName", dl.ShowSeries)
	buf = chartAppendBoolTag(buf, "c:showPercent", dl.ShowPercent)
	buf = chartAppendBoolTag(buf, "c:showBubbleSize", dl.ShowBubbleSize)
	if dl.Separator != "" {
		buf = append(buf, `<c:separator>`...)
		buf = appendXMLEscaped(buf, dl.Separator)
		buf = append(buf, `</c:separator>`...)
	}
	if dl.ShowLeaderLines || dl.LeaderLineStroke != nil || chartIsPieFamily(plotType) {
		buf = chartAppendBoolTag(buf, "c:showLeaderLines", dl.ShowLeaderLines || dl.LeaderLineStroke != nil)
	}
	if dl.LeaderLineStroke != nil {
		buf = append(buf, `<c:leaderLines>`...)
		buf = chartAppendSPPrXML(buf, nil, dl.LeaderLineStroke)
		buf = append(buf, `</c:leaderLines>`...)
	}
	if hasExtRange {
		buf = append(buf, `<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:showDataLabelsRange val="1"/></c:ext></c:extLst>`...)
	}
	return append(buf, `</c:dLbls>`...)
}

// chartAppendTrendlineXML 按ECMA-376 CT_Trendline严格子元素顺序写出完整<c:trendline>节点（含强制截距intercept）
// 入参: buf 目标XML字节缓冲, spec 趋势线配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendTrendlineXML(buf []byte, spec *ChartTrendline) []byte {
	if spec == nil {
		return buf
	}
	k := strings.TrimSpace(spec.Type)
	switch k {
	case "linear", "exp", "log", "poly", "power", "movingAvg":
	default:
		return buf
	}
	buf = append(buf, `<c:trendline>`...)
	if spec.Stroke != nil {
		buf = chartAppendSPPrXML(buf, nil, spec.Stroke)
	}
	buf = append(buf, `<c:trendlineType val="`...)
	buf = append(buf, k...)
	buf = append(buf, `"/>`...)
	if k == "poly" {
		ord := spec.Order
		if ord < 2 {
			ord = 2
		}
		if ord > 6 {
			ord = 6
		}
		buf = append(buf, `<c:order val="`...)
		buf = strconv.AppendInt(buf, int64(ord), 10)
		buf = append(buf, `"/>`...)
	} else if k == "movingAvg" {
		per := spec.Period
		if per < 2 {
			per = 2
		}
		buf = append(buf, `<c:period val="`...)
		buf = strconv.AppendInt(buf, int64(per), 10)
		buf = append(buf, `"/>`...)
	}
	if spec.Forward != 0 && !math.IsNaN(spec.Forward) && !math.IsInf(spec.Forward, 0) {
		buf = append(buf, `<c:forward val="`...)
		buf = chartAppendFloat(buf, spec.Forward)
		buf = append(buf, `"/>`...)
	}
	if spec.Backward != 0 && !math.IsNaN(spec.Backward) && !math.IsInf(spec.Backward, 0) {
		buf = append(buf, `<c:backward val="`...)
		buf = chartAppendFloat(buf, spec.Backward)
		buf = append(buf, `"/>`...)
	}
	if spec.Intercept != nil && !math.IsNaN(*spec.Intercept) && !math.IsInf(*spec.Intercept, 0) {
		buf = append(buf, `<c:intercept val="`...)
		buf = chartAppendFloat(buf, *spec.Intercept)
		buf = append(buf, `"/>`...)
	}
	if spec.DispRSqr {
		buf = append(buf, `<c:dispRSqr val="1"/>`...)
	}
	if spec.DispEq {
		buf = append(buf, `<c:dispEq val="1"/>`...)
	}
	return append(buf, `</c:trendline>`...)
}

// chartAppendErrorBarsXML 按ECMA-376 CT_ErrBars严格子元素顺序写出<c:errBars>节点
// 入参: buf 目标XML字节缓冲, eb 误差线配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendErrorBarsXML(buf []byte, eb *ChartErrorBars) []byte {
	if eb == nil {
		return buf
	}
	dir := strings.TrimSpace(eb.Dir)
	if dir != "x" && dir != "y" {
		dir = "y"
	}
	barType := strings.TrimSpace(eb.BarType)
	if barType != "both" && barType != "minus" && barType != "plus" {
		barType = "both"
	}
	valType := strings.TrimSpace(eb.ValType)
	switch valType {
	case "cust", "fixedVal", "percentage", "stdDev", "stdErr":
	default:
		valType = "fixedVal"
	}
	buf = append(buf, `<c:errBars><c:errDir val="`...)
	buf = append(buf, dir...)
	buf = append(buf, `"/><c:errBarType val="`...)
	buf = append(buf, barType...)
	buf = append(buf, `"/><c:errValType val="`...)
	buf = append(buf, valType...)
	buf = append(buf, `"/>`...)
	if eb.NoEndCap {
		buf = append(buf, `<c:noEndCap val="1"/>`...)
	}
	if valType == "cust" {
		buf = chartAppendNumericXML(buf, "c:plus", eb.PlusFormula, eb.Plus, "General")
		buf = chartAppendNumericXML(buf, "c:minus", eb.MinusFormula, eb.Minus, "General")
	} else if valType != "stdErr" || eb.Val > 0 {
		buf = append(buf, `<c:val val="`...)
		buf = chartAppendFloat(buf, eb.Val)
		buf = append(buf, `"/>`...)
	}
	if eb.Stroke != nil {
		buf = chartAppendSPPrXML(buf, nil, eb.Stroke)
	}
	return append(buf, `</c:errBars>`...)
}

// chartAppendDataPointsXML 按索引升序写出全部单点<c:dPt>覆写节点（含负值反转填充与自定义标记）
// 入参: buf 目标XML字节缓冲, dpts 单点覆写配置切片, plotType 子图基础类型
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendDataPointsXML(buf []byte, dpts []ChartDataPoint, plotType ChartType) []byte {
	if len(dpts) == 0 {
		return buf
	}
	ordered := append([]ChartDataPoint(nil), dpts...)
	sort.SliceStable(ordered, func(i, j int) bool { return ordered[i].Index < ordered[j].Index })
	for _, dp := range ordered {
		if dp.Index < 0 {
			continue
		}
		buf = append(buf, `<c:dPt><c:idx val="`...)
		buf = strconv.AppendInt(buf, int64(dp.Index), 10)
		buf = append(buf, `"/>`...)
		if dp.InvertIfNegative {
			buf = append(buf, `<c:invertIfNegative val="1"/>`...)
		}
		if (dp.Marker != "" || dp.MarkerSize > 0 || dp.MarkerFill != nil || dp.MarkerStroke != nil) && (plotType == ChartLine || plotType == ChartLine3D || plotType == ChartStock || plotType == ChartScatter || plotType == ChartRadar) {
			buf = chartAppendMarkerFullXML(buf, dp.Marker, dp.MarkerSize, dp.MarkerFill, dp.MarkerStroke)
		}
		if dp.Explosion > 0 && chartIsPieFamily(plotType) {
			buf = append(buf, `<c:explosion val="`...)
			buf = strconv.AppendInt(buf, int64(dp.Explosion), 10)
			buf = append(buf, `"/>`...)
		}
		buf = chartAppendSPPrXML(buf, dp.Fill, dp.Stroke)
		if dp.InvertFill != nil {
			buf = append(buf, `<c:extLst><c:ext uri="{6F2FD392-5A00-4E33-BA5B-928B9A62715A}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:invertSolidFillFmt>`...)
			buf = chartAppendSPPrTagXML(buf, "c14:spPr", dp.InvertFill, nil)
			buf = append(buf, `</c14:invertSolidFillFmt></c:ext></c:extLst>`...)
		}
		buf = append(buf, `</c:dPt>`...)
	}
	return buf
}

// chartAppendMarkerFullXML 写出含符号、尺寸与填充描边样式的完整<c:marker>节点
// 入参: buf 目标XML字节缓冲, symbol 标记符号名称, size 标记尺寸(pt), fill 标记填充画刷, stroke 标记描边样式
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendMarkerFullXML(buf []byte, symbol string, size float64, fill *ScenePaint, stroke *SceneStroke) []byte {
	sym := strings.TrimSpace(symbol)
	if sym == "" && size <= 0 && fill == nil && stroke == nil {
		return buf
	}
	if sym == "" {
		sym = "auto"
	}
	switch sym {
	case "auto", "circle", "dash", "diamond", "dot", "none", "plus", "square", "star", "triangle", "x":
	default:
		sym = "circle"
	}
	buf = append(buf, `<c:marker><c:symbol val="`...)
	buf = append(buf, sym...)
	buf = append(buf, `"/>`...)
	if sym != "none" {
		sz := int(math.Round(size))
		if sz < 2 {
			sz = 5
		}
		if sz > 72 {
			sz = 72
		}
		buf = append(buf, `<c:size val="`...)
		buf = strconv.AppendInt(buf, int64(sz), 10)
		buf = append(buf, `"/>`...)
		buf = chartAppendSPPrXML(buf, fill, stroke)
	}
	return append(buf, `</c:marker>`...)
}

// chartAppendCategoryWithLevelsXML 写出<c:cat>单级或多级分类节点（存在多级CategoryLevels时输出multiLvlStrRef）
// 入参: buf 目标XML字节缓冲, formula 分类单元格公式, cats 单级分类标签切片, catLevels 多级分类标签切片
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendCategoryWithLevelsXML(buf []byte, formula string, cats []string, catLevels [][]string) []byte {
	if len(catLevels) > 1 {
		maxLen := 0
		for _, lv := range catLevels {
			if len(lv) > maxLen {
				maxLen = len(lv)
			}
		}
		if maxLen > 0 {
			buf = append(buf, `<c:cat><c:multiLvlStrRef>`...)
			if formula != "" {
				buf = append(buf, `<c:f>`...)
				buf = appendXMLEscaped(buf, formula)
				buf = append(buf, `</c:f>`...)
			} else {
				buf = append(buf, `<c:f/>`...)
			}
			buf = append(buf, `<c:multiLvlStrCache><c:ptCount val="`...)
			buf = strconv.AppendInt(buf, int64(maxLen), 10)
			buf = append(buf, `"/>`...)
			for _, lv := range catLevels {
				buf = append(buf, `<c:lvl>`...)
				for idx, txt := range lv {
					if txt == "" {
						continue
					}
					buf = append(buf, `<c:pt idx="`...)
					buf = strconv.AppendInt(buf, int64(idx), 10)
					buf = append(buf, `"><c:v>`...)
					buf = appendXMLEscaped(buf, txt)
					buf = append(buf, `</c:v></c:pt>`...)
				}
				buf = append(buf, `</c:lvl>`...)
			}
			return append(buf, `</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`...)
		}
	}
	if len(cats) == 0 && len(catLevels) == 1 && len(catLevels[0]) > 0 {
		cats = catLevels[0]
	}
	return chartAppendCategoryXML(buf, formula, cats)
}

// chartAppendCategoryXML 写出<c:cat>分类标签节点并同时支持单元格公式引用与离线字符串缓存
// 入参: buf 目标XML字节缓冲, formula 分类单元格公式, cats 分类标签字符串切片
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendCategoryXML(buf []byte, formula string, cats []string) []byte {
	if formula == "" && len(cats) == 0 {
		return buf
	}
	buf = append(buf, `<c:cat>`...)
	if formula != "" {
		buf = append(buf, `<c:strRef><c:f>`...)
		buf = appendXMLEscaped(buf, formula)
		buf = append(buf, `</c:f>`...)
		if len(cats) > 0 {
			buf = append(buf, `<c:strCache><c:ptCount val="`...)
			buf = strconv.AppendInt(buf, int64(len(cats)), 10)
			buf = append(buf, `"/>`...)
			for i, cat := range cats {
				buf = append(buf, `<c:pt idx="`...)
				buf = strconv.AppendInt(buf, int64(i), 10)
				buf = append(buf, `"><c:v>`...)
				buf = appendXMLEscaped(buf, cat)
				buf = append(buf, `</c:v></c:pt>`...)
			}
			buf = append(buf, `</c:strCache>`...)
		}
		buf = append(buf, `</c:strRef>`...)
	} else {
		buf = append(buf, `<c:strLit><c:ptCount val="`...)
		buf = strconv.AppendInt(buf, int64(len(cats)), 10)
		buf = append(buf, `"/>`...)
		for i, cat := range cats {
			buf = append(buf, `<c:pt idx="`...)
			buf = strconv.AppendInt(buf, int64(i), 10)
			buf = append(buf, `"><c:v>`...)
			buf = appendXMLEscaped(buf, cat)
			buf = append(buf, `</c:v></c:pt>`...)
		}
		buf = append(buf, `</c:strLit>`...)
	}
	return append(buf, `</c:cat>`...)
}

// chartAppendNumericXML 写出<c:val>/<c:xVal>/<c:yVal>/<c:bubbleSize>数值节点并兼顾公式引用与完整数值缓存
// 入参: buf 目标XML字节缓冲, tag 外层数值标签名, formula 数值单元格公式, vals 数值切片, numFmt 数字格式代码
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendNumericXML(buf []byte, tag, formula string, vals []float64, numFmt string) []byte {
	if formula == "" && len(vals) == 0 {
		return buf
	}
	fmtCode := numFmt
	if fmtCode == "" {
		fmtCode = "General"
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
	if formula != "" {
		buf = append(buf, `<c:numRef><c:f>`...)
		buf = appendXMLEscaped(buf, formula)
		buf = append(buf, `</c:f>`...)
		if len(vals) > 0 {
			buf = append(buf, `<c:numCache><c:formatCode>`...)
			buf = appendXMLEscaped(buf, fmtCode)
			buf = append(buf, `</c:formatCode><c:ptCount val="`...)
			buf = strconv.AppendInt(buf, int64(len(vals)), 10)
			buf = append(buf, `"/>`...)
			for i, v := range vals {
				if math.IsNaN(v) || math.IsInf(v, 0) {
					continue
				}
				buf = append(buf, `<c:pt idx="`...)
				buf = strconv.AppendInt(buf, int64(i), 10)
				buf = append(buf, `"><c:v>`...)
				buf = chartAppendFloat(buf, v)
				buf = append(buf, `</c:v></c:pt>`...)
			}
			buf = append(buf, `</c:numCache>`...)
		}
		buf = append(buf, `</c:numRef>`...)
	} else {
		buf = append(buf, `<c:numLit><c:formatCode>`...)
		buf = appendXMLEscaped(buf, fmtCode)
		buf = append(buf, `</c:formatCode><c:ptCount val="`...)
		buf = strconv.AppendInt(buf, int64(len(vals)), 10)
		buf = append(buf, `"/>`...)
		for i, v := range vals {
			if math.IsNaN(v) || math.IsInf(v, 0) {
				continue
			}
			buf = append(buf, `<c:pt idx="`...)
			buf = strconv.AppendInt(buf, int64(i), 10)
			buf = append(buf, `"><c:v>`...)
			buf = chartAppendFloat(buf, v)
			buf = append(buf, `</c:v></c:pt>`...)
		}
		buf = append(buf, `</c:numLit>`...)
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// chartNormalizeGrouping 按目标图表类型规范化分组枚举值确保严格满足ECMA-376类型约束
// 入参: plotType 子图基础类型, grouping 原始分组字符串
// 返回: string 规范化后的分组枚举值
func chartNormalizeGrouping(plotType ChartType, grouping string) string {
	g := strings.TrimSpace(grouping)
	if plotType == ChartBar || plotType == ChartBarHorizontal || plotType == ChartBar3D || plotType == ChartBar3DHorizontal {
		switch g {
		case "clustered", "stacked", "percentStacked", "standard":
			if plotType != ChartBar3D && plotType != ChartBar3DHorizontal && g == "standard" {
				return "clustered"
			}
			return g
		default:
			return "clustered"
		}
	}
	switch g {
	case "standard", "stacked", "percentStacked":
		return g
	default:
		return "standard"
	}
}

// chartResolveScatterStyle 根据系列平滑曲线、描边与标记点配置推断合规scatterStyle枚举值
// 入参: items 子图组内系列条目切片
// 返回: string 散点图样式枚举值
func chartResolveScatterStyle(items []chartWriteSeriesItem) string {
	hasSmooth := false
	hasStroke := false
	allNoMarker := len(items) > 0
	for _, it := range items {
		if it.ser.Smooth {
			hasSmooth = true
		}
		if it.ser.Stroke != nil && it.ser.Stroke.Paint.Kind != ScenePaintNone {
			hasStroke = true
		}
		if it.ser.Marker != "none" {
			allNoMarker = false
		}
	}
	if hasSmooth {
		if allNoMarker {
			return "smooth"
		}
		return "smoothMarker"
	}
	if hasStroke {
		if allNoMarker {
			return "line"
		}
		return "lineMarker"
	}
	if allNoMarker {
		return "line"
	}
	return "marker"
}

// chartResolveRadarStyle 根据系列填充与标记配置推断合规radarStyle枚举值
// 入参: items 子图组内系列条目切片
// 返回: string 雷达图样式枚举值
func chartResolveRadarStyle(items []chartWriteSeriesItem) string {
	hasFill := false
	hasMarker := false
	for _, it := range items {
		if it.ser.Fill != nil && it.ser.Fill.Kind != ScenePaintNone {
			hasFill = true
		}
		if it.ser.Marker != "" && it.ser.Marker != "none" {
			hasMarker = true
		}
	}
	if hasFill {
		return "filled"
	}
	if hasMarker {
		return "marker"
	}
	return "standard"
}

// chartAppendPlotGroupXML 按各图表类型严格Schema顺序写出单个子图容器及其系列、数据标签与绑定坐标轴ID
// 入参: buf 目标XML字节缓冲, c 图表模型指针, grp 归并后的子图组, catAxID 绑定的分类轴ID, valAxID 绑定的数值轴ID, defCats 回退分类标签列表, defCatLevels 回退多级分类列表, defCatFormula 回退分类单元格公式, valNumFmt 数值轴数字格式代码
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendPlotGroupXML(buf []byte, c *Chart, grp chartWritePlotGroup, catAxID, valAxID int64, defCats []string, defCatLevels [][]string, defCatFormula, valNumFmt string) []byte {
	varyColors := chartIsPieFamily(grp.chartType)
	hasSeriesVary := false
	for _, it := range grp.series {
		if it.ser.VaryColors != nil {
			varyColors = *it.ser.VaryColors
			hasSeriesVary = true
			break
		}
	}
	if !hasSeriesVary && c.VaryColors != nil {
		varyColors = *c.VaryColors
	}
	resolveGrouping := func() string {
		for _, it := range grp.series {
			if g := strings.TrimSpace(it.ser.Grouping); g != "" {
				return chartNormalizeGrouping(grp.chartType, g)
			}
		}
		return chartNormalizeGrouping(grp.chartType, c.Grouping)
	}
	appendAxIDs := func(b []byte) []byte {
		b = append(b, `<c:axId val="`...)
		b = strconv.AppendInt(b, catAxID, 10)
		b = append(b, `"/><c:axId val="`...)
		b = strconv.AppendInt(b, valAxID, 10)
		b = append(b, `"/>`...)
		if chartNeedsSeriesAxis(grp.chartType) {
			b = append(b, `<c:axId val="`...)
			b = strconv.AppendInt(b, chartPrimarySerAxID, 10)
			b = append(b, `"/>`...)
		}
		return b
	}
	appendSeries := func(b []byte) []byte {
		for idxInGrp, it := range grp.series {
			var fallbackCats []string
			var fallbackCatLevels [][]string
			fallbackFormula := ""
			if grp.secondary && idxInGrp == 0 {
				fallbackCats = defCats
				fallbackCatLevels = defCatLevels
				fallbackFormula = defCatFormula
			}
			b = chartAppendSeriesXML(b, grp.chartType, it, fallbackCats, fallbackCatLevels, fallbackFormula, valNumFmt)
		}
		return b
	}
	switch grp.chartType {
	case ChartBar, ChartBarHorizontal, ChartBar3D, ChartBar3DHorizontal:
		barDir := "col"
		if grp.chartType == ChartBarHorizontal || grp.chartType == ChartBar3DHorizontal {
			barDir = "bar"
		}
		grouping := resolveGrouping()
		is3DBar := grp.chartType == ChartBar3D || grp.chartType == ChartBar3DHorizontal
		tag := "c:barChart"
		if is3DBar {
			tag = "c:bar3DChart"
		}
		buf = append(buf, '<')
		buf = append(buf, tag...)
		buf = append(buf, `><c:barDir val="`...)
		buf = append(buf, barDir...)
		buf = append(buf, `"/><c:grouping val="`...)
		buf = append(buf, grouping...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		gap := c.GapWidth
		if gap <= 0 {
			gap = 150
		}
		if gap > 500 {
			gap = 500
		}
		buf = append(buf, `<c:gapWidth val="`...)
		buf = strconv.AppendInt(buf, int64(gap), 10)
		buf = append(buf, `"/>`...)
		if !is3DBar {
			overlap := c.Overlap
			writeOverlap := overlap != 0
			if !writeOverlap && (grouping == "stacked" || grouping == "percentStacked") {
				overlap = 100
				writeOverlap = true
			}
			if writeOverlap {
				if overlap < -100 {
					overlap = -100
				}
				if overlap > 100 {
					overlap = 100
				}
				buf = append(buf, `<c:overlap val="`...)
				buf = strconv.AppendInt(buf, int64(overlap), 10)
				buf = append(buf, `"/>`...)
			}
		} else if sh := strings.TrimSpace(c.Bar3DShape); sh == "box" || sh == "cylinder" || sh == "cone" || sh == "coneToMax" || sh == "pyramid" || sh == "pyramidToMax" {
			buf = append(buf, `<c:shape val="`...)
			buf = append(buf, sh...)
			buf = append(buf, `"/>`...)
		}
		buf = appendAxIDs(buf)
		buf = append(buf, "</"...)
		buf = append(buf, tag...)
		return append(buf, '>')
	case ChartLine:
		grouping := resolveGrouping()
		buf = append(buf, `<c:lineChart><c:grouping val="`...)
		buf = append(buf, grouping...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		if c.UpDownBars != nil {
			buf = chartAppendUpDownBarsXML(buf, c.UpDownBars)
		}
		buf = append(buf, `<c:marker val="0"/><c:smooth val="0"/>`...)
		buf = appendAxIDs(buf)
		return append(buf, `</c:lineChart>`...)
	case ChartLine3D:
		grouping := resolveGrouping()
		buf = append(buf, `<c:line3DChart><c:grouping val="`...)
		buf = append(buf, grouping...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = appendAxIDs(buf)
		return append(buf, `</c:line3DChart>`...)
	case ChartStock:
		buf = append(buf, `<c:stockChart>`...)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = append(buf, `<c:hiLowLines/>`...)
		if c.UpDownBars != nil {
			buf = chartAppendUpDownBarsXML(buf, c.UpDownBars)
		} else if len(grp.series) >= 4 {
			buf = chartAppendUpDownBarsXML(buf, &ChartUpDownBars{GapWidth: 150})
		}
		buf = appendAxIDs(buf)
		return append(buf, `</c:stockChart>`...)
	case ChartArea, ChartArea3D:
		grouping := resolveGrouping()
		tag := "c:areaChart"
		if grp.chartType == ChartArea3D {
			tag = "c:area3DChart"
		}
		buf = append(buf, '<')
		buf = append(buf, tag...)
		buf = append(buf, `><c:grouping val="`...)
		buf = append(buf, grouping...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = appendAxIDs(buf)
		buf = append(buf, "</"...)
		buf = append(buf, tag...)
		return append(buf, '>')
	case ChartPie:
		buf = append(buf, `<c:pieChart>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		ang := c.FirstSliceAngle % 360
		if ang < 0 {
			ang += 360
		}
		buf = append(buf, `<c:firstSliceAng val="`...)
		buf = strconv.AppendInt(buf, int64(ang), 10)
		return append(buf, `"/></c:pieChart>`...)
	case ChartPie3D:
		buf = append(buf, `<c:pie3DChart>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		return append(buf, `</c:pie3DChart>`...)
	case ChartOfPie:
		ofType := strings.TrimSpace(c.OfPieType)
		if ofType != "bar" {
			ofType = "pie"
		}
		splitType := strings.TrimSpace(c.SplitType)
		switch splitType {
		case "auto", "pos", "val", "percent", "cust":
		default:
			if len(c.SecondPiePoints) > 0 {
				splitType = "cust"
			} else {
				splitType = "pos"
			}
		}
		splitPos := c.SplitPos
		if splitPos <= 0 && splitType == "pos" {
			splitPos = 2
		}
		secSize := c.SecondPieSize
		if secSize < 5 || secSize > 200 {
			secSize = 75
		}
		buf = append(buf, `<c:ofPieChart><c:ofPieType val="`...)
		buf = append(buf, ofType...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = append(buf, `<c:splitType val="`...)
		buf = append(buf, splitType...)
		buf = append(buf, `"/>`...)
		if splitType == "cust" && len(c.SecondPiePoints) > 0 {
			buf = append(buf, `<c:custSplit>`...)
			for _, pt := range c.SecondPiePoints {
				if pt >= 0 {
					buf = append(buf, `<c:secondPiePt val="`...)
					buf = strconv.AppendInt(buf, int64(pt), 10)
					buf = append(buf, `"/>`...)
				}
			}
			buf = append(buf, `</c:custSplit>`...)
		} else if splitType != "auto" {
			buf = append(buf, `<c:splitPos val="`...)
			buf = chartAppendFloat(buf, splitPos)
			buf = append(buf, `"/>`...)
		}
		if c.FirstSliceAngle != 0 {
			ang := c.FirstSliceAngle % 360
			if ang < 0 {
				ang += 360
			}
			buf = append(buf, `<c:firstSliceAng val="`...)
			buf = strconv.AppendInt(buf, int64(ang), 10)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `<c:secondPieSize val="`...)
		buf = strconv.AppendInt(buf, int64(secSize), 10)
		return append(buf, `"/><c:serLines/></c:ofPieChart>`...)
	case ChartDoughnut:
		buf = append(buf, `<c:doughnutChart>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		ang := c.FirstSliceAngle % 360
		if ang < 0 {
			ang += 360
		}
		buf = append(buf, `<c:firstSliceAng val="`...)
		buf = strconv.AppendInt(buf, int64(ang), 10)
		hole := c.HoleSize
		if hole <= 0 {
			hole = 50
		}
		if hole < 10 {
			hole = 10
		}
		if hole > 90 {
			hole = 90
		}
		buf = append(buf, `"/><c:holeSize val="`...)
		buf = strconv.AppendInt(buf, int64(hole), 10)
		return append(buf, `"/></c:doughnutChart>`...)
	case ChartScatter:
		style := chartResolveScatterStyle(grp.series)
		buf = append(buf, `<c:scatterChart><c:scatterStyle val="`...)
		buf = append(buf, style...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = appendAxIDs(buf)
		return append(buf, `</c:scatterChart>`...)
	case ChartBubble:
		buf = append(buf, `<c:bubbleChart>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = append(buf, `<c:bubble3D val="0"/><c:bubbleScale val="100"/><c:showNegBubbles val="0"/><c:sizeRepresents val="area"/>`...)
		buf = appendAxIDs(buf)
		return append(buf, `</c:bubbleChart>`...)
	case ChartRadar:
		style := chartResolveRadarStyle(grp.series)
		buf = append(buf, `<c:radarChart><c:radarStyle val="`...)
		buf = append(buf, style...)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:varyColors", varyColors)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = appendAxIDs(buf)
		return append(buf, `</c:radarChart>`...)
	case ChartSurface, ChartSurface3D:
		tag := "c:surfaceChart"
		if grp.chartType == ChartSurface3D {
			tag = "c:surface3DChart"
		}
		buf = append(buf, '<')
		buf = append(buf, tag...)
		buf = append(buf, '>')
		if c.Wireframe {
			buf = append(buf, `<c:wireframe val="1"/>`...)
		}
		buf = appendSeries(buf)
		buf = appendAxIDs(buf)
		buf = append(buf, "</"...)
		buf = append(buf, tag...)
		return append(buf, '>')
	default:
		return buf
	}
}

// chartAppendSeriesXML 严格按对应CT_*Ser的Schema顺序写出单个<c:ser>系列节点
// 入参: buf 目标XML字节缓冲, plotType 子图基础类型, item 带索引的系列条目, fallbackCats 回退分类标签列表, fallbackCatLevels 回退多级分类列表, fallbackCatFormula 回退分类单元格公式, valNumFmt 数值数字格式代码
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSeriesXML(buf []byte, plotType ChartType, item chartWriteSeriesItem, fallbackCats []string, fallbackCatLevels [][]string, fallbackCatFormula, valNumFmt string) []byte {
	s := item.ser
	buf = append(buf, `<c:ser><c:idx val="`...)
	buf = strconv.AppendInt(buf, int64(item.idx), 10)
	buf = append(buf, `"/><c:order val="`...)
	buf = strconv.AppendInt(buf, int64(item.idx), 10)
	buf = append(buf, `"/>`...)
	if s.NameFormula != "" {
		buf = append(buf, `<c:tx><c:strRef><c:f>`...)
		buf = appendXMLEscaped(buf, s.NameFormula)
		buf = append(buf, `</c:f>`...)
		if s.Name != "" {
			buf = append(buf, `<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>`...)
			buf = appendXMLEscaped(buf, s.Name)
			buf = append(buf, `</c:v></c:pt></c:strCache>`...)
		}
		buf = append(buf, `</c:strRef></c:tx>`...)
	} else if s.Name != "" {
		buf = append(buf, `<c:tx><c:v>`...)
		buf = appendXMLEscaped(buf, s.Name)
		buf = append(buf, `</c:v></c:tx>`...)
	}
	buf = chartAppendSPPrXML(buf, s.Fill, s.Stroke)
	cats := s.Categories
	catLevels := s.CategoryLevels
	catFormula := s.CategoryFormula
	if len(cats) == 0 && len(catLevels) == 0 && catFormula == "" && (len(fallbackCats) > 0 || len(fallbackCatLevels) > 0) {
		cats = fallbackCats
		catLevels = fallbackCatLevels
		catFormula = fallbackCatFormula
	}
	hasExtLabels := s.DataLabelsRange != "" || len(s.CustomDataLabels) > 0
	appendSerExtLst := func(b []byte) []byte {
		if s.InvertFill == nil && !hasExtLabels {
			return b
		}
		b = append(b, `<c:extLst>`...)
		if s.InvertFill != nil {
			b = append(b, `<c:ext uri="{6F2FD392-5A00-4E33-BA5B-928B9A62715A}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:invertSolidFillFmt>`...)
			b = chartAppendSPPrTagXML(b, "c14:spPr", s.InvertFill, nil)
			b = append(b, `</c14:invertSolidFillFmt></c:ext>`...)
		}
		if hasExtLabels {
			b = append(b, `<c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange>`...)
			if s.DataLabelsRange != "" {
				b = append(b, `<c15:f>`...)
				b = appendXMLEscaped(b, s.DataLabelsRange)
				b = append(b, `</c15:f>`...)
			}
			if len(s.CustomDataLabels) > 0 {
				b = append(b, `<c15:dlblRangeCache><c:ptCount val="`...)
				b = strconv.AppendInt(b, int64(len(s.CustomDataLabels)), 10)
				b = append(b, `"/>`...)
				for idx, txt := range s.CustomDataLabels {
					b = append(b, `<c:pt idx="`...)
					b = strconv.AppendInt(b, int64(idx), 10)
					b = append(b, `"><c:v>`...)
					b = appendXMLEscaped(b, txt)
					b = append(b, `</c:v></c:pt>`...)
				}
				b = append(b, `</c15:dlblRangeCache>`...)
			}
			b = append(b, `</c15:datalabelsRange></c:ext>`...)
		}
		return append(b, `</c:extLst>`...)
	}
	switch plotType {
	case ChartBar, ChartBarHorizontal, ChartBar3D, ChartBar3DHorizontal:
		buf = chartAppendBoolTag(buf, "c:invertIfNegative", s.InvertIfNegative || s.InvertFill != nil)
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendSeriesTrendlinesXML(buf, s)
		buf = chartAppendSeriesErrorBarsXML(buf, s)
		buf = chartAppendCategoryWithLevelsXML(buf, catFormula, cats, catLevels)
		buf = chartAppendNumericXML(buf, "c:val", s.ValueFormula, s.Values, valNumFmt)
		buf = appendSerExtLst(buf)
	case ChartLine, ChartLine3D, ChartStock:
		buf = chartAppendMarkerFullXML(buf, s.Marker, s.MarkerSize, s.MarkerFill, s.MarkerStroke)
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendSeriesTrendlinesXML(buf, s)
		buf = chartAppendSeriesErrorBarsXML(buf, s)
		buf = chartAppendCategoryWithLevelsXML(buf, catFormula, cats, catLevels)
		buf = chartAppendNumericXML(buf, "c:val", s.ValueFormula, s.Values, valNumFmt)
		if plotType != ChartStock {
			buf = chartAppendBoolTag(buf, "c:smooth", s.Smooth)
		}
		buf = appendSerExtLst(buf)
	case ChartArea, ChartArea3D:
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendSeriesTrendlinesXML(buf, s)
		buf = chartAppendSeriesErrorBarsXML(buf, s)
		buf = chartAppendCategoryWithLevelsXML(buf, catFormula, cats, catLevels)
		buf = chartAppendNumericXML(buf, "c:val", s.ValueFormula, s.Values, valNumFmt)
		buf = appendSerExtLst(buf)
	case ChartPie, ChartPie3D, ChartDoughnut, ChartOfPie:
		if s.Explosion > 0 {
			buf = append(buf, `<c:explosion val="`...)
			buf = strconv.AppendInt(buf, int64(s.Explosion), 10)
			buf = append(buf, `"/>`...)
		}
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendCategoryWithLevelsXML(buf, catFormula, cats, catLevels)
		buf = chartAppendNumericXML(buf, "c:val", s.ValueFormula, s.Values, valNumFmt)
		buf = appendSerExtLst(buf)
	case ChartSurface, ChartSurface3D:
		buf = chartAppendCategoryWithLevelsXML(buf, catFormula, cats, catLevels)
		buf = chartAppendNumericXML(buf, "c:val", s.ValueFormula, s.Values, valNumFmt)
	case ChartScatter:
		buf = chartAppendMarkerFullXML(buf, s.Marker, s.MarkerSize, s.MarkerFill, s.MarkerStroke)
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendSeriesTrendlinesXML(buf, s)
		buf = chartAppendSeriesErrorBarsXML(buf, s)
		xVals := s.XValues
		if len(xVals) == 0 && s.XFormula == "" && len(s.Values) > 0 {
			xVals = make([]float64, len(s.Values))
			for i := range xVals {
				xVals[i] = float64(i + 1)
			}
		}
		buf = chartAppendNumericXML(buf, "c:xVal", s.XFormula, xVals, "General")
		buf = chartAppendNumericXML(buf, "c:yVal", s.ValueFormula, s.Values, valNumFmt)
		buf = chartAppendBoolTag(buf, "c:smooth", s.Smooth)
		buf = appendSerExtLst(buf)
	case ChartBubble:
		buf = chartAppendBoolTag(buf, "c:invertIfNegative", s.InvertIfNegative || s.InvertFill != nil)
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendSeriesTrendlinesXML(buf, s)
		buf = chartAppendSeriesErrorBarsXML(buf, s)
		xVals := s.XValues
		if len(xVals) == 0 && s.XFormula == "" && len(s.Values) > 0 {
			xVals = make([]float64, len(s.Values))
			for i := range xVals {
				xVals[i] = float64(i + 1)
			}
		}
		bSizes := s.BubbleSizes
		if len(bSizes) == 0 && s.BubbleFormula == "" && len(s.Values) > 0 {
			bSizes = make([]float64, len(s.Values))
			for i := range bSizes {
				bSizes[i] = 1
			}
		}
		buf = chartAppendNumericXML(buf, "c:xVal", s.XFormula, xVals, "General")
		buf = chartAppendNumericXML(buf, "c:yVal", s.ValueFormula, s.Values, valNumFmt)
		buf = chartAppendNumericXML(buf, "c:bubbleSize", s.BubbleFormula, bSizes, "General")
		buf = append(buf, `<c:bubble3D val="0"/>`...)
		buf = appendSerExtLst(buf)
	case ChartRadar:
		buf = chartAppendMarkerFullXML(buf, s.Marker, s.MarkerSize, s.MarkerFill, s.MarkerStroke)
		buf = chartAppendDataPointsXML(buf, s.DataPoints, plotType)
		buf = chartAppendDataLabelsExtXML(buf, s.DataLabels, plotType, hasExtLabels)
		buf = chartAppendCategoryWithLevelsXML(buf, catFormula, cats, catLevels)
		buf = chartAppendNumericXML(buf, "c:val", s.ValueFormula, s.Values, valNumFmt)
		buf = appendSerExtLst(buf)
	}
	return append(buf, `</c:ser>`...)
}

// chartAppendAxisXML 严格按ECMA-376 CT_CatAx/CT_ValAx子元素顺序写出坐标轴节点
// 入参: buf 目标XML字节缓冲, kind 坐标轴标签名, id 当前坐标轴ID, crossAx 交叉坐标轴ID, pos 坐标轴方位, ax 坐标轴配置, defaultGrid 默认是否显示主网格线, forceHidden 是否强制隐藏, defaultCrosses 默认交叉位置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendAxisXML(buf []byte, kind string, id, crossAx int64, pos string, ax ChartAxis, defaultGrid, forceHidden bool, defaultCrosses string) []byte {
	buf = append(buf, `<c:`...)
	buf = append(buf, kind...)
	buf = append(buf, `><c:axId val="`...)
	buf = strconv.AppendInt(buf, id, 10)
	buf = append(buf, `"/><c:scaling>`...)
	if kind == "valAx" && ax.LogBase >= 2 && ax.LogBase <= 1000 && !math.IsNaN(ax.LogBase) && !math.IsInf(ax.LogBase, 0) {
		buf = append(buf, `<c:logBase val="`...)
		buf = chartAppendFloat(buf, ax.LogBase)
		buf = append(buf, `"/>`...)
	}
	if ax.Reverse {
		buf = append(buf, `<c:orientation val="maxMin"/>`...)
	} else {
		buf = append(buf, `<c:orientation val="minMax"/>`...)
	}
	if ax.Max != nil && !math.IsNaN(*ax.Max) && !math.IsInf(*ax.Max, 0) {
		buf = append(buf, `<c:max val="`...)
		buf = chartAppendFloat(buf, *ax.Max)
		buf = append(buf, `"/>`...)
	}
	if ax.Min != nil && !math.IsNaN(*ax.Min) && !math.IsInf(*ax.Min, 0) {
		buf = append(buf, `<c:min val="`...)
		buf = chartAppendFloat(buf, *ax.Min)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</c:scaling>`...)
	hidden := ax.Hidden || forceHidden
	buf = chartAppendBoolTag(buf, "c:delete", hidden)
	buf = append(buf, `<c:axPos val="`...)
	buf = append(buf, pos...)
	buf = append(buf, `"/>`...)
	showMajorGrid := defaultGrid
	if ax.ShowMajorGridlines != nil {
		showMajorGrid = *ax.ShowMajorGridlines
	}
	if showMajorGrid && !hidden {
		buf = append(buf, `<c:majorGridlines/>`...)
	}
	if ax.ShowMinorGridlines && !hidden {
		buf = append(buf, `<c:minorGridlines/>`...)
	}
	if strings.TrimSpace(ax.Title) != "" && !hidden {
		buf = chartAppendTitleXML(buf, ax.Title)
	}
	if ax.NumFmt != "" {
		buf = append(buf, `<c:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, ax.NumFmt)
		buf = append(buf, `" sourceLinked="0"/>`...)
	}
	majorTM := strings.TrimSpace(ax.MajorTickMark)
	if majorTM != "in" && majorTM != "out" && majorTM != "cross" && majorTM != "none" {
		majorTM = "out"
	}
	minorTM := strings.TrimSpace(ax.MinorTickMark)
	if minorTM != "in" && minorTM != "out" && minorTM != "cross" && minorTM != "none" {
		minorTM = "none"
	}
	buf = append(buf, `<c:majorTickMark val="`...)
	buf = append(buf, majorTM...)
	buf = append(buf, `"/><c:minorTickMark val="`...)
	buf = append(buf, minorTM...)
	buf = append(buf, `"/>`...)
	tickLbl := strings.TrimSpace(ax.TickLabelPos)
	if hidden {
		tickLbl = "none"
	} else if tickLbl != "nextTo" && tickLbl != "low" && tickLbl != "high" && tickLbl != "none" {
		tickLbl = "nextTo"
	}
	buf = append(buf, `<c:tickLblPos val="`...)
	buf = append(buf, tickLbl...)
	buf = append(buf, `"/>`...)
	buf = append(buf, `<c:crossAx val="`...)
	buf = strconv.AppendInt(buf, crossAx, 10)
	buf = append(buf, `"/>`...)
	if ax.CrossesAt != nil && !math.IsNaN(*ax.CrossesAt) && !math.IsInf(*ax.CrossesAt, 0) {
		buf = append(buf, `<c:crossesAt val="`...)
		buf = chartAppendFloat(buf, *ax.CrossesAt)
		buf = append(buf, `"/>`...)
	} else {
		crosses := strings.TrimSpace(ax.Crosses)
		if crosses != "autoZero" && crosses != "min" && crosses != "max" {
			crosses = defaultCrosses
		}
		if crosses != "" {
			buf = append(buf, `<c:crosses val="`...)
			buf = append(buf, crosses...)
			buf = append(buf, `"/>`...)
		}
	}
	if kind == "catAx" {
		buf = append(buf, `<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>`...)
	} else if kind == "serAx" {
		buf = append(buf, `<c:tickLblSkip val="1"/><c:tickMarkSkip val="1"/>`...)
	} else if kind == "dateAx" {
		buf = append(buf, `<c:auto val="1"/><c:lblOffset val="100"/>`...)
		unit := strings.TrimSpace(ax.BaseTimeUnit)
		if unit == "days" || unit == "months" || unit == "years" {
			buf = append(buf, `<c:baseTimeUnit val="`...)
			buf = append(buf, unit...)
			buf = append(buf, `"/>`...)
		}
		if ax.MajorUnit != nil && *ax.MajorUnit > 0 && !math.IsNaN(*ax.MajorUnit) && !math.IsInf(*ax.MajorUnit, 0) {
			buf = append(buf, `<c:majorUnit val="`...)
			buf = chartAppendFloat(buf, *ax.MajorUnit)
			buf = append(buf, `"/>`...)
		}
	} else {
		buf = append(buf, `<c:crossBetween val="between"/>`...)
		if ax.MajorUnit != nil && *ax.MajorUnit > 0 && !math.IsNaN(*ax.MajorUnit) && !math.IsInf(*ax.MajorUnit, 0) {
			buf = append(buf, `<c:majorUnit val="`...)
			buf = chartAppendFloat(buf, *ax.MajorUnit)
			buf = append(buf, `"/>`...)
		}
		du := strings.TrimSpace(ax.DisplayUnits)
		hasCustUnit := ax.CustomDisplayUnit > 0 && !math.IsNaN(ax.CustomDisplayUnit) && !math.IsInf(ax.CustomDisplayUnit, 0)
		if du != "" || hasCustUnit {
			buf = append(buf, `<c:dispUnits>`...)
			if hasCustUnit {
				buf = append(buf, `<c:custUnit val="`...)
				buf = chartAppendFloat(buf, ax.CustomDisplayUnit)
				buf = append(buf, `"/>`...)
			} else {
				buf = append(buf, `<c:builtInUnit val="`...)
				buf = appendXMLEscaped(buf, du)
				buf = append(buf, `"/>`...)
			}
			if ax.ShowDisplayUnitsLabel == nil || *ax.ShowDisplayUnitsLabel {
				buf = append(buf, `<c:dispUnitsLbl/>`...)
			}
			buf = append(buf, `</c:dispUnits>`...)
		}
	}
	buf = append(buf, `</c:`...)
	buf = append(buf, kind...)
	return append(buf, '>')
}

// chartNormalizeLegendPos 将图例位置归一化为ECMA-376合法枚举值
// 入参: pos 原始图例位置字符串
// 返回: string 合法图例位置枚举值
func chartNormalizeLegendPos(pos string) string {
	p := strings.TrimSpace(pos)
	switch p {
	case "t", "b", "l", "r", "tr":
		return p
	default:
		return "b"
	}
}

// chartPlotKindToPublicType 将内部chartPlot类型映射为公开ChartType枚举
// 入参: pl 内部子图结构指针
// 返回: ChartType 对应的公开图表类型枚举
func chartPlotKindToPublicType(pl *chartPlot) ChartType {
	if pl == nil {
		return ChartBar
	}
	switch pl.kind {
	case "barChart":
		if pl.barDir == "bar" {
			return ChartBarHorizontal
		}
		return ChartBar
	case "bar3DChart":
		if pl.barDir == "bar" {
			return ChartBar3DHorizontal
		}
		return ChartBar3D
	case "lineChart":
		return ChartLine
	case "line3DChart":
		return ChartLine3D
	case "stockChart":
		return ChartStock
	case "areaChart":
		return ChartArea
	case "area3DChart":
		return ChartArea3D
	case "pieChart":
		return ChartPie
	case "pie3DChart":
		return ChartPie3D
	case "ofPieChart":
		return ChartOfPie
	case "doughnutChart":
		return ChartDoughnut
	case "scatterChart":
		return ChartScatter
	case "bubbleChart":
		return ChartBubble
	case "radarChart":
		return ChartRadar
	case "surfaceChart":
		return ChartSurface
	case "surface3DChart":
		return ChartSurface3D
	default:
		return ChartBar
	}
}

// chartAxisToPublic 将内部解析的chartAxis转换为公开ChartAxis模型
// 入参: ax 内部坐标轴指针
// 返回: ChartAxis 公开坐标轴模型
func chartAxisToPublic(ax *chartAxis) ChartAxis {
	if ax == nil {
		return ChartAxis{}
	}
	grid := ax.hasMajorGrid
	out := ChartAxis{
		Hidden:             ax.deleted,
		NumFmt:             ax.numFmt,
		LogBase:            ax.logBase,
		Reverse:            ax.orientation == "maxMin",
		ShowMajorGridlines: &grid,
		ShowMinorGridlines: ax.hasMinorGrid,
		Crosses:            ax.crosses,
		MajorTickMark:      ax.majorTickMark,
		MinorTickMark:      ax.minorTickMark,
		TickLabelPos:       ax.tickLblPos,
		DisplayUnits:       ax.dispUnit,
		CustomDisplayUnit:  ax.custDispUnit,
		IsDateAxis:         ax.kind == "dateAx",
		BaseTimeUnit:       ax.baseTimeUnit,
	}
	if ax.hasCrossesAt {
		v := ax.crossesAt
		out.CrossesAt = &v
	}
	if ax.hasShowDispUnitLbl {
		v := ax.showDispUnitLbl
		out.ShowDisplayUnitsLabel = &v
	}
	if ax.title != nil {
		out.Title = ax.title.text
	}
	if ax.hasMin {
		v := ax.min
		out.Min = &v
	}
	if ax.hasMax {
		v := ax.max
		out.Max = &v
	}
	if ax.hasMajorUnit {
		v := ax.majorUnit
		out.MajorUnit = &v
	}
	return out
}

// cxAxisToPublic 将内部解析的cxAxis转换为公开ChartAxis模型
// 入参: ax 内部ChartEx坐标轴指针
// 返回: ChartAxis 公开坐标轴模型
func cxAxisToPublic(ax *cxAxis) ChartAxis {
	if ax == nil {
		return ChartAxis{}
	}
	grid := ax.hasMajorGrid
	out := ChartAxis{
		Title:              ax.title,
		Hidden:             ax.hidden,
		NumFmt:             ax.numFmt,
		ShowMajorGridlines: &grid,
		ShowMinorGridlines: ax.hasMinorGrid,
	}
	if ax.hasMin {
		v := ax.min
		out.Min = &v
	}
	if ax.hasMax {
		v := ax.max
		out.Max = &v
	}
	if ax.hasMajorUnit {
		v := ax.majorUnit
		out.MajorUnit = &v
	}
	return out
}

// chartManualLayoutToPublic 将内部chartManualLayout转换为公开ChartManualLayout指针
// 入参: ml 内部手动布局结构
// 返回: *ChartManualLayout 公开手动布局指针，无效时返回nil
func chartManualLayoutToPublic(ml chartManualLayout) *ChartManualLayout {
	if !ml.has || ml.w <= 0 || ml.h <= 0 {
		return nil
	}
	return &ChartManualLayout{X: ml.x, Y: ml.y, W: ml.w, H: ml.h}
}

// chartView3DToPublic 将内部chartView3D转换为公开ChartView3D指针
// 入参: v3 内部三维视角指针
// 返回: *ChartView3D 公开三维视角指针
func chartView3DToPublic(v3 *chartView3D) *ChartView3D {
	if v3 == nil {
		return nil
	}
	out := &ChartView3D{
		RotX:         v3.rotX,
		RotY:         v3.rotY,
		Perspective:  v3.perspective,
		DepthPercent: v3.depthPercent,
		HPercent:     v3.hPercent,
	}
	if v3.hasRAngAx {
		ra := v3.rightAngleAx
		out.RightAngleAx = &ra
	}
	return out
}

// chartUpDownBarsToPublic 将内部chartUpDownBars转换为公开ChartUpDownBars指针
// 入参: ud 内部涨跌柱指针, theme 文档主题数据
// 返回: *ChartUpDownBars 公开涨跌柱指针
func chartUpDownBarsToPublic(ud *chartUpDownBars, theme *themeData) *ChartUpDownBars {
	if ud == nil {
		return nil
	}
	out := &ChartUpDownBars{
		GapWidth: int(math.Round(ud.gapWidth)),
	}
	if ud.hasUpSP {
		out.UpFill, out.UpStroke = chartDMLSPToPublic(ud.upSP, theme)
	}
	if ud.hasDownSP {
		out.DownFill, out.DownStroke = chartDMLSPToPublic(ud.downSP, theme)
	}
	return out
}

// chartTrendlineToPublic 将内部chartTrendline转换为公开ChartTrendline指针
// 入参: tr 内部趋势线指针, theme 文档主题数据
// 返回: *ChartTrendline 公开趋势线指针
func chartTrendlineToPublic(tr *chartTrendline, theme *themeData) *ChartTrendline {
	if tr == nil {
		return nil
	}
	out := &ChartTrendline{
		Type:     tr.kind,
		Order:    tr.order,
		Period:   tr.period,
		Forward:  tr.forward,
		Backward: tr.backward,
		DispEq:   tr.dispEq,
		DispRSqr: tr.dispRSqr,
	}
	if tr.hasIntercept {
		v := tr.intercept
		out.Intercept = &v
	}
	if tr.hasSP {
		_, out.Stroke = chartDMLSPToPublic(tr.spPr, theme)
	}
	return out
}

// chartErrBarsToPublic 将内部chartErrBars转换为公开ChartErrorBars指针
// 入参: eb 内部误差线指针, theme 文档主题数据
// 返回: *ChartErrorBars 公开误差线指针
func chartErrBarsToPublic(eb *chartErrBars, theme *themeData) *ChartErrorBars {
	if eb == nil {
		return nil
	}
	out := &ChartErrorBars{
		Dir:          eb.dir,
		BarType:      eb.barType,
		ValType:      eb.valType,
		Val:          eb.val,
		NoEndCap:     eb.noEndCap,
		PlusFormula:  eb.plusFormula,
		MinusFormula: eb.minusFormula,
	}
	if len(eb.plusVals) > 0 {
		out.Plus = append([]float64(nil), eb.plusVals...)
	}
	if len(eb.minusVals) > 0 {
		out.Minus = append([]float64(nil), eb.minusVals...)
	}
	if eb.hasSP {
		_, out.Stroke = chartDMLSPToPublic(eb.spPr, theme)
	}
	return out
}

// chartDataPointsToPublic 将内部dPts映射按索引升序转换为公开ChartDataPoint切片
// 入参: dpts 内部单点覆写映射表, theme 文档主题数据
// 返回: []ChartDataPoint 按索引排序的公开数据点切片
func chartDataPointsToPublic(dpts map[int]*chartDataPoint, theme *themeData) []ChartDataPoint {
	if len(dpts) == 0 {
		return nil
	}
	keys := make([]int, 0, len(dpts))
	for k := range dpts {
		keys = append(keys, k)
	}
	sort.Ints(keys)
	out := make([]ChartDataPoint, 0, len(keys))
	for _, k := range keys {
		dp := dpts[k]
		if dp == nil {
			continue
		}
		item := ChartDataPoint{Index: dp.idx}
		if dp.hasExplosion {
			item.Explosion = int(math.Round(dp.explosion))
		}
		if dp.invertIfNegative {
			item.InvertIfNegative = true
		}
		if dp.hasInvertFill {
			f, _ := chartDMLSPToPublic(dmlShapeProps{Fill: dp.invertFill}, theme)
			item.InvertFill = f
		}
		if dp.marker != nil {
			item.Marker = dp.marker.symbol
			if dp.marker.size > 0 && dp.marker.size != chartDefaultMarkerPt {
				item.MarkerSize = dp.marker.size
			}
			if dp.marker.hasSP {
				item.MarkerFill, item.MarkerStroke = chartDMLSPToPublic(dp.marker.spPr, theme)
			}
		}
		if dp.hasSP {
			item.Fill, item.Stroke = chartDMLSPToPublic(dp.spPr, theme)
		}
		out = append(out, item)
	}
	return out
}

// chartDataLabelsToPublic 将内部chartDataLabels转换为公开ChartDataLabels模型
// 入参: dl 内部数据标签指针, theme 文档主题数据
// 返回: *ChartDataLabels 公开数据标签指针，已删除或为空时返回nil
func chartDataLabelsToPublic(dl *chartDataLabels, theme *themeData) *ChartDataLabels {
	if dl == nil || dl.deleted {
		return nil
	}
	out := &ChartDataLabels{
		ShowValue:       dl.showVal,
		ShowCategory:    dl.showCatName,
		ShowSeries:      dl.showSerName,
		ShowPercent:     dl.showPercent,
		ShowBubbleSize:  dl.showBubbleSize,
		ShowLeaderLines: dl.showLeaderLines,
		Position:        dl.pos,
		NumFmt:          dl.numFmt,
		Separator:       dl.separator,
	}
	if dl.hasSP {
		out.Fill, out.Stroke = chartDMLSPToPublic(dl.spPr, theme)
	}
	if dl.hasLeaderLineSP {
		_, out.LeaderLineStroke = chartDMLSPToPublic(dl.leaderLineSP, theme)
	}
	return out
}

// chartDMLSPToPublic 使用指定文档主题将解析后的DrawingML形状属性转换为公开ScenePaint与SceneStroke指针
// 入参: sp DrawingML形状属性, theme 文档主题数据
// 返回: *ScenePaint 转换后的填充画刷指针, *SceneStroke 转换后的描边样式指针
func chartDMLSPToPublic(sp dmlShapeProps, theme *themeData) (*ScenePaint, *SceneStroke) {
	if theme == nil {
		theme = builtinDefaultTheme
	}
	bounds := gfxgo.RectXYWH(0, 0, 100, 100)
	var fill *ScenePaint
	if sp.Fill.Kind == dmlFillNone {
		p := ScenePaint{Kind: ScenePaintNone}
		fill = &p
	} else if sp.Fill.Kind != dmlFillInherit {
		p := dmlFillToScenePaint(sp.Fill, bounds, theme, nil, nil)
		if p.Kind != ScenePaintNone {
			fill = &p
		}
	}
	var stroke *SceneStroke
	if sp.Stroke.HasLine {
		if sp.Stroke.NoFill {
			stroke = &SceneStroke{Paint: ScenePaint{Kind: ScenePaintNone}}
		} else {
			stroke = dmlStrokeToSceneStroke(sp.Stroke, bounds, theme, nil, nil)
		}
	}
	return fill, stroke
}

// chartMergeInternalDataLabels 合并子图级与系列级内部数据标签配置以在组合图往返中避免跨子图串扰
// 入参: plotDL 子图级内部数据标签指针, serDL 系列级内部数据标签指针
// 返回: *chartDataLabels 合并后的内部数据标签副本
func chartMergeInternalDataLabels(plotDL, serDL *chartDataLabels) *chartDataLabels {
	if plotDL == nil {
		return serDL
	}
	if serDL == nil {
		return plotDL
	}
	cp := *plotDL
	if serDL.deleted {
		cp.deleted = true
		return &cp
	}
	cp.deleted = false
	if serDL.hasShowVal {
		cp.hasShowVal = true
		cp.showVal = serDL.showVal
	} else if serDL.showVal {
		cp.showVal = true
	}
	if serDL.hasShowCat {
		cp.hasShowCat = true
		cp.showCatName = serDL.showCatName
	} else if serDL.showCatName {
		cp.showCatName = true
	}
	if serDL.hasShowSer {
		cp.hasShowSer = true
		cp.showSerName = serDL.showSerName
	} else if serDL.showSerName {
		cp.showSerName = true
	}
	if serDL.hasShowPct {
		cp.hasShowPct = true
		cp.showPercent = serDL.showPercent
	} else if serDL.showPercent {
		cp.showPercent = true
	}
	if serDL.hasShowBubble {
		cp.hasShowBubble = true
		cp.showBubbleSize = serDL.showBubbleSize
	} else if serDL.showBubbleSize {
		cp.showBubbleSize = true
	}
	if serDL.hasLeaderLines {
		cp.hasLeaderLines = true
		cp.showLeaderLines = serDL.showLeaderLines
	} else if serDL.showLeaderLines {
		cp.showLeaderLines = true
	}
	if serDL.hasLeaderLineSP {
		cp.hasLeaderLineSP = true
		cp.leaderLineSP = serDL.leaderLineSP
	}
	if serDL.hasSP {
		cp.hasSP = true
		cp.spPr = serDL.spPr
	}
	if serDL.pos != "" {
		cp.pos = serDL.pos
	}
	if serDL.numFmt != "" {
		cp.numFmt = serDL.numFmt
	}
	if serDL.separator != "" {
		cp.separator = serDL.separator
	}
	return &cp
}

// chartFloatPtrEqual 比较两个浮点指针是否等价
// 入参: a 浮点指针A, b 浮点指针B
// 返回: bool 是否等价
func chartFloatPtrEqual(a, b *float64) bool {
	if a == nil || b == nil {
		return a == b
	}
	return *a == *b
}

// chartFloatsEqual 比较两个浮点切片是否完全相等
// 入参: a 切片A, b 切片B
// 返回: bool 是否完全相等
func chartFloatsEqual(a, b []float64) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}

// chartStrokeEqual 比较两个描边样式指针是否视觉等价
// 入参: a 描边样式A, b 描边样式B
// 返回: bool 是否等价
func chartStrokeEqual(a, b *SceneStroke) bool {
	if a == nil || b == nil {
		return a == b
	}
	return a.Width == b.Width && a.Paint.Kind == b.Paint.Kind && a.Paint.Color == b.Paint.Color && chartFloatsEqual(a.Dash, b.Dash)
}

// chartTrendlineEqual 比较两个趋势线配置是否语义等价
// 入参: a 趋势线A, b 趋势线B
// 返回: bool 是否等价
func chartTrendlineEqual(a, b ChartTrendline) bool {
	return a.Type == b.Type && a.Order == b.Order && a.Period == b.Period && a.Forward == b.Forward && a.Backward == b.Backward && chartFloatPtrEqual(a.Intercept, b.Intercept) && a.DispEq == b.DispEq && a.DispRSqr == b.DispRSqr && chartStrokeEqual(a.Stroke, b.Stroke)
}

// chartErrorBarsEqual 比较两个误差线配置是否语义等价
// 入参: a 误差线A, b 误差线B
// 返回: bool 是否等价
func chartErrorBarsEqual(a, b ChartErrorBars) bool {
	return a.Dir == b.Dir && a.BarType == b.BarType && a.ValType == b.ValType && a.Val == b.Val && a.NoEndCap == b.NoEndCap && a.PlusFormula == b.PlusFormula && a.MinusFormula == b.MinusFormula && chartFloatsEqual(a.Plus, b.Plus) && chartFloatsEqual(a.Minus, b.Minus) && chartStrokeEqual(a.Stroke, b.Stroke)
}

// chartFlattenCategoryLevels 将多级分类切片展平为经典图表可读的单级分类标签切片
// 入参: levels 多级分类切片
// 返回: []string 展平后的单级分类标签切片
func chartFlattenCategoryLevels(levels [][]string) []string {
	if len(levels) == 0 {
		return nil
	}
	if len(levels) == 1 {
		return append([]string(nil), levels[0]...)
	}
	maxLen := 0
	for _, lv := range levels {
		if len(lv) > maxLen {
			maxLen = len(lv)
		}
	}
	if maxLen == 0 {
		return nil
	}
	norm := cxNormalizeCategoryLevels(levels, maxLen)
	out := make([]string, maxLen)
	for i := 0; i < maxLen; i++ {
		var parts []string
		for lv := len(norm) - 1; lv >= 0; lv-- {
			if s := strings.TrimSpace(norm[lv][i]); s != "" {
				parts = append(parts, s)
			}
		}
		out[i] = strings.Join(parts, " ")
	}
	return out
}

// chartAppendSeriesTrendlinesXML 写出系列的全部趋势线节点并协调单数指针原地修改与复数切片避免重复输出
// 入参: buf 目标XML字节缓冲, s 图表系列配置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSeriesTrendlinesXML(buf []byte, s ChartSeries) []byte {
	if len(s.Trendlines) == 0 {
		return chartAppendTrendlineXML(buf, s.Trendline)
	}
	if s.Trendline != nil && s.Trendline != &s.Trendlines[0] {
		matched := false
		for i := range s.Trendlines {
			if chartTrendlineEqual(*s.Trendline, s.Trendlines[i]) {
				matched = true
				break
			}
		}
		if !matched {
			buf = chartAppendTrendlineXML(buf, s.Trendline)
			for i := 1; i < len(s.Trendlines); i++ {
				buf = chartAppendTrendlineXML(buf, &s.Trendlines[i])
			}
			return buf
		}
	}
	for i := range s.Trendlines {
		buf = chartAppendTrendlineXML(buf, &s.Trendlines[i])
	}
	return buf
}

// chartAppendSeriesErrorBarsXML 写出系列的全部误差线节点并协调单数指针原地修改与复数切片避免重复输出
// 入参: buf 目标XML字节缓冲, s 图表系列配置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSeriesErrorBarsXML(buf []byte, s ChartSeries) []byte {
	if len(s.ErrorBarsList) == 0 {
		return chartAppendErrorBarsXML(buf, s.ErrorBars)
	}
	if s.ErrorBars != nil && s.ErrorBars != &s.ErrorBarsList[0] {
		matched := false
		for i := range s.ErrorBarsList {
			if chartErrorBarsEqual(*s.ErrorBars, s.ErrorBarsList[i]) {
				matched = true
				break
			}
		}
		if !matched {
			normDir := func(d string) string {
				if strings.TrimSpace(d) == "x" {
					return "x"
				}
				return "y"
			}
			singleDir := normDir(s.ErrorBars.Dir)
			replaceIdx := -1
			for i := range s.ErrorBarsList {
				if normDir(s.ErrorBarsList[i].Dir) == singleDir {
					replaceIdx = i
					break
				}
			}
			if replaceIdx >= 0 {
				for i := range s.ErrorBarsList {
					if i == replaceIdx {
						buf = chartAppendErrorBarsXML(buf, s.ErrorBars)
					} else {
						buf = chartAppendErrorBarsXML(buf, &s.ErrorBarsList[i])
					}
				}
				return buf
			}
			buf = chartAppendErrorBarsXML(buf, s.ErrorBars)
			for i := range s.ErrorBarsList {
				buf = chartAppendErrorBarsXML(buf, &s.ErrorBarsList[i])
			}
			return buf
		}
	}
	for i := range s.ErrorBarsList {
		buf = chartAppendErrorBarsXML(buf, &s.ErrorBarsList[i])
	}
	return buf
}

// chartBuildExFallbackChart 将ChartEx扩展图表模型转换为经典DrawingML回退图表模型以供mc:Fallback引用
// 入参: c 原始ChartEx图表模型指针
// 返回: *Chart 等价经典图表模型指针
func chartBuildExFallbackChart(c *Chart) *Chart {
	if c == nil {
		return nil
	}
	src := c
	if len(src.Series) == 0 && len(src.RawXML) > 0 && isChartExXML(src.RawXML) {
		if parsed, err := parsePublicChartExXML(src.RawXML, nil); err == nil && parsed != nil {
			src = parsed
		}
	}
	fbType := ChartBar
	gapW := src.GapWidth
	switch src.Type {
	case ChartFunnel:
		fbType = ChartBarHorizontal
	case ChartHistogram:
		fbType = ChartBar
		if gapW == 0 {
			gapW = 1
		}
	case ChartTreemap:
		fbType = ChartPie
	case ChartSunburst:
		fbType = ChartDoughnut
	case ChartWaterfall, ChartBoxWhisker, ChartRegionMap:
		fbType = ChartBar
	default:
		if !chartIsExType(src.Type) && src.Type != "" {
			fbType = src.Type
		}
	}
	fb := &Chart{
		Type:            fbType,
		IsChartEx:       false,
		Date1904:        src.Date1904,
		Title:           src.Title,
		Grouping:        "clustered",
		StyleID:         src.StyleID,
		Legend:          src.Legend,
		CategoryAxis:    src.CategoryAxis,
		ValueAxis:       src.ValueAxis,
		DataLabels:      src.DataLabels,
		GapWidth:        gapW,
		Background:      src.Background,
		Border:          src.Border,
		PlotBackground:  src.PlotBackground,
		PlotBorder:      src.PlotBorder,
		VaryColors:      src.VaryColors,
		ShowDataTable:   src.ShowDataTable,
		HoleSize:        src.HoleSize,
		FirstSliceAngle: src.FirstSliceAngle,
	}
	if len(src.Series) > 0 {
		fb.Series = make([]ChartSeries, len(src.Series))
		for i, s := range src.Series {
			s.Type = fbType
			s.SecondaryAxis = false
			if len(s.Categories) == 0 && len(s.CategoryLevels) > 0 {
				s.Categories = chartFlattenCategoryLevels(s.CategoryLevels)
			}
			fb.Series[i] = s
		}
	} else {
		fb.Series = []ChartSeries{{Name: src.Title, Type: fbType, Categories: []string{"Item 1"}, Values: []float64{0}}}
	}
	return fb
}

// isChartEx 判断当前Chart模型是否应按Office 365 ChartEx部件格式处理
// 返回: bool 是否为ChartEx图表
func (c *Chart) isChartEx() bool {
	if c == nil {
		return false
	}
	if c.IsChartEx || chartIsExType(c.Type) {
		return true
	}
	for _, s := range c.Series {
		if chartIsExType(s.Type) {
			return true
		}
	}
	if len(c.Series) == 0 && len(c.RawXML) > 0 && isChartExXML(c.RawXML) {
		return true
	}
	return false
}

// MarshalXMLBytes 将当前Chart模型序列化为完整的DrawingML c:chartSpace或cx:chartSpace XML字节切片
// 返回: []byte 序列化后的XML字节切片, error 参数无效错误
func (c *Chart) MarshalXMLBytes() ([]byte, error) {
	if c == nil {
		return nil, ErrNilArgument
	}
	return buildChartSpaceXML(c), nil
}
