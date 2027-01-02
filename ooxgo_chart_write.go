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
	"crypto/sha256"
	"encoding/binary"
	"fmt"
	"hash"
	"io"
	"math"
	"sort"
	"strconv"
	"strings"
	"unicode/utf8"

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
	// ChartPareto 表示ChartEx帕累托图
	ChartPareto ChartType = "pareto"
	// ChartTreemap 表示ChartEx树状图
	ChartTreemap ChartType = "treemap"
	// ChartSunburst 表示ChartEx旭日图
	ChartSunburst ChartType = "sunburst"
	// ChartRegionMap 表示ChartEx区域地图
	ChartRegionMap ChartType = "regionMap"
)

// DrawingML与ChartEx图表部件内容类型、命名空间、坐标轴基准ID及默认样式常量
const (
	chartContentType                           = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
	chartExContentType                         = "application/vnd.ms-office.chartex+xml"
	chartStyleContentType                      = "application/vnd.ms-office.chartstyle+xml"
	chartColorStyleContentType                 = "application/vnd.ms-office.chartcolorstyle+xml"
	chartEmbeddedWorkbookCT                    = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
	chartRelTypeStyle                          = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
	chartRelTypeColorStyle                     = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
	chartRelTypePackage                        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
	chartNSChart                               = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	chartExNS                                  = "http://schemas.microsoft.com/office/drawing/2014/chartex"
	chartNSDrawing                             = "http://schemas.openxmlformats.org/drawingml/2006/main"
	chartNSRels                                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	chartPrimaryCatAxID        int64           = 1001
	chartPrimaryValAxID        int64           = 1002
	chartSecondCatAxID         int64           = 1003
	chartSecondValAxID         int64           = 1004
	chartPrimarySerAxID        int64           = 1005
	chartAxisFamilyCatVert     chartAxisFamily = 0
	chartAxisFamilyCatHoriz    chartAxisFamily = 1
	chartAxisFamilyXY          chartAxisFamily = 2
	chartExDefaultStyleXML                     = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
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

// chartEmptyStructFingerprint 保存零值Chart模型的基线结构指纹以区分纯RawXML透传与结构修改
var chartEmptyStructFingerprint = chartStructFingerprint(&Chart{})

// ChartType 定义DOCX/XLSX/PPTX三格式通用的原生图表类型枚举
type ChartType string

// ChartManualLayout 表示绘图区、标题或图例的归一化手动布局矩形
// X与Y为相对图表左上角的归一化偏移比例，Width与Height为归一化宽高比例
type ChartManualLayout struct {
	X      float64
	Y      float64
	Width  float64
	Height float64
}

// ChartView3D 表示三维图表的旋转视角、透视与正交轴配置
// RotationX范围为-90至90度，RotationY范围为0至359度，Perspective范围为0至240，DepthPercent为20至2000，HeightPercent为5至500
type ChartView3D struct {
	RotationX      int
	RotationY      int
	Perspective    int
	DepthPercent   int
	HeightPercent  int
	RightAngleAxes *bool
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
// Direction取"x"/"y"，BarType取"both"/"plus"/"minus"，ValueType取"cust"/"fixedVal"/"percentage"/"stdDev"/"stdErr"
type ChartErrorBars struct {
	Direction    string
	BarType      string
	ValueType    string
	Value        float64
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

// ChartTextStyle 表示图表标题、图例、坐标轴、数据表或数据标签的字体、字号、粗斜体与颜色样式
type ChartTextStyle struct {
	FontFamily string
	FontSize   float64
	Bold       bool
	Italic     bool
	Color      *gfxgo.Color
}

// ChartRichRun 表示图表标题或数据标签富文本中的单个带样式文本片段
type ChartRichRun struct {
	Text       string
	FontFamily string
	FontSize   float64
	Bold       bool
	Italic     bool
	Color      *gfxgo.Color
}

// ChartDataPointLabel 表示单个数据点的数据标签覆写配置（对应DrawingML<c:dLbl>）
type ChartDataPointLabel struct {
	Index          int
	Delete         bool
	ShowValue      *bool
	ShowCategory   *bool
	ShowSeries     *bool
	ShowPercent    *bool
	ShowLegendKey  *bool
	ShowBubbleSize *bool
	Separator      string
	Position       string
	NumberFormat   string
	Text           string
	RichText       []ChartRichRun
	Fill           *ScenePaint
	Stroke         *SceneStroke
	TextStyle      *ChartTextStyle
	ManualLayout   *ChartManualLayout
}

// ChartLegendEntry 表示图例中单条图例项的隐藏或字体样式覆写配置（对应DrawingML<c:legendEntry>）
type ChartLegendEntry struct {
	Index     int
	Delete    bool
	TextStyle *ChartTextStyle
}

// ChartLines 表示图表垂线、高低点连线或系列连线的显示开关与描边样式配置
type ChartLines struct {
	Show   bool
	Stroke *SceneStroke
}

// ChartPivotSource 表示透视图关联的数据透视表源名称、格式编号及字段按钮显示开关
type ChartPivotSource struct {
	Name             string
	FormatID         int
	ShowFieldButtons *bool
}

// ChartSurfaceStyle 表示三维图表基底、侧墙或背墙的厚度、填充与描边样式
type ChartSurfaceStyle struct {
	Thickness int
	Fill      *ScenePaint
	Stroke    *SceneStroke
}

// ChartDataTable 表示图表底部内嵌数据表的边框开关、图例项标示显示、填充边框与字体样式配置
type ChartDataTable struct {
	ShowHorizontalBorder *bool
	ShowVerticalBorder   *bool
	ShowOutline          *bool
	ShowKeys             *bool
	Fill                 *ScenePaint
	Stroke               *SceneStroke
	TextStyle            *ChartTextStyle
}

// ChartRegionMapConfig 表示ChartEx区域地图的投影方式、区域级别、地理元数据与色带填色配置
// ProjectionType支持"automatic"/"mercator"/"miller"/"albers"/"robinson"
// ViewedRegionType支持"automatic"/"dataOnly"/"countryRegion"/"world"
// ColorMode支持"sequential"/"diverging"/"categorical"
type ChartRegionMapConfig struct {
	ProjectionType   string
	ViewedRegionType string
	CultureLanguage  string
	CultureRegion    string
	ColorMode        string
	MinColor         *gfxgo.Color
	MidColor         *gfxgo.Color
	MaxColor         *gfxgo.Color
	CategoryColors   []gfxgo.Color
	GeoCacheXML      string
}

// ChartTrendlineLabel 表示趋势线公式与R²标签的数字格式、字体、颜色、填充边框与手动定位配置
type ChartTrendlineLabel struct {
	NumberFormat string
	FontFamily   string
	FontSize     float64
	Bold         bool
	Italic       bool
	Color        *gfxgo.Color
	Fill         *ScenePaint
	Stroke       *SceneStroke
	ManualLayout *ChartManualLayout
}

// ChartTrendline 表示数据系列的趋势线拟合模型、多项式阶数、移动平均周期、外推长度、强制截距、公式显示与自定义标签选项
// Type支持"linear"/"exp"/"log"/"poly"/"power"/"movingAvg"，Order最小为2，Period最小为2
type ChartTrendline struct {
	Type            string
	Order           int
	Period          int
	Forward         float64
	Backward        float64
	Intercept       *float64
	DisplayEquation bool
	DisplayRSquared bool
	Stroke          *SceneStroke
	Label           *ChartTrendlineLabel
}

// ChartLegend 表示图表图例方位、叠加模式、逐项覆写、样式与可选手动定位配置
// Position支持"t"/"b"/"l"/"r"/"tr"/"none"，缺省回退底部"b"
type ChartLegend struct {
	Position     string
	Overlay      bool
	ManualLayout *ChartManualLayout
	Fill         *ScenePaint
	Stroke       *SceneStroke
	TextStyle    *ChartTextStyle
	Entries      []ChartLegendEntry
}

// ChartAxis 表示分类轴、日期轴、主次数值轴或深度轴的刻度、格式、对数底数、显示单位、样式与网格线配置
// Crosses支持"autoZero"/"min"/"max"，CrossBetween支持"between"/"midCat"，日期轴BaseTimeUnit/MajorTimeUnit/MinorTimeUnit支持"days"/"months"/"years"
type ChartAxis struct {
	Title                 string
	TitleFormula          string
	TitleRichText         []ChartRichRun
	Hidden                bool
	Min                   *float64
	Max                   *float64
	MajorUnit             *float64
	MinorUnit             *float64
	NumberFormat          string
	LogBase               float64
	Reverse               bool
	ShowMajorGridLines    *bool
	ShowMinorGridLines    bool
	Crosses               string
	CrossesAt             *float64
	CrossBetween          string
	MajorTickMark         string
	MinorTickMark         string
	TickLabelPosition     string
	DisplayUnits          string
	CustomDisplayUnit     float64
	ShowDisplayUnitsLabel *bool
	IsDateAxis            bool
	BaseTimeUnit          string
	MajorTimeUnit         string
	MinorTimeUnit         string
	Stroke                *SceneStroke
	TextStyle             *ChartTextStyle
	TitleStyle            *ChartTextStyle
}

// ChartDataLabels 表示图表级或系列级数据标签的可见字段、位置、数字格式、框体样式、引导线、单点覆写与分隔符配置
// Position随图表类型遵循ECMA-376约束(如"ctr"/"outEnd"/"inEnd"/"inBase"/"bestFit"/"t"/"b"/"l"/"r")
type ChartDataLabels struct {
	ShowValue        bool
	ShowCategory     bool
	ShowSeries       bool
	ShowPercent      bool
	ShowLegendKey    bool
	ShowBubbleSize   bool
	ShowLeaderLines  bool
	Position         string
	NumberFormat     string
	Separator        string
	Fill             *ScenePaint
	Stroke           *SceneStroke
	LeaderLineStroke *SceneStroke
	TextStyle        *ChartTextStyle
	Points           []ChartDataPointLabel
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
	Trendlines         []ChartTrendline
	ErrorBars          []ChartErrorBars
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
// 支持结构化构建序列化以及从原始图表XML无损反序列化往返读写；RawXML/RawExtXML/UserShapesXML/StyleXML/ColorStyleXML/ExternalWorkbook用于保真透传与扩展，EmbedWorkbook为nil时默认开启内嵌工作簿写出
type Chart struct {
	Type                     ChartType
	IsChartEx                bool
	Date1904                 bool
	DisplayBlanksAs          string
	PlotVisibleOnly          *bool
	RoundedCorners           *bool
	Title                    string
	TitleFormula             string
	TitleRichText            []ChartRichRun
	TitleStyle               *ChartTextStyle
	Grouping                 string
	StyleID                  int
	Legend                   ChartLegend
	CategoryAxis             ChartAxis
	ValueAxis                ChartAxis
	SecondaryCategoryAxis    *ChartAxis
	SecondaryValueAxis       *ChartAxis
	DepthAxis                *ChartAxis
	Series                   []ChartSeries
	DataLabels               *ChartDataLabels
	DataTable                *ChartDataTable
	VaryColors               *bool
	GapWidth                 *int
	Overlap                  *int
	Bar3DShape               string
	HoleSize                 int
	FirstSliceAngle          int
	OfPieType                string
	SplitType                string
	SplitPosition            float64
	SecondPiePoints          []int
	SecondPieSize            int
	Wireframe                bool
	DropLines                *ChartLines
	HighLowLines             *ChartLines
	SeriesLines              *ChartLines
	SizeRepresents           string
	BubbleScale              *int
	ShowNegativeBubbles      *bool
	Background               *ScenePaint
	Border                   *SceneStroke
	PlotBackground           *ScenePaint
	PlotBorder               *SceneStroke
	View3D                   *ChartView3D
	Floor                    *ChartSurfaceStyle
	SideWall                 *ChartSurfaceStyle
	BackWall                 *ChartSurfaceStyle
	UpDownBars               *ChartUpDownBars
	ManualLayout             *ChartManualLayout
	TitleLayout              *ChartManualLayout
	RegionMap                *ChartRegionMapConfig
	PivotSource              *ChartPivotSource
	UserShapesXML            []byte
	StyleXML                 []byte
	ColorStyleXML            []byte
	ExternalWorkbook         []byte
	EmbedWorkbook            *bool
	RawXML                   []byte
	RawExtXML                []byte
	origFingerprint          [32]byte
	hasOrigFingerprint       bool
	origSeriesFingerprint    [32]byte
	hasOrigSeriesFingerprint bool
}

// chartWriteSeriesItem 保存序列化期间携带原始索引的单个图表系列
type chartWriteSeriesItem struct {
	idx int
	ser ChartSeries
}

// chartAxisFamily 表示笛卡尔子图对坐标轴种类与方向的归属族
type chartAxisFamily uint8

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
	case ChartWaterfall, ChartFunnel, ChartBoxWhisker, ChartHistogram, ChartPareto, ChartTreemap, ChartSunburst, ChartRegionMap:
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
	case ChartPareto:
		return "clusteredColumn"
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
	case "histogram", "clusteredcolumn":
		return ChartHistogram
	case "paretoline":
		return ChartPareto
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

// chartSeriesHasExData 判断ChartEx系列是否包含独立数值、分类或单元格公式数据源
// 入参: s 图表系列配置
// 返回: bool 是否包含独立数据或公式
func chartSeriesHasExData(s ChartSeries) bool {
	return len(s.Values) > 0 || len(s.Categories) > 0 || len(s.CategoryLevels) > 0 || strings.TrimSpace(s.ValueFormula) != "" || strings.TrimSpace(s.CategoryFormula) != ""
}

// chartIsWellFormedInnerXML 校验XML内部片段在ChartEx外层命名空间下是否满足XML1.0字符、语法及嵌套命名空间前缀规范
// 入参: s 待校验的内部XML字符串
// 返回: bool 是否为语法合法内部XML
func chartIsWellFormedInnerXML(s string) bool {
	return chartIsWellFormedInnerXMLWithNS(s, `<root xmlns:a="`+chartNSDrawing+`" xmlns:r="`+chartNSRels+`" xmlns:cx="`+chartExNS+`">`)
}

// chartIsWellFormedChartInnerXML 校验XML内部片段在标准DrawingML图表外层命名空间下是否满足XML1.0字符、语法及嵌套命名空间前缀规范
// 入参: s 待校验的内部XML字符串
// 返回: bool 是否为语法合法内部XML
func chartIsWellFormedChartInnerXML(s string) bool {
	return chartIsWellFormedInnerXMLWithNS(s, `<root xmlns:c="`+chartNSChart+`" xmlns:a="`+chartNSDrawing+`" xmlns:r="`+chartNSRels+`">`)
}

// chartIsWellFormedInnerXMLWithNS 在指定外层根标签命名空间声明下校验XML内部片段是否语法合法且前缀已绑定
// 入参: s 待校验的内部XML字符串, openTag 外层包装根起始标签
// 返回: bool 是否为语法合法内部XML
func chartIsWellFormedInnerXMLWithNS(s, openTag string) bool {
	if s == "" {
		return true
	}
	for i := 0; i < len(s); {
		r, sz := utf8.DecodeRuneInString(s[i:])
		if (r == utf8.RuneError && sz == 1) || !isValidXML10Char(r) {
			return false
		}
		i += sz
	}
	const xmlNSURI = "http://www.w3.org/XML/1998/namespace"
	const xmlnsNSURI = "http://www.w3.org/2000/xmlns/"
	wrapped := make([]byte, 0, len(openTag)+len(s)+7)
	wrapped = append(wrapped, openTag...)
	wrapped = append(wrapped, s...)
	wrapped = append(wrapped, "</root>"...)
	sc := xmlScanner{strict: true}
	sc.reset(wrapped)
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || sc.depth <= 1 {
			continue
		}
		if pfx := xmlPrefixBytes(sc.rawName); len(pfx) > 0 {
			if bytes.Equal(pfx, []byte("xmlns")) || sc.resolvePrefixBytes(pfx) == "" {
				return false
			}
		}
		type expandedAttr struct {
			uri   string
			local string
		}
		var seenAttrs []expandedAttr
		for _, attr := range sc.attrs {
			an := attr.name
			if bytes.Equal(an, []byte("xmlns")) {
				uri := decodeXMLText(attr.value)
				if uri == xmlNSURI || uri == xmlnsNSURI {
					return false
				}
				continue
			}
			if len(an) > 6 && bytes.HasPrefix(an, []byte("xmlns:")) {
				declPfx := an[6:]
				uri := decodeXMLText(attr.value)
				if len(declPfx) == 0 || uri == "" || bytes.Equal(declPfx, []byte("xmlns")) || uri == xmlnsNSURI {
					return false
				}
				if bytes.Equal(declPfx, []byte("xml")) {
					if uri != xmlNSURI {
						return false
					}
				} else if uri == xmlNSURI {
					return false
				}
				continue
			}
			apfx := xmlPrefixBytes(an)
			attrURI := ""
			if len(apfx) > 0 {
				attrURI = sc.resolvePrefixBytes(apfx)
				if attrURI == "" {
					return false
				}
			}
			ea := expandedAttr{uri: attrURI, local: string(xmlLocalNameBytes(an))}
			for _, prev := range seenAttrs {
				if prev == ea {
					return false
				}
			}
			seenAttrs = append(seenAttrs, ea)
		}
	}
	return sc.strictErr == nil
}

// chartWillRebuildEmbeddedWorkbook 判断序列化图表内嵌工作簿时是否需要生成以Sheet1为表名的新工作簿
// 入参: c 图表模型指针
// 返回: bool 需要新建或重建Sheet1内嵌工作簿时返回true
func chartWillRebuildEmbeddedWorkbook(c *Chart) bool {
	if c == nil {
		return false
	}
	if len(c.ExternalWorkbook) == 0 {
		return true
	}
	return c.hasOrigSeriesFingerprint && chartSeriesDataFingerprint(c) != c.origSeriesFingerprint
}

// chartBuildEmbeddedPlan 统一规划内嵌工作簿的共享/独立分类列、数值列、公式引用与总行数
// 入参: c 图表模型指针
// 返回: []ChartSeries 补齐公式后的系列副本, []chartWBColSpec 工作簿列定义切片, int 总数据行数
func chartBuildEmbeddedPlan(c *Chart) ([]ChartSeries, []chartWBColSpec, int) {
	return chartBuildEmbeddedPlanWithOverwrite(c, false)
}

// chartBuildEmbeddedPlanWithOverwrite 规划内嵌工作簿列布局并按overwriteFormulas决定是否覆写已有非空公式为新Sheet1坐标区间
// 入参: c 图表模型指针, overwriteFormulas 是否强制将已有非空系列公式重写为新内嵌Sheet1区间
// 返回: []ChartSeries 补齐或重写公式后的系列副本, []chartWBColSpec 工作簿列定义切片, int 总数据行数
func chartBuildEmbeddedPlanWithOverwrite(c *Chart, overwriteFormulas bool) ([]ChartSeries, []chartWBColSpec, int) {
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
		if c.Type == ChartPareto && i > 0 && len(s.Values) == 0 && len(s.Categories) == 0 && len(s.CategoryLevels) == 0 {
			continue
		}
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
				if overwriteFormulas || s.XFormula == "" {
					s.XFormula = chartEmbeddedRef(xCol, 2, nPts+1)
				}
				if overwriteFormulas || s.ValueFormula == "" {
					s.ValueFormula = chartEmbeddedRef(yCol, 2, nPts+1)
				}
			} else if overwriteFormulas {
				s.XFormula = ""
				s.ValueFormula = ""
			}
			if overwriteFormulas && s.NameFormula != "" {
				s.NameFormula = "Sheet1!$" + chartColLetters(yCol) + "$1"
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
				if nPts > 0 && (overwriteFormulas || s.BubbleFormula == "") {
					s.BubbleFormula = chartEmbeddedRef(bCol, 2, nPts+1)
				} else if nPts == 0 && overwriteFormulas {
					s.BubbleFormula = ""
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
		if nCats > 0 && (overwriteFormulas || s.CategoryFormula == "") {
			s.CategoryFormula = chartEmbeddedRef(catCol, 2, nCats+1)
		} else if nCats == 0 && overwriteFormulas {
			s.CategoryFormula = ""
		}
		if len(s.Values) > 0 && (overwriteFormulas || s.ValueFormula == "") {
			s.ValueFormula = chartEmbeddedRef(vCol, 2, len(s.Values)+1)
		} else if len(s.Values) == 0 && overwriteFormulas {
			s.ValueFormula = ""
		}
		if overwriteFormulas && s.NameFormula != "" {
			s.NameFormula = "Sheet1!$" + chartColLetters(vCol) + "$1"
		}
		cols = append(cols, chartWBColSpec{header: serName, numVals: s.Values})
	}
	return series, cols, maxRows
}

// chartPrepareEmbeddedFormulasWithOverwrite 复制系列切片并按overwriteFormulas补齐或重写与新内嵌Sheet1工作簿一致的绝对引用公式
// 入参: c 图表模型指针, overwriteFormulas 是否强制重写已有非空公式引用
// 返回: []ChartSeries 补齐或重写公式后的系列切片副本, []string 共享分类列数据, int 总数据行数
func chartPrepareEmbeddedFormulasWithOverwrite(c *Chart, overwriteFormulas bool) ([]ChartSeries, []string, int) {
	series, cols, maxRows := chartBuildEmbeddedPlanWithOverwrite(c, overwriteFormulas)
	var sharedCats []string
	if len(cols) > 0 && cols[0].isText {
		sharedCats = cols[0].strVals
	}
	return series, sharedCats, maxRows
}

// buildChartEmbeddedWorkbook 基于标准库archive/zip构建最小合法内嵌Excel工作簿(.xlsx)而不修改调用方Chart模型；若已解析图表Series数据发生变化则放弃过期ExternalWorkbook并自动重建
// 入参: c 图表模型指针
// 返回: []byte 生成的.xlsx字节切片, error 构建错误
func buildChartEmbeddedWorkbook(c *Chart) ([]byte, error) {
	if c == nil {
		return nil, ErrNilArgument
	}
	if !chartWillRebuildEmbeddedWorkbook(c) {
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

// buildChartSpaceXMLWithExternalRel 将公开Chart模型序列化为标准或ChartEx XML并在提供externalRelID时关联内嵌工作簿；解析后零修改时完整透传RawXML
// 入参: c 图表模型指针, externalRelID 指向嵌入Excel工作簿的关系ID(空串则不输出externalData)
// 返回: []byte 序列化后的XML字节切片
func buildChartSpaceXMLWithExternalRel(c *Chart, externalRelID string) []byte {
	return buildChartSpaceXMLWithRels(c, externalRelID, "")
}

// buildChartSpaceXMLWithRels 将公开Chart模型序列化为标准或ChartEx XML并关联内嵌工作簿与userShapes关系ID
// 入参: c 图表模型指针, externalRelID 内嵌工作簿关系ID, userShapesRID 内嵌userShapes绘图部件关系ID
// 返回: []byte 序列化后的XML字节切片
func buildChartSpaceXMLWithRels(c *Chart, externalRelID, userShapesRID string) []byte {
	if c == nil {
		c = &Chart{}
	}
	effRelID := strings.TrimSpace(externalRelID)
	if c.EmbedWorkbook != nil && !*c.EmbedWorkbook {
		effRelID = ""
	}
	usRID := strings.TrimSpace(userShapesRID)
	if len(c.RawXML) > 0 && ((c.hasOrigFingerprint && chartStructFingerprint(c) == c.origFingerprint) || (!c.hasOrigFingerprint && chartStructFingerprint(c) == chartEmptyStructFingerprint)) {
		out := patchRawChartExternalData(bytes.Clone(c.RawXML), effRelID)
		if usRID != "" {
			out = patchRawChartUserShapes(out, usRID)
		}
		return out
	}
	work := c
	if effRelID != "" && len(c.Series) > 0 {
		cp := *c
		cp.Series, _, _ = chartPrepareEmbeddedFormulasWithOverwrite(c, chartWillRebuildEmbeddedWorkbook(c))
		work = &cp
	}
	if work.isChartEx() {
		return buildChartExSpaceXMLWithExternalRel(work, effRelID)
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
	type chartAxisSlotKey struct {
		secondary bool
		family    chartAxisFamily
	}
	type chartAxisPairSpec struct {
		key           chartAxisSlotKey
		catAxID       int64
		valAxID       int64
		serAxID       int64
		isFirstOnSide bool
	}
	pairIdxMap := make(map[chartAxisSlotKey]int, 4)
	axisPairs := make([]chartAxisPairSpec, 0, 4)
	groupPairIdx := make([]int, len(groups))
	hasPrimaryPair := false
	hasSecondaryPair := false
	nextExtraAxID := int64(1011)
	has3DPlot := false
	usedFirstSerAx := false
	allowDataTable := !isPieOnly
	for gi, g := range groups {
		groupPairIdx[gi] = -1
		if chartIs3DType(g.chartType) {
			has3DPlot = true
		}
		needsSerAx := chartNeedsSeriesAxis(g.chartType)
		if (g.chartType == ChartBar3D || g.chartType == ChartBar3DHorizontal) && chartResolveGroupGrouping(work, g) == "standard" {
			needsSerAx = true
		}
		if needsSerAx {
			allowDataTable = false
		}
		if chartIsPieFamily(g.chartType) {
			allowDataTable = false
			continue
		}
		if g.chartType == ChartScatter || g.chartType == ChartBubble || g.chartType == ChartRadar {
			allowDataTable = false
		}
		sk := chartAxisSlotKey{secondary: g.secondary, family: chartPlotAxisFamily(g.chartType)}
		pi, ok := pairIdxMap[sk]
		if !ok {
			var catID, valID int64
			firstSide := false
			if g.secondary {
				if !hasSecondaryPair {
					hasSecondaryPair = true
					firstSide = true
					catID = chartSecondCatAxID
					valID = chartSecondValAxID
				} else {
					catID = nextExtraAxID
					valID = nextExtraAxID + 1
					nextExtraAxID += 2
				}
			} else {
				if !hasPrimaryPair {
					hasPrimaryPair = true
					firstSide = true
					catID = chartPrimaryCatAxID
					valID = chartPrimaryValAxID
				} else {
					catID = nextExtraAxID
					valID = nextExtraAxID + 1
					nextExtraAxID += 2
				}
			}
			pi = len(axisPairs)
			pairIdxMap[sk] = pi
			axisPairs = append(axisPairs, chartAxisPairSpec{
				key:           sk,
				catAxID:       catID,
				valAxID:       valID,
				isFirstOnSide: firstSide,
			})
		}
		if needsSerAx && axisPairs[pi].serAxID == 0 {
			if !usedFirstSerAx {
				usedFirstSerAx = true
				axisPairs[pi].serAxID = chartPrimarySerAxID
			} else {
				axisPairs[pi].serAxID = nextExtraAxID
				nextExtraAxID++
			}
		}
		groupPairIdx[gi] = pi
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
	buf = append(buf, `"/>`...)
	if work.PivotSource != nil && strings.TrimSpace(work.PivotSource.Name) != "" {
		buf = append(buf, `<c:pivotSource><c:name>`...)
		buf = appendXMLEscaped(buf, work.PivotSource.Name)
		buf = append(buf, `</c:name><c:fmtId val="`...)
		buf = strconv.AppendInt(buf, int64(work.PivotSource.FormatID), 10)
		buf = append(buf, `"/></c:pivotSource>`...)
	}
	buf = append(buf, `<c:chart>`...)
	if strings.TrimSpace(work.Title) != "" || strings.TrimSpace(work.TitleFormula) != "" || len(work.TitleRichText) > 0 {
		buf = chartAppendTitleXML(buf, work.Title, work.TitleFormula, work.TitleRichText, work.TitleLayout, work.TitleStyle)
		buf = append(buf, `<c:autoTitleDeleted val="0"/>`...)
	} else {
		buf = append(buf, `<c:autoTitleDeleted val="1"/>`...)
	}
	v3 := work.View3D
	if v3 == nil && has3DPlot {
		if isPieOnly {
			v3 = &ChartView3D{RotationX: 30, RotationY: 0}
		} else {
			v3 = &ChartView3D{RotationX: 15, RotationY: 20, Perspective: 30}
		}
	}
	if v3 != nil {
		buf = chartAppendView3DXML(buf, v3)
	}
	if work.Floor != nil {
		buf = chartAppendSurfaceXML(buf, "c:floor", work.Floor)
	}
	if work.SideWall != nil {
		buf = chartAppendSurfaceXML(buf, "c:sideWall", work.SideWall)
	}
	if work.BackWall != nil {
		buf = chartAppendSurfaceXML(buf, "c:backWall", work.BackWall)
	}
	buf = append(buf, `<c:plotArea>`...)
	buf = chartAppendLayoutXML(buf, work.ManualLayout, true)
	for gi, g := range groups {
		catAxID := chartPrimaryCatAxID
		valAxID := chartPrimaryValAxID
		serAxID := chartPrimarySerAxID
		valNumFmt := work.ValueAxis.NumberFormat
		if pi := groupPairIdx[gi]; pi >= 0 {
			catAxID = axisPairs[pi].catAxID
			valAxID = axisPairs[pi].valAxID
			if axisPairs[pi].serAxID > 0 {
				serAxID = axisPairs[pi].serAxID
			}
		}
		if g.secondary {
			if work.SecondaryValueAxis != nil {
				valNumFmt = work.SecondaryValueAxis.NumberFormat
			} else {
				valNumFmt = ""
			}
		}
		buf = chartAppendPlotGroupXMLWithSerAx(buf, work, g, catAxID, valAxID, serAxID, defCats, defCatLevels, defCatFormula, valNumFmt)
	}
	if !isPieOnly {
		for _, pair := range axisPairs {
			isSec := pair.key.secondary
			fam := pair.key.family
			var xAx, yAx ChartAxis
			forceHideX := false
			forceHideY := false
			defGrid := false
			defCrosses := "autoZero"
			if !isSec {
				xAx = work.CategoryAxis
				yAx = work.ValueAxis
				if pair.isFirstOnSide {
					defGrid = true
				} else {
					forceHideX = true
					forceHideY = true
				}
			} else {
				defCrosses = "max"
				if work.SecondaryValueAxis != nil {
					yAx = *work.SecondaryValueAxis
				}
				if work.SecondaryCategoryAxis != nil {
					xAx = *work.SecondaryCategoryAxis
				} else {
					xAx = ChartAxis{Hidden: true, Crosses: "max"}
					forceHideX = true
				}
				if !pair.isFirstOnSide {
					forceHideX = true
					forceHideY = true
				}
			}
			catKind := "catAx"
			if xAx.IsDateAxis {
				catKind = "dateAx"
			}
			switch fam {
			case chartAxisFamilyCatHoriz:
				xPos, yPos := "l", "b"
				if isSec {
					xPos, yPos = "r", "t"
				}
				buf = chartAppendAxisXML(buf, catKind, pair.catAxID, pair.valAxID, xPos, xAx, false, forceHideX, defCrosses)
				buf = chartAppendAxisXML(buf, "valAx", pair.valAxID, pair.catAxID, yPos, yAx, defGrid, forceHideY, defCrosses)
			case chartAxisFamilyXY:
				xPos, yPos := "b", "l"
				if isSec {
					xPos, yPos = "t", "r"
				}
				buf = chartAppendAxisXML(buf, "valAx", pair.catAxID, pair.valAxID, xPos, xAx, false, forceHideX, defCrosses)
				buf = chartAppendAxisXML(buf, "valAx", pair.valAxID, pair.catAxID, yPos, yAx, defGrid, forceHideY, defCrosses)
			default:
				xPos, yPos := "b", "l"
				if isSec {
					xPos, yPos = "t", "r"
				}
				buf = chartAppendAxisXML(buf, catKind, pair.catAxID, pair.valAxID, xPos, xAx, false, forceHideX, defCrosses)
				buf = chartAppendAxisXML(buf, "valAx", pair.valAxID, pair.catAxID, yPos, yAx, defGrid, forceHideY, defCrosses)
			}
			if pair.serAxID > 0 {
				depthAx := ChartAxis{}
				if work.DepthAxis != nil {
					depthAx = *work.DepthAxis
				}
				buf = chartAppendAxisXML(buf, "serAx", pair.serAxID, pair.valAxID, "b", depthAx, false, false, "autoZero")
			}
		}
	}
	if work.DataTable != nil && allowDataTable {
		buf = chartAppendDataTableXML(buf, work.DataTable)
	}
	buf = chartAppendSPPrXML(buf, work.PlotBackground, work.PlotBorder)
	buf = append(buf, `</c:plotArea>`...)
	if !strings.EqualFold(strings.TrimSpace(work.Legend.Position), "none") {
		lgPos := chartNormalizeLegendPos(work.Legend.Position)
		buf = append(buf, `<c:legend><c:legendPos val="`...)
		buf = append(buf, lgPos...)
		buf = append(buf, `"/>`...)
		if len(work.Legend.Entries) > 0 {
			ents := append([]ChartLegendEntry(nil), work.Legend.Entries...)
			sort.SliceStable(ents, func(a, b int) bool { return ents[a].Index < ents[b].Index })
			for _, ent := range ents {
				if ent.Index < 0 {
					continue
				}
				buf = append(buf, `<c:legendEntry><c:idx val="`...)
				buf = strconv.AppendInt(buf, int64(ent.Index), 10)
				buf = append(buf, `"/>`...)
				if ent.Delete {
					buf = append(buf, `<c:delete val="1"/>`...)
				} else if ent.TextStyle != nil {
					buf = chartAppendTextPropsXML(buf, "c:txPr", ent.TextStyle)
				}
				buf = append(buf, `</c:legendEntry>`...)
			}
		}
		if work.Legend.ManualLayout != nil && work.Legend.ManualLayout.Width > 0 && work.Legend.ManualLayout.Height > 0 {
			buf = chartAppendLayoutXML(buf, work.Legend.ManualLayout, false)
		}
		buf = chartAppendBoolTag(buf, "c:overlay", work.Legend.Overlay)
		buf = chartAppendSPPrXML(buf, work.Legend.Fill, work.Legend.Stroke)
		buf = chartAppendTextPropsXML(buf, "c:txPr", work.Legend.TextStyle)
		buf = append(buf, `</c:legend>`...)
	}
	plotVisOnly := true
	if work.PlotVisibleOnly != nil {
		plotVisOnly = *work.PlotVisibleOnly
	}
	buf = chartAppendBoolTag(buf, "c:plotVisOnly", plotVisOnly)
	dispBlanks := strings.TrimSpace(work.DisplayBlanksAs)
	if dispBlanks != "gap" && dispBlanks != "zero" && dispBlanks != "span" {
		dispBlanks = "gap"
	}
	buf = append(buf, `<c:dispBlanksAs val="`...)
	buf = append(buf, dispBlanks...)
	buf = append(buf, `"/></c:chart>`...)
	buf = chartAppendSPPrXML(buf, work.Background, work.Border)
	if effRelID != "" {
		buf = append(buf, `<c:externalData r:id="`...)
		buf = appendXMLEscaped(buf, effRelID)
		buf = append(buf, `"><c:autoUpdate val="0"/></c:externalData>`...)
	}
	if usRID != "" {
		buf = append(buf, `<c:userShapes r:id="`...)
		buf = appendXMLEscaped(buf, usRID)
		buf = append(buf, `"/>`...)
	}
	hasExplicitPivotBtns := work.PivotSource != nil && work.PivotSource.ShowFieldButtons != nil
	hidePivotBtns := hasExplicitPivotBtns && !*work.PivotSource.ShowFieldButtons
	showPivotBtns := hasExplicitPivotBtns && *work.PivotSource.ShowFieldButtons
	if hidePivotBtns {
		if len(work.RawExtXML) > 0 && chartIsWellFormedChartInnerXML(string(work.RawExtXML)) {
			buf = chartAppendRawExtWithPivotOptions(buf, work.RawExtXML, true)
		} else {
			buf = append(buf, `<c:extLst><c:ext uri="{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:pivotOptions><c14:dropZoneFilter val="0"/><c14:dropZoneCategories val="0"/><c14:dropZoneData val="0"/><c14:dropZoneSeries val="0"/></c14:pivotOptions></c:ext></c:extLst>`...)
		}
	} else if showPivotBtns {
		if len(work.RawExtXML) > 0 && chartIsWellFormedChartInnerXML(string(work.RawExtXML)) {
			buf = chartAppendRawExtWithPivotOptions(buf, work.RawExtXML, false)
		}
	} else if len(work.RawExtXML) > 0 && chartIsWellFormedChartInnerXML(string(work.RawExtXML)) {
		buf = append(buf, work.RawExtXML...)
	}
	return append(buf, `</c:chartSpace>`...)
}

// chartStripPivotOptionsExt 从顶层图表extLst中剥离已有同URI的pivotOptions扩展项并按需清理空extLst壳
// 入参: rawExt 原始扩展XML片段, dropEmptyExtLst 剥离后顶层extLst若无剩余子节点是否一并移除
// 返回: []byte 剥离后的扩展XML字节切片
func chartStripPivotOptionsExt(rawExt []byte, dropEmptyExtLst bool) []byte {
	const pivotExtURI = "{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}"
	rawExt = bytes.TrimPrefix(rawExt, []byte{0xEF, 0xBB, 0xBF})
	type cutSpan struct {
		start int
		end   int
	}
	var cuts []cutSpan
	sc := newXMLScanner(rawExt)
	inTarget := false
	targetStart := -1
	targetCutBase := 0
	targetHasOther := false
	skipStart := -1
	isTargetExtLst := func() bool {
		if sc.depth != 1 || !sc.isLocal("extLst") {
			return false
		}
		ns := sc.namespaceURI()
		if ns != "" {
			return ns == chartNSChart
		}
		pfx := sc.prefix()
		return len(pfx) == 0 || bytes.Equal(pfx, []byte("c"))
	}
	for sc.next() {
		if skipStart >= 0 {
			if sc.kind == xmlEnd && sc.depth == 2 && sc.pos >= skipStart && sc.pos <= len(rawExt) {
				cuts = append(cuts, cutSpan{start: skipStart, end: sc.pos})
				skipStart = -1
			}
			continue
		}
		switch sc.kind {
		case xmlStart:
			if isTargetExtLst() {
				inTarget = true
				targetStart = sc.tagStart
				targetCutBase = len(cuts)
				targetHasOther = false
				continue
			}
			if inTarget && sc.depth == 2 {
				if sc.isLocal("ext") && strings.EqualFold(strings.TrimSpace(sc.attrValue("uri")), pivotExtURI) {
					skipStart = sc.tagStart
					continue
				}
				targetHasOther = true
			}
		case xmlSelfClose:
			if inTarget && sc.depth == 2 {
				if sc.isLocal("ext") && strings.EqualFold(strings.TrimSpace(sc.attrValue("uri")), pivotExtURI) {
					if sc.tagStart >= 0 && sc.pos > sc.tagStart && sc.pos <= len(rawExt) {
						cuts = append(cuts, cutSpan{start: sc.tagStart, end: sc.pos})
					}
					continue
				}
				targetHasOther = true
			}
		case xmlText:
			if inTarget && sc.depth == 1 && len(bytes.TrimSpace(sc.text)) > 0 {
				targetHasOther = true
			}
		case xmlEnd:
			if inTarget && sc.depth == 1 {
				if dropEmptyExtLst && len(cuts) > targetCutBase && !targetHasOther && targetStart >= 0 && sc.pos > targetStart && sc.pos <= len(rawExt) {
					cuts = append(cuts[:targetCutBase], cutSpan{start: targetStart, end: sc.pos})
				}
				inTarget = false
				targetStart = -1
			}
		}
	}
	if len(cuts) == 0 {
		return rawExt
	}
	out := make([]byte, 0, len(rawExt))
	pos := 0
	for _, c := range cuts {
		if c.start > pos && c.start <= len(rawExt) {
			out = append(out, rawExt[pos:c.start]...)
		}
		if c.end > pos {
			pos = c.end
		}
	}
	if pos < len(rawExt) {
		out = append(out, rawExt[pos:]...)
	}
	return out
}

// chartAppendRawExtWithPivotOptions 先剥离已有同URI的pivotOptions扩展再按需写入透视图字段按钮隐藏扩展以去重并响应显式开关变更
// 入参: buf 目标XML字节缓冲, rawExt 合法的原始扩展XML片段, writeHide 是否写入隐藏透视图字段按钮扩展
// 返回: []byte 追加合并结果后的XML字节缓冲
func chartAppendRawExtWithPivotOptions(buf, rawExt []byte, writeHide bool) []byte {
	const pivotExtBody = ` uri="{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:pivotOptions><c14:dropZoneFilter val="0"/><c14:dropZoneCategories val="0"/><c14:dropZoneData val="0"/><c14:dropZoneSeries val="0"/></c14:pivotOptions>`
	rawExt = chartStripPivotOptionsExt(rawExt, !writeHide)
	if !writeHide {
		return append(buf, rawExt...)
	}
	buildExtElem := func(pfx []byte, ns string) string {
		if len(pfx) > 0 {
			p := string(pfx)
			return "<" + p + ":ext" + pivotExtBody + "</" + p + ":ext>"
		}
		if ns == chartNSChart {
			return "<ext" + pivotExtBody + "</ext>"
		}
		return "<c:ext" + pivotExtBody + "</c:ext>"
	}
	sc := newXMLScanner(rawExt)
	inTarget := false
	var curPrefix []byte
	var curNS string
	var matchKind xmlEventKind
	matchStart := -1
	matchEnd := -1
	var matchRawName []byte
	var matchPrefix []byte
	var matchNS string
	isTargetExtLst := func() bool {
		if sc.depth != 1 || !sc.isLocal("extLst") {
			return false
		}
		ns := sc.namespaceURI()
		if ns != "" {
			return ns == chartNSChart
		}
		pfx := sc.prefix()
		return len(pfx) == 0 || bytes.Equal(pfx, []byte("c"))
	}
	for sc.next() {
		switch sc.kind {
		case xmlSelfClose:
			if isTargetExtLst() && sc.tagStart >= 0 && sc.pos > sc.tagStart+2 && sc.pos <= len(rawExt) && rawExt[sc.pos-2] == '/' && rawExt[sc.pos-1] == '>' {
				matchKind = xmlSelfClose
				matchStart = sc.tagStart
				matchEnd = sc.pos
				matchRawName = sc.rawName
				matchPrefix = sc.prefix()
				matchNS = sc.namespaceURI()
			}
		case xmlStart:
			if isTargetExtLst() {
				inTarget = true
				curPrefix = sc.prefix()
				curNS = sc.namespaceURI()
			}
		case xmlEnd:
			if inTarget && sc.depth == 1 && sc.tagStart >= 0 && sc.tagStart <= len(rawExt) {
				matchKind = xmlEnd
				matchStart = sc.tagStart
				matchPrefix = curPrefix
				matchNS = curNS
				inTarget = false
			}
		}
	}
	switch matchKind {
	case xmlEnd:
		buf = append(buf, rawExt[:matchStart]...)
		buf = append(buf, buildExtElem(matchPrefix, matchNS)...)
		return append(buf, rawExt[matchStart:]...)
	case xmlSelfClose:
		buf = append(buf, rawExt[:matchEnd-2]...)
		buf = append(buf, '>')
		buf = append(buf, buildExtElem(matchPrefix, matchNS)...)
		buf = append(buf, "</"...)
		buf = append(buf, matchRawName...)
		buf = append(buf, '>')
		return append(buf, rawExt[matchEnd:]...)
	default:
		buf = append(buf, rawExt...)
		buf = append(buf, `<c:extLst><c:ext`+pivotExtBody+`</c:ext></c:extLst>`...)
		return buf
	}
}

// chartRawSkipNonElement 跳过XML注释、CDATA、处理指令与DOCTYPE声明并返回新扫描游标
// 入参: raw 原始XML字节切片, pos 当前<字符起始偏移
// 返回: int 跳过后的字节偏移, bool 是否成功匹配并跳过非元素节点
func chartRawSkipNonElement(raw []byte, pos int) (int, bool) {
	if bytes.HasPrefix(raw[pos:], []byte("<!--")) {
		end := bytes.Index(raw[pos+4:], []byte("-->"))
		if end < 0 {
			return len(raw), true
		}
		return pos + 4 + end + 3, true
	}
	if bytes.HasPrefix(raw[pos:], []byte("<![CDATA[")) {
		end := bytes.Index(raw[pos+9:], []byte("]]>"))
		if end < 0 {
			return len(raw), true
		}
		return pos + 9 + end + 3, true
	}
	if bytes.HasPrefix(raw[pos:], []byte("<?")) {
		end := bytes.Index(raw[pos+2:], []byte("?>"))
		if end < 0 {
			return len(raw), true
		}
		return pos + 2 + end + 2, true
	}
	if bytes.HasPrefix(raw[pos:], []byte("<!DOCTYPE")) {
		if nextPos, ok := mceSkipDOCTYPE(raw, pos); ok {
			return nextPos, true
		}
		return len(raw), true
	}
	if bytes.HasPrefix(raw[pos:], []byte("<!")) {
		gt := bytes.IndexByte(raw[pos+2:], '>')
		if gt < 0 {
			return len(raw), true
		}
		return pos + 2 + gt + 1, true
	}
	return pos, false
}

// chartRawSplitTagName 提取XML标签的命名空间前缀（含冒号或空串）与本地名
// 入参: tag 完整XML起始或结束标签字节切片
// 返回: string 命名空间前缀（含冒号，默认命名空间为空串）, string 本地元素名
func chartRawSplitTagName(tag []byte) (string, string) {
	s := 1
	if s < len(tag) && tag[s] == '/' {
		s++
	}
	e := s
	for e < len(tag) && tag[e] != ' ' && tag[e] != '\t' && tag[e] != '\r' && tag[e] != '\n' && tag[e] != '/' && tag[e] != '>' {
		e++
	}
	name := string(tag[s:e])
	if colon := strings.IndexByte(name, ':'); colon >= 0 {
		return name[:colon+1], name[colon+1:]
	}
	return "", name
}

// chartRawTagHasAttr 精确词法判断XML起始标签是否已声明指定属性名
// 入参: openTag XML起始标签字节切片, targetName 目标属性全名
// 返回: bool 是否存在匹配属性名
func chartRawTagHasAttr(openTag []byte, targetName string) bool {
	i := 1
	for i < len(openTag) && openTag[i] != ' ' && openTag[i] != '\t' && openTag[i] != '\r' && openTag[i] != '\n' && openTag[i] != '>' && openTag[i] != '/' {
		i++
	}
	for i < len(openTag) {
		for i < len(openTag) && (openTag[i] == ' ' || openTag[i] == '\t' || openTag[i] == '\r' || openTag[i] == '\n') {
			i++
		}
		if i >= len(openTag) || openTag[i] == '>' || openTag[i] == '/' {
			break
		}
		nameStart := i
		for i < len(openTag) && openTag[i] != '=' && openTag[i] != ' ' && openTag[i] != '\t' && openTag[i] != '\r' && openTag[i] != '\n' && openTag[i] != '>' && openTag[i] != '/' {
			i++
		}
		attrName := string(openTag[nameStart:i])
		for i < len(openTag) && (openTag[i] == ' ' || openTag[i] == '\t' || openTag[i] == '\r' || openTag[i] == '\n') {
			i++
		}
		if i >= len(openTag) || openTag[i] != '=' {
			continue
		}
		i++
		for i < len(openTag) && (openTag[i] == ' ' || openTag[i] == '\t' || openTag[i] == '\r' || openTag[i] == '\n') {
			i++
		}
		if i >= len(openTag) || (openTag[i] != '"' && openTag[i] != '\'') {
			continue
		}
		q := openTag[i]
		i++
		for i < len(openTag) && openTag[i] != q {
			i++
		}
		if i < len(openTag) {
			i++
		}
		if attrName == targetName {
			return true
		}
	}
	return false
}

// chartRawRewriteRelIDAttr 重写或补齐XML起始标签上的关系ID属性并返回是否使用了r:前缀
// 入参: openTag XML起始标签字节切片, relID 目标关系ID
// 返回: []byte 更新后的起始标签字节切片, bool 是否需要根元素声明xmlns:r
func chartRawRewriteRelIDAttr(openTag []byte, relID string) ([]byte, bool) {
	escaped := appendXMLEscaped(nil, relID)
	i := 1
	for i < len(openTag) && openTag[i] != ' ' && openTag[i] != '\t' && openTag[i] != '\r' && openTag[i] != '\n' && openTag[i] != '>' && openTag[i] != '/' {
		i++
	}
	for i < len(openTag) {
		for i < len(openTag) && (openTag[i] == ' ' || openTag[i] == '\t' || openTag[i] == '\r' || openTag[i] == '\n') {
			i++
		}
		if i >= len(openTag) || openTag[i] == '>' || openTag[i] == '/' {
			break
		}
		nameStart := i
		for i < len(openTag) && openTag[i] != '=' && openTag[i] != ' ' && openTag[i] != '\t' && openTag[i] != '\r' && openTag[i] != '\n' && openTag[i] != '>' && openTag[i] != '/' {
			i++
		}
		attrName := string(openTag[nameStart:i])
		for i < len(openTag) && (openTag[i] == ' ' || openTag[i] == '\t' || openTag[i] == '\r' || openTag[i] == '\n') {
			i++
		}
		if i >= len(openTag) || openTag[i] != '=' {
			continue
		}
		i++
		for i < len(openTag) && (openTag[i] == ' ' || openTag[i] == '\t' || openTag[i] == '\r' || openTag[i] == '\n') {
			i++
		}
		if i >= len(openTag) || (openTag[i] != '"' && openTag[i] != '\'') {
			continue
		}
		q := openTag[i]
		valStart := i + 1
		i = valStart
		for i < len(openTag) && openTag[i] != q {
			i++
		}
		valEnd := i
		if i < len(openTag) {
			i++
		}
		if attrName == "r:id" || strings.HasSuffix(attrName, ":id") {
			out := make([]byte, 0, len(openTag)-(valEnd-valStart)+len(escaped))
			out = append(out, openTag[:valStart]...)
			out = append(out, escaped...)
			out = append(out, openTag[valEnd:]...)
			return out, attrName == "r:id"
		}
	}
	ins := len(openTag) - 1
	if ins > 0 && openTag[ins-1] == '/' {
		ins--
	}
	out := make([]byte, 0, len(openTag)+len(escaped)+8)
	out = append(out, openTag[:ins]...)
	out = append(out, ` r:id="`...)
	out = append(out, escaped...)
	out = append(out, '"')
	out = append(out, openTag[ins:]...)
	return out, true
}

// patchRawChartUserShapes 基于XML词法与深度追踪在根chartSpace直接子级精确写入或重写userShapes并自动适配命名空间前缀与xmlns:r
// 入参: raw 原始图表XML字节切片, userShapesRID 目标userShapes关系ID
// 返回: []byte 更新后的图表XML字节切片
func patchRawChartUserShapes(raw []byte, userShapesRID string) []byte {
	if len(raw) == 0 || userShapesRID == "" {
		return raw
	}
	type xmlSpan struct {
		start int
		end   int
	}
	rootStart, rootEnd := -1, -1
	rootSelf := false
	rootPrefix := ""
	rootCloseStart := -1
	topExtLstStart := -1
	var usSpans []xmlSpan
	depth := 0
	usDepth := -1
	usStart := -1
	for i := 0; i < len(raw); {
		lt := bytes.IndexByte(raw[i:], '<')
		if lt < 0 {
			break
		}
		pos := i + lt
		if nextPos, skipped := chartRawSkipNonElement(raw, pos); skipped {
			i = nextPos
			continue
		}
		j := pos + 1
		var quote byte
		for j < len(raw) {
			c := raw[j]
			if quote != 0 {
				if c == quote {
					quote = 0
				}
			} else if c == '"' || c == '\'' {
				quote = c
			} else if c == '>' {
				break
			}
			j++
		}
		if j >= len(raw) {
			break
		}
		tagEnd := j + 1
		tag := raw[pos:tagEnd]
		isClose := len(tag) >= 2 && tag[1] == '/'
		isSelf := !isClose && len(tag) >= 2 && tag[len(tag)-2] == '/'
		pfx, local := chartRawSplitTagName(tag)
		if isClose {
			depth--
			if usDepth >= 0 && depth == usDepth && local == "userShapes" {
				usSpans = append(usSpans, xmlSpan{start: usStart, end: tagEnd})
				usDepth = -1
			}
			if depth == 0 && local == "chartSpace" && rootCloseStart < 0 {
				rootCloseStart = pos
			}
		} else {
			if depth == 0 && rootStart < 0 && local == "chartSpace" {
				rootStart = pos
				rootEnd = tagEnd
				rootSelf = isSelf
				rootPrefix = pfx
			}
			if depth == 1 && local == "extLst" && topExtLstStart < 0 {
				topExtLstStart = pos
			}
			if depth == 1 && local == "userShapes" && usDepth < 0 {
				if isSelf {
					usSpans = append(usSpans, xmlSpan{start: pos, end: tagEnd})
				} else {
					usDepth = depth
					usStart = pos
				}
			}
			if !isSelf {
				depth++
			}
		}
		i = tagEnd
	}
	if rootStart < 0 || rootEnd <= rootStart {
		return raw
	}
	var node []byte
	node = append(node, '<')
	node = append(node, rootPrefix...)
	node = append(node, `userShapes r:id="`...)
	node = appendXMLEscaped(node, userShapesRID)
	node = append(node, `"/>`...)
	const relNSAttr = ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
	needNS := !chartRawTagHasAttr(raw[rootStart:rootEnd], "xmlns:r")
	if rootSelf {
		nsIns := rootEnd - 2
		out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node)+len(rootPrefix)+16)
		out = append(out, raw[:nsIns]...)
		if needNS {
			out = append(out, relNSAttr...)
		}
		out = append(out, '>')
		out = append(out, node...)
		out = append(out, "</"...)
		out = append(out, rootPrefix...)
		out = append(out, "chartSpace>"...)
		out = append(out, raw[rootEnd:]...)
		return out
	}
	nsIns := rootEnd - 1
	if len(usSpans) > 0 {
		out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node))
		cur := 0
		if needNS && nsIns < usSpans[0].start {
			out = append(out, raw[cur:nsIns]...)
			out = append(out, relNSAttr...)
			cur = nsIns
		}
		for idx, sp := range usSpans {
			out = append(out, raw[cur:sp.start]...)
			if idx == 0 {
				out = append(out, node...)
			}
			cur = sp.end
		}
		out = append(out, raw[cur:]...)
		return out
	}
	ins := topExtLstStart
	if ins < 0 {
		ins = rootCloseStart
	}
	if ins < 0 {
		return raw
	}
	out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node))
	cur := 0
	if needNS && nsIns <= ins {
		out = append(out, raw[cur:nsIns]...)
		out = append(out, relNSAttr...)
		cur = nsIns
	}
	out = append(out, raw[cur:ins]...)
	out = append(out, node...)
	out = append(out, raw[ins:]...)
	return out
}

// patchRawChartExternalData 基于XML词法与深度追踪按externalRelID重写、插入或剥离externalData并自动适配根节点前缀与xmlns:r
// 入参: raw 原始图表XML字节切片, externalRelID 目标内嵌工作簿关系ID(空串表示剥离externalData)
// 返回: []byte 同步externalData后的图表XML字节切片
func patchRawChartExternalData(raw []byte, externalRelID string) []byte {
	if len(raw) == 0 {
		return raw
	}
	type xmlSpan struct {
		start int
		end   int
		openE int
	}
	isEx := isChartExXML(raw)
	rootStart, rootEnd := -1, -1
	rootSelf := false
	rootPrefix := ""
	rootCloseStart := -1
	chartDataStart, chartDataEnd := -1, -1
	chartDataSelf := false
	chartDataPrefix := ""
	classicInsertAt := -1
	var extSpans []xmlSpan
	depth := 0
	inChartData := false
	chartDataDepth := -1
	extDepth := -1
	extStart := -1
	extOpenEnd := -1
	for i := 0; i < len(raw); {
		lt := bytes.IndexByte(raw[i:], '<')
		if lt < 0 {
			break
		}
		pos := i + lt
		if nextPos, skipped := chartRawSkipNonElement(raw, pos); skipped {
			i = nextPos
			continue
		}
		j := pos + 1
		var quote byte
		for j < len(raw) {
			c := raw[j]
			if quote != 0 {
				if c == quote {
					quote = 0
				}
			} else if c == '"' || c == '\'' {
				quote = c
			} else if c == '>' {
				break
			}
			j++
		}
		if j >= len(raw) {
			break
		}
		tagEnd := j + 1
		tag := raw[pos:tagEnd]
		isClose := len(tag) >= 2 && tag[1] == '/'
		isSelf := !isClose && len(tag) >= 2 && tag[len(tag)-2] == '/'
		pfx, local := chartRawSplitTagName(tag)
		if isClose {
			depth--
			if extDepth >= 0 && depth == extDepth && local == "externalData" {
				extSpans = append(extSpans, xmlSpan{start: extStart, end: tagEnd, openE: extOpenEnd})
				extDepth = -1
			}
			if inChartData && depth == chartDataDepth && local == "chartData" {
				inChartData = false
				chartDataDepth = -1
			}
			if depth == 0 && local == "chartSpace" && rootCloseStart < 0 {
				rootCloseStart = pos
			}
		} else {
			if depth == 0 && rootStart < 0 && local == "chartSpace" {
				rootStart = pos
				rootEnd = tagEnd
				rootSelf = isSelf
				rootPrefix = pfx
			}
			if !isEx && depth == 1 && classicInsertAt < 0 && (local == "printSettings" || local == "userShapes" || local == "extLst") {
				classicInsertAt = pos
			}
			if isEx && depth == 1 && local == "chartData" && chartDataStart < 0 {
				chartDataStart = pos
				chartDataEnd = tagEnd
				chartDataSelf = isSelf
				chartDataPrefix = pfx
				if !isSelf {
					inChartData = true
					chartDataDepth = depth
				}
			}
			isValidExtPos := (!isEx && depth == 1) || (isEx && ((depth == 2 && inChartData) || depth == 1))
			if isValidExtPos && local == "externalData" && extDepth < 0 {
				if isSelf {
					extSpans = append(extSpans, xmlSpan{start: pos, end: tagEnd, openE: tagEnd})
				} else {
					extDepth = depth
					extStart = pos
					extOpenEnd = tagEnd
				}
			}
			if !isSelf {
				depth++
			}
		}
		i = tagEnd
	}
	if externalRelID == "" {
		if len(extSpans) == 0 {
			return raw
		}
		out := make([]byte, 0, len(raw))
		cur := 0
		for _, sp := range extSpans {
			out = append(out, raw[cur:sp.start]...)
			cur = sp.end
		}
		out = append(out, raw[cur:]...)
		return out
	}
	if rootStart < 0 || rootEnd <= rootStart {
		return raw
	}
	const relNSAttr = ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
	rootHasRelNS := chartRawTagHasAttr(raw[rootStart:rootEnd], "xmlns:r")
	nsIns := rootEnd - 1
	if rootSelf && nsIns > rootStart && raw[nsIns-1] == '/' {
		nsIns--
	}
	if len(extSpans) > 0 {
		rewrittenOpen, usedRPrefix := chartRawRewriteRelIDAttr(raw[extSpans[0].start:extSpans[0].openE], externalRelID)
		needNS := usedRPrefix && !rootHasRelNS
		out := make([]byte, 0, len(raw)+len(relNSAttr)+len(externalRelID)+16)
		cur := 0
		if needNS && nsIns < extSpans[0].start {
			out = append(out, raw[cur:nsIns]...)
			out = append(out, relNSAttr...)
			cur = nsIns
		}
		for idx, sp := range extSpans {
			out = append(out, raw[cur:sp.start]...)
			if idx == 0 {
				out = append(out, rewrittenOpen...)
				out = append(out, raw[sp.openE:sp.end]...)
			}
			cur = sp.end
		}
		out = append(out, raw[cur:]...)
		return out
	}
	needNS := !rootHasRelNS
	var node []byte
	if isEx {
		if chartDataStart < 0 {
			return raw
		}
		node = append(node, '<')
		node = append(node, rootPrefix...)
		node = append(node, `externalData r:id="`...)
		node = appendXMLEscaped(node, externalRelID)
		node = append(node, `" autoUpdate="0"/>`...)
		if chartDataSelf {
			out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node)+len(chartDataPrefix)+16)
			cur := 0
			if needNS && nsIns < chartDataStart {
				out = append(out, raw[cur:nsIns]...)
				out = append(out, relNSAttr...)
				cur = nsIns
			}
			out = append(out, raw[cur:chartDataEnd-2]...)
			out = append(out, '>')
			out = append(out, node...)
			out = append(out, "</"...)
			out = append(out, chartDataPrefix...)
			out = append(out, "chartData>"...)
			out = append(out, raw[chartDataEnd:]...)
			return out
		}
		ins := chartDataEnd
		out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node))
		cur := 0
		if needNS && nsIns <= ins {
			out = append(out, raw[cur:nsIns]...)
			out = append(out, relNSAttr...)
			cur = nsIns
		}
		out = append(out, raw[cur:ins]...)
		out = append(out, node...)
		out = append(out, raw[ins:]...)
		return out
	}
	node = append(node, '<')
	node = append(node, rootPrefix...)
	node = append(node, `externalData r:id="`...)
	node = appendXMLEscaped(node, externalRelID)
	node = append(node, `"><`...)
	node = append(node, rootPrefix...)
	node = append(node, `autoUpdate val="0"/></`...)
	node = append(node, rootPrefix...)
	node = append(node, `externalData>`...)
	if rootSelf {
		out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node)+len(rootPrefix)+16)
		out = append(out, raw[:rootEnd-2]...)
		if needNS {
			out = append(out, relNSAttr...)
		}
		out = append(out, '>')
		out = append(out, node...)
		out = append(out, "</"...)
		out = append(out, rootPrefix...)
		out = append(out, "chartSpace>"...)
		out = append(out, raw[rootEnd:]...)
		return out
	}
	ins := classicInsertAt
	if ins < 0 {
		ins = rootCloseStart
	}
	if ins < 0 {
		return raw
	}
	out := make([]byte, 0, len(raw)+len(relNSAttr)+len(node))
	cur := 0
	if needNS && nsIns <= ins {
		out = append(out, raw[cur:nsIns]...)
		out = append(out, relNSAttr...)
		cur = nsIns
	}
	out = append(out, raw[cur:ins]...)
	out = append(out, node...)
	out = append(out, raw[ins:]...)
	return out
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
	valNumFmt := c.ValueAxis.NumberFormat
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
	type cxDataSpec struct {
		st  ChartType
		ser ChartSeries
	}
	type cxSeriesEmitSpec struct {
		seqIdx       int
		dataID       int
		layoutID     string
		st           ChartType
		ser          ChartSeries
		isParetoLine bool
	}
	var dataSpecs []cxDataSpec
	var emitSpecs []cxSeriesEmitSpec
	if baseType == ChartPareto {
		primary := seriesList[0]
		dataSpecs = append(dataSpecs, cxDataSpec{st: ChartPareto, ser: primary})
		emitSpecs = append(emitSpecs, cxSeriesEmitSpec{seqIdx: 0, dataID: 0, layoutID: "clusteredColumn", st: ChartPareto, ser: primary, isParetoLine: false})
		paretoSer := ChartSeries{Name: "Cumulative %"}
		paretoDataID := 0
		if len(seriesList) >= 2 {
			paretoSer = seriesList[1]
			if chartSeriesHasExData(seriesList[1]) {
				paretoDataID = len(dataSpecs)
				dataSpecs = append(dataSpecs, cxDataSpec{st: ChartPareto, ser: seriesList[1]})
			}
		}
		emitSpecs = append(emitSpecs, cxSeriesEmitSpec{seqIdx: 1, dataID: paretoDataID, layoutID: "paretoLine", st: ChartPareto, ser: paretoSer, isParetoLine: true})
		for i := 2; i < len(seriesList); i++ {
			s := seriesList[i]
			st := baseType
			if chartIsExType(s.Type) {
				st = s.Type
			}
			dID := 0
			if chartSeriesHasExData(s) {
				dID = len(dataSpecs)
				dataSpecs = append(dataSpecs, cxDataSpec{st: st, ser: s})
			}
			emitSpecs = append(emitSpecs, cxSeriesEmitSpec{seqIdx: i, dataID: dID, layoutID: chartExLayoutID(st), st: st, ser: s, isParetoLine: false})
		}
	} else {
		for i, s := range seriesList {
			st := baseType
			if chartIsExType(s.Type) {
				st = s.Type
			}
			dataSpecs = append(dataSpecs, cxDataSpec{st: st, ser: s})
			emitSpecs = append(emitSpecs, cxSeriesEmitSpec{seqIdx: i, dataID: i, layoutID: chartExLayoutID(st), st: st, ser: s, isParetoLine: false})
		}
	}
	for i, ds := range dataSpecs {
		s := ds.ser
		st := ds.st
		buf = append(buf, `<cx:data id="`...)
		buf = strconv.AppendInt(buf, int64(i), 10)
		buf = append(buf, `">`...)
		levels := s.CategoryLevels
		if len(levels) == 0 && len(s.Categories) > 0 {
			levels = [][]string{s.Categories}
		}
		if s.CategoryFormula != "" || len(levels) > 0 {
			strDimType := "cat"
			if st == ChartRegionMap {
				strDimType = "geo"
			}
			buf = append(buf, `<cx:strDim type="`...)
			buf = append(buf, strDimType...)
			buf = append(buf, `">`...)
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
		buf = append(buf, `</cx:v></cx:txData></cx:tx>`...)
		buf = chartAppendTextPropsXML(buf, "cx:txPr", c.TitleStyle)
		buf = append(buf, `</cx:title>`...)
	}
	appendExDataLabels := func(b []byte, dl *ChartDataLabels) []byte {
		if dl == nil {
			return b
		}
		b = append(b, `<cx:dataLabels`...)
		if dl.Position != "" {
			b = append(b, ` pos="`...)
			b = appendXMLEscaped(b, dl.Position)
			b = append(b, `"`...)
		}
		b = append(b, `>`...)
		if dl.NumberFormat != "" {
			b = append(b, `<cx:numFmt formatCode="`...)
			b = appendXMLEscaped(b, dl.NumberFormat)
			b = append(b, `" sourceLinked="0"/>`...)
		}
		b = chartAppendSPPrTagXML(b, "cx:spPr", dl.Fill, dl.Stroke)
		b = chartAppendTextPropsXML(b, "cx:txPr", dl.TextStyle)
		b = append(b, `<cx:visibility seriesName="`...)
		b = append(b, chartBoolDigit(dl.ShowSeries)...)
		b = append(b, `" categoryName="`...)
		b = append(b, chartBoolDigit(dl.ShowCategory)...)
		b = append(b, `" value="`...)
		b = append(b, chartBoolDigit(dl.ShowValue)...)
		b = append(b, `"/>`...)
		if dl.Separator != "" {
			b = append(b, `<cx:separator>`...)
			b = appendXMLEscaped(b, dl.Separator)
			b = append(b, `</cx:separator>`...)
		}
		return append(b, `</cx:dataLabels>`...)
	}
	hasExAxes := baseType == ChartWaterfall || baseType == ChartBoxWhisker || baseType == ChartHistogram || baseType == ChartPareto || baseType == ChartFunnel
	appendExSeries := func(b []byte, seqIdx, dataID int, layoutID string, st ChartType, s ChartSeries, isParetoLine bool) []byte {
		uidSuffix := strings.ToUpper(strconv.FormatInt(int64(seqIdx+1), 16))
		for len(uidSuffix) < 4 {
			uidSuffix = "0" + uidSuffix
		}
		b = append(b, `<cx:series layoutId="`...)
		b = append(b, layoutID...)
		b = append(b, `" uniqueId="{00000001-6342-4262-9DC0-A3B3B1DB`...)
		b = append(b, uidSuffix...)
		b = append(b, `}">`...)
		if s.Name != "" {
			b = append(b, `<cx:tx><cx:txData><cx:v>`...)
			b = appendXMLEscaped(b, s.Name)
			b = append(b, `</cx:v></cx:txData></cx:tx>`...)
		}
		b = chartAppendSPPrTagXML(b, "cx:spPr", s.Fill, s.Stroke)
		if st == ChartRegionMap && c.RegionMap != nil {
			b = chartAppendExRegionMapColorsXML(b, c.RegionMap)
		}
		dataPts := s.DataPoints
		if st == ChartRegionMap && c.RegionMap != nil && len(c.RegionMap.CategoryColors) > 0 {
			if len(dataPts) == 0 {
				dataPts = make([]ChartDataPoint, len(c.RegionMap.CategoryColors))
				for ci, col := range c.RegionMap.CategoryColors {
					p := SolidScenePaint(col)
					dataPts[ci] = ChartDataPoint{Index: ci, Fill: &p}
				}
			} else {
				merged := append([]ChartDataPoint(nil), dataPts...)
				idxPos := make(map[int]int, len(merged))
				for mi, dp := range merged {
					idxPos[dp.Index] = mi
				}
				for ci, col := range c.RegionMap.CategoryColors {
					p := SolidScenePaint(col)
					if mi, ok := idxPos[ci]; ok {
						merged[mi].Fill = &p
					} else {
						merged = append(merged, ChartDataPoint{Index: ci, Fill: &p})
					}
				}
				dataPts = merged
			}
		}
		if len(dataPts) > 0 {
			ordered := append([]ChartDataPoint(nil), dataPts...)
			sort.SliceStable(ordered, func(a, b int) bool { return ordered[a].Index < ordered[b].Index })
			for _, dp := range ordered {
				if dp.Index < 0 || (dp.Fill == nil && dp.Stroke == nil) {
					continue
				}
				b = append(b, `<cx:dataPt idx="`...)
				b = strconv.AppendInt(b, int64(dp.Index), 10)
				b = append(b, `">`...)
				b = chartAppendSPPrTagXML(b, "cx:spPr", dp.Fill, dp.Stroke)
				b = append(b, `</cx:dataPt>`...)
			}
		}
		dl := s.DataLabels
		if dl == nil && !isParetoLine {
			dl = c.DataLabels
		}
		b = appendExDataLabels(b, dl)
		b = append(b, `<cx:dataId val="`...)
		b = strconv.AppendInt(b, int64(dataID), 10)
		b = append(b, `"/>`...)
		if !isParetoLine {
			b = chartAppendExLayoutPrXML(b, st, s, c.RegionMap)
		}
		if hasExAxes {
			b = append(b, `<cx:axisId>`...)
			b = strconv.AppendInt(b, chartPrimaryCatAxID, 10)
			b = append(b, `</cx:axisId><cx:axisId>`...)
			valAxID := chartPrimaryValAxID
			if isParetoLine {
				valAxID = chartSecondValAxID
			}
			b = strconv.AppendInt(b, valAxID, 10)
			b = append(b, `</cx:axisId>`...)
		}
		return append(b, `</cx:series>`...)
	}
	buf = append(buf, `<cx:plotArea><cx:plotAreaRegion>`...)
	for _, es := range emitSpecs {
		buf = appendExSeries(buf, es.seqIdx, es.dataID, es.layoutID, es.st, es.ser, es.isParetoLine)
	}
	buf = append(buf, `</cx:plotAreaRegion>`...)
	if hasExAxes {
		buf = chartAppendExAxisXML(buf, chartPrimaryCatAxID, false, c.CategoryAxis)
		buf = chartAppendExAxisXML(buf, chartPrimaryValAxID, true, c.ValueAxis)
		if baseType == ChartPareto {
			secAx := ChartAxis{NumberFormat: "0%"}
			min0, max1 := 0.0, 1.0
			secAx.Min = &min0
			secAx.Max = &max1
			if c.SecondaryValueAxis != nil {
				secAx = *c.SecondaryValueAxis
				if secAx.NumberFormat == "" {
					secAx.NumberFormat = "0%"
				}
				if secAx.Min == nil {
					secAx.Min = &min0
				}
				if secAx.Max == nil {
					secAx.Max = &max1
				}
			}
			buf = chartAppendExAxisXML(buf, chartSecondValAxID, true, secAx)
		}
	}
	buf = chartAppendSPPrTagXML(buf, "cx:spPr", c.PlotBackground, c.PlotBorder)
	buf = append(buf, `</cx:plotArea>`...)
	if !strings.EqualFold(strings.TrimSpace(c.Legend.Position), "none") {
		lgPos := chartNormalizeExLegendPos(c.Legend.Position)
		buf = append(buf, `<cx:legend pos="`...)
		buf = append(buf, lgPos...)
		buf = append(buf, `" align="ctr" overlay="`...)
		buf = append(buf, chartBoolDigit(c.Legend.Overlay)...)
		if c.Legend.Fill != nil || c.Legend.Stroke != nil || c.Legend.TextStyle != nil {
			buf = append(buf, `">`...)
			buf = chartAppendSPPrTagXML(buf, "cx:spPr", c.Legend.Fill, c.Legend.Stroke)
			buf = chartAppendTextPropsXML(buf, "cx:txPr", c.Legend.TextStyle)
			buf = append(buf, `</cx:legend>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
	}
	buf = append(buf, `</cx:chart>`...)
	buf = chartAppendSPPrTagXML(buf, "cx:spPr", c.Background, c.Border)
	if len(c.RawExtXML) > 0 && chartIsWellFormedInnerXML(string(c.RawExtXML)) {
		buf = append(buf, c.RawExtXML...)
	}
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

// chartAppendExLayoutPrXML 按ChartEx类型与区域地图配置写出cx:layoutPr分箱、聚合、地理投影与缓存元数据
// 入参: buf 目标XML字节缓冲, st ChartEx图表类型, s 当前图表系列, rm 可选区域地图配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendExLayoutPrXML(buf []byte, st ChartType, s ChartSeries, rm *ChartRegionMapConfig) []byte {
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
	case ChartHistogram, ChartPareto:
		hasBinWidth := s.BinWidth > 0 && !math.IsNaN(s.BinWidth) && !math.IsInf(s.BinWidth, 0)
		hasBinCount := s.BinCount > 0
		hasOver := s.OverflowBin != nil && !math.IsNaN(*s.OverflowBin) && !math.IsInf(*s.OverflowBin, 0)
		hasUnder := s.UnderflowBin != nil && !math.IsNaN(*s.UnderflowBin) && !math.IsInf(*s.UnderflowBin, 0)
		hasNumBin := hasBinWidth || hasBinCount || hasOver || hasUnder
		if s.BinByCategory || (st == ChartPareto && !hasNumBin) {
			body = append(body, `<cx:aggregation/>`...)
		} else if hasNumBin {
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
			if hasBinWidth || hasBinCount {
				body = append(body, `>`...)
				if hasBinWidth {
					body = append(body, `<cx:binSize val="`...)
					body = chartAppendFloat(body, s.BinWidth)
					body = append(body, `"/>`...)
				} else if hasBinCount {
					body = append(body, `<cx:binCount val="`...)
					body = strconv.AppendInt(body, int64(s.BinCount), 10)
					body = append(body, `"/>`...)
				}
				body = append(body, `</cx:binning>`...)
			} else {
				body = append(body, `/>`...)
			}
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
	case ChartRegionMap:
		proj := "automatic"
		viewed := "automatic"
		lang := "zh-CN"
		reg := "CN"
		geoCache := ""
		if rm != nil {
			if p := strings.TrimSpace(rm.ProjectionType); p != "" {
				proj = p
			}
			if v := strings.TrimSpace(rm.ViewedRegionType); v != "" {
				viewed = v
			}
			if l := strings.TrimSpace(rm.CultureLanguage); l != "" {
				lang = l
			}
			if r := strings.TrimSpace(rm.CultureRegion); r != "" {
				reg = r
			}
			geoCache = strings.TrimSpace(rm.GeoCacheXML)
		}
		body = append(body, `<cx:geography projectionType="`...)
		body = appendXMLEscaped(body, proj)
		body = append(body, `" viewedRegionType="`...)
		body = appendXMLEscaped(body, viewed)
		body = append(body, `" cultureLanguage="`...)
		body = appendXMLEscaped(body, lang)
		body = append(body, `" cultureRegion="`...)
		body = appendXMLEscaped(body, reg)
		body = append(body, `"><cx:geoCache provider="Bing">`...)
		if geoCache != "" {
			if chartIsWellFormedInnerXML(geoCache) {
				body = append(body, geoCache...)
			} else {
				body = appendXMLEscaped(body, strings.ToValidUTF8(geoCache, ""))
			}
		} else {
			body = append(body, `<cx:clear><cx:geoLocations/></cx:clear>`...)
		}
		body = append(body, `</cx:geoCache></cx:geography>`...)
	}
	if len(body) == 0 {
		return buf
	}
	buf = append(buf, `<cx:layoutPr>`...)
	buf = append(buf, body...)
	return append(buf, `</cx:layoutPr>`...)
}

// chartAppendExRegionMapColorsXML 写出区域地图的2色/3色值色带配置（遵循MS-ODRAWXML顺序先valueColors后valueColorPositions）
// 入参: buf 目标XML字节缓冲, rm 区域地图配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendExRegionMapColorsXML(buf []byte, rm *ChartRegionMapConfig) []byte {
	if rm == nil {
		return buf
	}
	mode := strings.ToLower(strings.TrimSpace(rm.ColorMode))
	if mode == "categorical" || mode == "category" {
		return buf
	}
	hasMin := rm.MinColor != nil
	hasMid := rm.MidColor != nil
	hasMax := rm.MaxColor != nil
	if !hasMin && !hasMid && !hasMax && mode != "diverging" && mode != "sequential" {
		return buf
	}
	if hasMin || hasMid || hasMax {
		buf = append(buf, `<cx:valueColors>`...)
		if hasMin {
			buf = append(buf, `<cx:minColor>`...)
			buf = pptxAppendColorXML(buf, *rm.MinColor)
			buf = append(buf, `</cx:minColor>`...)
		}
		if hasMid {
			buf = append(buf, `<cx:midColor>`...)
			buf = pptxAppendColorXML(buf, *rm.MidColor)
			buf = append(buf, `</cx:midColor>`...)
		}
		if hasMax {
			buf = append(buf, `<cx:maxColor>`...)
			buf = pptxAppendColorXML(buf, *rm.MaxColor)
			buf = append(buf, `</cx:maxColor>`...)
		}
		buf = append(buf, `</cx:valueColors>`...)
	}
	if hasMid || mode == "diverging" {
		return append(buf, `<cx:valueColorPositions count="3"/>`...)
	}
	if hasMin || hasMax || mode == "sequential" {
		return append(buf, `<cx:valueColorPositions count="2"/>`...)
	}
	return buf
}

// chartAppendExAxisXML 写出ChartEx扩展图表的分类轴或数值轴定义（含对数底数、轴样式与文本样式）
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
		hasLog := ax.LogBase >= 2 && ax.LogBase <= 1000 && !math.IsNaN(ax.LogBase) && !math.IsInf(ax.LogBase, 0)
		buf = append(buf, `<cx:valScaling`...)
		if ax.Min != nil && !math.IsNaN(*ax.Min) && !math.IsInf(*ax.Min, 0) && (!hasLog || *ax.Min > 0) {
			buf = append(buf, ` min="`...)
			buf = chartAppendFloat(buf, *ax.Min)
			buf = append(buf, `"`...)
		}
		if ax.Max != nil && !math.IsNaN(*ax.Max) && !math.IsInf(*ax.Max, 0) && (!hasLog || *ax.Max > 0) {
			buf = append(buf, ` max="`...)
			buf = chartAppendFloat(buf, *ax.Max)
			buf = append(buf, `"`...)
		}
		if ax.MajorUnit != nil && *ax.MajorUnit > 0 && !math.IsNaN(*ax.MajorUnit) && !math.IsInf(*ax.MajorUnit, 0) {
			buf = append(buf, ` majorUnit="`...)
			buf = chartAppendFloat(buf, *ax.MajorUnit)
			buf = append(buf, `"`...)
		}
		if hasLog {
			buf = append(buf, ` logBase="`...)
			buf = chartAppendFloat(buf, ax.LogBase)
			buf = append(buf, `"`...)
		}
		buf = append(buf, `/>`...)
	} else {
		buf = append(buf, `<cx:catScaling gapWidth="0.5"/>`...)
	}
	if strings.TrimSpace(ax.Title) != "" && !ax.Hidden {
		buf = append(buf, `<cx:title><cx:tx><cx:txData><cx:v>`...)
		buf = appendXMLEscaped(buf, ax.Title)
		buf = append(buf, `</cx:v></cx:txData></cx:tx>`...)
		buf = chartAppendTextPropsXML(buf, "cx:txPr", ax.TitleStyle)
		buf = append(buf, `</cx:title>`...)
	}
	showMajor := isVal
	if ax.ShowMajorGridLines != nil {
		showMajor = *ax.ShowMajorGridLines
	}
	if showMajor && !ax.Hidden {
		buf = append(buf, `<cx:majorGridlines/>`...)
	}
	if ax.ShowMinorGridLines && !ax.Hidden {
		buf = append(buf, `<cx:minorGridlines/>`...)
	}
	if !ax.Hidden {
		buf = append(buf, `<cx:tickLabels/>`...)
	}
	if ax.NumberFormat != "" {
		buf = append(buf, `<cx:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, ax.NumberFormat)
		buf = append(buf, `"/>`...)
	}
	buf = chartAppendSPPrTagXML(buf, "cx:spPr", nil, ax.Stroke)
	buf = chartAppendTextPropsXML(buf, "cx:txPr", ax.TextStyle)
	return append(buf, `</cx:axis>`...)
}

// parsePublicChartXMLWithTheme 使用指定文档主题配色从c:chartSpace或cx:chartSpace反序列化公开Chart模型
// 入参: data 图表XML原始字节, theme 文档主题数据
// 返回: *Chart 反序列化后的图表模型, error 解析失败错误
func parsePublicChartXMLWithTheme(data []byte, theme *themeData) (*Chart, error) {
	return parsePublicChartXMLWithThemeAndPkg(data, theme, nil, "")
}

// parsePublicChartXMLWithThemeAndPkg 结合可选OPC文档包与指定文档主题配色反序列化公开Chart模型
// 入参: data 图表XML原始字节, theme 文档主题数据, pkg 可选OPC文档包, chartPart 图表部件路径
// 返回: *Chart 反序列化后的图表模型, error 解析失败错误
func parsePublicChartXMLWithThemeAndPkg(data []byte, theme *themeData, pkg *opcPackage, chartPart string) (*Chart, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty chart xml", ErrUnsupportedFormat)
	}
	origData := data
	processed, merr := chartPreprocessMCE(data, pkg)
	if merr != nil {
		return nil, merr
	}
	data = processed
	sc := acquireStrictXMLScanner(data)
	defer releaseXMLScanner(sc)
	rootFound := false
	rootIsEx := false
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && !rootFound {
			rootFound = true
			if !sc.isLocal("chartSpace") {
				return nil, fmt.Errorf("%w: unexpected chart root element", ErrUnsupportedFormat)
			}
			if strings.Contains(strings.ToLower(sc.namespaceURI()), "chartex") {
				rootIsEx = true
			}
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, sc.strictErr)
	}
	if !rootFound {
		return nil, fmt.Errorf("%w: missing chartSpace root element", ErrUnsupportedFormat)
	}
	if rootIsEx || isChartExXMLPreprocessed(data) {
		ch, err := parsePublicChartExXMLPreprocessed(data, theme)
		if err == nil && ch != nil {
			ch.RawXML = bytes.Clone(origData)
		}
		return ch, err
	}
	cs := parseChartSpacePreprocessed(data, nil, nil)
	if cs == nil {
		return nil, fmt.Errorf("%w: failed to parse chartSpace", ErrUnsupportedFormat)
	}
	out := &Chart{
		Date1904:        cs.date1904,
		DisplayBlanksAs: cs.dispBlanksAs,
		StyleID:         cs.styleID,
		RawXML:          bytes.Clone(origData),
		RawExtXML:       chartExtractTopExtLst(data),
	}
	if cs.hasPlotVisOnly {
		pv := cs.plotVisOnly
		out.PlotVisibleOnly = &pv
	}
	if cs.roundedCorners {
		rc := true
		out.RoundedCorners = &rc
	}
	if cs.title != nil {
		out.Title = cs.title.text
		out.TitleFormula = cs.title.formula
		out.TitleRichText = chartRichRunsToPublic(cs.title.richRuns, theme)
		out.TitleLayout = chartManualLayoutToPublic(cs.title.layout)
		out.TitleStyle = chartTextStyleToPublic(cs.title.txPr, theme)
	}
	if cs.pivotSource != nil && cs.pivotSource.name != "" {
		ps := &ChartPivotSource{
			Name:     cs.pivotSource.name,
			FormatID: cs.pivotSource.fmtID,
		}
		if cs.pivotSource.hasShowFieldButtons {
			v := cs.pivotSource.showFieldButtons
			ps.ShowFieldButtons = &v
		}
		out.PivotSource = ps
	}
	if cs.view3D != nil {
		out.View3D = chartView3DToPublic(cs.view3D)
	}
	if cs.floor != nil {
		out.Floor = chartSurfaceToPublic(cs.floor, theme)
	}
	if cs.sideWall != nil {
		out.SideWall = chartSurfaceToPublic(cs.sideWall, theme)
	}
	if cs.backWall != nil {
		out.BackWall = chartSurfaceToPublic(cs.backWall, theme)
	}
	if cs.dTable != nil {
		out.DataTable = chartDataTableToPublic(cs.dTable, theme)
	}
	out.ManualLayout = chartManualLayoutToPublic(cs.plotLayout)
	if cs.legend == nil {
		out.Legend = ChartLegend{Position: "none"}
	} else {
		lg := ChartLegend{
			Position:     cs.legend.pos,
			Overlay:      cs.legend.overlay,
			ManualLayout: chartManualLayoutToPublic(cs.legend.layout),
			TextStyle:    chartTextStyleToPublic(cs.legend.txPr, theme),
		}
		if cs.legend.hasSP {
			lg.Fill, lg.Stroke = chartDMLSPToPublic(cs.legend.spPr, theme)
		}
		if len(cs.legend.entryCfgs) > 0 {
			keys := make([]int, 0, len(cs.legend.entryCfgs))
			for k := range cs.legend.entryCfgs {
				keys = append(keys, k)
			}
			sort.Ints(keys)
			for _, k := range keys {
				ent := cs.legend.entryCfgs[k]
				if ent == nil {
					continue
				}
				pubEnt := ChartLegendEntry{Index: ent.idx, Delete: ent.deleted}
				if ent.hasTxPr {
					pubEnt.TextStyle = chartTextStyleToPublic(ent.txPr, theme)
				}
				lg.Entries = append(lg.Entries, pubEnt)
			}
		}
		out.Legend = lg
	}
	if cs.hasSP {
		out.Background, out.Border = chartDMLSPToPublic(cs.spPr, theme)
	}
	if cs.plotHasSP {
		out.PlotBackground, out.PlotBorder = chartDMLSPToPublic(cs.plotSP, theme)
	}
	if len(cs.charts) == 0 {
		out.Type = ChartBar
		chartRecordOrigFingerprints(out)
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
			out.CategoryAxis = chartAxisToPublic(primaryCatAx, theme)
		}
		if primaryValAx != nil && primaryValAx.id >= 0 {
			out.ValueAxis = chartAxisToPublic(primaryValAx, theme)
		}
	}
	for _, id := range cs.axisOrder {
		if ax := cs.axes[id]; ax != nil && ax.kind == "serAx" {
			dax := chartAxisToPublic(ax, theme)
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
			axPub := chartAxisToPublic(valAx, theme)
			out.SecondaryValueAxis = &axPub
			if catAx != nil && catAx.id >= 0 && (primaryCatAx == nil || catAx.id != primaryCatAx.id) {
				scPub := chartAxisToPublic(catAx, theme)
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
		if out.DropLines == nil && pl.hasDropLines {
			_, st := chartDMLSPToPublic(pl.dropLinesSP, theme)
			out.DropLines = &ChartLines{Show: true, Stroke: st}
		}
		if out.HighLowLines == nil && pl.hasHiLow {
			_, st := chartDMLSPToPublic(pl.hiLowSP, theme)
			out.HighLowLines = &ChartLines{Show: true, Stroke: st}
		}
		if out.SeriesLines == nil && pl.hasSerLines {
			var st *SceneStroke
			if pl.hasSerLinesSP {
				_, st = chartDMLSPToPublic(pl.serLinesSP, theme)
			}
			out.SeriesLines = &ChartLines{Show: true, Stroke: st}
		}
		if pType == ChartBubble {
			if pl.sizeRepresents != "" {
				out.SizeRepresents = pl.sizeRepresents
			}
			if pl.hasBubbleScale {
				bs := int(math.Round(pl.bubbleScale))
				out.BubbleScale = &bs
			}
			if pl.showNegBubbles {
				sn := true
				out.ShowNegativeBubbles = &sn
			}
		}
		if !hasBarProps && (pType == ChartBar || pType == ChartBarHorizontal || pType == ChartBar3D || pType == ChartBar3DHorizontal) {
			if pl.hasGapWidth {
				gw := int(math.Round(pl.gapWidth))
				out.GapWidth = &gw
			}
			if pl.hasOverlap {
				ov := int(math.Round(pl.overlap))
				out.Overlap = &ov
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
				out.SplitPosition = pl.splitPos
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
			}
			if len(s.errBars) > 0 {
				ps.ErrorBars = make([]ChartErrorBars, 0, len(s.errBars))
				for ei := range s.errBars {
					if pe := chartErrBarsToPublic(&s.errBars[ei], theme); pe != nil {
						ps.ErrorBars = append(ps.ErrorBars, *pe)
					}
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
	chartRecordOrigFingerprints(out)
	return out, nil
}

// parsePublicChartExXML 从Office 365 cx:chartSpace XML字节反序列化为公开Chart模型
// 入参: data ChartEx XML原始字节, theme 文档主题数据
// 返回: *Chart 反序列化后的图表模型, error 解析失败错误
func parsePublicChartExXML(data []byte, theme *themeData) (*Chart, error) {
	processed, err := chartPreprocessMCE(data, nil)
	if err != nil {
		return nil, err
	}
	return parsePublicChartExXMLPreprocessed(processed, theme)
}

// parsePublicChartExXMLPreprocessed 从已完成MCE预处理的cx:chartSpace反序列化公开Chart模型
// 入参: data 已预处理的ChartEx XML字节, theme 文档主题数据
// 返回: *Chart 反序列化后的扩展图表模型, error 解析失败错误
func parsePublicChartExXMLPreprocessed(data []byte, theme *themeData) (*Chart, error) {
	cx := parseCXChartSpacePreprocessed(data, nil)
	if cx == nil {
		return nil, fmt.Errorf("%w: failed to parse cx:chartSpace", ErrUnsupportedFormat)
	}
	out := &Chart{
		IsChartEx: true,
		RawXML:    bytes.Clone(data),
		RawExtXML: chartExtractTopExtLst(data),
	}
	if cx.title != nil {
		out.Title = cx.title.text
		out.TitleStyle = chartTextStyleToPublic(cx.title.txPr, theme)
	}
	if cx.legend == nil {
		out.Legend = ChartLegend{Position: "none"}
	} else {
		lg := ChartLegend{
			Position:  cx.legend.pos,
			Overlay:   cx.legend.overlay,
			TextStyle: chartTextStyleToPublic(cx.legend.txPr, theme),
		}
		if cx.legend.hasSP {
			lg.Fill, lg.Stroke = chartDMLSPToPublic(cx.legend.spPr, theme)
		}
		out.Legend = lg
	}
	if cx.hasSP {
		out.Background, out.Border = chartDMLSPToPublic(cx.spPr, theme)
	}
	if cx.plotHasSP {
		out.PlotBackground, out.PlotBorder = chartDMLSPToPublic(cx.plotSP, theme)
	}
	if cx.catAxis != nil {
		out.CategoryAxis = cxAxisToPublic(cx.catAxis, theme)
	}
	if cx.valAxis != nil {
		out.ValueAxis = cxAxisToPublic(cx.valAxis, theme)
	}
	if cx.secValAxis != nil {
		sec := cxAxisToPublic(cx.secValAxis, theme)
		out.SecondaryValueAxis = &sec
	}
	if len(cx.series) == 0 {
		out.Type = ChartWaterfall
		chartRecordOrigFingerprints(out)
		return out, nil
	}
	out.Type = chartExLayoutIDToPublicType(cx.series[0].layoutID)
	for _, s := range cx.series {
		if strings.EqualFold(s.layoutID, "paretoLine") {
			out.Type = ChartPareto
			break
		}
	}
	if out.Type == ChartRegionMap {
		s0 := cx.series[0]
		if s0.geoProjection != "" || s0.geoViewedRegion != "" || s0.geoCultureLang != "" || s0.geoCultureRegion != "" || s0.hasGeoCache || s0.colorMapMode != "" || s0.hasMinColor || s0.hasMidColor || s0.hasMaxColor || len(s0.dataPoints) > 0 {
			th := theme
			if th == nil {
				th = builtinDefaultTheme
			}
			rm := &ChartRegionMapConfig{
				ProjectionType:   s0.geoProjection,
				ViewedRegionType: s0.geoViewedRegion,
				CultureLanguage:  s0.geoCultureLang,
				CultureRegion:    s0.geoCultureRegion,
				ColorMode:        s0.colorMapMode,
				GeoCacheXML:      s0.geoCacheRaw,
			}
			if s0.hasMinColor {
				if c, ok := th.resolveColor(s0.minColor, nil, nil); ok {
					rm.MinColor = &c
				}
			}
			if s0.hasMidColor {
				if c, ok := th.resolveColor(s0.midColor, nil, nil); ok {
					rm.MidColor = &c
				}
			}
			if s0.hasMaxColor {
				if c, ok := th.resolveColor(s0.maxColor, nil, nil); ok {
					rm.MaxColor = &c
				}
			}
			hasContinuous := strings.EqualFold(s0.colorMapMode, "sequential") || strings.EqualFold(s0.colorMapMode, "diverging") || s0.hasMinColor || s0.hasMidColor || s0.hasMaxColor
			if !hasContinuous && len(s0.dataPoints) > 0 {
				keys := make([]int, 0, len(s0.dataPoints))
				for k := range s0.dataPoints {
					keys = append(keys, k)
				}
				sort.Ints(keys)
				contiguous := true
				catColors := make([]gfxgo.Color, 0, len(keys))
				for idx, k := range keys {
					if k != idx {
						contiguous = false
						break
					}
					dp := s0.dataPoints[k]
					if dp == nil || !dp.hasSP {
						contiguous = false
						break
					}
					f, _ := chartDMLSPToPublic(dp.spPr, th)
					if f == nil || f.Kind != ScenePaintSolid {
						contiguous = false
						break
					}
					catColors = append(catColors, f.Color)
				}
				if contiguous && len(catColors) > 0 {
					rm.CategoryColors = catColors
					if rm.ColorMode == "" {
						rm.ColorMode = "categorical"
					}
				}
			}
			if !hasContinuous && rm.ColorMode == "" {
				dt0 := cx.data[s0.dataID]
				if dt0 == nil && len(cx.dataOrder) > 0 {
					dt0 = cx.data[cx.dataOrder[0]]
				}
				if dt0 != nil && len(dt0.vals) == 0 && len(dt0.cats) > 0 {
					rm.ColorMode = "categorical"
				}
			}
			out.RegionMap = rm
		}
	}
	out.Series = make([]ChartSeries, 0, len(cx.series))
	for i, s := range cx.series {
		if out.Type == ChartPareto && len(cx.series) == 2 && i == 1 && strings.EqualFold(s.layoutID, "paretoLine") && s.dataID == cx.series[0].dataID && !s.hasSP && !s.hasDataLabels && len(s.dataPoints) == 0 && (strings.TrimSpace(s.name) == "" || strings.EqualFold(strings.TrimSpace(s.name), "Cumulative %")) {
			continue
		}
		st := chartExLayoutIDToPublicType(s.layoutID)
		if out.Type == ChartPareto {
			st = ChartPareto
		}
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
		if dt != nil && !(out.Type == ChartPareto && i > 0 && s.dataID == cx.series[0].dataID) {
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
			dl := &ChartDataLabels{
				ShowValue:       s.showVal,
				ShowCategory:    s.showCat,
				ShowSeries:      s.showSer,
				ShowPercent:     s.showPercent,
				ShowLeaderLines: s.showLeaderLines,
				Position:        s.dataLabelPos,
				NumberFormat:    s.dataLabelNumFmt,
				Separator:       s.dataLabelSeparator,
				TextStyle:       chartTextStyleToPublic(s.dataLabelTxPr, theme),
			}
			if s.hasDataLabelSP {
				dl.Fill, dl.Stroke = chartDMLSPToPublic(s.dataLabelSP, theme)
			}
			ps.DataLabels = dl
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
	chartRecordOrigFingerprints(out)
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

// chartPlotAxisFamily 返回指定图表类型所归属的坐标轴类型与方向族
// 入参: t 子图基础图表类型
// 返回: chartAxisFamily 对应的坐标轴族枚举
func chartPlotAxisFamily(t ChartType) chartAxisFamily {
	if t == ChartBarHorizontal || t == ChartBar3DHorizontal {
		return chartAxisFamilyCatHoriz
	}
	if chartIsXYType(t) {
		return chartAxisFamilyXY
	}
	return chartAxisFamilyCatVert
}

// chartGroupSeriesForWrite 将全部系列按最终图表类型与主次轴归并为一个或多个有序子图组，并按ECMA-376拆分5系列及以上股价图成交量至独立柱形图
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
	expanded := make([]chartWritePlotGroup, 0, len(groups)+1)
	for _, g := range groups {
		if g.chartType == ChartStock && len(g.series) >= 5 {
			volItem := g.series[0]
			volItem.ser.Type = ChartBar
			volItem.ser.SecondaryAxis = false
			expanded = append(expanded, chartWritePlotGroup{
				chartType: ChartBar,
				secondary: false,
				series:    []chartWriteSeriesItem{volItem},
			})
			priceItems := make([]chartWriteSeriesItem, len(g.series)-1)
			for pi := range priceItems {
				priceItems[pi] = g.series[pi+1]
				priceItems[pi].ser.SecondaryAxis = true
			}
			expanded = append(expanded, chartWritePlotGroup{
				chartType: ChartStock,
				secondary: true,
				series:    priceItems,
			})
			continue
		}
		expanded = append(expanded, g)
	}
	return expanded, allPie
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

// chartRichRunsPlainText 拼接图表富文本片段切片的纯文本内容以判断标题或标签文本是否被直接修改
// 入参: runs 图表富文本片段切片
// 返回: string 拼接后的纯文本字符串
func chartRichRunsPlainText(runs []ChartRichRun) string {
	var sb strings.Builder
	for _, r := range runs {
		sb.WriteString(r.Text)
	}
	return sb.String()
}

// chartAppendTitleXML 将图表或坐标轴标题（支持公式引用、富文本与纯文本）序列化为DrawingML XML
// 入参: buf 输出字节缓冲, text 纯文本标题, formula 可选单元格引用公式, richRuns 可选富文本片段列表, layout 可选手动布局, style 可选标题文字样式
// 返回: []byte 追加后的字节缓冲
func chartAppendTitleXML(buf []byte, text, formula string, richRuns []ChartRichRun, layout *ChartManualLayout, style *ChartTextStyle) []byte {
	buf = append(buf, `<c:title><c:tx>`...)
	useRich := len(richRuns) > 0 && (text == "" || chartRichRunsPlainText(richRuns) == text)
	if strings.TrimSpace(formula) != "" {
		buf = append(buf, `<c:strRef><c:f>`...)
		buf = appendXMLEscaped(buf, formula)
		buf = append(buf, `</c:f>`...)
		if text != "" {
			buf = append(buf, `<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>`...)
			buf = appendXMLEscaped(buf, text)
			buf = append(buf, `</c:v></c:pt></c:strCache>`...)
		}
		buf = append(buf, `</c:strRef>`...)
	} else if useRich {
		buf = append(buf, `<c:rich><a:bodyPr/><a:lstStyle/>`...)
		buf = chartAppendRichRunsParagraphsXML(buf, richRuns, style)
		buf = append(buf, `</c:rich>`...)
	} else {
		buf = append(buf, `<c:rich><a:bodyPr/><a:lstStyle/>`...)
		lines := strings.Split(text, "\n")
		for _, line := range lines {
			buf = append(buf, `<a:p><a:pPr><a:defRPr/></a:pPr><a:r>`...)
			buf = chartAppendRunPrXML(buf, "a:rPr", style)
			buf = append(buf, `<a:t>`...)
			buf = appendXMLEscaped(buf, line)
			buf = append(buf, `</a:t></a:r></a:p>`...)
		}
		buf = append(buf, `</c:rich>`...)
	}
	buf = append(buf, `</c:tx>`...)
	buf = chartAppendLayoutXML(buf, layout, false)
	buf = append(buf, `<c:overlay val="0"/>`...)
	buf = chartAppendTextPropsXML(buf, "c:txPr", style)
	return append(buf, `</c:title>`...)
}

// chartAppendRichRunsParagraphsXML 将多Run图表富文本切片按换行拆分为<a:p>段落并写出各Run独立样式
// 入参: buf 目标XML字节缓冲, runs 图表富文本片段切片, baseStyle 默认文本样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendRichRunsParagraphsXML(buf []byte, runs []ChartRichRun, baseStyle *ChartTextStyle) []byte {
	var paras [][]ChartRichRun
	var cur []ChartRichRun
	for _, r := range runs {
		parts := strings.Split(strings.ReplaceAll(strings.ReplaceAll(r.Text, "\r\n", "\n"), "\r", "\n"), "\n")
		for pi, seg := range parts {
			if pi > 0 {
				paras = append(paras, cur)
				cur = nil
			}
			if seg != "" {
				rc := r
				rc.Text = seg
				cur = append(cur, rc)
			}
		}
	}
	paras = append(paras, cur)
	for _, p := range paras {
		buf = append(buf, `<a:p><a:pPr><a:defRPr/></a:pPr>`...)
		if len(p) == 0 {
			buf = append(buf, `<a:endParaRPr lang="zh-CN"/>`...)
		} else {
			for _, r := range p {
				st := baseStyle
				if r.FontFamily != "" || r.FontSize > 0 || r.Bold || r.Italic || r.Color != nil {
					merged := ChartTextStyle{}
					if baseStyle != nil {
						merged = *baseStyle
					}
					if r.FontFamily != "" {
						merged.FontFamily = r.FontFamily
					}
					if r.FontSize > 0 {
						merged.FontSize = r.FontSize
					}
					if r.Bold {
						merged.Bold = true
					}
					if r.Italic {
						merged.Italic = true
					}
					if r.Color != nil {
						merged.Color = r.Color
					}
					st = &merged
				}
				buf = append(buf, `<a:r>`...)
				buf = chartAppendRunPrXML(buf, "a:rPr", st)
				buf = append(buf, `<a:t>`...)
				buf = appendXMLEscaped(buf, r.Text)
				buf = append(buf, `</a:t></a:r>`...)
			}
		}
		buf = append(buf, `</a:p>`...)
	}
	return buf
}

// chartAppendRunPrXML 写出DrawingML文字属性元素(a:rPr或a:defRPr)
// 入参: buf 目标XML字节缓冲, tag 元素标签名, style 文本样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendRunPrXML(buf []byte, tag string, style *ChartTextStyle) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, ` lang="zh-CN"`...)
	if style != nil {
		if style.FontSize > 0 && !math.IsNaN(style.FontSize) && !math.IsInf(style.FontSize, 0) {
			buf = append(buf, ` sz="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(style.FontSize*100.0)), 10)
			buf = append(buf, '"')
		}
		if style.Bold {
			buf = append(buf, ` b="1"`...)
		}
		if style.Italic {
			buf = append(buf, ` i="1"`...)
		}
	}
	hasInner := style != nil && (style.Color != nil || strings.TrimSpace(style.FontFamily) != "")
	if !hasInner {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	if style.Color != nil {
		buf = append(buf, `<a:solidFill>`...)
		buf = pptxAppendColorXML(buf, *style.Color)
		buf = append(buf, `</a:solidFill>`...)
	}
	if fam := strings.TrimSpace(style.FontFamily); fam != "" {
		buf = append(buf, `<a:latin typeface="`...)
		buf = appendXMLEscaped(buf, fam)
		buf = append(buf, `"/><a:ea typeface="`...)
		buf = appendXMLEscaped(buf, fam)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// chartAppendTextPropsXML 按指定标签名(c:txPr或cx:txPr)写出DrawingML文本样式节点
// 入参: buf 目标XML字节缓冲, tag 外层元素标签名, style 文本样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendTextPropsXML(buf []byte, tag string, style *ChartTextStyle) []byte {
	if style == nil {
		return buf
	}
	if strings.TrimSpace(style.FontFamily) == "" && style.FontSize <= 0 && !style.Bold && !style.Italic && style.Color == nil {
		return buf
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, `><a:bodyPr/><a:lstStyle/><a:p><a:pPr>`...)
	buf = chartAppendRunPrXML(buf, "a:defRPr", style)
	buf = append(buf, `</a:pPr><a:endParaRPr lang="zh-CN"/></a:p></`...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// chartAppendSurfaceXML 写出<c:floor>、<c:sideWall>或<c:backWall>三维墙面厚度与填充描边节点
// 入参: buf 目标XML字节缓冲, tag 表面标签名, sf 表面样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSurfaceXML(buf []byte, tag string, sf *ChartSurfaceStyle) []byte {
	if sf == nil {
		return buf
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
	if sf.Thickness > 0 {
		th := sf.Thickness
		if th > 100 {
			th = 100
		}
		buf = append(buf, `<c:thickness val="`...)
		buf = strconv.AppendInt(buf, int64(th), 10)
		buf = append(buf, `"/>`...)
	}
	buf = chartAppendSPPrXML(buf, sf.Fill, sf.Stroke)
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// chartAppendDataTableXML 按ECMA-376 CT_DTable顺序写出<c:dTable>独立四项开关、框体样式与字体样式
// 入参: buf 目标XML字节缓冲, dt 数据表配置指针(nil时默认四项全1)
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendDataTableXML(buf []byte, dt *ChartDataTable) []byte {
	horz, vert, outline, keys := true, true, true, true
	if dt != nil {
		if dt.ShowHorizontalBorder != nil {
			horz = *dt.ShowHorizontalBorder
		}
		if dt.ShowVerticalBorder != nil {
			vert = *dt.ShowVerticalBorder
		}
		if dt.ShowOutline != nil {
			outline = *dt.ShowOutline
		}
		if dt.ShowKeys != nil {
			keys = *dt.ShowKeys
		}
	}
	buf = append(buf, `<c:dTable>`...)
	buf = chartAppendBoolTag(buf, "c:showHorzBorder", horz)
	buf = chartAppendBoolTag(buf, "c:showVertBorder", vert)
	buf = chartAppendBoolTag(buf, "c:showOutline", outline)
	buf = chartAppendBoolTag(buf, "c:showKeys", keys)
	if dt != nil {
		buf = chartAppendSPPrXML(buf, dt.Fill, dt.Stroke)
		buf = chartAppendTextPropsXML(buf, "c:txPr", dt.TextStyle)
	}
	return append(buf, `</c:dTable>`...)
}

// chartResolveGroupGrouping 解析子图组最终生效的分组模式枚举
// 入参: c 图表模型指针, grp 子图组
// 返回: string 归一化分组模式字符串
func chartResolveGroupGrouping(c *Chart, grp chartWritePlotGroup) string {
	for _, it := range grp.series {
		if g := strings.TrimSpace(it.ser.Grouping); g != "" {
			return chartNormalizeGrouping(grp.chartType, g)
		}
	}
	return chartNormalizeGrouping(grp.chartType, c.Grouping)
}

// chartAppendLayoutXML 写出标准<c:layout>及可选<c:manualLayout>归一化定位节点
// 入参: buf 目标XML字节缓冲, ml 手动布局配置, isPlotArea 是否用于绘图区
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendLayoutXML(buf []byte, ml *ChartManualLayout, isPlotArea bool) []byte {
	if ml == nil || ml.Width <= 0 || ml.Height <= 0 {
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
	buf = chartAppendFloat(buf, ml.Width)
	buf = append(buf, `"/><c:h val="`...)
	buf = chartAppendFloat(buf, ml.Height)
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
	rotX := v3.RotationX
	if rotX < -90 {
		rotX = -90
	}
	if rotX > 90 {
		rotX = 90
	}
	buf = append(buf, `<c:rotX val="`...)
	buf = strconv.AppendInt(buf, int64(rotX), 10)
	buf = append(buf, `"/>`...)
	if v3.HeightPercent > 0 {
		hp := v3.HeightPercent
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
	rotY := v3.RotationY % 360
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
	if v3.RightAngleAxes != nil {
		buf = chartAppendBoolTag(buf, "c:rAngAx", *v3.RightAngleAxes)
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

// chartAppendDataPointLabelXML 按ECMA-376 CT_DLbl严格子元素顺序写出单点数据标签覆写<c:dLbl>节点
// 入参: buf 目标XML字节缓冲, pt 单点数据标签配置, plotType 子图基础类型
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendDataPointLabelXML(buf []byte, pt ChartDataPointLabel, plotType ChartType) []byte {
	if pt.Index < 0 {
		return buf
	}
	buf = append(buf, `<c:dLbl><c:idx val="`...)
	buf = strconv.AppendInt(buf, int64(pt.Index), 10)
	buf = append(buf, `"/>`...)
	if pt.Delete {
		return append(buf, `<c:delete val="1"/></c:dLbl>`...)
	}
	if pt.ManualLayout != nil && pt.ManualLayout.Width > 0 && pt.ManualLayout.Height > 0 {
		buf = chartAppendLayoutXML(buf, pt.ManualLayout, false)
	}
	if pt.Text != "" || len(pt.RichText) > 0 {
		buf = append(buf, `<c:tx><c:rich><a:bodyPr/><a:lstStyle/>`...)
		if len(pt.RichText) > 0 && (pt.Text == "" || chartRichRunsPlainText(pt.RichText) == pt.Text) {
			buf = chartAppendRichRunsParagraphsXML(buf, pt.RichText, pt.TextStyle)
		} else {
			for _, line := range strings.Split(pt.Text, "\n") {
				buf = append(buf, `<a:p><a:pPr><a:defRPr/></a:pPr><a:r>`...)
				buf = chartAppendRunPrXML(buf, "a:rPr", pt.TextStyle)
				buf = append(buf, `<a:t>`...)
				buf = appendXMLEscaped(buf, line)
				buf = append(buf, `</a:t></a:r></a:p>`...)
			}
		}
		buf = append(buf, `</c:rich></c:tx>`...)
	}
	if pt.NumberFormat != "" {
		buf = append(buf, `<c:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, pt.NumberFormat)
		buf = append(buf, `" sourceLinked="0"/>`...)
	}
	buf = chartAppendSPPrXML(buf, pt.Fill, pt.Stroke)
	buf = chartAppendTextPropsXML(buf, "c:txPr", pt.TextStyle)
	if pt.Position != "" && chartDataLabelPosAllowed(plotType, pt.Position) {
		buf = append(buf, `<c:dLblPos val="`...)
		buf = appendXMLEscaped(buf, pt.Position)
		buf = append(buf, `"/>`...)
	}
	if pt.ShowLegendKey != nil {
		buf = chartAppendBoolTag(buf, "c:showLegendKey", *pt.ShowLegendKey)
	}
	if pt.ShowValue != nil {
		buf = chartAppendBoolTag(buf, "c:showVal", *pt.ShowValue)
	}
	if pt.ShowCategory != nil {
		buf = chartAppendBoolTag(buf, "c:showCatName", *pt.ShowCategory)
	}
	if pt.ShowSeries != nil {
		buf = chartAppendBoolTag(buf, "c:showSerName", *pt.ShowSeries)
	}
	if pt.ShowPercent != nil {
		buf = chartAppendBoolTag(buf, "c:showPercent", *pt.ShowPercent)
	}
	if pt.ShowBubbleSize != nil {
		buf = chartAppendBoolTag(buf, "c:showBubbleSize", *pt.ShowBubbleSize)
	}
	if pt.Separator != "" {
		buf = append(buf, `<c:separator>`...)
		buf = appendXMLEscaped(buf, pt.Separator)
		buf = append(buf, `</c:separator>`...)
	}
	return append(buf, `</c:dLbl>`...)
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
	if len(dl.Points) > 0 {
		pts := append([]ChartDataPointLabel(nil), dl.Points...)
		sort.SliceStable(pts, func(a, b int) bool { return pts[a].Index < pts[b].Index })
		for _, pt := range pts {
			buf = chartAppendDataPointLabelXML(buf, pt, plotType)
		}
	}
	if dl.NumberFormat != "" {
		buf = append(buf, `<c:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, dl.NumberFormat)
		buf = append(buf, `" sourceLinked="0"/>`...)
	}
	buf = chartAppendSPPrXML(buf, dl.Fill, dl.Stroke)
	buf = chartAppendTextPropsXML(buf, "c:txPr", dl.TextStyle)
	if dl.Position != "" && chartDataLabelPosAllowed(plotType, dl.Position) {
		buf = append(buf, `<c:dLblPos val="`...)
		buf = appendXMLEscaped(buf, dl.Position)
		buf = append(buf, `"/>`...)
	}
	buf = chartAppendBoolTag(buf, "c:showLegendKey", dl.ShowLegendKey)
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
	if spec.DisplayRSquared {
		buf = append(buf, `<c:dispRSqr val="1"/>`...)
	}
	if spec.DisplayEquation {
		buf = append(buf, `<c:dispEq val="1"/>`...)
	}
	if spec.Label != nil {
		buf = append(buf, `<c:trendlineLbl>`...)
		if spec.Label.ManualLayout != nil {
			ml := spec.Label.ManualLayout
			buf = append(buf, `<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="`...)
			buf = chartAppendFloat(buf, ml.X)
			buf = append(buf, `"/><c:y val="`...)
			buf = chartAppendFloat(buf, ml.Y)
			buf = append(buf, `"/>`...)
			if ml.Width > 0 {
				buf = append(buf, `<c:w val="`...)
				buf = chartAppendFloat(buf, ml.Width)
				buf = append(buf, `"/>`...)
			}
			if ml.Height > 0 {
				buf = append(buf, `<c:h val="`...)
				buf = chartAppendFloat(buf, ml.Height)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</c:manualLayout></c:layout>`...)
		}
		if spec.Label.NumberFormat != "" {
			buf = append(buf, `<c:numFmt formatCode="`...)
			buf = appendXMLEscaped(buf, spec.Label.NumberFormat)
			buf = append(buf, `" sourceLinked="0"/>`...)
		}
		buf = chartAppendSPPrXML(buf, spec.Label.Fill, spec.Label.Stroke)
		lblTx := &ChartTextStyle{
			FontFamily: spec.Label.FontFamily,
			FontSize:   spec.Label.FontSize,
			Bold:       spec.Label.Bold,
			Italic:     spec.Label.Italic,
			Color:      spec.Label.Color,
		}
		buf = chartAppendTextPropsXML(buf, "c:txPr", lblTx)
		buf = append(buf, `</c:trendlineLbl>`...)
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
	dir := strings.TrimSpace(eb.Direction)
	if dir != "x" && dir != "y" {
		dir = "y"
	}
	barType := strings.TrimSpace(eb.BarType)
	if barType != "both" && barType != "minus" && barType != "plus" {
		barType = "both"
	}
	valType := strings.TrimSpace(eb.ValueType)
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
	} else if valType != "stdErr" || eb.Value > 0 {
		buf = append(buf, `<c:val val="`...)
		buf = chartAppendFloat(buf, eb.Value)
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

// chartAppendPlotGroupXMLWithSerAx 按各图表类型严格Schema顺序写出单个子图容器并显式绑定指定深度轴ID
// 入参: buf 目标XML字节缓冲, c 图表模型指针, grp 归并后的子图组, catAxID 绑定的分类轴ID, valAxID 绑定的数值轴ID, serAxID 绑定的系列深度轴ID, defCats 回退分类标签列表, defCatLevels 回退多级分类列表, defCatFormula 回退分类单元格公式, valNumFmt 数值轴数字格式代码
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendPlotGroupXMLWithSerAx(buf []byte, c *Chart, grp chartWritePlotGroup, catAxID, valAxID, serAxID int64, defCats []string, defCatLevels [][]string, defCatFormula, valNumFmt string) []byte {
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
		needSer := chartNeedsSeriesAxis(grp.chartType)
		if (grp.chartType == ChartBar3D || grp.chartType == ChartBar3DHorizontal) && resolveGrouping() == "standard" {
			needSer = true
		}
		if needSer {
			if serAxID <= 0 {
				serAxID = chartPrimarySerAxID
			}
			b = append(b, `<c:axId val="`...)
			b = strconv.AppendInt(b, serAxID, 10)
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
		gap := 150
		if c.GapWidth != nil {
			gap = *c.GapWidth
		}
		if gap < 0 {
			gap = 0
		}
		if gap > 500 {
			gap = 500
		}
		buf = append(buf, `<c:gapWidth val="`...)
		buf = strconv.AppendInt(buf, int64(gap), 10)
		buf = append(buf, `"/>`...)
		if !is3DBar {
			var overlap int
			writeOverlap := false
			if c.Overlap != nil {
				overlap = *c.Overlap
				writeOverlap = true
			} else if grouping == "stacked" || grouping == "percentStacked" {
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
			buf = chartAppendChartLinesXML(buf, "c:serLines", c.SeriesLines)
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
		buf = chartAppendChartLinesXML(buf, "c:dropLines", c.DropLines)
		buf = chartAppendChartLinesXML(buf, "c:hiLowLines", c.HighLowLines)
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
		buf = chartAppendChartLinesXML(buf, "c:dropLines", c.DropLines)
		buf = appendAxIDs(buf)
		return append(buf, `</c:line3DChart>`...)
	case ChartStock:
		buf = append(buf, `<c:stockChart>`...)
		buf = appendSeries(buf)
		buf = chartAppendDataLabelsXML(buf, c.DataLabels, grp.chartType)
		buf = chartAppendChartLinesXML(buf, "c:dropLines", c.DropLines)
		if c.HighLowLines != nil {
			buf = chartAppendChartLinesXML(buf, "c:hiLowLines", c.HighLowLines)
		} else {
			buf = append(buf, `<c:hiLowLines/>`...)
		}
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
		buf = chartAppendChartLinesXML(buf, "c:dropLines", c.DropLines)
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
		splitPos := c.SplitPosition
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
		buf = append(buf, `<c:secondPieSize val="`...)
		buf = strconv.AppendInt(buf, int64(secSize), 10)
		buf = append(buf, `"/>`...)
		if c.SeriesLines != nil {
			buf = chartAppendChartLinesXML(buf, "c:serLines", c.SeriesLines)
		} else {
			buf = append(buf, `<c:serLines/>`...)
		}
		return append(buf, `</c:ofPieChart>`...)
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
		bScale := 100
		if c.BubbleScale != nil {
			bScale = *c.BubbleScale
			if bScale < 0 {
				bScale = 0
			}
			if bScale > 300 {
				bScale = 300
			}
		}
		showNeg := false
		if c.ShowNegativeBubbles != nil {
			showNeg = *c.ShowNegativeBubbles
		}
		sizeRep := strings.TrimSpace(c.SizeRepresents)
		if sizeRep != "w" && sizeRep != "area" {
			sizeRep = "area"
		}
		buf = append(buf, `<c:bubble3D val="0"/><c:bubbleScale val="`...)
		buf = strconv.AppendInt(buf, int64(bScale), 10)
		buf = append(buf, `"/>`...)
		buf = chartAppendBoolTag(buf, "c:showNegBubbles", showNeg)
		buf = append(buf, `<c:sizeRepresents val="`...)
		buf = append(buf, sizeRep...)
		buf = append(buf, `"/>`...)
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
	hasLog := kind == "valAx" && ax.LogBase >= 2 && ax.LogBase <= 1000 && !math.IsNaN(ax.LogBase) && !math.IsInf(ax.LogBase, 0)
	if hasLog {
		buf = append(buf, `<c:logBase val="`...)
		buf = chartAppendFloat(buf, ax.LogBase)
		buf = append(buf, `"/>`...)
	}
	if ax.Reverse {
		buf = append(buf, `<c:orientation val="maxMin"/>`...)
	} else {
		buf = append(buf, `<c:orientation val="minMax"/>`...)
	}
	if ax.Max != nil && !math.IsNaN(*ax.Max) && !math.IsInf(*ax.Max, 0) && (!hasLog || *ax.Max > 0) {
		buf = append(buf, `<c:max val="`...)
		buf = chartAppendFloat(buf, *ax.Max)
		buf = append(buf, `"/>`...)
	}
	if ax.Min != nil && !math.IsNaN(*ax.Min) && !math.IsInf(*ax.Min, 0) && (!hasLog || *ax.Min > 0) {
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
	if ax.ShowMajorGridLines != nil {
		showMajorGrid = *ax.ShowMajorGridLines
	}
	if showMajorGrid && !hidden {
		buf = append(buf, `<c:majorGridlines/>`...)
	}
	if ax.ShowMinorGridLines && !hidden {
		buf = append(buf, `<c:minorGridlines/>`...)
	}
	if (strings.TrimSpace(ax.Title) != "" || strings.TrimSpace(ax.TitleFormula) != "" || len(ax.TitleRichText) > 0) && !hidden {
		buf = chartAppendTitleXML(buf, ax.Title, ax.TitleFormula, ax.TitleRichText, nil, ax.TitleStyle)
	}
	if ax.NumberFormat != "" {
		buf = append(buf, `<c:numFmt formatCode="`...)
		buf = appendXMLEscaped(buf, ax.NumberFormat)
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
	tickLbl := strings.TrimSpace(ax.TickLabelPosition)
	if hidden {
		tickLbl = "none"
	} else if tickLbl != "nextTo" && tickLbl != "low" && tickLbl != "high" && tickLbl != "none" {
		tickLbl = "nextTo"
	}
	buf = append(buf, `<c:tickLblPos val="`...)
	buf = append(buf, tickLbl...)
	buf = append(buf, `"/>`...)
	buf = chartAppendSPPrXML(buf, nil, ax.Stroke)
	buf = chartAppendTextPropsXML(buf, "c:txPr", ax.TextStyle)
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
		if mu := strings.TrimSpace(ax.MajorTimeUnit); mu == "days" || mu == "months" || mu == "years" {
			buf = append(buf, `<c:majorTimeUnit val="`...)
			buf = append(buf, mu...)
			buf = append(buf, `"/>`...)
		}
		if ax.MinorUnit != nil && *ax.MinorUnit > 0 && !math.IsNaN(*ax.MinorUnit) && !math.IsInf(*ax.MinorUnit, 0) {
			buf = append(buf, `<c:minorUnit val="`...)
			buf = chartAppendFloat(buf, *ax.MinorUnit)
			buf = append(buf, `"/>`...)
		}
		if mnu := strings.TrimSpace(ax.MinorTimeUnit); mnu == "days" || mnu == "months" || mnu == "years" {
			buf = append(buf, `<c:minorTimeUnit val="`...)
			buf = append(buf, mnu...)
			buf = append(buf, `"/>`...)
		}
	} else {
		cb := strings.TrimSpace(ax.CrossBetween)
		if cb != "midCat" && cb != "between" {
			cb = "between"
		}
		buf = append(buf, `<c:crossBetween val="`...)
		buf = append(buf, cb...)
		buf = append(buf, `"/>`...)
		if ax.MajorUnit != nil && *ax.MajorUnit > 0 && !math.IsNaN(*ax.MajorUnit) && !math.IsInf(*ax.MajorUnit, 0) {
			buf = append(buf, `<c:majorUnit val="`...)
			buf = chartAppendFloat(buf, *ax.MajorUnit)
			buf = append(buf, `"/>`...)
		}
		if ax.MinorUnit != nil && *ax.MinorUnit > 0 && !math.IsNaN(*ax.MinorUnit) && !math.IsInf(*ax.MinorUnit, 0) {
			buf = append(buf, `<c:minorUnit val="`...)
			buf = chartAppendFloat(buf, *ax.MinorUnit)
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

// chartNormalizeExLegendPos 将ChartEx图例位置归一化为MS-ODRAWXML ST_SidePos合法枚举值(l/t/r/b)
// 入参: pos 原始图例位置字符串
// 返回: string 合法ST_SidePos枚举值
func chartNormalizeExLegendPos(pos string) string {
	switch strings.TrimSpace(pos) {
	case "t", "b", "l", "r":
		return strings.TrimSpace(pos)
	case "tr":
		return "r"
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

// chartAxisToPublic 使用指定文档主题将内部chartAxis完整转换为公开ChartAxis模型
// 入参: ax 内部坐标轴指针, theme 文档主题数据
// 返回: ChartAxis 公开坐标轴模型
func chartAxisToPublic(ax *chartAxis, theme *themeData) ChartAxis {
	if ax == nil {
		return ChartAxis{}
	}
	grid := ax.hasMajorGrid
	out := ChartAxis{
		Hidden:             ax.deleted,
		NumberFormat:       ax.numFmt,
		LogBase:            ax.logBase,
		Reverse:            ax.orientation == "maxMin",
		ShowMajorGridLines: &grid,
		ShowMinorGridLines: ax.hasMinorGrid,
		Crosses:            ax.crosses,
		CrossBetween:       ax.crossBetween,
		MajorTickMark:      ax.majorTickMark,
		MinorTickMark:      ax.minorTickMark,
		TickLabelPosition:  ax.tickLblPos,
		DisplayUnits:       ax.dispUnit,
		CustomDisplayUnit:  ax.custDispUnit,
		IsDateAxis:         ax.kind == "dateAx",
		BaseTimeUnit:       ax.baseTimeUnit,
		MajorTimeUnit:      ax.majorTimeUnit,
		MinorTimeUnit:      ax.minorTimeUnit,
		TextStyle:          chartTextStyleToPublic(ax.txPr, theme),
	}
	if ax.hasSP {
		_, out.Stroke = chartDMLSPToPublic(ax.spPr, theme)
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
		out.TitleFormula = ax.title.formula
		out.TitleRichText = chartRichRunsToPublic(ax.title.richRuns, theme)
		out.TitleStyle = chartTextStyleToPublic(ax.title.txPr, theme)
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
	if ax.hasMinorUnit {
		v := ax.minorUnit
		out.MinorUnit = &v
	}
	return out
}

// cxAxisToPublic 使用指定文档主题将内部cxAxis完整转换为公开ChartAxis模型
// 入参: ax 内部ChartEx坐标轴指针, theme 文档主题数据
// 返回: ChartAxis 公开坐标轴模型
func cxAxisToPublic(ax *cxAxis, theme *themeData) ChartAxis {
	if ax == nil {
		return ChartAxis{}
	}
	grid := ax.hasMajorGrid
	out := ChartAxis{
		Title:              ax.title,
		Hidden:             ax.hidden,
		NumberFormat:       ax.numFmt,
		LogBase:            ax.logBase,
		ShowMajorGridLines: &grid,
		ShowMinorGridLines: ax.hasMinorGrid,
		IsDateAxis:         ax.isDate,
		BaseTimeUnit:       ax.baseTimeUnit,
		TextStyle:          chartTextStyleToPublic(ax.txPr, theme),
		TitleStyle:         chartTextStyleToPublic(ax.titleTxPr, theme),
	}
	if ax.hasSP {
		_, out.Stroke = chartDMLSPToPublic(ax.spPr, theme)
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

// chartTextStyleToPublic 将内部chartTextStyle转换为公开ChartTextStyle指针
// 入参: tx 内部文本样式结构, theme 文档主题数据
// 返回: *ChartTextStyle 公开文本样式指针，无有效样式时返回nil
func chartTextStyleToPublic(tx chartTextStyle, theme *themeData) *ChartTextStyle {
	if theme == nil {
		theme = builtinDefaultTheme
	}
	fam := tx.fontFamily
	if fam == "" {
		fam = tx.fontEA
	}
	var col *gfxgo.Color
	if tx.hasColor {
		if c, ok := theme.resolveColor(tx.color, nil, nil); ok {
			col = &c
		}
	}
	if fam == "" && tx.fontSize <= 0 && !tx.bold && !tx.italic && col == nil {
		return nil
	}
	return &ChartTextStyle{
		FontFamily: fam,
		FontSize:   tx.fontSize,
		Bold:       tx.bold,
		Italic:     tx.italic,
		Color:      col,
	}
}

// chartSurfaceToPublic 将内部chartSurface转换为公开ChartSurfaceStyle指针
// 入参: sf 内部三维表面指针, theme 文档主题数据
// 返回: *ChartSurfaceStyle 公开三维表面样式指针
func chartSurfaceToPublic(sf *chartSurface, theme *themeData) *ChartSurfaceStyle {
	if sf == nil {
		return nil
	}
	out := &ChartSurfaceStyle{Thickness: sf.thickness}
	if sf.hasSP {
		out.Fill, out.Stroke = chartDMLSPToPublic(sf.spPr, theme)
	}
	return out
}

// chartDataTableToPublic 将内部chartDataTable转换为公开ChartDataTable指针
// 入参: dt 内部数据表配置指针, theme 文档主题数据
// 返回: *ChartDataTable 公开数据表配置指针
func chartDataTableToPublic(dt *chartDataTable, theme *themeData) *ChartDataTable {
	if dt == nil {
		return nil
	}
	h, v, o, k := dt.showHorzBorder, dt.showVertBorder, dt.showOutline, dt.showKeys
	out := &ChartDataTable{
		ShowHorizontalBorder: &h,
		ShowVerticalBorder:   &v,
		ShowOutline:          &o,
		ShowKeys:             &k,
		TextStyle:            chartTextStyleToPublic(dt.txPr, theme),
	}
	if dt.hasSP {
		out.Fill, out.Stroke = chartDMLSPToPublic(dt.spPr, theme)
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
	return &ChartManualLayout{X: ml.x, Y: ml.y, Width: ml.w, Height: ml.h}
}

// chartView3DToPublic 将内部chartView3D转换为公开ChartView3D指针
// 入参: v3 内部三维视角指针
// 返回: *ChartView3D 公开三维视角指针
func chartView3DToPublic(v3 *chartView3D) *ChartView3D {
	if v3 == nil {
		return nil
	}
	out := &ChartView3D{
		RotationX:     v3.rotX,
		RotationY:     v3.rotY,
		Perspective:   v3.perspective,
		DepthPercent:  v3.depthPercent,
		HeightPercent: v3.hPercent,
	}
	if v3.hasRAngAx {
		ra := v3.rightAngleAx
		out.RightAngleAxes = &ra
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
		Type:            tr.kind,
		Order:           tr.order,
		Period:          tr.period,
		Forward:         tr.forward,
		Backward:        tr.backward,
		DisplayEquation: tr.dispEq,
		DisplayRSquared: tr.dispRSqr,
	}
	if tr.hasIntercept {
		v := tr.intercept
		out.Intercept = &v
	}
	if tr.hasSP {
		_, out.Stroke = chartDMLSPToPublic(tr.spPr, theme)
	}
	if tr.label != nil {
		lbl := &ChartTrendlineLabel{
			NumberFormat: tr.label.numFmt,
		}
		if tr.label.layout.has {
			lbl.ManualLayout = &ChartManualLayout{X: tr.label.layout.x, Y: tr.label.layout.y, Width: tr.label.layout.w, Height: tr.label.layout.h}
		}
		if tr.label.hasSP {
			lbl.Fill, lbl.Stroke = chartDMLSPToPublic(tr.label.spPr, theme)
		}
		if ts := chartTextStyleToPublic(tr.label.txPr, theme); ts != nil {
			lbl.FontFamily = ts.FontFamily
			lbl.FontSize = ts.FontSize
			lbl.Bold = ts.Bold
			lbl.Italic = ts.Italic
			lbl.Color = ts.Color
		}
		out.Label = lbl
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
		Direction:    eb.dir,
		BarType:      eb.barType,
		ValueType:    eb.valType,
		Value:        eb.val,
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

// chartAppendChartLinesXML 写出<c:dropLines>、<c:hiLowLines>或<c:serLines>及可选描边样式
// 入参: buf 目标XML字节缓冲, tag 线条元素标签名, lines 线条配置指针
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendChartLinesXML(buf []byte, tag string, lines *ChartLines) []byte {
	if lines == nil || (!lines.Show && lines.Stroke == nil) {
		return buf
	}
	if lines.Stroke == nil {
		buf = append(buf, '<')
		buf = append(buf, tag...)
		return append(buf, `/>`...)
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
	buf = chartAppendSPPrXML(buf, nil, lines.Stroke)
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// chartRichRunsToPublic 将内部chartRichRun切片转换为公开ChartRichRun切片
// 入参: runs 内部富文本片段切片, theme 文档主题数据
// 返回: []ChartRichRun 公开富文本片段切片
func chartRichRunsToPublic(runs []chartRichRun, theme *themeData) []ChartRichRun {
	if len(runs) == 0 {
		return nil
	}
	out := make([]ChartRichRun, 0, len(runs))
	for _, r := range runs {
		pr := ChartRichRun{Text: r.text}
		if ts := chartTextStyleToPublic(r.style, theme); ts != nil {
			pr.FontFamily = ts.FontFamily
			pr.FontSize = ts.FontSize
			pr.Bold = ts.Bold
			pr.Italic = ts.Italic
			pr.Color = ts.Color
		}
		out = append(out, pr)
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
		ShowLegendKey:   dl.showLegendKey,
		ShowBubbleSize:  dl.showBubbleSize,
		ShowLeaderLines: dl.showLeaderLines,
		Position:        dl.pos,
		NumberFormat:    dl.numFmt,
		Separator:       dl.separator,
		TextStyle:       chartTextStyleToPublic(dl.txPr, theme),
	}
	if dl.hasSP {
		out.Fill, out.Stroke = chartDMLSPToPublic(dl.spPr, theme)
	}
	if dl.hasLeaderLineSP {
		_, out.LeaderLineStroke = chartDMLSPToPublic(dl.leaderLineSP, theme)
	}
	if len(dl.points) > 0 {
		keys := make([]int, 0, len(dl.points))
		for k := range dl.points {
			keys = append(keys, k)
		}
		sort.Ints(keys)
		for _, k := range keys {
			it := dl.points[k]
			if it == nil {
				continue
			}
			pt := ChartDataPointLabel{
				Index:        it.idx,
				Delete:       it.deleted,
				Separator:    it.separator,
				Position:     it.pos,
				NumberFormat: it.numFmt,
				Text:         it.customText,
				RichText:     chartRichRunsToPublic(it.richRuns, theme),
				TextStyle:    chartTextStyleToPublic(it.txPr, theme),
				ManualLayout: chartManualLayoutToPublic(it.layout),
			}
			if it.hasShowVal {
				v := it.showVal
				pt.ShowValue = &v
			}
			if it.hasShowCat {
				v := it.showCatName
				pt.ShowCategory = &v
			}
			if it.hasShowSer {
				v := it.showSerName
				pt.ShowSeries = &v
			}
			if it.hasShowPct {
				v := it.showPercent
				pt.ShowPercent = &v
			}
			if it.hasShowKey {
				v := it.showLegendKey
				pt.ShowLegendKey = &v
			}
			if it.hasShowBubble {
				v := it.showBubbleSize
				pt.ShowBubbleSize = &v
			}
			if it.hasSP {
				pt.Fill, pt.Stroke = chartDMLSPToPublic(it.spPr, theme)
			}
			out.Points = append(out.Points, pt)
		}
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
	cp.txPr = mergeChartTextStyle(plotDL.txPr, serDL.txPr)
	return &cp
}

// chartLineEndEqual 比较两个矢量端点箭头配置是否等价
// 入参: a 端点配置A, b 端点配置B
// 返回: bool 是否等价
func chartLineEndEqual(a, b *SceneLineEnd) bool {
	if a == nil || b == nil {
		return a == b
	}
	return *a == *b
}

// chartGradStopsEqual 比较两个渐变色标切片是否等价
// 入参: a 渐变色标切片A, b 渐变色标切片B
// 返回: bool 是否等价
func chartGradStopsEqual(a, b []SceneGradientStop) bool {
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

// chartPaintEqual 比较两个ScenePaint画刷配置是否语义等价
// 入参: a 画刷指针A, b 画刷指针B
// 返回: bool 是否等价
func chartPaintEqual(a, b *ScenePaint) bool {
	if a == nil || b == nil {
		return a == b
	}
	if a.Kind != b.Kind || a.Color != b.Color {
		return false
	}
	var ax, bx ScenePaintExtra
	if a.Extra != nil {
		ax = *a.Extra
	}
	if b.Extra != nil {
		bx = *b.Extra
	}
	rotEq := (ax.RotateWithShape == nil && bx.RotateWithShape == nil) || (ax.RotateWithShape != nil && bx.RotateWithShape != nil && *ax.RotateWithShape == *bx.RotateWithShape)
	homEq := (ax.Homography == nil && bx.Homography == nil) || (ax.Homography != nil && bx.Homography != nil && *ax.Homography == *bx.Homography)
	effEq := (ax.ImageEffects == nil && bx.ImageEffects == nil) || (ax.ImageEffects != nil && bx.ImageEffects != nil && len(ax.ImageEffects.Ops) == len(bx.ImageEffects.Ops))
	return ax.BackgroundColor == bx.BackgroundColor && ax.Start == bx.Start && ax.End == bx.End && ax.StartRadius == bx.StartRadius && ax.Radius == bx.Radius && ax.StartAngle == bx.StartAngle && ax.EndAngle == bx.EndAngle && ax.Spread == bx.Spread && chartGradStopsEqual(ax.Stops, bx.Stops) && ax.Bounds == bx.Bounds && ax.FillToRect == bx.FillToRect && ax.TileRect == bx.TileRect && ax.GradientFlip == bx.GradientFlip && ax.PathType == bx.PathType && ax.Pattern == bx.Pattern && bytes.Equal(ax.ImageData, bx.ImageData) && ax.ImageFormat == bx.ImageFormat && ax.Tile == bx.Tile && ax.TileScaleX == bx.TileScaleX && ax.TileScaleY == bx.TileScaleY && ax.TileOffsetX == bx.TileOffsetX && ax.TileOffsetY == bx.TileOffsetY && ax.TileFlip == bx.TileFlip && ax.TileAlign == bx.TileAlign && ax.Crop == bx.Crop && rotEq && homEq && effEq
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
	if len(norm) == 0 {
		return nil
	}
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

// chartAppendSeriesTrendlinesXML 写出系列的全部趋势线节点
// 入参: buf 目标XML字节缓冲, s 图表系列配置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSeriesTrendlinesXML(buf []byte, s ChartSeries) []byte {
	for i := range s.Trendlines {
		buf = chartAppendTrendlineXML(buf, &s.Trendlines[i])
	}
	return buf
}

// chartAppendSeriesErrorBarsXML 写出系列的全部误差线节点
// 入参: buf 目标XML字节缓冲, s 图表系列配置
// 返回: []byte 追加完成后的XML字节缓冲
func chartAppendSeriesErrorBarsXML(buf []byte, s ChartSeries) []byte {
	for i := range s.ErrorBars {
		buf = chartAppendErrorBarsXML(buf, &s.ErrorBars[i])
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
	var gapW *int
	if src.GapWidth != nil {
		v := *src.GapWidth
		gapW = &v
	}
	switch src.Type {
	case ChartFunnel:
		fbType = ChartBarHorizontal
	case ChartHistogram, ChartPareto:
		fbType = ChartBar
		if gapW == nil {
			v := 1
			gapW = &v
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
		TitleStyle:      src.TitleStyle,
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
		DataTable:       src.DataTable,
		HoleSize:        src.HoleSize,
		FirstSliceAngle: src.FirstSliceAngle,
	}
	if len(src.Series) > 0 {
		fb.Series = make([]ChartSeries, 0, len(src.Series))
		for i, s := range src.Series {
			if src.Type == ChartPareto && i > 0 && !chartSeriesHasExData(s) {
				continue
			}
			s.Type = fbType
			s.SecondaryAxis = false
			if len(s.Categories) == 0 && len(s.CategoryLevels) > 0 {
				s.Categories = chartFlattenCategoryLevels(s.CategoryLevels)
			}
			fb.Series = append(fb.Series, s)
		}
	}
	if len(fb.Series) == 0 {
		fb.Series = []ChartSeries{{Name: src.Title, Type: fbType, Categories: []string{"Item 1"}, Values: []float64{0}}}
	}
	return fb
}

// chartExtractTopExtLst 从c:chartSpace或cx:chartSpace顶层提取原始extLst扩展XML片段并补齐其内部引用但声明在根节点上的命名空间前缀
// 入参: data 图表XML原始字节
// 返回: []byte 顶层extLst原始XML字节切片，未出现时返回nil
func chartExtractTopExtLst(data []byte) []byte {
	if len(data) == 0 {
		return nil
	}
	data = bytes.TrimPrefix(data, []byte{0xEF, 0xBB, 0xBF})
	sc := newXMLScanner(data)
	var rootNS map[string]string
	rootDefaultNS := ""
	rootIsEx := false
	inExt := false
	extStart := -1
	extOpenEnd := -1
	extSelfClose := false
	extEnd := -1
	extDepth := 0
	for sc.next() {
		if !inExt {
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.depth == 1 {
				rootIsEx = strings.Contains(strings.ToLower(sc.namespaceURI()), "chartex") || string(sc.prefix()) == "cx"
				for _, a := range sc.attrs {
					if bytes.Equal(a.name, []byte("xmlns")) {
						rootDefaultNS = decodeXMLText(a.value)
					} else if bytes.HasPrefix(a.name, []byte("xmlns:")) && len(a.name) > 6 {
						if rootNS == nil {
							rootNS = make(map[string]string)
						}
						rootNS[string(a.name[6:])] = decodeXMLText(a.value)
					}
				}
				continue
			}
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.depth == 2 && sc.isLocal("extLst") {
				tagStart := sc.tagStart
				if tagStart < 0 || sc.pos <= tagStart || sc.pos > len(data) {
					continue
				}
				extStart = tagStart
				extOpenEnd = sc.pos
				if sc.kind == xmlSelfClose {
					extSelfClose = true
					extEnd = sc.pos
					break
				}
				inExt = true
				extDepth = 1
			}
			continue
		}
		switch sc.kind {
		case xmlStart:
			extDepth++
		case xmlEnd:
			extDepth--
			if extDepth == 0 && extStart >= 0 && sc.pos > extStart && sc.pos <= len(data) {
				extEnd = sc.pos
				break
			}
		}
		if extEnd >= 0 {
			break
		}
	}
	if extStart < 0 || extEnd <= extStart {
		return nil
	}
	extRaw := data[extStart:extEnd]
	if len(rootNS) == 0 && rootDefaultNS == "" {
		return bytes.Clone(extRaw)
	}
	insertOff := extOpenEnd - extStart - 1
	if extSelfClose {
		insertOff = extOpenEnd - extStart - 2
	}
	if insertOff <= 0 || insertOff > len(extRaw) {
		return bytes.Clone(extRaw)
	}
	missing := make(map[string]string)
	needDefaultNS := false
	var scopeStack []map[string]bool
	var defStack []bool
	isDeclared := func(pfx string, cur map[string]bool) bool {
		if cur[pfx] {
			return true
		}
		for i := len(scopeStack) - 1; i >= 0; i-- {
			if scopeStack[i][pfx] {
				return true
			}
		}
		return false
	}
	hasDefaultDeclared := func(cur bool) bool {
		if cur {
			return true
		}
		for i := len(defStack) - 1; i >= 0; i-- {
			if defStack[i] {
				return true
			}
		}
		return false
	}
	isStandardOuterPrefix := func(pfx, uri string) bool {
		if (pfx == "a" && uri == chartNSDrawing) || (pfx == "r" && uri == chartNSRels) {
			return true
		}
		if rootIsEx {
			return pfx == "cx" && uri == chartExNS
		}
		return pfx == "c" && uri == chartNSChart
	}
	esc := newXMLScanner(extRaw)
	for esc.next() {
		switch esc.kind {
		case xmlStart, xmlSelfClose:
			var curScope map[string]bool
			curDef := false
			for _, a := range esc.attrs {
				if bytes.Equal(a.name, []byte("xmlns")) {
					curDef = true
				} else if bytes.HasPrefix(a.name, []byte("xmlns:")) && len(a.name) > 6 {
					if curScope == nil {
						curScope = make(map[string]bool)
					}
					curScope[string(a.name[6:])] = true
				}
			}
			checkPrefix := func(pfx string) {
				if pfx == "" || pfx == "xml" || pfx == "xmlns" || isDeclared(pfx, curScope) {
					return
				}
				if uri, ok := rootNS[pfx]; ok && !isStandardOuterPrefix(pfx, uri) {
					missing[pfx] = uri
				}
			}
			if pfx := string(esc.prefix()); pfx != "" {
				checkPrefix(pfx)
			} else if rootDefaultNS != "" && !hasDefaultDeclared(curDef) {
				needDefaultNS = true
			}
			for _, a := range esc.attrs {
				if bytes.Equal(a.name, []byte("xmlns")) || bytes.HasPrefix(a.name, []byte("xmlns:")) {
					continue
				}
				if colon := bytes.IndexByte(a.name, ':'); colon > 0 {
					checkPrefix(string(a.name[:colon]))
				}
			}
			if esc.kind == xmlStart {
				scopeStack = append(scopeStack, curScope)
				defStack = append(defStack, curDef)
			}
		case xmlEnd:
			if len(scopeStack) > 0 {
				scopeStack = scopeStack[:len(scopeStack)-1]
				defStack = defStack[:len(defStack)-1]
			}
		}
	}
	if len(missing) == 0 && !needDefaultNS {
		return bytes.Clone(extRaw)
	}
	var nsBuf []byte
	if needDefaultNS {
		nsBuf = append(nsBuf, ` xmlns="`...)
		nsBuf = appendXMLEscaped(nsBuf, rootDefaultNS)
		nsBuf = append(nsBuf, '"')
	}
	if len(missing) > 0 {
		pfxs := make([]string, 0, len(missing))
		for p := range missing {
			pfxs = append(pfxs, p)
		}
		sort.Strings(pfxs)
		for _, p := range pfxs {
			nsBuf = append(nsBuf, ` xmlns:`...)
			nsBuf = append(nsBuf, p...)
			nsBuf = append(nsBuf, `="`...)
			nsBuf = appendXMLEscaped(nsBuf, missing[p])
			nsBuf = append(nsBuf, '"')
		}
	}
	out := make([]byte, 0, len(extRaw)+len(nsBuf))
	out = append(out, extRaw[:insertOff]...)
	out = append(out, nsBuf...)
	out = append(out, extRaw[insertOff:]...)
	return out
}

// chartHashTag 向哈希器写入带长度前缀的字段分隔标记
// 入参: h 目标哈希器, tag 字段标记字节
func chartHashTag(h hash.Hash, tag byte) {
	var b [1]byte
	b[0] = tag
	_, _ = h.Write(b[:])
}

// chartHashStr 向哈希器写入带长度前缀的字符串字节
// 入参: h 目标哈希器, s 待哈希字符串
func chartHashStr(h hash.Hash, s string) {
	var lb [8]byte
	binary.LittleEndian.PutUint64(lb[:], uint64(len(s)))
	_, _ = h.Write(lb[:])
	_, _ = io.WriteString(h, s)
}

// chartHashBytes 向哈希器写入带长度前缀的字节切片
// 入参: h 目标哈希器, b 待哈希字节切片
func chartHashBytes(h hash.Hash, b []byte) {
	var lb [8]byte
	binary.LittleEndian.PutUint64(lb[:], uint64(len(b)))
	_, _ = h.Write(lb[:])
	_, _ = h.Write(b)
}

// chartHashInt 向哈希器写入64位有符号整数
// 入参: h 目标哈希器, v 待哈希整数值
func chartHashInt(h hash.Hash, v int) {
	var b [8]byte
	binary.LittleEndian.PutUint64(b[:], uint64(int64(v)))
	_, _ = h.Write(b[:])
}

// chartHashFloat 向哈希器写入规范化IEEE-754双精度浮点位模式
// 入参: h 目标哈希器, v 待哈希浮点值
func chartHashFloat(h hash.Hash, v float64) {
	var bits uint64
	switch {
	case math.IsNaN(v):
		bits = 0x7FF8000000000001
	case v == 0:
		bits = 0
	default:
		bits = math.Float64bits(v)
	}
	var b [8]byte
	binary.LittleEndian.PutUint64(b[:], bits)
	_, _ = h.Write(b[:])
}

// chartHashBool 向哈希器写入单个布尔字节
// 入参: h 目标哈希器, v 布尔值
func chartHashBool(h hash.Hash, v bool) {
	if v {
		chartHashTag(h, 1)
		return
	}
	chartHashTag(h, 0)
}

// chartHashBoolPtr 向哈希器写入可选布尔指针
// 入参: h 目标哈希器, p 可选布尔指针
func chartHashBoolPtr(h hash.Hash, p *bool) {
	if p == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashBool(h, *p)
}

// chartHashIntPtr 向哈希器写入可选整数指针
// 入参: h 目标哈希器, p 可选整数指针
func chartHashIntPtr(h hash.Hash, p *int) {
	if p == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashInt(h, *p)
}

// chartHashFloatPtr 向哈希器写入可选浮点指针
// 入参: h 目标哈希器, p 可选浮点指针
func chartHashFloatPtr(h hash.Hash, p *float64) {
	if p == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashFloat(h, *p)
}

// chartHashColor 向哈希器写入RGBA颜色四通道值
// 入参: h 目标哈希器, c 颜色值
func chartHashColor(h hash.Hash, c gfxgo.Color) {
	chartHashFloat(h, float64(c.R))
	chartHashFloat(h, float64(c.G))
	chartHashFloat(h, float64(c.B))
	chartHashFloat(h, float64(c.A))
}

// chartHashColorPtr 向哈希器写入可选颜色指针
// 入参: h 目标哈希器, c 可选颜色指针
func chartHashColorPtr(h hash.Hash, c *gfxgo.Color) {
	if c == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashColor(h, *c)
}

// chartHashPaint 向哈希器写入ScenePaint画刷完整结构
// 入参: h 目标哈希器, p 可选场景画刷指针
func chartHashPaint(h hash.Hash, p *ScenePaint) {
	if p == nil {
		chartHashTag(h, 0)
		return
	}
	var ex ScenePaintExtra
	if p.Extra != nil {
		ex = *p.Extra
	}
	chartHashTag(h, 1)
	chartHashInt(h, int(p.Kind))
	chartHashColor(h, p.Color)
	chartHashColor(h, ex.BackgroundColor)
	chartHashStr(h, ex.Pattern)
	chartHashInt(h, int(ex.Spread))
	chartHashFloat(h, ex.Start.X)
	chartHashFloat(h, ex.Start.Y)
	chartHashFloat(h, ex.End.X)
	chartHashFloat(h, ex.End.Y)
	chartHashFloat(h, ex.StartRadius)
	chartHashFloat(h, ex.Radius)
	chartHashFloat(h, ex.StartAngle)
	chartHashFloat(h, ex.EndAngle)
	chartHashStr(h, ex.PathType)
	chartHashStr(h, ex.GradientFlip)
	chartHashInt(h, len(ex.Stops))
	for _, st := range ex.Stops {
		chartHashFloat(h, st.Offset)
		chartHashColor(h, st.Color)
	}
	chartHashBytes(h, ex.ImageData)
	chartHashStr(h, ex.ImageFormat)
	chartHashBool(h, ex.Tile)
}

// chartHashStroke 向哈希器写入SceneStroke描边完整结构
// 入参: h 目标哈希器, s 可选场景描边指针
func chartHashStroke(h hash.Hash, s *SceneStroke) {
	if s == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashPaint(h, &s.Paint)
	chartHashFloat(h, s.Width)
	chartHashInt(h, int(s.Cap))
	chartHashInt(h, int(s.Join))
	chartHashFloat(h, s.MiterLimit)
	chartHashStr(h, s.align())
	chartHashStr(h, s.compound())
	dash := s.dash()
	chartHashInt(h, len(dash))
	for _, d := range dash {
		chartHashFloat(h, d)
	}
	chartHashFloat(h, s.dashOffset())
	if head := s.headEnd(); head != nil {
		chartHashTag(h, 1)
		chartHashStr(h, head.Type)
		chartHashStr(h, head.Width)
		chartHashStr(h, head.Length)
	} else {
		chartHashTag(h, 0)
	}
	if tail := s.tailEnd(); tail != nil {
		chartHashTag(h, 1)
		chartHashStr(h, tail.Type)
		chartHashStr(h, tail.Width)
		chartHashStr(h, tail.Length)
	} else {
		chartHashTag(h, 0)
	}
}

// chartHashTextStyle 向哈希器写入ChartTextStyle完整字段
// 入参: h 目标哈希器, ts 可选文本样式指针
func chartHashTextStyle(h hash.Hash, ts *ChartTextStyle) {
	if ts == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashStr(h, ts.FontFamily)
	chartHashFloat(h, ts.FontSize)
	chartHashBool(h, ts.Bold)
	chartHashBool(h, ts.Italic)
	chartHashColorPtr(h, ts.Color)
}

// chartHashManualLayout 向哈希器写入ChartManualLayout归一化矩形
// 入参: h 目标哈希器, ml 可选手动布局指针
func chartHashManualLayout(h hash.Hash, ml *ChartManualLayout) {
	if ml == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashFloat(h, ml.X)
	chartHashFloat(h, ml.Y)
	chartHashFloat(h, ml.Width)
	chartHashFloat(h, ml.Height)
}

// chartHashRichRuns 向哈希器写入ChartRichRun富文本切片
// 入参: h 目标哈希器, runs 富文本片段切片
func chartHashRichRuns(h hash.Hash, runs []ChartRichRun) {
	chartHashInt(h, len(runs))
	for _, r := range runs {
		chartHashStr(h, r.Text)
		chartHashStr(h, r.FontFamily)
		chartHashFloat(h, r.FontSize)
		chartHashBool(h, r.Bold)
		chartHashBool(h, r.Italic)
		chartHashColorPtr(h, r.Color)
	}
}

// chartHashLines 向哈希器写入ChartLines配置指针
// 入参: h 目标哈希器, ln 线条配置指针
func chartHashLines(h hash.Hash, ln *ChartLines) {
	if ln == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashBool(h, ln.Show)
	chartHashStroke(h, ln.Stroke)
}

// chartHashAxis 向哈希器写入ChartAxis全部配置字段
// 入参: h 目标哈希器, ax 坐标轴值
func chartHashAxis(h hash.Hash, ax ChartAxis) {
	chartHashStr(h, ax.Title)
	chartHashStr(h, ax.TitleFormula)
	chartHashRichRuns(h, ax.TitleRichText)
	chartHashBool(h, ax.Hidden)
	chartHashFloatPtr(h, ax.Min)
	chartHashFloatPtr(h, ax.Max)
	chartHashFloatPtr(h, ax.MajorUnit)
	chartHashFloatPtr(h, ax.MinorUnit)
	chartHashStr(h, ax.NumberFormat)
	chartHashFloat(h, ax.LogBase)
	chartHashBool(h, ax.Reverse)
	chartHashBoolPtr(h, ax.ShowMajorGridLines)
	chartHashBool(h, ax.ShowMinorGridLines)
	chartHashStr(h, ax.Crosses)
	chartHashFloatPtr(h, ax.CrossesAt)
	chartHashStr(h, ax.CrossBetween)
	chartHashStr(h, ax.MajorTickMark)
	chartHashStr(h, ax.MinorTickMark)
	chartHashStr(h, ax.TickLabelPosition)
	chartHashStr(h, ax.DisplayUnits)
	chartHashFloat(h, ax.CustomDisplayUnit)
	chartHashBoolPtr(h, ax.ShowDisplayUnitsLabel)
	chartHashBool(h, ax.IsDateAxis)
	chartHashStr(h, ax.BaseTimeUnit)
	chartHashStr(h, ax.MajorTimeUnit)
	chartHashStr(h, ax.MinorTimeUnit)
	chartHashStroke(h, ax.Stroke)
	chartHashTextStyle(h, ax.TextStyle)
	chartHashTextStyle(h, ax.TitleStyle)
}

// chartHashDataLabels 向哈希器写入ChartDataLabels全部配置字段
// 入参: h 目标哈希器, dl 可选数据标签指针
func chartHashDataLabels(h hash.Hash, dl *ChartDataLabels) {
	if dl == nil {
		chartHashTag(h, 0)
		return
	}
	chartHashTag(h, 1)
	chartHashBool(h, dl.ShowValue)
	chartHashBool(h, dl.ShowCategory)
	chartHashBool(h, dl.ShowSeries)
	chartHashBool(h, dl.ShowPercent)
	chartHashBool(h, dl.ShowLegendKey)
	chartHashBool(h, dl.ShowBubbleSize)
	chartHashBool(h, dl.ShowLeaderLines)
	chartHashStr(h, dl.Position)
	chartHashStr(h, dl.NumberFormat)
	chartHashStr(h, dl.Separator)
	chartHashPaint(h, dl.Fill)
	chartHashStroke(h, dl.Stroke)
	chartHashStroke(h, dl.LeaderLineStroke)
	chartHashTextStyle(h, dl.TextStyle)
	chartHashInt(h, len(dl.Points))
	for _, pt := range dl.Points {
		chartHashInt(h, pt.Index)
		chartHashBool(h, pt.Delete)
		chartHashBoolPtr(h, pt.ShowValue)
		chartHashBoolPtr(h, pt.ShowCategory)
		chartHashBoolPtr(h, pt.ShowSeries)
		chartHashBoolPtr(h, pt.ShowPercent)
		chartHashBoolPtr(h, pt.ShowLegendKey)
		chartHashBoolPtr(h, pt.ShowBubbleSize)
		chartHashStr(h, pt.Separator)
		chartHashStr(h, pt.Position)
		chartHashStr(h, pt.NumberFormat)
		chartHashStr(h, pt.Text)
		chartHashRichRuns(h, pt.RichText)
		chartHashPaint(h, pt.Fill)
		chartHashStroke(h, pt.Stroke)
		chartHashTextStyle(h, pt.TextStyle)
		chartHashManualLayout(h, pt.ManualLayout)
	}
}

// chartHashTrendline 向哈希器写入单个ChartTrendline配置
// 入参: h 目标哈希器, tr 趋势线配置
func chartHashTrendline(h hash.Hash, tr ChartTrendline) {
	chartHashStr(h, tr.Type)
	chartHashInt(h, tr.Order)
	chartHashInt(h, tr.Period)
	chartHashFloat(h, tr.Forward)
	chartHashFloat(h, tr.Backward)
	chartHashFloatPtr(h, tr.Intercept)
	chartHashBool(h, tr.DisplayEquation)
	chartHashBool(h, tr.DisplayRSquared)
	chartHashStroke(h, tr.Stroke)
	if tr.Label != nil {
		chartHashTag(h, 1)
		chartHashStr(h, tr.Label.NumberFormat)
		chartHashStr(h, tr.Label.FontFamily)
		chartHashFloat(h, tr.Label.FontSize)
		chartHashBool(h, tr.Label.Bold)
		chartHashBool(h, tr.Label.Italic)
		chartHashColorPtr(h, tr.Label.Color)
		chartHashPaint(h, tr.Label.Fill)
		chartHashStroke(h, tr.Label.Stroke)
		chartHashManualLayout(h, tr.Label.ManualLayout)
	} else {
		chartHashTag(h, 0)
	}
}

// chartHashErrorBars 向哈希器写入单个ChartErrorBars配置
// 入参: h 目标哈希器, eb 误差线配置
func chartHashErrorBars(h hash.Hash, eb ChartErrorBars) {
	chartHashStr(h, eb.Direction)
	chartHashStr(h, eb.BarType)
	chartHashStr(h, eb.ValueType)
	chartHashFloat(h, eb.Value)
	chartHashBool(h, eb.NoEndCap)
	chartHashInt(h, len(eb.Plus))
	for _, v := range eb.Plus {
		chartHashFloat(h, v)
	}
	chartHashInt(h, len(eb.Minus))
	for _, v := range eb.Minus {
		chartHashFloat(h, v)
	}
	chartHashStr(h, eb.PlusFormula)
	chartHashStr(h, eb.MinusFormula)
	chartHashStroke(h, eb.Stroke)
}

// chartHashSeriesData 向哈希器写入与内嵌工作簿关联的单个ChartSeries数据字段
// 入参: h 目标哈希器, s 系列结构体
func chartHashSeriesData(h hash.Hash, s ChartSeries) {
	chartHashStr(h, s.Name)
	chartHashStr(h, s.NameFormula)
	chartHashStr(h, string(s.Type))
	chartHashInt(h, len(s.Categories))
	for _, c := range s.Categories {
		chartHashStr(h, c)
	}
	chartHashInt(h, len(s.CategoryLevels))
	for _, lv := range s.CategoryLevels {
		chartHashInt(h, len(lv))
		for _, c := range lv {
			chartHashStr(h, c)
		}
	}
	chartHashStr(h, s.CategoryFormula)
	chartHashInt(h, len(s.Values))
	for _, v := range s.Values {
		chartHashFloat(h, v)
	}
	chartHashStr(h, s.ValueFormula)
	chartHashInt(h, len(s.XValues))
	for _, v := range s.XValues {
		chartHashFloat(h, v)
	}
	chartHashStr(h, s.XFormula)
	chartHashInt(h, len(s.BubbleSizes))
	for _, v := range s.BubbleSizes {
		chartHashFloat(h, v)
	}
	chartHashStr(h, s.BubbleFormula)
	chartHashStr(h, s.DataLabelsRange)
	chartHashInt(h, len(s.CustomDataLabels))
	for _, lb := range s.CustomDataLabels {
		chartHashStr(h, lb)
	}
}

// chartSeriesDataFingerprint 计算图表所有系列数据与Date1904基准的确定性SHA-256指纹，用于检测内嵌工作簿数据漂移
// 入参: c 图表模型指针
// 返回: [32]byte 系列数据指纹摘要
func chartSeriesDataFingerprint(c *Chart) [32]byte {
	h := sha256.New()
	if c == nil {
		return [32]byte{}
	}
	chartHashStr(h, string(c.Type))
	chartHashBool(h, c.IsChartEx)
	chartHashBool(h, c.Date1904)
	chartHashInt(h, len(c.Series))
	for _, s := range c.Series {
		chartHashSeriesData(h, s)
	}
	var out [32]byte
	copy(out[:], h.Sum(nil))
	return out
}

// chartStructFingerprint 计算Chart模型全部公开结构与样式字段（不含RawXML与附属部件字节）的确定性SHA-256指纹
// 入参: c 图表模型指针
// 返回: [32]byte 图表结构指纹摘要
func chartStructFingerprint(c *Chart) [32]byte {
	h := sha256.New()
	if c == nil {
		return [32]byte{}
	}
	chartHashStr(h, string(c.Type))
	chartHashBool(h, c.IsChartEx)
	chartHashBool(h, c.Date1904)
	chartHashStr(h, c.DisplayBlanksAs)
	chartHashBoolPtr(h, c.PlotVisibleOnly)
	chartHashBoolPtr(h, c.RoundedCorners)
	chartHashStr(h, c.Title)
	chartHashStr(h, c.TitleFormula)
	chartHashRichRuns(h, c.TitleRichText)
	chartHashTextStyle(h, c.TitleStyle)
	chartHashStr(h, c.Grouping)
	chartHashInt(h, c.StyleID)
	chartHashStr(h, c.Legend.Position)
	chartHashBool(h, c.Legend.Overlay)
	chartHashManualLayout(h, c.Legend.ManualLayout)
	chartHashPaint(h, c.Legend.Fill)
	chartHashStroke(h, c.Legend.Stroke)
	chartHashTextStyle(h, c.Legend.TextStyle)
	chartHashInt(h, len(c.Legend.Entries))
	for _, ent := range c.Legend.Entries {
		chartHashInt(h, ent.Index)
		chartHashBool(h, ent.Delete)
		chartHashTextStyle(h, ent.TextStyle)
	}
	chartHashAxis(h, c.CategoryAxis)
	chartHashAxis(h, c.ValueAxis)
	if c.SecondaryCategoryAxis != nil {
		chartHashTag(h, 1)
		chartHashAxis(h, *c.SecondaryCategoryAxis)
	} else {
		chartHashTag(h, 0)
	}
	if c.SecondaryValueAxis != nil {
		chartHashTag(h, 1)
		chartHashAxis(h, *c.SecondaryValueAxis)
	} else {
		chartHashTag(h, 0)
	}
	if c.DepthAxis != nil {
		chartHashTag(h, 1)
		chartHashAxis(h, *c.DepthAxis)
	} else {
		chartHashTag(h, 0)
	}
	chartHashDataLabels(h, c.DataLabels)
	if c.DataTable != nil {
		chartHashTag(h, 1)
		chartHashBoolPtr(h, c.DataTable.ShowHorizontalBorder)
		chartHashBoolPtr(h, c.DataTable.ShowVerticalBorder)
		chartHashBoolPtr(h, c.DataTable.ShowOutline)
		chartHashBoolPtr(h, c.DataTable.ShowKeys)
		chartHashPaint(h, c.DataTable.Fill)
		chartHashStroke(h, c.DataTable.Stroke)
		chartHashTextStyle(h, c.DataTable.TextStyle)
	} else {
		chartHashTag(h, 0)
	}
	chartHashBoolPtr(h, c.VaryColors)
	chartHashIntPtr(h, c.GapWidth)
	chartHashIntPtr(h, c.Overlap)
	chartHashStr(h, c.Bar3DShape)
	chartHashInt(h, c.HoleSize)
	chartHashInt(h, c.FirstSliceAngle)
	chartHashStr(h, c.OfPieType)
	chartHashStr(h, c.SplitType)
	chartHashFloat(h, c.SplitPosition)
	chartHashInt(h, len(c.SecondPiePoints))
	for _, idx := range c.SecondPiePoints {
		chartHashInt(h, idx)
	}
	chartHashInt(h, c.SecondPieSize)
	chartHashBool(h, c.Wireframe)
	chartHashLines(h, c.DropLines)
	chartHashLines(h, c.HighLowLines)
	chartHashLines(h, c.SeriesLines)
	chartHashStr(h, c.SizeRepresents)
	chartHashIntPtr(h, c.BubbleScale)
	chartHashBoolPtr(h, c.ShowNegativeBubbles)
	if c.PivotSource != nil {
		chartHashTag(h, 1)
		chartHashStr(h, c.PivotSource.Name)
		chartHashInt(h, c.PivotSource.FormatID)
		chartHashBoolPtr(h, c.PivotSource.ShowFieldButtons)
	} else {
		chartHashTag(h, 0)
	}
	chartHashBytes(h, c.UserShapesXML)
	chartHashPaint(h, c.Background)
	chartHashStroke(h, c.Border)
	chartHashPaint(h, c.PlotBackground)
	chartHashStroke(h, c.PlotBorder)
	if c.View3D != nil {
		chartHashTag(h, 1)
		chartHashInt(h, c.View3D.RotationX)
		chartHashInt(h, c.View3D.RotationY)
		chartHashInt(h, c.View3D.Perspective)
		chartHashInt(h, c.View3D.DepthPercent)
		chartHashInt(h, c.View3D.HeightPercent)
		chartHashBoolPtr(h, c.View3D.RightAngleAxes)
	} else {
		chartHashTag(h, 0)
	}
	for _, sf := range []*ChartSurfaceStyle{c.Floor, c.SideWall, c.BackWall} {
		if sf != nil {
			chartHashTag(h, 1)
			chartHashInt(h, sf.Thickness)
			chartHashPaint(h, sf.Fill)
			chartHashStroke(h, sf.Stroke)
		} else {
			chartHashTag(h, 0)
		}
	}
	if c.UpDownBars != nil {
		chartHashTag(h, 1)
		chartHashInt(h, c.UpDownBars.GapWidth)
		chartHashPaint(h, c.UpDownBars.UpFill)
		chartHashStroke(h, c.UpDownBars.UpStroke)
		chartHashPaint(h, c.UpDownBars.DownFill)
		chartHashStroke(h, c.UpDownBars.DownStroke)
	} else {
		chartHashTag(h, 0)
	}
	chartHashManualLayout(h, c.ManualLayout)
	chartHashManualLayout(h, c.TitleLayout)
	if c.RegionMap != nil {
		chartHashTag(h, 1)
		chartHashStr(h, c.RegionMap.ProjectionType)
		chartHashStr(h, c.RegionMap.ViewedRegionType)
		chartHashStr(h, c.RegionMap.CultureLanguage)
		chartHashStr(h, c.RegionMap.CultureRegion)
		chartHashStr(h, c.RegionMap.ColorMode)
		chartHashColorPtr(h, c.RegionMap.MinColor)
		chartHashColorPtr(h, c.RegionMap.MidColor)
		chartHashColorPtr(h, c.RegionMap.MaxColor)
		chartHashInt(h, len(c.RegionMap.CategoryColors))
		for _, col := range c.RegionMap.CategoryColors {
			chartHashColor(h, col)
		}
		chartHashStr(h, c.RegionMap.GeoCacheXML)
	} else {
		chartHashTag(h, 0)
	}
	chartHashBytes(h, c.RawExtXML)
	chartHashInt(h, len(c.Series))
	for _, s := range c.Series {
		chartHashSeriesData(h, s)
		chartHashStr(h, s.Grouping)
		chartHashBoolPtr(h, s.VaryColors)
		chartHashBool(h, s.SecondaryAxis)
		chartHashBool(h, s.Smooth)
		chartHashBool(h, s.InvertIfNegative)
		chartHashPaint(h, s.InvertFill)
		chartHashStr(h, s.Marker)
		chartHashFloat(h, s.MarkerSize)
		chartHashPaint(h, s.MarkerFill)
		chartHashStroke(h, s.MarkerStroke)
		chartHashInt(h, s.Explosion)
		chartHashPaint(h, s.Fill)
		chartHashStroke(h, s.Stroke)
		chartHashDataLabels(h, s.DataLabels)
		chartHashInt(h, len(s.Trendlines))
		for _, tr := range s.Trendlines {
			chartHashTrendline(h, tr)
		}
		chartHashInt(h, len(s.ErrorBars))
		for _, eb := range s.ErrorBars {
			chartHashErrorBars(h, eb)
		}
		chartHashInt(h, len(s.DataPoints))
		for _, dp := range s.DataPoints {
			chartHashInt(h, dp.Index)
			chartHashInt(h, dp.Explosion)
			chartHashBool(h, dp.InvertIfNegative)
			chartHashPaint(h, dp.InvertFill)
			chartHashStr(h, dp.Marker)
			chartHashFloat(h, dp.MarkerSize)
			chartHashPaint(h, dp.MarkerFill)
			chartHashStroke(h, dp.MarkerStroke)
			chartHashPaint(h, dp.Fill)
			chartHashStroke(h, dp.Stroke)
		}
		chartHashInt(h, len(s.Subtotals))
		for _, sub := range s.Subtotals {
			chartHashInt(h, sub)
		}
		chartHashBoolPtr(h, s.ShowConnectorLines)
		chartHashStroke(h, s.ConnectorStroke)
		chartHashInt(h, s.BinCount)
		chartHashFloat(h, s.BinWidth)
		chartHashFloatPtr(h, s.OverflowBin)
		chartHashFloatPtr(h, s.UnderflowBin)
		chartHashBool(h, s.BinByCategory)
		chartHashStr(h, s.QuartileMethod)
		chartHashBoolPtr(h, s.ShowMeanLine)
		chartHashBoolPtr(h, s.ShowMeanMarker)
		chartHashBoolPtr(h, s.ShowInnerPoints)
		chartHashBoolPtr(h, s.ShowOutliers)
		chartHashStr(h, s.ParentLabelLayout)
	}
	var out [32]byte
	copy(out[:], h.Sum(nil))
	return out
}

// chartRecordOrigFingerprints 记录反序列化图表时的完整结构与系列数据指纹以支持零修改无损透传与数据变更自动重建
// 入参: c 反序列化后的图表模型指针
func chartRecordOrigFingerprints(c *Chart) {
	if c == nil {
		return
	}
	c.origFingerprint = chartStructFingerprint(c)
	c.hasOrigFingerprint = true
	c.origSeriesFingerprint = chartSeriesDataFingerprint(c)
	c.hasOrigSeriesFingerprint = true
}

// cloneChartPtr 深拷贝公开Chart模型及其全部系列、坐标轴、富文本、标签与样式指针
// 入参: src 源图表模型指针
// 返回: *Chart 深拷贝后的图表模型指针
func cloneChartPtr(src *Chart) *Chart {
	if src == nil {
		return nil
	}
	cp := *src
	cloneBool := func(p *bool) *bool {
		if p == nil {
			return nil
		}
		v := *p
		return &v
	}
	cloneInt := func(p *int) *int {
		if p == nil {
			return nil
		}
		v := *p
		return &v
	}
	cloneFloat := func(p *float64) *float64 {
		if p == nil {
			return nil
		}
		v := *p
		return &v
	}
	cloneManualLayout := func(l *ChartManualLayout) *ChartManualLayout {
		if l == nil {
			return nil
		}
		v := *l
		return &v
	}
	cloneTextStyle := func(ts *ChartTextStyle) *ChartTextStyle {
		if ts == nil {
			return nil
		}
		v := *ts
		v.Color = cloneColorPtr(ts.Color)
		return &v
	}
	cloneRichRuns := func(runs []ChartRichRun) []ChartRichRun {
		if len(runs) == 0 {
			return nil
		}
		out := make([]ChartRichRun, len(runs))
		for i, r := range runs {
			r.Color = cloneColorPtr(r.Color)
			out[i] = r
		}
		return out
	}
	cloneLines := func(ln *ChartLines) *ChartLines {
		if ln == nil {
			return nil
		}
		return &ChartLines{Show: ln.Show, Stroke: cloneSceneStrokePtr(ln.Stroke)}
	}
	cloneSurface := func(sf *ChartSurfaceStyle) *ChartSurfaceStyle {
		if sf == nil {
			return nil
		}
		q := *sf
		q.Fill = cloneScenePaintPtr(sf.Fill)
		q.Stroke = cloneSceneStrokePtr(sf.Stroke)
		return &q
	}
	cloneAxis := func(ax ChartAxis) ChartAxis {
		ax.TitleRichText = cloneRichRuns(ax.TitleRichText)
		ax.Min = cloneFloat(ax.Min)
		ax.Max = cloneFloat(ax.Max)
		ax.MajorUnit = cloneFloat(ax.MajorUnit)
		ax.MinorUnit = cloneFloat(ax.MinorUnit)
		ax.ShowMajorGridLines = cloneBool(ax.ShowMajorGridLines)
		ax.CrossesAt = cloneFloat(ax.CrossesAt)
		ax.ShowDisplayUnitsLabel = cloneBool(ax.ShowDisplayUnitsLabel)
		ax.Stroke = cloneSceneStrokePtr(ax.Stroke)
		ax.TextStyle = cloneTextStyle(ax.TextStyle)
		ax.TitleStyle = cloneTextStyle(ax.TitleStyle)
		return ax
	}
	cloneDL := func(dl *ChartDataLabels) *ChartDataLabels {
		if dl == nil {
			return nil
		}
		d := *dl
		d.Fill = cloneScenePaintPtr(dl.Fill)
		d.Stroke = cloneSceneStrokePtr(dl.Stroke)
		d.LeaderLineStroke = cloneSceneStrokePtr(dl.LeaderLineStroke)
		d.TextStyle = cloneTextStyle(dl.TextStyle)
		if len(dl.Points) > 0 {
			pts := make([]ChartDataPointLabel, len(dl.Points))
			for i, pt := range dl.Points {
				pt.ShowValue = cloneBool(pt.ShowValue)
				pt.ShowCategory = cloneBool(pt.ShowCategory)
				pt.ShowSeries = cloneBool(pt.ShowSeries)
				pt.ShowPercent = cloneBool(pt.ShowPercent)
				pt.ShowLegendKey = cloneBool(pt.ShowLegendKey)
				pt.ShowBubbleSize = cloneBool(pt.ShowBubbleSize)
				pt.RichText = cloneRichRuns(pt.RichText)
				pt.Fill = cloneScenePaintPtr(pt.Fill)
				pt.Stroke = cloneSceneStrokePtr(pt.Stroke)
				pt.TextStyle = cloneTextStyle(pt.TextStyle)
				pt.ManualLayout = cloneManualLayout(pt.ManualLayout)
				pts[i] = pt
			}
			d.Points = pts
		}
		return &d
	}
	cloneTrendline := func(tr ChartTrendline) ChartTrendline {
		tr.Intercept = cloneFloat(tr.Intercept)
		tr.Stroke = cloneSceneStrokePtr(tr.Stroke)
		if tr.Label != nil {
			lb := *tr.Label
			lb.Color = cloneColorPtr(tr.Label.Color)
			lb.Fill = cloneScenePaintPtr(tr.Label.Fill)
			lb.Stroke = cloneSceneStrokePtr(tr.Label.Stroke)
			lb.ManualLayout = cloneManualLayout(tr.Label.ManualLayout)
			tr.Label = &lb
		}
		return tr
	}
	cloneErrBars := func(eb ChartErrorBars) ChartErrorBars {
		eb.Plus = append([]float64(nil), eb.Plus...)
		eb.Minus = append([]float64(nil), eb.Minus...)
		eb.Stroke = cloneSceneStrokePtr(eb.Stroke)
		return eb
	}
	cp.PlotVisibleOnly = cloneBool(src.PlotVisibleOnly)
	cp.RoundedCorners = cloneBool(src.RoundedCorners)
	cp.TitleRichText = cloneRichRuns(src.TitleRichText)
	cp.TitleStyle = cloneTextStyle(src.TitleStyle)
	cp.Legend.ManualLayout = cloneManualLayout(src.Legend.ManualLayout)
	cp.Legend.Fill = cloneScenePaintPtr(src.Legend.Fill)
	cp.Legend.Stroke = cloneSceneStrokePtr(src.Legend.Stroke)
	cp.Legend.TextStyle = cloneTextStyle(src.Legend.TextStyle)
	if len(src.Legend.Entries) > 0 {
		cp.Legend.Entries = make([]ChartLegendEntry, len(src.Legend.Entries))
		for i, ent := range src.Legend.Entries {
			ent.TextStyle = cloneTextStyle(ent.TextStyle)
			cp.Legend.Entries[i] = ent
		}
	}
	cp.CategoryAxis = cloneAxis(src.CategoryAxis)
	cp.ValueAxis = cloneAxis(src.ValueAxis)
	if src.SecondaryCategoryAxis != nil {
		sax := cloneAxis(*src.SecondaryCategoryAxis)
		cp.SecondaryCategoryAxis = &sax
	}
	if src.SecondaryValueAxis != nil {
		sax := cloneAxis(*src.SecondaryValueAxis)
		cp.SecondaryValueAxis = &sax
	}
	if src.DepthAxis != nil {
		dax := cloneAxis(*src.DepthAxis)
		cp.DepthAxis = &dax
	}
	cp.DataLabels = cloneDL(src.DataLabels)
	if src.DataTable != nil {
		dt := *src.DataTable
		dt.ShowHorizontalBorder = cloneBool(src.DataTable.ShowHorizontalBorder)
		dt.ShowVerticalBorder = cloneBool(src.DataTable.ShowVerticalBorder)
		dt.ShowOutline = cloneBool(src.DataTable.ShowOutline)
		dt.ShowKeys = cloneBool(src.DataTable.ShowKeys)
		dt.Fill = cloneScenePaintPtr(src.DataTable.Fill)
		dt.Stroke = cloneSceneStrokePtr(src.DataTable.Stroke)
		dt.TextStyle = cloneTextStyle(src.DataTable.TextStyle)
		cp.DataTable = &dt
	}
	cp.VaryColors = cloneBool(src.VaryColors)
	cp.GapWidth = cloneInt(src.GapWidth)
	cp.Overlap = cloneInt(src.Overlap)
	cp.SecondPiePoints = append([]int(nil), src.SecondPiePoints...)
	cp.DropLines = cloneLines(src.DropLines)
	cp.HighLowLines = cloneLines(src.HighLowLines)
	cp.SeriesLines = cloneLines(src.SeriesLines)
	cp.BubbleScale = cloneInt(src.BubbleScale)
	cp.ShowNegativeBubbles = cloneBool(src.ShowNegativeBubbles)
	cp.Background = cloneScenePaintPtr(src.Background)
	cp.Border = cloneSceneStrokePtr(src.Border)
	cp.PlotBackground = cloneScenePaintPtr(src.PlotBackground)
	cp.PlotBorder = cloneSceneStrokePtr(src.PlotBorder)
	if src.View3D != nil {
		v3 := *src.View3D
		v3.RightAngleAxes = cloneBool(src.View3D.RightAngleAxes)
		cp.View3D = &v3
	}
	cp.Floor = cloneSurface(src.Floor)
	cp.SideWall = cloneSurface(src.SideWall)
	cp.BackWall = cloneSurface(src.BackWall)
	if src.UpDownBars != nil {
		ud := *src.UpDownBars
		ud.UpFill = cloneScenePaintPtr(src.UpDownBars.UpFill)
		ud.UpStroke = cloneSceneStrokePtr(src.UpDownBars.UpStroke)
		ud.DownFill = cloneScenePaintPtr(src.UpDownBars.DownFill)
		ud.DownStroke = cloneSceneStrokePtr(src.UpDownBars.DownStroke)
		cp.UpDownBars = &ud
	}
	cp.ManualLayout = cloneManualLayout(src.ManualLayout)
	cp.TitleLayout = cloneManualLayout(src.TitleLayout)
	if src.RegionMap != nil {
		rm := *src.RegionMap
		rm.MinColor = cloneColorPtr(src.RegionMap.MinColor)
		rm.MidColor = cloneColorPtr(src.RegionMap.MidColor)
		rm.MaxColor = cloneColorPtr(src.RegionMap.MaxColor)
		rm.CategoryColors = append([]gfxgo.Color(nil), src.RegionMap.CategoryColors...)
		cp.RegionMap = &rm
	}
	if src.PivotSource != nil {
		ps := *src.PivotSource
		ps.ShowFieldButtons = cloneBool(src.PivotSource.ShowFieldButtons)
		cp.PivotSource = &ps
	}
	cp.UserShapesXML = bytes.Clone(src.UserShapesXML)
	cp.StyleXML = bytes.Clone(src.StyleXML)
	cp.ColorStyleXML = bytes.Clone(src.ColorStyleXML)
	cp.ExternalWorkbook = bytes.Clone(src.ExternalWorkbook)
	cp.EmbedWorkbook = cloneBool(src.EmbedWorkbook)
	cp.RawXML = bytes.Clone(src.RawXML)
	cp.RawExtXML = bytes.Clone(src.RawExtXML)
	if len(src.Series) > 0 {
		cp.Series = make([]ChartSeries, len(src.Series))
		for i, ser := range src.Series {
			ser.VaryColors = cloneBool(ser.VaryColors)
			ser.Categories = append([]string(nil), ser.Categories...)
			if len(ser.CategoryLevels) > 0 {
				lvls := make([][]string, len(ser.CategoryLevels))
				for li, lv := range ser.CategoryLevels {
					lvls[li] = append([]string(nil), lv...)
				}
				ser.CategoryLevels = lvls
			}
			ser.Values = append([]float64(nil), ser.Values...)
			ser.XValues = append([]float64(nil), ser.XValues...)
			ser.BubbleSizes = append([]float64(nil), ser.BubbleSizes...)
			ser.InvertFill = cloneScenePaintPtr(ser.InvertFill)
			ser.MarkerFill = cloneScenePaintPtr(ser.MarkerFill)
			ser.MarkerStroke = cloneSceneStrokePtr(ser.MarkerStroke)
			ser.Fill = cloneScenePaintPtr(ser.Fill)
			ser.Stroke = cloneSceneStrokePtr(ser.Stroke)
			ser.DataLabels = cloneDL(ser.DataLabels)
			ser.CustomDataLabels = append([]string(nil), ser.CustomDataLabels...)
			if len(ser.Trendlines) > 0 {
				trs := make([]ChartTrendline, len(ser.Trendlines))
				for ti, tr := range ser.Trendlines {
					trs[ti] = cloneTrendline(tr)
				}
				ser.Trendlines = trs
			}
			if len(ser.ErrorBars) > 0 {
				ebs := make([]ChartErrorBars, len(ser.ErrorBars))
				for ei, eb := range ser.ErrorBars {
					ebs[ei] = cloneErrBars(eb)
				}
				ser.ErrorBars = ebs
			}
			if len(ser.DataPoints) > 0 {
				dps := make([]ChartDataPoint, len(ser.DataPoints))
				for di, dp := range ser.DataPoints {
					dp.InvertFill = cloneScenePaintPtr(dp.InvertFill)
					dp.MarkerFill = cloneScenePaintPtr(dp.MarkerFill)
					dp.MarkerStroke = cloneSceneStrokePtr(dp.MarkerStroke)
					dp.Fill = cloneScenePaintPtr(dp.Fill)
					dp.Stroke = cloneSceneStrokePtr(dp.Stroke)
					dps[di] = dp
				}
				ser.DataPoints = dps
			}
			ser.Subtotals = append([]int(nil), ser.Subtotals...)
			ser.ShowConnectorLines = cloneBool(ser.ShowConnectorLines)
			ser.ConnectorStroke = cloneSceneStrokePtr(ser.ConnectorStroke)
			ser.OverflowBin = cloneFloat(ser.OverflowBin)
			ser.UnderflowBin = cloneFloat(ser.UnderflowBin)
			ser.ShowMeanLine = cloneBool(ser.ShowMeanLine)
			ser.ShowMeanMarker = cloneBool(ser.ShowMeanMarker)
			ser.ShowInnerPoints = cloneBool(ser.ShowInnerPoints)
			ser.ShowOutliers = cloneBool(ser.ShowOutliers)
			cp.Series[i] = ser
		}
	}
	return &cp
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

// AddSeries 向图表追加单个数据系列并自动失效旧内嵌工作簿以触发写出重建
// 入参: ser 待追加的数据系列
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) AddSeries(ser ChartSeries) *Chart {
	if c == nil {
		return nil
	}
	c.Series = append(c.Series, ser)
	c.ExternalWorkbook = nil
	c.RawXML = nil
	return c
}

// DeleteSeries 按零基索引删除图表数据系列并自动失效旧内嵌工作簿
// 入参: index 待删除系列的零基索引
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) DeleteSeries(index int) *Chart {
	if c == nil || index < 0 || index >= len(c.Series) {
		return c
	}
	c.Series = append(c.Series[:index], c.Series[index+1:]...)
	c.ExternalWorkbook = nil
	c.RawXML = nil
	return c
}

// UpdateSeriesData 更新指定索引系列的分类标签与数值并自动失效旧内嵌工作簿以按最新数据重建
// 入参: index 目标系列零基索引, cats 新分类标签切片（nil表示保持不变）, vals 新数值切片（nil表示保持不变）
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) UpdateSeriesData(index int, cats []string, vals []float64) *Chart {
	if c == nil || index < 0 || index >= len(c.Series) {
		return c
	}
	ser := &c.Series[index]
	oldValLen := len(ser.Values)
	oldCatLen := len(ser.Categories)
	hadExtWB := len(c.ExternalWorkbook) > 0
	isXY := chartSeriesUsesXYColumns(c.Type, ser.Type)
	if cats != nil {
		ser.Categories = append([]string(nil), cats...)
		ser.CategoryLevels = nil
		ser.CategoryFormula = ""
		if ser.XFormula != "" && (hadExtWB || isXY || len(cats) != oldCatLen || (len(ser.XValues) > 0 && len(ser.XValues) != len(cats))) {
			ser.XFormula = ""
		}
		if ser.BubbleFormula != "" && (hadExtWB || len(cats) != oldCatLen || (len(ser.BubbleSizes) > 0 && len(ser.BubbleSizes) != len(cats))) {
			ser.BubbleFormula = ""
		}
		if isXY {
			if len(cats) > 0 {
				parsedX := make([]float64, len(cats))
				allNum := true
				for i, s := range cats {
					v, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
					if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
						allNum = false
						break
					}
					parsedX[i] = v
				}
				if allNum {
					ser.XValues = parsedX
				} else {
					ser.XValues = nil
				}
			} else {
				ser.XValues = nil
			}
			if len(ser.BubbleSizes) > 0 && len(ser.BubbleSizes) != len(cats) {
				ser.BubbleSizes = nil
			}
		}
	}
	if vals != nil {
		ser.Values = append([]float64(nil), vals...)
		ser.ValueFormula = ""
		lenChanged := len(vals) != oldValLen
		if ser.XFormula != "" && (hadExtWB || lenChanged || (len(ser.XValues) > 0 && len(ser.XValues) != len(vals))) {
			ser.XFormula = ""
		}
		if ser.BubbleFormula != "" && (hadExtWB || lenChanged || (len(ser.BubbleSizes) > 0 && len(ser.BubbleSizes) != len(vals))) {
			ser.BubbleFormula = ""
		}
		if len(ser.XValues) > 0 && len(ser.XValues) != len(vals) {
			ser.XValues = nil
		}
		if len(ser.BubbleSizes) > 0 && len(ser.BubbleSizes) != len(vals) {
			ser.BubbleSizes = nil
		}
	}
	c.ExternalWorkbook = nil
	c.RawXML = nil
	return c
}

// SetTitle 设置图表标题文本及可选文本样式
// 入参: title 图表标题文本, style 可选标题文本样式指针
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetTitle(title string, style ...*ChartTextStyle) *Chart {
	if c == nil {
		return nil
	}
	c.Title = title
	c.TitleFormula = ""
	c.TitleRichText = nil
	if len(style) > 0 && style[0] != nil {
		st := *style[0]
		c.TitleStyle = &st
	}
	c.RawXML = nil
	return c
}

// SetLegend 设置图表图例方位及可选叠加显示开关
// 入参: pos 图例方位("t"/"b"/"l"/"r"/"tr"/"none"), overlay 可选叠加标志
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetLegend(pos string, overlay ...bool) *Chart {
	if c == nil {
		return nil
	}
	c.Legend.Position = pos
	if len(overlay) > 0 {
		c.Legend.Overlay = overlay[0]
	}
	c.RawXML = nil
	return c
}

// SetAxis 按轴名称设置分类轴、数值轴、次分类轴、次数值轴或深度轴配置
// 入参: axis 轴名称("category"/"cat"/"x"、"value"/"val"/"y"、"secondaryCategory"/"secCat"、"secondaryValue"/"secVal"、"depth"/"z"), cfg 坐标轴配置
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetAxis(axis string, cfg ChartAxis) *Chart {
	if c == nil {
		return nil
	}
	switch strings.ToLower(strings.TrimSpace(axis)) {
	case "category", "cat", "x":
		c.CategoryAxis = cfg
	case "value", "val", "y":
		c.ValueAxis = cfg
	case "secondarycategory", "seccat", "x2":
		cp := cfg
		c.SecondaryCategoryAxis = &cp
	case "secondaryvalue", "secval", "y2":
		cp := cfg
		c.SecondaryValueAxis = &cp
	case "depth", "ser", "z":
		cp := cfg
		c.DepthAxis = &cp
	}
	c.RawXML = nil
	return c
}

// AddComboSeries 向组合图追加指定子图类型与主次轴归属的数据系列并自动将图表主类型切换为ChartCombo
// 入参: chartType 该系列使用的具体图表类型, ser 数据系列配置, secondaryAxis 可选是否挂载至次坐标轴
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) AddComboSeries(chartType ChartType, ser ChartSeries, secondaryAxis ...bool) *Chart {
	if c == nil {
		return nil
	}
	if c.Type == "" || c.Type != ChartCombo {
		prevType := c.Type
		if prevType != "" && prevType != ChartCombo && !chartIsExType(prevType) {
			for i := range c.Series {
				if c.Series[i].Type == "" {
					c.Series[i].Type = prevType
				}
			}
		}
		c.Type = ChartCombo
	}
	if chartType != "" && chartType != ChartCombo {
		ser.Type = chartType
	}
	if len(secondaryAxis) > 0 {
		ser.SecondaryAxis = secondaryAxis[0]
	}
	c.Series = append(c.Series, ser)
	c.ExternalWorkbook = nil
	c.RawXML = nil
	return c
}

// SetDataLabels 配置图表级全局数据标签样式与显隐选项
// 入参: dl 数据标签配置指针（nil表示清除图表级数据标签）
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetDataLabels(dl *ChartDataLabels) *Chart {
	if c == nil {
		return nil
	}
	if dl == nil {
		c.DataLabels = nil
	} else {
		cp := cloneChartPtr(&Chart{DataLabels: dl}).DataLabels
		c.DataLabels = cp
	}
	c.RawXML = nil
	return c
}

// SetSeriesDataLabels 为指定零基索引系列设置独立数据标签配置
// 入参: seriesIndex 目标系列零基索引, dl 数据标签配置指针（nil表示清除系列覆写）
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetSeriesDataLabels(seriesIndex int, dl *ChartDataLabels) *Chart {
	if c == nil || seriesIndex < 0 || seriesIndex >= len(c.Series) {
		return c
	}
	if dl == nil {
		c.Series[seriesIndex].DataLabels = nil
	} else {
		cp := cloneChartPtr(&Chart{DataLabels: dl}).DataLabels
		c.Series[seriesIndex].DataLabels = cp
	}
	c.RawXML = nil
	return c
}

// AddTrendline 为指定零基索引系列追加一条趋势线拟合配置
// 入参: seriesIndex 目标系列零基索引, tr 趋势线配置
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) AddTrendline(seriesIndex int, tr ChartTrendline) *Chart {
	if c == nil || seriesIndex < 0 || seriesIndex >= len(c.Series) {
		return c
	}
	cp := tr
	if tr.Intercept != nil {
		v := *tr.Intercept
		cp.Intercept = &v
	}
	cp.Stroke = cloneSceneStrokePtr(tr.Stroke)
	if tr.Label != nil {
		lbl := *tr.Label
		if tr.Label.ManualLayout != nil {
			ml := *tr.Label.ManualLayout
			lbl.ManualLayout = &ml
		}
		if tr.Label.Color != nil {
			cl := *tr.Label.Color
			lbl.Color = &cl
		}
		lbl.Fill = cloneScenePaintPtr(tr.Label.Fill)
		lbl.Stroke = cloneSceneStrokePtr(tr.Label.Stroke)
		cp.Label = &lbl
	}
	c.Series[seriesIndex].Trendlines = append(c.Series[seriesIndex].Trendlines, cp)
	c.RawXML = nil
	return c
}

// AddErrorBars 为指定零基索引系列追加一条误差线配置
// 入参: seriesIndex 目标系列零基索引, eb 误差线配置
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) AddErrorBars(seriesIndex int, eb ChartErrorBars) *Chart {
	if c == nil || seriesIndex < 0 || seriesIndex >= len(c.Series) {
		return c
	}
	cp := eb
	cp.Plus = append([]float64(nil), eb.Plus...)
	cp.Minus = append([]float64(nil), eb.Minus...)
	cp.Stroke = cloneSceneStrokePtr(eb.Stroke)
	c.Series[seriesIndex].ErrorBars = append(c.Series[seriesIndex].ErrorBars, cp)
	c.RawXML = nil
	return c
}

// SetDataTable 配置或关闭图表底部数据表显示选项
// 入参: dt 数据表配置指针（nil表示关闭数据表）
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetDataTable(dt *ChartDataTable) *Chart {
	if c == nil {
		return nil
	}
	if dt == nil {
		c.DataTable = nil
	} else {
		cp := cloneChartPtr(&Chart{DataTable: dt}).DataTable
		c.DataTable = cp
	}
	c.RawXML = nil
	return c
}

// SetView3D 配置图表三维视角旋转、仰角与透视参数
// 入参: v3 三维视角配置指针（nil表示清除显式三维视角）
// 返回: *Chart 当前图表指针以便链式调用
func (c *Chart) SetView3D(v3 *ChartView3D) *Chart {
	if c == nil {
		return nil
	}
	if v3 == nil {
		c.View3D = nil
	} else {
		cp := *v3
		if v3.RightAngleAxes != nil {
			b := *v3.RightAngleAxes
			cp.RightAngleAxes = &b
		}
		c.View3D = &cp
	}
	c.RawXML = nil
	return c
}

// PageScene 脱离宿主文档独立将当前Chart模型布局并渲染为标准矢量PageScene场景
// 入参: widthPt 输出场景宽度（单位pt）, heightPt 输出场景高度（单位pt）
// 返回: *PageScene 独立渲染的单页矢量场景, error 参数或尺寸无效错误
func (c *Chart) PageScene(widthPt, heightPt float64) (*PageScene, error) {
	if c == nil {
		return nil, fmt.Errorf("%w: chart", ErrNilArgument)
	}
	if !isFiniteFloat(widthPt) || !isFiniteFloat(heightPt) || widthPt <= 0 || heightPt <= 0 {
		return nil, fmt.Errorf("%w: invalid chart scene size %gx%g", ErrInvalidArgument, widthPt, heightPt)
	}
	data := buildChartSpaceXML(c)
	styleXML, colorXML := chartResolveAuxStyleParts(c, c.isChartEx())
	fonts := newFontCatalogWithOptions(FontOptions{}, nil)
	bounds := gfxgo.RectXYWH(0, 0, widthPt, heightPt)
	elems, err := renderChartXMLWithStylesToSceneElementsChecked(data, styleXML, colorXML, builtinDefaultTheme, nil, fonts, bounds, nil, nil)
	if err != nil {
		return nil, err
	}
	return &PageScene{
		Index:      0,
		Width:      widthPt,
		Height:     heightPt,
		Background: gfxgo.White,
		Elements:   elems,
	}, nil
}
