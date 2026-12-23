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
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/xiaoqidun/gfxgo"
)

// 图表布局与绘制默认基准常量
const (
	chartOuterPadPt       = 8.0
	chartDefaultTitlePt   = 13.0
	chartDefaultAxisPt    = 8.5
	chartDefaultLegendPt  = 8.5
	chartDefaultLabelPt   = 8.0
	chartDefaultGapWidth  = 150.0
	chartDefaultHoleSize  = 50.0
	chartDefaultMarkerPt  = 5.0
	chartDefaultLineWidth = 1.8
	chartDefaultAxisWidth = 0.75
	chartDefaultGridWidth = 0.5
)

// 图表默认主题调色板槽位与自动数据点标记序列
var (
	chartAccentSlots = [6]string{"accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}
	chartAutoMarkers = [9]string{"circle", "square", "diamond", "triangle", "x", "star", "plus", "dash", "dot"}
)

// chartFormulaLookup 定义图表缓存缺失时按公式引用实时拉取分类与数值的回调函数签名
type chartFormulaLookup func(ref string) (cats []string, vals []float64, ok bool)

// chartFontTriple 保存图表文本解析后的拉丁、东亚与复杂脚本三槽字体族名
type chartFontTriple struct {
	latin string
	ea    string
	cs    string
}

// chartLabelPlacer 维护直角坐标系密集数据标签的二维包围盒集合以执行碰撞避让
type chartLabelPlacer struct {
	bounds gfxgo.Rect
	placed []gfxgo.Rect
}

// chartPieOutLabel 保存饼图外部标签两列防碰撞重排所需的待绘制项信息
type chartPieOutLabel struct {
	text       string
	showKey    bool
	keyColor   gfxgo.Color
	edgePt     gfxgo.Point
	kneePt     gfxgo.Point
	anchorY    float64
	height     float64
	width      float64
	rightSide  bool
	showLeader bool
	tx         chartTextStyle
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

// chartTitle 表示图表主标题或坐标轴标题配置
type chartTitle struct {
	text    string
	formula string
	overlay bool
	layout  chartManualLayout
	hasSP   bool
	spPr    dmlShapeProps
	txPr    chartTextStyle
}

// chartLegend 表示图表图例位置、叠加模式与样式属性
type chartLegend struct {
	pos     string
	overlay bool
	layout  chartManualLayout
	hasSP   bool
	spPr    dmlShapeProps
	txPr    chartTextStyle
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
	rotX         int
	rotY         int
	perspective  int
	depthPercent int
	hPercent     int
	rightAngleAx bool
	hasRAngAx    bool
}

// chartDataLabelItem 表示单个数据点的数据标签覆写配置
type chartDataLabelItem struct {
	idx           int
	deleted       bool
	hasShowVal    bool
	showVal       bool
	hasShowCat    bool
	showCatName   bool
	hasShowSer    bool
	showSerName   bool
	hasShowPct    bool
	showPercent   bool
	hasShowKey    bool
	showLegendKey bool
	separator     string
	pos           string
	numFmt        string
	customText    string
	txPr          chartTextStyle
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
	showLeaderLines bool
	hasLeaderLines  bool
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
	idx          int
	hasExplosion bool
	explosion    float64
	hasSP        bool
	spPr         dmlShapeProps
	marker       *chartMarker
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
	plusFormula  string
	minusFormula string
	hasSP        bool
	spPr         dmlShapeProps
}

// chartTrendline 表示系列的趋势线拟合模型与显示选项
type chartTrendline struct {
	kind     string
	order    int
	period   int
	forward  float64
	backward float64
	dispEq   bool
	dispRSqr bool
	hasSP    bool
	spPr     dmlShapeProps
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
	idx              int
	order            int
	name             string
	nameFormula      string
	hasSP            bool
	spPr             dmlShapeProps
	invertIfNegative bool
	hasSmooth        bool
	smooth           bool
	hasExplosion     bool
	explosion        float64
	marker           *chartMarker
	dPts             map[int]*chartDataPoint
	dLbls            *chartDataLabels
	errBars          []chartErrBars
	trendlines       []chartTrendline
	cats             []string
	catLevels        [][]string
	catFormula       string
	catVals          []float64
	catValValid      []bool
	catNumFmt        string
	vals             []float64
	valValid         []bool
	valFormula       string
	valNumFmt        string
	xVals            []float64
	xValid           []bool
	xFormula         string
	bubbleSizes      []float64
	bubbleFormula    string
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
	hasLnClr    bool
	lnColor     dmlColorSpec
	hasFillClr  bool
	fillColor   dmlColorSpec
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
	dataPoint     *chartStyleEntry
	dataPointLine *chartStyleEntry
	dataPointMark *chartStyleEntry
	upBar         *chartStyleEntry
	downBar       *chartStyleEntry
	hiLoLine      *chartStyleEntry
	trendline     *chartStyleEntry
	errorBar      *chartStyleEntry
}

// chartPlot 表示plotArea内的单个图表类型定义及其绑定的系列与坐标轴ID
type chartPlot struct {
	kind          string
	barDir        string
	grouping      string
	scatterStyle  string
	radarStyle    string
	ofPieType     string
	splitPos      float64
	secondPieSize float64
	wireframe     bool
	bandFmts      []chartBandFmt
	varyColors    bool
	hasVaryColors bool
	gapWidth      float64
	hasOverlap    bool
	overlap       float64
	firstSliceAng float64
	hasHoleSize   bool
	holeSize      float64
	smooth        bool
	markerDefault bool
	dLbls         *chartDataLabels
	hasHiLow      bool
	hiLowSP       dmlShapeProps
	upDownBars    *chartUpDownBars
	axIDs         []int64
	series        []chartSeries
}

// chartAxis 表示catAx、valAx、dateAx或serAx四类坐标轴完整配置
type chartAxis struct {
	id            int64
	kind          string
	pos           string
	deleted       bool
	orientation   string
	logBase       float64
	hasMin        bool
	min           float64
	hasMax        bool
	max           float64
	hasMajorUnit  bool
	majorUnit     float64
	hasMinorUnit  bool
	minorUnit     float64
	baseTimeUnit  string
	majorTimeUnit string
	crossAx       int64
	crosses       string
	hasCrossesAt  bool
	crossesAt     float64
	numFmt        string
	majorTickMark string
	minorTickMark string
	tickLblPos    string
	tickLblSkip   int
	tickMarkSkip  int
	hasMajorGrid  bool
	majorGridSP   dmlShapeProps
	hasMinorGrid  bool
	minorGridSP   dmlShapeProps
	hasSP         bool
	spPr          dmlShapeProps
	txPr          chartTextStyle
	title         *chartTitle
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
	hasSP            bool
	spPr             dmlShapeProps
	txPr             chartTextStyle
	autoTitleDeleted bool
	hasAutoTitleDel  bool
	title            *chartTitle
	view3D           *chartView3D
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
}

// chartAxisScale 保存单个坐标轴完成自动刻度求解后的数值区间与刻度序列
type chartAxisScale struct {
	min          float64
	max          float64
	minorStep    float64
	logBase      float64
	reversed     bool
	ticks        []float64
	isCategory   bool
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
}

// cxDataTable 表示Office 2016+扩展图表cx:chartData中的单个数据表
type cxDataTable struct {
	id         string
	catFormula string
	cats       []string
	catLevels  [][]string
	valFormula string
	vals       []float64
	valValid   []bool
}

// cxAxis 表示Office 2016+扩展图表cx:plotArea内的坐标轴配置
type cxAxis struct {
	isVal        bool
	hidden       bool
	title        string
	hasMin       bool
	min          float64
	hasMax       bool
	max          float64
	hasMajorUnit bool
	majorUnit    float64
	numFmt       string
	hasMajorGrid bool
	hasMinorGrid bool
}

// cxSeries 表示Office 2016+扩展图表cx:plotAreaRegion中的单个系列定义
type cxSeries struct {
	layoutID       string
	dataID         string
	name           string
	hasSP          bool
	spPr           dmlShapeProps
	subtotals      map[int]bool
	hasDataLabels  bool
	dataLabelPos   string
	showVal        bool
	showCat        bool
	showSer        bool
	binCount       int
	binWidth       float64
	quartileMethod string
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
	catAxis    *cxAxis
	valAxis    *cxAxis
	style      *chartStyle
	colorStyle *chartColorStyle
}

// chartPoint2D 表示趋势线拟合与散点计算使用的二维数据点
type chartPoint2D struct {
	x float64
	y float64
}

// renderChartPartToSceneElements 读取OPC容器中的图表部件并渲染为统一场景元素序列
// 入参: pkg OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 公式回退查询回调
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartPartToSceneElements(pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup) []SceneElement {
	if pkg == nil || chartPart == "" {
		return nil
	}
	data, err := pkg.readPart(chartPart)
	if err != nil || len(data) == 0 {
		return nil
	}
	return renderChartXMLToSceneElements(data, pkg, chartPart, theme, clrMap, fonts, bounds, lookup)
}

// renderChartXMLToSceneElements 从原始Chart或ChartEx XML字节渲染统一场景元素序列并在存在OPC包时自动加载关联chartStyle与chartColorStyle部件
// 入参: data 图表XML原始字节, pkg OPC文档包, chartPart 图表部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 公式回退查询回调
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartXMLToSceneElements(data []byte, pkg *opcPackage, chartPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup) []SceneElement {
	var styleXML, colorStyleXML []byte
	if pkg != nil && chartPart != "" {
		if rel, ok := pkg.firstRelByType(chartPart, chartRelTypeStyle); ok {
			if target := pkg.resolveTarget(chartPart, rel.Target); target != "" {
				styleXML, _ = pkg.readPart(target)
			}
		}
		if rel, ok := pkg.firstRelByType(chartPart, chartRelTypeColorStyle); ok {
			if target := pkg.resolveTarget(chartPart, rel.Target); target != "" {
				colorStyleXML, _ = pkg.readPart(target)
			}
		}
	}
	return renderChartXMLWithStylesToSceneElements(data, styleXML, colorStyleXML, theme, clrMap, fonts, bounds, lookup)
}

// renderChartXMLWithStylesToSceneElements 消费原始图表XML及配套chartStyle与chartColorStyle部件并渲染为高保真场景元素序列
// 入参: data 图表XML原始字节, styleXML 图表样式部件XML字节, colorStyleXML 图表配色部件XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lookup 公式回退查询回调
// 返回: []SceneElement 渲染后的场景元素切片
func renderChartXMLWithStylesToSceneElements(data, styleXML, colorStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lookup chartFormulaLookup) []SceneElement {
	if len(data) == 0 || bounds.Width() <= 4 || bounds.Height() <= 4 {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	st := parseChartStyleXML(styleXML)
	cst := parseChartColorStyleXML(colorStyleXML)
	if isChartExXML(data) {
		cx := parseCXChartSpace(data, lookup)
		if cx == nil {
			return nil
		}
		cx.style = st
		cx.colorStyle = cst
		applyChartStyleToCXSpace(cx, st)
		return renderCXChartSpace(cx, th, clrMap, fonts, bounds)
	}
	cs := parseChartSpace(data, lookup)
	if cs == nil {
		return nil
	}
	cs.style = st
	cs.colorStyle = cst
	applyChartStyleToSpace(cs, st)
	return renderChartSpace(cs, th, clrMap, fonts, bounds)
}

// parseChartColorStyleXML 解析Office 2013+ chartColorStyle部件(cs:colorStyle)的颜色循环表与亮度变体链
// 入参: data chartColorStyle部件XML原始字节
// 返回: *chartColorStyle 解析后的图表配色模型，空输入或无效XML返回nil
func parseChartColorStyleXML(data []byte) *chartColorStyle {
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

// parseChartStyleXML 解析Office 2013+ chartStyle部件(cs:chartStyle)中各图表组件的背景、线条、字号与文字配色默认值
// 入参: data chartStyle部件XML原始字节
// 返回: *chartStyle 解析后的图表样式表，空输入或无效XML返回nil
func parseChartStyleXML(data []byte) *chartStyle {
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
						case "dataPoint":
							cs.dataPoint = scanChartStyleEntry(sc)
							continue
						case "dataPointLine":
							cs.dataPointLine = scanChartStyleEntry(sc)
							continue
						case "dataPointMarker":
							cs.dataPointMark = scanChartStyleEntry(sc)
							continue
						case "upBar":
							cs.upBar = scanChartStyleEntry(sc)
							continue
						case "downBar":
							cs.downBar = scanChartStyleEntry(sc)
							continue
						case "hiLoLine":
							cs.hiLoLine = scanChartStyleEntry(sc)
							continue
						case "trendline":
							cs.trendline = scanChartStyleEntry(sc)
							continue
						case "errorBar":
							cs.errorBar = scanChartStyleEntry(sc)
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
				case "lnRef":
					if sc.kind == xmlStart {
						c := scanChildDMLColor(sc)
						if c.Kind != dmlColorNone {
							ent.hasLnClr = true
							ent.lnColor = c
						}
					}
					continue
				case "fillRef":
					if sc.kind == xmlStart {
						c := scanChildDMLColor(sc)
						if c.Kind != dmlColorNone {
							ent.hasFillClr = true
							ent.fillColor = c
						}
					}
					continue
				case "defRPr":
					if sz, ok := parseFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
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

// parseChartSpace 解析标准DrawingML<c:chartSpace>完整结构并执行缺失缓存的公式回退查询
// 入参: data 图表XML原始字节, lookup 公式回退查询回调
// 返回: *chartSpace 解析后的图表空间模型
func parseChartSpace(data []byte, lookup chartFormulaLookup) *chartSpace {
	cs := &chartSpace{
		styleID: 2,
		axes:    make(map[int64]*chartAxis),
	}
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
				scanChartElement(sc, cs)
			}
		}
	}
	resolveChartSpaceLookups(cs, lookup)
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
// 入参: sc XML流式扫描器, cs 目标图表空间模型指针
func scanChartElement(sc *xmlScanner, cs *chartSpace) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "title":
					cs.title = scanChartTitle(sc)
					continue
				case "autoTitleDeleted":
					cs.hasAutoTitleDel = true
					cs.autoTitleDeleted = chartBoolAttr(sc)
				case "view3D":
					cs.view3D = scanChartView3D(sc)
					continue
				case "plotArea":
					if sc.kind == xmlStart {
						scanChartPlotArea(sc, cs)
					}
					continue
				case "legend":
					cs.legend = scanChartLegend(sc)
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
						v3.rotX = int(v)
					}
				case "rotY":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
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

// scanChartTitle 扫描<c:title>内的富文本、字符串引用、手动布局、覆盖标志及图形与文字样式
// 入参: sc XML流式扫描器
// 返回: *chartTitle 解析出的图表标题结构
func scanChartTitle(sc *xmlScanner) *chartTitle {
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
						t.text, t.formula, t.txPr = scanChartTx(sc, t.txPr)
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
// 入参: sc XML流式扫描器, base 基础图表文本样式
// 返回: string 提取出的文本内容, string 关联公式引用, chartTextStyle 合并后的文本样式
func scanChartTx(sc *xmlScanner, base chartTextStyle) (string, string, chartTextStyle) {
	var text, formula string
	st := base
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "rich":
				if sc.kind == xmlStart {
					rt, rst := scanChartRichText(sc)
					if rt != "" {
						text = rt
					}
					st = mergeChartTextStyle(st, rst)
					continue
				}
			case "strRef":
				if sc.kind == xmlStart {
					f, vals := scanChartStrRef(sc)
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
	return text, formula, st
}

// scanChartRichText 扫描<c:rich>内的段落文字以及字体、字号、粗斜体与旋转角度
// 入参: sc XML流式扫描器
// 返回: string 拼接后的多行文本, chartTextStyle 解析出的文本样式
func scanChartRichText(sc *xmlScanner) (string, chartTextStyle) {
	var st chartTextStyle
	var lines []string
	var cur strings.Builder
	inPara := false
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
				inPara = true
				cur.Reset()
			case "defRPr", "rPr":
				var u, sk bool
				applySmartArtRunProps(sc, &st.fontSize, &st.fontFamily, &st.fontEA, &st.fontCS, &st.lang, &st.bold, &st.italic, &u, &sk, &st.hasColor, &st.color)
				continue
			case "t":
				if sc.kind == xmlStart {
					txt := sc.readElementText()
					if inPara {
						cur.WriteString(txt)
					} else {
						lines = append(lines, txt)
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if sc.isLocal("p") && inPara {
				lines = append(lines, cur.String())
				inPara = false
			}
			depth--
		}
	}
	return strings.TrimSpace(strings.Join(lines, "\n")), st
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
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.x = v
					ly.hasX = true
					ly.has = true
				}
			case "y":
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.y = v
					ly.hasY = true
					ly.has = true
				}
			case "w":
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
					ly.w = v
					ly.has = true
				}
			case "h":
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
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
// 入参: sc XML流式扫描器, cs 目标图表空间模型指针
func scanChartPlotArea(sc *xmlScanner, cs *chartSpace) {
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
					ax := scanChartAxis(sc, loc)
					if ax != nil {
						cs.axes[ax.id] = ax
						cs.axisOrder = append(cs.axisOrder, ax.id)
					}
					continue
				case "barChart", "bar3DChart", "lineChart", "line3DChart",
					"areaChart", "area3DChart", "pieChart", "pie3DChart",
					"doughnutChart", "ofPieChart", "scatterChart", "bubbleChart",
					"radarChart", "stockChart", "surfaceChart", "surface3DChart":
					plot := scanChartPlot(sc, loc)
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
// 入参: sc XML流式扫描器, kind 子图表XML标签名
// 返回: chartPlot 解析出的子图表结构
func scanChartPlot(sc *xmlScanner, kind string) chartPlot {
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
				case "splitPos":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						pl.splitPos = v
					}
				case "secondPieSize":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						pl.gapWidth = v
					}
				case "overlap":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						pl.hasOverlap = true
						pl.overlap = v
					}
				case "firstSliceAng":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						pl.firstSliceAng = v
					}
				case "holeSize":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
						pl.hasHoleSize = true
						pl.holeSize = v
					}
				case "smooth":
					pl.smooth = chartBoolAttr(sc)
				case "marker":
					pl.markerDefault = chartBoolAttr(sc)
				case "dLbls":
					pl.dLbls = scanChartDataLabels(sc)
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
					pl.series = append(pl.series, scanChartSeries(sc))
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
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
// 入参: sc XML流式扫描器
// 返回: chartSeries 解析出的数据系列结构
func scanChartSeries(sc *xmlScanner) chartSeries {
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
					}
				case "tx":
					if sc.kind == xmlStart {
						ser.name, ser.nameFormula, _ = scanChartTx(sc, chartTextStyle{})
					}
					continue
				case "spPr":
					ser.hasSP = true
					ser.spPr = scanDMLShapeProps(sc)
					continue
				case "invertIfNegative":
					ser.invertIfNegative = chartBoolAttr(sc)
				case "smooth":
					ser.hasSmooth = true
					ser.smooth = chartBoolAttr(sc)
				case "explosion":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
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
					ser.dLbls = scanChartDataLabels(sc)
					continue
				case "errBars":
					ser.errBars = append(ser.errBars, scanChartErrBars(sc))
					continue
				case "trendline":
					ser.trendlines = append(ser.trendlines, scanChartTrendline(sc))
					continue
				case "cat":
					if sc.kind == xmlStart {
						ser.catFormula, ser.cats, ser.catLevels, ser.catVals, ser.catValValid, ser.catNumFmt = scanChartCategoryData(sc)
					}
					continue
				case "val", "yVal":
					if sc.kind == xmlStart {
						ser.valFormula, ser.vals, ser.valValid, ser.valNumFmt = scanChartNumericDataWithFmt(sc)
					}
					continue
				case "xVal":
					if sc.kind == xmlStart {
						ser.xFormula, ser.xVals, ser.xValid = scanChartNumericData(sc)
					}
					continue
				case "bubbleSize":
					if sc.kind == xmlStart {
						ser.bubbleFormula, ser.bubbleSizes, _ = scanChartNumericData(sc)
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						dp.hasExplosion = true
						dp.explosion = v
					}
				case "spPr":
					dp.hasSP = true
					dp.spPr = scanDMLShapeProps(sc)
					continue
				case "marker":
					dp.marker = scanChartMarker(sc)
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
// 入参: sc XML流式扫描器
// 返回: *chartDataLabels 解析出的数据标签配置
func scanChartDataLabels(sc *xmlScanner) *chartDataLabels {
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
				case "showLeaderLines":
					dl.hasLeaderLines = true
					dl.showLeaderLines = chartBoolAttr(sc)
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
					item := scanChartDataLabelItem(sc)
					if item != nil {
						dl.points[item.idx] = item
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
// 入参: sc XML流式扫描器
// 返回: *chartDataLabelItem 解析出的单点标签覆写结构
func scanChartDataLabelItem(sc *xmlScanner) *chartDataLabelItem {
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
						txt, _, st := scanChartTx(sc, it.txPr)
						it.customText = txt
						it.txPr = st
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
// 入参: sc XML流式扫描器
// 返回: chartErrBars 解析出的误差线配置
func scanChartErrBars(sc *xmlScanner) chartErrBars {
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						eb.val = v
					}
				case "plus":
					if sc.kind == xmlStart {
						eb.plusFormula, eb.plusVals, _ = scanChartNumericData(sc)
					}
					continue
				case "minus":
					if sc.kind == xmlStart {
						eb.minusFormula, eb.minusVals, _ = scanChartNumericData(sc)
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						tr.forward = v
					}
				case "backward":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						tr.backward = v
					}
				case "dispEq":
					tr.dispEq = chartBoolAttr(sc)
				case "dispRSqr":
					tr.dispRSqr = chartBoolAttr(sc)
				case "spPr":
					tr.hasSP = true
					tr.spPr = scanDMLShapeProps(sc)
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

// scanChartCategoryData 扫描<c:cat>中的strRef、multiLvlStrRef、numRef、strLit或numLit分类标签与数值缓存
// 入参: sc XML流式扫描器
// 返回: string 分类单元格公式, []string 分类标签切片, [][]string 多级分类标签层级切片, []float64 数值型分类缓存, []bool 数值有效掩码, string 数字格式代码
func scanChartCategoryData(sc *xmlScanner) (string, []string, [][]string, []float64, []bool, string) {
	var formula string
	var cats []string
	var catLevels [][]string
	var numVals []float64
	var numValid []bool
	var numFmt string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "strRef":
					if sc.kind == xmlStart {
						formula, cats = scanChartStrRef(sc)
					}
					continue
				case "multiLvlStrRef":
					if sc.kind == xmlStart {
						formula, cats, catLevels = scanChartMultiLvlStrRef(sc)
					}
					continue
				case "numRef":
					if sc.kind == xmlStart {
						f, vals, valid, fc := scanChartNumRefWithFmt(sc)
						formula = f
						numVals = vals
						numValid = valid
						numFmt = fc
						cats = make([]string, len(vals))
						for i, v := range vals {
							if i < len(valid) && valid[i] {
								cats[i] = formatChartNumber(v, fc)
							}
						}
					}
					continue
				case "strLit":
					if sc.kind == xmlStart {
						cats = scanChartStrPoints(sc)
					}
					continue
				case "numLit":
					if sc.kind == xmlStart {
						vals, valid, fc := scanChartNumPointsWithFmt(sc)
						numVals = vals
						numValid = valid
						numFmt = fc
						cats = make([]string, len(vals))
						for i, v := range vals {
							if i < len(valid) && valid[i] {
								cats[i] = formatChartNumber(v, fc)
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
	return formula, cats, catLevels, numVals, numValid, numFmt
}

// scanChartNumericData 扫描<c:val>/<c:xVal>/<c:yVal>/<c:bubbleSize>中的numRef或numLit数值数组
// 入参: sc XML流式扫描器
// 返回: string 数值单元格公式, []float64 数值切片, []bool 有效数值掩码
func scanChartNumericData(sc *xmlScanner) (string, []float64, []bool) {
	f, vals, valid, _ := scanChartNumericDataWithFmt(sc)
	return f, vals, valid
}

// scanChartNumericDataWithFmt 扫描数值引用或字面量数组并提取其formatCode数字格式串
// 入参: sc XML流式扫描器
// 返回: string 数值单元格公式, []float64 数值切片, []bool 有效数值掩码, string 数字格式代码
func scanChartNumericDataWithFmt(sc *xmlScanner) (string, []float64, []bool, string) {
	var formula string
	var vals []float64
	var valid []bool
	var numFmt string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "numRef":
					if sc.kind == xmlStart {
						formula, vals, valid, numFmt = scanChartNumRefWithFmt(sc)
					}
					continue
				case "numLit":
					if sc.kind == xmlStart {
						vals, valid, numFmt = scanChartNumPointsWithFmt(sc)
					}
					continue
				case "strRef":
					if sc.kind == xmlStart {
						f, strs := scanChartStrRef(sc)
						formula = f
						vals, valid = chartStringsToFloats(strs)
					}
					continue
				case "strLit":
					if sc.kind == xmlStart {
						strs := scanChartStrPoints(sc)
						vals, valid = chartStringsToFloats(strs)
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
	return formula, vals, valid, numFmt
}

// chartStringsToFloats 尝试将字符串列表逐项转换为浮点数组与有效掩码
// 入参: strs 字符串切片
// 返回: []float64 转换后的浮点切片, []bool 逐项转换成功掩码
func chartStringsToFloats(strs []string) ([]float64, []bool) {
	vals := make([]float64, len(strs))
	valid := make([]bool, len(strs))
	for i, s := range strs {
		if v, err := strconv.ParseFloat(strings.TrimSpace(s), 64); err == nil && !math.IsNaN(v) && !math.IsInf(v, 0) {
			vals[i] = v
			valid[i] = true
		}
	}
	return vals, valid
}

// scanChartStrRef 扫描<c:strRef>内的公式<c:f>与<c:strCache>字符串缓存
// 入参: sc XML流式扫描器
// 返回: string 单元格公式, []string 字符串缓存切片
func scanChartStrRef(sc *xmlScanner) (string, []string) {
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
						out = scanChartStrPoints(sc)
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

// scanChartMultiLvlStrRef 扫描<c:multiLvlStrRef>内的公式与多级分类标签，同时保留各层级原始数组与展平展示标签
// 入参: sc XML流式扫描器
// 返回: string 单元格公式, []string 拼接后的单级分类标签切片, [][]string 保留原始层级的多级分类切片
func scanChartMultiLvlStrRef(sc *xmlScanner) (string, []string, [][]string) {
	var formula string
	var levels [][]string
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
					levels = append(levels, scanChartStrPoints(sc))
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
	maxLen := 0
	for _, lv := range levels {
		if len(lv) > maxLen {
			maxLen = len(lv)
		}
	}
	if maxLen == 0 {
		return formula, nil, nil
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
	return formula, out, normLevels
}

// scanChartNumRefWithFmt 扫描<c:numRef>内的公式、数值缓存及formatCode格式串
// 入参: sc XML流式扫描器
// 返回: string 单元格公式, []float64 浮点数值切片, []bool 有效掩码切片, string 数字格式代码
func scanChartNumRefWithFmt(sc *xmlScanner) (string, []float64, []bool, string) {
	var formula string
	var vals []float64
	var valid []bool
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
						vals, valid, numFmt = scanChartNumPointsWithFmt(sc)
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
	return formula, vals, valid, numFmt
}

// scanChartStrPoints 扫描strCache/strLit/lvl中按idx索引的<c:pt><c:v>字符串数组
// 入参: sc XML流式扫描器
// 返回: []string 按索引对齐的字符串切片
func scanChartStrPoints(sc *xmlScanner) []string {
	var out []string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("ptCount") {
					if cnt, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && cnt > 0 && cnt <= 100000 && int(cnt) > len(out) {
						next := make([]string, int(cnt))
						copy(next, out)
						out = next
					}
				} else if sc.isLocal("pt") {
					idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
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
					if idx >= 0 && idx < 100000 {
						if int(idx) >= len(out) {
							next := make([]string, int(idx)+1)
							copy(next, out)
							out = next
						}
						out[int(idx)] = val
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
	return out
}

// scanChartNumPointsWithFmt 扫描numCache/numLit中的浮点数组、有效掩码与formatCode格式串
// 入参: sc XML流式扫描器
// 返回: []float64 浮点数值切片, []bool 有效掩码切片, string 数字格式代码
func scanChartNumPointsWithFmt(sc *xmlScanner) ([]float64, []bool, string) {
	var vals []float64
	var valid []bool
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
					if cnt, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && cnt > 0 && cnt <= 100000 && int(cnt) > len(vals) {
						nv := make([]float64, int(cnt))
						nm := make([]bool, int(cnt))
						copy(nv, vals)
						copy(nm, valid)
						vals, valid = nv, nm
					}
				} else if sc.isLocal("pt") {
					idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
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
					if idx >= 0 && idx < 100000 {
						if int(idx) >= len(vals) {
							nv := make([]float64, int(idx)+1)
							nm := make([]bool, int(idx)+1)
							copy(nv, vals)
							copy(nm, valid)
							vals, valid = nv, nm
						}
						if fv, err := strconv.ParseFloat(strings.TrimSpace(raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
							vals[int(idx)] = fv
							valid[int(idx)] = true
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
	return vals, valid, numFmt
}

// scanChartAxis 扫描catAx、valAx、dateAx或serAx的刻度、位置、格式、网格线与标题
// 入参: sc XML流式扫描器, kind 坐标轴XML标签名
// 返回: *chartAxis 解析出的坐标轴配置
func scanChartAxis(sc *xmlScanner, kind string) *chartAxis {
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
										if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 2 {
											ax.logBase = v
										}
									case "min":
										if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
											ax.hasMin = true
											ax.min = v
										}
									case "max":
										if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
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
					ax.title = scanChartTitle(sc)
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
				case "crossesAt":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						ax.hasCrossesAt = true
						ax.crossesAt = v
					}
				case "majorUnit":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						ax.hasMajorUnit = true
						ax.majorUnit = v
					}
				case "minorUnit":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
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

// scanChartDataTable 扫描<c:dTable>数据表边框开关、图例键开关与样式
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

// resolveChartSpaceLookups 对缺失数据缓存的公式引用调用lookup实时填充工作簿数据
// 入参: cs 图表空间模型指针, lookup 公式回退查询回调
func resolveChartSpaceLookups(cs *chartSpace, lookup chartFormulaLookup) {
	if cs == nil || lookup == nil {
		return
	}
	if cs.title != nil && cs.title.text == "" && cs.title.formula != "" {
		if cats, vals, ok := lookup(cs.title.formula); ok {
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
				if cats, vals, ok := lookup(ser.nameFormula); ok {
					if len(cats) > 0 && cats[0] != "" {
						ser.name = cats[0]
					} else if len(vals) > 0 {
						ser.name = formatChartNumber(vals[0], "General")
					}
				}
			}
			if len(ser.cats) == 0 && ser.catFormula != "" {
				if cats, vals, ok := lookup(ser.catFormula); ok {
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
			if len(ser.vals) == 0 && ser.valFormula != "" {
				if _, vals, ok := lookup(ser.valFormula); ok && len(vals) > 0 {
					ser.vals = vals
					ser.valValid = make([]bool, len(vals))
					for i, v := range vals {
						ser.valValid[i] = !math.IsNaN(v) && !math.IsInf(v, 0)
					}
				}
			}
			if len(ser.xVals) == 0 && ser.xFormula != "" {
				if _, vals, ok := lookup(ser.xFormula); ok && len(vals) > 0 {
					ser.xVals = vals
					ser.xValid = make([]bool, len(vals))
					for i, v := range vals {
						ser.xValid[i] = !math.IsNaN(v) && !math.IsInf(v, 0)
					}
				}
			}
			if len(ser.bubbleSizes) == 0 && ser.bubbleFormula != "" {
				if _, vals, ok := lookup(ser.bubbleFormula); ok && len(vals) > 0 {
					ser.bubbleSizes = vals
				}
			}
			for ei := range ser.errBars {
				eb := &ser.errBars[ei]
				if len(eb.plusVals) == 0 && eb.plusFormula != "" {
					if _, vals, ok := lookup(eb.plusFormula); ok {
						eb.plusVals = vals
					}
				}
				if len(eb.minusVals) == 0 && eb.minusFormula != "" {
					if _, vals, ok := lookup(eb.minusFormula); ok {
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
		if len(sp.Fill.GradStops) > 0 {
			if c, ok := theme.resolveColor(sp.Fill.GradStops[0].Color, clrMap, nil); ok {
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

// chartLabelPlacerPlace 为密集数据标签寻找无重叠的二维放置坐标并登记其包围盒
// 入参: p 标签放置器指针, x 首选横坐标, y 首选纵坐标, w 标签宽度, h 标签高度, hAlign 首选水平对齐, vAlign 首选垂直对齐
// 返回: float64 最终横坐标, float64 最终纵坐标, string 最终水平对齐, string 最终垂直对齐
func chartLabelPlacerPlace(p *chartLabelPlacer, x, y, w, h float64, hAlign, vAlign string) (float64, float64, string, string) {
	if p == nil || w <= 0 || h <= 0 {
		return x, y, hAlign, vAlign
	}
	hasOverlap := func(r gfxgo.Rect) bool {
		for _, ex := range p.placed {
			if chartRectsOverlap(r, ex) {
				return true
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
		p.placed = append(p.placed, r0)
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
				p.placed = append(p.placed, r)
				return x + c.dx, y + c.dy, c.hAl, c.vAl
			}
			if fallback == nil {
				fallback = c
			}
		}
	}
	if fallback != nil {
		r := chartLabelBBox(x+fallback.dx, y+fallback.dy, w, h, fallback.hAl, fallback.vAl)
		p.placed = append(p.placed, r)
		return x + fallback.dx, y + fallback.dy, fallback.hAl, fallback.vAl
	}
	p.placed = append(p.placed, r0)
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
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     p,
			Fill:     fillPaint,
			FillRule: gfxgo.FillNonZero,
			Stroke:   st,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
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
	if titleText != "" {
		var localStyle chartTextStyle
		overlay := false
		var titleLayout chartManualLayout
		hasTitleSP := false
		var titleSP dmlShapeProps
		if cs.title != nil {
			localStyle = cs.title.txPr
			overlay = cs.title.overlay
			titleLayout = cs.title.layout
			hasTitleSP = cs.title.hasSP
			titleSP = cs.title.spPr
		}
		fam, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, localStyle, chartDefaultTitlePt, true, defTextCol, theme, clrMap)
		if tr, ok := resolveChartManualRect(titleLayout, bounds); ok {
			chartDrawRectBox(tr, 0, hasTitleSP, titleSP, nil, nil, 0, theme, clrMap, &out)
			chartDrawTextAligned(titleText, tr.Center().X, tr.Center().Y, "ctr", "mid", rot, fam, sz, bold, italic, col, fonts, &out)
		} else if titleLayout.has && (titleLayout.hasX || titleLayout.hasY) {
			tx := bounds.Min.X + bounds.Width()*clamp01(titleLayout.x)
			ty := bounds.Min.Y + bounds.Height()*clamp01(titleLayout.y)
			chartDrawTextAligned(titleText, tx, ty, "l", "top", rot, fam, sz, bold, italic, col, fonts, &out)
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
	var entries []chartLegendEntry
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
				entries = append(entries, chartLegendEntry{label: lbl, color: colors[i]})
			}
			return entries
		}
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
				entries = append(entries, chartLegendEntry{label: lbl, color: col})
			}
			return entries
		}
	}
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
			entries = append(entries, chartLegendEntry{label: lbl, color: col, isLine: isLine, markerSymbol: mkSym})
			globalIdx++
		}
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
	widths := make([]float64, len(entries))
	maxItemW := 0.0
	for i, e := range entries {
		w := swatchW + 4.0 + chartMeasureLine(fonts, fam, bold, italic, sz, e.label)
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
				drawChartLegendSwatch(entries[i], rx, ry, swatchW, out)
				chartDrawTextAligned(entries[i].label, rx+swatchW+4.0, ry, "l", "mid", 0, fam, sz, bold, italic, col, fonts, out)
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
			drawChartLegendSwatch(e, rx, ry, swatchW, out)
			chartDrawTextAligned(e.label, rx+swatchW+4.0, ry, "l", "mid", 0, fam, sz, bold, italic, col, fonts, out)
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
	if ax != nil && ax.logBase >= 2 {
		base := ax.logBase
		sc.logBase = base
		lo := dataMin
		if lo <= 0 {
			lo = 1.0
		}
		hi := dataMax
		if hi <= lo {
			hi = lo * base
		}
		if ax.hasMin && ax.min > 0 {
			sc.min = ax.min
		} else {
			sc.min = math.Pow(base, math.Floor(math.Log(lo)/math.Log(base)))
		}
		if ax.hasMax && ax.max > sc.min {
			sc.max = ax.max
		} else {
			eMax := math.Ceil(math.Log(hi) / math.Log(base))
			candMax := math.Pow(base, eMax)
			if candMax <= sc.min {
				candMax = sc.min * base
			}
			sc.max = candMax
		}
		expStep := 1.0
		if ax.hasMajorUnit && ax.majorUnit >= 1 {
			expStep = math.Round(ax.majorUnit)
		}
		for k := 0; k < 64; k++ {
			tv := sc.min * math.Pow(base, float64(k)*expStep)
			if tv > sc.max*(1+1e-9) {
				break
			}
			sc.ticks = append(sc.ticks, tv)
		}
		if len(sc.ticks) < 2 {
			sc.ticks = []float64{sc.min, sc.max}
		}
		return sc
	}
	if math.IsNaN(dataMin) || math.IsInf(dataMin, 0) {
		dataMin = 0
	}
	if math.IsNaN(dataMax) || math.IsInf(dataMax, 0) {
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
			dataMin -= d
			dataMax += d
		}
	}
	if ax != nil && ax.hasMin {
		dataMin = ax.min
	}
	if ax != nil && ax.hasMax {
		dataMax = ax.max
	}
	if dataMax <= dataMin {
		dataMax = dataMin + 1
	}
	span := dataMax - dataMin
	var step float64
	if ax != nil && ax.hasMajorUnit && ax.majorUnit > 0 {
		step = ax.majorUnit
	} else {
		rawStep := span / 5.0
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
	if step <= 1e-12 {
		step = 1
	}
	minVal := math.Floor(dataMin/step+1e-9) * step
	maxVal := math.Ceil(dataMax/step-1e-9) * step
	if ax != nil && ax.hasMin {
		minVal = ax.min
	}
	if ax != nil && ax.hasMax {
		maxVal = ax.max
	}
	if maxVal <= minVal {
		maxVal = minVal + step
	}
	sc.min = minVal
	sc.max = maxVal
	if ax != nil && ax.hasMinorUnit && ax.minorUnit > 0 {
		sc.minorStep = ax.minorUnit
	} else {
		sc.minorStep = step * 0.5
	}
	count := int(math.Floor((maxVal-minVal)/step+1e-7)) + 1
	if count > 40 {
		step = (maxVal - minVal) / 8.0
		count = 9
	}
	for i := 0; i < count; i++ {
		tv := minVal + float64(i)*step
		if math.Abs(tv) < step*1e-9 {
			tv = 0
		}
		if tv <= maxVal+step*1e-6 {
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
	var t float64
	if sc.logBase >= 2 {
		if v <= 0 || sc.min <= 0 || sc.max <= sc.min {
			t = 0
		} else {
			t = (math.Log(v) - math.Log(sc.min)) / (math.Log(sc.max) - math.Log(sc.min))
		}
	} else {
		span := sc.max - sc.min
		if math.Abs(span) <= 1e-12 {
			t = 0
		} else {
			t = (v - sc.min) / span
		}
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

// formatChartNumberWithDate1904 按Excel数字与日期格式代码格式化数值，支持四段格式、1900/1904日期系统、科学计数、百分比与货币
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
	if nf == "" || strings.EqualFold(nf, "general") {
		return chartFormatGeneralNumber(v)
	}
	secs := chartSplitNumFmtSections(nf)
	if len(secs) == 0 {
		return chartFormatGeneralNumber(v)
	}
	var sec string
	val := v
	autoNeg := false
	switch len(secs) {
	case 1:
		sec = secs[0]
		autoNeg = v < 0
	case 2:
		if v < 0 {
			sec = secs[1]
			val = math.Abs(v)
		} else {
			sec = secs[0]
		}
	default:
		if v > 0 {
			sec = secs[0]
		} else if v < 0 {
			sec = secs[1]
			val = math.Abs(v)
		} else {
			sec = secs[2]
			val = 0
		}
	}
	sec = strings.TrimSpace(sec)
	if sec == "" {
		return ""
	}
	cleaned := chartCleanNumFmtSection(sec)
	if strings.EqualFold(strings.TrimSpace(cleaned), "general") {
		if autoNeg && val < 0 {
			return "-" + chartFormatGeneralNumber(math.Abs(val))
		}
		return chartFormatGeneralNumber(val)
	}
	if chartIsDateNumFmt(cleaned) {
		return chartFormatDateTime(val, cleaned, date1904)
	}
	return chartFormatNumericSection(val, autoNeg, cleaned)
}

// chartFormatGeneralNumber 按Excel General规则输出干净整数或无尾部浮点毛刺的小数
// 入参: v 待格式化数值
// 返回: string 常规格式字符串
func chartFormatGeneralNumber(v float64) string {
	if math.Abs(v) < 1e-12 {
		return "0"
	}
	if math.Abs(v-math.Round(v)) < 1e-9 && math.Abs(v) < 1e12 {
		return strconv.FormatInt(int64(math.Round(v)), 10)
	}
	return strconv.FormatFloat(v, 'g', 10, 64)
}

// chartSplitNumFmtSections 按引号和转义外的分号拆分最多4段Excel数字格式
// 入参: nf Excel完整数字格式代码
// 返回: []string 拆分后的格式段切片
func chartSplitNumFmtSections(nf string) []string {
	var out []string
	var cur strings.Builder
	inQuote := false
	escaped := false
	for i := 0; i < len(nf); i++ {
		c := nf[i]
		if escaped {
			cur.WriteByte(c)
			escaped = false
			continue
		}
		if c == '\\' && !inQuote {
			cur.WriteByte(c)
			escaped = true
			continue
		}
		if c == '"' {
			inQuote = !inQuote
			cur.WriteByte(c)
			continue
		}
		if c == ';' && !inQuote {
			out = append(out, cur.String())
			cur.Reset()
			if len(out) == 3 {
				out = append(out, nf[i+1:])
				return out
			}
			continue
		}
		cur.WriteByte(c)
	}
	out = append(out, cur.String())
	return out
}

// chartCleanNumFmtSection 提取区域货币符号并移除颜色、条件、对齐与填充控制标记
// 入参: sec 单个原始数字格式段
// 返回: string 清理后的格式段字符串
func chartCleanNumFmtSection(sec string) string {
	var sb strings.Builder
	inQuote := false
	for i := 0; i < len(sec); i++ {
		c := sec[i]
		if inQuote {
			sb.WriteByte(c)
			if c == '"' {
				inQuote = false
			}
			continue
		}
		if c == '"' {
			inQuote = true
			sb.WriteByte(c)
			continue
		}
		if c == '\\' && i+1 < len(sec) {
			sb.WriteByte(c)
			i++
			sb.WriteByte(sec[i])
			continue
		}
		if (c == '_' || c == '*') && i+1 < len(sec) {
			i++
			continue
		}
		if c == '[' {
			end := strings.IndexByte(sec[i+1:], ']')
			if end >= 0 {
				inner := sec[i+1 : i+1+end]
				low := strings.ToLower(inner)
				if low == "h" || low == "hh" || low == "m" || low == "mm" || low == "s" || low == "ss" {
					sb.WriteByte('[')
					sb.WriteString(inner)
					sb.WriteByte(']')
				} else if strings.HasPrefix(inner, "$") {
					sym := inner[1:]
					if dash := strings.IndexByte(sym, '-'); dash >= 0 {
						sym = sym[:dash]
					}
					if sym != "" {
						sb.WriteByte('"')
						sb.WriteString(sym)
						sb.WriteByte('"')
					}
				}
				i += end + 1
				continue
			}
		}
		sb.WriteByte(c)
	}
	return sb.String()
}

// chartIsDateNumFmt 判断清理后的格式段是否包含日期或时间格式指令
// 入参: cleaned 清理后的格式段字符串
// 返回: bool 是否为日期时间格式
func chartIsDateNumFmt(cleaned string) bool {
	inQuote := false
	hasM := false
	hasNumPlaceholder := false
	for i := 0; i < len(cleaned); i++ {
		c := cleaned[i]
		if inQuote {
			if c == '"' {
				inQuote = false
			}
			continue
		}
		if c == '"' {
			inQuote = true
			continue
		}
		if c == '\\' && i+1 < len(cleaned) {
			i++
			continue
		}
		if c == '[' {
			end := strings.IndexByte(cleaned[i+1:], ']')
			if end >= 0 {
				low := strings.ToLower(cleaned[i+1 : i+1+end])
				if low == "h" || low == "hh" || low == "m" || low == "mm" || low == "s" || low == "ss" {
					return true
				}
				i += end + 1
				continue
			}
		}
		switch c {
		case 'y', 'Y', 'd', 'D', 'h', 'H', 's', 'S':
			return true
		case 'm', 'M':
			hasM = true
		case '0', '#', '?':
			hasNumPlaceholder = true
		case 'a', 'A':
			rest := strings.ToLower(cleaned[i:])
			if strings.HasPrefix(rest, "am/pm") || strings.HasPrefix(rest, "a/p") {
				return true
			}
		}
	}
	return hasM && !hasNumPlaceholder
}

// chartExcelSerialToDateTime 将Excel序列日期数值转换为年月日时分秒及星期并兼容1900历史闰年与1904系统
// 入参: serial Excel日期时间序列号, date1904 是否使用1904日期系统
// 返回: int 年, int 月, int 日, int 时, int 分, int 秒, time.Weekday 星期
func chartExcelSerialToDateTime(serial float64, date1904 bool) (int, int, int, int, int, int, time.Weekday) {
	days := int(math.Floor(serial))
	frac := serial - math.Floor(serial)
	totalSec := int(math.Round(frac * 86400.0))
	if totalSec >= 86400 {
		days += totalSec / 86400
		totalSec %= 86400
	}
	hour := totalSec / 3600
	min := (totalSec % 3600) / 60
	sec := totalSec % 60
	if date1904 {
		dt := time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC).AddDate(0, 0, days)
		return dt.Year(), int(dt.Month()), dt.Day(), hour, min, sec, dt.Weekday()
	}
	if days == 60 {
		return 1900, 2, 29, hour, min, sec, time.Wednesday
	}
	var dt time.Time
	if days < 60 {
		dt = time.Date(1899, 12, 31, 0, 0, 0, 0, time.UTC).AddDate(0, 0, days)
	} else {
		dt = time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC).AddDate(0, 0, days)
	}
	return dt.Year(), int(dt.Month()), dt.Day(), hour, min, sec, dt.Weekday()
}

// chartDateTimeToExcelSerial 将公历年月日转换为Excel日期序列号并支持1904系统切换
// 入参: year 公历年份, month 公历月份, day 公历日, date1904 是否使用1904日期系统
// 返回: float64 对应的Excel日期序列号
func chartDateTimeToExcelSerial(year, month, day int, date1904 bool) float64 {
	if !date1904 && year == 1900 && month == 2 && day == 29 {
		return 60
	}
	t := time.Date(year, time.Month(month), day, 0, 0, 0, 0, time.UTC)
	if date1904 {
		base := time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
		return math.Round(t.Sub(base).Hours() / 24.0)
	}
	base := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	days := math.Round(t.Sub(base).Hours() / 24.0)
	if t.Before(time.Date(1900, 3, 1, 0, 0, 0, 0, time.UTC)) {
		days -= 1
	}
	return days
}

// chartFormatDateTime 词法扫描日期时间格式串并按1900/1904序列号格式化为最终展示字符串
// 入参: serial Excel日期时间序列号, cleaned 清理后的日期格式段, date1904 是否使用1904日期系统
// 返回: string 格式化后的日期时间字符串
func chartFormatDateTime(serial float64, cleaned string, date1904 bool) string {
	type dtTok struct {
		kind     string
		raw      string
		isMinute bool
	}
	var toks []dtTok
	use12Hour := false
	for i := 0; i < len(cleaned); {
		c := cleaned[i]
		if c == '"' {
			end := strings.IndexByte(cleaned[i+1:], '"')
			if end >= 0 {
				toks = append(toks, dtTok{kind: "lit", raw: cleaned[i+1 : i+1+end]})
				i += end + 2
				continue
			}
			toks = append(toks, dtTok{kind: "lit", raw: cleaned[i+1:]})
			break
		}
		if c == '\\' && i+1 < len(cleaned) {
			toks = append(toks, dtTok{kind: "lit", raw: cleaned[i+1 : i+2]})
			i += 2
			continue
		}
		if c == '[' {
			end := strings.IndexByte(cleaned[i+1:], ']')
			if end >= 0 {
				inner := strings.ToLower(cleaned[i+1 : i+1+end])
				toks = append(toks, dtTok{kind: "[" + inner + "]", raw: inner})
				i += end + 2
				continue
			}
		}
		restLow := strings.ToLower(cleaned[i:])
		if strings.HasPrefix(restLow, "am/pm") {
			use12Hour = true
			toks = append(toks, dtTok{kind: "ampm", raw: cleaned[i : i+5]})
			i += 5
			continue
		}
		if strings.HasPrefix(restLow, "a/p") {
			use12Hour = true
			toks = append(toks, dtTok{kind: "ap", raw: cleaned[i : i+3]})
			i += 3
			continue
		}
		lc := c
		if lc >= 'A' && lc <= 'Z' {
			lc += 'a' - 'A'
		}
		if lc == 'y' || lc == 'm' || lc == 'd' || lc == 'h' || lc == 's' {
			j := i + 1
			for j < len(cleaned) {
				nc := cleaned[j]
				if nc >= 'A' && nc <= 'Z' {
					nc += 'a' - 'A'
				}
				if nc != lc {
					break
				}
				j++
			}
			toks = append(toks, dtTok{kind: strings.Repeat(string(lc), j-i), raw: cleaned[i:j]})
			i = j
			continue
		}
		toks = append(toks, dtTok{kind: "lit", raw: cleaned[i : i+1]})
		i++
	}
	for idx := range toks {
		if toks[idx].kind != "m" && toks[idx].kind != "mm" {
			continue
		}
		prevIsHour := false
		for p := idx - 1; p >= 0; p-- {
			if toks[p].kind == "lit" {
				continue
			}
			if toks[p].kind == "h" || toks[p].kind == "hh" || toks[p].kind == "[h]" || toks[p].kind == "[hh]" {
				prevIsHour = true
			}
			break
		}
		nextIsSec := false
		for n := idx + 1; n < len(toks); n++ {
			if toks[n].kind == "lit" {
				continue
			}
			if toks[n].kind == "s" || toks[n].kind == "ss" || toks[n].kind == "[s]" || toks[n].kind == "[ss]" {
				nextIsSec = true
			}
			break
		}
		if prevIsHour || nextIsSec {
			toks[idx].isMinute = true
		}
	}
	year, month, day, hour, min, sec, wd := chartExcelSerialToDateTime(serial, date1904)
	shortMonths := [12]string{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"}
	fullMonths := [12]string{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"}
	shortDays := [7]string{"Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"}
	fullDays := [7]string{"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"}
	dispHour := hour
	if use12Hour {
		dispHour = hour % 12
		if dispHour == 0 {
			dispHour = 12
		}
	}
	totalHours := int(math.Floor(serial*24.0 + 1e-9))
	totalMins := int(math.Floor(serial*1440.0 + 1e-9))
	totalSecs := int(math.Round(serial * 86400.0))
	var sb strings.Builder
	for _, tk := range toks {
		switch tk.kind {
		case "lit":
			sb.WriteString(tk.raw)
		case "yyyy", "yyy":
			sb.WriteString(fmt.Sprintf("%04d", year))
		case "yy", "y":
			sb.WriteString(fmt.Sprintf("%02d", year%100))
		case "m":
			if tk.isMinute {
				sb.WriteString(strconv.Itoa(min))
			} else {
				sb.WriteString(strconv.Itoa(month))
			}
		case "mm":
			if tk.isMinute {
				sb.WriteString(fmt.Sprintf("%02d", min))
			} else {
				sb.WriteString(fmt.Sprintf("%02d", month))
			}
		case "mmm":
			if month >= 1 && month <= 12 {
				sb.WriteString(shortMonths[month-1])
			}
		case "mmmm":
			if month >= 1 && month <= 12 {
				sb.WriteString(fullMonths[month-1])
			}
		case "mmmmm":
			if month >= 1 && month <= 12 {
				sb.WriteByte(fullMonths[month-1][0])
			}
		case "d":
			sb.WriteString(strconv.Itoa(day))
		case "dd":
			sb.WriteString(fmt.Sprintf("%02d", day))
		case "ddd":
			sb.WriteString(shortDays[int(wd)%7])
		case "dddd":
			sb.WriteString(fullDays[int(wd)%7])
		case "h":
			sb.WriteString(strconv.Itoa(dispHour))
		case "hh":
			sb.WriteString(fmt.Sprintf("%02d", dispHour))
		case "[h]":
			sb.WriteString(strconv.Itoa(totalHours))
		case "[hh]":
			sb.WriteString(fmt.Sprintf("%02d", totalHours))
		case "[m]":
			sb.WriteString(strconv.Itoa(totalMins))
		case "[mm]":
			sb.WriteString(fmt.Sprintf("%02d", totalMins))
		case "s":
			sb.WriteString(strconv.Itoa(sec))
		case "ss":
			sb.WriteString(fmt.Sprintf("%02d", sec))
		case "[s]":
			sb.WriteString(strconv.Itoa(totalSecs))
		case "[ss]":
			sb.WriteString(fmt.Sprintf("%02d", totalSecs))
		case "ampm":
			if hour < 12 {
				sb.WriteString(tk.raw[:2])
			} else {
				sb.WriteString(tk.raw[3:5])
			}
		case "ap":
			if hour < 12 {
				sb.WriteString(tk.raw[:1])
			} else {
				sb.WriteString(tk.raw[2:3])
			}
		default:
			if strings.HasPrefix(tk.kind, "y") {
				sb.WriteString(fmt.Sprintf("%04d", year))
			} else if strings.HasPrefix(tk.kind, "d") {
				sb.WriteString(fullDays[int(wd)%7])
			} else {
				sb.WriteString(tk.raw)
			}
		}
	}
	return sb.String()
}

// chartFormatNumericSection 格式化非日期Excel数值格式段（支持千分位、缩放、百分比、科学计数与前后缀字面量）
// 入参: v 待格式化数值, autoNeg 负数时是否自动补前置负号, cleaned 清理后的数值格式段
// 返回: string 格式化后的数值字符串
func chartFormatNumericSection(v float64, autoNeg bool, cleaned string) string {
	type fmtPart struct {
		isPlaceholder bool
		ch            byte
		lit           string
	}
	var parts []fmtPart
	pctCount := 0
	for i := 0; i < len(cleaned); {
		c := cleaned[i]
		if c == '"' {
			end := strings.IndexByte(cleaned[i+1:], '"')
			if end >= 0 {
				parts = append(parts, fmtPart{lit: cleaned[i+1 : i+1+end]})
				i += end + 2
				continue
			}
			parts = append(parts, fmtPart{lit: cleaned[i+1:]})
			break
		}
		if c == '\\' && i+1 < len(cleaned) {
			parts = append(parts, fmtPart{lit: cleaned[i+1 : i+2]})
			i += 2
			continue
		}
		if c == '%' {
			pctCount++
			parts = append(parts, fmtPart{lit: "%"})
			i++
			continue
		}
		if c == '0' || c == '#' || c == '?' || c == '.' || c == ',' {
			parts = append(parts, fmtPart{isPlaceholder: true, ch: c})
			i++
			continue
		}
		if (c == 'E' || c == 'e') && i+1 < len(cleaned) && (cleaned[i+1] == '+' || cleaned[i+1] == '-') {
			parts = append(parts, fmtPart{isPlaceholder: true, ch: c, lit: cleaned[i : i+2]})
			i += 2
			continue
		}
		parts = append(parts, fmtPart{lit: cleaned[i : i+1]})
		i++
	}
	firstNum, lastNum := -1, -1
	hasDigit := false
	for i, p := range parts {
		if p.isPlaceholder && (p.ch == '0' || p.ch == '#' || p.ch == '?') {
			hasDigit = true
		}
		if p.isPlaceholder {
			if firstNum < 0 {
				firstNum = i
			}
			lastNum = i
		}
	}
	if !hasDigit {
		var litSB strings.Builder
		for _, p := range parts {
			if p.isPlaceholder {
				litSB.WriteByte(p.ch)
			} else {
				litSB.WriteString(p.lit)
			}
		}
		return litSB.String()
	}
	var prefixSB, suffixSB strings.Builder
	for i := 0; i < firstNum; i++ {
		prefixSB.WriteString(parts[i].lit)
	}
	for i := lastNum + 1; i < len(parts); i++ {
		suffixSB.WriteString(parts[i].lit)
	}
	core := parts[firstNum : lastNum+1]
	val := v
	for k := 0; k < pctCount; k++ {
		val *= 100.0
	}
	expIdx := -1
	for i, p := range core {
		if p.isPlaceholder && (p.ch == 'E' || p.ch == 'e') && len(p.lit) == 2 {
			expIdx = i
			break
		}
	}
	absVal := math.Abs(val)
	var numStr string
	if expIdx >= 0 {
		mantParts := core[:expIdx]
		expParts := core[expIdx+1:]
		expSym := core[expIdx].lit
		minFrac, maxFrac := 0, 0
		inFrac := false
		for _, p := range mantParts {
			if p.isPlaceholder && p.ch == '.' {
				inFrac = true
				continue
			}
			if inFrac && p.isPlaceholder {
				if p.ch == '0' {
					minFrac++
					maxFrac++
				} else if p.ch == '#' || p.ch == '?' {
					maxFrac++
				}
			}
		}
		expDigits := 0
		for _, p := range expParts {
			if p.isPlaceholder && p.ch == '0' {
				expDigits++
			}
		}
		if expDigits == 0 {
			expDigits = 1
		}
		expVal := 0
		mant := 0.0
		if absVal > 0 {
			expVal = int(math.Floor(math.Log10(absVal)))
			mant = absVal / math.Pow(10, float64(expVal))
			roundedMant := math.Round(mant*math.Pow(10, float64(maxFrac))) / math.Pow(10, float64(maxFrac))
			if roundedMant >= 10.0 {
				mant /= 10.0
				expVal++
			}
		}
		mantStr := chartFormatFixedParts(mant, 1, minFrac, maxFrac, false)
		expSign := ""
		absExp := expVal
		if expVal < 0 {
			expSign = "-"
			absExp = -expVal
		} else if expSym[1] == '+' {
			expSign = "+"
		}
		expNum := strconv.Itoa(absExp)
		for len(expNum) < expDigits {
			expNum = "0" + expNum
		}
		numStr = mantStr + string(expSym[0]) + expSign + expNum
	} else {
		dotIdx := -1
		for i, p := range core {
			if p.isPlaceholder && p.ch == '.' {
				dotIdx = i
				break
			}
		}
		intParts := core
		var fracParts []fmtPart
		if dotIdx >= 0 {
			intParts = core[:dotIdx]
			fracParts = core[dotIdx+1:]
		}
		scaleCommas := 0
		for i := len(intParts) - 1; i >= 0; i-- {
			if intParts[i].isPlaceholder && intParts[i].ch == ',' {
				scaleCommas++
			} else if intParts[i].isPlaceholder {
				break
			}
		}
		for k := 0; k < scaleCommas; k++ {
			absVal /= 1000.0
		}
		useComma := false
		minInt := 0
		for i := 0; i < len(intParts)-scaleCommas; i++ {
			p := intParts[i]
			if !p.isPlaceholder {
				continue
			}
			if p.ch == ',' {
				useComma = true
			} else if p.ch == '0' {
				minInt++
			}
		}
		minFrac, maxFrac := 0, 0
		for _, p := range fracParts {
			if !p.isPlaceholder {
				continue
			}
			if p.ch == '0' {
				minFrac++
				maxFrac++
			} else if p.ch == '#' || p.ch == '?' {
				maxFrac++
			}
		}
		numStr = chartFormatFixedParts(absVal, minInt, minFrac, maxFrac, useComma)
	}
	sign := ""
	if autoNeg && val < 0 {
		sign = "-"
	}
	return sign + prefixSB.String() + numStr + suffixSB.String()
}

// chartFormatFixedParts 按最小整数位、最小/最大小数位与千分位开关格式化非负浮点数
// 入参: absVal 非负浮点数值, minInt 最小整数位数, minFrac 最小小数位数, maxFrac 最大小数位数, useComma 是否启用千分位逗号
// 返回: string 格式化后的数字文本
func chartFormatFixedParts(absVal float64, minInt, minFrac, maxFrac int, useComma bool) string {
	raw := strconv.FormatFloat(absVal, 'f', maxFrac, 64)
	intPart := raw
	fracPart := ""
	if d := strings.IndexByte(raw, '.'); d >= 0 {
		intPart = raw[:d]
		fracPart = raw[d+1:]
	}
	if len(fracPart) > minFrac {
		trimEnd := len(fracPart)
		for trimEnd > minFrac && fracPart[trimEnd-1] == '0' {
			trimEnd--
		}
		fracPart = fracPart[:trimEnd]
	}
	if minInt == 0 && intPart == "0" {
		intPart = ""
	}
	for len(intPart) < minInt {
		intPart = "0" + intPart
	}
	if useComma && len(intPart) > 3 {
		var sb strings.Builder
		n := len(intPart)
		for i := 0; i < n; i++ {
			if i > 0 && (n-i)%3 == 0 {
				sb.WriteByte(',')
			}
			sb.WriteByte(intPart[i])
		}
		intPart = sb.String()
	}
	if fracPart != "" {
		return intPart + "." + fracPart
	}
	return intPart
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

// renderCartesianCharts 完成组合图、双坐标轴、四方位刻度、网格线、数据表与全部直角坐标系图表绘制
// 入参: cs 图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, chartBounds 图表外框矩形, avail 剩余可用区域, out 场景元素输出切片指针
func renderCartesianCharts(cs *chartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, chartBounds, avail gfxgo.Rect, out *[]SceneElement) {
	plotPairs := make([][2]*chartAxis, len(cs.charts))
	axisPlots := make(map[*chartAxis][]*chartPlot)
	var allAxes []*chartAxis
	seenAx := make(map[*chartAxis]bool)
	for i := range cs.charts {
		xAx, yAx := findPlotAxisPair(cs, &cs.charts[i])
		plotPairs[i] = [2]*chartAxis{xAx, yAx}
		axisPlots[xAx] = append(axisPlots[xAx], &cs.charts[i])
		axisPlots[yAx] = append(axisPlots[yAx], &cs.charts[i])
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
		scales[ax] = computeAxisScaleForPlots(ax, axisPlots[ax], cs.date1904)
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
	dTableH := 0.0
	var dtCats []string
	var dtSeries []chartSeries
	var dtColors []gfxgo.Color
	var dtValFmts []string
	if cs.dTable != nil {
		gIdx := 0
		for pi := range cs.charts {
			if len(dtCats) == 0 {
				dtCats = chartPlotCategories(&cs.charts[pi])
			}
			valAx := plotPairs[pi][1]
			if isChartHorizontalBar(&cs.charts[pi]) {
				valAx = plotPairs[pi][0]
			}
			valFmt := ""
			if valAx != nil {
				valFmt = valAx.numFmt
			}
			for si := range cs.charts[pi].series {
				ser := cs.charts[pi].series[si]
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
	for _, ax := range allAxes {
		drawChartAxisGridlines(ax, scales[ax], plotRect, theme, clrMap, out)
	}
	seriesOffset := 0
	type drawPass struct {
		plotIdx      int
		seriesOffset int
		order        int
	}
	var passes []drawPass
	for i := range cs.charts {
		ord := 1
		switch cs.charts[i].kind {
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
		seriesOffset += len(cs.charts[i].series)
	}
	sort.SliceStable(passes, func(i, j int) bool { return passes[i].order < passes[j].order })
	type barGroupKey struct {
		catAx  *chartAxis
		isHBar bool
	}
	barGroupTotals := make(map[barGroupKey]int)
	barGroupPlots := make(map[barGroupKey]int)
	barSlots := make([]chartBarGroupSlot, len(cs.charts))
	for _, ps := range passes {
		pl := &cs.charts[ps.plotIdx]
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
		pl := &cs.charts[ps.plotIdx]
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
	for _, ps := range passes {
		pl := &cs.charts[ps.plotIdx]
		xAx, yAx := plotPairs[ps.plotIdx][0], plotPairs[ps.plotIdx][1]
		xSc, ySc := scales[xAx], scales[yAx]
		switch pl.kind {
		case "barChart", "bar3DChart":
			renderBarPlot(cs, pl, ps.seriesOffset, barSlots[ps.plotIdx], xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		case "areaChart", "area3DChart":
			renderAreaPlot(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		case "lineChart", "line3DChart", "stockChart":
			renderLinePlot(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		case "scatterChart", "bubbleChart":
			renderScatterBubblePlot(cs, pl, ps.seriesOffset, xAx, yAx, xSc, ySc, plotRect, labelPlacer, theme, clrMap, fonts, out)
		}
	}
	for _, ax := range allAxes {
		drawChartAxis(cs, ax, scales, plotRect, theme, clrMap, fonts, out)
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
	if count == 0 && !(ax.hasMin && ax.hasMax) {
		return chartAxisScale{}, false
	}
	if count == 0 {
		dMin, dMax = ax.min, ax.max
	}
	if ax.hasMin {
		dMin = ax.min
	}
	if ax.hasMax {
		dMax = ax.max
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
	switch unit {
	case "years":
		y0, _, _, _, _, _, _ := chartExcelSerialToDateTime(dMin, date1904)
		y1, m1, d1, _, _, _, _ := chartExcelSerialToDateTime(dMax, date1904)
		if !ax.hasMin {
			sc.min = chartDateTimeToExcelSerial(y0, 1, 1, date1904)
		}
		if !ax.hasMax && (m1 > 1 || d1 > 1) {
			y1++
			sc.max = chartDateTimeToExcelSerial(y1, 1, 1, date1904)
		}
		stepY := 1
		if ax.hasMajorUnit && ax.majorUnit >= 1 {
			stepY = int(math.Round(ax.majorUnit))
		} else if y1-y0 > 8 {
			stepY = int(math.Ceil(float64(y1-y0) / 6.0))
		}
		if stepY < 1 {
			stepY = 1
		}
		for y := y0; y <= y1 && len(sc.ticks) < 32; y += stepY {
			sv := chartDateTimeToExcelSerial(y, 1, 1, date1904)
			if sv >= sc.min-1e-6 && sv <= sc.max+1e-6 {
				sc.ticks = append(sc.ticks, sv)
			}
		}
	case "months":
		y0, m0, _, _, _, _, _ := chartExcelSerialToDateTime(dMin, date1904)
		y1, m1, d1, _, _, _, _ := chartExcelSerialToDateTime(dMax, date1904)
		if !ax.hasMin {
			sc.min = chartDateTimeToExcelSerial(y0, m0, 1, date1904)
		}
		endY, endM := y1, m1
		if !ax.hasMax && d1 > 1 {
			endM++
			if endM > 12 {
				endM = 1
				endY++
			}
			sc.max = chartDateTimeToExcelSerial(endY, endM, 1, date1904)
		}
		totalM := (endY-y0)*12 + (endM - m0)
		stepM := 1
		if ax.hasMajorUnit && ax.majorUnit >= 1 {
			stepM = int(math.Round(ax.majorUnit))
		} else {
			for _, cand := range []int{1, 2, 3, 6, 12, 24} {
				if totalM/cand <= 8 {
					stepM = cand
					break
				}
				stepM = cand
			}
		}
		if stepM < 1 {
			stepM = 1
		}
		cy, cm := y0, m0
		for len(sc.ticks) < 32 {
			sv := chartDateTimeToExcelSerial(cy, cm, 1, date1904)
			if sv > sc.max+1e-6 {
				break
			}
			if sv >= sc.min-1e-6 {
				sc.ticks = append(sc.ticks, sv)
			}
			cm += stepM
			for cm > 12 {
				cm -= 12
				cy++
			}
		}
	default:
		stepD := 1.0
		if ax.hasMajorUnit && ax.majorUnit >= 1 {
			stepD = math.Round(ax.majorUnit)
		} else {
			for _, cand := range []float64{1, 2, 5, 7, 10, 14, 15, 30, 60, 90, 180, 365} {
				if spanDays/cand <= 8 {
					stepD = cand
					break
				}
				stepD = cand
			}
		}
		sc.minorStep = math.Max(1, math.Floor(stepD*0.5))
		for tv := sc.min; tv <= sc.max+1e-6 && len(sc.ticks) < 32; tv += stepD {
			sc.ticks = append(sc.ticks, tv)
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
			return clamp01(mapChartAxisNorm(dv, sc))
		}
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
	for _, pl := range plots {
		isXY := pl.kind == "scatterChart" || pl.kind == "bubbleChart"
		isXAxis := ax.pos == "b" || ax.pos == "t"
		if isXY && isXAxis {
			for si := range pl.series {
				ser := &pl.series[si]
				for i, v := range ser.xVals {
					if i < len(ser.xValid) && !ser.xValid[i] {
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
			continue
		}
		if pl.kind == "barChart" || pl.kind == "bar3DChart" || pl.kind == "areaChart" || pl.kind == "area3DChart" {
			includeZero = true
		}
		if pl.grouping == "percentStacked" {
			isPercent = true
			hasNeg := false
			for si := range pl.series {
				for i, v := range pl.series[si].vals {
					if i < len(pl.series[si].valValid) && !pl.series[si].valValid[i] {
						continue
					}
					if v < 0 {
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
			continue
		}
		if pl.grouping == "stacked" {
			nCat := chartPlotCategoryCount(pl)
			for ci := 0; ci < nCat; ci++ {
				posSum, negSum := 0.0, 0.0
				for si := range pl.series {
					ser := &pl.series[si]
					if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
						if ser.vals[ci] >= 0 {
							posSum += ser.vals[ci]
						} else {
							negSum += ser.vals[ci]
						}
					}
				}
				if posSum > dMax {
					dMax = posSum
				}
				if negSum < dMin {
					dMin = negSum
				}
			}
			continue
		}
		for si := range pl.series {
			ser := &pl.series[si]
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
			for _, eb := range ser.errBars {
				if (eb.dir == "y" && !isXAxis) || (eb.dir == "x" && isXAxis) {
					plus, minus := computeChartErrValues(ser, eb)
					for i, v := range ser.vals {
						if i < len(ser.valValid) && !ser.valValid[i] {
							continue
						}
						if i < len(plus) && v+plus[i] > dMax {
							dMax = v + plus[i]
						}
						if i < len(minus) && v-minus[i] < dMin {
							dMin = v - minus[i]
						}
					}
				}
			}
		}
	}
	if math.IsInf(dMin, 1) || math.IsInf(dMax, -1) {
		dMin, dMax = 0, 1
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
	for _, tv := range sc.ticks {
		measureOne(formatChartNumberWithDate1904(tv, fmtCode, sc.date1904))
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
			} else {
				for _, tv := range sc.ticks {
					t := mapChartAxisNorm(tv, sc)
					if t < -1e-6 || t > 1+1e-6 {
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
			} else if sc.minorStep > 0 {
				steps := int(math.Floor((sc.max - sc.min) / sc.minorStep))
				if steps > 100 {
					steps = 100
				}
				for i := 1; i < steps; i++ {
					tv := sc.min + float64(i)*sc.minorStep
					t := mapChartAxisNorm(tv, sc)
					if t <= 0 || t >= 1 {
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
		} else {
			for _, tv := range sc.ticks {
				t := mapChartAxisNorm(tv, sc)
				if t < -1e-6 || t > 1+1e-6 {
					continue
				}
				if isHoriz {
					addTick(plotRect.Min.X+plotRect.Width()*t, ax.majorTickMark, tickLen)
				} else {
					addTick(plotRect.Max.Y-plotRect.Height()*t, ax.majorTickMark, tickLen)
				}
			}
			if ax.minorTickMark != "" && ax.minorTickMark != "none" && sc.logBase >= 2 && sc.min > 0 && sc.max > sc.min {
				base := sc.logBase
				eStart := math.Floor(math.Log(sc.min) / math.Log(base))
				eEnd := math.Ceil(math.Log(sc.max) / math.Log(base))
				subMax := int(math.Round(base))
				for e := eStart; e <= eEnd && e-eStart < 32; e += 1.0 {
					decade := math.Pow(base, e)
					for m := 2; m < subMax && m < 12; m++ {
						t := mapChartAxisNorm(decade*float64(m), sc)
						if t <= 1e-6 || t >= 1-1e-6 {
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
				t := (float64(i) + 0.5) / float64(n)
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
			for _, tv := range sc.ticks {
				t := mapChartAxisNorm(tv, sc)
				if t < -1e-6 || t > 1+1e-6 {
					continue
				}
				lbl := formatChartNumberWithDate1904(tv, fmtCode, sc.date1904)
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

// chartDataLabelText 根据图表级、系列级与单点数据标签设置组装显示文本与前置图例色块标志
// 入参: plotDL 子图级数据标签配置, serDL 系列级数据标签配置, ser 当前系列指针, ptIdx 数据点索引, cat 分类名称, val 数据点数值, pct 数据点占比(0至1), numFmt 回退数字格式代码, date1904 是否使用1904日期系统
// 返回: string 拼装后的标签文本, bool 是否显示前置图例色块, string 标签位置枚举, chartTextStyle 合并后的标签文本样式
func chartDataLabelText(plotDL, serDL *chartDataLabels, ser *chartSeries, ptIdx int, cat string, val, pct float64, numFmt string, date1904 bool) (string, bool, string, chartTextStyle) {
	if plotDL == nil && serDL == nil {
		return "", false, "", chartTextStyle{}
	}
	var showVal, showCat, showSer, showPct, showKey, deleted bool
	var sep, pos, nf, custom string
	var tx chartTextStyle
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
	if deleted {
		return "", false, pos, tx
	}
	if custom != "" {
		return custom, showKey, pos, tx
	}
	if !showVal && !showCat && !showSer && !showPct {
		return "", false, pos, tx
	}
	if sep == "" {
		sep = ", "
	}
	if nf == "" {
		nf = numFmt
	}
	var parts []string
	if showSer && ser.name != "" {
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
	return strings.Join(parts, sep), showKey, pos, tx
}

// drawChartPointDataLabel 在目标坐标处绘制带可选图例小色块的数据标签
// 入参: cs 图表空间模型指针, text 标签文本, showKey 是否绘制前置色块, keyColor 色块颜色, x 锚点横坐标, y 锚点纵坐标, hAlign 水平对齐方式, vAlign 垂直对齐方式, tx 标签文本样式, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartPointDataLabel(cs *chartSpace, text string, showKey bool, keyColor gfxgo.Color, x, y float64, hAlign, vAlign string, tx chartTextStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	drawChartPointDataLabelPlaced(cs, nil, text, showKey, keyColor, x, y, hAlign, vAlign, tx, theme, clrMap, fonts, out)
}

// drawChartPointDataLabelPlaced 经可选二维碰撞避让放置器微调后绘制带可选图例色块的数据标签
// 入参: cs 图表空间模型指针, placer 二维碰撞放置器指针, text 标签文本, showKey 是否绘制前置色块, keyColor 色块颜色, x 锚点横坐标, y 锚点纵坐标, hAlign 水平对齐方式, vAlign 垂直对齐方式, tx 标签文本样式, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartPointDataLabelPlaced(cs *chartSpace, placer *chartLabelPlacer, text string, showKey bool, keyColor gfxgo.Color, x, y float64, hAlign, vAlign string, tx chartTextStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	if text == "" {
		return
	}
	fams, sz, bold, italic, col, rot := chartResolveTextStyle(cs.txPr, tx, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
	w, h := chartMeasureTextBox(fonts, fams, bold, italic, sz, text)
	totalW := w
	if showKey {
		totalW += 8.0
	}
	if placer != nil {
		x, y, hAlign, vAlign = chartLabelPlacerPlace(placer, x, y, totalW, h, hAlign, vAlign)
	}
	if showKey {
		kx := x
		switch hAlign {
		case "ctr":
			kx = x - (w+8.0)*0.5
			x += 4.0
		case "r":
			kx = x - w - 8.0
		default:
			x += 8.0
		}
		ky := y - 2.5
		switch vAlign {
		case "top":
			ky = y + h*0.5 - 2.5
		case "bot":
			ky = y - h*0.5 - 2.5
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
	chartDrawTextAligned(text, x, y, hAlign, vAlign, rot, fams, sz, bold, italic, col, fonts, out)
}

// renderBarPlot 渲染垂直柱状图、水平条形图与3D柱图（簇状/堆叠/百分比堆叠、主次轴错位、正负双向、误差线与趋势线）
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, barSlot 同分类轴多柱图错位槽位, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderBarPlot(cs *chartSpace, pl *chartPlot, serOffset int, barSlot chartBarGroupSlot, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
	}
	isHBar := isChartHorizontalBar(pl)
	is3D := pl.kind == "bar3DChart"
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
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(serOffset+si, cs.colorStyle, theme, clrMap, cs.styleID)
		var trendPts []chartPoint2D
		var errAnchors []gfxgo.Point
		for ci := 0; ci < nCat; ci++ {
			if ci >= len(ser.vals) || (ci < len(ser.valValid) && !ser.valValid[ci]) {
				errAnchors = append(errAnchors, gfxgo.Point{})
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
				x0 := plotRect.Min.X + plotRect.Width()*clamp01(mapChartAxisNorm(v0, valSc))
				x1 := plotRect.Min.X + plotRect.Width()*clamp01(mapChartAxisNorm(v1, valSc))
				barRect = gfxgo.Rect{
					Min: gfxgo.Pt(math.Min(x0, x1), y0),
					Max: gfxgo.Pt(math.Max(x0, x1), y0+barThick),
				}
				errAnchors = append(errAnchors, gfxgo.Pt(x1, y0+barThick*0.5))
			} else {
				cx := plotRect.Min.X + plotRect.Width()*catT
				x0 := cx - clusterSpan*0.5
				if multiBarGroup {
					x0 += float64(barSlot.slotOffset+slotPos) * stepOff
				} else if !isStacked {
					x0 += float64(si) * stepOff
				}
				y0 := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(v0, valSc))
				y1 := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(v1, valSc))
				barRect = gfxgo.Rect{
					Min: gfxgo.Pt(x0, math.Min(y0, y1)),
					Max: gfxgo.Pt(x0+barThick, math.Max(y0, y1)),
				}
				errAnchors = append(errAnchors, gfxgo.Pt(x0+barThick*0.5, y1))
			}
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
			fillCol, hasFill := chartResolveFillColor(hasSP, sp, ptCol, theme, clrMap)
			if ser.invertIfNegative && rawVal < 0 {
				fillCol = gfxgo.White
			}
			var defF *gfxgo.Color
			if hasFill {
				defF = &fillCol
			}
			chartDrawRectBox(barRect, 0, hasSP, sp, defF, nil, 0, theme, clrMap, out)
			if is3D && hasFill && barRect.Width() > 2 && barRect.Height() > 2 {
				drawChartBar3DFaces(barRect, fillCol, out)
			}
			txVal := float64(ci + 1)
			if xSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, xSc.date1904); ok {
					txVal = dv
				}
			}
			trendPts = append(trendPts, chartPoint2D{x: txVal, y: rawVal})
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			lbl, showKey, pos, ltx := chartDataLabelText(pl.dLbls, ser.dLbls, ser, ci, cats[ci], rawVal, pct, valAx.numFmt, cs.date1904)
			if lbl != "" {
				var lx, ly float64
				hAl, vAl := "ctr", "mid"
				if isHBar {
					ly = barRect.Center().Y
					switch pos {
					case "ctr":
						lx = barRect.Center().X
					case "inBase":
						lx = barRect.Min.X + 4.0
						hAl = "l"
					case "inEnd":
						lx = barRect.Max.X - 4.0
						hAl = "r"
					default:
						if rawVal >= 0 {
							lx = barRect.Max.X + 4.0
							hAl = "l"
						} else {
							lx = barRect.Min.X - 4.0
							hAl = "r"
						}
					}
				} else {
					lx = barRect.Center().X
					switch pos {
					case "ctr":
						ly = barRect.Center().Y
					case "inBase":
						ly = barRect.Max.Y - 4.0
						vAl = "bot"
					case "inEnd":
						ly = barRect.Min.Y + 4.0
						vAl = "top"
					default:
						if rawVal >= 0 {
							ly = barRect.Min.Y - 3.0
							vAl = "bot"
						} else {
							ly = barRect.Max.Y + 3.0
							vAl = "top"
						}
					}
				}
				drawChartPointDataLabelPlaced(cs, labelPlacer, lbl, showKey, fillCol, lx, ly, hAl, vAl, ltx, theme, clrMap, fonts, out)
			}
		}
		for _, eb := range ser.errBars {
			drawChartSeriesErrBars(ser, eb, errAnchors, valSc, plotRect, isHBar, theme, clrMap, out)
		}
		if !isHBar && !isStacked {
			for _, tr := range ser.trendlines {
				drawChartTrendline(cs, tr, trendPts, nCat, xSc, ySc, !xSc.isDate, plotRect, baseCol, theme, clrMap, fonts, out)
			}
		}
	}
}

// drawChartBar3DFaces 为3D柱状图附加顶面与右侧面的明暗立体斜面
// 入参: r 柱体正面矩形, base 柱体主填充色, out 场景元素输出切片指针
func drawChartBar3DFaces(r gfxgo.Rect, base gfxgo.Color, out *[]SceneElement) {
	dx := math.Min(5.0, r.Width()*0.25)
	dy := math.Min(4.0, r.Height()*0.25)
	if dx < 1.5 || dy < 1.5 {
		return
	}
	topCol := adjustColorForGeomFillMode(base, "lightenLess")
	sideCol := adjustColorForGeomFillMode(base, "darkenLess")
	var topPB gfxgo.PathBuilder
	topPB.MoveTo(gfxgo.Pt(r.Min.X, r.Min.Y))
	topPB.LineTo(gfxgo.Pt(r.Min.X+dx, r.Min.Y-dy))
	topPB.LineTo(gfxgo.Pt(r.Max.X+dx, r.Min.Y-dy))
	topPB.LineTo(gfxgo.Pt(r.Max.X, r.Min.Y))
	topPB.Close()
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: topPB.Build(), Fill: SolidScenePaint(topCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
	})
	var sidePB gfxgo.PathBuilder
	sidePB.MoveTo(gfxgo.Pt(r.Max.X, r.Min.Y))
	sidePB.LineTo(gfxgo.Pt(r.Max.X+dx, r.Min.Y-dy))
	sidePB.LineTo(gfxgo.Pt(r.Max.X+dx, r.Max.Y-dy))
	sidePB.LineTo(gfxgo.Pt(r.Max.X, r.Max.Y))
	sidePB.Close()
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: sidePB.Build(), Fill: SolidScenePaint(sideCol), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
	})
}

// renderLinePlot 渲染标准/堆叠/百分比折线图、平滑贝塞尔曲线、多种标记点、高低线、涨跌柱、误差线与趋势线
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderLinePlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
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
	plotPts := make([][]gfxgo.Point, nSer)
	plotValid := make([][]bool, nSer)
	acc := make([]float64, nCat)
	for si := range pl.series {
		ser := &pl.series[si]
		plotPts[si] = make([]gfxgo.Point, nCat)
		plotValid[si] = make([]bool, nCat)
		for ci := 0; ci < nCat; ci++ {
			if ci >= len(ser.vals) || (ci < len(ser.valValid) && !ser.valValid[ci]) {
				continue
			}
			v := ser.vals[ci]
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
			tx := chartCategoryPointNorm(ser, pl, ci, nCat, xSc, false)
			ty := clamp01(mapChartAxisNorm(v, ySc))
			plotPts[si][ci] = gfxgo.Pt(plotRect.Min.X+plotRect.Width()*tx, plotRect.Max.Y-plotRect.Height()*ty)
			plotValid[si][ci] = true
		}
	}
	isStock := pl.kind == "stockChart"
	hasHiLow := pl.hasHiLow || isStock
	if hasHiLow && nSer >= 2 {
		hlStroke := chartResolveStroke(pl.hiLowSP.Stroke.HasLine, pl.hiLowSP, rgb8Color(0x59, 0x59, 0x59), 0.75, theme, clrMap)
		if hlStroke != nil {
			var pb gfxgo.PathBuilder
			for ci := 0; ci < nCat; ci++ {
				minY, maxY := math.Inf(1), math.Inf(-1)
				x := 0.0
				cnt := 0
				for si := 0; si < nSer; si++ {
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
	if udBars == nil && isStock && nSer >= 4 {
		udBars = &chartUpDownBars{gapWidth: 150}
	}
	if udBars != nil && nSer >= 2 {
		ud := udBars
		barW := math.Max(4.0, (plotRect.Width()/float64(nCat))/(1.0+ud.gapWidth/100.0))
		upDefFill := gfxgo.White
		upDefStroke := rgb8Color(0x40, 0x40, 0x40)
		dnDefFill := rgb8Color(0x40, 0x40, 0x40)
		for ci := 0; ci < nCat; ci++ {
			if !plotValid[0][ci] || !plotValid[nSer-1][ci] {
				continue
			}
			pFirst := plotPts[0][ci]
			pLast := plotPts[nSer-1][ci]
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
				} else {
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
			if ser.marker != nil && ser.marker.hasSP {
				if c, has := chartResolveFillColor(true, ser.marker.spPr, mkCol, theme, clrMap); has {
					mkCol = c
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
				drawChartMarker(ptSym, pt, ptSize, mkCol, gfxgo.White, 0.6, out)
			}
			rawVal := ser.vals[ci]
			txVal := float64(ci + 1)
			if xSc.isDate {
				if dv, ok := chartSeriesDateSerialAt(ser, pl, ci, xSc.date1904); ok {
					txVal = dv
				}
			}
			trendPts = append(trendPts, chartPoint2D{x: txVal, y: rawVal})
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(rawVal) / catTotals[ci]
			}
			lbl, showKey, pos, ltx := chartDataLabelText(pl.dLbls, ser.dLbls, ser, ci, cats[ci], rawVal, pct, yAx.numFmt, cs.date1904)
			if lbl != "" {
				lx, ly := pt.X, pt.Y-ptSize*0.6-3.0
				hAl, vAl := "ctr", "bot"
				switch pos {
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
				drawChartPointDataLabelPlaced(cs, labelPlacer, lbl, showKey, mkCol, lx, ly, hAl, vAl, ltx, theme, clrMap, fonts, out)
			}
		}
		for _, eb := range ser.errBars {
			drawChartSeriesErrBars(ser, eb, plotPts[si], ySc, plotRect, false, theme, clrMap, out)
		}
		if !isStacked {
			for _, tr := range ser.trendlines {
				drawChartTrendline(cs, tr, trendPts, nCat, xSc, ySc, !xSc.isDate, plotRect, baseCol, theme, clrMap, fonts, out)
			}
		}
	}
}

// renderAreaPlot 渲染标准、堆叠与百分比堆叠面积图
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderAreaPlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	nSer := len(pl.series)
	nCat := chartPlotCategoryCount(pl)
	if nSer == 0 || nCat == 0 {
		return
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
	zeroY := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(0, ySc))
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
		for ci := 0; ci < nCat; ci++ {
			rawVal := 0.0
			if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
				rawVal = ser.vals[ci]
			}
			v := rawVal
			if isPct {
				if catTotals[ci] > 0 {
					v /= catTotals[ci]
				} else {
					v = 0
				}
			}
			tx := chartCategoryPointNorm(ser, pl, ci, nCat, xSc, true)
			x := plotRect.Min.X + plotRect.Width()*tx
			if isStacked {
				botY := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(prevTop[ci], ySc))
				prevTop[ci] += v
				topY := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(prevTop[ci], ySc))
				topPts[ci] = gfxgo.Pt(x, topY)
				botPts[ci] = gfxgo.Pt(x, botY)
			} else {
				topY := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(v, ySc))
				topPts[ci] = gfxgo.Pt(x, topY)
				botPts[ci] = gfxgo.Pt(x, zeroY)
			}
		}
		if hasFill && nCat >= 2 {
			var pb gfxgo.PathBuilder
			pb.MoveTo(topPts[0])
			for i := 1; i < nCat; i++ {
				pb.LineTo(topPts[i])
			}
			for i := nCat - 1; i >= 0; i-- {
				pb.LineTo(botPts[i])
			}
			pb.Close()
			var st *SceneStroke
			if ser.hasSP && ser.spPr.Stroke.HasLine {
				st = dmlStrokeToSceneStroke(ser.spPr.Stroke, plotRect, theme, clrMap, nil)
			}
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     pb.Build(),
					Fill:     SolidScenePaint(fillCol),
					FillRule: gfxgo.FillNonZero,
					Stroke:   st,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
		}
		for ci := 0; ci < nCat; ci++ {
			if ci >= len(ser.vals) || (ci < len(ser.valValid) && !ser.valValid[ci]) {
				continue
			}
			pct := 0.0
			if catTotals[ci] > 0 {
				pct = math.Abs(ser.vals[ci]) / catTotals[ci]
			}
			lbl, showKey, _, ltx := chartDataLabelText(pl.dLbls, ser.dLbls, ser, ci, cats[ci], ser.vals[ci], pct, yAx.numFmt, cs.date1904)
			if lbl != "" {
				drawChartPointDataLabelPlaced(cs, labelPlacer, lbl, showKey, baseCol, topPts[ci].X, (topPts[ci].Y+botPts[ci].Y)*0.5, "ctr", "mid", ltx, theme, clrMap, fonts, out)
			}
		}
	}
}

// renderScatterBubblePlot 渲染散点图（折线/平滑/仅标记）与按面积比例映射半径的气泡图
// 入参: cs 图表空间模型指针, pl 子图表结构指针, serOffset 全局系列配色起始偏移, xAx X轴配置指针, yAx Y轴配置指针, xSc X轴刻度结构, ySc Y轴刻度结构, plotRect 绘图区矩形, labelPlacer 数据标签避让器, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderScatterBubblePlot(cs *chartSpace, pl *chartPlot, serOffset int, xAx, yAx *chartAxis, xSc, ySc chartAxisScale, plotRect gfxgo.Rect, labelPlacer *chartLabelPlacer, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	isBubble := pl.kind == "bubbleChart"
	maxBubble := 0.0
	if isBubble {
		for si := range pl.series {
			for _, sz := range pl.series[si].bubbleSizes {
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
		var pts []gfxgo.Point
		var trendPts []chartPoint2D
		var allAnchors []gfxgo.Point
		for i := 0; i < n; i++ {
			if i < len(ser.valValid) && !ser.valValid[i] {
				allAnchors = append(allAnchors, gfxgo.Point{})
				continue
			}
			xv := float64(i + 1)
			if i < len(ser.xVals) {
				if i < len(ser.xValid) && !ser.xValid[i] {
					allAnchors = append(allAnchors, gfxgo.Point{})
					continue
				}
				xv = ser.xVals[i]
			}
			yv := ser.vals[i]
			px := plotRect.Min.X + plotRect.Width()*clamp01(mapChartAxisNorm(xv, xSc))
			py := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(yv, ySc))
			pt := gfxgo.Pt(px, py)
			pts = append(pts, pt)
			allAnchors = append(allAnchors, pt)
			trendPts = append(trendPts, chartPoint2D{x: xv, y: yv})
		}
		if showLine && len(pts) >= 2 {
			st := chartResolveStroke(ser.hasSP, ser.spPr, baseCol, chartDefaultLineWidth, theme, clrMap)
			if st != nil {
				var pb gfxgo.PathBuilder
				smooth := isSmooth
				if ser.hasSmooth {
					smooth = ser.smooth
				}
				if smooth && len(pts) >= 3 {
					addSmoothPolylinePath(&pb, pts)
				} else {
					pb.MoveTo(pts[0])
					for i := 1; i < len(pts); i++ {
						pb.LineTo(pts[i])
					}
				}
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: pb.Build(), Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
				})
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
			if i >= len(allAnchors) || (i < len(ser.valValid) && !ser.valValid[i]) {
				continue
			}
			pt := allAnchors[i]
			col := baseCol
			if dp, ok := ser.dPts[i]; ok && dp.hasSP {
				if c, has := chartResolveFillColor(true, dp.spPr, col, theme, clrMap); has {
					col = c
				}
			}
			if isBubble {
				r := maxBubbleR * 0.45
				if i < len(ser.bubbleSizes) && maxBubble > 0 {
					r = math.Max(3.0, maxBubbleR*math.Sqrt(math.Abs(ser.bubbleSizes[i])/maxBubble))
				}
				fillC := col
				fillC.A = 0.68
				var pb gfxgo.PathBuilder
				pb.AddCircle(pt, r)
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     pb.Build(),
						Fill:     SolidScenePaint(fillC),
						FillRule: gfxgo.FillNonZero,
						Stroke:   &SceneStroke{Paint: SolidScenePaint(col), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
			} else if showMarker && mkSym != "none" {
				drawChartMarker(mkSym, pt, mkSize, col, gfxgo.White, 0.5, out)
			}
			catStr := formatChartNumberWithDate1904(float64(i+1), xAx.numFmt, cs.date1904)
			if i < len(ser.xVals) {
				catStr = formatChartNumberWithDate1904(ser.xVals[i], xAx.numFmt, cs.date1904)
			}
			lbl, showKey, _, ltx := chartDataLabelText(pl.dLbls, ser.dLbls, ser, i, catStr, ser.vals[i], 0, yAx.numFmt, cs.date1904)
			if lbl != "" {
				drawChartPointDataLabelPlaced(cs, labelPlacer, lbl, showKey, col, pt.X, pt.Y-mkSize-2.0, "ctr", "bot", ltx, theme, clrMap, fonts, out)
			}
		}
		for _, eb := range ser.errBars {
			useHoriz := eb.dir == "x"
			sc := ySc
			if useHoriz {
				sc = xSc
			}
			drawChartSeriesErrBars(ser, eb, allAnchors, sc, plotRect, useHoriz, theme, clrMap, out)
		}
		for _, tr := range ser.trendlines {
			drawChartTrendline(cs, tr, trendPts, n, xSc, ySc, false, plotRect, baseCol, theme, clrMap, fonts, out)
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
		if hasAnyChartDataLabels(pl.dLbls, rg.ser.dLbls) {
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
	if is3D {
		outerRY = r * 0.72
		depth3D = math.Max(8.0, r*0.18)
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
		curAng := (pl.firstSliceAng - 90.0) * math.Pi / 180.0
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
				fillP = SolidScenePaint(fillCol)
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
			lbl, showKey, pos, ltx := chartDataLabelText(pl.dLbls, ser.dLbls, ser, i, catName, v, av/total, ser.valNumFmt, cs.date1904)
			if lbl != "" {
				inside := pos == "ctr" || pos == "inEnd" || (isDoughnut && pos != "outEnd") || (nRings > 1 && ri < nRings-1)
				if inside {
					lr := 0.62
					if ringInnerRatio > 0 {
						lr = (1.0 + ringInnerRatio) * 0.5
					}
					lx := scx + ringOuterRX*lr*math.Cos(midAng)
					ly := scy + ringOuterRY*lr*math.Sin(midAng)
					if !ltx.hasColor && colorLuminance(fillCol) < 0.52 {
						ltx.hasColor = true
						ltx.color = dmlColorSpec{Kind: dmlColorSRGB, RGB: gfxgo.White}
					}
					drawChartPointDataLabel(cs, lbl, showKey, fillCol, lx, ly, "ctr", "mid", ltx, theme, clrMap, fonts, out)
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
					lfams, lsz, lbold, litalic, _, _ := chartResolveTextStyle(cs.txPr, ltx, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
					lw, lh := chartMeasureTextBox(fonts, lfams, lbold, litalic, lsz, lbl)
					if showKey {
						lw += 8.0
					}
					outLabels = append(outLabels, chartPieOutLabel{
						text:       lbl,
						showKey:    showKey,
						keyColor:   fillCol,
						edgePt:     pEdge,
						kneePt:     pKnee,
						anchorY:    pKnee.Y,
						height:     math.Max(lh, lsz*1.2),
						width:      lw,
						rightSide:  math.Cos(midAng) >= 0,
						showLeader: showLeader,
						tx:         ltx,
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
				var lpb gfxgo.PathBuilder
				lpb.MoveTo(it.edgePt)
				lpb.LineTo(knee)
				lpb.LineTo(endPt)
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
			textX := colX + 2.0
			if !right {
				textX = colX - 2.0
			}
			drawChartPointDataLabel(cs, it.text, it.showKey, it.keyColor, textX, fy, hAl, "mid", it.tx, theme, clrMap, fonts, out)
		}
	}
	resolveSide(leftCols, false)
	resolveSide(rightCols, true)
}

// renderOfPieChart 渲染复合饼图与复合条饼图及双切线连接线
// 入参: cs 图表空间模型指针, pl 子图表结构指针, ser 主数据系列指针, cats 分类标签列表, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderOfPieChart(cs *chartSpace, pl *chartPlot, ser *chartSeries, cats []string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	n := len(ser.vals)
	splitCnt := int(math.Round(pl.splitPos))
	if splitCnt < 1 {
		splitCnt = 1
	}
	if splitCnt >= n {
		splitCnt = n - 1
	}
	mainN := n - splitCnt
	total := 0.0
	subSum := 0.0
	for i, v := range ser.vals {
		av := math.Abs(v)
		total += av
		if i >= mainN {
			subSum += av
		}
	}
	if total <= 1e-12 {
		return
	}
	r1 := math.Min(avail.Width()*0.27, avail.Height()*0.40)
	c1 := gfxgo.Pt(avail.Min.X+avail.Width()*0.30, avail.Center().Y)
	r2 := r1 * clamp01(pl.secondPieSize/100.0)
	if r2 < r1*0.35 {
		r2 = r1 * 0.55
	}
	c2 := gfxgo.Pt(avail.Min.X+avail.Width()*0.76, avail.Center().Y)
	otherSweep := 2 * math.Pi * (subSum / total)
	startAng := -otherSweep * 0.5
	otherCol := chartPaletteColorStyled(mainN, cs.colorStyle, theme, clrMap, cs.styleID)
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
	cur := startAng + otherSweep
	for i := 0; i < mainN; i++ {
		av := math.Abs(ser.vals[i])
		sw := 2 * math.Pi * (av / total)
		col := chartPaletteColorStyled(i, cs.colorStyle, theme, clrMap, cs.styleID)
		p := buildPieSlicePath(c1.X, c1.Y, r1, r1, 0, cur, sw)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     p,
				Fill:     SolidScenePaint(col),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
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
		for i := mainN; i < n; i++ {
			av := math.Abs(ser.vals[i])
			h := barH * (av / math.Max(subSum, 1e-12))
			col := chartPaletteColorStyled(i, cs.colorStyle, theme, clrMap, cs.styleID)
			var bpb gfxgo.PathBuilder
			bpb.AddRect(gfxgo.RectXYWH(bx, curY, barW, h))
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     bpb.Build(),
					Fill:     SolidScenePaint(col),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			curY += h
		}
	} else {
		connPB.MoveTo(pTop1)
		connPB.LineTo(gfxgo.Pt(c2.X, c2.Y-r2))
		connPB.MoveTo(pBot1)
		connPB.LineTo(gfxgo.Pt(c2.X, c2.Y+r2))
		cur2 := -math.Pi * 0.5
		for i := mainN; i < n; i++ {
			av := math.Abs(ser.vals[i])
			sw := 2 * math.Pi * (av / math.Max(subSum, 1e-12))
			col := chartPaletteColorStyled(i, cs.colorStyle, theme, clrMap, cs.styleID)
			p := buildPieSlicePath(c2.X, c2.Y, r2, r2, 0, cur2, sw)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     p,
					Fill:     SolidScenePaint(col),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			cur2 += sw
		}
	}
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    connPB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	if len(cats) > 0 && hasAnyChartDataLabels(pl.dLbls, ser.dLbls) {
		lbl, showKey, _, ltx := chartDataLabelText(pl.dLbls, ser.dLbls, ser, 0, cats[0], ser.vals[0], math.Abs(ser.vals[0])/total, "", cs.date1904)
		if lbl != "" {
			drawChartPointDataLabel(cs, lbl, showKey, chartPaletteColorStyled(0, cs.colorStyle, theme, clrMap, cs.styleID), c1.X, c1.Y-r1-6.0, "ctr", "bot", ltx, theme, clrMap, fonts, out)
		}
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

// drawPie3DSkirt 为3D饼图朝向前方的扇区绘制立体暗色底边厚度裙边
// 入参: cx 圆心横坐标, cy 圆心纵坐标, rx 水平外半径, ry 垂直外半径, depth 3D厚度高度, stRad 起始弧度, swRad 扫掠弧度, col 裙边填充色, out 场景元素输出切片指针
func drawPie3DSkirt(cx, cy, rx, ry, depth, stRad, swRad float64, col gfxgo.Color, out *[]SceneElement) {
	endRad := stRad + swRad
	steps := int(math.Max(4, math.Ceil(math.Abs(swRad)/(math.Pi/12.0))))
	var pb gfxgo.PathBuilder
	var front []float64
	for i := 0; i <= steps; i++ {
		a := stRad + (endRad-stRad)*float64(i)/float64(steps)
		if math.Sin(a) >= -0.05 {
			front = append(front, a)
		}
	}
	if len(front) < 2 {
		return
	}
	pb.MoveTo(gfxgo.Pt(cx+rx*math.Cos(front[0]), cy+ry*math.Sin(front[0])))
	for i := 1; i < len(front); i++ {
		pb.LineTo(gfxgo.Pt(cx+rx*math.Cos(front[i]), cy+ry*math.Sin(front[i])))
	}
	for i := len(front) - 1; i >= 0; i-- {
		pb.LineTo(gfxgo.Pt(cx+rx*math.Cos(front[i]), cy+ry*math.Sin(front[i])+depth))
	}
	pb.Close()
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
	})
}

// hasAnyChartDataLabels 综合图表级与系列级数据标签存在位及覆写判断是否存在可见标签
// 入参: plotDL 子图级数据标签配置, serDL 系列级数据标签配置
// 返回: bool 是否存在可见数据标签
func hasAnyChartDataLabels(plotDL, serDL *chartDataLabels) bool {
	if plotDL == nil && serDL == nil {
		return false
	}
	var showVal, showCat, showSer, showPct, deleted bool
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
		for _, pt := range dl.points {
			if pt != nil && !pt.deleted {
				if pt.customText != "" || pt.showVal || pt.showCatName || pt.showSerName || pt.showPercent {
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
	return showVal || showCat || showSer || showPct || hasPts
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
		t := clamp01(mapChartAxisNorm(tv, sc))
		if t <= 1e-4 {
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
		t := clamp01(mapChartAxisNorm(tv, sc))
		nf := ""
		if valAx != nil {
			nf = valAx.numFmt
		}
		chartDrawTextAligned(formatChartNumberWithDate1904(tv, nf, cs.date1904), cx-3.0, cy-r*t, "r", "mid", 0, fam, sz*0.9, false, false, col, fonts, out)
	}
	for si := range pl.series {
		ser := &pl.series[si]
		baseCol := chartPaletteColorStyled(si, cs.colorStyle, theme, clrMap, cs.styleID)
		var pb gfxgo.PathBuilder
		var pts []gfxgo.Point
		for ci := 0; ci < nCat; ci++ {
			v := sc.min
			if ci < len(ser.vals) && (ci >= len(ser.valValid) || ser.valValid[ci]) {
				v = ser.vals[ci]
			}
			t := clamp01(mapChartAxisNorm(v, sc))
			ang := -math.Pi*0.5 + 2*math.Pi*float64(ci)/float64(nCat)
			pt := gfxgo.Pt(cx+r*t*math.Cos(ang), cy+r*t*math.Sin(ang))
			pts = append(pts, pt)
			if ci == 0 {
				pb.MoveTo(pt)
			} else {
				pb.LineTo(pt)
			}
		}
		pb.Close()
		var fillP ScenePaint
		if pl.radarStyle == "filled" {
			fc, hasF := chartResolveFillColor(ser.hasSP, ser.spPr, baseCol, theme, clrMap)
			if hasF {
				fc.A = 0.45
				fillP = SolidScenePaint(fc)
			}
		}
		st := chartResolveStroke(ser.hasSP, ser.spPr, baseCol, chartDefaultLineWidth, theme, clrMap)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		if pl.radarStyle == "marker" || (ser.marker != nil && ser.marker.symbol != "none") {
			sym := chartAutoMarkers[si%len(chartAutoMarkers)]
			if ser.marker != nil && ser.marker.symbol != "" && ser.marker.symbol != "auto" {
				sym = ser.marker.symbol
			}
			for _, pt := range pts {
				drawChartMarker(sym, pt, chartDefaultMarkerPt, baseCol, gfxgo.White, 0.5, out)
			}
		}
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

// drawChartSeriesErrBars 按误差类型与方向绘制系列所有有效点的误差线与端帽
// 入参: ser 数据系列指针, eb 误差线配置结构, anchors 数据点屏幕锚点坐标切片, valSc 对应数值轴刻度结构, plotRect 绘图区矩形, horiz 是否为水平方向误差线, theme 文档主题数据, clrMap 颜色映射表, out 场景元素输出切片指针
func drawChartSeriesErrBars(ser *chartSeries, eb chartErrBars, anchors []gfxgo.Point, valSc chartAxisScale, plotRect gfxgo.Rect, horiz bool, theme *themeData, clrMap map[string]string, out *[]SceneElement) {
	if len(anchors) == 0 || valSc.isCategory || valSc.logBase >= 2 {
		return
	}
	span := valSc.max - valSc.min
	if math.Abs(span) <= 1e-12 {
		return
	}
	plus, minus := computeChartErrValues(ser, eb)
	st := chartResolveStroke(eb.hasSP, eb.spPr, rgb8Color(0x59, 0x59, 0x59), 0.85, theme, clrMap)
	if st == nil {
		return
	}
	pxPerUnit := plotRect.Height() / span
	if horiz {
		pxPerUnit = plotRect.Width() / span
	}
	capHalf := 3.0
	var pb gfxgo.PathBuilder
	for i := 0; i < len(anchors) && i < len(plus); i++ {
		if i < len(ser.valValid) && !ser.valValid[i] {
			continue
		}
		if eb.dir == "x" && i < len(ser.xValid) && !ser.xValid[i] {
			continue
		}
		a := anchors[i]
		dp := plus[i] * pxPerUnit
		dm := minus[i] * pxPerUnit
		if eb.barType == "minus" {
			dp = 0
		} else if eb.barType == "plus" {
			dm = 0
		}
		if dp <= 0 && dm <= 0 {
			continue
		}
		if horiz {
			x0, x1 := a.X-dm, a.X+dp
			pb.MoveTo(gfxgo.Pt(x0, a.Y))
			pb.LineTo(gfxgo.Pt(x1, a.Y))
			if !eb.noEndCap {
				if dm > 0 {
					pb.MoveTo(gfxgo.Pt(x0, a.Y-capHalf))
					pb.LineTo(gfxgo.Pt(x0, a.Y+capHalf))
				}
				if dp > 0 {
					pb.MoveTo(gfxgo.Pt(x1, a.Y-capHalf))
					pb.LineTo(gfxgo.Pt(x1, a.Y+capHalf))
				}
			}
		} else {
			yTop, yBot := a.Y-dp, a.Y+dm
			pb.MoveTo(gfxgo.Pt(a.X, yTop))
			pb.LineTo(gfxgo.Pt(a.X, yBot))
			if !eb.noEndCap {
				if dp > 0 {
					pb.MoveTo(gfxgo.Pt(a.X-capHalf, yTop))
					pb.LineTo(gfxgo.Pt(a.X+capHalf, yTop))
				}
				if dm > 0 {
					pb.MoveTo(gfxgo.Pt(a.X-capHalf, yBot))
					pb.LineTo(gfxgo.Pt(a.X+capHalf, yBot))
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
		mat[i] = make([]float64, n)
		copy(mat[i], a[i])
		rhs[i] = b[i]
	}
	for col := 0; col < n; col++ {
		pivot := col
		maxAbs := math.Abs(mat[col][col])
		for row := col + 1; row < n; row++ {
			if v := math.Abs(mat[row][col]); v > maxAbs {
				maxAbs = v
				pivot = row
			}
		}
		if maxAbs < 1e-12 {
			return nil, false
		}
		if pivot != col {
			mat[col], mat[pivot] = mat[pivot], mat[col]
			rhs[col], rhs[pivot] = rhs[pivot], rhs[col]
		}
		for row := col + 1; row < n; row++ {
			f := mat[row][col] / mat[col][col]
			for k := col; k < n; k++ {
				mat[row][k] -= f * mat[col][k]
			}
			rhs[row] -= f * rhs[col]
		}
	}
	x := make([]float64, n)
	for i := n - 1; i >= 0; i-- {
		sum := rhs[i]
		for k := i + 1; k < n; k++ {
			sum -= mat[i][k] * x[k]
		}
		x[i] = sum / mat[i][i]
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

// drawChartTrendline 拟合线性、对数、指数、幂、二次/高次多项式或移动平均趋势线并绘制曲线与可选方程
// 入参: cs 图表空间模型指针, tr 趋势线配置结构, pts 二维样本点切片, nCat 分类总数, xSc X轴刻度结构, ySc Y轴刻度结构, isCatX X轴是否为离散分类轴, plotRect 绘图区矩形, baseCol 默认线条颜色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawChartTrendline(cs *chartSpace, tr chartTrendline, pts []chartPoint2D, nCat int, xSc, ySc chartAxisScale, isCatX bool, plotRect gfxgo.Rect, baseCol gfxgo.Color, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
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
	mapX := func(xv float64) float64 {
		if isCatX {
			t := (xv - 0.5) / float64(nCat)
			if xSc.reversed {
				t = 1.0 - t
			}
			return plotRect.Min.X + plotRect.Width()*clamp01(t)
		}
		return plotRect.Min.X + plotRect.Width()*clamp01(mapChartAxisNorm(xv, xSc))
	}
	mapY := func(yv float64) float64 {
		return plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(yv, ySc))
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
			pt := gfxgo.Pt(mapX(pts[i].x), mapY(sum/float64(period)))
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
	xMin, xMax := pts[0].x, pts[0].x
	for _, p := range pts {
		if p.x < xMin {
			xMin = p.x
		}
		if p.x > xMax {
			xMax = p.x
		}
	}
	xMin -= tr.backward
	xMax += tr.forward
	if xMax <= xMin {
		return
	}
	var eval func(x float64) (float64, bool)
	eqLabel := ""
	switch tr.kind {
	case "log":
		var tPts []chartPoint2D
		for _, p := range pts {
			if p.x > 0 {
				tPts = append(tPts, chartPoint2D{x: math.Log(p.x), y: p.y})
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
		eqLabel = fmt.Sprintf("y = %.2fln(x) + %.2f", coeff[1], coeff[0])
	case "exp":
		var tPts []chartPoint2D
		for _, p := range pts {
			if p.y > 0 {
				tPts = append(tPts, chartPoint2D{x: p.x, y: math.Log(p.y)})
			}
		}
		coeff, ok := fitChartPolynomial(tPts, 1)
		if !ok {
			return
		}
		a := math.Exp(coeff[0])
		b := coeff[1]
		eval = func(x float64) (float64, bool) {
			return a * math.Exp(b*x), true
		}
		eqLabel = fmt.Sprintf("y = %.2fe^(%.2fx)", a, b)
	case "power":
		var tPts []chartPoint2D
		for _, p := range pts {
			if p.x > 0 && p.y > 0 {
				tPts = append(tPts, chartPoint2D{x: math.Log(p.x), y: math.Log(p.y)})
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
		eqLabel = fmt.Sprintf("y = %.2fx^%.2f", a, b)
	case "poly":
		deg := tr.order
		if deg < 2 {
			deg = 2
		}
		if deg > len(pts)-1 {
			deg = len(pts) - 1
		}
		coeff, ok := fitChartPolynomial(pts, deg)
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
		if len(coeff) >= 3 {
			eqLabel = fmt.Sprintf("y = %.2fx^2 + %.2fx + %.2f", coeff[2], coeff[1], coeff[0])
		} else if len(coeff) >= 2 {
			eqLabel = fmt.Sprintf("y = %.2fx + %.2f", coeff[1], coeff[0])
		}
	default:
		coeff, ok := fitChartPolynomial(pts, 1)
		if !ok {
			return
		}
		eval = func(x float64) (float64, bool) {
			return coeff[0] + coeff[1]*x, true
		}
		eqLabel = fmt.Sprintf("y = %.2fx + %.2f", coeff[1], coeff[0])
	}
	const samples = 40
	var pb gfxgo.PathBuilder
	var lastPt gfxgo.Point
	started := false
	for i := 0; i <= samples; i++ {
		xv := xMin + (xMax-xMin)*float64(i)/float64(samples)
		yv, ok := eval(xv)
		if !ok || math.IsNaN(yv) || math.IsInf(yv, 0) {
			continue
		}
		pt := gfxgo.Pt(mapX(xv), mapY(yv))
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
			meanY := 0.0
			for _, p := range pts {
				meanY += p.y
			}
			meanY /= float64(len(pts))
			ssTot, ssRes := 0.0, 0.0
			for _, p := range pts {
				if py, ok := eval(p.x); ok {
					ssRes += (p.y - py) * (p.y - py)
				}
				ssTot += (p.y - meanY) * (p.y - meanY)
			}
			r2 := 1.0
			if ssTot > 1e-12 {
				r2 = math.Max(0, 1.0-ssRes/ssTot)
			}
			labelParts = append(labelParts, fmt.Sprintf("R² = %.4f", r2))
		}
		fam, sz, bold, italic, col, _ := chartResolveTextStyle(cs.txPr, chartTextStyle{}, chartDefaultLabelPt, false, rgb8Color(0x40, 0x40, 0x40), theme, clrMap)
		chartDrawTextAligned(strings.Join(labelParts, "\n"), lastPt.X-4.0, math.Max(plotRect.Min.Y+8, lastPt.Y-10.0), "r", "bot", 0, fam, sz, bold, italic, col, fonts, out)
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
	cx := &cxChartSpace{
		data: make(map[string]*cxDataTable),
	}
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
				dt := scanCXDataTable(sc, lookup)
				if dt != nil {
					cx.data[dt.id] = dt
					cx.dataOrder = append(cx.dataOrder, dt.id)
				}
			}
		case "chart":
			if sc.kind == xmlStart {
				scanCXChartBody(sc, cx)
			}
		}
	}
	return cx
}

// scanCXDataTable 扫描<cx:data>内的分类字符串维度与数值维度缓存
// 入参: sc XML流式扫描器, lookup 公式回退查询回调
// 返回: *cxDataTable 解析出的扩展数据表指针
func scanCXDataTable(sc *xmlScanner, lookup chartFormulaLookup) *cxDataTable {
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
						f, levels := scanCXStrDim(sc)
						if len(levels) == 0 && f != "" && lookup != nil {
							if cats, _, ok := lookup(f); ok && len(cats) > 0 {
								levels = [][]string{cats}
							}
						}
						if dimType == "" || dimType == "cat" {
							dt.catFormula = f
							dt.catLevels = levels
							if len(levels) > 0 {
								dt.cats = levels[0]
							}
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
						f, vals, valid := scanCXNumDim(sc)
						if len(vals) == 0 && f != "" && lookup != nil {
							if _, lv, ok := lookup(f); ok && len(lv) > 0 {
								vals = lv
								valid = make([]bool, len(lv))
								for i, v := range lv {
									valid[i] = !math.IsNaN(v) && !math.IsInf(v, 0)
								}
							}
						}
						dt.valFormula = f
						dt.vals = vals
						dt.valValid = valid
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

// scanCXStrDim 扫描<cx:strDim>公式与全部<cx:lvl>分类字符串层级
// 入参: sc XML流式扫描器
// 返回: string 分类单元格公式, [][]string 多层级分类字符串切片
func scanCXStrDim(sc *xmlScanner) (string, [][]string) {
	var formula string
	var levels [][]string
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
				if sc.kind == xmlStart {
					levels = append(levels, scanCXLevelStrings(sc))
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

// scanCXLevelStrings 扫描<cx:lvl>中按idx索引的<cx:pt>文本数组
// 入参: sc XML流式扫描器
// 返回: []string 按索引对齐的字符串切片
func scanCXLevelStrings(sc *xmlScanner) []string {
	var out []string
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("pt") {
				idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
				txt := ""
				if sc.kind == xmlStart {
					txt = sc.readElementText()
				}
				if idx >= 0 && idx < 100000 {
					if int(idx) >= len(out) {
						next := make([]string, int(idx)+1)
						copy(next, out)
						out = next
					}
					out[int(idx)] = strings.TrimSpace(txt)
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

// scanCXNumDim 扫描<cx:numDim>公式与<cx:pt>浮点数值数组
// 入参: sc XML流式扫描器
// 返回: string 数值单元格公式, []float64 浮点数值切片, []bool 有效数值掩码
func scanCXNumDim(sc *xmlScanner) (string, []float64, []bool) {
	var formula string
	var vals []float64
	var valid []bool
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
				idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
				raw := ""
				if sc.kind == xmlStart {
					raw = sc.readElementText()
				}
				if idx >= 0 && idx < 100000 {
					if int(idx) >= len(vals) {
						nv := make([]float64, int(idx)+1)
						nm := make([]bool, int(idx)+1)
						copy(nv, vals)
						copy(nm, valid)
						vals, valid = nv, nm
					}
					if fv, err := strconv.ParseFloat(strings.TrimSpace(raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
						vals[int(idx)] = fv
						valid[int(idx)] = true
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
	return formula, vals, valid
}

// scanCXChartBody 扫描<cx:chart>标题、图例与<cx:plotArea>系列和坐标轴集合
// 入参: sc XML流式扫描器, cx 目标扩展图表空间模型指针
func scanCXChartBody(sc *xmlScanner, cx *cxChartSpace) {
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
						sc.skipElement()
					}
					cx.legend = lg
					continue
				}
			case "series":
				cx.series = append(cx.series, scanCXSeries(sc))
				continue
			case "axis":
				ax := scanCXAxis(sc)
				if ax != nil {
					if ax.isVal {
						cx.valAxis = ax
					} else {
						cx.catAxis = ax
					}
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
}

// scanCXAxis 扫描<cx:axis>扩展图表坐标轴的类型、标题、刻度极值、格式与网格线配置
// 入参: sc XML流式扫描器
// 返回: *cxAxis 解析出的扩展坐标轴结构
func scanCXAxis(sc *xmlScanner) *cxAxis {
	ax := &cxAxis{}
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
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "min")); ok {
						ax.hasMin = true
						ax.min = v
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "max")); ok {
						ax.hasMax = true
						ax.max = v
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "majorUnit")); ok && v > 0 {
						ax.hasMajorUnit = true
						ax.majorUnit = v
					}
				case "catScaling":
					ax.isVal = false
				case "title":
					if t := scanCXTitle(sc); t != nil {
						ax.title = t.text
					}
					continue
				case "majorGridlines":
					ax.hasMajorGrid = true
				case "minorGridlines":
					ax.hasMinorGrid = true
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

// scanCXTitle 扫描<cx:title>扩展图表标题文本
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
					t.txPr = st
					continue
				}
			case "v":
				if sc.kind == xmlStart {
					t.text = strings.TrimSpace(sc.readElementText())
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

// scanCXSeries 扫描单个<cx:series>的layoutId、dataId、瀑布小计索引、直方分箱、箱线四分位法与标签设置
// 入参: sc XML流式扫描器
// 返回: cxSeries 解析出的扩展图表系列结构
func scanCXSeries(sc *xmlScanner) cxSeries {
	ser := cxSeries{
		layoutID:  sc.attrValue("layoutId"),
		subtotals: make(map[int]bool),
		showVal:   true,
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
					ser.name, _, _ = scanChartTx(sc, chartTextStyle{})
					continue
				}
			case "spPr":
				if depth == 1 {
					ser.hasSP = true
					ser.spPr = scanDMLShapeProps(sc)
					continue
				}
			case "dataLabels":
				ser.hasDataLabels = true
				ser.dataLabelPos = sc.attrValue("pos")
			case "dataId":
				ser.dataID = sc.attrValue("val")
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
				if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
					ser.binWidth = v
				} else if sc.kind == xmlStart {
					if fv, err := strconv.ParseFloat(strings.TrimSpace(sc.readElementText()), 64); err == nil && fv > 0 {
						ser.binWidth = fv
					}
					continue
				}
			case "statistics":
				if qm := sc.attrValue("quartileMethod"); qm != "" {
					ser.quartileMethod = qm
				}
			case "visibility":
				ser.hasDataLabels = true
				if v, ok := sc.attrString("value"); ok {
					ser.showVal = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("categoryName"); ok {
					ser.showCat = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("seriesName"); ok {
					ser.showSer = parseXMLBoolAttr(v)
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

// renderCXChartSpace 渲染Office 2016+扩展图表（瀑布/漏斗/箱线/树状/旭日/帕累托/直方/区域地图）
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
		chartDrawTextAligned(cx.title.text, avail.Center().X, avail.Min.Y+th*0.5, "ctr", "mid", rot, fam, sz, bold, italic, col, fonts, &out)
		if !cx.title.overlay {
			avail.Min.Y += th + 2.0
		}
	}
	if cx.legend != nil {
		var entries []chartLegendEntry
		for i, s := range cx.series {
			lbl := s.name
			if lbl == "" {
				lbl = fmt.Sprintf("Series %d", i+1)
			}
			col := chartPaletteColorStyled(i, cx.colorStyle, theme, clrMap, 2)
			if c, has := chartResolveFillColor(s.hasSP, s.spPr, col, theme, clrMap); has {
				col = c
			}
			entries = append(entries, chartLegendEntry{label: lbl, color: col})
		}
		if len(entries) > 0 {
			avail = layoutAndDrawChartLegend(cx.legend, chartTextStyle{}, entries, bounds, avail, theme, clrMap, fonts, &out)
		}
	}
	if cx.plotHasSP {
		chartDrawRectBox(avail, 0, true, cx.plotSP, nil, nil, 0, theme, clrMap, &out)
	}
	first := cx.series[0]
	dt := cx.data[first.dataID]
	if dt == nil && len(cx.dataOrder) > 0 {
		dt = cx.data[cx.dataOrder[0]]
	}
	if dt == nil {
		return out
	}
	switch strings.ToLower(first.layoutID) {
	case "waterfall":
		renderCXWaterfall(first, dt, cx.colorStyle, theme, clrMap, fonts, avail, &out)
	case "funnel":
		renderCXFunnel(first, dt, cx.colorStyle, theme, clrMap, fonts, avail, &out)
	case "boxwhisker":
		renderCXBoxWhisker(cx, theme, clrMap, fonts, avail, &out)
	case "treemap":
		renderCXTreemap(dt, cx.colorStyle, theme, clrMap, fonts, avail, &out)
	case "sunburst":
		renderCXSunburst(dt, cx.colorStyle, theme, clrMap, fonts, avail, &out)
	case "paretoline", "clusteredcolumn", "histogram":
		renderCXHistogramPareto(cx, theme, clrMap, fonts, avail, &out)
	case "regionmap":
		renderCXRegionMap(dt, cx.colorStyle, theme, clrMap, fonts, avail, &out)
	default:
		renderCXHistogramPareto(cx, theme, clrMap, fonts, avail, &out)
	}
	return out
}

// renderCXWaterfall 渲染瀑布图（累计正增柱、负减柱、小计汇总柱及顶部虚线连接线）
// 入参: ser 瀑布图系列配置, dt 关联数据表指针, csColor 配色样式指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXWaterfall(ser cxSeries, dt *cxDataTable, csColor *chartColorStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	n := len(dt.vals)
	if n == 0 {
		return
	}
	starts := make([]float64, n)
	ends := make([]float64, n)
	running := 0.0
	dMin, dMax := 0.0, 0.0
	for i, v := range dt.vals {
		if ser.subtotals[i] {
			starts[i] = 0
			ends[i] = v
			running = v
		} else {
			starts[i] = running
			running += v
			ends[i] = running
		}
		dMin = math.Min(dMin, math.Min(starts[i], ends[i]))
		dMax = math.Max(dMax, math.Max(starts[i], ends[i]))
	}
	sc := computeNiceAxisScale(dMin, dMax, true, nil)
	plotRect := gfxgo.RectXYWH(avail.Min.X+36, avail.Min.Y+10, math.Max(avail.Width()-46, 20), math.Max(avail.Height()-30, 20))
	drawSimpleXYFrame(plotRect, sc, dt.cats, n, theme, clrMap, fonts, out)
	incCol := chartPaletteColorStyled(0, csColor, theme, clrMap, 2)
	decCol := chartPaletteColorStyled(1, csColor, theme, clrMap, 2)
	totCol := chartPaletteColorStyled(2, csColor, theme, clrMap, 2)
	fam := chartResolveDefaultFonts(theme)
	colW := plotRect.Width() / float64(n)
	barW := colW * 0.62
	var connPB gfxgo.PathBuilder
	var prevEndX, prevEndY float64
	for i, v := range dt.vals {
		cx := plotRect.Min.X + (float64(i)+0.5)*colW
		y0 := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(starts[i], sc))
		y1 := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(ends[i], sc))
		rect := gfxgo.Rect{Min: gfxgo.Pt(cx-barW*0.5, math.Min(y0, y1)), Max: gfxgo.Pt(cx+barW*0.5, math.Max(y0, y1))}
		col := incCol
		if ser.subtotals[i] {
			col = totCol
		} else if v < 0 {
			col = decCol
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(rect)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		if i > 0 {
			connPB.MoveTo(gfxgo.Pt(prevEndX, prevEndY))
			connPB.LineTo(gfxgo.Pt(rect.Min.X, y0))
		}
		prevEndX = rect.Max.X
		prevEndY = y1
		if ser.showVal {
			chartDrawTextAligned(formatChartNumber(v, "General"), cx, rect.Min.Y-2.0, "ctr", "bot", 0, fam, chartDefaultLabelPt, false, false, rgb8Color(0x40, 0x40, 0x40), fonts, out)
		}
	}
	if cp := connPB.Build(); !cp.Empty() {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    cp,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Dash: []float64{2.5, 2.0}, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
}

// renderCXFunnel 渲染漏斗图（居中对称梯形与左侧分类、中央数值标签）
// 入参: ser 漏斗图系列配置, dt 关联数据表指针, csColor 配色样式指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXFunnel(ser cxSeries, dt *cxDataTable, csColor *chartColorStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	n := len(dt.vals)
	if n == 0 {
		return
	}
	maxVal := 0.0
	for _, v := range dt.vals {
		if math.Abs(v) > maxVal {
			maxVal = math.Abs(v)
		}
	}
	if maxVal <= 1e-12 {
		return
	}
	fam := chartResolveDefaultFonts(theme)
	labelAreaW := math.Min(80.0, avail.Width()*0.25)
	barArea := gfxgo.RectXYWH(avail.Min.X+labelAreaW, avail.Min.Y+6, math.Max(avail.Width()-labelAreaW-8, 30), math.Max(avail.Height()-12, 20))
	gap := 3.0
	rowH := (barArea.Height() - gap*float64(n-1)) / float64(n)
	cx := barArea.Center().X
	for i, v := range dt.vals {
		topW := barArea.Width() * (math.Abs(v) / maxVal)
		botW := topW
		if i+1 < n {
			botW = barArea.Width() * (math.Abs(dt.vals[i+1]) / maxVal)
		}
		y0 := barArea.Min.Y + float64(i)*(rowH+gap)
		y1 := y0 + rowH
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(cx-topW*0.5, y0))
		pb.LineTo(gfxgo.Pt(cx+topW*0.5, y0))
		pb.LineTo(gfxgo.Pt(cx+botW*0.5, y1))
		pb.LineTo(gfxgo.Pt(cx-botW*0.5, y1))
		pb.Close()
		col := chartPaletteColorStyled(i, csColor, theme, clrMap, 2)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		if i < len(dt.cats) && dt.cats[i] != "" {
			chartDrawTextAligned(dt.cats[i], barArea.Min.X-6.0, (y0+y1)*0.5, "r", "mid", 0, fam, chartDefaultAxisPt, false, false, rgb8Color(0x40, 0x40, 0x40), fonts, out)
		}
		if ser.showVal {
			tc := gfxgo.White
			if colorLuminance(col) >= 0.62 {
				tc = rgb8Color(0x1F, 0x1F, 0x1F)
			}
			chartDrawTextAligned(formatChartNumber(v, "General"), cx, (y0+y1)*0.5, "ctr", "mid", 0, fam, chartDefaultLabelPt, true, false, tc, fonts, out)
		}
	}
}

// renderCXBoxWhisker 渲染箱线图（按分类计算Min/Q1/Median/Q3/Max五数概括、均值标记与离群点）
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXBoxWhisker(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	dt := cx.data[cx.series[0].dataID]
	if dt == nil && len(cx.dataOrder) > 0 {
		dt = cx.data[cx.dataOrder[0]]
	}
	if dt == nil || len(dt.vals) == 0 {
		return
	}
	var catOrder []string
	groups := make(map[string][]float64)
	dMin, dMax := math.Inf(1), math.Inf(-1)
	for i, v := range dt.vals {
		if i < len(dt.valValid) && !dt.valValid[i] {
			continue
		}
		cat := "1"
		if i < len(dt.cats) && dt.cats[i] != "" {
			cat = dt.cats[i]
		}
		if _, exists := groups[cat]; !exists {
			catOrder = append(catOrder, cat)
		}
		groups[cat] = append(groups[cat], v)
		if v < dMin {
			dMin = v
		}
		if v > dMax {
			dMax = v
		}
	}
	if len(catOrder) == 0 {
		return
	}
	sc := computeNiceAxisScale(dMin, dMax, false, nil)
	plotRect := gfxgo.RectXYWH(avail.Min.X+36, avail.Min.Y+10, math.Max(avail.Width()-46, 20), math.Max(avail.Height()-30, 20))
	drawSimpleXYFrame(plotRect, sc, catOrder, len(catOrder), theme, clrMap, fonts, out)
	colW := plotRect.Width() / float64(len(catOrder))
	boxW := math.Min(colW*0.46, 40.0)
	mapY := func(v float64) float64 {
		return plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(v, sc))
	}
	useExclusive := strings.EqualFold(cx.series[0].quartileMethod, "exclusive")
	for i, cat := range catOrder {
		vals := append([]float64(nil), groups[cat]...)
		sort.Float64s(vals)
		q1 := chartPercentileWithMode(vals, 0.25, useExclusive)
		med := chartPercentileWithMode(vals, 0.50, useExclusive)
		q3 := chartPercentileWithMode(vals, 0.75, useExclusive)
		iqr := q3 - q1
		lowFence := q1 - 1.5*iqr
		highFence := q3 + 1.5*iqr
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
		col := chartPaletteColorStyled(i, cx.colorStyle, theme, clrMap, 2)
		strokeCol := adjustColorForGeomFillMode(col, "darkenLess")
		cxPos := plotRect.Min.X + (float64(i)+0.5)*colW
		yMin, yQ1, yMed, yQ3, yMax := mapY(wMin), mapY(q1), mapY(med), mapY(q3), mapY(wMax)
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
		boxRect := gfxgo.Rect{Min: gfxgo.Pt(cxPos-boxW*0.5, math.Min(yQ3, yQ1)), Max: gfxgo.Pt(cxPos+boxW*0.5, math.Max(yQ3, yQ1))}
		var boxPB gfxgo.PathBuilder
		boxPB.AddRect(boxRect)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     boxPB.Build(),
				Fill:     SolidScenePaint(col),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(strokeCol), Width: 1.0, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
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
		drawChartMarker("x", gfxgo.Pt(cxPos, mapY(mean)), 4.0, gfxgo.White, strokeCol, 0, out)
		for _, ov := range outliers {
			drawChartMarker("circle", gfxgo.Pt(cxPos, mapY(ov)), 3.5, col, strokeCol, 0.6, out)
		}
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

// renderCXTreemap 按面积比例二分递归算法渲染树状图（Treemap）
// 入参: dt 关联数据表指针, csColor 配色样式指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXTreemap(dt *cxDataTable, csColor *chartColorStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	type tmItem struct {
		label string
		val   float64
		idx   int
	}
	var items []tmItem
	for i, v := range dt.vals {
		if v <= 0 {
			continue
		}
		lbl := strconv.Itoa(i + 1)
		if i < len(dt.cats) && dt.cats[i] != "" {
			lbl = dt.cats[i]
		}
		items = append(items, tmItem{label: lbl, val: v, idx: i})
	}
	if len(items) == 0 {
		return
	}
	sort.SliceStable(items, func(i, j int) bool { return items[i].val > items[j].val })
	fam := chartResolveDefaultFonts(theme)
	var split func(list []tmItem, r gfxgo.Rect)
	split = func(list []tmItem, r gfxgo.Rect) {
		if len(list) == 0 || r.Width() <= 1 || r.Height() <= 1 {
			return
		}
		if len(list) == 1 {
			it := list[0]
			col := chartPaletteColorStyled(it.idx, csColor, theme, clrMap, 2)
			var pb gfxgo.PathBuilder
			pb.AddRect(r)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     pb.Build(),
					Fill:     SolidScenePaint(col),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.2, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			if r.Width() > 18 && r.Height() > 12 {
				tc := gfxgo.White
				if colorLuminance(col) >= 0.62 {
					tc = rgb8Color(0x1F, 0x1F, 0x1F)
				}
				chartDrawTextAligned(it.label, r.Center().X, r.Center().Y, "ctr", "mid", 0, fam, math.Min(chartDefaultLabelPt+1, r.Height()*0.32), true, false, tc, fonts, out)
			}
			return
		}
		total := 0.0
		for _, it := range list {
			total += it.val
		}
		half := total * 0.5
		acc := 0.0
		cut := 1
		for i, it := range list {
			acc += it.val
			if acc >= half && i+1 < len(list) {
				cut = i + 1
				break
			}
		}
		leftSum := 0.0
		for _, it := range list[:cut] {
			leftSum += it.val
		}
		ratio := clamp01(leftSum / math.Max(total, 1e-12))
		if r.Width() >= r.Height() {
			w1 := r.Width() * ratio
			split(list[:cut], gfxgo.RectXYWH(r.Min.X, r.Min.Y, w1, r.Height()))
			split(list[cut:], gfxgo.RectXYWH(r.Min.X+w1, r.Min.Y, r.Width()-w1, r.Height()))
		} else {
			h1 := r.Height() * ratio
			split(list[:cut], gfxgo.RectXYWH(r.Min.X, r.Min.Y, r.Width(), h1))
			split(list[cut:], gfxgo.RectXYWH(r.Min.X, r.Min.Y+h1, r.Width(), r.Height()-h1))
		}
	}
	split(items, avail)
}

// renderCXSunburst 渲染多层级同心圆环旭日图（Sunburst）
// 入参: dt 关联数据表指针, csColor 配色样式指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXSunburst(dt *cxDataTable, csColor *chartColorStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	n := len(dt.vals)
	if n == 0 {
		return
	}
	total := 0.0
	for _, v := range dt.vals {
		total += math.Abs(v)
	}
	if total <= 1e-12 {
		return
	}
	cx, cy := avail.Center().X, avail.Center().Y
	maxR := math.Max(math.Min(avail.Width(), avail.Height())*0.46, 18)
	levels := dt.catLevels
	if len(levels) == 0 {
		levels = [][]string{dt.cats}
	}
	numRings := len(levels)
	if numRings > 4 {
		numRings = 4
	}
	ringStart := maxR * 0.24
	ringW := (maxR - ringStart) / float64(numRings)
	fam := chartResolveDefaultFonts(theme)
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
				lbl = labels[i]
			}
			j := i + 1
			if lv < numRings-1 && lbl != "" {
				for j < n && j < len(labels) && labels[j] == lbl {
					j++
				}
			}
			segSum := 0.0
			for k := i; k < j; k++ {
				segSum += math.Abs(dt.vals[k])
			}
			sw := 2 * math.Pi * (segSum / total)
			col := chartPaletteColorStyled(i, csColor, theme, clrMap, 2)
			if lv > 0 {
				col = applyDMLColorMods(col, []dmlColorMod{{Kind: dmlModTint, Value: 1.0 - float64(lv)*0.18}})
			}
			p := buildPieSlicePath(cx, cy, rOut, rOut, innerRatio, curAng, sw)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     p,
					Fill:     SolidScenePaint(col),
					FillRule: gfxgo.FillEvenOdd,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.9, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			if lbl != "" && sw > 0.28 {
				midA := curAng + sw*0.5
				mr := (rIn + rOut) * 0.5
				tc := gfxgo.White
				if colorLuminance(col) >= 0.62 {
					tc = rgb8Color(0x1F, 0x1F, 0x1F)
				}
				chartDrawTextAligned(lbl, cx+mr*math.Cos(midA), cy+mr*math.Sin(midA), "ctr", "mid", 0, fam, chartDefaultLabelPt*0.9, false, false, tc, fonts, out)
			}
			curAng += sw
			i = j
		}
	}
}

// renderCXHistogramPareto 渲染直方图、簇状扩展柱图以及带右侧累计百分比轴的帕累托折线图
// 入参: cx 扩展图表空间模型指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXHistogramPareto(cx *cxChartSpace, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	if len(cx.series) == 0 {
		return
	}
	first := cx.series[0]
	dt := cx.data[first.dataID]
	if dt == nil && len(cx.dataOrder) > 0 {
		dt = cx.data[cx.dataOrder[0]]
	}
	if dt == nil || len(dt.vals) == 0 {
		return
	}
	isPareto := strings.EqualFold(first.layoutID, "paretoLine")
	for _, s := range cx.series {
		if strings.EqualFold(s.layoutID, "paretoLine") {
			isPareto = true
		}
	}
	isHist := strings.EqualFold(first.layoutID, "histogram") || isPareto
	vals := append([]float64(nil), dt.vals...)
	var cats []string
	if isHist && !isPareto && len(dt.cats) == 0 && (first.binCount > 0 || first.binWidth > 0) && len(vals) > 0 {
		minV, maxV := vals[0], vals[0]
		for _, v := range vals[1:] {
			if v < minV {
				minV = v
			}
			if v > maxV {
				maxV = v
			}
		}
		bins := first.binCount
		bw := first.binWidth
		if bw > 0 {
			bins = int(math.Ceil((maxV - minV) / bw))
			if bins < 1 {
				bins = 1
			}
			if bins > 50 {
				bins = 50
			}
		} else {
			if bins < 1 {
				bins = 1
			}
			if bins > 50 {
				bins = 50
			}
			span := maxV - minV
			if span <= 1e-12 {
				span = 1
			}
			bw = span / float64(bins)
		}
		counts := make([]float64, bins)
		binCats := make([]string, bins)
		for b := 0; b < bins; b++ {
			lo := minV + float64(b)*bw
			hi := lo + bw
			binCats[b] = fmt.Sprintf("[%s,%s]", formatChartNumber(lo, "General"), formatChartNumber(hi, "General"))
		}
		for _, v := range vals {
			bi := int(math.Floor((v - minV) / bw))
			if bi < 0 {
				bi = 0
			}
			if bi >= bins {
				bi = bins - 1
			}
			counts[bi]++
		}
		vals = counts
		cats = binCats
	}
	n := len(vals)
	if len(cats) == 0 {
		cats = make([]string, n)
		for i := 0; i < n; i++ {
			if i < len(dt.cats) && dt.cats[i] != "" {
				cats[i] = dt.cats[i]
			} else {
				cats[i] = strconv.Itoa(i + 1)
			}
		}
	}
	if isPareto {
		order := make([]int, n)
		for i := range order {
			order[i] = i
		}
		sort.SliceStable(order, func(i, j int) bool { return vals[order[i]] > vals[order[j]] })
		sv := make([]float64, n)
		sc := make([]string, n)
		for i, idx := range order {
			sv[i] = vals[idx]
			sc[i] = cats[idx]
		}
		vals, cats = sv, sc
	}
	dMin, dMax := 0.0, 0.0
	total := 0.0
	for _, v := range vals {
		if v < dMin {
			dMin = v
		}
		if v > dMax {
			dMax = v
		}
		total += math.Abs(v)
	}
	sc := computeNiceAxisScale(dMin, dMax, true, nil)
	rightPad := 12.0
	if isPareto {
		rightPad = 36.0
	}
	plotRect := gfxgo.RectXYWH(avail.Min.X+36, avail.Min.Y+10, math.Max(avail.Width()-36-rightPad, 20), math.Max(avail.Height()-30, 20))
	drawSimpleXYFrame(plotRect, sc, cats, n, theme, clrMap, fonts, out)
	colW := plotRect.Width() / float64(n)
	barW := colW * 0.65
	if isHist {
		barW = colW * 0.94
	}
	barCol := chartPaletteColorStyled(0, cx.colorStyle, theme, clrMap, 2)
	lineCol := chartPaletteColorStyled(1, cx.colorStyle, theme, clrMap, 2)
	zeroY := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(0, sc))
	var paretoPts []gfxgo.Point
	cum := 0.0
	for i, v := range vals {
		cxPos := plotRect.Min.X + (float64(i)+0.5)*colW
		y1 := plotRect.Max.Y - plotRect.Height()*clamp01(mapChartAxisNorm(v, sc))
		r := gfxgo.Rect{Min: gfxgo.Pt(cxPos-barW*0.5, math.Min(zeroY, y1)), Max: gfxgo.Pt(cxPos+barW*0.5, math.Max(zeroY, y1))}
		var pb gfxgo.PathBuilder
		pb.AddRect(r)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     pb.Build(),
				Fill:     SolidScenePaint(barCol),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.6, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		if isPareto && total > 1e-12 {
			cum += math.Abs(v)
			py := plotRect.Max.Y - plotRect.Height()*clamp01(cum/total)
			paretoPts = append(paretoPts, gfxgo.Pt(cxPos, py))
		}
	}
	if isPareto && len(paretoPts) >= 2 {
		var lpb gfxgo.PathBuilder
		lpb.MoveTo(paretoPts[0])
		for i := 1; i < len(paretoPts); i++ {
			lpb.LineTo(paretoPts[i])
		}
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    lpb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(lineCol), Width: 1.8, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		for _, pt := range paretoPts {
			drawChartMarker("circle", pt, 4.0, lineCol, gfxgo.White, 0.5, out)
		}
		fam := chartResolveDefaultFonts(theme)
		for _, p := range []float64{0, 0.25, 0.5, 0.75, 1.0} {
			y := plotRect.Max.Y - plotRect.Height()*p
			chartDrawTextAligned(formatChartNumber(p, "0%"), plotRect.Max.X+5.0, y, "l", "mid", 0, fam, chartDefaultAxisPt, false, false, rgb8Color(0x59, 0x59, 0x59), fonts, out)
		}
	}
}

// renderCXRegionMap 渲染着色区域地图的基础热力分块卡片矩阵与连续色带图例
// 入参: dt 关联数据表指针, csColor 配色样式指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, avail 可用绘图矩形, out 场景元素输出切片指针
func renderCXRegionMap(dt *cxDataTable, csColor *chartColorStyle, theme *themeData, clrMap map[string]string, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	n := len(dt.vals)
	if n == 0 {
		return
	}
	dMin, dMax := dt.vals[0], dt.vals[0]
	for _, v := range dt.vals {
		if v < dMin {
			dMin = v
		}
		if v > dMax {
			dMax = v
		}
	}
	span := dMax - dMin
	if span <= 1e-12 {
		span = 1
	}
	baseCol := chartPaletteColorStyled(0, csColor, theme, clrMap, 2)
	lightCol := applyDMLColorMods(baseCol, []dmlColorMod{{Kind: dmlModTint, Value: 0.20}})
	gridArea := gfxgo.RectXYWH(avail.Min.X+4, avail.Min.Y+4, math.Max(avail.Width()-46, 30), math.Max(avail.Height()-8, 20))
	cols := int(math.Ceil(math.Sqrt(float64(n))))
	rows := int(math.Ceil(float64(n) / float64(cols)))
	gap := 4.0
	cw := (gridArea.Width() - gap*float64(cols-1)) / float64(cols)
	ch := (gridArea.Height() - gap*float64(rows-1)) / float64(rows)
	fam := chartResolveDefaultFonts(theme)
	for i, v := range dt.vals {
		t := clamp01((v - dMin) / span)
		col := gfxgo.Color{
			R: float32(float64(lightCol.R)*(1-t) + float64(baseCol.R)*t),
			G: float32(float64(lightCol.G)*(1-t) + float64(baseCol.G)*t),
			B: float32(float64(lightCol.B)*(1-t) + float64(baseCol.B)*t),
			A: 1,
		}
		r := i / cols
		c := i % cols
		rect := gfxgo.RectXYWH(gridArea.Min.X+float64(c)*(cw+gap), gridArea.Min.Y+float64(r)*(ch+gap), cw, ch)
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, 3.0),
				Fill:     SolidScenePaint(col),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(col) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		lbl := strconv.Itoa(i + 1)
		if i < len(dt.cats) && dt.cats[i] != "" {
			lbl = dt.cats[i]
		}
		chartDrawTextAligned(lbl+"\n"+formatChartNumber(v, "General"), rect.Center().X, rect.Center().Y, "ctr", "mid", 0, fam, chartDefaultLabelPt, false, false, tc, fonts, out)
	}
	barRect := gfxgo.RectXYWH(avail.Max.X-24, avail.Min.Y+14, 10, math.Max(avail.Height()-28, 20))
	var bpb gfxgo.PathBuilder
	bpb.AddRect(barRect)
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     bpb.Build(),
			Fill:     LinearScenePaint(gfxgo.Pt(barRect.Min.X, barRect.Max.Y), gfxgo.Pt(barRect.Min.X, barRect.Min.Y), []SceneGradientStop{{Offset: 0, Color: lightCol}, {Offset: 1, Color: baseCol}}),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
	chartDrawTextAligned(formatChartNumber(dMax, "General"), barRect.Center().X, barRect.Min.Y-2.0, "ctr", "bot", 0, fam, chartDefaultLabelPt*0.85, false, false, rgb8Color(0x59, 0x59, 0x59), fonts, out)
	chartDrawTextAligned(formatChartNumber(dMin, "General"), barRect.Center().X, barRect.Max.Y+2.0, "ctr", "top", 0, fam, chartDefaultLabelPt*0.85, false, false, rgb8Color(0x59, 0x59, 0x59), fonts, out)
}

// drawSimpleXYFrame 为扩展图表绘制简洁Y轴水平网格线、XY轴线与刻度标签
// 入参: plotRect 绘图区矩形, ySc Y轴刻度结构, cats 分类标签列表, nCat 分类总数, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func drawSimpleXYFrame(plotRect gfxgo.Rect, ySc chartAxisScale, cats []string, nCat int, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	fam := chartResolveDefaultFonts(theme)
	txtCol := rgb8Color(0x59, 0x59, 0x59)
	var gridPB gfxgo.PathBuilder
	for _, tv := range ySc.ticks {
		t := clamp01(mapChartAxisNorm(tv, ySc))
		y := plotRect.Max.Y - plotRect.Height()*t
		gridPB.MoveTo(gfxgo.Pt(plotRect.Min.X, y))
		gridPB.LineTo(gfxgo.Pt(plotRect.Max.X, y))
		chartDrawTextAligned(formatChartNumber(tv, "General"), plotRect.Min.X-4.0, y, "r", "mid", 0, fam, chartDefaultAxisPt, false, false, txtCol, fonts, out)
	}
	if gp := gridPB.Build(); !gp.Empty() {
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    gp,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xE0, 0xE0, 0xE0)), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
	var axPB gfxgo.PathBuilder
	axPB.MoveTo(gfxgo.Pt(plotRect.Min.X, plotRect.Min.Y))
	axPB.LineTo(gfxgo.Pt(plotRect.Min.X, plotRect.Max.Y))
	axPB.LineTo(gfxgo.Pt(plotRect.Max.X, plotRect.Max.Y))
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    axPB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x89, 0x89, 0x89)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	if nCat > 0 {
		colW := plotRect.Width() / float64(nCat)
		for i := 0; i < nCat; i++ {
			lbl := strconv.Itoa(i + 1)
			if i < len(cats) && cats[i] != "" {
				lbl = cats[i]
			}
			chartDrawTextAligned(lbl, plotRect.Min.X+(float64(i)+0.5)*colW, plotRect.Max.Y+4.0, "ctr", "top", 0, fam, chartDefaultAxisPt, false, false, txtCol, fonts, out)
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
	if nSer == 0 || nCat == 0 {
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
		renderSurface2DContour(cs, pl, grid, cats, vMin, vMax, edges, colors, fam, axSz, axBold, axItalic, axCol, fonts, workAvail, out)
		return
	}
	renderSurface3DMesh(cs, pl, grid, cats, vMin, vMax, edges, colors, numFmt, fam, axSz, axBold, axItalic, axCol, fonts, workAvail, out)
}

// renderSurface2DContour 渲染二维俯视曲面等高线色带图与线框图
// 入参: cs 图表空间模型指针, pl 曲面子图指针, grid 二维高度矩阵, cats 分类标签列表, vMin 最小值, vMax 最大值, edges 色带区间边界, colors 色带颜色列表, fam 字体三槽, axSz 轴字号, axBold 轴加粗, axItalic 轴斜体, axCol 轴颜色, fonts 字体目录, avail 可用矩形, out 场景元素输出切片指针
func renderSurface2DContour(cs *chartSpace, pl *chartPlot, grid [][]float64, cats []string, vMin, vMax float64, edges []float64, colors []gfxgo.Color, fam chartFontTriple, axSz float64, axBold, axItalic bool, axCol gfxgo.Color, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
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
	chartDrawRectBox(plotRect, 0, cs.plotHasSP, cs.plotSP, nil, nil, 0, nil, nil, out)
	nxCells := max(nCat-1, 1)
	nyCells := max(nSer-1, 1)
	subDiv := 4
	if nxCells*nyCells > 64 {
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
// 入参: cs 图表空间模型指针, pl 曲面子图指针, grid 二维高度矩阵, cats 分类标签列表, vMin 最小值, vMax 最大值, edges 色带区间边界, colors 色带颜色列表, numFmt 数值格式, fam 字体三槽, axSz 轴字号, axBold 轴加粗, axItalic 轴斜体, axCol 轴颜色, fonts 字体目录, avail 可用矩形, out 场景元素输出切片指针
func renderSurface3DMesh(cs *chartSpace, pl *chartPlot, grid [][]float64, cats []string, vMin, vMax float64, edges []float64, colors []gfxgo.Color, numFmt string, fam chartFontTriple, axSz float64, axBold, axItalic bool, axCol gfxgo.Color, fonts *fontCatalog, avail gfxgo.Rect, out *[]SceneElement) {
	nSer := len(grid)
	nCat := len(grid[0])
	rotXDeg := 18.0
	rotYDeg := 24.0
	persp := 0.0
	hRatio := 1.0
	dRatio := 1.0
	if cs.view3D != nil {
		if cs.view3D.rotX != 0 {
			rotXDeg = float64(cs.view3D.rotX)
		}
		if cs.view3D.rotY != 0 {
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
		y2 := y*cosX - z1*sinX
		z2 := y*sinX + z1*cosX
		scale := 1.0
		if persp > 0.01 {
			camDist := 3.6 - persp*1.4
			if camDist-z2 > 0.4 {
				scale = camDist / (camDist - z2)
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
	b000, _ := project(0, 0, 0)
	b100, _ := project(1, 0, 0)
	b101, _ := project(1, 0, 1)
	b001, _ := project(0, 0, 1)
	b010, _ := project(0, 1, 0)
	b011, _ := project(0, 1, 1)
	b111, _ := project(1, 1, 1)
	drawWallQuad(b000, b100, b101, b001, rgb8Color(0xF5, 0xF5, 0xF5))
	drawWallQuad(b001, b101, b111, b011, rgb8Color(0xFA, 0xFA, 0xFA))
	drawWallQuad(b000, b001, b011, b010, rgb8Color(0xF0, 0xF0, 0xF0))
	var wallGridPB gfxgo.PathBuilder
	for _, tv := range edges {
		ny := clamp01((tv - vMin) / (vMax - vMin))
		pL0, _ := project(0, ny, 0)
		pL1, _ := project(0, ny, 1)
		pR1, _ := project(1, ny, 1)
		wallGridPB.MoveTo(pL0)
		wallGridPB.LineTo(pL1)
		wallGridPB.LineTo(pR1)
		chartDrawTextAligned(formatChartNumberWithDate1904(tv, numFmt, cs.date1904), pL0.X-4.0, pL0.Y, "r", "mid", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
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
	type surfQuad struct {
		pts   [4]gfxgo.Point
		depth float64
		col   gfxgo.Color
	}
	nxCells := max(nCat-1, 1)
	nyCells := max(nSer-1, 1)
	quads := make([]surfQuad, 0, nxCells*nyCells)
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
		p, _ := project(u, 0, 0)
		chartDrawTextAligned(lbl, p.X, p.Y+5.0, "ctr", "top", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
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
		p, _ := project(1, 0, w)
		chartDrawTextAligned(lbl, p.X+5.0, p.Y+2.0, "l", "mid", 0, fam, axSz*0.9, axBold, axItalic, axCol, fonts, out)
	}
}
