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
	"crypto/sha256"
	"errors"
	"fmt"
	"math"
	"path"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// SmartArt降级拓扑布局类型枚举
const (
	smartArtLayoutList smartArtLayoutKind = iota
	smartArtLayoutProcess
	smartArtLayoutChevron
	smartArtLayoutTimeline
	smartArtLayoutSnake
	smartArtLayoutHierarchy
	smartArtLayoutHorizHierarchy
	smartArtLayoutHangingOrgChart
	smartArtLayoutCycle
	smartArtLayoutRadial
	smartArtLayoutMatrix
	smartArtLayoutPyramid
	smartArtLayoutVenn
	smartArtLayoutFunnel
	smartArtLayoutBullseye
	smartArtLayoutPicture
)

// SmartArt默认文本内边距、排版与递归预算上限常量
const (
	smartArtDefaultInsetLR  = 5.4
	smartArtDefaultInsetTB  = 3.6
	smartArtDefaultFontPt   = 11.0
	smartArtLineHeightRatio = 1.22
	smartArtMaxDepth        = 128
	smartArtMaxAutoNum      = 1<<30 - 1
	smartArtMaxRomanAutoNum = 3999
	dgmMaxTotalBoxNodes     = 16384
	dgmMaxAxisSteps         = 64
	dgmMaxAxisResults       = dgmMaxTotalBoxNodes
	smartArtCTData          = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"
	smartArtCTLayout        = "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"
	smartArtCTQuickStyle    = "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"
	smartArtCTColors        = "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"
	smartArtCTDrawing       = "application/vnd.ms-office.drawingml.diagramDrawing+xml"
)

// smartArtAccentSlots 定义SmartArt缺失颜色部件时的默认主题强调色槽位循环序列
var smartArtAccentSlots = [6]string{"accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}

// smartArtLayoutURIMap 维护ECMA-376与Microsoft Office标准SmartArt layoutDef URI短名到布局类型的精确映射表
var smartArtLayoutURIMap = map[string]smartArtLayoutKind{
	"list":                       smartArtLayoutList,
	"vlist1":                     smartArtLayoutList,
	"vlist2":                     smartArtLayoutList,
	"vlist3":                     smartArtLayoutList,
	"vlist4":                     smartArtLayoutList,
	"vlist5":                     smartArtLayoutList,
	"vlist6":                     smartArtLayoutList,
	"hlist1":                     smartArtLayoutList,
	"hlist2":                     smartArtLayoutList,
	"hlist3":                     smartArtLayoutList,
	"hlist4":                     smartArtLayoutList,
	"hlist6":                     smartArtLayoutList,
	"hlist7":                     smartArtLayoutList,
	"hlist9":                     smartArtLayoutList,
	"blist1":                     smartArtLayoutList,
	"blist2":                     smartArtLayoutList,
	"blist3":                     smartArtLayoutList,
	"process":                    smartArtLayoutProcess,
	"process1":                   smartArtLayoutProcess,
	"process2":                   smartArtLayoutProcess,
	"process3":                   smartArtLayoutProcess,
	"process4":                   smartArtLayoutProcess,
	"process5":                   smartArtLayoutProcess,
	"hprocess1":                  smartArtLayoutProcess,
	"hprocess2":                  smartArtLayoutProcess,
	"hprocess3":                  smartArtLayoutProcess,
	"hprocess4":                  smartArtLayoutProcess,
	"hprocess6":                  smartArtLayoutProcess,
	"hprocess7":                  smartArtLayoutProcess,
	"hprocess9":                  smartArtLayoutProcess,
	"hprocess10":                 smartArtLayoutProcess,
	"chevron":                    smartArtLayoutChevron,
	"chevron1":                   smartArtLayoutChevron,
	"chevron2":                   smartArtLayoutChevron,
	"arrowprocess":               smartArtLayoutChevron,
	"arrow1":                     smartArtLayoutChevron,
	"arrow2":                     smartArtLayoutChevron,
	"arrow3":                     smartArtLayoutChevron,
	"arrow4":                     smartArtLayoutChevron,
	"timeline":                   smartArtLayoutTimeline,
	"basictimeline":              smartArtLayoutTimeline,
	"circleaccenttimeline":       smartArtLayoutTimeline,
	"accentedtimeline":           smartArtLayoutTimeline,
	"snake":                      smartArtLayoutSnake,
	"snakeprocess":               smartArtLayoutSnake,
	"bendingprocess":             smartArtLayoutSnake,
	"basicbendingprocess":        smartArtLayoutSnake,
	"repeatingbendingprocess":    smartArtLayoutSnake,
	"vprocess5":                  smartArtLayoutSnake,
	"vprocess6":                  smartArtLayoutSnake,
	"hierarchy":                  smartArtLayoutHierarchy,
	"hierarchy1":                 smartArtLayoutHierarchy,
	"hierarchy2":                 smartArtLayoutHierarchy,
	"hierarchy5":                 smartArtLayoutHierarchy,
	"orgchart":                   smartArtLayoutHierarchy,
	"orgchart1":                  smartArtLayoutHierarchy,
	"nameandtitleorgchart":       smartArtLayoutHierarchy,
	"horizontalhierarchy":        smartArtLayoutHorizHierarchy,
	"horizhierarchy":             smartArtLayoutHorizHierarchy,
	"hhierarchy":                 smartArtLayoutHorizHierarchy,
	"hierarchy3":                 smartArtLayoutHorizHierarchy,
	"hierarchy4":                 smartArtLayoutHorizHierarchy,
	"horizontallabeledhierarchy": smartArtLayoutHorizHierarchy,
	"tablehierarchy":             smartArtLayoutHorizHierarchy,
	"hangingorgchart":            smartArtLayoutHangingOrgChart,
	"orgcharthanging":            smartArtLayoutHangingOrgChart,
	"hierarchyhanging":           smartArtLayoutHangingOrgChart,
	"hanging":                    smartArtLayoutHangingOrgChart,
	"cycle":                      smartArtLayoutCycle,
	"cycle1":                     smartArtLayoutCycle,
	"cycle2":                     smartArtLayoutCycle,
	"cycle3":                     smartArtLayoutCycle,
	"cycle4":                     smartArtLayoutCycle,
	"cycle5":                     smartArtLayoutCycle,
	"cycle6":                     smartArtLayoutCycle,
	"cycle7":                     smartArtLayoutCycle,
	"cycle8":                     smartArtLayoutCycle,
	"radial":                     smartArtLayoutRadial,
	"radial1":                    smartArtLayoutRadial,
	"radial2":                    smartArtLayoutRadial,
	"radial3":                    smartArtLayoutRadial,
	"radial4":                    smartArtLayoutRadial,
	"radial5":                    smartArtLayoutRadial,
	"radial6":                    smartArtLayoutRadial,
	"matrix":                     smartArtLayoutMatrix,
	"matrix1":                    smartArtLayoutMatrix,
	"matrix2":                    smartArtLayoutMatrix,
	"matrix3":                    smartArtLayoutMatrix,
	"grid":                       smartArtLayoutMatrix,
	"pyramid":                    smartArtLayoutPyramid,
	"pyramid1":                   smartArtLayoutPyramid,
	"pyramid2":                   smartArtLayoutPyramid,
	"pyramid3":                   smartArtLayoutPyramid,
	"pyramid4":                   smartArtLayoutPyramid,
	"venn":                       smartArtLayoutVenn,
	"venn1":                      smartArtLayoutVenn,
	"venn2":                      smartArtLayoutVenn,
	"venn3":                      smartArtLayoutVenn,
	"venn4":                      smartArtLayoutVenn,
	"funnel":                     smartArtLayoutFunnel,
	"funnel1":                    smartArtLayoutFunnel,
	"invertedpyramid":            smartArtLayoutFunnel,
	"bullseye":                   smartArtLayoutBullseye,
	"target":                     smartArtLayoutBullseye,
	"target1":                    smartArtLayoutBullseye,
	"target2":                    smartArtLayoutBullseye,
	"target3":                    smartArtLayoutBullseye,
	"concentric":                 smartArtLayoutBullseye,
	"relationship":               smartArtLayoutBullseye,
	"picture":                    smartArtLayoutPicture,
	"picturelist":                smartArtLayoutPicture,
	"piclist1":                   smartArtLayoutPicture,
	"piclist2":                   smartArtLayoutPicture,
	"photo":                      smartArtLayoutPicture,
}

// smartArtLayoutKind 表示SmartArt语义拓扑降级布局模式
type smartArtLayoutKind uint8

// SmartArtParts 保存自包含SmartArt图示的全部XML部件与内嵌图片资源
type SmartArtParts struct {
	DataXML       []byte
	LayoutXML     []byte
	QuickStyleXML []byte
	ColorXML      []byte
	DrawingXML    []byte
	Images        map[string][]byte
	ImageRels     map[string]string
}

// SmartArtNode 表示结构化SmartArt图示中的单个层次节点（含标题、要点文本、可选富文本段落、可选图片与子节点）
type SmartArtNode struct {
	ID          string
	Text        string
	Details     []string
	Paragraphs  []SlideParagraph
	ImageData   []byte
	ImageFormat string
	IsAssistant bool
	Children    []*SmartArtNode
	origSpPrXML []byte
	origText    string
	origDetails []string
	hasOrigText bool
}

// SmartArtModel 提供构建与编辑结构化SmartArt图示的公开数据模型
type SmartArtModel struct {
	LayoutID          string
	ColorScheme       []gfxgo.Color
	Width             float64
	Height            float64
	Nodes             []*SmartArtNode
	nextID            int
	origLayoutID      string
	origLayoutXML     []byte
	origColorScheme   []gfxgo.Color
	origColorXML      []byte
	origQuickStyleXML []byte
	origQSTypeID      string
	origCSTypeID      string
}

// dmlDiagramRelIDs 保存DrawingML SmartArt图形关联的五类OPC关系标识
type dmlDiagramRelIDs struct {
	DataRID       string
	LayoutRID     string
	QuickStyleRID string
	ColorRID      string
	DrawingRID    string
}

// smartArtStyleRef 保存<dsp:style>中引用的线条、填充与文字主题颜色规格
type smartArtStyleRef struct {
	lnIdx     int
	lnColor   dmlColorSpec
	fillIdx   int
	fillColor dmlColorSpec
	fontColor dmlColorSpec
}

// smartArtTextRun 表示SmartArt文本框内的单个带格式文本片段（支持完整富文本、填充、描边、高亮、上下标、特效、超链接、制表符与OMML数学公式）
type smartArtTextRun struct {
	text           string
	fontSize       float64
	fontFamily     string
	fontEA         string
	fontCS         string
	lang           string
	bold           bool
	italic         bool
	underline      bool
	underlineStyle string
	hasULColor     bool
	ulColor        dmlColorSpec
	strike         bool
	doubleStrike   bool
	baseline       float64
	charSpacing    float64
	cap            string
	rtl            bool
	hasRTL         bool
	hasColor       bool
	color          dmlColorSpec
	hasFill        bool
	fill           dmlFill
	hasStroke      bool
	stroke         dmlStroke
	hasHighlight   bool
	highlight      dmlColorSpec
	hasEffects     bool
	effects        dmlEffects
	linkURI        string
	linkRID        string
	isTab          bool
	omml           *ommlNode
}

// smartArtTextPara 表示SmartArt文本框内的单个段落（支持项目符号、图片项目符号、自动编号、制表位、禁则/悬挂标点、缩进与行距）
type smartArtTextPara struct {
	align          string
	hasAlign       bool
	rtl            bool
	lvl            int
	bullet         string
	buAutoNum      string
	buStartAt      int
	buFont         string
	hasBuColor     bool
	buColor        dmlColorSpec
	buSizePct      float64
	buSizePts      float64
	buBlipRID      string
	hasBuNone      bool
	runs           []smartArtTextRun
	defFontSize    float64
	defFontFamily  string
	defFontEA      string
	defFontCS      string
	defLang        string
	defBold        bool
	defItalic      bool
	hasDefColor    bool
	defColor       dmlColorSpec
	tabStops       []SlideTabStop
	defTabSize     float64
	indentLeft     float64
	indentRight    float64
	firstLine      float64
	hangingPunct   bool
	hasEALnBrk     bool
	eaLnBrk        bool
	latinLnBrk     bool
	lineSpacing    float64
	lineSpacingPts float64
	spaceBefore    float64
	spaceAfter     float64
}

// smartArtTextBody 表示SmartArt形状内部<dsp:txBody>的边距、对齐、竖排模式、分栏、自适应、艺术字变形、同级缩放上限与段落列表
type smartArtTextBody struct {
	lIns         float64
	tIns         float64
	rIns         float64
	bIns         float64
	anchor       string
	anchorCtr    bool
	wrap         bool
	rot          float64
	vert         string
	upright      bool
	numCol       int
	spcCol       float64
	rtlCol       bool
	spcFirstLast bool
	vertOverflow string
	horzOverflow string
	autoFit      string
	fontScale    float64
	hasFontScale bool
	lnSpcRed     float64
	hasLnSpcRed  bool
	textWarp     string
	textWarpAdj  map[string]float64
	maxScale     float64
	paras        []smartArtTextPara
}

// smartArtDrawNode 表示<dsp:spTree>中解析出的形状、连接线或组合节点
type smartArtDrawNode struct {
	isGroup   bool
	isCxn     bool
	spPr      dmlShapeProps
	style     smartArtStyleRef
	hasTxXfrm bool
	txXfrm    dmlTransform
	txBody    *smartArtTextBody
	children  []*smartArtDrawNode
}

// smartArtDataNode 表示diagrams/dataN.xml数据模型中的逻辑节点树项（保留原始<dgm:t>富文本与图形属性）
type smartArtDataNode struct {
	id       string
	kind     string
	text     string
	lines    []string
	txBody   *smartArtTextBody
	blipRID  string
	hasSP    bool
	spPr     dmlShapeProps
	rawSpPr  []byte
	parent   *smartArtDataNode
	ordInSib int
	transSrc *smartArtDataNode
	transDst *smartArtDataNode
	children []*smartArtDataNode
}

// smartArtCardSpec 描述降级布局同级卡片同步字号计算所需的文本、节点富文本与目标矩形
type smartArtCardSpec struct {
	title           string
	details         []string
	node            *smartArtDataNode
	includeChildren bool
	rect            gfxgo.Rect
	center          bool
}

// smartArtConnEdge 表示diagrams/dataN.xml中的父子连接边与兄弟排序序号
type smartArtConnEdge struct {
	srcID  string
	destID string
	ord    int
}

// smartArtColorList 表示colors*.xml单个颜色列表及其着色方法(cycle/repeat/span)
type smartArtColorList struct {
	meth   string
	colors []gfxgo.Color
}

// smartArtColorStyleLabel 表示colors*.xml中单个styleLbl节点的填充、描边与文字配色定义
type smartArtColorStyleLabel struct {
	name   string
	fill   smartArtColorList
	line   smartArtColorList
	txFill smartArtColorList
}

// smartArtColorTheme 表示完整解析后的diagrams/colors*.xml多标签配色方案
type smartArtColorTheme struct {
	labels  map[string]*smartArtColorStyleLabel
	defFill smartArtColorList
}

// smartArtQuickStyleLabel 表示quickStyle*.xml中单个styleLbl节点的填充、线条与特效索引引用
type smartArtQuickStyleLabel struct {
	name      string
	lnIdx     int
	fillIdx   int
	effectIdx int
}

// smartArtQuickStyle 表示完整解析后的diagrams/quickStyle*.xml样式表
type smartArtQuickStyle struct {
	labels map[string]*smartArtQuickStyleLabel
}

// smartArtTextMatch 表示单段落跨Run文本替换中的单次字节区间命中及其替换值
type smartArtTextMatch struct {
	start int
	end   int
	val   string
}

// smartArtStyleContext 汇聚配色方案、QuickStyle、文档主题、限额控制与节点modelId追溯状态供所有降级布局共享
type smartArtStyleContext struct {
	colors       *smartArtColorTheme
	quickStyle   *smartArtQuickStyle
	theme        *themeData
	clrMap       map[string]string
	palette      []gfxgo.Color
	elemModelIDs map[int]string
	limits       *smartArtLimits
}

// dgmLayoutDef 表示完整解析后的<dgm:layoutDef>通用DiagramML布局定义树
type dgmLayoutDef struct {
	uniqueID      string
	title         string
	root          *dgmLayoutNode
	forEachByName map[string]*dgmForEach
}

// dgmLayoutNode 表示<dgm:layoutNode>嵌套布局节点及其算法、形状、约束、规则与子控制指令
type dgmLayoutNode struct {
	name           string
	styleLbl       string
	chOrder        string
	algType        string
	algParams      map[string]string
	shapeType      string
	shapeHide      bool
	shapeBlipPhldr bool
	shapeRot       float64
	shapeAdjs      map[string]float64
	vars           map[string]string
	presOf         *dgmPresOf
	constrs        []dgmConstr
	rules          []dgmRule
	items          []dgmLayoutItem
}

// dgmLayoutItem 表示layoutNode、forEach或choose分支内部的有序子指令项
type dgmLayoutItem struct {
	kind    string
	node    *dgmLayoutNode
	forEach *dgmForEach
	choose  *dgmChoose
}

// dgmForEach 表示<dgm:forEach>数据轴遍历、过滤与切片指令（支持ref命名复用）
type dgmForEach struct {
	name          string
	ref           string
	axis          string
	ptType        string
	st            string
	cnt           string
	step          string
	hideLastTrans string
	items         []dgmLayoutItem
}

// dgmChoose 表示<dgm:choose>多分支条件选择指令
type dgmChoose struct {
	name   string
	ifs    []*dgmIfBranch
	elseBr *dgmIfBranch
}

// dgmIfBranch 表示<dgm:if>条件判断分支或<dgm:else>默认分支
type dgmIfBranch struct {
	name          string
	funcName      string
	arg           string
	op            string
	val           string
	axis          string
	ptType        string
	st            string
	cnt           string
	step          string
	hideLastTrans string
	items         []dgmLayoutItem
}

// dgmPresOf 表示<dgm:presOf>数据呈现节点绑定指令
type dgmPresOf struct {
	axis   string
	ptType string
	st     string
	cnt    string
	step   string
}

// dgmConstr 表示<dgm:constrLst>中的单条线性约束方程项
type dgmConstr struct {
	cType      string
	cFor       string
	forName    string
	ptType     string
	refType    string
	refFor     string
	refForName string
	refPtType  string
	op         string
	hasVal     bool
	val        float64
	hasFact    bool
	fact       float64
}

// dgmRule 表示<dgm:ruleLst>中的单条内容溢出属性降级规则
type dgmRule struct {
	rType   string
	rFor    string
	forName string
	ptType  string
	hasVal  bool
	val     float64
	hasFact bool
	fact    float64
	hasMax  bool
	maxVal  float64
}

// dgmBoxNode 表示DiagramML布局树展开实例化后的单个可求解几何节点
type dgmBoxNode struct {
	def        *dgmLayoutNode
	dataNode   *smartArtDataNode
	presNodes  []*smartArtDataNode
	scopeVars  map[string]string
	rect       gfxgo.Rect
	textRect   gfxgo.Rect
	vars       map[string]float64
	ruleLocked map[string]bool
	sibIdx     int
	sibCount   int
	depth      int
	isTrans    bool
	fromBox    *dgmBoxNode
	toBox      *dgmBoxNode
	pyraTopW   float64
	pyraBotW   float64
	isPyra     bool
	children   []*dgmBoxNode
	parent     *dgmBoxNode
}

// dgmEngineState 维护通用DiagramML布局引擎求解与渲染期间的上下文状态
type dgmEngineState struct {
	ctx              *smartArtStyleContext
	theme            *themeData
	fonts            *fontCatalog
	resolveBlip      func(string) ([]byte, string, bool)
	layoutDef        *dgmLayoutDef
	rootBox          *dgmBoxNode
	docRoot          *smartArtDataNode
	bounds           gfxgo.Rect
	layoutKind       smartArtLayoutKind
	allBoxes         []*dgmBoxNode
	connPairs        [][2]*dgmBoxNode
	boxCount         int
	refStack         map[string]int
	subtreeDepthMemo map[*smartArtDataNode]int
	limits           *smartArtLimits
}

// smartArtLimits 管理单张SmartArt解析、布局与渲染期间的总盒数、嵌套深度、轴步数上限及触限诊断告警
type smartArtLimits struct {
	maxTotalBoxes    int
	maxDepth         int
	mceMaxDepth      int
	maxAxisResults   int
	maxAxisSteps     int
	warn             WarningFunc
	part             string
	warnedBoxLimit   bool
	warnedDepthLimit bool
	warnedAxisSteps  bool
}

// dgmBoxTreeIndex 保存整棵布局盒树的DFS进出时间戳与按小写节点名分组的前序索引
type dgmBoxTreeIndex struct {
	tin    map[*dgmBoxNode]int
	tout   map[*dgmBoxNode]int
	byName map[string][]*dgmBoxNode
}

// smartArtEmitWarning 向OPC包或字体目录注册的诊断回调发射非致命SmartArt告警
// 入参: pkg OPC文档包（可为nil）, fonts 字体目录（可为nil）, stage 阶段名, code 诊断码, part 部件路径, msg 告警详情
func smartArtEmitWarning(pkg *opcPackage, fonts *fontCatalog, stage, code, part, msg string) {
	if pkg != nil && pkg.warning != nil {
		pkg.warning(Diagnostic{Stage: stage, Code: code, Part: part, Message: msg})
		return
	}
	if fonts != nil && fonts.warning != nil {
		fonts.warning(Diagnostic{Stage: stage, Code: code, Part: part, Message: msg})
	}
}

// smartArtPreprocessMCE 结合可选OPC包深度限额对SmartArt XML字节执行MCE预处理
// 入参: data 原始XML字节, pkg 可选OPC文档包
// 返回: []byte 预处理后XML字节, error MCE校验或深度超限错误
func smartArtPreprocessMCE(data []byte, pkg *opcPackage) ([]byte, error) {
	if pkg != nil && pkg.maxDepth != 0 {
		return preprocessMCEXML(data, mceWithMaxDepth(pkg.maxDepth))
	}
	return preprocessMCEXML(data)
}

// smartArtPreprocessMCEWithLimits 按smartArtLimits中的MCE深度限额对SmartArt XML字节执行MCE预处理
// 入参: data 原始XML字节, lim SmartArt限额控制对象（可为nil）
// 返回: []byte 预处理后XML字节, error MCE校验或深度超限错误
func smartArtPreprocessMCEWithLimits(data []byte, lim *smartArtLimits) ([]byte, error) {
	if lim != nil && lim.mceMaxDepth != 0 {
		return preprocessMCEXML(data, mceWithMaxDepth(lim.mceMaxDepth))
	}
	return preprocessMCEXML(data)
}

// resolveSmartArtLimits 根据OPC包ContainerLimits与诊断回调构造SmartArt限额控制对象（MaxDepth<0或MaxPartBytes<0时放开对应保护）
// 入参: pkg OPC文档包（可为nil）, fonts 字体目录（可为nil）, part 关联部件路径
// 返回: *smartArtLimits SmartArt限额控制对象
func resolveSmartArtLimits(pkg *opcPackage, fonts *fontCatalog, part string) *smartArtLimits {
	lim := &smartArtLimits{
		maxTotalBoxes:  dgmMaxTotalBoxNodes,
		maxDepth:       resolveOPCDepthLimit(pkg, smartArtMaxDepth),
		maxAxisResults: dgmMaxAxisResults,
		maxAxisSteps:   resolveOPCDepthLimit(pkg, dgmMaxAxisSteps),
		part:           part,
	}
	if pkg != nil {
		lim.mceMaxDepth = pkg.maxDepth
	}
	if pkg != nil && pkg.warning != nil {
		lim.warn = pkg.warning
	} else if fonts != nil && fonts.warning != nil {
		lim.warn = fonts.warning
	}
	if pkg != nil && (pkg.rawMaxPartBytes < 0 || pkg.maxDepth < 0) {
		lim.maxTotalBoxes = 0
		lim.maxAxisResults = 0
		lim.maxAxisSteps = 0
	}
	return lim
}

// smartArtLimitsAxisSteps 返回当前SmartArt轴表达式步数上限（<=0表示放开不限）
// 入参: lim SmartArt限额控制对象
// 返回: int 最大轴求值步数，0表示不限
func smartArtLimitsAxisSteps(lim *smartArtLimits) int {
	if lim == nil {
		return dgmMaxAxisSteps
	}
	if lim.maxAxisSteps < 0 {
		return 0
	}
	return lim.maxAxisSteps
}

// smartArtLimitsAxisStepsExceeded 在轴表达式步数触限时发出单次去重诊断告警
// 入参: lim SmartArt限额控制对象, count 实际轴步数, maxSteps 生效步数上限
func smartArtLimitsAxisStepsExceeded(lim *smartArtLimits, count, maxSteps int) {
	if lim != nil && lim.warn != nil && !lim.warnedAxisSteps {
		lim.warnedAxisSteps = true
		lim.warn(Diagnostic{Stage: "layout", Code: "smartArtAxisStepsExceeded", Part: lim.part, Message: fmt.Sprintf("smartart axis step count %d exceeds limit %d", count, maxSteps)})
	}
}

// smartArtLimitsBoxExceeded 检查SmartArt累计盒数是否触及上限并在触限时发出单次去重诊断告警
// 入参: lim SmartArt限额控制对象, count 当前已生成盒数
// 返回: bool 是否已触及盒数上限
func smartArtLimitsBoxExceeded(lim *smartArtLimits, count int) bool {
	maxBoxes := dgmMaxTotalBoxNodes
	if lim != nil {
		maxBoxes = lim.maxTotalBoxes
	}
	if maxBoxes <= 0 || count < maxBoxes {
		return false
	}
	if lim != nil && lim.warn != nil && !lim.warnedBoxLimit {
		lim.warnedBoxLimit = true
		lim.warn(Diagnostic{Stage: "layout", Code: "smartArtBoxLimitExceeded", Part: lim.part, Message: fmt.Sprintf("smartart box count %d reached limit %d", count, maxBoxes)})
	}
	return true
}

// smartArtLimitsDepthExceeded 检查SmartArt嵌套深度是否触及上限并在触限时发出单次去重诊断告警
// 入参: lim SmartArt限额控制对象, depth 当前递归深度
// 返回: bool 是否已触及深度上限
func smartArtLimitsDepthExceeded(lim *smartArtLimits, depth int) bool {
	maxD := smartArtMaxDepth
	if lim != nil {
		maxD = lim.maxDepth
	}
	if maxD <= 0 || depth < maxD {
		return false
	}
	if lim != nil && lim.warn != nil && !lim.warnedDepthLimit {
		lim.warnedDepthLimit = true
		lim.warn(Diagnostic{Stage: "layout", Code: "smartArtDepthLimitExceeded", Part: lim.part, Message: fmt.Sprintf("smartart nesting depth %d reached limit %d", depth, maxD)})
	}
	return true
}

// smartArtLimitsAxisLimit 返回当前生效的DiagramML轴求值最大结果数上限（0表示不限）
// 入参: lim SmartArt限额控制对象
// 返回: int 轴结果数上限
func smartArtLimitsAxisLimit(lim *smartArtLimits) int {
	if lim == nil {
		return dgmMaxAxisResults
	}
	return lim.maxAxisResults
}

// renderSmartArtToSceneElementsChecked 优先按预计算drawingN.xml高保真还原SmartArt并向上传播MCE预处理与致命读取错误
// 入参: pkg OPC文档包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt五类关系标识, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片, error MCE校验或读取致命错误
func renderSmartArtToSceneElementsChecked(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) ([]SceneElement, error) {
	if pkg == nil || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil, nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	var dataPart string
	var dataXML []byte
	if relIDs.DataRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.DataRID); ok && target != "" {
			dataPart = target
			var derr error
			dataXML, derr = pkg.readXMLPartMCE(target)
			if derr != nil && !errors.Is(derr, ErrPartNotFound) {
				smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", target, derr.Error())
				return nil, derr
			}
		}
	}
	drawingPart := locateSmartArtDrawingPart(pkg, sourcePart, relIDs, dataXML, dataPart)
	if drawingPart != "" {
		drawXML, err := pkg.readXMLPartMCE(drawingPart)
		if err != nil && !errors.Is(err, ErrPartNotFound) {
			smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", drawingPart, err.Error())
			return nil, err
		}
		if err == nil && len(drawXML) > 0 {
			drawLim := resolveSmartArtLimits(pkg, fonts, drawingPart)
			if elems := renderSmartArtDrawingXMLWithLimits(drawXML, pkg, drawingPart, th, clrMap, fonts, bounds, drawLim); len(elems) > 0 {
				return elems, nil
			}
		}
	}
	var layoutXML, colorXML, quickStyleXML []byte
	if relIDs.LayoutRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.LayoutRID); ok && target != "" {
			var lerr error
			layoutXML, lerr = pkg.readXMLPartMCE(target)
			if lerr != nil && !errors.Is(lerr, ErrPartNotFound) {
				smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", target, lerr.Error())
				return nil, lerr
			}
		}
	}
	if relIDs.ColorRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.ColorRID); ok && target != "" {
			var cerr error
			colorXML, cerr = pkg.readXMLPartMCE(target)
			if cerr != nil && !errors.Is(cerr, ErrPartNotFound) {
				smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", target, cerr.Error())
				return nil, cerr
			}
		}
	}
	if relIDs.QuickStyleRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.QuickStyleRID); ok && target != "" {
			var qerr error
			quickStyleXML, qerr = pkg.readXMLPartMCE(target)
			if qerr != nil && !errors.Is(qerr, ErrPartNotFound) {
				smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", target, qerr.Error())
				return nil, qerr
			}
		}
	} else if rel, ok := pkg.firstRelByType(sourcePart, relTypeDiagramQuickStyle); ok {
		if target := pkg.resolveTarget(sourcePart, rel.Target); target != "" {
			var qerr error
			quickStyleXML, qerr = pkg.readXMLPartMCE(target)
			if qerr != nil && !errors.Is(qerr, ErrPartNotFound) {
				smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", target, qerr.Error())
				return nil, qerr
			}
		}
	}
	if len(dataXML) == 0 {
		if rel, ok := pkg.firstRelByType(sourcePart, relTypeDiagramData); ok {
			dataPart = pkg.resolveTarget(sourcePart, rel.Target)
			var derr error
			dataXML, derr = pkg.readXMLPartMCE(dataPart)
			if derr != nil && !errors.Is(derr, ErrPartNotFound) {
				smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", dataPart, derr.Error())
				return nil, derr
			}
		}
	}
	if len(dataXML) == 0 {
		return nil, nil
	}
	var resolveBlip func(rid string) ([]byte, string, bool)
	if dataPart != "" {
		resolveBlip = func(rid string) ([]byte, string, bool) {
			if rid == "" {
				return nil, "", false
			}
			target, ok := pkg.resolveRel(dataPart, rid)
			if !ok || target == "" {
				target, ok = pkg.resolveRel(sourcePart, rid)
			}
			if !ok || target == "" {
				return nil, "", false
			}
			imgData, err := pkg.readPart(target)
			if err != nil || len(imgData) == 0 {
				return nil, "", false
			}
			return imgData, smartArtImageFormatFromPath(target, imgData), true
		}
	}
	lim := resolveSmartArtLimits(pkg, fonts, dataPart)
	return renderSmartArtDataFallbackStyledPreprocessed(dataXML, layoutXML, colorXML, quickStyleXML, th, clrMap, fonts, bounds, resolveBlip, nil, lim), nil
}

// renderSmartArtToSceneElements 优先按预计算drawingN.xml高保真还原SmartArt，缺失时自动降级为拓扑矢量排版
// 入参: pkg OPC文档包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt五类关系标识, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtToSceneElements(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	elems, _ := renderSmartArtToSceneElementsChecked(pkg, sourcePart, relIDs, theme, clrMap, fonts, bounds)
	return elems
}

// locateSmartArtDrawingPart 按显式关系ID、dataModelExt扩展ID及同序号精确推断定位当前SmartArt的drawingN.xml
// 入参: pkg OPC文档包, sourcePart 引用源部件路径, relIDs SmartArt五类关系标识, dataXML 数据部件XML字节, dataPart 数据部件路径
// 返回: string 命中的drawing部件路径，未找到返回空串
func locateSmartArtDrawingPart(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs, dataXML []byte, dataPart string) string {
	resolveDrawingRel := func(ownerPart, rid string) string {
		if ownerPart == "" || rid == "" {
			return ""
		}
		rel, ok := pkg.relByID(ownerPart, rid)
		if !ok || strings.EqualFold(rel.TargetMode, "External") || !strings.Contains(strings.ToLower(rel.Type), "diagramdrawing") {
			return ""
		}
		target := pkg.resolveTarget(ownerPart, rel.Target)
		if target == "" || !pkg.hasPart(target) {
			return ""
		}
		return target
	}
	if target := resolveDrawingRel(sourcePart, relIDs.DrawingRID); target != "" {
		return target
	}
	hasExtDrawingRel := false
	if len(dataXML) > 0 {
		if extRID := extractSmartArtDrawingRelID(dataXML); extRID != "" {
			if target := resolveDrawingRel(sourcePart, extRID); target != "" {
				return target
			}
			if target := resolveDrawingRel(dataPart, extRID); target != "" {
				return target
			}
			if rel, ok := pkg.relByID(sourcePart, extRID); ok && strings.Contains(strings.ToLower(rel.Type), "diagramdrawing") {
				hasExtDrawingRel = true
			} else if dataPart != "" {
				if rel, ok := pkg.relByID(dataPart, extRID); ok && strings.Contains(strings.ToLower(rel.Type), "diagramdrawing") {
					hasExtDrawingRel = true
				}
			}
		}
	}
	if !hasExtDrawingRel && dataPart != "" {
		dir, base := path.Split(dataPart)
		lowBase := strings.ToLower(base)
		if strings.HasPrefix(lowBase, "data") && strings.HasSuffix(lowBase, ".xml") {
			candidate := dir + "drawing" + base[4:]
			if pkg.hasPart(candidate) {
				return candidate
			}
		}
	}
	return ""
}

// extractSmartArtDrawingRelID 从diagrams/dataN.xml的dsp:dataModelExt提取关联drawing部件的relId
// 入参: dataXML 数据部件XML字节
// 返回: string 提取出的关系ID，未找到返回空串
func extractSmartArtDrawingRelID(dataXML []byte) string {
	sc := newXMLScanner(dataXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("dataModelExt") {
			if rid, ok := sc.attrString("relId"); ok && rid != "" {
				return rid
			}
		}
	}
	return ""
}

// renderSmartArtDrawingXML 解析<dsp:drawing>预计算形状树并精确映射到目标bounds区域
// 入参: data drawing部件XML字节, pkg OPC文档包, drawingPart drawing部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtDrawingXML(data []byte, pkg *opcPackage, drawingPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	processed, err := smartArtPreprocessMCE(data, pkg)
	if err != nil {
		smartArtEmitWarning(pkg, fonts, "parse", "smartArtMCEFailed", drawingPart, err.Error())
		return nil
	}
	return renderSmartArtDrawingXMLWithLimits(processed, pkg, drawingPart, theme, clrMap, fonts, bounds, resolveSmartArtLimits(pkg, fonts, drawingPart))
}

// renderSmartArtDrawingXMLWithLimits 在给定限额下渲染已完成MCE预处理的<dsp:drawing>预计算形状树
// 入参: data 已预处理的drawing部件XML字节, pkg OPC文档包, drawingPart drawing部件路径, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lim SmartArt限额控制对象
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtDrawingXMLWithLimits(data []byte, pkg *opcPackage, drawingPart string, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lim *smartArtLimits) []SceneElement {
	var resolveBlip func(rid string) ([]byte, string, bool)
	if pkg != nil && drawingPart != "" {
		resolveBlip = func(rid string) ([]byte, string, bool) {
			target, rok := pkg.resolveRel(drawingPart, rid)
			if !rok || target == "" {
				return nil, "", false
			}
			imgData, err := pkg.readPart(target)
			if err != nil || len(imgData) == 0 {
				return nil, "", false
			}
			return imgData, smartArtImageFormatFromPath(target, imgData), true
		}
	}
	return renderSmartArtDrawingXMLWithResolverLimits(data, resolveBlip, theme, clrMap, fonts, bounds, lim, true)
}

// renderSmartArtDrawingXMLWithResolver 使用自定义图片解析回调按drawingN.xml原始相对坐标系渲染<dsp:drawing>预计算形状树
// 入参: data drawing部件XML字节, resolveBlip 图片关系ID解析回调, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtDrawingXMLWithResolver(data []byte, resolveBlip func(rid string) ([]byte, string, bool), theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	return renderSmartArtDrawingXMLWithResolverLimits(data, resolveBlip, theme, clrMap, fonts, bounds, resolveSmartArtLimits(nil, fonts, ""), false)
}

// renderSmartArtDrawingXMLWithResolverLimits 在给定限额下使用自定义图片解析回调渲染<dsp:drawing>形状树
// 入参: data drawing部件XML字节, resolveBlip 图片关系ID解析回调, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lim SmartArt限额控制对象, preprocessed 是否已完成MCE预处理
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtDrawingXMLWithResolverLimits(data []byte, resolveBlip func(rid string) ([]byte, string, bool), theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lim *smartArtLimits, preprocessed bool) []SceneElement {
	if len(data) == 0 || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
	}
	if !preprocessed {
		p, err := smartArtPreprocessMCEWithLimits(data, lim)
		if err != nil {
			smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", err.Error())
			return nil
		}
		data = p
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	nodes, treeXfrm := parseSmartArtDrawingTreeWithXfrmPreprocessed(data, lim)
	if len(nodes) == 0 {
		return nil
	}
	fitMat := gfxgo.Translate(bounds.Min.X, bounds.Min.Y)
	if treeXfrm.HasChOff && treeXfrm.ChW > 1e-6 && treeXfrm.ChH > 1e-6 {
		sx := bounds.Width() / treeXfrm.ChW
		sy := bounds.Height() / treeXfrm.ChH
		fitMat = gfxgo.Translate(bounds.Min.X, bounds.Min.Y).Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-treeXfrm.ChX, -treeXfrm.ChY))
	} else if treeXfrm.W > 1e-6 && treeXfrm.H > 1e-6 {
		sx := bounds.Width() / treeXfrm.W
		sy := bounds.Height() / treeXfrm.H
		fitMat = gfxgo.Translate(bounds.Min.X, bounds.Min.Y).Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-treeXfrm.X, -treeXfrm.Y))
	} else {
		srcBounds, ok := measureSmartArtTreeBoundsDepthWithLimits(nodes, gfxgo.Identity(), 0, lim)
		if !ok || srcBounds.Width() <= 1e-6 || srcBounds.Height() <= 1e-6 {
			return nil
		}
		bw, bh := bounds.Width(), bounds.Height()
		if srcBounds.Min.X < -bw*0.15 || srcBounds.Min.Y < -bh*0.15 || srcBounds.Max.X > bw*1.15 || srcBounds.Max.Y > bh*1.15 {
			sx := bw / srcBounds.Width()
			sy := bh / srcBounds.Height()
			scale := math.Min(sx, sy)
			tx := bounds.Min.X + (bw-srcBounds.Width()*scale)*0.5 - srcBounds.Min.X*scale
			ty := bounds.Min.Y + (bh-srcBounds.Height()*scale)*0.5 - srcBounds.Min.Y*scale
			fitMat = gfxgo.Translate(tx, ty).Mul(gfxgo.Scale(scale, scale))
		}
	}
	var out []SceneElement
	renderSmartArtDrawNodesDepthWithLimits(nodes, fitMat, th, clrMap, fonts, resolveBlip, &out, 0, lim)
	return out
}

// extractSmartArtParts 从OPC包完整提取SmartArt的五类XML部件及drawingN/dataN引用的全部内嵌图片资源
// 入参: pkg OPC文档包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt五类关系标识
// 返回: *SmartArtParts 脱离源包自包含的SmartArt资源包，未找到任何部件时返回nil
func extractSmartArtParts(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs) *SmartArtParts {
	parts, err := extractSmartArtPartsChecked(pkg, sourcePart, relIDs)
	if err != nil {
		return nil
	}
	return parts
}

// extractSmartArtPartsChecked 从OPC包提取SmartArt五类XML部件并严格执行MCE校验与读取错误传播
// 入参: pkg OPC文档包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt五类关系标识
// 返回: *SmartArtParts 脱离源包自包含的SmartArt资源包, error 读取或MCE校验错误
func extractSmartArtPartsChecked(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs) (*SmartArtParts, error) {
	if pkg == nil {
		return nil, nil
	}
	parts := &SmartArtParts{}
	readByRel := func(rid, fallbackRelType string) (string, []byte, error) {
		if rid != "" {
			if target, ok := pkg.resolveRel(sourcePart, rid); ok && target != "" {
				data, err := pkg.readPart(target)
				if err != nil {
					if !errors.Is(err, ErrPartNotFound) {
						return "", nil, err
					}
				} else if len(data) > 0 {
					if _, merr := smartArtPreprocessMCE(data, pkg); merr != nil {
						return "", nil, merr
					}
					return target, bytes.Clone(data), nil
				}
			}
		}
		if fallbackRelType != "" {
			if rel, ok := pkg.firstRelByType(sourcePart, fallbackRelType); ok {
				if target := pkg.resolveTarget(sourcePart, rel.Target); target != "" {
					data, err := pkg.readPart(target)
					if err != nil {
						if !errors.Is(err, ErrPartNotFound) {
							return "", nil, err
						}
					} else if len(data) > 0 {
						if _, merr := smartArtPreprocessMCE(data, pkg); merr != nil {
							return "", nil, merr
						}
						return target, bytes.Clone(data), nil
					}
				}
			}
		}
		return "", nil, nil
	}
	dataPart, dataXML, err := readByRel(relIDs.DataRID, relTypeDiagramData)
	if err != nil {
		return nil, err
	}
	_, layoutXML, err := readByRel(relIDs.LayoutRID, relTypeDiagramLayout)
	if err != nil {
		return nil, err
	}
	_, styleXML, err := readByRel(relIDs.QuickStyleRID, relTypeDiagramQuickStyle)
	if err != nil {
		return nil, err
	}
	_, colorXML, err := readByRel(relIDs.ColorRID, relTypeDiagramColors)
	if err != nil {
		return nil, err
	}
	drawingPart := locateSmartArtDrawingPart(pkg, sourcePart, relIDs, dataXML, dataPart)
	var drawingXML []byte
	if drawingPart != "" {
		raw, derr := pkg.readPart(drawingPart)
		if derr != nil {
			if !errors.Is(derr, ErrPartNotFound) {
				return nil, derr
			}
		} else if len(raw) > 0 {
			if _, merr := smartArtPreprocessMCE(raw, pkg); merr != nil {
				return nil, merr
			}
			drawingXML = bytes.Clone(raw)
		}
	}
	if len(dataXML) == 0 && len(layoutXML) == 0 && len(styleXML) == 0 && len(colorXML) == 0 && len(drawingXML) == 0 {
		return nil, nil
	}
	parts.DataXML = dataXML
	parts.LayoutXML = layoutXML
	parts.QuickStyleXML = styleXML
	parts.ColorXML = colorXML
	parts.DrawingXML = drawingXML
	images := make(map[string][]byte)
	imageRels := make(map[string]string)
	targetToKey := make(map[string]string)
	usedKeys := make(map[string]bool)
	allocKey := func(target string, data []byte) string {
		normTarget := normalizeOPCPartName(target)
		if k, ok := targetToKey[normTarget]; ok {
			return k
		}
		base := path.Base(cleanOPCPartPath(target))
		if base == "" || base == "." || base == "/" {
			base = "image.png"
		}
		key := base
		if usedKeys[key] {
			ext := path.Ext(base)
			stem := strings.TrimSuffix(base, ext)
			for n := 2; ; n++ {
				cand := stem + "_" + strconv.Itoa(n) + ext
				if !usedKeys[cand] {
					key = cand
					break
				}
			}
		}
		usedKeys[key] = true
		targetToKey[normTarget] = key
		images[key] = bytes.Clone(data)
		return key
	}
	collectImages := func(ownerPart string, xmlPtr *[]byte) {
		if ownerPart == "" {
			return
		}
		rels, err := pkg.partRelsList(ownerPart)
		if err != nil || len(rels) == 0 {
			return
		}
		remap := make(map[string]string)
		for _, rel := range rels {
			if !matchRelType(rel.Type, relTypeImage) || rel.ID == "" || strings.EqualFold(rel.TargetMode, "External") {
				continue
			}
			target := pkg.resolveTarget(ownerPart, rel.Target)
			if target == "" {
				continue
			}
			imgData, rerr := pkg.readPart(target)
			if rerr != nil || len(imgData) == 0 {
				continue
			}
			key := allocKey(target, imgData)
			if existing, exists := imageRels[rel.ID]; !exists || existing == key {
				imageRels[rel.ID] = key
			} else {
				newID := rel.ID
				for n := 1; ; n++ {
					cand := "rIdSaImg" + strconv.Itoa(n)
					if _, clash := imageRels[cand]; !clash {
						newID = cand
						break
					}
				}
				imageRels[newID] = key
				remap[rel.ID] = newID
			}
		}
		if len(remap) > 0 && xmlPtr != nil && len(*xmlPtr) > 0 {
			*xmlPtr = remapSmartArtImageRelIDs(*xmlPtr, remap)
		}
	}
	collectImages(drawingPart, &parts.DrawingXML)
	collectImages(dataPart, &parts.DataXML)
	if sourcePart != "" && (len(parts.DataXML) > 0 || len(parts.DrawingXML) > 0) {
		if rels, err := pkg.partRelsList(sourcePart); err == nil {
			for _, rel := range rels {
				if !matchRelType(rel.Type, relTypeImage) || rel.ID == "" || strings.EqualFold(rel.TargetMode, "External") {
					continue
				}
				if _, exists := imageRels[rel.ID]; exists {
					continue
				}
				needle := []byte(`"` + rel.ID + `"`)
				if !bytes.Contains(parts.DataXML, needle) && !bytes.Contains(parts.DrawingXML, needle) {
					continue
				}
				if target := pkg.resolveTarget(sourcePart, rel.Target); target != "" {
					if imgData, rerr := pkg.readPart(target); rerr == nil && len(imgData) > 0 {
						imageRels[rel.ID] = allocKey(target, imgData)
					}
				}
			}
		}
	}
	if len(images) > 0 {
		parts.Images = images
	}
	if len(imageRels) > 0 {
		parts.ImageRels = imageRels
	}
	return parts, nil
}

// remapSmartArtImageRelIDs 单遍词法扫描SmartArt XML并仅重映射图片blip/imagedata元素的关系ID，避免误改dataModelExt/@relId
// 入参: rawXML 原始SmartArt部件XML字节, idMap 旧图片关系ID到新关系ID的映射表
// 返回: []byte 重映射后的XML字节切片
func remapSmartArtImageRelIDs(rawXML []byte, idMap map[string]string) []byte {
	if len(rawXML) == 0 || len(idMap) == 0 {
		return bytes.Clone(rawXML)
	}
	n := len(rawXML)
	out := make([]byte, 0, n+32)
	lastCopied := 0
	i := 0
	for i < n {
		lt := bytes.IndexByte(rawXML[i:], '<')
		if lt < 0 {
			break
		}
		i += lt
		if i+4 <= n && bytes.Equal(rawXML[i:i+4], []byte("<!--")) {
			end := bytes.Index(rawXML[i+4:], []byte("-->"))
			if end < 0 {
				break
			}
			i += 4 + end + 3
			continue
		}
		if i+9 <= n && bytes.Equal(rawXML[i:i+9], []byte("<![CDATA[")) {
			end := bytes.Index(rawXML[i+9:], []byte("]]>"))
			if end < 0 {
				break
			}
			i += 9 + end + 3
			continue
		}
		if i+2 <= n && rawXML[i+1] == '?' {
			end := bytes.Index(rawXML[i+2:], []byte("?>"))
			if end < 0 {
				break
			}
			i += 2 + end + 2
			continue
		}
		if i+2 <= n && (rawXML[i+1] == '/' || rawXML[i+1] == '!') {
			gt := bytes.IndexByte(rawXML[i+2:], '>')
			if gt < 0 {
				break
			}
			i += 2 + gt + 1
			continue
		}
		i++
		tagStart := i
		for i < n && !isXMLSpace(rawXML[i]) && rawXML[i] != '>' && rawXML[i] != '/' {
			i++
		}
		tagLocal := rawXML[tagStart:i]
		if colon := bytes.LastIndexByte(tagLocal, ':'); colon >= 0 {
			tagLocal = tagLocal[colon+1:]
		}
		isBlip := bytes.Equal(tagLocal, []byte("blip")) || bytes.Equal(tagLocal, []byte("svgBlip"))
		isImageData := bytes.Equal(tagLocal, []byte("imagedata"))
		for i < n {
			for i < n && isXMLSpace(rawXML[i]) {
				i++
			}
			if i >= n {
				break
			}
			if rawXML[i] == '>' {
				i++
				break
			}
			if rawXML[i] == '/' {
				if i+1 < n && rawXML[i+1] == '>' {
					i += 2
					break
				}
				i++
				continue
			}
			nameStart := i
			for i < n && !isXMLSpace(rawXML[i]) && rawXML[i] != '=' && rawXML[i] != '>' && rawXML[i] != '/' {
				i++
			}
			attrName := rawXML[nameStart:i]
			for i < n && isXMLSpace(rawXML[i]) {
				i++
			}
			if i >= n || rawXML[i] != '=' {
				continue
			}
			i++
			for i < n && isXMLSpace(rawXML[i]) {
				i++
			}
			if i >= n || (rawXML[i] != '"' && rawXML[i] != '\'') {
				continue
			}
			quote := rawXML[i]
			i++
			valStart := i
			for i < n && rawXML[i] != quote {
				i++
			}
			valEnd := i
			if i < n && rawXML[i] == quote {
				i++
			}
			if !isBlip && !isImageData {
				continue
			}
			attrLocal := attrName
			if colon := bytes.LastIndexByte(attrLocal, ':'); colon >= 0 {
				attrLocal = attrLocal[colon+1:]
			}
			matchAttr := false
			if isBlip && (bytes.Equal(attrLocal, []byte("embed")) || bytes.Equal(attrLocal, []byte("link"))) {
				matchAttr = true
			} else if isImageData && (bytes.Equal(attrLocal, []byte("id")) || bytes.Equal(attrLocal, []byte("relid"))) {
				matchAttr = true
			}
			if matchAttr {
				oldID := decodeXMLText(rawXML[valStart:valEnd])
				if newID, ok := idMap[oldID]; ok && newID != "" && newID != oldID {
					out = append(out, rawXML[lastCopied:valStart]...)
					out = appendXMLEscaped(out, newID)
					lastCopied = valEnd
				}
			}
		}
	}
	if lastCopied == 0 {
		return bytes.Clone(rawXML)
	}
	out = append(out, rawXML[lastCopied:]...)
	return out
}

// renderSmartArtPartsToSceneElements 脱离源opcPackage独立将自包含SmartArtParts渲染为场景元素序列
// 入参: parts 自包含SmartArt资源包指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtPartsToSceneElements(parts *SmartArtParts, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	return renderSmartArtPartsToSceneElementsWithLimits(parts, theme, clrMap, fonts, bounds, resolveSmartArtLimits(nil, fonts, ""))
}

// renderSmartArtPartsToSceneElementsWithLimits 在给定SmartArt限额与MCE深度下将自包含SmartArtParts渲染为场景元素序列
// 入参: parts 自包含SmartArt资源包指针, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, lim SmartArt限额控制对象
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtPartsToSceneElementsWithLimits(parts *SmartArtParts, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, lim *smartArtLimits) []SceneElement {
	if parts == nil || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	var resolveBlip func(rid string) ([]byte, string, bool)
	if len(parts.Images) > 0 {
		resolveBlip = func(rid string) ([]byte, string, bool) {
			if rid == "" {
				return nil, "", false
			}
			key := rid
			if mapped, ok := parts.ImageRels[rid]; ok && mapped != "" {
				key = mapped
			}
			imgData, ok := parts.Images[key]
			if !ok || len(imgData) == 0 {
				return nil, "", false
			}
			return imgData, smartArtImageFormatFromPath(key, imgData), true
		}
	}
	if len(parts.DrawingXML) > 0 {
		if elems := renderSmartArtDrawingXMLWithResolverLimits(parts.DrawingXML, resolveBlip, th, clrMap, fonts, bounds, lim, false); len(elems) > 0 {
			return elems
		}
	}
	if len(parts.DataXML) > 0 {
		dataP, derr := smartArtPreprocessMCEWithLimits(parts.DataXML, lim)
		if derr != nil {
			smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", derr.Error())
			return nil
		}
		var layoutP, colorP, quickP []byte
		if len(parts.LayoutXML) > 0 {
			p, lerr := smartArtPreprocessMCEWithLimits(parts.LayoutXML, lim)
			if lerr != nil {
				smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", lerr.Error())
				return nil
			}
			layoutP = p
		}
		if len(parts.ColorXML) > 0 {
			p, cerr := smartArtPreprocessMCEWithLimits(parts.ColorXML, lim)
			if cerr != nil {
				smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", cerr.Error())
				return nil
			}
			colorP = p
		}
		if len(parts.QuickStyleXML) > 0 {
			p, qerr := smartArtPreprocessMCEWithLimits(parts.QuickStyleXML, lim)
			if qerr != nil {
				smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", qerr.Error())
				return nil
			}
			quickP = p
		}
		return renderSmartArtDataFallbackStyledPreprocessed(dataP, layoutP, colorP, quickP, th, clrMap, fonts, bounds, resolveBlip, nil, lim)
	}
	return nil
}

// extractSmartArtText 从自包含SmartArtParts中提取完整可读文本内容
// 入参: parts 自包含SmartArt资源包指针
// 返回: string 按节点换行拼接的纯文本内容
func extractSmartArtText(parts *SmartArtParts) string {
	if parts == nil {
		return ""
	}
	var lines []string
	if len(parts.DataXML) > 0 {
		roots := parseSmartArtDataModel(parts.DataXML)
		visited := make(map[*smartArtDataNode]bool)
		var walk func(nodes []*smartArtDataNode)
		walk = func(nodes []*smartArtDataNode) {
			for _, n := range nodes {
				if n == nil || visited[n] {
					continue
				}
				visited[n] = true
				if t := strings.TrimSpace(n.text); t != "" {
					lines = append(lines, t)
				}
				if len(n.children) > 0 {
					walk(n.children)
				}
			}
		}
		walk(roots)
	}
	if len(lines) == 0 && len(parts.DrawingXML) > 0 {
		nodes := parseSmartArtDrawingTree(parts.DrawingXML)
		visitedDraw := make(map[*smartArtDrawNode]bool)
		var walkDraw func(list []*smartArtDrawNode)
		walkDraw = func(list []*smartArtDrawNode) {
			for _, n := range list {
				if n == nil || visitedDraw[n] {
					continue
				}
				visitedDraw[n] = true
				if n.txBody != nil {
					for _, p := range n.txBody.paras {
						var sb strings.Builder
						for _, r := range p.runs {
							sb.WriteString(r.text)
						}
						if t := strings.TrimSpace(sb.String()); t != "" {
							lines = append(lines, t)
						}
					}
				}
				if len(n.children) > 0 {
					walkDraw(n.children)
				}
			}
		}
		walkDraw(nodes)
	}
	return strings.Join(lines, "\n")
}

// smartArtReplaceXMLParagraphs 在保留XML全部标签与格式属性前提下按独立DrawingML段落执行跨Run匹配回写（感知<a:br/>换行与<a:tab/>制表符）
// 入参: rawXML 原始XML字节, matchFn 对单个段落完整文本执行匹配并返回有序不重叠替换项与命中次数的回调
// 返回: []byte 替换后的XML字节, int 实际替换次数
func smartArtReplaceXMLParagraphs(rawXML []byte, matchFn func(full string) ([]smartArtTextMatch, int)) ([]byte, int) {
	if len(rawXML) == 0 || matchFn == nil {
		return rawXML, 0
	}
	rawXML = bytes.TrimPrefix(rawXML, []byte{0xEF, 0xBB, 0xBF})
	type textSpan struct {
		innerStart int
		innerEnd   int
		text       string
		isDelim    bool
		inRun      bool
	}
	type paraGroup struct {
		pfx   string
		spans []textSpan
	}
	sc := newXMLScanner(rawXML)
	var groups []paraGroup
	var curPara *paraGroup
	paraDepth := 0
	relDepth := 0
	runDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("p") {
				if sc.kind == xmlStart {
					paraDepth++
					if paraDepth == 1 {
						pfx := ""
						if p := sc.prefix(); len(p) > 0 {
							pfx = string(p) + ":"
						}
						groups = append(groups, paraGroup{pfx: pfx})
						curPara = &groups[len(groups)-1]
						relDepth = 0
						runDepth = 0
					} else {
						relDepth++
					}
				}
				continue
			}
			if paraDepth == 0 {
				continue
			}
			if sc.isLocal("pPr") || sc.isLocal("endParaRPr") || sc.isLocal("rPr") {
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			if (sc.isLocal("r") || sc.isLocal("fld")) && relDepth == 0 {
				if sc.kind == xmlStart {
					relDepth++
					runDepth = relDepth
				}
				continue
			}
			if sc.isLocal("t") {
				if sc.kind == xmlStart {
					innerStart := sc.pos
					txt := sc.readElementText()
					innerEnd := sc.tagStart
					if innerStart >= 0 && innerEnd >= innerStart && innerEnd <= len(rawXML) && curPara != nil {
						curPara.spans = append(curPara.spans, textSpan{innerStart: innerStart, innerEnd: innerEnd, text: txt})
					}
				}
				continue
			}
			if sc.isLocal("br") || sc.isLocal("tab") {
				isDirectPara := relDepth == 0
				isDirectRun := runDepth > 0 && relDepth == runDepth
				if isDirectPara || isDirectRun {
					if sc.isLocal("tab") {
						if _, hasPos := sc.attrString("pos"); hasPos {
							if sc.kind == xmlStart {
								sc.skipElement()
							}
							continue
						}
					}
					delimStart := sc.tagStart
					delimText := "\n"
					if sc.isLocal("tab") {
						delimText = "\t"
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					delimEnd := sc.pos
					if delimStart >= 0 && delimEnd >= delimStart && delimEnd <= len(rawXML) && curPara != nil {
						curPara.spans = append(curPara.spans, textSpan{innerStart: delimStart, innerEnd: delimEnd, text: delimText, isDelim: true, inRun: isDirectRun})
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				relDepth++
			}
		case xmlEnd:
			if paraDepth == 0 {
				continue
			}
			if sc.isLocal("p") && relDepth == 0 {
				paraDepth--
				if paraDepth == 0 {
					curPara = nil
					runDepth = 0
				}
				continue
			}
			if relDepth > 0 {
				if relDepth == runDepth && (sc.isLocal("r") || sc.isLocal("fld")) {
					runDepth = 0
				}
				relDepth--
			} else if sc.isLocal("p") {
				paraDepth--
				if paraDepth == 0 {
					curPara = nil
					runDepth = 0
				}
			}
		}
	}
	if len(groups) == 0 {
		return rawXML, 0
	}
	type editPatch struct {
		start int
		end   int
		val   string
		raw   bool
	}
	var patches []editPatch
	totalCount := 0
	for _, grp := range groups {
		if len(grp.spans) == 0 {
			continue
		}
		spanStarts := make([]int, len(grp.spans))
		spanEnds := make([]int, len(grp.spans))
		var joined strings.Builder
		for i, sp := range grp.spans {
			spanStarts[i] = joined.Len()
			joined.WriteString(sp.text)
			spanEnds[i] = joined.Len()
		}
		full := joined.String()
		matches, cnt := matchFn(full)
		totalCount += cnt
		if len(matches) == 0 {
			continue
		}
		if full == "" {
			var sb strings.Builder
			for _, m := range matches {
				sb.WriteString(m.val)
			}
			newText := sb.String()
			for _, sp := range grp.spans {
				if !sp.isDelim {
					if newText != sp.text {
						patches = append(patches, editPatch{start: sp.innerStart, end: sp.innerEnd, val: newText})
					}
					break
				}
			}
			continue
		}
		mi := 0
		lastIdx := len(grp.spans) - 1
		for i, sp := range grp.spans {
			s0, s1 := spanStarts[i], spanEnds[i]
			for mi < len(matches) && (matches[mi].end < s0 || (matches[mi].end == s0 && matches[mi].start < matches[mi].end)) {
				mi++
			}
			var sb strings.Builder
			cur := s0
			touched := false
			for j := mi; j < len(matches); j++ {
				m := matches[j]
				if m.start == m.end {
					if m.start > s1 {
						break
					}
					if m.start < s0 {
						continue
					}
					if m.start == s1 {
						if i == lastIdx && m.start == len(full) {
							if m.start > cur {
								sb.WriteString(full[cur:m.start])
								cur = m.start
							}
							sb.WriteString(m.val)
							touched = true
						}
						continue
					}
					if m.start > cur {
						sb.WriteString(full[cur:m.start])
						cur = m.start
					}
					sb.WriteString(m.val)
					touched = true
					continue
				}
				if m.start >= s1 {
					break
				}
				if m.start > cur {
					sb.WriteString(full[cur:m.start])
				}
				if m.start >= s0 && m.start < s1 {
					sb.WriteString(m.val)
				}
				touched = true
				if m.end > cur {
					if m.end < s1 {
						cur = m.end
					} else {
						cur = s1
					}
				}
			}
			if cur < s1 {
				sb.WriteString(full[cur:s1])
			}
			newText := sb.String()
			if sp.isDelim {
				if !touched || newText == sp.text {
					continue
				}
				if newText == "" {
					patches = append(patches, editPatch{start: sp.innerStart, end: sp.innerEnd, val: "", raw: true})
				} else {
					var rawBuf []byte
					if !sp.inRun {
						rawBuf = append(rawBuf, '<')
						rawBuf = append(rawBuf, grp.pfx...)
						rawBuf = append(rawBuf, "r>"...)
					}
					rawBuf = append(rawBuf, '<')
					rawBuf = append(rawBuf, grp.pfx...)
					rawBuf = append(rawBuf, 't')
					if newText[0] == ' ' || newText[len(newText)-1] == ' ' {
						rawBuf = append(rawBuf, ` xml:space="preserve"`...)
					}
					rawBuf = append(rawBuf, '>')
					rawBuf = appendXMLEscaped(rawBuf, newText)
					rawBuf = append(rawBuf, "</"...)
					rawBuf = append(rawBuf, grp.pfx...)
					rawBuf = append(rawBuf, "t>"...)
					if !sp.inRun {
						rawBuf = append(rawBuf, "</"...)
						rawBuf = append(rawBuf, grp.pfx...)
						rawBuf = append(rawBuf, "r>"...)
					}
					patches = append(patches, editPatch{start: sp.innerStart, end: sp.innerEnd, val: string(rawBuf), raw: true})
				}
				continue
			}
			if newText != sp.text {
				patches = append(patches, editPatch{start: sp.innerStart, end: sp.innerEnd, val: newText})
			}
		}
	}
	if len(patches) == 0 {
		return rawXML, totalCount
	}
	sort.Slice(patches, func(i, j int) bool { return patches[i].start < patches[j].start })
	out := make([]byte, 0, len(rawXML)+64)
	cursor := 0
	for _, pt := range patches {
		if pt.start < cursor {
			continue
		}
		out = append(out, rawXML[cursor:pt.start]...)
		if pt.raw {
			out = append(out, pt.val...)
		} else {
			out = appendXMLEscaped(out, pt.val)
		}
		cursor = pt.end
	}
	out = append(out, rawXML[cursor:]...)
	return out, totalCount
}

// smartArtReplaceXMLTextNodes 在保留XML全部标签与格式属性前提下精准替换DrawingML段落内<a:t>文本节点(支持跨Run拆分占位符)
// 入参: rawXML 原始XML字节, keys 按长度降序排列的待替换键切片, replacements 替换映射表
// 返回: []byte 替换后的XML字节, int 实际替换次数
func smartArtReplaceXMLTextNodes(rawXML []byte, keys []string, replacements map[string]string) ([]byte, int) {
	if len(rawXML) == 0 || len(keys) == 0 {
		return rawXML, 0
	}
	sortedKeys := make([]string, 0, len(keys))
	for _, k := range keys {
		if k != "" {
			sortedKeys = append(sortedKeys, k)
		}
	}
	if len(sortedKeys) == 0 {
		return rawXML, 0
	}
	sort.SliceStable(sortedKeys, func(i, j int) bool {
		if len(sortedKeys[i]) != len(sortedKeys[j]) {
			return len(sortedKeys[i]) > len(sortedKeys[j])
		}
		return sortedKeys[i] < sortedKeys[j]
	})
	return smartArtReplaceXMLParagraphs(rawXML, func(full string) ([]smartArtTextMatch, int) {
		if full == "" {
			return nil, 0
		}
		var matches []smartArtTextMatch
		cnt := 0
		for pos := 0; pos < len(full); {
			matched := false
			for _, k := range sortedKeys {
				if strings.HasPrefix(full[pos:], k) {
					matches = append(matches, smartArtTextMatch{start: pos, end: pos + len(k), val: replacements[k]})
					pos += len(k)
					cnt++
					matched = true
					break
				}
			}
			if !matched {
				_, sz := utf8.DecodeRuneInString(full[pos:])
				if sz < 1 {
					sz = 1
				}
				pos += sz
			}
		}
		return matches, cnt
	})
}

// smartArtReplaceXMLTextNodesRegexp 在保留XML全部标签与格式属性前提下按独立段落跨Run执行正则替换
// 入参: rawXML 原始XML字节, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: []byte 替换后的XML字节, int 实际替换次数
func smartArtReplaceXMLTextNodesRegexp(rawXML []byte, re *regexp.Regexp, repl string) ([]byte, int) {
	if len(rawXML) == 0 || re == nil {
		return rawXML, 0
	}
	return smartArtReplaceXMLParagraphs(rawXML, func(full string) ([]smartArtTextMatch, int) {
		locs := re.FindAllStringSubmatchIndex(full, -1)
		if len(locs) == 0 {
			return nil, 0
		}
		matches := make([]smartArtTextMatch, 0, len(locs))
		for _, loc := range locs {
			if len(loc) < 2 {
				continue
			}
			expanded := string(re.ExpandString(nil, repl, full, loc))
			matches = append(matches, smartArtTextMatch{start: loc[0], end: loc[1], val: expanded})
		}
		return matches, len(matches)
	})
}

// replaceSmartArtText 同时精准替换SmartArtParts的DataXML与DrawingXML中的<a:t>文本节点并返回替换次数
// 入参: parts 自包含SmartArt资源包指针, replacements 旧文本到新文本的映射表
// 返回: int 替换发生的逻辑次数
func replaceSmartArtText(parts *SmartArtParts, replacements map[string]string) int {
	if parts == nil || len(replacements) == 0 {
		return 0
	}
	keys := make([]string, 0, len(replacements))
	for k := range replacements {
		if k != "" {
			keys = append(keys, k)
		}
	}
	if len(keys) == 0 {
		return 0
	}
	sort.Slice(keys, func(i, j int) bool {
		if len(keys[i]) != len(keys[j]) {
			return len(keys[i]) > len(keys[j])
		}
		return keys[i] < keys[j]
	})
	var dataCount, drawCount int
	if len(parts.DataXML) > 0 {
		parts.DataXML, dataCount = smartArtReplaceXMLTextNodes(parts.DataXML, keys, replacements)
	}
	if len(parts.DrawingXML) > 0 {
		parts.DrawingXML, drawCount = smartArtReplaceXMLTextNodes(parts.DrawingXML, keys, replacements)
	}
	if dataCount >= drawCount {
		return dataCount
	}
	return drawCount
}

// replaceSmartArtTextRegexp 按独立节点与段落对SmartArtParts的DataXML与DrawingXML执行原生正则替换并返回替换次数
// 入参: parts 自包含SmartArt资源包指针, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: int 替换发生的逻辑次数
func replaceSmartArtTextRegexp(parts *SmartArtParts, re *regexp.Regexp, repl string) int {
	if parts == nil || re == nil {
		return 0
	}
	var dataCount, drawCount int
	if len(parts.DataXML) > 0 {
		parts.DataXML, dataCount = smartArtReplaceXMLTextNodesRegexp(parts.DataXML, re, repl)
	}
	if len(parts.DrawingXML) > 0 {
		parts.DrawingXML, drawCount = smartArtReplaceXMLTextNodesRegexp(parts.DrawingXML, re, repl)
	}
	if dataCount >= drawCount {
		return dataCount
	}
	return drawCount
}

// smartArtMediaContentType 按图片扩展名与二进制魔数推断标准MIME内容类型与扩展名
// 入参: name 文件名, data 图片原始字节
// 返回: string 扩展名(不含点), string MIME内容类型
func smartArtMediaContentType(name string, data []byte) (string, string) {
	ext := strings.TrimPrefix(strings.ToLower(path.Ext(name)), ".")
	if ext == "" {
		ext = strings.ToLower(smartArtImageFormatFromPath(name, data))
	}
	switch ext {
	case "jpg", "jpeg":
		return ext, "image/jpeg"
	case "gif":
		return "gif", "image/gif"
	case "webp":
		return "webp", "image/webp"
	case "svg":
		return "svg", "image/svg+xml"
	case "emf":
		return "emf", "image/x-emf"
	case "wmf":
		return "wmf", "image/x-wmf"
	case "bmp":
		return "bmp", "image/bmp"
	case "tif", "tiff":
		return ext, "image/tiff"
	default:
		return "png", "image/png"
	}
}

// writeSmartArtParts 将自包含SmartArtParts无损写出到OPC容器并自动注册媒体文件与部件关系
// 入参: ow OPC容器写出器, partPrefix 宿主根路径前缀(如"word"或"ppt"), seq 起始序号, parts 自包含SmartArt资源包指针
// 返回: string data部件路径, string layout部件路径, string quickStyle部件路径, string colors部件路径, string drawing部件路径
func writeSmartArtParts(ow *opcWriter, partPrefix string, seq int, parts *SmartArtParts) (dataTarget, layoutTarget, styleTarget, colorTarget, drawingTarget string) {
	if ow == nil || parts == nil {
		return "", "", "", "", ""
	}
	prefix := strings.Trim(cleanOPCPartPath(partPrefix), "/")
	joinPart := func(rel string) string {
		if prefix == "" {
			return rel
		}
		return prefix + "/" + rel
	}
	idx := seq
	if idx <= 0 {
		idx = 1
	}
	for {
		s := strconv.Itoa(idx)
		if !ow.hasPart(joinPart("diagrams/data"+s+".xml")) &&
			!ow.hasPart(joinPart("diagrams/layout"+s+".xml")) &&
			!ow.hasPart(joinPart("diagrams/quickStyle"+s+".xml")) &&
			!ow.hasPart(joinPart("diagrams/colors"+s+".xml")) &&
			!ow.hasPart(joinPart("diagrams/drawing"+s+".xml")) {
			break
		}
		idx++
	}
	numStr := strconv.Itoa(idx)
	if len(parts.DataXML) > 0 {
		dataTarget = joinPart("diagrams/data" + numStr + ".xml")
		ow.addPart(dataTarget, smartArtCTData, bytes.Clone(parts.DataXML))
	}
	if len(parts.LayoutXML) > 0 {
		layoutTarget = joinPart("diagrams/layout" + numStr + ".xml")
		ow.addPart(layoutTarget, smartArtCTLayout, bytes.Clone(parts.LayoutXML))
	}
	if len(parts.QuickStyleXML) > 0 {
		styleTarget = joinPart("diagrams/quickStyle" + numStr + ".xml")
		ow.addPart(styleTarget, smartArtCTQuickStyle, bytes.Clone(parts.QuickStyleXML))
	}
	if len(parts.ColorXML) > 0 {
		colorTarget = joinPart("diagrams/colors" + numStr + ".xml")
		ow.addPart(colorTarget, smartArtCTColors, bytes.Clone(parts.ColorXML))
	}
	if len(parts.DrawingXML) > 0 {
		drawingTarget = joinPart("diagrams/drawing" + numStr + ".xml")
		ow.addPart(drawingTarget, smartArtCTDrawing, bytes.Clone(parts.DrawingXML))
	}
	if len(parts.Images) > 0 {
		imgKeys := make([]string, 0, len(parts.Images))
		for k := range parts.Images {
			imgKeys = append(imgKeys, k)
		}
		sort.Strings(imgKeys)
		keyToMediaName := make(map[string]string, len(imgKeys))
		for _, k := range imgKeys {
			imgData := parts.Images[k]
			if len(imgData) == 0 {
				continue
			}
			base := path.Base(cleanOPCPartPath(k))
			if base == "" || base == "." || base == "/" {
				base = "image.png"
			}
			mediaName := base
			mediaPath := joinPart("media/" + mediaName)
			if ow.hasPart(mediaPath) {
				ext := path.Ext(base)
				stem := strings.TrimSuffix(base, ext)
				for n := 1; ; n++ {
					cand := stem + "_sa" + numStr + "_" + strconv.Itoa(n) + ext
					candPath := joinPart("media/" + cand)
					if !ow.hasPart(candPath) {
						mediaName = cand
						mediaPath = candPath
						break
					}
				}
			}
			ext, mime := smartArtMediaContentType(mediaName, imgData)
			ow.setDefaultContentType(ext, mime)
			ow.addPart(mediaPath, mime, bytes.Clone(imgData))
			keyToMediaName[k] = mediaName
		}
		relIDs := make([]string, 0, len(parts.ImageRels))
		for rid := range parts.ImageRels {
			relIDs = append(relIDs, rid)
		}
		sort.Strings(relIDs)
		for _, rid := range relIDs {
			mediaName := keyToMediaName[parts.ImageRels[rid]]
			if mediaName == "" {
				continue
			}
			relTarget := "../media/" + mediaName
			needle := []byte(`"` + rid + `"`)
			bound := false
			if drawingTarget != "" && bytes.Contains(parts.DrawingXML, needle) {
				ow.addPartRel(drawingTarget, rid, relTypeImage, relTarget)
				bound = true
			}
			if dataTarget != "" && bytes.Contains(parts.DataXML, needle) {
				ow.addPartRel(dataTarget, rid, relTypeImage, relTarget)
				bound = true
			}
			if !bound {
				if drawingTarget != "" {
					ow.addPartRel(drawingTarget, rid, relTypeImage, relTarget)
				}
				if dataTarget != "" {
					ow.addPartRel(dataTarget, rid, relTypeImage, relTarget)
				}
			}
		}
	}
	return dataTarget, layoutTarget, styleTarget, colorTarget, drawingTarget
}

// parseSmartArtDrawingTree 从<dsp:drawing>XML解析完整的顶级形状节点树
// 入参: data drawing部件XML字节
// 返回: []*smartArtDrawNode 顶级形状节点切片
func parseSmartArtDrawingTree(data []byte) []*smartArtDrawNode {
	nodes, _ := parseSmartArtDrawingTreeWithXfrm(data)
	return nodes
}

// parseSmartArtDrawingTreeWithXfrm 从<dsp:drawing>XML解析顶级形状节点树及<dsp:spTree>可选根坐标变换
// 入参: data drawing部件XML字节
// 返回: []*smartArtDrawNode 顶级形状节点切片, dmlTransform 根形状树可选坐标变换
func parseSmartArtDrawingTreeWithXfrm(data []byte) ([]*smartArtDrawNode, dmlTransform) {
	processed, err := preprocessMCEXML(data)
	if err != nil {
		return nil, dmlTransform{}
	}
	return parseSmartArtDrawingTreeWithXfrmPreprocessed(processed, nil)
}

// parseSmartArtDrawingTreeWithXfrmPreprocessed 在给定限额下从已完成MCE预处理的<dsp:drawing>解析顶级形状节点树
// 入参: data 已预处理的drawing部件XML字节, lim SmartArt限额控制对象
// 返回: []*smartArtDrawNode 顶级形状节点切片, dmlTransform 根形状树可选坐标变换
func parseSmartArtDrawingTreeWithXfrmPreprocessed(data []byte, lim *smartArtLimits) ([]*smartArtDrawNode, dmlTransform) {
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("spTree") {
			return scanSmartArtShapeTreeWithLimits(sc, lim)
		}
	}
	return nil, dmlTransform{}
}

// scanSmartArtShapeTreeWithLimits 在给定限额下扫描<dsp:spTree>内部的根grpSpPr变换与全部子形状节点
// 入参: sc XML流式扫描器, lim SmartArt限额控制对象
// 返回: []*smartArtDrawNode 解析出的子节点切片, dmlTransform 根组合坐标变换
func scanSmartArtShapeTreeWithLimits(sc *xmlScanner, lim *smartArtLimits) ([]*smartArtDrawNode, dmlTransform) {
	var nodes []*smartArtDrawNode
	var treeXfrm dmlTransform
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "grpSpPr":
					sp := scanDMLShapeProps(sc)
					if sp.HasTransform {
						treeXfrm = sp.Transform
					}
					continue
				case "sp":
					if n := scanSmartArtShapeNode(sc, false); n != nil {
						nodes = append(nodes, n)
					}
					continue
				case "cxnSp":
					if n := scanSmartArtShapeNode(sc, true); n != nil {
						nodes = append(nodes, n)
					}
					continue
				case "grpSp":
					if n := scanSmartArtGroupNodeWithLimits(sc, 0, lim); n != nil {
						nodes = append(nodes, n)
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
	return nodes, treeXfrm
}

// scanSmartArtShapeNode 扫描单个<dsp:sp>或<dsp:cxnSp>的图形属性、样式引用、文本变换与富文本体
// 入参: sc XML流式扫描器, isCxn 是否为连接线形状
// 返回: *smartArtDrawNode 解析出的形状节点
func scanSmartArtShapeNode(sc *xmlScanner, isCxn bool) *smartArtDrawNode {
	n := &smartArtDrawNode{isCxn: isCxn}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "spPr":
					n.spPr = scanDMLShapeProps(sc)
					continue
				case "style":
					n.style = scanSmartArtStyle(sc)
					continue
				case "txXfrm":
					n.hasTxXfrm = true
					n.txXfrm = scanDMLTransform(sc)
					continue
				case "txBody":
					n.txBody = scanSmartArtTextBody(sc)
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
	return n
}

// scanSmartArtGroupNodeWithLimits 在给定限额下扫描<dsp:grpSp>组合变换与递归子形状列表
// 入参: sc XML流式扫描器, nestDepth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: *smartArtDrawNode 解析出的组合节点
func scanSmartArtGroupNodeWithLimits(sc *xmlScanner, nestDepth int, lim *smartArtLimits) *smartArtDrawNode {
	if smartArtLimitsDepthExceeded(lim, nestDepth) {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil
	}
	n := &smartArtDrawNode{isGroup: true}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "grpSpPr":
					n.spPr = scanDMLShapeProps(sc)
					continue
				case "sp":
					if ch := scanSmartArtShapeNode(sc, false); ch != nil {
						n.children = append(n.children, ch)
					}
					continue
				case "cxnSp":
					if ch := scanSmartArtShapeNode(sc, true); ch != nil {
						n.children = append(n.children, ch)
					}
					continue
				case "grpSp":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanSmartArtGroupNodeWithLimits(sc, nestDepth+1, lim); ch != nil {
						n.children = append(n.children, ch)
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
	return n
}

// scanSmartArtStyle 扫描<dsp:style>内的lnRef、fillRef与fontRef颜色定义
// 入参: sc XML流式扫描器
// 返回: smartArtStyleRef 解析出的样式引用
func scanSmartArtStyle(sc *xmlScanner) smartArtStyleRef {
	var st smartArtStyleRef
	if sc.kind != xmlStart {
		return st
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "lnRef":
					idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
					st.lnIdx = int(idx)
					if sc.kind == xmlStart {
						st.lnColor = scanChildDMLColor(sc)
					}
					continue
				case "fillRef":
					idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
					st.fillIdx = int(idx)
					if sc.kind == xmlStart {
						st.fillColor = scanChildDMLColor(sc)
					}
					continue
				case "fontRef":
					if sc.kind == xmlStart {
						st.fontColor = scanChildDMLColor(sc)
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
	return st
}

// scanSmartArtTextBody 扫描<dsp:txBody>的bodyPr与全部<a:p>段落
// 入参: sc XML流式扫描器
// 返回: *smartArtTextBody 解析出的文本框内容
func scanSmartArtTextBody(sc *xmlScanner) *smartArtTextBody {
	tb := &smartArtTextBody{
		lIns:   smartArtDefaultInsetLR,
		tIns:   smartArtDefaultInsetTB,
		rIns:   smartArtDefaultInsetLR,
		bIns:   smartArtDefaultInsetTB,
		anchor: "ctr",
		wrap:   true,
	}
	if sc.kind != xmlStart {
		return tb
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "bodyPr":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "lIns")); ok {
						tb.lIns = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "tIns")); ok {
						tb.tIns = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rIns")); ok {
						tb.rIns = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "bIns")); ok {
						tb.bIns = emuToPt(v)
					}
					if anc, ok := sc.attrString("anchor"); ok && anc != "" {
						tb.anchor = anc
					}
					if w, ok := sc.attrString("wrap"); ok && w == "none" {
						tb.wrap = false
					}
					if rot, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "rot")); ok {
						tb.rot = rot
					}
					if v, ok := sc.attrString("vert"); ok && v != "" {
						tb.vert = v
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "numCol")); ok && v > 1 {
						tb.numCol = int(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "spcCol")); ok && v > 0 {
						tb.spcCol = emuToPt(v)
					}
					if v, ok := sc.attrString("rtlCol"); ok {
						tb.rtlCol = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("anchorCtr"); ok {
						tb.anchorCtr = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("upright"); ok {
						tb.upright = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("spcFirstLastPara"); ok {
						tb.spcFirstLast = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("vertOverflow"); ok && v != "" {
						tb.vertOverflow = v
					}
					if v, ok := sc.attrString("horzOverflow"); ok && v != "" {
						tb.horzOverflow = v
					}
					if sc.kind == xmlStart {
						bDepth := 1
						for bDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if bDepth == 1 {
									switch string(sc.local) {
									case "noAutofit":
										tb.autoFit = "none"
									case "spAutoFit":
										tb.autoFit = "shape"
									case "normAutofit":
										tb.autoFit = "norm"
										if fs, ok := parseDMLPercentBytes(attrOrEmpty(sc, "fontScale")); ok && fs > 0 {
											tb.hasFontScale = true
											tb.fontScale = fs
										}
										if lr, ok := parseDMLPercentBytes(attrOrEmpty(sc, "lnSpcReduction")); ok && lr >= 0 {
											tb.hasLnSpcRed = true
											tb.lnSpcRed = lr
										}
									case "prstTxWarp":
										tb.textWarp = sc.attrValue("prst")
										if sc.kind == xmlStart {
											tb.textWarpAdj = scanPresetAdjustValues(sc)
										}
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
					continue
				case "p":
					tb.paras = append(tb.paras, scanSmartArtTextPara(sc))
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
	return tb
}

// scanSmartArtTextPara 扫描单个DrawingML<a:p>段落属性与全部文本片段
// 入参: sc XML流式扫描器
// 返回: smartArtTextPara 解析出的段落结构
func scanSmartArtTextPara(sc *xmlScanner) smartArtTextPara {
	p := smartArtTextPara{align: "ctr"}
	if sc.kind != xmlStart {
		return p
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "pPr":
					if algn, ok := sc.attrString("algn"); ok && algn != "" {
						p.align = algn
						p.hasAlign = true
					}
					if rtlAttr, ok := sc.attrString("rtl"); ok {
						p.rtl = parseXMLBoolAttr(rtlAttr)
					}
					if lvlV, ok := parseIntBytes(attrOrEmpty(sc, "lvl")); ok && lvlV >= 0 {
						p.lvl = int(lvlV)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "marL")); ok && v >= 0 {
						p.indentLeft = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "marR")); ok && v >= 0 {
						p.indentRight = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "indent")); ok {
						p.firstLine = emuToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "defTabSz")); ok && v > 0 {
						p.defTabSize = emuToPt(v)
					}
					if v, ok := sc.attrString("hangingPunct"); ok {
						p.hangingPunct = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("eaLnBrk"); ok {
						p.hasEALnBrk = true
						p.eaLnBrk = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("latinLnBrk"); ok {
						p.latinLnBrk = parseXMLBoolAttr(v)
					}
					if sc.kind == xmlStart {
						pDepth := 1
						for pDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if pDepth == 1 {
									switch string(sc.local) {
									case "tabLst":
										if sc.kind == xmlStart {
											tDepth := 1
											for tDepth > 0 && sc.next() {
												switch sc.kind {
												case xmlStart, xmlSelfClose:
													if tDepth == 1 && sc.isLocal("tab") {
														if pos, ok := parseFloatBytes(attrOrEmpty(sc, "pos")); ok {
															al := sc.attrValue("algn")
															if al == "" {
																al = "l"
															}
															p.tabStops = append(p.tabStops, SlideTabStop{Pos: emuToPt(pos), Align: al})
														}
													}
													if sc.kind == xmlStart {
														tDepth++
													}
												case xmlEnd:
													tDepth--
												}
											}
											continue
										}
									case "lnSpc":
										if val, isPct, ok := pptxScanSpacingElement(sc); ok && val > 0 {
											if isPct {
												p.lineSpacing = val
											} else {
												p.lineSpacingPts = val
											}
										}
										continue
									case "spcBef":
										if val, isPct, ok := pptxScanSpacingElement(sc); ok && val > 0 && !isPct {
											p.spaceBefore = val
										}
										continue
									case "spcAft":
										if val, isPct, ok := pptxScanSpacingElement(sc); ok && val > 0 && !isPct {
											p.spaceAfter = val
										}
										continue
									case "buChar":
										p.bullet = sc.attrValue("char")
										p.buBlipRID = ""
										p.hasBuNone = false
									case "buAutoNum":
										p.buAutoNum = sc.attrValue("type")
										if p.buAutoNum == "" {
											p.buAutoNum = "arabicPeriod"
										}
										p.buStartAt = 0
										if sv, ok := parseIntBytes(attrOrEmpty(sc, "startAt")); ok && sv > 0 {
											if sv > smartArtMaxAutoNum {
												sv = smartArtMaxAutoNum
											}
											p.buStartAt = int(sv)
										}
										p.buBlipRID = ""
										p.hasBuNone = false
									case "buFont":
										if tf := sc.attrValue("typeface"); tf != "" {
											p.buFont = tf
										}
									case "buClr":
										if sc.kind == xmlStart {
											if c := scanChildDMLColor(sc); c.Kind != dmlColorNone {
												p.hasBuColor = true
												p.buColor = c
											}
											continue
										}
									case "buSzPct":
										if pct, ok := parseDMLPercentBytes(attrOrEmpty(sc, "val")); ok && pct > 0 {
											p.buSizePct = pct
											p.buSizePts = 0
										}
									case "buSzPts":
										if pts, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && pts > 0 {
											p.buSizePts = pts / 100.0
											p.buSizePct = 0
										}
									case "buBlip":
										if sc.kind == xmlStart {
											bDepth := 1
											for bDepth > 0 && sc.next() {
												switch sc.kind {
												case xmlStart, xmlSelfClose:
													if sc.isLocal("blip") {
														rid := sc.attrValue("embed")
														if rid == "" {
															rid = pptxAttrRID(sc)
														}
														if rid != "" {
															p.buBlipRID = rid
															p.bullet = ""
															p.buAutoNum = ""
															p.hasBuNone = false
														}
													}
													if sc.kind == xmlStart {
														bDepth++
													}
												case xmlEnd:
													bDepth--
												}
											}
											continue
										}
									case "buNone":
										p.bullet = ""
										p.buAutoNum = ""
										p.buStartAt = 0
										p.buBlipRID = ""
										p.hasBuNone = true
									case "defRPr":
										var u, st bool
										applySmartArtRunProps(sc, &p.defFontSize, &p.defFontFamily, &p.defFontEA, &p.defFontCS, &p.defLang, &p.defBold, &p.defItalic, &u, &st, &p.hasDefColor, &p.defColor)
										continue
									}
								}
								if sc.kind == xmlStart {
									pDepth++
								}
							case xmlEnd:
								pDepth--
							}
						}
					}
					continue
				case "r", "fld":
					r := scanSmartArtTextRun(sc)
					if r.text != "" {
						p.runs = append(p.runs, r)
					}
					continue
				case "tab":
					p.runs = append(p.runs, smartArtTextRun{text: "\t", isTab: true})
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "m":
					if sc.kind == xmlStart {
						if nd := pptxScanOMMLContainer(sc); nd != nil {
							p.runs = append(p.runs, smartArtTextRun{text: ommlExtractPlainText(nd), omml: nd})
						}
					}
					continue
				case "oMath", "oMathPara":
					if nd := parseOMMLMath(sc); nd != nil {
						p.runs = append(p.runs, smartArtTextRun{text: ommlExtractPlainText(nd), omml: nd})
					}
					continue
				case "br":
					p.runs = append(p.runs, smartArtTextRun{text: "\n"})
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
	return p
}

// scanSmartArtTextRun 扫描单个<a:r>或<a:fld>内的格式属性与文本内容
// 入参: sc XML流式扫描器
// 返回: smartArtTextRun 解析出的带格式文本片段
func scanSmartArtTextRun(sc *xmlScanner) smartArtTextRun {
	var r smartArtTextRun
	if sc.kind != xmlStart {
		return r
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "rPr":
					if rtlAttr, ok := sc.attrString("rtl"); ok {
						r.rtl = parseXMLBoolAttr(rtlAttr)
						r.hasRTL = true
					}
					applySmartArtRunPropsFull(sc, &r)
					continue
				case "t":
					if sc.kind == xmlStart {
						r.text += sc.readElementText()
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
	return r
}

// applySmartArtRunProps 解析<a:rPr>或<a:defRPr>的字号、粗斜体、拉丁/东亚/复杂脚本三槽字体、语言与纯色填充
// 入参: sc XML流式扫描器, fontSize 字号输出指针, fontFamily 拉丁字体族输出指针, fontEA 东亚字体族输出指针, fontCS 复杂脚本字体族输出指针, lang 语言码输出指针, bold 加粗标志输出指针, italic 斜体标志输出指针, underline 下划线标志输出指针, strike 删除线标志输出指针, hasColor 颜色有效标志输出指针, color 颜色规格输出指针
func applySmartArtRunProps(sc *xmlScanner, fontSize *float64, fontFamily, fontEA, fontCS, lang *string, bold, italic, underline, strike, hasColor *bool, color *dmlColorSpec) {
	r := smartArtTextRun{
		fontSize:  *fontSize,
		bold:      *bold,
		italic:    *italic,
		underline: *underline,
		strike:    *strike,
		hasColor:  *hasColor,
		color:     *color,
	}
	if fontFamily != nil {
		r.fontFamily = *fontFamily
	}
	if fontEA != nil {
		r.fontEA = *fontEA
	}
	if fontCS != nil {
		r.fontCS = *fontCS
	}
	if lang != nil {
		r.lang = *lang
	}
	applySmartArtRunPropsFull(sc, &r)
	*fontSize = r.fontSize
	*bold = r.bold
	*italic = r.italic
	*underline = r.underline
	*strike = r.strike || r.doubleStrike
	*hasColor = r.hasColor
	*color = r.color
	if fontFamily != nil {
		*fontFamily = r.fontFamily
	}
	if fontEA != nil {
		*fontEA = r.fontEA
	}
	if fontCS != nil {
		*fontCS = r.fontCS
	}
	if lang != nil {
		*lang = r.lang
	}
}

// applySmartArtRunPropsFull 解析SmartArt<a:rPr>完整富文本属性（含填充、描边、高亮、上下标、字距、下划线样式、特效与超链接）
// 入参: sc XML流式扫描器, r 目标SmartArt文本片段指针
func applySmartArtRunPropsFull(sc *xmlScanner, r *smartArtTextRun) {
	if sz, ok := parseFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
		r.fontSize = sz / 100.0
	}
	if b, ok := sc.attrString("b"); ok {
		r.bold = parseXMLBoolAttr(b)
	}
	if it, ok := sc.attrString("i"); ok {
		r.italic = parseXMLBoolAttr(it)
	}
	if u, ok := sc.attrString("u"); ok && u != "" {
		r.underline, r.underlineStyle = pptxMapUnderlineStyle(u)
	}
	if st, ok := sc.attrString("strike"); ok && st != "" && st != "noStrike" {
		if st == "dblStrike" {
			r.doubleStrike = true
		} else {
			r.strike = true
		}
	}
	if bl, ok := parseFloatBytes(attrOrEmpty(sc, "baseline")); ok {
		r.baseline = bl / 100000.0
	}
	if spc, ok := parseFloatBytes(attrOrEmpty(sc, "spc")); ok {
		r.charSpacing = spc / 100.0
	}
	if capAttr, ok := sc.attrString("cap"); ok && capAttr != "" {
		r.cap = capAttr
	}
	if lv, ok := sc.attrString("lang"); ok && lv != "" {
		r.lang = lv
	}
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "noFill":
					r.hasFill = true
					r.fill = dmlFill{Kind: dmlFillNone}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "solidFill", "gradFill", "pattFill", "blipFill":
					fill := scanDMLFill(sc)
					if fill.Kind != dmlFillInherit {
						r.hasFill = true
						r.fill = fill
						if fill.Kind == dmlFillSolid && fill.Color.Kind != dmlColorNone {
							r.hasColor = true
							r.color = fill.Color
						}
					}
					continue
				case "ln":
					r.hasStroke = true
					r.stroke = scanDMLStroke(sc)
					continue
				case "highlight":
					if sc.kind == xmlStart {
						if c := scanChildDMLColor(sc); c.Kind != dmlColorNone {
							r.hasHighlight = true
							r.highlight = c
						}
						continue
					}
				case "uFill", "uLn":
					if sc.kind == xmlStart {
						if c := scanChildDMLColor(sc); c.Kind != dmlColorNone {
							r.hasULColor = true
							r.ulColor = c
						}
						continue
					}
				case "effectLst", "effectDag":
					r.hasEffects = true
					r.effects = dmlScanEffects(sc)
					continue
				case "hlinkClick":
					if rid := pptxAttrRID(sc); rid != "" {
						r.linkRID = rid
					}
					if act := sc.attrValue("action"); act != "" {
						r.linkURI = act
					} else if tip := sc.attrValue("tooltip"); tip != "" && strings.Contains(tip, "://") {
						r.linkURI = tip
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "latin":
					if tf := sc.attrValue("typeface"); tf != "" {
						r.fontFamily = tf
					}
				case "ea":
					if tf := sc.attrValue("typeface"); tf != "" {
						r.fontEA = tf
					}
				case "cs":
					if tf := sc.attrValue("typeface"); tf != "" {
						r.fontCS = tf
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

// measureSmartArtTreeBounds 递归计算<dsp:spTree>所有形状经变换后的联合外接矩形
// 入参: nodes 形状节点列表, parentMat 父级仿射变换矩阵
// 返回: gfxgo.Rect 联合外接矩形, bool 是否存在有效几何边界
func measureSmartArtTreeBounds(nodes []*smartArtDrawNode, parentMat gfxgo.Matrix) (gfxgo.Rect, bool) {
	return measureSmartArtTreeBoundsDepth(nodes, parentMat, 0)
}

// measureSmartArtTreeBoundsDepth 按嵌套深度上限递归计算<dsp:spTree>节点树联合外接矩形
// 入参: nodes 形状节点列表, parentMat 父级仿射变换矩阵, depth 当前嵌套深度
// 返回: gfxgo.Rect 联合外接矩形, bool 是否存在有效几何边界
func measureSmartArtTreeBoundsDepth(nodes []*smartArtDrawNode, parentMat gfxgo.Matrix, depth int) (gfxgo.Rect, bool) {
	return measureSmartArtTreeBoundsDepthWithLimits(nodes, parentMat, depth, nil)
}

// measureSmartArtTreeBoundsDepthWithLimits 在给定限额下递归计算<dsp:spTree>节点树联合外接矩形
// 入参: nodes 形状节点列表, parentMat 父级仿射变换矩阵, depth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: gfxgo.Rect 联合外接矩形, bool 是否存在有效几何边界
func measureSmartArtTreeBoundsDepthWithLimits(nodes []*smartArtDrawNode, parentMat gfxgo.Matrix, depth int, lim *smartArtLimits) (gfxgo.Rect, bool) {
	if smartArtLimitsDepthExceeded(lim, depth) {
		return gfxgo.Rect{}, false
	}
	var union gfxgo.Rect
	has := false
	addRect := func(r gfxgo.Rect) {
		if !has {
			union = r
			has = true
			return
		}
		if r.Min.X < union.Min.X {
			union.Min.X = r.Min.X
		}
		if r.Min.Y < union.Min.Y {
			union.Min.Y = r.Min.Y
		}
		if r.Max.X > union.Max.X {
			union.Max.X = r.Max.X
		}
		if r.Max.Y > union.Max.Y {
			union.Max.Y = r.Max.Y
		}
	}
	for _, n := range nodes {
		if n.isGroup {
			gm := parentMat
			if n.spPr.HasTransform {
				gm = parentMat.Mul(dmlGroupChildMatrix(n.spPr.Transform))
			}
			if cb, ok := measureSmartArtTreeBoundsDepthWithLimits(n.children, gm, depth+1, lim); ok {
				addRect(cb)
			}
			continue
		}
		if n.spPr.HasTransform && (n.spPr.Transform.W > 0 || n.spPr.Transform.H > 0) {
			m := parentMat.Mul(dmlTransformMatrix(n.spPr.Transform))
			addRect(gfxgo.RectXYWH(0, 0, n.spPr.Transform.W, n.spPr.Transform.H).Transform(m))
		}
		if n.hasTxXfrm && (n.txXfrm.W > 0 || n.txXfrm.H > 0) {
			m := parentMat.Mul(dmlTransformMatrix(n.txXfrm))
			addRect(gfxgo.RectXYWH(0, 0, n.txXfrm.W, n.txXfrm.H).Transform(m))
		}
	}
	return union, has
}

// renderSmartArtDrawNodes 递归将<dsp:spTree>节点树渲染为带坐标变换、同级同步字号缩放与3D倒角挤出的SceneElement列表
// 入参: nodes 形状节点列表, parentMat 父级仿射变换矩阵, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, resolveBlip 图片关系解析回调, out 场景元素输出切片指针
func renderSmartArtDrawNodes(nodes []*smartArtDrawNode, parentMat gfxgo.Matrix, theme *themeData, clrMap map[string]string, fonts *fontCatalog, resolveBlip func(string) ([]byte, string, bool), out *[]SceneElement) {
	renderSmartArtDrawNodesDepth(nodes, parentMat, theme, clrMap, fonts, resolveBlip, out, 0)
}

// renderSmartArtDrawNodesDepth 按嵌套深度上限递归渲染<dsp:spTree>节点树
// 入参: nodes 形状节点列表, parentMat 父级仿射变换矩阵, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, resolveBlip 图片关系解析回调, out 场景元素输出切片指针, depth 当前嵌套深度
func renderSmartArtDrawNodesDepth(nodes []*smartArtDrawNode, parentMat gfxgo.Matrix, theme *themeData, clrMap map[string]string, fonts *fontCatalog, resolveBlip func(string) ([]byte, string, bool), out *[]SceneElement, depth int) {
	renderSmartArtDrawNodesDepthWithLimits(nodes, parentMat, theme, clrMap, fonts, resolveBlip, out, depth, resolveSmartArtLimits(nil, fonts, ""))
}

// renderSmartArtDrawNodesDepthWithLimits 在给定限额下按嵌套深度递归渲染<dsp:spTree>节点树
// 入参: nodes 形状节点列表, parentMat 父级仿射变换矩阵, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, resolveBlip 图片关系解析回调, out 场景元素输出切片指针, depth 当前嵌套深度, lim SmartArt限额控制对象
func renderSmartArtDrawNodesDepthWithLimits(nodes []*smartArtDrawNode, parentMat gfxgo.Matrix, theme *themeData, clrMap map[string]string, fonts *fontCatalog, resolveBlip func(string) ([]byte, string, bool), out *[]SceneElement, depth int, lim *smartArtLimits) {
	if smartArtLimitsDepthExceeded(lim, depth) {
		return
	}
	siblingMinScale := 1.0
	for _, n := range nodes {
		if n.isGroup || n.isCxn || n.txBody == nil || len(n.txBody.paras) == 0 || n.txBody.autoFit == "none" {
			continue
		}
		txXf := n.spPr.Transform
		if n.hasTxXfrm && (n.txXfrm.W > 0 || n.txXfrm.H > 0) {
			txXf = n.txXfrm
		}
		if txXf.W <= 2 || txXf.H <= 2 {
			continue
		}
		normParas := smartArtNormalizeParas(n.txBody, theme, true)
		if len(normParas) == 0 {
			continue
		}
		s := computeSmartArtTextBodyScaleForParas(n.txBody, normParas, txXf, theme, fonts, siblingMinScale)
		if s < siblingMinScale {
			siblingMinScale = s
		}
	}
	for _, n := range nodes {
		if n.isGroup {
			gm := parentMat
			if n.spPr.HasTransform {
				gm = parentMat.Mul(dmlGroupChildMatrix(n.spPr.Transform))
			}
			renderSmartArtDrawNodesDepthWithLimits(n.children, gm, theme, clrMap, fonts, resolveBlip, out, depth+1, lim)
			continue
		}
		sp := n.spPr
		if sp.PresetGeometry == "" && sp.CustomGeometry == nil {
			if n.isCxn {
				sp.PresetGeometry = "line"
			} else {
				sp.PresetGeometry = "rect"
			}
		}
		if sp.Fill.Kind == dmlFillInherit && !n.isCxn && n.style.fillIdx > 0 && n.style.fillColor.Kind != dmlColorNone {
			sp.Fill = dmlFill{Kind: dmlFillSolid, Color: n.style.fillColor}
		}
		if !sp.Stroke.HasLine && n.style.lnIdx > 0 && n.style.lnColor.Kind != dmlColorNone {
			w := 0.75
			if n.style.lnIdx >= 2 {
				w = 1.25
			}
			sp.Stroke = dmlStroke{
				HasLine:  true,
				Width:    w,
				Fill:     dmlFill{Kind: dmlFillSolid, Color: n.style.lnColor},
				Cap:      gfxgo.CapButt,
				Join:     gfxgo.JoinMiter,
				MiterLim: 8.0,
			}
		}
		hasDarkFill := false
		if sp.Fill.Kind == dmlFillSolid {
			if c, ok := theme.resolveColor(sp.Fill.Color, clrMap, nil); ok && c.A > 0.4 {
				hasDarkFill = colorLuminance(c) < 0.48
			}
		}
		if sp.HasTransform && (sp.Transform.W > 0 || sp.Transform.H > 0) {
			var back3D, front3D []SceneElement
			if dmlHas3D(sp.Shape3D) {
				back3D, front3D = dmlShape3DElements(sp, theme, clrMap, nil)
			}
			elems := dmlShapeToSceneElements(sp, theme, clrMap, nil, resolveBlip)
			if len(back3D) > 0 || len(front3D) > 0 {
				for i := range elems {
					if elems[i].Kind == SceneElementImage && elems[i].Image != nil && elems[i].Image.Shape3D != nil {
						if elems[i].Image.Shape3D.Z != 0 {
							elems[i].Image.Shape3D = &Drawing3DShape{Z: elems[i].Image.Shape3D.Z}
						} else {
							elems[i].Image.Shape3D = nil
						}
					}
				}
			}
			combined := make([]SceneElement, 0, len(back3D)+len(elems)+len(front3D))
			combined = append(combined, back3D...)
			combined = append(combined, elems...)
			combined = append(combined, front3D...)
			groupDepth := 0
			for i := range combined {
				if combined[i].Kind == SceneElementGroupPop {
					if groupDepth > 0 {
						groupDepth--
					}
					continue
				}
				if groupDepth == 0 {
					prefixSceneElementMatrix(&combined[i], parentMat)
				}
				if combined[i].Kind == SceneElementGroupPush {
					groupDepth++
				}
			}
			*out = append(*out, combined...)
		}
		if n.txBody != nil && len(n.txBody.paras) > 0 {
			txXf := sp.Transform
			if n.hasTxXfrm && (n.txXfrm.W > 0 || n.txXfrm.H > 0) {
				txXf = n.txXfrm
			}
			if txXf.W > 0 && txXf.H > 0 {
				tbCopy := *n.txBody
				if !n.isCxn && tbCopy.autoFit != "none" {
					tbCopy.maxScale = siblingMinScale
				}
				renderSmartArtTextBodyWithResolver(&tbCopy, txXf, parentMat, n.style, hasDarkFill, theme, clrMap, fonts, resolveBlip, out)
			}
		}
	}
}

// buildSmartArtSpanSceneText 为单段经BiDi视觉重排后的SmartArt文本切片构造支持RTL逻辑整形的SceneText
// 入参: fonts 字体目录, x 起始横坐标, y 起始纵坐标, fontSize 字号, family 字体族名, bold 是否加粗, italic 是否斜体, color 文本颜色, seg 文本内容, rtl 是否从右向左排版
// 返回: *SceneText 构建的场景文本元素
func buildSmartArtSpanSceneText(fonts *fontCatalog, x, y, fontSize float64, family string, bold, italic bool, color gfxgo.Color, seg string, rtl bool) *SceneText {
	if !rtl {
		return buildSceneText(fonts, x, y, fontSize, family, bold, italic, color, seg)
	}
	asc, desc, _ := fonts.lineMetrics(family, bold, italic, fontSize)
	posGlyphs, totalW := fonts.measureRunesWithWeight(family, 0, bold, italic, fontSize, seg, true)
	glyphs := make([]SceneGlyph, 0, len(posGlyphs))
	for _, pg := range posGlyphs {
		glyphs = append(glyphs, buildSceneGlyph(fonts, pg, 0, family, bold, italic))
	}
	visText := seg
	if brs := shapeBiDiText(seg, true); len(brs) > 0 {
		var sb strings.Builder
		for _, br := range brs {
			sb.WriteString(br.Text)
		}
		if sb.Len() > 0 {
			visText = sb.String()
		}
	}
	return &SceneText{
		X:          x,
		Y:          y,
		Width:      totalW,
		Height:     asc + desc,
		FontSize:   fontSize,
		Baseline:   y + asc,
		FontFamily: family,
		Bold:       bold,
		Italic:     italic,
		Color:      color,
		Text:       visText,
		Glyphs:     glyphs,
		Matrix:     gfxgo.Identity(),
	}
}

// smartArtResolveRunFonts 按主题三槽与语言规则解析SmartArt文本片段的拉丁、东亚与复杂脚本字体族
// 入参: r 文本片段, p 所属段落, theme 文档主题数据
// 返回: string 拉丁字体族名, string 东亚字体族名, string 复杂脚本字体族名
func smartArtResolveRunFonts(r smartArtTextRun, p smartArtTextPara, theme *themeData) (string, string, string) {
	lang := r.lang
	if lang == "" {
		lang = p.defLang
	}
	eaLang := "ea"
	if sc := langToThemeScript(lang); sc == "Hans" || sc == "Hant" || sc == "Jpan" || sc == "Hang" {
		eaLang = lang
	}
	rawLt := r.fontFamily
	if rawLt == "" {
		rawLt = p.defFontFamily
	}
	rawEA := r.fontEA
	if rawEA == "" {
		rawEA = p.defFontEA
	}
	rawCS := r.fontCS
	if rawCS == "" {
		rawCS = p.defFontCS
	}
	lt := theme.resolveThemeFontForLang("+mn-lt", "latin")
	if rawLt != "" {
		if resolved := theme.resolveThemeFontForLang(rawLt, "latin"); resolved != "" {
			lt = resolved
		}
	}
	if lt == "" {
		lt = "Calibri"
	}
	ea := theme.resolveThemeFontForLang("+mn-ea", eaLang)
	if rawEA != "" {
		if resolved := theme.resolveThemeFontForLang(rawEA, eaLang); resolved != "" {
			ea = resolved
		}
	} else if rawLt != "" && pptxIsKnownCJKFontFamily(rawLt) {
		ea = rawLt
	}
	if ea == "" {
		ea = lt
	}
	cs := theme.resolveThemeFontForLang("+mn-cs", "cs")
	if rawCS != "" {
		if resolved := theme.resolveThemeFontForLang(rawCS, "cs"); resolved != "" {
			cs = resolved
		}
	}
	if cs == "" {
		cs = lt
	}
	return lt, ea, cs
}

// smartArtFormatAutoNum 格式化DrawingML自动编号前缀(支持阿拉伯数字、大小写字母与罗马数字)
// 入参: numType 编号类型字符串, idx 当前1基编号值
// 返回: string 格式化后的编号前缀
func smartArtFormatAutoNum(numType string, idx int) string {
	if idx < 1 {
		idx = 1
	}
	low := strings.ToLower(strings.TrimSpace(numType))
	if strings.Contains(low, "alphalc") {
		return string(rune('a'+(idx-1)%26)) + ". "
	}
	if strings.Contains(low, "alphauc") {
		return string(rune('A'+(idx-1)%26)) + ". "
	}
	if strings.Contains(low, "roman") {
		if idx > smartArtMaxRomanAutoNum {
			return strconv.Itoa(idx) + ". "
		}
		vals := []int{1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1}
		syms := []string{"M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"}
		rem := idx
		var sb strings.Builder
		for i, v := range vals {
			for rem >= v {
				sb.WriteString(syms[i])
				rem -= v
			}
		}
		res := sb.String()
		if strings.Contains(low, "lc") {
			res = strings.ToLower(res)
		}
		return res + ". "
	}
	return strconv.Itoa(idx) + ". "
}

// smartArtNormalizeParas 将SmartArt文本框段落按三槽主题字体执行多脚本拆Run，支持控制是否将项目符号拼入首Run
// 入参: tb 文本框结构, theme 文档主题数据, inlineBullets 是否将项目符号拼入首文本片段（false时保留原生项目符号字段供PPTX主引擎排版）
// 返回: []smartArtTextPara 完成多脚本拆分与默认字体补全的段落列表
func smartArtNormalizeParas(tb *smartArtTextBody, theme *themeData, inlineBullets bool) []smartArtTextPara {
	out := make([]smartArtTextPara, 0, len(tb.paras))
	autoNumByLvl := make(map[int]int)
	autoTypeByLvl := make(map[int]string)
	for _, p := range tb.paras {
		for k := range autoNumByLvl {
			if k > p.lvl {
				delete(autoNumByLvl, k)
				delete(autoTypeByLvl, k)
			}
		}
		pRuns := make([]smartArtTextRun, 0, len(p.runs)+1)
		appendSplit := func(base smartArtTextRun) {
			if base.omml != nil {
				if base.fontSize <= 0 {
					base.fontSize = p.defFontSize
				}
				if base.fontSize <= 0 {
					base.fontSize = smartArtDefaultFontPt
				}
				if !base.hasColor && p.hasDefColor {
					base.hasColor = true
					base.color = p.defColor
				}
				base.fontFamily = ommlDefaultFont
				pRuns = append(pRuns, base)
				return
			}
			if base.isTab {
				if base.fontSize <= 0 {
					base.fontSize = p.defFontSize
				}
				if base.fontSize <= 0 {
					base.fontSize = smartArtDefaultFontPt
				}
				base.text = "\t"
				pRuns = append(pRuns, base)
				return
			}
			if base.text == "" {
				return
			}
			if base.fontSize <= 0 {
				base.fontSize = p.defFontSize
			}
			if base.fontSize <= 0 {
				base.fontSize = smartArtDefaultFontPt
			}
			if !base.hasColor && p.hasDefColor {
				base.hasColor = true
				base.color = p.defColor
			}
			if !base.hasRTL {
				base.rtl = p.rtl
			}
			if base.lang == "" {
				base.lang = p.defLang
			}
			lt, ea, cs := smartArtResolveRunFonts(base, p, theme)
			if base.text == "\n" || (lt == ea && ea == cs) {
				base.fontFamily = lt
				base.fontEA = ea
				base.fontCS = cs
				pRuns = append(pRuns, base)
				return
			}
			for _, seg := range splitTextByScript(base.text, lt, ea, cs) {
				if seg.Text == "" {
					continue
				}
				sr := base
				sr.text = seg.Text
				sr.fontFamily = seg.Family
				sr.fontEA = ea
				sr.fontCS = cs
				pRuns = append(pRuns, sr)
			}
		}
		prefix := ""
		if inlineBullets {
			if p.bullet != "" && len(p.runs) > 0 {
				delete(autoNumByLvl, p.lvl)
				delete(autoTypeByLvl, p.lvl)
				prefix = p.bullet + " "
			} else if p.buAutoNum != "" && len(p.runs) > 0 {
				if autoNumByLvl[p.lvl] == 0 || autoTypeByLvl[p.lvl] != p.buAutoNum {
					start := 1
					if p.buStartAt > 0 {
						start = p.buStartAt
					}
					autoNumByLvl[p.lvl] = start
					autoTypeByLvl[p.lvl] = p.buAutoNum
				} else if autoNumByLvl[p.lvl] < smartArtMaxAutoNum {
					autoNumByLvl[p.lvl]++
				}
				prefix = smartArtFormatAutoNum(p.buAutoNum, autoNumByLvl[p.lvl])
			} else if len(p.runs) > 0 {
				delete(autoNumByLvl, p.lvl)
				delete(autoTypeByLvl, p.lvl)
			}
		}
		if prefix != "" {
			prefSize := p.defFontSize
			if prefSize <= 0 && len(p.runs) > 0 && p.runs[0].fontSize > 0 {
				prefSize = p.runs[0].fontSize
			}
			prefHasClr := p.hasDefColor
			prefClr := p.defColor
			if !prefHasClr && len(p.runs) > 0 && p.runs[0].hasColor {
				prefHasClr = true
				prefClr = p.runs[0].color
			}
			appendSplit(smartArtTextRun{
				text:       prefix,
				fontSize:   prefSize,
				fontFamily: p.defFontFamily,
				fontEA:     p.defFontEA,
				fontCS:     p.defFontCS,
				lang:       p.defLang,
				bold:       p.defBold,
				italic:     p.defItalic,
				rtl:        p.rtl,
				hasRTL:     true,
				hasColor:   prefHasClr,
				color:      prefClr,
			})
		}
		for _, r := range p.runs {
			appendSplit(r)
		}
		if len(pRuns) == 0 {
			continue
		}
		al := p.align
		if !p.hasAlign && p.rtl {
			al = "r"
		}
		np := p
		np.align = al
		np.runs = pRuns
		out = append(out, np)
	}
	return out
}

// smartArtMapAlignToPPTX 将SmartArt段落对齐代码映射为PPTX主排版引擎对齐名称
// 入参: al 原始对齐码
// 返回: string PPTX对齐名称
func smartArtMapAlignToPPTX(al string) string {
	switch al {
	case "r", "right":
		return "right"
	case "l", "left":
		return "left"
	case "just", "justify":
		return "justify"
	case "justLow":
		return "justLow"
	case "dist":
		return "dist"
	case "thaiDist":
		return "thaiDist"
	default:
		return "center"
	}
}

// smartArtNeedsPrimaryTextEngine 判断SmartArt文本框是否启用主文本排版引擎（覆盖项目符号、富文本、艺术字变形、自适应控制、多栏、制表位与OMML）
// 入参: tb 文本框结构, normParas 规范化段落切片
// 返回: bool 是否启用主文本排版引擎
func smartArtNeedsPrimaryTextEngine(tb *smartArtTextBody, normParas []smartArtTextPara) bool {
	if tb.numCol > 1 || tb.rtlCol || tb.autoFit == "none" || tb.textWarp != "" || tb.anchor == "just" || tb.anchor == "dist" || tb.anchorCtr || tb.spcFirstLast || tb.vertOverflow != "" || tb.horzOverflow != "" || tb.upright {
		return true
	}
	for _, np := range normParas {
		if np.bullet != "" || np.buAutoNum != "" || np.buBlipRID != "" || len(np.tabStops) > 0 || np.defTabSize > 0 || np.hangingPunct || np.hasEALnBrk || np.latinLnBrk || np.indentLeft > 0 || np.indentRight > 0 || np.firstLine != 0 || np.lineSpacing > 0 || np.lineSpacingPts > 0 || np.spaceBefore > 0 || np.spaceAfter > 0 {
			return true
		}
		for _, rr := range np.runs {
			if rr.isTab || rr.omml != nil || strings.ContainsRune(rr.text, '\t') || rr.hasStroke || rr.hasHighlight || rr.hasEffects || rr.baseline != 0 || rr.charSpacing != 0 || rr.cap != "" || rr.doubleStrike || rr.hasULColor || rr.underlineStyle != "" || rr.linkURI != "" || rr.linkRID != "" || (rr.hasFill && rr.fill.Kind != dmlFillSolid) {
				return true
			}
		}
	}
	return false
}

// renderSmartArtTextBodyPrimary 将SmartArt富文本框完整桥接至PPTX主文本排版引擎（统一透传项目符号、富文本、描边、高亮、上下标、特效、艺术字变形、超链接并尊重noAutofit）
// 入参: tb 文本框结构, normParas 规范化段落切片, xf 形状局部变换, mat 形状变换矩阵, defColor 默认文字颜色, defFamily 默认字体族, effScale 字号缩放系数, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, resolveBlip 可选图片关系解析回调, out 场景元素输出切片指针
func renderSmartArtTextBodyPrimary(tb *smartArtTextBody, normParas []smartArtTextPara, xf dmlTransform, mat gfxgo.Matrix, defColor gfxgo.Color, defFamily string, effScale float64, theme *themeData, clrMap map[string]string, fonts *fontCatalog, resolveBlip func(string) ([]byte, string, bool), out *[]SceneElement) {
	if tb.autoFit == "none" {
		effScale = 1.0
	}
	paras := make([]SlideParagraph, 0, len(normParas))
	autoNumByLvl := make(map[int]int)
	autoTypeByLvl := make(map[int]string)
	for _, np := range normParas {
		for k := range autoNumByLvl {
			if k > np.lvl {
				delete(autoNumByLvl, k)
				delete(autoTypeByLvl, k)
			}
		}
		indentL := np.indentLeft
		if indentL <= 0 && np.lvl > 0 {
			indentL = math.Min(float64(np.lvl)*8.0, math.Max((xf.W-tb.lIns-tb.rIns)*0.35, 0))
		}
		sp := SlideParagraph{
			Align:          smartArtMapAlignToPPTX(np.align),
			Level:          np.lvl,
			IndentLeft:     indentL,
			IndentRight:    np.indentRight,
			FirstLine:      np.firstLine,
			DefaultTabSize: np.defTabSize,
			RTL:            np.rtl,
			HangingPunct:   np.hangingPunct,
			LatinLineBreak: np.latinLnBrk,
			LineSpacing:    np.lineSpacing,
			LineSpacingPt:  np.lineSpacingPts,
			SpaceBefore:    np.spaceBefore,
			SpaceAfter:     np.spaceAfter,
			BulletFont:     np.buFont,
			BulletSizePct:  np.buSizePct,
			BulletSizePt:   np.buSizePts,
			BulletNone:     np.hasBuNone,
		}
		if np.hasBuColor {
			if bc, ok := theme.resolveColor(np.buColor, clrMap, nil); ok {
				sp.BulletColor = &bc
			}
		}
		if !np.hasBuNone {
			if np.buBlipRID != "" && resolveBlip != nil {
				if imgData, imgFmt, ok := resolveBlip(np.buBlipRID); ok && len(imgData) > 0 {
					sp.BulletImage = imgData
					sp.BulletImageFormat = imgFmt
				}
			} else if np.bullet != "" {
				delete(autoNumByLvl, np.lvl)
				delete(autoTypeByLvl, np.lvl)
				sp.Bullet = np.bullet
			} else if np.buAutoNum != "" {
				if autoNumByLvl[np.lvl] == 0 || autoTypeByLvl[np.lvl] != np.buAutoNum {
					start := 1
					if np.buStartAt > 0 {
						start = np.buStartAt
					}
					autoNumByLvl[np.lvl] = start
					autoTypeByLvl[np.lvl] = np.buAutoNum
				} else if autoNumByLvl[np.lvl] < smartArtMaxAutoNum {
					autoNumByLvl[np.lvl]++
				}
				sp.BulletAutoType = np.buAutoNum
				sp.BulletStartAt = np.buStartAt
				sp.Bullet = pptxFormatAutoNum(np.buAutoNum, autoNumByLvl[np.lvl])
			}
		}
		if sp.LineSpacing <= 0 && sp.LineSpacingPt <= 0 {
			sp.LineSpacing = 1.0
		}
		if np.hasEALnBrk {
			v := np.eaLnBrk
			sp.EastAsianLineBreak = &v
		}
		if len(np.tabStops) > 0 {
			sp.TabStops = append([]SlideTabStop(nil), np.tabStops...)
		}
		for _, rr := range np.runs {
			sz := rr.fontSize
			if sz <= 0 {
				sz = smartArtDefaultFontPt
			}
			sz = math.Max(sz*effScale, 1.0)
			col := defColor
			var textFill *ScenePaint
			noFill := false
			if rr.hasFill {
				switch rr.fill.Kind {
				case dmlFillNone:
					noFill = true
					col = gfxgo.Transparent
				case dmlFillSolid:
					if c, ok := theme.resolveColor(rr.fill.Color, clrMap, nil); ok {
						col = c
					}
				case dmlFillLinearGrad, dmlFillPathGrad, dmlFillPattern:
					fp := dmlFillToScenePaint(rr.fill, gfxgo.RectXYWH(0, 0, 100, 100), theme, clrMap, nil)
					if fp.Kind != ScenePaintNone {
						textFill = &fp
						if len(fp.Stops) > 0 {
							col = fp.Stops[0].Color
						} else if fp.Kind == ScenePaintPattern {
							col = fp.Color
						}
					}
				}
			} else if rr.hasColor {
				if c, ok := theme.resolveColor(rr.color, clrMap, nil); ok {
					col = c
				}
			}
			var textStroke *SceneStroke
			if rr.hasStroke {
				textStroke = dmlStrokeToSceneStroke(rr.stroke, gfxgo.RectXYWH(0, 0, 100, 100), theme, clrMap, nil)
			}
			var hlPtr *gfxgo.Color
			if rr.hasHighlight {
				if c, ok := theme.resolveColor(rr.highlight, clrMap, nil); ok {
					hlPtr = &c
				}
			}
			var ulClrPtr *gfxgo.Color
			if rr.hasULColor {
				if c, ok := theme.resolveColor(rr.ulColor, clrMap, nil); ok {
					ulClrPtr = &c
				}
			}
			var textEff *SceneEffects
			if rr.hasEffects {
				textEff = dmlEffectsToSceneEffects(rr.effects, theme, clrMap, nil)
			}
			uri := rr.linkURI
			hasLink := uri != "" || rr.linkRID != ""
			uFlag := rr.underline
			uStyle := rr.underlineStyle
			if hasLink && !rr.hasFill && !rr.hasColor {
				if c, ok := theme.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: "hlink"}, clrMap, nil); ok {
					col = c
				}
			}
			if hasLink && !uFlag && uStyle == "" {
				uFlag = true
				uStyle = "single"
			}
			fam := rr.fontFamily
			if fam == "" {
				fam = defFamily
			}
			if rr.omml != nil {
				resolvedNode := ommlCloneNode(rr.omml)
				ommlResolveNodeTheme(resolvedNode, theme, clrMap)
				sp.Runs = append(sp.Runs, SlideRun{
					Text:       rr.text,
					Lang:       rr.lang,
					FontFamily: ommlDefaultFont,
					FontSize:   sz,
					Color:      col,
					Math:       &MathFormula{RawXML: marshalOMMLNode(resolvedNode), node: resolvedNode},
				})
				continue
			}
			sp.Runs = append(sp.Runs, SlideRun{
				Text:           rr.text,
				Lang:           rr.lang,
				FontFamily:     fam,
				FontEastAsia:   rr.fontEA,
				FontCS:         rr.fontCS,
				FontSize:       sz,
				Bold:           rr.bold,
				Italic:         rr.italic,
				Underline:      uFlag,
				UnderlineStyle: uStyle,
				UnderlineColor: ulClrPtr,
				Strikeout:      rr.strike,
				DoubleStrike:   rr.doubleStrike,
				Baseline:       rr.baseline,
				CharSpacing:    rr.charSpacing,
				Cap:            rr.cap,
				Color:          col,
				Fill:           textFill,
				NoFill:         noFill,
				Stroke:         textStroke,
				Highlight:      hlPtr,
				Effects:        textEff,
				LinkURI:        uri,
			})
		}
		if len(sp.Runs) > 0 {
			paras = append(paras, sp)
		}
	}
	if len(paras) == 0 {
		return
	}
	vAlign := "middle"
	switch tb.anchor {
	case "t":
		vAlign = "top"
	case "b":
		vAlign = "bottom"
	case "just":
		vAlign = "just"
	case "dist":
		vAlign = "dist"
	}
	autoFit := "norm"
	if tb.autoFit == "none" {
		autoFit = "none"
	} else if tb.autoFit == "shape" {
		autoFit = "shape"
	}
	fs := 1.0
	if tb.hasFontScale && tb.fontScale > 0 {
		fs = tb.fontScale
	}
	opts := pptxTextBoxOptions{
		padding:           [4]float64{tb.tIns, tb.rIns, tb.bIns, tb.lIns},
		vAlign:            vAlign,
		wrap:              tb.wrap,
		vert:              tb.vert,
		anchorCtr:         tb.anchorCtr,
		upright:           tb.upright,
		numCol:            tb.numCol,
		spcCol:            tb.spcCol,
		rtlCol:            tb.rtlCol,
		spcFirstLastPara:  tb.spcFirstLast,
		vertOverflow:      tb.vertOverflow,
		horzOverflow:      tb.horzOverflow,
		textWarp:          tb.textWarp,
		textWarpAdj:       tb.textWarpAdj,
		autoFit:           autoFit,
		fontScale:         fs,
		lnSpcRed:          tb.lnSpcRed,
		preferCachedScale: tb.hasFontScale || tb.hasLnSpcRed,
		theme:             theme,
		clrMap:            clrMap,
	}
	tmp := PageScene{Width: xf.W, Height: xf.H}
	pptxRenderTextBoxWithPreLayout(&tmp, fonts, xf.W, xf.H, opts, paras, mat, mat, "", "", 0, 0, pptxCellPreLayout{})
	*out = append(*out, tmp.Elements...)
}

// smartArtMeasureVertStep 调用底层measureVerticalRune计算单个字符在SmartArt竖排中的精确垂直步进
// 入参: fonts 字体目录, r 文本片段样式, ch 目标字符, vMode 竖排渲染模式
// 返回: float64 精确竖排步进高度pt
func smartArtMeasureVertStep(fonts *fontCatalog, r smartArtTextRun, ch rune, vMode string) float64 {
	if fonts != nil {
		vm := fonts.measureVerticalRune(r.fontFamily, 0, r.bold, r.italic, r.fontSize, ch, vMode, r.lang)
		if vm.Step > 0 {
			return vm.Step
		}
	}
	if vMode == "eaVert" && !isCJKRune(ch) && verticalPunctStyle(ch) == vertPunctNormal {
		return math.Max(estimateRuneAdvance(ch, r.fontSize), r.fontSize*0.6)
	}
	return r.fontSize * 1.05
}

// smartArtMeasureVertRunHeight 调用底层measureVerticalText计算整段SmartArt竖排文本的精确列高度
// 入参: fonts 字体目录, r 文本片段样式, text 待测文本, vMode 竖排渲染模式
// 返回: float64 精确列高度pt
func smartArtMeasureVertRunHeight(fonts *fontCatalog, r smartArtTextRun, text, vMode string) float64 {
	if text == "" {
		return 0
	}
	if fonts != nil {
		_, h := fonts.measureVerticalText(r.fontFamily, 0, r.bold, r.italic, r.fontSize, 0, 1.0, text, vMode, r.lang)
		if h > 0 {
			return h
		}
	}
	sum := 0.0
	for _, ch := range text {
		sum += smartArtMeasureVertStep(nil, r, ch, vMode)
	}
	return sum
}

// computeSmartArtTextBodyScaleForParas 基于已规范化的段落切片与缩放上限计算SmartArt文本框无溢出最大字号缩放比（覆盖自动折行与非折行模式的宽高校验）
// 入参: tb 文本框结构, normParas 已规范化多脚本段落切片, xf 形状局部变换, theme 文档主题数据, fonts 字体目录, maxScale 允许的最大缩放上限
// 返回: float64 最佳字号缩放系数(0.05..maxScale)
func computeSmartArtTextBodyScaleForParas(tb *smartArtTextBody, normParas []smartArtTextPara, xf dmlTransform, theme *themeData, fonts *fontCatalog, maxScale float64) float64 {
	if tb != nil && tb.autoFit == "none" {
		return 1.0
	}
	if maxScale <= 0 || maxScale > 1.0 {
		maxScale = 1.0
	}
	innerW := xf.W - tb.lIns - tb.rIns
	innerH := xf.H - tb.tIns - tb.bIns
	if innerW <= 2 || innerH <= 2 || len(normParas) == 0 {
		return maxScale
	}
	if maxScale <= 0.05 {
		return maxScale
	}
	defFamily := theme.resolveThemeFontForLang("+mn-lt", "latin")
	if defFamily == "" {
		defFamily = "Calibri"
	}
	isStackVert := tb.vert == "eaVert" || tb.vert == "wordArtVert" || tb.vert == "mongolianVert"
	isRotVert := tb.vert == "vert" || tb.vert == "vert270"
	if isStackVert {
		vMode := tb.vert
		if vMode == "mongolianVert" {
			vMode = "eaVert"
		}
		fitsVertAt := func(scale float64) bool {
			totW := 0.0
			maxColH := 0.0
			limitH := innerH
			if !tb.wrap {
				limitH = 1e9
			}
			for _, np := range normParas {
				curH := 0.0
				maxSz := 0.0
				hasAny := false
				flush := func() {
					if !hasAny {
						return
					}
					if maxSz <= 0 {
						maxSz = math.Max(smartArtDefaultFontPt*scale, 1.0)
					}
					totW += maxSz * smartArtLineHeightRatio
					if curH > maxColH {
						maxColH = curH
					}
					curH, maxSz, hasAny = 0, 0, false
				}
				for _, r := range np.runs {
					sr := r
					sr.fontSize = math.Max(sr.fontSize*scale, 1.0)
					if sr.text == "\n" {
						flush()
						continue
					}
					for _, ch := range sr.text {
						step := smartArtMeasureVertStep(fonts, sr, ch, vMode)
						if tb.wrap && curH+step > limitH+0.5 && hasAny {
							flush()
						}
						curH += step
						if sr.fontSize > maxSz {
							maxSz = sr.fontSize
						}
						hasAny = true
					}
				}
				flush()
			}
			if totW > innerW+0.5 {
				return false
			}
			if !tb.wrap && maxColH > innerH+0.5 {
				return false
			}
			return true
		}
		if fitsVertAt(maxScale) {
			return maxScale
		}
		lo, hi := 0.05, maxScale
		best := lo
		for iter := 0; iter < 14; iter++ {
			mid := 0.5 * (lo + hi)
			if fitsVertAt(mid) {
				best = mid
				lo = mid
			} else {
				hi = mid
			}
		}
		return best
	}
	boxW, boxH := innerW, innerH
	if isRotVert {
		boxW, boxH = innerH, innerW
	}
	fitsHorzAt := func(scale float64) bool {
		sumH := 0.0
		maxW := 0.0
		wrapW := boxW
		if !tb.wrap {
			wrapW = 1e9
		}
		for _, np := range normParas {
			indent := math.Min(float64(np.lvl)*8.0, math.Max(boxW*0.35, 0))
			paraWrapW := wrapW
			if tb.wrap && indent > 0 && paraWrapW-indent > 8.0 {
				paraWrapW -= indent
			}
			scaled := make([]smartArtTextRun, len(np.runs))
			for i, r := range np.runs {
				sr := r
				sr.fontSize = math.Max(sr.fontSize*scale, 1.0)
				scaled[i] = sr
			}
			wrapped := wrapSmartArtParagraphLines(scaled, paraWrapW, fonts, defFamily, math.Max(smartArtDefaultFontPt*scale, 1.0))
			for _, wl := range wrapped {
				maxSz := 0.0
				lw := 0.0
				for _, rr := range wl {
					if rr.fontSize > maxSz {
						maxSz = rr.fontSize
					}
					lw += fonts.measureText(rr.fontFamily, rr.bold, rr.italic, rr.fontSize, rr.text)
				}
				if maxSz <= 0 {
					maxSz = math.Max(smartArtDefaultFontPt*scale, 1.0)
				}
				sumH += maxSz * smartArtLineHeightRatio
				if lw+indent > maxW {
					maxW = lw + indent
				}
			}
		}
		if sumH > boxH+0.5 {
			return false
		}
		if !tb.wrap && maxW > boxW+0.5 {
			return false
		}
		return true
	}
	if fitsHorzAt(maxScale) {
		return maxScale
	}
	lo, hi := 0.05, maxScale
	best := lo
	for iter := 0; iter < 14; iter++ {
		mid := 0.5 * (lo + hi)
		if fitsHorzAt(mid) {
			best = mid
			lo = mid
		} else {
			hi = mid
		}
	}
	return best
}

// renderSmartArtTextBody 在形状文本框区域内完成BiDi重排、多脚本三槽字体、精确竖排、重折行自适应缩放与对齐排版
// 入参: tb 文本框结构, xf 形状局部变换, parentMat 父级仿射变换矩阵, style 形状样式引用, hasDarkFill 形状底色是否为深色, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func renderSmartArtTextBody(tb *smartArtTextBody, xf dmlTransform, parentMat gfxgo.Matrix, style smartArtStyleRef, hasDarkFill bool, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	renderSmartArtTextBodyWithResolver(tb, xf, parentMat, style, hasDarkFill, theme, clrMap, fonts, nil, out)
}

// renderSmartArtTextBodyWithResolver 按指定图片解析回调渲染SmartArt文本框并按需桥接PPTX主文本排版引擎
// 入参: tb 文本框结构, xf 形状局部变换, parentMat 父级变换矩阵, style 样式引用, hasDarkFill 是否深色背景, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, resolveBlip 图片关系解析回调, out 场景元素输出切片指针
func renderSmartArtTextBodyWithResolver(tb *smartArtTextBody, xf dmlTransform, parentMat gfxgo.Matrix, style smartArtStyleRef, hasDarkFill bool, theme *themeData, clrMap map[string]string, fonts *fontCatalog, resolveBlip func(string) ([]byte, string, bool), out *[]SceneElement) {
	innerW := xf.W - tb.lIns - tb.rIns
	innerH := xf.H - tb.tIns - tb.bIns
	if innerW <= 2 || innerH <= 2 {
		return
	}
	maxScale := tb.maxScale
	if maxScale <= 0 || maxScale > 1.0 {
		maxScale = 1.0
	}
	defFamily := theme.resolveThemeFontForLang("+mn-lt", "latin")
	if defFamily == "" {
		defFamily = "Calibri"
	}
	defColor := gfxgo.Black
	if hasDarkFill {
		defColor = gfxgo.White
	}
	if style.fontColor.Kind != dmlColorNone {
		if c, ok := theme.resolveColor(style.fontColor, clrMap, nil); ok {
			defColor = c
		}
	}
	normParas := smartArtNormalizeParas(tb, theme, true)
	if len(normParas) == 0 {
		return
	}
	effScale := computeSmartArtTextBodyScaleForParas(tb, normParas, xf, theme, fonts, maxScale)
	localXf := xf
	localXf.FlipH = false
	localXf.FlipV = false
	if tb.rot != 0 {
		localXf.Rot += tb.rot
	}
	mat := parentMat.Mul(dmlTransformMatrix(localXf))
	if smartArtNeedsPrimaryTextEngine(tb, normParas) {
		primaryParas := smartArtNormalizeParas(tb, theme, false)
		renderSmartArtTextBodyPrimary(tb, primaryParas, localXf, mat, defColor, defFamily, effScale, theme, clrMap, fonts, resolveBlip, out)
		return
	}
	isStackVert := tb.vert == "eaVert" || tb.vert == "wordArtVert" || tb.vert == "mongolianVert"
	isRotVert := tb.vert == "vert" || tb.vert == "vert270"
	if isStackVert {
		vMode := tb.vert
		if vMode == "mongolianVert" {
			vMode = "eaVert"
		}
		type vertCol struct {
			align  string
			runs   []smartArtTextRun
			height float64
			width  float64
		}
		var cols []vertCol
		totW := 0.0
		maxColH := innerH
		if !tb.wrap {
			maxColH = 1e9
		}
		for _, np := range normParas {
			var curRuns []smartArtTextRun
			curH := 0.0
			maxSz := 0.0
			flushCol := func() {
				if len(curRuns) == 0 {
					return
				}
				if maxSz <= 0 {
					maxSz = math.Max(smartArtDefaultFontPt*effScale, 1.0)
				}
				cw := maxSz * smartArtLineHeightRatio
				cols = append(cols, vertCol{align: np.align, runs: curRuns, height: curH, width: cw})
				totW += cw
				curRuns = nil
				curH = 0
				maxSz = 0
			}
			for _, r := range np.runs {
				sr := r
				sr.fontSize = math.Max(sr.fontSize*effScale, 1.0)
				if sr.text == "\n" {
					flushCol()
					continue
				}
				var seg strings.Builder
				segH := 0.0
				emitSeg := func() {
					if seg.Len() == 0 {
						return
					}
					nr := sr
					nr.text = seg.String()
					curRuns = append(curRuns, nr)
					curH += segH
					if sr.fontSize > maxSz {
						maxSz = sr.fontSize
					}
					seg.Reset()
					segH = 0
				}
				for _, ch := range sr.text {
					step := smartArtMeasureVertStep(fonts, sr, ch, vMode)
					if tb.wrap && curH+segH+step > maxColH+0.5 && (len(curRuns) > 0 || seg.Len() > 0) {
						emitSeg()
						flushCol()
					}
					seg.WriteRune(ch)
					segH += step
				}
				emitSeg()
			}
			flushCol()
		}
		var startRightX float64
		switch tb.anchor {
		case "t":
			startRightX = xf.W - tb.rIns
		case "b":
			startRightX = tb.lIns + totW
		default:
			startRightX = tb.lIns + (innerW+totW)*0.5
		}
		curRightX := startRightX
		for _, col := range cols {
			colX := curRightX - col.width
			curY := tb.tIns
			switch col.align {
			case "r":
				curY = xf.H - tb.bIns - col.height
			case "l", "just":
				curY = tb.tIns
			default:
				curY = tb.tIns + (innerH-col.height)*0.5
			}
			for _, rr := range col.runs {
				if rr.text == "" {
					continue
				}
				colr := defColor
				if rr.hasColor {
					if c, ok := theme.resolveColor(rr.color, clrMap, nil); ok {
						colr = c
					}
				}
				st := buildSceneText(fonts, colX, curY, rr.fontSize, rr.fontFamily, rr.bold, rr.italic, colr, rr.text)
				st.Lang = rr.lang
				st.Vertical = true
				st.VerticalMode = vMode
				st.Underline = rr.underline
				st.Strikeout = rr.strike
				st.Matrix = mat
				*out = append(*out, SceneElement{Kind: SceneElementText, Text: st})
				curY += smartArtMeasureVertRunHeight(fonts, rr, rr.text, vMode)
			}
			curRightX -= col.width
		}
		return
	}
	boxW, boxH := innerW, innerH
	boxL, boxT, boxR, boxB, boxFullW, boxFullH := tb.lIns, tb.tIns, tb.rIns, tb.bIns, xf.W, xf.H
	if isRotVert {
		boxW, boxH = innerH, innerW
		boxFullW, boxFullH = xf.H, xf.W
		if tb.vert == "vert" {
			boxL, boxR = tb.tIns, tb.bIns
			boxT, boxB = tb.rIns, tb.lIns
			mat = mat.Mul(gfxgo.Translate(xf.W, 0).Mul(gfxgo.Rotate(math.Pi * 0.5)))
		} else {
			boxL, boxR = tb.bIns, tb.tIns
			boxT, boxB = tb.lIns, tb.rIns
			mat = mat.Mul(gfxgo.Translate(0, xf.H).Mul(gfxgo.Rotate(-math.Pi * 0.5)))
		}
	}
	type laidOutLine struct {
		align  string
		rtl    bool
		lvl    int
		runs   []smartArtTextRun
		height float64
	}
	var lines []laidOutLine
	totalH := 0.0
	wrapW := boxW
	if !tb.wrap {
		wrapW = 1e9
	}
	for _, np := range normParas {
		indent := math.Min(float64(np.lvl)*8.0, math.Max(boxW*0.35, 0))
		paraWrapW := wrapW
		if tb.wrap && indent > 0 && paraWrapW-indent > 8.0 {
			paraWrapW -= indent
		}
		scaledRuns := make([]smartArtTextRun, len(np.runs))
		for i, r := range np.runs {
			sr := r
			sr.fontSize = math.Max(sr.fontSize*effScale, 1.0)
			scaledRuns[i] = sr
		}
		wrapped := wrapSmartArtParagraphLines(scaledRuns, paraWrapW, fonts, defFamily, math.Max(smartArtDefaultFontPt*effScale, 1.0))
		for _, wl := range wrapped {
			maxSz := math.Max(smartArtDefaultFontPt*effScale, 1.0)
			if len(wl) > 0 {
				maxSz = 0
			}
			for _, rr := range wl {
				if rr.fontSize > maxSz {
					maxSz = rr.fontSize
				}
			}
			lh := maxSz * smartArtLineHeightRatio
			lines = append(lines, laidOutLine{align: np.align, rtl: np.rtl, lvl: np.lvl, runs: wl, height: lh})
			totalH += lh
		}
	}
	if len(lines) == 0 {
		return
	}
	startY := boxT
	switch tb.anchor {
	case "b":
		startY = boxFullH - boxB - totalH
	case "t":
		startY = boxT
	default:
		startY = boxT + (boxH-totalH)*0.5
	}
	if startY < 0 {
		startY = 0
	}
	curY := startY
	for _, ln := range lines {
		lh := ln.height
		needsBidi := ln.rtl
		if !needsBidi {
			for _, rr := range ln.runs {
				if rr.rtl || containsRTLRune(rr.text) {
					needsBidi = true
					break
				}
			}
		}
		var pieces []*SceneText
		lineW := 0.0
		if needsBidi {
			texts := make([]string, len(ln.runs))
			runRTL := make([]bool, len(ln.runs))
			for i, rr := range ln.runs {
				texts[i] = rr.text
				runRTL[i] = rr.rtl
			}
			spans := reorderBIDIRuns(texts, runRTL, ln.rtl)
			for _, sp := range spans {
				rr := ln.runs[sp.runIdx]
				seg := rr.text[sp.start:sp.end]
				if seg == "" {
					continue
				}
				sz := rr.fontSize
				if sz <= 0 {
					sz = smartArtDefaultFontPt
				}
				col := defColor
				if rr.hasColor {
					if c, ok := theme.resolveColor(rr.color, clrMap, nil); ok {
						col = c
					}
				}
				st := buildSmartArtSpanSceneText(fonts, 0, curY, sz, rr.fontFamily, rr.bold, rr.italic, col, seg, sp.rtl)
				st.Lang = rr.lang
				st.Underline = rr.underline
				st.Strikeout = rr.strike
				st.Matrix = mat
				lineW += st.Width
				pieces = append(pieces, st)
			}
		} else {
			for _, rr := range ln.runs {
				if rr.text == "" {
					continue
				}
				sz := rr.fontSize
				if sz <= 0 {
					sz = smartArtDefaultFontPt
				}
				col := defColor
				if rr.hasColor {
					if c, ok := theme.resolveColor(rr.color, clrMap, nil); ok {
						col = c
					}
				}
				st := buildSceneText(fonts, 0, curY, sz, rr.fontFamily, rr.bold, rr.italic, col, rr.text)
				st.Lang = rr.lang
				st.Underline = rr.underline
				st.Strikeout = rr.strike
				st.Matrix = mat
				lineW += st.Width
				pieces = append(pieces, st)
			}
		}
		curX := boxL
		indent := math.Min(float64(ln.lvl)*8.0, math.Max(boxW*0.35, 0))
		switch ln.align {
		case "r":
			curX = boxFullW - boxR - lineW - indent
		case "l", "just":
			curX = boxL + indent
		default:
			curX = boxL + (boxW-lineW)*0.5
		}
		for _, st := range pieces {
			st.X = curX
			*out = append(*out, SceneElement{Kind: SceneElementText, Text: st})
			curX += st.Width
		}
		curY += lh
	}
}

// wrapSmartArtParagraphLines 按西文整词与中文避头尾禁则对带样式的文本片段执行自动折行
// 入参: runs 段落内文本片段列表, maxW 单行最大可用宽度, fonts 字体目录, defFamily 默认字体族名, defSize 默认字号
// 返回: [][]smartArtTextRun 折行后的二维文本片段列表
func wrapSmartArtParagraphLines(runs []smartArtTextRun, maxW float64, fonts *fontCatalog, defFamily string, defSize float64) [][]smartArtTextRun {
	type saTok struct {
		runIdx int
		run    smartArtTextRun
		text   string
		width  float64
		space  bool
	}
	var lines [][]smartArtTextRun
	var curToks []saTok
	curW := 0.0
	flush := func() {
		for len(curToks) > 0 && curToks[len(curToks)-1].space {
			curW -= curToks[len(curToks)-1].width
			curToks = curToks[:len(curToks)-1]
		}
		if len(curToks) == 0 {
			curW = 0
			return
		}
		var line []smartArtTextRun
		lastIdx := -1
		for _, tk := range curToks {
			if len(line) > 0 && lastIdx == tk.runIdx {
				line[len(line)-1].text += tk.text
				continue
			}
			nr := tk.run
			nr.text = tk.text
			line = append(line, nr)
			lastIdx = tk.runIdx
		}
		lines = append(lines, line)
		curToks = nil
		curW = 0
	}
	lastRuneOf := func() (rune, bool) {
		if len(curToks) == 0 {
			return 0, false
		}
		r, _ := utf8.DecodeLastRuneInString(curToks[len(curToks)-1].text)
		if r == utf8.RuneError {
			return 0, false
		}
		return r, true
	}
	for ri, r := range runs {
		if r.text == "\n" {
			flush()
			continue
		}
		nr := r
		if nr.fontFamily == "" {
			nr.fontFamily = defFamily
		}
		if nr.fontSize <= 0 {
			nr.fontSize = defSize
		}
		segs := splitLineBreakTokens(nr.text)
		for _, seg := range segs {
			if seg == "" {
				continue
			}
			if seg == "\r\n" || seg == "\n" || seg == "\r" {
				flush()
				continue
			}
			isSp := strings.TrimSpace(seg) == ""
			w := fonts.measureText(nr.fontFamily, nr.bold, nr.italic, nr.fontSize, seg)
			if len(curToks) == 0 && isSp {
				continue
			}
			if !isSp && len(curToks) > 0 && curW+w > maxW+0.5 {
				firstR, _ := utf8.DecodeRuneInString(seg)
				var carried []saTok
				if firstR != utf8.RuneError && isKinsokuLineStartForbidden(firstR) && len(curToks) > 1 {
					pop := curToks[len(curToks)-1]
					curToks = curToks[:len(curToks)-1]
					curW -= pop.width
					carried = append(carried, pop)
				}
				for len(curToks) > 1 {
					lr, ok := lastRuneOf()
					if !ok || !isKinsokuLineEndForbidden(lr) {
						break
					}
					pop := curToks[len(curToks)-1]
					curToks = curToks[:len(curToks)-1]
					curW -= pop.width
					carried = append([]saTok{pop}, carried...)
				}
				flush()
				for _, ct := range carried {
					curToks = append(curToks, ct)
					curW += ct.width
				}
			}
			if !isSp && len(curToks) == 0 && w > maxW+0.5 {
				clusters := splitGraphemeClusters(seg)
				if len(clusters) > 1 {
					for _, cl := range clusters {
						cw := fonts.measureText(nr.fontFamily, nr.bold, nr.italic, nr.fontSize, cl)
						if len(curToks) > 0 && curW+cw > maxW+0.5 {
							flush()
						}
						curToks = append(curToks, saTok{runIdx: ri, run: nr, text: cl, width: cw})
						curW += cw
					}
					continue
				}
			}
			curToks = append(curToks, saTok{runIdx: ri, run: nr, text: seg, width: w, space: isSp})
			curW += w
		}
	}
	flush()
	return lines
}

// prefixSceneElementMatrix 为单个SceneElement的局部变换矩阵前乘外层父级仿射矩阵
// 入参: el 待更新矩阵的场景元素指针, m 外层父级仿射变换矩阵
func prefixSceneElementMatrix(el *SceneElement, m gfxgo.Matrix) {
	if el == nil || m.IsZero() || m.IsIdentity() {
		return
	}
	apply := func(dst *gfxgo.Matrix) {
		if dst.IsZero() || dst.IsIdentity() {
			*dst = m
			return
		}
		*dst = m.Mul(*dst)
	}
	switch el.Kind {
	case SceneElementPath:
		if el.Path != nil {
			apply(&el.Path.Matrix)
		}
	case SceneElementText:
		if el.Text != nil {
			apply(&el.Text.Matrix)
		}
	case SceneElementImage:
		if el.Image != nil {
			apply(&el.Image.Matrix)
		}
	case SceneElementClipPush:
		if el.Clip != nil {
			apply(&el.Clip.Matrix)
		}
	case SceneElementGroupPush:
		if el.Group != nil {
			apply(&el.Group.Matrix)
		}
	}
}

// smartArtImageFormatFromPath 根据OPC路径扩展名与文件魔数识别图片格式名
// 入参: p 图片部件路径, data 图片原始字节
// 返回: string 小写图片格式名称
func smartArtImageFormatFromPath(p string, data []byte) string {
	if len(data) >= 8 && bytes.Equal(data[:8], []byte{0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A}) {
		return "png"
	}
	if len(data) >= 2 && data[0] == 0xFF && data[1] == 0xD8 {
		return "jpeg"
	}
	if len(data) >= 6 && (bytes.HasPrefix(data, []byte("GIF87a")) || bytes.HasPrefix(data, []byte("GIF89a"))) {
		return "gif"
	}
	if len(data) >= 4 && bytes.Equal(data[:4], []byte("RIFF")) {
		return "webp"
	}
	ext := strings.ToLower(strings.TrimPrefix(path.Ext(p), "."))
	if ext == "jpg" {
		return "jpeg"
	}
	return ext
}

// renderSmartArtDataFallbackStyled 综合data/layout/colors/quickStyle四部件与媒体解析器生成完整矢量降级布局并可选记录图元到modelId映射
// 入参: dataXML 数据模型XML字节, layoutXML 布局定义XML字节, colorXML 配色定义XML字节, quickStyleXML 快速样式XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调, elemModelIDs 可选的场景图元索引到逻辑节点modelId映射输出
// 返回: []SceneElement 降级排版生成的场景元素切片
func renderSmartArtDataFallbackStyled(dataXML, layoutXML, colorXML, quickStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool), elemModelIDs map[int]string) []SceneElement {
	return renderSmartArtDataFallbackStyledWithLimits(dataXML, layoutXML, colorXML, quickStyleXML, theme, clrMap, fonts, bounds, resolveBlip, elemModelIDs, resolveSmartArtLimits(nil, fonts, ""))
}

// renderSmartArtDataFallbackStyledWithLimits 在给定SmartArt限额与MCE深度下执行四部件MCE预处理与拓扑矢量排版
// 入参: dataXML 数据模型XML字节, layoutXML 布局定义XML字节, colorXML 配色定义XML字节, quickStyleXML 快速样式XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调, elemModelIDs 可选的场景图元索引到逻辑节点modelId映射输出, lim SmartArt限额控制对象
// 返回: []SceneElement 降级排版生成的场景元素切片
func renderSmartArtDataFallbackStyledWithLimits(dataXML, layoutXML, colorXML, quickStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool), elemModelIDs map[int]string, lim *smartArtLimits) []SceneElement {
	if len(dataXML) == 0 || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
	}
	dataP, derr := smartArtPreprocessMCEWithLimits(dataXML, lim)
	if derr != nil {
		smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", derr.Error())
		return nil
	}
	var layoutP, colorP, quickP []byte
	if len(layoutXML) > 0 {
		p, lerr := smartArtPreprocessMCEWithLimits(layoutXML, lim)
		if lerr != nil {
			smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", lerr.Error())
			return nil
		}
		layoutP = p
	}
	if len(colorXML) > 0 {
		p, cerr := smartArtPreprocessMCEWithLimits(colorXML, lim)
		if cerr != nil {
			smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", cerr.Error())
			return nil
		}
		colorP = p
	}
	if len(quickStyleXML) > 0 {
		p, qerr := smartArtPreprocessMCEWithLimits(quickStyleXML, lim)
		if qerr != nil {
			smartArtEmitWarning(nil, fonts, "parse", "smartArtMCEFailed", "", qerr.Error())
			return nil
		}
		quickP = p
	}
	return renderSmartArtDataFallbackStyledPreprocessed(dataP, layoutP, colorP, quickP, theme, clrMap, fonts, bounds, resolveBlip, elemModelIDs, lim)
}

// renderSmartArtDataFallbackStyledPreprocessed 在给定限额下基于已完成MCE预处理的四类SmartArt部件执行拓扑矢量排版
// 入参: dataXML 已预处理数据模型XML字节, layoutXML 已预处理布局定义XML字节, colorXML 已预处理配色XML字节, quickStyleXML 已预处理快速样式XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调, elemModelIDs 可选的场景图元索引到逻辑节点modelId映射输出, lim SmartArt限额控制对象
// 返回: []SceneElement 降级排版生成的场景元素切片
func renderSmartArtDataFallbackStyledPreprocessed(dataXML, layoutXML, colorXML, quickStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool), elemModelIDs map[int]string, lim *smartArtLimits) []SceneElement {
	if len(dataXML) == 0 || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	roots := parseSmartArtDataModelPreprocessed(dataXML)
	if len(roots) == 0 {
		return nil
	}
	colorTheme := parseSmartArtColorThemePreprocessed(colorXML, th, clrMap)
	quickStyle := parseSmartArtQuickStylePreprocessed(quickStyleXML)
	palette := colorTheme.paletteFallback(th, clrMap)
	ctx := &smartArtStyleContext{
		colors:       colorTheme,
		quickStyle:   quickStyle,
		theme:        th,
		clrMap:       clrMap,
		palette:      palette,
		elemModelIDs: elemModelIDs,
		limits:       lim,
	}
	if layoutDef := parseSmartArtLayoutDefPreprocessedWithLimits(layoutXML, lim); layoutDef != nil && dgmLayoutNodeHasExecutableAlgWithLimits(layoutDef.root, lim) {
		if elems := renderSmartArtLayoutDefWithLimits(layoutDef, roots, ctx, th, fonts, bounds, resolveBlip, lim); len(elems) > 0 {
			return elems
		}
	}
	kind := detectSmartArtLayoutKind(layoutXML, roots)
	switch kind {
	case smartArtLayoutProcess:
		return layoutSmartArtProcess(roots, false, ctx, th, fonts, bounds)
	case smartArtLayoutChevron:
		return layoutSmartArtProcess(roots, true, ctx, th, fonts, bounds)
	case smartArtLayoutTimeline:
		return layoutSmartArtTimeline(roots, ctx, th, fonts, bounds)
	case smartArtLayoutSnake:
		return layoutSmartArtSnake(roots, ctx, th, fonts, bounds)
	case smartArtLayoutHierarchy:
		return layoutSmartArtHierarchy(roots, ctx, th, fonts, bounds)
	case smartArtLayoutHorizHierarchy:
		return layoutSmartArtHorizHierarchy(roots, ctx, th, fonts, bounds)
	case smartArtLayoutHangingOrgChart:
		return layoutSmartArtHangingOrgChart(roots, ctx, th, fonts, bounds)
	case smartArtLayoutCycle:
		return layoutSmartArtCycle(roots, false, ctx, th, fonts, bounds)
	case smartArtLayoutRadial:
		return layoutSmartArtCycle(roots, true, ctx, th, fonts, bounds)
	case smartArtLayoutMatrix:
		return layoutSmartArtMatrix(roots, ctx, th, fonts, bounds)
	case smartArtLayoutPyramid:
		return layoutSmartArtPyramid(roots, ctx, th, fonts, bounds)
	case smartArtLayoutVenn:
		return layoutSmartArtVenn(roots, ctx, th, fonts, bounds)
	case smartArtLayoutFunnel:
		return layoutSmartArtFunnel(roots, ctx, th, fonts, bounds)
	case smartArtLayoutBullseye:
		return layoutSmartArtBullseye(roots, ctx, th, fonts, bounds)
	case smartArtLayoutPicture:
		return layoutSmartArtPicture(roots, ctx, th, fonts, bounds, resolveBlip)
	default:
		return layoutSmartArtList(roots, ctx, th, fonts, bounds)
	}
}

// smartArtAdaptOrigSpPrXML 适配并补齐origSpPrXML拼入<dgm:pt>时缺失的默认或自定义命名空间声明
// 入参: raw 原始spPr XML片段字节
// 返回: []byte 命名空间自洽的spPr XML字节
func smartArtAdaptOrigSpPrXML(raw []byte) []byte {
	trimmed := bytes.TrimSpace(raw)
	if len(trimmed) == 0 || trimmed[0] != '<' {
		return raw
	}
	j := 1
	var quote byte
	for j < len(trimmed) {
		c := trimmed[j]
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
	if j >= len(trimmed) {
		return raw
	}
	openTag := trimmed[:j+1]
	pfx, local := chartRawSplitTagName(openTag)
	if local != "spPr" {
		return raw
	}
	var addAttr string
	if pfx == "" {
		if !chartRawTagHasAttr(openTag, "xmlns") {
			addAttr = ` xmlns="http://schemas.openxmlformats.org/drawingml/2006/diagram"`
		}
	} else {
		pName := strings.TrimSuffix(pfx, ":")
		if pName != "dgm" && pName != "a" && pName != "r" && !chartRawTagHasAttr(openTag, "xmlns:"+pName) {
			addAttr = ` xmlns:` + pName + `="http://schemas.openxmlformats.org/drawingml/2006/diagram"`
		}
	}
	if addAttr == "" {
		return raw
	}
	ins := j
	if ins > 1 && trimmed[ins-1] == '/' {
		ins--
	}
	out := make([]byte, 0, len(trimmed)+len(addAttr))
	out = append(out, trimmed[:ins]...)
	out = append(out, addAttr...)
	out = append(out, trimmed[ins:]...)
	return out
}

// smartArtCaptureOrigSpPrWithNS 在扫描原始spPr时把祖先作用域内被引用但未就地声明的xmlns绑定注入开标签
// 入参: nsSnapshot 当前XML扫描器在spPr起始标签处的命名空间栈快照, raw 捕获到的spPr原始XML字节
// 返回: []byte 补齐缺失祖先命名空间声明的spPr字节
func smartArtCaptureOrigSpPrWithNS(nsSnapshot []xmlNSBinding, raw []byte) []byte {
	trimmed := bytes.TrimSpace(raw)
	if len(trimmed) == 0 || trimmed[0] != '<' {
		return bytes.Clone(raw)
	}
	j := 1
	var quote byte
	for j < len(trimmed) {
		c := trimmed[j]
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
	if j >= len(trimmed) {
		return bytes.Clone(raw)
	}
	openTag := trimmed[:j+1]
	lookupNS := func(prefix string) string {
		for k := len(nsSnapshot) - 1; k >= 0; k-- {
			if string(nsSnapshot[k].prefix) == prefix {
				return string(nsSnapshot[k].uri)
			}
		}
		return ""
	}
	var addBuf []byte
	added := make(map[string]bool)
	pfx, _ := chartRawSplitTagName(openTag)
	if pfx == "" {
		if !chartRawTagHasAttr(openTag, "xmlns") {
			defURI := lookupNS("")
			if defURI == "" {
				defURI = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
			}
			addBuf = append(addBuf, ` xmlns="`...)
			addBuf = appendXMLEscaped(addBuf, defURI)
			addBuf = append(addBuf, '"')
			added[""] = true
		}
	}
	usedPfx := make(map[string]bool)
	if pfx != "" {
		usedPfx[strings.TrimSuffix(pfx, ":")] = true
	}
	inner := newXMLScanner(trimmed)
	for inner.next() {
		if inner.kind != xmlStart && inner.kind != xmlSelfClose {
			continue
		}
		if ep := string(inner.prefix()); ep != "" && ep != "xml" && ep != "xmlns" {
			usedPfx[ep] = true
		}
		for _, a := range inner.attrs {
			an := string(a.name)
			if ci := strings.IndexByte(an, ':'); ci > 0 {
				ap := an[:ci]
				if ap != "xml" && ap != "xmlns" {
					usedPfx[ap] = true
				}
			}
		}
	}
	pfxList := make([]string, 0, len(usedPfx))
	for p := range usedPfx {
		pfxList = append(pfxList, p)
	}
	sort.Strings(pfxList)
	for _, p := range pfxList {
		if p == "dgm" || p == "a" || p == "r" || added[p] || chartRawTagHasAttr(openTag, "xmlns:"+p) {
			continue
		}
		if uri := lookupNS(p); uri != "" {
			addBuf = append(addBuf, ` xmlns:`...)
			addBuf = append(addBuf, p...)
			addBuf = append(addBuf, `="`...)
			addBuf = appendXMLEscaped(addBuf, uri)
			addBuf = append(addBuf, '"')
			added[p] = true
		}
	}
	if len(addBuf) == 0 {
		return bytes.Clone(raw)
	}
	ins := j
	if ins > 1 && trimmed[ins-1] == '/' {
		ins--
	}
	out := make([]byte, 0, len(trimmed)+len(addBuf))
	out = append(out, trimmed[:ins]...)
	out = append(out, addBuf...)
	out = append(out, trimmed[ins:]...)
	return out
}

// parseSmartArtDataModel 解析diagrams/dataN.xml中的ptLst节点文本、图片引用与cxnLst父子层次树
// 入参: dataXML 数据模型XML字节
// 返回: []*smartArtDataNode 顶级逻辑节点列表
func parseSmartArtDataModel(dataXML []byte) []*smartArtDataNode {
	processed, err := preprocessMCEXML(dataXML)
	if err != nil {
		return nil
	}
	return parseSmartArtDataModelPreprocessed(processed)
}

// parseSmartArtDataModelPreprocessed 解析已完成MCE预处理的diagrams/dataN.xml数据模型
// 入参: dataXML 已预处理的数据模型XML字节
// 返回: []*smartArtDataNode 顶级逻辑节点列表
func parseSmartArtDataModelPreprocessed(dataXML []byte) []*smartArtDataNode {
	dataXML = bytes.TrimPrefix(dataXML, []byte{0xEF, 0xBB, 0xBF})
	nodesByID := make(map[string]*smartArtDataNode)
	var nodeOrder []*smartArtDataNode
	var edges []smartArtConnEdge
	var presEdges []smartArtConnEdge
	var docID string
	sc := newXMLScanner(dataXML)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "pt":
			id := sc.attrValue("modelId")
			ptType := sc.attrValue("type")
			if ptType == "" {
				ptType = "node"
			}
			nd := &smartArtDataNode{id: id, kind: ptType}
			if ptType == "doc" {
				docID = id
			}
			if sc.kind == xmlStart {
				ptDepth := 1
				for ptDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if ptDepth == 1 {
							switch string(sc.local) {
							case "t":
								if sc.kind == xmlStart {
									tb := scanSmartArtTextBody(sc)
									nd.txBody = tb
									for _, p := range tb.paras {
										var pb strings.Builder
										for _, r := range p.runs {
											pb.WriteString(r.text)
										}
										if line := strings.TrimSpace(pb.String()); line != "" {
											nd.lines = append(nd.lines, line)
										}
									}
									continue
								}
							case "spPr":
								if sc.kind == xmlStart {
									spStart := sc.tagStart
									nsSnap := append([]xmlNSBinding(nil), sc.nsStack...)
									sp := scanDMLShapeProps(sc)
									nd.hasSP = true
									nd.spPr = sp
									if spStart >= 0 && sc.pos > spStart && sc.pos <= len(dataXML) {
										nd.rawSpPr = smartArtCaptureOrigSpPrWithNS(nsSnap, dataXML[spStart:sc.pos])
									}
									if sp.Fill.Kind == dmlFillBlip && sp.Fill.BlipRID != "" && nd.blipRID == "" {
										nd.blipRID = sp.Fill.BlipRID
									}
									continue
								}
							}
						} else if sc.isLocal("blip") {
							if rid := sc.attrValue("embed"); rid != "" && nd.blipRID == "" {
								nd.blipRID = rid
							}
						}
						if sc.kind == xmlStart {
							ptDepth++
						}
					case xmlEnd:
						ptDepth--
					}
				}
			}
			if len(nd.lines) > 0 {
				nd.text = strings.Join(nd.lines, "\n")
			}
			if id != "" {
				nodesByID[id] = nd
				nodeOrder = append(nodeOrder, nd)
			}
		case "cxn":
			cType := sc.attrValue("type")
			src := sc.attrValue("srcId")
			dst := sc.attrValue("destId")
			if src == "" || dst == "" {
				continue
			}
			if cType == "" || cType == "parOf" {
				ord, _ := parseIntBytes(attrOrEmpty(sc, "srcOrd"))
				edges = append(edges, smartArtConnEdge{srcID: src, destID: dst, ord: int(ord)})
			} else if cType == "presOf" {
				presEdges = append(presEdges, smartArtConnEdge{srcID: src, destID: dst})
			}
		}
	}
	for _, pe := range presEdges {
		srcNode, okS := nodesByID[pe.srcID]
		dstNode, okD := nodesByID[pe.destID]
		if okS && okD && srcNode.blipRID == "" && dstNode.blipRID != "" {
			srcNode.blipRID = dstNode.blipRID
		}
	}
	sort.SliceStable(edges, func(i, j int) bool {
		if edges[i].srcID != edges[j].srcID {
			return edges[i].srcID < edges[j].srcID
		}
		return edges[i].ord < edges[j].ord
	})
	hasParent := make(map[string]bool)
	parentOf := make(map[string]string)
	for _, e := range edges {
		if e.srcID == e.destID {
			continue
		}
		parent, okP := nodesByID[e.srcID]
		child, okC := nodesByID[e.destID]
		if !okP || !okC || parent == child || (child.kind != "node" && child.kind != "asst") {
			continue
		}
		if hasParent[child.id] {
			continue
		}
		isCycle := false
		for cur := parent.id; cur != ""; cur = parentOf[cur] {
			if cur == child.id {
				isCycle = true
				break
			}
		}
		if isCycle {
			continue
		}
		child.ordInSib = len(parent.children)
		child.parent = parent
		parent.children = append(parent.children, child)
		hasParent[child.id] = true
		parentOf[child.id] = parent.id
	}
	if docID != "" {
		if doc, ok := nodesByID[docID]; ok && len(doc.children) > 0 {
			return doc.children
		}
	}
	var roots []*smartArtDataNode
	for _, nd := range nodeOrder {
		if (nd.kind == "node" || nd.kind == "asst") && !hasParent[nd.id] {
			roots = append(roots, nd)
		}
	}
	return roots
}

// smartArtEvalColorList 按cycle/repeat/span着色算法从颜色列表求取第idx项颜色
// 入参: list 颜色列表与着色方法, idx 当前项索引, total 同级总项数
// 返回: gfxgo.Color 解析出的颜色, bool 列表是否有效
func smartArtEvalColorList(list smartArtColorList, idx, total int) (gfxgo.Color, bool) {
	n := len(list.colors)
	if n == 0 {
		return gfxgo.Color{}, false
	}
	if idx < 0 {
		idx = 0
	}
	meth := strings.ToLower(strings.TrimSpace(list.meth))
	switch meth {
	case "repeat":
		return list.colors[0], true
	case "span":
		if n == 1 || total <= 1 {
			return list.colors[0], true
		}
		t := clamp01(float64(idx) / float64(total-1))
		pos := t * float64(n-1)
		i0 := int(math.Floor(pos))
		if i0 >= n-1 {
			return list.colors[n-1], true
		}
		f := pos - float64(i0)
		c0, c1 := list.colors[i0], list.colors[i0+1]
		return gfxgo.Color{
			R: float32(float64(c0.R)*(1-f) + float64(c1.R)*f),
			G: float32(float64(c0.G)*(1-f) + float64(c1.G)*f),
			B: float32(float64(c0.B)*(1-f) + float64(c1.B)*f),
			A: float32(float64(c0.A)*(1-f) + float64(c1.A)*f),
		}, true
	default:
		return list.colors[idx%n], true
	}
}

// parseSmartArtColorTheme 完整解析diagrams/colors*.xml中全部styleLbl及其fill/line/txFill/effect颜色列表与meth属性
// 入参: colorXML 配色部件XML字节, theme 文档主题数据, clrMap 颜色映射表
// 返回: *smartArtColorTheme 解析后的配色方案模型
func parseSmartArtColorTheme(colorXML []byte, theme *themeData, clrMap map[string]string) *smartArtColorTheme {
	if len(colorXML) == 0 {
		return &smartArtColorTheme{labels: make(map[string]*smartArtColorStyleLabel)}
	}
	processed, err := preprocessMCEXML(colorXML)
	if err != nil {
		return &smartArtColorTheme{labels: make(map[string]*smartArtColorStyleLabel)}
	}
	return parseSmartArtColorThemePreprocessed(processed, theme, clrMap)
}

// parseSmartArtColorThemePreprocessed 解析已完成MCE预处理的diagrams/colors*.xml配色方案
// 入参: colorXML 已预处理的配色部件XML字节, theme 文档主题数据, clrMap 颜色映射表
// 返回: *smartArtColorTheme 解析后的配色方案模型
func parseSmartArtColorThemePreprocessed(colorXML []byte, theme *themeData, clrMap map[string]string) *smartArtColorTheme {
	ct := &smartArtColorTheme{labels: make(map[string]*smartArtColorStyleLabel)}
	if len(colorXML) == 0 {
		return ct
	}
	scanClrList := func(sc *xmlScanner) smartArtColorList {
		lst := smartArtColorList{meth: sc.attrValue("meth")}
		if lst.meth == "" {
			lst.meth = "cycle"
		}
		if sc.kind != xmlStart {
			return lst
		}
		d := 1
		for d > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if d == 1 && isDMLColorTag(sc.local) {
					spec := scanDMLColorElement(sc)
					if c, ok := theme.resolveColor(spec, clrMap, nil); ok {
						lst.colors = append(lst.colors, c)
					}
					continue
				}
				if sc.kind == xmlStart {
					d++
				}
			case xmlEnd:
				d--
			}
		}
		return lst
	}
	sc := newXMLScanner(colorXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("styleLbl") {
			lbl := &smartArtColorStyleLabel{name: strings.ToLower(strings.TrimSpace(sc.attrValue("name")))}
			if sc.kind == xmlStart {
				d := 1
				for d > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if d == 1 {
							switch string(sc.local) {
							case "fillClrLst":
								lbl.fill = scanClrList(sc)
								continue
							case "linClrLst":
								lbl.line = scanClrList(sc)
								continue
							case "txFillClrLst":
								lbl.txFill = scanClrList(sc)
								continue
							}
						}
						if sc.kind == xmlStart {
							d++
						}
					case xmlEnd:
						d--
					}
				}
			}
			if lbl.name != "" {
				ct.labels[lbl.name] = lbl
			}
			if len(ct.defFill.colors) == 0 && len(lbl.fill.colors) > 0 {
				ct.defFill = lbl.fill
			}
		}
	}
	if n0, ok := ct.labels["node0"]; ok && len(n0.fill.colors) > 0 {
		ct.defFill = n0.fill
	}
	return ct
}

// parseSmartArtQuickStylePreprocessed 解析已完成MCE预处理的diagrams/quickStyle*.xml快速样式表
// 入参: quickStyleXML 已预处理的快速样式部件XML字节
// 返回: *smartArtQuickStyle 解析后的QuickStyle样式表
func parseSmartArtQuickStylePreprocessed(quickStyleXML []byte) *smartArtQuickStyle {
	qs := &smartArtQuickStyle{labels: make(map[string]*smartArtQuickStyleLabel)}
	if len(quickStyleXML) == 0 {
		return qs
	}
	sc := newXMLScanner(quickStyleXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("styleLbl") {
			lbl := &smartArtQuickStyleLabel{name: strings.ToLower(strings.TrimSpace(sc.attrValue("name")))}
			if sc.kind == xmlStart {
				d := 1
				for d > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						switch string(sc.local) {
						case "lnRef":
							if v, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
								lbl.lnIdx = int(v)
							}
						case "fillRef":
							if v, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
								lbl.fillIdx = int(v)
							}
						case "effectRef":
							if v, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
								lbl.effectIdx = int(v)
							}
						}
						if sc.kind == xmlStart {
							d++
						}
					case xmlEnd:
						d--
					}
				}
			}
			if lbl.name != "" {
				qs.labels[lbl.name] = lbl
			}
		}
	}
	return qs
}

// smartArtNormalizeLayoutShortID 从layoutDef的uniqueId URI中提取标准化短布局标识符
// 入参: raw 原始uniqueId属性或布局名
// 返回: string 小写去前缀的短布局标识符
func smartArtNormalizeLayoutShortID(raw string) string {
	s := strings.TrimSpace(raw)
	if idx := strings.LastIndex(s, "/"); idx >= 0 {
		s = s[idx+1:]
	}
	if idx := strings.LastIndex(s, ":"); idx >= 0 {
		s = s[idx+1:]
	}
	return strings.ToLower(strings.TrimSpace(s))
}

// detectSmartArtLayoutKind 通过精确解析layoutDef uniqueId映射表与dgm:alg/param/shape算法节点识别最佳降级布局类型
// 入参: layoutXML 布局定义XML字节, roots 顶级逻辑节点列表
// 返回: smartArtLayoutKind 识别出的降级布局枚举
func detectSmartArtLayoutKind(layoutXML []byte, roots []*smartArtDataNode) smartArtLayoutKind {
	if len(layoutXML) > 0 {
		var uniqueID, titleVal string
		algs := make(map[string]bool)
		shapes := make(map[string]bool)
		params := make(map[string]string)
		sc := newXMLScanner(layoutXML)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			switch string(sc.local) {
			case "layoutDef":
				if u := sc.attrValue("uniqueId"); u != "" {
					uniqueID = u
				}
			case "title":
				if v := sc.attrValue("val"); v != "" && titleVal == "" {
					titleVal = v
				}
			case "alg":
				if t := strings.ToLower(strings.TrimSpace(sc.attrValue("type"))); t != "" {
					algs[t] = true
				}
			case "shape":
				if t := strings.ToLower(strings.TrimSpace(sc.attrValue("type"))); t != "" {
					shapes[t] = true
				}
			case "param":
				if pt := strings.ToLower(strings.TrimSpace(sc.attrValue("type"))); pt != "" {
					params[pt] = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				}
			}
		}
		for _, cand := range []string{uniqueID, titleVal} {
			short := smartArtNormalizeLayoutShortID(cand)
			if short == "" {
				continue
			}
			if k, ok := smartArtLayoutURIMap[short]; ok {
				return k
			}
			trimmed := strings.TrimRight(short, "0123456789")
			if k, ok := smartArtLayoutURIMap[trimmed]; ok {
				return k
			}
		}
		if algs["snake"] {
			return smartArtLayoutSnake
		}
		if algs["hierroot"] || algs["hierchild"] {
			if strings.Contains(params["hieralign"], "hang") || strings.Contains(params["chalign"], "hang") {
				return smartArtLayoutHangingOrgChart
			}
			if params["growdir"] == "tr" || params["growdir"] == "br" || params["lindir"] == "froml" || params["flowdir"] == "row" {
				return smartArtLayoutHorizHierarchy
			}
			return smartArtLayoutHierarchy
		}
		if algs["pyra"] {
			if params["lindir"] == "fromb" || params["fallback"] == "inv" {
				return smartArtLayoutFunnel
			}
			return smartArtLayoutPyramid
		}
		if algs["cycle"] {
			if params["stang"] != "" && shapes["ellipse"] {
				return smartArtLayoutCycle
			}
			return smartArtLayoutCycle
		}
		if shapes["chevron"] || shapes["homeplate"] {
			return smartArtLayoutChevron
		}
		if algs["lin"] {
			if params["lindir"] == "froml" || params["lindir"] == "fromr" {
				return smartArtLayoutProcess
			}
			return smartArtLayoutList
		}
	}
	for _, r := range roots {
		if r.blipRID != "" {
			return smartArtLayoutPicture
		}
	}
	if len(roots) == 1 && len(roots[0].children) > 0 {
		return smartArtLayoutHierarchy
	}
	return smartArtLayoutList
}

// smartArtFitAxisSlots 按总可用空间、槽位数与期望间距动态收缩间距并计算严格为正的单槽尺寸
// 入参: avail 总可用尺寸, count 槽位数量, desiredGap 期望间距, maxGapRatio 间距总和占可用空间最大比例
// 返回: float64 严格为正的槽尺寸, float64 动态收缩后的间距
func smartArtFitAxisSlots(avail float64, count int, desiredGap, maxGapRatio float64) (float64, float64) {
	if count <= 0 {
		return 0, 0
	}
	if !isFiniteFloat(avail) || avail <= 0 {
		return 1.0, 0
	}
	gap := desiredGap
	if !isFiniteFloat(gap) || gap < 0 {
		gap = 0
	}
	if count > 1 {
		if maxGapRatio <= 0 || maxGapRatio >= 1 {
			maxGapRatio = 0.35
		}
		maxGap := (avail * maxGapRatio) / float64(count-1)
		if gap > maxGap {
			gap = maxGap
		}
	} else {
		gap = 0
	}
	size := (avail - gap*float64(count-1)) / float64(count)
	if size <= 1e-3 {
		gap = 0
		size = math.Max(avail/float64(count), 1e-3)
	}
	return size, gap
}

// smartArtInsetRect 按目标内边距收缩矩形并在空间不足时按比例动态收缩边距以保证正宽高不发生翻转
// 入参: r 原始矩形, padL 左边距, padT 上边距, padR 右边距, padB 下边距
// 返回: gfxgo.Rect 严格正向的内缩矩形
func smartArtInsetRect(r gfxgo.Rect, padL, padT, padR, padB float64) gfxgo.Rect {
	w, h := r.Width(), r.Height()
	if !isFiniteFloat(w) || !isFiniteFloat(h) || w <= 0 || h <= 0 {
		return gfxgo.RectXYWH(r.Min.X, r.Min.Y, math.Max(w, 0), math.Max(h, 0))
	}
	if padL < 0 {
		padL = 0
	}
	if padR < 0 {
		padR = 0
	}
	if padT < 0 {
		padT = 0
	}
	if padB < 0 {
		padB = 0
	}
	if padL+padR > w*0.5 {
		s := (w * 0.5) / math.Max(padL+padR, 1e-9)
		padL *= s
		padR *= s
	}
	if padT+padB > h*0.5 {
		s := (h * 0.5) / math.Max(padT+padB, 1e-9)
		padT *= s
		padB *= s
	}
	return gfxgo.RectXYWH(r.Min.X+padL, r.Min.Y+padT, math.Max(w-padL-padR, 0.5), math.Max(h-padT-padB, 0.5))
}

// layoutSmartArtProcess 以横向圆角步骤卡片或Chevron箭头序列排版流程型SmartArt并统一同级字号与QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, chevron 是否采用燕尾箭头样式, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtProcess(nodes []*smartArtDataNode, chevron bool, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := smartArtInsetRect(bounds, pad, pad, pad, pad)
	cols := n
	rows := 1
	if n > 5 {
		cols = int(math.Ceil(float64(n) / 2.0))
		rows = 2
	}
	wantGapX := math.Min(18.0, area.Width()*0.04)
	maxGapRatioX := 0.35
	if chevron {
		wantGapX = math.Min(6.0, area.Width()*0.015)
		maxGapRatioX = 0.20
	}
	cardW, gapX := smartArtFitAxisSlots(area.Width(), cols, wantGapX, maxGapRatioX)
	cardH, gapY := smartArtFitAxisSlots(area.Height(), rows, math.Min(16.0, area.Height()*0.08), 0.30)
	baseSize := math.Max(math.Min(11.0, cardH*0.22), 1.0)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	connCol, connW := ctx.resolveConnStyle("sibTrans", 0, max(n-1, 1), rgb8Color(0x59, 0x59, 0x59), 1.5)
	for i, nd := range nodes {
		r := i / cols
		c := i % cols
		x := area.Min.X + float64(c)*(cardW+gapX)
		y := area.Min.Y + float64(r)*(cardH+gapY)
		cardRect := gfxgo.RectXYWH(x, y, cardW, cardH)
		fillP, _, st, textCol, eff := ctx.resolveNodeVisual("node0", i, n, cardRect, 1.0)
		var p gfxgo.Path
		tip := math.Max(math.Min(cardW*0.22, cardH*0.45), 0)
		if chevron {
			var pb gfxgo.PathBuilder
			pb.MoveTo(gfxgo.Pt(x, y))
			pb.LineTo(gfxgo.Pt(x+cardW-tip, y))
			pb.LineTo(gfxgo.Pt(x+cardW, y+cardH*0.5))
			pb.LineTo(gfxgo.Pt(x+cardW-tip, y+cardH))
			pb.LineTo(gfxgo.Pt(x, y+cardH))
			if c > 0 {
				pb.LineTo(gfxgo.Pt(x+tip, y+cardH*0.5))
			}
			pb.Close()
			p = pb.Build()
		} else {
			p = smartArtRoundRectPath(cardRect, math.Min(8.0, math.Min(cardW, cardH)*0.15))
		}
		startIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: p, Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		ctx.tagElems(startIdx, len(out), nd.id)
		if !chevron && i+1 < n && (i+1)%cols != 0 && gapX > 1.0 {
			arrowPad := math.Min(2.0, gapX*0.2)
			p0 := gfxgo.Pt(x+cardW+arrowPad, y+cardH*0.5)
			p1 := gfxgo.Pt(x+cardW+gapX-arrowPad, y+cardH*0.5)
			smartArtDrawArrow(p0, p1, connCol, connW, &out)
		}
		textRect := smartArtInsetRect(cardRect, 6, 5, 6, 5)
		if chevron {
			textRect = smartArtInsetRect(cardRect, tip*0.75, 5, tip*0.75, 5)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, node: nd, includeChildren: true, rect: textRect, center: true}
		textCols[i] = textCol
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardSpec(card, textCols[i], baseSize, scale, theme, ctx.clrMap, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtTimeline 以水平主时间轴、节点圆点徽章与上下交替卡片排版时间轴(Timeline)型SmartArt
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtTimeline(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.05
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	axisY := area.Center().Y
	connCol, connW := ctx.resolveConnStyle("sibTrans", 0, max(n-1, 1), rgb8Color(0x59, 0x59, 0x59), 2.0)
	var out []SceneElement
	smartArtDrawArrow(gfxgo.Pt(area.Min.X, axisY), gfxgo.Pt(area.Max.X, axisY), connCol, math.Max(connW, 1.8), &out)
	slotW := area.Width() / float64(n)
	halfH := area.Height() * 0.5
	dotR := math.Min(7.0, math.Max(2.0, math.Min(slotW*0.09, halfH*0.22)))
	cardW := math.Min(slotW*1.35, area.Width()*0.44)
	if n == 1 {
		cardW = area.Width() * 0.6
	}
	stemGap := math.Min(6.0, math.Max(halfH-dotR, 0)*0.25)
	maxCardH := math.Max(halfH-dotR-stemGap, 0)
	cardH := math.Min(math.Max(area.Height()*0.36, 12.0), maxCardH)
	baseSize := math.Min(10.5, math.Max(4.0, cardH*0.26))
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	for i, nd := range nodes {
		cx := area.Min.X + (float64(i)+0.5)*slotW
		above := i%2 == 0
		cardX := cx - cardW*0.5
		if cardX < area.Min.X {
			cardX = area.Min.X
		}
		if cardX+cardW > area.Max.X {
			cardX = area.Max.X - cardW
		}
		var cardY, stemY0, stemY1 float64
		if above {
			cardY = area.Min.Y
			stemY0 = cardY + cardH
			stemY1 = axisY - dotR
		} else {
			cardY = area.Max.Y - cardH
			stemY0 = axisY + dotR
			stemY1 = cardY
		}
		cardRect := gfxgo.RectXYWH(cardX, cardY, cardW, cardH)
		fillP, baseCol, st, textCol, eff := ctx.resolveNodeVisual("node0", i, n, cardRect, 1.0)
		var stemPB gfxgo.PathBuilder
		stemPB.MoveTo(gfxgo.Pt(cx, stemY0))
		stemPB.LineTo(gfxgo.Pt(cx, stemY1))
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    stemPB.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(baseCol), Width: 1.2, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		startIdx := len(out)
		var dotPB gfxgo.PathBuilder
		dotPB.AddCircle(gfxgo.Pt(cx, axisY), dotR)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     dotPB.Build(),
				Fill:     SolidScenePaint(baseCol),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.4, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(cardRect, math.Min(6.0, cardH*0.16)),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		ctx.tagElems(startIdx, len(out), nd.id)
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, node: nd, includeChildren: true, rect: gfxgo.RectXYWH(cardRect.Min.X+5, cardRect.Min.Y+4, math.Max(cardRect.Width()-10, 0), math.Max(cardRect.Height()-8, 0)), center: true}
		textCols[i] = textCol
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardSpec(card, textCols[i], baseSize, scale, theme, ctx.clrMap, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtSnake 以S形蛇形多行折返路径排版蛇形流程(Snake Process)型SmartArt
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtSnake(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := smartArtInsetRect(bounds, pad, pad, pad, pad)
	cols := 3
	if n <= 3 {
		cols = n
	} else if n > 6 {
		cols = int(math.Ceil(math.Sqrt(float64(n) * 1.35)))
	}
	rows := int(math.Ceil(float64(n) / float64(cols)))
	cardW, gapX := smartArtFitAxisSlots(area.Width(), cols, math.Min(18.0, area.Width()*0.045), 0.35)
	cardH, gapY := smartArtFitAxisSlots(area.Height(), rows, math.Min(18.0, area.Height()*0.08), 0.35)
	baseSize := math.Max(math.Min(11.0, cardH*0.24), 1.0)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	rects := make([]gfxgo.Rect, n)
	var out []SceneElement
	connCol, connW := ctx.resolveConnStyle("sibTrans", 0, max(n-1, 1), rgb8Color(0x59, 0x59, 0x59), 1.6)
	for i, nd := range nodes {
		r := i / cols
		cInRow := i % cols
		c := cInRow
		if r%2 == 1 {
			c = cols - 1 - cInRow
		}
		x := area.Min.X + float64(c)*(cardW+gapX)
		y := area.Min.Y + float64(r)*(cardH+gapY)
		rect := gfxgo.RectXYWH(x, y, cardW, cardH)
		rects[i] = rect
		fillP, _, st, textCol, eff := ctx.resolveNodeVisual("node0", i, n, rect, 1.0)
		startIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(8.0, math.Min(cardW, cardH)*0.15)),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		ctx.tagElems(startIdx, len(out), nd.id)
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: smartArtInsetRect(rect, 6, 5, 6, 5), center: true}
		textCols[i] = textCol
	}
	for i := 0; i+1 < n; i++ {
		r0, r1 := i/cols, (i+1)/cols
		a, b := rects[i], rects[i+1]
		if r0 == r1 {
			if gapX > 1.0 {
				arrowPad := math.Min(2.0, gapX*0.2)
				if b.Min.X > a.Min.X {
					smartArtDrawArrow(gfxgo.Pt(a.Max.X+arrowPad, a.Center().Y), gfxgo.Pt(b.Min.X-arrowPad, b.Center().Y), connCol, connW, &out)
				} else {
					smartArtDrawArrow(gfxgo.Pt(a.Min.X-arrowPad, a.Center().Y), gfxgo.Pt(b.Max.X+arrowPad, b.Center().Y), connCol, connW, &out)
				}
			}
		} else if gapY > 1.0 {
			arrowPad := math.Min(2.0, gapY*0.2)
			smartArtDrawArrow(gfxgo.Pt(a.Center().X, a.Max.Y+arrowPad), gfxgo.Pt(b.Center().X, b.Min.Y-arrowPad), connCol, connW, &out)
		}
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// smartArtSplitHierarchyChildren 将组织架构节点的子节点分离为侧挂助理(asst)与常规下属节点
// 入参: n 逻辑数据节点指针
// 返回: []*smartArtDataNode 助理节点列表, []*smartArtDataNode 常规下属节点列表
func smartArtSplitHierarchyChildren(n *smartArtDataNode) ([]*smartArtDataNode, []*smartArtDataNode) {
	if n == nil || len(n.children) == 0 {
		return nil, nil
	}
	var assts []*smartArtDataNode
	var subs []*smartArtDataNode
	for _, ch := range n.children {
		if ch.kind == "asst" {
			assts = append(assts, ch)
		} else {
			subs = append(subs, ch)
		}
	}
	return assts, subs
}

// smartArtHierarchyLeafCountMemo 在记忆化缓存表与全局递归深度上限保护下统计子树主干叶子宽度单位数
// 入参: n 逻辑数据节点指针, visited 已访问节点集合, memo 节点叶子宽度缓存表, depth 当前递归深度
// 返回: int 叶子宽度单位数，最小为1
func smartArtHierarchyLeafCountMemo(n *smartArtDataNode, visited map[*smartArtDataNode]bool, memo map[*smartArtDataNode]int, depth int) int {
	return smartArtHierarchyLeafCountMemoWithLimits(n, visited, memo, depth, nil)
}

// smartArtHierarchyLeafCountMemoWithLimits 在给定SmartArt限额与记忆化缓存表保护下统计子树主干叶子宽度单位数
// 入参: n 逻辑数据节点指针, visited 已访问节点集合, memo 节点叶子宽度缓存表, depth 当前递归深度, lim SmartArt限额控制对象
// 返回: int 叶子宽度单位数，最小为1
func smartArtHierarchyLeafCountMemoWithLimits(n *smartArtDataNode, visited map[*smartArtDataNode]bool, memo map[*smartArtDataNode]int, depth int, lim *smartArtLimits) int {
	if n == nil || smartArtLimitsDepthExceeded(lim, depth) {
		return 1
	}
	if memo != nil {
		if w, ok := memo[n]; ok {
			return w
		}
	}
	if visited[n] {
		return 1
	}
	visited[n] = true
	_, subs := smartArtSplitHierarchyChildren(n)
	if len(subs) == 0 {
		if memo != nil {
			memo[n] = 1
		}
		return 1
	}
	sum := 0
	for _, ch := range subs {
		if ch == nil || visited[ch] {
			continue
		}
		sum += smartArtHierarchyLeafCountMemoWithLimits(ch, visited, memo, depth+1, lim)
	}
	if sum < 1 {
		sum = 1
	}
	if memo != nil {
		memo[n] = sum
	}
	return sum
}

// layoutSmartArtHierarchy 按任意深层树深度、侧挂助理行槽与子树叶宽排版组织架构图及正交连线
// 入参: roots 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtHierarchy(roots []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if len(roots) == 0 {
		return nil
	}
	var lim *smartArtLimits
	if ctx != nil {
		lim = ctx.limits
	}
	maxDepth := 0
	asstRowsAtDepth := make(map[int]int)
	visitedMeasure := make(map[*smartArtDataNode]bool)
	var measureTree func(n *smartArtDataNode, d int)
	measureTree = func(n *smartArtDataNode, d int) {
		if n == nil || smartArtLimitsDepthExceeded(lim, d) || visitedMeasure[n] {
			return
		}
		visitedMeasure[n] = true
		if d > maxDepth {
			maxDepth = d
		}
		assts, subs := smartArtSplitHierarchyChildren(n)
		asstCnt := 0
		for _, an := range assts {
			if an != nil && !visitedMeasure[an] {
				visitedMeasure[an] = true
				asstCnt++
			}
		}
		if asstCnt > 0 {
			rows := (asstCnt + 1) / 2
			if rows > asstRowsAtDepth[d] {
				asstRowsAtDepth[d] = rows
			}
		}
		for _, ch := range subs {
			measureTree(ch, d+1)
		}
	}
	totalLeaves := 0
	visitedLeaves := make(map[*smartArtDataNode]bool)
	leafMemo := make(map[*smartArtDataNode]int)
	for _, r := range roots {
		if r == nil {
			continue
		}
		measureTree(r, 0)
		if !visitedLeaves[r] {
			totalLeaves += smartArtHierarchyLeafCountMemoWithLimits(r, visitedLeaves, leafMemo, 0, lim)
		}
	}
	getLeafW := func(n *smartArtDataNode) int {
		if n == nil {
			return 1
		}
		if w, ok := leafMemo[n]; ok && w > 0 {
			return w
		}
		return 1
	}
	if totalLeaves < 1 {
		totalLeaves = 1
	}
	totalSlots := maxDepth + 1
	for d := 0; d <= maxDepth; d++ {
		totalSlots += asstRowsAtDepth[d]
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	rowGap := math.Min(16.0, area.Height()/float64(max(totalSlots*3, 1)))
	colGap := math.Min(10.0, area.Width()/float64(max(totalLeaves*4, 1)))
	boxH := (area.Height() - rowGap*float64(totalSlots-1)) / float64(totalSlots)
	unitW := area.Width() / float64(totalLeaves)
	depthSlotStart := make([]int, maxDepth+1)
	curSlot := 0
	for d := 0; d <= maxDepth; d++ {
		depthSlotStart[d] = curSlot
		curSlot += 1 + asstRowsAtDepth[d]
	}
	type placedHierCard struct {
		groupKey int
		modelID  string
		textCol  gfxgo.Color
		spec     smartArtCardSpec
	}
	var placedCards []placedHierCard
	var out []SceneElement
	lineCol, lineW := ctx.resolveConnStyle("parTrans", 0, 1, rgb8Color(0x66, 0x66, 0x66), 1.0)
	drawBox := func(rect gfxgo.Rect, styleLbl string, depthIdx int, text, modelID string, groupKey int) {
		fillP, _, st, tc, eff := ctx.resolveNodeVisual(styleLbl, depthIdx, maxDepth+1, rect, 1.0)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(6.0, boxH*0.18)),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		ctx.tagElems(sIdx, len(out), modelID)
		placedCards = append(placedCards, placedHierCard{
			groupKey: groupKey,
			modelID:  modelID,
			textCol:  tc,
			spec: smartArtCardSpec{
				title:  text,
				rect:   smartArtInsetRect(rect, 4, 3, 4, 3),
				center: true,
			},
		})
	}
	visitedDraw := make(map[*smartArtDataNode]bool)
	var drawTree func(n *smartArtDataNode, depth int, x0, x1 float64) gfxgo.Rect
	drawTree = func(n *smartArtDataNode, depth int, x0, x1 float64) gfxgo.Rect {
		if n == nil || smartArtLimitsDepthExceeded(lim, depth) || depth > maxDepth || visitedDraw[n] {
			return gfxgo.Rect{}
		}
		visitedDraw[n] = true
		bw := math.Min(x1-x0-colGap, math.Max(unitW-colGap, 44.0))
		if bw > (x1-x0)*0.92 {
			bw = (x1 - x0) * 0.92
		}
		if bw < 16 {
			bw = math.Max(x1-x0-2, 12)
		}
		cx := (x0 + x1) * 0.5
		slot := depthSlotStart[depth]
		y := area.Min.Y + float64(slot)*(boxH+rowGap)
		rect := gfxgo.RectXYWH(cx-bw*0.5, y, bw, boxH)
		drawBox(rect, "node"+strconv.Itoa(depth), depth, n.text, n.id, depth)
		rawAssts, rawSubs := smartArtSplitHierarchyChildren(n)
		var assts []*smartArtDataNode
		for _, an := range rawAssts {
			if an != nil && !visitedDraw[an] {
				visitedDraw[an] = true
				assts = append(assts, an)
			}
		}
		var subs []*smartArtDataNode
		for _, ch := range rawSubs {
			if ch != nil && !visitedDraw[ch] {
				subs = append(subs, ch)
			}
		}
		asstH := boxH * 0.86
		asstW := math.Min(bw*0.92, math.Max((x1-x0)*0.42-colGap*0.5, 24.0))
		if asstW > area.Width()*0.38 {
			asstW = area.Width() * 0.38
		}
		trunkBottomY := rect.Max.Y
		var pb gfxgo.PathBuilder
		if len(assts) > 0 {
			asstGapX := math.Min(14.0, math.Max(6.0, colGap*0.8))
			for ai, an := range assts {
				arow := ai / 2
				aslot := slot + 1 + arow
				ay := area.Min.Y + float64(aslot)*(boxH+rowGap) + (boxH-asstH)*0.5
				amidY := ay + asstH*0.5
				if amidY > trunkBottomY {
					trunkBottomY = amidY
				}
				onRight := ai%2 == 0
				if onRight && cx+asstGapX+asstW > area.Max.X {
					onRight = false
				} else if !onRight && cx-asstGapX-asstW < area.Min.X {
					onRight = true
				}
				var ax float64
				var attachX float64
				if onRight {
					ax = cx + asstGapX
					attachX = ax
				} else {
					ax = cx - asstGapX - asstW
					attachX = ax + asstW
				}
				arect := gfxgo.RectXYWH(ax, ay, asstW, asstH)
				drawBox(arect, "asst", depth+1, an.text, an.id, 1000+depth)
				pb.MoveTo(gfxgo.Pt(cx, amidY))
				pb.LineTo(gfxgo.Pt(attachX, amidY))
			}
		}
		if len(subs) > 0 && depth+1 <= maxDepth {
			childTotal := 0
			childWeights := make([]int, len(subs))
			for ci, ch := range subs {
				w := getLeafW(ch)
				childWeights[ci] = w
				childTotal += w
			}
			if childTotal < 1 {
				childTotal = len(subs)
			}
			childSlot := depthSlotStart[depth+1]
			childY := area.Min.Y + float64(childSlot)*(boxH+rowGap)
			midY := childY - rowGap*0.5
			if midY < trunkBottomY+2 {
				midY = trunkBottomY + 2
			}
			pb.MoveTo(gfxgo.Pt(cx, rect.Max.Y))
			pb.LineTo(gfxgo.Pt(cx, midY))
			curX := x0
			firstX, lastX := cx, cx
			drawnSub := 0
			for ci, ch := range subs {
				w := (x1 - x0) * float64(childWeights[ci]) / float64(childTotal)
				if visitedDraw[ch] {
					curX += w
					continue
				}
				cr := drawTree(ch, depth+1, curX, curX+w)
				ccx := cr.Center().X
				if drawnSub == 0 || ccx < firstX {
					firstX = ccx
				}
				if drawnSub == 0 || ccx > lastX {
					lastX = ccx
				}
				drawnSub++
				pb.MoveTo(gfxgo.Pt(ccx, midY))
				pb.LineTo(gfxgo.Pt(ccx, cr.Min.Y))
				curX += w
			}
			if drawnSub > 0 {
				pb.MoveTo(gfxgo.Pt(firstX, midY))
				pb.LineTo(gfxgo.Pt(lastX, midY))
			}
		} else if len(assts) > 0 {
			pb.MoveTo(gfxgo.Pt(cx, rect.Max.Y))
			pb.LineTo(gfxgo.Pt(cx, trunkBottomY))
		}
		if len(subs) > 0 || len(assts) > 0 {
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    pb.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(lineCol), Width: lineW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
		}
		return rect
	}
	curX := area.Min.X
	for _, r := range roots {
		if r == nil || visitedDraw[r] {
			continue
		}
		w := area.Width() * float64(getLeafW(r)) / float64(totalLeaves)
		drawTree(r, 0, curX, curX+w)
		curX += w
	}
	baseSize := math.Min(10.5, math.Max(5.5, boxH*0.28))
	groupSpecs := make(map[int][]smartArtCardSpec)
	for _, pc := range placedCards {
		groupSpecs[pc.groupKey] = append(groupSpecs[pc.groupKey], pc.spec)
	}
	groupScales := make(map[int]float64, len(groupSpecs))
	for gk, specs := range groupSpecs {
		groupScales[gk] = smartArtSyncCardsScale(specs, baseSize, theme, fonts)
	}
	for _, pc := range placedCards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(pc.spec.title, pc.spec.details, pc.spec.rect, pc.textCol, baseSize, pc.spec.center, groupScales[pc.groupKey], theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), pc.modelID)
	}
	return out
}

// layoutSmartArtHorizHierarchy 以从左向右逐层展开的水平树状结构排版水平层次(Horizontal Hierarchy)型SmartArt（支持3+级任意深层树）
// 入参: roots 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtHorizHierarchy(roots []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if len(roots) == 0 {
		return nil
	}
	var lim *smartArtLimits
	if ctx != nil {
		lim = ctx.limits
	}
	maxDepth := 0
	leafCounts := make(map[*smartArtDataNode]int)
	visitedCount := make(map[*smartArtDataNode]bool)
	var countLeaves func(n *smartArtDataNode, d int) int
	countLeaves = func(n *smartArtDataNode, d int) int {
		if n == nil || smartArtLimitsDepthExceeded(lim, d) {
			return 0
		}
		if w, ok := leafCounts[n]; ok {
			return w
		}
		if visitedCount[n] {
			return 0
		}
		visitedCount[n] = true
		if d > maxDepth {
			maxDepth = d
		}
		sum := 0
		for _, ch := range n.children {
			sum += countLeaves(ch, d+1)
		}
		if sum < 1 {
			sum = 1
		}
		leafCounts[n] = sum
		return sum
	}
	totalLeaves := 0
	for _, r := range roots {
		totalLeaves += countLeaves(r, 0)
	}
	if totalLeaves < 1 {
		totalLeaves = 1
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	nCols := maxDepth + 1
	colGap := math.Min(18.0, area.Width()/float64(max(nCols*4, 1)))
	rowGap := math.Min(8.0, area.Height()/float64(max(totalLeaves*4, 1)))
	colW := (area.Width() - colGap*float64(nCols-1)) / float64(nCols)
	unitH := area.Height() / float64(totalLeaves)
	type placedHH struct {
		depth   int
		modelID string
		textCol gfxgo.Color
		spec    smartArtCardSpec
	}
	var placed []placedHH
	var out []SceneElement
	lineCol, lineW := ctx.resolveConnStyle("parTrans", 0, 1, rgb8Color(0x66, 0x66, 0x66), 1.0)
	visitedDraw := make(map[*smartArtDataNode]bool)
	var drawNode func(n *smartArtDataNode, depth int, y0, y1 float64) gfxgo.Rect
	drawNode = func(n *smartArtDataNode, depth int, y0, y1 float64) gfxgo.Rect {
		if n == nil || smartArtLimitsDepthExceeded(lim, depth) || depth > maxDepth || visitedDraw[n] {
			return gfxgo.Rect{}
		}
		visitedDraw[n] = true
		bh := math.Min(y1-y0-rowGap, math.Max(unitH-rowGap, 18.0))
		if bh > (y1-y0)*0.90 {
			bh = (y1 - y0) * 0.90
		}
		if bh < 12 {
			bh = math.Max(y1-y0-2, 10)
		}
		x := area.Min.X + float64(depth)*(colW+colGap)
		cy := (y0 + y1) * 0.5
		rect := gfxgo.RectXYWH(x, cy-bh*0.5, colW, bh)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node"+strconv.Itoa(depth), depth, nCols, rect, 1.0)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(6.0, bh*0.18)),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		ctx.tagElems(sIdx, len(out), n.id)
		placed = append(placed, placedHH{
			depth:   depth,
			modelID: n.id,
			textCol: tc,
			spec:    smartArtCardSpec{title: n.text, rect: smartArtInsetRect(rect, 4, 2, 4, 2), center: true},
		})
		var validCh []*smartArtDataNode
		for _, ch := range n.children {
			if ch != nil && !visitedDraw[ch] {
				validCh = append(validCh, ch)
			}
		}
		if len(validCh) > 0 {
			chTotal := 0
			for _, ch := range validCh {
				w := leafCounts[ch]
				if w < 1 {
					w = 1
				}
				chTotal += w
			}
			var pb gfxgo.PathBuilder
			midX := rect.Max.X + colGap*0.5
			pb.MoveTo(gfxgo.Pt(rect.Max.X, cy))
			pb.LineTo(gfxgo.Pt(midX, cy))
			curY := y0
			firstY, lastY := cy, cy
			drawnCh := 0
			for _, ch := range validCh {
				w := leafCounts[ch]
				if w < 1 {
					w = 1
				}
				h := (y1 - y0) * float64(w) / float64(chTotal)
				if visitedDraw[ch] {
					curY += h
					continue
				}
				cr := drawNode(ch, depth+1, curY, curY+h)
				ccy := cr.Center().Y
				if drawnCh == 0 || ccy < firstY {
					firstY = ccy
				}
				if drawnCh == 0 || ccy > lastY {
					lastY = ccy
				}
				drawnCh++
				pb.MoveTo(gfxgo.Pt(midX, ccy))
				pb.LineTo(gfxgo.Pt(cr.Min.X, ccy))
				curY += h
			}
			if drawnCh > 0 {
				pb.MoveTo(gfxgo.Pt(midX, firstY))
				pb.LineTo(gfxgo.Pt(midX, lastY))
				out = append(out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: pb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(lineCol), Width: lineW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
		return rect
	}
	curY := area.Min.Y
	for _, r := range roots {
		if r == nil || visitedDraw[r] {
			continue
		}
		w := leafCounts[r]
		if w < 1 {
			w = 1
		}
		h := area.Height() * float64(w) / float64(totalLeaves)
		drawNode(r, 0, curY, curY+h)
		curY += h
	}
	baseSize := math.Min(10.5, math.Max(5.5, unitH*0.32))
	depthSpecs := make(map[int][]smartArtCardSpec)
	for _, p := range placed {
		depthSpecs[p.depth] = append(depthSpecs[p.depth], p.spec)
	}
	scales := make(map[int]float64, len(depthSpecs))
	for d, specs := range depthSpecs {
		scales[d] = smartArtSyncCardsScale(specs, baseSize, theme, fonts)
	}
	for _, p := range placed {
		sIdx := len(out)
		smartArtDrawCardTextThemed(p.spec.title, p.spec.details, p.spec.rect, p.textCol, baseSize, p.spec.center, scales[p.depth], theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), p.modelID)
	}
	return out
}

// layoutSmartArtHangingOrgChart 以顶层水平展开、二级及更深下属垂直缩进悬挂排版悬挂组织图(Hanging Org Chart)
// 入参: roots 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtHangingOrgChart(roots []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if len(roots) == 0 {
		return nil
	}
	root := roots[0]
	assts, managers := smartArtSplitHierarchyChildren(root)
	if len(roots) > 1 {
		managers = roots
		root = nil
		assts = nil
	}
	visitedCount := make(map[*smartArtDataNode]bool)
	if root != nil {
		visitedCount[root] = true
		for _, an := range assts {
			if an != nil {
				visitedCount[an] = true
			}
		}
	}
	var lim *smartArtLimits
	if ctx != nil {
		lim = ctx.limits
	}
	subRowMemo := make(map[*smartArtDataNode]int)
	var countSubRows func(n *smartArtDataNode, d int) int
	countSubRows = func(n *smartArtDataNode, d int) int {
		if n == nil || smartArtLimitsDepthExceeded(lim, d) {
			return 0
		}
		if v, ok := subRowMemo[n]; ok {
			return v
		}
		if visitedCount[n] {
			return 0
		}
		visitedCount[n] = true
		tot := 1
		for _, ch := range n.children {
			tot += countSubRows(ch, d+1)
		}
		subRowMemo[n] = tot
		return tot
	}
	maxColRows := 1
	for _, mg := range managers {
		if r := countSubRows(mg, 1); r > maxColRows {
			maxColRows = r
		}
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := smartArtInsetRect(bounds, pad, pad, pad, pad)
	topRows := 0
	if root != nil {
		topRows = 1
		if len(assts) > 0 {
			topRows += (len(assts) + 1) / 2
		}
	}
	totalRows := topRows + maxColRows
	if totalRows < 1 {
		totalRows = 1
	}
	boxH, rowGap := smartArtFitAxisSlots(area.Height(), totalRows, math.Min(10.0, area.Height()/float64(max(totalRows*4, 1))), 0.25)
	type placedHang struct {
		groupKey int
		modelID  string
		textCol  gfxgo.Color
		spec     smartArtCardSpec
	}
	var placed []placedHang
	var out []SceneElement
	lineCol, lineW := ctx.resolveConnStyle("parTrans", 0, 1, rgb8Color(0x66, 0x66, 0x66), 1.0)
	drawCard := func(rect gfxgo.Rect, styleLbl string, idx, total int, text, modelID string, groupKey int) {
		fillP, _, st, tc, eff := ctx.resolveNodeVisual(styleLbl, idx, max(total, 1), rect, 1.0)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(6.0, math.Min(rect.Width(), boxH)*0.18)),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		ctx.tagElems(sIdx, len(out), modelID)
		placed = append(placed, placedHang{
			groupKey: groupKey,
			modelID:  modelID,
			textCol:  tc,
			spec:     smartArtCardSpec{title: text, rect: smartArtInsetRect(rect, 4, 2, 4, 2), center: true},
		})
	}
	var trunkPB gfxgo.PathBuilder
	topY := area.Min.Y
	rootCX := area.Center().X
	rootBotY := topY
	if root != nil {
		rootW := math.Min(area.Width()*0.42, 160.0)
		rootRect := gfxgo.RectXYWH(rootCX-rootW*0.5, topY, rootW, boxH)
		drawCard(rootRect, "node0", 0, 4, root.text, root.id, 0)
		rootBotY = rootRect.Max.Y
		if len(assts) > 0 {
			asstW := math.Min(rootW*0.85, area.Width()*0.34)
			for ai, an := range assts {
				ar := ai / 2
				ay := topY + float64(ar+1)*(boxH+rowGap)
				amidY := ay + boxH*0.5
				ax := rootCX + 12.0
				attachX := ax
				if ai%2 == 1 || ax+asstW > area.Max.X {
					ax = rootCX - 12.0 - asstW
					attachX = ax + asstW
				}
				drawCard(gfxgo.RectXYWH(ax, ay, asstW, boxH*0.88), "asst", 1, 4, an.text, an.id, 100)
				trunkPB.MoveTo(gfxgo.Pt(rootCX, amidY))
				trunkPB.LineTo(gfxgo.Pt(attachX, amidY))
				if amidY > rootBotY {
					rootBotY = amidY
				}
			}
			trunkPB.MoveTo(gfxgo.Pt(rootCX, rootRect.Max.Y))
			trunkPB.LineTo(gfxgo.Pt(rootCX, rootBotY))
		}
	}
	visitedDraw := make(map[*smartArtDataNode]bool)
	if root != nil {
		visitedDraw[root] = true
		for _, an := range assts {
			if an != nil {
				visitedDraw[an] = true
			}
		}
	}
	if len(managers) > 0 {
		nCols := len(managers)
		colW, colGap := smartArtFitAxisSlots(area.Width(), nCols, math.Min(12.0, area.Width()*0.03), 0.30)
		mgrY := area.Min.Y + float64(topRows)*(boxH+rowGap)
		if root != nil {
			midY := mgrY - rowGap*0.5
			if midY < rootBotY+2 {
				midY = rootBotY + 2
			}
			trunkPB.MoveTo(gfxgo.Pt(rootCX, rootBotY))
			trunkPB.LineTo(gfxgo.Pt(rootCX, midY))
			firstX := area.Min.X + colW*0.5
			lastX := area.Min.X + float64(nCols-1)*(colW+colGap) + colW*0.5
			trunkPB.MoveTo(gfxgo.Pt(firstX, midY))
			trunkPB.LineTo(gfxgo.Pt(lastX, midY))
			for ci := 0; ci < nCols; ci++ {
				mcx := area.Min.X + float64(ci)*(colW+colGap) + colW*0.5
				trunkPB.MoveTo(gfxgo.Pt(mcx, midY))
				trunkPB.LineTo(gfxgo.Pt(mcx, mgrY))
			}
		}
		for ci, mg := range managers {
			if mg == nil || visitedDraw[mg] {
				continue
			}
			visitedDraw[mg] = true
			colX := area.Min.X + float64(ci)*(colW+colGap)
			colRight := colX + colW
			minChildW := math.Min(18.0, colW*0.45)
			mgRect := gfxgo.RectXYWH(colX, mgrY, colW, boxH)
			drawCard(mgRect, "node1", 1, 4, mg.text, mg.id, 1)
			rowCursor := 1
			var drawHanging func(parentRect gfxgo.Rect, children []*smartArtDataNode, depth int)
			drawHanging = func(parentRect gfxgo.Rect, children []*smartArtDataNode, depth int) {
				if len(children) == 0 || smartArtLimitsDepthExceeded(lim, depth) {
					return
				}
				step := math.Min(10.0, colW*0.12)
				spineX := parentRect.Min.X + step
				indentX := spineX + step
				if indentX+minChildW > colRight {
					indentX = math.Max(colX, colRight-minChildW)
					spineX = math.Min(spineX, math.Max(colX, indentX-math.Min(step, 4.0)))
				}
				childW := math.Max(colRight-indentX, math.Min(minChildW, math.Max(colW, 0.5)))
				lastChildMidY := parentRect.Max.Y
				drewAny := false
				for _, ch := range children {
					if ch == nil || visitedDraw[ch] {
						continue
					}
					visitedDraw[ch] = true
					cy := mgrY + float64(rowCursor)*(boxH+rowGap)
					rowCursor++
					chRect := gfxgo.RectXYWH(indentX, cy, childW, boxH)
					drawCard(chRect, "node"+strconv.Itoa(depth), depth, 4, ch.text, ch.id, depth)
					cmidY := chRect.Center().Y
					trunkPB.MoveTo(gfxgo.Pt(spineX, cmidY))
					trunkPB.LineTo(gfxgo.Pt(chRect.Min.X, cmidY))
					if cmidY > lastChildMidY {
						lastChildMidY = cmidY
					}
					drewAny = true
					if len(ch.children) > 0 {
						drawHanging(chRect, ch.children, depth+1)
					}
				}
				if drewAny {
					trunkPB.MoveTo(gfxgo.Pt(spineX, parentRect.Max.Y))
					trunkPB.LineTo(gfxgo.Pt(spineX, lastChildMidY))
				}
			}
			drawHanging(mgRect, mg.children, 2)
		}
	}
	if tp := trunkPB.Build(); !tp.Empty() {
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: tp, Stroke: &SceneStroke{Paint: SolidScenePaint(lineCol), Width: lineW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
	baseSize := math.Min(10.5, math.Max(5.5, boxH*0.30))
	groupSpecs := make(map[int][]smartArtCardSpec)
	for _, p := range placed {
		groupSpecs[p.groupKey] = append(groupSpecs[p.groupKey], p.spec)
	}
	scales := make(map[int]float64, len(groupSpecs))
	for gk, specs := range groupSpecs {
		scales[gk] = smartArtSyncCardsScale(specs, baseSize, theme, fonts)
	}
	for _, p := range placed {
		sIdx := len(out)
		smartArtDrawCardTextThemed(p.spec.title, p.spec.details, p.spec.rect, p.textCol, baseSize, p.spec.center, scales[p.groupKey], theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), p.modelID)
	}
	return out
}

// layoutSmartArtCycle 以环形循环或辐射卫星圆拓扑排版Cycle/Radial类型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, radial 是否采用中心辐射布局, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtCycle(nodes []*smartArtDataNode, radial bool, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	cx, cy := bounds.Center().X, bounds.Center().Y
	minSide := math.Min(bounds.Width(), bounds.Height())
	var out []SceneElement
	connCol, connW := ctx.resolveConnStyle("sibTrans", 0, max(n, 1), rgb8Color(0x59, 0x59, 0x59), 1.5)
	if radial && n >= 2 {
		centerR := minSide * 0.16
		satN := n - 1
		orbitR := minSide * 0.34
		satR := math.Min(minSide*0.13, orbitR*math.Pi/float64(satN+1)*0.75)
		satBaseSize := math.Min(10.0, satR*0.36)
		satCards := make([]smartArtCardSpec, satN)
		satCols := make([]gfxgo.Color, satN)
		for i := 0; i < satN; i++ {
			ang := -math.Pi*0.5 + 2*math.Pi*float64(i)/float64(satN)
			sx := cx + orbitR*math.Cos(ang)
			sy := cy + orbitR*math.Sin(ang)
			var lp gfxgo.PathBuilder
			lp.MoveTo(gfxgo.Pt(cx+centerR*math.Cos(ang), cy+centerR*math.Sin(ang)))
			lp.LineTo(gfxgo.Pt(sx-satR*math.Cos(ang), sy-satR*math.Sin(ang)))
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    lp.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(connCol), Width: connW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
			cRect := gfxgo.RectXYWH(sx-satR, sy-satR, 2*satR, 2*satR)
			fillP, _, st, tc, eff := ctx.resolveNodeVisual("node1", i+1, n, cRect, 1.25)
			var cp gfxgo.PathBuilder
			cp.AddCircle(gfxgo.Pt(sx, sy), satR)
			sIdx := len(out)
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: cp.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
			})
			ctx.tagElems(sIdx, len(out), nodes[i+1].id)
			title, bullets := smartArtNodeTitleAndBullets(nodes[i+1])
			satCards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(sx-satR*0.8, sy-satR*0.7, satR*1.6, satR*1.4), center: true}
			satCols[i] = tc
		}
		satScale := smartArtSyncCardsScale(satCards, satBaseSize, theme, fonts)
		for i, card := range satCards {
			sIdx := len(out)
			smartArtDrawCardTextThemed(card.title, card.details, card.rect, satCols[i], satBaseSize, card.center, satScale, theme, fonts, &out)
			ctx.tagElems(sIdx, len(out), nodes[i+1].id)
		}
		cRect := gfxgo.RectXYWH(cx-centerR, cy-centerR, 2*centerR, 2*centerR)
		cFillP, _, cSt, cTC, cEff := ctx.resolveNodeVisual("node0", 0, n, cRect, 1.5)
		var centerP gfxgo.PathBuilder
		centerP.AddCircle(gfxgo.Pt(cx, cy), centerR)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: centerP.Build(), Fill: cFillP, FillRule: gfxgo.FillNonZero, Stroke: cSt, Matrix: gfxgo.Identity(), Opacity: 1, Effects: cEff},
		})
		title, bullets := smartArtNodeTitleAndBullets(nodes[0])
		smartArtDrawCardTextThemed(title, bullets, gfxgo.RectXYWH(cx-centerR*0.8, cy-centerR*0.7, centerR*1.6, centerR*1.4), cTC, math.Min(11.0, centerR*0.35), true, 1.0, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[0].id)
		return out
	}
	orbitR := minSide * 0.32
	nodeR := math.Min(minSide*0.14, orbitR*math.Pi/float64(n+1)*0.78)
	var ringPB gfxgo.PathBuilder
	ringPB.AddCircle(gfxgo.Pt(cx, cy), orbitR)
	out = append(out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    ringPB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xA6, 0xA6, 0xA6)), Width: connW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	baseSize := math.Min(10.5, nodeR*0.35)
	cards := make([]smartArtCardSpec, n)
	cols := make([]gfxgo.Color, n)
	for i, nd := range nodes {
		ang := -math.Pi*0.5 + 2*math.Pi*float64(i)/float64(n)
		nx := cx + orbitR*math.Cos(ang)
		ny := cy + orbitR*math.Sin(ang)
		nextAng := -math.Pi*0.5 + 2*math.Pi*float64(i+1)/float64(n)
		midAng := (ang + nextAng) * 0.5
		ax := cx + orbitR*math.Cos(midAng)
		ay := cy + orbitR*math.Sin(midAng)
		tx := -math.Sin(midAng)
		ty := math.Cos(midAng)
		smartArtDrawArrow(gfxgo.Pt(ax-tx*4, ay-ty*4), gfxgo.Pt(ax+tx*5, ay+ty*5), connCol, connW, &out)
		cRect := gfxgo.RectXYWH(nx-nodeR, ny-nodeR, 2*nodeR, 2*nodeR)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, cRect, 1.25)
		var cp gfxgo.PathBuilder
		cp.AddCircle(gfxgo.Pt(nx, ny), nodeR)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: cp.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		ctx.tagElems(sIdx, len(out), nd.id)
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(nx-nodeR*0.82, ny-nodeR*0.72, nodeR*1.64, nodeR*1.44), center: true}
		cols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, cols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtMatrix 以匀称行列网格卡片排版矩阵型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtMatrix(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	cols := int(math.Ceil(math.Sqrt(float64(n))))
	rows := int(math.Ceil(float64(n) / float64(cols)))
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := smartArtInsetRect(bounds, pad, pad, pad, pad)
	baseGap := math.Min(10.0, math.Min(area.Width(), area.Height())*0.04)
	cw, gapX := smartArtFitAxisSlots(area.Width(), cols, baseGap, 0.30)
	ch, gapY := smartArtFitAxisSlots(area.Height(), rows, baseGap, 0.30)
	baseSize := math.Max(math.Min(11.0, ch*0.22), 1.0)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		r := i / cols
		c := i % cols
		rect := gfxgo.RectXYWH(area.Min.X+float64(c)*(cw+gapX), area.Min.Y+float64(r)*(ch+gapY), cw, ch)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, rect, 1.0)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(8.0, math.Min(cw, ch)*0.12)),
				Fill:     fillP,
				FillRule: gfxgo.FillNonZero,
				Stroke:   st,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		ctx.tagElems(sIdx, len(out), nd.id)
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: smartArtInsetRect(rect, 8, 6, 8, 6), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtPyramid 自顶向下按等高阶梯梯形排版金字塔型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtPyramid(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.05
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := 3.0
	if n > 1 {
		maxGap := area.Height() * 0.25 / float64(n-1)
		if gap > maxGap {
			gap = maxGap
		}
	}
	layerH := (area.Height() - gap*float64(n-1)) / float64(n)
	if layerH < 0 {
		layerH = 0
	}
	cx := area.Center().X
	baseSize := math.Min(10.5, math.Max(1.0, layerH*0.36))
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		y0 := area.Min.Y + float64(i)*(layerH+gap)
		y1 := y0 + layerH
		topHalf := (area.Width() * 0.5) * (float64(i) / float64(n))
		botHalf := (area.Width() * 0.5) * (float64(i+1) / float64(n))
		trapRect := gfxgo.RectXYWH(cx-botHalf, y0, 2*botHalf, layerH)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, trapRect, 1.0)
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(cx-topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+botHalf, y1))
		pb.LineTo(gfxgo.Pt(cx-botHalf, y1))
		pb.Close()
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		ctx.tagElems(sIdx, len(out), nd.id)
		midW := (topHalf + botHalf) * 0.9
		if midW < 24 {
			midW = math.Max(botHalf*1.4, 24)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(cx-midW*0.5, y0+2, midW, math.Max(layerH-4, 0)), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtVenn 以半透明交叠圆拓扑排版维恩图(Venn)型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtVenn(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	cx, cy := bounds.Center().X, bounds.Center().Y
	minSide := math.Min(bounds.Width(), bounds.Height())
	r := minSide * 0.30
	orbitR := r * 0.56
	if n == 1 {
		r = minSide * 0.42
		orbitR = 0
	} else if n == 2 {
		r = math.Min(bounds.Width()*0.32, bounds.Height()*0.42)
		orbitR = r * 0.52
	} else if n > 4 {
		r = minSide * 0.25
		orbitR = r * 0.72
	}
	baseSize := math.Min(10.5, r*0.32)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		var vx, vy, lx, ly float64
		if n == 1 {
			vx, vy = cx, cy
			lx, ly = cx, cy
		} else if n == 2 {
			dir := -1.0
			if i == 1 {
				dir = 1.0
			}
			vx, vy = cx+dir*orbitR, cy
			lx, ly = vx+dir*r*0.22, vy
		} else {
			ang := -math.Pi*0.5 + 2*math.Pi*float64(i)/float64(n)
			vx = cx + orbitR*math.Cos(ang)
			vy = cy + orbitR*math.Sin(ang)
			lx = vx + r*0.24*math.Cos(ang)
			ly = vy + r*0.24*math.Sin(ang)
		}
		cRect := gfxgo.RectXYWH(vx-r, vy-r, 2*r, 2*r)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, cRect, 1.5)
		var cp gfxgo.PathBuilder
		cp.AddCircle(gfxgo.Pt(vx, vy), r)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: cp.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 0.62, Effects: eff},
		})
		ctx.tagElems(sIdx, len(out), nd.id)
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(lx-r*0.62, ly-r*0.48, r*1.24, r*0.96), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtFunnel 自顶向下按由宽到窄倒梯形排版漏斗型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtFunnel(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.05
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := 3.0
	if n > 1 {
		maxGap := area.Height() * 0.25 / float64(n-1)
		if gap > maxGap {
			gap = maxGap
		}
	}
	layerH := (area.Height() - gap*float64(n-1)) / float64(n)
	if layerH < 0 {
		layerH = 0
	}
	cx := area.Center().X
	minHalf := area.Width() * 0.14
	maxHalf := area.Width() * 0.50
	baseSize := math.Min(10.5, math.Max(1.0, layerH*0.36))
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		y0 := area.Min.Y + float64(i)*(layerH+gap)
		y1 := y0 + layerH
		t0 := float64(i) / float64(n)
		t1 := float64(i+1) / float64(n)
		topHalf := maxHalf - (maxHalf-minHalf)*t0
		botHalf := maxHalf - (maxHalf-minHalf)*t1
		trapRect := gfxgo.RectXYWH(cx-topHalf, y0, 2*topHalf, layerH)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, trapRect, 1.0)
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(cx-topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+botHalf, y1))
		pb.LineTo(gfxgo.Pt(cx-botHalf, y1))
		pb.Close()
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		ctx.tagElems(sIdx, len(out), nd.id)
		midW := (topHalf + botHalf) * 0.88
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(cx-midW*0.5, y0+2, midW, math.Max(layerH-4, 0)), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtBullseye 以偏底对齐的同心圆环排版靶心/关系型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtBullseye(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	cx, cy := bounds.Center().X, bounds.Center().Y
	outerR := math.Min(bounds.Width(), bounds.Height()) * 0.45
	ringStep := outerR / float64(n)
	baseSize := math.Min(10.5, ringStep*0.52)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i := 0; i < n; i++ {
		r := outerR * float64(n-i) / float64(n)
		ringCY := cy + (outerR-r)*0.36
		cRect := gfxgo.RectXYWH(cx-r, ringCY-r, 2*r, 2*r)
		fillP, _, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, cRect, 1.5)
		var cp gfxgo.PathBuilder
		cp.AddCircle(gfxgo.Pt(cx, ringCY), r)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: cp.Build(), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		ctx.tagElems(sIdx, len(out), nodes[i].id)
		var tr gfxgo.Rect
		if i == n-1 {
			tr = gfxgo.RectXYWH(cx-r*0.76, ringCY-r*0.64, r*1.52, r*1.28)
		} else {
			nextR := outerR * float64(n-i-1) / float64(n)
			nextTop := cy + (outerR-nextR)*0.36 - nextR
			curTop := ringCY - r
			bandH := math.Max(nextTop-curTop-2, 10)
			bandMidY := curTop + bandH*0.5
			dy := math.Abs(bandMidY - ringCY)
			chordHalf := math.Sqrt(math.Max(r*r-dy*dy, 16))
			tr = gfxgo.RectXYWH(cx-chordHalf*0.86, curTop+1, chordHalf*1.72, bandH)
		}
		title, bullets := smartArtNodeTitleAndBullets(nodes[i])
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: tr, center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtPicture 以带上部图片框与下部标题要点的卡片网格排版图片列表型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtPicture(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool)) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	cols := n
	rows := 1
	if n > 4 {
		cols = int(math.Ceil(float64(n) / 2.0))
		rows = 2
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := smartArtInsetRect(bounds, pad, pad, pad, pad)
	baseGap := math.Min(12.0, math.Min(area.Width(), area.Height())*0.04)
	cardW, gapX := smartArtFitAxisSlots(area.Width(), cols, baseGap, 0.30)
	cardH, gapY := smartArtFitAxisSlots(area.Height(), rows, baseGap, 0.30)
	imgH := cardH * 0.58
	txtH := cardH - imgH
	baseSize := math.Max(math.Min(10.5, txtH*0.28), 1.0)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		r := i / cols
		c := i % cols
		x := area.Min.X + float64(c)*(cardW+gapX)
		y := area.Min.Y + float64(r)*(cardH+gapY)
		cardRect := gfxgo.RectXYWH(x, y, cardW, cardH)
		rad := math.Min(8.0, math.Min(cardW, cardH)*0.1)
		fillP, fill, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, cardRect, 1.0)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: smartArtRoundRectPath(cardRect, rad), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		imgPad := math.Min(6.0, math.Min(cardW*0.06, imgH*0.15))
		imgRect := smartArtInsetRect(gfxgo.RectXYWH(x, y, cardW, imgH), imgPad, imgPad, imgPad, imgPad*0.5)
		var imgBytes []byte
		var imgFmt string
		if nd.blipRID != "" && resolveBlip != nil {
			if b, f, ok := resolveBlip(nd.blipRID); ok {
				imgBytes = b
				imgFmt = f
			}
		}
		if len(imgBytes) > 0 {
			clipPath := smartArtRoundRectPath(imgRect, math.Min(5.0, rad*0.7))
			out = append(out, SceneElement{
				Kind: SceneElementClipPush,
				Clip: &SceneClip{Path: clipPath, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()},
			})
			out = append(out, SceneElement{
				Kind:  SceneElementImage,
				Image: &SceneImage{Data: imgBytes, Format: imgFmt, Bounds: imgRect, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			out = append(out, SceneElement{Kind: SceneElementClipPop})
		} else {
			tintBg := applyDMLColorMods(fill, []dmlColorMod{{Kind: dmlModTint, Value: 0.22}})
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     smartArtRoundRectPath(imgRect, math.Min(5.0, rad*0.7)),
					Fill:     SolidScenePaint(tintBg),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 0.8, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			var iconPB gfxgo.PathBuilder
			iconPB.MoveTo(gfxgo.Pt(imgRect.Min.X+imgRect.Width()*0.15, imgRect.Max.Y-imgRect.Height()*0.2))
			iconPB.LineTo(gfxgo.Pt(imgRect.Min.X+imgRect.Width()*0.42, imgRect.Min.Y+imgRect.Height()*0.38))
			iconPB.LineTo(gfxgo.Pt(imgRect.Min.X+imgRect.Width()*0.62, imgRect.Max.Y-imgRect.Height()*0.35))
			iconPB.LineTo(gfxgo.Pt(imgRect.Min.X+imgRect.Width()*0.76, imgRect.Min.Y+imgRect.Height()*0.48))
			iconPB.LineTo(gfxgo.Pt(imgRect.Max.X-imgRect.Width()*0.12, imgRect.Max.Y-imgRect.Height()*0.2))
			iconPB.Close()
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: iconPB.Build(), Fill: SolidScenePaint(fill), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 0.45},
			})
		}
		ctx.tagElems(sIdx, len(out), nd.id)
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: smartArtInsetRect(gfxgo.RectXYWH(x, y+imgH, cardW, txtH), 6, 2, 6, 4), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// layoutSmartArtList 以带左侧主题色徽章条的纵向圆角卡片列表排版List型SmartArt并应用QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtList(nodes []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := smartArtInsetRect(bounds, pad, pad, pad, pad)
	rowH, gap := smartArtFitAxisSlots(area.Height(), n, math.Min(8.0, area.Height()*0.04), 0.30)
	badgeW := math.Min(area.Width()*0.18, math.Max(math.Min(28.0, area.Width()*0.18), rowH*0.9))
	if badgeW <= 0 {
		badgeW = math.Max(area.Width()*0.12, 1.0)
	}
	badgeSize := math.Max(math.Min(12.0, rowH*0.42), 1.0)
	bodySize := math.Max(math.Min(10.5, rowH*0.32), 1.0)
	badgeCards := make([]smartArtCardSpec, n)
	badgeCols := make([]gfxgo.Color, n)
	bodyCards := make([]smartArtCardSpec, n)
	var out []SceneElement
	for i, nd := range nodes {
		y := area.Min.Y + float64(i)*(rowH+gap)
		cardRect := gfxgo.RectXYWH(area.Min.X, y, area.Width(), rowH)
		badgeRect := gfxgo.RectXYWH(area.Min.X, y, badgeW, rowH)
		badgeFillP, fill, _, badgeTC, eff := ctx.resolveNodeVisual("node0", i, n, badgeRect, 0)
		tintBg := applyDMLColorMods(fill, []dmlColorMod{{Kind: dmlModTint, Value: 0.16}})
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(cardRect, math.Min(6.0, rowH*0.2)),
				Fill:     SolidScenePaint(tintBg),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(fill), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  eff,
			},
		})
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(badgeRect, math.Min(6.0, rowH*0.2)),
				Fill:     badgeFillP,
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		ctx.tagElems(sIdx, len(out), nd.id)
		badgeCards[i] = smartArtCardSpec{title: strconv.Itoa(i + 1), rect: badgeRect, center: true}
		badgeCols[i] = badgeTC
		title, bullets := smartArtNodeTitleAndBullets(nd)
		textRect := smartArtInsetRect(gfxgo.RectXYWH(area.Min.X+badgeW, y, math.Max(area.Width()-badgeW, 1.0), rowH), 8, 4, 6, 4)
		bodyCards[i] = smartArtCardSpec{title: title, details: bullets, node: nd, includeChildren: true, rect: textRect, center: false}
	}
	badgeScale := smartArtSyncCardsScale(badgeCards, badgeSize, theme, fonts)
	bodyScale := smartArtSyncCardsScale(bodyCards, bodySize, theme, fonts)
	for i := 0; i < n; i++ {
		sIdx := len(out)
		smartArtDrawCardTextThemed(badgeCards[i].title, nil, badgeCards[i].rect, badgeCols[i], badgeSize, true, badgeScale, theme, fonts, &out)
		smartArtDrawCardSpec(bodyCards[i], rgb8Color(0x1F, 0x1F, 0x1F), bodySize, bodyScale, theme, ctx.clrMap, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
}

// smartArtCloneRichParas 深拷贝并补齐逻辑节点<dgm:t>的富文本段落样式
// 入参: nd 逻辑数据节点指针, fallbackSize 缺省字号, defAlign 默认对齐方式, boldIfUnset 缺省时是否自动加粗, forceBullet 无项目符号时是否自动补充项目符号, extraLvl 附加多级缩进级别
// 返回: []smartArtTextPara 克隆并补齐后的段落切片
func smartArtCloneRichParas(nd *smartArtDataNode, fallbackSize float64, defAlign string, boldIfUnset, forceBullet bool, extraLvl int) []smartArtTextPara {
	if nd == nil {
		return nil
	}
	if nd.txBody != nil && len(nd.txBody.paras) > 0 {
		out := make([]smartArtTextPara, 0, len(nd.txBody.paras))
		for pi, p := range nd.txBody.paras {
			cp := p
			if !cp.hasAlign {
				cp.align = defAlign
			}
			cp.lvl += extraLvl
			if cp.defFontSize <= 0 {
				cp.defFontSize = fallbackSize
			}
			hasText := false
			cp.runs = make([]smartArtTextRun, 0, len(p.runs))
			for _, r := range p.runs {
				rc := r
				if rc.fontSize <= 0 {
					rc.fontSize = cp.defFontSize
				}
				if boldIfUnset && pi == 0 && !rc.bold && !rc.italic && !rc.hasColor && r.fontSize <= 0 && !p.defBold {
					rc.bold = true
				}
				if strings.TrimSpace(rc.text) != "" {
					hasText = true
				}
				cp.runs = append(cp.runs, rc)
			}
			if !hasText {
				continue
			}
			if forceBullet && cp.bullet == "" && cp.buAutoNum == "" && !cp.hasBuNone {
				cp.bullet = "•"
			}
			out = append(out, cp)
		}
		if len(out) > 0 {
			return out
		}
	}
	if t := strings.TrimSpace(nd.text); t != "" {
		p := smartArtTextPara{
			align: defAlign,
			lvl:   extraLvl,
			runs:  []smartArtTextRun{{text: t, fontSize: fallbackSize, bold: boldIfUnset}},
		}
		if forceBullet {
			p.bullet = "•"
		}
		return []smartArtTextPara{p}
	}
	return nil
}

// smartArtBuildRichNodeTextBody 保留节点原始<dgm:t>局部富文本样式(粗斜体、字号、颜色、对齐、多级项目符号)构建SmartArt文本框
// 入参: nd 逻辑数据节点指针, baseSize 主基准字号, secSize 次级要点基准字号, alignCenter 是否默认居中对齐, includeChildren 是否附加子节点富文本要点
// 返回: *smartArtTextBody 构建的富文本框对象，无文本时返回nil
func smartArtBuildRichNodeTextBody(nd *smartArtDataNode, baseSize, secSize float64, alignCenter, includeChildren bool) *smartArtTextBody {
	if nd == nil {
		return nil
	}
	if baseSize < 4.5 {
		baseSize = 4.5
	}
	if secSize <= 0 {
		secSize = math.Max(4.0, baseSize*0.84)
	}
	defAlign := "l"
	if alignCenter {
		defAlign = "ctr"
	}
	paras := smartArtCloneRichParas(nd, baseSize, defAlign, true, false, 0)
	if includeChildren {
		var appendChildren func(list []*smartArtDataNode, lvl int)
		appendChildren = func(list []*smartArtDataNode, lvl int) {
			for _, ch := range list {
				if ch == nil {
					continue
				}
				chAlign := defAlign
				if lvl > 0 && alignCenter {
					chAlign = "l"
				}
				chSize := math.Max(4.0, secSize*math.Pow(0.92, float64(max(lvl-1, 0))))
				cp := smartArtCloneRichParas(ch, chSize, chAlign, false, true, lvl)
				paras = append(paras, cp...)
				if len(ch.children) > 0 && lvl < 3 {
					appendChildren(ch.children, lvl+1)
				}
			}
		}
		appendChildren(nd.children, 1)
	}
	if len(paras) == 0 {
		return nil
	}
	anchor := "ctr"
	wrap := true
	var rot float64
	vert := ""
	if nd.txBody != nil {
		if nd.txBody.anchor != "" {
			anchor = nd.txBody.anchor
		}
		wrap = nd.txBody.wrap
		rot = nd.txBody.rot
		vert = nd.txBody.vert
	}
	return &smartArtTextBody{
		lIns:   0,
		tIns:   0,
		rIns:   0,
		bIns:   0,
		anchor: anchor,
		wrap:   wrap,
		rot:    rot,
		vert:   vert,
		paras:  paras,
	}
}

// smartArtBuildCardTextBody 构建降级卡片的文本框模型（留空显式字体名以自动继承主题多脚本三槽字体）
// 入参: title 卡片主标题文本, details 子要点文本列表, baseSize 基准字号, alignCenter 是否居中对齐
// 返回: *smartArtTextBody 构建的文本框对象，若无文本返回nil
func smartArtBuildCardTextBody(title string, details []string, baseSize float64, alignCenter bool) *smartArtTextBody {
	if baseSize < 4.5 {
		baseSize = 4.5
	}
	var allParas []smartArtTextPara
	align := "l"
	if alignCenter {
		align = "ctr"
	}
	if trimmedTitle := strings.TrimSpace(title); trimmedTitle != "" {
		allParas = append(allParas, smartArtTextPara{
			align: align,
			runs:  []smartArtTextRun{{text: trimmedTitle, fontSize: baseSize, bold: true}},
		})
	}
	subSize := math.Max(4.0, baseSize*0.84)
	for _, d := range details {
		trimmedDetail := strings.TrimSpace(d)
		if trimmedDetail == "" {
			continue
		}
		allParas = append(allParas, smartArtTextPara{
			align: align,
			runs:  []smartArtTextRun{{text: "• " + trimmedDetail, fontSize: subSize}},
		})
	}
	if len(allParas) == 0 {
		return nil
	}
	return &smartArtTextBody{
		lIns:   0,
		tIns:   0,
		rIns:   0,
		bIns:   0,
		anchor: "ctr",
		wrap:   true,
		paras:  allParas,
	}
}

// smartArtCardSpecTextBody 优先保留节点原始<dgm:t>富文本并回退纯文本构建卡片文本框
// 入参: c 卡片排版规格, baseSize 基准字号
// 返回: *smartArtTextBody 构建的文本框指针
func smartArtCardSpecTextBody(c smartArtCardSpec, baseSize float64) *smartArtTextBody {
	if c.node != nil && c.node.txBody != nil && len(c.node.txBody.paras) > 0 {
		if tb := smartArtBuildRichNodeTextBody(c.node, baseSize, 0, c.center, c.includeChildren); tb != nil {
			return tb
		}
	}
	return smartArtBuildCardTextBody(c.title, c.details, baseSize, c.center)
}

// smartArtSyncCardsScale 计算同级卡片组的统一最小字号缩放比例
// 入参: cards 同级卡片规格切片, baseSize 基准字号, theme 文档主题数据, fonts 字体目录
// 返回: float64 统一最小缩放比例(0.05..1.0)
func smartArtSyncCardsScale(cards []smartArtCardSpec, baseSize float64, theme *themeData, fonts *fontCatalog) float64 {
	minScale := 1.0
	for _, c := range cards {
		if c.rect.Width() <= 4 || c.rect.Height() <= 4 {
			continue
		}
		tb := smartArtCardSpecTextBody(c, baseSize)
		if tb == nil {
			continue
		}
		xf := dmlTransform{X: c.rect.Min.X, Y: c.rect.Min.Y, W: c.rect.Width(), H: c.rect.Height()}
		normParas := smartArtNormalizeParas(tb, theme, true)
		if len(normParas) == 0 {
			continue
		}
		sc := computeSmartArtTextBodyScaleForParas(tb, normParas, xf, theme, fonts, minScale)
		if sc < minScale {
			minScale = sc
		}
	}
	return minScale
}

// smartArtDrawCardSpec 按卡片规格保留节点原始<dgm:t>富文本样式并应用同级统一缩放绘制文本
// 入参: c 卡片规格, textColor 默认文字颜色, baseSize 基准字号, scale 同级缩放上限, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, out 场景元素输出切片指针
func smartArtDrawCardSpec(c smartArtCardSpec, textColor gfxgo.Color, baseSize, scale float64, theme *themeData, clrMap map[string]string, fonts *fontCatalog, out *[]SceneElement) {
	if c.rect.Width() <= 4 || c.rect.Height() <= 4 {
		return
	}
	tb := smartArtCardSpecTextBody(c, baseSize)
	if tb == nil {
		return
	}
	tb.maxScale = scale
	st := smartArtStyleRef{fontColor: dmlColorSpec{Kind: dmlColorSRGB, RGB: textColor}}
	xf := dmlTransform{X: c.rect.Min.X, Y: c.rect.Min.Y, W: c.rect.Width(), H: c.rect.Height()}
	renderSmartArtTextBody(tb, xf, gfxgo.Identity(), st, false, theme, clrMap, fonts, out)
}

// smartArtDrawCardTextThemed 在指定卡片矩形内按主题三槽字体与同级统一缩放绘制标题和子要点文本
// 入参: title 卡片主标题文本, details 子要点文本列表, rect 目标排版矩形, textColor 文字颜色, baseSize 基准字号, alignCenter 是否居中对齐, scale 同级统一缩放上限, theme 文档主题数据, fonts 字体目录, out 场景元素输出切片指针
func smartArtDrawCardTextThemed(title string, details []string, rect gfxgo.Rect, textColor gfxgo.Color, baseSize float64, alignCenter bool, scale float64, theme *themeData, fonts *fontCatalog, out *[]SceneElement) {
	if rect.Width() <= 4 || rect.Height() <= 4 {
		return
	}
	tb := smartArtBuildCardTextBody(title, details, baseSize, alignCenter)
	if tb == nil {
		return
	}
	tb.maxScale = scale
	st := smartArtStyleRef{fontColor: dmlColorSpec{Kind: dmlColorSRGB, RGB: textColor}}
	xf := dmlTransform{X: rect.Min.X, Y: rect.Min.Y, W: rect.Width(), H: rect.Height()}
	renderSmartArtTextBody(tb, xf, gfxgo.Identity(), st, false, theme, nil, fonts, out)
}

// smartArtDrawArrow 绘制从from指向to的矢量线段与实心三角形箭头
// 入参: from 起点坐标, to 终点坐标, color 箭头颜色, width 线段宽度, out 场景元素输出切片指针
func smartArtDrawArrow(from, to gfxgo.Point, color gfxgo.Color, width float64, out *[]SceneElement) {
	dx := to.X - from.X
	dy := to.Y - from.Y
	dist := math.Hypot(dx, dy)
	if dist <= 1e-4 {
		return
	}
	ux, uy := dx/dist, dy/dist
	headLen := math.Min(dist*0.55, math.Max(5.0, width*3.5))
	headW := headLen * 0.5
	var linePB gfxgo.PathBuilder
	linePB.MoveTo(from)
	linePB.LineTo(gfxgo.Pt(to.X-ux*headLen*0.7, to.Y-uy*headLen*0.7))
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    linePB.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(color), Width: width, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	baseX, baseY := to.X-ux*headLen, to.Y-uy*headLen
	nx, ny := -uy*headW, ux*headW
	var headPB gfxgo.PathBuilder
	headPB.MoveTo(to)
	headPB.LineTo(gfxgo.Pt(baseX+nx, baseY+ny))
	headPB.LineTo(gfxgo.Pt(baseX-nx, baseY-ny))
	headPB.Close()
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     headPB.Build(),
			Fill:     SolidScenePaint(color),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	})
}

// smartArtRoundRectPath 构建绝对坐标矩形的圆角闭合矢量路径
// 入参: r 目标矩形区域, rad 圆角半径
// 返回: gfxgo.Path 构建的圆角矩形路径
func smartArtRoundRectPath(r gfxgo.Rect, rad float64) gfxgo.Path {
	w, h := r.Width(), r.Height()
	if w <= 0 || h <= 0 {
		return gfxgo.Path{}
	}
	maxR := math.Min(w, h) * 0.5
	if rad > maxR {
		rad = maxR
	}
	if rad < 0 {
		rad = 0
	}
	var pb gfxgo.PathBuilder
	buildCornerRectPath(&pb, w, h, rad, rad, rad, rad, false, false, false, false)
	return pb.Build().Transform(gfxgo.Translate(r.Min.X, r.Min.Y))
}

// smartArtNodeTitleAndBullets 提取SmartArt节点的标题与子节点要点文本列表
// 入参: n 逻辑数据节点指针
// 返回: string 节点标题文本, []string 子节点要点文本列表
func smartArtNodeTitleAndBullets(n *smartArtDataNode) (string, []string) {
	if n == nil {
		return "", nil
	}
	title := strings.TrimSpace(n.text)
	var bullets []string
	for _, ch := range n.children {
		if t := strings.TrimSpace(ch.text); t != "" {
			bullets = append(bullets, t)
		}
	}
	return title, bullets
}

// NewSmartArt 以指定布局标识创建结构化SmartArt图示模型（支持16类标准布局名或完整layoutDef URI）
// 入参: layoutID 布局标识（如list/process/chevron/timeline/snake/hierarchy/horizontalHierarchy/hangingOrgChart/cycle/radial/matrix/pyramid/venn/funnel/bullseye/picture）
// 返回: *SmartArtModel 新建的SmartArt模型指针
func NewSmartArt(layoutID string) *SmartArtModel {
	lid := strings.TrimSpace(layoutID)
	if lid == "" {
		lid = "list"
	}
	return &SmartArtModel{
		LayoutID: lid,
		Width:    480,
		Height:   270,
	}
}

// smartArtFindNodeByID 在SmartArt节点树中带环路防护递归查找匹配ID的节点指针
// 入参: nodes 节点切片, id 目标节点唯一标识, visited 已访问节点集合
// 返回: *SmartArtNode 命中节点指针，未找到返回nil
func smartArtFindNodeByID(nodes []*SmartArtNode, id string, visited map[*SmartArtNode]bool) *SmartArtNode {
	for _, n := range nodes {
		if n == nil || visited[n] {
			continue
		}
		visited[n] = true
		if n.ID == id {
			return n
		}
		if found := smartArtFindNodeByID(n.Children, id, visited); found != nil {
			return found
		}
	}
	return nil
}

// smartArtDeleteNodeFromList 从SmartArt节点切片及子树中带环路防护递归删除指定ID节点
// 入参: nodes 节点切片指针, id 目标节点唯一标识, visited 已访问节点集合
// 返回: bool 是否找到并删除
func smartArtDeleteNodeFromList(nodes *[]*SmartArtNode, id string, visited map[*SmartArtNode]bool) bool {
	list := *nodes
	for i, n := range list {
		if n == nil || visited[n] {
			continue
		}
		visited[n] = true
		if n.ID == id {
			*nodes = append(list[:i], list[i+1:]...)
			return true
		}
		if smartArtDeleteNodeFromList(&n.Children, id, visited) {
			return true
		}
	}
	return false
}

// smartArtLocateNode 在SmartArt节点树中定位目标节点所在的切片指针、索引与父节点切片指针及索引
// 入参: root 根节点切片指针, id 目标节点ID
// 返回: *[]*SmartArtNode 节点所在切片指针, int 节点在切片中索引, *[]*SmartArtNode 父节点所在切片指针, int 父节点索引, *SmartArtNode 父节点指针, bool 是否找到
func smartArtLocateNode(root *[]*SmartArtNode, id string) (*[]*SmartArtNode, int, *[]*SmartArtNode, int, *SmartArtNode, bool) {
	visited := make(map[*SmartArtNode]bool)
	var walk func(cur *[]*SmartArtNode, parentSlice *[]*SmartArtNode, parentIdx int, parentNode *SmartArtNode) (*[]*SmartArtNode, int, *[]*SmartArtNode, int, *SmartArtNode, bool)
	walk = func(cur *[]*SmartArtNode, parentSlice *[]*SmartArtNode, parentIdx int, parentNode *SmartArtNode) (*[]*SmartArtNode, int, *[]*SmartArtNode, int, *SmartArtNode, bool) {
		list := *cur
		for i, n := range list {
			if n == nil || visited[n] {
				continue
			}
			visited[n] = true
			if n.ID == id {
				return cur, i, parentSlice, parentIdx, parentNode, true
			}
			if s, idx, ps, pidx, pn, ok := walk(&n.Children, cur, i, n); ok {
				return s, idx, ps, pidx, pn, true
			}
		}
		return nil, -1, nil, -1, nil, false
	}
	return walk(root, nil, -1, nil)
}

// smartArtSubtreeContains 判断指定节点及其后代子树中是否包含目标节点指针
// 入参: root 起始子树根节点, target 待检测目标节点
// 返回: bool 是否包含
func smartArtSubtreeContains(root, target *SmartArtNode) bool {
	if root == nil || target == nil {
		return false
	}
	visited := make(map[*SmartArtNode]bool)
	var walk func(n *SmartArtNode) bool
	walk = func(n *SmartArtNode) bool {
		if n == nil || visited[n] {
			return false
		}
		visited[n] = true
		if n == target {
			return true
		}
		for _, ch := range n.Children {
			if walk(ch) {
				return true
			}
		}
		return false
	}
	return walk(root)
}

// smartArtAppendRichParagraphsXML 将节点的SlideParagraph富文本列表序列化为<dgm:t>内部<a:p>序列
// 入参: dst 目标字节缓冲, paras 富文本段落切片
// 返回: []byte 追加后的字节切片
func smartArtAppendRichParagraphsXML(dst []byte, paras []SlideParagraph) []byte {
	for _, p := range paras {
		dst = append(dst, `<a:p>`...)
		hasPPr := p.Align != "" || p.Level > 0 || p.RTL || p.IndentLeft != 0 || p.IndentRight != 0 || p.FirstLine != 0 || p.DefaultTabSize > 0 || p.LineSpacing > 0 || p.LineSpacingPt > 0 || p.SpaceBefore > 0 || p.SpaceAfter > 0 || p.Bullet != "" || p.BulletAutoType != "" || p.BulletNone || len(p.TabStops) > 0
		if hasPPr {
			dst = append(dst, `<a:pPr`...)
			if p.IndentLeft != 0 {
				dst = append(dst, ` marL="`...)
				dst = strconv.AppendInt(dst, ptToEMU(p.IndentLeft), 10)
				dst = append(dst, '"')
			}
			if p.IndentRight != 0 {
				dst = append(dst, ` marR="`...)
				dst = strconv.AppendInt(dst, ptToEMU(p.IndentRight), 10)
				dst = append(dst, '"')
			}
			if p.Level > 0 {
				dst = append(dst, ` lvl="`...)
				dst = strconv.AppendInt(dst, int64(p.Level), 10)
				dst = append(dst, '"')
			}
			if p.FirstLine != 0 {
				dst = append(dst, ` indent="`...)
				dst = strconv.AppendInt(dst, ptToEMU(p.FirstLine), 10)
				dst = append(dst, '"')
			}
			if p.Align != "" {
				al := p.Align
				switch strings.ToLower(al) {
				case "left":
					al = "l"
				case "center", "ctr":
					al = "ctr"
				case "right":
					al = "r"
				case "justify", "just":
					al = "just"
				}
				dst = append(dst, ` algn="`...)
				dst = appendXMLEscaped(dst, al)
				dst = append(dst, '"')
			}
			if p.DefaultTabSize > 0 {
				dst = append(dst, ` defTabSz="`...)
				dst = strconv.AppendInt(dst, ptToEMU(p.DefaultTabSize), 10)
				dst = append(dst, '"')
			}
			if p.RTL {
				dst = append(dst, ` rtl="1"`...)
			}
			dst = append(dst, '>')
			if p.LineSpacingPt > 0 {
				dst = append(dst, `<a:lnSpc><a:spcPts val="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(p.LineSpacingPt*100)), 10)
				dst = append(dst, `"/></a:lnSpc>`...)
			} else if p.LineSpacing > 0 {
				dst = append(dst, `<a:lnSpc><a:spcPct val="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(p.LineSpacing*100000)), 10)
				dst = append(dst, `"/></a:lnSpc>`...)
			}
			if p.SpaceBefore > 0 {
				dst = append(dst, `<a:spcBef><a:spcPts val="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(p.SpaceBefore*100)), 10)
				dst = append(dst, `"/></a:spcBef>`...)
			}
			if p.SpaceAfter > 0 {
				dst = append(dst, `<a:spcAft><a:spcPts val="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(p.SpaceAfter*100)), 10)
				dst = append(dst, `"/></a:spcAft>`...)
			}
			if p.BulletColor != nil && p.BulletColor.A > 0 {
				dst = append(dst, `<a:buClr><a:srgbClr val="`...)
				dst = append(dst, formatHexRGB(*p.BulletColor)...)
				dst = append(dst, `"/></a:buClr>`...)
			}
			if p.BulletSizePt > 0 {
				dst = append(dst, `<a:buSzPts val="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(p.BulletSizePt*100)), 10)
				dst = append(dst, `"/>`...)
			} else if p.BulletSizePct > 0 {
				dst = append(dst, `<a:buSzPct val="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(p.BulletSizePct*100000)), 10)
				dst = append(dst, `"/>`...)
			}
			if p.BulletFont != "" {
				dst = append(dst, `<a:buFont typeface="`...)
				dst = appendXMLEscaped(dst, p.BulletFont)
				dst = append(dst, `"/>`...)
			}
			if p.BulletNone {
				dst = append(dst, `<a:buNone/>`...)
			} else if p.BulletAutoType != "" {
				dst = append(dst, `<a:buAutoNum type="`...)
				dst = appendXMLEscaped(dst, p.BulletAutoType)
				if p.BulletStartAt > 1 {
					dst = append(dst, `" startAt="`...)
					dst = strconv.AppendInt(dst, int64(p.BulletStartAt), 10)
				}
				dst = append(dst, `"/>`...)
			} else if p.Bullet != "" {
				dst = append(dst, `<a:buChar char="`...)
				dst = appendXMLEscaped(dst, p.Bullet)
				dst = append(dst, `"/>`...)
			}
			if len(p.TabStops) > 0 {
				dst = append(dst, `<a:tabLst>`...)
				for _, ts := range p.TabStops {
					dst = append(dst, `<a:tab pos="`...)
					dst = strconv.AppendInt(dst, ptToEMU(ts.Pos), 10)
					if ts.Align != "" {
						dst = append(dst, `" algn="`...)
						dst = appendXMLEscaped(dst, ts.Align)
					}
					dst = append(dst, `"/>`...)
				}
				dst = append(dst, `</a:tabLst>`...)
			}
			dst = append(dst, `</a:pPr>`...)
		}
		if len(p.Runs) == 0 {
			dst = append(dst, `<a:endParaRPr lang="zh-CN"/></a:p>`...)
			continue
		}
		for _, r := range p.Runs {
			if r.Text == "\n" {
				dst = append(dst, `<a:br/>`...)
				continue
			}
			if r.Text == "\t" {
				dst = append(dst, `<a:tab/>`...)
				continue
			}
			dst = append(dst, `<a:r><a:rPr lang="`...)
			lang := r.Lang
			if lang == "" {
				lang = "zh-CN"
			}
			dst = appendXMLEscaped(dst, lang)
			dst = append(dst, '"')
			if r.FontSize > 0 {
				dst = append(dst, ` sz="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(r.FontSize*100)), 10)
				dst = append(dst, '"')
			}
			if r.Bold {
				dst = append(dst, ` b="1"`...)
			}
			if r.Italic {
				dst = append(dst, ` i="1"`...)
			}
			if r.Underline {
				uStyle := r.UnderlineStyle
				if uStyle == "" {
					uStyle = "sng"
				}
				dst = append(dst, ` u="`...)
				dst = appendXMLEscaped(dst, uStyle)
				dst = append(dst, '"')
			}
			if r.DoubleStrike {
				dst = append(dst, ` strike="dblStrike"`...)
			} else if r.Strikeout {
				dst = append(dst, ` strike="sngStrike"`...)
			}
			if r.Baseline != 0 {
				dst = append(dst, ` baseline="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(r.Baseline*1000)), 10)
				dst = append(dst, '"')
			}
			if r.CharSpacing != 0 {
				dst = append(dst, ` spc="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(r.CharSpacing*100)), 10)
				dst = append(dst, '"')
			}
			if r.Cap != "" {
				dst = append(dst, ` cap="`...)
				dst = appendXMLEscaped(dst, r.Cap)
				dst = append(dst, '"')
			}
			dst = append(dst, '>')
			if r.Color.A > 0 {
				dst = append(dst, `<a:solidFill><a:srgbClr val="`...)
				dst = append(dst, formatHexRGB(r.Color)...)
				dst = append(dst, `"/></a:solidFill>`...)
			}
			if r.Highlight != nil && r.Highlight.A > 0 {
				dst = append(dst, `<a:highlight><a:srgbClr val="`...)
				dst = append(dst, formatHexRGB(*r.Highlight)...)
				dst = append(dst, `"/></a:highlight>`...)
			}
			if r.FontFamily != "" {
				dst = append(dst, `<a:latin typeface="`...)
				dst = appendXMLEscaped(dst, r.FontFamily)
				dst = append(dst, `"/>`...)
			}
			if r.FontEastAsia != "" {
				dst = append(dst, `<a:ea typeface="`...)
				dst = appendXMLEscaped(dst, r.FontEastAsia)
				dst = append(dst, `"/>`...)
			}
			if r.FontCS != "" {
				dst = append(dst, `<a:cs typeface="`...)
				dst = appendXMLEscaped(dst, r.FontCS)
				dst = append(dst, `"/>`...)
			}
			dst = append(dst, `</a:rPr><a:t>`...)
			dst = appendXMLEscaped(dst, r.Text)
			dst = append(dst, `</a:t></a:r>`...)
		}
		dst = append(dst, `</a:p>`...)
	}
	return dst
}

// smartArtCollectDataRelIDs 扫描DataXML中全部已占用的关系ID集合并返回严格大于已有编号的可用起始rId序号
// 入参: dataXML 数据部件XML字节
// 返回: map[string]bool 已占用的关系ID集合, int 安全的下一个rId起始序号
func smartArtCollectDataRelIDs(dataXML []byte) (map[string]bool, int) {
	nextRID := 1
	if len(dataXML) == 0 {
		return nil, nextRID
	}
	var used map[string]bool
	record := func(rid string) {
		rid = strings.TrimSpace(rid)
		if rid == "" {
			return
		}
		if used == nil {
			used = make(map[string]bool)
		}
		used[rid] = true
		if strings.HasPrefix(rid, "rId") {
			if n, err := strconv.Atoi(rid[3:]); err == nil && n >= nextRID {
				nextRID = n + 1
			}
		}
	}
	sc := newXMLScanner(dataXML)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		for _, attrName := range []string{"relId", "embed", "link", "id", "blip"} {
			if v, ok := sc.attrString(attrName); ok && v != "" {
				if attrName == "relId" || strings.HasPrefix(v, "rId") {
					record(v)
				}
			}
		}
	}
	return used, nextRID
}

// smartArtBuildDrawingXMLFromScene 将布局引擎生成的场景图元序列化为绑定modelId的标准<dsp:drawing>XML部件
// 入参: elems 布局引擎生成的场景图元切片, bounds 目标画布矩形, parts 目标SmartArtParts, imgRIDByHash 图片摘要到关系ID映射, nextRID 下一个可用关系编号指针, elemModelIDs 场景图元索引到逻辑节点modelId映射, presByNode 逻辑节点ID到演示节点modelId映射
// 返回: []byte 序列化后的dsp:drawing XML字节切片
func smartArtBuildDrawingXMLFromScene(elems []SceneElement, bounds gfxgo.Rect, parts *SmartArtParts, imgRIDByHash map[[32]byte]string, nextRID *int, elemModelIDs map[int]string, presByNode map[string]string) []byte {
	var reservedRIDs map[string]bool
	if parts != nil && len(parts.DataXML) > 0 {
		var minRID int
		reservedRIDs, minRID = smartArtCollectDataRelIDs(parts.DataXML)
		if nextRID != nil && *nextRID < minRID {
			*nextRID = minRID
		}
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="`...)
	buf = strconv.AppendInt(buf, ptToEMU(math.Max(bounds.Width(), 1)), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, ptToEMU(math.Max(bounds.Height(), 1)), 10)
	buf = append(buf, `"/><a:chOff x="0" y="0"/><a:chExt cx="`...)
	buf = strconv.AppendInt(buf, ptToEMU(math.Max(bounds.Width(), 1)), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, ptToEMU(math.Max(bounds.Height(), 1)), 10)
	buf = append(buf, `"/></a:xfrm></dsp:grpSpPr>`...)
	shapeID := 2
	resolveModelID := func(elemIdx int, fallbackPrefix string) string {
		if elemModelIDs != nil {
			if nid := elemModelIDs[elemIdx]; nid != "" {
				if pid := presByNode[nid]; pid != "" {
					return pid
				}
				return nid
			}
		}
		return fmt.Sprintf("{%s-%d}", fallbackPrefix, shapeID)
	}
	appendColor := func(c gfxgo.Color) {
		buf = append(buf, `<a:srgbClr val="`...)
		buf = append(buf, formatHexRGB(c)...)
		if c.A < 0.999 {
			buf = append(buf, `"><a:alpha val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(clamp01(float64(c.A))*100000.0)), 10)
			buf = append(buf, `"/></a:srgbClr>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
	}
	for elemIdx, el := range elems {
		switch el.Kind {
		case SceneElementPath:
			if el.Path == nil || el.Path.Path.Empty() {
				continue
			}
			p := el.Path.Path
			if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
				p = p.Transform(el.Path.Matrix)
			}
			rb := p.Bounds()
			if rb.Width() <= 0.05 && rb.Height() <= 0.05 {
				continue
			}
			wEMU := ptToEMU(math.Max(rb.Width(), 0.5))
			hEMU := ptToEMU(math.Max(rb.Height(), 0.5))
			mid := resolveModelID(elemIdx, "SA-SP")
			buf = append(buf, `<dsp:sp modelId="`...)
			buf = appendXMLEscaped(buf, mid)
			buf = append(buf, `"><dsp:nvSpPr><dsp:cNvPr id="`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `" name="Shape `...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="`...)
			buf = strconv.AppendInt(buf, ptToEMU(rb.Min.X-bounds.Min.X), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, ptToEMU(rb.Min.Y-bounds.Min.Y), 10)
			buf = append(buf, `"/><a:ext cx="`...)
			buf = strconv.AppendInt(buf, wEMU, 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, hEMU, 10)
			buf = append(buf, `"/></a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="`...)
			buf = strconv.AppendInt(buf, wEMU, 10)
			buf = append(buf, `" h="`...)
			buf = strconv.AppendInt(buf, hEMU, 10)
			buf = append(buf, `">`...)
			ptX := func(x float64) int64 { return ptToEMU(x - rb.Min.X) }
			ptY := func(y float64) int64 { return ptToEMU(y - rb.Min.Y) }
			emitCubic := func(c1, c2, end gfxgo.Point) {
				buf = append(buf, `<a:cubicBezTo><a:pt x="`...)
				buf = strconv.AppendInt(buf, ptX(c1.X), 10)
				buf = append(buf, `" y="`...)
				buf = strconv.AppendInt(buf, ptY(c1.Y), 10)
				buf = append(buf, `"/><a:pt x="`...)
				buf = strconv.AppendInt(buf, ptX(c2.X), 10)
				buf = append(buf, `" y="`...)
				buf = strconv.AppendInt(buf, ptY(c2.Y), 10)
				buf = append(buf, `"/><a:pt x="`...)
				buf = strconv.AppendInt(buf, ptX(end.X), 10)
				buf = append(buf, `" y="`...)
				buf = strconv.AppendInt(buf, ptY(end.Y), 10)
				buf = append(buf, `"/></a:cubicBezTo>`...)
			}
			var cur, subStart gfxgo.Point
			for seg := range p.Segments() {
				switch seg.Verb {
				case gfxgo.VerbMove:
					buf = append(buf, `<a:moveTo><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P0.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P0.Y), 10)
					buf = append(buf, `"/></a:moveTo>`...)
					cur = seg.P0
					subStart = seg.P0
				case gfxgo.VerbLine:
					buf = append(buf, `<a:lnTo><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P0.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P0.Y), 10)
					buf = append(buf, `"/></a:lnTo>`...)
					cur = seg.P0
				case gfxgo.VerbQuad:
					buf = append(buf, `<a:quadBezTo><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P0.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P0.Y), 10)
					buf = append(buf, `"/><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P1.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P1.Y), 10)
					buf = append(buf, `"/></a:quadBezTo>`...)
					cur = seg.P1
				case gfxgo.VerbCubic:
					emitCubic(seg.P0, seg.P1, seg.P2)
					cur = seg.P2
				case gfxgo.VerbConic:
					if !isFiniteFloat(seg.Weight) || seg.Weight <= 0 {
						buf = append(buf, `<a:lnTo><a:pt x="`...)
						buf = strconv.AppendInt(buf, ptX(seg.P1.X), 10)
						buf = append(buf, `" y="`...)
						buf = strconv.AppendInt(buf, ptY(seg.P1.Y), 10)
						buf = append(buf, `"/></a:lnTo>`...)
					} else {
						gfxgo.ConicToCubics(cur, seg.P0, seg.P1, seg.Weight, 0.05, emitCubic)
					}
					cur = seg.P1
				case gfxgo.VerbClose:
					buf = append(buf, `<a:close/>`...)
					cur = subStart
				}
			}
			buf = append(buf, `</a:path></a:pathLst></a:custGeom>`...)
			if el.Path.Fill.Kind == ScenePaintSolid {
				fc := el.Path.Fill.Color
				if el.Path.Opacity > 0 && el.Path.Opacity < 1 {
					fc.A = float32(float64(fc.A) * el.Path.Opacity)
				}
				buf = append(buf, `<a:solidFill>`...)
				appendColor(fc)
				buf = append(buf, `</a:solidFill>`...)
			} else if el.Path.Fill.Kind == ScenePaintLinear && len(el.Path.Fill.Stops) > 0 {
				buf = pptxAppendPaintXML(buf, &el.Path.Fill, rb)
			} else if el.Path.Fill.Kind == ScenePaintNone {
				buf = append(buf, `<a:noFill/>`...)
			}
			if el.Path.Stroke != nil && el.Path.Stroke.Paint.Kind == ScenePaintSolid {
				buf = append(buf, `<a:ln w="`...)
				buf = strconv.AppendInt(buf, ptToEMU(math.Max(el.Path.Stroke.Width, 0.25)), 10)
				buf = append(buf, `"><a:solidFill>`...)
				appendColor(el.Path.Stroke.Paint.Color)
				buf = append(buf, `</a:solidFill></a:ln>`...)
			} else {
				buf = append(buf, `<a:ln><a:noFill/></a:ln>`...)
			}
			buf = append(buf, `</dsp:spPr></dsp:sp>`...)
			shapeID++
		case SceneElementImage:
			if el.Image == nil || len(el.Image.Data) == 0 || el.Image.Bounds.Width() <= 0 || el.Image.Bounds.Height() <= 0 {
				continue
			}
			sum := sha256.Sum256(el.Image.Data)
			rid := imgRIDByHash[sum]
			if rid == "" {
				if parts.Images == nil {
					parts.Images = make(map[string][]byte)
				}
				if parts.ImageRels == nil {
					parts.ImageRels = make(map[string]string)
				}
				for {
					cand := "rId" + strconv.Itoa(*nextRID)
					*nextRID++
					if parts.ImageRels[cand] == "" && !reservedRIDs[cand] {
						rid = cand
						break
					}
				}
				ext, _ := smartArtMediaContentType(el.Image.Format, el.Image.Data)
				imgNum := *nextRID - 1
				imgKey := "image" + strconv.Itoa(imgNum) + "." + ext
				for parts.Images[imgKey] != nil {
					imgNum++
					imgKey = "image" + strconv.Itoa(imgNum) + "." + ext
				}
				parts.Images[imgKey] = bytes.Clone(el.Image.Data)
				parts.ImageRels[rid] = imgKey
				imgRIDByHash[sum] = rid
			}
			rb := el.Image.Bounds
			imgRot := 0.0
			if !el.Image.Matrix.IsZero() && !el.Image.Matrix.IsIdentity() {
				m := el.Image.Matrix
				rotDeg := math.Atan2(m[3], m[0]) * 180.0 / math.Pi
				if math.Abs(rotDeg) > 0.1 {
					sx := math.Hypot(m[0], m[3])
					sy := math.Hypot(m[1], m[4])
					wc := m.TransformPoint(rb.Center())
					nw := rb.Width() * sx
					nh := rb.Height() * sy
					rb = gfxgo.RectXYWH(wc.X-nw*0.5, wc.Y-nh*0.5, nw, nh)
					imgRot = rotDeg
				} else {
					rb = rb.Transform(m)
				}
			}
			if rb.Width() <= 0 || rb.Height() <= 0 {
				continue
			}
			mid := resolveModelID(elemIdx, "SA-IMG")
			buf = append(buf, `<dsp:sp modelId="`...)
			buf = appendXMLEscaped(buf, mid)
			buf = append(buf, `"><dsp:nvSpPr><dsp:cNvPr id="`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `" name="Image `...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm`...)
			if math.Abs(imgRot) > 0.1 {
				buf = append(buf, ` rot="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(imgRot*60000.0)), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, `><a:off x="`...)
			buf = strconv.AppendInt(buf, ptToEMU(rb.Min.X-bounds.Min.X), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, ptToEMU(rb.Min.Y-bounds.Min.Y), 10)
			buf = append(buf, `"/><a:ext cx="`...)
			buf = strconv.AppendInt(buf, ptToEMU(rb.Width()), 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, ptToEMU(rb.Height()), 10)
			buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="`...)
			buf = appendXMLEscaped(buf, rid)
			buf = append(buf, `"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dsp:spPr></dsp:sp>`...)
			shapeID++
		case SceneElementText:
			if el.Text == nil || strings.TrimSpace(el.Text.Text) == "" {
				continue
			}
			tx := el.Text
			fs := tx.FontSize
			if fs <= 0 {
				fs = smartArtDefaultFontPt
			}
			vertAttr := strings.TrimSpace(tx.VerticalMode)
			if strings.EqualFold(vertAttr, "horz") {
				vertAttr = ""
			} else if vertAttr == "" && tx.Vertical {
				vertAttr = "eaVert"
			}
			isStackVert := vertAttr != "" && isVerticalStackMode(vertAttr)
			isRTLStackVert := vertAttr == "eaVert" || vertAttr == "wordArtVert" || vertAttr == "wordArtVertRtl"
			var tw, th float64
			if isStackVert {
				lines := strings.Split(tx.Text, "\n")
				colCount := len(lines)
				maxRunes := 1
				for _, ln := range lines {
					if rc := utf8.RuneCountInString(ln); rc > maxRunes {
						maxRunes = rc
					}
				}
				tw = math.Max(fs*smartArtLineHeightRatio*float64(colCount), fs*1.35)
				th = math.Max(tx.Height+4, fs*float64(maxRunes)*1.15+4)
			} else if vertAttr != "" {
				tw = math.Max(tx.Width+4, fs*1.35)
				th = math.Max(tx.Height+4, fs*float64(utf8.RuneCountInString(tx.Text))*1.15+4)
			} else {
				tw = math.Max(tx.Width+4, fs*float64(utf8.RuneCountInString(tx.Text))*0.7+4)
				th = math.Max(tx.Height, fs*1.35)
			}
			tb := gfxgo.RectXYWH(tx.X, tx.Y, tw, th)
			txRot := 0.0
			if !tx.Matrix.IsZero() && !tx.Matrix.IsIdentity() {
				m := tx.Matrix
				rotDeg := math.Atan2(m[3], m[0]) * 180.0 / math.Pi
				if math.Abs(rotDeg) > 0.1 {
					sx := math.Hypot(m[0], m[3])
					sy := math.Hypot(m[1], m[4])
					wc := m.TransformPoint(tb.Center())
					nw := tb.Width() * sx
					nh := tb.Height() * sy
					tb = gfxgo.RectXYWH(wc.X-nw*0.5, wc.Y-nh*0.5, nw, nh)
					txRot = rotDeg
				} else {
					tb = tb.Transform(m)
				}
			}
			mid := resolveModelID(elemIdx, "SA-TX")
			buf = append(buf, `<dsp:sp modelId="`...)
			buf = appendXMLEscaped(buf, mid)
			buf = append(buf, `"><dsp:nvSpPr><dsp:cNvPr id="`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `" name="Text `...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `"/><dsp:cNvSpPr txBox="1"/></dsp:nvSpPr><dsp:spPr><a:xfrm`...)
			if math.Abs(txRot) > 0.1 {
				buf = append(buf, ` rot="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(txRot*60000.0)), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, `><a:off x="`...)
			buf = strconv.AppendInt(buf, ptToEMU(tb.Min.X-bounds.Min.X), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, ptToEMU(tb.Min.Y-bounds.Min.Y), 10)
			buf = append(buf, `"/><a:ext cx="`...)
			buf = strconv.AppendInt(buf, ptToEMU(math.Max(tb.Width(), 1)), 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, ptToEMU(math.Max(tb.Height(), 1)), 10)
			anchorAttr := "t"
			if isRTLStackVert {
				anchorAttr = "b"
			}
			buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></dsp:spPr><dsp:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" wrap="none" anchor="`...)
			buf = append(buf, anchorAttr...)
			buf = append(buf, '"')
			if vertAttr != "" {
				buf = append(buf, ` vert="`...)
				buf = appendXMLEscaped(buf, vertAttr)
				buf = append(buf, '"')
			}
			buf = append(buf, `/><a:lstStyle/><a:p>`...)
			if isStackVert {
				buf = append(buf, `<a:pPr algn="l"/>`...)
			}
			buf = append(buf, `<a:r><a:rPr lang="zh-CN" sz="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(fs*100.0)), 10)
			buf = append(buf, '"')
			if tx.Bold {
				buf = append(buf, ` b="1"`...)
			}
			if tx.Italic {
				buf = append(buf, ` i="1"`...)
			}
			if tx.Underline {
				buf = append(buf, ` u="sng"`...)
			}
			if tx.Strikeout {
				buf = append(buf, ` strike="sngStrike"`...)
			}
			buf = append(buf, `><a:solidFill>`...)
			appendColor(tx.Color)
			buf = append(buf, `</a:solidFill>`...)
			if tx.FontFamily != "" {
				buf = append(buf, `<a:latin typeface="`...)
				buf = appendXMLEscaped(buf, tx.FontFamily)
				buf = append(buf, `"/><a:ea typeface="`...)
				buf = appendXMLEscaped(buf, tx.FontFamily)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</a:rPr><a:t>`...)
			buf = appendXMLEscaped(buf, tx.Text)
			buf = append(buf, `</a:t></a:r></a:p></dsp:txBody></dsp:sp>`...)
			shapeID++
		}
	}
	return append(buf, `</dsp:spTree></dsp:drawing>`...)
}

// parseSmartArtLayoutDef 完整解析diagrams/layoutN.xml中的<dgm:layoutDef>嵌套布局树、控制流、约束方程与溢出规则
// 入参: layoutXML 布局定义XML字节
// 返回: *dgmLayoutDef 解析出的布局定义树，无效或缺少layoutNode时返回nil
func parseSmartArtLayoutDef(layoutXML []byte) *dgmLayoutDef {
	if len(layoutXML) == 0 {
		return nil
	}
	processed, err := preprocessMCEXML(layoutXML)
	if err != nil {
		return nil
	}
	return parseSmartArtLayoutDefPreprocessed(processed)
}

// parseSmartArtLayoutDefPreprocessed 解析已完成MCE预处理的diagrams/layoutN.xml布局定义树
// 入参: layoutXML 已预处理的布局定义XML字节
// 返回: *dgmLayoutDef 解析出的布局定义树，无效或缺少layoutNode时返回nil
func parseSmartArtLayoutDefPreprocessed(layoutXML []byte) *dgmLayoutDef {
	return parseSmartArtLayoutDefPreprocessedWithLimits(layoutXML, nil)
}

// parseSmartArtLayoutDefPreprocessedWithLimits 按给定SmartArt限额解析已完成MCE预处理的diagrams/layoutN.xml布局定义树
// 入参: layoutXML 已预处理的布局定义XML字节, lim SmartArt限额控制对象
// 返回: *dgmLayoutDef 解析出的布局定义树，无效或缺少layoutNode时返回nil
func parseSmartArtLayoutDefPreprocessedWithLimits(layoutXML []byte, lim *smartArtLimits) *dgmLayoutDef {
	if len(layoutXML) == 0 {
		return nil
	}
	sc := newXMLScanner(layoutXML)
	var def *dgmLayoutDef
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("layoutDef") {
			def = &dgmLayoutDef{uniqueID: sc.attrValue("uniqueId")}
			if sc.kind != xmlStart {
				return def
			}
			depth := 1
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if depth == 1 {
						switch string(sc.local) {
						case "title":
							if v := sc.attrValue("val"); v != "" && def.title == "" {
								def.title = v
							}
						case "layoutNode":
							if def.root == nil {
								def.root = scanDGMLayoutNodeWithLimits(sc, 0, lim)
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
			dgmIndexNamedForEachWithLimits(def, lim)
			return def
		}
	}
	return nil
}

// dgmIndexNamedForEachWithLimits 按给定限额递归索引layoutDef内全部具名forEach节点以支持<dgm:forEach ref="..."/>复用与递归
// 入参: def 布局定义树指针, lim SmartArt限额控制对象
func dgmIndexNamedForEachWithLimits(def *dgmLayoutDef, lim *smartArtLimits) {
	if def == nil || def.root == nil {
		return
	}
	def.forEachByName = make(map[string]*dgmForEach)
	var walkItems func(items []dgmLayoutItem, depth int)
	walkItems = func(items []dgmLayoutItem, depth int) {
		if smartArtLimitsDepthExceeded(lim, depth) {
			return
		}
		for _, it := range items {
			switch it.kind {
			case "layoutNode":
				if it.node != nil {
					walkItems(it.node.items, depth+1)
				}
			case "forEach":
				if it.forEach != nil {
					if it.forEach.name != "" && len(it.forEach.items) > 0 {
						def.forEachByName[it.forEach.name] = it.forEach
					}
					walkItems(it.forEach.items, depth+1)
				}
			case "choose":
				if it.choose != nil {
					for _, br := range it.choose.ifs {
						if br != nil {
							walkItems(br.items, depth+1)
						}
					}
					if it.choose.elseBr != nil {
						walkItems(it.choose.elseBr.items, depth+1)
					}
				}
			}
		}
	}
	walkItems(def.root.items, 0)
}

// scanDGMLayoutNodeWithLimits 按给定限额递归解析<dgm:layoutNode>的算法、参数、形状、变量、呈现绑定、约束、规则与有序子项
// 入参: sc XML流式扫描器, nestDepth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: *dgmLayoutNode 解析出的布局树节点
func scanDGMLayoutNodeWithLimits(sc *xmlScanner, nestDepth int, lim *smartArtLimits) *dgmLayoutNode {
	if smartArtLimitsDepthExceeded(lim, nestDepth) {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil
	}
	nd := &dgmLayoutNode{
		name:     sc.attrValue("name"),
		styleLbl: sc.attrValue("styleLbl"),
		chOrder:  sc.attrValue("chOrder"),
	}
	if sc.kind != xmlStart {
		return nd
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "alg":
					nd.algType = strings.TrimSpace(sc.attrValue("type"))
					if sc.kind == xmlStart {
						aDepth := 1
						for aDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if aDepth == 1 && sc.isLocal("param") {
									pt := strings.TrimSpace(sc.attrValue("type"))
									pv := strings.TrimSpace(sc.attrValue("val"))
									if pt != "" {
										if nd.algParams == nil {
											nd.algParams = make(map[string]string)
										}
										nd.algParams[strings.ToLower(pt)] = pv
									}
								}
								if sc.kind == xmlStart {
									aDepth++
								}
							case xmlEnd:
								aDepth--
							}
						}
						continue
					}
				case "shape":
					nd.shapeType = strings.TrimSpace(sc.attrValue("type"))
					if hg, ok := sc.attrString("hideGeom"); ok {
						nd.shapeHide = parseXMLBoolAttr(hg)
					}
					if bp, ok := sc.attrString("blipPhldr"); ok {
						nd.shapeBlipPhldr = parseXMLBoolAttr(bp)
					}
					if rot, ok := parseFloatBytes(attrOrEmpty(sc, "rot")); ok && !math.IsNaN(rot) && !math.IsInf(rot, 0) {
						nd.shapeRot = rot
					}
					if sc.kind == xmlStart {
						sDepth := 1
						for sDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("adj") {
									idx := strings.TrimSpace(sc.attrValue("idx"))
									if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && !math.IsNaN(v) && !math.IsInf(v, 0) && idx != "" {
										if nd.shapeAdjs == nil {
											nd.shapeAdjs = make(map[string]float64)
										}
										nd.shapeAdjs["adj"+idx] = v * 100000.0
										if idx == "1" {
											nd.shapeAdjs["adj"] = v * 100000.0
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
						continue
					}
				case "varLst":
					if sc.kind == xmlStart {
						vDepth := 1
						for vDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if vDepth == 1 {
									if nd.vars == nil {
										nd.vars = make(map[string]string)
									}
									nd.vars[strings.ToLower(string(sc.local))] = strings.TrimSpace(sc.attrValue("val"))
								}
								if sc.kind == xmlStart {
									vDepth++
								}
							case xmlEnd:
								vDepth--
							}
						}
						continue
					}
				case "presOf":
					nd.presOf = &dgmPresOf{
						axis:   strings.TrimSpace(sc.attrValue("axis")),
						ptType: strings.TrimSpace(sc.attrValue("ptType")),
						st:     strings.TrimSpace(sc.attrValue("st")),
						cnt:    strings.TrimSpace(sc.attrValue("cnt")),
						step:   strings.TrimSpace(sc.attrValue("step")),
					}
					if sc.kind == xmlStart {
						sc.skipElement()
						continue
					}
				case "constrLst":
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("constr") {
									c := dgmConstr{
										cType:      strings.TrimSpace(sc.attrValue("type")),
										cFor:       strings.TrimSpace(sc.attrValue("for")),
										forName:    strings.TrimSpace(sc.attrValue("forName")),
										ptType:     strings.TrimSpace(sc.attrValue("ptType")),
										refType:    strings.TrimSpace(sc.attrValue("refType")),
										refFor:     strings.TrimSpace(sc.attrValue("refFor")),
										refForName: strings.TrimSpace(sc.attrValue("refForName")),
										refPtType:  strings.TrimSpace(sc.attrValue("refPtType")),
										op:         strings.TrimSpace(sc.attrValue("op")),
										fact:       1.0,
									}
									if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
										c.hasVal = true
										c.val = v
									}
									if f, ok := parseFloatBytes(attrOrEmpty(sc, "fact")); ok && !math.IsNaN(f) && !math.IsInf(f, 0) {
										c.hasFact = true
										c.fact = f
									}
									if c.cType != "" {
										nd.constrs = append(nd.constrs, c)
									}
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
				case "ruleLst":
					if sc.kind == xmlStart {
						rDepth := 1
						for rDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if rDepth == 1 && sc.isLocal("rule") {
									rl := dgmRule{
										rType:   strings.TrimSpace(sc.attrValue("type")),
										rFor:    strings.TrimSpace(sc.attrValue("for")),
										forName: strings.TrimSpace(sc.attrValue("forName")),
										ptType:  strings.TrimSpace(sc.attrValue("ptType")),
										fact:    1.0,
									}
									if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
										rl.hasVal = true
										rl.val = v
									}
									if f, ok := parseFloatBytes(attrOrEmpty(sc, "fact")); ok && !math.IsNaN(f) && !math.IsInf(f, 0) {
										rl.hasFact = true
										rl.fact = f
									}
									if mv, ok := parseFloatBytes(attrOrEmpty(sc, "max")); ok && !math.IsNaN(mv) && !math.IsInf(mv, 0) {
										rl.hasMax = true
										rl.maxVal = mv
									}
									if rl.rType != "" {
										nd.rules = append(nd.rules, rl)
									}
								}
								if sc.kind == xmlStart {
									rDepth++
								}
							case xmlEnd:
								rDepth--
							}
						}
						continue
					}
				case "layoutNode":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMLayoutNodeWithLimits(sc, nestDepth+1, lim); ch != nil {
						nd.items = append(nd.items, dgmLayoutItem{kind: "layoutNode", node: ch})
					}
					continue
				case "forEach":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMForEachWithLimits(sc, nestDepth+1, lim); ch != nil {
						nd.items = append(nd.items, dgmLayoutItem{kind: "forEach", forEach: ch})
					}
					continue
				case "choose":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMChooseWithLimits(sc, nestDepth+1, lim); ch != nil {
						nd.items = append(nd.items, dgmLayoutItem{kind: "choose", choose: ch})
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
	return nd
}

// scanDGMForEachWithLimits 按给定限额解析<dgm:forEach>轴遍历属性及其内部有序子指令
// 入参: sc XML流式扫描器, nestDepth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: *dgmForEach 解析出的遍历指令
func scanDGMForEachWithLimits(sc *xmlScanner, nestDepth int, lim *smartArtLimits) *dgmForEach {
	if smartArtLimitsDepthExceeded(lim, nestDepth) {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil
	}
	fe := &dgmForEach{
		name:          sc.attrValue("name"),
		ref:           strings.TrimSpace(sc.attrValue("ref")),
		axis:          strings.TrimSpace(sc.attrValue("axis")),
		ptType:        strings.TrimSpace(sc.attrValue("ptType")),
		st:            strings.TrimSpace(sc.attrValue("st")),
		cnt:           strings.TrimSpace(sc.attrValue("cnt")),
		step:          strings.TrimSpace(sc.attrValue("step")),
		hideLastTrans: strings.TrimSpace(sc.attrValue("hideLastTrans")),
	}
	if sc.kind != xmlStart {
		return fe
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "layoutNode":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMLayoutNodeWithLimits(sc, nestDepth+1, lim); ch != nil {
						fe.items = append(fe.items, dgmLayoutItem{kind: "layoutNode", node: ch})
					}
					continue
				case "forEach":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMForEachWithLimits(sc, nestDepth+1, lim); ch != nil {
						fe.items = append(fe.items, dgmLayoutItem{kind: "forEach", forEach: ch})
					}
					continue
				case "choose":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMChooseWithLimits(sc, nestDepth+1, lim); ch != nil {
						fe.items = append(fe.items, dgmLayoutItem{kind: "choose", choose: ch})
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
	return fe
}

// scanDGMChooseWithLimits 按给定限额解析<dgm:choose>内的全部<dgm:if>与<dgm:else>条件分支
// 入参: sc XML流式扫描器, nestDepth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: *dgmChoose 解析出的条件选择指令
func scanDGMChooseWithLimits(sc *xmlScanner, nestDepth int, lim *smartArtLimits) *dgmChoose {
	if smartArtLimitsDepthExceeded(lim, nestDepth) {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil
	}
	ch := &dgmChoose{name: sc.attrValue("name")}
	if sc.kind != xmlStart {
		return ch
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("if") {
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if br := scanDGMIfBranchWithLimits(sc, nestDepth+1, lim); br != nil {
						ch.ifs = append(ch.ifs, br)
					}
					continue
				}
				if sc.isLocal("else") {
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					ch.elseBr = scanDGMIfBranchWithLimits(sc, nestDepth+1, lim)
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
	return ch
}

// scanDGMIfBranchWithLimits 按给定限额解析单个<dgm:if>条件表达式或<dgm:else>分支及其有序子指令
// 入参: sc XML流式扫描器, nestDepth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: *dgmIfBranch 解析出的分支结构
func scanDGMIfBranchWithLimits(sc *xmlScanner, nestDepth int, lim *smartArtLimits) *dgmIfBranch {
	if smartArtLimitsDepthExceeded(lim, nestDepth) {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil
	}
	br := &dgmIfBranch{
		name:          sc.attrValue("name"),
		funcName:      strings.TrimSpace(sc.attrValue("func")),
		arg:           strings.TrimSpace(sc.attrValue("arg")),
		op:            strings.TrimSpace(sc.attrValue("op")),
		val:           strings.TrimSpace(sc.attrValue("val")),
		axis:          strings.TrimSpace(sc.attrValue("axis")),
		ptType:        strings.TrimSpace(sc.attrValue("ptType")),
		st:            strings.TrimSpace(sc.attrValue("st")),
		cnt:           strings.TrimSpace(sc.attrValue("cnt")),
		step:          strings.TrimSpace(sc.attrValue("step")),
		hideLastTrans: strings.TrimSpace(sc.attrValue("hideLastTrans")),
	}
	if sc.kind != xmlStart {
		return br
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "layoutNode":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMLayoutNodeWithLimits(sc, nestDepth+1, lim); ch != nil {
						br.items = append(br.items, dgmLayoutItem{kind: "layoutNode", node: ch})
					}
					continue
				case "forEach":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMForEachWithLimits(sc, nestDepth+1, lim); ch != nil {
						br.items = append(br.items, dgmLayoutItem{kind: "forEach", forEach: ch})
					}
					continue
				case "choose":
					if smartArtLimitsDepthExceeded(lim, nestDepth+1) {
						if sc.kind == xmlStart {
							sc.skipElement()
						}
						continue
					}
					if ch := scanDGMChooseWithLimits(sc, nestDepth+1, lim); ch != nil {
						br.items = append(br.items, dgmLayoutItem{kind: "choose", choose: ch})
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
	return br
}

// dgmLayoutNodeHasExecutableAlg 判断布局定义树是否包含至少一个可执行布局算法或有效子指令节点
// 入参: nd 布局根节点指针
// 返回: bool 是否可交由通用DiagramML引擎执行
func dgmLayoutNodeHasExecutableAlg(nd *dgmLayoutNode) bool {
	return dgmLayoutNodeHasExecutableAlgWithLimits(nd, nil)
}

// dgmLayoutNodeHasExecutableAlgWithLimits 按给定SmartArt限额判断布局定义树是否包含至少一个可执行布局算法或有效子指令节点
// 入参: nd 布局根节点指针, lim SmartArt限额控制对象
// 返回: bool 是否可交由通用DiagramML引擎执行
func dgmLayoutNodeHasExecutableAlgWithLimits(nd *dgmLayoutNode, lim *smartArtLimits) bool {
	return dgmLayoutNodeHasExecutableAlgDepth(nd, 0, lim)
}

// dgmLayoutNodeHasExecutableAlgDepth 按嵌套深度上限判断布局定义树是否包含可执行布局算法或有效子指令节点
// 入参: nd 布局节点指针, depth 当前嵌套深度, lim SmartArt限额控制对象
// 返回: bool 是否可交由通用DiagramML引擎执行
func dgmLayoutNodeHasExecutableAlgDepth(nd *dgmLayoutNode, depth int, lim *smartArtLimits) bool {
	if nd == nil || smartArtLimitsDepthExceeded(lim, depth) {
		return false
	}
	if nd.algType != "" {
		return true
	}
	for _, it := range nd.items {
		switch it.kind {
		case "layoutNode":
			if dgmLayoutNodeHasExecutableAlgDepth(it.node, depth+1, lim) {
				return true
			}
		case "forEach":
			if it.forEach != nil && (len(it.forEach.items) > 0 || it.forEach.ref != "") {
				return true
			}
		case "choose":
			if it.choose != nil && (len(it.choose.ifs) > 0 || it.choose.elseBr != nil) {
				return true
			}
		}
	}
	return false
}

// dgmMatchPtType 判断逻辑数据节点是否匹配DiagramML ptType过滤器
// 入参: nd 逻辑数据节点指针, filter 单个ptType枚举(all/node/asst/nonAsst/sibTrans/parTrans/doc/pres)
// 返回: bool 是否匹配
func dgmMatchPtType(nd *smartArtDataNode, filter string) bool {
	if nd == nil {
		return false
	}
	f := strings.ToLower(strings.TrimSpace(filter))
	if f == "" || f == "all" {
		return true
	}
	k := strings.ToLower(strings.TrimSpace(nd.kind))
	switch f {
	case "node":
		return k == "node" || k == "asst"
	case "nonasst":
		return k == "node"
	case "asst":
		return k == "asst"
	case "sibtrans":
		return k == "sibtrans"
	case "partrans":
		return k == "partrans"
	case "doc":
		return k == "doc"
	case "pres":
		return k == "pres"
	default:
		return k == f
	}
}

// dgmParseIntList 解析DiagramML空格分隔整数列表属性(st/cnt/step)
// 入参: raw 属性字符串
// 返回: []int 整数切片
func dgmParseIntList(raw string) []int {
	if strings.TrimSpace(raw) == "" {
		return nil
	}
	fields := strings.Fields(raw)
	out := make([]int, 0, len(fields))
	for _, f := range fields {
		if v, err := strconv.Atoi(f); err == nil {
			out = append(out, v)
		}
	}
	return out
}

// dgmSliceAxisResults 按DiagramML 1-based st、cnt、step对轴遍历结果切片
// 入参: list 候选数据节点切片, st 起始位置(1-based), cnt 最大返回个数(0为全部), step 步进值(>=1)
// 返回: []*smartArtDataNode 切片后的节点列表
func dgmSliceAxisResults(list []*smartArtDataNode, st, cnt, step int) []*smartArtDataNode {
	if len(list) == 0 {
		return nil
	}
	if st <= 0 {
		st = 1
	}
	if step <= 0 {
		step = 1
	}
	startIdx := st - 1
	if startIdx >= len(list) {
		return nil
	}
	var out []*smartArtDataNode
	for i := startIdx; i < len(list); {
		out = append(out, list[i])
		if cnt > 0 && len(out) >= cnt {
			break
		}
		if step > len(list)-1-i {
			break
		}
		i += step
	}
	return out
}

// dgmEvalAxis 按ECMA-376 DiagramML规则对当前数据节点求值多步axis、ptType、st、cnt、step与hideLastTrans
// 入参: cur 当前数据节点, docRoot 虚拟文档根节点, axis 轴名称列表, ptType 节点类型过滤列表, stStr 起始偏移列表, cntStr 数量上限列表, stepStr 步长列表, hideLastTrans 是否隐藏末尾转换节点
// 返回: []*smartArtDataNode 求值结果数据节点切片
func dgmEvalAxis(cur, docRoot *smartArtDataNode, axis, ptType, stStr, cntStr, stepStr, hideLastTrans string) []*smartArtDataNode {
	return dgmEvalAxisWithLimits(cur, docRoot, axis, ptType, stStr, cntStr, stepStr, hideLastTrans, nil)
}

// dgmEvalAxisWithLimits 在给定SmartArt限额下执行DiagramML轴求值与切片投影
// 入参: cur 当前数据节点, docRoot 文档根节点, axis 轴表达式, ptType 节点类型过滤, stStr 起始序号列表, cntStr 数量列表, stepStr 步长列表, hideLastTrans 隐藏末过渡标志, lim SmartArt限额控制对象
// 返回: []*smartArtDataNode 匹配的节点切片
func dgmEvalAxisWithLimits(cur, docRoot *smartArtDataNode, axis, ptType, stStr, cntStr, stepStr, hideLastTrans string, lim *smartArtLimits) []*smartArtDataNode {
	if cur == nil {
		return nil
	}
	axes := strings.Fields(axis)
	if len(axes) == 0 {
		axes = []string{"self"}
	}
	if maxSteps := smartArtLimitsAxisSteps(lim); maxSteps > 0 && len(axes) > maxSteps {
		smartArtLimitsAxisStepsExceeded(lim, len(axes), maxSteps)
		axes = axes[:maxSteps]
	}
	maxRes := smartArtLimitsAxisLimit(lim)
	hitLimit := func(n int) bool {
		if maxRes <= 0 || n < maxRes {
			return false
		}
		smartArtLimitsBoxExceeded(lim, n)
		return true
	}
	ptTypes := strings.Fields(ptType)
	sts := dgmParseIntList(stStr)
	cnts := dgmParseIntList(cntStr)
	steps := dgmParseIntList(stepStr)
	hideLastFields := strings.Fields(hideLastTrans)
	curSet := []*smartArtDataNode{cur}
	for si, axRaw := range axes {
		ax := strings.ToLower(strings.TrimSpace(axRaw))
		ptF := "all"
		if si < len(ptTypes) {
			ptF = ptTypes[si]
		} else if len(ptTypes) > 0 {
			ptF = ptTypes[len(ptTypes)-1]
		}
		hideLast := true
		if si < len(hideLastFields) {
			hideLast = parseXMLBoolAttr(hideLastFields[si])
		} else if len(hideLastFields) > 0 {
			hideLast = parseXMLBoolAttr(hideLastFields[len(hideLastFields)-1])
		}
		stVal, cntVal, stepVal := 1, 0, 1
		if si < len(sts) {
			stVal = sts[si]
		}
		if si < len(cnts) {
			cntVal = cnts[si]
		}
		if si < len(steps) {
			stepVal = steps[si]
		}
		var next []*smartArtDataNode
		seenNext := make(map[*smartArtDataNode]struct{})
		for _, nd := range curSet {
			if hitLimit(len(next)) {
				break
			}
			if nd == nil {
				continue
			}
			var stepList []*smartArtDataNode
			switch ax {
			case "none":
			case "self":
				if dgmMatchPtType(nd, ptF) {
					stepList = append(stepList, nd)
				}
			case "root":
				if docRoot != nil && dgmMatchPtType(docRoot, ptF) {
					stepList = append(stepList, docRoot)
				}
			case "par":
				if nd.parent != nil && dgmMatchPtType(nd.parent, ptF) {
					stepList = append(stepList, nd.parent)
				}
			case "ancst", "ancstorself":
				if ax == "ancstorself" && dgmMatchPtType(nd, ptF) {
					stepList = append(stepList, nd)
				}
				seen := map[*smartArtDataNode]bool{nd: true}
				for p := nd.parent; p != nil && !seen[p] && !hitLimit(len(stepList)); p = p.parent {
					seen[p] = true
					if dgmMatchPtType(p, ptF) {
						stepList = append(stepList, p)
					}
				}
			case "ch":
				if strings.EqualFold(ptF, "parTrans") {
					for ci, ch := range nd.children {
						if hitLimit(len(stepList)) {
							break
						}
						stepList = append(stepList, &smartArtDataNode{id: nd.id + ":par:" + strconv.Itoa(ci), kind: "parTrans", parent: nd, ordInSib: ci, transSrc: nd, transDst: ch, children: []*smartArtDataNode{ch}})
					}
				} else if strings.EqualFold(ptF, "sibTrans") {
					limit := len(nd.children)
					if hideLast && limit > 0 {
						limit--
					}
					for ci := 0; ci < limit && !hitLimit(len(stepList)); ci++ {
						var dst *smartArtDataNode
						if ci+1 < len(nd.children) {
							dst = nd.children[ci+1]
						} else if len(nd.children) > 1 {
							dst = nd.children[0]
						}
						stepList = append(stepList, &smartArtDataNode{id: nd.id + ":sib:" + strconv.Itoa(ci), kind: "sibTrans", parent: nd, ordInSib: ci, transSrc: nd.children[ci], transDst: dst})
					}
				} else {
					for _, ch := range nd.children {
						if hitLimit(len(stepList)) {
							break
						}
						if dgmMatchPtType(ch, ptF) {
							stepList = append(stepList, ch)
						}
					}
				}
			case "des", "desorself":
				seen := make(map[*smartArtDataNode]bool)
				var dfs func(x *smartArtDataNode, includeSelf bool)
				dfs = func(x *smartArtDataNode, includeSelf bool) {
					if x == nil || seen[x] || hitLimit(len(stepList)) {
						return
					}
					seen[x] = true
					if includeSelf && dgmMatchPtType(x, ptF) {
						stepList = append(stepList, x)
						if hitLimit(len(stepList)) {
							return
						}
					}
					for _, ch := range x.children {
						if hitLimit(len(stepList)) {
							return
						}
						dfs(ch, true)
					}
				}
				dfs(nd, ax == "desorself")
			case "followsib":
				if nd.parent != nil {
					sibs := nd.parent.children
					pos := -1
					for k, s := range sibs {
						if s == nd {
							pos = k
							break
						}
					}
					if pos >= 0 {
						if strings.EqualFold(ptF, "sibTrans") {
							if pos+1 < len(sibs) {
								stepList = append(stepList, &smartArtDataNode{id: nd.id + ":sibTrans", kind: "sibTrans", parent: nd.parent, ordInSib: pos, transSrc: nd, transDst: sibs[pos+1]})
							} else if !hideLast && len(sibs) > 1 {
								stepList = append(stepList, &smartArtDataNode{id: nd.id + ":sibTransLast", kind: "sibTrans", parent: nd.parent, ordInSib: pos, transSrc: nd, transDst: sibs[0]})
							}
						} else if strings.EqualFold(ptF, "parTrans") {
							stepList = append(stepList, &smartArtDataNode{id: nd.id + ":parTrans", kind: "parTrans", parent: nd.parent, ordInSib: pos, transSrc: nd.parent, transDst: nd})
						} else {
							for k := pos + 1; k < len(sibs) && !hitLimit(len(stepList)); k++ {
								if dgmMatchPtType(sibs[k], ptF) {
									stepList = append(stepList, sibs[k])
								}
							}
						}
					}
				}
			case "follow":
				if docRoot != nil {
					excluded := make(map[*smartArtDataNode]bool)
					var markDesc func(x *smartArtDataNode)
					markDesc = func(x *smartArtDataNode) {
						if x == nil || excluded[x] {
							return
						}
						excluded[x] = true
						for _, ch := range x.children {
							markDesc(ch)
						}
					}
					markDesc(nd)
					var flat []*smartArtDataNode
					seen := make(map[*smartArtDataNode]bool)
					var walk func(x *smartArtDataNode)
					walk = func(x *smartArtDataNode) {
						if x == nil || seen[x] || hitLimit(len(flat)) {
							return
						}
						seen[x] = true
						flat = append(flat, x)
						for _, ch := range x.children {
							walk(ch)
						}
					}
					walk(docRoot)
					pos := -1
					for k, x := range flat {
						if x == nd {
							pos = k
							break
						}
					}
					if pos >= 0 {
						for k := pos + 1; k < len(flat) && !hitLimit(len(stepList)); k++ {
							if excluded[flat[k]] {
								continue
							}
							if dgmMatchPtType(flat[k], ptF) {
								stepList = append(stepList, flat[k])
							}
						}
					}
				}
			case "precedsib":
				if nd.parent != nil {
					sibs := nd.parent.children
					pos := -1
					for k, s := range sibs {
						if s == nd {
							pos = k
							break
						}
					}
					if pos >= 0 {
						if strings.EqualFold(ptF, "sibTrans") {
							if pos > 0 {
								stepList = append(stepList, &smartArtDataNode{id: sibs[pos-1].id + ":sibTrans", kind: "sibTrans", parent: nd.parent, ordInSib: pos - 1, transSrc: sibs[pos-1], transDst: nd})
							}
						} else {
							for k := pos - 1; k >= 0 && !hitLimit(len(stepList)); k-- {
								if dgmMatchPtType(sibs[k], ptF) {
									stepList = append(stepList, sibs[k])
								}
							}
						}
					}
				}
			case "preced":
				if docRoot != nil {
					excluded := make(map[*smartArtDataNode]bool)
					for p := nd; p != nil && !excluded[p]; p = p.parent {
						excluded[p] = true
					}
					var flat []*smartArtDataNode
					seen := make(map[*smartArtDataNode]bool)
					var walk func(x *smartArtDataNode)
					walk = func(x *smartArtDataNode) {
						if x == nil || seen[x] || hitLimit(len(flat)) {
							return
						}
						seen[x] = true
						flat = append(flat, x)
						for _, ch := range x.children {
							walk(ch)
						}
					}
					walk(docRoot)
					pos := -1
					for k, x := range flat {
						if x == nd {
							pos = k
							break
						}
					}
					for k := pos - 1; k >= 0 && !hitLimit(len(stepList)); k-- {
						if excluded[flat[k]] {
							continue
						}
						if dgmMatchPtType(flat[k], ptF) {
							stepList = append(stepList, flat[k])
						}
					}
				}
			}
			for _, item := range dgmSliceAxisResults(stepList, stVal, cntVal, stepVal) {
				if item == nil {
					continue
				}
				if _, dup := seenNext[item]; dup {
					continue
				}
				seenNext[item] = struct{}{}
				next = append(next, item)
				if hitLimit(len(next)) {
					break
				}
			}
		}
		curSet = next
		if len(curSet) == 0 {
			break
		}
	}
	return curSet
}

// dgmNodeDepth 计算逻辑数据节点在数据树中的深度(doc=0, 顶级节点=1)
// 入参: nd 数据节点指针
// 返回: int 节点深度值
func dgmNodeDepth(nd *smartArtDataNode) int {
	d := 0
	seen := make(map[*smartArtDataNode]bool)
	for cur := nd; cur != nil && cur.kind != "doc" && !seen[cur]; cur = cur.parent {
		seen[cur] = true
		d++
	}
	return d
}

// dgmSubtreeMaxDepthMemo 在记忆化缓存表与全局递归深度上限保护下计算逻辑数据节点子树的最大相对深度
// 入参: nd 数据节点指针, memo 子树深度缓存表, visiting 当前递归路径防环集合, depth 当前递归深度
// 返回: int 子树最大深度, bool 是否触发递归深度上限截断, bool 是否命中环路
func dgmSubtreeMaxDepthMemo(nd *smartArtDataNode, memo map[*smartArtDataNode]int, visiting map[*smartArtDataNode]bool, depth int) (int, bool, bool) {
	return dgmSubtreeMaxDepthMemoWithLimits(nd, memo, visiting, depth, nil)
}

// dgmSubtreeMaxDepthMemoWithLimits 在给定SmartArt限额与记忆化缓存表保护下计算逻辑数据节点子树的最大相对深度
// 入参: nd 数据节点指针, memo 子树深度缓存表, visiting 当前递归路径防环集合, depth 当前递归深度, lim SmartArt限额控制对象
// 返回: int 子树最大深度, bool 是否触发递归深度上限截断, bool 是否命中环路
func dgmSubtreeMaxDepthMemoWithLimits(nd *smartArtDataNode, memo map[*smartArtDataNode]int, visiting map[*smartArtDataNode]bool, depth int, lim *smartArtLimits) (int, bool, bool) {
	if nd == nil {
		return 0, false, false
	}
	if smartArtLimitsDepthExceeded(lim, depth) {
		return 0, true, false
	}
	if memo != nil {
		if d, ok := memo[nd]; ok {
			return d, false, false
		}
	}
	if visiting[nd] {
		return 0, false, true
	}
	visiting[nd] = true
	best := 0
	truncated := false
	hitCycle := false
	for _, ch := range nd.children {
		d, chTrunc, chCycle := dgmSubtreeMaxDepthMemoWithLimits(ch, memo, visiting, depth+1, lim)
		if d > best {
			best = d
		}
		if chTrunc {
			truncated = true
		}
		if chCycle {
			hitCycle = true
		}
	}
	delete(visiting, nd)
	res := best
	if nd.kind != "doc" {
		res = best + 1
	}
	if memo != nil && !hitCycle && (!truncated || depth == 0) {
		memo[nd] = res
	}
	return res, truncated, hitCycle
}

// dgmCompareOp 按DiagramML比较操作符(equ/neq/gt/gte/lt/lte)求值数值或布尔字符串比较
// 入参: leftVal 左侧实际字符串或数值文本, op 比较操作符, rightVal 右侧期望文本
// 返回: bool 条件是否成立
func dgmCompareOp(leftVal, op, rightVal string) bool {
	opL := strings.ToLower(strings.TrimSpace(op))
	if opL == "" {
		opL = "equ"
	}
	lv, errL := strconv.ParseFloat(strings.TrimSpace(leftVal), 64)
	rv, errR := strconv.ParseFloat(strings.TrimSpace(rightVal), 64)
	if errL == nil && errR == nil {
		switch opL {
		case "equ":
			return math.Abs(lv-rv) < 1e-9
		case "neq":
			return math.Abs(lv-rv) >= 1e-9
		case "gt":
			return lv > rv+1e-9
		case "gte":
			return lv >= rv-1e-9
		case "lt":
			return lv < rv-1e-9
		case "lte":
			return lv <= rv+1e-9
		}
	}
	normBool := func(s string) string {
		ls := strings.ToLower(strings.TrimSpace(s))
		if ls == "1" || ls == "true" {
			return "true"
		}
		if ls == "0" || ls == "false" {
			return "false"
		}
		return ls
	}
	ls := normBool(leftVal)
	rs := normBool(rightVal)
	switch opL {
	case "neq":
		return ls != rs
	case "gt":
		return ls > rs
	case "gte":
		return ls >= rs
	case "lt":
		return ls < rs
	case "lte":
		return ls <= rs
	default:
		return ls == rs
	}
}

// dgmEvalConditionMemo 结合引擎记忆化状态求值<dgm:if>条件分支
// 入参: br 条件分支结构指针, cur 当前数据节点, docRoot 虚拟文档根节点, pos 1-based当前迭代位置, total 当前迭代总数, scopeVars 当前作用域变量表, st 布局引擎状态指针
// 返回: bool 条件是否命中
func dgmEvalConditionMemo(br *dgmIfBranch, cur, docRoot *smartArtDataNode, pos, total int, scopeVars map[string]string, st *dgmEngineState) bool {
	if br == nil {
		return false
	}
	fn := strings.ToLower(strings.TrimSpace(br.funcName))
	if fn == "" {
		return true
	}
	var actual string
	switch fn {
	case "cnt":
		ax := br.axis
		if ax == "" {
			ax = "ch"
		}
		var lim *smartArtLimits
		if st != nil {
			lim = st.limits
		}
		res := dgmEvalAxisWithLimits(cur, docRoot, ax, br.ptType, br.st, br.cnt, br.step, br.hideLastTrans, lim)
		actual = strconv.Itoa(len(res))
	case "depth":
		actual = strconv.Itoa(dgmNodeDepth(cur))
	case "maxdepth":
		var memo map[*smartArtDataNode]int
		var lim *smartArtLimits
		if st != nil {
			if st.subtreeDepthMemo == nil {
				st.subtreeDepthMemo = make(map[*smartArtDataNode]int)
			}
			memo = st.subtreeDepthMemo
			lim = st.limits
		}
		d, _, _ := dgmSubtreeMaxDepthMemoWithLimits(cur, memo, make(map[*smartArtDataNode]bool), 0, lim)
		actual = strconv.Itoa(d)
	case "pos":
		actual = strconv.Itoa(pos)
	case "revpos":
		rp := total - pos + 1
		if rp < 1 {
			rp = 1
		}
		actual = strconv.Itoa(rp)
	case "poseven":
		if pos%2 == 0 {
			actual = "true"
		} else {
			actual = "false"
		}
	case "posodd":
		if pos%2 == 1 {
			actual = "true"
		} else {
			actual = "false"
		}
	case "var":
		argKey := strings.ToLower(strings.TrimSpace(br.arg))
		if scopeVars != nil {
			actual = scopeVars[argKey]
		}
		if actual == "" {
			switch argKey {
			case "dir":
				actual = "norm"
			case "hierbranch":
				actual = "std"
			case "resizehandles":
				actual = "rel"
			case "bulletenabled":
				actual = "false"
			}
		}
	case "dir":
		if scopeVars != nil {
			actual = scopeVars["dir"]
		}
		if actual == "" {
			actual = "norm"
		}
	case "resizehandles":
		if scopeVars != nil {
			actual = scopeVars["resizehandles"]
		}
		if actual == "" {
			actual = "rel"
		}
	default:
		return false
	}
	return dgmCompareOp(actual, br.op, br.val)
}

// dgmMergeVars 合并父作用域与当前节点<dgm:varLst>变量表
// 入参: parentVars 父作用域变量映射, ownVars 当前节点变量映射
// 返回: map[string]string 合并后的新变量映射
func dgmMergeVars(parentVars, ownVars map[string]string) map[string]string {
	if len(parentVars) == 0 && len(ownVars) == 0 {
		return nil
	}
	out := make(map[string]string, len(parentVars)+len(ownVars))
	for k, v := range parentVars {
		out[k] = v
	}
	for k, v := range ownVars {
		out[k] = v
	}
	return out
}

// dgmInstantiateItems 递归展开layoutNode/forEach(含ref命名引用)/choose子指令列表并受总盒数预算约束生成实例化布局盒树
// 入参: items 子指令切片, parentBox 父盒节点, cur 当前数据节点, docRoot 虚拟文档根节点, pos 当前迭代序号, total 迭代总数, scopeVars 作用域变量, recDepth 递归深度, st 引擎状态, boxCount 单图累计盒数指针
func dgmInstantiateItems(items []dgmLayoutItem, parentBox *dgmBoxNode, cur, docRoot *smartArtDataNode, pos, total int, scopeVars map[string]string, recDepth int, st *dgmEngineState, boxCount *int) {
	var lim *smartArtLimits
	if st != nil {
		lim = st.limits
	}
	if recDepth > 64 || (boxCount != nil && smartArtLimitsBoxExceeded(lim, *boxCount)) {
		return
	}
	for _, it := range items {
		if boxCount != nil && smartArtLimitsBoxExceeded(lim, *boxCount) {
			return
		}
		switch it.kind {
		case "layoutNode":
			if it.node == nil {
				continue
			}
			child := dgmInstantiateNodeWithCount(it.node, parentBox, cur, docRoot, pos, total, scopeVars, recDepth+1, st, boxCount)
			if child != nil {
				parentBox.children = append(parentBox.children, child)
			}
		case "forEach":
			fe := it.forEach
			if fe == nil {
				continue
			}
			axis, ptType, stStr, cntStr, stepStr, hideLast := fe.axis, fe.ptType, fe.st, fe.cnt, fe.step, fe.hideLastTrans
			subItems := fe.items
			refKey := fe.ref
			if refKey != "" && st != nil && st.layoutDef != nil && st.layoutDef.forEachByName != nil {
				target := st.layoutDef.forEachByName[refKey]
				if target == nil {
					continue
				}
				if st.refStack == nil {
					st.refStack = make(map[string]int)
				}
				if st.refStack[refKey] >= 12 {
					continue
				}
				if axis == "" {
					axis = target.axis
				}
				if ptType == "" {
					ptType = target.ptType
				}
				if stStr == "" {
					stStr = target.st
				}
				if cntStr == "" {
					cntStr = target.cnt
				}
				if stepStr == "" {
					stepStr = target.step
				}
				if hideLast == "" {
					hideLast = target.hideLastTrans
				}
				if len(subItems) == 0 {
					subItems = target.items
				}
				st.refStack[refKey]++
				nodes := dgmEvalAxisWithLimits(cur, docRoot, axis, ptType, stStr, cntStr, stepStr, hideLast, lim)
				for idx, dn := range nodes {
					if boxCount != nil && smartArtLimitsBoxExceeded(lim, *boxCount) {
						break
					}
					dgmInstantiateItems(subItems, parentBox, dn, docRoot, idx+1, len(nodes), scopeVars, recDepth+1, st, boxCount)
				}
				st.refStack[refKey]--
				continue
			}
			nodes := dgmEvalAxisWithLimits(cur, docRoot, axis, ptType, stStr, cntStr, stepStr, hideLast, lim)
			for idx, dn := range nodes {
				if boxCount != nil && smartArtLimitsBoxExceeded(lim, *boxCount) {
					return
				}
				dgmInstantiateItems(subItems, parentBox, dn, docRoot, idx+1, len(nodes), scopeVars, recDepth+1, st, boxCount)
			}
		case "choose":
			ch := it.choose
			if ch == nil {
				continue
			}
			matched := false
			for _, ifBr := range ch.ifs {
				if dgmEvalConditionMemo(ifBr, cur, docRoot, pos, total, scopeVars, st) {
					dgmInstantiateItems(ifBr.items, parentBox, cur, docRoot, pos, total, scopeVars, recDepth+1, st, boxCount)
					matched = true
					break
				}
			}
			if !matched && ch.elseBr != nil {
				dgmInstantiateItems(ch.elseBr.items, parentBox, cur, docRoot, pos, total, scopeVars, recDepth+1, st, boxCount)
			}
		}
	}
}

// dgmInstantiateNode 实例化单个<dgm:layoutNode>并绑定呈现数据、子盒关系与连接器端引用
// 入参: def 布局节点定义, parent 父盒节点, cur 当前数据节点, docRoot 虚拟文档根节点, pos 迭代序号, total 迭代总数, parentVars 父作用域变量, recDepth 递归深度, st 引擎状态
// 返回: *dgmBoxNode 实例化后的几何盒节点
func dgmInstantiateNode(def *dgmLayoutNode, parent *dgmBoxNode, cur, docRoot *smartArtDataNode, pos, total int, parentVars map[string]string, recDepth int, st *dgmEngineState) *dgmBoxNode {
	var boxCount *int
	if st != nil {
		if st.boxCount < len(st.allBoxes) {
			st.boxCount = len(st.allBoxes)
		}
		boxCount = &st.boxCount
	} else {
		localCount := 0
		boxCount = &localCount
	}
	return dgmInstantiateNodeWithCount(def, parent, cur, docRoot, pos, total, parentVars, recDepth, st, boxCount)
}

// dgmInstantiateNodeWithCount 受单图总盒数上限保护实例化单个<dgm:layoutNode>
// 入参: def 布局节点定义, parent 父盒节点, cur 当前数据节点, docRoot 虚拟文档根节点, pos 迭代序号, total 迭代总数, parentVars 父作用域变量, recDepth 递归深度, st 引擎状态, boxCount 单图累计盒数指针
// 返回: *dgmBoxNode 实例化后的几何盒节点
func dgmInstantiateNodeWithCount(def *dgmLayoutNode, parent *dgmBoxNode, cur, docRoot *smartArtDataNode, pos, total int, parentVars map[string]string, recDepth int, st *dgmEngineState, boxCount *int) *dgmBoxNode {
	var lim *smartArtLimits
	if st != nil {
		lim = st.limits
	}
	if def == nil || recDepth > 64 || (boxCount != nil && smartArtLimitsBoxExceeded(lim, *boxCount)) {
		return nil
	}
	if boxCount != nil {
		*boxCount++
	}
	scopeVars := dgmMergeVars(parentVars, def.vars)
	isTrans := strings.EqualFold(def.algType, "conn") || (cur != nil && (cur.kind == "sibTrans" || cur.kind == "parTrans"))
	box := &dgmBoxNode{
		def:       def,
		dataNode:  cur,
		scopeVars: scopeVars,
		vars:      make(map[string]float64),
		sibIdx:    max(pos-1, 0),
		sibCount:  max(total, 1),
		depth:     dgmNodeDepth(cur),
		isTrans:   isTrans,
		parent:    parent,
	}
	if def.presOf != nil && cur != nil {
		if def.presOf.axis != "" || def.presOf.ptType != "" {
			box.presNodes = dgmEvalAxisWithLimits(cur, docRoot, def.presOf.axis, def.presOf.ptType, def.presOf.st, def.presOf.cnt, def.presOf.step, "", lim)
		}
	} else if cur != nil && (cur.kind == "node" || cur.kind == "asst") && strings.EqualFold(def.algType, "tx") {
		box.presNodes = []*smartArtDataNode{cur}
	}
	if st != nil {
		st.allBoxes = append(st.allBoxes, box)
	}
	dgmInstantiateItems(def.items, box, cur, docRoot, pos, total, scopeVars, recDepth+1, st, boxCount)
	if len(box.children) > 0 {
		var contentBoxes []*dgmBoxNode
		boxByData := make(map[*smartArtDataNode]int, len(box.children))
		for _, ch := range box.children {
			if !ch.isTrans {
				if ch.dataNode != nil {
					if _, exists := boxByData[ch.dataNode]; !exists {
						boxByData[ch.dataNode] = len(contentBoxes)
					}
				}
				contentBoxes = append(contentBoxes, ch)
			}
		}
		isCycle := strings.EqualFold(def.algType, "cycle")
		cIdx := 0
		kept := box.children[:0]
		for _, ch := range box.children {
			if !ch.isTrans {
				ch.sibIdx = cIdx
				ch.sibCount = len(contentBoxes)
				cIdx++
				kept = append(kept, ch)
				continue
			}
			if ch.dataNode != nil && ch.dataNode.kind == "sibTrans" {
				srcIdx, ok := -1, false
				if ch.dataNode.transSrc != nil {
					srcIdx, ok = boxByData[ch.dataNode.transSrc]
				} else if ch.dataNode.ordInSib >= 0 && ch.dataNode.ordInSib < len(contentBoxes) {
					srcIdx, ok = ch.dataNode.ordInSib, true
				}
				if ok && srcIdx >= 0 && srcIdx < len(contentBoxes) {
					ch.sibIdx = srcIdx
					ch.sibCount = len(contentBoxes)
					ch.fromBox = contentBoxes[srcIdx]
					if ch.dataNode.transDst != nil {
						if dstIdx, dstOK := boxByData[ch.dataNode.transDst]; dstOK && dstIdx != srcIdx {
							ch.toBox = contentBoxes[dstIdx]
						}
					}
					if ch.toBox == nil {
						if srcIdx+1 < len(contentBoxes) {
							ch.toBox = contentBoxes[srcIdx+1]
						} else if isCycle && len(contentBoxes) > 1 {
							ch.toBox = contentBoxes[0]
						}
					}
				}
				if ch.fromBox != nil && ch.toBox != nil {
					kept = append(kept, ch)
				}
			} else if ch.dataNode != nil && ch.dataNode.kind == "parTrans" {
				dstNode := ch.dataNode.transDst
				if dstNode == nil && len(ch.dataNode.children) > 0 {
					dstNode = ch.dataNode.children[0]
				}
				dstIdx, ok := -1, false
				if dstNode != nil {
					dstIdx, ok = boxByData[dstNode]
				} else if ch.dataNode.ordInSib >= 0 && ch.dataNode.ordInSib < len(contentBoxes) {
					dstIdx, ok = ch.dataNode.ordInSib, true
				}
				if ok && dstIdx >= 0 && dstIdx < len(contentBoxes) {
					ch.sibIdx = dstIdx
					ch.sibCount = len(contentBoxes)
					ch.fromBox = box
					ch.toBox = contentBoxes[dstIdx]
					kept = append(kept, ch)
				}
			} else {
				if cIdx > 0 && cIdx <= len(contentBoxes) {
					ch.fromBox = contentBoxes[cIdx-1]
				}
				if cIdx < len(contentBoxes) {
					ch.toBox = contentBoxes[cIdx]
				} else if isCycle && len(contentBoxes) > 1 {
					ch.toBox = contentBoxes[0]
				}
				kept = append(kept, ch)
			}
		}
		box.children = kept
	}
	return box
}

// dgmCanonConstrType 将DiagramML约束属性名规范化为统一标准键以支持忽略大小写与等价属性映射
// 入参: raw 原始约束属性名
// 返回: string 规范化后的标准约束属性键
func dgmCanonConstrType(raw string) string {
	s := strings.TrimSpace(raw)
	switch strings.ToLower(s) {
	case "w":
		return "w"
	case "h":
		return "h"
	case "loff":
		return "lOff"
	case "toff":
		return "tOff"
	case "roff":
		return "rOff"
	case "boff":
		return "bOff"
	case "l":
		return "l"
	case "t":
		return "t"
	case "r":
		return "r"
	case "b":
		return "b"
	case "ctrx", "midx":
		return "ctrX"
	case "ctry", "midy":
		return "ctrY"
	case "diam":
		return "diam"
	case "sibsp", "sp":
		return "sibSp"
	case "secsibsp":
		return "secSibSp"
	case "begmarg", "lmarg":
		return "begMarg"
	case "endmarg", "rmarg":
		return "endMarg"
	case "tmarg":
		return "tMarg"
	case "bmarg":
		return "bMarg"
	case "begpad", "lpad":
		return "begPad"
	case "endpad", "rpad":
		return "endPad"
	case "tpad":
		return "tPad"
	case "bpad":
		return "bPad"
	case "primfontsz":
		return "primFontSz"
	case "secfontsz":
		return "secFontSz"
	case "warh":
		return "wArH"
	case "harh":
		return "hArH"
	case "ar":
		return "ar"
	case "stemthick":
		return "stemThick"
	case "conndist":
		return "connDist"
	default:
		return s
	}
}

// dgmConstrIsFontOrRatio 判断约束属性是否直接以pt或无量纲比值计量(无需mm到pt换算)
// 入参: cType 约束属性名
// 返回: bool 是否无需mm到pt转换
func dgmConstrIsFontOrRatio(cType string) bool {
	switch strings.ToLower(strings.TrimSpace(cType)) {
	case "primfontsz", "secfontsz", "ar", "warh", "harh", "alignoff", "ctrshpmap", "spanang", "stang":
		return true
	default:
		return false
	}
}

// dgmCollectTargetBoxes 根据for(self/ch/des)、forName与ptType查找约束或规则的目标盒节点集合
// 入参: owner 约束所在盒节点, cFor 作用范围, forName 节点名过滤, ptType 数据点类型过滤
// 返回: []*dgmBoxNode 匹配的盒节点列表
func dgmCollectTargetBoxes(owner *dgmBoxNode, cFor, forName, ptType string) []*dgmBoxNode {
	if owner == nil {
		return nil
	}
	match := func(b *dgmBoxNode) bool {
		if b == nil || b.def == nil {
			return false
		}
		if forName != "" && !strings.EqualFold(b.def.name, forName) {
			return false
		}
		if ptType != "" && !strings.EqualFold(ptType, "all") {
			if b.dataNode != nil && !dgmMatchPtType(b.dataNode, ptType) {
				return false
			}
		}
		return true
	}
	scope := strings.ToLower(strings.TrimSpace(cFor))
	if scope == "" || scope == "self" {
		if match(owner) {
			return []*dgmBoxNode{owner}
		}
		return nil
	}
	if scope == "ch" {
		var out []*dgmBoxNode
		for _, ch := range owner.children {
			if match(ch) {
				out = append(out, ch)
			}
		}
		return out
	}
	var out []*dgmBoxNode
	var dfs func(b *dgmBoxNode)
	dfs = func(b *dgmBoxNode) {
		for _, ch := range b.children {
			if match(ch) {
				out = append(out, ch)
			}
			dfs(ch)
		}
	}
	dfs(owner)
	return out
}

// buildDgmBoxTreeIndex 单遍DFS为整棵布局盒树预建子树区间时间戳与byName前序索引
// 入参: treeRoot 整棵布局盒树根节点
// 返回: *dgmBoxTreeIndex 预建完成的盒树索引
func buildDgmBoxTreeIndex(treeRoot *dgmBoxNode) *dgmBoxTreeIndex {
	idx := &dgmBoxTreeIndex{
		tin:    make(map[*dgmBoxNode]int, 32),
		tout:   make(map[*dgmBoxNode]int, 32),
		byName: make(map[string][]*dgmBoxNode, 16),
	}
	timer := 0
	var dfs func(b *dgmBoxNode)
	dfs = func(b *dgmBoxNode) {
		if b == nil {
			return
		}
		timer++
		idx.tin[b] = timer
		if b.def != nil && b.def.name != "" {
			key := strings.ToLower(b.def.name)
			idx.byName[key] = append(idx.byName[key], b)
		}
		for _, ch := range b.children {
			dfs(ch)
		}
		idx.tout[b] = timer
	}
	dfs(treeRoot)
	return idx
}

// dgmFindRefBoxes 解析约束refFor/refForName/refPtType引用的源盒集合（支持向上追溯兄弟与祖先作用域）
// 入参: treeRoot 整棵布局盒树根节点, owner 约束所属盒节点, refFor 引用范围, refForName 引用节点名, refPtType 引用数据点类型
// 返回: []*dgmBoxNode 匹配的引用源盒列表
func dgmFindRefBoxes(treeRoot, owner *dgmBoxNode, refFor, refForName, refPtType string) []*dgmBoxNode {
	if owner == nil {
		return nil
	}
	refs := dgmCollectTargetBoxes(owner, refFor, refForName, refPtType)
	if len(refs) > 0 {
		return refs
	}
	if refForName != "" {
		for anc := owner.parent; anc != nil; anc = anc.parent {
			if anc.def != nil && strings.EqualFold(anc.def.name, refForName) {
				return []*dgmBoxNode{anc}
			}
			if found := dgmCollectTargetBoxes(anc, "des", refForName, refPtType); len(found) > 0 {
				return found
			}
		}
		if treeRoot != nil && treeRoot != owner {
			if treeRoot.def != nil && strings.EqualFold(treeRoot.def.name, refForName) {
				return []*dgmBoxNode{treeRoot}
			}
			if found := dgmCollectTargetBoxes(treeRoot, "des", refForName, refPtType); len(found) > 0 {
				return found
			}
		}
	}
	if owner.parent != nil && (refFor == "" || strings.EqualFold(refFor, "self")) {
		return []*dgmBoxNode{owner.parent}
	}
	return nil
}

// dgmReadBoxConstrVal 读取盒节点的指定约束变量值，缺失时依据已求解变量与包围盒自动派生几何属性
// 入参: b 目标盒节点, key 规范化后的约束键名
// 返回: float64 约束数值, bool 是否有效获取
func dgmReadBoxConstrVal(b *dgmBoxNode, key string) (float64, bool) {
	if b == nil {
		return 0, false
	}
	if v, ok := b.vars[key]; ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
		return v, true
	}
	switch key {
	case "w":
		if b.rect.Width() > 0 {
			return b.rect.Width(), true
		}
	case "h":
		if b.rect.Height() > 0 {
			return b.rect.Height(), true
		}
	case "diam":
		w, okW := dgmReadBoxConstrVal(b, "w")
		h, okH := dgmReadBoxConstrVal(b, "h")
		if okW && okH {
			return math.Min(w, h), true
		}
		if okW {
			return w, true
		}
		if okH {
			return h, true
		}
	case "l":
		if v, ok := b.vars["lOff"]; ok {
			return v, true
		}
	case "t":
		if v, ok := b.vars["tOff"]; ok {
			return v, true
		}
	case "r":
		if w, okW := dgmReadBoxConstrVal(b, "w"); okW {
			l, _ := b.vars["lOff"]
			return l + w, true
		}
	case "b":
		if h, okH := dgmReadBoxConstrVal(b, "h"); okH {
			t, _ := b.vars["tOff"]
			return t + h, true
		}
	case "ctrX":
		if w, okW := dgmReadBoxConstrVal(b, "w"); okW {
			l, _ := b.vars["lOff"]
			return l + w*0.5, true
		}
	case "ctrY":
		if h, okH := dgmReadBoxConstrVal(b, "h"); okH {
			t, _ := b.vars["tOff"]
			return t + h*0.5, true
		}
	case "wArH":
		w, okW := dgmReadBoxConstrVal(b, "w")
		h, okH := dgmReadBoxConstrVal(b, "h")
		if okW && okH && h > 1e-6 {
			return w / h, true
		}
	case "hArH":
		w, okW := dgmReadBoxConstrVal(b, "w")
		h, okH := dgmReadBoxConstrVal(b, "h")
		if okW && okH && w > 1e-6 {
			return h / w, true
		}
	case "rOff":
		if b.parent != nil {
			if pw, okP := dgmReadBoxConstrVal(b.parent, "w"); okP {
				if w, okW := dgmReadBoxConstrVal(b, "w"); okW {
					l, _ := b.vars["lOff"]
					return math.Max(pw-l-w, 0), true
				}
			}
		}
	case "bOff":
		if b.parent != nil {
			if ph, okP := dgmReadBoxConstrVal(b.parent, "h"); okP {
				if h, okH := dgmReadBoxConstrVal(b, "h"); okH {
					t, _ := b.vars["tOff"]
					return math.Max(ph-t-h, 0), true
				}
			}
		}
	}
	return 0, false
}

// dgmResolveNamedConns 绑定使用srcNode/dstNode参数声明端点的conn连接器节点
// 入参: root 布局盒树根节点
func dgmResolveNamedConns(root *dgmBoxNode) {
	if root == nil {
		return
	}
	var treeIdx *dgmBoxTreeIndex
	var walk func(b *dgmBoxNode)
	walk = func(b *dgmBoxNode) {
		if b == nil {
			return
		}
		if b.def != nil && strings.EqualFold(b.def.algType, "conn") && (b.fromBox == nil || b.toBox == nil) {
			srcName := dgmAlgParam(b, "srcNode", "")
			dstName := dgmAlgParam(b, "dstNode", "")
			if srcName != "" || dstName != "" {
				if treeIdx == nil {
					treeIdx = buildDgmBoxTreeIndex(root)
				}
				scope := b.parent
				if scope == nil {
					scope = root
				}
				findByName := func(nm string) *dgmBoxNode {
					if nm == "" {
						return nil
					}
					cands := treeIdx.findRefBoxes(root, scope, "des", nm, "")
					if len(cands) == 0 {
						return nil
					}
					if b.dataNode != nil {
						for _, c := range cands {
							if c != b && c.dataNode == b.dataNode {
								return c
							}
						}
					}
					for _, c := range cands {
						if c != b {
							return c
						}
					}
					return nil
				}
				if b.fromBox == nil && srcName != "" {
					b.fromBox = findByName(srcName)
				}
				if b.toBox == nil && dstName != "" {
					b.toBox = findByName(dstName)
				}
			}
		}
		for _, ch := range b.children {
			walk(ch)
		}
	}
	walk(root)
}

// dgmSolveConstraints 对指定盒节点子树执行多轮迭代线性约束方程组求解
// 入参: root 目标子树根盒节点, bounds 目标边界矩形, geomOnly 是否保护规则锁定与字号变量
func dgmSolveConstraints(root *dgmBoxNode, bounds gfxgo.Rect, geomOnly bool) {
	dgmSolveConstraintsWithRoot(root, root, bounds, geomOnly)
}

// dgmSolveConstraintsWithRoot 分离等式与上下界约束对指定子树执行多轮线性依赖传播与纵横比推导
// 入参: treeRoot 整棵布局树根节点(用于跨兄弟与祖先refForName解析), root 目标求解子树根节点, bounds 目标边界矩形, geomOnly 是否保护规则锁定变量
func dgmSolveConstraintsWithRoot(treeRoot, root *dgmBoxNode, bounds gfxgo.Rect, geomOnly bool) {
	if root == nil {
		return
	}
	if treeRoot == nil {
		treeRoot = root
	}
	root.vars["w"] = bounds.Width()
	root.vars["h"] = bounds.Height()
	if !geomOnly {
		if _, ok := root.vars["primFontSz"]; !ok {
			root.vars["primFontSz"] = 12.0
		}
		if _, ok := root.vars["secFontSz"]; !ok {
			root.vars["secFontSz"] = 10.0
		}
	}
	type ownedConstr struct {
		owner   *dgmBoxNode
		c       dgmConstr
		cKey    string
		lowKey  string
		refKey  string
		op      string
		isBound bool
		targets []*dgmBoxNode
		refs    []*dgmBoxNode
	}
	var eqList, boundList []ownedConstr
	var allBoxes []*dgmBoxNode
	var collect func(b *dgmBoxNode)
	collect = func(b *dgmBoxNode) {
		if b == nil {
			return
		}
		allBoxes = append(allBoxes, b)
		if b.def != nil {
			for _, c := range b.def.constrs {
				cKey := dgmCanonConstrType(c.cType)
				refKey := dgmCanonConstrType(c.refType)
				op := strings.ToLower(strings.TrimSpace(c.op))
				oc := ownedConstr{
					owner:   b,
					c:       c,
					cKey:    cKey,
					lowKey:  strings.ToLower(cKey),
					refKey:  refKey,
					op:      op,
					isBound: op == "lte" || op == "gte",
				}
				if oc.isBound {
					boundList = append(boundList, oc)
				} else {
					eqList = append(eqList, oc)
				}
			}
		}
		for _, ch := range b.children {
			collect(ch)
		}
	}
	collect(root)
	if len(eqList) == 0 && len(boundList) == 0 {
		return
	}
	treeIdx := buildDgmBoxTreeIndex(treeRoot)
	for i := range boundList {
		oc := &boundList[i]
		oc.targets = treeIdx.collectTargetBoxes(oc.owner, oc.c.cFor, oc.c.forName, oc.c.ptType)
		if len(oc.targets) > 0 && oc.refKey != "" {
			oc.refs = treeIdx.findRefBoxes(treeRoot, oc.owner, oc.c.refFor, oc.c.refForName, oc.c.refPtType)
		}
	}
	for i := range eqList {
		oc := &eqList[i]
		oc.targets = treeIdx.collectTargetBoxes(oc.owner, oc.c.cFor, oc.c.forName, oc.c.ptType)
		if len(oc.targets) > 0 && oc.refKey != "" {
			oc.refs = treeIdx.findRefBoxes(treeRoot, oc.owner, oc.c.refFor, oc.c.refForName, oc.c.refPtType)
		}
	}
	const mmToPt = 72.0 / 25.4
	evalRHS := func(oc *ownedConstr) (float64, bool) {
		c := oc.c
		if oc.refKey != "" {
			for _, rb := range oc.refs {
				if v, ok := dgmReadBoxConstrVal(rb, oc.refKey); ok {
					rhs := v * c.fact
					if !math.IsNaN(rhs) && !math.IsInf(rhs, 0) {
						return rhs, true
					}
				}
			}
			return 0, false
		}
		if c.hasVal {
			v := c.val
			if !dgmConstrIsFontOrRatio(oc.cKey) {
				v *= mmToPt
			}
			rhs := v * c.fact
			if !math.IsNaN(rhs) && !math.IsInf(rhs, 0) {
				return rhs, true
			}
		}
		return 0, false
	}
	type boundClamp struct {
		hasMax bool
		maxVal float64
		hasMin bool
		minVal float64
	}
	type varTargetKey struct {
		box *dgmBoxNode
		key string
	}
	clamps := make(map[varTargetKey]boundClamp)
	for iter := 0; iter < 16; iter++ {
		changed := false
		clear(clamps)
		for i := range boundList {
			oc := &boundList[i]
			if len(oc.targets) == 0 {
				continue
			}
			rhs, ok := evalRHS(oc)
			if !ok {
				continue
			}
			for _, tb := range oc.targets {
				k := varTargetKey{box: tb, key: oc.cKey}
				bc := clamps[k]
				if oc.op == "lte" {
					if !bc.hasMax || rhs < bc.maxVal {
						bc.hasMax = true
						bc.maxVal = rhs
					}
				} else if oc.op == "gte" {
					if !bc.hasMin || rhs > bc.minVal {
						bc.hasMin = true
						bc.minVal = rhs
					}
				}
				clamps[k] = bc
			}
		}
		applyClamp := func(tb *dgmBoxNode, key string, v float64) float64 {
			if len(clamps) == 0 {
				return v
			}
			if bc, ok := clamps[varTargetKey{box: tb, key: key}]; ok {
				if bc.hasMax && v > bc.maxVal {
					v = bc.maxVal
				}
				if bc.hasMin && v < bc.minVal {
					v = bc.minVal
				}
			}
			return v
		}
		for i := range eqList {
			oc := &eqList[i]
			if len(oc.targets) == 0 {
				continue
			}
			rhs, ok := evalRHS(oc)
			if !ok {
				continue
			}
			for _, tb := range oc.targets {
				if geomOnly && tb.ruleLocked != nil && tb.ruleLocked[oc.lowKey] {
					continue
				}
				val := applyClamp(tb, oc.cKey, rhs)
				cur, exists := tb.vars[oc.cKey]
				if !exists || math.Abs(cur-val) > 1e-4 {
					tb.vars[oc.cKey] = val
					changed = true
				}
			}
		}
		for _, b := range allBoxes {
			if ar, ok := b.vars["ar"]; ok && ar > 1e-4 {
				w, hasW := b.vars["w"]
				h, hasH := b.vars["h"]
				if hasW && w > 0 && !hasH {
					b.vars["h"] = applyClamp(b, "h", w/ar)
					changed = true
				} else if hasH && h > 0 && !hasW {
					b.vars["w"] = applyClamp(b, "w", h*ar)
					changed = true
				}
			}
			if warh, ok := b.vars["wArH"]; ok && warh > 1e-4 {
				w, hasW := b.vars["w"]
				h, hasH := b.vars["h"]
				if hasH && h > 0 && !hasW {
					b.vars["w"] = applyClamp(b, "w", h*warh)
					changed = true
				} else if hasW && w > 0 && !hasH {
					b.vars["h"] = applyClamp(b, "h", w/warh)
					changed = true
				}
			}
			if harh, ok := b.vars["hArH"]; ok && harh > 1e-4 {
				w, hasW := b.vars["w"]
				h, hasH := b.vars["h"]
				if hasW && w > 0 && !hasH {
					b.vars["h"] = applyClamp(b, "h", w*harh)
					changed = true
				} else if hasH && h > 0 && !hasW {
					b.vars["w"] = applyClamp(b, "w", h/harh)
					changed = true
				}
			}
		}
		for k, bc := range clamps {
			lowKey := strings.ToLower(k.key)
			if geomOnly && k.box.ruleLocked != nil && k.box.ruleLocked[lowKey] {
				continue
			}
			cur, exists := k.box.vars[k.key]
			nextVal := cur
			if !exists {
				if bc.hasMax {
					nextVal = bc.maxVal
				} else if bc.hasMin {
					nextVal = bc.minVal
				}
			} else {
				if bc.hasMax && nextVal > bc.maxVal {
					nextVal = bc.maxVal
				}
				if bc.hasMin && nextVal < bc.minVal {
					nextVal = bc.minVal
				}
			}
			if !exists || math.Abs(cur-nextVal) > 1e-4 {
				k.box.vars[k.key] = nextVal
				changed = true
			}
		}
		if !changed {
			break
		}
	}
}

// dgmBoxVar 读取盒节点或祖先链上已求解的指定约束变量值，缺失时返回默认值
// 入参: b 目标盒节点, key 变量名, defVal 默认回退值
// 返回: float64 约束变量值
func dgmBoxVar(b *dgmBoxNode, key string, defVal float64) float64 {
	if b != nil {
		if v, ok := b.vars[key]; ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
			return v
		}
	}
	return defVal
}

// dgmBoxFontSize 解析盒节点及其祖先链上的主/次字号约束值
// 入参: b 目标盒节点, isSecondary 是否查询次级字号(secFontSz), fallback 默认字号
// 返回: float64 解析出的字号(pt)
func dgmBoxFontSize(b *dgmBoxNode, isSecondary bool, fallback float64) float64 {
	key := "primFontSz"
	if isSecondary {
		key = "secFontSz"
	}
	for cur := b; cur != nil; cur = cur.parent {
		if v, ok := cur.vars[key]; ok && v > 1.0 {
			return v
		}
	}
	return fallback
}

// dgmAlgParam 读取节点<dgm:alg>指定参数值（忽略参数名大小写）
// 入参: b 盒节点, key 参数名, defVal 默认回退值
// 返回: string 参数值
func dgmAlgParam(b *dgmBoxNode, key, defVal string) string {
	if b != nil && b.def != nil && b.def.algParams != nil {
		if v, ok := b.def.algParams[strings.ToLower(key)]; ok && v != "" {
			return v
		}
	}
	return defVal
}

// dgmBoxInsetRect 按约束变量begMarg/endMarg/tMarg/bMarg收缩容器可用矩形
// 入参: b 容器盒节点, r 原始矩形
// 返回: gfxgo.Rect 内边距收缩后的可用矩形
func dgmBoxInsetRect(b *dgmBoxNode, r gfxgo.Rect) gfxgo.Rect {
	l := math.Max(dgmBoxVar(b, "begMarg", 0), 0)
	ri := math.Max(dgmBoxVar(b, "endMarg", 0), 0)
	t := math.Max(dgmBoxVar(b, "tMarg", 0), 0)
	bo := math.Max(dgmBoxVar(b, "bMarg", 0), 0)
	if l+ri > r.Width()*0.6 {
		s := (r.Width() * 0.6) / math.Max(l+ri, 1e-6)
		l *= s
		ri *= s
	}
	if t+bo > r.Height()*0.6 {
		s := (r.Height() * 0.6) / math.Max(t+bo, 1e-6)
		t *= s
		bo *= s
	}
	return gfxgo.RectXYWH(r.Min.X+l, r.Min.Y+t, math.Max(r.Width()-l-ri, 1), math.Max(r.Height()-t-bo, 1))
}

// dgmLayoutBox 递归分发执行lin/snake/hierRoot/hierChild/cycle/pyra/composite/sp/conn/tx十大DiagramML算法
// 入参: box 当前盒节点, rect 分配给当前盒节点的矩形, st 引擎状态
func dgmLayoutBox(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	if box == nil || box.def == nil {
		return
	}
	box.rect = rect
	if box.parent != nil && len(box.def.constrs) > 0 {
		treeRoot := box
		if st != nil && st.rootBox != nil {
			treeRoot = st.rootBox
		}
		dgmSolveConstraintsWithRoot(treeRoot, box, rect, true)
	}
	alg := strings.ToLower(strings.TrimSpace(box.def.algType))
	switch alg {
	case "lin":
		dgmLayoutLin(box, rect, st)
	case "snake":
		dgmLayoutSnake(box, rect, st)
	case "hierroot", "hierchild":
		dgmLayoutHier(box, rect, st)
	case "cycle":
		dgmLayoutCycle(box, rect, st)
	case "pyra":
		dgmLayoutPyra(box, rect, st)
	case "composite":
		dgmLayoutComposite(box, rect, st)
	case "sp", "tx", "conn":
		if len(box.children) > 0 {
			dgmLayoutComposite(box, rect, st)
		}
	default:
		if len(box.children) > 0 {
			dgmLayoutLin(box, rect, st)
		}
	}
}

// dgmLayoutLin 执行DiagramML lin(线性排列)算法，支持linDir(fromL/fromR/fromT/fromB)、chAlign与子节点约束权重
// 入参: box 容器盒节点, rect 容器矩形, st 引擎状态
func dgmLayoutLin(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	if len(box.children) == 0 {
		return
	}
	inner := dgmBoxInsetRect(box, rect)
	dir := strings.ToLower(dgmAlgParam(box, "linDir", "fromL"))
	chAlign := strings.ToLower(dgmAlgParam(box, "chAlign", "ctr"))
	isVert := dir == "fromt" || dir == "fromb"
	rev := dir == "fromr" || dir == "fromb"
	sibSp := dgmBoxVar(box, "sibSp", 8.0)
	if sibSp < 0 {
		sibSp = 0
	}
	n := len(box.children)
	mainAvail := inner.Width()
	crossAvail := inner.Height()
	if isVert {
		mainAvail = inner.Height()
		crossAvail = inner.Width()
	}
	if n > 1 && sibSp*float64(n-1) > mainAvail*0.45 {
		sibSp = (mainAvail * 0.45) / float64(n-1)
	}
	weights := make([]float64, n)
	totalW := 0.0
	for i, ch := range box.children {
		var w float64
		if isVert {
			w = dgmBoxVar(ch, "h", 0)
		} else {
			w = dgmBoxVar(ch, "w", 0)
		}
		if w <= 0 {
			if ch.isTrans {
				w = 20.0
			} else {
				w = 100.0
			}
		}
		weights[i] = w
		totalW += w
	}
	usableMain := math.Max(mainAvail-sibSp*float64(max(n-1, 0)), 1.0)
	cursor := 0.0
	for idx := 0; idx < n; idx++ {
		i := idx
		if rev {
			i = n - 1 - idx
		}
		ch := box.children[i]
		slotMain := usableMain * (weights[i] / math.Max(totalW, 1e-6))
		slotCross := crossAvail
		if isVert {
			if cw := dgmBoxVar(ch, "w", 0); cw > 0 && cw < crossAvail {
				slotCross = cw
			}
		} else {
			if chH := dgmBoxVar(ch, "h", 0); chH > 0 && chH < crossAvail {
				slotCross = chH
			}
		}
		if ch.isTrans && slotCross > crossAvail*0.35 {
			slotCross = math.Min(slotCross, math.Max(crossAvail*0.26, 12.0))
		}
		crossOff := (crossAvail - slotCross) * 0.5
		switch chAlign {
		case "t", "l":
			crossOff = 0
		case "b", "r":
			crossOff = crossAvail - slotCross
		}
		var cr gfxgo.Rect
		if isVert {
			cr = gfxgo.RectXYWH(inner.Min.X+crossOff, inner.Min.Y+cursor, slotCross, slotMain)
		} else {
			cr = gfxgo.RectXYWH(inner.Min.X+cursor, inner.Min.Y+crossOff, slotMain, slotCross)
		}
		dgmLayoutBox(ch, cr, st)
		cursor += slotMain + sibSp
	}
}

// dgmLayoutSnake 执行DiagramML snake(蛇形网格)算法，支持grDir、flowDir、contDir(sameDir/revDir)、bkPt与末行居中
// 入参: box 容器盒节点, rect 容器矩形, st 引擎状态
func dgmLayoutSnake(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	if len(box.children) == 0 {
		return
	}
	inner := dgmBoxInsetRect(box, rect)
	grDir := strings.ToLower(dgmAlgParam(box, "grDir", "tL"))
	flowDir := strings.ToLower(dgmAlgParam(box, "flowDir", "row"))
	contDir := strings.ToLower(dgmAlgParam(box, "contDir", "revDir"))
	bkPt := strings.ToLower(dgmAlgParam(box, "bkPt", "bal"))
	offMode := strings.ToLower(dgmAlgParam(box, "off", "ctr"))
	var nodes []*dgmBoxNode
	var conns []*dgmBoxNode
	for _, ch := range box.children {
		if ch.isTrans {
			conns = append(conns, ch)
		} else {
			nodes = append(nodes, ch)
		}
	}
	n := len(nodes)
	if n == 0 {
		return
	}
	perLine := int(math.Ceil(math.Sqrt(float64(n) * math.Max(inner.Width()/math.Max(inner.Height(), 1), 0.5))))
	sibSp := math.Max(dgmBoxVar(box, "sibSp", 12.0), 0)
	secSibSp := math.Max(dgmBoxVar(box, "secSibSp", 12.0), 0)
	isColFlow := flowDir == "col"
	if bkPt == "fixed" {
		if v, err := strconv.Atoi(dgmAlgParam(box, "bkPtFixedVal", "")); err == nil && v > 0 {
			perLine = v
		}
	} else if bkPt == "endcnv" {
		var itemMain float64
		if isColFlow {
			itemMain = dgmBoxVar(nodes[0], "h", 0)
			if itemMain > 1.0 {
				perLine = max(1, int(math.Floor((inner.Height()+secSibSp)/(itemMain+secSibSp))))
			}
		} else {
			itemMain = dgmBoxVar(nodes[0], "w", 0)
			if itemMain > 1.0 {
				perLine = max(1, int(math.Floor((inner.Width()+sibSp)/(itemMain+sibSp))))
			}
		}
	}
	if perLine < 1 {
		perLine = 1
	}
	if perLine > n {
		perLine = n
	}
	lines := int(math.Ceil(float64(n) / float64(perLine)))
	startRight := grDir == "tr" || grDir == "br"
	startBot := grDir == "bl" || grDir == "br"
	revAlt := contDir == "revdir"
	cols, rows := perLine, lines
	if isColFlow {
		cols, rows = lines, perLine
	}
	if cols > 1 && sibSp*float64(cols-1) > inner.Width()*0.4 {
		sibSp = inner.Width() * 0.4 / float64(cols-1)
	}
	if rows > 1 && secSibSp*float64(rows-1) > inner.Height()*0.4 {
		secSibSp = inner.Height() * 0.4 / float64(rows-1)
	}
	cellW := (inner.Width() - sibSp*float64(max(cols-1, 0))) / float64(cols)
	cellH := (inner.Height() - secSibSp*float64(max(rows-1, 0))) / float64(rows)
	for i, nd := range nodes {
		lineIdx := i / perLine
		posInLine := i % perLine
		cntInLine := perLine
		if lineIdx == lines-1 && n%perLine != 0 {
			cntInLine = n % perLine
		}
		revThis := revAlt && lineIdx%2 == 1
		effPos := posInLine
		if revThis {
			effPos = cntInLine - 1 - posInLine
		}
		var c, r int
		var offX, offY float64
		if isColFlow {
			c = lineIdx
			r = effPos
			if startRight {
				c = cols - 1 - c
			}
			if startBot {
				r = rows - 1 - r
			}
			if (offMode == "ctr" || offMode == "ctrlast") && cntInLine < perLine {
				offY = float64(perLine-cntInLine) * (cellH + secSibSp) * 0.5
			}
		} else {
			r = lineIdx
			c = effPos
			if startRight {
				c = cols - 1 - c
			}
			if startBot {
				r = rows - 1 - r
			}
			if (offMode == "ctr" || offMode == "ctrlast") && cntInLine < perLine {
				offX = float64(perLine-cntInLine) * (cellW + sibSp) * 0.5
			}
		}
		x := inner.Min.X + offX + float64(c)*(cellW+sibSp)
		y := inner.Min.Y + offY + float64(r)*(cellH+secSibSp)
		dgmLayoutBox(nd, gfxgo.RectXYWH(x, y, cellW, cellH), st)
	}
	for _, cn := range conns {
		if cn.fromBox != nil && cn.toBox != nil {
			fc, tc := cn.fromBox.rect.Center(), cn.toBox.rect.Center()
			mid := gfxgo.Pt((fc.X+tc.X)*0.5, (fc.Y+tc.Y)*0.5)
			cn.rect = gfxgo.RectXYWH(mid.X-6, mid.Y-6, 12, 12)
		}
	}
}

// dgmLayoutHier 执行DiagramML hierRoot/hierChild层次组织树布局算法(支持纵向、横向、悬挂、助手子树与内部装饰子盒)
// 入参: box 容器盒节点, rect 容器矩形, st 引擎状态
func dgmLayoutHier(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	inner := dgmBoxInsetRect(box, rect)
	hierAlign := strings.ToLower(dgmAlgParam(box, "hierAlign", "tCtrCh"))
	chDir := strings.ToLower(dgmAlgParam(box, "chDir", "horz"))
	linDir := strings.ToLower(dgmAlgParam(box, "linDir", "fromT"))
	grDir := strings.ToLower(dgmAlgParam(box, "grDir", ""))
	growDir := strings.ToLower(dgmAlgParam(box, "growDir", ""))
	isHoriz := linDir == "froml" || linDir == "fromr" || growDir == "tr" || growDir == "br" || grDir == "tr" || grDir == "br"
	isHang := strings.Contains(hierAlign, "hang") || (chDir == "vert" && !isHoriz)
	splitHierChildren := func(b *dgmBoxNode) (subs []*dgmBoxNode, innerBoxes []*dgmBoxNode) {
		if b == nil {
			return nil, nil
		}
		for _, ch := range b.children {
			if ch.isTrans {
				continue
			}
			if ch.dataNode == nil || (b.dataNode != nil && ch.dataNode == b.dataNode) {
				innerBoxes = append(innerBoxes, ch)
			} else {
				subs = append(subs, ch)
			}
		}
		return subs, innerBoxes
	}
	layoutNodeInner := func(b *dgmBoxNode, r gfxgo.Rect) {
		b.rect = r
		_, innerBoxes := splitHierChildren(b)
		if len(innerBoxes) == 0 || b.def == nil {
			return
		}
		orig := b.children
		b.children = innerBoxes
		alg := strings.ToLower(strings.TrimSpace(b.def.algType))
		if len(b.def.constrs) > 0 {
			dgmSolveConstraints(b, r, true)
		}
		switch alg {
		case "lin":
			dgmLayoutLin(b, r, st)
		case "snake":
			dgmLayoutSnake(b, r, st)
		case "cycle":
			dgmLayoutCycle(b, r, st)
		case "pyra":
			dgmLayoutPyra(b, r, st)
		default:
			dgmLayoutComposite(b, r, st)
		}
		b.children = orig
	}
	var contentKids []*dgmBoxNode
	for _, ch := range box.children {
		if !ch.isTrans {
			contentKids = append(contentKids, ch)
		}
	}
	if len(contentKids) == 0 {
		return
	}
	defHasForEach := func(nd *dgmLayoutNode) bool {
		if nd == nil {
			return false
		}
		for _, it := range nd.items {
			if it.kind == "forEach" {
				return true
			}
		}
		return false
	}
	var ensureDataTree func(b *dgmBoxNode, depth int)
	ensureDataTree = func(b *dgmBoxNode, depth int) {
		if b == nil || b.dataNode == nil || depth > 8 || len(b.dataNode.children) == 0 {
			return
		}
		subs, innerBoxes := splitHierChildren(b)
		if len(subs) > 0 {
			for _, sb := range subs {
				ensureDataTree(sb, depth+1)
			}
			return
		}
		canReuseDef := b.def != nil && len(innerBoxes) > 0 && !defHasForEach(b.def) && !strings.EqualFold(b.def.algType, "hierRoot") && !strings.EqualFold(b.def.algType, "hierChild")
		for idx, chData := range b.dataNode.children {
			if smartArtLimitsBoxExceeded(st.limits, max(st.boxCount, len(st.allBoxes))) {
				return
			}
			var chBox *dgmBoxNode
			if canReuseDef {
				chBox = dgmInstantiateNode(b.def, b, chData, st.docRoot, idx+1, len(b.dataNode.children), b.scopeVars, depth+1, st)
			}
			if chBox == nil {
				if smartArtLimitsBoxExceeded(st.limits, max(st.boxCount, len(st.allBoxes))) {
					return
				}
				lbl := "node" + strconv.Itoa(min(depth+1, 2))
				if chData.kind == "asst" {
					lbl = "asst"
				}
				chDef := &dgmLayoutNode{
					name:      b.def.name,
					styleLbl:  lbl,
					algType:   "tx",
					shapeType: b.def.shapeType,
				}
				if chDef.shapeType == "" || chDef.shapeType == "none" {
					chDef.shapeType = "roundRect"
				}
				chBox = &dgmBoxNode{
					def:       chDef,
					dataNode:  chData,
					presNodes: []*smartArtDataNode{chData},
					scopeVars: b.scopeVars,
					vars:      make(map[string]float64),
					sibIdx:    idx,
					sibCount:  len(b.dataNode.children),
					depth:     depth + 1,
					parent:    b,
				}
				st.boxCount++
				st.allBoxes = append(st.allBoxes, chBox)
			} else {
				chBox.depth = depth + 1
				chBox.sibIdx = idx
				chBox.sibCount = len(b.dataNode.children)
			}
			b.children = append(b.children, chBox)
			ensureDataTree(chBox, depth+1)
		}
	}
	if strings.EqualFold(box.def.algType, "hierRoot") {
		for _, ck := range contentKids {
			ensureDataTree(ck, ck.depth)
		}
	}
	depthMemo := make(map[*dgmBoxNode]int)
	weightIncMemo := make(map[*dgmBoxNode]float64)
	weightRegMemo := make(map[*dgmBoxNode]float64)
	rowSpanMemo := make(map[*dgmBoxNode]int)
	visiting := make(map[*dgmBoxNode]bool)
	var treeDepth func(b *dgmBoxNode, depth int) (int, bool, bool)
	treeDepth = func(b *dgmBoxNode, depth int) (int, bool, bool) {
		if b == nil {
			return 0, false, false
		}
		if smartArtLimitsDepthExceeded(st.limits, depth) {
			return 0, true, false
		}
		if v, ok := depthMemo[b]; ok {
			return v, false, false
		}
		if visiting[b] {
			return 0, false, true
		}
		visiting[b] = true
		subs, _ := splitHierChildren(b)
		best := 0
		trunc := false
		cycle := false
		for _, ch := range subs {
			d, ct, cc := treeDepth(ch, depth+1)
			if d > best {
				best = d
			}
			if ct {
				trunc = true
			}
			if cc {
				cycle = true
			}
		}
		delete(visiting, b)
		res := best + 1
		if !cycle && (!trunc || depth == 0) {
			depthMemo[b] = res
		}
		return res, trunc, cycle
	}
	var leafWeight func(b *dgmBoxNode, includeAsst bool, depth int) (float64, bool, bool)
	leafWeight = func(b *dgmBoxNode, includeAsst bool, depth int) (float64, bool, bool) {
		if b == nil {
			return 1, false, false
		}
		if smartArtLimitsDepthExceeded(st.limits, depth) {
			return 1, true, false
		}
		memo := weightRegMemo
		if includeAsst {
			memo = weightIncMemo
		}
		if v, ok := memo[b]; ok {
			return v, false, false
		}
		if visiting[b] {
			return 1, false, true
		}
		visiting[b] = true
		subs, _ := splitHierChildren(b)
		sum := 0.0
		trunc := false
		cycle := false
		for _, ch := range subs {
			if !includeAsst && ch.dataNode != nil && ch.dataNode.kind == "asst" {
				continue
			}
			w, ct, cc := leafWeight(ch, includeAsst, depth+1)
			sum += w
			if ct {
				trunc = true
			}
			if cc {
				cycle = true
			}
		}
		delete(visiting, b)
		if sum <= 0 {
			sum = 1
		}
		if !cycle && (!trunc || depth == 0) {
			memo[b] = sum
		}
		return sum, trunc, cycle
	}
	var hierRowSpan func(b *dgmBoxNode, depth int) (int, bool, bool)
	hierRowSpan = func(b *dgmBoxNode, depth int) (int, bool, bool) {
		if b == nil {
			return 0, false, false
		}
		if smartArtLimitsDepthExceeded(st.limits, depth) {
			return 0, true, false
		}
		if v, ok := rowSpanMemo[b]; ok {
			return v, false, false
		}
		if visiting[b] {
			return 0, false, true
		}
		visiting[b] = true
		subs, _ := splitHierChildren(b)
		asstRows := 0
		regRows := 0
		trunc := false
		cycle := false
		for _, ch := range subs {
			d, ct, cc := hierRowSpan(ch, depth+1)
			if ch.dataNode != nil && ch.dataNode.kind == "asst" {
				if d > asstRows {
					asstRows = d
				}
			} else if d > regRows {
				regRows = d
			}
			if ct {
				trunc = true
			}
			if cc {
				cycle = true
			}
		}
		delete(visiting, b)
		res := 1 + asstRows + regRows
		if !cycle && (!trunc || depth == 0) {
			rowSpanMemo[b] = res
		}
		return res, trunc, cycle
	}
	getLeafWeight := func(b *dgmBoxNode, includeAsst bool) float64 {
		w, _, _ := leafWeight(b, includeAsst, 0)
		return w
	}
	getRowSpan := func(b *dgmBoxNode) int {
		sp, _, _ := hierRowSpan(b, 0)
		return sp
	}
	maxD := 1
	for _, ck := range contentKids {
		if d, _, _ := treeDepth(ck, 0); d > maxD {
			maxD = d
		}
	}
	sibSp := math.Max(dgmBoxVar(box, "sibSp", 10.0), 0)
	secSibSp := math.Max(dgmBoxVar(box, "secSibSp", 14.0), 0)
	if isHoriz {
		fromRight := linDir == "fromr" || (linDir != "froml" && (growDir == "tr" || growDir == "br" || grDir == "tr" || grDir == "br"))
		fromBottom := growDir == "br" || grDir == "br"
		colW, gapX := smartArtFitAxisSlots(inner.Width(), maxD, math.Min(secSibSp, inner.Width()*0.08), 0.30)
		gapY := math.Min(sibSp, inner.Height()*0.06)
		totW := 0.0
		for _, ck := range contentKids {
			totW += getLeafWeight(ck, true)
		}
		placedH := make(map[*dgmBoxNode]bool)
		var placeH func(b *dgmBoxNode, col int, y0, y1 float64)
		placeH = func(b *dgmBoxNode, col int, y0, y1 float64) {
			if b == nil || smartArtLimitsDepthExceeded(st.limits, col) || placedH[b] {
				return
			}
			placedH[b] = true
			effCol := col
			if fromRight {
				effCol = maxD - 1 - col
			}
			x := inner.Min.X + float64(effCol)*(colW+gapX)
			kids, _ := splitHierChildren(b)
			spanY := math.Max(y1-y0, 1.0)
			boxH := math.Min(spanY, math.Max(math.Min(22.0, spanY), spanY*0.78))
			if len(kids) > 0 {
				boxH = math.Min(boxH, math.Max(math.Min(24.0, spanY), inner.Height()/float64(max(int(totW), 2))*0.85))
			}
			boxH = math.Max(boxH, 1.0)
			cy := (y0 + y1) * 0.5
			layoutNodeInner(b, gfxgo.RectXYWH(x, cy-boxH*0.5, colW, boxH))
			if len(kids) == 0 {
				return
			}
			subTot := 0.0
			kidWeights := make([]float64, len(kids))
			for ki, k := range kids {
				w := getLeafWeight(k, true)
				kidWeights[ki] = w
				subTot += w
			}
			localGapY := gapY
			if len(kids) > 1 && localGapY*float64(len(kids)-1) > spanY*0.30 {
				localGapY = (spanY * 0.30) / float64(len(kids)-1)
			}
			usable := math.Max(spanY-localGapY*float64(max(len(kids)-1, 0)), 1.0)
			if fromBottom {
				curY := y1
				for ki, k := range kids {
					h := math.Max(usable*(kidWeights[ki]/math.Max(subTot, 1)), 1.0)
					placeH(k, col+1, curY-h, curY)
					st.connPairs = append(st.connPairs, [2]*dgmBoxNode{b, k})
					curY -= h + localGapY
				}
				return
			}
			curY := y0
			for ki, k := range kids {
				h := math.Max(usable*(kidWeights[ki]/math.Max(subTot, 1)), 1.0)
				placeH(k, col+1, curY, curY+h)
				st.connPairs = append(st.connPairs, [2]*dgmBoxNode{b, k})
				curY += h + localGapY
			}
		}
		topGapY := gapY
		if len(contentKids) > 1 && topGapY*float64(len(contentKids)-1) > inner.Height()*0.30 {
			topGapY = (inner.Height() * 0.30) / float64(len(contentKids)-1)
		}
		usable := math.Max(inner.Height()-topGapY*float64(max(len(contentKids)-1, 0)), 1.0)
		if fromBottom {
			curY := inner.Max.Y
			for _, ck := range contentKids {
				w := getLeafWeight(ck, true)
				h := math.Max(usable*(w/math.Max(totW, 1)), 1.0)
				placeH(ck, 0, curY-h, curY)
				curY -= h + topGapY
			}
			return
		}
		curY := inner.Min.Y
		for _, ck := range contentKids {
			w := getLeafWeight(ck, true)
			h := math.Max(usable*(w/math.Max(totW, 1)), 1.0)
			placeH(ck, 0, curY, curY+h)
			curY += h + topGapY
		}
		return
	}
	if isHang {
		var flat []*dgmBoxNode
		seenFlat := make(map[*dgmBoxNode]bool)
		var collectFlat func(b *dgmBoxNode, d int)
		collectFlat = func(b *dgmBoxNode, d int) {
			if b == nil || smartArtLimitsDepthExceeded(st.limits, d) || seenFlat[b] {
				return
			}
			seenFlat[b] = true
			b.depth = d
			flat = append(flat, b)
			subs, _ := splitHierChildren(b)
			for _, ch := range subs {
				collectFlat(ch, d+1)
			}
		}
		for _, ck := range contentKids {
			collectFlat(ck, 0)
		}
		rowH, gapY := smartArtFitAxisSlots(inner.Height(), max(len(flat), 1), math.Min(sibSp, inner.Height()*0.05), 0.30)
		for i, nd := range flat {
			indent := math.Min(float64(nd.depth)*24.0, inner.Width()*0.45)
			w := math.Max(inner.Width()-indent, math.Min(24.0, math.Max(inner.Width(), 1.0)))
			layoutNodeInner(nd, gfxgo.RectXYWH(inner.Min.X+indent, inner.Min.Y+float64(i)*(rowH+gapY), w, rowH))
			if nd.parent != nil && nd.parent != box {
				st.connPairs = append(st.connPairs, [2]*dgmBoxNode{nd.parent, nd})
			}
		}
		return
	}
	levels := 1
	for _, ck := range contentKids {
		if sp := getRowSpan(ck); sp > levels {
			levels = sp
		}
	}
	gapX := math.Min(sibSp, inner.Width()*0.05)
	rowH, gapY := smartArtFitAxisSlots(inner.Height(), max(levels, 1), math.Min(secSibSp, inner.Height()*0.08), 0.30)
	totW := 0.0
	for _, ck := range contentKids {
		totW += getLeafWeight(ck, false)
	}
	placedV := make(map[*dgmBoxNode]bool)
	var placeV func(b *dgmBoxNode, row, depth int, x0, x1 float64)
	placeV = func(b *dgmBoxNode, row, depth int, x0, x1 float64) {
		if b == nil || smartArtLimitsDepthExceeded(st.limits, depth) || placedV[b] {
			return
		}
		placedV[b] = true
		subs, _ := splitHierChildren(b)
		var regular, assts []*dgmBoxNode
		for _, ch := range subs {
			if ch.dataNode != nil && ch.dataNode.kind == "asst" {
				assts = append(assts, ch)
			} else {
				regular = append(regular, ch)
			}
		}
		y := inner.Min.Y + float64(row)*(rowH+gapY)
		spanX := math.Max(x1-x0, 1.0)
		bw := math.Min(spanX, math.Max(math.Min(40.0, spanX), spanX*0.86))
		if len(regular) > 0 {
			bw = math.Min(bw, inner.Width()/math.Max(math.Min(totW, 3.0), 1.5))
		}
		bw = math.Max(bw, 1.0)
		cx := (x0 + x1) * 0.5
		layoutNodeInner(b, gfxgo.RectXYWH(cx-bw*0.5, y, bw, rowH))
		nextRow := row + 1
		if len(assts) > 0 {
			asstSpan := 1
			for _, ab := range assts {
				if sp := getRowSpan(ab); sp > asstSpan {
					asstSpan = sp
				}
			}
			asstY := inner.Min.Y + float64(nextRow)*(rowH+gapY)
			asstAreaX0 := math.Min(cx+8.0, inner.Max.X-math.Min(30.0, inner.Width()*0.5))
			asstAreaX1 := math.Max(x1, asstAreaX0+math.Min(30.0, inner.Width()*0.5))
			if asstAreaX1 > inner.Max.X {
				asstAreaX1 = inner.Max.X
			}
			asstSlotW, asstGapX := smartArtFitAxisSlots(math.Max(asstAreaX1-asstAreaX0, 1.0), len(assts), gapX, 0.30)
			for ai, ab := range assts {
				ax0 := asstAreaX0 + float64(ai)*(asstSlotW+asstGapX)
				ax1 := math.Min(ax0+asstSlotW, inner.Max.X)
				if ax1 <= ax0+1.0 {
					ax0 = math.Max(inner.Min.X, inner.Max.X-asstSlotW)
					ax1 = inner.Max.X
				}
				abSubs, _ := splitHierChildren(ab)
				if len(abSubs) > 0 {
					placeV(ab, nextRow, depth+1, ax0, ax1)
				} else {
					asstW := math.Max(math.Min(bw*0.92, math.Max(ax1-ax0, 1.0)), 1.0)
					layoutNodeInner(ab, gfxgo.RectXYWH(ax0, asstY, asstW, math.Max(rowH*0.86, 1.0)))
				}
				st.connPairs = append(st.connPairs, [2]*dgmBoxNode{b, ab})
			}
			nextRow += asstSpan
		}
		if len(regular) == 0 {
			return
		}
		subTot := 0.0
		regWeights := make([]float64, len(regular))
		for ki, k := range regular {
			w := getLeafWeight(k, false)
			regWeights[ki] = w
			subTot += w
		}
		localGapX := gapX
		if len(regular) > 1 && localGapX*float64(len(regular)-1) > spanX*0.30 {
			localGapX = (spanX * 0.30) / float64(len(regular)-1)
		}
		curX := x0
		usable := math.Max(spanX-localGapX*float64(max(len(regular)-1, 0)), 1.0)
		for ki, k := range regular {
			sw := math.Max(usable*(regWeights[ki]/math.Max(subTot, 1)), 1.0)
			placeV(k, nextRow, depth+1, curX, curX+sw)
			st.connPairs = append(st.connPairs, [2]*dgmBoxNode{b, k})
			curX += sw + localGapX
		}
	}
	topGapX := gapX
	if len(contentKids) > 1 && topGapX*float64(len(contentKids)-1) > inner.Width()*0.30 {
		topGapX = (inner.Width() * 0.30) / float64(len(contentKids)-1)
	}
	curX := inner.Min.X
	usable := math.Max(inner.Width()-topGapX*float64(max(len(contentKids)-1, 0)), 1.0)
	for _, ck := range contentKids {
		w := getLeafWeight(ck, false)
		sw := math.Max(usable*(w/math.Max(totW, 1)), 1.0)
		placeV(ck, 0, 0, curX, curX+sw)
		curX += sw + topGapX
	}
}

// dgmLayoutCycle 执行DiagramML cycle(循环/放射)算法，支持stAng、spanAng与ctrShpMap(fNode/none)
// 入参: box 容器盒节点, rect 容器矩形, st 引擎状态
func dgmLayoutCycle(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	inner := dgmBoxInsetRect(box, rect)
	stAngDeg := 0.0
	if v, err := strconv.ParseFloat(dgmAlgParam(box, "stAng", "0"), 64); err == nil && !math.IsNaN(v) && !math.IsInf(v, 0) {
		stAngDeg = v
	}
	spanAngDeg := 360.0
	if v, err := strconv.ParseFloat(dgmAlgParam(box, "spanAng", "360"), 64); err == nil && !math.IsNaN(v) && !math.IsInf(v, 0) && math.Abs(v) > 1 {
		spanAngDeg = v
	}
	ctrMap := strings.ToLower(dgmAlgParam(box, "ctrShpMap", "none"))
	var nodes, conns []*dgmBoxNode
	for _, ch := range box.children {
		if ch.isTrans {
			conns = append(conns, ch)
		} else {
			nodes = append(nodes, ch)
		}
	}
	n := len(nodes)
	if n == 0 {
		return
	}
	cx, cy := inner.Center().X, inner.Center().Y
	minDim := math.Max(math.Min(inner.Width(), inner.Height()), 0)
	if ctrMap == "fnode" && n >= 2 {
		centerR := minDim * 0.19
		satCount := n - 1
		satR := math.Min(minDim*0.145, (minDim*0.33*math.Pi)/math.Max(float64(satCount)*1.2, 1.0))
		orbitR := math.Max(minDim*0.5-satR-4.0, 0)
		dgmLayoutBox(nodes[0], gfxgo.RectXYWH(cx-centerR, cy-centerR, centerR*2, centerR*2), st)
		for i := 1; i < n; i++ {
			ang := (stAngDeg - 90.0 + spanAngDeg*float64(i-1)/float64(satCount)) * math.Pi / 180.0
			sx := cx + orbitR*math.Cos(ang)
			sy := cy + orbitR*math.Sin(ang)
			dgmLayoutBox(nodes[i], gfxgo.RectXYWH(sx-satR, sy-satR, satR*2, satR*2), st)
			st.connPairs = append(st.connPairs, [2]*dgmBoxNode{nodes[0], nodes[i]})
		}
		for _, cn := range conns {
			if cn.fromBox != nil && cn.toBox != nil {
				fc, tc := cn.fromBox.rect.Center(), cn.toBox.rect.Center()
				cn.rect = gfxgo.RectXYWH((fc.X+tc.X)*0.5-5, (fc.Y+tc.Y)*0.5-5, 10, 10)
			}
		}
		return
	}
	nodeR := math.Min(minDim*0.17, (minDim*0.32*math.Pi)/math.Max(float64(n)*1.3, 1.0))
	nodeW := nodeR * 2.0
	nodeH := nodeR * 2.0
	if cw := dgmBoxVar(nodes[0], "w", 0); cw > 1.0 {
		if ch := dgmBoxVar(nodes[0], "h", 0); ch > 1.0 {
			ar := cw / ch
			if ar >= 1.0 {
				nodeW = math.Min(cw, math.Max(nodeR*2.4, minDim*0.36))
				nodeH = math.Max(nodeW/ar, 12.0)
			} else {
				nodeH = math.Min(ch, math.Max(nodeR*2.4, minDim*0.36))
				nodeW = math.Max(nodeH*ar, 12.0)
			}
		} else if cw*0.5 < nodeR {
			nodeR = math.Max(cw*0.5, 12.0)
			nodeW, nodeH = nodeR*2.0, nodeR*2.0
		}
	}
	orbitRX := math.Max(math.Max(inner.Width()*0.5-nodeW*0.5-4.0, nodeW*0.3), 0)
	orbitRY := math.Max(math.Max(inner.Height()*0.5-nodeH*0.5-4.0, nodeH*0.3), 0)
	orbitR := math.Min(orbitRX, orbitRY)
	denom := float64(n)
	if math.Abs(spanAngDeg) < 359.0 && n > 1 {
		denom = float64(n - 1)
	}
	for i, nd := range nodes {
		ang := (stAngDeg - 90.0 + spanAngDeg*float64(i)/denom) * math.Pi / 180.0
		nx := cx + orbitR*math.Cos(ang)
		ny := cy + orbitR*math.Sin(ang)
		dgmLayoutBox(nd, gfxgo.RectXYWH(nx-nodeW*0.5, ny-nodeH*0.5, nodeW, nodeH), st)
	}
	for _, cn := range conns {
		if cn.fromBox != nil && cn.toBox != nil {
			fc, tc := cn.fromBox.rect.Center(), cn.toBox.rect.Center()
			cn.rect = gfxgo.RectXYWH((fc.X+tc.X)*0.5-6, (fc.Y+tc.Y)*0.5-6, 12, 12)
		}
	}
}

// dgmLayoutPyra 执行DiagramML pyra(金字塔/漏斗梯形)算法，支持linDir(fromT正金字塔/fromB倒金字塔)
// 入参: box 容器盒节点, rect 容器矩形, st 引擎状态
func dgmLayoutPyra(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	inner := dgmBoxInsetRect(box, rect)
	dir := strings.ToLower(dgmAlgParam(box, "linDir", "fromT"))
	inverted := dir == "fromb"
	var nodes []*dgmBoxNode
	for _, ch := range box.children {
		if !ch.isTrans {
			nodes = append(nodes, ch)
		}
	}
	n := len(nodes)
	if n == 0 {
		return
	}
	gap := math.Max(dgmBoxVar(box, "sibSp", 3.0), 0)
	if n > 1 && gap*float64(n-1) > inner.Height()*0.25 {
		gap = inner.Height() * 0.25 / float64(n-1)
	}
	layerH := (inner.Height() - gap*float64(max(n-1, 0))) / float64(n)
	cx := inner.Center().X
	for i, nd := range nodes {
		t0 := float64(i) / float64(n)
		t1 := float64(i+1) / float64(n)
		var topW, botW float64
		if inverted {
			topW = inner.Width() * (1.0 - t0*0.72)
			botW = inner.Width() * (1.0 - t1*0.72)
		} else {
			topW = inner.Width() * (0.14 + t0*0.86)
			botW = inner.Width() * (0.14 + t1*0.86)
		}
		if !inverted && i == 0 && n > 1 {
			topW = inner.Width() * 0.08
		}
		y0 := inner.Min.Y + float64(i)*(layerH+gap)
		maxW := math.Max(topW, botW)
		nd.isPyra = true
		nd.pyraTopW = topW
		nd.pyraBotW = botW
		dgmLayoutBox(nd, gfxgo.RectXYWH(cx-maxW*0.5, y0, maxW, layerH), st)
	}
}

// dgmLayoutComposite 执行DiagramML composite(复合自由定位容器)算法，依据lOff/tOff/rOff/bOff/w/h约束精确排布子项
// 入参: box 容器盒节点, rect 容器矩形, st 引擎状态
func dgmLayoutComposite(box *dgmBoxNode, rect gfxgo.Rect, st *dgmEngineState) {
	if len(box.children) == 0 {
		return
	}
	inner := dgmBoxInsetRect(box, rect)
	var nodes []*dgmBoxNode
	for _, ch := range box.children {
		if !ch.isTrans {
			nodes = append(nodes, ch)
		}
	}
	n := len(nodes)
	if n == 0 {
		return
	}
	hasExplicit := false
	for _, ch := range nodes {
		for _, k := range []string{"lOff", "tOff", "rOff", "bOff", "w", "h", "ctrX", "ctrY", "l", "t", "r", "b"} {
			if _, ok := ch.vars[k]; ok {
				hasExplicit = true
				break
			}
		}
		if hasExplicit {
			break
		}
	}
	if !hasExplicit && st.layoutKind == smartArtLayoutVenn {
		cx, cy := inner.Center().X, inner.Center().Y
		r := math.Min(inner.Width(), inner.Height()) * 0.30
		orb := r * 0.52
		for i, ch := range nodes {
			ang := -math.Pi/2 + 2*math.Pi*float64(i)/float64(n)
			px, py := cx+orb*math.Cos(ang), cy+orb*math.Sin(ang)
			if n == 1 {
				px, py = cx, cy
			}
			dgmLayoutBox(ch, gfxgo.RectXYWH(px-r, py-r, r*2, r*2), st)
		}
		return
	}
	if !hasExplicit && st.layoutKind == smartArtLayoutBullseye {
		cx, cy := inner.Center().X, inner.Center().Y
		outerR := math.Min(inner.Width(), inner.Height()) * 0.48
		for i, ch := range nodes {
			r := outerR * float64(n-i) / float64(n)
			ringCY := cy + (outerR-r)*0.36
			dgmLayoutBox(ch, gfxgo.RectXYWH(cx-r, ringCY-r, r*2, r*2), st)
			if i == n-1 {
				ch.textRect = gfxgo.RectXYWH(cx-r*0.76, ringCY-r*0.64, r*1.52, r*1.28)
			} else {
				nextR := outerR * float64(n-i-1) / float64(n)
				nextTop := cy + (outerR-nextR)*0.36 - nextR
				curTop := ringCY - r
				bandH := math.Max(nextTop-curTop-2.0, 8.0)
				bandMidY := curTop + 1.0 + bandH*0.5
				dy := math.Abs(bandMidY - ringCY)
				chordHalf := math.Sqrt(math.Max(r*r-dy*dy, 16.0))
				ch.textRect = gfxgo.RectXYWH(cx-chordHalf*0.86, curTop+1.0, chordHalf*1.72, bandH)
			}
		}
		return
	}
	if !hasExplicit {
		rowH, gap := smartArtFitAxisSlots(inner.Height(), n, 4.0, 0.30)
		w := math.Max(inner.Width(), 1.0)
		for i, ch := range nodes {
			dgmLayoutBox(ch, gfxgo.RectXYWH(inner.Min.X, inner.Min.Y+float64(i)*(rowH+gap), w, rowH), st)
		}
		return
	}
	for _, ch := range nodes {
		lOff, hasL := ch.vars["lOff"]
		if !hasL {
			lOff, hasL = ch.vars["l"]
		}
		tOff, hasT := ch.vars["tOff"]
		if !hasT {
			tOff, hasT = ch.vars["t"]
		}
		rOff, hasR := ch.vars["rOff"]
		bOff, hasB := ch.vars["bOff"]
		rEdge, hasREdge := ch.vars["r"]
		bEdge, hasBEdge := ch.vars["b"]
		ctrX, hasCtrX := ch.vars["ctrX"]
		ctrY, hasCtrY := ch.vars["ctrY"]
		cw, hasW := ch.vars["w"]
		chH, hasH := ch.vars["h"]
		if !hasW {
			if hasL && hasREdge && rEdge > lOff {
				cw, hasW = rEdge-lOff, true
			} else if hasL && hasR {
				cw, hasW = math.Max(inner.Width()-lOff-rOff, 4.0), true
			} else if hasREdge && !hasL {
				cw, hasW = math.Max(rEdge, 4.0), true
			}
		}
		if !hasH {
			if hasT && hasBEdge && bEdge > tOff {
				chH, hasH = bEdge-tOff, true
			} else if hasT && hasB {
				chH, hasH = math.Max(inner.Height()-tOff-bOff, 4.0), true
			} else if hasBEdge && !hasT {
				chH, hasH = math.Max(bEdge, 4.0), true
			}
		}
		if !hasW && hasH && chH > 0 {
			if ar, ok := ch.vars["ar"]; ok && ar > 1e-4 {
				cw, hasW = chH*ar, true
			} else if warh, ok := ch.vars["wArH"]; ok && warh > 1e-4 {
				cw, hasW = chH*warh, true
			}
		}
		if !hasH && hasW && cw > 0 {
			if ar, ok := ch.vars["ar"]; ok && ar > 1e-4 {
				chH, hasH = cw/ar, true
			} else if harh, ok := ch.vars["hArH"]; ok && harh > 1e-4 {
				chH, hasH = cw*harh, true
			}
		}
		if !hasW {
			if hasR {
				cw = math.Max(inner.Width()-lOff-rOff, 4.0)
			} else {
				cw = math.Max(inner.Width()-lOff, 4.0)
			}
		}
		if !hasH {
			if hasB {
				chH = math.Max(inner.Height()-tOff-bOff, 4.0)
			} else {
				chH = math.Max(inner.Height()-tOff, 4.0)
			}
		}
		if !hasL {
			if hasCtrX {
				lOff = ctrX - cw*0.5
			} else if hasR {
				lOff = inner.Width() - rOff - cw
			} else if hasREdge {
				lOff = rEdge - cw
			} else {
				lOff = 0
			}
		}
		if !hasT {
			if hasCtrY {
				tOff = ctrY - chH*0.5
			} else if hasB {
				tOff = inner.Height() - bOff - chH
			} else if hasBEdge {
				tOff = bEdge - chH
			} else {
				tOff = 0
			}
		}
		if lOff < 0 {
			lOff = 0
		}
		if tOff < 0 {
			tOff = 0
		}
		if lOff+cw > inner.Width()+1e-3 && cw > 0 {
			scale := inner.Width() / math.Max(lOff+cw, 1e-6)
			lOff *= scale
			cw *= scale
		}
		if tOff+chH > inner.Height()+1e-3 && chH > 0 {
			scale := inner.Height() / math.Max(tOff+chH, 1e-6)
			tOff *= scale
			chH *= scale
		}
		dgmLayoutBox(ch, gfxgo.RectXYWH(inner.Min.X+lOff, inner.Min.Y+tOff, math.Max(cw, 2.0), math.Max(chH, 2.0)), st)
	}
}

// dgmBoxTextRect 返回盒节点用于文本排版与溢出测量的有效矩形(优先使用环形避让textRect)
// 入参: b 目标盒节点
// 返回: gfxgo.Rect 文本排版矩形
func dgmBoxTextRect(b *dgmBoxNode) gfxgo.Rect {
	if b == nil {
		return gfxgo.Rect{}
	}
	if b.textRect.Width() > 2 && b.textRect.Height() > 2 {
		return b.textRect
	}
	return b.rect
}

// dgmBoxBuildTextBody 根据盒节点的presNodes、富文本<dgm:t>及约束字号构建待渲染文本框
// 入参: b 目标盒节点, st 引擎状态
// 返回: *smartArtTextBody 构建的富文本框指针，无文本返回nil
func dgmBoxBuildTextBody(b *dgmBoxNode, st *dgmEngineState) *smartArtTextBody {
	if b == nil || b.def == nil || b.isTrans {
		return nil
	}
	alg := strings.ToLower(strings.TrimSpace(b.def.algType))
	if alg == "sp" || alg == "conn" {
		return nil
	}
	if alg != "tx" && len(b.presNodes) == 0 {
		return nil
	}
	if alg != "tx" && (b.def.presOf == nil || (b.def.presOf.axis == "" && b.def.presOf.ptType == "")) {
		return nil
	}
	if len(b.children) > 0 && alg != "tx" {
		return nil
	}
	tr := dgmBoxTextRect(b)
	primSz := dgmBoxFontSize(b, false, math.Min(12.0, math.Max(6.0, tr.Height()*0.26)))
	secSz := dgmBoxFontSize(b, true, math.Max(4.5, primSz*0.84))
	txAnchor := strings.ToLower(dgmAlgParam(b, "txAnchorHorz", dgmAlgParam(b, "parTxLTRAlign", "ctr")))
	alignCenter := txAnchor != "l" && txAnchor != "left" && txAnchor != "r" && txAnchor != "right"
	vAnchor := "ctr"
	switch strings.ToLower(dgmAlgParam(b, "txAnchorVert", "mid")) {
	case "t", "top":
		vAnchor = "t"
	case "b", "bot", "bottom":
		vAnchor = "b"
	}
	lPad := math.Max(dgmBoxVar(b, "begPad", 4.0), 1.0)
	rPad := math.Max(dgmBoxVar(b, "endPad", 4.0), 1.0)
	tPad := math.Max(dgmBoxVar(b, "tPad", 3.0), 1.0)
	bPad := math.Max(dgmBoxVar(b, "bPad", 3.0), 1.0)
	if len(b.presNodes) > 0 {
		primary := b.presNodes[0]
		includeKids := len(b.presNodes) > 1
		if len(b.presNodes) == 1 && b.def.presOf != nil && strings.Contains(strings.ToLower(b.def.presOf.axis), "des") {
			includeKids = true
		}
		if includeKids && len(b.presNodes) > 1 {
			var allParas []smartArtTextPara
			defAlign := "l"
			if alignCenter {
				defAlign = "ctr"
			} else if txAnchor == "r" || txAnchor == "right" {
				defAlign = "r"
			}
			for pi, pn := range b.presNodes {
				if pi == 0 {
					allParas = append(allParas, smartArtCloneRichParas(pn, primSz, defAlign, true, false, 0)...)
				} else {
					lvl := max(dgmNodeDepth(pn)-dgmNodeDepth(primary), 1)
					allParas = append(allParas, smartArtCloneRichParas(pn, secSz, "l", false, true, lvl)...)
				}
			}
			if len(allParas) > 0 {
				return &smartArtTextBody{lIns: lPad, tIns: tPad, rIns: rPad, bIns: bPad, anchor: vAnchor, wrap: true, paras: allParas}
			}
		}
		tb := smartArtBuildRichNodeTextBody(primary, primSz, secSz, alignCenter, includeKids)
		if tb != nil {
			tb.lIns, tb.tIns, tb.rIns, tb.bIns = lPad, tPad, rPad, bPad
			tb.anchor = vAnchor
			if txAnchor == "r" || txAnchor == "right" {
				for pi := range tb.paras {
					if !tb.paras[pi].hasAlign {
						tb.paras[pi].align = "r"
					}
				}
			}
		}
		return tb
	}
	if b.dataNode != nil && (b.dataNode.kind == "node" || b.dataNode.kind == "asst") {
		tb := smartArtBuildRichNodeTextBody(b.dataNode, primSz, secSz, alignCenter, false)
		if tb != nil {
			tb.lIns, tb.tIns, tb.rIns, tb.bIns = lPad, tPad, rPad, bPad
			tb.anchor = vAnchor
		}
		return tb
	}
	return nil
}

// dgmApplyOverflowRules 检测各文本节点内容是否溢出并按<dgm:ruleLst>规则自动缩减字号与间距并重排布局
// 入参: root 根盒节点, bounds 画布目标边界矩形, st 引擎状态
func dgmApplyOverflowRules(root *dgmBoxNode, bounds gfxgo.Rect, st *dgmEngineState) {
	if root == nil {
		return
	}
	type ownedRule struct {
		owner *dgmBoxNode
		r     dgmRule
	}
	var rules []ownedRule
	var collect func(b *dgmBoxNode)
	collect = func(b *dgmBoxNode) {
		if b == nil {
			return
		}
		if b.def != nil {
			for _, rl := range b.def.rules {
				rules = append(rules, ownedRule{owner: b, r: rl})
			}
		}
		for _, ch := range b.children {
			collect(ch)
		}
	}
	collect(root)
	dgmLayoutBox(root, bounds, st)
	if len(rules) == 0 {
		return
	}
	const mmToPt = 72.0 / 25.4
	for iter := 0; iter < 10; iter++ {
		minScale := 1.0
		for _, b := range st.allBoxes {
			tr := dgmBoxTextRect(b)
			if tr.Width() <= 4 || tr.Height() <= 4 {
				continue
			}
			tb := dgmBoxBuildTextBody(b, st)
			if tb == nil {
				continue
			}
			norm := smartArtNormalizeParas(tb, st.theme, true)
			if len(norm) == 0 {
				continue
			}
			xf := dmlTransform{X: tr.Min.X, Y: tr.Min.Y, W: tr.Width(), H: tr.Height()}
			sc := computeSmartArtTextBodyScaleForParas(tb, norm, xf, st.theme, st.fonts, 1.0)
			if sc < minScale {
				minScale = sc
			}
		}
		if minScale >= 0.99 {
			break
		}
		adjusted := false
		for _, or := range rules {
			rl := or.r
			targets := dgmCollectTargetBoxes(or.owner, rl.rFor, rl.forName, rl.ptType)
			if len(targets) == 0 {
				targets = []*dgmBoxNode{or.owner}
			}
			varKey := dgmCanonConstrType(rl.rType)
			minLimit := rl.val
			if rl.hasVal && !dgmConstrIsFontOrRatio(varKey) {
				minLimit *= mmToPt
			}
			if !rl.hasVal {
				if dgmConstrIsFontOrRatio(varKey) {
					minLimit = 5.0
				} else {
					minLimit = 1.0
				}
			}
			for _, tb := range targets {
				cur, ok := tb.vars[varKey]
				if !ok {
					if varKey == "primFontSz" {
						cur = dgmBoxFontSize(tb, false, 12.0)
					} else if varKey == "secFontSz" {
						cur = dgmBoxFontSize(tb, true, 10.0)
					} else {
						cur = 8.0
					}
				}
				var nextVal float64
				if varKey == "primFontSz" || varKey == "secFontSz" {
					nextVal = cur * math.Max(minScale, 0.72)
					if rl.hasFact && rl.fact > 0 && rl.fact < 1.0 {
						nextVal = math.Min(nextVal, cur*rl.fact)
					}
				} else {
					step := 0.65
					if rl.hasFact && rl.fact > 0 && rl.fact < 1.0 {
						step = rl.fact
					}
					nextVal = cur * step
				}
				if nextVal < minLimit {
					nextVal = minLimit
				}
				if rl.hasMax {
					maxLimit := rl.maxVal
					if !dgmConstrIsFontOrRatio(varKey) {
						maxLimit *= mmToPt
					}
					if nextVal > maxLimit {
						nextVal = maxLimit
					}
				}
				if nextVal < cur-1e-3 {
					tb.vars[varKey] = nextVal
					if tb.ruleLocked == nil {
						tb.ruleLocked = make(map[string]bool)
					}
					tb.ruleLocked[strings.ToLower(varKey)] = true
					adjusted = true
				}
			}
		}
		if !adjusted {
			break
		}
		dgmSolveConstraintsWithRoot(root, root, bounds, true)
		st.connPairs = st.connPairs[:0]
		dgmLayoutBox(root, bounds, st)
	}
}

// dgmBuildShapePath 为DiagramML<dgm:shape>构建精确绝对坐标矢量路径(支持全套DrawingML预设几何与pyra梯形)
// 入参: b 目标盒节点
// 返回: gfxgo.Path 绝对坐标闭合路径
func dgmBuildShapePath(b *dgmBoxNode) gfxgo.Path {
	r := b.rect
	if r.Width() <= 0.5 || r.Height() <= 0.5 {
		return gfxgo.Path{}
	}
	if b.isPyra {
		cx := r.Center().X
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(cx-b.pyraTopW*0.5, r.Min.Y))
		pb.LineTo(gfxgo.Pt(cx+b.pyraTopW*0.5, r.Min.Y))
		pb.LineTo(gfxgo.Pt(cx+b.pyraBotW*0.5, r.Max.Y))
		pb.LineTo(gfxgo.Pt(cx-b.pyraBotW*0.5, r.Max.Y))
		pb.Close()
		return pb.Build()
	}
	prst := strings.TrimSpace(b.def.shapeType)
	if prst == "" {
		prst = "roundRect"
	}
	p := buildPresetGeometry(prst, r.Width(), r.Height(), b.def.shapeAdjs)
	if p.Empty() {
		return smartArtRoundRectPath(r, math.Min(6.0, math.Min(r.Width(), r.Height())*0.14))
	}
	mat := gfxgo.Translate(r.Min.X, r.Min.Y)
	if math.Abs(b.def.shapeRot) > 0.1 {
		rad := b.def.shapeRot * math.Pi / 180.0
		cx, cy := r.Center().X, r.Center().Y
		mat = gfxgo.Translate(cx, cy).Mul(gfxgo.Rotate(rad)).Mul(gfxgo.Translate(-r.Width()*0.5, -r.Height()*0.5))
	}
	return p.Transform(mat)
}

// dgmConnAnchor 计算连接器在源/目标盒上的锚点坐标(支持mid/bL/bR/tL/tR/tCtr/bCtr/ctrL/ctrR/radial)
// 入参: src 源盒矩形, dst 对端盒矩形, ptMode 锚点模式
// 返回: gfxgo.Point 计算出的边缘锚点坐标
func dgmConnAnchor(src, dst gfxgo.Rect, ptMode string) gfxgo.Point {
	sc, dc := src.Center(), dst.Center()
	switch strings.ToLower(strings.TrimSpace(ptMode)) {
	case "tl":
		return gfxgo.Pt(src.Min.X, src.Min.Y)
	case "tr":
		return gfxgo.Pt(src.Max.X, src.Min.Y)
	case "bl":
		return gfxgo.Pt(src.Min.X, src.Max.Y)
	case "br":
		return gfxgo.Pt(src.Max.X, src.Max.Y)
	case "tctr", "t":
		return gfxgo.Pt(sc.X, src.Min.Y)
	case "bctr", "b":
		return gfxgo.Pt(sc.X, src.Max.Y)
	case "ctrl", "l":
		return gfxgo.Pt(src.Min.X, sc.Y)
	case "ctrr", "r":
		return gfxgo.Pt(src.Max.X, sc.Y)
	case "radial":
		dx, dy := dc.X-sc.X, dc.Y-sc.Y
		d := math.Hypot(dx, dy)
		if d > 1e-4 {
			rx, ry := src.Width()*0.5, src.Height()*0.5
			ux, uy := dx/d, dy/d
			t := 1.0 / math.Max(math.Hypot(ux/math.Max(rx, 1e-4), uy/math.Max(ry, 1e-4)), 1e-4)
			return gfxgo.Pt(sc.X+ux*t, sc.Y+uy*t)
		}
	}
	dx := dc.X - sc.X
	dy := dc.Y - sc.Y
	if math.Abs(dx) >= math.Abs(dy) {
		if dx >= 0 {
			return gfxgo.Pt(src.Max.X, sc.Y)
		}
		return gfxgo.Pt(src.Min.X, sc.Y)
	}
	if dy >= 0 {
		return gfxgo.Pt(sc.X, src.Max.Y)
	}
	return gfxgo.Pt(sc.X, src.Min.Y)
}

// dgmRenderConnector 按dim(1D/2D)、begSty/endSty/begPts/endPts/arw/routing参数渲染DiagramML conn连接器
// 入参: b 连接器盒节点, st 引擎状态, out 场景元素输出切片指针
func dgmRenderConnector(b *dgmBoxNode, st *dgmEngineState, out *[]SceneElement) {
	if b.fromBox == nil || b.toBox == nil {
		return
	}
	dim := strings.ToLower(dgmAlgParam(b, "dim", "1D"))
	begPts := dgmAlgParam(b, "begPts", "mid")
	endPts := dgmAlgParam(b, "endPts", "mid")
	p0 := dgmConnAnchor(b.fromBox.rect, b.toBox.rect, begPts)
	p1 := dgmConnAnchor(b.toBox.rect, b.fromBox.rect, endPts)
	styleLbl := b.def.styleLbl
	if styleLbl == "" {
		styleLbl = "sibTrans"
	}
	shapeT := strings.TrimSpace(b.def.shapeType)
	if !b.def.shapeHide && shapeT != "" && !strings.EqualFold(shapeT, "none") && (dim == "2d" || strings.Contains(strings.ToLower(shapeT), "arrow") || strings.EqualFold(shapeT, "chevron")) {
		dx, dy := p1.X-p0.X, p1.Y-p0.Y
		dist := math.Hypot(dx, dy)
		if dist > 2.0 {
			aw := math.Max(dist*0.86, 6.0)
			ah := math.Max(math.Min(math.Min(b.fromBox.rect.Height(), b.toBox.rect.Height())*0.36, aw*0.95), 6.0)
			if ch := dgmBoxVar(b, "h", 0); ch > 2.0 {
				ah = math.Min(ch, math.Max(b.fromBox.rect.Height()*0.6, 8.0))
			}
			geomW, geomH := aw, ah
			baseAng := 0.0
			switch strings.ToLower(shapeT) {
			case "leftarrow":
				baseAng = math.Pi
			case "uparrow":
				geomW, geomH = ah, aw
				baseAng = -math.Pi * 0.5
			case "downarrow", "updownarrow":
				geomW, geomH = ah, aw
				baseAng = math.Pi * 0.5
			}
			p := buildPresetGeometry(shapeT, geomW, geomH, b.def.shapeAdjs)
			if !p.Empty() {
				ang := math.Atan2(dy, dx) - baseAng
				mid := gfxgo.Pt((p0.X+p1.X)*0.5, (p0.Y+p1.Y)*0.5)
				mat := gfxgo.Translate(mid.X, mid.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-geomW*0.5, -geomH*0.5))
				fillP, _, stroke, _, eff := st.ctx.resolveNodeVisual(styleLbl, b.sibIdx, max(b.sibCount, 1), gfxgo.RectXYWH(mid.X-aw*0.5, mid.Y-ah*0.5, aw, ah), 0.8)
				*out = append(*out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: p.Transform(mat), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: stroke, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
				})
				return
			}
		}
	}
	begSty := strings.ToLower(dgmAlgParam(b, "begSty", "none"))
	endSty := strings.ToLower(dgmAlgParam(b, "endSty", "arr"))
	if arw := strings.ToLower(dgmAlgParam(b, "arw", "")); arw != "" {
		switch arw {
		case "none", "noarrow":
			begSty, endSty = "none", "none"
		case "rev", "beg":
			begSty, endSty = "arr", "none"
		case "both", "2d":
			begSty, endSty = "arr", "arr"
		default:
			endSty = "arr"
		}
	}
	routing := strings.ToLower(dgmAlgParam(b, "routing", "stra"))
	col, w := st.ctx.resolveConnStyle(styleLbl, b.sibIdx, b.sibCount, rgb8Color(0x59, 0x59, 0x59), 1.5)
	if routing == "curve" {
		mid := gfxgo.Pt((p0.X+p1.X)*0.5, (p0.Y+p1.Y)*0.5)
		dx, dy := p1.X-p0.X, p1.Y-p0.Y
		dist := math.Hypot(dx, dy)
		if dist > 2.0 {
			nx, ny := -dy/dist, dx/dist
			ctrl := gfxgo.Pt(mid.X+nx*dist*0.22, mid.Y+ny*dist*0.22)
			var pb gfxgo.PathBuilder
			pb.MoveTo(p0)
			pb.QuadTo(ctrl, p1)
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(col), Width: w, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			if endSty == "arr" {
				tdx, tdy := p1.X-ctrl.X, p1.Y-ctrl.Y
				td := math.Hypot(tdx, tdy)
				if td > 1e-4 {
					smartArtDrawArrow(gfxgo.Pt(p1.X-tdx/td*math.Min(dist*0.35, 10.0), p1.Y-tdy/td*math.Min(dist*0.35, 10.0)), p1, col, w, out)
				}
			}
			if begSty == "arr" {
				tdx, tdy := p0.X-ctrl.X, p0.Y-ctrl.Y
				td := math.Hypot(tdx, tdy)
				if td > 1e-4 {
					smartArtDrawArrow(gfxgo.Pt(p0.X-tdx/td*math.Min(dist*0.35, 10.0), p0.Y-tdy/td*math.Min(dist*0.35, 10.0)), p0, col, w, out)
				}
			}
			return
		}
	}
	if routing == "bend" && math.Abs(p0.Y-p1.Y) > 1.0 && math.Abs(p0.X-p1.X) > 1.0 {
		drawHeadOnly := func(from, to gfxgo.Point) gfxgo.Point {
			dx, dy := to.X-from.X, to.Y-from.Y
			dist := math.Hypot(dx, dy)
			if dist <= 1e-4 {
				return to
			}
			ux, uy := dx/dist, dy/dist
			headLen := math.Min(dist*0.55, math.Max(5.0, w*3.5))
			headW := headLen * 0.5
			baseX, baseY := to.X-ux*headLen, to.Y-uy*headLen
			nx, ny := -uy*headW, ux*headW
			var headPB gfxgo.PathBuilder
			headPB.MoveTo(to)
			headPB.LineTo(gfxgo.Pt(baseX+nx, baseY+ny))
			headPB.LineTo(gfxgo.Pt(baseX-nx, baseY-ny))
			headPB.Close()
			*out = append(*out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: headPB.Build(), Fill: SolidScenePaint(col), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
			})
			return gfxgo.Pt(to.X-ux*headLen*0.7, to.Y-uy*headLen*0.7)
		}
		midY := (p0.Y + p1.Y) * 0.5
		pts := [4]gfxgo.Point{p0, gfxgo.Pt(p0.X, midY), gfxgo.Pt(p1.X, midY), p1}
		if endSty == "arr" {
			pts[3] = drawHeadOnly(pts[2], pts[3])
		}
		if begSty == "arr" {
			pts[0] = drawHeadOnly(pts[1], pts[0])
		}
		var pb gfxgo.PathBuilder
		pb.MoveTo(pts[0])
		pb.LineTo(pts[1])
		pb.LineTo(pts[2])
		pb.LineTo(pts[3])
		*out = append(*out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(col), Width: w, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		return
	}
	if endSty == "arr" && begSty == "arr" {
		mid := gfxgo.Pt((p0.X+p1.X)*0.5, (p0.Y+p1.Y)*0.5)
		smartArtDrawArrow(mid, p1, col, w, out)
		smartArtDrawArrow(mid, p0, col, w, out)
		return
	}
	if endSty == "arr" {
		smartArtDrawArrow(p0, p1, col, w, out)
		return
	}
	if begSty == "arr" {
		smartArtDrawArrow(p1, p0, col, w, out)
		return
	}
	var pb gfxgo.PathBuilder
	pb.MoveTo(p0)
	pb.LineTo(p1)
	*out = append(*out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: pb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(col), Width: w, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
	})
}

// dgmDetectLayoutDefKind 根据layoutDef的uniqueID与title识别对应的标准SmartArt布局类别
// 入参: layoutDef 解析后的DiagramML布局定义树
// 返回: smartArtLayoutKind 识别出的布局类别枚举
func dgmDetectLayoutDefKind(layoutDef *dgmLayoutDef) smartArtLayoutKind {
	if layoutDef == nil {
		return smartArtLayoutList
	}
	for _, cand := range []string{layoutDef.uniqueID, layoutDef.title} {
		short := smartArtNormalizeLayoutShortID(cand)
		if short == "" {
			continue
		}
		if k, ok := smartArtLayoutURIMap[short]; ok {
			return k
		}
		trimmed := strings.TrimRight(short, "0123456789")
		if k, ok := smartArtLayoutURIMap[trimmed]; ok {
			return k
		}
	}
	return smartArtLayoutList
}

// renderSmartArtLayoutDefWithLimits 在给定限额下以通用DiagramML布局解释器渲染任意合法layoutDef
// 入参: layoutDef 解析后的DiagramML布局定义树, roots 顶级逻辑节点列表, ctx 样式上下文, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调, lim SmartArt限额控制对象
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtLayoutDefWithLimits(layoutDef *dgmLayoutDef, roots []*smartArtDataNode, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool), lim *smartArtLimits) []SceneElement {
	if layoutDef == nil || layoutDef.root == nil || len(roots) == 0 {
		return nil
	}
	docRoot := &smartArtDataNode{id: "{DGM-DOC}", kind: "doc", children: roots}
	for i, r := range roots {
		r.parent = docRoot
		r.ordInSib = i
	}
	st := &dgmEngineState{
		ctx:         ctx,
		theme:       theme,
		fonts:       fonts,
		resolveBlip: resolveBlip,
		layoutDef:   layoutDef,
		docRoot:     docRoot,
		bounds:      bounds,
		layoutKind:  dgmDetectLayoutDefKind(layoutDef),
		limits:      lim,
	}
	rootBox := dgmInstantiateNode(layoutDef.root, nil, docRoot, docRoot, 1, 1, nil, 0, st)
	if rootBox == nil {
		return nil
	}
	st.rootBox = rootBox
	dgmResolveNamedConns(rootBox)
	hasLeaf := false
	for _, b := range st.allBoxes {
		if b != rootBox && (b.dataNode != nil && (b.dataNode.kind == "node" || b.dataNode.kind == "asst")) {
			hasLeaf = true
			break
		}
	}
	if !hasLeaf {
		return nil
	}
	dgmSolveConstraintsWithRoot(rootBox, rootBox, bounds, false)
	dgmApplyOverflowRules(rootBox, bounds, st)
	groupScales := make(map[string]float64)
	for _, b := range st.allBoxes {
		tr := dgmBoxTextRect(b)
		if tr.Width() <= 4 || tr.Height() <= 4 {
			continue
		}
		tb := dgmBoxBuildTextBody(b, st)
		if tb == nil {
			continue
		}
		norm := smartArtNormalizeParas(tb, theme, true)
		if len(norm) == 0 {
			continue
		}
		key := b.def.name + "|" + b.def.styleLbl
		curMax, exists := groupScales[key]
		if !exists {
			curMax = 1.0
		}
		xf := dmlTransform{X: tr.Min.X, Y: tr.Min.Y, W: tr.Width(), H: tr.Height()}
		sc := computeSmartArtTextBodyScaleForParas(tb, norm, xf, theme, fonts, curMax)
		if sc < curMax {
			groupScales[key] = sc
		}
	}
	var out []SceneElement
	connCol, connW := ctx.resolveConnStyle("parTrans", 0, max(len(st.connPairs), 1), rgb8Color(0x59, 0x59, 0x59), 1.3)
	for _, pair := range st.connPairs {
		pBox, cBox := pair[0], pair[1]
		if pBox == nil || cBox == nil {
			continue
		}
		p0 := dgmConnAnchor(pBox.rect, cBox.rect, "mid")
		p1 := dgmConnAnchor(cBox.rect, pBox.rect, "mid")
		var pb gfxgo.PathBuilder
		if math.Abs(p0.X-p1.X) > 2 && math.Abs(p0.Y-p1.Y) > 2 {
			if math.Abs(p1.Y-p0.Y) >= math.Abs(p1.X-p0.X) {
				midY := (p0.Y + p1.Y) * 0.5
				pb.MoveTo(p0)
				pb.LineTo(gfxgo.Pt(p0.X, midY))
				pb.LineTo(gfxgo.Pt(p1.X, midY))
				pb.LineTo(p1)
			} else {
				midX := (p0.X + p1.X) * 0.5
				pb.MoveTo(p0)
				pb.LineTo(gfxgo.Pt(midX, p0.Y))
				pb.LineTo(gfxgo.Pt(midX, p1.Y))
				pb.LineTo(p1)
			}
		} else {
			pb.MoveTo(p0)
			pb.LineTo(p1)
		}
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(connCol), Width: connW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
	var renderBox func(b *dgmBoxNode)
	renderBox = func(b *dgmBoxNode) {
		if b == nil || b.def == nil {
			return
		}
		if b.isTrans {
			dgmRenderConnector(b, st, &out)
			return
		}
		shapeT := strings.ToLower(strings.TrimSpace(b.def.shapeType))
		drawShape := !b.def.shapeHide && shapeT != "" && shapeT != "none" && b.rect.Width() > 1 && b.rect.Height() > 1
		styleLbl := b.def.styleLbl
		if styleLbl == "" {
			styleLbl = "node" + strconv.Itoa(max(b.depth-1, 0))
		}
		colorOwner := b
		for colorOwner.parent != nil && ((b.dataNode != nil && colorOwner.parent.dataNode == b.dataNode) || (b.dataNode == nil && colorOwner.parent.def != nil && strings.EqualFold(colorOwner.parent.def.algType, "composite"))) {
			colorOwner = colorOwner.parent
		}
		idx := colorOwner.sibIdx
		tot := colorOwner.sibCount
		fillP, baseCol, stroke, textCol, eff := ctx.resolveNodeVisual(styleLbl, idx, max(tot, 1), b.rect, 1.0)
		opacity := 1.0
		if st.layoutKind == smartArtLayoutVenn {
			opacity = 0.68
		}
		if b.dataNode != nil && b.dataNode.hasSP {
			if b.dataNode.spPr.Fill.Kind == dmlFillNone {
				fillP = ScenePaint{}
				textCol = rgb8Color(0x1F, 0x1F, 0x1F)
			} else if b.dataNode.spPr.Fill.Kind != dmlFillInherit && b.dataNode.spPr.Fill.Kind != dmlFillBlip {
				if spFill := dmlFillToScenePaint(b.dataNode.spPr.Fill, b.rect, theme, ctx.clrMap, nil); spFill.Kind != ScenePaintNone {
					fillP = spFill
					switch spFill.Kind {
					case ScenePaintSolid:
						baseCol = spFill.Color
						if colorLuminance(baseCol) >= 0.62 {
							textCol = rgb8Color(0x1F, 0x1F, 0x1F)
						} else {
							textCol = gfxgo.White
						}
					case ScenePaintLinear, ScenePaintRadial, ScenePaintSweep, ScenePaintPathGradient:
						if len(spFill.Stops) > 0 {
							c0 := spFill.Stops[0].Color
							c1 := spFill.Stops[len(spFill.Stops)-1].Color
							baseCol = gfxgo.Color{R: (c0.R + c1.R) * 0.5, G: (c0.G + c1.G) * 0.5, B: (c0.B + c1.B) * 0.5, A: 1}
							if colorLuminance(baseCol) >= 0.62 {
								textCol = rgb8Color(0x1F, 0x1F, 0x1F)
							} else {
								textCol = gfxgo.White
							}
						}
					}
				}
			}
			if b.dataNode.spPr.Stroke.HasLine {
				if b.dataNode.spPr.Stroke.NoFill {
					stroke = nil
				} else if spSt := dmlStrokeToSceneStroke(b.dataNode.spPr.Stroke, b.rect, theme, ctx.clrMap, nil); spSt != nil {
					stroke = spSt
				}
			}
			if spEff := dmlEffectsToSceneEffects(b.dataNode.spPr.Effects, theme, ctx.clrMap, nil); spEff != nil {
				eff = spEff
			}
		}
		modelID := ""
		if b.dataNode != nil && (b.dataNode.kind == "node" || b.dataNode.kind == "asst") {
			modelID = b.dataNode.id
		}
		if drawShape {
			startIdx := len(out)
			if b.dataNode != nil && b.dataNode.blipRID != "" && resolveBlip != nil && (b.def.shapeBlipPhldr || strings.EqualFold(b.def.name, "image") || strings.EqualFold(b.def.name, "pic") || strings.EqualFold(b.def.name, "picture") || strings.EqualFold(b.def.name, "img")) {
				if imgBytes, imgFmt, ok := resolveBlip(b.dataNode.blipRID); ok && len(imgBytes) > 0 {
					out = append(out, SceneElement{
						Kind: SceneElementImage,
						Image: &SceneImage{
							Data:    imgBytes,
							Format:  imgFmt,
							Bounds:  b.rect,
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						},
					})
				} else {
					p := dgmBuildShapePath(b)
					out = append(out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: p, Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: stroke, Matrix: gfxgo.Identity(), Opacity: opacity, Effects: eff},
					})
				}
			} else {
				p := dgmBuildShapePath(b)
				if !p.Empty() {
					if strings.EqualFold(b.def.name, "bg") || strings.EqualFold(b.def.name, "cardBg") {
						if fillP.Kind != ScenePaintNone {
							tint := applyDMLColorMods(baseCol, []dmlColorMod{{Kind: dmlModTint, Value: 0.16}})
							fillP = SolidScenePaint(tint)
							textCol = rgb8Color(0x1F, 0x1F, 0x1F)
						}
					}
					out = append(out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: p, Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: stroke, Matrix: gfxgo.Identity(), Opacity: opacity, Effects: eff},
					})
				}
			}
			ctx.tagElems(startIdx, len(out), modelID)
		}
		tr := dgmBoxTextRect(b)
		if tb := dgmBoxBuildTextBody(b, st); tb != nil && tr.Width() > 4 && tr.Height() > 4 {
			key := b.def.name + "|" + b.def.styleLbl
			if sc, ok := groupScales[key]; ok {
				tb.maxScale = sc
			}
			if (!drawShape || fillP.Kind == ScenePaintNone) && colorLuminance(textCol) > 0.85 {
				textCol = rgb8Color(0x1F, 0x1F, 0x1F)
			}
			txStart := len(out)
			txStyle := smartArtStyleRef{fontColor: dmlColorSpec{Kind: dmlColorSRGB, RGB: textCol}}
			xf := dmlTransform{X: tr.Min.X, Y: tr.Min.Y, W: tr.Width(), H: tr.Height()}
			renderSmartArtTextBody(tb, xf, gfxgo.Identity(), txStyle, false, theme, ctx.clrMap, fonts, &out)
			ctx.tagElems(txStart, len(out), modelID)
		}
		if strings.EqualFold(b.def.chOrder, "b") {
			for i := len(b.children) - 1; i >= 0; i-- {
				renderBox(b.children[i])
			}
		} else {
			for _, ch := range b.children {
				renderBox(ch)
			}
		}
	}
	renderBox(rootBox)
	return out
}

// smartArtBuildLayoutDefXML 生成包含真实constrLst、ruleLst与标准alg树的规范ECMA-376<dgm:layoutDef>结构
// 入参: title 布局标题或短名, layoutURI 标准布局URI, kind 对应布局类型枚举
// 返回: []byte 序列化后的layoutDef XML字节切片
func smartArtBuildLayoutDefXML(title, layoutURI string, kind smartArtLayoutKind) []byte {
	algType := "lin"
	algParams := `<dgm:param type="linDir" val="fromT"/>`
	shapeType := "roundRect"
	varExtra := ""
	needSibTrans := false
	useHier := false
	useCompositeCard := false
	usePictureCard := false
	constrs := `<dgm:constrLst>` +
		`<dgm:constr type="begMarg" for="self" val="4"/>` +
		`<dgm:constr type="endMarg" for="self" val="4"/>` +
		`<dgm:constr type="tMarg" for="self" val="4"/>` +
		`<dgm:constr type="bMarg" for="self" val="4"/>` +
		`<dgm:constr type="sibSp" for="self" val="3"/>` +
		`<dgm:constr type="primFontSz" for="des" forName="node" val="12"/>` +
		`<dgm:constr type="secFontSz" for="des" forName="node" refType="primFontSz" refFor="des" refForName="node" fact="0.84"/>` +
		`</dgm:constrLst>`
	rules := `<dgm:ruleLst>` +
		`<dgm:rule type="primFontSz" for="des" forName="node" val="6" fact="0.85"/>` +
		`<dgm:rule type="secFontSz" for="des" forName="node" val="5" fact="0.85"/>` +
		`<dgm:rule type="sibSp" for="self" val="1" fact="0.65"/>` +
		`</dgm:ruleLst>`
	switch kind {
	case smartArtLayoutList:
		useCompositeCard = true
	case smartArtLayoutProcess:
		algType = "lin"
		algParams = `<dgm:param type="linDir" val="fromL"/>`
		needSibTrans = true
	case smartArtLayoutChevron:
		algType = "lin"
		algParams = `<dgm:param type="linDir" val="fromL"/>`
		shapeType = "chevron"
	case smartArtLayoutTimeline:
		algType = "lin"
		algParams = `<dgm:param type="linDir" val="fromL"/>`
		needSibTrans = true
	case smartArtLayoutSnake:
		algType = "snake"
		algParams = `<dgm:param type="grDir" val="tL"/><dgm:param type="flowDir" val="row"/><dgm:param type="contDir" val="revDir"/>`
		needSibTrans = true
		constrs = `<dgm:constrLst><dgm:constr type="begMarg" for="self" val="4"/><dgm:constr type="endMarg" for="self" val="4"/><dgm:constr type="tMarg" for="self" val="4"/><dgm:constr type="bMarg" for="self" val="4"/><dgm:constr type="sibSp" for="self" val="5"/><dgm:constr type="secSibSp" for="self" val="5"/><dgm:constr type="primFontSz" for="des" forName="node" val="11"/><dgm:constr type="secFontSz" for="des" forName="node" refType="primFontSz" refFor="des" refForName="node" fact="0.84"/></dgm:constrLst>`
	case smartArtLayoutHierarchy:
		algType = "hierRoot"
		algParams = `<dgm:param type="hierAlign" val="tCtrCh"/>`
		varExtra = `<dgm:orgChart val="1"/>`
		useHier = true
	case smartArtLayoutHorizHierarchy:
		algType = "hierRoot"
		algParams = `<dgm:param type="growDir" val="tR"/><dgm:param type="linDir" val="fromL"/>`
		useHier = true
	case smartArtLayoutHangingOrgChart:
		algType = "hierRoot"
		algParams = `<dgm:param type="hierAlign" val="lHang"/>`
		varExtra = `<dgm:orgChart val="1"/>`
		useHier = true
	case smartArtLayoutCycle:
		algType = "cycle"
		algParams = `<dgm:param type="stAng" val="0"/><dgm:param type="spanAng" val="360"/><dgm:param type="ctrShpMap" val="none"/>`
		shapeType = "ellipse"
		needSibTrans = true
	case smartArtLayoutRadial:
		algType = "cycle"
		algParams = `<dgm:param type="stAng" val="0"/><dgm:param type="spanAng" val="360"/><dgm:param type="ctrShpMap" val="fNode"/>`
		shapeType = "ellipse"
	case smartArtLayoutMatrix:
		algType = "snake"
		algParams = `<dgm:param type="grDir" val="tL"/><dgm:param type="flowDir" val="row"/><dgm:param type="contDir" val="sameDir"/><dgm:param type="bkPt" val="fixed"/><dgm:param type="bkPtFixedVal" val="2"/>`
		constrs = `<dgm:constrLst><dgm:constr type="begMarg" for="self" val="4"/><dgm:constr type="endMarg" for="self" val="4"/><dgm:constr type="tMarg" for="self" val="4"/><dgm:constr type="bMarg" for="self" val="4"/><dgm:constr type="sibSp" for="self" val="4"/><dgm:constr type="secSibSp" for="self" val="4"/><dgm:constr type="primFontSz" for="des" forName="node" val="11"/></dgm:constrLst>`
	case smartArtLayoutPyramid:
		algType = "pyra"
		algParams = `<dgm:param type="linDir" val="fromT"/>`
		shapeType = "trapezoid"
	case smartArtLayoutFunnel:
		algType = "pyra"
		algParams = `<dgm:param type="linDir" val="fromB"/>`
		shapeType = "trapezoid"
	case smartArtLayoutVenn:
		algType = "composite"
		algParams = ""
		shapeType = "ellipse"
	case smartArtLayoutBullseye:
		algType = "composite"
		algParams = ""
		shapeType = "ellipse"
	case smartArtLayoutPicture:
		algType = "lin"
		algParams = `<dgm:param type="linDir" val="fromL"/>`
		usePictureCard = true
	}
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="`...)
	buf = appendXMLEscaped(buf, layoutURI)
	buf = append(buf, `"><dgm:title val="`...)
	buf = appendXMLEscaped(buf, title)
	buf = append(buf, `"/><dgm:desc val=""/><dgm:catLst><dgm:cat type="list" pri="1000"/></dgm:catLst><dgm:layoutNode name="diagram"><dgm:varLst><dgm:dir val="norm"/>`...)
	buf = append(buf, varExtra...)
	buf = append(buf, `</dgm:varLst><dgm:alg type="`...)
	buf = append(buf, algType...)
	buf = append(buf, `">`...)
	buf = append(buf, algParams...)
	buf = append(buf, `</dgm:alg><dgm:shape type="none"/><dgm:presOf/>`...)
	buf = append(buf, constrs...)
	buf = append(buf, rules...)
	if useCompositeCard {
		buf = append(buf, `<dgm:forEach name="nodes" axis="ch" ptType="node"><dgm:layoutNode name="item"><dgm:alg type="composite"/><dgm:shape type="none"/><dgm:presOf/>`...)
		buf = append(buf, `<dgm:constrLst><dgm:constr type="w" for="ch" forName="accent" refType="w" refFor="self" fact="0.16"/><dgm:constr type="h" for="ch" forName="accent" refType="h" refFor="self" fact="1"/><dgm:constr type="lOff" for="ch" forName="node" refType="w" refFor="self" fact="0.18"/><dgm:constr type="w" for="ch" forName="node" refType="w" refFor="self" fact="0.82"/><dgm:constr type="h" for="ch" forName="node" refType="h" refFor="self" fact="1"/></dgm:constrLst>`...)
		buf = append(buf, `<dgm:layoutNode name="accent" styleLbl="node0"><dgm:alg type="sp"/><dgm:shape type="roundRect"/><dgm:presOf/></dgm:layoutNode>`...)
		buf = append(buf, `<dgm:layoutNode name="node" styleLbl="node0"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"><dgm:param type="txAnchorHorz" val="l"/></dgm:alg><dgm:shape type="roundRect"/><dgm:presOf axis="desOrSelf" ptType="node"/></dgm:layoutNode>`...)
		buf = append(buf, `</dgm:layoutNode></dgm:forEach>`...)
	} else if usePictureCard {
		buf = append(buf, `<dgm:forEach name="nodes" axis="ch" ptType="node"><dgm:layoutNode name="picCard"><dgm:alg type="composite"/><dgm:shape type="none"/><dgm:presOf/>`...)
		buf = append(buf, `<dgm:constrLst><dgm:constr type="w" for="ch" forName="image" refType="w" refFor="self" fact="1"/><dgm:constr type="h" for="ch" forName="image" refType="h" refFor="self" fact="0.66"/><dgm:constr type="tOff" for="ch" forName="node" refType="h" refFor="self" fact="0.70"/><dgm:constr type="w" for="ch" forName="node" refType="w" refFor="self" fact="1"/><dgm:constr type="h" for="ch" forName="node" refType="h" refFor="self" fact="0.30"/></dgm:constrLst>`...)
		buf = append(buf, `<dgm:layoutNode name="image" styleLbl="node0"><dgm:alg type="sp"/><dgm:shape type="roundRect" blipPhldr="1"/><dgm:presOf axis="self" ptType="node"/></dgm:layoutNode>`...)
		buf = append(buf, `<dgm:layoutNode name="node" styleLbl="node0"><dgm:alg type="tx"/><dgm:shape type="roundRect"/><dgm:presOf axis="desOrSelf" ptType="node"/></dgm:layoutNode>`...)
		buf = append(buf, `</dgm:layoutNode></dgm:forEach>`...)
	} else if useHier {
		buf = append(buf, `<dgm:forEach name="nodes" axis="ch" ptType="node"><dgm:layoutNode name="node" styleLbl="node0"><dgm:alg type="tx"/><dgm:shape type="roundRect"><dgm:adjLst/></dgm:shape><dgm:presOf axis="self" ptType="node"/></dgm:layoutNode></dgm:forEach>`...)
	} else {
		buf = append(buf, `<dgm:forEach name="nodes" axis="ch" ptType="node"><dgm:layoutNode name="node" styleLbl="node0"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/><dgm:shape type="`...)
		buf = append(buf, shapeType...)
		buf = append(buf, `"><dgm:adjLst/></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/></dgm:layoutNode>`...)
		if needSibTrans {
			hideAttr := ` hideLastTrans="true"`
			if kind == smartArtLayoutCycle {
				hideAttr = ` hideLastTrans="false"`
			}
			buf = append(buf, `<dgm:forEach name="sibTransLoop" axis="followSib" ptType="sibTrans" cnt="1"`+hideAttr+`><dgm:layoutNode name="sibTrans" styleLbl="sibTrans"><dgm:alg type="conn"><dgm:param type="begSty" val="none"/><dgm:param type="endSty" val="arr"/></dgm:alg><dgm:shape type="rightArrow"/><dgm:presOf/></dgm:layoutNode></dgm:forEach>`...)
		}
		buf = append(buf, `</dgm:forEach>`...)
	}
	buf = append(buf, `</dgm:layoutNode></dgm:layoutDef>`...)
	return buf
}

// smartArtExtractPresByNode 从diagrams/dataN.xml提取逻辑节点modelId到演示节点(type="pres")modelId的映射表
// 入参: dataXML 数据模型XML字节
// 返回: map[string]string 逻辑节点ID到演示节点ID的映射表
func smartArtExtractPresByNode(dataXML []byte) map[string]string {
	if len(dataXML) == 0 {
		return nil
	}
	type presMeta struct {
		assocID  string
		presName string
		styleLbl string
	}
	presInfo := make(map[string]presMeta)
	type cxnPair struct {
		src string
		dst string
	}
	var presOfEdges []cxnPair
	sc := newXMLScanner(dataXML)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "pt":
			id := sc.attrValue("modelId")
			if id == "" || sc.attrValue("type") != "pres" {
				continue
			}
			meta := presMeta{}
			if sc.kind == xmlStart {
				depth := 1
				for depth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if depth == 1 && sc.isLocal("prSet") {
							meta.assocID = sc.attrValue("presAssocID")
							meta.presName = sc.attrValue("presName")
							meta.styleLbl = sc.attrValue("presStyleLbl")
						}
						if sc.kind == xmlStart {
							depth++
						}
					case xmlEnd:
						depth--
					}
				}
			}
			presInfo[id] = meta
		case "cxn":
			if sc.attrValue("type") == "presOf" {
				src := sc.attrValue("srcId")
				dst := sc.attrValue("destId")
				if src != "" && dst != "" {
					presOfEdges = append(presOfEdges, cxnPair{src: src, dst: dst})
				}
			}
		}
	}
	if len(presInfo) == 0 {
		return nil
	}
	scorePres := func(m presMeta) int {
		nameLow := strings.ToLower(strings.TrimSpace(m.presName))
		if nameLow == "diagram" || nameLow == "sibtrans" || nameLow == "partrans" {
			return 1
		}
		if nameLow == "node" || strings.HasPrefix(strings.ToLower(strings.TrimSpace(m.styleLbl)), "node") {
			return 4
		}
		if m.styleLbl != "" {
			return 3
		}
		return 2
	}
	out := make(map[string]string, len(presInfo))
	bestScore := make(map[string]int, len(presInfo))
	register := func(nodeID, presID string) {
		if nodeID == "" || presID == "" {
			return
		}
		meta, ok := presInfo[presID]
		if !ok {
			return
		}
		scVal := scorePres(meta)
		if prev, exists := bestScore[nodeID]; !exists || scVal > prev {
			bestScore[nodeID] = scVal
			out[nodeID] = presID
		}
	}
	for _, edge := range presOfEdges {
		register(edge.src, edge.dst)
	}
	for pid, meta := range presInfo {
		if meta.assocID != "" {
			register(meta.assocID, pid)
		}
	}
	if len(out) == 0 {
		return nil
	}
	return out
}

// smartArtTextBodyToSlideParagraphs 将SmartArt节点<dgm:t>完整富文本模型转换为公开SlideParagraph切片以保留格式样式
// 入参: tb SmartArt内部文本框指针, theme 文档主题数据
// 返回: []SlideParagraph 转换后的富文本段落切片
func smartArtTextBodyToSlideParagraphs(tb *smartArtTextBody, theme *themeData) []SlideParagraph {
	if tb == nil || len(tb.paras) == 0 {
		return nil
	}
	out := make([]SlideParagraph, 0, len(tb.paras))
	for _, p := range tb.paras {
		sp := SlideParagraph{
			Level:          p.lvl,
			RTL:            p.rtl,
			Bullet:         p.bullet,
			BulletAutoType: p.buAutoNum,
			BulletStartAt:  p.buStartAt,
			BulletFont:     p.buFont,
			BulletSizePct:  p.buSizePct,
			BulletSizePt:   p.buSizePts,
			BulletNone:     p.hasBuNone,
			IndentLeft:     p.indentLeft,
			IndentRight:    p.indentRight,
			FirstLine:      p.firstLine,
			DefaultTabSize: p.defTabSize,
			LineSpacing:    p.lineSpacing,
			LineSpacingPt:  p.lineSpacingPts,
			SpaceBefore:    p.spaceBefore,
			SpaceAfter:     p.spaceAfter,
			HangingPunct:   p.hangingPunct,
			LatinLineBreak: p.latinLnBrk,
		}
		if p.hasAlign {
			switch strings.ToLower(p.align) {
			case "l", "left":
				sp.Align = "left"
			case "ctr", "center":
				sp.Align = "center"
			case "r", "right":
				sp.Align = "right"
			case "just", "justify":
				sp.Align = "justify"
			default:
				sp.Align = p.align
			}
		}
		if p.hasBuColor {
			if c, ok := theme.resolveColor(p.buColor, nil, nil); ok {
				cc := c
				sp.BulletColor = &cc
			}
		}
		if len(p.tabStops) > 0 {
			sp.TabStops = append([]SlideTabStop(nil), p.tabStops...)
		}
		if len(p.runs) > 0 {
			sp.Runs = make([]SlideRun, 0, len(p.runs))
			for _, r := range p.runs {
				sr := SlideRun{
					Text:           r.text,
					Lang:           r.lang,
					FontFamily:     r.fontFamily,
					FontEastAsia:   r.fontEA,
					FontCS:         r.fontCS,
					FontSize:       r.fontSize,
					Bold:           r.bold,
					Italic:         r.italic,
					Underline:      r.underline,
					UnderlineStyle: r.underlineStyle,
					Strikeout:      r.strike,
					DoubleStrike:   r.doubleStrike,
					Baseline:       r.baseline,
					CharSpacing:    r.charSpacing,
					Cap:            r.cap,
					LinkURI:        r.linkURI,
				}
				if r.isTab && sr.Text == "" {
					sr.Text = "\t"
				}
				if sr.FontSize <= 0 && p.defFontSize > 0 {
					sr.FontSize = p.defFontSize
				}
				if sr.FontFamily == "" && p.defFontFamily != "" {
					sr.FontFamily = p.defFontFamily
				}
				if sr.FontEastAsia == "" && p.defFontEA != "" {
					sr.FontEastAsia = p.defFontEA
				}
				if sr.FontCS == "" && p.defFontCS != "" {
					sr.FontCS = p.defFontCS
				}
				if sr.Lang == "" && p.defLang != "" {
					sr.Lang = p.defLang
				}
				if !sr.Bold && p.defBold {
					sr.Bold = true
				}
				if !sr.Italic && p.defItalic {
					sr.Italic = true
				}
				if r.hasColor {
					if c, ok := theme.resolveColor(r.color, nil, nil); ok {
						sr.Color = c
					}
				} else if r.hasFill && r.fill.Kind == dmlFillSolid {
					if c, ok := theme.resolveColor(r.fill.Color, nil, nil); ok {
						sr.Color = c
					}
				} else if p.hasDefColor {
					if c, ok := theme.resolveColor(p.defColor, nil, nil); ok {
						sr.Color = c
					}
				}
				if r.hasHighlight {
					if hc, ok := theme.resolveColor(r.highlight, nil, nil); ok {
						hcc := hc
						sr.Highlight = &hcc
					}
				}
				sp.Runs = append(sp.Runs, sr)
			}
		}
		out = append(out, sp)
	}
	return out
}

// smartArtStringsEqual 比较两个字符串切片长度与各元素是否完全一致
// 入参: a 字符串切片A, b 字符串切片B
// 返回: bool 两者是否相等
func smartArtStringsEqual(a, b []string) bool {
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

// smartArtParagraphsMatchTextDetails 校验节点富文本段落的纯文本行序列是否与当前Text和Details一致
// 入参: paras 节点富文本段落切片, text 节点主标题文本, details 节点明细文本列表
// 返回: bool 段落纯文本是否与Text/Details完全匹配
func smartArtParagraphsMatchTextDetails(paras []SlideParagraph, text string, details []string) bool {
	want := make([]string, 0, 1+len(details))
	if text != "" {
		want = append(want, text)
	}
	for _, d := range details {
		if d != "" {
			want = append(want, d)
		}
	}
	got := make([]string, 0, len(paras))
	for _, p := range paras {
		var sb strings.Builder
		for _, r := range p.Runs {
			sb.WriteString(r.Text)
		}
		if line := sb.String(); line != "" {
			got = append(got, line)
		}
	}
	return smartArtStringsEqual(got, want)
}

// smartArtColorsEqual 比较两组配色方案切片是否完全一致
// 入参: a 配色切片A, b 配色切片B
// 返回: bool 两者是否相等
func smartArtColorsEqual(a, b []gfxgo.Color) bool {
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

// ParseSmartArtModel 从既有SmartArtParts反向解析结构化节点树、富文本段落、布局与样式细节、配色方案与图片回可编辑SmartArtModel
// 入参: parts 自包含SmartArt资源包指针
// 返回: *SmartArtModel 可编辑SmartArt模型指针, error 解析失败或入参为空错误
func ParseSmartArtModel(parts *SmartArtParts) (*SmartArtModel, error) {
	if parts == nil {
		return nil, fmt.Errorf("%w: smartart parts", ErrNilArgument)
	}
	dataXML := parts.DataXML
	if len(dataXML) > 0 {
		p, err := preprocessMCEXML(dataXML)
		if err != nil {
			return nil, err
		}
		dataXML = p
	}
	layoutXML := parts.LayoutXML
	if len(layoutXML) > 0 {
		p, err := preprocessMCEXML(layoutXML)
		if err != nil {
			return nil, err
		}
		layoutXML = p
	}
	drawingXML := parts.DrawingXML
	if len(drawingXML) > 0 {
		p, err := preprocessMCEXML(drawingXML)
		if err != nil {
			return nil, err
		}
		drawingXML = p
	}
	colorXML := parts.ColorXML
	if len(colorXML) > 0 {
		p, err := preprocessMCEXML(colorXML)
		if err != nil {
			return nil, err
		}
		colorXML = p
	}
	quickStyleXML := parts.QuickStyleXML
	if len(quickStyleXML) > 0 {
		p, err := preprocessMCEXML(quickStyleXML)
		if err != nil {
			return nil, err
		}
		quickStyleXML = p
	}
	layoutID := "list"
	var docLoTypeID, docQSTypeID, docCSTypeID string
	if len(dataXML) > 0 {
		sc := newXMLScanner(dataXML)
		inDoc := false
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				if sc.isLocal("pt") && sc.attrValue("type") == "doc" {
					inDoc = sc.kind == xmlStart
				} else if inDoc && sc.isLocal("prSet") {
					docLoTypeID = strings.TrimSpace(sc.attrValue("loTypeId"))
					docQSTypeID = strings.TrimSpace(sc.attrValue("qsTypeId"))
					docCSTypeID = strings.TrimSpace(sc.attrValue("csTypeId"))
					break
				}
			} else if sc.kind == xmlEnd && sc.isLocal("pt") {
				inDoc = false
			}
		}
	}
	if len(layoutXML) > 0 {
		sc := newXMLScanner(layoutXML)
		var uid, title string
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.isLocal("layoutDef") && uid == "" {
				uid = strings.TrimSpace(sc.attrValue("uniqueId"))
			} else if sc.isLocal("title") && title == "" {
				title = strings.TrimSpace(sc.attrValue("val"))
			}
		}
		if uid != "" {
			layoutID = strings.TrimPrefix(uid, "urn:microsoft.com/office/officeart/2005/8/layout/")
		} else if title != "" {
			layoutID = title
		} else if docLoTypeID != "" {
			layoutID = strings.TrimPrefix(docLoTypeID, "urn:microsoft.com/office/officeart/2005/8/layout/")
		}
	} else if docLoTypeID != "" {
		layoutID = strings.TrimPrefix(docLoTypeID, "urn:microsoft.com/office/officeart/2005/8/layout/")
	}
	w, h := 480.0, 270.0
	if len(drawingXML) > 0 {
		sc := newXMLScanner(drawingXML)
		inGrp := false
		for sc.next() {
			if sc.kind == xmlStart && sc.isLocal("grpSpPr") {
				inGrp = true
			} else if sc.kind == xmlEnd && sc.isLocal("grpSpPr") {
				inGrp = false
			} else if inGrp && (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("ext") {
				if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
					w = emuToPt(cx)
				}
				if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
					h = emuToPt(cy)
				}
				break
			}
		}
	}
	m := &SmartArtModel{
		LayoutID:          layoutID,
		Width:             w,
		Height:            h,
		origLayoutID:      layoutID,
		origLayoutXML:     bytes.Clone(parts.LayoutXML),
		origColorXML:      bytes.Clone(parts.ColorXML),
		origQuickStyleXML: bytes.Clone(parts.QuickStyleXML),
		origQSTypeID:      docQSTypeID,
		origCSTypeID:      docCSTypeID,
	}
	if len(colorXML) > 0 {
		ct := parseSmartArtColorTheme(colorXML, builtinDefaultTheme, nil)
		if len(ct.defFill.colors) > 0 {
			m.ColorScheme = append([]gfxgo.Color(nil), ct.defFill.colors...)
			m.origColorScheme = append([]gfxgo.Color(nil), ct.defFill.colors...)
		}
		if m.origCSTypeID == "" {
			sc := newXMLScanner(colorXML)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("colorsDef") {
					m.origCSTypeID = strings.TrimSpace(sc.attrValue("uniqueId"))
					break
				}
			}
		}
	}
	if m.origQSTypeID == "" && len(quickStyleXML) > 0 {
		sc := newXMLScanner(quickStyleXML)
		for sc.next() {
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("styleDef") {
				m.origQSTypeID = strings.TrimSpace(sc.attrValue("uniqueId"))
				break
			}
		}
	}
	maxSeq := 0
	visited := make(map[*smartArtDataNode]bool)
	var convert func(list []*smartArtDataNode) []*SmartArtNode
	convert = func(list []*smartArtDataNode) []*SmartArtNode {
		out := make([]*SmartArtNode, 0, len(list))
		for _, nd := range list {
			if nd == nil || visited[nd] {
				continue
			}
			visited[nd] = true
			maxSeq++
			if strings.HasPrefix(nd.id, "{SA-NODE-") && strings.HasSuffix(nd.id, "}") {
				if num, err := strconv.Atoi(nd.id[len("{SA-NODE-") : len(nd.id)-1]); err == nil && num > maxSeq {
					maxSeq = num
				}
			}
			sn := &SmartArtNode{
				ID:          nd.id,
				IsAssistant: nd.kind == "asst",
				Paragraphs:  smartArtTextBodyToSlideParagraphs(nd.txBody, builtinDefaultTheme),
				origSpPrXML: bytes.Clone(nd.rawSpPr),
			}
			if len(nd.lines) > 0 {
				sn.Text = nd.lines[0]
				if len(nd.lines) > 1 {
					sn.Details = append([]string(nil), nd.lines[1:]...)
				}
			} else {
				sn.Text = nd.text
			}
			sn.origText = sn.Text
			sn.origDetails = append([]string(nil), sn.Details...)
			sn.hasOrigText = true
			if nd.blipRID != "" && len(parts.Images) > 0 {
				key := nd.blipRID
				if mapped, ok := parts.ImageRels[nd.blipRID]; ok && mapped != "" {
					key = mapped
				}
				if raw, ok := parts.Images[key]; ok && len(raw) > 0 {
					sn.ImageData = bytes.Clone(raw)
					sn.ImageFormat = smartArtImageFormatFromPath(key, raw)
				}
			}
			if len(nd.children) > 0 {
				sn.Children = convert(nd.children)
			}
			out = append(out, sn)
		}
		return out
	}
	if len(parts.DataXML) > 0 {
		m.Nodes = convert(parseSmartArtDataModel(parts.DataXML))
	}
	m.nextID = maxSeq
	return m, nil
}

// cloneSmartArtParts 深拷贝自包含SmartArtParts资源包指针
// 入参: src 源SmartArt资源包指针
// 返回: *SmartArtParts 拷贝后的资源包指针
func cloneSmartArtParts(src *SmartArtParts) *SmartArtParts {
	if src == nil {
		return nil
	}
	cp := &SmartArtParts{
		DataXML:       bytes.Clone(src.DataXML),
		LayoutXML:     bytes.Clone(src.LayoutXML),
		QuickStyleXML: bytes.Clone(src.QuickStyleXML),
		ColorXML:      bytes.Clone(src.ColorXML),
		DrawingXML:    bytes.Clone(src.DrawingXML),
	}
	if len(src.Images) > 0 {
		cp.Images = make(map[string][]byte, len(src.Images))
		for k, v := range src.Images {
			cp.Images[k] = bytes.Clone(v)
		}
	}
	if len(src.ImageRels) > 0 {
		cp.ImageRels = make(map[string]string, len(src.ImageRels))
		for k, v := range src.ImageRels {
			cp.ImageRels[k] = v
		}
	}
	return cp
}

// paletteFallback 返回配色方案主填充色切片，缺失时回退主题accent1..6
// 入参: theme 文档主题数据, clrMap 颜色映射表
// 返回: []gfxgo.Color 调色板颜色切片
func (ct *smartArtColorTheme) paletteFallback(theme *themeData, clrMap map[string]string) []gfxgo.Color {
	if ct != nil && len(ct.defFill.colors) > 0 {
		return append([]gfxgo.Color(nil), ct.defFill.colors...)
	}
	var palette []gfxgo.Color
	for _, slot := range smartArtAccentSlots {
		if c, ok := theme.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: slot}, clrMap, nil); ok {
			palette = append(palette, c)
		}
	}
	if len(palette) == 0 {
		palette = []gfxgo.Color{rgb8Color(0x44, 0x72, 0xC4)}
	}
	return palette
}

// lookupColorLabel 按精确标签名与node0默认回退查找colors*.xml样式标签定义
// 入参: label 目标styleLbl名称
// 返回: *smartArtColorStyleLabel 匹配的样式标签指针
func (ctx *smartArtStyleContext) lookupColorLabel(label string) *smartArtColorStyleLabel {
	if ctx == nil || ctx.colors == nil {
		return nil
	}
	k := strings.ToLower(strings.TrimSpace(label))
	if lbl, ok := ctx.colors.labels[k]; ok {
		return lbl
	}
	if lbl, ok := ctx.colors.labels["node0"]; ok {
		return lbl
	}
	return nil
}

// lookupQuickLabel 按精确标签名与node0默认回退查找quickStyle*.xml样式标签定义
// 入参: label 目标styleLbl名称
// 返回: *smartArtQuickStyleLabel 匹配的样式标签指针
func (ctx *smartArtStyleContext) lookupQuickLabel(label string) *smartArtQuickStyleLabel {
	if ctx == nil || ctx.quickStyle == nil {
		return nil
	}
	k := strings.ToLower(strings.TrimSpace(label))
	if lbl, ok := ctx.quickStyle.labels[k]; ok {
		return lbl
	}
	if lbl, ok := ctx.quickStyle.labels["node0"]; ok {
		return lbl
	}
	return nil
}

// resolveNodeVisual 结合colors*.xml的styleLbl/meth与quickStyle*.xml的fillRef/lnRef/effectRef求解节点画刷、代表色、描边、文字色与特效
// 入参: styleLbl 目标样式标签(如"node0"/"node1"), idx 当前同级序号, total 同级总数, rect 节点目标矩形, defStrokeW 默认描边线宽
// 返回: ScenePaint 最终填充画刷, gfxgo.Color 主基色, *SceneStroke 描边样式, gfxgo.Color 建议文字颜色, *SceneEffects 视觉特效指针
func (ctx *smartArtStyleContext) resolveNodeVisual(styleLbl string, idx, total int, rect gfxgo.Rect, defStrokeW float64) (ScenePaint, gfxgo.Color, *SceneStroke, gfxgo.Color, *SceneEffects) {
	baseCol := rgb8Color(0x44, 0x72, 0xC4)
	if ctx != nil && len(ctx.palette) > 0 {
		baseCol = ctx.palette[idx%len(ctx.palette)]
	}
	cLbl := ctx.lookupColorLabel(styleLbl)
	if cLbl != nil {
		if c, ok := smartArtEvalColorList(cLbl.fill, idx, total); ok {
			baseCol = c
		}
	} else if ctx != nil && ctx.colors != nil {
		if c, ok := smartArtEvalColorList(ctx.colors.defFill, idx, total); ok {
			baseCol = c
		}
	}
	qLbl := ctx.lookupQuickLabel(styleLbl)
	fillPaint := SolidScenePaint(baseCol)
	if qLbl != nil && qLbl.fillIdx >= 2 && rect.Height() > 1 {
		if ctx != nil && ctx.theme != nil && len(ctx.theme.FmtScheme.FillStyles) >= qLbl.fillIdx {
			ph := baseCol
			p := dmlFillToScenePaint(ctx.theme.FmtScheme.FillStyles[qLbl.fillIdx-1], rect, ctx.theme, ctx.clrMap, &ph)
			if p.Kind != ScenePaintNone {
				fillPaint = p
			}
		} else {
			hi := applyDMLColorMods(baseCol, []dmlColorMod{{Kind: dmlModTint, Value: 0.78}})
			lo := applyDMLColorMods(baseCol, []dmlColorMod{{Kind: dmlModShade, Value: 0.85}})
			fillPaint = LinearScenePaint(gfxgo.Pt(rect.Min.X, rect.Min.Y), gfxgo.Pt(rect.Min.X, rect.Max.Y), []SceneGradientStop{{Offset: 0, Color: hi}, {Offset: 0.5, Color: baseCol}, {Offset: 1, Color: lo}})
		}
	}
	strokeCol := gfxgo.White
	strokeW := defStrokeW
	if cLbl != nil {
		if lc, ok := smartArtEvalColorList(cLbl.line, idx, total); ok {
			strokeCol = lc
		}
	}
	if qLbl != nil && qLbl.lnIdx > 0 {
		if ctx != nil && ctx.theme != nil && len(ctx.theme.FmtScheme.LineStyles) >= qLbl.lnIdx {
			if ctx.theme.FmtScheme.LineStyles[qLbl.lnIdx-1].Width > 0 {
				strokeW = ctx.theme.FmtScheme.LineStyles[qLbl.lnIdx-1].Width
			}
		} else if qLbl.lnIdx >= 2 {
			strokeW = math.Max(strokeW, 1.5)
		}
	}
	var stroke *SceneStroke
	if strokeW > 0 {
		stroke = &SceneStroke{Paint: SolidScenePaint(strokeCol), Width: strokeW, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8}
	}
	textCol := gfxgo.White
	if colorLuminance(baseCol) >= 0.62 {
		textCol = rgb8Color(0x1F, 0x1F, 0x1F)
	}
	if cLbl != nil {
		if tc, ok := smartArtEvalColorList(cLbl.txFill, idx, total); ok {
			textCol = tc
		}
	}
	var eff *SceneEffects
	if qLbl != nil && qLbl.effectIdx >= 2 {
		if ctx != nil && ctx.theme != nil && len(ctx.theme.FmtScheme.EffectStyles) >= qLbl.effectIdx {
			ph := baseCol
			eff = dmlEffectsToSceneEffects(ctx.theme.FmtScheme.EffectStyles[qLbl.effectIdx-1], ctx.theme, ctx.clrMap, &ph)
		}
		if eff == nil {
			eff = &SceneEffects{
				OuterShadow: &SceneEffect{
					Color:     gfxgo.Color{R: 0, G: 0, B: 0, A: 0.24},
					Blur:      3.0,
					Distance:  2.0,
					Direction: 45,
				},
			}
		}
	}
	return fillPaint, baseCol, stroke, textCol, eff
}

// resolveConnStyle 结合colors*.xml与quickStyle*.xml的sibTrans/parTrans标签解析连接线颜色与线宽
// 入参: styleLbl 连接符样式标签("sibTrans"或"parTrans"), idx 当前连接序号, total 总连接数, defCol 默认颜色, defW 默认线宽
// 返回: gfxgo.Color 最终连接线颜色, float64 最终线宽
func (ctx *smartArtStyleContext) resolveConnStyle(styleLbl string, idx, total int, defCol gfxgo.Color, defW float64) (gfxgo.Color, float64) {
	col := defCol
	w := defW
	if ctx != nil && ctx.colors != nil {
		if cLbl, ok := ctx.colors.labels[strings.ToLower(styleLbl)]; ok {
			if c, ok2 := smartArtEvalColorList(cLbl.line, idx, total); ok2 {
				col = c
			} else if c, ok2 := smartArtEvalColorList(cLbl.fill, idx, total); ok2 {
				col = c
			}
		}
	}
	if ctx != nil && ctx.quickStyle != nil {
		if qLbl, ok := ctx.quickStyle.labels[strings.ToLower(styleLbl)]; ok && qLbl.lnIdx >= 2 {
			w = math.Max(w, 1.5)
		}
	}
	return col, w
}

// tagElems 将out[start:end]范围内的场景元素索引登记映射到逻辑节点modelId供dsp:drawing精准绑定
// 入参: start 起始元素索引, end 结束元素索引, modelID 逻辑节点modelId
func (ctx *smartArtStyleContext) tagElems(start, end int, modelID string) {
	if ctx == nil || ctx.elemModelIDs == nil || modelID == "" {
		return
	}
	for i := start; i < end; i++ {
		ctx.elemModelIDs[i] = modelID
	}
}

// AddNode 向SmartArt模型添加新节点（parentID为空时添加为根节点）并返回节点指针
// 入参: parentID 父节点ID（为空则作为顶级节点）, text 节点标题文本, details 可选要点明细文本列表
// 返回: *SmartArtNode 新建节点指针
func (m *SmartArtModel) AddNode(parentID, text string, details ...string) *SmartArtNode {
	if m == nil {
		return nil
	}
	var newID string
	for {
		m.nextID++
		cand := fmt.Sprintf("{SA-NODE-%d}", m.nextID)
		if smartArtFindNodeByID(m.Nodes, cand, make(map[*SmartArtNode]bool)) == nil {
			newID = cand
			break
		}
	}
	node := &SmartArtNode{
		ID:      newID,
		Text:    text,
		Details: append([]string(nil), details...),
	}
	if parentID != "" {
		if parent := smartArtFindNodeByID(m.Nodes, parentID, make(map[*SmartArtNode]bool)); parent != nil {
			parent.Children = append(parent.Children, node)
			return node
		}
	}
	m.Nodes = append(m.Nodes, node)
	return node
}

// DeleteNode 按节点ID从SmartArt模型中删除对应节点及其子树
// 入参: id 待删除节点唯一标识
// 返回: bool 是否找到并删除成功
func (m *SmartArtModel) DeleteNode(id string) bool {
	if m == nil || id == "" {
		return false
	}
	return smartArtDeleteNodeFromList(&m.Nodes, id, make(map[*SmartArtNode]bool))
}

// SetLayout 设置SmartArt图示的布局标识并返回当前模型指针
// 入参: layoutID 布局标识（支持16类标准布局名list/process/chevron/timeline/snake/hierarchy/horizontalHierarchy/hangingOrgChart/cycle/radial/matrix/pyramid/venn/funnel/bullseye/picture或完整layoutDef URI）
// 返回: *SmartArtModel 当前模型指针
func (m *SmartArtModel) SetLayout(layoutID string) *SmartArtModel {
	if m == nil {
		return nil
	}
	if s := strings.TrimSpace(layoutID); s != "" {
		m.LayoutID = s
	}
	return m
}

// SetColorScheme 设置SmartArt图示配色调色板并返回当前模型指针
// 入参: colors 顺序配色序列
// 返回: *SmartArtModel 当前模型指针
func (m *SmartArtModel) SetColorScheme(colors ...gfxgo.Color) *SmartArtModel {
	if m == nil {
		return nil
	}
	m.ColorScheme = append([]gfxgo.Color(nil), colors...)
	return m
}

// BuildParts 基于当前结构化SmartArt模型生成完整合规dgm:dataModel、layoutDef(含完整layoutNode)、colorsDef、styleDef与绑定modelId的dsp:drawing部件包
// 返回: *SmartArtParts 生成的自包含SmartArt部件包, error 模型为空或构建错误
func (m *SmartArtModel) BuildParts() (*SmartArtParts, error) {
	if m == nil {
		return nil, fmt.Errorf("%w: smartart model", ErrNilArgument)
	}
	parts := &SmartArtParts{}
	imgRIDByHash := make(map[[32]byte]string)
	nextRID := 1
	registerImg := func(data []byte, format string) string {
		if len(data) == 0 {
			return ""
		}
		sum := sha256.Sum256(data)
		if rid, ok := imgRIDByHash[sum]; ok {
			return rid
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		ext, _ := smartArtMediaContentType(format, data)
		imgKey := fmt.Sprintf("image%d.%s", nextRID-1, ext)
		if parts.Images == nil {
			parts.Images = make(map[string][]byte)
		}
		if parts.ImageRels == nil {
			parts.ImageRels = make(map[string]string)
		}
		parts.Images[imgKey] = bytes.Clone(data)
		parts.ImageRels[rid] = imgKey
		imgRIDByHash[sum] = rid
		return rid
	}
	const docID = "{SA-DOC-0}"
	const rootPresID = "{SA-PRES-0}"
	var ptBuf []byte
	var presPtBuf []byte
	var cxnBuf []byte
	cxnID := 1
	localNextID := m.nextID
	presSeq := 0
	localIDs := make(map[*SmartArtNode]string)
	presByNode := make(map[string]string)
	visited := make(map[*SmartArtNode]bool)
	usedIDs := map[string]bool{
		docID:        true,
		rootPresID:   true,
		"{SA-CXN-0}": true,
	}
	var collectUsedIDs func(list []*SmartArtNode, seen map[*SmartArtNode]bool)
	collectUsedIDs = func(list []*SmartArtNode, seen map[*SmartArtNode]bool) {
		for _, n := range list {
			if n == nil || seen[n] {
				continue
			}
			seen[n] = true
			if n.ID != "" {
				usedIDs[n.ID] = true
			}
			if len(n.Children) > 0 {
				collectUsedIDs(n.Children, seen)
			}
		}
	}
	collectUsedIDs(m.Nodes, make(map[*SmartArtNode]bool))
	allocCxnID := func() string {
		for {
			cand := fmt.Sprintf("{SA-CXN-%d}", cxnID)
			cxnID++
			if !usedIDs[cand] {
				usedIDs[cand] = true
				return cand
			}
		}
	}
	layoutURI := strings.TrimSpace(m.LayoutID)
	if layoutURI == "" {
		layoutURI = "list"
	}
	if !strings.HasPrefix(strings.ToLower(layoutURI), "urn:") {
		layoutURI = "urn:microsoft.com/office/officeart/2005/8/layout/" + layoutURI
	}
	qsTypeID := m.origQSTypeID
	if qsTypeID == "" {
		qsTypeID = "urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"
	}
	csTypeID := m.origCSTypeID
	if csTypeID == "" || !smartArtColorsEqual(m.ColorScheme, m.origColorScheme) {
		csTypeID = "urn:microsoft.com/office/officeart/2005/8/colors/colorful"
	}
	ptBuf = append(ptBuf, `<dgm:pt modelId="`+docID+`" type="doc"><dgm:prSet loTypeId="`...)
	ptBuf = appendXMLEscaped(ptBuf, layoutURI)
	ptBuf = append(ptBuf, `" qsTypeId="`...)
	ptBuf = appendXMLEscaped(ptBuf, qsTypeID)
	ptBuf = append(ptBuf, `" csTypeId="`...)
	ptBuf = appendXMLEscaped(ptBuf, csTypeID)
	ptBuf = append(ptBuf, `"/></dgm:pt>`...)
	presPtBuf = append(presPtBuf, `<dgm:pt modelId="`+rootPresID+`" type="pres" cxnId="0"><dgm:prSet presAssocID="`+docID+`" presName="diagram" presStyleCnt="0"/></dgm:pt>`...)
	cxnBuf = append(cxnBuf, `<dgm:cxn modelId="{SA-CXN-0}" type="presOf" srcId="`+docID+`" destId="`+rootPresID+`" srcOrd="0" destOrd="0"/>`...)
	var emitNodes func(parentID, parentPresID string, list []*SmartArtNode, depth int)
	emitNodes = func(parentID, parentPresID string, list []*SmartArtNode, depth int) {
		cnt := len(list)
		for ord, n := range list {
			if n == nil || visited[n] {
				continue
			}
			visited[n] = true
			nid := n.ID
			if nid == "" {
				if assigned, ok := localIDs[n]; ok {
					nid = assigned
				} else {
					for {
						localNextID++
						cand := fmt.Sprintf("{SA-NODE-%d}", localNextID)
						if !usedIDs[cand] {
							nid = cand
							usedIDs[nid] = true
							localIDs[n] = nid
							break
						}
					}
				}
			}
			var pid string
			for {
				presSeq++
				cand := fmt.Sprintf("{SA-PRES-%d}", presSeq)
				if !usedIDs[cand] {
					pid = cand
					usedIDs[pid] = true
					break
				}
			}
			presByNode[nid] = pid
			ptType := "node"
			styleLbl := "node" + strconv.Itoa(depth)
			if n.IsAssistant {
				ptType = "asst"
				styleLbl = "asst"
			}
			imgRID := registerImg(n.ImageData, n.ImageFormat)
			ptBuf = append(ptBuf, `<dgm:pt modelId="`...)
			ptBuf = appendXMLEscaped(ptBuf, nid)
			ptBuf = append(ptBuf, `" type="`+ptType+`"><dgm:prSet/>`...)
			if imgRID != "" {
				ptBuf = append(ptBuf, `<dgm:spPr><a:blipFill><a:blip r:embed="`...)
				ptBuf = appendXMLEscaped(ptBuf, imgRID)
				ptBuf = append(ptBuf, `"/></a:blipFill></dgm:spPr>`...)
			} else if len(n.origSpPrXML) > 0 {
				ptBuf = append(ptBuf, smartArtAdaptOrigSpPrXML(n.origSpPrXML)...)
			} else {
				ptBuf = append(ptBuf, `<dgm:spPr/>`...)
			}
			ptBuf = append(ptBuf, `<dgm:t><a:bodyPr/><a:lstStyle/>`...)
			useRichParas := len(n.Paragraphs) > 0
			if useRichParas {
				textChanged := false
				if n.hasOrigText {
					textChanged = n.Text != n.origText || !smartArtStringsEqual(n.Details, n.origDetails)
				} else {
					textChanged = n.Text != ""
					if !textChanged {
						for _, d := range n.Details {
							if d != "" {
								textChanged = true
								break
							}
						}
					}
				}
				if textChanged && !smartArtParagraphsMatchTextDetails(n.Paragraphs, n.Text, n.Details) {
					useRichParas = false
				}
			}
			if useRichParas {
				ptBuf = smartArtAppendRichParagraphsXML(ptBuf, n.Paragraphs)
			} else {
				lines := make([]string, 0, 1+len(n.Details))
				if n.Text != "" {
					lines = append(lines, n.Text)
				}
				for _, d := range n.Details {
					if d != "" {
						lines = append(lines, d)
					}
				}
				if len(lines) == 0 {
					lines = append(lines, "")
				}
				for _, line := range lines {
					ptBuf = append(ptBuf, `<a:p><a:r><a:rPr lang="zh-CN"/><a:t>`...)
					ptBuf = appendXMLEscaped(ptBuf, line)
					ptBuf = append(ptBuf, `</a:t></a:r></a:p>`...)
				}
			}
			ptBuf = append(ptBuf, `</dgm:t></dgm:pt>`...)
			presPtBuf = append(presPtBuf, `<dgm:pt modelId="`...)
			presPtBuf = appendXMLEscaped(presPtBuf, pid)
			presPtBuf = append(presPtBuf, `" type="pres" cxnId="0"><dgm:prSet presAssocID="`...)
			presPtBuf = appendXMLEscaped(presPtBuf, nid)
			presPtBuf = append(presPtBuf, `" presName="node" presStyleLbl="`...)
			presPtBuf = append(presPtBuf, styleLbl...)
			presPtBuf = append(presPtBuf, `" presStyleIdx="`...)
			presPtBuf = strconv.AppendInt(presPtBuf, int64(ord), 10)
			presPtBuf = append(presPtBuf, `" presStyleCnt="`...)
			presPtBuf = strconv.AppendInt(presPtBuf, int64(cnt), 10)
			presPtBuf = append(presPtBuf, `"/></dgm:pt>`...)
			cxnBuf = append(cxnBuf, `<dgm:cxn modelId="`...)
			cxnBuf = append(cxnBuf, allocCxnID()...)
			cxnBuf = append(cxnBuf, `" type="parOf" srcId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, parentID)
			cxnBuf = append(cxnBuf, `" destId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, nid)
			cxnBuf = append(cxnBuf, `" srcOrd="`...)
			cxnBuf = strconv.AppendInt(cxnBuf, int64(ord), 10)
			cxnBuf = append(cxnBuf, `" destOrd="0"/>`...)
			cxnBuf = append(cxnBuf, `<dgm:cxn modelId="`...)
			cxnBuf = append(cxnBuf, allocCxnID()...)
			cxnBuf = append(cxnBuf, `" type="presOf" srcId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, nid)
			cxnBuf = append(cxnBuf, `" destId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, pid)
			cxnBuf = append(cxnBuf, `" srcOrd="0" destOrd="0"/>`...)
			cxnBuf = append(cxnBuf, `<dgm:cxn modelId="`...)
			cxnBuf = append(cxnBuf, allocCxnID()...)
			cxnBuf = append(cxnBuf, `" type="presParOf" srcId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, parentPresID)
			cxnBuf = append(cxnBuf, `" destId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, pid)
			cxnBuf = append(cxnBuf, `" srcOrd="`...)
			cxnBuf = strconv.AppendInt(cxnBuf, int64(ord), 10)
			cxnBuf = append(cxnBuf, `" destOrd="0"/>`...)
			if len(n.Children) > 0 {
				emitNodes(nid, pid, n.Children, depth+1)
			}
		}
	}
	emitNodes(docID, rootPresID, m.Nodes, 0)
	drawExtRID := "rId" + strconv.Itoa(nextRID)
	nextRID++
	var dataBuf []byte
	dataBuf = append(dataBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	dataBuf = append(dataBuf, `<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dgm:ptLst>`...)
	dataBuf = append(dataBuf, ptBuf...)
	dataBuf = append(dataBuf, presPtBuf...)
	dataBuf = append(dataBuf, `</dgm:ptLst><dgm:cxnLst>`...)
	dataBuf = append(dataBuf, cxnBuf...)
	dataBuf = append(dataBuf, `</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="`...)
	dataBuf = appendXMLEscaped(dataBuf, drawExtRID)
	dataBuf = append(dataBuf, `" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`...)
	parts.DataXML = dataBuf
	if len(m.origLayoutXML) > 0 && strings.EqualFold(strings.TrimSpace(m.LayoutID), strings.TrimSpace(m.origLayoutID)) {
		parts.LayoutXML = bytes.Clone(m.origLayoutXML)
	} else {
		shortID := smartArtNormalizeLayoutShortID(layoutURI)
		kind, okKind := smartArtLayoutURIMap[shortID]
		if !okKind {
			kind = smartArtLayoutURIMap[strings.TrimRight(shortID, "0123456789")]
		}
		parts.LayoutXML = smartArtBuildLayoutDefXML(m.LayoutID, layoutURI, kind)
	}
	if len(m.origColorXML) > 0 && smartArtColorsEqual(m.ColorScheme, m.origColorScheme) {
		parts.ColorXML = bytes.Clone(m.origColorXML)
	} else {
		var clrBuf []byte
		clrBuf = append(clrBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
		clrBuf = append(clrBuf, `<dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/colorful"><dgm:styleLbl name="node0"><dgm:fillClrLst meth="cycle">`...)
		if len(m.ColorScheme) > 0 {
			for _, c := range m.ColorScheme {
				clrBuf = append(clrBuf, `<a:srgbClr val="`...)
				clrBuf = append(clrBuf, formatHexRGB(c)...)
				clrBuf = append(clrBuf, `"/>`...)
			}
		} else {
			for _, slot := range smartArtAccentSlots {
				clrBuf = append(clrBuf, `<a:schemeClr val="`...)
				clrBuf = append(clrBuf, slot...)
				clrBuf = append(clrBuf, `"/>`...)
			}
		}
		clrBuf = append(clrBuf, `</dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst></dgm:styleLbl><dgm:styleLbl name="sibTrans"><dgm:linClrLst meth="repeat"><a:schemeClr val="dk1"><a:tint val="65000"/></a:schemeClr></dgm:linClrLst></dgm:styleLbl></dgm:colorsDef>`...)
		parts.ColorXML = clrBuf
	}
	if len(m.origQuickStyleXML) > 0 {
		parts.QuickStyleXML = bytes.Clone(m.origQuickStyleXML)
	} else {
		parts.QuickStyleXML = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"><dgm:styleLbl name="node0"><dgm:style><a:lnRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dgm:style></dgm:styleLbl><dgm:styleLbl name="sibTrans"><dgm:style><a:lnRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef></dgm:style></dgm:styleLbl></dgm:styleDef>`)
	}
	w, h := m.Width, m.Height
	if w <= 0 {
		w = 480
	}
	if h <= 0 {
		h = 270
	}
	bounds := gfxgo.RectXYWH(0, 0, w, h)
	resolveBlip := func(rid string) ([]byte, string, bool) {
		key := parts.ImageRels[rid]
		if key == "" {
			return nil, "", false
		}
		raw := parts.Images[key]
		if len(raw) == 0 {
			return nil, "", false
		}
		return raw, smartArtImageFormatFromPath(key, raw), true
	}
	elemModelIDs := make(map[int]string)
	elems := renderSmartArtDataFallbackStyled(parts.DataXML, parts.LayoutXML, parts.ColorXML, parts.QuickStyleXML, builtinDefaultTheme, nil, nil, bounds, resolveBlip, elemModelIDs)
	parts.DrawingXML = smartArtBuildDrawingXMLFromScene(elems, bounds, parts, imgRIDByHash, &nextRID, elemModelIDs, presByNode)
	return parts, nil
}

// PromoteNode 将指定ID节点在层级树中提升一级为其父节点的紧邻下一个兄弟节点
// 入参: id 目标节点唯一标识
// 返回: bool 是否提升成功（已是顶级节点或未找到返回false）
func (m *SmartArtModel) PromoteNode(id string) bool {
	if m == nil || id == "" {
		return false
	}
	curSlice, idx, parentSlice, parentIdx, _, ok := smartArtLocateNode(&m.Nodes, id)
	if !ok || parentSlice == nil || parentIdx < 0 {
		return false
	}
	node := (*curSlice)[idx]
	*curSlice = append((*curSlice)[:idx], (*curSlice)[idx+1:]...)
	insertAt := parentIdx + 1
	ps := *parentSlice
	ps = append(ps, nil)
	copy(ps[insertAt+1:], ps[insertAt:])
	ps[insertAt] = node
	*parentSlice = ps
	return true
}

// DemoteNode 将指定ID节点在层级树中降级一级为其紧邻前驱兄弟节点的末尾子节点
// 入参: id 目标节点唯一标识
// 返回: bool 是否降级成功（无前驱兄弟或未找到返回false）
func (m *SmartArtModel) DemoteNode(id string) bool {
	if m == nil || id == "" {
		return false
	}
	curSlice, idx, _, _, _, ok := smartArtLocateNode(&m.Nodes, id)
	if !ok || idx <= 0 {
		return false
	}
	prevSib := (*curSlice)[idx-1]
	if prevSib == nil {
		return false
	}
	node := (*curSlice)[idx]
	*curSlice = append((*curSlice)[:idx], (*curSlice)[idx+1:]...)
	prevSib.Children = append(prevSib.Children, node)
	return true
}

// MoveNode 将指定ID节点移动到目标父节点（空串表示顶级列表）的指定0基索引位置（自动防护环路）
// 入参: id 目标节点唯一标识, newParentID 新父节点ID（为空则移至顶级）, index 目标0基插入索引（越界时自动夹紧）
// 返回: bool 是否移动成功
func (m *SmartArtModel) MoveNode(id, newParentID string, index int) bool {
	if m == nil || id == "" || id == newParentID {
		return false
	}
	curSlice, curIdx, _, _, _, ok := smartArtLocateNode(&m.Nodes, id)
	if !ok {
		return false
	}
	node := (*curSlice)[curIdx]
	var dstSlice *[]*SmartArtNode
	if newParentID == "" {
		dstSlice = &m.Nodes
	} else {
		parent := smartArtFindNodeByID(m.Nodes, newParentID, make(map[*SmartArtNode]bool))
		if parent == nil || smartArtSubtreeContains(node, parent) {
			return false
		}
		dstSlice = &parent.Children
	}
	*curSlice = append((*curSlice)[:curIdx], (*curSlice)[curIdx+1:]...)
	if curSlice == dstSlice && index > curIdx {
		index--
	}
	dst := *dstSlice
	if index < 0 {
		index = 0
	}
	if index > len(dst) {
		index = len(dst)
	}
	dst = append(dst, nil)
	copy(dst[index+1:], dst[index:])
	dst[index] = node
	*dstSlice = dst
	return true
}

// SetNodeRichText 为指定ID节点设置富文本段落列表并同步更新标题与明细纯文本字段
// 入参: id 目标节点唯一标识, paras 富文本段落切片
// 返回: bool 是否找到并更新成功
func (m *SmartArtModel) SetNodeRichText(id string, paras []SlideParagraph) bool {
	if m == nil || id == "" {
		return false
	}
	node := smartArtFindNodeByID(m.Nodes, id, make(map[*SmartArtNode]bool))
	if node == nil {
		return false
	}
	node.Paragraphs = pptxCloneParagraphs(paras)
	node.Text = ""
	node.Details = nil
	for i, p := range node.Paragraphs {
		var sb strings.Builder
		for _, r := range p.Runs {
			sb.WriteString(r.Text)
		}
		line := sb.String()
		if i == 0 {
			node.Text = line
		} else if line != "" {
			node.Details = append(node.Details, line)
		}
	}
	node.origText = node.Text
	node.origDetails = append([]string(nil), node.Details...)
	node.hasOrigText = true
	return true
}

// SetNodeImage 为指定ID节点设置内嵌图片数据与格式
// 入参: id 目标节点唯一标识, data 图片原始字节, format 图像格式或扩展名（为空时自动探测）
// 返回: bool 是否找到并更新成功
func (m *SmartArtModel) SetNodeImage(id string, data []byte, format string) bool {
	if m == nil || id == "" {
		return false
	}
	node := smartArtFindNodeByID(m.Nodes, id, make(map[*SmartArtNode]bool))
	if node == nil {
		return false
	}
	node.ImageData = bytes.Clone(data)
	if len(data) == 0 {
		node.ImageFormat = ""
		node.origSpPrXML = nil
		return true
	}
	fmtName := strings.TrimPrefix(strings.ToLower(strings.TrimSpace(format)), ".")
	if fmtName == "" {
		fmtName, _ = smartArtMediaContentType("", data)
	}
	node.ImageFormat = fmtName
	return true
}

// BuildDrawingXML 按当前SmartArtModel的节点、布局、配色与尺寸构建最新<dsp:drawing>布局XML字节
// 返回: []byte 构建生成的drawing*.xml字节切片, error 模型构建错误
func (m *SmartArtModel) BuildDrawingXML() ([]byte, error) {
	parts, err := m.BuildParts()
	if err != nil {
		return nil, err
	}
	return parts.DrawingXML, nil
}

// RebuildDrawingXML 基于当前SmartArtParts的DataXML/LayoutXML/ColorXML/QuickStyleXML重新排版生成并回写DrawingXML
// 入参: bounds 目标排版包围盒(pt，宽高非正时默认480x270), theme 可选主题配置（为nil采用内置默认主题）
// 返回: []byte 重新生成的drawing*.xml字节切片, error 参数或数据部件为空错误
func (p *SmartArtParts) RebuildDrawingXML(bounds gfxgo.Rect, theme *Theme) ([]byte, error) {
	if p == nil || len(p.DataXML) == 0 {
		return nil, ErrNilArgument
	}
	w, h := bounds.Width(), bounds.Height()
	if w <= 0 {
		w = 480
	}
	if h <= 0 {
		h = 270
	}
	box := gfxgo.RectXYWH(0, 0, w, h)
	th := builtinDefaultTheme
	if theme != nil {
		td, terr := themeDataFromPublicChecked(theme)
		if terr != nil {
			return nil, terr
		}
		if td != nil {
			th = td
		}
	}
	imgRIDByHash := make(map[[32]byte]string)
	_, nextRID := smartArtCollectDataRelIDs(p.DataXML)
	for rid, key := range p.ImageRels {
		if raw := p.Images[key]; len(raw) > 0 {
			imgRIDByHash[sha256.Sum256(raw)] = rid
		}
		if strings.HasPrefix(rid, "rId") {
			if n, err := strconv.Atoi(rid[3:]); err == nil && n >= nextRID {
				nextRID = n + 1
			}
		}
	}
	resolveBlip := func(rid string) ([]byte, string, bool) {
		key := p.ImageRels[rid]
		if key == "" {
			key = rid
		}
		raw := p.Images[key]
		if len(raw) == 0 {
			return nil, "", false
		}
		return raw, smartArtImageFormatFromPath(key, raw), true
	}
	elemModelIDs := make(map[int]string)
	elems := renderSmartArtDataFallbackStyled(p.DataXML, p.LayoutXML, p.ColorXML, p.QuickStyleXML, th, nil, nil, box, resolveBlip, elemModelIDs)
	presByNode := smartArtExtractPresByNode(p.DataXML)
	drawing := smartArtBuildDrawingXMLFromScene(elems, box, p, imgRIDByHash, &nextRID, elemModelIDs, presByNode)
	p.DrawingXML = drawing
	return drawing, nil
}

// SmartArtModel 从SmartArt幻灯片元素解析出可编辑的SmartArtModel并同步元素当前宽高尺寸
// 返回: *SmartArtModel 可编辑SmartArt数据模型指针, error 元素无效或解析错误
func (el *SlideElement) SmartArtModel() (*SmartArtModel, error) {
	if el == nil {
		return nil, ErrNilArgument
	}
	if el.SmartArt == nil {
		return nil, fmt.Errorf("%w: element does not contain SmartArt", ErrInvalidReference)
	}
	model, err := ParseSmartArtModel(el.SmartArt)
	if err != nil {
		return nil, err
	}
	if w := el.Bounds.Width(); w > 0 {
		model.Width = w
	}
	if h := el.Bounds.Height(); h > 0 {
		model.Height = h
	}
	return model, nil
}

// ApplySmartArt 按修改后的SmartArtModel重建全部部件并按元素当前包围盒与可选主题同步回写DrawingXML
// 入参: model 修改后的SmartArtModel指针, theme 可选主题定义指针
// 返回: error 参数非法或构建错误
func (el *SlideElement) ApplySmartArt(model *SmartArtModel, theme ...*Theme) error {
	if el == nil || model == nil {
		return ErrNilArgument
	}
	cp := *model
	if w := el.Bounds.Width(); w > 0 {
		cp.Width = w
	}
	if h := el.Bounds.Height(); h > 0 {
		cp.Height = h
	}
	parts, err := cp.BuildParts()
	if err != nil {
		return err
	}
	var th *Theme
	if len(theme) > 0 {
		th = theme[0]
	}
	if th != nil || (el.Bounds.Width() > 0 && el.Bounds.Height() > 0) {
		if _, err := parts.RebuildDrawingXML(el.Bounds, th); err != nil {
			return err
		}
	}
	el.Kind = "smartart"
	el.SmartArt = parts
	return nil
}

// EditSmartArt 以事务回调方式解析、修改并同步回写SmartArt元素的全部部件与DrawingXML
// 入参: fn 接收可编辑*SmartArtModel的修改回调, theme 可选主题定义指针
// 返回: error 解析、回调或同步回写错误（出错时不破坏原SmartArt部件）
func (el *SlideElement) EditSmartArt(fn func(*SmartArtModel) error, theme ...*Theme) error {
	if el == nil || fn == nil {
		return ErrNilArgument
	}
	model, err := el.SmartArtModel()
	if err != nil {
		return err
	}
	if err := fn(model); err != nil {
		return err
	}
	return el.ApplySmartArt(model, theme...)
}

// SyncSmartArt 基于SmartArt元素现有部件与当前包围盒重新排版并回写同步DrawingXML
// 入参: theme 可选主题定义指针
// 返回: error 元素无效或重排版错误
func (el *SlideElement) SyncSmartArt(theme ...*Theme) error {
	if el == nil {
		return ErrNilArgument
	}
	if el.SmartArt == nil {
		return fmt.Errorf("%w: element does not contain SmartArt", ErrInvalidReference)
	}
	var th *Theme
	if len(theme) > 0 {
		th = theme[0]
	}
	_, err := el.SmartArt.RebuildDrawingXML(el.Bounds, th)
	return err
}

// collectTargetBoxes 利用预建byName与DFS区间索引按for/forName/ptType检索匹配盒节点切片（与原DFS顺序完全一致）
// 入参: owner 约束所在盒节点, cFor 作用范围, forName 节点名过滤, ptType 数据点类型过滤
// 返回: []*dgmBoxNode 匹配的盒节点切片
func (idx *dgmBoxTreeIndex) collectTargetBoxes(owner *dgmBoxNode, cFor, forName, ptType string) []*dgmBoxNode {
	if owner == nil {
		return nil
	}
	if idx == nil || forName == "" {
		return dgmCollectTargetBoxes(owner, cFor, forName, ptType)
	}
	scope := strings.ToLower(strings.TrimSpace(cFor))
	if scope == "" || scope == "self" || scope == "ch" {
		return dgmCollectTargetBoxes(owner, cFor, forName, ptType)
	}
	cands := idx.byName[strings.ToLower(forName)]
	if len(cands) == 0 {
		return nil
	}
	oIn, okIn := idx.tin[owner]
	oOut := idx.tout[owner]
	if !okIn {
		return dgmCollectTargetBoxes(owner, cFor, forName, ptType)
	}
	checkPt := ptType != "" && !strings.EqualFold(ptType, "all")
	lo := sort.Search(len(cands), func(i int) bool { return idx.tin[cands[i]] > oIn })
	var out []*dgmBoxNode
	for i := lo; i < len(cands); i++ {
		b := cands[i]
		bIn := idx.tin[b]
		if bIn > oOut {
			break
		}
		if checkPt && b.dataNode != nil && !dgmMatchPtType(b.dataNode, ptType) {
			continue
		}
		out = append(out, b)
	}
	return out
}

// findRefBoxes 利用预建byName与DFS区间索引解析约束refFor/refForName/refPtType引用的源盒集合
// 入参: treeRoot 整棵布局盒树根节点, owner 约束所属盒节点, refFor 引用范围, refForName 引用节点名, refPtType 引用数据点类型
// 返回: []*dgmBoxNode 匹配的引用源盒列表
func (idx *dgmBoxTreeIndex) findRefBoxes(treeRoot, owner *dgmBoxNode, refFor, refForName, refPtType string) []*dgmBoxNode {
	if owner == nil {
		return nil
	}
	refs := idx.collectTargetBoxes(owner, refFor, refForName, refPtType)
	if len(refs) > 0 {
		return refs
	}
	if refForName != "" {
		for anc := owner.parent; anc != nil; anc = anc.parent {
			if anc.def != nil && strings.EqualFold(anc.def.name, refForName) {
				return []*dgmBoxNode{anc}
			}
			if found := idx.collectTargetBoxes(anc, "des", refForName, refPtType); len(found) > 0 {
				return found
			}
		}
		if treeRoot != nil && treeRoot != owner {
			if treeRoot.def != nil && strings.EqualFold(treeRoot.def.name, refForName) {
				return []*dgmBoxNode{treeRoot}
			}
			if found := idx.collectTargetBoxes(treeRoot, "des", refForName, refPtType); len(found) > 0 {
				return found
			}
		}
	}
	if owner.parent != nil && (refFor == "" || strings.EqualFold(refFor, "self")) {
		return []*dgmBoxNode{owner.parent}
	}
	return nil
}
