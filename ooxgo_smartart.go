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
	"crypto/sha256"
	"fmt"
	"math"
	"path"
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

// SmartArt默认文本内边距与排版常量
const (
	smartArtDefaultInsetLR  = 5.4
	smartArtDefaultInsetTB  = 3.6
	smartArtDefaultFontPt   = 11.0
	smartArtLineHeightRatio = 1.22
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

// SmartArtNode 表示结构化SmartArt图示中的单个层次节点（含标题、要点文本、可选图片与子节点）
type SmartArtNode struct {
	ID          string
	Text        string
	Details     []string
	ImageData   []byte
	ImageFormat string
	IsAssistant bool
	Children    []*SmartArtNode
}

// SmartArtModel 提供构建与编辑结构化SmartArt图示的公开数据模型
type SmartArtModel struct {
	LayoutID    string
	ColorScheme []gfxgo.Color
	Width       float64
	Height      float64
	Nodes       []*SmartArtNode
	nextID      int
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

// smartArtTextRun 表示SmartArt文本框内的单个带格式文本片段
type smartArtTextRun struct {
	text       string
	fontSize   float64
	fontFamily string
	fontEA     string
	fontCS     string
	lang       string
	bold       bool
	italic     bool
	underline  bool
	strike     bool
	rtl        bool
	hasRTL     bool
	hasColor   bool
	color      dmlColorSpec
}

// smartArtTextPara 表示SmartArt文本框内的单个段落
type smartArtTextPara struct {
	align         string
	hasAlign      bool
	rtl           bool
	bullet        string
	runs          []smartArtTextRun
	defFontSize   float64
	defFontFamily string
	defFontEA     string
	defFontCS     string
	defLang       string
	defBold       bool
	defItalic     bool
	hasDefColor   bool
	defColor      dmlColorSpec
}

// smartArtTextBody 表示SmartArt形状内部<dsp:txBody>的边距、对齐、竖排模式、同级缩放上限与段落列表
type smartArtTextBody struct {
	lIns     float64
	tIns     float64
	rIns     float64
	bIns     float64
	anchor   string
	wrap     bool
	rot      float64
	vert     string
	maxScale float64
	paras    []smartArtTextPara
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

// smartArtDataNode 表示diagrams/dataN.xml数据模型中的逻辑节点树项
type smartArtDataNode struct {
	id       string
	kind     string
	text     string
	lines    []string
	blipRID  string
	children []*smartArtDataNode
}

// smartArtCardSpec 描述降级布局同级卡片同步字号计算所需的文本与目标矩形
type smartArtCardSpec struct {
	title   string
	details []string
	rect    gfxgo.Rect
	center  bool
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

// smartArtStyleContext 汇聚配色方案、QuickStyle、文档主题与节点modelId追溯状态供所有降级布局共享
type smartArtStyleContext struct {
	colors       *smartArtColorTheme
	quickStyle   *smartArtQuickStyle
	theme        *themeData
	clrMap       map[string]string
	palette      []gfxgo.Color
	elemModelIDs map[int]string
}

// renderSmartArtToSceneElements 优先按预计算drawingN.xml高保真还原SmartArt，缺失时自动降级为拓扑矢量排版
// 入参: pkg OPC文档包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt五类关系标识, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtToSceneElements(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if pkg == nil || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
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
			dataXML, _ = pkg.readPart(target)
		}
	}
	drawingPart := locateSmartArtDrawingPart(pkg, sourcePart, relIDs, dataXML, dataPart)
	if drawingPart != "" {
		if drawXML, err := pkg.readPart(drawingPart); err == nil && len(drawXML) > 0 {
			if elems := renderSmartArtDrawingXML(drawXML, pkg, drawingPart, th, clrMap, fonts, bounds); len(elems) > 0 {
				return elems
			}
		}
	}
	var layoutXML, colorXML, quickStyleXML []byte
	if relIDs.LayoutRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.LayoutRID); ok && target != "" {
			layoutXML, _ = pkg.readPart(target)
		}
	}
	if relIDs.ColorRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.ColorRID); ok && target != "" {
			colorXML, _ = pkg.readPart(target)
		}
	}
	if relIDs.QuickStyleRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.QuickStyleRID); ok && target != "" {
			quickStyleXML, _ = pkg.readPart(target)
		}
	} else if rel, ok := pkg.firstRelByType(sourcePart, relTypeDiagramQuickStyle); ok {
		if target := pkg.resolveTarget(sourcePart, rel.Target); target != "" {
			quickStyleXML, _ = pkg.readPart(target)
		}
	}
	if len(dataXML) == 0 {
		if rel, ok := pkg.firstRelByType(sourcePart, relTypeDiagramData); ok {
			dataPart = pkg.resolveTarget(sourcePart, rel.Target)
			dataXML, _ = pkg.readPart(dataPart)
		}
	}
	if len(dataXML) == 0 {
		return nil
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
	return renderSmartArtDataFallbackStyled(dataXML, layoutXML, colorXML, quickStyleXML, th, clrMap, fonts, bounds, resolveBlip, nil)
}

// locateSmartArtDrawingPart 按显式关系ID、dataModelExt扩展ID、同序号推断及关系类型依次定位drawingN.xml
// 入参: pkg OPC文档包, sourcePart 引用源部件路径, relIDs SmartArt五类关系标识, dataXML 数据部件XML字节, dataPart 数据部件路径
// 返回: string 命中的drawing部件路径，未找到返回空串
func locateSmartArtDrawingPart(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs, dataXML []byte, dataPart string) string {
	if relIDs.DrawingRID != "" {
		if target, ok := pkg.resolveRel(sourcePart, relIDs.DrawingRID); ok && pkg.hasPart(target) {
			return target
		}
	}
	if len(dataXML) > 0 {
		if extRID := extractSmartArtDrawingRelID(dataXML); extRID != "" {
			if target, ok := pkg.resolveRel(sourcePart, extRID); ok && pkg.hasPart(target) {
				return target
			}
			if dataPart != "" {
				if target, ok := pkg.resolveRel(dataPart, extRID); ok && pkg.hasPart(target) {
					return target
				}
			}
		}
	}
	if dataPart != "" {
		dir, base := path.Split(dataPart)
		lowBase := strings.ToLower(base)
		if strings.HasPrefix(lowBase, "data") && strings.HasSuffix(lowBase, ".xml") {
			candidate := dir + "drawing" + base[4:]
			if pkg.hasPart(candidate) {
				return candidate
			}
		}
	}
	if rel, ok := pkg.firstRelByType(sourcePart, relTypeDiagramDrawing); ok {
		target := pkg.resolveTarget(sourcePart, rel.Target)
		if pkg.hasPart(target) {
			return target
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
	return renderSmartArtDrawingXMLWithResolver(data, resolveBlip, theme, clrMap, fonts, bounds)
}

// renderSmartArtDrawingXMLWithResolver 使用自定义图片解析回调渲染<dsp:drawing>预计算形状树
// 入参: data drawing部件XML字节, resolveBlip 图片关系ID解析回调, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 渲染后的场景元素切片
func renderSmartArtDrawingXMLWithResolver(data []byte, resolveBlip func(rid string) ([]byte, string, bool), theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if len(data) == 0 || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	nodes := parseSmartArtDrawingTree(data)
	if len(nodes) == 0 {
		return nil
	}
	srcBounds, ok := measureSmartArtTreeBounds(nodes, gfxgo.Identity())
	if !ok || srcBounds.Width() <= 1e-6 || srcBounds.Height() <= 1e-6 {
		return nil
	}
	sx := bounds.Width() / srcBounds.Width()
	sy := bounds.Height() / srcBounds.Height()
	scale := math.Min(sx, sy)
	tx := bounds.Min.X + (bounds.Width()-srcBounds.Width()*scale)*0.5 - srcBounds.Min.X*scale
	ty := bounds.Min.Y + (bounds.Height()-srcBounds.Height()*scale)*0.5 - srcBounds.Min.Y*scale
	fitMat := gfxgo.Translate(tx, ty).Mul(gfxgo.Scale(scale, scale))
	var out []SceneElement
	renderSmartArtDrawNodes(nodes, fitMat, th, clrMap, fonts, resolveBlip, &out)
	return out
}

// extractSmartArtParts 从OPC包完整提取SmartArt的五类XML部件及drawingN/dataN引用的全部内嵌图片资源
// 入参: pkg OPC文档包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt五类关系标识
// 返回: *SmartArtParts 脱离源包自包含的SmartArt资源包，未找到任何部件时返回nil
func extractSmartArtParts(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs) *SmartArtParts {
	if pkg == nil {
		return nil
	}
	parts := &SmartArtParts{}
	readByRel := func(rid, fallbackRelType string) (string, []byte) {
		if rid != "" {
			if target, ok := pkg.resolveRel(sourcePart, rid); ok && target != "" {
				if data, err := pkg.readPart(target); err == nil && len(data) > 0 {
					return target, bytes.Clone(data)
				}
			}
		}
		if fallbackRelType != "" {
			if rel, ok := pkg.firstRelByType(sourcePart, fallbackRelType); ok {
				if target := pkg.resolveTarget(sourcePart, rel.Target); target != "" {
					if data, err := pkg.readPart(target); err == nil && len(data) > 0 {
						return target, bytes.Clone(data)
					}
				}
			}
		}
		return "", nil
	}
	dataPart, dataXML := readByRel(relIDs.DataRID, relTypeDiagramData)
	_, layoutXML := readByRel(relIDs.LayoutRID, relTypeDiagramLayout)
	_, styleXML := readByRel(relIDs.QuickStyleRID, relTypeDiagramQuickStyle)
	_, colorXML := readByRel(relIDs.ColorRID, relTypeDiagramColors)
	drawingPart := locateSmartArtDrawingPart(pkg, sourcePart, relIDs, dataXML, dataPart)
	var drawingXML []byte
	if drawingPart != "" {
		if raw, err := pkg.readPart(drawingPart); err == nil && len(raw) > 0 {
			drawingXML = bytes.Clone(raw)
		}
	}
	if len(dataXML) == 0 && len(layoutXML) == 0 && len(styleXML) == 0 && len(colorXML) == 0 && len(drawingXML) == 0 {
		return nil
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
	return parts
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
		if elems := renderSmartArtDrawingXMLWithResolver(parts.DrawingXML, resolveBlip, th, clrMap, fonts, bounds); len(elems) > 0 {
			return elems
		}
	}
	if len(parts.DataXML) > 0 {
		return renderSmartArtDataFallbackStyled(parts.DataXML, parts.LayoutXML, parts.ColorXML, parts.QuickStyleXML, th, clrMap, fonts, bounds, resolveBlip, nil)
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

// smartArtReplaceXMLTextNodes 在保留XML全部标签与格式属性前提下精准替换DrawingML段落内<a:t>文本节点(支持跨Run拆分占位符)
// 入参: rawXML 原始XML字节, keys 按长度降序排列的待替换键切片, replacements 替换映射表
// 返回: []byte 替换后的XML字节, int 实际替换次数
func smartArtReplaceXMLTextNodes(rawXML []byte, keys []string, replacements map[string]string) ([]byte, int) {
	if len(rawXML) == 0 || len(keys) == 0 {
		return rawXML, 0
	}
	type textSpan struct {
		innerStart int
		innerEnd   int
		text       string
	}
	type paraGroup struct {
		spans []textSpan
	}
	sc := newXMLScanner(rawXML)
	var groups []paraGroup
	var curPara *paraGroup
	paraDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if sc.isLocal("p") {
				paraDepth++
				if paraDepth == 1 {
					groups = append(groups, paraGroup{})
					curPara = &groups[len(groups)-1]
				}
			} else if paraDepth > 0 && sc.isLocal("t") {
				innerStart := sc.pos
				txt := sc.readElementText()
				innerEnd := sc.tagStart
				if innerStart >= 0 && innerEnd >= innerStart && innerEnd <= len(rawXML) && curPara != nil {
					curPara.spans = append(curPara.spans, textSpan{innerStart: innerStart, innerEnd: innerEnd, text: txt})
				}
			}
		case xmlEnd:
			if sc.isLocal("p") && paraDepth > 0 {
				paraDepth--
				if paraDepth == 0 {
					curPara = nil
				}
			}
		}
	}
	if len(groups) == 0 {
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
	type textMatch struct {
		start int
		end   int
		val   string
	}
	type editPatch struct {
		start int
		end   int
		val   string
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
		if full == "" {
			continue
		}
		var matches []textMatch
		for pos := 0; pos < len(full); {
			matched := false
			for _, k := range sortedKeys {
				if strings.HasPrefix(full[pos:], k) {
					matches = append(matches, textMatch{start: pos, end: pos + len(k), val: replacements[k]})
					pos += len(k)
					totalCount++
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
		if len(matches) == 0 {
			continue
		}
		mi := 0
		for i, sp := range grp.spans {
			s0, s1 := spanStarts[i], spanEnds[i]
			for mi < len(matches) && matches[mi].end <= s0 {
				mi++
			}
			var sb strings.Builder
			cur := s0
			for j := mi; j < len(matches) && matches[j].start < s1; j++ {
				m := matches[j]
				if m.start > cur {
					sb.WriteString(full[cur:m.start])
				}
				if m.start >= s0 && m.start < s1 {
					sb.WriteString(m.val)
				}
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
			if newText != sp.text {
				patches = append(patches, editPatch{start: sp.innerStart, end: sp.innerEnd, val: newText})
			}
		}
	}
	if len(patches) == 0 {
		return rawXML, 0
	}
	sort.Slice(patches, func(i, j int) bool { return patches[i].start < patches[j].start })
	out := make([]byte, 0, len(rawXML)+64)
	cursor := 0
	for _, pt := range patches {
		if pt.start < cursor {
			continue
		}
		out = append(out, rawXML[cursor:pt.start]...)
		out = appendXMLEscaped(out, pt.val)
		cursor = pt.end
	}
	out = append(out, rawXML[cursor:]...)
	return out, totalCount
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
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("spTree") {
			return scanSmartArtShapeTree(sc)
		}
	}
	return nil
}

// scanSmartArtShapeTree 扫描<dsp:spTree>或<dsp:grpSp>内部的形状、连接线与子组合节点
// 入参: sc XML流式扫描器
// 返回: []*smartArtDrawNode 解析出的子节点切片
func scanSmartArtShapeTree(sc *xmlScanner) []*smartArtDrawNode {
	var nodes []*smartArtDrawNode
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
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
					if n := scanSmartArtGroupNode(sc); n != nil {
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
	return nodes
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

// scanSmartArtGroupNode 扫描<dsp:grpSp>组合变换与递归子形状列表
// 入参: sc XML流式扫描器
// 返回: *smartArtDrawNode 解析出的组合节点
func scanSmartArtGroupNode(sc *xmlScanner) *smartArtDrawNode {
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
					if ch := scanSmartArtGroupNode(sc); ch != nil {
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
					if sc.kind == xmlStart {
						sc.skipElement()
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
					if sc.kind == xmlStart {
						pDepth := 1
						for pDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if pDepth == 1 {
									switch string(sc.local) {
									case "buChar":
										p.bullet = sc.attrValue("char")
									case "buNone":
										p.bullet = ""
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
					applySmartArtRunProps(sc, &r.fontSize, &r.fontFamily, &r.fontEA, &r.fontCS, &r.lang, &r.bold, &r.italic, &r.underline, &r.strike, &r.hasColor, &r.color)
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
	if sz, ok := parseFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
		*fontSize = sz / 100.0
	}
	if b, ok := sc.attrString("b"); ok {
		*bold = parseXMLBoolAttr(b)
	}
	if it, ok := sc.attrString("i"); ok {
		*italic = parseXMLBoolAttr(it)
	}
	if u, ok := sc.attrString("u"); ok && u != "" && u != "none" {
		*underline = true
	}
	if st, ok := sc.attrString("strike"); ok && st != "" && st != "noStrike" {
		*strike = true
	}
	if lang != nil {
		if lv, ok := sc.attrString("lang"); ok && lv != "" {
			*lang = lv
		}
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
				case "solidFill":
					fill := scanDMLFill(sc)
					if fill.Kind == dmlFillSolid && fill.Color.Kind != dmlColorNone {
						*hasColor = true
						*color = fill.Color
					}
					continue
				case "latin":
					if fontFamily != nil {
						if tf := sc.attrValue("typeface"); tf != "" {
							*fontFamily = tf
						}
					}
				case "ea":
					if fontEA != nil {
						if tf := sc.attrValue("typeface"); tf != "" {
							*fontEA = tf
						}
					}
				case "cs":
					if fontCS != nil {
						if tf := sc.attrValue("typeface"); tf != "" {
							*fontCS = tf
						}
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
			if cb, ok := measureSmartArtTreeBounds(n.children, gm); ok {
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
	siblingMinScale := 1.0
	for _, n := range nodes {
		if n.isGroup || n.isCxn || n.txBody == nil || len(n.txBody.paras) == 0 {
			continue
		}
		txXf := n.spPr.Transform
		if n.hasTxXfrm && (n.txXfrm.W > 0 || n.txXfrm.H > 0) {
			txXf = n.txXfrm
		}
		if txXf.W <= 2 || txXf.H <= 2 {
			continue
		}
		normParas := smartArtNormalizeParas(n.txBody, theme)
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
			renderSmartArtDrawNodes(n.children, gm, theme, clrMap, fonts, resolveBlip, out)
			continue
		}
		sp := n.spPr
		if sp.PresetGeom == "" && sp.CustomGeom == nil {
			if n.isCxn {
				sp.PresetGeom = "line"
			} else {
				sp.PresetGeom = "rect"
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
				if !n.isCxn {
					tbCopy.maxScale = siblingMinScale
				}
				renderSmartArtTextBody(&tbCopy, txXf, parentMat, n.style, hasDarkFill, theme, clrMap, fonts, out)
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

// smartArtNormalizeParas 将SmartArt文本框段落按三槽主题字体执行多脚本拆Run与默认样式补全
// 入参: tb 文本框结构, theme 文档主题数据
// 返回: []smartArtTextPara 完成多脚本拆分与默认字体补全的段落列表
func smartArtNormalizeParas(tb *smartArtTextBody, theme *themeData) []smartArtTextPara {
	out := make([]smartArtTextPara, 0, len(tb.paras))
	for _, p := range tb.paras {
		pRuns := make([]smartArtTextRun, 0, len(p.runs)+1)
		appendSplit := func(base smartArtTextRun) {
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
		if p.bullet != "" && len(p.runs) > 0 {
			appendSplit(smartArtTextRun{
				text:       p.bullet + " ",
				fontSize:   p.defFontSize,
				fontFamily: p.defFontFamily,
				fontEA:     p.defFontEA,
				fontCS:     p.defFontCS,
				lang:       p.defLang,
				bold:       p.defBold,
				italic:     p.defItalic,
				rtl:        p.rtl,
				hasRTL:     true,
				hasColor:   p.hasDefColor,
				color:      p.defColor,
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
		out = append(out, smartArtTextPara{align: al, rtl: p.rtl, runs: pRuns})
	}
	return out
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
			scaled := make([]smartArtTextRun, len(np.runs))
			for i, r := range np.runs {
				sr := r
				sr.fontSize = math.Max(sr.fontSize*scale, 1.0)
				scaled[i] = sr
			}
			wrapped := wrapSmartArtParagraphLines(scaled, wrapW, fonts, defFamily, math.Max(smartArtDefaultFontPt*scale, 1.0))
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
				if lw > maxW {
					maxW = lw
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
	normParas := smartArtNormalizeParas(tb, theme)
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
		scaledRuns := make([]smartArtTextRun, len(np.runs))
		for i, r := range np.runs {
			sr := r
			sr.fontSize = math.Max(sr.fontSize*effScale, 1.0)
			scaledRuns[i] = sr
		}
		wrapped := wrapSmartArtParagraphLines(scaledRuns, wrapW, fonts, defFamily, math.Max(smartArtDefaultFontPt*effScale, 1.0))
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
			lines = append(lines, laidOutLine{align: np.align, rtl: np.rtl, runs: wl, height: lh})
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
			spans := reorderBidiRuns(texts, runRTL, ln.rtl)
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
		switch ln.align {
		case "r":
			curX = boxFullW - boxR - lineW
		case "l", "just":
			curX = boxL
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

// renderSmartArtDataFallback 在缺失预计算drawing部件时依据data/layout/colors与媒体解析器生成矢量降级布局
// 入参: dataXML 数据模型XML字节, layoutXML 布局定义XML字节, colorXML 配色定义XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调
// 返回: []SceneElement 降级排版生成的场景元素切片
func renderSmartArtDataFallback(dataXML, layoutXML, colorXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool)) []SceneElement {
	return renderSmartArtDataFallbackStyled(dataXML, layoutXML, colorXML, nil, theme, clrMap, fonts, bounds, resolveBlip, nil)
}

// renderSmartArtDataFallbackStyled 综合data/layout/colors/quickStyle四部件与媒体解析器生成完整矢量降级布局并可选记录图元到modelId映射
// 入参: dataXML 数据模型XML字节, layoutXML 布局定义XML字节, colorXML 配色定义XML字节, quickStyleXML 快速样式XML字节, theme 文档主题数据, clrMap 颜色映射表, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调, elemModelIDs 可选的场景图元索引到逻辑节点modelId映射输出
// 返回: []SceneElement 降级排版生成的场景元素切片
func renderSmartArtDataFallbackStyled(dataXML, layoutXML, colorXML, quickStyleXML []byte, theme *themeData, clrMap map[string]string, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool), elemModelIDs map[int]string) []SceneElement {
	if len(dataXML) == 0 || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	roots := parseSmartArtDataModel(dataXML)
	if len(roots) == 0 {
		return nil
	}
	colorTheme := parseSmartArtColorTheme(colorXML, th, clrMap)
	quickStyle := parseSmartArtQuickStyle(quickStyleXML)
	palette := colorTheme.paletteFallback(th, clrMap)
	ctx := &smartArtStyleContext{
		colors:       colorTheme,
		quickStyle:   quickStyle,
		theme:        th,
		clrMap:       clrMap,
		palette:      palette,
		elemModelIDs: elemModelIDs,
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

// parseSmartArtDataModel 解析diagrams/dataN.xml中的ptLst节点文本、图片引用与cxnLst父子层次树
// 入参: dataXML 数据模型XML字节
// 返回: []*smartArtDataNode 顶级逻辑节点列表
func parseSmartArtDataModel(dataXML []byte) []*smartArtDataNode {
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
				var curPara strings.Builder
				paraDepth := 0
				for ptDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if sc.isLocal("p") && sc.kind == xmlStart {
							paraDepth++
							if paraDepth == 1 {
								curPara.Reset()
							}
						} else if sc.isLocal("blip") {
							if rid := sc.attrValue("embed"); rid != "" && nd.blipRID == "" {
								nd.blipRID = rid
							}
						} else if paraDepth > 0 && sc.isLocal("t") && sc.kind == xmlStart {
							curPara.WriteString(sc.readElementText())
							continue
						}
						if sc.kind == xmlStart {
							ptDepth++
						}
					case xmlEnd:
						if sc.isLocal("p") && paraDepth > 0 {
							paraDepth--
							if paraDepth == 0 {
								if line := strings.TrimSpace(curPara.String()); line != "" {
									nd.lines = append(nd.lines, line)
								}
							}
						}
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

// parseSmartArtQuickStyle 解析diagrams/quickStyle*.xml中全部styleLbl的fillRef/lnRef/effectRef/fontRef及3D属性
// 入参: quickStyleXML 快速样式部件XML字节
// 返回: *smartArtQuickStyle 解析后的QuickStyle样式表
func parseSmartArtQuickStyle(quickStyleXML []byte) *smartArtQuickStyle {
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

// layoutSmartArtProcess 以横向圆角步骤卡片或Chevron箭头序列排版流程型SmartArt并统一同级字号与QuickStyle样式
// 入参: nodes 顶级逻辑节点列表, chevron 是否采用燕尾箭头样式, ctx 样式配置指针, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtProcess(nodes []*smartArtDataNode, chevron bool, ctx *smartArtStyleContext, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	cols := n
	rows := 1
	if n > 5 {
		cols = int(math.Ceil(float64(n) / 2.0))
		rows = 2
	}
	gapX := math.Min(18.0, area.Width()*0.04)
	if chevron {
		gapX = math.Min(6.0, area.Width()*0.015)
	}
	gapY := math.Min(16.0, area.Height()*0.08)
	cardW := (area.Width() - gapX*float64(cols-1)) / float64(cols)
	cardH := (area.Height() - gapY*float64(rows-1)) / float64(rows)
	baseSize := math.Min(11.0, cardH*0.22)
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
		if chevron {
			tip := math.Min(cardW*0.22, cardH*0.45)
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
		if !chevron && i+1 < n && (i+1)%cols != 0 {
			p0 := gfxgo.Pt(x+cardW+2, y+cardH*0.5)
			p1 := gfxgo.Pt(x+cardW+gapX-2, y+cardH*0.5)
			smartArtDrawArrow(p0, p1, connCol, connW, &out)
		}
		textRect := gfxgo.RectXYWH(x+6, y+5, cardW-12, cardH-10)
		if chevron {
			tip := math.Min(cardW*0.22, cardH*0.45)
			textRect = gfxgo.RectXYWH(x+tip*0.75, y+5, cardW-tip*1.5, cardH-10)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: textRect, center: true}
		textCols[i] = textCol
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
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
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(cardRect.Min.X+5, cardRect.Min.Y+4, math.Max(cardRect.Width()-10, 0), math.Max(cardRect.Height()-8, 0)), center: true}
		textCols[i] = textCol
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		sIdx := len(out)
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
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
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	cols := 3
	if n <= 3 {
		cols = n
	} else if n > 6 {
		cols = int(math.Ceil(math.Sqrt(float64(n) * 1.35)))
	}
	rows := int(math.Ceil(float64(n) / float64(cols)))
	gapX := math.Min(18.0, area.Width()*0.045)
	gapY := math.Min(18.0, area.Height()*0.08)
	cardW := (area.Width() - gapX*float64(cols-1)) / float64(cols)
	cardH := (area.Height() - gapY*float64(rows-1)) / float64(rows)
	baseSize := math.Min(11.0, cardH*0.24)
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
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(rect.Min.X+6, rect.Min.Y+5, rect.Width()-12, rect.Height()-10), center: true}
		textCols[i] = textCol
	}
	for i := 0; i+1 < n; i++ {
		r0, r1 := i/cols, (i+1)/cols
		a, b := rects[i], rects[i+1]
		if r0 == r1 {
			if b.Min.X > a.Min.X {
				smartArtDrawArrow(gfxgo.Pt(a.Max.X+2, a.Center().Y), gfxgo.Pt(b.Min.X-2, b.Center().Y), connCol, connW, &out)
			} else {
				smartArtDrawArrow(gfxgo.Pt(a.Min.X-2, a.Center().Y), gfxgo.Pt(b.Max.X+2, b.Center().Y), connCol, connW, &out)
			}
		} else {
			smartArtDrawArrow(gfxgo.Pt(a.Center().X, a.Max.Y+2), gfxgo.Pt(b.Center().X, b.Min.Y-2), connCol, connW, &out)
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

// smartArtHierarchyLeafCount 递归统计组织架构树主干占据的叶子宽度单位数（忽略侧挂助理节点，支持任意深层树并防护环路）
// 入参: n 逻辑数据节点指针
// 返回: int 叶子宽度单位数，最小为1
func smartArtHierarchyLeafCount(n *smartArtDataNode) int {
	return smartArtHierarchyLeafCountVisited(n, make(map[*smartArtDataNode]bool))
}

// smartArtHierarchyLeafCountVisited 在已访问节点集合保护下递归统计子树主干叶子宽度单位数
// 入参: n 逻辑数据节点指针, visited 已访问节点集合
// 返回: int 叶子宽度单位数，最小为1
func smartArtHierarchyLeafCountVisited(n *smartArtDataNode, visited map[*smartArtDataNode]bool) int {
	if n == nil || visited[n] {
		return 1
	}
	visited[n] = true
	_, subs := smartArtSplitHierarchyChildren(n)
	if len(subs) == 0 {
		return 1
	}
	sum := 0
	for _, ch := range subs {
		if ch == nil || visited[ch] {
			continue
		}
		sum += smartArtHierarchyLeafCountVisited(ch, visited)
	}
	if sum < 1 {
		return 1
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
	maxDepth := 0
	asstRowsAtDepth := make(map[int]int)
	visitedMeasure := make(map[*smartArtDataNode]bool)
	var measureTree func(n *smartArtDataNode, d int)
	measureTree = func(n *smartArtDataNode, d int) {
		if n == nil || visitedMeasure[n] {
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
	for _, r := range roots {
		if r == nil {
			continue
		}
		measureTree(r, 0)
		if !visitedLeaves[r] {
			totalLeaves += smartArtHierarchyLeafCountVisited(r, visitedLeaves)
		}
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
				rect:   gfxgo.RectXYWH(rect.Min.X+4, rect.Min.Y+3, rect.Width()-8, rect.Height()-6),
				center: true,
			},
		})
	}
	visitedDraw := make(map[*smartArtDataNode]bool)
	var drawTree func(n *smartArtDataNode, depth int, x0, x1 float64) gfxgo.Rect
	drawTree = func(n *smartArtDataNode, depth int, x0, x1 float64) gfxgo.Rect {
		if n == nil || visitedDraw[n] {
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
				w := smartArtHierarchyLeafCount(ch)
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
		w := area.Width() * float64(smartArtHierarchyLeafCount(r)) / float64(totalLeaves)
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
	maxDepth := 0
	leafCounts := make(map[*smartArtDataNode]int)
	visitedCount := make(map[*smartArtDataNode]bool)
	var countLeaves func(n *smartArtDataNode, d int) int
	countLeaves = func(n *smartArtDataNode, d int) int {
		if n == nil || visitedCount[n] {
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
		if n == nil || visitedDraw[n] {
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
			spec:    smartArtCardSpec{title: n.text, rect: gfxgo.RectXYWH(rect.Min.X+4, rect.Min.Y+2, rect.Width()-8, rect.Height()-4), center: true},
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
	var countSubRows func(n *smartArtDataNode) int
	countSubRows = func(n *smartArtDataNode) int {
		if n == nil || visitedCount[n] {
			return 0
		}
		visitedCount[n] = true
		tot := 1
		for _, ch := range n.children {
			tot += countSubRows(ch)
		}
		return tot
	}
	maxColRows := 1
	for _, mg := range managers {
		if r := countSubRows(mg); r > maxColRows {
			maxColRows = r
		}
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.04
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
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
	rowGap := math.Min(10.0, area.Height()/float64(max(totalRows*4, 1)))
	boxH := (area.Height() - rowGap*float64(totalRows-1)) / float64(totalRows)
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
		placed = append(placed, placedHang{
			groupKey: groupKey,
			modelID:  modelID,
			textCol:  tc,
			spec:     smartArtCardSpec{title: text, rect: gfxgo.RectXYWH(rect.Min.X+4, rect.Min.Y+2, rect.Width()-8, rect.Height()-4), center: true},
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
		colGap := math.Min(12.0, area.Width()*0.03)
		colW := (area.Width() - colGap*float64(nCols-1)) / float64(nCols)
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
				if len(children) == 0 {
					return
				}
				step := math.Min(10.0, colW*0.12)
				spineX := parentRect.Min.X + step
				indentX := spineX + step
				if indentX+minChildW > colRight {
					indentX = math.Max(colX, colRight-minChildW)
					spineX = math.Min(spineX, math.Max(colX, indentX-math.Min(step, 4.0)))
				}
				childW := math.Max(colRight-indentX, 0)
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
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := math.Min(10.0, math.Min(area.Width(), area.Height())*0.04)
	cw := (area.Width() - gap*float64(cols-1)) / float64(cols)
	ch := (area.Height() - gap*float64(rows-1)) / float64(rows)
	baseSize := math.Min(11.0, ch*0.22)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		r := i / cols
		c := i % cols
		rect := gfxgo.RectXYWH(area.Min.X+float64(c)*(cw+gap), area.Min.Y+float64(r)*(ch+gap), cw, ch)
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
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(rect.Min.X+8, rect.Min.Y+6, rect.Width()-16, rect.Height()-12), center: true}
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
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := math.Min(12.0, math.Min(area.Width(), area.Height())*0.04)
	cardW := (area.Width() - gap*float64(cols-1)) / float64(cols)
	cardH := (area.Height() - gap*float64(rows-1)) / float64(rows)
	imgH := cardH * 0.58
	txtH := cardH - imgH
	baseSize := math.Min(10.5, txtH*0.28)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		r := i / cols
		c := i % cols
		x := area.Min.X + float64(c)*(cardW+gap)
		y := area.Min.Y + float64(r)*(cardH+gap)
		cardRect := gfxgo.RectXYWH(x, y, cardW, cardH)
		rad := math.Min(8.0, math.Min(cardW, cardH)*0.1)
		fillP, fill, st, tc, eff := ctx.resolveNodeVisual("node0", i, n, cardRect, 1.0)
		sIdx := len(out)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: smartArtRoundRectPath(cardRect, rad), Fill: fillP, FillRule: gfxgo.FillNonZero, Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1, Effects: eff},
		})
		imgPad := math.Min(6.0, cardW*0.06)
		imgRect := gfxgo.RectXYWH(x+imgPad, y+imgPad, cardW-2*imgPad, math.Max(imgH-imgPad*1.5, 10))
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
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(x+6, y+imgH+2, cardW-12, math.Max(txtH-6, 8)), center: true}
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
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := math.Min(8.0, area.Height()*0.04)
	rowH := (area.Height() - gap*float64(n-1)) / float64(n)
	badgeW := math.Min(area.Width()*0.18, math.Max(28.0, rowH*0.9))
	badgeSize := math.Min(12.0, rowH*0.42)
	bodySize := math.Min(10.5, rowH*0.32)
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
		textRect := gfxgo.RectXYWH(area.Min.X+badgeW+8, y+4, area.Width()-badgeW-14, rowH-8)
		bodyCards[i] = smartArtCardSpec{title: title, details: bullets, rect: textRect, center: false}
	}
	badgeScale := smartArtSyncCardsScale(badgeCards, badgeSize, theme, fonts)
	bodyScale := smartArtSyncCardsScale(bodyCards, bodySize, theme, fonts)
	for i := 0; i < n; i++ {
		sIdx := len(out)
		smartArtDrawCardTextThemed(badgeCards[i].title, nil, badgeCards[i].rect, badgeCols[i], badgeSize, true, badgeScale, theme, fonts, &out)
		smartArtDrawCardTextThemed(bodyCards[i].title, bodyCards[i].details, bodyCards[i].rect, rgb8Color(0x1F, 0x1F, 0x1F), bodySize, false, bodyScale, theme, fonts, &out)
		ctx.tagElems(sIdx, len(out), nodes[i].id)
	}
	return out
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

// smartArtSyncCardsScale 计算同级卡片组的统一最小字号缩放比例
// 入参: cards 同级卡片规格切片, baseSize 基准字号, theme 文档主题数据, fonts 字体目录
// 返回: float64 统一最小缩放比例(0.05..1.0)
func smartArtSyncCardsScale(cards []smartArtCardSpec, baseSize float64, theme *themeData, fonts *fontCatalog) float64 {
	minScale := 1.0
	for _, c := range cards {
		if c.rect.Width() <= 4 || c.rect.Height() <= 4 {
			continue
		}
		tb := smartArtBuildCardTextBody(c.title, c.details, baseSize, c.center)
		if tb == nil {
			continue
		}
		xf := dmlTransform{X: c.rect.Min.X, Y: c.rect.Min.Y, W: c.rect.Width(), H: c.rect.Height()}
		normParas := smartArtNormalizeParas(tb, theme)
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

// NewSmartArt 以指定布局标识创建结构化SmartArt图示模型（支持12类标准布局名或完整layoutDef URI）
// 入参: layoutID 布局标识（如list/process/chevron/hierarchy/cycle/radial/matrix/pyramid/venn/funnel/bullseye/picture）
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

// smartArtBuildDrawingXMLFromScene 将布局引擎生成的场景图元序列化为绑定modelId的标准<dsp:drawing>XML部件
// 入参: elems 布局引擎生成的场景图元切片, bounds 目标画布矩形, parts 目标SmartArtParts, imgRIDByHash 图片摘要到关系ID映射, nextRID 下一个可用关系编号指针, elemModelIDs 场景图元索引到逻辑节点modelId映射, presByNode 逻辑节点ID到演示节点modelId映射
// 返回: []byte 序列化后的dsp:drawing XML字节切片
func smartArtBuildDrawingXMLFromScene(elems []SceneElement, bounds gfxgo.Rect, parts *SmartArtParts, imgRIDByHash map[[32]byte]string, nextRID *int, elemModelIDs map[int]string, presByNode map[string]string) []byte {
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
			for seg := range p.Segments() {
				switch seg.Verb {
				case gfxgo.VerbMove:
					buf = append(buf, `<a:moveTo><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P0.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P0.Y), 10)
					buf = append(buf, `"/></a:moveTo>`...)
				case gfxgo.VerbLine:
					buf = append(buf, `<a:lnTo><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P0.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P0.Y), 10)
					buf = append(buf, `"/></a:lnTo>`...)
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
				case gfxgo.VerbCubic:
					buf = append(buf, `<a:cubicBezTo><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P0.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P0.Y), 10)
					buf = append(buf, `"/><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P1.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P1.Y), 10)
					buf = append(buf, `"/><a:pt x="`...)
					buf = strconv.AppendInt(buf, ptX(seg.P2.X), 10)
					buf = append(buf, `" y="`...)
					buf = strconv.AppendInt(buf, ptY(seg.P2.Y), 10)
					buf = append(buf, `"/></a:cubicBezTo>`...)
				case gfxgo.VerbClose:
					buf = append(buf, `<a:close/>`...)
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
				rid = "rId" + strconv.Itoa(*nextRID)
				*nextRID++
				ext, _ := smartArtMediaContentType(el.Image.Format, el.Image.Data)
				imgKey := "image" + strconv.Itoa(*nextRID-1) + "." + ext
				if parts.Images == nil {
					parts.Images = make(map[string][]byte)
				}
				if parts.ImageRels == nil {
					parts.ImageRels = make(map[string]string)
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
			tw := math.Max(tx.Width+4, tx.FontSize*float64(utf8.RuneCountInString(tx.Text))*0.7+4)
			th := math.Max(tx.Height, tx.FontSize*1.35)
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
			buf = append(buf, `"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></dsp:spPr><dsp:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" wrap="none" anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="`...)
			fs := tx.FontSize
			if fs <= 0 {
				fs = smartArtDefaultFontPt
			}
			buf = strconv.AppendInt(buf, int64(math.Round(fs*100.0)), 10)
			buf = append(buf, '"')
			if tx.Bold {
				buf = append(buf, ` b="1"`...)
			}
			if tx.Italic {
				buf = append(buf, ` i="1"`...)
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

// smartArtBuildLayoutDefXML 生成符合ECMA-376 DrawingML Diagram规范的完整<dgm:layoutDef>与<dgm:layoutNode>结构
// 入参: title 布局标题或短名, layoutURI 标准布局URI, kind 对应布局类型枚举
// 返回: []byte 序列化后的layoutDef XML字节切片
func smartArtBuildLayoutDefXML(title, layoutURI string, kind smartArtLayoutKind) []byte {
	algType := "lin"
	algParams := `<dgm:param type="linDir" val="fromT"/>`
	shapeType := "roundRect"
	varExtra := ""
	needSibTrans := false
	switch kind {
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
		algParams = `<dgm:param type="grDir" val="tL"/><dgm:param type="flowDir" val="row"/><dgm:param type="contDir" val="sameDir"/>`
		needSibTrans = true
	case smartArtLayoutHierarchy:
		algType = "hierRoot"
		algParams = `<dgm:param type="hierAlign" val="tCtrCh"/>`
		varExtra = `<dgm:orgChart val="1"/>`
	case smartArtLayoutHorizHierarchy:
		algType = "hierRoot"
		algParams = `<dgm:param type="growDir" val="tR"/><dgm:param type="linDir" val="fromL"/>`
	case smartArtLayoutHangingOrgChart:
		algType = "hierRoot"
		algParams = `<dgm:param type="hierAlign" val="lHang"/>`
		varExtra = `<dgm:orgChart val="1"/>`
	case smartArtLayoutCycle, smartArtLayoutRadial:
		algType = "cycle"
		algParams = `<dgm:param type="stAng" val="0"/><dgm:param type="spanAng" val="360"/>`
		shapeType = "ellipse"
		needSibTrans = true
	case smartArtLayoutMatrix:
		algType = "snake"
		algParams = `<dgm:param type="grDir" val="tL"/><dgm:param type="flowDir" val="row"/>`
	case smartArtLayoutPyramid:
		algType = "pyra"
		algParams = `<dgm:param type="linDir" val="fromT"/>`
		shapeType = "trapezoid"
	case smartArtLayoutFunnel:
		algType = "pyra"
		algParams = `<dgm:param type="linDir" val="fromB"/>`
		shapeType = "trapezoid"
	case smartArtLayoutVenn, smartArtLayoutBullseye:
		algType = "composite"
		algParams = ""
		shapeType = "ellipse"
	case smartArtLayoutPicture:
		algType = "lin"
		algParams = `<dgm:param type="linDir" val="fromL"/>`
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
	buf = append(buf, `</dgm:alg><dgm:shape type="none"/><dgm:presOf/><dgm:forEach name="nodes" axis="ch" ptType="node"><dgm:layoutNode name="node" styleLbl="node0"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/><dgm:shape type="`...)
	buf = append(buf, shapeType...)
	buf = append(buf, `"><dgm:adjLst/></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/></dgm:layoutNode>`...)
	if needSibTrans {
		buf = append(buf, `<dgm:forEach name="sibTransLoop" axis="followSib" ptType="sibTrans" cnt="1"><dgm:layoutNode name="sibTrans" styleLbl="sibTrans"><dgm:alg type="conn"/><dgm:shape type="rightArrow"/><dgm:presOf/></dgm:layoutNode></dgm:forEach>`...)
	}
	buf = append(buf, `</dgm:forEach></dgm:layoutNode></dgm:layoutDef>`...)
	return buf
}

// ParseSmartArtModel 从既有SmartArtParts反向解析结构化节点树、布局标识、配色方案与图片回可编辑SmartArtModel
// 入参: parts 自包含SmartArt资源包指针
// 返回: *SmartArtModel 可编辑SmartArt模型指针, error 解析失败或入参为空错误
func ParseSmartArtModel(parts *SmartArtParts) (*SmartArtModel, error) {
	if parts == nil {
		return nil, fmt.Errorf("%w: smartart parts", ErrNilArgument)
	}
	layoutID := "list"
	if len(parts.LayoutXML) > 0 {
		sc := newXMLScanner(parts.LayoutXML)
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
		}
	}
	w, h := 480.0, 270.0
	if len(parts.DrawingXML) > 0 {
		sc := newXMLScanner(parts.DrawingXML)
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
		LayoutID: layoutID,
		Width:    w,
		Height:   h,
	}
	if len(parts.ColorXML) > 0 {
		ct := parseSmartArtColorTheme(parts.ColorXML, builtinDefaultTheme, nil)
		if len(ct.defFill.colors) > 0 {
			m.ColorScheme = append([]gfxgo.Color(nil), ct.defFill.colors...)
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
			}
			if len(nd.lines) > 0 {
				sn.Text = nd.lines[0]
				if len(nd.lines) > 1 {
					sn.Details = append([]string(nil), nd.lines[1:]...)
				}
			} else {
				sn.Text = nd.text
			}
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

// lookupColorLabel 按精确标签名与node0兜底查找colors*.xml样式标签定义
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

// lookupQuickLabel 按精确标签名与node0兜底查找quickStyle*.xml样式标签定义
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
					Color: gfxgo.Color{R: 0, G: 0, B: 0, A: 0.24},
					Blur:  3.0,
					Dist:  2.0,
					Dir:   45,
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
	m.nextID++
	node := &SmartArtNode{
		ID:      fmt.Sprintf("{SA-NODE-%d}", m.nextID),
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
// 入参: layoutID 布局标识（支持12类标准布局名或完整layoutDef URI）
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
	layoutURI := strings.TrimSpace(m.LayoutID)
	if layoutURI == "" {
		layoutURI = "list"
	}
	if !strings.HasPrefix(strings.ToLower(layoutURI), "urn:") {
		layoutURI = "urn:microsoft.com/office/officeart/2005/8/layout/" + layoutURI
	}
	ptBuf = append(ptBuf, `<dgm:pt modelId="`+docID+`" type="doc"><dgm:prSet loTypeId="`...)
	ptBuf = appendXMLEscaped(ptBuf, layoutURI)
	ptBuf = append(ptBuf, `" qsTypeId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/colorful"/></dgm:pt>`...)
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
					localNextID++
					nid = fmt.Sprintf("{SA-NODE-%d}", localNextID)
					localIDs[n] = nid
				}
			}
			presSeq++
			pid := fmt.Sprintf("{SA-PRES-%d}", presSeq)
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
			} else {
				ptBuf = append(ptBuf, `<dgm:spPr/>`...)
			}
			ptBuf = append(ptBuf, `<dgm:t><a:bodyPr/><a:lstStyle/>`...)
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
			cxnBuf = append(cxnBuf, `<dgm:cxn modelId="{SA-CXN-`...)
			cxnBuf = strconv.AppendInt(cxnBuf, int64(cxnID), 10)
			cxnID++
			cxnBuf = append(cxnBuf, `}" type="parOf" srcId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, parentID)
			cxnBuf = append(cxnBuf, `" destId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, nid)
			cxnBuf = append(cxnBuf, `" srcOrd="`...)
			cxnBuf = strconv.AppendInt(cxnBuf, int64(ord), 10)
			cxnBuf = append(cxnBuf, `" destOrd="0"/>`...)
			cxnBuf = append(cxnBuf, `<dgm:cxn modelId="{SA-CXN-`...)
			cxnBuf = strconv.AppendInt(cxnBuf, int64(cxnID), 10)
			cxnID++
			cxnBuf = append(cxnBuf, `}" type="presOf" srcId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, nid)
			cxnBuf = append(cxnBuf, `" destId="`...)
			cxnBuf = appendXMLEscaped(cxnBuf, pid)
			cxnBuf = append(cxnBuf, `" srcOrd="0" destOrd="0"/>`...)
			cxnBuf = append(cxnBuf, `<dgm:cxn modelId="{SA-CXN-`...)
			cxnBuf = strconv.AppendInt(cxnBuf, int64(cxnID), 10)
			cxnID++
			cxnBuf = append(cxnBuf, `}" type="presParOf" srcId="`...)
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
	var dataBuf []byte
	dataBuf = append(dataBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	dataBuf = append(dataBuf, `<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dgm:ptLst>`...)
	dataBuf = append(dataBuf, ptBuf...)
	dataBuf = append(dataBuf, presPtBuf...)
	dataBuf = append(dataBuf, `</dgm:ptLst><dgm:cxnLst>`...)
	dataBuf = append(dataBuf, cxnBuf...)
	dataBuf = append(dataBuf, `</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId1" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`...)
	parts.DataXML = dataBuf
	shortID := smartArtNormalizeLayoutShortID(layoutURI)
	kind, okKind := smartArtLayoutURIMap[shortID]
	if !okKind {
		kind = smartArtLayoutURIMap[strings.TrimRight(shortID, "0123456789")]
	}
	parts.LayoutXML = smartArtBuildLayoutDefXML(m.LayoutID, layoutURI, kind)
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
	parts.QuickStyleXML = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"><dgm:styleLbl name="node0"><dgm:style><a:lnRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dgm:style></dgm:styleLbl><dgm:styleLbl name="sibTrans"><dgm:style><a:lnRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef></dgm:style></dgm:styleLbl></dgm:styleDef>`)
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
