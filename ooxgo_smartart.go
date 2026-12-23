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
	smartArtLayoutHierarchy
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
	var layoutXML, colorXML []byte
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
	return renderSmartArtDataFallback(dataXML, layoutXML, colorXML, th, clrMap, fonts, bounds, resolveBlip)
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
			*xmlPtr = remapVMLRelIDs(*xmlPtr, remap)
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
		return renderSmartArtDataFallback(parts.DataXML, parts.LayoutXML, parts.ColorXML, th, clrMap, fonts, bounds, resolveBlip)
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
		var walk func(nodes []*smartArtDataNode)
		walk = func(nodes []*smartArtDataNode) {
			for _, n := range nodes {
				if n == nil {
					continue
				}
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
		var walkDraw func(list []*smartArtDrawNode)
		walkDraw = func(list []*smartArtDrawNode) {
			for _, n := range list {
				if n == nil {
					continue
				}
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
		spanModified := false
		for i := range grp.spans {
			cur := grp.spans[i].text
			cnt := 0
			for _, k := range keys {
				if n := strings.Count(cur, k); n > 0 {
					cur = strings.ReplaceAll(cur, k, replacements[k])
					cnt += n
				}
			}
			if cnt > 0 {
				grp.spans[i].text = cur
				patches = append(patches, editPatch{start: grp.spans[i].innerStart, end: grp.spans[i].innerEnd, val: cur})
				totalCount += cnt
				spanModified = true
			}
		}
		if len(grp.spans) > 1 {
			var joined strings.Builder
			for _, sp := range grp.spans {
				joined.WriteString(sp.text)
			}
			full := joined.String()
			crossCnt := 0
			for _, k := range keys {
				if n := strings.Count(full, k); n > 0 {
					full = strings.ReplaceAll(full, k, replacements[k])
					crossCnt += n
				}
			}
			if crossCnt > 0 {
				if spanModified {
					keep := patches[:0]
					firstStart := grp.spans[0].innerStart
					lastEnd := grp.spans[len(grp.spans)-1].innerEnd
					for _, pt := range patches {
						if pt.start < firstStart || pt.end > lastEnd {
							keep = append(keep, pt)
						}
					}
					patches = keep
				}
				patches = append(patches, editPatch{start: grp.spans[0].innerStart, end: grp.spans[0].innerEnd, val: full})
				for i := 1; i < len(grp.spans); i++ {
					patches = append(patches, editPatch{start: grp.spans[i].innerStart, end: grp.spans[i].innerEnd, val: ""})
				}
				totalCount += crossCnt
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
	boxL, boxT, boxFullW, boxFullH := tb.lIns, tb.tIns, xf.W, xf.H
	if isRotVert {
		boxW, boxH = innerH, innerW
		boxL, boxT = tb.tIns, tb.rIns
		boxFullW, boxFullH = xf.H, xf.W
		if tb.vert == "vert" {
			mat = mat.Mul(gfxgo.Translate(xf.W, 0).Mul(gfxgo.Rotate(math.Pi * 0.5)))
		} else {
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
		startY = boxFullH - tb.bIns - totalH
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
			curX = boxFullW - tb.rIns - lineW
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
	palette := parseSmartArtColors(colorXML, th, clrMap)
	kind := detectSmartArtLayoutKind(layoutXML, roots)
	switch kind {
	case smartArtLayoutProcess:
		return layoutSmartArtProcess(roots, false, palette, th, fonts, bounds)
	case smartArtLayoutChevron:
		return layoutSmartArtProcess(roots, true, palette, th, fonts, bounds)
	case smartArtLayoutHierarchy:
		return layoutSmartArtHierarchy(roots, palette, th, fonts, bounds)
	case smartArtLayoutCycle:
		return layoutSmartArtCycle(roots, false, palette, th, fonts, bounds)
	case smartArtLayoutRadial:
		return layoutSmartArtCycle(roots, true, palette, th, fonts, bounds)
	case smartArtLayoutMatrix:
		return layoutSmartArtMatrix(roots, palette, th, fonts, bounds)
	case smartArtLayoutPyramid:
		return layoutSmartArtPyramid(roots, palette, th, fonts, bounds)
	case smartArtLayoutVenn:
		return layoutSmartArtVenn(roots, palette, th, fonts, bounds)
	case smartArtLayoutFunnel:
		return layoutSmartArtFunnel(roots, palette, th, fonts, bounds)
	case smartArtLayoutBullseye:
		return layoutSmartArtBullseye(roots, palette, th, fonts, bounds)
	case smartArtLayoutPicture:
		return layoutSmartArtPicture(roots, palette, th, fonts, bounds, resolveBlip)
	default:
		return layoutSmartArtList(roots, palette, th, fonts, bounds)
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
	for _, e := range edges {
		parent, okP := nodesByID[e.srcID]
		child, okC := nodesByID[e.destID]
		if !okP || !okC || child.kind != "node" && child.kind != "asst" {
			continue
		}
		parent.children = append(parent.children, child)
		hasParent[child.id] = true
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

// parseSmartArtColors 解析diagrams/colorsN.xml填充色序列，缺失时回退主题accent1..6
// 入参: colorXML 配色部件XML字节, theme 文档主题数据, clrMap 颜色映射表
// 返回: []gfxgo.Color 解析出的调色板颜色切片
func parseSmartArtColors(colorXML []byte, theme *themeData, clrMap map[string]string) []gfxgo.Color {
	var palette []gfxgo.Color
	if len(colorXML) > 0 {
		sc := newXMLScanner(colorXML)
		inFill := false
		fillDepth := 0
		for sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if sc.isLocal("fillClrLst") {
					inFill = true
					fillDepth = sc.depth
					continue
				}
				if inFill && isDMLColorTag(sc.local) {
					spec := scanDMLColorElement(sc)
					if c, ok := theme.resolveColor(spec, clrMap, nil); ok {
						palette = append(palette, c)
					}
					continue
				}
			case xmlEnd:
				if inFill && sc.depth <= fillDepth {
					inFill = false
				}
			}
		}
	}
	if len(palette) > 0 {
		return palette
	}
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

// detectSmartArtLayoutKind 根据layoutN.xml语义标识与节点拓扑识别最佳降级布局类型
// 入参: layoutXML 布局定义XML字节, roots 顶级逻辑节点列表
// 返回: smartArtLayoutKind 识别出的降级布局枚举
func detectSmartArtLayoutKind(layoutXML []byte, roots []*smartArtDataNode) smartArtLayoutKind {
	if len(layoutXML) > 0 {
		low := strings.ToLower(string(layoutXML))
		switch {
		case strings.Contains(low, "venn"):
			return smartArtLayoutVenn
		case strings.Contains(low, "funnel") || strings.Contains(low, "invertedpyramid"):
			return smartArtLayoutFunnel
		case strings.Contains(low, "bullseye") || strings.Contains(low, "target") || strings.Contains(low, "concentric") || strings.Contains(low, "relationship"):
			return smartArtLayoutBullseye
		case strings.Contains(low, "picture") || strings.Contains(low, "photo") || strings.Contains(low, "piclist") || strings.Contains(low, "image"):
			return smartArtLayoutPicture
		case strings.Contains(low, "chevron") || strings.Contains(low, "arrowprocess"):
			return smartArtLayoutChevron
		case strings.Contains(low, "process") || strings.Contains(low, "arrow") || strings.Contains(low, "timeline"):
			return smartArtLayoutProcess
		case strings.Contains(low, "hierarchy") || strings.Contains(low, "orgchart") || strings.Contains(low, "hierchild"):
			return smartArtLayoutHierarchy
		case strings.Contains(low, "radial"):
			return smartArtLayoutRadial
		case strings.Contains(low, "cycle"):
			return smartArtLayoutCycle
		case strings.Contains(low, "matrix") || strings.Contains(low, "grid"):
			return smartArtLayoutMatrix
		case strings.Contains(low, "pyramid"):
			return smartArtLayoutPyramid
		case strings.Contains(low, "list"):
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

// layoutSmartArtProcess 以横向圆角步骤卡片或Chevron箭头序列排版流程型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, chevron 是否采用燕尾箭头样式, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtProcess(nodes []*smartArtDataNode, chevron bool, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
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
	for i, nd := range nodes {
		r := i / cols
		c := i % cols
		x := area.Min.X + float64(c)*(cardW+gapX)
		y := area.Min.Y + float64(r)*(cardH+gapY)
		fill := palette[i%len(palette)]
		var path gfxgo.Path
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
			path = pb.Build()
		} else {
			path = smartArtRoundRectPath(gfxgo.RectXYWH(x, y, cardW, cardH), math.Min(8.0, math.Min(cardW, cardH)*0.15))
		}
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     path,
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		if !chevron && i+1 < n && (i+1)%cols != 0 {
			p0 := gfxgo.Pt(x+cardW+2, y+cardH*0.5)
			p1 := gfxgo.Pt(x+cardW+gapX-2, y+cardH*0.5)
			smartArtDrawArrow(p0, p1, rgb8Color(0x59, 0x59, 0x59), 1.5, &out)
		}
		textCol := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			textCol = rgb8Color(0x1F, 0x1F, 0x1F)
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
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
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

// smartArtHierarchyLeafCount 递归统计组织架构树主干占据的水平叶子宽度单位数（忽略侧挂助理节点）
// 入参: n 逻辑数据节点指针
// 返回: int 叶子宽度单位数，最小为1
func smartArtHierarchyLeafCount(n *smartArtDataNode) int {
	if n == nil {
		return 1
	}
	_, subs := smartArtSplitHierarchyChildren(n)
	if len(subs) == 0 {
		return 1
	}
	sum := 0
	for _, ch := range subs {
		sum += smartArtHierarchyLeafCount(ch)
	}
	if sum < 1 {
		return 1
	}
	return sum
}

// layoutSmartArtHierarchy 按树层深度、侧挂助理行槽与子树叶宽排版组织架构图及正交连线
// 入参: roots 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtHierarchy(roots []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	if len(roots) == 0 {
		return nil
	}
	maxDepth := 0
	asstRowsAtDepth := make(map[int]int)
	var measureTree func(n *smartArtDataNode, d int)
	measureTree = func(n *smartArtDataNode, d int) {
		if d > maxDepth {
			maxDepth = d
		}
		assts, subs := smartArtSplitHierarchyChildren(n)
		if len(assts) > 0 {
			rows := (len(assts) + 1) / 2
			if rows > asstRowsAtDepth[d] {
				asstRowsAtDepth[d] = rows
			}
		}
		for _, ch := range subs {
			measureTree(ch, d+1)
		}
	}
	totalLeaves := 0
	for _, r := range roots {
		measureTree(r, 0)
		totalLeaves += smartArtHierarchyLeafCount(r)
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
	rowGap := math.Min(18.0, area.Height()*0.07)
	colGap := math.Min(12.0, area.Width()*0.03)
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
		textCol  gfxgo.Color
		spec     smartArtCardSpec
	}
	var placedCards []placedHierCard
	var out []SceneElement
	lineCol := rgb8Color(0x66, 0x66, 0x66)
	drawBox := func(rect gfxgo.Rect, fill gfxgo.Color, text string, groupKey int) {
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(6.0, boxH*0.18)),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		placedCards = append(placedCards, placedHierCard{
			groupKey: groupKey,
			textCol:  tc,
			spec: smartArtCardSpec{
				title:  text,
				rect:   gfxgo.RectXYWH(rect.Min.X+4, rect.Min.Y+3, rect.Width()-8, rect.Height()-6),
				center: true,
			},
		})
	}
	var drawTree func(n *smartArtDataNode, depth int, x0, x1 float64) gfxgo.Rect
	drawTree = func(n *smartArtDataNode, depth int, x0, x1 float64) gfxgo.Rect {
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
		fill := palette[depth%len(palette)]
		drawBox(rect, fill, n.text, depth)
		assts, subs := smartArtSplitHierarchyChildren(n)
		asstH := boxH * 0.86
		asstW := math.Min(bw*0.92, math.Max((x1-x0)*0.42-colGap*0.5, 24.0))
		if asstW > area.Width()*0.38 {
			asstW = area.Width() * 0.38
		}
		trunkBottomY := rect.Max.Y
		var pb gfxgo.PathBuilder
		if len(assts) > 0 {
			asstFill := applyDMLColorMods(palette[(depth+1)%len(palette)], []dmlColorMod{{Kind: dmlModTint, Value: 0.72}})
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
				drawBox(arect, asstFill, an.text, 1000+depth)
				pb.MoveTo(gfxgo.Pt(cx, amidY))
				pb.LineTo(gfxgo.Pt(attachX, amidY))
			}
		}
		if len(subs) > 0 {
			childTotal := 0
			for _, ch := range subs {
				childTotal += smartArtHierarchyLeafCount(ch)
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
			for ci, ch := range subs {
				w := (x1 - x0) * float64(smartArtHierarchyLeafCount(ch)) / float64(childTotal)
				cr := drawTree(ch, depth+1, curX, curX+w)
				ccx := cr.Center().X
				if ci == 0 || ccx < firstX {
					firstX = ccx
				}
				if ci == 0 || ccx > lastX {
					lastX = ccx
				}
				pb.MoveTo(gfxgo.Pt(ccx, midY))
				pb.LineTo(gfxgo.Pt(ccx, cr.Min.Y))
				curX += w
			}
			pb.MoveTo(gfxgo.Pt(firstX, midY))
			pb.LineTo(gfxgo.Pt(lastX, midY))
		} else if len(assts) > 0 {
			pb.MoveTo(gfxgo.Pt(cx, rect.Max.Y))
			pb.LineTo(gfxgo.Pt(cx, trunkBottomY))
		}
		if len(subs) > 0 || len(assts) > 0 {
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    pb.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(lineCol), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
		}
		return rect
	}
	curX := area.Min.X
	for _, r := range roots {
		w := area.Width() * float64(smartArtHierarchyLeafCount(r)) / float64(totalLeaves)
		drawTree(r, 0, curX, curX+w)
		curX += w
	}
	baseSize := math.Min(10.5, boxH*0.28)
	groupSpecs := make(map[int][]smartArtCardSpec)
	for _, pc := range placedCards {
		groupSpecs[pc.groupKey] = append(groupSpecs[pc.groupKey], pc.spec)
	}
	groupScales := make(map[int]float64, len(groupSpecs))
	for gk, specs := range groupSpecs {
		groupScales[gk] = smartArtSyncCardsScale(specs, baseSize, theme, fonts)
	}
	for _, pc := range placedCards {
		smartArtDrawCardTextThemed(pc.spec.title, pc.spec.details, pc.spec.rect, pc.textCol, baseSize, pc.spec.center, groupScales[pc.groupKey], theme, fonts, &out)
	}
	return out
}

// layoutSmartArtCycle 以环形循环或辐射卫星圆拓扑排版Cycle/Radial类型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, radial 是否采用中心辐射布局, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtCycle(nodes []*smartArtDataNode, radial bool, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	cx, cy := bounds.Center().X, bounds.Center().Y
	minSide := math.Min(bounds.Width(), bounds.Height())
	var out []SceneElement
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
					Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x7F, 0x7F, 0x7F)), Width: 1.25, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
			fill := palette[(i+1)%len(palette)]
			var cp gfxgo.PathBuilder
			cp.AddCircle(gfxgo.Pt(sx, sy), satR)
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     cp.Build(),
					Fill:     SolidScenePaint(fill),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.25, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
			tc := gfxgo.White
			if colorLuminance(fill) >= 0.62 {
				tc = rgb8Color(0x1F, 0x1F, 0x1F)
			}
			title, bullets := smartArtNodeTitleAndBullets(nodes[i+1])
			satCards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(sx-satR*0.8, sy-satR*0.7, satR*1.6, satR*1.4), center: true}
			satCols[i] = tc
		}
		satScale := smartArtSyncCardsScale(satCards, satBaseSize, theme, fonts)
		for i, card := range satCards {
			smartArtDrawCardTextThemed(card.title, card.details, card.rect, satCols[i], satBaseSize, card.center, satScale, theme, fonts, &out)
		}
		var centerP gfxgo.PathBuilder
		centerP.AddCircle(gfxgo.Pt(cx, cy), centerR)
		cFill := palette[0]
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     centerP.Build(),
				Fill:     SolidScenePaint(cFill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.5, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(cFill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		title, bullets := smartArtNodeTitleAndBullets(nodes[0])
		smartArtDrawCardTextThemed(title, bullets, gfxgo.RectXYWH(cx-centerR*0.8, cy-centerR*0.7, centerR*1.6, centerR*1.4), tc, math.Min(11.0, centerR*0.35), true, 1.0, theme, fonts, &out)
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
			Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xA6, 0xA6, 0xA6)), Width: 1.5, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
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
		smartArtDrawArrow(gfxgo.Pt(ax-tx*4, ay-ty*4), gfxgo.Pt(ax+tx*5, ay+ty*5), rgb8Color(0x59, 0x59, 0x59), 1.5, &out)
		fill := palette[i%len(palette)]
		var cp gfxgo.PathBuilder
		cp.AddCircle(gfxgo.Pt(nx, ny), nodeR)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     cp.Build(),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.25, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(nx-nodeR*0.82, ny-nodeR*0.72, nodeR*1.64, nodeR*1.44), center: true}
		cols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, cols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtMatrix 以匀称行列网格卡片排版矩阵型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtMatrix(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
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
		fill := palette[i%len(palette)]
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(rect, math.Min(8.0, math.Min(cw, ch)*0.12)),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(rect.Min.X+8, rect.Min.Y+6, rect.Width()-16, rect.Height()-12), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtPyramid 自顶向下按等高阶梯梯形排版金字塔型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtPyramid(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.05
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := 3.0
	layerH := (area.Height() - gap*float64(n-1)) / float64(n)
	cx := area.Center().X
	baseSize := math.Min(10.5, layerH*0.36)
	cards := make([]smartArtCardSpec, n)
	textCols := make([]gfxgo.Color, n)
	var out []SceneElement
	for i, nd := range nodes {
		y0 := area.Min.Y + float64(i)*(layerH+gap)
		y1 := y0 + layerH
		topHalf := (area.Width() * 0.5) * (float64(i) / float64(n))
		botHalf := (area.Width() * 0.5) * (float64(i+1) / float64(n))
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(cx-topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+botHalf, y1))
		pb.LineTo(gfxgo.Pt(cx-botHalf, y1))
		pb.Close()
		fill := palette[i%len(palette)]
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     pb.Build(),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		midW := (topHalf + botHalf) * 0.9
		if midW < 24 {
			midW = math.Max(botHalf*1.4, 24)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(cx-midW*0.5, y0+2, midW, layerH-4), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtVenn 以半透明交叠圆拓扑排版维恩图(Venn)型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtVenn(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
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
		fill := palette[i%len(palette)]
		var cp gfxgo.PathBuilder
		cp.AddCircle(gfxgo.Pt(vx, vy), r)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     cp.Build(),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.5, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  0.62,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(lx-r*0.62, ly-r*0.48, r*1.24, r*0.96), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtFunnel 自顶向下按由宽到窄倒梯形排版漏斗型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtFunnel(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
	n := len(nodes)
	if n == 0 {
		return nil
	}
	pad := math.Min(bounds.Width(), bounds.Height()) * 0.05
	area := gfxgo.RectXYWH(bounds.Min.X+pad, bounds.Min.Y+pad, bounds.Width()-2*pad, bounds.Height()-2*pad)
	gap := 3.0
	layerH := (area.Height() - gap*float64(n-1)) / float64(n)
	cx := area.Center().X
	minHalf := area.Width() * 0.14
	maxHalf := area.Width() * 0.50
	baseSize := math.Min(10.5, layerH*0.36)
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
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(cx-topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+topHalf, y0))
		pb.LineTo(gfxgo.Pt(cx+botHalf, y1))
		pb.LineTo(gfxgo.Pt(cx-botHalf, y1))
		pb.Close()
		fill := palette[i%len(palette)]
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     pb.Build(),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		midW := (topHalf + botHalf) * 0.88
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(cx-midW*0.5, y0+2, midW, layerH-4), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtBullseye 以偏底对齐的同心圆环排版靶心/关系型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtBullseye(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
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
		fill := palette[i%len(palette)]
		var cp gfxgo.PathBuilder
		cp.AddCircle(gfxgo.Pt(cx, ringCY), r)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     cp.Build(),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.5, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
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
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtPicture 以带上部图片框与下部标题要点的卡片网格排版图片列表型SmartArt
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域, resolveBlip 图片关系ID解析回调
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtPicture(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect, resolveBlip func(string) ([]byte, string, bool)) []SceneElement {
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
		fill := palette[i%len(palette)]
		cardRect := gfxgo.RectXYWH(x, y, cardW, cardH)
		rad := math.Min(8.0, math.Min(cardW, cardH)*0.1)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(cardRect, rad),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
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
				Kind: SceneElementImage,
				Image: &SceneImage{
					Data:    imgBytes,
					Format:  imgFmt,
					Bounds:  imgRect,
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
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
				Path: &ScenePath{
					Path:     iconPB.Build(),
					Fill:     SolidScenePaint(fill),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  0.45,
				},
			})
		}
		tc := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			tc = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		title, bullets := smartArtNodeTitleAndBullets(nd)
		cards[i] = smartArtCardSpec{title: title, details: bullets, rect: gfxgo.RectXYWH(x+6, y+imgH+2, cardW-12, math.Max(txtH-6, 8)), center: true}
		textCols[i] = tc
	}
	scale := smartArtSyncCardsScale(cards, baseSize, theme, fonts)
	for i, card := range cards {
		smartArtDrawCardTextThemed(card.title, card.details, card.rect, textCols[i], baseSize, card.center, scale, theme, fonts, &out)
	}
	return out
}

// layoutSmartArtList 以带左侧主题色徽章条的纵向圆角卡片列表排版List型SmartArt并统一同级字号
// 入参: nodes 顶级逻辑节点列表, palette 调色板颜色切片, theme 文档主题数据, fonts 字体目录, bounds 目标绘制区域
// 返回: []SceneElement 排版生成的场景元素切片
func layoutSmartArtList(nodes []*smartArtDataNode, palette []gfxgo.Color, theme *themeData, fonts *fontCatalog, bounds gfxgo.Rect) []SceneElement {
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
		fill := palette[i%len(palette)]
		tintBg := applyDMLColorMods(fill, []dmlColorMod{{Kind: dmlModTint, Value: 0.16}})
		cardRect := gfxgo.RectXYWH(area.Min.X, y, area.Width(), rowH)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(cardRect, math.Min(6.0, rowH*0.2)),
				Fill:     SolidScenePaint(tintBg),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(fill), Width: 0.75, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		badgeRect := gfxgo.RectXYWH(area.Min.X, y, badgeW, rowH)
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     smartArtRoundRectPath(badgeRect, math.Min(6.0, rowH*0.2)),
				Fill:     SolidScenePaint(fill),
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		badgeTC := gfxgo.White
		if colorLuminance(fill) >= 0.62 {
			badgeTC = rgb8Color(0x1F, 0x1F, 0x1F)
		}
		badgeCards[i] = smartArtCardSpec{title: strconv.Itoa(i + 1), rect: badgeRect, center: true}
		badgeCols[i] = badgeTC
		title, bullets := smartArtNodeTitleAndBullets(nd)
		textRect := gfxgo.RectXYWH(area.Min.X+badgeW+8, y+4, area.Width()-badgeW-14, rowH-8)
		bodyCards[i] = smartArtCardSpec{title: title, details: bullets, rect: textRect, center: false}
	}
	badgeScale := smartArtSyncCardsScale(badgeCards, badgeSize, theme, fonts)
	bodyScale := smartArtSyncCardsScale(bodyCards, bodySize, theme, fonts)
	for i := 0; i < n; i++ {
		smartArtDrawCardTextThemed(badgeCards[i].title, nil, badgeCards[i].rect, badgeCols[i], badgeSize, true, badgeScale, theme, fonts, &out)
		smartArtDrawCardTextThemed(bodyCards[i].title, bodyCards[i].details, bodyCards[i].rect, rgb8Color(0x1F, 0x1F, 0x1F), bodySize, false, bodyScale, theme, fonts, &out)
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

// smartArtBuildDrawingXMLFromScene 将12类布局引擎生成的场景图元序列化为标准<dsp:drawing>XML部件
// 入参: elems 布局引擎生成的场景图元切片, bounds 目标画布矩形, parts 目标SmartArtParts（用于按SHA-256去重登记图片）, imgRIDByHash 图片摘要到关系ID映射, nextRID 下一个可用关系编号指针
// 返回: []byte 序列化后的dsp:drawing XML字节切片
func smartArtBuildDrawingXMLFromScene(elems []SceneElement, bounds gfxgo.Rect, parts *SmartArtParts, imgRIDByHash map[[32]byte]string, nextRID *int) []byte {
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
	for _, el := range elems {
		switch el.Kind {
		case SceneElementPath:
			if el.Path == nil || el.Path.Path.Empty() {
				continue
			}
			p := el.Path.Path
			if !el.Path.Matrix.IsIdentity() {
				p = p.Transform(el.Path.Matrix)
			}
			rb := p.Bounds()
			if rb.Width() <= 0.05 && rb.Height() <= 0.05 {
				continue
			}
			wEMU := ptToEMU(math.Max(rb.Width(), 0.5))
			hEMU := ptToEMU(math.Max(rb.Height(), 0.5))
			buf = append(buf, `<dsp:sp modelId="{SA-SP-`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `}"`...)
			buf = append(buf, `><dsp:nvSpPr><dsp:cNvPr id="`...)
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
			buf = append(buf, `<dsp:sp modelId="{SA-IMG-`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `}"><dsp:nvSpPr><dsp:cNvPr id="`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `" name="Image `...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="`...)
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
			buf = append(buf, `<dsp:sp modelId="{SA-TX-`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `}"><dsp:nvSpPr><dsp:cNvPr id="`...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `" name="Text `...)
			buf = strconv.AppendInt(buf, int64(shapeID), 10)
			buf = append(buf, `"/><dsp:cNvSpPr txBox="1"/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="`...)
			buf = strconv.AppendInt(buf, ptToEMU(tx.X-bounds.Min.X), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, ptToEMU(tx.Y-bounds.Min.Y), 10)
			buf = append(buf, `"/><a:ext cx="`...)
			buf = strconv.AppendInt(buf, ptToEMU(tw), 10)
			buf = append(buf, `" cy="`...)
			buf = strconv.AppendInt(buf, ptToEMU(th), 10)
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

// BuildParts 基于当前结构化SmartArt模型生成合规dgm:dataModel、layoutDef、colorsDef、styleDef与复用12类布局几何引擎的dsp:drawing完整部件包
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
	var ptBuf []byte
	var cxnBuf []byte
	cxnID := 1
	localNextID := m.nextID
	localIDs := make(map[*SmartArtNode]string)
	visited := make(map[*SmartArtNode]bool)
	ptBuf = append(ptBuf, `<dgm:pt modelId="`+docID+`" type="doc"/>`...)
	var emitNodes func(parentID string, list []*SmartArtNode)
	emitNodes = func(parentID string, list []*SmartArtNode) {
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
			ptType := "node"
			if n.IsAssistant {
				ptType = "asst"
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
			if len(n.Children) > 0 {
				emitNodes(nid, n.Children)
			}
		}
	}
	emitNodes(docID, m.Nodes)
	var dataBuf []byte
	dataBuf = append(dataBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	dataBuf = append(dataBuf, `<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dgm:ptLst>`...)
	dataBuf = append(dataBuf, ptBuf...)
	dataBuf = append(dataBuf, `</dgm:ptLst><dgm:cxnLst>`...)
	dataBuf = append(dataBuf, cxnBuf...)
	dataBuf = append(dataBuf, `</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId1" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`...)
	parts.DataXML = dataBuf
	layoutURI := strings.TrimSpace(m.LayoutID)
	if layoutURI == "" {
		layoutURI = "list"
	}
	if !strings.HasPrefix(strings.ToLower(layoutURI), "urn:") {
		layoutURI = "urn:microsoft.com/office/officeart/2005/8/layout/" + layoutURI
	}
	var loBuf []byte
	loBuf = append(loBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	loBuf = append(loBuf, `<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="`...)
	loBuf = appendXMLEscaped(loBuf, layoutURI)
	loBuf = append(loBuf, `"><dgm:title val="`...)
	loBuf = appendXMLEscaped(loBuf, m.LayoutID)
	loBuf = append(loBuf, `"/><dgm:layoutNode name="diagram"/></dgm:layoutDef>`...)
	parts.LayoutXML = loBuf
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
	clrBuf = append(clrBuf, `</dgm:fillClrLst></dgm:styleLbl></dgm:colorsDef>`...)
	parts.ColorXML = clrBuf
	parts.QuickStyleXML = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"><dgm:styleLbl name="node0"/></dgm:styleDef>`)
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
	elems := renderSmartArtDataFallback(parts.DataXML, parts.LayoutXML, parts.ColorXML, builtinDefaultTheme, nil, nil, bounds, resolveBlip)
	parts.DrawingXML = smartArtBuildDrawingXMLFromScene(elems, bounds, parts, imgRIDByHash, &nextRID)
	return parts, nil
}
