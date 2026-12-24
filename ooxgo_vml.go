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
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// VML形状种类与默认坐标尺寸常量
const (
	vmlKindShape vmlShapeKind = iota
	vmlKindRect
	vmlKindOval
	vmlKindRoundRect
	vmlKindLine
	vmlKindPolyline
	vmlKindArc
	vmlKindCurve
	vmlKindGroup
)

// VML默认坐标系维度与文本框默认内边距常量
const (
	vmlDefaultCoordSize   = 21600.0
	vmlDefaultInsetHorzPt = 7.2
	vmlDefaultInsetVertPt = 3.6
	vmlDefaultStrokePt    = 0.75
	vmlFixedPointDivisor  = 65536.0
)

// vmlBuiltinShapeTypes 定义Office高频内置VML shapetype模板预设表
var vmlBuiltinShapeTypes = map[string]vmlShapeType{
	"_x0000_t1": {
		ID: "_x0000_t1", SPT: "1", CoordW: 21600, CoordH: 21600,
		Path: "m,l,21600r21600,l21600,xe",
	},
	"_x0000_t2": {
		ID: "_x0000_t2", SPT: "2", CoordW: 21600, CoordH: 21600, Adj: "3600",
		Path: "m@0,qy0,@0l0,@2qx@0,21600l@1,21600qy21600,@2l21600,@0qx@1,0xe",
		Formulas: []vmlFormula{
			{Eqn: "val #0"},
			{Eqn: "sum 21600 0 @0"},
			{Eqn: "sum 21600 0 @0"},
		},
	},
	"_x0000_t3": {
		ID: "_x0000_t3", SPT: "3", CoordW: 21600, CoordH: 21600,
		Path: "al10800,10800,10800,10800,0,23592960e",
	},
	"_x0000_t5": {
		ID: "_x0000_t5", SPT: "5", CoordW: 21600, CoordH: 21600,
		Path: "m10800,l,10800,10800,21600,21600,10800xe",
	},
	"_x0000_t6": {
		ID: "_x0000_t6", SPT: "6", CoordW: 21600, CoordH: 21600, Adj: "10800",
		Path:     "m@0,l,21600,21600,21600xe",
		Formulas: []vmlFormula{{Eqn: "val #0"}},
	},
	"_x0000_t7": {
		ID: "_x0000_t7", SPT: "7", CoordW: 21600, CoordH: 21600, Adj: "5400",
		Path:     "m@0,l21600,0,@1,21600,0,21600xe",
		Formulas: []vmlFormula{{Eqn: "val #0"}, {Eqn: "sum 21600 0 #0"}},
	},
	"_x0000_t13": {
		ID: "_x0000_t13", SPT: "13", CoordW: 21600, CoordH: 21600, Adj: "16200,5400",
		Path:     "m@0,l@0,@1,0,@1,0,@2,@0,@2,@0,21600,21600,10800xe",
		Formulas: []vmlFormula{{Eqn: "val #0"}, {Eqn: "val #1"}, {Eqn: "sum 21600 0 #1"}},
	},
	"_x0000_t20": {
		ID: "_x0000_t20", SPT: "20", CoordW: 21600, CoordH: 21600,
		Path: "m,l21600,21600e",
	},
	"_x0000_t32": {
		ID: "_x0000_t32", SPT: "32", CoordW: 21600, CoordH: 21600,
		Path: "m,l21600,21600e",
	},
	"_x0000_t75": {
		ID: "_x0000_t75", SPT: "75", CoordW: 21600, CoordH: 21600,
		Path: "m@4@5l@4@11@9@11@9@5xe",
		Formulas: []vmlFormula{
			{Eqn: "if lineDrawn pixelLineWidth 0"},
			{Eqn: "sum @0 1 0"},
			{Eqn: "sum 0 0 @1"},
			{Eqn: "prod @2 1 2"},
			{Eqn: "prod @3 21600 pixelWidth"},
			{Eqn: "prod @3 21600 pixelHeight"},
			{Eqn: "sum @0 0 1"},
			{Eqn: "prod @6 1 2"},
			{Eqn: "prod @7 21600 pixelWidth"},
			{Eqn: "sum @8 21600 0"},
			{Eqn: "prod @7 21600 pixelHeight"},
			{Eqn: "sum @10 21600 0"},
		},
		PreferPicture: true,
	},
	"_x0000_t136": {
		ID: "_x0000_t136", SPT: "136", CoordW: 21600, CoordH: 21600, Adj: "10800",
		Path: "m@7,l@8,m@5,21600l@6,21600e",
		Formulas: []vmlFormula{
			{Eqn: "sum #0 0 10800"},
			{Eqn: "prod #0 2 1"},
			{Eqn: "sum 21600 0 @1"},
			{Eqn: "sum 0 0 @2"},
			{Eqn: "sum 21600 0 @3"},
			{Eqn: "if @0 @3 0"},
			{Eqn: "if @0 21600 @1"},
			{Eqn: "if @0 0 @2"},
			{Eqn: "if @0 @4 21600"},
		},
		HasTextPath: true,
	},
	"_x0000_t172": {
		ID: "_x0000_t172", SPT: "172", CoordW: 21600, CoordH: 21600, Adj: "12000",
		Path:        "m,l21600,m,21600l21600,21600e",
		HasTextPath: true,
	},
	"_x0000_t202": {
		ID: "_x0000_t202", SPT: "202", CoordW: 21600, CoordH: 21600,
		Path: "m,l,21600r21600,l21600,xe",
	},
}

// vmlShapeKind 定义VML几何元素分类
type vmlShapeKind uint8

// vmlFormula 表示单个<v:f eqn="..."/>路径参数求值公式
type vmlFormula struct {
	Eqn string
}

// vmlShapeType 表示<v:shapetype>可复用的形状模板定义
type vmlShapeType struct {
	ID            string
	SPT           string
	CoordOriginX  float64
	CoordOriginY  float64
	HasCoordOrig  bool
	CoordW        float64
	CoordH        float64
	Path          string
	Adj           string
	Formulas      []vmlFormula
	HasTextPath   bool
	PreferPicture bool
}

// vmlStyle 表示VML元素CSS style解析结果
type vmlStyle struct {
	Position       string
	Left           float64
	HasLeft        bool
	Top            float64
	HasTop         bool
	MarginLeft     float64
	HasMarginLeft  bool
	MarginTop      float64
	HasMarginTop   bool
	Width          float64
	HasWidth       bool
	Height         float64
	HasHeight      bool
	WidthPct       float64
	HeightPct      float64
	Rotation       float64
	FlipX          bool
	FlipY          bool
	ZIndex         int
	HasZIndex      bool
	Hidden         bool
	HorizAlign     string
	VertAlign      string
	HorizRel       string
	VertRel        string
	WrapDistLeft   float64
	WrapDistRight  float64
	WrapDistTop    float64
	WrapDistBottom float64
	RawLeftUnit    bool
	RawTopUnit     bool
	RawWidthUnit   bool
	RawHeightUnit  bool
}

// vmlFill 表示VML形状属性与<v:fill>合并后的填充样式
type vmlFill struct {
	HasOn       bool
	On          bool
	Type        string
	Color       string
	Color2      string
	Opacity     float64
	HasOpacity  bool
	Opacity2    float64
	HasOpacity2 bool
	Angle       float64
	Focus       float64
	FocusPosX   float64
	FocusPosY   float64
	HasFocusPos bool
	Colors      string
	RID         string
}

// vmlStroke 表示VML形状属性与<v:stroke>合并后的描边样式
type vmlStroke struct {
	HasOn            bool
	On               bool
	Color            string
	Weight           float64
	HasWeight        bool
	Opacity          float64
	HasOpacity       bool
	DashStyle        string
	EndCap           string
	JoinStyle        string
	MiterLimit       float64
	LineStyle        string
	StartArrow       string
	StartArrowWidth  string
	StartArrowLength string
	EndArrow         string
	EndArrowWidth    string
	EndArrowLength   string
}

// vmlImageData 表示<v:imagedata>图片关系与裁切/色彩调节参数
type vmlImageData struct {
	RID        string
	CropLeft   float64
	CropTop    float64
	CropRight  float64
	CropBottom float64
	Gain       float64
	HasGain    bool
	BlackLevel float64
	HasBlack   bool
	Grayscale  bool
	BiLevel    bool
	ChromaKey  string
	Title      string
}

// vmlTextPath 表示<v:textpath>艺术字与文字水印定义
type vmlTextPath struct {
	On         bool
	HasOn      bool
	FitPath    bool
	FitShape   bool
	Trim       bool
	Text       string
	FontFamily string
	FontSize   float64
	HasSize    bool
	Bold       bool
	Italic     bool
	Align      string
}

// vmlTextBox 表示<v:textbox>文本框边距、标识、链式后继与内部原始XML片段
type vmlTextBox struct {
	ID          string
	NextTextBox string
	InsetL      float64
	InsetT      float64
	InsetR      float64
	InsetB      float64
	RawXML      []byte
}

// vmlWrap 表示<w10:wrap>浮动文字绕排属性
type vmlWrap struct {
	Type    string
	Side    string
	AnchorX string
	AnchorY string
}

// vmlShape 表示解析后的单个VML图形、组合、图片、文本框或文字水印节点
type vmlShape struct {
	Kind         vmlShapeKind
	ID           string
	Name         string
	Alt          string
	TypeRef      string
	SPT          string
	Style        vmlStyle
	CoordOriginX float64
	CoordOriginY float64
	HasCoordOrig bool
	CoordW       float64
	CoordH       float64
	Path         string
	Adj          string
	ArcSize      float64
	HasArcSize   bool
	From         string
	To           string
	Control1     string
	Control2     string
	Points       string
	StartAngle   float64
	EndAngle     float64
	HasAngles    bool
	Formulas     []vmlFormula
	Fill         vmlFill
	Stroke       vmlStroke
	ImageData    *vmlImageData
	TextPath     *vmlTextPath
	TextBox      *vmlTextBox
	Wrap         *vmlWrap
	Children     []vmlShape
	PathFillOK   bool
	PathStrokeOK bool
	HasPathFlags bool
}

// vmlNode 表示完整VML文档或片段的形状与模板集合
type vmlNode struct {
	Shapes     []vmlShape
	ShapeTypes map[string]vmlShapeType
}

// vmlRenderContext 提供VML渲染所需的关系资源、文本框排版回调、字体目录与页面尺寸
type vmlRenderContext struct {
	resolveRel           func(rid string) (part string, data []byte, format string)
	resolveTextBox       func(rawXML []byte, bounds gfxgo.Rect) []SceneElement
	resolveLinkedTextBox func(shapeID string, tb *vmlTextBox, bounds gfxgo.Rect, mat gfxgo.Matrix) ([]SceneElement, bool)
	fonts                *fontCatalog
	pageW                float64
	pageH                float64
}

// vmlFloatHint 描述VML图形的定位、层级、绕排与水印语义提示供上层浮动布局消费
type vmlFloatHint struct {
	Index        int
	ID           string
	Name         string
	Position     string
	Bounds       gfxgo.Rect
	ZIndex       int
	BehindDoc    bool
	HorizAlign   string
	VertAlign    string
	HorizRel     string
	VertRel      string
	WrapType     string
	WrapSide     string
	AnchorX      string
	AnchorY      string
	MarginLeft   float64
	MarginTop    float64
	MarginRight  float64
	MarginBottom float64
	Rotation     float64
	IsWatermark  bool
}

// vmlPathSegment 表示VML路径解析后的单条子路径及其nf/ns填充描边开关
type vmlPathSegment struct {
	Path     gfxgo.Path
	NoFill   bool
	NoStroke bool
}

// vmlParaTemplate 保存VML文本框原有段落的开标签及pPr/rPr样式片段用于编辑回写
type vmlParaTemplate struct {
	openTag []byte
	pPr     []byte
	rPr     []byte
}

// parseVMLDocument 解析完整VML文档字节流（如vmlDrawing*.vml）返回vmlNode
// 入参: data VML文档原始XML字节
// 返回: *vmlNode 解析出的形状与模板集合
func parseVMLDocument(data []byte) *vmlNode {
	sc := newXMLScanner(data)
	types := make(map[string]vmlShapeType)
	shapes := parseVMLSubtreeWithTypes(sc, "", types)
	return &vmlNode{Shapes: shapes, ShapeTypes: types}
}

// parseVMLSubtree 从当前xmlScanner位置扫描VML子树直到匹配的stopTag结束标签并返回已绑定模板的形状列表
// 入参: sc XML流式扫描器, stopTag 停止扫描的外层结束标签本地名
// 返回: []vmlShape 已继承模板属性的形状切片
func parseVMLSubtree(sc *xmlScanner, stopTag string) []vmlShape {
	types := make(map[string]vmlShapeType)
	return parseVMLSubtreeWithTypes(sc, stopTag, types)
}

// parseVMLSubtreeWithTypes 扫描VML子树并同步收集shapetype模板再为所有shape完成模板继承
// 入参: sc XML流式扫描器, stopTag 停止扫描的外层结束标签本地名, types 模板映射表
// 返回: []vmlShape 已继承模板属性的形状切片
func parseVMLSubtreeWithTypes(sc *xmlScanner, stopTag string, types map[string]vmlShapeType) []vmlShape {
	if sc == nil {
		return nil
	}
	var shapes []vmlShape
	depth := 1
	for sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
			if stopTag != "" && depth <= 0 {
				applyVMLShapeTypes(shapes, types)
				return shapes
			}
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "shapetype" {
				st := scanVMLShapeType(sc)
				if st.ID != "" {
					types[strings.ToLower(st.ID)] = st
				}
				if st.SPT != "" {
					types["_spt_"+st.SPT] = st
				}
				continue
			}
			if kind, ok := vmlElementKind(loc); ok {
				sh := scanVMLShapeElement(sc, kind, types)
				shapes = append(shapes, sh)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	applyVMLShapeTypes(shapes, types)
	return shapes
}

// vmlElementKind 判断XML本地标签名是否为VML图形或组合元素
// 入参: local XML元素本地标签名
// 返回: vmlShapeKind 对应的VML形状分类, bool 是否为VML图形元素
func vmlElementKind(local string) (vmlShapeKind, bool) {
	switch local {
	case "shape":
		return vmlKindShape, true
	case "rect":
		return vmlKindRect, true
	case "oval":
		return vmlKindOval, true
	case "roundrect":
		return vmlKindRoundRect, true
	case "line":
		return vmlKindLine, true
	case "polyline":
		return vmlKindPolyline, true
	case "arc":
		return vmlKindArc, true
	case "curve":
		return vmlKindCurve, true
	case "group":
		return vmlKindGroup, true
	}
	return 0, false
}

// scanVMLShapeType 扫描<v:shapetype>模板定义并消耗至对应结束标签
// 入参: sc XML流式扫描器
// 返回: vmlShapeType 解析出的形状模板定义
func scanVMLShapeType(sc *xmlScanner) vmlShapeType {
	st := vmlShapeType{
		ID:     sc.attrValue("id"),
		SPT:    vmlAttrAny(sc, "o:spt", "spt"),
		Path:   sc.attrValue("path"),
		Adj:    sc.attrValue("adj"),
		CoordW: vmlDefaultCoordSize,
		CoordH: vmlDefaultCoordSize,
	}
	if cs := sc.attrValue("coordsize"); cs != "" {
		if w, h, ok := parseVMLPair(cs); ok && w != 0 && h != 0 {
			st.CoordW, st.CoordH = w, h
		}
	}
	if co := sc.attrValue("coordorigin"); co != "" {
		if ox, oy, ok := parseVMLPair(co); ok {
			st.CoordOriginX, st.CoordOriginY = ox, oy
			st.HasCoordOrig = true
		}
	}
	if sc.kind != xmlStart {
		return st
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "f":
				if eqn := sc.attrValue("eqn"); eqn != "" {
					st.Formulas = append(st.Formulas, vmlFormula{Eqn: eqn})
				}
			case "path":
				if v := sc.attrValue("v"); v != "" {
					st.Path = v
				}
			case "textpath":
				st.HasTextPath = true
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

// scanVMLShapeElement 扫描单个VML图形或嵌套v:group子树
// 入参: sc XML流式扫描器, kind VML形状分类, types 模板映射表
// 返回: vmlShape 解析出的形状或组合节点
func scanVMLShapeElement(sc *xmlScanner, kind vmlShapeKind, types map[string]vmlShapeType) vmlShape {
	sh := vmlShape{
		Kind:         kind,
		ID:           sc.attrValue("id"),
		Name:         sc.attrValue("name"),
		Alt:          sc.attrValue("alt"),
		TypeRef:      sc.attrValue("type"),
		SPT:          vmlAttrAny(sc, "o:spt", "spt"),
		Path:         sc.attrValue("path"),
		Adj:          sc.attrValue("adj"),
		From:         sc.attrValue("from"),
		To:           sc.attrValue("to"),
		Control1:     sc.attrValue("control1"),
		Control2:     sc.attrValue("control2"),
		Points:       sc.attrValue("points"),
		Style:        parseVMLStyle(sc.attrValue("style")),
		Fill:         vmlFill{On: true, Opacity: 1, Opacity2: 1},
		Stroke:       vmlStroke{On: true, Weight: vmlDefaultStrokePt, Opacity: 1, MiterLimit: 8},
		PathFillOK:   true,
		PathStrokeOK: true,
	}
	if kind == vmlKindLine || kind == vmlKindPolyline || kind == vmlKindArc || kind == vmlKindCurve {
		sh.Fill.On = false
	}
	if cs := sc.attrValue("coordsize"); cs != "" {
		if w, h, ok := parseVMLPair(cs); ok && w != 0 && h != 0 {
			sh.CoordW, sh.CoordH = w, h
		}
	}
	if co := sc.attrValue("coordorigin"); co != "" {
		if ox, oy, ok := parseVMLPair(co); ok {
			sh.CoordOriginX, sh.CoordOriginY = ox, oy
			sh.HasCoordOrig = true
		}
	}
	if v, ok := sc.attrString("arcsize"); ok && v != "" {
		if f, fok := parseVMLFraction(v); fok {
			sh.ArcSize = clamp01(f)
			sh.HasArcSize = true
		}
	}
	if v, ok := sc.attrString("startangle"); ok && v != "" {
		if a, aok := parseVMLAngle(v); aok {
			sh.StartAngle = a
			sh.HasAngles = true
		}
	}
	if v, ok := sc.attrString("endangle"); ok && v != "" {
		if a, aok := parseVMLAngle(v); aok {
			sh.EndAngle = a
			sh.HasAngles = true
		}
	}
	if v, ok := sc.attrString("filled"); ok && v != "" {
		sh.Fill.HasOn = true
		sh.Fill.On = parseVMLBool(v, true)
	}
	if v, ok := sc.attrString("fillcolor"); ok && v != "" {
		sh.Fill.Color = v
	}
	if v, ok := sc.attrString("stroked"); ok && v != "" {
		sh.Stroke.HasOn = true
		sh.Stroke.On = parseVMLBool(v, true)
	}
	if v, ok := sc.attrString("strokecolor"); ok && v != "" {
		sh.Stroke.Color = v
	}
	if v, ok := sc.attrString("strokeweight"); ok && v != "" {
		if w, _, wok := parseVMLLength(v); wok && w >= 0 {
			sh.Stroke.Weight = w
			sh.Stroke.HasWeight = true
		}
	}
	if sc.kind != xmlStart {
		return sh
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				loc := string(sc.local)
				if kind == vmlKindGroup {
					if loc == "shapetype" {
						st := scanVMLShapeType(sc)
						if st.ID != "" {
							types[strings.ToLower(st.ID)] = st
						}
						if st.SPT != "" {
							types["_spt_"+st.SPT] = st
						}
						continue
					}
					if ck, cok := vmlElementKind(loc); cok {
						sh.Children = append(sh.Children, scanVMLShapeElement(sc, ck, types))
						continue
					}
				}
				switch loc {
				case "fill":
					scanVMLFillAttrs(sc, &sh.Fill)
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "stroke":
					scanVMLStrokeAttrs(sc, &sh.Stroke)
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "imagedata":
					img := scanVMLImageDataAttrs(sc)
					sh.ImageData = &img
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "textpath":
					tp := scanVMLTextPathAttrs(sc)
					sh.TextPath = &tp
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "path":
					if v := sc.attrValue("v"); v != "" {
						sh.Path = v
					}
					if v, ok := sc.attrString("fillok"); ok {
						sh.PathFillOK = parseVMLBool(v, true)
						sh.HasPathFlags = true
					}
					if v, ok := sc.attrString("strokeok"); ok {
						sh.PathStrokeOK = parseVMLBool(v, true)
						sh.HasPathFlags = true
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "formulas":
					if sc.kind == xmlStart {
						fDepth := 1
						for fDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("f") {
									if eqn := sc.attrValue("eqn"); eqn != "" {
										sh.Formulas = append(sh.Formulas, vmlFormula{Eqn: eqn})
									}
								}
								if sc.kind == xmlStart {
									fDepth++
								}
							case xmlEnd:
								fDepth--
							}
						}
					}
					continue
				case "textbox":
					tb := scanVMLTextBox(sc)
					sh.TextBox = &tb
					continue
				case "wrap":
					w := vmlWrap{
						Type:    strings.ToLower(sc.attrValue("type")),
						Side:    strings.ToLower(sc.attrValue("side")),
						AnchorX: strings.ToLower(sc.attrValue("anchorx")),
						AnchorY: strings.ToLower(sc.attrValue("anchory")),
					}
					sh.Wrap = &w
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return sh
}

// scanVMLFillAttrs 将<v:fill>子元素属性合并到vmlFill结构
// 入参: sc XML流式扫描器, f 待合并的填充样式指针
func scanVMLFillAttrs(sc *xmlScanner, f *vmlFill) {
	if v, ok := sc.attrString("on"); ok && v != "" {
		f.HasOn = true
		f.On = parseVMLBool(v, true)
	}
	if v, ok := sc.attrString("type"); ok && v != "" {
		f.Type = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("color"); ok && v != "" {
		f.Color = v
	}
	if v, ok := sc.attrString("color2"); ok && v != "" {
		f.Color2 = v
	}
	if v, ok := sc.attrString("opacity"); ok && v != "" {
		if op, ook := parseVMLFraction(v); ook {
			f.Opacity = clamp01(op)
			f.HasOpacity = true
		}
	}
	if v := vmlAttrAny(sc, "o:opacity2", "opacity2"); v != "" {
		if op, ook := parseVMLFraction(v); ook {
			f.Opacity2 = clamp01(op)
			f.HasOpacity2 = true
		}
	}
	if v, ok := sc.attrString("angle"); ok && v != "" {
		if ang, aok := parseVMLAngle(v); aok {
			f.Angle = ang
		}
	}
	if v, ok := sc.attrString("focus"); ok && v != "" {
		if fc, fok := parseVMLFraction(v); fok {
			f.Focus = fc
		}
	}
	if v, ok := sc.attrString("focusposition"); ok && v != "" {
		if fx, fy, ok2 := parseVMLPair(v); ok2 {
			f.FocusPosX, f.FocusPosY = fx, fy
			f.HasFocusPos = true
		}
	}
	if v, ok := sc.attrString("colors"); ok && v != "" {
		f.Colors = v
	}
	if rid := vmlAttrAny(sc, "r:id", "o:relid", "r:embed", "src"); rid != "" {
		f.RID = rid
	}
}

// scanVMLStrokeAttrs 将<v:stroke>子元素属性合并到vmlStroke结构
// 入参: sc XML流式扫描器, st 待合并的描边样式指针
func scanVMLStrokeAttrs(sc *xmlScanner, st *vmlStroke) {
	if v, ok := sc.attrString("on"); ok && v != "" {
		st.HasOn = true
		st.On = parseVMLBool(v, true)
	}
	if v, ok := sc.attrString("color"); ok && v != "" {
		st.Color = v
	}
	if v, ok := sc.attrString("weight"); ok && v != "" {
		if w, _, wok := parseVMLLength(v); wok && w >= 0 {
			st.Weight = w
			st.HasWeight = true
		}
	}
	if v, ok := sc.attrString("opacity"); ok && v != "" {
		if op, ook := parseVMLFraction(v); ook {
			st.Opacity = clamp01(op)
			st.HasOpacity = true
		}
	}
	if v, ok := sc.attrString("dashstyle"); ok && v != "" {
		st.DashStyle = strings.TrimSpace(v)
	}
	if v, ok := sc.attrString("endcap"); ok && v != "" {
		st.EndCap = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("joinstyle"); ok && v != "" {
		st.JoinStyle = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("miterlimit"); ok && v != "" {
		if m, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil && m > 0 {
			st.MiterLimit = m
		}
	}
	if v, ok := sc.attrString("linestyle"); ok && v != "" {
		st.LineStyle = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("startarrow"); ok && v != "" {
		st.StartArrow = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("startarrowwidth"); ok && v != "" {
		st.StartArrowWidth = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("startarrowlength"); ok && v != "" {
		st.StartArrowLength = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("endarrow"); ok && v != "" {
		st.EndArrow = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("endarrowwidth"); ok && v != "" {
		st.EndArrowWidth = strings.ToLower(strings.TrimSpace(v))
	}
	if v, ok := sc.attrString("endarrowlength"); ok && v != "" {
		st.EndArrowLength = strings.ToLower(strings.TrimSpace(v))
	}
}

// scanVMLImageDataAttrs 解析<v:imagedata>属性
// 入参: sc XML流式扫描器
// 返回: vmlImageData 解析出的图片关系与裁切调节参数
func scanVMLImageDataAttrs(sc *xmlScanner) vmlImageData {
	img := vmlImageData{
		RID:       vmlAttrAny(sc, "r:id", "o:relid", "r:embed", "r:href", "src"),
		ChromaKey: sc.attrValue("chromakey"),
		Title:     vmlAttrAny(sc, "o:title", "title"),
	}
	if v := sc.attrValue("cropleft"); v != "" {
		if f, ok := parseVMLFraction(v); ok {
			img.CropLeft = f
		}
	}
	if v := sc.attrValue("croptop"); v != "" {
		if f, ok := parseVMLFraction(v); ok {
			img.CropTop = f
		}
	}
	if v := sc.attrValue("cropright"); v != "" {
		if f, ok := parseVMLFraction(v); ok {
			img.CropRight = f
		}
	}
	if v := sc.attrValue("cropbottom"); v != "" {
		if f, ok := parseVMLFraction(v); ok {
			img.CropBottom = f
		}
	}
	if v := sc.attrValue("gain"); v != "" {
		if f, ok := parseVMLFraction(v); ok {
			img.Gain = f
			img.HasGain = true
		}
	}
	if v := sc.attrValue("blacklevel"); v != "" {
		if f, ok := parseVMLFraction(v); ok {
			img.BlackLevel = f
			img.HasBlack = true
		}
	}
	if v, ok := sc.attrString("grayscale"); ok && v != "" {
		img.Grayscale = parseVMLBool(v, false)
	}
	if v, ok := sc.attrString("bilevel"); ok && v != "" {
		img.BiLevel = parseVMLBool(v, false)
	}
	return img
}

// scanVMLTextPathAttrs 解析<v:textpath>文本内容与内联CSS字体样式
// 入参: sc XML流式扫描器
// 返回: vmlTextPath 解析出的艺术字或水印文本定义
func scanVMLTextPathAttrs(sc *xmlScanner) vmlTextPath {
	tp := vmlTextPath{
		On:   true,
		Text: sc.attrValue("string"),
	}
	if v, ok := sc.attrString("on"); ok && v != "" {
		tp.HasOn = true
		tp.On = parseVMLBool(v, true)
	}
	if v, ok := sc.attrString("fitpath"); ok && v != "" {
		tp.FitPath = parseVMLBool(v, false)
	}
	if v, ok := sc.attrString("fitshape"); ok && v != "" {
		tp.FitShape = parseVMLBool(v, false)
	}
	if v, ok := sc.attrString("trim"); ok && v != "" {
		tp.Trim = parseVMLBool(v, false)
	}
	if st := sc.attrValue("style"); st != "" {
		for _, decl := range strings.Split(st, ";") {
			colon := strings.IndexByte(decl, ':')
			if colon <= 0 {
				continue
			}
			k := strings.ToLower(strings.TrimSpace(decl[:colon]))
			v := strings.TrimSpace(decl[colon+1:])
			switch k {
			case "font-family":
				tp.FontFamily = strings.Trim(v, `"' `)
			case "font-size":
				if sz, _, ok := parseVMLLength(v); ok && sz > 0 {
					tp.FontSize = sz
					tp.HasSize = true
				}
			case "font-weight":
				low := strings.ToLower(v)
				if low == "bold" || low == "bolder" || low == "700" || low == "800" || low == "900" {
					tp.Bold = true
				}
			case "font-style":
				low := strings.ToLower(v)
				if low == "italic" || low == "oblique" {
					tp.Italic = true
				}
			case "v-text-align", "text-align":
				tp.Align = strings.ToLower(v)
			}
		}
	}
	return tp
}

// scanVMLTextBox 解析<v:textbox>内边距并捕获内部<w:txbxContent>原始XML片段
// 入参: sc XML流式扫描器
// 返回: vmlTextBox 解析出的文本框边距与内部XML片段
func scanVMLTextBox(sc *xmlScanner) vmlTextBox {
	tb := vmlTextBox{
		ID:     strings.TrimSpace(sc.attrValue("id")),
		InsetL: vmlDefaultInsetHorzPt,
		InsetT: vmlDefaultInsetVertPt,
		InsetR: vmlDefaultInsetHorzPt,
		InsetB: vmlDefaultInsetVertPt,
	}
	if styleStr := sc.attrValue("style"); styleStr != "" {
		for _, kv := range strings.Split(styleStr, ";") {
			colon := strings.IndexByte(kv, ':')
			if colon <= 0 {
				continue
			}
			k := strings.ToLower(strings.TrimSpace(kv[:colon]))
			if k == "mso-next-textbox" {
				tb.NextTextBox = strings.TrimPrefix(strings.TrimSpace(kv[colon+1:]), "#")
			}
		}
	}
	if inset := sc.attrValue("inset"); inset != "" {
		parts := strings.Split(inset, ",")
		if len(parts) >= 1 {
			if v, _, ok := parseVMLLength(parts[0]); ok {
				tb.InsetL = v
			}
		}
		if len(parts) >= 2 {
			if v, _, ok := parseVMLLength(parts[1]); ok {
				tb.InsetT = v
			}
		}
		if len(parts) >= 3 {
			if v, _, ok := parseVMLLength(parts[2]); ok {
				tb.InsetR = v
			}
		}
		if len(parts) >= 4 {
			if v, _, ok := parseVMLLength(parts[3]); ok {
				tb.InsetB = v
			}
		}
	}
	if sc.kind != xmlStart {
		return tb
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 && (sc.isLocal("txbxContent") || sc.isLocal("div")) {
				tb.RawXML = sc.captureElementXML()
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return tb
}

// applyVMLShapeTypes 递归为v:shape绑定shapetype模板（优先文档内定义，其次内置预设）
// 入参: shapes 待绑定模板的形状切片, types 文档内收集的模板映射表
func applyVMLShapeTypes(shapes []vmlShape, types map[string]vmlShapeType) {
	for i := range shapes {
		sh := &shapes[i]
		if len(sh.Children) > 0 {
			applyVMLShapeTypes(sh.Children, types)
		}
		if sh.Kind != vmlKindShape {
			continue
		}
		var tpl vmlShapeType
		found := false
		ref := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(sh.TypeRef), "#"))
		if ref != "" {
			if t, ok := types[ref]; ok {
				tpl, found = t, true
			} else if t, ok := vmlBuiltinShapeTypes[ref]; ok {
				tpl, found = t, true
			}
		}
		if !found && sh.SPT != "" {
			if t, ok := types["_spt_"+sh.SPT]; ok {
				tpl, found = t, true
			} else if t, ok := vmlBuiltinShapeTypes["_x0000_t"+sh.SPT]; ok {
				tpl, found = t, true
			}
		}
		if found {
			if sh.Path == "" {
				sh.Path = tpl.Path
			}
			if sh.CoordW == 0 && sh.CoordH == 0 {
				sh.CoordW, sh.CoordH = tpl.CoordW, tpl.CoordH
			}
			if !sh.HasCoordOrig && tpl.HasCoordOrig {
				sh.CoordOriginX, sh.CoordOriginY = tpl.CoordOriginX, tpl.CoordOriginY
				sh.HasCoordOrig = true
			}
			if sh.Adj == "" {
				sh.Adj = tpl.Adj
			}
			if len(sh.Formulas) == 0 && len(tpl.Formulas) > 0 {
				sh.Formulas = tpl.Formulas
			}
			if sh.SPT == "" {
				sh.SPT = tpl.SPT
			}
		}
		if sh.CoordW == 0 && sh.CoordH == 0 {
			sh.CoordW, sh.CoordH = vmlDefaultCoordSize, vmlDefaultCoordSize
		}
	}
}

// vmlAttrAny 按优先级依次查询多个候选属性名返回首个非空属性值
// 入参: sc XML流式扫描器, names 候选属性名列表
// 返回: string 命中的首个非空属性值，未命中返回空串
func vmlAttrAny(sc *xmlScanner, names ...string) string {
	for _, n := range names {
		if v, ok := sc.attrString(n); ok && v != "" {
			return v
		}
	}
	return ""
}

// parseVMLBool 解析VML布尔属性（t/true/1/yes/on为真，f/false/0/no/off为假）
// 入参: s 属性原始字符串, def 无法识别时的默认布尔值
// 返回: bool 解析后的布尔值
func parseVMLBool(s string, def bool) bool {
	switch strings.ToLower(strings.TrimSpace(s)) {
	case "t", "true", "1", "yes", "on":
		return true
	case "f", "false", "0", "no", "off":
		return false
	default:
		return def
	}
}

// parseVMLFraction 解析VML小数、百分数或1/65536定点数（如"32768f"、"50%"、".5"）
// 入参: s 分数或定点数字面量字符串
// 返回: float64 解析出的浮点数值, bool 是否解析成功
func parseVMLFraction(s string) (float64, bool) {
	s = strings.TrimSpace(s)
	if s == "" {
		return 0, false
	}
	low := strings.ToLower(s)
	if strings.HasSuffix(low, "f") {
		v, err := strconv.ParseFloat(strings.TrimSpace(low[:len(low)-1]), 64)
		return v / vmlFixedPointDivisor, err == nil
	}
	if strings.HasSuffix(low, "%") {
		v, err := strconv.ParseFloat(strings.TrimSpace(low[:len(low)-1]), 64)
		return v * 0.01, err == nil
	}
	v, err := strconv.ParseFloat(low, 64)
	return v, err == nil
}

// parseVMLAngle 解析VML角度属性（支持度数、deg后缀与1/65536度fd后缀）
// 入参: s 角度属性字符串
// 返回: float64 换算后的角度值(度), bool 是否解析成功
func parseVMLAngle(s string) (float64, bool) {
	s = strings.TrimSpace(strings.ToLower(s))
	if s == "" {
		return 0, false
	}
	if strings.HasSuffix(s, "fd") {
		v, err := strconv.ParseFloat(strings.TrimSpace(s[:len(s)-2]), 64)
		return v / vmlFixedPointDivisor, err == nil
	}
	if strings.HasSuffix(s, "deg") {
		v, err := strconv.ParseFloat(strings.TrimSpace(s[:len(s)-3]), 64)
		return v, err == nil
	}
	v, err := strconv.ParseFloat(s, 64)
	return v, err == nil
}

// parseVMLLength 解析VML CSS长度值并统一换算为pt，同时返回是否显式携带物理单位
// 入参: s 长度属性字符串
// 返回: float64 换算为pt的长度值, bool 是否显式带有长度单位, bool 是否解析成功
func parseVMLLength(s string) (float64, bool, bool) {
	s = strings.TrimSpace(strings.ToLower(s))
	if s == "" || s == "auto" {
		return 0, false, false
	}
	units := []struct {
		suffix string
		scale  float64
	}{
		{"pt", 1.0},
		{"in", 72.0},
		{"cm", 72.0 / 2.54},
		{"mm", 72.0 / 25.4},
		{"px", 0.75},
		{"pc", 12.0},
		{"emu", 1.0 / emuPerPt},
		{"twip", 1.0 / twipsPerPt},
		{"dxa", 1.0 / twipsPerPt},
	}
	for _, u := range units {
		if strings.HasSuffix(s, u.suffix) {
			v, err := strconv.ParseFloat(strings.TrimSpace(s[:len(s)-len(u.suffix)]), 64)
			return v * u.scale, true, err == nil
		}
	}
	v, err := strconv.ParseFloat(s, 64)
	return v, false, err == nil
}

// parseVMLPair 解析逗号或空格分隔的二维坐标对
// 入参: s 二维坐标对字符串
// 返回: float64 横坐标值, float64 纵坐标值, bool 是否解析成功
func parseVMLPair(s string) (float64, float64, bool) {
	s = strings.TrimSpace(s)
	if s == "" {
		return 0, 0, false
	}
	var parts []string
	if strings.ContainsRune(s, ',') {
		parts = strings.Split(s, ",")
	} else {
		parts = strings.Fields(s)
	}
	if len(parts) < 2 {
		return 0, 0, false
	}
	x, _, ok1 := parseVMLLength(parts[0])
	y, _, ok2 := parseVMLLength(parts[1])
	return x, y, ok1 && ok2
}

// parseVMLStyle 解析VML CSS style字符串为结构化vmlStyle
// 入参: raw 原始CSS style属性字符串
// 返回: vmlStyle 解析后的结构化样式
func parseVMLStyle(raw string) vmlStyle {
	var st vmlStyle
	if raw == "" {
		return st
	}
	for _, decl := range strings.Split(raw, ";") {
		colon := strings.IndexByte(decl, ':')
		if colon <= 0 {
			continue
		}
		k := strings.ToLower(strings.TrimSpace(decl[:colon]))
		v := strings.TrimSpace(decl[colon+1:])
		if v == "" {
			continue
		}
		switch k {
		case "position":
			st.Position = strings.ToLower(v)
		case "left":
			if f, hasU, ok := parseVMLLength(v); ok {
				st.Left = f
				st.HasLeft = true
				st.RawLeftUnit = hasU
			}
		case "top":
			if f, hasU, ok := parseVMLLength(v); ok {
				st.Top = f
				st.HasTop = true
				st.RawTopUnit = hasU
			}
		case "margin-left":
			if f, hasU, ok := parseVMLLength(v); ok {
				st.MarginLeft = f
				st.HasMarginLeft = true
				st.RawLeftUnit = hasU
			}
		case "margin-top":
			if f, hasU, ok := parseVMLLength(v); ok {
				st.MarginTop = f
				st.HasMarginTop = true
				st.RawTopUnit = hasU
			}
		case "width":
			if f, hasU, ok := parseVMLLength(v); ok {
				st.Width = f
				st.HasWidth = true
				st.RawWidthUnit = hasU
			}
		case "height":
			if f, hasU, ok := parseVMLLength(v); ok {
				st.Height = f
				st.HasHeight = true
				st.RawHeightUnit = hasU
			}
		case "rotation":
			if a, ok := parseVMLAngle(v); ok {
				st.Rotation = a
			}
		case "flip":
			low := strings.ToLower(v)
			if strings.ContainsRune(low, 'x') {
				st.FlipX = true
			}
			if strings.ContainsRune(low, 'y') {
				st.FlipY = true
			}
		case "z-index":
			if zi, err := strconv.Atoi(v); err == nil {
				st.ZIndex = zi
				st.HasZIndex = true
			}
		case "visibility":
			if strings.EqualFold(v, "hidden") {
				st.Hidden = true
			}
		case "display":
			if strings.EqualFold(v, "none") {
				st.Hidden = true
			}
		case "mso-position-horizontal":
			st.HorizAlign = strings.ToLower(v)
		case "mso-position-vertical":
			st.VertAlign = strings.ToLower(v)
		case "mso-position-horizontal-relative":
			st.HorizRel = strings.ToLower(v)
		case "mso-position-vertical-relative":
			st.VertRel = strings.ToLower(v)
		case "mso-wrap-distance-left":
			if f, _, ok := parseVMLLength(v); ok {
				st.WrapDistLeft = f
			}
		case "mso-wrap-distance-right":
			if f, _, ok := parseVMLLength(v); ok {
				st.WrapDistRight = f
			}
		case "mso-wrap-distance-top":
			if f, _, ok := parseVMLLength(v); ok {
				st.WrapDistTop = f
			}
		case "mso-wrap-distance-bottom":
			if f, _, ok := parseVMLLength(v); ok {
				st.WrapDistBottom = f
			}
		case "mso-width-percent":
			if f, err := strconv.ParseFloat(v, 64); err == nil && f > 0 {
				st.WidthPct = f / 1000.0
			}
		case "mso-height-percent":
			if f, err := strconv.ParseFloat(v, 64); err == nil && f > 0 {
				st.HeightPct = f / 1000.0
			}
		}
	}
	return st
}

// parseVMLColor 解析VML颜色字符串（#RRGGBB、#RGB、rgb()、命名色、索引尾注与darken/lighten）
// 入参: raw 原始颜色字符串, opacity 目标不透明度(0至1)
// 返回: gfxgo.Color 解析后的非预乘颜色, bool 是否解析成功
func parseVMLColor(raw string, opacity float64) (gfxgo.Color, bool) {
	s := strings.TrimSpace(raw)
	if s == "" || strings.EqualFold(s, "none") || strings.EqualFold(s, "transparent") {
		return gfxgo.Color{}, false
	}
	if idx := strings.IndexByte(s, '['); idx > 0 {
		s = strings.TrimSpace(s[:idx])
	}
	low := strings.ToLower(s)
	var base gfxgo.Color
	found := false
	if strings.HasPrefix(low, "#") {
		hex := low[1:]
		if len(hex) == 3 {
			hex = string([]byte{hex[0], hex[0], hex[1], hex[1], hex[2], hex[2]})
		}
		if c, ok := parseHexRGB(hex); ok {
			base, found = c, true
		}
	} else if strings.HasPrefix(low, "rgb(") && strings.HasSuffix(low, ")") {
		parts := strings.Split(low[4:len(low)-1], ",")
		if len(parts) >= 3 {
			r, err1 := strconv.Atoi(strings.TrimSpace(parts[0]))
			g, err2 := strconv.Atoi(strings.TrimSpace(parts[1]))
			b, err3 := strconv.Atoi(strings.TrimSpace(parts[2]))
			if err1 == nil && err2 == nil && err3 == nil {
				base = rgb8Color(uint8(max(0, min(255, r))), uint8(max(0, min(255, g))), uint8(max(0, min(255, b))))
				found = true
			}
		}
	} else {
		first := strings.Fields(low)[0]
		if rgb, ok := dmlPresetColors[first]; ok {
			base, found = rgb8Color(rgb[0], rgb[1], rgb[2]), true
		} else if rgb, ok := dmlSystemColors[first]; ok {
			base, found = rgb8Color(rgb[0], rgb[1], rgb[2]), true
		} else if c, ok := parseHexRGB(first); ok {
			base, found = c, true
		}
	}
	if !found {
		return gfxgo.Color{}, false
	}
	if strings.Contains(low, "darken(") {
		if v, ok := extractVMLFuncParam(low, "darken("); ok {
			fac := clamp01(v / 255.0)
			base.R = float32(float64(base.R) * fac)
			base.G = float32(float64(base.G) * fac)
			base.B = float32(float64(base.B) * fac)
		}
	} else if strings.Contains(low, "lighten(") {
		if v, ok := extractVMLFuncParam(low, "lighten("); ok {
			fac := clamp01(v / 255.0)
			base.R = float32(1.0 - (1.0-float64(base.R))*fac)
			base.G = float32(1.0 - (1.0-float64(base.G))*fac)
			base.B = float32(1.0 - (1.0-float64(base.B))*fac)
		}
	}
	base.A = float32(clamp01(opacity))
	return base, true
}

// extractVMLFuncParam 提取VML颜色修饰函数括号内的数值参数
// 入参: s 颜色修饰表达式字符串, prefix 函数调用前缀(含左括号)
// 返回: float64 提取出的数值参数, bool 是否提取成功
func extractVMLFuncParam(s, prefix string) (float64, bool) {
	i := strings.Index(s, prefix)
	if i < 0 {
		return 0, false
	}
	rest := s[i+len(prefix):]
	end := strings.IndexByte(rest, ')')
	if end <= 0 {
		return 0, false
	}
	v, err := strconv.ParseFloat(strings.TrimSpace(rest[:end]), 64)
	return v, err == nil
}

// evalVMLFormulas 依次求值VML公式数组返回@0..@N结果切片
// 入参: formulas 公式定义切片, adjStr 逗号分隔的调节点参数字符串, coordW 逻辑坐标宽度, coordH 逻辑坐标高度, wPt 渲染宽度(pt), hPt 渲染高度(pt), stroked 是否开启描边
// 返回: []float64 对应公式下标的求值结果切片
func evalVMLFormulas(formulas []vmlFormula, adjStr string, coordW, coordH, wPt, hPt float64, stroked bool) []float64 {
	var adj []float64
	if adjStr != "" {
		for _, tok := range strings.Split(adjStr, ",") {
			if v, err := strconv.ParseFloat(strings.TrimSpace(tok), 64); err == nil {
				adj = append(adj, v)
			} else {
				adj = append(adj, 0)
			}
		}
	}
	vals := make([]float64, len(formulas))
	resolveArg := func(tok string) float64 {
		tok = strings.TrimSpace(tok)
		if tok == "" {
			return 0
		}
		if tok[0] == '@' {
			if idx, err := strconv.Atoi(tok[1:]); err == nil && idx >= 0 && idx < len(vals) {
				return vals[idx]
			}
			return 0
		}
		if tok[0] == '#' {
			if idx, err := strconv.Atoi(tok[1:]); err == nil && idx >= 0 && idx < len(adj) {
				return adj[idx]
			}
			return 0
		}
		switch tok {
		case "width":
			return coordW
		case "height":
			return coordH
		case "xcenter", "xlimo":
			return coordW * 0.5
		case "ycenter", "ylimo":
			return coordH * 0.5
		case "pixelWidth":
			return math.Max(wPt*96.0/72.0, 1.0)
		case "pixelHeight":
			return math.Max(hPt*96.0/72.0, 1.0)
		case "pixelLineWidth":
			return 1.0
		case "lineDrawn":
			if stroked {
				return 1.0
			}
			return 0.0
		}
		v, _ := strconv.ParseFloat(tok, 64)
		return v
	}
	for i, f := range formulas {
		fields := strings.Fields(f.Eqn)
		if len(fields) == 0 {
			continue
		}
		op := fields[0]
		var p1, p2, p3 float64
		if len(fields) > 1 {
			p1 = resolveArg(fields[1])
		}
		if len(fields) > 2 {
			p2 = resolveArg(fields[2])
		}
		if len(fields) > 3 {
			p3 = resolveArg(fields[3])
		}
		switch op {
		case "val":
			vals[i] = p1
		case "sum":
			vals[i] = p1 + p2 - p3
		case "prod":
			if math.Abs(p3) > 1e-12 {
				vals[i] = p1 * p2 / p3
			}
		case "mid":
			vals[i] = (p1 + p2) * 0.5
		case "abs":
			vals[i] = math.Abs(p1)
		case "min":
			vals[i] = math.Min(p1, p2)
		case "max":
			vals[i] = math.Max(p1, p2)
		case "if":
			if p1 > 0 {
				vals[i] = p2
			} else {
				vals[i] = p3
			}
		case "mod":
			vals[i] = math.Sqrt(p1*p1 + p2*p2 + p3*p3)
		case "atan2":
			vals[i] = math.Atan2(p2, p1) * (180.0 / math.Pi) * vmlFixedPointDivisor
		case "sin":
			vals[i] = p1 * math.Sin((p2/vmlFixedPointDivisor)*math.Pi/180.0)
		case "cos":
			vals[i] = p1 * math.Cos((p2/vmlFixedPointDivisor)*math.Pi/180.0)
		case "cosatan2":
			vals[i] = p1 * math.Cos(math.Atan2(p3, p2))
		case "sinatan2":
			vals[i] = p1 * math.Sin(math.Atan2(p3, p2))
		case "sqrt":
			if p1 > 0 {
				vals[i] = math.Sqrt(p1)
			}
		case "sumangle":
			vals[i] = p1 + p2*vmlFixedPointDivisor - p3*vmlFixedPointDivisor
		case "ellipse":
			if math.Abs(p2) > 1e-12 {
				r := p1 / p2
				if d := 1.0 - r*r; d > 0 {
					vals[i] = p3 * math.Sqrt(d)
				}
			}
		}
	}
	return vals
}

// parseVMLPathString 按VML路径语法解析m/l/c/x/e/r/t/v/y/qb/ae/al/at/ar/wa/wr/qx/qy/nf/ns指令并支持@N公式替换
// 入参: pathStr VML路径命令字符串, fVals 预求值的@N公式结果数组, coordOrigX 逻辑坐标系原点横坐标, coordOrigY 逻辑坐标系原点纵坐标, coordW 逻辑坐标宽度, coordH 逻辑坐标高度, dstW 目标区域宽度, dstH 目标区域高度
// 返回: []vmlPathSegment 解析后的子路径段切片
func parseVMLPathString(pathStr string, fVals []float64, coordOrigX, coordOrigY, coordW, coordH, dstW, dstH float64) []vmlPathSegment {
	if pathStr == "" || coordW == 0 || coordH == 0 {
		return nil
	}
	sx := dstW / coordW
	sy := dstH / coordH
	mapPt := func(x, y float64) gfxgo.Point {
		return gfxgo.Pt((x-coordOrigX)*sx, (y-coordOrigY)*sy)
	}
	var segs []vmlPathSegment
	var pb gfxgo.PathBuilder
	hasSub := false
	noFill := false
	noStroke := false
	endAfterFlags := false
	curX, curY := 0.0, 0.0
	startX, startY := 0.0, 0.0
	flushSeg := func() {
		if hasSub {
			p := pb.BuildAndReset()
			if !p.Empty() {
				segs = append(segs, vmlPathSegment{Path: p, NoFill: noFill, NoStroke: noStroke})
			}
			hasSub = false
		}
		noFill = false
		noStroke = false
		endAfterFlags = false
	}
	n := len(pathStr)
	pos := 0
	skipSep := func() {
		for pos < n && (pathStr[pos] == ' ' || pathStr[pos] == '\t' || pathStr[pos] == '\r' || pathStr[pos] == '\n') {
			pos++
		}
	}
	readParams := func() []float64 {
		var nums []float64
		expectVal := false
		for pos < n {
			skipSep()
			if pos >= n {
				break
			}
			ch := pathStr[pos]
			if ch == ',' {
				if expectVal || len(nums) == 0 {
					nums = append(nums, 0)
				}
				expectVal = true
				pos++
				continue
			}
			if ch == '@' {
				pos++
				s := pos
				for pos < n && pathStr[pos] >= '0' && pathStr[pos] <= '9' {
					pos++
				}
				idx, _ := strconv.Atoi(pathStr[s:pos])
				if idx >= 0 && idx < len(fVals) {
					nums = append(nums, fVals[idx])
				} else {
					nums = append(nums, 0)
				}
				expectVal = false
				continue
			}
			isNumStart := (ch >= '0' && ch <= '9') ||
				(ch == '.' && pos+1 < n && pathStr[pos+1] >= '0' && pathStr[pos+1] <= '9') ||
				((ch == '-' || ch == '+') && pos+1 < n && ((pathStr[pos+1] >= '0' && pathStr[pos+1] <= '9') || (pathStr[pos+1] == '.' && pos+2 < n && pathStr[pos+2] >= '0' && pathStr[pos+2] <= '9')))
			if isNumStart {
				s := pos
				if pathStr[pos] == '-' || pathStr[pos] == '+' {
					pos++
				}
				for pos < n && pathStr[pos] >= '0' && pathStr[pos] <= '9' {
					pos++
				}
				if pos < n && pathStr[pos] == '.' {
					pos++
					for pos < n && pathStr[pos] >= '0' && pathStr[pos] <= '9' {
						pos++
					}
				}
				if pos < n && (pathStr[pos] == 'e' || pathStr[pos] == 'E') {
					expPos := pos + 1
					if expPos < n && (pathStr[expPos] == '+' || pathStr[expPos] == '-') {
						expPos++
					}
					if expPos < n && pathStr[expPos] >= '0' && pathStr[expPos] <= '9' {
						pos = expPos + 1
						for pos < n && pathStr[pos] >= '0' && pathStr[pos] <= '9' {
							pos++
						}
					}
				}
				v, _ := strconv.ParseFloat(pathStr[s:pos], 64)
				nums = append(nums, v)
				expectVal = false
				continue
			}
			if expectVal {
				nums = append(nums, 0)
			}
			break
		}
		return nums
	}
	for pos < n {
		skipSep()
		if pos >= n {
			break
		}
		c := pathStr[pos]
		if !((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')) {
			pos++
			continue
		}
		cmd := strings.ToLower(string(c))
		pos++
		if pos < n && ((pathStr[pos] >= 'a' && pathStr[pos] <= 'z') || (pathStr[pos] >= 'A' && pathStr[pos] <= 'Z')) {
			two := cmd + strings.ToLower(string(pathStr[pos]))
			switch two {
			case "qb", "ae", "al", "at", "ar", "wa", "wr", "nf", "ns", "qx", "qy":
				cmd = two
				pos++
			}
		}
		if endAfterFlags && cmd != "nf" && cmd != "ns" && cmd != "e" && cmd != "x" {
			flushSeg()
		}
		switch cmd {
		case "nf":
			noFill = true
			if hasSub {
				endAfterFlags = true
			}
		case "ns":
			noStroke = true
			if hasSub {
				endAfterFlags = true
			}
		case "x":
			if hasSub {
				pb.Close()
				curX, curY = startX, startY
			}
		case "e":
			flushSeg()
		case "m":
			p := readParams()
			if len(p) >= 2 {
				curX, curY = p[0], p[1]
				startX, startY = curX, curY
				pb.MoveTo(mapPt(curX, curY))
				hasSub = true
				for i := 2; i+1 < len(p); i += 2 {
					curX, curY = p[i], p[i+1]
					pb.LineTo(mapPt(curX, curY))
				}
			}
		case "t":
			p := readParams()
			if len(p) >= 2 {
				curX += p[0]
				curY += p[1]
				startX, startY = curX, curY
				pb.MoveTo(mapPt(curX, curY))
				hasSub = true
				for i := 2; i+1 < len(p); i += 2 {
					curX += p[i]
					curY += p[i+1]
					pb.LineTo(mapPt(curX, curY))
				}
			}
		case "l":
			p := readParams()
			for i := 0; i+1 < len(p); i += 2 {
				curX, curY = p[i], p[i+1]
				if !hasSub {
					pb.MoveTo(mapPt(curX, curY))
					startX, startY = curX, curY
					hasSub = true
				} else {
					pb.LineTo(mapPt(curX, curY))
				}
			}
		case "r":
			p := readParams()
			for i := 0; i+1 < len(p); i += 2 {
				curX += p[i]
				curY += p[i+1]
				if !hasSub {
					pb.MoveTo(mapPt(curX, curY))
					startX, startY = curX, curY
					hasSub = true
				} else {
					pb.LineTo(mapPt(curX, curY))
				}
			}
		case "c":
			p := readParams()
			for i := 0; i+5 < len(p); i += 6 {
				if !hasSub {
					pb.MoveTo(mapPt(curX, curY))
					hasSub = true
				}
				pb.CubicTo(mapPt(p[i], p[i+1]), mapPt(p[i+2], p[i+3]), mapPt(p[i+4], p[i+5]))
				curX, curY = p[i+4], p[i+5]
			}
		case "v":
			p := readParams()
			for i := 0; i+5 < len(p); i += 6 {
				if !hasSub {
					pb.MoveTo(mapPt(curX, curY))
					hasSub = true
				}
				c1 := mapPt(curX+p[i], curY+p[i+1])
				c2 := mapPt(curX+p[i+2], curY+p[i+3])
				endX, endY := curX+p[i+4], curY+p[i+5]
				pb.CubicTo(c1, c2, mapPt(endX, endY))
				curX, curY = endX, endY
			}
		case "qb", "y":
			p := readParams()
			if len(p) >= 4 {
				if !hasSub {
					pb.MoveTo(mapPt(curX, curY))
					hasSub = true
				}
				for i := 0; i+3 < len(p); i += 4 {
					pb.QuadTo(mapPt(p[i], p[i+1]), mapPt(p[i+2], p[i+3]))
					curX, curY = p[i+2], p[i+3]
				}
			} else if len(p) == 2 && hasSub {
				pb.LineTo(mapPt(p[0], p[1]))
				curX, curY = p[0], p[1]
			}
		case "qx", "qy":
			p := readParams()
			for i := 0; i+1 < len(p); i += 2 {
				nx, ny := p[i], p[i+1]
				if !hasSub {
					pb.MoveTo(mapPt(curX, curY))
					hasSub = true
				}
				const k = 0.5522847498307936
				if cmd == "qx" {
					c1 := mapPt(curX+(nx-curX)*k, curY)
					c2 := mapPt(nx, ny-(ny-curY)*k)
					pb.CubicTo(c1, c2, mapPt(nx, ny))
				} else {
					c1 := mapPt(curX, curY+(ny-curY)*k)
					c2 := mapPt(nx-(nx-curX)*k, ny)
					pb.CubicTo(c1, c2, mapPt(nx, ny))
				}
				curX, curY = nx, ny
			}
		case "ae", "al":
			p := readParams()
			for i := 0; i+5 < len(p); i += 6 {
				cx, cy, rx, ry := p[i], p[i+1], math.Abs(p[i+2]), math.Abs(p[i+3])
				startDeg := -p[i+4] / vmlFixedPointDivisor
				sweepDeg := -p[i+5] / vmlFixedPointDivisor
				p0 := mapPt(cx-rx, cy-ry)
				p1 := mapPt(cx+rx, cy+ry)
				rect := normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y)
				var arcPB gfxgo.PathBuilder
				appendGDIPlusArcToBuilder(&arcPB, rect, startDeg, sweepDeg, false)
				ap := arcPB.Build()
				if !ap.Empty() {
					joinCurrent := cmd == "ae" && hasSub
					firstSeg := true
					for seg := range ap.Segments() {
						switch seg.Verb {
						case gfxgo.VerbMove:
							if joinCurrent && firstSeg {
								pb.LineTo(seg.P0)
							} else {
								pb.MoveTo(seg.P0)
								startX = seg.P0.X/sx + coordOrigX
								startY = seg.P0.Y/sy + coordOrigY
							}
						case gfxgo.VerbLine:
							pb.LineTo(seg.P0)
						case gfxgo.VerbQuad:
							pb.QuadTo(seg.P0, seg.P1)
						case gfxgo.VerbCubic:
							pb.CubicTo(seg.P0, seg.P1, seg.P2)
						case gfxgo.VerbConic:
							pb.ConicTo(seg.P0, seg.P1, seg.Weight)
						case gfxgo.VerbClose:
							pb.Close()
						}
						firstSeg = false
					}
					hasSub = true
					endRad := (startDeg + sweepDeg) * math.Pi / 180.0
					curX = cx + rx*math.Cos(endRad)
					curY = cy + ry*math.Sin(endRad)
				}
			}
		case "at", "ar", "wa", "wr":
			p := readParams()
			cw := cmd == "wa" || cmd == "wr"
			moveFirst := cmd == "ar" || cmd == "wr" || !hasSub
			for i := 0; i+7 < len(p); i += 8 {
				p0 := mapPt(p[i], p[i+1])
				p1 := mapPt(p[i+2], p[i+3])
				sr := mapPt(p[i+4], p[i+5])
				er := mapPt(p[i+6], p[i+7])
				arcPath, endPt := buildGDIArcPath(normalizeRectBounds(p0.X, p0.Y, p1.X, p1.Y), sr, er, cw, 0, moveFirst)
				if !arcPath.Empty() {
					pb.AddPath(arcPath, gfxgo.Identity())
					hasSub = true
					curX = endPt.X/sx + coordOrigX
					curY = endPt.Y/sy + coordOrigY
				}
			}
		}
	}
	flushSeg()
	return segs
}

// renderVMLShapesToScene 将解析后的VML形状列表按z-index渲染为统一SceneElement切片并返回浮动提示信息
// 入参: shapes 待渲染的VML形状切片, ctx VML渲染上下文参数
// 返回: []SceneElement 渲染生成的场景元素切片, []vmlFloatHint 浮动布局与水印语义提示切片
func renderVMLShapesToScene(shapes []vmlShape, ctx vmlRenderContext) ([]SceneElement, []vmlFloatHint) {
	if len(shapes) == 0 {
		return nil, nil
	}
	if ctx.fonts == nil {
		ctx.fonts = getDefaultMetafileFonts()
	}
	type indexedShape struct {
		idx   int
		shape vmlShape
	}
	ordered := make([]indexedShape, len(shapes))
	for i, sh := range shapes {
		ordered[i] = indexedShape{idx: i, shape: sh}
	}
	sort.SliceStable(ordered, func(i, j int) bool {
		return ordered[i].shape.Style.ZIndex < ordered[j].shape.Style.ZIndex
	})
	var elems []SceneElement
	var hints []vmlFloatHint
	for _, item := range ordered {
		sh := item.shape
		if sh.Style.Hidden {
			continue
		}
		x, y, w, h := resolveVMLTopLevelBounds(sh, ctx.pageW, ctx.pageH)
		hint := buildVMLFloatHint(item.idx, sh, gfxgo.RectXYWH(x, y, w, h))
		hints = append(hints, hint)
		rendered := renderVMLShapeRecursive(sh, gfxgo.RectXYWH(x, y, w, h), gfxgo.Identity(), ctx)
		elems = append(elems, rendered...)
	}
	return elems, hints
}

// resolveVMLTopLevelBounds 计算顶层VML形状的位置与尺寸（支持百分比、对齐与line/polyline端点）
// 入参: sh 顶层VML形状, pageW 页面宽度(pt), pageH 页面高度(pt)
// 返回: float64 左上角横坐标, float64 左上角纵坐标, float64 宽度, float64 高度
func resolveVMLTopLevelBounds(sh vmlShape, pageW, pageH float64) (float64, float64, float64, float64) {
	if sh.Kind == vmlKindLine && !sh.Style.HasWidth && !sh.Style.HasHeight {
		x0, y0, ok0 := parseVMLPair(sh.From)
		x1, y1, ok1 := parseVMLPair(sh.To)
		if ok0 && ok1 {
			r := normalizeRectBounds(x0, y0, x1, y1)
			return r.Min.X, r.Min.Y, r.Width(), r.Height()
		}
	}
	if sh.Kind == vmlKindCurve && !sh.Style.HasWidth && !sh.Style.HasHeight {
		x0, y0, ok0 := parseVMLPair(sh.From)
		x3, y3, ok3 := parseVMLPair(sh.To)
		if ok0 && ok3 {
			r := normalizeRectBounds(x0, y0, x3, y3)
			if x1, y1, ok1 := parseVMLPair(sh.Control1); ok1 {
				r = r.UnionPoint(gfxgo.Pt(x1, y1))
			}
			if x2, y2, ok2 := parseVMLPair(sh.Control2); ok2 {
				r = r.UnionPoint(gfxgo.Pt(x2, y2))
			}
			return r.Min.X, r.Min.Y, r.Width(), r.Height()
		}
	}
	if sh.Kind == vmlKindPolyline && !sh.Style.HasWidth && !sh.Style.HasHeight {
		pts := parseVMLPointsList(sh.Points)
		if len(pts) >= 2 {
			r := gfxgo.Rect{Min: pts[0], Max: pts[0]}
			for _, pt := range pts[1:] {
				r = r.UnionPoint(pt)
			}
			return r.Min.X, r.Min.Y, r.Width(), r.Height()
		}
	}
	x := sh.Style.Left
	if !sh.Style.HasLeft && sh.Style.HasMarginLeft {
		x = sh.Style.MarginLeft
	}
	y := sh.Style.Top
	if !sh.Style.HasTop && sh.Style.HasMarginTop {
		y = sh.Style.MarginTop
	}
	w := sh.Style.Width
	h := sh.Style.Height
	if w <= 0 && sh.Style.WidthPct > 0 && pageW > 0 {
		w = pageW * sh.Style.WidthPct
	}
	if h <= 0 && sh.Style.HeightPct > 0 && pageH > 0 {
		h = pageH * sh.Style.HeightPct
	}
	if pageW > 0 && w > 0 && sh.Style.HorizAlign != "" && sh.Style.HorizAlign != "absolute" {
		switch sh.Style.HorizAlign {
		case "center":
			x = (pageW - w) * 0.5
		case "right":
			x = pageW - w
		case "left":
			x = 0
		}
	}
	if pageH > 0 && h > 0 && sh.Style.VertAlign != "" && sh.Style.VertAlign != "absolute" {
		switch sh.Style.VertAlign {
		case "center":
			y = (pageH - h) * 0.5
		case "bottom":
			y = pageH - h
		case "top":
			y = 0
		}
	}
	return x, y, w, h
}

// buildVMLFloatHint 构造VML图形的定位与绕排提示信息
// 入参: idx 原始形状顺序索引, sh VML形状节点, bounds 解析后的形状包围盒
// 返回: vmlFloatHint 构造的浮动布局提示结构
func buildVMLFloatHint(idx int, sh vmlShape, bounds gfxgo.Rect) vmlFloatHint {
	hint := vmlFloatHint{
		Index:        idx,
		ID:           sh.ID,
		Name:         sh.Name,
		Position:     sh.Style.Position,
		Bounds:       bounds,
		ZIndex:       sh.Style.ZIndex,
		BehindDoc:    sh.Style.HasZIndex && sh.Style.ZIndex < 0,
		HorizAlign:   sh.Style.HorizAlign,
		VertAlign:    sh.Style.VertAlign,
		HorizRel:     sh.Style.HorizRel,
		VertRel:      sh.Style.VertRel,
		MarginLeft:   sh.Style.WrapDistLeft,
		MarginTop:    sh.Style.WrapDistTop,
		MarginRight:  sh.Style.WrapDistRight,
		MarginBottom: sh.Style.WrapDistBottom,
		Rotation:     sh.Style.Rotation,
	}
	if sh.Wrap != nil {
		hint.WrapType = sh.Wrap.Type
		hint.WrapSide = sh.Wrap.Side
		hint.AnchorX = sh.Wrap.AnchorX
		hint.AnchorY = sh.Wrap.AnchorY
	}
	lowID := strings.ToLower(sh.ID)
	lowName := strings.ToLower(sh.Name)
	if strings.Contains(lowID, "watermark") || strings.Contains(lowName, "watermark") ||
		(sh.TextPath != nil && hint.BehindDoc) ||
		(sh.ImageData != nil && sh.ImageData.HasGain && sh.ImageData.Gain < 0.5 && sh.ImageData.HasBlack && sh.ImageData.BlackLevel > 0.2) {
		hint.IsWatermark = true
	}
	return hint
}

// vmlLocalMatrix 构造单个VML形状以自身中心为锚点的旋转与翻转仿射矩阵
// 入参: bounds 形状包围盒, st VML样式属性
// 返回: gfxgo.Matrix 局部仿射变换矩阵
func vmlLocalMatrix(bounds gfxgo.Rect, st vmlStyle) gfxgo.Matrix {
	if st.Rotation == 0 && !st.FlipX && !st.FlipY {
		return gfxgo.Identity()
	}
	cx, cy := bounds.Center().X, bounds.Center().Y
	m := gfxgo.Translate(cx, cy)
	if st.Rotation != 0 {
		m = m.Mul(gfxgo.Rotate(st.Rotation * math.Pi / 180.0))
	}
	sx, sy := 1.0, 1.0
	if st.FlipX {
		sx = -1.0
	}
	if st.FlipY {
		sy = -1.0
	}
	if sx != 1 || sy != 1 {
		m = m.Mul(gfxgo.Scale(sx, sy))
	}
	return m.Mul(gfxgo.Translate(-cx, -cy))
}

// renderVMLShapeRecursive 递归渲染单个VML形状或v:group组合节点为SceneElement切片
// 入参: sh 当前VML形状节点, bounds 形状在当前坐标空间中的包围盒, parentMat 父级仿射变换矩阵, ctx VML渲染上下文参数
// 返回: []SceneElement 渲染生成的场景元素切片
func renderVMLShapeRecursive(sh vmlShape, bounds gfxgo.Rect, parentMat gfxgo.Matrix, ctx vmlRenderContext) []SceneElement {
	if sh.Style.Hidden {
		return nil
	}
	localMat := parentMat.Mul(vmlLocalMatrix(bounds, sh.Style))
	if sh.Kind == vmlKindGroup {
		cw, ch := sh.CoordW, sh.CoordH
		if cw == 0 {
			cw = bounds.Width()
		}
		if ch == 0 {
			ch = bounds.Height()
		}
		if cw == 0 || ch == 0 {
			return nil
		}
		sx := bounds.Width() / cw
		sy := bounds.Height() / ch
		groupMap := localMat.Mul(gfxgo.Affine(sx, 0, 0, sy, bounds.Min.X-sh.CoordOriginX*sx, bounds.Min.Y-sh.CoordOriginY*sy))
		var out []SceneElement
		for _, child := range sh.Children {
			if child.Style.Hidden {
				continue
			}
			cx, cy, cwChild, chChild := resolveVMLChildBounds(child)
			out = append(out, renderVMLShapeRecursive(child, gfxgo.RectXYWH(cx, cy, cwChild, chChild), groupMap, ctx)...)
		}
		return out
	}
	var out []SceneElement
	if sh.TextPath != nil && (!sh.TextPath.HasOn || sh.TextPath.On) && sh.TextPath.Text != "" {
		return renderVMLTextPath(sh, bounds, localMat, ctx)
	}
	segs := buildVMLGeometrySegments(sh, bounds)
	var mergedPB gfxgo.PathBuilder
	for _, seg := range segs {
		mergedPB.AddPath(seg.Path, gfxgo.Identity())
	}
	mergedPath := mergedPB.Build()
	if sh.ImageData != nil && sh.ImageData.RID != "" && ctx.resolveRel != nil {
		if _, data, format := ctx.resolveRel(sh.ImageData.RID); len(data) > 0 {
			if format == "" {
				format = baseimg.Detect(data)
			}
			imgElem := buildVMLSceneImage(sh.ImageData, data, format, bounds, localMat, sh.Alt)
			needClip := sh.Kind != vmlKindRect && sh.Kind != vmlKindShape && !mergedPath.Empty()
			if sh.Kind == vmlKindShape && sh.SPT != "" && sh.SPT != "75" && sh.SPT != "1" && !mergedPath.Empty() {
				needClip = true
			}
			if needClip {
				out = append(out, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: mergedPath, Rule: gfxgo.FillNonZero, Matrix: localMat}})
			}
			out = append(out, SceneElement{Kind: SceneElementImage, Image: imgElem})
			if needClip {
				out = append(out, SceneElement{Kind: SceneElementClipPop})
			}
		}
	}
	fillPaint := buildVMLFillPaint(sh, bounds, ctx)
	strokeSpec, headEnd, tailEnd := buildVMLStrokeSpec(sh)
	for _, seg := range segs {
		if seg.Path.Empty() {
			continue
		}
		segFill := fillPaint
		if seg.NoFill || (sh.HasPathFlags && !sh.PathFillOK) || sh.ImageData != nil {
			segFill = ScenePaint{Kind: ScenePaintNone}
		}
		var segStroke *SceneStroke
		if !seg.NoStroke && (!sh.HasPathFlags || sh.PathStrokeOK) {
			segStroke = strokeSpec
		}
		if segFill.Kind == ScenePaintNone && segStroke == nil {
			continue
		}
		drawPath := seg.Path
		hasHead := segStroke != nil && isArrowLineEnd(headEnd)
		hasTail := segStroke != nil && isArrowLineEnd(tailEnd)
		var headTip, headDir, tailTip, tailDir gfxgo.Point
		hasTan := false
		if hasHead || hasTail {
			headTip, headDir, tailTip, tailDir, hasTan = pathEndTangents(drawPath)
			if hasTan {
				ht, tt := 0.0, 0.0
				if hasHead {
					ht = arrowShortenLength(headEnd, segStroke.Width)
				}
				if hasTail {
					tt = arrowShortenLength(tailEnd, segStroke.Width)
				}
				if ht > 0 || tt > 0 {
					drawPath = trimOpenPathEnds(drawPath, ht, tt)
				}
			}
		}
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     drawPath,
				Fill:     segFill,
				FillRule: gfxgo.FillNonZero,
				Stroke:   segStroke,
				Matrix:   localMat,
				Opacity:  1,
			},
		})
		if segStroke != nil && hasTan && (hasHead || hasTail) {
			emitArrow := func(tip, dir gfxgo.Point, endSpec dmlLineEnd) {
				ap, strokeOnly := buildLineArrowHeadEx(tip, dir, endSpec, segStroke.Width)
				if ap.Empty() {
					return
				}
				if strokeOnly {
					out = append(out, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{
							Path:    ap,
							Stroke:  &SceneStroke{Paint: segStroke.Paint, Width: segStroke.Width, Cap: gfxgo.CapRound, Join: gfxgo.JoinMiter, MiterLimit: 8},
							Matrix:  localMat,
							Opacity: 1,
						},
					})
					return
				}
				out = append(out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: ap, Fill: segStroke.Paint, FillRule: gfxgo.FillNonZero, Matrix: localMat, Opacity: 1},
				})
			}
			if hasHead {
				emitArrow(headTip, headDir, headEnd)
			}
			if hasTail {
				emitArrow(tailTip, tailDir, tailEnd)
			}
		}
	}
	if sh.TextBox != nil && (ctx.resolveLinkedTextBox != nil || (len(sh.TextBox.RawXML) > 0 && ctx.resolveTextBox != nil)) {
		inner := gfxgo.Rect{
			Min: gfxgo.Pt(bounds.Min.X+sh.TextBox.InsetL, bounds.Min.Y+sh.TextBox.InsetT),
			Max: gfxgo.Pt(bounds.Max.X-sh.TextBox.InsetR, bounds.Max.Y-sh.TextBox.InsetB),
		}
		if inner.Width() <= 0 || inner.Height() <= 0 {
			inner = bounds
		}
		var tbElems []SceneElement
		handled := false
		if ctx.resolveLinkedTextBox != nil {
			tbElems, handled = ctx.resolveLinkedTextBox(sh.ID, sh.TextBox, inner, localMat)
		}
		if !handled && len(sh.TextBox.RawXML) > 0 && ctx.resolveTextBox != nil {
			tbElems = ctx.resolveTextBox(sh.TextBox.RawXML, inner)
		}
		if len(tbElems) > 0 {
			if !localMat.IsZero() && !localMat.IsIdentity() {
				out = append(out, SceneElement{Kind: SceneElementGroupPush, Group: &SceneGroup{Opacity: 1, Matrix: localMat}})
				out = append(out, tbElems...)
				out = append(out, SceneElement{Kind: SceneElementGroupPop})
			} else {
				out = append(out, tbElems...)
			}
		}
	}
	return out
}

// resolveVMLChildBounds 解析v:group内部子图形在父坐标空间中的位置与宽高
// 入参: child 组合内子形状节点
// 返回: float64 左上角横坐标, float64 左上角纵坐标, float64 宽度, float64 高度
func resolveVMLChildBounds(child vmlShape) (float64, float64, float64, float64) {
	if child.Kind == vmlKindLine && !child.Style.HasWidth && !child.Style.HasHeight {
		x0, y0, ok0 := parseVMLPair(child.From)
		x1, y1, ok1 := parseVMLPair(child.To)
		if ok0 && ok1 {
			r := normalizeRectBounds(x0, y0, x1, y1)
			return r.Min.X, r.Min.Y, r.Width(), r.Height()
		}
	}
	if child.Kind == vmlKindPolyline && !child.Style.HasWidth && !child.Style.HasHeight {
		pts := parseVMLPointsList(child.Points)
		if len(pts) >= 2 {
			r := gfxgo.Rect{Min: pts[0], Max: pts[0]}
			for _, pt := range pts[1:] {
				r = r.UnionPoint(pt)
			}
			return r.Min.X, r.Min.Y, r.Width(), r.Height()
		}
	}
	x := child.Style.Left
	if !child.Style.HasLeft && child.Style.HasMarginLeft {
		x = child.Style.MarginLeft
	}
	y := child.Style.Top
	if !child.Style.HasTop && child.Style.HasMarginTop {
		y = child.Style.MarginTop
	}
	return x, y, child.Style.Width, child.Style.Height
}

// parseVMLPointsList 解析v:polyline的points属性为点列
// 入参: raw 原始points属性字符串
// 返回: []gfxgo.Point 解析出的顶点坐标切片
func parseVMLPointsList(raw string) []gfxgo.Point {
	clean := strings.ReplaceAll(raw, ",", " ")
	fields := strings.Fields(clean)
	if len(fields) < 2 {
		return nil
	}
	pts := make([]gfxgo.Point, 0, len(fields)/2)
	for i := 0; i+1 < len(fields); i += 2 {
		x, _, ok1 := parseVMLLength(fields[i])
		y, _, ok2 := parseVMLLength(fields[i+1])
		if ok1 && ok2 {
			pts = append(pts, gfxgo.Pt(x, y))
		}
	}
	return pts
}

// buildVMLGeometrySegments 将VML各形状种类构造为平移至bounds的矢量路径段列表
// 入参: sh VML形状节点, bounds 目标绘制包围盒
// 返回: []vmlPathSegment 构造后的矢量路径段切片
func buildVMLGeometrySegments(sh vmlShape, bounds gfxgo.Rect) []vmlPathSegment {
	var pb gfxgo.PathBuilder
	switch sh.Kind {
	case vmlKindRect:
		if bounds.Width() <= 0 || bounds.Height() <= 0 {
			return nil
		}
		pb.AddRect(bounds)
		return []vmlPathSegment{{Path: pb.Build()}}
	case vmlKindOval:
		if bounds.Width() <= 0 || bounds.Height() <= 0 {
			return nil
		}
		pb.AddEllipse(bounds.Center(), bounds.Width()*0.5, bounds.Height()*0.5)
		return []vmlPathSegment{{Path: pb.Build()}}
	case vmlKindRoundRect:
		if bounds.Width() <= 0 || bounds.Height() <= 0 {
			return nil
		}
		arc := 0.2
		if sh.HasArcSize {
			arc = sh.ArcSize
		}
		r := math.Min(bounds.Width(), bounds.Height()) * arc
		pb.AddRoundRect(bounds, r, r)
		return []vmlPathSegment{{Path: pb.Build()}}
	case vmlKindLine:
		x0, y0, ok0 := parseVMLPair(sh.From)
		x1, y1, ok1 := parseVMLPair(sh.To)
		if !ok0 || !ok1 {
			x0, y0 = bounds.Min.X, bounds.Min.Y
			x1, y1 = bounds.Max.X, bounds.Max.Y
		} else {
			if sh.Style.HasMarginLeft {
				x0 += sh.Style.MarginLeft
				x1 += sh.Style.MarginLeft
			}
			if sh.Style.HasMarginTop {
				y0 += sh.Style.MarginTop
				y1 += sh.Style.MarginTop
			}
		}
		pb.MoveTo(gfxgo.Pt(x0, y0))
		pb.LineTo(gfxgo.Pt(x1, y1))
		return []vmlPathSegment{{Path: pb.Build(), NoFill: true}}
	case vmlKindPolyline:
		pts := parseVMLPointsList(sh.Points)
		if len(pts) < 2 {
			return nil
		}
		appendPolygonToBuilder(&pb, pts, false)
		return []vmlPathSegment{{Path: pb.Build()}}
	case vmlKindCurve:
		p0x, p0y, ok0 := parseVMLPair(sh.From)
		c1x, c1y, ok1 := parseVMLPair(sh.Control1)
		c2x, c2y, ok2 := parseVMLPair(sh.Control2)
		p3x, p3y, ok3 := parseVMLPair(sh.To)
		if !ok0 || !ok3 {
			return nil
		}
		if !ok1 {
			c1x, c1y = p0x, p0y
		}
		if !ok2 {
			c2x, c2y = p3x, p3y
		}
		pb.MoveTo(gfxgo.Pt(p0x, p0y))
		pb.CubicTo(gfxgo.Pt(c1x, c1y), gfxgo.Pt(c2x, c2y), gfxgo.Pt(p3x, p3y))
		return []vmlPathSegment{{Path: pb.Build()}}
	case vmlKindArc:
		if bounds.Width() <= 0 || bounds.Height() <= 0 {
			return nil
		}
		startDeg := sh.StartAngle - 90.0
		endDeg := sh.EndAngle - 90.0
		if !sh.HasAngles {
			startDeg = -90.0
			endDeg = 0.0
		}
		sweep := endDeg - startDeg
		appendGDIPlusArcToBuilder(&pb, bounds, startDeg, sweep, false)
		return []vmlPathSegment{{Path: pb.Build()}}
	case vmlKindShape:
		if bounds.Width() <= 0 && bounds.Height() <= 0 {
			return nil
		}
		if sh.Path == "" {
			if bounds.Width() > 0 && bounds.Height() > 0 {
				pb.AddRect(bounds)
				return []vmlPathSegment{{Path: pb.Build()}}
			}
			return nil
		}
		cw, ch := sh.CoordW, sh.CoordH
		if cw == 0 {
			cw = vmlDefaultCoordSize
		}
		if ch == 0 {
			ch = vmlDefaultCoordSize
		}
		fVals := evalVMLFormulas(sh.Formulas, sh.Adj, cw, ch, bounds.Width(), bounds.Height(), sh.Stroke.On)
		segs := parseVMLPathString(sh.Path, fVals, sh.CoordOriginX, sh.CoordOriginY, cw, ch, bounds.Width(), bounds.Height())
		shift := gfxgo.Translate(bounds.Min.X, bounds.Min.Y)
		for i := range segs {
			segs[i].Path = segs[i].Path.Transform(shift)
		}
		return segs
	}
	return nil
}

// buildVMLFillPaint 将VML填充属性求值为ScenePaint（纯色/线性渐变/径向渐变/图片填充/图案）
// 入参: sh VML形状节点, bounds 填充目标包围盒, ctx VML渲染上下文参数
// 返回: ScenePaint 求值后的填充画刷
func buildVMLFillPaint(sh vmlShape, bounds gfxgo.Rect, ctx vmlRenderContext) ScenePaint {
	if !sh.Fill.On {
		return ScenePaint{Kind: ScenePaintNone}
	}
	op1 := 1.0
	if sh.Fill.HasOpacity {
		op1 = sh.Fill.Opacity
	}
	op2 := op1
	if sh.Fill.HasOpacity2 {
		op2 = sh.Fill.Opacity2
	}
	switch sh.Fill.Type {
	case "gradient":
		stops := parseVMLGradientStops(sh.Fill, op1, op2)
		if len(stops) == 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		if len(stops) == 1 {
			return SolidScenePaint(stops[0].Color)
		}
		rad := (90.0 - sh.Fill.Angle) * math.Pi / 180.0
		dx, dy := math.Cos(rad), math.Sin(rad)
		cx, cy := bounds.Center().X, bounds.Center().Y
		halfLen := 0.5 * (math.Abs(bounds.Width()*dx) + math.Abs(bounds.Height()*dy))
		if halfLen <= 1e-6 {
			halfLen = 0.5
		}
		return LinearScenePaint(gfxgo.Pt(cx-dx*halfLen, cy-dy*halfLen), gfxgo.Pt(cx+dx*halfLen, cy+dy*halfLen), stops)
	case "gradientradial":
		stops := parseVMLGradientStops(sh.Fill, op1, op2)
		if len(stops) == 0 {
			return ScenePaint{Kind: ScenePaintNone}
		}
		fx, fy := 0.5, 0.5
		if sh.Fill.HasFocusPos {
			fx, fy = clamp01(sh.Fill.FocusPosX), clamp01(sh.Fill.FocusPosY)
		}
		center := gfxgo.Pt(bounds.Min.X+bounds.Width()*fx, bounds.Min.Y+bounds.Height()*fy)
		rad := math.Max(
			math.Max(center.Dist(bounds.Min), center.Dist(bounds.Max)),
			math.Max(center.Dist(gfxgo.Pt(bounds.Max.X, bounds.Min.Y)), center.Dist(gfxgo.Pt(bounds.Min.X, bounds.Max.Y))),
		)
		return RadialScenePaint(center, math.Max(rad, 1.0), stops)
	case "tile", "frame", "pattern":
		if sh.Fill.RID != "" && ctx.resolveRel != nil {
			if _, data, format := ctx.resolveRel(sh.Fill.RID); len(data) > 0 {
				if format == "" {
					format = baseimg.Detect(data)
				}
				p := ImageScenePaint(data, format, bounds)
				p.Tile = sh.Fill.Type == "tile" || sh.Fill.Type == "pattern"
				p.TileScaleX = 1
				p.TileScaleY = 1
				return p
			}
		}
		c1, ok1 := parseVMLColor(sh.Fill.Color, op1)
		c2, ok2 := parseVMLColor(sh.Fill.Color2, op2)
		if ok1 {
			if !ok2 {
				c2 = gfxgo.White
			}
			return PatternScenePaint("pct50", c1, c2)
		}
	default:
		colStr := sh.Fill.Color
		if colStr == "" {
			if sh.Fill.HasOn && sh.Fill.On {
				colStr = "white"
			} else if sh.ImageData == nil && sh.Kind != vmlKindLine && sh.Kind != vmlKindPolyline && sh.Kind != vmlKindArc && sh.Kind != vmlKindCurve {
				colStr = "white"
			}
		}
		if c, ok := parseVMLColor(colStr, op1); ok {
			return SolidScenePaint(c)
		}
	}
	return ScenePaint{Kind: ScenePaintNone}
}

// parseVMLGradientStops 解析VML多色标colors属性或color/color2起止渐变色标
// 入参: f VML填充定义, op1 起始不透明度, op2 结束不透明度
// 返回: []SceneGradientStop 按偏移升序排列的渐变色标切片
func parseVMLGradientStops(f vmlFill, op1, op2 float64) []SceneGradientStop {
	var stops []SceneGradientStop
	if f.Colors != "" {
		for _, item := range strings.Split(f.Colors, ";") {
			fields := strings.Fields(strings.TrimSpace(item))
			if len(fields) < 2 {
				continue
			}
			pos, ok := parseVMLFraction(fields[0])
			if !ok {
				continue
			}
			colStr := strings.Join(fields[1:], " ")
			op := op1 + (op2-op1)*clamp01(pos)
			if c, cok := parseVMLColor(colStr, op); cok {
				stops = append(stops, SceneGradientStop{Offset: clamp01(pos), Color: c})
			}
		}
		if len(stops) > 1 {
			sort.SliceStable(stops, func(i, j int) bool { return stops[i].Offset < stops[j].Offset })
			return stops
		}
	}
	c1, ok1 := parseVMLColor(f.Color, op1)
	if !ok1 {
		c1 = gfxgo.Color{R: 1, G: 1, B: 1, A: float32(op1)}
	}
	c2, ok2 := parseVMLColor(f.Color2, op2)
	if !ok2 {
		c2 = gfxgo.Color{R: 1, G: 1, B: 1, A: float32(op2)}
	}
	return []SceneGradientStop{
		{Offset: 0, Color: c1},
		{Offset: 1, Color: c2},
	}
}

// buildVMLStrokeSpec 将VML描边属性转换为SceneStroke与起止箭头规格
// 入参: sh VML形状节点
// 返回: *SceneStroke 描边样式指针, dmlLineEnd 起点箭头规格, dmlLineEnd 终点箭头规格
func buildVMLStrokeSpec(sh vmlShape) (*SceneStroke, dmlLineEnd, dmlLineEnd) {
	if !sh.Stroke.On {
		return nil, dmlLineEnd{}, dmlLineEnd{}
	}
	colStr := sh.Stroke.Color
	if colStr == "" {
		colStr = "black"
	}
	op := 1.0
	if sh.Stroke.HasOpacity {
		op = sh.Stroke.Opacity
	}
	c, ok := parseVMLColor(colStr, op)
	if !ok {
		return nil, dmlLineEnd{}, dmlLineEnd{}
	}
	w := sh.Stroke.Weight
	if w <= 0 {
		w = vmlDefaultStrokePt
	}
	lcap := gfxgo.CapButt
	switch sh.Stroke.EndCap {
	case "round":
		lcap = gfxgo.CapRound
	case "square":
		lcap = gfxgo.CapSquare
	}
	ljoin := gfxgo.JoinMiter
	switch sh.Stroke.JoinStyle {
	case "round":
		ljoin = gfxgo.JoinRound
	case "bevel":
		ljoin = gfxgo.JoinBevel
	}
	ml := sh.Stroke.MiterLimit
	if ml <= 0 {
		ml = 8.0
	}
	compound := ""
	switch sh.Stroke.LineStyle {
	case "thinthin":
		compound = "dbl"
	case "thinthick":
		compound = "thinThick"
	case "thickthin":
		compound = "thickThin"
	case "thickbetweenthin":
		compound = "tri"
	}
	st := &SceneStroke{
		Paint:      SolidScenePaint(c),
		Width:      w,
		Cap:        lcap,
		Join:       ljoin,
		MiterLimit: ml,
		Dash:       parseVMLDashStyle(sh.Stroke.DashStyle, w),
		Compound:   compound,
	}
	head := vmlArrowToDML(sh.Stroke.StartArrow, sh.Stroke.StartArrowWidth, sh.Stroke.StartArrowLength)
	tail := vmlArrowToDML(sh.Stroke.EndArrow, sh.Stroke.EndArrowWidth, sh.Stroke.EndArrowLength)
	if isArrowLineEnd(head) {
		st.HeadEnd = &SceneLineEnd{Type: head.Type, Width: head.Width, Length: head.Length}
	}
	if isArrowLineEnd(tail) {
		st.TailEnd = &SceneLineEnd{Type: tail.Type, Width: tail.Width, Length: tail.Length}
	}
	return st, head, tail
}

// parseVMLDashStyle 将VML预设虚线名或数字序列转换为描边虚线数组
// 入参: ds VML虚线样式字符串, w 描边线宽
// 返回: []float64 虚线实短交替长度数组
func parseVMLDashStyle(ds string, w float64) []float64 {
	if ds == "" {
		return nil
	}
	low := strings.ToLower(strings.TrimSpace(ds))
	switch low {
	case "solid":
		return nil
	case "shortdash":
		return []float64{3 * w, w}
	case "shortdot":
		return []float64{w, w}
	case "shortdashdot":
		return []float64{3 * w, w, w, w}
	case "shortdashdotdot":
		return []float64{3 * w, w, w, w, w, w}
	case "dot":
		return []float64{w, 3 * w}
	case "dash":
		return []float64{4 * w, 3 * w}
	case "longdash":
		return []float64{8 * w, 3 * w}
	case "dashdot":
		return []float64{4 * w, 3 * w, w, 3 * w}
	case "longdashdot":
		return []float64{8 * w, 3 * w, w, 3 * w}
	case "longdashdotdot":
		return []float64{8 * w, 3 * w, w, 3 * w, w, 3 * w}
	}
	fields := strings.Fields(low)
	var out []float64
	for _, f := range fields {
		if v, err := strconv.ParseFloat(f, 64); err == nil && v > 0 {
			out = append(out, math.Max(v*w, 0.25))
		}
	}
	return out
}

// vmlArrowToDML 将VML箭头类型与尺寸映射为DrawingML标准dmlLineEnd
// 入参: kind VML箭头类型名, width VML箭头宽度档位, length VML箭头长度档位
// 返回: dmlLineEnd 对应的DrawingML端点箭头规格
func vmlArrowToDML(kind, width, length string) dmlLineEnd {
	if kind == "" || kind == "none" {
		return dmlLineEnd{}
	}
	t := "triangle"
	switch kind {
	case "classic":
		t = "stealth"
	case "diamond":
		t = "diamond"
	case "oval":
		t = "oval"
	case "open":
		t = "arrow"
	case "block":
		t = "triangle"
	}
	w := "med"
	switch width {
	case "narrow":
		w = "sm"
	case "wide":
		w = "lg"
	}
	l := "med"
	switch length {
	case "short":
		l = "sm"
	case "long":
		l = "lg"
	}
	return dmlLineEnd{Type: t, Width: w, Length: l}
}

// buildVMLSceneImage 将<v:imagedata>组装为含裁切与色彩/水印特效的SceneImage
// 入参: img VML图片属性结构, data 图片原始字节, format 图片格式名, bounds 目标绘制矩形, mat 仿射变换矩阵, alt 替代文本
// 返回: *SceneImage 组装后的场景图片元素
func buildVMLSceneImage(img *vmlImageData, data []byte, format string, bounds gfxgo.Rect, mat gfxgo.Matrix, alt string) *SceneImage {
	var crop gfxgo.Rect
	if img.CropLeft != 0 || img.CropTop != 0 || img.CropRight != 0 || img.CropBottom != 0 {
		x0 := img.CropLeft
		y0 := img.CropTop
		x1 := 1.0 - img.CropRight
		y1 := 1.0 - img.CropBottom
		if x1 > x0 && y1 > y0 {
			crop = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
		}
	}
	var eff *SceneImageEffects
	if img.HasGain || img.HasBlack || img.Grayscale || img.BiLevel || img.ChromaKey != "" {
		eff = &SceneImageEffects{
			Grayscale: img.Grayscale,
		}
		if img.HasGain && math.Abs(img.Gain-1.0) > 1e-4 {
			g := math.Max(img.Gain, 0.01)
			eff.Contrast = math.Max(-0.95, math.Min(0.95, (g-1.0)/(g+1.0)))
		}
		if img.HasBlack && math.Abs(img.BlackLevel) > 1e-4 {
			eff.Luminance = img.BlackLevel
		}
		if img.BiLevel {
			eff.HasBiLevel = true
			eff.BiLevel = 0.5
		}
		if img.ChromaKey != "" {
			if ck, ok := parseVMLColor(img.ChromaKey, 1.0); ok {
				eff.ColorFrom = &ck
				tr := gfxgo.Transparent
				eff.ColorTo = &tr
			}
		}
	}
	if alt == "" {
		alt = img.Title
	}
	return &SceneImage{
		Data:         data,
		Format:       format,
		Bounds:       bounds,
		Crop:         crop,
		Matrix:       mat,
		Opacity:      1,
		Alt:          alt,
		ImageEffects: eff,
	}
}

// renderVMLTextPath 将<v:textpath>文字水印或艺术字排版为带填充描边与旋转矩阵的SceneText切片
// 入参: sh VML形状节点, bounds 文本排版包围盒, mat 仿射变换矩阵, ctx VML渲染上下文参数
// 返回: []SceneElement 排版生成的场景文本元素切片
func renderVMLTextPath(sh vmlShape, bounds gfxgo.Rect, mat gfxgo.Matrix, ctx vmlRenderContext) []SceneElement {
	tp := sh.TextPath
	text := strings.ReplaceAll(tp.Text, "\r\n", "\n")
	lines := strings.Split(text, "\n")
	fam := tp.FontFamily
	if fam == "" {
		fam = "SimSun"
	}
	fillPaint := buildVMLFillPaint(sh, bounds, ctx)
	strokeSpec, _, _ := buildVMLStrokeSpec(sh)
	baseColor := gfxgo.Color{R: 0.75, G: 0.75, B: 0.75, A: 0.5}
	if fillPaint.Kind == ScenePaintSolid {
		baseColor = fillPaint.Color
	} else if (fillPaint.Kind == ScenePaintLinear || fillPaint.Kind == ScenePaintRadial) && len(fillPaint.Stops) > 0 {
		baseColor = fillPaint.Stops[0].Color
	} else if strokeSpec != nil && strokeSpec.Paint.Kind == ScenePaintSolid {
		baseColor = strokeSpec.Paint.Color
	}
	fontSize := tp.FontSize
	if !tp.HasSize || fontSize <= 2.0 || tp.FitShape || tp.FitPath {
		const probeSize = 36.0
		maxLineW := 0.0
		for _, ln := range lines {
			w := ctx.fonts.measureText(fam, tp.Bold, tp.Italic, probeSize, ln)
			if w > maxLineW {
				maxLineW = w
			}
		}
		targetH := bounds.Height() / float64(len(lines))
		if targetH <= 0 {
			targetH = 36.0
		}
		fitH := targetH * 0.85
		fitW := fitH
		if maxLineW > 0 && bounds.Width() > 0 {
			fitW = (bounds.Width() / maxLineW) * probeSize * 0.96
		}
		fontSize = math.Min(fitH, fitW)
		if fontSize < 6.0 {
			fontSize = math.Max(targetH*0.5, 6.0)
		}
	}
	asc, desc, gap := ctx.fonts.lineMetrics(fam, tp.Bold, tp.Italic, fontSize)
	lineH := math.Max(asc+desc+gap, fontSize*1.1)
	totalH := lineH * float64(len(lines))
	startY := bounds.Min.Y + (bounds.Height()-totalH)*0.5
	var out []SceneElement
	for i, ln := range lines {
		if ln == "" {
			continue
		}
		ly := startY + float64(i)*lineH
		st := buildSceneText(ctx.fonts, bounds.Min.X, ly, fontSize, fam, tp.Bold, tp.Italic, baseColor, ln)
		switch tp.Align {
		case "left":
			st.X = bounds.Min.X
		case "right":
			st.X = bounds.Max.X - st.Width
		default:
			st.X = bounds.Min.X + (bounds.Width()-st.Width)*0.5
		}
		if fillPaint.Kind != ScenePaintNone && fillPaint.Kind != ScenePaintSolid {
			fp := fillPaint
			st.Fill = &fp
		}
		if strokeSpec != nil {
			ss := *strokeSpec
			st.Stroke = &ss
		}
		st.Matrix = mat
		out = append(out, SceneElement{Kind: SceneElementText, Text: st})
	}
	return out
}

// isVMLRelIDAttr 判断XML属性名是否为承载OPC关系ID的VML或OOXML属性
// 入参: name 原始属性名字节切片
// 返回: bool 是否为关系ID属性
func isVMLRelIDAttr(name []byte) bool {
	s := strings.ToLower(string(name))
	switch s {
	case "r:id", "o:relid", "r:embed", "r:href", "r:pict", "r:link", "r:blip", "relid":
		return true
	}
	return false
}

// remapVMLRelIDs 单遍词法扫描VML/OOXML标签属性并一次性查表重映射关系ID以彻底杜绝链式碰撞
// 入参: rawXML 原始VML或XML字节切片, idMap 旧关系ID到新关系ID的映射表
// 返回: []byte 重映射完成后的XML字节切片
func remapVMLRelIDs(rawXML []byte, idMap map[string]string) []byte {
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
		for i < n && !isXMLSpace(rawXML[i]) && rawXML[i] != '>' && rawXML[i] != '/' {
			i++
		}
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
			if len(attrName) > 0 && isVMLRelIDAttr(attrName) {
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

// extractVMLParaTemplates 提取<w:txbxContent>内原有各段落的开标签及<w:pPr>/<w:rPr>样式模板
// 入参: contentXML txbxContent内部原始XML字节
// 返回: []vmlParaTemplate 提取出的段落样式模板切片
func extractVMLParaTemplates(contentXML []byte) []vmlParaTemplate {
	if len(contentXML) == 0 {
		return nil
	}
	sc := newXMLScanner(contentXML)
	var out []vmlParaTemplate
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal("p") {
			continue
		}
		openRaw := bytes.Clone(contentXML[sc.tagStart:sc.pos])
		if sc.kind == xmlSelfClose && len(openRaw) >= 2 && openRaw[len(openRaw)-2] == '/' {
			openRaw = append(bytes.Clone(openRaw[:len(openRaw)-2]), '>')
		}
		tpl := vmlParaTemplate{openTag: openRaw}
		if sc.kind == xmlStart {
			depth := 1
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if depth == 1 && sc.isLocal("pPr") && len(tpl.pPr) == 0 {
						tpl.pPr = sc.captureElementXML()
						continue
					}
					if depth == 2 && sc.isLocal("rPr") && len(tpl.rPr) == 0 {
						tpl.rPr = sc.captureElementXML()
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
		out = append(out, tpl)
	}
	return out
}

// buildVMLPatchedTxBxBody 沿用原有<w:pPr>/<w:rPr>样式模板为新文本构造规范<w:p>段落集合
// 入参: text 新文本框文本(支持\n多段落), templates 原有段落样式模板切片
// 返回: []byte 生成的<w:txbxContent>内部XML字节
func buildVMLPatchedTxBxBody(text string, templates []vmlParaTemplate) []byte {
	norm := strings.ReplaceAll(text, "\r\n", "\n")
	norm = strings.ReplaceAll(norm, "\r", "\n")
	lines := strings.Split(norm, "\n")
	buf := make([]byte, 0, len(text)+len(lines)*64)
	for i, line := range lines {
		var tpl vmlParaTemplate
		if len(templates) > 0 {
			if i < len(templates) {
				tpl = templates[i]
			} else {
				tpl = templates[len(templates)-1]
			}
		}
		if len(tpl.openTag) > 0 {
			buf = append(buf, tpl.openTag...)
		} else {
			buf = append(buf, `<w:p>`...)
		}
		if len(tpl.pPr) > 0 {
			buf = append(buf, tpl.pPr...)
		}
		if line != "" {
			buf = append(buf, `<w:r>`...)
			if len(tpl.rPr) > 0 {
				buf = append(buf, tpl.rPr...)
			}
			buf = append(buf, `<w:t xml:space="preserve">`...)
			buf = appendXMLEscaped(buf, line)
			buf = append(buf, `</w:t></w:r>`...)
		}
		buf = append(buf, `</w:p>`...)
	}
	return buf
}

// patchVMLTextBoxes 按文档顺序将编辑后的新段落文本无损回写至VML中各<v:textbox>的<w:txbxContent>并保留原有段落Run样式与图形外壳
// 入参: rawXML 原始VML XML字节切片, newTexts 按文本框顺序排列的新文本切片(每项以\n分隔多段)
// 返回: []byte 回写完成后的VML XML字节切片
func patchVMLTextBoxes(rawXML []byte, newTexts []string) []byte {
	if len(rawXML) == 0 || len(newTexts) == 0 {
		return bytes.Clone(rawXML)
	}
	type bytePatch struct {
		start int
		end   int
		data  []byte
	}
	var patches []bytePatch
	sc := newXMLScanner(rawXML)
	tbIdx := 0
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal("textbox") {
			continue
		}
		if tbIdx >= len(newTexts) {
			break
		}
		newText := newTexts[tbIdx]
		tbIdx++
		if sc.kind == xmlSelfClose {
			tagEnd := sc.pos
			if sc.tagStart >= 0 && tagEnd >= sc.tagStart+2 && rawXML[tagEnd-2] == '/' {
				tagName := string(sc.rawName)
				var rep []byte
				rep = append(rep, rawXML[sc.tagStart:tagEnd-2]...)
				rep = append(rep, `><w:txbxContent>`...)
				rep = append(rep, buildVMLPatchedTxBxBody(newText, nil)...)
				rep = append(rep, `</w:txbxContent></`...)
				rep = append(rep, tagName...)
				rep = append(rep, '>')
				patches = append(patches, bytePatch{start: sc.tagStart, end: tagEnd, data: rep})
			}
			continue
		}
		tbInnerStart := sc.pos
		tbDepth := 1
		patched := false
		divStart := -1
		divEnd := -1
		for tbDepth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if tbDepth == 1 && !patched && sc.isLocal("txbxContent") {
					if sc.kind == xmlSelfClose {
						tagName := string(sc.rawName)
						if sc.tagStart >= 0 && sc.pos >= sc.tagStart+2 && rawXML[sc.pos-2] == '/' {
							var rep []byte
							rep = append(rep, rawXML[sc.tagStart:sc.pos-2]...)
							rep = append(rep, '>')
							rep = append(rep, buildVMLPatchedTxBxBody(newText, nil)...)
							rep = append(rep, "</"...)
							rep = append(rep, tagName...)
							rep = append(rep, '>')
							patches = append(patches, bytePatch{start: sc.tagStart, end: sc.pos, data: rep})
							patched = true
						}
						continue
					}
					cStart := sc.pos
					sc.skipElement()
					cEnd := sc.tagStart
					if cStart >= 0 && cEnd >= cStart && cEnd <= len(rawXML) {
						tpls := extractVMLParaTemplates(rawXML[cStart:cEnd])
						patches = append(patches, bytePatch{
							start: cStart,
							end:   cEnd,
							data:  buildVMLPatchedTxBxBody(newText, tpls),
						})
						patched = true
					}
					continue
				}
				if tbDepth == 1 && !patched && divStart < 0 && sc.isLocal("div") && sc.kind == xmlStart {
					divStart = sc.pos
					sc.skipElement()
					divEnd = sc.tagStart
					continue
				}
				if sc.kind == xmlStart {
					tbDepth++
				}
			case xmlEnd:
				tbDepth--
				if tbDepth == 0 && !patched {
					if divStart >= 0 && divEnd >= divStart && divEnd <= len(rawXML) {
						var divBuf []byte
						divBuf = appendXMLEscaped(divBuf, newText)
						patches = append(patches, bytePatch{start: divStart, end: divEnd, data: divBuf})
					} else if tbInnerStart >= 0 && sc.tagStart >= tbInnerStart && sc.tagStart <= len(rawXML) {
						var ins []byte
						ins = append(ins, `<w:txbxContent>`...)
						ins = append(ins, buildVMLPatchedTxBxBody(newText, nil)...)
						ins = append(ins, `</w:txbxContent>`...)
						patches = append(patches, bytePatch{start: tbInnerStart, end: sc.tagStart, data: ins})
					}
				}
			}
		}
	}
	if len(patches) == 0 {
		return bytes.Clone(rawXML)
	}
	sort.Slice(patches, func(i, j int) bool { return patches[i].start < patches[j].start })
	out := make([]byte, 0, len(rawXML)+64)
	cursor := 0
	for _, pt := range patches {
		if pt.start < cursor {
			continue
		}
		out = append(out, rawXML[cursor:pt.start]...)
		out = append(out, pt.data...)
		cursor = pt.end
	}
	out = append(out, rawXML[cursor:]...)
	return out
}
