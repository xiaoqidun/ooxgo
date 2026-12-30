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
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// 幻灯片元素对齐方式枚举常量
const (
	// SlideAlignLeft 表示按左边界对齐
	SlideAlignLeft SlideAlignMode = iota
	// SlideAlignCenter 表示按水平中心对齐
	SlideAlignCenter
	// SlideAlignRight 表示按右边界对齐
	SlideAlignRight
	// SlideAlignTop 表示按顶边界对齐
	SlideAlignTop
	// SlideAlignMiddle 表示按垂直中心对齐
	SlideAlignMiddle
	// SlideAlignBottom 表示按底边界对齐
	SlideAlignBottom
)

// 幻灯片元素分布轴向枚举常量
const (
	// SlideDistributeHorizontal 表示沿水平方向等距分布
	SlideDistributeHorizontal SlideDistributeAxis = iota
	// SlideDistributeVertical 表示沿垂直方向等距分布
	SlideDistributeVertical
)

// PowerPoint形状布尔运算类型枚举常量
const (
	// SlideMergeShapesUnion 表示合并形状联合运算(Union)
	SlideMergeShapesUnion SlideMergeShapesOp = iota
	// SlideMergeShapesSubtract 表示合并形状剪除运算(Subtract)
	SlideMergeShapesSubtract
	// SlideMergeShapesIntersect 表示合并形状相交运算(Intersect)
	SlideMergeShapesIntersect
	// SlideMergeShapesCombine 表示合并形状异或组合运算(Combine/XOR)
	SlideMergeShapesCombine
	// SlideMergeShapesFragment 表示合并形状原子拆分运算(Fragment)
	SlideMergeShapesFragment
)

// 形状布尔运算容差与正交连接线避障间距常量
const (
	pptxMergeBoolTol   = 0.15
	pptxOrthoClearance = 14.0
)

// SlideAlignMode 表示幻灯片多形状对齐模式枚举
type SlideAlignMode uint8

// SlideDistributeAxis 表示幻灯片多形状等距分布轴向枚举
type SlideDistributeAxis uint8

// SlideMergeShapesOp 表示PowerPoint形状合并布尔运算类型枚举
type SlideMergeShapesOp uint8

// SlideFontStyle 描述TextRange2字符级字体与装饰样式覆写配置（nil指针字段表示保持原值不变）
type SlideFontStyle struct {
	Family         string
	EastAsia       string
	CS             string
	Symbol         string
	Size           float64
	Bold           *bool
	Italic         *bool
	Underline      *bool
	UnderlineStyle string
	UnderlineColor *gfxgo.Color
	Strikeout      *bool
	DoubleStrike   *bool
	Color          *gfxgo.Color
	CharSpacing    *float64
	Baseline       *float64
	Cap            string
	Highlight      *gfxgo.Color
}

// SlideBulletStyle 描述段落项目符号或自动编号配置
type SlideBulletStyle struct {
	Char        string
	AutoType    string
	StartAt     int
	Font        string
	Color       *gfxgo.Color
	Bold        *bool
	Italic      *bool
	SizePct     float64
	SizePt      float64
	Image       []byte
	ImageFormat string
	None        bool
}

// SlideSpacingStyle 描述段落行距、段前段后距与缩进覆写配置（nil指针字段表示保持原值不变）
type SlideSpacingStyle struct {
	SpaceBefore    *float64
	SpaceBeforePct *float64
	SpaceAfter     *float64
	SpaceAfterPct  *float64
	LineSpacing    *float64
	LineSpacingPt  *float64
	IndentLeft     *float64
	IndentRight    *float64
	FirstLine      *float64
}

// SlideTableStyleOptions 描述表格切换样式时的条件区域开关与主题上下文配置
type SlideTableStyleOptions struct {
	FirstRow     *bool
	LastRow      *bool
	FirstCol     *bool
	LastCol      *bool
	BandRow      *bool
	BandCol      *bool
	BandRowSize  int
	BandColSize  int
	Theme        *Theme
	ColorMap     map[string]string
	CustomStyles []SlideTableStyleDef
}

// pptxPathContour 保存单个闭合子轮廓路径、有向面积与包围盒用于拆分碎片聚类
type pptxPathContour struct {
	path   gfxgo.Path
	area   float64
	bounds gfxgo.Rect
	sample gfxgo.Point
}

// pptxOrthoSeg 表示正交连接线路由中的单条轴对齐折线段
type pptxOrthoSeg struct {
	a gfxgo.Point
	b gfxgo.Point
}

// MergeSlideShapes 对一组形状执行PowerPoint 5种布尔运算并返回继承首形状样式且包含CustomGeometry的独立结果元素切片
// 入参: targets 参与布尔运算的形状切片（至少2个元素）, op 布尔运算类型
// 返回: []*SlideElement 运算生成的结果形状切片（Fragment可能产生多块独立形状）, error 参数或运算错误
func MergeSlideShapes(targets []*SlideElement, op SlideMergeShapesOp) ([]*SlideElement, error) {
	if len(targets) < 2 {
		return nil, fmt.Errorf("%w: merge shapes requires at least 2 elements", ErrInvalidArgument)
	}
	valid := make([]*SlideElement, 0, len(targets))
	paths := make([]gfxgo.Path, 0, len(targets))
	for _, el := range targets {
		if el == nil {
			return nil, ErrNilArgument
		}
		wp := pptxElementWorldPath(el)
		if wp.Empty() {
			return nil, fmt.Errorf("%w: shape %q has empty geometry", ErrInvalidArgument, el.Name)
		}
		valid = append(valid, el)
		paths = append(paths, wp)
	}
	tmpl := valid[0]
	var resultPaths []gfxgo.Path
	switch op {
	case SlideMergeShapesUnion:
		acc := paths[0]
		for i := 1; i < len(paths); i++ {
			next, err := gfxgo.Combine(acc, paths[i], gfxgo.BoolUnion, pptxMergeBoolTol)
			if err != nil {
				return nil, err
			}
			acc = next
		}
		if !acc.Empty() {
			resultPaths = []gfxgo.Path{acc}
		}
	case SlideMergeShapesSubtract:
		acc := paths[0]
		for i := 1; i < len(paths); i++ {
			next, err := gfxgo.Combine(acc, paths[i], gfxgo.BoolSubtract, pptxMergeBoolTol)
			if err != nil {
				return nil, err
			}
			acc = next
			if acc.Empty() {
				break
			}
		}
		if !acc.Empty() {
			resultPaths = []gfxgo.Path{acc}
		}
	case SlideMergeShapesIntersect:
		acc := paths[0]
		for i := 1; i < len(paths); i++ {
			next, err := gfxgo.Combine(acc, paths[i], gfxgo.BoolIntersect, pptxMergeBoolTol)
			if err != nil {
				return nil, err
			}
			acc = next
			if acc.Empty() {
				break
			}
		}
		if !acc.Empty() {
			resultPaths = []gfxgo.Path{acc}
		}
	case SlideMergeShapesCombine:
		acc := paths[0]
		for i := 1; i < len(paths); i++ {
			next, err := gfxgo.Combine(acc, paths[i], gfxgo.BoolXor, pptxMergeBoolTol)
			if err != nil {
				return nil, err
			}
			acc = next
		}
		if !acc.Empty() {
			resultPaths = []gfxgo.Path{acc}
		}
	case SlideMergeShapesFragment:
		regions := []gfxgo.Path{paths[0]}
		unionPrev := paths[0]
		for i := 1; i < len(paths); i++ {
			cur := paths[i]
			nextRegions := make([]gfxgo.Path, 0, len(regions)*2+1)
			for _, reg := range regions {
				if reg.Empty() {
					continue
				}
				diff, err := gfxgo.Combine(reg, cur, gfxgo.BoolSubtract, pptxMergeBoolTol)
				if err != nil {
					return nil, err
				}
				if !diff.Empty() {
					nextRegions = append(nextRegions, diff)
				}
				inter, err := gfxgo.Combine(reg, cur, gfxgo.BoolIntersect, pptxMergeBoolTol)
				if err != nil {
					return nil, err
				}
				if !inter.Empty() {
					nextRegions = append(nextRegions, inter)
				}
			}
			rem, err := gfxgo.Combine(cur, unionPrev, gfxgo.BoolSubtract, pptxMergeBoolTol)
			if err != nil {
				return nil, err
			}
			if !rem.Empty() {
				nextRegions = append(nextRegions, rem)
			}
			u, err := gfxgo.Combine(unionPrev, cur, gfxgo.BoolUnion, pptxMergeBoolTol)
			if err != nil {
				return nil, err
			}
			unionPrev = u
			regions = nextRegions
		}
		for _, reg := range regions {
			parts := pptxSplitPathToComponents(reg)
			resultPaths = append(resultPaths, parts...)
		}
	default:
		return nil, fmt.Errorf("%w: unknown merge shapes op %d", ErrInvalidArgument, op)
	}
	if len(resultPaths) == 0 {
		return nil, nil
	}
	out := make([]*SlideElement, 0, len(resultPaths))
	for i, rp := range resultPaths {
		el := pptxBuildMergedElement(tmpl, rp, tmpl.ShapeID)
		if i > 0 {
			el.ShapeID = 0
			el.Paragraphs = nil
			if el.Name != "" {
				el.Name = fmt.Sprintf("%s %d", el.Name, i+1)
			}
		}
		out = append(out, el)
	}
	return out, nil
}

// pptxElementWorldPath 将SlideElement的自定义或预置几何按当前包围盒、旋转与翻转变换至幻灯片世界坐标路径
// 入参: el 幻灯片形状元素指针
// 返回: gfxgo.Path 幻灯片世界坐标系中的矢量路径
func pptxElementWorldPath(el *SlideElement) gfxgo.Path {
	if el == nil || el.Bounds.Empty() {
		return gfxgo.Path{}
	}
	w := el.Bounds.Width()
	h := el.Bounds.Height()
	if w <= 0 || h <= 0 {
		return gfxgo.Path{}
	}
	var local gfxgo.Path
	if el.CustomGeometry != nil {
		if dg := pptxCustomGeometryFromPublic(el.CustomGeometry); dg != nil {
			local = buildCustomGeometry(*dg, w, h)
		}
	}
	if local.Empty() && el.CustomPath != nil && !el.CustomPath.Empty() {
		local = *el.CustomPath
	}
	if local.Empty() {
		preset := el.PresetGeometry
		if preset == "" {
			preset = "rect"
		}
		local = buildPresetGeometry(preset, w, h, el.AdjustValues)
	}
	if local.Empty() {
		return gfxgo.Path{}
	}
	cx := w * 0.5
	cy := h * 0.5
	m := gfxgo.Identity()
	if el.FlipH || el.FlipV {
		sx, sy := 1.0, 1.0
		if el.FlipH {
			sx = -1.0
		}
		if el.FlipV {
			sy = -1.0
		}
		m = gfxgo.Translate(cx, cy).Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-cx, -cy)).Mul(m)
	}
	if math.Abs(el.Rotation) > 1e-6 {
		rad := el.Rotation * math.Pi / 180.0
		m = gfxgo.Translate(cx, cy).Mul(gfxgo.Rotate(rad)).Mul(gfxgo.Translate(-cx, -cy)).Mul(m)
	}
	m = gfxgo.Translate(el.Bounds.Min.X, el.Bounds.Min.Y).Mul(m)
	return local.Transform(m)
}

// pptxSplitPathToComponents 将布尔运算结果路径按独立外轮廓与嵌套孔洞拆分为互不连通的独立形状路径切片
// 入参: p 待拆分路径
// 返回: []gfxgo.Path 独立连通分量路径切片
func pptxSplitPathToComponents(p gfxgo.Path) []gfxgo.Path {
	if p.Empty() {
		return nil
	}
	var contours []pptxPathContour
	var curBuilder gfxgo.PathBuilder
	hasSub := false
	segCount := 0
	flush := func() {
		if !hasSub || segCount == 0 {
			curBuilder = gfxgo.PathBuilder{}
			hasSub = false
			segCount = 0
			return
		}
		sub := curBuilder.Build()
		b := sub.Bounds()
		if !sub.Empty() && !b.Empty() {
			tol := math.Min(math.Max(math.Hypot(b.Width(), b.Height())*0.002, 0.05), 0.5)
			flat := sub.Flatten(tol)
			polyPts := make([]gfxgo.Point, 0, 16)
			for fseg := range flat.Segments() {
				if fseg.Verb == gfxgo.VerbMove || fseg.Verb == gfxgo.VerbLine {
					if len(polyPts) == 0 || polyPts[len(polyPts)-1].Dist(fseg.P0) > 1e-6 {
						polyPts = append(polyPts, fseg.P0)
					}
				}
			}
			if len(polyPts) >= 3 {
				area := 0.0
				for i := range polyPts {
					j := (i + 1) % len(polyPts)
					area += polyPts[i].X*polyPts[j].Y - polyPts[j].X*polyPts[i].Y
				}
				area *= 0.5
				if math.Abs(area) > 1e-4 {
					cx, cy := 0.0, 0.0
					for _, pt := range polyPts {
						cx += pt.X
						cy += pt.Y
					}
					sample := gfxgo.Pt(cx/float64(len(polyPts)), cy/float64(len(polyPts)))
					if !sub.Contains(sample, gfxgo.FillEvenOdd) {
						sample = polyPts[0]
						eps := math.Min(math.Max(math.Min(b.Width(), b.Height())*0.02, 1e-3), 0.05)
						for i := range polyPts {
							p0 := polyPts[i]
							p1 := polyPts[(i+1)%len(polyPts)]
							dx, dy := p1.X-p0.X, p1.Y-p0.Y
							segLen := math.Hypot(dx, dy)
							if segLen < 1e-4 {
								continue
							}
							step := math.Min(eps, segLen*0.25)
							mx, my := (p0.X+p1.X)*0.5, (p0.Y+p1.Y)*0.5
							nx, ny := -dy/segLen*step, dx/segLen*step
							if cand := gfxgo.Pt(mx+nx, my+ny); sub.Contains(cand, gfxgo.FillEvenOdd) {
								sample = cand
								break
							}
							if cand := gfxgo.Pt(mx-nx, my-ny); sub.Contains(cand, gfxgo.FillEvenOdd) {
								sample = cand
								break
							}
						}
					}
					contours = append(contours, pptxPathContour{
						path:   sub,
						area:   math.Abs(area),
						bounds: b,
						sample: sample,
					})
				}
			}
		}
		curBuilder = gfxgo.PathBuilder{}
		hasSub = false
		segCount = 0
	}
	for seg := range p.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			flush()
			curBuilder.MoveTo(seg.P0)
			hasSub = true
		case gfxgo.VerbLine:
			curBuilder.LineTo(seg.P0)
			segCount++
		case gfxgo.VerbQuad:
			curBuilder.QuadTo(seg.P0, seg.P1)
			segCount++
		case gfxgo.VerbCubic:
			curBuilder.CubicTo(seg.P0, seg.P1, seg.P2)
			segCount++
		case gfxgo.VerbConic:
			curBuilder.ConicTo(seg.P0, seg.P1, seg.Weight)
			segCount++
		case gfxgo.VerbClose:
			curBuilder.Close()
			flush()
		}
	}
	flush()
	if len(contours) <= 1 {
		return []gfxgo.Path{p}
	}
	sort.Slice(contours, func(i, j int) bool {
		return contours[i].area > contours[j].area
	})
	parent := make([]int, len(contours))
	depth := make([]int, len(contours))
	for i := range contours {
		parent[i] = -1
		for j := i - 1; j >= 0; j-- {
			if contours[j].bounds.Contains(contours[i].sample) && contours[j].path.Contains(contours[i].sample, gfxgo.FillEvenOdd) {
				parent[i] = j
				depth[i] = depth[j] + 1
				break
			}
		}
	}
	groupIdx := make(map[int]int, len(contours))
	var builders []gfxgo.PathBuilder
	for i, c := range contours {
		if depth[i]%2 == 0 {
			groupIdx[i] = len(builders)
			var b gfxgo.PathBuilder
			b.AddPath(c.path, gfxgo.Identity())
			builders = append(builders, b)
		} else {
			pIdx := parent[i]
			if gIdx, ok := groupIdx[pIdx]; ok {
				builders[gIdx].AddPath(c.path, gfxgo.Identity())
			}
		}
	}
	out := make([]gfxgo.Path, 0, len(builders))
	for i := range builders {
		if built := builders[i].Build(); !built.Empty() {
			out = append(out, built)
		}
	}
	return out
}

// pptxPathToCustomGeometry 将局部坐标系矢量路径转换为完整可往返ECMA-376<a:custGeom>结构
// 入参: localPath 局部坐标路径（原点位于包围盒左上角）, bounds 形状外包围盒(pt)
// 返回: *CustomGeometry 公开自定义几何定义指针
func pptxPathToCustomGeometry(localPath gfxgo.Path, bounds gfxgo.Rect) *CustomGeometry {
	wPt := math.Max(bounds.Width(), 0.01)
	hPt := math.Max(bounds.Height(), 0.01)
	wGrid := math.Max(math.Round(wPt*emuPerPt), 1)
	hGrid := math.Max(math.Round(hPt*emuPerPt), 1)
	fmtPt := func(pt gfxgo.Point) [2]string {
		gx := math.Round(pt.X * emuPerPt)
		gy := math.Round(pt.Y * emuPerPt)
		return [2]string{strconv.FormatInt(int64(gx), 10), strconv.FormatInt(int64(gy), 10)}
	}
	var cmds []CustomGeometryCommand
	var cur, subStart gfxgo.Point
	for seg := range localPath.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			cmds = append(cmds, CustomGeometryCommand{Kind: "moveTo", Points: [][2]string{fmtPt(seg.P0)}})
			cur = seg.P0
			subStart = seg.P0
		case gfxgo.VerbLine:
			cmds = append(cmds, CustomGeometryCommand{Kind: "lnTo", Points: [][2]string{fmtPt(seg.P0)}})
			cur = seg.P0
		case gfxgo.VerbQuad:
			cmds = append(cmds, CustomGeometryCommand{Kind: "quadBezTo", Points: [][2]string{fmtPt(seg.P0), fmtPt(seg.P1)}})
			cur = seg.P1
		case gfxgo.VerbCubic:
			cmds = append(cmds, CustomGeometryCommand{Kind: "cubicBezTo", Points: [][2]string{fmtPt(seg.P0), fmtPt(seg.P1), fmtPt(seg.P2)}})
			cur = seg.P2
		case gfxgo.VerbConic:
			if !isFiniteFloat(seg.Weight) || seg.Weight <= 0 {
				cmds = append(cmds, CustomGeometryCommand{Kind: "lnTo", Points: [][2]string{fmtPt(seg.P1)}})
			} else {
				gfxgo.ConicToCubics(cur, seg.P0, seg.P1, seg.Weight, 0.05, func(c1, c2, end gfxgo.Point) {
					cmds = append(cmds, CustomGeometryCommand{Kind: "cubicBezTo", Points: [][2]string{fmtPt(c1), fmtPt(c2), fmtPt(end)}})
				})
			}
			cur = seg.P1
		case gfxgo.VerbClose:
			cmds = append(cmds, CustomGeometryCommand{Kind: "close"})
			cur = subStart
		}
	}
	return &CustomGeometry{
		TextRect: &GeometryTextRect{Left: "l", Top: "t", Right: "r", Bottom: "b"},
		Paths: []CustomGeometryPath{{
			Width:       wGrid,
			Height:      hGrid,
			Fill:        "norm",
			Stroke:      true,
			ExtrusionOK: true,
			Commands:    cmds,
		}},
	}
}

// pptxBuildMergedElement 基于首形状样式模板与布尔结果世界路径构建标准自定义几何SlideElement
// 入参: tmpl 继承样式的首形状模板, worldPath 布尔运算结果世界路径, shapeID 分配的形状ID
// 返回: *SlideElement 新构建的自定义几何形状指针
func pptxBuildMergedElement(tmpl *SlideElement, worldPath gfxgo.Path, shapeID uint32) *SlideElement {
	el := pptxCloneElementPtr(tmpl)
	b := worldPath.Bounds()
	local := worldPath.Transform(gfxgo.Translate(-b.Min.X, -b.Min.Y))
	el.ShapeID = shapeID
	el.Kind = "shape"
	el.Placeholder = ""
	el.PlaceholderIndex = ""
	el.IsConnector = false
	el.StartConnectionID = 0
	el.EndConnectionID = 0
	el.Bounds = b
	el.Rotation = 0
	el.HasExplicitRotation = false
	el.FlipH = false
	el.HasExplicitFlipH = false
	el.FlipV = false
	el.HasExplicitFlipV = false
	el.PresetGeometry = ""
	el.AdjustValues = nil
	el.CustomPath = &local
	el.CustomGeometry = pptxPathToCustomGeometry(local, b)
	el.Children = nil
	el.GroupChildBounds = nil
	el.Table = nil
	el.Chart = nil
	el.SmartArt = nil
	el.Media = nil
	el.RawGraphicXML = nil
	return el
}

// pptxInsertStringAtRune 按Unicode字符偏移位置向字符串中插入子串
// 入参: s 原字符串, runeOffset 目标字符偏移（越界自动夹紧）, ins 待插入文本
// 返回: string 插入后的新字符串
func pptxInsertStringAtRune(s string, runeOffset int, ins string) string {
	if ins == "" {
		return s
	}
	if runeOffset <= 0 {
		return ins + s
	}
	byteIdx := len(s)
	cur := 0
	for i := range s {
		if cur == runeOffset {
			byteIdx = i
			break
		}
		cur++
	}
	return s[:byteIdx] + ins + s[byteIdx:]
}

// pptxDeleteStringRangeRunes 按Unicode字符起止范围删除字符串中指定长度子串
// 入参: s 原字符串, startRune 起始字符偏移, length 删除字符数
// 返回: string 删除后的新字符串
func pptxDeleteStringRangeRunes(s string, startRune, length int) string {
	if length <= 0 || s == "" {
		return s
	}
	if startRune < 0 {
		length += startRune
		startRune = 0
	}
	if length <= 0 {
		return s
	}
	endRune := startRune + length
	startByte, endByte := len(s), len(s)
	cur := 0
	for i := range s {
		if cur == startRune {
			startByte = i
		}
		if cur == endRune {
			endByte = i
			break
		}
		cur++
	}
	if startByte >= len(s) {
		return s
	}
	return s[:startByte] + s[endByte:]
}

// pptxApplyFontStyleToRun 将SlideFontStyle非零配置应用到单个SlideRun
// 入参: r 目标文本片段指针, style 字体样式配置
func pptxApplyFontStyleToRun(r *SlideRun, style SlideFontStyle) {
	if r == nil {
		return
	}
	if style.Family != "" {
		r.FontFamily = style.Family
	}
	if style.EastAsia != "" {
		r.FontEastAsia = style.EastAsia
	}
	if style.CS != "" {
		r.FontCS = style.CS
	}
	if style.Symbol != "" {
		r.FontSymbol = style.Symbol
	}
	if pptxIsFinite(style.Size) && style.Size > 0 {
		r.FontSize = style.Size
	}
	if style.Bold != nil {
		r.Bold = *style.Bold
		r.ExplicitBold = true
	}
	if style.Italic != nil {
		r.Italic = *style.Italic
		r.ExplicitItalic = true
	}
	if style.Underline != nil {
		r.Underline = *style.Underline
		r.hasExplicitUnderline = true
	}
	if style.UnderlineStyle != "" {
		r.UnderlineStyle = style.UnderlineStyle
		if style.Underline == nil {
			r.Underline = !strings.EqualFold(style.UnderlineStyle, "none")
			r.hasExplicitUnderline = true
		}
	}
	if style.UnderlineColor != nil {
		r.UnderlineColor = cloneColorPtr(style.UnderlineColor)
	}
	if style.Strikeout != nil {
		r.Strikeout = *style.Strikeout
		r.hasExplicitStrike = true
	}
	if style.DoubleStrike != nil {
		r.DoubleStrike = *style.DoubleStrike
		r.hasExplicitDoubleStrike = true
	}
	if style.Color != nil {
		r.Color = *style.Color
		r.NoFill = false
		r.Fill = nil
	}
	if style.CharSpacing != nil && pptxIsFinite(*style.CharSpacing) {
		r.CharSpacing = *style.CharSpacing
	}
	if style.Baseline != nil && pptxIsFinite(*style.Baseline) {
		r.Baseline = *style.Baseline
	}
	if style.Cap != "" {
		r.Cap = style.Cap
	}
	if style.Highlight != nil {
		r.Highlight = cloneColorPtr(style.Highlight)
	}
}

// pptxElementHasContent 判断幻灯片占位符或普通元素是否包含非空用户内容
// 入参: el 目标元素指针
// 返回: bool 是否含有效文本、图像、表格、图表、SmartArt或媒体内容
func pptxElementHasContent(el *SlideElement) bool {
	if el == nil {
		return false
	}
	if el.Table != nil || el.Chart != nil || el.SmartArt != nil || el.Media != nil || len(el.ImageData) > 0 || len(el.SVGData) > 0 || len(el.RawGraphicXML) > 0 || len(el.Children) > 0 {
		return true
	}
	for _, p := range el.Paragraphs {
		for _, r := range p.Runs {
			if strings.TrimSpace(r.Text) != "" || r.Math != nil || r.FieldType != "" {
				return true
			}
		}
	}
	return false
}

// pptxPHTypeCompatGroup 返回占位符类型的语义等效分组名供版式重映射回退匹配
// 入参: phType 占位符类型名
// 返回: string 等效语义分组标识
func pptxPHTypeCompatGroup(phType string) string {
	switch strings.ToLower(strings.TrimSpace(phType)) {
	case "title", "ctrtitle":
		return "title"
	case "body", "obj", "subtitle", "tbl", "chart", "dgm", "pic", "media", "clipart":
		return "body"
	case "dt":
		return "dt"
	case "ftr":
		return "ftr"
	case "sldnum":
		return "sldnum"
	default:
		return strings.ToLower(strings.TrimSpace(phType))
	}
}

// pptxMatchLayoutPlaceholder 在目标版式占位符列表中按精确类型+索引、类型、索引及语义组优先级匹配对应占位符
// 入参: src 待映射占位符元素, layoutPHs 版式占位符列表, used 已占用版式占位符索引集合
// 返回: int 命中的版式占位符0基索引，未命中返回-1
func pptxMatchLayoutPlaceholder(src *SlideElement, layoutPHs []*SlideElement, used map[int]bool) int {
	if src == nil || len(layoutPHs) == 0 {
		return -1
	}
	st := strings.ToLower(strings.TrimSpace(src.Placeholder))
	si := strings.TrimSpace(src.PlaceholderIndex)
	if st != "" && si != "" {
		for i, ph := range layoutPHs {
			if ph != nil && !used[i] && strings.EqualFold(strings.TrimSpace(ph.Placeholder), st) && strings.TrimSpace(ph.PlaceholderIndex) == si {
				return i
			}
		}
	}
	if si != "" {
		for i, ph := range layoutPHs {
			if ph != nil && !used[i] && strings.TrimSpace(ph.PlaceholderIndex) == si && (st == "" || pptxPHTypeCompatGroup(ph.Placeholder) == pptxPHTypeCompatGroup(st)) {
				return i
			}
		}
	}
	if st != "" {
		for i, ph := range layoutPHs {
			if ph != nil && !used[i] && strings.EqualFold(strings.TrimSpace(ph.Placeholder), st) {
				return i
			}
		}
		grp := pptxPHTypeCompatGroup(st)
		for i, ph := range layoutPHs {
			if ph != nil && !used[i] && pptxPHTypeCompatGroup(ph.Placeholder) == grp {
				return i
			}
		}
	}
	if si != "" {
		for i, ph := range layoutPHs {
			if ph != nil && !used[i] && strings.TrimSpace(ph.PlaceholderIndex) == si {
				return i
			}
		}
	}
	return -1
}

// pptxRecalculateElementAutoFit 按当前文本框尺寸与字体目录精确二分重算normAutofit字号缩放与行距缩减比例
// 入参: el 目标文本框或形状元素指针, fonts 可选自定义字体目录（为nil时采用默认字体目录）
// 返回: float64 计算后的字号缩放比例(0,1], float64 计算后的行距缩减比例[0,0.2]
func pptxRecalculateElementAutoFit(el *SlideElement, fonts *fontCatalog) (float64, float64) {
	if el == nil || len(el.Paragraphs) == 0 || el.Bounds.Empty() {
		return 1.0, 0.0
	}
	if fonts == nil {
		fonts = getDefaultSceneFonts()
	}
	boxW := el.Bounds.Width()
	boxH := el.Bounds.Height()
	padT, padR, padB, padL := pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR
	if el.HasExplicitTextPadding || el.TextPadding != [4]float64{} {
		padT, padR, padB, padL = el.TextPadding[0], el.TextPadding[1], el.TextPadding[2], el.TextPadding[3]
	}
	if el.TextDirection == "vert" || el.TextDirection == "vert270" {
		boxW, boxH = boxH, boxW
		if el.TextDirection == "vert" {
			padT, padR, padB, padL = padR, padB, padL, padT
		} else {
			padT, padR, padB, padL = padL, padT, padR, padB
		}
	}
	innerW := math.Max(boxW-padL-padR, 1.0)
	innerH := math.Max(boxH-padT-padB, 1.0)
	wrap := true
	if el.TextWrap != nil {
		wrap = *el.TextWrap
	}
	spcFirstLast := false
	if el.TextSpaceFirstLastParagraph != nil {
		spcFirstLast = *el.TextSpaceFirstLastParagraph
	}
	numCol := pptxClampNumCol(el.TextColumnCount)
	spcCol := math.Max(el.TextColumnSpacing, 0)
	colW := innerW
	if numCol > 1 {
		colW = math.Max((innerW-spcCol*float64(numCol-1))/float64(numCol), 8.0)
	}
	paras := pptxCloneParagraphs(el.Paragraphs)
	for pi := range paras {
		for ri := range paras[pi].Runs {
			if paras[pi].Runs[ri].FontSize <= 0 {
				paras[pi].Runs[ri].FontSize = pptxDefaultFontSizePt
			}
			if paras[pi].Runs[ri].FontFamily == "" {
				paras[pi].Runs[ri].FontFamily = "Calibri"
			}
		}
	}
	if el.TextDirection == "eaVert" || el.TextDirection == "mongolianVert" || el.TextDirection == "wordArtVert" || el.TextDirection == "wordArtVertRtl" {
		renderMode := "eaVert"
		if el.TextDirection == "wordArtVert" || el.TextDirection == "wordArtVertRtl" {
			renderMode = "wordArtVert"
		}
		bandH := innerH
		if numCol > 1 {
			bandH = math.Max((innerH-spcCol*float64(numCol-1))/float64(numCol), 12.0)
		}
		baseVert := pptxBuildBaseVertParas(paras, renderMode, fonts)
		fitsVert := func(scale, red float64) bool {
			cols, totalW := pptxLayoutVerticalColsCore(paras, baseVert, scale, red, bandH, wrap, spcFirstLast, renderMode, fonts)
			return pptxFitsVertBands(cols, totalW, innerW, bandH, numCol, spcFirstLast)
		}
		if fitsVert(1.0, 0.0) {
			return 1.0, 0.0
		}
		lo, hi := 0.02, 1.0
		bestScale, bestRed := lo, 0.20
		for iter := 0; iter < 20; iter++ {
			if hi-lo < 1e-4 {
				break
			}
			mid := 0.5 * (lo + hi)
			red := math.Min(0.20, (1.0-mid)*0.20)
			if fitsVert(mid, red) {
				bestScale, bestRed = mid, red
				lo = mid
			} else {
				hi = mid
			}
		}
		return bestScale, bestRed
	}
	fitsHorz := func(ls []pptxVisualLine, th float64) bool {
		if !wrap && colW > 4.0 {
			for _, vl := range ls {
				if vl.indent+vl.width+vl.indentRight > colW+0.5 {
					return false
				}
			}
		}
		if numCol > 1 {
			return pptxFitsColumns(ls, innerH, numCol)
		}
		return th <= innerH+0.5
	}
	baseParas := pptxBuildBaseParas(paras, fonts)
	lines0, totalH0 := pptxLayoutParagraphsFromCache(paras, baseParas, 1.0, 0.0, colW, wrap, spcFirstLast, fonts)
	if fitsHorz(lines0, totalH0) {
		return 1.0, 0.0
	}
	lo, hi := 0.02, 1.0
	bestScale, bestRed := lo, 0.20
	for iter := 0; iter < 20; iter++ {
		if hi-lo < 1e-4 {
			break
		}
		mid := 0.5 * (lo + hi)
		red := math.Min(0.20, (1.0-mid)*0.20)
		cl, ch := pptxLayoutParagraphsFromCache(paras, baseParas, mid, red, colW, wrap, spcFirstLast, fonts)
		if fitsHorz(cl, ch) {
			bestScale, bestRed = mid, red
			lo = mid
		} else {
			hi = mid
		}
	}
	return bestScale, bestRed
}

// pptxMergeColorMapLayers 按ECMA-376层级从默认颜色映射出发依次叠加各非空颜色映射覆盖层
// 入参: layers 按低到高优先级排列的颜色映射覆盖表
// 返回: map[string]string 合并后的完整颜色映射表副本
func pptxMergeColorMapLayers(layers ...map[string]string) map[string]string {
	out := make(map[string]string, len(pptxDefaultClrMap))
	for k, v := range pptxDefaultClrMap {
		out[k] = v
	}
	for _, layer := range layers {
		for k, v := range layer {
			if k != "" && v != "" {
				out[k] = v
			}
		}
	}
	return out
}

// pptxFlattenGroupChildren 将组合上残留的GroupChildBounds、Rotation与FlipH/FlipV同步烘焙至直接子元素坐标系并归一化组自身变换
// 入参: grp 组合形状元素指针
func pptxFlattenGroupChildren(grp *SlideElement) {
	if grp == nil || grp.Kind != "group" || len(grp.Children) == 0 {
		return
	}
	needFlatten := grp.Rotation != 0 || grp.FlipH || grp.FlipV
	if grp.GroupChildBounds != nil && *grp.GroupChildBounds != grp.Bounds {
		needFlatten = true
	}
	if !needFlatten {
		cb := grp.Bounds
		grp.GroupChildBounds = &cb
		return
	}
	expanded := pptxUngroupChildren(grp)
	grp.Children = make([]SlideElement, len(expanded))
	for i, ch := range expanded {
		grp.Children[i] = *ch
	}
	if b := pptxGroupChildrenBounds(grp.Children, grp.Bounds); !b.Empty() {
		grp.Bounds = b
	}
	cb := grp.Bounds
	grp.GroupChildBounds = &cb
	grp.Rotation = 0
	grp.HasExplicitRotation = false
	grp.FlipH = false
	grp.HasExplicitFlipH = false
	grp.FlipV = false
	grp.HasExplicitFlipV = false
}

// pptxOrthoSegIntersectsRect 判断单条轴对齐正交线段是否严格穿透目标障碍包围盒内部
// 入参: seg 轴对齐正交线段, r 目标障碍矩形
// 返回: bool 是否发生穿模相交
func pptxOrthoSegIntersectsRect(seg pptxOrthoSeg, r gfxgo.Rect) bool {
	if r.Empty() {
		return false
	}
	const eps = 0.5
	minX := math.Min(seg.a.X, seg.b.X)
	maxX := math.Max(seg.a.X, seg.b.X)
	minY := math.Min(seg.a.Y, seg.b.Y)
	maxY := math.Max(seg.a.Y, seg.b.Y)
	if math.Abs(seg.a.Y-seg.b.Y) < 1e-4 {
		y := seg.a.Y
		return y > r.Min.Y+eps && y < r.Max.Y-eps && maxX > r.Min.X+eps && minX < r.Max.X-eps
	}
	if math.Abs(seg.a.X-seg.b.X) < 1e-4 {
		x := seg.a.X
		return x > r.Min.X+eps && x < r.Max.X-eps && maxY > r.Min.Y+eps && minY < r.Max.Y-eps
	}
	return false
}

// pptxOrthoPolylinePenalty 计算给定正交折线顶点序列的总穿模碰撞数与路径总长度
// 入参: pts 正交折线顶点列表, obstacles 需避让的形状包围盒切片
// 返回: int 穿模次数, float64 路径曼哈顿总长度
func pptxOrthoPolylinePenalty(pts []gfxgo.Point, obstacles []gfxgo.Rect) (int, float64) {
	hits := 0
	totalLen := 0.0
	for i := 0; i+1 < len(pts); i++ {
		seg := pptxOrthoSeg{a: pts[i], b: pts[i+1]}
		totalLen += math.Abs(seg.b.X-seg.a.X) + math.Abs(seg.b.Y-seg.a.Y)
		for _, ob := range obstacles {
			if pptxOrthoSegIntersectsRect(seg, ob) {
				hits++
			}
		}
	}
	return hits, totalLen
}

// pptxSimplifyOrthoPoints 合并正交折线中零长度重合点与共线中间冗余顶点
// 入参: pts 原始正交折线顶点列表
// 返回: []gfxgo.Point 精简后的正交折线顶点列表
func pptxSimplifyOrthoPoints(pts []gfxgo.Point) []gfxgo.Point {
	if len(pts) <= 2 {
		return pts
	}
	dedup := make([]gfxgo.Point, 0, len(pts))
	for _, p := range pts {
		if len(dedup) > 0 {
			last := dedup[len(dedup)-1]
			if math.Abs(p.X-last.X) < 1e-3 && math.Abs(p.Y-last.Y) < 1e-3 {
				continue
			}
		}
		dedup = append(dedup, p)
	}
	if len(dedup) <= 2 {
		return dedup
	}
	out := make([]gfxgo.Point, 0, len(dedup))
	out = append(out, dedup[0])
	for i := 1; i+1 < len(dedup); i++ {
		prev := out[len(out)-1]
		cur := dedup[i]
		next := dedup[i+1]
		sameX := math.Abs(prev.X-cur.X) < 1e-3 && math.Abs(cur.X-next.X) < 1e-3
		sameY := math.Abs(prev.Y-cur.Y) < 1e-3 && math.Abs(cur.Y-next.Y) < 1e-3
		if sameX || sameY {
			continue
		}
		out = append(out, cur)
	}
	out = append(out, dedup[len(dedup)-1])
	return out
}

// pptxBuildOrthoRoutePath 从起止锚点、法向出口方向与障碍包围盒集合求解最优无穿模正交折线顶点序列
// 入参: p0 起点, dir0 起点出口法向量, p1 终点, dir1 终点入口法向量, obstacles 需避让的源/目标及其他形状包围盒列表
// 返回: []gfxgo.Point 精简后的正交折线顶点切片
func pptxBuildOrthoRoutePath(p0, dir0, p1, dir1 gfxgo.Point, obstacles []gfxgo.Rect) []gfxgo.Point {
	m := pptxOrthoClearance
	s0 := gfxgo.Pt(p0.X+dir0.X*m, p0.Y+dir0.Y*m)
	s1 := gfxgo.Pt(p1.X+dir1.X*m, p1.Y+dir1.Y*m)
	minX := math.Min(s0.X, s1.X)
	maxX := math.Max(s0.X, s1.X)
	minY := math.Min(s0.Y, s1.Y)
	maxY := math.Max(s0.Y, s1.Y)
	for _, ob := range obstacles {
		if ob.Empty() {
			continue
		}
		if ob.Min.X < minX {
			minX = ob.Min.X
		}
		if ob.Max.X > maxX {
			maxX = ob.Max.X
		}
		if ob.Min.Y < minY {
			minY = ob.Min.Y
		}
		if ob.Max.Y > maxY {
			maxY = ob.Max.Y
		}
	}
	midX := (s0.X + s1.X) * 0.5
	midY := (s0.Y + s1.Y) * 0.5
	xs := []float64{midX, s0.X, s1.X, minX - m, maxX + m}
	ys := []float64{midY, s0.Y, s1.Y, minY - m, maxY + m}
	for _, ob := range obstacles {
		if ob.Empty() {
			continue
		}
		xs = append(xs, ob.Min.X-m, ob.Max.X+m)
		ys = append(ys, ob.Min.Y-m, ob.Max.Y+m)
	}
	var candidates [][]gfxgo.Point
	candidates = append(candidates,
		[]gfxgo.Point{p0, s0, gfxgo.Pt(s0.X, s1.Y), s1, p1},
		[]gfxgo.Point{p0, s0, gfxgo.Pt(s1.X, s0.Y), s1, p1},
	)
	for _, x := range xs {
		candidates = append(candidates, []gfxgo.Point{p0, s0, gfxgo.Pt(x, s0.Y), gfxgo.Pt(x, s1.Y), s1, p1})
	}
	for _, y := range ys {
		candidates = append(candidates, []gfxgo.Point{p0, s0, gfxgo.Pt(s0.X, y), gfxgo.Pt(s1.X, y), s1, p1})
	}
	for _, x := range []float64{minX - m, maxX + m} {
		for _, y := range []float64{minY - m, maxY + m} {
			candidates = append(candidates,
				[]gfxgo.Point{p0, s0, gfxgo.Pt(s0.X, y), gfxgo.Pt(x, y), gfxgo.Pt(x, s1.Y), s1, p1},
				[]gfxgo.Point{p0, s0, gfxgo.Pt(x, s0.Y), gfxgo.Pt(x, y), gfxgo.Pt(s1.X, y), s1, p1},
			)
		}
	}
	bestPts := pptxSimplifyOrthoPoints(candidates[0])
	bestHits, bestLen := pptxOrthoPolylinePenalty(bestPts, obstacles)
	bestBends := len(bestPts)
	for _, cand := range candidates[1:] {
		sp := pptxSimplifyOrthoPoints(cand)
		hits, length := pptxOrthoPolylinePenalty(sp, obstacles)
		bends := len(sp)
		if hits < bestHits || (hits == bestHits && (length+float64(bends)*4.0 < bestLen+float64(bestBends)*4.0-1e-3)) {
			bestPts = sp
			bestHits = hits
			bestLen = length
			bestBends = bends
		}
	}
	return bestPts
}

// pptxRerouteConnectorOrthogonal 针对straight/bent/elbow/curved连接线执行起止锚点更新与正交避障折线路由计算
// 入参: el 连接线元素指针, shapes 同页全部形状ID到最新几何信息的映射表
func pptxRerouteConnectorOrthogonal(el *SlideElement, shapes map[uint32]pptxConnShapeInfo) {
	if el == nil || (!el.IsConnector && el.StartConnectionID == 0 && el.EndConnectionID == 0) {
		return
	}
	p0, p1 := pptxConnectorCurrentEndpoints(el)
	var dir0, dir1 gfxgo.Point
	hasStart, hasEnd := false, false
	if el.StartConnectionID != 0 {
		if info, ok := shapes[el.StartConnectionID]; ok {
			p0, dir0 = pptxConnSitePointAndDir(info, el.StartConnectionIndex)
			hasStart = true
		}
	}
	if el.EndConnectionID != 0 {
		if info, ok := shapes[el.EndConnectionID]; ok {
			p1, dir1 = pptxConnSitePointAndDir(info, el.EndConnectionIndex)
			hasEnd = true
		}
	}
	if !hasStart && !hasEnd {
		return
	}
	dx := p1.X - p0.X
	dy := p1.Y - p0.Y
	preset := strings.TrimSpace(el.PresetGeometry)
	if preset == "" {
		preset = "straightConnector1"
		el.PresetGeometry = preset
	}
	isElbow := strings.EqualFold(preset, "elbowConnector")
	if isElbow {
		preset = "bentConnector3"
		el.PresetGeometry = preset
	}
	isBent := strings.HasPrefix(preset, "bentConnector")
	isCurved := strings.HasPrefix(preset, "curvedConnector")
	if !isBent && !isCurved {
		minX := math.Min(p0.X, p1.X)
		minY := math.Min(p0.Y, p1.Y)
		el.Bounds = gfxgo.RectXYWH(minX, minY, math.Abs(dx), math.Abs(dy))
		el.Rotation = 0
		el.HasExplicitRotation = true
		el.FlipH = dx < 0
		el.HasExplicitFlipH = true
		el.FlipV = dy < 0
		el.HasExplicitFlipV = true
		return
	}
	if !hasStart {
		if math.Abs(dx) >= math.Abs(dy) {
			if dx >= 0 {
				dir0 = gfxgo.Pt(1, 0)
			} else {
				dir0 = gfxgo.Pt(-1, 0)
			}
		} else {
			if dy >= 0 {
				dir0 = gfxgo.Pt(0, 1)
			} else {
				dir0 = gfxgo.Pt(0, -1)
			}
		}
	}
	if !hasEnd {
		if math.Abs(dx) >= math.Abs(dy) {
			if dx >= 0 {
				dir1 = gfxgo.Pt(-1, 0)
			} else {
				dir1 = gfxgo.Pt(1, 0)
			}
		} else {
			if dy >= 0 {
				dir1 = gfxgo.Pt(0, -1)
			} else {
				dir1 = gfxgo.Pt(0, 1)
			}
		}
	}
	startVert := hasStart && math.Abs(dir0.Y) > math.Abs(dir0.X)
	endVert := hasEnd && math.Abs(dir1.Y) > math.Abs(dir1.X)
	if isBent {
		obstacles := make([]gfxgo.Rect, 0, len(shapes))
		for sid, info := range shapes {
			if sid == el.ShapeID || info.bounds.Empty() {
				continue
			}
			obstacles = append(obstacles, info.bounds)
		}
		nativeClear := false
		if !isElbow && (preset == "bentConnector3" || preset == "bentConnector2") {
			if startVert && (!hasEnd || endVert) && dir0.Y*dy > 1e-3 && (!hasEnd || dir1.Y*dy < -1e-3) {
				midY := (p0.Y + p1.Y) * 0.5
				stdPts := []gfxgo.Point{p0, gfxgo.Pt(p0.X, midY), gfxgo.Pt(p1.X, midY), p1}
				if hits, _ := pptxOrthoPolylinePenalty(stdPts, obstacles); hits == 0 {
					nativeClear = true
				}
			} else if !startVert && (!hasEnd || !endVert) && dir0.X*dx > 1e-3 && (!hasEnd || dir1.X*dx < -1e-3) {
				midX := (p0.X + p1.X) * 0.5
				stdPts := []gfxgo.Point{p0, gfxgo.Pt(midX, p0.Y), gfxgo.Pt(midX, p1.Y), p1}
				if hits, _ := pptxOrthoPolylinePenalty(stdPts, obstacles); hits == 0 {
					nativeClear = true
				}
			}
		}
		if nativeClear {
			el.CustomPath = nil
			el.CustomGeometry = nil
		} else {
			routePts := pptxBuildOrthoRoutePath(p0, dir0, p1, dir1, obstacles)
			if len(routePts) >= 2 {
				minX, minY := routePts[0].X, routePts[0].Y
				maxX, maxY := minX, minY
				for _, pt := range routePts[1:] {
					if pt.X < minX {
						minX = pt.X
					}
					if pt.X > maxX {
						maxX = pt.X
					}
					if pt.Y < minY {
						minY = pt.Y
					}
					if pt.Y > maxY {
						maxY = pt.Y
					}
				}
				boxW := math.Max(maxX-minX, 0.5)
				boxH := math.Max(maxY-minY, 0.5)
				el.Bounds = gfxgo.RectXYWH(minX, minY, boxW, boxH)
				el.Rotation = 0
				el.HasExplicitRotation = true
				el.FlipH = false
				el.HasExplicitFlipH = true
				el.FlipV = false
				el.HasExplicitFlipV = true
				var pb gfxgo.PathBuilder
				pb.MoveTo(gfxgo.Pt(routePts[0].X-minX, routePts[0].Y-minY))
				for _, pt := range routePts[1:] {
					pb.LineTo(gfxgo.Pt(pt.X-minX, pt.Y-minY))
				}
				localP := pb.Build()
				el.CustomPath = &localP
				cg := pptxPathToCustomGeometry(localP, el.Bounds)
				if len(cg.Paths) > 0 {
					cg.Paths[0].Fill = "none"
				}
				el.CustomGeometry = cg
				if el.AdjustValues == nil {
					el.AdjustValues = make(map[string]float64)
				}
				if len(routePts) == 4 && math.Abs(dx) > 1e-3 && math.Abs(routePts[1].X-routePts[2].X) < 1e-3 {
					el.AdjustValues["adj1"] = (routePts[1].X - p0.X) / dx * 100000.0
				} else if len(routePts) == 4 && math.Abs(dy) > 1e-3 && math.Abs(routePts[1].Y-routePts[2].Y) < 1e-3 {
					el.AdjustValues["adj1"] = (routePts[1].Y - p0.Y) / dy * 100000.0
				}
				return
			}
		}
	}
	if startVert && (!hasEnd || endVert || preset == "curvedConnector2" || preset == "bentConnector2") {
		cx := (p0.X + p1.X) * 0.5
		cy := (p0.Y + p1.Y) * 0.5
		w := math.Abs(dy)
		h := math.Abs(dx)
		el.Bounds = gfxgo.RectXYWH(cx-w*0.5, cy-h*0.5, w, h)
		el.Rotation = 90
		el.HasExplicitRotation = true
		el.FlipH = dy < 0
		el.HasExplicitFlipH = true
		el.FlipV = dx > 0
		el.HasExplicitFlipV = true
	} else {
		minX := math.Min(p0.X, p1.X)
		minY := math.Min(p0.Y, p1.Y)
		el.Bounds = gfxgo.RectXYWH(minX, minY, math.Abs(dx), math.Abs(dy))
		el.Rotation = 0
		el.HasExplicitRotation = true
		el.FlipH = dx < 0
		el.HasExplicitFlipH = true
		el.FlipV = dy < 0
		el.HasExplicitFlipV = true
	}
	if el.AdjustValues == nil {
		el.AdjustValues = make(map[string]float64)
	}
	switch preset {
	case "bentConnector3", "curvedConnector3":
		el.AdjustValues["adj1"] = 50000.0
	case "bentConnector4", "curvedConnector4":
		el.AdjustValues["adj1"] = 50000.0
		el.AdjustValues["adj2"] = 50000.0
	case "bentConnector5", "curvedConnector5":
		el.AdjustValues["adj1"] = 33333.0
		el.AdjustValues["adj2"] = 50000.0
		el.AdjustValues["adj3"] = 66667.0
	}
}

// pptxReplaceFontField 当字段字体名匹配oldFont时就地替换为newFont并递增计数
// 入参: field 字体名字段指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceFontField(field *string, oldFont, newFont string, count *int) {
	if field == nil || *field == "" {
		return
	}
	if strings.EqualFold(strings.TrimSpace(*field), oldFont) {
		*field = newFont
		*count++
	}
}

// pptxReplaceThemeObjectDefaultFonts 在单个ThemeObjectDefault的全部已解析子段与RawXML中同步替换匹配oldFont的字体名称
// 入参: od 主题对象默认样式指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceThemeObjectDefaultFonts(od *ThemeObjectDefault, oldFont, newFont string, count *int) {
	if od == nil {
		return
	}
	hasSub := len(od.ShapePropsXML) > 0 || len(od.BodyPropsXML) > 0 || len(od.ListStyleXML) > 0 || len(od.StyleRefXML) > 0
	if len(od.RawXML) > 0 && hasSub {
		orig := parseThemeObjectDefaultItem(od.RawXML)
		inSync := bytes.Equal(od.ShapePropsXML, orig.ShapePropsXML) &&
			bytes.Equal(od.BodyPropsXML, orig.BodyPropsXML) &&
			bytes.Equal(od.ListStyleXML, orig.ListStyleXML) &&
			bytes.Equal(od.StyleRefXML, orig.StyleRefXML)
		if inSync {
			rawCount := 0
			od.RawXML = pptxReplaceSmartArtXMLFonts(od.RawXML, oldFont, newFont, &rawCount)
			if rawCount > 0 {
				synced := parseThemeObjectDefaultItem(od.RawXML)
				od.ShapePropsXML = synced.ShapePropsXML
				od.BodyPropsXML = synced.BodyPropsXML
				od.ListStyleXML = synced.ListStyleXML
				od.StyleRefXML = synced.StyleRefXML
				*count += rawCount
			}
			return
		}
		subCount := 0
		if len(od.ShapePropsXML) > 0 {
			od.ShapePropsXML = pptxReplaceSmartArtXMLFonts(od.ShapePropsXML, oldFont, newFont, &subCount)
		}
		if len(od.BodyPropsXML) > 0 {
			od.BodyPropsXML = pptxReplaceSmartArtXMLFonts(od.BodyPropsXML, oldFont, newFont, &subCount)
		}
		if len(od.ListStyleXML) > 0 {
			od.ListStyleXML = pptxReplaceSmartArtXMLFonts(od.ListStyleXML, oldFont, newFont, &subCount)
		}
		if len(od.StyleRefXML) > 0 {
			od.StyleRefXML = pptxReplaceSmartArtXMLFonts(od.StyleRefXML, oldFont, newFont, &subCount)
		}
		rawDummy := 0
		od.RawXML = pptxReplaceSmartArtXMLFonts(od.RawXML, oldFont, newFont, &rawDummy)
		*count += subCount
		return
	}
	if len(od.RawXML) > 0 {
		od.RawXML = pptxReplaceSmartArtXMLFonts(od.RawXML, oldFont, newFont, count)
		return
	}
	if len(od.ShapePropsXML) > 0 {
		od.ShapePropsXML = pptxReplaceSmartArtXMLFonts(od.ShapePropsXML, oldFont, newFont, count)
	}
	if len(od.BodyPropsXML) > 0 {
		od.BodyPropsXML = pptxReplaceSmartArtXMLFonts(od.BodyPropsXML, oldFont, newFont, count)
	}
	if len(od.ListStyleXML) > 0 {
		od.ListStyleXML = pptxReplaceSmartArtXMLFonts(od.ListStyleXML, oldFont, newFont, count)
	}
	if len(od.StyleRefXML) > 0 {
		od.StyleRefXML = pptxReplaceSmartArtXMLFonts(od.StyleRefXML, oldFont, newFont, count)
	}
}

// pptxReplaceThemeFonts 在公开Theme中全量替换匹配oldFont的主副字体名称与对象默认样式字体
// 入参: th 公开主题指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceThemeFonts(th *Theme, oldFont, newFont string, count *int) {
	if th == nil {
		return
	}
	replaceSpec := func(sp *ThemeFontSpec) {
		pptxReplaceFontField(&sp.Latin, oldFont, newFont, count)
		pptxReplaceFontField(&sp.EastAsia, oldFont, newFont, count)
		pptxReplaceFontField(&sp.ComplexScript, oldFont, newFont, count)
		for k, v := range sp.Scripts {
			if strings.EqualFold(strings.TrimSpace(v), oldFont) {
				sp.Scripts[k] = newFont
				*count++
			}
		}
	}
	replaceSpec(&th.Fonts.Major)
	replaceSpec(&th.Fonts.Minor)
	if th.ObjectDefaults != nil {
		pptxReplaceThemeObjectDefaultFonts(th.ObjectDefaults.Shape, oldFont, newFont, count)
		pptxReplaceThemeObjectDefaultFonts(th.ObjectDefaults.Line, oldFont, newFont, count)
		pptxReplaceThemeObjectDefaultFonts(th.ObjectDefaults.Text, oldFont, newFont, count)
	}
}

// pptxReplaceTableStyleFonts 替换单个表格样式全部条件分区中的拉丁、东亚与复杂脚本字体名
// 入参: st 目标表格样式定义指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceTableStyleFonts(st *SlideTableStyleDef, oldFont, newFont string, count *int) {
	if st == nil {
		return
	}
	parts := []*SlideTableStylePartDef{
		st.WholeTable, st.FirstRow, st.LastRow, st.FirstCol, st.LastCol,
		st.Band1H, st.Band2H, st.Band1V, st.Band2V,
		st.NWCell, st.NECell, st.SWCell, st.SECell,
	}
	for _, pt := range parts {
		if pt == nil {
			continue
		}
		pptxReplaceFontField(&pt.FontLatin, oldFont, newFont, count)
		pptxReplaceFontField(&pt.FontEastAsia, oldFont, newFont, count)
		pptxReplaceFontField(&pt.FontCS, oldFont, newFont, count)
	}
}

// pptxReplaceTextStyleFonts 在SlideTextStyle默认及9级样式中替换匹配oldFont的字体名称
// 入参: ts 文本样式链指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceTextStyleFonts(ts *SlideTextStyle, oldFont, newFont string, count *int) {
	if ts == nil {
		return
	}
	replaceLvl := func(ls *SlideTextLevelStyle) {
		if ls == nil {
			return
		}
		pptxReplaceFontField(&ls.FontFamily, oldFont, newFont, count)
		pptxReplaceFontField(&ls.FontEastAsia, oldFont, newFont, count)
		pptxReplaceFontField(&ls.FontCS, oldFont, newFont, count)
		pptxReplaceFontField(&ls.BulletFont, oldFont, newFont, count)
	}
	replaceLvl(ts.Default)
	for i := range ts.Levels {
		replaceLvl(ts.Levels[i])
	}
}

// pptxRewriteOMMLTagFonts 在单个OMML公式字体标签(latin/ea/cs/rFonts)字节内精准重写匹配的字体属性值
// 入参: tag 单个XML标签完整字节切片, local 标签本地名, oldFont 原字体名, newFont 新字体名
// 返回: []byte 重写后的标签字节切片, int 实际替换次数
func pptxRewriteOMMLTagFonts(tag []byte, local, oldFont, newFont string) ([]byte, int) {
	isTargetAttr := func(attrLocal []byte) bool {
		if local == "rFonts" {
			return bytes.Equal(attrLocal, []byte("ascii")) ||
				bytes.Equal(attrLocal, []byte("hAnsi")) ||
				bytes.Equal(attrLocal, []byte("eastAsia")) ||
				bytes.Equal(attrLocal, []byte("cs"))
		}
		return bytes.Equal(attrLocal, []byte("typeface"))
	}
	isWS := func(b byte) bool {
		return b == ' ' || b == '\t' || b == '\r' || b == '\n'
	}
	i := 1
	n := len(tag)
	for i < n && !isWS(tag[i]) && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	var out []byte
	lastCopied := 0
	replaced := 0
	for i < n {
		for i < n && isWS(tag[i]) {
			i++
		}
		if i >= n || tag[i] == '/' || tag[i] == '>' {
			break
		}
		nameStart := i
		for i < n && !isWS(tag[i]) && tag[i] != '=' && tag[i] != '/' && tag[i] != '>' {
			i++
		}
		name := tag[nameStart:i]
		for i < n && isWS(tag[i]) {
			i++
		}
		if i >= n || tag[i] != '=' {
			continue
		}
		i++
		for i < n && isWS(tag[i]) {
			i++
		}
		if i >= n || (tag[i] != '"' && tag[i] != '\'') {
			break
		}
		quote := tag[i]
		quoteStart := i
		i++
		valStart := i
		for i < n && tag[i] != quote {
			i++
		}
		if i >= n {
			break
		}
		valEnd := i
		i++
		attrLocal := name
		if colon := bytes.IndexByte(attrLocal, ':'); colon >= 0 {
			attrLocal = attrLocal[colon+1:]
		}
		if isTargetAttr(attrLocal) && strings.EqualFold(strings.TrimSpace(decodeXMLText(tag[valStart:valEnd])), oldFont) {
			if replaced == 0 {
				out = make([]byte, 0, len(tag)+len(newFont))
			}
			out = append(out, tag[lastCopied:quoteStart]...)
			out = append(out, '"')
			out = appendXMLEscaped(out, newFont)
			out = append(out, '"')
			lastCopied = valEnd + 1
			replaced++
		}
	}
	if replaced == 0 {
		return tag, 0
	}
	out = append(out, tag[lastCopied:]...)
	return out, replaced
}

// pptxReplaceOMMLXMLFonts 使用XML扫描器在OMML公式XML中精准替换latin/ea/cs与rFonts字体属性
// 入参: raw 源OMML公式XML字节切片, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
// 返回: []byte 替换后的OMML公式XML字节切片
func pptxReplaceOMMLXMLFonts(raw []byte, oldFont, newFont string, count *int) []byte {
	if len(raw) == 0 {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	sc := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	changed := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.tagStart < lastPos || sc.pos <= sc.tagStart || sc.pos > len(raw) {
			continue
		}
		local := string(sc.local)
		if local != "latin" && local != "ea" && local != "cs" && local != "rFonts" {
			continue
		}
		hasMatch := false
		for _, attr := range sc.attrs {
			name := attr.name
			if colon := bytes.IndexByte(name, ':'); colon >= 0 {
				name = name[colon+1:]
			}
			okAttr := false
			if local == "rFonts" {
				okAttr = bytes.Equal(name, []byte("ascii")) ||
					bytes.Equal(name, []byte("hAnsi")) ||
					bytes.Equal(name, []byte("eastAsia")) ||
					bytes.Equal(name, []byte("cs"))
			} else {
				okAttr = bytes.Equal(name, []byte("typeface"))
			}
			if okAttr && strings.EqualFold(strings.TrimSpace(decodeXMLText(attr.value)), oldFont) {
				hasMatch = true
				break
			}
		}
		if !hasMatch {
			continue
		}
		rewritten, n := pptxRewriteOMMLTagFonts(raw[sc.tagStart:sc.pos], local, oldFont, newFont)
		if n == 0 {
			continue
		}
		if !changed {
			out = make([]byte, 0, len(raw)+32)
			changed = true
		}
		out = append(out, raw[lastPos:sc.tagStart]...)
		out = append(out, rewritten...)
		lastPos = sc.pos
		*count += n
	}
	if !changed {
		return raw
	}
	out = append(out, raw[lastPos:]...)
	return out
}

// pptxReplaceOMMLNodeFonts 递归替换OMML语法树节点中全部运行样式与控制样式的字体名称
// 入参: n 目标OMML节点指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceOMMLNodeFonts(n *ommlNode, oldFont, newFont string, count *int) {
	if n == nil {
		return
	}
	replaceRP := func(rp *ommlRunProps) {
		if rp == nil {
			return
		}
		hit := false
		if rp.FontFamily != "" && strings.EqualFold(strings.TrimSpace(rp.FontFamily), oldFont) {
			rp.FontFamily = newFont
			hit = true
		}
		if rp.RawFontFamily != "" && strings.EqualFold(strings.TrimSpace(rp.RawFontFamily), oldFont) {
			rp.RawFontFamily = newFont
			hit = true
		}
		if hit {
			*count++
		}
	}
	replaceRP(&n.RunProps)
	replaceRP(n.CtrlProps)
	for _, ch := range n.Children {
		pptxReplaceOMMLNodeFonts(ch, oldFont, newFont, count)
	}
	pptxReplaceOMMLNodeFonts(n.Num, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.Den, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.Deg, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.Base, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.Sub, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.Sup, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.Lim, oldFont, newFont, count)
	pptxReplaceOMMLNodeFonts(n.FuncName, oldFont, newFont, count)
}

// pptxReplaceMathFormulaFonts 在MathFormula的OMML原始XML与缓存语法树中同步替换指定字体名称
// 入参: mf 目标数学公式指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceMathFormulaFonts(mf *MathFormula, oldFont, newFont string, count *int) {
	if mf == nil {
		return
	}
	if len(mf.RawXML) > 0 {
		xmlCount := 0
		mf.RawXML = pptxReplaceOMMLXMLFonts(mf.RawXML, oldFont, newFont, &xmlCount)
		if xmlCount > 0 {
			*count += xmlCount
			mf.origRawXML = nil
			if mf.node != nil {
				dummy := 0
				pptxReplaceOMMLNodeFonts(mf.node, oldFont, newFont, &dummy)
				mf.parsedRaw = bytes.Clone(mf.RawXML)
			} else {
				mf.parsedRaw = nil
			}
			return
		}
		if mf.node != nil {
			nodeCount := 0
			pptxReplaceOMMLNodeFonts(mf.node, oldFont, newFont, &nodeCount)
			if nodeCount > 0 {
				*count += nodeCount
				mf.RawXML = marshalOMMLNode(mf.node)
				mf.parsedRaw = bytes.Clone(mf.RawXML)
				mf.origRawXML = nil
			}
		}
		return
	}
	if mf.node != nil {
		nodeCount := 0
		pptxReplaceOMMLNodeFonts(mf.node, oldFont, newFont, &nodeCount)
		if nodeCount > 0 {
			*count += nodeCount
			mf.RawXML = marshalOMMLNode(mf.node)
			mf.parsedRaw = bytes.Clone(mf.RawXML)
			mf.origRawXML = nil
		}
	}
}

// pptxReplaceParagraphsFonts 在富文本段落切片中替换段落项目符号、末尾、Run及OMML公式的全部字体名称
// 入参: paras 段落切片, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceParagraphsFonts(paras []SlideParagraph, oldFont, newFont string, count *int) {
	for pi := range paras {
		pptxReplaceFontField(&paras[pi].BulletFont, oldFont, newFont, count)
		pptxReplaceFontField(&paras[pi].EndParaFontFamily, oldFont, newFont, count)
		for ri := range paras[pi].Runs {
			rn := &paras[pi].Runs[ri]
			pptxReplaceFontField(&rn.FontFamily, oldFont, newFont, count)
			pptxReplaceFontField(&rn.FontEastAsia, oldFont, newFont, count)
			pptxReplaceFontField(&rn.FontCS, oldFont, newFont, count)
			pptxReplaceFontField(&rn.FontSymbol, oldFont, newFont, count)
			if rn.Math != nil {
				pptxReplaceMathFormulaFonts(rn.Math, oldFont, newFont, count)
			}
		}
	}
}

// pptxReplaceChartFonts 在Chart模型标题、图例与图例项、坐标轴、数据表、数据标签与单点标签、趋势线及附属XML中替换字体名
// 入参: ch 图表模型指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceChartFonts(ch *Chart, oldFont, newFont string, count *int) {
	if ch == nil {
		return
	}
	before := *count
	replaceStyle := func(st *ChartTextStyle) {
		if st == nil {
			return
		}
		pptxReplaceFontField(&st.FontFamily, oldFont, newFont, count)
	}
	replaceRich := func(runs []ChartRichRun) {
		for i := range runs {
			pptxReplaceFontField(&runs[i].FontFamily, oldFont, newFont, count)
		}
	}
	replaceDataLabels := func(dl *ChartDataLabels) {
		if dl == nil {
			return
		}
		replaceStyle(dl.TextStyle)
		for i := range dl.Points {
			replaceStyle(dl.Points[i].TextStyle)
			replaceRich(dl.Points[i].RichText)
		}
	}
	replaceAxis := func(ax *ChartAxis) {
		if ax == nil {
			return
		}
		replaceStyle(ax.TitleStyle)
		replaceStyle(ax.TextStyle)
		replaceRich(ax.TitleRichText)
	}
	replaceStyle(ch.TitleStyle)
	replaceRich(ch.TitleRichText)
	replaceStyle(ch.Legend.TextStyle)
	for i := range ch.Legend.Entries {
		replaceStyle(ch.Legend.Entries[i].TextStyle)
	}
	if ch.DataTable != nil {
		replaceStyle(ch.DataTable.TextStyle)
	}
	replaceDataLabels(ch.DataLabels)
	replaceAxis(&ch.CategoryAxis)
	replaceAxis(&ch.ValueAxis)
	replaceAxis(ch.SecondaryCategoryAxis)
	replaceAxis(ch.SecondaryValueAxis)
	replaceAxis(ch.DepthAxis)
	for si := range ch.Series {
		ser := &ch.Series[si]
		replaceDataLabels(ser.DataLabels)
		for ti := range ser.Trendlines {
			if ser.Trendlines[ti].Label != nil {
				pptxReplaceFontField(&ser.Trendlines[ti].Label.FontFamily, oldFont, newFont, count)
			}
		}
	}
	if len(ch.UserShapesXML) > 0 {
		ch.UserShapesXML = pptxReplaceSmartArtXMLFonts(ch.UserShapesXML, oldFont, newFont, count)
	}
	if len(ch.RawExtXML) > 0 {
		ch.RawExtXML = pptxReplaceSmartArtXMLFonts(ch.RawExtXML, oldFont, newFont, count)
	}
	if len(ch.RawXML) > 0 {
		if *count == before {
			ch.RawXML = pptxReplaceSmartArtXMLFonts(ch.RawXML, oldFont, newFont, count)
		} else {
			dummy := 0
			ch.RawXML = pptxReplaceSmartArtXMLFonts(ch.RawXML, oldFont, newFont, &dummy)
		}
	}
}

// pptxReplaceSmartArtXMLFonts 使用XML扫描器在SmartArt XML开始标签中精准替换typeface属性（不误伤文本、注释、CDATA与其他属性）
// 入参: raw 源XML字节切片, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
// 返回: []byte 替换后的XML字节切片
func pptxReplaceSmartArtXMLFonts(raw []byte, oldFont, newFont string, count *int) []byte {
	if len(raw) == 0 {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	sc := newXMLScanner(raw)
	var out []byte
	lastPos := 0
	changed := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.tagStart < lastPos || sc.pos <= sc.tagStart || sc.pos > len(raw) {
			continue
		}
		hasMatch := false
		for _, attr := range sc.attrs {
			name := attr.name
			if colon := bytes.IndexByte(name, ':'); colon >= 0 {
				name = name[colon+1:]
			}
			if bytes.Equal(name, []byte("typeface")) && strings.EqualFold(strings.TrimSpace(decodeXMLText(attr.value)), oldFont) {
				hasMatch = true
				break
			}
		}
		if !hasMatch {
			continue
		}
		rewritten, n := pptxRewriteSmartArtTagTypeface(raw[sc.tagStart:sc.pos], oldFont, newFont)
		if n == 0 {
			continue
		}
		if !changed {
			out = make([]byte, 0, len(raw)+32)
			changed = true
		}
		out = append(out, raw[lastPos:sc.tagStart]...)
		out = append(out, rewritten...)
		lastPos = sc.pos
		*count += n
	}
	if !changed {
		return raw
	}
	out = append(out, raw[lastPos:]...)
	return out
}

// pptxRewriteSmartArtTagTypeface 在单个XML开始或自闭合标签字节内精准重写匹配的typeface属性值
// 入参: tag 单个XML标签完整字节切片, oldFont 原字体名, newFont 新字体名
// 返回: []byte 重写后的标签字节切片, int 实际替换次数
func pptxRewriteSmartArtTagTypeface(tag []byte, oldFont, newFont string) ([]byte, int) {
	isWS := func(b byte) bool {
		return b == ' ' || b == '\t' || b == '\r' || b == '\n'
	}
	i := 1
	n := len(tag)
	for i < n && !isWS(tag[i]) && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	var out []byte
	lastCopied := 0
	replaced := 0
	for i < n {
		for i < n && isWS(tag[i]) {
			i++
		}
		if i >= n || tag[i] == '/' || tag[i] == '>' {
			break
		}
		nameStart := i
		for i < n && !isWS(tag[i]) && tag[i] != '=' && tag[i] != '/' && tag[i] != '>' {
			i++
		}
		name := tag[nameStart:i]
		for i < n && isWS(tag[i]) {
			i++
		}
		if i >= n || tag[i] != '=' {
			continue
		}
		i++
		for i < n && isWS(tag[i]) {
			i++
		}
		if i >= n || (tag[i] != '"' && tag[i] != '\'') {
			break
		}
		quote := tag[i]
		quoteStart := i
		i++
		valStart := i
		for i < n && tag[i] != quote {
			i++
		}
		if i >= n {
			break
		}
		valEnd := i
		i++
		local := name
		if colon := bytes.IndexByte(local, ':'); colon >= 0 {
			local = local[colon+1:]
		}
		if bytes.Equal(local, []byte("typeface")) && strings.EqualFold(strings.TrimSpace(decodeXMLText(tag[valStart:valEnd])), oldFont) {
			if replaced == 0 {
				out = make([]byte, 0, len(tag)+len(newFont))
			}
			out = append(out, tag[lastCopied:quoteStart]...)
			out = append(out, '"')
			out = appendXMLEscaped(out, newFont)
			out = append(out, '"')
			lastCopied = valEnd + 1
			replaced++
		}
	}
	if replaced == 0 {
		return tag, 0
	}
	out = append(out, tag[lastCopied:]...)
	return out, replaced
}

// pptxReplaceElementFonts 递归替换单个SlideElement及其表格、图表、SmartArt与组合子元素中的字体名称
// 入参: el 目标元素指针, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceElementFonts(el *SlideElement, oldFont, newFont string, count *int) {
	if el == nil {
		return
	}
	pptxReplaceTextStyleFonts(el.ListStyle, oldFont, newFont, count)
	pptxReplaceParagraphsFonts(el.Paragraphs, oldFont, newFont, count)
	if el.Table != nil {
		pptxReplaceTableStyleFonts(el.Table.InlineStyle, oldFont, newFont, count)
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				pptxReplaceParagraphsFonts(el.Table.Rows[r][c].Paragraphs, oldFont, newFont, count)
			}
		}
	}
	if el.Chart != nil {
		pptxReplaceChartFonts(el.Chart, oldFont, newFont, count)
	}
	if el.SmartArt != nil {
		el.SmartArt.DataXML = pptxReplaceSmartArtXMLFonts(el.SmartArt.DataXML, oldFont, newFont, count)
		el.SmartArt.DrawingXML = pptxReplaceSmartArtXMLFonts(el.SmartArt.DrawingXML, oldFont, newFont, count)
	}
	for i := range el.Children {
		pptxReplaceElementFonts(&el.Children[i], oldFont, newFont, count)
	}
}

// pptxReplaceCommentsFonts 递归替换批注及嵌套回复富文本段落中的字体名称
// 入参: cmts 批注切片, oldFont 原字体名, newFont 新字体名, count 命中计数器指针
func pptxReplaceCommentsFonts(cmts []SlideComment, oldFont, newFont string, count *int) {
	for i := range cmts {
		pptxReplaceParagraphsFonts(cmts[i].Paragraphs, oldFont, newFont, count)
		if len(cmts[i].Replies) > 0 {
			pptxReplaceCommentsFonts(cmts[i].Replies, oldFont, newFont, count)
		}
	}
}

// pptxReapplyElementThemeRecursive 递归对元素及其组合子元素按新主题与颜色映射重新求值StyleRef与表样式
// 入参: el 目标元素指针, theme 新公开主题, clrMap 颜色映射表, customStyles 文档自定义表样式切片
func pptxReapplyElementThemeRecursive(el *SlideElement, theme *Theme, clrMap map[string]string, customStyles []SlideTableStyleDef) {
	if el == nil || theme == nil {
		return
	}
	el.ReapplyThemeStyle(theme, clrMap)
	if el.Table != nil && (el.Table.StyleID != "" || el.Table.InlineStyle != nil) {
		_ = el.Table.ApplyStyle(el.Table.StyleID, SlideTableStyleOptions{
			Theme:        theme,
			ColorMap:     clrMap,
			CustomStyles: customStyles,
		})
	}
	for i := range el.Children {
		pptxReapplyElementThemeRecursive(&el.Children[i], theme, clrMap, customStyles)
	}
}

// pptxFindCommentByID 在批注及嵌套回复树中按ID查找匹配批注指针
// 入参: cmts 批注切片, id 目标批注ID
// 返回: *SlideComment 命中的批注指针，未找到返回nil
func pptxFindCommentByID(cmts []SlideComment, id string) *SlideComment {
	for i := range cmts {
		if cmts[i].ID == id {
			return &cmts[i]
		}
		if found := pptxFindCommentByID(cmts[i].Replies, id); found != nil {
			return found
		}
	}
	return nil
}

// pptxSyncSlidesOrderWithSections 按当前分节排列同步重排Presentation.Slides并刷新全部节、自定义放映与内部跳转索引
// 入参: p 目标演示文稿指针
func pptxSyncSlidesOrderWithSections(p *Presentation) {
	if p == nil || len(p.Slides) <= 1 || len(p.Sections) == 0 {
		return
	}
	n := len(p.Slides)
	inSection := make([]bool, n)
	for i := range p.Sections {
		dedup := p.Sections[i].SlideIndices[:0]
		for _, idx := range p.Sections[i].SlideIndices {
			if idx < 0 || idx >= n || inSection[idx] {
				continue
			}
			inSection[idx] = true
			dedup = append(dedup, idx)
		}
		p.Sections[i].SlideIndices = dedup
	}
	order := make([]int, 0, n)
	for i := 0; i < n; i++ {
		if !inSection[i] {
			order = append(order, i)
		}
	}
	for _, sec := range p.Sections {
		order = append(order, sec.SlideIndices...)
	}
	if len(order) != n {
		return
	}
	changed := false
	for i, src := range order {
		if src != i {
			changed = true
			break
		}
	}
	if changed {
		_ = p.ReorderSlides(order)
	}
}

// InsertText 按Unicode字符偏移位置向SlideRun文本中插入新内容
// 入参: runeOffset 目标0基字符偏移, text 待插入文本
// 返回: error 接收者为空错误
func (r *SlideRun) InsertText(runeOffset int, text string) error {
	if r == nil {
		return ErrNilArgument
	}
	r.Text = pptxInsertStringAtRune(r.Text, runeOffset, text)
	return nil
}

// DeleteTextRange 按Unicode字符起点与长度删除SlideRun中的指定文本片段
// 入参: startRune 起始0基字符偏移, length 删除字符数
// 返回: error 接收者为空错误
func (r *SlideRun) DeleteTextRange(startRune, length int) error {
	if r == nil {
		return ErrNilArgument
	}
	r.Text = pptxDeleteStringRangeRunes(r.Text, startRune, length)
	return nil
}

// SetFont 对SlideRun应用细粒度字体、字号、粗斜体、下划线、删除线、颜色、字距与高亮样式
// 入参: style 字符样式配置
// 返回: *SlideRun 当前SlideRun指针
func (r *SlideRun) SetFont(style SlideFontStyle) *SlideRun {
	pptxApplyFontStyleToRun(r, style)
	return r
}

// ClearFormatting 清除SlideRun的全部直接字符格式覆写并保留原始文本、超链接与公式语义
// 返回: *SlideRun 当前SlideRun指针
func (r *SlideRun) ClearFormatting() *SlideRun {
	if r == nil {
		return nil
	}
	r.FontFamily = ""
	r.FontEastAsia = ""
	r.FontCS = ""
	r.FontSymbol = ""
	r.FontSize = 0
	r.Bold = false
	r.ExplicitBold = false
	r.Italic = false
	r.ExplicitItalic = false
	r.Underline = false
	r.UnderlineStyle = ""
	r.UnderlineColor = nil
	r.hasExplicitUnderline = false
	r.Strikeout = false
	r.DoubleStrike = false
	r.hasExplicitStrike = false
	r.hasExplicitDoubleStrike = false
	r.Baseline = 0
	r.CharSpacing = 0
	r.Kern = 0
	r.hasExplicitKrn = false
	r.Cap = ""
	r.Color = gfxgo.Color{}
	r.Fill = nil
	r.NoFill = false
	r.Stroke = nil
	r.Highlight = nil
	r.Effects = nil
	r.OpenType = nil
	return r
}

// AddRun 向段落末尾追加一个新的SlideRun（自动继承前一个Run的字体样式）并返回稳定指针
// 入参: text 新文本片段内容
// 返回: *SlideRun 新增SlideRun指针
func (p *SlideParagraph) AddRun(text string) *SlideRun {
	if p == nil {
		return nil
	}
	var rn SlideRun
	if len(p.Runs) > 0 {
		last := p.Runs[len(p.Runs)-1]
		rn = last
		rn.Math = nil
		rn.FieldType = ""
		rn.FieldID = ""
		rn.UnderlineColor = cloneColorPtr(last.UnderlineColor)
		rn.UnderlineStroke = cloneSceneStrokePtr(last.UnderlineStroke)
		rn.UnderlineFill = cloneScenePaintPtr(last.UnderlineFill)
		rn.RTL = pptxCloneBoolPtr(last.RTL)
		rn.Fill = cloneScenePaintPtr(last.Fill)
		rn.Stroke = cloneSceneStrokePtr(last.Stroke)
		rn.Highlight = cloneColorPtr(last.Highlight)
		rn.Effects = cloneSceneEffectsPtr(last.Effects)
		rn.OpenType = cloneOpenTypeFeaturesPtr(last.OpenType)
		rn.Action = pptxCloneActionPtr(last.Action)
		rn.HoverAction = pptxCloneActionPtr(last.HoverAction)
	}
	rn.Text = text
	p.Runs = append(p.Runs, rn)
	return &p.Runs[len(p.Runs)-1]
}

// InsertText 按Unicode字符偏移在段落的跨Run文本流中精准插入文本并保留目标位置Run的样式
// 入参: runeOffset 段落内0基字符偏移量, text 待插入文本
// 返回: error 接收者为空错误
func (p *SlideParagraph) InsertText(runeOffset int, text string) error {
	if p == nil {
		return ErrNilArgument
	}
	if text == "" {
		return nil
	}
	if len(p.Runs) == 0 {
		p.Runs = []SlideRun{{Text: text}}
		return nil
	}
	if runeOffset <= 0 {
		p.Runs[0].Text = text + p.Runs[0].Text
		return nil
	}
	rem := runeOffset
	for i := range p.Runs {
		cnt := utf8.RuneCountInString(p.Runs[i].Text)
		if rem <= cnt {
			p.Runs[i].Text = pptxInsertStringAtRune(p.Runs[i].Text, rem, text)
			return nil
		}
		rem -= cnt
	}
	last := &p.Runs[len(p.Runs)-1]
	last.Text += text
	return nil
}

// DeleteTextRange 按Unicode字符起止范围跨Run删除段落内指定文本区间并清理空Run
// 入参: startRune 起始0基字符偏移, length 删除字符数
// 返回: error 接收者为空错误
func (p *SlideParagraph) DeleteTextRange(startRune, length int) error {
	if p == nil {
		return ErrNilArgument
	}
	if length <= 0 || len(p.Runs) == 0 {
		return nil
	}
	if startRune < 0 {
		length += startRune
		startRune = 0
	}
	if length <= 0 {
		return nil
	}
	delStart := startRune
	delEnd := startRune + length
	cursor := 0
	kept := make([]SlideRun, 0, len(p.Runs))
	for _, rn := range p.Runs {
		cnt := utf8.RuneCountInString(rn.Text)
		rStart := cursor
		rEnd := cursor + cnt
		cursor = rEnd
		if rEnd <= delStart || rStart >= delEnd {
			kept = append(kept, rn)
			continue
		}
		localStart := max(delStart-rStart, 0)
		localEnd := min(delEnd-rStart, cnt)
		rn.Text = pptxDeleteStringRangeRunes(rn.Text, localStart, localEnd-localStart)
		if rn.Text != "" || rn.Math != nil || rn.FieldType != "" {
			kept = append(kept, rn)
		}
	}
	p.Runs = kept
	return nil
}

// SetFont 对段落内全部SlideRun批量应用字体样式配置
// 入参: style 字符样式配置
// 返回: *SlideParagraph 当前段落指针
func (p *SlideParagraph) SetFont(style SlideFontStyle) *SlideParagraph {
	if p == nil {
		return nil
	}
	if style.Family != "" && len(p.Runs) == 0 {
		p.EndParaFontFamily = style.Family
	}
	if style.Size > 0 && len(p.Runs) == 0 {
		p.EndParaFontSize = style.Size
	}
	for i := range p.Runs {
		pptxApplyFontStyleToRun(&p.Runs[i], style)
	}
	return p
}

// SetBullet 为段落配置字符项目符号、自动编号、图片项目符号或显式隐藏项目符号
// 入参: style 项目符号样式配置
// 返回: *SlideParagraph 当前段落指针
func (p *SlideParagraph) SetBullet(style SlideBulletStyle) *SlideParagraph {
	if p == nil {
		return nil
	}
	if style.None {
		p.BulletNone = true
		p.Bullet = ""
		p.BulletAutoType = ""
		p.BulletStartAt = 0
		p.BulletImage = nil
		p.BulletImageFormat = ""
		return p
	}
	p.BulletNone = false
	if style.AutoType != "" {
		p.BulletAutoType = style.AutoType
		p.BulletStartAt = style.StartAt
		if p.BulletStartAt <= 0 {
			p.BulletStartAt = 1
		}
		p.Bullet = ""
		p.BulletImage = nil
		p.BulletImageFormat = ""
	} else if len(style.Image) > 0 {
		p.BulletImage = bytes.Clone(style.Image)
		p.BulletImageFormat = style.ImageFormat
		p.Bullet = ""
		p.BulletAutoType = ""
		p.BulletStartAt = 0
	} else if style.Char != "" {
		p.Bullet = style.Char
		p.BulletAutoType = ""
		p.BulletStartAt = 0
		p.BulletImage = nil
		p.BulletImageFormat = ""
	}
	if style.Font != "" {
		p.BulletFont = style.Font
	}
	if style.Color != nil {
		p.BulletColor = cloneColorPtr(style.Color)
	}
	if style.Bold != nil {
		p.BulletBold = pptxCloneBoolPtr(style.Bold)
	}
	if style.Italic != nil {
		p.BulletItalic = pptxCloneBoolPtr(style.Italic)
	}
	if style.SizePct > 0 {
		p.BulletSizePct = style.SizePct
		p.BulletSizePt = 0
	}
	if style.SizePt > 0 {
		p.BulletSizePt = style.SizePt
		p.BulletSizePct = 0
	}
	return p
}

// SetSpacing 为段落配置段前段后间距、倍数或磅值行距与左右首行缩进
// 入参: style 段落间距与缩进配置
// 返回: *SlideParagraph 当前段落指针
func (p *SlideParagraph) SetSpacing(style SlideSpacingStyle) *SlideParagraph {
	if p == nil {
		return nil
	}
	if style.SpaceBefore != nil && pptxIsFinite(*style.SpaceBefore) {
		p.SpaceBefore = *style.SpaceBefore
		p.SpaceBeforePct = 0
		p.spaceBeforeSnap = 0
	}
	if style.SpaceBeforePct != nil && pptxIsFinite(*style.SpaceBeforePct) {
		p.SpaceBeforePct = *style.SpaceBeforePct
		p.SpaceBefore = 0
		p.spaceBeforeSnap = 0
	}
	if style.SpaceAfter != nil && pptxIsFinite(*style.SpaceAfter) {
		p.SpaceAfter = *style.SpaceAfter
		p.SpaceAfterPct = 0
		p.spaceAfterSnap = 0
	}
	if style.SpaceAfterPct != nil && pptxIsFinite(*style.SpaceAfterPct) {
		p.SpaceAfterPct = *style.SpaceAfterPct
		p.SpaceAfter = 0
		p.spaceAfterSnap = 0
	}
	if style.LineSpacing != nil && pptxIsFinite(*style.LineSpacing) {
		p.LineSpacing = *style.LineSpacing
		p.LineSpacingPt = 0
	}
	if style.LineSpacingPt != nil && pptxIsFinite(*style.LineSpacingPt) {
		p.LineSpacingPt = *style.LineSpacingPt
		p.LineSpacing = 0
	}
	if style.IndentLeft != nil && pptxIsFinite(*style.IndentLeft) {
		p.IndentLeft = *style.IndentLeft
	}
	if style.IndentRight != nil && pptxIsFinite(*style.IndentRight) {
		p.IndentRight = *style.IndentRight
	}
	if style.FirstLine != nil && pptxIsFinite(*style.FirstLine) {
		p.FirstLine = *style.FirstLine
	}
	return p
}

// ClearFormatting 清除段落自身直接格式与项目符号配置并递归清除全部Run的直接字符格式
// 返回: *SlideParagraph 当前段落指针
func (p *SlideParagraph) ClearFormatting() *SlideParagraph {
	if p == nil {
		return nil
	}
	p.Align = ""
	p.FontAlign = ""
	p.SpaceBefore = 0
	p.SpaceBeforePct = 0
	p.SpaceAfter = 0
	p.SpaceAfterPct = 0
	p.spaceBeforeSnap = 0
	p.spaceAfterSnap = 0
	p.LineSpacing = 0
	p.LineSpacingPt = 0
	p.IndentLeft = 0
	p.IndentRight = 0
	p.FirstLine = 0
	p.TabStops = nil
	p.Bullet = ""
	p.BulletAutoType = ""
	p.BulletStartAt = 0
	p.BulletFont = ""
	p.BulletColor = nil
	p.BulletBold = nil
	p.BulletItalic = nil
	p.BulletSizePct = 0
	p.BulletSizePt = 0
	p.BulletImage = nil
	p.BulletImageFormat = ""
	p.BulletNone = false
	p.EndParaFontSize = 0
	p.EndParaFontFamily = ""
	for i := range p.Runs {
		p.Runs[i].ClearFormatting()
	}
	return p
}

// AddParagraph 向形状或文本框末尾追加一个新段落并返回稳定指针
// 入参: text 段落初始纯文本
// 返回: *SlideParagraph 新增段落指针
func (el *SlideElement) AddParagraph(text string) *SlideParagraph {
	if el == nil {
		return nil
	}
	p := SlideParagraph{}
	if len(el.Paragraphs) > 0 {
		prev := el.Paragraphs[len(el.Paragraphs)-1]
		p.Align = prev.Align
		p.Level = prev.Level
		if len(prev.Runs) > 0 {
			last := prev.Runs[len(prev.Runs)-1]
			tmpl := last
			tmpl.Text = text
			tmpl.Math = nil
			tmpl.FieldType = ""
			tmpl.FieldID = ""
			tmpl.UnderlineColor = cloneColorPtr(last.UnderlineColor)
			tmpl.UnderlineStroke = cloneSceneStrokePtr(last.UnderlineStroke)
			tmpl.UnderlineFill = cloneScenePaintPtr(last.UnderlineFill)
			tmpl.RTL = pptxCloneBoolPtr(last.RTL)
			tmpl.Fill = cloneScenePaintPtr(last.Fill)
			tmpl.Stroke = cloneSceneStrokePtr(last.Stroke)
			tmpl.Highlight = cloneColorPtr(last.Highlight)
			tmpl.Effects = cloneSceneEffectsPtr(last.Effects)
			tmpl.OpenType = cloneOpenTypeFeaturesPtr(last.OpenType)
			tmpl.Action = pptxCloneActionPtr(last.Action)
			tmpl.HoverAction = pptxCloneActionPtr(last.HoverAction)
			p.Runs = []SlideRun{tmpl}
		} else if text != "" {
			p.Runs = []SlideRun{{Text: text}}
		}
	} else if text != "" {
		p.Runs = []SlideRun{{Text: text}}
	}
	el.Paragraphs = append(el.Paragraphs, p)
	return &el.Paragraphs[len(el.Paragraphs)-1]
}

// InsertParagraph 在形状或文本框指定0基索引处插入一个新段落并返回稳定指针
// 入参: idx 插入目标0基段落索引, text 新段落纯文本
// 返回: *SlideParagraph 新增段落指针, error 参数或索引越界错误
func (el *SlideElement) InsertParagraph(idx int, text string) (*SlideParagraph, error) {
	if el == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx > len(el.Paragraphs) {
		return nil, fmt.Errorf("%w: paragraph insert index %d out of [0,%d]", ErrOutOfRange, idx, len(el.Paragraphs))
	}
	p := SlideParagraph{}
	if text != "" {
		p.Runs = []SlideRun{{Text: text}}
	}
	el.Paragraphs = append(el.Paragraphs, SlideParagraph{})
	copy(el.Paragraphs[idx+1:], el.Paragraphs[idx:])
	el.Paragraphs[idx] = p
	return &el.Paragraphs[idx], nil
}

// DeleteParagraph 删除形状或文本框中指定0基索引处的段落
// 入参: idx 待删除段落0基索引
// 返回: error 参数或索引越界错误
func (el *SlideElement) DeleteParagraph(idx int) error {
	if el == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(el.Paragraphs) {
		return fmt.Errorf("%w: paragraph index %d out of [0,%d)", ErrOutOfRange, idx, len(el.Paragraphs))
	}
	copy(el.Paragraphs[idx:], el.Paragraphs[idx+1:])
	el.Paragraphs = el.Paragraphs[:len(el.Paragraphs)-1]
	return nil
}

// SetFont 对元素内全部段落的文本片段批量应用字体样式
// 入参: style 字符样式配置
// 返回: *SlideElement 当前元素指针
func (el *SlideElement) SetFont(style SlideFontStyle) *SlideElement {
	if el == nil {
		return nil
	}
	for i := range el.Paragraphs {
		el.Paragraphs[i].SetFont(style)
	}
	return el
}

// SetBullet 对元素内全部段落批量应用项目符号或自动编号配置
// 入参: style 项目符号样式配置
// 返回: *SlideElement 当前元素指针
func (el *SlideElement) SetBullet(style SlideBulletStyle) *SlideElement {
	if el == nil {
		return nil
	}
	for i := range el.Paragraphs {
		el.Paragraphs[i].SetBullet(style)
	}
	return el
}

// SetSpacing 对元素内全部段落批量应用行距、段距与缩进配置
// 入参: style 段落间距与缩进配置
// 返回: *SlideElement 当前元素指针
func (el *SlideElement) SetSpacing(style SlideSpacingStyle) *SlideElement {
	if el == nil {
		return nil
	}
	for i := range el.Paragraphs {
		el.Paragraphs[i].SetSpacing(style)
	}
	return el
}

// ClearFormatting 清除元素内全部段落和Run的直接格式并复位自动缩放参数
// 返回: *SlideElement 当前元素指针
func (el *SlideElement) ClearFormatting() *SlideElement {
	if el == nil {
		return nil
	}
	for i := range el.Paragraphs {
		el.Paragraphs[i].ClearFormatting()
	}
	el.TextFontScale = 1.0
	el.TextLineSpacingReduction = 0
	return el
}

// RecalculateAutoFit 按指定字体配置重算当前文本框normAutofit字号缩放与行距缩减比例并写回TextFontScale与TextLineSpacingReduction
// 入参: fonts 可选字体配置指针（为nil时采用默认字体目录）
// 返回: float64 新的字号缩放比(0,1], float64 新的行距缩减比[0,0.2]
func (el *SlideElement) RecalculateAutoFit(fonts *FontOptions) (float64, float64) {
	if el == nil {
		return 1.0, 0.0
	}
	var cat *fontCatalog
	if fonts != nil {
		cat = newFontCatalogWithOptions(*fonts, nil)
	} else {
		cat = getDefaultSceneFonts()
	}
	scale, red := pptxRecalculateElementAutoFit(el, cat)
	el.TextAutoFit = "norm"
	el.TextFontScale = scale
	el.TextLineSpacingReduction = red
	el.hasXMLAutofitScale = true
	return scale, red
}

// ScaleGroup 按给定水平与垂直比例缩放组合形状并递归同步更新全部子元素坐标与尺寸
// 入参: scaleX 水平缩放倍率（须大于0）, scaleY 垂直缩放倍率（须大于0）
// 返回: error 参数非法或非组合元素错误
func (el *SlideElement) ScaleGroup(scaleX, scaleY float64) error {
	if el == nil {
		return ErrNilArgument
	}
	if el.Kind != "group" {
		return fmt.Errorf("%w: element is not a group", ErrInvalidReference)
	}
	if !pptxIsFinite(scaleX) || !pptxIsFinite(scaleY) || scaleX <= 0 || scaleY <= 0 {
		return fmt.Errorf("%w: invalid group scale (%v,%v)", ErrInvalidArgument, scaleX, scaleY)
	}
	var flattenTree func(grp *SlideElement)
	flattenTree = func(grp *SlideElement) {
		pptxFlattenGroupChildren(grp)
		for i := range grp.Children {
			if grp.Children[i].Kind == "group" {
				flattenTree(&grp.Children[i])
			}
		}
	}
	flattenTree(el)
	origin := el.Bounds.Min
	var applyScale func(node *SlideElement)
	applyScale = func(node *SlideElement) {
		if node.Kind == "group" {
			nx := origin.X + (node.Bounds.Min.X-origin.X)*scaleX
			ny := origin.Y + (node.Bounds.Min.Y-origin.Y)*scaleY
			nw := node.Bounds.Width() * scaleX
			nh := node.Bounds.Height() * scaleY
			node.Bounds = gfxgo.RectXYWH(nx, ny, nw, nh)
			for i := range node.Children {
				applyScale(&node.Children[i])
			}
			cb := node.Bounds
			node.GroupChildBounds = &cb
			return
		}
		cx := (node.Bounds.Min.X + node.Bounds.Max.X) * 0.5
		cy := (node.Bounds.Min.Y + node.Bounds.Max.Y) * 0.5
		ncx := origin.X + (cx-origin.X)*scaleX
		ncy := origin.Y + (cy-origin.Y)*scaleY
		nw := node.Bounds.Width() * scaleX
		nh := node.Bounds.Height() * scaleY
		if math.Abs(node.Rotation) > 1e-6 && math.Abs(scaleX-scaleY) > 1e-6 {
			rad := node.Rotation * math.Pi / 180.0
			cosR := math.Cos(rad)
			sinR := math.Sin(rad)
			kx := math.Hypot(scaleX*cosR, scaleY*sinR)
			ky := math.Hypot(scaleX*sinR, scaleY*cosR)
			nw = node.Bounds.Width() * kx
			nh = node.Bounds.Height() * ky
			node.Rotation = mod360(math.Atan2(scaleY*sinR, scaleX*cosR) * 180.0 / math.Pi)
			node.HasExplicitRotation = true
		}
		node.Bounds = gfxgo.RectXYWH(ncx-nw*0.5, ncy-nh*0.5, nw, nh)
	}
	applyScale(el)
	return nil
}

// RotateGroup 绕组合中心点旋转组合形状指定角度（度）并递归同步更新全部子元素中心坐标与旋转角
// 入参: deltaDeg 顺时针旋转增量角度(度)
// 返回: error 参数非法或非组合元素错误
func (el *SlideElement) RotateGroup(deltaDeg float64) error {
	if el == nil {
		return ErrNilArgument
	}
	if el.Kind != "group" {
		return fmt.Errorf("%w: element is not a group", ErrInvalidReference)
	}
	if !pptxIsFinite(deltaDeg) {
		return fmt.Errorf("%w: invalid group rotation %v", ErrInvalidArgument, deltaDeg)
	}
	pptxFlattenGroupChildren(el)
	gcx := (el.Bounds.Min.X + el.Bounds.Max.X) * 0.5
	gcy := (el.Bounds.Min.Y + el.Bounds.Max.Y) * 0.5
	rad := deltaDeg * math.Pi / 180.0
	cosR, sinR := math.Cos(rad), math.Sin(rad)
	var rotChildren func(list []SlideElement)
	rotChildren = func(list []SlideElement) {
		for i := range list {
			ch := &list[i]
			if ch.Kind == "group" {
				pptxFlattenGroupChildren(ch)
			}
			cx := (ch.Bounds.Min.X + ch.Bounds.Max.X) * 0.5
			cy := (ch.Bounds.Min.Y + ch.Bounds.Max.Y) * 0.5
			dx, dy := cx-gcx, cy-gcy
			ncx := gcx + dx*cosR - dy*sinR
			ncy := gcy + dx*sinR + dy*cosR
			w, h := ch.Bounds.Width(), ch.Bounds.Height()
			ch.Bounds = gfxgo.RectXYWH(ncx-w*0.5, ncy-h*0.5, w, h)
			if ch.Kind == "group" {
				rotChildren(ch.Children)
				if nb := pptxGroupChildrenBounds(ch.Children, ch.Bounds); !nb.Empty() {
					ch.Bounds = nb
				}
				cc := ch.Bounds
				ch.GroupChildBounds = &cc
			} else {
				ch.Rotation = mod360(ch.Rotation + deltaDeg)
				ch.HasExplicitRotation = true
			}
		}
	}
	rotChildren(el.Children)
	if nb := pptxGroupChildrenBounds(el.Children, el.Bounds); !nb.Empty() {
		el.Bounds = nb
	}
	cb := el.Bounds
	el.GroupChildBounds = &cb
	return nil
}

// FlipGroup 按水平或垂直轴镜像翻转组合形状并递归同步更新全部子元素位置、翻转标志与旋转角符号
// 入参: horizontal 是否水平翻转, vertical 是否垂直翻转
// 返回: error 参数非法或非组合元素错误
func (el *SlideElement) FlipGroup(horizontal, vertical bool) error {
	if el == nil {
		return ErrNilArgument
	}
	if el.Kind != "group" {
		return fmt.Errorf("%w: element is not a group", ErrInvalidReference)
	}
	if !horizontal && !vertical {
		return nil
	}
	pptxFlattenGroupChildren(el)
	gcx := (el.Bounds.Min.X + el.Bounds.Max.X) * 0.5
	gcy := (el.Bounds.Min.Y + el.Bounds.Max.Y) * 0.5
	invertRot := horizontal != vertical
	var flipChildren func(list []SlideElement)
	flipChildren = func(list []SlideElement) {
		for i := range list {
			ch := &list[i]
			if ch.Kind == "group" {
				pptxFlattenGroupChildren(ch)
			}
			cx := (ch.Bounds.Min.X + ch.Bounds.Max.X) * 0.5
			cy := (ch.Bounds.Min.Y + ch.Bounds.Max.Y) * 0.5
			if horizontal {
				cx = 2*gcx - cx
			}
			if vertical {
				cy = 2*gcy - cy
			}
			w, h := ch.Bounds.Width(), ch.Bounds.Height()
			ch.Bounds = gfxgo.RectXYWH(cx-w*0.5, cy-h*0.5, w, h)
			if ch.Kind == "group" {
				flipChildren(ch.Children)
				if nb := pptxGroupChildrenBounds(ch.Children, ch.Bounds); !nb.Empty() {
					ch.Bounds = nb
				}
				cc := ch.Bounds
				ch.GroupChildBounds = &cc
			} else {
				if horizontal {
					ch.FlipH = !ch.FlipH
					ch.HasExplicitFlipH = true
				}
				if vertical {
					ch.FlipV = !ch.FlipV
					ch.HasExplicitFlipV = true
				}
				if invertRot && math.Abs(ch.Rotation) > 1e-6 {
					ch.Rotation = mod360(-ch.Rotation)
					ch.HasExplicitRotation = true
				}
			}
		}
	}
	flipChildren(el.Children)
	if nb := pptxGroupChildrenBounds(el.Children, el.Bounds); !nb.Empty() {
		el.Bounds = nb
	}
	cb := el.Bounds
	el.GroupChildBounds = &cb
	return nil
}

// ApplyLayout 将幻灯片切换至目标SlideLayout并按占位符类型与索引智能重映射保留已有内容与全部自定义形状
// 入参: layout 目标幻灯片版式指针
// 返回: error 参数为空错误
func (s *Slide) ApplyLayout(layout *SlideLayout) error {
	if s == nil || layout == nil {
		return ErrNilArgument
	}
	s.layoutRef = layout
	s.LayoutName = layout.Name
	s.layoutPath = layout.partPath
	usedLayoutPH := make(map[int]bool, len(layout.Placeholders))
	mappedByLayoutIdx := make(map[int]*SlideElement, len(layout.Placeholders))
	var customElems []*SlideElement
	var orphanContent []*SlideElement
	for _, el := range s.Elements {
		if el == nil {
			continue
		}
		isPH := el.Placeholder != "" || el.PlaceholderIndex != ""
		if !isPH {
			customElems = append(customElems, el)
			continue
		}
		matchIdx := pptxMatchLayoutPlaceholder(el, layout.Placeholders, usedLayoutPH)
		if matchIdx >= 0 {
			usedLayoutPH[matchIdx] = true
			tpl := layout.Placeholders[matchIdx]
			el.Placeholder = tpl.Placeholder
			el.PlaceholderIndex = tpl.PlaceholderIndex
			if !tpl.Bounds.Empty() {
				el.Bounds = tpl.Bounds
			}
			el.Rotation = tpl.Rotation
			el.HasExplicitRotation = tpl.HasExplicitRotation || math.Abs(tpl.Rotation) > 1e-6
			el.FlipH = tpl.FlipH
			el.HasExplicitFlipH = tpl.HasExplicitFlipH || tpl.FlipH
			el.FlipV = tpl.FlipV
			el.HasExplicitFlipV = tpl.HasExplicitFlipV || tpl.FlipV
			if tpl.ListStyle != nil {
				el.ListStyle = pptxCloneTextStylePtr(tpl.ListStyle)
			}
			if tpl.TextVerticalAlign != "" {
				el.TextVerticalAlign = tpl.TextVerticalAlign
			}
			if tpl.HasExplicitTextPadding {
				el.TextPadding = tpl.TextPadding
				el.HasExplicitTextPadding = true
			}
			if tpl.TextAutoFit != "" {
				el.TextAutoFit = tpl.TextAutoFit
			}
			mappedByLayoutIdx[matchIdx] = el
		} else if pptxElementHasContent(el) {
			el.Placeholder = ""
			el.PlaceholderIndex = ""
			orphanContent = append(orphanContent, el)
		}
	}
	usedIDs := make(map[uint32]bool, len(s.Elements)+len(layout.Placeholders))
	var markUsed func(el *SlideElement)
	markUsed = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID >= 2 {
			usedIDs[el.ShapeID] = true
		}
		for i := range el.Children {
			markUsed(&el.Children[i])
		}
	}
	for _, el := range mappedByLayoutIdx {
		markUsed(el)
	}
	for _, el := range orphanContent {
		markUsed(el)
	}
	for _, el := range customElems {
		markUsed(el)
	}
	nextID := uint32(2)
	allocID := func() uint32 {
		for usedIDs[nextID] {
			nextID++
		}
		id := nextID
		usedIDs[id] = true
		nextID++
		return id
	}
	nextElems := make([]*SlideElement, 0, len(layout.Placeholders)+len(orphanContent)+len(customElems))
	for i, tpl := range layout.Placeholders {
		if tpl == nil {
			continue
		}
		if existing, ok := mappedByLayoutIdx[i]; ok {
			nextElems = append(nextElems, existing)
			continue
		}
		cp := pptxCloneElementPtr(tpl)
		pptxClearElementShapeIDs(cp)
		cp.ShapeID = allocID()
		cp.srcPartPath = ""
		nextElems = append(nextElems, cp)
	}
	nextElems = append(nextElems, orphanContent...)
	nextElems = append(nextElems, customElems...)
	s.Elements = nextElems
	return nil
}

// ResetLayout 按当前关联SlideLayout复位全部占位符几何位置、尺寸与样式模板并完整保留已有内容与自定义形状
// 返回: error 接收者为空或未绑定版式错误
func (s *Slide) ResetLayout() error {
	if s == nil {
		return ErrNilArgument
	}
	layout := s.layoutRef
	if layout == nil && s.owner != nil && s.LayoutName != "" {
		layout = s.owner.FindLayout(s.LayoutName)
	}
	if layout == nil {
		return fmt.Errorf("%w: slide has no associated layout", ErrInvalidReference)
	}
	usedLayoutPH := make(map[int]bool, len(layout.Placeholders))
	for _, el := range s.Elements {
		if el == nil || (el.Placeholder == "" && el.PlaceholderIndex == "") {
			continue
		}
		matchIdx := pptxMatchLayoutPlaceholder(el, layout.Placeholders, usedLayoutPH)
		if matchIdx < 0 {
			continue
		}
		usedLayoutPH[matchIdx] = true
		tpl := layout.Placeholders[matchIdx]
		if !tpl.Bounds.Empty() {
			el.Bounds = tpl.Bounds
		}
		el.Rotation = tpl.Rotation
		el.HasExplicitRotation = tpl.HasExplicitRotation
		el.FlipH = tpl.FlipH
		el.HasExplicitFlipH = tpl.HasExplicitFlipH
		el.FlipV = tpl.FlipV
		el.HasExplicitFlipV = tpl.HasExplicitFlipV
		el.Fill = cloneScenePaintPtr(tpl.Fill)
		el.Stroke = cloneSceneStrokePtr(tpl.Stroke)
		el.Effects = cloneSceneEffectsPtr(tpl.Effects)
		el.StyleRef = pptxCloneShapeStyleRefPtr(tpl.StyleRef)
		el.ListStyle = pptxCloneTextStylePtr(tpl.ListStyle)
		el.TextVerticalAlign = tpl.TextVerticalAlign
		el.TextPadding = tpl.TextPadding
		el.HasExplicitTextPadding = tpl.HasExplicitTextPadding
		el.TextAutoFit = tpl.TextAutoFit
		el.TextFontScale = 1.0
		el.TextLineSpacingReduction = 0
	}
	return nil
}

// ElementIndex 查找指定元素在幻灯片顶层元素切片中的0基索引（未命中返回-1）
// 入参: el 目标幻灯片元素指针
// 返回: int 0基元素索引或-1
func (s *Slide) ElementIndex(el *SlideElement) int {
	if s == nil || el == nil {
		return -1
	}
	for i, cur := range s.Elements {
		if cur == el || (el.ShapeID > 0 && cur != nil && cur.ShapeID == el.ShapeID) {
			return i
		}
	}
	return -1
}

// BringToFront 按元素指针将指定顶层元素置于幻灯片Z序最顶层
// 入参: el 目标幻灯片元素指针
// 返回: error 参数非法或元素不在当前幻灯片错误
func (s *Slide) BringToFront(el *SlideElement) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	idx := s.ElementIndex(el)
	if idx < 0 {
		return fmt.Errorf("%w: element not found in slide", ErrNotFound)
	}
	return s.BringToFrontAt(idx)
}

// SendToBack 按元素指针将指定顶层元素置于幻灯片Z序最底层
// 入参: el 目标幻灯片元素指针
// 返回: error 参数非法或元素不在当前幻灯片错误
func (s *Slide) SendToBack(el *SlideElement) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	idx := s.ElementIndex(el)
	if idx < 0 {
		return fmt.Errorf("%w: element not found in slide", ErrNotFound)
	}
	return s.SendToBackAt(idx)
}

// BringForwardAt 按0基索引将指定顶层元素在Z序中向上移动一步（已处顶层则保持不变）
// 入参: idx 目标0基元素索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) BringForwardAt(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	if idx+1 < len(s.Elements) {
		s.Elements[idx], s.Elements[idx+1] = s.Elements[idx+1], s.Elements[idx]
	}
	return nil
}

// SendBackwardAt 按0基索引将指定顶层元素在Z序中向下移动一步（已处底层则保持不变）
// 入参: idx 目标0基元素索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) SendBackwardAt(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	if idx > 0 {
		s.Elements[idx], s.Elements[idx-1] = s.Elements[idx-1], s.Elements[idx]
	}
	return nil
}

// SetZOrder 将指定元素移动至幻灯片顶层元素切片中的目标0基Z序位置
// 入参: el 目标幻灯片元素指针, targetIdx 目标0基Z序位置
// 返回: error 参数非法、元素不在当前幻灯片或目标索引越界错误
func (s *Slide) SetZOrder(el *SlideElement, targetIdx int) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	idx := s.ElementIndex(el)
	if idx < 0 {
		return fmt.Errorf("%w: element not found in slide", ErrNotFound)
	}
	return s.MoveElement(idx, targetIdx)
}

// BringForward 将指定元素在幻灯片Z序中向上移动一步（已处顶层则保持不变）
// 入参: el 目标幻灯片元素指针
// 返回: error 参数非法或元素不在当前幻灯片错误
func (s *Slide) BringForward(el *SlideElement) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	for i, cur := range s.Elements {
		if cur == el || (el.ShapeID > 0 && cur != nil && cur.ShapeID == el.ShapeID) {
			if i+1 < len(s.Elements) {
				s.Elements[i], s.Elements[i+1] = s.Elements[i+1], s.Elements[i]
			}
			return nil
		}
	}
	return fmt.Errorf("%w: element not found in slide", ErrNotFound)
}

// SendBackward 将指定元素在幻灯片Z序中向下移动一步（已处底层则保持不变）
// 入参: el 目标幻灯片元素指针
// 返回: error 参数非法或元素不在当前幻灯片错误
func (s *Slide) SendBackward(el *SlideElement) error {
	if s == nil || el == nil {
		return ErrNilArgument
	}
	for i, cur := range s.Elements {
		if cur == el || (el.ShapeID > 0 && cur != nil && cur.ShapeID == el.ShapeID) {
			if i > 0 {
				s.Elements[i], s.Elements[i-1] = s.Elements[i-1], s.Elements[i]
			}
			return nil
		}
	}
	return fmt.Errorf("%w: element not found in slide", ErrNotFound)
}

// AlignElements 按左/水平中/右/顶/垂直中/底模式对齐指定元素集合，可选相对于幻灯片边界或选区联合包围盒
// 入参: els 待对齐元素指针切片, alignMode 对齐模式, relativeToSlide 是否相对幻灯片整页边界对齐
// 返回: error 参数为空错误
func (s *Slide) AlignElements(els []*SlideElement, alignMode SlideAlignMode, relativeToSlide bool) error {
	if s == nil {
		return ErrNilArgument
	}
	valid := make([]*SlideElement, 0, len(els))
	for _, el := range els {
		if el != nil {
			valid = append(valid, el)
		}
	}
	if len(valid) == 0 {
		return nil
	}
	var ref gfxgo.Rect
	if relativeToSlide {
		w, h := pptxDefaultWidthPt, pptxDefaultHeightPt
		if s.owner != nil {
			if s.owner.Width > 0 {
				w = s.owner.Width
			}
			if s.owner.Height > 0 {
				h = s.owner.Height
			}
		}
		ref = gfxgo.RectXYWH(0, 0, w, h)
	} else {
		if len(valid) < 2 {
			return nil
		}
		ref = valid[0].Bounds
		for _, el := range valid[1:] {
			ref = ref.Union(el.Bounds)
		}
	}
	refCX := (ref.Min.X + ref.Max.X) * 0.5
	refCY := (ref.Min.Y + ref.Max.Y) * 0.5
	for _, el := range valid {
		dx, dy := 0.0, 0.0
		switch alignMode {
		case SlideAlignLeft:
			dx = ref.Min.X - el.Bounds.Min.X
		case SlideAlignCenter:
			dx = refCX - (el.Bounds.Min.X+el.Bounds.Max.X)*0.5
		case SlideAlignRight:
			dx = ref.Max.X - el.Bounds.Max.X
		case SlideAlignTop:
			dy = ref.Min.Y - el.Bounds.Min.Y
		case SlideAlignMiddle:
			dy = refCY - (el.Bounds.Min.Y+el.Bounds.Max.Y)*0.5
		case SlideAlignBottom:
			dy = ref.Max.Y - el.Bounds.Max.Y
		default:
			return fmt.Errorf("%w: unknown align mode %d", ErrInvalidArgument, alignMode)
		}
		if dx != 0 || dy != 0 {
			el.Bounds = gfxgo.RectXYWH(el.Bounds.Min.X+dx, el.Bounds.Min.Y+dy, el.Bounds.Width(), el.Bounds.Height())
		}
	}
	return nil
}

// DistributeElements 按水平或垂直轴等间距分布指定元素集合，可选相对幻灯片整页边界或首尾元素边界
// 入参: els 待分布元素指针切片, axis 水平或垂直分布轴向, relativeToSlide 是否相对幻灯片整页边界分布
// 返回: error 参数非法错误
func (s *Slide) DistributeElements(els []*SlideElement, axis SlideDistributeAxis, relativeToSlide bool) error {
	if s == nil {
		return ErrNilArgument
	}
	valid := make([]*SlideElement, 0, len(els))
	for _, el := range els {
		if el != nil {
			valid = append(valid, el)
		}
	}
	n := len(valid)
	if n == 0 || (!relativeToSlide && n < 3) {
		return nil
	}
	horiz := axis == SlideDistributeHorizontal
	if !horiz && axis != SlideDistributeVertical {
		return fmt.Errorf("%w: unknown distribute axis %d", ErrInvalidArgument, axis)
	}
	sort.SliceStable(valid, func(i, j int) bool {
		if horiz {
			ci := (valid[i].Bounds.Min.X + valid[i].Bounds.Max.X) * 0.5
			cj := (valid[j].Bounds.Min.X + valid[j].Bounds.Max.X) * 0.5
			if ci != cj {
				return ci < cj
			}
			return valid[i].Bounds.Min.X < valid[j].Bounds.Min.X
		}
		ci := (valid[i].Bounds.Min.Y + valid[i].Bounds.Max.Y) * 0.5
		cj := (valid[j].Bounds.Min.Y + valid[j].Bounds.Max.Y) * 0.5
		if ci != cj {
			return ci < cj
		}
		return valid[i].Bounds.Min.Y < valid[j].Bounds.Min.Y
	})
	if relativeToSlide {
		span := pptxDefaultWidthPt
		if !horiz {
			span = pptxDefaultHeightPt
		}
		if s.owner != nil {
			if horiz && s.owner.Width > 0 {
				span = s.owner.Width
			} else if !horiz && s.owner.Height > 0 {
				span = s.owner.Height
			}
		}
		if n == 1 {
			el := valid[0]
			if horiz {
				el.Bounds = gfxgo.RectXYWH((span-el.Bounds.Width())*0.5, el.Bounds.Min.Y, el.Bounds.Width(), el.Bounds.Height())
			} else {
				el.Bounds = gfxgo.RectXYWH(el.Bounds.Min.X, (span-el.Bounds.Height())*0.5, el.Bounds.Width(), el.Bounds.Height())
			}
			return nil
		}
		sumSize := 0.0
		for _, el := range valid {
			if horiz {
				sumSize += el.Bounds.Width()
			} else {
				sumSize += el.Bounds.Height()
			}
		}
		gap := (span - sumSize) / float64(n-1)
		pos := 0.0
		for _, el := range valid {
			if horiz {
				w := el.Bounds.Width()
				el.Bounds = gfxgo.RectXYWH(pos, el.Bounds.Min.Y, w, el.Bounds.Height())
				pos += w + gap
			} else {
				h := el.Bounds.Height()
				el.Bounds = gfxgo.RectXYWH(el.Bounds.Min.X, pos, el.Bounds.Width(), h)
				pos += h + gap
			}
		}
		return nil
	}
	first := valid[0]
	last := valid[n-1]
	var startEdge, endEdge float64
	if horiz {
		startEdge = first.Bounds.Max.X
		endEdge = last.Bounds.Min.X
	} else {
		startEdge = first.Bounds.Max.Y
		endEdge = last.Bounds.Min.Y
	}
	midSum := 0.0
	for i := 1; i < n-1; i++ {
		if horiz {
			midSum += valid[i].Bounds.Width()
		} else {
			midSum += valid[i].Bounds.Height()
		}
	}
	gap := (endEdge - startEdge - midSum) / float64(n-1)
	pos := startEdge + gap
	for i := 1; i < n-1; i++ {
		el := valid[i]
		if horiz {
			w := el.Bounds.Width()
			el.Bounds = gfxgo.RectXYWH(pos, el.Bounds.Min.Y, w, el.Bounds.Height())
			pos += w + gap
		} else {
			h := el.Bounds.Height()
			el.Bounds = gfxgo.RectXYWH(el.Bounds.Min.X, pos, el.Bounds.Width(), h)
			pos += h + gap
		}
	}
	return nil
}

// MergeShapes 对幻灯片中多个目标形状执行5种PowerPoint布尔运算，用全部结果形状替换原目标并返回完整结果切片
// 入参: targets 参与布尔运算的目标形状切片（至少2个）, op 布尔运算类型
// 返回: []*SlideElement 替换并写入幻灯片的全部结果形状指针切片, error 参数或运算错误
func (s *Slide) MergeShapes(targets []*SlideElement, op SlideMergeShapesOp) ([]*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	results, err := MergeSlideShapes(targets, op)
	if err != nil {
		return nil, err
	}
	targetPtrs := make(map[*SlideElement]bool, len(targets))
	targetIDs := make(map[uint32]bool, len(targets))
	for _, t := range targets {
		if t != nil {
			targetPtrs[t] = true
			if t.ShapeID > 0 {
				targetIDs[t.ShapeID] = true
			}
		}
	}
	insertPos := -1
	kept := make([]*SlideElement, 0, len(s.Elements))
	for _, el := range s.Elements {
		if el != nil && (targetPtrs[el] || (el.ShapeID > 0 && targetIDs[el.ShapeID])) {
			if insertPos < 0 {
				insertPos = len(kept)
			}
			continue
		}
		kept = append(kept, el)
	}
	if insertPos < 0 {
		insertPos = len(kept)
	}
	usedIDs := make(map[uint32]bool, len(kept)+len(results))
	var mark func(el *SlideElement)
	mark = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID >= 2 {
			usedIDs[el.ShapeID] = true
		}
		for i := range el.Children {
			mark(&el.Children[i])
		}
	}
	for _, el := range kept {
		mark(el)
	}
	nextID := uint32(2)
	for _, res := range results {
		if res.ShapeID < 2 || usedIDs[res.ShapeID] {
			for usedIDs[nextID] {
				nextID++
			}
			res.ShapeID = nextID
			nextID++
		}
		usedIDs[res.ShapeID] = true
	}
	out := make([]*SlideElement, 0, len(kept)+len(results))
	out = append(out, kept[:insertPos]...)
	out = append(out, results...)
	out = append(out, kept[insertPos:]...)
	s.Elements = out
	return results, nil
}

// UpdateComment 按ID修改幻灯片中传统批注、现代线程批注或嵌套回复的正文文本并同步富文本段落
// 入参: id 目标批注或回复ID, newText 新批注正文
// 返回: error 参数非法或未找到目标批注错误
func (s *Slide) UpdateComment(id, newText string) error {
	if s == nil {
		return ErrNilArgument
	}
	if strings.TrimSpace(id) == "" {
		return fmt.Errorf("%w: empty comment id", ErrInvalidArgument)
	}
	target := pptxFindCommentByID(s.Comments, id)
	if target == nil {
		return fmt.Errorf("%w: comment %q", ErrNotFound, id)
	}
	target.Text = newText
	if len(target.Paragraphs) > 0 {
		lines := strings.Split(newText, "\n")
		paras := make([]SlideParagraph, len(lines))
		for i, ln := range lines {
			paras[i] = SlideParagraph{Runs: []SlideRun{{Text: ln}}}
		}
		target.Paragraphs = paras
	}
	return nil
}

// AddCommentMention 向指定ID的现代线程批注或回复追加@mention用户提及并启用线程批注模式
// 入参: commentID 目标批注或回复ID, name 被提及用户显示名, userID 被提及用户唯一标识或邮箱
// 返回: error 参数非法或未找到目标批注错误
func (s *Slide) AddCommentMention(commentID, name, userID string) error {
	if s == nil {
		return ErrNilArgument
	}
	if strings.TrimSpace(commentID) == "" || (strings.TrimSpace(name) == "" && strings.TrimSpace(userID) == "") {
		return fmt.Errorf("%w: empty comment id or mention target", ErrInvalidArgument)
	}
	target := pptxFindCommentByID(s.Comments, commentID)
	if target == nil {
		return fmt.Errorf("%w: comment %q", ErrNotFound, commentID)
	}
	target.AddMention(name, userID)
	return nil
}

// AddMention 向批注追加去重后的@mention用户提及并自动启用现代线程模式
// 入参: name 被提及用户显示名, userID 被提及用户唯一标识或邮箱
// 返回: *SlideComment 当前批注指针
func (c *SlideComment) AddMention(name, userID string) *SlideComment {
	if c == nil {
		return nil
	}
	c.Threaded = true
	if c.Status == "" {
		c.Status = "active"
	}
	for _, m := range c.Mentions {
		if (userID != "" && strings.EqualFold(m.UserID, userID)) || (userID == "" && strings.EqualFold(m.Name, name)) {
			return c
		}
	}
	c.Mentions = append(c.Mentions, SlideCommentMention{Name: name, UserID: userID})
	return c
}

// SplitCell 将指定单元格拆分为rows行cols列子单元格（自动在已有合并格内细分或扩增行列并保持整表矩形网格完整）
// 入参: r 目标0基行索引, c 目标0基列索引, rows 目标拆分行数(>=1), cols 目标拆分列数(>=1)
// 返回: error 参数非法或索引越界错误
func (t *SlideTable) SplitCell(r, c, rows, cols int) error {
	if t == nil {
		return ErrNilArgument
	}
	if rows < 1 || cols < 1 {
		return fmt.Errorf("%w: split dimensions (%d,%d) must be >= 1", ErrInvalidArgument, rows, cols)
	}
	if r < 0 || r >= len(t.Rows) || c < 0 || c >= len(t.Rows[r]) {
		return fmt.Errorf("%w: cell (%d,%d) out of range", ErrOutOfRange, r, c)
	}
	nCols := len(t.ColWidths)
	for _, row := range t.Rows {
		if len(row) > nCols {
			nCols = len(row)
		}
	}
	for rr := range t.Rows {
		for len(t.Rows[rr]) < nCols {
			t.Rows[rr] = append(t.Rows[rr], SlideTableCell{
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			})
		}
	}
	clampSpans := func() {
		totalR := len(t.Rows)
		for rr := 0; rr < totalR; rr++ {
			rowLen := len(t.Rows[rr])
			for cc := 0; cc < rowLen; cc++ {
				if t.Rows[rr][cc].Merged {
					t.Rows[rr][cc].RowSpan = 1
					t.Rows[rr][cc].ColSpan = 1
					continue
				}
				if t.Rows[rr][cc].RowSpan < 1 {
					t.Rows[rr][cc].RowSpan = 1
				} else if t.Rows[rr][cc].RowSpan > totalR-rr {
					t.Rows[rr][cc].RowSpan = totalR - rr
				}
				if t.Rows[rr][cc].ColSpan < 1 {
					t.Rows[rr][cc].ColSpan = 1
				} else if t.Rows[rr][cc].ColSpan > rowLen-cc {
					t.Rows[rr][cc].ColSpan = rowLen - cc
				}
			}
		}
	}
	clampSpans()
	findAnchor := func(tr, tc int) (int, int, bool) {
		if tr < 0 || tr >= len(t.Rows) || tc < 0 || tc >= len(t.Rows[tr]) {
			return 0, 0, false
		}
		if !t.Rows[tr][tc].Merged {
			return tr, tc, true
		}
		for rr := tr; rr >= 0; rr-- {
			for cc := tc; cc >= 0; cc-- {
				if cc >= len(t.Rows[rr]) || t.Rows[rr][cc].Merged {
					continue
				}
				rs := min(max(t.Rows[rr][cc].RowSpan, 1), len(t.Rows)-rr)
				cs := min(max(t.Rows[rr][cc].ColSpan, 1), len(t.Rows[rr])-cc)
				if rr <= tr && tr < rr+rs && cc <= tc && tc < cc+cs {
					return rr, cc, true
				}
			}
		}
		return 0, 0, false
	}
	hr, hc := r, c
	if ar, ac, ok := findAnchor(r, c); ok {
		hr, hc = ar, ac
	}
	origCell := t.Rows[hr][hc]
	origRS := min(max(origCell.RowSpan, 1), len(t.Rows)-hr)
	origCS := min(max(origCell.ColSpan, 1), len(t.Rows[hr])-hc)
	for len(t.RowHeights) < len(t.Rows) {
		rh := 30.0
		if len(t.RowHeights) > 0 && t.RowHeights[len(t.RowHeights)-1] > 0 {
			rh = t.RowHeights[len(t.RowHeights)-1]
		}
		t.RowHeights = append(t.RowHeights, rh)
	}
	for len(t.ColWidths) < nCols {
		cw := 100.0
		if len(t.ColWidths) > 0 && t.ColWidths[len(t.ColWidths)-1] > 0 {
			cw = t.ColWidths[len(t.ColWidths)-1]
		}
		t.ColWidths = append(t.ColWidths, cw)
	}
	_ = t.UnmergeCells(hr, hc)
	if rows > origRS {
		extraRows := rows - origRS
		baseRow := hr + origRS - 1
		baseH := 30.0
		if baseRow < len(t.RowHeights) && t.RowHeights[baseRow] > 0 {
			baseH = t.RowHeights[baseRow]
		}
		eachH := baseH / float64(extraRows+1)
		if baseRow < len(t.RowHeights) {
			t.RowHeights[baseRow] = eachH
		}
		for k := 0; k < extraRows; k++ {
			insIdx := hr + origRS + k
			if insIdx > len(t.Rows) {
				insIdx = len(t.Rows)
			}
			if err := t.InsertRow(insIdx, nil); err != nil {
				return err
			}
			if insIdx < len(t.RowHeights) {
				t.RowHeights[insIdx] = eachH
			}
			seen := make(map[[2]int]bool)
			for colIdx := range t.Rows[baseRow] {
				if colIdx >= hc && colIdx < hc+origCS {
					continue
				}
				ar, ac, ok := findAnchor(baseRow, colIdx)
				if !ok || seen[[2]int{ar, ac}] {
					continue
				}
				seen[[2]int{ar, ac}] = true
				rs := min(max(t.Rows[ar][ac].RowSpan, 1), len(t.Rows)-ar)
				cs := min(max(t.Rows[ar][ac].ColSpan, 1), len(t.Rows[ar])-ac)
				if ar+rs == insIdx {
					t.Rows[ar][ac].RowSpan = min(rs+1, len(t.Rows)-ar)
					for cc := ac; cc < ac+cs && cc < len(t.Rows[insIdx]); cc++ {
						t.Rows[insIdx][cc] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
					}
				} else if ar < insIdx && ar+rs > insIdx {
					t.Rows[ar][ac].RowSpan = rs
					for cc := ac; cc < ac+cs && cc < len(t.Rows[insIdx]); cc++ {
						t.Rows[insIdx][cc] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
					}
				}
			}
		}
		origRS = rows
	}
	if cols > origCS {
		extraCols := cols - origCS
		baseCol := hc + origCS - 1
		baseW := 100.0
		if baseCol < len(t.ColWidths) && t.ColWidths[baseCol] > 0 {
			baseW = t.ColWidths[baseCol]
		}
		eachW := baseW / float64(extraCols+1)
		if baseCol < len(t.ColWidths) {
			t.ColWidths[baseCol] = eachW
		}
		for k := 0; k < extraCols; k++ {
			insCol := hc + origCS + k
			if insCol > len(t.Rows[hr]) {
				insCol = len(t.Rows[hr])
			}
			if err := t.InsertCol(insCol, eachW); err != nil {
				return err
			}
			seen := make(map[[2]int]bool)
			for rowIdx := range t.Rows {
				if rowIdx >= hr && rowIdx < hr+origRS {
					continue
				}
				ar, ac, ok := findAnchor(rowIdx, baseCol)
				if !ok || seen[[2]int{ar, ac}] {
					continue
				}
				seen[[2]int{ar, ac}] = true
				rs := min(max(t.Rows[ar][ac].RowSpan, 1), len(t.Rows)-ar)
				cs := min(max(t.Rows[ar][ac].ColSpan, 1), len(t.Rows[ar])-ac)
				if ac+cs == insCol {
					t.Rows[ar][ac].ColSpan = min(cs+1, len(t.Rows[ar])-ac)
					for rr := ar; rr < ar+rs && rr < len(t.Rows); rr++ {
						if insCol < len(t.Rows[rr]) {
							t.Rows[rr][insCol] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
						}
					}
				} else if ac < insCol && ac+cs > insCol {
					t.Rows[ar][ac].ColSpan = cs
					for rr := ar; rr < ar+rs && rr < len(t.Rows); rr++ {
						if insCol < len(t.Rows[rr]) {
							t.Rows[rr][insCol] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
						}
					}
				}
			}
		}
		origCS = cols
	}
	cloneCellStyle := func() SlideTableCell {
		nc := SlideTableCell{
			RowSpan:           1,
			ColSpan:           1,
			TextVerticalAlign: origCell.TextVerticalAlign,
			Padding:           origCell.Padding,
			Fill:              cloneColorPtr(origCell.Fill),
			FillPaint:         cloneScenePaintPtr(origCell.FillPaint),
			NoFill:            origCell.NoFill,
		}
		for b := 0; b < 4; b++ {
			nc.Borders[b] = cloneSceneStrokePtr(origCell.Borders[b])
		}
		return nc
	}
	rowPart := origRS / rows
	rowRem := origRS % rows
	colPart := origCS / cols
	colRem := origCS % cols
	rCur := hr
	for ri := 0; ri < rows; ri++ {
		rSpan := rowPart
		if ri < rowRem {
			rSpan++
		}
		cCur := hc
		for ci := 0; ci < cols; ci++ {
			cSpan := colPart
			if ci < colRem {
				cSpan++
			}
			if rCur >= len(t.Rows) || cCur >= len(t.Rows[rCur]) {
				break
			}
			if ri != 0 || ci != 0 {
				t.Rows[rCur][cCur] = cloneCellStyle()
			}
			endR := min(rCur+rSpan-1, len(t.Rows)-1)
			endC := min(cCur+cSpan-1, len(t.Rows[rCur])-1)
			if endR > rCur || endC > cCur {
				_ = t.MergeCells(rCur, cCur, endR, endC)
			}
			cCur += cSpan
		}
		rCur += rSpan
	}
	return nil
}

// DistributeRows 将表格总高度均匀分配至全部行
// 返回: error 接收者为空错误
func (t *SlideTable) DistributeRows() error {
	if t == nil {
		return ErrNilArgument
	}
	n := len(t.Rows)
	if n == 0 {
		return nil
	}
	total := 0.0
	for i := 0; i < n; i++ {
		h := 30.0
		if i < len(t.RowHeights) && pptxIsFinite(t.RowHeights[i]) && t.RowHeights[i] > 0 {
			h = t.RowHeights[i]
		}
		total += h
	}
	each := total / float64(n)
	t.RowHeights = make([]float64, n)
	for i := range t.RowHeights {
		t.RowHeights[i] = each
	}
	return nil
}

// DistributeCols 将表格总宽度均匀分配至全部列
// 返回: error 接收者为空错误
func (t *SlideTable) DistributeCols() error {
	if t == nil {
		return ErrNilArgument
	}
	n := len(t.ColWidths)
	for _, row := range t.Rows {
		if len(row) > n {
			n = len(row)
		}
	}
	if n == 0 {
		return nil
	}
	total := 0.0
	for i := 0; i < n; i++ {
		w := 100.0
		if i < len(t.ColWidths) && pptxIsFinite(t.ColWidths[i]) && t.ColWidths[i] > 0 {
			w = t.ColWidths[i]
		}
		total += w
	}
	each := total / float64(n)
	t.ColWidths = make([]float64, n)
	for i := range t.ColWidths {
		t.ColWidths[i] = each
	}
	return nil
}

// ApplyStyle 切换表格样式GUID与条件区域开关并清理旧样式派生填充与边框缓存（保留用户显式覆写，不将推导字色与背景固化回单元格覆盖层）
// 入参: styleID 目标表格样式GUID, opts 可选表格样式选项
// 返回: error 接收者为空错误
func (t *SlideTable) ApplyStyle(styleID string, opts ...SlideTableStyleOptions) error {
	if t == nil {
		return ErrNilArgument
	}
	var opt SlideTableStyleOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	if strings.TrimSpace(styleID) != "" {
		t.StyleID = strings.TrimSpace(styleID)
	}
	if opt.FirstRow != nil {
		t.FirstRow = *opt.FirstRow
	}
	if opt.LastRow != nil {
		t.LastRow = *opt.LastRow
	}
	if opt.FirstCol != nil {
		t.FirstCol = *opt.FirstCol
	}
	if opt.LastCol != nil {
		t.LastCol = *opt.LastCol
	}
	if opt.BandRow != nil {
		t.BandRow = *opt.BandRow
	}
	if opt.BandCol != nil {
		t.BandCol = *opt.BandCol
	}
	if opt.BandRowSize > 0 {
		t.BandRowSize = opt.BandRowSize
	}
	if opt.BandColSize > 0 {
		t.BandColSize = opt.BandColSize
	}
	for r := range t.Rows {
		for c := range t.Rows[r] {
			cell := &t.Rows[r][c]
			if cell.fillFromStyle {
				cell.Fill = nil
				cell.FillPaint = nil
				cell.fillFromStyle = false
				cell.fillFromStyleSnap = nil
			}
			for b := 0; b < 4; b++ {
				if cell.borderFromStyle[b] {
					cell.Borders[b] = nil
					cell.borderFromStyle[b] = false
					cell.borderFromStyleSnap[b] = nil
				}
			}
		}
	}
	return nil
}

// ApplyTheme 替换演示文稿与母版主题并触发全部母版、版式、幻灯片及备注元素的StyleRef与表样式重求值
// 入参: theme 新主题定义指针
// 返回: error 参数为空错误
func (p *Presentation) ApplyTheme(theme *Theme) error {
	if p == nil || theme == nil {
		return ErrNilArgument
	}
	cloned := pptxCloneThemePublicPtr(theme)
	p.Theme = cloned
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		m.Theme = pptxCloneThemePublicPtr(cloned)
		cm := pptxMergeColorMapLayers(m.ColorMap)
		for _, ph := range m.Placeholders {
			pptxReapplyElementThemeRecursive(ph, cloned, cm, p.TableStyles)
		}
		for i := range m.Elements {
			pptxReapplyElementThemeRecursive(&m.Elements[i], cloned, cm, p.TableStyles)
		}
		for _, ly := range m.Layouts {
			if ly == nil {
				continue
			}
			lcm := cm
			if !ly.ResetColorMap && len(ly.ColorMapOverride) > 0 {
				lcm = pptxMergeColorMapLayers(cm, ly.ColorMapOverride)
			}
			for _, ph := range ly.Placeholders {
				pptxReapplyElementThemeRecursive(ph, cloned, lcm, p.TableStyles)
			}
			for i := range ly.Elements {
				pptxReapplyElementThemeRecursive(&ly.Elements[i], cloned, lcm, p.TableStyles)
			}
		}
	}
	var notesBaseCM map[string]string
	if p.NotesMaster != nil {
		p.NotesMaster.Theme = pptxCloneThemePublicPtr(cloned)
		notesBaseCM = pptxMergeColorMapLayers(p.NotesMaster.ColorMap)
		for _, ph := range p.NotesMaster.Placeholders {
			pptxReapplyElementThemeRecursive(ph, cloned, notesBaseCM, p.TableStyles)
		}
		for i := range p.NotesMaster.Elements {
			pptxReapplyElementThemeRecursive(&p.NotesMaster.Elements[i], cloned, notesBaseCM, p.TableStyles)
		}
	}
	if p.HandoutMaster != nil {
		p.HandoutMaster.Theme = pptxCloneThemePublicPtr(cloned)
		cm := pptxMergeColorMapLayers(p.HandoutMaster.ColorMap)
		for _, ph := range p.HandoutMaster.Placeholders {
			pptxReapplyElementThemeRecursive(ph, cloned, cm, p.TableStyles)
		}
		for i := range p.HandoutMaster.Elements {
			pptxReapplyElementThemeRecursive(&p.HandoutMaster.Elements[i], cloned, cm, p.TableStyles)
		}
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		m, ly := pptxFindSourceLayoutAndMaster(p, sl)
		var layers []map[string]string
		if m != nil && len(m.ColorMap) > 0 {
			layers = append(layers, m.ColorMap)
		}
		if !sl.ResetColorMap {
			if ly != nil && !ly.ResetColorMap && len(ly.ColorMapOverride) > 0 {
				layers = append(layers, ly.ColorMapOverride)
			}
			if len(sl.ColorMapOverride) > 0 {
				layers = append(layers, sl.ColorMapOverride)
			}
		}
		cm := pptxMergeColorMapLayers(layers...)
		for _, el := range sl.Elements {
			pptxReapplyElementThemeRecursive(el, cloned, cm, p.TableStyles)
		}
		notesCM := pptxMergeColorMapLayers(notesBaseCM, sl.NotesColorMapOverride)
		for _, nel := range sl.NotesElements {
			pptxReapplyElementThemeRecursive(nel, cloned, notesCM, p.TableStyles)
		}
	}
	return nil
}

// ReplaceFonts 全量替换演示文稿主题、母版、版式、备注/讲义母版、幻灯片、备注、批注、图表与SmartArt中的指定字体名
// 入参: oldFont 原字体族名称（忽略大小写与首尾空白）, newFont 目标字体族名称
// 返回: int 实际发生替换的字段总次数
func (p *Presentation) ReplaceFonts(oldFont, newFont string) int {
	oldTrim := strings.TrimSpace(oldFont)
	newTrim := strings.TrimSpace(newFont)
	if p == nil || oldTrim == "" || newTrim == "" {
		return 0
	}
	count := 0
	pptxReplaceThemeFonts(p.Theme, oldTrim, newTrim, &count)
	for i := range p.ThemeVariants {
		v := &p.ThemeVariants[i]
		if v.Theme != nil {
			pptxReplaceThemeFonts(v.Theme, oldTrim, newTrim, &count)
			if len(v.RawXML) > 0 {
				var dummy int
				v.RawXML = pptxReplaceSmartArtXMLFonts(v.RawXML, oldTrim, newTrim, &dummy)
			}
		} else if len(v.RawXML) > 0 {
			v.RawXML = pptxReplaceSmartArtXMLFonts(v.RawXML, oldTrim, newTrim, &count)
		}
	}
	for i := range p.TableStyles {
		pptxReplaceTableStyleFonts(&p.TableStyles[i], oldTrim, newTrim, &count)
	}
	pptxReplaceTextStyleFonts(p.DefaultTextStyle, oldTrim, newTrim, &count)
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		pptxReplaceThemeFonts(m.Theme, oldTrim, newTrim, &count)
		pptxReplaceTextStyleFonts(m.TitleStyle, oldTrim, newTrim, &count)
		pptxReplaceTextStyleFonts(m.BodyStyle, oldTrim, newTrim, &count)
		pptxReplaceTextStyleFonts(m.OtherStyle, oldTrim, newTrim, &count)
		for _, ph := range m.Placeholders {
			pptxReplaceElementFonts(ph, oldTrim, newTrim, &count)
		}
		for i := range m.Elements {
			pptxReplaceElementFonts(&m.Elements[i], oldTrim, newTrim, &count)
		}
		for _, ly := range m.Layouts {
			if ly == nil {
				continue
			}
			pptxReplaceThemeFonts(ly.ThemeOverride, oldTrim, newTrim, &count)
			for _, ph := range ly.Placeholders {
				pptxReplaceElementFonts(ph, oldTrim, newTrim, &count)
			}
			for i := range ly.Elements {
				pptxReplaceElementFonts(&ly.Elements[i], oldTrim, newTrim, &count)
			}
		}
	}
	if p.NotesMaster != nil {
		pptxReplaceThemeFonts(p.NotesMaster.Theme, oldTrim, newTrim, &count)
		pptxReplaceTextStyleFonts(p.NotesMaster.NotesStyle, oldTrim, newTrim, &count)
		for _, ph := range p.NotesMaster.Placeholders {
			pptxReplaceElementFonts(ph, oldTrim, newTrim, &count)
		}
		for i := range p.NotesMaster.Elements {
			pptxReplaceElementFonts(&p.NotesMaster.Elements[i], oldTrim, newTrim, &count)
		}
	}
	if p.HandoutMaster != nil {
		pptxReplaceThemeFonts(p.HandoutMaster.Theme, oldTrim, newTrim, &count)
		for _, ph := range p.HandoutMaster.Placeholders {
			pptxReplaceElementFonts(ph, oldTrim, newTrim, &count)
		}
		for i := range p.HandoutMaster.Elements {
			pptxReplaceElementFonts(&p.HandoutMaster.Elements[i], oldTrim, newTrim, &count)
		}
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		pptxReplaceThemeFonts(sl.ThemeOverride, oldTrim, newTrim, &count)
		for _, el := range sl.Elements {
			pptxReplaceElementFonts(el, oldTrim, newTrim, &count)
		}
		pptxReplaceParagraphsFonts(sl.NotesParagraphs, oldTrim, newTrim, &count)
		for _, nel := range sl.NotesElements {
			pptxReplaceElementFonts(nel, oldTrim, newTrim, &count)
		}
		pptxReplaceCommentsFonts(sl.Comments, oldTrim, newTrim, &count)
	}
	if len(p.EmbeddedFonts) > 0 && !strings.EqualFold(oldTrim, newTrim) {
		kept := p.EmbeddedFonts[:0]
		for _, ef := range p.EmbeddedFonts {
			if strings.EqualFold(strings.TrimSpace(ef.Family), oldTrim) {
				continue
			}
			kept = append(kept, ef)
		}
		p.EmbeddedFonts = kept
	}
	return count
}

// CustomShowSlides 按自定义放映名称返回其按放映顺序排列的有效幻灯片指针切片
// 入参: name 自定义放映方案名称（优先精确匹配，未命中回退大小写不敏感匹配）
// 返回: []*Slide 属于该自定义放映的幻灯片切片，未找到返回nil
func (p *Presentation) CustomShowSlides(name string) []*Slide {
	if p == nil || name == "" {
		return nil
	}
	indices, err := p.CustomShowSlideIndices(name)
	if err != nil {
		return nil
	}
	out := make([]*Slide, 0, len(indices))
	for _, idx := range indices {
		if idx >= 0 && idx < len(p.Slides) && p.Slides[idx] != nil {
			out = append(out, p.Slides[idx])
		}
	}
	return out
}

// CustomShowSlideIndices 按名称查找自定义放映方案并返回其去越界后的0基幻灯片索引列表
// 入参: name 自定义放映方案名称
// 返回: []int 有效0基幻灯片索引切片, error 未找到或参数为空错误
func (p *Presentation) CustomShowSlideIndices(name string) ([]int, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	want := strings.TrimSpace(name)
	if want == "" {
		return nil, fmt.Errorf("%w: empty custom show name", ErrInvalidArgument)
	}
	found := -1
	for i, cs := range p.CustomShows {
		if cs.Name == want {
			found = i
			break
		}
	}
	if found < 0 {
		for i, cs := range p.CustomShows {
			if strings.EqualFold(strings.TrimSpace(cs.Name), want) {
				found = i
				break
			}
		}
	}
	if found < 0 {
		return nil, fmt.Errorf("%w: custom show %q", ErrNotFound, name)
	}
	raw := p.CustomShows[found].SlideIndices
	out := make([]int, 0, len(raw))
	for _, idx := range raw {
		if idx >= 0 && idx < len(p.Slides) {
			out = append(out, idx)
		}
	}
	return out, nil
}

// SectionSlideIndices 按分节名称查找幻灯片分节并返回其有效0基幻灯片索引列表
// 入参: name 分节名称
// 返回: []int 有效0基幻灯片索引切片, error 未找到或参数为空错误
func (p *Presentation) SectionSlideIndices(name string) ([]int, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	want := strings.TrimSpace(name)
	if want == "" {
		return nil, fmt.Errorf("%w: empty section name", ErrInvalidArgument)
	}
	found := -1
	for i, sec := range p.Sections {
		if sec.Name == want {
			found = i
			break
		}
	}
	if found < 0 {
		for i, sec := range p.Sections {
			if strings.EqualFold(strings.TrimSpace(sec.Name), want) {
				found = i
				break
			}
		}
	}
	if found < 0 {
		return nil, fmt.Errorf("%w: section %q", ErrNotFound, name)
	}
	raw := p.Sections[found].SlideIndices
	out := make([]int, 0, len(raw))
	for _, idx := range raw {
		if idx >= 0 && idx < len(p.Slides) {
			out = append(out, idx)
		}
	}
	return out, nil
}

// LayoutSlideIndices 仅渲染指定0基幻灯片索引列表的矢量PageScene切片（供自定义放映、分节与范围导出复用）
// 入参: ctx 取消上下文, slideIndices 目标0基幻灯片索引列表, opts 可选阅读器与字体配置
// 返回: []*PageScene 渲染后的页面场景切片, error 参数、取消或越界错误
func (p *Presentation) LayoutSlideIndices(ctx context.Context, slideIndices []int, opts ...ReaderOption) ([]*PageScene, error) {
	if p == nil {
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
	fonts, err := p.directFontCatalog(cfg)
	if err != nil {
		return nil, err
	}
	tblStyles := pptxBuildDirectTableStyleMap(p.TableStyles)
	scenes := make([]*PageScene, 0, len(slideIndices))
	for _, sIdx := range slideIndices {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if sIdx < 0 || sIdx >= len(p.Slides) {
			return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, sIdx, len(p.Slides))
		}
		if cfg.skipHiddenSlides && p.Slides[sIdx] != nil && p.Slides[sIdx].Hidden {
			continue
		}
		sc, err := pptxRenderDirectSlide(ctx, p, sIdx, fonts, tblStyles, cfg.showComments)
		if err != nil {
			return nil, err
		}
		sc.Index = len(scenes)
		materializePageSceneOutlines(sc, false)
		scenes = append(scenes, sc)
	}
	return scenes, nil
}

// LayoutCustomShow 按自定义放映方案名称过滤并渲染对应的幻灯片PageScene列表
// 入参: ctx 取消上下文, showName 自定义放映方案名称, opts 可选阅读器与字体配置
// 返回: []*PageScene 自定义放映包含的页面场景切片, error 未找到或渲染错误
func (p *Presentation) LayoutCustomShow(ctx context.Context, showName string, opts ...ReaderOption) ([]*PageScene, error) {
	indices, err := p.CustomShowSlideIndices(showName)
	if err != nil {
		return nil, err
	}
	return p.LayoutSlideIndices(ctx, indices, opts...)
}

// LayoutSection 按幻灯片分节名称过滤并渲染该分节包含的PageScene列表
// 入参: ctx 取消上下文, sectionName 分节名称, opts 可选阅读器与字体配置
// 返回: []*PageScene 分节包含的页面场景切片, error 未找到或渲染错误
func (p *Presentation) LayoutSection(ctx context.Context, sectionName string, opts ...ReaderOption) ([]*PageScene, error) {
	indices, err := p.SectionSlideIndices(sectionName)
	if err != nil {
		return nil, err
	}
	return p.LayoutSlideIndices(ctx, indices, opts...)
}

// RenameSection 重命名指定0基索引处的幻灯片分节
// 入参: idx 分节0基索引, newName 新分节名称
// 返回: error 参数非法或索引越界错误
func (p *Presentation) RenameSection(idx int, newName string) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Sections) {
		return fmt.Errorf("%w: section index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Sections))
	}
	p.Sections[idx].Name = newName
	return nil
}

// MoveSection 将指定0基索引处的分节移动至目标0基索引位置
// 入参: fromIdx 源分节索引, toIdx 目标分节索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) MoveSection(fromIdx, toIdx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if fromIdx < 0 || fromIdx >= len(p.Sections) || toIdx < 0 || toIdx >= len(p.Sections) {
		return fmt.Errorf("%w: section move indices (%d -> %d) out of [0,%d)", ErrOutOfRange, fromIdx, toIdx, len(p.Sections))
	}
	if fromIdx == toIdx {
		return nil
	}
	sec := p.Sections[fromIdx]
	if fromIdx < toIdx {
		copy(p.Sections[fromIdx:toIdx], p.Sections[fromIdx+1:toIdx+1])
	} else {
		copy(p.Sections[toIdx+1:fromIdx+1], p.Sections[toIdx:fromIdx])
	}
	p.Sections[toIdx] = sec
	pptxSyncSlidesOrderWithSections(p)
	return nil
}

// MoveSlideToSection 将指定0基索引的幻灯片从原归属分节移出并加入目标分节末尾，同时同步重排幻灯片播放顺序与各节索引
// 入参: slideIdx 幻灯片0基索引, sectionIdx 目标分节0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) MoveSlideToSection(slideIdx, sectionIdx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if slideIdx < 0 || slideIdx >= len(p.Slides) {
		return fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIdx, len(p.Slides))
	}
	if sectionIdx < 0 || sectionIdx >= len(p.Sections) {
		return fmt.Errorf("%w: section index %d out of [0,%d)", ErrOutOfRange, sectionIdx, len(p.Sections))
	}
	for i := range p.Sections {
		filtered := p.Sections[i].SlideIndices[:0]
		for _, s := range p.Sections[i].SlideIndices {
			if s != slideIdx {
				filtered = append(filtered, s)
			}
		}
		p.Sections[i].SlideIndices = filtered
	}
	p.Sections[sectionIdx].SlideIndices = append(p.Sections[sectionIdx].SlideIndices, slideIdx)
	pptxSyncSlidesOrderWithSections(p)
	return nil
}

// UpdateCustomShow 更新指定索引处自定义放映方案的名称与幻灯片索引列表
// 入参: idx 自定义放映0基索引, name 新方案名称（为空保持原名）, slideIndices 新的0基幻灯片索引列表
// 返回: error 参数非法或索引越界错误
func (p *Presentation) UpdateCustomShow(idx int, name string, slideIndices ...int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.CustomShows) {
		return fmt.Errorf("%w: custom show index %d out of [0,%d)", ErrOutOfRange, idx, len(p.CustomShows))
	}
	if name != "" {
		p.CustomShows[idx].Name = name
	}
	cp := make([]int, len(slideIndices))
	copy(cp, slideIndices)
	p.CustomShows[idx].SlideIndices = cp
	return nil
}
