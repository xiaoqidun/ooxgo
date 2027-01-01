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
	"context"
	"fmt"
	"math"
	"os"
	"slices"
	"sort"
	"strconv"
	"strings"
	"unicode"

	"github.com/xiaoqidun/gfxgo"
)

// 动态时间轴默认采样与路径变形常量
const (
	timelineDefaultMotionSamples = 32
	timelineMorphPathSamples     = 48
	timelineDefaultDurationMs    = 500.0
	timelineExprMaxDepth         = 64
	timelineFallbackParagraphCap = 65536
)

// SlideAnimationPresetInfo 描述单个PowerPoint动画预设的类别、编号、名称、行为种类、滤镜、默认方向与默认运动路径
type SlideAnimationPresetInfo struct {
	EffectClass      string
	PresetID         int
	Name             string
	Kind             string
	Filter           string
	DefaultDirection string
	DefaultPath      string
	AttrName         string
}

// SlideTimelineMotionSample 表示运动路径上的单个归一化采样点与进度参数
type SlideTimelineMotionSample struct {
	T float64
	X float64
	Y float64
}

// SlideTimelineKeyframe 表示时间轴属性轨道中的单个关键帧（含数值、公式与颜色）
type SlideTimelineKeyframe struct {
	Progress    float64
	Formula     string
	Value       string
	ValueType   string
	Numeric     float64
	HasNumeric  bool
	Color       *gfxgo.Color
	SchemeColor string
}

// SlideTimelineAttrTrack 表示针对单个属性的已编译关键帧曲线
type SlideTimelineAttrTrack struct {
	AttrName  string
	CalcMode  string
	ValueType string
	Keyframes []SlideTimelineKeyframe
}

// SlideTimelineTrigger 描述交互触发器（点击指定形状或命中媒体书签）及其关联轨道索引
type SlideTimelineTrigger struct {
	Kind          string
	Event         string
	TargetShapeID string
	MediaBookmark string
	TrackIndices  []int
}

// SlideTimelineTrack 表示已编译的单条对象或段落动画轨道
type SlideTimelineTrack struct {
	Index               int
	ClickStep           int
	ShapeID             string
	BuildTarget         string
	ParagraphStart      int
	ParagraphEnd        int
	HasParagraphRange   bool
	EffectClass         string
	PresetID            int
	PresetSubtype       int
	PresetName          string
	BehaviorKind        string
	Filter              string
	Direction           string
	Trigger             string
	TriggerEvent        string
	TriggerShapeID      string
	TriggerBookmark     string
	StartOffsetMs       float64
	DurationMs          float64
	Accel               float64
	Decel               float64
	AutoReverse         bool
	RepeatCount         float64
	RepeatIndefinite    bool
	Exclusive           bool
	AfterEffect         string
	DimColor            *gfxgo.Color
	ByX                 float64
	ByY                 float64
	Angle               float64
	FromColor           *gfxgo.Color
	TargetColor         *gfxgo.Color
	AttrTracks          []SlideTimelineAttrTrack
	MotionPath          string
	MotionOrigin        string
	MotionSamples       []SlideTimelineMotionSample
	EndConds            []SlideTimeCond
	BuildLevel          string
	BuildParagraphLevel int
	AnimateBackground   *bool
	ReverseOrder        bool
	AutoAdvanceMs       int
	HasAutoAdvance      bool
}

// SlideTimelineClickStep 表示单个点击步进（0为自动进场步，1..N为每次点击触发的并发或顺序轨道组）
type SlideTimelineClickStep struct {
	Step          int
	TrackIndices  []int
	DurationMs    float64
	AutoAdvance   bool
	AutoAdvanceMs int
}

// SlideTimeline 表示单张幻灯片编译后的完整确定性动态时间轴模型
type SlideTimeline struct {
	SlideName        string
	ClickSteps       []SlideTimelineClickStep
	Tracks           []SlideTimelineTrack
	Triggers         []SlideTimelineTrigger
	Transition       *SlideTransition
	BuildList        []SlideBuildEntry
	TimingRoot       *SlideTimeNode
	TotalSteps       int
	InitialHiddenIDs []string
	sortedMainOrder  []int
	sortedTrackCount int
}

// timelineEvalCache 保存单张幻灯片跨帧复用的预排序轨道、目标锚点键与初始隐藏集合
type timelineEvalCache struct {
	anchorBounds  map[string]gfxgo.Rect
	orderedMain   []int
	trackKeys     [][]string
	initialHidden []string
}

// timelineTargetState 保存时间轴求值期间单个目标锚点的瞬时可见性、几何变换、颜色与裁剪状态
type timelineTargetState struct {
	visible   bool
	dx        float64
	dy        float64
	scaleX    float64
	scaleY    float64
	rotDeg    float64
	opacity   float64
	clipPath  *gfxgo.Path
	colorTint *gfxgo.Color
	bounds    gfxgo.Rect
	hasBounds bool
}

// timelineExprParser 提供ECMA-376动画公式递归下降解析与求值状态
type timelineExprParser struct {
	src   string
	pos   int
	vars  map[string]float64
	depth int
	err   bool
}

// timelineMorphObject 保存Morph切换期间单个逻辑对象的分组图元、包围盒、旋转角、透明度与主路径信息
type timelineMorphObject struct {
	key              string
	shapeID          string
	objectName       string
	kind             string
	bounds           gfxgo.Rect
	hasBounds        bool
	localW           float64
	localH           float64
	localCenter      gfxgo.Point
	hasLocalSize     bool
	rotation         float64
	hasRotation      bool
	opacity          float64
	primaryColor     *gfxgo.Color
	primaryTextColor *gfxgo.Color
	text             string
	elems            []SceneElement
	singlePath       *ScenePath
	primaryPath      *ScenePath
	primaryIdx       int
	textElems        []SceneElement
}

// timelineMorphTextToken 保存Morph按词或按字拆分的单个可独立平移缩放变色文本单元
type timelineMorphTextToken struct {
	key     string
	text    string
	bounds  gfxgo.Rect
	base    SceneText
	elem    SceneElement
	matched bool
}

// timelinePathPoly 表示用于Morph路径变形重采样的单条闭合或开放折线
type timelinePathPoly struct {
	pts    []gfxgo.Point
	closed bool
}

// FindSlideAnimationPreset 按动画类别与预设编号查询内置150+PowerPoint动画预设元数据
// 入参: effectClass 动画类别(entr/exit/emph/path或其全称), presetID PowerPoint预设编号
// 返回: SlideAnimationPresetInfo 预设元数据, bool 是否命中内置预设表
func FindSlideAnimationPreset(effectClass string, presetID int) (SlideAnimationPresetInfo, bool) {
	cls := timelineNormalizeEffectClass(effectClass)
	if cls == "" || presetID <= 0 {
		return SlideAnimationPresetInfo{}, false
	}
	spec, ok := pptxAnimPresets[cls+":"+strconv.Itoa(presetID)]
	if !ok {
		return SlideAnimationPresetInfo{}, false
	}
	return SlideAnimationPresetInfo{
		EffectClass:      cls,
		PresetID:         presetID,
		Name:             spec.name,
		Kind:             spec.kind,
		Filter:           spec.filter,
		DefaultDirection: spec.defaultDir,
		DefaultPath:      spec.defaultPath,
		AttrName:         spec.attr,
	}, true
}

// ListSlideAnimationPresets 返回按类别与编号有序排列的全部内置动画预设元数据列表
// 返回: []SlideAnimationPresetInfo 完整内置动画预设切片
func ListSlideAnimationPresets() []SlideAnimationPresetInfo {
	out := make([]SlideAnimationPresetInfo, 0, len(pptxAnimPresets))
	for k, spec := range pptxAnimPresets {
		colon := strings.IndexByte(k, ':')
		if colon <= 0 {
			continue
		}
		cls := k[:colon]
		id, err := strconv.Atoi(k[colon+1:])
		if err != nil {
			continue
		}
		out = append(out, SlideAnimationPresetInfo{
			EffectClass:      cls,
			PresetID:         id,
			Name:             spec.name,
			Kind:             spec.kind,
			Filter:           spec.filter,
			DefaultDirection: spec.defaultDir,
			DefaultPath:      spec.defaultPath,
			AttrName:         spec.attr,
		})
	}
	sort.Slice(out, func(i, j int) bool {
		if out[i].EffectClass != out[j].EffectClass {
			return out[i].EffectClass < out[j].EffectClass
		}
		return out[i].PresetID < out[j].PresetID
	})
	return out
}

// timelineNormalizeEffectClass 将动画类别名规范化为ECMA-376标准短码entr/exit/emph/path
// 入参: cls 原始动画类别字符串
// 返回: string 规范化后的短码
func timelineNormalizeEffectClass(cls string) string {
	switch strings.ToLower(strings.TrimSpace(cls)) {
	case "entr", "entrance":
		return "entr"
	case "exit":
		return "exit"
	case "emph", "emphasis":
		return "emph"
	case "path", "motion":
		return "path"
	default:
		return ""
	}
}

// pptxInheritPlaceholderAnimations 按版式与母版占位符映射将继承的占位符动画与构建项重映射到当前幻灯片形状ID
// 入参: animations 当前幻灯片自身动画列表, buildList 当前幻灯片自身构建列表, slideElems 当前幻灯片已解析元素列表, layout 所属版式, master 所属母版
// 返回: []SlideAnimation 合并继承后的动画列表, []SlideBuildEntry 合并继承后的构建列表
func pptxInheritPlaceholderAnimations(animations []SlideAnimation, buildList []SlideBuildEntry, slideElems []*pptxResolvedElement, layout *pptxLayout, master *pptxMaster) ([]SlideAnimation, []SlideBuildEntry) {
	if len(slideElems) == 0 || (layout == nil && master == nil) {
		return animations, buildList
	}
	byTypeIdx := make(map[string]uint32, len(slideElems))
	byType := make(map[string]uint32, len(slideElems))
	byIdx := make(map[string]uint32, len(slideElems))
	var collectSlidePH func(list []*pptxResolvedElement)
	collectSlidePH = func(list []*pptxResolvedElement) {
		for _, el := range list {
			if el == nil {
				continue
			}
			m := el.model
			if m.ShapeID > 0 && (m.Placeholder != "" || m.PlaceholderIndex != "") {
				pt := strings.ToLower(strings.TrimSpace(m.Placeholder))
				pi := strings.TrimSpace(m.PlaceholderIndex)
				if pt != "" && pi != "" {
					byTypeIdx[pt+"#"+pi] = m.ShapeID
				}
				if pt != "" {
					if _, exists := byType[pt]; !exists {
						byType[pt] = m.ShapeID
					}
				}
				if pi != "" {
					if _, exists := byIdx[pi]; !exists {
						byIdx[pi] = m.ShapeID
					}
				}
			}
			if len(el.children) > 0 {
				collectSlidePH(el.children)
			}
		}
	}
	collectSlidePH(slideElems)
	if len(byTypeIdx) == 0 && len(byType) == 0 && len(byIdx) == 0 {
		return animations, buildList
	}
	hasOwnAnim := make(map[uint32]bool, len(animations))
	for _, a := range animations {
		if a.TargetShapeID > 0 {
			hasOwnAnim[a.TargetShapeID] = true
		}
	}
	hasOwnBld := make(map[uint32]bool, len(buildList))
	for _, b := range buildList {
		if b.ShapeID > 0 {
			hasOwnBld[b.ShapeID] = true
		}
	}
	buildIDMap := func(phs []*pptxRawElement) map[uint32]uint32 {
		m := make(map[uint32]uint32, len(phs))
		for _, ph := range phs {
			if ph == nil || !ph.hasPH {
				continue
			}
			srcID := pptxParseShapeID(ph.shapeID)
			if srcID == 0 {
				continue
			}
			pt := strings.ToLower(strings.TrimSpace(ph.phType))
			pi := strings.TrimSpace(ph.phIdx)
			var dstID uint32
			if pt != "" && pi != "" {
				dstID = byTypeIdx[pt+"#"+pi]
			}
			if dstID == 0 && pi != "" {
				dstID = byIdx[pi]
			}
			if dstID == 0 && pt != "" {
				dstID = byType[pt]
			}
			if dstID > 0 {
				m[srcID] = dstID
			}
		}
		return m
	}
	inheritedAnims := make([]SlideAnimation, 0)
	inheritedBlds := make([]SlideBuildEntry, 0)
	applySource := func(srcAnims []SlideAnimation, srcBlds []SlideBuildEntry, phs []*pptxRawElement) {
		if len(srcAnims) == 0 && len(srcBlds) == 0 {
			return
		}
		idMap := buildIDMap(phs)
		if len(idMap) == 0 {
			return
		}
		addedAnimTarget := make(map[uint32]bool)
		for _, a := range srcAnims {
			dstID, ok := idMap[a.TargetShapeID]
			if !ok || dstID == 0 || hasOwnAnim[dstID] {
				continue
			}
			cp := pptxCloneAnimations([]SlideAnimation{a})[0]
			cp.TargetShapeID = dstID
			if cp.TriggerShapeID > 0 {
				if trigDst, tok := idMap[cp.TriggerShapeID]; tok {
					cp.TriggerShapeID = trigDst
				}
			}
			cp.rawParXML = nil
			cp.origSnap = ""
			inheritedAnims = append(inheritedAnims, cp)
			addedAnimTarget[dstID] = true
		}
		for dstID := range addedAnimTarget {
			hasOwnAnim[dstID] = true
		}
		for _, b := range srcBlds {
			dstID, ok := idMap[b.ShapeID]
			if !ok || dstID == 0 || hasOwnBld[dstID] {
				continue
			}
			cp := b
			cp.ShapeID = dstID
			if b.AnimateBackground != nil {
				v := *b.AnimateBackground
				cp.AnimateBackground = &v
			}
			inheritedBlds = append(inheritedBlds, cp)
			hasOwnBld[dstID] = true
		}
	}
	if layout != nil {
		applySource(layout.animations, layout.buildList, layout.placeholders)
	}
	if master != nil {
		applySource(master.animations, master.buildList, master.placeholders)
	}
	if len(inheritedAnims) > 0 {
		animations = append(inheritedAnims, animations...)
	}
	if len(inheritedBlds) > 0 {
		buildList = append(inheritedBlds, buildList...)
	}
	return animations, buildList
}

// timelineParseRepeatCount 按ECMA-376千分比整数与浮点/indefinite规则解析repeatCount重复次数
// 入参: raw 原始repeatCount属性字符串
// 返回: float64 有效重复次数, bool 是否为无限重复
func timelineParseRepeatCount(raw string) (float64, bool) {
	rcStr := strings.TrimSpace(raw)
	if rcStr == "" {
		return 1.0, false
	}
	if strings.EqualFold(rcStr, "indefinite") {
		return 1.0, true
	}
	v, err := strconv.ParseFloat(rcStr, 64)
	if err != nil || !isFiniteFloat(v) || v <= 0 {
		return 1.0, false
	}
	if !strings.ContainsAny(rcStr, ".eE") && v >= 100.0 {
		v /= 1000.0
	}
	return v, false
}

// CompileSlideTimeline 将单张幻灯片的结构化动画、构建配置与切换配置编译为扁平有序的SlideTimeline时间轴模型
// 入参: slide 幻灯片模型指针
// 返回: *SlideTimeline 已编译动态时间轴模型
func CompileSlideTimeline(slide *Slide) *SlideTimeline {
	if slide == nil {
		return &SlideTimeline{}
	}
	tl := &SlideTimeline{
		SlideName:  slide.Name,
		Transition: pptxCloneTransition(slide.Transition),
		BuildList:  pptxCloneBuildList(slide.BuildList),
		TimingRoot: pptxCloneTimeNodePtr(slide.TimingRoot),
	}
	bldByShape := make(map[uint32]SlideBuildEntry, len(slide.BuildList))
	for _, b := range slide.BuildList {
		if b.ShapeID > 0 {
			if _, exists := bldByShape[b.ShapeID]; !exists {
				bldByShape[b.ShapeID] = b
			}
		}
	}
	trigMap := make(map[string]int)
	stepCursor := make(map[int]float64)
	stepLastStart := make(map[int]float64)
	stepMap := make(map[int]*SlideTimelineClickStep)
	ensureStep := func(step int) *SlideTimelineClickStep {
		st, ok := stepMap[step]
		if !ok {
			st = &SlideTimelineClickStep{Step: step}
			stepMap[step] = st
		}
		return st
	}
	curStep := 0
	hasAnyMain := false
	mainFirstClass := make(map[string]string)
	trigFirstClass := make(map[string]string)
	anchorKeySeen := make(map[string]bool)
	anchorKeyOrder := make([]string, 0)
	paraCounts := timelineCollectSlideParaCounts(slide)
	for _, anim := range slide.Animations {
		if anim.TargetShapeID == 0 {
			continue
		}
		cls := timelineNormalizeEffectClass(anim.EffectClass)
		if cls == "" {
			cls = "entr"
		}
		presetID := anim.PresetID
		if presetID <= 0 {
			switch cls {
			case "emph":
				if anim.ByX != 0 || anim.ByY != 0 {
					presetID = 6
				} else if anim.Angle != 0 {
					presetID = 8
				} else if anim.TargetColor != nil || anim.TargetSchemeColor != "" || anim.FromColor != nil {
					presetID = 19
				} else {
					presetID = 26
				}
			case "path":
				presetID = 1
			default:
				presetID = 10
			}
		}
		pInfo, hasPreset := FindSlideAnimationPreset(cls, presetID)
		behKind := pInfo.Kind
		filter := anim.Filter
		defDir := pInfo.DefaultDirection
		if !hasPreset {
			switch cls {
			case "emph":
				if anim.ByX != 0 || anim.ByY != 0 {
					behKind = "scale"
				} else if anim.Angle != 0 {
					behKind = "rot"
				} else if anim.TargetColor != nil || anim.FromColor != nil {
					behKind = "color"
				} else {
					behKind = "opacity"
				}
			case "path":
				behKind = "path"
			default:
				behKind = "filter"
				if filter == "" {
					filter = "fade"
				}
			}
		}
		if filter == "" {
			filter = pInfo.Filter
		}
		_, dirStr := pptxResolveAnimSubtypeAndDir(anim, filter, defDir)
		if idx := strings.IndexByte(filter, '('); idx > 0 {
			end := strings.IndexByte(filter[idx+1:], ')')
			if end > 0 && dirStr == "" {
				dirStr = filter[idx+1 : idx+1+end]
			}
			filter = filter[:idx]
		}
		durMs := float64(anim.DurationMs)
		if durMs <= 0 {
			if behKind == "appear" {
				durMs = 1
			} else {
				durMs = timelineDefaultDurationMs
			}
		}
		delayMs := math.Max(float64(anim.DelayMs), 0)
		repCount, repIndef := timelineParseRepeatCount(anim.RepeatCount)
		effDurMs := durMs
		if anim.AutoReverse {
			effDurMs *= 2.0
		}
		if !repIndef && repCount > 0 {
			effDurMs *= repCount
		}
		isTrig := anim.TriggerShapeID > 0 || anim.TriggerBookmark != "" || strings.EqualFold(strings.TrimSpace(anim.TriggerEvent), "onMediaBookmark")
		trackIdx := len(tl.Tracks)
		assignedStep := -1
		startOff := delayMs
		trigNorm := strings.ToLower(strings.TrimSpace(anim.Trigger))
		if !isTrig {
			switch trigNorm {
			case "withprev", "witheffect":
				if !hasAnyMain {
					curStep = 0
				}
				startOff = stepLastStart[curStep] + delayMs
			case "afterprev", "aftereffect":
				if !hasAnyMain {
					curStep = 0
				}
				startOff = stepCursor[curStep] + delayMs
			default:
				curStep++
				startOff = delayMs
				stepLastStart[curStep] = 0
				stepCursor[curStep] = 0
			}
			hasAnyMain = true
			assignedStep = curStep
			stepLastStart[curStep] = startOff
			endOff := startOff + effDurMs
			if endOff > stepCursor[curStep] {
				stepCursor[curStep] = endOff
			}
			st := ensureStep(curStep)
			st.TrackIndices = append(st.TrackIndices, trackIdx)
			if endOff > st.DurationMs {
				st.DurationMs = endOff
			}
		}
		buildTarget := "shape"
		if strings.EqualFold(strings.TrimSpace(anim.SubTargetType), "bg") {
			buildTarget = "bg"
		} else if anim.HasParagraphRange {
			buildTarget = "p:" + strconv.FormatUint(uint64(anim.ParagraphStart), 10)
		}
		bldEntry, hasBld := bldByShape[anim.TargetShapeID]
		bldLvl := anim.BuildLevel
		bldParaLvl := anim.BuildParagraphLevel
		animBg := anim.AnimateBackground
		revOrder := anim.ReverseOrder
		advAutoMs := anim.AutoAdvanceMs
		hasAdvAuto := anim.HasAutoAdvance
		if hasBld {
			if bldLvl == "" {
				bldLvl = bldEntry.Build
			}
			if bldParaLvl == 0 {
				bldParaLvl = bldEntry.BuildLevel
			}
			if animBg == nil && bldEntry.AnimateBackground != nil {
				v := *bldEntry.AnimateBackground
				animBg = &v
			}
			if !revOrder && bldEntry.Reverse {
				revOrder = true
			}
			if !hasAdvAuto && bldEntry.HasAutoAdvance {
				hasAdvAuto = true
				advAutoMs = bldEntry.AutoAdvanceMs
			}
		}
		if !isTrig && hasAdvAuto && assignedStep >= 0 {
			st := ensureStep(assignedStep)
			st.AutoAdvance = true
			st.AutoAdvanceMs = advAutoMs
		}
		motionPath := strings.TrimSpace(anim.PathData)
		if motionPath == "" && cls == "path" {
			motionPath = pInfo.DefaultPath
		}
		var motionSamples []SlideTimelineMotionSample
		if motionPath != "" {
			motionSamples = samplePPTXMotionPath(motionPath, timelineDefaultMotionSamples)
		}
		attrTracks := timelineCompileAttrTracks(anim)
		shapeIDStr := strconv.FormatUint(uint64(anim.TargetShapeID), 10)
		track := SlideTimelineTrack{
			Index:               trackIdx,
			ClickStep:           assignedStep,
			ShapeID:             shapeIDStr,
			BuildTarget:         buildTarget,
			ParagraphStart:      int(anim.ParagraphStart),
			ParagraphEnd:        int(anim.ParagraphEnd),
			HasParagraphRange:   anim.HasParagraphRange,
			EffectClass:         cls,
			PresetID:            presetID,
			PresetSubtype:       anim.PresetSubtype,
			PresetName:          pInfo.Name,
			BehaviorKind:        behKind,
			Filter:              filter,
			Direction:           dirStr,
			Trigger:             anim.Trigger,
			TriggerEvent:        anim.TriggerEvent,
			TriggerBookmark:     anim.TriggerBookmark,
			StartOffsetMs:       startOff,
			DurationMs:          durMs,
			Accel:               clamp01(anim.Accel),
			Decel:               clamp01(anim.Decel),
			AutoReverse:         anim.AutoReverse,
			RepeatCount:         repCount,
			RepeatIndefinite:    repIndef,
			Exclusive:           anim.Exclusive,
			AfterEffect:         strings.ToLower(strings.TrimSpace(anim.AfterEffect)),
			DimColor:            cloneColorPtr(anim.DimColor),
			ByX:                 anim.ByX,
			ByY:                 anim.ByY,
			Angle:               anim.Angle,
			FromColor:           cloneColorPtr(anim.FromColor),
			TargetColor:         cloneColorPtr(anim.TargetColor),
			AttrTracks:          attrTracks,
			MotionPath:          motionPath,
			MotionOrigin:        anim.MotionOrigin,
			MotionSamples:       motionSamples,
			EndConds:            append([]SlideTimeCond(nil), anim.EndConds...),
			BuildLevel:          bldLvl,
			BuildParagraphLevel: bldParaLvl,
			AnimateBackground:   animBg,
			ReverseOrder:        revOrder,
			AutoAdvanceMs:       advAutoMs,
			HasAutoAdvance:      hasAdvAuto,
		}
		if anim.TriggerShapeID > 0 {
			track.TriggerShapeID = strconv.FormatUint(uint64(anim.TriggerShapeID), 10)
		}
		tl.Tracks = append(tl.Tracks, track)
		if isTrig {
			trigKind := "shapeClick"
			trigEvt := anim.TriggerEvent
			if anim.TriggerBookmark != "" || strings.EqualFold(trigEvt, "onMediaBookmark") {
				trigKind = "mediaBookmark"
				trigEvt = "onMediaBookmark"
			} else if trigEvt == "" {
				trigEvt = "onClick"
			}
			tKey := trigKind + "|" + track.TriggerShapeID + "|" + anim.TriggerBookmark
			tIdx, exists := trigMap[tKey]
			if !exists {
				tIdx = len(tl.Triggers)
				trigMap[tKey] = tIdx
				tl.Triggers = append(tl.Triggers, SlideTimelineTrigger{
					Kind:          trigKind,
					Event:         trigEvt,
					TargetShapeID: track.TriggerShapeID,
					MediaBookmark: anim.TriggerBookmark,
				})
			}
			tl.Triggers[tIdx].TrackIndices = append(tl.Triggers[tIdx].TrackIndices, trackIdx)
		}
		for _, anchorKey := range timelineTrackAnchorKeysWithCounts(track, paraCounts) {
			if !anchorKeySeen[anchorKey] {
				anchorKeySeen[anchorKey] = true
				anchorKeyOrder = append(anchorKeyOrder, anchorKey)
			}
			if !isTrig {
				if _, seen := mainFirstClass[anchorKey]; !seen {
					mainFirstClass[anchorKey] = cls
				}
			} else if _, seen := trigFirstClass[anchorKey]; !seen {
				trigFirstClass[anchorKey] = cls
			}
		}
	}
	for _, anchorKey := range anchorKeyOrder {
		if cls, ok := mainFirstClass[anchorKey]; ok {
			if cls == "entr" {
				tl.InitialHiddenIDs = append(tl.InitialHiddenIDs, anchorKey)
			}
		} else if trigFirstClass[anchorKey] == "entr" {
			tl.InitialHiddenIDs = append(tl.InitialHiddenIDs, anchorKey)
		}
	}
	if len(stepMap) > 0 {
		keys := make([]int, 0, len(stepMap))
		for k := range stepMap {
			keys = append(keys, k)
		}
		sort.Ints(keys)
		tl.ClickSteps = make([]SlideTimelineClickStep, 0, len(keys))
		maxStep := 0
		for _, k := range keys {
			tl.ClickSteps = append(tl.ClickSteps, *stepMap[k])
			if k > maxStep {
				maxStep = k
			}
		}
		tl.TotalSteps = maxStep
	}
	tl.sortedMainOrder = timelineComputeSortedMainOrder(tl.Tracks)
	tl.sortedTrackCount = len(tl.Tracks)
	return tl
}

// timelineComputeSortedMainOrder 按(ClickStep,StartOffsetMs)稳定预排序全部主时间轴轨道下标
// 入参: tracks 已编译轨道切片
// 返回: []int 排序后的主时间轴轨道下标切片
func timelineComputeSortedMainOrder(tracks []SlideTimelineTrack) []int {
	ordered := make([]int, 0, len(tracks))
	for ti, tr := range tracks {
		if tr.ClickStep >= 0 {
			ordered = append(ordered, ti)
		}
	}
	sort.SliceStable(ordered, func(i, j int) bool {
		a, b := tracks[ordered[i]], tracks[ordered[j]]
		if a.ClickStep != b.ClickStep {
			return a.ClickStep < b.ClickStep
		}
		sa, sb := a.StartOffsetMs, b.StartOffsetMs
		if !isFiniteFloat(sa) || sa < 0 {
			sa = 0
		}
		if !isFiniteFloat(sb) || sb < 0 {
			sb = 0
		}
		return sa < sb
	})
	return ordered
}

// timelineResolveSortedMainOrder 复用或按需重建按(ClickStep,StartOffsetMs)排序的主时间轴轨道下标列表
// 入参: tl 已编译时间轴
// 返回: []int 有序主时间轴轨道下标切片
func timelineResolveSortedMainOrder(tl *SlideTimeline) []int {
	if tl == nil {
		return nil
	}
	if tl.sortedTrackCount == len(tl.Tracks) && tl.sortedMainOrder != nil {
		valid := true
		prevStep := -1
		prevOff := -1.0
		for _, idx := range tl.sortedMainOrder {
			if idx < 0 || idx >= len(tl.Tracks) {
				valid = false
				break
			}
			tr := tl.Tracks[idx]
			if tr.ClickStep < 0 {
				valid = false
				break
			}
			off := tr.StartOffsetMs
			if !isFiniteFloat(off) || off < 0 {
				off = 0
			}
			if tr.ClickStep < prevStep || (tr.ClickStep == prevStep && off < prevOff) {
				valid = false
				break
			}
			prevStep, prevOff = tr.ClickStep, off
		}
		if valid {
			return tl.sortedMainOrder
		}
	}
	return timelineComputeSortedMainOrder(tl.Tracks)
}

// timelineBuildEvalCache 为多帧序列求值预建锚点包围盒、预排序主轨道、目标键切片与有效初始隐藏列表
// 入参: baseScene 基础静态页面场景, tl 已编译时间轴
// 返回: *timelineEvalCache 可跨帧复用的求值缓存
func timelineBuildEvalCache(baseScene *PageScene, tl *SlideTimeline) *timelineEvalCache {
	if baseScene == nil || tl == nil {
		return nil
	}
	anchorBounds := timelineCollectAnchorBounds(baseScene.Elements)
	orderedMain := timelineResolveSortedMainOrder(tl)
	trackKeys := make([][]string, len(tl.Tracks))
	mainEntrKeys := make(map[string]bool)
	trigEntrKeys := make(map[string]bool)
	for ti, tr := range tl.Tracks {
		keys := timelineResolveTrackTargets(tr, anchorBounds)
		trackKeys[ti] = keys
		if tr.EffectClass != "entr" {
			continue
		}
		targetSet := trigEntrKeys
		if tr.ClickStep >= 0 {
			targetSet = mainEntrKeys
		}
		for _, k := range keys {
			targetSet[k] = true
		}
	}
	var initialHidden []string
	if len(tl.InitialHiddenIDs) > 0 {
		initialHidden = make([]string, 0, len(tl.InitialHiddenIDs))
		for _, hiddenKey := range tl.InitialHiddenIDs {
			if trigEntrKeys[hiddenKey] && !mainEntrKeys[hiddenKey] {
				continue
			}
			initialHidden = append(initialHidden, hiddenKey)
		}
	}
	return &timelineEvalCache{
		anchorBounds:  anchorBounds,
		orderedMain:   orderedMain,
		trackKeys:     trackKeys,
		initialHidden: initialHidden,
	}
}

// timelineExpandBuildSteps 根据已编译时间轴将单帧基础场景按步进展开为多帧静态场景（跨帧复用预排序与锚点缓存防重复计算）
// 入参: baseScene 基础静态页面场景, tl 已编译动态时间轴
// 返回: []*PageScene 按步进终态展开的页面场景切片
func timelineExpandBuildSteps(baseScene *PageScene, tl *SlideTimeline) []*PageScene {
	if baseScene == nil {
		return nil
	}
	if tl == nil || (tl.TotalSteps == 0 && len(tl.InitialHiddenIDs) == 0 && len(tl.Tracks) == 0) {
		out := &PageScene{
			Index:      baseScene.Index,
			Width:      baseScene.Width,
			Height:     baseScene.Height,
			Background: baseScene.Background,
			Elements:   append([]SceneElement(nil), baseScene.Elements...),
			Links:      baseScene.Links,
			Tables:     baseScene.Tables,
		}
		return []*PageScene{out}
	}
	stepDur := make(map[int]float64, len(tl.ClickSteps))
	for _, cs := range tl.ClickSteps {
		if isFiniteFloat(cs.DurationMs) && cs.DurationMs > 0 {
			stepDur[cs.Step] = cs.DurationMs
		}
	}
	evalCache := timelineBuildEvalCache(baseScene, tl)
	frames := make([]*PageScene, 0, tl.TotalSteps+1)
	for s := 0; s <= tl.TotalSteps; s++ {
		endMs := stepDur[s] + 1.0
		if !isFiniteFloat(endMs) || endMs < 1.0 {
			endMs = 1.0
		}
		frame := timelineEvaluateSlideAt(baseScene, tl, s, endMs, true, evalCache)
		frames = append(frames, frame)
	}
	return frames
}

// EvaluateSlideAt 按指定点击步进与步内流逝时间求值幻灯片瞬时可见性、变换矩阵、不透明度、颜色与裁剪状态
// 入参: baseScene 基础静态页面场景, tl 已编译幻灯片时间轴, step 目标点击步进(0起), elapsedMs 当前步进内已流逝毫秒数
// 返回: *PageScene 求值后的独立瞬时页面场景副本
func EvaluateSlideAt(baseScene *PageScene, tl *SlideTimeline, step int, elapsedMs float64) *PageScene {
	return timelineEvaluateSlideAt(baseScene, tl, step, elapsedMs, false, nil)
}

// timelineEvaluateSlideAt 在给定步进与毫秒时刻求值页面瞬时场景，支持共享不可变静止图元并复用预排序轨道与锚点缓存
// 入参: baseScene 基础静态页面场景, tl 已编译时间轴, step 目标步进, elapsedMs 步内毫秒数, shareImmutable 为true时复用未改动静态图元, evalCache 可选跨帧求值缓存
// 返回: *PageScene 求值后的页面场景
func timelineEvaluateSlideAt(baseScene *PageScene, tl *SlideTimeline, step int, elapsedMs float64, shareImmutable bool, evalCache *timelineEvalCache) *PageScene {
	if baseScene == nil {
		return nil
	}
	if tl == nil || len(tl.Tracks) == 0 {
		if shareImmutable {
			return &PageScene{
				Index:      baseScene.Index,
				Width:      baseScene.Width,
				Height:     baseScene.Height,
				Background: baseScene.Background,
				Elements:   append([]SceneElement(nil), baseScene.Elements...),
				Links:      baseScene.Links,
				Tables:     baseScene.Tables,
			}
		}
		return clonePageSceneWithFontBlobs(baseScene, nil)
	}
	if step < 0 {
		step = 0
	}
	if !isFiniteFloat(elapsedMs) || elapsedMs < 0 {
		elapsedMs = 0
	}
	pageW := baseScene.Width
	pageH := baseScene.Height
	if !isFiniteFloat(pageW) || pageW <= 0 {
		pageW = 720
	}
	if !isFiniteFloat(pageH) || pageH <= 0 {
		pageH = 540
	}
	if evalCache == nil {
		evalCache = timelineBuildEvalCache(baseScene, tl)
	}
	anchorBounds := evalCache.anchorBounds
	states := make(map[string]*timelineTargetState, len(anchorBounds)+len(tl.Tracks))
	getState := func(key string) *timelineTargetState {
		st, ok := states[key]
		if !ok {
			st = &timelineTargetState{
				visible: true,
				scaleX:  1,
				scaleY:  1,
				opacity: 1,
			}
			if b, bok := anchorBounds[key]; bok {
				st.bounds = b
				st.hasBounds = true
			}
			states[key] = st
		}
		return st
	}
	for _, hiddenKey := range evalCache.initialHidden {
		st := getState(hiddenKey)
		st.visible = false
	}
	for _, ti := range evalCache.orderedMain {
		tr := tl.Tracks[ti]
		if tr.ClickStep > step {
			break
		}
		keys := evalCache.trackKeys[ti]
		for _, key := range keys {
			st := getState(key)
			if tr.ClickStep < step {
				timelineApplyTrackState(st, tr, 1.0, true, pageW, pageH)
			} else {
				startOff := tr.StartOffsetMs
				if !isFiniteFloat(startOff) || startOff < 0 {
					startOff = 0
				}
				if elapsedMs < startOff {
					continue
				}
				localMs := elapsedMs - startOff
				p, done := timelineEvalTrackProgress(tr, localMs)
				timelineApplyTrackState(st, tr, p, done, pageW, pageH)
			}
		}
	}
	out := &PageScene{
		Index:      baseScene.Index,
		Width:      baseScene.Width,
		Height:     baseScene.Height,
		Background: baseScene.Background,
	}
	if shareImmutable {
		out.Links = baseScene.Links
		out.Tables = baseScene.Tables
	} else {
		if baseScene.Links != nil {
			out.Links = make([]SceneLink, len(baseScene.Links))
			copy(out.Links, baseScene.Links)
		}
		if baseScene.Tables != nil {
			out.Tables = make([]SceneTable, len(baseScene.Tables))
			for i, tb := range baseScene.Tables {
				ctb := tb
				if tb.ColWidths != nil {
					ctb.ColWidths = append([]float64(nil), tb.ColWidths...)
				}
				if tb.RowHeights != nil {
					ctb.RowHeights = append([]float64(nil), tb.RowHeights...)
				}
				if tb.Cells != nil {
					cells := make([]SceneTableCell, len(tb.Cells))
					for ci, cell := range tb.Cells {
						cc := cell
						cc.Background = cloneColorPtr(cell.Background)
						for bi := 0; bi < 4; bi++ {
							cc.Borders[bi] = cloneSceneStrokePtr(cell.Borders[bi])
						}
						cells[ci] = cc
					}
					ctb.Cells = cells
				}
				out.Tables[i] = ctb
			}
		}
	}
	cloneElem := func(el SceneElement) SceneElement {
		if shareImmutable {
			return el
		}
		cel := SceneElement{
			Kind:           el.Kind,
			SourceRef:      el.SourceRef,
			ShapeID:        el.ShapeID,
			ObjectName:     el.ObjectName,
			ParagraphIndex: el.ParagraphIndex,
			BuildTarget:    el.BuildTarget,
			BlendMode:      el.BlendMode,
		}
		switch el.Kind {
		case SceneElementPath:
			cel.Path = cloneScenePathPtr(el.Path)
		case SceneElementText:
			cel.Text = cloneSceneTextPtrInto(nil, el.Text, nil)
		case SceneElementImage:
			cel.Image = cloneSceneImagePtr(el.Image)
		case SceneElementClipPush:
			cel.Clip = cloneSceneClipPtr(el.Clip)
		case SceneElementGroupPush:
			cel.Group = cloneSceneGroupPtr(el.Group)
		}
		return cel
	}
	newElems := make([]SceneElement, 0, len(baseScene.Elements)+16)
	groupMat := gfxgo.Identity()
	matStack := make([]gfxgo.Matrix, 0, 8)
	for _, srcEl := range baseScene.Elements {
		switch srcEl.Kind {
		case SceneElementGroupPush:
			matStack = append(matStack, groupMat)
			if srcEl.Group != nil && !srcEl.Group.Matrix.IsZero() && !srcEl.Group.Matrix.IsIdentity() && srcEl.Group.Matrix.Finite() {
				nextMat := groupMat.Mul(srcEl.Group.Matrix)
				if nextMat.Finite() {
					groupMat = nextMat
				}
			}
			newElems = append(newElems, cloneElem(srcEl))
			continue
		case SceneElementGroupPop:
			if len(matStack) > 0 {
				groupMat = matStack[len(matStack)-1]
				matStack = matStack[:len(matStack)-1]
			}
			newElems = append(newElems, srcEl)
			continue
		case SceneElementClipPush, SceneElementClipPop:
			newElems = append(newElems, cloneElem(srcEl))
			continue
		}
		st := timelineMatchElementState(srcEl, states)
		if st == nil {
			newElems = append(newElems, cloneElem(srcEl))
			continue
		}
		op := st.opacity
		if !isFiniteFloat(op) {
			op = 1
		}
		if !st.visible || op <= 1e-4 {
			continue
		}
		el := cloneElem(srcEl)
		if st.colorTint != nil {
			timelineApplyColorTintToElement(&el, *st.colorTint)
		}
		worldAnimMat := timelineBuildTargetMatrix(st)
		localAnimMat := worldAnimMat
		if !worldAnimMat.IsZero() && !worldAnimMat.IsIdentity() && !groupMat.IsIdentity() {
			if invGroupMat, ok := groupMat.Invert(); ok && invGroupMat.Finite() {
				converted := invGroupMat.Mul(worldAnimMat).Mul(groupMat)
				if converted.Finite() {
					localAnimMat = converted
				}
			}
		}
		if !localAnimMat.Finite() {
			localAnimMat = gfxgo.Identity()
		}
		hasMat := !localAnimMat.IsZero() && !localAnimMat.IsIdentity()
		hasOp := op < 1.0-1e-4
		hasClip := st.clipPath != nil && !st.clipPath.Empty()
		if hasClip {
			clipMat := gfxgo.Identity()
			if !groupMat.IsIdentity() {
				if invGroupMat, ok := groupMat.Invert(); ok && invGroupMat.Finite() {
					clipMat = invGroupMat
				}
			}
			newElems = append(newElems, SceneElement{
				Kind: SceneElementClipPush,
				Clip: &SceneClip{Path: *st.clipPath, Rule: gfxgo.FillNonZero, Matrix: clipMat},
			})
		}
		if hasMat || hasOp {
			effOp := clamp01(op)
			if effOp <= 0 {
				effOp = 1
			}
			grpMat := localAnimMat
			if grpMat.IsZero() {
				grpMat = gfxgo.Identity()
			}
			newElems = append(newElems, SceneElement{
				Kind:  SceneElementGroupPush,
				Group: &SceneGroup{Opacity: effOp, BlendMode: gfxgo.BlendNormal, Isolated: hasOp, Matrix: grpMat},
			})
		}
		newElems = append(newElems, el)
		if hasMat || hasOp {
			newElems = append(newElems, SceneElement{Kind: SceneElementGroupPop})
		}
		if hasClip {
			newElems = append(newElems, SceneElement{Kind: SceneElementClipPop})
		}
	}
	out.Elements = newElems
	return out
}

// EvaluateSlideTransition 按指定切换配置与归一化进度合成两页之间的过渡帧（支持标准切换与Morph对象/词/字平滑切换）
// 入参: fromScene 切出源页面场景, toScene 切入目标页面场景, tr 幻灯片切换配置, progress 归一化进度[0,1]
// 返回: *PageScene 合成后的独立过渡页面场景
func EvaluateSlideTransition(fromScene, toScene *PageScene, tr *SlideTransition, progress float64) *PageScene {
	if !isFiniteFloat(progress) {
		progress = 0
	}
	p := clamp01(progress)
	if fromScene == nil && toScene == nil {
		return nil
	}
	if fromScene == nil {
		return clonePageSceneWithFontBlobs(toScene, nil)
	}
	if toScene == nil {
		return clonePageSceneWithFontBlobs(fromScene, nil)
	}
	if p <= 0 {
		return clonePageSceneWithFontBlobs(fromScene, nil)
	}
	if p >= 1 {
		return clonePageSceneWithFontBlobs(toScene, nil)
	}
	w := toScene.Width
	h := toScene.Height
	if w <= 0 {
		w = fromScene.Width
	}
	if h <= 0 {
		h = fromScene.Height
	}
	if w <= 0 {
		w = 720
	}
	if h <= 0 {
		h = 540
	}
	trType := "fade"
	if tr != nil {
		rawType := strings.ToLower(strings.TrimSpace(tr.Type))
		rawPreset := strings.ToLower(strings.TrimSpace(tr.Preset))
		if (rawType == "" || rawType == "prsttrans" || rawType == "p15:prsttrans") && rawPreset != "" {
			trType = rawPreset
		} else if rawType != "" {
			trType = rawType
		}
	}
	if trType == "morph" {
		opt := "byobject"
		if tr != nil && strings.TrimSpace(tr.MorphOption) != "" {
			opt = strings.ToLower(strings.TrimSpace(tr.MorphOption))
		}
		return timelineEvaluateMorphTransition(fromScene, toScene, opt, p, w, h)
	}
	out := &PageScene{
		Index:      toScene.Index,
		Width:      w,
		Height:     h,
		Background: lerpColor(fromScene.Background, toScene.Background, p),
	}
	pageRect := gfxgo.RectXYWH(0, 0, w, h)
	fromCP := clonePageSceneWithFontBlobs(fromScene, nil)
	toCP := clonePageSceneWithFontBlobs(toScene, nil)
	appendSceneLayer := func(dst *PageScene, src *PageScene, mat gfxgo.Matrix, opacity float64, clip *gfxgo.Path) {
		if src == nil || opacity <= 1e-4 {
			return
		}
		if clip != nil && !clip.Empty() {
			dst.Elements = append(dst.Elements, SceneElement{
				Kind: SceneElementClipPush,
				Clip: &SceneClip{Path: *clip, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()},
			})
		}
		needGrp := (!mat.IsZero() && !mat.IsIdentity()) || opacity < 1.0-1e-4
		if needGrp {
			gm := mat
			if gm.IsZero() {
				gm = gfxgo.Identity()
			}
			dst.Elements = append(dst.Elements, SceneElement{
				Kind:  SceneElementGroupPush,
				Group: &SceneGroup{Opacity: clamp01(opacity), BlendMode: gfxgo.BlendNormal, Isolated: opacity < 1.0-1e-4, Matrix: gm},
			})
		}
		if src.Background.A > 0 {
			var pb gfxgo.PathBuilder
			pb.AddRect(gfxgo.RectXYWH(0, 0, src.Width, src.Height))
			dst.Elements = append(dst.Elements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(src.Background), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
		dst.Elements = append(dst.Elements, src.Elements...)
		if needGrp {
			dst.Elements = append(dst.Elements, SceneElement{Kind: SceneElementGroupPop})
		}
		if clip != nil && !clip.Empty() {
			dst.Elements = append(dst.Elements, SceneElement{Kind: SceneElementClipPop})
		}
	}
	dir := ""
	thruBlk := false
	spokes := 1
	splitDir := ""
	zoomDir := "in"
	if tr != nil {
		dir = strings.ToLower(strings.TrimSpace(tr.Direction))
		if tr.ThroughBlack != nil {
			thruBlk = *tr.ThroughBlack
		}
		if tr.WheelSpokes > 0 {
			spokes = tr.WheelSpokes
		}
		splitDir = strings.ToLower(strings.TrimSpace(tr.SplitDirection))
		if strings.TrimSpace(tr.ZoomDirection) != "" {
			zoomDir = strings.ToLower(strings.TrimSpace(tr.ZoomDirection))
		}
	}
	switch trType {
	case "cut":
		if thruBlk {
			out.Background = gfxgo.Black
			if p < 0.5 {
				appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
			} else {
				appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, nil)
			}
			return out
		}
		return toCP
	case "push":
		fx, fy, tx, ty := timelineSlideVector(dir, w, h, p)
		appendSceneLayer(out, fromCP, gfxgo.Translate(fx, fy), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Translate(tx, ty), 1.0, nil)
		return out
	case "cover", "pull":
		_, _, tx, ty := timelineSlideVector(dir, w, h, p)
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Translate(tx, ty), 1.0, nil)
		return out
	case "uncover":
		fx, fy, _, _ := timelineSlideVector(dir, w, h, p)
		appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, fromCP, gfxgo.Translate(fx, fy), 1.0, nil)
		return out
	case "zoom":
		cx, cy := w*0.5, h*0.5
		if zoomDir == "out" {
			sc := math.Max(1.0-p, 0.01)
			m := gfxgo.Translate(cx, cy).Mul(gfxgo.Scale(sc, sc)).Mul(gfxgo.Translate(-cx, -cy))
			appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, nil)
			appendSceneLayer(out, fromCP, m, 1.0-p, nil)
			return out
		}
		sc := math.Max(p, 0.01)
		m := gfxgo.Translate(cx, cy).Mul(gfxgo.Scale(sc, sc)).Mul(gfxgo.Translate(-cx, -cy))
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, m, p, nil)
		return out
	case "pagecurlsingle", "pagecurldouble", "peeloff":
		wipeDir := dir
		if wipeDir == "" {
			wipeDir = "l"
		}
		clipPath := timelineBuildFilterClipPath("wipe", wipeDir, p, pageRect, false)
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, &clipPath)
		return out
	case "curtains", "doors", "window":
		filterDir := "outVertical"
		if dir == "horz" || dir == "horizontal" {
			filterDir = "outHorizontal"
		}
		clipPath := timelineBuildFilterClipPath("barn", filterDir, p, pageRect, false)
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, &clipPath)
		return out
	case "drape", "fallover", "wind", "airplane", "origami", "pan", "conveyor", "gallery":
		slideDir := dir
		if slideDir == "" {
			if trType == "fallover" {
				slideDir = "d"
			} else {
				slideDir = "l"
			}
		}
		fx, fy, tx, ty := timelineSlideVector(slideDir, w, h, p)
		appendSceneLayer(out, fromCP, gfxgo.Translate(fx, fy), 1.0-p*0.35, nil)
		appendSceneLayer(out, toCP, gfxgo.Translate(tx, ty), 1.0, nil)
		return out
	case "crush", "fracture", "shred", "vortex", "honeycomb", "glitter", "dissolve", "prestige":
		clipPath := timelineBuildFilterClipPath("checkerboard", dir, p, pageRect, false)
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, &clipPath)
		return out
	case "wipe", "blinds", "checker", "checkerboard", "comb", "strips", "wedge", "wheel", "wheelreverse", "circle", "diamond", "plus", "split", "box", "randombar":
		filterName := trType
		filterDir := dir
		if filterName == "checker" {
			filterName = "checkerboard"
		}
		if filterName == "comb" {
			filterName = "blinds"
		}
		if filterName == "wheelreverse" {
			filterName = "wheel"
		}
		if filterName == "split" {
			filterName = "barn"
			if splitDir == "in" {
				if dir == "horz" || dir == "horizontal" {
					filterDir = "inHorizontal"
				} else {
					filterDir = "inVertical"
				}
			} else if dir == "horz" || dir == "horizontal" {
				filterDir = "outHorizontal"
			} else {
				filterDir = "outVertical"
			}
		}
		if filterName == "wheel" && filterDir == "" {
			filterDir = strconv.Itoa(spokes)
		}
		clipPath := timelineBuildFilterClipPath(filterName, filterDir, p, pageRect, false)
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Identity(), 1.0, &clipPath)
		return out
	default:
		if thruBlk {
			out.Background = gfxgo.Black
			if p < 0.5 {
				appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0-p*2.0, nil)
			} else {
				appendSceneLayer(out, toCP, gfxgo.Identity(), (p-0.5)*2.0, nil)
			}
			return out
		}
		appendSceneLayer(out, fromCP, gfxgo.Identity(), 1.0, nil)
		appendSceneLayer(out, toCP, gfxgo.Identity(), p, nil)
		return out
	}
}

// timelineEvaluateMorphTransition 实现PowerPoint Morph平滑切换（支持!!name强制匹配与byObject/byWord/byChar插值）
// 入参: fromScene 源页面场景, toScene 目标页面场景, morphOpt Morph粒度(byobject/byword/bychar), progress 进度[0,1], w/h 页面尺寸pt
// 返回: *PageScene 平滑插值后的页面场景
func timelineEvaluateMorphTransition(fromScene, toScene *PageScene, morphOpt string, progress, w, h float64) *PageScene {
	ep := progress * progress * (3.0 - 2.0*progress)
	out := &PageScene{
		Index:      toScene.Index,
		Width:      w,
		Height:     h,
		Background: lerpColor(fromScene.Background, toScene.Background, ep),
	}
	fromCP := clonePageSceneWithFontBlobs(fromScene, nil)
	toCP := clonePageSceneWithFontBlobs(toScene, nil)
	fromBg, fromObjs := timelineExtractMorphObjects(fromCP.Elements)
	toBg, toObjs := timelineExtractMorphObjects(toCP.Elements)
	if len(fromBg) > 0 && 1.0-ep > 1e-4 {
		timelineAppendOpacityWrappedElems(&out.Elements, fromBg, gfxgo.Identity(), 1.0-ep)
	}
	if len(toBg) > 0 && ep > 1e-4 {
		timelineAppendOpacityWrappedElems(&out.Elements, toBg, gfxgo.Identity(), ep)
	}
	usedFrom := make([]bool, len(fromObjs))
	usedTo := make([]bool, len(toObjs))
	type morphPair struct {
		fi int
		ti int
	}
	pairs := make([]morphPair, 0, min(len(fromObjs), len(toObjs)))
	for ti := range toObjs {
		tn := strings.TrimSpace(toObjs[ti].objectName)
		if !strings.HasPrefix(tn, "!!") {
			continue
		}
		for fi := range fromObjs {
			if usedFrom[fi] {
				continue
			}
			if strings.EqualFold(strings.TrimSpace(fromObjs[fi].objectName), tn) {
				usedFrom[fi] = true
				usedTo[ti] = true
				pairs = append(pairs, morphPair{fi: fi, ti: ti})
				break
			}
		}
	}
	for ti := range toObjs {
		if usedTo[ti] {
			continue
		}
		tn := strings.TrimSpace(toObjs[ti].objectName)
		for fi := range fromObjs {
			if usedFrom[fi] || fromObjs[fi].kind != toObjs[ti].kind {
				continue
			}
			if (tn != "" && strings.EqualFold(strings.TrimSpace(fromObjs[fi].objectName), tn)) || (toObjs[ti].shapeID != "" && fromObjs[fi].shapeID == toObjs[ti].shapeID) {
				usedFrom[fi] = true
				usedTo[ti] = true
				pairs = append(pairs, morphPair{fi: fi, ti: ti})
				break
			}
		}
	}
	for ti := range toObjs {
		if usedTo[ti] {
			continue
		}
		bestFI := -1
		bestScore := math.MaxFloat64
		for fi := range fromObjs {
			if usedFrom[fi] || fromObjs[fi].kind != toObjs[ti].kind {
				continue
			}
			dist := 0.0
			if fromObjs[fi].hasBounds && toObjs[ti].hasBounds {
				dist = fromObjs[fi].bounds.Center().Dist(toObjs[ti].bounds.Center())
			}
			if toObjs[ti].text != "" && fromObjs[fi].text == toObjs[ti].text {
				dist *= 0.1
			}
			if dist < bestScore {
				bestScore = dist
				bestFI = fi
			}
		}
		if bestFI >= 0 {
			usedFrom[bestFI] = true
			usedTo[ti] = true
			pairs = append(pairs, morphPair{fi: bestFI, ti: ti})
		}
	}
	for fi := range fromObjs {
		if !usedFrom[fi] && 1.0-ep > 1e-4 {
			timelineAppendOpacityWrappedElems(&out.Elements, fromObjs[fi].elems, gfxgo.Identity(), 1.0-ep)
		}
	}
	for _, pr := range pairs {
		fo := fromObjs[pr.fi]
		to := toObjs[pr.ti]
		timelineEmitMorphedPair(&out.Elements, fo, to, morphOpt, ep)
	}
	for ti := range toObjs {
		if !usedTo[ti] && ep > 1e-4 {
			timelineAppendOpacityWrappedElems(&out.Elements, toObjs[ti].elems, gfxgo.Identity(), ep)
		}
	}
	return out
}

// timelineEmitMorphedPair 为已配对的一对Morph对象生成同拓扑路径形变、旋转缩放矩阵过渡、颜色画刷插值或LCS词/字级飞移图元
// 入参: dst 输出图元切片指针, fo 源对象, to 目标对象, morphOpt Morph模式, ep 缓动进度[0,1]
func timelineEmitMorphedPair(dst *[]SceneElement, fo, to timelineMorphObject, morphOpt string, ep float64) {
	hasTextPair := len(fo.textElems) > 0 && len(to.textElems) > 0
	if (morphOpt == "byword" || morphOpt == "bychar") && hasTextPair {
		foNonText := timelineFilterNonTextElems(fo.elems)
		toNonText := timelineFilterNonTextElems(to.elems)
		if fo.primaryPath != nil && to.primaryPath != nil && len(foNonText) == 1 && len(toNonText) == 1 {
			if morphedEl, ok := timelineBuildMorphedPathElem(fo.primaryPath, to.primaryPath, toNonText[0], ep); ok {
				*dst = append(*dst, morphedEl)
			} else {
				matFrom, matTo := timelineComputeMorphMatricesWithRot(fo, to, ep)
				if 1.0-ep > 1e-4 {
					timelineAppendOpacityWrappedElems(dst, foNonText, matFrom, 1.0-ep)
				}
				if ep > 1e-4 {
					timelineAppendOpacityWrappedElems(dst, toNonText, matTo, ep)
				}
			}
		} else if len(foNonText) > 0 || len(toNonText) > 0 {
			matFrom, matTo := timelineComputeMorphMatricesWithRot(fo, to, ep)
			if len(foNonText) > 0 && 1.0-ep > 1e-4 {
				timelineAppendOpacityWrappedElems(dst, foNonText, matFrom, 1.0-ep)
			}
			if len(toNonText) > 0 && ep > 1e-4 {
				timelineAppendOpacityWrappedElems(dst, toNonText, matTo, ep)
			}
		}
		timelineEmitMorphTextTokens(dst, fo, to, morphOpt == "bychar", ep)
		return
	}
	if fo.singlePath != nil && to.singlePath != nil && len(fo.elems) == 1 && len(to.elems) == 1 {
		if morphedEl, ok := timelineBuildMorphedPathElem(fo.singlePath, to.singlePath, to.elems[0], ep); ok {
			*dst = append(*dst, morphedEl)
			return
		}
	}
	if fo.primaryPath != nil && to.primaryPath != nil && fo.primaryIdx >= 0 && to.primaryIdx >= 0 && len(fo.textElems) > 0 && len(to.textElems) > 0 {
		foNonText := timelineFilterNonTextElems(fo.elems)
		toNonText := timelineFilterNonTextElems(to.elems)
		if len(foNonText) == 1 && len(toNonText) == 1 {
			if morphedEl, ok := timelineBuildMorphedPathElem(fo.primaryPath, to.primaryPath, toNonText[0], ep); ok {
				*dst = append(*dst, morphedEl)
				matFrom, matTo := timelineComputeMorphMatricesWithRot(fo, to, ep)
				if 1.0-ep > 1e-4 {
					timelineAppendOpacityWrappedElems(dst, fo.textElems, matFrom, 1.0-ep)
				}
				if ep > 1e-4 {
					timelineAppendOpacityWrappedElems(dst, to.textElems, matTo, ep)
				}
				return
			}
		}
	}
	matFrom, matTo := timelineComputeMorphMatricesWithRot(fo, to, ep)
	hasPathColor := fo.primaryColor != nil && to.primaryColor != nil
	hasTextColor := fo.primaryTextColor != nil && to.primaryTextColor != nil
	if hasPathColor || hasTextColor {
		foElems := slices.Clone(fo.elems)
		toElems := slices.Clone(to.elems)
		var lerpedPath, lerpedText gfxgo.Color
		if hasPathColor {
			lerpedPath = lerpColor(*fo.primaryColor, *to.primaryColor, ep)
		}
		if hasTextColor {
			lerpedText = lerpColor(*fo.primaryTextColor, *to.primaryTextColor, ep)
		}
		applyTypedTint := func(elems []SceneElement) {
			for i := range elems {
				if elems[i].Kind == SceneElementPath && hasPathColor {
					timelineApplyColorTintToElement(&elems[i], lerpedPath)
				} else if elems[i].Kind == SceneElementText && hasTextColor {
					timelineApplyColorTintToElement(&elems[i], lerpedText)
				}
			}
		}
		applyTypedTint(foElems)
		applyTypedTint(toElems)
		if 1.0-ep > 1e-4 {
			timelineAppendOpacityWrappedElems(dst, foElems, matFrom, 1.0-ep)
		}
		if ep > 1e-4 {
			timelineAppendOpacityWrappedElems(dst, toElems, matTo, ep)
		}
		return
	}
	if 1.0-ep > 1e-4 {
		timelineAppendOpacityWrappedElems(dst, fo.elems, matFrom, 1.0-ep)
	}
	if ep > 1e-4 {
		timelineAppendOpacityWrappedElems(dst, to.elems, matTo, ep)
	}
}

// timelineBuildMorphedPathElem 对源和目标ScenePath执行同拓扑重采样顶点形变并插值填充、描边与透明度
// 入参: fromSP 源路径图元, toSP 目标路径图元, template 目标元素外壳模板, ep 缓动进度[0,1]
// 返回: SceneElement 插值后的矢量路径元素, bool 是否成功完成路径形变
func timelineBuildMorphedPathElem(fromSP, toSP *ScenePath, template SceneElement, ep float64) (SceneElement, bool) {
	if fromSP == nil || toSP == nil {
		return SceneElement{}, false
	}
	morphedPath, ok := timelineMorphInterpolatePath(fromSP.Path, fromSP.Matrix, toSP.Path, toSP.Matrix, ep)
	if !ok {
		return SceneElement{}, false
	}
	sp := *toSP
	sp.Path = morphedPath
	sp.Matrix = gfxgo.Identity()
	fromOp := fromSP.Opacity
	if fromOp <= 0 {
		fromOp = 1.0
	}
	toOp := toSP.Opacity
	if toOp <= 0 {
		toOp = 1.0
	}
	sp.Opacity = clamp01(fromOp*(1.0-ep) + toOp*ep)
	sp.Fill = timelineLerpScenePaint(fromSP.Fill, toSP.Fill, ep)
	if fromSP.Stroke != nil && toSP.Stroke != nil {
		st := *toSP.Stroke
		st.Width = fromSP.Stroke.Width*(1.0-ep) + toSP.Stroke.Width*ep
		st.Paint = timelineLerpScenePaint(fromSP.Stroke.Paint, toSP.Stroke.Paint, ep)
		sp.Stroke = &st
	} else if fromSP.Stroke != nil && toSP.Stroke == nil {
		st := *fromSP.Stroke
		st.Width = fromSP.Stroke.Width * (1.0 - ep)
		if st.Width <= 1e-3 {
			sp.Stroke = nil
		} else {
			sp.Stroke = &st
		}
	} else if fromSP.Stroke == nil && toSP.Stroke != nil {
		st := *toSP.Stroke
		st.Width = toSP.Stroke.Width * ep
		if st.Width <= 1e-3 {
			sp.Stroke = nil
		} else {
			sp.Stroke = &st
		}
	}
	el := template
	el.Path = &sp
	return el, true
}

// timelineLerpScenePaint 对源与目标ScenePaint执行纯色或线性渐变平滑颜色插值
// 入参: a 源画刷, b 目标画刷, t 插值进度[0,1]
// 返回: ScenePaint 插值后的画刷
func timelineLerpScenePaint(a, b ScenePaint, t float64) ScenePaint {
	if a.Kind == ScenePaintSolid && b.Kind == ScenePaintSolid {
		return SolidScenePaint(lerpColor(a.Color, b.Color, t))
	}
	if a.Kind == ScenePaintLinear && b.Kind == ScenePaintLinear && len(a.Stops) > 0 && len(b.Stops) > 0 {
		out := b
		out.Start = gfxgo.Pt(a.Start.X+(b.Start.X-a.Start.X)*t, a.Start.Y+(b.Start.Y-a.Start.Y)*t)
		out.End = gfxgo.Pt(a.End.X+(b.End.X-a.End.X)*t, a.End.Y+(b.End.Y-a.End.Y)*t)
		n := max(len(a.Stops), len(b.Stops))
		stops := make([]SceneGradientStop, n)
		for i := 0; i < n; i++ {
			sa := a.Stops[min(i, len(a.Stops)-1)]
			sb := b.Stops[min(i, len(b.Stops)-1)]
			stops[i] = SceneGradientStop{
				Offset: sa.Offset + (sb.Offset-sa.Offset)*t,
				Color:  lerpColor(sa.Color, sb.Color, t),
			}
		}
		out.Stops = stops
		return out
	}
	if a.Kind == ScenePaintSolid && b.Kind == ScenePaintNone {
		c := a.Color
		c.A *= float32(clamp01(1.0 - t))
		return SolidScenePaint(c)
	}
	if a.Kind == ScenePaintNone && b.Kind == ScenePaintSolid {
		c := b.Color
		c.A *= float32(clamp01(t))
		return SolidScenePaint(c)
	}
	if t < 0.5 {
		return a
	}
	return b
}

// timelineMorphLCSPairs 计算源与目标词/字序列的最长公共子序列(LCS)单调保序配对索引对
// 入参: fromKeys 源单元键切片, toKeys 目标单元键切片
// 返回: [][2]int 匹配索引对[fromIdx,toIdx]列表
func timelineMorphLCSPairs(fromKeys, toKeys []string) [][2]int {
	m := len(fromKeys)
	n := len(toKeys)
	if m == 0 || n == 0 {
		return nil
	}
	if m*n > 250000 {
		posByKey := make(map[string][]int, m)
		for fi, k := range fromKeys {
			posByKey[k] = append(posByKey[k], fi)
		}
		var out [][2]int
		lastFI := -1
		for ti, k := range toKeys {
			list := posByKey[k]
			for len(list) > 0 && list[0] <= lastFI {
				list = list[1:]
			}
			posByKey[k] = list
			if len(list) > 0 {
				fi := list[0]
				posByKey[k] = list[1:]
				lastFI = fi
				out = append(out, [2]int{fi, ti})
			}
		}
		return out
	}
	cols := n + 1
	dp := make([]int, (m+1)*cols)
	for i := m - 1; i >= 0; i-- {
		row := i * cols
		nextRow := (i + 1) * cols
		for j := n - 1; j >= 0; j-- {
			if fromKeys[i] == toKeys[j] {
				dp[row+j] = dp[nextRow+j+1] + 1
			} else {
				a := dp[nextRow+j]
				b := dp[row+j+1]
				if a >= b {
					dp[row+j] = a
				} else {
					dp[row+j] = b
				}
			}
		}
	}
	out := make([][2]int, 0, dp[0])
	i, j := 0, 0
	for i < m && j < n {
		if fromKeys[i] == toKeys[j] {
			out = append(out, [2]int{i, j})
			i++
			j++
		} else if dp[(i+1)*cols+j] >= dp[i*cols+j+1] {
			i++
		} else {
			j++
		}
	}
	return out
}

// timelineEmitMorphTextTokens 执行基于LCS最长公共子序列与重排二阶段匹配的byWord/byChar平滑文本飞移与淡入淡出插值
// 入参: dst 输出图元切片指针, fo 源对象, to 目标对象, byChar true按字拆分/false按词拆分, ep 缓动进度[0,1]
func timelineEmitMorphTextTokens(dst *[]SceneElement, fo, to timelineMorphObject, byChar bool, ep float64) {
	fromTokens := timelineSplitMorphTextTokens(fo.textElems, byChar)
	toTokens := timelineSplitMorphTextTokens(to.textElems, byChar)
	usedFrom := make([]bool, len(fromTokens))
	emitPair := func(ft, tt timelineMorphTextToken) {
		fc := ft.bounds.Center()
		tc := tt.bounds.Center()
		cx := fc.X + (tc.X-fc.X)*ep
		cy := fc.Y + (tc.Y-fc.Y)*ep
		sx := 1.0
		sy := 1.0
		if ft.base.FontSize > 0 && tt.base.FontSize > 0 {
			curFS := ft.base.FontSize + (tt.base.FontSize-ft.base.FontSize)*ep
			sc := curFS / tt.base.FontSize
			sx = sc
			sy = sc
		} else if ft.bounds.Width() > 1e-3 && tt.bounds.Width() > 1e-3 && ft.bounds.Height() > 1e-3 && tt.bounds.Height() > 1e-3 {
			sx = (ft.bounds.Width() + (tt.bounds.Width()-ft.bounds.Width())*ep) / tt.bounds.Width()
			sy = (ft.bounds.Height() + (tt.bounds.Height()-ft.bounds.Height())*ep) / tt.bounds.Height()
		}
		rotFrom := timelineMatrixRotationRad(ft.base.Matrix)
		rotTo := timelineMatrixRotationRad(tt.base.Matrix)
		dRot := timelineShortestAngleDiff(rotFrom, rotTo)
		curRotDelta := (1.0 - ep) * (-dRot)
		mat := gfxgo.Translate(cx, cy)
		if math.Abs(curRotDelta) > 1e-5 {
			mat = mat.Mul(gfxgo.Rotate(curRotDelta))
		}
		mat = mat.Mul(gfxgo.Scale(sx, sy)).Mul(gfxgo.Translate(-tc.X, -tc.Y))
		el := tt.elem
		if el.Text != nil {
			txt := *el.Text
			txt.Color = lerpColor(ft.base.Color, tt.base.Color, ep)
			if ft.base.Fill != nil && tt.base.Fill != nil {
				fp := timelineLerpScenePaint(*ft.base.Fill, *tt.base.Fill, ep)
				txt.Fill = &fp
			}
			el.Text = &txt
		}
		timelineAppendOpacityWrappedElems(dst, []SceneElement{el}, mat, 1.0)
	}
	fromKeys := make([]string, len(fromTokens))
	for i := range fromTokens {
		fromKeys[i] = fromTokens[i].key
	}
	toKeys := make([]string, len(toTokens))
	for i := range toTokens {
		toKeys[i] = toTokens[i].key
	}
	lcsPairs := timelineMorphLCSPairs(fromKeys, toKeys)
	for _, pr := range lcsPairs {
		fi, ti := pr[0], pr[1]
		usedFrom[fi] = true
		toTokens[ti].matched = true
		emitPair(fromTokens[fi], toTokens[ti])
	}
	for ti := range toTokens {
		if toTokens[ti].matched {
			continue
		}
		bestFI := -1
		bestDist := math.MaxFloat64
		for fi := range fromTokens {
			if usedFrom[fi] || fromTokens[fi].key != toTokens[ti].key {
				continue
			}
			d := fromTokens[fi].bounds.Center().Dist(toTokens[ti].bounds.Center())
			if d < bestDist {
				bestDist = d
				bestFI = fi
			}
		}
		if bestFI >= 0 {
			usedFrom[bestFI] = true
			toTokens[ti].matched = true
			emitPair(fromTokens[bestFI], toTokens[ti])
		}
	}
	for fi := range fromTokens {
		if !usedFrom[fi] && 1.0-ep > 1e-4 {
			timelineAppendOpacityWrappedElems(dst, []SceneElement{fromTokens[fi].elem}, gfxgo.Identity(), 1.0-ep)
		}
	}
	for ti := range toTokens {
		if !toTokens[ti].matched && ep > 1e-4 {
			timelineAppendOpacityWrappedElems(dst, []SceneElement{toTokens[ti].elem}, gfxgo.Identity(), ep)
		}
	}
}

// timelineSplitMorphTextTokens 将一组SceneText图元拆分为带精确边界与字形的按词(支持中英混排分词)或按字Morph单元切片
// 入参: elems 文本图元切片, byChar true按字符拆分/false按单词拆分
// 返回: []timelineMorphTextToken 拆分后的文本单元列表
func timelineSplitMorphTextTokens(elems []SceneElement, byChar bool) []timelineMorphTextToken {
	var out []timelineMorphTextToken
	for _, el := range elems {
		if el.Kind != SceneElementText || el.Text == nil || el.Text.Text == "" {
			continue
		}
		t := el.Text
		runes := []rune(t.Text)
		if len(runes) == 0 {
			continue
		}
		type span struct {
			start int
			end   int
		}
		var spans []span
		if byChar {
			for i, r := range runes {
				if unicode.IsSpace(r) {
					continue
				}
				spans = append(spans, span{start: i, end: i + 1})
			}
		} else {
			i := 0
			for i < len(runes) {
				for i < len(runes) && unicode.IsSpace(runes[i]) {
					i++
				}
				if i >= len(runes) {
					break
				}
				if isCJKRune(runes[i]) {
					spans = append(spans, span{start: i, end: i + 1})
					i++
					continue
				}
				st := i
				for i < len(runes) && !unicode.IsSpace(runes[i]) && !isCJKRune(runes[i]) {
					i++
				}
				spans = append(spans, span{start: st, end: i})
			}
		}
		if len(spans) == 0 {
			continue
		}
		totalW := t.Width
		if totalW <= 0 {
			totalW = float64(len(runes)) * math.Max(t.FontSize*0.6, 6.0)
		}
		charW := totalW / float64(len(runes))
		for _, sp := range spans {
			subStr := string(runes[sp.start:sp.end])
			subX := t.X + float64(sp.start)*charW
			subW := float64(sp.end-sp.start) * charW
			var subGlyphs []SceneGlyph
			if len(t.Glyphs) == len(runes) {
				subGlyphs = append([]SceneGlyph(nil), t.Glyphs[sp.start:sp.end]...)
				if len(subGlyphs) > 0 {
					subX = subGlyphs[0].X
					lastG := subGlyphs[len(subGlyphs)-1]
					subW = math.Max((lastG.X+lastG.Advance)-subX, 1.0)
				}
			}
			nt := *t
			nt.Text = subStr
			nt.X = subX
			nt.Width = subW
			nt.Glyphs = subGlyphs
			nel := el
			nel.Text = &nt
			b := gfxgo.RectXYWH(nt.X, nt.Y, math.Max(nt.Width, 1.0), math.Max(nt.Height, math.Max(nt.FontSize, 1.0)))
			if !nt.Matrix.IsZero() && !nt.Matrix.IsIdentity() {
				b = b.Transform(nt.Matrix)
			}
			out = append(out, timelineMorphTextToken{
				key:    subStr,
				text:   subStr,
				bounds: b,
				base:   nt,
				elem:   nel,
			})
		}
	}
	return out
}

// timelineMatrixRotationRad 从二维仿射矩阵提取旋转角度（弧度）
// 入参: m 二维仿射矩阵
// 返回: float64 旋转角（弧度）
func timelineMatrixRotationRad(m gfxgo.Matrix) float64 {
	if m.IsZero() || m.IsIdentity() {
		return 0
	}
	a := m.AffineParams()
	if math.Abs(a[0]) < 1e-9 && math.Abs(a[1]) < 1e-9 {
		return 0
	}
	return math.Atan2(a[1], a[0])
}

// timelineShortestAngleDiff 计算两个弧度角之间的最短有向角差值[-pi,pi]
// 入参: fromRad 起始弧度, toRad 目标弧度
// 返回: float64 最短有向角差（弧度）
func timelineShortestAngleDiff(fromRad, toRad float64) float64 {
	d := math.Mod(toRad-fromRad+math.Pi, 2.0*math.Pi)
	if d < 0 {
		d += 2.0 * math.Pi
	}
	return d - math.Pi
}

// timelineExtractMorphObjects 将页面图元按ShapeID聚合为背景与可配对的Morph逻辑对象列表
// 入参: elems 页面图元切片
// 返回: []SceneElement 无ShapeID的背景图元, []timelineMorphObject 有序逻辑对象切片
func timelineExtractMorphObjects(elems []SceneElement) ([]SceneElement, []timelineMorphObject) {
	var bgElems []SceneElement
	objIdx := make(map[string]int)
	var objs []timelineMorphObject
	curMat := gfxgo.Identity()
	matStack := make([]gfxgo.Matrix, 0, 4)
	curOpacity := 1.0
	opStack := make([]float64, 0, 4)
	clipStack := make([]SceneElement, 0, 4)
	for _, el := range elems {
		switch el.Kind {
		case SceneElementGroupPush:
			matStack = append(matStack, curMat)
			opStack = append(opStack, curOpacity)
			if el.Group != nil {
				if !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
					curMat = curMat.Mul(el.Group.Matrix)
				}
				if el.Group.Opacity > 0 && el.Group.Opacity < 1.0 {
					curOpacity *= el.Group.Opacity
				}
			}
			continue
		case SceneElementGroupPop:
			if len(matStack) > 0 {
				curMat = matStack[len(matStack)-1]
				matStack = matStack[:len(matStack)-1]
			}
			if len(opStack) > 0 {
				curOpacity = opStack[len(opStack)-1]
				opStack = opStack[:len(opStack)-1]
			}
			continue
		case SceneElementClipPush:
			clipEl := SceneElement{Kind: SceneElementClipPush}
			if el.Clip != nil {
				cp := *el.Clip
				if !curMat.IsZero() && !curMat.IsIdentity() {
					if cp.Matrix.IsZero() {
						cp.Matrix = curMat
					} else {
						cp.Matrix = curMat.Mul(cp.Matrix)
					}
				}
				clipEl.Clip = &cp
			}
			clipStack = append(clipStack, clipEl)
			continue
		case SceneElementClipPop:
			if len(clipStack) > 0 {
				clipStack = clipStack[:len(clipStack)-1]
			}
			continue
		}
		if el.ShapeID == "" {
			elCopy := el
			if !curMat.IsZero() && !curMat.IsIdentity() {
				timelineBakeMatrixIntoElement(&elCopy, curMat)
			}
			for _, cp := range clipStack {
				bgElems = append(bgElems, cp)
			}
			needOp := curOpacity > 0 && curOpacity < 1.0-1e-4
			if needOp {
				bgElems = append(bgElems, SceneElement{
					Kind:  SceneElementGroupPush,
					Group: &SceneGroup{Opacity: clamp01(curOpacity), BlendMode: gfxgo.BlendNormal, Isolated: true, Matrix: gfxgo.Identity()},
				})
			}
			bgElems = append(bgElems, elCopy)
			if needOp {
				bgElems = append(bgElems, SceneElement{Kind: SceneElementGroupPop})
			}
			for range clipStack {
				bgElems = append(bgElems, SceneElement{Kind: SceneElementClipPop})
			}
			continue
		}
		idx, ok := objIdx[el.ShapeID]
		if !ok {
			idx = len(objs)
			objIdx[el.ShapeID] = idx
			objs = append(objs, timelineMorphObject{
				key:        el.ShapeID,
				shapeID:    el.ShapeID,
				objectName: el.ObjectName,
				opacity:    1.0,
				primaryIdx: -1,
			})
		}
		obj := &objs[idx]
		if obj.objectName == "" && el.ObjectName != "" {
			obj.objectName = el.ObjectName
		}
		elCopy := el
		if !curMat.IsZero() && !curMat.IsIdentity() {
			timelineBakeMatrixIntoElement(&elCopy, curMat)
		}
		elemIdx := len(obj.elems)
		obj.elems = append(obj.elems, elCopy)
		if b, bok := timelineElementBounds(elCopy, gfxgo.Identity()); bok {
			if !obj.hasBounds {
				obj.bounds = b
				obj.hasBounds = true
			} else {
				obj.bounds = obj.bounds.Union(b)
			}
		}
		switch elCopy.Kind {
		case SceneElementPath:
			if obj.kind == "" {
				obj.kind = "path"
			} else if obj.kind != "path" {
				obj.kind = "mixed"
			}
			if elCopy.Path != nil {
				if !obj.hasRotation {
					obj.rotation = timelineMatrixRotationRad(elCopy.Path.Matrix)
					obj.hasRotation = true
				}
				if elCopy.Path.Opacity > 0 {
					obj.opacity = elCopy.Path.Opacity
				}
				if obj.primaryPath == nil {
					obj.primaryPath = elCopy.Path
					obj.primaryIdx = elemIdx
				}
				if obj.singlePath == nil && len(obj.elems) == 1 {
					obj.singlePath = elCopy.Path
				} else {
					obj.singlePath = nil
				}
				if obj.primaryColor == nil && elCopy.Path.Fill.Kind == ScenePaintSolid {
					c := elCopy.Path.Fill.Color
					obj.primaryColor = &c
				}
			}
		case SceneElementText:
			if obj.kind == "" {
				obj.kind = "text"
			} else if obj.kind != "text" {
				obj.kind = "mixed"
			}
			obj.textElems = append(obj.textElems, elCopy)
			if elCopy.Text != nil {
				if !obj.hasRotation {
					obj.rotation = timelineMatrixRotationRad(elCopy.Text.Matrix)
					obj.hasRotation = true
				}
				if obj.text != "" {
					obj.text += " "
				}
				obj.text += elCopy.Text.Text
				if obj.primaryTextColor == nil {
					c := elCopy.Text.Color
					obj.primaryTextColor = &c
				}
			}
		case SceneElementImage:
			if obj.kind == "" {
				obj.kind = "image"
			} else if obj.kind != "image" {
				obj.kind = "mixed"
			}
			if elCopy.Image != nil {
				if !obj.hasRotation {
					obj.rotation = timelineMatrixRotationRad(elCopy.Image.Matrix)
					obj.hasRotation = true
				}
				if elCopy.Image.Opacity > 0 {
					obj.opacity = elCopy.Image.Opacity
				}
			}
		}
	}
	for i := range objs {
		obj := &objs[i]
		if !obj.hasBounds {
			continue
		}
		if obj.hasRotation && math.Abs(obj.rotation) > 1e-5 {
			unrot := gfxgo.Rotate(-obj.rotation)
			var lb gfxgo.Rect
			hasLB := false
			for _, el := range obj.elems {
				if b, bok := timelineElementBounds(el, unrot); bok {
					if !hasLB {
						lb = b
						hasLB = true
					} else {
						lb = lb.Union(b)
					}
				}
			}
			if hasLB && lb.Width() > 1e-4 && lb.Height() > 1e-4 {
				obj.localW = lb.Width()
				obj.localH = lb.Height()
				obj.localCenter = gfxgo.Rotate(obj.rotation).TransformPoint(lb.Center())
				obj.hasLocalSize = true
				continue
			}
		}
		obj.localW = obj.bounds.Width()
		obj.localH = obj.bounds.Height()
		obj.localCenter = obj.bounds.Center()
		obj.hasLocalSize = true
	}
	return bgElems, objs
}

// timelineComputeMorphMatricesWithRot 基于旋转前局部原始宽高与最短弧旋转插值计算源与目标Morph仿射矩阵
// 入参: fo 源Morph对象, to 目标Morph对象, ep 缓动进度[0,1]
// 返回: gfxgo.Matrix 源对象变换矩阵, gfxgo.Matrix 目标对象变换矩阵
func timelineComputeMorphMatricesWithRot(fo, to timelineMorphObject, ep float64) (gfxgo.Matrix, gfxgo.Matrix) {
	if !fo.hasBounds || !to.hasBounds {
		return gfxgo.Identity(), gfxgo.Identity()
	}
	fw, fh, fc := fo.bounds.Width(), fo.bounds.Height(), fo.bounds.Center()
	if fo.hasLocalSize && fo.localW > 1e-4 && fo.localH > 1e-4 {
		fw, fh, fc = fo.localW, fo.localH, fo.localCenter
	}
	tw, th, tc := to.bounds.Width(), to.bounds.Height(), to.bounds.Center()
	if to.hasLocalSize && to.localW > 1e-4 && to.localH > 1e-4 {
		tw, th, tc = to.localW, to.localH, to.localCenter
	}
	if fw <= 1e-4 || fh <= 1e-4 || tw <= 1e-4 || th <= 1e-4 {
		return gfxgo.Identity(), gfxgo.Identity()
	}
	cx := fc.X + (tc.X-fc.X)*ep
	cy := fc.Y + (tc.Y-fc.Y)*ep
	w := fw + (tw-fw)*ep
	h := fh + (th-fh)*ep
	r0, r1 := 0.0, 0.0
	if fo.hasRotation {
		r0 = fo.rotation
	}
	if to.hasRotation {
		r1 = to.rotation
	}
	dRot := timelineShortestAngleDiff(r0, r1)
	rMid := r0 + dRot*ep
	mFrom := gfxgo.Translate(cx, cy)
	if math.Abs(rMid) > 1e-5 {
		mFrom = mFrom.Mul(gfxgo.Rotate(rMid))
	}
	mFrom = mFrom.Mul(gfxgo.Scale(w/fw, h/fh))
	if math.Abs(r0) > 1e-5 {
		mFrom = mFrom.Mul(gfxgo.Rotate(-r0))
	}
	mFrom = mFrom.Mul(gfxgo.Translate(-fc.X, -fc.Y))
	mTo := gfxgo.Translate(cx, cy)
	if math.Abs(rMid) > 1e-5 {
		mTo = mTo.Mul(gfxgo.Rotate(rMid))
	}
	mTo = mTo.Mul(gfxgo.Scale(w/tw, h/th))
	if math.Abs(r1) > 1e-5 {
		mTo = mTo.Mul(gfxgo.Rotate(-r1))
	}
	mTo = mTo.Mul(gfxgo.Translate(-tc.X, -tc.Y))
	return mFrom, mTo
}

// timelinePolySignedArea 计算闭合折线的有向面积以统一绕向方向
// 入参: pts 顶点序列
// 返回: float64 有向面积（正值为顺时针/同向基准）
func timelinePolySignedArea(pts []gfxgo.Point) float64 {
	if len(pts) < 3 {
		return 0
	}
	sum := 0.0
	for i := range pts {
		j := (i + 1) % len(pts)
		sum += pts[i].X*pts[j].Y - pts[j].X*pts[i].Y
	}
	return 0.5 * sum
}

// timelinePolyCentroid 计算折线顶点质心
// 入参: pts 顶点序列
// 返回: gfxgo.Point 质心坐标
func timelinePolyCentroid(pts []gfxgo.Point) gfxgo.Point {
	if len(pts) == 0 {
		return gfxgo.Pt(0, 0)
	}
	sx, sy := 0.0, 0.0
	for _, p := range pts {
		sx += p.X
		sy += p.Y
	}
	inv := 1.0 / float64(len(pts))
	return gfxgo.Pt(sx*inv, sy*inv)
}

// timelineAlignClosedRingSamples 将闭合重采样目标点列按绕向一致与最小平方距离寻找最优循环起点偏移以消除变形交叉拧转
// 入参: s0 源等弧长重采样顶点, s1 目标等弧长重采样顶点
// 返回: []gfxgo.Point 相位对齐后的目标顶点序列
func timelineAlignClosedRingSamples(s0, s1 []gfxgo.Point) []gfxgo.Point {
	n := len(s0)
	if n < 3 || len(s1) != n {
		return s1
	}
	ring0 := s0[:n-1]
	ring1 := make([]gfxgo.Point, n-1)
	copy(ring1, s1[:n-1])
	a0 := timelinePolySignedArea(ring0)
	a1 := timelinePolySignedArea(ring1)
	if (a0 > 1e-6 && a1 < -1e-6) || (a0 < -1e-6 && a1 > 1e-6) {
		for l, r := 0, len(ring1)-1; l < r; l, r = l+1, r-1 {
			ring1[l], ring1[r] = ring1[r], ring1[l]
		}
	}
	m := len(ring0)
	bestShift := 0
	bestCost := math.MaxFloat64
	for shift := 0; shift < m; shift++ {
		cost := 0.0
		for i := 0; i < m; i++ {
			p0 := ring0[i]
			p1 := ring1[(i+shift)%m]
			dx := p1.X - p0.X
			dy := p1.Y - p0.Y
			cost += dx*dx + dy*dy
		}
		if cost < bestCost {
			bestCost = cost
			bestShift = shift
		}
	}
	aligned := make([]gfxgo.Point, n)
	for i := 0; i < m; i++ {
		aligned[i] = ring1[(i+bestShift)%m]
	}
	aligned[n-1] = aligned[0]
	return aligned
}

// timelineMorphInterpolatePath 将两个矢量路径展平、支持多子路径配对、按等弧长均匀重采样与相位绕向对齐后逐顶点插值实现平滑Morph形状形变
// 入参: fromP 源路径, fromM 源局部矩阵, toP 目标路径, toM 目标局部矩阵, t 插值进度[0,1]
// 返回: gfxgo.Path 变形后的矢量路径, bool 是否成功完成路径变形
func timelineMorphInterpolatePath(fromP gfxgo.Path, fromM gfxgo.Matrix, toP gfxgo.Path, toM gfxgo.Matrix, t float64) (gfxgo.Path, bool) {
	if fromP.Empty() || toP.Empty() {
		return gfxgo.Path{}, false
	}
	fp := timelineFlattenPathToPolys(fromP, fromM)
	tp := timelineFlattenPathToPolys(toP, toM)
	validF := make([]timelinePathPoly, 0, len(fp))
	for _, pl := range fp {
		if len(pl.pts) >= 2 {
			validF = append(validF, pl)
		}
	}
	validT := make([]timelinePathPoly, 0, len(tp))
	for _, pl := range tp {
		if len(pl.pts) >= 2 {
			validT = append(validT, pl)
		}
	}
	if len(validF) == 0 || len(validT) == 0 || len(validF) > 16 || len(validT) > 16 {
		return gfxgo.Path{}, false
	}
	pairCount := max(len(validF), len(validT))
	var pb gfxgo.PathBuilder
	for pi := 0; pi < pairCount; pi++ {
		var fPoly, tPoly timelinePathPoly
		if pi < len(validF) {
			fPoly = validF[pi]
		} else {
			c := timelinePolyCentroid(validT[pi].pts)
			fPoly = timelinePathPoly{pts: []gfxgo.Point{c, c}, closed: validT[pi].closed}
		}
		if pi < len(validT) {
			tPoly = validT[pi]
		} else {
			c := timelinePolyCentroid(validF[pi].pts)
			tPoly = timelinePathPoly{pts: []gfxgo.Point{c, c}, closed: validF[pi].closed}
		}
		s0 := timelineResamplePolyline(fPoly.pts, fPoly.closed, timelineMorphPathSamples)
		s1 := timelineResamplePolyline(tPoly.pts, tPoly.closed, timelineMorphPathSamples)
		if len(s0) != len(s1) || len(s0) < 2 {
			continue
		}
		if fPoly.closed && tPoly.closed {
			s1 = timelineAlignClosedRingSamples(s0, s1)
		}
		for i := range s0 {
			pt := gfxgo.Pt(s0[i].X+(s1[i].X-s0[i].X)*t, s0[i].Y+(s1[i].Y-s0[i].Y)*t)
			if i == 0 {
				pb.MoveTo(pt)
			} else {
				pb.LineTo(pt)
			}
		}
		if fPoly.closed || tPoly.closed {
			pb.Close()
		}
	}
	built := pb.Build()
	if built.Empty() {
		return gfxgo.Path{}, false
	}
	return built, true
}

// timelineFlattenPathToPolys 将矢量路径变换并展平为子折线列表
// 入参: path 输入路径, mat 局部变换矩阵
// 返回: []timelinePathPoly 展平后的子折线切片
func timelineFlattenPathToPolys(path gfxgo.Path, mat gfxgo.Matrix) []timelinePathPoly {
	flat := path.Flatten(0.5)
	useMat := !mat.IsZero() && !mat.IsIdentity()
	var polys []timelinePathPoly
	var cur *timelinePathPoly
	for seg := range flat.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			pt := seg.P0
			if useMat {
				pt = mat.TransformPoint(pt)
			}
			polys = append(polys, timelinePathPoly{pts: []gfxgo.Point{pt}})
			cur = &polys[len(polys)-1]
		case gfxgo.VerbLine:
			if cur == nil {
				continue
			}
			pt := seg.P0
			if useMat {
				pt = mat.TransformPoint(pt)
			}
			cur.pts = append(cur.pts, pt)
		case gfxgo.VerbClose:
			if cur != nil {
				cur.closed = true
			}
		}
	}
	return polys
}

// timelineResamplePolyline 按累计弧长将一条折线均匀重采样为固定点数
// 入参: pts 原始顶点, closed 是否闭合, count 目标采样点数
// 返回: []gfxgo.Point 均匀重采样顶点切片
func timelineResamplePolyline(pts []gfxgo.Point, closed bool, count int) []gfxgo.Point {
	if len(pts) < 2 || count < 2 {
		return pts
	}
	work := make([]gfxgo.Point, 0, len(pts)+1)
	maxAbs := 0.0
	for _, pt := range pts {
		if !isFiniteFloat(pt.X) || !isFiniteFloat(pt.Y) {
			continue
		}
		work = append(work, pt)
		if ax := math.Abs(pt.X); ax > maxAbs {
			maxAbs = ax
		}
		if ay := math.Abs(pt.Y); ay > maxAbs {
			maxAbs = ay
		}
	}
	if len(work) < 2 {
		return work
	}
	scale := maxAbs
	if scale < 1.0 {
		scale = 1.0
	}
	normDist := func(a, b gfxgo.Point) float64 {
		dx := b.X/scale - a.X/scale
		dy := b.Y/scale - a.Y/scale
		d := math.Hypot(dx, dy)
		if !isFiniteFloat(d) {
			return 0
		}
		return d
	}
	if closed && normDist(work[0], work[len(work)-1]) > 1e-4/scale {
		work = append(work, work[0])
	}
	cum := make([]float64, len(work))
	total := 0.0
	for i := 1; i < len(work); i++ {
		seg := normDist(work[i-1], work[i])
		if !isFiniteFloat(seg) || seg < 0 {
			continue
		}
		next := total + seg
		if !isFiniteFloat(next) {
			break
		}
		total = next
		cum[i] = total
	}
	for i := 1; i < len(cum); i++ {
		if cum[i] < cum[i-1] {
			cum[i] = cum[i-1]
		}
	}
	out := make([]gfxgo.Point, count)
	if !isFiniteFloat(total) || total <= 1e-9/scale {
		for i := 0; i < count; i++ {
			out[i] = work[0]
		}
		return out
	}
	segIdx := 0
	for i := 0; i < count; i++ {
		target := total * float64(i) / float64(count-1)
		for segIdx < len(cum)-2 && cum[segIdx+1] < target {
			segIdx++
		}
		segLen := cum[segIdx+1] - cum[segIdx]
		f := 0.0
		if isFiniteFloat(segLen) && segLen > 1e-12 {
			f = clamp01((target - cum[segIdx]) / segLen)
		}
		a, b := work[segIdx], work[segIdx+1]
		if f <= 0 {
			out[i] = a
		} else if f >= 1 {
			out[i] = b
		} else {
			x := (1.0-f)*a.X + f*b.X
			y := (1.0-f)*a.Y + f*b.Y
			if !isFiniteFloat(x) || !isFiniteFloat(y) {
				out[i] = a
			} else {
				out[i] = gfxgo.Pt(x, y)
			}
		}
	}
	return out
}

// timelineCompileAttrTracks 将SlideAnimation中的多轨道或顶层关键帧编译为标准化SlideTimelineAttrTrack切片
// 入参: anim 源结构化动画
// 返回: []SlideTimelineAttrTrack 已编译属性轨道切片
func timelineCompileAttrTracks(anim SlideAnimation) []SlideTimelineAttrTrack {
	srcTracks := anim.Tracks
	if len(srcTracks) == 0 && (len(anim.Keyframes) > 0 || anim.AttrName != "") {
		srcTracks = []SlideAnimationTrack{{
			AttrName:  anim.AttrName,
			CalcMode:  anim.CalcMode,
			ValueType: anim.ValueType,
			Keyframes: anim.Keyframes,
		}}
	}
	if len(srcTracks) == 0 {
		return nil
	}
	out := make([]SlideTimelineAttrTrack, 0, len(srcTracks))
	for _, st := range srcTracks {
		if len(st.Keyframes) == 0 {
			continue
		}
		kfs := make([]SlideTimelineKeyframe, 0, len(st.Keyframes))
		for idx, kf := range st.Keyframes {
			prog := 0.0
			if kf.Time == "" {
				if len(st.Keyframes) > 1 {
					prog = float64(idx) / float64(len(st.Keyframes)-1)
				}
			} else if strings.EqualFold(strings.TrimSpace(kf.Time), "indefinite") {
				prog = 1.0
			} else if tv, err := strconv.ParseFloat(strings.TrimSpace(kf.Time), 64); err == nil && isFiniteFloat(tv) {
				if tv > 1.0 {
					prog = clamp01(tv / 100000.0)
				} else {
					prog = clamp01(tv)
				}
			}
			tkf := SlideTimelineKeyframe{
				Progress:    prog,
				Formula:     strings.TrimSpace(kf.Formula),
				Value:       strings.TrimSpace(kf.Value),
				ValueType:   strings.ToLower(strings.TrimSpace(kf.ValueType)),
				SchemeColor: kf.SchemeColor,
			}
			if v, err := strconv.ParseFloat(tkf.Value, 64); err == nil && isFiniteFloat(v) {
				tkf.Numeric = v
				tkf.HasNumeric = true
			}
			if tkf.ValueType == "clr" && tkf.Value != "" {
				if c, ok := parseHexRGB(tkf.Value); ok {
					tkf.Color = &c
				}
			}
			kfs = append(kfs, tkf)
		}
		sort.SliceStable(kfs, func(i, j int) bool {
			return kfs[i].Progress < kfs[j].Progress
		})
		out = append(out, SlideTimelineAttrTrack{
			AttrName:  strings.TrimSpace(st.AttrName),
			CalcMode:  strings.ToLower(strings.TrimSpace(st.CalcMode)),
			ValueType: strings.ToLower(strings.TrimSpace(st.ValueType)),
			Keyframes: kfs,
		})
	}
	return out
}

// timelineCollectSlideParaCounts 递归统计幻灯片内各形状ShapeID对应的实际文本段落数
// 入参: slide 目标幻灯片指针
// 返回: map[string]int ShapeID字符串到实际段落数的映射
func timelineCollectSlideParaCounts(slide *Slide) map[string]int {
	if slide == nil || len(slide.Elements) == 0 {
		return nil
	}
	counts := make(map[string]int, len(slide.Elements))
	var walkEl func(el *SlideElement)
	walkEl = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID > 0 {
			counts[strconv.FormatUint(uint64(el.ShapeID), 10)] = len(el.Paragraphs)
		}
		for i := range el.Children {
			walkEl(&el.Children[i])
		}
	}
	for _, el := range slide.Elements {
		walkEl(el)
	}
	return counts
}

// timelineTrackAnchorKeys 生成时间轴轨道的目标锚点唯一键列表（支持背景、单段落与多段落范围展开）
// 入参: tr 已编译动画轨道
// 返回: []string 目标锚点唯一键切片
func timelineTrackAnchorKeys(tr SlideTimelineTrack) []string {
	return timelineTrackAnchorKeysWithCounts(tr, nil)
}

// timelineTrackAnchorKeysWithCounts 结合形状实际段落数生成时间轴轨道的目标锚点唯一键列表
// 入参: tr 已编译动画轨道, paraCounts 形状ShapeID到实际段落数映射（可为nil）
// 返回: []string 目标锚点唯一键切片
func timelineTrackAnchorKeysWithCounts(tr SlideTimelineTrack, paraCounts map[string]int) []string {
	if tr.BuildTarget == "bg" {
		return []string{tr.ShapeID + "#bg"}
	}
	if tr.HasParagraphRange {
		lo, hi := tr.ParagraphStart, tr.ParagraphEnd
		if lo > hi {
			lo, hi = hi, lo
		}
		if lo < 0 {
			lo = 0
		}
		if hi < lo {
			hi = lo
		}
		if paraCounts != nil {
			if cnt, ok := paraCounts[tr.ShapeID]; ok {
				if cnt <= 0 || lo >= cnt {
					return nil
				}
				if hi >= cnt {
					hi = cnt - 1
				}
			} else if hi-lo >= timelineFallbackParagraphCap {
				hi = lo + timelineFallbackParagraphCap - 1
			}
		} else if hi-lo >= timelineFallbackParagraphCap {
			hi = lo + timelineFallbackParagraphCap - 1
		}
		keys := make([]string, 0, hi-lo+1)
		for k := lo; k <= hi; k++ {
			keys = append(keys, tr.ShapeID+"#p:"+strconv.Itoa(k))
		}
		return keys
	}
	return []string{tr.ShapeID}
}

// timelineResolveTrackTargets 将单条轨道解析为所影响的页面锚点键列表（支持段落范围展开）
// 入参: tr 已编译动画轨道, anchorBounds 页面所有锚点包围盒映射
// 返回: []string 受影响锚点键切片
func timelineResolveTrackTargets(tr SlideTimelineTrack, anchorBounds map[string]gfxgo.Rect) []string {
	if tr.BuildTarget == "bg" {
		return []string{tr.ShapeID + "#bg"}
	}
	if tr.HasParagraphRange {
		lo, hi := tr.ParagraphStart, tr.ParagraphEnd
		if lo > hi {
			lo, hi = hi, lo
		}
		prefix := tr.ShapeID + "#p:"
		var matched []string
		for k := range anchorBounds {
			if !strings.HasPrefix(k, prefix) {
				continue
			}
			pIdx, err := strconv.Atoi(k[len(prefix):])
			if err == nil && pIdx >= lo && pIdx <= hi {
				matched = append(matched, k)
			}
		}
		if len(matched) > 0 {
			sort.Strings(matched)
			return matched
		}
		return timelineTrackAnchorKeys(tr)
	}
	return []string{tr.ShapeID}
}

// timelineCollectAnchorBounds 汇总页面场景中所有形状、背景与段落锚点的世界坐标包围盒
// 入参: elems 页面图元切片
// 返回: map[string]gfxgo.Rect 锚点键到世界坐标包围盒映射
func timelineCollectAnchorBounds(elems []SceneElement) map[string]gfxgo.Rect {
	bounds := make(map[string]gfxgo.Rect)
	addB := func(key string, b gfxgo.Rect) {
		if key == "" {
			return
		}
		if cur, ok := bounds[key]; ok {
			bounds[key] = cur.Union(b)
		} else {
			bounds[key] = b
		}
	}
	curMat := gfxgo.Identity()
	matStack := make([]gfxgo.Matrix, 0, 8)
	for _, el := range elems {
		switch el.Kind {
		case SceneElementGroupPush:
			matStack = append(matStack, curMat)
			if el.Group != nil && !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
				curMat = curMat.Mul(el.Group.Matrix)
			}
			continue
		case SceneElementGroupPop:
			if len(matStack) > 0 {
				curMat = matStack[len(matStack)-1]
				matStack = matStack[:len(matStack)-1]
			}
			continue
		case SceneElementClipPush, SceneElementClipPop:
			continue
		}
		if el.ShapeID == "" {
			continue
		}
		b, ok := timelineElementBounds(el, curMat)
		if !ok {
			continue
		}
		addB(el.ShapeID, b)
		if el.BuildTarget == "bg" {
			addB(el.ShapeID+"#bg", b)
		} else if strings.HasPrefix(el.BuildTarget, "p:") {
			addB(el.ShapeID+"#"+el.BuildTarget, b)
		}
	}
	return bounds
}

// timelineElementBounds 计算单个叶子场景图元在给定累计组矩阵下的世界坐标包围盒
// 入参: el 场景图元, parentMat 父级累计矩阵
// 返回: gfxgo.Rect 世界坐标包围盒, bool 是否具备有效包围盒
func timelineElementBounds(el SceneElement, parentMat gfxgo.Matrix) (gfxgo.Rect, bool) {
	eff := parentMat
	if eff.IsZero() {
		eff = gfxgo.Identity()
	}
	switch el.Kind {
	case SceneElementPath:
		if el.Path == nil || el.Path.Path.Empty() {
			return gfxgo.Rect{}, false
		}
		m := eff
		if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
			m = m.Mul(el.Path.Matrix)
		}
		b := el.Path.Path.Bounds()
		if !m.IsIdentity() {
			b = b.Transform(m)
		}
		return b, true
	case SceneElementText:
		if el.Text == nil {
			return gfxgo.Rect{}, false
		}
		m := eff
		if !el.Text.Matrix.IsZero() && !el.Text.Matrix.IsIdentity() {
			m = m.Mul(el.Text.Matrix)
		}
		w := math.Max(el.Text.Width, 1.0)
		h := math.Max(el.Text.Height, math.Max(el.Text.FontSize, 1.0))
		b := gfxgo.RectXYWH(el.Text.X, el.Text.Y, w, h)
		if !m.IsIdentity() {
			b = b.Transform(m)
		}
		return b, true
	case SceneElementImage:
		if el.Image == nil {
			return gfxgo.Rect{}, false
		}
		m := eff
		if !el.Image.Matrix.IsZero() && !el.Image.Matrix.IsIdentity() {
			m = m.Mul(el.Image.Matrix)
		}
		b := el.Image.Bounds
		if !m.IsIdentity() {
			b = b.Transform(m)
		}
		return b, true
	}
	return gfxgo.Rect{}, false
}

// timelineMatchElementState 按最具体优先顺序(段落/背景/整形状)为单个图元查找对应时间轴目标状态
// 入参: el 场景图元, states 目标状态映射表
// 返回: *timelineTargetState 命中的目标状态指针，无动画作用于此图元时返回nil
func timelineMatchElementState(el SceneElement, states map[string]*timelineTargetState) *timelineTargetState {
	if el.ShapeID == "" {
		return nil
	}
	if strings.HasPrefix(el.BuildTarget, "p:") {
		if st, ok := states[el.ShapeID+"#"+el.BuildTarget]; ok {
			return st
		}
	} else if el.BuildTarget == "bg" {
		if st, ok := states[el.ShapeID+"#bg"]; ok {
			return st
		}
	}
	if st, ok := states[el.ShapeID]; ok {
		return st
	}
	return nil
}

// timelineEvalTrackProgress 按持续时长、重复次数、自动反向与Accel/Decel曲线计算轨道归一化有效进度
// 入参: tr 动画轨道, localMs 自轨道开始起流逝的毫秒数
// 返回: float64 经缓动后的有效进度[0,1], bool 轨道是否已完全结束
func timelineEvalTrackProgress(tr SlideTimelineTrack, localMs float64) (float64, bool) {
	dur := tr.DurationMs
	if !isFiniteFloat(dur) || dur <= 0 {
		return 1.0, true
	}
	if !isFiniteFloat(localMs) || localMs < 0 {
		localMs = 0
	}
	cycles := tr.RepeatCount
	if !isFiniteFloat(cycles) || cycles <= 0 {
		cycles = 1.0
	}
	cycleDur := dur
	if tr.AutoReverse {
		cycleDur *= 2.0
	}
	rawCycles := localMs / cycleDur
	if !isFiniteFloat(rawCycles) {
		return 1.0, true
	}
	if !tr.RepeatIndefinite && rawCycles >= cycles {
		if tr.AutoReverse {
			return 0.0, true
		}
		return 1.0, true
	}
	cycFrac := math.Mod(rawCycles, 1.0)
	if !isFiniteFloat(cycFrac) || cycFrac < 0 {
		cycFrac = 0
	}
	if tr.AutoReverse {
		if cycFrac <= 0.5 {
			cycFrac *= 2.0
		} else {
			cycFrac = (1.0 - cycFrac) * 2.0
		}
	}
	return pptxAnimEase(cycFrac, tr.Accel, tr.Decel), false
}

// pptxAnimEase 按ECMA-376三段式加速-匀速-减速曲线计算缓动进度
// 入参: t 线性进度[0,1], accel 加速段比例[0,1], decel 减速段比例[0,1]
// 返回: float64 缓动后进度[0,1]
func pptxAnimEase(t, accel, decel float64) float64 {
	if !isFiniteFloat(t) {
		t = 0
	}
	if !isFiniteFloat(accel) {
		accel = 0
	}
	if !isFiniteFloat(decel) {
		decel = 0
	}
	t = clamp01(t)
	a := clamp01(accel)
	d := clamp01(decel)
	if a+d > 1.0 {
		s := a + d
		a /= s
		d /= s
	}
	if a <= 1e-6 && d <= 1e-6 {
		return t
	}
	vMax := 2.0 / (2.0 - a - d)
	if t < a {
		return 0.5 * vMax * (t * t) / a
	}
	if t > 1.0-d {
		rem := 1.0 - t
		return 1.0 - 0.5*vMax*(rem*rem)/d
	}
	return 0.5*vMax*a + vMax*(t-a)
}

// timelineApplyTrackState 将单条轨道在进度p处的位移、缩放、旋转、不透明度、裁剪与变色状态叠加到目标状态
// 入参: st 目标状态指针, tr 动画轨道, p 缓动后进度[0,1], done 轨道是否结束, pageW/pageH 页面尺寸pt
func timelineApplyTrackState(st *timelineTargetState, tr SlideTimelineTrack, p float64, done bool, pageW, pageH float64) {
	if !isFiniteFloat(p) {
		p = 0
	}
	p = clamp01(p)
	if tr.EffectClass == "entr" {
		st.visible = true
	}
	rect := st.bounds
	if !st.hasBounds {
		rect = gfxgo.RectXYWH(0, 0, pageW, pageH)
	}
	if len(tr.MotionSamples) >= 2 {
		sx, sy := timelineSampleMotionAt(tr.MotionSamples, p)
		if isFiniteFloat(sx) && isFiniteFloat(sy) {
			if nx := st.dx + sx*pageW; isFiniteFloat(nx) {
				st.dx = nx
			}
			if ny := st.dy + sy*pageH; isFiniteFloat(ny) {
				st.dy = ny
			}
		}
	}
	vars := map[string]float64{
		"#ppt_x": rect.Center().X / pageW,
		"#ppt_y": rect.Center().Y / pageH,
		"#ppt_w": rect.Width() / pageW,
		"#ppt_h": rect.Height() / pageH,
		"$":      p,
		"t":      p,
	}
	if len(tr.AttrTracks) > 0 {
		timelineApplyAttrTracks(st, tr.AttrTracks, p, vars, pageW, pageH, rect)
	} else {
		isExit := tr.EffectClass == "exit"
		switch tr.BehaviorKind {
		case "appear":
			if isExit && done {
				st.visible = false
			}
		case "fly":
			ox, oy := 0.0, 0.0
			switch tr.Direction {
			case "fromTop":
				oy = -(rect.Max.Y + 4.0)
			case "fromLeft":
				ox = -(rect.Max.X + 4.0)
			case "fromRight":
				ox = (pageW - rect.Min.X) + 4.0
			default:
				oy = (pageH - rect.Min.Y) + 4.0
			}
			f := 1.0 - p
			if isExit {
				f = p
			}
			if nx := st.dx + ox*f; isFiniteFloat(nx) {
				st.dx = nx
			}
			if ny := st.dy + oy*f; isFiniteFloat(ny) {
				st.dy = ny
			}
		case "zoom":
			sc := math.Max(p, 0.01)
			op := p
			if isExit {
				sc = math.Max(1.0-p, 0.01)
				op = 1.0 - p
			}
			if nsx := st.scaleX * sc; isFiniteFloat(nsx) {
				st.scaleX = nsx
			}
			if nsy := st.scaleY * sc; isFiniteFloat(nsy) {
				st.scaleY = nsy
			}
			st.opacity *= clamp01(op)
		case "scale":
			bx := tr.ByX
			by := tr.ByY
			if !isFiniteFloat(bx) {
				bx = 0
			}
			if !isFiniteFloat(by) {
				by = 0
			}
			if bx == 0 && by == 0 {
				bx, by = 1.5, 1.5
			} else if bx == 0 {
				bx = 1.0
			} else if by == 0 {
				by = 1.0
			}
			if nsx := st.scaleX * (1.0 + (bx-1.0)*p); isFiniteFloat(nsx) {
				st.scaleX = nsx
			}
			if nsy := st.scaleY * (1.0 + (by-1.0)*p); isFiniteFloat(nsy) {
				st.scaleY = nsy
			}
		case "rot":
			ang := tr.Angle
			if !isFiniteFloat(ang) {
				ang = 0
			}
			delta := 0.0
			if ang == 0 {
				if tr.PresetName == "teeter" {
					delta = math.Sin(p*2.0*math.Pi) * 15.0
				} else {
					delta = 360.0 * p
				}
			} else {
				delta = ang * p
			}
			if nr := st.rotDeg + delta; isFiniteFloat(nr) {
				st.rotDeg = nr
			}
		case "opacity":
			if tr.PresetName == "shimmer" || tr.PresetName == "flicker" {
				st.opacity *= clamp01(0.65 + 0.35*math.Cos(p*4.0*math.Pi))
			} else {
				st.opacity *= clamp01(1.0 - 0.5*p)
			}
		case "pulse":
			pulseScale := 1.0 + 0.15*math.Sin(p*math.Pi)
			if nsx := st.scaleX * pulseScale; isFiniteFloat(nsx) {
				st.scaleX = nsx
			}
			if nsy := st.scaleY * pulseScale; isFiniteFloat(nsy) {
				st.scaleY = nsy
			}
		case "color":
			if tr.TargetColor != nil {
				fc := *tr.TargetColor
				if tr.FromColor != nil {
					fc = *tr.FromColor
				} else {
					fc = gfxgo.Color{R: 1, G: 1, B: 1, A: 1}
				}
				c := lerpColor(fc, *tr.TargetColor, p)
				st.colorTint = &c
			}
		case "filter":
			fn := strings.ToLower(strings.TrimSpace(tr.Filter))
			if fn == "" || fn == "fade" || fn == "dissolve" {
				if isExit {
					st.opacity *= clamp01(1.0 - p)
				} else {
					st.opacity *= clamp01(p)
				}
			} else if !done {
				cp := timelineBuildFilterClipPath(fn, tr.Direction, p, rect, isExit)
				if !cp.Empty() {
					st.clipPath = &cp
				}
			}
		}
	}
	if tr.EffectClass == "exit" && done {
		st.visible = false
	}
	if done {
		switch tr.AfterEffect {
		case "hide":
			st.visible = false
		case "dim":
			if tr.DimColor != nil {
				dc := *tr.DimColor
				st.colorTint = &dc
			} else {
				st.opacity *= 0.45
			}
		}
	}
}

// timelineApplyAttrTracks 求值轨道上的自定义关键帧属性并更新目标瞬时状态
// 入参: st 目标状态指针, tracks 属性轨道切片, p 进度[0,1], vars 公式变量表, pageW/pageH 页面尺寸pt, rect 目标包围盒
func timelineApplyAttrTracks(st *timelineTargetState, tracks []SlideTimelineAttrTrack, p float64, vars map[string]float64, pageW, pageH float64, rect gfxgo.Rect) {
	baseDX := st.dx
	baseDY := st.dy
	baseScaleX := st.scaleX
	if !isFiniteFloat(baseScaleX) || baseScaleX <= 0 {
		baseScaleX = 1.0
	}
	baseScaleY := st.scaleY
	if !isFiniteFloat(baseScaleY) || baseScaleY <= 0 {
		baseScaleY = 1.0
	}
	effVars := vars
	if effVars == nil && pageW > 0 && pageH > 0 {
		effVars = map[string]float64{
			"#ppt_x": rect.Center().X / pageW,
			"#ppt_y": rect.Center().Y / pageH,
			"#ppt_w": rect.Width() / pageW,
			"#ppt_h": rect.Height() / pageH,
			"$":      p,
			"t":      p,
		}
	}
	for _, at := range tracks {
		if len(at.Keyframes) == 0 {
			continue
		}
		attr := strings.ToLower(strings.TrimSpace(at.AttrName))
		val, strVal, clrVal, hasNum := timelineEvalAttrTrack(at, p, effVars)
		if hasNum && !isFiniteFloat(val) {
			hasNum = false
		}
		switch attr {
		case "ppt_x":
			if hasNum {
				if nx := baseDX + (val*pageW - rect.Center().X); isFiniteFloat(nx) {
					st.dx = nx
				}
			}
		case "ppt_y":
			if hasNum {
				if ny := baseDY + (val*pageH - rect.Center().Y); isFiniteFloat(ny) {
					st.dy = ny
				}
			}
		case "ppt_w":
			if hasNum && rect.Width() > 1e-4 {
				if nsx := math.Max(baseScaleX*math.Max((val*pageW)/rect.Width(), 0.01), 0.01); isFiniteFloat(nsx) {
					st.scaleX = nsx
				}
			}
		case "ppt_h":
			if hasNum && rect.Height() > 1e-4 {
				if nsy := math.Max(baseScaleY*math.Max((val*pageH)/rect.Height(), 0.01), 0.01); isFiniteFloat(nsy) {
					st.scaleY = nsy
				}
			}
		case "ppt_r", "r":
			if hasNum {
				if nr := st.rotDeg + val; isFiniteFloat(nr) {
					st.rotDeg = nr
				}
			}
		case "style.opacity":
			if hasNum {
				st.opacity *= clamp01(val)
			}
		case "style.visibility":
			low := strings.ToLower(strings.TrimSpace(strVal))
			if low == "hidden" {
				st.visible = false
			} else if low == "visible" {
				st.visible = true
			}
		case "fillcolor", "style.color", "stroke.color":
			if clrVal != nil {
				c := *clrVal
				st.colorTint = &c
			}
		}
	}
}

// timelineEvalAttrTrack 在进度p处插值单条属性轨道关键帧并支持fmla公式求值
// 入参: at 属性轨道, p 进度[0,1], vars 公式变量表
// 返回: float64 插值数值, string 字符串值, *gfxgo.Color 颜色值, bool 是否产生有效数值
func timelineEvalAttrTrack(at SlideTimelineAttrTrack, p float64, vars map[string]float64) (float64, string, *gfxgo.Color, bool) {
	kfs := at.Keyframes
	if len(kfs) == 0 {
		return 0, "", nil, false
	}
	if !isFiniteFloat(p) {
		p = 0
	}
	p = clamp01(p)
	evalKF := func(kf SlideTimelineKeyframe) (float64, bool) {
		if kf.Formula != "" {
			if v, ok := evalPPTXAnimFormula(kf.Formula, vars); ok && isFiniteFloat(v) {
				return v, true
			}
		}
		if kf.HasNumeric && isFiniteFloat(kf.Numeric) {
			return kf.Numeric, true
		}
		if kf.Value != "" {
			if v, ok := evalPPTXAnimFormula(kf.Value, vars); ok && isFiniteFloat(v) {
				return v, true
			}
		}
		return 0, false
	}
	kfProg := func(kf SlideTimelineKeyframe) float64 {
		if !isFiniteFloat(kf.Progress) {
			return 0
		}
		return clamp01(kf.Progress)
	}
	if len(kfs) == 1 || p <= kfProg(kfs[0]) {
		v, ok := evalKF(kfs[0])
		return v, kfs[0].Value, cloneColorPtr(kfs[0].Color), ok
	}
	last := kfs[len(kfs)-1]
	if p >= kfProg(last) {
		v, ok := evalKF(last)
		return v, last.Value, cloneColorPtr(last.Color), ok
	}
	for i := 0; i < len(kfs)-1; i++ {
		a, b := kfs[i], kfs[i+1]
		pa, pb := kfProg(a), kfProg(b)
		if p < pa || p > pb {
			continue
		}
		span := pb - pa
		frac := 0.0
		if isFiniteFloat(span) && span > 1e-9 {
			frac = clamp01((p - pa) / span)
		}
		if at.CalcMode == "discrete" {
			v, ok := evalKF(a)
			return v, a.Value, cloneColorPtr(a.Color), ok
		}
		if a.Color != nil && b.Color != nil {
			c := lerpColor(*a.Color, *b.Color, frac)
			return 0, "", &c, false
		}
		va, oka := evalKF(a)
		vb, okb := evalKF(b)
		if oka && okb {
			if frac <= 0 {
				return va, a.Value, nil, true
			}
			if frac >= 1 {
				return vb, b.Value, nil, true
			}
			res := (1.0-frac)*va + frac*vb
			if isFiniteFloat(res) {
				return res, a.Value, nil, true
			}
			return va, a.Value, nil, true
		}
		if oka {
			return va, a.Value, nil, true
		}
		return 0, a.Value, cloneColorPtr(a.Color), false
	}
	v, ok := evalKF(last)
	return v, last.Value, cloneColorPtr(last.Color), ok
}

// evalPPTXAnimFormula 求值ECMA-376动画关键帧数学公式表达式（支持#ppt_x/#ppt_y/#ppt_w/#ppt_h/$与常用三角/数学函数）
// 入参: fmla 公式表达式字符串, vars 环境变量表
// 返回: float64 求值结果, bool 是否成功解析与求值
func evalPPTXAnimFormula(fmla string, vars map[string]float64) (float64, bool) {
	s := strings.TrimSpace(fmla)
	if s == "" {
		return 0, false
	}
	p := &timelineExprParser{src: s, vars: vars}
	v := p.parseAddSub()
	p.skipWS()
	if p.err || p.pos < len(p.src) || !isFiniteFloat(v) {
		return 0, false
	}
	return v, true
}

// samplePPTXMotionPath 解析ECMA-376动画运动路径字符串并按弧长均匀采样为归一化点列
// 入参: pathData VML/PPTX运动路径指令串, steps 期望采样段数
// 返回: []SlideTimelineMotionSample 均匀采样后的运动路径点列表
func samplePPTXMotionPath(pathData string, steps int) []SlideTimelineMotionSample {
	tokens := timelineTokenizeMotionPath(pathData)
	if len(tokens) == 0 {
		return nil
	}
	if steps < 4 {
		steps = 4
	}
	var rawPts []gfxgo.Point
	curX, curY := 0.0, 0.0
	startX, startY := 0.0, 0.0
	i := 0
	readNum := func() (float64, bool) {
		if i >= len(tokens) {
			return 0, false
		}
		v, err := strconv.ParseFloat(tokens[i], 64)
		if err != nil || !isFiniteFloat(v) {
			return 0, false
		}
		i++
		return v, true
	}
	cmd := ""
parseLoop:
	for i < len(tokens) {
		prevI := i
		tk := tokens[i]
		if len(tk) == 1 && ((tk[0] >= 'A' && tk[0] <= 'Z') || (tk[0] >= 'a' && tk[0] <= 'z')) {
			cmd = tk
			i++
		}
		switch cmd {
		case "M", "m":
			x, ok1 := readNum()
			y, ok2 := readNum()
			if !ok1 || !ok2 {
				break parseLoop
			}
			if cmd == "m" {
				curX += x
				curY += y
			} else {
				curX, curY = x, y
			}
			startX, startY = curX, curY
			rawPts = append(rawPts, gfxgo.Pt(curX, curY))
			if cmd == "M" {
				cmd = "L"
			} else {
				cmd = "l"
			}
		case "L", "l":
			x, ok1 := readNum()
			y, ok2 := readNum()
			if !ok1 || !ok2 {
				break parseLoop
			}
			if cmd == "l" {
				curX += x
				curY += y
			} else {
				curX, curY = x, y
			}
			if len(rawPts) == 0 {
				rawPts = append(rawPts, gfxgo.Pt(0, 0))
			}
			rawPts = append(rawPts, gfxgo.Pt(curX, curY))
		case "H", "h":
			x, ok := readNum()
			if !ok {
				break parseLoop
			}
			if cmd == "h" {
				curX += x
			} else {
				curX = x
			}
			rawPts = append(rawPts, gfxgo.Pt(curX, curY))
		case "V", "v":
			y, ok := readNum()
			if !ok {
				break parseLoop
			}
			if cmd == "v" {
				curY += y
			} else {
				curY = y
			}
			rawPts = append(rawPts, gfxgo.Pt(curX, curY))
		case "C", "c":
			x1, ok1 := readNum()
			y1, ok2 := readNum()
			x2, ok3 := readNum()
			y2, ok4 := readNum()
			x3, ok5 := readNum()
			y3, ok6 := readNum()
			if !(ok1 && ok2 && ok3 && ok4 && ok5 && ok6) {
				break parseLoop
			}
			if cmd == "c" {
				x1 += curX
				y1 += curY
				x2 += curX
				y2 += curY
				x3 += curX
				y3 += curY
			}
			if len(rawPts) == 0 {
				rawPts = append(rawPts, gfxgo.Pt(curX, curY))
			}
			const sub = 12
			for s := 1; s <= sub; s++ {
				u := float64(s) / float64(sub)
				iu := 1.0 - u
				bx := iu*iu*iu*curX + 3*iu*iu*u*x1 + 3*iu*u*u*x2 + u*u*u*x3
				by := iu*iu*iu*curY + 3*iu*iu*u*y1 + 3*iu*u*u*y2 + u*u*u*y3
				rawPts = append(rawPts, gfxgo.Pt(bx, by))
			}
			curX, curY = x3, y3
		case "Q", "q":
			x1, ok1 := readNum()
			y1, ok2 := readNum()
			x2, ok3 := readNum()
			y2, ok4 := readNum()
			if !(ok1 && ok2 && ok3 && ok4) {
				break parseLoop
			}
			if cmd == "q" {
				x1 += curX
				y1 += curY
				x2 += curX
				y2 += curY
			}
			if len(rawPts) == 0 {
				rawPts = append(rawPts, gfxgo.Pt(curX, curY))
			}
			const sub = 10
			for s := 1; s <= sub; s++ {
				u := float64(s) / float64(sub)
				iu := 1.0 - u
				bx := iu*iu*curX + 2*iu*u*x1 + u*u*x2
				by := iu*iu*curY + 2*iu*u*y1 + u*u*y2
				rawPts = append(rawPts, gfxgo.Pt(bx, by))
			}
			curX, curY = x2, y2
		case "Z", "z":
			curX, curY = startX, startY
			rawPts = append(rawPts, gfxgo.Pt(curX, curY))
			cmd = ""
		case "E", "e":
			break parseLoop
		default:
			i++
		}
		if i == prevI {
			break parseLoop
		}
	}
	if len(rawPts) < 2 {
		return nil
	}
	resampled := timelineResamplePolyline(rawPts, false, steps+1)
	out := make([]SlideTimelineMotionSample, len(resampled))
	for idx, pt := range resampled {
		out[idx] = SlideTimelineMotionSample{
			T: float64(idx) / float64(len(resampled)-1),
			X: pt.X,
			Y: pt.Y,
		}
	}
	return out
}

// timelineTokenizeMotionPath 将运动路径字符串拆分为命令字母与合法浮点数值词元序列
// 入参: s 运动路径字符串
// 返回: []string 词元切片
func timelineTokenizeMotionPath(s string) []string {
	var out []string
	n := len(s)
	i := 0
	for i < n {
		c := s[i]
		if c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == ',' {
			i++
			continue
		}
		if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') {
			out = append(out, s[i:i+1])
			i++
			continue
		}
		if c != '+' && c != '-' && c != '.' && !(c >= '0' && c <= '9') {
			i++
			continue
		}
		st := i
		if c == '+' || c == '-' {
			i++
		}
		hasDigit := false
		hasDot := false
		invalid := false
		for i < n {
			ch := s[i]
			if ch >= '0' && ch <= '9' {
				hasDigit = true
				i++
			} else if ch == '.' {
				if hasDot {
					invalid = true
				}
				hasDot = true
				i++
			} else {
				break
			}
		}
		if hasDigit && i < n && (s[i] == 'e' || s[i] == 'E') {
			j := i + 1
			hasExpSign := false
			if j < n && (s[j] == '+' || s[j] == '-') {
				hasExpSign = true
				j++
			}
			hasExpDigit := false
			for j < n && s[j] >= '0' && s[j] <= '9' {
				hasExpDigit = true
				j++
			}
			if hasExpDigit {
				i = j
				if i < n && s[i] == '.' {
					invalid = true
				}
			} else if hasExpSign {
				invalid = true
				i = j
			} else if i+1 < n && s[i+1] != ' ' && s[i+1] != '\t' && s[i+1] != '\r' && s[i+1] != '\n' && s[i+1] != ',' {
				invalid = true
			}
		}
		if invalid || !hasDigit {
			return out
		}
		tok := s[st:i]
		v, err := strconv.ParseFloat(tok, 64)
		if err != nil || !isFiniteFloat(v) {
			return out
		}
		out = append(out, tok)
	}
	return out
}

// timelineSampleMotionAt 按归一化进度t在已采样运动路径点列中线性插值归一化位移
// 入参: samples 运动路径采样点列, t 进度[0,1]
// 返回: float64 归一化水平位移, float64 归一化垂直位移
func timelineSampleMotionAt(samples []SlideTimelineMotionSample, t float64) (float64, float64) {
	if len(samples) == 0 {
		return 0, 0
	}
	if !isFiniteFloat(t) {
		t = 0
	}
	t = clamp01(t)
	safePt := func(s SlideTimelineMotionSample) (float64, float64) {
		if !isFiniteFloat(s.X) || !isFiniteFloat(s.Y) {
			return 0, 0
		}
		return s.X, s.Y
	}
	if len(samples) == 1 || t <= 0 {
		return safePt(samples[0])
	}
	last := samples[len(samples)-1]
	if t >= 1 {
		return safePt(last)
	}
	fIdx := t * float64(len(samples)-1)
	lo := int(math.Floor(fIdx))
	if lo < 0 {
		lo = 0
	}
	if lo >= len(samples)-1 {
		return safePt(last)
	}
	frac := clamp01(fIdx - float64(lo))
	ax, ay := safePt(samples[lo])
	bx, by := safePt(samples[lo+1])
	rx := (1.0-frac)*ax + frac*bx
	ry := (1.0-frac)*ay + frac*by
	if !isFiniteFloat(rx) || !isFiniteFloat(ry) {
		return ax, ay
	}
	return rx, ry
}

// timelineBuildTargetMatrix 根据目标瞬时状态构造绕包围盒中心的缩放、旋转与平移复合矩阵
// 入参: st 目标瞬时状态指针
// 返回: gfxgo.Matrix 合成仿射变换矩阵
func timelineBuildTargetMatrix(st *timelineTargetState) gfxgo.Matrix {
	if st == nil {
		return gfxgo.Identity()
	}
	sx, sy := st.scaleX, st.scaleY
	rotDeg := st.rotDeg
	dx, dy := st.dx, st.dy
	if !isFiniteFloat(sx) {
		sx = 1
	}
	if !isFiniteFloat(sy) {
		sy = 1
	}
	if !isFiniteFloat(rotDeg) {
		rotDeg = 0
	}
	if !isFiniteFloat(dx) {
		dx = 0
	}
	if !isFiniteFloat(dy) {
		dy = 0
	}
	needScale := math.Abs(sx-1.0) > 1e-4 || math.Abs(sy-1.0) > 1e-4
	needRot := math.Abs(rotDeg) > 1e-4
	needTrans := math.Abs(dx) > 1e-4 || math.Abs(dy) > 1e-4
	if !needScale && !needRot && !needTrans {
		return gfxgo.Identity()
	}
	c := st.bounds.Center()
	if !isFiniteFloat(c.X) || !isFiniteFloat(c.Y) {
		c = gfxgo.Pt(0, 0)
	}
	mat := gfxgo.Identity()
	if needTrans {
		mat = mat.Mul(gfxgo.Translate(dx, dy))
	}
	if needRot || needScale {
		mat = mat.Mul(gfxgo.Translate(c.X, c.Y))
		if needRot {
			mat = mat.Mul(gfxgo.Rotate(rotDeg * math.Pi / 180.0))
		}
		if needScale {
			mat = mat.Mul(gfxgo.Scale(sx, sy))
		}
		mat = mat.Mul(gfxgo.Translate(-c.X, -c.Y))
	}
	if !mat.Finite() {
		return gfxgo.Identity()
	}
	return mat
}

// timelineSlideVector 根据方向码与归一化进度计算推入、覆盖与揭开切换的源页与目标页偏移量
// 入参: dir 切换方向码(l/r/u/d/lu/ru/ld/rd), w/h 页面尺寸pt, p 进度[0,1]
// 返回: float64 源页X偏移, float64 源页Y偏移, float64 目标页X偏移, float64 目标页Y偏移
func timelineSlideVector(dir string, w, h, p float64) (float64, float64, float64, float64) {
	dx, dy := -1.0, 0.0
	switch dir {
	case "r", "right":
		dx, dy = 1.0, 0.0
	case "u", "up":
		dx, dy = 0.0, -1.0
	case "d", "down":
		dx, dy = 0.0, 1.0
	case "lu":
		dx, dy = -1.0, -1.0
	case "ru":
		dx, dy = 1.0, -1.0
	case "ld":
		dx, dy = -1.0, 1.0
	case "rd":
		dx, dy = 1.0, 1.0
	}
	return dx * w * p, dy * h * p, -dx * w * (1.0 - p), -dy * h * (1.0 - p)
}

// timelineBuildFilterClipPath 为擦除、劈裂、百叶窗、盒状、圆形、菱形、十字、棋盘、楔入、轮子与阶梯滤镜构造矢量裁剪路径
// 入参: filter 滤镜类型名, dir 方向参数, progress 进度[0,1], rect 目标矩形, isExit true为退出反向裁切
// 返回: gfxgo.Path 构造后的矢量裁剪路径
func timelineBuildFilterClipPath(filter, dir string, progress float64, rect gfxgo.Rect, isExit bool) gfxgo.Path {
	p := clamp01(progress)
	if isExit {
		p = 1.0 - p
	}
	if rect.Empty() || p <= 1e-4 {
		return gfxgo.Path{}
	}
	var pb gfxgo.PathBuilder
	w, h := rect.Width(), rect.Height()
	x0, y0 := rect.Min.X, rect.Min.Y
	cx, cy := rect.Center().X, rect.Center().Y
	if p >= 1.0-1e-4 {
		pb.AddRect(rect)
		return pb.Build()
	}
	switch strings.ToLower(strings.TrimSpace(filter)) {
	case "wipe":
		switch strings.ToLower(strings.TrimSpace(dir)) {
		case "down", "d", "fromtop":
			pb.AddRect(gfxgo.RectXYWH(x0, y0, w, h*p))
		case "left", "l", "fromright":
			pb.AddRect(gfxgo.RectXYWH(x0+w*(1.0-p), y0, w*p, h))
		case "right", "r", "fromleft":
			pb.AddRect(gfxgo.RectXYWH(x0, y0, w*p, h))
		default:
			pb.AddRect(gfxgo.RectXYWH(x0, y0+h*(1.0-p), w, h*p))
		}
	case "blinds", "randombar":
		const strips = 6
		isVert := strings.Contains(strings.ToLower(dir), "vert")
		if isVert {
			sw := w / float64(strips)
			for i := 0; i < strips; i++ {
				pb.AddRect(gfxgo.RectXYWH(x0+float64(i)*sw, y0, sw*p, h))
			}
		} else {
			sh := h / float64(strips)
			for i := 0; i < strips; i++ {
				pb.AddRect(gfxgo.RectXYWH(x0, y0+float64(i)*sh, w, sh*p))
			}
		}
	case "box":
		bw, bh := w*p, h*p
		pb.AddRect(gfxgo.RectXYWH(cx-bw*0.5, cy-bh*0.5, bw, bh))
	case "circle":
		r := math.Hypot(w*0.5, h*0.5) * p
		const segs = 32
		for i := 0; i < segs; i++ {
			a := 2.0 * math.Pi * float64(i) / float64(segs)
			pt := gfxgo.Pt(cx+r*math.Cos(a), cy+r*math.Sin(a))
			if i == 0 {
				pb.MoveTo(pt)
			} else {
				pb.LineTo(pt)
			}
		}
		pb.Close()
	case "diamond":
		rx := (w*0.5 + h*0.5) * p
		ry := rx
		pb.MoveTo(gfxgo.Pt(cx, cy-ry))
		pb.LineTo(gfxgo.Pt(cx+rx, cy))
		pb.LineTo(gfxgo.Pt(cx, cy+ry))
		pb.LineTo(gfxgo.Pt(cx-rx, cy))
		pb.Close()
	case "plus":
		bw, bh := w*p, h*p
		pb.AddRect(gfxgo.RectXYWH(cx-bw*0.5, y0, bw, h))
		pb.AddRect(gfxgo.RectXYWH(x0, cy-bh*0.5, w, bh))
	case "barn":
		low := strings.ToLower(dir)
		isHorz := strings.Contains(low, "horz") || strings.Contains(low, "horizontal")
		isIn := strings.HasPrefix(low, "in")
		if isHorz {
			if isIn {
				sh := h * 0.5 * p
				pb.AddRect(gfxgo.RectXYWH(x0, y0, w, sh))
				pb.AddRect(gfxgo.RectXYWH(x0, y0+h-sh, w, sh))
			} else {
				sh := h * p
				pb.AddRect(gfxgo.RectXYWH(x0, cy-sh*0.5, w, sh))
			}
		} else if isIn {
			sw := w * 0.5 * p
			pb.AddRect(gfxgo.RectXYWH(x0, y0, sw, h))
			pb.AddRect(gfxgo.RectXYWH(x0+w-sw, y0, sw, h))
		} else {
			sw := w * p
			pb.AddRect(gfxgo.RectXYWH(cx-sw*0.5, y0, sw, h))
		}
	case "wedge":
		r := math.Hypot(w, h)
		halfSpan := math.Pi * p
		startAng := -math.Pi*0.5 - halfSpan
		endAng := -math.Pi*0.5 + halfSpan
		timelineAddSectorToBuilder(&pb, cx, cy, r, startAng, endAng)
	case "wheel":
		spokes, err := strconv.Atoi(strings.TrimSpace(dir))
		if err != nil || spokes < 1 {
			spokes = 1
		}
		if spokes > 8 {
			spokes = 8
		}
		r := math.Hypot(w, h)
		sliceAng := (2.0 * math.Pi) / float64(spokes)
		for i := 0; i < spokes; i++ {
			sa := -math.Pi*0.5 + float64(i)*sliceAng
			ea := sa + sliceAng*p
			timelineAddSectorToBuilder(&pb, cx, cy, r, sa, ea)
		}
	case "checkerboard":
		const cols, rows = 8, 6
		cw, ch := w/float64(cols), h/float64(rows)
		for r := 0; r < rows; r++ {
			for c := 0; c < cols; c++ {
				if (r+c)%2 == 0 {
					pb.AddRect(gfxgo.RectXYWH(x0+float64(c)*cw, y0+float64(r)*ch, cw*p, ch))
				} else if p > 0.5 {
					subP := (p - 0.5) * 2.0
					pb.AddRect(gfxgo.RectXYWH(x0+float64(c)*cw, y0+float64(r)*ch, cw*subP, ch))
				}
			}
		}
	case "strips":
		diag := (w + h) * p
		pb.MoveTo(gfxgo.Pt(x0, y0))
		pb.LineTo(gfxgo.Pt(x0+diag, y0))
		pb.LineTo(gfxgo.Pt(x0, y0+diag))
		pb.Close()
	default:
		pb.AddRect(gfxgo.RectXYWH(x0, y0, w*p, h))
	}
	return pb.Build()
}

// timelineAddSectorToBuilder 向PathBuilder追加单个以(cx,cy)为圆心的扇形闭合路径
// 入参: pb 路径构造器指针, cx/cy 圆心坐标, r 半径, startAng/endAng 起止弧度
func timelineAddSectorToBuilder(pb *gfxgo.PathBuilder, cx, cy, r, startAng, endAng float64) {
	span := endAng - startAng
	if span <= 1e-6 {
		return
	}
	steps := max(int(math.Ceil(span/(math.Pi/16.0))), 2)
	pb.MoveTo(gfxgo.Pt(cx, cy))
	for i := 0; i <= steps; i++ {
		a := startAng + span*float64(i)/float64(steps)
		pb.LineTo(gfxgo.Pt(cx+r*math.Cos(a), cy+r*math.Sin(a)))
	}
	pb.Close()
}

// timelineApplyColorTintToElement 将颜色动画或变暗色应用到单个路径或文本图元副本
// 入参: el 目标场景图元指针, tint 目标颜色
func timelineApplyColorTintToElement(el *SceneElement, tint gfxgo.Color) {
	if el == nil {
		return
	}
	switch el.Kind {
	case SceneElementPath:
		if el.Path != nil {
			cp := *el.Path
			if cp.Fill.Kind == ScenePaintSolid {
				cp.Fill = SolidScenePaint(tint)
			}
			el.Path = &cp
		}
	case SceneElementText:
		if el.Text != nil {
			cp := *el.Text
			cp.Color = tint
			if cp.Fill != nil && cp.Fill.Kind == ScenePaintSolid {
				fp := SolidScenePaint(tint)
				cp.Fill = &fp
			}
			el.Text = &cp
		}
	}
}

// timelineBakeMatrixIntoElement 将父级组矩阵前乘烘焙进叶子图元局部矩阵以便独立变换
// 入参: el 目标场景图元指针, mat 父级累计矩阵
func timelineBakeMatrixIntoElement(el *SceneElement, mat gfxgo.Matrix) {
	if el == nil || mat.IsZero() || mat.IsIdentity() {
		return
	}
	switch el.Kind {
	case SceneElementPath:
		if el.Path != nil {
			cp := *el.Path
			if cp.Matrix.IsZero() {
				cp.Matrix = mat
			} else {
				cp.Matrix = mat.Mul(cp.Matrix)
			}
			el.Path = &cp
		}
	case SceneElementText:
		if el.Text != nil {
			cp := *el.Text
			if cp.Matrix.IsZero() {
				cp.Matrix = mat
			} else {
				cp.Matrix = mat.Mul(cp.Matrix)
			}
			el.Text = &cp
		}
	case SceneElementImage:
		if el.Image != nil {
			cp := *el.Image
			if cp.Matrix.IsZero() {
				cp.Matrix = mat
			} else {
				cp.Matrix = mat.Mul(cp.Matrix)
			}
			el.Image = &cp
		}
	}
}

// timelineAppendOpacityWrappedElems 将一组图元以统一变换矩阵与不透明度包裹透明组后追加至目标列表
// 入参: dst 输出图元切片指针, elems 待追加图元列表, mat 组局部矩阵, opacity 不透明度[0,1]
func timelineAppendOpacityWrappedElems(dst *[]SceneElement, elems []SceneElement, mat gfxgo.Matrix, opacity float64) {
	if len(elems) == 0 || opacity <= 1e-4 {
		return
	}
	needGrp := (!mat.IsZero() && !mat.IsIdentity()) || opacity < 1.0-1e-4
	if needGrp {
		gm := mat
		if gm.IsZero() {
			gm = gfxgo.Identity()
		}
		*dst = append(*dst, SceneElement{
			Kind:  SceneElementGroupPush,
			Group: &SceneGroup{Opacity: clamp01(opacity), BlendMode: gfxgo.BlendNormal, Isolated: opacity < 1.0-1e-4, Matrix: gm},
		})
	}
	*dst = append(*dst, elems...)
	if needGrp {
		*dst = append(*dst, SceneElement{Kind: SceneElementGroupPop})
	}
}

// timelineFilterNonTextElems 从混合对象图元切片中筛选非文本背景或边框图元
// 入参: elems 对象全部图元切片
// 返回: []SceneElement 非文本图元切片
func timelineFilterNonTextElems(elems []SceneElement) []SceneElement {
	var out []SceneElement
	for _, el := range elems {
		if el.Kind != SceneElementText {
			out = append(out, el)
		}
	}
	return out
}

// SlideTimeline 编译并返回指定0基幻灯片索引的动态时间轴模型
// 入参: ctx 取消上下文, slideIndex 0基幻灯片索引
// 返回: *SlideTimeline 已编译动态时间轴, error 取消、非PPTX、越界或解析错误
func (r *Reader) SlideTimeline(ctx context.Context, slideIndex int) (*SlideTimeline, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	pp, ok := r.provider.(*pptxProvider)
	if !ok || pp == nil {
		return nil, ErrUnsupportedFormat
	}
	if slideIndex < 0 || slideIndex >= len(pp.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIndex, len(pp.slidePaths))
	}
	parsed, err := pp.pptxLoadSlide(slideIndex)
	if err != nil {
		return nil, err
	}
	sl := &Slide{
		Name:       parsed.slideName,
		Transition: parsed.slideTransition,
		Animations: parsed.animations,
		TimingRoot: parsed.timingRoot,
		BuildList:  parsed.buildList,
	}
	return CompileSlideTimeline(sl), nil
}

// ExpandSlideBuildSteps 将指定0基幻灯片的点击构建步骤按时间轴顺序展开为多帧互不遮挡的静态PageScene切片
// 入参: ctx 取消上下文, slideIndex 0基幻灯片索引
// 返回: []*PageScene 逐步展开的静态页面场景切片, error 取消、非PPTX、越界或渲染错误
func (r *Reader) ExpandSlideBuildSteps(ctx context.Context, slideIndex int) ([]*PageScene, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	pp, ok := r.provider.(*pptxProvider)
	if !ok || pp == nil {
		return nil, ErrUnsupportedFormat
	}
	if slideIndex < 0 || slideIndex >= len(pp.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIndex, len(pp.slidePaths))
	}
	parsed, err := pp.pptxLoadSlide(slideIndex)
	if err != nil {
		return nil, err
	}
	logicalPage := pp.pptxSlideLogicalPage(slideIndex)
	baseScene, err := r.getOrBuildPageScene(ctx, logicalPage)
	if err != nil {
		return nil, err
	}
	tl := CompileSlideTimeline(&Slide{
		Name:       parsed.slideName,
		Transition: parsed.slideTransition,
		Animations: parsed.animations,
		TimingRoot: parsed.timingRoot,
		BuildList:  parsed.buildList,
	})
	rawFrames := timelineExpandBuildSteps(baseScene, tl)
	materialize := r.sceneOutlineMode != SceneOutlineSkip
	frames := make([]*PageScene, len(rawFrames))
	for i, fr := range rawFrames {
		frames[i] = clonePageSceneForPublic(fr, true, materialize, nil)
	}
	return frames, nil
}

// SlideTimeline 携带上下文编译并返回内存Presentation中指定0基幻灯片索引的动态时间轴模型
// 入参: ctx 取消上下文，nil采用Background, slideIndex 0基幻灯片索引
// 返回: *SlideTimeline 已编译动态时间轴, error 取消、参数为空或越界错误
func (p *Presentation) SlideTimeline(ctx context.Context, slideIndex int) (*SlideTimeline, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if slideIndex < 0 || slideIndex >= len(p.Slides) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIndex, len(p.Slides))
	}
	return CompileSlideTimeline(p.Slides[slideIndex]), nil
}

// ExpandSlideBuildSteps 将内存Presentation中指定0基幻灯片的点击构建步骤展开为多帧静态PageScene切片
// 入参: ctx 取消上下文, slideIndex 0基幻灯片索引, opts 可选字体与渲染读取配置
// 返回: []*PageScene 逐步展开的静态页面场景切片, error 取消、越界或渲染错误
func (p *Presentation) ExpandSlideBuildSteps(ctx context.Context, slideIndex int, opts ...ReaderOption) ([]*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if slideIndex < 0 || slideIndex >= len(p.Slides) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIndex, len(p.Slides))
	}
	baseScene, err := p.PageScene(ctx, slideIndex, opts...)
	if err != nil {
		return nil, err
	}
	tl := CompileSlideTimeline(p.Slides[slideIndex])
	rawFrames := timelineExpandBuildSteps(baseScene, tl)
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	materialize := cfg.sceneOutlineMode != SceneOutlineSkip
	frames := make([]*PageScene, len(rawFrames))
	for i, fr := range rawFrames {
		frames[i] = clonePageSceneForPublic(fr, true, materialize, nil)
	}
	return frames, nil
}

// skipWS 跳过表达式解析器当前偏移后的全部空白字符
func (p *timelineExprParser) skipWS() {
	for p.pos < len(p.src) && (p.src[p.pos] == ' ' || p.src[p.pos] == '\t' || p.src[p.pos] == '\r' || p.src[p.pos] == '\n') {
		p.pos++
	}
}

// enterDepth 递增公式解析递归深度并在超限时置错返回false
// 返回: bool 未超限且允许继续递归时返回true
func (p *timelineExprParser) enterDepth() bool {
	if p.err || p.depth >= timelineExprMaxDepth {
		p.err = true
		return false
	}
	p.depth++
	return true
}

// parseAddSub 解析加减法级别算术表达式
// 返回: float64 表达式求值结果
func (p *timelineExprParser) parseAddSub() float64 {
	if !p.enterDepth() {
		return 0
	}
	defer func() { p.depth-- }()
	left := p.parseMulDiv()
	for !p.err {
		p.skipWS()
		if p.pos >= len(p.src) {
			break
		}
		op := p.src[p.pos]
		if op != '+' && op != '-' {
			break
		}
		p.pos++
		right := p.parseMulDiv()
		if op == '+' {
			left += right
		} else {
			left -= right
		}
	}
	return left
}

// parseMulDiv 解析乘除取模级别算术表达式
// 返回: float64 表达式求值结果
func (p *timelineExprParser) parseMulDiv() float64 {
	if !p.enterDepth() {
		return 0
	}
	defer func() { p.depth-- }()
	left := p.parsePow()
	for !p.err {
		p.skipWS()
		if p.pos >= len(p.src) {
			break
		}
		op := p.src[p.pos]
		if op != '*' && op != '/' && op != '%' {
			break
		}
		p.pos++
		right := p.parsePow()
		switch op {
		case '*':
			left *= right
		case '/':
			if math.Abs(right) < 1e-12 {
				p.err = true
				return 0
			}
			left /= right
		case '%':
			if math.Abs(right) < 1e-12 {
				p.err = true
				return 0
			}
			left = math.Mod(left, right)
		}
	}
	return left
}

// parsePow 解析右结合幂运算表达式
// 返回: float64 幂运算结果
func (p *timelineExprParser) parsePow() float64 {
	if !p.enterDepth() {
		return 0
	}
	defer func() { p.depth-- }()
	base := p.parseUnary()
	p.skipWS()
	if !p.err && p.pos < len(p.src) && p.src[p.pos] == '^' {
		p.pos++
		exp := p.parsePow()
		return math.Pow(base, exp)
	}
	return base
}

// parseUnary 解析一元正负号表达式
// 返回: float64 求值结果
func (p *timelineExprParser) parseUnary() float64 {
	if !p.enterDepth() {
		return 0
	}
	defer func() { p.depth-- }()
	p.skipWS()
	if p.pos < len(p.src) {
		if p.src[p.pos] == '+' {
			p.pos++
			return p.parseUnary()
		}
		if p.src[p.pos] == '-' {
			p.pos++
			return -p.parseUnary()
		}
	}
	return p.parsePrimary()
}

// parsePrimary 解析数字字面量、变量名、括号表达式与标准数学函数调用
// 返回: float64 基本项求值结果
func (p *timelineExprParser) parsePrimary() float64 {
	if !p.enterDepth() {
		return 0
	}
	defer func() { p.depth-- }()
	p.skipWS()
	if p.pos >= len(p.src) {
		p.err = true
		return 0
	}
	ch := p.src[p.pos]
	if ch == '(' {
		p.pos++
		val := p.parseAddSub()
		p.skipWS()
		if p.pos >= len(p.src) || p.src[p.pos] != ')' {
			p.err = true
			return 0
		}
		p.pos++
		return val
	}
	if (ch >= '0' && ch <= '9') || ch == '.' {
		st := p.pos
		for p.pos < len(p.src) && ((p.src[p.pos] >= '0' && p.src[p.pos] <= '9') || p.src[p.pos] == '.') {
			p.pos++
		}
		if p.pos < len(p.src) && (p.src[p.pos] == 'e' || p.src[p.pos] == 'E') {
			p.pos++
			if p.pos < len(p.src) && (p.src[p.pos] == '+' || p.src[p.pos] == '-') {
				p.pos++
			}
			for p.pos < len(p.src) && p.src[p.pos] >= '0' && p.src[p.pos] <= '9' {
				p.pos++
			}
		}
		v, err := strconv.ParseFloat(p.src[st:p.pos], 64)
		if err != nil {
			p.err = true
			return 0
		}
		return v
	}
	if ch == '$' {
		p.pos++
		if p.vars != nil {
			if v, ok := p.vars["$"]; ok {
				return v
			}
		}
		return 0
	}
	if ch == '#' || (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || ch == '_' {
		st := p.pos
		p.pos++
		for p.pos < len(p.src) {
			c := p.src[p.pos]
			if (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '_' || c == '.' {
				p.pos++
			} else {
				break
			}
		}
		ident := p.src[st:p.pos]
		p.skipWS()
		if p.pos < len(p.src) && p.src[p.pos] == '(' {
			p.pos++
			var args []float64
			p.skipWS()
			if p.pos < len(p.src) && p.src[p.pos] != ')' {
				for !p.err {
					args = append(args, p.parseAddSub())
					p.skipWS()
					if p.pos < len(p.src) && p.src[p.pos] == ',' {
						p.pos++
						continue
					}
					break
				}
			}
			if p.pos >= len(p.src) || p.src[p.pos] != ')' {
				p.err = true
				return 0
			}
			p.pos++
			return p.evalFunc(strings.ToLower(ident), args)
		}
		if p.vars != nil {
			if v, ok := p.vars[ident]; ok {
				return v
			}
			if v, ok := p.vars[strings.ToLower(ident)]; ok {
				return v
			}
		}
		switch strings.ToLower(ident) {
		case "pi":
			return math.Pi
		case "e":
			return math.E
		}
		p.err = true
		return 0
	}
	p.err = true
	return 0
}

// evalFunc 求值动画公式中支持的内置数学函数
// 入参: name 小写函数名, args 参数值列表
// 返回: float64 函数求值结果
func (p *timelineExprParser) evalFunc(name string, args []float64) float64 {
	if len(args) == 0 {
		p.err = true
		return 0
	}
	switch name {
	case "sin":
		return math.Sin(args[0])
	case "cos":
		return math.Cos(args[0])
	case "tan":
		return math.Tan(args[0])
	case "abs":
		return math.Abs(args[0])
	case "sqrt":
		if args[0] < 0 {
			return 0
		}
		return math.Sqrt(args[0])
	case "floor":
		return math.Floor(args[0])
	case "ceil":
		return math.Ceil(args[0])
	case "exp":
		return math.Exp(args[0])
	case "ln":
		if args[0] <= 0 {
			p.err = true
			return 0
		}
		return math.Log(args[0])
	case "log":
		if args[0] <= 0 {
			p.err = true
			return 0
		}
		return math.Log10(args[0])
	case "min":
		if len(args) < 2 {
			return args[0]
		}
		return math.Min(args[0], args[1])
	case "max":
		if len(args) < 2 {
			return args[0]
		}
		return math.Max(args[0], args[1])
	case "pow":
		if len(args) < 2 {
			p.err = true
			return 0
		}
		return math.Pow(args[0], args[1])
	case "atan2":
		if len(args) < 2 {
			p.err = true
			return 0
		}
		return math.Atan2(args[0], args[1])
	}
	p.err = true
	return 0
}
